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

package font

import (
	"encoding/binary"
	"slices"
	"sort"
	"strings"
	"sync"
	"sync/atomic"
)

// OpenType GDEF字形分类、LookupFlag位掩码、上下文匹配模式及GPOS/GSUB查找类型常量
const (
	gdefClassBase                       = 1
	gdefClassLigature                   = 2
	gdefClassMark                       = 3
	lookupFlagRightToLeft               = 0x0001
	lookupFlagIgnoreBase                = 0x0002
	lookupFlagIgnoreLigatures           = 0x0004
	lookupFlagIgnoreMarks               = 0x0008
	lookupFlagUseMarkFilteringSet       = 0x0010
	gposTypeSingle                      = 1
	gposTypePair                        = 2
	gposTypeCursive                     = 3
	gposTypeMarkToBase                  = 4
	gposTypeMarkToLigature              = 5
	gposTypeMarkToMark                  = 6
	gposTypeContext                     = 7
	gposTypeChaining                    = 8
	gposTypeExtension                   = 9
	gsubTypeSingle                      = 1
	gsubTypeMultiple                    = 2
	gsubTypeAlternate                   = 3
	gsubTypeLigature                    = 4
	gsubTypeContext                     = 5
	gsubTypeChaining                    = 6
	gsubTypeExtension                   = 7
	gsubTypeReverseChain                = 8
	maxOTParseUnits                     = 1 << (21 + (^uint(0) >> 63))
	maxOTParseRules                     = 1 << (17 + (^uint(0) >> 63))
	maxGSUBOutputMin                    = 4096
	maxGSUBOutputFactor                 = 16
	maxGSUBOutputExtra                  = 262144
	maxFeatureVarConditions             = 65536
	maxFeatureVarSubsts                 = 65536
	maxFeatureVarLookups                = 1 << 20
	maxOTShapingStepsMin                = 65536
	maxOTShapingStepsPerGlyph           = 1024
	maxOTShapingStepsCap                = 1 << 20
	otMatchCoverage               uint8 = iota
	otMatchGlyph
	otMatchClass
)

// cjkVerticalLangTags 定义按简繁日韩区分竖排标点的OpenType语言系统标签
var cjkVerticalLangTags = [4]string{"ZHS ", "ZHT ", "JAN ", "KOR "}

// gposTrackedFeatures 定义分脚本提取的OpenType GPOS定位特征集合
var gposTrackedFeatures = map[string]bool{
	"kern": true,
	"vkrn": true,
	"vpal": true,
	"dist": true,
	"curs": true,
	"mark": true,
	"mkmk": true,
	"abvm": true,
	"blwm": true,
	"chws": true,
	"vchw": true,
	"halt": true,
	"vhal": true,
}

// gsubVerticalFeatures 定义竖排字形单替换提取的OpenType GSUB特征集合
var gsubVerticalFeatures = map[string]bool{
	"vert": true,
	"vrt2": true,
}

// gsubTrackedFeatures 定义分脚本提取的全部OpenType GSUB替换特征集合（含Word/PowerPoint高级排版、可变rvrn、阿语扩展、USE复杂脚本与CJK标点）
var gsubTrackedFeatures = map[string]bool{
	"rvrn": true,
	"ccmp": true, "locl": true,
	"isol": true, "init": true, "medi": true, "fina": true,
	"med2": true, "fin2": true, "fin3": true, "stch": true, "jalt": true,
	"vert": true, "vrt2": true,
	"halt": true, "vhal": true,
	"rlig": true, "liga": true, "clig": true, "dlig": true, "hlig": true,
	"calt": true, "rclt": true, "smcp": true,
	"lnum": true, "onum": true, "pnum": true, "tnum": true,
	"ss01": true, "ss02": true, "ss03": true, "ss04": true, "ss05": true,
	"ss06": true, "ss07": true, "ss08": true, "ss09": true, "ss10": true,
	"ss11": true, "ss12": true, "ss13": true, "ss14": true, "ss15": true,
	"ss16": true, "ss17": true, "ss18": true, "ss19": true, "ss20": true,
	"nukt": true, "akhn": true, "rphf": true, "rkrf": true, "pref": true,
	"blwf": true, "abvf": true, "half": true, "pstf": true, "vatu": true,
	"cjct": true, "cfar": true, "pres": true, "abvs": true, "blws": true, "psts": true, "haln": true,
}

// PairAdjustment 描述GPOS PairPos在1000-EM空间中的前后双字形4分量定位调整值
type PairAdjustment struct {
	XPlacement1 float64
	YPlacement1 float64
	XAdvance1   float64
	YAdvance1   float64
	XPlacement2 float64
	YPlacement2 float64
	XAdvance2   float64
	YAdvance2   float64
}

// ShapedGlyph 保存经GSUB变长替换后的单个字形编号、原始输入切片范围、连字分量索引及逐字形掩码、音节与隔离段编号
type ShapedGlyph struct {
	GID         uint16
	SourceIndex int
	SourceEnd   int
	CompIndex   int
	Mask        uint32
	Syllable    uint16
	Barrier     uint16
}

// MaskedFeatureSpec 描述单个GSUB特征标签、要求的字形位掩码（Mask为0表示全局应用）及是否启用音节边界隔离
type MaskedFeatureSpec struct {
	Tag          string
	Mask         uint32
	SyllableOnly bool
}

// GlyphPos 描述单个字形经完整GPOS或kern定位后的1000-EM偏移与前进增量
type GlyphPos struct {
	XOffset  float64
	YOffset  float64
	XAdvance float64
	YAdvance float64
	Attached bool
}

// otVarIndex 保存OpenType VariationIndex表(Format 0x8000)的(outer,inner)索引对
type otVarIndex struct {
	outer uint16
	inner uint16
	valid bool
}

// otFeatureCondition 保存GSUB/GPOS v1.1 FeatureVariations的ConditionTable Format 1轴范围条件
type otFeatureCondition struct {
	axisIndex uint16
	minVal    float64
	maxVal    float64
}

// otFeatureSubst 保存FeatureTableSubstitution中的单条Feature索引替换规则
type otFeatureSubst struct {
	featureIndex uint16
	lookups      []uint16
}

// otFeatureVarRecord 保存单个FeatureVariationRecord的条件集合与替代特征表映射
type otFeatureVarRecord struct {
	impossible bool
	conditions []otFeatureCondition
	substs     []otFeatureSubst
}

// otFeatureVariations 保存解析后的GSUB或GPOS v1.1 FeatureVariations完整数据与基础特征索引视图
type otFeatureVariations struct {
	featureTags []string
	baseLookups [][]uint16
	records     []otFeatureVarRecord
}

// gposValueDelta 保存单个GPOS ValueRecord在设计单位中的4分量定位调整值及可变索引
type gposValueDelta struct {
	xPlacement int16
	yPlacement int16
	xAdvance   int16
	yAdvance   int16
	xPlaceVar  otVarIndex
	yPlaceVar  otVarIndex
	xAdvVar    otVarIndex
	yAdvVar    otVarIndex
}

// gposPairDelta 保存GPOS PairPos在设计单位中的8个定位分量原始调整值及可变索引
type gposPairDelta struct {
	xPlacement1 int16
	yPlacement1 int16
	xAdvance1   int16
	yAdvance1   int16
	xPlacement2 int16
	yPlacement2 int16
	xAdvance2   int16
	yAdvance2   int16
	xPlace1Var  otVarIndex
	yPlace1Var  otVarIndex
	xAdv1Var    otVarIndex
	yAdv1Var    otVarIndex
	xPlace2Var  otVarIndex
	yPlace2Var  otVarIndex
	xAdv2Var    otVarIndex
	yAdv2Var    otVarIndex
}

// otRangeRecord 保存OpenType覆盖表或分类表的闭区间记录
type otRangeRecord struct {
	start uint16
	end   uint16
	value uint16
}

// otCoverage 表示支持二分查找的OpenType Coverage表
type otCoverage struct {
	format uint16
	glyphs []uint16
	ranges []otRangeRecord
}

// otClassDef 表示支持O(1)或二分查找的OpenType ClassDef表
type otClassDef struct {
	format     uint16
	startGlyph uint16
	classes    []uint16
	ranges     []otRangeRecord
}

// otParseBudget 维护单次GSUB或GPOS表解析的累计分配单元与规则数量安全预算
type otParseBudget struct {
	remUnits int
	remRules int
}

// otSubtableKey 标识OpenType子表的查找表类型与表内绝对字节偏移缓存键
type otSubtableKey struct {
	lookupType uint16
	offset     int
}

// otContextRuleTemplate 缓存上下文或链式上下文RuleSet中可复用的共享规则模板
type otContextRuleTemplate struct {
	backtrackIDs []uint16
	inputTail    []uint16
	lookaheadIDs []uint16
	records      []otSeqLookupRecord
}

// otScriptEntry 保存单个OpenType Script的默认LangSys及显式LangSys启用的Feature索引集合与表内偏移
type otScriptEntry struct {
	scriptOff int
	defOff    int
	def       map[uint16]bool
	langSys   map[string]map[uint16]bool
	langOffs  map[string]int
}

// kernSubtable 保存kern表Format 0有序字偶距子表切片与覆盖标志
type kernSubtable struct {
	nPairs   int
	pairs    []byte
	override bool
}

// gposSingleSubtable 保存GPOS SinglePos Format 1或Format 2子表解析结果
type gposSingleSubtable struct {
	format uint16
	cov    otCoverage
	single gposValueDelta
	values []gposValueDelta
}

// gposPairFormat1 保存GPOS PairPos Format 1子表解析结果
type gposPairFormat1 struct {
	cov          otCoverage
	valueFormat1 uint16
	valueFormat2 uint16
	vr1Size      int
	vr2Size      int
	raw          []byte
	pairSetOffs  []uint16
}

// gposPairFormat2 保存GPOS PairPos Format 2按类别字偶距子表解析结果
type gposPairFormat2 struct {
	cov          otCoverage
	valueFormat1 uint16
	valueFormat2 uint16
	vr1Size      int
	vr2Size      int
	classDef1    otClassDef
	classDef2    otClassDef
	class1Count  int
	class2Count  int
	raw          []byte
	records      []byte
}

// gposPairSubtable 封装单个PairPos Format 1或Format 2子表
type gposPairSubtable struct {
	format uint16
	f1     gposPairFormat1
	f2     gposPairFormat2
}

// gposPairLookup 封装单个GPOS PairPos查找表内的有序子表切片以保证首命中停止语义
type gposPairLookup struct {
	subtables []gposPairSubtable
}

// gposAnchor 保存OpenType锚点在字体设计空间的坐标及Format 3可变索引
type gposAnchor struct {
	x    int16
	y    int16
	xVar otVarIndex
	yVar otVarIndex
	ok   bool
}

// gposEntryExit 保存CursivePos单个字形的入口与出口锚点
type gposEntryExit struct {
	entry gposAnchor
	exit  gposAnchor
}

// gposCursiveSubtable 保存GPOS LookupType 3 CursivePos Format 1子表解析结果
type gposCursiveSubtable struct {
	cov     otCoverage
	records []gposEntryExit
}

// gposMarkRecord 保存MarkArray中单个附标的类别及锚点坐标
type gposMarkRecord struct {
	class  uint16
	anchor gposAnchor
}

// gposMarkAttachSubtable 保存GPOS Mark-to-Base、Mark-to-Ligature或Mark-to-Mark子表
type gposMarkAttachSubtable struct {
	lookupType uint16
	markCov    otCoverage
	baseCov    otCoverage
	marks      []gposMarkRecord
	baseAnchor [][]gposAnchor
	ligAnchors [][][]gposAnchor
}

// gposMarkLookup 封装单个GPOS附标定位查找表内的有序子表切片
type gposMarkLookup struct {
	subtables []gposMarkAttachSubtable
}

// otSeqLookupRecord 保存上下文规则引用的输入位置与目标查找表索引
type otSeqLookupRecord struct {
	seqIndex    uint16
	lookupIndex uint16
}

// otContextRule 保存GSUB/GPOS上下文或链式上下文匹配规则（支持Format 1字形、Format 2类别与Format 3覆盖表）
type otContextRule struct {
	mode              uint8
	firstCov          otCoverage
	backtrackClassDef otClassDef
	inputClassDef     otClassDef
	lookaheadClassDef otClassDef
	backtrackCov      []otCoverage
	inputCov          []otCoverage
	lookaheadCov      []otCoverage
	backtrackIDs      []uint16
	inputIDs          []uint16
	lookaheadIDs      []uint16
	records           []otSeqLookupRecord
}

// otContextIndex 为上下文查找表构建首字形位图过滤与保序分桶索引
type otContextIndex struct {
	mask       [8]uint64
	minGID     uint16
	maxGID     uint16
	allPass    bool
	hasBuckets bool
	byGlyph    map[uint16][]int
	general    []int
}

// otGPOSLookup 保存单个已解析的GPOS查找表及其LookupFlag、MarkFilteringSet与上下文索引
type otGPOSLookup struct {
	lookupType    uint16
	lookupFlag    uint16
	markFilterSet uint16
	single        []gposSingleSubtable
	pairs         []gposPairSubtable
	cursive       []gposCursiveSubtable
	marks         []gposMarkAttachSubtable
	context       []otContextRule
	ctxIndex      *otContextIndex
}

// gposScriptData 保存单个脚本对应的GPOS必需定位查找表、字偶距查找表、CJK标点挤压表、按语言覆盖表与预合并查找列表
type gposScriptData struct {
	allowedFeatures     map[uint16]bool
	features            map[string][]uint16
	baseLookups         []uint16
	kernLookups         []uint16
	vkrnLookups         []uint16
	vpalLookups         []uint16
	chwsLookups         []uint16
	vchwLookups         []uint16
	haltLookups         []uint16
	vhalLookups         []uint16
	baseKernLookups     []uint16
	baseChwsLookups     []uint16
	baseKernChwsLookups []uint16
	kernDistLookups     []uint16
	markLookups         []uint16
	hasNonMarkBase      bool
	byLang              map[string]*gposScriptData
}

// gposRunState 保存GPOS定位执行期间单个字形的设计空间偏移、附着关系与连笔链状态
type gposRunState struct {
	xPlace              float64
	yPlace              float64
	xAdv                float64
	yAdv                float64
	rtlAdvShift         float64
	origAdv             float64
	attached            bool
	attachParent        int
	attachDX            float64
	attachDY            float64
	cursiveNext         int
	cursiveDY           float64
	cursiveEntryApplied bool
	cursiveEntryShift   float64
	cursiveExitApplied  bool
	cursiveExitShift    float64
}

// otPosTracker 维护嵌套GSUB上下文查找栈上共享的输入位置槽位与右开边界以在连字或多替换时精确重映射存活字形
type otPosTracker struct {
	parent   *otPosTracker
	inPos    []int
	endBound *int
}

// otLigatureRule 保存GSUB连字替换规则的后续组件及目标连字GID
type otLigatureRule struct {
	components []uint16
	ligGID     uint16
}

// otReverseChainRule 保存GSUB Type 8逆向链式上下文单替换子表规则
type otReverseChainRule struct {
	inputCov     otCoverage
	backtrackCov []otCoverage
	lookaheadCov []otCoverage
	substitutes  []uint16
}

// otGIDBitmap 保存单个GSUB查找表可能触发的首输入字形位图索引以实现O(1)零分配快速跳过
type otGIDBitmap struct {
	allPass bool
	minGID  uint16
	maxGID  uint16
	words   []uint64
}

// otGSUBLookup 保存单个已解析的GSUB查找表（供直接执行及上下文规则嵌套调用）
type otGSUBLookup struct {
	offset        int
	lookupType    uint16
	lookupFlag    uint16
	markFilterSet uint16
	single        map[uint16]uint16
	multiple      map[uint16][]uint16
	alternate     map[uint16][]uint16
	ligatures     map[uint16][]otLigatureRule
	context       []otContextRule
	ctxIndex      *otContextIndex
	reverseChain  []otReverseChainRule
	firstMap      *otGIDBitmap
	firstMapReady bool
}

// gsubScriptData 保存单个脚本对应的GSUB特征查找表集合及按语言覆盖表
type gsubScriptData struct {
	allowedFeatures map[uint16]bool
	ligLookups      []uint16
	features        map[string][]uint16
	byLang          map[string]*gsubScriptData
}

// gposSingleEntry 保存按偏移去重缓存的GPOS SinglePos解析结果
type gposSingleEntry struct {
	val gposSingleSubtable
	ok  bool
}

// gposPairEntry 保存按偏移去重缓存的GPOS PairPos解析结果
type gposPairEntry struct {
	val gposPairSubtable
	ok  bool
}

// gposCursiveEntry 保存按偏移去重缓存的GPOS CursivePos解析结果
type gposCursiveEntry struct {
	val gposCursiveSubtable
	ok  bool
}

// gposMarkEntry 保存按偏移去重缓存的GPOS附标定位解析结果
type gposMarkEntry struct {
	val gposMarkAttachSubtable
	ok  bool
}

// otCtxEntry 保存按偏移去重缓存的GSUB或GPOS上下文规则与首字形索引
type otCtxEntry struct {
	rules []otContextRule
	idx   *otContextIndex
}

// gsubRevEntry 保存按偏移去重缓存的GSUB逆向链式单替换规则解析结果
type gsubRevEntry struct {
	val otReverseChainRule
	ok  bool
}

// gposParseCtx 维护GPOS查找表按需或全量解析共享的安全预算与子表偏移去重缓存
type gposParseCtx struct {
	budget       *otParseBudget
	lookupCache  map[int]otGPOSLookup
	singleCache  map[int]gposSingleEntry
	pairCache    map[int]gposPairEntry
	cursiveCache map[int]gposCursiveEntry
	markCache    map[otSubtableKey]gposMarkEntry
	ctxCache     map[int]otCtxEntry
	chainCache   map[int]otCtxEntry
}

// gsubParseCtx 维护GSUB查找表按需或全量解析共享的安全预算与子表偏移去重缓存
type gsubParseCtx struct {
	budget      *otParseBudget
	lookupCache map[int]otGSUBLookup
	singleCache map[int]map[uint16]uint16
	multCache   map[int]map[uint16][]uint16
	altCache    map[int]map[uint16][]uint16
	ligCache    map[int]map[uint16][]otLigatureRule
	ctxCache    map[int]otCtxEntry
	chainCache  map[int]otCtxEntry
	revCache    map[int]gsubRevEntry
}

// otVorgEntry 保存VORG表单个字形的竖排原点Y坐标
type otVorgEntry struct {
	gid uint16
	y   int16
}

// sfntShaping 聚合SFNT字体全部OpenType整形、定位、替换、可变布局与竖排度量（GSUB与GPOS按需惰性解析）
type sfntShaping struct {
	hasGDEF            bool
	hasMarks           bool
	markMinGID         uint16
	markMaxGID         uint16
	markMask           [8]uint64
	glyphClassDef      otClassDef
	hasMarkAttachClass bool
	markAttachClassDef otClassDef
	markGlyphSets      []otCoverage
	itemVarStore       *itemVariationStore
	kernTables         []kernSubtable
	rawGPOS            []byte
	gposMetaOnce       sync.Once
	gposLLOff          int
	gposLookupCount    int
	gposLookupTypes    []uint16
	gposHasFV          bool
	gposFVOnce         sync.Once
	gposLoadMu         sync.Mutex
	gposLookupDone     []atomic.Bool
	gposParseState     *gposParseCtx
	gposLookups        []otGPOSLookup
	gposDefault        gposScriptData
	gposByScript       map[string]*gposScriptData
	gposFeatureVars    *otFeatureVariations
	rawGSUB            []byte
	gsubMetaOnce       sync.Once
	gsubLLOff          int
	gsubLookupCount    int
	gsubLookupTypes    []uint16
	gsubHasFV          bool
	gsubFVOnce         sync.Once
	gsubLoadMu         sync.Mutex
	gsubLookupDone     []atomic.Bool
	gsubParseState     *gsubParseCtx
	gsubLookups        []otGSUBLookup
	gsubDefault        gsubScriptData
	gsubByScript       map[string]*gsubScriptData
	gsubFeatureVars    *otFeatureVariations
	vertOnce           sync.Once
	vertSubst          map[uint16]uint16
	vertSubstByLang    map[string]map[uint16]uint16
	numVMetrics        int
	vmtx               []byte
	hasVORG            bool
	defaultVOrigin     int16
	vorgEntries        []otVorgEntry
}

// buildGSUBLookupFirstBitmap 为已解析的GSUB查找表构建覆盖全部可能匹配首字形的紧凑位图索引
// 入参: lk 已解析的GSUB查找表指针
// 返回: *otGIDBitmap 首字形位图索引，空查找表返回nil
func buildGSUBLookupFirstBitmap(lk *otGSUBLookup) *otGIDBitmap {
	if lk == nil {
		return nil
	}
	if len(lk.single) == 0 && len(lk.multiple) == 0 && len(lk.alternate) == 0 && len(lk.ligatures) == 0 && len(lk.context) == 0 && len(lk.reverseChain) == 0 {
		return nil
	}
	if len(lk.context) > 0 {
		if lk.ctxIndex != nil && lk.ctxIndex.allPass {
			return &otGIDBitmap{allPass: true}
		}
		if lk.ctxIndex == nil || !lk.ctxIndex.hasBuckets {
			for i := range lk.context {
				r := &lk.context[i]
				if r.mode == 3 {
					if len(r.inputCov) == 0 || r.inputCov[0].format == 0 {
						return &otGIDBitmap{allPass: true}
					}
				} else if r.firstCov.format == 0 {
					return &otGIDBitmap{allPass: true}
				}
			}
		}
	}
	minG := uint16(0xFFFF)
	maxG := uint16(0)
	hasAny := false
	noteGID := func(g uint16) {
		if !hasAny {
			minG, maxG, hasAny = g, g, true
			return
		}
		if g < minG {
			minG = g
		}
		if g > maxG {
			maxG = g
		}
	}
	noteCov := func(cov *otCoverage) {
		if cov.format == 1 {
			for _, g := range cov.glyphs {
				noteGID(g)
			}
		} else if cov.format == 2 {
			for _, rg := range cov.ranges {
				if rg.start <= rg.end {
					noteGID(rg.start)
					noteGID(rg.end)
				}
			}
		}
	}
	for g := range lk.single {
		noteGID(g)
	}
	for g := range lk.multiple {
		noteGID(g)
	}
	for g := range lk.alternate {
		noteGID(g)
	}
	for g := range lk.ligatures {
		noteGID(g)
	}
	for i := range lk.reverseChain {
		noteCov(&lk.reverseChain[i].inputCov)
	}
	if len(lk.context) > 0 {
		if lk.ctxIndex != nil && lk.ctxIndex.hasBuckets {
			for g := range lk.ctxIndex.byGlyph {
				noteGID(g)
			}
		} else {
			for i := range lk.context {
				r := &lk.context[i]
				if r.mode == 3 {
					noteCov(&r.inputCov[0])
				} else {
					noteCov(&r.firstCov)
				}
			}
		}
	}
	if !hasAny {
		return nil
	}
	span := int(maxG) - int(minG) + 1
	words := make([]uint64, (span+63)/64)
	setGID := func(g uint16) {
		if g < minG || g > maxG {
			return
		}
		off := g - minG
		words[off>>6] |= 1 << (off & 63)
	}
	setCov := func(cov *otCoverage) {
		if cov.format == 1 {
			for _, g := range cov.glyphs {
				setGID(g)
			}
		} else if cov.format == 2 {
			for _, rg := range cov.ranges {
				if rg.start <= rg.end {
					for g := int(rg.start); g <= int(rg.end); g++ {
						setGID(uint16(g))
					}
				}
			}
		}
	}
	for g := range lk.single {
		setGID(g)
	}
	for g := range lk.multiple {
		setGID(g)
	}
	for g := range lk.alternate {
		setGID(g)
	}
	for g := range lk.ligatures {
		setGID(g)
	}
	for i := range lk.reverseChain {
		setCov(&lk.reverseChain[i].inputCov)
	}
	if len(lk.context) > 0 {
		if lk.ctxIndex != nil && lk.ctxIndex.hasBuckets {
			for g := range lk.ctxIndex.byGlyph {
				setGID(g)
			}
		} else {
			for i := range lk.context {
				r := &lk.context[i]
				if r.mode == 3 {
					setCov(&r.inputCov[0])
				} else {
					setCov(&r.firstCov)
				}
			}
		}
	}
	return &otGIDBitmap{minGID: minG, maxGID: maxG, words: words}
}

// parseSFNTShaping 解析字体表中的GDEF、kern与vhea/vmtx/VORG并登记原始GPOS/GSUB表切片供首次需要时惰性解析
// 入参: tables 字体表映射, numGlyphs 字形总数
// 返回: *sfntShaping OpenType整形数据聚合结构，无相关表返回nil
func parseSFNTShaping(tables map[string][]byte, numGlyphs int) *sfntShaping {
	sh := &sfntShaping{}
	hasAny := false
	if gdef := tables["GDEF"]; len(gdef) >= 12 {
		if parseGDEFTable(gdef, sh) {
			hasAny = true
		}
	}
	if kern := tables["kern"]; len(kern) >= 4 {
		if subs := parseKernTable(kern); len(subs) > 0 {
			sh.kernTables = subs
			hasAny = true
		}
	}
	if gpos := tables["GPOS"]; len(gpos) >= 10 {
		sh.rawGPOS = gpos
		hasAny = true
	}
	if gsub := tables["GSUB"]; len(gsub) >= 10 {
		sh.rawGSUB = gsub
		hasAny = true
	}
	if vhea, vmtx := tables["vhea"], tables["vmtx"]; len(vhea) >= 36 && len(vmtx) >= 4 {
		numV := int(binary.BigEndian.Uint16(vhea[34:36]))
		if numV > 0 {
			if numGlyphs > 0 && numV > numGlyphs {
				numV = numGlyphs
			}
			sh.numVMetrics = numV
			sh.vmtx = vmtx
			hasAny = true
		}
	}
	if vorg := tables["VORG"]; len(vorg) >= 8 {
		if defY, entries, ok := parseVORGTable(vorg); ok {
			sh.hasVORG = true
			sh.defaultVOrigin = defY
			sh.vorgEntries = entries
			hasAny = true
		}
	}
	if !hasAny {
		return nil
	}
	return sh
}

// newOTParseBudget 创建单次GSUB或GPOS解析使用的默认安全预算
// 返回: *otParseBudget 初始化后的解析预算指针
func newOTParseBudget() *otParseBudget {
	return &otParseBudget{remUnits: maxOTParseUnits, remRules: maxOTParseRules}
}

// coverageUnits 估算单个Coverage结构占用的解析单元数
// 入参: c 已解析的覆盖表结构
// 返回: int 估算分配单元数
func coverageUnits(c otCoverage) int {
	if c.format == 1 && len(c.glyphs) > 0 {
		return len(c.glyphs)
	}
	if c.format == 2 && len(c.ranges) > 0 {
		return len(c.ranges)
	}
	return 1
}

// gsubMaxOutputLen 按初始输入字形数计算GSUB多字形替换允许的累计输出字形安全上限
// 入参: initLen 整形前输入字形数量
// 返回: int 允许的最大输出字形数量
func gsubMaxOutputLen(initLen int) int {
	if initLen < 0 {
		initLen = 0
	}
	lim := initLen * maxGSUBOutputFactor
	if lim < maxGSUBOutputMin {
		lim = maxGSUBOutputMin
	}
	if capLim := initLen + maxGSUBOutputExtra; lim > capLim {
		lim = capLim
	}
	return lim
}

// parseCoverage 解析OpenType Format 1或Format 2覆盖表
// 入参: data Coverage表原始字节切片
// 返回: otCoverage 解析后的覆盖表结构, bool 是否解析成功
func parseCoverage(data []byte) (otCoverage, bool) {
	if len(data) < 4 {
		return otCoverage{}, false
	}
	format := binary.BigEndian.Uint16(data[0:2])
	count := int(binary.BigEndian.Uint16(data[2:4]))
	switch format {
	case 1:
		if 4+count*2 > len(data) {
			return otCoverage{}, false
		}
		glyphs := make([]uint16, count)
		for i := 0; i < count; i++ {
			glyphs[i] = binary.BigEndian.Uint16(data[4+i*2:])
		}
		return otCoverage{format: 1, glyphs: glyphs}, true
	case 2:
		if 4+count*6 > len(data) {
			return otCoverage{}, false
		}
		ranges := make([]otRangeRecord, count)
		for i := 0; i < count; i++ {
			off := 4 + i*6
			ranges[i] = otRangeRecord{
				start: binary.BigEndian.Uint16(data[off:]),
				end:   binary.BigEndian.Uint16(data[off+2:]),
				value: binary.BigEndian.Uint16(data[off+4:]),
			}
		}
		return otCoverage{format: 2, ranges: ranges}, true
	}
	return otCoverage{}, false
}

// parseClassDef 解析OpenType Format 1或Format 2字形分类表
// 入参: data ClassDef表原始字节切片
// 返回: otClassDef 解析后的分类表结构, bool 是否解析成功
func parseClassDef(data []byte) (otClassDef, bool) {
	if len(data) < 4 {
		return otClassDef{}, false
	}
	format := binary.BigEndian.Uint16(data[0:2])
	switch format {
	case 1:
		if len(data) < 6 {
			return otClassDef{}, false
		}
		startGlyph := binary.BigEndian.Uint16(data[2:4])
		count := int(binary.BigEndian.Uint16(data[4:6]))
		if 6+count*2 > len(data) {
			return otClassDef{}, false
		}
		classes := make([]uint16, count)
		for i := 0; i < count; i++ {
			classes[i] = binary.BigEndian.Uint16(data[6+i*2:])
		}
		return otClassDef{format: 1, startGlyph: startGlyph, classes: classes}, true
	case 2:
		count := int(binary.BigEndian.Uint16(data[2:4]))
		if 4+count*6 > len(data) {
			return otClassDef{}, false
		}
		ranges := make([]otRangeRecord, count)
		for i := 0; i < count; i++ {
			off := 4 + i*6
			ranges[i] = otRangeRecord{
				start: binary.BigEndian.Uint16(data[off:]),
				end:   binary.BigEndian.Uint16(data[off+2:]),
				value: binary.BigEndian.Uint16(data[off+4:]),
			}
		}
		return otClassDef{format: 2, ranges: ranges}, true
	}
	return otClassDef{}, false
}

// parseGDEFTable 解析GDEF表中的GlyphClassDef、MarkAttachClassDef与MarkGlyphSetsDef
// 入参: gdef GDEF表原始字节切片, sh 目标整形数据聚合指针
// 返回: bool 是否解析出任意有效GDEF子表
func parseGDEFTable(gdef []byte, sh *sfntShaping) bool {
	if len(gdef) < 12 {
		return false
	}
	okAny := false
	if off := int(binary.BigEndian.Uint16(gdef[4:6])); off > 0 && off < len(gdef) {
		if cd, ok := parseClassDef(gdef[off:]); ok {
			sh.hasGDEF = true
			sh.glyphClassDef = cd
			sh.markMinGID = 0xFFFF
			switch cd.format {
			case 1:
				for i, cls := range cd.classes {
					if cls == gdefClassMark {
						g := cd.startGlyph + uint16(i)
						sh.hasMarks = true
						if g < sh.markMinGID {
							sh.markMinGID = g
						}
						if g > sh.markMaxGID {
							sh.markMaxGID = g
						}
						sh.markMask[(g>>6)&7] |= uint64(1) << (g & 63)
					}
				}
			case 2:
				for _, rg := range cd.ranges {
					if rg.value != gdefClassMark {
						continue
					}
					sh.hasMarks = true
					if rg.start < sh.markMinGID {
						sh.markMinGID = rg.start
					}
					if rg.end > sh.markMaxGID {
						sh.markMaxGID = rg.end
					}
					for g := uint32(rg.start); g <= uint32(rg.end); g++ {
						u := uint16(g)
						sh.markMask[(u>>6)&7] |= uint64(1) << (u & 63)
					}
				}
			}
			okAny = true
		}
	}
	if off := int(binary.BigEndian.Uint16(gdef[10:12])); off > 0 && off < len(gdef) {
		if cd, ok := parseClassDef(gdef[off:]); ok {
			sh.hasMarkAttachClass = true
			sh.markAttachClassDef = cd
			okAny = true
		}
	}
	ver := binary.BigEndian.Uint32(gdef[0:4])
	if ver >= 0x00010002 && len(gdef) >= 14 {
		if mOff := int(binary.BigEndian.Uint16(gdef[12:14])); mOff > 0 && mOff+4 <= len(gdef) {
			mData := gdef[mOff:]
			if binary.BigEndian.Uint16(mData[0:2]) == 1 {
				cnt := int(binary.BigEndian.Uint16(mData[2:4]))
				if cnt > 0 && 4+cnt*4 <= len(mData) {
					sets := make([]otCoverage, cnt)
					covCache := make(map[uint64]otCoverage)
					covFailed := make(map[uint64]bool)
					for i := 0; i < cnt; i++ {
						cOff := uint64(binary.BigEndian.Uint32(mData[4+i*4:]))
						if cOff > 0 && cOff < uint64(len(mData)) {
							if cov, cached := covCache[cOff]; cached {
								sets[i] = cov
								continue
							}
							if covFailed[cOff] {
								continue
							}
							if cov, ok := parseCoverage(mData[cOff:]); ok {
								covCache[cOff] = cov
								sets[i] = cov
							} else {
								covFailed[cOff] = true
							}
						}
					}
					sh.markGlyphSets = sets
					okAny = true
				}
			}
		}
	}
	if ver >= 0x00010003 && len(gdef) >= 18 {
		if ivsOff := uint64(binary.BigEndian.Uint32(gdef[14:18])); ivsOff > 0 && ivsOff < uint64(len(gdef)) {
			if store := parseItemVariationStore(gdef[ivsOff:]); store != nil {
				sh.itemVarStore = store
				okAny = true
			}
		}
	}
	return okAny
}

// parseKernTable 解析Microsoft或Apple格式的kern表Format 0水平字偶距子表
// 入参: kern kern表原始字节切片
// 返回: []kernSubtable 有效水平字偶距子表列表
func parseKernTable(kern []byte) []kernSubtable {
	if len(kern) < 4 {
		return nil
	}
	var nTables int
	var pos int
	apple := false
	if binary.BigEndian.Uint32(kern[0:4]) == 0x00010000 {
		if len(kern) < 8 {
			return nil
		}
		apple = true
		nTablesRaw := binary.BigEndian.Uint32(kern[4:8])
		if nTablesRaw == 0 || nTablesRaw > 128 {
			return nil
		}
		nTables = int(nTablesRaw)
		pos = 8
	} else if binary.BigEndian.Uint16(kern[0:2]) == 0 {
		nTables = int(binary.BigEndian.Uint16(kern[2:4]))
		pos = 4
	} else {
		return nil
	}
	if nTables <= 0 || nTables > 128 {
		return nil
	}
	var subs []kernSubtable
	for i := 0; i < nTables; i++ {
		if apple {
			if pos > len(kern)-8 {
				break
			}
			lengthU32 := binary.BigEndian.Uint32(kern[pos : pos+4])
			cov := binary.BigEndian.Uint16(kern[pos+4 : pos+6])
			if lengthU32 < 8 || uint64(lengthU32) > uint64(len(kern)-pos) {
				break
			}
			length := int(lengthU32)
			sub := kern[pos+8 : pos+length]
			pos += length
			format := cov & 0xFF
			isVert := cov&0x8000 != 0
			isCross := cov&0x4000 != 0
			if format == 0 && !isVert && !isCross && len(sub) >= 8 {
				nPairs := int(binary.BigEndian.Uint16(sub[0:2]))
				if nPairs > 0 && 8+nPairs*6 <= len(sub) {
					subs = append(subs, kernSubtable{nPairs: nPairs, pairs: sub[8 : 8+nPairs*6]})
				}
			}
		} else {
			if pos > len(kern)-6 {
				break
			}
			length := int(binary.BigEndian.Uint16(kern[pos+2 : pos+4]))
			cov := binary.BigEndian.Uint16(kern[pos+4 : pos+6])
			if length < 6 || length > len(kern)-pos {
				if nTables == 1 && len(kern)-pos >= 14 {
					length = len(kern) - pos
				} else {
					break
				}
			}
			sub := kern[pos+6 : pos+length]
			pos += length
			format := cov >> 8
			isHoriz := cov&0x0001 != 0
			isMin := cov&0x0002 != 0
			isCross := cov&0x0004 != 0
			override := cov&0x0008 != 0
			if format == 0 && isHoriz && !isMin && !isCross && len(sub) >= 8 {
				nPairs := int(binary.BigEndian.Uint16(sub[0:2]))
				if nPairs > 0 && 8+nPairs*6 <= len(sub) {
					subs = append(subs, kernSubtable{nPairs: nPairs, pairs: sub[8 : 8+nPairs*6], override: override})
				}
			}
		}
	}
	return subs
}

// parseLangSysTable 解析单个OpenType LangSys表并返回其启用的Feature索引集合
// 入参: table GSUB或GPOS表原始字节切片, lsOff LangSys表相对偏移
// 返回: map[uint16]bool 启用的Feature索引集合
func parseLangSysTable(table []byte, lsOff int) map[uint16]bool {
	if lsOff <= 0 || lsOff+6 > len(table) {
		return nil
	}
	reqFeat := binary.BigEndian.Uint16(table[lsOff+2 : lsOff+4])
	featCnt := int(binary.BigEndian.Uint16(table[lsOff+4 : lsOff+6]))
	if lsOff+6+featCnt*2 > len(table) {
		return nil
	}
	allowed := make(map[uint16]bool, featCnt+1)
	if reqFeat != 0xFFFF {
		allowed[reqFeat] = true
	}
	for j := 0; j < featCnt; j++ {
		allowed[binary.BigEndian.Uint16(table[lsOff+6+j*2:])] = true
	}
	if len(allowed) == 0 {
		return nil
	}
	return allowed
}

// parseScriptList 解析GSUB/GPOS表的ScriptList并返回各脚本默认及显式LangSys启用的Feature索引集合
// 入参: table GSUB或GPOS表原始字节切片
// 返回: map[string]otScriptEntry 脚本标签到LangSys特性映射表, []string 出现顺序排列的脚本标签列表
func parseScriptList(table []byte) (map[string]otScriptEntry, []string) {
	if len(table) < 10 {
		return nil, nil
	}
	slOff := int(binary.BigEndian.Uint16(table[4:6]))
	if slOff == 0 || slOff+2 > len(table) {
		return nil, nil
	}
	scriptCount := int(binary.BigEndian.Uint16(table[slOff : slOff+2]))
	if scriptCount <= 0 || slOff+2+scriptCount*6 > len(table) {
		return nil, nil
	}
	res := make(map[string]otScriptEntry, scriptCount)
	order := make([]string, 0, scriptCount)
	langCache := make(map[int]map[uint16]bool)
	scriptCache := make(map[int]otScriptEntry)
	getLangSys := func(lsOff int) map[uint16]bool {
		if set, ok := langCache[lsOff]; ok {
			return set
		}
		set := parseLangSysTable(table, lsOff)
		langCache[lsOff] = set
		return set
	}
	for i := 0; i < scriptCount; i++ {
		rec := slOff + 2 + i*6
		tag := string(table[rec : rec+4])
		sOff := slOff + int(binary.BigEndian.Uint16(table[rec+4:rec+6]))
		if sOff+4 > len(table) {
			continue
		}
		entry, cached := scriptCache[sOff]
		if !cached {
			defOff := int(binary.BigEndian.Uint16(table[sOff : sOff+2]))
			langCount := int(binary.BigEndian.Uint16(table[sOff+2 : sOff+4]))
			entry = otScriptEntry{scriptOff: sOff}
			if defOff != 0 {
				entry.defOff = sOff + defOff
				entry.def = getLangSys(entry.defOff)
			}
			if langCount > 0 && sOff+4+langCount*6 <= len(table) {
				entry.langSys = make(map[string]map[uint16]bool, langCount)
				entry.langOffs = make(map[string]int, langCount)
				for k := 0; k < langCount; k++ {
					lRec := sOff + 4 + k*6
					lTag := string(table[lRec : lRec+4])
					lOff := int(binary.BigEndian.Uint16(table[lRec+4 : lRec+6]))
					absLOff := sOff + lOff
					if set := getLangSys(absLOff); len(set) > 0 {
						entry.langSys[lTag] = set
						entry.langOffs[lTag] = absLOff
						if entry.def == nil {
							entry.def = set
							entry.defOff = absLOff
						}
					}
				}
			}
			scriptCache[sOff] = entry
		}
		if len(entry.def) > 0 || len(entry.langSys) > 0 {
			if _, exists := res[tag]; !exists {
				order = append(order, tag)
			}
			res[tag] = entry
		}
	}
	return res, order
}

// selectScriptFeatureSet 按脚本优先回退顺序从ScriptList映射中挑选默认LangSys生效的Feature索引集合
// 入参: scripts 脚本到LangSys特性映射表, order 脚本原始顺序列表, candidates 候选脚本标签列表
// 返回: map[uint16]bool 命中的Feature索引集合, bool 是否命中
func selectScriptFeatureSet(scripts map[string]otScriptEntry, order []string, candidates ...string) (map[uint16]bool, bool) {
	if len(scripts) == 0 {
		return nil, false
	}
	for _, tag := range candidates {
		if entry, ok := scripts[tag]; ok && len(entry.def) > 0 {
			return entry.def, true
		}
	}
	if len(candidates) == 0 && len(order) > 0 {
		if entry, ok := scripts[order[0]]; ok && len(entry.def) > 0 {
			return entry.def, true
		}
	}
	return nil, false
}

// selectScriptLangFeatureSet 在候选脚本中查找指定LangSys标签("ZHS "/"ZHT "/"JAN "/"KOR ")启用的Feature索引集合
// 入参: scripts 脚本到LangSys特性映射表, langTag 4字节OpenType语言系统标签, candidates 候选脚本标签列表
// 返回: map[uint16]bool 命中的Feature索引集合, bool 是否命中
func selectScriptLangFeatureSet(scripts map[string]otScriptEntry, langTag string, candidates ...string) (map[uint16]bool, bool) {
	for _, tag := range candidates {
		if entry, ok := scripts[tag]; ok {
			if set, lok := entry.langSys[langTag]; lok && len(set) > 0 {
				return set, true
			}
		}
	}
	return nil, false
}

// normalizeOpenTypeLangTag 将BCP47/OOXML语言码或短标签规范化为4字节OpenType LangSys标签
// 入参: lang 语言标签或BCP47语言码
// 返回: string 4字节OpenType LangSys标签，未识别返回空串
func normalizeOpenTypeLangTag(lang string) string {
	s := strings.ToUpper(strings.ReplaceAll(strings.TrimSpace(lang), "_", "-"))
	if s == "" {
		return ""
	}
	switch s {
	case "ZHS", "ZH-CN", "ZH-SG", "ZH-HANS", "CHS", "CHN":
		return "ZHS "
	case "ZHT", "ZH-TW", "ZH-HK", "ZH-MO", "ZH-HANT", "CHT":
		return "ZHT "
	case "JAN", "JA", "JA-JP", "JPN":
		return "JAN "
	case "KOR", "KO", "KO-KR":
		return "KOR "
	case "TRK", "TR", "TR-TR":
		return "TRK "
	case "AZE", "AZ", "AZ-AZ", "AZ-LATN", "AZ-CYRL":
		return "AZE "
	case "ROM", "RO", "RO-RO", "MOL", "MO":
		return "ROM "
	case "PLK", "PL", "PL-PL":
		return "PLK "
	case "SRB", "SR", "SR-RS", "SR-CYRL", "SR-LATN":
		return "SRB "
	case "BGR", "BG", "BG-BG":
		return "BGR "
	case "MKD", "MK", "MK-MK":
		return "MKD "
	case "RUS", "RU", "RU-RU":
		return "RUS "
	case "UKR", "UK", "UK-UA":
		return "UKR "
	case "VIT", "VI", "VI-VN":
		return "VIT "
	case "ARA", "AR":
		return "ARA "
	case "FAR", "FA", "FA-IR":
		return "FAR "
	case "URD", "UR", "UR-PK", "UR-IN":
		return "URD "
	case "IWR", "HE", "HE-IL", "IW":
		return "IWR "
	case "HIN", "HI", "HI-IN":
		return "HIN "
	case "MAR", "MR", "MR-IN":
		return "MAR "
	case "NEP", "NE", "NE-NP":
		return "NEP "
	case "BEN", "BN", "BN-BD", "BN-IN":
		return "BEN "
	case "TAM", "TA", "TA-IN":
		return "TAM "
	case "ORI", "OR", "OR-IN":
		return "ORI "
	case "MLR", "ML", "ML-IN":
		return "MLR "
	case "THA", "TH", "TH-TH":
		return "THA "
	case "BRM", "MY", "MY-MM":
		return "BRM "
	case "KHM", "KM", "KM-KH":
		return "KHM "
	case "TIB", "BO", "BO-CN":
		return "TIB "
	case "GUJ", "GU", "GU-IN":
		return "GUJ "
	case "PAN", "PA", "PA-IN", "PA-PK":
		return "PAN "
	case "TEL", "TE", "TE-IN":
		return "TEL "
	case "KAN", "KN", "KN-IN":
		return "KAN "
	case "SNH", "SI", "SI-LK":
		return "SNH "
	case "MNG", "MN", "MN-MN", "MN-CN", "MN-MONG":
		return "MNG "
	case "NLD", "NL", "NL-NL", "NL-BE":
		return "NLD "
	case "DEU", "DE", "DE-DE", "DE-AT", "DE-CH":
		return "DEU "
	case "FRA", "FR", "FR-FR", "FR-CA":
		return "FRA "
	case "ESP", "ES", "ES-ES":
		return "ESP "
	case "PTG", "PT", "PT-PT", "PT-BR":
		return "PTG "
	case "ITA", "IT", "IT-IT":
		return "ITA "
	case "ENG", "EN", "EN-US", "EN-GB":
		return "ENG "
	case "ELL", "EL", "EL-GR":
		return "ELL "
	case "CSY", "CS", "CS-CZ":
		return "CSY "
	case "HUN", "HU", "HU-HU":
		return "HUN "
	case "SKY", "SK", "SK-SK":
		return "SKY "
	case "CAT", "CA", "CA-ES":
		return "CAT "
	}
	if strings.HasPrefix(s, "ZH-HANS") || strings.HasPrefix(s, "ZH-CN") || strings.HasPrefix(s, "ZH-SG") {
		return "ZHS "
	}
	if strings.HasPrefix(s, "ZH-HANT") || strings.HasPrefix(s, "ZH-TW") || strings.HasPrefix(s, "ZH-HK") || strings.HasPrefix(s, "ZH-MO") {
		return "ZHT "
	}
	if idx := strings.IndexByte(s, '-'); idx > 0 {
		if base := normalizeOpenTypeLangTag(s[:idx]); base != "" {
			return base
		}
	}
	if len(s) == 3 {
		return s + " "
	}
	if len(s) == 4 {
		return s
	}
	return ""
}

// collectFeatureLookupMap 单次遍历GSUB或GPOS表的FeatureList按白名单收集各目标特征的升序去重查找表索引
// 入参: table GSUB或GPOS表原始字节切片, allowedFeatures 允许的Feature索引白名单（nil不限）, want 目标特征标签集合, maxLookup 查找表总数上限
// 返回: map[string][]uint16 特征标签到升序去重查找表索引切片的映射
func collectFeatureLookupMap(table []byte, allowedFeatures map[uint16]bool, want map[string]bool, maxLookup int) map[string][]uint16 {
	if len(table) < 10 || len(want) == 0 || maxLookup <= 0 {
		return nil
	}
	featureListOff := int(binary.BigEndian.Uint16(table[6:8]))
	if featureListOff == 0 || featureListOff+2 > len(table) {
		return nil
	}
	featureCount := int(binary.BigEndian.Uint16(table[featureListOff : featureListOff+2]))
	if featureListOff+2+featureCount*6 > len(table) {
		return nil
	}
	var out map[string][]uint16
	featCache := make(map[int][]uint16)
	seenTagOff := make(map[string]map[int]bool)
	for i := 0; i < featureCount; i++ {
		if allowedFeatures != nil && !allowedFeatures[uint16(i)] {
			continue
		}
		rec := featureListOff + 2 + i*6
		tagBytes := table[rec : rec+4]
		if !want[string(tagBytes)] {
			continue
		}
		fOff := featureListOff + int(binary.BigEndian.Uint16(table[rec+4:rec+6]))
		if fOff+4 > len(table) {
			continue
		}
		tag := string(tagBytes)
		if seen := seenTagOff[tag]; seen != nil && seen[fOff] {
			continue
		}
		lks, cached := featCache[fOff]
		if !cached {
			lkCount := int(binary.BigEndian.Uint16(table[fOff+2 : fOff+4]))
			if lkCount > 0 && fOff+4+lkCount*2 <= len(table) {
				lks = make([]uint16, 0, lkCount)
				for j := 0; j < lkCount; j++ {
					idx := binary.BigEndian.Uint16(table[fOff+4+j*2:])
					if int(idx) < maxLookup {
						lks = append(lks, idx)
					}
				}
				if len(lks) > 0 {
					slices.Sort(lks)
					lks = slices.Compact(lks)
				}
			}
			featCache[fOff] = lks
		}
		if len(lks) == 0 {
			continue
		}
		if seenTagOff[tag] == nil {
			seenTagOff[tag] = make(map[int]bool)
		}
		seenTagOff[tag][fOff] = true
		if out == nil {
			out = make(map[string][]uint16)
		}
		if len(out[tag]) == 0 {
			out[tag] = lks
		} else {
			out[tag] = mergeSortedLookups(out[tag], lks)
		}
	}
	return out
}

// mergeFeatureLookups 合并多个特征标签对应的查找表索引并返回升序去重切片
// 入参: features 特征标签到升序查找表索引切片的映射, tags 待合并特征标签列表
// 返回: []uint16 升序去重后的查找表索引切片
func mergeFeatureLookups(features map[string][]uint16, tags ...string) []uint16 {
	var single []uint16
	hits := 0
	total := 0
	for _, tag := range tags {
		if idxs := features[tag]; len(idxs) > 0 {
			single = idxs
			hits++
			total += len(idxs)
		}
	}
	if hits == 0 {
		return nil
	}
	if hits == 1 {
		return single
	}
	out := make([]uint16, 0, total)
	for _, tag := range tags {
		out = append(out, features[tag]...)
	}
	slices.Sort(out)
	return slices.Compact(out)
}

// readLookupSubtableOffs 读取LookupList中指定索引的元信息与解封装Extension并按偏移去重后的全部子表绝对偏移
// 入参: table GSUB或GPOS表原始字节切片, lookupListOff LookupList表内字节偏移, idx 查找表索引, extType 扩展查找表类型编号
// 返回: uint16 解析后的实际LookupType, uint16 LookupFlag标志位, uint16 MarkFilteringSet索引, []int 去重后的子表绝对偏移列表
func readLookupSubtableOffs(table []byte, lookupListOff int, idx uint16, extType uint16) (uint16, uint16, uint16, []int) {
	if lookupListOff+2 > len(table) {
		return 0, 0, 0, nil
	}
	lookupCount := int(binary.BigEndian.Uint16(table[lookupListOff : lookupListOff+2]))
	if int(idx) >= lookupCount || lookupListOff+2+(int(idx)+1)*2 > len(table) {
		return 0, 0, 0, nil
	}
	lOff := lookupListOff + int(binary.BigEndian.Uint16(table[lookupListOff+2+int(idx)*2:]))
	if lOff+6 > len(table) {
		return 0, 0, 0, nil
	}
	lType := binary.BigEndian.Uint16(table[lOff : lOff+2])
	lFlag := binary.BigEndian.Uint16(table[lOff+2 : lOff+4])
	subCount := int(binary.BigEndian.Uint16(table[lOff+4 : lOff+6]))
	if lOff+6+subCount*2 > len(table) {
		return 0, 0, 0, nil
	}
	var markFilterSet uint16
	if lFlag&lookupFlagUseMarkFilteringSet != 0 {
		mfOff := lOff + 6 + subCount*2
		if mfOff+2 <= len(table) {
			markFilterSet = binary.BigEndian.Uint16(table[mfOff : mfOff+2])
		}
	}
	resolvedType := lType
	var seen map[int]bool
	if subCount > 1 {
		seen = make(map[int]bool)
	}
	out := make([]int, 0, min(subCount, 64))
	for i := 0; i < subCount; i++ {
		sOff := lOff + int(binary.BigEndian.Uint16(table[lOff+6+i*2:]))
		if sOff >= len(table) {
			continue
		}
		absOff := sOff
		if lType == extType {
			sub := table[sOff:]
			if len(sub) < 8 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
				continue
			}
			extLookupType := binary.BigEndian.Uint16(sub[2:4])
			extOff := uint64(binary.BigEndian.Uint32(sub[4:8]))
			if extOff >= uint64(len(sub)) {
				continue
			}
			resolvedType = extLookupType
			absOff = sOff + int(extOff)
		}
		if seen != nil {
			if seen[absOff] {
				continue
			}
			seen[absOff] = true
		}
		out = append(out, absOff)
	}
	return resolvedType, lFlag, markFilterSet, out
}

// readLookupInfo 读取LookupList中指定索引的LookupType、LookupFlag、MarkFilteringSet及解封装Extension后的全部子表切片
// 入参: table GSUB或GPOS表原始字节切片, lookupListOff LookupList表内字节偏移, idx 查找表索引, extType 扩展查找表类型编号
// 返回: uint16 解析后的实际LookupType, uint16 LookupFlag标志位, uint16 MarkFilteringSet索引, [][]byte 去重后的全部子表字节切片列表
func readLookupInfo(table []byte, lookupListOff int, idx uint16, extType uint16) (uint16, uint16, uint16, [][]byte) {
	resolvedType, lFlag, markFilterSet, offs := readLookupSubtableOffs(table, lookupListOff, idx, extType)
	if len(offs) == 0 {
		return resolvedType, lFlag, markFilterSet, nil
	}
	out := make([][]byte, len(offs))
	for i, off := range offs {
		out[i] = table[off:]
	}
	return resolvedType, lFlag, markFilterSet, out
}

// valueRecordSize 计算GPOS ValueRecord按格式掩码占用的字节数
// 入参: vf ValueFormat位掩码
// 返回: int 单个ValueRecord占用字节数
func valueRecordSize(vf uint16) int {
	n := 0
	for b := uint16(1); b <= 0x0080; b <<= 1 {
		if vf&b != 0 {
			n += 2
		}
	}
	return n
}

// parseFeatureVariations 解析GSUB/GPOS v1.1中的FeatureVariations表与基础FeatureList映射
// 入参: table GSUB或GPOS表原始字节切片, maxLookup 查找表总数上限
// 返回: *otFeatureVariations 解析后的FeatureVariations结构，非v1.1或无有效记录返回nil
func parseFeatureVariations(table []byte, maxLookup int) *otFeatureVariations {
	if len(table) < 14 || maxLookup <= 0 {
		return nil
	}
	major := binary.BigEndian.Uint16(table[0:2])
	minor := binary.BigEndian.Uint16(table[2:4])
	if major != 1 || minor < 1 {
		return nil
	}
	fvOff := uint64(binary.BigEndian.Uint32(table[10:14]))
	if fvOff == 0 || fvOff+8 > uint64(len(table)) {
		return nil
	}
	flOff := int(binary.BigEndian.Uint16(table[6:8]))
	if flOff == 0 || flOff+2 > len(table) {
		return nil
	}
	featCount := int(binary.BigEndian.Uint16(table[flOff : flOff+2]))
	if featCount <= 0 || flOff+2+featCount*6 > len(table) {
		return nil
	}
	featTags := make([]string, featCount)
	baseLookups := make([][]uint16, featCount)
	featCache := make(map[int][]uint16)
	lookupBudget := maxFeatureVarLookups
	for i := 0; i < featCount; i++ {
		rec := flOff + 2 + i*6
		featTags[i] = string(table[rec : rec+4])
		fOff := flOff + int(binary.BigEndian.Uint16(table[rec+4:rec+6]))
		if fOff+4 > len(table) {
			continue
		}
		if lks, cached := featCache[fOff]; cached {
			baseLookups[i] = lks
			continue
		}
		lkCnt := int(binary.BigEndian.Uint16(table[fOff+2 : fOff+4]))
		if lkCnt <= 0 || fOff+4+lkCnt*2 > len(table) {
			featCache[fOff] = nil
			continue
		}
		if lkCnt > lookupBudget {
			return nil
		}
		lookupBudget -= lkCnt
		lks := make([]uint16, 0, lkCnt)
		for j := 0; j < lkCnt; j++ {
			idx := binary.BigEndian.Uint16(table[fOff+4+j*2:])
			if int(idx) < maxLookup {
				lks = append(lks, idx)
			}
		}
		if len(lks) > 0 {
			slices.Sort(lks)
			lks = slices.Compact(lks)
		}
		featCache[fOff] = lks
		baseLookups[i] = lks
	}
	fv := table[fvOff:]
	if binary.BigEndian.Uint16(fv[0:2]) != 1 {
		return nil
	}
	recCount := uint64(binary.BigEndian.Uint32(fv[4:8]))
	if recCount == 0 || recCount > 4096 || 8+recCount*8 > uint64(len(fv)) {
		return nil
	}
	type cachedCondSet struct {
		conds      []otFeatureCondition
		impossible bool
	}
	type cachedAltFeat struct {
		lookups []uint16
		valid   bool
	}
	csCache := make(map[uint64]cachedCondSet)
	fsCache := make(map[uint64][]otFeatureSubst)
	altCache := make(map[uint64]cachedAltFeat)
	condBudget := maxFeatureVarConditions
	substBudget := maxFeatureVarSubsts
	records := make([]otFeatureVarRecord, 0, int(recCount))
	for i := uint64(0); i < recCount; i++ {
		pos := 8 + i*8
		csOff := uint64(binary.BigEndian.Uint32(fv[pos : pos+4]))
		fsOff := uint64(binary.BigEndian.Uint32(fv[pos+4 : pos+8]))
		var rec otFeatureVarRecord
		if csOff > 0 {
			if cached, ok := csCache[csOff]; ok {
				rec.conditions = cached.conds
				rec.impossible = cached.impossible
			} else if csOff+2 > uint64(len(fv)) {
				rec.impossible = true
				csCache[csOff] = cachedCondSet{impossible: true}
			} else {
				cs := fv[csOff:]
				cCnt := int(binary.BigEndian.Uint16(cs[0:2]))
				if 2+cCnt*4 > len(cs) {
					rec.impossible = true
					csCache[csOff] = cachedCondSet{impossible: true}
				} else {
					if cCnt > condBudget {
						return nil
					}
					condBudget -= cCnt
					conds := make([]otFeatureCondition, 0, cCnt)
					for c := 0; c < cCnt; c++ {
						cOff := uint64(binary.BigEndian.Uint32(cs[2+c*4 : 6+c*4]))
						if cOff+8 > uint64(len(cs)) {
							rec.impossible = true
							break
						}
						cond := cs[cOff:]
						if binary.BigEndian.Uint16(cond[0:2]) != 1 {
							rec.impossible = true
							break
						}
						conds = append(conds, otFeatureCondition{
							axisIndex: binary.BigEndian.Uint16(cond[2:4]),
							minVal:    readF2Dot14(cond[4:6]),
							maxVal:    readF2Dot14(cond[6:8]),
						})
					}
					if rec.impossible {
						conds = nil
					}
					rec.conditions = conds
					csCache[csOff] = cachedCondSet{conds: conds, impossible: rec.impossible}
				}
			}
		}
		if !rec.impossible && fsOff > 0 && fsOff+6 <= uint64(len(fv)) {
			if cachedSubsts, ok := fsCache[fsOff]; ok {
				rec.substs = cachedSubsts
			} else {
				fs := fv[fsOff:]
				var substs []otFeatureSubst
				if binary.BigEndian.Uint16(fs[0:2]) == 1 {
					sCnt := int(binary.BigEndian.Uint16(fs[4:6]))
					if 6+sCnt*6 <= len(fs) {
						if sCnt > substBudget {
							return nil
						}
						substBudget -= sCnt
						substs = make([]otFeatureSubst, 0, sCnt)
						for s := 0; s < sCnt; s++ {
							sp := 6 + s*6
							fIdx := binary.BigEndian.Uint16(fs[sp : sp+2])
							afOff := uint64(binary.BigEndian.Uint32(fs[sp+2 : sp+6]))
							if int(fIdx) >= featCount || afOff+4 > uint64(len(fs)) {
								continue
							}
							absAltOff := fsOff + afOff
							alt, cached := altCache[absAltOff]
							if !cached {
								af := fs[afOff:]
								lkCnt := int(binary.BigEndian.Uint16(af[2:4]))
								if 4+lkCnt*2 > len(af) {
									altCache[absAltOff] = cachedAltFeat{}
									continue
								}
								if lkCnt > lookupBudget {
									return nil
								}
								lookupBudget -= lkCnt
								lks := make([]uint16, 0, lkCnt)
								for j := 0; j < lkCnt; j++ {
									idx := binary.BigEndian.Uint16(af[4+j*2:])
									if int(idx) < maxLookup {
										lks = append(lks, idx)
									}
								}
								slices.Sort(lks)
								lks = slices.Compact(lks)
								alt = cachedAltFeat{lookups: lks, valid: true}
								altCache[absAltOff] = alt
							}
							if !alt.valid {
								continue
							}
							substs = append(substs, otFeatureSubst{featureIndex: fIdx, lookups: alt.lookups})
						}
					}
				}
				fsCache[fsOff] = substs
				rec.substs = substs
			}
		}
		records = append(records, rec)
	}
	if len(records) == 0 {
		return nil
	}
	return &otFeatureVariations{
		featureTags: featTags,
		baseLookups: baseLookups,
		records:     records,
	}
}

// parseVariationIndex 解析OpenType VariationIndex表(deltaFormat==0x8000)的(outer,inner)索引对
// 入参: parent 偏移基准父表字节切片, offset 子表相对偏移
// 返回: otVarIndex 解析后的可变索引（非0x8000或越界返回无效值）
func parseVariationIndex(parent []byte, offset int) otVarIndex {
	if offset <= 0 || offset+6 > len(parent) {
		return otVarIndex{}
	}
	if binary.BigEndian.Uint16(parent[offset+4:offset+6]) != 0x8000 {
		return otVarIndex{}
	}
	return otVarIndex{
		outer: binary.BigEndian.Uint16(parent[offset : offset+2]),
		inner: binary.BigEndian.Uint16(parent[offset+2 : offset+4]),
		valid: true,
	}
}

// readValueRecordFull 从GPOS ValueRecord字节切片中读取4个定位分量及4个可选VariationIndex表索引
// 入参: parent Device/VariationIndex偏移基准子表字节切片, rec ValueRecord原始字节切片, vf ValueFormat位掩码
// 返回: gposValueDelta 包含基础分量与VariationIndex索引的定位调整结构
func readValueRecordFull(parent, rec []byte, vf uint16) gposValueDelta {
	var d gposValueDelta
	off := 0
	if vf&0x0001 != 0 {
		if off+2 <= len(rec) {
			d.xPlacement = int16(binary.BigEndian.Uint16(rec[off:]))
		}
		off += 2
	}
	if vf&0x0002 != 0 {
		if off+2 <= len(rec) {
			d.yPlacement = int16(binary.BigEndian.Uint16(rec[off:]))
		}
		off += 2
	}
	if vf&0x0004 != 0 {
		if off+2 <= len(rec) {
			d.xAdvance = int16(binary.BigEndian.Uint16(rec[off:]))
		}
		off += 2
	}
	if vf&0x0008 != 0 {
		if off+2 <= len(rec) {
			d.yAdvance = int16(binary.BigEndian.Uint16(rec[off:]))
		}
		off += 2
	}
	if vf&0x0010 != 0 {
		if off+2 <= len(rec) {
			d.xPlaceVar = parseVariationIndex(parent, int(binary.BigEndian.Uint16(rec[off:])))
		}
		off += 2
	}
	if vf&0x0020 != 0 {
		if off+2 <= len(rec) {
			d.yPlaceVar = parseVariationIndex(parent, int(binary.BigEndian.Uint16(rec[off:])))
		}
		off += 2
	}
	if vf&0x0040 != 0 {
		if off+2 <= len(rec) {
			d.xAdvVar = parseVariationIndex(parent, int(binary.BigEndian.Uint16(rec[off:])))
		}
		off += 2
	}
	if vf&0x0080 != 0 {
		if off+2 <= len(rec) {
			d.yAdvVar = parseVariationIndex(parent, int(binary.BigEndian.Uint16(rec[off:])))
		}
	}
	return d
}

// parseGPOSSingleSubtable 解析单个GPOS LookupType 1 SinglePos Format 1或Format 2子表
// 入参: sub SinglePos子表原始字节切片
// 返回: gposSingleSubtable 解析后的SinglePos子表, bool 是否解析成功
func parseGPOSSingleSubtable(sub []byte) (gposSingleSubtable, bool) {
	if len(sub) < 6 {
		return gposSingleSubtable{}, false
	}
	format := binary.BigEndian.Uint16(sub[0:2])
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	vf := binary.BigEndian.Uint16(sub[4:6])
	if covOff >= len(sub) {
		return gposSingleSubtable{}, false
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return gposSingleSubtable{}, false
	}
	vrSize := valueRecordSize(vf)
	switch format {
	case 1:
		if 6+vrSize > len(sub) {
			return gposSingleSubtable{}, false
		}
		return gposSingleSubtable{
			format: 1,
			cov:    cov,
			single: readValueRecordFull(sub, sub[6:6+vrSize], vf),
		}, true
	case 2:
		if len(sub) < 8 {
			return gposSingleSubtable{}, false
		}
		cnt := int(binary.BigEndian.Uint16(sub[6:8]))
		if cnt <= 0 || 8+cnt*vrSize > len(sub) {
			return gposSingleSubtable{}, false
		}
		vals := make([]gposValueDelta, cnt)
		for i := 0; i < cnt; i++ {
			off := 8 + i*vrSize
			vals[i] = readValueRecordFull(sub, sub[off:off+vrSize], vf)
		}
		return gposSingleSubtable{format: 2, cov: cov, values: vals}, true
	}
	return gposSingleSubtable{}, false
}

// parseGPOSCursiveSubtable 解析单个GPOS LookupType 3 CursivePos Format 1子表
// 入参: sub CursivePos子表原始字节切片
// 返回: gposCursiveSubtable 解析后的CursivePos子表, bool 是否解析成功
func parseGPOSCursiveSubtable(sub []byte) (gposCursiveSubtable, bool) {
	if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return gposCursiveSubtable{}, false
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	cnt := int(binary.BigEndian.Uint16(sub[4:6]))
	if covOff >= len(sub) || cnt <= 0 || 6+cnt*4 > len(sub) {
		return gposCursiveSubtable{}, false
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return gposCursiveSubtable{}, false
	}
	recs := make([]gposEntryExit, cnt)
	for i := 0; i < cnt; i++ {
		eOff := int(binary.BigEndian.Uint16(sub[6+i*4:]))
		xOff := int(binary.BigEndian.Uint16(sub[8+i*4:]))
		recs[i] = gposEntryExit{
			entry: parseGPOSAnchor(sub, eOff),
			exit:  parseGPOSAnchor(sub, xOff),
		}
	}
	return gposCursiveSubtable{cov: cov, records: recs}, true
}

// readOTLookupTypes 轻量扫描GSUB或GPOS LookupList头部获取查找表总数与各自解封Extension后的实际LookupType
// 入参: table GSUB或GPOS表原始字节切片, extType 扩展查找表类型编号
// 返回: int LookupList表内字节偏移, int 查找表总数, []uint16 各查找表实际类型切片
func readOTLookupTypes(table []byte, extType uint16) (int, int, []uint16) {
	if len(table) < 10 {
		return 0, 0, nil
	}
	llOff := int(binary.BigEndian.Uint16(table[8:10]))
	if llOff == 0 || llOff+2 > len(table) {
		return 0, 0, nil
	}
	count := int(binary.BigEndian.Uint16(table[llOff : llOff+2]))
	if count <= 0 || llOff+2+count*2 > len(table) {
		return 0, 0, nil
	}
	types := make([]uint16, count)
	for idx := 0; idx < count; idx++ {
		lOff := llOff + int(binary.BigEndian.Uint16(table[llOff+2+idx*2:]))
		if lOff+6 > len(table) {
			continue
		}
		lType := binary.BigEndian.Uint16(table[lOff : lOff+2])
		if lType == extType {
			subCnt := int(binary.BigEndian.Uint16(table[lOff+4 : lOff+6]))
			if subCnt > 0 && lOff+8 <= len(table) {
				subOff := lOff + int(binary.BigEndian.Uint16(table[lOff+6:lOff+8]))
				if subOff+8 <= len(table) && binary.BigEndian.Uint16(table[subOff:subOff+2]) == 1 {
					lType = binary.BigEndian.Uint16(table[subOff+2 : subOff+4])
				}
			}
		}
		types[idx] = lType
	}
	return llOff, count, types
}

// newGPOSParseCtx 创建共享安全预算与子表偏移去重缓存的GPOS查找表解析上下文
// 返回: *gposParseCtx 初始化后的GPOS解析上下文
func newGPOSParseCtx() *gposParseCtx {
	return &gposParseCtx{
		budget:       newOTParseBudget(),
		lookupCache:  make(map[int]otGPOSLookup),
		singleCache:  make(map[int]gposSingleEntry),
		pairCache:    make(map[int]gposPairEntry),
		cursiveCache: make(map[int]gposCursiveEntry),
		markCache:    make(map[otSubtableKey]gposMarkEntry),
		ctxCache:     make(map[int]otCtxEntry),
		chainCache:   make(map[int]otCtxEntry),
	}
}

// buildContextIndex 为上下文或链式上下文规则切片构建首字形512位快速拒绝位图与保序分桶索引
// 入参: rules 规则切片
// 返回: *otContextIndex 规则首字形索引，空规则返回nil
func buildContextIndex(rules []otContextRule) *otContextIndex {
	if len(rules) == 0 {
		return nil
	}
	idx := &otContextIndex{minGID: 0xFFFF}
	useBuckets := len(rules) >= 8
	var byGlyph map[uint16][]int
	var general []int
	if useBuckets {
		byGlyph = make(map[uint16][]int, len(rules))
	}
	addBit := func(g uint16) {
		if g < idx.minGID {
			idx.minGID = g
		}
		if g > idx.maxGID {
			idx.maxGID = g
		}
		idx.mask[(g>>6)&7] |= uint64(1) << (g & 63)
	}
	covCount := func(cov *otCoverage) int {
		if cov.format == 1 {
			return len(cov.glyphs)
		}
		if cov.format == 2 {
			tot := 0
			for _, rg := range cov.ranges {
				if rg.end >= rg.start {
					tot += int(rg.end-rg.start) + 1
				}
			}
			return tot
		}
		return 0
	}
	addCovBits := func(cov *otCoverage, ruleIdx int, bucket bool) {
		cnt := covCount(cov)
		if cnt == 0 {
			return
		}
		if cnt > 4096 {
			idx.allPass = true
			if bucket {
				general = append(general, ruleIdx)
			}
			return
		}
		expandBucket := bucket && cnt <= 16
		if bucket && !expandBucket {
			general = append(general, ruleIdx)
		}
		if cov.format == 1 {
			for _, g := range cov.glyphs {
				addBit(g)
				if expandBucket {
					byGlyph[g] = append(byGlyph[g], ruleIdx)
				}
			}
			return
		}
		for _, rg := range cov.ranges {
			for g := uint32(rg.start); g <= uint32(rg.end); g++ {
				u := uint16(g)
				addBit(u)
				if expandBucket {
					byGlyph[u] = append(byGlyph[u], ruleIdx)
				}
			}
		}
	}
	for i := range rules {
		r := &rules[i]
		switch r.mode {
		case otMatchGlyph:
			if len(r.inputIDs) > 0 {
				g0 := r.inputIDs[0]
				addBit(g0)
				if useBuckets {
					byGlyph[g0] = append(byGlyph[g0], i)
				}
			}
		case otMatchCoverage:
			if len(r.inputCov) > 0 {
				addCovBits(&r.inputCov[0], i, useBuckets)
			}
		case otMatchClass:
			addCovBits(&r.firstCov, i, useBuckets)
		default:
			idx.allPass = true
			if useBuckets {
				general = append(general, i)
			}
		}
	}
	if useBuckets {
		idx.hasBuckets = true
		idx.byGlyph = byGlyph
		idx.general = general
	}
	return idx
}

// mergeSortedLookups 将多个已排序查找表索引切片合并去重为升序只读切片
// 入参: lists 待合并的有序查找表索引切片列表
// 返回: []uint16 合并排序去重后的查找表索引切片
func mergeSortedLookups(lists ...[]uint16) []uint16 {
	total := 0
	nonEmpty := 0
	var single []uint16
	for _, l := range lists {
		if len(l) > 0 {
			total += len(l)
			nonEmpty++
			single = l
		}
	}
	if nonEmpty == 0 {
		return nil
	}
	if nonEmpty == 1 {
		return single
	}
	out := make([]uint16, 0, total)
	for _, l := range lists {
		out = append(out, l...)
	}
	slices.Sort(out)
	return slices.Compact(out)
}

// fallbackOpenTypeScriptTag 返回OpenType v2与v1复杂脚本标签的配对回退标签
// 入参: script 原始OpenType脚本标签
// 返回: string 配对回退脚本标签，无配对返回空串
func fallbackOpenTypeScriptTag(script string) string {
	switch script {
	case "dev2":
		return "deva"
	case "deva":
		return "dev2"
	case "bng2":
		return "beng"
	case "beng":
		return "bng2"
	case "tml2":
		return "taml"
	case "taml":
		return "tml2"
	case "ory2":
		return "orya"
	case "orya":
		return "ory2"
	case "mlm2":
		return "mlym"
	case "mlym":
		return "mlm2"
	case "mym2":
		return "mymr"
	case "mymr":
		return "mym2"
	case "gjr2":
		return "gujr"
	case "gujr":
		return "gjr2"
	case "gur2":
		return "guru"
	case "guru":
		return "gur2"
	case "tel2":
		return "telu"
	case "telu":
		return "tel2"
	case "knd2":
		return "knda"
	case "knda":
		return "knd2"
	default:
		return ""
	}
}

// parseGPOSScriptMeta 按指定Feature白名单与LookupType轻量提取单脚本GPOS查找表索引，不解析任何Lookup子表
// 入参: gpos GPOS表原始字节切片, lookupCount GPOS查找表总数, lookupTypes 各查找表类型切片, allowedFeatures 允许的Feature索引白名单
// 返回: gposScriptData 单脚本轻量GPOS查找表索引集合
func parseGPOSScriptMeta(gpos []byte, lookupCount int, lookupTypes []uint16, allowedFeatures map[uint16]bool) gposScriptData {
	data := gposScriptData{allowedFeatures: allowedFeatures}
	featMap := collectFeatureLookupMap(gpos, allowedFeatures, gposTrackedFeatures, lookupCount)
	if len(featMap) == 0 {
		return data
	}
	data.features = featMap
	data.kernLookups = featMap["kern"]
	data.vkrnLookups = featMap["vkrn"]
	data.vpalLookups = featMap["vpal"]
	data.chwsLookups = featMap["chws"]
	data.vchwLookups = featMap["vchw"]
	data.haltLookups = featMap["halt"]
	data.vhalLookups = featMap["vhal"]
	data.baseLookups = mergeFeatureLookups(featMap, "dist", "curs", "mark", "mkmk", "abvm", "blwm")
	data.baseKernLookups = mergeSortedLookups(data.baseLookups, data.kernLookups)
	data.baseChwsLookups = mergeSortedLookups(data.baseLookups, data.chwsLookups)
	data.baseKernChwsLookups = mergeSortedLookups(data.baseLookups, data.kernLookups, data.chwsLookups)
	data.kernDistLookups = mergeFeatureLookups(featMap, "kern", "dist")
	data.markLookups = mergeFeatureLookups(featMap, "mark", "mkmk", "abvm", "blwm")
	hasNonMark := len(featMap["dist"]) > 0 || len(featMap["curs"]) > 0
	if !hasNonMark {
		for _, idx := range data.baseLookups {
			if int(idx) >= len(lookupTypes) {
				hasNonMark = true
				break
			}
			lt := lookupTypes[idx]
			if lt != gposTypeMarkToBase && lt != gposTypeMarkToLigature && lt != gposTypeMarkToMark {
				hasNonMark = true
				break
			}
		}
	}
	data.hasNonMarkBase = hasNonMark
	return data
}

// parseGPOSMetaTables 轻量解析GPOS的ScriptList与FeatureList索引表，不触发Lookup子表解析
// 入参: gpos GPOS表原始字节切片, lookupCount GPOS查找表总数, lookupTypes 各查找表类型切片, hasFV 是否含FeatureVariations表
// 返回: gposScriptData 默认脚本GPOS元数据, map[string]*gposScriptData 分脚本GPOS元数据映射
func parseGPOSMetaTables(gpos []byte, lookupCount int, lookupTypes []uint16, hasFV bool) (gposScriptData, map[string]*gposScriptData) {
	scripts, order := parseScriptList(gpos)
	if len(scripts) == 0 {
		return parseGPOSScriptMeta(gpos, lookupCount, lookupTypes, nil), nil
	}
	byScript := make(map[string]*gposScriptData, len(scripts))
	langDataCache := make(map[int]*gposScriptData)
	scriptDataCache := make(map[int]*gposScriptData)
	getLangData := func(lsOff int, set map[uint16]bool) *gposScriptData {
		if lsOff > 0 {
			if cached, ok := langDataCache[lsOff]; ok {
				return cached
			}
		}
		sd := parseGPOSScriptMeta(gpos, lookupCount, lookupTypes, set)
		p := &sd
		if lsOff > 0 {
			langDataCache[lsOff] = p
		}
		return p
	}
	for _, tag := range order {
		entry := scripts[tag]
		if entry.scriptOff > 0 {
			if cached, ok := scriptDataCache[entry.scriptOff]; ok {
				if cached != nil {
					byScript[tag] = cached
				}
				continue
			}
		}
		sd := *getLangData(entry.defOff, entry.def)
		if len(entry.langSys) > 0 {
			for lTag, lSet := range entry.langSys {
				lsd := getLangData(entry.langOffs[lTag], lSet)
				if !lsd.empty() || (hasFV && len(lSet) > 0) {
					if sd.byLang == nil {
						sd.byLang = make(map[string]*gposScriptData, len(entry.langSys))
					}
					sd.byLang[lTag] = lsd
				}
			}
		}
		if !sd.empty() || len(sd.byLang) > 0 || (hasFV && len(entry.def) > 0) {
			p := &sd
			byScript[tag] = p
			if entry.scriptOff > 0 {
				scriptDataCache[entry.scriptOff] = p
			}
		} else if entry.scriptOff > 0 {
			scriptDataCache[entry.scriptOff] = nil
		}
	}
	var def gposScriptData
	for _, cand := range []string{"DFLT", "dflt", "latn"} {
		if sd := byScript[cand]; sd != nil && (!sd.empty() || len(sd.byLang) > 0 || hasFV) {
			def = *sd
			break
		}
	}
	if def.empty() && len(def.byLang) == 0 && len(order) > 0 {
		for _, tag := range order {
			if sd := byScript[tag]; sd != nil && (!sd.empty() || len(sd.byLang) > 0 || hasFV) {
				def = *sd
				break
			}
		}
	}
	return def, byScript
}

// parseGPOSPairSubtable 解析单个GPOS PairPos Format 1或Format 2子表
// 入参: sub PairPos子表原始字节切片
// 返回: gposPairSubtable 解析后的PairPos子表, bool 是否解析成功
func parseGPOSPairSubtable(sub []byte) (gposPairSubtable, bool) {
	if len(sub) < 10 {
		return gposPairSubtable{}, false
	}
	format := binary.BigEndian.Uint16(sub[0:2])
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	if covOff >= len(sub) {
		return gposPairSubtable{}, false
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return gposPairSubtable{}, false
	}
	vf1 := binary.BigEndian.Uint16(sub[4:6])
	vf2 := binary.BigEndian.Uint16(sub[6:8])
	vr1Size := valueRecordSize(vf1)
	vr2Size := valueRecordSize(vf2)
	switch format {
	case 1:
		psCount := int(binary.BigEndian.Uint16(sub[8:10]))
		if 10+psCount*2 > len(sub) {
			return gposPairSubtable{}, false
		}
		offs := make([]uint16, psCount)
		for i := 0; i < psCount; i++ {
			offs[i] = binary.BigEndian.Uint16(sub[10+i*2:])
		}
		return gposPairSubtable{
			format: 1,
			f1: gposPairFormat1{
				cov:          cov,
				valueFormat1: vf1,
				valueFormat2: vf2,
				vr1Size:      vr1Size,
				vr2Size:      vr2Size,
				raw:          sub,
				pairSetOffs:  offs,
			},
		}, true
	case 2:
		if len(sub) < 16 {
			return gposPairSubtable{}, false
		}
		cd1Off := int(binary.BigEndian.Uint16(sub[8:10]))
		cd2Off := int(binary.BigEndian.Uint16(sub[10:12]))
		c1Count := int(binary.BigEndian.Uint16(sub[12:14]))
		c2Count := int(binary.BigEndian.Uint16(sub[14:16]))
		if cd1Off >= len(sub) || cd2Off >= len(sub) || c1Count <= 0 || c2Count <= 0 {
			return gposPairSubtable{}, false
		}
		cd1, ok1 := parseClassDef(sub[cd1Off:])
		cd2, ok2 := parseClassDef(sub[cd2Off:])
		if !ok1 || !ok2 {
			return gposPairSubtable{}, false
		}
		recSize := vr1Size + vr2Size
		need := uint64(c1Count) * uint64(c2Count) * uint64(recSize)
		if uint64(16)+need > uint64(len(sub)) {
			return gposPairSubtable{}, false
		}
		return gposPairSubtable{
			format: 2,
			f2: gposPairFormat2{
				cov:          cov,
				valueFormat1: vf1,
				valueFormat2: vf2,
				vr1Size:      vr1Size,
				vr2Size:      vr2Size,
				classDef1:    cd1,
				classDef2:    cd2,
				class1Count:  c1Count,
				class2Count:  c2Count,
				raw:          sub,
				records:      sub[16 : 16+int(need)],
			},
		}, true
	}
	return gposPairSubtable{}, false
}

// parseGPOSAnchor 解析OpenType Anchor表(Format 1/2/3)的XY设计坐标及Format 3可变索引
// 入参: data 父表原始字节切片, offset Anchor相对偏移
// 返回: gposAnchor 解析后的锚点坐标结构
func parseGPOSAnchor(data []byte, offset int) gposAnchor {
	if offset <= 0 || offset+6 > len(data) {
		return gposAnchor{}
	}
	format := binary.BigEndian.Uint16(data[offset : offset+2])
	if format < 1 || format > 3 {
		return gposAnchor{}
	}
	a := gposAnchor{
		x:  int16(binary.BigEndian.Uint16(data[offset+2 : offset+4])),
		y:  int16(binary.BigEndian.Uint16(data[offset+4 : offset+6])),
		ok: true,
	}
	if format == 3 && offset+10 <= len(data) {
		anc := data[offset:]
		a.xVar = parseVariationIndex(anc, int(binary.BigEndian.Uint16(anc[6:8])))
		a.yVar = parseVariationIndex(anc, int(binary.BigEndian.Uint16(anc[8:10])))
	}
	return a
}

// parseGPOSMarkAttachSubtableWithBudget 解析GPOS LookupType 4/5/6附标定位子表并按偏移缓存与安全预算防御放大
// 入参: sub 附标定位子表原始字节切片, lookupType GPOS查找表类型（4/5/6）, budget 共享解析安全预算
// 返回: gposMarkAttachSubtable 解析后的附标定位子表, bool 是否解析成功
func parseGPOSMarkAttachSubtableWithBudget(sub []byte, lookupType uint16, budget *otParseBudget) (gposMarkAttachSubtable, bool) {
	if len(sub) < 12 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return gposMarkAttachSubtable{}, false
	}
	markCovOff := int(binary.BigEndian.Uint16(sub[2:4]))
	baseCovOff := int(binary.BigEndian.Uint16(sub[4:6]))
	classCount := int(binary.BigEndian.Uint16(sub[6:8]))
	markArrOff := int(binary.BigEndian.Uint16(sub[8:10]))
	baseArrOff := int(binary.BigEndian.Uint16(sub[10:12]))
	if classCount <= 0 || markCovOff >= len(sub) || baseCovOff >= len(sub) || markArrOff+2 > len(sub) || baseArrOff+2 > len(sub) {
		return gposMarkAttachSubtable{}, false
	}
	markCov, ok1 := parseCoverage(sub[markCovOff:])
	baseCov, ok2 := parseCoverage(sub[baseCovOff:])
	if !ok1 || !ok2 {
		return gposMarkAttachSubtable{}, false
	}
	markArr := sub[markArrOff:]
	markCount := int(binary.BigEndian.Uint16(markArr[0:2]))
	if 2+markCount*4 > len(markArr) {
		return gposMarkAttachSubtable{}, false
	}
	if !budget.consume(coverageUnits(markCov) + coverageUnits(baseCov) + markCount) {
		return gposMarkAttachSubtable{}, false
	}
	marks := make([]gposMarkRecord, markCount)
	for i := 0; i < markCount; i++ {
		cls := binary.BigEndian.Uint16(markArr[2+i*4:])
		aOff := int(binary.BigEndian.Uint16(markArr[4+i*4:]))
		marks[i] = gposMarkRecord{class: cls, anchor: parseGPOSAnchor(markArr, aOff)}
	}
	baseArr := sub[baseArrOff:]
	baseCount := int(binary.BigEndian.Uint16(baseArr[0:2]))
	if lookupType == gposTypeMarkToLigature {
		if 2+baseCount*2 > len(baseArr) || !budget.consume(baseCount) {
			return gposMarkAttachSubtable{}, false
		}
		ligAnchors := make([][][]gposAnchor, baseCount)
		laCache := make(map[int][][]gposAnchor)
		for i := 0; i < baseCount; i++ {
			laOff := int(binary.BigEndian.Uint16(baseArr[2+i*2:]))
			if laOff+2 > len(baseArr) {
				continue
			}
			if cached, ok := laCache[laOff]; ok {
				ligAnchors[i] = cached
				continue
			}
			ligAttach := baseArr[laOff:]
			compCount := int(binary.BigEndian.Uint16(ligAttach[0:2]))
			if compCount <= 0 || uint64(2)+uint64(compCount)*uint64(classCount)*2 > uint64(len(ligAttach)) {
				laCache[laOff] = nil
				continue
			}
			totalAnchors := uint64(compCount) * uint64(classCount)
			if totalAnchors > uint64(maxOTParseUnits) || !budget.consume(int(totalAnchors)) {
				return gposMarkAttachSubtable{}, false
			}
			comps := make([][]gposAnchor, compCount)
			for c := 0; c < compCount; c++ {
				row := make([]gposAnchor, classCount)
				for cls := 0; cls < classCount; cls++ {
					aOff := int(binary.BigEndian.Uint16(ligAttach[2+(c*classCount+cls)*2:]))
					row[cls] = parseGPOSAnchor(ligAttach, aOff)
				}
				comps[c] = row
			}
			laCache[laOff] = comps
			ligAnchors[i] = comps
		}
		return gposMarkAttachSubtable{
			lookupType: lookupType,
			markCov:    markCov,
			baseCov:    baseCov,
			marks:      marks,
			ligAnchors: ligAnchors,
		}, true
	}
	if uint64(2)+uint64(baseCount)*uint64(classCount)*2 > uint64(len(baseArr)) {
		return gposMarkAttachSubtable{}, false
	}
	totalAnchors := uint64(baseCount) * uint64(classCount)
	if totalAnchors > uint64(maxOTParseUnits) || !budget.consume(int(totalAnchors)) {
		return gposMarkAttachSubtable{}, false
	}
	baseAnchors := make([][]gposAnchor, baseCount)
	for i := 0; i < baseCount; i++ {
		row := make([]gposAnchor, classCount)
		for cls := 0; cls < classCount; cls++ {
			aOff := int(binary.BigEndian.Uint16(baseArr[2+(i*classCount+cls)*2:]))
			row[cls] = parseGPOSAnchor(baseArr, aOff)
		}
		baseAnchors[i] = row
	}
	return gposMarkAttachSubtable{
		lookupType: lookupType,
		markCov:    markCov,
		baseCov:    baseCov,
		marks:      marks,
		baseAnchor: baseAnchors,
	}, true
}

// parseGPOSMarkAttachSubtable 解析GPOS LookupType 4/5/6附标定位子表并完整保留连字多分量锚点
// 入参: sub 附标定位子表原始字节切片, lookupType GPOS查找表类型（4/5/6）
// 返回: gposMarkAttachSubtable 解析后的附标定位子表, bool 是否解析成功
func parseGPOSMarkAttachSubtable(sub []byte, lookupType uint16) (gposMarkAttachSubtable, bool) {
	return parseGPOSMarkAttachSubtableWithBudget(sub, lookupType, newOTParseBudget())
}

// newGSUBParseCtx 创建共享安全预算与子表偏移去重缓存的GSUB查找表解析上下文
// 返回: *gsubParseCtx 初始化后的GSUB解析上下文
func newGSUBParseCtx() *gsubParseCtx {
	return &gsubParseCtx{
		budget:      newOTParseBudget(),
		lookupCache: make(map[int]otGSUBLookup),
		singleCache: make(map[int]map[uint16]uint16),
		multCache:   make(map[int]map[uint16][]uint16),
		altCache:    make(map[int]map[uint16][]uint16),
		ligCache:    make(map[int]map[uint16][]otLigatureRule),
		ctxCache:    make(map[int]otCtxEntry),
		chainCache:  make(map[int]otCtxEntry),
		revCache:    make(map[int]gsubRevEntry),
	}
}

// parseGSUBScriptMeta 按指定Feature白名单轻量提取单脚本GSUB特征查找表索引，不解析任何Lookup子表
// 入参: gsub GSUB表原始字节切片, lookupCount GSUB查找表总数, allowedFeatures 允许的Feature索引白名单
// 返回: gsubScriptData 单脚本轻量GSUB特征索引集合
func parseGSUBScriptMeta(gsub []byte, lookupCount int, allowedFeatures map[uint16]bool) gsubScriptData {
	sd := gsubScriptData{allowedFeatures: allowedFeatures}
	sd.features = collectFeatureLookupMap(gsub, allowedFeatures, gsubTrackedFeatures, lookupCount)
	if len(sd.features) == 0 {
		return sd
	}
	sd.ligLookups = mergeFeatureLookups(sd.features, "rlig", "liga")
	return sd
}

// parseGSUBMetaTables 轻量解析GSUB的ScriptList与FeatureList索引表，不触发Lookup子表解析
// 入参: gsub GSUB表原始字节切片, lookupCount GSUB查找表总数, hasFV 是否含FeatureVariations表
// 返回: gsubScriptData 默认脚本GSUB元数据, map[string]*gsubScriptData 分脚本GSUB元数据映射
func parseGSUBMetaTables(gsub []byte, lookupCount int, hasFV bool) (gsubScriptData, map[string]*gsubScriptData) {
	scripts, order := parseScriptList(gsub)
	if len(scripts) == 0 {
		return parseGSUBScriptMeta(gsub, lookupCount, nil), nil
	}
	byScript := make(map[string]*gsubScriptData, len(scripts))
	langDataCache := make(map[int]*gsubScriptData)
	scriptDataCache := make(map[int]*gsubScriptData)
	getLangData := func(lsOff int, set map[uint16]bool) *gsubScriptData {
		if lsOff > 0 {
			if cached, ok := langDataCache[lsOff]; ok {
				return cached
			}
		}
		sd := parseGSUBScriptMeta(gsub, lookupCount, set)
		p := &sd
		if lsOff > 0 {
			langDataCache[lsOff] = p
		}
		return p
	}
	for _, tag := range order {
		entry := scripts[tag]
		if entry.scriptOff > 0 {
			if cached, ok := scriptDataCache[entry.scriptOff]; ok {
				if cached != nil {
					byScript[tag] = cached
				}
				continue
			}
		}
		sd := *getLangData(entry.defOff, entry.def)
		if len(entry.langSys) > 0 {
			for lTag, lSet := range entry.langSys {
				lsd := getLangData(entry.langOffs[lTag], lSet)
				if !lsd.empty() || (hasFV && len(lSet) > 0) {
					if sd.byLang == nil {
						sd.byLang = make(map[string]*gsubScriptData, len(entry.langSys))
					}
					sd.byLang[lTag] = lsd
				}
			}
		}
		if !sd.empty() || len(sd.byLang) > 0 || (hasFV && len(entry.def) > 0) {
			p := &sd
			byScript[tag] = p
			if entry.scriptOff > 0 {
				scriptDataCache[entry.scriptOff] = p
			}
		} else if entry.scriptOff > 0 {
			scriptDataCache[entry.scriptOff] = nil
		}
	}
	var def gsubScriptData
	for _, cand := range []string{"DFLT", "dflt", "latn"} {
		if sd := byScript[cand]; sd != nil && (!sd.empty() || len(sd.byLang) > 0 || hasFV) {
			def = *sd
			break
		}
	}
	if def.empty() && len(def.byLang) == 0 {
		for _, tag := range order {
			if sd := byScript[tag]; sd != nil && (!sd.empty() || len(sd.byLang) > 0 || hasFV) {
				def = *sd
				break
			}
		}
	}
	return def, byScript
}

// parseGSUBSingleSubstWithBudget 解析GSUB SingleSubst Format 1与Format 2并受安全预算约束写入映射表
// 入参: sub SingleSubst子表原始字节切片, dst 目标单替换映射表, overwrite 冲突时是否覆盖已有映射, budget 共享解析安全预算
func parseGSUBSingleSubstWithBudget(sub []byte, dst map[uint16]uint16, overwrite bool, budget *otParseBudget) {
	if len(sub) < 6 {
		return
	}
	format := binary.BigEndian.Uint16(sub[0:2])
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	if covOff >= len(sub) {
		return
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok || !budget.consume(coverageUnits(cov)) {
		return
	}
	set := func(gid, repl uint16) bool {
		if _, exists := dst[gid]; !exists {
			if !budget.consume(1) {
				return false
			}
			dst[gid] = repl
		} else if overwrite {
			dst[gid] = repl
		}
		return true
	}
	switch format {
	case 1:
		delta := int16(binary.BigEndian.Uint16(sub[4:6]))
		cov.forEachUntil(func(gid uint16, _ int) bool {
			return set(gid, uint16(int32(gid)+int32(delta)))
		})
	case 2:
		count := int(binary.BigEndian.Uint16(sub[4:6]))
		if 6+count*2 > len(sub) {
			return
		}
		cov.forEachUntil(func(gid uint16, covIdx int) bool {
			if covIdx < count {
				return set(gid, binary.BigEndian.Uint16(sub[6+covIdx*2:]))
			}
			return true
		})
	}
}

// parseGSUBMultipleSubstWithBudget 解析GSUB MultipleSubst Format 1一对多分解替换表并按偏移缓存与预算防御放大
// 入参: sub MultipleSubst子表原始字节切片, dst 目标一对多分解映射表, budget 共享解析安全预算
func parseGSUBMultipleSubstWithBudget(sub []byte, dst map[uint16][]uint16, budget *otParseBudget) {
	if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	seqCount := int(binary.BigEndian.Uint16(sub[4:6]))
	if covOff >= len(sub) || 6+seqCount*2 > len(sub) {
		return
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok || !budget.consume(coverageUnits(cov)) {
		return
	}
	seqCache := make(map[int][]uint16)
	cov.forEachUntil(func(gid uint16, covIdx int) bool {
		if covIdx >= seqCount {
			return true
		}
		if _, exists := dst[gid]; exists {
			return true
		}
		sOff := int(binary.BigEndian.Uint16(sub[6+covIdx*2:]))
		if sOff+2 > len(sub) {
			return true
		}
		seq, cached := seqCache[sOff]
		if !cached {
			cnt := int(binary.BigEndian.Uint16(sub[sOff : sOff+2]))
			if cnt <= 0 || sOff+2+cnt*2 > len(sub) {
				seqCache[sOff] = nil
				return true
			}
			if !budget.consume(cnt) {
				return false
			}
			seq = make([]uint16, cnt)
			for i := 0; i < cnt; i++ {
				seq[i] = binary.BigEndian.Uint16(sub[sOff+2+i*2:])
			}
			seqCache[sOff] = seq
		}
		if len(seq) == 0 {
			return true
		}
		if !budget.consume(1) {
			return false
		}
		dst[gid] = seq
		return true
	})
}

// parseGSUBAlternateSubstWithBudget 解析GSUB Type 3 AlternateSubst Format 1候选替代字形表并按偏移缓存与预算防御放大
// 入参: sub AlternateSubst子表原始字节切片, dst 目标候选替代映射表, budget 共享解析安全预算
func parseGSUBAlternateSubstWithBudget(sub []byte, dst map[uint16][]uint16, budget *otParseBudget) {
	if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	setCount := int(binary.BigEndian.Uint16(sub[4:6]))
	if covOff >= len(sub) || 6+setCount*2 > len(sub) {
		return
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok || !budget.consume(coverageUnits(cov)) {
		return
	}
	altCache := make(map[int][]uint16)
	cov.forEachUntil(func(gid uint16, covIdx int) bool {
		if covIdx >= setCount {
			return true
		}
		if _, exists := dst[gid]; exists {
			return true
		}
		aOff := int(binary.BigEndian.Uint16(sub[6+covIdx*2:]))
		if aOff+2 > len(sub) {
			return true
		}
		alts, cached := altCache[aOff]
		if !cached {
			cnt := int(binary.BigEndian.Uint16(sub[aOff : aOff+2]))
			if cnt <= 0 || aOff+2+cnt*2 > len(sub) {
				altCache[aOff] = nil
				return true
			}
			if !budget.consume(cnt) {
				return false
			}
			alts = make([]uint16, cnt)
			for i := 0; i < cnt; i++ {
				alts[i] = binary.BigEndian.Uint16(sub[aOff+2+i*2:])
			}
			altCache[aOff] = alts
		}
		if len(alts) == 0 {
			return true
		}
		if !budget.consume(1) {
			return false
		}
		dst[gid] = alts
		return true
	})
}

// parseGSUBReverseChainSubstWithBudget 解析GSUB Type 8 ReverseChainingContextSingle子表并按Coverage偏移缓存与预算防御放大
// 入参: sub ReverseChainingContextSingle子表原始字节切片, budget 共享解析安全预算
// 返回: otReverseChainRule 解析后的逆向链式规则, bool 是否解析成功
func parseGSUBReverseChainSubstWithBudget(sub []byte, budget *otParseBudget) (otReverseChainRule, bool) {
	if len(sub) < 10 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return otReverseChainRule{}, false
	}
	covCache := make(map[int]otCoverage)
	getCov := func(off int) (otCoverage, bool) {
		if c, ok := covCache[off]; ok {
			return c, true
		}
		if off >= len(sub) {
			return otCoverage{}, false
		}
		c, ok := parseCoverage(sub[off:])
		if !ok || !budget.consume(coverageUnits(c)) {
			return otCoverage{}, false
		}
		covCache[off] = c
		return c, true
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	inCov, ok := getCov(covOff)
	if !ok {
		return otReverseChainRule{}, false
	}
	pos := 4
	btCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
	pos += 2
	if pos+btCnt*2+2 > len(sub) || !budget.consume(btCnt) {
		return otReverseChainRule{}, false
	}
	btCovs := make([]otCoverage, btCnt)
	for i := 0; i < btCnt; i++ {
		off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
		c, cok := getCov(off)
		if !cok {
			return otReverseChainRule{}, false
		}
		btCovs[i] = c
	}
	pos += btCnt * 2
	laCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
	pos += 2
	if pos+laCnt*2+2 > len(sub) || !budget.consume(laCnt) {
		return otReverseChainRule{}, false
	}
	laCovs := make([]otCoverage, laCnt)
	for i := 0; i < laCnt; i++ {
		off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
		c, cok := getCov(off)
		if !cok {
			return otReverseChainRule{}, false
		}
		laCovs[i] = c
	}
	pos += laCnt * 2
	glyphCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
	pos += 2
	if glyphCnt <= 0 || pos+glyphCnt*2 > len(sub) || !budget.consume(glyphCnt) {
		return otReverseChainRule{}, false
	}
	substs := make([]uint16, glyphCnt)
	for i := 0; i < glyphCnt; i++ {
		substs[i] = binary.BigEndian.Uint16(sub[pos+i*2:])
	}
	return otReverseChainRule{
		inputCov:     inCov,
		backtrackCov: btCovs,
		lookaheadCov: laCovs,
		substitutes:  substs,
	}, true
}

// parseGSUBReverseChainSubst 解析GSUB Type 8 ReverseChainingContextSingle Format 1逆向链式单替换子表
// 入参: sub ReverseChainingContextSingle子表原始字节切片
// 返回: otReverseChainRule 解析后的逆向链式规则, bool 是否解析成功
func parseGSUBReverseChainSubst(sub []byte) (otReverseChainRule, bool) {
	return parseGSUBReverseChainSubstWithBudget(sub, newOTParseBudget())
}

// parseGSUBLigatureSubstWithBudget 解析GSUB LigatureSubst Format 1并按LigatureSet/Ligature偏移缓存去重与预算防御放大
// 入参: sub LigatureSubst子表原始字节切片, dst 目标连字规则映射表, budget 共享解析安全预算
func parseGSUBLigatureSubstWithBudget(sub []byte, dst map[uint16][]otLigatureRule, budget *otParseBudget) {
	if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	setCount := int(binary.BigEndian.Uint16(sub[4:6]))
	if covOff >= len(sub) || 6+setCount*2 > len(sub) {
		return
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok || !budget.consume(coverageUnits(cov)) {
		return
	}
	lsCache := make(map[int][]otLigatureRule)
	dirty := make(map[uint16]bool)
	cov.forEachUntil(func(firstGID uint16, covIdx int) bool {
		if covIdx >= setCount {
			return true
		}
		lsOff := int(binary.BigEndian.Uint16(sub[6+covIdx*2:]))
		if lsOff+2 > len(sub) {
			return true
		}
		rules, cached := lsCache[lsOff]
		if !cached {
			ls := sub[lsOff:]
			ligCount := int(binary.BigEndian.Uint16(ls[0:2]))
			if 2+ligCount*2 > len(ls) {
				lsCache[lsOff] = nil
				return true
			}
			var seenLig map[int]bool
			if ligCount > 1 {
				seenLig = make(map[int]bool)
			}
			for i := 0; i < ligCount; i++ {
				ligOff := int(binary.BigEndian.Uint16(ls[2+i*2:]))
				if ligOff+4 > len(ls) {
					continue
				}
				if seenLig != nil {
					if seenLig[ligOff] {
						continue
					}
					seenLig[ligOff] = true
				}
				lig := ls[ligOff:]
				ligGID := binary.BigEndian.Uint16(lig[0:2])
				compCount := int(binary.BigEndian.Uint16(lig[2:4]))
				if compCount < 2 || 4+(compCount-1)*2 > len(lig) {
					continue
				}
				if !budget.consumeRules(1) || !budget.consume(compCount-1) {
					return false
				}
				comps := make([]uint16, compCount-1)
				for j := 0; j < compCount-1; j++ {
					comps[j] = binary.BigEndian.Uint16(lig[4+j*2:])
				}
				rules = append(rules, otLigatureRule{components: comps, ligGID: ligGID})
			}
			lsCache[lsOff] = rules
		}
		if len(rules) == 0 {
			return true
		}
		if existing, exists := dst[firstGID]; !exists {
			if !budget.consume(1) {
				return false
			}
			dst[firstGID] = rules
		} else {
			if !budget.consumeRules(len(rules)) {
				return false
			}
			if !dirty[firstGID] {
				cp := make([]otLigatureRule, len(existing), len(existing)+len(rules))
				copy(cp, existing)
				existing = cp
				dirty[firstGID] = true
			}
			dst[firstGID] = append(existing, rules...)
		}
		return true
	})
}

// parseSeqLookupRecords 从字节切片指定位置解析OpenType SequenceLookupRecord数组
// 入参: data 源字节切片, off 起始字节偏移, count 记录数量
// 返回: []otSeqLookupRecord 解析后的嵌套查找记录切片, bool 是否未越界
func parseSeqLookupRecords(data []byte, off, count int) ([]otSeqLookupRecord, bool) {
	if count < 0 || off+count*4 > len(data) {
		return nil, false
	}
	if count == 0 {
		return nil, true
	}
	recs := make([]otSeqLookupRecord, count)
	for i := 0; i < count; i++ {
		recs[i] = otSeqLookupRecord{
			seqIndex:    binary.BigEndian.Uint16(data[off+i*4:]),
			lookupIndex: binary.BigEndian.Uint16(data[off+i*4+2:]),
		}
	}
	return recs, true
}

// parseContextRuleSetTemplates 按偏移去重解析单个SequenceRuleSet或ClassSequenceRuleSet规则模板列表
// 入参: rs RuleSet起始字节切片, budget 共享解析安全预算
// 返回: []otContextRuleTemplate 共享模板列表, bool 未超预算为true
func parseContextRuleSetTemplates(rs []byte, budget *otParseBudget) ([]otContextRuleTemplate, bool) {
	if len(rs) < 2 {
		return nil, true
	}
	rCnt := int(binary.BigEndian.Uint16(rs[0:2]))
	if 2+rCnt*2 > len(rs) {
		return nil, true
	}
	var seenROff map[int]bool
	if rCnt > 1 {
		seenROff = make(map[int]bool)
	}
	var tmpls []otContextRuleTemplate
	for i := 0; i < rCnt; i++ {
		rOff := int(binary.BigEndian.Uint16(rs[2+i*2:]))
		if rOff+4 > len(rs) {
			continue
		}
		if seenROff != nil {
			if seenROff[rOff] {
				continue
			}
			seenROff[rOff] = true
		}
		rule := rs[rOff:]
		gCnt := int(binary.BigEndian.Uint16(rule[0:2]))
		recCnt := int(binary.BigEndian.Uint16(rule[2:4]))
		if gCnt < 1 || 4+(gCnt-1)*2+recCnt*4 > len(rule) {
			continue
		}
		if !budget.consume(gCnt - 1 + recCnt) {
			return tmpls, false
		}
		var tail []uint16
		if gCnt > 1 {
			tail = make([]uint16, gCnt-1)
			for j := 0; j < gCnt-1; j++ {
				tail[j] = binary.BigEndian.Uint16(rule[4+j*2:])
			}
		}
		recs, rok := parseSeqLookupRecords(rule, 4+(gCnt-1)*2, recCnt)
		if !rok {
			continue
		}
		tmpls = append(tmpls, otContextRuleTemplate{inputTail: tail, records: recs})
	}
	return tmpls, true
}

// parseContextRulesWithBudget 解析GSUB Type 5或GPOS Type 7的SequenceContext规则并按偏移缓存与预算防御放大
// 入参: sub SequenceContext子表原始字节切片, budget 共享解析安全预算
// 返回: []otContextRule 解析后的上下文规则列表
func parseContextRulesWithBudget(sub []byte, budget *otParseBudget) []otContextRule {
	if len(sub) < 6 {
		return nil
	}
	format := binary.BigEndian.Uint16(sub[0:2])
	switch format {
	case 1:
		covOff := int(binary.BigEndian.Uint16(sub[2:4]))
		setCnt := int(binary.BigEndian.Uint16(sub[4:6]))
		if covOff >= len(sub) || 6+setCnt*2 > len(sub) {
			return nil
		}
		cov, ok := parseCoverage(sub[covOff:])
		if !ok || !budget.consume(coverageUnits(cov)) {
			return nil
		}
		rsCache := make(map[int][]otContextRuleTemplate)
		var out []otContextRule
		cov.forEachUntil(func(firstGID uint16, covIdx int) bool {
			if covIdx >= setCnt {
				return true
			}
			rsOff := int(binary.BigEndian.Uint16(sub[6+covIdx*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				return true
			}
			tmpls, cached := rsCache[rsOff]
			if !cached {
				var okBudget bool
				tmpls, okBudget = parseContextRuleSetTemplates(sub[rsOff:], budget)
				rsCache[rsOff] = tmpls
				if !okBudget {
					return false
				}
			}
			for _, tm := range tmpls {
				gCnt := 1 + len(tm.inputTail)
				if !budget.consumeRules(1) || !budget.consume(gCnt) {
					return false
				}
				inIDs := make([]uint16, gCnt)
				inIDs[0] = firstGID
				copy(inIDs[1:], tm.inputTail)
				out = append(out, otContextRule{mode: otMatchGlyph, inputIDs: inIDs, records: tm.records})
			}
			return true
		})
		return out
	case 2:
		if len(sub) < 8 {
			return nil
		}
		covOff := int(binary.BigEndian.Uint16(sub[2:4]))
		cdOff := int(binary.BigEndian.Uint16(sub[4:6]))
		setCnt := int(binary.BigEndian.Uint16(sub[6:8]))
		if covOff >= len(sub) || cdOff >= len(sub) || 8+setCnt*2 > len(sub) {
			return nil
		}
		cov, ok1 := parseCoverage(sub[covOff:])
		cd, ok2 := parseClassDef(sub[cdOff:])
		if !ok1 || !ok2 || !budget.consume(coverageUnits(cov)+1) {
			return nil
		}
		rsCache := make(map[int][]otContextRuleTemplate)
		var out []otContextRule
		for cls := 0; cls < setCnt; cls++ {
			rsOff := int(binary.BigEndian.Uint16(sub[8+cls*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				continue
			}
			tmpls, cached := rsCache[rsOff]
			if !cached {
				var okBudget bool
				tmpls, okBudget = parseContextRuleSetTemplates(sub[rsOff:], budget)
				rsCache[rsOff] = tmpls
				if !okBudget {
					return out
				}
			}
			for _, tm := range tmpls {
				gCnt := 1 + len(tm.inputTail)
				if !budget.consumeRules(1) || !budget.consume(gCnt) {
					return out
				}
				inIDs := make([]uint16, gCnt)
				inIDs[0] = uint16(cls)
				copy(inIDs[1:], tm.inputTail)
				out = append(out, otContextRule{mode: otMatchClass, firstCov: cov, inputClassDef: cd, inputIDs: inIDs, records: tm.records})
			}
		}
		return out
	case 3:
		inCnt := int(binary.BigEndian.Uint16(sub[2:4]))
		recCnt := int(binary.BigEndian.Uint16(sub[4:6]))
		if inCnt <= 0 || 6+inCnt*2+recCnt*4 > len(sub) {
			return nil
		}
		if !budget.consumeRules(1) || !budget.consume(inCnt+recCnt) {
			return nil
		}
		covCache := make(map[int]otCoverage)
		inputs := make([]otCoverage, inCnt)
		for i := 0; i < inCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[6+i*2:]))
			if c, cached := covCache[off]; cached {
				inputs[i] = c
				continue
			}
			if off >= len(sub) {
				return nil
			}
			c, ok := parseCoverage(sub[off:])
			if !ok || !budget.consume(coverageUnits(c)) {
				return nil
			}
			covCache[off] = c
			inputs[i] = c
		}
		recs, rok := parseSeqLookupRecords(sub, 6+inCnt*2, recCnt)
		if !rok {
			return nil
		}
		return []otContextRule{{mode: otMatchCoverage, inputCov: inputs, records: recs}}
	}
	return nil
}

// parseContextRules 解析GSUB Type 5或GPOS Type 7的SequenceContext Format 1/2/3规则
// 入参: sub SequenceContext子表原始字节切片
// 返回: []otContextRule 解析后的上下文规则列表
func parseContextRules(sub []byte) []otContextRule {
	return parseContextRulesWithBudget(sub, newOTParseBudget())
}

// parseChainedIDRule 解析ChainedSequenceRule或ChainedClassSequenceRule的共享四段ID序列及嵌套查找记录
// 入参: rule 规则字节切片, firstID 首输入字形编号或类别编号
// 返回: []uint16 回溯ID列表, []uint16 输入ID列表, []uint16 前瞻ID列表, []otSeqLookupRecord 嵌套查找记录, bool 是否合法
func parseChainedIDRule(rule []byte, firstID uint16) (bt, in, la []uint16, recs []otSeqLookupRecord, ok bool) {
	pos := 0
	if pos+2 > len(rule) {
		return nil, nil, nil, nil, false
	}
	btCnt := int(binary.BigEndian.Uint16(rule[pos : pos+2]))
	pos += 2
	if pos+btCnt*2+2 > len(rule) {
		return nil, nil, nil, nil, false
	}
	if btCnt > 0 {
		bt = make([]uint16, btCnt)
		for i := 0; i < btCnt; i++ {
			bt[i] = binary.BigEndian.Uint16(rule[pos+i*2:])
		}
	}
	pos += btCnt * 2
	inCnt := int(binary.BigEndian.Uint16(rule[pos : pos+2]))
	pos += 2
	if inCnt < 1 || pos+(inCnt-1)*2+2 > len(rule) {
		return nil, nil, nil, nil, false
	}
	in = make([]uint16, inCnt)
	in[0] = firstID
	for i := 1; i < inCnt; i++ {
		in[i] = binary.BigEndian.Uint16(rule[pos+(i-1)*2:])
	}
	pos += (inCnt - 1) * 2
	laCnt := int(binary.BigEndian.Uint16(rule[pos : pos+2]))
	pos += 2
	if pos+laCnt*2+2 > len(rule) {
		return nil, nil, nil, nil, false
	}
	if laCnt > 0 {
		la = make([]uint16, laCnt)
		for i := 0; i < laCnt; i++ {
			la[i] = binary.BigEndian.Uint16(rule[pos+i*2:])
		}
	}
	pos += laCnt * 2
	recCnt := int(binary.BigEndian.Uint16(rule[pos : pos+2]))
	pos += 2
	recs, rok := parseSeqLookupRecords(rule, pos, recCnt)
	if !rok {
		return nil, nil, nil, nil, false
	}
	return bt, in, la, recs, true
}

// parseChainedRuleSetTemplates 按偏移去重解析单个ChainedSequenceRuleSet或ChainedClassSequenceRuleSet规则模板列表
// 入参: rs RuleSet起始字节切片, budget 共享解析安全预算
// 返回: []otContextRuleTemplate 共享模板列表, bool 未超预算为true
func parseChainedRuleSetTemplates(rs []byte, budget *otParseBudget) ([]otContextRuleTemplate, bool) {
	if len(rs) < 2 {
		return nil, true
	}
	rCnt := int(binary.BigEndian.Uint16(rs[0:2]))
	if 2+rCnt*2 > len(rs) {
		return nil, true
	}
	var seenROff map[int]bool
	if rCnt > 1 {
		seenROff = make(map[int]bool)
	}
	var tmpls []otContextRuleTemplate
	for i := 0; i < rCnt; i++ {
		rOff := int(binary.BigEndian.Uint16(rs[2+i*2:]))
		if rOff >= len(rs) {
			continue
		}
		if seenROff != nil {
			if seenROff[rOff] {
				continue
			}
			seenROff[rOff] = true
		}
		bt, in, la, recs, rok := parseChainedIDRule(rs[rOff:], 0)
		if !rok {
			continue
		}
		if !budget.consume(len(bt) + len(in) - 1 + len(la) + len(recs)) {
			return tmpls, false
		}
		var tail []uint16
		if len(in) > 1 {
			tail = in[1:]
		}
		tmpls = append(tmpls, otContextRuleTemplate{
			backtrackIDs: bt,
			inputTail:    tail,
			lookaheadIDs: la,
			records:      recs,
		})
	}
	return tmpls, true
}

// parseChainingContextRulesWithBudget 解析GSUB Type 6或GPOS Type 8的ChainedSequenceContext规则并按偏移缓存与预算防御放大
// 入参: sub ChainedSequenceContext子表原始字节切片, budget 共享解析安全预算
// 返回: []otContextRule 解析后的链式上下文规则列表
func parseChainingContextRulesWithBudget(sub []byte, budget *otParseBudget) []otContextRule {
	if len(sub) < 6 {
		return nil
	}
	format := binary.BigEndian.Uint16(sub[0:2])
	switch format {
	case 1:
		covOff := int(binary.BigEndian.Uint16(sub[2:4]))
		setCnt := int(binary.BigEndian.Uint16(sub[4:6]))
		if covOff >= len(sub) || 6+setCnt*2 > len(sub) {
			return nil
		}
		cov, ok := parseCoverage(sub[covOff:])
		if !ok || !budget.consume(coverageUnits(cov)) {
			return nil
		}
		rsCache := make(map[int][]otContextRuleTemplate)
		var out []otContextRule
		cov.forEachUntil(func(firstGID uint16, covIdx int) bool {
			if covIdx >= setCnt {
				return true
			}
			rsOff := int(binary.BigEndian.Uint16(sub[6+covIdx*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				return true
			}
			tmpls, cached := rsCache[rsOff]
			if !cached {
				var okBudget bool
				tmpls, okBudget = parseChainedRuleSetTemplates(sub[rsOff:], budget)
				rsCache[rsOff] = tmpls
				if !okBudget {
					return false
				}
			}
			for _, tm := range tmpls {
				gCnt := 1 + len(tm.inputTail)
				if !budget.consumeRules(1) || !budget.consume(gCnt) {
					return false
				}
				inIDs := make([]uint16, gCnt)
				inIDs[0] = firstGID
				copy(inIDs[1:], tm.inputTail)
				out = append(out, otContextRule{
					mode:         otMatchGlyph,
					backtrackIDs: tm.backtrackIDs,
					inputIDs:     inIDs,
					lookaheadIDs: tm.lookaheadIDs,
					records:      tm.records,
				})
			}
			return true
		})
		return out
	case 2:
		if len(sub) < 12 {
			return nil
		}
		covOff := int(binary.BigEndian.Uint16(sub[2:4]))
		btCDOff := int(binary.BigEndian.Uint16(sub[4:6]))
		inCDOff := int(binary.BigEndian.Uint16(sub[6:8]))
		laCDOff := int(binary.BigEndian.Uint16(sub[8:10]))
		setCnt := int(binary.BigEndian.Uint16(sub[10:12]))
		if covOff >= len(sub) || inCDOff >= len(sub) || 12+setCnt*2 > len(sub) {
			return nil
		}
		cov, ok1 := parseCoverage(sub[covOff:])
		inCD, ok2 := parseClassDef(sub[inCDOff:])
		if !ok1 || !ok2 || !budget.consume(coverageUnits(cov)+1) {
			return nil
		}
		var btCD, laCD otClassDef
		if btCDOff > 0 {
			if btCDOff >= len(sub) {
				return nil
			}
			var bok bool
			btCD, bok = parseClassDef(sub[btCDOff:])
			if !bok {
				return nil
			}
		}
		if laCDOff > 0 {
			if laCDOff >= len(sub) {
				return nil
			}
			var lok bool
			laCD, lok = parseClassDef(sub[laCDOff:])
			if !lok {
				return nil
			}
		}
		rsCache := make(map[int][]otContextRuleTemplate)
		var out []otContextRule
		for cls := 0; cls < setCnt; cls++ {
			rsOff := int(binary.BigEndian.Uint16(sub[12+cls*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				continue
			}
			tmpls, cached := rsCache[rsOff]
			if !cached {
				var okBudget bool
				tmpls, okBudget = parseChainedRuleSetTemplates(sub[rsOff:], budget)
				rsCache[rsOff] = tmpls
				if !okBudget {
					return out
				}
			}
			for _, tm := range tmpls {
				gCnt := 1 + len(tm.inputTail)
				if !budget.consumeRules(1) || !budget.consume(gCnt) {
					return out
				}
				inIDs := make([]uint16, gCnt)
				inIDs[0] = uint16(cls)
				copy(inIDs[1:], tm.inputTail)
				out = append(out, otContextRule{
					mode:              otMatchClass,
					firstCov:          cov,
					backtrackClassDef: btCD,
					inputClassDef:     inCD,
					lookaheadClassDef: laCD,
					backtrackIDs:      tm.backtrackIDs,
					inputIDs:          inIDs,
					lookaheadIDs:      tm.lookaheadIDs,
					records:           tm.records,
				})
			}
		}
		return out
	case 3:
		if len(sub) < 10 {
			return nil
		}
		covCache := make(map[int]otCoverage)
		getCov := func(off int) (otCoverage, bool) {
			if c, ok := covCache[off]; ok {
				return c, true
			}
			if off >= len(sub) {
				return otCoverage{}, false
			}
			c, ok := parseCoverage(sub[off:])
			if !ok || !budget.consume(coverageUnits(c)) {
				return otCoverage{}, false
			}
			covCache[off] = c
			return c, true
		}
		pos := 2
		btCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
		pos += 2
		if pos+btCnt*2+2 > len(sub) || !budget.consume(btCnt) {
			return nil
		}
		bt := make([]otCoverage, btCnt)
		for i := 0; i < btCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
			c, ok := getCov(off)
			if !ok {
				return nil
			}
			bt[i] = c
		}
		pos += btCnt * 2
		inCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
		pos += 2
		if inCnt <= 0 || pos+inCnt*2+2 > len(sub) || !budget.consume(inCnt) {
			return nil
		}
		in := make([]otCoverage, inCnt)
		for i := 0; i < inCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
			c, ok := getCov(off)
			if !ok {
				return nil
			}
			in[i] = c
		}
		pos += inCnt * 2
		laCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
		pos += 2
		if pos+laCnt*2+2 > len(sub) || !budget.consume(laCnt) {
			return nil
		}
		la := make([]otCoverage, laCnt)
		for i := 0; i < laCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
			c, ok := getCov(off)
			if !ok {
				return nil
			}
			la[i] = c
		}
		pos += laCnt * 2
		recCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
		pos += 2
		if !budget.consumeRules(1) || !budget.consume(recCnt) {
			return nil
		}
		recs, rok := parseSeqLookupRecords(sub, pos, recCnt)
		if !rok {
			return nil
		}
		return []otContextRule{{mode: otMatchCoverage, backtrackCov: bt, inputCov: in, lookaheadCov: la, records: recs}}
	}
	return nil
}

// parseChainingContextRules 解析GSUB Type 6或GPOS Type 8的ChainedSequenceContext Format 1/2/3规则
// 入参: sub ChainedSequenceContext子表原始字节切片
// 返回: []otContextRule 解析后的链式上下文规则列表
func parseChainingContextRules(sub []byte) []otContextRule {
	return parseChainingContextRulesWithBudget(sub, newOTParseBudget())
}

// parseVORGTable 解析OpenType VORG竖排原点表
// 入参: vorg VORG表原始字节切片
// 返回: int16 默认竖排原点Y坐标, []otVorgEntry 显式字形竖排原点有序表, bool 是否解析成功
func parseVORGTable(vorg []byte) (int16, []otVorgEntry, bool) {
	if len(vorg) < 8 {
		return 0, nil, false
	}
	if binary.BigEndian.Uint16(vorg[0:2]) != 1 || binary.BigEndian.Uint16(vorg[2:4]) != 0 {
		return 0, nil, false
	}
	defY := int16(binary.BigEndian.Uint16(vorg[4:6]))
	count := int(binary.BigEndian.Uint16(vorg[6:8]))
	if 8+count*4 > len(vorg) {
		return 0, nil, false
	}
	entries := make([]otVorgEntry, count)
	for i := 0; i < count; i++ {
		off := 8 + i*4
		entries[i] = otVorgEntry{
			gid: binary.BigEndian.Uint16(vorg[off:]),
			y:   int16(binary.BigEndian.Uint16(vorg[off+2:])),
		}
	}
	return defY, entries, true
}

// otShapingStepBudget 计算单次GSUB或GPOS整形允许的最大跨递归查找步数预算以防止自指上下文查找指数级耗时或死循环
// 入参: n 当前字形序列长度
// 返回: int 跨递归共享的查找步数预算
func otShapingStepBudget(n int) int {
	if n <= 0 {
		return maxOTShapingStepsMin
	}
	if n > maxOTShapingStepsCap/maxOTShapingStepsPerGlyph {
		return maxOTShapingStepsCap
	}
	budget := n * maxOTShapingStepsPerGlyph
	if budget < maxOTShapingStepsMin {
		return maxOTShapingStepsMin
	}
	if budget > maxOTShapingStepsCap {
		return maxOTShapingStepsCap
	}
	return budget
}

// parseLookup 按共享安全预算与子表偏移缓存解析单个GPOS查找表
// 入参: gpos GPOS表原始字节切片, llOff LookupList表内偏移, idx 查找表索引
// 返回: otGPOSLookup 解析后的单个GPOS查找表
func (ctx *gposParseCtx) parseLookup(gpos []byte, llOff, idx int) otGPOSLookup {
	lOff := llOff + int(binary.BigEndian.Uint16(gpos[llOff+2+idx*2:]))
	if cached, ok := ctx.lookupCache[lOff]; ok {
		return cached
	}
	lType, lFlag, mfSet, subOffs := readLookupSubtableOffs(gpos, llOff, uint16(idx), gposTypeExtension)
	lk := otGPOSLookup{lookupType: lType, lookupFlag: lFlag, markFilterSet: mfSet}
	switch lType {
	case gposTypeSingle:
		for _, off := range subOffs {
			ent, cached := ctx.singleCache[off]
			if !cached {
				if ctx.budget.consume(1) {
					if ss, ok := parseGPOSSingleSubtable(gpos[off:]); ok && ctx.budget.consume(coverageUnits(ss.cov)+len(ss.values)) {
						ent = gposSingleEntry{val: ss, ok: true}
					}
				}
				ctx.singleCache[off] = ent
			}
			if ent.ok {
				lk.single = append(lk.single, ent.val)
			}
		}
	case gposTypePair:
		for _, off := range subOffs {
			ent, cached := ctx.pairCache[off]
			if !cached {
				if ctx.budget.consume(1) {
					if ps, ok := parseGPOSPairSubtable(gpos[off:]); ok {
						cost := 1
						if ps.format == 1 {
							cost = coverageUnits(ps.f1.cov) + len(ps.f1.pairSetOffs)
						} else {
							cost = coverageUnits(ps.f2.cov) + 1
						}
						if ctx.budget.consume(cost) {
							ent = gposPairEntry{val: ps, ok: true}
						}
					}
				}
				ctx.pairCache[off] = ent
			}
			if ent.ok {
				lk.pairs = append(lk.pairs, ent.val)
			}
		}
	case gposTypeCursive:
		for _, off := range subOffs {
			ent, cached := ctx.cursiveCache[off]
			if !cached {
				if ctx.budget.consume(1) {
					if cs, ok := parseGPOSCursiveSubtable(gpos[off:]); ok && ctx.budget.consume(coverageUnits(cs.cov)+len(cs.records)) {
						ent = gposCursiveEntry{val: cs, ok: true}
					}
				}
				ctx.cursiveCache[off] = ent
			}
			if ent.ok {
				lk.cursive = append(lk.cursive, ent.val)
			}
		}
	case gposTypeMarkToBase, gposTypeMarkToLigature, gposTypeMarkToMark:
		for _, off := range subOffs {
			key := otSubtableKey{lookupType: lType, offset: off}
			ent, cached := ctx.markCache[key]
			if !cached {
				if ms, ok := parseGPOSMarkAttachSubtableWithBudget(gpos[off:], lType, ctx.budget); ok {
					ent = gposMarkEntry{val: ms, ok: true}
				}
				ctx.markCache[key] = ent
			}
			if ent.ok {
				lk.marks = append(lk.marks, ent.val)
			}
		}
	case gposTypeContext:
		if len(subOffs) == 1 {
			off := subOffs[0]
			ent, cached := ctx.ctxCache[off]
			if !cached {
				rules := parseContextRulesWithBudget(gpos[off:], ctx.budget)
				ent = otCtxEntry{rules: rules, idx: buildContextIndex(rules)}
				ctx.ctxCache[off] = ent
			} else if ent.idx == nil && len(ent.rules) > 0 {
				ent.idx = buildContextIndex(ent.rules)
				ctx.ctxCache[off] = ent
			}
			lk.context = ent.rules
			lk.ctxIndex = ent.idx
		} else {
			for _, off := range subOffs {
				ent, cached := ctx.ctxCache[off]
				if !cached {
					rules := parseContextRulesWithBudget(gpos[off:], ctx.budget)
					ent = otCtxEntry{rules: rules}
					ctx.ctxCache[off] = ent
				}
				if len(ent.rules) > 0 && ctx.budget.consumeRules(len(ent.rules)) {
					lk.context = append(lk.context, ent.rules...)
				}
			}
			lk.ctxIndex = buildContextIndex(lk.context)
		}
	case gposTypeChaining:
		if len(subOffs) == 1 {
			off := subOffs[0]
			ent, cached := ctx.chainCache[off]
			if !cached {
				rules := parseChainingContextRulesWithBudget(gpos[off:], ctx.budget)
				ent = otCtxEntry{rules: rules, idx: buildContextIndex(rules)}
				ctx.chainCache[off] = ent
			} else if ent.idx == nil && len(ent.rules) > 0 {
				ent.idx = buildContextIndex(ent.rules)
				ctx.chainCache[off] = ent
			}
			lk.context = ent.rules
			lk.ctxIndex = ent.idx
		} else {
			for _, off := range subOffs {
				ent, cached := ctx.chainCache[off]
				if !cached {
					rules := parseChainingContextRulesWithBudget(gpos[off:], ctx.budget)
					ent = otCtxEntry{rules: rules}
					ctx.chainCache[off] = ent
				}
				if len(ent.rules) > 0 && ctx.budget.consumeRules(len(ent.rules)) {
					lk.context = append(lk.context, ent.rules...)
				}
			}
			lk.ctxIndex = buildContextIndex(lk.context)
		}
	}
	ctx.lookupCache[lOff] = lk
	return lk
}

// parseLookup 按共享安全预算与子表偏移缓存解析单个GSUB查找表
// 入参: gsub GSUB表原始字节切片, llOff LookupList表内偏移, idx 查找表索引
// 返回: otGSUBLookup 解析后的单个GSUB查找表
func (ctx *gsubParseCtx) parseLookup(gsub []byte, llOff, idx int) otGSUBLookup {
	lOff := llOff + int(binary.BigEndian.Uint16(gsub[llOff+2+idx*2:]))
	if cached, ok := ctx.lookupCache[lOff]; ok {
		return cached
	}
	lType, lFlag, mfSet, subOffs := readLookupSubtableOffs(gsub, llOff, uint16(idx), gsubTypeExtension)
	lk := otGSUBLookup{offset: lOff, lookupType: lType, lookupFlag: lFlag, markFilterSet: mfSet}
	switch lType {
	case gsubTypeSingle:
		if len(subOffs) == 1 {
			off := subOffs[0]
			m, cached := ctx.singleCache[off]
			if !cached {
				m = make(map[uint16]uint16)
				parseGSUBSingleSubstWithBudget(gsub[off:], m, false, ctx.budget)
				if len(m) == 0 {
					m = nil
				}
				ctx.singleCache[off] = m
			}
			lk.single = m
		} else if len(subOffs) > 1 {
			m := make(map[uint16]uint16)
			for _, off := range subOffs {
				sm, cached := ctx.singleCache[off]
				if !cached {
					sm = make(map[uint16]uint16)
					parseGSUBSingleSubstWithBudget(gsub[off:], sm, false, ctx.budget)
					if len(sm) == 0 {
						sm = nil
					}
					ctx.singleCache[off] = sm
				}
				for k, v := range sm {
					if _, exists := m[k]; !exists {
						if !ctx.budget.consume(1) {
							break
						}
						m[k] = v
					}
				}
			}
			if len(m) > 0 {
				lk.single = m
			}
		}
	case gsubTypeMultiple:
		if len(subOffs) == 1 {
			off := subOffs[0]
			m, cached := ctx.multCache[off]
			if !cached {
				m = make(map[uint16][]uint16)
				parseGSUBMultipleSubstWithBudget(gsub[off:], m, ctx.budget)
				if len(m) == 0 {
					m = nil
				}
				ctx.multCache[off] = m
			}
			lk.multiple = m
		} else if len(subOffs) > 1 {
			m := make(map[uint16][]uint16)
			for _, off := range subOffs {
				sm, cached := ctx.multCache[off]
				if !cached {
					sm = make(map[uint16][]uint16)
					parseGSUBMultipleSubstWithBudget(gsub[off:], sm, ctx.budget)
					if len(sm) == 0 {
						sm = nil
					}
					ctx.multCache[off] = sm
				}
				for k, v := range sm {
					if _, exists := m[k]; !exists {
						if !ctx.budget.consume(1) {
							break
						}
						m[k] = v
					}
				}
			}
			if len(m) > 0 {
				lk.multiple = m
			}
		}
	case gsubTypeAlternate:
		if len(subOffs) == 1 {
			off := subOffs[0]
			m, cached := ctx.altCache[off]
			if !cached {
				m = make(map[uint16][]uint16)
				parseGSUBAlternateSubstWithBudget(gsub[off:], m, ctx.budget)
				if len(m) == 0 {
					m = nil
				}
				ctx.altCache[off] = m
			}
			lk.alternate = m
		} else if len(subOffs) > 1 {
			m := make(map[uint16][]uint16)
			for _, off := range subOffs {
				sm, cached := ctx.altCache[off]
				if !cached {
					sm = make(map[uint16][]uint16)
					parseGSUBAlternateSubstWithBudget(gsub[off:], sm, ctx.budget)
					if len(sm) == 0 {
						sm = nil
					}
					ctx.altCache[off] = sm
				}
				for k, v := range sm {
					if _, exists := m[k]; !exists {
						if !ctx.budget.consume(1) {
							break
						}
						m[k] = v
					}
				}
			}
			if len(m) > 0 {
				lk.alternate = m
			}
		}
	case gsubTypeLigature:
		if len(subOffs) == 1 {
			off := subOffs[0]
			m, cached := ctx.ligCache[off]
			if !cached {
				m = make(map[uint16][]otLigatureRule)
				parseGSUBLigatureSubstWithBudget(gsub[off:], m, ctx.budget)
				if len(m) == 0 {
					m = nil
				}
				ctx.ligCache[off] = m
			}
			lk.ligatures = m
		} else if len(subOffs) > 1 {
			m := make(map[uint16][]otLigatureRule)
			dirty := make(map[uint16]bool)
			for _, off := range subOffs {
				sm, cached := ctx.ligCache[off]
				if !cached {
					sm = make(map[uint16][]otLigatureRule)
					parseGSUBLigatureSubstWithBudget(gsub[off:], sm, ctx.budget)
					if len(sm) == 0 {
						sm = nil
					}
					ctx.ligCache[off] = sm
				}
				for first, rules := range sm {
					if existing, exists := m[first]; !exists {
						if !ctx.budget.consume(1) {
							break
						}
						m[first] = rules
					} else {
						if !ctx.budget.consumeRules(len(rules)) {
							break
						}
						if !dirty[first] {
							cp := make([]otLigatureRule, len(existing), len(existing)+len(rules))
							copy(cp, existing)
							existing = cp
							dirty[first] = true
						}
						m[first] = append(existing, rules...)
					}
				}
			}
			if len(m) > 0 {
				lk.ligatures = m
			}
		}
	case gsubTypeContext:
		if len(subOffs) == 1 {
			off := subOffs[0]
			ent, cached := ctx.ctxCache[off]
			if !cached {
				rules := parseContextRulesWithBudget(gsub[off:], ctx.budget)
				ent = otCtxEntry{rules: rules, idx: buildContextIndex(rules)}
				ctx.ctxCache[off] = ent
			} else if ent.idx == nil && len(ent.rules) > 0 {
				ent.idx = buildContextIndex(ent.rules)
				ctx.ctxCache[off] = ent
			}
			lk.context = ent.rules
			lk.ctxIndex = ent.idx
		} else {
			for _, off := range subOffs {
				ent, cached := ctx.ctxCache[off]
				if !cached {
					rules := parseContextRulesWithBudget(gsub[off:], ctx.budget)
					ent = otCtxEntry{rules: rules}
					ctx.ctxCache[off] = ent
				}
				if len(ent.rules) > 0 && ctx.budget.consumeRules(len(ent.rules)) {
					lk.context = append(lk.context, ent.rules...)
				}
			}
			lk.ctxIndex = buildContextIndex(lk.context)
		}
	case gsubTypeChaining:
		if len(subOffs) == 1 {
			off := subOffs[0]
			ent, cached := ctx.chainCache[off]
			if !cached {
				rules := parseChainingContextRulesWithBudget(gsub[off:], ctx.budget)
				ent = otCtxEntry{rules: rules, idx: buildContextIndex(rules)}
				ctx.chainCache[off] = ent
			} else if ent.idx == nil && len(ent.rules) > 0 {
				ent.idx = buildContextIndex(ent.rules)
				ctx.chainCache[off] = ent
			}
			lk.context = ent.rules
			lk.ctxIndex = ent.idx
		} else {
			for _, off := range subOffs {
				ent, cached := ctx.chainCache[off]
				if !cached {
					rules := parseChainingContextRulesWithBudget(gsub[off:], ctx.budget)
					ent = otCtxEntry{rules: rules}
					ctx.chainCache[off] = ent
				}
				if len(ent.rules) > 0 && ctx.budget.consumeRules(len(ent.rules)) {
					lk.context = append(lk.context, ent.rules...)
				}
			}
			lk.ctxIndex = buildContextIndex(lk.context)
		}
	case gsubTypeReverseChain:
		for _, off := range subOffs {
			ent, cached := ctx.revCache[off]
			if !cached {
				if r, ok := parseGSUBReverseChainSubstWithBudget(gsub[off:], ctx.budget); ok {
					ent = gsubRevEntry{val: r, ok: true}
				}
				ctx.revCache[off] = ent
			}
			if ent.ok {
				lk.reverseChain = append(lk.reverseChain, ent.val)
			}
		}
	}
	ctx.lookupCache[lOff] = lk
	return lk
}

// consume 扣减解析单元预算并在耗尽时返回false
// 入参: units 待扣减分配单元数量
// 返回: bool 预算充足返回true
func (b *otParseBudget) consume(units int) bool {
	if b == nil {
		return true
	}
	if units < 0 || units > b.remUnits {
		b.remUnits = 0
		return false
	}
	b.remUnits -= units
	return true
}

// consumeRules 扣减规则数量预算并在耗尽时返回false
// 入参: n 待扣减规则数量
// 返回: bool 预算充足返回true
func (b *otParseBudget) consumeRules(n int) bool {
	if b == nil {
		return true
	}
	if n < 0 || n > b.remRules {
		b.remRules = 0
		return false
	}
	b.remRules -= n
	return true
}

// matchSubsts 按OpenType首命中原则匹配当前归一化轴坐标对应的FeatureTableSubstitution替代集合
// 入参: coords 当前归一化可变轴坐标切片
// 返回: []otFeatureSubst 命中的替代规则列表，无匹配返回nil
func (fv *otFeatureVariations) matchSubsts(coords []float64) []otFeatureSubst {
	if fv == nil || len(coords) == 0 || len(fv.records) == 0 {
		return nil
	}
	for i := range fv.records {
		rec := &fv.records[i]
		if rec.impossible {
			continue
		}
		matched := true
		for _, cond := range rec.conditions {
			var c float64
			if int(cond.axisIndex) < len(coords) {
				c = coords[cond.axisIndex]
			}
			if c < cond.minVal-1e-6 || c > cond.maxVal+1e-6 {
				matched = false
				break
			}
		}
		if matched {
			return rec.substs
		}
	}
	return nil
}

// resolveTagLookups 按FeatureVariations替代规则解析指定脚本白名单与特征标签在给定轴坐标下的最终查找表列表
// 入参: allowed 允许的Feature索引白名单（nil表示不限）, tag 4字节OpenType特征标签, base 默认特征查找表列表, coords 归一化可变轴坐标切片
// 返回: []uint16 应用FeatureVariations替换后的升序去重查找表列表
func (fv *otFeatureVariations) resolveTagLookups(allowed map[uint16]bool, tag string, base []uint16, coords []float64) []uint16 {
	substs := fv.matchSubsts(coords)
	if len(substs) == 0 {
		return base
	}
	hitTag := false
	for _, sub := range substs {
		if int(sub.featureIndex) < len(fv.featureTags) && fv.featureTags[sub.featureIndex] == tag {
			if allowed == nil || allowed[sub.featureIndex] {
				hitTag = true
				break
			}
		}
	}
	if !hitTag {
		return base
	}
	var out []uint16
	for fIdx, fTag := range fv.featureTags {
		if fTag != tag {
			continue
		}
		uIdx := uint16(fIdx)
		if allowed != nil && !allowed[uIdx] {
			continue
		}
		replaced := false
		for _, sub := range substs {
			if sub.featureIndex == uIdx {
				out = append(out, sub.lookups...)
				replaced = true
				break
			}
		}
		if !replaced && fIdx < len(fv.baseLookups) {
			out = append(out, fv.baseLookups[fIdx]...)
		}
	}
	if len(out) == 0 {
		return nil
	}
	slices.Sort(out)
	return slices.Compact(out)
}

// empty 判断脚本GPOS查找表集合是否为空
// 返回: bool 是否无任何GPOS查找表
func (g gposScriptData) empty() bool {
	return len(g.features) == 0 && len(g.baseLookups) == 0 && len(g.kernLookups) == 0 && len(g.vkrnLookups) == 0 && len(g.vpalLookups) == 0 && len(g.chwsLookups) == 0 && len(g.vchwLookups) == 0 && len(g.haltLookups) == 0 && len(g.vhalLookups) == 0
}

// empty 判断脚本GSUB查找表集合是否为空
// 返回: bool 是否无任何GSUB查找表或映射
func (g gsubScriptData) empty() bool {
	return len(g.features) == 0 && len(g.ligLookups) == 0
}

// lookup 在Coverage表中二分查找字形编号对应的覆盖索引
// 入参: gid 字形编号
// 返回: int 覆盖表内索引, bool 是否覆盖该字形
func (c otCoverage) lookup(gid uint16) (int, bool) {
	switch c.format {
	case 1:
		lo, hi := 0, len(c.glyphs)-1
		for lo <= hi {
			mid := (lo + hi) >> 1
			g := c.glyphs[mid]
			if gid < g {
				hi = mid - 1
			} else if gid > g {
				lo = mid + 1
			} else {
				return mid, true
			}
		}
	case 2:
		lo, hi := 0, len(c.ranges)-1
		for lo <= hi {
			mid := (lo + hi) >> 1
			r := c.ranges[mid]
			if gid < r.start {
				hi = mid - 1
			} else if gid > r.end {
				lo = mid + 1
			} else {
				return int(r.value) + int(gid-r.start), true
			}
		}
	}
	return 0, false
}

// forEachUntil 按覆盖索引顺序遍历Coverage表中的字形编号并在回调返回false时立即中止
// 入参: fn 接收字形编号与覆盖索引的遍历回调，返回false终止遍历
func (c otCoverage) forEachUntil(fn func(gid uint16, covIdx int) bool) {
	switch c.format {
	case 1:
		for i, g := range c.glyphs {
			if !fn(g, i) {
				return
			}
		}
	case 2:
		for _, r := range c.ranges {
			for g := uint32(r.start); g <= uint32(r.end); g++ {
				if !fn(uint16(g), int(r.value)+int(g-uint32(r.start))) {
					return
				}
			}
		}
	}
}

// lookup 在ClassDef表中查询字形编号所属的类别值（未覆盖时返回0）
// 入参: gid 字形编号
// 返回: uint16 字形所属类别编号
func (c otClassDef) lookup(gid uint16) uint16 {
	switch c.format {
	case 1:
		if gid >= c.startGlyph {
			idx := int(gid - c.startGlyph)
			if idx < len(c.classes) {
				return c.classes[idx]
			}
		}
	case 2:
		lo, hi := 0, len(c.ranges)-1
		for lo <= hi {
			mid := (lo + hi) >> 1
			r := c.ranges[mid]
			if gid < r.start {
				hi = mid - 1
			} else if gid > r.end {
				lo = mid + 1
			} else {
				return r.value
			}
		}
	}
	return 0
}

// lookup 在kern Format 0子表中通过二分查找指定字偶的字距调整值
// 入参: leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: int16 设计单位水平字距调整值, bool 是否命中字偶
func (k kernSubtable) lookup(leftGID, rightGID uint16) (int16, bool) {
	target := uint32(leftGID)<<16 | uint32(rightGID)
	lo, hi := 0, k.nPairs-1
	for lo <= hi {
		mid := (lo + hi) >> 1
		off := mid * 6
		pair := binary.BigEndian.Uint32(k.pairs[off : off+4])
		if target < pair {
			hi = mid - 1
		} else if target > pair {
			lo = mid + 1
		} else {
			return int16(binary.BigEndian.Uint16(k.pairs[off+4 : off+6])), true
		}
	}
	return 0, false
}

// lookup 在单个GPOS SinglePos子表中查询字形的4分量定位调整值（设计单位）
// 入参: gid 目标字形编号
// 返回: gposValueDelta 4分量设计单位调整值, bool 是否命中
func (p *gposSingleSubtable) lookup(gid uint16) (gposValueDelta, bool) {
	covIdx, ok := p.cov.lookup(gid)
	if !ok {
		return gposValueDelta{}, false
	}
	if p.format == 1 {
		return p.single, true
	}
	if covIdx < len(p.values) {
		return p.values[covIdx], true
	}
	return gposValueDelta{}, false
}

// lookup 在单个GPOS CursivePos子表中查询字形的入口与出口锚点
// 入参: gid 目标字形编号
// 返回: gposEntryExit 入口与出口锚点, bool 是否命中
func (p *gposCursiveSubtable) lookup(gid uint16) (gposEntryExit, bool) {
	covIdx, ok := p.cov.lookup(gid)
	if !ok || covIdx >= len(p.records) {
		return gposEntryExit{}, false
	}
	return p.records[covIdx], true
}

// lookupWithSecond 在单个GPOS PairPos子表中查询指定字偶的8分量定位调整值（设计单位）及是否含第二字形值
// 入参: leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: gposPairDelta 8分量设计单位定位调整值, bool 是否包含第二字形调整掩码, bool 是否命中
func (p *gposPairSubtable) lookupWithSecond(leftGID, rightGID uint16) (gposPairDelta, bool, bool) {
	switch p.format {
	case 1:
		covIdx, ok := p.f1.cov.lookup(leftGID)
		if !ok || covIdx >= len(p.f1.pairSetOffs) {
			return gposPairDelta{}, false, false
		}
		psOff := int(p.f1.pairSetOffs[covIdx])
		if psOff+2 > len(p.f1.raw) {
			return gposPairDelta{}, false, false
		}
		ps := p.f1.raw[psOff:]
		cnt := int(binary.BigEndian.Uint16(ps[0:2]))
		recSize := 2 + p.f1.vr1Size + p.f1.vr2Size
		if 2+cnt*recSize > len(ps) {
			return gposPairDelta{}, false, false
		}
		lo, hi := 0, cnt-1
		for lo <= hi {
			mid := (lo + hi) >> 1
			off := 2 + mid*recSize
			sg := binary.BigEndian.Uint16(ps[off : off+2])
			if rightGID < sg {
				hi = mid - 1
			} else if rightGID > sg {
				lo = mid + 1
			} else {
				vr1 := ps[off+2 : off+2+p.f1.vr1Size]
				vr2 := ps[off+2+p.f1.vr1Size : off+recSize]
				v1 := readValueRecordFull(p.f1.raw, vr1, p.f1.valueFormat1)
				v2 := readValueRecordFull(p.f1.raw, vr2, p.f1.valueFormat2)
				return gposPairDelta{
					xPlacement1: v1.xPlacement, yPlacement1: v1.yPlacement, xAdvance1: v1.xAdvance, yAdvance1: v1.yAdvance,
					xPlacement2: v2.xPlacement, yPlacement2: v2.yPlacement, xAdvance2: v2.xAdvance, yAdvance2: v2.yAdvance,
					xPlace1Var: v1.xPlaceVar, yPlace1Var: v1.yPlaceVar, xAdv1Var: v1.xAdvVar, yAdv1Var: v1.yAdvVar,
					xPlace2Var: v2.xPlaceVar, yPlace2Var: v2.yPlaceVar, xAdv2Var: v2.xAdvVar, yAdv2Var: v2.yAdvVar,
				}, p.f1.valueFormat2 != 0, true
			}
		}
	case 2:
		if _, ok := p.f2.cov.lookup(leftGID); !ok {
			return gposPairDelta{}, false, false
		}
		c1 := int(p.f2.classDef1.lookup(leftGID))
		c2 := int(p.f2.classDef2.lookup(rightGID))
		if c1 >= p.f2.class1Count || c2 >= p.f2.class2Count {
			return gposPairDelta{}, false, false
		}
		recSize := p.f2.vr1Size + p.f2.vr2Size
		off := (c1*p.f2.class2Count + c2) * recSize
		if off+recSize > len(p.f2.records) {
			return gposPairDelta{}, false, false
		}
		vr1 := p.f2.records[off : off+p.f2.vr1Size]
		vr2 := p.f2.records[off+p.f2.vr1Size : off+recSize]
		v1 := readValueRecordFull(p.f2.raw, vr1, p.f2.valueFormat1)
		v2 := readValueRecordFull(p.f2.raw, vr2, p.f2.valueFormat2)
		return gposPairDelta{
			xPlacement1: v1.xPlacement, yPlacement1: v1.yPlacement, xAdvance1: v1.xAdvance, yAdvance1: v1.yAdvance,
			xPlacement2: v2.xPlacement, yPlacement2: v2.yPlacement, xAdvance2: v2.xAdvance, yAdvance2: v2.yAdvance,
			xPlace1Var: v1.xPlaceVar, yPlace1Var: v1.yPlaceVar, xAdv1Var: v1.xAdvVar, yAdv1Var: v1.yAdvVar,
			xPlace2Var: v2.xPlaceVar, yPlace2Var: v2.yPlaceVar, xAdv2Var: v2.xAdvVar, yAdv2Var: v2.yAdvVar,
		}, p.f2.valueFormat2 != 0, true
	}
	return gposPairDelta{}, false, false
}

// lookup 按OpenType首命中停止规则在单个PairPos查找表内查找字偶调整值
// 入参: leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: gposPairDelta 8分量设计单位定位调整值, bool 是否命中
func (l *gposPairLookup) lookup(leftGID, rightGID uint16) (gposPairDelta, bool) {
	for i := range l.subtables {
		if d, _, ok := l.subtables[i].lookupWithSecond(leftGID, rightGID); ok {
			return d, true
		}
	}
	return gposPairDelta{}, false
}

// lookupComponentWithVar 在单个GPOS MarkAttach子表中按指定连字分量计算附标对齐位移并叠加Anchor Format 3可变增量
// 入参: baseGID 基准字形编号, markGID 附标字形编号, compIdx 连字分量索引（负值表示自动匹配）, store GDEF v1.3变体增量存储（可为nil）, coords 归一化可变轴坐标切片
// 返回: float64 设计单位X位移, float64 设计单位Y位移, bool 是否命中锚点
func (m *gposMarkAttachSubtable) lookupComponentWithVar(baseGID, markGID uint16, compIdx int, store *itemVariationStore, coords []float64) (dx, dy float64, ok bool) {
	markIdx, mok := m.markCov.lookup(markGID)
	if !mok || markIdx >= len(m.marks) {
		return 0, 0, false
	}
	mr := m.marks[markIdx]
	if !mr.anchor.ok {
		return 0, 0, false
	}
	baseIdx, bok := m.baseCov.lookup(baseGID)
	if !bok {
		return 0, 0, false
	}
	evalAnc := func(a gposAnchor) (float64, float64) {
		x, y := float64(a.x), float64(a.y)
		if store != nil && len(coords) > 0 {
			if a.xVar.valid {
				if d, hit := store.delta(int(a.xVar.outer), int(a.xVar.inner), coords); hit {
					x += d
				}
			}
			if a.yVar.valid {
				if d, hit := store.delta(int(a.yVar.outer), int(a.yVar.inner), coords); hit {
					y += d
				}
			}
		}
		return x, y
	}
	mx, my := evalAnc(mr.anchor)
	if m.lookupType == gposTypeMarkToLigature {
		if baseIdx >= len(m.ligAnchors) || len(m.ligAnchors[baseIdx]) == 0 {
			return 0, 0, false
		}
		comps := m.ligAnchors[baseIdx]
		if compIdx >= 0 {
			ci := compIdx
			if ci >= len(comps) {
				ci = len(comps) - 1
			}
			if int(mr.class) < len(comps[ci]) && comps[ci][mr.class].ok {
				bx, by := evalAnc(comps[ci][mr.class])
				return bx - mx, by - my, true
			}
			return 0, 0, false
		}
		for c := len(comps) - 1; c >= 0; c-- {
			if int(mr.class) < len(comps[c]) && comps[c][mr.class].ok {
				bx, by := evalAnc(comps[c][mr.class])
				return bx - mx, by - my, true
			}
		}
		return 0, 0, false
	}
	if baseIdx >= len(m.baseAnchor) || int(mr.class) >= len(m.baseAnchor[baseIdx]) {
		return 0, 0, false
	}
	ba := m.baseAnchor[baseIdx][mr.class]
	if !ba.ok {
		return 0, 0, false
	}
	bx, by := evalAnc(ba)
	return bx - mx, by - my, true
}

// lookupComponentWithVar 按首命中停止规则在单个附标定位查找表内查询位移（含Anchor Format 3可变增量）
// 入参: baseGID 基准字形编号, markGID 附标字形编号, compIdx 连字分量索引（负值表示自动匹配）, store GDEF v1.3变体增量存储, coords 归一化可变轴坐标切片
// 返回: float64 设计单位X位移, float64 设计单位Y位移, bool 是否命中锚点
func (l *gposMarkLookup) lookupComponentWithVar(baseGID, markGID uint16, compIdx int, store *itemVariationStore, coords []float64) (dx, dy float64, ok bool) {
	for i := range l.subtables {
		if x, y, found := l.subtables[i].lookupComponentWithVar(baseGID, markGID, compIdx, store, coords); found {
			return x, y, true
		}
	}
	return 0, 0, false
}

// shouldSkipGlyph 根据GDEF字形分类、MarkAttachClassDef与LookupFlag判断是否在查找时忽略指定字形
// 入参: gid 待检测字形编号, lookupFlag OpenType LookupFlag标志位, markFilterSet MarkFilteringSet索引
// 返回: bool 是否应跳过该字形
func (s *sfntShaping) shouldSkipGlyph(gid uint16, lookupFlag uint16, markFilterSet uint16) bool {
	if s == nil || !s.hasGDEF || lookupFlag&0xFF1E == 0 {
		return false
	}
	cls := s.glyphClassDef.lookup(gid)
	if lookupFlag&lookupFlagIgnoreBase != 0 && cls == gdefClassBase {
		return true
	}
	if lookupFlag&lookupFlagIgnoreLigatures != 0 && cls == gdefClassLigature {
		return true
	}
	if lookupFlag&lookupFlagIgnoreMarks != 0 && cls == gdefClassMark {
		return true
	}
	if cls == gdefClassMark {
		if mat := (lookupFlag >> 8) & 0xFF; mat != 0 && s.hasMarkAttachClass && s.markAttachClassDef.lookup(gid) != mat {
			return true
		}
		if lookupFlag&lookupFlagUseMarkFilteringSet != 0 && int(markFilterSet) < len(s.markGlyphSets) {
			if _, ok := s.markGlyphSets[markFilterSet].lookup(gid); !ok {
				return true
			}
		}
	}
	return false
}

// nextActiveIndex 按LookupFlag向后查找下一个未被忽略字形的下标
// 入参: n 序列总长度, gidAt 按下标取GID的回调, pos 起始下标, lookupFlag LookupFlag标志位, markFilterSet MarkFilteringSet索引
// 返回: int 下一个有效字形下标，到达尾部返回-1
func (s *sfntShaping) nextActiveIndex(n int, gidAt func(int) uint16, pos int, lookupFlag, markFilterSet uint16) int {
	for i := pos + 1; i < n; i++ {
		if !s.shouldSkipGlyph(gidAt(i), lookupFlag, markFilterSet) {
			return i
		}
	}
	return -1
}

// prevActiveIndex 按LookupFlag向前查找上一个未被忽略字形的下标
// 入参: gidAt 按下标取GID的回调, pos 起始下标, lookupFlag LookupFlag标志位, markFilterSet MarkFilteringSet索引
// 返回: int 上一个有效字形下标，到达头部返回-1
func (s *sfntShaping) prevActiveIndex(gidAt func(int) uint16, pos int, lookupFlag, markFilterSet uint16) int {
	for i := pos - 1; i >= 0; i-- {
		if !s.shouldSkipGlyph(gidAt(i), lookupFlag, markFilterSet) {
			return i
		}
	}
	return -1
}

// candidates 根据首字形编号执行512位快速拒绝并返回按原顺序排列的分桶与通用候选规则下标切片
// 入参: g0 当前位置的首字形编号
// 返回: []int 精确分桶候选下标, []int 通用候选下标, bool 是否可能存在匹配规则
func (ci *otContextIndex) candidates(g0 uint16) ([]int, []int, bool) {
	if ci == nil {
		return nil, nil, true
	}
	if !ci.allPass {
		if g0 < ci.minGID || g0 > ci.maxGID || ci.mask[(g0>>6)&7]&(uint64(1)<<(g0&63)) == 0 {
			return nil, nil, false
		}
	}
	if !ci.hasBuckets {
		return nil, nil, true
	}
	b := ci.byGlyph[g0]
	if len(b) == 0 && len(ci.general) == 0 {
		return nil, nil, false
	}
	return b, ci.general, true
}

// matchContextRule 按LookupFlag在指定位置校验单条Format 1/2/3上下文或链式上下文规则并优先复用栈缓冲返回匹配下标
// 入参: rule 待匹配上下文规则, n 序列长度, gidAt 按下标取GID的回调, pos 当前位置, lookupFlag LookupFlag标志位, markFilterSet MarkFilteringSet索引, buf 可复用输入位置缓冲
// 返回: []int 匹配到的输入序列下标列表, bool 是否匹配成功
func (s *sfntShaping) matchContextRule(rule *otContextRule, n int, gidAt func(int) uint16, pos int, lookupFlag, markFilterSet uint16, buf []int) ([]int, bool) {
	var inLen, btLen, laLen int
	switch rule.mode {
	case otMatchCoverage:
		inLen, btLen, laLen = len(rule.inputCov), len(rule.backtrackCov), len(rule.lookaheadCov)
	default:
		inLen, btLen, laLen = len(rule.inputIDs), len(rule.backtrackIDs), len(rule.lookaheadIDs)
	}
	if inLen <= 0 || pos < 0 || pos >= n {
		return nil, false
	}
	g0 := gidAt(pos)
	switch rule.mode {
	case otMatchCoverage:
		if _, ok := rule.inputCov[0].lookup(g0); !ok {
			return nil, false
		}
	case otMatchGlyph:
		if g0 != rule.inputIDs[0] {
			return nil, false
		}
	case otMatchClass:
		if _, ok := rule.firstCov.lookup(g0); !ok {
			return nil, false
		}
		if rule.inputClassDef.lookup(g0) != rule.inputIDs[0] {
			return nil, false
		}
	}
	var inPos []int
	if inLen <= cap(buf) {
		inPos = buf[:inLen]
	} else {
		inPos = make([]int, inLen)
	}
	inPos[0] = pos
	cur := pos
	for j := 1; j < inLen; j++ {
		next := s.nextActiveIndex(n, gidAt, cur, lookupFlag, markFilterSet)
		if next < 0 {
			return nil, false
		}
		g := gidAt(next)
		switch rule.mode {
		case otMatchCoverage:
			if _, ok := rule.inputCov[j].lookup(g); !ok {
				return nil, false
			}
		case otMatchGlyph:
			if g != rule.inputIDs[j] {
				return nil, false
			}
		case otMatchClass:
			if rule.inputClassDef.lookup(g) != rule.inputIDs[j] {
				return nil, false
			}
		}
		inPos[j] = next
		cur = next
	}
	btCur := pos
	for j := 0; j < btLen; j++ {
		prev := s.prevActiveIndex(gidAt, btCur, lookupFlag, markFilterSet)
		if prev < 0 {
			return nil, false
		}
		g := gidAt(prev)
		switch rule.mode {
		case otMatchCoverage:
			if _, ok := rule.backtrackCov[j].lookup(g); !ok {
				return nil, false
			}
		case otMatchGlyph:
			if g != rule.backtrackIDs[j] {
				return nil, false
			}
		case otMatchClass:
			if rule.backtrackClassDef.lookup(g) != rule.backtrackIDs[j] {
				return nil, false
			}
		}
		btCur = prev
	}
	laCur := cur
	for j := 0; j < laLen; j++ {
		next := s.nextActiveIndex(n, gidAt, laCur, lookupFlag, markFilterSet)
		if next < 0 {
			return nil, false
		}
		g := gidAt(next)
		switch rule.mode {
		case otMatchCoverage:
			if _, ok := rule.lookaheadCov[j].lookup(g); !ok {
				return nil, false
			}
		case otMatchGlyph:
			if g != rule.lookaheadIDs[j] {
				return nil, false
			}
		case otMatchClass:
			if rule.lookaheadClassDef.lookup(g) != rule.lookaheadIDs[j] {
				return nil, false
			}
		}
		laCur = next
	}
	return inPos, true
}

// ensureGPOSMeta 并发安全惰性扫描GPOS表的ScriptList、FeatureList与各查找表类型，不解析任何Lookup子表
func (s *sfntShaping) ensureGPOSMeta() {
	if s == nil || len(s.rawGPOS) < 10 {
		return
	}
	s.gposMetaOnce.Do(func() {
		llOff, count, types := readOTLookupTypes(s.rawGPOS, gposTypeExtension)
		if count == 0 {
			return
		}
		hasFV := len(s.rawGPOS) >= 14 && binary.BigEndian.Uint16(s.rawGPOS[0:2]) == 1 && binary.BigEndian.Uint16(s.rawGPOS[2:4]) >= 1 && binary.BigEndian.Uint32(s.rawGPOS[10:14]) > 0
		s.gposLLOff = llOff
		s.gposLookupCount = count
		s.gposLookupTypes = types
		s.gposHasFV = hasFV
		s.gposLookups = make([]otGPOSLookup, count)
		s.gposLookupDone = make([]atomic.Bool, count)
		s.gposDefault, s.gposByScript = parseGPOSMetaTables(s.rawGPOS, count, types, hasFV)
	})
}

// ensureGPOSFeatureVars 并发安全惰性解析GPOS v1.1 FeatureVariations表
func (s *sfntShaping) ensureGPOSFeatureVars() {
	if s == nil || len(s.rawGPOS) < 14 {
		return
	}
	s.ensureGPOSMeta()
	if !s.gposHasFV || s.gposLookupCount == 0 {
		return
	}
	s.gposFVOnce.Do(func() {
		s.gposFeatureVars = parseFeatureVariations(s.rawGPOS, s.gposLookupCount)
	})
}

// gposLookupType 返回指定索引GPOS查找表的实际类型，不触发子表解析
// 入参: idx 查找表索引
// 返回: uint16 查找表类型编号，越界返回0
func (s *sfntShaping) gposLookupType(idx uint16) uint16 {
	if s == nil {
		return 0
	}
	if len(s.rawGPOS) >= 10 {
		s.ensureGPOSMeta()
		if int(idx) < len(s.gposLookupTypes) {
			return s.gposLookupTypes[idx]
		}
		return 0
	}
	if int(idx) < len(s.gposLookups) {
		return s.gposLookups[idx].lookupType
	}
	return 0
}

// gposLookupTotal 返回GPOS查找表总数
// 返回: int 查找表总数
func (s *sfntShaping) gposLookupTotal() int {
	if s == nil {
		return 0
	}
	if len(s.rawGPOS) >= 10 {
		s.ensureGPOSMeta()
		return s.gposLookupCount
	}
	return len(s.gposLookups)
}

// getGPOSLookup 并发安全按需惰性解析并返回指定索引的GPOS查找表
// 入参: idx 查找表索引
// 返回: *otGPOSLookup 已解析的GPOS查找表指针，越界返回nil
func (s *sfntShaping) getGPOSLookup(idx uint16) *otGPOSLookup {
	if s == nil {
		return nil
	}
	if len(s.rawGPOS) < 10 {
		if int(idx) < len(s.gposLookups) {
			return &s.gposLookups[idx]
		}
		return nil
	}
	s.ensureGPOSMeta()
	if int(idx) >= s.gposLookupCount {
		return nil
	}
	if s.gposLookupDone[idx].Load() {
		return &s.gposLookups[idx]
	}
	s.gposLoadMu.Lock()
	if !s.gposLookupDone[idx].Load() {
		if s.gposParseState == nil {
			s.gposParseState = newGPOSParseCtx()
		}
		s.gposLookups[idx] = s.gposParseState.parseLookup(s.rawGPOS, s.gposLLOff, int(idx))
		s.gposLookupDone[idx].Store(true)
	}
	s.gposLoadMu.Unlock()
	return &s.gposLookups[idx]
}

// ensureGSUBMeta 并发安全惰性扫描GSUB表的ScriptList、FeatureList与各查找表类型，不解析任何Lookup子表
func (s *sfntShaping) ensureGSUBMeta() {
	if s == nil || len(s.rawGSUB) < 10 {
		return
	}
	s.gsubMetaOnce.Do(func() {
		llOff, count, types := readOTLookupTypes(s.rawGSUB, gsubTypeExtension)
		if count == 0 {
			return
		}
		hasFV := len(s.rawGSUB) >= 14 && binary.BigEndian.Uint16(s.rawGSUB[0:2]) == 1 && binary.BigEndian.Uint16(s.rawGSUB[2:4]) >= 1 && binary.BigEndian.Uint32(s.rawGSUB[10:14]) > 0
		s.gsubLLOff = llOff
		s.gsubLookupCount = count
		s.gsubLookupTypes = types
		s.gsubHasFV = hasFV
		s.gsubLookups = make([]otGSUBLookup, count)
		s.gsubLookupDone = make([]atomic.Bool, count)
		s.gsubDefault, s.gsubByScript = parseGSUBMetaTables(s.rawGSUB, count, hasFV)
	})
}

// ensureGSUBFeatureVars 并发安全惰性解析GSUB v1.1 FeatureVariations表
func (s *sfntShaping) ensureGSUBFeatureVars() {
	if s == nil || len(s.rawGSUB) < 14 {
		return
	}
	s.ensureGSUBMeta()
	if !s.gsubHasFV || s.gsubLookupCount == 0 {
		return
	}
	s.gsubFVOnce.Do(func() {
		s.gsubFeatureVars = parseFeatureVariations(s.rawGSUB, s.gsubLookupCount)
	})
}

// gsubLookupType 返回指定索引GSUB查找表的实际类型，不触发子表解析
// 入参: idx 查找表索引
// 返回: uint16 查找表类型编号，越界返回0
func (s *sfntShaping) gsubLookupType(idx uint16) uint16 {
	if s == nil {
		return 0
	}
	if len(s.rawGSUB) >= 10 {
		s.ensureGSUBMeta()
		if int(idx) < len(s.gsubLookupTypes) {
			return s.gsubLookupTypes[idx]
		}
		return 0
	}
	if int(idx) < len(s.gsubLookups) {
		return s.gsubLookups[idx].lookupType
	}
	return 0
}

// gsubLookupTotal 返回GSUB查找表总数
// 返回: int 查找表总数
func (s *sfntShaping) gsubLookupTotal() int {
	if s == nil {
		return 0
	}
	if len(s.rawGSUB) >= 10 {
		s.ensureGSUBMeta()
		return s.gsubLookupCount
	}
	return len(s.gsubLookups)
}

// getGSUBLookup 并发安全按需惰性解析并返回指定索引的GSUB查找表
// 入参: idx 查找表索引
// 返回: *otGSUBLookup 已解析的GSUB查找表指针，越界返回nil
func (s *sfntShaping) getGSUBLookup(idx uint16) *otGSUBLookup {
	if s == nil {
		return nil
	}
	if len(s.rawGSUB) < 10 {
		if int(idx) < len(s.gsubLookups) {
			return &s.gsubLookups[idx]
		}
		return nil
	}
	s.ensureGSUBMeta()
	if int(idx) >= s.gsubLookupCount {
		return nil
	}
	if s.gsubLookupDone[idx].Load() {
		return &s.gsubLookups[idx]
	}
	s.gsubLoadMu.Lock()
	if !s.gsubLookupDone[idx].Load() {
		if s.gsubParseState == nil {
			s.gsubParseState = newGSUBParseCtx()
		}
		s.gsubLookups[idx] = s.gsubParseState.parseLookup(s.rawGSUB, s.gsubLLOff, int(idx))
		s.gsubLookups[idx].firstMap = buildGSUBLookupFirstBitmap(&s.gsubLookups[idx])
		s.gsubLookups[idx].firstMapReady = true
		s.gsubLookupDone[idx].Store(true)
	}
	s.gsubLoadMu.Unlock()
	return &s.gsubLookups[idx]
}

// ensureVertSubst 并发安全按需构建vert与vrt2竖排字形单替换映射，仅解析竖排涉及的GSUB单替换查找表
func (s *sfntShaping) ensureVertSubst() {
	if s == nil || len(s.rawGSUB) < 10 {
		return
	}
	s.vertOnce.Do(func() {
		s.ensureGSUBMeta()
		if s.gsubLookupCount == 0 {
			return
		}
		collectVert := func(allowed map[uint16]bool) map[uint16]uint16 {
			featMap := collectFeatureLookupMap(s.rawGSUB, allowed, gsubVerticalFeatures, s.gsubLookupCount)
			if len(featMap) == 0 {
				return nil
			}
			vertMap := make(map[uint16]uint16)
			applyVert := func(idxs []uint16, overwrite bool) {
				var seenOff map[int]bool
				for _, idx := range idxs {
					if s.gsubLookupType(idx) != gsubTypeSingle {
						continue
					}
					lk := s.getGSUBLookup(idx)
					if lk == nil || lk.lookupType != gsubTypeSingle || len(lk.single) == 0 {
						continue
					}
					if off := lk.offset; off > 0 {
						if seenOff == nil {
							seenOff = make(map[int]bool)
						}
						if seenOff[off] {
							continue
						}
						seenOff[off] = true
					}
					for k, v := range lk.single {
						if overwrite {
							vertMap[k] = v
						} else if _, exists := vertMap[k]; !exists {
							vertMap[k] = v
						}
					}
				}
			}
			applyVert(featMap["vert"], false)
			applyVert(featMap["vrt2"], true)
			if len(vertMap) == 0 {
				return nil
			}
			return vertMap
		}
		scripts, order := parseScriptList(s.rawGSUB)
		vertAllowed, _ := selectScriptFeatureSet(scripts, order, "hani", "kana", "DFLT", "dflt", "latn")
		vertMap := collectVert(vertAllowed)
		if len(vertMap) == 0 && vertAllowed != nil {
			vertMap = collectVert(nil)
		}
		var vertByLang map[string]map[uint16]uint16
		for _, langTag := range cjkVerticalLangTags {
			if set, ok := selectScriptLangFeatureSet(scripts, langTag, "hani", "kana", "DFLT", "dflt", "latn"); ok {
				if vm := collectVert(set); len(vm) > 0 {
					if vertByLang == nil {
						vertByLang = make(map[string]map[uint16]uint16, 4)
					}
					vertByLang[langTag] = vm
					if vertMap == nil {
						vertMap = vm
					}
				}
			}
		}
		s.vertSubst = vertMap
		s.vertSubstByLang = vertByLang
	})
}

// hasActiveGSUBForLang 轻量判断指定脚本、语言系统标签与特性集合下是否存在有效GSUB查找表，不触发Lookup子表解析
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, coords 当前归一化可变轴坐标切片, featureTags 特性标签列表
// 返回: bool 是否存在可触发的GSUB查找表
func (s *sfntShaping) hasActiveGSUBForLang(script, lang string, coords []float64, featureTags ...string) bool {
	if s == nil {
		return false
	}
	s.ensureGSUBMeta()
	if s.gsubLookupTotal() == 0 {
		return false
	}
	sd := s.gsubForScriptLang(script, lang)
	if sd == nil {
		return false
	}
	if len(coords) > 0 && len(s.resolveGSUBFeatureLookups(sd, "rvrn", coords)) > 0 {
		return true
	}
	for _, tag := range featureTags {
		if len(s.resolveGSUBFeatureLookups(sd, tag, coords)) > 0 {
			return true
		}
	}
	return false
}

// hasActiveGPOSForLang 轻量判断指定脚本、语言系统标签与字偶距开关下是否存在有效GPOS或kern定位表，不触发Lookup子表解析
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, coords 当前归一化可变轴坐标切片, enableKern 是否启用字偶距定位
// 返回: bool 是否存在可触发的GPOS或kern定位表
func (s *sfntShaping) hasActiveGPOSForLang(script, lang string, coords []float64, enableKern bool) bool {
	if s == nil {
		return false
	}
	s.ensureGPOSMeta()
	sd := s.gposForScriptLang(script, lang)
	if sd != nil {
		if len(sd.baseLookups) > 0 || len(sd.chwsLookups) > 0 {
			return true
		}
		if enableKern && len(sd.kernLookups) > 0 {
			return true
		}
		if len(coords) > 0 {
			s.ensureGPOSFeatureVars()
			if s.gposFeatureVars != nil && len(s.gposFeatureVars.matchSubsts(coords)) > 0 {
				for _, tag := range []string{"dist", "curs", "mark", "mkmk", "abvm", "blwm", "chws"} {
					if len(s.resolveGPOSFeatureLookups(sd, tag, coords)) > 0 {
						return true
					}
				}
				if enableKern && len(s.resolveGPOSFeatureLookups(sd, "kern", coords)) > 0 {
					return true
				}
			}
		}
	}
	if enableKern && len(s.kernTables) > 0 {
		return true
	}
	return false
}

// hasActiveGPOSForPlainLang 在已知是否含组合附标与CJK标点前提下轻量判断是否存在可能生效的GPOS或kern定位表，避免纯常规文本触发无谓Mark定位
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, coords 当前归一化可变轴坐标切片, enableKern 是否启用字偶距, hasMarks 文本段是否含组合附标, hasCJKPunct 文本段是否含可挤压CJK标点
// 返回: bool 是否存在可能生效的GPOS或kern定位表
func (s *sfntShaping) hasActiveGPOSForPlainLang(script, lang string, coords []float64, enableKern, hasMarks, hasCJKPunct bool) bool {
	if s == nil {
		return false
	}
	s.ensureGPOSMeta()
	sd := s.gposForScriptLang(script, lang)
	if sd != nil {
		if enableKern && len(sd.kernLookups) > 0 {
			return true
		}
		if hasCJKPunct && len(sd.chwsLookups) > 0 {
			return true
		}
		if len(sd.baseLookups) > 0 && (hasMarks || !s.hasGDEF || sd.hasNonMarkBase) {
			return true
		}
		if len(coords) > 0 {
			s.ensureGPOSFeatureVars()
			if s.gposFeatureVars != nil && len(s.gposFeatureVars.matchSubsts(coords)) > 0 {
				for _, tag := range []string{"dist", "curs"} {
					if len(s.resolveGPOSFeatureLookups(sd, tag, coords)) > 0 {
						return true
					}
				}
				if hasMarks || !s.hasGDEF {
					for _, tag := range []string{"mark", "mkmk", "abvm", "blwm"} {
						if len(s.resolveGPOSFeatureLookups(sd, tag, coords)) > 0 {
							return true
						}
					}
				}
				if hasCJKPunct && len(s.resolveGPOSFeatureLookups(sd, "chws", coords)) > 0 {
					return true
				}
				if enableKern && len(s.resolveGPOSFeatureLookups(sd, "kern", coords)) > 0 {
					return true
				}
			}
		}
	}
	if enableKern && len(s.kernTables) > 0 {
		return true
	}
	return false
}

// hasGPOSFeatureForLang 轻量判断指定脚本与语言系统标签下是否存在指定GPOS特性，不触发Lookup子表解析
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, coords 当前归一化可变轴坐标切片, featureTag GPOS特性标签
// 返回: bool 是否存在该特性查找表
func (s *sfntShaping) hasGPOSFeatureForLang(script, lang string, coords []float64, featureTag string) bool {
	if s == nil {
		return false
	}
	s.ensureGPOSMeta()
	sd := s.gposForScriptLang(script, lang)
	return sd != nil && len(s.resolveGPOSFeatureLookups(sd, featureTag, coords)) > 0
}

// gposForScript 按脚本名查找对应的GPOS数据（支持v2/v1双向回退与DFLT默认回退）
// 入参: script OpenType脚本标签
// 返回: *gposScriptData 对应脚本的GPOS查找表集合，无数据返回nil
func (s *sfntShaping) gposForScript(script string) *gposScriptData {
	return s.gposForScriptLang(script, "")
}

// gposForScriptLang 按脚本名与BCP47/OpenType语言系统标签查找对应的GPOS数据
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码
// 返回: *gposScriptData 对应脚本与语言的GPOS查找表集合，无数据返回nil
func (s *sfntShaping) gposForScriptLang(script, lang string) *gposScriptData {
	if s == nil {
		return nil
	}
	s.ensureGPOSMeta()
	hasFV := s.gposHasFV || s.gposFeatureVars != nil
	langTag := normalizeOpenTypeLangTag(lang)
	pickLang := func(sd *gposScriptData) *gposScriptData {
		if sd == nil {
			return nil
		}
		if langTag != "" && len(sd.byLang) > 0 {
			if lsd := sd.byLang[langTag]; lsd != nil && (!lsd.empty() || (hasFV && len(lsd.allowedFeatures) > 0)) {
				return lsd
			}
		}
		if !sd.empty() || (hasFV && len(sd.allowedFeatures) > 0) {
			return sd
		}
		return nil
	}
	if script != "" && len(s.gposByScript) > 0 {
		if sd := pickLang(s.gposByScript[script]); sd != nil {
			return sd
		}
		if alt := fallbackOpenTypeScriptTag(script); alt != "" {
			if sd := pickLang(s.gposByScript[alt]); sd != nil {
				return sd
			}
		}
		if sd := pickLang(s.gposByScript["DFLT"]); sd != nil {
			return sd
		}
		if sd := pickLang(s.gposByScript["dflt"]); sd != nil {
			return sd
		}
	}
	return pickLang(&s.gposDefault)
}

// gsubForScript 按脚本名查找对应的GSUB数据（支持v2/v1双向回退与DFLT默认回退）
// 入参: script OpenType脚本标签
// 返回: *gsubScriptData 对应脚本的GSUB特征数据，无数据返回nil
func (s *sfntShaping) gsubForScript(script string) *gsubScriptData {
	return s.gsubForScriptLang(script, "")
}

// gsubForScriptLang 按脚本名与BCP47/OpenType语言系统标签查找对应的GSUB数据
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码
// 返回: *gsubScriptData 对应脚本与语言的GSUB特征数据，无数据返回nil
func (s *sfntShaping) gsubForScriptLang(script, lang string) *gsubScriptData {
	if s == nil {
		return nil
	}
	s.ensureGSUBMeta()
	hasFV := s.gsubHasFV || s.gsubFeatureVars != nil
	langTag := normalizeOpenTypeLangTag(lang)
	pickLang := func(sd *gsubScriptData) *gsubScriptData {
		if sd == nil {
			return nil
		}
		if langTag != "" && len(sd.byLang) > 0 {
			if lsd := sd.byLang[langTag]; lsd != nil && (!lsd.empty() || (hasFV && len(lsd.allowedFeatures) > 0)) {
				return lsd
			}
		}
		if !sd.empty() || (hasFV && len(sd.allowedFeatures) > 0) {
			return sd
		}
		return nil
	}
	if script != "" && len(s.gsubByScript) > 0 {
		if sd := pickLang(s.gsubByScript[script]); sd != nil {
			return sd
		}
		if alt := fallbackOpenTypeScriptTag(script); alt != "" {
			if sd := pickLang(s.gsubByScript[alt]); sd != nil {
				return sd
			}
		}
		if sd := pickLang(s.gsubByScript["DFLT"]); sd != nil {
			return sd
		}
		if sd := pickLang(s.gsubByScript["dflt"]); sd != nil {
			return sd
		}
	}
	return pickLang(&s.gsubDefault)
}

// evalVarDelta 通过GDEF v1.3 ItemVariationStore求值单个VariationIndex在给定轴坐标下的设计单位增量
// 入参: v VariationIndex索引对, coords 当前归一化可变轴坐标切片
// 返回: float64 设计单位变体增量
func (s *sfntShaping) evalVarDelta(v otVarIndex, coords []float64) float64 {
	if s == nil || !v.valid || s.itemVarStore == nil || len(coords) == 0 {
		return 0
	}
	d, ok := s.itemVarStore.delta(int(v.outer), int(v.inner), coords)
	if !ok {
		return 0
	}
	return d
}

// resolveGPOSFeatureLookups 结合GPOS v1.1 FeatureVariations返回指定脚本数据与特征标签在给定轴坐标下的有效查找表索引
// 入参: sd 单脚本GPOS数据, tag 特征标签, coords 当前归一化可变轴坐标切片
// 返回: []uint16 生效的升序去重查找表索引切片
func (s *sfntShaping) resolveGPOSFeatureLookups(sd *gposScriptData, tag string, coords []float64) []uint16 {
	if sd == nil {
		return nil
	}
	base := sd.features[tag]
	if len(coords) == 0 {
		return base
	}
	s.ensureGPOSFeatureVars()
	if s.gposFeatureVars == nil {
		return base
	}
	return s.gposFeatureVars.resolveTagLookups(sd.allowedFeatures, tag, base, coords)
}

// resolveGSUBFeatureLookups 结合GSUB v1.1 FeatureVariations返回指定脚本数据与特征标签在给定轴坐标下的有效查找表索引
// 入参: sd 单脚本GSUB数据, tag 特征标签, coords 当前归一化可变轴坐标切片
// 返回: []uint16 生效的升序去重查找表索引切片
func (s *sfntShaping) resolveGSUBFeatureLookups(sd *gsubScriptData, tag string, coords []float64) []uint16 {
	if sd == nil {
		return nil
	}
	base := sd.features[tag]
	if len(coords) == 0 {
		return base
	}
	s.ensureGSUBFeatureVars()
	if s.gsubFeatureVars == nil {
		return base
	}
	return s.gsubFeatureVars.resolveTagLookups(sd.allowedFeatures, tag, base, coords)
}

// pairDeltaWithCoords 查询指定脚本及字偶在GPOS PairPos或kern表中的全部8个定位分量调整值（含VariationIndex与FeatureVariations）
// 入参: script OpenType脚本标签, leftGID 左侧字形编号, rightGID 右侧字形编号, coords 归一化可变轴坐标切片
// 返回: PairAdjustment 原始设计单位8分量调整值, bool 是否存在匹配调整
func (s *sfntShaping) pairDeltaWithCoords(script string, leftGID, rightGID uint16, coords []float64) (PairAdjustment, bool) {
	if s == nil {
		return PairAdjustment{}, false
	}
	if sd := s.gposForScript(script); sd != nil {
		var total PairAdjustment
		matched := false
		useFV := false
		if len(coords) > 0 {
			s.ensureGPOSFeatureVars()
			useFV = s.gposFeatureVars != nil && len(s.gposFeatureVars.matchSubsts(coords)) > 0
		}
		idxs := sd.kernDistLookups
		if useFV {
			idxs = mergeSortedLookups(
				s.resolveGPOSFeatureLookups(sd, "kern", coords),
				s.resolveGPOSFeatureLookups(sd, "dist", coords),
			)
		}
		for _, idx := range idxs {
			if s.gposLookupType(idx) != gposTypePair {
				continue
			}
			lk := s.getGPOSLookup(idx)
			if lk == nil || len(lk.pairs) == 0 {
				continue
			}
			pl := gposPairLookup{subtables: lk.pairs}
			if d, ok := pl.lookup(leftGID, rightGID); ok {
				total.XPlacement1 += float64(d.xPlacement1) + s.evalVarDelta(d.xPlace1Var, coords)
				total.YPlacement1 += float64(d.yPlacement1) + s.evalVarDelta(d.yPlace1Var, coords)
				total.XAdvance1 += float64(d.xAdvance1) + s.evalVarDelta(d.xAdv1Var, coords)
				total.YAdvance1 += float64(d.yAdvance1) + s.evalVarDelta(d.yAdv1Var, coords)
				total.XPlacement2 += float64(d.xPlacement2) + s.evalVarDelta(d.xPlace2Var, coords)
				total.YPlacement2 += float64(d.yPlacement2) + s.evalVarDelta(d.yPlace2Var, coords)
				total.XAdvance2 += float64(d.xAdvance2) + s.evalVarDelta(d.xAdv2Var, coords)
				total.YAdvance2 += float64(d.yAdvance2) + s.evalVarDelta(d.yAdv2Var, coords)
				matched = true
			}
		}
		if matched {
			return total, true
		}
	}
	if len(s.kernTables) > 0 {
		total := 0
		matched := false
		for _, kt := range s.kernTables {
			if v, ok := kt.lookup(leftGID, rightGID); ok {
				if kt.override {
					total = int(v)
				} else {
					total += int(v)
				}
				matched = true
			}
		}
		if matched {
			return PairAdjustment{XAdvance1: float64(total)}, true
		}
	}
	return PairAdjustment{}, false
}

// isMarkGlyph 按GDEF GlyphClassDef与512位附标过滤位图判断字形是否属于组合附标类
// 入参: gid 字形编号
// 返回: bool 是否为组合附标字形
func (s *sfntShaping) isMarkGlyph(gid uint16) bool {
	if s == nil || !s.hasMarks {
		return false
	}
	if gid < s.markMinGID || gid > s.markMaxGID || s.markMask[(gid>>6)&7]&(uint64(1)<<(gid&63)) == 0 {
		return false
	}
	return s.glyphClassDef.lookup(gid) == gdefClassMark
}

// markOffsetForScriptWithCoords 结合GDEF分类、Anchor Format 3可变增量与连字分量索引在GPOS附标表中计算位移（设计单位）
// 入参: script OpenType脚本标签, baseGID 基准字形编号, markGID 附标字形编号, compIdx 连字分量索引（负值表示自动匹配）, coords 归一化可变轴坐标切片
// 返回: float64 设计单位X位移, float64 设计单位Y位移, bool 是否命中锚点
func (s *sfntShaping) markOffsetForScriptWithCoords(script string, baseGID, markGID uint16, compIdx int, coords []float64) (dx, dy float64, ok bool) {
	if s == nil {
		return 0, 0, false
	}
	sd := s.gposForScript(script)
	if sd == nil {
		return 0, 0, false
	}
	var baseCls uint16
	if s.hasGDEF {
		markCls := s.glyphClassDef.lookup(markGID)
		if markCls != 0 && markCls != gdefClassMark {
			return 0, 0, false
		}
		baseCls = s.glyphClassDef.lookup(baseGID)
	}
	tryType := func(wantType uint16) (float64, float64, bool) {
		for _, idx := range sd.markLookups {
			if s.gposLookupType(idx) != wantType {
				continue
			}
			lk := s.getGPOSLookup(idx)
			if lk == nil || len(lk.marks) == 0 {
				continue
			}
			ml := gposMarkLookup{subtables: lk.marks}
			if x, y, found := ml.lookupComponentWithVar(baseGID, markGID, compIdx, s.itemVarStore, coords); found {
				return x, y, true
			}
		}
		return 0, 0, false
	}
	switch baseCls {
	case gdefClassMark:
		if x, y, found := tryType(gposTypeMarkToMark); found {
			return x, y, true
		}
	case gdefClassLigature:
		if x, y, found := tryType(gposTypeMarkToLigature); found {
			return x, y, true
		}
	case gdefClassBase:
		if x, y, found := tryType(gposTypeMarkToBase); found {
			return x, y, true
		}
	}
	if compIdx >= 0 {
		if x, y, found := tryType(gposTypeMarkToLigature); found {
			return x, y, true
		}
	}
	if x, y, found := tryType(gposTypeMarkToBase); found {
		return x, y, true
	}
	if x, y, found := tryType(gposTypeMarkToLigature); found {
		return x, y, true
	}
	if x, y, found := tryType(gposTypeMarkToMark); found {
		return x, y, true
	}
	return 0, 0, false
}

// applyGPOSLookupAtDir 按文本方向在指定字形位置执行单个GPOS查找表并叠加GDEF v1.3可变增量更新设计空间状态数组（受跨递归共享步数预算约束）
// 入参: gids 字形编号序列, compIdxs 连字分量索引（可为nil）, state 设计空间定位状态数组, pos 目标位置下标, lkIdx 查找表索引, coords 归一化可变轴坐标切片, depth 递归深度, budget 跨递归共享剩余查找步数指针, rtl 是否为从右到左段落
// 返回: int 位置推进步长, bool 是否命中调整
func (s *sfntShaping) applyGPOSLookupAtDir(gids []uint16, compIdxs []int, state []gposRunState, pos int, lkIdx uint16, coords []float64, depth int, budget *int, rtl bool) (int, bool) {
	if depth > 8 || pos < 0 || pos >= len(gids) {
		return 1, false
	}
	lk := s.getGPOSLookup(lkIdx)
	if lk == nil {
		return 1, false
	}
	if budget != nil {
		if *budget <= 0 {
			return 1, false
		}
		*budget--
	}
	if s.shouldSkipGlyph(gids[pos], lk.lookupFlag, lk.markFilterSet) {
		return 1, false
	}
	gidAt := func(i int) uint16 {
		return gids[i]
	}
	switch lk.lookupType {
	case gposTypeSingle:
		for i := range lk.single {
			if d, ok := lk.single[i].lookup(gids[pos]); ok {
				dxAdv := float64(d.xAdvance) + s.evalVarDelta(d.xAdvVar, coords)
				state[pos].xPlace += float64(d.xPlacement) + s.evalVarDelta(d.xPlaceVar, coords)
				state[pos].yPlace += float64(d.yPlacement) + s.evalVarDelta(d.yPlaceVar, coords)
				state[pos].xAdv += dxAdv
				state[pos].yAdv += float64(d.yAdvance) + s.evalVarDelta(d.yAdvVar, coords)
				if rtl {
					state[pos].rtlAdvShift += dxAdv
				}
				return 1, true
			}
		}
	case gposTypePair:
		nextPos := s.nextActiveIndex(len(gids), gidAt, pos, lk.lookupFlag, lk.markFilterSet)
		if nextPos < 0 {
			return 1, false
		}
		for i := range lk.pairs {
			if d, hasSecond, ok := lk.pairs[i].lookupWithSecond(gids[pos], gids[nextPos]); ok {
				dxAdv1 := float64(d.xAdvance1) + s.evalVarDelta(d.xAdv1Var, coords)
				dxAdv2 := float64(d.xAdvance2) + s.evalVarDelta(d.xAdv2Var, coords)
				state[pos].xPlace += float64(d.xPlacement1) + s.evalVarDelta(d.xPlace1Var, coords)
				state[pos].yPlace += float64(d.yPlacement1) + s.evalVarDelta(d.yPlace1Var, coords)
				state[pos].xAdv += dxAdv1
				state[pos].yAdv += float64(d.yAdvance1) + s.evalVarDelta(d.yAdv1Var, coords)
				state[nextPos].xPlace += float64(d.xPlacement2) + s.evalVarDelta(d.xPlace2Var, coords)
				state[nextPos].yPlace += float64(d.yPlacement2) + s.evalVarDelta(d.yPlace2Var, coords)
				state[nextPos].xAdv += dxAdv2
				state[nextPos].yAdv += float64(d.yAdvance2) + s.evalVarDelta(d.yAdv2Var, coords)
				if rtl {
					state[pos].rtlAdvShift += dxAdv1
					state[nextPos].rtlAdvShift += dxAdv2
				}
				if hasSecond {
					return nextPos - pos + 1, true
				}
				return 1, true
			}
		}
	case gposTypeCursive:
		nextPos := s.nextActiveIndex(len(gids), gidAt, pos, lk.lookupFlag, lk.markFilterSet)
		if nextPos < 0 {
			return 1, false
		}
		for i := range lk.cursive {
			curRec, ok1 := lk.cursive[i].lookup(gids[pos])
			if !ok1 || !curRec.exit.ok {
				continue
			}
			nextRec, ok2 := lk.cursive[i].lookup(gids[nextPos])
			if !ok2 || !nextRec.entry.ok {
				continue
			}
			exitX := float64(curRec.exit.x) + s.evalVarDelta(curRec.exit.xVar, coords)
			exitY := float64(curRec.exit.y) + s.evalVarDelta(curRec.exit.yVar, coords)
			entryX := float64(nextRec.entry.x) + s.evalVarDelta(nextRec.entry.xVar, coords)
			entryY := float64(nextRec.entry.y) + s.evalVarDelta(nextRec.entry.yVar, coords)
			if lk.lookupFlag&lookupFlagRightToLeft != 0 {
				if state[pos].cursiveExitApplied {
					state[pos].xPlace += state[pos].cursiveExitShift
					state[pos].xAdv += state[pos].cursiveExitShift
				}
				state[nextPos].xAdv = state[nextPos].xPlace + state[nextPos].rtlAdvShift + entryX - state[nextPos].origAdv
				state[pos].xPlace -= exitX
				state[pos].xAdv -= exitX
				state[pos].cursiveExitApplied = true
				state[pos].cursiveExitShift = exitX
				state[pos].cursiveNext = nextPos
				state[pos].cursiveDY = entryY - exitY
			} else {
				if state[nextPos].cursiveEntryApplied {
					state[nextPos].xPlace += state[nextPos].cursiveEntryShift
					state[nextPos].xAdv += state[nextPos].cursiveEntryShift
				}
				state[pos].xAdv = state[pos].xPlace + exitX - state[pos].origAdv
				state[nextPos].xPlace -= entryX
				state[nextPos].xAdv -= entryX
				state[nextPos].cursiveEntryApplied = true
				state[nextPos].cursiveEntryShift = entryX
				state[nextPos].cursiveNext = pos
				state[nextPos].cursiveDY = exitY - entryY
			}
			return 1, true
		}
	case gposTypeMarkToBase:
		if s.hasGDEF && s.glyphClassDef.lookup(gids[pos]) != gdefClassMark {
			return 1, false
		}
		basePos := -1
		for k := pos - 1; k >= 0; k-- {
			if s.hasGDEF {
				cls := s.glyphClassDef.lookup(gids[k])
				if cls == gdefClassMark {
					continue
				}
				if cls == gdefClassBase || cls == 0 {
					basePos = k
				}
				break
			}
			if state[k].attached {
				continue
			}
			basePos = k
			break
		}
		if basePos < 0 {
			return 1, false
		}
		for i := range lk.marks {
			if dx, dy, ok := lk.marks[i].lookupComponentWithVar(gids[basePos], gids[pos], -1, s.itemVarStore, coords); ok {
				state[pos].attached = true
				state[pos].attachParent = basePos
				state[pos].attachDX = dx
				state[pos].attachDY = dy
				return 1, true
			}
		}
	case gposTypeMarkToLigature:
		if s.hasGDEF && s.glyphClassDef.lookup(gids[pos]) != gdefClassMark {
			return 1, false
		}
		ligPos := -1
		for k := pos - 1; k >= 0; k-- {
			if s.hasGDEF {
				cls := s.glyphClassDef.lookup(gids[k])
				if cls == gdefClassMark {
					continue
				}
				if cls == gdefClassLigature || cls == 0 {
					ligPos = k
				}
				break
			}
			if state[k].attached {
				continue
			}
			ligPos = k
			break
		}
		if ligPos < 0 {
			return 1, false
		}
		comp := -1
		if pos < len(compIdxs) {
			comp = compIdxs[pos]
		}
		for i := range lk.marks {
			if dx, dy, ok := lk.marks[i].lookupComponentWithVar(gids[ligPos], gids[pos], comp, s.itemVarStore, coords); ok {
				state[pos].attached = true
				state[pos].attachParent = ligPos
				state[pos].attachDX = dx
				state[pos].attachDY = dy
				return 1, true
			}
		}
	case gposTypeMarkToMark:
		if s.hasGDEF && s.glyphClassDef.lookup(gids[pos]) != gdefClassMark {
			return 1, false
		}
		prevPos := s.prevActiveIndex(gidAt, pos, lk.lookupFlag, lk.markFilterSet)
		if prevPos < 0 {
			return 1, false
		}
		if s.hasGDEF && s.glyphClassDef.lookup(gids[prevPos]) != gdefClassMark {
			return 1, false
		}
		for i := range lk.marks {
			if dx, dy, ok := lk.marks[i].lookupComponentWithVar(gids[prevPos], gids[pos], -1, s.itemVarStore, coords); ok {
				state[pos].attached = true
				state[pos].attachParent = prevPos
				state[pos].attachDX = dx
				state[pos].attachDY = dy
				return 1, true
			}
		}
	case gposTypeContext, gposTypeChaining:
		bIdxs, gIdxs, mayHit := lk.ctxIndex.candidates(gids[pos])
		if !mayHit {
			return 1, false
		}
		var posBuf [16]int
		tryRule := func(i int) (int, bool) {
			inPos, ok := s.matchContextRule(&lk.context[i], len(gids), gidAt, pos, lk.lookupFlag, lk.markFilterSet, posBuf[:0])
			if !ok {
				return 1, false
			}
			applied := false
			for _, rec := range lk.context[i].records {
				if budget != nil && *budget <= 0 {
					break
				}
				if int(rec.seqIndex) < len(inPos) {
					if _, hit := s.applyGPOSLookupAtDir(gids, compIdxs, state, inPos[rec.seqIndex], rec.lookupIndex, coords, depth+1, budget, rtl); hit {
						applied = true
					}
				}
			}
			if len(lk.context[i].records) == 0 || applied {
				step := inPos[len(inPos)-1] - pos + 1
				if step < 1 {
					step = 1
				}
				return step, true
			}
			return 1, false
		}
		if lk.ctxIndex == nil || !lk.ctxIndex.hasBuckets {
			for i := range lk.context {
				if step, hit := tryRule(i); hit {
					return step, true
				}
			}
		} else {
			bi, gi := 0, 0
			for bi < len(bIdxs) || gi < len(gIdxs) {
				var i int
				if gi >= len(gIdxs) || (bi < len(bIdxs) && bIdxs[bi] < gIdxs[gi]) {
					i = bIdxs[bi]
					bi++
				} else if bi >= len(bIdxs) || gIdxs[gi] < bIdxs[bi] {
					i = gIdxs[gi]
					gi++
				} else {
					i = bIdxs[bi]
					bi++
					gi++
				}
				if step, hit := tryRule(i); hit {
					return step, true
				}
			}
		}
	}
	return 1, false
}

// applyGPOSWithFeaturesForLangCoordsDirInto 按脚本、语言系统标签、文本方向与可变轴坐标执行GPOS定位（含FeatureVariations、VariationIndex与RTL视觉侧xAdvance偏移）
// 入参: dst 可复用输出缓冲, script OpenType脚本标签, lang 语言标签或BCP47语言码, gids 字形编号序列, advances 各字形原始1000-EM水平前进宽度, compIdxs 连字分量索引, unitsPerEm 每EM设计单位数, enableKern 是否启用字偶距, rtl 是否为从右到左段落, coords 归一化可变轴坐标切片, extraFeatures 额外启用的GPOS特性标签列表
// 返回: []GlyphPos 各字形在1000-EM空间中的定位偏移与前进增量
func (s *sfntShaping) applyGPOSWithFeaturesForLangCoordsDirInto(dst []GlyphPos, script, lang string, gids []uint16, advances []float64, compIdxs []int, unitsPerEm float64, enableKern, rtl bool, coords []float64, extraFeatures ...string) []GlyphPos {
	n := len(gids)
	var out []GlyphPos
	if cap(dst) >= n {
		out = dst[:n]
		clear(out)
	} else {
		out = make([]GlyphPos, n)
	}
	if s == nil || n == 0 {
		return out
	}
	sd := s.gposForScriptLang(script, lang)
	var lookups []uint16
	hasKernGPOS := false
	useFV := false
	if len(coords) > 0 {
		s.ensureGPOSFeatureVars()
		useFV = s.gposFeatureVars != nil && len(s.gposFeatureVars.matchSubsts(coords)) > 0
	}
	if sd != nil {
		if useFV {
			var collected []uint16
			for _, tag := range []string{"dist", "curs", "mark", "mkmk", "abvm", "blwm"} {
				collected = append(collected, s.resolveGPOSFeatureLookups(sd, tag, coords)...)
			}
			if enableKern {
				kLks := s.resolveGPOSFeatureLookups(sd, "kern", coords)
				if len(kLks) > 0 {
					hasKernGPOS = true
					collected = append(collected, kLks...)
				}
			}
			for _, tag := range extraFeatures {
				collected = append(collected, s.resolveGPOSFeatureLookups(sd, tag, coords)...)
			}
			if len(collected) > 0 {
				slices.Sort(collected)
				lookups = slices.Compact(collected)
			}
		} else {
			hasKernGPOS = enableKern && len(sd.kernLookups) > 0
			switch {
			case len(extraFeatures) == 0:
				if enableKern {
					lookups = sd.baseKernLookups
				} else {
					lookups = sd.baseLookups
				}
			case len(extraFeatures) == 1 && extraFeatures[0] == "chws":
				if enableKern {
					lookups = sd.baseKernChwsLookups
				} else {
					lookups = sd.baseChwsLookups
				}
			default:
				var extraLookups []uint16
				if len(sd.features) > 0 {
					extraLookups = mergeFeatureLookups(sd.features, extraFeatures...)
				}
				if len(extraLookups) == 0 {
					if enableKern {
						lookups = sd.baseKernLookups
					} else {
						lookups = sd.baseLookups
					}
				} else if enableKern {
					lookups = mergeSortedLookups(sd.baseKernLookups, extraLookups)
				} else {
					lookups = mergeSortedLookups(sd.baseLookups, extraLookups)
				}
			}
		}
	}
	useLegacyKern := enableKern && !hasKernGPOS && len(s.kernTables) > 0
	if len(lookups) == 0 && !useLegacyKern {
		return out
	}
	if unitsPerEm <= 0 {
		unitsPerEm = 1000
	}
	toDesign := unitsPerEm / 1000.0
	toEM := 1000.0 / unitsPerEm
	var stateStack [128]gposRunState
	var state []gposRunState
	if n <= len(stateStack) {
		state = stateStack[:n]
	} else {
		state = make([]gposRunState, n)
	}
	for i := 0; i < n; i++ {
		adv := 0.0
		if i < len(advances) {
			adv = advances[i] * toDesign
		}
		state[i] = gposRunState{origAdv: adv, attachParent: -1, cursiveNext: -1}
	}
	gposTotal := s.gposLookupTotal()
	stepBudget := otShapingStepBudget(n)
	for _, lkIdx := range lookups {
		if stepBudget <= 0 {
			break
		}
		if int(lkIdx) >= gposTotal {
			continue
		}
		for pos := 0; pos < n && stepBudget > 0; {
			step, _ := s.applyGPOSLookupAtDir(gids, compIdxs, state, pos, lkIdx, coords, 0, &stepBudget, rtl)
			if step < 1 {
				step = 1
			}
			pos += step
		}
	}
	if useLegacyKern {
		lastBase := -1
		for i := 0; i < n; i++ {
			if s.isMarkGlyph(gids[i]) {
				continue
			}
			if lastBase >= 0 {
				total := 0
				matched := false
				for _, kt := range s.kernTables {
					if v, ok := kt.lookup(gids[lastBase], gids[i]); ok {
						if kt.override {
							total = int(v)
						} else {
							total += int(v)
						}
						matched = true
					}
				}
				if matched {
					state[lastBase].xAdv += float64(total)
					if rtl {
						state[lastBase].rtlAdvShift += float64(total)
					}
				}
			}
			lastBase = i
		}
	}
	hasComplex := false
	for i := 0; i < n; i++ {
		if state[i].attached || state[i].cursiveNext >= 0 {
			hasComplex = true
			break
		}
	}
	if !hasComplex {
		for i := 0; i < n; i++ {
			out[i] = GlyphPos{
				XOffset:  (state[i].xPlace + state[i].rtlAdvShift) * toEM,
				YOffset:  state[i].yPlace * toEM,
				XAdvance: state[i].xAdv * toEM,
				YAdvance: state[i].yAdv * toEM,
			}
		}
		return out
	}
	cursiveState := make([]uint8, n)
	cursiveY := make([]float64, n)
	var cursiveChain []int
	for i := 0; i < n; i++ {
		if cursiveState[i] != 0 {
			continue
		}
		cursiveChain = cursiveChain[:0]
		cur := i
		var tailY float64
		for cur >= 0 && cur < n {
			if cursiveState[cur] == 2 {
				tailY = cursiveY[cur]
				break
			}
			if cursiveState[cur] == 1 {
				tailY = 0
				break
			}
			cursiveState[cur] = 1
			cursiveChain = append(cursiveChain, cur)
			nxt := state[cur].cursiveNext
			if nxt < 0 || nxt >= n {
				tailY = 0
				break
			}
			cur = nxt
		}
		accY := tailY
		for k := len(cursiveChain) - 1; k >= 0; k-- {
			idx := cursiveChain[k]
			y := state[idx].yPlace
			if state[idx].cursiveNext >= 0 && state[idx].cursiveNext < n {
				y += state[idx].cursiveDY + accY
			}
			cursiveY[idx] = y
			cursiveState[idx] = 2
			accY = y
		}
	}
	curX := make([]float64, n)
	accX := 0.0
	for i := 0; i < n; i++ {
		curX[i] = accX
		if !state[i].attached {
			accX += state[i].origAdv + state[i].xAdv
		}
	}
	absResolved := make([]bool, n)
	absX := make([]float64, n)
	absY := make([]float64, n)
	var resolveAbs func(idx, depth int) (float64, float64)
	resolveAbs = func(idx, depth int) (float64, float64) {
		if idx < 0 || idx >= n || depth > 32 {
			return 0, 0
		}
		if absResolved[idx] {
			return absX[idx], absY[idx]
		}
		absResolved[idx] = true
		if state[idx].attached && state[idx].attachParent >= 0 {
			px, py := resolveAbs(state[idx].attachParent, depth+1)
			absX[idx] = px + state[idx].attachDX + state[idx].xPlace
			absY[idx] = py + state[idx].attachDY + cursiveY[idx]
		} else {
			absX[idx] = curX[idx] + state[idx].xPlace + state[idx].rtlAdvShift
			absY[idx] = cursiveY[idx]
		}
		return absX[idx], absY[idx]
	}
	for i := 0; i < n; i++ {
		ax, ay := resolveAbs(i, 0)
		xAdv := state[i].xAdv * toEM
		if state[i].attached {
			xAdv = -state[i].origAdv * toEM
		}
		out[i] = GlyphPos{
			XOffset:  (ax - curX[i]) * toEM,
			YOffset:  ay * toEM,
			XAdvance: xAdv,
			YAdvance: state[i].yAdv * toEM,
			Attached: state[i].attached,
		}
	}
	return out
}

// halfWidthAdjustWithCoords 查询指定字形在GPOS halt(横排)或vhal(竖排)特性中的半角宽度挤压定位调整（含VariationIndex）
// 入参: script OpenType脚本标签, gid 目标字形编号, vertical 是否查询竖排vhal特性, unitsPerEm 字体每EM设计单位数, coords 归一化可变轴坐标切片
// 返回: float64 1000-EM水平或垂直位置偏移, float64 1000-EM前进增量, bool 是否命中halt/vhal调整
func (s *sfntShaping) halfWidthAdjustWithCoords(script string, gid uint16, vertical bool, unitsPerEm float64, coords []float64) (float64, float64, bool) {
	if s == nil {
		return 0, 0, false
	}
	sd := s.gposForScript(script)
	if sd == nil {
		return 0, 0, false
	}
	tag := "halt"
	if vertical {
		tag = "vhal"
	}
	lookups := s.resolveGPOSFeatureLookups(sd, tag, coords)
	if len(lookups) == 0 {
		return 0, 0, false
	}
	if unitsPerEm <= 0 {
		unitsPerEm = 1000
	}
	toEM := 1000.0 / unitsPerEm
	var place, adv float64
	matched := false
	for _, lkIdx := range lookups {
		if s.gposLookupType(lkIdx) != gposTypeSingle {
			continue
		}
		lk := s.getGPOSLookup(lkIdx)
		if lk == nil || lk.lookupType != gposTypeSingle {
			continue
		}
		for i := range lk.single {
			if d, ok := lk.single[i].lookup(gid); ok {
				if vertical {
					place += float64(d.yPlacement) + s.evalVarDelta(d.yPlaceVar, coords)
					adv += float64(d.yAdvance) + s.evalVarDelta(d.yAdvVar, coords)
				} else {
					place += float64(d.xPlacement) + s.evalVarDelta(d.xPlaceVar, coords)
					adv += float64(d.xAdvance) + s.evalVarDelta(d.xAdvVar, coords)
				}
				matched = true
				break
			}
		}
	}
	if !matched {
		return 0, 0, false
	}
	return place * toEM, adv * toEM, true
}

// verticalGlyph 查询默认GSUB vrt2/vert竖排字形替换结果
// 入参: gid 原始字形编号
// 返回: uint16 竖排替换字形编号, bool 是否存在替换
func (s *sfntShaping) verticalGlyph(gid uint16) (uint16, bool) {
	if s == nil {
		return 0, false
	}
	s.ensureVertSubst()
	if len(s.vertSubst) == 0 {
		return 0, false
	}
	vg, ok := s.vertSubst[gid]
	return vg, ok
}

// verticalGlyphForLang 按OpenType语言系统标签(ZHS/ZHT/JAN/KOR等)查询竖排替换字形，未命中回退默认竖排映射
// 入参: gid 原始字形编号, lang 语言标签或BCP47语言码
// 返回: uint16 竖排替换字形编号, bool 是否存在替换
func (s *sfntShaping) verticalGlyphForLang(gid uint16, lang string) (uint16, bool) {
	if s == nil {
		return 0, false
	}
	s.ensureVertSubst()
	if tag := normalizeOpenTypeLangTag(lang); tag != "" && len(s.vertSubstByLang) > 0 {
		if m, ok := s.vertSubstByLang[tag]; ok {
			if vg, hit := m[gid]; hit {
				return vg, true
			}
		}
	}
	return s.verticalGlyph(gid)
}

// arabicFormGlyphForLang 按语言系统标签查询指定阿拉伯语呈现形式特征(isol/init/medi/fina)的GSUB单替换字形
// 入参: gid 原始字形编号, form 呈现形式特征名（isol/init/medi/fina）, lang 语言标签或BCP47语言码
// 返回: uint16 替换字形编号, bool 是否存在替换
func (s *sfntShaping) arabicFormGlyphForLang(gid uint16, form, lang string) (uint16, bool) {
	sd := s.gsubForScriptLang("arab", lang)
	if sd == nil {
		return 0, false
	}
	switch form {
	case "isol", "init", "medi", "fina":
	default:
		return 0, false
	}
	for _, idx := range sd.features[form] {
		if s.gsubLookupType(idx) != gsubTypeSingle {
			continue
		}
		lk := s.getGSUBLookup(idx)
		if lk == nil || len(lk.single) == 0 {
			continue
		}
		if repl, ok := lk.single[gid]; ok {
			return repl, true
		}
	}
	return 0, false
}

// hasArabicGSUB 判断字体是否包含阿拉伯语脚本的GSUB连写、扩展形式或必需连字特征
// 返回: bool 是否具备阿拉伯语GSUB特征
func (s *sfntShaping) hasArabicGSUB() bool {
	if s == nil {
		return false
	}
	s.ensureGSUBMeta()
	hasFeat := func(sd *gsubScriptData) bool {
		return len(sd.features["isol"]) > 0 || len(sd.features["init"]) > 0 || len(sd.features["medi"]) > 0 || len(sd.features["fina"]) > 0 || len(sd.features["med2"]) > 0 || len(sd.features["fin2"]) > 0 || len(sd.features["fin3"]) > 0 || len(sd.features["stch"]) > 0 || len(sd.features["rlig"]) > 0 || len(sd.features["calt"]) > 0 || len(sd.features["ccmp"]) > 0
	}
	if sd := s.gsubByScript["arab"]; sd != nil {
		if hasFeat(sd) {
			return true
		}
		for _, lsd := range sd.byLang {
			if lsd != nil && hasFeat(lsd) {
				return true
			}
		}
	}
	return false
}

// matchLigatureForScript 按脚本匹配字形切片前缀对应的GSUB连字替换规则
// 入参: script OpenType脚本标签, gids 待匹配字形编号序列
// 返回: uint16 连字目标字形编号, int 消耗的输入字形数, bool 是否匹配成功
func (s *sfntShaping) matchLigatureForScript(script string, gids []uint16) (uint16, int, bool) {
	if s == nil || len(gids) < 2 {
		return 0, 0, false
	}
	sd := s.gsubForScript(script)
	if sd == nil || len(sd.ligLookups) == 0 {
		return 0, 0, false
	}
	var bestGID uint16
	bestNeed := 0
	var seenOff map[int]bool
	for _, idx := range sd.ligLookups {
		if s.gsubLookupType(idx) != gsubTypeLigature {
			continue
		}
		lk := s.getGSUBLookup(idx)
		if lk == nil || len(lk.ligatures) == 0 {
			continue
		}
		if off := lk.offset; off > 0 {
			if seenOff == nil {
				seenOff = make(map[int]bool)
			}
			if seenOff[off] {
				continue
			}
			seenOff[off] = true
		}
		for _, r := range lk.ligatures[gids[0]] {
			need := 1 + len(r.components)
			if need <= bestNeed || len(gids) < need {
				continue
			}
			matched := true
			for i, comp := range r.components {
				if gids[1+i] != comp {
					matched = false
					break
				}
			}
			if matched {
				bestGID = r.ligGID
				bestNeed = need
				break
			}
		}
	}
	if bestNeed > 0 {
		return bestGID, bestNeed, true
	}
	return 0, 0, false
}

// nextActiveIndexInSyllable 按LookupFlag、硬隔离段与同音节约束向后查找下一个有效字形下标
// 入参: items 带元数据字形序列, pos 起始下标, lookupFlag LookupFlag标志位, markFilterSet MarkFilteringSet索引, syl 目标音节编号（0表示不限）, bar 目标硬隔离段编号
// 返回: int 下一个有效字形下标，越界、跨隔离段或跨音节返回-1
func (s *sfntShaping) nextActiveIndexInSyllable(items []ShapedGlyph, pos int, lookupFlag, markFilterSet uint16, syl, bar uint16) int {
	for i := pos + 1; i < len(items); i++ {
		if items[i].Barrier != bar || (syl != 0 && items[i].Syllable != syl) {
			return -1
		}
		if !s.shouldSkipGlyph(items[i].GID, lookupFlag, markFilterSet) {
			return i
		}
	}
	return -1
}

// prevActiveIndexInSyllable 按LookupFlag、硬隔离段与同音节约束向前查找上一个有效字形下标
// 入参: items 带元数据字形序列, pos 起始下标, lookupFlag LookupFlag标志位, markFilterSet MarkFilteringSet索引, syl 目标音节编号（0表示不限）, bar 目标硬隔离段编号
// 返回: int 上一个有效字形下标，越界、跨隔离段或跨音节返回-1
func (s *sfntShaping) prevActiveIndexInSyllable(items []ShapedGlyph, pos int, lookupFlag, markFilterSet uint16, syl, bar uint16) int {
	for i := pos - 1; i >= 0; i-- {
		if items[i].Barrier != bar || (syl != 0 && items[i].Syllable != syl) {
			return -1
		}
		if !s.shouldSkipGlyph(items[i].GID, lookupFlag, markFilterSet) {
			return i
		}
	}
	return -1
}

// matchContextRuleInSyllable 在硬隔离段与同音节范围内校验单条Format 1/2/3上下文或链式上下文规则
// 入参: rule 待匹配上下文规则, items 带元数据字形序列, pos 当前位置, lookupFlag LookupFlag标志位, markFilterSet MarkFilteringSet索引, syl 目标音节编号, bar 目标硬隔离段编号, buf 可复用输入位置缓冲
// 返回: []int 匹配到的输入序列下标列表, bool 是否匹配成功
func (s *sfntShaping) matchContextRuleInSyllable(rule *otContextRule, items []ShapedGlyph, pos int, lookupFlag, markFilterSet uint16, syl, bar uint16, buf []int) ([]int, bool) {
	var inLen, btLen, laLen int
	switch rule.mode {
	case otMatchCoverage:
		inLen, btLen, laLen = len(rule.inputCov), len(rule.backtrackCov), len(rule.lookaheadCov)
	default:
		inLen, btLen, laLen = len(rule.inputIDs), len(rule.backtrackIDs), len(rule.lookaheadIDs)
	}
	if inLen <= 0 || pos < 0 || pos >= len(items) {
		return nil, false
	}
	g0 := items[pos].GID
	switch rule.mode {
	case otMatchCoverage:
		if _, ok := rule.inputCov[0].lookup(g0); !ok {
			return nil, false
		}
	case otMatchGlyph:
		if g0 != rule.inputIDs[0] {
			return nil, false
		}
	case otMatchClass:
		if _, ok := rule.firstCov.lookup(g0); !ok {
			return nil, false
		}
		if rule.inputClassDef.lookup(g0) != rule.inputIDs[0] {
			return nil, false
		}
	}
	var inPos []int
	if inLen <= cap(buf) {
		inPos = buf[:inLen]
	} else {
		inPos = make([]int, inLen)
	}
	inPos[0] = pos
	cur := pos
	for j := 1; j < inLen; j++ {
		next := s.nextActiveIndexInSyllable(items, cur, lookupFlag, markFilterSet, syl, bar)
		if next < 0 {
			return nil, false
		}
		g := items[next].GID
		switch rule.mode {
		case otMatchCoverage:
			if _, ok := rule.inputCov[j].lookup(g); !ok {
				return nil, false
			}
		case otMatchGlyph:
			if g != rule.inputIDs[j] {
				return nil, false
			}
		case otMatchClass:
			if rule.inputClassDef.lookup(g) != rule.inputIDs[j] {
				return nil, false
			}
		}
		inPos[j] = next
		cur = next
	}
	btCur := pos
	for j := 0; j < btLen; j++ {
		prev := s.prevActiveIndexInSyllable(items, btCur, lookupFlag, markFilterSet, syl, bar)
		if prev < 0 {
			return nil, false
		}
		g := items[prev].GID
		switch rule.mode {
		case otMatchCoverage:
			if _, ok := rule.backtrackCov[j].lookup(g); !ok {
				return nil, false
			}
		case otMatchGlyph:
			if g != rule.backtrackIDs[j] {
				return nil, false
			}
		case otMatchClass:
			if rule.backtrackClassDef.lookup(g) != rule.backtrackIDs[j] {
				return nil, false
			}
		}
		btCur = prev
	}
	laCur := cur
	for j := 0; j < laLen; j++ {
		next := s.nextActiveIndexInSyllable(items, laCur, lookupFlag, markFilterSet, syl, bar)
		if next < 0 {
			return nil, false
		}
		g := items[next].GID
		switch rule.mode {
		case otMatchCoverage:
			if _, ok := rule.lookaheadCov[j].lookup(g); !ok {
				return nil, false
			}
		case otMatchGlyph:
			if g != rule.lookaheadIDs[j] {
				return nil, false
			}
		case otMatchClass:
			if rule.lookaheadClassDef.lookup(g) != rule.lookaheadIDs[j] {
				return nil, false
			}
		}
		laCur = next
	}
	return inPos, true
}

// applyLookupAtInfoMasked 在带元数据的字形序列指定位置按逐字形掩码、硬隔离段、音节边界、最大输出长度与跨递归步数预算约束应用单个GSUB查找表
// 入参: items 当前带元数据字形序列, pos 应用起始下标, lkIdx GSUB查找表索引, reqMask 要求字形具备的特征位掩码（0表示全局）, syl 继承的音节隔离编号（0表示不限制）, enforceSyl 是否按当前字形音节边界隔离, depth 嵌套递归深度, maxLen 累计输出字形安全上限, budget 跨递归共享剩余查找步数指针
// 返回: []ShapedGlyph 替换后的字形序列, int 位置推进步长, bool 是否发生替换
func (s *sfntShaping) applyLookupAtInfoMasked(items []ShapedGlyph, pos int, lkIdx uint16, reqMask uint32, syl uint16, enforceSyl bool, depth int, maxLen int, budget *int) ([]ShapedGlyph, int, bool) {
	return s.applyLookupAtInfoMaskedTracked(items, pos, lkIdx, reqMask, syl, enforceSyl, depth, maxLen, budget, nil)
}

// applyLookupAtInfoMaskedTracked 执行单步GSUB查找并沿嵌套上下文追踪链按真实消耗或展开字形位置精确重映射所有外层输入槽位与结束边界
// 入参: items 当前带元数据字形序列, pos 应用起始下标, lkIdx GSUB查找表索引, reqMask 要求字形具备的特征位掩码（0表示全局）, syl 继承的音节隔离编号（0表示不限制）, enforceSyl 是否按当前字形音节边界隔离, depth 嵌套递归深度, maxLen 累计输出字形安全上限, budget 跨递归共享剩余查找步数指针, tracker 外层嵌套上下文位置追踪链
// 返回: []ShapedGlyph 替换后的字形序列, int 位置推进步长, bool 是否发生替换
func (s *sfntShaping) applyLookupAtInfoMaskedTracked(items []ShapedGlyph, pos int, lkIdx uint16, reqMask uint32, syl uint16, enforceSyl bool, depth int, maxLen int, budget *int, tracker *otPosTracker) ([]ShapedGlyph, int, bool) {
	if depth > 8 || pos < 0 || pos >= len(items) {
		return items, 1, false
	}
	lk := s.getGSUBLookup(lkIdx)
	if lk == nil {
		return items, 1, false
	}
	if budget != nil {
		if *budget <= 0 {
			return items, 1, false
		}
		*budget--
	}
	if reqMask != 0 && items[pos].Mask&reqMask == 0 {
		return items, 1, false
	}
	if s.shouldSkipGlyph(items[pos].GID, lk.lookupFlag, lk.markFilterSet) {
		return items, 1, false
	}
	bar := items[pos].Barrier
	if (reqMask != 0 || enforceSyl) && syl == 0 {
		syl = items[pos].Syllable
	}
	switch lk.lookupType {
	case gsubTypeSingle:
		if repl, ok := lk.single[items[pos].GID]; ok {
			items[pos].GID = repl
			return items, 1, true
		}
	case gsubTypeMultiple:
		if seq, ok := lk.multiple[items[pos].GID]; ok && len(seq) > 0 {
			newLen := len(items) - 1 + len(seq)
			if maxLen > 0 && newLen > maxLen {
				return items, 1, false
			}
			src := items[pos]
			out := make([]ShapedGlyph, 0, newLen)
			out = append(out, items[:pos]...)
			for _, g := range seq {
				out = append(out, ShapedGlyph{GID: g, SourceIndex: src.SourceIndex, SourceEnd: src.SourceEnd, CompIndex: src.CompIndex, Mask: src.Mask, Syllable: src.Syllable, Barrier: src.Barrier})
			}
			out = append(out, items[pos+1:]...)
			if delta := len(seq) - 1; delta != 0 {
				for tr := tracker; tr != nil; tr = tr.parent {
					for j := range tr.inPos {
						if tr.inPos[j] > pos {
							tr.inPos[j] += delta
						}
					}
					if tr.endBound != nil && pos < *tr.endBound {
						*tr.endBound += delta
					}
				}
			}
			return out, len(seq), true
		}
	case gsubTypeAlternate:
		if alts, ok := lk.alternate[items[pos].GID]; ok && len(alts) > 0 {
			items[pos].GID = alts[0]
			return items, 1, true
		}
	case gsubTypeLigature:
		rules := lk.ligatures[items[pos].GID]
		if len(rules) == 0 {
			return items, 1, false
		}
		var matchPosBuf [8]int
		for _, r := range rules {
			need := 1 + len(r.components)
			var matchPos []int
			if need <= len(matchPosBuf) {
				matchPos = matchPosBuf[:need]
			} else {
				matchPos = make([]int, need)
			}
			matchPos[0] = pos
			cur := pos
			matched := true
			combMask := items[pos].Mask
			for j, comp := range r.components {
				next := s.nextActiveIndexInSyllable(items, cur, lk.lookupFlag, lk.markFilterSet, syl, bar)
				if next < 0 || items[next].GID != comp {
					matched = false
					break
				}
				if reqMask != 0 && items[next].Mask&reqMask == 0 {
					matched = false
					break
				}
				combMask |= items[next].Mask
				matchPos[1+j] = next
				cur = next
			}
			if !matched {
				continue
			}
			lastPos := matchPos[need-1]
			minSrc := items[pos].SourceIndex
			maxEnd := items[pos].SourceEnd
			for _, mp := range matchPos[1:] {
				if items[mp].SourceIndex < minSrc {
					minSrc = items[mp].SourceIndex
				}
				if items[mp].SourceEnd > maxEnd {
					maxEnd = items[mp].SourceEnd
				}
			}
			out := make([]ShapedGlyph, 0, len(items)-need+1)
			out = append(out, items[:pos]...)
			out = append(out, ShapedGlyph{
				GID:         r.ligGID,
				SourceIndex: minSrc,
				SourceEnd:   maxEnd,
				CompIndex:   -1,
				Mask:        combMask,
				Syllable:    items[pos].Syllable,
				Barrier:     bar,
			})
			for cIdx := 0; cIdx < need-1; cIdx++ {
				for k := matchPos[cIdx] + 1; k < matchPos[cIdx+1]; k++ {
					m := items[k]
					m.CompIndex = cIdx
					out = append(out, m)
				}
			}
			nextPos := lastPos + 1
			for nextPos < len(items) && items[nextPos].Barrier == bar && (syl == 0 || items[nextPos].Syllable == syl) && s.isMarkGlyph(items[nextPos].GID) {
				m := items[nextPos]
				m.CompIndex = need - 1
				out = append(out, m)
				nextPos++
			}
			out = append(out, items[nextPos:]...)
			for tr := tracker; tr != nil; tr = tr.parent {
				for j, idx := range tr.inPos {
					if idx <= pos {
						continue
					}
					removed := 0
					deleted := false
					for m := 1; m < need; m++ {
						if idx == matchPos[m] {
							deleted = true
							break
						}
						if idx < matchPos[m] {
							break
						}
						removed++
					}
					if deleted {
						tr.inPos[j] = -1
					} else {
						tr.inPos[j] = idx - removed
					}
				}
				if tr.endBound != nil {
					removedBefore := 0
					for m := 1; m < need; m++ {
						if matchPos[m] < *tr.endBound {
							removedBefore++
						}
					}
					*tr.endBound -= removedBefore
				}
			}
			return out, 1, true
		}
	case gsubTypeContext, gsubTypeChaining:
		bIdxs, gIdxs, mayHit := lk.ctxIndex.candidates(items[pos].GID)
		if !mayHit {
			return items, 1, false
		}
		var posBuf [16]int
		tryRule := func(i int) ([]ShapedGlyph, int, bool) {
			inPos, ok := s.matchContextRuleInSyllable(&lk.context[i], items, pos, lk.lookupFlag, lk.markFilterSet, syl, bar, posBuf[:0])
			if !ok {
				return items, 1, false
			}
			if reqMask != 0 {
				for _, ip := range inPos[1:] {
					if items[ip].Mask&reqMask == 0 {
						return items, 1, false
					}
				}
			}
			cur := items
			applied := false
			endBound := inPos[len(inPos)-1] + 1
			tr := otPosTracker{parent: tracker, inPos: inPos, endBound: &endBound}
			for _, rec := range lk.context[i].records {
				if budget != nil && *budget <= 0 {
					break
				}
				if int(rec.seqIndex) >= len(inPos) {
					continue
				}
				tPos := inPos[rec.seqIndex]
				if tPos < 0 || tPos >= len(cur) {
					continue
				}
				nextItems, subStep, hit := s.applyLookupAtInfoMaskedTracked(cur, tPos, rec.lookupIndex, 0, syl, false, depth+1, maxLen, budget, &tr)
				if hit {
					applied = true
					if subStep < 1 {
						subStep = 1
					}
					cur = nextItems
					if subEnd := tPos + subStep; subEnd > endBound {
						endBound = subEnd
					}
				}
			}
			if len(lk.context[i].records) == 0 || applied {
				for k := len(inPos) - 1; k >= 0; k-- {
					if inPos[k] >= 0 {
						if lastEnd := inPos[k] + 1; lastEnd > endBound {
							endBound = lastEnd
						}
						break
					}
				}
				if endBound > len(cur) {
					endBound = len(cur)
				}
				step := endBound - pos
				if step < 1 {
					step = 1
				}
				return cur, step, true
			}
			return items, 1, false
		}
		if lk.ctxIndex == nil || !lk.ctxIndex.hasBuckets {
			for i := range lk.context {
				if out, step, hit := tryRule(i); hit {
					return out, step, true
				}
			}
		} else {
			bi, gi := 0, 0
			for bi < len(bIdxs) || gi < len(gIdxs) {
				var i int
				if gi >= len(gIdxs) || (bi < len(bIdxs) && bIdxs[bi] < gIdxs[gi]) {
					i = bIdxs[bi]
					bi++
				} else if bi >= len(bIdxs) || gIdxs[gi] < bIdxs[bi] {
					i = gIdxs[gi]
					gi++
				} else {
					i = bIdxs[bi]
					bi++
					gi++
				}
				if out, step, hit := tryRule(i); hit {
					return out, step, true
				}
			}
		}
	case gsubTypeReverseChain:
		for i := range lk.reverseChain {
			r := &lk.reverseChain[i]
			covIdx, ok := r.inputCov.lookup(items[pos].GID)
			if !ok || covIdx >= len(r.substitutes) {
				continue
			}
			matched := true
			btCur := pos
			for j := 0; j < len(r.backtrackCov); j++ {
				prev := s.prevActiveIndexInSyllable(items, btCur, lk.lookupFlag, lk.markFilterSet, syl, bar)
				if prev < 0 {
					matched = false
					break
				}
				if _, cok := r.backtrackCov[j].lookup(items[prev].GID); !cok {
					matched = false
					break
				}
				btCur = prev
			}
			if !matched {
				continue
			}
			laCur := pos
			for j := 0; j < len(r.lookaheadCov); j++ {
				next := s.nextActiveIndexInSyllable(items, laCur, lk.lookupFlag, lk.markFilterSet, syl, bar)
				if next < 0 {
					matched = false
					break
				}
				if _, cok := r.lookaheadCov[j].lookup(items[next].GID); !cok {
					matched = false
					break
				}
				laCur = next
			}
			if !matched {
				continue
			}
			items[pos].GID = r.substitutes[covIdx]
			return items, 1, true
		}
	}
	return items, 1, false
}

// applyMaskedFeaturesForLangCoords 按阶段特征掩码、硬隔离段、音节隔离与FeatureVariations在已建ShapedGlyph序列上执行GSUB查找表（自动支持可变字体必选rvrn特性）
// 入参: items 带逐字形Mask、Syllable与Barrier的字形序列, script OpenType脚本标签, lang 语言标签或BCP47语言码, specs 本阶段启用的特征及掩码规格, coords 归一化可变轴坐标切片
// 返回: []ShapedGlyph 执行替换后的带元数据字形序列
func (s *sfntShaping) applyMaskedFeaturesForLangCoords(items []ShapedGlyph, script, lang string, specs []MaskedFeatureSpec, coords []float64) []ShapedGlyph {
	if s == nil || len(items) == 0 || (len(specs) == 0 && len(coords) == 0) {
		return items
	}
	s.ensureGSUBMeta()
	if s.gsubLookupTotal() == 0 {
		return items
	}
	sd := s.gsubForScriptLang(script, lang)
	if sd == nil {
		return items
	}
	cur := items
	maxLen := gsubMaxOutputLen(len(cur))
	stepBudget := otShapingStepBudget(len(cur))
	hasRvrn := false
	for _, sp := range specs {
		if sp.Tag == "rvrn" {
			hasRvrn = true
			break
		}
	}
	if !hasRvrn && len(coords) > 0 {
		if rvrnLks := s.resolveGSUBFeatureLookups(sd, "rvrn", coords); len(rvrnLks) > 0 {
			for _, idx := range rvrnLks {
				if stepBudget <= 0 {
					break
				}
				if s.gsubLookupType(idx) == gsubTypeReverseChain {
					for pos := len(cur) - 1; pos >= 0 && stepBudget > 0; pos-- {
						next, _, _ := s.applyLookupAtInfoMasked(cur, pos, idx, 0, 0, false, 0, maxLen, &stepBudget)
						cur = next
					}
					continue
				}
				for pos := 0; pos < len(cur) && stepBudget > 0; {
					next, step, _ := s.applyLookupAtInfoMasked(cur, pos, idx, 0, 0, false, 0, maxLen, &stepBudget)
					cur = next
					if step < 1 {
						step = 1
					}
					pos += step
				}
			}
		}
	}
	type maskedLookup struct {
		idx          uint16
		mask         uint32
		global       bool
		syllableOnly bool
	}
	var collected []maskedLookup
	for _, sp := range specs {
		lks := s.resolveGSUBFeatureLookups(sd, sp.Tag, coords)
		for _, idx := range lks {
			collected = append(collected, maskedLookup{idx: idx, mask: sp.Mask, global: sp.Mask == 0, syllableOnly: sp.Mask != 0 || sp.SyllableOnly})
		}
	}
	if len(collected) == 0 {
		return cur
	}
	sort.Slice(collected, func(i, j int) bool { return collected[i].idx < collected[j].idx })
	merged := collected[:0]
	for _, ml := range collected {
		if n := len(merged); n > 0 && merged[n-1].idx == ml.idx {
			if ml.global {
				merged[n-1].global = true
				merged[n-1].mask = 0
			} else if !merged[n-1].global {
				merged[n-1].mask |= ml.mask
			}
			merged[n-1].syllableOnly = merged[n-1].syllableOnly && ml.syllableOnly
		} else {
			merged = append(merged, ml)
		}
	}
	for _, ml := range merged {
		if stepBudget <= 0 {
			break
		}
		reqMask := ml.mask
		if ml.global {
			reqMask = 0
		}
		if s.gsubLookupType(ml.idx) == gsubTypeReverseChain {
			for pos := len(cur) - 1; pos >= 0 && stepBudget > 0; pos-- {
				next, _, _ := s.applyLookupAtInfoMasked(cur, pos, ml.idx, reqMask, 0, ml.syllableOnly, 0, maxLen, &stepBudget)
				cur = next
			}
			continue
		}
		for pos := 0; pos < len(cur) && stepBudget > 0; {
			next, step, _ := s.applyLookupAtInfoMasked(cur, pos, ml.idx, reqMask, 0, ml.syllableOnly, 0, maxLen, &stepBudget)
			cur = next
			if step < 1 {
				step = 1
			}
			pos += step
		}
	}
	return cur
}

// applyScriptFeaturesForLangWithInfoCoordsInto 按脚本、语言系统标签与可变轴坐标执行GSUB特征集合（自动支持rvrn与FeatureVariations）
// 入参: dst 可复用输出缓冲, script OpenType脚本标签, lang 语言标签或BCP47语言码, gids 输入字形编号序列, coords 归一化可变轴坐标切片, featureTags 特征标签列表
// 返回: []ShapedGlyph 替换后的带元数据字形序列
func (s *sfntShaping) applyScriptFeaturesForLangWithInfoCoordsInto(dst []ShapedGlyph, script, lang string, gids []uint16, coords []float64, featureTags ...string) []ShapedGlyph {
	var cur []ShapedGlyph
	if cap(dst) >= len(gids) {
		cur = dst[:len(gids)]
	} else {
		cur = make([]ShapedGlyph, len(gids))
	}
	for i, g := range gids {
		cur[i] = ShapedGlyph{GID: g, SourceIndex: i, SourceEnd: i + 1, CompIndex: -1}
	}
	if s == nil || len(gids) == 0 {
		return cur
	}
	s.ensureGSUBMeta()
	if s.gsubLookupTotal() == 0 {
		return cur
	}
	sd := s.gsubForScriptLang(script, lang)
	if sd == nil {
		return cur
	}
	useFV := false
	if len(coords) > 0 {
		s.ensureGSUBFeatureVars()
		useFV = s.gsubFeatureVars != nil && len(s.gsubFeatureVars.matchSubsts(coords)) > 0
	}
	if !useFV && len(sd.features) == 0 {
		return cur
	}
	maxLen := gsubMaxOutputLen(len(cur))
	stepBudget := otShapingStepBudget(len(cur))
	hasRvrnTag := false
	for _, tag := range featureTags {
		if tag == "rvrn" {
			hasRvrnTag = true
			break
		}
	}
	if !hasRvrnTag && len(coords) > 0 {
		if rvrnLks := s.resolveGSUBFeatureLookups(sd, "rvrn", coords); len(rvrnLks) > 0 {
			for _, idx := range rvrnLks {
				if stepBudget <= 0 {
					break
				}
				if s.gsubLookupType(idx) == gsubTypeReverseChain {
					for pos := len(cur) - 1; pos >= 0 && stepBudget > 0; pos-- {
						next, _, _ := s.applyLookupAtInfoMasked(cur, pos, idx, 0, 0, false, 0, maxLen, &stepBudget)
						cur = next
					}
					continue
				}
				for pos := 0; pos < len(cur) && stepBudget > 0; {
					next, step, _ := s.applyLookupAtInfoMasked(cur, pos, idx, 0, 0, false, 0, maxLen, &stepBudget)
					cur = next
					if step < 1 {
						step = 1
					}
					pos += step
				}
			}
		}
	}
	var single []uint16
	hits := 0
	for _, tag := range featureTags {
		if list := s.resolveGSUBFeatureLookups(sd, tag, coords); len(list) > 0 {
			single = list
			hits++
		}
	}
	if hits == 0 {
		return cur
	}
	var stackBuf [32]uint16
	var idxs []uint16
	if hits == 1 {
		idxs = single
	} else {
		idxs = stackBuf[:0]
		for _, tag := range featureTags {
			idxs = append(idxs, s.resolveGSUBFeatureLookups(sd, tag, coords)...)
		}
		slices.Sort(idxs)
		idxs = slices.Compact(idxs)
	}
	for _, idx := range idxs {
		if stepBudget <= 0 {
			break
		}
		lk := s.getGSUBLookup(idx)
		if lk == nil {
			continue
		}
		if lk.firstMapReady {
			if lk.firstMap == nil {
				continue
			}
			if !lk.firstMap.allPass {
				anyHit := false
				for i := range cur {
					if lk.firstMap.contains(cur[i].GID) {
						anyHit = true
						break
					}
				}
				if !anyHit {
					continue
				}
			}
		}
		if s.gsubLookupType(idx) == gsubTypeReverseChain {
			for pos := len(cur) - 1; pos >= 0 && stepBudget > 0; pos-- {
				next, _, _ := s.applyLookupAtInfoMasked(cur, pos, idx, 0, 0, false, 0, maxLen, &stepBudget)
				cur = next
			}
			continue
		}
		for pos := 0; pos < len(cur) && stepBudget > 0; {
			next, step, _ := s.applyLookupAtInfoMasked(cur, pos, idx, 0, 0, false, 0, maxLen, &stepBudget)
			cur = next
			if step < 1 {
				step = 1
			}
			pos += step
		}
	}
	return cur
}

// verticalAdvance 查询vmtx表中的竖排步进高度（设计单位）
// 入参: gid 字形编号
// 返回: float64 设计单位竖排步进高度, bool 是否存在竖排度量
func (s *sfntShaping) verticalAdvance(gid uint16) (float64, bool) {
	if s == nil || len(s.vmtx) < 4 || s.numVMetrics <= 0 {
		return 0, false
	}
	idx := int(gid)
	if idx >= s.numVMetrics {
		idx = s.numVMetrics - 1
	}
	if idx*4+2 > len(s.vmtx) {
		return 0, false
	}
	return float64(binary.BigEndian.Uint16(s.vmtx[idx*4:])), true
}

// verticalTopSideBearing 查询vmtx表中的字形上侧边距topSideBearing（设计单位）
// 入参: gid 字形编号
// 返回: float64 设计单位上侧边距, bool 是否存在该度量
func (s *sfntShaping) verticalTopSideBearing(gid uint16) (float64, bool) {
	if s == nil || len(s.vmtx) < 4 || s.numVMetrics <= 0 {
		return 0, false
	}
	idx := int(gid)
	if idx < s.numVMetrics {
		off := idx*4 + 2
		if off+2 > len(s.vmtx) {
			return 0, false
		}
		return float64(int16(binary.BigEndian.Uint16(s.vmtx[off:]))), true
	}
	off := s.numVMetrics*4 + (idx-s.numVMetrics)*2
	if off+2 > len(s.vmtx) {
		return 0, false
	}
	return float64(int16(binary.BigEndian.Uint16(s.vmtx[off:]))), true
}

// verticalOriginY 查询VORG表中的竖排原点Y坐标（设计单位）
// 入参: gid 字形编号
// 返回: float64 设计单位竖排原点Y坐标, bool 是否存在VORG表
func (s *sfntShaping) verticalOriginY(gid uint16) (float64, bool) {
	if s == nil || !s.hasVORG {
		return 0, false
	}
	lo, hi := 0, len(s.vorgEntries)-1
	for lo <= hi {
		mid := (lo + hi) >> 1
		e := s.vorgEntries[mid]
		if gid < e.gid {
			hi = mid - 1
		} else if gid > e.gid {
			lo = mid + 1
		} else {
			return float64(e.y), true
		}
	}
	return float64(s.defaultVOrigin), true
}

// contains 判断指定字形编号是否命中GSUB查找表首字形位图
// 入参: gid 字形编号
// 返回: bool 是否命中首字形位图
func (b *otGIDBitmap) contains(gid uint16) bool {
	if b == nil {
		return false
	}
	if b.allPass {
		return true
	}
	if gid < b.minGID || gid > b.maxGID {
		return false
	}
	off := gid - b.minGID
	return (b.words[off>>6] & (1 << (off & 63))) != 0
}

// isGIDAffectedByGSUBForLang 精确判断单个字形是否在指定脚本、语言与GSUB特性集合的任意活跃查找表首字形覆盖集中
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, coords 可变轴坐标切片, gid 字形编号, featureTags 特性标签列表
// 返回: bool 该字形是否可能触发GSUB替换
func (s *sfntShaping) isGIDAffectedByGSUBForLang(script, lang string, coords []float64, gid uint16, featureTags ...string) bool {
	if s == nil {
		return false
	}
	s.ensureGSUBMeta()
	if s.gsubLookupTotal() == 0 {
		return false
	}
	sd := s.gsubForScriptLang(script, lang)
	if sd == nil {
		return false
	}
	checkList := func(list []uint16) bool {
		for _, idx := range list {
			lk := s.getGSUBLookup(idx)
			if lk == nil {
				continue
			}
			if !lk.firstMapReady || lk.firstMap.contains(gid) {
				return true
			}
		}
		return false
	}
	if len(coords) > 0 && checkList(s.resolveGSUBFeatureLookups(sd, "rvrn", coords)) {
		return true
	}
	for _, tag := range featureTags {
		if checkList(s.resolveGSUBFeatureLookups(sd, tag, coords)) {
			return true
		}
	}
	return false
}

// isAnyGIDAffectedByGSUBForLang 精确判断字形序列中是否存在至少一个字形落入指定脚本、语言与GSUB特性集合的活跃首字形覆盖集
// 入参: script OpenType脚本标签, lang 语言标签或BCP47语言码, coords 可变轴坐标切片, gids 字形编号切片, featureTags 特性标签列表
// 返回: bool 序列中是否有任意字形可能触发GSUB替换
func (s *sfntShaping) isAnyGIDAffectedByGSUBForLang(script, lang string, coords []float64, gids []uint16, featureTags ...string) bool {
	if s == nil || len(gids) == 0 {
		return false
	}
	s.ensureGSUBMeta()
	if s.gsubLookupTotal() == 0 {
		return false
	}
	sd := s.gsubForScriptLang(script, lang)
	if sd == nil {
		return false
	}
	checkList := func(list []uint16) bool {
		for _, idx := range list {
			lk := s.getGSUBLookup(idx)
			if lk == nil {
				continue
			}
			if !lk.firstMapReady {
				return true
			}
			if lk.firstMap == nil {
				continue
			}
			if lk.firstMap.allPass {
				return true
			}
			for _, g := range gids {
				if lk.firstMap.contains(g) {
					return true
				}
			}
		}
		return false
	}
	if len(coords) > 0 && checkList(s.resolveGSUBFeatureLookups(sd, "rvrn", coords)) {
		return true
	}
	for _, tag := range featureTags {
		if checkList(s.resolveGSUBFeatureLookups(sd, tag, coords)) {
			return true
		}
	}
	return false
}
