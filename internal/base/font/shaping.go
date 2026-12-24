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

package font

import (
	"encoding/binary"
	"slices"
	"sort"
	"strings"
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

// gsubTrackedFeatures 定义分脚本提取的全部OpenType GSUB替换特征集合（含Word/PowerPoint高级排版、阿语、USE复杂脚本与CJK标点）
var gsubTrackedFeatures = map[string]bool{
	"ccmp": true, "locl": true,
	"isol": true, "init": true, "medi": true, "fina": true,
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

// ShapedGlyph 保存经GSUB变长替换后的单个字形编号、原始输入切片范围与连字分量索引
type ShapedGlyph struct {
	GID         uint16
	SourceIndex int
	SourceEnd   int
	CompIndex   int
}

// GlyphPos 描述单个字形经完整GPOS或kern定位后的1000-EM偏移与前进增量
type GlyphPos struct {
	XOffset  float64
	YOffset  float64
	XAdvance float64
	YAdvance float64
	Attached bool
}

// gposValueDelta 保存单个GPOS ValueRecord在设计单位中的4分量定位调整值
type gposValueDelta struct {
	xPlacement int16
	yPlacement int16
	xAdvance   int16
	yAdvance   int16
}

// gposPairDelta 保存GPOS PairPos在设计单位中的8个定位分量原始调整值
type gposPairDelta struct {
	xPlacement1 int16
	yPlacement1 int16
	xAdvance1   int16
	yAdvance1   int16
	xPlacement2 int16
	yPlacement2 int16
	xAdvance2   int16
	yAdvance2   int16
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

// otScriptEntry 保存单个OpenType Script的默认LangSys及显式LangSys启用的Feature索引集合
type otScriptEntry struct {
	def     map[uint16]bool
	langSys map[string]map[uint16]bool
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

// gposAnchor 保存OpenType锚点在字体设计空间的坐标
type gposAnchor struct {
	x  int16
	y  int16
	ok bool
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
	pairs               []gposPairLookup
	markBase            []gposMarkLookup
	markLig             []gposMarkLookup
	markMark            []gposMarkLookup
	byLang              map[string]*gposScriptData
}

// gposRunState 保存GPOS定位执行期间单个字形的设计空间偏移、附着关系与连笔链状态
type gposRunState struct {
	xPlace       float64
	yPlace       float64
	xAdv         float64
	yAdv         float64
	origAdv      float64
	attached     bool
	attachParent int
	attachDX     float64
	attachDY     float64
	cursiveNext  int
	cursiveDY    float64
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

// otGSUBLookup 保存单个已解析的GSUB查找表（供直接执行及上下文规则嵌套调用）
type otGSUBLookup struct {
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
}

// gsubScriptData 保存单个脚本对应的GSUB特征查找表集合及按语言覆盖表
type gsubScriptData struct {
	ligatures map[uint16][]otLigatureRule
	features  map[string][]uint16
	isol      map[uint16]uint16
	init      map[uint16]uint16
	medi      map[uint16]uint16
	fina      map[uint16]uint16
	byLang    map[string]*gsubScriptData
}

// otVorgEntry 保存VORG表单个字形的竖排原点Y坐标
type otVorgEntry struct {
	gid uint16
	y   int16
}

// sfntShaping 聚合SFNT字体全部OpenType整形、定位、替换与竖排度量解析结果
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
	kernTables         []kernSubtable
	gposLookups        []otGPOSLookup
	gposDefault        gposScriptData
	gposByScript       map[string]*gposScriptData
	gsubLookups        []otGSUBLookup
	gsubDefault        gsubScriptData
	gsubByScript       map[string]*gsubScriptData
	vertSubst          map[uint16]uint16
	vertSubstByLang    map[string]map[uint16]uint16
	numVMetrics        int
	vmtx               []byte
	hasVORG            bool
	defaultVOrigin     int16
	vorgEntries        []otVorgEntry
}

// parseSFNTShaping 解析字体表中的GDEF、kern、GPOS、GSUB与vhea/vmtx/VORG数据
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
		lookups, defData, byScript, ok := parseGPOSTable(gpos)
		if ok {
			sh.gposLookups = lookups
			sh.gposDefault = defData
			sh.gposByScript = byScript
			hasAny = true
		}
	}
	if gsub := tables["GSUB"]; len(gsub) >= 10 {
		lookups, vertMap, vertByLang, defData, byScript, ok := parseGSUBTable(gsub)
		if ok {
			sh.gsubLookups = lookups
			sh.vertSubst = vertMap
			sh.vertSubstByLang = vertByLang
			sh.gsubDefault = defData
			sh.gsubByScript = byScript
			hasAny = true
		}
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
					for i := 0; i < cnt; i++ {
						cOff := int(binary.BigEndian.Uint32(mData[4+i*4:]))
						if cOff > 0 && cOff < len(mData) {
							if cov, ok := parseCoverage(mData[cOff:]); ok {
								sets[i] = cov
							}
						}
					}
					sh.markGlyphSets = sets
					okAny = true
				}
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
	for i := 0; i < scriptCount; i++ {
		rec := slOff + 2 + i*6
		tag := string(table[rec : rec+4])
		sOff := slOff + int(binary.BigEndian.Uint16(table[rec+4:rec+6]))
		if sOff+4 > len(table) {
			continue
		}
		defOff := int(binary.BigEndian.Uint16(table[sOff : sOff+2]))
		langCount := int(binary.BigEndian.Uint16(table[sOff+2 : sOff+4]))
		entry := otScriptEntry{}
		if defOff != 0 {
			entry.def = parseLangSysTable(table, sOff+defOff)
		}
		if langCount > 0 && sOff+4+langCount*6 <= len(table) {
			entry.langSys = make(map[string]map[uint16]bool, langCount)
			for k := 0; k < langCount; k++ {
				lRec := sOff + 4 + k*6
				lTag := string(table[lRec : lRec+4])
				lOff := int(binary.BigEndian.Uint16(table[lRec+4 : lRec+6]))
				if set := parseLangSysTable(table, sOff+lOff); len(set) > 0 {
					entry.langSys[lTag] = set
					if entry.def == nil {
						entry.def = set
					}
				}
			}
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
		lkCount := int(binary.BigEndian.Uint16(table[fOff+2 : fOff+4]))
		if lkCount <= 0 || fOff+4+lkCount*2 > len(table) {
			continue
		}
		tag := string(tagBytes)
		if out == nil {
			out = make(map[string][]uint16)
		}
		dst := out[tag]
		for j := 0; j < lkCount; j++ {
			idx := binary.BigEndian.Uint16(table[fOff+4+j*2:])
			if int(idx) < maxLookup {
				dst = append(dst, idx)
			}
		}
		if len(dst) > 0 {
			out[tag] = dst
		}
	}
	for tag, idxs := range out {
		slices.Sort(idxs)
		out[tag] = slices.Compact(idxs)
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

// readLookupInfo 读取LookupList中指定索引的LookupType、LookupFlag、MarkFilteringSet及解封装Extension后的全部子表切片
// 入参: table GSUB或GPOS表原始字节切片, lookupListOff LookupList表内字节偏移, idx 查找表索引, extType 扩展查找表类型编号
// 返回: uint16 解析后的实际LookupType, uint16 LookupFlag标志位, uint16 MarkFilteringSet索引, [][]byte 全部子表字节切片列表
func readLookupInfo(table []byte, lookupListOff int, idx uint16, extType uint16) (uint16, uint16, uint16, [][]byte) {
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
	out := make([][]byte, 0, subCount)
	for i := 0; i < subCount; i++ {
		sOff := lOff + int(binary.BigEndian.Uint16(table[lOff+6+i*2:]))
		if sOff >= len(table) {
			continue
		}
		sub := table[sOff:]
		if lType == extType {
			if len(sub) < 8 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
				continue
			}
			extLookupType := binary.BigEndian.Uint16(sub[2:4])
			extOff := uint64(binary.BigEndian.Uint32(sub[4:8]))
			if extOff >= uint64(len(sub)) {
				continue
			}
			resolvedType = extLookupType
			sub = sub[extOff:]
		}
		out = append(out, sub)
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

// readValueRecordFields 从GPOS ValueRecord字节切片中读取全部4个定位分量
// 入参: rec ValueRecord原始字节切片, vf ValueFormat位掩码
// 返回: int16 X位置偏移, int16 Y位置偏移, int16 X前进宽度调整, int16 Y前进高度调整
func readValueRecordFields(rec []byte, vf uint16) (xPlace, yPlace, xAdv, yAdv int16) {
	off := 0
	if vf&0x0001 != 0 {
		if off+2 <= len(rec) {
			xPlace = int16(binary.BigEndian.Uint16(rec[off:]))
		}
		off += 2
	}
	if vf&0x0002 != 0 {
		if off+2 <= len(rec) {
			yPlace = int16(binary.BigEndian.Uint16(rec[off:]))
		}
		off += 2
	}
	if vf&0x0004 != 0 {
		if off+2 <= len(rec) {
			xAdv = int16(binary.BigEndian.Uint16(rec[off:]))
		}
		off += 2
	}
	if vf&0x0008 != 0 {
		if off+2 <= len(rec) {
			yAdv = int16(binary.BigEndian.Uint16(rec[off:]))
		}
	}
	return xPlace, yPlace, xAdv, yAdv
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
		xp, yp, xa, ya := readValueRecordFields(sub[6:6+vrSize], vf)
		return gposSingleSubtable{
			format: 1,
			cov:    cov,
			single: gposValueDelta{xPlacement: xp, yPlacement: yp, xAdvance: xa, yAdvance: ya},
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
			xp, yp, xa, ya := readValueRecordFields(sub[off:off+vrSize], vf)
			vals[i] = gposValueDelta{xPlacement: xp, yPlacement: yp, xAdvance: xa, yAdvance: ya}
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

// parseAllGPOSLookups 解析GPOS LookupList中的全部查找表（含LookupType 1/2/3/4/5/6/7/8及Extension）
// 入参: gpos GPOS表原始字节切片
// 返回: []otGPOSLookup 解析后的全部GPOS查找表切片
func parseAllGPOSLookups(gpos []byte) []otGPOSLookup {
	if len(gpos) < 10 {
		return nil
	}
	llOff := int(binary.BigEndian.Uint16(gpos[8:10]))
	if llOff == 0 || llOff+2 > len(gpos) {
		return nil
	}
	count := int(binary.BigEndian.Uint16(gpos[llOff : llOff+2]))
	if count <= 0 || llOff+2+count*2 > len(gpos) {
		return nil
	}
	out := make([]otGPOSLookup, count)
	for idx := 0; idx < count; idx++ {
		lType, lFlag, mfSet, subs := readLookupInfo(gpos, llOff, uint16(idx), gposTypeExtension)
		lk := otGPOSLookup{lookupType: lType, lookupFlag: lFlag, markFilterSet: mfSet}
		switch lType {
		case gposTypeSingle:
			for _, sub := range subs {
				if ss, ok := parseGPOSSingleSubtable(sub); ok {
					lk.single = append(lk.single, ss)
				}
			}
		case gposTypePair:
			for _, sub := range subs {
				if ps, ok := parseGPOSPairSubtable(sub); ok {
					lk.pairs = append(lk.pairs, ps)
				}
			}
		case gposTypeCursive:
			for _, sub := range subs {
				if cs, ok := parseGPOSCursiveSubtable(sub); ok {
					lk.cursive = append(lk.cursive, cs)
				}
			}
		case gposTypeMarkToBase, gposTypeMarkToLigature, gposTypeMarkToMark:
			for _, sub := range subs {
				if ms, ok := parseGPOSMarkAttachSubtable(sub, lType); ok {
					lk.marks = append(lk.marks, ms)
				}
			}
		case gposTypeContext:
			for _, sub := range subs {
				lk.context = append(lk.context, parseContextRules(sub)...)
			}
			lk.ctxIndex = buildContextIndex(lk.context)
		case gposTypeChaining:
			for _, sub := range subs {
				lk.context = append(lk.context, parseChainingContextRules(sub)...)
			}
			lk.ctxIndex = buildContextIndex(lk.context)
		}
		out[idx] = lk
	}
	return out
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
	default:
		return ""
	}
}

// parseGPOSScriptData 按指定Feature白名单解析单脚本GPOS定位表并分离kern、chws/vchw/halt/vhal与必需定位查找表
// 入参: gpos GPOS表原始字节切片, lookups 全部已解析GPOS查找表切片, allowedFeatures 允许的Feature索引白名单
// 返回: gposScriptData 单脚本GPOS查找表集合
func parseGPOSScriptData(gpos []byte, lookups []otGPOSLookup, allowedFeatures map[uint16]bool) gposScriptData {
	var data gposScriptData
	featMap := collectFeatureLookupMap(gpos, allowedFeatures, gposTrackedFeatures, len(lookups))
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
	if kernIdx := mergeFeatureLookups(featMap, "kern", "dist"); len(kernIdx) > 0 {
		for _, idx := range kernIdx {
			if lookups[idx].lookupType != gposTypePair || len(lookups[idx].pairs) == 0 {
				continue
			}
			data.pairs = append(data.pairs, gposPairLookup{subtables: lookups[idx].pairs})
		}
	}
	if markIdx := mergeFeatureLookups(featMap, "mark", "mkmk", "abvm", "blwm"); len(markIdx) > 0 {
		for _, idx := range markIdx {
			if len(lookups[idx].marks) == 0 {
				continue
			}
			lk := lookups[idx]
			ml := gposMarkLookup{subtables: lk.marks}
			switch lk.lookupType {
			case gposTypeMarkToBase:
				data.markBase = append(data.markBase, ml)
			case gposTypeMarkToLigature:
				data.markLig = append(data.markLig, ml)
			case gposTypeMarkToMark:
				data.markMark = append(data.markMark, ml)
			}
		}
	}
	return data
}

// parseGPOSTable 按ScriptList/LangSys解析GPOS全部查找表、默认及分脚本定位表
// 入参: gpos GPOS表原始字节切片
// 返回: []otGPOSLookup 全部GPOS查找表切片, gposScriptData 默认脚本GPOS数据, map[string]*gposScriptData 按脚本标签索引的GPOS数据映射, bool 是否解析出有效定位数据
func parseGPOSTable(gpos []byte) ([]otGPOSLookup, gposScriptData, map[string]*gposScriptData, bool) {
	lookups := parseAllGPOSLookups(gpos)
	if len(lookups) == 0 {
		return nil, gposScriptData{}, nil, false
	}
	scripts, order := parseScriptList(gpos)
	if len(scripts) == 0 {
		def := parseGPOSScriptData(gpos, lookups, nil)
		return lookups, def, nil, !def.empty()
	}
	byScript := make(map[string]*gposScriptData, len(scripts))
	hasAny := false
	for _, tag := range order {
		entry := scripts[tag]
		sd := parseGPOSScriptData(gpos, lookups, entry.def)
		if len(entry.langSys) > 0 {
			for lTag, lSet := range entry.langSys {
				lsd := parseGPOSScriptData(gpos, lookups, lSet)
				if !lsd.empty() {
					if sd.byLang == nil {
						sd.byLang = make(map[string]*gposScriptData, len(entry.langSys))
					}
					sd.byLang[lTag] = &lsd
				}
			}
		}
		if !sd.empty() || len(sd.byLang) > 0 {
			byScript[tag] = &sd
			hasAny = true
		}
	}
	var def gposScriptData
	for _, cand := range []string{"DFLT", "dflt", "latn"} {
		if sd := byScript[cand]; sd != nil && (!sd.empty() || len(sd.byLang) > 0) {
			def = *sd
			break
		}
	}
	if def.empty() && len(def.byLang) == 0 && len(order) > 0 {
		for _, tag := range order {
			if sd := byScript[tag]; sd != nil && (!sd.empty() || len(sd.byLang) > 0) {
				def = *sd
				break
			}
		}
	}
	if !def.empty() || len(def.byLang) > 0 {
		hasAny = true
	}
	return lookups, def, byScript, hasAny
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
				records:      sub[16 : 16+int(need)],
			},
		}, true
	}
	return gposPairSubtable{}, false
}

// parseGPOSAnchor 解析OpenType Anchor表(Format 1/2/3)的XY设计坐标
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
	return gposAnchor{
		x:  int16(binary.BigEndian.Uint16(data[offset+2 : offset+4])),
		y:  int16(binary.BigEndian.Uint16(data[offset+4 : offset+6])),
		ok: true,
	}
}

// parseGPOSMarkAttachSubtable 解析GPOS LookupType 4/5/6附标定位子表并完整保留连字多分量锚点
// 入参: sub 附标定位子表原始字节切片, lookupType GPOS查找表类型（4/5/6）
// 返回: gposMarkAttachSubtable 解析后的附标定位子表, bool 是否解析成功
func parseGPOSMarkAttachSubtable(sub []byte, lookupType uint16) (gposMarkAttachSubtable, bool) {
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
	marks := make([]gposMarkRecord, markCount)
	for i := 0; i < markCount; i++ {
		cls := binary.BigEndian.Uint16(markArr[2+i*4:])
		aOff := int(binary.BigEndian.Uint16(markArr[4+i*4:]))
		marks[i] = gposMarkRecord{class: cls, anchor: parseGPOSAnchor(markArr, aOff)}
	}
	baseArr := sub[baseArrOff:]
	baseCount := int(binary.BigEndian.Uint16(baseArr[0:2]))
	if lookupType == gposTypeMarkToLigature {
		if 2+baseCount*2 > len(baseArr) {
			return gposMarkAttachSubtable{}, false
		}
		ligAnchors := make([][][]gposAnchor, baseCount)
		for i := 0; i < baseCount; i++ {
			laOff := int(binary.BigEndian.Uint16(baseArr[2+i*2:]))
			if laOff+2 > len(baseArr) {
				continue
			}
			ligAttach := baseArr[laOff:]
			compCount := int(binary.BigEndian.Uint16(ligAttach[0:2]))
			if compCount <= 0 || uint64(2)+uint64(compCount)*uint64(classCount)*2 > uint64(len(ligAttach)) {
				continue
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

// parseAllGSUBLookups 解析GSUB LookupList中的全部查找表及其LookupFlag以支持直接和上下文嵌套替换
// 入参: gsub GSUB表原始字节切片
// 返回: []otGSUBLookup 解析后的全部GSUB查找表切片
func parseAllGSUBLookups(gsub []byte) []otGSUBLookup {
	if len(gsub) < 10 {
		return nil
	}
	llOff := int(binary.BigEndian.Uint16(gsub[8:10]))
	if llOff == 0 || llOff+2 > len(gsub) {
		return nil
	}
	count := int(binary.BigEndian.Uint16(gsub[llOff : llOff+2]))
	if count <= 0 || llOff+2+count*2 > len(gsub) {
		return nil
	}
	out := make([]otGSUBLookup, count)
	for idx := 0; idx < count; idx++ {
		lType, lFlag, mfSet, subs := readLookupInfo(gsub, llOff, uint16(idx), gsubTypeExtension)
		lk := otGSUBLookup{lookupType: lType, lookupFlag: lFlag, markFilterSet: mfSet}
		switch lType {
		case gsubTypeSingle:
			m := make(map[uint16]uint16)
			for _, sub := range subs {
				parseGSUBSingleSubst(sub, m, false)
			}
			if len(m) > 0 {
				lk.single = m
			}
		case gsubTypeMultiple:
			m := make(map[uint16][]uint16)
			for _, sub := range subs {
				parseGSUBMultipleSubst(sub, m)
			}
			if len(m) > 0 {
				lk.multiple = m
			}
		case gsubTypeAlternate:
			m := make(map[uint16][]uint16)
			for _, sub := range subs {
				parseGSUBAlternateSubst(sub, m)
			}
			if len(m) > 0 {
				lk.alternate = m
			}
		case gsubTypeLigature:
			m := make(map[uint16][]otLigatureRule)
			for _, sub := range subs {
				parseGSUBLigatureSubst(sub, m)
			}
			for first, rules := range m {
				sort.SliceStable(rules, func(i, j int) bool {
					return len(rules[i].components) > len(rules[j].components)
				})
				m[first] = rules
			}
			if len(m) > 0 {
				lk.ligatures = m
			}
		case gsubTypeContext:
			for _, sub := range subs {
				lk.context = append(lk.context, parseContextRules(sub)...)
			}
			lk.ctxIndex = buildContextIndex(lk.context)
		case gsubTypeChaining:
			for _, sub := range subs {
				lk.context = append(lk.context, parseChainingContextRules(sub)...)
			}
			lk.ctxIndex = buildContextIndex(lk.context)
		case gsubTypeReverseChain:
			for _, sub := range subs {
				if r, ok := parseGSUBReverseChainSubst(sub); ok {
					lk.reverseChain = append(lk.reverseChain, r)
				}
			}
		}
		out[idx] = lk
	}
	return out
}

// collectSingleMapFromLookups 将指定单替换查找表索引合并为字形映射表（先匹配优先）
// 入参: lookups 全部GSUB查找表切片, idxs 待合并查找表索引列表
// 返回: map[uint16]uint16 源字形到目标字形单替换映射
func collectSingleMapFromLookups(lookups []otGSUBLookup, idxs []uint16) map[uint16]uint16 {
	var out map[uint16]uint16
	for _, idx := range idxs {
		if int(idx) >= len(lookups) || lookups[idx].lookupType != gsubTypeSingle || len(lookups[idx].single) == 0 {
			continue
		}
		if out == nil {
			out = make(map[uint16]uint16, len(lookups[idx].single))
		}
		for k, v := range lookups[idx].single {
			if _, exists := out[k]; !exists {
				out[k] = v
			}
		}
	}
	return out
}

// collectLigaturesFromLookups 将指定连字查找表索引合并为按组件数降序的连字规则表
// 入参: lookups 全部GSUB查找表切片, idxs 待合并查找表索引列表
// 返回: map[uint16][]otLigatureRule 首字形到连字规则列表映射
func collectLigaturesFromLookups(lookups []otGSUBLookup, idxs []uint16) map[uint16][]otLigatureRule {
	var out map[uint16][]otLigatureRule
	for _, idx := range idxs {
		if int(idx) >= len(lookups) || lookups[idx].lookupType != gsubTypeLigature || len(lookups[idx].ligatures) == 0 {
			continue
		}
		if out == nil {
			out = make(map[uint16][]otLigatureRule)
		}
		for first, rules := range lookups[idx].ligatures {
			out[first] = append(out[first], rules...)
		}
	}
	for first, rules := range out {
		sort.SliceStable(rules, func(i, j int) bool {
			return len(rules[i].components) > len(rules[j].components)
		})
		out[first] = rules
	}
	return out
}

// parseGSUBScriptData 按指定Feature白名单单次遍历提取单脚本GSUB全部高级特征查找表与快捷映射
// 入参: gsub GSUB表原始字节切片, lookups 全部GSUB查找表切片, allowedFeatures 允许的Feature索引白名单
// 返回: gsubScriptData 单脚本GSUB特征数据
func parseGSUBScriptData(gsub []byte, lookups []otGSUBLookup, allowedFeatures map[uint16]bool) gsubScriptData {
	var sd gsubScriptData
	sd.features = collectFeatureLookupMap(gsub, allowedFeatures, gsubTrackedFeatures, len(lookups))
	if len(sd.features) == 0 {
		return sd
	}
	if idxs := sd.features["isol"]; len(idxs) > 0 {
		sd.isol = collectSingleMapFromLookups(lookups, idxs)
	}
	if idxs := sd.features["init"]; len(idxs) > 0 {
		sd.init = collectSingleMapFromLookups(lookups, idxs)
	}
	if idxs := sd.features["medi"]; len(idxs) > 0 {
		sd.medi = collectSingleMapFromLookups(lookups, idxs)
	}
	if idxs := sd.features["fina"]; len(idxs) > 0 {
		sd.fina = collectSingleMapFromLookups(lookups, idxs)
	}
	if idxs := mergeFeatureLookups(sd.features, "rlig", "liga"); len(idxs) > 0 {
		sd.ligatures = collectLigaturesFromLookups(lookups, idxs)
	}
	return sd
}

// collectVerticalSubstMap 按指定Feature白名单构建vert与vrt2合并竖排单替换映射（vrt2优先覆盖vert）
// 入参: gsub GSUB表原始字节切片, lookups 全部GSUB查找表切片, allowed 允许的Feature索引白名单
// 返回: map[uint16]uint16 竖排替换映射表，无替换时返回nil
func collectVerticalSubstMap(gsub []byte, lookups []otGSUBLookup, allowed map[uint16]bool) map[uint16]uint16 {
	featMap := collectFeatureLookupMap(gsub, allowed, gsubVerticalFeatures, len(lookups))
	if len(featMap) == 0 {
		return nil
	}
	vertMap := make(map[uint16]uint16)
	applyVert := func(idxs []uint16, overwrite bool) {
		for _, idx := range idxs {
			if lookups[idx].lookupType != gsubTypeSingle {
				continue
			}
			for k, v := range lookups[idx].single {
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

// parseGSUBTable 解析GSUB表中的默认及ZHS/ZHT/JAN/KOR分语言vert/vrt2竖排表与按脚本筛选的替换特征
// 入参: gsub GSUB表原始字节切片
// 返回: []otGSUBLookup 全部查找表列表, map[uint16]uint16 默认竖排字形替换映射, map[string]map[uint16]uint16 按LangSys区分的竖排映射, gsubScriptData 默认脚本GSUB数据, map[string]*gsubScriptData 分脚本GSUB数据映射, bool 是否解析出有效替换数据
func parseGSUBTable(gsub []byte) ([]otGSUBLookup, map[uint16]uint16, map[string]map[uint16]uint16, gsubScriptData, map[string]*gsubScriptData, bool) {
	lookups := parseAllGSUBLookups(gsub)
	if len(lookups) == 0 {
		return nil, nil, nil, gsubScriptData{}, nil, false
	}
	scripts, order := parseScriptList(gsub)
	vertAllowed, _ := selectScriptFeatureSet(scripts, order, "hani", "kana", "DFLT", "dflt", "latn")
	vertMap := collectVerticalSubstMap(gsub, lookups, vertAllowed)
	if len(vertMap) == 0 && vertAllowed != nil {
		vertMap = collectVerticalSubstMap(gsub, lookups, nil)
	}
	var vertByLang map[string]map[uint16]uint16
	for _, langTag := range cjkVerticalLangTags {
		if set, ok := selectScriptLangFeatureSet(scripts, langTag, "hani", "kana", "DFLT", "dflt", "latn"); ok {
			if vm := collectVerticalSubstMap(gsub, lookups, set); len(vm) > 0 {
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
	if len(scripts) == 0 {
		def := parseGSUBScriptData(gsub, lookups, nil)
		return lookups, vertMap, vertByLang, def, nil, len(vertMap) > 0 || !def.empty()
	}
	byScript := make(map[string]*gsubScriptData, len(scripts))
	hasAny := len(vertMap) > 0 || len(vertByLang) > 0
	for _, tag := range order {
		entry := scripts[tag]
		sd := parseGSUBScriptData(gsub, lookups, entry.def)
		if len(entry.langSys) > 0 {
			for lTag, lSet := range entry.langSys {
				lsd := parseGSUBScriptData(gsub, lookups, lSet)
				if !lsd.empty() {
					if sd.byLang == nil {
						sd.byLang = make(map[string]*gsubScriptData, len(entry.langSys))
					}
					sd.byLang[lTag] = &lsd
				}
			}
		}
		if !sd.empty() || len(sd.byLang) > 0 {
			byScript[tag] = &sd
			hasAny = true
		}
	}
	var def gsubScriptData
	for _, cand := range []string{"DFLT", "dflt", "latn"} {
		if sd := byScript[cand]; sd != nil && (!sd.empty() || len(sd.byLang) > 0) {
			def = *sd
			break
		}
	}
	if def.empty() && len(def.byLang) == 0 {
		for _, tag := range order {
			if sd := byScript[tag]; sd != nil && (!sd.empty() || len(sd.byLang) > 0) {
				def = *sd
				break
			}
		}
	}
	if !def.empty() || len(def.byLang) > 0 {
		hasAny = true
	}
	return lookups, vertMap, vertByLang, def, byScript, hasAny
}

// parseGSUBSingleSubst 解析GSUB SingleSubst Format 1与Format 2并写入映射表
// 入参: sub SingleSubst子表原始字节切片, dst 目标单替换映射表, overwrite 冲突时是否覆盖已有映射
func parseGSUBSingleSubst(sub []byte, dst map[uint16]uint16, overwrite bool) {
	if len(sub) < 6 {
		return
	}
	format := binary.BigEndian.Uint16(sub[0:2])
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	if covOff >= len(sub) {
		return
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return
	}
	set := func(gid, repl uint16) {
		if overwrite {
			dst[gid] = repl
		} else if _, exists := dst[gid]; !exists {
			dst[gid] = repl
		}
	}
	switch format {
	case 1:
		delta := int16(binary.BigEndian.Uint16(sub[4:6]))
		cov.forEach(func(gid uint16, _ int) {
			set(gid, uint16(int32(gid)+int32(delta)))
		})
	case 2:
		count := int(binary.BigEndian.Uint16(sub[4:6]))
		if 6+count*2 > len(sub) {
			return
		}
		cov.forEach(func(gid uint16, covIdx int) {
			if covIdx < count {
				set(gid, binary.BigEndian.Uint16(sub[6+covIdx*2:]))
			}
		})
	}
}

// parseGSUBMultipleSubst 解析GSUB MultipleSubst Format 1一对多分解替换表
// 入参: sub MultipleSubst子表原始字节切片, dst 目标一对多分解映射表
func parseGSUBMultipleSubst(sub []byte, dst map[uint16][]uint16) {
	if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	seqCount := int(binary.BigEndian.Uint16(sub[4:6]))
	if covOff >= len(sub) || 6+seqCount*2 > len(sub) {
		return
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return
	}
	cov.forEach(func(gid uint16, covIdx int) {
		if covIdx >= seqCount {
			return
		}
		if _, exists := dst[gid]; exists {
			return
		}
		sOff := int(binary.BigEndian.Uint16(sub[6+covIdx*2:]))
		if sOff+2 > len(sub) {
			return
		}
		cnt := int(binary.BigEndian.Uint16(sub[sOff : sOff+2]))
		if cnt <= 0 || sOff+2+cnt*2 > len(sub) {
			return
		}
		seq := make([]uint16, cnt)
		for i := 0; i < cnt; i++ {
			seq[i] = binary.BigEndian.Uint16(sub[sOff+2+i*2:])
		}
		dst[gid] = seq
	})
}

// parseGSUBAlternateSubst 解析GSUB Type 3 AlternateSubst Format 1候选替代字形表
// 入参: sub AlternateSubst子表原始字节切片, dst 目标候选替代映射表
func parseGSUBAlternateSubst(sub []byte, dst map[uint16][]uint16) {
	if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	setCount := int(binary.BigEndian.Uint16(sub[4:6]))
	if covOff >= len(sub) || 6+setCount*2 > len(sub) {
		return
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return
	}
	cov.forEach(func(gid uint16, covIdx int) {
		if covIdx >= setCount {
			return
		}
		if _, exists := dst[gid]; exists {
			return
		}
		aOff := int(binary.BigEndian.Uint16(sub[6+covIdx*2:]))
		if aOff+2 > len(sub) {
			return
		}
		cnt := int(binary.BigEndian.Uint16(sub[aOff : aOff+2]))
		if cnt <= 0 || aOff+2+cnt*2 > len(sub) {
			return
		}
		alts := make([]uint16, cnt)
		for i := 0; i < cnt; i++ {
			alts[i] = binary.BigEndian.Uint16(sub[aOff+2+i*2:])
		}
		dst[gid] = alts
	})
}

// parseGSUBReverseChainSubst 解析GSUB Type 8 ReverseChainingContextSingle Format 1逆向链式单替换子表
// 入参: sub ReverseChainingContextSingle子表原始字节切片
// 返回: otReverseChainRule 解析后的逆向链式规则, bool 是否解析成功
func parseGSUBReverseChainSubst(sub []byte) (otReverseChainRule, bool) {
	if len(sub) < 10 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return otReverseChainRule{}, false
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	if covOff >= len(sub) {
		return otReverseChainRule{}, false
	}
	inCov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return otReverseChainRule{}, false
	}
	pos := 4
	btCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
	pos += 2
	if pos+btCnt*2+2 > len(sub) {
		return otReverseChainRule{}, false
	}
	btCovs := make([]otCoverage, btCnt)
	for i := 0; i < btCnt; i++ {
		off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
		if off >= len(sub) {
			return otReverseChainRule{}, false
		}
		c, cok := parseCoverage(sub[off:])
		if !cok {
			return otReverseChainRule{}, false
		}
		btCovs[i] = c
	}
	pos += btCnt * 2
	laCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
	pos += 2
	if pos+laCnt*2+2 > len(sub) {
		return otReverseChainRule{}, false
	}
	laCovs := make([]otCoverage, laCnt)
	for i := 0; i < laCnt; i++ {
		off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
		if off >= len(sub) {
			return otReverseChainRule{}, false
		}
		c, cok := parseCoverage(sub[off:])
		if !cok {
			return otReverseChainRule{}, false
		}
		laCovs[i] = c
	}
	pos += laCnt * 2
	glyphCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
	pos += 2
	if glyphCnt <= 0 || pos+glyphCnt*2 > len(sub) {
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

// parseGSUBLigatureSubst 解析GSUB LigatureSubst Format 1并追加连字规则
// 入参: sub LigatureSubst子表原始字节切片, dst 目标连字规则映射表
func parseGSUBLigatureSubst(sub []byte, dst map[uint16][]otLigatureRule) {
	if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	setCount := int(binary.BigEndian.Uint16(sub[4:6]))
	if covOff >= len(sub) || 6+setCount*2 > len(sub) {
		return
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return
	}
	cov.forEach(func(firstGID uint16, covIdx int) {
		if covIdx >= setCount {
			return
		}
		lsOff := int(binary.BigEndian.Uint16(sub[6+covIdx*2:]))
		if lsOff+2 > len(sub) {
			return
		}
		ls := sub[lsOff:]
		ligCount := int(binary.BigEndian.Uint16(ls[0:2]))
		if 2+ligCount*2 > len(ls) {
			return
		}
		for i := 0; i < ligCount; i++ {
			ligOff := int(binary.BigEndian.Uint16(ls[2+i*2:]))
			if ligOff+4 > len(ls) {
				continue
			}
			lig := ls[ligOff:]
			ligGID := binary.BigEndian.Uint16(lig[0:2])
			compCount := int(binary.BigEndian.Uint16(lig[2:4]))
			if compCount < 2 || 4+(compCount-1)*2 > len(lig) {
				continue
			}
			comps := make([]uint16, compCount-1)
			for j := 0; j < compCount-1; j++ {
				comps[j] = binary.BigEndian.Uint16(lig[4+j*2:])
			}
			dst[firstGID] = append(dst[firstGID], otLigatureRule{components: comps, ligGID: ligGID})
		}
	})
}

// parseSeqLookupRecords 从字节切片指定位置解析OpenType SequenceLookupRecord数组
// 入参: data 源字节切片, off 起始字节偏移, count 记录数量
// 返回: []otSeqLookupRecord 解析后的嵌套查找记录切片, bool 是否未越界
func parseSeqLookupRecords(data []byte, off, count int) ([]otSeqLookupRecord, bool) {
	if count <= 0 || off+count*4 > len(data) {
		return nil, false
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

// parseContextRules 解析GSUB Type 5或GPOS Type 7的SequenceContext Format 1/2/3规则
// 入参: sub SequenceContext子表原始字节切片
// 返回: []otContextRule 解析后的上下文规则列表
func parseContextRules(sub []byte) []otContextRule {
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
		if !ok {
			return nil
		}
		var out []otContextRule
		cov.forEach(func(firstGID uint16, covIdx int) {
			if covIdx >= setCnt {
				return
			}
			rsOff := int(binary.BigEndian.Uint16(sub[6+covIdx*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				return
			}
			rs := sub[rsOff:]
			rCnt := int(binary.BigEndian.Uint16(rs[0:2]))
			if 2+rCnt*2 > len(rs) {
				return
			}
			for i := 0; i < rCnt; i++ {
				rOff := int(binary.BigEndian.Uint16(rs[2+i*2:]))
				if rOff+4 > len(rs) {
					continue
				}
				rule := rs[rOff:]
				gCnt := int(binary.BigEndian.Uint16(rule[0:2]))
				recCnt := int(binary.BigEndian.Uint16(rule[2:4]))
				if gCnt < 1 || 4+(gCnt-1)*2+recCnt*4 > len(rule) {
					continue
				}
				inIDs := make([]uint16, gCnt)
				inIDs[0] = firstGID
				for j := 1; j < gCnt; j++ {
					inIDs[j] = binary.BigEndian.Uint16(rule[4+(j-1)*2:])
				}
				recs, rok := parseSeqLookupRecords(rule, 4+(gCnt-1)*2, recCnt)
				if !rok {
					continue
				}
				out = append(out, otContextRule{mode: otMatchGlyph, inputIDs: inIDs, records: recs})
			}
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
		if !ok1 || !ok2 {
			return nil
		}
		var out []otContextRule
		for cls := 0; cls < setCnt; cls++ {
			rsOff := int(binary.BigEndian.Uint16(sub[8+cls*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				continue
			}
			rs := sub[rsOff:]
			rCnt := int(binary.BigEndian.Uint16(rs[0:2]))
			if 2+rCnt*2 > len(rs) {
				continue
			}
			for i := 0; i < rCnt; i++ {
				rOff := int(binary.BigEndian.Uint16(rs[2+i*2:]))
				if rOff+4 > len(rs) {
					continue
				}
				rule := rs[rOff:]
				gCnt := int(binary.BigEndian.Uint16(rule[0:2]))
				recCnt := int(binary.BigEndian.Uint16(rule[2:4]))
				if gCnt < 1 || 4+(gCnt-1)*2+recCnt*4 > len(rule) {
					continue
				}
				inIDs := make([]uint16, gCnt)
				inIDs[0] = uint16(cls)
				for j := 1; j < gCnt; j++ {
					inIDs[j] = binary.BigEndian.Uint16(rule[4+(j-1)*2:])
				}
				recs, rok := parseSeqLookupRecords(rule, 4+(gCnt-1)*2, recCnt)
				if !rok {
					continue
				}
				out = append(out, otContextRule{mode: otMatchClass, firstCov: cov, inputClassDef: cd, inputIDs: inIDs, records: recs})
			}
		}
		return out
	case 3:
		inCnt := int(binary.BigEndian.Uint16(sub[2:4]))
		recCnt := int(binary.BigEndian.Uint16(sub[4:6]))
		if inCnt <= 0 || recCnt <= 0 || 6+inCnt*2+recCnt*4 > len(sub) {
			return nil
		}
		inputs := make([]otCoverage, inCnt)
		for i := 0; i < inCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[6+i*2:]))
			if off >= len(sub) {
				return nil
			}
			c, ok := parseCoverage(sub[off:])
			if !ok {
				return nil
			}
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

// parseChainingContextRules 解析GSUB Type 6或GPOS Type 8的ChainedSequenceContext Format 1/2/3规则
// 入参: sub ChainedSequenceContext子表原始字节切片
// 返回: []otContextRule 解析后的链式上下文规则列表
func parseChainingContextRules(sub []byte) []otContextRule {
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
		if !ok {
			return nil
		}
		var out []otContextRule
		cov.forEach(func(firstGID uint16, covIdx int) {
			if covIdx >= setCnt {
				return
			}
			rsOff := int(binary.BigEndian.Uint16(sub[6+covIdx*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				return
			}
			rs := sub[rsOff:]
			rCnt := int(binary.BigEndian.Uint16(rs[0:2]))
			if 2+rCnt*2 > len(rs) {
				return
			}
			for i := 0; i < rCnt; i++ {
				rOff := int(binary.BigEndian.Uint16(rs[2+i*2:]))
				if rOff >= len(rs) {
					continue
				}
				bt, in, la, recs, rok := parseChainedIDRule(rs[rOff:], firstGID)
				if !rok {
					continue
				}
				out = append(out, otContextRule{mode: otMatchGlyph, backtrackIDs: bt, inputIDs: in, lookaheadIDs: la, records: recs})
			}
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
		if !ok1 || !ok2 {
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
		var out []otContextRule
		for cls := 0; cls < setCnt; cls++ {
			rsOff := int(binary.BigEndian.Uint16(sub[12+cls*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				continue
			}
			rs := sub[rsOff:]
			rCnt := int(binary.BigEndian.Uint16(rs[0:2]))
			if 2+rCnt*2 > len(rs) {
				continue
			}
			for i := 0; i < rCnt; i++ {
				rOff := int(binary.BigEndian.Uint16(rs[2+i*2:]))
				if rOff >= len(rs) {
					continue
				}
				bt, in, la, recs, rok := parseChainedIDRule(rs[rOff:], uint16(cls))
				if !rok {
					continue
				}
				out = append(out, otContextRule{
					mode:              otMatchClass,
					firstCov:          cov,
					backtrackClassDef: btCD,
					inputClassDef:     inCD,
					lookaheadClassDef: laCD,
					backtrackIDs:      bt,
					inputIDs:          in,
					lookaheadIDs:      la,
					records:           recs,
				})
			}
		}
		return out
	case 3:
		if len(sub) < 10 {
			return nil
		}
		pos := 2
		btCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
		pos += 2
		if pos+btCnt*2+2 > len(sub) {
			return nil
		}
		bt := make([]otCoverage, btCnt)
		for i := 0; i < btCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
			if off >= len(sub) {
				return nil
			}
			c, ok := parseCoverage(sub[off:])
			if !ok {
				return nil
			}
			bt[i] = c
		}
		pos += btCnt * 2
		inCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
		pos += 2
		if inCnt <= 0 || pos+inCnt*2+2 > len(sub) {
			return nil
		}
		in := make([]otCoverage, inCnt)
		for i := 0; i < inCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
			if off >= len(sub) {
				return nil
			}
			c, ok := parseCoverage(sub[off:])
			if !ok {
				return nil
			}
			in[i] = c
		}
		pos += inCnt * 2
		laCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
		pos += 2
		if pos+laCnt*2+2 > len(sub) {
			return nil
		}
		la := make([]otCoverage, laCnt)
		for i := 0; i < laCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
			if off >= len(sub) {
				return nil
			}
			c, ok := parseCoverage(sub[off:])
			if !ok {
				return nil
			}
			la[i] = c
		}
		pos += laCnt * 2
		recCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
		pos += 2
		recs, rok := parseSeqLookupRecords(sub, pos, recCnt)
		if !rok {
			return nil
		}
		return []otContextRule{{mode: otMatchCoverage, backtrackCov: bt, inputCov: in, lookaheadCov: la, records: recs}}
	}
	return nil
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

// add 累加另一组GPOS双字形8分量调整值
// 入参: other 待累加的双字形调整值
func (d *gposPairDelta) add(other gposPairDelta) {
	d.xPlacement1 += other.xPlacement1
	d.yPlacement1 += other.yPlacement1
	d.xAdvance1 += other.xAdvance1
	d.yAdvance1 += other.yAdvance1
	d.xPlacement2 += other.xPlacement2
	d.yPlacement2 += other.yPlacement2
	d.xAdvance2 += other.xAdvance2
	d.yAdvance2 += other.yAdvance2
}

// empty 判断脚本GPOS查找表集合是否为空
// 返回: bool 是否无任何GPOS查找表
func (g gposScriptData) empty() bool {
	return len(g.features) == 0 && len(g.baseLookups) == 0 && len(g.kernLookups) == 0 && len(g.vkrnLookups) == 0 && len(g.vpalLookups) == 0 && len(g.chwsLookups) == 0 && len(g.vchwLookups) == 0 && len(g.haltLookups) == 0 && len(g.vhalLookups) == 0 && len(g.pairs) == 0 && len(g.markBase) == 0 && len(g.markLig) == 0 && len(g.markMark) == 0
}

// empty 判断脚本GSUB查找表集合是否为空
// 返回: bool 是否无任何GSUB查找表或映射
func (g gsubScriptData) empty() bool {
	return len(g.ligatures) == 0 && len(g.features) == 0 && len(g.isol) == 0 && len(g.init) == 0 && len(g.medi) == 0 && len(g.fina) == 0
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

// forEach 按覆盖索引顺序遍历Coverage表中的全部字形编号
// 入参: fn 接收字形编号与覆盖索引的遍历回调
func (c otCoverage) forEach(fn func(gid uint16, covIdx int)) {
	switch c.format {
	case 1:
		for i, g := range c.glyphs {
			fn(g, i)
		}
	case 2:
		for _, r := range c.ranges {
			for g := uint32(r.start); g <= uint32(r.end); g++ {
				fn(uint16(g), int(r.value)+int(g-uint32(r.start)))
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
				xp1, yp1, xa1, ya1 := readValueRecordFields(vr1, p.f1.valueFormat1)
				xp2, yp2, xa2, ya2 := readValueRecordFields(vr2, p.f1.valueFormat2)
				return gposPairDelta{
					xPlacement1: xp1, yPlacement1: yp1, xAdvance1: xa1, yAdvance1: ya1,
					xPlacement2: xp2, yPlacement2: yp2, xAdvance2: xa2, yAdvance2: ya2,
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
		xp1, yp1, xa1, ya1 := readValueRecordFields(vr1, p.f2.valueFormat1)
		xp2, yp2, xa2, ya2 := readValueRecordFields(vr2, p.f2.valueFormat2)
		return gposPairDelta{
			xPlacement1: xp1, yPlacement1: yp1, xAdvance1: xa1, yAdvance1: ya1,
			xPlacement2: xp2, yPlacement2: yp2, xAdvance2: xa2, yAdvance2: ya2,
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

// lookupComponent 在单个GPOS MarkAttach子表中按指定连字分量计算附标对齐位移（设计单位）
// 入参: baseGID 基准字形编号, markGID 附标字形编号, compIdx 连字分量索引（负值表示自动匹配）
// 返回: float64 设计单位X位移, float64 设计单位Y位移, bool 是否命中锚点
func (m *gposMarkAttachSubtable) lookupComponent(baseGID, markGID uint16, compIdx int) (dx, dy float64, ok bool) {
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
				ba := comps[ci][mr.class]
				return float64(ba.x) - float64(mr.anchor.x), float64(ba.y) - float64(mr.anchor.y), true
			}
			return 0, 0, false
		}
		for c := len(comps) - 1; c >= 0; c-- {
			if int(mr.class) < len(comps[c]) && comps[c][mr.class].ok {
				ba := comps[c][mr.class]
				return float64(ba.x) - float64(mr.anchor.x), float64(ba.y) - float64(mr.anchor.y), true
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
	return float64(ba.x) - float64(mr.anchor.x), float64(ba.y) - float64(mr.anchor.y), true
}

// lookupComponent 按首命中停止规则在单个附标定位查找表内查询位移
// 入参: baseGID 基准字形编号, markGID 附标字形编号, compIdx 连字分量索引（负值表示自动匹配）
// 返回: float64 设计单位X位移, float64 设计单位Y位移, bool 是否命中锚点
func (l *gposMarkLookup) lookupComponent(baseGID, markGID uint16, compIdx int) (dx, dy float64, ok bool) {
	for i := range l.subtables {
		if x, y, found := l.subtables[i].lookupComponent(baseGID, markGID, compIdx); found {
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
	langTag := normalizeOpenTypeLangTag(lang)
	pickLang := func(sd *gposScriptData) *gposScriptData {
		if sd == nil {
			return nil
		}
		if langTag != "" && len(sd.byLang) > 0 {
			if lsd := sd.byLang[langTag]; lsd != nil && !lsd.empty() {
				return lsd
			}
		}
		if !sd.empty() {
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
	langTag := normalizeOpenTypeLangTag(lang)
	pickLang := func(sd *gsubScriptData) *gsubScriptData {
		if sd == nil {
			return nil
		}
		if langTag != "" && len(sd.byLang) > 0 {
			if lsd := sd.byLang[langTag]; lsd != nil && !lsd.empty() {
				return lsd
			}
		}
		if !sd.empty() {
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

// pairDelta 查询指定脚本及字偶在GPOS PairPos或kern表中的全部8个定位分量调整值（设计单位）
// 入参: script OpenType脚本标签, leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: gposPairDelta 累计8分量定位调整值, bool 是否存在匹配调整
func (s *sfntShaping) pairDelta(script string, leftGID, rightGID uint16) (gposPairDelta, bool) {
	if s == nil {
		return gposPairDelta{}, false
	}
	if sd := s.gposForScript(script); sd != nil && len(sd.pairs) > 0 {
		var total gposPairDelta
		matched := false
		for i := range sd.pairs {
			if d, ok := sd.pairs[i].lookup(leftGID, rightGID); ok {
				total.add(d)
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
			return gposPairDelta{xAdvance1: int16(total)}, true
		}
	}
	return gposPairDelta{}, false
}

// kerningForScript 按脚本查询指定字偶的水平字距调整值（设计单位）
// 入参: script OpenType脚本标签, leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: float64 设计单位水平字距调整值
func (s *sfntShaping) kerningForScript(script string, leftGID, rightGID uint16) float64 {
	d, ok := s.pairDelta(script, leftGID, rightGID)
	if !ok {
		return 0
	}
	return float64(int(d.xAdvance1) + int(d.xPlacement2))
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

// markOffsetForScript 结合GDEF分类与连字分量索引在GPOS附标表中计算位移（设计单位）
// 入参: script OpenType脚本标签, baseGID 基准字形编号, markGID 附标字形编号, compIdx 连字分量索引（负值表示自动匹配）
// 返回: float64 设计单位X位移, float64 设计单位Y位移, bool 是否命中锚点
func (s *sfntShaping) markOffsetForScript(script string, baseGID, markGID uint16, compIdx int) (dx, dy float64, ok bool) {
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
	tryList := func(list []gposMarkLookup) (float64, float64, bool) {
		for i := range list {
			if x, y, found := list[i].lookupComponent(baseGID, markGID, compIdx); found {
				return x, y, true
			}
		}
		return 0, 0, false
	}
	switch baseCls {
	case gdefClassMark:
		if x, y, found := tryList(sd.markMark); found {
			return x, y, true
		}
	case gdefClassLigature:
		if x, y, found := tryList(sd.markLig); found {
			return x, y, true
		}
	case gdefClassBase:
		if x, y, found := tryList(sd.markBase); found {
			return x, y, true
		}
	}
	if compIdx >= 0 {
		if x, y, found := tryList(sd.markLig); found {
			return x, y, true
		}
	}
	if x, y, found := tryList(sd.markBase); found {
		return x, y, true
	}
	if x, y, found := tryList(sd.markLig); found {
		return x, y, true
	}
	if x, y, found := tryList(sd.markMark); found {
		return x, y, true
	}
	return 0, 0, false
}

// applyGPOSLookupAt 在指定字形位置执行单个GPOS查找表并更新设计空间状态数组
// 入参: gids 字形编号序列, compIdxs 连字分量索引（可为nil）, state 设计空间定位状态数组, pos 目标位置下标, lkIdx 查找表索引, depth 递归深度
// 返回: int 位置推进步长, bool 是否命中调整
func (s *sfntShaping) applyGPOSLookupAt(gids []uint16, compIdxs []int, state []gposRunState, pos int, lkIdx uint16, depth int) (int, bool) {
	if depth > 8 || int(lkIdx) >= len(s.gposLookups) || pos < 0 || pos >= len(gids) {
		return 1, false
	}
	lk := &s.gposLookups[lkIdx]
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
				state[pos].xPlace += float64(d.xPlacement)
				state[pos].yPlace += float64(d.yPlacement)
				state[pos].xAdv += float64(d.xAdvance)
				state[pos].yAdv += float64(d.yAdvance)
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
				state[pos].xPlace += float64(d.xPlacement1)
				state[pos].yPlace += float64(d.yPlacement1)
				state[pos].xAdv += float64(d.xAdvance1)
				state[pos].yAdv += float64(d.yAdvance1)
				state[nextPos].xPlace += float64(d.xPlacement2)
				state[nextPos].yPlace += float64(d.yPlacement2)
				state[nextPos].xAdv += float64(d.xAdvance2)
				state[nextPos].yAdv += float64(d.yAdvance2)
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
			if lk.lookupFlag&lookupFlagRightToLeft != 0 {
				state[nextPos].xAdv = float64(nextRec.entry.x) - state[nextPos].origAdv
				state[pos].xPlace -= float64(curRec.exit.x)
				state[pos].xAdv -= float64(curRec.exit.x)
				state[pos].cursiveNext = nextPos
				state[pos].cursiveDY = float64(nextRec.entry.y) - float64(curRec.exit.y)
			} else {
				state[pos].xAdv = float64(curRec.exit.x) - state[pos].origAdv
				state[nextPos].xPlace -= float64(nextRec.entry.x)
				state[nextPos].xAdv -= float64(nextRec.entry.x)
				state[nextPos].cursiveNext = pos
				state[nextPos].cursiveDY = float64(curRec.exit.y) - float64(nextRec.entry.y)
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
			if dx, dy, ok := lk.marks[i].lookupComponent(gids[basePos], gids[pos], -1); ok {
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
			if dx, dy, ok := lk.marks[i].lookupComponent(gids[ligPos], gids[pos], comp); ok {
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
			if dx, dy, ok := lk.marks[i].lookupComponent(gids[prevPos], gids[pos], -1); ok {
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
				if int(rec.seqIndex) < len(inPos) {
					if _, hit := s.applyGPOSLookupAt(gids, compIdxs, state, inPos[rec.seqIndex], rec.lookupIndex, depth+1); hit {
						applied = true
					}
				}
			}
			if applied {
				return inPos[len(inPos)-1] - pos + 1, true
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

// applyGPOSWithFeaturesForLangInto 按脚本与语言系统标签执行GPOS定位并优先复用调用方缓冲与128槽栈状态数组消除堆分配
// 入参: dst 可复用输出缓冲, script OpenType脚本标签, lang 语言标签或BCP47语言码, gids 字形编号序列, advances 各字形原始1000-EM水平前进宽度, compIdxs 连字分量索引, unitsPerEm 每EM设计单位数, enableKern 是否启用字偶距, extraFeatures 额外启用的GPOS特性标签列表
// 返回: []GlyphPos 各字形在1000-EM空间中的定位偏移与前进增量
func (s *sfntShaping) applyGPOSWithFeaturesForLangInto(dst []GlyphPos, script, lang string, gids []uint16, advances []float64, compIdxs []int, unitsPerEm float64, enableKern bool, extraFeatures ...string) []GlyphPos {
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
	hasKernGPOS := enableKern && sd != nil && len(sd.kernLookups) > 0
	if sd != nil {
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
	for _, lkIdx := range lookups {
		if int(lkIdx) >= len(s.gposLookups) {
			continue
		}
		for pos := 0; pos < n; {
			step, _ := s.applyGPOSLookupAt(gids, compIdxs, state, pos, lkIdx, 0)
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
				XOffset:  state[i].xPlace * toEM,
				YOffset:  state[i].yPlace * toEM,
				XAdvance: state[i].xAdv * toEM,
				YAdvance: state[i].yAdv * toEM,
			}
		}
		return out
	}
	cursiveYResolved := make([]bool, n)
	cursiveY := make([]float64, n)
	var resolveCursiveY func(idx, depth int) float64
	resolveCursiveY = func(idx, depth int) float64 {
		if idx < 0 || idx >= n || depth > 64 {
			return 0
		}
		if cursiveYResolved[idx] {
			return cursiveY[idx]
		}
		cursiveYResolved[idx] = true
		y := state[idx].yPlace
		if state[idx].cursiveNext >= 0 {
			y += state[idx].cursiveDY + resolveCursiveY(state[idx].cursiveNext, depth+1)
		}
		cursiveY[idx] = y
		return y
	}
	for i := 0; i < n; i++ {
		resolveCursiveY(i, 0)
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
			absX[idx] = curX[idx] + state[idx].xPlace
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

// halfWidthAdjust 查询指定字形在GPOS halt(横排)或vhal(竖排)特性中的半角宽度挤压定位调整（1000-EM）
// 入参: script OpenType脚本标签, gid 目标字形编号, vertical 是否查询竖排vhal特性, unitsPerEm 字体每EM设计单位数
// 返回: float64 1000-EM水平或垂直位置偏移, float64 1000-EM前进增量, bool 是否命中halt/vhal调整
func (s *sfntShaping) halfWidthAdjust(script string, gid uint16, vertical bool, unitsPerEm float64) (float64, float64, bool) {
	if s == nil {
		return 0, 0, false
	}
	sd := s.gposForScript(script)
	if sd == nil {
		return 0, 0, false
	}
	lookups := sd.haltLookups
	if vertical {
		lookups = sd.vhalLookups
	}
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
		if int(lkIdx) >= len(s.gposLookups) {
			continue
		}
		lk := &s.gposLookups[lkIdx]
		if lk.lookupType != gposTypeSingle {
			continue
		}
		for i := range lk.single {
			if d, ok := lk.single[i].lookup(gid); ok {
				if vertical {
					place += float64(d.yPlacement)
					adv += float64(d.yAdvance)
				} else {
					place += float64(d.xPlacement)
					adv += float64(d.xAdvance)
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
	if s == nil || len(s.vertSubst) == 0 {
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
	var m map[uint16]uint16
	switch form {
	case "isol":
		m = sd.isol
	case "init":
		m = sd.init
	case "medi":
		m = sd.medi
	case "fina":
		m = sd.fina
	default:
		return 0, false
	}
	if len(m) == 0 {
		return 0, false
	}
	repl, ok := m[gid]
	return repl, ok
}

// hasArabicGSUB 判断字体是否包含阿拉伯语脚本的GSUB连写或必需连字特征
// 返回: bool 是否具备阿拉伯语GSUB特征
func (s *sfntShaping) hasArabicGSUB() bool {
	if s == nil {
		return false
	}
	hasFeat := func(sd *gsubScriptData) bool {
		return len(sd.isol) > 0 || len(sd.init) > 0 || len(sd.medi) > 0 || len(sd.fina) > 0 || len(sd.features["rlig"]) > 0 || len(sd.features["calt"]) > 0 || len(sd.features["ccmp"]) > 0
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
	if sd == nil || len(sd.ligatures) == 0 {
		return 0, 0, false
	}
	rules := sd.ligatures[gids[0]]
	for _, r := range rules {
		need := 1 + len(r.components)
		if len(gids) < need {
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
			return r.ligGID, need, true
		}
	}
	return 0, 0, false
}

// applyLookupAtInfo 在带元数据的字形序列指定位置应用单个GSUB查找表（完整支持LookupFlag、变长1->N与N->1写回及连字分量索引）
// 入参: items 当前带元数据字形序列, pos 应用起始下标, lkIdx GSUB查找表索引, depth 嵌套递归深度
// 返回: []ShapedGlyph 替换后的字形序列, int 位置推进步长, bool 是否发生替换
func (s *sfntShaping) applyLookupAtInfo(items []ShapedGlyph, pos int, lkIdx uint16, depth int) ([]ShapedGlyph, int, bool) {
	if depth > 8 || int(lkIdx) >= len(s.gsubLookups) || pos < 0 || pos >= len(items) {
		return items, 1, false
	}
	lk := &s.gsubLookups[lkIdx]
	if s.shouldSkipGlyph(items[pos].GID, lk.lookupFlag, lk.markFilterSet) {
		return items, 1, false
	}
	gidAt := func(i int) uint16 {
		return items[i].GID
	}
	switch lk.lookupType {
	case gsubTypeSingle:
		if repl, ok := lk.single[items[pos].GID]; ok {
			items[pos].GID = repl
			return items, 1, true
		}
	case gsubTypeMultiple:
		if seq, ok := lk.multiple[items[pos].GID]; ok && len(seq) > 0 {
			src := items[pos]
			out := make([]ShapedGlyph, 0, len(items)-1+len(seq))
			out = append(out, items[:pos]...)
			for _, g := range seq {
				out = append(out, ShapedGlyph{GID: g, SourceIndex: src.SourceIndex, SourceEnd: src.SourceEnd, CompIndex: src.CompIndex})
			}
			out = append(out, items[pos+1:]...)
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
		effFlag := lk.lookupFlag
		if effFlag&lookupFlagIgnoreMarks == 0 && s.hasGDEF {
			effFlag |= lookupFlagIgnoreMarks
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
			for j, comp := range r.components {
				next := s.nextActiveIndex(len(items), gidAt, cur, effFlag, lk.markFilterSet)
				if next < 0 || items[next].GID != comp {
					matched = false
					break
				}
				matchPos[1+j] = next
				cur = next
			}
			if !matched {
				continue
			}
			lastPos := matchPos[need-1]
			out := make([]ShapedGlyph, 0, len(items)-need+1)
			out = append(out, items[:pos]...)
			out = append(out, ShapedGlyph{
				GID:         r.ligGID,
				SourceIndex: items[pos].SourceIndex,
				SourceEnd:   items[lastPos].SourceEnd,
				CompIndex:   -1,
			})
			emittedMarks := 0
			for cIdx := 0; cIdx < need-1; cIdx++ {
				for k := matchPos[cIdx] + 1; k < matchPos[cIdx+1]; k++ {
					m := items[k]
					m.CompIndex = cIdx
					out = append(out, m)
					emittedMarks++
				}
			}
			nextPos := lastPos + 1
			for nextPos < len(items) && s.isMarkGlyph(items[nextPos].GID) {
				m := items[nextPos]
				m.CompIndex = need - 1
				out = append(out, m)
				emittedMarks++
				nextPos++
			}
			out = append(out, items[nextPos:]...)
			return out, 1 + emittedMarks, true
		}
	case gsubTypeContext, gsubTypeChaining:
		bIdxs, gIdxs, mayHit := lk.ctxIndex.candidates(items[pos].GID)
		if !mayHit {
			return items, 1, false
		}
		var posBuf [16]int
		tryRule := func(i int) ([]ShapedGlyph, int, bool) {
			inPos, ok := s.matchContextRule(&lk.context[i], len(items), gidAt, pos, lk.lookupFlag, lk.markFilterSet, posBuf[:0])
			if !ok {
				return items, 1, false
			}
			cur := items
			applied := false
			for _, rec := range lk.context[i].records {
				if int(rec.seqIndex) >= len(inPos) {
					continue
				}
				tPos := inPos[rec.seqIndex]
				if tPos < 0 || tPos >= len(cur) {
					continue
				}
				oldLen := len(cur)
				nextItems, _, hit := s.applyLookupAtInfo(cur, tPos, rec.lookupIndex, depth+1)
				if hit {
					applied = true
					delta := len(nextItems) - oldLen
					cur = nextItems
					if delta != 0 {
						for j := range inPos {
							if inPos[j] > tPos {
								inPos[j] += delta
							}
						}
					}
				}
			}
			if applied {
				endPos := inPos[len(inPos)-1]
				step := endPos - pos + 1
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
				prev := s.prevActiveIndex(gidAt, btCur, lk.lookupFlag, lk.markFilterSet)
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
				next := s.nextActiveIndex(len(items), gidAt, laCur, lk.lookupFlag, lk.markFilterSet)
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

// applyScriptFeaturesForLangWithInfoInto 按指定脚本与语言系统标签顺序执行GSUB特征集合并优先复用调用方缓冲
// 入参: dst 可复用输出缓冲, script OpenType脚本标签, lang 语言标签或BCP47语言码, gids 输入字形编号序列, featureTags 特征标签列表
// 返回: []ShapedGlyph 替换后的带元数据字形序列
func (s *sfntShaping) applyScriptFeaturesForLangWithInfoInto(dst []ShapedGlyph, script, lang string, gids []uint16, featureTags ...string) []ShapedGlyph {
	var cur []ShapedGlyph
	if cap(dst) >= len(gids) {
		cur = dst[:len(gids)]
	} else {
		cur = make([]ShapedGlyph, len(gids))
	}
	for i, g := range gids {
		cur[i] = ShapedGlyph{GID: g, SourceIndex: i, SourceEnd: i + 1, CompIndex: -1}
	}
	if s == nil || len(gids) == 0 || len(s.gsubLookups) == 0 {
		return cur
	}
	sd := s.gsubForScriptLang(script, lang)
	if sd == nil || len(sd.features) == 0 {
		return cur
	}
	var single []uint16
	hits := 0
	for _, tag := range featureTags {
		if list := sd.features[tag]; len(list) > 0 {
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
			idxs = append(idxs, sd.features[tag]...)
		}
		slices.Sort(idxs)
		idxs = slices.Compact(idxs)
	}
	for _, idx := range idxs {
		if int(idx) < len(s.gsubLookups) && s.gsubLookups[idx].lookupType == gsubTypeReverseChain {
			for pos := len(cur) - 1; pos >= 0; pos-- {
				next, _, _ := s.applyLookupAtInfo(cur, pos, idx, 0)
				cur = next
			}
			continue
		}
		for pos := 0; pos < len(cur); {
			next, step, _ := s.applyLookupAtInfo(cur, pos, idx, 0)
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
