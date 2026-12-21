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
	"sort"
)

// OpenType GDEF字形分类及GPOS/GSUB查找类型常量
const (
	gdefClassBase          = 1
	gdefClassLigature      = 2
	gdefClassMark          = 3
	gposTypePair           = 2
	gposTypeMarkToBase     = 4
	gposTypeMarkToLigature = 5
	gposTypeMarkToMark     = 6
	gposTypeExtension      = 9
	gsubTypeSingle         = 1
	gsubTypeMultiple       = 2
	gsubTypeLigature       = 4
	gsubTypeContext        = 5
	gsubTypeChaining       = 6
	gsubTypeExtension      = 7
)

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

// kernSubtable 保存kern表Format 0有序字偶距子表切片与覆盖标志
type kernSubtable struct {
	nPairs   int
	pairs    []byte
	override bool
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
	classCount int
	marks      []gposMarkRecord
	baseAnchor [][]gposAnchor
	ligAnchors [][][]gposAnchor
}

// gposMarkLookup 封装单个GPOS附标定位查找表内的有序子表切片
type gposMarkLookup struct {
	lookupType uint16
	subtables  []gposMarkAttachSubtable
}

// gposScriptData 保存单个脚本对应的GPOS PairPos与附标定位查找表集合
type gposScriptData struct {
	pairs    []gposPairLookup
	markBase []gposMarkLookup
	markLig  []gposMarkLookup
	markMark []gposMarkLookup
}

// otLigatureRule 保存GSUB连字替换规则的后续组件及目标连字GID
type otLigatureRule struct {
	components []uint16
	ligGID     uint16
}

// otSeqLookupRecord 保存上下文替换规则引用的输入位置与目标查找表索引
type otSeqLookupRecord struct {
	seqIndex    uint16
	lookupIndex uint16
}

// otContextRule 保存GSUB上下文或链式上下文覆盖表匹配规则
type otContextRule struct {
	backtrack []otCoverage
	input     []otCoverage
	lookahead []otCoverage
	records   []otSeqLookupRecord
}

// otGSUBLookup 保存单个已解析的GSUB查找表（供直接执行及上下文规则嵌套调用）
type otGSUBLookup struct {
	lookupType uint16
	single     map[uint16]uint16
	multiple   map[uint16][]uint16
	ligatures  map[uint16][]otLigatureRule
	context    []otContextRule
}

// gsubScriptData 保存单个脚本对应的GSUB特征查找表集合
type gsubScriptData struct {
	ligatures map[uint16][]otLigatureRule
	ccmp      []uint16
	rlig      []uint16
	liga      []uint16
	calt      []uint16
	isol      map[uint16]uint16
	init      map[uint16]uint16
	medi      map[uint16]uint16
	fina      map[uint16]uint16
}

// otVorgEntry 保存VORG表单个字形的竖排原点Y坐标
type otVorgEntry struct {
	gid uint16
	y   int16
}

// sfntShaping 聚合SFNT字体全部OpenType整形、定位、替换与竖排度量解析结果
type sfntShaping struct {
	hasGDEF        bool
	glyphClassDef  otClassDef
	kernTables     []kernSubtable
	gposDefault    gposScriptData
	gposByScript   map[string]gposScriptData
	gsubLookups    []otGSUBLookup
	gsubDefault    gsubScriptData
	gsubByScript   map[string]gsubScriptData
	vertSubst      map[uint16]uint16
	numVMetrics    int
	vmtx           []byte
	hasVORG        bool
	defaultVOrigin int16
	vorgEntries    []otVorgEntry
}

// parseSFNTShaping 解析字体表中的GDEF、kern、GPOS、GSUB与vhea/vmtx/VORG数据
// 入参: tables 字体表映射, numGlyphs 字形总数
// 返回: *sfntShaping OpenType整形数据聚合结构，无相关表返回nil
func parseSFNTShaping(tables map[string][]byte, numGlyphs int) *sfntShaping {
	sh := &sfntShaping{}
	hasAny := false
	if gdef := tables["GDEF"]; len(gdef) >= 12 {
		if cd, ok := parseGDEFGlyphClassDef(gdef); ok {
			sh.hasGDEF = true
			sh.glyphClassDef = cd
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
		defData, byScript, ok := parseGPOSTable(gpos)
		if ok {
			sh.gposDefault = defData
			sh.gposByScript = byScript
			hasAny = true
		}
	}
	if gsub := tables["GSUB"]; len(gsub) >= 10 {
		lookups, vertMap, defData, byScript, ok := parseGSUBTable(gsub)
		if ok {
			sh.gsubLookups = lookups
			sh.vertSubst = vertMap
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

// parseGDEFGlyphClassDef 解析GDEF表中的GlyphClassDef分类表
// 入参: gdef GDEF表原始字节切片
// 返回: otClassDef 字形分类表结构, bool 是否解析成功
func parseGDEFGlyphClassDef(gdef []byte) (otClassDef, bool) {
	if len(gdef) < 12 {
		return otClassDef{}, false
	}
	off := int(binary.BigEndian.Uint16(gdef[4:6]))
	if off == 0 || off >= len(gdef) {
		return otClassDef{}, false
	}
	return parseClassDef(gdef[off:])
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
		nTables = int(binary.BigEndian.Uint32(kern[4:8]))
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
			if pos+8 > len(kern) {
				break
			}
			length := int(binary.BigEndian.Uint32(kern[pos : pos+4]))
			cov := binary.BigEndian.Uint16(kern[pos+4 : pos+6])
			if length < 8 || pos+length > len(kern) {
				break
			}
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
			if pos+6 > len(kern) {
				break
			}
			length := int(binary.BigEndian.Uint16(kern[pos+2 : pos+4]))
			cov := binary.BigEndian.Uint16(kern[pos+4 : pos+6])
			if length < 6 || pos+length > len(kern) {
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

// parseScriptList 解析GSUB/GPOS表的ScriptList并返回各脚本默认LangSys启用的Feature索引集合
// 入参: table GSUB或GPOS表原始字节切片
// 返回: map[string]map[uint16]bool 脚本标签到启用Feature索引集合的映射, []string 出现顺序排列的脚本标签列表
func parseScriptList(table []byte) (map[string]map[uint16]bool, []string) {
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
	res := make(map[string]map[uint16]bool, scriptCount)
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
		lsOff := 0
		if defOff != 0 {
			lsOff = sOff + defOff
		} else if langCount > 0 && sOff+4+6 <= len(table) {
			lsOff = sOff + int(binary.BigEndian.Uint16(table[sOff+8:sOff+10]))
		}
		if lsOff == 0 || lsOff+6 > len(table) {
			continue
		}
		reqFeat := binary.BigEndian.Uint16(table[lsOff+2 : lsOff+4])
		featCnt := int(binary.BigEndian.Uint16(table[lsOff+4 : lsOff+6]))
		if lsOff+6+featCnt*2 > len(table) {
			continue
		}
		allowed := make(map[uint16]bool, featCnt+1)
		if reqFeat != 0xFFFF {
			allowed[reqFeat] = true
		}
		for j := 0; j < featCnt; j++ {
			allowed[binary.BigEndian.Uint16(table[lsOff+6+j*2:])] = true
		}
		if len(allowed) > 0 {
			if _, exists := res[tag]; !exists {
				order = append(order, tag)
			}
			res[tag] = allowed
		}
	}
	return res, order
}

// selectScriptFeatureSet 按脚本优先回退顺序从ScriptList映射中挑选生效的Feature索引集合
// 入参: scripts 脚本到Feature索引集合映射, order 脚本原始顺序列表, candidates 候选脚本标签列表
// 返回: map[uint16]bool 命中的Feature索引集合, bool 是否命中
func selectScriptFeatureSet(scripts map[string]map[uint16]bool, order []string, candidates ...string) (map[uint16]bool, bool) {
	if len(scripts) == 0 {
		return nil, false
	}
	for _, tag := range candidates {
		if set, ok := scripts[tag]; ok && len(set) > 0 {
			return set, true
		}
	}
	if len(candidates) == 0 && len(order) > 0 {
		if set, ok := scripts[order[0]]; ok && len(set) > 0 {
			return set, true
		}
	}
	return nil, false
}

// collectFeatureLookupsFiltered 从GSUB或GPOS表的FeatureList按可选Feature索引白名单收集有序查找表索引
// 入参: table GSUB或GPOS表原始字节切片, allowedFeatures 允许的Feature索引白名单（nil不限）, tags 目标特征标签列表
// 返回: []uint16 升序去重后的查找表索引列表, int LookupList表内字节偏移, bool 是否收集到有效索引
func collectFeatureLookupsFiltered(table []byte, allowedFeatures map[uint16]bool, tags ...string) ([]uint16, int, bool) {
	if len(table) < 10 {
		return nil, 0, false
	}
	featureListOff := int(binary.BigEndian.Uint16(table[6:8]))
	lookupListOff := int(binary.BigEndian.Uint16(table[8:10]))
	if featureListOff == 0 || lookupListOff == 0 || featureListOff+2 > len(table) || lookupListOff+2 > len(table) {
		return nil, 0, false
	}
	want := make(map[string]bool, len(tags))
	for _, t := range tags {
		want[t] = true
	}
	featureCount := int(binary.BigEndian.Uint16(table[featureListOff : featureListOff+2]))
	if featureListOff+2+featureCount*6 > len(table) {
		return nil, 0, false
	}
	seen := make(map[uint16]bool)
	var indices []uint16
	for i := 0; i < featureCount; i++ {
		if allowedFeatures != nil && !allowedFeatures[uint16(i)] {
			continue
		}
		rec := featureListOff + 2 + i*6
		tag := string(table[rec : rec+4])
		if !want[tag] {
			continue
		}
		fOff := featureListOff + int(binary.BigEndian.Uint16(table[rec+4:rec+6]))
		if fOff+4 > len(table) {
			continue
		}
		lkCount := int(binary.BigEndian.Uint16(table[fOff+2 : fOff+4]))
		if fOff+4+lkCount*2 > len(table) {
			continue
		}
		for j := 0; j < lkCount; j++ {
			idx := binary.BigEndian.Uint16(table[fOff+4+j*2:])
			if !seen[idx] {
				seen[idx] = true
				indices = append(indices, idx)
			}
		}
	}
	sort.Slice(indices, func(i, j int) bool {
		return indices[i] < indices[j]
	})
	return indices, lookupListOff, len(indices) > 0
}

// readLookupSubtables 读取LookupList中指定索引的LookupType及解封装Extension后的全部子表切片
// 入参: table GSUB或GPOS表原始字节切片, lookupListOff LookupList表内字节偏移, idx 查找表索引, extType 扩展查找表类型编号
// 返回: uint16 解析后的实际LookupType, [][]byte 全部子表字节切片列表
func readLookupSubtables(table []byte, lookupListOff int, idx uint16, extType uint16) (uint16, [][]byte) {
	if lookupListOff+2 > len(table) {
		return 0, nil
	}
	lookupCount := int(binary.BigEndian.Uint16(table[lookupListOff : lookupListOff+2]))
	if int(idx) >= lookupCount || lookupListOff+2+(int(idx)+1)*2 > len(table) {
		return 0, nil
	}
	lOff := lookupListOff + int(binary.BigEndian.Uint16(table[lookupListOff+2+int(idx)*2:]))
	if lOff+6 > len(table) {
		return 0, nil
	}
	lType := binary.BigEndian.Uint16(table[lOff : lOff+2])
	subCount := int(binary.BigEndian.Uint16(table[lOff+4 : lOff+6]))
	if lOff+6+subCount*2 > len(table) {
		return 0, nil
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
	return resolvedType, out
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

// parseGPOSScriptData 按指定Feature白名单解析单脚本GPOS PairPos与附标定位查找表集合
// 入参: gpos GPOS表原始字节切片, allowedFeatures 允许的Feature索引白名单
// 返回: gposScriptData 单脚本GPOS查找表集合
func parseGPOSScriptData(gpos []byte, allowedFeatures map[uint16]bool) gposScriptData {
	var data gposScriptData
	if kernIdx, llOff, ok := collectFeatureLookupsFiltered(gpos, allowedFeatures, "kern"); ok {
		for _, idx := range kernIdx {
			lType, subs := readLookupSubtables(gpos, llOff, idx, gposTypeExtension)
			if lType != gposTypePair {
				continue
			}
			lk := gposPairLookup{subtables: make([]gposPairSubtable, 0, len(subs))}
			for _, sub := range subs {
				if ps, pok := parseGPOSPairSubtable(sub); pok {
					lk.subtables = append(lk.subtables, ps)
				}
			}
			if len(lk.subtables) > 0 {
				data.pairs = append(data.pairs, lk)
			}
		}
	}
	if markIdx, llOff, ok := collectFeatureLookupsFiltered(gpos, allowedFeatures, "mark", "mkmk"); ok {
		for _, idx := range markIdx {
			lType, subs := readLookupSubtables(gpos, llOff, idx, gposTypeExtension)
			if lType != gposTypeMarkToBase && lType != gposTypeMarkToLigature && lType != gposTypeMarkToMark {
				continue
			}
			lk := gposMarkLookup{lookupType: lType, subtables: make([]gposMarkAttachSubtable, 0, len(subs))}
			for _, sub := range subs {
				if ms, mok := parseGPOSMarkAttachSubtable(sub, lType); mok {
					lk.subtables = append(lk.subtables, ms)
				}
			}
			if len(lk.subtables) == 0 {
				continue
			}
			switch lType {
			case gposTypeMarkToBase:
				data.markBase = append(data.markBase, lk)
			case gposTypeMarkToLigature:
				data.markLig = append(data.markLig, lk)
			case gposTypeMarkToMark:
				data.markMark = append(data.markMark, lk)
			}
		}
	}
	return data
}

// parseGPOSTable 按ScriptList/LangSys解析GPOS默认及分脚本PairPos与附标定位表
// 入参: gpos GPOS表原始字节切片
// 返回: gposScriptData 默认脚本GPOS数据, map[string]gposScriptData 按脚本标签索引的GPOS数据映射, bool 是否解析出有效定位数据
func parseGPOSTable(gpos []byte) (gposScriptData, map[string]gposScriptData, bool) {
	scripts, order := parseScriptList(gpos)
	if len(scripts) == 0 {
		def := parseGPOSScriptData(gpos, nil)
		return def, nil, !def.empty()
	}
	byScript := make(map[string]gposScriptData, len(scripts))
	hasAny := false
	for _, tag := range order {
		sd := parseGPOSScriptData(gpos, scripts[tag])
		if !sd.empty() {
			byScript[tag] = sd
			hasAny = true
		}
	}
	var def gposScriptData
	if set, ok := selectScriptFeatureSet(scripts, order, "DFLT", "dflt", "latn"); ok {
		def = parseGPOSScriptData(gpos, set)
	}
	if def.empty() && len(order) > 0 {
		for _, tag := range order {
			if sd, ok := byScript[tag]; ok && !sd.empty() {
				def = sd
				break
			}
		}
	}
	if !def.empty() {
		hasAny = true
	}
	return def, byScript, hasAny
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
			if compCount <= 0 || 2+compCount*classCount*2 > len(ligAttach) {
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
			classCount: classCount,
			marks:      marks,
			ligAnchors: ligAnchors,
		}, true
	}
	if 2+baseCount*classCount*2 > len(baseArr) {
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
		classCount: classCount,
		marks:      marks,
		baseAnchor: baseAnchors,
	}, true
}

// parseAllGSUBLookups 解析GSUB LookupList中的全部查找表以支持直接和上下文嵌套替换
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
		lType, subs := readLookupSubtables(gsub, llOff, uint16(idx), gsubTypeExtension)
		lk := otGSUBLookup{lookupType: lType}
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
				lk.context = append(lk.context, parseGSUBContextSubst(sub)...)
			}
		case gsubTypeChaining:
			for _, sub := range subs {
				lk.context = append(lk.context, parseGSUBChainingContextSubst(sub)...)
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

// parseGSUBScriptData 按指定Feature白名单提取单脚本GSUB特征查找表与映射
// 入参: gsub GSUB表原始字节切片, lookups 全部GSUB查找表切片, allowedFeatures 允许的Feature索引白名单
// 返回: gsubScriptData 单脚本GSUB特征数据
func parseGSUBScriptData(gsub []byte, lookups []otGSUBLookup, allowedFeatures map[uint16]bool) gsubScriptData {
	var sd gsubScriptData
	if idxs, _, ok := collectFeatureLookupsFiltered(gsub, allowedFeatures, "ccmp"); ok {
		sd.ccmp = idxs
	}
	if idxs, _, ok := collectFeatureLookupsFiltered(gsub, allowedFeatures, "rlig"); ok {
		sd.rlig = idxs
	}
	if idxs, _, ok := collectFeatureLookupsFiltered(gsub, allowedFeatures, "liga"); ok {
		sd.liga = idxs
	}
	if idxs, _, ok := collectFeatureLookupsFiltered(gsub, allowedFeatures, "calt"); ok {
		sd.calt = idxs
	}
	if idxs, _, ok := collectFeatureLookupsFiltered(gsub, allowedFeatures, "isol"); ok {
		sd.isol = collectSingleMapFromLookups(lookups, idxs)
	}
	if idxs, _, ok := collectFeatureLookupsFiltered(gsub, allowedFeatures, "init"); ok {
		sd.init = collectSingleMapFromLookups(lookups, idxs)
	}
	if idxs, _, ok := collectFeatureLookupsFiltered(gsub, allowedFeatures, "medi"); ok {
		sd.medi = collectSingleMapFromLookups(lookups, idxs)
	}
	if idxs, _, ok := collectFeatureLookupsFiltered(gsub, allowedFeatures, "fina"); ok {
		sd.fina = collectSingleMapFromLookups(lookups, idxs)
	}
	if idxs, _, ok := collectFeatureLookupsFiltered(gsub, allowedFeatures, "rlig", "liga"); ok {
		sd.ligatures = collectLigaturesFromLookups(lookups, idxs)
	}
	return sd
}

// parseGSUBTable 解析GSUB表中的vert/vrt2(vrt2优先覆盖vert)以及按脚本筛选的ccmp/rlig/liga/calt/isol/init/medi/fina特征
// 入参: gsub GSUB表原始字节切片
// 返回: []otGSUBLookup 全部查找表列表, map[uint16]uint16 竖排字形替换映射, gsubScriptData 默认脚本GSUB数据, map[string]gsubScriptData 分脚本GSUB数据映射, bool 是否解析出有效替换数据
func parseGSUBTable(gsub []byte) ([]otGSUBLookup, map[uint16]uint16, gsubScriptData, map[string]gsubScriptData, bool) {
	lookups := parseAllGSUBLookups(gsub)
	if len(lookups) == 0 {
		return nil, nil, gsubScriptData{}, nil, false
	}
	scripts, order := parseScriptList(gsub)
	vertAllowed, _ := selectScriptFeatureSet(scripts, order, "hani", "kana", "DFLT", "dflt", "latn")
	vertMap := make(map[uint16]uint16)
	applyVert := func(allowed map[uint16]bool, tag string, overwrite bool) {
		idxs, _, ok := collectFeatureLookupsFiltered(gsub, allowed, tag)
		if !ok {
			return
		}
		for _, idx := range idxs {
			if int(idx) >= len(lookups) || lookups[idx].lookupType != gsubTypeSingle {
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
	applyVert(vertAllowed, "vert", false)
	applyVert(vertAllowed, "vrt2", true)
	if len(vertMap) == 0 && vertAllowed != nil {
		applyVert(nil, "vert", false)
		applyVert(nil, "vrt2", true)
	}
	if len(vertMap) == 0 {
		vertMap = nil
	}
	if len(scripts) == 0 {
		def := parseGSUBScriptData(gsub, lookups, nil)
		return lookups, vertMap, def, nil, len(vertMap) > 0 || !def.empty()
	}
	byScript := make(map[string]gsubScriptData, len(scripts))
	hasAny := len(vertMap) > 0
	for _, tag := range order {
		sd := parseGSUBScriptData(gsub, lookups, scripts[tag])
		if !sd.empty() {
			byScript[tag] = sd
			hasAny = true
		}
	}
	var def gsubScriptData
	if set, ok := selectScriptFeatureSet(scripts, order, "DFLT", "dflt", "latn"); ok {
		def = parseGSUBScriptData(gsub, lookups, set)
	}
	if def.empty() {
		for _, tag := range order {
			if sd, ok := byScript[tag]; ok && !sd.empty() {
				def = sd
				break
			}
		}
	}
	if !def.empty() {
		hasAny = true
	}
	return lookups, vertMap, def, byScript, hasAny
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

// parseGSUBContextSubst 解析GSUB ContextSubst Format 3覆盖表上下文替换规则
// 入参: sub ContextSubst子表原始字节切片
// 返回: []otContextRule 解析后的上下文替换规则列表
func parseGSUBContextSubst(sub []byte) []otContextRule {
	if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 3 {
		return nil
	}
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
	recBase := 6 + inCnt*2
	recs := make([]otSeqLookupRecord, recCnt)
	for i := 0; i < recCnt; i++ {
		recs[i] = otSeqLookupRecord{
			seqIndex:    binary.BigEndian.Uint16(sub[recBase+i*4:]),
			lookupIndex: binary.BigEndian.Uint16(sub[recBase+i*4+2:]),
		}
	}
	return []otContextRule{{input: inputs, records: recs}}
}

// parseGSUBChainingContextSubst 解析GSUB ChainingContextSubst Format 3链式上下文替换规则
// 入参: sub ChainingContextSubst子表原始字节切片
// 返回: []otContextRule 解析后的链式上下文替换规则列表
func parseGSUBChainingContextSubst(sub []byte) []otContextRule {
	if len(sub) < 10 || binary.BigEndian.Uint16(sub[0:2]) != 3 {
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
	if recCnt <= 0 || pos+recCnt*4 > len(sub) {
		return nil
	}
	recs := make([]otSeqLookupRecord, recCnt)
	for i := 0; i < recCnt; i++ {
		recs[i] = otSeqLookupRecord{
			seqIndex:    binary.BigEndian.Uint16(sub[pos+i*4:]),
			lookupIndex: binary.BigEndian.Uint16(sub[pos+i*4+2:]),
		}
	}
	return []otContextRule{{backtrack: bt, input: in, lookahead: la, records: recs}}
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
	return len(g.pairs) == 0 && len(g.markBase) == 0 && len(g.markLig) == 0 && len(g.markMark) == 0
}

// empty 判断脚本GSUB查找表集合是否为空
// 返回: bool 是否无任何GSUB查找表或映射
func (g gsubScriptData) empty() bool {
	return len(g.ligatures) == 0 && len(g.ccmp) == 0 && len(g.rlig) == 0 && len(g.liga) == 0 && len(g.calt) == 0 && len(g.isol) == 0 && len(g.init) == 0 && len(g.medi) == 0 && len(g.fina) == 0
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

// lookup 在单个GPOS PairPos子表中查询指定字偶的8分量定位调整值（设计单位）
// 入参: leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: gposPairDelta 8分量设计单位定位调整值, bool 是否命中
func (p *gposPairSubtable) lookup(leftGID, rightGID uint16) (gposPairDelta, bool) {
	switch p.format {
	case 1:
		covIdx, ok := p.f1.cov.lookup(leftGID)
		if !ok || covIdx >= len(p.f1.pairSetOffs) {
			return gposPairDelta{}, false
		}
		psOff := int(p.f1.pairSetOffs[covIdx])
		if psOff+2 > len(p.f1.raw) {
			return gposPairDelta{}, false
		}
		ps := p.f1.raw[psOff:]
		cnt := int(binary.BigEndian.Uint16(ps[0:2]))
		recSize := 2 + p.f1.vr1Size + p.f1.vr2Size
		if 2+cnt*recSize > len(ps) {
			return gposPairDelta{}, false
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
				}, true
			}
		}
	case 2:
		if _, ok := p.f2.cov.lookup(leftGID); !ok {
			return gposPairDelta{}, false
		}
		c1 := int(p.f2.classDef1.lookup(leftGID))
		c2 := int(p.f2.classDef2.lookup(rightGID))
		if c1 >= p.f2.class1Count || c2 >= p.f2.class2Count {
			return gposPairDelta{}, false
		}
		recSize := p.f2.vr1Size + p.f2.vr2Size
		off := (c1*p.f2.class2Count + c2) * recSize
		if off+recSize > len(p.f2.records) {
			return gposPairDelta{}, false
		}
		vr1 := p.f2.records[off : off+p.f2.vr1Size]
		vr2 := p.f2.records[off+p.f2.vr1Size : off+recSize]
		xp1, yp1, xa1, ya1 := readValueRecordFields(vr1, p.f2.valueFormat1)
		xp2, yp2, xa2, ya2 := readValueRecordFields(vr2, p.f2.valueFormat2)
		return gposPairDelta{
			xPlacement1: xp1, yPlacement1: yp1, xAdvance1: xa1, yAdvance1: ya1,
			xPlacement2: xp2, yPlacement2: yp2, xAdvance2: xa2, yAdvance2: ya2,
		}, true
	}
	return gposPairDelta{}, false
}

// lookup 按OpenType首命中停止规则在单个PairPos查找表内查找字偶调整值
// 入参: leftGID 左侧字形编号, rightGID 右侧字形编号
// 返回: gposPairDelta 8分量设计单位定位调整值, bool 是否命中
func (l *gposPairLookup) lookup(leftGID, rightGID uint16) (gposPairDelta, bool) {
	for i := range l.subtables {
		if d, ok := l.subtables[i].lookup(leftGID, rightGID); ok {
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

// gposForScript 按脚本名查找对应的GPOS数据（缺失时按DFLT/默认回退）
// 入参: script OpenType脚本标签
// 返回: *gposScriptData 对应脚本的GPOS查找表集合，无数据返回nil
func (s *sfntShaping) gposForScript(script string) *gposScriptData {
	if s == nil {
		return nil
	}
	if script != "" && len(s.gposByScript) > 0 {
		if sd, ok := s.gposByScript[script]; ok && !sd.empty() {
			return &sd
		}
		if sd, ok := s.gposByScript["DFLT"]; ok && !sd.empty() {
			return &sd
		}
		if sd, ok := s.gposByScript["dflt"]; ok && !sd.empty() {
			return &sd
		}
	}
	if !s.gposDefault.empty() {
		return &s.gposDefault
	}
	return nil
}

// gsubForScript 按脚本名查找对应的GSUB数据（缺失时按DFLT/默认回退）
// 入参: script OpenType脚本标签
// 返回: *gsubScriptData 对应脚本的GSUB特征数据，无数据返回nil
func (s *sfntShaping) gsubForScript(script string) *gsubScriptData {
	if s == nil {
		return nil
	}
	if script != "" && len(s.gsubByScript) > 0 {
		if sd, ok := s.gsubByScript[script]; ok && !sd.empty() {
			return &sd
		}
		if sd, ok := s.gsubByScript["DFLT"]; ok && !sd.empty() {
			return &sd
		}
		if sd, ok := s.gsubByScript["dflt"]; ok && !sd.empty() {
			return &sd
		}
	}
	if !s.gsubDefault.empty() {
		return &s.gsubDefault
	}
	return nil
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

// isMarkGlyph 按GDEF GlyphClassDef判断字形是否属于组合附标类
// 入参: gid 字形编号
// 返回: bool 是否为组合附标字形
func (s *sfntShaping) isMarkGlyph(gid uint16) bool {
	if s == nil || !s.hasGDEF {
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

// verticalGlyph 查询GSUB vrt2/vert竖排字形替换结果
// 入参: gid 原始字形编号
// 返回: uint16 竖排替换字形编号, bool 是否存在替换
func (s *sfntShaping) verticalGlyph(gid uint16) (uint16, bool) {
	if s == nil || len(s.vertSubst) == 0 {
		return 0, false
	}
	vg, ok := s.vertSubst[gid]
	return vg, ok
}

// arabicFormGlyph 查询指定阿拉伯语呈现形式特征(isol/init/medi/fina)的GSUB单替换字形
// 入参: gid 原始字形编号, form 呈现形式特征名（isol/init/medi/fina）
// 返回: uint16 替换字形编号, bool 是否存在替换
func (s *sfntShaping) arabicFormGlyph(gid uint16, form string) (uint16, bool) {
	sd := s.gsubForScript("arab")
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
	if sd, ok := s.gsubByScript["arab"]; ok {
		return len(sd.isol) > 0 || len(sd.init) > 0 || len(sd.medi) > 0 || len(sd.fina) > 0 || len(sd.rlig) > 0 || len(sd.calt) > 0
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

// applyLookupAt 在字形切片指定位置应用单个GSUB查找表并返回新切片与推进步长
// 入参: gids 当前字形编号序列, pos 应用起始下标, lkIdx GSUB查找表索引, depth 嵌套递归深度
// 返回: []uint16 替换后的字形序列, int 位置推进步长, bool 是否发生替换
func (s *sfntShaping) applyLookupAt(gids []uint16, pos int, lkIdx uint16, depth int) ([]uint16, int, bool) {
	if depth > 8 || int(lkIdx) >= len(s.gsubLookups) || pos < 0 || pos >= len(gids) {
		return gids, 1, false
	}
	lk := s.gsubLookups[lkIdx]
	switch lk.lookupType {
	case gsubTypeSingle:
		if repl, ok := lk.single[gids[pos]]; ok {
			gids[pos] = repl
			return gids, 1, true
		}
	case gsubTypeMultiple:
		if seq, ok := lk.multiple[gids[pos]]; ok && len(seq) > 0 {
			out := make([]uint16, 0, len(gids)-1+len(seq))
			out = append(out, gids[:pos]...)
			out = append(out, seq...)
			out = append(out, gids[pos+1:]...)
			return out, len(seq), true
		}
	case gsubTypeLigature:
		rules := lk.ligatures[gids[pos]]
		for _, r := range rules {
			need := 1 + len(r.components)
			if pos+need > len(gids) {
				continue
			}
			ok := true
			for j, comp := range r.components {
				if gids[pos+1+j] != comp {
					ok = false
					break
				}
			}
			if ok {
				out := make([]uint16, 0, len(gids)-need+1)
				out = append(out, gids[:pos]...)
				out = append(out, r.ligGID)
				out = append(out, gids[pos+need:]...)
				return out, 1, true
			}
		}
	case gsubTypeContext, gsubTypeChaining:
		for _, rule := range lk.context {
			if len(rule.input) == 0 || pos+len(rule.input) > len(gids) {
				continue
			}
			if pos < len(rule.backtrack) || pos+len(rule.input)+len(rule.lookahead) > len(gids) {
				continue
			}
			matched := true
			for j, cov := range rule.backtrack {
				if _, ok := cov.lookup(gids[pos-1-j]); !ok {
					matched = false
					break
				}
			}
			if !matched {
				continue
			}
			for j, cov := range rule.input {
				if _, ok := cov.lookup(gids[pos+j]); !ok {
					matched = false
					break
				}
			}
			if !matched {
				continue
			}
			for j, cov := range rule.lookahead {
				if _, ok := cov.lookup(gids[pos+len(rule.input)+j]); !ok {
					matched = false
					break
				}
			}
			if !matched {
				continue
			}
			cur := gids
			applied := false
			for _, rec := range rule.records {
				targetPos := pos + int(rec.seqIndex)
				if targetPos < len(cur) {
					var ok bool
					cur, _, ok = s.applyLookupAt(cur, targetPos, rec.lookupIndex, depth+1)
					if ok {
						applied = true
					}
				}
			}
			if applied {
				return cur, len(rule.input), true
			}
		}
	}
	return gids, 1, false
}

// applyScriptFeatures 按指定脚本顺序执行ccmp/rlig/liga/calt等GSUB查找表
// 入参: script OpenType脚本标签, gids 输入字形编号序列, featureTags 特征标签列表
// 返回: []uint16 替换后的字形编号序列
func (s *sfntShaping) applyScriptFeatures(script string, gids []uint16, featureTags ...string) []uint16 {
	if s == nil || len(gids) == 0 || len(s.gsubLookups) == 0 {
		return gids
	}
	sd := s.gsubForScript(script)
	if sd == nil {
		return gids
	}
	seen := make(map[uint16]bool)
	var idxs []uint16
	add := func(list []uint16) {
		for _, idx := range list {
			if !seen[idx] {
				seen[idx] = true
				idxs = append(idxs, idx)
			}
		}
	}
	for _, tag := range featureTags {
		switch tag {
		case "ccmp":
			add(sd.ccmp)
		case "rlig":
			add(sd.rlig)
		case "liga":
			add(sd.liga)
		case "calt":
			add(sd.calt)
		}
	}
	if len(idxs) == 0 {
		return gids
	}
	sort.Slice(idxs, func(i, j int) bool {
		return idxs[i] < idxs[j]
	})
	cur := make([]uint16, len(gids))
	copy(cur, gids)
	for _, idx := range idxs {
		for pos := 0; pos < len(cur); {
			next, step, _ := s.applyLookupAt(cur, pos, idx, 0)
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
