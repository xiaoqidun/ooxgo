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

import "encoding/binary"

// OpenType MATH表部件标志位常量
const mathGlyphPartExtender = 0x0001

// MathConstants 保存OpenType MATH表MathConstants子表的全部数学排版常量（设计单位或百分比）
type MathConstants struct {
	ScriptPercentScaleDown                   int16
	ScriptScriptPercentScaleDown             int16
	DelimitedSubFormulaMinHeight             uint16
	DisplayOperatorMinHeight                 uint16
	MathLeading                              int16
	AxisHeight                               int16
	AccentBaseHeight                         int16
	FlattenedAccentBaseHeight                int16
	SubscriptShiftDown                       int16
	SubscriptTopMax                          int16
	SubscriptBaselineDropMin                 int16
	SuperscriptShiftUp                       int16
	SuperscriptShiftUpCramped                int16
	SuperscriptBottomMin                     int16
	SuperscriptBaselineDropMax               int16
	SubSuperscriptGapMin                     int16
	SuperscriptBottomMaxWithSubscript        int16
	SpaceAfterScript                         int16
	UpperLimitGapMin                         int16
	UpperLimitBaselineRiseMin                int16
	LowerLimitGapMin                         int16
	LowerLimitBaselineDropMin                int16
	StackTopShiftUp                          int16
	StackTopDisplayStyleShiftUp              int16
	StackBottomShiftDown                     int16
	StackBottomDisplayStyleShiftDown         int16
	StackGapMin                              int16
	StackDisplayStyleGapMin                  int16
	StretchStackTopShiftUp                   int16
	StretchStackBottomShiftDown              int16
	StretchStackGapAboveMin                  int16
	StretchStackGapBelowMin                  int16
	FractionNumeratorShiftUp                 int16
	FractionNumeratorDisplayStyleShiftUp     int16
	FractionDenominatorShiftDown             int16
	FractionDenominatorDisplayStyleShiftDown int16
	FractionNumeratorGapMin                  int16
	FractionNumDisplayStyleGapMin            int16
	FractionRuleThickness                    int16
	FractionDenominatorGapMin                int16
	FractionDenomDisplayStyleGapMin          int16
	SkewedFractionHorizontalGap              int16
	SkewedFractionVerticalGap                int16
	OverbarVerticalGap                       int16
	OverbarRuleThickness                     int16
	OverbarExtraAscender                     int16
	UnderbarVerticalGap                      int16
	UnderbarRuleThickness                    int16
	UnderbarExtraDescender                   int16
	RadicalVerticalGap                       int16
	RadicalDisplayStyleVerticalGap           int16
	RadicalRuleThickness                     int16
	RadicalExtraAscender                     int16
	RadicalKernBeforeDegree                  int16
	RadicalKernAfterDegree                   int16
	RadicalDegreeBottomRaisePercent          int16
}

// MathGlyphVariant 描述OpenType MATH表单个离散可拉伸尺寸变体字形
type MathGlyphVariant struct {
	VariantGlyph       uint16
	AdvanceMeasurement uint16
}

// MathGlyphPart 描述OpenType MATH表GlyphAssembly中的单个可组装字形部件
type MathGlyphPart struct {
	GlyphID              uint16
	StartConnectorLength uint16
	EndConnectorLength   uint16
	FullAdvance          uint16
	PartFlags            uint16
}

// MathGlyphAssembly 描述OpenType MATH表通过部件拼接构造任意尺寸符号的组装配方
type MathGlyphAssembly struct {
	ItalicsCorrection int16
	Parts             []MathGlyphPart
}

// MathGlyphConstruction 描述单个数学基字形的离散变体列表及可选组装配方
type MathGlyphConstruction struct {
	Assembly *MathGlyphAssembly
	Variants []MathGlyphVariant
}

// MathVariants 保存OpenType MATH表MathVariants子表的垂直与水平可拉伸字形构造表
type MathVariants struct {
	MinConnectorOverlap uint16
	vertCov             otCoverage
	horizCov            otCoverage
	vertConstructions   []MathGlyphConstruction
	horizConstructions  []MathGlyphConstruction
}

// sfntMath 聚合解析后的OpenType MATH表常量、字形斜体校正、顶部重音附着点与可拉伸变体表
type sfntMath struct {
	constants          *MathConstants
	italicsCov         otCoverage
	italicsCorrections []int16
	topAccentCov       otCoverage
	topAccentAttach    []int16
	variants           *MathVariants
}

// parseSFNTMath 解析OpenType MATH表头及MathConstants/MathGlyphInfo/MathVariants子表
// 入参: data MATH表原始字节切片
// 返回: *sfntMath 解析后的MATH表聚合结构，格式无效返回nil
func parseSFNTMath(data []byte) *sfntMath {
	if len(data) < 10 {
		return nil
	}
	major := binary.BigEndian.Uint16(data[0:2])
	minor := binary.BigEndian.Uint16(data[2:4])
	if major != 1 || minor != 0 {
		return nil
	}
	constOff := int(binary.BigEndian.Uint16(data[4:6]))
	glyphInfoOff := int(binary.BigEndian.Uint16(data[6:8]))
	variantsOff := int(binary.BigEndian.Uint16(data[8:10]))
	m := &sfntMath{}
	hasAny := false
	if constOff > 0 && constOff+214 <= len(data) {
		m.constants = parseMathConstants(data[constOff:])
		hasAny = true
	}
	if glyphInfoOff > 0 && glyphInfoOff+8 <= len(data) {
		if parseMathGlyphInfo(data[glyphInfoOff:], m) {
			hasAny = true
		}
	}
	if variantsOff > 0 && variantsOff+10 <= len(data) {
		if mv := parseMathVariants(data[variantsOff:]); mv != nil {
			m.variants = mv
			hasAny = true
		}
	}
	if !hasAny {
		return nil
	}
	return m
}

// parseMathConstants 解析214字节标准OpenType MathConstants子表
// 入参: data MathConstants子表字节切片（长度不少于214）
// 返回: *MathConstants 解析后的数学排版常量指针
func parseMathConstants(data []byte) *MathConstants {
	valAt := func(off int) int16 {
		return int16(binary.BigEndian.Uint16(data[off : off+2]))
	}
	return &MathConstants{
		ScriptPercentScaleDown:                   valAt(0),
		ScriptScriptPercentScaleDown:             valAt(2),
		DelimitedSubFormulaMinHeight:             binary.BigEndian.Uint16(data[4:6]),
		DisplayOperatorMinHeight:                 binary.BigEndian.Uint16(data[6:8]),
		MathLeading:                              valAt(8),
		AxisHeight:                               valAt(12),
		AccentBaseHeight:                         valAt(16),
		FlattenedAccentBaseHeight:                valAt(20),
		SubscriptShiftDown:                       valAt(24),
		SubscriptTopMax:                          valAt(28),
		SubscriptBaselineDropMin:                 valAt(32),
		SuperscriptShiftUp:                       valAt(36),
		SuperscriptShiftUpCramped:                valAt(40),
		SuperscriptBottomMin:                     valAt(44),
		SuperscriptBaselineDropMax:               valAt(48),
		SubSuperscriptGapMin:                     valAt(52),
		SuperscriptBottomMaxWithSubscript:        valAt(56),
		SpaceAfterScript:                         valAt(60),
		UpperLimitGapMin:                         valAt(64),
		UpperLimitBaselineRiseMin:                valAt(68),
		LowerLimitGapMin:                         valAt(72),
		LowerLimitBaselineDropMin:                valAt(76),
		StackTopShiftUp:                          valAt(80),
		StackTopDisplayStyleShiftUp:              valAt(84),
		StackBottomShiftDown:                     valAt(88),
		StackBottomDisplayStyleShiftDown:         valAt(92),
		StackGapMin:                              valAt(96),
		StackDisplayStyleGapMin:                  valAt(100),
		StretchStackTopShiftUp:                   valAt(104),
		StretchStackBottomShiftDown:              valAt(108),
		StretchStackGapAboveMin:                  valAt(112),
		StretchStackGapBelowMin:                  valAt(116),
		FractionNumeratorShiftUp:                 valAt(120),
		FractionNumeratorDisplayStyleShiftUp:     valAt(124),
		FractionDenominatorShiftDown:             valAt(128),
		FractionDenominatorDisplayStyleShiftDown: valAt(132),
		FractionNumeratorGapMin:                  valAt(136),
		FractionNumDisplayStyleGapMin:            valAt(140),
		FractionRuleThickness:                    valAt(144),
		FractionDenominatorGapMin:                valAt(148),
		FractionDenomDisplayStyleGapMin:          valAt(152),
		SkewedFractionHorizontalGap:              valAt(156),
		SkewedFractionVerticalGap:                valAt(160),
		OverbarVerticalGap:                       valAt(164),
		OverbarRuleThickness:                     valAt(168),
		OverbarExtraAscender:                     valAt(172),
		UnderbarVerticalGap:                      valAt(176),
		UnderbarRuleThickness:                    valAt(180),
		UnderbarExtraDescender:                   valAt(184),
		RadicalVerticalGap:                       valAt(188),
		RadicalDisplayStyleVerticalGap:           valAt(192),
		RadicalRuleThickness:                     valAt(196),
		RadicalExtraAscender:                     valAt(200),
		RadicalKernBeforeDegree:                  valAt(204),
		RadicalKernAfterDegree:                   valAt(208),
		RadicalDegreeBottomRaisePercent:          valAt(212),
	}
}

// parseMathValueRecordTable 解析Coverage+count+MathValueRecord[]格式的斜体校正或顶部重音表
// 入参: data 子表字节切片
// 返回: otCoverage 覆盖表, []int16 值切片, bool 是否解析成功
func parseMathValueRecordTable(data []byte) (otCoverage, []int16, bool) {
	if len(data) < 4 {
		return otCoverage{}, nil, false
	}
	covOff := int(binary.BigEndian.Uint16(data[0:2]))
	count := int(binary.BigEndian.Uint16(data[2:4]))
	if covOff == 0 || covOff >= len(data) || count <= 0 || 4+count*4 > len(data) {
		return otCoverage{}, nil, false
	}
	cov, ok := parseCoverage(data[covOff:])
	if !ok {
		return otCoverage{}, nil, false
	}
	vals := make([]int16, count)
	for i := 0; i < count; i++ {
		vals[i] = int16(binary.BigEndian.Uint16(data[4+i*4 : 6+i*4]))
	}
	return cov, vals, true
}

// parseMathGlyphInfo 解析MathGlyphInfo子表中的斜体校正与顶部重音附着点
// 入参: data MathGlyphInfo子表字节切片, dst 目标sfntMath结构指针
// 返回: bool 是否解析出任意有效数据
func parseMathGlyphInfo(data []byte, dst *sfntMath) bool {
	if len(data) < 8 {
		return false
	}
	italOff := int(binary.BigEndian.Uint16(data[0:2]))
	accentOff := int(binary.BigEndian.Uint16(data[2:4]))
	hasAny := false
	if italOff > 0 && italOff < len(data) {
		if cov, vals, ok := parseMathValueRecordTable(data[italOff:]); ok {
			dst.italicsCov = cov
			dst.italicsCorrections = vals
			hasAny = true
		}
	}
	if accentOff > 0 && accentOff < len(data) {
		if cov, vals, ok := parseMathValueRecordTable(data[accentOff:]); ok {
			dst.topAccentCov = cov
			dst.topAccentAttach = vals
			hasAny = true
		}
	}
	return hasAny
}

// parseMathGlyphConstruction 解析单个MathGlyphConstruction的离散变体与可选GlyphAssembly部件表
// 入参: data MathVariants子表完整字节切片, cOff 当前构造子表偏移, asmCache 已解析GlyphAssembly共享缓存, allocBytes 累计解析字节计数器, maxAllocBytes 内存放大预算上限
// 返回: MathGlyphConstruction 解析结果, bool 是否在内存预算内
func parseMathGlyphConstruction(data []byte, cOff int, asmCache map[int]*MathGlyphAssembly, allocBytes *uint64, maxAllocBytes uint64) (MathGlyphConstruction, bool) {
	var c MathGlyphConstruction
	if cOff < 0 || cOff+4 > len(data) {
		return c, true
	}
	sub := data[cOff:]
	asmOff := int(binary.BigEndian.Uint16(sub[0:2]))
	varCount := int(binary.BigEndian.Uint16(sub[2:4]))
	if varCount > 0 && 4+varCount*4 <= len(sub) {
		need := uint64(varCount) * 4
		if *allocBytes+need > maxAllocBytes {
			return MathGlyphConstruction{}, false
		}
		*allocBytes += need
		vars := make([]MathGlyphVariant, varCount)
		for i := 0; i < varCount; i++ {
			off := 4 + i*4
			vars[i] = MathGlyphVariant{
				VariantGlyph:       binary.BigEndian.Uint16(sub[off : off+2]),
				AdvanceMeasurement: binary.BigEndian.Uint16(sub[off+2 : off+4]),
			}
		}
		c.Variants = vars
	}
	if asmOff > 0 && asmOff+6 <= len(sub) {
		absAsmOff := cOff + asmOff
		if cachedAsm, ok := asmCache[absAsmOff]; ok {
			c.Assembly = cachedAsm
		} else {
			asm := data[absAsmOff:]
			italCorr := int16(binary.BigEndian.Uint16(asm[0:2]))
			partCount := int(binary.BigEndian.Uint16(asm[4:6]))
			if partCount > 0 && 6+partCount*10 <= len(asm) {
				need := uint64(partCount) * 10
				if *allocBytes+need > maxAllocBytes {
					return MathGlyphConstruction{}, false
				}
				*allocBytes += need
				parts := make([]MathGlyphPart, partCount)
				for i := 0; i < partCount; i++ {
					off := 6 + i*10
					parts[i] = MathGlyphPart{
						GlyphID:              binary.BigEndian.Uint16(asm[off : off+2]),
						StartConnectorLength: binary.BigEndian.Uint16(asm[off+2 : off+4]),
						EndConnectorLength:   binary.BigEndian.Uint16(asm[off+4 : off+6]),
						FullAdvance:          binary.BigEndian.Uint16(asm[off+6 : off+8]),
						PartFlags:            binary.BigEndian.Uint16(asm[off+8 : off+10]),
					}
				}
				a := &MathGlyphAssembly{ItalicsCorrection: italCorr, Parts: parts}
				asmCache[absAsmOff] = a
				c.Assembly = a
			} else {
				asmCache[absAsmOff] = nil
			}
		}
	}
	return c, true
}

// parseMathVariants 解析OpenType MathVariants子表的垂直与水平可拉伸字形构造表
// 入参: data MathVariants子表字节切片
// 返回: *MathVariants 解析后的可拉伸变体表，无有效内容返回nil
func parseMathVariants(data []byte) *MathVariants {
	if len(data) < 10 {
		return nil
	}
	minOverlap := binary.BigEndian.Uint16(data[0:2])
	vertCovOff := int(binary.BigEndian.Uint16(data[2:4]))
	horizCovOff := int(binary.BigEndian.Uint16(data[4:6]))
	vertCount := int(binary.BigEndian.Uint16(data[6:8]))
	horizCount := int(binary.BigEndian.Uint16(data[8:10]))
	if 10+(vertCount+horizCount)*2 > len(data) {
		return nil
	}
	mv := &MathVariants{MinConnectorOverlap: minOverlap}
	constrCache := make(map[int]MathGlyphConstruction)
	asmCache := make(map[int]*MathGlyphAssembly)
	var allocBytes uint64
	maxAllocBytes := uint64(len(data)) * 2
	resolveConstr := func(cOff int) (MathGlyphConstruction, bool) {
		if cOff <= 0 || cOff >= len(data) {
			return MathGlyphConstruction{}, true
		}
		if cached, ok := constrCache[cOff]; ok {
			return cached, true
		}
		c, ok := parseMathGlyphConstruction(data, cOff, asmCache, &allocBytes, maxAllocBytes)
		if !ok {
			return MathGlyphConstruction{}, false
		}
		constrCache[cOff] = c
		return c, true
	}
	if vertCovOff > 0 && vertCovOff < len(data) && vertCount > 0 {
		if cov, ok := parseCoverage(data[vertCovOff:]); ok {
			mv.vertCov = cov
			mv.vertConstructions = make([]MathGlyphConstruction, vertCount)
			for i := 0; i < vertCount; i++ {
				cOff := int(binary.BigEndian.Uint16(data[10+i*2 : 12+i*2]))
				c, ok := resolveConstr(cOff)
				if !ok {
					return nil
				}
				mv.vertConstructions[i] = c
			}
		}
	}
	horizOffBase := 10 + vertCount*2
	if horizCovOff > 0 && horizCovOff < len(data) && horizCount > 0 {
		if cov, ok := parseCoverage(data[horizCovOff:]); ok {
			mv.horizCov = cov
			mv.horizConstructions = make([]MathGlyphConstruction, horizCount)
			for i := 0; i < horizCount; i++ {
				cOff := int(binary.BigEndian.Uint16(data[horizOffBase+i*2 : horizOffBase+2+i*2]))
				c, ok := resolveConstr(cOff)
				if !ok {
					return nil
				}
				mv.horizConstructions[i] = c
			}
		}
	}
	if len(mv.vertConstructions) == 0 && len(mv.horizConstructions) == 0 {
		return nil
	}
	return mv
}

// IsExtender 判断该数学组装部件是否为可重复延伸部件
// 返回: bool 是否带Extender标志
func (p MathGlyphPart) IsExtender() bool {
	return p.PartFlags&mathGlyphPartExtender != 0
}

// VerticalConstruction 查询指定字形的垂直可拉伸变体及组装配方
// 入参: gid 基字形编号
// 返回: *MathGlyphConstruction 构造配方指针, bool 是否存在垂直变体
func (v *MathVariants) VerticalConstruction(gid uint16) (*MathGlyphConstruction, bool) {
	if v == nil || len(v.vertConstructions) == 0 {
		return nil, false
	}
	idx, ok := v.vertCov.lookup(gid)
	if !ok || idx >= len(v.vertConstructions) {
		return nil, false
	}
	return &v.vertConstructions[idx], true
}

// HorizontalConstruction 查询指定字形的水平可拉伸变体及组装配方
// 入参: gid 基字形编号
// 返回: *MathGlyphConstruction 构造配方指针, bool 是否存在水平变体
func (v *MathVariants) HorizontalConstruction(gid uint16) (*MathGlyphConstruction, bool) {
	if v == nil || len(v.horizConstructions) == 0 {
		return nil, false
	}
	idx, ok := v.horizCov.lookup(gid)
	if !ok || idx >= len(v.horizConstructions) {
		return nil, false
	}
	return &v.horizConstructions[idx], true
}

// italicsCorrection 查询指定字形的数学斜体校正值（设计单位）
// 入参: gid 字形编号
// 返回: int16 斜体校正值, bool 是否存在记录
func (m *sfntMath) italicsCorrection(gid uint16) (int16, bool) {
	if m == nil || len(m.italicsCorrections) == 0 {
		return 0, false
	}
	idx, ok := m.italicsCov.lookup(gid)
	if !ok || idx >= len(m.italicsCorrections) {
		return 0, false
	}
	return m.italicsCorrections[idx], true
}

// topAccentAttachment 查询指定字形的顶部数学重音附着点X坐标（设计单位）
// 入参: gid 字形编号
// 返回: int16 顶部重音附着点X坐标, bool 是否存在记录
func (m *sfntMath) topAccentAttachment(gid uint16) (int16, bool) {
	if m == nil || len(m.topAccentAttach) == 0 {
		return 0, false
	}
	idx, ok := m.topAccentCov.lookup(gid)
	if !ok || idx >= len(m.topAccentAttach) {
		return 0, false
	}
	return m.topAccentAttach[idx], true
}
