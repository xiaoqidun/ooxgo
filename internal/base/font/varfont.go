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
	"math"
)

// OpenType Variable Fonts表位掩码常量
const (
	varItemDataLongWords  = 0x8000
	varItemDataShortMask  = 0x7FFF
	gvarSharedPointsFlag  = 0x8000
	gvarTupleCountMask    = 0x0FFF
	gvarEmbeddedPeakFlag  = 0x8000
	gvarIntermediateFlag  = 0x4000
	gvarPrivatePointsFlag = 0x2000
	gvarTupleIndexMask    = 0x0FFF
	gvarDeltaZeroRunFlag  = 0x80
	gvarDeltaWordRunFlag  = 0x40
	gvarDeltaRunCountMask = 0x3F
	gvarPointRun16BitFlag = 0x80
	gvarPointRunCountMask = 0x7F
	gvarMaxPointsPerGlyph = ttMaxPoints + 4
)

// VariationAxis 描述OpenType fvar表中的单个可变字体设计轴定义
type VariationAxis struct {
	Tag          string
	MinValue     float64
	DefaultValue float64
	MaxValue     float64
	Flags        uint16
	AxisNameID   uint16
}

// NamedInstance 描述OpenType fvar表中的单个预设命名实例及其用户空间坐标
type NamedInstance struct {
	SubfamilyNameID  uint16
	PostScriptNameID uint16
	Flags            uint16
	Coordinates      []float64
}

// avarSegment 保存avar表中单个轴段映射控制点对
type avarSegment struct {
	from float64
	to   float64
}

// varRegionAxis 保存ItemVariationStore单个区域在单轴上的起峰止坐标
type varRegionAxis struct {
	start float64
	peak  float64
	end   float64
}

// varItemData 保存ItemVariationStore中单个ItemVariationData子表视图
type varItemData struct {
	itemCount     int
	shortCount    int
	longWords     bool
	regionIndices []uint16
	deltaSets     []byte
	rowBytes      int
}

// itemVariationStore 保存解析后的OpenType ItemVariationStore结构
type itemVariationStore struct {
	regions [][]varRegionAxis
	datas   []varItemData
}

// deltaSetIndexMap 保存HVAR等表的DeltaSetIndexMap映射子表
type deltaSetIndexMap struct {
	innerBits  uint
	innerMask  uint32
	entryBytes int
	mapCount   int
	data       []byte
}

// hvarTable 保存解析后的HVAR水平度量变化表
type hvarTable struct {
	store  *itemVariationStore
	advMap *deltaSetIndexMap
	lsbMap *deltaSetIndexMap
}

// vvarTable 保存解析后的VVAR垂直度量变化表
type vvarTable struct {
	store   *itemVariationStore
	advMap  *deltaSetIndexMap
	tsbMap  *deltaSetIndexMap
	vOrgMap *deltaSetIndexMap
}

// mvarTable 保存解析后的MVAR字体全局度量变化表
type mvarTable struct {
	store   *itemVariationStore
	records map[string][2]uint16
}

// gvarTable 保存解析后的gvar字形轮廓变化表
type gvarTable struct {
	axisCount    int
	glyphCount   int
	sharedTuples [][]float64
	offsets      []uint32
	data         []byte
}

// gvarTupleHeader 保存单个字形内解析出的TupleVariationHeader及对应数据切片
type gvarTupleHeader struct {
	peak          []float64
	start         []float64
	end           []float64
	hasInter      bool
	privatePoints bool
	data          []byte
}

// sfntVariation 聚合可变字体的fvar、avar、HVAR、VVAR、MVAR与gvar只读表数据
type sfntVariation struct {
	axes      []VariationAxis
	instances []NamedInstance
	avar      [][]avarSegment
	hvar      *hvarTable
	vvar      *vvarTable
	mvar      *mvarTable
	gvar      *gvarTable
}

// parseSFNTVariation 解析SFNT字体中的fvar、avar、HVAR、VVAR、MVAR与gvar可变字体表集合
// 入参: tables SFNT表映射, numGlyphs 字体总字形数
// 返回: *sfntVariation 可变字体表聚合结构，非可变字体返回nil
func parseSFNTVariation(tables map[string][]byte, numGlyphs int) *sfntVariation {
	fvarRaw := tables["fvar"]
	if len(fvarRaw) < 16 {
		return nil
	}
	axes, instances, ok := parseFvarTable(fvarRaw)
	if !ok || len(axes) == 0 {
		return nil
	}
	v := &sfntVariation{
		axes:      axes,
		instances: instances,
	}
	if avarRaw := tables["avar"]; len(avarRaw) >= 8 {
		v.avar = parseAvarTable(avarRaw, len(axes))
	}
	if hvarRaw := tables["HVAR"]; len(hvarRaw) >= 20 {
		v.hvar = parseHvarTable(hvarRaw)
	}
	if vvarRaw := tables["VVAR"]; len(vvarRaw) >= 24 {
		v.vvar = parseVvarTable(vvarRaw)
	}
	if mvarRaw := tables["MVAR"]; len(mvarRaw) >= 12 {
		v.mvar = parseMvarTable(mvarRaw)
	}
	if gvarRaw := tables["gvar"]; len(gvarRaw) >= 20 {
		v.gvar = parseGvarTable(gvarRaw, numGlyphs)
	}
	return v
}

// parseFvarTable 解析OpenType fvar表中的轴定义与命名实例
// 入参: data fvar表原始字节切片
// 返回: []VariationAxis 轴定义列表, []NamedInstance 命名实例列表, bool 是否解析成功
func parseFvarTable(data []byte) ([]VariationAxis, []NamedInstance, bool) {
	if len(data) < 16 {
		return nil, nil, false
	}
	major := binary.BigEndian.Uint16(data[0:2])
	minor := binary.BigEndian.Uint16(data[2:4])
	if major != 1 || minor != 0 {
		return nil, nil, false
	}
	axesOff := uint64(binary.BigEndian.Uint16(data[4:6]))
	axisCount := int(binary.BigEndian.Uint16(data[8:10]))
	axisSize := int(binary.BigEndian.Uint16(data[10:12]))
	instCount := int(binary.BigEndian.Uint16(data[12:14]))
	instSize := int(binary.BigEndian.Uint16(data[14:16]))
	if axisCount <= 0 || axisSize < 20 || axesOff < 16 || axesOff+uint64(axisCount)*uint64(axisSize) > uint64(len(data)) {
		return nil, nil, false
	}
	axes := make([]VariationAxis, axisCount)
	for i := 0; i < axisCount; i++ {
		off := int(axesOff) + i*axisSize
		axes[i] = VariationAxis{
			Tag:          string(data[off : off+4]),
			MinValue:     readFixed1616(data[off+4 : off+8]),
			DefaultValue: readFixed1616(data[off+8 : off+12]),
			MaxValue:     readFixed1616(data[off+12 : off+16]),
			Flags:        binary.BigEndian.Uint16(data[off+16 : off+18]),
			AxisNameID:   binary.BigEndian.Uint16(data[off+18 : off+20]),
		}
	}
	var instances []NamedInstance
	instOff := axesOff + uint64(axisCount)*uint64(axisSize)
	minInstSize := uint64(4) + uint64(axisCount)*4
	if instCount > 0 && uint64(instSize) >= minInstSize && instOff+uint64(instCount)*uint64(instSize) <= uint64(len(data)) {
		instances = make([]NamedInstance, instCount)
		hasPS := uint64(instSize) >= minInstSize+2
		for i := 0; i < instCount; i++ {
			off := int(instOff) + i*instSize
			coords := make([]float64, axisCount)
			for a := 0; a < axisCount; a++ {
				coords[a] = readFixed1616(data[off+4+a*4 : off+8+a*4])
			}
			var psID uint16
			if hasPS {
				psID = binary.BigEndian.Uint16(data[off+int(minInstSize) : off+int(minInstSize)+2])
			}
			instances[i] = NamedInstance{
				SubfamilyNameID:  binary.BigEndian.Uint16(data[off : off+2]),
				Flags:            binary.BigEndian.Uint16(data[off+2 : off+4]),
				Coordinates:      coords,
				PostScriptNameID: psID,
			}
		}
	}
	return axes, instances, true
}

// parseAvarTable 解析OpenType avar表的分段线性轴映射表
// 入参: data avar表原始字节切片, axisCount 期望设计轴数量
// 返回: [][]avarSegment 各轴的段映射点切片
func parseAvarTable(data []byte, axisCount int) [][]avarSegment {
	if len(data) < 8 || binary.BigEndian.Uint16(data[0:2]) != 1 {
		return nil
	}
	cnt := int(binary.BigEndian.Uint16(data[6:8]))
	if cnt <= 0 {
		return nil
	}
	if cnt > axisCount {
		cnt = axisCount
	}
	out := make([][]avarSegment, cnt)
	pos := uint64(8)
	for a := 0; a < cnt; a++ {
		if pos+2 > uint64(len(data)) {
			break
		}
		pairCount := int(binary.BigEndian.Uint16(data[pos : pos+2]))
		pos += 2
		if pos+uint64(pairCount)*4 > uint64(len(data)) {
			break
		}
		segs := make([]avarSegment, pairCount)
		for i := 0; i < pairCount; i++ {
			segs[i] = avarSegment{
				from: readF2Dot14(data[pos : pos+2]),
				to:   readF2Dot14(data[pos+2 : pos+4]),
			}
			pos += 4
		}
		out[a] = segs
	}
	return out
}

// parseHvarTable 解析OpenType HVAR水平度量变化表
// 入参: data HVAR表原始字节切片
// 返回: *hvarTable 解析后的HVAR结构，格式无效返回nil
func parseHvarTable(data []byte) *hvarTable {
	if len(data) < 20 || binary.BigEndian.Uint16(data[0:2]) != 1 {
		return nil
	}
	ivsOff := uint64(binary.BigEndian.Uint32(data[4:8]))
	advMapOff := uint64(binary.BigEndian.Uint32(data[8:12]))
	lsbMapOff := uint64(binary.BigEndian.Uint32(data[12:16]))
	if ivsOff == 0 || ivsOff >= uint64(len(data)) {
		return nil
	}
	store := parseItemVariationStore(data[ivsOff:])
	if store == nil {
		return nil
	}
	tbl := &hvarTable{store: store}
	if advMapOff > 0 && advMapOff < uint64(len(data)) {
		tbl.advMap = parseDeltaSetIndexMap(data[advMapOff:])
	}
	if lsbMapOff > 0 && lsbMapOff < uint64(len(data)) {
		tbl.lsbMap = parseDeltaSetIndexMap(data[lsbMapOff:])
	}
	return tbl
}

// parseVvarTable 解析OpenType VVAR垂直度量变化表
// 入参: data VVAR表原始字节切片
// 返回: *vvarTable 解析后的VVAR结构，格式无效返回nil
func parseVvarTable(data []byte) *vvarTable {
	if len(data) < 24 || binary.BigEndian.Uint16(data[0:2]) != 1 {
		return nil
	}
	ivsOff := uint64(binary.BigEndian.Uint32(data[4:8]))
	advMapOff := uint64(binary.BigEndian.Uint32(data[8:12]))
	tsbMapOff := uint64(binary.BigEndian.Uint32(data[12:16]))
	vOrgMapOff := uint64(binary.BigEndian.Uint32(data[20:24]))
	if ivsOff == 0 || ivsOff >= uint64(len(data)) {
		return nil
	}
	store := parseItemVariationStore(data[ivsOff:])
	if store == nil {
		return nil
	}
	tbl := &vvarTable{store: store}
	if advMapOff > 0 && advMapOff < uint64(len(data)) {
		tbl.advMap = parseDeltaSetIndexMap(data[advMapOff:])
	}
	if tsbMapOff > 0 && tsbMapOff < uint64(len(data)) {
		tbl.tsbMap = parseDeltaSetIndexMap(data[tsbMapOff:])
	}
	if vOrgMapOff > 0 && vOrgMapOff < uint64(len(data)) {
		tbl.vOrgMap = parseDeltaSetIndexMap(data[vOrgMapOff:])
	}
	return tbl
}

// parseMvarTable 解析OpenType MVAR字体全局度量变化表
// 入参: data MVAR表原始字节切片
// 返回: *mvarTable 解析后的MVAR结构，格式无效返回nil
func parseMvarTable(data []byte) *mvarTable {
	if len(data) < 12 || binary.BigEndian.Uint16(data[0:2]) != 1 {
		return nil
	}
	recSize := int(binary.BigEndian.Uint16(data[6:8]))
	recCount := int(binary.BigEndian.Uint16(data[8:10]))
	ivsOff := uint64(binary.BigEndian.Uint16(data[10:12]))
	if recSize < 8 || recCount <= 0 || ivsOff == 0 || ivsOff >= uint64(len(data)) {
		return nil
	}
	if uint64(12)+uint64(recCount)*uint64(recSize) > uint64(len(data)) {
		return nil
	}
	store := parseItemVariationStore(data[ivsOff:])
	if store == nil {
		return nil
	}
	records := make(map[string][2]uint16, recCount)
	for i := 0; i < recCount; i++ {
		off := 12 + i*recSize
		tag := string(data[off : off+4])
		outer := binary.BigEndian.Uint16(data[off+4 : off+6])
		inner := binary.BigEndian.Uint16(data[off+6 : off+8])
		records[tag] = [2]uint16{outer, inner}
	}
	return &mvarTable{store: store, records: records}
}

// parseItemVariationStore 解析OpenType公共ItemVariationStore变体增量存储表
// 入参: data ItemVariationStore子表字节切片
// 返回: *itemVariationStore 解析后的变体存储结构，格式无效返回nil
func parseItemVariationStore(data []byte) *itemVariationStore {
	if len(data) < 8 || binary.BigEndian.Uint16(data[0:2]) != 1 {
		return nil
	}
	regOff := uint64(binary.BigEndian.Uint32(data[2:6]))
	dataCount := int(binary.BigEndian.Uint16(data[6:8]))
	if regOff == 0 || regOff+4 > uint64(len(data)) || 8+uint64(dataCount)*4 > uint64(len(data)) {
		return nil
	}
	axisCount := int(binary.BigEndian.Uint16(data[regOff : regOff+2]))
	regCount := int(binary.BigEndian.Uint16(data[regOff+2 : regOff+4]))
	if axisCount == 0 && regCount > 0 {
		return nil
	}
	regStride := uint64(axisCount) * 6
	if regOff+4+uint64(regCount)*regStride > uint64(len(data)) {
		return nil
	}
	var regions [][]varRegionAxis
	if regCount > 0 {
		regions = make([][]varRegionAxis, regCount)
		flat := make([]varRegionAxis, regCount*axisCount)
		for r := 0; r < regCount; r++ {
			axes := flat[r*axisCount : (r+1)*axisCount]
			base := regOff + 4 + uint64(r)*regStride
			for a := 0; a < axisCount; a++ {
				off := base + uint64(a)*6
				axes[a] = varRegionAxis{
					start: readF2Dot14(data[off : off+2]),
					peak:  readF2Dot14(data[off+2 : off+4]),
					end:   readF2Dot14(data[off+4 : off+6]),
				}
			}
			regions[r] = axes
		}
	}
	datas := make([]varItemData, dataCount)
	cached := make(map[uint64]varItemData)
	maxRegBytes := uint64(len(data)) * 2
	var allocRegBytes uint64
	for i := 0; i < dataCount; i++ {
		dOff := uint64(binary.BigEndian.Uint32(data[8+i*4 : 12+i*4]))
		if dOff == 0 || dOff+6 > uint64(len(data)) {
			continue
		}
		if prev, ok := cached[dOff]; ok {
			datas[i] = prev
			continue
		}
		itemCount := int(binary.BigEndian.Uint16(data[dOff : dOff+2]))
		wordDeltaCount := binary.BigEndian.Uint16(data[dOff+2 : dOff+4])
		regIdxCount := int(binary.BigEndian.Uint16(data[dOff+4 : dOff+6]))
		longWords := wordDeltaCount&varItemDataLongWords != 0
		shortCount := int(wordDeltaCount & varItemDataShortMask)
		deltaOff := dOff + 6 + uint64(regIdxCount)*2
		if shortCount > regIdxCount || deltaOff > uint64(len(data)) {
			cached[dOff] = varItemData{}
			continue
		}
		var rowBytes uint64
		if longWords {
			rowBytes = uint64(shortCount)*4 + uint64(regIdxCount-shortCount)*2
		} else {
			rowBytes = uint64(shortCount)*2 + uint64(regIdxCount-shortCount)
		}
		totalBytes := uint64(itemCount) * rowBytes
		if totalBytes > uint64(len(data))-deltaOff {
			cached[dOff] = varItemData{}
			continue
		}
		needRegBytes := uint64(regIdxCount) * 2
		if allocRegBytes+needRegBytes > maxRegBytes {
			return nil
		}
		allocRegBytes += needRegBytes
		var regIdxs []uint16
		if regIdxCount > 0 {
			regIdxs = make([]uint16, regIdxCount)
			for j := 0; j < regIdxCount; j++ {
				regIdxs[j] = binary.BigEndian.Uint16(data[dOff+6+uint64(j)*2 : dOff+8+uint64(j)*2])
			}
		}
		var deltaSets []byte
		if totalBytes > 0 {
			deltaSets = data[deltaOff : deltaOff+totalBytes]
		}
		item := varItemData{
			itemCount:     itemCount,
			shortCount:    shortCount,
			longWords:     longWords,
			regionIndices: regIdxs,
			deltaSets:     deltaSets,
			rowBytes:      int(rowBytes),
		}
		cached[dOff] = item
		datas[i] = item
	}
	return &itemVariationStore{regions: regions, datas: datas}
}

// parseDeltaSetIndexMap 解析OpenType DeltaSetIndexMap Format 0或Format 1映射表
// 入参: data DeltaSetIndexMap子表字节切片
// 返回: *deltaSetIndexMap 解析后的索引映射结构，格式无效返回nil
func parseDeltaSetIndexMap(data []byte) *deltaSetIndexMap {
	if len(data) < 4 {
		return nil
	}
	format := data[0]
	entryFmt := data[1]
	innerBits := uint(entryFmt&0x0F) + 1
	entryBytes := int((entryFmt>>4)&0x03) + 1
	var mapCountU, hdrLen uint64
	switch format {
	case 0:
		mapCountU = uint64(binary.BigEndian.Uint16(data[2:4]))
		hdrLen = 4
	case 1:
		if len(data) < 6 {
			return nil
		}
		mapCountU = uint64(binary.BigEndian.Uint32(data[2:6]))
		hdrLen = 6
	default:
		return nil
	}
	if mapCountU == 0 || hdrLen+mapCountU*uint64(entryBytes) > uint64(len(data)) {
		return nil
	}
	mapCount := int(mapCountU)
	return &deltaSetIndexMap{
		innerBits:  innerBits,
		innerMask:  (uint32(1) << innerBits) - 1,
		entryBytes: entryBytes,
		mapCount:   mapCount,
		data:       data[hdrLen : hdrLen+mapCountU*uint64(entryBytes)],
	}
}

// parseGvarTable 解析OpenType gvar字形轮廓变化表头、共享元组及字形偏移索引
// 入参: data gvar表原始字节切片, numGlyphs 字体总字形数
// 返回: *gvarTable 解析后的gvar结构，格式无效返回nil
func parseGvarTable(data []byte, numGlyphs int) *gvarTable {
	if len(data) < 20 || binary.BigEndian.Uint16(data[0:2]) != 1 {
		return nil
	}
	axisCount := int(binary.BigEndian.Uint16(data[4:6]))
	sharedCount := int(binary.BigEndian.Uint16(data[6:8]))
	sharedOff := uint64(binary.BigEndian.Uint32(data[8:12]))
	glyphCount := int(binary.BigEndian.Uint16(data[12:14]))
	flags := binary.BigEndian.Uint16(data[14:16])
	dataArrOff := uint64(binary.BigEndian.Uint32(data[16:20]))
	if axisCount <= 0 || glyphCount <= 0 || dataArrOff < 20 || dataArrOff > uint64(len(data)) {
		return nil
	}
	if numGlyphs > 0 && glyphCount > numGlyphs {
		glyphCount = numGlyphs
	}
	need := glyphCount + 1
	offsets := make([]uint32, need)
	if flags&1 == 0 {
		if 20+uint64(need)*2 > uint64(len(data)) {
			return nil
		}
		for i := 0; i < need; i++ {
			offsets[i] = uint32(binary.BigEndian.Uint16(data[20+i*2:])) * 2
		}
	} else {
		if 20+uint64(need)*4 > uint64(len(data)) {
			return nil
		}
		for i := 0; i < need; i++ {
			offsets[i] = binary.BigEndian.Uint32(data[20+i*4:])
		}
	}
	var sharedTuples [][]float64
	if sharedCount > 0 && sharedOff >= 20 && sharedOff+uint64(sharedCount)*uint64(axisCount)*2 <= uint64(len(data)) {
		sharedTuples = make([][]float64, sharedCount)
		for i := 0; i < sharedCount; i++ {
			t := make([]float64, axisCount)
			base := sharedOff + uint64(i)*uint64(axisCount)*2
			for a := 0; a < axisCount; a++ {
				t[a] = readF2Dot14(data[base+uint64(a)*2 : base+uint64(a)*2+2])
			}
			sharedTuples[i] = t
		}
	}
	return &gvarTable{
		axisCount:    axisCount,
		glyphCount:   glyphCount,
		sharedTuples: sharedTuples,
		offsets:      offsets,
		data:         data[dataArrOff:],
	}
}

// evalVariationRegionScalar 按OpenType规范计算多轴变体区域在给定归一化坐标处的插值权重标量
// 入参: axes 区域各轴起峰止定义, coords 当前归一化轴坐标切片
// 返回: float64 0..1范围的插值权重标量
func evalVariationRegionScalar(axes []varRegionAxis, coords []float64) float64 {
	scalar := 1.0
	for i, ax := range axes {
		var c float64
		if i < len(coords) {
			c = coords[i]
		}
		if ax.peak == 0 || c == ax.peak {
			continue
		}
		if ax.start > ax.peak || ax.peak > ax.end {
			continue
		}
		if ax.start < 0 && ax.end > 0 && ax.peak != 0 {
			continue
		}
		if c < ax.start || c > ax.end {
			return 0
		}
		if c < ax.peak {
			if ax.peak == ax.start {
				return 0
			}
			scalar *= (c - ax.start) / (ax.peak - ax.start)
		} else {
			if ax.end == ax.peak {
				return 0
			}
			scalar *= (ax.end - c) / (ax.end - ax.peak)
		}
	}
	return scalar
}

// evalGvarTupleScalar 按OpenType gvar规范计算单个元组在当前归一化坐标处的插值权重标量
// 入参: peak 峰值元组坐标, start 中间区起点坐标, end 中间区终点坐标, hasInter 是否含显式中间区域, coords 当前归一化轴坐标
// 返回: float64 0..1范围的插值权重标量
func evalGvarTupleScalar(peak, start, end []float64, hasInter bool, coords []float64) float64 {
	scalar := 1.0
	for i, pk := range peak {
		if pk == 0 {
			continue
		}
		var c float64
		if i < len(coords) {
			c = coords[i]
		}
		if c == pk {
			continue
		}
		if !hasInter {
			if c == 0 || (pk > 0 && (c < 0 || c > pk)) || (pk < 0 && (c > 0 || c < pk)) {
				return 0
			}
			scalar *= c / pk
			continue
		}
		st := start[i]
		en := end[i]
		if st > pk || pk > en || (st < 0 && en > 0) {
			continue
		}
		if c < st || c > en {
			return 0
		}
		if c < pk {
			if pk == st {
				return 0
			}
			scalar *= (c - st) / (pk - st)
		} else {
			if en == pk {
				return 0
			}
			scalar *= (en - c) / (en - pk)
		}
	}
	return scalar
}

// parseGvarPackedPoints 解码gvar压缩点号列表，空返回表示应用于全部轮廓点与4个幽灵点
// 入参: raw 序列化字节流, maxPoints 允许最大点数上限
// 返回: []uint64 显式点号索引切片, bool 是否应用于全部点, int 消费字节数, bool 是否解码成功
func parseGvarPackedPoints(raw []byte, maxPoints int) ([]uint64, bool, int, bool) {
	if len(raw) == 0 || maxPoints < 0 {
		return nil, false, 0, false
	}
	pos := 0
	b0 := raw[pos]
	pos++
	if b0 == 0 {
		return nil, true, pos, true
	}
	count := int(b0)
	if b0&0x80 != 0 {
		if pos >= len(raw) {
			return nil, false, 0, false
		}
		count = (int(b0&0x7F) << 8) | int(raw[pos])
		pos++
	}
	if count > maxPoints {
		return nil, false, 0, false
	}
	pts := make([]uint64, 0, count)
	var cur uint64
	for len(pts) < count {
		if pos >= len(raw) {
			return nil, false, 0, false
		}
		hdr := raw[pos]
		pos++
		runLen := int(hdr&gvarPointRunCountMask) + 1
		is16 := hdr&gvarPointRun16BitFlag != 0
		for i := 0; i < runLen && len(pts) < count; i++ {
			if is16 {
				if pos+2 > len(raw) {
					return nil, false, 0, false
				}
				cur += uint64(binary.BigEndian.Uint16(raw[pos : pos+2]))
				pos += 2
			} else {
				if pos >= len(raw) {
					return nil, false, 0, false
				}
				cur += uint64(raw[pos])
				pos++
			}
			pts = append(pts, cur)
		}
	}
	return pts, false, pos, true
}

// parseGvarPackedDeltas 解码gvar游程压缩有符号坐标增量序列
// 入参: raw 序列化字节流, count 需解码的增量总数
// 返回: []int16 解码后的有符号增量切片, int 消费字节数, bool 是否解码成功
func parseGvarPackedDeltas(raw []byte, count int) ([]int16, int, bool) {
	if count <= 0 {
		return nil, 0, true
	}
	out := make([]int16, count)
	pos := 0
	idx := 0
	for idx < count {
		if pos >= len(raw) {
			return nil, 0, false
		}
		hdr := raw[pos]
		pos++
		runLen := int(hdr&gvarDeltaRunCountMask) + 1
		if hdr&gvarDeltaZeroRunFlag != 0 {
			idx += runLen
			continue
		}
		if hdr&gvarDeltaWordRunFlag != 0 {
			for i := 0; i < runLen && idx < count; i++ {
				if pos+2 > len(raw) {
					return nil, 0, false
				}
				out[idx] = int16(binary.BigEndian.Uint16(raw[pos : pos+2]))
				pos += 2
				idx++
			}
		} else {
			for i := 0; i < runLen && idx < count; i++ {
				if pos >= len(raw) {
					return nil, 0, false
				}
				out[idx] = int16(int8(raw[pos]))
				pos++
				idx++
			}
		}
	}
	return out, pos, true
}

// iupContourAxis 按OpenType IUP规范沿单轮廓原始坐标线性插值未显式指定增量的控制点
// 入参: orig 轮廓各点原始坐标值切片, deltas 显式增量切片（就地回填插值结果）, touched 各点是否被显式指定增量
func iupContourAxis(orig, deltas []float64, touched []bool) {
	n := len(orig)
	if n == 0 {
		return
	}
	first := -1
	for i := 0; i < n; i++ {
		if touched[i] {
			first = i
			break
		}
	}
	if first < 0 {
		return
	}
	prev := first
	next := -1
	for i := first + 1; i < n; i++ {
		if touched[i] {
			next = i
			break
		}
	}
	if next < 0 {
		d := deltas[first]
		for i := 0; i < n; i++ {
			if !touched[i] {
				deltas[i] = d
			}
		}
		return
	}
	interpSpan := func(p1, p2 int) {
		c1, c2 := orig[p1], orig[p2]
		d1, d2 := deltas[p1], deltas[p2]
		if c1 > c2 {
			c1, c2 = c2, c1
			d1, d2 = d2, d1
		}
		i := (p1 + 1) % n
		if c1 == c2 {
			d := 0.0
			if d1 == d2 {
				d = d1
			}
			for i != p2 {
				deltas[i] = d
				i = (i + 1) % n
			}
			return
		}
		for i != p2 {
			c := orig[i]
			switch {
			case c <= c1:
				deltas[i] = d1
			case c >= c2:
				deltas[i] = d2
			default:
				deltas[i] = d1 + (c-c1)*(d2-d1)/(c2-c1)
			}
			i = (i + 1) % n
		}
	}
	for {
		interpSpan(prev, next)
		prev = next
		found := false
		for i := prev + 1; i < n; i++ {
			if touched[i] {
				next = i
				found = true
				break
			}
		}
		if !found {
			break
		}
	}
	interpSpan(prev, first)
}

// applyAvarSegments 对单个轴的归一化坐标执行OpenType avar分段线性映射
// 入参: segs 该轴有序段映射控制点列表, coord 原始[-1,1]归一化坐标
// 返回: float64 映射后的归一化坐标
func applyAvarSegments(segs []avarSegment, coord float64) float64 {
	if len(segs) < 2 {
		return coord
	}
	if coord <= segs[0].from {
		return segs[0].to
	}
	last := segs[len(segs)-1]
	if coord >= last.from {
		return last.to
	}
	for i := 1; i < len(segs); i++ {
		if coord <= segs[i].from {
			prev := segs[i-1]
			cur := segs[i]
			if cur.from == prev.from {
				return cur.to
			}
			return prev.to + (coord-prev.from)*(cur.to-prev.to)/(cur.from-prev.from)
		}
	}
	return coord
}

// findCompositeMetricsGID 在TrueType复合字形组件链中查找带USE_MY_METRICS(0x0200)标志的最终度量来源字形编号
// 入参: sf SFNT表视图, gid 复合字形编号, depth 当前递归深度
// 返回: uint16 度量来源子组件字形编号, bool 是否存在带USE_MY_METRICS的子组件
func findCompositeMetricsGID(sf *sfntFace, gid uint16, depth int) (uint16, bool) {
	if sf == nil || depth >= ttMaxDepth {
		return 0, false
	}
	start, end, ok := sf.glyphRange(gid)
	if !ok || end <= start || uint64(end) > uint64(len(sf.glyf)) || end-start < 10 {
		return 0, false
	}
	raw := sf.glyf[start:end]
	if int16(binary.BigEndian.Uint16(raw[0:2])) >= 0 {
		return 0, false
	}
	comp := raw[10:]
	for pos := 0; pos+4 <= len(comp); {
		flags := binary.BigEndian.Uint16(comp[pos:])
		subGID := binary.BigEndian.Uint16(comp[pos+2:])
		pos += 4
		if flags&0x0001 != 0 {
			pos += 4
		} else {
			pos += 2
		}
		switch {
		case flags&0x0008 != 0:
			pos += 2
		case flags&0x0040 != 0:
			pos += 4
		case flags&0x0080 != 0:
			pos += 8
		}
		if pos > len(comp) {
			break
		}
		if flags&0x0200 != 0 {
			if subGID != gid {
				if deepGID, ok := findCompositeMetricsGID(sf, subGID, depth+1); ok {
					return deepGID, true
				}
			}
			return subGID, true
		}
		if flags&0x0020 == 0 {
			break
		}
	}
	return 0, false
}

// lookup 根据字形或条目索引在DeltaSetIndexMap中查找对应的(outerIndex, innerIndex)
// 入参: idx 待查询条目索引
// 返回: int outerIndex, int innerIndex, bool 是否命中
func (m *deltaSetIndexMap) lookup(idx int) (int, int, bool) {
	if m == nil || m.mapCount <= 0 || idx < 0 {
		return 0, 0, false
	}
	if idx >= m.mapCount {
		idx = m.mapCount - 1
	}
	off := uint64(idx) * uint64(m.entryBytes)
	if off+uint64(m.entryBytes) > uint64(len(m.data)) {
		return 0, 0, false
	}
	var raw uint32
	for i := 0; i < m.entryBytes; i++ {
		raw = (raw << 8) | uint32(m.data[off+uint64(i)])
	}
	outer := int(raw >> m.innerBits)
	inner := int(raw & m.innerMask)
	return outer, inner, true
}

// delta 计算ItemVariationStore中指定(outer, inner)条目在当前归一化坐标下的总变化增量
// 入参: outer ItemVariationData索引, inner 条目行索引, coords 当前归一化轴坐标切片
// 返回: float64 累计设计单位变化增量, bool 是否查表有效
func (s *itemVariationStore) delta(outer, inner int, coords []float64) (float64, bool) {
	if s == nil || outer < 0 || outer >= len(s.datas) {
		return 0, false
	}
	d := &s.datas[outer]
	if inner < 0 || inner >= d.itemCount || d.rowBytes <= 0 {
		return 0, false
	}
	rowOff := uint64(inner) * uint64(d.rowBytes)
	if rowOff+uint64(d.rowBytes) > uint64(len(d.deltaSets)) {
		return 0, false
	}
	row := d.deltaSets[rowOff : rowOff+uint64(d.rowBytes)]
	pos := 0
	sum := 0.0
	for i, regIdx := range d.regionIndices {
		var val int32
		if d.longWords {
			if i < d.shortCount {
				val = int32(binary.BigEndian.Uint32(row[pos : pos+4]))
				pos += 4
			} else {
				val = int32(int16(binary.BigEndian.Uint16(row[pos : pos+2])))
				pos += 2
			}
		} else {
			if i < d.shortCount {
				val = int32(int16(binary.BigEndian.Uint16(row[pos : pos+2])))
				pos += 2
			} else {
				val = int32(int8(row[pos]))
				pos++
			}
		}
		if val == 0 || int(regIdx) >= len(s.regions) {
			continue
		}
		sc := evalVariationRegionScalar(s.regions[regIdx], coords)
		if sc != 0 {
			sum += sc * float64(val)
		}
	}
	return sum, true
}

// advanceDelta 查询HVAR表中指定字形在当前归一化坐标下的水平前进宽度增量
// 入参: gid 字形编号, coords 当前归一化轴坐标切片
// 返回: float64 设计单位前进宽度增量, bool 是否命中HVAR表
func (h *hvarTable) advanceDelta(gid uint16, coords []float64) (float64, bool) {
	if h == nil || h.store == nil {
		return 0, false
	}
	outer, inner := 0, int(gid)
	if h.advMap != nil {
		var ok bool
		outer, inner, ok = h.advMap.lookup(int(gid))
		if !ok {
			return 0, false
		}
	}
	return h.store.delta(outer, inner, coords)
}

// lsbDelta 查询HVAR表中指定字形在当前归一化坐标下的左侧边距LSB增量
// 入参: gid 字形编号, coords 当前归一化轴坐标切片
// 返回: float64 设计单位左侧边距增量, bool 是否命中HVAR LSB映射
func (h *hvarTable) lsbDelta(gid uint16, coords []float64) (float64, bool) {
	if h == nil || h.store == nil || h.lsbMap == nil {
		return 0, false
	}
	outer, inner, ok := h.lsbMap.lookup(int(gid))
	if !ok {
		return 0, false
	}
	return h.store.delta(outer, inner, coords)
}

// parseGlyphTuples 解析gvar中单个字形的共享点号与全部TupleVariationHeader记录
// 入参: gid 目标字形编号
// 返回: []uint64 共享点号切片, bool 共享点号是否覆盖全点, []gvarTupleHeader 元组变体记录切片, bool 是否存在变体数据
func (g *gvarTable) parseGlyphTuples(gid uint16) ([]uint64, bool, []gvarTupleHeader, bool) {
	if g == nil || int(gid)+1 >= len(g.offsets) {
		return nil, false, nil, false
	}
	start := uint64(g.offsets[gid])
	end := uint64(g.offsets[gid+1])
	if end <= start || end > uint64(len(g.data)) || end-start < 4 {
		return nil, false, nil, false
	}
	raw := g.data[start:end]
	tvCountRaw := binary.BigEndian.Uint16(raw[0:2])
	dataOff := int(binary.BigEndian.Uint16(raw[2:4]))
	count := int(tvCountRaw & gvarTupleCountMask)
	hasSharedPts := tvCountRaw&gvarSharedPointsFlag != 0
	if count == 0 || dataOff < 4 || dataOff > len(raw) {
		return nil, false, nil, false
	}
	pos := 4
	serPos := dataOff
	var sharedPts []uint64
	sharedAll := true
	if hasSharedPts {
		pts, all, consumed, ok := parseGvarPackedPoints(raw[serPos:], gvarMaxPointsPerGlyph)
		if !ok {
			return nil, false, nil, false
		}
		sharedPts = pts
		sharedAll = all
		serPos += consumed
	}
	tuples := make([]gvarTupleHeader, 0, count)
	for i := 0; i < count; i++ {
		if uint64(pos)+4 > uint64(dataOff) {
			break
		}
		varDataSize := int(binary.BigEndian.Uint16(raw[pos : pos+2]))
		tupleIdx := binary.BigEndian.Uint16(raw[pos+2 : pos+4])
		pos += 4
		var peak []float64
		if tupleIdx&gvarEmbeddedPeakFlag != 0 {
			if uint64(pos)+uint64(g.axisCount)*2 > uint64(dataOff) {
				break
			}
			peak = make([]float64, g.axisCount)
			for a := 0; a < g.axisCount; a++ {
				peak[a] = readF2Dot14(raw[pos : pos+2])
				pos += 2
			}
		} else {
			sIdx := int(tupleIdx & gvarTupleIndexMask)
			if sIdx < len(g.sharedTuples) {
				peak = g.sharedTuples[sIdx]
			}
		}
		hasInter := tupleIdx&gvarIntermediateFlag != 0
		var st, en []float64
		if hasInter {
			if uint64(pos)+uint64(g.axisCount)*4 > uint64(dataOff) {
				break
			}
			st = make([]float64, g.axisCount)
			en = make([]float64, g.axisCount)
			for a := 0; a < g.axisCount; a++ {
				st[a] = readF2Dot14(raw[pos : pos+2])
				pos += 2
			}
			for a := 0; a < g.axisCount; a++ {
				en[a] = readF2Dot14(raw[pos : pos+2])
				pos += 2
			}
		}
		if uint64(serPos)+uint64(varDataSize) > uint64(len(raw)) {
			break
		}
		tData := raw[serPos : serPos+varDataSize]
		serPos += varDataSize
		if len(peak) == g.axisCount {
			tuples = append(tuples, gvarTupleHeader{
				peak:          peak,
				start:         st,
				end:           en,
				hasInter:      hasInter,
				privatePoints: tupleIdx&gvarPrivatePointsFlag != 0,
				data:          tData,
			})
		}
	}
	return sharedPts, sharedAll, tuples, len(tuples) > 0
}

// applySimpleDeltas 对顶层简单字形的轮廓点列应用gvar增量、IUP插值与左幽灵点平移，同时返回水平前进宽度增量
// 入参: gid 目标字形编号, pts 原始轮廓点列（就地修改坐标）, endPts 各轮廓终点索引, coords 当前归一化轴坐标
// 返回: float64 幽灵点水平前进宽度增量, bool 是否存在幽灵点增量
func (g *gvarTable) applySimpleDeltas(gid uint16, pts []ttPoint, endPts []int, coords []float64) (float64, bool) {
	return g.applySimpleDeltasWithLSB(gid, pts, endPts, coords, true)
}

// applySimpleDeltasWithLSB 对简单字形的轮廓点列应用gvar增量与IUP插值并按需扣减左幽灵点，返回水平前进宽度增量
// 入参: gid 目标字形编号, pts 原始轮廓点列（就地修改坐标）, endPts 各轮廓终点索引, coords 当前归一化轴坐标, applyLSBShift 是否扣减本字形左幽灵点phantom[0]
// 返回: float64 幽灵点水平前进宽度增量, bool 是否存在幽灵点增量
func (g *gvarTable) applySimpleDeltasWithLSB(gid uint16, pts []ttPoint, endPts []int, coords []float64, applyLSBShift bool) (float64, bool) {
	sharedPts, sharedAll, tuples, ok := g.parseGlyphTuples(gid)
	if !ok {
		return 0, false
	}
	n := len(pts)
	totalPts := n + 4
	accX := make([]float64, totalPts)
	accY := make([]float64, totalPts)
	origX := make([]float64, n)
	origY := make([]float64, n)
	for i := 0; i < n; i++ {
		origX[i] = pts[i].x
		origY[i] = pts[i].y
	}
	hasPhantom := false
	for _, tp := range tuples {
		sc := evalGvarTupleScalar(tp.peak, tp.start, tp.end, tp.hasInter, coords)
		if sc == 0 {
			continue
		}
		raw := tp.data
		ptList := sharedPts
		allPts := sharedAll
		if tp.privatePoints {
			var consumed int
			var pok bool
			ptList, allPts, consumed, pok = parseGvarPackedPoints(raw, gvarMaxPointsPerGlyph)
			if !pok {
				continue
			}
			raw = raw[consumed:]
		}
		deltaCount := totalPts
		if !allPts {
			deltaCount = len(ptList)
		}
		dx, usedX, okX := parseGvarPackedDeltas(raw, deltaCount)
		if !okX {
			continue
		}
		dy, _, okY := parseGvarPackedDeltas(raw[usedX:], deltaCount)
		if !okY {
			continue
		}
		if allPts {
			for i := 0; i < totalPts; i++ {
				accX[i] += sc * float64(dx[i])
				accY[i] += sc * float64(dy[i])
			}
			hasPhantom = true
			continue
		}
		tDX := make([]float64, totalPts)
		tDY := make([]float64, totalPts)
		touched := make([]bool, totalPts)
		for k, ptIdx := range ptList {
			if ptIdx < uint64(totalPts) {
				idx := int(ptIdx)
				tDX[idx] = float64(dx[k])
				tDY[idx] = float64(dy[k])
				touched[idx] = true
				if idx >= n {
					hasPhantom = true
				}
			}
		}
		cStart := 0
		for _, cEnd := range endPts {
			if cEnd >= n {
				cEnd = n - 1
			}
			if cEnd >= cStart {
				iupContourAxis(origX[cStart:cEnd+1], tDX[cStart:cEnd+1], touched[cStart:cEnd+1])
				iupContourAxis(origY[cStart:cEnd+1], tDY[cStart:cEnd+1], touched[cStart:cEnd+1])
			}
			cStart = cEnd + 1
		}
		for i := 0; i < totalPts; i++ {
			accX[i] += sc * tDX[i]
			accY[i] += sc * tDY[i]
		}
	}
	lsbShift := 0.0
	if applyLSBShift {
		lsbShift = accX[n]
	}
	for i := 0; i < n; i++ {
		pts[i].x += math.Round(accX[i] - lsbShift)
		pts[i].y += math.Round(accY[i])
	}
	if hasPhantom {
		return accX[n+1] - accX[n], true
	}
	return 0, false
}

// compositeDeltasRaw 计算复合字形各组件未扣减左幽灵点的原始gvar平移增量、左幽灵点偏移与前进宽度增量
// 入参: gid 复合字形编号, compCount 组件总数, coords 当前归一化轴坐标
// 返回: [][2]float64 各组件原始(dx,dy)平移增量切片, float64 左幽灵点phantom[0].x偏移, float64 幽灵点水平前进宽度增量, bool 是否存在变体数据
func (g *gvarTable) compositeDeltasRaw(gid uint16, compCount int, coords []float64) ([][2]float64, float64, float64, bool) {
	sharedPts, sharedAll, tuples, ok := g.parseGlyphTuples(gid)
	if !ok {
		return nil, 0, 0, false
	}
	totalPts := compCount + 4
	acc := make([][2]float64, totalPts)
	for _, tp := range tuples {
		sc := evalGvarTupleScalar(tp.peak, tp.start, tp.end, tp.hasInter, coords)
		if sc == 0 {
			continue
		}
		raw := tp.data
		ptList := sharedPts
		allPts := sharedAll
		if tp.privatePoints {
			var consumed int
			var pok bool
			ptList, allPts, consumed, pok = parseGvarPackedPoints(raw, gvarMaxPointsPerGlyph)
			if !pok {
				continue
			}
			raw = raw[consumed:]
		}
		deltaCount := totalPts
		if !allPts {
			deltaCount = len(ptList)
		}
		dx, usedX, okX := parseGvarPackedDeltas(raw, deltaCount)
		if !okX {
			continue
		}
		dy, _, okY := parseGvarPackedDeltas(raw[usedX:], deltaCount)
		if !okY {
			continue
		}
		if allPts {
			for i := 0; i < totalPts; i++ {
				acc[i][0] += sc * float64(dx[i])
				acc[i][1] += sc * float64(dy[i])
			}
			continue
		}
		for k, ptIdx := range ptList {
			if ptIdx < uint64(totalPts) {
				idx := int(ptIdx)
				acc[idx][0] += sc * float64(dx[k])
				acc[idx][1] += sc * float64(dy[k])
			}
		}
	}
	lsbShift := acc[compCount][0]
	advDelta := acc[compCount+1][0] - lsbShift
	return acc[:compCount], lsbShift, advDelta, true
}

// compositeDeltas 计算顶层复合字形扣减左幽灵点后的各组件gvar平移增量以及幽灵点前进宽度增量
// 入参: gid 复合字形编号, compCount 组件总数, coords 当前归一化轴坐标
// 返回: [][2]float64 各组件(dx,dy)平移增量切片, float64 幽灵点水平前进宽度增量, bool 是否存在变体数据
func (g *gvarTable) compositeDeltas(gid uint16, compCount int, coords []float64) ([][2]float64, float64, bool) {
	acc, lsbShift, advDelta, ok := g.compositeDeltasRaw(gid, compCount, coords)
	if !ok {
		return nil, 0, false
	}
	for i := range acc {
		acc[i][0] -= lsbShift
	}
	return acc, advDelta, true
}

// glyphLSBShift 计算指定简单或复合字形在当前归一化轴坐标下gvar左幽灵点phantom[0].x的水平偏移量
// 入参: glyf glyf表原始字节, loca 字形偏移表, gid 目标字形编号, coords 当前归一化轴坐标
// 返回: float64 左幽灵点phantom[0].x水平偏移量
func (g *gvarTable) glyphLSBShift(glyf []byte, loca []uint32, gid uint16, coords []float64) float64 {
	if g == nil || len(coords) == 0 || int(gid)+1 >= len(loca) {
		return 0
	}
	start := loca[gid]
	end := loca[gid+1]
	if end <= start || uint64(end) > uint64(len(glyf)) || end-start < 10 {
		return 0
	}
	raw := glyf[start:end]
	nc := int(int16(binary.BigEndian.Uint16(raw[0:2])))
	var pointCount int
	if nc > 0 {
		if 10+nc*2 > len(raw) {
			return 0
		}
		pointCount = int(binary.BigEndian.Uint16(raw[10+(nc-1)*2:])) + 1
	} else if nc < 0 {
		pointCount = len(collectCompositeComponentGIDs(glyf, loca, gid))
	} else {
		return 0
	}
	_, lsbShift, _, ok := g.compositeDeltasRaw(gid, pointCount, coords)
	if !ok {
		return 0
	}
	return lsbShift
}

// glyphLSBShiftSFNT 零分配直读原始loca表计算指定字形在当前归一化轴坐标下gvar左幽灵点水平偏移量
// 入参: sf SFNT表视图, gid 目标字形编号, coords 当前归一化轴坐标
// 返回: float64 左幽灵点phantom[0].x水平偏移量
func (g *gvarTable) glyphLSBShiftSFNT(sf *sfntFace, gid uint16, coords []float64) float64 {
	if g == nil || sf == nil || len(coords) == 0 {
		return 0
	}
	start, end, ok := sf.glyphRange(gid)
	if !ok || end <= start || uint64(end) > uint64(len(sf.glyf)) || end-start < 10 {
		return 0
	}
	raw := sf.glyf[start:end]
	nc := int(int16(binary.BigEndian.Uint16(raw[0:2])))
	var pointCount int
	if nc > 0 {
		if 10+nc*2 > len(raw) {
			return 0
		}
		pointCount = int(binary.BigEndian.Uint16(raw[10+(nc-1)*2:])) + 1
	} else if nc < 0 {
		pointCount = sf.compositeComponentCount(gid)
	} else {
		return 0
	}
	_, lsbShift, _, ok := g.compositeDeltasRaw(gid, pointCount, coords)
	if !ok {
		return 0
	}
	return lsbShift
}

// normalizeCoords 按fvar范围钳制与avar分段映射将用户空间轴值集合转为[-1,1]归一化坐标切片
// 入参: userAxes 轴标签到用户空间值的映射（如wght->700）
// 返回: []float64 归一化轴坐标切片, bool 是否存在任一非零偏移
func (v *sfntVariation) normalizeCoords(userAxes map[string]float64) ([]float64, bool) {
	if v == nil || len(v.axes) == 0 || len(userAxes) == 0 {
		return nil, false
	}
	coords := make([]float64, len(v.axes))
	nonZero := false
	for i, ax := range v.axes {
		val, ok := userAxes[ax.Tag]
		if !ok {
			continue
		}
		if val < ax.MinValue {
			val = ax.MinValue
		}
		if val > ax.MaxValue {
			val = ax.MaxValue
		}
		var norm float64
		if val < ax.DefaultValue {
			if ax.DefaultValue > ax.MinValue {
				norm = (val - ax.DefaultValue) / (ax.DefaultValue - ax.MinValue)
			}
		} else if val > ax.DefaultValue {
			if ax.MaxValue > ax.DefaultValue {
				norm = (val - ax.DefaultValue) / (ax.MaxValue - ax.DefaultValue)
			}
		}
		if i < len(v.avar) && len(v.avar[i]) >= 2 {
			norm = applyAvarSegments(v.avar[i], norm)
		}
		if norm < -1 {
			norm = -1
		}
		if norm > 1 {
			norm = 1
		}
		coords[i] = norm
		if math.Abs(norm) > 1e-6 {
			nonZero = true
		}
	}
	if !nonZero {
		return nil, false
	}
	return coords, true
}

// advanceDelta 计算可变字体在当前归一化坐标下指定字形的水平前进宽度增量（优先HVAR，缺表时回退gvar幽灵点并遵循复合字形USE_MY_METRICS标志）
// 入参: sf SFNT表视图, gid 目标字形编号, coords 当前归一化轴坐标切片
// 返回: float64 设计单位水平前进宽度增量
func (v *sfntVariation) advanceDelta(sf *sfntFace, gid uint16, coords []float64) float64 {
	if v == nil || len(coords) == 0 {
		return 0
	}
	if v.hvar != nil {
		if d, ok := v.hvar.advanceDelta(gid, coords); ok {
			return math.Round(d)
		}
	}
	if d, ok := v.advanceDeltaNoHVAR(sf, gid, coords, 0); ok {
		return math.Round(d)
	}
	return 0
}

// advanceDeltaNoHVAR 在无HVAR表时按gvar幽灵点与复合字形USE_MY_METRICS(0x0200)规则计算水平前进宽度增量
// 入参: sf SFNT表视图, gid 目标字形编号, coords 当前归一化轴坐标切片, depth 当前递归深度
// 返回: float64 设计单位水平前进宽度增量, bool 是否命中有效增量
func (v *sfntVariation) advanceDeltaNoHVAR(sf *sfntFace, gid uint16, coords []float64, depth int) (float64, bool) {
	if v == nil || v.gvar == nil || sf == nil || len(coords) == 0 || depth >= ttMaxDepth {
		return 0, false
	}
	start, end, ok := sf.glyphRange(gid)
	if !ok {
		return 0, false
	}
	if end > start && uint64(end) <= uint64(len(sf.glyf)) && end-start >= 10 {
		raw := sf.glyf[start:end]
		nc := int(int16(binary.BigEndian.Uint16(raw[0:2])))
		if nc > 0 {
			var budget ttBudget
			if pts, endPts, err := decodeSimpleGlyph(raw, nc, &budget); err == nil {
				if d, ok := v.gvar.applySimpleDeltas(gid, pts, endPts, coords); ok {
					return d, true
				}
			}
			return 0, false
		}
		if nc < 0 {
			if metricGID, hasUMM := findCompositeMetricsGID(sf, gid, depth); hasUMM && metricGID != gid {
				subDelta, _ := v.advanceDeltaNoHVAR(sf, metricGID, coords, depth+1)
				baseAdv, ok1 := sf.advance(gid)
				subAdv, ok2 := sf.advance(metricGID)
				if ok1 && ok2 {
					return (subAdv - baseAdv) + subDelta, true
				}
				return subDelta, true
			}
			compCnt := sf.compositeComponentCount(gid)
			if _, d, ok := v.gvar.compositeDeltas(gid, compCnt, coords); ok {
				return d, true
			}
			return 0, false
		}
	}
	if _, d, ok := v.gvar.compositeDeltas(gid, 0, coords); ok {
		return d, true
	}
	return 0, false
}

// lsbDelta 查询HVAR表中指定字形在当前归一化坐标下的左侧边距增量
// 入参: gid 目标字形编号, coords 当前归一化轴坐标切片
// 返回: float64 设计单位左侧边距增量, bool 是否存在增量
func (v *sfntVariation) lsbDelta(gid uint16, coords []float64) (float64, bool) {
	if v == nil || v.hvar == nil || len(coords) == 0 {
		return 0, false
	}
	d, ok := v.hvar.lsbDelta(gid, coords)
	if !ok {
		return 0, false
	}
	return math.Round(d), true
}

// lsbDeltaForGlyph 查询指定字形的左侧边距增量（优先HVAR.lsbMap，无HVAR时对带USE_MY_METRICS的复合字形采用子组件度量）
// 入参: sf SFNT表视图, gid 目标字形编号, coords 当前归一化轴坐标切片
// 返回: float64 设计单位左侧边距增量, bool 是否命中显式LSB增量
func (v *sfntVariation) lsbDeltaForGlyph(sf *sfntFace, gid uint16, coords []float64) (float64, bool) {
	if v == nil || len(coords) == 0 {
		return 0, false
	}
	if v.hvar != nil {
		return v.lsbDelta(gid, coords)
	}
	if v.gvar == nil || sf == nil {
		return 0, false
	}
	metricGID, hasUMM := findCompositeMetricsGID(sf, gid, 0)
	if !hasUMM || metricGID == gid {
		return 0, false
	}
	subDelta := v.gvarGlyphLSBDelta(sf, metricGID, coords)
	baseLSB, ok1 := sf.lsb(gid)
	subLSB, ok2 := sf.lsb(metricGID)
	if ok1 && ok2 {
		return math.Round((subLSB - baseLSB) + subDelta), true
	}
	return math.Round(subDelta), true
}

// gvarGlyphLSBDelta 在无HVAR表时按gvar插值前后轮廓最小X偏移计算字形的左侧边距变化量
// 入参: sf SFNT表视图, gid 目标字形编号, coords 当前归一化轴坐标切片
// 返回: float64 设计单位左侧边距变化量
func (v *sfntVariation) gvarGlyphLSBDelta(sf *sfntFace, gid uint16, coords []float64) float64 {
	if v == nil || v.gvar == nil || sf == nil || len(coords) == 0 || int(gid)+1 >= sf.locaCount {
		return 0
	}
	origXMin, _, _, _, okOrig := sf.glyphBBox(gid)
	if !okOrig {
		return -math.Round(v.gvar.glyphLSBShiftSFNT(sf, gid, coords))
	}
	var budget ttBudget
	pts, _, err := sf.decodeGlyphPoints(gid, [6]float64{1, 0, 0, 1, 0, 0}, 0, &budget, v, coords)
	if err != nil || len(pts) == 0 {
		return 0
	}
	minX := pts[0].x
	for _, p := range pts[1:] {
		if p.x < minX {
			minX = p.x
		}
	}
	return math.Round(minX) - float64(origXMin)
}

// hasAxis 判断可变字体是否定义了指定4字符标签的设计轴
// 入参: tag OpenType设计轴标签（如wght、wdth、ital、slnt）
// 返回: VariationAxis 轴定义, bool 是否存在该轴
func (v *sfntVariation) hasAxis(tag string) (VariationAxis, bool) {
	if v == nil {
		return VariationAxis{}, false
	}
	for _, ax := range v.axes {
		if ax.Tag == tag {
			return ax, true
		}
	}
	return VariationAxis{}, false
}

// metricDelta 查询MVAR表中指定4字节度量标签在当前归一化坐标下的变化增量（设计单位）
// 入参: tag MVAR度量标签（如hasc/hdsc/hlgp/hcla/hcld/undo/unds/stro/strs）, coords 当前归一化变体轴坐标切片
// 返回: float64 设计单位变化增量, bool 是否存在该标签变体记录
func (v *sfntVariation) metricDelta(tag string, coords []float64) (float64, bool) {
	if v == nil || v.mvar == nil || v.mvar.store == nil || len(coords) == 0 {
		return 0, false
	}
	pair, ok := v.mvar.records[tag]
	if !ok {
		return 0, false
	}
	d, hit := v.mvar.store.delta(int(pair[0]), int(pair[1]), coords)
	if !hit {
		return 0, false
	}
	return math.Round(d), true
}

// verticalAdvanceDelta 查询VVAR表中指定字形在当前归一化坐标下的竖排步进高度增量（设计单位）
// 入参: gid 目标字形编号, coords 当前归一化轴坐标切片
// 返回: float64 设计单位竖排步进增量, bool 是否命中VVAR表
func (v *sfntVariation) verticalAdvanceDelta(gid uint16, coords []float64) (float64, bool) {
	if v == nil || v.vvar == nil || v.vvar.store == nil || len(coords) == 0 {
		return 0, false
	}
	outer, inner := 0, int(gid)
	if v.vvar.advMap != nil {
		var ok bool
		outer, inner, ok = v.vvar.advMap.lookup(int(gid))
		if !ok {
			return 0, false
		}
	}
	d, hit := v.vvar.store.delta(outer, inner, coords)
	if !hit {
		return 0, false
	}
	return math.Round(d), true
}

// verticalTSBDelta 查询VVAR表中指定字形在当前归一化坐标下的上侧边距TSB增量（设计单位）
// 入参: gid 目标字形编号, coords 当前归一化轴坐标切片
// 返回: float64 设计单位上侧边距增量, bool 是否命中VVAR表
func (v *sfntVariation) verticalTSBDelta(gid uint16, coords []float64) (float64, bool) {
	if v == nil || v.vvar == nil || v.vvar.store == nil || v.vvar.tsbMap == nil || len(coords) == 0 {
		return 0, false
	}
	outer, inner, ok := v.vvar.tsbMap.lookup(int(gid))
	if !ok {
		return 0, false
	}
	d, hit := v.vvar.store.delta(outer, inner, coords)
	if !hit {
		return 0, false
	}
	return math.Round(d), true
}

// verticalOriginDelta 查询VVAR表中指定字形在当前归一化坐标下的竖排原点Y增量（设计单位）
// 入参: gid 目标字形编号, coords 当前归一化轴坐标切片
// 返回: float64 设计单位竖排原点增量, bool 是否命中VVAR表
func (v *sfntVariation) verticalOriginDelta(gid uint16, coords []float64) (float64, bool) {
	if v == nil || v.vvar == nil || v.vvar.store == nil || v.vvar.vOrgMap == nil || len(coords) == 0 {
		return 0, false
	}
	outer, inner, ok := v.vvar.vOrgMap.lookup(int(gid))
	if !ok {
		return 0, false
	}
	d, hit := v.vvar.store.delta(outer, inner, coords)
	if !hit {
		return 0, false
	}
	return math.Round(d), true
}
