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
	"bytes"
	"encoding/binary"
	"fmt"
	"math"
	"slices"
	"sort"
)

// 子集化输出表安全预算与OpenType子表单元上限常量
const (
	subsetMaxTableBytes     = uint64(0xFFFFFFFF)
	subsetMinTableBudget    = uint64(8) << 20
	subsetTableBudgetFactor = uint64(8)
	subsetMaxGPOSPairCount  = math.MaxInt32
	subsetMaxGPOSPair2Cells = math.MaxInt32
	subsetMaxGPOSMarkCells  = math.MaxInt32
	subsetMaxGPOSLigCells   = math.MaxInt32
)

// subsetRuneMapping 记录单个Unicode码点到子集化后新字形编号的映射项
type subsetRuneMapping struct {
	code uint32
	gid  uint16
}

// subsetCmapSeg 描述cmap Format 4子表的连续码点段
type subsetCmapSeg struct {
	start uint16
	end   uint16
	delta int16
	gids  []uint16
}

// subsetCmapGroup 描述cmap Format 12子表的连续码点映射组
type subsetCmapGroup struct {
	startCode uint32
	endCode   uint32
	startGID  uint32
}

// SubsetSFNT 按实际使用Unicode字符集合对SFNT字体真子集化并重建有效目录表与校验和
// 入参: data SFNT或TTC字体原始字节切片, usedRunes 需保留的Unicode码点集合
// 返回: []byte 子集化或规范封装后的单face SFNT字节切片, error 头部格式无效错误
func SubsetSFNT(data []byte, usedRunes map[rune]bool) ([]byte, error) {
	return SubsetSFNTFace(data, 0, usedRunes)
}

// SubsetSFNTFace 按实际使用Unicode字符集合对SFNT或TTC指定字面真子集化并重建有效目录表与校验和
// 入参: data SFNT或TTC字体原始字节切片, faceIndex TTC集合中的零基字体面索引, usedRunes 需保留的Unicode码点集合
// 返回: []byte 子集化或规范封装后的单face SFNT字节切片, error 头部格式或字面索引无效错误
func SubsetSFNTFace(data []byte, faceIndex int, usedRunes map[rune]bool) ([]byte, error) {
	return SubsetSFNTFaceAtCoords(data, faceIndex, usedRunes, nil)
}

// SubsetSFNTFaceAtCoords 按指定Unicode字符集与可选可变字体轴坐标对SFNT或TTC指定字面执行真子集化与静态烘焙
// 入参: data SFNT或TTC字体原始字节切片, faceIndex TTC集合中的零基字体面索引, usedRunes 需保留的Unicode码点集合, varAxes 可变字体用户空间轴坐标（nil表示默认轴位置）
// 返回: []byte 子集化或规范封装后的单face SFNT字节切片, error 头部格式或字面索引无效错误
func SubsetSFNTFaceAtCoords(data []byte, faceIndex int, usedRunes map[rune]bool, varAxes map[string]float64) ([]byte, error) {
	if len(data) < 12 {
		return nil, fmt.Errorf("truncated SFNT header")
	}
	tables, sfntTag, err := fileTablesAndTag(data, faceIndex)
	if err != nil {
		return nil, err
	}
	return SubsetSFNTFaceTablesAtCoords(data, faceIndex, tables, sfntTag, usedRunes, varAxes)
}

// SubsetSFNTFaceTablesAtCoords 复用已解析SFNT表目录执行真子集化与可选可变轴静态烘焙以避免重复扫描目录
// 入参: data 原始SFNT或TTC字节切片, faceIndex TTC集合零基字面索引, tables 已解析的表映射, sfntTag 子字体签名, usedRunes 需保留的Unicode码点集合, varAxes 可变字体用户空间轴坐标
// 返回: []byte 子集化或规范封装后的单face SFNT字节切片, error 头部格式或表区间错误
func SubsetSFNTFaceTablesAtCoords(data []byte, faceIndex int, tables map[string][]byte, sfntTag uint32, usedRunes map[rune]bool, varAxes map[string]float64) ([]byte, error) {
	return SubsetSFNTFaceTablesAtCoordsWithLimit(data, faceIndex, tables, sfntTag, usedRunes, varAxes, 0)
}

// SubsetSFNTFaceTablesAtCoordsWithLimit 复用已解析SFNT表目录并按可配置SVG解压上限执行真子集化与可选可变轴静态烘焙
// 入参: data 原始SFNT或TTC字节切片, faceIndex TTC集合零基字面索引, tables 已解析的表映射, sfntTag 子字体签名, usedRunes 需保留的Unicode码点集合, varAxes 可变字体用户空间轴坐标, maxSVGGzipBytes SVG gzip解压上限（0按表预算动态计算，负值不限）
// 返回: []byte 子集化或规范封装后的单face SFNT字节切片, error 头部格式或表区间错误
func SubsetSFNTFaceTablesAtCoordsWithLimit(data []byte, faceIndex int, tables map[string][]byte, sfntTag uint32, usedRunes map[rune]bool, varAxes map[string]float64, maxSVGGzipBytes int64) ([]byte, error) {
	if len(data) < 12 {
		return nil, fmt.Errorf("truncated SFNT header")
	}
	isTTC := string(data[:4]) == "ttcf"
	fallbackOriginal := func() ([]byte, error) {
		if !isTTC {
			return bytes.Clone(data), nil
		}
		if hasOverlappingSFNTTables(data, faceIndex) {
			return nil, fmt.Errorf("overlapping SFNT table ranges")
		}
		return assembleSFNTChecked(tables, sfntTag)
	}
	if len(tables["CFF2"]) >= 5 {
		out, cerr := subsetCFF2SFNT(tables, sfntTag, usedRunes, varAxes, maxSVGGzipBytes)
		if cerr == nil && len(out) > 0 {
			return out, nil
		}
		return fallbackOriginal()
	}
	if len(tables["CFF "]) >= 4 {
		out, cerr := subsetCFFSFNT(tables, sfntTag, usedRunes, maxSVGGzipBytes)
		if cerr == nil && len(out) > 0 {
			return out, nil
		}
		return fallbackOriginal()
	}
	if len(tables["glyf"]) == 0 && (len(tables["CBDT"]) > 0 || len(tables["sbix"]) > 0 || len(tables["SVG "]) > 0) {
		out, berr := subsetColorBitmapSFNT(tables, sfntTag, usedRunes, maxSVGGzipBytes)
		if berr == nil && len(out) > 0 {
			return out, nil
		}
		return fallbackOriginal()
	}
	out, terr := subsetTrueTypeSFNT(tables, sfntTag, usedRunes, varAxes, maxSVGGzipBytes)
	if terr == nil && len(out) > 0 {
		return out, nil
	}
	return fallbackOriginal()
}

// findFirstColorPayloadGID 在纯彩色位图或SVG源表中查找首个包含有效字形载荷的旧GID（优先.notdef即GID 0）
// 入参: tables 源字体表映射, numGlyphs 源字体总字形数
// 返回: uint16 首个有效载荷旧GID, bool 是否存在有效载荷字形
func findFirstColorPayloadGID(tables map[string][]byte, numGlyphs int) (uint16, bool) {
	if svgTbl := tables["SVG "]; len(svgTbl) >= 10 {
		docs := parseSVGTable(svgTbl)
		for _, rec := range docs {
			if rec.startGID == 0 && len(rec.data) > 0 {
				return 0, true
			}
		}
		for _, rec := range docs {
			if int(rec.startGID) < numGlyphs && len(rec.data) > 0 {
				return rec.startGID, true
			}
		}
	}
	if sbix := tables["sbix"]; len(sbix) >= 8 {
		strikes := parseSBIXTable(sbix, numGlyphs)
		for _, st := range strikes {
			for g := 0; g < st.numGlyphs && g < numGlyphs; g++ {
				if _, _, _, ok := st.lookup(uint16(g), 0); ok {
					return uint16(g), true
				}
			}
		}
	}
	if cblc, cbdt := tables["CBLC"], tables["CBDT"]; len(cblc) >= 8 && len(cbdt) >= 4 {
		strikes := parseCBLCAndCBDT(cblc, cbdt)
		for _, st := range strikes {
			for g := 0; g < numGlyphs; g++ {
				if _, _, ok := extractCBDTRawGlyph(&st, uint16(g)); ok {
					return uint16(g), true
				}
			}
		}
	}
	return 0, false
}

// subsetColorBitmapSFNT 对无矢量轮廓的纯彩色位图或SVG字体执行真子集化
// 入参: tables 源字体表映射, sfntTag SFNT签名, usedRunes 需保留的Unicode码点集合, maxSVGGzipBytes SVG gzip解压上限（0按表预算动态计算，负值不限）
// 返回: []byte 紧凑子集SFNT字节切片, error 缺失必需表或无有效彩色字形载荷错误
func subsetColorBitmapSFNT(tables map[string][]byte, sfntTag uint32, usedRunes map[rune]bool, maxSVGGzipBytes int64) ([]byte, error) {
	head := tables["head"]
	maxp := tables["maxp"]
	hhea := tables["hhea"]
	hmtx := tables["hmtx"]
	cmap := tables["cmap"]
	if len(head) < 54 || len(maxp) < 6 || len(hhea) < 36 || len(hmtx) < 4 || len(cmap) < 4 {
		return nil, fmt.Errorf("missing required color bitmap SFNT tables")
	}
	numGlyphs := int(binary.BigEndian.Uint16(maxp[4:]))
	if numGlyphs <= 0 {
		return nil, fmt.Errorf("invalid maxp numGlyphs")
	}
	numHMetrics := int(binary.BigEndian.Uint16(hhea[34:]))
	if numHMetrics <= 0 {
		numHMetrics = 1
	}
	cmapSub, symbolic := selectCmapSubtable(cmap)
	if len(cmapSub) < 4 {
		return nil, fmt.Errorf("missing usable cmap subtable")
	}
	keepSet := map[uint16]bool{0: true}
	runeToOld := make(map[uint32]uint16, len(usedRunes))
	for r, ok := range usedRunes {
		if !ok || r < 0 {
			continue
		}
		code := uint32(r)
		gid, found := lookupCmapSubtable(cmapSub, code)
		if (!found || gid == 0) && symbolic && code <= 0xFF {
			gid, found = lookupCmapSubtable(cmapSub, 0xF000+code)
		}
		if !found || gid == 0 || int(gid) >= numGlyphs {
			continue
		}
		runeToOld[code] = gid
		keepSet[gid] = true
	}
	buildTables := func() (map[string][]byte, error) {
		if sbix := tables["sbix"]; len(sbix) >= 8 {
			collectSBIXDependencies(sbix, keepSet, numGlyphs)
		}
		if gsub := tables["GSUB"]; len(gsub) >= 10 {
			collectSubsetGSUBDependencies(gsub, keepSet, numGlyphs)
		}
		if sbix := tables["sbix"]; len(sbix) >= 8 {
			collectSBIXDependencies(sbix, keepSet, numGlyphs)
		}
		oldGIDs := make([]uint16, 0, len(keepSet))
		for g := range keepSet {
			oldGIDs = append(oldGIDs, g)
		}
		slices.Sort(oldGIDs)
		oldToNew := make(map[uint16]uint16, len(oldGIDs))
		for ni, og := range oldGIDs {
			oldToNew[og] = uint16(ni)
		}
		newNum := len(oldGIDs)
		if newNum <= 0 || newNum > 0xFFFF {
			return nil, fmt.Errorf("subset glyph count %d exceeds uint16 limit", newNum)
		}
		newHmtx := make([]byte, newNum*4)
		for ni, og := range oldGIDs {
			adv, lsb := readHmtxMetric(hmtx, numHMetrics, og)
			binary.BigEndian.PutUint16(newHmtx[ni*4:], adv)
			binary.BigEndian.PutUint16(newHmtx[ni*4+2:], uint16(lsb))
		}
		newHhea := bytes.Clone(hhea)
		binary.BigEndian.PutUint16(newHhea[34:], uint16(newNum))
		newMaxp := bytes.Clone(maxp)
		binary.BigEndian.PutUint16(newMaxp[4:], uint16(newNum))
		mappings := make([]subsetRuneMapping, 0, len(runeToOld))
		for code, og := range runeToOld {
			if ng, ok := oldToNew[og]; ok && ng != 0 {
				mappings = append(mappings, subsetRuneMapping{code: code, gid: ng})
			}
		}
		sort.Slice(mappings, func(i, j int) bool { return mappings[i].code < mappings[j].code })
		newCmap := buildSubsetCmap(mappings)
		if len(newCmap) == 0 {
			return nil, fmt.Errorf("failed to build subset cmap")
		}
		outTables := make(map[string][]byte, 16)
		outTables["head"] = bytes.Clone(head)
		outTables["hhea"] = newHhea
		outTables["maxp"] = newMaxp
		outTables["hmtx"] = newHmtx
		outTables["cmap"] = newCmap
		for _, tag := range []string{"OS/2", "name"} {
			if raw, ok := tables[tag]; ok && len(raw) > 0 {
				outTables[tag] = bytes.Clone(raw)
			}
		}
		if post, ok := tables["post"]; ok && len(post) >= 32 {
			newPost := bytes.Clone(post[:32])
			binary.BigEndian.PutUint32(newPost[0:4], 0x00030000)
			outTables["post"] = newPost
		}
		subsetVerticalTables(tables, oldGIDs, oldToNew, nil, nil, outTables)
		subsetOptionalLayoutAndColorTables(tables, numGlyphs, oldGIDs, oldToNew, false, nil, outTables, maxSVGGzipBytes)
		return outTables, nil
	}
	hasPayload := func(out map[string][]byte) bool {
		return len(out["SVG "]) > 0 || len(out["sbix"]) > 0 || (len(out["CBLC"]) > 0 && len(out["CBDT"]) > 0)
	}
	outTables, err := buildTables()
	if err != nil {
		return nil, err
	}
	if !hasPayload(outTables) {
		if fbGID, ok := findFirstColorPayloadGID(tables, numGlyphs); ok && !keepSet[fbGID] {
			keepSet[fbGID] = true
			outTables, err = buildTables()
			if err != nil {
				return nil, err
			}
		}
	}
	if !hasPayload(outTables) {
		return nil, fmt.Errorf("color bitmap subset has no glyph payload")
	}
	return assembleSFNTChecked(outTables, sfntTag)
}

// subsetTrueTypeSFNT 对TrueType轮廓字体（含GSUB/GPOS/COLR v0/fvar+gvar静态烘焙）执行真子集化
// 入参: tables 源字体表映射, sfntTag SFNT签名, usedRunes 需保留的Unicode码点集合, varAxes 可变字体用户空间轴坐标, maxSVGGzipBytes SVG gzip解压上限（0按表预算动态计算，负值不限）
// 返回: []byte 紧凑子集TTF字节切片, error 格式或缺失必需表错误
func subsetTrueTypeSFNT(tables map[string][]byte, sfntTag uint32, usedRunes map[rune]bool, varAxes map[string]float64, maxSVGGzipBytes int64) ([]byte, error) {
	head := tables["head"]
	maxp := tables["maxp"]
	hhea := tables["hhea"]
	hmtx := tables["hmtx"]
	glyf := tables["glyf"]
	locaRaw := tables["loca"]
	cmap := tables["cmap"]
	if len(head) < 54 || len(maxp) < 6 || len(hhea) < 36 || len(hmtx) < 4 || len(glyf) == 0 || len(locaRaw) == 0 || len(cmap) < 4 {
		return nil, fmt.Errorf("missing required TrueType tables")
	}
	numGlyphs := int(binary.BigEndian.Uint16(maxp[4:]))
	if numGlyphs <= 0 {
		return nil, fmt.Errorf("invalid maxp numGlyphs")
	}
	indexToLocFmt := int16(binary.BigEndian.Uint16(head[50:]))
	numHMetrics := int(binary.BigEndian.Uint16(hhea[34:]))
	if numHMetrics <= 0 {
		numHMetrics = 1
	}
	loca := parseLoca(locaRaw, numGlyphs, indexToLocFmt, len(glyf))
	cmapSub, symbolic := selectCmapSubtable(cmap)
	if len(cmapSub) < 4 {
		return nil, fmt.Errorf("missing usable cmap subtable")
	}
	isVar := len(tables["fvar"]) >= 16
	var variation *sfntVariation
	var varCoords []float64
	var sfView *sfntFace
	if isVar {
		variation = parseSFNTVariation(tables, numGlyphs)
		if variation != nil && len(varAxes) > 0 {
			varCoords, _ = variation.normalizeCoords(varAxes)
			if len(varCoords) > 0 {
				sfView = &sfntFace{
					numHMetrics: numHMetrics,
					glyf:        glyf,
					locaRaw:     locaRaw,
					locaShort:   indexToLocFmt == 0,
					locaCount:   calcLocaCount(locaRaw, numGlyphs, indexToLocFmt),
					hmtx:        hmtx,
				}
			}
		}
	}
	keepSet := map[uint16]bool{0: true}
	runeToOld := make(map[uint32]uint16, len(usedRunes))
	for r, ok := range usedRunes {
		if !ok || r < 0 {
			continue
		}
		code := uint32(r)
		gid, found := lookupCmapSubtable(cmapSub, code)
		if (!found || gid == 0) && symbolic && code <= 0xFF {
			gid, found = lookupCmapSubtable(cmapSub, 0xF000+code)
		}
		if !found || gid == 0 || int(gid) >= numGlyphs {
			continue
		}
		runeToOld[code] = gid
		keepSet[gid] = true
	}
	if colr := tables["COLR"]; len(colr) >= 14 {
		collectCOLRDependencies(colr, keepSet, numGlyphs)
	}
	if sbix := tables["sbix"]; len(sbix) >= 8 {
		collectSBIXDependencies(sbix, keepSet, numGlyphs)
	}
	if gsub := tables["GSUB"]; len(gsub) >= 10 {
		collectSubsetGSUBDependencies(gsub, keepSet, numGlyphs)
	}
	if colr := tables["COLR"]; len(colr) >= 14 {
		collectCOLRDependencies(colr, keepSet, numGlyphs)
	}
	if sbix := tables["sbix"]; len(sbix) >= 8 {
		collectSBIXDependencies(sbix, keepSet, numGlyphs)
	}
	queue := make([]uint16, 0, len(keepSet))
	for gid := range keepSet {
		queue = append(queue, gid)
	}
	for headIdx := 0; headIdx < len(queue); headIdx++ {
		gid := queue[headIdx]
		for _, subGID := range collectCompositeComponentGIDs(glyf, loca, gid) {
			if int(subGID) < numGlyphs && !keepSet[subGID] {
				keepSet[subGID] = true
				queue = append(queue, subGID)
			}
		}
	}
	oldGIDs := make([]uint16, 0, len(keepSet))
	for gid := range keepSet {
		oldGIDs = append(oldGIDs, gid)
	}
	slices.Sort(oldGIDs)
	oldToNew := make(map[uint16]uint16, len(oldGIDs))
	for newIdx, oldGID := range oldGIDs {
		oldToNew[oldGID] = uint16(newIdx)
	}
	newNumGlyphs := len(oldGIDs)
	if newNumGlyphs <= 0 || newNumGlyphs > 0xFFFF {
		return nil, fmt.Errorf("subset glyph count %d exceeds uint16 limit", newNumGlyphs)
	}
	bakeGvar := variation != nil && variation.gvar != nil && len(varCoords) > 0
	glyfBudget := subsetTableByteBudget(len(glyf))
	initCap := newNumGlyphs*128 + 64
	if uint64(initCap) > glyfBudget {
		initCap = int(min(glyfBudget, uint64(1<<20)))
	}
	newGlyf := make([]byte, 0, initCap)
	newLocaOffs := make([]uint32, newNumGlyphs+1)
	var bakedXMin []int16
	var hasBakedXMin []bool
	var subLSBShifts map[uint16]float64
	if bakeGvar {
		bakedXMin = make([]int16, newNumGlyphs)
		hasBakedXMin = make([]bool, newNumGlyphs)
		subLSBShifts = make(map[uint16]float64, newNumGlyphs)
		for _, og := range oldGIDs {
			if sh := variation.gvar.glyphLSBShift(glyf, loca, og, varCoords); sh != 0 {
				subLSBShifts[og] = sh
			}
		}
	}
	for newIdx, oldGID := range oldGIDs {
		if uint64(len(newGlyf)) > 0xFFFFFFFF {
			return nil, fmt.Errorf("subset glyf table exceeds uint32 offset limit")
		}
		newLocaOffs[newIdx] = uint32(len(newGlyf))
		if int(oldGID)+1 >= len(loca) {
			continue
		}
		start := loca[oldGID]
		end := loca[oldGID+1]
		if end <= start || uint64(end) > uint64(len(glyf)) {
			continue
		}
		var raw []byte
		if bakeGvar {
			var berr error
			raw, berr = bakeTrueTypeGlyph(glyf[start:end], oldGID, variation.gvar, varCoords, oldToNew, subLSBShifts)
			if berr != nil {
				return nil, berr
			}
			if len(raw) >= 10 && int16(binary.BigEndian.Uint16(raw[0:2])) > 0 {
				bakedXMin[newIdx] = int16(binary.BigEndian.Uint16(raw[2:4]))
				hasBakedXMin[newIdx] = true
			}
		} else {
			raw = bytes.Clone(glyf[start:end])
			if len(raw) >= 10 && int16(binary.BigEndian.Uint16(raw[0:2])) < 0 {
				remapCompositeGlyphGIDs(raw[10:], oldToNew)
			}
		}
		alignedAdd := (uint64(len(raw)) + 3) &^ 3
		curLen := uint64(len(newGlyf))
		if alignedAdd > glyfBudget || curLen > glyfBudget-alignedAdd || curLen+alignedAdd > 0xFFFFFFFF || curLen+alignedAdd > uint64(math.MaxInt) {
			return nil, fmt.Errorf("subset glyf table exceeds size limit")
		}
		newGlyf = append(newGlyf, raw...)
		for len(newGlyf)&3 != 0 {
			newGlyf = append(newGlyf, 0)
		}
	}
	if uint64(len(newGlyf)) > 0xFFFFFFFF {
		return nil, fmt.Errorf("subset glyf table exceeds uint32 offset limit")
	}
	newLocaOffs[newNumGlyphs] = uint32(len(newGlyf))
	if bakeGvar {
		recomputeBakedCompositeBBoxes(newGlyf, newLocaOffs, bakedXMin, hasBakedXMin)
	}
	if len(newGlyf) == 0 {
		newGlyf = []byte{0, 0, 0, 0}
	}
	newIndexToLocFmt := int16(1)
	if len(newGlyf) <= 0x1FFFE && len(newGlyf)%2 == 0 {
		newIndexToLocFmt = 0
	}
	var newLoca []byte
	if newIndexToLocFmt == 0 {
		newLoca = make([]byte, len(newLocaOffs)*2)
		for i, off := range newLocaOffs {
			binary.BigEndian.PutUint16(newLoca[i*2:], uint16(off/2))
		}
	} else {
		newLoca = make([]byte, len(newLocaOffs)*4)
		for i, off := range newLocaOffs {
			binary.BigEndian.PutUint32(newLoca[i*4:], off)
		}
	}
	newHmtx := make([]byte, newNumGlyphs*4)
	for newIdx, oldGID := range oldGIDs {
		adv, lsb := readHmtxMetric(hmtx, numHMetrics, oldGID)
		if variation != nil && len(varCoords) > 0 {
			d := variation.advanceDelta(sfView, oldGID, varCoords)
			v := int(adv) + int(math.Round(d))
			if v < 0 {
				v = 0
			}
			if v > 0xFFFF {
				v = 0xFFFF
			}
			adv = uint16(v)
			if ld, ok := variation.lsbDeltaForGlyph(sfView, oldGID, varCoords); ok {
				lv := int(lsb) + int(math.Round(ld))
				if lv < -32768 {
					lv = -32768
				}
				if lv > 32767 {
					lv = 32767
				}
				lsb = int16(lv)
			} else if bakeGvar && hasBakedXMin[newIdx] {
				lsb = bakedXMin[newIdx]
			}
		}
		binary.BigEndian.PutUint16(newHmtx[newIdx*4:], adv)
		binary.BigEndian.PutUint16(newHmtx[newIdx*4+2:], uint16(lsb))
	}
	newHead := bytes.Clone(head)
	binary.BigEndian.PutUint16(newHead[50:], uint16(newIndexToLocFmt))
	newHhea := bytes.Clone(hhea)
	binary.BigEndian.PutUint16(newHhea[34:], uint16(newNumGlyphs))
	newMaxp := bytes.Clone(maxp)
	binary.BigEndian.PutUint16(newMaxp[4:], uint16(newNumGlyphs))
	mappings := make([]subsetRuneMapping, 0, len(runeToOld))
	for code, oldGID := range runeToOld {
		if newGID, ok := oldToNew[oldGID]; ok && newGID != 0 {
			mappings = append(mappings, subsetRuneMapping{code: code, gid: newGID})
		}
	}
	sort.Slice(mappings, func(i, j int) bool { return mappings[i].code < mappings[j].code })
	newCmap := buildSubsetCmap(mappings)
	if len(newCmap) == 0 {
		return nil, fmt.Errorf("failed to build subset cmap")
	}
	outTables := make(map[string][]byte, 18)
	outTables["head"] = newHead
	outTables["hhea"] = newHhea
	outTables["maxp"] = newMaxp
	outTables["hmtx"] = newHmtx
	outTables["loca"] = newLoca
	outTables["glyf"] = newGlyf
	outTables["cmap"] = newCmap
	for _, tag := range []string{"OS/2", "name", "gasp"} {
		if raw, ok := tables[tag]; ok && len(raw) > 0 {
			outTables[tag] = bytes.Clone(raw)
		}
	}
	if !bakeGvar {
		for _, tag := range []string{"cvt ", "fpgm", "prep"} {
			if raw, ok := tables[tag]; ok && len(raw) > 0 {
				outTables[tag] = bytes.Clone(raw)
			}
		}
	}
	if post, ok := tables["post"]; ok && len(post) >= 32 {
		newPost := bytes.Clone(post[:32])
		binary.BigEndian.PutUint32(newPost[0:4], 0x00030000)
		outTables["post"] = newPost
	}
	subsetVerticalTables(tables, oldGIDs, oldToNew, variation, varCoords, outTables)
	bakeStaticVar := isVar && len(varAxes) > 0
	if isVar && !bakeStaticVar {
		subsetDynamicVariableTables(tables, numGlyphs, oldGIDs, outTables)
	}
	subsetOptionalLayoutAndColorTables(tables, numGlyphs, oldGIDs, oldToNew, bakeStaticVar, varCoords, outTables, maxSVGGzipBytes)
	return assembleSFNTChecked(outTables, sfntTag)
}

// encodeSubsetDeltaSetIndexMap 将按新GID排列的(outer,inner)对编码为紧凑OpenType DeltaSetIndexMap Format 0或Format 1
// 入参: pairs 每个新GID对应的(outerIndex, innerIndex)数组
// 返回: []byte 编码后的DeltaSetIndexMap字节切片
func encodeSubsetDeltaSetIndexMap(pairs [][2]uint32) []byte {
	if len(pairs) == 0 {
		return nil
	}
	maxInner := uint32(0)
	for _, p := range pairs {
		if p[1] > maxInner {
			maxInner = p[1]
		}
	}
	innerBits := uint(1)
	for innerBits < 16 && (uint32(1)<<innerBits)-1 < maxInner {
		innerBits++
	}
	maxVal := uint32(0)
	for _, p := range pairs {
		v := (p[0] << innerBits) | p[1]
		if v > maxVal {
			maxVal = v
		}
	}
	entryBytes := 1
	switch {
	case maxVal > 0xFFFFFF:
		entryBytes = 4
	case maxVal > 0xFFFF:
		entryBytes = 3
	case maxVal > 0xFF:
		entryBytes = 2
	}
	entryFmt := byte(((entryBytes - 1) << 4) | int(innerBits-1))
	format := byte(0)
	hdrLen := 4
	if len(pairs) > 0xFFFF {
		format = 1
		hdrLen = 6
	}
	out := make([]byte, hdrLen+len(pairs)*entryBytes)
	out[0] = format
	out[1] = entryFmt
	if format == 0 {
		binary.BigEndian.PutUint16(out[2:4], uint16(len(pairs)))
	} else {
		binary.BigEndian.PutUint32(out[2:6], uint32(len(pairs)))
	}
	pos := hdrLen
	for _, p := range pairs {
		v := (p[0] << innerBits) | p[1]
		for k := entryBytes - 1; k >= 0; k-- {
			out[pos] = byte(v >> (uint(k) * 8))
			pos++
		}
	}
	return out
}

// subsetGvarTable 按保留GID裁剪gvar字形轮廓变体数据并重建紧凑偏移索引（保留共享元组与多轴能力）
// 入参: gvarRaw 原gvar表原始字节切片, origNumGlyphs 源字体总字形数, oldGIDs 升序保留旧GID列表
// 返回: []byte 裁剪重建后的gvar表字节切片，格式无效返回nil
func subsetGvarTable(gvarRaw []byte, origNumGlyphs int, oldGIDs []uint16) []byte {
	gv := parseGvarTable(gvarRaw, origNumGlyphs)
	if gv == nil || len(oldGIDs) == 0 || len(oldGIDs) > 0xFFFF {
		return nil
	}
	newNum := len(oldGIDs)
	sharedCount := int(binary.BigEndian.Uint16(gvarRaw[6:8]))
	sharedOff := uint64(binary.BigEndian.Uint32(gvarRaw[8:12]))
	var sharedBytes []byte
	sharedSize := uint64(sharedCount) * uint64(gv.axisCount) * 2
	if sharedCount > 0 && sharedOff >= 20 && sharedOff+sharedSize <= uint64(len(gvarRaw)) {
		sharedBytes = bytes.Clone(gvarRaw[sharedOff : sharedOff+sharedSize])
	} else {
		sharedCount = 0
	}
	gvarBudget := subsetTableByteBudget(len(gvarRaw))
	var glyphDataBuf bytes.Buffer
	offs := make([]uint32, newNum+1)
	for newIdx, oldG := range oldGIDs {
		if uint64(glyphDataBuf.Len()) > 0xFFFFFFFF {
			return nil
		}
		offs[newIdx] = uint32(glyphDataBuf.Len())
		if int(oldG)+1 < len(gv.offsets) {
			st := uint64(gv.offsets[oldG])
			ed := uint64(gv.offsets[oldG+1])
			if ed > st && ed <= uint64(len(gv.data)) {
				recLen := ed - st
				if recLen&1 != 0 {
					recLen++
				}
				curLen := uint64(glyphDataBuf.Len())
				if recLen > gvarBudget || curLen > gvarBudget-recLen || curLen+recLen > 0xFFFFFFFF {
					return nil
				}
				glyphDataBuf.Write(gv.data[st:ed])
				if glyphDataBuf.Len()&1 != 0 {
					glyphDataBuf.WriteByte(0)
				}
			}
		}
	}
	if uint64(glyphDataBuf.Len()) > 0xFFFFFFFF {
		return nil
	}
	offs[newNum] = uint32(glyphDataBuf.Len())
	longOffs := glyphDataBuf.Len() > 0x1FFFE
	offTableLen := (newNum + 1) * 2
	flags := uint16(0)
	if longOffs {
		offTableLen = (newNum + 1) * 4
		flags = 1
	}
	newSharedOff64 := uint64(20) + uint64(offTableLen)
	newDataArrOff64 := newSharedOff64 + uint64(len(sharedBytes))
	totalOut64 := newDataArrOff64 + uint64(glyphDataBuf.Len())
	if newDataArrOff64 > 0xFFFFFFFF || totalOut64 > gvarBudget || totalOut64 > 0xFFFFFFFF || totalOut64 > uint64(math.MaxInt) {
		return nil
	}
	newSharedOff := int(newSharedOff64)
	newDataArrOff := int(newDataArrOff64)
	out := make([]byte, int(totalOut64))
	binary.BigEndian.PutUint16(out[0:2], 1)
	binary.BigEndian.PutUint16(out[2:4], 0)
	binary.BigEndian.PutUint16(out[4:6], uint16(gv.axisCount))
	binary.BigEndian.PutUint16(out[6:8], uint16(sharedCount))
	binary.BigEndian.PutUint32(out[8:12], uint32(newSharedOff))
	binary.BigEndian.PutUint16(out[12:14], uint16(newNum))
	binary.BigEndian.PutUint16(out[14:16], flags)
	binary.BigEndian.PutUint32(out[16:20], uint32(newDataArrOff))
	if longOffs {
		for i, off := range offs {
			binary.BigEndian.PutUint32(out[20+i*4:], off)
		}
	} else {
		for i, off := range offs {
			binary.BigEndian.PutUint16(out[20+i*2:], uint16(off/2))
		}
	}
	if len(sharedBytes) > 0 {
		copy(out[newSharedOff:], sharedBytes)
	}
	copy(out[newDataArrOff:], glyphDataBuf.Bytes())
	return out
}

// subsetMetricsVarTable 按保留GID裁剪HVAR或VVAR度量变化表并重建紧凑DeltaSetIndexMap（保留ItemVariationStore）
// 入参: raw 原HVAR或VVAR表字节切片, isVVAR true表示VVAR(24字节头)false表示HVAR(20字节头), oldGIDs 升序保留旧GID列表
// 返回: []byte 重建后的HVAR或VVAR表字节切片，格式无效返回nil
func subsetMetricsVarTable(raw []byte, isVVAR bool, oldGIDs []uint16) []byte {
	hdrLen := 20
	if isVVAR {
		hdrLen = 24
	}
	if len(raw) < hdrLen || binary.BigEndian.Uint16(raw[0:2]) != 1 || len(oldGIDs) == 0 {
		return nil
	}
	ivsOff := uint64(binary.BigEndian.Uint32(raw[4:8]))
	if ivsOff == 0 || ivsOff >= uint64(len(raw)) || parseItemVariationStore(raw[ivsOff:]) == nil {
		return nil
	}
	ivsBytes := extractItemVariationStoreSlice(raw[ivsOff:])
	remapMap := func(mapOff uint64, identityIfNil bool) []byte {
		var m *deltaSetIndexMap
		if mapOff > 0 && mapOff < uint64(len(raw)) {
			m = parseDeltaSetIndexMap(raw[mapOff:])
		}
		if m == nil && !identityIfNil {
			return nil
		}
		pairs := make([][2]uint32, len(oldGIDs))
		for i, og := range oldGIDs {
			if m != nil {
				outer, inner, ok := m.lookup(int(og))
				if ok {
					pairs[i] = [2]uint32{uint32(outer), uint32(inner)}
				}
			} else {
				pairs[i] = [2]uint32{0, uint32(og)}
			}
		}
		return encodeSubsetDeltaSetIndexMap(pairs)
	}
	advMapBytes := remapMap(uint64(binary.BigEndian.Uint32(raw[8:12])), true)
	sb1MapBytes := remapMap(uint64(binary.BigEndian.Uint32(raw[12:16])), false)
	sb2MapBytes := remapMap(uint64(binary.BigEndian.Uint32(raw[16:20])), false)
	var vOrgMapBytes []byte
	if isVVAR {
		vOrgMapBytes = remapMap(uint64(binary.BigEndian.Uint32(raw[20:24])), false)
	}
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint16(hdr[0:2], 1)
	binary.BigEndian.PutUint16(hdr[2:4], 0)
	var body bytes.Buffer
	align4 := func() {
		for (hdrLen+body.Len())&3 != 0 {
			body.WriteByte(0)
		}
	}
	binary.BigEndian.PutUint32(hdr[4:8], uint32(hdrLen+body.Len()))
	body.Write(ivsBytes)
	if len(advMapBytes) > 0 {
		align4()
		binary.BigEndian.PutUint32(hdr[8:12], uint32(hdrLen+body.Len()))
		body.Write(advMapBytes)
	}
	if len(sb1MapBytes) > 0 {
		align4()
		binary.BigEndian.PutUint32(hdr[12:16], uint32(hdrLen+body.Len()))
		body.Write(sb1MapBytes)
	}
	if len(sb2MapBytes) > 0 {
		align4()
		binary.BigEndian.PutUint32(hdr[16:20], uint32(hdrLen+body.Len()))
		body.Write(sb2MapBytes)
	}
	if isVVAR && len(vOrgMapBytes) > 0 {
		align4()
		binary.BigEndian.PutUint32(hdr[20:24], uint32(hdrLen+body.Len()))
		body.Write(vOrgMapBytes)
	}
	return append(hdr, body.Bytes()...)
}

// extractItemVariationStoreSlice 计算ItemVariationStore的实际占用字节长度并返回独立切片副本
// 入参: data 从ItemVariationStore起始处截取的字节切片
// 返回: []byte 精确裁剪或全量拷贝的ItemVariationStore字节切片
func extractItemVariationStoreSlice(data []byte) []byte {
	if len(data) < 8 || binary.BigEndian.Uint16(data[0:2]) != 1 {
		return bytes.Clone(data)
	}
	regOff := uint64(binary.BigEndian.Uint32(data[2:6]))
	dataCount := int(binary.BigEndian.Uint16(data[6:8]))
	maxEnd := uint64(8) + uint64(dataCount)*4
	if regOff > 0 && regOff+4 <= uint64(len(data)) {
		axisCount := uint64(binary.BigEndian.Uint16(data[regOff : regOff+2]))
		regCount := uint64(binary.BigEndian.Uint16(data[regOff+2 : regOff+4]))
		regStride := axisCount * 6
		avail := uint64(len(data)) - (regOff + 4)
		if regStride == 0 || regCount <= avail/regStride {
			end := regOff + 4 + regCount*regStride
			if end > maxEnd {
				maxEnd = end
			}
		}
	}
	for i := 0; i < dataCount && 8+i*4+4 <= len(data); i++ {
		dOff := uint64(binary.BigEndian.Uint32(data[8+i*4 : 12+i*4]))
		if dOff == 0 || dOff+6 > uint64(len(data)) {
			continue
		}
		itemCount := uint64(binary.BigEndian.Uint16(data[dOff : dOff+2]))
		wordDeltaCount := binary.BigEndian.Uint16(data[dOff+2 : dOff+4])
		regIdxCount := uint64(binary.BigEndian.Uint16(data[dOff+4 : dOff+6]))
		shortCount := uint64(wordDeltaCount & varItemDataShortMask)
		if shortCount > regIdxCount {
			continue
		}
		headerEnd := dOff + 6 + regIdxCount*2
		if headerEnd < dOff || headerEnd > uint64(len(data)) {
			continue
		}
		var rowBytes uint64
		if wordDeltaCount&varItemDataLongWords != 0 {
			rowBytes = shortCount*4 + (regIdxCount-shortCount)*2
		} else {
			rowBytes = shortCount*2 + (regIdxCount - shortCount)
		}
		avail := uint64(len(data)) - headerEnd
		if rowBytes > 0 && itemCount > avail/rowBytes {
			continue
		}
		end := headerEnd + itemCount*rowBytes
		if end > maxEnd {
			maxEnd = end
		}
	}
	if maxEnd > uint64(len(data)) {
		maxEnd = uint64(len(data))
	}
	return bytes.Clone(data[:maxEnd])
}

// subsetDynamicVariableTables 在未指定固定烘焙轴坐标时保留fvar/avar/MVAR并按保留GID裁剪gvar/HVAR/VVAR表
// 入参: tables 源字体表映射, origNumGlyphs 源字体总字形数, oldGIDs 升序保留旧GID列表, outTables 目标输出表映射
func subsetDynamicVariableTables(tables map[string][]byte, origNumGlyphs int, oldGIDs []uint16, outTables map[string][]byte) {
	if len(tables["fvar"]) < 16 {
		return
	}
	outTables["fvar"] = bytes.Clone(tables["fvar"])
	if raw := tables["avar"]; len(raw) >= 8 {
		outTables["avar"] = bytes.Clone(raw)
	}
	if raw := tables["MVAR"]; len(raw) >= 12 {
		outTables["MVAR"] = bytes.Clone(raw)
	}
	if raw := tables["gvar"]; len(raw) >= 20 {
		if sub := subsetGvarTable(raw, origNumGlyphs, oldGIDs); len(sub) > 0 {
			outTables["gvar"] = sub
		}
	}
	if raw := tables["HVAR"]; len(raw) >= 20 {
		if sub := subsetMetricsVarTable(raw, false, oldGIDs); len(sub) > 0 {
			outTables["HVAR"] = sub
		}
	}
	if raw := tables["VVAR"]; len(raw) >= 24 {
		if sub := subsetMetricsVarTable(raw, true, oldGIDs); len(sub) > 0 {
			outTables["VVAR"] = sub
		}
	}
}

// bakeTrueTypeGlyph 对单个TrueType简单或复合字形应用gvar坐标插值并重新编码为静态字形字节（复合字形同步重映射GID）
// 入参: raw 原始glyf字形字节, oldGID 源字形编号, gvar gvar表, coords 归一化轴坐标, oldToNew 旧GID到新GID映射, subLSBShifts 子组件静态化扣减的左幽灵点偏移表
// 返回: []byte 静态烘焙后的TrueType字形字节切片, error 编码越界错误
func bakeTrueTypeGlyph(raw []byte, oldGID uint16, gvar *gvarTable, coords []float64, oldToNew map[uint16]uint16, subLSBShifts map[uint16]float64) ([]byte, error) {
	if len(raw) < 10 {
		return bytes.Clone(raw), nil
	}
	nc := int(int16(binary.BigEndian.Uint16(raw[0:2])))
	if nc > 0 {
		var budget ttBudget
		pts, endPts, err := decodeSimpleGlyph(raw, nc, &budget)
		if err != nil {
			return bytes.Clone(raw), nil
		}
		gvar.applySimpleDeltas(oldGID, pts, endPts, coords)
		return encodeTrueTypeSimpleGlyph(pts, endPts)
	}
	if nc < 0 {
		return bakeCompositeGlyphWithSubShifts(raw, oldGID, gvar, coords, oldToNew, subLSBShifts), nil
	}
	return bytes.Clone(raw), nil
}

// encodeTrueTypeSimpleGlyph 将点列与轮廓终点重新编码为紧凑规范的TrueType简单字形（指令清零，防单步坐标差int16回绕）
// 入参: pts 轮廓点列, endPts 各轮廓终点索引
// 返回: []byte TrueType简单字形原始字节切片, error 单步坐标差无法安全表示错误
func encodeTrueTypeSimpleGlyph(pts []ttPoint, endPts []int) ([]byte, error) {
	if len(pts) == 0 || len(endPts) == 0 {
		return nil, nil
	}
	clampI16 := func(v float64) int16 {
		r := int(math.Round(v))
		if r < -32768 {
			return -32768
		}
		if r > 32767 {
			return 32767
		}
		return int16(r)
	}
	outPts := make([]ttPoint, 0, len(pts))
	outEndPts := make([]int, 0, len(endPts))
	prevX, prevY := int32(0), int32(0)
	cStart := 0
	for _, cEnd := range endPts {
		if cEnd >= len(pts) {
			cEnd = len(pts) - 1
		}
		if cEnd < cStart {
			continue
		}
		for i := cStart; i <= cEnd; i++ {
			x := int32(clampI16(pts[i].x))
			y := int32(clampI16(pts[i].y))
			dx := x - prevX
			dy := y - prevY
			if dx < -32768 || dx > 32767 || dy < -32768 || dy > 32767 {
				if i == cStart || pts[i-1].onCurve != pts[i].onCurve {
					return nil, fmt.Errorf("TrueType simple glyph delta (%d,%d) exceeds int16 range", dx, dy)
				}
				if pts[i].onCurve {
					steps := int32(2)
					if dx < -65534 || dx > 65534 || dy < -65534 || dy > 65534 {
						steps = 3
					}
					for s := int32(1); s < steps; s++ {
						sx := prevX + (dx*s)/steps
						sy := prevY + (dy*s)/steps
						outPts = append(outPts, ttPoint{x: float64(sx), y: float64(sy), onCurve: true})
					}
				} else {
					midX := (prevX + x) / 2
					midY := (prevY + y) / 2
					if midX-prevX < -32768 || midX-prevX > 32767 || x-midX < -32768 || x-midX > 32767 || midY-prevY < -32768 || midY-prevY > 32767 || y-midY < -32768 || y-midY > 32767 {
						return nil, fmt.Errorf("TrueType simple glyph split delta exceeds int16 range")
					}
					outPts = append(outPts, ttPoint{x: float64(midX), y: float64(midY), onCurve: true})
				}
			}
			outPts = append(outPts, ttPoint{x: float64(x), y: float64(y), onCurve: pts[i].onCurve})
			prevX, prevY = x, y
		}
		outEndPts = append(outEndPts, len(outPts)-1)
		cStart = cEnd + 1
	}
	n := len(outPts)
	if n == 0 || len(outEndPts) == 0 || n > 0xFFFF || len(outEndPts) > 0x7FFF {
		return nil, fmt.Errorf("TrueType simple glyph point or contour count out of range")
	}
	xs := make([]int16, n)
	ys := make([]int16, n)
	minX, maxX := int16(outPts[0].x), int16(outPts[0].x)
	minY, maxY := int16(outPts[0].y), int16(outPts[0].y)
	for i, p := range outPts {
		x, y := int16(p.x), int16(p.y)
		xs[i], ys[i] = x, y
		if x < minX {
			minX = x
		}
		if x > maxX {
			maxX = x
		}
		if y < minY {
			minY = y
		}
		if y > maxY {
			maxY = y
		}
	}
	flags := make([]byte, n)
	var xBuf, yBuf bytes.Buffer
	var tmp [2]byte
	prevX, prevY = 0, 0
	for i := 0; i < n; i++ {
		var f byte
		if outPts[i].onCurve {
			f |= 0x01
		}
		dx := int32(xs[i]) - prevX
		prevX = int32(xs[i])
		if dx < -32768 || dx > 32767 {
			return nil, fmt.Errorf("TrueType simple glyph dx %d out of int16 range", dx)
		}
		switch {
		case dx == 0:
			f |= 0x10
		case dx >= -255 && dx <= 255:
			f |= 0x02
			if dx > 0 {
				f |= 0x10
				xBuf.WriteByte(byte(dx))
			} else {
				xBuf.WriteByte(byte(-dx))
			}
		default:
			binary.BigEndian.PutUint16(tmp[:], uint16(int16(dx)))
			xBuf.Write(tmp[:])
		}
		dy := int32(ys[i]) - prevY
		prevY = int32(ys[i])
		if dy < -32768 || dy > 32767 {
			return nil, fmt.Errorf("TrueType simple glyph dy %d out of int16 range", dy)
		}
		switch {
		case dy == 0:
			f |= 0x20
		case dy >= -255 && dy <= 255:
			f |= 0x04
			if dy > 0 {
				f |= 0x20
				yBuf.WriteByte(byte(dy))
			} else {
				yBuf.WriteByte(byte(-dy))
			}
		default:
			binary.BigEndian.PutUint16(tmp[:], uint16(int16(dy)))
			yBuf.Write(tmp[:])
		}
		flags[i] = f
	}
	var flagBuf bytes.Buffer
	for i := 0; i < n; {
		f := flags[i]
		run := 1
		for i+run < n && flags[i+run] == f && run < 256 {
			run++
		}
		if run >= 3 {
			flagBuf.WriteByte(f | 0x08)
			flagBuf.WriteByte(byte(run - 1))
		} else {
			for k := 0; k < run; k++ {
				flagBuf.WriteByte(f)
			}
		}
		i += run
	}
	var out bytes.Buffer
	writeU16 := func(v uint16) {
		binary.BigEndian.PutUint16(tmp[:], v)
		out.Write(tmp[:])
	}
	writeU16(uint16(len(outEndPts)))
	writeU16(uint16(minX))
	writeU16(uint16(minY))
	writeU16(uint16(maxX))
	writeU16(uint16(maxY))
	for _, ep := range outEndPts {
		writeU16(uint16(ep))
	}
	writeU16(0)
	out.Write(flagBuf.Bytes())
	out.Write(xBuf.Bytes())
	out.Write(yBuf.Bytes())
	return out.Bytes(), nil
}

// bakeCompositeGlyph 对复合字形组件应用gvar平移增量、展开SCALED_COMPONENT_OFFSET、清除复合指令并重映射组件GID
// 入参: raw 原始复合字形字节, oldGID 源字形编号, gvar gvar表, coords 归一化轴坐标, oldToNew 旧GID到新GID映射
// 返回: []byte 烘焙并重映射后的复合字形字节切片
func bakeCompositeGlyph(raw []byte, oldGID uint16, gvar *gvarTable, coords []float64, oldToNew map[uint16]uint16) []byte {
	return bakeCompositeGlyphWithSubShifts(raw, oldGID, gvar, coords, oldToNew, nil)
}

// bakeCompositeGlyphWithSubShifts 对复合字形组件展开SCALED_COMPONENT_OFFSET、叠加gvar平移增量与子组件左幽灵点补偿并重映射GID
// 入参: raw 原始复合字形字节, oldGID 源字形编号, gvar gvar表, coords 归一化轴坐标, oldToNew 旧GID到新GID映射, subLSBShifts 子组件静态化扣减的左幽灵点偏移表
// 返回: []byte 烘焙并重映射后的复合字形字节切片
func bakeCompositeGlyphWithSubShifts(raw []byte, oldGID uint16, gvar *gvarTable, coords []float64, oldToNew map[uint16]uint16, subLSBShifts map[uint16]float64) []byte {
	comp := raw[10:]
	compCnt := 0
	for pos := 0; pos+4 <= len(comp); {
		flags := binary.BigEndian.Uint16(comp[pos:])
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
		compCnt++
		if flags&0x0020 == 0 {
			break
		}
	}
	var deltas [][2]float64
	if d, _, ok := gvar.compositeDeltas(oldGID, compCnt, coords); ok {
		deltas = d
	}
	var out bytes.Buffer
	out.Write(raw[:10])
	var tmp [2]byte
	writeU16 := func(v uint16) {
		binary.BigEndian.PutUint16(tmp[:], v)
		out.Write(tmp[:])
	}
	pos := 0
	compIdx := 0
	for pos+4 <= len(comp) {
		flags := binary.BigEndian.Uint16(comp[pos:])
		oldSub := binary.BigEndian.Uint16(comp[pos+2:])
		pos += 4
		var arg1, arg2 int
		if flags&0x0001 != 0 {
			if pos+4 > len(comp) {
				break
			}
			if flags&0x0002 != 0 {
				arg1 = int(int16(binary.BigEndian.Uint16(comp[pos:])))
				arg2 = int(int16(binary.BigEndian.Uint16(comp[pos+2:])))
			} else {
				arg1 = int(binary.BigEndian.Uint16(comp[pos:]))
				arg2 = int(binary.BigEndian.Uint16(comp[pos+2:]))
			}
			pos += 4
		} else {
			if pos+2 > len(comp) {
				break
			}
			if flags&0x0002 != 0 {
				arg1 = int(int8(comp[pos]))
				arg2 = int(int8(comp[pos+1]))
			} else {
				arg1 = int(comp[pos])
				arg2 = int(comp[pos+1])
			}
			pos += 2
		}
		var matRaw []byte
		m00, m01, m10, m11 := 1.0, 0.0, 0.0, 1.0
		truncated := false
		switch {
		case flags&0x0008 != 0:
			if pos+2 > len(comp) {
				truncated = true
				break
			}
			matRaw = comp[pos : pos+2]
			sc := float64(int16(binary.BigEndian.Uint16(matRaw))) / 16384.0
			m00, m11 = sc, sc
			pos += 2
		case flags&0x0040 != 0:
			if pos+4 > len(comp) {
				truncated = true
				break
			}
			matRaw = comp[pos : pos+4]
			m00 = float64(int16(binary.BigEndian.Uint16(matRaw[0:2]))) / 16384.0
			m11 = float64(int16(binary.BigEndian.Uint16(matRaw[2:4]))) / 16384.0
			pos += 4
		case flags&0x0080 != 0:
			if pos+8 > len(comp) {
				truncated = true
				break
			}
			matRaw = comp[pos : pos+8]
			m00 = float64(int16(binary.BigEndian.Uint16(matRaw[0:2]))) / 16384.0
			m01 = float64(int16(binary.BigEndian.Uint16(matRaw[2:4]))) / 16384.0
			m10 = float64(int16(binary.BigEndian.Uint16(matRaw[4:6]))) / 16384.0
			m11 = float64(int16(binary.BigEndian.Uint16(matRaw[6:8]))) / 16384.0
			pos += 8
		}
		if truncated {
			break
		}
		outFlags := flags &^ 0x0100
		if outFlags&0x0002 != 0 {
			hasDelta := compIdx < len(deltas)
			subShift := 0.0
			if subLSBShifts != nil {
				subShift = subLSBShifts[oldSub]
			}
			if hasDelta || subShift != 0 {
				tx, ty := float64(arg1), float64(arg2)
				if outFlags&0x0800 != 0 {
					tx, ty = m00*tx+m10*ty, m01*tx+m11*ty
					outFlags = (outFlags &^ 0x0800) | 0x1000
				}
				if hasDelta {
					if d := deltas[compIdx][0]; !math.IsNaN(d) && !math.IsInf(d, 0) {
						tx += math.Round(d)
					}
					if d := deltas[compIdx][1]; !math.IsNaN(d) && !math.IsInf(d, 0) {
						ty += math.Round(d)
					}
				}
				if subShift != 0 {
					sr := math.Round(subShift)
					tx += m00 * sr
					ty += m01 * sr
				}
				rx := math.Round(tx)
				if rx < math.MinInt16 {
					arg1 = math.MinInt16
				} else if rx > math.MaxInt16 {
					arg1 = math.MaxInt16
				} else {
					arg1 = int(rx)
				}
				ry := math.Round(ty)
				if ry < math.MinInt16 {
					arg2 = math.MinInt16
				} else if ry > math.MaxInt16 {
					arg2 = math.MaxInt16
				} else {
					arg2 = int(ry)
				}
				if arg1 < -128 || arg1 > 127 || arg2 < -128 || arg2 > 127 {
					outFlags |= 0x0001
				}
			}
		}
		writeU16(outFlags)
		writeU16(oldToNew[oldSub])
		if outFlags&0x0001 != 0 {
			writeU16(uint16(int16(arg1)))
			writeU16(uint16(int16(arg2)))
		} else {
			out.WriteByte(byte(arg1))
			out.WriteByte(byte(arg2))
		}
		if len(matRaw) > 0 {
			out.Write(matRaw)
		}
		compIdx++
		if flags&0x0020 == 0 {
			break
		}
	}
	return out.Bytes()
}

// recomputeBakedCompositeBBoxes 重新展开烘焙后复合字形的真实轮廓点列并回写glyf头部包围盒及bakedXMin记录
// 入参: newGlyf 烘焙后的glyf表字节切片（就地更新复合字形头部包围盒）, newLocaOffs 新GID偏移数组, bakedXMin 各新GID记录的烘焙xMin切片, hasBakedXMin 各新GID是否记录了有效xMin切片
func recomputeBakedCompositeBBoxes(newGlyf []byte, newLocaOffs []uint32, bakedXMin []int16, hasBakedXMin []bool) {
	if len(newGlyf) < 10 || len(newLocaOffs) < 2 {
		return
	}
	rawLoca := make([]byte, len(newLocaOffs)*4)
	for i, off := range newLocaOffs {
		binary.BigEndian.PutUint32(rawLoca[i*4:], off)
	}
	bakedSF := &sfntFace{glyf: newGlyf, locaRaw: rawLoca, locaCount: len(newLocaOffs)}
	clampI16 := func(v float64) int16 {
		r := int(math.Round(v))
		if r < -32768 {
			return -32768
		}
		if r > 32767 {
			return 32767
		}
		return int16(r)
	}
	numGlyphs := len(newLocaOffs) - 1
	for newIdx := 0; newIdx < numGlyphs; newIdx++ {
		start := newLocaOffs[newIdx]
		end := newLocaOffs[newIdx+1]
		if end <= start || uint64(end) > uint64(len(newGlyf)) || end-start < 10 {
			continue
		}
		if int16(binary.BigEndian.Uint16(newGlyf[start:start+2])) >= 0 {
			continue
		}
		var budget ttBudget
		pts, _, err := bakedSF.decodeGlyphPoints(uint16(newIdx), [6]float64{1, 0, 0, 1, 0, 0}, 0, &budget, nil, nil)
		if err != nil || len(pts) == 0 {
			continue
		}
		minX, maxX := pts[0].x, pts[0].x
		minY, maxY := pts[0].y, pts[0].y
		for _, p := range pts[1:] {
			if p.x < minX {
				minX = p.x
			}
			if p.x > maxX {
				maxX = p.x
			}
			if p.y < minY {
				minY = p.y
			}
			if p.y > maxY {
				maxY = p.y
			}
		}
		xMinI := clampI16(minX)
		yMinI := clampI16(minY)
		xMaxI := clampI16(maxX)
		yMaxI := clampI16(maxY)
		binary.BigEndian.PutUint16(newGlyf[start+2:start+4], uint16(xMinI))
		binary.BigEndian.PutUint16(newGlyf[start+4:start+6], uint16(yMinI))
		binary.BigEndian.PutUint16(newGlyf[start+6:start+8], uint16(xMaxI))
		binary.BigEndian.PutUint16(newGlyf[start+8:start+10], uint16(yMaxI))
		if newIdx < len(bakedXMin) && newIdx < len(hasBakedXMin) {
			bakedXMin[newIdx] = xMinI
			hasBakedXMin[newIdx] = true
		}
	}
}

// subsetVerticalTables 按新GID重排重建vhea/vmtx与VORG竖排度量表，并在可变字体静态烘焙时叠加VVAR增量
// 入参: tables 源字体表映射, oldGIDs 升序保留旧GID列表, oldToNew 旧GID到新GID映射, variation 可变字体表聚合结构（可为nil）, varCoords 归一化轴坐标切片, outTables 目标输出表映射
func subsetVerticalTables(tables map[string][]byte, oldGIDs []uint16, oldToNew map[uint16]uint16, variation *sfntVariation, varCoords []float64, outTables map[string][]byte) {
	hasVar := variation != nil && len(varCoords) > 0
	if vhea, vmtx := tables["vhea"], tables["vmtx"]; len(vhea) >= 36 && len(vmtx) >= 4 && len(oldGIDs) > 0 && len(oldGIDs) <= 0xFFFF {
		numVMetrics := int(binary.BigEndian.Uint16(vhea[34:]))
		if numVMetrics <= 0 {
			numVMetrics = 1
		}
		newNum := len(oldGIDs)
		newVmtx := make([]byte, newNum*4)
		for newIdx, oldGID := range oldGIDs {
			adv, tsb := readHmtxMetric(vmtx, numVMetrics, oldGID)
			if hasVar {
				if d, ok := variation.verticalAdvanceDelta(oldGID, varCoords); ok {
					v := int(adv) + int(math.Round(d))
					if v < 0 {
						v = 0
					}
					if v > 0xFFFF {
						v = 0xFFFF
					}
					adv = uint16(v)
				}
				if d, ok := variation.verticalTSBDelta(oldGID, varCoords); ok {
					tv := int(tsb) + int(math.Round(d))
					if tv < -32768 {
						tv = -32768
					}
					if tv > 32767 {
						tv = 32767
					}
					tsb = int16(tv)
				}
			}
			binary.BigEndian.PutUint16(newVmtx[newIdx*4:], adv)
			binary.BigEndian.PutUint16(newVmtx[newIdx*4+2:], uint16(tsb))
		}
		newVhea := bytes.Clone(vhea)
		binary.BigEndian.PutUint16(newVhea[34:], uint16(newNum))
		outTables["vhea"] = newVhea
		outTables["vmtx"] = newVmtx
	}
	if vorg := tables["VORG"]; len(vorg) >= 8 {
		if defY, entries, ok := parseVORGTable(vorg); ok {
			origMap := make(map[uint16]int16, len(entries))
			for _, e := range entries {
				origMap[e.gid] = e.y
			}
			var kept []otVorgEntry
			for _, oldGID := range oldGIDs {
				newGID, exists := oldToNew[oldGID]
				if !exists {
					continue
				}
				y, hasExplicit := origMap[oldGID]
				if !hasExplicit {
					y = defY
				}
				if hasVar {
					if d, hit := variation.verticalOriginDelta(oldGID, varCoords); hit && d != 0 {
						yv := int(y) + int(math.Round(d))
						if yv < -32768 {
							yv = -32768
						}
						if yv > 32767 {
							yv = 32767
						}
						y = int16(yv)
						if y != defY {
							hasExplicit = true
						}
					}
				}
				if hasExplicit {
					kept = append(kept, otVorgEntry{gid: newGID, y: y})
				}
			}
			sort.Slice(kept, func(i, j int) bool { return kept[i].gid < kept[j].gid })
			if len(kept) <= 0xFFFF {
				out := make([]byte, 8+len(kept)*4)
				binary.BigEndian.PutUint16(out[0:2], 1)
				binary.BigEndian.PutUint16(out[2:4], 0)
				binary.BigEndian.PutUint16(out[4:6], uint16(defY))
				binary.BigEndian.PutUint16(out[6:8], uint16(len(kept)))
				for i, e := range kept {
					off := 8 + i*4
					binary.BigEndian.PutUint16(out[off:], e.gid)
					binary.BigEndian.PutUint16(out[off+2:], uint16(e.y))
				}
				outTables["VORG"] = out
			}
		}
	}
}

// subsetOptionalLayoutAndColorTables 按新GID映射裁剪GDEF/GSUB/GPOS/kern及COLR(v0/v1)+CPAL/SVG/sbix/CBDT+CBLC全彩色表并写入输出表映射
// 入参: tables 源字体表映射, origNumGlyphs 源字体总字形数, oldGIDs 升序保留旧GID列表, oldToNew 旧GID到新GID映射, bakeVar 是否静态烘焙可变COLR v1表, varCoords 归一化可变轴坐标切片, outTables 目标输出表映射, maxSVGGzipBytes SVG gzip解压上限（0按表预算动态计算，负值不限）
func subsetOptionalLayoutAndColorTables(tables map[string][]byte, origNumGlyphs int, oldGIDs []uint16, oldToNew map[uint16]uint16, bakeVar bool, varCoords []float64, outTables map[string][]byte, maxSVGGzipBytes int64) {
	if gdef := tables["GDEF"]; len(gdef) >= 12 {
		if sub := subsetGDEFTable(gdef, oldGIDs, oldToNew); len(sub) > 0 {
			outTables["GDEF"] = sub
		}
	}
	if gsub := tables["GSUB"]; len(gsub) >= 10 {
		if sub := subsetOTLayoutTable(gsub, false, oldGIDs, oldToNew); len(sub) > 0 {
			outTables["GSUB"] = sub
		}
	}
	if gpos := tables["GPOS"]; len(gpos) >= 10 {
		if sub := subsetOTLayoutTable(gpos, true, oldGIDs, oldToNew); len(sub) > 0 {
			outTables["GPOS"] = sub
		}
	}
	if kern := tables["kern"]; len(kern) >= 4 {
		if sub := subsetKernTable(kern, oldToNew); len(sub) > 0 {
			outTables["kern"] = sub
		}
	}
	if colr, cpal := tables["COLR"], tables["CPAL"]; len(colr) >= 14 && len(cpal) >= 14 {
		if subCOLR, subCPAL := subsetCOLRAndCPAL(colr, cpal, oldToNew, bakeVar, varCoords); len(subCOLR) > 0 && len(subCPAL) > 0 {
			outTables["COLR"] = subCOLR
			outTables["CPAL"] = subCPAL
		}
	}
	if svgTbl := tables["SVG "]; len(svgTbl) >= 10 {
		if sub := subsetSVGTable(svgTbl, oldGIDs, oldToNew, maxSVGGzipBytes); len(sub) > 0 {
			outTables["SVG "] = sub
		}
	}
	if sbix := tables["sbix"]; len(sbix) >= 8 {
		if sub := subsetSBIXTable(sbix, origNumGlyphs, oldGIDs, oldToNew); len(sub) > 0 {
			outTables["sbix"] = sub
		}
	}
	if cblc, cbdt := tables["CBLC"], tables["CBDT"]; len(cblc) >= 8 && len(cbdt) >= 4 {
		if subCBLC, subCBDT := subsetCBLCAndCBDT(cblc, cbdt, oldGIDs, oldToNew); len(subCBLC) > 0 && len(subCBDT) > 0 {
			outTables["CBLC"] = subCBLC
			outTables["CBDT"] = subCBDT
		}
	}
}

// collectCompositeComponentGIDs 提取单个TrueType复合字形直接依赖的全部组件字形编号
// 入参: glyf glyf表字节切片, loca 字形起始偏移切片, gid 目标字形编号
// 返回: []uint16 组件字形编号切片
func collectCompositeComponentGIDs(glyf []byte, loca []uint32, gid uint16) []uint16 {
	if int(gid)+1 >= len(loca) {
		return nil
	}
	start := loca[gid]
	end := loca[gid+1]
	if end <= start || uint64(end) > uint64(len(glyf)) || end-start < 10 {
		return nil
	}
	raw := glyf[start:end]
	if int16(binary.BigEndian.Uint16(raw[0:2])) >= 0 {
		return nil
	}
	comp := raw[10:]
	var out []uint16
	pos := 0
	for pos+4 <= len(comp) {
		flags := binary.BigEndian.Uint16(comp[pos:])
		subGID := binary.BigEndian.Uint16(comp[pos+2:])
		out = append(out, subGID)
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
		if flags&0x0020 == 0 {
			break
		}
	}
	return out
}

// remapCompositeGlyphGIDs 原地将复合字形组件流中的旧字形编号重写为子集新字形编号
// 入参: comp 复合字形组件字节流, oldToNew 旧GID到新GID映射表
func remapCompositeGlyphGIDs(comp []byte, oldToNew map[uint16]uint16) {
	pos := 0
	for pos+4 <= len(comp) {
		flags := binary.BigEndian.Uint16(comp[pos:])
		oldSub := binary.BigEndian.Uint16(comp[pos+2:])
		binary.BigEndian.PutUint16(comp[pos+2:], oldToNew[oldSub])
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
		if flags&0x0020 == 0 {
			break
		}
	}
}

// readHmtxMetric 从hmtx表读取指定字形编号的水平前进宽度与左侧边距
// 入参: hmtx hmtx表字节切片, numHMetrics longHorMetric条目总数, gid 目标字形编号
// 返回: uint16 水平前进宽度, int16 左侧边距
func readHmtxMetric(hmtx []byte, numHMetrics int, gid uint16) (uint16, int16) {
	if numHMetrics <= 0 || len(hmtx) < 4 {
		return 0, 0
	}
	maxMetrics := len(hmtx) / 4
	if numHMetrics > maxMetrics {
		numHMetrics = maxMetrics
	}
	if int(gid) < numHMetrics {
		off := int(gid) * 4
		return binary.BigEndian.Uint16(hmtx[off:]), int16(binary.BigEndian.Uint16(hmtx[off+2:]))
	}
	adv := binary.BigEndian.Uint16(hmtx[(numHMetrics-1)*4:])
	lsbOff := numHMetrics*4 + (int(gid)-numHMetrics)*2
	if lsbOff+2 <= len(hmtx) {
		return adv, int16(binary.BigEndian.Uint16(hmtx[lsbOff:]))
	}
	return adv, 0
}

// buildSubsetCmap 按有序码点映射构造规范Unicode cmap表（Format 4，含非BMP码点或超65535字节时输出Format 12）
// 入参: mappings 按码点升序排列的Unicode到新GID映射切片
// 返回: []byte 完整cmap表字节切片
func buildSubsetCmap(mappings []subsetRuneMapping) []byte {
	hasNonBMP := false
	for _, m := range mappings {
		if m.code > 0xFFFF {
			hasNonBMP = true
			break
		}
	}
	sub4, ok4 := buildCmapFormat4(mappings)
	if !ok4 {
		sub12 := buildCmapFormat12(mappings)
		headerSize := 4 + 2*8
		out := make([]byte, headerSize+len(sub12))
		binary.BigEndian.PutUint16(out[0:2], 0)
		binary.BigEndian.PutUint16(out[2:4], 2)
		binary.BigEndian.PutUint16(out[4:6], 0)
		binary.BigEndian.PutUint16(out[6:8], 4)
		binary.BigEndian.PutUint32(out[8:12], uint32(headerSize))
		binary.BigEndian.PutUint16(out[12:14], 3)
		binary.BigEndian.PutUint16(out[14:16], 10)
		binary.BigEndian.PutUint32(out[16:20], uint32(headerSize))
		copy(out[headerSize:], sub12)
		return out
	}
	if !hasNonBMP {
		headerSize := 4 + 2*8
		out := make([]byte, headerSize+len(sub4))
		binary.BigEndian.PutUint16(out[0:2], 0)
		binary.BigEndian.PutUint16(out[2:4], 2)
		binary.BigEndian.PutUint16(out[4:6], 0)
		binary.BigEndian.PutUint16(out[6:8], 3)
		binary.BigEndian.PutUint32(out[8:12], uint32(headerSize))
		binary.BigEndian.PutUint16(out[12:14], 3)
		binary.BigEndian.PutUint16(out[14:16], 1)
		binary.BigEndian.PutUint32(out[16:20], uint32(headerSize))
		copy(out[headerSize:], sub4)
		return out
	}
	sub12 := buildCmapFormat12(mappings)
	headerSize := 4 + 4*8
	off4 := headerSize
	off12 := off4 + len(sub4)
	if off12&3 != 0 {
		off12 += 4 - (off12 & 3)
	}
	out := make([]byte, off12+len(sub12))
	binary.BigEndian.PutUint16(out[0:2], 0)
	binary.BigEndian.PutUint16(out[2:4], 4)
	recs := [4][3]uint32{
		{0, 3, uint32(off4)},
		{0, 4, uint32(off12)},
		{3, 1, uint32(off4)},
		{3, 10, uint32(off12)},
	}
	for i, r := range recs {
		base := 4 + i*8
		binary.BigEndian.PutUint16(out[base:], uint16(r[0]))
		binary.BigEndian.PutUint16(out[base+2:], uint16(r[1]))
		binary.BigEndian.PutUint32(out[base+4:], r[2])
	}
	copy(out[off4:], sub4)
	copy(out[off12:], sub12)
	return out
}

// buildCmapFormat4 构造仅含BMP码点映射的OpenType cmap Format 4子表，超65535字节时优先通过idRangeOffset+glyphIdArray合并压缩
// 入参: mappings 按码点升序排列的Unicode到新GID映射切片
// 返回: []byte cmap Format 4子表字节切片, bool 是否可装入uint16长度上限
func buildCmapFormat4(mappings []subsetRuneMapping) ([]byte, bool) {
	var segs []subsetCmapSeg
	for _, m := range mappings {
		if m.code >= 0xFFFF {
			continue
		}
		c := uint16(m.code)
		delta := int16(int32(m.gid) - int32(c))
		if n := len(segs); n > 0 && segs[n-1].end+1 == c && segs[n-1].delta == delta {
			segs[n-1].end = c
			continue
		}
		segs = append(segs, subsetCmapSeg{start: c, end: c, delta: delta})
	}
	if 16+(len(segs)+1)*8 > 0xFFFF {
		expandSeg := func(s subsetCmapSeg) []uint16 {
			if len(s.gids) > 0 {
				return s.gids
			}
			n := int(s.end) - int(s.start) + 1
			out := make([]uint16, n)
			for i := 0; i < n; i++ {
				out[i] = uint16(int32(int(s.start)+i) + int32(s.delta))
			}
			return out
		}
		segCost := func(s subsetCmapSeg) int {
			if len(s.gids) > 0 {
				return 8 + len(s.gids)*2
			}
			return 8
		}
		merged := make([]subsetCmapSeg, 0, len(segs))
		for _, cur := range segs {
			if len(merged) == 0 {
				merged = append(merged, cur)
				continue
			}
			last := &merged[len(merged)-1]
			width := int(cur.end) - int(last.start) + 1
			if 8+width*2 <= segCost(*last)+segCost(cur) {
				gids := expandSeg(*last)
				gap := int(cur.start) - int(last.end) - 1
				if gap > 0 {
					gids = append(gids, make([]uint16, gap)...)
				}
				gids = append(gids, expandSeg(cur)...)
				last.end = cur.end
				last.delta = 0
				last.gids = gids
				continue
			}
			merged = append(merged, cur)
		}
		segs = merged
	}
	segs = append(segs, subsetCmapSeg{start: 0xFFFF, end: 0xFFFF, delta: 1})
	segCount := len(segs)
	glyphArrLen := 0
	for _, s := range segs {
		glyphArrLen += len(s.gids)
	}
	totalLen := 16 + segCount*8 + glyphArrLen*2
	if totalLen > 0xFFFF {
		return nil, false
	}
	segCountX2 := segCount * 2
	searchRange := 2
	entrySelector := 0
	for searchRange*2 <= segCountX2 {
		searchRange *= 2
		entrySelector++
	}
	rangeShift := segCountX2 - searchRange
	out := make([]byte, totalLen)
	binary.BigEndian.PutUint16(out[0:2], 4)
	binary.BigEndian.PutUint16(out[2:4], uint16(totalLen))
	binary.BigEndian.PutUint16(out[4:6], 0)
	binary.BigEndian.PutUint16(out[6:8], uint16(segCountX2))
	binary.BigEndian.PutUint16(out[8:10], uint16(searchRange))
	binary.BigEndian.PutUint16(out[10:12], uint16(entrySelector))
	binary.BigEndian.PutUint16(out[12:14], uint16(rangeShift))
	endOff := 14
	startOff := endOff + segCountX2 + 2
	deltaOff := startOff + segCountX2
	rangeOff := deltaOff + segCountX2
	glyphArrOff := rangeOff + segCountX2
	arrPos := 0
	for i, s := range segs {
		binary.BigEndian.PutUint16(out[endOff+i*2:], s.end)
		binary.BigEndian.PutUint16(out[startOff+i*2:], s.start)
		binary.BigEndian.PutUint16(out[deltaOff+i*2:], uint16(s.delta))
		if len(s.gids) > 0 {
			ro := (segCount-i)*2 + arrPos*2
			binary.BigEndian.PutUint16(out[rangeOff+i*2:], uint16(ro))
			for _, g := range s.gids {
				binary.BigEndian.PutUint16(out[glyphArrOff+arrPos*2:], g)
				arrPos++
			}
		}
	}
	return out, true
}

// buildCmapFormat12 构造支持全Unicode范围的OpenType cmap Format 12子表
// 入参: mappings 按码点升序排列的Unicode到新GID映射切片
// 返回: []byte cmap Format 12子表字节切片
func buildCmapFormat12(mappings []subsetRuneMapping) []byte {
	var groups []subsetCmapGroup
	for _, m := range mappings {
		if n := len(groups); n > 0 && groups[n-1].endCode+1 == m.code && groups[n-1].startGID+(m.code-groups[n-1].startCode) == uint32(m.gid) {
			groups[n-1].endCode = m.code
			continue
		}
		groups = append(groups, subsetCmapGroup{startCode: m.code, endCode: m.code, startGID: uint32(m.gid)})
	}
	totalLen := 16 + len(groups)*12
	out := make([]byte, totalLen)
	binary.BigEndian.PutUint16(out[0:2], 12)
	binary.BigEndian.PutUint32(out[4:8], uint32(totalLen))
	binary.BigEndian.PutUint32(out[12:16], uint32(len(groups)))
	for i, g := range groups {
		off := 16 + i*12
		binary.BigEndian.PutUint32(out[off:], g.startCode)
		binary.BigEndian.PutUint32(out[off+4:], g.endCode)
		binary.BigEndian.PutUint32(out[off+8:], g.startGID)
	}
	return out
}

// sfntTableChecksum 按OpenType规范计算单个表的32位大端无符号累加校验和
// 入参: b 表原始字节切片
// 返回: uint32 32位累加校验和
func sfntTableChecksum(b []byte) uint32 {
	var sum uint32
	n := len(b)
	full := n &^ 3
	for i := 0; i < full; i += 4 {
		sum += binary.BigEndian.Uint32(b[i : i+4])
	}
	if full < n {
		var tail [4]byte
		copy(tail[:], b[full:])
		sum += binary.BigEndian.Uint32(tail[:])
	}
	return sum
}

// subsetTableByteBudget 根据原始表长度计算子集化输出表的防OOM字节预算
// 入参: origLen 原始表字节长度
// 返回: uint64 允许的最大子集化输出字节上限
func subsetTableByteBudget(origLen int) uint64 {
	maxLim := min(subsetMaxTableBytes, uint64(math.MaxInt))
	if origLen <= 0 {
		return subsetMinTableBudget
	}
	u := uint64(origLen)
	if u > maxLim/subsetTableBudgetFactor {
		return maxLim
	}
	b := u * subsetTableBudgetFactor
	if b < subsetMinTableBudget {
		return subsetMinTableBudget
	}
	if b > maxLim {
		return maxLim
	}
	return b
}

// hasOverlappingSFNTTables 检测SFNT或TTC指定字面目录内是否存在重叠的非空表字节区间
// 入参: data SFNT或TTC原始字节切片, faceIndex 零基字体面索引
// 返回: bool 存在重叠表区间返回true
func hasOverlappingSFNTTables(data []byte, faceIndex int) bool {
	if len(data) < 12 {
		return false
	}
	offset := 0
	if string(data[:4]) == "ttcf" {
		count, err := FileCount(data)
		if err != nil || faceIndex < 0 || faceIndex >= count {
			return false
		}
		off := binary.BigEndian.Uint32(data[12+faceIndex*4:])
		if uint64(off)+12 > uint64(len(data)) {
			return false
		}
		offset = int(off)
	}
	numTables := int(binary.BigEndian.Uint16(data[offset+4:]))
	if numTables <= 1 || uint64(offset)+12+uint64(numTables)*16 > uint64(len(data)) {
		return false
	}
	type tblSpan struct {
		start uint64
		end   uint64
	}
	spans := make([]tblSpan, 0, numTables)
	dataLen := uint64(len(data))
	for i := 0; i < numTables; i++ {
		rec := offset + 12 + i*16
		tOff := uint64(binary.BigEndian.Uint32(data[rec+8:]))
		tLen := uint64(binary.BigEndian.Uint32(data[rec+12:]))
		if tLen == 0 || tOff > dataLen || tLen > dataLen-tOff {
			continue
		}
		spans = append(spans, tblSpan{start: tOff, end: tOff + tLen})
	}
	if len(spans) <= 1 {
		return false
	}
	slices.SortFunc(spans, func(a, b tblSpan) int {
		if a.start < b.start {
			return -1
		}
		if a.start > b.start {
			return 1
		}
		if a.end < b.end {
			return -1
		}
		if a.end > b.end {
			return 1
		}
		return 0
	})
	for i := 1; i < len(spans); i++ {
		if spans[i].start < spans[i-1].end {
			return true
		}
	}
	return false
}

// assembleSFNTChecked 按OpenType规范重新打包SFNT并校验总大小不触发32位或uint32溢出与OOM
// 入参: tables 4字节表标签到表数据的映射, sfntTag SFNT版本签名（0时默认0x00010000）
// 返回: []byte 完整规范的单face SFNT字体字节切片, error 表数或总大小超限错误
func assembleSFNTChecked(tables map[string][]byte, sfntTag uint32) ([]byte, error) {
	if sfntTag == 0 {
		if len(tables["CFF "]) > 0 || len(tables["CFF2"]) > 0 {
			sfntTag = 0x4F54544F
		} else {
			sfntTag = 0x00010000
		}
	}
	tags := make([]string, 0, len(tables))
	for tag, b := range tables {
		if len(tag) == 4 && b != nil {
			tags = append(tags, tag)
		}
	}
	sort.Strings(tags)
	numTables := len(tags)
	if numTables > 0xFFFF {
		return nil, fmt.Errorf("SFNT table count exceeds uint16")
	}
	searchRange := 0
	entrySelector := 0
	rangeShift := 0
	if numTables > 0 {
		searchRange = 1
		for searchRange*2 <= numTables {
			searchRange *= 2
			entrySelector++
		}
		searchRange *= 16
		rangeShift = numTables*16 - searchRange
	}
	headerLen64 := uint64(12) + uint64(numTables)*16
	totalLen64 := headerLen64
	maxOut := min(subsetMaxTableBytes, min(uint64(0xFFFFFFFF), uint64(math.MaxInt)))
	for _, tag := range tags {
		tLen := uint64(len(tables[tag]))
		if tLen > 0xFFFFFFFF-3 {
			return nil, fmt.Errorf("SFNT table length exceeds uint32")
		}
		padded := (tLen + 3) &^ 3
		if padded > maxOut || totalLen64 > maxOut-padded {
			return nil, fmt.Errorf("SFNT output size exceeds limit")
		}
		totalLen64 += padded
	}
	out := make([]byte, int(totalLen64))
	binary.BigEndian.PutUint32(out[0:4], sfntTag)
	binary.BigEndian.PutUint16(out[4:6], uint16(numTables))
	binary.BigEndian.PutUint16(out[6:8], uint16(searchRange))
	binary.BigEndian.PutUint16(out[8:10], uint16(entrySelector))
	binary.BigEndian.PutUint16(out[10:12], uint16(rangeShift))
	dataOff := int(headerLen64)
	headOff := -1
	for i, tag := range tags {
		raw := tables[tag]
		if tag == "head" && len(raw) >= 12 {
			raw = bytes.Clone(raw)
			binary.BigEndian.PutUint32(raw[8:12], 0)
			headOff = dataOff
		}
		rec := 12 + i*16
		copy(out[rec:rec+4], tag)
		binary.BigEndian.PutUint32(out[rec+4:rec+8], sfntTableChecksum(raw))
		binary.BigEndian.PutUint32(out[rec+8:rec+12], uint32(dataOff))
		binary.BigEndian.PutUint32(out[rec+12:rec+16], uint32(len(raw)))
		copy(out[dataOff:], raw)
		dataOff += (len(raw) + 3) &^ 3
	}
	if headOff >= 0 && headOff+12 <= len(out) {
		adj := uint32(0xB1B0AFBA) - sfntTableChecksum(out)
		binary.BigEndian.PutUint32(out[headOff+8:headOff+12], adj)
	}
	return out, nil
}

// assembleSFNT 按OpenType规范重新打包SFNT表目录、4字节对齐表体及head.checkSumAdjustment
// 入参: tables 4字节表标签到表数据的映射, sfntTag SFNT版本签名（0时默认0x00010000）
// 返回: []byte 完整规范的单face SFNT字体字节切片，超限时返回nil
func assembleSFNT(tables map[string][]byte, sfntTag uint32) []byte {
	out, err := assembleSFNTChecked(tables, sfntTag)
	if err != nil {
		return nil
	}
	return out
}
