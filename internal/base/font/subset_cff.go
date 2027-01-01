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
	"strconv"
)

// CFF1子集化单字节占位指令常量
var (
	cffSubsetEmptyCharString = []byte{14}
	cffSubsetEmptySubr       = []byte{11}
)

// cffSubsetPrivate 保存子集化后的单个CFF Private字典及裁剪后的局部子程序INDEX
type cffSubsetPrivate struct {
	present       bool
	dictBytes     []byte
	localSubrsIdx []byte
	offset        int
}

// subsetCFFSFNT 对含CFF 1.0轮廓的OpenType字体执行非CID或CID-keyed紧凑真子集化并重建完整OTF表目录
// 入参: tables 源字体表映射, sfntTag SFNT签名, usedRunes 需保留的Unicode码点集合, maxSVGGzipBytes SVG gzip解压上限（0按表预算动态计算，负值不限）
// 返回: []byte 子集化后的单face OTF字节切片, error 解析或编码错误
func subsetCFFSFNT(tables map[string][]byte, sfntTag uint32, usedRunes map[rune]bool, maxSVGGzipBytes int64) ([]byte, error) {
	head := tables["head"]
	maxp := tables["maxp"]
	hhea := tables["hhea"]
	hmtx := tables["hmtx"]
	cmap := tables["cmap"]
	cffRaw := tables["CFF "]
	if len(head) < 54 || len(maxp) < 6 || len(hhea) < 36 || len(hmtx) < 4 || len(cmap) < 4 || len(cffRaw) < 4 {
		return nil, fmt.Errorf("missing required OpenType CFF tables")
	}
	if len(tables["fvar"]) > 0 {
		return nil, fmt.Errorf("variable CFF1 font not supported for static subsetting")
	}
	prog, err := parseCFFProgram(cffRaw)
	if err != nil {
		return nil, err
	}
	origNumGlyphs := len(prog.charStrings)
	if origNumGlyphs <= 0 {
		return nil, fmt.Errorf("empty CFF CharStrings")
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
		if !found || gid == 0 || int(gid) >= origNumGlyphs {
			continue
		}
		runeToOld[code] = gid
		keepSet[gid] = true
	}
	if colr := tables["COLR"]; len(colr) >= 14 {
		collectCOLRDependencies(colr, keepSet, origNumGlyphs)
	}
	if sbix := tables["sbix"]; len(sbix) >= 8 {
		collectSBIXDependencies(sbix, keepSet, origNumGlyphs)
	}
	if gsub := tables["GSUB"]; len(gsub) >= 10 {
		collectSubsetGSUBDependencies(gsub, keepSet, origNumGlyphs)
	}
	if colr := tables["COLR"]; len(colr) >= 14 {
		collectCOLRDependencies(colr, keepSet, origNumGlyphs)
	}
	if sbix := tables["sbix"]; len(sbix) >= 8 {
		collectSBIXDependencies(sbix, keepSet, origNumGlyphs)
	}
	usedGlobal := make([]bool, len(prog.globalSubrs))
	var usedTopLocal []bool
	var usedFDLocal [][]bool
	if prog.cid {
		usedFDLocal = make([][]bool, len(prog.fontDicts))
		for i := range prog.fontDicts {
			usedFDLocal[i] = make([]bool, len(prog.fontDicts[i].private.localSubrs))
		}
	} else {
		usedTopLocal = make([]bool, len(prog.private.localSubrs))
	}
	queue := make([]uint16, 0, len(keepSet))
	for g := range keepSet {
		queue = append(queue, g)
	}
	slices.Sort(queue)
	addSeacGID := func(g uint16) {
		if int(g) < origNumGlyphs && !keepSet[g] {
			keepSet[g] = true
			queue = append(queue, g)
		}
	}
	markAll := func(dst []bool) {
		for i := range dst {
			dst[i] = true
		}
	}
	for headIdx := 0; headIdx < len(queue); headIdx++ {
		g := queue[headIdx]
		var localSubrs [][]byte
		var usedLocal []bool
		if prog.cid {
			fd := 0
			if int(g) < len(prog.fdSelect) {
				fd = int(prog.fdSelect[g])
			}
			if fd >= 0 && fd < len(prog.fontDicts) {
				localSubrs = prog.fontDicts[fd].private.localSubrs
				usedLocal = usedFDLocal[fd]
			}
		} else {
			localSubrs = prog.private.localSubrs
			usedLocal = usedTopLocal
		}
		vm := type2VM{
			prog:        prog,
			localSubrs:  localSubrs,
			globalSubrs: prog.globalSubrs,
			traceOnly:   true,
			usedGlobal:  usedGlobal,
			usedLocal:   usedLocal,
			onSeacGID:   addSeacGID,
		}
		cs := prog.charStrings[g]
		if len(cs) == 0 {
			cs = cffSubsetEmptyCharString
		}
		if _, err := vm.exec(cs, 0); err != nil || vm.usedRandom {
			markAll(usedGlobal)
			markAll(usedLocal)
		}
	}
	oldGIDs := make([]uint16, 0, len(keepSet))
	for g := range keepSet {
		oldGIDs = append(oldGIDs, g)
	}
	slices.Sort(oldGIDs)
	oldToNew := make(map[uint16]uint16, len(oldGIDs))
	for newIdx, oldG := range oldGIDs {
		oldToNew[oldG] = uint16(newIdx)
	}
	newNumGlyphs := len(oldGIDs)
	if newNumGlyphs <= 0 || newNumGlyphs > 0xFFFF {
		return nil, fmt.Errorf("subset glyph count %d exceeds uint16 limit", newNumGlyphs)
	}
	newCFF, err := buildCompactCFF1Table(cffRaw, prog, oldGIDs, usedGlobal, usedTopLocal, usedFDLocal)
	if err != nil {
		return nil, err
	}
	numHMetrics := int(binary.BigEndian.Uint16(hhea[34:]))
	if numHMetrics <= 0 {
		numHMetrics = 1
	}
	newHmtx := make([]byte, newNumGlyphs*4)
	for newIdx, oldGID := range oldGIDs {
		adv, lsb := readHmtxMetric(hmtx, numHMetrics, oldGID)
		binary.BigEndian.PutUint16(newHmtx[newIdx*4:], adv)
		binary.BigEndian.PutUint16(newHmtx[newIdx*4+2:], uint16(lsb))
	}
	newHhea := bytes.Clone(hhea)
	binary.BigEndian.PutUint16(newHhea[34:], uint16(newNumGlyphs))
	newMaxp := make([]byte, 6)
	binary.BigEndian.PutUint32(newMaxp[0:4], 0x00005000)
	binary.BigEndian.PutUint16(newMaxp[4:6], uint16(newNumGlyphs))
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
	outTables := make(map[string][]byte, 16)
	outTables["CFF "] = newCFF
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
	subsetOptionalLayoutAndColorTables(tables, origNumGlyphs, oldGIDs, oldToNew, false, nil, outTables, maxSVGGzipBytes)
	if sfntTag == 0 {
		sfntTag = 0x4F54544F
	}
	return assembleSFNTChecked(outTables, sfntTag)
}

// subsetCFF2SFNT 对含CFF2可变轮廓的OpenType字体执行动态真子集化或按指定varAxes静态烘焙
// 入参: tables 源字体表映射, sfntTag SFNT签名, usedRunes 需保留的Unicode码点集合, varAxes 可变字体用户空间轴坐标（非空表示静态烘焙）, maxSVGGzipBytes SVG gzip解压上限（0按表预算动态计算，负值不限）
// 返回: []byte 子集化或静态烘焙后的单face CFF2 OTF字节切片, error 解析或编码错误
func subsetCFF2SFNT(tables map[string][]byte, sfntTag uint32, usedRunes map[rune]bool, varAxes map[string]float64, maxSVGGzipBytes int64) ([]byte, error) {
	head := tables["head"]
	maxp := tables["maxp"]
	hhea := tables["hhea"]
	hmtx := tables["hmtx"]
	cmap := tables["cmap"]
	cff2Raw := tables["CFF2"]
	if len(head) < 54 || len(maxp) < 6 || len(hhea) < 36 || len(hmtx) < 4 || len(cmap) < 4 || len(cff2Raw) < 5 {
		return nil, fmt.Errorf("missing required OpenType CFF2 tables")
	}
	upm := binary.BigEndian.Uint16(head[18:20])
	prog, err := parseCFF2Program(cff2Raw, upm)
	if err != nil {
		return nil, err
	}
	origNumGlyphs := len(prog.charStrings)
	if origNumGlyphs <= 0 {
		return nil, fmt.Errorf("empty CFF2 CharStrings")
	}
	cmapSub, symbolic := selectCmapSubtable(cmap)
	if len(cmapSub) < 4 {
		return nil, fmt.Errorf("missing usable cmap subtable")
	}
	isVar := len(tables["fvar"]) >= 16
	var variation *sfntVariation
	var varCoords []float64
	if isVar {
		variation = parseSFNTVariation(tables, origNumGlyphs)
		if variation != nil && len(varAxes) > 0 {
			varCoords, _ = variation.normalizeCoords(varAxes)
		}
	}
	bakeStaticVar := isVar && len(varAxes) > 0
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
		if !found || gid == 0 || int(gid) >= origNumGlyphs {
			continue
		}
		runeToOld[code] = gid
		keepSet[gid] = true
	}
	if colr := tables["COLR"]; len(colr) >= 14 {
		collectCOLRDependencies(colr, keepSet, origNumGlyphs)
	}
	if sbix := tables["sbix"]; len(sbix) >= 8 {
		collectSBIXDependencies(sbix, keepSet, origNumGlyphs)
	}
	if gsub := tables["GSUB"]; len(gsub) >= 10 {
		collectSubsetGSUBDependencies(gsub, keepSet, origNumGlyphs)
	}
	if colr := tables["COLR"]; len(colr) >= 14 {
		collectCOLRDependencies(colr, keepSet, origNumGlyphs)
	}
	if sbix := tables["sbix"]; len(sbix) >= 8 {
		collectSBIXDependencies(sbix, keepSet, origNumGlyphs)
	}
	oldGIDs := make([]uint16, 0, len(keepSet))
	for g := range keepSet {
		oldGIDs = append(oldGIDs, g)
	}
	slices.Sort(oldGIDs)
	oldToNew := make(map[uint16]uint16, len(oldGIDs))
	for newIdx, oldG := range oldGIDs {
		oldToNew[oldG] = uint16(newIdx)
	}
	newNumGlyphs := len(oldGIDs)
	if newNumGlyphs <= 0 || newNumGlyphs > 0xFFFF {
		return nil, fmt.Errorf("subset glyph count %d exceeds uint16 limit", newNumGlyphs)
	}
	newCFF2, err := buildCompactCFF2Table(cff2Raw, prog, oldGIDs, bakeStaticVar, varCoords)
	if err != nil {
		return nil, err
	}
	numHMetrics := int(binary.BigEndian.Uint16(hhea[34:]))
	if numHMetrics <= 0 {
		numHMetrics = 1
	}
	newHmtx := make([]byte, newNumGlyphs*4)
	for newIdx, oldGID := range oldGIDs {
		adv, lsb := readHmtxMetric(hmtx, numHMetrics, oldGID)
		if variation != nil && len(varCoords) > 0 {
			d := variation.advanceDelta(nil, oldGID, varCoords)
			v := int(adv) + int(math.Round(d))
			if v < 0 {
				v = 0
			}
			if v > 0xFFFF {
				v = 0xFFFF
			}
			adv = uint16(v)
			if ld, ok := variation.lsbDelta(oldGID, varCoords); ok {
				lv := int(lsb) + int(math.Round(ld))
				if lv < -32768 {
					lv = -32768
				}
				if lv > 32767 {
					lv = 32767
				}
				lsb = int16(lv)
			}
		}
		binary.BigEndian.PutUint16(newHmtx[newIdx*4:], adv)
		binary.BigEndian.PutUint16(newHmtx[newIdx*4+2:], uint16(lsb))
	}
	newHhea := bytes.Clone(hhea)
	binary.BigEndian.PutUint16(newHhea[34:], uint16(newNumGlyphs))
	newMaxp := make([]byte, 6)
	binary.BigEndian.PutUint32(newMaxp[0:4], 0x00005000)
	binary.BigEndian.PutUint16(newMaxp[4:6], uint16(newNumGlyphs))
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
	outTables := make(map[string][]byte, 20)
	outTables["CFF2"] = newCFF2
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
	subsetVerticalTables(tables, oldGIDs, oldToNew, variation, varCoords, outTables)
	if isVar && !bakeStaticVar {
		subsetDynamicVariableTables(tables, origNumGlyphs, oldGIDs, outTables)
	}
	subsetOptionalLayoutAndColorTables(tables, origNumGlyphs, oldGIDs, oldToNew, bakeStaticVar, varCoords, outTables, maxSVGGzipBytes)
	if sfntTag == 0 {
		sfntTag = 0x4F54544F
	}
	return assembleSFNTChecked(outTables, sfntTag)
}

// buildCompactCFF2Table 将保留字形的CFF2 CharStrings、FDSelect、FDArray、Private与可选vstore重排编码为合规CFF2流（支持静态烘焙消除blend与vstore）
// 入参: data 原CFF2表字节, prog 已解析CFF2程序, oldGIDs 升序保留旧GID列表, bakeVar 是否在指定轴坐标执行静态烘焙, varCoords 归一化可变轴坐标切片
// 返回: []byte 重建后的CFF2表字节切片, error 结构或编码错误
func buildCompactCFF2Table(data []byte, prog *cffProgram, oldGIDs []uint16, bakeVar bool, varCoords []float64) ([]byte, error) {
	if len(data) < 5 || data[0] != 2 {
		return nil, fmt.Errorf("invalid CFF2 header")
	}
	hdrSize := int(data[2])
	topDictLenOrig := int(binary.BigEndian.Uint16(data[3:5]))
	if hdrSize < 5 || hdrSize+topDictLenOrig > len(data) {
		return nil, fmt.Errorf("invalid CFF2 header bounds")
	}
	origTopRaw := data[hdrSize : hdrSize+topDictLenOrig]
	topDict, err := parseCFF2Dict(origTopRaw)
	if err != nil {
		return nil, err
	}
	newNumGlyphs := len(oldGIDs)
	newCharStrings := make([][]byte, newNumGlyphs)
	for newIdx, oldG := range oldGIDs {
		if bakeVar {
			baked, berr := prog.bakeCFF2CharString(oldG, varCoords)
			if berr != nil {
				return nil, berr
			}
			newCharStrings[newIdx] = baked
		} else {
			newCharStrings[newIdx] = prog.charStrings[oldG]
		}
	}
	var gsubrIdx []byte
	if bakeVar {
		gsubrIdx, err = encodeCFF2Index(nil)
	} else {
		gsubrIdx, err = encodeCFF2Index(prog.globalSubrs)
	}
	if err != nil {
		return nil, err
	}
	charStringsIdx, err := encodeCFF2Index(newCharStrings)
	if err != nil {
		return nil, err
	}
	var vstoreRaw []byte
	if !bakeVar {
		if vsOff, ok := cffDictInt(topDict, 24); ok && vsOff > 0 && vsOff <= len(data)-2 {
			vsLen := int(binary.BigEndian.Uint16(data[vsOff : vsOff+2]))
			if vsLen <= len(data)-vsOff-2 {
				vstoreRaw = bytes.Clone(data[vsOff : vsOff+2+vsLen])
			} else {
				vstoreRaw = bytes.Clone(data[vsOff:])
			}
		}
	}
	fdArrOff, hasFDArr := cffDictInt(topDict, 1236)
	if !hasFDArr || fdArrOff <= 0 || fdArrOff >= len(data) {
		return nil, fmt.Errorf("missing CFF2 FDArray")
	}
	origFDRaw, _, err := readCFF2Index(data, fdArrOff)
	if err != nil || len(origFDRaw) == 0 {
		return nil, fmt.Errorf("invalid CFF2 FDArray")
	}
	_, origHasFDSelect := cffDictInt(topDict, 1237)
	oldFDToNew := make(map[uint16]uint16)
	var usedOldFDs []uint16
	newFDs := make([]uint16, newNumGlyphs)
	for newIdx, oldG := range oldGIDs {
		oldFD := uint16(0)
		if int(oldG) < len(prog.fdSelect) {
			oldFD = prog.fdSelect[oldG]
		}
		if int(oldFD) >= len(origFDRaw) {
			oldFD = 0
		}
		newFD, exists := oldFDToNew[oldFD]
		if !exists {
			newFD = uint16(len(usedOldFDs))
			oldFDToNew[oldFD] = newFD
			usedOldFDs = append(usedOldFDs, oldFD)
		}
		newFDs[newIdx] = newFD
	}
	emitFDSelect := len(usedOldFDs) > 1 || origHasFDSelect
	var fdSelectRaw []byte
	if emitFDSelect {
		fdSelectRaw = encodeCFF2SubsetFDSelect(newFDs)
	}
	fdBases := make([][]byte, len(usedOldFDs))
	fdPrivs := make([]cffSubsetPrivate, len(usedOldFDs))
	for newFD, oldFD := range usedOldFDs {
		entry := origFDRaw[oldFD]
		base, serr := stripCFF2DictOps(entry, func(op int) bool { return op == 18 })
		if serr != nil {
			return nil, serr
		}
		fdBases[newFD] = base
		fdict, derr := parseCFF2Dict(entry)
		if derr != nil {
			return nil, derr
		}
		var localSubrs [][]byte
		if !bakeVar && int(oldFD) < len(prog.fontDicts) {
			localSubrs = prog.fontDicts[oldFD].private.localSubrs
		}
		priv, perr := buildSubsetCFF2Private(data, fdict, localSubrs, bakeVar, prog.vstore, varCoords)
		if perr != nil {
			return nil, perr
		}
		fdPrivs[newFD] = priv
	}
	topBase, err := stripCFF2DictOps(origTopRaw, func(op int) bool {
		switch op {
		case 17, 24, 1236, 1237:
			return true
		}
		return false
	})
	if err != nil {
		return nil, err
	}
	topDictLen := len(topBase) + 6 + 7
	if len(vstoreRaw) > 0 {
		topDictLen += 6
	}
	if emitFDSelect {
		topDictLen += 7
	}
	if topDictLen > 0xFFFF {
		return nil, fmt.Errorf("CFF2 Top DICT length exceeds uint16")
	}
	cursor := int64(5) + int64(topDictLen) + int64(len(gsubrIdx))
	newVStoreOff := int64(0)
	if len(vstoreRaw) > 0 {
		newVStoreOff = cursor
		cursor += int64(len(vstoreRaw))
	}
	newFDSelectOff := int64(0)
	if emitFDSelect {
		newFDSelectOff = cursor
		cursor += int64(len(fdSelectRaw))
	}
	newCharStringsOff := cursor
	cursor += int64(len(charStringsIdx))
	newFDArrayOff := cursor
	fdLens := make([]int, len(fdBases))
	for i := range fdBases {
		fdLens[i] = len(fdBases[i])
		if fdPrivs[i].present {
			fdLens[i] += 11
		}
	}
	fdIdxLen, err := encodedCFF2IndexSize(fdLens)
	if err != nil {
		return nil, err
	}
	cursor += int64(fdIdxLen)
	for i := range fdPrivs {
		if fdPrivs[i].present {
			if cursor > math.MaxInt32 {
				return nil, fmt.Errorf("CFF2 FD Private offset exceeds int32 limit")
			}
			fdPrivs[i].offset = int(cursor)
			cursor += int64(len(fdPrivs[i].dictBytes)) + int64(len(fdPrivs[i].localSubrsIdx))
		}
	}
	if cursor > math.MaxInt32 {
		return nil, fmt.Errorf("CFF2 table size %d exceeds int32 limit", cursor)
	}
	fdEntries := make([][]byte, len(fdBases))
	for i := range fdBases {
		buf := make([]byte, 0, fdLens[i])
		buf = append(buf, fdBases[i]...)
		if fdPrivs[i].present {
			buf, err = appendCFFDictInt32(buf, len(fdPrivs[i].dictBytes))
			if err != nil {
				return nil, err
			}
			buf, err = appendCFFDictInt32(buf, fdPrivs[i].offset)
			if err != nil {
				return nil, err
			}
			buf = append(buf, 18)
		}
		fdEntries[i] = buf
	}
	fdArrayIdx, err := encodeCFF2Index(fdEntries)
	if err != nil {
		return nil, err
	}
	topDictBytes := make([]byte, 0, topDictLen)
	topDictBytes = append(topDictBytes, topBase...)
	topDictBytes, err = appendCFFDictInt32(topDictBytes, int(newCharStringsOff))
	if err != nil {
		return nil, err
	}
	topDictBytes = append(topDictBytes, 17)
	topDictBytes, err = appendCFFDictInt32(topDictBytes, int(newFDArrayOff))
	if err != nil {
		return nil, err
	}
	topDictBytes = append(topDictBytes, 12, 36)
	if emitFDSelect {
		topDictBytes, err = appendCFFDictInt32(topDictBytes, int(newFDSelectOff))
		if err != nil {
			return nil, err
		}
		topDictBytes = append(topDictBytes, 12, 37)
	}
	if len(vstoreRaw) > 0 {
		topDictBytes, err = appendCFFDictInt32(topDictBytes, int(newVStoreOff))
		if err != nil {
			return nil, err
		}
		topDictBytes = append(topDictBytes, 24)
	}
	out := make([]byte, 0, int(cursor))
	out = append(out, 2, 0, 5, byte(len(topDictBytes)>>8), byte(len(topDictBytes)))
	out = append(out, topDictBytes...)
	out = append(out, gsubrIdx...)
	if len(vstoreRaw) > 0 {
		out = append(out, vstoreRaw...)
	}
	if emitFDSelect {
		out = append(out, fdSelectRaw...)
	}
	out = append(out, charStringsIdx...)
	out = append(out, fdArrayIdx...)
	for i := range fdPrivs {
		if fdPrivs[i].present {
			out = append(out, fdPrivs[i].dictBytes...)
			out = append(out, fdPrivs[i].localSubrsIdx...)
		}
	}
	return out, nil
}

// buildSubsetCFF2Private 重写单个CFF2 Private字典及其可选局部子程序INDEX（静态烘焙时求值blend并移除vsindex/Subrs）
// 入参: data 完整CFF2字节, ownerDict 持有Private(18)项的Font DICT, localSubrs 局部子程序切片, bakeVar 是否静态烘焙, vstore 变体存储表, coords 归一化轴坐标切片
// 返回: cffSubsetPrivate 构造结果, error 格式或编码错误
func buildSubsetCFF2Private(data []byte, ownerDict map[int][]float64, localSubrs [][]byte, bakeVar bool, vstore *itemVariationStore, coords []float64) (cffSubsetPrivate, error) {
	vals := ownerDict[18]
	if len(vals) < 2 || !isFinite(vals[0]) || !isFinite(vals[1]) || vals[0] <= 0 || vals[1] < 0 || vals[1] > float64(len(data)) || vals[0] > float64(len(data)) {
		return cffSubsetPrivate{present: true}, nil
	}
	size := int(vals[0])
	off := int(vals[1])
	if size <= 0 || off < 0 || off > len(data) || size > len(data)-off {
		return cffSubsetPrivate{present: true}, nil
	}
	var base []byte
	var err error
	if bakeVar {
		base, err = bakeCFF2PrivateDict(data[off:off+size], vstore, coords)
	} else {
		base, err = stripCFF2DictOps(data[off:off+size], func(op int) bool { return op == 19 })
	}
	if err != nil {
		return cffSubsetPrivate{}, err
	}
	if bakeVar || len(localSubrs) == 0 {
		return cffSubsetPrivate{present: true, dictBytes: base}, nil
	}
	localSubrsIdx, err := encodeCFF2Index(localSubrs)
	if err != nil {
		return cffSubsetPrivate{}, err
	}
	dictLen := len(base) + 6
	dictBytes := make([]byte, 0, dictLen)
	dictBytes = append(dictBytes, base...)
	dictBytes, err = appendCFFDictInt32(dictBytes, dictLen)
	if err != nil {
		return cffSubsetPrivate{}, err
	}
	dictBytes = append(dictBytes, 19)
	return cffSubsetPrivate{
		present:       true,
		dictBytes:     dictBytes,
		localSubrsIdx: localSubrsIdx,
	}, nil
}

// bakeCFF2PrivateDict 在指定归一化轴坐标处求值CFF2 Private DICT中的vsindex与blend并输出静态DICT字节流
// 入参: raw 原始CFF2 Private DICT字节, vstore ItemVariationStore变体存储表, coords 归一化轴坐标切片
// 返回: []byte 静态烘焙后的Private DICT字节切片, error 格式或编码错误
func bakeCFF2PrivateDict(raw []byte, vstore *itemVariationStore, coords []float64) ([]byte, error) {
	out := make([]byte, 0, len(raw))
	var operands []float64
	vsIndex := 0
	for pos := 0; pos < len(raw); {
		b := raw[pos]
		pos++
		switch {
		case b == 22:
			if len(operands) > 0 {
				rawIdx := operands[len(operands)-1]
				if isFinite(rawIdx) && rawIdx >= 0 && rawIdx == math.Trunc(rawIdx) && vstore != nil && rawIdx < float64(len(vstore.datas)) {
					vsIndex = int(rawIdx)
				} else {
					vsIndex = -1
				}
			}
			operands = operands[:0]
		case b == 23:
			if len(operands) < 1 {
				return nil, fmt.Errorf("CFF2 Private DICT blend stack underflow")
			}
			rawBlends := operands[len(operands)-1]
			operands = operands[:len(operands)-1]
			if !isFinite(rawBlends) || rawBlends < 1 || rawBlends != math.Trunc(rawBlends) || rawBlends > float64(len(operands)) || vstore == nil || vsIndex < 0 || vsIndex >= len(vstore.datas) {
				return nil, fmt.Errorf("invalid CFF2 Private DICT blend state")
			}
			numBlends := int(rawBlends)
			d := &vstore.datas[vsIndex]
			k := len(d.regionIndices)
			if numBlends < 1 || numBlends > len(operands) || k > len(operands)-1 || numBlends > len(operands)/(k+1) {
				return nil, fmt.Errorf("CFF2 Private DICT blend operand underflow")
			}
			base := len(operands) - numBlends*(k+1)
			deltaStart := base + numBlends
			if len(coords) > 0 && k > 0 {
				scalars := make([]float64, k)
				for r, regIdx := range d.regionIndices {
					if int(regIdx) < len(vstore.regions) {
						scalars[r] = evalVariationRegionScalar(vstore.regions[regIdx], coords)
					}
				}
				for i := 0; i < numBlends; i++ {
					sum := 0.0
					off := deltaStart + i*k
					for r := 0; r < k; r++ {
						if scalars[r] != 0 {
							sum += operands[off+r] * scalars[r]
						}
					}
					operands[base+i] += sum
				}
			}
			operands = operands[:base+numBlends]
		case b <= 24:
			op := int(b)
			if b == 12 {
				if pos >= len(raw) {
					return nil, fmt.Errorf("truncated CFF2 escaped operator")
				}
				op = 1200 + int(raw[pos])
				pos++
			}
			if op != 19 {
				for _, v := range operands {
					var err error
					out, err = appendCFFDictNum(out, v)
					if err != nil {
						return nil, err
					}
				}
				if op >= 1200 {
					out = append(out, 12, byte(op-1200))
				} else {
					out = append(out, byte(op))
				}
			}
			operands = operands[:0]
		case b == 28:
			if pos+2 > len(raw) {
				return nil, fmt.Errorf("truncated CFF2 int16")
			}
			operands = append(operands, float64(int16(binary.BigEndian.Uint16(raw[pos:]))))
			pos += 2
		case b == 29:
			if pos+4 > len(raw) {
				return nil, fmt.Errorf("truncated CFF2 int32")
			}
			operands = append(operands, float64(int32(binary.BigEndian.Uint32(raw[pos:]))))
			pos += 4
		case b == 30:
			val, next, err := parseCFFReal(raw, pos)
			if err != nil {
				return nil, err
			}
			operands = append(operands, val)
			pos = next
		case b >= 32 && b <= 246:
			operands = append(operands, float64(int(b)-139))
		case b >= 247 && b <= 250:
			if pos >= len(raw) {
				return nil, fmt.Errorf("truncated CFF2 pos int")
			}
			operands = append(operands, float64((int(b)-247)*256+int(raw[pos])+108))
			pos++
		case b >= 251 && b <= 254:
			if pos >= len(raw) {
				return nil, fmt.Errorf("truncated CFF2 neg int")
			}
			operands = append(operands, float64(-(int(b)-251)*256-int(raw[pos])-108))
			pos++
		default:
			return nil, fmt.Errorf("invalid CFF2 dict byte %d", b)
		}
	}
	return out, nil
}

// appendCFFDictNum 将浮点或整数操作数编码为紧凑CFF DICT整数或BCD实数字节
// 入参: dst 目标字节切片, v 数值操作数
// 返回: []byte 追加编码后的字节切片, error 数值越界错误
func appendCFFDictNum(dst []byte, v float64) ([]byte, error) {
	if !isFinite(v) {
		v = 0
	}
	rounded := math.Round(v)
	if math.Abs(v-rounded) < 1e-6 && rounded >= math.MinInt32 && rounded <= math.MaxInt32 {
		n := int(rounded)
		switch {
		case n >= -107 && n <= 107:
			return append(dst, byte(n+139)), nil
		case n >= 108 && n <= 1131:
			d := n - 108
			return append(dst, byte(247+d/256), byte(d%256)), nil
		case n >= -1131 && n <= -108:
			d := -n - 108
			return append(dst, byte(251+d/256), byte(d%256)), nil
		case n >= -32768 && n <= 32767:
			u := uint16(int16(n))
			return append(dst, 28, byte(u>>8), byte(u)), nil
		default:
			return appendCFFDictInt32(dst, n)
		}
	}
	s := strconv.FormatFloat(v, 'g', 7, 64)
	dst = append(dst, 30)
	var nibs []byte
	for i := 0; i < len(s); i++ {
		switch s[i] {
		case '0', '1', '2', '3', '4', '5', '6', '7', '8', '9':
			nibs = append(nibs, s[i]-'0')
		case '.':
			nibs = append(nibs, 0xA)
		case '-':
			nibs = append(nibs, 0xE)
		case 'e', 'E':
			if i+1 < len(s) && s[i+1] == '-' {
				nibs = append(nibs, 0xC)
				i++
			} else {
				nibs = append(nibs, 0xB)
				if i+1 < len(s) && s[i+1] == '+' {
					i++
				}
			}
		}
	}
	nibs = append(nibs, 0xF)
	if len(nibs)&1 != 0 {
		nibs = append(nibs, 0xF)
	}
	for i := 0; i < len(nibs); i += 2 {
		dst = append(dst, (nibs[i]<<4)|nibs[i+1])
	}
	return dst, nil
}

// stripCFF2DictOps 按原顺序保留CFF2字典中非过滤操作码的原始编码条目（支持22/23/24操作符）
// 入参: raw 原始CFF2 DICT字节, skip 过滤判定回调
// 返回: []byte 过滤后的DICT字节, error 格式错误
func stripCFF2DictOps(raw []byte, skip func(op int) bool) ([]byte, error) {
	out := make([]byte, 0, len(raw))
	for pos := 0; pos < len(raw); {
		entryStart := pos
		var op int
		hasOp := false
		for pos < len(raw) {
			b := raw[pos]
			pos++
			switch {
			case b <= 24:
				op = int(b)
				if b == 12 {
					if pos >= len(raw) {
						return nil, fmt.Errorf("truncated CFF2 escaped operator")
					}
					op = 1200 + int(raw[pos])
					pos++
				}
				hasOp = true
			case b == 28:
				if pos+2 > len(raw) {
					return nil, fmt.Errorf("truncated CFF2 int16")
				}
				pos += 2
			case b == 29:
				if pos+4 > len(raw) {
					return nil, fmt.Errorf("truncated CFF2 int32")
				}
				pos += 4
			case b == 30:
				ended := false
				for pos < len(raw) {
					nb := raw[pos]
					pos++
					if nb>>4 == 0xF || nb&0x0F == 0xF {
						ended = true
						break
					}
				}
				if !ended {
					return nil, fmt.Errorf("unterminated CFF2 real")
				}
			case b >= 32 && b <= 246:
			case b >= 247 && b <= 254:
				if pos >= len(raw) {
					return nil, fmt.Errorf("truncated CFF2 int")
				}
				pos++
			default:
				return nil, fmt.Errorf("invalid CFF2 dict byte %d", b)
			}
			if hasOp {
				break
			}
		}
		if !hasOp {
			return nil, fmt.Errorf("unterminated CFF2 dict entry")
		}
		if !skip(op) {
			out = append(out, raw[entryStart:pos]...)
		}
	}
	return out, nil
}

// encodeCFF2SubsetFDSelect 将紧凑GID对应的FD索引数组编码为最紧凑的CFF2 FDSelect Format 0、3或4
// 入参: fds 按新GID排列的16位FD索引切片
// 返回: []byte 编码后的CFF2 FDSelect字节切片
func encodeCFF2SubsetFDSelect(fds []uint16) []byte {
	maxFD := uint16(0)
	for _, fd := range fds {
		if fd > maxFD {
			maxFD = fd
		}
	}
	if maxFD <= 0xFF && len(fds) <= 0xFFFF {
		fds8 := make([]uint8, len(fds))
		for i, fd := range fds {
			fds8[i] = uint8(fd)
		}
		return encodeCFFSubsetFDSelect(fds8)
	}
	type fdRange4 struct {
		first uint32
		fd    uint16
	}
	var ranges []fdRange4
	for i, fd := range fds {
		if n := len(ranges); n == 0 || ranges[n-1].fd != fd {
			ranges = append(ranges, fdRange4{first: uint32(i), fd: fd})
		}
	}
	out := make([]byte, 5+len(ranges)*6+4)
	out[0] = 4
	binary.BigEndian.PutUint32(out[1:5], uint32(len(ranges)))
	for i, r := range ranges {
		off := 5 + i*6
		binary.BigEndian.PutUint32(out[off:off+4], r.first)
		binary.BigEndian.PutUint16(out[off+4:off+6], r.fd)
	}
	binary.BigEndian.PutUint32(out[len(out)-4:], uint32(len(fds)))
	return out
}

// encodedCFF2IndexSize 计算指定条目长度切片编码为CFF2 32位计数INDEX后的精确字节数
// 入参: lens 各条目字节长度切片
// 返回: int INDEX总字节长度, error 溢出错误
func encodedCFF2IndexSize(lens []int) (int, error) {
	if len(lens) == 0 {
		return 4, nil
	}
	var total uint64
	for _, n := range lens {
		if n < 0 {
			return 0, fmt.Errorf("negative CFF2 INDEX item size")
		}
		total += uint64(n)
		if total > 0xFFFFFFFF-1 {
			return 0, fmt.Errorf("CFF2 INDEX offset exceeds uint32 limit")
		}
	}
	offSize := cffOffSize(1 + total)
	size := 5 + uint64(len(lens)+1)*uint64(offSize) + total
	if size > math.MaxInt32 {
		return 0, fmt.Errorf("CFF2 INDEX size %d exceeds int32 limit", size)
	}
	return int(size), nil
}

// encodeCFF2Index 将字节条目切片编码为紧凑的CFF2 32位计数INDEX结构
// 入参: items 条目字节切片列表
// 返回: []byte 编码后的CFF2 INDEX字节切片, error 偏移溢出错误
func encodeCFF2Index(items [][]byte) ([]byte, error) {
	count := len(items)
	if count == 0 {
		return []byte{0, 0, 0, 0}, nil
	}
	var total uint64
	for _, item := range items {
		total += uint64(len(item))
		if total > 0xFFFFFFFF-1 {
			return nil, fmt.Errorf("CFF2 INDEX offset exceeds uint32 limit")
		}
	}
	offSize := cffOffSize(1 + total)
	size := 5 + uint64(count+1)*uint64(offSize) + total
	if size > math.MaxInt32 {
		return nil, fmt.Errorf("CFF2 INDEX size %d exceeds int32 limit", size)
	}
	out := make([]byte, int(size))
	binary.BigEndian.PutUint32(out[0:4], uint32(count))
	out[4] = byte(offSize)
	off := uint64(1)
	pos := 5
	writeOff := func(v uint64) {
		for k := offSize - 1; k >= 0; k-- {
			out[pos] = byte(v >> (uint(k) * 8))
			pos++
		}
	}
	writeOff(off)
	for _, item := range items {
		off += uint64(len(item))
		writeOff(off)
	}
	for _, item := range items {
		pos += copy(out[pos:], item)
	}
	return out, nil
}

// buildCompactCFF1Table 将保留字形与裁剪子程序按紧凑新GID重排编码为合规CFF 1.0字节流（支持非CID与CID-keyed）
// 入参: data 原CFF表字节, prog 已解析CFF程序, oldGIDs 升序保留旧GID列表, usedGlobal 全局子程序使用标记, usedTopLocal 非CID局部子程序使用标记, usedFDLocal CID各FD局部子程序使用标记
// 返回: []byte 重建后的CFF 1.0表字节切片, error 结构或溢出错误
func buildCompactCFF1Table(data []byte, prog *cffProgram, oldGIDs []uint16, usedGlobal, usedTopLocal []bool, usedFDLocal [][]bool) ([]byte, error) {
	if len(data) < 4 || data[0] != 1 {
		return nil, fmt.Errorf("invalid CFF header")
	}
	hdrSize := int(data[2])
	if hdrSize < 4 || hdrSize > len(data) {
		return nil, fmt.Errorf("invalid CFF header size")
	}
	names, pos, err := readCFFIndex(data, hdrSize)
	if err != nil || len(names) == 0 {
		return nil, fmt.Errorf("invalid CFF Name INDEX")
	}
	tops, pos, err := readCFFIndex(data, pos)
	if err != nil || len(tops) == 0 {
		return nil, fmt.Errorf("invalid CFF Top DICT INDEX")
	}
	stringsIdx, _, err := readCFFIndex(data, pos)
	if err != nil {
		return nil, err
	}
	topDict, err := parseCFFDict(tops[0])
	if err != nil {
		return nil, err
	}
	newNumGlyphs := len(oldGIDs)
	newCharStrings := make([][]byte, newNumGlyphs)
	for newIdx, oldG := range oldGIDs {
		cs := prog.charStrings[oldG]
		if len(cs) == 0 {
			cs = cffSubsetEmptyCharString
		}
		newCharStrings[newIdx] = cs
	}
	newGlobalSubrs := trimCFFSubrs(prog.globalSubrs, usedGlobal)
	origCharsetOff := 0
	if v, ok := cffDictInt(topDict, 15); ok {
		origCharsetOff = v
	}
	origSIDs := parseCFFCharset(data, origCharsetOff, len(prog.charStrings))
	newSIDs := make([]uint16, newNumGlyphs)
	for newIdx, oldG := range oldGIDs {
		if int(oldG) < len(origSIDs) {
			newSIDs[newIdx] = origSIDs[oldG]
		}
	}
	charsetRaw := encodeCFFSubsetCharset(newSIDs)
	var fdSelectRaw []byte
	var fdBases [][]byte
	var fdPrivs []cffSubsetPrivate
	var topPriv cffSubsetPrivate
	if prog.cid {
		fdArrOff, ok := cffDictInt(topDict, 1236)
		if !ok || fdArrOff <= 0 || fdArrOff >= len(data) {
			return nil, fmt.Errorf("missing CID CFF FDArray")
		}
		origFDRaw, _, err := readCFFIndex(data, fdArrOff)
		if err != nil || len(origFDRaw) == 0 {
			return nil, fmt.Errorf("invalid CID CFF FDArray")
		}
		oldFDToNew := make(map[uint16]uint8)
		var usedOldFDs []uint16
		newFDs := make([]uint8, newNumGlyphs)
		for newIdx, oldG := range oldGIDs {
			oldFD := uint16(0)
			if int(oldG) < len(prog.fdSelect) {
				oldFD = prog.fdSelect[oldG]
			}
			if int(oldFD) >= len(origFDRaw) {
				oldFD = 0
			}
			newFD, exists := oldFDToNew[oldFD]
			if !exists {
				if len(usedOldFDs) >= 256 {
					return nil, fmt.Errorf("CFF1 FDArray count exceeds 256")
				}
				newFD = uint8(len(usedOldFDs))
				oldFDToNew[oldFD] = newFD
				usedOldFDs = append(usedOldFDs, oldFD)
			}
			newFDs[newIdx] = newFD
		}
		fdSelectRaw = encodeCFFSubsetFDSelect(newFDs)
		fdBases = make([][]byte, len(usedOldFDs))
		fdPrivs = make([]cffSubsetPrivate, len(usedOldFDs))
		for newFD, oldFD := range usedOldFDs {
			entry := origFDRaw[oldFD]
			base, err := stripCFFDictOps(entry, func(op int) bool { return op == 18 })
			if err != nil {
				return nil, err
			}
			fdBases[newFD] = base
			fdict, err := parseCFFDict(entry)
			if err != nil {
				return nil, err
			}
			var localSubrs [][]byte
			var usedLocal []bool
			if int(oldFD) < len(prog.fontDicts) {
				localSubrs = prog.fontDicts[oldFD].private.localSubrs
			}
			if int(oldFD) < len(usedFDLocal) {
				usedLocal = usedFDLocal[oldFD]
			}
			priv, err := buildSubsetCFFPrivate(data, fdict, localSubrs, usedLocal, true)
			if err != nil {
				return nil, err
			}
			fdPrivs[newFD] = priv
		}
	} else {
		priv, err := buildSubsetCFFPrivate(data, topDict, prog.private.localSubrs, usedTopLocal, false)
		if err != nil {
			return nil, err
		}
		topPriv = priv
	}
	topBase, err := stripCFFDictOps(tops[0], func(op int) bool {
		switch op {
		case 15, 16, 17, 18, 1236, 1237:
			return true
		}
		return false
	})
	if err != nil {
		return nil, err
	}
	topDictLen := len(topBase) + 6 + 6
	if !prog.cid && topPriv.present {
		topDictLen += 11
	}
	if prog.cid {
		topDictLen += 7 + 7
	}
	nameIdx, err := encodeCFFIndex(names[:1])
	if err != nil {
		return nil, err
	}
	topDictIdxLen, err := encodedCFFIndexSize([]int{topDictLen})
	if err != nil {
		return nil, err
	}
	strIdx, err := encodeCFFIndex(stringsIdx)
	if err != nil {
		return nil, err
	}
	gsubrIdx, err := encodeCFFIndex(newGlobalSubrs)
	if err != nil {
		return nil, err
	}
	charStringsIdx, err := encodeCFFIndex(newCharStrings)
	if err != nil {
		return nil, err
	}
	cursor := int64(4) + int64(len(nameIdx)) + int64(topDictIdxLen) + int64(len(strIdx)) + int64(len(gsubrIdx))
	newCharsetOff := cursor
	cursor += int64(len(charsetRaw))
	newFDSelectOff := int64(0)
	if prog.cid {
		newFDSelectOff = cursor
		cursor += int64(len(fdSelectRaw))
	}
	newCharStringsOff := cursor
	cursor += int64(len(charStringsIdx))
	if !prog.cid && topPriv.present {
		if cursor > math.MaxInt32 {
			return nil, fmt.Errorf("CFF Private offset exceeds int32 limit")
		}
		topPriv.offset = int(cursor)
		cursor += int64(len(topPriv.dictBytes)) + int64(len(topPriv.localSubrsIdx))
	}
	newFDArrayOff := int64(0)
	var fdArrayIdx []byte
	if prog.cid {
		newFDArrayOff = cursor
		fdLens := make([]int, len(fdBases))
		for i := range fdBases {
			fdLens[i] = len(fdBases[i])
			if fdPrivs[i].present {
				fdLens[i] += 11
			}
		}
		fdIdxLen, err := encodedCFFIndexSize(fdLens)
		if err != nil {
			return nil, err
		}
		cursor += int64(fdIdxLen)
		for i := range fdPrivs {
			if fdPrivs[i].present {
				if cursor > math.MaxInt32 {
					return nil, fmt.Errorf("CFF FD Private offset exceeds int32 limit")
				}
				fdPrivs[i].offset = int(cursor)
				cursor += int64(len(fdPrivs[i].dictBytes)) + int64(len(fdPrivs[i].localSubrsIdx))
			}
		}
		fdEntries := make([][]byte, len(fdBases))
		for i := range fdBases {
			buf := make([]byte, 0, fdLens[i])
			buf = append(buf, fdBases[i]...)
			if fdPrivs[i].present {
				buf, err = appendCFFDictInt32(buf, len(fdPrivs[i].dictBytes))
				if err != nil {
					return nil, err
				}
				buf, err = appendCFFDictInt32(buf, fdPrivs[i].offset)
				if err != nil {
					return nil, err
				}
				buf = append(buf, 18)
			}
			fdEntries[i] = buf
		}
		fdArrayIdx, err = encodeCFFIndex(fdEntries)
		if err != nil {
			return nil, err
		}
	}
	if cursor > math.MaxInt32 {
		return nil, fmt.Errorf("CFF table size %d exceeds int32 limit", cursor)
	}
	topDictBytes := make([]byte, 0, topDictLen)
	topDictBytes = append(topDictBytes, topBase...)
	topDictBytes, err = appendCFFDictInt32(topDictBytes, int(newCharsetOff))
	if err != nil {
		return nil, err
	}
	topDictBytes = append(topDictBytes, 15)
	topDictBytes, err = appendCFFDictInt32(topDictBytes, int(newCharStringsOff))
	if err != nil {
		return nil, err
	}
	topDictBytes = append(topDictBytes, 17)
	if !prog.cid && topPriv.present {
		topDictBytes, err = appendCFFDictInt32(topDictBytes, len(topPriv.dictBytes))
		if err != nil {
			return nil, err
		}
		topDictBytes, err = appendCFFDictInt32(topDictBytes, topPriv.offset)
		if err != nil {
			return nil, err
		}
		topDictBytes = append(topDictBytes, 18)
	}
	if prog.cid {
		topDictBytes, err = appendCFFDictInt32(topDictBytes, int(newFDArrayOff))
		if err != nil {
			return nil, err
		}
		topDictBytes = append(topDictBytes, 12, 36)
		topDictBytes, err = appendCFFDictInt32(topDictBytes, int(newFDSelectOff))
		if err != nil {
			return nil, err
		}
		topDictBytes = append(topDictBytes, 12, 37)
	}
	topDictIdx, err := encodeCFFIndex([][]byte{topDictBytes})
	if err != nil {
		return nil, err
	}
	if len(topDictIdx) != topDictIdxLen {
		return nil, fmt.Errorf("CFF Top DICT size mismatch")
	}
	out := make([]byte, 0, int(cursor))
	out = append(out, 1, 0, 4, 4)
	out = append(out, nameIdx...)
	out = append(out, topDictIdx...)
	out = append(out, strIdx...)
	out = append(out, gsubrIdx...)
	out = append(out, charsetRaw...)
	if prog.cid {
		out = append(out, fdSelectRaw...)
	}
	out = append(out, charStringsIdx...)
	if !prog.cid && topPriv.present {
		out = append(out, topPriv.dictBytes...)
		out = append(out, topPriv.localSubrsIdx...)
	}
	if prog.cid {
		out = append(out, fdArrayIdx...)
		for i := range fdPrivs {
			if fdPrivs[i].present {
				out = append(out, fdPrivs[i].dictBytes...)
				out = append(out, fdPrivs[i].localSubrsIdx...)
			}
		}
	}
	return out, nil
}

// buildSubsetCFFPrivate 提取并重写单个CFF Private字典及裁剪后的局部子程序INDEX
// 入参: data 完整CFF字节, ownerDict 持有Private(18)项的字典, localSubrs 局部子程序切片, usedLocal 局部子程序使用标记, requirePrivate 是否强制保留Private项
// 返回: cffSubsetPrivate 构造结果, error 格式或编码错误
func buildSubsetCFFPrivate(data []byte, ownerDict map[int][]float64, localSubrs [][]byte, usedLocal []bool, requirePrivate bool) (cffSubsetPrivate, error) {
	vals := ownerDict[18]
	if len(vals) < 2 {
		if requirePrivate {
			return cffSubsetPrivate{present: true}, nil
		}
		return cffSubsetPrivate{}, nil
	}
	size := int(vals[0])
	off := int(vals[1])
	if size <= 0 || off < 0 || off > len(data) || size > len(data)-off {
		if requirePrivate {
			return cffSubsetPrivate{present: true}, nil
		}
		return cffSubsetPrivate{}, nil
	}
	base, err := stripCFFDictOps(data[off:off+size], func(op int) bool { return op == 19 })
	if err != nil {
		return cffSubsetPrivate{}, err
	}
	trimmed := trimCFFSubrs(localSubrs, usedLocal)
	if len(trimmed) == 0 {
		return cffSubsetPrivate{present: true, dictBytes: base}, nil
	}
	localSubrsIdx, err := encodeCFFIndex(trimmed)
	if err != nil {
		return cffSubsetPrivate{}, err
	}
	dictLen := len(base) + 6
	dictBytes := make([]byte, 0, dictLen)
	dictBytes = append(dictBytes, base...)
	dictBytes, err = appendCFFDictInt32(dictBytes, dictLen)
	if err != nil {
		return cffSubsetPrivate{}, err
	}
	dictBytes = append(dictBytes, 19)
	return cffSubsetPrivate{
		present:       true,
		dictBytes:     dictBytes,
		localSubrsIdx: localSubrsIdx,
	}, nil
}

// trimCFFSubrs 裁剪未引用的CFF子程序，同时维持原始subrBias档位与已用子程序索引不变
// 入参: subrs 原始子程序切片, used 可达标记切片
// 返回: [][]byte 裁剪后的子程序切片
func trimCFFSubrs(subrs [][]byte, used []bool) [][]byte {
	lastUsed := -1
	for i := 0; i < len(subrs) && i < len(used); i++ {
		if used[i] {
			lastUsed = i
		}
	}
	if lastUsed < 0 {
		return nil
	}
	minCount := 0
	if len(subrs) >= 33900 {
		minCount = 33900
	} else if len(subrs) >= 1240 {
		minCount = 1240
	}
	keepCount := lastUsed + 1
	if keepCount < minCount {
		keepCount = minCount
	}
	if keepCount > len(subrs) {
		keepCount = len(subrs)
	}
	out := make([][]byte, keepCount)
	for i := 0; i < keepCount; i++ {
		if i < len(used) && used[i] {
			out[i] = subrs[i]
		} else {
			out[i] = cffSubsetEmptySubr
		}
	}
	return out
}

// stripCFFDictOps 按原顺序保留CFF字典中非过滤操作码的原始编码条目
// 入参: raw 原始DICT字节, skip 过滤判定回调
// 返回: []byte 过滤后的DICT字节, error 格式错误
func stripCFFDictOps(raw []byte, skip func(op int) bool) ([]byte, error) {
	out := make([]byte, 0, len(raw))
	for pos := 0; pos < len(raw); {
		entryStart := pos
		var op int
		hasOp := false
		for pos < len(raw) {
			b := raw[pos]
			pos++
			switch {
			case b <= 21:
				op = int(b)
				if b == 12 {
					if pos >= len(raw) {
						return nil, fmt.Errorf("truncated CFF escaped operator")
					}
					op = 1200 + int(raw[pos])
					pos++
				}
				hasOp = true
			case b == 28:
				if pos+2 > len(raw) {
					return nil, fmt.Errorf("truncated CFF int16")
				}
				pos += 2
			case b == 29:
				if pos+4 > len(raw) {
					return nil, fmt.Errorf("truncated CFF int32")
				}
				pos += 4
			case b == 30:
				ended := false
				for pos < len(raw) {
					nb := raw[pos]
					pos++
					if nb>>4 == 0xF || nb&0x0F == 0xF {
						ended = true
						break
					}
				}
				if !ended {
					return nil, fmt.Errorf("unterminated CFF real")
				}
			case b >= 32 && b <= 246:
			case b >= 247 && b <= 254:
				if pos >= len(raw) {
					return nil, fmt.Errorf("truncated CFF int")
				}
				pos++
			default:
				return nil, fmt.Errorf("invalid CFF dict byte %d", b)
			}
			if hasOp {
				break
			}
		}
		if !hasOp {
			return nil, fmt.Errorf("unterminated CFF dict entry")
		}
		if !skip(op) {
			out = append(out, raw[entryStart:pos]...)
		}
	}
	return out, nil
}

// encodeCFFSubsetCharset 将紧凑GID对应的SID/CID数组编码为最紧凑的CFF Charset Format 0或Format 1/2
// 入参: sids 按新GID排列的SID或CID切片（sids[0]为.notdef）
// 返回: []byte 编码后的CFF Charset字节切片
func encodeCFFSubsetCharset(sids []uint16) []byte {
	if len(sids) <= 1 {
		return []byte{0}
	}
	body := sids[1:]
	type csRange struct {
		first uint16
		nLeft uint16
	}
	var ranges1 []csRange
	var ranges2 []csRange
	for _, id := range body {
		if n := len(ranges1); n > 0 && uint32(ranges1[n-1].first)+uint32(ranges1[n-1].nLeft)+1 == uint32(id) && ranges1[n-1].nLeft < 255 {
			ranges1[n-1].nLeft++
		} else {
			ranges1 = append(ranges1, csRange{first: id})
		}
		if n := len(ranges2); n > 0 && uint32(ranges2[n-1].first)+uint32(ranges2[n-1].nLeft)+1 == uint32(id) && ranges2[n-1].nLeft < 0xFFFF {
			ranges2[n-1].nLeft++
		} else {
			ranges2 = append(ranges2, csRange{first: id})
		}
	}
	f0Size := 1 + len(body)*2
	f1Size := 1 + len(ranges1)*3
	f2Size := 1 + len(ranges2)*4
	if f1Size <= f0Size && f1Size <= f2Size {
		out := make([]byte, f1Size)
		out[0] = 1
		for i, r := range ranges1 {
			off := 1 + i*3
			binary.BigEndian.PutUint16(out[off:], r.first)
			out[off+2] = byte(r.nLeft)
		}
		return out
	}
	if f2Size < f0Size {
		out := make([]byte, f2Size)
		out[0] = 2
		for i, r := range ranges2 {
			off := 1 + i*4
			binary.BigEndian.PutUint16(out[off:], r.first)
			binary.BigEndian.PutUint16(out[off+2:], r.nLeft)
		}
		return out
	}
	out := make([]byte, f0Size)
	out[0] = 0
	for i, id := range body {
		binary.BigEndian.PutUint16(out[1+i*2:], id)
	}
	return out
}

// encodeCFFSubsetFDSelect 将紧凑GID对应的FD索引数组编码为最紧凑的FDSelect Format 0或Format 3
// 入参: fds 按新GID排列的FD索引切片
// 返回: []byte 编码后的CFF FDSelect字节切片
func encodeCFFSubsetFDSelect(fds []uint8) []byte {
	type fdRange struct {
		first uint16
		fd    uint8
	}
	var ranges []fdRange
	for i, fd := range fds {
		if n := len(ranges); n == 0 || ranges[n-1].fd != fd {
			ranges = append(ranges, fdRange{first: uint16(i), fd: fd})
		}
	}
	f0Size := 1 + len(fds)
	f3Size := 3 + len(ranges)*3 + 2
	if len(fds) <= 0xFFFF && len(ranges) <= 0xFFFF && f3Size < f0Size {
		out := make([]byte, f3Size)
		out[0] = 3
		binary.BigEndian.PutUint16(out[1:3], uint16(len(ranges)))
		for i, r := range ranges {
			off := 3 + i*3
			binary.BigEndian.PutUint16(out[off:], r.first)
			out[off+2] = r.fd
		}
		binary.BigEndian.PutUint16(out[f3Size-2:], uint16(len(fds)))
		return out
	}
	out := make([]byte, f0Size)
	out[0] = 0
	copy(out[1:], fds)
	return out
}

// encodedCFFIndexSize 计算指定条目长度切片编码为CFF INDEX后的精确字节数
// 入参: lens 各条目字节长度切片
// 返回: int INDEX总字节长度, error 数量或偏移溢出错误
func encodedCFFIndexSize(lens []int) (int, error) {
	if len(lens) == 0 {
		return 2, nil
	}
	if len(lens) > 0xFFFF {
		return 0, fmt.Errorf("CFF INDEX item count %d exceeds 65535", len(lens))
	}
	var total uint64
	for _, n := range lens {
		if n < 0 {
			return 0, fmt.Errorf("negative CFF INDEX item size")
		}
		total += uint64(n)
		if total > 0xFFFFFFFF-1 {
			return 0, fmt.Errorf("CFF INDEX offset exceeds uint32 limit")
		}
	}
	offSize := cffOffSize(1 + total)
	size := 3 + uint64(len(lens)+1)*uint64(offSize) + total
	if size > math.MaxInt32 {
		return 0, fmt.Errorf("CFF INDEX size %d exceeds int32 limit", size)
	}
	return int(size), nil
}

// encodeCFFIndex 将字节条目切片编码为紧凑的CFF 1.0 INDEX结构
// 入参: items 条目字节切片列表
// 返回: []byte 编码后的INDEX字节切片, error 数量或偏移溢出错误
func encodeCFFIndex(items [][]byte) ([]byte, error) {
	count := len(items)
	if count == 0 {
		return []byte{0, 0}, nil
	}
	if count > 0xFFFF {
		return nil, fmt.Errorf("CFF INDEX item count %d exceeds 65535", count)
	}
	var total uint64
	for _, item := range items {
		total += uint64(len(item))
		if total > 0xFFFFFFFF-1 {
			return nil, fmt.Errorf("CFF INDEX offset exceeds uint32 limit")
		}
	}
	offSize := cffOffSize(1 + total)
	size := 3 + uint64(count+1)*uint64(offSize) + total
	if size > math.MaxInt32 {
		return nil, fmt.Errorf("CFF INDEX size %d exceeds int32 limit", size)
	}
	out := make([]byte, int(size))
	binary.BigEndian.PutUint16(out[0:], uint16(count))
	out[2] = byte(offSize)
	off := uint64(1)
	pos := 3
	writeOff := func(v uint64) {
		for k := offSize - 1; k >= 0; k-- {
			out[pos] = byte(v >> (uint(k) * 8))
			pos++
		}
	}
	writeOff(off)
	for _, item := range items {
		off += uint64(len(item))
		writeOff(off)
	}
	for _, item := range items {
		pos += copy(out[pos:], item)
	}
	return out, nil
}

// cffOffSize 返回表示指定最大1基偏移值所需的最小字节数(1..4)
// 入参: maxOff 最大偏移值
// 返回: int 偏移字段字节宽度
func cffOffSize(maxOff uint64) int {
	switch {
	case maxOff <= 0xFF:
		return 1
	case maxOff <= 0xFFFF:
		return 2
	case maxOff <= 0xFFFFFF:
		return 3
	default:
		return 4
	}
}

// appendCFFDictInt32 以固定5字节int32格式向CFF DICT缓冲区追加整数操作数
// 入参: dst 目标字节切片, v 整数值
// 返回: []byte 追加后的字节切片, error 超出int32范围错误
func appendCFFDictInt32(dst []byte, v int) ([]byte, error) {
	if v < math.MinInt32 || v > math.MaxInt32 {
		return nil, fmt.Errorf("CFF DICT int32 value %d out of range", v)
	}
	var b [5]byte
	b[0] = 29
	binary.BigEndian.PutUint32(b[1:], uint32(int32(v)))
	return append(dst, b[:]...), nil
}
