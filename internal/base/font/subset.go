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
	"bytes"
	"encoding/binary"
	"fmt"
	"slices"
	"sort"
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

// SubsetSFNT 按实际使用Unicode字符集合对TrueType SFNT字体安全裁剪字形并重建有效目录表与校验和，遇非TrueType或TTC安全返回规范单face SFNT
// 入参: data SFNT或TTC字体原始字节切片, usedRunes 需保留的Unicode码点集合
// 返回: []byte 子集化或规范封装后的单face SFNT字节切片, error 头部格式无效错误
func SubsetSFNT(data []byte, usedRunes map[rune]bool) ([]byte, error) {
	return SubsetSFNTFace(data, 0, usedRunes)
}

// SubsetSFNTFace 按实际使用Unicode字符集合对SFNT或TTC指定字面安全裁剪字形并重建有效目录表与校验和
// 入参: data SFNT或TTC字体原始字节切片, faceIndex TTC集合中的零基字体面索引, usedRunes 需保留的Unicode码点集合
// 返回: []byte 子集化或规范封装后的单face SFNT字节切片, error 头部格式或字面索引无效错误
func SubsetSFNTFace(data []byte, faceIndex int, usedRunes map[rune]bool) ([]byte, error) {
	if len(data) < 12 {
		return nil, fmt.Errorf("truncated SFNT header")
	}
	isTTC := string(data[:4]) == "ttcf"
	tables, sfntTag, err := fileTablesAndTag(data, faceIndex)
	if err != nil {
		return nil, err
	}
	head := tables["head"]
	maxp := tables["maxp"]
	hhea := tables["hhea"]
	hmtx := tables["hmtx"]
	glyf := tables["glyf"]
	locaRaw := tables["loca"]
	cmap := tables["cmap"]
	hasAdvancedTable := false
	for _, tag := range []string{"CFF ", "CFF2", "fvar", "gvar", "COLR", "CPAL", "sbix", "CBDT", "CBLC", "SVG ", "GSUB", "GPOS"} {
		if len(tables[tag]) > 0 {
			hasAdvancedTable = true
			break
		}
	}
	if hasAdvancedTable || len(head) < 54 || len(maxp) < 6 || len(hhea) < 36 || len(hmtx) < 4 || len(glyf) == 0 || len(locaRaw) == 0 || len(cmap) < 4 {
		if !isTTC {
			return bytes.Clone(data), nil
		}
		return assembleSFNT(tables, sfntTag), nil
	}
	numGlyphs := int(binary.BigEndian.Uint16(maxp[4:]))
	if numGlyphs <= 0 {
		if !isTTC {
			return bytes.Clone(data), nil
		}
		return assembleSFNT(tables, sfntTag), nil
	}
	indexToLocFmt := int16(binary.BigEndian.Uint16(head[50:]))
	numHMetrics := int(binary.BigEndian.Uint16(hhea[34:]))
	if numHMetrics <= 0 {
		numHMetrics = 1
	}
	loca := parseLoca(locaRaw, numGlyphs, indexToLocFmt, len(glyf))
	cmapSub, symbolic := selectCmapSubtable(cmap)
	if len(cmapSub) < 4 {
		if !isTTC {
			return bytes.Clone(data), nil
		}
		return assembleSFNT(tables, sfntTag), nil
	}
	keepSet := map[uint16]bool{0: true}
	queue := []uint16{0}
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
		if !keepSet[gid] {
			keepSet[gid] = true
			queue = append(queue, gid)
		}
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
	newGlyf := make([]byte, 0, len(glyf)/4+64)
	newLocaOffs := make([]uint32, newNumGlyphs+1)
	for newIdx, oldGID := range oldGIDs {
		newLocaOffs[newIdx] = uint32(len(newGlyf))
		if int(oldGID)+1 >= len(loca) {
			continue
		}
		start := loca[oldGID]
		end := loca[oldGID+1]
		if end <= start || uint64(end) > uint64(len(glyf)) {
			continue
		}
		raw := bytes.Clone(glyf[start:end])
		if len(raw) >= 10 && int16(binary.BigEndian.Uint16(raw[0:2])) < 0 {
			remapCompositeGlyphGIDs(raw[10:], oldToNew)
		}
		newGlyf = append(newGlyf, raw...)
		for len(newGlyf)&3 != 0 {
			newGlyf = append(newGlyf, 0)
		}
	}
	newLocaOffs[newNumGlyphs] = uint32(len(newGlyf))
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
		if !isTTC {
			return bytes.Clone(data), nil
		}
		return assembleSFNT(tables, sfntTag), nil
	}
	outTables := make(map[string][]byte, 14)
	outTables["head"] = newHead
	outTables["hhea"] = newHhea
	outTables["maxp"] = newMaxp
	outTables["hmtx"] = newHmtx
	outTables["loca"] = newLoca
	outTables["glyf"] = newGlyf
	outTables["cmap"] = newCmap
	for _, tag := range []string{"OS/2", "name", "cvt ", "fpgm", "prep", "gasp"} {
		if raw, ok := tables[tag]; ok && len(raw) > 0 {
			outTables[tag] = bytes.Clone(raw)
		}
	}
	if post, ok := tables["post"]; ok && len(post) >= 32 {
		newPost := bytes.Clone(post[:32])
		binary.BigEndian.PutUint32(newPost[0:4], 0x00030000)
		outTables["post"] = newPost
	}
	return assembleSFNT(outTables, sfntTag), nil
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

// assembleSFNT 按OpenType规范重新打包SFNT表目录、4字节对齐表体及head.checkSumAdjustment
// 入参: tables 4字节表标签到表数据的映射, sfntTag SFNT版本签名（0时默认0x00010000）
// 返回: []byte 完整规范的单face SFNT字体字节切片
func assembleSFNT(tables map[string][]byte, sfntTag uint32) []byte {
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
	headerLen := 12 + numTables*16
	totalLen := headerLen
	for _, tag := range tags {
		tLen := len(tables[tag])
		totalLen += (tLen + 3) &^ 3
	}
	out := make([]byte, totalLen)
	binary.BigEndian.PutUint32(out[0:4], sfntTag)
	binary.BigEndian.PutUint16(out[4:6], uint16(numTables))
	binary.BigEndian.PutUint16(out[6:8], uint16(searchRange))
	binary.BigEndian.PutUint16(out[8:10], uint16(entrySelector))
	binary.BigEndian.PutUint16(out[10:12], uint16(rangeShift))
	dataOff := headerLen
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
	return out
}
