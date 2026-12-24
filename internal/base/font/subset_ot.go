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
	"math"
	"slices"
	"sort"
)

// otGIDClass 记录单个字形编号及其OpenType分类编号
type otGIDClass struct {
	gid uint16
	cls uint16
}

// subsetOTLookup 保存裁剪重映射后的单个OpenType Lookup元数据与有效子表字节切片
type subsetOTLookup struct {
	lookupType    uint16
	lookupFlag    uint16
	markFilterSet uint16
	subtables     [][]byte
}

// collectSubsetGSUBDependencies 按活跃GSUB排版特性迭代不动点收集保留字形可达的替换字形编号
// 入参: gsub GSUB表原始字节切片, keepSet 保留字形集合（就地扩充）, numGlyphs 源字体字形总数
func collectSubsetGSUBDependencies(gsub []byte, keepSet map[uint16]bool, numGlyphs int) {
	if len(gsub) < 10 || len(keepSet) == 0 || numGlyphs <= 0 {
		return
	}
	llOff := int(binary.BigEndian.Uint16(gsub[8:10]))
	if llOff == 0 || llOff+2 > len(gsub) {
		return
	}
	lookupCount := int(binary.BigEndian.Uint16(gsub[llOff : llOff+2]))
	if lookupCount <= 0 || llOff+2+lookupCount*2 > len(gsub) {
		return
	}
	activeLookups := make(map[uint16]bool)
	featMap := collectFeatureLookupMap(gsub, nil, gsubTrackedFeatures, lookupCount)
	if len(featMap) > 0 {
		for _, idxs := range featMap {
			for _, idx := range idxs {
				activeLookups[idx] = true
			}
		}
	} else {
		for i := 0; i < lookupCount; i++ {
			activeLookups[uint16(i)] = true
		}
	}
	expandQueue := make([]uint16, 0, len(activeLookups))
	for idx := range activeLookups {
		expandQueue = append(expandQueue, idx)
	}
	for head := 0; head < len(expandQueue); head++ {
		idx := expandQueue[head]
		lType, _, _, subs := readLookupInfo(gsub, llOff, idx, gsubTypeExtension)
		if lType != gsubTypeContext && lType != gsubTypeChaining {
			continue
		}
		for _, sub := range subs {
			var rules []otContextRule
			if lType == gsubTypeContext {
				rules = parseContextRules(sub)
			} else {
				rules = parseChainingContextRules(sub)
			}
			for _, r := range rules {
				for _, rec := range r.records {
					if int(rec.lookupIndex) < lookupCount && !activeLookups[rec.lookupIndex] {
						activeLookups[rec.lookupIndex] = true
						expandQueue = append(expandQueue, rec.lookupIndex)
					}
				}
			}
		}
	}
	type activeSub struct {
		lType uint16
		sub   []byte
	}
	var subsList []activeSub
	sortedActive := make([]uint16, 0, len(activeLookups))
	for idx := range activeLookups {
		sortedActive = append(sortedActive, idx)
	}
	slices.Sort(sortedActive)
	for _, idx := range sortedActive {
		lType, _, _, subs := readLookupInfo(gsub, llOff, idx, gsubTypeExtension)
		switch lType {
		case gsubTypeSingle, gsubTypeMultiple, gsubTypeAlternate, gsubTypeLigature, gsubTypeReverseChain:
			for _, sub := range subs {
				subsList = append(subsList, activeSub{lType: lType, sub: sub})
			}
		}
	}
	if len(subsList) == 0 {
		return
	}
	frontier := make([]uint16, 0, len(keepSet))
	for g := range keepSet {
		frontier = append(frontier, g)
	}
	slices.Sort(frontier)
	for round := 0; round < 8 && len(frontier) > 0; round++ {
		var next []uint16
		add := func(g uint16) {
			if int(g) < numGlyphs && !keepSet[g] {
				keepSet[g] = true
				next = append(next, g)
			}
		}
		allKept := make([]uint16, 0, len(keepSet))
		for g := range keepSet {
			allKept = append(allKept, g)
		}
		slices.Sort(allKept)
		for _, item := range subsList {
			sub := item.sub
			switch item.lType {
			case gsubTypeSingle:
				if len(sub) < 6 {
					continue
				}
				fmtID := binary.BigEndian.Uint16(sub[0:2])
				covOff := int(binary.BigEndian.Uint16(sub[2:4]))
				if covOff >= len(sub) {
					continue
				}
				cov, ok := parseCoverage(sub[covOff:])
				if !ok {
					continue
				}
				if fmtID == 1 {
					delta := int16(binary.BigEndian.Uint16(sub[4:6]))
					for _, g := range frontier {
						if _, hit := cov.lookup(g); hit {
							add(uint16(int32(g) + int32(delta)))
						}
					}
				} else if fmtID == 2 {
					cnt := int(binary.BigEndian.Uint16(sub[4:6]))
					if 6+cnt*2 > len(sub) {
						continue
					}
					for _, g := range frontier {
						if ci, hit := cov.lookup(g); hit && ci < cnt {
							add(binary.BigEndian.Uint16(sub[6+ci*2:]))
						}
					}
				}
			case gsubTypeMultiple:
				if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
					continue
				}
				covOff := int(binary.BigEndian.Uint16(sub[2:4]))
				seqCnt := int(binary.BigEndian.Uint16(sub[4:6]))
				if covOff >= len(sub) || 6+seqCnt*2 > len(sub) {
					continue
				}
				cov, ok := parseCoverage(sub[covOff:])
				if !ok {
					continue
				}
				for _, g := range frontier {
					ci, hit := cov.lookup(g)
					if !hit || ci >= seqCnt {
						continue
					}
					sOff := int(binary.BigEndian.Uint16(sub[6+ci*2:]))
					if sOff+2 > len(sub) {
						continue
					}
					cnt := int(binary.BigEndian.Uint16(sub[sOff : sOff+2]))
					if sOff+2+cnt*2 > len(sub) {
						continue
					}
					for k := 0; k < cnt; k++ {
						add(binary.BigEndian.Uint16(sub[sOff+2+k*2:]))
					}
				}
			case gsubTypeAlternate:
				if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
					continue
				}
				covOff := int(binary.BigEndian.Uint16(sub[2:4]))
				setCnt := int(binary.BigEndian.Uint16(sub[4:6]))
				if covOff >= len(sub) || 6+setCnt*2 > len(sub) {
					continue
				}
				cov, ok := parseCoverage(sub[covOff:])
				if !ok {
					continue
				}
				for _, g := range frontier {
					ci, hit := cov.lookup(g)
					if !hit || ci >= setCnt {
						continue
					}
					aOff := int(binary.BigEndian.Uint16(sub[6+ci*2:]))
					if aOff+2 > len(sub) {
						continue
					}
					cnt := int(binary.BigEndian.Uint16(sub[aOff : aOff+2]))
					if aOff+2+cnt*2 > len(sub) {
						continue
					}
					for k := 0; k < cnt; k++ {
						add(binary.BigEndian.Uint16(sub[aOff+2+k*2:]))
					}
				}
			case gsubTypeLigature:
				if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
					continue
				}
				covOff := int(binary.BigEndian.Uint16(sub[2:4]))
				setCnt := int(binary.BigEndian.Uint16(sub[4:6]))
				if covOff >= len(sub) || 6+setCnt*2 > len(sub) {
					continue
				}
				cov, ok := parseCoverage(sub[covOff:])
				if !ok {
					continue
				}
				for _, g := range allKept {
					ci, hit := cov.lookup(g)
					if !hit || ci >= setCnt {
						continue
					}
					lsOff := int(binary.BigEndian.Uint16(sub[6+ci*2:]))
					if lsOff+2 > len(sub) {
						continue
					}
					ls := sub[lsOff:]
					ligCnt := int(binary.BigEndian.Uint16(ls[0:2]))
					if 2+ligCnt*2 > len(ls) {
						continue
					}
					for i := 0; i < ligCnt; i++ {
						ligOff := int(binary.BigEndian.Uint16(ls[2+i*2:]))
						if ligOff+4 > len(ls) {
							continue
						}
						lig := ls[ligOff:]
						ligGID := binary.BigEndian.Uint16(lig[0:2])
						compCnt := int(binary.BigEndian.Uint16(lig[2:4]))
						if compCnt < 2 || 4+(compCnt-1)*2 > len(lig) {
							continue
						}
						allPresent := true
						for j := 0; j < compCnt-1; j++ {
							if !keepSet[binary.BigEndian.Uint16(lig[4+j*2:])] {
								allPresent = false
								break
							}
						}
						if allPresent {
							add(ligGID)
						}
					}
				}
			case gsubTypeReverseChain:
				rule, ok := parseGSUBReverseChainSubst(sub)
				if !ok {
					continue
				}
				for _, g := range frontier {
					if ci, hit := rule.inputCov.lookup(g); hit && ci < len(rule.substitutes) {
						add(rule.substitutes[ci])
					}
				}
			}
		}
		slices.Sort(next)
		frontier = next
	}
}

// encodeSubsetCoverage 将严格升序去重的新字形编号切片编码为最紧凑的Coverage Format 1或Format 2
// 入参: gids 升序去重后的新字形编号切片
// 返回: []byte 合法Coverage表字节切片，空输入返回nil
func encodeSubsetCoverage(gids []uint16) []byte {
	if len(gids) == 0 {
		return nil
	}
	type covRange struct {
		start uint16
		end   uint16
		index uint16
	}
	var ranges []covRange
	for i, g := range gids {
		if n := len(ranges); n > 0 && ranges[n-1].end+1 == g {
			ranges[n-1].end = g
		} else {
			ranges = append(ranges, covRange{start: g, end: g, index: uint16(i)})
		}
	}
	f1Size := 4 + len(gids)*2
	f2Size := 4 + len(ranges)*6
	if f2Size < f1Size {
		out := make([]byte, f2Size)
		binary.BigEndian.PutUint16(out[0:2], 2)
		binary.BigEndian.PutUint16(out[2:4], uint16(len(ranges)))
		for i, r := range ranges {
			off := 4 + i*6
			binary.BigEndian.PutUint16(out[off:], r.start)
			binary.BigEndian.PutUint16(out[off+2:], r.end)
			binary.BigEndian.PutUint16(out[off+4:], r.index)
		}
		return out
	}
	out := make([]byte, f1Size)
	binary.BigEndian.PutUint16(out[0:2], 1)
	binary.BigEndian.PutUint16(out[2:4], uint16(len(gids)))
	for i, g := range gids {
		binary.BigEndian.PutUint16(out[4+i*2:], g)
	}
	return out
}

// encodeSubsetClassDef 将按GID升序的非零分类列表编码为最紧凑的ClassDef Format 1或Format 2
// 入参: items 按字形编号升序的非零分类项切片
// 返回: []byte 合法ClassDef表字节切片
func encodeSubsetClassDef(items []otGIDClass) []byte {
	if len(items) == 0 {
		return []byte{0, 2, 0, 0}
	}
	type clsRange struct {
		start uint16
		end   uint16
		cls   uint16
	}
	var ranges []clsRange
	for _, it := range items {
		if it.cls == 0 {
			continue
		}
		if n := len(ranges); n > 0 && ranges[n-1].end+1 == it.gid && ranges[n-1].cls == it.cls {
			ranges[n-1].end = it.gid
		} else {
			ranges = append(ranges, clsRange{start: it.gid, end: it.gid, cls: it.cls})
		}
	}
	if len(ranges) == 0 {
		return []byte{0, 2, 0, 0}
	}
	minG := ranges[0].start
	maxG := ranges[len(ranges)-1].end
	span := int(maxG) - int(minG) + 1
	f1Size := 6 + span*2
	f2Size := 4 + len(ranges)*6
	if f1Size < f2Size && span <= 0xFFFF {
		out := make([]byte, f1Size)
		binary.BigEndian.PutUint16(out[0:2], 1)
		binary.BigEndian.PutUint16(out[2:4], minG)
		binary.BigEndian.PutUint16(out[4:6], uint16(span))
		for _, r := range ranges {
			for g := uint32(r.start); g <= uint32(r.end); g++ {
				binary.BigEndian.PutUint16(out[6+int(g-uint32(minG))*2:], r.cls)
			}
		}
		return out
	}
	out := make([]byte, f2Size)
	binary.BigEndian.PutUint16(out[0:2], 2)
	binary.BigEndian.PutUint16(out[2:4], uint16(len(ranges)))
	for i, r := range ranges {
		off := 4 + i*6
		binary.BigEndian.PutUint16(out[off:], r.start)
		binary.BigEndian.PutUint16(out[off+2:], r.end)
		binary.BigEndian.PutUint16(out[off+4:], r.cls)
	}
	return out
}

// remapCoverageToNew 根据旧字形有序列表与映射表裁剪并重编码单个Coverage表
// 入参: cov 源覆盖表, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 重建后的Coverage字节切片，无覆盖字形返回nil
func remapCoverageToNew(cov otCoverage, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	var gids []uint16
	for _, oldGID := range oldGIDs {
		if _, ok := cov.lookup(oldGID); ok {
			gids = append(gids, oldToNew[oldGID])
		}
	}
	return encodeSubsetCoverage(gids)
}

// subsetGDEFTable 按新旧字形映射裁剪并重编码GDEF表的GlyphClassDef、MarkAttachClassDef与MarkGlyphSetsDef
// 入参: gdef 原GDEF表原始字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 重建后的GDEF表字节切片，无有效记录返回nil
func subsetGDEFTable(gdef []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	if len(gdef) < 12 {
		return nil
	}
	var glyphClsBytes, markAttachBytes, markSetsBytes []byte
	if off := int(binary.BigEndian.Uint16(gdef[4:6])); off > 0 && off < len(gdef) {
		if cd, ok := parseClassDef(gdef[off:]); ok {
			var items []otGIDClass
			for _, oldGID := range oldGIDs {
				if cls := cd.lookup(oldGID); cls != 0 {
					items = append(items, otGIDClass{gid: oldToNew[oldGID], cls: cls})
				}
			}
			if len(items) > 0 {
				glyphClsBytes = encodeSubsetClassDef(items)
			}
		}
	}
	if off := int(binary.BigEndian.Uint16(gdef[10:12])); off > 0 && off < len(gdef) {
		if cd, ok := parseClassDef(gdef[off:]); ok {
			var items []otGIDClass
			for _, oldGID := range oldGIDs {
				if cls := cd.lookup(oldGID); cls != 0 {
					items = append(items, otGIDClass{gid: oldToNew[oldGID], cls: cls})
				}
			}
			if len(items) > 0 {
				markAttachBytes = encodeSubsetClassDef(items)
			}
		}
	}
	ver := binary.BigEndian.Uint32(gdef[0:4])
	if ver >= 0x00010002 && len(gdef) >= 14 {
		if mOff := int(binary.BigEndian.Uint16(gdef[12:14])); mOff > 0 && mOff+4 <= len(gdef) {
			mData := gdef[mOff:]
			if binary.BigEndian.Uint16(mData[0:2]) == 1 {
				cnt := int(binary.BigEndian.Uint16(mData[2:4]))
				if cnt > 0 && 4+cnt*4 <= len(mData) {
					covs := make([][]byte, cnt)
					hasNonEmpty := false
					for i := 0; i < cnt; i++ {
						cOff := int(binary.BigEndian.Uint32(mData[4+i*4:]))
						var cb []byte
						if cOff > 0 && cOff < len(mData) {
							if cov, ok := parseCoverage(mData[cOff:]); ok {
								cb = remapCoverageToNew(cov, oldGIDs, oldToNew)
							}
						}
						if len(cb) > 0 {
							hasNonEmpty = true
						} else {
							cb = []byte{0, 1, 0, 0}
						}
						covs[i] = cb
					}
					if hasNonEmpty {
						hdrLen := 4 + cnt*4
						var body bytes.Buffer
						hdr := make([]byte, hdrLen)
						binary.BigEndian.PutUint16(hdr[0:2], 1)
						binary.BigEndian.PutUint16(hdr[2:4], uint16(cnt))
						for i, cb := range covs {
							binary.BigEndian.PutUint32(hdr[4+i*4:], uint32(hdrLen+body.Len()))
							body.Write(cb)
						}
						markSetsBytes = append(hdr, body.Bytes()...)
					}
				}
			}
		}
	}
	if len(glyphClsBytes) == 0 && len(markAttachBytes) == 0 && len(markSetsBytes) == 0 {
		return nil
	}
	hdrLen := 12
	outVer := uint32(0x00010000)
	if len(markSetsBytes) > 0 {
		hdrLen = 14
		outVer = 0x00010002
	}
	var body bytes.Buffer
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint32(hdr[0:4], outVer)
	if len(glyphClsBytes) > 0 {
		off := hdrLen + body.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[4:6], uint16(off))
		body.Write(glyphClsBytes)
	}
	if len(markAttachBytes) > 0 {
		off := hdrLen + body.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[10:12], uint16(off))
		body.Write(markAttachBytes)
	}
	if len(markSetsBytes) > 0 {
		off := hdrLen + body.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[12:14], uint16(off))
		body.Write(markSetsBytes)
	}
	return append(hdr, body.Bytes()...)
}

// subsetGSUBSingleSubtable 裁剪并重编码单个GSUB SingleSubst Format 1或Format 2子表
// 入参: sub 源SingleSubst子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪后的SingleSubst子表字节切片，无有效映射返回nil
func subsetGSUBSingleSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	if len(sub) < 6 {
		return nil
	}
	fmtID := binary.BigEndian.Uint16(sub[0:2])
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	if covOff >= len(sub) {
		return nil
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return nil
	}
	var srcs, dsts []uint16
	switch fmtID {
	case 1:
		delta := int16(binary.BigEndian.Uint16(sub[4:6]))
		for _, oldG := range oldGIDs {
			if _, hit := cov.lookup(oldG); !hit {
				continue
			}
			oldDst := uint16(int32(oldG) + int32(delta))
			if newDst, ok := oldToNew[oldDst]; ok {
				srcs = append(srcs, oldToNew[oldG])
				dsts = append(dsts, newDst)
			}
		}
	case 2:
		cnt := int(binary.BigEndian.Uint16(sub[4:6]))
		if 6+cnt*2 > len(sub) {
			return nil
		}
		for _, oldG := range oldGIDs {
			ci, hit := cov.lookup(oldG)
			if !hit || ci >= cnt {
				continue
			}
			oldDst := binary.BigEndian.Uint16(sub[6+ci*2:])
			if newDst, ok := oldToNew[oldDst]; ok {
				srcs = append(srcs, oldToNew[oldG])
				dsts = append(dsts, newDst)
			}
		}
	default:
		return nil
	}
	if len(srcs) == 0 {
		return nil
	}
	covBytes := encodeSubsetCoverage(srcs)
	sameDelta := true
	firstDelta := int16(int32(dsts[0]) - int32(srcs[0]))
	for i := 1; i < len(srcs); i++ {
		if int16(int32(dsts[i])-int32(srcs[i])) != firstDelta {
			sameDelta = false
			break
		}
	}
	if sameDelta {
		out := make([]byte, 6+len(covBytes))
		binary.BigEndian.PutUint16(out[0:2], 1)
		binary.BigEndian.PutUint16(out[2:4], 6)
		binary.BigEndian.PutUint16(out[4:6], uint16(firstDelta))
		copy(out[6:], covBytes)
		return out
	}
	covPos := 6 + len(dsts)*2
	if covPos > 0xFFFF {
		return nil
	}
	out := make([]byte, covPos+len(covBytes))
	binary.BigEndian.PutUint16(out[0:2], 2)
	binary.BigEndian.PutUint16(out[2:4], uint16(covPos))
	binary.BigEndian.PutUint16(out[4:6], uint16(len(dsts)))
	for i, d := range dsts {
		binary.BigEndian.PutUint16(out[6+i*2:], d)
	}
	copy(out[covPos:], covBytes)
	return out
}

// subsetGSUBMultipleSubtable 裁剪并重编码单个GSUB MultipleSubst Format 1子表
// 入参: sub 源MultipleSubst子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪后的MultipleSubst子表字节切片，无有效映射返回nil
func subsetGSUBMultipleSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return nil
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	seqCnt := int(binary.BigEndian.Uint16(sub[4:6]))
	if covOff >= len(sub) || 6+seqCnt*2 > len(sub) {
		return nil
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return nil
	}
	var srcs []uint16
	var seqs [][]uint16
	for _, oldG := range oldGIDs {
		ci, hit := cov.lookup(oldG)
		if !hit || ci >= seqCnt {
			continue
		}
		sOff := int(binary.BigEndian.Uint16(sub[6+ci*2:]))
		if sOff+2 > len(sub) {
			continue
		}
		cnt := int(binary.BigEndian.Uint16(sub[sOff : sOff+2]))
		if cnt <= 0 || sOff+2+cnt*2 > len(sub) {
			continue
		}
		seq := make([]uint16, cnt)
		allOK := true
		for k := 0; k < cnt; k++ {
			ng, exists := oldToNew[binary.BigEndian.Uint16(sub[sOff+2+k*2:])]
			if !exists {
				allOK = false
				break
			}
			seq[k] = ng
		}
		if allOK {
			srcs = append(srcs, oldToNew[oldG])
			seqs = append(seqs, seq)
		}
	}
	if len(srcs) == 0 {
		return nil
	}
	covBytes := encodeSubsetCoverage(srcs)
	hdrLen := 6 + len(srcs)*2
	covPos := hdrLen
	if covPos > 0xFFFF {
		return nil
	}
	var body bytes.Buffer
	body.Write(covBytes)
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint16(hdr[0:2], 1)
	binary.BigEndian.PutUint16(hdr[2:4], uint16(covPos))
	binary.BigEndian.PutUint16(hdr[4:6], uint16(len(srcs)))
	var tmp [2]byte
	for i, seq := range seqs {
		off := hdrLen + body.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[6+i*2:], uint16(off))
		binary.BigEndian.PutUint16(tmp[:], uint16(len(seq)))
		body.Write(tmp[:])
		for _, g := range seq {
			binary.BigEndian.PutUint16(tmp[:], g)
			body.Write(tmp[:])
		}
	}
	return append(hdr, body.Bytes()...)
}

// subsetGSUBAlternateSubtable 裁剪并重编码单个GSUB AlternateSubst Format 1子表
// 入参: sub 源AlternateSubst子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪后的AlternateSubst子表字节切片，无有效映射返回nil
func subsetGSUBAlternateSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return nil
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	setCnt := int(binary.BigEndian.Uint16(sub[4:6]))
	if covOff >= len(sub) || 6+setCnt*2 > len(sub) {
		return nil
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return nil
	}
	var srcs []uint16
	var alts [][]uint16
	for _, oldG := range oldGIDs {
		ci, hit := cov.lookup(oldG)
		if !hit || ci >= setCnt {
			continue
		}
		aOff := int(binary.BigEndian.Uint16(sub[6+ci*2:]))
		if aOff+2 > len(sub) {
			continue
		}
		cnt := int(binary.BigEndian.Uint16(sub[aOff : aOff+2]))
		if cnt <= 0 || aOff+2+cnt*2 > len(sub) {
			continue
		}
		var kept []uint16
		for k := 0; k < cnt; k++ {
			if ng, exists := oldToNew[binary.BigEndian.Uint16(sub[aOff+2+k*2:])]; exists {
				kept = append(kept, ng)
			}
		}
		if len(kept) > 0 {
			srcs = append(srcs, oldToNew[oldG])
			alts = append(alts, kept)
		}
	}
	if len(srcs) == 0 {
		return nil
	}
	covBytes := encodeSubsetCoverage(srcs)
	hdrLen := 6 + len(srcs)*2
	if hdrLen > 0xFFFF {
		return nil
	}
	var body bytes.Buffer
	body.Write(covBytes)
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint16(hdr[0:2], 1)
	binary.BigEndian.PutUint16(hdr[2:4], uint16(hdrLen))
	binary.BigEndian.PutUint16(hdr[4:6], uint16(len(srcs)))
	var tmp [2]byte
	for i, list := range alts {
		off := hdrLen + body.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[6+i*2:], uint16(off))
		binary.BigEndian.PutUint16(tmp[:], uint16(len(list)))
		body.Write(tmp[:])
		for _, g := range list {
			binary.BigEndian.PutUint16(tmp[:], g)
			body.Write(tmp[:])
		}
	}
	return append(hdr, body.Bytes()...)
}

// subsetGSUBLigatureSubtable 裁剪并重编码单个GSUB LigatureSubst Format 1子表
// 入参: sub 源LigatureSubst子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪后的LigatureSubst子表字节切片，无有效连字规则返回nil
func subsetGSUBLigatureSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	if len(sub) < 6 || binary.BigEndian.Uint16(sub[0:2]) != 1 {
		return nil
	}
	covOff := int(binary.BigEndian.Uint16(sub[2:4]))
	setCnt := int(binary.BigEndian.Uint16(sub[4:6]))
	if covOff >= len(sub) || 6+setCnt*2 > len(sub) {
		return nil
	}
	cov, ok := parseCoverage(sub[covOff:])
	if !ok {
		return nil
	}
	var firsts []uint16
	var sets [][]otLigatureRule
	for _, oldG := range oldGIDs {
		ci, hit := cov.lookup(oldG)
		if !hit || ci >= setCnt {
			continue
		}
		lsOff := int(binary.BigEndian.Uint16(sub[6+ci*2:]))
		if lsOff+2 > len(sub) {
			continue
		}
		ls := sub[lsOff:]
		ligCnt := int(binary.BigEndian.Uint16(ls[0:2]))
		if 2+ligCnt*2 > len(ls) {
			continue
		}
		var kept []otLigatureRule
		for i := 0; i < ligCnt; i++ {
			ligOff := int(binary.BigEndian.Uint16(ls[2+i*2:]))
			if ligOff+4 > len(ls) {
				continue
			}
			lig := ls[ligOff:]
			newLig, okLig := oldToNew[binary.BigEndian.Uint16(lig[0:2])]
			compCnt := int(binary.BigEndian.Uint16(lig[2:4]))
			if !okLig || compCnt < 2 || 4+(compCnt-1)*2 > len(lig) {
				continue
			}
			comps := make([]uint16, compCnt-1)
			allOK := true
			for j := 0; j < compCnt-1; j++ {
				nc, okC := oldToNew[binary.BigEndian.Uint16(lig[4+j*2:])]
				if !okC {
					allOK = false
					break
				}
				comps[j] = nc
			}
			if allOK {
				kept = append(kept, otLigatureRule{components: comps, ligGID: newLig})
			}
		}
		if len(kept) > 0 {
			firsts = append(firsts, oldToNew[oldG])
			sets = append(sets, kept)
		}
	}
	if len(firsts) == 0 {
		return nil
	}
	covBytes := encodeSubsetCoverage(firsts)
	hdrLen := 6 + len(firsts)*2
	if hdrLen > 0xFFFF {
		return nil
	}
	var body bytes.Buffer
	body.Write(covBytes)
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint16(hdr[0:2], 1)
	binary.BigEndian.PutUint16(hdr[2:4], uint16(hdrLen))
	binary.BigEndian.PutUint16(hdr[4:6], uint16(len(firsts)))
	var tmp [2]byte
	for i, rules := range sets {
		setOff := hdrLen + body.Len()
		if setOff > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[6+i*2:], uint16(setOff))
		lsHdrLen := 2 + len(rules)*2
		lsHdr := make([]byte, lsHdrLen)
		binary.BigEndian.PutUint16(lsHdr[0:2], uint16(len(rules)))
		var lsBody bytes.Buffer
		for j, r := range rules {
			lOff := lsHdrLen + lsBody.Len()
			if lOff > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(lsHdr[2+j*2:], uint16(lOff))
			binary.BigEndian.PutUint16(tmp[:], r.ligGID)
			lsBody.Write(tmp[:])
			binary.BigEndian.PutUint16(tmp[:], uint16(1+len(r.components)))
			lsBody.Write(tmp[:])
			for _, c := range r.components {
				binary.BigEndian.PutUint16(tmp[:], c)
				lsBody.Write(tmp[:])
			}
		}
		body.Write(lsHdr)
		body.Write(lsBody.Bytes())
	}
	return append(hdr, body.Bytes()...)
}

// subsetGSUBReverseChainSubtable 裁剪并重编码单个GSUB Type 8 ReverseChainingContextSingle Format 1子表
// 入参: sub 源ReverseChain子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪后的ReverseChain子表字节切片，不可匹配或无有效项返回nil
func subsetGSUBReverseChainSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	rule, ok := parseGSUBReverseChainSubst(sub)
	if !ok {
		return nil
	}
	btCovs := make([][]byte, len(rule.backtrackCov))
	for i, c := range rule.backtrackCov {
		cb := remapCoverageToNew(c, oldGIDs, oldToNew)
		if len(cb) == 0 {
			return nil
		}
		btCovs[i] = cb
	}
	laCovs := make([][]byte, len(rule.lookaheadCov))
	for i, c := range rule.lookaheadCov {
		cb := remapCoverageToNew(c, oldGIDs, oldToNew)
		if len(cb) == 0 {
			return nil
		}
		laCovs[i] = cb
	}
	var srcs, dsts []uint16
	for _, oldG := range oldGIDs {
		ci, hit := rule.inputCov.lookup(oldG)
		if !hit || ci >= len(rule.substitutes) {
			continue
		}
		if newDst, exists := oldToNew[rule.substitutes[ci]]; exists {
			srcs = append(srcs, oldToNew[oldG])
			dsts = append(dsts, newDst)
		}
	}
	if len(srcs) == 0 {
		return nil
	}
	inCovBytes := encodeSubsetCoverage(srcs)
	hdrLen := 10 + (len(btCovs)+len(laCovs)+len(dsts))*2
	if hdrLen > 0xFFFF {
		return nil
	}
	hdr := make([]byte, hdrLen)
	var body bytes.Buffer
	pos := 0
	binary.BigEndian.PutUint16(hdr[pos:], 1)
	pos += 2
	binary.BigEndian.PutUint16(hdr[pos:], uint16(hdrLen))
	pos += 2
	body.Write(inCovBytes)
	binary.BigEndian.PutUint16(hdr[pos:], uint16(len(btCovs)))
	pos += 2
	for _, cb := range btCovs {
		off := hdrLen + body.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[pos:], uint16(off))
		pos += 2
		body.Write(cb)
	}
	binary.BigEndian.PutUint16(hdr[pos:], uint16(len(laCovs)))
	pos += 2
	for _, cb := range laCovs {
		off := hdrLen + body.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[pos:], uint16(off))
		pos += 2
		body.Write(cb)
	}
	binary.BigEndian.PutUint16(hdr[pos:], uint16(len(dsts)))
	pos += 2
	for _, g := range dsts {
		binary.BigEndian.PutUint16(hdr[pos:], g)
		pos += 2
	}
	return append(hdr, body.Bytes()...)
}

// appendGPOSValueRecord 按低4位ValueFormat将GPOS ValueRecord写入缓冲区
// 入参: buf 目标缓冲区, vf 经0x000F掩码后的ValueFormat, d 4分量调整值
func appendGPOSValueRecord(buf *bytes.Buffer, vf uint16, d gposValueDelta) {
	var tmp [2]byte
	if vf&0x0001 != 0 {
		binary.BigEndian.PutUint16(tmp[:], uint16(d.xPlacement))
		buf.Write(tmp[:])
	}
	if vf&0x0002 != 0 {
		binary.BigEndian.PutUint16(tmp[:], uint16(d.yPlacement))
		buf.Write(tmp[:])
	}
	if vf&0x0004 != 0 {
		binary.BigEndian.PutUint16(tmp[:], uint16(d.xAdvance))
		buf.Write(tmp[:])
	}
	if vf&0x0008 != 0 {
		binary.BigEndian.PutUint16(tmp[:], uint16(d.yAdvance))
		buf.Write(tmp[:])
	}
}

// subsetGPOSSingleSubtable 裁剪并重编码单个GPOS SinglePos Format 1或Format 2子表
// 入参: sub 源SinglePos子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪后的SinglePos子表字节切片，无有效调整返回nil
func subsetGPOSSingleSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	if len(sub) < 6 {
		return nil
	}
	origVF := binary.BigEndian.Uint16(sub[4:6])
	vf := origVF & 0x000F
	ss, ok := parseGPOSSingleSubtable(sub)
	if !ok {
		return nil
	}
	var gids []uint16
	var vals []gposValueDelta
	for _, oldG := range oldGIDs {
		if d, hit := ss.lookup(oldG); hit {
			gids = append(gids, oldToNew[oldG])
			vals = append(vals, d)
		}
	}
	if len(gids) == 0 {
		return nil
	}
	covBytes := encodeSubsetCoverage(gids)
	allSame := true
	for i := 1; i < len(vals); i++ {
		if vals[i] != vals[0] {
			allSame = false
			break
		}
	}
	vrSize := valueRecordSize(vf)
	if allSame {
		covPos := 6 + vrSize
		var buf bytes.Buffer
		var hdr [6]byte
		binary.BigEndian.PutUint16(hdr[0:2], 1)
		binary.BigEndian.PutUint16(hdr[2:4], uint16(covPos))
		binary.BigEndian.PutUint16(hdr[4:6], vf)
		buf.Write(hdr[:])
		appendGPOSValueRecord(&buf, vf, vals[0])
		buf.Write(covBytes)
		return buf.Bytes()
	}
	covPos := 8 + len(vals)*vrSize
	if covPos > 0xFFFF {
		return nil
	}
	var buf bytes.Buffer
	var hdr [8]byte
	binary.BigEndian.PutUint16(hdr[0:2], 2)
	binary.BigEndian.PutUint16(hdr[2:4], uint16(covPos))
	binary.BigEndian.PutUint16(hdr[4:6], vf)
	binary.BigEndian.PutUint16(hdr[6:8], uint16(len(vals)))
	buf.Write(hdr[:])
	for _, d := range vals {
		appendGPOSValueRecord(&buf, vf, d)
	}
	buf.Write(covBytes)
	return buf.Bytes()
}

// subsetGPOSPairSubtable 裁剪并重编码单个GPOS PairPos Format 1或Format 2子表
// 入参: sub 源PairPos子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪后的PairPos子表字节切片，无有效调整返回nil
func subsetGPOSPairSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	ps, ok := parseGPOSPairSubtable(sub)
	if !ok {
		return nil
	}
	switch ps.format {
	case 1:
		vf1 := ps.f1.valueFormat1 & 0x000F
		vf2 := ps.f1.valueFormat2 & 0x000F
		type pairRec struct {
			second uint16
			v1     gposValueDelta
			v2     gposValueDelta
		}
		var firsts []uint16
		var sets [][]pairRec
		recSize := 2 + ps.f1.vr1Size + ps.f1.vr2Size
		for _, oldG := range oldGIDs {
			ci, hit := ps.f1.cov.lookup(oldG)
			if !hit || ci >= len(ps.f1.pairSetOffs) {
				continue
			}
			psOff := int(ps.f1.pairSetOffs[ci])
			if psOff+2 > len(ps.f1.raw) {
				continue
			}
			rawSet := ps.f1.raw[psOff:]
			cnt := int(binary.BigEndian.Uint16(rawSet[0:2]))
			if 2+cnt*recSize > len(rawSet) {
				continue
			}
			var kept []pairRec
			for i := 0; i < cnt; i++ {
				off := 2 + i*recSize
				oldSec := binary.BigEndian.Uint16(rawSet[off : off+2])
				newSec, exists := oldToNew[oldSec]
				if !exists {
					continue
				}
				xp1, yp1, xa1, ya1 := readValueRecordFields(rawSet[off+2:off+2+ps.f1.vr1Size], ps.f1.valueFormat1)
				xp2, yp2, xa2, ya2 := readValueRecordFields(rawSet[off+2+ps.f1.vr1Size:off+recSize], ps.f1.valueFormat2)
				v1 := gposValueDelta{xPlacement: xp1, yPlacement: yp1, xAdvance: xa1, yAdvance: ya1}
				v2 := gposValueDelta{xPlacement: xp2, yPlacement: yp2, xAdvance: xa2, yAdvance: ya2}
				kept = append(kept, pairRec{second: newSec, v1: v1, v2: v2})
			}
			if len(kept) > 0 {
				sort.Slice(kept, func(i, j int) bool { return kept[i].second < kept[j].second })
				firsts = append(firsts, oldToNew[oldG])
				sets = append(sets, kept)
			}
		}
		if len(firsts) == 0 {
			return nil
		}
		covBytes := encodeSubsetCoverage(firsts)
		hdrLen := 10 + len(firsts)*2
		if hdrLen > 0xFFFF {
			return nil
		}
		hdr := make([]byte, hdrLen)
		binary.BigEndian.PutUint16(hdr[0:2], 1)
		binary.BigEndian.PutUint16(hdr[2:4], uint16(hdrLen))
		binary.BigEndian.PutUint16(hdr[4:6], vf1)
		binary.BigEndian.PutUint16(hdr[6:8], vf2)
		binary.BigEndian.PutUint16(hdr[8:10], uint16(len(firsts)))
		var body bytes.Buffer
		body.Write(covBytes)
		var tmp [2]byte
		for i, list := range sets {
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[10+i*2:], uint16(off))
			binary.BigEndian.PutUint16(tmp[:], uint16(len(list)))
			body.Write(tmp[:])
			for _, rec := range list {
				binary.BigEndian.PutUint16(tmp[:], rec.second)
				body.Write(tmp[:])
				appendGPOSValueRecord(&body, vf1, rec.v1)
				appendGPOSValueRecord(&body, vf2, rec.v2)
			}
		}
		return append(hdr, body.Bytes()...)
	case 2:
		vf1 := ps.f2.valueFormat1 & 0x000F
		vf2 := ps.f2.valueFormat2 & 0x000F
		if vf1 == 0 && vf2 == 0 {
			return nil
		}
		var newCovGIDs []uint16
		c1Map := map[uint16]uint16{0: 0}
		c1Orig := []uint16{0}
		var cd1Items []otGIDClass
		for _, oldG := range oldGIDs {
			if _, hit := ps.f2.cov.lookup(oldG); !hit {
				continue
			}
			newG := oldToNew[oldG]
			newCovGIDs = append(newCovGIDs, newG)
			origC := ps.f2.classDef1.lookup(oldG)
			if int(origC) >= ps.f2.class1Count {
				origC = 0
			}
			newC, exists := c1Map[origC]
			if !exists {
				newC = uint16(len(c1Orig))
				c1Map[origC] = newC
				c1Orig = append(c1Orig, origC)
			}
			if newC != 0 {
				cd1Items = append(cd1Items, otGIDClass{gid: newG, cls: newC})
			}
		}
		if len(newCovGIDs) == 0 {
			return nil
		}
		c2Map := map[uint16]uint16{0: 0}
		c2Orig := []uint16{0}
		var cd2Items []otGIDClass
		for _, oldG := range oldGIDs {
			origC := ps.f2.classDef2.lookup(oldG)
			if int(origC) >= ps.f2.class2Count {
				origC = 0
			}
			newC, exists := c2Map[origC]
			if !exists {
				newC = uint16(len(c2Orig))
				c2Map[origC] = newC
				c2Orig = append(c2Orig, origC)
			}
			if newC != 0 {
				cd2Items = append(cd2Items, otGIDClass{gid: oldToNew[oldG], cls: newC})
			}
		}
		oldRecSize := ps.f2.vr1Size + ps.f2.vr2Size
		var matrix bytes.Buffer
		hasNonZero := false
		for _, oc1 := range c1Orig {
			for _, oc2 := range c2Orig {
				off := (int(oc1)*ps.f2.class2Count + int(oc2)) * oldRecSize
				var v1, v2 gposValueDelta
				if off+oldRecSize <= len(ps.f2.records) {
					xp1, yp1, xa1, ya1 := readValueRecordFields(ps.f2.records[off:off+ps.f2.vr1Size], ps.f2.valueFormat1)
					xp2, yp2, xa2, ya2 := readValueRecordFields(ps.f2.records[off+ps.f2.vr1Size:off+oldRecSize], ps.f2.valueFormat2)
					v1 = gposValueDelta{xPlacement: xp1, yPlacement: yp1, xAdvance: xa1, yAdvance: ya1}
					v2 = gposValueDelta{xPlacement: xp2, yPlacement: yp2, xAdvance: xa2, yAdvance: ya2}
				}
				if v1 != (gposValueDelta{}) || v2 != (gposValueDelta{}) {
					hasNonZero = true
				}
				appendGPOSValueRecord(&matrix, vf1, v1)
				appendGPOSValueRecord(&matrix, vf2, v2)
			}
		}
		if !hasNonZero {
			return nil
		}
		covBytes := encodeSubsetCoverage(newCovGIDs)
		cd1Bytes := encodeSubsetClassDef(cd1Items)
		cd2Bytes := encodeSubsetClassDef(cd2Items)
		covOff := 16 + matrix.Len()
		cd1Off := covOff + len(covBytes)
		cd2Off := cd1Off + len(cd1Bytes)
		if cd2Off > 0xFFFF {
			return nil
		}
		out := make([]byte, cd2Off+len(cd2Bytes))
		binary.BigEndian.PutUint16(out[0:2], 2)
		binary.BigEndian.PutUint16(out[2:4], uint16(covOff))
		binary.BigEndian.PutUint16(out[4:6], vf1)
		binary.BigEndian.PutUint16(out[6:8], vf2)
		binary.BigEndian.PutUint16(out[8:10], uint16(cd1Off))
		binary.BigEndian.PutUint16(out[10:12], uint16(cd2Off))
		binary.BigEndian.PutUint16(out[12:14], uint16(len(c1Orig)))
		binary.BigEndian.PutUint16(out[14:16], uint16(len(c2Orig)))
		copy(out[16:], matrix.Bytes())
		copy(out[covOff:], covBytes)
		copy(out[cd1Off:], cd1Bytes)
		copy(out[cd2Off:], cd2Bytes)
		return out
	}
	return nil
}

// encodeAnchorF1 将有效GPOS锚点编码为6字节Anchor Format 1
// 入参: a 锚点坐标
// 返回: [6]byte Anchor Format 1字节数组
func encodeAnchorF1(a gposAnchor) [6]byte {
	var b [6]byte
	binary.BigEndian.PutUint16(b[0:2], 1)
	binary.BigEndian.PutUint16(b[2:4], uint16(a.x))
	binary.BigEndian.PutUint16(b[4:6], uint16(a.y))
	return b
}

// subsetGPOSCursiveSubtable 裁剪并重编码单个GPOS CursivePos Format 1子表
// 入参: sub 源CursivePos子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪后的CursivePos子表字节切片，无有效记录返回nil
func subsetGPOSCursiveSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	cs, ok := parseGPOSCursiveSubtable(sub)
	if !ok {
		return nil
	}
	var gids []uint16
	var recs []gposEntryExit
	for _, oldG := range oldGIDs {
		if rec, hit := cs.lookup(oldG); hit && (rec.entry.ok || rec.exit.ok) {
			gids = append(gids, oldToNew[oldG])
			recs = append(recs, rec)
		}
	}
	if len(gids) == 0 {
		return nil
	}
	covBytes := encodeSubsetCoverage(gids)
	hdrLen := 6 + len(gids)*4
	if hdrLen > 0xFFFF {
		return nil
	}
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint16(hdr[0:2], 1)
	binary.BigEndian.PutUint16(hdr[2:4], uint16(hdrLen))
	binary.BigEndian.PutUint16(hdr[4:6], uint16(len(gids)))
	var body bytes.Buffer
	body.Write(covBytes)
	for i, rec := range recs {
		if rec.entry.ok {
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[6+i*4:], uint16(off))
			a := encodeAnchorF1(rec.entry)
			body.Write(a[:])
		}
		if rec.exit.ok {
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[8+i*4:], uint16(off))
			a := encodeAnchorF1(rec.exit)
			body.Write(a[:])
		}
	}
	return append(hdr, body.Bytes()...)
}

// subsetGPOSMarkAttachSubtable 裁剪并重编码单个GPOS MarkToBase/MarkToLigature/MarkToMark Format 1子表
// 入参: sub 源附标定位子表字节切片, lType GPOS查找表类型(4/5/6), oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪后的附标定位子表字节切片，无有效附标或基准字形返回nil
func subsetGPOSMarkAttachSubtable(sub []byte, lType uint16, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	ms, ok := parseGPOSMarkAttachSubtable(sub, lType)
	if !ok {
		return nil
	}
	var markGIDs []uint16
	var markRecs []gposMarkRecord
	clsMap := make(map[uint16]uint16)
	var origClasses []uint16
	for _, oldG := range oldGIDs {
		mi, hit := ms.markCov.lookup(oldG)
		if !hit || mi >= len(ms.marks) || !ms.marks[mi].anchor.ok {
			continue
		}
		mr := ms.marks[mi]
		nc, exists := clsMap[mr.class]
		if !exists {
			nc = uint16(len(origClasses))
			clsMap[mr.class] = nc
			origClasses = append(origClasses, mr.class)
		}
		markGIDs = append(markGIDs, oldToNew[oldG])
		markRecs = append(markRecs, gposMarkRecord{class: nc, anchor: mr.anchor})
	}
	if len(markGIDs) == 0 || len(origClasses) == 0 {
		return nil
	}
	newClassCount := len(origClasses)
	var baseGIDs []uint16
	var baseRows [][]gposAnchor
	var ligRows [][][]gposAnchor
	for _, oldG := range oldGIDs {
		bi, hit := ms.baseCov.lookup(oldG)
		if !hit {
			continue
		}
		if lType == gposTypeMarkToLigature {
			if bi >= len(ms.ligAnchors) || len(ms.ligAnchors[bi]) == 0 {
				continue
			}
			comps := ms.ligAnchors[bi]
			newComps := make([][]gposAnchor, len(comps))
			hasAny := false
			for c, row := range comps {
				nr := make([]gposAnchor, newClassCount)
				for nc, oc := range origClasses {
					if int(oc) < len(row) && row[oc].ok {
						nr[nc] = row[oc]
						hasAny = true
					}
				}
				newComps[c] = nr
			}
			if hasAny {
				baseGIDs = append(baseGIDs, oldToNew[oldG])
				ligRows = append(ligRows, newComps)
			}
		} else {
			if bi >= len(ms.baseAnchor) {
				continue
			}
			row := ms.baseAnchor[bi]
			nr := make([]gposAnchor, newClassCount)
			hasAny := false
			for nc, oc := range origClasses {
				if int(oc) < len(row) && row[oc].ok {
					nr[nc] = row[oc]
					hasAny = true
				}
			}
			if hasAny {
				baseGIDs = append(baseGIDs, oldToNew[oldG])
				baseRows = append(baseRows, nr)
			}
		}
	}
	if len(baseGIDs) == 0 {
		return nil
	}
	markCovBytes := encodeSubsetCoverage(markGIDs)
	baseCovBytes := encodeSubsetCoverage(baseGIDs)
	markArrHdrLen := 2 + len(markRecs)*4
	markArrHdr := make([]byte, markArrHdrLen)
	binary.BigEndian.PutUint16(markArrHdr[0:2], uint16(len(markRecs)))
	var markAnchors bytes.Buffer
	for i, mr := range markRecs {
		off := markArrHdrLen + markAnchors.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(markArrHdr[2+i*4:], mr.class)
		binary.BigEndian.PutUint16(markArrHdr[4+i*4:], uint16(off))
		a := encodeAnchorF1(mr.anchor)
		markAnchors.Write(a[:])
	}
	markArrBytes := append(markArrHdr, markAnchors.Bytes()...)
	var baseArrBytes []byte
	if lType == gposTypeMarkToLigature {
		laHdrLen := 2 + len(ligRows)*2
		laHdr := make([]byte, laHdrLen)
		binary.BigEndian.PutUint16(laHdr[0:2], uint16(len(ligRows)))
		var laBody bytes.Buffer
		for i, comps := range ligRows {
			off := laHdrLen + laBody.Len()
			if off > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(laHdr[2+i*2:], uint16(off))
			compHdrLen := 2 + len(comps)*newClassCount*2
			compHdr := make([]byte, compHdrLen)
			binary.BigEndian.PutUint16(compHdr[0:2], uint16(len(comps)))
			var compBody bytes.Buffer
			for c, row := range comps {
				for cls, a := range row {
					if !a.ok {
						continue
					}
					aOff := compHdrLen + compBody.Len()
					if aOff > 0xFFFF {
						return nil
					}
					binary.BigEndian.PutUint16(compHdr[2+(c*newClassCount+cls)*2:], uint16(aOff))
					ab := encodeAnchorF1(a)
					compBody.Write(ab[:])
				}
			}
			laBody.Write(compHdr)
			laBody.Write(compBody.Bytes())
		}
		baseArrBytes = append(laHdr, laBody.Bytes()...)
	} else {
		baHdrLen := 2 + len(baseRows)*newClassCount*2
		baHdr := make([]byte, baHdrLen)
		binary.BigEndian.PutUint16(baHdr[0:2], uint16(len(baseRows)))
		var baBody bytes.Buffer
		for i, row := range baseRows {
			for cls, a := range row {
				if !a.ok {
					continue
				}
				aOff := baHdrLen + baBody.Len()
				if aOff > 0xFFFF {
					return nil
				}
				binary.BigEndian.PutUint16(baHdr[2+(i*newClassCount+cls)*2:], uint16(aOff))
				ab := encodeAnchorF1(a)
				baBody.Write(ab[:])
			}
		}
		baseArrBytes = append(baHdr, baBody.Bytes()...)
	}
	markCovOff := 12
	baseCovOff := markCovOff + len(markCovBytes)
	markArrOff := baseCovOff + len(baseCovBytes)
	baseArrOff := markArrOff + len(markArrBytes)
	if baseArrOff > 0xFFFF {
		return nil
	}
	out := make([]byte, baseArrOff+len(baseArrBytes))
	binary.BigEndian.PutUint16(out[0:2], 1)
	binary.BigEndian.PutUint16(out[2:4], uint16(markCovOff))
	binary.BigEndian.PutUint16(out[4:6], uint16(baseCovOff))
	binary.BigEndian.PutUint16(out[6:8], uint16(newClassCount))
	binary.BigEndian.PutUint16(out[8:10], uint16(markArrOff))
	binary.BigEndian.PutUint16(out[10:12], uint16(baseArrOff))
	copy(out[markCovOff:], markCovBytes)
	copy(out[baseCovOff:], baseCovBytes)
	copy(out[markArrOff:], markArrBytes)
	copy(out[baseArrOff:], baseArrBytes)
	return out
}

// parseSeqLookupRecordsAllowEmpty 从字节切片解析SequenceLookupRecord数组并允许0条记录的屏蔽规则
// 入参: data 源字节切片, off 起始字节偏移, count 记录数量
// 返回: []otSeqLookupRecord 嵌套查找记录切片, bool 是否未越界
func parseSeqLookupRecordsAllowEmpty(data []byte, off, count int) ([]otSeqLookupRecord, bool) {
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

// parseChainedIDRuleAllowEmpty 解析ChainedSequenceRule或ChainedClassSequenceRule四段ID序列及可选空嵌套记录
// 入参: rule 规则字节切片
// 返回: []uint16 回溯ID, []uint16 后续输入ID, []uint16 前瞻ID, []otSeqLookupRecord 嵌套查找记录, bool 是否合法
func parseChainedIDRuleAllowEmpty(rule []byte) (bt, inTail, la []uint16, recs []otSeqLookupRecord, ok bool) {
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
	if inCnt > 1 {
		inTail = make([]uint16, inCnt-1)
		for i := 0; i < inCnt-1; i++ {
			inTail[i] = binary.BigEndian.Uint16(rule[pos+i*2:])
		}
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
	recs, rok := parseSeqLookupRecordsAllowEmpty(rule, pos, recCnt)
	if !rok {
		return nil, nil, nil, nil, false
	}
	return bt, inTail, la, recs, true
}

// collectContextSubtableLookupRefs 收集单个Context或ChainingContext子表内所有嵌套引用的Lookup索引
// 入参: sub 上下文子表字节切片, isChaining true表示ChainingContext false表示Context
// 返回: []uint16 引用的Lookup索引列表
func collectContextSubtableLookupRefs(sub []byte, isChaining bool) []uint16 {
	var rules []otContextRule
	if isChaining {
		rules = parseChainingContextRules(sub)
	} else {
		rules = parseContextRules(sub)
	}
	var refs []uint16
	for _, r := range rules {
		for _, rec := range r.records {
			refs = append(refs, rec.lookupIndex)
		}
	}
	return refs
}

// subsetOTClassDefRemap 按保留字形集裁剪压缩ClassDef并返回旧类号到新类号映射及重编码ClassDef字节
// 入参: cd 源ClassDef表, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: map[uint16]uint16 旧类别到新类别映射, []byte 重编码ClassDef字节切片
func subsetOTClassDefRemap(cd otClassDef, oldGIDs []uint16, oldToNew map[uint16]uint16) (map[uint16]uint16, []byte) {
	clsMap := make(map[uint16]uint16)
	nextCls := uint16(1)
	var items []otGIDClass
	for _, oldG := range oldGIDs {
		origC := cd.lookup(oldG)
		newC, exists := clsMap[origC]
		if !exists {
			if origC == 0 {
				newC = 0
			} else {
				newC = nextCls
				nextCls++
			}
			clsMap[origC] = newC
		}
		if newC != 0 {
			items = append(items, otGIDClass{gid: oldToNew[oldG], cls: newC})
		}
	}
	return clsMap, encodeSubsetClassDef(items)
}

// subsetOTSeqLookupRecords 按新旧Lookup索引映射重映射SequenceLookupRecord切片
// 入参: recs 原嵌套查找记录切片, oldLookupToNew 旧Lookup索引到新Lookup索引映射
// 返回: []otSeqLookupRecord 重映射后的嵌套查找记录, bool 是否仍为有效规则
func subsetOTSeqLookupRecords(recs []otSeqLookupRecord, oldLookupToNew map[uint16]uint16) ([]otSeqLookupRecord, bool) {
	if len(recs) == 0 {
		return nil, true
	}
	var out []otSeqLookupRecord
	for _, rec := range recs {
		if newIdx, ok := oldLookupToNew[rec.lookupIndex]; ok {
			out = append(out, otSeqLookupRecord{seqIndex: rec.seqIndex, lookupIndex: newIdx})
		}
	}
	if len(out) == 0 {
		return nil, false
	}
	return out, true
}

// subsetOTContextSubtable 裁剪并重编码单个GSUB Type 5或GPOS Type 7 SequenceContext Format 1/2/3子表
// 入参: sub 源SequenceContext子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射, oldLookupToNew 旧Lookup到新Lookup映射
// 返回: []byte 裁剪重映射后的子表字节切片，无有效规则或超偏移上限返回nil
func subsetOTContextSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16, oldLookupToNew map[uint16]uint16) []byte {
	if len(sub) < 6 {
		return nil
	}
	format := binary.BigEndian.Uint16(sub[0:2])
	type seqRule struct {
		inTail []uint16
		recs   []otSeqLookupRecord
	}
	encodeRuleSet := func(rules []seqRule) []byte {
		rsHdrLen := 2 + len(rules)*2
		if rsHdrLen > 0xFFFF {
			return nil
		}
		rsHdr := make([]byte, rsHdrLen)
		binary.BigEndian.PutUint16(rsHdr[0:2], uint16(len(rules)))
		var rsBody bytes.Buffer
		var tmp [2]byte
		for j, r := range rules {
			rOff := rsHdrLen + rsBody.Len()
			if rOff > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(rsHdr[2+j*2:], uint16(rOff))
			binary.BigEndian.PutUint16(tmp[:], uint16(1+len(r.inTail)))
			rsBody.Write(tmp[:])
			binary.BigEndian.PutUint16(tmp[:], uint16(len(r.recs)))
			rsBody.Write(tmp[:])
			for _, id := range r.inTail {
				binary.BigEndian.PutUint16(tmp[:], id)
				rsBody.Write(tmp[:])
			}
			for _, rec := range r.recs {
				binary.BigEndian.PutUint16(tmp[:], rec.seqIndex)
				rsBody.Write(tmp[:])
				binary.BigEndian.PutUint16(tmp[:], rec.lookupIndex)
				rsBody.Write(tmp[:])
			}
		}
		return append(rsHdr, rsBody.Bytes()...)
	}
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
		var firsts []uint16
		var sets [][]seqRule
		for _, oldG := range oldGIDs {
			ci, hit := cov.lookup(oldG)
			if !hit || ci >= setCnt {
				continue
			}
			rsOff := int(binary.BigEndian.Uint16(sub[6+ci*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				continue
			}
			rs := sub[rsOff:]
			rCnt := int(binary.BigEndian.Uint16(rs[0:2]))
			if 2+rCnt*2 > len(rs) {
				continue
			}
			var kept []seqRule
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
				recs, rok := parseSeqLookupRecordsAllowEmpty(rule, 4+(gCnt-1)*2, recCnt)
				if !rok {
					continue
				}
				mappedRecs, vok := subsetOTSeqLookupRecords(recs, oldLookupToNew)
				if !vok {
					continue
				}
				inTail := make([]uint16, gCnt-1)
				allOK := true
				for j := 0; j < gCnt-1; j++ {
					ng, exists := oldToNew[binary.BigEndian.Uint16(rule[4+j*2:])]
					if !exists {
						allOK = false
						break
					}
					inTail[j] = ng
				}
				if allOK {
					kept = append(kept, seqRule{inTail: inTail, recs: mappedRecs})
				}
			}
			if len(kept) > 0 {
				firsts = append(firsts, oldToNew[oldG])
				sets = append(sets, kept)
			}
		}
		if len(firsts) == 0 {
			return nil
		}
		covBytes := encodeSubsetCoverage(firsts)
		hdrLen := 6 + len(firsts)*2
		if hdrLen > 0xFFFF {
			return nil
		}
		hdr := make([]byte, hdrLen)
		binary.BigEndian.PutUint16(hdr[0:2], 1)
		binary.BigEndian.PutUint16(hdr[2:4], uint16(hdrLen))
		binary.BigEndian.PutUint16(hdr[4:6], uint16(len(firsts)))
		var body bytes.Buffer
		body.Write(covBytes)
		for i, rules := range sets {
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			rsBytes := encodeRuleSet(rules)
			if len(rsBytes) == 0 {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[6+i*2:], uint16(off))
			body.Write(rsBytes)
		}
		return append(hdr, body.Bytes()...)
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
		var newCovGIDs []uint16
		firstClasses := make(map[uint16]bool)
		for _, oldG := range oldGIDs {
			if _, hit := cov.lookup(oldG); hit {
				newCovGIDs = append(newCovGIDs, oldToNew[oldG])
				firstClasses[cd.lookup(oldG)] = true
			}
		}
		if len(newCovGIDs) == 0 {
			return nil
		}
		clsMap, cdBytes := subsetOTClassDefRemap(cd, oldGIDs, oldToNew)
		maxNewCls := uint16(0)
		for oc := range firstClasses {
			if nc := clsMap[oc]; nc > maxNewCls {
				maxNewCls = nc
			}
		}
		newSets := make([][]seqRule, int(maxNewCls)+1)
		for oc := 0; oc < setCnt; oc++ {
			if !firstClasses[uint16(oc)] {
				continue
			}
			rsOff := int(binary.BigEndian.Uint16(sub[8+oc*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				continue
			}
			rs := sub[rsOff:]
			rCnt := int(binary.BigEndian.Uint16(rs[0:2]))
			if 2+rCnt*2 > len(rs) {
				continue
			}
			var kept []seqRule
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
				recs, rok := parseSeqLookupRecordsAllowEmpty(rule, 4+(gCnt-1)*2, recCnt)
				if !rok {
					continue
				}
				mappedRecs, vok := subsetOTSeqLookupRecords(recs, oldLookupToNew)
				if !vok {
					continue
				}
				inTail := make([]uint16, gCnt-1)
				allOK := true
				for j := 0; j < gCnt-1; j++ {
					nc, exists := clsMap[binary.BigEndian.Uint16(rule[4+j*2:])]
					if !exists {
						allOK = false
						break
					}
					inTail[j] = nc
				}
				if allOK {
					kept = append(kept, seqRule{inTail: inTail, recs: mappedRecs})
				}
			}
			if len(kept) > 0 {
				newSets[clsMap[uint16(oc)]] = kept
			}
		}
		for len(newSets) > 0 && len(newSets[len(newSets)-1]) == 0 {
			newSets = newSets[:len(newSets)-1]
		}
		if len(newSets) == 0 {
			return nil
		}
		covBytes := encodeSubsetCoverage(newCovGIDs)
		hdrLen := 8 + len(newSets)*2
		if hdrLen > 0xFFFF {
			return nil
		}
		hdr := make([]byte, hdrLen)
		var body bytes.Buffer
		covPos := hdrLen
		body.Write(covBytes)
		cdPos := hdrLen + body.Len()
		if cdPos > 0xFFFF {
			return nil
		}
		body.Write(cdBytes)
		binary.BigEndian.PutUint16(hdr[0:2], 2)
		binary.BigEndian.PutUint16(hdr[2:4], uint16(covPos))
		binary.BigEndian.PutUint16(hdr[4:6], uint16(cdPos))
		binary.BigEndian.PutUint16(hdr[6:8], uint16(len(newSets)))
		for i, rules := range newSets {
			if len(rules) == 0 {
				continue
			}
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			rsBytes := encodeRuleSet(rules)
			if len(rsBytes) == 0 {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[8+i*2:], uint16(off))
			body.Write(rsBytes)
		}
		return append(hdr, body.Bytes()...)
	case 3:
		inCnt := int(binary.BigEndian.Uint16(sub[2:4]))
		recCnt := int(binary.BigEndian.Uint16(sub[4:6]))
		if inCnt <= 0 || 6+inCnt*2+recCnt*4 > len(sub) {
			return nil
		}
		inCovs := make([][]byte, inCnt)
		for i := 0; i < inCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[6+i*2:]))
			if off >= len(sub) {
				return nil
			}
			c, ok := parseCoverage(sub[off:])
			if !ok {
				return nil
			}
			cb := remapCoverageToNew(c, oldGIDs, oldToNew)
			if len(cb) == 0 {
				return nil
			}
			inCovs[i] = cb
		}
		recs, rok := parseSeqLookupRecordsAllowEmpty(sub, 6+inCnt*2, recCnt)
		if !rok {
			return nil
		}
		mappedRecs, vok := subsetOTSeqLookupRecords(recs, oldLookupToNew)
		if !vok {
			return nil
		}
		hdrLen := 6 + inCnt*2 + len(mappedRecs)*4
		if hdrLen > 0xFFFF {
			return nil
		}
		hdr := make([]byte, hdrLen)
		binary.BigEndian.PutUint16(hdr[0:2], 3)
		binary.BigEndian.PutUint16(hdr[2:4], uint16(inCnt))
		binary.BigEndian.PutUint16(hdr[4:6], uint16(len(mappedRecs)))
		var body bytes.Buffer
		for i, cb := range inCovs {
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[6+i*2:], uint16(off))
			body.Write(cb)
		}
		recBase := 6 + inCnt*2
		for i, rec := range mappedRecs {
			binary.BigEndian.PutUint16(hdr[recBase+i*4:], rec.seqIndex)
			binary.BigEndian.PutUint16(hdr[recBase+i*4+2:], rec.lookupIndex)
		}
		return append(hdr, body.Bytes()...)
	}
	return nil
}

// subsetOTChainingContextSubtable 裁剪并重编码单个GSUB Type 6或GPOS Type 8 ChainedSequenceContext Format 1/2/3子表
// 入参: sub 源ChainedSequenceContext子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射, oldLookupToNew 旧Lookup到新Lookup映射
// 返回: []byte 裁剪重映射后的子表字节切片，无有效规则或超偏移上限返回nil
func subsetOTChainingContextSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16, oldLookupToNew map[uint16]uint16) []byte {
	if len(sub) < 6 {
		return nil
	}
	format := binary.BigEndian.Uint16(sub[0:2])
	type chainRule struct {
		bt     []uint16
		inTail []uint16
		la     []uint16
		recs   []otSeqLookupRecord
	}
	remapSlice := func(src []uint16, m map[uint16]uint16) ([]uint16, bool) {
		if len(src) == 0 {
			return nil, true
		}
		dst := make([]uint16, len(src))
		for i, v := range src {
			nv, ok := m[v]
			if !ok {
				return nil, false
			}
			dst[i] = nv
		}
		return dst, true
	}
	encodeRuleSet := func(rules []chainRule) []byte {
		rsHdrLen := 2 + len(rules)*2
		if rsHdrLen > 0xFFFF {
			return nil
		}
		rsHdr := make([]byte, rsHdrLen)
		binary.BigEndian.PutUint16(rsHdr[0:2], uint16(len(rules)))
		var rsBody bytes.Buffer
		var tmp [2]byte
		writeU16 := func(v uint16) {
			binary.BigEndian.PutUint16(tmp[:], v)
			rsBody.Write(tmp[:])
		}
		for j, r := range rules {
			rOff := rsHdrLen + rsBody.Len()
			if rOff > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(rsHdr[2+j*2:], uint16(rOff))
			writeU16(uint16(len(r.bt)))
			for _, id := range r.bt {
				writeU16(id)
			}
			writeU16(uint16(1 + len(r.inTail)))
			for _, id := range r.inTail {
				writeU16(id)
			}
			writeU16(uint16(len(r.la)))
			for _, id := range r.la {
				writeU16(id)
			}
			writeU16(uint16(len(r.recs)))
			for _, rec := range r.recs {
				writeU16(rec.seqIndex)
				writeU16(rec.lookupIndex)
			}
		}
		return append(rsHdr, rsBody.Bytes()...)
	}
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
		var firsts []uint16
		var sets [][]chainRule
		for _, oldG := range oldGIDs {
			ci, hit := cov.lookup(oldG)
			if !hit || ci >= setCnt {
				continue
			}
			rsOff := int(binary.BigEndian.Uint16(sub[6+ci*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				continue
			}
			rs := sub[rsOff:]
			rCnt := int(binary.BigEndian.Uint16(rs[0:2]))
			if 2+rCnt*2 > len(rs) {
				continue
			}
			var kept []chainRule
			for i := 0; i < rCnt; i++ {
				rOff := int(binary.BigEndian.Uint16(rs[2+i*2:]))
				if rOff >= len(rs) {
					continue
				}
				bt, inTail, la, recs, rok := parseChainedIDRuleAllowEmpty(rs[rOff:])
				if !rok {
					continue
				}
				mappedRecs, vok := subsetOTSeqLookupRecords(recs, oldLookupToNew)
				if !vok {
					continue
				}
				nbt, ok1 := remapSlice(bt, oldToNew)
				nin, ok2 := remapSlice(inTail, oldToNew)
				nla, ok3 := remapSlice(la, oldToNew)
				if ok1 && ok2 && ok3 {
					kept = append(kept, chainRule{bt: nbt, inTail: nin, la: nla, recs: mappedRecs})
				}
			}
			if len(kept) > 0 {
				firsts = append(firsts, oldToNew[oldG])
				sets = append(sets, kept)
			}
		}
		if len(firsts) == 0 {
			return nil
		}
		covBytes := encodeSubsetCoverage(firsts)
		hdrLen := 6 + len(firsts)*2
		if hdrLen > 0xFFFF {
			return nil
		}
		hdr := make([]byte, hdrLen)
		binary.BigEndian.PutUint16(hdr[0:2], 1)
		binary.BigEndian.PutUint16(hdr[2:4], uint16(hdrLen))
		binary.BigEndian.PutUint16(hdr[4:6], uint16(len(firsts)))
		var body bytes.Buffer
		body.Write(covBytes)
		for i, rules := range sets {
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			rsBytes := encodeRuleSet(rules)
			if len(rsBytes) == 0 {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[6+i*2:], uint16(off))
			body.Write(rsBytes)
		}
		return append(hdr, body.Bytes()...)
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
		btMap := map[uint16]uint16{0: 0}
		var btCDBytes []byte
		if btCDOff > 0 {
			if btCDOff >= len(sub) {
				return nil
			}
			btCD, bok := parseClassDef(sub[btCDOff:])
			if !bok {
				return nil
			}
			btMap, btCDBytes = subsetOTClassDefRemap(btCD, oldGIDs, oldToNew)
		}
		laMap := map[uint16]uint16{0: 0}
		var laCDBytes []byte
		if laCDOff > 0 {
			if laCDOff >= len(sub) {
				return nil
			}
			laCD, lok := parseClassDef(sub[laCDOff:])
			if !lok {
				return nil
			}
			laMap, laCDBytes = subsetOTClassDefRemap(laCD, oldGIDs, oldToNew)
		}
		var newCovGIDs []uint16
		firstClasses := make(map[uint16]bool)
		for _, oldG := range oldGIDs {
			if _, hit := cov.lookup(oldG); hit {
				newCovGIDs = append(newCovGIDs, oldToNew[oldG])
				firstClasses[inCD.lookup(oldG)] = true
			}
		}
		if len(newCovGIDs) == 0 {
			return nil
		}
		inMap, inCDBytes := subsetOTClassDefRemap(inCD, oldGIDs, oldToNew)
		maxNewCls := uint16(0)
		for oc := range firstClasses {
			if nc := inMap[oc]; nc > maxNewCls {
				maxNewCls = nc
			}
		}
		newSets := make([][]chainRule, int(maxNewCls)+1)
		for oc := 0; oc < setCnt; oc++ {
			if !firstClasses[uint16(oc)] {
				continue
			}
			rsOff := int(binary.BigEndian.Uint16(sub[12+oc*2:]))
			if rsOff == 0 || rsOff+2 > len(sub) {
				continue
			}
			rs := sub[rsOff:]
			rCnt := int(binary.BigEndian.Uint16(rs[0:2]))
			if 2+rCnt*2 > len(rs) {
				continue
			}
			var kept []chainRule
			for i := 0; i < rCnt; i++ {
				rOff := int(binary.BigEndian.Uint16(rs[2+i*2:]))
				if rOff >= len(rs) {
					continue
				}
				bt, inTail, la, recs, rok := parseChainedIDRuleAllowEmpty(rs[rOff:])
				if !rok {
					continue
				}
				mappedRecs, vok := subsetOTSeqLookupRecords(recs, oldLookupToNew)
				if !vok {
					continue
				}
				nbt, okB := remapSlice(bt, btMap)
				nin, okI := remapSlice(inTail, inMap)
				nla, okL := remapSlice(la, laMap)
				if okB && okI && okL {
					kept = append(kept, chainRule{bt: nbt, inTail: nin, la: nla, recs: mappedRecs})
				}
			}
			if len(kept) > 0 {
				newSets[inMap[uint16(oc)]] = kept
			}
		}
		for len(newSets) > 0 && len(newSets[len(newSets)-1]) == 0 {
			newSets = newSets[:len(newSets)-1]
		}
		if len(newSets) == 0 {
			return nil
		}
		covBytes := encodeSubsetCoverage(newCovGIDs)
		hdrLen := 12 + len(newSets)*2
		if hdrLen > 0xFFFF {
			return nil
		}
		hdr := make([]byte, hdrLen)
		var body bytes.Buffer
		covPos := hdrLen
		body.Write(covBytes)
		btPos := 0
		if len(btCDBytes) > 0 {
			btPos = hdrLen + body.Len()
			if btPos > 0xFFFF {
				return nil
			}
			body.Write(btCDBytes)
		}
		inPos := hdrLen + body.Len()
		if inPos > 0xFFFF {
			return nil
		}
		body.Write(inCDBytes)
		laPos := 0
		if len(laCDBytes) > 0 {
			laPos = hdrLen + body.Len()
			if laPos > 0xFFFF {
				return nil
			}
			body.Write(laCDBytes)
		}
		binary.BigEndian.PutUint16(hdr[0:2], 2)
		binary.BigEndian.PutUint16(hdr[2:4], uint16(covPos))
		binary.BigEndian.PutUint16(hdr[4:6], uint16(btPos))
		binary.BigEndian.PutUint16(hdr[6:8], uint16(inPos))
		binary.BigEndian.PutUint16(hdr[8:10], uint16(laPos))
		binary.BigEndian.PutUint16(hdr[10:12], uint16(len(newSets)))
		for i, rules := range newSets {
			if len(rules) == 0 {
				continue
			}
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			rsBytes := encodeRuleSet(rules)
			if len(rsBytes) == 0 {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[12+i*2:], uint16(off))
			body.Write(rsBytes)
		}
		return append(hdr, body.Bytes()...)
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
		btCovs := make([][]byte, btCnt)
		for i := 0; i < btCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
			if off >= len(sub) {
				return nil
			}
			c, ok := parseCoverage(sub[off:])
			if !ok {
				return nil
			}
			cb := remapCoverageToNew(c, oldGIDs, oldToNew)
			if len(cb) == 0 {
				return nil
			}
			btCovs[i] = cb
		}
		pos += btCnt * 2
		inCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
		pos += 2
		if inCnt <= 0 || pos+inCnt*2+2 > len(sub) {
			return nil
		}
		inCovs := make([][]byte, inCnt)
		for i := 0; i < inCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
			if off >= len(sub) {
				return nil
			}
			c, ok := parseCoverage(sub[off:])
			if !ok {
				return nil
			}
			cb := remapCoverageToNew(c, oldGIDs, oldToNew)
			if len(cb) == 0 {
				return nil
			}
			inCovs[i] = cb
		}
		pos += inCnt * 2
		laCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
		pos += 2
		if pos+laCnt*2+2 > len(sub) {
			return nil
		}
		laCovs := make([][]byte, laCnt)
		for i := 0; i < laCnt; i++ {
			off := int(binary.BigEndian.Uint16(sub[pos+i*2:]))
			if off >= len(sub) {
				return nil
			}
			c, ok := parseCoverage(sub[off:])
			if !ok {
				return nil
			}
			cb := remapCoverageToNew(c, oldGIDs, oldToNew)
			if len(cb) == 0 {
				return nil
			}
			laCovs[i] = cb
		}
		pos += laCnt * 2
		recCnt := int(binary.BigEndian.Uint16(sub[pos : pos+2]))
		pos += 2
		recs, rok := parseSeqLookupRecordsAllowEmpty(sub, pos, recCnt)
		if !rok {
			return nil
		}
		mappedRecs, vok := subsetOTSeqLookupRecords(recs, oldLookupToNew)
		if !vok {
			return nil
		}
		hdrLen := 10 + (btCnt+inCnt+laCnt)*2 + len(mappedRecs)*4
		if hdrLen > 0xFFFF {
			return nil
		}
		hdr := make([]byte, hdrLen)
		var body bytes.Buffer
		wPos := 0
		binary.BigEndian.PutUint16(hdr[wPos:], 3)
		wPos += 2
		binary.BigEndian.PutUint16(hdr[wPos:], uint16(btCnt))
		wPos += 2
		for _, cb := range btCovs {
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[wPos:], uint16(off))
			wPos += 2
			body.Write(cb)
		}
		binary.BigEndian.PutUint16(hdr[wPos:], uint16(inCnt))
		wPos += 2
		for _, cb := range inCovs {
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[wPos:], uint16(off))
			wPos += 2
			body.Write(cb)
		}
		binary.BigEndian.PutUint16(hdr[wPos:], uint16(laCnt))
		wPos += 2
		for _, cb := range laCovs {
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[wPos:], uint16(off))
			wPos += 2
			body.Write(cb)
		}
		binary.BigEndian.PutUint16(hdr[wPos:], uint16(len(mappedRecs)))
		wPos += 2
		for _, rec := range mappedRecs {
			binary.BigEndian.PutUint16(hdr[wPos:], rec.seqIndex)
			binary.BigEndian.PutUint16(hdr[wPos+2:], rec.lookupIndex)
			wPos += 4
		}
		return append(hdr, body.Bytes()...)
	}
	return nil
}

// encodeSubsetOTLookup 将裁剪后的单个Lookup编码为字节切片，子表偏移超uint16时自动封装Extension查找表
// 入参: lk 裁剪后的查找表定义, extType 扩展查找表类型编号(7或9)
// 返回: []byte 编码后的Lookup字节切片
func encodeSubsetOTLookup(lk subsetOTLookup, extType uint16) []byte {
	hasMarkFilter := lk.lookupFlag&lookupFlagUseMarkFilteringSet != 0
	hdrLen := 6 + len(lk.subtables)*2
	if hasMarkFilter {
		hdrLen += 2
	}
	needExt := false
	cur := hdrLen
	for _, sub := range lk.subtables {
		if cur > 0xFFFF {
			needExt = true
			break
		}
		cur += len(sub)
	}
	if !needExt {
		hdr := make([]byte, hdrLen)
		binary.BigEndian.PutUint16(hdr[0:2], lk.lookupType)
		binary.BigEndian.PutUint16(hdr[2:4], lk.lookupFlag)
		binary.BigEndian.PutUint16(hdr[4:6], uint16(len(lk.subtables)))
		var body bytes.Buffer
		for i, sub := range lk.subtables {
			binary.BigEndian.PutUint16(hdr[6+i*2:], uint16(hdrLen+body.Len()))
			body.Write(sub)
		}
		if hasMarkFilter {
			binary.BigEndian.PutUint16(hdr[hdrLen-2:], lk.markFilterSet)
		}
		return append(hdr, body.Bytes()...)
	}
	extHdrBase := hdrLen
	extArrLen := len(lk.subtables) * 8
	if extHdrBase+extArrLen > 0xFFFF {
		return nil
	}
	hdr := make([]byte, hdrLen+extArrLen)
	binary.BigEndian.PutUint16(hdr[0:2], extType)
	binary.BigEndian.PutUint16(hdr[2:4], lk.lookupFlag)
	binary.BigEndian.PutUint16(hdr[4:6], uint16(len(lk.subtables)))
	if hasMarkFilter {
		binary.BigEndian.PutUint16(hdr[hdrLen-2:], lk.markFilterSet)
	}
	var body bytes.Buffer
	for i, sub := range lk.subtables {
		extOff := extHdrBase + i*8
		binary.BigEndian.PutUint16(hdr[6+i*2:], uint16(extOff))
		targetOff := (hdrLen + extArrLen + body.Len()) - extOff
		binary.BigEndian.PutUint16(hdr[extOff:], 1)
		binary.BigEndian.PutUint16(hdr[extOff+2:], lk.lookupType)
		binary.BigEndian.PutUint32(hdr[extOff+4:], uint32(targetOff))
		body.Write(sub)
	}
	return append(hdr, body.Bytes()...)
}

// encodeSubsetOTLookupList 编码整个OpenType LookupList并将Extension目标子表统一延迟追加至尾部以保证全部Lookup表头在64KB内
// 入参: lookups 裁剪后的有序查找表定义切片, extType 扩展查找表类型编号(7或9)
// 返回: []byte 编码后的LookupList字节切片，超限返回nil
func encodeSubsetOTLookupList(lookups []subsetOTLookup, extType uint16) []byte {
	n := len(lookups)
	if n == 0 || n > 0xFFFF {
		return nil
	}
	llHdrLen := 2 + n*2
	baseHdrLens := make([]int, n)
	inlineSizes := make([]int, n)
	extFrontSizes := make([]int, n)
	needExt := make([]bool, n)
	for i, lk := range lookups {
		if len(lk.subtables) > 0xFFFF {
			return nil
		}
		hdrLen := 6 + len(lk.subtables)*2
		if lk.lookupFlag&lookupFlagUseMarkFilteringSet != 0 {
			hdrLen += 2
		}
		baseHdrLens[i] = hdrLen
		extFront := hdrLen + len(lk.subtables)*8
		extFrontSizes[i] = extFront
		cur := hdrLen
		subSum := 0
		for _, sub := range lk.subtables {
			if cur > 0xFFFF {
				needExt[i] = true
			}
			cur += len(sub)
			subSum += len(sub)
		}
		inlineSizes[i] = hdrLen + subSum
		if needExt[i] && extFront > 0xFFFF {
			return nil
		}
	}
	calcLastOff := func() int {
		off := llHdrLen
		for i := 0; i < n-1; i++ {
			if needExt[i] {
				off += extFrontSizes[i]
			} else {
				off += inlineSizes[i]
			}
		}
		return off
	}
	for calcLastOff() > 0xFFFF {
		best := -1
		bestSave := 0
		for i := 0; i < n-1; i++ {
			if needExt[i] || extFrontSizes[i] > 0xFFFF {
				continue
			}
			if save := inlineSizes[i] - extFrontSizes[i]; save > bestSave {
				bestSave = save
				best = i
			}
		}
		if best < 0 {
			return nil
		}
		needExt[best] = true
	}
	lookupOffs := make([]int, n)
	frontLen := llHdrLen
	tailLen := uint64(0)
	for i, lk := range lookups {
		if frontLen > 0xFFFF {
			return nil
		}
		lookupOffs[i] = frontLen
		if needExt[i] {
			if extFrontSizes[i] > 0xFFFF {
				return nil
			}
			frontLen += extFrontSizes[i]
			for _, sub := range lk.subtables {
				tailLen += uint64(len(sub))
			}
		} else {
			frontLen += inlineSizes[i]
		}
	}
	totalLen := uint64(frontLen) + tailLen
	if totalLen > math.MaxInt32 || totalLen > uint64(math.MaxInt) {
		return nil
	}
	out := make([]byte, int(totalLen))
	binary.BigEndian.PutUint16(out[0:2], uint16(n))
	for i, lOff := range lookupOffs {
		binary.BigEndian.PutUint16(out[2+i*2:], uint16(lOff))
	}
	tailPos := frontLen
	for i, lk := range lookups {
		lOff := lookupOffs[i]
		hdrLen := baseHdrLens[i]
		hasMarkFilter := lk.lookupFlag&lookupFlagUseMarkFilteringSet != 0
		binary.BigEndian.PutUint16(out[lOff+2:lOff+4], lk.lookupFlag)
		binary.BigEndian.PutUint16(out[lOff+4:lOff+6], uint16(len(lk.subtables)))
		if hasMarkFilter {
			binary.BigEndian.PutUint16(out[lOff+hdrLen-2:lOff+hdrLen], lk.markFilterSet)
		}
		if !needExt[i] {
			binary.BigEndian.PutUint16(out[lOff:lOff+2], lk.lookupType)
			subRel := hdrLen
			for j, sub := range lk.subtables {
				binary.BigEndian.PutUint16(out[lOff+6+j*2:], uint16(subRel))
				copy(out[lOff+subRel:], sub)
				subRel += len(sub)
			}
			continue
		}
		binary.BigEndian.PutUint16(out[lOff:lOff+2], extType)
		for j, sub := range lk.subtables {
			extRel := hdrLen + j*8
			binary.BigEndian.PutUint16(out[lOff+6+j*2:], uint16(extRel))
			extAbs := lOff + extRel
			targetRel := uint64(tailPos - extAbs)
			if targetRel > 0xFFFFFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(out[extAbs:], 1)
			binary.BigEndian.PutUint16(out[extAbs+2:], lk.lookupType)
			binary.BigEndian.PutUint32(out[extAbs+4:], uint32(targetRel))
			copy(out[tailPos:], sub)
			tailPos += len(sub)
		}
	}
	return out
}

// subsetOTLayoutTable 按新旧字形映射裁剪并重编码OpenType GSUB或GPOS表（含Context/ChainingContext及其嵌套Lookup），无有效查找表时安全返回nil
// 入参: table 原GSUB或GPOS表原始字节切片, isGPOS true表示GPOS表false表示GSUB表, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 重建后的GSUB或GPOS表字节切片，无有效记录或超偏移上限返回nil
func subsetOTLayoutTable(table []byte, isGPOS bool, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	if len(table) < 10 {
		return nil
	}
	slOff := int(binary.BigEndian.Uint16(table[4:6]))
	flOff := int(binary.BigEndian.Uint16(table[6:8]))
	llOff := int(binary.BigEndian.Uint16(table[8:10]))
	if flOff == 0 || flOff+2 > len(table) || llOff == 0 || llOff+2 > len(table) {
		return nil
	}
	origLookupCount := int(binary.BigEndian.Uint16(table[llOff : llOff+2]))
	if origLookupCount <= 0 || llOff+2+origLookupCount*2 > len(table) {
		return nil
	}
	origFeatCount := int(binary.BigEndian.Uint16(table[flOff : flOff+2]))
	if origFeatCount <= 0 || flOff+2+origFeatCount*6 > len(table) {
		return nil
	}
	extType := uint16(gsubTypeExtension)
	ctxType := uint16(gsubTypeContext)
	chainType := uint16(gsubTypeChaining)
	if isGPOS {
		extType = gposTypeExtension
		ctxType = gposTypeContext
		chainType = gposTypeChaining
	}
	type rawLookup struct {
		lType uint16
		lFlag uint16
		mfSet uint16
		subs  [][]byte
	}
	parsed := make([]rawLookup, origLookupCount)
	loaded := make([]bool, origLookupCount)
	loadLookup := func(idx uint16) rawLookup {
		if !loaded[idx] {
			lt, lf, mf, subs := readLookupInfo(table, llOff, idx, extType)
			parsed[idx] = rawLookup{lType: lt, lFlag: lf, mfSet: mf, subs: subs}
			loaded[idx] = true
		}
		return parsed[idx]
	}
	reachable := make([]bool, origLookupCount)
	queue := make([]uint16, 0, origLookupCount)
	for i := 0; i < origFeatCount; i++ {
		rec := flOff + 2 + i*6
		fOff := flOff + int(binary.BigEndian.Uint16(table[rec+4:rec+6]))
		if fOff+4 > len(table) {
			continue
		}
		lkCnt := int(binary.BigEndian.Uint16(table[fOff+2 : fOff+4]))
		if lkCnt <= 0 || fOff+4+lkCnt*2 > len(table) {
			continue
		}
		for j := 0; j < lkCnt; j++ {
			idx := binary.BigEndian.Uint16(table[fOff+4+j*2:])
			if int(idx) < origLookupCount && !reachable[idx] {
				reachable[idx] = true
				queue = append(queue, idx)
			}
		}
	}
	for head := 0; head < len(queue); head++ {
		idx := queue[head]
		rl := loadLookup(idx)
		if rl.lType != ctxType && rl.lType != chainType {
			continue
		}
		isChaining := rl.lType == chainType
		for _, sub := range rl.subs {
			for _, ref := range collectContextSubtableLookupRefs(sub, isChaining) {
				if int(ref) < origLookupCount && !reachable[ref] {
					reachable[ref] = true
					queue = append(queue, ref)
				}
			}
		}
	}
	leafSubs := make([][][]byte, origLookupCount)
	valid := make([]bool, origLookupCount)
	var ctxIdxs []uint16
	for idx := 0; idx < origLookupCount; idx++ {
		if !reachable[idx] {
			continue
		}
		rl := loadLookup(uint16(idx))
		if rl.lType == ctxType || rl.lType == chainType {
			if len(rl.subs) > 0 {
				ctxIdxs = append(ctxIdxs, uint16(idx))
			}
			continue
		}
		var keptSubs [][]byte
		for _, sub := range rl.subs {
			var outSub []byte
			if isGPOS {
				switch rl.lType {
				case gposTypeSingle:
					outSub = subsetGPOSSingleSubtable(sub, oldGIDs, oldToNew)
				case gposTypePair:
					outSub = subsetGPOSPairSubtable(sub, oldGIDs, oldToNew)
				case gposTypeCursive:
					outSub = subsetGPOSCursiveSubtable(sub, oldGIDs, oldToNew)
				case gposTypeMarkToBase, gposTypeMarkToLigature, gposTypeMarkToMark:
					outSub = subsetGPOSMarkAttachSubtable(sub, rl.lType, oldGIDs, oldToNew)
				}
			} else {
				switch rl.lType {
				case gsubTypeSingle:
					outSub = subsetGSUBSingleSubtable(sub, oldGIDs, oldToNew)
				case gsubTypeMultiple:
					outSub = subsetGSUBMultipleSubtable(sub, oldGIDs, oldToNew)
				case gsubTypeAlternate:
					outSub = subsetGSUBAlternateSubtable(sub, oldGIDs, oldToNew)
				case gsubTypeLigature:
					outSub = subsetGSUBLigatureSubtable(sub, oldGIDs, oldToNew)
				case gsubTypeReverseChain:
					outSub = subsetGSUBReverseChainSubtable(sub, oldGIDs, oldToNew)
				}
			}
			if len(outSub) > 0 {
				keptSubs = append(keptSubs, outSub)
			}
		}
		if len(keptSubs) > 0 {
			leafSubs[idx] = keptSubs
			valid[idx] = true
		}
	}
	if len(ctxIdxs) > 0 {
		identityMap := make(map[uint16]uint16, origLookupCount)
		for idx := 0; idx < origLookupCount; idx++ {
			if valid[idx] {
				identityMap[uint16(idx)] = uint16(idx)
			}
		}
		for round := 0; round < len(ctxIdxs); round++ {
			changed := false
			for _, idx := range ctxIdxs {
				if valid[idx] {
					continue
				}
				rl := parsed[idx]
				isChaining := rl.lType == chainType
				hasAny := false
				for _, sub := range rl.subs {
					var outSub []byte
					if isChaining {
						outSub = subsetOTChainingContextSubtable(sub, oldGIDs, oldToNew, identityMap)
					} else {
						outSub = subsetOTContextSubtable(sub, oldGIDs, oldToNew, identityMap)
					}
					if len(outSub) > 0 {
						hasAny = true
						break
					}
				}
				if hasAny {
					valid[idx] = true
					identityMap[idx] = idx
					changed = true
				}
			}
			if !changed {
				break
			}
		}
	}
	var oldLookupToNew map[uint16]uint16
	var newLookups []subsetOTLookup
	for attempt := 0; attempt <= len(ctxIdxs); attempt++ {
		oldLookupToNew = make(map[uint16]uint16)
		for idx := 0; idx < origLookupCount; idx++ {
			if valid[idx] {
				oldLookupToNew[uint16(idx)] = uint16(len(oldLookupToNew))
			}
		}
		if len(oldLookupToNew) == 0 {
			return nil
		}
		newLookups = make([]subsetOTLookup, 0, len(oldLookupToNew))
		needRetry := false
		for idx := 0; idx < origLookupCount; idx++ {
			if !valid[idx] {
				continue
			}
			rl := parsed[idx]
			var keptSubs [][]byte
			if rl.lType == ctxType || rl.lType == chainType {
				isChaining := rl.lType == chainType
				for _, sub := range rl.subs {
					var outSub []byte
					if isChaining {
						outSub = subsetOTChainingContextSubtable(sub, oldGIDs, oldToNew, oldLookupToNew)
					} else {
						outSub = subsetOTContextSubtable(sub, oldGIDs, oldToNew, oldLookupToNew)
					}
					if len(outSub) > 0 {
						keptSubs = append(keptSubs, outSub)
					}
				}
				if len(keptSubs) == 0 {
					valid[idx] = false
					needRetry = true
					break
				}
			} else {
				keptSubs = leafSubs[idx]
			}
			newLookups = append(newLookups, subsetOTLookup{
				lookupType:    rl.lType,
				lookupFlag:    rl.lFlag,
				markFilterSet: rl.mfSet,
				subtables:     keptSubs,
			})
		}
		if !needRetry {
			break
		}
	}
	if len(newLookups) == 0 {
		return nil
	}
	lookupListBytes := encodeSubsetOTLookupList(newLookups, extType)
	if len(lookupListBytes) == 0 {
		return nil
	}
	type keptFeature struct {
		tag     [4]byte
		lookups []uint16
	}
	oldFeatToNew := make(map[uint16]uint16)
	var newFeats []keptFeature
	for i := 0; i < origFeatCount; i++ {
		rec := flOff + 2 + i*6
		fOff := flOff + int(binary.BigEndian.Uint16(table[rec+4:rec+6]))
		if fOff+4 > len(table) {
			continue
		}
		lkCnt := int(binary.BigEndian.Uint16(table[fOff+2 : fOff+4]))
		if lkCnt <= 0 || fOff+4+lkCnt*2 > len(table) {
			continue
		}
		var mapped []uint16
		for j := 0; j < lkCnt; j++ {
			oldIdx := binary.BigEndian.Uint16(table[fOff+4+j*2:])
			if newIdx, ok := oldLookupToNew[oldIdx]; ok {
				mapped = append(mapped, newIdx)
			}
		}
		if len(mapped) == 0 {
			continue
		}
		var tag [4]byte
		copy(tag[:], table[rec:rec+4])
		oldFeatToNew[uint16(i)] = uint16(len(newFeats))
		newFeats = append(newFeats, keptFeature{tag: tag, lookups: mapped})
	}
	if len(newFeats) == 0 {
		return nil
	}
	var scriptListBytes []byte
	if slOff == 0 || slOff+2 > len(table) {
		scriptListBytes = []byte{0, 0}
	} else {
		origScriptCount := int(binary.BigEndian.Uint16(table[slOff : slOff+2]))
		if origScriptCount == 0 {
			scriptListBytes = []byte{0, 0}
		} else {
			if slOff+2+origScriptCount*6 > len(table) {
				return nil
			}
			type keptLangSys struct {
				tag   [4]byte
				req   uint16
				feats []uint16
			}
			type keptScript struct {
				tag   [4]byte
				def   *keptLangSys
				langs []keptLangSys
			}
			remapLangSys := func(lsOff int) *keptLangSys {
				if lsOff <= 0 || lsOff+6 > len(table) {
					return nil
				}
				origReq := binary.BigEndian.Uint16(table[lsOff+2 : lsOff+4])
				fCnt := int(binary.BigEndian.Uint16(table[lsOff+4 : lsOff+6]))
				if lsOff+6+fCnt*2 > len(table) {
					return nil
				}
				req := uint16(0xFFFF)
				if origReq != 0xFFFF {
					if nr, ok := oldFeatToNew[origReq]; ok {
						req = nr
					}
				}
				var fList []uint16
				for j := 0; j < fCnt; j++ {
					if nf, ok := oldFeatToNew[binary.BigEndian.Uint16(table[lsOff+6+j*2:])]; ok {
						fList = append(fList, nf)
					}
				}
				if req == 0xFFFF && len(fList) == 0 {
					return nil
				}
				return &keptLangSys{req: req, feats: fList}
			}
			encodeLangSys := func(ls keptLangSys) []byte {
				b := make([]byte, 6+len(ls.feats)*2)
				binary.BigEndian.PutUint16(b[2:4], ls.req)
				binary.BigEndian.PutUint16(b[4:6], uint16(len(ls.feats)))
				for i, f := range ls.feats {
					binary.BigEndian.PutUint16(b[6+i*2:], f)
				}
				return b
			}
			var keptScripts []keptScript
			origValidScripts := 0
			for i := 0; i < origScriptCount; i++ {
				rec := slOff + 2 + i*6
				sOff := slOff + int(binary.BigEndian.Uint16(table[rec+4:rec+6]))
				if sOff+4 > len(table) {
					continue
				}
				defOff := int(binary.BigEndian.Uint16(table[sOff : sOff+2]))
				langCnt := int(binary.BigEndian.Uint16(table[sOff+2 : sOff+4]))
				if (defOff != 0 && sOff+defOff+6 <= len(table)) || (langCnt > 0 && sOff+4+langCnt*6 <= len(table)) {
					origValidScripts++
				}
				var ks keptScript
				copy(ks.tag[:], table[rec:rec+4])
				if defOff != 0 {
					ks.def = remapLangSys(sOff + defOff)
				}
				if langCnt > 0 && sOff+4+langCnt*6 <= len(table) {
					for k := 0; k < langCnt; k++ {
						lRec := sOff + 4 + k*6
						lOff := int(binary.BigEndian.Uint16(table[lRec+4 : lRec+6]))
						if ls := remapLangSys(sOff + lOff); ls != nil {
							copy(ls.tag[:], table[lRec:lRec+4])
							ks.langs = append(ks.langs, *ls)
						}
					}
				}
				if ks.def != nil || len(ks.langs) > 0 {
					keptScripts = append(keptScripts, ks)
				}
			}
			if len(keptScripts) == 0 {
				if origValidScripts > 0 {
					return nil
				}
				scriptListBytes = []byte{0, 0}
			} else {
				slHdrLen := 2 + len(keptScripts)*6
				slHdr := make([]byte, slHdrLen)
				binary.BigEndian.PutUint16(slHdr[0:2], uint16(len(keptScripts)))
				var slBody bytes.Buffer
				for i, ks := range keptScripts {
					sOff := slHdrLen + slBody.Len()
					if sOff > 0xFFFF {
						return nil
					}
					copy(slHdr[2+i*6:6+i*6], ks.tag[:])
					binary.BigEndian.PutUint16(slHdr[6+i*6:], uint16(sOff))
					scHdrLen := 4 + len(ks.langs)*6
					scHdr := make([]byte, scHdrLen)
					binary.BigEndian.PutUint16(scHdr[2:4], uint16(len(ks.langs)))
					var scBody bytes.Buffer
					if ks.def != nil {
						binary.BigEndian.PutUint16(scHdr[0:2], uint16(scHdrLen))
						scBody.Write(encodeLangSys(*ks.def))
					}
					for k, ls := range ks.langs {
						lOff := scHdrLen + scBody.Len()
						if lOff > 0xFFFF {
							return nil
						}
						copy(scHdr[4+k*6:8+k*6], ls.tag[:])
						binary.BigEndian.PutUint16(scHdr[8+k*6:], uint16(lOff))
						scBody.Write(encodeLangSys(ls))
					}
					slBody.Write(scHdr)
					slBody.Write(scBody.Bytes())
				}
				scriptListBytes = append(slHdr, slBody.Bytes()...)
			}
		}
	}
	flHdrLen := 2 + len(newFeats)*6
	flHdr := make([]byte, flHdrLen)
	binary.BigEndian.PutUint16(flHdr[0:2], uint16(len(newFeats)))
	var flBody bytes.Buffer
	var tmp [2]byte
	for i, kf := range newFeats {
		fOff := flHdrLen + flBody.Len()
		if fOff > 0xFFFF {
			return nil
		}
		copy(flHdr[2+i*6:6+i*6], kf.tag[:])
		binary.BigEndian.PutUint16(flHdr[6+i*6:], uint16(fOff))
		flBody.Write([]byte{0, 0})
		binary.BigEndian.PutUint16(tmp[:], uint16(len(kf.lookups)))
		flBody.Write(tmp[:])
		for _, idx := range kf.lookups {
			binary.BigEndian.PutUint16(tmp[:], idx)
			flBody.Write(tmp[:])
		}
	}
	featListBytes := append(flHdr, flBody.Bytes()...)
	scriptOff := 10
	featOff := scriptOff + len(scriptListBytes)
	lookupOff := featOff + len(featListBytes)
	if lookupOff > 0xFFFF {
		return nil
	}
	out := make([]byte, lookupOff+len(lookupListBytes))
	binary.BigEndian.PutUint32(out[0:4], 0x00010000)
	binary.BigEndian.PutUint16(out[4:6], uint16(scriptOff))
	binary.BigEndian.PutUint16(out[6:8], uint16(featOff))
	binary.BigEndian.PutUint16(out[8:10], uint16(lookupOff))
	copy(out[scriptOff:], scriptListBytes)
	copy(out[featOff:], featListBytes)
	copy(out[lookupOff:], lookupListBytes)
	return out
}

// subsetKernTable 按新旧字形映射裁剪传统kern表的水平Format 0子表，无有效字偶对时安全返回nil
// 入参: kern 原kern表原始字节切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪重映射后的kern表字节切片，无有效字偶对返回nil
func subsetKernTable(kern []byte, oldToNew map[uint16]uint16) []byte {
	subs := parseKernTable(kern)
	if len(subs) == 0 {
		return nil
	}
	pairs := make(map[uint32]int16)
	for _, kt := range subs {
		for i := 0; i < kt.nPairs; i++ {
			off := i * 6
			oldL := binary.BigEndian.Uint16(kt.pairs[off : off+2])
			oldR := binary.BigEndian.Uint16(kt.pairs[off+2 : off+4])
			newL, okL := oldToNew[oldL]
			newR, okR := oldToNew[oldR]
			if !okL || !okR {
				continue
			}
			val := int16(binary.BigEndian.Uint16(kt.pairs[off+4 : off+6]))
			key := uint32(newL)<<16 | uint32(newR)
			if kt.override {
				pairs[key] = val
			} else {
				pairs[key] += val
			}
		}
	}
	keys := make([]uint32, 0, len(pairs))
	for k, v := range pairs {
		if v != 0 {
			keys = append(keys, k)
		}
	}
	if len(keys) == 0 {
		return nil
	}
	slices.Sort(keys)
	nPairs := len(keys)
	subLen := 6 + 8 + nPairs*6
	if subLen > 0xFFFF {
		return nil
	}
	searchRange := 1
	entrySelector := 0
	for searchRange*2 <= nPairs {
		searchRange *= 2
		entrySelector++
	}
	searchRange *= 6
	rangeShift := nPairs*6 - searchRange
	out := make([]byte, 4+subLen)
	binary.BigEndian.PutUint16(out[0:2], 0)
	binary.BigEndian.PutUint16(out[2:4], 1)
	binary.BigEndian.PutUint16(out[4:6], 0)
	binary.BigEndian.PutUint16(out[6:8], uint16(subLen))
	binary.BigEndian.PutUint16(out[8:10], 0x0001)
	binary.BigEndian.PutUint16(out[10:12], uint16(nPairs))
	binary.BigEndian.PutUint16(out[12:14], uint16(searchRange))
	binary.BigEndian.PutUint16(out[14:16], uint16(entrySelector))
	binary.BigEndian.PutUint16(out[16:18], uint16(rangeShift))
	for i, k := range keys {
		off := 18 + i*6
		binary.BigEndian.PutUint32(out[off:off+4], k)
		binary.BigEndian.PutUint16(out[off+4:off+6], uint16(pairs[k]))
	}
	return out
}

// collectCOLRv0Dependencies 收集COLR v0中所有被保留基字形引用的图层字形编号
// 入参: colr COLR表原始字节切片, keepSet 保留字形集合（就地扩充）, numGlyphs 字形总数
func collectCOLRv0Dependencies(colr []byte, keepSet map[uint16]bool, numGlyphs int) {
	if len(colr) < 14 || binary.BigEndian.Uint16(colr[0:2]) != 0 {
		return
	}
	numBase := int(binary.BigEndian.Uint16(colr[2:4]))
	baseOff := uint64(binary.BigEndian.Uint32(colr[4:8]))
	layerOff := uint64(binary.BigEndian.Uint32(colr[8:12]))
	numLayers := int(binary.BigEndian.Uint16(colr[12:14]))
	if numBase <= 0 || numLayers <= 0 || baseOff+uint64(numBase)*6 > uint64(len(colr)) || layerOff+uint64(numLayers)*4 > uint64(len(colr)) {
		return
	}
	for i := 0; i < numBase; i++ {
		pos := int(baseOff) + i*6
		baseGID := binary.BigEndian.Uint16(colr[pos:])
		if !keepSet[baseGID] {
			continue
		}
		first := int(binary.BigEndian.Uint16(colr[pos+2:]))
		cnt := int(binary.BigEndian.Uint16(colr[pos+4:]))
		for k := 0; k < cnt && first+k < numLayers; k++ {
			lPos := int(layerOff) + (first+k)*4
			lg := binary.BigEndian.Uint16(colr[lPos:])
			if int(lg) < numGlyphs {
				keepSet[lg] = true
			}
		}
	}
}

// subsetCOLRv0Table 按新旧字形映射裁剪并重编码COLR v0表（按新基字形编号升序排列）
// 入参: colr COLR v0表原始字节切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪重映射后的COLR v0表字节切片，无有效记录返回nil
func subsetCOLRv0Table(colr []byte, oldToNew map[uint16]uint16) []byte {
	if len(colr) < 14 || binary.BigEndian.Uint16(colr[0:2]) != 0 {
		return nil
	}
	numBase := int(binary.BigEndian.Uint16(colr[2:4]))
	baseOff := uint64(binary.BigEndian.Uint32(colr[4:8]))
	layerOff := uint64(binary.BigEndian.Uint32(colr[8:12]))
	numLayers := int(binary.BigEndian.Uint16(colr[12:14]))
	if numBase <= 0 || numLayers <= 0 || baseOff+uint64(numBase)*6 > uint64(len(colr)) || layerOff+uint64(numLayers)*4 > uint64(len(colr)) {
		return nil
	}
	type baseLayers struct {
		newGID uint16
		layers []colrLayerRecord
	}
	var kept []baseLayers
	for i := 0; i < numBase; i++ {
		pos := int(baseOff) + i*6
		oldBase := binary.BigEndian.Uint16(colr[pos:])
		newBase, ok := oldToNew[oldBase]
		if !ok {
			continue
		}
		first := int(binary.BigEndian.Uint16(colr[pos+2:]))
		cnt := int(binary.BigEndian.Uint16(colr[pos+4:]))
		if cnt <= 0 || first+cnt > numLayers {
			continue
		}
		ls := make([]colrLayerRecord, 0, cnt)
		allOK := true
		for k := 0; k < cnt; k++ {
			lPos := int(layerOff) + (first+k)*4
			oldLG := binary.BigEndian.Uint16(colr[lPos:])
			newLG, exists := oldToNew[oldLG]
			if !exists {
				allOK = false
				break
			}
			ls = append(ls, colrLayerRecord{
				gid:          newLG,
				paletteIndex: binary.BigEndian.Uint16(colr[lPos+2:]),
			})
		}
		if allOK {
			kept = append(kept, baseLayers{newGID: newBase, layers: ls})
		}
	}
	if len(kept) == 0 {
		return nil
	}
	sort.Slice(kept, func(i, j int) bool { return kept[i].newGID < kept[j].newGID })
	totalLayers := 0
	for _, b := range kept {
		totalLayers += len(b.layers)
	}
	if len(kept) > 0xFFFF || totalLayers > 0xFFFF {
		return nil
	}
	newBaseOff := 14
	newLayerOff := newBaseOff + len(kept)*6
	out := make([]byte, newLayerOff+totalLayers*4)
	binary.BigEndian.PutUint16(out[0:2], 0)
	binary.BigEndian.PutUint16(out[2:4], uint16(len(kept)))
	binary.BigEndian.PutUint32(out[4:8], uint32(newBaseOff))
	binary.BigEndian.PutUint32(out[8:12], uint32(newLayerOff))
	binary.BigEndian.PutUint16(out[12:14], uint16(totalLayers))
	layerIdx := 0
	for i, b := range kept {
		bPos := newBaseOff + i*6
		binary.BigEndian.PutUint16(out[bPos:], b.newGID)
		binary.BigEndian.PutUint16(out[bPos+2:], uint16(layerIdx))
		binary.BigEndian.PutUint16(out[bPos+4:], uint16(len(b.layers)))
		for _, lr := range b.layers {
			lPos := newLayerOff + layerIdx*4
			binary.BigEndian.PutUint16(out[lPos:], lr.gid)
			binary.BigEndian.PutUint16(out[lPos+2:], lr.paletteIndex)
			layerIdx++
		}
	}
	return out
}
