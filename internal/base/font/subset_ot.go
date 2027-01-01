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
	"encoding/xml"
	"fmt"
	"math"
	"slices"
	"sort"
	"strconv"
	"strings"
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

// otVarIndexPool 管理单个GPOS子表尾部VariationIndex(0x8000)表的去重编码与偏移分配
type otVarIndexPool struct {
	offsets map[uint32]int
	buf     bytes.Buffer
}

// colrV1PaintPatch 记录COLR v1 Paint节点内待回填的24位子Paint相对偏移槽位
type colrV1PaintPatch struct {
	pos     int
	childID int
}

// colrV1PaintNode 表示COLR v1 DAG序列化池中的单个去重Paint节点
type colrV1PaintNode struct {
	data    []byte
	patches []colrV1PaintPatch
}

// colrV1PaintPool 管理COLR v1 BaseGlyphList或LayerList内的DAG节点去重与拓扑偏移排布
type colrV1PaintPool struct {
	nodes []colrV1PaintNode
	memo  map[uint64]int
}

// subsetGPOSPairRec 保存PairPos Format 1单条配对定位记录
type subsetGPOSPairRec struct {
	second uint16
	v1     gposValueDelta
	v2     gposValueDelta
}

// subsetGPOSPairF2Group 保存PairPos Format 2按源class1聚合的新首字形列表
type subsetGPOSPairF2Group struct {
	origC1  uint16
	newGIDs []uint16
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
	if fv := parseFeatureVariations(gsub, lookupCount); fv != nil {
		for _, rec := range fv.records {
			for _, sub := range rec.substs {
				for _, idx := range sub.lookups {
					if int(idx) < lookupCount {
						activeLookups[idx] = true
					}
				}
			}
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

// subsetGDEFAttachList 裁剪并重编码GDEF表中的AttachList附着点子表
// 入参: data AttachList子表原始字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 重建后的AttachList子表字节切片，无有效记录返回nil
func subsetGDEFAttachList(data []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	if len(data) < 4 {
		return nil
	}
	covOff := int(binary.BigEndian.Uint16(data[0:2]))
	cnt := int(binary.BigEndian.Uint16(data[2:4]))
	if covOff >= len(data) || cnt <= 0 || 4+cnt*2 > len(data) {
		return nil
	}
	cov, ok := parseCoverage(data[covOff:])
	if !ok {
		return nil
	}
	var newGIDs []uint16
	var ptsList [][]uint16
	for _, oldG := range oldGIDs {
		ci, hit := cov.lookup(oldG)
		if !hit || ci >= cnt {
			continue
		}
		apOff := int(binary.BigEndian.Uint16(data[4+ci*2:]))
		if apOff+2 > len(data) {
			continue
		}
		pCnt := int(binary.BigEndian.Uint16(data[apOff : apOff+2]))
		if pCnt <= 0 || apOff+2+pCnt*2 > len(data) {
			continue
		}
		pts := make([]uint16, pCnt)
		for k := 0; k < pCnt; k++ {
			pts[k] = binary.BigEndian.Uint16(data[apOff+2+k*2:])
		}
		newGIDs = append(newGIDs, oldToNew[oldG])
		ptsList = append(ptsList, pts)
	}
	if len(newGIDs) == 0 {
		return nil
	}
	covBytes := encodeSubsetCoverage(newGIDs)
	hdrLen := 4 + len(newGIDs)*2
	if hdrLen > 0xFFFF {
		return nil
	}
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint16(hdr[0:2], uint16(hdrLen))
	binary.BigEndian.PutUint16(hdr[2:4], uint16(len(newGIDs)))
	var body bytes.Buffer
	body.Write(covBytes)
	var tmp [2]byte
	for i, pts := range ptsList {
		off := hdrLen + body.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[4+i*2:], uint16(off))
		binary.BigEndian.PutUint16(tmp[:], uint16(len(pts)))
		body.Write(tmp[:])
		for _, p := range pts {
			binary.BigEndian.PutUint16(tmp[:], p)
			body.Write(tmp[:])
		}
	}
	return append(hdr, body.Bytes()...)
}

// subsetGDEFLigCaretList 裁剪并重编码GDEF表中的LigCaretList连字光标位置子表（含Format 3 VariationIndex）
// 入参: data LigCaretList子表原始字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 重建后的LigCaretList子表字节切片，无有效记录返回nil
func subsetGDEFLigCaretList(data []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	if len(data) < 4 {
		return nil
	}
	covOff := int(binary.BigEndian.Uint16(data[0:2]))
	cnt := int(binary.BigEndian.Uint16(data[2:4]))
	if covOff >= len(data) || cnt <= 0 || 4+cnt*2 > len(data) {
		return nil
	}
	cov, ok := parseCoverage(data[covOff:])
	if !ok {
		return nil
	}
	var newGIDs []uint16
	var ligTables [][]byte
	for _, oldG := range oldGIDs {
		ci, hit := cov.lookup(oldG)
		if !hit || ci >= cnt {
			continue
		}
		lgOff := int(binary.BigEndian.Uint16(data[4+ci*2:]))
		if lgOff+2 > len(data) {
			continue
		}
		lg := data[lgOff:]
		cCnt := int(binary.BigEndian.Uint16(lg[0:2]))
		if cCnt <= 0 || 2+cCnt*2 > len(lg) {
			continue
		}
		var carets [][]byte
		for k := 0; k < cCnt; k++ {
			cOff := int(binary.BigEndian.Uint16(lg[2+k*2:]))
			if cOff+4 > len(lg) {
				continue
			}
			cv := lg[cOff:]
			fmtID := binary.BigEndian.Uint16(cv[0:2])
			switch fmtID {
			case 1, 2:
				carets = append(carets, bytes.Clone(cv[0:4]))
			case 3:
				if len(cv) >= 6 {
					dOff := int(binary.BigEndian.Uint16(cv[4:6]))
					if vi := parseVariationIndex(cv, dOff); vi.valid {
						b := make([]byte, 12)
						binary.BigEndian.PutUint16(b[0:2], 3)
						copy(b[2:4], cv[2:4])
						binary.BigEndian.PutUint16(b[4:6], 6)
						binary.BigEndian.PutUint16(b[6:8], vi.outer)
						binary.BigEndian.PutUint16(b[8:10], vi.inner)
						binary.BigEndian.PutUint16(b[10:12], 0x8000)
						carets = append(carets, b)
					} else {
						b := make([]byte, 4)
						binary.BigEndian.PutUint16(b[0:2], 1)
						copy(b[2:4], cv[2:4])
						carets = append(carets, b)
					}
				}
			}
		}
		if len(carets) == 0 {
			continue
		}
		lgHdrLen := 2 + len(carets)*2
		lgHdr := make([]byte, lgHdrLen)
		binary.BigEndian.PutUint16(lgHdr[0:2], uint16(len(carets)))
		var lgBody bytes.Buffer
		okLG := true
		for k, cb := range carets {
			off := lgHdrLen + lgBody.Len()
			if off > 0xFFFF {
				okLG = false
				break
			}
			binary.BigEndian.PutUint16(lgHdr[2+k*2:], uint16(off))
			lgBody.Write(cb)
		}
		if okLG {
			newGIDs = append(newGIDs, oldToNew[oldG])
			ligTables = append(ligTables, append(lgHdr, lgBody.Bytes()...))
		}
	}
	if len(newGIDs) == 0 {
		return nil
	}
	covBytes := encodeSubsetCoverage(newGIDs)
	hdrLen := 4 + len(newGIDs)*2
	if hdrLen > 0xFFFF {
		return nil
	}
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint16(hdr[0:2], uint16(hdrLen))
	binary.BigEndian.PutUint16(hdr[2:4], uint16(len(newGIDs)))
	var body bytes.Buffer
	body.Write(covBytes)
	for i, ltb := range ligTables {
		off := hdrLen + body.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[4+i*2:], uint16(off))
		body.Write(ltb)
	}
	return append(hdr, body.Bytes()...)
}

// subsetGDEFTable 按新旧字形映射裁剪并重编码GDEF表的GlyphClassDef、AttachList、LigCaretList、MarkAttachClassDef、MarkGlyphSetsDef与v1.3 ItemVarStore
// 入参: gdef 原GDEF表原始字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 重建后的GDEF表字节切片，无有效记录返回nil
func subsetGDEFTable(gdef []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	if len(gdef) < 12 {
		return nil
	}
	var glyphClsBytes, attachBytes, ligCaretBytes, markAttachBytes, markSetsBytes, ivsBytes []byte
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
	if off := int(binary.BigEndian.Uint16(gdef[6:8])); off > 0 && off < len(gdef) {
		attachBytes = subsetGDEFAttachList(gdef[off:], oldGIDs, oldToNew)
	}
	if off := int(binary.BigEndian.Uint16(gdef[8:10])); off > 0 && off < len(gdef) {
		ligCaretBytes = subsetGDEFLigCaretList(gdef[off:], oldGIDs, oldToNew)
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
	gdefBudget := subsetTableByteBudget(len(gdef))
	ver := binary.BigEndian.Uint32(gdef[0:4])
	if ver >= 0x00010002 && len(gdef) >= 14 {
		if mOff := int(binary.BigEndian.Uint16(gdef[12:14])); mOff > 0 && mOff+4 <= len(gdef) {
			mData := gdef[mOff:]
			if binary.BigEndian.Uint16(mData[0:2]) == 1 {
				cnt := int(binary.BigEndian.Uint16(mData[2:4]))
				if cnt > 0 && 4+cnt*4 <= len(mData) {
					hdrLen64 := uint64(4) + uint64(cnt)*4
					if hdrLen64 <= gdefBudget && hdrLen64 <= 0xFFFFFFFF && hdrLen64 <= uint64(math.MaxInt) {
						hdrLen := int(hdrLen64)
						var body bytes.Buffer
						hdr := make([]byte, hdrLen)
						binary.BigEndian.PutUint16(hdr[0:2], 1)
						binary.BigEndian.PutUint16(hdr[2:4], uint16(cnt))
						emptyOff := uint32(0)
						srcOffCache := make(map[uint64]uint32)
						covBytesCache := make(map[string]uint32)
						budgetOK := true
						for i := 0; i < cnt; i++ {
							cOff := uint64(binary.BigEndian.Uint32(mData[4+i*4:]))
							if cachedOff, ok := srcOffCache[cOff]; ok {
								binary.BigEndian.PutUint32(hdr[4+i*4:], cachedOff)
								continue
							}
							var cb []byte
							if cOff > 0 && cOff < uint64(len(mData)) {
								if cov, ok := parseCoverage(mData[cOff:]); ok {
									cb = remapCoverageToNew(cov, oldGIDs, oldToNew)
								}
							}
							var dstOff uint32
							if len(cb) == 0 {
								if emptyOff == 0 {
									curOff64 := hdrLen64 + uint64(body.Len())
									if curOff64 > 0xFFFFFFFF || curOff64+4 > 0xFFFFFFFF || curOff64+4 > gdefBudget || curOff64+4 > uint64(math.MaxInt) {
										budgetOK = false
										break
									}
									emptyOff = uint32(curOff64)
									body.Write([]byte{0, 1, 0, 0})
								}
								dstOff = emptyOff
							} else if existingOff, ok := covBytesCache[string(cb)]; ok {
								dstOff = existingOff
							} else {
								curOff64 := hdrLen64 + uint64(body.Len())
								addLen64 := uint64(len(cb))
								if curOff64 > 0xFFFFFFFF || addLen64 > 0xFFFFFFFF-curOff64 || curOff64+addLen64 > gdefBudget || curOff64+addLen64 > uint64(math.MaxInt) {
									budgetOK = false
									break
								}
								dstOff = uint32(curOff64)
								covBytesCache[string(cb)] = dstOff
								body.Write(cb)
							}
							srcOffCache[cOff] = dstOff
							binary.BigEndian.PutUint32(hdr[4+i*4:], dstOff)
						}
						if budgetOK {
							markSetsBytes = append(hdr, body.Bytes()...)
						}
					}
				}
			}
		}
	}
	if ver >= 0x00010003 && len(gdef) >= 18 {
		if ivsOff := uint64(binary.BigEndian.Uint32(gdef[14:18])); ivsOff > 0 && ivsOff < uint64(len(gdef)) {
			if parseItemVariationStore(gdef[ivsOff:]) != nil {
				ivsBytes = bytes.Clone(gdef[ivsOff:])
			}
		}
	}
	if len(glyphClsBytes) == 0 && len(attachBytes) == 0 && len(ligCaretBytes) == 0 && len(markAttachBytes) == 0 && len(markSetsBytes) == 0 && len(ivsBytes) == 0 {
		return nil
	}
	hdrLen := 12
	outVer := uint32(0x00010000)
	if len(ivsBytes) > 0 {
		hdrLen = 18
		outVer = 0x00010003
	} else if len(markSetsBytes) > 0 {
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
	if len(attachBytes) > 0 {
		off := hdrLen + body.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[6:8], uint16(off))
		body.Write(attachBytes)
	}
	if len(ligCaretBytes) > 0 {
		off := hdrLen + body.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(hdr[8:10], uint16(off))
		body.Write(ligCaretBytes)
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
	if len(ivsBytes) > 0 {
		ivsOff64 := uint64(hdrLen) + uint64(body.Len())
		if ivsOff64 > 0xFFFFFFFF || uint64(len(ivsBytes)) > 0xFFFFFFFF-ivsOff64 {
			return nil
		}
		binary.BigEndian.PutUint32(hdr[14:18], uint32(ivsOff64))
		body.Write(ivsBytes)
	}
	totalOut64 := uint64(hdrLen) + uint64(body.Len())
	if totalOut64 > gdefBudget || totalOut64 > 0xFFFFFFFF || totalOut64 > uint64(math.MaxInt) {
		return nil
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

// addVarIndexToPool 向VariationIndex池写入去重后的6字节表并返回相对子表起点的Offset16
// 入参: pool VariationIndex池指针, poolBase 池在子表中的起始字节偏移, vi 待写入的VariationIndex
// 返回: uint16 相对子表起点的Offset16, bool 是否在uint16范围内有效
func addVarIndexToPool(pool *otVarIndexPool, poolBase int, vi otVarIndex) (uint16, bool) {
	if !vi.valid {
		return 0, true
	}
	if pool.offsets == nil {
		pool.offsets = make(map[uint32]int)
	}
	key := uint32(vi.outer)<<16 | uint32(vi.inner)
	if rel, ok := pool.offsets[key]; ok {
		abs := poolBase + rel
		if abs > 0xFFFF {
			return 0, false
		}
		return uint16(abs), true
	}
	rel := pool.buf.Len()
	abs := poolBase + rel
	if abs > 0xFFFF {
		return 0, false
	}
	var raw [6]byte
	binary.BigEndian.PutUint16(raw[0:2], vi.outer)
	binary.BigEndian.PutUint16(raw[2:4], vi.inner)
	binary.BigEndian.PutUint16(raw[4:6], 0x8000)
	pool.buf.Write(raw[:])
	pool.offsets[key] = rel
	return uint16(abs), true
}

// effectiveGPOSValueFormat 根据保留的ValueRecord切片计算包含有效VariationIndex位的新ValueFormat掩码
// 入参: origVF 原始ValueFormat位掩码, vals 保留的gposValueDelta列表
// 返回: uint16 裁剪后的有效ValueFormat掩码
func effectiveGPOSValueFormat(origVF uint16, vals ...gposValueDelta) uint16 {
	vf := origVF & 0x000F
	for _, d := range vals {
		if origVF&0x0010 != 0 && d.xPlaceVar.valid {
			vf |= 0x0010
		}
		if origVF&0x0020 != 0 && d.yPlaceVar.valid {
			vf |= 0x0020
		}
		if origVF&0x0040 != 0 && d.xAdvVar.valid {
			vf |= 0x0040
		}
		if origVF&0x0080 != 0 && d.yAdvVar.valid {
			vf |= 0x0080
		}
	}
	return vf
}

// appendGPOSValueRecordEx 按完整ValueFormat(含高4位VariationIndex)将GPOS ValueRecord写入缓冲区
// 入参: buf 目标缓冲区, vf 有效ValueFormat位掩码, d 定位调整值与VariationIndex, pool VariationIndex池指针, poolBase 池在子表中的起始偏移
// 返回: bool 偏移是否全部在uint16范围内
func appendGPOSValueRecordEx(buf *bytes.Buffer, vf uint16, d gposValueDelta, pool *otVarIndexPool, poolBase int) bool {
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
	if vf&0x0010 != 0 {
		off, ok := addVarIndexToPool(pool, poolBase, d.xPlaceVar)
		if !ok {
			return false
		}
		binary.BigEndian.PutUint16(tmp[:], off)
		buf.Write(tmp[:])
	}
	if vf&0x0020 != 0 {
		off, ok := addVarIndexToPool(pool, poolBase, d.yPlaceVar)
		if !ok {
			return false
		}
		binary.BigEndian.PutUint16(tmp[:], off)
		buf.Write(tmp[:])
	}
	if vf&0x0040 != 0 {
		off, ok := addVarIndexToPool(pool, poolBase, d.xAdvVar)
		if !ok {
			return false
		}
		binary.BigEndian.PutUint16(tmp[:], off)
		buf.Write(tmp[:])
	}
	if vf&0x0080 != 0 {
		off, ok := addVarIndexToPool(pool, poolBase, d.yAdvVar)
		if !ok {
			return false
		}
		binary.BigEndian.PutUint16(tmp[:], off)
		buf.Write(tmp[:])
	}
	return true
}

// subsetGPOSSingleSubtable 裁剪并重编码单个GPOS SinglePos Format 1或Format 2子表（完整保留VariationIndex）
// 入参: sub 源SinglePos子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪后的SinglePos子表字节切片，无有效调整返回nil
func subsetGPOSSingleSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	if len(sub) < 6 {
		return nil
	}
	origVF := binary.BigEndian.Uint16(sub[4:6])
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
	vf := effectiveGPOSValueFormat(origVF, vals...)
	covBytes := encodeSubsetCoverage(gids)
	allSame := true
	for i := 1; i < len(vals); i++ {
		if vals[i] != vals[0] {
			allSame = false
			break
		}
	}
	vrSize := valueRecordSize(vf)
	var pool otVarIndexPool
	if allSame {
		covPos := 6 + vrSize
		poolBase := covPos + len(covBytes)
		var buf bytes.Buffer
		var hdr [6]byte
		binary.BigEndian.PutUint16(hdr[0:2], 1)
		binary.BigEndian.PutUint16(hdr[2:4], uint16(covPos))
		binary.BigEndian.PutUint16(hdr[4:6], vf)
		buf.Write(hdr[:])
		if !appendGPOSValueRecordEx(&buf, vf, vals[0], &pool, poolBase) {
			return nil
		}
		buf.Write(covBytes)
		buf.Write(pool.buf.Bytes())
		return buf.Bytes()
	}
	covPos := 8 + len(vals)*vrSize
	if covPos > 0xFFFF {
		return nil
	}
	poolBase := covPos + len(covBytes)
	var buf bytes.Buffer
	var hdr [8]byte
	binary.BigEndian.PutUint16(hdr[0:2], 2)
	binary.BigEndian.PutUint16(hdr[2:4], uint16(covPos))
	binary.BigEndian.PutUint16(hdr[4:6], vf)
	binary.BigEndian.PutUint16(hdr[6:8], uint16(len(vals)))
	buf.Write(hdr[:])
	for _, d := range vals {
		if !appendGPOSValueRecordEx(&buf, vf, d, &pool, poolBase) {
			return nil
		}
	}
	buf.Write(covBytes)
	buf.Write(pool.buf.Bytes())
	return buf.Bytes()
}

// encodeSubsetGPOSPairF1Chunk 将一批升序first字形与配对记录编码为单个PairPos Format 1子表（超uint16偏移返回nil）
// 入参: firsts 升序新首字形切片, sets 与firsts对应的配对记录切片, origVF1 原值格式1, origVF2 原值格式2
// 返回: []byte 编码后的PairPos Format 1子表字节切片，超限返回nil
func encodeSubsetGPOSPairF1Chunk(firsts []uint16, sets [][]subsetGPOSPairRec, origVF1, origVF2 uint16) []byte {
	if len(firsts) == 0 {
		return nil
	}
	var allV1, allV2 []gposValueDelta
	for _, list := range sets {
		for _, rec := range list {
			allV1 = append(allV1, rec.v1)
			allV2 = append(allV2, rec.v2)
		}
	}
	vf1 := effectiveGPOSValueFormat(origVF1, allV1...)
	vf2 := effectiveGPOSValueFormat(origVF2, allV2...)
	newVR1 := valueRecordSize(vf1)
	newVR2 := valueRecordSize(vf2)
	covBytes := encodeSubsetCoverage(firsts)
	hdrLen := 10 + len(firsts)*2
	if hdrLen > 0xFFFF {
		return nil
	}
	poolBase := hdrLen + len(covBytes)
	for _, list := range sets {
		poolBase += 2 + len(list)*(2+newVR1+newVR2)
	}
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint16(hdr[0:2], 1)
	binary.BigEndian.PutUint16(hdr[2:4], uint16(hdrLen))
	binary.BigEndian.PutUint16(hdr[4:6], vf1)
	binary.BigEndian.PutUint16(hdr[6:8], vf2)
	binary.BigEndian.PutUint16(hdr[8:10], uint16(len(firsts)))
	var body bytes.Buffer
	body.Write(covBytes)
	var pool otVarIndexPool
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
			if !appendGPOSValueRecordEx(&body, vf1, rec.v1, &pool, poolBase) {
				return nil
			}
			if !appendGPOSValueRecordEx(&body, vf2, rec.v2, &pool, poolBase) {
				return nil
			}
		}
	}
	body.Write(pool.buf.Bytes())
	return append(hdr, body.Bytes()...)
}

// splitSubsetGPOSPairF1Chunks 将PairPos Format 1记录按64KB偏移边界自动分片为多个不交Coverage子表
// 入参: firsts 升序新首字形切片, sets 与firsts对应的配对记录切片, origVF1 原值格式1, origVF2 原值格式2
// 返回: [][]byte 一个或多个合法PairPos Format 1子表切片
func splitSubsetGPOSPairF1Chunks(firsts []uint16, sets [][]subsetGPOSPairRec, origVF1, origVF2 uint16) [][]byte {
	if len(firsts) == 0 {
		return nil
	}
	if whole := encodeSubsetGPOSPairF1Chunk(firsts, sets, origVF1, origVF2); len(whole) > 0 {
		return [][]byte{whole}
	}
	var out [][]byte
	for start := 0; start < len(firsts); {
		lo, hi := 1, len(firsts)-start
		var best []byte
		bestCnt := 0
		for lo <= hi {
			mid := lo + (hi-lo)/2
			cand := encodeSubsetGPOSPairF1Chunk(firsts[start:start+mid], sets[start:start+mid], origVF1, origVF2)
			if len(cand) > 0 {
				best = cand
				bestCnt = mid
				lo = mid + 1
			} else {
				hi = mid - 1
			}
		}
		if bestCnt == 0 {
			start++
			continue
		}
		out = append(out, best)
		start += bestCnt
	}
	return out
}

// encodeSubsetGPOSPairF2Chunk 将指定一批class1分组编码为单个PairPos Format 2子表（自动压缩零列，超uint16偏移返回nil）
// 入参: ps 源PairPos子表, groups 本批class1分组, c2All 全部保留旧class2列表, c2GIDs 每个旧class2对应的新字形切片, oldRecSize 单单元格源字节数
// 返回: []byte 编码后的PairPos Format 2子表字节切片，无非零记录或超限返回nil
func encodeSubsetGPOSPairF2Chunk(ps *gposPairSubtable, groups []subsetGPOSPairF2Group, c2All []uint16, c2GIDs map[uint16][]uint16, oldRecSize int) []byte {
	if len(groups) == 0 {
		return nil
	}
	recLen64 := uint64(len(ps.f2.records))
	readCell := func(oc1, oc2 uint16) (gposValueDelta, gposValueDelta) {
		off64 := (uint64(oc1)*uint64(ps.f2.class2Count) + uint64(oc2)) * uint64(oldRecSize)
		if off64 <= recLen64 && uint64(oldRecSize) <= recLen64-off64 {
			off := int(off64)
			return readValueRecordFull(ps.f2.raw, ps.f2.records[off:off+ps.f2.vr1Size], ps.f2.valueFormat1),
				readValueRecordFull(ps.f2.raw, ps.f2.records[off+ps.f2.vr1Size:off+oldRecSize], ps.f2.valueFormat2)
		}
		return gposValueDelta{}, gposValueDelta{}
	}
	c2Used := make([]uint16, 0, len(c2All))
	c2Used = append(c2Used, 0)
	hasNonZero := false
	for _, oc2 := range c2All {
		colNonZero := false
		for _, g := range groups {
			v1, v2 := readCell(g.origC1, oc2)
			if v1 != (gposValueDelta{}) || v2 != (gposValueDelta{}) {
				colNonZero = true
				hasNonZero = true
				break
			}
		}
		if colNonZero && oc2 != 0 {
			c2Used = append(c2Used, oc2)
		}
	}
	if !hasNonZero {
		return nil
	}
	totalCells64 := uint64(len(groups)) * uint64(len(c2Used))
	if totalCells64 == 0 || totalCells64 > 0xFFFF {
		return nil
	}
	totalCells := int(totalCells64)
	v1List := make([]gposValueDelta, totalCells)
	v2List := make([]gposValueDelta, totalCells)
	cellIdx := 0
	for _, g := range groups {
		for _, oc2 := range c2Used {
			v1, v2 := readCell(g.origC1, oc2)
			v1List[cellIdx] = v1
			v2List[cellIdx] = v2
			cellIdx++
		}
	}
	vf1 := effectiveGPOSValueFormat(ps.f2.valueFormat1, v1List...)
	vf2 := effectiveGPOSValueFormat(ps.f2.valueFormat2, v2List...)
	if vf1 == 0 && vf2 == 0 {
		return nil
	}
	matSize := totalCells * (valueRecordSize(vf1) + valueRecordSize(vf2))
	if 16+matSize > 0xFFFF {
		return nil
	}
	var newCovGIDs []uint16
	var cd1Items []otGIDClass
	for newC1, g := range groups {
		for _, ng := range g.newGIDs {
			newCovGIDs = append(newCovGIDs, ng)
			if newC1 != 0 {
				cd1Items = append(cd1Items, otGIDClass{gid: ng, cls: uint16(newC1)})
			}
		}
	}
	sort.Slice(newCovGIDs, func(i, j int) bool { return newCovGIDs[i] < newCovGIDs[j] })
	sort.Slice(cd1Items, func(i, j int) bool { return cd1Items[i].gid < cd1Items[j].gid })
	var cd2Items []otGIDClass
	for newC2 := 1; newC2 < len(c2Used); newC2++ {
		for _, ng := range c2GIDs[c2Used[newC2]] {
			cd2Items = append(cd2Items, otGIDClass{gid: ng, cls: uint16(newC2)})
		}
	}
	sort.Slice(cd2Items, func(i, j int) bool { return cd2Items[i].gid < cd2Items[j].gid })
	covBytes := encodeSubsetCoverage(newCovGIDs)
	cd1Bytes := encodeSubsetClassDef(cd1Items)
	cd2Bytes := encodeSubsetClassDef(cd2Items)
	covOff := 16 + matSize
	cd1Off := covOff + len(covBytes)
	cd2Off := cd1Off + len(cd1Bytes)
	poolBase := cd2Off + len(cd2Bytes)
	if cd2Off > 0xFFFF {
		return nil
	}
	var matrix bytes.Buffer
	var pool otVarIndexPool
	for i := 0; i < totalCells; i++ {
		if !appendGPOSValueRecordEx(&matrix, vf1, v1List[i], &pool, poolBase) {
			return nil
		}
		if !appendGPOSValueRecordEx(&matrix, vf2, v2List[i], &pool, poolBase) {
			return nil
		}
	}
	out := make([]byte, poolBase+pool.buf.Len())
	binary.BigEndian.PutUint16(out[0:2], 2)
	binary.BigEndian.PutUint16(out[2:4], uint16(covOff))
	binary.BigEndian.PutUint16(out[4:6], vf1)
	binary.BigEndian.PutUint16(out[6:8], vf2)
	binary.BigEndian.PutUint16(out[8:10], uint16(cd1Off))
	binary.BigEndian.PutUint16(out[10:12], uint16(cd2Off))
	binary.BigEndian.PutUint16(out[12:14], uint16(len(groups)))
	binary.BigEndian.PutUint16(out[14:16], uint16(len(c2Used)))
	copy(out[16:], matrix.Bytes())
	copy(out[covOff:], covBytes)
	copy(out[cd1Off:], cd1Bytes)
	copy(out[cd2Off:], cd2Bytes)
	copy(out[poolBase:], pool.buf.Bytes())
	return out
}

// subsetGPOSPairSubtable 裁剪并重编码单个GPOS PairPos Format 1或Format 2子表（单子表接口，保留兼容）
// 入参: sub 源PairPos子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪后的首个PairPos子表字节切片，无有效调整返回nil
func subsetGPOSPairSubtable(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	subs := subsetGPOSPairSubtables(sub, oldGIDs, oldToNew)
	if len(subs) == 0 {
		return nil
	}
	return subs[0]
}

// subsetGPOSPairSubtables 裁剪并重编码GPOS PairPos Format 1/2子表，超64KB自动按互不相交Coverage分片输出供ExtensionPos 32位偏移封装
// 入参: sub 源PairPos子表字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: [][]byte 一个或多个裁剪后的PairPos子表字节切片，无有效调整返回nil
func subsetGPOSPairSubtables(sub []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) [][]byte {
	ps, ok := parseGPOSPairSubtable(sub)
	if !ok {
		return nil
	}
	switch ps.format {
	case 1:
		var firsts []uint16
		var sets [][]subsetGPOSPairRec
		recSize := 2 + ps.f1.vr1Size + ps.f1.vr2Size
		totalPairs := 0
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
			if uint64(2)+uint64(cnt)*uint64(recSize) > uint64(len(rawSet)) {
				continue
			}
			var kept []subsetGPOSPairRec
			for i := 0; i < cnt; i++ {
				off := 2 + i*recSize
				oldSec := binary.BigEndian.Uint16(rawSet[off : off+2])
				newSec, exists := oldToNew[oldSec]
				if !exists {
					continue
				}
				if totalPairs >= subsetMaxGPOSPairCount {
					break
				}
				totalPairs++
				v1 := readValueRecordFull(ps.f1.raw, rawSet[off+2:off+2+ps.f1.vr1Size], ps.f1.valueFormat1)
				v2 := readValueRecordFull(ps.f1.raw, rawSet[off+2+ps.f1.vr1Size:off+recSize], ps.f1.valueFormat2)
				kept = append(kept, subsetGPOSPairRec{second: newSec, v1: v1, v2: v2})
			}
			if len(kept) > 0 && len(kept) <= 0xFFFF {
				sort.Slice(kept, func(i, j int) bool { return kept[i].second < kept[j].second })
				firsts = append(firsts, oldToNew[oldG])
				sets = append(sets, kept)
			}
		}
		return splitSubsetGPOSPairF1Chunks(firsts, sets, ps.f1.valueFormat1, ps.f1.valueFormat2)
	case 2:
		if ps.f2.valueFormat1 == 0 && ps.f2.valueFormat2 == 0 {
			return nil
		}
		oldRecSize := ps.f2.vr1Size + ps.f2.vr2Size
		if oldRecSize == 0 {
			return nil
		}
		c1Idx := make(map[uint16]int)
		var groups []subsetGPOSPairF2Group
		for _, oldG := range oldGIDs {
			if _, hit := ps.f2.cov.lookup(oldG); !hit {
				continue
			}
			newG := oldToNew[oldG]
			origC := ps.f2.classDef1.lookup(oldG)
			if int(origC) >= ps.f2.class1Count {
				origC = 0
			}
			idx, exists := c1Idx[origC]
			if !exists {
				idx = len(groups)
				c1Idx[origC] = idx
				groups = append(groups, subsetGPOSPairF2Group{origC1: origC})
			}
			groups[idx].newGIDs = append(groups[idx].newGIDs, newG)
		}
		if len(groups) == 0 {
			return nil
		}
		c2Seen := map[uint16]bool{0: true}
		c2All := []uint16{0}
		c2GIDs := make(map[uint16][]uint16)
		for _, oldG := range oldGIDs {
			origC := ps.f2.classDef2.lookup(oldG)
			if int(origC) >= ps.f2.class2Count {
				origC = 0
			}
			if !c2Seen[origC] {
				c2Seen[origC] = true
				c2All = append(c2All, origC)
			}
			c2GIDs[origC] = append(c2GIDs[origC], oldToNew[oldG])
		}
		if whole := encodeSubsetGPOSPairF2Chunk(&ps, groups, c2All, c2GIDs, oldRecSize); len(whole) > 0 {
			return [][]byte{whole}
		}
		recLen64 := uint64(len(ps.f2.records))
		var out [][]byte
		for start := 0; start < len(groups); {
			lo, hi := 1, len(groups)-start
			var best []byte
			bestCnt := 0
			for lo <= hi {
				mid := lo + (hi-lo)/2
				cand := encodeSubsetGPOSPairF2Chunk(&ps, groups[start:start+mid], c2All, c2GIDs, oldRecSize)
				if len(cand) > 0 {
					best = cand
					bestCnt = mid
					lo = mid + 1
				} else {
					hi = mid - 1
				}
			}
			if bestCnt > 0 {
				out = append(out, best)
				start += bestCnt
				continue
			}
			g := groups[start]
			var rowPairs []subsetGPOSPairRec
			for _, oc2 := range c2All {
				off64 := (uint64(g.origC1)*uint64(ps.f2.class2Count) + uint64(oc2)) * uint64(oldRecSize)
				if off64 > recLen64 || uint64(oldRecSize) > recLen64-off64 {
					continue
				}
				off := int(off64)
				v1 := readValueRecordFull(ps.f2.raw, ps.f2.records[off:off+ps.f2.vr1Size], ps.f2.valueFormat1)
				v2 := readValueRecordFull(ps.f2.raw, ps.f2.records[off+ps.f2.vr1Size:off+oldRecSize], ps.f2.valueFormat2)
				if v1 == (gposValueDelta{}) && v2 == (gposValueDelta{}) {
					continue
				}
				for _, secNewG := range c2GIDs[oc2] {
					rowPairs = append(rowPairs, subsetGPOSPairRec{second: secNewG, v1: v1, v2: v2})
				}
			}
			if len(rowPairs) > 0 && len(rowPairs) <= 0xFFFF {
				sort.Slice(rowPairs, func(i, j int) bool { return rowPairs[i].second < rowPairs[j].second })
				f1Firsts := append([]uint16(nil), g.newGIDs...)
				sort.Slice(f1Firsts, func(i, j int) bool { return f1Firsts[i] < f1Firsts[j] })
				f1Sets := make([][]subsetGPOSPairRec, len(f1Firsts))
				for i := range f1Sets {
					f1Sets[i] = rowPairs
				}
				out = append(out, splitSubsetGPOSPairF1Chunks(f1Firsts, f1Sets, ps.f2.valueFormat1, ps.f2.valueFormat2)...)
			}
			start++
		}
		return out
	}
	return nil
}

// encodeSubsetAnchor 将有效GPOS锚点编码为Anchor Format 1或带VariationIndex的Anchor Format 3
// 入参: a 锚点坐标与可选VariationIndex
// 返回: []byte 编码后的Anchor字节切片
func encodeSubsetAnchor(a gposAnchor) []byte {
	if !a.xVar.valid && !a.yVar.valid {
		var b [6]byte
		binary.BigEndian.PutUint16(b[0:2], 1)
		binary.BigEndian.PutUint16(b[2:4], uint16(a.x))
		binary.BigEndian.PutUint16(b[4:6], uint16(a.y))
		return b[:]
	}
	var buf bytes.Buffer
	var hdr [10]byte
	binary.BigEndian.PutUint16(hdr[0:2], 3)
	binary.BigEndian.PutUint16(hdr[2:4], uint16(a.x))
	binary.BigEndian.PutUint16(hdr[4:6], uint16(a.y))
	nextOff := uint16(10)
	var tail bytes.Buffer
	writeVI := func(vi otVarIndex) uint16 {
		off := nextOff
		var raw [6]byte
		binary.BigEndian.PutUint16(raw[0:2], vi.outer)
		binary.BigEndian.PutUint16(raw[2:4], vi.inner)
		binary.BigEndian.PutUint16(raw[4:6], 0x8000)
		tail.Write(raw[:])
		nextOff += 6
		return off
	}
	if a.xVar.valid {
		binary.BigEndian.PutUint16(hdr[6:8], writeVI(a.xVar))
	}
	if a.yVar.valid {
		if a.xVar.valid && a.yVar == a.xVar {
			binary.BigEndian.PutUint16(hdr[8:10], binary.BigEndian.Uint16(hdr[6:8]))
		} else {
			binary.BigEndian.PutUint16(hdr[8:10], writeVI(a.yVar))
		}
	}
	buf.Write(hdr[:])
	buf.Write(tail.Bytes())
	return buf.Bytes()
}

// subsetGPOSCursiveSubtable 裁剪并重编码单个GPOS CursivePos Format 1子表（支持Anchor Format 3）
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
			body.Write(encodeSubsetAnchor(rec.entry))
		}
		if rec.exit.ok {
			off := hdrLen + body.Len()
			if off > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(hdr[8+i*4:], uint16(off))
			body.Write(encodeSubsetAnchor(rec.exit))
		}
	}
	return append(hdr, body.Bytes()...)
}

// encodeSubsetGPOSMarkAttachChunk 将指定一批附标与基准记录编码为单个MarkAttach Format 1子表（超uint16偏移返回nil）
// 入参: lType 查找表类型(4/5/6), markGIDs 新附标字形切片, markRecs 对应附标记录(使用源class编号), baseGIDs 新基准字形切片, baseRows 基准锚点行(非连字), ligRows 连字锚点行(连字)
// 返回: []byte 编码后的MarkAttach子表字节切片，无有效记录或超限返回nil
func encodeSubsetGPOSMarkAttachChunk(lType uint16, markGIDs []uint16, markRecs []gposMarkRecord, baseGIDs []uint16, baseRows [][]gposAnchor, ligRows [][][]gposAnchor) []byte {
	if len(markGIDs) == 0 || len(baseGIDs) == 0 {
		return nil
	}
	usedMarkCls := make(map[uint16]bool)
	for _, mr := range markRecs {
		usedMarkCls[mr.class] = true
	}
	clsMap := make(map[uint16]uint16)
	var activeOrigCls []uint16
	addCls := func(oc uint16) {
		if !usedMarkCls[oc] {
			return
		}
		if _, ok := clsMap[oc]; !ok {
			clsMap[oc] = uint16(len(activeOrigCls))
			activeOrigCls = append(activeOrigCls, oc)
		}
	}
	if lType == gposTypeMarkToLigature {
		for _, comps := range ligRows {
			for _, row := range comps {
				for oc, a := range row {
					if a.ok {
						addCls(uint16(oc))
					}
				}
			}
		}
	} else {
		for _, row := range baseRows {
			for oc, a := range row {
				if a.ok {
					addCls(uint16(oc))
				}
			}
		}
	}
	newClassCount := len(activeOrigCls)
	if newClassCount == 0 {
		return nil
	}
	var chunkMarkGIDs []uint16
	var chunkMarkRecs []gposMarkRecord
	for i, mr := range markRecs {
		if nc, ok := clsMap[mr.class]; ok {
			chunkMarkGIDs = append(chunkMarkGIDs, markGIDs[i])
			chunkMarkRecs = append(chunkMarkRecs, gposMarkRecord{class: nc, anchor: mr.anchor})
		}
	}
	if len(chunkMarkGIDs) == 0 {
		return nil
	}
	var chunkBaseGIDs []uint16
	var chunkBaseRows [][]gposAnchor
	var chunkLigRows [][][]gposAnchor
	if lType == gposTypeMarkToLigature {
		for i, comps := range ligRows {
			newComps := make([][]gposAnchor, len(comps))
			hasAny := false
			for c, row := range comps {
				nr := make([]gposAnchor, newClassCount)
				for nc, oc := range activeOrigCls {
					if int(oc) < len(row) && row[oc].ok {
						nr[nc] = row[oc]
						hasAny = true
					}
				}
				newComps[c] = nr
			}
			if hasAny {
				chunkBaseGIDs = append(chunkBaseGIDs, baseGIDs[i])
				chunkLigRows = append(chunkLigRows, newComps)
			}
		}
	} else {
		for i, row := range baseRows {
			nr := make([]gposAnchor, newClassCount)
			hasAny := false
			for nc, oc := range activeOrigCls {
				if int(oc) < len(row) && row[oc].ok {
					nr[nc] = row[oc]
					hasAny = true
				}
			}
			if hasAny {
				chunkBaseGIDs = append(chunkBaseGIDs, baseGIDs[i])
				chunkBaseRows = append(chunkBaseRows, nr)
			}
		}
	}
	if len(chunkBaseGIDs) == 0 {
		return nil
	}
	markCovBytes := encodeSubsetCoverage(chunkMarkGIDs)
	baseCovBytes := encodeSubsetCoverage(chunkBaseGIDs)
	markArrHdrLen := 2 + len(chunkMarkRecs)*4
	if markArrHdrLen > 0xFFFF {
		return nil
	}
	markArrHdr := make([]byte, markArrHdrLen)
	binary.BigEndian.PutUint16(markArrHdr[0:2], uint16(len(chunkMarkRecs)))
	var markAnchors bytes.Buffer
	for i, mr := range chunkMarkRecs {
		off := markArrHdrLen + markAnchors.Len()
		if off > 0xFFFF {
			return nil
		}
		binary.BigEndian.PutUint16(markArrHdr[2+i*4:], mr.class)
		binary.BigEndian.PutUint16(markArrHdr[4+i*4:], uint16(off))
		markAnchors.Write(encodeSubsetAnchor(mr.anchor))
	}
	markArrBytes := append(markArrHdr, markAnchors.Bytes()...)
	var baseArrBytes []byte
	if lType == gposTypeMarkToLigature {
		laHdrLen := 2 + len(chunkLigRows)*2
		if laHdrLen > 0xFFFF {
			return nil
		}
		laHdr := make([]byte, laHdrLen)
		binary.BigEndian.PutUint16(laHdr[0:2], uint16(len(chunkLigRows)))
		var laBody bytes.Buffer
		for i, comps := range chunkLigRows {
			off := laHdrLen + laBody.Len()
			if off > 0xFFFF {
				return nil
			}
			binary.BigEndian.PutUint16(laHdr[2+i*2:], uint16(off))
			compHdrLen := 2 + len(comps)*newClassCount*2
			if compHdrLen > 0xFFFF {
				return nil
			}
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
					compBody.Write(encodeSubsetAnchor(a))
				}
			}
			laBody.Write(compHdr)
			laBody.Write(compBody.Bytes())
		}
		baseArrBytes = append(laHdr, laBody.Bytes()...)
	} else {
		baHdrLen := 2 + len(chunkBaseRows)*newClassCount*2
		if baHdrLen > 0xFFFF {
			return nil
		}
		baHdr := make([]byte, baHdrLen)
		binary.BigEndian.PutUint16(baHdr[0:2], uint16(len(chunkBaseRows)))
		var baBody bytes.Buffer
		for i, row := range chunkBaseRows {
			for cls, a := range row {
				if !a.ok {
					continue
				}
				aOff := baHdrLen + baBody.Len()
				if aOff > 0xFFFF {
					return nil
				}
				binary.BigEndian.PutUint16(baHdr[2+(i*newClassCount+cls)*2:], uint16(aOff))
				baBody.Write(encodeSubsetAnchor(a))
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

// subsetGPOSMarkAttachSubtables 裁剪并重编码GPOS附标定位子表，超64KB自动按互不相交Coverage分片输出供ExtensionPos 32位偏移封装
// 入参: sub 源附标定位子表字节切片, lType GPOS查找表类型(4/5/6), oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: [][]byte 一个或多个裁剪后的附标定位子表字节切片，无有效记录返回nil
func subsetGPOSMarkAttachSubtables(sub []byte, lType uint16, oldGIDs []uint16, oldToNew map[uint16]uint16) [][]byte {
	ms, ok := parseGPOSMarkAttachSubtable(sub, lType)
	if !ok {
		return nil
	}
	var markGIDs []uint16
	var markRecs []gposMarkRecord
	validCls := make(map[uint16]bool)
	for _, oldG := range oldGIDs {
		mi, hit := ms.markCov.lookup(oldG)
		if !hit || mi >= len(ms.marks) || !ms.marks[mi].anchor.ok {
			continue
		}
		mr := ms.marks[mi]
		validCls[mr.class] = true
		markGIDs = append(markGIDs, oldToNew[oldG])
		markRecs = append(markRecs, mr)
	}
	if len(markGIDs) == 0 || len(validCls) == 0 {
		return nil
	}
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
			hasAny := false
			for _, row := range comps {
				for oc, a := range row {
					if a.ok && validCls[uint16(oc)] {
						hasAny = true
						break
					}
				}
				if hasAny {
					break
				}
			}
			if hasAny {
				baseGIDs = append(baseGIDs, oldToNew[oldG])
				ligRows = append(ligRows, comps)
			}
		} else {
			if bi >= len(ms.baseAnchor) {
				continue
			}
			row := ms.baseAnchor[bi]
			hasAny := false
			for oc, a := range row {
				if a.ok && validCls[uint16(oc)] {
					hasAny = true
					break
				}
			}
			if hasAny {
				baseGIDs = append(baseGIDs, oldToNew[oldG])
				baseRows = append(baseRows, row)
			}
		}
	}
	if len(baseGIDs) == 0 {
		return nil
	}
	if whole := encodeSubsetGPOSMarkAttachChunk(lType, markGIDs, markRecs, baseGIDs, baseRows, ligRows); len(whole) > 0 {
		return [][]byte{whole}
	}
	encodeSlice := func(mStart, mEnd, bStart, bEnd int) []byte {
		var bSub [][]gposAnchor
		var lSub [][][]gposAnchor
		if lType == gposTypeMarkToLigature {
			lSub = ligRows[bStart:bEnd]
		} else {
			bSub = baseRows[bStart:bEnd]
		}
		return encodeSubsetGPOSMarkAttachChunk(lType, markGIDs[mStart:mEnd], markRecs[mStart:mEnd], baseGIDs[bStart:bEnd], bSub, lSub)
	}
	var out [][]byte
	for bStart := 0; bStart < len(baseGIDs); {
		lo, hi := 1, len(baseGIDs)-bStart
		var best []byte
		bestCnt := 0
		for lo <= hi {
			mid := lo + (hi-lo)/2
			cand := encodeSlice(0, len(markGIDs), bStart, bStart+mid)
			if len(cand) > 0 {
				best = cand
				bestCnt = mid
				lo = mid + 1
			} else {
				hi = mid - 1
			}
		}
		if bestCnt > 0 {
			out = append(out, best)
			bStart += bestCnt
			continue
		}
		for mStart := 0; mStart < len(markGIDs); {
			mlo, mhi := 1, len(markGIDs)-mStart
			var mbest []byte
			mbestCnt := 0
			for mlo <= mhi {
				mmid := mlo + (mhi-mlo)/2
				cand := encodeSlice(mStart, mStart+mmid, bStart, bStart+1)
				if len(cand) > 0 {
					mbest = cand
					mbestCnt = mmid
					mlo = mmid + 1
				} else {
					mhi = mmid - 1
				}
			}
			if mbestCnt == 0 {
				mStart++
				continue
			}
			out = append(out, mbest)
			mStart += mbestCnt
		}
		bStart++
	}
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
	origFV := parseFeatureVariations(table, origLookupCount)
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
	if origFV != nil {
		for _, rec := range origFV.records {
			if rec.impossible {
				continue
			}
			for _, sub := range rec.substs {
				for _, idx := range sub.lookups {
					if int(idx) < origLookupCount && !reachable[idx] {
						reachable[idx] = true
						queue = append(queue, idx)
					}
				}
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
			if isGPOS {
				switch rl.lType {
				case gposTypeSingle:
					if outSub := subsetGPOSSingleSubtable(sub, oldGIDs, oldToNew); len(outSub) > 0 {
						keptSubs = append(keptSubs, outSub)
					}
				case gposTypePair:
					keptSubs = append(keptSubs, subsetGPOSPairSubtables(sub, oldGIDs, oldToNew)...)
				case gposTypeCursive:
					if outSub := subsetGPOSCursiveSubtable(sub, oldGIDs, oldToNew); len(outSub) > 0 {
						keptSubs = append(keptSubs, outSub)
					}
				case gposTypeMarkToBase, gposTypeMarkToLigature, gposTypeMarkToMark:
					keptSubs = append(keptSubs, subsetGPOSMarkAttachSubtables(sub, rl.lType, oldGIDs, oldToNew)...)
				}
			} else {
				var outSub []byte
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
				if len(outSub) > 0 {
					keptSubs = append(keptSubs, outSub)
				}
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
	fvRefFeats := make(map[uint16]bool)
	if origFV != nil {
		for _, rec := range origFV.records {
			if rec.impossible {
				continue
			}
			for _, sub := range rec.substs {
				for _, oldLk := range sub.lookups {
					if _, ok := oldLookupToNew[oldLk]; ok {
						fvRefFeats[sub.featureIndex] = true
						break
					}
				}
			}
		}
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
		if fOff+4+lkCnt*2 > len(table) {
			continue
		}
		var mapped []uint16
		for j := 0; j < lkCnt; j++ {
			oldIdx := binary.BigEndian.Uint16(table[fOff+4+j*2:])
			if newIdx, ok := oldLookupToNew[oldIdx]; ok {
				mapped = append(mapped, newIdx)
			}
		}
		if len(mapped) == 0 && !fvRefFeats[uint16(i)] {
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
	var fvBytes []byte
	if origFV != nil {
		fvBytes = encodeSubsetFeatureVariations(origFV, oldFeatToNew, oldLookupToNew)
	}
	hdrLen := 10
	outVer := uint32(0x00010000)
	if len(fvBytes) > 0 {
		hdrLen = 14
		outVer = 0x00010001
	}
	scriptOff := hdrLen
	featOff := scriptOff + len(scriptListBytes)
	lookupOff := featOff + len(featListBytes)
	if lookupOff > 0xFFFF {
		return nil
	}
	fvOff := lookupOff + len(lookupListBytes)
	out := make([]byte, fvOff+len(fvBytes))
	binary.BigEndian.PutUint32(out[0:4], outVer)
	binary.BigEndian.PutUint16(out[4:6], uint16(scriptOff))
	binary.BigEndian.PutUint16(out[6:8], uint16(featOff))
	binary.BigEndian.PutUint16(out[8:10], uint16(lookupOff))
	if len(fvBytes) > 0 {
		binary.BigEndian.PutUint32(out[10:14], uint32(fvOff))
	}
	copy(out[scriptOff:], scriptListBytes)
	copy(out[featOff:], featListBytes)
	copy(out[lookupOff:], lookupListBytes)
	if len(fvBytes) > 0 {
		copy(out[fvOff:], fvBytes)
	}
	return out
}

// encodeSubsetFeatureVariations 按新Feature与Lookup映射重编码GSUB/GPOS v1.1 FeatureVariations表
// 入参: fv 原解析后的FeatureVariations结构, oldFeatToNew 旧Feature索引到新索引映射, oldLookupToNew 旧Lookup索引到新索引映射
// 返回: []byte 重编码后的FeatureVariations字节切片，无有效替代记录返回nil
func encodeSubsetFeatureVariations(fv *otFeatureVariations, oldFeatToNew, oldLookupToNew map[uint16]uint16) []byte {
	if fv == nil || len(fv.records) == 0 {
		return nil
	}
	type keptFVRec struct {
		conds  []otFeatureCondition
		substs []otFeatureSubst
	}
	var kept []keptFVRec
	for _, rec := range fv.records {
		if rec.impossible {
			continue
		}
		var mappedSubsts []otFeatureSubst
		for _, sub := range rec.substs {
			newFIdx, ok := oldFeatToNew[sub.featureIndex]
			if !ok {
				continue
			}
			var lks []uint16
			for _, oldLk := range sub.lookups {
				if newLk, lok := oldLookupToNew[oldLk]; lok {
					lks = append(lks, newLk)
				}
			}
			mappedSubsts = append(mappedSubsts, otFeatureSubst{featureIndex: newFIdx, lookups: lks})
		}
		if len(mappedSubsts) > 1 {
			sort.Slice(mappedSubsts, func(i, j int) bool { return mappedSubsts[i].featureIndex < mappedSubsts[j].featureIndex })
		}
		kept = append(kept, keptFVRec{conds: rec.conditions, substs: mappedSubsts})
	}
	for len(kept) > 0 && len(kept[len(kept)-1].substs) == 0 {
		kept = kept[:len(kept)-1]
	}
	if len(kept) == 0 {
		return nil
	}
	hdrLen := 8 + len(kept)*8
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint16(hdr[0:2], 1)
	binary.BigEndian.PutUint16(hdr[2:4], 0)
	binary.BigEndian.PutUint32(hdr[4:8], uint32(len(kept)))
	var body bytes.Buffer
	encodeF214 := func(v float64) uint16 {
		r := int(math.Round(v * 16384.0))
		if r < -32768 {
			r = -32768
		}
		if r > 32767 {
			r = 32767
		}
		return uint16(int16(r))
	}
	for i, rec := range kept {
		var csOff uint32
		if len(rec.conds) > 0 {
			csOff = uint32(hdrLen + body.Len())
			csHdrLen := 2 + len(rec.conds)*4
			cs := make([]byte, csHdrLen+len(rec.conds)*8)
			binary.BigEndian.PutUint16(cs[0:2], uint16(len(rec.conds)))
			for c, cond := range rec.conds {
				cOff := csHdrLen + c*8
				binary.BigEndian.PutUint32(cs[2+c*4:6+c*4], uint32(cOff))
				binary.BigEndian.PutUint16(cs[cOff:cOff+2], 1)
				binary.BigEndian.PutUint16(cs[cOff+2:cOff+4], cond.axisIndex)
				binary.BigEndian.PutUint16(cs[cOff+4:cOff+6], encodeF214(cond.minVal))
				binary.BigEndian.PutUint16(cs[cOff+6:cOff+8], encodeF214(cond.maxVal))
			}
			body.Write(cs)
		}
		fsOff := uint32(hdrLen + body.Len())
		fsHdrLen := 6 + len(rec.substs)*6
		fsHdr := make([]byte, fsHdrLen)
		binary.BigEndian.PutUint16(fsHdr[0:2], 1)
		binary.BigEndian.PutUint16(fsHdr[2:4], 0)
		binary.BigEndian.PutUint16(fsHdr[4:6], uint16(len(rec.substs)))
		var fsBody bytes.Buffer
		var tmp [2]byte
		for s, sub := range rec.substs {
			afOff := uint32(fsHdrLen + fsBody.Len())
			binary.BigEndian.PutUint16(fsHdr[6+s*6:8+s*6], sub.featureIndex)
			binary.BigEndian.PutUint32(fsHdr[8+s*6:12+s*6], afOff)
			fsBody.Write([]byte{0, 0})
			binary.BigEndian.PutUint16(tmp[:], uint16(len(sub.lookups)))
			fsBody.Write(tmp[:])
			for _, lk := range sub.lookups {
				binary.BigEndian.PutUint16(tmp[:], lk)
				fsBody.Write(tmp[:])
			}
		}
		body.Write(fsHdr)
		body.Write(fsBody.Bytes())
		binary.BigEndian.PutUint32(hdr[8+i*8:12+i*8], csOff)
		binary.BigEndian.PutUint32(hdr[12+i*8:16+i*8], fsOff)
	}
	return append(hdr, body.Bytes()...)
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

// writeUint24BE 将24位无符号整数按大端序写入3字节切片
// 入参: dst 至少3字节的目标切片, v 待写入的24位无符号整数
func writeUint24BE(dst []byte, v uint32) {
	dst[0] = byte(v >> 16)
	dst[1] = byte(v >> 8)
	dst[2] = byte(v)
}

// colrV1TransformPaintLen 返回COLR v1 Format 12..31变换节点头部字节长度
// 入参: fmtID Paint格式编号
// 返回: int 节点头部长度（非变换格式返回0）
func colrV1TransformPaintLen(fmtID uint8) int {
	switch fmtID {
	case 12, 13:
		return 7
	case 14, 16, 28:
		return 8
	case 15, 17, 18, 29, 30:
		return 12
	case 19, 31:
		return 16
	case 20, 24:
		return 6
	case 21, 22, 25, 26:
		return 10
	case 23, 27:
		return 14
	default:
		return 0
	}
}

// collectCOLRDependencies 迭代收集COLR v0图层与COLR v1 Paint图可达的全部轮廓字形及引用字形编号
// 入参: colr COLR表原始字节切片, keepSet 保留字形集合（就地扩充）, numGlyphs 字形总数
func collectCOLRDependencies(colr []byte, keepSet map[uint16]bool, numGlyphs int) {
	if len(colr) < 14 {
		return
	}
	ver := binary.BigEndian.Uint16(colr[0:2])
	if ver != 0 && ver != 1 {
		return
	}
	numBase := int(binary.BigEndian.Uint16(colr[2:4]))
	baseOff := uint64(binary.BigEndian.Uint32(colr[4:8]))
	layerOff := uint64(binary.BigEndian.Uint32(colr[8:12]))
	numLayers := int(binary.BigEndian.Uint16(colr[12:14]))
	if numBase > 0 && numLayers > 0 && baseOff+uint64(numBase)*6 <= uint64(len(colr)) && layerOff+uint64(numLayers)*4 <= uint64(len(colr)) {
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
	if ver != 1 || len(colr) < 26 {
		return
	}
	bglOff := uint64(binary.BigEndian.Uint32(colr[14:18]))
	llOff := uint64(binary.BigEndian.Uint32(colr[18:22]))
	if bglOff == 0 || bglOff+4 > uint64(len(colr)) {
		return
	}
	bgl := colr[bglOff:]
	bCnt := uint64(binary.BigEndian.Uint32(bgl[0:4]))
	if bCnt == 0 || 4+bCnt*6 > uint64(len(bgl)) {
		return
	}
	baseMap := make(map[uint16]uint32, int(bCnt))
	for i := uint64(0); i < bCnt; i++ {
		p := 4 + i*6
		baseMap[binary.BigEndian.Uint16(bgl[p:])] = binary.BigEndian.Uint32(bgl[p+2:])
	}
	var ll []byte
	var llOffs []uint32
	if llOff > 0 && llOff+4 <= uint64(len(colr)) {
		ll = colr[llOff:]
		lCnt := uint64(binary.BigEndian.Uint32(ll[0:4]))
		if lCnt > 0 && 4+lCnt*4 <= uint64(len(ll)) {
			llOffs = make([]uint32, int(lCnt))
			for i := uint64(0); i < lCnt; i++ {
				llOffs[i] = binary.BigEndian.Uint32(ll[4+i*4:])
			}
		}
	}
	visitedBase := make(map[uint16]bool)
	visitedPaint := make(map[uint64]bool)
	queue := make([]uint16, 0, len(keepSet))
	for g := range keepSet {
		if _, ok := baseMap[g]; ok {
			visitedBase[g] = true
			queue = append(queue, g)
		}
	}
	var walkPaint func(absOff uint64, depth int)
	walkPaint = func(absOff uint64, depth int) {
		if absOff >= uint64(len(colr)) || depth > colrV1MaxDepth || visitedPaint[absOff] {
			return
		}
		visitedPaint[absOff] = true
		p := colr[absOff:]
		fmtID := p[0]
		if colrV1TransformPaintLen(fmtID) > 0 {
			if len(p) >= 4 {
				subOff := readUint24BE(p[1:4])
				if subOff > 0 && uint64(subOff) < uint64(len(p)) {
					walkPaint(absOff+uint64(subOff), depth+1)
				}
			}
			return
		}
		switch fmtID {
		case 1:
			if len(p) < 6 {
				return
			}
			num := int(p[1])
			first := binary.BigEndian.Uint32(p[2:6])
			for i := 0; i < num; i++ {
				idx := uint64(first) + uint64(i)
				if idx >= uint64(len(llOffs)) {
					break
				}
				lo := uint64(llOffs[idx])
				if lo < uint64(len(ll)) {
					walkPaint(llOff+lo, depth+1)
				}
			}
		case 10:
			if len(p) < 6 {
				return
			}
			subOff := readUint24BE(p[1:4])
			gid := binary.BigEndian.Uint16(p[4:6])
			if int(gid) < numGlyphs {
				keepSet[gid] = true
			}
			if subOff > 0 && uint64(subOff) < uint64(len(p)) {
				walkPaint(absOff+uint64(subOff), depth+1)
			}
		case 11:
			if len(p) < 3 {
				return
			}
			refGID := binary.BigEndian.Uint16(p[1:3])
			if int(refGID) < numGlyphs {
				keepSet[refGID] = true
			}
			if _, ok := baseMap[refGID]; ok && !visitedBase[refGID] {
				visitedBase[refGID] = true
				queue = append(queue, refGID)
			}
		case 32:
			if len(p) < 8 {
				return
			}
			srcOff := readUint24BE(p[1:4])
			dstOff := readUint24BE(p[5:8])
			if srcOff > 0 && uint64(srcOff) < uint64(len(p)) {
				walkPaint(absOff+uint64(srcOff), depth+1)
			}
			if dstOff > 0 && uint64(dstOff) < uint64(len(p)) {
				walkPaint(absOff+uint64(dstOff), depth+1)
			}
		}
	}
	for head := 0; head < len(queue); head++ {
		g := queue[head]
		pOff := uint64(baseMap[g])
		if pOff < uint64(len(bgl)) {
			walkPaint(bglOff+pOff, 0)
		}
	}
}

// collectSBIXDependencies 收集sbix位图表中dupe引用指向的依赖字形编号
// 入参: sbix sbix表原始字节切片, keepSet 保留字形集合（就地扩充）, numGlyphs 字形总数
func collectSBIXDependencies(sbix []byte, keepSet map[uint16]bool, numGlyphs int) {
	strikes := parseSBIXTable(sbix, numGlyphs)
	if len(strikes) == 0 {
		return
	}
	queue := make([]uint16, 0, len(keepSet))
	for g := range keepSet {
		queue = append(queue, g)
	}
	for head := 0; head < len(queue); head++ {
		g := queue[head]
		for _, st := range strikes {
			if int(g) >= st.numGlyphs {
				continue
			}
			off := uint64(binary.BigEndian.Uint32(st.raw[4+int(g)*4:]))
			next := uint64(binary.BigEndian.Uint32(st.raw[4+(int(g)+1)*4:]))
			if next <= off || next-off < 10 || next > uint64(len(st.raw)) {
				continue
			}
			if strings.EqualFold(strings.TrimSpace(string(st.raw[off+4:off+8])), "dupe") {
				refGID := binary.BigEndian.Uint16(st.raw[off+8 : off+10])
				if int(refGID) < numGlyphs && !keepSet[refGID] {
					keepSet[refGID] = true
					queue = append(queue, refGID)
				}
			}
		}
	}
}

// subsetCPALTable 按实际引用的调色板条目集合收敛重建CPAL多调色板颜色表（保持调色板索引对齐并在记录数溢出uint16时返回错误）
// 入参: cpal 原CPAL表原始字节切片, usedEntries 升序保留的原调色板条目索引列表
// 返回: []byte 收敛重建后的CPAL表字节切片, error 格式无效或颜色记录溢出错误
func subsetCPALTable(cpal []byte, usedEntries []uint16) ([]byte, error) {
	if len(cpal) < 14 || len(usedEntries) == 0 {
		return nil, fmt.Errorf("invalid CPAL table or empty used entries")
	}
	numEntries := int(binary.BigEndian.Uint16(cpal[2:4]))
	numPalettes := int(binary.BigEndian.Uint16(cpal[4:6]))
	numRecords := int(binary.BigEndian.Uint16(cpal[6:8]))
	recOff := uint64(binary.BigEndian.Uint32(cpal[8:12]))
	if numEntries <= 0 || numPalettes <= 0 || numRecords <= 0 || 12+numPalettes*2 > len(cpal) || recOff+uint64(numRecords)*4 > uint64(len(cpal)) {
		return nil, fmt.Errorf("truncated CPAL header or color records")
	}
	if len(usedEntries) > 0xFFFF {
		return nil, fmt.Errorf("CPAL entry count %d exceeds uint16 limit", len(usedEntries))
	}
	first0 := int(binary.BigEndian.Uint16(cpal[12:14]))
	if first0+numEntries > numRecords {
		return nil, fmt.Errorf("invalid default CPAL palette 0")
	}
	newNumEntries := len(usedEntries)
	var records [][4]byte
	newFirsts := make([]uint16, numPalettes)
	exactMap := make(map[string]uint16, numPalettes)
	palBuf := make([]byte, newNumEntries*4)
	for p := 0; p < numPalettes; p++ {
		fi := int(binary.BigEndian.Uint16(cpal[12+p*2 : 14+p*2]))
		if fi+numEntries > numRecords {
			newFirsts[p] = newFirsts[0]
			continue
		}
		palColors := make([][4]byte, newNumEntries)
		for i, oldIdx := range usedEntries {
			if int(oldIdx) < numEntries {
				pos := int(recOff) + (fi+int(oldIdx))*4
				copy(palColors[i][:], cpal[pos:pos+4])
				copy(palBuf[i*4:i*4+4], cpal[pos:pos+4])
			} else {
				clear(palBuf[i*4 : i*4+4])
			}
		}
		if idx, ok := exactMap[string(palBuf)]; ok {
			newFirsts[p] = idx
			continue
		}
		found := -1
		if len(records) <= 4096 {
			for k := 0; k+newNumEntries <= len(records); k++ {
				match := true
				for i := 0; i < newNumEntries; i++ {
					if records[k+i] != palColors[i] {
						match = false
						break
					}
				}
				if match {
					found = k
					break
				}
			}
		}
		if found >= 0 {
			newFirsts[p] = uint16(found)
			exactMap[string(palBuf)] = uint16(found)
		} else {
			if len(records)+len(palColors) > 0xFFFF {
				return nil, fmt.Errorf("CPAL color records count %d exceeds uint16 limit", len(records)+len(palColors))
			}
			idx := uint16(len(records))
			newFirsts[p] = idx
			exactMap[string(palBuf)] = idx
			records = append(records, palColors...)
		}
	}
	newRecOff := 12 + len(newFirsts)*2
	out := make([]byte, newRecOff+len(records)*4)
	binary.BigEndian.PutUint16(out[0:2], 0)
	binary.BigEndian.PutUint16(out[2:4], uint16(newNumEntries))
	binary.BigEndian.PutUint16(out[4:6], uint16(len(newFirsts)))
	binary.BigEndian.PutUint16(out[6:8], uint16(len(records)))
	binary.BigEndian.PutUint32(out[8:12], uint32(newRecOff))
	for i, fi := range newFirsts {
		binary.BigEndian.PutUint16(out[12+i*2:], fi)
	}
	for i, c := range records {
		copy(out[newRecOff+i*4:newRecOff+i*4+4], c[:])
	}
	return out, nil
}

// encodeCOLRFWord 将浮点设计单位坐标四舍五入并钳制编码为大端int16
// 入参: v 浮点设计单位值
// 返回: uint16 int16位模式
func encodeCOLRFWord(v float64) uint16 {
	r := math.Round(v)
	if r < -32768 {
		r = -32768
	} else if r > 32767 {
		r = 32767
	}
	return uint16(int16(r))
}

// encodeCOLRUFWord 将浮点无符号设计单位值四舍五入并钳制编码为大端uint16
// 入参: v 浮点设计单位值
// 返回: uint16 钳制后的uint16值
func encodeCOLRUFWord(v float64) uint16 {
	r := math.Round(v)
	if r < 0 {
		r = 0
	} else if r > 65535 {
		r = 65535
	}
	return uint16(r)
}

// encodeCOLRF2Dot14 将浮点比例值四舍五入并钳制编码为OpenType F2DOT14定点数
// 入参: v 浮点比例值
// 返回: uint16 F2DOT14位模式
func encodeCOLRF2Dot14(v float64) uint16 {
	r := math.Round(v * 16384.0)
	if r < -32768 {
		r = -32768
	} else if r > 32767 {
		r = 32767
	}
	return uint16(int16(r))
}

// encodeCOLRFixed1616 将浮点值四舍五入并钳制编码为OpenType Fixed(16.16)定点数
// 入参: v 浮点值
// 返回: uint32 Fixed(16.16)位模式
func encodeCOLRFixed1616(v float64) uint32 {
	r := math.Round(v * 65536.0)
	if r < -2147483648 {
		r = -2147483648
	} else if r > 2147483647 {
		r = 2147483647
	}
	return uint32(int32(r))
}

// bakeCOLRV1TransformPaint 将COLR v1可变变换节点(Format 13..31奇数格式)静态烘焙为对应的非可变变换节点字节
// 入参: p 原Paint节点字节切片, fmtID 可变变换格式编号, cd 含ItemVariationStore的colrData视图, coords 归一化轴坐标切片
// 返回: []byte 烘焙后的静态变换Paint字节切片, bool 是否编码成功
func bakeCOLRV1TransformPaint(p []byte, fmtID uint8, cd *colrData, coords []float64) ([]byte, bool) {
	switch fmtID {
	case 13:
		if len(p) < 7 {
			return nil, false
		}
		trOff := readUint24BE(p[4:7])
		if uint64(trOff)+28 > uint64(len(p)) {
			return nil, false
		}
		t := p[trOff:]
		var m [6]float64
		for i := 0; i < 6; i++ {
			m[i] = readFixed1616(t[i*4 : i*4+4])
		}
		if len(coords) > 0 && cd != nil {
			vb := binary.BigEndian.Uint32(t[24:28])
			if vb != 0xFFFFFFFF {
				for i := uint32(0); i < 6; i++ {
					m[i] += cd.varFixedDelta(vb+i, coords)
				}
			}
		}
		data := make([]byte, 7+24)
		data[0] = 12
		writeUint24BE(data[4:7], 7)
		for i := 0; i < 6; i++ {
			binary.BigEndian.PutUint32(data[7+i*4:], encodeCOLRFixed1616(m[i]))
		}
		return data, true
	case 15:
		if len(p) < 12 {
			return nil, false
		}
		dx := float64(int16(binary.BigEndian.Uint16(p[4:6])))
		dy := float64(int16(binary.BigEndian.Uint16(p[6:8])))
		if len(coords) > 0 && cd != nil {
			vb := binary.BigEndian.Uint32(p[8:12])
			if vb != 0xFFFFFFFF {
				dx += cd.varDelta(vb, coords)
				dy += cd.varDelta(vb+1, coords)
			}
		}
		data := make([]byte, 8)
		data[0] = 14
		binary.BigEndian.PutUint16(data[4:6], encodeCOLRFWord(dx))
		binary.BigEndian.PutUint16(data[6:8], encodeCOLRFWord(dy))
		return data, true
	case 17, 29:
		if len(p) < 12 {
			return nil, false
		}
		a := readF2Dot14(p[4:6])
		b := readF2Dot14(p[6:8])
		if len(coords) > 0 && cd != nil {
			vb := binary.BigEndian.Uint32(p[8:12])
			if vb != 0xFFFFFFFF {
				a += cd.varF2Dot14Delta(vb, coords)
				b += cd.varF2Dot14Delta(vb+1, coords)
			}
		}
		data := make([]byte, 8)
		data[0] = fmtID - 1
		binary.BigEndian.PutUint16(data[4:6], encodeCOLRF2Dot14(a))
		binary.BigEndian.PutUint16(data[6:8], encodeCOLRF2Dot14(b))
		return data, true
	case 19, 31:
		if len(p) < 16 {
			return nil, false
		}
		a := readF2Dot14(p[4:6])
		b := readF2Dot14(p[6:8])
		cx := float64(int16(binary.BigEndian.Uint16(p[8:10])))
		cy := float64(int16(binary.BigEndian.Uint16(p[10:12])))
		if len(coords) > 0 && cd != nil {
			vb := binary.BigEndian.Uint32(p[12:16])
			if vb != 0xFFFFFFFF {
				a += cd.varF2Dot14Delta(vb, coords)
				b += cd.varF2Dot14Delta(vb+1, coords)
				cx += cd.varDelta(vb+2, coords)
				cy += cd.varDelta(vb+3, coords)
			}
		}
		data := make([]byte, 12)
		data[0] = fmtID - 1
		binary.BigEndian.PutUint16(data[4:6], encodeCOLRF2Dot14(a))
		binary.BigEndian.PutUint16(data[6:8], encodeCOLRF2Dot14(b))
		binary.BigEndian.PutUint16(data[8:10], encodeCOLRFWord(cx))
		binary.BigEndian.PutUint16(data[10:12], encodeCOLRFWord(cy))
		return data, true
	case 21, 25:
		if len(p) < 10 {
			return nil, false
		}
		a := readF2Dot14(p[4:6])
		if len(coords) > 0 && cd != nil {
			vb := binary.BigEndian.Uint32(p[6:10])
			if vb != 0xFFFFFFFF {
				a += cd.varF2Dot14Delta(vb, coords)
			}
		}
		data := make([]byte, 6)
		data[0] = fmtID - 1
		binary.BigEndian.PutUint16(data[4:6], encodeCOLRF2Dot14(a))
		return data, true
	case 23, 27:
		if len(p) < 14 {
			return nil, false
		}
		a := readF2Dot14(p[4:6])
		cx := float64(int16(binary.BigEndian.Uint16(p[6:8])))
		cy := float64(int16(binary.BigEndian.Uint16(p[8:10])))
		if len(coords) > 0 && cd != nil {
			vb := binary.BigEndian.Uint32(p[10:14])
			if vb != 0xFFFFFFFF {
				a += cd.varF2Dot14Delta(vb, coords)
				cx += cd.varDelta(vb+1, coords)
				cy += cd.varDelta(vb+2, coords)
			}
		}
		data := make([]byte, 10)
		data[0] = fmtID - 1
		binary.BigEndian.PutUint16(data[4:6], encodeCOLRF2Dot14(a))
		binary.BigEndian.PutUint16(data[6:8], encodeCOLRFWord(cx))
		binary.BigEndian.PutUint16(data[8:10], encodeCOLRFWord(cy))
		return data, true
	}
	return nil, false
}

// subsetCOLRAndCPAL 按新旧字形映射对COLR v0/v1真子集化、可选在指定轴坐标静态烘焙COLR v1并同步收敛CPAL调色板颜色表
// 入参: colr 原COLR表原始字节切片, cpal 原CPAL表原始字节切片, oldToNew 旧GID到新GID映射, bakeVar 是否静态烘焙可变COLR v1表, varCoords 归一化可变轴坐标切片
// 返回: []byte 裁剪重映射后的COLR表字节切片, []byte 收敛重建后的CPAL表字节切片
func subsetCOLRAndCPAL(colr, cpal []byte, oldToNew map[uint16]uint16, bakeVar bool, varCoords []float64) ([]byte, []byte) {
	if len(colr) < 14 || len(cpal) < 14 {
		return nil, nil
	}
	ver := binary.BigEndian.Uint16(colr[0:2])
	if ver != 0 && ver != 1 {
		return nil, nil
	}
	numPalEntries := int(binary.BigEndian.Uint16(cpal[2:4]))
	usedPalMap := make(map[uint16]bool)
	recordPal := func(idx uint16) {
		if idx != 0xFFFF && int(idx) < numPalEntries {
			usedPalMap[idx] = true
		}
	}
	type v0BaseLayers struct {
		newGID uint16
		layers []colrLayerRecord
	}
	var keptV0 []v0BaseLayers
	numBaseV0 := int(binary.BigEndian.Uint16(colr[2:4]))
	baseOffV0 := uint64(binary.BigEndian.Uint32(colr[4:8]))
	layerOffV0 := uint64(binary.BigEndian.Uint32(colr[8:12]))
	numLayersV0 := int(binary.BigEndian.Uint16(colr[12:14]))
	if numBaseV0 > 0 && numLayersV0 > 0 && baseOffV0+uint64(numBaseV0)*6 <= uint64(len(colr)) && layerOffV0+uint64(numLayersV0)*4 <= uint64(len(colr)) {
		for i := 0; i < numBaseV0; i++ {
			pos := int(baseOffV0) + i*6
			newBase, ok := oldToNew[binary.BigEndian.Uint16(colr[pos:])]
			if !ok {
				continue
			}
			first := int(binary.BigEndian.Uint16(colr[pos+2:]))
			cnt := int(binary.BigEndian.Uint16(colr[pos+4:]))
			if cnt <= 0 || first+cnt > numLayersV0 {
				continue
			}
			ls := make([]colrLayerRecord, 0, cnt)
			allOK := true
			for k := 0; k < cnt; k++ {
				lPos := int(layerOffV0) + (first+k)*4
				newLG, exists := oldToNew[binary.BigEndian.Uint16(colr[lPos:])]
				if !exists {
					allOK = false
					break
				}
				pIdx := binary.BigEndian.Uint16(colr[lPos+2:])
				ls = append(ls, colrLayerRecord{gid: newLG, paletteIndex: pIdx})
			}
			if allOK {
				for _, lr := range ls {
					recordPal(lr.paletteIndex)
				}
				keptV0 = append(keptV0, v0BaseLayers{newGID: newBase, layers: ls})
			}
		}
	}
	sort.Slice(keptV0, func(i, j int) bool { return keptV0[i].newGID < keptV0[j].newGID })
	hasV1Data := false
	var v1BaseOff, v1LayerOff uint64
	var v1BaseList, v1LayerList, v1ClipList []byte
	var v1Layers []uint32
	type v1KeptBase struct {
		oldGID   uint16
		newGID   uint16
		paintOff uint32
	}
	var keptV1Bases []v1KeptBase
	if ver == 1 && len(colr) >= 26 {
		bglOff := uint64(binary.BigEndian.Uint32(colr[14:18]))
		llOff := uint64(binary.BigEndian.Uint32(colr[18:22]))
		clOff := uint64(binary.BigEndian.Uint32(colr[22:26]))
		if bglOff > 0 && bglOff+4 <= uint64(len(colr)) {
			v1BaseOff = bglOff
			v1BaseList = colr[bglOff:]
			cnt := uint64(binary.BigEndian.Uint32(v1BaseList[0:4]))
			if cnt > 0 && 4+cnt*6 <= uint64(len(v1BaseList)) {
				for i := uint64(0); i < cnt; i++ {
					p := 4 + i*6
					og := binary.BigEndian.Uint16(v1BaseList[p:])
					if ng, ok := oldToNew[og]; ok {
						keptV1Bases = append(keptV1Bases, v1KeptBase{
							oldGID:   og,
							newGID:   ng,
							paintOff: binary.BigEndian.Uint32(v1BaseList[p+2:]),
						})
					}
				}
			}
		}
		if llOff > 0 && llOff+4 <= uint64(len(colr)) {
			v1LayerOff = llOff
			v1LayerList = colr[llOff:]
			cnt := uint64(binary.BigEndian.Uint32(v1LayerList[0:4]))
			if cnt > 0 && 4+cnt*4 <= uint64(len(v1LayerList)) {
				v1Layers = make([]uint32, int(cnt))
				for i := uint64(0); i < cnt; i++ {
					v1Layers[i] = binary.BigEndian.Uint32(v1LayerList[4+i*4:])
				}
			}
		}
		if clOff > 0 && clOff+5 <= uint64(len(colr)) {
			v1ClipList = colr[clOff:]
		}
		if len(keptV1Bases) > 0 {
			hasV1Data = true
		}
	}
	if len(keptV0) == 0 && !hasV1Data {
		return nil, nil
	}
	if hasV1Data {
		visitedPalPaint := make(map[uint64]bool)
		var collectV1Pal func(absOff uint64, depth int)
		collectV1Pal = func(absOff uint64, depth int) {
			if absOff >= uint64(len(colr)) || depth > colrV1MaxDepth || visitedPalPaint[absOff] {
				return
			}
			visitedPalPaint[absOff] = true
			p := colr[absOff:]
			fmtID := p[0]
			if colrV1TransformPaintLen(fmtID) > 0 {
				if len(p) >= 4 {
					subOff := readUint24BE(p[1:4])
					if subOff > 0 && uint64(subOff) < uint64(len(p)) {
						collectV1Pal(absOff+uint64(subOff), depth+1)
					}
				}
				return
			}
			switch fmtID {
			case 1:
				if len(p) < 6 {
					return
				}
				num := int(p[1])
				first := binary.BigEndian.Uint32(p[2:6])
				for i := 0; i < num; i++ {
					idx := uint64(first) + uint64(i)
					if idx >= uint64(len(v1Layers)) {
						break
					}
					lo := uint64(v1Layers[idx])
					if lo < uint64(len(v1LayerList)) {
						collectV1Pal(v1LayerOff+lo, depth+1)
					}
				}
			case 2, 3:
				if len(p) >= 5 {
					recordPal(binary.BigEndian.Uint16(p[1:3]))
				}
			case 4, 5, 6, 7, 8, 9:
				if len(p) >= 4 {
					clOff := readUint24BE(p[1:4])
					if uint64(clOff)+3 <= uint64(len(p)) {
						cl := p[clOff:]
						nStops := int(binary.BigEndian.Uint16(cl[1:3]))
						sz := 6
						if fmtID == 5 || fmtID == 7 || fmtID == 9 {
							sz = 10
						}
						for i := 0; i < nStops && 3+(i+1)*sz <= len(cl); i++ {
							recordPal(binary.BigEndian.Uint16(cl[3+i*sz+2:]))
						}
					}
				}
			case 10:
				if len(p) >= 6 {
					subOff := readUint24BE(p[1:4])
					if subOff > 0 && uint64(subOff) < uint64(len(p)) {
						collectV1Pal(absOff+uint64(subOff), depth+1)
					}
				}
			case 32:
				if len(p) >= 8 {
					srcOff := readUint24BE(p[1:4])
					dstOff := readUint24BE(p[5:8])
					if srcOff > 0 && uint64(srcOff) < uint64(len(p)) {
						collectV1Pal(absOff+uint64(srcOff), depth+1)
					}
					if dstOff > 0 && uint64(dstOff) < uint64(len(p)) {
						collectV1Pal(absOff+uint64(dstOff), depth+1)
					}
				}
			}
		}
		for _, kb := range keptV1Bases {
			if uint64(kb.paintOff) < uint64(len(v1BaseList)) {
				collectV1Pal(v1BaseOff+uint64(kb.paintOff), 0)
			}
		}
	}
	usedPals := make([]uint16, 0, len(usedPalMap))
	for idx := range usedPalMap {
		usedPals = append(usedPals, idx)
	}
	if len(usedPals) == 0 {
		usedPals = []uint16{0}
	}
	slices.Sort(usedPals)
	oldPalToNew := make(map[uint16]uint16, len(usedPals))
	for ni, oi := range usedPals {
		oldPalToNew[oi] = uint16(ni)
	}
	remapPal := func(idx uint16) uint16 {
		if idx == 0xFFFF {
			return 0xFFFF
		}
		if ni, ok := oldPalToNew[idx]; ok {
			return ni
		}
		return 0xFFFF
	}
	newCPAL, cpalErr := subsetCPALTable(cpal, usedPals)
	if cpalErr != nil || len(newCPAL) == 0 {
		newCPAL = bytes.Clone(cpal)
		remapPal = func(idx uint16) uint16 { return idx }
	}
	totalV0Layers := 0
	for _, b := range keptV0 {
		totalV0Layers += len(b.layers)
	}
	if !hasV1Data {
		if len(keptV0) == 0 || len(keptV0) > 0xFFFF || totalV0Layers > 0xFFFF {
			return nil, nil
		}
		newBaseOff := 14
		newLayerOff := newBaseOff + len(keptV0)*6
		out := make([]byte, newLayerOff+totalV0Layers*4)
		binary.BigEndian.PutUint16(out[0:2], 0)
		binary.BigEndian.PutUint16(out[2:4], uint16(len(keptV0)))
		binary.BigEndian.PutUint32(out[4:8], uint32(newBaseOff))
		binary.BigEndian.PutUint32(out[8:12], uint32(newLayerOff))
		binary.BigEndian.PutUint16(out[12:14], uint16(totalV0Layers))
		layerIdx := 0
		for i, b := range keptV0 {
			bPos := newBaseOff + i*6
			binary.BigEndian.PutUint16(out[bPos:], b.newGID)
			binary.BigEndian.PutUint16(out[bPos+2:], uint16(layerIdx))
			binary.BigEndian.PutUint16(out[bPos+4:], uint16(len(b.layers)))
			for _, lr := range b.layers {
				lPos := newLayerOff + layerIdx*4
				binary.BigEndian.PutUint16(out[lPos:], lr.gid)
				binary.BigEndian.PutUint16(out[lPos+2:], remapPal(lr.paletteIndex))
				layerIdx++
			}
		}
		return out, newCPAL
	}
	sort.Slice(keptV1Bases, func(i, j int) bool { return keptV1Bases[i].newGID < keptV1Bases[j].newGID })
	var varCD *colrData
	if bakeVar && len(colr) >= 34 {
		var vim *deltaSetIndexMap
		var ivs *itemVariationStore
		vimOff := uint64(binary.BigEndian.Uint32(colr[26:30]))
		ivsOff := uint64(binary.BigEndian.Uint32(colr[30:34]))
		if vimOff > 0 && vimOff < uint64(len(colr)) {
			vim = parseDeltaSetIndexMap(colr[vimOff:])
		}
		if ivsOff > 0 && ivsOff < uint64(len(colr)) {
			ivs = parseItemVariationStore(colr[ivsOff:])
		}
		if ivs != nil {
			varCD = &colrData{v1VarIdxMap: vim, v1VarStore: ivs}
		}
	}
	rewriteColorLine := func(cl []byte, isVar bool) ([]byte, bool) {
		if len(cl) < 3 {
			return nil, false
		}
		nStops := int(binary.BigEndian.Uint16(cl[1:3]))
		sz := 6
		if isVar {
			sz = 10
		}
		need := 3 + nStops*sz
		if nStops <= 0 || need > len(cl) {
			return nil, false
		}
		if isVar && bakeVar {
			out := make([]byte, 3+nStops*6)
			out[0] = cl[0]
			binary.BigEndian.PutUint16(out[1:3], uint16(nStops))
			for i := 0; i < nStops; i++ {
				inOff := 3 + i*10
				outOff := 3 + i*6
				t := readF2Dot14(cl[inOff : inOff+2])
				pal := remapPal(binary.BigEndian.Uint16(cl[inOff+2 : inOff+4]))
				alpha := readF2Dot14(cl[inOff+4 : inOff+6])
				if len(varCoords) > 0 && varCD != nil {
					vb := binary.BigEndian.Uint32(cl[inOff+6 : inOff+10])
					if vb != 0xFFFFFFFF {
						t += varCD.varF2Dot14Delta(vb, varCoords)
						alpha += varCD.varF2Dot14Delta(vb+1, varCoords)
					}
				}
				if alpha < 0 {
					alpha = 0
				} else if alpha > 1 {
					alpha = 1
				}
				binary.BigEndian.PutUint16(out[outOff:], encodeCOLRF2Dot14(t))
				binary.BigEndian.PutUint16(out[outOff+2:], pal)
				binary.BigEndian.PutUint16(out[outOff+4:], encodeCOLRF2Dot14(alpha))
			}
			return out, true
		}
		out := bytes.Clone(cl[:need])
		for i := 0; i < nStops; i++ {
			off := 3 + i*sz + 2
			binary.BigEndian.PutUint16(out[off:], remapPal(binary.BigEndian.Uint16(out[off:])))
		}
		return out, true
	}
	type layerGroupRes struct {
		first uint32
		num   uint8
		ok    bool
	}
	bglPool := colrV1PaintPool{memo: make(map[uint64]int)}
	llPool := colrV1PaintPool{memo: make(map[uint64]int)}
	var newLayerNodeIDs []int
	layerGroupMemo := make(map[uint64]layerGroupRes)
	visiting := make(map[uint64]bool)
	hasCycle := false
	var encodePaint func(pool *colrV1PaintPool, absOff uint64, depth int) (int, bool)
	encodePaint = func(pool *colrV1PaintPool, absOff uint64, depth int) (int, bool) {
		if absOff >= uint64(len(colr)) {
			return -1, false
		}
		if visiting[absOff] {
			hasCycle = true
			return -1, false
		}
		if id, cached := pool.memo[absOff]; cached {
			if id < 0 {
				return -1, false
			}
			return id, true
		}
		if depth > colrV1MaxDepth {
			return -1, false
		}
		visiting[absOff] = true
		defer delete(visiting, absOff)
		p := colr[absOff:]
		fmtID := p[0]
		addNode := func(data []byte, patches []colrV1PaintPatch) (int, bool) {
			id := len(pool.nodes)
			pool.nodes = append(pool.nodes, colrV1PaintNode{data: data, patches: patches})
			pool.memo[absOff] = id
			return id, true
		}
		if tLen := colrV1TransformPaintLen(fmtID); tLen > 0 {
			if len(p) < tLen {
				pool.memo[absOff] = -1
				return -1, false
			}
			subOff := readUint24BE(p[1:4])
			if subOff == 0 || uint64(subOff) >= uint64(len(p)) {
				pool.memo[absOff] = -1
				return -1, false
			}
			subID, ok := encodePaint(pool, absOff+uint64(subOff), depth+1)
			if !ok {
				if hasCycle {
					pool.memo[absOff] = -1
				}
				return -1, false
			}
			if bakeVar && fmtID&1 == 1 {
				data, okBake := bakeCOLRV1TransformPaint(p, fmtID, varCD, varCoords)
				if !okBake {
					pool.memo[absOff] = -1
					return -1, false
				}
				return addNode(data, []colrV1PaintPatch{{pos: 1, childID: subID}})
			}
			if fmtID == 12 || fmtID == 13 {
				trOff := readUint24BE(p[4:7])
				trLen := 24
				if fmtID == 13 {
					trLen = 28
				}
				if uint64(trOff)+uint64(trLen) > uint64(len(p)) {
					pool.memo[absOff] = -1
					return -1, false
				}
				data := make([]byte, 7+trLen)
				data[0] = fmtID
				writeUint24BE(data[4:7], 7)
				copy(data[7:7+trLen], p[trOff:uint64(trOff)+uint64(trLen)])
				return addNode(data, []colrV1PaintPatch{{pos: 1, childID: subID}})
			}
			data := bytes.Clone(p[:tLen])
			return addNode(data, []colrV1PaintPatch{{pos: 1, childID: subID}})
		}
		switch fmtID {
		case 1:
			if len(p) < 6 {
				pool.memo[absOff] = -1
				return -1, false
			}
			if lg, ok := layerGroupMemo[absOff]; ok {
				if !lg.ok {
					pool.memo[absOff] = -1
					return -1, false
				}
				data := make([]byte, 6)
				data[0] = 1
				data[1] = lg.num
				binary.BigEndian.PutUint32(data[2:6], lg.first)
				return addNode(data, nil)
			}
			num := int(p[1])
			first := binary.BigEndian.Uint32(p[2:6])
			var subNodeIDs []int
			for i := 0; i < num; i++ {
				idx := uint64(first) + uint64(i)
				if idx >= uint64(len(v1Layers)) {
					break
				}
				lo := uint64(v1Layers[idx])
				if lo >= uint64(len(v1LayerList)) {
					continue
				}
				sid, ok := encodePaint(&llPool, v1LayerOff+lo, depth+1)
				if hasCycle {
					layerGroupMemo[absOff] = layerGroupRes{}
					pool.memo[absOff] = -1
					return -1, false
				}
				if ok {
					subNodeIDs = append(subNodeIDs, sid)
				}
			}
			if len(subNodeIDs) == 0 || len(subNodeIDs) > 255 {
				layerGroupMemo[absOff] = layerGroupRes{}
				pool.memo[absOff] = -1
				return -1, false
			}
			newFirst := uint32(len(newLayerNodeIDs))
			newLayerNodeIDs = append(newLayerNodeIDs, subNodeIDs...)
			lg := layerGroupRes{first: newFirst, num: byte(len(subNodeIDs)), ok: true}
			layerGroupMemo[absOff] = lg
			data := make([]byte, 6)
			data[0] = 1
			data[1] = lg.num
			binary.BigEndian.PutUint32(data[2:6], lg.first)
			return addNode(data, nil)
		case 2, 3:
			need := 5
			if fmtID == 3 {
				need = 9
			}
			if len(p) < need {
				pool.memo[absOff] = -1
				return -1, false
			}
			if fmtID == 3 && bakeVar {
				alpha := readF2Dot14(p[3:5])
				if len(varCoords) > 0 && varCD != nil {
					vb := binary.BigEndian.Uint32(p[5:9])
					if vb != 0xFFFFFFFF {
						alpha += varCD.varF2Dot14Delta(vb, varCoords)
					}
				}
				if alpha < 0 {
					alpha = 0
				} else if alpha > 1 {
					alpha = 1
				}
				data := make([]byte, 5)
				data[0] = 2
				binary.BigEndian.PutUint16(data[1:3], remapPal(binary.BigEndian.Uint16(p[1:3])))
				binary.BigEndian.PutUint16(data[3:5], encodeCOLRF2Dot14(alpha))
				return addNode(data, nil)
			}
			data := bytes.Clone(p[:need])
			binary.BigEndian.PutUint16(data[1:3], remapPal(binary.BigEndian.Uint16(data[1:3])))
			return addNode(data, nil)
		case 4, 5, 6, 7, 8, 9:
			need := 16
			if fmtID == 5 || fmtID == 7 {
				need = 20
			} else if fmtID == 8 {
				need = 12
			} else if fmtID == 9 {
				need = 16
			}
			if len(p) < need {
				pool.memo[absOff] = -1
				return -1, false
			}
			clOff := readUint24BE(p[1:4])
			if uint64(clOff) >= uint64(len(p)) {
				pool.memo[absOff] = -1
				return -1, false
			}
			isVarGrad := fmtID == 5 || fmtID == 7 || fmtID == 9
			clBytes, ok := rewriteColorLine(p[clOff:], isVarGrad)
			if !ok {
				pool.memo[absOff] = -1
				return -1, false
			}
			if isVarGrad && bakeVar {
				outNeed := need - 4
				data := make([]byte, outNeed+len(clBytes))
				data[0] = fmtID - 1
				writeUint24BE(data[1:4], uint32(outNeed))
				switch fmtID {
				case 5:
					var vals [6]float64
					for k := 0; k < 6; k++ {
						vals[k] = float64(int16(binary.BigEndian.Uint16(p[4+k*2:])))
					}
					if len(varCoords) > 0 && varCD != nil {
						vb := binary.BigEndian.Uint32(p[16:20])
						if vb != 0xFFFFFFFF {
							for k := uint32(0); k < 6; k++ {
								vals[k] += varCD.varDelta(vb+k, varCoords)
							}
						}
					}
					for k := 0; k < 6; k++ {
						binary.BigEndian.PutUint16(data[4+k*2:], encodeCOLRFWord(vals[k]))
					}
				case 7:
					x0 := float64(int16(binary.BigEndian.Uint16(p[4:6])))
					y0 := float64(int16(binary.BigEndian.Uint16(p[6:8])))
					r0 := float64(binary.BigEndian.Uint16(p[8:10]))
					x1 := float64(int16(binary.BigEndian.Uint16(p[10:12])))
					y1 := float64(int16(binary.BigEndian.Uint16(p[12:14])))
					r1 := float64(binary.BigEndian.Uint16(p[14:16]))
					if len(varCoords) > 0 && varCD != nil {
						vb := binary.BigEndian.Uint32(p[16:20])
						if vb != 0xFFFFFFFF {
							x0 += varCD.varDelta(vb, varCoords)
							y0 += varCD.varDelta(vb+1, varCoords)
							r0 += varCD.varDelta(vb+2, varCoords)
							x1 += varCD.varDelta(vb+3, varCoords)
							y1 += varCD.varDelta(vb+4, varCoords)
							r1 += varCD.varDelta(vb+5, varCoords)
						}
					}
					binary.BigEndian.PutUint16(data[4:6], encodeCOLRFWord(x0))
					binary.BigEndian.PutUint16(data[6:8], encodeCOLRFWord(y0))
					binary.BigEndian.PutUint16(data[8:10], encodeCOLRUFWord(r0))
					binary.BigEndian.PutUint16(data[10:12], encodeCOLRFWord(x1))
					binary.BigEndian.PutUint16(data[12:14], encodeCOLRFWord(y1))
					binary.BigEndian.PutUint16(data[14:16], encodeCOLRUFWord(r1))
				case 9:
					cx := float64(int16(binary.BigEndian.Uint16(p[4:6])))
					cy := float64(int16(binary.BigEndian.Uint16(p[6:8])))
					sa := readF2Dot14(p[8:10])
					ea := readF2Dot14(p[10:12])
					if len(varCoords) > 0 && varCD != nil {
						vb := binary.BigEndian.Uint32(p[12:16])
						if vb != 0xFFFFFFFF {
							cx += varCD.varDelta(vb, varCoords)
							cy += varCD.varDelta(vb+1, varCoords)
							sa += varCD.varF2Dot14Delta(vb+2, varCoords)
							ea += varCD.varF2Dot14Delta(vb+3, varCoords)
						}
					}
					binary.BigEndian.PutUint16(data[4:6], encodeCOLRFWord(cx))
					binary.BigEndian.PutUint16(data[6:8], encodeCOLRFWord(cy))
					binary.BigEndian.PutUint16(data[8:10], encodeCOLRF2Dot14(sa))
					binary.BigEndian.PutUint16(data[10:12], encodeCOLRF2Dot14(ea))
				}
				copy(data[outNeed:], clBytes)
				return addNode(data, nil)
			}
			data := make([]byte, need+len(clBytes))
			copy(data[:need], p[:need])
			writeUint24BE(data[1:4], uint32(need))
			copy(data[need:], clBytes)
			return addNode(data, nil)
		case 10:
			if len(p) < 6 {
				pool.memo[absOff] = -1
				return -1, false
			}
			subOff := readUint24BE(p[1:4])
			newGID, exists := oldToNew[binary.BigEndian.Uint16(p[4:6])]
			if !exists || subOff == 0 || uint64(subOff) >= uint64(len(p)) {
				pool.memo[absOff] = -1
				return -1, false
			}
			subID, ok := encodePaint(pool, absOff+uint64(subOff), depth+1)
			if !ok {
				if hasCycle {
					pool.memo[absOff] = -1
				}
				return -1, false
			}
			data := make([]byte, 6)
			data[0] = 10
			binary.BigEndian.PutUint16(data[4:6], newGID)
			return addNode(data, []colrV1PaintPatch{{pos: 1, childID: subID}})
		case 11:
			if len(p) < 3 {
				pool.memo[absOff] = -1
				return -1, false
			}
			newGID, exists := oldToNew[binary.BigEndian.Uint16(p[1:3])]
			if !exists {
				pool.memo[absOff] = -1
				return -1, false
			}
			data := make([]byte, 3)
			data[0] = 11
			binary.BigEndian.PutUint16(data[1:3], newGID)
			return addNode(data, nil)
		case 32:
			if len(p) < 8 {
				pool.memo[absOff] = -1
				return -1, false
			}
			srcOff := readUint24BE(p[1:4])
			dstOff := readUint24BE(p[5:8])
			if srcOff == 0 || uint64(srcOff) >= uint64(len(p)) || dstOff == 0 || uint64(dstOff) >= uint64(len(p)) {
				pool.memo[absOff] = -1
				return -1, false
			}
			srcID, okS := encodePaint(pool, absOff+uint64(srcOff), depth+1)
			if !okS {
				if hasCycle {
					pool.memo[absOff] = -1
				}
				return -1, false
			}
			dstID, okD := encodePaint(pool, absOff+uint64(dstOff), depth+1)
			if !okD {
				if hasCycle {
					pool.memo[absOff] = -1
				}
				return -1, false
			}
			data := make([]byte, 8)
			data[0] = 32
			data[4] = p[4]
			return addNode(data, []colrV1PaintPatch{{pos: 1, childID: srcID}, {pos: 5, childID: dstID}})
		}
		pool.memo[absOff] = -1
		return -1, false
	}
	type encodedV1Base struct {
		newGID uint16
		nodeID int
	}
	var encodedBases []encodedV1Base
	for _, kb := range keptV1Bases {
		if uint64(kb.paintOff) >= uint64(len(v1BaseList)) {
			continue
		}
		hasCycle = false
		if nid, ok := encodePaint(&bglPool, v1BaseOff+uint64(kb.paintOff), 0); ok && !hasCycle {
			encodedBases = append(encodedBases, encodedV1Base{newGID: kb.newGID, nodeID: nid})
		}
	}
	if len(encodedBases) == 0 {
		return nil, nil
	}
	bglHdrLen := 4 + len(encodedBases)*6
	bglBodyBytes, bglNodeOffs, okBGL := bglPool.serialize(bglHdrLen)
	if !okBGL {
		return nil, nil
	}
	bglHdr := make([]byte, bglHdrLen)
	binary.BigEndian.PutUint32(bglHdr[0:4], uint32(len(encodedBases)))
	for i, eb := range encodedBases {
		binary.BigEndian.PutUint16(bglHdr[4+i*6:], eb.newGID)
		binary.BigEndian.PutUint32(bglHdr[6+i*6:], bglNodeOffs[eb.nodeID])
	}
	newBGLBytes := append(bglHdr, bglBodyBytes...)
	var newLLBytes []byte
	if len(newLayerNodeIDs) > 0 {
		llHdrLen := 4 + len(newLayerNodeIDs)*4
		llBodyBytes, llNodeOffs, okLL := llPool.serialize(llHdrLen)
		if !okLL {
			return nil, nil
		}
		llHdr := make([]byte, llHdrLen)
		binary.BigEndian.PutUint32(llHdr[0:4], uint32(len(newLayerNodeIDs)))
		for i, nid := range newLayerNodeIDs {
			binary.BigEndian.PutUint32(llHdr[4+i*4:], llNodeOffs[nid])
		}
		newLLBytes = append(llHdr, llBodyBytes...)
	}
	var newClipBytes []byte
	if len(v1ClipList) >= 5 && v1ClipList[0] == 1 {
		cnt := uint64(binary.BigEndian.Uint32(v1ClipList[1:5]))
		if cnt > 0 && 5+cnt*7 <= uint64(len(v1ClipList)) && len(oldToNew) > 0 {
			oldList := make([]uint16, 0, len(oldToNew))
			for og := range oldToNew {
				oldList = append(oldList, og)
			}
			slices.Sort(oldList)
			nextFree := make([]int, len(oldList)+1)
			for i := range nextFree {
				nextFree[i] = i
			}
			findNext := func(i int) int {
				for nextFree[i] != i {
					nextFree[i] = nextFree[nextFree[i]]
					i = nextFree[i]
				}
				return i
			}
			type clipItem struct {
				newGID uint16
				box    []byte
			}
			var items []clipItem
			boxCache := make(map[uint64][]byte)
			assigned := 0
			for i := uint64(0); i < cnt && assigned < len(oldList); i++ {
				p := 5 + i*7
				stG := binary.BigEndian.Uint16(v1ClipList[p:])
				edG := binary.BigEndian.Uint16(v1ClipList[p+2:])
				if stG > edG {
					continue
				}
				idx := findNext(sort.Search(len(oldList), func(k int) bool { return oldList[k] >= stG }))
				if idx >= len(oldList) || oldList[idx] > edG {
					continue
				}
				boxOff := uint64(readUint24BE(v1ClipList[p+4 : p+7]))
				boxRaw, cached := boxCache[boxOff]
				if !cached {
					if boxOff+9 > uint64(len(v1ClipList)) {
						boxCache[boxOff] = nil
						continue
					}
					boxFmt := v1ClipList[boxOff]
					boxLen := uint64(9)
					if boxFmt == 2 {
						boxLen = 13
					} else if boxFmt != 1 {
						boxCache[boxOff] = nil
						continue
					}
					if boxOff+boxLen > uint64(len(v1ClipList)) {
						boxCache[boxOff] = nil
						continue
					}
					raw := v1ClipList[boxOff : boxOff+boxLen]
					if boxFmt == 2 && bakeVar {
						xMin := float64(int16(binary.BigEndian.Uint16(raw[1:3])))
						yMin := float64(int16(binary.BigEndian.Uint16(raw[3:5])))
						xMax := float64(int16(binary.BigEndian.Uint16(raw[5:7])))
						yMax := float64(int16(binary.BigEndian.Uint16(raw[7:9])))
						if len(varCoords) > 0 && varCD != nil {
							vb := binary.BigEndian.Uint32(raw[9:13])
							if vb != 0xFFFFFFFF {
								xMin += varCD.varDelta(vb, varCoords)
								yMin += varCD.varDelta(vb+1, varCoords)
								xMax += varCD.varDelta(vb+2, varCoords)
								yMax += varCD.varDelta(vb+3, varCoords)
							}
						}
						baked := make([]byte, 9)
						baked[0] = 1
						binary.BigEndian.PutUint16(baked[1:3], encodeCOLRFWord(xMin))
						binary.BigEndian.PutUint16(baked[3:5], encodeCOLRFWord(yMin))
						binary.BigEndian.PutUint16(baked[5:7], encodeCOLRFWord(xMax))
						binary.BigEndian.PutUint16(baked[7:9], encodeCOLRFWord(yMax))
						raw = baked
					}
					boxRaw = raw
					boxCache[boxOff] = boxRaw
				}
				if len(boxRaw) == 0 {
					continue
				}
				for idx < len(oldList) && oldList[idx] <= edG {
					items = append(items, clipItem{newGID: oldToNew[oldList[idx]], box: boxRaw})
					nextFree[idx] = findNext(idx + 1)
					assigned++
					idx = findNext(idx)
				}
			}
			if len(items) > 0 {
				sort.Slice(items, func(i, j int) bool { return items[i].newGID < items[j].newGID })
				type clipRange struct {
					start uint16
					end   uint16
					box   []byte
				}
				var ranges []clipRange
				for _, it := range items {
					if n := len(ranges); n > 0 && ranges[n-1].end < 0xFFFF && ranges[n-1].end+1 == it.newGID && bytes.Equal(ranges[n-1].box, it.box) {
						ranges[n-1].end = it.newGID
					} else {
						ranges = append(ranges, clipRange{start: it.newGID, end: it.newGID, box: it.box})
					}
				}
				clHdrLen := 5 + len(ranges)*7
				clHdr := make([]byte, clHdrLen)
				clHdr[0] = 1
				binary.BigEndian.PutUint32(clHdr[1:5], uint32(len(ranges)))
				var clBody bytes.Buffer
				boxDedupe := make(map[string]uint32)
				okCL := true
				for i, rg := range ranges {
					key := string(rg.box)
					off, exists := boxDedupe[key]
					if !exists {
						cur := clHdrLen + clBody.Len()
						if cur > 0xFFFFFF {
							okCL = false
							break
						}
						off = uint32(cur)
						boxDedupe[key] = off
						clBody.Write(rg.box)
					}
					p := 5 + i*7
					binary.BigEndian.PutUint16(clHdr[p:], rg.start)
					binary.BigEndian.PutUint16(clHdr[p+2:], rg.end)
					writeUint24BE(clHdr[p+4:p+7], off)
				}
				if okCL {
					newClipBytes = append(clHdr, clBody.Bytes()...)
				}
			}
		}
	}
	var varIdxMapBytes, varStoreBytes []byte
	if !bakeVar && len(colr) >= 34 {
		vimOff := uint64(binary.BigEndian.Uint32(colr[26:30]))
		ivsOff := uint64(binary.BigEndian.Uint32(colr[30:34]))
		if vimOff > 0 && vimOff < uint64(len(colr)) {
			if m := parseDeltaSetIndexMap(colr[vimOff:]); m != nil {
				hdrSz := 4
				if colr[vimOff] == 1 {
					hdrSz = 6
				}
				tot := uint64(hdrSz) + uint64(m.mapCount)*uint64(m.entryBytes)
				if vimOff+tot <= uint64(len(colr)) {
					varIdxMapBytes = bytes.Clone(colr[vimOff : vimOff+tot])
				}
			}
		}
		if ivsOff > 0 && ivsOff < uint64(len(colr)) {
			if parseItemVariationStore(colr[ivsOff:]) != nil {
				varStoreBytes = extractItemVariationStoreSlice(colr[ivsOff:])
			}
		}
	}
	hdrLen := 34
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint16(hdr[0:2], 1)
	var body bytes.Buffer
	if len(keptV0) > 0 && len(keptV0) <= 0xFFFF && totalV0Layers <= 0xFFFF {
		bOff := uint32(hdrLen + body.Len())
		binary.BigEndian.PutUint16(hdr[2:4], uint16(len(keptV0)))
		binary.BigEndian.PutUint32(hdr[4:8], bOff)
		var v0LayerBuf bytes.Buffer
		var tmp [6]byte
		layerIdx := 0
		for _, b := range keptV0 {
			binary.BigEndian.PutUint16(tmp[0:2], b.newGID)
			binary.BigEndian.PutUint16(tmp[2:4], uint16(layerIdx))
			binary.BigEndian.PutUint16(tmp[4:6], uint16(len(b.layers)))
			body.Write(tmp[:])
			for _, lr := range b.layers {
				binary.BigEndian.PutUint16(tmp[0:2], lr.gid)
				binary.BigEndian.PutUint16(tmp[2:4], remapPal(lr.paletteIndex))
				v0LayerBuf.Write(tmp[:4])
				layerIdx++
			}
		}
		lOff := uint32(hdrLen + body.Len())
		binary.BigEndian.PutUint32(hdr[8:12], lOff)
		binary.BigEndian.PutUint16(hdr[12:14], uint16(totalV0Layers))
		body.Write(v0LayerBuf.Bytes())
	}
	binary.BigEndian.PutUint32(hdr[14:18], uint32(hdrLen+body.Len()))
	body.Write(newBGLBytes)
	if len(newLLBytes) > 0 {
		binary.BigEndian.PutUint32(hdr[18:22], uint32(hdrLen+body.Len()))
		body.Write(newLLBytes)
	}
	if len(newClipBytes) > 0 {
		binary.BigEndian.PutUint32(hdr[22:26], uint32(hdrLen+body.Len()))
		body.Write(newClipBytes)
	}
	if len(varIdxMapBytes) > 0 {
		binary.BigEndian.PutUint32(hdr[26:30], uint32(hdrLen+body.Len()))
		body.Write(varIdxMapBytes)
	}
	if len(varStoreBytes) > 0 {
		binary.BigEndian.PutUint32(hdr[30:34], uint32(hdrLen+body.Len()))
		body.Write(varStoreBytes)
	}
	return append(hdr, body.Bytes()...), newCPAL
}

// isSVGIdentByte 判断字节是否属于SVG/CSS ID标识符续字符
// 入参: b 待检测字节
// 返回: bool 是否为标识符字符
func isSVGIdentByte(b byte) bool {
	return (b >= 'a' && b <= 'z') || (b >= 'A' && b <= 'Z') || (b >= '0' && b <= '9') || b == '_' || b == '-' || b == '.' || b >= 0x80
}

// rewriteSVGGlyphIDs 单遍词法扫描重映射SVG文档中glyph<oldGID>标识与url(#glyphN)等引用并消除未保留旧ID冲突
// 入参: raw 原始SVG字节切片, pairs 需重映射的(oldGID,newGID)配对列表
// 返回: []byte 更新字形ID后的SVG字节切片
func rewriteSVGGlyphIDs(raw []byte, pairs [][2]uint16) []byte {
	need := false
	for _, p := range pairs {
		if p[0] != p[1] {
			need = true
			break
		}
	}
	if !need {
		return bytes.Clone(raw)
	}
	remap := make(map[uint16]uint16, len(pairs))
	usedNew := make(map[uint16]bool, len(pairs))
	for _, p := range pairs {
		remap[p[0]] = p[1]
		usedNew[p[1]] = true
	}
	s := string(raw)
	unusedPrefix := "__ooxgo_old_glyph"
	for suffix := 0; strings.Contains(s, unusedPrefix); suffix++ {
		unusedPrefix = "__ooxgo_old_glyph_" + strconv.Itoa(suffix) + "_"
	}
	resolveGlyphID := func(numStr string) (string, bool) {
		v, err := strconv.ParseUint(numStr, 10, 32)
		if err != nil || v > 0xFFFF {
			return "", false
		}
		gid := uint16(v)
		if ng, ok := remap[gid]; ok {
			if ng == gid {
				return "", false
			}
			return "glyph" + strconv.Itoa(int(ng)), true
		}
		if usedNew[gid] {
			return unusedPrefix + numStr, true
		}
		return "", false
	}
	var out strings.Builder
	out.Grow(len(s) + 64)
	n := len(s)
	for i := 0; i < n; {
		if s[i] == '#' && i+6 < n && s[i+1:i+6] == "glyph" && s[i+6] >= '0' && s[i+6] <= '9' {
			j := i + 6
			for j < n && s[j] >= '0' && s[j] <= '9' {
				j++
			}
			if j == n || !isSVGIdentByte(s[j]) {
				if repl, changed := resolveGlyphID(s[i+6 : j]); changed {
					out.WriteByte('#')
					out.WriteString(repl)
					i = j
					continue
				}
			}
		}
		if s[i] == 'i' && i+1 < n && s[i+1] == 'd' && (i == 0 || !isSVGIdentByte(s[i-1])) {
			k := i + 2
			for k < n && (s[k] == ' ' || s[k] == '\t' || s[k] == '\r' || s[k] == '\n') {
				k++
			}
			if k < n && s[k] == '=' {
				k++
				for k < n && (s[k] == ' ' || s[k] == '\t' || s[k] == '\r' || s[k] == '\n') {
					k++
				}
				if k < n && (s[k] == '"' || s[k] == '\'') {
					quote := s[k]
					valStart := k + 1
					if valStart+5 < n && s[valStart:valStart+5] == "glyph" && s[valStart+5] >= '0' && s[valStart+5] <= '9' {
						j := valStart + 5
						for j < n && s[j] >= '0' && s[j] <= '9' {
							j++
						}
						if j < n && s[j] == quote {
							if repl, changed := resolveGlyphID(s[valStart+5 : j]); changed {
								out.WriteString(s[i:valStart])
								out.WriteString(repl)
								out.WriteByte(quote)
								i = j + 1
								continue
							}
						}
					}
				}
			}
		}
		out.WriteByte(s[i])
		i++
	}
	return []byte(out.String())
}

// svgUseTargetID 提取SVG use元素href或XLink href属性指向的本地片段ID
// 入参: n XML节点指针
// 返回: string 目标元素ID，非本地片段引用返回空串
func svgUseTargetID(n *svgXMLNode) string {
	if n == nil || n.isText || n.name.Local != "use" {
		return ""
	}
	for _, a := range n.attrs {
		if a.Name.Local == "href" && (a.Name.Space == "" || a.Name.Space == svgXLinkNSURI || a.Name.Space == "xlink") {
			val := strings.TrimSpace(a.Value)
			if strings.HasPrefix(val, "#") && len(val) > 1 {
				return val[1:]
			}
		}
	}
	return ""
}

// svgSubtreeContainsAnyID 判断XML子树中是否包含目标集合内的任一元素ID
// 入参: n XML节点指针, targetIDs 目标元素ID集合
// 返回: bool 是否命中目标集合
func svgSubtreeContainsAnyID(n *svgXMLNode, targetIDs map[string]bool) bool {
	return svgSubtreeContainsAnyIDDepth(n, targetIDs, 0)
}

// svgSubtreeContainsAnyIDDepth 按安全嵌套深度判断XML子树中是否包含目标集合内的任一元素ID
// 入参: n XML节点指针, targetIDs 目标元素ID集合, depth 当前递归深度
// 返回: bool 是否命中目标集合
func svgSubtreeContainsAnyIDDepth(n *svgXMLNode, targetIDs map[string]bool, depth int) bool {
	if n == nil || n.isText || depth >= svgMaxXMLDepth {
		return false
	}
	if id, ok := svgNodeAttr(n, "id"); ok && targetIDs[id] {
		return true
	}
	for _, ch := range n.children {
		if svgSubtreeContainsAnyIDDepth(ch, targetIDs, depth+1) {
			return true
		}
	}
	return false
}

// svgFilterTargetSetSubtree 剪枝XML子树仅保留到达目标ID集合内节点（或直接引用它们的use节点）所需的祖先链与完整子树
// 入参: n XML节点指针, targetIDs 目标元素ID集合
// 返回: *svgXMLNode 剪枝后的节点子树，未命中返回nil
func svgFilterTargetSetSubtree(n *svgXMLNode, targetIDs map[string]bool) *svgXMLNode {
	return svgFilterTargetSetSubtreeDepth(n, targetIDs, 0)
}

// svgFilterTargetSetSubtreeDepth 按安全嵌套深度剪枝XML子树
// 入参: n XML节点指针, targetIDs 目标元素ID集合, depth 当前递归深度
// 返回: *svgXMLNode 剪枝后的节点子树，未命中或超深返回nil
func svgFilterTargetSetSubtreeDepth(n *svgXMLNode, targetIDs map[string]bool, depth int) *svgXMLNode {
	if n == nil || n.isText || depth >= svgMaxXMLDepth {
		return nil
	}
	if id, ok := svgNodeAttr(n, "id"); ok && targetIDs[id] {
		return n
	}
	if ref := svgUseTargetID(n); ref != "" && targetIDs[ref] {
		return n
	}
	var kept []*svgXMLNode
	for _, ch := range n.children {
		if ch.isText {
			continue
		}
		if sub := svgFilterTargetSetSubtreeDepth(ch, targetIDs, depth+1); sub != nil {
			kept = append(kept, sub)
		}
	}
	if len(kept) == 0 {
		return nil
	}
	return &svgXMLNode{name: n.name, attrs: n.attrs, children: kept, scope: n.scope}
}

// svgCollectAllIDs 递归收集XML子树中已定义的全部元素id属性值
// 入参: n XML节点指针, ids 目标ID集合（就地写入）
func svgCollectAllIDs(n *svgXMLNode, ids map[string]bool) {
	svgCollectAllIDsDepth(n, ids, 0)
}

// svgCollectAllIDsDepth 按安全嵌套深度递归收集XML子树中已定义的全部元素id属性值
// 入参: n XML节点指针, ids 目标ID集合（就地写入）, depth 当前递归深度
func svgCollectAllIDsDepth(n *svgXMLNode, ids map[string]bool, depth int) {
	if n == nil || n.isText || depth >= svgMaxXMLDepth {
		return
	}
	if id, ok := svgNodeAttr(n, "id"); ok && id != "" {
		ids[id] = true
	}
	for _, ch := range n.children {
		svgCollectAllIDsDepth(ch, ids, depth+1)
	}
}

// svgScanURLFragmentRefs 按ASCII大小写不敏感规则扫描CSS/SVG文本中的url(#id)本地片段引用
// 入参: s 待扫描的属性值或style样式文本, refs 目标引用ID集合（就地写入）
func svgScanURLFragmentRefs(s string, refs map[string]bool) {
	for i := 0; i+4 <= len(s); {
		if (s[i]|0x20) == 'u' && (s[i+1]|0x20) == 'r' && (s[i+2]|0x20) == 'l' && s[i+3] == '(' && (i == 0 || !isSVGIdentByte(s[i-1])) {
			p := i + 4
			for p < len(s) && (s[p] == ' ' || s[p] == '\t' || s[p] == '\r' || s[p] == '\n') {
				p++
			}
			if p < len(s) && (s[p] == '"' || s[p] == '\'') {
				p++
				for p < len(s) && (s[p] == ' ' || s[p] == '\t' || s[p] == '\r' || s[p] == '\n') {
					p++
				}
			}
			if p < len(s) && s[p] == '#' {
				start := p + 1
				end := start
				for end < len(s) && isSVGIdentByte(s[end]) {
					end++
				}
				if end > start {
					refs[s[start:end]] = true
				}
				i = end
				continue
			}
			i = p
			continue
		}
		i++
	}
}

// svgCollectFragmentRefs 递归收集XML子树属性与style文本中通过href="#id"或url(#id)引用的本地片段ID
// 入参: n XML节点指针, refs 目标引用ID集合（就地写入）
func svgCollectFragmentRefs(n *svgXMLNode, refs map[string]bool) {
	svgCollectFragmentRefsDepth(n, refs, 0)
}

// svgCollectFragmentRefsDepth 按安全嵌套深度递归收集XML子树属性与style文本中的本地片段ID引用
// 入参: n XML节点指针, refs 目标引用ID集合（就地写入）, depth 当前递归深度
func svgCollectFragmentRefsDepth(n *svgXMLNode, refs map[string]bool, depth int) {
	if n == nil || n.isText || depth >= svgMaxXMLDepth {
		return
	}
	for _, a := range n.attrs {
		val := strings.TrimSpace(a.Value)
		if a.Name.Local == "href" && (a.Name.Space == "" || a.Name.Space == svgXLinkNSURI || a.Name.Space == "xlink") && strings.HasPrefix(val, "#") && len(val) > 1 {
			refs[val[1:]] = true
			continue
		}
		svgScanURLFragmentRefs(a.Value, refs)
	}
	if n.name.Local == "style" {
		for _, ch := range n.children {
			if ch.isText {
				svgScanURLFragmentRefs(ch.text, refs)
			}
		}
	}
	for _, ch := range n.children {
		if !ch.isText {
			svgCollectFragmentRefsDepth(ch, refs, depth+1)
		}
	}
}

// svgFindNodesByIDs 在XML子树中收集id命中指定集合的元素节点用于迁移至defs保留引用
// 入参: n XML节点指针, want 待提取的元素ID集合, out 提取出的节点切片指针
func svgFindNodesByIDs(n *svgXMLNode, want map[string]bool, out *[]*svgXMLNode) {
	svgFindNodesByIDsDepth(n, want, out, 0)
}

// svgFindNodesByIDsDepth 按安全嵌套深度在XML子树中收集id命中指定集合的元素节点
// 入参: n XML节点指针, want 待提取的元素ID集合, out 提取出的节点切片指针, depth 当前递归深度
func svgFindNodesByIDsDepth(n *svgXMLNode, want map[string]bool, out *[]*svgXMLNode, depth int) {
	if n == nil || n.isText || len(want) == 0 || depth >= svgMaxXMLDepth {
		return
	}
	if id, ok := svgNodeAttr(n, "id"); ok && want[id] {
		*out = append(*out, n)
		delete(want, id)
		return
	}
	for _, ch := range n.children {
		svgFindNodesByIDsDepth(ch, want, out, depth+1)
	}
}

// pruneSVGDocumentForGIDs 剪枝多字形SVG文档中未保留的兄弟字形子树，同时保留defs、顶层与嵌套style及被引用依赖元素
// 入参: raw ID已重映射的SVG文档字节切片, targetIDs 本记录保留的glyph<newGID>标识集合
// 返回: []byte 剪枝后的干净SVG文档字节切片
func pruneSVGDocumentForGIDs(raw []byte, targetIDs map[string]bool) []byte {
	if len(targetIDs) == 0 {
		return raw
	}
	root, tooDeep, err := parseSVGXMLTree(raw)
	if tooDeep || err != nil {
		return nil
	}
	if root == nil || root.name.Local != "svg" || !svgSubtreeContainsAnyID(root, targetIDs) {
		return raw
	}
	var defsNodes []*svgXMLNode
	var bodyNodes []*svgXMLNode
	var origBodyNodes []*svgXMLNode
	defsHasTarget := false
	for _, ch := range root.children {
		if ch.isText {
			continue
		}
		if ch.name.Local == "defs" || ch.name.Local == "style" {
			defsNodes = append(defsNodes, ch)
			if svgSubtreeContainsAnyID(ch, targetIDs) {
				defsHasTarget = true
			}
			continue
		}
		origBodyNodes = append(origBodyNodes, ch)
		if kept := svgFilterTargetSetSubtree(ch, targetIDs); kept != nil {
			bodyNodes = append(bodyNodes, kept)
		}
	}
	if len(bodyNodes) == 0 && defsHasTarget && len(targetIDs) == 1 {
		for onlyID := range targetIDs {
			bodyNodes = append(bodyNodes, &svgXMLNode{
				name:  xml.Name{Space: root.name.Space, Local: "use"},
				attrs: []xml.Attr{{Name: xml.Name{Local: "href"}, Value: "#" + onlyID}},
			})
		}
	}
	if len(bodyNodes) == 0 && !defsHasTarget {
		return raw
	}
	keptNodes := make(map[*svgXMLNode]bool)
	for _, dn := range defsNodes {
		svgMarkSubtreeNodes(dn, keptNodes)
	}
	for _, bn := range bodyNodes {
		svgMarkSubtreeNodes(bn, keptNodes)
	}
	for _, ob := range origBodyNodes {
		svgCollectDetachedStyles(ob, keptNodes, &defsNodes)
	}
	definedIDs := make(map[string]bool)
	for _, dn := range defsNodes {
		svgCollectAllIDs(dn, definedIDs)
	}
	for _, bn := range bodyNodes {
		svgCollectAllIDs(bn, definedIDs)
	}
	refs := make(map[string]bool)
	for _, dn := range defsNodes {
		svgCollectFragmentRefs(dn, refs)
	}
	for _, bn := range bodyNodes {
		svgCollectFragmentRefs(bn, refs)
	}
	var extraDefs []*svgXMLNode
	for len(refs) > 0 {
		missing := make(map[string]bool)
		for refID := range refs {
			if !definedIDs[refID] {
				missing[refID] = true
			}
		}
		if len(missing) == 0 {
			break
		}
		var found []*svgXMLNode
		for _, ob := range origBodyNodes {
			svgFindNodesByIDs(ob, missing, &found)
		}
		if len(found) == 0 {
			break
		}
		nextRefs := make(map[string]bool)
		for _, fn := range found {
			extraDefs = append(extraDefs, fn)
			svgCollectAllIDs(fn, definedIDs)
			svgCollectFragmentRefs(fn, nextRefs)
		}
		refs = nextRefs
	}
	children := make([]*svgXMLNode, 0, len(defsNodes)+len(bodyNodes)+1)
	children = append(children, defsNodes...)
	if len(extraDefs) > 0 {
		children = append(children, &svgXMLNode{
			name:     xml.Name{Space: root.name.Space, Local: "defs"},
			children: extraDefs,
		})
	}
	children = append(children, bodyNodes...)
	prunedRoot := &svgXMLNode{
		name:     root.name,
		attrs:    root.attrs,
		children: children,
		scope:    root.scope,
	}
	var buf bytes.Buffer
	writeSVGXMLNode(&buf, prunedRoot)
	return buf.Bytes()
}

// subsetSVGTable 按保留GID区间筛选、重映射ID并剪枝未保留兄弟字形子树的OpenType SVG彩色字形文档表
// 入参: svgTbl 原SVG表原始字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射, maxSVGGzipBytes 单个gzip SVG解压字节上限（0按表预算动态计算，负值不限）
// 返回: []byte 裁剪重映射后的SVG表字节切片，无有效记录返回nil
func subsetSVGTable(svgTbl []byte, oldGIDs []uint16, oldToNew map[uint16]uint16, maxSVGGzipBytes int64) []byte {
	docs := parseSVGTable(svgTbl)
	if len(docs) == 0 {
		return nil
	}
	type svgOutRec struct {
		startGID uint16
		endGID   uint16
		data     []byte
	}
	type svgGroup struct {
		startGID uint16
		endGID   uint16
		pairs    [][2]uint16
	}
	svgBudget := subsetTableByteBudget(len(svgTbl))
	if maxSVGGzipBytes < 0 {
		svgBudget = min(subsetMaxTableBytes, uint64(math.MaxInt))
	} else if uint64(maxSVGGzipBytes) > svgBudget {
		svgBudget = min(uint64(maxSVGGzipBytes), min(subsetMaxTableBytes, uint64(math.MaxInt)))
	}
	svgGzipLimit := maxSVGGzipBytes
	if svgGzipLimit == 0 {
		svgGzipLimit = int64(min(svgBudget, uint64(math.MaxInt64)))
	}
	var keptBytes uint64
	var kept []svgOutRec
	for _, rec := range docs {
		var pairs [][2]uint16
		for _, og := range oldGIDs {
			if og >= rec.startGID && og <= rec.endGID {
				pairs = append(pairs, [2]uint16{og, oldToNew[og]})
			}
		}
		if len(pairs) == 0 {
			continue
		}
		sort.Slice(pairs, func(i, j int) bool { return pairs[i][1] < pairs[j][1] })
		var groups []svgGroup
		for sIdx := 0; sIdx < len(pairs); {
			eIdx := sIdx
			for eIdx+1 < len(pairs) && pairs[eIdx+1][1] == pairs[eIdx][1]+1 {
				eIdx++
			}
			groups = append(groups, svgGroup{
				startGID: pairs[sIdx][1],
				endGID:   pairs[eIdx][1],
				pairs:    pairs[sIdx : eIdx+1],
			})
			sIdx = eIdx + 1
		}
		fullSame := len(groups) == 1 && len(pairs) == int(rec.endGID-rec.startGID)+1
		if fullSame {
			for _, p := range pairs {
				if p[0] != p[1] {
					fullSame = false
					break
				}
			}
		}
		if fullSame {
			if len(kept) >= 0xFFFF {
				return nil
			}
			addLen := uint64(len(rec.data))
			if addLen > svgBudget || keptBytes > svgBudget-addLen {
				return nil
			}
			keptBytes += addLen
			kept = append(kept, svgOutRec{
				startGID: groups[0].startGID,
				endGID:   groups[0].endGID,
				data:     bytes.Clone(rec.data),
			})
			continue
		}
		if len(kept)+len(groups) > 0xFFFF {
			return nil
		}
		plain, err := decodeMaybeGzipSVGWithLimit(rec.data, svgGzipLimit)
		if err != nil {
			continue
		}
		for _, grp := range groups {
			rewritten := rewriteSVGGlyphIDs(plain, grp.pairs)
			targetIDs := make(map[string]bool, len(grp.pairs))
			for _, p := range grp.pairs {
				targetIDs["glyph"+strconv.Itoa(int(p[1]))] = true
			}
			docData := pruneSVGDocumentForGIDs(rewritten, targetIDs)
			if len(docData) == 0 {
				continue
			}
			if len(kept) >= 0xFFFF {
				return nil
			}
			addLen := uint64(len(docData))
			if addLen > svgBudget || keptBytes > svgBudget-addLen {
				return nil
			}
			keptBytes += addLen
			kept = append(kept, svgOutRec{
				startGID: grp.startGID,
				endGID:   grp.endGID,
				data:     docData,
			})
		}
	}
	if len(kept) == 0 || len(kept) > 0xFFFF {
		return nil
	}
	sort.Slice(kept, func(i, j int) bool { return kept[i].startGID < kept[j].startGID })
	listHdrLen := 2 + len(kept)*12
	listHdr := make([]byte, listHdrLen)
	binary.BigEndian.PutUint16(listHdr[0:2], uint16(len(kept)))
	var docBody bytes.Buffer
	docOffs := make(map[string]uint32)
	for i, kr := range kept {
		key := string(kr.data)
		off, exists := docOffs[key]
		if !exists {
			curOff := uint64(listHdrLen) + uint64(docBody.Len())
			if curOff > 0xFFFFFFFF || uint64(len(kr.data)) > 0xFFFFFFFF || curOff+uint64(len(kr.data)) > 0xFFFFFFFF {
				return nil
			}
			if curOff+uint64(len(kr.data)) > svgBudget {
				return nil
			}
			off = uint32(curOff)
			docOffs[key] = off
			docBody.Write(kr.data)
		}
		pos := 2 + i*12
		binary.BigEndian.PutUint16(listHdr[pos:], kr.startGID)
		binary.BigEndian.PutUint16(listHdr[pos+2:], kr.endGID)
		binary.BigEndian.PutUint32(listHdr[pos+4:], off)
		binary.BigEndian.PutUint32(listHdr[pos+8:], uint32(len(kr.data)))
	}
	totalOut64 := uint64(10) + uint64(len(listHdr)) + uint64(docBody.Len())
	if totalOut64 > svgBudget || totalOut64 > 0xFFFFFFFF || totalOut64 > uint64(math.MaxInt) {
		return nil
	}
	out := make([]byte, int(totalOut64))
	binary.BigEndian.PutUint16(out[0:2], 0)
	binary.BigEndian.PutUint32(out[2:6], 10)
	binary.BigEndian.PutUint32(out[6:10], 0)
	copy(out[10:], listHdr)
	copy(out[10+len(listHdr):], docBody.Bytes())
	return out
}

// subsetSBIXTable 按保留GID裁剪Apple sbix彩色位图表各字号档位并重映射dupe引用
// 入参: sbix 原sbix表原始字节切片, origNumGlyphs 源字体总字形数, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪重映射后的sbix表字节切片，无有效位图返回nil
func subsetSBIXTable(sbix []byte, origNumGlyphs int, oldGIDs []uint16, oldToNew map[uint16]uint16) []byte {
	strikes := parseSBIXTable(sbix, origNumGlyphs)
	if len(strikes) == 0 || len(oldGIDs) == 0 {
		return nil
	}
	sbixBudget := subsetTableByteBudget(len(sbix))
	var totalOutBytes uint64
	newNum := len(oldGIDs)
	var builtStrikes [][]byte
	for _, st := range strikes {
		ppi := uint16(72)
		if len(st.raw) >= 4 {
			ppi = binary.BigEndian.Uint16(st.raw[2:4])
		}
		hdrLen64 := uint64(4) + uint64(newNum+1)*4
		if hdrLen64 > sbixBudget || hdrLen64 > 0xFFFFFFFF || totalOutBytes > sbixBudget-hdrLen64 {
			return nil
		}
		hdrLen := int(hdrLen64)
		sHdr := make([]byte, hdrLen)
		binary.BigEndian.PutUint16(sHdr[0:2], uint16(st.ppem))
		binary.BigEndian.PutUint16(sHdr[2:4], ppi)
		var sBody bytes.Buffer
		hasAny := false
		for newIdx, oldG := range oldGIDs {
			curOff64 := hdrLen64 + uint64(sBody.Len())
			if curOff64 > 0xFFFFFFFF {
				return nil
			}
			binary.BigEndian.PutUint32(sHdr[4+newIdx*4:], uint32(curOff64))
			if int(oldG) >= st.numGlyphs {
				continue
			}
			off := uint64(binary.BigEndian.Uint32(st.raw[4+int(oldG)*4:]))
			next := uint64(binary.BigEndian.Uint32(st.raw[4+(int(oldG)+1)*4:]))
			if next <= off || next-off <= 8 || next > uint64(len(st.raw)) {
				continue
			}
			recLen := next - off
			if recLen > sbixBudget || curOff64 > 0xFFFFFFFF-recLen || totalOutBytes+hdrLen64+uint64(sBody.Len()) > sbixBudget-recLen {
				return nil
			}
			rec := bytes.Clone(st.raw[off:next])
			if strings.EqualFold(strings.TrimSpace(string(rec[4:8])), "dupe") && len(rec) >= 10 {
				oldRef := binary.BigEndian.Uint16(rec[8:10])
				if newRef, ok := oldToNew[oldRef]; ok {
					binary.BigEndian.PutUint16(rec[8:10], newRef)
				} else {
					continue
				}
			}
			sBody.Write(rec)
			hasAny = true
		}
		endOff64 := hdrLen64 + uint64(sBody.Len())
		if endOff64 > 0xFFFFFFFF {
			return nil
		}
		binary.BigEndian.PutUint32(sHdr[4+newNum*4:], uint32(endOff64))
		if hasAny {
			if endOff64 > sbixBudget || totalOutBytes > sbixBudget-endOff64 {
				return nil
			}
			totalOutBytes += endOff64
			builtStrikes = append(builtStrikes, append(sHdr, sBody.Bytes()...))
		}
	}
	if len(builtStrikes) == 0 {
		return nil
	}
	hdrLen64 := uint64(8) + uint64(len(builtStrikes))*4
	if hdrLen64 > sbixBudget || hdrLen64 > 0xFFFFFFFF || totalOutBytes > sbixBudget-hdrLen64 || hdrLen64+totalOutBytes > 0xFFFFFFFF || hdrLen64+totalOutBytes > uint64(math.MaxInt) {
		return nil
	}
	hdrLen := int(hdrLen64)
	hdr := make([]byte, hdrLen)
	binary.BigEndian.PutUint16(hdr[0:2], binary.BigEndian.Uint16(sbix[0:2]))
	binary.BigEndian.PutUint16(hdr[2:4], binary.BigEndian.Uint16(sbix[2:4]))
	binary.BigEndian.PutUint32(hdr[4:8], uint32(len(builtStrikes)))
	var body bytes.Buffer
	for i, bs := range builtStrikes {
		off64 := hdrLen64 + uint64(body.Len())
		if off64 > 0xFFFFFFFF || uint64(len(bs)) > 0xFFFFFFFF-off64 {
			return nil
		}
		binary.BigEndian.PutUint32(hdr[8+i*4:], uint32(off64))
		body.Write(bs)
	}
	return append(hdr, body.Bytes()...)
}

// extractCBDTRawGlyph 从单个CBLC/CBDT档位中提取指定字形的原始图像格式与自包含位图字节块（Format 19转为Format 18）
// 入参: st CBLC/CBDT档位视图, gid 源字形编号
// 返回: uint16 输出图像格式(17或18), []byte CBDT自包含字形位图块, bool 是否命中
func extractCBDTRawGlyph(st *cbdtStrike, gid uint16) (uint16, []byte, bool) {
	for i := 0; i < st.numSubTbl; i++ {
		rec := st.arrOff + i*8
		firstGID := binary.BigEndian.Uint16(st.cblc[rec:])
		lastGID := binary.BigEndian.Uint16(st.cblc[rec+2:])
		if gid < firstGID || gid > lastGID {
			continue
		}
		addOff := uint64(binary.BigEndian.Uint32(st.cblc[rec+4:]))
		subOff := uint64(st.arrOff) + addOff
		if subOff+8 > uint64(len(st.cblc)) {
			continue
		}
		sub := st.cblc[subOff:]
		idxFmt := binary.BigEndian.Uint16(sub[0:2])
		imgFmt := binary.BigEndian.Uint16(sub[2:4])
		imgDataOff := uint64(binary.BigEndian.Uint32(sub[4:8]))
		if imgFmt != 17 && imgFmt != 18 && imgFmt != 19 {
			continue
		}
		var startOff, endOff uint64
		var found bool
		var cblcMetrics []byte
		switch idxFmt {
		case 1:
			rel := int(gid - firstGID)
			if 8+(rel+2)*4 <= len(sub) {
				startOff = imgDataOff + uint64(binary.BigEndian.Uint32(sub[8+rel*4:]))
				endOff = imgDataOff + uint64(binary.BigEndian.Uint32(sub[8+(rel+1)*4:]))
				found = true
			}
		case 2:
			if len(sub) >= 20 {
				imgSize := uint64(binary.BigEndian.Uint32(sub[8:12]))
				cblcMetrics = sub[12:20]
				startOff = imgDataOff + uint64(gid-firstGID)*imgSize
				endOff = startOff + imgSize
				found = true
			}
		case 3:
			rel := int(gid - firstGID)
			if 8+(rel+2)*2 <= len(sub) {
				startOff = imgDataOff + uint64(binary.BigEndian.Uint16(sub[8+rel*2:]))
				endOff = imgDataOff + uint64(binary.BigEndian.Uint16(sub[8+(rel+1)*2:]))
				found = true
			}
		case 4:
			if len(sub) >= 12 {
				numGU := uint64(binary.BigEndian.Uint32(sub[8:12]))
				if numGU > 0 && uint64(12)+(numGU+1)*4 <= uint64(len(sub)) {
					lo, hi := 0, int(numGU)-1
					for lo <= hi {
						mid := (lo + hi) >> 1
						g := binary.BigEndian.Uint16(sub[12+mid*4:])
						if gid < g {
							hi = mid - 1
						} else if gid > g {
							lo = mid + 1
						} else {
							startOff = imgDataOff + uint64(binary.BigEndian.Uint16(sub[14+mid*4:]))
							endOff = imgDataOff + uint64(binary.BigEndian.Uint16(sub[14+(mid+1)*4:]))
							found = true
							break
						}
					}
				}
			}
		case 5:
			if len(sub) >= 24 {
				imgSize := uint64(binary.BigEndian.Uint32(sub[8:12]))
				cblcMetrics = sub[12:20]
				numGU := uint64(binary.BigEndian.Uint32(sub[20:24]))
				if numGU > 0 && uint64(24)+numGU*2 <= uint64(len(sub)) {
					lo, hi := 0, int(numGU)-1
					for lo <= hi {
						mid := (lo + hi) >> 1
						g := binary.BigEndian.Uint16(sub[24+mid*2:])
						if gid < g {
							hi = mid - 1
						} else if gid > g {
							lo = mid + 1
						} else {
							startOff = imgDataOff + uint64(mid)*imgSize
							endOff = startOff + imgSize
							found = true
							break
						}
					}
				}
			}
		}
		if !found || endOff <= startOff || endOff > uint64(len(st.cbdt)) {
			continue
		}
		raw := st.cbdt[startOff:endOff]
		if imgFmt == 19 {
			if len(cblcMetrics) != 8 {
				continue
			}
			out := make([]byte, 8+len(raw))
			copy(out[:8], cblcMetrics)
			copy(out[8:], raw)
			return 18, out, true
		}
		return imgFmt, bytes.Clone(raw), true
	}
	return 0, nil, false
}

// subsetCBLCAndCBDT 按保留GID裁剪CBLC索引表与CBDT位图数据表并紧凑重建全部有效档位
// 入参: cblc 原CBLC表原始字节切片, cbdt 原CBDT表原始字节切片, oldGIDs 升序保留旧GID切片, oldToNew 旧GID到新GID映射
// 返回: []byte 裁剪重建后的CBLC表, []byte 裁剪重建后的CBDT表
func subsetCBLCAndCBDT(cblc, cbdt []byte, oldGIDs []uint16, oldToNew map[uint16]uint16) ([]byte, []byte) {
	if len(cblc) < 8 || len(cbdt) < 4 {
		return nil, nil
	}
	numSizesU := binary.BigEndian.Uint32(cblc[4:8])
	if numSizesU == 0 || numSizesU > 64 || uint64(8)+uint64(numSizesU)*48 > uint64(len(cblc)) {
		return nil, nil
	}
	numSizes := int(numSizesU)
	type keptGlyph struct {
		newGID uint16
		imgFmt uint16
		raw    []byte
	}
	type builtStrike struct {
		sizeRec [48]byte
		subArr  []byte
		numSub  uint32
	}
	cbdtBudget := subsetTableByteBudget(len(cbdt) + len(cblc))
	cblcBudget := subsetTableByteBudget(len(cblc) + len(cbdt))
	cbdtOutBytes := uint64(4)
	var cblcSubBytes uint64
	var newCBDT bytes.Buffer
	newCBDT.Write(cbdt[0:4])
	var strikesOut []builtStrike
	for sIdx := 0; sIdx < numSizes; sIdx++ {
		recOff := 8 + sIdx*48
		arrOffU := uint64(binary.BigEndian.Uint32(cblc[recOff : recOff+4]))
		numSubU := uint64(binary.BigEndian.Uint32(cblc[recOff+8 : recOff+12]))
		ppem := int(cblc[recOff+45])
		if ppem == 0 {
			ppem = int(cblc[recOff+44])
		}
		if numSubU == 0 || arrOffU > uint64(len(cblc)) || numSubU*8 > uint64(len(cblc))-arrOffU {
			continue
		}
		st := cbdtStrike{ppem: ppem, cblc: cblc, cbdt: cbdt, arrOff: int(arrOffU), numSubTbl: int(numSubU)}
		var glyphs []keptGlyph
		for _, og := range oldGIDs {
			if imgFmt, raw, ok := extractCBDTRawGlyph(&st, og); ok {
				rawLen := uint64(len(raw))
				if rawLen > cbdtBudget || cbdtOutBytes > cbdtBudget-rawLen || cbdtOutBytes+rawLen > 0xFFFFFFFF {
					return nil, nil
				}
				cbdtOutBytes += rawLen
				glyphs = append(glyphs, keptGlyph{newGID: oldToNew[og], imgFmt: imgFmt, raw: raw})
			}
		}
		if len(glyphs) == 0 {
			continue
		}
		sort.Slice(glyphs, func(i, j int) bool { return glyphs[i].newGID < glyphs[j].newGID })
		type subGroup struct {
			firstGID uint16
			lastGID  uint16
			imgFmt   uint16
			items    [][]byte
		}
		var groups []subGroup
		for _, g := range glyphs {
			if n := len(groups); n > 0 && groups[n-1].imgFmt == g.imgFmt && groups[n-1].lastGID+1 == g.newGID {
				groups[n-1].lastGID = g.newGID
				groups[n-1].items = append(groups[n-1].items, g.raw)
			} else {
				groups = append(groups, subGroup{
					firstGID: g.newGID,
					lastGID:  g.newGID,
					imgFmt:   g.imgFmt,
					items:    [][]byte{g.raw},
				})
			}
		}
		arrHdrLen64 := uint64(len(groups)) * 8
		if arrHdrLen64 > cblcBudget || arrHdrLen64 > 0xFFFFFFFF {
			return nil, nil
		}
		arrHdrLen := int(arrHdrLen64)
		arrHdr := make([]byte, arrHdrLen)
		var subBody bytes.Buffer
		for i, grp := range groups {
			subOff64 := arrHdrLen64 + uint64(subBody.Len())
			if subOff64 > 0xFFFFFFFF {
				return nil, nil
			}
			binary.BigEndian.PutUint16(arrHdr[i*8:], grp.firstGID)
			binary.BigEndian.PutUint16(arrHdr[i*8+2:], grp.lastGID)
			binary.BigEndian.PutUint32(arrHdr[i*8+4:], uint32(subOff64))
			imgDataBase64 := uint64(newCBDT.Len())
			if imgDataBase64 > 0xFFFFFFFF {
				return nil, nil
			}
			subTblLen64 := uint64(8) + uint64(len(grp.items)+1)*4
			if subTblLen64 > cblcBudget || subOff64 > 0xFFFFFFFF-subTblLen64 {
				return nil, nil
			}
			subTbl := make([]byte, int(subTblLen64))
			binary.BigEndian.PutUint16(subTbl[0:2], 1)
			binary.BigEndian.PutUint16(subTbl[2:4], grp.imgFmt)
			binary.BigEndian.PutUint32(subTbl[4:8], uint32(imgDataBase64))
			var relOff64 uint64
			for k, raw := range grp.items {
				rawLen := uint64(len(raw))
				if relOff64 > 0xFFFFFFFF || rawLen > 0xFFFFFFFF-relOff64 || imgDataBase64+relOff64+rawLen > 0xFFFFFFFF {
					return nil, nil
				}
				binary.BigEndian.PutUint32(subTbl[8+k*4:], uint32(relOff64))
				newCBDT.Write(raw)
				relOff64 += rawLen
			}
			binary.BigEndian.PutUint32(subTbl[8+len(grp.items)*4:], uint32(relOff64))
			subBody.Write(subTbl)
		}
		subArr := append(arrHdr, subBody.Bytes()...)
		subArrLen := uint64(len(subArr))
		if subArrLen > 0xFFFFFFFF || subArrLen > cblcBudget || cblcSubBytes > cblcBudget-subArrLen {
			return nil, nil
		}
		cblcSubBytes += subArrLen
		var bs builtStrike
		copy(bs.sizeRec[:], cblc[recOff:recOff+48])
		binary.BigEndian.PutUint16(bs.sizeRec[40:42], glyphs[0].newGID)
		binary.BigEndian.PutUint16(bs.sizeRec[42:44], glyphs[len(glyphs)-1].newGID)
		bs.subArr = subArr
		bs.numSub = uint32(len(groups))
		strikesOut = append(strikesOut, bs)
	}
	if len(strikesOut) == 0 {
		return nil, nil
	}
	cblcHdrLen64 := uint64(8) + uint64(len(strikesOut))*48
	if cblcHdrLen64 > cblcBudget || cblcSubBytes > cblcBudget-cblcHdrLen64 || cblcHdrLen64+cblcSubBytes > 0xFFFFFFFF || cblcHdrLen64+cblcSubBytes > uint64(math.MaxInt) {
		return nil, nil
	}
	cblcHdrLen := int(cblcHdrLen64)
	cblcHdr := make([]byte, cblcHdrLen)
	copy(cblcHdr[0:4], cblc[0:4])
	binary.BigEndian.PutUint32(cblcHdr[4:8], uint32(len(strikesOut)))
	var cblcBody bytes.Buffer
	for i, bs := range strikesOut {
		arrOff64 := cblcHdrLen64 + uint64(cblcBody.Len())
		if arrOff64 > 0xFFFFFFFF || uint64(len(bs.subArr)) > 0xFFFFFFFF-arrOff64 {
			return nil, nil
		}
		binary.BigEndian.PutUint32(bs.sizeRec[0:4], uint32(arrOff64))
		binary.BigEndian.PutUint32(bs.sizeRec[4:8], uint32(len(bs.subArr)))
		binary.BigEndian.PutUint32(bs.sizeRec[8:12], bs.numSub)
		copy(cblcHdr[8+i*48:8+(i+1)*48], bs.sizeRec[:])
		cblcBody.Write(bs.subArr)
	}
	return append(cblcHdr, cblcBody.Bytes()...), newCBDT.Bytes()
}

// serialize 按拓扑倒序序列化COLR v1 DAG节点池并回填共享24位子Paint偏移
// 入参: hdrLen 所属表头字节长度
// 返回: []byte 紧凑序列化后的Paint节点体, []uint32 各节点ID相对表头的起始偏移, bool 偏移是否在合法范围内
func (p *colrV1PaintPool) serialize(hdrLen int) ([]byte, []uint32, bool) {
	n := len(p.nodes)
	if n == 0 {
		return nil, nil, true
	}
	if hdrLen < 0 || uint64(hdrLen) > 0xFFFFFFFF || uint64(hdrLen) > uint64(math.MaxInt) {
		return nil, nil, false
	}
	offs := make([]uint32, n)
	cur := uint64(hdrLen)
	for id := n - 1; id >= 0; id-- {
		if cur > 0xFFFFFFFF || cur > uint64(math.MaxInt) {
			return nil, nil, false
		}
		offs[id] = uint32(cur)
		cur += uint64(len(p.nodes[id].data))
	}
	if cur > 0xFFFFFFFF || cur > uint64(math.MaxInt) {
		return nil, nil, false
	}
	bodyLen := cur - uint64(hdrLen)
	if bodyLen > uint64(math.MaxInt) {
		return nil, nil, false
	}
	body := make([]byte, int(bodyLen))
	writePos := 0
	for id := n - 1; id >= 0; id-- {
		nd := p.nodes[id]
		dst := body[writePos : writePos+len(nd.data)]
		copy(dst, nd.data)
		baseOff := offs[id]
		for _, pt := range nd.patches {
			childOff := offs[pt.childID]
			if childOff <= baseOff || childOff-baseOff > 0xFFFFFF {
				return nil, nil, false
			}
			writeUint24BE(dst[pt.pos:pt.pos+3], childOff-baseOff)
		}
		writePos += len(nd.data)
	}
	return body, offs, true
}
