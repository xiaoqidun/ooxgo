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
	"cmp"
	"encoding/binary"
	"encoding/hex"
	"fmt"
	"math"
	"slices"
	"strings"
	"unicode/utf16"
)

// EOT容器版本、魔数、标志位与MTX/LZCOMP解压常量
const (
	eotMagicNumber     = 0x504C
	eotVersion1        = 0x00010000
	eotVersion201      = 0x00020001
	eotVersion202      = 0x00020002
	eotFlagCompressed  = 0x00000001
	eotFlagXOREncrypt  = 0x10000000
	eotXORMask         = 0x50
	mtxMaxStreamBytes  = 64 << 20
	mtxInitBufCap      = 64 << 10
	mtxDistWidth       = 3
	mtxLenWidth        = 3
	mtxLenMin          = 2
	mtxDistMin         = 1
	mtxSymCopyBase     = 256
	mtxDistMin3Thresh  = 1 << (3 * mtxDistWidth)
	mtxHopCode2        = 251
	mtxHopCode3        = 252
	mtxWordCode        = 253
	mtxOneMoreByte2    = 254
	mtxOneMoreByte1    = 255
	mtxLowestUCode     = 253
	mtxFlipSignCode    = 250
	mtxLowestShortCode = 250
)

// sfntTableSpan 表示单个SFNT或CTF表在字节流中的半开区间[start, end)
type sfntTableSpan struct {
	start uint64
	end   uint64
}

// mtxBitReader 提供MSB优先的比特流顺序读取器
type mtxBitReader struct {
	data   []byte
	pos    int
	bitBuf uint32
	nBits  int
}

// mtxAHuffNode 表示自适应哈夫曼树单个节点
type mtxAHuffNode struct {
	up     int
	left   int
	right  int
	code   int
	weight int32
}

// mtxAHuffTree 实现W3C MicroType Express规范的自适应哈夫曼解码树
type mtxAHuffTree struct {
	nodes []mtxAHuffNode
}

// mtxByteReader 提供带边界检查的顺序字节流读取器
type mtxByteReader struct {
	data []byte
	pos  int
}

// ObfuscateODTTF 按ECMA-376 Part 2第14.2.1节将SFNT字体前32字节与16字节GUID逆序循环异或混淆
// 入参: sfnt 原始SFNT字体字节切片, guid 混淆密钥GUID字符串
// 返回: []byte 混淆后的ODTTF字节切片, error 长度或GUID格式错误
func ObfuscateODTTF(sfnt []byte, guid string) ([]byte, error) {
	return xorODTTF(sfnt, guid)
}

// EncodeEOTWithOptions 将SFNT字体封装为标准W3C EOT v2.2容器并按需启用XOR 0x50混淆
// 入参: sfnt 原始SFNT字体字节切片, family 字体族名（为空时从name表自动提取）, xorEncrypt 是否启用XOR 0x50混淆
// 返回: []byte 封装后的EOT v2.2字节切片, error 格式或长度错误
func EncodeEOTWithOptions(sfnt []byte, family string, xorEncrypt bool) ([]byte, error) {
	return EncodeEOTFaceWithOptions(sfnt, 0, family, xorEncrypt)
}

// EncodeEOTFaceWithOptions 将SFNT或TTC指定字面封装为标准W3C EOT v2.2容器并按需启用XOR 0x50混淆
// 入参: sfnt 原始SFNT或TTC字体字节切片, faceIndex TTC集合中的零基字体面索引, family 字体族名（为空时从name表自动提取）, xorEncrypt 是否启用XOR 0x50混淆
// 返回: []byte 封装后的EOT v2.2字节切片, error 格式、索引或长度错误
func EncodeEOTFaceWithOptions(sfnt []byte, faceIndex int, family string, xorEncrypt bool) ([]byte, error) {
	if !isSFNT(sfnt) {
		return nil, fmt.Errorf("invalid SFNT data for EOT encoding")
	}
	rawSFNT := sfnt
	var tables map[string][]byte
	if string(sfnt[:4]) == "ttcf" {
		if err := validateTTCFaceTables(sfnt, faceIndex); err != nil {
			return nil, err
		}
		var tag uint32
		var err error
		tables, tag, err = fileTablesAndTag(sfnt, faceIndex)
		if err != nil {
			return nil, err
		}
		rawSFNT, err = assembleSFNTChecked(tables, tag)
		if err != nil || len(rawSFNT) == 0 {
			if err == nil {
				err = fmt.Errorf("failed to assemble SFNT face for EOT encoding")
			}
			return nil, err
		}
		tables, _, err = fileTablesAndTag(rawSFNT, 0)
		if err != nil {
			return nil, err
		}
	} else if faceIndex != 0 {
		return nil, fmt.Errorf("non-collection font index out of range")
	} else {
		tables, _, _ = fileTablesAndTag(rawSFNT, 0)
	}
	return encodeEOTFromSFNTAndTables(rawSFNT, tables, faceIndex, family, xorEncrypt)
}

// EncodeEOTWithTables 复用已解析SFNT表目录封装标准W3C EOT v2.2容器并按需启用XOR 0x50混淆
// 入参: rawSFNT 单字面SFNT原始字节切片, tables 已解析的表映射, family 字体族名（为空时从name表自动提取）, xorEncrypt 是否启用XOR 0x50混淆
// 返回: []byte 封装后的EOT v2.2字节切片, error 格式或长度错误
func EncodeEOTWithTables(rawSFNT []byte, tables map[string][]byte, family string, xorEncrypt bool) ([]byte, error) {
	if !isSFNT(rawSFNT) || string(rawSFNT[:4]) == "ttcf" {
		return nil, fmt.Errorf("invalid single-face SFNT data for EOT encoding")
	}
	if tables == nil {
		tables, _, _ = fileTablesAndTag(rawSFNT, 0)
	}
	return encodeEOTFromSFNTAndTables(rawSFNT, tables, 0, family, xorEncrypt)
}

// encodeEOTFromSFNTAndTables 基于单字面SFNT字节与表映射构造标准EOT v2.2容器
// 入参: rawSFNT 单字面SFNT字节切片, tables SFNT表映射, faceIndex 字面索引, family 字体族名, xorEncrypt 是否启用XOR 0x50混淆
// 返回: []byte 封装后的EOT v2.2字节切片, error 长度超限错误
func encodeEOTFromSFNTAndTables(rawSFNT []byte, tables map[string][]byte, faceIndex int, family string, xorEncrypt bool) ([]byte, error) {
	var info FaceInfo
	if tables != nil {
		info = extractFaceInfo(tables, faceIndex)
	}
	famName := strings.TrimSpace(family)
	if famName == "" {
		famName = info.Family
	}
	if famName == "" {
		famName = "EmbeddedFont"
	}
	styleName := strings.TrimSpace(info.Style)
	if styleName == "" {
		switch {
		case info.Bold && info.Italic:
			styleName = "Bold Italic"
		case info.Bold:
			styleName = "Bold"
		case info.Italic:
			styleName = "Italic"
		default:
			styleName = "Regular"
		}
	}
	versionName := "Version 1.0"
	fullName := strings.TrimSpace(info.FullName)
	if fullName == "" {
		if strings.EqualFold(styleName, "Regular") {
			fullName = famName
		} else {
			fullName = famName + " " + styleName
		}
	}
	var panose [10]byte
	var uniRanges [4]uint32
	var cpRanges [2]uint32
	var fsType uint16
	weight := uint32(EffectiveWeight(info.Weight, info.Bold))
	var italic byte
	if info.Italic {
		italic = 1
	}
	if os2 := tables["OS/2"]; len(os2) >= 10 {
		fsType = binary.BigEndian.Uint16(os2[8:10])
		if len(os2) >= 42 {
			copy(panose[:], os2[32:42])
		}
		if len(os2) >= 58 {
			uniRanges[0] = binary.BigEndian.Uint32(os2[42:46])
			uniRanges[1] = binary.BigEndian.Uint32(os2[46:50])
			uniRanges[2] = binary.BigEndian.Uint32(os2[50:54])
			uniRanges[3] = binary.BigEndian.Uint32(os2[54:58])
		}
		if len(os2) >= 86 {
			cpRanges[0] = binary.BigEndian.Uint32(os2[78:82])
			cpRanges[1] = binary.BigEndian.Uint32(os2[82:86])
		}
	}
	var checkSumAdj uint32
	if head := tables["head"]; len(head) >= 12 {
		checkSumAdj = binary.BigEndian.Uint32(head[8:12])
	}
	var flags uint32
	if xorEncrypt {
		flags |= eotFlagXOREncrypt
	}
	famUTF16 := encodeUTF16LE(famName)
	styleUTF16 := encodeUTF16LE(styleName)
	verUTF16 := encodeUTF16LE(versionName)
	fullUTF16 := encodeUTF16LE(fullName)
	var hdrBuf bytes.Buffer
	hdrBuf.Grow(128 + len(famUTF16) + len(styleUTF16) + len(verUTF16) + len(fullUTF16))
	var hdr [82]byte
	binary.LittleEndian.PutUint32(hdr[4:8], uint32(len(rawSFNT)))
	binary.LittleEndian.PutUint32(hdr[8:12], eotVersion202)
	binary.LittleEndian.PutUint32(hdr[12:16], flags)
	copy(hdr[16:26], panose[:])
	hdr[26] = 1
	hdr[27] = italic
	binary.LittleEndian.PutUint32(hdr[28:32], weight)
	binary.LittleEndian.PutUint16(hdr[32:34], fsType)
	binary.LittleEndian.PutUint16(hdr[34:36], eotMagicNumber)
	binary.LittleEndian.PutUint32(hdr[36:40], uniRanges[0])
	binary.LittleEndian.PutUint32(hdr[40:44], uniRanges[1])
	binary.LittleEndian.PutUint32(hdr[44:48], uniRanges[2])
	binary.LittleEndian.PutUint32(hdr[48:52], uniRanges[3])
	binary.LittleEndian.PutUint32(hdr[52:56], cpRanges[0])
	binary.LittleEndian.PutUint32(hdr[56:60], cpRanges[1])
	binary.LittleEndian.PutUint32(hdr[60:64], checkSumAdj)
	hdrBuf.Write(hdr[:])
	writeEOTString(&hdrBuf, famUTF16)
	writeEOTUint16(&hdrBuf, 0)
	writeEOTString(&hdrBuf, styleUTF16)
	writeEOTUint16(&hdrBuf, 0)
	writeEOTString(&hdrBuf, verUTF16)
	writeEOTUint16(&hdrBuf, 0)
	writeEOTString(&hdrBuf, fullUTF16)
	writeEOTUint16(&hdrBuf, 0)
	writeEOTString(&hdrBuf, nil)
	writeEOTUint32(&hdrBuf, eotMagicNumber)
	writeEOTUint32(&hdrBuf, 1252)
	writeEOTUint16(&hdrBuf, 0)
	writeEOTString(&hdrBuf, nil)
	writeEOTUint32(&hdrBuf, 0)
	writeEOTUint32(&hdrBuf, 0)
	totalLen := uint64(hdrBuf.Len()) + uint64(len(rawSFNT))
	if totalLen > math.MaxUint32 || totalLen > uint64(math.MaxInt) {
		return nil, fmt.Errorf("eot output size exceeds limit")
	}
	out := make([]byte, int(totalLen))
	copy(out, hdrBuf.Bytes())
	payloadDst := out[hdrBuf.Len():]
	copy(payloadDst, rawSFNT)
	if xorEncrypt {
		for i := range payloadDst {
			payloadDst[i] ^= eotXORMask
		}
	}
	binary.LittleEndian.PutUint32(out[0:4], uint32(len(out)))
	return out, nil
}

// DecodeEOT 按W3C EOT规范解包v1.0/v2.01/v2.02容器，支持XOR 0x50还原及MicroType Express(MTX/LZCOMP)压缩流解压
// 入参: data EOT容器原始字节切片
// 返回: []byte 提取并重建后的标准SFNT字节切片, error 格式或解压错误
func DecodeEOT(data []byte) ([]byte, error) {
	return DecodeEOTWithLimit(data, 0)
}

// DecodeEOTWithLimit 按可配置MTX解压流字节上限解包EOT容器（maxStreamBytes为0使用默认64MiB，负值不限）
// 入参: data EOT容器原始字节切片, maxStreamBytes MTX解压输出字节上限
// 返回: []byte 提取并重建后的标准SFNT字节切片, error 格式或解压错误
func DecodeEOTWithLimit(data []byte, maxStreamBytes int64) ([]byte, error) {
	if len(data) < 82 {
		return nil, fmt.Errorf("eot data shorter than 82 bytes")
	}
	fontDataSize := binary.LittleEndian.Uint32(data[4:8])
	version := binary.LittleEndian.Uint32(data[8:12])
	flags := binary.LittleEndian.Uint32(data[12:16])
	magic := binary.LittleEndian.Uint16(data[34:36])
	if magic != eotMagicNumber {
		return nil, fmt.Errorf("invalid eot magic number 0x%04X", magic)
	}
	if version != eotVersion1 && version != eotVersion201 && version != eotVersion202 {
		return nil, fmt.Errorf("unsupported eot version 0x%08X", version)
	}
	if fontDataSize == 0 {
		return nil, fmt.Errorf("empty eot font payload")
	}
	pos := 82
	skipStr := func() bool {
		if pos+2 > len(data) {
			return false
		}
		sz := int(binary.LittleEndian.Uint16(data[pos : pos+2]))
		pos += 2
		if pos+sz > len(data) {
			return false
		}
		pos += sz
		return true
	}
	skipPad := func() bool {
		if pos+2 > len(data) {
			return false
		}
		pos += 2
		return true
	}
	if !skipStr() || !skipPad() || !skipStr() || !skipPad() || !skipStr() || !skipPad() || !skipStr() {
		return nil, fmt.Errorf("truncated eot header names")
	}
	if version == eotVersion201 || version == eotVersion202 {
		if !skipPad() || !skipStr() {
			return nil, fmt.Errorf("truncated eot root string")
		}
	}
	if version == eotVersion202 {
		if pos+10 > len(data) {
			return nil, fmt.Errorf("truncated eot v2.2 metadata")
		}
		pos += 8
		if !skipPad() || !skipStr() {
			return nil, fmt.Errorf("truncated eot v2.2 signature")
		}
		if pos+8 > len(data) {
			return nil, fmt.Errorf("truncated eot v2.2 eudc header")
		}
		eudcSize := binary.LittleEndian.Uint32(data[pos+4 : pos+8])
		pos += 8
		if uint64(pos)+uint64(eudcSize) > uint64(len(data)) {
			return nil, fmt.Errorf("truncated eot v2.2 eudc payload")
		}
		pos += int(eudcSize)
	}
	if pos >= len(data) || uint64(pos)+uint64(fontDataSize) > uint64(len(data)) {
		return nil, fmt.Errorf("truncated eot font payload")
	}
	raw := data[pos : pos+int(fontDataSize)]
	var payload []byte
	if flags&eotFlagXOREncrypt != 0 {
		payload = make([]byte, len(raw))
		for i, b := range raw {
			payload[i] = b ^ eotXORMask
		}
	} else {
		payload = bytes.Clone(raw)
	}
	if flags&eotFlagCompressed != 0 {
		sfnt, err := decompressMTXWithLimit(payload, maxStreamBytes)
		if err != nil {
			return nil, err
		}
		if !isSFNT(sfnt) && !isBareCFF(sfnt) {
			return nil, fmt.Errorf("decompressed mtx payload is not valid sfnt")
		}
		return sfnt, nil
	}
	if !isSFNT(payload) && !isBareCFF(payload) {
		return nil, fmt.Errorf("eot font payload is not valid sfnt")
	}
	return payload, nil
}

// xorODTTF 对数据前32字节执行ECMA-376 GUID逆序循环异或（混淆与去混淆互为逆运算）
// 入参: data 原始或混淆字体字节切片, guid GUID密钥字符串
// 返回: []byte 异或变换后的字节切片, error 长度或GUID格式错误
func xorODTTF(data []byte, guid string) ([]byte, error) {
	if len(data) < 32 {
		return nil, fmt.Errorf("odttf data shorter than 32 bytes")
	}
	clean := strings.TrimSpace(guid)
	if len(clean) >= 2 && clean[0] == '{' && clean[len(clean)-1] == '}' {
		clean = clean[1 : len(clean)-1]
	}
	clean = strings.ReplaceAll(clean, "-", "")
	if len(clean) != 32 {
		return nil, fmt.Errorf("invalid odttf guid length")
	}
	var key [16]byte
	if _, err := hex.Decode(key[:], []byte(clean)); err != nil {
		return nil, fmt.Errorf("invalid odttf guid hex: %w", err)
	}
	out := bytes.Clone(data)
	for i := 0; i < 32; i++ {
		out[i] ^= key[15-(i&15)]
	}
	return out, nil
}

// encodeUTF16LE 将UTF-8字符串编码为小端UTF-16字节切片
// 入参: s 源UTF-8字符串
// 返回: []byte 小端UTF-16字节切片
func encodeUTF16LE(s string) []byte {
	if s == "" {
		return nil
	}
	u16 := utf16.Encode([]rune(s))
	out := make([]byte, len(u16)*2)
	for i, v := range u16 {
		binary.LittleEndian.PutUint16(out[i*2:], v)
	}
	return out
}

// writeEOTUint16 向缓冲写入小端uint16
// 入参: buf 目标字节缓冲, v 待写入值
func writeEOTUint16(buf *bytes.Buffer, v uint16) {
	var b [2]byte
	binary.LittleEndian.PutUint16(b[:], v)
	buf.Write(b[:])
}

// writeEOTUint32 向缓冲写入小端uint32
// 入参: buf 目标字节缓冲, v 待写入值
func writeEOTUint32(buf *bytes.Buffer, v uint32) {
	var b [4]byte
	binary.LittleEndian.PutUint32(b[:], v)
	buf.Write(b[:])
}

// writeEOTString 向缓冲写入带uint16字节长度前缀的UTF-16LE字段，超65535字节时按UTF-16边界安全截断
// 入参: buf 目标字节缓冲, raw UTF-16LE字节切片
func writeEOTString(buf *bytes.Buffer, raw []byte) {
	if len(raw) > 0xFFFE {
		raw = raw[:0xFFFE]
		if u := binary.LittleEndian.Uint16(raw[len(raw)-2:]); u >= 0xD800 && u <= 0xDBFF {
			raw = raw[:len(raw)-2]
		}
	}
	writeEOTUint16(buf, uint16(len(raw)))
	if len(raw) > 0 {
		buf.Write(raw)
	}
}

// hasOverlappingTableSpans 检查一组半开区间是否存在重叠
// 入参: spans 表字节区间切片（就地排序）
// 返回: bool 是否存在重叠区间
func hasOverlappingTableSpans(spans []sfntTableSpan) bool {
	if len(spans) <= 1 {
		return false
	}
	slices.SortFunc(spans, func(a, b sfntTableSpan) int {
		if c := cmp.Compare(a.start, b.start); c != 0 {
			return c
		}
		return cmp.Compare(a.end, b.end)
	})
	for i := 1; i < len(spans); i++ {
		if spans[i-1].end > spans[i].start {
			return true
		}
	}
	return false
}

// validateTTCFaceTables 校验TTC指定字体面的表目录是否存在重复标签或重叠表区间以防内存放大
// 入参: data TTC字体字节切片, faceIndex 零基字体面索引
// 返回: error 头部、索引或表目录重叠错误
func validateTTCFaceTables(data []byte, faceIndex int) error {
	count, err := FileCount(data)
	if err != nil {
		return err
	}
	if faceIndex < 0 || faceIndex >= count {
		return fmt.Errorf("font collection index out of range")
	}
	off := uint64(binary.BigEndian.Uint32(data[12+faceIndex*4:]))
	if off+12 > uint64(len(data)) {
		return fmt.Errorf("invalid TTC face offset")
	}
	sfntTagStr := string(data[off : off+4])
	if sfntTagStr != "\x00\x01\x00\x00" && sfntTagStr != "OTTO" && sfntTagStr != "true" {
		return fmt.Errorf("invalid SFNT signature")
	}
	numTables := int(binary.BigEndian.Uint16(data[off+4:]))
	if numTables == 0 || numTables > 4096 || off+12+uint64(numTables)*16 > uint64(len(data)) {
		return fmt.Errorf("invalid SFNT table directory")
	}
	seen := make(map[string]bool, numTables)
	spans := make([]sfntTableSpan, 0, numTables)
	for i := 0; i < numTables; i++ {
		rec := off + 12 + uint64(i)*16
		tag := string(data[rec : rec+4])
		if seen[tag] {
			return fmt.Errorf("duplicate TTC table %q", tag)
		}
		seen[tag] = true
		tOff := uint64(binary.BigEndian.Uint32(data[rec+8:]))
		tLen := uint64(binary.BigEndian.Uint32(data[rec+12:]))
		if tOff > uint64(len(data)) || tLen > uint64(len(data))-tOff {
			continue
		}
		if tLen > 0 {
			spans = append(spans, sfntTableSpan{start: tOff, end: tOff + tLen})
		}
	}
	if hasOverlappingTableSpans(spans) {
		return fmt.Errorf("overlapping tables in TTC face")
	}
	return nil
}

// readU24BE 从3字节切片读取24位大端无符号整数
// 入参: b 至少3字节切片
// 返回: uint32 24位整数值
func readU24BE(b []byte) uint32 {
	return uint32(b[0])<<16 | uint32(b[1])<<8 | uint32(b[2])
}

// mtxNumDistRanges 按W3C MTX SetDistRange规范计算指定输出长度所需的距离区间数量(1..8)
// 入参: outLen 解压目标字节长度
// 返回: int 距离区间数量
func mtxNumDistRanges(outLen uint32) int {
	n := 1
	for distMax := uint32(1) << mtxDistWidth; distMax < outLen && n < 8; n++ {
		distMax <<= mtxDistWidth
	}
	return n
}

// newMTXAHuffTree 初始化W3C MTX自适应哈夫曼树（所有符号初始权重为1）
// 入参: symRange 符号字母表大小
// 返回: *mtxAHuffTree 初始化后的自适应哈夫曼树实例
func newMTXAHuffTree(symRange int) *mtxAHuffTree {
	nodes := make([]mtxAHuffNode, symRange*2)
	for i := 0; i < symRange; i++ {
		idx := symRange + i
		nodes[idx] = mtxAHuffNode{code: i, weight: 1}
	}
	for i := symRange - 1; i >= 1; i-- {
		l := i * 2
		r := l + 1
		nodes[i] = mtxAHuffNode{
			left:   l,
			right:  r,
			code:   -1,
			weight: nodes[l].weight + nodes[r].weight,
		}
		nodes[l].up = i
		nodes[r].up = i
	}
	return &mtxAHuffTree{nodes: nodes}
}

// resolveMTXStreamLimit 解析MTX流字节上限（0取默认64MiB，负值返回math.MaxInt表示不限）
// 入参: maxStreamBytes 调用方传入字节上限
// 返回: uint64 生效字节上限
func resolveMTXStreamLimit(maxStreamBytes int64) uint64 {
	if maxStreamBytes < 0 {
		return uint64(math.MaxInt)
	}
	if maxStreamBytes == 0 {
		return mtxMaxStreamBytes
	}
	return uint64(maxStreamBytes)
}

// decompressLZCOMPVersionWithLimit 按指定字节上限解压单路MTX LZCOMP流（v1无1-bit usingRLE标志，v2+含该标志）
// 入参: src 压缩子流字节切片, hasRLEFlag 头部是否包含RLE标志位, maxStreamBytes 解压输出上限（0默认，负值不限）
// 返回: []byte 解压后的原始子流字节切片, error 流截断或非法回溯错误
func decompressLZCOMPVersionWithLimit(src []byte, hasRLEFlag bool, maxStreamBytes int64) ([]byte, error) {
	if len(src) == 0 {
		return nil, nil
	}
	br := &mtxBitReader{data: src}
	var usingRLE uint32
	if hasRLEFlag {
		var err error
		usingRLE, err = br.readBit()
		if err != nil {
			return nil, err
		}
	}
	outLenU, err := br.readBits(24)
	if err != nil {
		return nil, err
	}
	outLen := int(outLenU)
	if outLen == 0 {
		return nil, nil
	}
	limit := resolveMTXStreamLimit(maxStreamBytes)
	if uint64(outLen) > limit {
		return nil, fmt.Errorf("mtx lzcomp output size exceeds limit")
	}
	numDistRanges := mtxNumDistRanges(outLenU)
	dup2 := mtxSymCopyBase + numDistRanges*(1<<mtxLenWidth)
	dup4 := dup2 + 1
	dup6 := dup2 + 2
	distTree := newMTXAHuffTree(1 << mtxDistWidth)
	lenTree := newMTXAHuffTree(1 << mtxLenWidth)
	symTree := newMTXAHuffTree(dup6 + 1)
	initCap := outLen
	if maxInit := len(src) * 4; initCap > maxInit {
		initCap = maxInit
	}
	if initCap > mtxInitBufCap {
		initCap = mtxInitBufCap
	}
	out := make([]byte, 0, initCap)
	for len(out) < outLen {
		sym, serr := symTree.readSymbol(br)
		if serr != nil {
			return nil, serr
		}
		switch {
		case sym < 256:
			out = append(out, byte(sym))
		case sym == dup2:
			if len(out) < 2 {
				return nil, fmt.Errorf("mtx lzcomp dup2 underflow")
			}
			out = append(out, out[len(out)-2])
		case sym == dup4:
			if len(out) < 4 {
				return nil, fmt.Errorf("mtx lzcomp dup4 underflow")
			}
			out = append(out, out[len(out)-4])
		case sym == dup6:
			if len(out) < 6 {
				return nil, fmt.Errorf("mtx lzcomp dup6 underflow")
			}
			out = append(out, out[len(out)-6])
		default:
			v := sym - mtxSymCopyBase
			distRange := v >> mtxLenWidth
			lenChunk := v & ((1 << mtxLenWidth) - 1)
			length := lenChunk & 3
			chunks := 0
			for lenChunk&4 == 0 {
				chunks++
				if chunks > 16 {
					return nil, fmt.Errorf("mtx lzcomp length chunk limit exceeded")
				}
				nextChunk, lerr := lenTree.readSymbol(br)
				if lerr != nil {
					return nil, lerr
				}
				length = (length << 2) | (nextChunk & 3)
				lenChunk = nextChunk
				if length > outLen {
					return nil, fmt.Errorf("mtx lzcomp length overflow")
				}
			}
			length += mtxLenMin
			dist := 0
			for i := 0; i <= distRange; i++ {
				d, derr := distTree.readSymbol(br)
				if derr != nil {
					return nil, derr
				}
				dist = (dist << mtxDistWidth) | d
			}
			dist += mtxDistMin
			if dist >= mtxDistMin3Thresh {
				length++
			}
			pos := len(out)
			if dist <= 0 || length <= 0 || length > outLen-pos {
				return nil, fmt.Errorf("mtx lzcomp invalid back-reference dist=%d len=%d pos=%d total=%d", dist, length, pos, outLen)
			}
			start := pos - dist - length + 1
			if start < 0 || start+length > pos {
				return nil, fmt.Errorf("mtx lzcomp invalid back-reference start=%d dist=%d len=%d pos=%d", start, dist, length, pos)
			}
			out = append(out, out[start:start+length]...)
		}
	}
	if len(out) != outLen {
		return nil, fmt.Errorf("mtx lzcomp decoded length mismatch: got %d want %d", len(out), outLen)
	}
	if usingRLE != 0 {
		return decodeMTXRLEWithLimit(out, maxStreamBytes)
	}
	return out, nil
}

// decodeMTXRLE 解码W3C MTX LZCOMP外层游程编码（首字节为转义字节，0表示字面转义字节，其余为重复计数与重复值）
// 入参: src RLE编码字节切片
// 返回: []byte 解码后的原始字节切片, error 格式截断或超限错误
func decodeMTXRLE(src []byte) ([]byte, error) {
	return decodeMTXRLEWithLimit(src, 0)
}

// decodeMTXRLEWithLimit 按指定字节上限解码W3C MTX LZCOMP外层游程编码
// 入参: src RLE编码字节切片, maxStreamBytes 输出上限（0默认，负值不限）
// 返回: []byte 解码后的原始字节切片, error 格式截断或超限错误
func decodeMTXRLEWithLimit(src []byte, maxStreamBytes int64) ([]byte, error) {
	if len(src) == 0 {
		return nil, nil
	}
	limit := resolveMTXStreamLimit(maxStreamBytes)
	escape := src[0]
	initCap := len(src)
	if initCap > mtxInitBufCap {
		initCap = mtxInitBufCap
	}
	out := make([]byte, 0, initCap)
	for i := 1; i < len(src); {
		b := src[i]
		i++
		if b != escape {
			if uint64(len(out)) >= limit {
				return nil, fmt.Errorf("mtx rle output size exceeds limit")
			}
			out = append(out, b)
			continue
		}
		if i >= len(src) {
			return nil, fmt.Errorf("truncated mtx rle escape sequence")
		}
		cnt := int(src[i])
		i++
		if cnt == 0 {
			if uint64(len(out)) >= limit {
				return nil, fmt.Errorf("mtx rle output size exceeds limit")
			}
			out = append(out, escape)
			continue
		}
		if i >= len(src) {
			return nil, fmt.Errorf("truncated mtx rle repeat value")
		}
		val := src[i]
		i++
		if uint64(cnt) > limit-uint64(len(out)) {
			return nil, fmt.Errorf("mtx rle output size exceeds limit")
		}
		for k := 0; k < cnt; k++ {
			out = append(out, val)
		}
	}
	return out, nil
}

// decompressMTX 解压W3C MicroType Express(MTX)三流压缩包并将CTF重建为标准SFNT字节流
// 入参: data 完整MTX压缩载荷字节切片
// 返回: []byte 重建后的标准TrueType/OpenType SFNT字节切片, error 格式或解压错误
func decompressMTX(data []byte) ([]byte, error) {
	return decompressMTXWithLimit(data, 0)
}

// decompressMTXWithLimit 按指定字节上限解压W3C MTX三流压缩包并将CTF重建为标准SFNT字节流
// 入参: data 完整MTX压缩载荷字节切片, maxStreamBytes 解压输出上限（0默认，负值不限）
// 返回: []byte 重建后的标准TrueType/OpenType SFNT字节切片, error 格式或解压错误
func decompressMTXWithLimit(data []byte, maxStreamBytes int64) ([]byte, error) {
	if len(data) < 10 {
		return nil, fmt.Errorf("truncated mtx header")
	}
	ver := data[0]
	if ver == 0 || ver > 3 {
		return nil, fmt.Errorf("unsupported mtx version %d", ver)
	}
	off2 := int(readU24BE(data[4:7]))
	off3 := int(readU24BE(data[7:10]))
	if off2 < 10 || off3 < off2 || off3 > len(data) {
		return nil, fmt.Errorf("invalid mtx stream offsets %d/%d (len=%d)", off2, off3, len(data))
	}
	hasRLEFlag := ver >= 2
	s0, err := decompressLZCOMPVersionWithLimit(data[10:off2], hasRLEFlag, maxStreamBytes)
	if err != nil {
		return nil, fmt.Errorf("mtx stream 0: %w", err)
	}
	s1, err := decompressLZCOMPVersionWithLimit(data[off2:off3], hasRLEFlag, maxStreamBytes)
	if err != nil {
		return nil, fmt.Errorf("mtx stream 1: %w", err)
	}
	s2, err := decompressLZCOMPVersionWithLimit(data[off3:], hasRLEFlag, maxStreamBytes)
	if err != nil {
		return nil, fmt.Errorf("mtx stream 2: %w", err)
	}
	return unpackCTFToSFNTWithLimit(s0, s1, s2, maxStreamBytes)
}

// unpackCTFToSFNT 将解压后的MTX三流Compact Table Format重建为标准TrueType SFNT字体
// 入参: s0 主表与轮廓流, s1 指令push数据流, s2 指令操作码流
// 返回: []byte 重建后的标准SFNT字节切片, error CTF表格式错误
func unpackCTFToSFNT(s0, s1, s2 []byte) ([]byte, error) {
	return unpackCTFToSFNTWithLimit(s0, s1, s2, 0)
}

// unpackCTFToSFNTWithLimit 按指定字节上限将MTX三流CTF重建为标准TrueType SFNT字体
// 入参: s0 主表与轮廓流, s1 指令push数据流, s2 指令操作码流, maxStreamBytes 输出上限（0默认，负值不限）
// 返回: []byte 重建后的标准SFNT字节切片, error CTF表格式错误
func unpackCTFToSFNTWithLimit(s0, s1, s2 []byte, maxStreamBytes int64) ([]byte, error) {
	limit := resolveMTXStreamLimit(maxStreamBytes)
	if len(s0) < 12 {
		return nil, fmt.Errorf("truncated ctf sfnt header")
	}
	sfntTag := binary.BigEndian.Uint32(s0[0:4])
	numTables := int(binary.BigEndian.Uint16(s0[4:6]))
	dirEnd := uint64(12) + uint64(numTables)*16
	if numTables <= 0 || dirEnd > uint64(len(s0)) {
		return nil, fmt.Errorf("invalid ctf table directory")
	}
	rawTables := make(map[string][]byte, numTables+1)
	spans := make([]sfntTableSpan, 0, numTables)
	for i := 0; i < numTables; i++ {
		rec := 12 + i*16
		tag := string(s0[rec : rec+4])
		if _, dup := rawTables[tag]; dup {
			return nil, fmt.Errorf("duplicate ctf table %q", tag)
		}
		tOff := uint64(binary.BigEndian.Uint32(s0[rec+8 : rec+12]))
		tLen := uint64(binary.BigEndian.Uint32(s0[rec+12 : rec+16]))
		if tOff > uint64(len(s0)) || tLen > uint64(len(s0))-tOff || (tLen > 0 && tOff < dirEnd) {
			return nil, fmt.Errorf("ctf table %q out of range", tag)
		}
		rawTables[tag] = s0[tOff : tOff+tLen]
		if tLen > 0 {
			spans = append(spans, sfntTableSpan{start: tOff, end: tOff + tLen})
		}
	}
	if hasOverlappingTableSpans(spans) {
		return nil, fmt.Errorf("overlapping ctf tables")
	}
	outTables := make(map[string][]byte, len(rawTables)+1)
	for tag, raw := range rawTables {
		switch tag {
		case "glyf", "loca", "cvt ", "hdmx", "VDMX":
			continue
		default:
			outTables[tag] = raw
		}
	}
	if cvtRaw, ok := rawTables["cvt "]; ok && len(cvtRaw) >= 2 {
		if cvt, err := unpackCTFCvt(cvtRaw); err == nil {
			outTables["cvt "] = cvt
		}
	}
	if glyfRaw, ok := rawTables["glyf"]; ok {
		maxp, hasMaxp := rawTables["maxp"]
		if !hasMaxp || len(maxp) < 6 {
			return nil, fmt.Errorf("missing or truncated ctf maxp table")
		}
		numGlyphs := int(binary.BigEndian.Uint16(maxp[4:6]))
		origIdxFmt := int16(1)
		if head, hasHead := rawTables["head"]; hasHead && len(head) >= 54 {
			origIdxFmt = int16(binary.BigEndian.Uint16(head[50:52]))
		}
		glyf, loca, idxFmt, err := unpackCTFGlyfWithLimit(glyfRaw, s1, s2, numGlyphs, origIdxFmt, maxStreamBytes)
		if err != nil {
			return nil, err
		}
		outTables["glyf"] = glyf
		outTables["loca"] = loca
		if head, ok := outTables["head"]; ok && len(head) >= 54 {
			headCopy := bytes.Clone(head)
			binary.BigEndian.PutUint16(headCopy[50:52], uint16(idxFmt))
			outTables["head"] = headCopy
		}
	} else if locaRaw, ok := rawTables["loca"]; ok {
		outTables["loca"] = locaRaw
	}
	totalOut := uint64(12) + uint64(len(outTables))*16
	for _, raw := range outTables {
		padded := (uint64(len(raw)) + 3) &^ 3
		if padded > limit || totalOut > limit-padded {
			return nil, fmt.Errorf("ctf reconstructed sfnt exceeds size limit")
		}
		totalOut += padded
	}
	return assembleSFNT(outTables, sfntTag), nil
}

// unpackCTFCvt 解码CTF差分压缩的cvt控制值表（首USHORT为16位FWORD条目总数）
// 入参: raw CTF压缩后的cvt表字节切片
// 返回: []byte 还原后的标准cvt表字节切片, error 格式错误
func unpackCTFCvt(raw []byte) ([]byte, error) {
	r := &mtxByteReader{data: raw}
	numEntries, err := r.readU16()
	if err != nil {
		return nil, err
	}
	n := int(numEntries)
	out := make([]byte, n*2)
	var acc int16
	for i := 0; i < n; i++ {
		delta, derr := r.read255Short()
		if derr != nil {
			return nil, derr
		}
		acc += delta
		binary.BigEndian.PutUint16(out[i*2:], uint16(acc))
	}
	return out, nil
}

// unpackCTFGlyfWithLimit 按指定字节上限将无头部标准MTX CTF紧凑glyf流重建为标准TrueType glyf与loca表
// 入参: glyfRaw CTF主glyf字节切片, pushRaw Stream 1 push数据流, codeRaw Stream 2指令字节流, numGlyphs 来自maxp表的字形总数, origIdxFmt 来自head表的原始indexToLocFormat值, maxStreamBytes 输出上限（0默认，负值不限）
// 返回: []byte 重建后的标准glyf表, []byte 重建后的标准loca表, int16 head.indexToLocFormat值, error 格式错误
func unpackCTFGlyfWithLimit(glyfRaw, pushRaw, codeRaw []byte, numGlyphs int, origIdxFmt int16, maxStreamBytes int64) ([]byte, []byte, int16, error) {
	limit := resolveMTXStreamLimit(maxStreamBytes)
	gr := &mtxByteReader{data: glyfRaw}
	pr := &mtxByteReader{data: pushRaw}
	cr := &mtxByteReader{data: codeRaw}
	if numGlyphs < 0 || uint64(numGlyphs)*2 > uint64(len(glyfRaw)) {
		return nil, nil, 0, fmt.Errorf("truncated ctf glyf stream")
	}
	initCap := len(glyfRaw)
	if initCap > mtxInitBufCap {
		initCap = mtxInitBufCap
	}
	glyfOut := make([]byte, 0, initCap)
	locaOffs := make([]uint32, numGlyphs+1)
	for g := 0; g < numGlyphs; g++ {
		locaOffs[g] = uint32(len(glyfOut))
		ncU, nerr := gr.readU16()
		if nerr != nil {
			return nil, nil, 0, nerr
		}
		nc := int16(ncU)
		if nc == 0 {
			continue
		}
		var hasExplicitBBox bool
		var bbox [4]int16
		if nc == 0x7FFF {
			hasExplicitBBox = true
			ncU2, err2 := gr.readU16()
			if err2 != nil {
				return nil, nil, 0, err2
			}
			nc = int16(ncU2)
			for i := 0; i < 4; i++ {
				bv, berr := gr.readU16()
				if berr != nil {
					return nil, nil, 0, berr
				}
				bbox[i] = int16(bv)
			}
			if nc == 0 {
				continue
			}
		}
		var glyphBytes []byte
		if nc < 0 {
			compBytes, cerr := unpackCTFCompositeGlyph(gr, pr, cr, hasExplicitBBox, bbox)
			if cerr != nil {
				return nil, nil, 0, cerr
			}
			glyphBytes = compBytes
		} else {
			simpleBytes, serr := unpackCTFSimpleGlyph(gr, pr, cr, int(nc), hasExplicitBBox, bbox)
			if serr != nil {
				return nil, nil, 0, serr
			}
			glyphBytes = simpleBytes
		}
		padded := (uint64(len(glyphBytes)) + 3) &^ 3
		if padded > limit || uint64(len(glyfOut)) > limit-padded {
			return nil, nil, 0, fmt.Errorf("ctf glyf output size exceeds limit")
		}
		glyfOut = append(glyfOut, glyphBytes...)
		for len(glyfOut)&3 != 0 {
			glyfOut = append(glyfOut, 0)
		}
	}
	locaOffs[numGlyphs] = uint32(len(glyfOut))
	idxFmt := origIdxFmt
	if idxFmt != 0 && idxFmt != 1 {
		idxFmt = 1
	}
	if len(glyfOut) > 0x1FFFE || len(glyfOut)%2 != 0 {
		idxFmt = 1
	}
	var locaOut []byte
	if idxFmt == 0 {
		locaOut = make([]byte, len(locaOffs)*2)
		for i, off := range locaOffs {
			binary.BigEndian.PutUint16(locaOut[i*2:], uint16(off/2))
		}
	} else {
		locaOut = make([]byte, len(locaOffs)*4)
		for i, off := range locaOffs {
			binary.BigEndian.PutUint32(locaOut[i*4:], off)
		}
	}
	return glyfOut, locaOut, idxFmt, nil
}

// unpackCTFSimpleGlyph 解码单个CTF简单字形的轮廓点、triplet坐标与分离的hinting指令流并封装为标准TrueType简单字形
// 入参: gr glyf读取器, pr push流读取器, cr code流读取器, numContours 轮廓数量, hasBBox 是否已读取显式边界框, bbox 显式边界框
// 返回: []byte 标准TrueType简单字形字节切片, error 格式错误
func unpackCTFSimpleGlyph(gr, pr, cr *mtxByteReader, numContours int, hasBBox bool, bbox [4]int16) ([]byte, error) {
	if numContours <= 0 || numContours > ttMaxContours {
		return nil, fmt.Errorf("invalid ctf contour count %d", numContours)
	}
	endPts := make([]uint16, numContours)
	totalPts := 0
	for i := 0; i < numContours; i++ {
		cnt, err := gr.read255UShort()
		if err != nil {
			return nil, err
		}
		if i == 0 {
			totalPts = int(cnt) + 1
		} else {
			if cnt == 0 {
				return nil, fmt.Errorf("invalid ctf contour point delta 0")
			}
			totalPts += int(cnt)
		}
		if totalPts <= 0 || totalPts > ttMaxPoints {
			return nil, fmt.Errorf("invalid ctf glyph point count %d", totalPts)
		}
		endPts[i] = uint16(totalPts - 1)
	}
	rawFlags, err := gr.readBytes(totalPts)
	if err != nil {
		return nil, err
	}
	dxs := make([]int16, totalPts)
	dys := make([]int16, totalPts)
	onCurve := make([]bool, totalPts)
	var curX, curY int32
	var xMin, yMin, xMax, yMax int32
	for i := 0; i < totalPts; i++ {
		f := rawFlags[i]
		onCurve[i] = f&0x80 == 0
		dx, dy, terr := decodeMTXTriplet(gr, f&0x7F)
		if terr != nil {
			return nil, terr
		}
		dxs[i] = dx
		dys[i] = dy
		curX += int32(dx)
		curY += int32(dy)
		if i == 0 {
			xMin, xMax = curX, curX
			yMin, yMax = curY, curY
		} else {
			if curX < xMin {
				xMin = curX
			}
			if curX > xMax {
				xMax = curX
			}
			if curY < yMin {
				yMin = curY
			}
			if curY > yMax {
				yMax = curY
			}
		}
	}
	if !hasBBox {
		bbox = [4]int16{int16(xMin), int16(yMin), int16(xMax), int16(yMax)}
	}
	instr, err := unpackCTFInstructions(gr, pr, cr)
	if err != nil {
		return nil, err
	}
	var flagsBuf, xBuf, yBuf bytes.Buffer
	for i := 0; i < totalPts; i++ {
		var tf byte
		if onCurve[i] {
			tf |= 0x01
		}
		dx := dxs[i]
		switch {
		case dx == 0:
			tf |= 0x10
		case dx > 0 && dx <= 255:
			tf |= 0x02 | 0x10
			xBuf.WriteByte(byte(dx))
		case dx < 0 && dx >= -255:
			tf |= 0x02
			xBuf.WriteByte(byte(-dx))
		default:
			var w [2]byte
			binary.BigEndian.PutUint16(w[:], uint16(dx))
			xBuf.Write(w[:])
		}
		dy := dys[i]
		switch {
		case dy == 0:
			tf |= 0x20
		case dy > 0 && dy <= 255:
			tf |= 0x04 | 0x20
			yBuf.WriteByte(byte(dy))
		case dy < 0 && dy >= -255:
			tf |= 0x04
			yBuf.WriteByte(byte(-dy))
		default:
			var w [2]byte
			binary.BigEndian.PutUint16(w[:], uint16(dy))
			yBuf.Write(w[:])
		}
		flagsBuf.WriteByte(tf)
	}
	out := make([]byte, 10+numContours*2+2+len(instr)+flagsBuf.Len()+xBuf.Len()+yBuf.Len())
	binary.BigEndian.PutUint16(out[0:2], uint16(numContours))
	binary.BigEndian.PutUint16(out[2:4], uint16(bbox[0]))
	binary.BigEndian.PutUint16(out[4:6], uint16(bbox[1]))
	binary.BigEndian.PutUint16(out[6:8], uint16(bbox[2]))
	binary.BigEndian.PutUint16(out[8:10], uint16(bbox[3]))
	pos := 10
	for _, ep := range endPts {
		binary.BigEndian.PutUint16(out[pos:pos+2], ep)
		pos += 2
	}
	binary.BigEndian.PutUint16(out[pos:pos+2], uint16(len(instr)))
	pos += 2
	copy(out[pos:], instr)
	pos += len(instr)
	copy(out[pos:], flagsBuf.Bytes())
	pos += flagsBuf.Len()
	copy(out[pos:], xBuf.Bytes())
	pos += xBuf.Len()
	copy(out[pos:], yBuf.Bytes())
	return out, nil
}

// unpackCTFCompositeGlyph 解码单个CTF复合字形组件列表与可选hinting指令并封装为标准TrueType复合字形
// 入参: gr glyf读取器, pr push流读取器, cr code流读取器, hasBBox 是否已读取显式边界框, bbox 显式边界框
// 返回: []byte 标准TrueType复合字形字节切片, error 格式错误
func unpackCTFCompositeGlyph(gr, pr, cr *mtxByteReader, hasBBox bool, bbox [4]int16) ([]byte, error) {
	if !hasBBox {
		for i := 0; i < 4; i++ {
			bv, err := gr.readU16()
			if err != nil {
				return nil, err
			}
			bbox[i] = int16(bv)
		}
	}
	var comp bytes.Buffer
	hasInstr := false
	for {
		flags, err := gr.readU16()
		if err != nil {
			return nil, err
		}
		subGID, err := gr.readU16()
		if err != nil {
			return nil, err
		}
		var hdr [4]byte
		binary.BigEndian.PutUint16(hdr[0:2], flags)
		binary.BigEndian.PutUint16(hdr[2:4], subGID)
		comp.Write(hdr[:])
		argBytes := 2
		if flags&0x0001 != 0 {
			argBytes = 4
		}
		args, err := gr.readBytes(argBytes)
		if err != nil {
			return nil, err
		}
		comp.Write(args)
		extraBytes := 0
		switch {
		case flags&0x0008 != 0:
			extraBytes = 2
		case flags&0x0040 != 0:
			extraBytes = 4
		case flags&0x0080 != 0:
			extraBytes = 8
		}
		if extraBytes > 0 {
			extra, err := gr.readBytes(extraBytes)
			if err != nil {
				return nil, err
			}
			comp.Write(extra)
		}
		if flags&0x0100 != 0 {
			hasInstr = true
		}
		if flags&0x0020 == 0 {
			break
		}
	}
	var instr []byte
	if hasInstr {
		var err error
		instr, err = unpackCTFInstructions(gr, pr, cr)
		if err != nil {
			return nil, err
		}
	}
	var out bytes.Buffer
	var head [10]byte
	binary.BigEndian.PutUint16(head[0:2], 0xFFFF)
	binary.BigEndian.PutUint16(head[2:4], uint16(bbox[0]))
	binary.BigEndian.PutUint16(head[4:6], uint16(bbox[1]))
	binary.BigEndian.PutUint16(head[6:8], uint16(bbox[2]))
	binary.BigEndian.PutUint16(head[8:10], uint16(bbox[3]))
	out.Write(head[:])
	out.Write(comp.Bytes())
	if hasInstr {
		var ilen [2]byte
		binary.BigEndian.PutUint16(ilen[:], uint16(len(instr)))
		out.Write(ilen[:])
		out.Write(instr)
	}
	return out.Bytes(), nil
}

// unpackCTFInstructions 合并CTF的Stream 1 push栈数据（含HopCode展开）与Stream 2指令操作码流
// 入参: gr glyf流读取器, pr push流读取器, cr code流读取器
// 返回: []byte 重建后的TrueType字节码切片, error 流截断错误
func unpackCTFInstructions(gr, pr, cr *mtxByteReader) ([]byte, error) {
	pushCount, err := gr.read255UShort()
	if err != nil {
		return nil, err
	}
	codeSize, err := gr.read255UShort()
	if err != nil {
		return nil, err
	}
	var out bytes.Buffer
	if pushCount > 0 {
		vals, perr := readCTFPushValues(pr, int(pushCount))
		if perr != nil {
			return nil, perr
		}
		encodeTrueTypePush(&out, vals)
	}
	if codeSize > 0 {
		codeBytes, cerr := cr.readBytes(int(codeSize))
		if cerr != nil {
			return nil, cerr
		}
		out.Write(codeBytes)
	}
	res := out.Bytes()
	if len(res) > 0xFFFF {
		return nil, fmt.Errorf("ctf instruction length exceeds 65535: %d", len(res))
	}
	return res, nil
}

// readCTFPushValues 从Stream 1解码包含0xFB/0xFC跳码的TrueType push整数序列
// 入参: pr push流读取器, count 需解码的push整数总数
// 返回: []int16 解码后的16位有符号整数切片, error 流截断错误
func readCTFPushValues(pr *mtxByteReader, count int) ([]int16, error) {
	vals := make([]int16, 0, count)
	for len(vals) < count {
		b, err := pr.readByte()
		if err != nil {
			return nil, err
		}
		switch b {
		case mtxHopCode2:
			if len(vals) < 2 {
				return nil, fmt.Errorf("invalid ctf hop2")
			}
			v1, err1 := pr.read255Short()
			if err1 != nil {
				return nil, err1
			}
			ref := vals[len(vals)-2]
			vals = append(vals, ref, v1, ref)
		case mtxHopCode3:
			if len(vals) < 2 {
				return nil, fmt.Errorf("invalid ctf hop3")
			}
			v1, err1 := pr.read255Short()
			if err1 != nil {
				return nil, err1
			}
			v2, err2 := pr.read255Short()
			if err2 != nil {
				return nil, err2
			}
			ref := vals[len(vals)-2]
			vals = append(vals, ref, v1, ref, v2, ref)
		default:
			pr.pos--
			v, verr := pr.read255Short()
			if verr != nil {
				return nil, verr
			}
			vals = append(vals, v)
		}
	}
	if len(vals) > count {
		vals = vals[:count]
	}
	return vals, nil
}

// encodeTrueTypePush 将push整数序列编码为标准TrueType PUSHB/NPUSHB/PUSHW/NPUSHW字节码
// 入参: dst 目标字节缓冲, vals 待压栈整数切片
func encodeTrueTypePush(dst *bytes.Buffer, vals []int16) {
	i := 0
	for i < len(vals) {
		isByte := vals[i] >= 0 && vals[i] <= 255
		j := i + 1
		for j < len(vals) && j-i < 255 {
			nb := vals[j] >= 0 && vals[j] <= 255
			if nb != isByte {
				break
			}
			j++
		}
		n := j - i
		if isByte {
			if n <= 8 {
				dst.WriteByte(byte(0xB0 + n - 1))
			} else {
				dst.WriteByte(0x40)
				dst.WriteByte(byte(n))
			}
			for k := i; k < j; k++ {
				dst.WriteByte(byte(vals[k]))
			}
		} else {
			if n <= 8 {
				dst.WriteByte(byte(0xB8 + n - 1))
			} else {
				dst.WriteByte(0x41)
				dst.WriteByte(byte(n))
			}
			for k := i; k < j; k++ {
				var w [2]byte
				binary.BigEndian.PutUint16(w[:], uint16(vals[k]))
				dst.Write(w[:])
			}
		}
		i = j
	}
}

// decodeMTXTriplet 按W3C MTX/WOFF2标准128项三元组编码解码单点(dx,dy)相对增量
// 入参: r 字节流读取器, idx 低7位三元组索引(0..127)
// 返回: int16 相对X增量, int16 相对Y增量, error 流截断错误
func decodeMTXTriplet(r *mtxByteReader, idx byte) (int16, int16, error) {
	switch {
	case idx < 10:
		b, err := r.readByte()
		if err != nil {
			return 0, 0, err
		}
		dy := int16(int(idx>>1)*256 + int(b))
		if idx&1 == 0 {
			dy = -dy
		}
		return 0, dy, nil
	case idx < 20:
		b, err := r.readByte()
		if err != nil {
			return 0, 0, err
		}
		k := idx - 10
		dx := int16(int(k>>1)*256 + int(b))
		if k&1 == 0 {
			dx = -dx
		}
		return dx, 0, nil
	case idx < 84:
		b, err := r.readByte()
		if err != nil {
			return 0, 0, err
		}
		k := int(idx - 20)
		dx := int16((k>>4)*16 + 1 + int(b>>4))
		dy := int16(((k>>2)&3)*16 + 1 + int(b&0x0F))
		if k&1 == 0 {
			dx = -dx
		}
		if k&2 == 0 {
			dy = -dy
		}
		return dx, dy, nil
	case idx < 120:
		raw, err := r.readBytes(2)
		if err != nil {
			return 0, 0, err
		}
		k := int(idx - 84)
		m := k >> 2
		dx := int16((m/3)*256 + 1 + int(raw[0]))
		dy := int16((m%3)*256 + 1 + int(raw[1]))
		if k&1 == 0 {
			dx = -dx
		}
		if k&2 == 0 {
			dy = -dy
		}
		return dx, dy, nil
	case idx < 124:
		raw, err := r.readBytes(3)
		if err != nil {
			return 0, 0, err
		}
		k := int(idx - 120)
		dx := int16((int(raw[0]) << 4) | int(raw[1]>>4))
		dy := int16((int(raw[1]&0x0F) << 8) | int(raw[2]))
		if k&1 == 0 {
			dx = -dx
		}
		if k&2 == 0 {
			dy = -dy
		}
		return dx, dy, nil
	default:
		raw, err := r.readBytes(4)
		if err != nil {
			return 0, 0, err
		}
		k := int(idx - 124)
		dx := int16(binary.BigEndian.Uint16(raw[0:2]))
		dy := int16(binary.BigEndian.Uint16(raw[2:4]))
		if k&1 == 0 {
			dx = -dx
		}
		if k&2 == 0 {
			dy = -dy
		}
		return dx, dy, nil
	}
}

// readBit 从MSB比特流读取单个比特位
// 返回: uint32 比特值(0或1), error 流结束错误
func (r *mtxBitReader) readBit() (uint32, error) {
	if r.nBits == 0 {
		if r.pos >= len(r.data) {
			return 0, fmt.Errorf("unexpected end of mtx bitstream")
		}
		r.bitBuf = uint32(r.data[r.pos])
		r.pos++
		r.nBits = 8
	}
	r.nBits--
	return (r.bitBuf >> uint(r.nBits)) & 1, nil
}

// readBits 从MSB比特流连续读取n个比特位
// 入参: n 需读取的比特位数(1..24)
// 返回: uint32 拼装后的无符号整数值, error 流结束错误
func (r *mtxBitReader) readBits(n int) (uint32, error) {
	var out uint32
	for i := 0; i < n; i++ {
		b, err := r.readBit()
		if err != nil {
			return 0, err
		}
		out = (out << 1) | b
	}
	return out, nil
}

// readSymbol 从比特流沿自适应哈夫曼树解码单个符号并同步更新节点权重
// 入参: br MSB比特流读取器
// 返回: int 解码得到的符号索引, error 流结束错误
func (t *mtxAHuffTree) readSymbol(br *mtxBitReader) (int, error) {
	idx := 1
	for t.nodes[idx].left != 0 {
		bit, err := br.readBit()
		if err != nil {
			return 0, err
		}
		if bit != 0 {
			idx = t.nodes[idx].right
		} else {
			idx = t.nodes[idx].left
		}
	}
	sym := t.nodes[idx].code
	t.updateWeight(idx)
	return sym, nil
}

// updateWeight 沿父链递增节点权重并通过兄弟节点交换维持自适应哈夫曼单调序
// 入参: a 起始叶节点下标
func (t *mtxAHuffTree) updateWeight(a int) {
	for a > 1 {
		b := a
		w := t.nodes[a].weight
		for b > 1 && t.nodes[b-1].weight == w {
			b--
		}
		if b != a && b != t.nodes[a].up {
			t.swapNodes(a, b)
			a = b
		}
		t.nodes[a].weight++
		a = t.nodes[a].up
	}
	t.nodes[1].weight++
}

// swapNodes 交换树中两个槽位的子树内容并同步更新子节点父指针
// 入参: a 节点下标a, b 节点下标b
func (t *mtxAHuffTree) swapNodes(a, b int) {
	na := &t.nodes[a]
	nb := &t.nodes[b]
	na.code, nb.code = nb.code, na.code
	na.weight, nb.weight = nb.weight, na.weight
	na.left, nb.left = nb.left, na.left
	na.right, nb.right = nb.right, na.right
	if na.left != 0 {
		t.nodes[na.left].up = a
		t.nodes[na.right].up = a
	}
	if nb.left != 0 {
		t.nodes[nb.left].up = b
		t.nodes[nb.right].up = b
	}
}

// readByte 读取单个字节
// 返回: byte 读取到的字节, error 越界错误
func (r *mtxByteReader) readByte() (byte, error) {
	if r.pos >= len(r.data) {
		return 0, fmt.Errorf("unexpected end of ctf stream")
	}
	b := r.data[r.pos]
	r.pos++
	return b, nil
}

// readBytes 读取连续n字节视图切片
// 入参: n 需读取的字节数
// 返回: []byte 连续字节视图, error 越界错误
func (r *mtxByteReader) readBytes(n int) ([]byte, error) {
	if n < 0 || r.pos+n > len(r.data) {
		return nil, fmt.Errorf("unexpected end of ctf stream")
	}
	s := r.data[r.pos : r.pos+n]
	r.pos += n
	return s, nil
}

// readU16 读取大端uint16
// 返回: uint16 无符号16位整数, error 越界错误
func (r *mtxByteReader) readU16() (uint16, error) {
	b, err := r.readBytes(2)
	if err != nil {
		return 0, err
	}
	return binary.BigEndian.Uint16(b), nil
}

// read255UShort 按W3C MTX 255UInt16规范读取变长无符号16位整数
// 返回: uint16 解码后的16位无符号整数, error 越界错误
func (r *mtxByteReader) read255UShort() (uint16, error) {
	code, err := r.readByte()
	if err != nil {
		return 0, err
	}
	switch code {
	case mtxWordCode:
		return r.readU16()
	case mtxOneMoreByte1:
		v, err := r.readByte()
		if err != nil {
			return 0, err
		}
		return uint16(v) + mtxLowestUCode, nil
	case mtxOneMoreByte2:
		v, err := r.readByte()
		if err != nil {
			return 0, err
		}
		return uint16(v) + mtxLowestUCode*2, nil
	default:
		return uint16(code), nil
	}
}

// read255Short 按W3C MTX 255Short规范读取变长有符号16位整数
// 返回: int16 解码后的16位有符号整数, error 越界错误
func (r *mtxByteReader) read255Short() (int16, error) {
	code, err := r.readByte()
	if err != nil {
		return 0, err
	}
	if code == mtxWordCode {
		v, verr := r.readU16()
		if verr != nil {
			return 0, verr
		}
		return int16(v), nil
	}
	sign := int16(1)
	if code == mtxFlipSignCode {
		sign = -1
		code, err = r.readByte()
		if err != nil {
			return 0, err
		}
	}
	switch code {
	case mtxOneMoreByte1:
		v, err := r.readByte()
		if err != nil {
			return 0, err
		}
		return sign * int16(int(v)+mtxLowestShortCode), nil
	case mtxOneMoreByte2:
		v, err := r.readByte()
		if err != nil {
			return 0, err
		}
		return sign * int16(int(v)+mtxLowestShortCode*2), nil
	default:
		return sign * int16(code), nil
	}
}
