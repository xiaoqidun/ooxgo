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

package image

import (
	"bytes"
	"compress/flate"
	"compress/zlib"
	"encoding/binary"
	"fmt"
	stdimg "image"
	"io"
	"math/bits"
)

// TIFF压缩算法、色彩空间、预测器与Tag编号常量
const (
	tiffCompNone         = 1
	tiffCompLZW          = 5
	tiffCompDeflate      = 8
	tiffCompOldDeflate   = 32946
	tiffCompPackBits     = 32773
	tiffPhotoWhiteIsZero = 0
	tiffPhotoBlackIsZero = 1
	tiffPhotoRGB         = 2
	tiffPhotoPalette     = 3
	tiffPhotoCMYK        = 5
	tiffPlanarChunky     = 1
	tiffPlanarSeparate   = 2
	tiffPredNone         = 1
	tiffPredHorizontal   = 2
	tiffTagSubfileType   = 254
	tiffTagImageWidth    = 256
	tiffTagImageLength   = 257
	tiffTagBitsPerSample = 258
	tiffTagCompression   = 259
	tiffTagPhotometric   = 262
	tiffTagFillOrder     = 266
	tiffTagStripOffsets  = 273
	tiffTagOrientation   = 274
	tiffTagSamplesPerPix = 277
	tiffTagRowsPerStrip  = 278
	tiffTagStripCounts   = 279
	tiffTagXResolution   = 282
	tiffTagYResolution   = 283
	tiffTagPlanarConfig  = 284
	tiffTagResUnit       = 296
	tiffTagPredictor     = 317
	tiffTagColorMap      = 320
	tiffTagTileWidth     = 322
	tiffTagTileLength    = 323
	tiffTagTileOffsets   = 324
	tiffTagTileCounts    = 325
	tiffTagExtraSamples  = 338
)

// tiffFieldTypeSize 定义TIFF标准字段类型对应的单元素字节长度
var tiffFieldTypeSize = [19]uint64{
	1:  1,
	2:  1,
	3:  2,
	4:  4,
	5:  8,
	6:  1,
	7:  1,
	8:  2,
	9:  4,
	10: 8,
	11: 4,
	12: 8,
	13: 4,
	16: 8,
	17: 8,
	18: 8,
}

// tiffEntry 表示经典TIFF或BigTIFF目录中的单个Tag条目
type tiffEntry struct {
	tag   uint16
	typ   uint16
	count uint64
	raw   [8]byte
}

// tiffDir 保存解析后的TIFF主图像目录元数据与条带/瓦片布局
type tiffDir struct {
	bo            binary.ByteOrder
	bigTIFF       bool
	subfileType   uint32
	width         int
	height        int
	bitsPerSample []uint16
	compression   uint32
	photometric   uint32
	fillOrder     uint32
	orientation   int
	samplesPerPix int
	rowsPerStrip  int
	planarConfig  uint32
	predictor     uint32
	extraSamples  []uint16
	stripOffsets  []uint64
	stripCounts   []uint64
	tileWidth     int
	tileLength    int
	tileOffsets   []uint64
	tileCounts    []uint64
	colorMap      []uint16
	xRes          float64
	yRes          float64
	resUnit       uint16
	nextIFD       uint64
}

// isTIFFData 识别Classic TIFF与BigTIFF字节序及魔数头
// 入参: data 待检测原始字节切片
// 返回: bool 是否为TIFF或BigTIFF数据
func isTIFFData(data []byte) bool {
	if len(data) < 8 {
		return false
	}
	var bo binary.ByteOrder
	if data[0] == 'I' && data[1] == 'I' {
		bo = binary.LittleEndian
	} else if data[0] == 'M' && data[1] == 'M' {
		bo = binary.BigEndian
	} else {
		return false
	}
	ver := bo.Uint16(data[2:4])
	if ver == 42 {
		return true
	}
	if ver == 43 && len(data) >= 16 && bo.Uint16(data[4:6]) == 8 && bo.Uint16(data[6:8]) == 0 {
		return true
	}
	return false
}

// probeTIFF 探测TIFF与BigTIFF的显示尺寸及DPI分辨率
// 入参: data TIFF原始字节切片
// 返回: Info 探测后的图像尺寸与DPI信息, error 解析错误
func probeTIFF(data []byte) (Info, error) {
	dir, err := parseTIFFMainDir(data)
	if err != nil {
		return Info{}, err
	}
	w, h := dir.width, dir.height
	dpiX, dpiY := tiffDirDPI(dir)
	if dir.orientation >= 5 && dir.orientation <= 8 {
		w, h = h, w
		dpiX, dpiY = dpiY, dpiX
	}
	return Info{Format: "tiff", Width: w, Height: h, DPIX: dpiX, DPIY: dpiY}, nil
}

// decodeTIFF 将Classic TIFF与BigTIFF解码为预乘*image.RGBA
// 入参: data TIFF原始字节切片
// 返回: *stdimg.RGBA 解码后的预乘RGBA图像, Info 图像元信息, error 解析或解码错误
func decodeTIFF(data []byte) (*stdimg.RGBA, Info, error) {
	dir, err := parseTIFFMainDir(data)
	if err != nil {
		return nil, Info{}, err
	}
	if dir.width <= 0 || dir.height <= 0 {
		return nil, Info{}, fmt.Errorf("invalid tiff dimensions")
	}
	if dir.samplesPerPix <= 0 {
		dir.samplesPerPix = 1
	}
	bps := 1
	if len(dir.bitsPerSample) > 0 {
		bps = int(dir.bitsPerSample[0])
		for _, b := range dir.bitsPerSample[1:] {
			if int(b) != bps {
				return nil, Info{}, fmt.Errorf("unsupported mixed tiff bits per sample")
			}
		}
	}
	if bps != 1 && bps != 4 && bps != 8 && bps != 16 {
		return nil, Info{}, fmt.Errorf("unsupported tiff bits per sample %d", bps)
	}
	if dir.planarConfig != tiffPlanarChunky && dir.planarConfig != tiffPlanarSeparate {
		return nil, Info{}, fmt.Errorf("unsupported tiff planar configuration %d", dir.planarConfig)
	}
	var rawPlanes [][]byte
	if dir.tileWidth > 0 && dir.tileLength > 0 {
		rawPlanes, err = decodeTIFFTiles(data, dir, bps)
	} else {
		rawPlanes, err = decodeTIFFStrips(data, dir, bps)
	}
	if err != nil {
		return nil, Info{}, err
	}
	rgba, err := renderTIFFPixels(dir, bps, rawPlanes)
	if err != nil {
		return nil, Info{}, err
	}
	dpiX, dpiY := tiffDirDPI(dir)
	if dir.orientation >= 2 && dir.orientation <= 8 {
		rgba = applyOrientationRGBA(rgba, dir.orientation)
		if dir.orientation >= 5 {
			dpiX, dpiY = dpiY, dpiX
		}
	}
	info := Info{
		Format: "tiff",
		Width:  rgba.Bounds().Dx(),
		Height: rgba.Bounds().Dy(),
		DPIX:   dpiX,
		DPIY:   dpiY,
	}
	return rgba, info, nil
}

// tiffDirDPI 将TIFF目录中的XResolution/YResolution与ResolutionUnit换算为DPI
// 入参: dir 已解析的TIFF图像目录
// 返回: float64 水平DPI, float64 垂直DPI
func tiffDirDPI(dir *tiffDir) (float64, float64) {
	if dir.xRes <= 0 || dir.yRes <= 0 {
		return 0, 0
	}
	switch dir.resUnit {
	case 2:
		return dir.xRes, dir.yRes
	case 3:
		return dir.xRes * 2.54, dir.yRes * 2.54
	default:
		return 0, 0
	}
}

// parseTIFFMainDir 解析TIFF文件头并沿IFD链表定位主图像目录
// 入参: data TIFF原始字节切片
// 返回: *tiffDir 主图像目录结构, error 头部或目录解析错误
func parseTIFFMainDir(data []byte) (*tiffDir, error) {
	if len(data) < 8 {
		return nil, fmt.Errorf("truncated tiff header")
	}
	var bo binary.ByteOrder
	if data[0] == 'I' && data[1] == 'I' {
		bo = binary.LittleEndian
	} else if data[0] == 'M' && data[1] == 'M' {
		bo = binary.BigEndian
	} else {
		return nil, fmt.Errorf("invalid tiff byte order")
	}
	ver := bo.Uint16(data[2:4])
	bigTIFF := false
	var firstOff uint64
	if ver == 42 {
		firstOff = uint64(bo.Uint32(data[4:8]))
	} else if ver == 43 {
		if len(data) < 16 || bo.Uint16(data[4:6]) != 8 || bo.Uint16(data[6:8]) != 0 {
			return nil, fmt.Errorf("invalid bigtiff header")
		}
		bigTIFF = true
		firstOff = bo.Uint64(data[8:16])
	} else {
		return nil, fmt.Errorf("invalid tiff version %d", ver)
	}
	seen := make(map[uint64]bool)
	var fallback *tiffDir
	for off := firstOff; off != 0; {
		if seen[off] {
			break
		}
		seen[off] = true
		d, err := parseTIFFDirAt(data, bo, bigTIFF, off)
		if err != nil {
			if fallback != nil {
				return fallback, nil
			}
			return nil, err
		}
		if fallback == nil {
			fallback = d
		}
		if d.subfileType&1 == 0 && d.subfileType&4 == 0 {
			return d, nil
		}
		off = d.nextIFD
	}
	if fallback == nil {
		return nil, fmt.Errorf("missing tiff image directory")
	}
	return fallback, nil
}

// parseTIFFDirAt 在指定偏移解析单个Classic TIFF或BigTIFF IFD目录
// 入参: data TIFF原始字节切片, bo 字节序, bigTIFF 是否为BigTIFF格式, off IFD起始字节偏移
// 返回: *tiffDir 解析后的图像目录结构, error 目录截断或非法错误
func parseTIFFDirAt(data []byte, bo binary.ByteOrder, bigTIFF bool, off uint64) (*tiffDir, error) {
	n := uint64(len(data))
	var count uint64
	var pos uint64
	entrySize := uint64(12)
	if bigTIFF {
		entrySize = 20
		if off+8 > n {
			return nil, fmt.Errorf("truncated bigtiff ifd")
		}
		count = bo.Uint64(data[off : off+8])
		pos = off + 8
	} else {
		if off+2 > n {
			return nil, fmt.Errorf("truncated tiff ifd")
		}
		count = uint64(bo.Uint16(data[off : off+2]))
		pos = off + 2
	}
	if count > 65536 || pos+count*entrySize > n {
		return nil, fmt.Errorf("invalid tiff ifd entry count")
	}
	dir := &tiffDir{
		bo:            bo,
		bigTIFF:       bigTIFF,
		compression:   tiffCompNone,
		fillOrder:     1,
		orientation:   1,
		samplesPerPix: 1,
		planarConfig:  tiffPlanarChunky,
		predictor:     tiffPredNone,
		resUnit:       2,
	}
	for i := uint64(0); i < count; i++ {
		eOff := pos + i*entrySize
		var e tiffEntry
		e.tag = bo.Uint16(data[eOff : eOff+2])
		e.typ = bo.Uint16(data[eOff+2 : eOff+4])
		if bigTIFF {
			e.count = bo.Uint64(data[eOff+4 : eOff+12])
			copy(e.raw[:], data[eOff+12:eOff+20])
		} else {
			e.count = uint64(bo.Uint32(data[eOff+4 : eOff+8]))
			copy(e.raw[:4], data[eOff+8:eOff+12])
		}
		switch e.tag {
		case tiffTagSubfileType:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.subfileType = uint32(v)
			}
		case tiffTagImageWidth:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.width = int(v)
			}
		case tiffTagImageLength:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.height = int(v)
			}
		case tiffTagBitsPerSample:
			vals := tiffReadUints(data, bo, bigTIFF, e)
			dir.bitsPerSample = make([]uint16, len(vals))
			for j, v := range vals {
				dir.bitsPerSample[j] = uint16(v)
			}
		case tiffTagCompression:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.compression = uint32(v)
			}
		case tiffTagPhotometric:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.photometric = uint32(v)
			}
		case tiffTagFillOrder:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.fillOrder = uint32(v)
			}
		case tiffTagStripOffsets:
			dir.stripOffsets = tiffReadUints(data, bo, bigTIFF, e)
		case tiffTagOrientation:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok && v >= 1 && v <= 8 {
				dir.orientation = int(v)
			}
		case tiffTagSamplesPerPix:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok && v > 0 {
				dir.samplesPerPix = int(v)
			}
		case tiffTagRowsPerStrip:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok && v > 0 {
				dir.rowsPerStrip = int(v)
			}
		case tiffTagStripCounts:
			dir.stripCounts = tiffReadUints(data, bo, bigTIFF, e)
		case tiffTagXResolution:
			if v, ok := tiffReadRational(data, bo, bigTIFF, e); ok {
				dir.xRes = v
			}
		case tiffTagYResolution:
			if v, ok := tiffReadRational(data, bo, bigTIFF, e); ok {
				dir.yRes = v
			}
		case tiffTagPlanarConfig:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.planarConfig = uint32(v)
			}
		case tiffTagResUnit:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.resUnit = uint16(v)
			}
		case tiffTagPredictor:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.predictor = uint32(v)
			}
		case tiffTagColorMap:
			vals := tiffReadUints(data, bo, bigTIFF, e)
			dir.colorMap = make([]uint16, len(vals))
			for j, v := range vals {
				dir.colorMap[j] = uint16(v)
			}
		case tiffTagTileWidth:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.tileWidth = int(v)
			}
		case tiffTagTileLength:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.tileLength = int(v)
			}
		case tiffTagTileOffsets:
			dir.tileOffsets = tiffReadUints(data, bo, bigTIFF, e)
		case tiffTagTileCounts:
			dir.tileCounts = tiffReadUints(data, bo, bigTIFF, e)
		case tiffTagExtraSamples:
			vals := tiffReadUints(data, bo, bigTIFF, e)
			dir.extraSamples = make([]uint16, len(vals))
			for j, v := range vals {
				dir.extraSamples[j] = uint16(v)
			}
		}
	}
	nextOffPos := pos + count*entrySize
	if bigTIFF {
		if nextOffPos+8 <= n {
			dir.nextIFD = bo.Uint64(data[nextOffPos : nextOffPos+8])
		}
	} else if nextOffPos+4 <= n {
		dir.nextIFD = uint64(bo.Uint32(data[nextOffPos : nextOffPos+4]))
	}
	if dir.rowsPerStrip <= 0 || dir.rowsPerStrip > dir.height {
		dir.rowsPerStrip = dir.height
	}
	if dir.width <= 0 || dir.height <= 0 {
		return nil, fmt.Errorf("missing tiff dimensions")
	}
	return dir, nil
}

// tiffEntryBytes 返回TIFF条目值区域的原始字节切片
// 入参: data TIFF原始字节切片, bo 字节序, bigTIFF 是否为BigTIFF格式, e 单个Tag目录项
// 返回: []byte 条目值字节切片, bool 是否合法可读
func tiffEntryBytes(data []byte, bo binary.ByteOrder, bigTIFF bool, e tiffEntry) ([]byte, bool) {
	if int(e.typ) >= len(tiffFieldTypeSize) || tiffFieldTypeSize[e.typ] == 0 {
		return nil, false
	}
	elemSize := tiffFieldTypeSize[e.typ]
	if e.count == 0 || e.count > (1<<28)/elemSize {
		return nil, false
	}
	total := e.count * elemSize
	inlineCap := uint64(4)
	if bigTIFF {
		inlineCap = 8
	}
	if total <= inlineCap {
		return e.raw[:total], true
	}
	var valOff uint64
	if bigTIFF {
		valOff = bo.Uint64(e.raw[:8])
	} else {
		valOff = uint64(bo.Uint32(e.raw[:4]))
	}
	if valOff > uint64(len(data)) || total > uint64(len(data))-valOff {
		return nil, false
	}
	return data[valOff : valOff+total], true
}

// tiffReadUints 将TIFF条目的整数数组字段解析为uint64切片
// 入参: data TIFF原始字节切片, bo 字节序, bigTIFF 是否为BigTIFF格式, e 单个Tag目录项
// 返回: []uint64 解析后的无符号整数切片
func tiffReadUints(data []byte, bo binary.ByteOrder, bigTIFF bool, e tiffEntry) []uint64 {
	raw, ok := tiffEntryBytes(data, bo, bigTIFF, e)
	if !ok {
		return nil
	}
	out := make([]uint64, 0, e.count)
	switch e.typ {
	case 1, 6, 7:
		for i := uint64(0); i < e.count; i++ {
			out = append(out, uint64(raw[i]))
		}
	case 3, 8:
		for i := uint64(0); i < e.count; i++ {
			out = append(out, uint64(bo.Uint16(raw[i*2:i*2+2])))
		}
	case 4, 9, 13:
		for i := uint64(0); i < e.count; i++ {
			out = append(out, uint64(bo.Uint32(raw[i*4:i*4+4])))
		}
	case 16, 17, 18:
		for i := uint64(0); i < e.count; i++ {
			out = append(out, bo.Uint64(raw[i*8:i*8+8]))
		}
	}
	return out
}

// tiffReadUint 读取TIFF条目的单个无符号整数值
// 入参: data TIFF原始字节切片, bo 字节序, bigTIFF 是否为BigTIFF格式, e 单个Tag目录项
// 返回: uint64 首元素整数值, bool 是否读取成功
func tiffReadUint(data []byte, bo binary.ByteOrder, bigTIFF bool, e tiffEntry) (uint64, bool) {
	vals := tiffReadUints(data, bo, bigTIFF, e)
	if len(vals) == 0 {
		return 0, false
	}
	return vals[0], true
}

// tiffReadRational 读取TIFF有理数Tag并转换为float64
// 入参: data TIFF原始字节切片, bo 字节序, bigTIFF 是否为BigTIFF格式, e 单个Tag目录项
// 返回: float64 有理数浮点值, bool 是否读取成功
func tiffReadRational(data []byte, bo binary.ByteOrder, bigTIFF bool, e tiffEntry) (float64, bool) {
	if e.typ != 5 && e.typ != 10 {
		return 0, false
	}
	raw, ok := tiffEntryBytes(data, bo, bigTIFF, e)
	if !ok || len(raw) < 8 {
		return 0, false
	}
	if e.typ == 10 {
		num := int32(bo.Uint32(raw[0:4]))
		den := int32(bo.Uint32(raw[4:8]))
		if den == 0 {
			return 0, false
		}
		return float64(num) / float64(den), true
	}
	num := bo.Uint32(raw[0:4])
	den := bo.Uint32(raw[4:8])
	if den == 0 {
		return 0, false
	}
	return float64(num) / float64(den), true
}

// decompressTIFFChunk 按TIFF压缩算法解压单个条带或瓦片载荷
// 入参: comp TIFF压缩算法编号, src 压缩载荷字节切片, expectedLen 预期解压字节长度
// 返回: []byte 解压后的字节切片, error 解压或不支持算法错误
func decompressTIFFChunk(comp uint32, src []byte, expectedLen int) ([]byte, error) {
	switch comp {
	case tiffCompNone:
		return bytes.Clone(src), nil
	case tiffCompPackBits:
		return decodeTIFFPackBits(src, expectedLen), nil
	case tiffCompLZW:
		return decodeTIFFLZW(src, expectedLen)
	case tiffCompDeflate, tiffCompOldDeflate:
		zr, err := zlib.NewReader(bytes.NewReader(src))
		if err == nil {
			out, rerr := io.ReadAll(zr)
			_ = zr.Close()
			if rerr == nil {
				return out, nil
			}
		}
		fr := flate.NewReader(bytes.NewReader(src))
		out, ferr := io.ReadAll(fr)
		_ = fr.Close()
		if ferr != nil {
			return nil, ferr
		}
		return out, nil
	default:
		return nil, fmt.Errorf("unsupported tiff compression %d", comp)
	}
}

// decodeTIFFPackBits 执行TIFF PackBits游程解码
// 入参: src PackBits压缩字节切片, expectedLen 预期解码字节长度
// 返回: []byte 解码后的字节切片
func decodeTIFFPackBits(src []byte, expectedLen int) []byte {
	capHint := expectedLen
	if capHint <= 0 || capHint > 64<<20 {
		capHint = len(src) * 2
	}
	out := make([]byte, 0, capHint)
	for i := 0; i < len(src); {
		n := int(int8(src[i]))
		i++
		if n >= 0 {
			cnt := n + 1
			if i+cnt > len(src) {
				cnt = len(src) - i
			}
			out = append(out, src[i:i+cnt]...)
			i += cnt
		} else if n != -128 {
			if i >= len(src) {
				break
			}
			val := src[i]
			i++
			cnt := 1 - n
			for k := 0; k < cnt; k++ {
				out = append(out, val)
			}
		}
		if expectedLen > 0 && len(out) >= expectedLen {
			break
		}
	}
	return out
}

// decodeTIFFLZW 执行TIFF 6.0标准MSB-first含EarlyChange规则的LZW解码
// 入参: src LZW压缩字节切片, expectedLen 预期解码字节长度
// 返回: []byte 解码后的字节切片, error 非法码字错误
func decodeTIFFLZW(src []byte, expectedLen int) ([]byte, error) {
	capHint := expectedLen
	if capHint <= 0 || capHint > 64<<20 {
		capHint = len(src) * 3
	}
	out := make([]byte, 0, capHint)
	var prefix [4096]int16
	var suffix [4096]byte
	var firstChar [4096]byte
	var stack [4096]byte
	for i := 0; i < 256; i++ {
		prefix[i] = -1
		suffix[i] = byte(i)
		firstChar[i] = byte(i)
	}
	bitBuf := uint64(0)
	bitCnt := uint(0)
	srcPos := 0
	readCode := func(width uint) (int, bool) {
		for bitCnt < width {
			if srcPos >= len(src) {
				return 0, false
			}
			bitBuf = (bitBuf << 8) | uint64(src[srcPos])
			srcPos++
			bitCnt += 8
		}
		bitCnt -= width
		code := int((bitBuf >> bitCnt) & ((1 << width) - 1))
		return code, true
	}
	codeLen := uint(9)
	nextCode := 258
	prevCode := -1
	for {
		code, ok := readCode(codeLen)
		if !ok {
			break
		}
		if code == 257 {
			break
		}
		if code == 256 {
			codeLen = 9
			nextCode = 258
			prevCode = -1
			continue
		}
		if prevCode < 0 {
			if code >= 256 {
				return nil, fmt.Errorf("invalid tiff lzw initial code %d", code)
			}
			out = append(out, byte(code))
			prevCode = code
			continue
		}
		var cur int
		sp := 0
		var fc byte
		if code < nextCode {
			cur = code
			fc = firstChar[code]
		} else if code == nextCode {
			cur = prevCode
			fc = firstChar[prevCode]
			stack[sp] = fc
			sp++
		} else {
			return nil, fmt.Errorf("invalid tiff lzw code %d", code)
		}
		for cur >= 0 && sp < len(stack) {
			stack[sp] = suffix[cur]
			sp++
			cur = int(prefix[cur])
		}
		for sp > 0 {
			sp--
			out = append(out, stack[sp])
		}
		if nextCode < 4096 {
			prefix[nextCode] = int16(prevCode)
			suffix[nextCode] = fc
			firstChar[nextCode] = firstChar[prevCode]
			nextCode++
			if nextCode == (1<<codeLen)-1 && codeLen < 12 {
				codeLen++
			}
		}
		prevCode = code
		if expectedLen > 0 && len(out) >= expectedLen {
			break
		}
	}
	return out, nil
}

// applyTIFFHorizontalPredictor 对单行像素执行TIFF Predictor=2水平差分逆还原
// 入参: buf 待原地还原的像素行缓冲区, width 图像或瓦片像素宽度, height 行数, samples 每像素通道数, bps 单通道位深, bo 字节序
func applyTIFFHorizontalPredictor(buf []byte, width, height, samples, bps int, bo binary.ByteOrder) {
	if samples <= 0 || width <= 1 {
		return
	}
	if bps == 8 {
		rowBytes := width * samples
		for y := 0; y < height; y++ {
			off := y * rowBytes
			if off+rowBytes > len(buf) {
				break
			}
			row := buf[off : off+rowBytes]
			for i := samples; i < rowBytes; i++ {
				row[i] += row[i-samples]
			}
		}
	} else if bps == 16 {
		rowBytes := width * samples * 2
		stride := samples * 2
		for y := 0; y < height; y++ {
			off := y * rowBytes
			if off+rowBytes > len(buf) {
				break
			}
			row := buf[off : off+rowBytes]
			for i := stride; i < rowBytes; i += 2 {
				prev := bo.Uint16(row[i-stride : i-stride+2])
				cur := bo.Uint16(row[i : i+2])
				bo.PutUint16(row[i:i+2], prev+cur)
			}
		}
	}
}

// reverseBitsSlice 对TIFF FillOrder=2的载荷字节逐字节执行位顺序反转
// 入参: buf 待原地反转比特顺序的字节切片
func reverseBitsSlice(buf []byte) {
	for i := range buf {
		buf[i] = bits.Reverse8(buf[i])
	}
}

// decodeTIFFStrips 解码Strip布局的TIFF图像到单平面或多平面原始字节缓冲
// 入参: data TIFF原始字节切片, dir 已解析的图像目录, bps 单通道位深
// 返回: [][]byte 解压并还原后的像素平面列表, error 解码或越界错误
func decodeTIFFStrips(data []byte, dir *tiffDir, bps int) ([][]byte, error) {
	if len(dir.stripOffsets) == 0 {
		return nil, fmt.Errorf("missing tiff strip offsets")
	}
	stripsPerPlane := (dir.height + dir.rowsPerStrip - 1) / dir.rowsPerStrip
	numPlanes := 1
	samplesPerPlane := dir.samplesPerPix
	if dir.planarConfig == tiffPlanarSeparate {
		numPlanes = dir.samplesPerPix
		samplesPerPlane = 1
	}
	rowBytes := (dir.width*samplesPerPlane*bps + 7) / 8
	planes := make([][]byte, numPlanes)
	for p := 0; p < numPlanes; p++ {
		planeBuf := make([]byte, rowBytes*dir.height)
		for s := 0; s < stripsPerPlane; s++ {
			idx := p*stripsPerPlane + s
			if idx >= len(dir.stripOffsets) {
				break
			}
			off := dir.stripOffsets[idx]
			if off > uint64(len(data)) {
				return nil, fmt.Errorf("tiff strip offset out of bounds")
			}
			rowsInStrip := dir.rowsPerStrip
			startRow := s * dir.rowsPerStrip
			if startRow+rowsInStrip > dir.height {
				rowsInStrip = dir.height - startRow
			}
			expected := rowsInStrip * rowBytes
			var count uint64
			if idx < len(dir.stripCounts) {
				count = dir.stripCounts[idx]
			} else {
				count = uint64(len(data)) - off
			}
			if count > uint64(len(data))-off {
				count = uint64(len(data)) - off
			}
			dec, err := decompressTIFFChunk(dir.compression, data[off:off+count], expected)
			if err != nil {
				return nil, err
			}
			if dir.fillOrder == 2 && bps < 8 {
				reverseBitsSlice(dec)
			}
			if dir.predictor == tiffPredHorizontal {
				applyTIFFHorizontalPredictor(dec, dir.width, rowsInStrip, samplesPerPlane, bps, dir.bo)
			}
			dstOff := startRow * rowBytes
			copyLen := expected
			if copyLen > len(dec) {
				copyLen = len(dec)
			}
			copy(planeBuf[dstOff:dstOff+copyLen], dec[:copyLen])
		}
		planes[p] = planeBuf
	}
	return planes, nil
}

// decodeTIFFTiles 解码Tile瓦片布局的TIFF图像到单平面或多平面原始字节缓冲
// 入参: data TIFF原始字节切片, dir 已解析的图像目录, bps 单通道位深
// 返回: [][]byte 解压并拼合后的像素平面列表, error 解码或越界错误
func decodeTIFFTiles(data []byte, dir *tiffDir, bps int) ([][]byte, error) {
	if len(dir.tileOffsets) == 0 {
		return nil, fmt.Errorf("missing tiff tile offsets")
	}
	tilesAcross := (dir.width + dir.tileWidth - 1) / dir.tileWidth
	tilesDown := (dir.height + dir.tileLength - 1) / dir.tileLength
	tilesPerPlane := tilesAcross * tilesDown
	numPlanes := 1
	samplesPerPlane := dir.samplesPerPix
	if dir.planarConfig == tiffPlanarSeparate {
		numPlanes = dir.samplesPerPix
		samplesPerPlane = 1
	}
	fullRowBytes := (dir.width*samplesPerPlane*bps + 7) / 8
	tileRowBytes := (dir.tileWidth*samplesPerPlane*bps + 7) / 8
	planes := make([][]byte, numPlanes)
	for p := 0; p < numPlanes; p++ {
		planeBuf := make([]byte, fullRowBytes*dir.height)
		for ty := 0; ty < tilesDown; ty++ {
			for tx := 0; tx < tilesAcross; tx++ {
				idx := p*tilesPerPlane + ty*tilesAcross + tx
				if idx >= len(dir.tileOffsets) {
					continue
				}
				off := dir.tileOffsets[idx]
				if off > uint64(len(data)) {
					return nil, fmt.Errorf("tiff tile offset out of bounds")
				}
				expected := dir.tileLength * tileRowBytes
				var count uint64
				if idx < len(dir.tileCounts) {
					count = dir.tileCounts[idx]
				} else {
					count = uint64(len(data)) - off
				}
				if count > uint64(len(data))-off {
					count = uint64(len(data)) - off
				}
				dec, err := decompressTIFFChunk(dir.compression, data[off:off+count], expected)
				if err != nil {
					return nil, err
				}
				if dir.fillOrder == 2 && bps < 8 {
					reverseBitsSlice(dec)
				}
				if dir.predictor == tiffPredHorizontal {
					applyTIFFHorizontalPredictor(dec, dir.tileWidth, dir.tileLength, samplesPerPlane, bps, dir.bo)
				}
				copyW := dir.tileWidth
				if tx*dir.tileWidth+copyW > dir.width {
					copyW = dir.width - tx*dir.tileWidth
				}
				copyH := dir.tileLength
				if ty*dir.tileLength+copyH > dir.height {
					copyH = dir.height - ty*dir.tileLength
				}
				for ry := 0; ry < copyH; ry++ {
					srcRowOff := ry * tileRowBytes
					dstY := ty*dir.tileLength + ry
					if bps >= 8 {
						bytesPerPx := samplesPerPlane * (bps / 8)
						dstOff := dstY*fullRowBytes + tx*dir.tileWidth*bytesPerPx
						copyN := copyW * bytesPerPx
						if srcRowOff+copyN <= len(dec) && dstOff+copyN <= len(planeBuf) {
							copy(planeBuf[dstOff:dstOff+copyN], dec[srcRowOff:srcRowOff+copyN])
						}
					} else {
						for rx := 0; rx < copyW; rx++ {
							sample := tiffReadSubByteSample(dec[srcRowOff:], rx*samplesPerPlane, bps)
							tiffWriteSubByteSample(planeBuf[dstY*fullRowBytes:], (tx*dir.tileWidth+rx)*samplesPerPlane, bps, sample)
						}
					}
				}
			}
		}
		planes[p] = planeBuf
	}
	return planes, nil
}

// tiffReadSubByteSample 从行缓冲读取1位或4位像素采样值
// 入参: row 扫描行字节切片, idx 行内采样索引, bps 单通道位深（1或4）
// 返回: uint16 读取到的采样值
func tiffReadSubByteSample(row []byte, idx, bps int) uint16 {
	if bps == 1 {
		bi := idx >> 3
		if bi >= len(row) {
			return 0
		}
		return uint16((row[bi] >> uint(7-(idx&7))) & 1)
	}
	bi := idx >> 1
	if bi >= len(row) {
		return 0
	}
	if idx&1 == 0 {
		return uint16(row[bi] >> 4)
	}
	return uint16(row[bi] & 0x0F)
}

// tiffWriteSubByteSample 向行缓冲写入1位或4位像素采样值
// 入参: row 目标扫描行字节切片, idx 行内采样索引, bps 单通道位深（1或4）, val 待写入采样值
func tiffWriteSubByteSample(row []byte, idx, bps int, val uint16) {
	if bps == 1 {
		bi := idx >> 3
		if bi >= len(row) {
			return
		}
		shift := uint(7 - (idx & 7))
		row[bi] = (row[bi] &^ (1 << shift)) | (byte(val&1) << shift)
		return
	}
	bi := idx >> 1
	if bi >= len(row) {
		return
	}
	if idx&1 == 0 {
		row[bi] = (row[bi] & 0x0F) | (byte(val&0x0F) << 4)
	} else {
		row[bi] = (row[bi] & 0xF0) | byte(val&0x0F)
	}
}

// tiffSampleToByte 将1/4/8/16位无符号采样值线性缩放至0-255
// 入参: v 原始采样值, bps 单通道位深
// 返回: uint8 映射后的8位通道值
func tiffSampleToByte(v uint16, bps int) uint8 {
	switch bps {
	case 1:
		if v != 0 {
			return 255
		}
		return 0
	case 4:
		return uint8((v & 0x0F) * 17)
	case 8:
		return uint8(v)
	default:
		return uint8(v >> 8)
	}
}

// tiffReadSample 从单平面或多平面缓冲中读取坐标(x,y)的第c通道采样值
// 入参: planes 像素平面列表, planarConfig 平面排列配置, width 图像像素宽度, samplesPerPix 每像素通道数, bps 单通道位深, bo 字节序, x 像素横坐标, y 像素纵坐标, c 通道索引
// 返回: uint16 读取到的原始通道采样值
func tiffReadSample(planes [][]byte, planarConfig uint32, width, samplesPerPix, bps int, bo binary.ByteOrder, x, y, c int) uint16 {
	var plane []byte
	var sampleIdx int
	var rowBytes int
	if planarConfig == tiffPlanarSeparate {
		if c >= len(planes) {
			return 0
		}
		plane = planes[c]
		sampleIdx = x
		rowBytes = (width*bps + 7) / 8
	} else {
		plane = planes[0]
		sampleIdx = x*samplesPerPix + c
		rowBytes = (width*samplesPerPix*bps + 7) / 8
	}
	rowOff := y * rowBytes
	if rowOff >= len(plane) {
		return 0
	}
	row := plane[rowOff:]
	switch bps {
	case 1, 4:
		return tiffReadSubByteSample(row, sampleIdx, bps)
	case 8:
		if sampleIdx >= len(row) {
			return 0
		}
		return uint16(row[sampleIdx])
	case 16:
		off := sampleIdx * 2
		if off+2 > len(row) {
			return 0
		}
		return bo.Uint16(row[off : off+2])
	}
	return 0
}

// renderTIFFPixels 将解压后的TIFF平面像素按色彩空间与Alpha模式转换为预乘*image.RGBA
// 入参: dir 已解析的图像目录, bps 单通道位深, planes 解压后的像素平面列表
// 返回: *stdimg.RGBA 渲染后的预乘RGBA图像, error 色彩空间或通道数错误
func renderTIFFPixels(dir *tiffDir, bps int, planes [][]byte) (*stdimg.RGBA, error) {
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, dir.width, dir.height))
	var palR, palG, palB []uint8
	if dir.photometric == tiffPhotoPalette {
		palSize := 1 << bps
		if len(dir.colorMap) < palSize*3 {
			return nil, fmt.Errorf("truncated tiff color map")
		}
		shift8 := false
		for _, v := range dir.colorMap[:palSize*3] {
			if v > 255 {
				shift8 = true
				break
			}
		}
		palR = make([]uint8, palSize)
		palG = make([]uint8, palSize)
		palB = make([]uint8, palSize)
		for i := 0; i < palSize; i++ {
			rv, gv, bv := dir.colorMap[i], dir.colorMap[palSize+i], dir.colorMap[palSize*2+i]
			if shift8 {
				palR[i], palG[i], palB[i] = uint8(rv>>8), uint8(gv>>8), uint8(bv>>8)
			} else {
				palR[i], palG[i], palB[i] = uint8(rv), uint8(gv), uint8(bv)
			}
		}
	}
	premulAlpha := len(dir.extraSamples) > 0 && dir.extraSamples[0] == 1
	for y := 0; y < dir.height; y++ {
		dstRow := dst.Pix[y*dst.Stride:]
		for x := 0; x < dir.width; x++ {
			var r, g, b, a uint8
			a = 255
			switch dir.photometric {
			case tiffPhotoWhiteIsZero, tiffPhotoBlackIsZero:
				v := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 0), bps)
				if dir.photometric == tiffPhotoWhiteIsZero {
					v = 255 - v
				}
				r, g, b = v, v, v
				if dir.samplesPerPix >= 2 {
					a = tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 1), bps)
					if !premulAlpha {
						r, g, b = premulByte(r, a), premulByte(g, a), premulByte(b, a)
					}
				}
			case tiffPhotoRGB:
				if dir.samplesPerPix < 3 {
					return nil, fmt.Errorf("invalid tiff rgb samples %d", dir.samplesPerPix)
				}
				r = tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 0), bps)
				g = tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 1), bps)
				b = tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 2), bps)
				if dir.samplesPerPix >= 4 {
					a = tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 3), bps)
					if !premulAlpha {
						r, g, b = premulByte(r, a), premulByte(g, a), premulByte(b, a)
					}
				}
			case tiffPhotoPalette:
				idx := int(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 0))
				if idx < len(palR) {
					r, g, b = palR[idx], palG[idx], palB[idx]
				}
				if dir.samplesPerPix >= 2 {
					a = tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 1), bps)
					if !premulAlpha {
						r, g, b = premulByte(r, a), premulByte(g, a), premulByte(b, a)
					}
				}
			case tiffPhotoCMYK:
				if dir.samplesPerPix < 4 {
					return nil, fmt.Errorf("invalid tiff cmyk samples %d", dir.samplesPerPix)
				}
				c := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 0), bps)
				m := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 1), bps)
				yv := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 2), bps)
				k := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 3), bps)
				r, g, b = cmykPixelToSRGB(c, m, yv, k)
				if dir.samplesPerPix >= 5 {
					a = tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, dir.width, dir.samplesPerPix, bps, dir.bo, x, y, 4), bps)
					if !premulAlpha {
						r, g, b = premulByte(r, a), premulByte(g, a), premulByte(b, a)
					}
				}
			default:
				return nil, fmt.Errorf("unsupported tiff photometric %d", dir.photometric)
			}
			o := x * 4
			dstRow[o], dstRow[o+1], dstRow[o+2], dstRow[o+3] = r, g, b, a
		}
	}
	return dst, nil
}
