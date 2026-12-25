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
	"math"
	"math/bits"
	"slices"
)

// TIFF压缩算法、色彩空间、预测器、Tag编号与IFD防护上限常量
const (
	tiffCompNone           = 1
	tiffCompLZW            = 5
	tiffCompDeflate        = 8
	tiffCompOldDeflate     = 32946
	tiffCompPackBits       = 32773
	tiffPhotoWhiteIsZero   = 0
	tiffPhotoBlackIsZero   = 1
	tiffPhotoRGB           = 2
	tiffPhotoPalette       = 3
	tiffPhotoCMYK          = 5
	tiffPlanarChunky       = 1
	tiffPlanarSeparate     = 2
	tiffPredNone           = 1
	tiffPredHorizontal     = 2
	tiffTagSubfileType     = 254
	tiffTagImageWidth      = 256
	tiffTagImageLength     = 257
	tiffTagBitsPerSample   = 258
	tiffTagCompression     = 259
	tiffTagPhotometric     = 262
	tiffTagFillOrder       = 266
	tiffTagStripOffsets    = 273
	tiffTagOrientation     = 274
	tiffTagSamplesPerPix   = 277
	tiffTagRowsPerStrip    = 278
	tiffTagStripCounts     = 279
	tiffTagXResolution     = 282
	tiffTagYResolution     = 283
	tiffTagPlanarConfig    = 284
	tiffTagResUnit         = 296
	tiffTagPredictor       = 317
	tiffTagColorMap        = 320
	tiffTagTileWidth       = 322
	tiffTagTileLength      = 323
	tiffTagTileOffsets     = 324
	tiffTagTileCounts      = 325
	tiffTagExtraSamples    = 338
	maxTIFFIFDCount        = 1024
	maxTIFFEntryCount      = 65536
	maxTIFFTotalEntries    = 65536
	maxTIFFColorMapEntries = 196608
	maxTIFFArrayElems      = 1 << 20
	maxTIFFTotalArrayElems = 2 << 20
	maxTIFFSamplesPerPix   = 64
	maxTIFFTilePixels      = uint64(16) << 20
	maxTIFFTileBytes       = uint64(64) << 20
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
	if err := checkDecodeDimensions(dir.width, dir.height); err != nil {
		return nil, Info{}, err
	}
	if (dir.tileWidth > 0) != (dir.tileLength > 0) {
		return nil, Info{}, fmt.Errorf("invalid tiff tile dimensions")
	}
	if dir.samplesPerPix <= 0 {
		dir.samplesPerPix = 1
	}
	if dir.samplesPerPix > maxTIFFSamplesPerPix {
		return nil, Info{}, fmt.Errorf("tiff samples per pixel exceeds limit")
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
	remEntries := maxTIFFTotalEntries
	remArrayElems := uint64(maxTIFFTotalArrayElems)
	for off, steps := firstOff, 0; off != 0 && steps < maxTIFFIFDCount; steps++ {
		if seen[off] {
			break
		}
		seen[off] = true
		d, err := parseTIFFDirAt(data, bo, bigTIFF, off, &remEntries, &remArrayElems)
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

// tiffKnownTagBit 返回已支持TIFF Tag对应的去重位掩码，未知Tag返回0
// 入参: tag TIFF目录项Tag编号
// 返回: uint32 单比特掩码
func tiffKnownTagBit(tag uint16) uint32 {
	switch tag {
	case tiffTagSubfileType:
		return 1 << 0
	case tiffTagImageWidth:
		return 1 << 1
	case tiffTagImageLength:
		return 1 << 2
	case tiffTagBitsPerSample:
		return 1 << 3
	case tiffTagCompression:
		return 1 << 4
	case tiffTagPhotometric:
		return 1 << 5
	case tiffTagFillOrder:
		return 1 << 6
	case tiffTagStripOffsets:
		return 1 << 7
	case tiffTagOrientation:
		return 1 << 8
	case tiffTagSamplesPerPix:
		return 1 << 9
	case tiffTagRowsPerStrip:
		return 1 << 10
	case tiffTagStripCounts:
		return 1 << 11
	case tiffTagXResolution:
		return 1 << 12
	case tiffTagYResolution:
		return 1 << 13
	case tiffTagPlanarConfig:
		return 1 << 14
	case tiffTagResUnit:
		return 1 << 15
	case tiffTagPredictor:
		return 1 << 16
	case tiffTagColorMap:
		return 1 << 17
	case tiffTagTileWidth:
		return 1 << 18
	case tiffTagTileLength:
		return 1 << 19
	case tiffTagTileOffsets:
		return 1 << 20
	case tiffTagTileCounts:
		return 1 << 21
	case tiffTagExtraSamples:
		return 1 << 22
	default:
		return 0
	}
}

// tiffIsIntType 判断TIFF字段类型是否为可解析的整数类型
// 入参: typ TIFF字段类型编号
// 返回: bool 是否为整数类型
func tiffIsIntType(typ uint16) bool {
	switch typ {
	case 1, 3, 4, 6, 7, 8, 9, 13, 16, 17, 18:
		return true
	default:
		return false
	}
}

// parseTIFFDirAt 在指定偏移解析单个Classic TIFF或BigTIFF IFD目录
// 入参: data TIFF原始字节切片, bo 字节序, bigTIFF 是否为BigTIFF格式, off IFD起始字节偏移, remEntries 剩余允许解析条目预算指针, remArrayElems 剩余允许读取数组元素预算指针
// 返回: *tiffDir 解析后的图像目录结构, error 目录截断或非法错误
func parseTIFFDirAt(data []byte, bo binary.ByteOrder, bigTIFF bool, off uint64, remEntries *int, remArrayElems *uint64) (*tiffDir, error) {
	n := uint64(len(data))
	var count uint64
	var pos uint64
	entrySize := uint64(12)
	if bigTIFF {
		entrySize = 20
		if off > n || n-off < 8 {
			return nil, fmt.Errorf("truncated bigtiff ifd")
		}
		count = bo.Uint64(data[off : off+8])
		pos = off + 8
	} else {
		if off > n || n-off < 2 {
			return nil, fmt.Errorf("truncated tiff ifd")
		}
		count = uint64(bo.Uint16(data[off : off+2]))
		pos = off + 2
	}
	if count > maxTIFFEntryCount || count*entrySize > n-pos {
		return nil, fmt.Errorf("invalid tiff ifd entry count")
	}
	if int(count) > *remEntries {
		return nil, fmt.Errorf("tiff ifd entry count exceeds limit")
	}
	*remEntries -= int(count)
	dir := &tiffDir{
		bo:            bo,
		compression:   tiffCompNone,
		fillOrder:     1,
		orientation:   1,
		samplesPerPix: 1,
		planarConfig:  tiffPlanarChunky,
		predictor:     tiffPredNone,
		resUnit:       2,
	}
	var rawRowsPerStrip uint64
	var seenTags uint32
	for i := uint64(0); i < count; i++ {
		eOff := pos + i*entrySize
		var e tiffEntry
		e.tag = bo.Uint16(data[eOff : eOff+2])
		tagBit := tiffKnownTagBit(e.tag)
		if tagBit == 0 || seenTags&tagBit != 0 {
			continue
		}
		seenTags |= tagBit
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
				if v == 0 || v > uint64(math.MaxInt) {
					return nil, fmt.Errorf("invalid tiff dimensions")
				}
				dir.width = int(v)
			}
		case tiffTagImageLength:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				if v == 0 || v > uint64(math.MaxInt) {
					return nil, fmt.Errorf("invalid tiff dimensions")
				}
				dir.height = int(v)
			}
		case tiffTagBitsPerSample:
			vals, err := tiffReadUint16s(data, bo, bigTIFF, e, maxTIFFEntryCount, remArrayElems)
			if err != nil {
				return nil, err
			}
			dir.bitsPerSample = vals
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
			vals, err := tiffReadUints(data, bo, bigTIFF, e, maxTIFFArrayElems, remArrayElems)
			if err != nil {
				return nil, err
			}
			dir.stripOffsets = vals
		case tiffTagOrientation:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok && v >= 1 && v <= 8 {
				dir.orientation = int(v)
			}
		case tiffTagSamplesPerPix:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				if v == 0 || v > uint64(math.MaxInt) {
					return nil, fmt.Errorf("invalid tiff samples per pixel")
				}
				dir.samplesPerPix = int(v)
			}
		case tiffTagRowsPerStrip:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok && v > 0 {
				rawRowsPerStrip = v
			}
		case tiffTagStripCounts:
			vals, err := tiffReadUints(data, bo, bigTIFF, e, maxTIFFArrayElems, remArrayElems)
			if err != nil {
				return nil, err
			}
			dir.stripCounts = vals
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
			vals, err := tiffReadUint16s(data, bo, bigTIFF, e, maxTIFFColorMapEntries, remArrayElems)
			if err != nil {
				return nil, err
			}
			dir.colorMap = vals
		case tiffTagTileWidth:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				if v == 0 || v > uint64(math.MaxInt) {
					return nil, fmt.Errorf("invalid tiff tile dimensions")
				}
				dir.tileWidth = int(v)
			}
		case tiffTagTileLength:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				if v == 0 || v > uint64(math.MaxInt) {
					return nil, fmt.Errorf("invalid tiff tile dimensions")
				}
				dir.tileLength = int(v)
			}
		case tiffTagTileOffsets:
			vals, err := tiffReadUints(data, bo, bigTIFF, e, maxTIFFArrayElems, remArrayElems)
			if err != nil {
				return nil, err
			}
			dir.tileOffsets = vals
		case tiffTagTileCounts:
			vals, err := tiffReadUints(data, bo, bigTIFF, e, maxTIFFArrayElems, remArrayElems)
			if err != nil {
				return nil, err
			}
			dir.tileCounts = vals
		case tiffTagExtraSamples:
			vals, err := tiffReadUint16s(data, bo, bigTIFF, e, maxTIFFEntryCount, remArrayElems)
			if err != nil {
				return nil, err
			}
			dir.extraSamples = vals
		}
	}
	nextOffPos := pos + count*entrySize
	if bigTIFF {
		if n-nextOffPos >= 8 {
			dir.nextIFD = bo.Uint64(data[nextOffPos : nextOffPos+8])
		}
	} else if n-nextOffPos >= 4 {
		dir.nextIFD = uint64(bo.Uint32(data[nextOffPos : nextOffPos+4]))
	}
	if dir.width <= 0 || dir.height <= 0 {
		return nil, fmt.Errorf("missing tiff dimensions")
	}
	if rawRowsPerStrip == 0 || rawRowsPerStrip > uint64(dir.height) {
		dir.rowsPerStrip = dir.height
	} else {
		dir.rowsPerStrip = int(rawRowsPerStrip)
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

// tiffReadUints 将TIFF条目的整数数组字段解析为uint64切片并受单项与全局元素预算约束
// 入参: data TIFF原始字节切片, bo 字节序, bigTIFF 是否为BigTIFF格式, e 单个Tag目录项, maxCount 单次允许读取的最大元素数, remElems 剩余全局数组元素预算指针
// 返回: []uint64 解析后的无符号整数切片, error 超预算或超限错误
func tiffReadUints(data []byte, bo binary.ByteOrder, bigTIFF bool, e tiffEntry, maxCount uint64, remElems *uint64) ([]uint64, error) {
	if !tiffIsIntType(e.typ) {
		return nil, nil
	}
	raw, ok := tiffEntryBytes(data, bo, bigTIFF, e)
	if !ok {
		return nil, nil
	}
	limit := uint64(math.MaxInt) / 8
	if maxCount > 0 && maxCount < limit {
		limit = maxCount
	}
	if e.count > limit {
		return nil, fmt.Errorf("tiff array count exceeds limit")
	}
	if remElems != nil {
		if e.count > *remElems {
			return nil, fmt.Errorf("tiff total array elements exceed limit")
		}
		*remElems -= e.count
	}
	n := int(e.count)
	out := make([]uint64, n)
	switch e.typ {
	case 1, 6, 7:
		for i := 0; i < n; i++ {
			out[i] = uint64(raw[i])
		}
	case 3, 8:
		for i := 0; i < n; i++ {
			out[i] = uint64(bo.Uint16(raw[i*2 : i*2+2]))
		}
	case 4, 9, 13:
		for i := 0; i < n; i++ {
			out[i] = uint64(bo.Uint32(raw[i*4 : i*4+4]))
		}
	case 16, 17, 18:
		for i := 0; i < n; i++ {
			out[i] = bo.Uint64(raw[i*8 : i*8+8])
		}
	}
	return out, nil
}

// tiffReadUint16s 将TIFF条目的整数数组字段直接解析为uint16切片并受单项与全局元素预算约束
// 入参: data TIFF原始字节切片, bo 字节序, bigTIFF 是否为BigTIFF格式, e 单个Tag目录项, maxCount 允许解析的最大元素数, remElems 剩余全局数组元素预算指针
// 返回: []uint16 解析后的16位无符号整数切片, error 超预算或超限错误
func tiffReadUint16s(data []byte, bo binary.ByteOrder, bigTIFF bool, e tiffEntry, maxCount uint64, remElems *uint64) ([]uint16, error) {
	if !tiffIsIntType(e.typ) {
		return nil, nil
	}
	raw, ok := tiffEntryBytes(data, bo, bigTIFF, e)
	if !ok {
		return nil, nil
	}
	limit := uint64(math.MaxInt) / 2
	if maxCount > 0 && maxCount < limit {
		limit = maxCount
	}
	if e.count > limit {
		return nil, fmt.Errorf("tiff array count exceeds limit")
	}
	if remElems != nil {
		if e.count > *remElems {
			return nil, fmt.Errorf("tiff total array elements exceed limit")
		}
		*remElems -= e.count
	}
	n := int(e.count)
	out := make([]uint16, n)
	switch e.typ {
	case 1, 6, 7:
		for i := 0; i < n; i++ {
			out[i] = uint16(raw[i])
		}
	case 3, 8:
		for i := 0; i < n; i++ {
			out[i] = bo.Uint16(raw[i*2 : i*2+2])
		}
	case 4, 9, 13:
		for i := 0; i < n; i++ {
			out[i] = uint16(bo.Uint32(raw[i*4 : i*4+4]))
		}
	case 16, 17, 18:
		for i := 0; i < n; i++ {
			out[i] = uint16(bo.Uint64(raw[i*8 : i*8+8]))
		}
	}
	return out, nil
}

// tiffReadUint 零分配读取TIFF条目的首元素无符号整数值
// 入参: data TIFF原始字节切片, bo 字节序, bigTIFF 是否为BigTIFF格式, e 单个Tag目录项
// 返回: uint64 首元素整数值, bool 是否读取成功
func tiffReadUint(data []byte, bo binary.ByteOrder, bigTIFF bool, e tiffEntry) (uint64, bool) {
	if int(e.typ) >= len(tiffFieldTypeSize) || tiffFieldTypeSize[e.typ] == 0 || e.count == 0 {
		return 0, false
	}
	elemSize := tiffFieldTypeSize[e.typ]
	if e.count > (1<<28)/elemSize {
		return 0, false
	}
	total := e.count * elemSize
	inlineCap := uint64(4)
	if bigTIFF {
		inlineCap = 8
	}
	isLE := bo == binary.LittleEndian
	var raw [8]byte
	if total <= inlineCap {
		raw = e.raw
	} else {
		var valOff uint64
		if bigTIFF {
			if isLE {
				valOff = binary.LittleEndian.Uint64(e.raw[:8])
			} else {
				valOff = binary.BigEndian.Uint64(e.raw[:8])
			}
		} else {
			if isLE {
				valOff = uint64(binary.LittleEndian.Uint32(e.raw[:4]))
			} else {
				valOff = uint64(binary.BigEndian.Uint32(e.raw[:4]))
			}
		}
		if valOff > uint64(len(data)) || total > uint64(len(data))-valOff {
			return 0, false
		}
		copy(raw[:elemSize], data[valOff:valOff+elemSize])
	}
	switch e.typ {
	case 1, 6, 7:
		return uint64(raw[0]), true
	case 3, 8:
		if isLE {
			return uint64(binary.LittleEndian.Uint16(raw[:2])), true
		}
		return uint64(binary.BigEndian.Uint16(raw[:2])), true
	case 4, 9, 13:
		if isLE {
			return uint64(binary.LittleEndian.Uint32(raw[:4])), true
		}
		return uint64(binary.BigEndian.Uint32(raw[:4])), true
	case 16, 17, 18:
		if isLE {
			return binary.LittleEndian.Uint64(raw[:8]), true
		}
		return binary.BigEndian.Uint64(raw[:8]), true
	default:
		return 0, false
	}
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

// readTIFFDeflateLimited 在预期长度上限内读取Deflate或Zlib解压数据并拦截解压炸弹
// 入参: r 解压读取器, expectedLen 预期最大解压字节数
// 返回: []byte 解压后的字节切片, bool 是否因超长被拦截, error 读取或超限错误
func readTIFFDeflateLimited(r io.Reader, expectedLen int) ([]byte, bool, error) {
	out, err := io.ReadAll(io.LimitReader(r, int64(expectedLen)+1))
	if err != nil {
		return nil, false, err
	}
	if len(out) > expectedLen {
		return nil, true, fmt.Errorf("tiff deflate chunk exceeds expected size")
	}
	return out, false, nil
}

// decompressTIFFChunk 按TIFF压缩算法解压单个条带或瓦片载荷
// 入参: comp TIFF压缩算法编号, src 压缩载荷字节切片, expectedLen 预期解压字节长度
// 返回: []byte 解压后的字节切片, error 解压或不支持算法错误
func decompressTIFFChunk(comp uint32, src []byte, expectedLen int) ([]byte, error) {
	if expectedLen <= 0 {
		return nil, fmt.Errorf("invalid tiff chunk length")
	}
	switch comp {
	case tiffCompNone:
		n := len(src)
		if n > expectedLen {
			n = expectedLen
		}
		return bytes.Clone(src[:n]), nil
	case tiffCompPackBits:
		return decodeTIFFPackBits(src, expectedLen), nil
	case tiffCompLZW:
		return decodeTIFFLZW(src, expectedLen)
	case tiffCompDeflate, tiffCompOldDeflate:
		zr, err := zlib.NewReader(bytes.NewReader(src))
		if err == nil {
			out, exceeded, rerr := readTIFFDeflateLimited(zr, expectedLen)
			_ = zr.Close()
			if rerr == nil || exceeded {
				return out, rerr
			}
		}
		fr := flate.NewReader(bytes.NewReader(src))
		out, _, ferr := readTIFFDeflateLimited(fr, expectedLen)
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
	capHint := len(src) * 2
	if capHint < 256 {
		capHint = 256
	}
	if expectedLen > 0 && capHint > expectedLen {
		capHint = expectedLen
	}
	if capHint > 1<<20 {
		capHint = 1 << 20
	}
	out := make([]byte, 0, capHint)
	for i := 0; i < len(src); {
		n := int(int8(src[i]))
		i++
		if n >= 0 {
			cnt := n + 1
			if cnt > len(src)-i {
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
			return out[:expectedLen]
		}
	}
	return out
}

// decodeTIFFLZW 执行TIFF 6.0标准MSB-first含EarlyChange规则的LZW解码
// 入参: src LZW压缩字节切片, expectedLen 预期解码字节长度
// 返回: []byte 解码后的字节切片, error 非法码字错误
func decodeTIFFLZW(src []byte, expectedLen int) ([]byte, error) {
	capHint := len(src) * 3
	if capHint < 256 {
		capHint = 256
	}
	if expectedLen > 0 && capHint > expectedLen {
		capHint = expectedLen
	}
	if capHint > 1<<20 {
		capHint = 1 << 20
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
			return out[:expectedLen], nil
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

// tiffCalcRowBytes 无溢出计算单行像素字节数
// 入参: width 行像素宽度, samples 单平面通道数, bps 单通道位深
// 返回: uint64 单行字节长度, bool 未溢出为true
func tiffCalcRowBytes(width, samples, bps int) (uint64, bool) {
	ws, ok := mulUint64(uint64(width), uint64(samples))
	if !ok {
		return 0, false
	}
	rowBits, ok := mulUint64(ws, uint64(bps))
	if !ok || rowBits > math.MaxUint64-7 {
		return 0, false
	}
	return (rowBits + 7) / 8, true
}

// tiffMaxExpandedBytes 计算压缩算法从给定输入字节数在数学上最多可展开的字节上界
// 入参: comp TIFF压缩算法编号, compBytes 压缩输入字节数
// 返回: uint64 理论最大展开字节上界
func tiffMaxExpandedBytes(comp uint32, compBytes uint64) uint64 {
	switch comp {
	case tiffCompNone:
		return compBytes
	case tiffCompPackBits:
		if v, ok := mulUint64(compBytes, 128); ok {
			return v
		}
		return math.MaxUint64
	case tiffCompDeflate, tiffCompOldDeflate:
		if v, ok := mulUint64(compBytes, 1032); ok && v <= math.MaxUint64-258 {
			return v + 258
		}
		return math.MaxUint64
	case tiffCompLZW:
		bits8, ok := mulUint64(compBytes, 8)
		if !ok {
			return math.MaxUint64
		}
		codes := bits8/9 + 1
		if codes <= 3838 {
			quad := codes * (codes + 3) / 2
			if minEst, ok2 := mulUint64(compBytes, 4); ok2 && minEst > quad {
				return minEst
			}
			return quad
		}
		if v, ok2 := mulUint64(compBytes, 2600); ok2 && v <= math.MaxUint64-4096 {
			return v + 4096
		}
		return math.MaxUint64
	default:
		return 0
	}
}

// checkTIFFChunksCapacity 校验条带或瓦片载荷无重叠偏移并评估理论解压容量上界
// 入参: data TIFF原始字节切片, comp TIFF压缩算法编号, offsets 块偏移列表, counts 块长度列表, maxIdx 有效块数量上限, needBytes 所需总解压输出字节数
// 返回: error 偏移越界、块区间重叠或载荷截断错误
func checkTIFFChunksCapacity(data []byte, comp uint32, offsets, counts []uint64, maxIdx, needBytes uint64) error {
	type chunkSpan struct {
		start uint64
		end   uint64
	}
	dataLen := uint64(len(data))
	spans := make([]chunkSpan, 0, maxIdx)
	hasCounts := len(counts) > 0
	for i := uint64(0); i < maxIdx; i++ {
		off := offsets[i]
		if off > dataLen {
			return fmt.Errorf("tiff chunk offset out of bounds")
		}
		if hasCounts {
			cnt := dataLen - off
			if i < uint64(len(counts)) && counts[i] < cnt {
				cnt = counts[i]
			}
			if cnt > 0 {
				spans = append(spans, chunkSpan{start: off, end: off + cnt})
			}
		} else if off < dataLen {
			spans = append(spans, chunkSpan{start: off, end: dataLen})
		}
	}
	if len(spans) > 1 {
		slices.SortFunc(spans, func(a, b chunkSpan) int {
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
		if hasCounts {
			for i := 1; i < len(spans); i++ {
				if spans[i].start < spans[i-1].end {
					return fmt.Errorf("overlapping tiff chunk offsets")
				}
			}
		} else {
			for i := 1; i < len(spans); i++ {
				if spans[i].start == spans[i-1].start {
					return fmt.Errorf("overlapping tiff chunk offsets")
				}
				spans[i-1].end = spans[i].start
			}
		}
	}
	if needBytes <= maxUncheckedAllocBytes {
		return nil
	}
	var capTotal uint64
	for _, sp := range spans {
		add := tiffMaxExpandedBytes(comp, sp.end-sp.start)
		if add >= needBytes || capTotal >= needBytes-add {
			return nil
		}
		capTotal += add
	}
	return fmt.Errorf("truncated tiff image data")
}

// decodeTIFFStrips 解码Strip布局的TIFF图像到单平面或多平面原始字节缓冲
// 入参: data TIFF原始字节切片, dir 已解析的图像目录, bps 单通道位深
// 返回: [][]byte 解压并还原后的像素平面列表, error 解码或越界错误
func decodeTIFFStrips(data []byte, dir *tiffDir, bps int) ([][]byte, error) {
	if len(dir.stripOffsets) == 0 {
		return nil, fmt.Errorf("missing tiff strip offsets")
	}
	stripsPerPlane64 := (uint64(dir.height) + uint64(dir.rowsPerStrip) - 1) / uint64(dir.rowsPerStrip)
	numPlanes := 1
	samplesPerPlane := dir.samplesPerPix
	if dir.planarConfig == tiffPlanarSeparate {
		numPlanes = dir.samplesPerPix
		samplesPerPlane = 1
	}
	totalStrips64, ok := mulUint64(uint64(numPlanes), stripsPerPlane64)
	if !ok {
		return nil, fmt.Errorf("tiff strip grid overflow")
	}
	rowBytes64, ok := tiffCalcRowBytes(dir.width, samplesPerPlane, bps)
	if !ok {
		return nil, fmt.Errorf("tiff row bytes overflow")
	}
	planeBytes64, ok := mulUint64(rowBytes64, uint64(dir.height))
	if !ok || planeBytes64 > maxDecodeAllocBytes || planeBytes64 > uint64(math.MaxInt) {
		return nil, fmt.Errorf("tiff plane size exceeds limit")
	}
	maxIdx := uint64(len(dir.stripOffsets))
	if totalStrips64 < maxIdx {
		maxIdx = totalStrips64
	}
	usedPlanes := int((maxIdx + stripsPerPlane64 - 1) / stripsPerPlane64)
	totalPlaneBytes64, ok := mulUint64(planeBytes64, uint64(usedPlanes))
	if !ok || totalPlaneBytes64 > maxDecodeAllocBytes {
		return nil, fmt.Errorf("tiff buffer size exceeds limit")
	}
	if err := checkTIFFChunksCapacity(data, dir.compression, dir.stripOffsets, dir.stripCounts, maxIdx, totalPlaneBytes64); err != nil {
		return nil, err
	}
	rowBytes := int(rowBytes64)
	planeBytes := int(planeBytes64)
	planes := make([][]byte, usedPlanes)
	for p := 0; p < usedPlanes; p++ {
		planes[p] = make([]byte, planeBytes)
	}
	dataLen := uint64(len(data))
	for idx64 := uint64(0); idx64 < maxIdx; idx64++ {
		p := int(idx64 / stripsPerPlane64)
		s := int(idx64 % stripsPerPlane64)
		off := dir.stripOffsets[idx64]
		if off > dataLen {
			return nil, fmt.Errorf("tiff strip offset out of bounds")
		}
		startRow := s * dir.rowsPerStrip
		rowsInStrip := dir.rowsPerStrip
		if rowsInStrip > dir.height-startRow {
			rowsInStrip = dir.height - startRow
		}
		expected := rowsInStrip * rowBytes
		count := dataLen - off
		if idx64 < uint64(len(dir.stripCounts)) && dir.stripCounts[idx64] < count {
			count = dir.stripCounts[idx64]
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
		copy(planes[p][dstOff:dstOff+copyLen], dec[:copyLen])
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
	tilesAcross64 := (uint64(dir.width) + uint64(dir.tileWidth) - 1) / uint64(dir.tileWidth)
	tilesDown64 := (uint64(dir.height) + uint64(dir.tileLength) - 1) / uint64(dir.tileLength)
	tilesPerPlane64, ok := mulUint64(tilesAcross64, tilesDown64)
	if !ok {
		return nil, fmt.Errorf("tiff tile grid overflow")
	}
	numPlanes := 1
	samplesPerPlane := dir.samplesPerPix
	if dir.planarConfig == tiffPlanarSeparate {
		numPlanes = dir.samplesPerPix
		samplesPerPlane = 1
	}
	totalTiles64, ok := mulUint64(uint64(numPlanes), tilesPerPlane64)
	if !ok {
		return nil, fmt.Errorf("tiff tile grid overflow")
	}
	tilePixels64, ok := mulUint64(uint64(dir.tileWidth), uint64(dir.tileLength))
	if !ok || tilePixels64 > maxTIFFTilePixels || tilePixels64 > maxDecodePixels {
		return nil, fmt.Errorf("tiff tile dimensions exceed limit")
	}
	fullRowBytes64, ok := tiffCalcRowBytes(dir.width, samplesPerPlane, bps)
	if !ok {
		return nil, fmt.Errorf("tiff row bytes overflow")
	}
	tileRowBytes64, ok := tiffCalcRowBytes(dir.tileWidth, samplesPerPlane, bps)
	if !ok {
		return nil, fmt.Errorf("tiff tile row bytes overflow")
	}
	tileBytes64, ok := mulUint64(uint64(dir.tileLength), tileRowBytes64)
	if !ok || tileBytes64 > maxTIFFTileBytes || tileBytes64 > maxDecodeAllocBytes || tileBytes64 > uint64(math.MaxInt) {
		return nil, fmt.Errorf("tiff tile size exceeds limit")
	}
	planeBytes64, ok := mulUint64(fullRowBytes64, uint64(dir.height))
	if !ok || planeBytes64 > maxDecodeAllocBytes || planeBytes64 > uint64(math.MaxInt) {
		return nil, fmt.Errorf("tiff plane size exceeds limit")
	}
	maxIdx := uint64(len(dir.tileOffsets))
	if totalTiles64 < maxIdx {
		maxIdx = totalTiles64
	}
	usedPlanes := int((maxIdx + tilesPerPlane64 - 1) / tilesPerPlane64)
	totalPlaneBytes64, ok := mulUint64(planeBytes64, uint64(usedPlanes))
	if !ok || totalPlaneBytes64 > maxDecodeAllocBytes {
		return nil, fmt.Errorf("tiff buffer size exceeds limit")
	}
	totalWorkBytes64, ok := mulUint64(tileBytes64, maxIdx)
	if !ok || totalWorkBytes64 > maxDecodeAllocBytes {
		return nil, fmt.Errorf("tiff tile decode workload exceeds limit")
	}
	needCapBytes := totalPlaneBytes64
	if totalWorkBytes64 > needCapBytes {
		needCapBytes = totalWorkBytes64
	}
	if err := checkTIFFChunksCapacity(data, dir.compression, dir.tileOffsets, dir.tileCounts, maxIdx, needCapBytes); err != nil {
		return nil, err
	}
	fullRowBytes := int(fullRowBytes64)
	tileRowBytes := int(tileRowBytes64)
	expected := int(tileBytes64)
	planeBytes := int(planeBytes64)
	planes := make([][]byte, usedPlanes)
	for p := 0; p < usedPlanes; p++ {
		planes[p] = make([]byte, planeBytes)
	}
	dataLen := uint64(len(data))
	for idx64 := uint64(0); idx64 < maxIdx; idx64++ {
		p := int(idx64 / tilesPerPlane64)
		rem := idx64 % tilesPerPlane64
		ty := int(rem / tilesAcross64)
		tx := int(rem % tilesAcross64)
		off := dir.tileOffsets[idx64]
		if off > dataLen {
			return nil, fmt.Errorf("tiff tile offset out of bounds")
		}
		count := dataLen - off
		if idx64 < uint64(len(dir.tileCounts)) && dir.tileCounts[idx64] < count {
			count = dir.tileCounts[idx64]
		}
		if tileBytes64 > maxUncheckedAllocBytes && tiffMaxExpandedBytes(dir.compression, count) < tileBytes64 {
			return nil, fmt.Errorf("truncated tiff tile data")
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
		if copyW > dir.width-tx*dir.tileWidth {
			copyW = dir.width - tx*dir.tileWidth
		}
		copyH := dir.tileLength
		if copyH > dir.height-ty*dir.tileLength {
			copyH = dir.height - ty*dir.tileLength
		}
		planeBuf := planes[p]
		for ry := 0; ry < copyH; ry++ {
			srcRowOff := ry * tileRowBytes
			dstY := ty*dir.tileLength + ry
			if bps >= 8 {
				bytesPerPx := samplesPerPlane * (bps / 8)
				dstOff := dstY*fullRowBytes + tx*dir.tileWidth*bytesPerPx
				copyN := copyW * bytesPerPx
				if srcRowOff <= len(dec) && copyN <= len(dec)-srcRowOff && dstOff <= len(planeBuf) && copyN <= len(planeBuf)-dstOff {
					copy(planeBuf[dstOff:dstOff+copyN], dec[srcRowOff:srcRowOff+copyN])
				}
			} else {
				if srcRowOff >= len(dec) {
					break
				}
				dstRowOff := dstY * fullRowBytes
				if dstRowOff >= len(planeBuf) {
					break
				}
				srcRow := dec[srcRowOff:]
				dstRow := planeBuf[dstRowOff:]
				srcSampleCount := copyW * samplesPerPlane
				dstSampleBase := tx * dir.tileWidth * samplesPerPlane
				for si := 0; si < srcSampleCount; si++ {
					sample := tiffReadSubByteSample(srcRow, si, bps)
					tiffWriteSubByteSample(dstRow, dstSampleBase+si, bps, sample)
				}
			}
		}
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
// 入参: planes 像素平面列表, planarConfig 平面排列配置, rowBytes 单平面行字节步长, samplesPerPix 每像素通道数, bps 单通道位深, bo 字节序, x 像素横坐标, y 像素纵坐标, c 通道索引
// 返回: uint16 读取到的原始通道采样值
func tiffReadSample(planes [][]byte, planarConfig uint32, rowBytes, samplesPerPix, bps int, bo binary.ByteOrder, x, y, c int) uint16 {
	var plane []byte
	var sampleIdx int
	if planarConfig == tiffPlanarSeparate {
		if c >= len(planes) {
			return 0
		}
		plane = planes[c]
		sampleIdx = x
	} else {
		if len(planes) == 0 {
			return 0
		}
		plane = planes[0]
		sampleIdx = x*samplesPerPix + c
	}
	rowOff := y * rowBytes
	if rowOff < 0 || rowOff >= len(plane) {
		return 0
	}
	row := plane[rowOff:]
	switch bps {
	case 1, 4:
		return tiffReadSubByteSample(row, sampleIdx, bps)
	case 8:
		if sampleIdx < 0 || sampleIdx >= len(row) {
			return 0
		}
		return uint16(row[sampleIdx])
	case 16:
		off := sampleIdx * 2
		if off < 0 || off+2 > len(row) {
			return 0
		}
		return bo.Uint16(row[off : off+2])
	}
	return 0
}

// cmykPremulToSRGB 将预乘Alpha的CMYK通道值转换为满足预乘不变式的sRGB分量
// 入参: c 预乘青色通道, m 预乘品红通道, y 预乘黄色通道, k 预乘黑色通道, a Alpha不透明度
// 返回: uint8 预乘红色通道, uint8 预乘绿色通道, uint8 预乘蓝色通道
func cmykPremulToSRGB(c, m, y, k, a uint8) (uint8, uint8, uint8) {
	if a == 0 {
		return 0, 0, 0
	}
	au := uint32(a)
	invK := au - min(uint32(k), au)
	r := uint8(((au-min(uint32(c), au))*invK + au/2) / au)
	g := uint8(((au-min(uint32(m), au))*invK + au/2) / au)
	b := uint8(((au-min(uint32(y), au))*invK + au/2) / au)
	return r, g, b
}

// renderTIFFPixels 将解压后的TIFF平面像素按色彩空间与Alpha模式转换为预乘*image.RGBA
// 入参: dir 已解析的图像目录, bps 单通道位深, planes 解压后的像素平面列表
// 返回: *stdimg.RGBA 渲染后的预乘RGBA图像, error 色彩空间或通道数错误
func renderTIFFPixels(dir *tiffDir, bps int, planes [][]byte) (*stdimg.RGBA, error) {
	baseSamples := 1
	switch dir.photometric {
	case tiffPhotoRGB:
		baseSamples = 3
	case tiffPhotoCMYK:
		baseSamples = 4
	case tiffPhotoWhiteIsZero, tiffPhotoBlackIsZero, tiffPhotoPalette:
		baseSamples = 1
	default:
		return nil, fmt.Errorf("unsupported tiff photometric %d", dir.photometric)
	}
	if dir.samplesPerPix < baseSamples {
		return nil, fmt.Errorf("invalid tiff samples %d", dir.samplesPerPix)
	}
	samplesPerPlane := dir.samplesPerPix
	if dir.planarConfig == tiffPlanarSeparate {
		samplesPerPlane = 1
	}
	rowBytes64, ok := tiffCalcRowBytes(dir.width, samplesPerPlane, bps)
	if !ok || rowBytes64 > uint64(math.MaxInt) {
		return nil, fmt.Errorf("tiff row bytes overflow")
	}
	rowBytes := int(rowBytes64)
	var palR, palG, palB []uint8
	if dir.photometric == tiffPhotoPalette {
		palSize := 1 << uint(bps)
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
	alphaChannel := -1
	premulAlpha := false
	if dir.samplesPerPix > baseSamples {
		if len(dir.extraSamples) == 0 {
			alphaChannel = baseSamples
		} else {
			for i, es := range dir.extraSamples {
				if baseSamples+i >= dir.samplesPerPix {
					break
				}
				if es == 1 || es == 2 {
					alphaChannel = baseSamples + i
					premulAlpha = es == 1
					break
				}
			}
		}
	}
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, dir.width, dir.height))
	for y := 0; y < dir.height; y++ {
		dstRow := dst.Pix[y*dst.Stride:]
		for x := 0; x < dir.width; x++ {
			var r, g, b uint8
			a := uint8(255)
			if alphaChannel >= 0 {
				a = tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, alphaChannel), bps)
			}
			switch dir.photometric {
			case tiffPhotoWhiteIsZero:
				v := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 0), bps)
				if alphaChannel >= 0 && premulAlpha {
					if v < a {
						u := a - v
						r, g, b = u, u, u
					}
				} else {
					u := 255 - v
					if alphaChannel >= 0 {
						u = premulByte(u, a)
					}
					r, g, b = u, u, u
				}
			case tiffPhotoBlackIsZero:
				v := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 0), bps)
				if alphaChannel >= 0 {
					if premulAlpha {
						if v > a {
							v = a
						}
					} else {
						v = premulByte(v, a)
					}
				}
				r, g, b = v, v, v
			case tiffPhotoRGB:
				r = tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 0), bps)
				g = tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 1), bps)
				b = tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 2), bps)
				if alphaChannel >= 0 {
					if premulAlpha {
						r, g, b = min(r, a), min(g, a), min(b, a)
					} else {
						r, g, b = premulByte(r, a), premulByte(g, a), premulByte(b, a)
					}
				}
			case tiffPhotoPalette:
				idx := int(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 0))
				if idx < len(palR) {
					r, g, b = palR[idx], palG[idx], palB[idx]
				}
				if alphaChannel >= 0 {
					if premulAlpha {
						r, g, b = min(r, a), min(g, a), min(b, a)
					} else {
						r, g, b = premulByte(r, a), premulByte(g, a), premulByte(b, a)
					}
				}
			case tiffPhotoCMYK:
				c := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 0), bps)
				m := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 1), bps)
				yv := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 2), bps)
				k := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 3), bps)
				if alphaChannel >= 0 && premulAlpha {
					r, g, b = cmykPremulToSRGB(c, m, yv, k, a)
				} else {
					r, g, b = cmykPixelToSRGB(c, m, yv, k)
					if alphaChannel >= 0 {
						r, g, b = premulByte(r, a), premulByte(g, a), premulByte(b, a)
					}
				}
			}
			o := x * 4
			dstRow[o], dstRow[o+1], dstRow[o+2], dstRow[o+3] = r, g, b, a
		}
	}
	return dst, nil
}
