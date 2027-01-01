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

package image

import (
	"bytes"
	"compress/flate"
	"compress/zlib"
	"encoding/binary"
	"fmt"
	stdimg "image"
	"image/color"
	"image/jpeg"
	"io"
	"math"
	"math/bits"
	"slices"
	"sync"
)

// TIFF压缩算法、色彩空间、预测器、Tag编号与IFD防护上限常量
const (
	tiffCompNone            = 1
	tiffCompCCITTRLE        = 2
	tiffCompCCITTGroup3     = 3
	tiffCompCCITTGroup4     = 4
	tiffCompLZW             = 5
	tiffCompJPEG            = 7
	tiffCompDeflate         = 8
	tiffCompOldDeflate      = 32946
	tiffCompPackBits        = 32773
	tiffPhotoWhiteIsZero    = 0
	tiffPhotoBlackIsZero    = 1
	tiffPhotoRGB            = 2
	tiffPhotoPalette        = 3
	tiffPhotoCMYK           = 5
	tiffPhotoYCbCr          = 6
	tiffPlanarChunky        = 1
	tiffPlanarSeparate      = 2
	tiffPredNone            = 1
	tiffPredHorizontal      = 2
	tiffPredFloat           = 3
	tiffTagSubfileType      = 254
	tiffTagImageWidth       = 256
	tiffTagImageLength      = 257
	tiffTagBitsPerSample    = 258
	tiffTagCompression      = 259
	tiffTagPhotometric      = 262
	tiffTagFillOrder        = 266
	tiffTagStripOffsets     = 273
	tiffTagOrientation      = 274
	tiffTagSamplesPerPix    = 277
	tiffTagRowsPerStrip     = 278
	tiffTagStripCounts      = 279
	tiffTagXResolution      = 282
	tiffTagYResolution      = 283
	tiffTagPlanarConfig     = 284
	tiffTagT4Options        = 292
	tiffTagT6Options        = 293
	tiffTagResUnit          = 296
	tiffTagPredictor        = 317
	tiffTagColorMap         = 320
	tiffTagTileWidth        = 322
	tiffTagTileLength       = 323
	tiffTagTileOffsets      = 324
	tiffTagTileCounts       = 325
	tiffTagExtraSamples     = 338
	tiffTagJPEGTables       = 347
	tiffTagYCbCrCoeffs      = 529
	tiffTagYCbCrSubSampling = 530
	ccittSymInternal        = -1
	ccittSymZeroPrefix      = -2
	ccittSymEOL             = -3
	ccittSymEOF             = -4
	ccittModePass           = 0
	ccittModeHoriz          = 1
	ccittModeV0             = 2
	ccittModeVR1            = 3
	ccittModeVR2            = 4
	ccittModeVR3            = 5
	ccittModeVL1            = 6
	ccittModeVL2            = 7
	ccittModeVL3            = 8
	maxTIFFIFDCount         = 1024
	maxTIFFEntryCount       = 65536
	maxTIFFTotalEntries     = 65536
	maxTIFFColorMapEntries  = 196608
	maxTIFFArrayElems       = 1 << 20
	maxTIFFTotalArrayElems  = 2 << 20
	maxTIFFSamplesPerPix    = 64
	maxTIFFTilePixels       = uint64(16) << 20
	maxTIFFTileBytes        = uint64(64) << 20
)

// tiffFieldTypeSize与CCITT霍夫曼解码树表定义
var (
	tiffFieldTypeSize = [19]uint64{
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
	ccittTablesOnce sync.Once
	ccittWhiteTree  []ccittHuffNode
	ccittBlackTree  []ccittHuffNode
	ccittModeTree   []ccittHuffNode
	ccittWhiteCodes = []ccittCodeSpec{
		{0, "00110101"}, {1, "000111"}, {2, "0111"}, {3, "1000"},
		{4, "1011"}, {5, "1100"}, {6, "1110"}, {7, "1111"},
		{8, "10011"}, {9, "10100"}, {10, "00111"}, {11, "01000"},
		{12, "001000"}, {13, "000011"}, {14, "110100"}, {15, "110101"},
		{16, "101010"}, {17, "101011"}, {18, "0100111"}, {19, "0001100"},
		{20, "0001000"}, {21, "0010111"}, {22, "0000011"}, {23, "0000100"},
		{24, "0101000"}, {25, "0101011"}, {26, "0010011"}, {27, "0100100"},
		{28, "0011000"}, {29, "00000010"}, {30, "00000011"}, {31, "00011010"},
		{32, "00011011"}, {33, "00010010"}, {34, "00010011"}, {35, "00010100"},
		{36, "00010101"}, {37, "00010110"}, {38, "00010111"}, {39, "00101000"},
		{40, "00101001"}, {41, "00101010"}, {42, "00101011"}, {43, "00101100"},
		{44, "00101101"}, {45, "00000100"}, {46, "00000101"}, {47, "00001010"},
		{48, "00001011"}, {49, "01010010"}, {50, "01010011"}, {51, "01010100"},
		{52, "01010101"}, {53, "00100100"}, {54, "00100101"}, {55, "01011000"},
		{56, "01011001"}, {57, "01011010"}, {58, "01011011"}, {59, "01001010"},
		{60, "01001011"}, {61, "00110010"}, {62, "00110011"}, {63, "00110100"},
		{64, "11011"}, {128, "10010"}, {192, "010111"}, {256, "0110111"},
		{320, "00110110"}, {384, "00110111"}, {448, "01100100"}, {512, "01100101"},
		{576, "01101000"}, {640, "01100111"}, {704, "011001100"}, {768, "011001101"},
		{832, "011010010"}, {896, "011010011"}, {960, "011010100"}, {1024, "011010101"},
		{1088, "011010110"}, {1152, "011010111"}, {1216, "011011000"}, {1280, "011011001"},
		{1344, "011011010"}, {1408, "011011011"}, {1472, "010011000"}, {1536, "010011001"},
		{1600, "010011010"}, {1664, "011000"}, {1728, "010011011"},
		{1792, "00000001000"}, {1856, "00000001100"}, {1920, "00000001101"},
		{1984, "000000010010"}, {2048, "000000010011"}, {2112, "000000010100"},
		{2176, "000000010101"}, {2240, "000000010110"}, {2304, "000000010111"},
		{2368, "000000011100"}, {2432, "000000011101"}, {2496, "000000011110"},
		{2560, "000000011111"},
	}
	ccittBlackCodes = []ccittCodeSpec{
		{0, "0000110111"}, {1, "010"}, {2, "11"}, {3, "10"},
		{4, "011"}, {5, "0011"}, {6, "0010"}, {7, "00011"},
		{8, "000101"}, {9, "000100"}, {10, "0000100"}, {11, "0000101"},
		{12, "0000111"}, {13, "00000100"}, {14, "00000111"}, {15, "000011000"},
		{16, "0000010111"}, {17, "0000011000"}, {18, "0000001000"}, {19, "00001100111"},
		{20, "00001101000"}, {21, "00001101100"}, {22, "00000110111"}, {23, "00000101000"},
		{24, "00000010111"}, {25, "00000011000"}, {26, "000011001010"}, {27, "000011001011"},
		{28, "000011001100"}, {29, "000011001101"}, {30, "000001101000"}, {31, "000001101001"},
		{32, "000001101010"}, {33, "000001101011"}, {34, "000011010010"}, {35, "000011010011"},
		{36, "000011010100"}, {37, "000011010101"}, {38, "000011010110"}, {39, "000011010111"},
		{40, "000001101100"}, {41, "000001101101"}, {42, "000011011010"}, {43, "000011011011"},
		{44, "000001010100"}, {45, "000001010101"}, {46, "000001010110"}, {47, "000001010111"},
		{48, "000001100100"}, {49, "000001100101"}, {50, "000001010010"}, {51, "000001010011"},
		{52, "000000100100"}, {53, "000000110111"}, {54, "000000111000"}, {55, "000000100111"},
		{56, "000000101000"}, {57, "000001011000"}, {58, "000001011001"}, {59, "000000101011"},
		{60, "000000101100"}, {61, "000001011010"}, {62, "000001100110"}, {63, "000001100111"},
		{64, "0000001111"}, {128, "000011001000"}, {192, "000011001001"}, {256, "000001011011"},
		{320, "000000110011"}, {384, "000000110100"}, {448, "000000110101"}, {512, "0000001101100"},
		{576, "0000001101101"}, {640, "0000001001010"}, {704, "0000001001011"}, {768, "0000001001100"},
		{832, "0000001001101"}, {896, "0000001110010"}, {960, "0000001110011"}, {1024, "0000001110100"},
		{1088, "0000001110101"}, {1152, "0000001110110"}, {1216, "0000001110111"}, {1280, "0000001010010"},
		{1344, "0000001010011"}, {1408, "0000001010100"}, {1472, "0000001010101"}, {1536, "0000001011010"},
		{1600, "0000001011011"}, {1664, "0000001100100"}, {1728, "0000001100101"},
		{1792, "00000001000"}, {1856, "00000001100"}, {1920, "00000001101"},
		{1984, "000000010010"}, {2048, "000000010011"}, {2112, "000000010100"},
		{2176, "000000010101"}, {2240, "000000010110"}, {2304, "000000010111"},
		{2368, "000000011100"}, {2432, "000000011101"}, {2496, "000000011110"},
		{2560, "000000011111"},
	}
	ccittModeCodes = []ccittCodeSpec{
		{ccittModePass, "0001"},
		{ccittModeHoriz, "001"},
		{ccittModeV0, "1"},
		{ccittModeVR1, "011"},
		{ccittModeVR2, "000011"},
		{ccittModeVR3, "0000011"},
		{ccittModeVL1, "010"},
		{ccittModeVL2, "000010"},
		{ccittModeVL3, "0000010"},
	}
)

// ccittCodeSpec 描述单个ITU-T T.4/T.6霍夫曼码字与数值对
type ccittCodeSpec struct {
	val  int16
	bits string
}

// ccittHuffNode 表示CCITT霍夫曼解码二叉树节点
type ccittHuffNode struct {
	child [2]int16
	val   int16
}

// ccittBitReader 实现支持MSB-first与FillOrder=2 LSB-first的CCITT位流读取器
type ccittBitReader struct {
	data     []byte
	pos      int
	bitBuf   uint32
	bitCnt   uint
	lsbFirst bool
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
	bo              binary.ByteOrder
	subfileType     uint32
	width           int
	height          int
	bitsPerSample   []uint16
	compression     uint32
	photometric     uint32
	fillOrder       uint32
	orientation     int
	samplesPerPix   int
	rowsPerStrip    int
	planarConfig    uint32
	predictor       uint32
	t4Options       uint32
	t6Options       uint32
	extraSamples    []uint16
	stripOffsets    []uint64
	stripCounts     []uint64
	tileWidth       int
	tileLength      int
	tileOffsets     []uint64
	tileCounts      []uint64
	colorMap        []uint16
	jpegTables      []byte
	ycbcrCoeffs     [3]float64
	hasYCbCrCoeffs  bool
	ycbcrSubSampleH int
	ycbcrSubSampleV int
	xRes            float64
	yRes            float64
	resUnit         uint16
	nextIFD         uint64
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
	case tiffTagT4Options:
		return 1 << 23
	case tiffTagT6Options:
		return 1 << 24
	case tiffTagJPEGTables:
		return 1 << 25
	case tiffTagYCbCrCoeffs:
		return 1 << 26
	case tiffTagYCbCrSubSampling:
		return 1 << 27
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
		bo:              bo,
		compression:     tiffCompNone,
		fillOrder:       1,
		orientation:     1,
		samplesPerPix:   1,
		planarConfig:    tiffPlanarChunky,
		predictor:       tiffPredNone,
		ycbcrSubSampleH: 2,
		ycbcrSubSampleV: 2,
		resUnit:         2,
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
		case tiffTagT4Options:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.t4Options = uint32(v)
			}
		case tiffTagT6Options:
			if v, ok := tiffReadUint(data, bo, bigTIFF, e); ok {
				dir.t6Options = uint32(v)
			}
		case tiffTagJPEGTables:
			if raw, ok := tiffEntryBytes(data, bo, bigTIFF, e); ok && len(raw) > 0 {
				dir.jpegTables = raw
			}
		case tiffTagYCbCrCoeffs:
			if vals, ok := tiffReadRationals(data, bo, bigTIFF, e, 3); ok && len(vals) == 3 && vals[1] > 1e-6 {
				dir.ycbcrCoeffs = [3]float64{vals[0], vals[1], vals[2]}
				dir.hasYCbCrCoeffs = true
			}
		case tiffTagYCbCrSubSampling:
			vals, err := tiffReadUint16s(data, bo, bigTIFF, e, 2, remArrayElems)
			if err != nil {
				return nil, err
			}
			if len(vals) == 2 && (vals[0] == 1 || vals[0] == 2 || vals[0] == 4) && (vals[1] == 1 || vals[1] == 2 || vals[1] == 4) {
				dir.ycbcrSubSampleH = int(vals[0])
				dir.ycbcrSubSampleV = int(vals[1])
			}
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

// tiffReadRationals 读取TIFF多元素有理数Tag并转换为float64切片
// 入参: data TIFF原始字节切片, bo 字节序, bigTIFF 是否为BigTIFF格式, e 单个Tag目录项, want 期望读取元素数
// 返回: []float64 有理数浮点值切片, bool 是否读取成功
func tiffReadRationals(data []byte, bo binary.ByteOrder, bigTIFF bool, e tiffEntry, want int) ([]float64, bool) {
	if (e.typ != 5 && e.typ != 10) || int(e.count) < want || want <= 0 {
		return nil, false
	}
	raw, ok := tiffEntryBytes(data, bo, bigTIFF, e)
	if !ok || len(raw) < want*8 {
		return nil, false
	}
	out := make([]float64, want)
	for i := 0; i < want; i++ {
		off := i * 8
		if e.typ == 10 {
			num := int32(bo.Uint32(raw[off : off+4]))
			den := int32(bo.Uint32(raw[off+4 : off+8]))
			if den == 0 {
				return nil, false
			}
			out[i] = float64(num) / float64(den)
		} else {
			num := bo.Uint32(raw[off : off+4])
			den := bo.Uint32(raw[off+4 : off+8])
			if den == 0 {
				return nil, false
			}
			out[i] = float64(num) / float64(den)
		}
	}
	return out, true
}

// isTIFFCCITTCompression 判断TIFF压缩算法编号是否为CCITT传真压缩（RLE/Group3/Group4）
// 入参: comp TIFF压缩算法编号
// 返回: bool 是否为CCITT压缩
func isTIFFCCITTCompression(comp uint32) bool {
	return comp == tiffCompCCITTRLE || comp == tiffCompCCITTGroup3 || comp == tiffCompCCITTGroup4
}

// initCCITTTables 按ITU-T T.4/T.6标准构建并缓存白游程、黑游程与二维模式霍夫曼解码树
func initCCITTTables() {
	ccittTablesOnce.Do(func() {
		ccittWhiteTree = buildCCITTHuffTree(ccittWhiteCodes, 8)
		ccittBlackTree = buildCCITTHuffTree(ccittBlackCodes, 8)
		ccittModeTree = buildCCITTHuffTree(ccittModeCodes, 7)
	})
}

// buildCCITTHuffTree 从码字规格列表构建紧凑CCITT霍夫曼二叉树并挂接全零EOL结束标记分支
// 入参: specs 码字与值规格切片, zeroPrefixLen 识别EOL/填充零所需连续零前缀长度
// 返回: []ccittHuffNode 霍夫曼二叉树节点切片
func buildCCITTHuffTree(specs []ccittCodeSpec, zeroPrefixLen int) []ccittHuffNode {
	nodes := []ccittHuffNode{{val: ccittSymInternal}}
	insert := func(bitsStr string, val int16) {
		cur := 0
		for i := 0; i < len(bitsStr); i++ {
			b := int(bitsStr[i] - '0')
			next := int(nodes[cur].child[b])
			if next == 0 {
				next = len(nodes)
				nodes[cur].child[b] = int16(next)
				nodes = append(nodes, ccittHuffNode{val: ccittSymInternal})
			}
			cur = next
		}
		nodes[cur].val = val
	}
	for _, sp := range specs {
		insert(sp.bits, sp.val)
	}
	cur := 0
	for i := 0; i < zeroPrefixLen; i++ {
		next := int(nodes[cur].child[0])
		if next == 0 {
			next = len(nodes)
			nodes[cur].child[0] = int16(next)
			nodes = append(nodes, ccittHuffNode{val: ccittSymInternal})
		}
		cur = next
	}
	nodes[cur].val = ccittSymZeroPrefix
	return nodes
}

// decodeCCITTRun 从位流解码单个ITU-T T.4一维白或黑游程长度（自动累加Make-Up码）
// 入参: br CCITT位流读取器, tree 白或黑霍夫曼解码树
// 返回: int 解码得到的游程像素长度或EOL/EOF标记值, error 非法码字错误
func decodeCCITTRun(br *ccittBitReader, tree []ccittHuffNode) (int, error) {
	total := 0
	for {
		sym, err := br.decodeSymbol(tree, 8)
		if err != nil {
			return 0, err
		}
		if sym == ccittSymEOL || sym == ccittSymEOF {
			if total == 0 {
				return int(sym), nil
			}
			return total, nil
		}
		total += int(sym)
		if sym < 64 {
			return total, nil
		}
	}
}

// decodeCCITT1DLine 解码单行ITU-T T.4一维黑白交替游程至当前行像素缓冲区
// 入参: br CCITT位流读取器, cur 目标行像素缓冲区（0=白，1=黑）, width 行像素宽度
// 返回: bool 是否由行内EOL提前终止, bool 是否到达流末尾, error 非法码字错误
func decodeCCITT1DLine(br *ccittBitReader, cur []byte, width int) (bool, bool, error) {
	clear(cur)
	x := 0
	color := byte(0)
	for x < width {
		tree := ccittWhiteTree
		if color == 1 {
			tree = ccittBlackTree
		}
		run, err := decodeCCITTRun(br, tree)
		if err != nil {
			return false, false, err
		}
		if run == ccittSymEOL {
			return true, false, nil
		}
		if run == ccittSymEOF {
			return false, true, nil
		}
		end := x + run
		if end > width {
			end = width
		}
		if color == 1 {
			for i := x; i < end; i++ {
				cur[i] = 1
			}
		}
		x = end
		color ^= 1
	}
	return false, false, nil
}

// ccittFindB1 在参考行上查找严格位于a0右侧且颜色与curColor相反的跳变起点b1
// 入参: ref 参考行像素切片, a0 当前编码基准下标（行首为-1）, width 行像素宽度, curColor 当前像素颜色（0或1）
// 返回: int 跳变点b1下标（越界返回width）
func ccittFindB1(ref []byte, a0, width int, curColor byte) int {
	pos := a0 + 1
	if a0 >= 0 && pos < width && ref[a0] != curColor {
		for pos < width && ref[pos] != curColor {
			pos++
		}
	}
	for pos < width && ref[pos] == curColor {
		pos++
	}
	return pos
}

// ccittFindB2 在参考行上查找b1右侧下一个颜色跳变点b2
// 入参: ref 参考行像素切片, b1 参考跳变点下标, width 行像素宽度
// 返回: int 下一个跳变点b2下标（越界返回width）
func ccittFindB2(ref []byte, b1, width int) int {
	if b1 >= width {
		return width
	}
	c := ref[b1]
	pos := b1 + 1
	for pos < width && ref[pos] == c {
		pos++
	}
	return pos
}

// decodeCCITT2DLine 按ITU-T T.4/T.6二维编码规则结合参考行解码单行像素
// 入参: br CCITT位流读取器, ref 上一行参考像素切片, cur 目标行像素缓冲区, width 行像素宽度
// 返回: bool 是否遇到EOL/EOFB提前终止, bool 是否到达流末尾, error 非法模式或越界错误
func decodeCCITT2DLine(br *ccittBitReader, ref, cur []byte, width int) (bool, bool, error) {
	clear(cur)
	a0 := -1
	curColor := byte(0)
	for a0 < width {
		mode, err := br.decodeSymbol(ccittModeTree, 7)
		if err != nil {
			return false, false, err
		}
		if mode == ccittSymEOL {
			return true, false, nil
		}
		if mode == ccittSymEOF {
			return false, true, nil
		}
		start := a0
		if start < 0 {
			start = 0
		}
		switch mode {
		case ccittModePass:
			b1 := ccittFindB1(ref, a0, width, curColor)
			b2 := ccittFindB2(ref, b1, width)
			if b2 < start {
				return false, false, fmt.Errorf("invalid ccitt pass mode position")
			}
			if curColor == 1 {
				for i := start; i < b2; i++ {
					cur[i] = 1
				}
			}
			a0 = b2
		case ccittModeHoriz:
			t1, t2 := ccittWhiteTree, ccittBlackTree
			if curColor == 1 {
				t1, t2 = ccittBlackTree, ccittWhiteTree
			}
			r1, err := decodeCCITTRun(br, t1)
			if err != nil {
				return false, false, err
			}
			if r1 == ccittSymEOL {
				return true, false, nil
			}
			if r1 == ccittSymEOF {
				return false, true, nil
			}
			r2, err := decodeCCITTRun(br, t2)
			if err != nil {
				return false, false, err
			}
			if r2 == ccittSymEOL {
				return true, false, nil
			}
			if r2 == ccittSymEOF {
				return false, true, nil
			}
			e1 := start + r1
			if e1 > width {
				e1 = width
			}
			if curColor == 1 {
				for i := start; i < e1; i++ {
					cur[i] = 1
				}
			}
			e2 := e1 + r2
			if e2 > width {
				e2 = width
			}
			if curColor == 0 {
				for i := e1; i < e2; i++ {
					cur[i] = 1
				}
			}
			a0 = e2
		default:
			var delta int
			switch mode {
			case ccittModeV0:
				delta = 0
			case ccittModeVR1:
				delta = 1
			case ccittModeVR2:
				delta = 2
			case ccittModeVR3:
				delta = 3
			case ccittModeVL1:
				delta = -1
			case ccittModeVL2:
				delta = -2
			case ccittModeVL3:
				delta = -3
			default:
				return false, false, fmt.Errorf("invalid ccitt 2d mode %d", mode)
			}
			b1 := ccittFindB1(ref, a0, width, curColor)
			a1 := b1 + delta
			if a1 < start || a1 > width {
				return false, false, fmt.Errorf("invalid ccitt vertical position %d", a1)
			}
			if curColor == 1 {
				for i := start; i < a1; i++ {
					cur[i] = 1
				}
			}
			a0 = a1
			curColor ^= 1
		}
	}
	return false, false, nil
}

// packCCITTLineToMSB 将单行0/1像素切片按MSB-first打包写入1bpp行缓冲
// 入参: cur 单行0/1像素切片, dst 目标1bpp行缓冲切片
func packCCITTLineToMSB(cur, dst []byte) {
	for x, v := range cur {
		if v != 0 {
			dst[x>>3] |= 1 << uint(7-(x&7))
		}
	}
}

// decodeTIFFCCITT 解码TIFF Compression 2(RLE)、3(Group 3 T.4 1D/2D)与4(Group 4 T.6 2D)传真位流为MSB-first 1bpp像素缓冲
// 入参: comp TIFF压缩算法编号(2/3/4), src 压缩载荷字节切片, width 块像素宽度, height 块像素高度, t4Opts T4Options标志位, t6Opts T6Options标志位, lsbFirst 是否FillOrder=2低位优先
// 返回: []byte 解码后的MSB-first 1bpp字节切片, error 格式或解码错误
func decodeTIFFCCITT(comp uint32, src []byte, width, height int, t4Opts, t6Opts uint32, lsbFirst bool) ([]byte, error) {
	if width <= 0 || height <= 0 {
		return nil, fmt.Errorf("invalid ccitt dimensions")
	}
	if (comp == tiffCompCCITTGroup3 && t4Opts&2 != 0) || (comp == tiffCompCCITTGroup4 && t6Opts&2 != 0) {
		return nil, fmt.Errorf("unsupported ccitt uncompressed mode")
	}
	initCCITTTables()
	rowBytes := (width + 7) / 8
	out := make([]byte, rowBytes*height)
	ref := make([]byte, width)
	cur := make([]byte, width)
	br := &ccittBitReader{data: src, lsbFirst: lsbFirst}
	switch comp {
	case tiffCompCCITTRLE:
		for y := 0; y < height; y++ {
			_, hitEOF, err := decodeCCITT1DLine(br, cur, width)
			if err != nil {
				return nil, err
			}
			packCCITTLineToMSB(cur, out[y*rowBytes:(y+1)*rowBytes])
			if hitEOF {
				break
			}
			br.alignByte()
		}
	case tiffCompCCITTGroup3:
		is2D := t4Opts&1 != 0
		hasLeadEOL, leadEOF := br.consumeOptionalEOL()
		if leadEOF {
			return out, nil
		}
		rowIs1D := true
		if hasLeadEOL && is2D {
			tag, ok := br.readBit()
			if !ok {
				return out, nil
			}
			rowIs1D = tag == 1
		}
		for y := 0; y < height; y++ {
			var hitEOL, hitEOF bool
			var err error
			if !is2D || rowIs1D {
				hitEOL, hitEOF, err = decodeCCITT1DLine(br, cur, width)
			} else {
				hitEOL, hitEOF, err = decodeCCITT2DLine(br, ref, cur, width)
			}
			if err != nil {
				return nil, err
			}
			packCCITTLineToMSB(cur, out[y*rowBytes:(y+1)*rowBytes])
			ref, cur = cur, ref
			if hitEOF || y == height-1 {
				break
			}
			if !hitEOL {
				foundEOL, eof := br.seekNextEOL()
				if eof || !foundEOL {
					break
				}
			}
			if is2D {
				tag, ok := br.readBit()
				if !ok {
					break
				}
				rowIs1D = tag == 1
			}
		}
	case tiffCompCCITTGroup4:
		for y := 0; y < height; y++ {
			hitEOL, hitEOF, err := decodeCCITT2DLine(br, ref, cur, width)
			if err != nil {
				return nil, err
			}
			if hitEOL {
				break
			}
			packCCITTLineToMSB(cur, out[y*rowBytes:(y+1)*rowBytes])
			ref, cur = cur, ref
			if hitEOF {
				break
			}
		}
	default:
		return nil, fmt.Errorf("unsupported ccitt compression %d", comp)
	}
	return out, nil
}

// mergeTIFFJPEGStream 合并TIFF JPEGTables(Tag 347)与条带或瓦片缩略JPEG载荷为完整可解码JPEG字节流
// 入参: tables JPEGTables原始字节切片（可为空）, src 条带或瓦片JPEG载荷
// 返回: []byte 合并后的完整JPEG字节流
func mergeTIFFJPEGStream(tables, src []byte) []byte {
	if len(tables) < 2 || len(src) < 2 || src[0] != 0xFF || src[1] != 0xD8 {
		return src
	}
	tEnd := len(tables)
	if tEnd >= 2 && tables[tEnd-2] == 0xFF && tables[tEnd-1] == 0xD9 {
		tEnd -= 2
	}
	hasSOI := tEnd >= 2 && tables[0] == 0xFF && tables[1] == 0xD8
	extra := 0
	if !hasSOI {
		extra = 2
	}
	merged := make([]byte, 0, extra+tEnd+len(src)-2)
	if !hasSOI {
		merged = append(merged, 0xFF, 0xD8)
	}
	merged = append(merged, tables[:tEnd]...)
	merged = append(merged, src[2:]...)
	return merged
}

// decodeTIFFJPEGChunk 解码JPEG-in-TIFF(Compression 7)条带或瓦片为标准8位交错像素字节
// 入参: dir 已解析的TIFF图像目录, src 压缩JPEG载荷切片, chunkW 块像素宽度, chunkH 块像素高度, samplesPerPlane 单平面每像素通道数, planeIdx 当前平面索引, lim 规范化后的资源上限
// 返回: []byte 解码后的8位像素缓冲, error JPEG解码或超限错误
func decodeTIFFJPEGChunk(dir *tiffDir, src []byte, chunkW, chunkH, samplesPerPlane, planeIdx int, lim resolvedLimits) ([]byte, error) {
	if chunkW <= 0 || chunkH <= 0 || samplesPerPlane <= 0 {
		return nil, fmt.Errorf("invalid tiff jpeg chunk dimensions")
	}
	stream := mergeTIFFJPEGStream(dir.jpegTables, src)
	cfg, err := jpeg.DecodeConfig(bytes.NewReader(stream))
	if err != nil {
		return nil, err
	}
	if err := checkDecodeDimensionsWithLimits(cfg.Width, cfg.Height, lim); err != nil {
		return nil, err
	}
	img, err := jpeg.Decode(bytes.NewReader(stream))
	if err != nil {
		return nil, err
	}
	b := img.Bounds()
	sh, sv := dir.ycbcrSubSampleH, dir.ycbcrSubSampleV
	if samplesPerPlane == 1 && dir.photometric == tiffPhotoYCbCr && dir.planarConfig == tiffPlanarSeparate && (planeIdx == 1 || planeIdx == 2) && (sh > 1 || sv > 1) {
		subW := (chunkW + sh - 1) / sh
		subH := (chunkH + sv - 1) / sv
		if b.Dx() < chunkW || b.Dy() < chunkH {
			subBuf := make([]byte, subW*subH)
			copySubW := min(subW, b.Dx())
			copySubH := min(subH, b.Dy())
			if copySubW < subW || copySubH < subH {
				for i := range subBuf {
					subBuf[i] = 128
				}
			}
			if g, ok := img.(*stdimg.Gray); ok {
				for y := 0; y < copySubH; y++ {
					srcOff := y * g.Stride
					copy(subBuf[y*subW:y*subW+copySubW], g.Pix[srcOff:srcOff+copySubW])
				}
			} else {
				for y := 0; y < copySubH; y++ {
					dstRow := subBuf[y*subW:]
					for x := 0; x < copySubW; x++ {
						gc := color.GrayModel.Convert(img.At(b.Min.X+x, b.Min.Y+y)).(color.Gray)
						dstRow[x] = gc.Y
					}
				}
			}
			return upsampleTIFFChromaPlane(subBuf, subW, subH, chunkW, chunkH, sh, sv, 8), nil
		}
	}
	out := make([]byte, chunkW*chunkH*samplesPerPlane)
	copyW := min(chunkW, b.Dx())
	copyH := min(chunkH, b.Dy())
	rowStride := chunkW * samplesPerPlane
	switch samplesPerPlane {
	case 1:
		if g, ok := img.(*stdimg.Gray); ok {
			for y := 0; y < copyH; y++ {
				srcOff := y * g.Stride
				copy(out[y*rowStride:y*rowStride+copyW], g.Pix[srcOff:srcOff+copyW])
			}
			return out, nil
		}
		for y := 0; y < copyH; y++ {
			dstRow := out[y*rowStride:]
			for x := 0; x < copyW; x++ {
				gc := color.GrayModel.Convert(img.At(b.Min.X+x, b.Min.Y+y)).(color.Gray)
				dstRow[x] = gc.Y
			}
		}
		return out, nil
	case 2:
		if g, ok := img.(*stdimg.Gray); ok {
			for y := 0; y < copyH; y++ {
				srcRow := g.Pix[y*g.Stride:]
				dstRow := out[y*rowStride:]
				for x := 0; x < copyW; x++ {
					o := x * 2
					dstRow[o] = srcRow[x]
					dstRow[o+1] = 255
				}
			}
			return out, nil
		}
		for y := 0; y < copyH; y++ {
			dstRow := out[y*rowStride:]
			for x := 0; x < copyW; x++ {
				c := img.At(b.Min.X+x, b.Min.Y+y)
				gc := color.GrayModel.Convert(c).(color.Gray)
				_, _, _, a := c.RGBA()
				o := x * 2
				dstRow[o] = gc.Y
				dstRow[o+1] = uint8(a >> 8)
			}
		}
		return out, nil
	default:
		if samplesPerPlane < 3 {
			return nil, fmt.Errorf("unsupported tiff jpeg samples per plane %d", samplesPerPlane)
		}
		if samplesPerPlane == 4 && dir.photometric == tiffPhotoCMYK {
			if cm, ok := img.(*stdimg.CMYK); ok {
				for y := 0; y < copyH; y++ {
					srcOff := y * cm.Stride
					copy(out[y*rowStride:y*rowStride+copyW*4], cm.Pix[srcOff:srcOff+copyW*4])
				}
				return out, nil
			}
		}
		if yc, ok := img.(*stdimg.YCbCr); ok {
			useCoeffs := dir.photometric == tiffPhotoYCbCr && dir.hasYCbCrCoeffs
			for y := 0; y < copyH; y++ {
				dstRow := out[y*rowStride:]
				sy := b.Min.Y + y
				for x := 0; x < copyW; x++ {
					sx := b.Min.X + x
					yi := yc.YOffset(sx, sy)
					ci := yc.COffset(sx, sy)
					var r, g, bl uint8
					if useCoeffs {
						r, g, bl = tiffYCbCrToRGB(yc.Y[yi], yc.Cb[ci], yc.Cr[ci], dir.ycbcrCoeffs)
					} else {
						r, g, bl = color.YCbCrToRGB(yc.Y[yi], yc.Cb[ci], yc.Cr[ci])
					}
					o := x * samplesPerPlane
					dstRow[o], dstRow[o+1], dstRow[o+2] = r, g, bl
					if samplesPerPlane >= 4 {
						dstRow[o+3] = 255
					}
				}
			}
			return out, nil
		}
		if ny, ok := img.(*stdimg.NYCbCrA); ok {
			useCoeffs := dir.photometric == tiffPhotoYCbCr && dir.hasYCbCrCoeffs
			for y := 0; y < copyH; y++ {
				dstRow := out[y*rowStride:]
				sy := b.Min.Y + y
				for x := 0; x < copyW; x++ {
					sx := b.Min.X + x
					yi := ny.YOffset(sx, sy)
					ci := ny.COffset(sx, sy)
					var r, g, bl uint8
					if useCoeffs {
						r, g, bl = tiffYCbCrToRGB(ny.Y[yi], ny.Cb[ci], ny.Cr[ci], dir.ycbcrCoeffs)
					} else {
						r, g, bl = color.YCbCrToRGB(ny.Y[yi], ny.Cb[ci], ny.Cr[ci])
					}
					o := x * samplesPerPlane
					dstRow[o], dstRow[o+1], dstRow[o+2] = r, g, bl
					if samplesPerPlane >= 4 {
						dstRow[o+3] = ny.A[ny.AOffset(sx, sy)]
					}
				}
			}
			return out, nil
		}
		if rgba, ok := img.(*stdimg.RGBA); ok {
			for y := 0; y < copyH; y++ {
				srcRow := rgba.Pix[y*rgba.Stride:]
				dstRow := out[y*rowStride:]
				for x := 0; x < copyW; x++ {
					so := x * 4
					do := x * samplesPerPlane
					dstRow[do], dstRow[do+1], dstRow[do+2] = srcRow[so], srcRow[so+1], srcRow[so+2]
					if samplesPerPlane >= 4 {
						dstRow[do+3] = srcRow[so+3]
					}
				}
			}
			return out, nil
		}
		for y := 0; y < copyH; y++ {
			dstRow := out[y*rowStride:]
			for x := 0; x < copyW; x++ {
				r, g, bl, a := img.At(b.Min.X+x, b.Min.Y+y).RGBA()
				do := x * samplesPerPlane
				dstRow[do], dstRow[do+1], dstRow[do+2] = uint8(r>>8), uint8(g>>8), uint8(bl>>8)
				if samplesPerPlane >= 4 {
					dstRow[do+3] = uint8(a >> 8)
				}
			}
		}
		return out, nil
	}
}

// tiffYCbCrToRGB 按TIFF YCbCrCoefficients(或BT.601默认系数)将单像素8位YCbCr转换为sRGB
// 入参: yv 亮度分量, cb 蓝色色差分量, cr 红色色差分量, coeffs 亮度系数三元组(LumaRed,LumaGreen,LumaBlue)
// 返回: uint8 红色通道, uint8 绿色通道, uint8 蓝色通道
func tiffYCbCrToRGB(yv, cb, cr uint8, coeffs [3]float64) (uint8, uint8, uint8) {
	lr, lg, lb := coeffs[0], coeffs[1], coeffs[2]
	if lg <= 1e-6 {
		lr, lg, lb = 0.299, 0.587, 0.114
	}
	yf := float64(yv)
	cbf := float64(cb) - 128.0
	crf := float64(cr) - 128.0
	rf := yf + (2.0-2.0*lr)*crf
	bf := yf + (2.0-2.0*lb)*cbf
	gf := (yf - lb*bf - lr*rf) / lg
	clamp := func(v float64) uint8 {
		if v <= 0 {
			return 0
		}
		if v >= 255 {
			return 255
		}
		return uint8(math.Round(v))
	}
	return clamp(rf), clamp(gf), clamp(bf)
}

// unpackTIFFYCbCrChunky 将TIFF 6.0 Section 21子采样Chunky YCbCr MCU块流展开为标准逐像素3通道缓冲
// 入参: raw 解压后的MCU打包字节流, chunkW 块像素宽度, chunkH 块像素高度, sh 水平子采样因子, sv 垂直子采样因子, bps 单通道位深（8或16）
// 返回: []byte 展开后的标准3通道交错YCbCr像素缓冲
func unpackTIFFYCbCrChunky(raw []byte, chunkW, chunkH, sh, sv, bps int) []byte {
	sampleBytes := bps / 8
	if sampleBytes < 1 {
		sampleBytes = 1
	}
	blocksX := (chunkW + sh - 1) / sh
	blocksY := (chunkH + sv - 1) / sv
	yPerBlock := sh * sv
	blockBytes := (yPerBlock + 2) * sampleBytes
	outRowBytes := chunkW * 3 * sampleBytes
	out := make([]byte, chunkH*outRowBytes)
	for by := 0; by < blocksY; by++ {
		for bx := 0; bx < blocksX; bx++ {
			bOff := (by*blocksX + bx) * blockBytes
			if bOff+blockBytes > len(raw) {
				return out
			}
			cbOff := bOff + yPerBlock*sampleBytes
			crOff := cbOff + sampleBytes
			for dy := 0; dy < sv; dy++ {
				py := by*sv + dy
				if py >= chunkH {
					break
				}
				for dx := 0; dx < sh; dx++ {
					px := bx*sh + dx
					if px >= chunkW {
						break
					}
					yOff := bOff + (dy*sh+dx)*sampleBytes
					dstOff := py*outRowBytes + px*3*sampleBytes
					copy(out[dstOff:dstOff+sampleBytes], raw[yOff:yOff+sampleBytes])
					copy(out[dstOff+sampleBytes:dstOff+2*sampleBytes], raw[cbOff:cbOff+sampleBytes])
					copy(out[dstOff+2*sampleBytes:dstOff+3*sampleBytes], raw[crOff:crOff+sampleBytes])
				}
			}
		}
	}
	return out
}

// upsampleTIFFChromaPlane 将Separate模式子采样Cb/Cr色度平面块按最近邻扩展至全分辨率块尺寸
// 入参: raw 子采样单平面色度字节流, subW 子采样块宽度, subH 子采样块高度, chunkW 目标块宽度, chunkH 目标块高度, sh 水平子采样因子, sv 垂直子采样因子, bps 单通道位深（8或16）
// 返回: []byte 上采样后的全分辨率单平面色度缓冲
func upsampleTIFFChromaPlane(raw []byte, subW, subH, chunkW, chunkH, sh, sv, bps int) []byte {
	sampleBytes := bps / 8
	if sampleBytes < 1 {
		sampleBytes = 1
	}
	outRowBytes := chunkW * sampleBytes
	srcRowBytes := subW * sampleBytes
	out := make([]byte, chunkH*outRowBytes)
	for y := 0; y < chunkH; y++ {
		sy := y / sv
		if sy >= subH {
			sy = subH - 1
		}
		for x := 0; x < chunkW; x++ {
			sx := x / sh
			if sx >= subW {
				sx = subW - 1
			}
			so := sy*srcRowBytes + sx*sampleBytes
			if so+sampleBytes > len(raw) {
				continue
			}
			do := y*outRowBytes + x*sampleBytes
			copy(out[do:do+sampleBytes], raw[so:so+sampleBytes])
		}
	}
	return out
}

// decodeTIFFChunkPixels 按TIFF目录参数解压、在原始采样分辨率逆还原水平预测并解包单个条带或瓦片载荷（支持CCITT G3/G4、JPEG-in-TIFF与YCbCr子采样）
// 入参: dir 已解析的TIFF图像目录, src 压缩载荷字节切片, chunkW 块像素宽度, chunkH 块像素高度, samplesPerPlane 单平面每像素通道数, bps 单通道位深, planeIdx 当前平面索引, expectedLen 目标展开后字节长度, lim 规范化后的资源上限
// 返回: []byte 解压与解包后的像素缓冲, error 解码、超限或不支持算法错误
func decodeTIFFChunkPixels(dir *tiffDir, src []byte, chunkW, chunkH, samplesPerPlane, bps, planeIdx, expectedLen int, lim resolvedLimits) ([]byte, error) {
	if dir.predictor != tiffPredNone && dir.predictor != tiffPredHorizontal && dir.predictor != tiffPredFloat {
		return nil, fmt.Errorf("invalid tiff predictor %d", dir.predictor)
	}
	if dir.predictor == tiffPredFloat {
		return nil, fmt.Errorf("unsupported tiff floating-point predictor %d", dir.predictor)
	}
	if isTIFFCCITTCompression(dir.compression) {
		if bps != 1 || samplesPerPlane != 1 {
			return nil, fmt.Errorf("invalid ccitt tiff bps=%d samples=%d", bps, samplesPerPlane)
		}
		return decodeTIFFCCITT(dir.compression, src, chunkW, chunkH, dir.t4Options, dir.t6Options, dir.fillOrder == 2)
	}
	if dir.compression == tiffCompJPEG {
		if bps != 8 {
			return nil, fmt.Errorf("unsupported jpeg tiff bits per sample %d", bps)
		}
		return decodeTIFFJPEGChunk(dir, src, chunkW, chunkH, samplesPerPlane, planeIdx, lim)
	}
	sh, sv := dir.ycbcrSubSampleH, dir.ycbcrSubSampleV
	if dir.photometric == tiffPhotoYCbCr && (sh > 1 || sv > 1) && (bps == 8 || bps == 16) {
		sampleBytes64 := uint64(bps / 8)
		if dir.planarConfig == tiffPlanarChunky && samplesPerPlane == 3 {
			if chunkW <= 0 || chunkH <= 0 || expectedLen <= 0 {
				return nil, fmt.Errorf("invalid tiff ycbcr chunk dimensions")
			}
			outPx64, okOut1 := mulUint64(uint64(chunkW), uint64(chunkH))
			outSmp64, okOut2 := mulUint64(outPx64, 3)
			outBytes64, okOut3 := mulUint64(outSmp64, sampleBytes64)
			if !okOut1 || !okOut2 || !okOut3 || outBytes64 > uint64(expectedLen) || outBytes64 > uint64(math.MaxInt) {
				return nil, fmt.Errorf("tiff ycbcr chunk size overflow")
			}
			blocksX64 := (uint64(chunkW) + uint64(sh) - 1) / uint64(sh)
			blocksY64 := (uint64(chunkH) + uint64(sv) - 1) / uint64(sv)
			blocks64, ok1 := mulUint64(blocksX64, blocksY64)
			samples64, ok2 := mulUint64(blocks64, uint64(sh)*uint64(sv)+2)
			rawExp64, ok3 := mulUint64(samples64, sampleBytes64)
			if !ok1 || !ok2 || !ok3 || rawExp64 == 0 || rawExp64 > uint64(math.MaxInt) {
				return nil, fmt.Errorf("tiff ycbcr chunk size overflow")
			}
			blocksX := int(blocksX64)
			blocksY := int(blocksY64)
			raw, err := decompressTIFFChunk(dir.compression, src, int(rawExp64))
			if err != nil {
				return nil, err
			}
			if dir.predictor == tiffPredHorizontal {
				applyTIFFYCbCrChunkyHorizontalPredictor(raw, blocksX, blocksY, sh, sv, bps, dir.bo)
			}
			return unpackTIFFYCbCrChunky(raw, chunkW, chunkH, sh, sv, bps), nil
		}
		if dir.planarConfig == tiffPlanarSeparate && (planeIdx == 1 || planeIdx == 2) && samplesPerPlane == 1 {
			if chunkW <= 0 || chunkH <= 0 || expectedLen <= 0 {
				return nil, fmt.Errorf("invalid tiff ycbcr chroma chunk dimensions")
			}
			outPx64, okOut1 := mulUint64(uint64(chunkW), uint64(chunkH))
			outBytes64, okOut2 := mulUint64(outPx64, sampleBytes64)
			if !okOut1 || !okOut2 || outBytes64 > uint64(expectedLen) || outBytes64 > uint64(math.MaxInt) {
				return nil, fmt.Errorf("tiff ycbcr chroma chunk size overflow")
			}
			subW64 := (uint64(chunkW) + uint64(sh) - 1) / uint64(sh)
			subH64 := (uint64(chunkH) + uint64(sv) - 1) / uint64(sv)
			subPx64, ok1 := mulUint64(subW64, subH64)
			rawExp64, ok2 := mulUint64(subPx64, sampleBytes64)
			if !ok1 || !ok2 || rawExp64 == 0 || rawExp64 > uint64(math.MaxInt) {
				return nil, fmt.Errorf("tiff ycbcr chroma chunk size overflow")
			}
			subW := int(subW64)
			subH := int(subH64)
			raw, err := decompressTIFFChunk(dir.compression, src, int(rawExp64))
			if err != nil {
				return nil, err
			}
			if dir.predictor == tiffPredHorizontal {
				applyTIFFHorizontalPredictor(raw, subW, subH, 1, bps, dir.bo)
			}
			return upsampleTIFFChromaPlane(raw, subW, subH, chunkW, chunkH, sh, sv, bps), nil
		}
	}
	dec, err := decompressTIFFChunk(dir.compression, src, expectedLen)
	if err != nil {
		return nil, err
	}
	if dir.predictor == tiffPredHorizontal {
		applyTIFFHorizontalPredictor(dec, chunkW, chunkH, samplesPerPlane, bps, dir.bo)
	}
	return dec, nil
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

// applyTIFFYCbCrChunkyHorizontalPredictor 在解包前对Chunky子采样YCbCr MCU原始字节流按各样本平面原始网格执行Predictor=2水平差分逆还原
// 入参: raw 待原地还原的子采样MCU原始字节流, blocksX 水平MCU块数, blocksY 垂直MCU块数, sh 水平子采样因子, sv 垂直子采样因子, bps 单通道位深（8或16）, bo 字节序
func applyTIFFYCbCrChunkyHorizontalPredictor(raw []byte, blocksX, blocksY, sh, sv, bps int, bo binary.ByteOrder) {
	if blocksX <= 0 || blocksY <= 0 || sh <= 0 || sv <= 0 {
		return
	}
	yPerBlock := sh * sv
	if bps == 8 {
		blockBytes := yPerBlock + 2
		for by := 0; by < blocksY; by++ {
			rowBase := by * blocksX * blockBytes
			if rowBase >= len(raw) {
				break
			}
			for dy := 0; dy < sv; dy++ {
				var prevY byte
				first := true
				for bx := 0; bx < blocksX; bx++ {
					bOff := rowBase + bx*blockBytes
					for dx := 0; dx < sh; dx++ {
						yOff := bOff + dy*sh + dx
						if yOff >= len(raw) {
							break
						}
						if first {
							prevY = raw[yOff]
							first = false
						} else {
							prevY += raw[yOff]
							raw[yOff] = prevY
						}
					}
				}
			}
			for bx := 1; bx < blocksX; bx++ {
				prevOff := rowBase + (bx-1)*blockBytes + yPerBlock
				curOff := rowBase + bx*blockBytes + yPerBlock
				if curOff+1 >= len(raw) {
					break
				}
				raw[curOff] += raw[prevOff]
				raw[curOff+1] += raw[prevOff+1]
			}
		}
	} else if bps == 16 {
		blockBytes := (yPerBlock + 2) * 2
		for by := 0; by < blocksY; by++ {
			rowBase := by * blocksX * blockBytes
			if rowBase >= len(raw) {
				break
			}
			for dy := 0; dy < sv; dy++ {
				var prevY uint16
				first := true
				for bx := 0; bx < blocksX; bx++ {
					bOff := rowBase + bx*blockBytes
					for dx := 0; dx < sh; dx++ {
						yOff := bOff + (dy*sh+dx)*2
						if yOff+2 > len(raw) {
							break
						}
						cur := bo.Uint16(raw[yOff : yOff+2])
						if first {
							prevY = cur
							first = false
						} else {
							prevY += cur
							bo.PutUint16(raw[yOff:yOff+2], prevY)
						}
					}
				}
			}
			for bx := 1; bx < blocksX; bx++ {
				prevCbOff := rowBase + (bx-1)*blockBytes + yPerBlock*2
				curCbOff := rowBase + bx*blockBytes + yPerBlock*2
				if curCbOff+4 > len(raw) {
					break
				}
				cb := bo.Uint16(raw[prevCbOff:prevCbOff+2]) + bo.Uint16(raw[curCbOff:curCbOff+2])
				cr := bo.Uint16(raw[prevCbOff+2:prevCbOff+4]) + bo.Uint16(raw[curCbOff+2:curCbOff+4])
				bo.PutUint16(raw[curCbOff:curCbOff+2], cb)
				bo.PutUint16(raw[curCbOff+2:curCbOff+4], cr)
			}
		}
	}
}

// applyTIFFHorizontalPredictor 对单行像素执行TIFF Predictor=2水平差分逆还原（支持1/4/8/16位并在末尾短行继续还原剩余像素）
// 入参: buf 待原地还原的像素行缓冲区, width 图像或瓦片像素宽度, height 行数, samples 每像素通道数, bps 单通道位深, bo 字节序
func applyTIFFHorizontalPredictor(buf []byte, width, height, samples, bps int, bo binary.ByteOrder) {
	if samples <= 0 || width <= 1 {
		return
	}
	switch bps {
	case 1:
		rowSamples := width * samples
		rowBytes := (rowSamples + 7) / 8
		for y := 0; y < height; y++ {
			off := y * rowBytes
			if off >= len(buf) {
				break
			}
			end := min(off+rowBytes, len(buf))
			row := buf[off:end]
			avail := min(rowSamples, len(row)*8)
			for k := samples; k < avail; k++ {
				p := k - samples
				prev := (row[p>>3] >> uint(7-(p&7))) & 1
				if prev != 0 {
					row[k>>3] ^= byte(1 << uint(7-(k&7)))
				}
			}
		}
	case 4:
		rowSamples := width * samples
		rowBytes := (rowSamples + 1) / 2
		for y := 0; y < height; y++ {
			off := y * rowBytes
			if off >= len(buf) {
				break
			}
			end := min(off+rowBytes, len(buf))
			row := buf[off:end]
			avail := min(rowSamples, len(row)*2)
			for k := samples; k < avail; k++ {
				p := k - samples
				var prev byte
				if p&1 == 0 {
					prev = (row[p>>1] >> 4) & 0x0F
				} else {
					prev = row[p>>1] & 0x0F
				}
				if k&1 == 0 {
					cur := (row[k>>1] >> 4) & 0x0F
					row[k>>1] = ((prev + cur) << 4) | (row[k>>1] & 0x0F)
				} else {
					cur := row[k>>1] & 0x0F
					row[k>>1] = (row[k>>1] & 0xF0) | ((prev + cur) & 0x0F)
				}
			}
		}
	case 8:
		rowBytes := width * samples
		for y := 0; y < height; y++ {
			off := y * rowBytes
			if off >= len(buf) {
				break
			}
			end := min(off+rowBytes, len(buf))
			row := buf[off:end]
			for i := samples; i < len(row); i++ {
				row[i] += row[i-samples]
			}
		}
	case 16:
		rowBytes := width * samples * 2
		stride := samples * 2
		for y := 0; y < height; y++ {
			off := y * rowBytes
			if off >= len(buf) {
				break
			}
			end := min(off+rowBytes, len(buf))
			row := buf[off:end]
			for i := stride; i+1 < len(row); i += 2 {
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
	case tiffCompCCITTRLE, tiffCompCCITTGroup3:
		if v, ok := mulUint64(compBytes, 4096); ok {
			return v
		}
		return math.MaxUint64
	case tiffCompCCITTGroup4:
		if v, ok := mulUint64(compBytes, 65536); ok {
			return v
		}
		return math.MaxUint64
	case tiffCompJPEG:
		if v, ok := mulUint64(compBytes, 1024); ok {
			return v
		}
		return math.MaxUint64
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

// tiffSubsampledYCbCrChunkBytes 计算未压缩子采样YCbCr单个条带或瓦片的实际编码字节数
// 入参: dir 已解析的TIFF图像目录, chunkW 块像素宽度, chunkH 块像素高度, samplesPerPlane 单平面每像素通道数, bps 单通道位深, planeIdx 当前平面索引
// 返回: uint64 实际子采样编码字节数, bool 是否命中未压缩子采样YCbCr块
func tiffSubsampledYCbCrChunkBytes(dir *tiffDir, chunkW, chunkH, samplesPerPlane, bps, planeIdx int) (uint64, bool) {
	if dir.compression != tiffCompNone || dir.photometric != tiffPhotoYCbCr || (dir.ycbcrSubSampleH <= 1 && dir.ycbcrSubSampleV <= 1) || (bps != 8 && bps != 16) || chunkW <= 0 || chunkH <= 0 {
		return 0, false
	}
	sh, sv := uint64(dir.ycbcrSubSampleH), uint64(dir.ycbcrSubSampleV)
	sampleBytes := uint64(bps / 8)
	if dir.planarConfig == tiffPlanarChunky && samplesPerPlane == 3 {
		blocksX := (uint64(chunkW) + sh - 1) / sh
		blocksY := (uint64(chunkH) + sv - 1) / sv
		blocks, ok1 := mulUint64(blocksX, blocksY)
		samples, ok2 := mulUint64(blocks, sh*sv+2)
		total, ok3 := mulUint64(samples, sampleBytes)
		if !ok1 || !ok2 || !ok3 {
			return math.MaxUint64, true
		}
		return total, true
	}
	if dir.planarConfig == tiffPlanarSeparate && (planeIdx == 1 || planeIdx == 2) && samplesPerPlane == 1 {
		subW := (uint64(chunkW) + sh - 1) / sh
		subH := (uint64(chunkH) + sv - 1) / sv
		subPx, ok1 := mulUint64(subW, subH)
		total, ok2 := mulUint64(subPx, sampleBytes)
		if !ok1 || !ok2 {
			return math.MaxUint64, true
		}
		return total, true
	}
	return 0, false
}

// tiffSubsampledYCbCrStripNeedBytes 汇总未压缩子采样YCbCr条带布局下全部有效平面所需的实际编码字节总数
// 入参: dir 已解析的TIFF图像目录, samplesPerPlane 单平面每像素通道数, bps 单通道位深, usedPlanes 有效平面数量, planeBytes64 未子采样单平面字节数
// 返回: uint64 实际子采样编码总字节数, bool 是否适用未压缩子采样YCbCr计算
func tiffSubsampledYCbCrStripNeedBytes(dir *tiffDir, samplesPerPlane, bps, usedPlanes int, planeBytes64 uint64) (uint64, bool) {
	if dir.compression != tiffCompNone || dir.photometric != tiffPhotoYCbCr || (dir.ycbcrSubSampleH <= 1 && dir.ycbcrSubSampleV <= 1) || (bps != 8 && bps != 16) {
		return 0, false
	}
	isChunky := dir.planarConfig == tiffPlanarChunky && samplesPerPlane == 3
	isSep := dir.planarConfig == tiffPlanarSeparate && samplesPerPlane == 1
	if !isChunky && !isSep {
		return 0, false
	}
	fullStrips := uint64(dir.height / dir.rowsPerStrip)
	remRows := dir.height % dir.rowsPerStrip
	var total uint64
	for p := 0; p < usedPlanes; p++ {
		var planeNeed uint64
		if fullNeed, ok := tiffSubsampledYCbCrChunkBytes(dir, dir.width, dir.rowsPerStrip, samplesPerPlane, bps, p); ok {
			if fullStrips > 0 {
				v, vok := mulUint64(fullNeed, fullStrips)
				if !vok {
					return math.MaxUint64, true
				}
				planeNeed = v
			}
			if remRows > 0 {
				remNeed, _ := tiffSubsampledYCbCrChunkBytes(dir, dir.width, remRows, samplesPerPlane, bps, p)
				if remNeed > math.MaxUint64-planeNeed {
					return math.MaxUint64, true
				}
				planeNeed += remNeed
			}
		} else {
			planeNeed = planeBytes64
		}
		if planeNeed > math.MaxUint64-total {
			return math.MaxUint64, true
		}
		total += planeNeed
	}
	return total, true
}

// tiffSubsampledYCbCrTileNeedBytes 汇总未压缩子采样YCbCr瓦片布局下全部有效平面所需的实际编码字节总数
// 入参: dir 已解析的TIFF图像目录, samplesPerPlane 单平面每像素通道数, bps 单通道位深, usedPlanes 有效平面数量, tilesPerPlane64 单平面瓦片总数, tileBytes64 未子采样单瓦片字节数
// 返回: uint64 实际子采样编码总字节数, bool 是否适用未压缩子采样YCbCr计算
func tiffSubsampledYCbCrTileNeedBytes(dir *tiffDir, samplesPerPlane, bps, usedPlanes int, tilesPerPlane64, tileBytes64 uint64) (uint64, bool) {
	if dir.compression != tiffCompNone || dir.photometric != tiffPhotoYCbCr || (dir.ycbcrSubSampleH <= 1 && dir.ycbcrSubSampleV <= 1) || (bps != 8 && bps != 16) {
		return 0, false
	}
	isChunky := dir.planarConfig == tiffPlanarChunky && samplesPerPlane == 3
	isSep := dir.planarConfig == tiffPlanarSeparate && samplesPerPlane == 1
	if !isChunky && !isSep {
		return 0, false
	}
	var total uint64
	for p := 0; p < usedPlanes; p++ {
		perTile := tileBytes64
		if rawTile, ok := tiffSubsampledYCbCrChunkBytes(dir, dir.tileWidth, dir.tileLength, samplesPerPlane, bps, p); ok {
			perTile = rawTile
		}
		planeNeed, ok := mulUint64(perTile, tilesPerPlane64)
		if !ok || planeNeed > math.MaxUint64-total {
			return math.MaxUint64, true
		}
		total += planeNeed
	}
	return total, true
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
			uniq := spans[:0]
			for _, sp := range spans {
				if len(uniq) > 0 {
					prev := uniq[len(uniq)-1]
					if sp.start == prev.start && sp.end == prev.end {
						continue
					}
					if sp.start < prev.end {
						return fmt.Errorf("overlapping tiff chunk offsets")
					}
				}
				uniq = append(uniq, sp)
			}
			spans = uniq
		} else {
			uniq := spans[:0]
			for _, sp := range spans {
				if len(uniq) > 0 && sp.start == uniq[len(uniq)-1].start {
					continue
				}
				uniq = append(uniq, sp)
			}
			for i := 1; i < len(uniq); i++ {
				uniq[i-1].end = uniq[i].start
			}
			spans = uniq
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
	case tiffPhotoRGB, tiffPhotoYCbCr:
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
			case tiffPhotoYCbCr:
				s0 := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 0), bps)
				s1 := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 1), bps)
				s2 := tiffSampleToByte(tiffReadSample(planes, dir.planarConfig, rowBytes, dir.samplesPerPix, bps, dir.bo, x, y, 2), bps)
				if dir.compression == tiffCompJPEG && dir.planarConfig != tiffPlanarSeparate {
					r, g, b = s0, s1, s2
				} else if dir.hasYCbCrCoeffs {
					r, g, b = tiffYCbCrToRGB(s0, s1, s2, dir.ycbcrCoeffs)
				} else {
					r, g, b = color.YCbCrToRGB(s0, s1, s2)
				}
				if alphaChannel >= 0 {
					if premulAlpha {
						r, g, b = min(r, a), min(g, a), min(b, a)
					} else {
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

// readBit 从CCITT位流读取单个比特（自动处理FillOrder=2低位优先字节序）
// 返回: uint8 读取到的比特值(0或1), bool 未到达流末尾为true
func (br *ccittBitReader) readBit() (uint8, bool) {
	if br.bitCnt == 0 {
		if br.pos >= len(br.data) {
			return 0, false
		}
		b := br.data[br.pos]
		br.pos++
		if br.lsbFirst {
			b = bits.Reverse8(b)
		}
		br.bitBuf = uint32(b)
		br.bitCnt = 8
	}
	br.bitCnt--
	return uint8((br.bitBuf >> br.bitCnt) & 1), true
}

// alignByte 丢弃当前字节剩余未消费比特以对齐到下一字节边界
func (br *ccittBitReader) alignByte() {
	br.bitBuf = 0
	br.bitCnt = 0
}

// decodeSymbol 沿CCITT霍夫曼解码树读取单个符号，遇到连续零前缀时自动识别EOL或EOF
// 入参: tree 霍夫曼解码树节点切片, zeroPrefixLen 触发EOL标记所需的连续零位数
// 返回: int16 解码得到的符号值或EOL/EOF标记, error 非法码字错误
func (br *ccittBitReader) decodeSymbol(tree []ccittHuffNode, zeroPrefixLen int) (int16, error) {
	cur := 0
	for {
		b, ok := br.readBit()
		if !ok {
			return ccittSymEOF, nil
		}
		next := int(tree[cur].child[b])
		if next == 0 {
			return 0, fmt.Errorf("invalid ccitt huffman code")
		}
		cur = next
		v := tree[cur].val
		if v >= 0 {
			return v, nil
		}
		if v == ccittSymZeroPrefix {
			zeros := zeroPrefixLen
			for {
				nb, nok := br.readBit()
				if !nok {
					return ccittSymEOF, nil
				}
				if nb == 0 {
					zeros++
					continue
				}
				if zeros >= 11 {
					return ccittSymEOL, nil
				}
				return 0, fmt.Errorf("invalid ccitt eol code")
			}
		}
	}
}

// consumeOptionalEOL 在流开头非破坏性探测并消费可选的T.4前导EOL码（含零填充比特）
// 返回: bool 是否消费了前导EOL, bool 是否到达流末尾
func (br *ccittBitReader) consumeOptionalEOL() (bool, bool) {
	saved := *br
	zeros := 0
	for {
		b, ok := br.readBit()
		if !ok {
			return false, true
		}
		if b == 0 {
			zeros++
			continue
		}
		if zeros >= 11 {
			return true, false
		}
		*br = saved
		return false, false
	}
}

// seekNextEOL 向前扫描消费行尾可选零填充并定位下一个T.4 EOL码（>=11个0后跟1个1）
// 返回: bool 是否成功找到并消费EOL, bool 是否到达流末尾
func (br *ccittBitReader) seekNextEOL() (bool, bool) {
	zeros := 0
	for {
		b, ok := br.readBit()
		if !ok {
			return false, true
		}
		if b == 0 {
			zeros++
			continue
		}
		if zeros >= 11 {
			return true, false
		}
		zeros = 0
	}
}
