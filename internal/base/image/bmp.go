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
	"encoding/binary"
	"fmt"
	stdimg "image"
	"math/bits"
)

// BMP压缩编码类型常量
const (
	bmpCompressionRGB            = 0
	bmpCompressionRLE8           = 1
	bmpCompressionRLE4           = 2
	bmpCompressionBitfields      = 3
	bmpCompressionAlphaBitfields = 6
)

// bmpHeader 保存解析后的BMP文件与DIB头关键参数
type bmpHeader struct {
	width       int
	height      int
	topDown     bool
	bpp         int
	compression uint32
	pixelOffset int
	dibSize     int
	clrUsed     uint32
	dpiX        float64
	dpiY        float64
	rMask       uint32
	gMask       uint32
	bMask       uint32
	aMask       uint32
}

// parseBMPHeader 解析BMP文件头与DIB头（支持Core、V1-V5、位掩码及RLE压缩头）
// 入参: data BMP原始字节切片
// 返回: bmpHeader 解析后的BMP头结构, error 格式或尺寸错误
func parseBMPHeader(data []byte) (bmpHeader, error) {
	if len(data) < 26 || data[0] != 'B' || data[1] != 'M' {
		return bmpHeader{}, fmt.Errorf("invalid bmp header")
	}
	pixelOffset := int(binary.LittleEndian.Uint32(data[10:14]))
	dibSize := int(binary.LittleEndian.Uint32(data[14:18]))
	if dibSize < 12 || 14+dibSize > len(data) {
		return bmpHeader{}, fmt.Errorf("invalid bmp dib header size")
	}
	hdr := bmpHeader{pixelOffset: pixelOffset, dibSize: dibSize}
	if dibSize == 12 {
		hdr.width = int(binary.LittleEndian.Uint16(data[18:20]))
		hdr.height = int(binary.LittleEndian.Uint16(data[20:22]))
		hdr.bpp = int(binary.LittleEndian.Uint16(data[24:26]))
		hdr.compression = bmpCompressionRGB
	} else {
		if dibSize < 40 {
			return bmpHeader{}, fmt.Errorf("unsupported bmp dib header size %d", dibSize)
		}
		hdr.width = int(int32(binary.LittleEndian.Uint32(data[18:22])))
		rawH := int(int32(binary.LittleEndian.Uint32(data[22:26])))
		if rawH < 0 {
			hdr.topDown = true
			hdr.height = -rawH
		} else {
			hdr.height = rawH
		}
		hdr.bpp = int(binary.LittleEndian.Uint16(data[28:30]))
		hdr.compression = binary.LittleEndian.Uint32(data[30:34])
		xPPM := int32(binary.LittleEndian.Uint32(data[38:42]))
		yPPM := int32(binary.LittleEndian.Uint32(data[42:46]))
		if xPPM > 0 && yPPM > 0 {
			hdr.dpiX = float64(xPPM) * 0.0254
			hdr.dpiY = float64(yPPM) * 0.0254
		}
		hdr.clrUsed = binary.LittleEndian.Uint32(data[46:50])
		if hdr.compression == bmpCompressionBitfields || hdr.compression == bmpCompressionAlphaBitfields {
			if dibSize >= 56 {
				hdr.rMask = binary.LittleEndian.Uint32(data[54:58])
				hdr.gMask = binary.LittleEndian.Uint32(data[58:62])
				hdr.bMask = binary.LittleEndian.Uint32(data[62:66])
				hdr.aMask = binary.LittleEndian.Uint32(data[66:70])
			} else if dibSize >= 52 {
				hdr.rMask = binary.LittleEndian.Uint32(data[54:58])
				hdr.gMask = binary.LittleEndian.Uint32(data[58:62])
				hdr.bMask = binary.LittleEndian.Uint32(data[62:66])
			} else if 14+dibSize+12 <= len(data) {
				maskOff := 14 + dibSize
				hdr.rMask = binary.LittleEndian.Uint32(data[maskOff : maskOff+4])
				hdr.gMask = binary.LittleEndian.Uint32(data[maskOff+4 : maskOff+8])
				hdr.bMask = binary.LittleEndian.Uint32(data[maskOff+8 : maskOff+12])
				if (hdr.compression == bmpCompressionAlphaBitfields || maskOff+16 <= pixelOffset) && maskOff+16 <= len(data) {
					hdr.aMask = binary.LittleEndian.Uint32(data[maskOff+12 : maskOff+16])
				}
			}
		} else if hdr.compression == bmpCompressionRGB && hdr.bpp == 16 {
			hdr.rMask = 0x7C00
			hdr.gMask = 0x03E0
			hdr.bMask = 0x001F
		}
	}
	if hdr.width <= 0 || hdr.height <= 0 {
		return bmpHeader{}, fmt.Errorf("invalid bmp dimensions")
	}
	return hdr, nil
}

// parseBMPPalette 解析索引色BMP的调色板表项
// 入参: data BMP原始字节切片, hdr 已解析的BMP头结构
// 返回: [][4]uint8 RGBA8调色板切片
func parseBMPPalette(data []byte, hdr bmpHeader) [][4]uint8 {
	entrySize := 4
	if hdr.dibSize == 12 {
		entrySize = 3
	}
	palOff := 14 + hdr.dibSize
	palCount := int(hdr.clrUsed)
	if palCount == 0 {
		palCount = 1 << hdr.bpp
	}
	maxAvail := (hdr.pixelOffset - palOff) / entrySize
	if maxAvail < 0 {
		maxAvail = 0
	}
	if palCount > maxAvail {
		palCount = maxAvail
	}
	palette := make([][4]uint8, 1<<hdr.bpp)
	for i := 0; i < palCount && i < len(palette); i++ {
		off := palOff + i*entrySize
		if off+3 > len(data) {
			break
		}
		palette[i] = [4]uint8{data[off+2], data[off+1], data[off], 255}
	}
	return palette
}

// decodeBMP 解码1/4/8/16/24/32位BI_RGB、BI_BITFIELDS、RLE4与RLE8格式BMP为*image.RGBA
// 入参: data BMP原始字节切片
// 返回: *stdimg.RGBA 解码后的预乘RGBA图像, error 格式或解码错误
func decodeBMP(data []byte) (*stdimg.RGBA, error) {
	hdr, err := parseBMPHeader(data)
	if err != nil {
		return nil, err
	}
	if hdr.pixelOffset < 0 || hdr.pixelOffset > len(data) {
		return nil, fmt.Errorf("truncated bmp pixel offset")
	}
	switch hdr.compression {
	case bmpCompressionRLE8:
		if hdr.bpp != 8 {
			return nil, fmt.Errorf("invalid bmp rle8 bit depth %d", hdr.bpp)
		}
		return decodeBMPRLE8(data, hdr, parseBMPPalette(data, hdr))
	case bmpCompressionRLE4:
		if hdr.bpp != 4 {
			return nil, fmt.Errorf("invalid bmp rle4 bit depth %d", hdr.bpp)
		}
		return decodeBMPRLE4(data, hdr, parseBMPPalette(data, hdr))
	case bmpCompressionRGB:
	case bmpCompressionBitfields, bmpCompressionAlphaBitfields:
		if hdr.bpp != 16 && hdr.bpp != 32 {
			return nil, fmt.Errorf("unsupported bmp bitfields depth %d", hdr.bpp)
		}
	default:
		return nil, fmt.Errorf("unsupported bmp compression %d", hdr.compression)
	}
	switch hdr.bpp {
	case 1, 4, 8, 16, 24, 32:
	default:
		return nil, fmt.Errorf("unsupported bmp bit depth %d", hdr.bpp)
	}
	rowStride := ((hdr.width*hdr.bpp + 31) / 32) * 4
	if int64(hdr.pixelOffset)+int64(rowStride)*int64(hdr.height) > int64(len(data)) {
		return nil, fmt.Errorf("truncated bmp pixel data")
	}
	var palette [][4]uint8
	if hdr.bpp <= 8 {
		palette = parseBMPPalette(data, hdr)
	}
	hasAlpha := false
	if hdr.bpp == 32 && hdr.compression == bmpCompressionRGB {
		for y := 0; y < hdr.height && !hasAlpha; y++ {
			row := data[hdr.pixelOffset+y*rowStride:]
			for x := 0; x < hdr.width; x++ {
				if row[x*4+3] != 0 {
					hasAlpha = true
					break
				}
			}
		}
	}
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, hdr.width, hdr.height))
	for y := 0; y < hdr.height; y++ {
		srcY := hdr.height - 1 - y
		if hdr.topDown {
			srcY = y
		}
		row := data[hdr.pixelOffset+srcY*rowStride:]
		dstRow := dst.Pix[y*dst.Stride:]
		switch hdr.bpp {
		case 1:
			for x := 0; x < hdr.width; x++ {
				idx := (row[x>>3] >> uint(7-(x&7))) & 1
				c := palette[idx]
				o := x * 4
				dstRow[o], dstRow[o+1], dstRow[o+2], dstRow[o+3] = c[0], c[1], c[2], 255
			}
		case 4:
			for x := 0; x < hdr.width; x++ {
				b := row[x>>1]
				var idx uint8
				if x&1 == 0 {
					idx = b >> 4
				} else {
					idx = b & 0x0F
				}
				c := palette[idx]
				o := x * 4
				dstRow[o], dstRow[o+1], dstRow[o+2], dstRow[o+3] = c[0], c[1], c[2], 255
			}
		case 8:
			for x := 0; x < hdr.width; x++ {
				c := palette[row[x]]
				o := x * 4
				dstRow[o], dstRow[o+1], dstRow[o+2], dstRow[o+3] = c[0], c[1], c[2], 255
			}
		case 16:
			for x := 0; x < hdr.width; x++ {
				px := uint32(binary.LittleEndian.Uint16(row[x*2 : x*2+2]))
				r := extractBitfield(px, hdr.rMask)
				g := extractBitfield(px, hdr.gMask)
				b := extractBitfield(px, hdr.bMask)
				a := uint8(255)
				if hdr.aMask != 0 {
					a = extractBitfield(px, hdr.aMask)
					r = premulByte(r, a)
					g = premulByte(g, a)
					b = premulByte(b, a)
				}
				do := x * 4
				dstRow[do], dstRow[do+1], dstRow[do+2], dstRow[do+3] = r, g, b, a
			}
		case 24:
			for x := 0; x < hdr.width; x++ {
				so := x * 3
				do := x * 4
				dstRow[do], dstRow[do+1], dstRow[do+2], dstRow[do+3] = row[so+2], row[so+1], row[so], 255
			}
		case 32:
			if hdr.compression == bmpCompressionBitfields || hdr.compression == bmpCompressionAlphaBitfields {
				for x := 0; x < hdr.width; x++ {
					px := binary.LittleEndian.Uint32(row[x*4 : x*4+4])
					r := extractBitfield(px, hdr.rMask)
					g := extractBitfield(px, hdr.gMask)
					b := extractBitfield(px, hdr.bMask)
					a := uint8(255)
					if hdr.aMask != 0 {
						a = extractBitfield(px, hdr.aMask)
						r = premulByte(r, a)
						g = premulByte(g, a)
						b = premulByte(b, a)
					}
					do := x * 4
					dstRow[do], dstRow[do+1], dstRow[do+2], dstRow[do+3] = r, g, b, a
				}
			} else {
				for x := 0; x < hdr.width; x++ {
					so := x * 4
					r, g, b, a := row[so+2], row[so+1], row[so], uint8(255)
					if hasAlpha {
						a = row[so+3]
						r = premulByte(r, a)
						g = premulByte(g, a)
						b = premulByte(b, a)
					}
					dstRow[so], dstRow[so+1], dstRow[so+2], dstRow[so+3] = r, g, b, a
				}
			}
		}
	}
	return dst, nil
}

// decodeBMPRLE8 解码8位游程压缩BI_RLE8位图为*image.RGBA
// 入参: data BMP原始字节切片, hdr 已解析的BMP头结构, palette 索引色调色板
// 返回: *stdimg.RGBA 解码后的RGBA图像, error 解码错误
func decodeBMPRLE8(data []byte, hdr bmpHeader, palette [][4]uint8) (*stdimg.RGBA, error) {
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, hdr.width, hdr.height))
	src := data[hdr.pixelOffset:]
	pos, x, y := 0, 0, 0
	put := func(px, py int, idx uint8) {
		if px < 0 || px >= hdr.width || py < 0 || py >= hdr.height {
			return
		}
		dy := hdr.height - 1 - py
		if hdr.topDown {
			dy = py
		}
		c := palette[idx]
		o := dy*dst.Stride + px*4
		dst.Pix[o], dst.Pix[o+1], dst.Pix[o+2], dst.Pix[o+3] = c[0], c[1], c[2], 255
	}
	for pos+2 <= len(src) {
		count := int(src[pos])
		val := src[pos+1]
		pos += 2
		if count > 0 {
			for i := 0; i < count; i++ {
				put(x, y, val)
				x++
			}
			continue
		}
		switch val {
		case 0:
			x = 0
			y++
		case 1:
			return dst, nil
		case 2:
			if pos+2 > len(src) {
				return dst, nil
			}
			x += int(src[pos])
			y += int(src[pos+1])
			pos += 2
		default:
			n := int(val)
			if pos+n > len(src) {
				n = len(src) - pos
			}
			for i := 0; i < n; i++ {
				put(x, y, src[pos+i])
				x++
			}
			pos += n
			if n&1 != 0 && pos < len(src) {
				pos++
			}
		}
	}
	return dst, nil
}

// decodeBMPRLE4 解码4位游程压缩BI_RLE4位图为*image.RGBA
// 入参: data BMP原始字节切片, hdr 已解析的BMP头结构, palette 索引色调色板
// 返回: *stdimg.RGBA 解码后的RGBA图像, error 解码错误
func decodeBMPRLE4(data []byte, hdr bmpHeader, palette [][4]uint8) (*stdimg.RGBA, error) {
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, hdr.width, hdr.height))
	src := data[hdr.pixelOffset:]
	pos, x, y := 0, 0, 0
	put := func(px, py int, idx uint8) {
		if px < 0 || px >= hdr.width || py < 0 || py >= hdr.height {
			return
		}
		dy := hdr.height - 1 - py
		if hdr.topDown {
			dy = py
		}
		c := palette[idx&0x0F]
		o := dy*dst.Stride + px*4
		dst.Pix[o], dst.Pix[o+1], dst.Pix[o+2], dst.Pix[o+3] = c[0], c[1], c[2], 255
	}
	for pos+2 <= len(src) {
		count := int(src[pos])
		val := src[pos+1]
		pos += 2
		if count > 0 {
			hi, lo := val>>4, val&0x0F
			for i := 0; i < count; i++ {
				if i&1 == 0 {
					put(x, y, hi)
				} else {
					put(x, y, lo)
				}
				x++
			}
			continue
		}
		switch val {
		case 0:
			x = 0
			y++
		case 1:
			return dst, nil
		case 2:
			if pos+2 > len(src) {
				return dst, nil
			}
			x += int(src[pos])
			y += int(src[pos+1])
			pos += 2
		default:
			n := int(val)
			byteLen := (n + 1) / 2
			if pos+byteLen > len(src) {
				byteLen = len(src) - pos
				n = byteLen * 2
			}
			for i := 0; i < n; i++ {
				b := src[pos+i/2]
				if i&1 == 0 {
					put(x, y, b>>4)
				} else {
					put(x, y, b&0x0F)
				}
				x++
			}
			pos += byteLen
			if byteLen&1 != 0 && pos < len(src) {
				pos++
			}
		}
	}
	return dst, nil
}

// extractBitfield 按位掩码提取颜色通道并线性映射到0-255
// 入参: px 像素原始位字段值, mask 通道位掩码
// 返回: uint8 映射后的8位通道值
func extractBitfield(px, mask uint32) uint8 {
	if mask == 0 {
		return 0
	}
	shift := uint(bits.TrailingZeros32(mask))
	maxVal := mask >> shift
	if maxVal == 0 {
		return 0
	}
	val := (px & mask) >> shift
	return uint8((uint64(val)*255 + uint64(maxVal)/2) / uint64(maxVal))
}
