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
	"encoding/binary"
	"fmt"
	stdimg "image"
	"math"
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
	pixelOffset uint64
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
	pixelOffset := uint64(binary.LittleEndian.Uint32(data[10:14]))
	rawDIBSize := binary.LittleEndian.Uint32(data[14:18])
	if rawDIBSize < 12 || uint64(rawDIBSize) > uint64(len(data)-14) {
		return bmpHeader{}, fmt.Errorf("invalid bmp dib header size")
	}
	dibSize := int(rawDIBSize)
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
		rawW := int64(int32(binary.LittleEndian.Uint32(data[18:22])))
		rawH := int64(int32(binary.LittleEndian.Uint32(data[22:26])))
		if rawW <= 0 || rawH == 0 || rawH == math.MinInt32 {
			return bmpHeader{}, fmt.Errorf("invalid bmp dimensions")
		}
		if rawH < 0 {
			hdr.topDown = true
			rawH = -rawH
		}
		if rawW > int64(math.MaxInt) || rawH > int64(math.MaxInt) {
			return bmpHeader{}, fmt.Errorf("invalid bmp dimensions")
		}
		hdr.width = int(rawW)
		hdr.height = int(rawH)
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
			} else {
				maskOff := 14 + dibSize
				needMask := 12
				if hdr.compression == bmpCompressionAlphaBitfields {
					needMask = 16
				}
				if len(data)-maskOff < needMask {
					return bmpHeader{}, fmt.Errorf("truncated bmp bitfields")
				}
				hdr.rMask = binary.LittleEndian.Uint32(data[maskOff : maskOff+4])
				hdr.gMask = binary.LittleEndian.Uint32(data[maskOff+4 : maskOff+8])
				hdr.bMask = binary.LittleEndian.Uint32(data[maskOff+8 : maskOff+12])
				if hdr.compression == bmpCompressionAlphaBitfields {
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
	palOff := uint64(14 + hdr.dibSize)
	maxPalette := 1 << uint(hdr.bpp)
	palCount := maxPalette
	if hdr.clrUsed > 0 && uint64(hdr.clrUsed) < uint64(maxPalette) {
		palCount = int(hdr.clrUsed)
	}
	maxAvail := 0
	if hdr.pixelOffset > palOff {
		avail := (hdr.pixelOffset - palOff) / uint64(entrySize)
		if avail >= uint64(maxPalette) {
			maxAvail = maxPalette
		} else {
			maxAvail = int(avail)
		}
	}
	if palCount > maxAvail {
		palCount = maxAvail
	}
	palette := make([][4]uint8, maxPalette)
	for i := 0; i < palCount; i++ {
		off64 := palOff + uint64(i)*uint64(entrySize)
		if off64 > uint64(len(data)) || uint64(len(data))-off64 < 3 {
			break
		}
		off := int(off64)
		palette[i] = [4]uint8{data[off+2], data[off+1], data[off], 255}
	}
	return palette
}

// decodeBMPRLE8 解码8位游程压缩BI_RLE8位图为*image.RGBA
// 入参: src RLE8像素载荷字节切片, hdr 已解析的BMP头结构, palette 索引色调色板
// 返回: *stdimg.RGBA 解码后的RGBA图像, error 解码错误
func decodeBMPRLE8(src []byte, hdr bmpHeader, palette [][4]uint8) (*stdimg.RGBA, error) {
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, hdr.width, hdr.height))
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
	for len(src)-pos >= 2 {
		if y >= hdr.height {
			break
		}
		count := int(src[pos])
		val := src[pos+1]
		pos += 2
		if count > 0 {
			for i := 0; i < count; i++ {
				if x < hdr.width {
					put(x, y, val)
					x++
				}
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
			if len(src)-pos < 2 {
				return dst, nil
			}
			dx := int(src[pos])
			dy := int(src[pos+1])
			pos += 2
			if dx > hdr.width-x {
				x = hdr.width
			} else {
				x += dx
			}
			if dy > hdr.height-y {
				y = hdr.height
			} else {
				y += dy
			}
		default:
			n := int(val)
			if n > len(src)-pos {
				n = len(src) - pos
			}
			for i := 0; i < n; i++ {
				if x < hdr.width {
					put(x, y, src[pos+i])
					x++
				}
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
// 入参: src RLE4像素载荷字节切片, hdr 已解析的BMP头结构, palette 索引色调色板
// 返回: *stdimg.RGBA 解码后的RGBA图像, error 解码错误
func decodeBMPRLE4(src []byte, hdr bmpHeader, palette [][4]uint8) (*stdimg.RGBA, error) {
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, hdr.width, hdr.height))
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
	for len(src)-pos >= 2 {
		if y >= hdr.height {
			break
		}
		count := int(src[pos])
		val := src[pos+1]
		pos += 2
		if count > 0 {
			hi, lo := val>>4, val&0x0F
			for i := 0; i < count; i++ {
				if x < hdr.width {
					if i&1 == 0 {
						put(x, y, hi)
					} else {
						put(x, y, lo)
					}
					x++
				}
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
			if len(src)-pos < 2 {
				return dst, nil
			}
			dx := int(src[pos])
			dy := int(src[pos+1])
			pos += 2
			if dx > hdr.width-x {
				x = hdr.width
			} else {
				x += dx
			}
			if dy > hdr.height-y {
				y = hdr.height
			} else {
				y += dy
			}
		default:
			n := int(val)
			byteLen := (n + 1) / 2
			if byteLen > len(src)-pos {
				byteLen = len(src) - pos
				n = byteLen * 2
			}
			for i := 0; i < n; i++ {
				if x < hdr.width {
					b := src[pos+i/2]
					if i&1 == 0 {
						put(x, y, b>>4)
					} else {
						put(x, y, b&0x0F)
					}
					x++
				}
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
