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
	"context"
	"encoding/binary"
	"fmt"
	stdimg "image"
	"image/color"
	"image/draw"
	"image/gif"
	"image/jpeg"
	"image/png"
	"math"
	"strings"

	"github.com/xiaoqidun/gfxgo/svg"
	"github.com/xiaoqidun/jxrgo"
)

// Info 保存图像格式、像素尺寸与物理DPI分辨率信息
type Info struct {
	Format string
	Width  int
	Height int
	DPIX   float64
	DPIY   float64
}

// Detect 按文件魔数与头结构识别常见光栅与矢量图像格式
// 入参: data 图像原始字节切片
// 返回: string 识别到的图像格式名，无法识别返回空串
func Detect(data []byte) string {
	if len(data) >= 8 && string(data[:8]) == "\x89PNG\r\n\x1a\n" {
		return "png"
	}
	if len(data) >= 3 && data[0] == 0xFF && data[1] == 0xD8 && data[2] == 0xFF {
		return "jpeg"
	}
	if len(data) >= 6 && (string(data[:6]) == "GIF87a" || string(data[:6]) == "GIF89a") {
		return "gif"
	}
	if len(data) >= 14 && data[0] == 'B' && data[1] == 'M' {
		return "bmp"
	}
	if isWebPData(data) {
		return "webp"
	}
	if isTIFFData(data) {
		return "tiff"
	}
	if (len(data) >= 4 && data[0] == 'I' && data[1] == 'I' && data[2] == 0xBC && (data[3] == 0x01 || data[3] == 0x00)) || (len(data) >= 8 && string(data[:8]) == "WMPHOTO\x00") {
		return "jxr"
	}
	if len(data) >= 44 && binary.LittleEndian.Uint32(data[0:4]) == 1 && string(data[40:44]) == " EMF" {
		return "emf"
	}
	if len(data) >= 22 && binary.LittleEndian.Uint32(data[0:4]) == 0x9AC6CDD7 {
		return "wmf"
	}
	if len(data) >= 18 {
		wType := binary.LittleEndian.Uint16(data[0:2])
		wHdr := binary.LittleEndian.Uint16(data[2:4])
		wVer := binary.LittleEndian.Uint16(data[4:6])
		if (wType == 1 || wType == 2) && wHdr == 9 && (wVer == 0x0100 || wVer == 0x0300) {
			return "wmf"
		}
	}
	if isSVGData(data) {
		return "svg"
	}
	return ""
}

// DecodeConfig 探测图像尺寸与颜色模型配置并返回格式名称
// 入参: data 图像原始字节切片
// 返回: stdimg.Config 图像尺寸与颜色模型配置, string 图像格式名, error 探测或格式错误
func DecodeConfig(data []byte) (stdimg.Config, string, error) {
	info, err := Probe(data)
	if err != nil {
		return stdimg.Config{}, "", err
	}
	return stdimg.Config{
		ColorModel: color.RGBAModel,
		Width:      info.Width,
		Height:     info.Height,
	}, info.Format, nil
}

// Probe 探测图像格式、像素宽高及PNG pHYs/JPEG JFIF/Exif/TIFF等物理DPI与方向信息
// 入参: data 图像原始字节切片
// 返回: Info 图像格式、尺寸与分辨率信息, error 探测或格式错误
func Probe(data []byte) (Info, error) {
	format := Detect(data)
	switch format {
	case "png":
		cfg, err := png.DecodeConfig(bytes.NewReader(data))
		if err != nil {
			return Info{}, err
		}
		dpiX, dpiY := parsePNGDPI(data)
		return Info{Format: "png", Width: cfg.Width, Height: cfg.Height, DPIX: dpiX, DPIY: dpiY}, nil
	case "jpeg":
		cfg, err := jpeg.DecodeConfig(bytes.NewReader(data))
		if err != nil {
			return Info{}, err
		}
		dpiX, dpiY, orient := parseJPEGMetadata(data)
		w, h := cfg.Width, cfg.Height
		if orient >= 5 && orient <= 8 {
			w, h = h, w
			dpiX, dpiY = dpiY, dpiX
		}
		return Info{Format: "jpeg", Width: w, Height: h, DPIX: dpiX, DPIY: dpiY}, nil
	case "gif":
		cfg, err := gif.DecodeConfig(bytes.NewReader(data))
		if err != nil {
			return Info{}, err
		}
		return Info{Format: "gif", Width: cfg.Width, Height: cfg.Height}, nil
	case "bmp":
		hdr, err := parseBMPHeader(data)
		if err != nil {
			return Info{}, err
		}
		return Info{Format: "bmp", Width: hdr.width, Height: hdr.height, DPIX: hdr.dpiX, DPIY: hdr.dpiY}, nil
	case "tiff":
		return probeTIFF(data)
	case "webp":
		return probeWebP(data)
	case "jxr":
		dec, err := jxrgo.NewDecoderBytes(context.Background(), data, nil)
		if err != nil {
			return Info{}, err
		}
		defer dec.Close()
		ji := dec.Info()
		return Info{Format: "jxr", Width: ji.Bounds.Dx(), Height: ji.Bounds.Dy(), DPIX: ji.Resolution.X, DPIY: ji.Resolution.Y}, nil
	case "svg":
		doc, err := svg.Parse(context.Background(), bytes.NewReader(data), svg.DecodeOptions{})
		if err != nil {
			return Info{}, err
		}
		w, h := doc.Width(), doc.Height()
		if w <= 0 || h <= 0 {
			if vb, ok := doc.ViewBox(); ok {
				if w <= 0 {
					w = vb.Max.X - vb.Min.X
				}
				if h <= 0 {
					h = vb.Max.Y - vb.Min.Y
				}
			}
		}
		return Info{Format: "svg", Width: int(math.Round(w)), Height: int(math.Round(h))}, nil
	case "emf":
		return probeEMF(data), nil
	case "wmf":
		return probeWMF(data), nil
	default:
		return Info{}, fmt.Errorf("unsupported image format")
	}
}

// Decode 将PNG/JPEG/GIF/BMP/TIFF/WebP/JXR图像解码为预乘*image.RGBA并返回元信息
// 入参: data 图像原始字节切片
// 返回: *stdimg.RGBA 解码后的预乘RGBA图像, Info 图像元信息, error 解码或不支持的格式错误
func Decode(data []byte) (*stdimg.RGBA, Info, error) {
	info, err := Probe(data)
	if err != nil {
		return nil, Info{}, err
	}
	var src stdimg.Image
	switch info.Format {
	case "png":
		src, err = png.Decode(bytes.NewReader(data))
	case "jpeg":
		src, err = jpeg.Decode(bytes.NewReader(data))
		if err != nil {
			return nil, Info{}, err
		}
		rgba := toRGBA(src)
		_, _, orient := parseJPEGMetadata(data)
		if orient >= 2 && orient <= 8 {
			rgba = applyOrientationRGBA(rgba, orient)
		}
		info.Width = rgba.Bounds().Dx()
		info.Height = rgba.Bounds().Dy()
		return rgba, info, nil
	case "gif":
		src, err = gif.Decode(bytes.NewReader(data))
	case "bmp":
		rgba, berr := decodeBMP(data)
		if berr != nil {
			return nil, Info{}, berr
		}
		return rgba, info, nil
	case "tiff":
		return decodeTIFF(data)
	case "webp":
		return decodeWebP(data)
	case "jxr":
		dec, derr := jxrgo.NewDecoderBytes(context.Background(), data, nil)
		if derr != nil {
			return nil, Info{}, derr
		}
		defer dec.Close()
		src, err = dec.DecodeDisplay(context.Background())
	default:
		return nil, Info{}, fmt.Errorf("cannot raster decode format %q", info.Format)
	}
	if err != nil {
		return nil, Info{}, err
	}
	return toRGBA(src), info, nil
}

// JPEGOrientation 解析JPEG字节流EXIF元数据中的方向编号(1-8)，缺失或默认时返回1
// 入参: data JPEG原始字节切片
// 返回: int EXIF方向编号(1-8)
func JPEGOrientation(data []byte) int {
	_, _, orient := parseJPEGMetadata(data)
	return orient
}

// ApplyOrientationRGBA 按EXIF/TIFF Orientation(1-8)对*image.RGBA执行旋转或翻转对齐
// 入参: src 源RGBA图像, orientation EXIF或TIFF方向编号(1-8)
// 返回: *stdimg.RGBA 方向对齐后的RGBA图像
func ApplyOrientationRGBA(src *stdimg.RGBA, orientation int) *stdimg.RGBA {
	return applyOrientationRGBA(src, orientation)
}

// isSVGData 判断字节切片是否为SVG矢量文档
// 入参: data 待检测原始字节切片
// 返回: bool 是否为SVG文档
func isSVGData(data []byte) bool {
	s := bytes.TrimPrefix(data, []byte{0xEF, 0xBB, 0xBF})
	s = bytes.TrimLeft(s, " \t\r\n")
	if len(s) < 4 {
		return false
	}
	if len(s) > 1024 {
		s = s[:1024]
	}
	low := strings.ToLower(string(s))
	if strings.HasPrefix(low, "<svg") {
		return true
	}
	if strings.HasPrefix(low, "<?xml") || strings.HasPrefix(low, "<!doctype") || strings.HasPrefix(low, "<!--") {
		return strings.Contains(low, "<svg")
	}
	return false
}

// parsePNGDPI 扫描PNG块并解析pHYs物理像素密度
// 入参: data PNG原始字节切片
// 返回: float64 水平DPI, float64 垂直DPI
func parsePNGDPI(data []byte) (float64, float64) {
	for pos := 8; pos+12 <= len(data); {
		chunkLen := int(binary.BigEndian.Uint32(data[pos : pos+4]))
		chunkType := string(data[pos+4 : pos+8])
		dataStart := pos + 8
		dataEnd := dataStart + chunkLen
		if chunkLen < 0 || dataEnd+4 > len(data) {
			break
		}
		if chunkType == "pHYs" && chunkLen == 9 {
			ppuX := binary.BigEndian.Uint32(data[dataStart : dataStart+4])
			ppuY := binary.BigEndian.Uint32(data[dataStart+4 : dataStart+8])
			if data[dataStart+8] == 1 && ppuX > 0 && ppuY > 0 {
				return float64(ppuX) * 0.0254, float64(ppuY) * 0.0254
			}
			return 0, 0
		}
		if chunkType == "IDAT" || chunkType == "IEND" {
			break
		}
		pos = dataEnd + 4
	}
	return 0, 0
}

// parseJPEGMetadata 扫描JPEG APP0(JFIF)与APP1(Exif)段解析物理DPI与EXIF方向值
// 入参: data JPEG原始字节切片
// 返回: float64 水平DPI, float64 垂直DPI, int EXIF方向编号(1-8)
func parseJPEGMetadata(data []byte) (float64, float64, int) {
	var jfifX, jfifY, exifX, exifY float64
	orientation := 1
	for pos := 2; pos+2 <= len(data); {
		if data[pos] != 0xFF {
			break
		}
		for pos < len(data) && data[pos] == 0xFF {
			pos++
		}
		if pos >= len(data) {
			break
		}
		marker := data[pos]
		pos++
		if marker == 0xD9 || marker == 0xDA {
			break
		}
		if marker == 0x01 || (marker >= 0xD0 && marker <= 0xD8) {
			continue
		}
		if pos+2 > len(data) {
			break
		}
		segLen := int(binary.BigEndian.Uint16(data[pos : pos+2]))
		if segLen < 2 || pos+segLen > len(data) {
			break
		}
		payload := data[pos+2 : pos+segLen]
		pos += segLen
		if marker == 0xE0 && len(payload) >= 12 && string(payload[:5]) == "JFIF\x00" {
			units := payload[7]
			xd := binary.BigEndian.Uint16(payload[8:10])
			yd := binary.BigEndian.Uint16(payload[10:12])
			if xd > 0 && yd > 0 {
				if units == 1 {
					jfifX, jfifY = float64(xd), float64(yd)
				} else if units == 2 {
					jfifX, jfifY = float64(xd)*2.54, float64(yd)*2.54
				}
			}
		} else if marker == 0xE1 && len(payload) >= 14 && string(payload[:6]) == "Exif\x00\x00" {
			ex, ey, ori := parseExifMeta(payload[6:])
			if ex > 0 && ey > 0 {
				exifX, exifY = ex, ey
			}
			if ori >= 1 && ori <= 8 {
				orientation = ori
			}
		}
	}
	if exifX > 0 && exifY > 0 {
		return exifX, exifY, orientation
	}
	return jfifX, jfifY, orientation
}

// parseExifMeta 从EXIF TIFF IFD0中提取DPI分辨率及Orientation方向值(1-8)
// 入参: tiff EXIF载荷中的TIFF字节切片
// 返回: float64 水平DPI, float64 垂直DPI, int EXIF方向编号(1-8)
func parseExifMeta(tiff []byte) (float64, float64, int) {
	if len(tiff) < 8 {
		return 0, 0, 1
	}
	var bo binary.ByteOrder
	switch string(tiff[:2]) {
	case "II":
		bo = binary.LittleEndian
	case "MM":
		bo = binary.BigEndian
	default:
		return 0, 0, 1
	}
	if bo.Uint16(tiff[2:4]) != 42 {
		return 0, 0, 1
	}
	ifdOff := int(bo.Uint32(tiff[4:8]))
	if ifdOff < 8 || ifdOff+2 > len(tiff) {
		return 0, 0, 1
	}
	count := int(bo.Uint16(tiff[ifdOff : ifdOff+2]))
	var xRes, yRes float64
	unit := uint16(2)
	orientation := 1
	for i := 0; i < count; i++ {
		off := ifdOff + 2 + i*12
		if off+12 > len(tiff) {
			break
		}
		tag := bo.Uint16(tiff[off : off+2])
		typ := bo.Uint16(tiff[off+2 : off+4])
		switch tag {
		case 0x0112:
			if typ == 3 {
				v := int(bo.Uint16(tiff[off+8 : off+10]))
				if v >= 1 && v <= 8 {
					orientation = v
				}
			}
		case 0x011A, 0x011B:
			if typ == 5 {
				valOff := int(bo.Uint32(tiff[off+8 : off+12]))
				if valOff >= 0 && valOff+8 <= len(tiff) {
					num := bo.Uint32(tiff[valOff : valOff+4])
					den := bo.Uint32(tiff[valOff+4 : valOff+8])
					if den > 0 {
						v := float64(num) / float64(den)
						if tag == 0x011A {
							xRes = v
						} else {
							yRes = v
						}
					}
				}
			}
		case 0x0128:
			if typ == 3 {
				unit = bo.Uint16(tiff[off+8 : off+10])
			}
		}
	}
	if xRes <= 0 || yRes <= 0 {
		return 0, 0, orientation
	}
	if unit == 2 {
		return xRes, yRes, orientation
	}
	if unit == 3 {
		return xRes * 2.54, yRes * 2.54, orientation
	}
	return 0, 0, orientation
}

// applyOrientationRGBA 按EXIF/TIFF Orientation(1-8)对*image.RGBA执行旋转或翻转对齐
// 入参: src 源RGBA图像, orientation EXIF或TIFF方向编号(1-8)
// 返回: *stdimg.RGBA 方向对齐后的RGBA图像
func applyOrientationRGBA(src *stdimg.RGBA, orientation int) *stdimg.RGBA {
	if src == nil || orientation <= 1 || orientation > 8 {
		return src
	}
	w, h := src.Bounds().Dx(), src.Bounds().Dy()
	dstW, dstH := w, h
	if orientation >= 5 {
		dstW, dstH = h, w
	}
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, dstW, dstH))
	for dy := 0; dy < dstH; dy++ {
		dstRow := dst.Pix[dy*dst.Stride:]
		for dx := 0; dx < dstW; dx++ {
			sx, sy := dx, dy
			switch orientation {
			case 2:
				sx = w - 1 - dx
			case 3:
				sx, sy = w-1-dx, h-1-dy
			case 4:
				sy = h - 1 - dy
			case 5:
				sx, sy = dy, dx
			case 6:
				sx, sy = dy, h-1-dx
			case 7:
				sx, sy = w-1-dy, h-1-dx
			case 8:
				sx, sy = w-1-dy, dx
			}
			so := sy*src.Stride + sx*4
			do := dx * 4
			dstRow[do] = src.Pix[so]
			dstRow[do+1] = src.Pix[so+1]
			dstRow[do+2] = src.Pix[so+2]
			dstRow[do+3] = src.Pix[so+3]
		}
	}
	return dst
}

// probeEMF 解析EMF头部的逻辑边界或物理框尺寸
// 入参: data EMF原始字节切片
// 返回: Info 解析后的EMF尺寸与分辨率信息
func probeEMF(data []byte) Info {
	info := Info{Format: "emf"}
	if len(data) < 88 {
		return info
	}
	bLeft := int(int32(binary.LittleEndian.Uint32(data[8:12])))
	bTop := int(int32(binary.LittleEndian.Uint32(data[12:16])))
	bRight := int(int32(binary.LittleEndian.Uint32(data[16:20])))
	bBottom := int(int32(binary.LittleEndian.Uint32(data[20:24])))
	devW := binary.LittleEndian.Uint32(data[72:76])
	devH := binary.LittleEndian.Uint32(data[76:80])
	mmW := binary.LittleEndian.Uint32(data[80:84])
	mmH := binary.LittleEndian.Uint32(data[84:88])
	if devW > 0 && mmW > 0 {
		info.DPIX = float64(devW) * 25.4 / float64(mmW)
	}
	if devH > 0 && mmH > 0 {
		info.DPIY = float64(devH) * 25.4 / float64(mmH)
	}
	if bRight > bLeft && bBottom > bTop {
		info.Width = bRight - bLeft
		info.Height = bBottom - bTop
		return info
	}
	fLeft := int32(binary.LittleEndian.Uint32(data[24:28]))
	fTop := int32(binary.LittleEndian.Uint32(data[28:32]))
	fRight := int32(binary.LittleEndian.Uint32(data[32:36]))
	fBottom := int32(binary.LittleEndian.Uint32(data[36:40]))
	if fRight > fLeft && fBottom > fTop {
		dpiX, dpiY := info.DPIX, info.DPIY
		if dpiX <= 0 {
			dpiX = 96
		}
		if dpiY <= 0 {
			dpiY = 96
		}
		info.Width = int(math.Round(float64(fRight-fLeft) / 2540.0 * dpiX))
		info.Height = int(math.Round(float64(fBottom-fTop) / 2540.0 * dpiY))
	}
	return info
}

// probeWMF 解析Aldus Placeable WMF头部的尺寸与每英寸逻辑单位
// 入参: data WMF原始字节切片
// 返回: Info 解析后的WMF尺寸与分辨率信息
func probeWMF(data []byte) Info {
	info := Info{Format: "wmf"}
	if len(data) >= 22 && binary.LittleEndian.Uint32(data[0:4]) == 0x9AC6CDD7 {
		left := int(int16(binary.LittleEndian.Uint16(data[6:8])))
		top := int(int16(binary.LittleEndian.Uint16(data[8:10])))
		right := int(int16(binary.LittleEndian.Uint16(data[10:12])))
		bottom := int(int16(binary.LittleEndian.Uint16(data[12:14])))
		inch := binary.LittleEndian.Uint16(data[14:16])
		w := right - left
		if w < 0 {
			w = -w
		}
		h := bottom - top
		if h < 0 {
			h = -h
		}
		info.Width = w
		info.Height = h
		if inch > 0 {
			info.DPIX = float64(inch)
			info.DPIY = float64(inch)
		}
	}
	return info
}

// cmykPixelToSRGB 将CMYK四通道墨量转换为sRGB三通道字节值
// 入参: c 青色通道, m 品红通道, y 黄色通道, k 黑色通道
// 返回: uint8 红色通道, uint8 绿色通道, uint8 蓝色通道
func cmykPixelToSRGB(c, m, y, k uint8) (uint8, uint8, uint8) {
	invK := uint32(255 - k)
	r := uint8((uint32(255-c)*invK + 127) / 255)
	g := uint8((uint32(255-m)*invK + 127) / 255)
	b := uint8((uint32(255-y)*invK + 127) / 255)
	return r, g, b
}

// cmykImageToRGBA 将4通道*image.CMYK高速转换为原点在(0,0)的*image.RGBA
// 入参: src 源CMYK图像
// 返回: *stdimg.RGBA 转换后的RGBA图像
func cmykImageToRGBA(src *stdimg.CMYK) *stdimg.RGBA {
	b := src.Bounds()
	w, h := b.Dx(), b.Dy()
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, w, h))
	for y := 0; y < h; y++ {
		srcRow := src.Pix[y*src.Stride:]
		dstRow := dst.Pix[y*dst.Stride:]
		for x := 0; x < w; x++ {
			so := x * 4
			r, g, bl := cmykPixelToSRGB(srcRow[so], srcRow[so+1], srcRow[so+2], srcRow[so+3])
			dstRow[so], dstRow[so+1], dstRow[so+2], dstRow[so+3] = r, g, bl, 255
		}
	}
	return dst
}

// premulByte 将直通颜色分量按Alpha值预乘到0-255
// 入参: c 直通颜色分量, a Alpha透明度值
// 返回: uint8 预乘后的颜色分量
func premulByte(c, a uint8) uint8 {
	if a == 255 {
		return c
	}
	if a == 0 {
		return 0
	}
	return uint8((uint32(c)*uint32(a) + 127) / 255)
}

// toRGBA 将任意标准image.Image归一化为原点在(0,0)的预乘*image.RGBA（含CMYK专用快速转换）
// 入参: src 源标准图像对象
// 返回: *stdimg.RGBA 归一化后的预乘RGBA图像
func toRGBA(src stdimg.Image) *stdimg.RGBA {
	b := src.Bounds()
	if rgba, ok := src.(*stdimg.RGBA); ok && b.Min.X == 0 && b.Min.Y == 0 {
		return rgba
	}
	if cmyk, ok := src.(*stdimg.CMYK); ok {
		return cmykImageToRGBA(cmyk)
	}
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, b.Dx(), b.Dy()))
	draw.Draw(dst, dst.Bounds(), src, b.Min, draw.Src)
	return dst
}
