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
	"compress/gzip"
	"context"
	"encoding/binary"
	"fmt"
	stdimg "image"
	"image/color"
	"image/draw"
	"image/gif"
	"image/jpeg"
	"image/png"
	"io"
	"math"
	"math/bits"
	"strings"

	"github.com/xiaoqidun/gfxgo/svg"
	"github.com/xiaoqidun/jxrgo"
)

// 解码像素、内部缓冲与压缩放大防护边界常量
const (
	maxDecodePixels             = uint64(1) << (25 + (^uint(0)>>63)*3)
	maxDecodeAllocBytes         = uint64(1) << (27 + (^uint(0)>>63)*3)
	maxUncheckedAmplifyPixels   = uint64(4) << 20
	maxUncheckedAllocBytes      = uint64(4) << 20
	maxAmplifyPixelsPerByte     = uint64(4096)
	maxVP8LPackedPixelsPerByte  = uint64(8192)
	maxVP8LAmplifyPixelsPerByte = maxVP8LPackedPixelsPerByte * 8
	maxGzipMetafileBytes        = 64 << 20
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
	if mf := detectRawMetafile(data); mf != "" {
		return mf
	}
	if isGzipData(data) {
		if _, mf, ok := gunzipMetafileHeader(data); ok {
			return mf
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
	if isGzipData(data) {
		hdr, format, ok := gunzipMetafileHeader(data)
		if !ok {
			return Info{}, fmt.Errorf("unsupported image format")
		}
		if format == "emf" {
			return probeEMF(hdr), nil
		}
		return probeWMF(hdr), nil
	}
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
		w, h, _, _, _, err := scanGIFFrameBounds(data, cfg.Width, cfg.Height)
		if err != nil {
			return Info{}, err
		}
		return Info{Format: "gif", Width: w, Height: h}, nil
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
		if math.IsInf(w, 1) || math.IsInf(h, 1) {
			return Info{}, fmt.Errorf("svg dimensions exceed limit")
		}
		if math.IsNaN(w) || math.IsInf(w, -1) || w <= 0 {
			w = 0
		}
		if math.IsNaN(h) || math.IsInf(h, -1) || h <= 0 {
			h = 0
		}
		if w == 0 || h == 0 {
			if vb, ok := doc.ViewBox(); ok {
				if w == 0 {
					vbW := vb.Max.X - vb.Min.X
					if math.IsInf(vbW, 1) {
						return Info{}, fmt.Errorf("svg dimensions exceed limit")
					}
					if !math.IsNaN(vbW) && !math.IsInf(vbW, -1) && vbW > 0 {
						w = vbW
					}
				}
				if h == 0 {
					vbH := vb.Max.Y - vb.Min.Y
					if math.IsInf(vbH, 1) {
						return Info{}, fmt.Errorf("svg dimensions exceed limit")
					}
					if !math.IsNaN(vbH) && !math.IsInf(vbH, -1) && vbH > 0 {
						h = vbH
					}
				}
			}
		}
		iw, okW := roundSVGDim(w)
		ih, okH := roundSVGDim(h)
		if !okW || !okH {
			return Info{}, fmt.Errorf("svg dimensions exceed limit")
		}
		return Info{Format: "svg", Width: iw, Height: ih}, nil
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
	switch info.Format {
	case "png", "jpeg", "bmp", "tiff", "webp", "jxr":
		if derr := checkRasterStreamSize(info.Format, info.Width, info.Height, len(data)); derr != nil {
			return nil, Info{}, derr
		}
	case "gif":
		if derr := checkDecodeDimensions(info.Width, info.Height); derr != nil {
			return nil, Info{}, derr
		}
		_, _, firstW, firstH, hasFrame, ferr := scanGIFFrameBounds(data, info.Width, info.Height)
		if ferr != nil {
			return nil, Info{}, ferr
		}
		if hasFrame {
			if derr := checkRasterStreamSize("gif", firstW, firstH, len(data)); derr != nil {
				return nil, Info{}, derr
			}
		}
	default:
		return nil, Info{}, fmt.Errorf("cannot raster decode format %q", info.Format)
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
		b := src.Bounds()
		if derr := checkDecodeDimensions(b.Dx(), b.Dy()); derr != nil {
			return nil, Info{}, derr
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
	}
	if err != nil {
		return nil, Info{}, err
	}
	b := src.Bounds()
	if derr := checkDecodeDimensions(b.Dx(), b.Dy()); derr != nil {
		return nil, Info{}, derr
	}
	rgba := toRGBA(src)
	info.Width = rgba.Bounds().Dx()
	info.Height = rgba.Bounds().Dy()
	return rgba, info, nil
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

// isGzipData 判断字节切片头部是否具备Gzip魔数
// 入参: data 待检测原始字节切片
// 返回: bool 是否具备Gzip魔数
func isGzipData(data []byte) bool {
	return len(data) >= 10 && data[0] == 0x1F && data[1] == 0x8B
}

// detectRawMetafile 按未压缩EMF或WMF头部结构识别元文件格式
// 入参: data 未压缩原始字节切片
// 返回: string 识别到的元文件格式名("emf"或"wmf")，非元文件返回空串
func detectRawMetafile(data []byte) string {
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
	return ""
}

// gunzipMetafileHeader 受安全解压上限保护地解压Gzip压缩元文件探头并校验完整流不超限
// 入参: data Gzip压缩字节切片
// 返回: []byte 解压后的元文件头部探头字节, string 识别到的格式名("emf"或"wmf"), bool 是否为有效压缩元文件
func gunzipMetafileHeader(data []byte) ([]byte, string, bool) {
	if !isGzipData(data) {
		return nil, "", false
	}
	zr, err := gzip.NewReader(bytes.NewReader(data))
	if err != nil {
		return nil, "", false
	}
	defer zr.Close()
	zr.Multistream(false)
	var hdr [88]byte
	n, rerr := io.ReadFull(zr, hdr[:])
	if rerr != nil && rerr != io.EOF && rerr != io.ErrUnexpectedEOF {
		return nil, "", false
	}
	format := detectRawMetafile(hdr[:n])
	if format == "" {
		return nil, "", false
	}
	if rerr != io.EOF && rerr != io.ErrUnexpectedEOF {
		rem := int64(maxGzipMetafileBytes) - int64(n)
		copied, cerr := io.CopyN(io.Discard, zr, rem+1)
		if cerr != io.EOF || copied > rem {
			return nil, "", false
		}
	}
	return hdr[:n], format, true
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

// roundSVGDim 将非负有限SVG浮点维度安全舍入为平台int并拦截溢出
// 入参: v 待转换浮点维度值
// 返回: int 转换后的非负整数维度, bool 未发生溢出为true
func roundSVGDim(v float64) (int, bool) {
	if math.IsInf(v, 1) {
		return 0, false
	}
	if math.IsNaN(v) || math.IsInf(v, -1) || v <= 0 {
		return 0, true
	}
	r := math.Round(v)
	if r >= float64(math.MaxInt) {
		return 0, false
	}
	return int(r), true
}

// scanGIFFrameBounds 扫描GIF全部图像描述符校验帧宽高越界与单帧像素上限并返回有效画布及首帧尺寸
// 入参: data GIF原始字节切片, screenW 逻辑屏幕宽度, screenH 逻辑屏幕高度
// 返回: int 校验后的有效画布宽度, int 校验后的有效画布高度, int 首帧宽度, int 首帧高度, bool 是否存在图像帧, error 截断、非法块或帧越界错误
func scanGIFFrameBounds(data []byte, screenW, screenH int) (int, int, int, int, bool, error) {
	if len(data) < 13 {
		return 0, 0, 0, 0, false, fmt.Errorf("truncated gif header")
	}
	pos := 13
	if data[10]&0x80 != 0 {
		gctSize := 3 * (1 << ((data[10] & 0x07) + 1))
		if gctSize > len(data)-pos {
			return 0, 0, 0, 0, false, fmt.Errorf("truncated gif global color table")
		}
		pos += gctSize
	}
	effW, effH := screenW, screenH
	firstW, firstH := 0, 0
	hasFrame := false
	for pos < len(data) {
		block := data[pos]
		pos++
		switch block {
		case 0x3B:
			return effW, effH, firstW, firstH, hasFrame, nil
		case 0x21:
			if pos >= len(data) {
				return 0, 0, 0, 0, false, fmt.Errorf("truncated gif extension")
			}
			pos++
			for {
				if pos >= len(data) {
					return 0, 0, 0, 0, false, fmt.Errorf("truncated gif extension")
				}
				sz := int(data[pos])
				pos++
				if sz == 0 {
					break
				}
				if sz > len(data)-pos {
					return 0, 0, 0, 0, false, fmt.Errorf("truncated gif extension")
				}
				pos += sz
			}
		case 0x2C:
			if len(data)-pos < 9 {
				return 0, 0, 0, 0, false, fmt.Errorf("truncated gif image descriptor")
			}
			left := int(binary.LittleEndian.Uint16(data[pos : pos+2]))
			top := int(binary.LittleEndian.Uint16(data[pos+2 : pos+4]))
			fw := int(binary.LittleEndian.Uint16(data[pos+4 : pos+6]))
			fh := int(binary.LittleEndian.Uint16(data[pos+6 : pos+8]))
			fPacked := data[pos+8]
			pos += 9
			if fw <= 0 || fh <= 0 {
				return 0, 0, 0, 0, false, fmt.Errorf("invalid gif frame dimensions")
			}
			if err := checkDecodeDimensions(fw, fh); err != nil {
				return 0, 0, 0, 0, false, err
			}
			right := left + fw
			bottom := top + fh
			if (screenW > 0 && right > screenW) || (screenH > 0 && bottom > screenH) {
				return 0, 0, 0, 0, false, fmt.Errorf("gif frame bounds exceed logical screen")
			}
			if !hasFrame {
				firstW, firstH, hasFrame = fw, fh, true
			}
			if screenW == 0 && right > effW {
				effW = right
			}
			if screenH == 0 && bottom > effH {
				effH = bottom
			}
			if fPacked&0x80 != 0 {
				lctSize := 3 * (1 << ((fPacked & 0x07) + 1))
				if lctSize > len(data)-pos {
					return 0, 0, 0, 0, false, fmt.Errorf("truncated gif local color table")
				}
				pos += lctSize
			}
			if pos >= len(data) {
				return 0, 0, 0, 0, false, fmt.Errorf("truncated gif image data")
			}
			pos++
			for {
				if pos >= len(data) {
					return 0, 0, 0, 0, false, fmt.Errorf("truncated gif image data")
				}
				sz := int(data[pos])
				pos++
				if sz == 0 {
					break
				}
				if sz > len(data)-pos {
					return 0, 0, 0, 0, false, fmt.Errorf("truncated gif image data")
				}
				pos += sz
			}
		default:
			return 0, 0, 0, 0, false, fmt.Errorf("invalid gif block type 0x%02x", block)
		}
	}
	return effW, effH, firstW, firstH, hasFrame, nil
}

// mulUint64 执行无符号64位安全乘法并返回是否未发生溢出
// 入参: a 左操作数, b 右操作数
// 返回: uint64 乘积, bool 未溢出为true
func mulUint64(a, b uint64) (uint64, bool) {
	hi, lo := bits.Mul64(a, b)
	return lo, hi == 0
}

// checkDecodeDimensions 校验待解码光栅图像尺寸在平台地址空间与像素安全上限内
// 入参: w 图像像素宽度, h 图像像素高度
// 返回: error 尺寸非法或超限错误
func checkDecodeDimensions(w, h int) error {
	if w <= 0 || h <= 0 {
		return fmt.Errorf("invalid image dimensions")
	}
	pixels, ok := mulUint64(uint64(w), uint64(h))
	if !ok || pixels > maxDecodePixels || pixels > uint64(math.MaxInt)/4 {
		return fmt.Errorf("image dimensions %dx%d exceed limit", w, h)
	}
	return nil
}

// checkDecodeAmplification 防御极小输入在支持零比特放大的编码中触发超大缓冲OOM
// 入参: w 图像像素宽度, h 图像像素高度, inputLen 压缩载荷字节长度, maxPixelsPerByte 每输入字节允许的最大像素数
// 返回: error 极端放大或截断错误
func checkDecodeAmplification(w, h, inputLen int, maxPixelsPerByte uint64) error {
	if err := checkDecodeDimensions(w, h); err != nil {
		return err
	}
	pixels := uint64(w) * uint64(h)
	if pixels <= maxUncheckedAmplifyPixels {
		return nil
	}
	if inputLen <= 0 {
		return fmt.Errorf("truncated image data")
	}
	maxPx, ok := mulUint64(uint64(inputLen), maxPixelsPerByte)
	if ok && pixels > maxPx {
		return fmt.Errorf("image data too small for %dx%d", w, h)
	}
	return nil
}

// checkRasterStreamSize 在调用光栅解码前校验超大图像的理论最小流字节下界
// 入参: format 图像格式名, w 图像像素宽度, h 图像像素高度, dataLen 输入字节长度
// 返回: error 截断或超限错误
func checkRasterStreamSize(format string, w, h, dataLen int) error {
	if err := checkDecodeDimensions(w, h); err != nil {
		return err
	}
	pixels := uint64(w) * uint64(h)
	if pixels <= maxUncheckedAmplifyPixels {
		return nil
	}
	n := uint64(dataLen)
	switch format {
	case "png":
		minRow := (uint64(w)+7)/8 + 1
		minRaw, ok := mulUint64(minRow, uint64(h))
		maxOut, ok2 := mulUint64(n, 1032)
		if !ok || (ok2 && minRaw > maxOut) {
			return fmt.Errorf("truncated png image data")
		}
	case "jpeg":
		maxPx, ok := mulUint64(n, 512)
		if ok && pixels > maxPx {
			return fmt.Errorf("truncated jpeg image data")
		}
	case "gif":
		maxPx, ok := mulUint64(n, 4096)
		if ok && pixels > maxPx {
			return fmt.Errorf("truncated gif image data")
		}
	}
	return nil
}

// parsePNGDPI 扫描PNG块并解析pHYs物理像素密度
// 入参: data PNG原始字节切片
// 返回: float64 水平DPI, float64 垂直DPI
func parsePNGDPI(data []byte) (float64, float64) {
	for pos := 8; len(data)-pos >= 12; {
		rawLen := binary.BigEndian.Uint32(data[pos : pos+4])
		chunkType := string(data[pos+4 : pos+8])
		dataStart := pos + 8
		rem := uint64(len(data) - dataStart)
		if uint64(rawLen) > rem || rem-uint64(rawLen) < 4 {
			break
		}
		chunkLen := int(rawLen)
		dataEnd := dataStart + chunkLen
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
	hasExifOri := false
	for pos := 2; len(data)-pos >= 2; {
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
		if len(data)-pos < 2 {
			break
		}
		segLen := int(binary.BigEndian.Uint16(data[pos : pos+2]))
		if segLen < 2 || segLen > len(data)-pos {
			break
		}
		payload := data[pos+2 : pos+segLen]
		pos += segLen
		if marker == 0xE0 && len(payload) >= 12 && string(payload[:5]) == "JFIF\x00" {
			if jfifX <= 0 || jfifY <= 0 {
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
			}
		} else if marker == 0xE1 && len(payload) >= 14 && string(payload[:6]) == "Exif\x00\x00" {
			ex, ey, ori, hasOri := parseExifMetaDetailed(payload[6:])
			if (exifX <= 0 || exifY <= 0) && ex > 0 && ey > 0 {
				exifX, exifY = ex, ey
			}
			if !hasExifOri && hasOri {
				orientation = ori
				hasExifOri = true
			}
		}
	}
	if exifX > 0 && exifY > 0 {
		return exifX, exifY, orientation
	}
	return jfifX, jfifY, orientation
}

// parseExifMetaDetailed 从EXIF TIFF IFD0中提取DPI分辨率、Orientation方向值(1-8)及是否显式包含方向Tag
// 入参: tiff EXIF载荷中的TIFF字节切片
// 返回: float64 水平DPI, float64 垂直DPI, int EXIF方向编号(1-8), bool 是否显式存在合法Orientation字段
func parseExifMetaDetailed(tiff []byte) (float64, float64, int, bool) {
	if len(tiff) < 8 {
		return 0, 0, 1, false
	}
	var bo binary.ByteOrder
	switch string(tiff[:2]) {
	case "II":
		bo = binary.LittleEndian
	case "MM":
		bo = binary.BigEndian
	default:
		return 0, 0, 1, false
	}
	if bo.Uint16(tiff[2:4]) != 42 {
		return 0, 0, 1, false
	}
	n := uint64(len(tiff))
	rawIFDOff := uint64(bo.Uint32(tiff[4:8]))
	if rawIFDOff < 8 || rawIFDOff > n || n-rawIFDOff < 2 {
		return 0, 0, 1, false
	}
	ifdOff := int(rawIFDOff)
	count := int(bo.Uint16(tiff[ifdOff : ifdOff+2]))
	var xRes, yRes float64
	unit := uint16(2)
	orientation := 1
	hasOri := false
	hasUnit := false
	for i := 0; i < count; i++ {
		off64 := rawIFDOff + 2 + uint64(i)*12
		if off64 > n || n-off64 < 12 {
			break
		}
		off := int(off64)
		tag := bo.Uint16(tiff[off : off+2])
		typ := bo.Uint16(tiff[off+2 : off+4])
		valCount := bo.Uint32(tiff[off+4 : off+8])
		switch tag {
		case 0x0112:
			if typ == 3 && valCount == 1 && !hasOri {
				v := int(bo.Uint16(tiff[off+8 : off+10]))
				if v >= 1 && v <= 8 {
					orientation = v
					hasOri = true
				}
			}
		case 0x011A, 0x011B:
			if typ == 5 && valCount == 1 {
				rawValOff := uint64(bo.Uint32(tiff[off+8 : off+12]))
				if rawValOff <= n && n-rawValOff >= 8 {
					valOff := int(rawValOff)
					num := bo.Uint32(tiff[valOff : valOff+4])
					den := bo.Uint32(tiff[valOff+4 : valOff+8])
					if den > 0 {
						v := float64(num) / float64(den)
						if tag == 0x011A && xRes == 0 {
							xRes = v
						} else if tag == 0x011B && yRes == 0 {
							yRes = v
						}
					}
				}
			}
		case 0x0128:
			if typ == 3 && valCount == 1 && !hasUnit {
				unit = bo.Uint16(tiff[off+8 : off+10])
				hasUnit = true
			}
		}
	}
	if xRes <= 0 || yRes <= 0 {
		return 0, 0, orientation, hasOri
	}
	if unit == 2 {
		return xRes, yRes, orientation, hasOri
	}
	if unit == 3 {
		return xRes * 2.54, yRes * 2.54, orientation, hasOri
	}
	return 0, 0, orientation, hasOri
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
	bLeft := int64(int32(binary.LittleEndian.Uint32(data[8:12])))
	bTop := int64(int32(binary.LittleEndian.Uint32(data[12:16])))
	bRight := int64(int32(binary.LittleEndian.Uint32(data[16:20])))
	bBottom := int64(int32(binary.LittleEndian.Uint32(data[20:24])))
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
		bw := bRight - bLeft
		bh := bBottom - bTop
		if bw > int64(math.MaxInt) {
			bw = int64(math.MaxInt)
		}
		if bh > int64(math.MaxInt) {
			bh = int64(math.MaxInt)
		}
		info.Width = int(bw)
		info.Height = int(bh)
		return info
	}
	fLeft := int64(int32(binary.LittleEndian.Uint32(data[24:28])))
	fTop := int64(int32(binary.LittleEndian.Uint32(data[28:32])))
	fRight := int64(int32(binary.LittleEndian.Uint32(data[32:36])))
	fBottom := int64(int32(binary.LittleEndian.Uint32(data[36:40])))
	if fRight > fLeft && fBottom > fTop {
		dpiX, dpiY := info.DPIX, info.DPIY
		if dpiX <= 0 {
			dpiX = 96
		}
		if dpiY <= 0 {
			dpiY = 96
		}
		fw := math.Round(float64(fRight-fLeft) / 2540.0 * dpiX)
		fh := math.Round(float64(fBottom-fTop) / 2540.0 * dpiY)
		if fw > float64(math.MaxInt) {
			fw = float64(math.MaxInt)
		}
		if fh > float64(math.MaxInt) {
			fh = float64(math.MaxInt)
		}
		info.Width = int(fw)
		info.Height = int(fh)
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
