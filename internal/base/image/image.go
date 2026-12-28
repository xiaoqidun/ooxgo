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
	"errors"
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

	"github.com/xiaoqidun/gfxgo"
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

// ErrLimitExceeded 表示图像尺寸、像素缓冲或解压体量超出当前生效资源上限
var ErrLimitExceeded = errors.New("image decode limit exceeded")

// Info 保存图像格式、像素尺寸与物理DPI分辨率信息
type Info struct {
	Format string
	Width  int
	Height int
	DPIX   float64
	DPIY   float64
}

// resolvedLimits 保存规范化后的像素、内存与压缩元文件解压上限状态
type resolvedLimits struct {
	isDefault    bool
	checkPixels  bool
	maxPixels    uint64
	checkMemory  bool
	maxMemory    uint64
	checkGzip    bool
	maxGzipBytes int64
}

// Detect 按文件魔数与头结构识别常见光栅与矢量图像格式
// 入参: data 图像原始字节切片
// 返回: string 识别到的图像格式名，无法识别返回空串
func Detect(data []byte) string {
	return DetectWithLimits(data, 0)
}

// DetectWithLimits 按文件魔数与头结构识别图像格式并按maxMemoryBytes控制EMZ/WMZ解压上限（0采用默认64MiB，负值不限）
// 入参: data 图像原始字节切片, maxMemoryBytes 可选压缩元文件解压内存上限
// 返回: string 识别到的图像格式名，无法识别返回空串
func DetectWithLimits(data []byte, maxMemoryBytes int64) string {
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
		checkGzip := maxMemoryBytes >= 0
		maxGzip := int64(maxGzipMetafileBytes)
		if maxMemoryBytes > 0 {
			maxGzip = maxMemoryBytes
		}
		if _, mf, err := gunzipMetafileHeaderWithLimit(context.Background(), data, checkGzip, maxGzip); err == nil {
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
	return ProbeWithLimits(context.Background(), data, 0, 0)
}

// ProbeWithLimits 携带上下文与像素/内存限额探测图像格式、尺寸与物理DPI（0采用默认上限，负值关闭限额）
// 入参: ctx 取消上下文, data 图像原始字节切片, maxPixels 像素上限, maxMemoryBytes 内存与解压上限
// 返回: Info 图像格式、尺寸与分辨率信息, error 探测、限额、取消或格式错误
func ProbeWithLimits(ctx context.Context, data []byte, maxPixels, maxMemoryBytes int64) (Info, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return Info{}, err
	}
	lim := resolveDecodeLimits(maxPixels, maxMemoryBytes)
	if isGzipData(data) {
		hdr, format, err := gunzipMetafileHeaderWithLimit(ctx, data, lim.checkGzip, lim.maxGzipBytes)
		if err != nil {
			return Info{}, err
		}
		if format == "emf" {
			return probeEMF(hdr), nil
		}
		return probeWMF(hdr), nil
	}
	detectMem := int64(-1)
	if lim.checkGzip {
		detectMem = lim.maxGzipBytes
	}
	format := DetectWithLimits(data, detectMem)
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
		w, h, _, _, _, err := scanGIFFrameBoundsWithLimits(ctx, data, cfg.Width, cfg.Height, lim, false)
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
		dec, err := jxrgo.NewDecoderBytes(ctx, data, jxrDecodeOptionsForLimits(len(data), resolvedLimits{}))
		if err != nil {
			return Info{}, wrapJXRError(err)
		}
		defer dec.Close()
		ji := dec.Info()
		return Info{Format: "jxr", Width: ji.Bounds.Dx(), Height: ji.Bounds.Dy(), DPIX: ji.Resolution.X, DPIY: ji.Resolution.Y}, nil
	case "svg":
		var svgLim gfxgo.Limits
		if maxPixels > 0 {
			svgLim.MaxPixels = maxPixels
		}
		if maxMemoryBytes > 0 {
			svgLim.MaxMemoryBytes = maxMemoryBytes
		}
		doc, err := svg.Parse(ctx, bytes.NewReader(data), svg.DecodeOptions{Limits: svgLim})
		if err != nil {
			if errors.Is(err, gfxgo.ErrLimit) {
				return Info{}, fmt.Errorf("%w: %w", ErrLimitExceeded, err)
			}
			return Info{}, err
		}
		w, h := doc.Width(), doc.Height()
		if math.IsInf(w, 1) || math.IsInf(h, 1) {
			return Info{}, fmt.Errorf("%w: svg dimensions exceed limit", ErrLimitExceeded)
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
						return Info{}, fmt.Errorf("%w: svg dimensions exceed limit", ErrLimitExceeded)
					}
					if !math.IsNaN(vbW) && !math.IsInf(vbW, -1) && vbW > 0 {
						w = vbW
					}
				}
				if h == 0 {
					vbH := vb.Max.Y - vb.Min.Y
					if math.IsInf(vbH, 1) {
						return Info{}, fmt.Errorf("%w: svg dimensions exceed limit", ErrLimitExceeded)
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
			return Info{}, fmt.Errorf("%w: svg dimensions exceed limit", ErrLimitExceeded)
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
	return DecodeWithLimits(context.Background(), data, 0, 0)
}

// DecodeWithLimits 携带上下文与像素/内存上限将PNG/JPEG/GIF/BMP/TIFF/WebP/JXR图像解码为预乘*image.RGBA（0采用默认，负值不限）
// 入参: ctx 取消上下文, data 图像原始字节切片, maxPixels 像素上限, maxMemoryBytes 内存上限
// 返回: *stdimg.RGBA 解码后的预乘RGBA图像, Info 图像元信息, error 解码、限额、取消或不支持的格式错误
func DecodeWithLimits(ctx context.Context, data []byte, maxPixels, maxMemoryBytes int64) (*stdimg.RGBA, Info, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, Info{}, err
	}
	lim := resolveDecodeLimits(maxPixels, maxMemoryBytes)
	info, err := ProbeWithLimits(ctx, data, maxPixels, maxMemoryBytes)
	if err != nil {
		return nil, Info{}, err
	}
	switch info.Format {
	case "png", "jpeg", "bmp", "tiff", "webp":
		if derr := checkRasterStreamSizeWithLimits(info.Format, info.Width, info.Height, len(data), lim); derr != nil {
			return nil, Info{}, derr
		}
	case "jxr":
	case "gif":
		if derr := checkDecodeDimensionsWithLimits(info.Width, info.Height, lim); derr != nil {
			return nil, Info{}, derr
		}
		_, _, firstW, firstH, hasFrame, ferr := scanGIFFrameBoundsWithLimits(ctx, data, info.Width, info.Height, lim, true)
		if ferr != nil {
			return nil, Info{}, ferr
		}
		if hasFrame {
			if derr := checkRasterStreamSizeWithLimits("gif", firstW, firstH, len(data), lim); derr != nil {
				return nil, Info{}, derr
			}
		}
	default:
		return nil, Info{}, fmt.Errorf("cannot raster decode format %q", info.Format)
	}
	if err := ctx.Err(); err != nil {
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
		if cerr := ctx.Err(); cerr != nil {
			return nil, Info{}, cerr
		}
		b := src.Bounds()
		if derr := checkDecodeDimensionsWithLimits(b.Dx(), b.Dy(), lim); derr != nil {
			return nil, Info{}, derr
		}
		rgba := toRGBA(src)
		_, _, orient := parseJPEGMetadata(data)
		if orient >= 2 && orient <= 8 {
			var oerr error
			rgba, oerr = applyOrientationRGBAContext(ctx, rgba, orient)
			if oerr != nil {
				return nil, Info{}, oerr
			}
		}
		info.Width = rgba.Bounds().Dx()
		info.Height = rgba.Bounds().Dy()
		return rgba, info, nil
	case "gif":
		src, err = gif.Decode(bytes.NewReader(data))
	case "bmp":
		rgba, berr := decodeBMPWithLimits(ctx, data, lim)
		if berr != nil {
			return nil, Info{}, berr
		}
		return rgba, info, nil
	case "tiff":
		return decodeTIFFWithLimits(ctx, data, lim)
	case "webp":
		return decodeWebPWithLimits(ctx, data, lim)
	case "jxr":
		dec, derr := jxrgo.NewDecoderBytes(ctx, data, jxrDecodeOptionsForLimits(len(data), lim))
		if derr != nil {
			return nil, Info{}, wrapJXRError(derr)
		}
		defer dec.Close()
		src, err = dec.DecodeDisplay(ctx)
		if err != nil {
			err = wrapJXRError(err)
		}
	}
	if err != nil {
		return nil, Info{}, err
	}
	if cerr := ctx.Err(); cerr != nil {
		return nil, Info{}, cerr
	}
	b := src.Bounds()
	if derr := checkDecodeDimensionsWithLimits(b.Dx(), b.Dy(), lim); derr != nil {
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

// resolveDecodeLimits 将调用方像素与内存限额参数规范化为生效上限结构（全0采用默认，单侧设置或负值不启用另一侧默认上限）
// 入参: maxPixels 像素上限, maxMemoryBytes 内存上限
// 返回: resolvedLimits 规范化后的资源上限
func resolveDecodeLimits(maxPixels, maxMemoryBytes int64) resolvedLimits {
	if maxPixels == 0 && maxMemoryBytes == 0 {
		return resolvedLimits{
			isDefault:    true,
			checkPixels:  true,
			maxPixels:    maxDecodePixels,
			checkMemory:  true,
			maxMemory:    maxDecodeAllocBytes,
			checkGzip:    true,
			maxGzipBytes: maxGzipMetafileBytes,
		}
	}
	var lim resolvedLimits
	if maxPixels > 0 {
		lim.checkPixels = true
		lim.maxPixels = uint64(maxPixels)
	}
	if maxMemoryBytes > 0 {
		lim.checkMemory = true
		lim.maxMemory = uint64(maxMemoryBytes)
		lim.checkGzip = true
		lim.maxGzipBytes = maxMemoryBytes
	}
	return lim
}

// jxrDecodeOptionsForLimits 将规范化资源上限转换为jxrgo解码选项并使默认像素上限对齐全库256MP
// 入参: dataLen 输入字节长度, lim 规范化后的资源上限
// 返回: *jxrgo.DecodeOptions 对应的jxrgo解码选项
func jxrDecodeOptionsForLimits(dataLen int, lim resolvedLimits) *jxrgo.DecodeOptions {
	jl := jxrgo.DefaultLimits()
	if lim.checkPixels {
		jl.MaxPixels = lim.maxPixels
	} else {
		jl.MaxPixels = uint64(math.MaxInt) / 4
	}
	if lim.checkMemory {
		jl.MaxMemoryBytes = lim.maxMemory
	} else {
		jl.MaxMemoryBytes = uint64(math.MaxInt) / 2
	}
	if uint64(dataLen) > jl.MaxInputBytes && (!lim.checkMemory || uint64(dataLen) <= lim.maxMemory) {
		jl.MaxInputBytes = uint64(dataLen)
	}
	return &jxrgo.DecodeOptions{Limits: jl}
}

// wrapJXRError 将jxrgo资源限额错误统一包装为ErrLimitExceeded以保持全格式限额错误契约一致
// 入参: err 底层jxrgo返回错误
// 返回: error 包装后的错误（非限额错误原样返回）
func wrapJXRError(err error) error {
	if err == nil {
		return nil
	}
	var limErr *jxrgo.LimitError
	if errors.Is(err, jxrgo.ErrLimit) || errors.As(err, &limErr) {
		return fmt.Errorf("%w: %w", ErrLimitExceeded, err)
	}
	return err
}

// gunzipMetafileHeaderWithLimit 携带取消上下文按指定解压上限探测Gzip压缩元文件头部并保留取消与超限错误类型
// 入参: ctx 取消上下文, data Gzip压缩字节切片, checkLimit 是否校验解压总字节上限, maxBytes 允许的最大解压字节数
// 返回: []byte 解压后的元文件头部探头字节, string 识别到的格式名("emf"或"wmf"), error 取消、超限或格式错误
func gunzipMetafileHeaderWithLimit(ctx context.Context, data []byte, checkLimit bool, maxBytes int64) ([]byte, string, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, "", err
	}
	if !isGzipData(data) {
		return nil, "", fmt.Errorf("unsupported image format")
	}
	zr, err := gzip.NewReader(bytes.NewReader(data))
	if err != nil {
		return nil, "", err
	}
	defer zr.Close()
	zr.Multistream(false)
	var hdr [88]byte
	n, rerr := io.ReadFull(zr, hdr[:])
	if rerr != nil && rerr != io.EOF && rerr != io.ErrUnexpectedEOF {
		return nil, "", rerr
	}
	format := detectRawMetafile(hdr[:n])
	if format == "" {
		return nil, "", fmt.Errorf("unsupported image format")
	}
	if checkLimit {
		if int64(n) > maxBytes {
			return nil, "", fmt.Errorf("%w: compressed metafile exceeds limit %d", ErrLimitExceeded, maxBytes)
		}
		if rerr != io.EOF && rerr != io.ErrUnexpectedEOF {
			var buf [32 << 10]byte
			total := int64(n)
			for {
				if err := ctx.Err(); err != nil {
					return nil, "", err
				}
				nr, cerr := zr.Read(buf[:])
				if nr > 0 {
					total += int64(nr)
					if total > maxBytes {
						return nil, "", fmt.Errorf("%w: compressed metafile exceeds limit %d", ErrLimitExceeded, maxBytes)
					}
				}
				if cerr == io.EOF {
					break
				}
				if cerr != nil {
					return nil, "", cerr
				}
			}
		}
	}
	return hdr[:n], format, nil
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

// scanGIFFrameBoundsWithLimits 按上下文与可选资源上限扫描GIF图像描述符并返回有效画布及首帧尺寸
// 入参: ctx 取消上下文, data GIF原始字节切片, screenW 逻辑屏幕宽度, screenH 逻辑屏幕高度, lim 规范化后的资源上限, checkLimits 是否校验单帧像素与内存上限
// 返回: int 有效画布宽度, int 有效画布高度, int 首帧宽度, int 首帧高度, bool 是否存在图像帧, error 截断、限额、取消或帧越界错误
func scanGIFFrameBoundsWithLimits(ctx context.Context, data []byte, screenW, screenH int, lim resolvedLimits, checkLimits bool) (int, int, int, int, bool, error) {
	if err := ctx.Err(); err != nil {
		return 0, 0, 0, 0, false, err
	}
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
	blocks := 0
	for pos < len(data) {
		blocks++
		if blocks&255 == 0 {
			if err := ctx.Err(); err != nil {
				return 0, 0, 0, 0, false, err
			}
		}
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
			framePx, okMul := mulUint64(uint64(fw), uint64(fh))
			if !okMul || framePx > uint64(math.MaxInt)/4 {
				return 0, 0, 0, 0, false, fmt.Errorf("invalid gif frame dimensions")
			}
			if lim.isDefault && framePx > maxUncheckedAmplifyPixels {
				if maxStreamPx, okStream := mulUint64(uint64(len(data)), 4096); okStream && framePx > maxStreamPx {
					return 0, 0, 0, 0, false, fmt.Errorf("truncated gif image data")
				}
			}
			if checkLimits {
				if err := checkDecodeDimensionsWithLimits(fw, fh, lim); err != nil {
					return 0, 0, 0, 0, false, err
				}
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

// checkDecodeDimensionsWithLimits 按生效像素与内存上限校验光栅图像尺寸与平台地址空间溢出
// 入参: w 图像像素宽度, h 图像像素高度, lim 规范化后的资源上限
// 返回: error 尺寸非法或超限错误
func checkDecodeDimensionsWithLimits(w, h int, lim resolvedLimits) error {
	if w <= 0 || h <= 0 {
		return fmt.Errorf("invalid image dimensions")
	}
	pixels, ok := mulUint64(uint64(w), uint64(h))
	if !ok || pixels > uint64(math.MaxInt)/4 {
		return fmt.Errorf("%w: image dimensions %dx%d exceed limit", ErrLimitExceeded, w, h)
	}
	if lim.checkPixels && pixels > lim.maxPixels {
		return fmt.Errorf("%w: image dimensions %dx%d exceed limit", ErrLimitExceeded, w, h)
	}
	if lim.checkMemory && pixels*4 > lim.maxMemory {
		return fmt.Errorf("%w: image dimensions %dx%d exceed limit", ErrLimitExceeded, w, h)
	}
	return nil
}

// checkDecodeAmplificationWithLimits 在生效资源限额内防御极端压缩放大OOM，显式放开或关闭限额时不以默认倍率误杀合法大图
// 入参: w 图像像素宽度, h 图像像素高度, inputLen 压缩载荷字节长度, maxPixelsPerByte 每输入字节允许的最大像素数, lim 规范化后的资源上限
// 返回: error 极端放大、限额或截断错误
func checkDecodeAmplificationWithLimits(w, h, inputLen int, maxPixelsPerByte uint64, lim resolvedLimits) error {
	if err := checkDecodeDimensionsWithLimits(w, h, lim); err != nil {
		return err
	}
	if !lim.isDefault {
		return nil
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

// checkRasterStreamSizeWithLimits 按生效资源限额校验光栅图像尺寸与默认模式下的理论最小流字节下界
// 入参: format 图像格式名, w 图像像素宽度, h 图像像素高度, dataLen 输入字节长度, lim 规范化后的资源上限
// 返回: error 截断或超限错误
func checkRasterStreamSizeWithLimits(format string, w, h, dataLen int, lim resolvedLimits) error {
	if err := checkDecodeDimensionsWithLimits(w, h, lim); err != nil {
		return err
	}
	if !lim.isDefault {
		return nil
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

// decodeBMPWithLimits 携带上下文与生效资源上限解码BMP图像为预乘*image.RGBA
// 入参: ctx 取消上下文, data BMP原始字节切片, lim 规范化后的资源上限
// 返回: *stdimg.RGBA 解码后的预乘RGBA图像, error 格式、限额、取消或解码错误
func decodeBMPWithLimits(ctx context.Context, data []byte, lim resolvedLimits) (*stdimg.RGBA, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	hdr, err := parseBMPHeader(data)
	if err != nil {
		return nil, err
	}
	if err := checkDecodeDimensionsWithLimits(hdr.width, hdr.height, lim); err != nil {
		return nil, err
	}
	if hdr.pixelOffset > uint64(len(data)) {
		return nil, fmt.Errorf("truncated bmp pixel offset")
	}
	pixelOffset := int(hdr.pixelOffset)
	switch hdr.compression {
	case bmpCompressionRLE8:
		if hdr.bpp != 8 {
			return nil, fmt.Errorf("invalid bmp rle8 bit depth %d", hdr.bpp)
		}
		srcLen := len(data) - pixelOffset
		if srcLen < 2 {
			return nil, fmt.Errorf("truncated bmp rle data")
		}
		if err := checkDecodeAmplificationWithLimits(hdr.width, hdr.height, srcLen, maxAmplifyPixelsPerByte, lim); err != nil {
			return nil, err
		}
		return decodeBMPRLE8(data[pixelOffset:], hdr, parseBMPPalette(data, hdr))
	case bmpCompressionRLE4:
		if hdr.bpp != 4 {
			return nil, fmt.Errorf("invalid bmp rle4 bit depth %d", hdr.bpp)
		}
		srcLen := len(data) - pixelOffset
		if srcLen < 2 {
			return nil, fmt.Errorf("truncated bmp rle data")
		}
		if err := checkDecodeAmplificationWithLimits(hdr.width, hdr.height, srcLen, maxAmplifyPixelsPerByte, lim); err != nil {
			return nil, err
		}
		return decodeBMPRLE4(data[pixelOffset:], hdr, parseBMPPalette(data, hdr))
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
	rowBits, ok := mulUint64(uint64(hdr.width), uint64(hdr.bpp))
	if !ok || rowBits > math.MaxUint64-31 {
		return nil, fmt.Errorf("bmp row stride overflow")
	}
	rowStride64 := ((rowBits + 31) / 32) * 4
	pixBytes, ok := mulUint64(rowStride64, uint64(hdr.height))
	if !ok || pixBytes > uint64(len(data))-hdr.pixelOffset {
		return nil, fmt.Errorf("truncated bmp pixel data")
	}
	rowStride := int(rowStride64)
	var palette [][4]uint8
	if hdr.bpp <= 8 {
		palette = parseBMPPalette(data, hdr)
	}
	hasAlpha := false
	if hdr.bpp == 32 && hdr.compression == bmpCompressionRGB {
		for y := 0; y < hdr.height && !hasAlpha; y++ {
			row := data[pixelOffset+y*rowStride:]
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
		if y&255 == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		srcY := hdr.height - 1 - y
		if hdr.topDown {
			srcY = y
		}
		row := data[pixelOffset+srcY*rowStride:]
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

// decodeTIFFWithLimits 携带上下文与生效资源上限将Classic TIFF与BigTIFF解码为预乘*image.RGBA
// 入参: ctx 取消上下文, data TIFF原始字节切片, lim 规范化后的资源上限
// 返回: *stdimg.RGBA 解码后的预乘RGBA图像, Info 图像元信息, error 解析、限额、取消或解码错误
func decodeTIFFWithLimits(ctx context.Context, data []byte, lim resolvedLimits) (*stdimg.RGBA, Info, error) {
	if err := ctx.Err(); err != nil {
		return nil, Info{}, err
	}
	dir, err := parseTIFFMainDir(data)
	if err != nil {
		return nil, Info{}, err
	}
	if err := checkDecodeDimensionsWithLimits(dir.width, dir.height, lim); err != nil {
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
	} else if dir.compression == tiffCompJPEG {
		bps = 8
	}
	if dir.compression == tiffCompJPEG && dir.photometric == tiffPhotoYCbCr && dir.samplesPerPix == 1 {
		dir.samplesPerPix = 3
	}
	if bps != 1 && bps != 4 && bps != 8 && bps != 16 {
		return nil, Info{}, fmt.Errorf("unsupported tiff bits per sample %d", bps)
	}
	if dir.planarConfig != tiffPlanarChunky && dir.planarConfig != tiffPlanarSeparate {
		return nil, Info{}, fmt.Errorf("unsupported tiff planar configuration %d", dir.planarConfig)
	}
	var rawPlanes [][]byte
	if dir.tileWidth > 0 && dir.tileLength > 0 {
		rawPlanes, err = decodeTIFFTilesWithLimits(ctx, data, dir, bps, lim)
	} else {
		rawPlanes, err = decodeTIFFStripsWithLimits(ctx, data, dir, bps, lim)
	}
	if err != nil {
		return nil, Info{}, err
	}
	if err := ctx.Err(); err != nil {
		return nil, Info{}, err
	}
	rgba, err := renderTIFFPixels(dir, bps, rawPlanes)
	if err != nil {
		return nil, Info{}, err
	}
	dpiX, dpiY := tiffDirDPI(dir)
	if dir.orientation >= 2 && dir.orientation <= 8 {
		var oerr error
		rgba, oerr = applyOrientationRGBAContext(ctx, rgba, dir.orientation)
		if oerr != nil {
			return nil, Info{}, oerr
		}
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

// decodeTIFFStripsWithLimits 携带上下文与生效资源上限解码Strip布局的TIFF图像到像素平面缓冲
// 入参: ctx 取消上下文, data TIFF原始字节切片, dir 已解析的图像目录, bps 单通道位深, lim 规范化后的资源上限
// 返回: [][]byte 解压并还原后的像素平面列表, error 解码、限额、取消或越界错误
func decodeTIFFStripsWithLimits(ctx context.Context, data []byte, dir *tiffDir, bps int, lim resolvedLimits) ([][]byte, error) {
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
	if !ok || planeBytes64 > uint64(math.MaxInt) || (lim.checkMemory && planeBytes64 > lim.maxMemory) {
		return nil, fmt.Errorf("%w: tiff plane size exceeds limit", ErrLimitExceeded)
	}
	maxIdx := uint64(len(dir.stripOffsets))
	if totalStrips64 < maxIdx {
		maxIdx = totalStrips64
	}
	usedPlanes := int((maxIdx + stripsPerPlane64 - 1) / stripsPerPlane64)
	totalPlaneBytes64, ok := mulUint64(planeBytes64, uint64(usedPlanes))
	if !ok || (lim.checkMemory && totalPlaneBytes64 > lim.maxMemory) {
		return nil, fmt.Errorf("%w: tiff buffer size exceeds limit", ErrLimitExceeded)
	}
	if lim.isDefault {
		needCapBytes := totalPlaneBytes64
		if subNeed, ok := tiffSubsampledYCbCrStripNeedBytes(dir, samplesPerPlane, bps, usedPlanes, planeBytes64); ok {
			needCapBytes = subNeed
		}
		if err := checkTIFFChunksCapacity(data, dir.compression, dir.stripOffsets, dir.stripCounts, maxIdx, needCapBytes); err != nil {
			return nil, err
		}
	}
	rowBytes := int(rowBytes64)
	planeBytes := int(planeBytes64)
	planes := make([][]byte, usedPlanes)
	for p := 0; p < usedPlanes; p++ {
		planes[p] = make([]byte, planeBytes)
	}
	dataLen := uint64(len(data))
	for idx64 := uint64(0); idx64 < maxIdx; idx64++ {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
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
		dec, err := decodeTIFFChunkPixels(dir, data[off:off+count], dir.width, rowsInStrip, samplesPerPlane, bps, p, expected, lim)
		if err != nil {
			return nil, err
		}
		if dir.fillOrder == 2 && bps < 8 && !isTIFFCCITTCompression(dir.compression) {
			reverseBitsSlice(dec)
		}
		if dir.predictor == tiffPredHorizontal && dir.compression != tiffCompJPEG && !isTIFFCCITTCompression(dir.compression) {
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

// decodeTIFFTilesWithLimits 携带上下文与生效资源上限解码Tile瓦片布局的TIFF图像到像素平面缓冲
// 入参: ctx 取消上下文, data TIFF原始字节切片, dir 已解析的图像目录, bps 单通道位深, lim 规范化后的资源上限
// 返回: [][]byte 解压并拼合后的像素平面列表, error 解码、限额、取消或越界错误
func decodeTIFFTilesWithLimits(ctx context.Context, data []byte, dir *tiffDir, bps int, lim resolvedLimits) ([][]byte, error) {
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
	if !ok || (lim.isDefault && tilePixels64 > maxTIFFTilePixels) || (lim.checkPixels && tilePixels64 > lim.maxPixels) {
		return nil, fmt.Errorf("%w: tiff tile dimensions exceed limit", ErrLimitExceeded)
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
	if !ok || tileBytes64 > uint64(math.MaxInt) || (lim.isDefault && tileBytes64 > maxTIFFTileBytes) || (lim.checkMemory && tileBytes64 > lim.maxMemory) {
		return nil, fmt.Errorf("%w: tiff tile size exceeds limit", ErrLimitExceeded)
	}
	planeBytes64, ok := mulUint64(fullRowBytes64, uint64(dir.height))
	if !ok || planeBytes64 > uint64(math.MaxInt) || (lim.checkMemory && planeBytes64 > lim.maxMemory) {
		return nil, fmt.Errorf("%w: tiff plane size exceeds limit", ErrLimitExceeded)
	}
	maxIdx := uint64(len(dir.tileOffsets))
	if totalTiles64 < maxIdx {
		maxIdx = totalTiles64
	}
	usedPlanes := int((maxIdx + tilesPerPlane64 - 1) / tilesPerPlane64)
	totalPlaneBytes64, ok := mulUint64(planeBytes64, uint64(usedPlanes))
	if !ok || (lim.checkMemory && totalPlaneBytes64 > lim.maxMemory) {
		return nil, fmt.Errorf("%w: tiff buffer size exceeds limit", ErrLimitExceeded)
	}
	totalWorkBytes64, ok := mulUint64(tileBytes64, maxIdx)
	if !ok || (lim.checkMemory && totalWorkBytes64 > lim.maxMemory) {
		return nil, fmt.Errorf("%w: tiff tile decode workload exceeds limit", ErrLimitExceeded)
	}
	if lim.isDefault {
		needCapBytes := totalPlaneBytes64
		if totalWorkBytes64 > needCapBytes {
			needCapBytes = totalWorkBytes64
		}
		if subNeed, ok := tiffSubsampledYCbCrTileNeedBytes(dir, samplesPerPlane, bps, usedPlanes, tilesPerPlane64, tileBytes64); ok {
			needCapBytes = subNeed
		}
		if err := checkTIFFChunksCapacity(data, dir.compression, dir.tileOffsets, dir.tileCounts, maxIdx, needCapBytes); err != nil {
			return nil, err
		}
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
		if err := ctx.Err(); err != nil {
			return nil, err
		}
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
		needTileBytes := tileBytes64
		if rawTile, ok := tiffSubsampledYCbCrChunkBytes(dir, dir.tileWidth, dir.tileLength, samplesPerPlane, bps, p); ok {
			needTileBytes = rawTile
		}
		if lim.isDefault && tileBytes64 > maxUncheckedAllocBytes && tiffMaxExpandedBytes(dir.compression, count) < needTileBytes {
			return nil, fmt.Errorf("truncated tiff tile data")
		}
		dec, err := decodeTIFFChunkPixels(dir, data[off:off+count], dir.tileWidth, dir.tileLength, samplesPerPlane, bps, p, expected, lim)
		if err != nil {
			return nil, err
		}
		if dir.fillOrder == 2 && bps < 8 && !isTIFFCCITTCompression(dir.compression) {
			reverseBitsSlice(dec)
		}
		if dir.predictor == tiffPredHorizontal && dir.compression != tiffCompJPEG && !isTIFFCCITTCompression(dir.compression) {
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
	dst, _ := applyOrientationRGBAContext(context.Background(), src, orientation)
	return dst
}

// applyOrientationRGBAContext 携带取消上下文按EXIF/TIFF Orientation(1-8)对*image.RGBA执行旋转或翻转对齐
// 入参: ctx 取消上下文, src 源RGBA图像, orientation EXIF或TIFF方向编号(1-8)
// 返回: *stdimg.RGBA 方向对齐后的RGBA图像, error 上下文取消错误
func applyOrientationRGBAContext(ctx context.Context, src *stdimg.RGBA, orientation int) (*stdimg.RGBA, error) {
	if src == nil || orientation <= 1 || orientation > 8 {
		return src, nil
	}
	if ctx == nil {
		ctx = context.Background()
	}
	w, h := src.Bounds().Dx(), src.Bounds().Dy()
	dstW, dstH := w, h
	if orientation >= 5 {
		dstW, dstH = h, w
	}
	dst := stdimg.NewRGBA(stdimg.Rect(0, 0, dstW, dstH))
	for dy := 0; dy < dstH; dy++ {
		if dy&255 == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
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
	return dst, nil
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
