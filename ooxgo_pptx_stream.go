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

package ooxgo

import (
	"context"
	"fmt"
	"io"
	"os"
	"strconv"

	"github.com/xiaoqidun/gfxgo"
)

// pptxOPCStreamAdapter 将流式opcStreamWriter适配为pptxOPCSink
type pptxOPCStreamAdapter struct {
	sw *opcStreamWriter
}

// PresentationStreamWriter 提供逐页即时压缩落盘的O(1)常数内存PPTX流式写出器
type PresentationStreamWriter struct {
	cfg           writeConfig
	sink          *ooxmlStreamSink
	sw            *opcStreamWriter
	ctx           *pptxWriteContext
	width         float64
	height        float64
	sizeType      string
	notesWidth    float64
	notesHeight   float64
	firstSlideNum int
	theme         *PresentationTheme
	protection    *PresentationProtection
	slideCount    int
	bytesWritten  int64
	closed        bool
	stickyErr     error
}

// NewPresentationStreamWriter 创建支持明文零拷贝与流式AES/Standard加密的PPTX流式写出器
// 入参: w 底层输出流, opts 可选写出配置项
// 返回: *PresentationStreamWriter 流式写出器实例, error 参数或初始化错误
func NewPresentationStreamWriter(w io.Writer, opts ...WriteOption) (*PresentationStreamWriter, error) {
	if w == nil {
		return nil, fmt.Errorf("%w: nil writer", ErrNilArgument)
	}
	cfg := applyWriteOptions(opts)
	sink, err := newOOXMLStreamSink(w, cfg)
	if err != nil {
		return nil, err
	}
	sw := newOPCStreamWriter(sink)
	if cfg.hasCompressionLevel {
		sw.setCompressionLevel(cfg.compressionLevel)
	}
	return &PresentationStreamWriter{
		cfg:           cfg,
		sink:          sink,
		sw:            sw,
		ctx:           newPPTXWriteContext(&pptxOPCStreamAdapter{sw: sw}),
		width:         pptxDefaultWidthPt,
		height:        pptxDefaultHeightPt,
		notesWidth:    pptxDefaultNotesWidthPt,
		notesHeight:   pptxDefaultNotesHeightPt,
		firstSlideNum: 1,
	}, nil
}

// addPart 将部件字节流式写入底层opcStreamWriter
// 入参: name 部件路径, contentType 内容类型, data 部件字节数据
// 返回: error 写入错误
func (a *pptxOPCStreamAdapter) addPart(name, contentType string, data []byte) error {
	return a.sw.AddPart(name, contentType, data)
}

// setDefaultContentType 向流式opcStreamWriter注册扩展名默认内容类型
// 入参: ext 文件扩展名, ct 默认内容类型
func (a *pptxOPCStreamAdapter) setDefaultContentType(ext, ct string) {
	a.sw.SetDefaultContentType(ext, ct)
}

// addRootRel 向流式opcStreamWriter添加根级包关系
// 入参: id 关系ID, relType 关系类型URI, target 目标部件路径
func (a *pptxOPCStreamAdapter) addRootRel(id, relType, target string) {
	a.sw.AddRootRel(id, relType, target)
}

// addPartRel 向流式opcStreamWriter添加带可选TargetMode的部件局部关系
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径或URI, targetMode 目标模式
func (a *pptxOPCStreamAdapter) addPartRel(part, id, relType, target, targetMode string) {
	a.sw.AddPartRel(part, id, relType, target, targetMode)
}

// fail 记录流式演示文稿写出期间的首个致命或校验错误以阻断后续写出与封口
// 入参: err 首个错误
// 返回: error 首个记录的粘滞错误
func (w *PresentationStreamWriter) fail(err error) error {
	if err != nil && w.stickyErr == nil {
		w.stickyErr = err
	}
	return w.stickyErr
}

// SetSize 设置流式演示文稿幻灯片逻辑宽高（单位pt，必须在写入首张幻灯片前调用）
// 入参: wPt 幻灯片宽度(pt), hPt 幻灯片高度(pt)
// 返回: error 状态或尺寸非法错误
func (w *PresentationStreamWriter) SetSize(wPt, hPt float64) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.slideCount > 0 {
		return w.fail(fmt.Errorf("ooxgo: cannot set slide size after %d slide(s) written", w.slideCount))
	}
	if wPt <= 0 || hPt <= 0 {
		return w.fail(fmt.Errorf("ooxgo: invalid slide size %.2fx%.2f", wPt, hPt))
	}
	w.width = wPt
	w.height = hPt
	return nil
}

// SetTheme 设置流式演示文稿的自定义主题配色、主副字体与母版背景
// 入参: theme 自定义演示文稿主题
func (w *PresentationStreamWriter) SetTheme(theme *PresentationTheme) {
	if w == nil || w.closed {
		return
	}
	w.theme = pptxCloneThemePtr(theme)
}

// SetModifyProtection 设置流式演示文稿的修改保护口令或哈希配置
// 入参: p 修改保护配置
func (w *PresentationStreamWriter) SetModifyProtection(p PresentationProtection) {
	if w == nil || w.closed {
		return
	}
	if len(p.Password) == 0 && len(p.Hash.Hash) == 0 && p.Hash.LegacyXOR == 0 {
		w.protection = nil
		return
	}
	w.protection = pptxCloneProtectionPtr(&p)
}

// WriteSlide 将单张幻灯片及其备注、图表与去重媒体即时压缩写入底层ZIP流
// 入参: slide 待写出的幻灯片模型
// 返回: error 关闭状态或写出错误
func (w *PresentationStreamWriter) WriteSlide(slide Slide) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	w.slideCount++
	pageBounds := gfxgo.RectXYWH(0, 0, w.width, w.height)
	if err := pptxWriteSlidePartExt(w.ctx, slide, w.slideCount, "ppt/presentation.xml", "rId"+strconv.Itoa(6+w.slideCount-1), "../slideLayouts/slideLayout1.xml", pageBounds); err != nil {
		return w.fail(err)
	}
	return nil
}

// Abort 中止流式演示文稿写出并释放底层输出与临时文件资源，绝不封口且已Close后为空操作
func (w *PresentationStreamWriter) Abort() {
	if w == nil || w.closed {
		return
	}
	w.closed = true
	if w.stickyErr == nil {
		w.stickyErr = os.ErrClosed
	}
	if w.sw != nil {
		w.sw.closed = true
	}
	if w.sink != nil {
		w.sink.Abort()
	}
}

// Close 写出presentation.xml、母版主题、关系表并封闭ZIP与可选加密流（发生写错时不再封口残缺包）
// 返回: error 封闭或写出错误
func (w *PresentationStreamWriter) Close() error {
	return w.CloseContext(context.Background())
}

// CloseContext 携带Context写出基础结构部件并封闭ZIP与可选加密流（取消时中止并零残留清理）
// 入参: ctx 取消Context，nil采用Background
// 返回: error 取消、封闭或写出错误
func (w *PresentationStreamWriter) CloseContext(ctx context.Context) error {
	if w == nil || w.closed {
		return nil
	}
	if ctx == nil {
		ctx = context.Background()
	}
	w.closed = true
	abort := func(err error) error {
		w.stickyErr = err
		if w.sink != nil {
			w.sink.Abort()
		}
		return err
	}
	if w.stickyErr != nil {
		return abort(w.stickyErr)
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	if err := pptxWriteScaffoldParts(w.ctx, w.width, w.height, w.sizeType, w.notesWidth, w.notesHeight, w.firstSlideNum, w.slideCount, w.theme, w.protection); err != nil {
		return abort(err)
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	props := w.cfg.props
	if props.Application == "" {
		props.Application = "ooxgo"
	}
	w.sw.SetProperties(props)
	if err := w.sw.ApplyExtra(w.cfg); err != nil {
		return abort(err)
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	if err := w.sw.Close(); err != nil {
		return abort(err)
	}
	if err := ctx.Err(); err != nil {
		return abort(err)
	}
	if w.sink != nil {
		n, err := w.sink.FinishContext(ctx)
		w.bytesWritten = n
		if err != nil {
			return abort(err)
		}
	}
	return nil
}

// BytesWritten 返回关闭完成后实际写入底层目标Writer的总字节数
// 返回: int64 已写入字节数
func (w *PresentationStreamWriter) BytesWritten() int64 {
	if w == nil {
		return 0
	}
	return w.bytesWritten
}

// SlideCount 返回PPTX演示文稿总幻灯片数量而不解析或加载任何单页内容
// 返回: int 幻灯片总数, error 状态或格式错误
func (r *Reader) SlideCount() (int, error) {
	if r == nil || r.isClosed() {
		return 0, os.ErrClosed
	}
	prov, ok := r.provider.(*pptxProvider)
	if !ok || prov == nil {
		return 0, ErrUnsupportedFormat
	}
	return len(prov.slidePaths), nil
}

// ReadSlide 按需独立解析并返回指定0基索引的单张幻灯片而不永久驻留提供者缓存
// 入参: index 0基幻灯片索引
// 返回: *Slide 幻灯片模型, error 状态、格式、越界或解析错误
func (r *Reader) ReadSlide(index int) (*Slide, error) {
	if r == nil || r.isClosed() {
		return nil, os.ErrClosed
	}
	prov, ok := r.provider.(*pptxProvider)
	if !ok || prov == nil {
		return nil, ErrUnsupportedFormat
	}
	if index < 0 || index >= len(prov.slidePaths) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, index, len(prov.slidePaths))
	}
	return prov.pptxReadSlideUncached(index)
}
