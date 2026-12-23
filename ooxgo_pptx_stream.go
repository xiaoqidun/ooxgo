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
	"bytes"
	"context"
	"fmt"
	"io"
	"os"
	"strconv"
	"strings"

	"github.com/xiaoqidun/gfxgo"
)

// pptxOPCStreamAdapter 将流式opcStreamWriter适配为pptxOPCSink
type pptxOPCStreamAdapter struct {
	sw *opcStreamWriter
}

// PresentationStreamWriter 提供逐页即时压缩落盘的O(1)常数内存PPTX流式写出器
type PresentationStreamWriter struct {
	cfg                 writeConfig
	sink                *ooxmlStreamSink
	sw                  *opcStreamWriter
	ctx                 *pptxWriteContext
	width               float64
	height              float64
	sizeType            string
	notesWidth          float64
	notesHeight         float64
	firstSlideNum       int
	theme               *Theme
	masters             []*SlideMaster
	layoutTargets       map[*SlideLayout]string
	notesMaster         *NotesMaster
	handoutMaster       *HandoutMaster
	presProps           *PresentationProperties
	viewProps           *ViewProperties
	tableStyles         []TableStyleDef
	defaultTableStyleID string
	sections            []SlideSection
	customShows         []CustomShow
	embeddedFonts       []PresentationEmbeddedFont
	protection          *PresentationProtection
	slideCount          int
	slideRelIDs         []string
	bytesWritten        int64
	closed              bool
	stickyErr           error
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

// pptxStreamResolveLayoutTarget 根据当前注册的多母版版式列表与原始指针映射表解析指定幻灯片对应的相对版式目标路径
// 入参: masters 已注册母版列表, layoutTargets 原版式指针至目标路径映射表, layoutRef 目标版式指针, layoutName 目标版式名称或类型
// 返回: string 相对slide部件的版式路径
func pptxStreamResolveLayoutTarget(masters []*SlideMaster, layoutTargets map[*SlideLayout]string, layoutRef *SlideLayout, layoutName string) string {
	if layoutRef != nil && len(layoutTargets) > 0 {
		if target, ok := layoutTargets[layoutRef]; ok && target != "" {
			return target
		}
	}
	if len(masters) == 0 {
		return "../slideLayouts/slideLayout1.xml"
	}
	layoutSeq := 0
	firstTarget := "../slideLayouts/slideLayout1.xml"
	byName := ""
	byType := ""
	for _, m := range masters {
		if m == nil {
			continue
		}
		layouts := m.Layouts
		if len(layouts) == 0 {
			layouts = []*SlideLayout{{Name: "Blank", Type: "blank"}}
		}
		for _, ly := range layouts {
			if ly == nil {
				continue
			}
			layoutSeq++
			target := fmt.Sprintf("../slideLayouts/slideLayout%d.xml", layoutSeq)
			if layoutSeq == 1 {
				firstTarget = target
			}
			if layoutRef != nil && ly == layoutRef {
				return target
			}
			if layoutName != "" {
				if ly.Name == layoutName {
					return target
				}
				if byName == "" && strings.EqualFold(ly.Name, layoutName) {
					byName = target
				}
				if byType == "" && strings.EqualFold(ly.Type, layoutName) {
					byType = target
				}
			}
		}
	}
	if byName != "" {
		return byName
	}
	if byType != "" {
		return byType
	}
	return firstTarget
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
		return w.fail(fmt.Errorf("cannot set slide size after %d slide(s) written", w.slideCount))
	}
	if wPt <= 0 || hPt <= 0 {
		return w.fail(fmt.Errorf("invalid slide size %.2fx%.2f", wPt, hPt))
	}
	w.width = wPt
	w.height = hPt
	return nil
}

// SetNotesSize 设置流式演示文稿备注页与讲义页逻辑宽高（单位pt）
// 入参: wPt 备注页宽度(pt), hPt 备注页高度(pt)
// 返回: error 状态或尺寸非法错误
func (w *PresentationStreamWriter) SetNotesSize(wPt, hPt float64) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if wPt <= 0 || hPt <= 0 {
		return w.fail(fmt.Errorf("invalid notes size %.2fx%.2f", wPt, hPt))
	}
	w.notesWidth = wPt
	w.notesHeight = hPt
	return nil
}

// SetFirstSlideNum 设置流式演示文稿起始幻灯片页码
// 入参: num 起始页码（必须大于0）
// 返回: error 状态或参数非法错误
func (w *PresentationStreamWriter) SetFirstSlideNum(num int) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if num <= 0 {
		return w.fail(fmt.Errorf("%w: invalid first slide number %d", ErrOutOfRange, num))
	}
	w.firstSlideNum = num
	return nil
}

// SetTheme 设置流式演示文稿的共享DrawingML文档主题
// 入参: theme 文档主题配置
func (w *PresentationStreamWriter) SetTheme(theme *Theme) {
	if w == nil || w.closed {
		return
	}
	w.theme = pptxCloneThemePublicPtr(theme)
}

// AddMaster 向流式演示文稿注册一个幻灯片母版（须在写入首张幻灯片前调用）
// 入参: master 幻灯片母版模型指针
// 返回: int 已注册母版0基索引, error 状态或参数错误
func (w *PresentationStreamWriter) AddMaster(master *SlideMaster) (int, error) {
	if w == nil || w.closed {
		return -1, os.ErrClosed
	}
	if w.stickyErr != nil {
		return -1, w.stickyErr
	}
	if master == nil {
		return -1, w.fail(ErrNilArgument)
	}
	if w.slideCount > 0 {
		return -1, w.fail(fmt.Errorf("cannot add master after %d slide(s) written", w.slideCount))
	}
	layoutSeq := 0
	for _, existing := range w.masters {
		if existing == nil {
			continue
		}
		if len(existing.Layouts) == 0 {
			layoutSeq++
			continue
		}
		for _, ly := range existing.Layouts {
			if ly != nil {
				layoutSeq++
			}
		}
	}
	cloned := pptxCloneSlideMasterPtr(master)
	if w.layoutTargets == nil {
		w.layoutTargets = make(map[*SlideLayout]string)
	}
	for i, origLy := range master.Layouts {
		if origLy == nil {
			continue
		}
		layoutSeq++
		target := fmt.Sprintf("../slideLayouts/slideLayout%d.xml", layoutSeq)
		w.layoutTargets[origLy] = target
		if i < len(cloned.Layouts) && cloned.Layouts[i] != nil {
			w.layoutTargets[cloned.Layouts[i]] = target
		}
	}
	w.masters = append(w.masters, cloned)
	return len(w.masters) - 1, nil
}

// SetMasters 整体替换流式演示文稿的幻灯片母版列表（须在写入首张幻灯片前调用）
// 入参: masters 幻灯片母版指针切片
// 返回: error 状态错误
func (w *PresentationStreamWriter) SetMasters(masters []*SlideMaster) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.slideCount > 0 {
		return w.fail(fmt.Errorf("cannot set masters after %d slide(s) written", w.slideCount))
	}
	w.masters = make([]*SlideMaster, 0, len(masters))
	w.layoutTargets = make(map[*SlideLayout]string)
	layoutSeq := 0
	for _, m := range masters {
		if m == nil {
			continue
		}
		cloned := pptxCloneSlideMasterPtr(m)
		if len(m.Layouts) == 0 {
			layoutSeq++
		} else {
			for i, origLy := range m.Layouts {
				if origLy == nil {
					continue
				}
				layoutSeq++
				target := fmt.Sprintf("../slideLayouts/slideLayout%d.xml", layoutSeq)
				w.layoutTargets[origLy] = target
				if i < len(cloned.Layouts) && cloned.Layouts[i] != nil {
					w.layoutTargets[cloned.Layouts[i]] = target
				}
			}
		}
		w.masters = append(w.masters, cloned)
	}
	return nil
}

// SetNotesMaster 设置流式演示文稿备注母版（必须在写入首张幻灯片前调用）
// 入参: nm 备注母版模型指针
// 返回: error 关闭或写页后状态错误
func (w *PresentationStreamWriter) SetNotesMaster(nm *NotesMaster) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.slideCount > 0 {
		return w.fail(fmt.Errorf("cannot set notes master after %d slide(s) written", w.slideCount))
	}
	w.notesMaster = pptxCloneNotesMasterPtr(nm)
	if w.notesMaster != nil && w.ctx != nil {
		w.ctx.notesMasterTarget = "ppt/notesMasters/notesMaster1.xml"
	} else if w.ctx != nil {
		w.ctx.notesMasterTarget = ""
	}
	return nil
}

// SetHandoutMaster 设置流式演示文稿讲义母版
// 入参: hm 讲义母版模型指针
func (w *PresentationStreamWriter) SetHandoutMaster(hm *HandoutMaster) {
	if w == nil || w.closed {
		return
	}
	w.handoutMaster = pptxCloneHandoutMasterPtr(hm)
}

// SetPresentationProperties 设置流式演示文稿放映属性(ppt/presProps.xml)
// 入参: pp 演示属性模型指针
func (w *PresentationStreamWriter) SetPresentationProperties(pp *PresentationProperties) {
	if w == nil || w.closed {
		return
	}
	w.presProps = pptxClonePresPropsPtr(pp)
}

// SetViewProperties 设置流式演示文稿视图属性(ppt/viewProps.xml)
// 入参: vp 视图属性模型指针
func (w *PresentationStreamWriter) SetViewProperties(vp *ViewProperties) {
	if w == nil || w.closed {
		return
	}
	w.viewProps = pptxCloneViewPropsPtr(vp)
}

// SetTableStyles 设置流式演示文稿自定义表格样式列表与默认表格样式GUID
// 入参: styles 自定义表样式列表, defaultID 默认表格样式GUID
func (w *PresentationStreamWriter) SetTableStyles(styles []TableStyleDef, defaultID string) {
	if w == nil || w.closed {
		return
	}
	w.tableStyles = pptxCloneTableStyles(styles)
	w.defaultTableStyleID = defaultID
}

// AddEmbeddedFont 向流式演示文稿注册一个内嵌字体资源
// 入参: font 内嵌字体资源
// 返回: error 状态或参数非法错误
func (w *PresentationStreamWriter) AddEmbeddedFont(font PresentationEmbeddedFont) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if font.Family == "" || len(font.Data) == 0 {
		return w.fail(ErrNilArgument)
	}
	w.embeddedFonts = append(w.embeddedFonts, PresentationEmbeddedFont{
		Family: font.Family,
		Style:  font.Style,
		Data:   bytes.Clone(font.Data),
	})
	return nil
}

// AddSection 向流式演示文稿追加一个幻灯片分节定义
// 入参: name 分节名称, slideIndices 归属该分节的0基幻灯片索引列表
func (w *PresentationStreamWriter) AddSection(name string, slideIndices ...int) {
	if w == nil || w.closed {
		return
	}
	idxCopy := make([]int, len(slideIndices))
	copy(idxCopy, slideIndices)
	w.sections = append(w.sections, SlideSection{
		ID:           fmt.Sprintf("{%08X-5E00-4000-8000-%012X}", len(w.sections)+1, len(w.sections)+1),
		Name:         name,
		SlideIndices: idxCopy,
	})
}

// AddCustomShow 向流式演示文稿追加一个自定义放映方案
// 入参: name 自定义放映名称, slideIndices 放映包含的0基幻灯片索引列表
func (w *PresentationStreamWriter) AddCustomShow(name string, slideIndices ...int) {
	if w == nil || w.closed {
		return
	}
	idxCopy := make([]int, len(slideIndices))
	copy(idxCopy, slideIndices)
	w.customShows = append(w.customShows, CustomShow{
		ID:           uint32(len(w.customShows) + 1),
		Name:         name,
		SlideIndices: idxCopy,
	})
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

// WriteSlide 将单张幻灯片及其备注、图表（含内嵌表）、SmartArt与去重媒体即时压缩写入底层ZIP流
// 入参: slide 待写出的幻灯片模型
// 返回: error 关闭状态或写出错误
func (w *PresentationStreamWriter) WriteSlide(slide Slide) error {
	return w.WriteSlideWithLayout(slide, slide.LayoutName)
}

// WriteSlideWithLayout 按指定版式名称或类型匹配已注册母版版式并将单张幻灯片即时写入底层ZIP流
// 入参: slide 待写出的幻灯片模型, layoutName 目标版式名称或类型
// 返回: error 关闭状态或写出错误
func (w *PresentationStreamWriter) WriteSlideWithLayout(slide Slide, layoutName string) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	w.slideCount++
	slideRID := "rId" + strconv.Itoa(1000+w.slideCount)
	w.slideRelIDs = append(w.slideRelIDs, slideRID)
	layoutTarget := pptxStreamResolveLayoutTarget(w.masters, w.layoutTargets, slide.layoutRef, layoutName)
	pageBounds := gfxgo.RectXYWH(0, 0, w.width, w.height)
	if err := pptxWriteSlidePartExt(w.ctx, slide, w.slideCount, "ppt/presentation.xml", slideRID, layoutTarget, pageBounds); err != nil {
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
	spec := pptxScaffoldSpec{
		width:               w.width,
		height:              w.height,
		sizeType:            w.sizeType,
		notesWidth:          w.notesWidth,
		notesHeight:         w.notesHeight,
		firstSlideNum:       w.firstSlideNum,
		slideCount:          w.slideCount,
		slideRelIDs:         w.slideRelIDs,
		theme:               w.theme,
		masters:             w.masters,
		notesMaster:         w.notesMaster,
		handoutMaster:       w.handoutMaster,
		presProps:           w.presProps,
		viewProps:           w.viewProps,
		tableStyles:         w.tableStyles,
		defaultTableStyleID: w.defaultTableStyleID,
		sections:            w.sections,
		customShows:         w.customShows,
		embeddedFonts:       w.embeddedFonts,
		prot:                w.protection,
	}
	if err := pptxWriteScaffoldParts(w.ctx, spec); err != nil {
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
