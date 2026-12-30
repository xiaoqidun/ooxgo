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
	"math"
	"path"
	"reflect"
	"sort"
	"strconv"
	"strings"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// PPTX模板占位符默认定界符与词元类型常量
const (
	pptxTplDefaultOpenDelim  = "{{"
	pptxTplDefaultCloseDelim = "}}"
	pptxTplTokField          = pptxTplTokenKind(1)
	pptxTplTokSectionOpen    = pptxTplTokenKind(2)
	pptxTplTokSectionClose   = pptxTplTokenKind(3)
	pptxTplTokImage          = pptxTplTokenKind(4)
)

// PresentationTemplateImage 表示PPTX模板填充时的替换图片数据与尺寸适配配置
// Format留空时按图像字节头自动探测格式；Fit支持"contain"（默认等比适应）、"cover"（等比铺满居中裁剪）与"stretch"（拉伸填充）
type PresentationTemplateImage struct {
	Data    []byte
	Format  string
	AltText string
	Fit     string
}

// PresentationTemplateChartSeries 表示PPTX模板刷新图表时的单个数据系列
type PresentationTemplateChartSeries struct {
	Name        string
	Categories  []string
	Values      []float64
	XValues     []float64
	BubbleSizes []float64
}

// PresentationTemplateChartData 表示PPTX模板刷新图表时的标题、公共分类与系列数据
type PresentationTemplateChartData struct {
	Title      string
	Categories []string
	Series     []PresentationTemplateChartSeries
}

// PresentationTemplateFieldArgs 描述PPTX模板单个字段求值时的上下文与拦截覆写参数
// 母版、版式、备注母版与讲义母版中SlideIndex为-1；备注与批注中ElementName为空串；按元素Name或Alt直接绑定时RawPlaceholder为空串；仅Handled为true时采纳Override
type PresentationTemplateFieldArgs struct {
	SlideIndex     int
	ElementName    string
	FieldName      string
	RawPlaceholder string
	Value          any
	Handled        bool
	Override       any
}

// PresentationTemplateFieldFunc 定义PPTX模板字段解析拦截回调签名
type PresentationTemplateFieldFunc func(args *PresentationTemplateFieldArgs)

// PresentationTemplateOptions 配置PPTX模板占位符定界符、未匹配处理策略与字段拦截回调
type PresentationTemplateOptions struct {
	OpenDelim     string
	CloseDelim    string
	KeepUnmatched bool
	OnField       PresentationTemplateFieldFunc
}

// pptxTplTokenKind 表示PPTX模板占位符词元类别
type pptxTplTokenKind uint8

// pptxTplToken 描述从文本中解析出的单个模板占位符词元
type pptxTplToken struct {
	raw   string
	kind  pptxTplTokenKind
	name  string
	start int
	end   int
}

// pptxTplConfig 保存归一化后的PPTX模板引擎执行配置
type pptxTplConfig struct {
	open          string
	close         string
	keepUnmatched bool
	onField       PresentationTemplateFieldFunc
}

// pptxTplScope 保存模板求值作用域链及循环行内置变量上下文
type pptxTplScope struct {
	parent   *pptxTplScope
	data     map[string]any
	rowMap   map[string]any
	arrayKey string
	index    int
	count    int
	inLoop   bool
}

// pptxTplRowBlock 描述表格中待按数据切片展开的模板行区间
type pptxTplRowBlock struct {
	startRow    int
	endRow      int
	contentFrom int
	contentTo   int
	arrayKey    string
	explicit    bool
}

// pptxTplResolveConfig 将变参选项归一化为内部模板执行配置（多次传入时取最后一项）
// 入参: opts 可选模板配置列表
// 返回: pptxTplConfig 归一化配置
func pptxTplResolveConfig(opts []PresentationTemplateOptions) pptxTplConfig {
	cfg := pptxTplConfig{
		open:  pptxTplDefaultOpenDelim,
		close: pptxTplDefaultCloseDelim,
	}
	if len(opts) == 0 {
		return cfg
	}
	opt := opts[len(opts)-1]
	if opt.OpenDelim != "" {
		cfg.open = opt.OpenDelim
	}
	if opt.CloseDelim != "" {
		cfg.close = opt.CloseDelim
	}
	cfg.keepUnmatched = opt.KeepUnmatched
	cfg.onField = opt.OnField
	return cfg
}

// pptxTplScanTokens 从文本中扫描全部模板占位符词元
// 入参: text 待扫描文本, open 起始定界符, close 结束定界符
// 返回: []pptxTplToken 按出现顺序排列的词元切片
func pptxTplScanTokens(text, open, close string) []pptxTplToken {
	if text == "" || open == "" || close == "" {
		return nil
	}
	var out []pptxTplToken
	pos := 0
	for pos < len(text) {
		relOpen := strings.Index(text[pos:], open)
		if relOpen < 0 {
			break
		}
		start := pos + relOpen
		afterOpen := start + len(open)
		relClose := strings.Index(text[afterOpen:], close)
		if relClose < 0 {
			break
		}
		closeStart := afterOpen + relClose
		if nestedOpen := strings.LastIndex(text[afterOpen:closeStart], open); nestedOpen >= 0 {
			start = afterOpen + nestedOpen
			afterOpen = start + len(open)
		}
		end := closeStart + len(close)
		expr := strings.TrimSpace(text[afterOpen:closeStart])
		if expr != "" {
			tok := pptxTplToken{
				raw:   text[start:end],
				start: start,
				end:   end,
			}
			low := strings.ToLower(expr)
			if strings.HasPrefix(expr, "#") {
				name := strings.TrimSpace(expr[1:])
				if name != "" {
					tok.kind = pptxTplTokSectionOpen
					tok.name = name
					out = append(out, tok)
				}
			} else if strings.HasPrefix(expr, "/") {
				name := strings.TrimSpace(expr[1:])
				if name != "" {
					tok.kind = pptxTplTokSectionClose
					tok.name = name
					out = append(out, tok)
				}
			} else if strings.HasPrefix(low, "image:") {
				name := strings.TrimSpace(expr[6:])
				if name != "" {
					tok.kind = pptxTplTokImage
					tok.name = name
					out = append(out, tok)
				}
			} else {
				tok.kind = pptxTplTokField
				tok.name = expr
				out = append(out, tok)
			}
		}
		pos = end
	}
	return out
}

// pptxTplIsBuiltinLoopVar 判断字段名是否为循环内置变量
// 入参: name 字段名
// 返回: bool 是否为内置循环变量
func pptxTplIsBuiltinLoopVar(name string) bool {
	return name == "$index" || name == "$number" || name == "$count"
}

// pptxTplCloneRun 深拷贝单个SlideRun防止共享样式指针
// 入参: r 源文本片段
// 返回: SlideRun 深拷贝后的文本片段
func pptxTplCloneRun(r SlideRun) SlideRun {
	return pptxCloneParagraphs([]SlideParagraph{{Runs: []SlideRun{r}}})[0].Runs[0]
}

// pptxTplCloneTableRow 深拷贝表格单行全部单元格及所有样式指针
// 入参: row 源表格行单元格切片
// 返回: []SlideTableCell 深拷贝后的单元格切片
func pptxTplCloneTableRow(row []SlideTableCell) []SlideTableCell {
	if len(row) == 0 {
		return nil
	}
	return pptxCloneTable(&SlideTable{Rows: [][]SlideTableCell{row}}).Rows[0]
}

// pptxTplCloneChartSeries 深拷贝单个图表系列及全部样式指针
// 入参: ser 源图表系列
// 返回: ChartSeries 深拷贝后的图表系列
func pptxTplCloneChartSeries(ser ChartSeries) ChartSeries {
	return cloneChartPtr(&Chart{Series: []ChartSeries{ser}}).Series[0]
}

// pptxTplLookupInValue 沿点分路径在map、结构体或切片中查找目标值
// 入参: cur 当前根值, fieldPath 字段路径
// 返回: any 查找到的值, bool 是否命中
func pptxTplLookupInValue(cur any, fieldPath string) (any, bool) {
	if cur == nil || fieldPath == "" {
		return nil, false
	}
	if m, ok := cur.(map[string]any); ok {
		if v, exists := m[fieldPath]; exists {
			return v, true
		}
	}
	parts := strings.Split(fieldPath, ".")
	val := cur
	for _, seg := range parts {
		if val == nil || seg == "" {
			return nil, false
		}
		if m, ok := val.(map[string]any); ok {
			next, exists := m[seg]
			if !exists {
				return nil, false
			}
			val = next
			continue
		}
		rv := reflect.ValueOf(val)
		for rv.Kind() == reflect.Pointer || rv.Kind() == reflect.Interface {
			if rv.IsNil() {
				return nil, false
			}
			rv = rv.Elem()
		}
		switch rv.Kind() {
		case reflect.Map:
			if rv.Type().Key().Kind() != reflect.String {
				return nil, false
			}
			mv := rv.MapIndex(reflect.ValueOf(seg).Convert(rv.Type().Key()))
			if !mv.IsValid() {
				return nil, false
			}
			val = mv.Interface()
		case reflect.Struct:
			fv, ok := pptxTplLookupStructField(rv, seg)
			if !ok {
				return nil, false
			}
			val = fv
		case reflect.Slice, reflect.Array:
			idx, err := strconv.Atoi(seg)
			if err != nil || idx < 0 || idx >= rv.Len() {
				return nil, false
			}
			val = rv.Index(idx).Interface()
		default:
			return nil, false
		}
	}
	return val, true
}

// pptxTplLookupStructField 按字段名或json标签在结构体中查找导出字段值
// 入参: rv 结构体反射值, name 目标字段名
// 返回: any 字段值, bool 是否命中
func pptxTplLookupStructField(rv reflect.Value, name string) (any, bool) {
	rt := rv.Type()
	for i := 0; i < rt.NumField(); i++ {
		sf := rt.Field(i)
		if !sf.IsExported() {
			continue
		}
		if sf.Name == name {
			return rv.Field(i).Interface(), true
		}
		if tag := sf.Tag.Get("json"); tag != "" {
			if comma := strings.IndexByte(tag, ','); comma >= 0 {
				tag = tag[:comma]
			}
			if tag == name {
				return rv.Field(i).Interface(), true
			}
		}
	}
	return nil, false
}

// pptxTplFormatValue 将任意标量值格式化为模板输出字符串
// 入参: val 待格式化值
// 返回: string 文本表示
func pptxTplFormatValue(val any) string {
	if val == nil {
		return ""
	}
	switch v := val.(type) {
	case string:
		return strings.ReplaceAll(strings.ReplaceAll(v, "\r\n", "\n"), "\r", "\n")
	case bool:
		return strconv.FormatBool(v)
	case int:
		return strconv.Itoa(v)
	case int8:
		return strconv.FormatInt(int64(v), 10)
	case int16:
		return strconv.FormatInt(int64(v), 10)
	case int32:
		return strconv.FormatInt(int64(v), 10)
	case int64:
		return strconv.FormatInt(v, 10)
	case uint:
		return strconv.FormatUint(uint64(v), 10)
	case uint8:
		return strconv.FormatUint(uint64(v), 10)
	case uint16:
		return strconv.FormatUint(uint64(v), 10)
	case uint32:
		return strconv.FormatUint(uint64(v), 10)
	case uint64:
		return strconv.FormatUint(v, 10)
	case float32:
		return pptxTplFormatFloat(float64(v))
	case float64:
		return pptxTplFormatFloat(v)
	case fmt.Stringer:
		return strings.ReplaceAll(strings.ReplaceAll(v.String(), "\r\n", "\n"), "\r", "\n")
	default:
		return fmt.Sprint(val)
	}
}

// pptxTplFormatFloat 将浮点数格式化为无不必要科学计数法的紧凑字符串
// 入参: v 浮点数值
// 返回: string 格式化字符串
func pptxTplFormatFloat(v float64) string {
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return strconv.FormatFloat(v, 'g', -1, 64)
	}
	av := math.Abs(v)
	if av != 0 && (av >= 1e15 || av < 1e-6) {
		return strconv.FormatFloat(v, 'g', -1, 64)
	}
	return strconv.FormatFloat(v, 'f', -1, 64)
}

// pptxTplIsScalar 判断值是否为可直接绑定文本的标量类型
// 入参: val 待检测值
// 返回: bool 是否为标量类型
func pptxTplIsScalar(val any) bool {
	if val == nil {
		return false
	}
	switch val.(type) {
	case string, bool, int, int8, int16, int32, int64, uint, uint8, uint16, uint32, uint64, float32, float64, fmt.Stringer:
		return true
	default:
		return false
	}
}

// pptxTplExtractImage 从任意值中提取PresentationTemplateImage结构
// 入参: val 待检测值
// 返回: PresentationTemplateImage 替换图片数据与尺寸适配配置, bool 是否为有效图片数据
func pptxTplExtractImage(val any) (PresentationTemplateImage, bool) {
	switch v := val.(type) {
	case PresentationTemplateImage:
		if len(v.Data) > 0 {
			return v, true
		}
	case *PresentationTemplateImage:
		if v != nil && len(v.Data) > 0 {
			return *v, true
		}
	case []byte:
		if len(v) > 0 {
			return PresentationTemplateImage{Data: v}, true
		}
	}
	return PresentationTemplateImage{}, false
}

// pptxTplExtractChartData 从任意值中提取PresentationTemplateChartData结构
// 入参: val 待检测值
// 返回: PresentationTemplateChartData 图表刷新数据, bool 是否为有效图表数据
func pptxTplExtractChartData(val any) (PresentationTemplateChartData, bool) {
	switch v := val.(type) {
	case PresentationTemplateChartData:
		return v, true
	case *PresentationTemplateChartData:
		if v != nil {
			return *v, true
		}
	}
	return PresentationTemplateChartData{}, false
}

// pptxTplExtractSlice 将任意切片或数组值转换为统一条目切片并标识是否为切片类型
// 入参: val 待检测值
// 返回: []any 展开后的元素切片, bool 是否为切片或数组类型
func pptxTplExtractSlice(val any) ([]any, bool) {
	if val == nil {
		return nil, false
	}
	switch v := val.(type) {
	case []byte:
		return nil, false
	case []map[string]any:
		out := make([]any, len(v))
		for i := range v {
			out[i] = v[i]
		}
		return out, true
	case [][]any:
		out := make([]any, len(v))
		for i := range v {
			out[i] = v[i]
		}
		return out, true
	case []any:
		return v, true
	}
	rv := reflect.ValueOf(val)
	if rv.Kind() != reflect.Slice && rv.Kind() != reflect.Array {
		return nil, false
	}
	if rv.Type().Elem().Kind() == reflect.Uint8 {
		return nil, false
	}
	out := make([]any, rv.Len())
	for i := 0; i < rv.Len(); i++ {
		out[i] = rv.Index(i).Interface()
	}
	return out, true
}

// pptxTplItemToRowMap 将循环单条记录转为map视图以供字段求值
// 入参: item 循环单条记录, arrayKey 所属数组键名
// 返回: map[string]any 归一化后的行字段映射
func pptxTplItemToRowMap(item any, arrayKey string) map[string]any {
	if item == nil {
		return map[string]any{}
	}
	if m, ok := item.(map[string]any); ok {
		return m
	}
	out := map[string]any{
		".":    item,
		"this": item,
	}
	if arrayKey != "" {
		out[arrayKey] = item
	}
	rv := reflect.ValueOf(item)
	for rv.Kind() == reflect.Pointer || rv.Kind() == reflect.Interface {
		if rv.IsNil() {
			return out
		}
		rv = rv.Elem()
	}
	switch rv.Kind() {
	case reflect.Map:
		if rv.Type().Key().Kind() == reflect.String {
			iter := rv.MapRange()
			for iter.Next() {
				out[iter.Key().String()] = iter.Value().Interface()
			}
		}
	case reflect.Struct:
		rt := rv.Type()
		for i := 0; i < rt.NumField(); i++ {
			sf := rt.Field(i)
			if !sf.IsExported() {
				continue
			}
			fv := rv.Field(i).Interface()
			out[sf.Name] = fv
			if tag := sf.Tag.Get("json"); tag != "" {
				if comma := strings.IndexByte(tag, ','); comma >= 0 {
					tag = tag[:comma]
				}
				if tag != "" && tag != "-" {
					if _, exists := out[tag]; !exists {
						out[tag] = fv
					}
				}
			}
		}
	case reflect.Slice, reflect.Array:
		for i := 0; i < rv.Len(); i++ {
			out[strconv.Itoa(i)] = rv.Index(i).Interface()
		}
	}
	return out
}

// pptxTplEvalAny 解析字段并执行OnField拦截回调返回最终任意类型值与是否命中标志
// 入参: slideIdx 幻灯片0基索引, elemName 元素名称, fieldName 字段名, rawPlaceholder 原始占位符文本, val 原始查找值, found 原始是否命中, cfg 模板配置
// 返回: any 最终值, bool 是否已匹配或由回调接管
func pptxTplEvalAny(slideIdx int, elemName, fieldName, rawPlaceholder string, val any, found bool, cfg pptxTplConfig) (any, bool) {
	if cfg.onField == nil {
		return val, found
	}
	args := PresentationTemplateFieldArgs{
		SlideIndex:     slideIdx,
		ElementName:    elemName,
		FieldName:      fieldName,
		RawPlaceholder: rawPlaceholder,
		Value:          val,
	}
	cfg.onField(&args)
	if args.Handled {
		return args.Override, true
	}
	return val, found
}

// pptxTplEvalText 解析字段并经OnField回调后返回最终替换字符串
// 入参: slideIdx 幻灯片0基索引, elemName 元素名称, tok 占位符词元, scope 数据作用域, cfg 模板配置
// 返回: string 替换文本, bool 是否发生实际匹配或清空
func pptxTplEvalText(slideIdx int, elemName string, tok pptxTplToken, scope *pptxTplScope, cfg pptxTplConfig) (string, bool) {
	rawVal, found := scope.lookup(tok.name)
	finalVal, resolved := pptxTplEvalAny(slideIdx, elemName, tok.name, tok.raw, rawVal, found, cfg)
	if resolved {
		return pptxTplFormatValue(finalVal), true
	}
	if cfg.keepUnmatched {
		return tok.raw, false
	}
	return "", true
}

// pptxTplReplacePlainText 对纯字符串执行模板占位符替换
// 入参: text 源文本, slideIdx 幻灯片0基索引, elemName 元素名称, scope 数据作用域, cfg 模板配置, stripSection 是否移除区块起止标记
// 返回: string 替换后文本, bool 是否发生变化
func pptxTplReplacePlainText(text string, slideIdx int, elemName string, scope *pptxTplScope, cfg pptxTplConfig, stripSection bool) (string, bool) {
	tokens := pptxTplScanTokens(text, cfg.open, cfg.close)
	if len(tokens) == 0 {
		return text, false
	}
	var sb strings.Builder
	sb.Grow(len(text))
	last := 0
	changed := false
	for _, tok := range tokens {
		sb.WriteString(text[last:tok.start])
		switch tok.kind {
		case pptxTplTokSectionOpen, pptxTplTokSectionClose:
			if stripSection || !cfg.keepUnmatched {
				changed = true
			} else {
				sb.WriteString(tok.raw)
			}
		case pptxTplTokImage:
			rawVal, found := scope.lookup(tok.name)
			if !found {
				rawVal, found = scope.lookup("image:" + tok.name)
			}
			finalVal, resolved := pptxTplEvalAny(slideIdx, elemName, tok.name, tok.raw, rawVal, found, cfg)
			if resolved {
				if _, isImg := pptxTplExtractImage(finalVal); !isImg {
					sb.WriteString(pptxTplFormatValue(finalVal))
				}
				changed = true
			} else if cfg.keepUnmatched {
				sb.WriteString(tok.raw)
			} else {
				changed = true
			}
		default:
			rep, mod := pptxTplEvalText(slideIdx, elemName, tok, scope, cfg)
			sb.WriteString(rep)
			if mod || rep != tok.raw {
				changed = true
			}
		}
		last = tok.end
	}
	if !changed {
		return text, false
	}
	sb.WriteString(text[last:])
	return sb.String(), true
}

// pptxTplReplaceParagraphRuns 跨Run无损替换段落内占位符并完整继承首个命中Run格式
// 入参: runs 段落原始Run切片, slideIdx 幻灯片0基索引, elemName 元素名称, scope 数据作用域, cfg 模板配置, stripSection 是否移除区块起止标记
// 返回: []SlideRun 替换后Run切片, bool 是否发生变化
func pptxTplReplaceParagraphRuns(runs []SlideRun, slideIdx int, elemName string, scope *pptxTplScope, cfg pptxTplConfig, stripSection bool) ([]SlideRun, bool) {
	if len(runs) == 0 {
		return runs, false
	}
	type runSpan struct {
		idx   int
		start int
		end   int
	}
	var fullBuf strings.Builder
	spans := make([]runSpan, 0, len(runs))
	for i, r := range runs {
		st := fullBuf.Len()
		fullBuf.WriteString(r.Text)
		spans = append(spans, runSpan{idx: i, start: st, end: fullBuf.Len()})
	}
	full := fullBuf.String()
	tokens := pptxTplScanTokens(full, cfg.open, cfg.close)
	if len(tokens) == 0 {
		return runs, false
	}
	isZeroSpecial := func(i int) bool {
		return spans[i].start == spans[i].end && (runs[i].Math != nil || runs[i].FieldType != "")
	}
	findRunIdx := func(bytePos int) int {
		for _, sp := range spans {
			if bytePos >= sp.start && bytePos < sp.end {
				return sp.idx
			}
		}
		return 0
	}
	type piece struct {
		runIdx      int
		text        string
		replaced    bool
		keepSpecial bool
	}
	var pieces []piece
	nextSpecial := 0
	emitSpecialsUpTo := func(bytePos int, inclusive bool) {
		for nextSpecial < len(spans) {
			if spans[nextSpecial].start > bytePos || (!inclusive && spans[nextSpecial].start >= bytePos) {
				break
			}
			if isZeroSpecial(nextSpecial) {
				pieces = append(pieces, piece{runIdx: nextSpecial, keepSpecial: true})
			}
			nextSpecial++
		}
	}
	appendSliceRange := func(a, b int) {
		for a < b {
			emitSpecialsUpTo(a, true)
			ri := findRunIdx(a)
			end := spans[ri].end
			if end > b {
				end = b
			}
			if end > a {
				pieces = append(pieces, piece{runIdx: ri, text: full[a:end]})
				a = end
			} else {
				a++
			}
		}
	}
	changed := false
	lastCopy := 0
	for _, tok := range tokens {
		var rep string
		var mod bool
		switch tok.kind {
		case pptxTplTokSectionOpen, pptxTplTokSectionClose:
			if stripSection || !cfg.keepUnmatched {
				rep = ""
				mod = true
			} else {
				rep = tok.raw
				mod = false
			}
		case pptxTplTokImage:
			rawVal, found := scope.lookup(tok.name)
			if !found {
				rawVal, found = scope.lookup("image:" + tok.name)
			}
			finalVal, resolved := pptxTplEvalAny(slideIdx, elemName, tok.name, tok.raw, rawVal, found, cfg)
			if resolved {
				if _, isImg := pptxTplExtractImage(finalVal); !isImg {
					rep = pptxTplFormatValue(finalVal)
				}
				mod = true
			} else if cfg.keepUnmatched {
				rep = tok.raw
				mod = false
			} else {
				rep = ""
				mod = true
			}
		default:
			rep, mod = pptxTplEvalText(slideIdx, elemName, tok, scope, cfg)
		}
		if !mod && rep == tok.raw {
			continue
		}
		if tok.start > lastCopy {
			appendSliceRange(lastCopy, tok.start)
		}
		emitSpecialsUpTo(tok.start, true)
		ri := findRunIdx(tok.start)
		if rep != "" {
			pieces = append(pieces, piece{runIdx: ri, text: rep, replaced: true})
		}
		emitSpecialsUpTo(tok.end, false)
		lastCopy = tok.end
		changed = true
	}
	if !changed {
		return runs, false
	}
	if lastCopy < len(full) {
		appendSliceRange(lastCopy, len(full))
	}
	emitSpecialsUpTo(len(full), true)
	merged := make([]SlideRun, 0, len(pieces))
	mergedSrc := make([]int, 0, len(pieces))
	mergedSpecial := make([]bool, 0, len(pieces))
	for _, pc := range pieces {
		if pc.keepSpecial {
			merged = append(merged, pptxTplCloneRun(runs[pc.runIdx]))
			mergedSrc = append(mergedSrc, pc.runIdx)
			mergedSpecial = append(mergedSpecial, true)
			continue
		}
		if len(merged) > 0 && !mergedSpecial[len(mergedSpecial)-1] && mergedSrc[len(mergedSrc)-1] == pc.runIdx {
			merged[len(merged)-1].Text += pc.text
			if pc.replaced && merged[len(merged)-1].Math != nil {
				merged[len(merged)-1].Math = &MathFormula{Display: merged[len(merged)-1].Math.Display, Align: merged[len(merged)-1].Math.Align}
			}
			continue
		}
		r := pptxTplCloneRun(runs[pc.runIdx])
		r.Text = pc.text
		if pc.replaced && r.Math != nil {
			r.Math = &MathFormula{Display: r.Math.Display, Align: r.Math.Align}
		}
		merged = append(merged, r)
		mergedSrc = append(mergedSrc, pc.runIdx)
		mergedSpecial = append(mergedSpecial, false)
	}
	if len(merged) == 0 {
		empty := pptxTplCloneRun(runs[0])
		empty.Text = ""
		if empty.Math != nil {
			empty.Math = &MathFormula{Display: empty.Math.Display, Align: empty.Math.Align}
		}
		merged = append(merged, empty)
	}
	return merged, true
}

// pptxTplReplaceParagraphs 对段落切片执行跨Run模板占位符替换
// 入参: paras 段落切片, slideIdx 幻灯片0基索引, elemName 元素名称, scope 数据作用域, cfg 模板配置, stripSection 是否移除区块起止标记
// 返回: bool 是否发生任意替换
func pptxTplReplaceParagraphs(paras []SlideParagraph, slideIdx int, elemName string, scope *pptxTplScope, cfg pptxTplConfig, stripSection bool) bool {
	changed := false
	for i := range paras {
		newRuns, mod := pptxTplReplaceParagraphRuns(paras[i].Runs, slideIdx, elemName, scope, cfg, stripSection)
		if mod {
			paras[i].Runs = newRuns
			changed = true
		}
	}
	return changed
}

// pptxTplParagraphsHasTokens 检查段落切片拼接文本中是否包含任意占位符词元
// 入参: paras 段落切片, cfg 模板配置
// 返回: bool 是否存在占位符
func pptxTplParagraphsHasTokens(paras []SlideParagraph, cfg pptxTplConfig) bool {
	for i := range paras {
		var sb strings.Builder
		for _, r := range paras[i].Runs {
			sb.WriteString(r.Text)
		}
		if len(pptxTplScanTokens(sb.String(), cfg.open, cfg.close)) > 0 {
			return true
		}
	}
	return false
}

// pptxTplParagraphsFirstImageToken 从段落切片中查找首个image:占位符词元
// 入参: paras 段落切片, cfg 模板配置
// 返回: pptxTplToken 匹配到的图片占位符词元, bool 是否找到
func pptxTplParagraphsFirstImageToken(paras []SlideParagraph, cfg pptxTplConfig) (pptxTplToken, bool) {
	for i := range paras {
		var sb strings.Builder
		for _, r := range paras[i].Runs {
			sb.WriteString(r.Text)
		}
		for _, tok := range pptxTplScanTokens(sb.String(), cfg.open, cfg.close) {
			if tok.kind == pptxTplTokImage {
				return tok, true
			}
		}
	}
	return pptxTplToken{}, false
}

// pptxTplSetParagraphsScalarText 将元素或单元格的文本替换为标量字符串并保留首段首Run原格式
// 入参: paras 目标段落切片指针, text 新文本内容, defaultFontSize 无已有Run时的默认字号pt
func pptxTplSetParagraphsScalarText(paras *[]SlideParagraph, text string, defaultFontSize float64) {
	norm := strings.ReplaceAll(strings.ReplaceAll(text, "\r\n", "\n"), "\r", "\n")
	if len(*paras) > 0 {
		p0 := (*paras)[0]
		if len(p0.Runs) > 0 {
			r0 := pptxTplCloneRun(p0.Runs[0])
			r0.Text = norm
			if r0.Math != nil {
				r0.Math = nil
			}
			p0.Runs = []SlideRun{r0}
		} else {
			ff := p0.EndParaFontFamily
			if ff == "" {
				ff = "Calibri"
			}
			fs := p0.EndParaFontSize
			if fs <= 0 {
				fs = defaultFontSize
			}
			p0.Runs = []SlideRun{{
				Text:       norm,
				FontFamily: ff,
				FontSize:   fs,
				Color:      gfxgo.Black,
			}}
		}
		*paras = []SlideParagraph{p0}
		return
	}
	*paras = []SlideParagraph{{
		Align: "left",
		Runs: []SlideRun{{
			Text:       norm,
			FontFamily: "Calibri",
			FontSize:   defaultFontSize,
			Color:      gfxgo.Black,
		}},
	}}
}

// pptxTplNormalizeImageFormat 将图片格式字符串规范化为标准小写格式名
// 入参: format 原始格式或扩展名字符串
// 返回: string 规范化后的格式名
func pptxTplNormalizeImageFormat(format string) string {
	f := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(format), "."))
	switch f {
	case "jpg":
		return "jpeg"
	case "tif":
		return "tiff"
	default:
		return f
	}
}

// pptxTplApplyImage 将目标元素替换为指定图片并按Fit模式结合图像真实像素尺寸调整Bounds或Crop
// 入参: el 目标元素指针, img 替换图片数据与尺寸适配配置, fromTextElement 是否由文本框或形状转换而来
func pptxTplApplyImage(el *SlideElement, img PresentationTemplateImage, fromTextElement bool) {
	if el == nil || len(img.Data) == 0 {
		return
	}
	raw := bytes.Clone(img.Data)
	info, probeErr := baseimg.Probe(raw)
	fmtName := pptxTplNormalizeImageFormat(img.Format)
	if fmtName == "" && probeErr == nil {
		fmtName = pptxTplNormalizeImageFormat(info.Format)
	}
	if fmtName == "" {
		fmtName = pptxTplNormalizeImageFormat(baseimg.Detect(raw))
	}
	if fmtName == "" {
		detExt, _ := detectMediaExtAndMIME(raw, "")
		fmtName = pptxTplNormalizeImageFormat(detExt)
	}
	if fmtName == "" {
		fmtName = "png"
	}
	el.Kind = "image"
	if fmtName == "svg" {
		el.SVGData = raw
		el.ImageData = nil
		el.ImageFormat = "svg"
	} else {
		el.ImageData = raw
		el.ImageFormat = fmtName
		el.SVGData = nil
	}
	el.FallbackImageData = nil
	el.FallbackImageFormat = ""
	el.RawGraphicXML = nil
	el.rawRels = nil
	el.rawParts = nil
	el.srcPartPath = ""
	el.ImageTile = false
	el.ImageFillRect = gfxgo.Rect{}
	if fromTextElement {
		el.Paragraphs = nil
		el.Fill = nil
		el.Table = nil
		el.Chart = nil
		el.SmartArt = nil
		el.Media = nil
		el.Children = nil
		el.GroupChildBounds = nil
		el.IsConnector = false
		if el.PresetGeometry == "" {
			el.PresetGeometry = "rect"
		}
	}
	if img.AltText != "" {
		el.Alt = img.AltText
	}
	fit := strings.ToLower(strings.TrimSpace(img.Fit))
	if fit == "" {
		fit = "contain"
	}
	box := el.Bounds
	boxW := box.Width()
	boxH := box.Height()
	imgW := 0
	imgH := 0
	if probeErr == nil && info.Width > 0 && info.Height > 0 {
		imgW = info.Width
		imgH = info.Height
	}
	switch fit {
	case "stretch":
		el.Crop = gfxgo.Rect{}
	case "cover":
		el.Crop = gfxgo.Rect{}
		if boxW > 0 && boxH > 0 && imgW > 0 && imgH > 0 {
			imgAspect := float64(imgW) / float64(imgH)
			boxAspect := boxW / boxH
			if imgAspect > boxAspect {
				visW := boxAspect / imgAspect
				margin := (1.0 - visW) * 0.5
				el.Crop = gfxgo.Rect{Min: gfxgo.Pt(margin, 0), Max: gfxgo.Pt(1.0-margin, 1.0)}
			} else if imgAspect < boxAspect {
				visH := imgAspect / boxAspect
				margin := (1.0 - visH) * 0.5
				el.Crop = gfxgo.Rect{Min: gfxgo.Pt(0, margin), Max: gfxgo.Pt(1.0, 1.0-margin)}
			}
		}
	default:
		el.Crop = gfxgo.Rect{}
		if boxW > 0 && boxH > 0 && imgW > 0 && imgH > 0 {
			scale := math.Min(boxW/float64(imgW), boxH/float64(imgH))
			newW := float64(imgW) * scale
			newH := float64(imgH) * scale
			dx := (boxW - newW) * 0.5
			dy := (boxH - newH) * 0.5
			el.Bounds = gfxgo.RectXYWH(box.Min.X+dx, box.Min.Y+dy, newW, newH)
		}
	}
}

// pptxTplFillImageElement 对图片元素执行占位符与名称/AltText双模式图片替换
// 入参: el 图片元素指针, slideIdx 幻灯片0基索引, scope 数据作用域, cfg 模板配置
// 返回: bool 是否发生修改
func pptxTplFillImageElement(el *SlideElement, slideIdx int, scope *pptxTplScope, cfg pptxTplConfig) bool {
	if el == nil {
		return false
	}
	changed := false
	evalAttr := func(attr string) (PresentationTemplateImage, pptxTplToken, bool, string, bool) {
		tokens := pptxTplScanTokens(attr, cfg.open, cfg.close)
		if len(tokens) == 0 {
			return PresentationTemplateImage{}, pptxTplToken{}, false, attr, false
		}
		var sb strings.Builder
		sb.Grow(len(attr))
		last := 0
		textChanged := false
		for _, tok := range tokens {
			sb.WriteString(attr[last:tok.start])
			if tok.kind == pptxTplTokImage || tok.kind == pptxTplTokField {
				rawVal, found := scope.lookup(tok.name)
				if !found && tok.kind == pptxTplTokImage {
					rawVal, found = scope.lookup("image:" + tok.name)
				}
				finalVal, resolved := pptxTplEvalAny(slideIdx, el.Name, tok.name, tok.raw, rawVal, found, cfg)
				if resolved {
					if img, ok := pptxTplExtractImage(finalVal); ok {
						return img, tok, true, "", false
					}
					sb.WriteString(pptxTplFormatValue(finalVal))
					textChanged = true
				} else if cfg.keepUnmatched {
					sb.WriteString(tok.raw)
				} else {
					textChanged = true
				}
			} else if cfg.keepUnmatched {
				sb.WriteString(tok.raw)
			} else {
				textChanged = true
			}
			last = tok.end
		}
		sb.WriteString(attr[last:])
		return PresentationTemplateImage{}, pptxTplToken{}, false, sb.String(), textChanged
	}
	if img, tok, ok, newAlt, altChanged := evalAttr(el.Alt); ok {
		pptxTplApplyImage(el, img, false)
		if img.AltText == "" {
			el.Alt = strings.TrimSpace(strings.Replace(el.Alt, tok.raw, "", 1))
		}
		return true
	} else if altChanged {
		el.Alt = newAlt
		changed = true
	}
	if img, tok, ok, newName, nameChanged := evalAttr(el.Name); ok {
		pptxTplApplyImage(el, img, false)
		replName := img.AltText
		if replName == "" {
			replName = tok.name
		}
		el.Name = strings.TrimSpace(strings.Replace(el.Name, tok.raw, replName, 1))
		return true
	} else if nameChanged && strings.TrimSpace(newName) != "" {
		el.Name = newName
		changed = true
	}
	for _, key := range []string{el.Name, el.Alt} {
		if key == "" {
			continue
		}
		if rawVal, found := scope.lookup(key); found {
			finalVal, resolved := pptxTplEvalAny(slideIdx, el.Name, key, "", rawVal, true, cfg)
			if resolved {
				if img, ok := pptxTplExtractImage(finalVal); ok {
					pptxTplApplyImage(el, img, false)
					return true
				}
			}
		}
	}
	return changed
}

// pptxTplApplyChartData 将PresentationTemplateChartData写入图表并保留原视觉样式、清除过期XML与工作簿缓存
// 入参: ch 目标图表模型指针, cd 新图表刷新数据, clearTitleIfEmpty 标题为空时是否清空占位符原标题
func pptxTplApplyChartData(ch *Chart, cd PresentationTemplateChartData, clearTitleIfEmpty bool) {
	if ch == nil {
		return
	}
	if cd.Title != "" {
		if ch.TitleStyle == nil && len(ch.TitleRichText) > 0 {
			r0 := ch.TitleRichText[0]
			ch.TitleStyle = &ChartTextStyle{
				FontFamily: r0.FontFamily,
				FontSize:   r0.FontSize,
				Bold:       r0.Bold,
				Italic:     r0.Italic,
				Color:      cloneColorPtr(r0.Color),
			}
		}
		ch.Title = cd.Title
		ch.TitleFormula = ""
		ch.TitleRichText = nil
	} else if clearTitleIfEmpty {
		ch.Title = ""
		ch.TitleFormula = ""
		ch.TitleRichText = nil
	}
	if cd.Series != nil {
		origSeries := ch.Series
		newSeries := make([]ChartSeries, len(cd.Series))
		for i, src := range cd.Series {
			var dst ChartSeries
			if i < len(origSeries) {
				dst = pptxTplCloneChartSeries(origSeries[i])
			} else if len(origSeries) > 0 {
				dst = pptxTplCloneChartSeries(origSeries[len(origSeries)-1])
			}
			dst.Name = src.Name
			dst.NameFormula = ""
			if len(src.Categories) > 0 {
				dst.Categories = append([]string(nil), src.Categories...)
			} else if len(cd.Categories) > 0 {
				dst.Categories = append([]string(nil), cd.Categories...)
			} else if len(src.Values) > 0 && len(dst.Categories) != len(src.Values) {
				dst.Categories = nil
			}
			dst.CategoryLevels = nil
			dst.CategoryFormula = ""
			dst.Values = append([]float64(nil), src.Values...)
			dst.ValueFormula = ""
			dst.XValues = append([]float64(nil), src.XValues...)
			dst.XFormula = ""
			dst.BubbleSizes = append([]float64(nil), src.BubbleSizes...)
			dst.BubbleFormula = ""
			maxPts := max(len(dst.Values), max(len(dst.XValues), len(dst.Categories)))
			if len(dst.DataPoints) > 0 {
				kept := dst.DataPoints[:0]
				for _, dp := range dst.DataPoints {
					if dp.Index >= 0 && dp.Index < maxPts {
						kept = append(kept, dp)
					}
				}
				dst.DataPoints = kept
			}
			dst.DataLabelsRange = ""
			if len(dst.CustomDataLabels) > 0 && len(dst.CustomDataLabels) != maxPts {
				dst.CustomDataLabels = nil
			}
			newSeries[i] = dst
		}
		ch.Series = newSeries
	} else if len(cd.Categories) > 0 {
		for i := range ch.Series {
			ch.Series[i].Categories = append([]string(nil), cd.Categories...)
			ch.Series[i].CategoryLevels = nil
			ch.Series[i].CategoryFormula = ""
		}
	}
	pptxTplInvalidateChartCache(ch)
}

// pptxTplInvalidateChartCache 清除图表的原始XML、旧内嵌工作簿与指纹快照确保写出最新数据
// 入参: ch 目标图表模型指针
func pptxTplInvalidateChartCache(ch *Chart) {
	if ch == nil {
		return
	}
	ch.RawXML = nil
	ch.ExternalWorkbook = nil
	ch.hasOrigFingerprint = false
	ch.origFingerprint = [32]byte{}
	ch.hasOrigSeriesFingerprint = false
	ch.origSeriesFingerprint = [32]byte{}
}

// pptxTplReplaceChartRichRuns 跨ChartRichRun无损替换图表富文本标题中的占位符
// 入参: runs 图表富文本片段切片, slideIdx 幻灯片0基索引, elemName 元素名称, scope 数据作用域, cfg 模板配置
// 返回: []ChartRichRun 替换后的富文本切片, string 拼接后的纯文本, bool 是否发生变化
func pptxTplReplaceChartRichRuns(runs []ChartRichRun, slideIdx int, elemName string, scope *pptxTplScope, cfg pptxTplConfig) ([]ChartRichRun, string, bool) {
	if len(runs) == 0 {
		return runs, "", false
	}
	var fullBuf strings.Builder
	starts := make([]int, len(runs))
	ends := make([]int, len(runs))
	for i, r := range runs {
		starts[i] = fullBuf.Len()
		fullBuf.WriteString(r.Text)
		ends[i] = fullBuf.Len()
	}
	full := fullBuf.String()
	tokens := pptxTplScanTokens(full, cfg.open, cfg.close)
	if len(tokens) == 0 {
		return runs, full, false
	}
	findIdx := func(pos int) int {
		for i := range runs {
			if pos >= starts[i] && pos < ends[i] {
				return i
			}
		}
		return 0
	}
	var out []ChartRichRun
	appendOrig := func(a, b int) {
		for a < b {
			ri := findIdx(a)
			e := ends[ri]
			if e > b {
				e = b
			}
			r := runs[ri]
			r.Color = cloneColorPtr(r.Color)
			r.Text = full[a:e]
			out = append(out, r)
			a = e
		}
	}
	changed := false
	last := 0
	for _, tok := range tokens {
		if tok.kind != pptxTplTokField {
			continue
		}
		rep, mod := pptxTplEvalText(slideIdx, elemName, tok, scope, cfg)
		if !mod && rep == tok.raw {
			continue
		}
		if tok.start > last {
			appendOrig(last, tok.start)
		}
		if rep != "" {
			ri := findIdx(tok.start)
			r := runs[ri]
			r.Color = cloneColorPtr(r.Color)
			r.Text = rep
			out = append(out, r)
		}
		last = tok.end
		changed = true
	}
	if !changed {
		return runs, full, false
	}
	if last < len(full) {
		appendOrig(last, len(full))
	}
	var plain strings.Builder
	for _, r := range out {
		plain.WriteString(r.Text)
	}
	return out, plain.String(), true
}

// pptxTplFillChartElement 对图表元素执行标题占位符绑定、按Name数据绑定与图表内文本占位符替换
// 入参: el 图表元素指针, slideIdx 幻灯片0基索引, scope 数据作用域, cfg 模板配置
// 返回: bool 是否发生修改
func pptxTplFillChartElement(el *SlideElement, slideIdx int, scope *pptxTplScope, cfg pptxTplConfig) bool {
	if el == nil || el.Chart == nil {
		return false
	}
	ch := el.Chart
	changed := false
	dataApplied := false
	titleHandled := false
	titleText := strings.TrimSpace(ch.Title)
	if titleText == "" && len(ch.TitleRichText) > 0 {
		var sb strings.Builder
		for _, r := range ch.TitleRichText {
			sb.WriteString(r.Text)
		}
		titleText = strings.TrimSpace(sb.String())
	}
	if toks := pptxTplScanTokens(titleText, cfg.open, cfg.close); len(toks) == 1 && toks[0].kind == pptxTplTokField && toks[0].start == 0 && toks[0].end == len(titleText) {
		rawVal, found := scope.lookup(toks[0].name)
		finalVal, resolved := pptxTplEvalAny(slideIdx, el.Name, toks[0].name, toks[0].raw, rawVal, found, cfg)
		titleHandled = true
		if resolved {
			if cd, ok := pptxTplExtractChartData(finalVal); ok {
				pptxTplApplyChartData(ch, cd, true)
				el.RawGraphicXML = nil
				changed = true
				dataApplied = true
			} else {
				rep := pptxTplFormatValue(finalVal)
				if len(ch.TitleRichText) > 0 {
					r0 := ch.TitleRichText[0]
					r0.Color = cloneColorPtr(r0.Color)
					r0.Text = rep
					ch.TitleRichText = []ChartRichRun{r0}
				}
				ch.Title = rep
				ch.TitleFormula = ""
				changed = true
			}
		} else if !cfg.keepUnmatched {
			ch.Title = ""
			ch.TitleFormula = ""
			ch.TitleRichText = nil
			changed = true
		}
	}
	if !dataApplied && el.Name != "" {
		if rawVal, found := scope.lookup(el.Name); found {
			finalVal, resolved := pptxTplEvalAny(slideIdx, el.Name, el.Name, "", rawVal, true, cfg)
			if resolved {
				if cd, ok := pptxTplExtractChartData(finalVal); ok {
					pptxTplApplyChartData(ch, cd, false)
					el.RawGraphicXML = nil
					changed = true
					dataApplied = true
				}
			}
		}
	}
	if !dataApplied && !titleHandled {
		if len(ch.TitleRichText) > 0 {
			if newRuns, plain, mod := pptxTplReplaceChartRichRuns(ch.TitleRichText, slideIdx, el.Name, scope, cfg); mod {
				ch.TitleRichText = newRuns
				ch.Title = plain
				ch.TitleFormula = ""
				changed = true
			}
		} else if ch.Title != "" {
			if rep, mod := pptxTplReplacePlainText(ch.Title, slideIdx, el.Name, scope, cfg, false); mod {
				ch.Title = rep
				ch.TitleFormula = ""
				changed = true
			}
		}
	}
	repAxis := func(ax *ChartAxis) {
		if ax == nil {
			return
		}
		if len(ax.TitleRichText) > 0 {
			if newRuns, plain, mod := pptxTplReplaceChartRichRuns(ax.TitleRichText, slideIdx, el.Name, scope, cfg); mod {
				ax.TitleRichText = newRuns
				ax.Title = plain
				ax.TitleFormula = ""
				changed = true
			}
		} else if ax.Title != "" {
			if rep, mod := pptxTplReplacePlainText(ax.Title, slideIdx, el.Name, scope, cfg, false); mod {
				ax.Title = rep
				ax.TitleFormula = ""
				changed = true
			}
		}
	}
	repAxis(&ch.CategoryAxis)
	repAxis(&ch.ValueAxis)
	repAxis(ch.SecondaryCategoryAxis)
	repAxis(ch.SecondaryValueAxis)
	repAxis(ch.DepthAxis)
	if !dataApplied {
		for i := range ch.Series {
			if ch.Series[i].Name != "" {
				if rep, mod := pptxTplReplacePlainText(ch.Series[i].Name, slideIdx, el.Name, scope, cfg, false); mod {
					ch.Series[i].Name = rep
					ch.Series[i].NameFormula = ""
					changed = true
				}
			}
			for ci := range ch.Series[i].Categories {
				if rep, mod := pptxTplReplacePlainText(ch.Series[i].Categories[ci], slideIdx, el.Name, scope, cfg, false); mod {
					ch.Series[i].Categories[ci] = rep
					ch.Series[i].CategoryFormula = ""
					changed = true
				}
			}
			for li := range ch.Series[i].CategoryLevels {
				for ci := range ch.Series[i].CategoryLevels[li] {
					if rep, mod := pptxTplReplacePlainText(ch.Series[i].CategoryLevels[li][ci], slideIdx, el.Name, scope, cfg, false); mod {
						ch.Series[i].CategoryLevels[li][ci] = rep
						ch.Series[i].CategoryFormula = ""
						changed = true
					}
				}
			}
		}
	}
	if changed {
		pptxTplInvalidateChartCache(ch)
		el.RawGraphicXML = nil
	}
	return changed
}

// pptxTplCellPlainText 提取表格单个单元格纯文本内容
// 入参: cell 表格单元格
// 返回: string 单元格纯文本
func pptxTplCellPlainText(cell SlideTableCell) string {
	if len(cell.Paragraphs) > 0 {
		return pptxParagraphsPlainText(cell.Paragraphs)
	}
	return cell.Text
}

// pptxTplRowTokens 扫描表格单行所有非合并单元格的占位符词元
// 入参: row 表格行单元格切片, cfg 模板配置
// 返回: []pptxTplToken 该行全部占位符词元
func pptxTplRowTokens(row []SlideTableCell, cfg pptxTplConfig) []pptxTplToken {
	var out []pptxTplToken
	for _, cell := range row {
		if cell.Merged {
			continue
		}
		if len(cell.Paragraphs) > 0 {
			for _, p := range cell.Paragraphs {
				var sb strings.Builder
				for _, r := range p.Runs {
					sb.WriteString(r.Text)
				}
				out = append(out, pptxTplScanTokens(sb.String(), cfg.open, cfg.close)...)
			}
		} else if cell.Text != "" {
			out = append(out, pptxTplScanTokens(cell.Text, cfg.open, cfg.close)...)
		}
	}
	return out
}

// pptxTplRowOnlySectionMarkers 判断表格行去掉区块起止标记后是否全为空白且至少含一个区块标记
// 入参: row 表格行单元格切片, cfg 模板配置
// 返回: bool 是否仅包含区块控制标记
func pptxTplRowOnlySectionMarkers(row []SlideTableCell, cfg pptxTplConfig) bool {
	hasMarker := false
	for _, cell := range row {
		if cell.Merged {
			continue
		}
		txt := pptxTplCellPlainText(cell)
		if strings.TrimSpace(txt) == "" {
			continue
		}
		toks := pptxTplScanTokens(txt, cfg.open, cfg.close)
		if len(toks) == 0 {
			return false
		}
		rem := txt
		for i := len(toks) - 1; i >= 0; i-- {
			if toks[i].kind != pptxTplTokSectionOpen && toks[i].kind != pptxTplTokSectionClose {
				return false
			}
			hasMarker = true
			rem = rem[:toks[i].start] + rem[toks[i].end:]
		}
		if strings.TrimSpace(rem) != "" {
			return false
		}
	}
	return hasMarker
}

// pptxTplReplaceTableCell 对表格单个单元格执行跨Run占位符替换并同步纯文本缓存
// 入参: cell 目标单元格指针, slideIdx 幻灯片0基索引, elemName 元素名称, scope 数据作用域, cfg 模板配置, stripSection 是否移除区块起止标记
// 返回: bool 是否发生变化
func pptxTplReplaceTableCell(cell *SlideTableCell, slideIdx int, elemName string, scope *pptxTplScope, cfg pptxTplConfig, stripSection bool) bool {
	if cell == nil || cell.Merged {
		return false
	}
	if len(cell.Paragraphs) > 0 {
		if pptxTplReplaceParagraphs(cell.Paragraphs, slideIdx, elemName, scope, cfg, stripSection) {
			cell.Text = pptxParagraphsPlainText(cell.Paragraphs)
			return true
		}
		return false
	}
	if cell.Text != "" {
		if rep, mod := pptxTplReplacePlainText(cell.Text, slideIdx, elemName, scope, cfg, stripSection); mod {
			cell.Text = rep
			return true
		}
	}
	return false
}

// pptxTplSetCellScalarText 按模板单元格原有排版样式写入标量文本
// 入参: cell 目标单元格指针, text 新文本内容
func pptxTplSetCellScalarText(cell *SlideTableCell, text string) {
	if cell == nil || cell.Merged {
		return
	}
	norm := strings.ReplaceAll(strings.ReplaceAll(text, "\r\n", "\n"), "\r", "\n")
	if len(cell.Paragraphs) > 0 {
		pptxTplSetParagraphsScalarText(&cell.Paragraphs, norm, 14)
		cell.Text = pptxParagraphsPlainText(cell.Paragraphs)
		return
	}
	cell.Text = norm
}

// pptxTplDetectTableBlocks 识别表格中的显式{{#key}}...{{/key}}与隐式{{key.col}}动态循环行块
// 入参: rows 表格行矩阵, scope 当前数据作用域, cfg 模板配置
// 返回: []pptxTplRowBlock 按行序排列且互不重叠的循环块列表
func pptxTplDetectTableBlocks(rows [][]SlideTableCell, scope *pptxTplScope, cfg pptxTplConfig) []pptxTplRowBlock {
	var blocks []pptxTplRowBlock
	n := len(rows)
	r := 0
	for r < n {
		toks := pptxTplRowTokens(rows[r], cfg)
		openKey := ""
		sameRowClose := false
		for _, tok := range toks {
			if tok.kind == pptxTplTokSectionOpen && openKey == "" {
				openKey = tok.name
			} else if tok.kind == pptxTplTokSectionClose && openKey != "" && tok.name == openKey {
				sameRowClose = true
				break
			}
		}
		if openKey != "" {
			endRow := -1
			if sameRowClose {
				endRow = r
			} else {
				for rr := r + 1; rr < n; rr++ {
					for _, tok := range pptxTplRowTokens(rows[rr], cfg) {
						if tok.kind == pptxTplTokSectionClose && tok.name == openKey {
							endRow = rr
							break
						}
					}
					if endRow >= 0 {
						break
					}
				}
			}
			if endRow >= r {
				cFrom, cTo := r, endRow
				if cTo > cFrom && pptxTplRowOnlySectionMarkers(rows[cFrom], cfg) {
					cFrom++
				}
				if cTo > cFrom && pptxTplRowOnlySectionMarkers(rows[cTo], cfg) {
					cTo--
				}
				blocks = append(blocks, pptxTplRowBlock{
					startRow:    r,
					endRow:      endRow,
					contentFrom: cFrom,
					contentTo:   cTo,
					arrayKey:    openKey,
					explicit:    true,
				})
				r = endRow + 1
				continue
			}
		}
		implicitKey := ""
		for _, tok := range toks {
			if tok.kind != pptxTplTokField {
				continue
			}
			dot := strings.IndexByte(tok.name, '.')
			if dot <= 0 {
				continue
			}
			prefix := tok.name[:dot]
			if rawVal, found := scope.lookup(prefix); found {
				if _, isSlice := pptxTplExtractSlice(rawVal); isSlice {
					implicitKey = prefix
					break
				}
			}
		}
		if implicitKey != "" {
			blocks = append(blocks, pptxTplRowBlock{
				startRow:    r,
				endRow:      r,
				contentFrom: r,
				contentTo:   r,
				arrayKey:    implicitKey,
				explicit:    false,
			})
		}
		r++
	}
	return blocks
}

// pptxTplLookupMapCaseInsensitive 在映射中按精确键或大小写无关键查找字段值
// 入参: m 字段映射, key 目标列名
// 返回: any 查找到的值, bool 是否命中
func pptxTplLookupMapCaseInsensitive(m map[string]any, key string) (any, bool) {
	if v, ok := m[key]; ok {
		return v, true
	}
	low := strings.ToLower(strings.TrimSpace(key))
	for k, v := range m {
		if strings.ToLower(strings.TrimSpace(k)) == low {
			return v, true
		}
	}
	return nil, false
}

// pptxTplFillTableElement 对原生表格执行动态循环行扩充、按Name数组绑定与单元格占位符替换并同步行高和外框高度
// 入参: el 表格元素指针, slideIdx 幻灯片0基索引, scope 数据作用域, cfg 模板配置
// 返回: bool 是否发生修改
func pptxTplFillTableElement(el *SlideElement, slideIdx int, scope *pptxTplScope, cfg pptxTplConfig) bool {
	if el == nil || el.Table == nil || len(el.Table.Rows) == 0 {
		return false
	}
	tbl := el.Table
	origRowCount := len(tbl.Rows)
	origHeights := make([]float64, origRowCount)
	fallbackH := 24.0
	if origRowCount > 0 && el.Bounds.Height() > 0 {
		fallbackH = math.Max(el.Bounds.Height()/float64(origRowCount), 12.0)
	}
	for r := 0; r < origRowCount; r++ {
		if r < len(tbl.RowHeights) && pptxIsFinite(tbl.RowHeights[r]) && tbl.RowHeights[r] > 0 {
			origHeights[r] = tbl.RowHeights[r]
		} else {
			origHeights[r] = fallbackH
		}
	}
	blocks := pptxTplDetectTableBlocks(tbl.Rows, scope, cfg)
	changed := false
	if len(blocks) > 0 {
		blockByStart := make(map[int]pptxTplRowBlock, len(blocks))
		for _, blk := range blocks {
			blockByStart[blk.startRow] = blk
		}
		var newRows [][]SlideTableCell
		var newHeights []float64
		for r := 0; r < origRowCount; {
			blk, isBlk := blockByStart[r]
			if !isBlk {
				rowCopy := pptxTplCloneTableRow(tbl.Rows[r])
				for c := range rowCopy {
					if pptxTplReplaceTableCell(&rowCopy[c], slideIdx, el.Name, scope, cfg, false) {
						changed = true
					}
				}
				newRows = append(newRows, rowCopy)
				newHeights = append(newHeights, origHeights[r])
				r++
				continue
			}
			rawVal, found := scope.lookup(blk.arrayKey)
			items, isSlice := pptxTplExtractSlice(rawVal)
			if !found && cfg.keepUnmatched {
				for rr := blk.startRow; rr <= blk.endRow; rr++ {
					newRows = append(newRows, pptxTplCloneTableRow(tbl.Rows[rr]))
					newHeights = append(newHeights, origHeights[rr])
				}
				r = blk.endRow + 1
				continue
			}
			changed = true
			if isSlice && len(items) > 0 {
				for idx, item := range items {
					rowScope := &pptxTplScope{
						parent:   scope,
						rowMap:   pptxTplItemToRowMap(item, blk.arrayKey),
						arrayKey: blk.arrayKey,
						index:    idx,
						count:    len(items),
						inLoop:   true,
					}
					for rr := blk.contentFrom; rr <= blk.contentTo; rr++ {
						rowCopy := pptxTplCloneTableRow(tbl.Rows[rr])
						for c := range rowCopy {
							pptxTplReplaceTableCell(&rowCopy[c], slideIdx, el.Name, rowScope, cfg, true)
						}
						newRows = append(newRows, rowCopy)
						newHeights = append(newHeights, origHeights[rr])
					}
				}
			}
			r = blk.endRow + 1
		}
		tbl.Rows = newRows
		tbl.RowHeights = newHeights
		if len(newRows) != origRowCount {
			sumH := 0.0
			for _, h := range newHeights {
				sumH += h
			}
			el.Bounds.Max.Y = el.Bounds.Min.Y + sumH
		}
		return changed
	}
	if el.Name != "" {
		if rawVal, found := scope.lookup(el.Name); found {
			finalVal, resolved := pptxTplEvalAny(slideIdx, el.Name, el.Name, "", rawVal, true, cfg)
			if resolved {
				if items, isSlice := pptxTplExtractSlice(finalVal); isSlice {
					hasHeader := origRowCount >= 2
					tmplRowIdx := 0
					if hasHeader {
						tmplRowIdx = 1
					}
					tmplRow := tbl.Rows[tmplRowIdx]
					tmplH := origHeights[tmplRowIdx]
					tmplHasTokens := len(pptxTplRowTokens(tmplRow, cfg)) > 0
					var newRows [][]SlideTableCell
					var newHeights []float64
					var headerKeys []string
					if hasHeader {
						hdrRow := pptxTplCloneTableRow(tbl.Rows[0])
						headerKeys = make([]string, len(hdrRow))
						for c := range hdrRow {
							pptxTplReplaceTableCell(&hdrRow[c], slideIdx, el.Name, scope, cfg, false)
							headerKeys[c] = strings.TrimSpace(pptxTplCellPlainText(hdrRow[c]))
						}
						newRows = append(newRows, hdrRow)
						newHeights = append(newHeights, origHeights[0])
					}
					for idx, item := range items {
						rowCopy := pptxTplCloneTableRow(tmplRow)
						if tmplHasTokens {
							rowScope := &pptxTplScope{
								parent:   scope,
								rowMap:   pptxTplItemToRowMap(item, el.Name),
								arrayKey: el.Name,
								index:    idx,
								count:    len(items),
								inLoop:   true,
							}
							for c := range rowCopy {
								pptxTplReplaceTableCell(&rowCopy[c], slideIdx, el.Name, rowScope, cfg, true)
							}
						} else if seq, seqOK := pptxTplExtractSlice(item); seqOK {
							for c := range rowCopy {
								if rowCopy[c].Merged {
									continue
								}
								if c < len(seq) {
									pptxTplSetCellScalarText(&rowCopy[c], pptxTplFormatValue(seq[c]))
								} else {
									pptxTplSetCellScalarText(&rowCopy[c], "")
								}
							}
						} else {
							rm := pptxTplItemToRowMap(item, el.Name)
							var sortedKeys []string
							if !hasHeader {
								for k := range rm {
									if k != "." && k != "this" && k != el.Name {
										sortedKeys = append(sortedKeys, k)
									}
								}
								sort.Strings(sortedKeys)
							}
							for c := range rowCopy {
								if rowCopy[c].Merged {
									continue
								}
								var cv any
								var hit bool
								if hasHeader && c < len(headerKeys) && headerKeys[c] != "" {
									cv, hit = pptxTplLookupMapCaseInsensitive(rm, headerKeys[c])
								} else if !hasHeader && c < len(sortedKeys) {
									cv, hit = rm[sortedKeys[c]], true
								}
								if hit {
									pptxTplSetCellScalarText(&rowCopy[c], pptxTplFormatValue(cv))
								} else {
									pptxTplSetCellScalarText(&rowCopy[c], "")
								}
							}
						}
						newRows = append(newRows, rowCopy)
						newHeights = append(newHeights, tmplH)
					}
					tbl.Rows = newRows
					tbl.RowHeights = newHeights
					if len(newRows) != origRowCount {
						sumH := 0.0
						for _, h := range newHeights {
							sumH += h
						}
						el.Bounds.Max.Y = el.Bounds.Min.Y + sumH
					}
					return true
				}
			}
		}
	}
	for r := range tbl.Rows {
		for c := range tbl.Rows[r] {
			if pptxTplReplaceTableCell(&tbl.Rows[r][c], slideIdx, el.Name, scope, cfg, false) {
				changed = true
			}
		}
	}
	return changed
}

// pptxTplFillElement 递归填充单个幻灯片元素及其组合子树
// 入参: el 目标幻灯片元素指针, slideIdx 幻灯片0基索引, scope 数据作用域, cfg 模板配置
// 返回: bool 是否发生修改
func pptxTplFillElement(el *SlideElement, slideIdx int, scope *pptxTplScope, cfg pptxTplConfig) bool {
	if el == nil {
		return false
	}
	changed := false
	if len(el.Children) > 0 {
		for i := range el.Children {
			if pptxTplFillElement(&el.Children[i], slideIdx, scope, cfg) {
				changed = true
			}
		}
	}
	if el.Kind == "group" {
		return changed
	}
	if el.Kind == "image" {
		if pptxTplFillImageElement(el, slideIdx, scope, cfg) {
			changed = true
		}
		return changed
	}
	if el.Kind == "table" && el.Table != nil {
		if pptxTplFillTableElement(el, slideIdx, scope, cfg) {
			changed = true
		}
		return changed
	}
	if el.Kind == "chart" && el.Chart != nil {
		if pptxTplFillChartElement(el, slideIdx, scope, cfg) {
			changed = true
		}
		return changed
	}
	if imgTok, hasImgTok := pptxTplParagraphsFirstImageToken(el.Paragraphs, cfg); hasImgTok {
		rawVal, found := scope.lookup(imgTok.name)
		if !found {
			rawVal, found = scope.lookup("image:" + imgTok.name)
		}
		finalVal, resolved := pptxTplEvalAny(slideIdx, el.Name, imgTok.name, imgTok.raw, rawVal, found, cfg)
		if resolved {
			if img, ok := pptxTplExtractImage(finalVal); ok {
				pptxTplApplyImage(el, img, true)
				return true
			}
		}
		fallbackRep := ""
		fallbackMod := true
		if resolved {
			fallbackRep = pptxTplFormatValue(finalVal)
		} else if cfg.keepUnmatched {
			fallbackRep = imgTok.raw
			fallbackMod = false
		}
		if fallbackMod {
			for pi := range el.Paragraphs {
				var sb strings.Builder
				for _, r := range el.Paragraphs[pi].Runs {
					sb.WriteString(r.Text)
				}
				if strings.Contains(sb.String(), imgTok.raw) {
					repRuns, n := pptxReplaceParagraphRuns(el.Paragraphs[pi].Runs, []string{imgTok.raw}, map[string]string{imgTok.raw: fallbackRep})
					if n > 0 {
						el.Paragraphs[pi].Runs = repRuns
						changed = true
						break
					}
				}
			}
		}
		if pptxTplParagraphsHasTokens(el.Paragraphs, cfg) {
			if cfg.keepUnmatched && !fallbackMod {
				skipCfg := cfg
				skipCfg.onField = func(args *PresentationTemplateFieldArgs) {
					if args.RawPlaceholder == imgTok.raw {
						return
					}
					if cfg.onField != nil {
						cfg.onField(args)
					}
				}
				if pptxTplReplaceParagraphs(el.Paragraphs, slideIdx, el.Name, scope, skipCfg, false) {
					changed = true
				}
			} else if pptxTplReplaceParagraphs(el.Paragraphs, slideIdx, el.Name, scope, cfg, false) {
				changed = true
			}
		}
		return changed
	}
	if pptxTplParagraphsHasTokens(el.Paragraphs, cfg) {
		if pptxTplReplaceParagraphs(el.Paragraphs, slideIdx, el.Name, scope, cfg, false) {
			changed = true
		}
		return changed
	}
	if el.Name != "" && (el.Kind == "textbox" || el.Kind == "shape" || el.Kind == "") {
		if rawVal, found := scope.lookup(el.Name); found {
			finalVal, resolved := pptxTplEvalAny(slideIdx, el.Name, el.Name, "", rawVal, true, cfg)
			if resolved {
				if img, ok := pptxTplExtractImage(finalVal); ok {
					pptxTplApplyImage(el, img, true)
					return true
				}
				if pptxTplIsScalar(finalVal) {
					pptxTplSetParagraphsScalarText(&el.Paragraphs, pptxTplFormatValue(finalVal), pptxDefaultFontSizePt)
					return true
				}
			}
		}
	}
	return changed
}

// pptxTplFillComments 递归替换批注与回复中的模板占位符
// 入参: cmts 批注切片, slideIdx 幻灯片0基索引, scope 数据作用域, cfg 模板配置
// 返回: bool 是否发生修改
func pptxTplFillComments(cmts []SlideComment, slideIdx int, scope *pptxTplScope, cfg pptxTplConfig) bool {
	changed := false
	for i := range cmts {
		c := &cmts[i]
		if len(c.Paragraphs) > 0 {
			if pptxTplReplaceParagraphs(c.Paragraphs, slideIdx, "", scope, cfg, false) {
				c.Text = pptxParagraphsPlainText(c.Paragraphs)
				c.origTextSnap = c.Text
				c.origParasSnap = c.Text
				changed = true
			}
		} else if c.Text != "" {
			if rep, mod := pptxTplReplacePlainText(c.Text, slideIdx, "", scope, cfg, false); mod {
				c.Text = rep
				changed = true
			}
		}
		if len(c.Replies) > 0 && pptxTplFillComments(c.Replies, slideIdx, scope, cfg) {
			changed = true
		}
	}
	return changed
}

// pptxTplFillSlide 对单张幻灯片全部元素、备注与批注执行完整模板填充并清理过期保真缓存
// 入参: sl 目标幻灯片指针, slideIdx 幻灯片0基索引, scope 数据作用域, cfg 模板配置
// 返回: bool 是否发生任意修改
func pptxTplFillSlide(sl *Slide, slideIdx int, scope *pptxTplScope, cfg pptxTplConfig) bool {
	if sl == nil {
		return false
	}
	changed := false
	for _, el := range sl.Elements {
		if pptxTplFillElement(el, slideIdx, scope, cfg) {
			changed = true
		}
	}
	notesChanged := false
	var bodyNoteEl *SlideElement
	for _, nel := range sl.NotesElements {
		if nel == nil {
			continue
		}
		if strings.EqualFold(strings.TrimSpace(nel.Placeholder), "body") {
			if bodyNoteEl == nil {
				bodyNoteEl = nel
			}
			continue
		}
		if pptxTplFillElement(nel, slideIdx, scope, cfg) {
			notesChanged = true
		}
	}
	if len(sl.NotesParagraphs) > 0 {
		if pptxTplReplaceParagraphs(sl.NotesParagraphs, slideIdx, "", scope, cfg, false) {
			sl.Notes = pptxParagraphsPlainText(sl.NotesParagraphs)
			sl.notesSnap = sl.Notes
			pptxSyncNotesBodyElements(sl, sl.NotesParagraphs, false)
			notesChanged = true
		}
	} else if sl.Notes != "" {
		if rep, mod := pptxTplReplacePlainText(sl.Notes, slideIdx, "", scope, cfg, false); mod {
			sl.Notes = rep
			sl.notesSnap = rep
			lines := strings.Split(rep, "\n")
			syncParas := make([]SlideParagraph, len(lines))
			for i, line := range lines {
				if line != "" {
					syncParas[i] = SlideParagraph{Runs: []SlideRun{{Text: line}}}
				}
			}
			pptxSyncNotesBodyElements(sl, syncParas, false)
			notesChanged = true
		}
	} else if bodyNoteEl != nil {
		if pptxTplFillElement(bodyNoteEl, slideIdx, scope, cfg) {
			sl.NotesParagraphs = pptxCloneParagraphs(bodyNoteEl.Paragraphs)
			sl.Notes = pptxParagraphsPlainText(sl.NotesParagraphs)
			sl.notesSnap = sl.Notes
			notesChanged = true
		}
	}
	if notesChanged {
		sl.notesRawXML = nil
		sl.notesRawRels = nil
		sl.notesRawParts = nil
		sl.notesPartPath = ""
		if sl.hasNotesCustomSnap {
			sl.notesElemsSnap, sl.notesBgSnap = pptxNotesCustomSnapshot(sl.NotesElements, sl.NotesBackground)
		}
		changed = true
	}
	if len(sl.Comments) > 0 && pptxTplFillComments(sl.Comments, slideIdx, scope, cfg) {
		changed = true
	}
	if changed {
		sl.srcPartPath = ""
		sl.hasOrigSnap = false
		sl.origSnap = [32]byte{}
	}
	return changed
}

// pptxTplFillMastersAndLayouts 对演示文稿母版、版式、备注母版与讲义母版中的占位符执行填充并清除过期原始XML
// 入参: p 目标演示文稿指针, scope 数据作用域, cfg 模板配置
func pptxTplFillMastersAndLayouts(p *Presentation, scope *pptxTplScope, cfg pptxTplConfig) {
	if p == nil {
		return
	}
	fillSlice := func(elems []SlideElement, phs []*SlideElement) bool {
		mod := false
		for i := range elems {
			if pptxTplFillElement(&elems[i], -1, scope, cfg) {
				mod = true
			}
		}
		for _, ph := range phs {
			if pptxTplFillElement(ph, -1, scope, cfg) {
				mod = true
			}
		}
		return mod
	}
	for _, m := range p.Masters {
		if m == nil {
			continue
		}
		if fillSlice(m.Elements, m.Placeholders) {
			m.rawXML = nil
		}
		for _, ly := range m.Layouts {
			if ly != nil && fillSlice(ly.Elements, ly.Placeholders) {
				ly.rawXML = nil
			}
		}
	}
	if p.NotesMaster != nil && fillSlice(p.NotesMaster.Elements, p.NotesMaster.Placeholders) {
		p.NotesMaster.rawXML = nil
	}
	if p.HandoutMaster != nil && fillSlice(p.HandoutMaster.Elements, p.HandoutMaster.Placeholders) {
		p.HandoutMaster.rawXML = nil
	}
}

// pptxTplCollectFieldsFromText 从单段文本中去重保序提取全部模板字段名
// 入参: text 待扫描文本, cfg 模板配置, seen 已收录字段集合, out 结果切片指针
func pptxTplCollectFieldsFromText(text string, cfg pptxTplConfig, seen map[string]bool, out *[]string) {
	for _, tok := range pptxTplScanTokens(text, cfg.open, cfg.close) {
		if tok.kind == pptxTplTokSectionClose || tok.name == "" || pptxTplIsBuiltinLoopVar(tok.name) {
			continue
		}
		if !seen[tok.name] {
			seen[tok.name] = true
			*out = append(*out, tok.name)
		}
	}
}

// pptxTplCollectFieldsFromParagraphs 从段落切片中跨Run去重保序提取模板字段名
// 入参: paras 段落切片, cfg 模板配置, seen 已收录字段集合, out 结果切片指针
func pptxTplCollectFieldsFromParagraphs(paras []SlideParagraph, cfg pptxTplConfig, seen map[string]bool, out *[]string) {
	for i := range paras {
		var sb strings.Builder
		for _, r := range paras[i].Runs {
			sb.WriteString(r.Text)
		}
		pptxTplCollectFieldsFromText(sb.String(), cfg, seen, out)
	}
}

// pptxTplCollectFieldsFromElement 递归提取幻灯片元素中的全部模板字段名
// 入参: el 幻灯片元素指针, cfg 模板配置, seen 已收录字段集合, out 结果切片指针
func pptxTplCollectFieldsFromElement(el *SlideElement, cfg pptxTplConfig, seen map[string]bool, out *[]string) {
	if el == nil {
		return
	}
	if el.Kind == "image" {
		pptxTplCollectFieldsFromText(el.Alt, cfg, seen, out)
		pptxTplCollectFieldsFromText(el.Name, cfg, seen, out)
	}
	if len(el.Paragraphs) > 0 {
		pptxTplCollectFieldsFromParagraphs(el.Paragraphs, cfg, seen, out)
	}
	if el.Table != nil {
		for r := range el.Table.Rows {
			for c := range el.Table.Rows[r] {
				cell := &el.Table.Rows[r][c]
				if cell.Merged {
					continue
				}
				if len(cell.Paragraphs) > 0 {
					pptxTplCollectFieldsFromParagraphs(cell.Paragraphs, cfg, seen, out)
				} else if cell.Text != "" {
					pptxTplCollectFieldsFromText(cell.Text, cfg, seen, out)
				}
			}
		}
	}
	if el.Chart != nil {
		ch := el.Chart
		if len(ch.TitleRichText) > 0 {
			var sb strings.Builder
			for _, r := range ch.TitleRichText {
				sb.WriteString(r.Text)
			}
			pptxTplCollectFieldsFromText(sb.String(), cfg, seen, out)
		} else {
			pptxTplCollectFieldsFromText(ch.Title, cfg, seen, out)
		}
		collectAxis := func(ax *ChartAxis) {
			if ax == nil {
				return
			}
			if len(ax.TitleRichText) > 0 {
				var sb strings.Builder
				for _, r := range ax.TitleRichText {
					sb.WriteString(r.Text)
				}
				pptxTplCollectFieldsFromText(sb.String(), cfg, seen, out)
			} else {
				pptxTplCollectFieldsFromText(ax.Title, cfg, seen, out)
			}
		}
		collectAxis(&ch.CategoryAxis)
		collectAxis(&ch.ValueAxis)
		collectAxis(ch.SecondaryCategoryAxis)
		collectAxis(ch.SecondaryValueAxis)
		collectAxis(ch.DepthAxis)
		for _, ser := range ch.Series {
			pptxTplCollectFieldsFromText(ser.Name, cfg, seen, out)
			for _, cat := range ser.Categories {
				pptxTplCollectFieldsFromText(cat, cfg, seen, out)
			}
			for _, lv := range ser.CategoryLevels {
				for _, cat := range lv {
					pptxTplCollectFieldsFromText(cat, cfg, seen, out)
				}
			}
		}
	}
	for i := range el.Children {
		pptxTplCollectFieldsFromElement(&el.Children[i], cfg, seen, out)
	}
}

// pptxTplCollectFieldsFromComments 递归提取批注及回复中的模板字段名
// 入参: cmts 批注切片, cfg 模板配置, seen 已收录字段集合, out 结果切片指针
func pptxTplCollectFieldsFromComments(cmts []SlideComment, cfg pptxTplConfig, seen map[string]bool, out *[]string) {
	for i := range cmts {
		if len(cmts[i].Paragraphs) > 0 {
			pptxTplCollectFieldsFromParagraphs(cmts[i].Paragraphs, cfg, seen, out)
		} else {
			pptxTplCollectFieldsFromText(cmts[i].Text, cfg, seen, out)
		}
		if len(cmts[i].Replies) > 0 {
			pptxTplCollectFieldsFromComments(cmts[i].Replies, cfg, seen, out)
		}
	}
}

// pptxTplClonePresShell 克隆演示文稿除幻灯片外的全部母版、版式、主题、字体与表样式壳结构并返回版式指针映射
// 入参: src 源演示文稿指针
// 返回: *Presentation 0张幻灯片的演示文稿壳指针, map[*SlideLayout]*SlideLayout 源版式到目标版式指针映射
func pptxTplClonePresShell(src *Presentation) (*Presentation, map[*SlideLayout]*SlideLayout) {
	cp := &Presentation{
		Width:                               src.Width,
		Height:                              src.Height,
		SlideSizeType:                       src.SlideSizeType,
		NotesWidth:                          src.NotesWidth,
		NotesHeight:                         src.NotesHeight,
		FirstSlideNum:                       src.FirstSlideNum,
		HasFirstSlideNum:                    src.HasFirstSlideNum,
		ShowSpecialPlaceholdersOnTitleSlide: pptxCloneBoolPtr(src.ShowSpecialPlaceholdersOnTitleSlide),
		RTL:                                 src.RTL,
		StrictFirstAndLastChars:             pptxCloneBoolPtr(src.StrictFirstAndLastChars),
		Properties:                          cloneDocProperties(src.Properties),
		Theme:                               pptxCloneThemePublicPtr(src.Theme),
		ThemeVariants:                       pptxCloneThemeVariants(src.ThemeVariants),
		DefaultTextStyle:                    pptxCloneTextStylePtr(src.DefaultTextStyle),
		Protection:                          pptxCloneProtectionPtr(src.Protection),
		NotesMaster:                         pptxCloneNotesMasterPtr(src.NotesMaster),
		HandoutMaster:                       pptxCloneHandoutMasterPtr(src.HandoutMaster),
		PresentationProperties:              pptxClonePresPropsPtr(src.PresentationProperties),
		ViewProperties:                      pptxCloneViewPropsPtr(src.ViewProperties),
		TableStyles:                         pptxCloneTableStyles(src.TableStyles),
		DefaultTableStyleID:                 src.DefaultTableStyleID,
		stripThumbnails:                     src.stripThumbnails,
		personalInfoStripped:                src.personalInfoStripped,
		directFont:                          &pptxDirectFontState{},
		extLstXML:                           bytes.Clone(src.extLstXML),
		extRels:                             append([]opcRel(nil), src.extRels...),
		extParts:                            pptxCloneRawParts(src.extParts),
	}
	layoutMap := make(map[*SlideLayout]*SlideLayout)
	if len(src.Masters) > 0 {
		cp.Masters = make([]*SlideMaster, len(src.Masters))
		for i, m := range src.Masters {
			cm := pptxCloneSlideMasterPtr(m)
			if cm != nil {
				cm.owner = cp
				cm.partPath = ""
				cm.themePath = ""
				cm.rawXML = nil
				for li := range cm.Layouts {
					if cm.Layouts[li] != nil {
						cm.Layouts[li].partPath = ""
						cm.Layouts[li].themeOvrPath = ""
						cm.Layouts[li].rawXML = nil
					}
					if m != nil && li < len(m.Layouts) && m.Layouts[li] != nil && cm.Layouts[li] != nil {
						layoutMap[m.Layouts[li]] = cm.Layouts[li]
					}
				}
			}
			cp.Masters[i] = cm
		}
	}
	if cp.NotesMaster != nil {
		cp.NotesMaster.partPath = ""
		cp.NotesMaster.themePath = ""
		cp.NotesMaster.rawXML = nil
	}
	if cp.HandoutMaster != nil {
		cp.HandoutMaster.partPath = ""
		cp.HandoutMaster.themePath = ""
		cp.HandoutMaster.rawXML = nil
	}
	if len(src.EmbeddedFonts) > 0 {
		cp.EmbeddedFonts = make([]PresentationEmbeddedFont, len(src.EmbeddedFonts))
		for i, ef := range src.EmbeddedFonts {
			cp.EmbeddedFonts[i] = PresentationEmbeddedFont{
				Family: ef.Family,
				Style:  ef.Style,
				Data:   bytes.Clone(ef.Data),
				Subset: ef.Subset,
			}
		}
	}
	return cp, layoutMap
}

// pptxTplEnsureSlideShapeIDs 确保单张幻灯片及组合子树内所有ShapeID合法且无冲突，必要时重分配并同步引用
// 入参: sl 目标幻灯片指针
func pptxTplEnsureSlideShapeIDs(sl *Slide) {
	if sl == nil || len(sl.Elements) == 0 {
		return
	}
	maxID := uint32(1)
	var scanMax func(el *SlideElement)
	scanMax = func(el *SlideElement) {
		if el == nil {
			return
		}
		if el.ShapeID > maxID {
			maxID = el.ShapeID
		}
		for i := range el.Children {
			scanMax(&el.Children[i])
		}
	}
	for _, el := range sl.Elements {
		scanMax(el)
	}
	used := map[uint32]bool{1: true}
	nextID := maxID + 1
	if nextID < 2 {
		nextID = 2
	}
	allocID := func() uint32 {
		for used[nextID] || nextID < 2 {
			nextID++
			if nextID == 0 {
				nextID = 2
			}
		}
		id := nextID
		used[id] = true
		nextID++
		return id
	}
	remap := make(map[uint32]uint32)
	var assign func(el *SlideElement)
	assign = func(el *SlideElement) {
		if el == nil {
			return
		}
		if el.ShapeID < 2 || used[el.ShapeID] {
			oldID := el.ShapeID
			newID := allocID()
			el.ShapeID = newID
			if oldID >= 2 {
				if _, exists := remap[oldID]; !exists {
					remap[oldID] = newID
				}
			}
		} else {
			used[el.ShapeID] = true
		}
		for i := range el.Children {
			assign(&el.Children[i])
		}
	}
	for _, el := range sl.Elements {
		assign(el)
	}
	if len(remap) == 0 {
		return
	}
	var fixConn func(el *SlideElement)
	fixConn = func(el *SlideElement) {
		if el == nil {
			return
		}
		if nid, ok := remap[el.StartConnectionID]; ok {
			el.StartConnectionID = nid
		}
		if nid, ok := remap[el.EndConnectionID]; ok {
			el.EndConnectionID = nid
		}
		for i := range el.Children {
			fixConn(&el.Children[i])
		}
	}
	for _, el := range sl.Elements {
		fixConn(el)
	}
	for i := range sl.Animations {
		if nid, ok := remap[sl.Animations[i].TargetShapeID]; ok {
			sl.Animations[i].TargetShapeID = nid
		}
		if nid, ok := remap[sl.Animations[i].TriggerShapeID]; ok {
			sl.Animations[i].TriggerShapeID = nid
		}
	}
	for i := range sl.BuildList {
		if nid, ok := remap[sl.BuildList[i].ShapeID]; ok {
			sl.BuildList[i].ShapeID = nid
		}
	}
	var fixTiming func(n *SlideTimeNode)
	fixTiming = func(n *SlideTimeNode) {
		if n == nil {
			return
		}
		if nid, ok := remap[n.TargetShapeID]; ok {
			n.TargetShapeID = nid
		}
		for i := range n.StartConds {
			if nid, ok := remap[n.StartConds[i].TargetShapeID]; ok {
				n.StartConds[i].TargetShapeID = nid
			}
		}
		for i := range n.EndConds {
			if nid, ok := remap[n.EndConds[i].TargetShapeID]; ok {
				n.EndConds[i].TargetShapeID = nid
			}
		}
		for _, ch := range n.Children {
			fixTiming(ch)
		}
	}
	fixTiming(sl.TimingRoot)
	var fixComments func(cmts []SlideComment)
	fixComments = func(cmts []SlideComment) {
		for i := range cmts {
			if nid, ok := remap[cmts[i].AnchorShapeID]; ok {
				cmts[i].AnchorShapeID = nid
			}
			if len(cmts[i].Replies) > 0 {
				fixComments(cmts[i].Replies)
			}
		}
	}
	fixComments(sl.Comments)
}

// pptxTplRemapBatchSlideJumps 将单条批量记录生成的幻灯片内部跳页链接重映射至目标偏移位置
// 入参: batchSlides 本条记录生成的幻灯片切片, srcSlides 原模板幻灯片切片, srcPresDir 源演示文稿目录前缀, baseSlideOffset 本条记录在结果中的起始0基页偏移
func pptxTplRemapBatchSlideJumps(batchSlides []*Slide, srcSlides []*Slide, srcPresDir string, baseSlideOffset int) {
	if len(batchSlides) == 0 {
		return
	}
	srcPartToLocalIdx := make(map[string]int, len(srcSlides))
	localIdx := 0
	for _, sl := range srcSlides {
		if sl == nil {
			continue
		}
		if sl.srcPartPath != "" {
			srcPartToLocalIdx[normalizeOPCPartName(cleanOPCPartPath(sl.srcPartPath))] = localIdx
		}
		if sl.jumpPartPath != "" {
			srcPartToLocalIdx[normalizeOPCPartName(cleanOPCPartPath(sl.jumpPartPath))] = localIdx
		}
		localIdx++
	}
	remap := func(uri string) (string, bool) {
		clean, style, isSlide := pptxNormalizeInternalSlideURI(uri)
		if !isSlide {
			return uri, true
		}
		idx := -1
		if norm := normalizeOPCPartName(clean); norm != "" {
			if foundIdx, ok := srcPartToLocalIdx[norm]; ok {
				idx = foundIdx
			}
		}
		if idx < 0 && style == "slides" {
			if foundIdx, ok := srcPartToLocalIdx[normalizeOPCPartName(srcPresDir+clean)]; ok {
				idx = foundIdx
			}
		}
		if idx < 0 {
			if n, ok := pptxParseSlideIndexFromURI(uri); ok && n >= 1 && n <= len(batchSlides) {
				idx = n - 1
			}
		}
		if idx < 0 {
			return uri, true
		}
		targetFile := "slide" + strconv.Itoa(baseSlideOffset+idx+1) + ".xml"
		switch style {
		case "../slides":
			return "../slides/" + targetFile, true
		case "./":
			return "./" + targetFile, true
		case "":
			return targetFile, true
		default:
			dir := path.Dir(clean)
			if dir != "" && dir != "." {
				return dir + "/" + targetFile, true
			}
			return targetFile, true
		}
	}
	for _, sl := range batchSlides {
		pptxRewriteSlideJumps(sl, remap)
	}
}

// lookup 沿当前作用域链与循环内置变量解析字段路径值
// 入参: fieldPath 字段路径表达式
// 返回: any 查找到的值, bool 是否命中
func (sc *pptxTplScope) lookup(fieldPath string) (any, bool) {
	if sc == nil || fieldPath == "" {
		return nil, false
	}
	if sc.inLoop {
		switch fieldPath {
		case "$index":
			return sc.index, true
		case "$number":
			return sc.index + 1, true
		case "$count":
			return sc.count, true
		}
		if sc.arrayKey != "" && strings.HasPrefix(fieldPath, sc.arrayKey+".") {
			subPath := fieldPath[len(sc.arrayKey)+1:]
			if v, ok := pptxTplLookupInValue(sc.rowMap, subPath); ok {
				return v, true
			}
		}
		if v, ok := pptxTplLookupInValue(sc.rowMap, fieldPath); ok {
			return v, true
		}
	}
	if sc.data != nil {
		if v, ok := pptxTplLookupInValue(sc.data, fieldPath); ok {
			return v, true
		}
	}
	if sc.parent != nil {
		return sc.parent.lookup(fieldPath)
	}
	return nil, false
}

// TemplateFields 去重保序提取全演示文稿模板占位符字段名（自动去除#与image:前缀并忽略内置循环变量）
// 入参: opts 可选模板配置项（多次传入时取最后一项）
// 返回: []string 去重保序的字段名切片
func (p *Presentation) TemplateFields(opts ...PresentationTemplateOptions) []string {
	if p == nil {
		return nil
	}
	cfg := pptxTplResolveConfig(opts)
	seen := make(map[string]bool)
	var out []string
	for _, sl := range p.Slides {
		if sl == nil {
			continue
		}
		for _, el := range sl.Elements {
			pptxTplCollectFieldsFromElement(el, cfg, seen, &out)
		}
		var bodyNoteEl *SlideElement
		for _, nel := range sl.NotesElements {
			if nel == nil {
				continue
			}
			if strings.EqualFold(strings.TrimSpace(nel.Placeholder), "body") {
				if bodyNoteEl == nil {
					bodyNoteEl = nel
				}
				continue
			}
			pptxTplCollectFieldsFromElement(nel, cfg, seen, &out)
		}
		if len(sl.NotesParagraphs) > 0 {
			pptxTplCollectFieldsFromParagraphs(sl.NotesParagraphs, cfg, seen, &out)
		} else if sl.Notes != "" {
			pptxTplCollectFieldsFromText(sl.Notes, cfg, seen, &out)
		} else if bodyNoteEl != nil {
			pptxTplCollectFieldsFromElement(bodyNoteEl, cfg, seen, &out)
		}
		if len(sl.Comments) > 0 {
			pptxTplCollectFieldsFromComments(sl.Comments, cfg, seen, &out)
		}
	}
	collectElems := func(elems []SlideElement, phs []*SlideElement) {
		for i := range elems {
			pptxTplCollectFieldsFromElement(&elems[i], cfg, seen, &out)
		}
		for _, ph := range phs {
			pptxTplCollectFieldsFromElement(ph, cfg, seen, &out)
		}
	}
	for _, m := range p.Masters {
		if m == nil {
			continue
		}
		collectElems(m.Elements, m.Placeholders)
		for _, ly := range m.Layouts {
			if ly != nil {
				collectElems(ly.Elements, ly.Placeholders)
			}
		}
	}
	if p.NotesMaster != nil {
		collectElems(p.NotesMaster.Elements, p.NotesMaster.Placeholders)
	}
	if p.HandoutMaster != nil {
		collectElems(p.HandoutMaster.Elements, p.HandoutMaster.Placeholders)
	}
	return out
}

// FillTemplate 深克隆当前模板演示文稿并使用给定数据填充占位符、表格行、图表与图片，不修改原模板
// 入参: data 模板数据映射表, opts 可选模板配置项（多次传入时取最后一项）
// 返回: *Presentation 填充后的独立演示文稿指针, error 参数或执行错误
func (p *Presentation) FillTemplate(data map[string]any, opts ...PresentationTemplateOptions) (*Presentation, error) {
	return p.FillTemplateContext(context.Background(), data, opts...)
}

// FillTemplateContext 携带取消上下文深克隆当前模板演示文稿并执行数据填充，不修改原模板
// 入参: ctx 取消上下文，nil采用Background, data 模板数据映射表, opts 可选模板配置项（多次传入时取最后一项）
// 返回: *Presentation 填充后的独立演示文稿指针, error 参数或上下文取消错误
func (p *Presentation) FillTemplateContext(ctx context.Context, data map[string]any, opts ...PresentationTemplateOptions) (*Presentation, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	cfg := pptxTplResolveConfig(opts)
	out := p.Clone()
	scope := &pptxTplScope{data: data}
	for i, sl := range out.Slides {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		pptxTplFillSlide(sl, i, scope, cfg)
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	pptxTplFillMastersAndLayouts(out, scope, cfg)
	return out, nil
}

// FillTemplateBatch 按数据记录切片批量克隆并填充当前模板演示文稿，将全部生成幻灯片有序合入新演示文稿且复用母版版式与主题，母版与版式占位符按首条记录填充，空记录切片返回0张幻灯片演示文稿
// 入参: records 数据记录切片, opts 可选模板配置项（多次传入时取最后一项）
// 返回: *Presentation 批量合并后的独立演示文稿指针, error 参数或执行错误
func (p *Presentation) FillTemplateBatch(records []map[string]any, opts ...PresentationTemplateOptions) (*Presentation, error) {
	return p.FillTemplateBatchContext(context.Background(), records, opts...)
}

// FillTemplateBatchContext 携带取消上下文按数据记录切片批量生成并合并演示文稿，不修改原模板，母版与版式占位符按首条记录填充；空记录切片返回仅保留母版版式与主题的0张幻灯片演示文稿
// 入参: ctx 取消上下文，nil采用Background, records 数据记录切片, opts 可选模板配置项（多次传入时取最后一项）
// 返回: *Presentation 批量合并后的独立演示文稿指针, error 参数或上下文取消错误
func (p *Presentation) FillTemplateBatchContext(ctx context.Context, records []map[string]any, opts ...PresentationTemplateOptions) (*Presentation, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	cfg := pptxTplResolveConfig(opts)
	out, layoutMap := pptxTplClonePresShell(p)
	if len(records) == 0 {
		return out, nil
	}
	srcPresDir := pptxPartDirPrefix(cleanOPCPartPath(p.srcPresPath))
	if srcPresDir == "" {
		srcPresDir = "ppt/"
	}
	out.Slides = make([]*Slide, 0, len(records)*len(p.Slides))
	pptxTplFillMastersAndLayouts(out, &pptxTplScope{data: records[0]}, cfg)
	for _, rec := range records {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		scope := &pptxTplScope{data: rec}
		baseOffset := len(out.Slides)
		batchSlides := make([]*Slide, 0, len(p.Slides))
		for _, srcSlide := range p.Slides {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
			if srcSlide == nil {
				continue
			}
			sl := pptxCloneSlidePtr(srcSlide)
			pptxClearSlideSrcBindings(sl)
			sl.owner = out
			if srcSlide.layoutRef != nil {
				if mapped, ok := layoutMap[srcSlide.layoutRef]; ok {
					sl.layoutRef = mapped
				} else {
					sl.layoutRef = nil
				}
			}
			if sl.layoutRef == nil && sl.LayoutName != "" {
				sl.layoutRef = out.FindLayout(sl.LayoutName)
			}
			slideIdx := len(out.Slides)
			pptxTplFillSlide(sl, slideIdx, scope, cfg)
			pptxTplEnsureSlideShapeIDs(sl)
			pptxReassignSlideCommentGUIDs(out, sl)
			out.Slides = append(out.Slides, sl)
			batchSlides = append(batchSlides, sl)
		}
		pptxTplRemapBatchSlideJumps(batchSlides, p.Slides, srcPresDir, baseOffset)
	}
	return out, nil
}
