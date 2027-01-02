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

package ooxgo

import (
	"context"
	"fmt"
	"math"
	"reflect"
	"sort"
	"strconv"
	"strings"
	"time"
)

// Excel原生模板引擎默认定界符与占位符词元种类常量
const (
	xlsxTplDefaultOpenDelim  = "{{"
	xlsxTplDefaultCloseDelim = "}}"
	xlsxTplTokenScalar       = xlsxTplTokenKind(iota)
	xlsxTplTokenBlockStart
	xlsxTplTokenBlockEnd
)

// WorkbookTemplateFieldArgs 封装Excel原生模板填充单字段拦截回调的上下文与覆盖值（工作表名、页眉页脚、表格列名/汇总标签、图表与矢量形状场景下Row与Col均为-1）
type WorkbookTemplateFieldArgs struct {
	SheetName      string
	Row            int
	Col            int
	FieldName      string
	RawPlaceholder string
	Value          any
	Found          bool
	Handled        bool
	Override       any
}

// WorkbookTemplateFieldFunc 定义Excel原生模板填充过程中拦截并定制单字段解析结果的回调函数类型
type WorkbookTemplateFieldFunc func(args *WorkbookTemplateFieldArgs)

// WorkbookTemplateOptions 配置Excel原生模板解析与填充的定界符、未匹配策略、公式重算控制、求值选项与字段回调（SkipEvaluateFormulas为true时同时跳过公式重算与图表缓存刷新并置CalcProperties.FullCalcOnLoad为true）
type WorkbookTemplateOptions struct {
	OpenDelim            string
	CloseDelim           string
	KeepUnmatched        bool
	SkipEvaluateFormulas bool
	EvalOptions          []EvalOption
	OnField              WorkbookTemplateFieldFunc
}

// xlsxTplTokenKind 表示模板占位符词元的语义种类
type xlsxTplTokenKind uint8

// xlsxTplToken 表示在文本中扫描到的单个占位符词元位置与解析语义
type xlsxTplToken struct {
	start int
	end   int
	raw   string
	expr  string
	name  string
	kind  xlsxTplTokenKind
}

// xlsxTplSpanRepl 表示文本或富文本中的单个字节区间替换指令
type xlsxTplSpanRepl struct {
	start   int
	end     int
	newText string
}

// xlsxTplScope 表示模板填充期间的词法作用域链与循环上下文
type xlsxTplScope struct {
	parent    *xlsxTplScope
	data      any
	loopName  string
	hasLoop   bool
	loopIndex int
	loopCount int
}

// xlsxTplRegion 表示在工作表中检测到的单个显式或隐式动态重复行区域
type xlsxTplRegion struct {
	explicit  bool
	name      string
	openRow   int
	openCol   int
	openRaw   string
	closeRow  int
	closeCol  int
	closeRaw  string
	origStart int
	origEnd   int
}

// xlsxTplRowSnap 保存模板主体单行的单元格、行属性与相对偏移快照
type xlsxTplRowSnap struct {
	relRow       int
	cells        map[int]Cell
	height       float64
	hasHeight    bool
	customHeight bool
	autoHeight   bool
	hidden       bool
	hasHidden    bool
	filterHidden bool
	explicitHid  bool
	collapsed    bool
	outline      int
	hasOutline   bool
	style        *CellStyle
}

// xlsxTplFilledRange 表示工作表中已完成循环展开填充的零基闭区间行范围
type xlsxTplFilledRange struct {
	startRow int
	endRow   int
}

// xlsxTplResolveOptions 规范化Excel模板填充选项（多次传入取末项）并补全默认定界符
// 入参: opts 可选配置切片
// 返回: WorkbookTemplateOptions 补全默认值后的模板配置
func xlsxTplResolveOptions(opts []WorkbookTemplateOptions) WorkbookTemplateOptions {
	var opt WorkbookTemplateOptions
	if len(opts) > 0 {
		opt = opts[len(opts)-1]
	}
	if opt.OpenDelim == "" {
		opt.OpenDelim = xlsxTplDefaultOpenDelim
	}
	if opt.CloseDelim == "" {
		opt.CloseDelim = xlsxTplDefaultCloseDelim
	}
	return opt
}

// xlsxTplIsBuiltinVar 判断表达式是否为循环内置变量名
// 入参: expr 去除首尾空白后的占位符表达式
// 返回: bool 是否为内置循环变量
func xlsxTplIsBuiltinVar(expr string) bool {
	return expr == "$index" || expr == "$number" || expr == "$count"
}

// xlsxTplScanTokens 线性扫描字符串中的全部有效占位符词元
// 入参: text 待扫描源文本, openDelim 起始定界符, closeDelim 结束定界符
// 返回: []xlsxTplToken 按字节位置升序排列的占位符词元切片
func xlsxTplScanTokens(text, openDelim, closeDelim string) []xlsxTplToken {
	if text == "" || openDelim == "" || closeDelim == "" || !strings.Contains(text, openDelim) {
		return nil
	}
	var tokens []xlsxTplToken
	n := len(text)
	openLen := len(openDelim)
	closeLen := len(closeDelim)
	pos := 0
	for pos < n {
		relOpen := strings.Index(text[pos:], openDelim)
		if relOpen < 0 {
			break
		}
		start := pos + relOpen
		searchStart := start + openLen
		relClose := strings.Index(text[searchStart:], closeDelim)
		if relClose < 0 {
			break
		}
		closePos := searchStart + relClose
		if openDelim != closeDelim {
			if innerOpen := strings.LastIndex(text[searchStart:closePos], openDelim); innerOpen >= 0 {
				start = searchStart + innerOpen
				searchStart = start + openLen
			}
		}
		end := closePos + closeLen
		expr := strings.TrimSpace(text[searchStart:closePos])
		if expr == "" {
			pos = end
			continue
		}
		tok := xlsxTplToken{
			start: start,
			end:   end,
			raw:   text[start:end],
			expr:  expr,
			name:  expr,
			kind:  xlsxTplTokenScalar,
		}
		if strings.HasPrefix(expr, "#") {
			name := strings.TrimSpace(expr[1:])
			if name != "" {
				tok.kind = xlsxTplTokenBlockStart
				tok.name = name
			}
		} else if strings.HasPrefix(expr, "/") {
			name := strings.TrimSpace(expr[1:])
			if name != "" {
				tok.kind = xlsxTplTokenBlockEnd
				tok.name = name
			}
		}
		tokens = append(tokens, tok)
		pos = end
	}
	return tokens
}

// xlsxTplCellPlainText 提取单元格的完整模板纯文本（公式单元格返回空串）
// 入参: cell 待读取单元格
// 返回: string 单元格纯文本
func xlsxTplCellPlainText(cell Cell) string {
	if cell.formula() != "" || strings.EqualFold(cell.formulaType(), "shared") || cell.IsSpill {
		return ""
	}
	if rich := cell.richText(); len(rich) > 0 {
		var sb strings.Builder
		for _, r := range rich {
			sb.WriteString(r.Text)
		}
		return sb.String()
	}
	if cell.Type == CellString {
		if cell.Raw != "" {
			return cell.Raw
		}
		return cell.Text
	}
	if cell.Type == CellEmpty {
		if cell.Text != "" {
			return cell.Text
		}
		return cell.Raw
	}
	return ""
}

// xlsxTplCommentPlainText 提取批注的完整纯文本内容
// 入参: cm 待读取批注
// 返回: string 批注纯文本
func xlsxTplCommentPlainText(cm SheetComment) string {
	if len(cm.RichText) > 0 {
		var sb strings.Builder
		for _, r := range cm.RichText {
			sb.WriteString(r.Text)
		}
		return sb.String()
	}
	return cm.Text
}

// xlsxTplChartRichPlainText 拼接图表富文本标题的全部纯文本内容
// 入参: runs 图表富文本片段切片
// 返回: string 拼接纯文本
func xlsxTplChartRichPlainText(runs []ChartRichRun) string {
	var sb strings.Builder
	for _, r := range runs {
		sb.WriteString(r.Text)
	}
	return sb.String()
}

// xlsxTplIsDecimalIndex 判断路径片段是否为非负十进制切片索引
// 入参: s 路径片段
// 返回: int 解析后的索引值, bool 是否为合法非负十进制索引
func xlsxTplIsDecimalIndex(s string) (int, bool) {
	if s == "" {
		return 0, false
	}
	for i := 0; i < len(s); i++ {
		if s[i] < '0' || s[i] > '9' {
			return 0, false
		}
	}
	idx, err := strconv.Atoi(s)
	if err != nil || idx < 0 {
		return 0, false
	}
	return idx, true
}

// xlsxTplDerefValue 安全解引用指针与接口包装并防止循环引用死循环
// 入参: v 任意Go值
// 返回: reflect.Value 解引用后的反射值, bool 是否为有效非空值
func xlsxTplDerefValue(v any) (reflect.Value, bool) {
	if v == nil {
		return reflect.Value{}, false
	}
	rv := reflect.ValueOf(v)
	var firstPtr uintptr
	var seen map[uintptr]struct{}
	for {
		if !rv.IsValid() {
			return reflect.Value{}, false
		}
		k := rv.Kind()
		if k != reflect.Pointer && k != reflect.Interface {
			return rv, true
		}
		if rv.IsNil() {
			return reflect.Value{}, false
		}
		if k == reflect.Pointer {
			ptr := rv.Pointer()
			if firstPtr == 0 {
				firstPtr = ptr
			} else if ptr == firstPtr {
				return reflect.Value{}, false
			} else {
				if seen == nil {
					seen = map[uintptr]struct{}{firstPtr: {}}
				}
				if _, dup := seen[ptr]; dup {
					return reflect.Value{}, false
				}
				seen[ptr] = struct{}{}
			}
		}
		rv = rv.Elem()
	}
}

// xlsxTplLookupStructField 在结构体（含匿名嵌入结构体）中按json标签与字段名查找导出字段值
// 入参: rv 结构体反射值, key 目标字段键名, fold 是否执行大小写不敏感匹配
// 返回: any 命中字段值, bool 是否命中
func xlsxTplLookupStructField(rv reflect.Value, key string, fold bool) (any, bool) {
	rt := rv.Type()
	numFields := rt.NumField()
	var embedded []reflect.Value
	for i := 0; i < numFields; i++ {
		sf := rt.Field(i)
		if !sf.IsExported() {
			if sf.Anonymous {
				fv := rv.Field(i)
				if fv.Kind() == reflect.Pointer {
					if fv.IsNil() {
						continue
					}
					fv = fv.Elem()
				}
				if fv.Kind() == reflect.Struct {
					embedded = append(embedded, fv)
				}
			}
			continue
		}
		tagName := ""
		if jt := sf.Tag.Get("json"); jt != "" {
			if comma := strings.IndexByte(jt, ','); comma >= 0 {
				tagName = jt[:comma]
			} else {
				tagName = jt
			}
			if tagName == "-" {
				tagName = ""
			}
		}
		if tagName != "" {
			if (!fold && tagName == key) || (fold && strings.EqualFold(tagName, key)) {
				return rv.Field(i).Interface(), true
			}
		}
		if (!fold && sf.Name == key) || (fold && strings.EqualFold(sf.Name, key)) {
			return rv.Field(i).Interface(), true
		}
		if sf.Anonymous {
			fv := rv.Field(i)
			if fv.Kind() == reflect.Pointer {
				if fv.IsNil() {
					continue
				}
				fv = fv.Elem()
			}
			if fv.Kind() == reflect.Struct {
				embedded = append(embedded, fv)
			}
		}
	}
	for _, ev := range embedded {
		if val, ok := xlsxTplLookupStructField(ev, key, fold); ok {
			return val, true
		}
	}
	return nil, false
}

// xlsxTplLookupStep 在单个数据容器上按一级键或下标执行单步属性寻址
// 入参: cur 当前节点值, key 字段名或切片下标
// 返回: any 寻址得到的子节点值, bool 是否存在该键或下标
func xlsxTplLookupStep(cur any, key string) (any, bool) {
	if cur == nil || key == "" {
		return nil, false
	}
	switch m := cur.(type) {
	case map[string]any:
		if v, ok := m[key]; ok {
			return v, true
		}
		bestKey := ""
		var bestVal any
		found := false
		for k, v := range m {
			if strings.EqualFold(k, key) && (!found || k < bestKey) {
				bestKey = k
				bestVal = v
				found = true
			}
		}
		return bestVal, found
	case map[string]string:
		if v, ok := m[key]; ok {
			return v, true
		}
		bestKey := ""
		bestVal := ""
		found := false
		for k, v := range m {
			if strings.EqualFold(k, key) && (!found || k < bestKey) {
				bestKey = k
				bestVal = v
				found = true
			}
		}
		if found {
			return bestVal, true
		}
		return nil, false
	}
	rv, ok := xlsxTplDerefValue(cur)
	if !ok {
		return nil, false
	}
	switch rv.Kind() {
	case reflect.Map:
		if rv.Type().Key().Kind() != reflect.String {
			return nil, false
		}
		kv := reflect.ValueOf(key).Convert(rv.Type().Key())
		if mv := rv.MapIndex(kv); mv.IsValid() {
			return mv.Interface(), true
		}
		bestKey := ""
		var bestVal any
		found := false
		iter := rv.MapRange()
		for iter.Next() {
			ks := iter.Key().String()
			if strings.EqualFold(ks, key) && (!found || ks < bestKey) {
				bestKey = ks
				bestVal = iter.Value().Interface()
				found = true
			}
		}
		return bestVal, found
	case reflect.Struct:
		if val, found := xlsxTplLookupStructField(rv, key, false); found {
			return val, true
		}
		return xlsxTplLookupStructField(rv, key, true)
	case reflect.Slice, reflect.Array:
		idx, isIdx := xlsxTplIsDecimalIndex(key)
		if !isIdx || idx >= rv.Len() {
			return nil, false
		}
		return rv.Index(idx).Interface(), true
	}
	return nil, false
}

// xlsxTplLookupChain 在单个根节点上按点分路径逐级解析字段值
// 入参: root 根节点数据, parts 点分路径段切片
// 返回: any 解析得到的值, bool 路径是否完整命中
func xlsxTplLookupChain(root any, parts []string) (any, bool) {
	if len(parts) == 0 {
		return root, true
	}
	cur := root
	for _, p := range parts {
		next, ok := xlsxTplLookupStep(cur, p)
		if !ok {
			return nil, false
		}
		cur = next
	}
	return cur, true
}

// xlsxTplResolvePath 沿词法作用域链解析模板表达式（支持内置循环变量、自引用、点分路径与循环前缀自动剥离）
// 入参: scope 当前模板作用域, expr 去除首尾空白后的占位符表达式
// 返回: any 解析得到的Go值, bool 是否匹配命中
func xlsxTplResolvePath(scope *xlsxTplScope, expr string) (any, bool) {
	if scope == nil || expr == "" {
		return nil, false
	}
	if xlsxTplIsBuiltinVar(expr) {
		for s := scope; s != nil; s = s.parent {
			if s.hasLoop {
				switch expr {
				case "$index":
					return s.loopIndex, true
				case "$number":
					return s.loopIndex + 1, true
				case "$count":
					return s.loopCount, true
				}
			}
		}
		return nil, false
	}
	if expr == "." || expr == "this" {
		return scope.data, true
	}
	parts := strings.Split(expr, ".")
	for s := scope; s != nil; s = s.parent {
		if val, ok := xlsxTplLookupChain(s.data, parts); ok {
			return val, true
		}
		if s.hasLoop && s.loopName != "" {
			prefix := s.loopName + "."
			if len(expr) > len(prefix) && strings.EqualFold(expr[:len(prefix)], prefix) {
				subParts := strings.Split(expr[len(prefix):], ".")
				if val, ok := xlsxTplLookupChain(s.data, subParts); ok {
					return val, true
				}
			}
		}
	}
	return nil, false
}

// xlsxTplExtractSlice 将Go切片或数组值展开为元素切片（排除[]byte，兼容空切片与typed nil切片）
// 入参: val 待检查Go值
// 返回: []any 展开后的元素切片, bool 是否为合法循环序列类型
func xlsxTplExtractSlice(val any) ([]any, bool) {
	if val == nil {
		return nil, false
	}
	if _, isBytes := val.([]byte); isBytes {
		return nil, false
	}
	rv := reflect.ValueOf(val)
	var firstPtr uintptr
	var seen map[uintptr]struct{}
	for {
		if !rv.IsValid() {
			return nil, false
		}
		if rv.Kind() == reflect.Pointer {
			if rv.IsNil() {
				if rv.Type().Elem().Kind() == reflect.Slice {
					return []any{}, true
				}
				return nil, false
			}
			ptr := rv.Pointer()
			if firstPtr == 0 {
				firstPtr = ptr
			} else if ptr == firstPtr {
				return nil, false
			} else {
				if seen == nil {
					seen = map[uintptr]struct{}{firstPtr: {}}
				}
				if _, dup := seen[ptr]; dup {
					return nil, false
				}
				seen[ptr] = struct{}{}
			}
			rv = rv.Elem()
			continue
		}
		if rv.Kind() == reflect.Interface {
			if rv.IsNil() {
				return nil, false
			}
			rv = rv.Elem()
			continue
		}
		break
	}
	if !rv.IsValid() {
		return nil, false
	}
	if rv.Kind() == reflect.Slice {
		if rv.Type().Elem().Kind() == reflect.Uint8 && rv.Type() == reflect.TypeOf([]byte(nil)) {
			return nil, false
		}
		n := rv.Len()
		out := make([]any, n)
		for i := 0; i < n; i++ {
			out[i] = rv.Index(i).Interface()
		}
		return out, true
	}
	if rv.Kind() == reflect.Array {
		n := rv.Len()
		out := make([]any, n)
		for i := 0; i < n; i++ {
			out[i] = rv.Index(i).Interface()
		}
		return out, true
	}
	return nil, false
}

// xlsxTplFormatInlineValue 将任意Go值格式化为适用于文本混排、批注、页眉页脚与图表标题的内联字符串
// 入参: val 待格式化Go值
// 返回: string 格式化文本
func xlsxTplFormatInlineValue(val any) string {
	if val == nil {
		return ""
	}
	switch v := val.(type) {
	case string:
		return v
	case CellImage:
		return v.Alt
	case *CellImage:
		if v == nil {
			return ""
		}
		return v.Alt
	case []byte:
		return string(v)
	case bool:
		if v {
			return "TRUE"
		}
		return "FALSE"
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
		f := float64(v)
		if math.IsNaN(f) || math.IsInf(f, 0) {
			return xlsxErrNum
		}
		return strconv.FormatFloat(f, 'g', -1, 32)
	case float64:
		if math.IsNaN(v) || math.IsInf(v, 0) {
			return xlsxErrNum
		}
		return strconv.FormatFloat(v, 'g', 15, 64)
	case time.Time:
		if v.IsZero() {
			return ""
		}
		if v.Hour() != 0 || v.Minute() != 0 || v.Second() != 0 || v.Nanosecond() != 0 {
			return v.Format("2006-01-02 15:04:05")
		}
		return v.Format("2006-01-02")
	case *time.Time:
		if v == nil {
			return ""
		}
		return xlsxTplFormatInlineValue(*v)
	}
	rv, ok := xlsxTplDerefValue(val)
	if !ok {
		return ""
	}
	if rv.Type() == reflect.TypeOf(time.Time{}) {
		return xlsxTplFormatInlineValue(rv.Interface())
	}
	if rv.Type() == reflect.TypeOf(CellImage{}) {
		return rv.Interface().(CellImage).Alt
	}
	if s, ok := rv.Interface().(fmt.Stringer); ok {
		return s.String()
	}
	if s, ok := val.(fmt.Stringer); ok {
		return s.String()
	}
	if rv.CanAddr() {
		if s, ok := rv.Addr().Interface().(fmt.Stringer); ok {
			return s.String()
		}
	}
	switch rv.Kind() {
	case reflect.String:
		return rv.String()
	case reflect.Bool:
		if rv.Bool() {
			return "TRUE"
		}
		return "FALSE"
	case reflect.Int, reflect.Int8, reflect.Int16, reflect.Int32, reflect.Int64:
		return strconv.FormatInt(rv.Int(), 10)
	case reflect.Uint, reflect.Uint8, reflect.Uint16, reflect.Uint32, reflect.Uint64, reflect.Uintptr:
		return strconv.FormatUint(rv.Uint(), 10)
	case reflect.Float32:
		return xlsxTplFormatInlineValue(float32(rv.Float()))
	case reflect.Float64:
		return xlsxTplFormatInlineValue(rv.Float())
	case reflect.Slice:
		if rv.Type().Elem().Kind() == reflect.Uint8 {
			return string(rv.Bytes())
		}
	}
	return fmt.Sprint(rv.Interface())
}

// xlsxTplCloneRichRun 深拷贝单个富文本片段及其可选颜色与主题色指针
// 入参: r 源富文本片段
// 返回: CellRichRun 独立深拷贝后的富文本片段
func xlsxTplCloneRichRun(r CellRichRun) CellRichRun {
	if r.Color != nil {
		c := *r.Color
		r.Color = &c
	}
	if r.ThemeColor != nil {
		tc := *r.ThemeColor
		r.ThemeColor = &tc
	}
	return r
}

// xlsxTplReplaceRichRuns 在CellRichRun切片上按字节区间批量替换并跨Run精准保留局部样式
// 入参: runs 原始富文本片段切片, repls 按字节起止升序且互不重叠的替换列表, openDelimLen 起始定界符字节长度
// 返回: []CellRichRun 替换并合并后的富文本片段切片, string 拼接纯文本
func xlsxTplReplaceRichRuns(runs []CellRichRun, repls []xlsxTplSpanRepl, openDelimLen int) ([]CellRichRun, string) {
	if len(runs) == 0 || len(repls) == 0 {
		var sb strings.Builder
		for _, r := range runs {
			sb.WriteString(r.Text)
		}
		return runs, sb.String()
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
	findRunIdx := func(bytePos int) int {
		lo, hi := 0, len(spans)-1
		for lo <= hi {
			mid := (lo + hi) / 2
			if bytePos < spans[mid].start {
				hi = mid - 1
			} else if bytePos >= spans[mid].end {
				lo = mid + 1
			} else {
				return spans[mid].idx
			}
		}
		if bytePos >= len(full) && len(spans) > 0 {
			return spans[len(spans)-1].idx
		}
		return 0
	}
	type piece struct {
		runIdx int
		text   string
	}
	var pieces []piece
	appendRange := func(a, b int) {
		for a < b {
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
	lastCopy := 0
	for _, rep := range repls {
		if rep.start < lastCopy || rep.end > len(full) || rep.start > rep.end {
			continue
		}
		if rep.start > lastCopy {
			appendRange(lastCopy, rep.start)
		}
		if rep.newText != "" {
			stylePos := rep.start
			if openDelimLen > 0 && rep.start+openDelimLen < rep.end {
				cand := rep.start + openDelimLen
				for cand < rep.end && (full[cand] == ' ' || full[cand] == '\t') {
					cand++
				}
				if cand < rep.end {
					stylePos = cand
				}
			}
			pieces = append(pieces, piece{runIdx: findRunIdx(stylePos), text: rep.newText})
		}
		lastCopy = rep.end
	}
	if lastCopy < len(full) {
		appendRange(lastCopy, len(full))
	}
	merged := make([]CellRichRun, 0, len(pieces))
	mergedSrc := make([]int, 0, len(pieces))
	var plainBuf strings.Builder
	for _, pc := range pieces {
		plainBuf.WriteString(pc.text)
		if len(merged) > 0 && mergedSrc[len(mergedSrc)-1] == pc.runIdx {
			merged[len(merged)-1].Text += pc.text
			continue
		}
		r := xlsxTplCloneRichRun(runs[pc.runIdx])
		r.Text = pc.text
		merged = append(merged, r)
		mergedSrc = append(mergedSrc, pc.runIdx)
	}
	return merged, plainBuf.String()
}

// xlsxTplReplaceChartRichRuns 在ChartRichRun切片上按字节区间批量替换并跨Run保留图表标题局部样式
// 入参: runs 原始图表富文本片段切片, repls 按字节起止升序且互不重叠的替换列表, openDelimLen 起始定界符字节长度
// 返回: []ChartRichRun 替换并合并后的图表富文本片段切片, string 拼接纯文本
func xlsxTplReplaceChartRichRuns(runs []ChartRichRun, repls []xlsxTplSpanRepl, openDelimLen int) ([]ChartRichRun, string) {
	if len(runs) == 0 || len(repls) == 0 {
		return runs, xlsxTplChartRichPlainText(runs)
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
	findRunIdx := func(bytePos int) int {
		lo, hi := 0, len(spans)-1
		for lo <= hi {
			mid := (lo + hi) / 2
			if bytePos < spans[mid].start {
				hi = mid - 1
			} else if bytePos >= spans[mid].end {
				lo = mid + 1
			} else {
				return spans[mid].idx
			}
		}
		if bytePos >= len(full) && len(spans) > 0 {
			return spans[len(spans)-1].idx
		}
		return 0
	}
	type piece struct {
		runIdx int
		text   string
	}
	var pieces []piece
	appendRange := func(a, b int) {
		for a < b {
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
	lastCopy := 0
	for _, rep := range repls {
		if rep.start < lastCopy || rep.end > len(full) || rep.start > rep.end {
			continue
		}
		if rep.start > lastCopy {
			appendRange(lastCopy, rep.start)
		}
		if rep.newText != "" {
			stylePos := rep.start
			if openDelimLen > 0 && rep.start+openDelimLen < rep.end {
				cand := rep.start + openDelimLen
				for cand < rep.end && (full[cand] == ' ' || full[cand] == '\t') {
					cand++
				}
				if cand < rep.end {
					stylePos = cand
				}
			}
			pieces = append(pieces, piece{runIdx: findRunIdx(stylePos), text: rep.newText})
		}
		lastCopy = rep.end
	}
	if lastCopy < len(full) {
		appendRange(lastCopy, len(full))
	}
	merged := make([]ChartRichRun, 0, len(pieces))
	mergedSrc := make([]int, 0, len(pieces))
	var plainBuf strings.Builder
	for _, pc := range pieces {
		plainBuf.WriteString(pc.text)
		if len(merged) > 0 && mergedSrc[len(mergedSrc)-1] == pc.runIdx {
			merged[len(merged)-1].Text += pc.text
			continue
		}
		r := runs[pc.runIdx]
		if r.Color != nil {
			c := *r.Color
			r.Color = &c
		}
		r.Text = pc.text
		merged = append(merged, r)
		mergedSrc = append(mergedSrc, pc.runIdx)
	}
	return merged, plainBuf.String()
}

// xlsxTplEvalTextTokens 计算文本中所有标量占位符的替换区间并返回是否发生替换
// 入参: text 原始纯文本, sheetName 所属工作表名, row 零基行号（非单元格传-1）, col 零基列号（非单元格传-1）, scope 当前作用域, opt 模板配置
// 返回: []xlsxTplSpanRepl 替换指令列表, string 替换后的纯文本, bool 文本是否发生变化
func xlsxTplEvalTextTokens(text, sheetName string, row, col int, scope *xlsxTplScope, opt WorkbookTemplateOptions) ([]xlsxTplSpanRepl, string, bool) {
	tokens := xlsxTplScanTokens(text, opt.OpenDelim, opt.CloseDelim)
	if len(tokens) == 0 {
		return nil, text, false
	}
	var repls []xlsxTplSpanRepl
	var out strings.Builder
	out.Grow(len(text))
	last := 0
	changed := false
	for _, tok := range tokens {
		if tok.kind != xlsxTplTokenScalar {
			continue
		}
		val, found := xlsxTplResolvePath(scope, tok.expr)
		finalVal := val
		if opt.OnField != nil {
			args := &WorkbookTemplateFieldArgs{
				SheetName:      sheetName,
				Row:            row,
				Col:            col,
				FieldName:      tok.expr,
				RawPlaceholder: tok.raw,
				Value:          val,
				Found:          found,
			}
			opt.OnField(args)
			if args.Handled {
				finalVal = args.Override
				found = true
			}
		}
		var repText string
		if found {
			repText = xlsxTplFormatInlineValue(finalVal)
		} else if opt.KeepUnmatched {
			repText = tok.raw
		} else {
			repText = ""
		}
		if repText != tok.raw {
			changed = true
		}
		repls = append(repls, xlsxTplSpanRepl{start: tok.start, end: tok.end, newText: repText})
		out.WriteString(text[last:tok.start])
		out.WriteString(repText)
		last = tok.end
	}
	if len(repls) == 0 {
		return nil, text, false
	}
	out.WriteString(text[last:])
	return repls, out.String(), changed
}

// xlsxTplWriteTypedCell 按Go值真实类型写入单元格并完整保留原有样式与超链接（每格持有独立CellStyle副本）
// 入参: s 目标工作表, row 零基行号, col 零基列号, existing 原单元格, val 待写入Go值
func xlsxTplWriteTypedCell(s *Sheet, row, col int, existing Cell, val any) {
	var st *CellStyle
	if existing.Style != nil {
		st = existing.Style.Clone()
	}
	cell := Cell{
		Style: st,
	}
	if existing.linkURI() != "" || existing.linkLocation() != "" || existing.linkTooltip() != "" {
		ext := cell.ensureExtra()
		ext.FormulaSharedIndex = -1
		ext.LinkURI = existing.linkURI()
		ext.LinkLocation = existing.linkLocation()
		ext.LinkTooltip = existing.linkTooltip()
	}
	date1904 := s.isDate1904()
	numFmt := ""
	numFmtID := 0
	if cell.Style != nil {
		numFmt = cell.Style.NumberFormat
		numFmtID = cell.Style.NumberFormatID
	}
	applyNum := func(f float64, raw string) {
		cell.Type = CellNumber
		cell.Raw = raw
		fv := xlsxFormatNumberFull(f, numFmtID, numFmt, date1904, nil)
		cell.Text = fv.text
		if fv.color != nil {
			cell.ensureExtra().NumColor = fv.color
		} else if cell.Extra != nil {
			cell.Extra.NumColor = nil
		}
	}
	applyStr := func(str string) {
		cell.Type = CellString
		cell.Raw = str
		if numFmt != "" {
			fv := xlsxFormatTextValue(str, numFmt, nil)
			cell.Text = fv.text
			if fv.color != nil {
				cell.ensureExtra().NumColor = fv.color
			} else if cell.Extra != nil {
				cell.Extra.NumColor = nil
			}
		} else {
			cell.Text = str
		}
	}
	applyTime := func(t time.Time) {
		if t.IsZero() {
			cell.Type = CellEmpty
			return
		}
		withTime := t.Hour() != 0 || t.Minute() != 0 || t.Second() != 0 || t.Nanosecond() != 0
		if xlsxTimeBeforeEpoch(t, date1904) {
			if withTime {
				applyStr(t.Format("2006-01-02 15:04:05"))
			} else {
				applyStr(t.Format("2006-01-02"))
			}
			return
		}
		serial := xlsxTimeToSerial(t, date1904)
		cell.Type = CellDate
		cell.Raw = strings.TrimRight(strings.TrimRight(strconv.FormatFloat(serial, 'f', 10, 64), "0"), ".")
		if numFmt == "" && numFmtID == 0 {
			if withTime {
				numFmt = "yyyy-mm-dd hh:mm:ss"
			} else {
				numFmt = "yyyy-mm-dd"
			}
			if cell.Style == nil {
				cell.Style = &CellStyle{NumberFormat: numFmt}
			} else {
				cell.Style.NumberFormat = numFmt
			}
		}
		fv := xlsxFormatNumberFull(serial, numFmtID, numFmt, date1904, nil)
		cell.Text = fv.text
		if fv.color != nil {
			cell.ensureExtra().NumColor = fv.color
		} else if cell.Extra != nil {
			cell.Extra.NumColor = nil
		}
	}
	applyImage := func(img CellImage) {
		cell.Type = CellEmpty
		cell.Raw = ""
		cell.Text = ""
		if cell.Extra != nil {
			cell.Extra.RichText = nil
			cell.Extra.NumColor = nil
		}
		if len(img.Data) == 0 {
			return
		}
		cp := img
		cp.Data = append([]byte(nil), img.Data...)
		if cp.Format == "" {
			cp.Format, _ = detectMediaExtAndMIME(cp.Data, "png")
		}
		cell.ensureExtra().Image = &cp
	}
	switch v := val.(type) {
	case nil:
		cell.Type = CellEmpty
	case CellImage:
		applyImage(v)
	case *CellImage:
		if v == nil {
			cell.Type = CellEmpty
		} else {
			applyImage(*v)
		}
	case string:
		applyStr(v)
	case []byte:
		applyStr(string(v))
	case bool:
		cell.Type = CellBool
		if v {
			cell.Raw = "1"
			cell.Text = "TRUE"
		} else {
			cell.Raw = "0"
			cell.Text = "FALSE"
		}
	case int:
		applyNum(float64(v), strconv.Itoa(v))
	case int8:
		applyNum(float64(v), strconv.FormatInt(int64(v), 10))
	case int16:
		applyNum(float64(v), strconv.FormatInt(int64(v), 10))
	case int32:
		applyNum(float64(v), strconv.FormatInt(int64(v), 10))
	case int64:
		applyNum(float64(v), strconv.FormatInt(v, 10))
	case uint:
		applyNum(float64(v), strconv.FormatUint(uint64(v), 10))
	case uint8:
		applyNum(float64(v), strconv.FormatUint(uint64(v), 10))
	case uint16:
		applyNum(float64(v), strconv.FormatUint(uint64(v), 10))
	case uint32:
		applyNum(float64(v), strconv.FormatUint(uint64(v), 10))
	case uint64:
		applyNum(float64(v), strconv.FormatUint(v, 10))
	case float32:
		f := float64(v)
		if math.IsNaN(f) || math.IsInf(f, 0) {
			cell.Type = CellError
			cell.Raw = xlsxErrNum
			cell.Text = xlsxErrNum
		} else {
			raw := strconv.FormatFloat(f, 'g', -1, 32)
			if cleanF, err := strconv.ParseFloat(raw, 64); err == nil {
				applyNum(cleanF, raw)
			} else {
				applyNum(f, raw)
			}
		}
	case float64:
		if math.IsNaN(v) || math.IsInf(v, 0) {
			cell.Type = CellError
			cell.Raw = xlsxErrNum
			cell.Text = xlsxErrNum
		} else {
			applyNum(v, strconv.FormatFloat(v, 'g', 15, 64))
		}
	case time.Time:
		applyTime(v)
	case *time.Time:
		if v == nil {
			cell.Type = CellEmpty
		} else {
			applyTime(*v)
		}
	default:
		rv, ok := xlsxTplDerefValue(val)
		if !ok {
			cell.Type = CellEmpty
		} else if rv.Type() == reflect.TypeOf(time.Time{}) {
			applyTime(rv.Interface().(time.Time))
		} else if rv.Type() == reflect.TypeOf(CellImage{}) {
			applyImage(rv.Interface().(CellImage))
		} else if strer, isStr := rv.Interface().(fmt.Stringer); isStr {
			applyStr(strer.String())
		} else if strer, isStr := val.(fmt.Stringer); isStr {
			applyStr(strer.String())
		} else if rv.CanAddr() && rv.Addr().Type().Implements(reflect.TypeOf((*fmt.Stringer)(nil)).Elem()) {
			applyStr(rv.Addr().Interface().(fmt.Stringer).String())
		} else {
			switch rv.Kind() {
			case reflect.Bool:
				cell.Type = CellBool
				if rv.Bool() {
					cell.Raw = "1"
					cell.Text = "TRUE"
				} else {
					cell.Raw = "0"
					cell.Text = "FALSE"
				}
			case reflect.Int, reflect.Int8, reflect.Int16, reflect.Int32, reflect.Int64:
				iv := rv.Int()
				applyNum(float64(iv), strconv.FormatInt(iv, 10))
			case reflect.Uint, reflect.Uint8, reflect.Uint16, reflect.Uint32, reflect.Uint64, reflect.Uintptr:
				uv := rv.Uint()
				applyNum(float64(uv), strconv.FormatUint(uv, 10))
			case reflect.Float32:
				f := rv.Float()
				if math.IsNaN(f) || math.IsInf(f, 0) {
					cell.Type = CellError
					cell.Raw = xlsxErrNum
					cell.Text = xlsxErrNum
				} else {
					raw := strconv.FormatFloat(f, 'g', -1, 32)
					if cleanF, err := strconv.ParseFloat(raw, 64); err == nil {
						applyNum(cleanF, raw)
					} else {
						applyNum(f, raw)
					}
				}
			case reflect.Float64:
				f := rv.Float()
				if math.IsNaN(f) || math.IsInf(f, 0) {
					cell.Type = CellError
					cell.Raw = xlsxErrNum
					cell.Text = xlsxErrNum
				} else {
					applyNum(f, strconv.FormatFloat(f, 'g', 15, 64))
				}
			case reflect.String:
				applyStr(rv.String())
			case reflect.Slice:
				if rv.Type().Elem().Kind() == reflect.Uint8 {
					applyStr(string(rv.Bytes()))
				} else {
					applyStr(fmt.Sprint(rv.Interface()))
				}
			default:
				applyStr(fmt.Sprint(rv.Interface()))
			}
		}
	}
	if cell.Type == CellNumber && (numFmt != "" || numFmtID > 0) && xlsxIsDateFormat(numFmtID, numFmt) {
		cell.Type = CellDate
	}
	s.SetCell(row, col, cell)
	xlsxRemoveCalcChainCell(s, row, col)
}

// xlsxTplApplyCellTemplate 在单个单元格上执行类型保真写入或富文本/混排插值替换
// 入参: s 目标工作表, row 零基行号, col 零基列号, cell 待填充单元格, scope 当前作用域, opt 模板配置
func xlsxTplApplyCellTemplate(s *Sheet, row, col int, cell Cell, scope *xlsxTplScope, opt WorkbookTemplateOptions) {
	plain := xlsxTplCellPlainText(cell)
	if plain == "" {
		return
	}
	tokens := xlsxTplScanTokens(plain, opt.OpenDelim, opt.CloseDelim)
	if len(tokens) == 0 {
		return
	}
	var scalars []xlsxTplToken
	for _, tok := range tokens {
		if tok.kind == xlsxTplTokenScalar {
			scalars = append(scalars, tok)
		}
	}
	if len(scalars) == 0 {
		return
	}
	if len(tokens) == 1 && len(scalars) == 1 && scalars[0].start == 0 && scalars[0].end == len(plain) {
		tok := scalars[0]
		val, found := xlsxTplResolvePath(scope, tok.expr)
		finalVal := val
		if opt.OnField != nil {
			args := &WorkbookTemplateFieldArgs{
				SheetName:      s.Name,
				Row:            row,
				Col:            col,
				FieldName:      tok.expr,
				RawPlaceholder: tok.raw,
				Value:          val,
				Found:          found,
			}
			opt.OnField(args)
			if args.Handled {
				finalVal = args.Override
				found = true
			}
		}
		if !found {
			if opt.KeepUnmatched {
				return
			}
			xlsxTplWriteTypedCell(s, row, col, cell, nil)
			return
		}
		xlsxTplWriteTypedCell(s, row, col, cell, finalVal)
		return
	}
	repls, newPlain, changed := xlsxTplEvalTextTokens(plain, s.Name, row, col, scope, opt)
	if !changed {
		return
	}
	if rich := cell.richText(); len(rich) > 0 {
		newRuns, richPlain := xlsxTplReplaceRichRuns(rich, repls, len(opt.OpenDelim))
		if richPlain == "" {
			xlsxTplWriteTypedCell(s, row, col, cell, nil)
			return
		}
		updated := xlsxApplyReplacedCell(cell, richPlain, newRuns)
		if updated.Style != nil {
			updated.Style = updated.Style.Clone()
		}
		s.SetCell(row, col, updated)
		xlsxRemoveCalcChainCell(s, row, col)
		return
	}
	if newPlain == "" {
		xlsxTplWriteTypedCell(s, row, col, cell, nil)
		return
	}
	updated := xlsxApplyReplacedCell(cell, newPlain, nil)
	if updated.Style != nil {
		updated.Style = updated.Style.Clone()
	}
	s.SetCell(row, col, updated)
	xlsxRemoveCalcChainCell(s, row, col)
}

// xlsxTplStripTokenFromCell 从单元格文本或富文本中剥离指定块控制标记并保留其余内容与局部样式
// 入参: cell 待处理单元格, rawTag 待剥离控制标记原文, openDelim 起始定界符
// 返回: Cell 剥离标记后的单元格, bool 是否发生修改
func xlsxTplStripTokenFromCell(cell Cell, rawTag, openDelim string) (Cell, bool) {
	if rawTag == "" {
		return cell, false
	}
	plain := xlsxTplCellPlainText(cell)
	idx := strings.Index(plain, rawTag)
	if idx < 0 {
		return cell, false
	}
	repl := []xlsxTplSpanRepl{{start: idx, end: idx + len(rawTag), newText: ""}}
	if rich := cell.richText(); len(rich) > 0 {
		newRuns, newPlain := xlsxTplReplaceRichRuns(rich, repl, len(openDelim))
		if newPlain == "" {
			cell.Type = CellEmpty
			cell.Raw = ""
			cell.Text = ""
			if cell.Extra != nil {
				cell.Extra = xlsxCloneCellExtra(cell.Extra)
				cell.Extra.RichText = nil
				cell.Extra.NumColor = nil
			}
			return cell, true
		}
		return xlsxApplyReplacedCell(cell, newPlain, newRuns), true
	}
	newPlain := plain[:idx] + plain[idx+len(rawTag):]
	if newPlain == "" {
		cell.Type = CellEmpty
		cell.Raw = ""
		cell.Text = ""
		if cell.Extra != nil {
			cell.Extra = xlsxCloneCellExtra(cell.Extra)
			cell.Extra.RichText = nil
			cell.Extra.NumColor = nil
		}
		return cell, true
	}
	return xlsxApplyReplacedCell(cell, newPlain, nil), true
}

// xlsxTplIsControlOnlyRow 判断指定行在剥离目标块控制标记后是否不包含任何有效内容
// 入参: s 目标工作表, row 零基行号, tagCol 控制标记所在零基列号, rawTag 控制标记原文, openDelim 起始定界符
// 返回: bool 该行是否为纯控制标记行
func xlsxTplIsControlOnlyRow(s *Sheet, row, tagCol int, rawTag, openDelim string) bool {
	cols := s.Rows[row]
	for c, cell := range cols {
		if c == tagCol {
			stripped, _ := xlsxTplStripTokenFromCell(cell, rawTag, openDelim)
			cell = stripped
		}
		if cell.formula() != "" || strings.EqualFold(cell.formulaType(), "shared") || cell.image() != nil || cell.IsCheckbox || cell.richValue() != nil {
			return false
		}
		if cell.Type == CellNumber || cell.Type == CellBool || cell.Type == CellDate || cell.Type == CellError {
			return false
		}
		if strings.TrimSpace(xlsxTplCellPlainText(cell)) != "" {
			return false
		}
	}
	return true
}

// xlsxTplCollectFieldsFromText 从单段文本中去重保序提取占位符字段名与循环区名
// 入参: text 待扫描文本, opt 模板配置, seen 已收集名称集合, out 结果切片指针
func xlsxTplCollectFieldsFromText(text string, opt WorkbookTemplateOptions, seen map[string]bool, out *[]string) {
	tokens := xlsxTplScanTokens(text, opt.OpenDelim, opt.CloseDelim)
	for _, tok := range tokens {
		if tok.kind == xlsxTplTokenBlockEnd {
			continue
		}
		if tok.kind == xlsxTplTokenScalar && xlsxTplIsBuiltinVar(tok.expr) {
			continue
		}
		name := tok.name
		if name == "" || seen[name] {
			continue
		}
		seen[name] = true
		*out = append(*out, name)
	}
}

// xlsxTplCollectShapeFields 递归从绘图矢量形状及子形状文本中收集占位符字段名
// 入参: shapes 形状切片, opt 模板配置, seen 已收集名称集合, out 结果切片指针
func xlsxTplCollectShapeFields(shapes []SheetShape, opt WorkbookTemplateOptions, seen map[string]bool, out *[]string) {
	for i := range shapes {
		sh := &shapes[i]
		if sh.Text != "" {
			xlsxTplCollectFieldsFromText(sh.Text, opt, seen, out)
		}
		for pi := range sh.Paragraphs {
			var sb strings.Builder
			for ri := range sh.Paragraphs[pi].Runs {
				sb.WriteString(sh.Paragraphs[pi].Runs[ri].Text)
			}
			if sb.Len() > 0 {
				xlsxTplCollectFieldsFromText(sb.String(), opt, seen, out)
			}
		}
		if len(sh.Children) > 0 {
			xlsxTplCollectShapeFields(sh.Children, opt, seen, out)
		}
	}
}

// xlsxTplCollectSheetFields 按确定性顺序提取单张工作表内全部占位符字段名与循环区名
// 入参: s 目标工作表, opt 模板配置, seen 已收集名称集合, out 结果切片指针
func xlsxTplCollectSheetFields(s *Sheet, opt WorkbookTemplateOptions, seen map[string]bool, out *[]string) {
	if s == nil {
		return
	}
	if s.Name != "" {
		xlsxTplCollectFieldsFromText(s.Name, opt, seen, out)
	}
	for _, r := range xlsxSortedRowKeys(s.Rows) {
		cols := s.Rows[r]
		for _, c := range xlsxSortedColKeys(cols) {
			if txt := xlsxTplCellPlainText(cols[c]); txt != "" {
				xlsxTplCollectFieldsFromText(txt, opt, seen, out)
			}
		}
	}
	for ti := range s.Tables {
		tbl := &s.Tables[ti]
		for ci := range tbl.Columns {
			if tbl.Columns[ci].Name != "" {
				xlsxTplCollectFieldsFromText(tbl.Columns[ci].Name, opt, seen, out)
			}
			if tbl.Columns[ci].TotalsRowLabel != "" {
				xlsxTplCollectFieldsFromText(tbl.Columns[ci].TotalsRowLabel, opt, seen, out)
			}
		}
	}
	for _, cm := range s.Comments {
		if txt := xlsxTplCommentPlainText(cm); txt != "" {
			xlsxTplCollectFieldsFromText(txt, opt, seen, out)
		}
	}
	hf := s.PageSetup.HeaderFooter
	xlsxTplCollectFieldsFromText(hf.OddHeader, opt, seen, out)
	xlsxTplCollectFieldsFromText(hf.OddFooter, opt, seen, out)
	xlsxTplCollectFieldsFromText(hf.EvenHeader, opt, seen, out)
	xlsxTplCollectFieldsFromText(hf.EvenFooter, opt, seen, out)
	xlsxTplCollectFieldsFromText(hf.FirstHeader, opt, seen, out)
	xlsxTplCollectFieldsFromText(hf.FirstFooter, opt, seen, out)
	for i := range s.Charts {
		ch := s.Charts[i].Chart
		if ch == nil {
			continue
		}
		if ch.Title != "" {
			xlsxTplCollectFieldsFromText(ch.Title, opt, seen, out)
		}
		if len(ch.TitleRichText) > 0 {
			xlsxTplCollectFieldsFromText(xlsxTplChartRichPlainText(ch.TitleRichText), opt, seen, out)
		}
		for si := range ch.Series {
			if ch.Series[si].Name != "" {
				xlsxTplCollectFieldsFromText(ch.Series[si].Name, opt, seen, out)
			}
		}
	}
	if len(s.Shapes) > 0 {
		xlsxTplCollectShapeFields(s.Shapes, opt, seen, out)
	}
}

// xlsxTplDetectImplicitArrayForRow 检测单行内是否存在指向切片数据的隐式点号前缀占位符
// 入参: s 目标工作表, row 零基行号, rootScope 根数据作用域, opt 模板配置
// 返回: string 命中的切片集合路径, bool 是否为隐式重复模板行
func xlsxTplDetectImplicitArrayForRow(s *Sheet, row int, rootScope *xlsxTplScope, opt WorkbookTemplateOptions) (string, bool) {
	cols := s.Rows[row]
	if len(cols) == 0 {
		return "", false
	}
	for _, c := range xlsxSortedColKeys(cols) {
		txt := xlsxTplCellPlainText(cols[c])
		if txt == "" {
			continue
		}
		for _, tok := range xlsxTplScanTokens(txt, opt.OpenDelim, opt.CloseDelim) {
			if tok.kind != xlsxTplTokenScalar || xlsxTplIsBuiltinVar(tok.expr) || !strings.Contains(tok.expr, ".") {
				continue
			}
			parts := strings.Split(tok.expr, ".")
			for k := 1; k < len(parts); k++ {
				if _, isIdx := xlsxTplIsDecimalIndex(parts[k]); isIdx {
					continue
				}
				prefix := strings.Join(parts[:k], ".")
				val, ok := xlsxTplResolvePath(rootScope, prefix)
				if !ok {
					continue
				}
				if _, isSlice := xlsxTplExtractSlice(val); isSlice {
					return prefix, true
				}
			}
		}
	}
	return "", false
}

// xlsxTplDetectRegions 扫描工作表并按起始行升序识别全部互不重叠的显式与隐式动态重复行区域
// 入参: s 目标工作表, rootScope 根数据作用域, opt 模板配置
// 返回: []xlsxTplRegion 按原始行序排列的重复行区域切片
func xlsxTplDetectRegions(s *Sheet, rootScope *xlsxTplScope, opt WorkbookTemplateOptions) []xlsxTplRegion {
	if s == nil || len(s.Rows) == 0 {
		return nil
	}
	type blockMark struct {
		row  int
		col  int
		kind xlsxTplTokenKind
		name string
		raw  string
	}
	var marks []blockMark
	rowKeys := xlsxSortedRowKeys(s.Rows)
	for _, r := range rowKeys {
		cols := s.Rows[r]
		for _, c := range xlsxSortedColKeys(cols) {
			txt := xlsxTplCellPlainText(cols[c])
			if txt == "" {
				continue
			}
			for _, tok := range xlsxTplScanTokens(txt, opt.OpenDelim, opt.CloseDelim) {
				if tok.kind == xlsxTplTokenBlockStart || tok.kind == xlsxTplTokenBlockEnd {
					marks = append(marks, blockMark{
						row:  r,
						col:  c,
						kind: tok.kind,
						name: tok.name,
						raw:  tok.raw,
					})
				}
			}
		}
	}
	var regions []xlsxTplRegion
	inExplicit := func(r int) bool {
		for _, reg := range regions {
			if r >= reg.origStart && r <= reg.origEnd {
				return true
			}
		}
		return false
	}
	for i := 0; i < len(marks); i++ {
		if marks[i].kind != xlsxTplTokenBlockStart {
			continue
		}
		if inExplicit(marks[i].row) {
			continue
		}
		depth := 1
		matchIdx := -1
		for j := i + 1; j < len(marks); j++ {
			if !strings.EqualFold(marks[j].name, marks[i].name) {
				continue
			}
			if marks[j].kind == xlsxTplTokenBlockStart {
				depth++
			} else if marks[j].kind == xlsxTplTokenBlockEnd {
				depth--
				if depth == 0 {
					matchIdx = j
					break
				}
			}
		}
		if matchIdx < 0 {
			continue
		}
		regions = append(regions, xlsxTplRegion{
			explicit:  true,
			name:      marks[i].name,
			openRow:   marks[i].row,
			openCol:   marks[i].col,
			openRaw:   marks[i].raw,
			closeRow:  marks[matchIdx].row,
			closeCol:  marks[matchIdx].col,
			closeRaw:  marks[matchIdx].raw,
			origStart: marks[i].row,
			origEnd:   marks[matchIdx].row,
		})
		i = matchIdx
	}
	for _, r := range rowKeys {
		if inExplicit(r) {
			continue
		}
		if arrPath, ok := xlsxTplDetectImplicitArrayForRow(s, r, rootScope, opt); ok {
			regions = append(regions, xlsxTplRegion{
				explicit:  false,
				name:      arrPath,
				openRow:   r,
				closeRow:  r,
				origStart: r,
				origEnd:   r,
			})
		}
	}
	sort.Slice(regions, func(i, j int) bool {
		if regions[i].origStart != regions[j].origStart {
			return regions[i].origStart < regions[j].origStart
		}
		return regions[i].origEnd < regions[j].origEnd
	})
	return regions
}

// xlsxTplAdjustRowRange 按模板区域[tplStart,tplEnd]展开为count条记录的语义调整一维零基行区间[a,b]
// 入参: a 区间起点零基行号, b 区间终点零基行号, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, count 记录条数
// 返回: int 调整后起点行号, int 调整后终点行号, bool 区间是否仍有效
func xlsxTplAdjustRowRange(a, b, tplStart, tplEnd, count int) (int, int, bool) {
	swapped := false
	if a > b {
		a, b = b, a
		swapped = true
	}
	span := tplEnd - tplStart + 1
	if span <= 0 || count == 1 {
		if swapped {
			return b, a, true
		}
		return a, b, true
	}
	if count == 0 {
		na, nb, ok := xlsxAdjustAxisRangeForInsertDelete(a, b, tplStart, -span, math.MaxInt)
		if !ok {
			return 0, 0, false
		}
		if swapped {
			return nb, na, true
		}
		return na, nb, true
	}
	if count-1 > (math.MaxInt / span) {
		return 0, 0, false
	}
	delta := (count - 1) * span
	if b < tplStart {
		if swapped {
			return b, a, true
		}
		return a, b, true
	}
	if a > tplEnd {
		if a > math.MaxInt-delta || b > math.MaxInt-delta {
			return 0, 0, false
		}
		a += delta
		b += delta
		if swapped {
			return b, a, true
		}
		return a, b, true
	}
	if b > math.MaxInt-delta {
		return 0, 0, false
	}
	b += delta
	if swapped {
		return b, a, true
	}
	return a, b, true
}

// xlsxTplAdjustSingleRow 按模板区域展开语义调整单个行坐标（仅对模板下方行平移或0条记录删空）
// 入参: r 原始零基行号, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, count 记录条数
// 返回: int 调整后零基行号, bool 行坐标是否仍有效
func xlsxTplAdjustSingleRow(r, tplStart, tplEnd, count int) (int, bool) {
	span := tplEnd - tplStart + 1
	if span <= 0 || count == 1 {
		return r, true
	}
	if count == 0 {
		if r >= tplStart && r <= tplEnd {
			return 0, false
		}
		if r > tplEnd {
			return r - span, true
		}
		return r, true
	}
	if r > tplEnd {
		if count-1 > math.MaxInt/span {
			return 0, false
		}
		delta := (count - 1) * span
		if r > math.MaxInt-delta {
			return 0, false
		}
		return r + delta, true
	}
	return r, true
}

// xlsxTplAdjustCellRange 按模板区域展开语义调整零基矩形单元格区域
// 入参: m 原始单元格区域, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, count 记录条数
// 返回: CellRange 调整后的单元格区域, bool 区域是否仍有效
func xlsxTplAdjustCellRange(m CellRange, tplStart, tplEnd, count int) (CellRange, bool) {
	sr, er, ok := xlsxTplAdjustRowRange(m.StartRow, m.EndRow, tplStart, tplEnd, count)
	if !ok {
		return CellRange{}, false
	}
	m.StartRow = sr
	m.EndRow = er
	return m, true
}

// xlsxTplAdjustSqRef 按模板区域展开语义调整sqref区域集合并同步重建规范文本
// 入参: sqref 原始sqref文本, ranges 原始零基区域切片, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, count 记录条数
// 返回: string 调整后的sqref文本, []CellRange 调整后的区域切片, bool 是否仍有有效区域
func xlsxTplAdjustSqRef(sqref string, ranges []CellRange, tplStart, tplEnd, count int) (string, []CellRange, bool) {
	src := ranges
	if len(src) == 0 && sqref != "" {
		src = xlsxParseSqRef(sqref)
	}
	if len(src) == 0 {
		return sqref, ranges, sqref != ""
	}
	var out []CellRange
	var parts []string
	for _, r := range src {
		if adj, ok := xlsxTplAdjustCellRange(r, tplStart, tplEnd, count); ok {
			out = append(out, adj)
			parts = append(parts, xlsxFormatRangeRef(adj))
		}
	}
	if len(out) == 0 {
		return "", nil, false
	}
	return strings.Join(parts, " "), out, true
}

// xlsxTplAdjustRangeRefText 按模板区域展开语义调整单个A1或A1:B2引用文本
// 入参: ref 原始区域引用字符串, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, count 记录条数
// 返回: string 调整后的引用字符串, bool 引用是否仍有效
func xlsxTplAdjustRangeRefText(ref string, tplStart, tplEnd, count int) (string, bool) {
	if ref == "" {
		return "", false
	}
	m, ok := xlsxParseRangeRef(ref)
	if !ok {
		return ref, true
	}
	adj, valid := xlsxTplAdjustCellRange(m, tplStart, tplEnd, count)
	if !valid {
		return "", false
	}
	return xlsxFormatRangeRef(adj), true
}

// xlsxTplAdjustAnchor 按模板区域展开或删除语义同步平移绘图、图片、图表或批注的单元格锚点
// 入参: tplStart 模板起始零基行号, tplEnd 模板结束零基行号, count 记录条数, fRow 起始行指针, tRow 结束行指针, oneCell 是否为单格锚点, absolute 是否为绝对坐标锚点, editAs 锚点编辑策略
func xlsxTplAdjustAnchor(tplStart, tplEnd, count int, fRow, tRow *int, oneCell, absolute bool, editAs string) {
	if absolute || count == 1 || fRow == nil || *fRow < 0 {
		return
	}
	span := tplEnd - tplStart + 1
	if span <= 0 {
		return
	}
	if count == 0 {
		xlsxAdjustAnchorForInsertDelete(true, tplStart, -span, new(int), fRow, new(int), tRow, oneCell, false)
		return
	}
	if count-1 > math.MaxInt/span {
		return
	}
	delta := (count - 1) * span
	if *fRow > tplEnd {
		if *fRow <= math.MaxInt-delta {
			*fRow += delta
		}
		if !oneCell && tRow != nil && *tRow >= 0 && *tRow <= math.MaxInt-delta {
			*tRow += delta
		}
		return
	}
	if !oneCell && tRow != nil && *tRow >= tplStart && !strings.EqualFold(editAs, "oneCell") {
		if *tRow <= math.MaxInt-delta {
			*tRow += delta
		}
	}
}

// xlsxTplInspectEmptyAggContext 检查公式缓冲末尾是否位于可安全归约为0的聚合函数参数上下文中
// 入参: built 已写入的公式前缀字符串, rest 原始公式剩余尾部字符串
// 返回: string 归约动作("sumArg"/"zeroCall"/""), int 需要回退的前缀字节数, int 需要跳过的尾部字节数
func xlsxTplInspectEmptyAggContext(built, rest string) (string, int, int) {
	i := len(built) - 1
	for i >= 0 && (built[i] == ' ' || built[i] == '\t' || built[i] == '\r' || built[i] == '\n') {
		i--
	}
	if i < 0 {
		return "", 0, 0
	}
	sep := built[i]
	if sep != '(' && sep != ',' {
		return "", 0, 0
	}
	j := 0
	for j < len(rest) && (rest[j] == ' ' || rest[j] == '\t' || rest[j] == '\r' || rest[j] == '\n') {
		j++
	}
	if j >= len(rest) || (rest[j] != ',' && rest[j] != ')') {
		return "", 0, 0
	}
	openParen := i
	if sep == ',' {
		var parenStack []int
		for k := 0; k < i; {
			ch := built[k]
			if ch == '"' {
				k++
				for k < i {
					if built[k] == '"' {
						k++
						if k < i && built[k] == '"' {
							k++
							continue
						}
						break
					}
					k++
				}
				continue
			}
			if ch == '\'' {
				k++
				for k < i {
					if built[k] == '\'' {
						k++
						if k < i && built[k] == '\'' {
							k++
							continue
						}
						break
					}
					k++
				}
				continue
			}
			if ch == '(' {
				parenStack = append(parenStack, k)
			} else if ch == ')' && len(parenStack) > 0 {
				parenStack = parenStack[:len(parenStack)-1]
			}
			k++
		}
		if len(parenStack) == 0 {
			return "", 0, 0
		}
		openParen = parenStack[len(parenStack)-1]
	}
	nameEnd := openParen
	for nameEnd > 0 && (built[nameEnd-1] == ' ' || built[nameEnd-1] == '\t') {
		nameEnd--
	}
	nameStart := nameEnd
	for nameStart > 0 {
		ch := built[nameStart-1]
		if (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '_' || ch == '.' {
			nameStart--
			continue
		}
		break
	}
	if nameStart == nameEnd {
		return "", 0, 0
	}
	fnName := strings.ToUpper(built[nameStart:nameEnd])
	if strings.HasPrefix(fnName, "_XLFN.") {
		fnName = fnName[6:]
	}
	if fnName == "SUM" {
		return "sumArg", 0, 0
	}
	if sep == '(' && rest[j] == ')' && (fnName == "COUNT" || fnName == "COUNTA" || fnName == "MIN" || fnName == "MAX") {
		return "zeroCall", len(built) - nameStart, j + 1
	}
	return "", 0, 0
}

// xlsxTplTryRewriteRefToken 解析并按模板区域展开规则重写公式中从pos起始的单个A1、A1:B2或整行引用
// 入参: s 公式字符串, pos 起始字节偏移, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, count 记录条数, hasSheetPrefix 是否带有工作表前缀!, belowOnly 是否仅平移模板区下方行（用于模板行自身公式）, ctx 引用改写上下文
// 返回: string 改写后的引用文本或#REF!, int 消费结束字节偏移, bool 是否命中引用词元, bool 是否为空范围删除
func xlsxTplTryRewriteRefToken(s string, pos, tplStart, tplEnd, count int, hasSheetPrefix, belowOnly bool, ctx *xlsxRefRewriteCtx) (string, int, bool, bool) {
	n := len(s)
	isBadTail := func(idx int) bool {
		if idx >= n {
			return false
		}
		ch := s[idx]
		if ch == '.' {
			return !xlsxIsFieldChainNotFunc(s, idx)
		}
		return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '_' || ch == '(' || ch == '!'
	}
	adjustBelowOnlyRow := func(r int) (int, bool) {
		if r > tplEnd {
			return xlsxTplAdjustSingleRow(r, tplStart, tplEnd, count)
		}
		return r, true
	}
	if aRef, next1, ok1 := xlsxParseSingleA1At(s, pos); ok1 {
		op, opLen := xlsxScanTrimOpAt(s, next1)
		if next1 < n && (s[next1] == '(' || s[next1] == '!' || s[next1] == '_' || s[next1] == '[' || (s[next1] == '.' && opLen == 0 && !xlsxIsFieldChainNotFunc(s, next1))) {
			return "", pos, false, false
		}
		if next1 < n && ((s[next1] >= 'A' && s[next1] <= 'Z') || (s[next1] >= 'a' && s[next1] <= 'z') || (s[next1] >= '0' && s[next1] <= '9')) {
			return "", pos, false, false
		}
		if opLen > 0 {
			if bRef, next2, ok2 := xlsxParseSingleA1At(s, next1+opLen); ok2 {
				if next2 < n && s[next2] == '!' && op == ":" {
					return "", pos, false, false
				}
				if !isBadTail(next2) {
					raw1 := s[pos:next1]
					raw2 := s[next1+opLen : next2]
					allow1 := xlsxRewriteCtxAllowSingleA1(ctx, raw1, aRef, hasSheetPrefix, true)
					allow2 := xlsxRewriteCtxAllowSingleA1(ctx, raw2, bRef, false, true)
					if !allow1 && !allow2 {
						return s[pos:next2], next2, true, false
					}
					if allow1 && allow2 {
						r0, c0 := aRef[0], aRef[1]
						r1, c1 := bRef[0], bRef[1]
						var valid bool
						if belowOnly {
							lo, hi := r0, r1
							if lo > hi {
								lo, hi = hi, lo
							}
							if aRef[2] != 0 && bRef[2] != 0 && lo <= tplStart && hi >= tplEnd {
								r0, r1, valid = xlsxTplAdjustRowRange(r0, r1, tplStart, tplEnd, count)
							} else {
								var okA, okB bool
								r0, okA = adjustBelowOnlyRow(r0)
								r1, okB = adjustBelowOnlyRow(r1)
								valid = okA && okB
							}
						} else {
							r0, r1, valid = xlsxTplAdjustRowRange(r0, r1, tplStart, tplEnd, count)
						}
						if !valid {
							return xlsxErrRef, next2, true, true
						}
						return xlsxFormatA1Coord(r0, c0, aRef[2], aRef[3]) + op + xlsxFormatA1Coord(r1, c1, bRef[2], bRef[3]), next2, true, false
					}
					res1 := raw1
					if allow1 {
						var nr int
						var valid bool
						if belowOnly {
							nr, valid = adjustBelowOnlyRow(aRef[0])
						} else {
							nr, valid = xlsxTplAdjustSingleRow(aRef[0], tplStart, tplEnd, count)
						}
						if !valid {
							return xlsxErrRef, next2, true, false
						}
						res1 = xlsxFormatA1Coord(nr, aRef[1], aRef[2], aRef[3])
					}
					res2 := raw2
					if allow2 {
						var nr int
						var valid bool
						if belowOnly {
							nr, valid = adjustBelowOnlyRow(bRef[0])
						} else {
							nr, valid = xlsxTplAdjustSingleRow(bRef[0], tplStart, tplEnd, count)
						}
						if !valid {
							return xlsxErrRef, next2, true, false
						}
						res2 = xlsxFormatA1Coord(nr, bRef[1], bRef[2], bRef[3])
					}
					return res1 + op + res2, next2, true, false
				}
			}
		}
		if !xlsxRewriteCtxAllowSingleA1(ctx, s[pos:next1], aRef, hasSheetPrefix, false) {
			return s[pos:next1], next1, true, false
		}
		var nr int
		var valid bool
		if belowOnly {
			nr, valid = adjustBelowOnlyRow(aRef[0])
		} else {
			nr, valid = xlsxTplAdjustSingleRow(aRef[0], tplStart, tplEnd, count)
		}
		if !valid {
			return xlsxErrRef, next1, true, false
		}
		return xlsxFormatA1Coord(nr, aRef[1], aRef[2], aRef[3]), next1, true, false
	}
	if row1, abs1, next1, ok1 := xlsxParseRowOnlyAt(s, pos); ok1 {
		if op, opLen := xlsxScanTrimOpAt(s, next1); opLen > 0 {
			if row2, abs2, next2, ok2 := xlsxParseRowOnlyAt(s, next1+opLen); ok2 {
				if !isBadTail(next2) {
					var nr1, nr2 int
					var valid bool
					if belowOnly {
						lo, hi := row1, row2
						if lo > hi {
							lo, hi = hi, lo
						}
						if abs1 && abs2 && lo <= tplStart && hi >= tplEnd {
							nr1, nr2, valid = xlsxTplAdjustRowRange(row1, row2, tplStart, tplEnd, count)
						} else {
							var okA, okB bool
							nr1, okA = adjustBelowOnlyRow(row1)
							nr2, okB = adjustBelowOnlyRow(row2)
							valid = okA && okB
						}
					} else {
						nr1, nr2, valid = xlsxTplAdjustRowRange(row1, row2, tplStart, tplEnd, count)
					}
					if !valid {
						return xlsxErrRef, next2, true, true
					}
					var sb strings.Builder
					if abs1 {
						sb.WriteByte('$')
					}
					sb.WriteString(strconv.Itoa(nr1 + 1))
					sb.WriteString(op)
					if abs2 {
						sb.WriteByte('$')
					}
					sb.WriteString(strconv.Itoa(nr2 + 1))
					return sb.String(), next2, true, false
				}
			}
		}
	}
	return "", pos, false, false
}

// xlsxTplRewriteFormula 按模板重复区展开语义重写本表或跨表公式中的区域扩展、下方平移与0条聚合归约
// 入参: formula 原始公式表达式, curSheetName 公式所在工作表名, targetSheetName 发生展开的目标工作表名, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, count 记录条数, belowOnly 是否仅平移模板区下方行, allowEmptyAggReduce 是否启用0条聚合安全归约, ctx 引用改写上下文
// 返回: string 重写后的公式表达式
func xlsxTplRewriteFormula(formula, curSheetName, targetSheetName string, tplStart, tplEnd, count int, belowOnly, allowEmptyAggReduce bool, ctx *xlsxRefRewriteCtx) string {
	if formula == "" || count == 1 || tplStart < 0 || tplEnd < tplStart {
		return formula
	}
	rctx := xlsxMergeRewriteCtxWithLocals(ctx, formula)
	sameSheet := (curSheetName == "" && targetSheetName == "") || strings.EqualFold(curSheetName, targetSheetName)
	var out strings.Builder
	out.Grow(len(formula) + 16)
	n := len(formula)
	i := 0
	writeEmptyRef := func(nextPos int, isEmptyRange bool) int {
		if allowEmptyAggReduce && isEmptyRange {
			action, trimPrefix, skipTail := xlsxTplInspectEmptyAggContext(out.String(), formula[nextPos:])
			if action == "sumArg" {
				out.WriteByte('0')
				return nextPos
			}
			if action == "zeroCall" {
				cur := out.String()
				out.Reset()
				out.WriteString(cur[:len(cur)-trimPrefix])
				out.WriteByte('0')
				return nextPos + skipTail
			}
		}
		out.WriteString(xlsxErrRef)
		return nextPos
	}
	for i < n {
		c := formula[i]
		if c == '"' {
			start := i
			i++
			for i < n {
				if formula[i] == '"' {
					i++
					if i < n && formula[i] == '"' {
						i++
						continue
					}
					break
				}
				i++
			}
			out.WriteString(formula[start:i])
			continue
		}
		if c == '\'' {
			start := i
			i++
			for i < n {
				if formula[i] == '\'' {
					i++
					if i < n && formula[i] == '\'' {
						i++
						continue
					}
					break
				}
				i++
			}
			if i < n && formula[i] == '!' {
				rawSheet := formula[start:i]
				i++
				unquoted := xlsxUnquoteSheetName(rawSheet)
				if xlsxSheetSpecMatchesTarget(unquoted, targetSheetName, rctx) {
					if shifted, nextPos, ok, isEmptyRng := xlsxTplTryRewriteRefToken(formula, i, tplStart, tplEnd, count, true, belowOnly, rctx); ok {
						if shifted == xlsxErrRef {
							i = writeEmptyRef(nextPos, isEmptyRng)
						} else {
							out.WriteString(rawSheet)
							out.WriteByte('!')
							out.WriteString(shifted)
							i = nextPos
						}
						continue
					}
				} else {
					if _, nextPos, ok, _ := xlsxTplTryRewriteRefToken(formula, i, tplStart, tplEnd, count, true, belowOnly, rctx); ok {
						out.WriteString(rawSheet)
						out.WriteByte('!')
						out.WriteString(formula[i:nextPos])
						i = nextPos
						continue
					}
				}
				out.WriteString(rawSheet)
				out.WriteByte('!')
				continue
			}
			out.WriteString(formula[start:i])
			continue
		}
		if c == '[' {
			if endB, okB := xlsxScanBracketSpan(formula, i); okB {
				if prefEnd, _, okP := xlsxScanUnquotedSheetPrefixAt(formula, endB, true); okP {
					out.WriteString(formula[i:prefEnd])
					i = prefEnd
					if _, nextPos, ok, _ := xlsxTplTryRewriteRefToken(formula, i, tplStart, tplEnd, count, true, belowOnly, rctx); ok {
						out.WriteString(formula[i:nextPos])
						i = nextPos
					}
					continue
				}
				out.WriteString(formula[i:endB])
				i = endB
				continue
			}
		}
		if (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c >= 0x80 {
			prevOK := i == 0
			if !prevOK {
				pc := formula[i-1]
				prevOK = !((pc >= 'A' && pc <= 'Z') || (pc >= 'a' && pc <= 'z') || (pc >= '0' && pc <= '9') || pc == '_' || pc == '.' || pc == '!' || pc == ']')
			}
			if prevOK {
				if prefEnd, _, okP := xlsxScanUnquotedSheetPrefixAt(formula, i, false); okP {
					sName := formula[i : prefEnd-1]
					i = prefEnd
					if xlsxSheetSpecMatchesTarget(sName, targetSheetName, rctx) {
						if shifted, nextPos, ok, isEmptyRng := xlsxTplTryRewriteRefToken(formula, i, tplStart, tplEnd, count, true, belowOnly, rctx); ok {
							if shifted == xlsxErrRef {
								i = writeEmptyRef(nextPos, isEmptyRng)
							} else {
								out.WriteString(sName)
								out.WriteByte('!')
								out.WriteString(shifted)
								i = nextPos
							}
							continue
						}
					} else {
						if _, nextPos, ok, _ := xlsxTplTryRewriteRefToken(formula, i, tplStart, tplEnd, count, true, belowOnly, rctx); ok {
							out.WriteString(sName)
							out.WriteByte('!')
							out.WriteString(formula[i:nextPos])
							i = nextPos
							continue
						}
					}
					out.WriteString(sName)
					out.WriteByte('!')
					continue
				}
			}
		}
		if sameSheet && (c == '$' || (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9')) {
			prevOK := i == 0
			if !prevOK {
				pc := formula[i-1]
				prevOK = !((pc >= 'A' && pc <= 'Z') || (pc >= 'a' && pc <= 'z') || (pc >= '0' && pc <= '9') || pc == '_' || pc == '.' || pc == '!' || pc == ']')
			}
			if prevOK {
				if shifted, nextPos, ok, isEmptyRng := xlsxTplTryRewriteRefToken(formula, i, tplStart, tplEnd, count, false, belowOnly, rctx); ok {
					if shifted == xlsxErrRef {
						i = writeEmptyRef(nextPos, isEmptyRng)
					} else {
						out.WriteString(shifted)
						i = nextPos
					}
					continue
				}
			}
		}
		out.WriteByte(c)
		i++
	}
	return out.String()
}

// xlsxTplRewriteChartFormula 按模板展开规则重写图表引用公式（若被删空为#REF!则清空避免非法图表公式）
// 入参: expr 原始图表公式, curSheetName 图表所在工作表名, targetSheetName 展开目标工作表名, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, count 记录条数, ctx 引用改写上下文
// 返回: string 重写后的图表公式, bool 是否发生变化
func xlsxTplRewriteChartFormula(expr, curSheetName, targetSheetName string, tplStart, tplEnd, count int, ctx *xlsxRefRewriteCtx) (string, bool) {
	if expr == "" {
		return "", false
	}
	nf := xlsxTplRewriteFormula(expr, curSheetName, targetSheetName, tplStart, tplEnd, count, false, false, ctx)
	if nf == expr {
		return expr, false
	}
	if strings.Contains(nf, xlsxErrRef) {
		return "", true
	}
	return nf, true
}

// xlsxTplRewriteChartForExpand 同步更新单个Chart对象的标题与全部系列公式并在变更时清空缓存原始XML
// 入参: ch 目标图表指针, curSheetName 图表所在工作表名, targetSheetName 展开目标工作表名, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, count 记录条数, ctx 引用改写上下文
func xlsxTplRewriteChartForExpand(ch *Chart, curSheetName, targetSheetName string, tplStart, tplEnd, count int, ctx *xlsxRefRewriteCtx) {
	if ch == nil {
		return
	}
	changed := false
	if ch.TitleFormula != "" {
		if nf, chg := xlsxTplRewriteChartFormula(ch.TitleFormula, curSheetName, targetSheetName, tplStart, tplEnd, count, ctx); chg {
			ch.TitleFormula = nf
			changed = true
		}
	}
	for si := range ch.Series {
		ser := &ch.Series[si]
		if ser.NameFormula != "" {
			if nf, chg := xlsxTplRewriteChartFormula(ser.NameFormula, curSheetName, targetSheetName, tplStart, tplEnd, count, ctx); chg {
				ser.NameFormula = nf
				if nf == "" {
					ser.Name = ""
				}
				changed = true
			}
		}
		if ser.CategoryFormula != "" {
			if nf, chg := xlsxTplRewriteChartFormula(ser.CategoryFormula, curSheetName, targetSheetName, tplStart, tplEnd, count, ctx); chg {
				ser.CategoryFormula = nf
				if nf == "" {
					ser.Categories = nil
					ser.CategoryLevels = nil
				}
				changed = true
			}
		}
		if ser.ValueFormula != "" {
			if nf, chg := xlsxTplRewriteChartFormula(ser.ValueFormula, curSheetName, targetSheetName, tplStart, tplEnd, count, ctx); chg {
				ser.ValueFormula = nf
				if nf == "" {
					ser.Values = nil
				}
				changed = true
			}
		}
		if ser.XFormula != "" {
			if nf, chg := xlsxTplRewriteChartFormula(ser.XFormula, curSheetName, targetSheetName, tplStart, tplEnd, count, ctx); chg {
				ser.XFormula = nf
				if nf == "" {
					ser.XValues = nil
				}
				changed = true
			}
		}
		if ser.BubbleFormula != "" {
			if nf, chg := xlsxTplRewriteChartFormula(ser.BubbleFormula, curSheetName, targetSheetName, tplStart, tplEnd, count, ctx); chg {
				ser.BubbleFormula = nf
				if nf == "" {
					ser.BubbleSizes = nil
				}
				changed = true
			}
		}
		if ser.DataLabelsRange != "" {
			if nf, chg := xlsxTplRewriteChartFormula(ser.DataLabelsRange, curSheetName, targetSheetName, tplStart, tplEnd, count, ctx); chg {
				ser.DataLabelsRange = nf
				if nf == "" {
					ser.CustomDataLabels = nil
				}
				changed = true
			}
		}
		for ei := range ser.ErrorBars {
			if ser.ErrorBars[ei].PlusFormula != "" {
				if nf, chg := xlsxTplRewriteChartFormula(ser.ErrorBars[ei].PlusFormula, curSheetName, targetSheetName, tplStart, tplEnd, count, ctx); chg {
					ser.ErrorBars[ei].PlusFormula = nf
					if nf == "" {
						ser.ErrorBars[ei].Plus = nil
					}
					changed = true
				}
			}
			if ser.ErrorBars[ei].MinusFormula != "" {
				if nf, chg := xlsxTplRewriteChartFormula(ser.ErrorBars[ei].MinusFormula, curSheetName, targetSheetName, tplStart, tplEnd, count, ctx); chg {
					ser.ErrorBars[ei].MinusFormula = nf
					if nf == "" {
						ser.ErrorBars[ei].Minus = nil
					}
					changed = true
				}
			}
		}
	}
	if changed {
		ch.RawXML = nil
		ch.RawExtXML = nil
		ch.ExternalWorkbook = nil
	}
}

// xlsxTplAdjustSortState 按模板区域展开语义同步更新排序状态及各排序键范围
// 入参: ss 排序状态指针, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, count 记录条数
// 返回: *SheetSortState 更新后的排序状态指针
func xlsxTplAdjustSortState(ss *SheetSortState, tplStart, tplEnd, count int) *SheetSortState {
	if ss == nil {
		return nil
	}
	if ss.Ref != "" {
		nr, ok := xlsxTplAdjustRangeRefText(ss.Ref, tplStart, tplEnd, count)
		if !ok {
			return nil
		}
		ss.Ref = nr
	}
	if len(ss.Conditions) > 0 {
		kept := ss.Conditions[:0]
		for _, cond := range ss.Conditions {
			if cond.Ref != "" {
				nr, ok := xlsxTplAdjustRangeRefText(cond.Ref, tplStart, tplEnd, count)
				if !ok {
					continue
				}
				cond.Ref = nr
			}
			kept = append(kept, cond)
		}
		ss.Conditions = kept
	}
	return ss
}

// xlsxTplAllocCommentGUID 为复制出的现代对话式批注分配工作簿内全局唯一的GUID标识
// 入参: used 已占用批注ID集合, seq 递增序号指针
// 返回: string 新的全局唯一对话式批注GUID
func xlsxTplAllocCommentGUID(used map[string]bool, seq *int64) string {
	for {
		*seq++
		id := fmt.Sprintf("{%08X-0000-4000-8000-%012X}", uint32(*seq>>32), uint64(*seq)&0xFFFFFFFFFFFF)
		up := strings.ToUpper(id)
		if !used[up] {
			used[up] = true
			return id
		}
	}
}

// xlsxTplSnapshotTemplateRows 在行位移前深拷贝模板主体行的全部单元格、共享公式展开结果与行级属性
// 入参: s 目标工作表, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, masters 工作表共享公式主格映射
// 返回: []xlsxTplRowSnap 模板主体行快照切片
func xlsxTplSnapshotTemplateRows(s *Sheet, tplStart, tplEnd int, masters map[int]xlsxSharedFormulaMaster) []xlsxTplRowSnap {
	span := tplEnd - tplStart + 1
	snaps := make([]xlsxTplRowSnap, span)
	for rel := 0; rel < span; rel++ {
		r := tplStart + rel
		snap := xlsxTplRowSnap{relRow: rel}
		if cols := s.Rows[r]; len(cols) > 0 {
			snap.cells = make(map[int]Cell, len(cols))
			for c, cell := range cols {
				if cell.IsSpill {
					continue
				}
				cp := xlsxCloneCell(cell)
				resolved, wasShared := xlsxResolveSharedCellFormula(masters, r, c, cp)
				if resolved != "" {
					ext := cp.ensureExtra()
					ext.Formula = resolved
					if wasShared {
						ext.FormulaType = ""
						ext.FormulaRef = ""
						ext.FormulaSharedIndex = -1
						ext.sharedShiftedFormula = ""
					}
				}
				snap.cells[c] = cp
			}
		}
		if h, ok := s.RowHeights[r]; ok {
			snap.height = h
			snap.hasHeight = true
		}
		snap.customHeight = s.CustomRowHeights[r]
		snap.autoHeight = s.autoRowHeights[r]
		if v, ok := s.HiddenRows[r]; ok {
			snap.hidden = v
			snap.hasHidden = true
		}
		snap.filterHidden = s.filterHiddenRows[r]
		snap.explicitHid = s.explicitRowHidden[r]
		snap.collapsed = s.CollapsedRows[r]
		if lv, ok := s.RowOutlineLevels[r]; ok {
			snap.outline = lv
			snap.hasOutline = true
		}
		if st := s.RowStyles[r]; st != nil {
			snap.style = st.Clone()
		}
		snaps[rel] = snap
	}
	return snaps
}

// xlsxTplDeleteControlRow 安全删除独立控制行并联动清理受影响的图表缓存原始XML
// 入参: s 目标工作表, row 待删除的零基行号
func xlsxTplDeleteControlRow(s *Sheet, row int) {
	if s == nil || row < 0 {
		return
	}
	s.shiftAxisMetadata(true, row, -1)
	if s.wb != nil {
		for _, sh := range s.wb.Sheets {
			if sh == nil {
				continue
			}
			for ci := range sh.Charts {
				if sh.Charts[ci].Chart != nil {
					sh.Charts[ci].Chart.RawXML = nil
					sh.Charts[ci].Chart.RawExtXML = nil
					sh.Charts[ci].Chart.ExternalWorkbook = nil
				}
			}
		}
	}
}

// xlsxTplExpandRegion 执行单个归一化模板区域[tplStart,tplEnd]按records展开、全链路坐标联动与逐记录数据填充
// 入参: ctx 取消上下文, s 目标工作表, tplStart 模板起始零基行号, tplEnd 模板结束零基行号, loopName 循环区名称, records 记录切片, rootScope 根作用域, opt 模板配置
// 返回: int 本次展开产生的净行位移, error 上下文取消错误
func xlsxTplExpandRegion(ctx context.Context, s *Sheet, tplStart, tplEnd int, loopName string, records []any, rootScope *xlsxTplScope, opt WorkbookTemplateOptions) (int, error) {
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	span := tplEnd - tplStart + 1
	count := len(records)
	if span <= 0 {
		return 0, nil
	}
	delta := (count - 1) * span
	s.invalidateSharedIndex()
	origMaxR, origMaxC := xlsxSheetDataBounds(s)
	rewriteCtx := xlsxBuildRefRewriteCtx(s.wb, s, origMaxR, origMaxC, true)
	targetName := s.Name
	selfMasters := xlsxCollectSharedFormulaMasters(s)
	snaps := xlsxTplSnapshotTemplateRows(s, tplStart, tplEnd, selfMasters)
	var tplComments []SheetComment
	if len(s.Comments) > 0 {
		for _, cm := range s.Comments {
			if cm.Row >= tplStart && cm.Row <= tplEnd {
				tplComments = append(tplComments, xlsxCloneSheetComment(cm))
			}
		}
	}
	if delta != 0 {
		shiftRowMapFloat := func(m map[int]float64) map[int]float64 {
			if len(m) == 0 {
				return m
			}
			nm := make(map[int]float64, len(m)+max(0, delta))
			for r, v := range m {
				if r < tplStart {
					nm[r] = v
				} else if r > tplEnd {
					nm[r+delta] = v
				}
			}
			return nm
		}
		shiftRowMapBool := func(m map[int]bool) map[int]bool {
			if len(m) == 0 {
				return m
			}
			nm := make(map[int]bool, len(m)+max(0, delta))
			for r, v := range m {
				if r < tplStart {
					nm[r] = v
				} else if r > tplEnd {
					nm[r+delta] = v
				}
			}
			return nm
		}
		shiftRowMapInt := func(m map[int]int) map[int]int {
			if len(m) == 0 {
				return m
			}
			nm := make(map[int]int, len(m)+max(0, delta))
			for r, v := range m {
				if r < tplStart {
					nm[r] = v
				} else if r > tplEnd {
					nm[r+delta] = v
				}
			}
			return nm
		}
		shiftRowMapStyle := func(m map[int]*CellStyle) map[int]*CellStyle {
			if len(m) == 0 {
				return m
			}
			nm := make(map[int]*CellStyle, len(m)+max(0, delta))
			for r, v := range m {
				if r < tplStart {
					nm[r] = v
				} else if r > tplEnd {
					nm[r+delta] = v
				}
			}
			return nm
		}
		nextRows := make(map[int]map[int]Cell, len(s.Rows)+max(0, delta))
		for r, cols := range s.Rows {
			if r >= tplStart && r <= tplEnd {
				continue
			}
			dstR := r
			if r > tplEnd {
				dstR = r + delta
			}
			newCols := make(map[int]Cell, len(cols))
			for c, cell := range cols {
				if cell.IsSpill {
					continue
				}
				resolved, wasShared := xlsxResolveSharedCellFormula(selfMasters, r, c, cell)
				if resolved != "" {
					ext := cell.ensureExtra()
					ext.Formula = xlsxTplRewriteFormula(resolved, targetName, targetName, tplStart, tplEnd, count, false, true, rewriteCtx)
					if wasShared {
						ext.FormulaType = ""
						ext.FormulaRef = ""
						ext.FormulaSharedIndex = -1
						ext.sharedShiftedFormula = ""
					}
				}
				if cell.Extra != nil {
					if cell.Extra.LinkLocation != "" {
						cell.Extra.LinkLocation = xlsxTplRewriteFormula(cell.Extra.LinkLocation, targetName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
					}
					if cell.Extra.SpillRef != "" {
						cell.Extra.SpillRef = ""
						if cell.DynamicArray {
							cell.Extra.FormulaRef = ""
						}
					} else if cell.Extra.FormulaRef != "" {
						if m, ok := xlsxParseRangeRef(cell.Extra.FormulaRef); ok {
							if adj, valid := xlsxTplAdjustCellRange(m, tplStart, tplEnd, count); valid {
								cell.Extra.FormulaRef = xlsxFormatRangeRef(adj)
							} else {
								cell.Extra.FormulaRef = ""
							}
						}
					}
				}
				newCols[c] = cell
			}
			if len(newCols) > 0 {
				nextRows[dstR] = newCols
			}
		}
		s.Rows = nextRows
		s.RowHeights = shiftRowMapFloat(s.RowHeights)
		s.CustomRowHeights = shiftRowMapBool(s.CustomRowHeights)
		s.autoRowHeights = shiftRowMapBool(s.autoRowHeights)
		s.HiddenRows = shiftRowMapBool(s.HiddenRows)
		s.filterHiddenRows = shiftRowMapBool(s.filterHiddenRows)
		s.explicitRowHidden = shiftRowMapBool(s.explicitRowHidden)
		s.CollapsedRows = shiftRowMapBool(s.CollapsedRows)
		s.RowOutlineLevels = shiftRowMapInt(s.RowOutlineLevels)
		s.RowStyles = shiftRowMapStyle(s.RowStyles)
		if len(s.RowBreaks) > 0 {
			kept := make([]SheetPageBreak, 0, len(s.RowBreaks))
			for _, b := range s.RowBreaks {
				if b.ID <= 0 {
					continue
				}
				if b.ID <= tplStart {
					kept = append(kept, b)
				} else if b.ID > tplEnd {
					nid := b.ID + delta
					if nid > 0 {
						b.ID = nid
						kept = append(kept, b)
					}
				} else if count > 0 {
					for recIdx := 0; recIdx < count; recIdx++ {
						nb := b
						nb.ID = b.ID + recIdx*span
						kept = append(kept, nb)
					}
				}
			}
			s.RowBreaks = kept
		}
		if len(s.ColBreaks) > 0 {
			kept := s.ColBreaks[:0]
			for _, b := range s.ColBreaks {
				if b.Min > 0 || (b.hasMax && b.Max < xlsxMaxRowIdx) {
					hi := b.Max
					if !b.hasMax && hi <= 0 {
						hi = max(s.MaxRow, xlsxMaxRowIdx)
					}
					if n0, n1, valid := xlsxTplAdjustRowRange(b.Min, hi, tplStart, tplEnd, count); valid {
						b.Min = n0
						b.Max = n1
						kept = append(kept, b)
					}
				} else {
					kept = append(kept, b)
				}
			}
			s.ColBreaks = kept
		}
		if rStart, rEnd, ok := xlsxParseRepeatRows(s.PageSetup.RepeatRows); ok {
			if r0, r1, valid := xlsxTplAdjustRowRange(rStart, rEnd, tplStart, tplEnd, count); valid {
				s.PageSetup.RepeatRows = xlsxFormatRepeatRows(r0, r1)
			} else {
				s.PageSetup.RepeatRows = ""
			}
		}
		if s.Pane != nil {
			isFrozen := strings.EqualFold(s.Pane.State, "frozen") || strings.EqualFold(s.Pane.State, "frozenSplit")
			if isFrozen && s.Pane.YSplit > 0 {
				ys := int(math.Round(s.Pane.YSplit))
				if delta > 0 && tplEnd < ys {
					ys += delta
				} else if delta < 0 {
					if tplEnd < ys {
						ys += delta
					} else if tplStart < ys {
						ys = tplStart
					}
				}
				if ys < 0 {
					ys = 0
				}
				s.Pane.YSplit = float64(ys)
				if s.Pane.XSplit == 0 && s.Pane.YSplit == 0 {
					s.Pane = nil
				} else {
					s.Pane.TopLeftCell = xlsxFormatCellRef(int(math.Round(s.Pane.YSplit)), int(math.Round(s.Pane.XSplit)))
				}
			} else if !isFrozen && s.Pane.TopLeftCell != "" {
				if tr, tc, ok := xlsxParseCellRef(s.Pane.TopLeftCell); ok {
					if nr, ok2 := xlsxTplAdjustSingleRow(tr, tplStart, tplEnd, count); ok2 {
						s.Pane.TopLeftCell = xlsxFormatCellRef(nr, tc)
					}
				}
			}
		}
		if len(s.Merges) > 0 {
			nextMerges := make([]CellRange, 0, len(s.Merges))
			for _, m := range s.Merges {
				if m.EndRow < tplStart {
					nextMerges = append(nextMerges, m)
					continue
				}
				if m.StartRow > tplEnd {
					m.StartRow += delta
					m.EndRow += delta
					nextMerges = append(nextMerges, m)
					continue
				}
				if m.StartRow >= tplStart && m.EndRow <= tplEnd {
					for recIdx := 0; recIdx < count; recIdx++ {
						cm := m
						cm.StartRow += recIdx * span
						cm.EndRow += recIdx * span
						nextMerges = append(nextMerges, cm)
					}
					continue
				}
				if adj, ok := xlsxTplAdjustCellRange(m, tplStart, tplEnd, count); ok && (adj.EndRow > adj.StartRow || adj.EndCol > adj.StartCol) {
					nextMerges = append(nextMerges, adj)
				}
			}
			s.Merges = nextMerges
		}
		if len(s.rangeHyperlinks) > 0 {
			kept := s.rangeHyperlinks[:0]
			for _, hl := range s.rangeHyperlinks {
				if adj, ok := xlsxTplAdjustCellRange(hl.rng, tplStart, tplEnd, count); ok {
					hl.rng = adj
					if hl.location != "" {
						hl.location = xlsxTplRewriteFormula(hl.location, targetName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
					}
					kept = append(kept, hl)
				}
			}
			s.rangeHyperlinks = kept
		}
		if len(s.ConditionalFormats) > 0 {
			kept := s.ConditionalFormats[:0]
			for _, cf := range s.ConditionalFormats {
				sq, rngs, ok := xlsxTplAdjustSqRef(cf.RangeRef, cf.Ranges, tplStart, tplEnd, count)
				if !ok {
					continue
				}
				cf.RangeRef = sq
				cf.Ranges = rngs
				for ri := range cf.Rules {
					for fi := range cf.Rules[ri].Formulas {
						cf.Rules[ri].Formulas[fi] = xlsxTplRewriteFormula(cf.Rules[ri].Formulas[fi], targetName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
					}
					for vi := range cf.Rules[ri].Values {
						if strings.EqualFold(cf.Rules[ri].Values[vi].Type, "formula") && cf.Rules[ri].Values[vi].Value != "" {
							cf.Rules[ri].Values[vi].Value = xlsxTplRewriteFormula(cf.Rules[ri].Values[vi].Value, targetName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
						}
					}
				}
				kept = append(kept, cf)
			}
			s.ConditionalFormats = kept
		}
		if len(s.DataValidations) > 0 {
			kept := s.DataValidations[:0]
			for _, dv := range s.DataValidations {
				sq, rngs, ok := xlsxTplAdjustSqRef(dv.RangeRef, dv.Ranges, tplStart, tplEnd, count)
				if !ok {
					continue
				}
				dv.RangeRef = sq
				dv.Ranges = rngs
				if dv.Formula1 != "" {
					dv.Formula1 = xlsxTplRewriteFormula(dv.Formula1, targetName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
				}
				if dv.Formula2 != "" {
					dv.Formula2 = xlsxTplRewriteFormula(dv.Formula2, targetName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
				}
				kept = append(kept, dv)
			}
			s.DataValidations = kept
		}
		if len(s.Tables) > 0 {
			kept := s.Tables[:0]
			for _, tbl := range s.Tables {
				adj, ok := xlsxTplAdjustCellRange(tbl.Ref, tplStart, tplEnd, count)
				if !ok {
					continue
				}
				hdrRows := max(0, tbl.HeaderRowCount)
				totRows := max(0, tbl.TotalsRowCount)
				if adj.EndRow-totRows < adj.StartRow+hdrRows {
					continue
				}
				tbl.Ref = adj
				tbl.origSnapshot = nil
				tbl.origPartPath = ""
				if tbl.AutoFilter != nil {
					afEndRow := adj.EndRow
					if totRows > 0 && afEndRow-totRows >= adj.StartRow {
						afEndRow -= totRows
					}
					tbl.AutoFilter.Ref = xlsxFormatRangeRef(CellRange{
						StartRow: adj.StartRow,
						StartCol: adj.StartCol,
						EndRow:   afEndRow,
						EndCol:   adj.EndCol,
					})
					tbl.AutoFilter.SortState = xlsxTplAdjustSortState(tbl.AutoFilter.SortState, tplStart, tplEnd, count)
				}
				tbl.SortState = xlsxTplAdjustSortState(tbl.SortState, tplStart, tplEnd, count)
				for ci := range tbl.Columns {
					if tbl.Columns[ci].CalculatedColumnFormula != "" {
						tbl.Columns[ci].CalculatedColumnFormula = xlsxTplRewriteFormula(tbl.Columns[ci].CalculatedColumnFormula, targetName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
					}
					if tbl.Columns[ci].TotalsRowFormula != "" {
						tbl.Columns[ci].TotalsRowFormula = xlsxTplRewriteFormula(tbl.Columns[ci].TotalsRowFormula, targetName, targetName, tplStart, tplEnd, count, false, true, rewriteCtx)
					}
				}
				kept = append(kept, tbl)
			}
			s.Tables = kept
		}
		if s.AutoFilter != nil && s.AutoFilter.Ref != "" {
			if nr, ok := xlsxTplAdjustRangeRefText(s.AutoFilter.Ref, tplStart, tplEnd, count); ok {
				s.AutoFilter.Ref = nr
				s.AutoFilter.SortState = xlsxTplAdjustSortState(s.AutoFilter.SortState, tplStart, tplEnd, count)
			} else {
				s.AutoFilter = nil
			}
		}
		s.SortState = xlsxTplAdjustSortState(s.SortState, tplStart, tplEnd, count)
		if len(s.ProtectedRanges) > 0 {
			kept := s.ProtectedRanges[:0]
			for _, pr := range s.ProtectedRanges {
				if sq, rngs, ok := xlsxTplAdjustSqRef(pr.RangeRef, pr.Ranges, tplStart, tplEnd, count); ok {
					pr.RangeRef = sq
					pr.Ranges = rngs
					kept = append(kept, pr)
				}
			}
			s.ProtectedRanges = kept
		}
		if len(s.Scenarios) > 0 || s.ScenariosRangeRef != "" {
			if s.ScenariosRangeRef != "" {
				if sq, _, ok := xlsxTplAdjustSqRef(s.ScenariosRangeRef, nil, tplStart, tplEnd, count); ok {
					s.ScenariosRangeRef = sq
				} else {
					s.ScenariosRangeRef = ""
				}
			}
			for si := range s.Scenarios {
				keptIC := s.Scenarios[si].InputCells[:0]
				for _, ic := range s.Scenarios[si].InputCells {
					if r, c, ok := xlsxParseCellRef(ic.Ref); ok {
						if nr, ok2 := xlsxTplAdjustSingleRow(r, tplStart, tplEnd, count); ok2 {
							ic.Ref = xlsxFormatCellRef(nr, c)
							keptIC = append(keptIC, ic)
						}
					} else {
						keptIC = append(keptIC, ic)
					}
				}
				s.Scenarios[si].InputCells = keptIC
			}
		}
		if len(s.IgnoredErrors) > 0 {
			kept := s.IgnoredErrors[:0]
			for _, ie := range s.IgnoredErrors {
				if sq, _, ok := xlsxTplAdjustSqRef(ie.RangeRef, nil, tplStart, tplEnd, count); ok {
					ie.RangeRef = sq
					kept = append(kept, ie)
				}
			}
			s.IgnoredErrors = kept
		}
		if len(s.PivotTables) > 0 {
			kept := s.PivotTables[:0]
			for _, pt := range s.PivotTables {
				if adj, ok := xlsxTplAdjustCellRange(pt.Location, tplStart, tplEnd, count); ok {
					pt.Location = adj
				} else {
					continue
				}
				if (pt.SourceSheet == "" || strings.EqualFold(pt.SourceSheet, targetName)) && pt.SourceRef != "" {
					if nr, ok := xlsxTplAdjustRangeRefText(pt.SourceRef, tplStart, tplEnd, count); ok {
						pt.SourceRef = nr
					}
				}
				kept = append(kept, pt)
			}
			s.PivotTables = kept
		}
		if len(s.PageSetup.PrintAreas) > 0 {
			kept := s.PageSetup.PrintAreas[:0]
			for _, pa := range s.PageSetup.PrintAreas {
				if adj, ok := xlsxTplAdjustCellRange(pa, tplStart, tplEnd, count); ok {
					kept = append(kept, adj)
				}
			}
			s.PageSetup.PrintAreas = kept
		}
		for i := range s.Images {
			xlsxTplAdjustAnchor(tplStart, tplEnd, count, &s.Images[i].FromRow, &s.Images[i].ToRow, s.Images[i].OneCell, s.Images[i].Absolute, s.Images[i].EditAs)
		}
		for i := range s.Shapes {
			xlsxTplAdjustAnchor(tplStart, tplEnd, count, &s.Shapes[i].FromRow, &s.Shapes[i].ToRow, s.Shapes[i].OneCell, s.Shapes[i].Absolute, s.Shapes[i].EditAs)
		}
		for i := range s.Charts {
			xlsxTplAdjustAnchor(tplStart, tplEnd, count, &s.Charts[i].FromRow, &s.Charts[i].ToRow, s.Charts[i].OneCell, s.Charts[i].Absolute, s.Charts[i].EditAs)
			xlsxTplRewriteChartForExpand(s.Charts[i].Chart, targetName, targetName, tplStart, tplEnd, count, rewriteCtx)
		}
		for i := range s.drawings {
			xlsxTplAdjustAnchor(tplStart, tplEnd, count, &s.drawings[i].fromRow, &s.drawings[i].toRow, s.drawings[i].anchorMode == 1, s.drawings[i].anchorMode == 2, s.drawings[i].editAs)
		}
		for i := range s.Slicers {
			xlsxTplAdjustAnchor(tplStart, tplEnd, count, &s.Slicers[i].FromRow, &s.Slicers[i].ToRow, s.Slicers[i].OneCell, s.Slicers[i].Absolute, s.Slicers[i].EditAs)
		}
		for i := range s.Timelines {
			xlsxTplAdjustAnchor(tplStart, tplEnd, count, &s.Timelines[i].FromRow, &s.Timelines[i].ToRow, s.Timelines[i].OneCell, s.Timelines[i].Absolute, s.Timelines[i].EditAs)
		}
		for i := range s.FormControls {
			xlsxTplAdjustAnchor(tplStart, tplEnd, count, &s.FormControls[i].FromRow, &s.FormControls[i].ToRow, false, false, "")
			if s.FormControls[i].LinkedCell != "" {
				s.FormControls[i].LinkedCell = xlsxTplRewriteFormula(s.FormControls[i].LinkedCell, targetName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
			}
			if s.FormControls[i].InputRange != "" {
				s.FormControls[i].InputRange = xlsxTplRewriteFormula(s.FormControls[i].InputRange, targetName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
			}
		}
		for i := range s.OLEObjects {
			if s.OLEObjects[i].HasAnchor {
				xlsxTplAdjustAnchor(tplStart, tplEnd, count, &s.OLEObjects[i].FromRow, &s.OLEObjects[i].ToRow, false, false, "")
			}
		}
		for i := range s.ActiveXControls {
			if s.ActiveXControls[i].HasAnchor {
				xlsxTplAdjustAnchor(tplStart, tplEnd, count, &s.ActiveXControls[i].FromRow, &s.ActiveXControls[i].ToRow, false, false, "")
			}
		}
		for gi := range s.SparklineGroups {
			keptSP := s.SparklineGroups[gi].Sparklines[:0]
			for _, sp := range s.SparklineGroups[gi].Sparklines {
				if r, c, ok := xlsxParseCellRef(sp.Location); ok {
					if nr, ok2 := xlsxTplAdjustSingleRow(r, tplStart, tplEnd, count); ok2 {
						sp.Location = xlsxFormatCellRef(nr, c)
					} else {
						continue
					}
				}
				if sp.Formula != "" {
					sp.Formula = xlsxTplRewriteFormula(sp.Formula, targetName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
				}
				keptSP = append(keptSP, sp)
			}
			s.SparklineGroups[gi].Sparklines = keptSP
			if s.SparklineGroups[gi].DateAxisFormula != "" {
				s.SparklineGroups[gi].DateAxisFormula = xlsxTplRewriteFormula(s.SparklineGroups[gi].DateAxisFormula, targetName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
			}
		}
		if s.wb != nil && targetName != "" {
			s.wb.CalcChain = nil
			s.wb.markFullDirty()
			for i := range s.wb.DefinedNames {
				if s.wb.DefinedNames[i].Formula != "" {
					curCtx := ""
					if s.wb.DefinedNames[i].HasLocalSheetID && s.wb.DefinedNames[i].LocalSheetID >= 0 && s.wb.DefinedNames[i].LocalSheetID < len(s.wb.Sheets) && s.wb.Sheets[s.wb.DefinedNames[i].LocalSheetID] != nil {
						curCtx = s.wb.Sheets[s.wb.DefinedNames[i].LocalSheetID].Name
					}
					s.wb.DefinedNames[i].Formula = xlsxTplRewriteFormula(s.wb.DefinedNames[i].Formula, curCtx, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
				}
			}
			for _, other := range s.wb.Sheets {
				if other == nil || other == s {
					continue
				}
				oName := other.Name
				otherMasters := xlsxCollectSharedFormulaMasters(other)
				for r, cols := range other.Rows {
					for c, cell := range cols {
						changed := false
						resolved, wasShared := xlsxResolveSharedCellFormula(otherMasters, r, c, cell)
						if resolved != "" {
							nf := xlsxTplRewriteFormula(resolved, oName, targetName, tplStart, tplEnd, count, false, true, rewriteCtx)
							if nf != resolved {
								ext := cell.ensureExtra()
								ext.Formula = nf
								if wasShared {
									ext.FormulaType = ""
									ext.FormulaRef = ""
									ext.FormulaSharedIndex = -1
									ext.sharedShiftedFormula = ""
								}
								changed = true
							}
						}
						if cell.linkLocation() != "" {
							nl := xlsxTplRewriteFormula(cell.linkLocation(), oName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
							if nl != cell.linkLocation() {
								cell.ensureExtra().LinkLocation = nl
								changed = true
							}
						}
						if changed {
							cols[c] = cell
						}
					}
				}
				for fci := range other.FormControls {
					if other.FormControls[fci].LinkedCell != "" {
						other.FormControls[fci].LinkedCell = xlsxTplRewriteFormula(other.FormControls[fci].LinkedCell, oName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
					}
					if other.FormControls[fci].InputRange != "" {
						other.FormControls[fci].InputRange = xlsxTplRewriteFormula(other.FormControls[fci].InputRange, oName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
					}
				}
				for ci := range other.ConditionalFormats {
					for ri := range other.ConditionalFormats[ci].Rules {
						for fi := range other.ConditionalFormats[ci].Rules[ri].Formulas {
							other.ConditionalFormats[ci].Rules[ri].Formulas[fi] = xlsxTplRewriteFormula(other.ConditionalFormats[ci].Rules[ri].Formulas[fi], oName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
						}
						for vi := range other.ConditionalFormats[ci].Rules[ri].Values {
							if strings.EqualFold(other.ConditionalFormats[ci].Rules[ri].Values[vi].Type, "formula") && other.ConditionalFormats[ci].Rules[ri].Values[vi].Value != "" {
								other.ConditionalFormats[ci].Rules[ri].Values[vi].Value = xlsxTplRewriteFormula(other.ConditionalFormats[ci].Rules[ri].Values[vi].Value, oName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
							}
						}
					}
				}
				for di := range other.DataValidations {
					if other.DataValidations[di].Formula1 != "" {
						other.DataValidations[di].Formula1 = xlsxTplRewriteFormula(other.DataValidations[di].Formula1, oName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
					}
					if other.DataValidations[di].Formula2 != "" {
						other.DataValidations[di].Formula2 = xlsxTplRewriteFormula(other.DataValidations[di].Formula2, oName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
					}
				}
				for gi := range other.SparklineGroups {
					for si := range other.SparklineGroups[gi].Sparklines {
						if other.SparklineGroups[gi].Sparklines[si].Formula != "" {
							other.SparklineGroups[gi].Sparklines[si].Formula = xlsxTplRewriteFormula(other.SparklineGroups[gi].Sparklines[si].Formula, oName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
						}
					}
					if other.SparklineGroups[gi].DateAxisFormula != "" {
						other.SparklineGroups[gi].DateAxisFormula = xlsxTplRewriteFormula(other.SparklineGroups[gi].DateAxisFormula, oName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
					}
				}
				for chi := range other.Charts {
					xlsxTplRewriteChartForExpand(other.Charts[chi].Chart, oName, targetName, tplStart, tplEnd, count, rewriteCtx)
				}
				for pi := range other.PivotTables {
					if strings.EqualFold(other.PivotTables[pi].SourceSheet, targetName) && other.PivotTables[pi].SourceRef != "" {
						if nr, ok := xlsxTplAdjustRangeRefText(other.PivotTables[pi].SourceRef, tplStart, tplEnd, count); ok {
							other.PivotTables[pi].SourceRef = nr
						}
					}
				}
				for hi := range other.rangeHyperlinks {
					if other.rangeHyperlinks[hi].location != "" {
						other.rangeHyperlinks[hi].location = xlsxTplRewriteFormula(other.rangeHyperlinks[hi].location, oName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
					}
				}
				for ti := range other.Tables {
					tblChanged := false
					for ci := range other.Tables[ti].Columns {
						if other.Tables[ti].Columns[ci].CalculatedColumnFormula != "" {
							nf := xlsxTplRewriteFormula(other.Tables[ti].Columns[ci].CalculatedColumnFormula, oName, targetName, tplStart, tplEnd, count, false, false, rewriteCtx)
							if nf != other.Tables[ti].Columns[ci].CalculatedColumnFormula {
								other.Tables[ti].Columns[ci].CalculatedColumnFormula = nf
								tblChanged = true
							}
						}
						if other.Tables[ti].Columns[ci].TotalsRowFormula != "" {
							nf := xlsxTplRewriteFormula(other.Tables[ti].Columns[ci].TotalsRowFormula, oName, targetName, tplStart, tplEnd, count, false, true, rewriteCtx)
							if nf != other.Tables[ti].Columns[ci].TotalsRowFormula {
								other.Tables[ti].Columns[ci].TotalsRowFormula = nf
								tblChanged = true
							}
						}
					}
					if tblChanged {
						other.Tables[ti].origSnapshot = nil
						other.Tables[ti].origPartPath = ""
					}
				}
			}
		}
	}
	if len(s.Comments) > 0 {
		var nextComments []SheetComment
		for _, cm := range s.Comments {
			if cm.Row >= tplStart && cm.Row <= tplEnd {
				continue
			}
			if delta != 0 {
				if cm.Row > tplEnd {
					cm.Row += delta
				}
				if cm.HasAnchor {
					xlsxTplAdjustAnchor(tplStart, tplEnd, count, &cm.FromRow, &cm.ToRow, false, false, "")
				}
			}
			nextComments = append(nextComments, cm)
		}
		usedIDs, maxSeq := xlsxCollectUsedCommentIDs(s)
		for recIdx := 0; recIdx < count; recIdx++ {
			recScope := &xlsxTplScope{
				parent:    rootScope,
				data:      records[recIdx],
				loopName:  loopName,
				hasLoop:   true,
				loopIndex: recIdx,
				loopCount: count,
			}
			idRemap := make(map[string]string)
			recStartIdx := len(nextComments)
			for _, tplCm := range tplComments {
				cm := xlsxCloneSheetComment(tplCm)
				cm.Row += recIdx * span
				if cm.HasAnchor {
					cm.FromRow += recIdx * span
					cm.ToRow += recIdx * span
				}
				if recIdx > 0 && cm.Threaded && cm.ID != "" {
					newID := xlsxTplAllocCommentGUID(usedIDs, &maxSeq)
					idRemap[strings.ToUpper(cm.ID)] = newID
					cm.ID = newID
				}
				xlsxTplFillComment(&cm, targetName, recScope, opt)
				nextComments = append(nextComments, cm)
			}
			if recIdx > 0 && len(idRemap) > 0 {
				for ci := recStartIdx; ci < len(nextComments); ci++ {
					if nextComments[ci].ParentID != "" {
						if mapped, ok := idRemap[strings.ToUpper(nextComments[ci].ParentID)]; ok {
							nextComments[ci].ParentID = mapped
						}
					}
				}
			}
		}
		s.Comments = nextComments
		if delta != 0 || len(tplComments) > 0 {
			s.vmlRaw = nil
		}
	}
	if s.Rows == nil && count > 0 {
		s.Rows = make(map[int]map[int]Cell)
	}
	for recIdx := 0; recIdx < count; recIdx++ {
		if err := ctx.Err(); err != nil {
			return delta, err
		}
		recScope := &xlsxTplScope{
			parent:    rootScope,
			data:      records[recIdx],
			loopName:  loopName,
			hasLoop:   true,
			loopIndex: recIdx,
			loopCount: count,
		}
		rowOff := recIdx * span
		for _, snap := range snaps {
			dstRow := tplStart + rowOff + snap.relRow
			if snap.hasHeight {
				if s.RowHeights == nil {
					s.RowHeights = make(map[int]float64)
				}
				s.RowHeights[dstRow] = snap.height
			}
			if snap.customHeight {
				if s.CustomRowHeights == nil {
					s.CustomRowHeights = make(map[int]bool)
				}
				s.CustomRowHeights[dstRow] = true
			}
			if snap.autoHeight {
				if s.autoRowHeights == nil {
					s.autoRowHeights = make(map[int]bool)
				}
				s.autoRowHeights[dstRow] = true
			}
			if snap.hasHidden {
				if s.HiddenRows == nil {
					s.HiddenRows = make(map[int]bool)
				}
				s.HiddenRows[dstRow] = snap.hidden
			}
			if snap.filterHidden {
				if s.filterHiddenRows == nil {
					s.filterHiddenRows = make(map[int]bool)
				}
				s.filterHiddenRows[dstRow] = true
			}
			if snap.explicitHid {
				if s.explicitRowHidden == nil {
					s.explicitRowHidden = make(map[int]bool)
				}
				s.explicitRowHidden[dstRow] = true
			}
			if snap.collapsed {
				if s.CollapsedRows == nil {
					s.CollapsedRows = make(map[int]bool)
				}
				s.CollapsedRows[dstRow] = true
			}
			if snap.hasOutline {
				if s.RowOutlineLevels == nil {
					s.RowOutlineLevels = make(map[int]int)
				}
				s.RowOutlineLevels[dstRow] = snap.outline
			}
			if snap.style != nil {
				if s.RowStyles == nil {
					s.RowStyles = make(map[int]*CellStyle)
				}
				s.RowStyles[dstRow] = snap.style.Clone()
			}
			if len(snap.cells) == 0 {
				continue
			}
			colKeys := xlsxSortedColKeys(snap.cells)
			for _, col := range colKeys {
				cp := xlsxCloneCell(snap.cells[col])
				if cp.formula() != "" {
					ext := cp.ensureExtra()
					baseFormula := ext.Formula
					if delta != 0 {
						baseFormula = xlsxTplRewriteFormula(baseFormula, targetName, targetName, tplStart, tplEnd, count, true, false, rewriteCtx)
					}
					if rowOff != 0 {
						baseFormula = xlsxShiftFormulaWithCtx(baseFormula, rowOff, 0, rewriteCtx)
					}
					ext.Formula = baseFormula
					ext.SpillRef = ""
					if cp.DynamicArray {
						ext.FormulaRef = ""
					} else if ext.FormulaRef != "" && rowOff != 0 {
						if rng, ok := xlsxParseRangeRef(ext.FormulaRef); ok {
							rng.StartRow += rowOff
							rng.EndRow += rowOff
							ext.FormulaRef = xlsxFormatRangeRef(rng)
						}
					}
					if ext.LinkLocation != "" && delta != 0 {
						ext.LinkLocation = xlsxTplRewriteFormula(ext.LinkLocation, targetName, targetName, tplStart, tplEnd, count, true, false, rewriteCtx)
					}
					s.SetCell(dstRow, col, cp)
					continue
				}
				if cp.linkLocation() != "" && delta != 0 {
					cp.ensureExtra().LinkLocation = xlsxTplRewriteFormula(cp.linkLocation(), targetName, targetName, tplStart, tplEnd, count, true, false, rewriteCtx)
				}
				s.SetCell(dstRow, col, cp)
				xlsxTplApplyCellTemplate(s, dstRow, col, cp, recScope, opt)
			}
		}
	}
	xlsxRecomputeSheetMaxBounds(s)
	return delta, nil
}

// xlsxTplFillComment 对单条传统或现代对话式批注执行文本或富文本占位符插值替换
// 入参: cm 批注指针, sheetName 所属工作表名, scope 当前作用域, opt 模板配置
func xlsxTplFillComment(cm *SheetComment, sheetName string, scope *xlsxTplScope, opt WorkbookTemplateOptions) {
	if cm == nil {
		return
	}
	plain := xlsxTplCommentPlainText(*cm)
	if plain == "" {
		return
	}
	repls, newPlain, changed := xlsxTplEvalTextTokens(plain, sheetName, cm.Row, cm.Col, scope, opt)
	if !changed {
		return
	}
	if len(cm.RichText) > 0 {
		newRuns, richPlain := xlsxTplReplaceRichRuns(cm.RichText, repls, len(opt.OpenDelim))
		cm.RichText = newRuns
		cm.Text = richPlain
		return
	}
	cm.Text = newPlain
}

// xlsxTplFillShapes 递归替换工作表矢量形状及子形状文本框中的占位符
// 入参: shapes 形状切片, sheetName 所属工作表名, scope 根作用域, opt 模板配置
func xlsxTplFillShapes(shapes []SheetShape, sheetName string, scope *xlsxTplScope, opt WorkbookTemplateOptions) {
	for i := range shapes {
		sh := &shapes[i]
		hasParas := len(sh.Paragraphs) > 0
		syncTextFromParas := false
		if hasParas {
			parasPlain := pptxParagraphsPlainText(sh.Paragraphs)
			if sh.Text == "" || sh.Text == parasPlain {
				syncTextFromParas = true
			}
		}
		if !syncTextFromParas && sh.Text != "" {
			if _, newText, changed := xlsxTplEvalTextTokens(sh.Text, sheetName, -1, -1, scope, opt); changed {
				sh.Text = newText
			}
		}
		parasChanged := false
		for pi := range sh.Paragraphs {
			runs := sh.Paragraphs[pi].Runs
			if len(runs) == 0 {
				continue
			}
			var sb strings.Builder
			for _, r := range runs {
				sb.WriteString(r.Text)
			}
			full := sb.String()
			if full == "" {
				continue
			}
			repls, _, changed := xlsxTplEvalTextTokens(full, sheetName, -1, -1, scope, opt)
			if !changed {
				continue
			}
			parasChanged = true
			type span struct {
				idx   int
				start int
				end   int
			}
			spans := make([]span, 0, len(runs))
			cur := 0
			for ri, r := range runs {
				spans = append(spans, span{idx: ri, start: cur, end: cur + len(r.Text)})
				cur += len(r.Text)
			}
			findRun := func(p int) int {
				for _, sp := range spans {
					if p >= sp.start && p < sp.end {
						return sp.idx
					}
				}
				return len(runs) - 1
			}
			var nextRuns []SlideRun
			var nextSrc []int
			appendPiece := func(ri int, txt string, replaced bool) {
				if txt == "" {
					return
				}
				if len(nextRuns) > 0 && nextSrc[len(nextSrc)-1] == ri {
					nextRuns[len(nextRuns)-1].Text += txt
					if replaced && nextRuns[len(nextRuns)-1].Math != nil {
						nextRuns[len(nextRuns)-1].Math = nil
					}
					return
				}
				cp := pptxTplCloneRun(runs[ri])
				cp.Text = txt
				if replaced && cp.Math != nil {
					cp.Math = nil
				}
				nextRuns = append(nextRuns, cp)
				nextSrc = append(nextSrc, ri)
			}
			appendRange := func(a, b int) {
				for a < b {
					ri := findRun(a)
					end := spans[ri].end
					if end > b {
						end = b
					}
					if end > a {
						appendPiece(ri, full[a:end], false)
						a = end
					} else {
						a++
					}
				}
			}
			last := 0
			for _, rep := range repls {
				if rep.start > last {
					appendRange(last, rep.start)
				}
				if rep.newText != "" {
					stylePos := rep.start
					if len(opt.OpenDelim) > 0 && rep.start+len(opt.OpenDelim) < rep.end {
						cand := rep.start + len(opt.OpenDelim)
						for cand < rep.end && (full[cand] == ' ' || full[cand] == '\t') {
							cand++
						}
						if cand < rep.end {
							stylePos = cand
						}
					}
					appendPiece(findRun(stylePos), rep.newText, true)
				}
				last = rep.end
			}
			if last < len(full) {
				appendRange(last, len(full))
			}
			if len(nextRuns) == 0 && len(runs) > 0 {
				emptyRun := pptxTplCloneRun(runs[0])
				emptyRun.Text = ""
				emptyRun.Math = nil
				nextRuns = []SlideRun{emptyRun}
			}
			sh.Paragraphs[pi].Runs = nextRuns
		}
		if syncTextFromParas && parasChanged {
			sh.Text = pptxParagraphsPlainText(sh.Paragraphs)
		}
		if len(sh.Children) > 0 {
			xlsxTplFillShapes(sh.Children, sheetName, scope, opt)
		}
	}
}

// xlsxTplRowInFilledRanges 判断指定零基行是否属于已完成循环展开的输出区间
// 入参: row 零基行号, ranges 已填充循环行区间切片
// 返回: bool 是否处于已填充循环输出区间内
func xlsxTplRowInFilledRanges(row int, ranges []xlsxTplFilledRange) bool {
	for _, rg := range ranges {
		if row >= rg.startRow && row <= rg.endRow {
			return true
		}
	}
	return false
}

// xlsxTplFillSheetScalars 替换单张工作表内非循环单元格、批注、页眉页脚、表格列名、图表标题系列名与矢量形状中的标量占位符
// 入参: ctx 取消上下文, s 目标工作表, rootScope 根作用域, opt 模板配置, filledRanges 已展开循环输出行区间切片
// 返回: error 上下文取消错误
func xlsxTplFillSheetScalars(ctx context.Context, s *Sheet, rootScope *xlsxTplScope, opt WorkbookTemplateOptions, filledRanges []xlsxTplFilledRange) error {
	if s == nil {
		return nil
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	for _, r := range xlsxSortedRowKeys(s.Rows) {
		if xlsxTplRowInFilledRanges(r, filledRanges) {
			continue
		}
		if err := ctx.Err(); err != nil {
			return err
		}
		cols := s.Rows[r]
		for _, c := range xlsxSortedColKeys(cols) {
			xlsxTplApplyCellTemplate(s, r, c, cols[c], rootScope, opt)
		}
	}
	for ti := range s.Tables {
		tbl := &s.Tables[ti]
		hasHeader := tbl.HeaderRowCount > 0
		hdrRow := tbl.Ref.StartRow
		usedColNames := make(map[string]bool, len(tbl.Columns))
		for ci := range tbl.Columns {
			hdrCol := tbl.Ref.StartCol + ci
			if hasHeader {
				if rowCells := s.Rows[hdrRow]; rowCells != nil {
					if hdrCell, exists := rowCells[hdrCol]; exists {
						if txt := xlsxCellSearchText(hdrCell); strings.TrimSpace(txt) != "" {
							usedColNames[strings.ToLower(txt)] = true
						}
						continue
					}
				}
			}
			if tbl.Columns[ci].Name != "" && len(xlsxTplScanTokens(tbl.Columns[ci].Name, opt.OpenDelim, opt.CloseDelim)) == 0 {
				usedColNames[strings.ToLower(tbl.Columns[ci].Name)] = true
			}
		}
		allocColName := func(base int) string {
			for n := base; ; n++ {
				cand := "Column" + strconv.Itoa(n)
				low := strings.ToLower(cand)
				if !usedColNames[low] {
					usedColNames[low] = true
					return cand
				}
			}
		}
		for ci := range tbl.Columns {
			hdrCol := tbl.Ref.StartCol + ci
			hasHdrCell := false
			var hdrCell Cell
			if hasHeader {
				if rowCells := s.Rows[hdrRow]; rowCells != nil {
					hdrCell, hasHdrCell = rowCells[hdrCol]
				}
			}
			if hasHdrCell {
				hdrText := xlsxCellSearchText(hdrCell)
				if strings.TrimSpace(hdrText) == "" {
					hdrText = allocColName(ci + 1)
				} else {
					usedColNames[strings.ToLower(hdrText)] = true
				}
				if tbl.Columns[ci].Name != hdrText {
					tbl.Columns[ci].Name = hdrText
					tbl.origSnapshot = nil
				}
			} else if tbl.Columns[ci].Name != "" {
				if _, v, chg := xlsxTplEvalTextTokens(tbl.Columns[ci].Name, s.Name, -1, -1, rootScope, opt); chg {
					if strings.TrimSpace(v) == "" {
						v = allocColName(ci + 1)
					} else {
						usedColNames[strings.ToLower(v)] = true
					}
					tbl.Columns[ci].Name = v
					tbl.origSnapshot = nil
				} else {
					usedColNames[strings.ToLower(tbl.Columns[ci].Name)] = true
				}
			}
			if tbl.Columns[ci].TotalsRowLabel != "" {
				if _, v, chg := xlsxTplEvalTextTokens(tbl.Columns[ci].TotalsRowLabel, s.Name, -1, -1, rootScope, opt); chg {
					tbl.Columns[ci].TotalsRowLabel = v
					tbl.origSnapshot = nil
				}
			}
		}
	}
	for i := range s.Comments {
		if xlsxTplRowInFilledRanges(s.Comments[i].Row, filledRanges) {
			continue
		}
		xlsxTplFillComment(&s.Comments[i], s.Name, rootScope, opt)
	}
	hf := &s.PageSetup.HeaderFooter
	if _, v, chg := xlsxTplEvalTextTokens(hf.OddHeader, s.Name, -1, -1, rootScope, opt); chg {
		hf.OddHeader = v
	}
	if _, v, chg := xlsxTplEvalTextTokens(hf.OddFooter, s.Name, -1, -1, rootScope, opt); chg {
		hf.OddFooter = v
	}
	if _, v, chg := xlsxTplEvalTextTokens(hf.EvenHeader, s.Name, -1, -1, rootScope, opt); chg {
		hf.EvenHeader = v
	}
	if _, v, chg := xlsxTplEvalTextTokens(hf.EvenFooter, s.Name, -1, -1, rootScope, opt); chg {
		hf.EvenFooter = v
	}
	if _, v, chg := xlsxTplEvalTextTokens(hf.FirstHeader, s.Name, -1, -1, rootScope, opt); chg {
		hf.FirstHeader = v
	}
	if _, v, chg := xlsxTplEvalTextTokens(hf.FirstFooter, s.Name, -1, -1, rootScope, opt); chg {
		hf.FirstFooter = v
	}
	for i := range s.Charts {
		ch := s.Charts[i].Chart
		if ch == nil {
			continue
		}
		chartChanged := false
		if len(ch.TitleRichText) > 0 {
			plain := xlsxTplChartRichPlainText(ch.TitleRichText)
			if len(xlsxTplScanTokens(plain, opt.OpenDelim, opt.CloseDelim)) > 0 {
				if repls, _, chg := xlsxTplEvalTextTokens(plain, s.Name, -1, -1, rootScope, opt); chg {
					newRuns, richPlain := xlsxTplReplaceChartRichRuns(ch.TitleRichText, repls, len(opt.OpenDelim))
					ch.TitleRichText = newRuns
					ch.Title = richPlain
					chartChanged = true
				}
			} else if ch.Title != "" {
				if _, v, chg := xlsxTplEvalTextTokens(ch.Title, s.Name, -1, -1, rootScope, opt); chg {
					ch.Title = v
					chartChanged = true
				}
			}
		} else if ch.Title != "" {
			if _, v, chg := xlsxTplEvalTextTokens(ch.Title, s.Name, -1, -1, rootScope, opt); chg {
				ch.Title = v
				chartChanged = true
			}
		}
		for si := range ch.Series {
			if ch.Series[si].Name != "" {
				if _, v, chg := xlsxTplEvalTextTokens(ch.Series[si].Name, s.Name, -1, -1, rootScope, opt); chg {
					ch.Series[si].Name = v
					chartChanged = true
				}
			}
		}
		if chartChanged {
			ch.RawXML = nil
			ch.RawExtXML = nil
			ch.ExternalWorkbook = nil
		}
	}
	if len(s.Shapes) > 0 {
		xlsxTplFillShapes(s.Shapes, s.Name, rootScope, opt)
	}
	return nil
}

// xlsxTplSanitizeSheetName 清理工作表名称中的Excel非法字符与首尾单引号（不实施31字符截断）
// 入参: name 替换占位符后的候选工作表名称
// 返回: string 清理非法字符与首尾单引号后的候选工作表名称
func xlsxTplSanitizeSheetName(name string) string {
	s := strings.TrimSpace(xlsxSheetNameReplacer.Replace(name))
	s = strings.Trim(s, "'")
	s = strings.TrimSpace(s)
	return s
}

// xlsxTplRenameSheets 按占位符替换全工作簿工作表名称并自动联动更新跨表公式与图表引用
// 入参: wb 目标工作簿, rootScope 根作用域, opt 模板配置
// 返回: error 工作表重名或非法名称错误
func xlsxTplRenameSheets(wb *Workbook, rootScope *xlsxTplScope, opt WorkbookTemplateOptions) error {
	for _, sh := range wb.Sheets {
		if sh == nil || sh.Name == "" {
			continue
		}
		oldName := sh.Name
		_, replaced, changed := xlsxTplEvalTextTokens(oldName, oldName, -1, -1, rootScope, opt)
		if !changed {
			continue
		}
		target := xlsxTplSanitizeSheetName(replaced)
		if target == "" {
			for idx := 1; ; idx++ {
				cand := "Sheet" + strconv.Itoa(idx)
				if wb.SheetIndex(cand) < 0 {
					target = cand
					break
				}
			}
		}
		if target == oldName {
			continue
		}
		if err := wb.RenameSheet(oldName, target); err != nil {
			return err
		}
		for _, other := range wb.Sheets {
			if other == nil {
				continue
			}
			for ci := range other.Charts {
				ch := other.Charts[ci].Chart
				if ch == nil {
					continue
				}
				if ch.TitleFormula != "" {
					if nf := xlsxRenameSheetInFormula(ch.TitleFormula, oldName, target); nf != ch.TitleFormula {
						ch.TitleFormula = nf
						ch.RawXML = nil
						ch.RawExtXML = nil
						ch.ExternalWorkbook = nil
					}
				}
			}
		}
	}
	return nil
}

// xlsxTplRefreshCharts 刷新全工作簿图表系列与标题公式缓存并清空过时RawXML与外部工作簿缓存
// 入参: wb 目标工作簿
// 返回: error 刷新错误
func xlsxTplRefreshCharts(wb *Workbook) error {
	if err := wb.RefreshChartCaches(); err != nil {
		return err
	}
	for _, sh := range wb.Sheets {
		if sh == nil {
			continue
		}
		for ci := range sh.Charts {
			ch := sh.Charts[ci].Chart
			if ch == nil {
				continue
			}
			hasFormula := ch.TitleFormula != ""
			if ch.TitleFormula != "" {
				if names, _, ok := xlsxEvalChartRefStrings(wb, sh, ch.TitleFormula); ok && len(names) > 0 {
					ch.Title = names[0]
				}
			}
			for si := range ch.Series {
				ser := &ch.Series[si]
				if ser.NameFormula != "" || ser.CategoryFormula != "" || ser.ValueFormula != "" || ser.XFormula != "" || ser.BubbleFormula != "" || ser.DataLabelsRange != "" {
					hasFormula = true
				}
				for ei := range ser.ErrorBars {
					if ser.ErrorBars[ei].PlusFormula != "" || ser.ErrorBars[ei].MinusFormula != "" {
						hasFormula = true
					}
				}
			}
			if hasFormula {
				ch.RawXML = nil
				ch.RawExtXML = nil
				ch.ExternalWorkbook = nil
			}
		}
	}
	return nil
}

// xlsxTplProcessSheet 在单张工作表上依次执行动态重复行区域展开与全工作表标量占位符填充
// 入参: ctx 取消上下文, s 目标工作表, rootScope 根作用域, opt 模板配置
// 返回: error 上下文取消错误
func xlsxTplProcessSheet(ctx context.Context, s *Sheet, rootScope *xlsxTplScope, opt WorkbookTemplateOptions) error {
	if s == nil {
		return nil
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	regions := xlsxTplDetectRegions(s, rootScope, opt)
	var filledRanges []xlsxTplFilledRange
	rowShift := 0
	for _, reg := range regions {
		if err := ctx.Err(); err != nil {
			return err
		}
		openRow := reg.openRow + rowShift
		closeRow := reg.closeRow + rowShift
		var records []any
		if reg.explicit {
			val, found := xlsxTplResolvePath(rootScope, reg.name)
			if !found {
				if opt.KeepUnmatched {
					continue
				}
				records = nil
			} else if val == nil {
				records = nil
			} else if sliceVal, isSlice := xlsxTplExtractSlice(val); isSlice {
				records = sliceVal
			} else {
				records = []any{val}
			}
		} else {
			val, found := xlsxTplResolvePath(rootScope, reg.name)
			if !found {
				continue
			}
			sliceVal, isSlice := xlsxTplExtractSlice(val)
			if !isSlice {
				continue
			}
			records = sliceVal
		}
		bodyStart := openRow
		bodyEnd := closeRow
		leadCut := 0
		tailCut := 0
		if reg.explicit {
			if openRow == closeRow {
				if cols := s.Rows[openRow]; cols != nil {
					if cell, ok := cols[reg.openCol]; ok {
						if stripped, chg := xlsxTplStripTokenFromCell(cell, reg.openRaw, opt.OpenDelim); chg {
							s.SetCell(openRow, reg.openCol, stripped)
						}
					}
					if cell, ok := s.Rows[closeRow][reg.closeCol]; ok {
						if stripped, chg := xlsxTplStripTokenFromCell(cell, reg.closeRaw, opt.OpenDelim); chg {
							s.SetCell(closeRow, reg.closeCol, stripped)
						}
					}
				}
			} else {
				tailIsCtrl := xlsxTplIsControlOnlyRow(s, closeRow, reg.closeCol, reg.closeRaw, opt.OpenDelim)
				leadIsCtrl := xlsxTplIsControlOnlyRow(s, openRow, reg.openCol, reg.openRaw, opt.OpenDelim)
				if tailIsCtrl {
					xlsxTplDeleteControlRow(s, closeRow)
					tailCut = 1
					bodyEnd = closeRow - 1
				} else if cols := s.Rows[closeRow]; cols != nil {
					if cell, ok := cols[reg.closeCol]; ok {
						if stripped, chg := xlsxTplStripTokenFromCell(cell, reg.closeRaw, opt.OpenDelim); chg {
							s.SetCell(closeRow, reg.closeCol, stripped)
						}
					}
				}
				if leadIsCtrl {
					xlsxTplDeleteControlRow(s, openRow)
					leadCut = 1
					bodyStart = openRow
					bodyEnd--
				} else if cols := s.Rows[openRow]; cols != nil {
					if cell, ok := cols[reg.openCol]; ok {
						if stripped, chg := xlsxTplStripTokenFromCell(cell, reg.openRaw, opt.OpenDelim); chg {
							s.SetCell(openRow, reg.openCol, stripped)
						}
					}
				}
			}
		}
		if bodyEnd < bodyStart {
			rowShift -= leadCut + tailCut
			continue
		}
		expandDelta, err := xlsxTplExpandRegion(ctx, s, bodyStart, bodyEnd, reg.name, records, rootScope, opt)
		if err != nil {
			return err
		}
		if len(records) > 0 {
			span := bodyEnd - bodyStart + 1
			filledRanges = append(filledRanges, xlsxTplFilledRange{
				startRow: bodyStart,
				endRow:   bodyStart + len(records)*span - 1,
			})
		}
		rowShift += expandDelta - leadCut - tailCut
	}
	return xlsxTplFillSheetScalars(ctx, s, rootScope, opt, filledRanges)
}

// TemplateFields 去重保序提取工作簿全部占位符字段名与循环区域名
// 入参: opts 可选模板配置项（如自定义起止定界符，多次传入取末项）
// 返回: []string 去重保序的字段名与循环区域名切片
func (wb *Workbook) TemplateFields(opts ...WorkbookTemplateOptions) []string {
	if wb == nil {
		return nil
	}
	opt := xlsxTplResolveOptions(opts)
	seen := make(map[string]bool)
	var out []string
	for _, sh := range wb.Sheets {
		xlsxTplCollectSheetFields(sh, opt, seen, &out)
	}
	return out
}

// FillTemplate 基于深拷贝副本按结构化数据填充工作簿模板并自动展开动态重复行区域与刷新公式图表缓存（SkipEvaluateFormulas为true时跳过公式重算与图表缓存刷新并置CalcProperties.FullCalcOnLoad为true）
// 入参: data 顶层标量与循环列表数据映射, opts 可选模板配置项（多次传入取末项）
// 返回: *Workbook 填充生成的新工作簿副本, error 参数、工作表重命名或公式求值错误
func (wb *Workbook) FillTemplate(data map[string]any, opts ...WorkbookTemplateOptions) (*Workbook, error) {
	return wb.FillTemplateContext(context.Background(), data, opts...)
}

// FillTemplateContext 携带上下文基于深拷贝副本按结构化数据填充工作簿模板并自动展开动态重复行区域与刷新公式图表缓存（SkipEvaluateFormulas为true时跳过公式重算与图表缓存刷新并置CalcProperties.FullCalcOnLoad为true）
// 入参: ctx 取消上下文，nil采用Background, data 顶层标量与循环列表数据映射, opts 可选模板配置项（多次传入取末项）
// 返回: *Workbook 填充生成的新工作簿副本, error 参数、取消、工作表重命名或公式求值错误
func (wb *Workbook) FillTemplateContext(ctx context.Context, data map[string]any, opts ...WorkbookTemplateOptions) (*Workbook, error) {
	if wb == nil {
		return nil, fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	opt := xlsxTplResolveOptions(opts)
	out := wb.Clone()
	if data == nil {
		data = map[string]any{}
	}
	rootScope := &xlsxTplScope{data: data}
	for _, sh := range out.Sheets {
		if err := xlsxTplProcessSheet(ctx, sh, rootScope, opt); err != nil {
			return nil, err
		}
	}
	if err := xlsxTplRenameSheets(out, rootScope, opt); err != nil {
		return nil, err
	}
	out.CalcChain = nil
	out.markFullDirty()
	if !opt.SkipEvaluateFormulas {
		if err := out.EvaluateFormulasContext(ctx, opt.EvalOptions...); err != nil {
			return nil, err
		}
		if err := xlsxTplRefreshCharts(out); err != nil {
			return nil, err
		}
	} else {
		if out.CalcProperties == nil {
			out.CalcProperties = &WorkbookCalcProperties{FullCalcOnLoad: true}
		} else {
			out.CalcProperties.FullCalcOnLoad = true
		}
	}
	return out, nil
}
