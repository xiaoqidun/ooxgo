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
	"math/rand/v2"
	"reflect"
	"sort"
	"strconv"
	"strings"
	"time"
)

// 单变量求解默认迭代上限与收敛容差常量
const (
	xlsxGoalSeekDefaultMaxIter = 100
	xlsxGoalSeekDefaultTol     = 1e-6
)

// GoalSeekOptions 配置Workbook.GoalSeek单变量求解器行为
type GoalSeekOptions struct {
	MaxIterations int
	Tolerance     float64
	InitialGuess  *float64
	MinValue      *float64
	MaxValue      *float64
	EvalOptions   []EvalOption
}

// WorkbookSanitizeOptions 配置Workbook.InspectAndSanitize文档检查器的单项清理开关；RemoveHiddenRowsCols清理隐藏行列（含自动筛选隐藏行）单元格内容与样式，RemoveCustomXML清理工作表自定义属性、查询表及源包customXml/部件，RemovePrinterSettings清理源包xl/printerSettings/二进制配置部件且不删用户分页符与打印区域
type WorkbookSanitizeOptions struct {
	RemoveComments         bool
	RemoveProperties       bool
	RemovePersonalInfo     bool
	RemoveHiddenSheets     bool
	RemoveHiddenRowsCols   bool
	RemoveHeadersFooters   bool
	RemoveExternalLinks    bool
	RemoveCustomXML        bool
	RemovePrinterSettings  bool
	RemoveInvisibleContent bool
	SanitizeAll            bool
}

// WorkbookSanitizeReport 汇总Workbook.InspectAndSanitize文档检查与隐私清理统计结果
type WorkbookSanitizeReport struct {
	CommentsRemoved         int
	PropertiesCleared       bool
	PersonalInfoCleared     bool
	PeopleRemoved           int
	HiddenSheetsRemoved     int
	HiddenRowsRemoved       int
	HiddenColsRemoved       int
	HeadersFootersRemoved   int
	ExternalLinksRemoved    int
	CustomXMLRemoved        int
	PrinterSettingsRemoved  int
	InvisibleObjectsRemoved int
}

// SheetReadOptions 配置Sheet.CellValueByRef、RowValues与ColValues的单元格读取行为（值优先级为Formula>Raw>显示文本；TrimTrailingEmpty仅裁剪单行或单列尾部空字符串）
type SheetReadOptions struct {
	Raw               bool
	Formula           bool
	SkipHiddenRows    bool
	SkipHiddenCols    bool
	TrimTrailingEmpty bool
}

// FormulaErrorTrace 描述单个错误公式单元格的错误码、追踪链路与最底层根因单元格
type FormulaErrorTrace struct {
	Cell          CellRef
	Formula       string
	ErrorCode     string
	RootCause     CellRef
	RootErrorCode string
	Chain         []CellRef
}

// FormulaEvalStep 描述Excel公式逐步求值器中的单步子表达式求值快照
type FormulaEvalStep struct {
	Step           int
	Expression     string
	Result         string
	CurrentFormula string
}

// xlsxFormatCellReadValue 按读取配置将单元格格式化为目标字符串值
// 入参: cell 目标单元格, raw 是否返回原始值, formula 是否优先返回公式文本
// 返回: string 读取结果字符串
func xlsxFormatCellReadValue(cell Cell, raw, formula bool) string {
	if formula && cell.Formula != "" {
		if strings.HasPrefix(cell.Formula, "=") {
			return cell.Formula
		}
		return "=" + cell.Formula
	}
	if raw {
		if cell.Raw != "" {
			return cell.Raw
		}
		return cell.Text
	}
	if cell.Text != "" {
		return cell.Text
	}
	return cell.Raw
}

// xlsxExtractSliceItems 将任意切片、数组或指向切片数组的指针展开为元素切片
// 入参: src 待写入的切片或数组值
// 返回: []any 展开后的元素切片, error 参数类型非法错误
func xlsxExtractSliceItems(src any) ([]any, error) {
	if src == nil {
		return nil, nil
	}
	switch v := src.(type) {
	case []any:
		return v, nil
	case []string:
		out := make([]any, len(v))
		for i, it := range v {
			out[i] = it
		}
		return out, nil
	case []int:
		out := make([]any, len(v))
		for i, it := range v {
			out[i] = it
		}
		return out, nil
	case []int64:
		out := make([]any, len(v))
		for i, it := range v {
			out[i] = it
		}
		return out, nil
	case []float64:
		out := make([]any, len(v))
		for i, it := range v {
			out[i] = it
		}
		return out, nil
	case []bool:
		out := make([]any, len(v))
		for i, it := range v {
			out[i] = it
		}
		return out, nil
	case []time.Time:
		out := make([]any, len(v))
		for i, it := range v {
			out[i] = it
		}
		return out, nil
	case []Cell:
		out := make([]any, len(v))
		for i, it := range v {
			out[i] = it
		}
		return out, nil
	}
	rv := reflect.ValueOf(src)
	for rv.Kind() == reflect.Pointer {
		if rv.IsNil() {
			return nil, nil
		}
		rv = rv.Elem()
	}
	if rv.Kind() != reflect.Slice && rv.Kind() != reflect.Array {
		return nil, fmt.Errorf("%w: expected slice or array, got %T", ErrInvalidArgument, src)
	}
	n := rv.Len()
	out := make([]any, n)
	for i := 0; i < n; i++ {
		out[i] = rv.Index(i).Interface()
	}
	return out, nil
}

// xlsxFormatEvalValueAsFormula 将公式求值结果序列化为可读公式片段文本
// 入参: v 公式运行时求值结果
// 返回: string 公式片段字符串
func xlsxFormatEvalValueAsFormula(v xlsxFormulaValue) string {
	switch v.kind {
	case xlsxValEmpty:
		return "0"
	case xlsxValNum:
		return xlsxFormatGeneralNumber(v.num)
	case xlsxValStr:
		return `"` + strings.ReplaceAll(v.str, `"`, `""`) + `"`
	case xlsxValBool:
		if v.bval {
			return "TRUE"
		}
		return "FALSE"
	case xlsxValErr:
		if v.str != "" {
			return v.str
		}
		return xlsxErrValue
	case xlsxValArray:
		var sb strings.Builder
		sb.WriteByte('{')
		rows := max(v.rows, 1)
		cols := max(v.cols, 1)
		for r := 0; r < rows; r++ {
			if r > 0 {
				sb.WriteByte(';')
			}
			for c := 0; c < cols; c++ {
				if c > 0 {
					sb.WriteByte(',')
				}
				idx := r*cols + c
				if idx < len(v.items) {
					sb.WriteString(xlsxFormatEvalValueAsFormula(v.items[idx]))
				}
			}
		}
		sb.WriteByte('}')
		return sb.String()
	default:
		return v.str
	}
}

// xlsxFormatEvalValueDisplay 将公式求值结果格式化为可读的标量结果文本
// 入参: v 公式运行时求值结果
// 返回: string 展示结果字符串
func xlsxFormatEvalValueDisplay(v xlsxFormulaValue) string {
	switch v.kind {
	case xlsxValEmpty:
		return ""
	case xlsxValNum:
		return xlsxFormatGeneralNumber(v.num)
	case xlsxValStr:
		return v.str
	case xlsxValBool:
		if v.bval {
			return "TRUE"
		}
		return "FALSE"
	case xlsxValErr:
		if v.str != "" {
			return v.str
		}
		return xlsxErrValue
	case xlsxValArray:
		return xlsxFormatEvalValueAsFormula(v)
	default:
		return v.str
	}
}

// xlsxASTExprPrec 返回公式AST节点对应的Excel运算符优先级（数值越大绑定越紧）
// 入参: node 目标AST节点
// 返回: int 运算符优先级等级
func xlsxASTExprPrec(node *xlsxExpr) int {
	if node == nil {
		return 13
	}
	switch node.kind {
	case xlsxExprBinary:
		switch node.op {
		case "=", "<>", "<", "<=", ">", ">=":
			return 1
		case "&":
			return 2
		case "+", "-":
			return 3
		case "*", "/":
			return 4
		case "^":
			return 5
		default:
			return 1
		}
	case xlsxExprUnary:
		return 6
	case xlsxExprPercent:
		return 7
	case xlsxExprIntersect:
		return 8
	case xlsxExprImplicit:
		return 9
	case xlsxExprRange:
		return 10
	case xlsxExprField:
		return 11
	case xlsxExprSpill, xlsxExprInvoke:
		return 12
	default:
		return 13
	}
}

// xlsxFormatASTExpr 将公式AST节点按运算符优先级与结合性还原为标准可读公式表达式文本（支持单节点覆盖渲染）
// 入参: node 目标AST节点, overrides 节点指针到替换文本的映射
// 返回: string 还原后的公式表达式文本
func xlsxFormatASTExpr(node *xlsxExpr, overrides map[*xlsxExpr]string) string {
	if node == nil {
		return ""
	}
	if overrides != nil {
		if ov, ok := overrides[node]; ok {
			return ov
		}
	}
	fmtChild := func(ch *xlsxExpr, minPrec int, wrapNegOverride bool) string {
		if ch == nil {
			return ""
		}
		if overrides != nil {
			if ov, ok := overrides[ch]; ok {
				if wrapNegOverride && strings.HasPrefix(ov, "-") {
					return "(" + ov + ")"
				}
				return ov
			}
		}
		s := xlsxFormatASTExpr(ch, overrides)
		if xlsxASTExprPrec(ch) < minPrec {
			return "(" + s + ")"
		}
		return s
	}
	switch node.kind {
	case xlsxExprLit:
		if node.litOmitted {
			return ""
		}
		if node.litVal != nil {
			return xlsxFormatEvalValueAsFormula(*node.litVal)
		}
		switch node.litKind {
		case xlsxValEmpty:
			return ""
		case xlsxValNum:
			return xlsxFormatGeneralNumber(node.litNum)
		case xlsxValStr:
			return `"` + strings.ReplaceAll(node.name, `"`, `""`) + `"`
		case xlsxValBool:
			if node.litBool {
				return "TRUE"
			}
			return "FALSE"
		case xlsxValErr:
			return node.name
		}
		return node.name
	case xlsxExprRef:
		if node.sheetRef != "" {
			return xlsxQuoteSheetName(node.sheetRef) + "!" + node.refText
		}
		return node.refText
	case xlsxExprName:
		if node.sheetRef != "" {
			return xlsxQuoteSheetName(node.sheetRef) + "!" + node.name
		}
		return node.name
	case xlsxExprUnary:
		return node.op + fmtChild(node.left, 6, true)
	case xlsxExprPercent:
		return fmtChild(node.left, 7, true) + "%"
	case xlsxExprBinary:
		prec := xlsxASTExprPrec(node)
		l := fmtChild(node.left, prec, prec == 5)
		r := fmtChild(node.right, prec+1, false)
		return l + node.op + r
	case xlsxExprCall:
		var sb strings.Builder
		sb.WriteString(node.name)
		sb.WriteByte('(')
		for i, a := range node.args {
			if i > 0 {
				sb.WriteByte(',')
			}
			sb.WriteString(xlsxFormatASTExpr(a, overrides))
		}
		sb.WriteByte(')')
		return sb.String()
	case xlsxExprInvoke:
		var sb strings.Builder
		sb.WriteString(fmtChild(node.left, 12, true))
		sb.WriteByte('(')
		for i, a := range node.args {
			if i > 0 {
				sb.WriteByte(',')
			}
			sb.WriteString(xlsxFormatASTExpr(a, overrides))
		}
		sb.WriteByte(')')
		return sb.String()
	case xlsxExprArray:
		var sb strings.Builder
		sb.WriteByte('{')
		rows := max(node.arrRows, 1)
		cols := max(node.arrCols, 1)
		for r := 0; r < rows; r++ {
			if r > 0 {
				sb.WriteByte(';')
			}
			for c := 0; c < cols; c++ {
				if c > 0 {
					sb.WriteByte(',')
				}
				idx := r*cols + c
				if idx < len(node.args) {
					sb.WriteString(xlsxFormatASTExpr(node.args[idx], overrides))
				}
			}
		}
		sb.WriteByte('}')
		return sb.String()
	case xlsxExprRange:
		op := node.op
		if op == "" {
			op = ":"
		}
		return fmtChild(node.left, 10, false) + op + fmtChild(node.right, 11, false)
	case xlsxExprIntersect:
		return fmtChild(node.left, 8, false) + " " + fmtChild(node.right, 9, false)
	case xlsxExprUnion:
		var sb strings.Builder
		sb.WriteByte('(')
		for i, a := range node.args {
			if i > 0 {
				sb.WriteByte(',')
			}
			sb.WriteString(xlsxFormatASTExpr(a, overrides))
		}
		sb.WriteByte(')')
		return sb.String()
	case xlsxExprImplicit:
		return "@" + fmtChild(node.left, 9, false)
	case xlsxExprSpill:
		return fmtChild(node.left, 12, true) + "#"
	case xlsxExprField:
		return fmtChild(node.left, 11, true) + "." + node.name
	default:
		return ""
	}
}

// xlsxSubstituteCachedAST 构造AST节点浅拷贝并将已求值后代节点替换为缓存常量结果节点以避免易失函数重复求值
// 入参: n 目标求值父节点, cached 子节点到已求值结果的映射
// 返回: *xlsxExpr 替换子节点后的待求值AST节点
func xlsxSubstituteCachedAST(n *xlsxExpr, cached map[*xlsxExpr]xlsxFormulaValue) *xlsxExpr {
	if n == nil || len(cached) == 0 {
		return n
	}
	var subst func(ch *xlsxExpr) *xlsxExpr
	subst = func(ch *xlsxExpr) *xlsxExpr {
		if ch == nil {
			return nil
		}
		if v, ok := cached[ch]; ok {
			vc := v
			return &xlsxExpr{kind: xlsxExprLit, litVal: &vc}
		}
		nl := subst(ch.left)
		nr := subst(ch.right)
		changed := nl != ch.left || nr != ch.right
		var nargs []*xlsxExpr
		if len(ch.args) > 0 {
			for i, a := range ch.args {
				na := subst(a)
				if na != a && !changed {
					changed = true
					nargs = make([]*xlsxExpr, len(ch.args))
					copy(nargs[:i], ch.args[:i])
				}
				if nargs != nil {
					nargs[i] = na
				}
			}
		}
		if !changed {
			return ch
		}
		cp := *ch
		cp.left = nl
		cp.right = nr
		if nargs != nil {
			cp.args = nargs
		}
		return &cp
	}
	cp := *n
	cp.left = subst(n.left)
	cp.right = subst(n.right)
	if len(n.args) > 0 {
		cp.args = make([]*xlsxExpr, len(n.args))
		for i, a := range n.args {
			cp.args[i] = subst(a)
		}
	}
	return &cp
}

// xlsxStepEvalNeedRecord 判断AST节点是否属于在逐步求值器中应记录的求值步骤
// 入参: node 目标AST节点
// 返回: bool 是否需要作为独立步骤记录
func xlsxStepEvalNeedRecord(node *xlsxExpr) bool {
	if node == nil {
		return false
	}
	return node.kind != xlsxExprLit && node.kind != xlsxExprArray
}

// xlsxBrentSolve 在函数端值异号的闭区间[a,b]内执行Brent混合求根算法
// 入参: f 残差函数f(x)=eval(x)-target, a 左端点, fa 左端残差, b 右端点, fb 右端残差, tol 收敛容差, maxIter 最大迭代次数
// 返回: float64 近似根, bool 是否收敛
func xlsxBrentSolve(f func(float64) (float64, bool), a, fa, b, fb, tol float64, maxIter int) (float64, bool) {
	if math.Abs(fa) <= tol {
		return a, true
	}
	if math.Abs(fb) <= tol {
		return b, true
	}
	if math.Abs(fa) < math.Abs(fb) {
		a, b = b, a
		fa, fb = fb, fa
	}
	c, fc := a, fa
	d := b - a
	mflag := true
	eps := 1e-14
	for iter := 0; iter < maxIter; iter++ {
		if math.Abs(fb) <= tol {
			return b, true
		}
		if math.Abs(b-a) <= eps*(1.0+math.Abs(b)) {
			return b, math.Abs(fb) <= math.Max(tol*10.0, 1e-9)
		}
		var s float64
		if fa != fc && fb != fc {
			s = a*fb*fc/((fa-fb)*(fa-fc)) + b*fa*fc/((fb-fa)*(fb-fc)) + c*fa*fb/((fc-fa)*(fc-fb))
		} else {
			s = b - fb*(b-a)/(fb-fa)
		}
		cond1 := (s < (3*a+b)/4 && s < b) || (s > (3*a+b)/4 && s > b)
		if a < b {
			lo := (3*a + b) / 4
			hi := b
			if lo > hi {
				lo, hi = hi, lo
			}
			cond1 = s < lo || s > hi
		} else {
			lo := b
			hi := (3*a + b) / 4
			if lo > hi {
				lo, hi = hi, lo
			}
			cond1 = s < lo || s > hi
		}
		cond2 := mflag && math.Abs(s-b) >= math.Abs(b-c)*0.5
		cond3 := !mflag && math.Abs(s-b) >= math.Abs(c-d)*0.5
		cond4 := mflag && math.Abs(b-c) < eps
		cond5 := !mflag && math.Abs(c-d) < eps
		if cond1 || cond2 || cond3 || cond4 || cond5 || !isFiniteFloat(s) {
			s = (a + b) * 0.5
			mflag = true
		} else {
			mflag = false
		}
		fs, ok := f(s)
		if !ok || !isFiniteFloat(fs) {
			s = (a + b) * 0.5
			fs, ok = f(s)
			if !ok || !isFiniteFloat(fs) {
				return b, false
			}
			mflag = true
		}
		d = c
		c, fc = b, fb
		if (fa > 0 && fs < 0) || (fa < 0 && fs > 0) {
			b, fb = s, fs
		} else {
			a, fa = s, fs
		}
		if math.Abs(fa) < math.Abs(fb) {
			a, b = b, a
			fa, fb = fb, fa
		}
	}
	return b, math.Abs(fb) <= tol
}

// AddSVG 向工作表指定闭区间单元格范围[fromRow..toRow,fromCol..toCol]插入原生矢量SVG图形并验证PNG回退图生成（写出时自动编码覆盖该包含区间的twoCellAnchor与asvg:svgBlip扩展）
// 入参: fromRow 起始0基行号（包含）, fromCol 起始0基列号（包含）, toRow 结束0基行号（包含）, toCol 结束0基列号（包含）, svgData SVG原始字节切片
// 返回: error 参数越界或非法SVG错误
func (s *Sheet) AddSVG(fromRow, fromCol, toRow, toCol int, svgData []byte) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if fromRow < 0 || fromCol < 0 || toRow < fromRow || toCol < fromCol {
		return fmt.Errorf("%w: invalid SVG anchor (%d,%d)-(%d,%d)", ErrOutOfRange, fromRow, fromCol, toRow, toCol)
	}
	if len(bytes.TrimSpace(svgData)) == 0 {
		return fmt.Errorf("%w: empty SVG data", ErrInvalidArgument)
	}
	defW := s.DefaultColWidth
	if defW <= 0 {
		defW = xlsxDefaultColWidthPt
	}
	defH := s.DefaultRowHeight
	if defH <= 0 {
		defH = xlsxDefaultRowHeightPt
	}
	wPt := 0.0
	for c := fromCol; c <= toCol; c++ {
		cw := xlsxEffectiveColWidthPt(s, c, defW)
		if cw <= 0 {
			cw = defW
		}
		wPt += cw
	}
	hPt := 0.0
	for r := fromRow; r <= toRow; r++ {
		rh := xlsxEffectiveRowHeightPt(s, r, defH)
		if rh <= 0 {
			rh = defH
		}
		hPt += rh
	}
	if wPt <= 0 {
		wPt = 144
	}
	if hPt <= 0 {
		hPt = 108
	}
	if _, _, _, err := buildSVGBlipFallbackPNG(svgData, wPt, hPt); err != nil {
		return fmt.Errorf("invalid SVG data: %w", err)
	}
	s.Images = append(s.Images, SheetImage{
		Data:    bytes.Clone(svgData),
		Format:  "svg",
		FromRow: fromRow,
		FromCol: fromCol,
		ToRow:   toRow + 1,
		ToCol:   toCol + 1,
		Width:   wPt,
		Height:  hPt,
	})
	if toRow > s.MaxRow {
		s.MaxRow = toRow
	}
	if toCol > s.MaxCol {
		s.MaxCol = toCol
	}
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// RowValues 按行顺序提取工作表全部单元格文本为二维行优先矩阵（支持原始值、公式文本、跳过隐藏行列与单行尾空裁剪）
// 入参: opts 可选读取配置
// 返回: [][]string 二维行矩阵, error 空工作表错误
func (s *Sheet) RowValues(opts ...SheetReadOptions) ([][]string, error) {
	if s == nil {
		return nil, fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	var cfg SheetReadOptions
	if len(opts) > 0 {
		cfg = opts[len(opts)-1]
	}
	maxRow, maxCol := -1, -1
	for r, cols := range s.Rows {
		if r < 0 || len(cols) == 0 {
			continue
		}
		if cfg.SkipHiddenRows && (s.HiddenRows[r] || s.filterHiddenRows[r]) {
			continue
		}
		hasNonEmpty := false
		for c, cell := range cols {
			if c < 0 {
				continue
			}
			if cfg.SkipHiddenCols && s.colHiddenAt(c) {
				continue
			}
			val := xlsxFormatCellReadValue(cell, cfg.Raw, cfg.Formula)
			if val != "" || cell.Type != CellEmpty || cell.Formula != "" {
				hasNonEmpty = true
				if c > maxCol {
					maxCol = c
				}
			}
		}
		if hasNonEmpty && r > maxRow {
			maxRow = r
		}
	}
	if maxRow < 0 || maxCol < 0 {
		return nil, nil
	}
	var visCols []int
	if cfg.SkipHiddenCols {
		visCols = make([]int, 0, maxCol+1)
		for c := 0; c <= maxCol; c++ {
			if !s.colHiddenAt(c) {
				visCols = append(visCols, c)
			}
		}
		if len(visCols) == 0 {
			return nil, nil
		}
	}
	out := make([][]string, 0, maxRow+1)
	for r := 0; r <= maxRow; r++ {
		if cfg.SkipHiddenRows && (s.HiddenRows[r] || s.filterHiddenRows[r]) {
			continue
		}
		rowMap := s.Rows[r]
		var rowVals []string
		if cfg.SkipHiddenCols {
			rowVals = make([]string, len(visCols))
			for idx, c := range visCols {
				if rowMap != nil {
					if cell, ok := rowMap[c]; ok {
						rowVals[idx] = xlsxFormatCellReadValue(cell, cfg.Raw, cfg.Formula)
					}
				}
			}
		} else {
			rowVals = make([]string, maxCol+1)
			if rowMap != nil {
				for c, cell := range rowMap {
					if c >= 0 && c <= maxCol {
						rowVals[c] = xlsxFormatCellReadValue(cell, cfg.Raw, cfg.Formula)
					}
				}
			}
		}
		if cfg.TrimTrailingEmpty {
			end := len(rowVals)
			for end > 0 && rowVals[end-1] == "" {
				end--
			}
			rowVals = rowVals[:end]
		}
		out = append(out, rowVals)
	}
	return out, nil
}

// ColValues 按列顺序提取工作表全部单元格文本为二维列优先矩阵（支持原始值、公式文本、跳过隐藏行列与单列尾空裁剪）
// 入参: opts 可选读取配置
// 返回: [][]string 二维列矩阵, error 空工作表错误
func (s *Sheet) ColValues(opts ...SheetReadOptions) ([][]string, error) {
	if s == nil {
		return nil, fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	var cfg SheetReadOptions
	if len(opts) > 0 {
		cfg = opts[len(opts)-1]
	}
	maxRow, maxCol := -1, -1
	for r, cols := range s.Rows {
		if r < 0 || len(cols) == 0 {
			continue
		}
		if cfg.SkipHiddenRows && (s.HiddenRows[r] || s.filterHiddenRows[r]) {
			continue
		}
		hasNonEmpty := false
		for c, cell := range cols {
			if c < 0 {
				continue
			}
			if cfg.SkipHiddenCols && s.colHiddenAt(c) {
				continue
			}
			val := xlsxFormatCellReadValue(cell, cfg.Raw, cfg.Formula)
			if val != "" || cell.Type != CellEmpty || cell.Formula != "" {
				hasNonEmpty = true
				if c > maxCol {
					maxCol = c
				}
			}
		}
		if hasNonEmpty && r > maxRow {
			maxRow = r
		}
	}
	if maxRow < 0 || maxCol < 0 {
		return nil, nil
	}
	var visRows []int
	if cfg.SkipHiddenRows {
		visRows = make([]int, 0, maxRow+1)
		for r := 0; r <= maxRow; r++ {
			if !s.HiddenRows[r] && !s.filterHiddenRows[r] {
				visRows = append(visRows, r)
			}
		}
		if len(visRows) == 0 {
			return nil, nil
		}
	}
	out := make([][]string, 0, maxCol+1)
	for c := 0; c <= maxCol; c++ {
		if cfg.SkipHiddenCols && s.colHiddenAt(c) {
			continue
		}
		var colVals []string
		if cfg.SkipHiddenRows {
			colVals = make([]string, len(visRows))
			for idx, r := range visRows {
				if rowMap := s.Rows[r]; rowMap != nil {
					if cell, ok := rowMap[c]; ok {
						colVals[idx] = xlsxFormatCellReadValue(cell, cfg.Raw, cfg.Formula)
					}
				}
			}
		} else {
			colVals = make([]string, maxRow+1)
			for r := 0; r <= maxRow; r++ {
				if rowMap := s.Rows[r]; rowMap != nil {
					if cell, ok := rowMap[c]; ok {
						colVals[r] = xlsxFormatCellReadValue(cell, cfg.Raw, cfg.Formula)
					}
				}
			}
		}
		if cfg.TrimTrailingEmpty {
			end := len(colVals)
			for end > 0 && colVals[end-1] == "" {
				end--
			}
			colVals = colVals[:end]
		}
		out = append(out, colVals)
	}
	return out, nil
}

// SetRowValues 从指定A1起始坐标向右连续写入一整行任意切片或数组元素
// 入参: startRef 起始Excel坐标（如"A2"）, values 任意切片、数组或其指针
// 返回: error 空工作表、坐标非法或参数类型错误
func (s *Sheet) SetRowValues(startRef string, values any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r, c, err := CellNameToCoordinates(startRef)
	if err != nil {
		return err
	}
	items, err := xlsxExtractSliceItems(values)
	if err != nil {
		return err
	}
	for i, it := range items {
		col := c + i
		if cell, isCell := it.(Cell); isCell {
			s.SetCell(r, col, cell)
		} else if cellPtr, isCellPtr := it.(*Cell); isCellPtr && cellPtr != nil {
			s.SetCell(r, col, *cellPtr)
		} else {
			s.SetCellValue(r, col, it)
		}
	}
	return nil
}

// SetColValues 从指定A1起始坐标向下连续写入一整列任意切片或数组元素
// 入参: startRef 起始Excel坐标（如"B1"）, values 任意切片、数组或其指针
// 返回: error 空工作表、坐标非法或参数类型错误
func (s *Sheet) SetColValues(startRef string, values any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r, c, err := CellNameToCoordinates(startRef)
	if err != nil {
		return err
	}
	items, err := xlsxExtractSliceItems(values)
	if err != nil {
		return err
	}
	for i, it := range items {
		row := r + i
		if cell, isCell := it.(Cell); isCell {
			s.SetCell(row, c, cell)
		} else if cellPtr, isCellPtr := it.(*Cell); isCellPtr && cellPtr != nil {
			s.SetCell(row, c, *cellPtr)
		} else {
			s.SetCellValue(row, c, it)
		}
	}
	return nil
}

// GoalSeek 通过牛顿、割线与Brent混合数值求根算法反推可变单元格数值，使目标公式单元格求值收敛至targetVal并自动回写重算
// 入参: targetSheet 目标公式工作表名, targetRef 目标公式单元格引用, targetVal 期望目标数值, changingSheet 可变工作表名, changingRef 可变单元格引用, opts 可选求解配置
// 返回: float64 收敛求得的可变单元格数值, error 参数、引用或无法收敛错误
func (wb *Workbook) GoalSeek(targetSheet, targetRef string, targetVal float64, changingSheet, changingRef string, opts ...GoalSeekOptions) (float64, error) {
	return wb.GoalSeekContext(context.Background(), targetSheet, targetRef, targetVal, changingSheet, changingRef, opts...)
}

// GoalSeekContext 在支持上下文取消的前提下通过牛顿、割线与Brent混合数值求根算法反推可变单元格数值，使目标公式单元格求值收敛至targetVal并自动回写重算
// 入参: ctx 取消上下文，nil采用Background, targetSheet 目标公式工作表名, targetRef 目标公式单元格引用, targetVal 期望目标数值, changingSheet 可变工作表名, changingRef 可变单元格引用, opts 可选求解配置
// 返回: float64 收敛求得的可变单元格数值, error 参数、引用、取消或无法收敛错误
func (wb *Workbook) GoalSeekContext(ctx context.Context, targetSheet, targetRef string, targetVal float64, changingSheet, changingRef string, opts ...GoalSeekOptions) (float64, error) {
	if wb == nil {
		return 0, fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	if !isFiniteFloat(targetVal) {
		return 0, fmt.Errorf("%w: target value must be finite", ErrInvalidArgument)
	}
	tIdx, tSh := -1, (*Sheet)(nil)
	cIdx, cSh := -1, (*Sheet)(nil)
	for i, sh := range wb.Sheets {
		if sh == nil {
			continue
		}
		if tIdx < 0 && MatchSheetName(sh.Name, targetSheet) {
			tIdx, tSh = i, sh
		}
		if cIdx < 0 && MatchSheetName(sh.Name, changingSheet) {
			cIdx, cSh = i, sh
		}
	}
	if tIdx < 0 || tSh == nil {
		return 0, fmt.Errorf("%w: target sheet %q", ErrNotFound, targetSheet)
	}
	if cIdx < 0 || cSh == nil {
		return 0, fmt.Errorf("%w: changing sheet %q", ErrNotFound, changingSheet)
	}
	tr, tc, err := CellNameToCoordinates(targetRef)
	if err != nil {
		return 0, err
	}
	cr, cc, err := CellNameToCoordinates(changingRef)
	if err != nil {
		return 0, err
	}
	tCell := tSh.Cell(tr, tc)
	if !xlsxCellHasFormula(tCell) {
		return 0, fmt.Errorf("%w: target cell %s!%s must contain a formula", ErrInvalidArgument, tSh.Name, targetRef)
	}
	origChanging, hadChanging := Cell{}, false
	if rowMap := cSh.Rows[cr]; rowMap != nil {
		origChanging, hadChanging = rowMap[cc]
	}
	if hadChanging && xlsxCellHasFormula(origChanging) {
		return 0, fmt.Errorf("%w: changing cell %s!%s must not contain a formula", ErrInvalidArgument, cSh.Name, changingRef)
	}
	var opt GoalSeekOptions
	if len(opts) > 0 {
		opt = opts[len(opts)-1]
	}
	maxIter := opt.MaxIterations
	if maxIter <= 0 {
		maxIter = xlsxGoalSeekDefaultMaxIter
	}
	tol := opt.Tolerance
	if tol <= 0 || !isFiniteFloat(tol) {
		tol = xlsxGoalSeekDefaultTol
	}
	hasInit := opt.InitialGuess != nil && isFiniteFloat(*opt.InitialGuess)
	initGuess := 0.0
	if hasInit {
		initGuess = *opt.InitialGuess
	}
	hasMin, hasMax := false, false
	minVal, maxVal := 0.0, 0.0
	if opt.MinValue != nil {
		if !isFiniteFloat(*opt.MinValue) {
			return 0, fmt.Errorf("%w: min value must be finite", ErrInvalidArgument)
		}
		hasMin = true
		minVal = *opt.MinValue
	}
	if opt.MaxValue != nil {
		if !isFiniteFloat(*opt.MaxValue) {
			return 0, fmt.Errorf("%w: max value must be finite", ErrInvalidArgument)
		}
		hasMax = true
		maxVal = *opt.MaxValue
	}
	if hasMin && hasMax && minVal >= maxVal {
		return 0, fmt.Errorf("%w: min value %g must be less than max value %g", ErrInvalidArgument, minVal, maxVal)
	}
	hasBounds := hasMin && hasMax
	clampX := func(x float64) float64 {
		if hasMin && x < minVal {
			return minVal
		}
		if hasMax && x > maxVal {
			return maxVal
		}
		return x
	}
	inBounds := func(x float64) bool {
		if hasMin && x < minVal-1e-12 {
			return false
		}
		if hasMax && x > maxVal+1e-12 {
			return false
		}
		return true
	}
	evalCfg := applyEvalOptions(opt.EvalOptions)
	iterEnable := wb.CalcProperties != nil && wb.CalcProperties.Iterate
	iterCount := 0
	iterDelta := 0.001
	if wb.CalcProperties != nil {
		iterCount = wb.CalcProperties.IterateCount
		if wb.CalcProperties.IterateDelta > 0 && isFiniteFloat(wb.CalcProperties.IterateDelta) {
			iterDelta = wb.CalcProperties.IterateDelta
		}
	}
	if evalCfg.hasIter {
		iterEnable = evalCfg.iterEnable
		if evalCfg.iterMax > 0 {
			iterCount = evalCfg.iterMax
		}
		if evalCfg.iterDelta > 0 && isFiniteFloat(evalCfg.iterDelta) {
			iterDelta = evalCfg.iterDelta
		}
	}
	x0 := 0.0
	if hasInit {
		x0 = initGuess
	} else if hadChanging && (origChanging.Type == CellNumber || origChanging.Type == CellDate) {
		if fv, err := strconv.ParseFloat(strings.TrimSpace(origChanging.Raw), 64); err == nil && isFiniteFloat(fv) {
			x0 = fv
		}
	} else if hasBounds {
		x0 = (minVal + maxVal) * 0.5
	}
	x0 = clampX(x0)
	restoreChanging := func() {
		if hadChanging {
			cSh.SetCell(cr, cc, origChanging)
		} else {
			_ = cSh.ClearCell(cr, cc)
		}
	}
	evalAt := func(x float64) (float64, bool) {
		if ctx.Err() != nil || !isFiniteFloat(x) || !inBounds(x) {
			return 0, false
		}
		cSh.SetCellValue(cr, cc, x)
		ev := xlsxNewFormulaEvalWithLinks(wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904)
		ev.ctx = ctx
		ev.resolver = evalCfg.resolver
		ev.clock = evalCfg.clock
		ev.circularZero = evalCfg.circularZero
		ev.limits = evalCfg.limits
		if evalCfg.hasRandSeed {
			ev.rng = rand.New(rand.NewPCG(uint64(evalCfg.randSeed), uint64(evalCfg.randSeed)^0x9e3779b97f4a7c15))
		}
		ev.palette = wb.IndexedColors
		ev.readOnly = true
		ev.preferCached = false
		if wb.CalcProperties != nil {
			ev.r1c1Mode = strings.EqualFold(strings.TrimSpace(wb.CalcProperties.RefMode), "R1C1")
		}
		var val xlsxFormulaValue
		if iterEnable {
			ev.iterMode = true
			ev.iterPrev = make(map[xlsxCellCoord]xlsxFormulaValue)
			maxEvalIter := ev.resolveMaxIter(iterCount)
			for it := 0; it < maxEvalIter; it++ {
				if ctx.Err() != nil {
					return 0, false
				}
				if it > 0 {
					for k, v := range ev.cache {
						ev.iterPrev[k] = v
					}
					for k, v := range ev.rawCache {
						ev.iterPrev[k] = v
					}
					ev.cache = make(map[xlsxCellCoord]xlsxFormulaValue)
					ev.rawCache = make(map[xlsxCellCoord]xlsxFormulaValue)
					ev.vecIndices = make(map[xlsxVecKey]*xlsxVecIndex)
					ev.spillRanges = make(map[xlsxCellCoord]xlsxCellRange)
				}
				val = ev.evalCell(tIdx, tr, tc)
				if ev.abortErr != nil {
					return 0, false
				}
				if it > 0 {
					converged := true
					for k, cur := range ev.cache {
						if prev, ok := ev.iterPrev[k]; !ok || !xlsxIterValConverged(prev, cur, iterDelta) {
							converged = false
							break
						}
					}
					if converged {
						break
					}
				}
			}
		} else {
			val = ev.evalCell(tIdx, tr, tc)
			if ev.abortErr != nil {
				return 0, false
			}
		}
		n, errCode := xlsxValToNumber(val)
		if errCode != "" || !isFiniteFloat(n) {
			return 0, false
		}
		return n - targetVal, true
	}
	commitSolution := func(sol float64) (float64, error) {
		if err := ctx.Err(); err != nil {
			restoreChanging()
			return 0, err
		}
		cSh.SetCellValue(cr, cc, sol)
		wb.dirtyData = true
		if err := wb.EvaluateFormulasContext(ctx, opt.EvalOptions...); err != nil {
			restoreChanging()
			return 0, err
		}
		return sol, nil
	}
	f0, ok0 := evalAt(x0)
	if err := ctx.Err(); err != nil {
		restoreChanging()
		return 0, err
	}
	if ok0 && math.Abs(f0) <= tol {
		return commitSolution(x0)
	}
	if ok0 {
		curX, curF := x0, f0
		var prevX, prevF float64
		hasPrev := false
		for iter := 0; iter < min(maxIter, 40); iter++ {
			if err := ctx.Err(); err != nil {
				restoreChanging()
				return 0, err
			}
			var nextX float64
			if hasPrev && math.Abs(curF-prevF) > 1e-15 {
				nextX = curX - curF*(curX-prevX)/(curF-prevF)
			} else {
				h := math.Max(math.Abs(curX)*1e-6, 1e-6)
				if hasMax && curX+h > maxVal {
					h = -h
				}
				fp, okP := evalAt(curX + h)
				if !okP {
					break
				}
				fm, okM := evalAt(curX - h)
				var deriv float64
				if okM {
					deriv = (fp - fm) / (2.0 * h)
				} else {
					deriv = (fp - curF) / h
				}
				if math.Abs(deriv) < 1e-15 || !isFiniteFloat(deriv) {
					break
				}
				nextX = curX - curF/deriv
			}
			if !isFiniteFloat(nextX) {
				break
			}
			nextX = clampX(nextX)
			nf, okN := evalAt(nextX)
			if !okN {
				break
			}
			if math.Abs(nf) <= tol {
				return commitSolution(nextX)
			}
			if (curF > 0 && nf < 0) || (curF < 0 && nf > 0) {
				if root, okB := xlsxBrentSolve(evalAt, curX, curF, nextX, nf, tol, maxIter); okB {
					return commitSolution(root)
				}
			}
			if math.Abs(nextX-curX) <= 1e-15*(1.0+math.Abs(curX)) {
				break
			}
			prevX, prevF, hasPrev = curX, curF, true
			curX, curF = nextX, nf
		}
	}
	if err := ctx.Err(); err != nil {
		restoreChanging()
		return 0, err
	}
	var a, b, fa, fb float64
	bracketFound := false
	if hasBounds {
		const samples = 64
		prevX := minVal
		prevF, hasP := evalAt(prevX)
		if hasP && math.Abs(prevF) <= tol {
			return commitSolution(prevX)
		}
		for i := 1; i <= samples; i++ {
			if err := ctx.Err(); err != nil {
				restoreChanging()
				return 0, err
			}
			sx := minVal + (maxVal-minVal)*float64(i)/float64(samples)
			sf, okS := evalAt(sx)
			if !okS {
				continue
			}
			if math.Abs(sf) <= tol {
				return commitSolution(sx)
			}
			if hasP && ((prevF > 0 && sf < 0) || (prevF < 0 && sf > 0)) {
				a, fa, b, fb = prevX, prevF, sx, sf
				bracketFound = true
				break
			}
			prevX, prevF, hasP = sx, sf, true
		}
	} else {
		step := math.Max(math.Abs(x0)*0.1, 1.0)
		lx, rx := x0, x0
		lf, okL := f0, ok0
		rf, okR := f0, ok0
		leftDone := hasMin && x0 <= minVal
		rightDone := hasMax && x0 >= maxVal
		for expand := 0; expand < 45 && (!leftDone || !rightDone); expand++ {
			if err := ctx.Err(); err != nil {
				restoreChanging()
				return 0, err
			}
			if !leftDone {
				nlx := x0 - step
				if hasMin && nlx <= minVal {
					nlx = minVal
					leftDone = true
				}
				nlf, okNL := evalAt(nlx)
				if okNL {
					if math.Abs(nlf) <= tol {
						return commitSolution(nlx)
					}
					if okL && ((nlf > 0 && lf < 0) || (nlf < 0 && lf > 0)) {
						a, fa, b, fb = nlx, nlf, lx, lf
						bracketFound = true
						break
					}
					lx, lf, okL = nlx, nlf, true
				}
			}
			if !rightDone {
				nrx := x0 + step
				if hasMax && nrx >= maxVal {
					nrx = maxVal
					rightDone = true
				}
				nrf, okNR := evalAt(nrx)
				if okNR {
					if math.Abs(nrf) <= tol {
						return commitSolution(nrx)
					}
					if okR && ((nrf > 0 && rf < 0) || (nrf < 0 && rf > 0)) {
						a, fa, b, fb = rx, rf, nrx, nrf
						bracketFound = true
						break
					}
					rx, rf, okR = nrx, nrf, true
				}
			}
			if okL && okR && ((lf > 0 && rf < 0) || (lf < 0 && rf > 0)) {
				a, fa, b, fb = lx, lf, rx, rf
				bracketFound = true
				break
			}
			step *= 2.0
		}
	}
	if err := ctx.Err(); err != nil {
		restoreChanging()
		return 0, err
	}
	if bracketFound {
		if root, okB := xlsxBrentSolve(evalAt, a, fa, b, fb, tol, maxIter); okB {
			return commitSolution(root)
		}
		if err := ctx.Err(); err != nil {
			restoreChanging()
			return 0, err
		}
	}
	restoreChanging()
	return 0, fmt.Errorf("goal seek did not converge for %s!%s -> %g", tSh.Name, targetRef, targetVal)
}

// InspectAndSanitize 按WorkbookSanitizeOptions清理工作簿敏感属性、个人信息、批注、隐藏表、隐藏行列（含自动筛选隐藏行）单元格内容与样式、页眉页脚、外部链接、自定义XML及源包customXml/部件、源包xl/printerSettings/配置部件与隐藏对象
// 入参: opts 文档检查器清理配置
// 返回: WorkbookSanitizeReport 清理执行统计报告
func (wb *Workbook) InspectAndSanitize(opts WorkbookSanitizeOptions) WorkbookSanitizeReport {
	var rep WorkbookSanitizeReport
	if wb == nil {
		return rep
	}
	all := opts.SanitizeAll
	rmComments := all || opts.RemoveComments
	rmProps := all || opts.RemoveProperties
	rmPersonal := all || opts.RemovePersonalInfo
	rmHiddenSheets := all || opts.RemoveHiddenSheets
	rmHiddenRC := all || opts.RemoveHiddenRowsCols
	rmHF := all || opts.RemoveHeadersFooters
	rmExtLinks := all || opts.RemoveExternalLinks
	rmCustomXML := all || opts.RemoveCustomXML
	rmPrint := all || opts.RemovePrinterSettings
	rmInvisible := all || opts.RemoveInvisibleContent
	if rmProps && !wb.Properties.isZero() {
		wb.Properties = DocumentProperties{}
		rep.PropertiesCleared = true
	}
	if rmPersonal {
		hadPersonal := len(wb.People) > 0 || wb.Properties.Creator != "" || wb.Properties.LastModifiedBy != "" || wb.Properties.Company != "" || wb.Properties.Manager != ""
		if len(wb.People) > 0 {
			rep.PeopleRemoved += len(wb.People)
			wb.People = nil
		}
		wb.Properties.Creator = ""
		wb.Properties.LastModifiedBy = ""
		wb.Properties.Company = ""
		wb.Properties.Manager = ""
		for _, sh := range wb.Sheets {
			if sh == nil {
				continue
			}
			for ci := range sh.Comments {
				if sh.Comments[ci].Author != "" || sh.Comments[ci].PersonID != "" {
					sh.Comments[ci].Author = ""
					sh.Comments[ci].PersonID = ""
					hadPersonal = true
				}
			}
		}
		if hadPersonal {
			rep.PersonalInfoCleared = true
		}
	}
	if rmExtLinks && (len(wb.ExternalLinks) > 0 || len(wb.Connections) > 0) {
		rep.ExternalLinksRemoved = len(wb.ExternalLinks) + len(wb.Connections)
		wb.ExternalLinks = nil
		wb.Connections = nil
	}
	if rmCustomXML && !wb.stripCustomXML {
		wb.stripCustomXML = true
		if wb.srcPkg != nil {
			for _, part := range wb.srcPkg.listParts() {
				norm := normalizeOPCPartName(part)
				if strings.HasPrefix(norm, "customxml/") && !strings.HasSuffix(norm, ".rels") {
					rep.CustomXMLRemoved++
				}
			}
		}
	}
	if rmPrint && !wb.stripPrinterSettings {
		wb.stripPrinterSettings = true
		if wb.srcPkg != nil {
			for _, part := range wb.srcPkg.listParts() {
				norm := normalizeOPCPartName(part)
				if isOPCPrinterSettingsPart(norm) && !strings.HasSuffix(norm, ".rels") {
					rep.PrinterSettingsRemoved++
				}
			}
		}
	}
	if rmHiddenSheets {
		var keptSheets []*Sheet
		for _, sh := range wb.Sheets {
			if sh == nil {
				continue
			}
			if sh.Hidden || sh.VeryHidden {
				rep.HiddenSheetsRemoved++
				continue
			}
			keptSheets = append(keptSheets, sh)
		}
		if rep.HiddenSheetsRemoved > 0 {
			wb.Sheets = keptSheets
			if wb.ActiveSheet >= len(wb.Sheets) {
				wb.ActiveSheet = max(0, len(wb.Sheets)-1)
			}
		}
	}
	for _, sh := range wb.Sheets {
		if sh == nil {
			continue
		}
		if rmComments && len(sh.Comments) > 0 {
			rep.CommentsRemoved += len(sh.Comments)
			sh.Comments = nil
		}
		if rmHF {
			hf := sh.PageSetup.HeaderFooter
			hfCount := 0
			if hf.OddHeader != "" {
				hfCount++
			}
			if hf.OddFooter != "" {
				hfCount++
			}
			if hf.EvenHeader != "" {
				hfCount++
			}
			if hf.EvenFooter != "" {
				hfCount++
			}
			if hf.FirstHeader != "" {
				hfCount++
			}
			if hf.FirstFooter != "" {
				hfCount++
			}
			hfCount += len(sh.HeaderFooterImages)
			if hfCount > 0 {
				sh.PageSetup.HeaderFooter = SheetHeaderFooter{}
				sh.HeaderFooterImages = nil
				rep.HeadersFootersRemoved += hfCount
			}
		}
		if rmHiddenRC && (len(sh.HiddenRows) > 0 || len(sh.filterHiddenRows) > 0) {
			hiddenRows := make(map[int]bool, len(sh.HiddenRows)+len(sh.filterHiddenRows))
			for r, hid := range sh.HiddenRows {
				if hid {
					hiddenRows[r] = true
				}
			}
			for r, hid := range sh.filterHiddenRows {
				if hid {
					hiddenRows[r] = true
				}
			}
			for r := range hiddenRows {
				delete(sh.Rows, r)
				delete(sh.HiddenRows, r)
				delete(sh.RowHeights, r)
				delete(sh.RowStyles, r)
				delete(sh.filterHiddenRows, r)
				rep.HiddenRowsRemoved++
			}
		}
		if rmHiddenRC {
			hiddenSet := make(map[int]bool, len(sh.HiddenCols))
			for c, hid := range sh.HiddenCols {
				if hid {
					hiddenSet[c] = true
				}
			}
			for _, rowMap := range sh.Rows {
				for c := range rowMap {
					if sh.colHiddenAt(c) {
						hiddenSet[c] = true
					}
				}
			}
			for i := range sh.colRangeMetas {
				if sh.colRangeMetas[i].hidden {
					sh.colRangeMetas[i].hidden = false
				}
			}
			if len(hiddenSet) > 0 {
				for r, rowMap := range sh.Rows {
					for c := range hiddenSet {
						delete(rowMap, c)
					}
					if len(rowMap) == 0 {
						delete(sh.Rows, r)
					}
				}
				for c := range hiddenSet {
					delete(sh.HiddenCols, c)
					delete(sh.ColWidths, c)
					delete(sh.ColStyles, c)
				}
				rep.HiddenColsRemoved += len(hiddenSet)
			}
		}
		if rmCustomXML {
			cxmlCount := len(sh.CustomProperties) + len(sh.QueryTables)
			if cxmlCount > 0 {
				sh.CustomProperties = nil
				sh.QueryTables = nil
				rep.CustomXMLRemoved += cxmlCount
			}
		}
		if rmInvisible {
			invRemoved := 0
			var keptImgs []SheetImage
			for _, img := range sh.Images {
				if img.Hidden {
					invRemoved++
					continue
				}
				keptImgs = append(keptImgs, img)
			}
			var keptShapes []SheetShape
			for _, sp := range sh.Shapes {
				if sp.Hidden {
					invRemoved++
					continue
				}
				keptShapes = append(keptShapes, sp)
			}
			var keptCharts []SheetChart
			for _, ch := range sh.Charts {
				if ch.Hidden {
					invRemoved++
					continue
				}
				keptCharts = append(keptCharts, ch)
			}
			if invRemoved > 0 {
				sh.Images = keptImgs
				sh.Shapes = keptShapes
				sh.Charts = keptCharts
				rep.InvisibleObjectsRemoved += invRemoved
			}
		}
	}
	if rep.CommentsRemoved > 0 || rep.PropertiesCleared || rep.PersonalInfoCleared || rep.PeopleRemoved > 0 || rep.HiddenSheetsRemoved > 0 || rep.HiddenRowsRemoved > 0 || rep.HiddenColsRemoved > 0 || rep.HeadersFootersRemoved > 0 || rep.ExternalLinksRemoved > 0 || rep.CustomXMLRemoved > 0 || rep.PrinterSettingsRemoved > 0 || rep.InvisibleObjectsRemoved > 0 {
		wb.dirtyData = true
	}
	return rep
}

// TraceFormulaErrors 扫描全工作簿全部错误单元格（含常量错误单元格）并基于当前缓存值沿公式依赖图单线逆向追踪首个错误前驱至根因单元格
// 返回: []FormulaErrorTrace 按工作表与行列有序排列的错误根因追踪切片
func (wb *Workbook) TraceFormulaErrors() []FormulaErrorTrace {
	if wb == nil || len(wb.Sheets) == 0 {
		return nil
	}
	graph := xlsxBuildFormulaDepGraph(wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, wb.CalcProperties)
	makeRef := func(k xlsxCellCoord) CellRef {
		name := ""
		if k.sheet >= 0 && k.sheet < len(wb.Sheets) && wb.Sheets[k.sheet] != nil {
			name = wb.Sheets[k.sheet].Name
		}
		return CellRef{
			SheetIndex: k.sheet,
			SheetName:  name,
			Row:        k.row,
			Col:        k.col,
			Ref:        xlsxFormatCellRef(k.row, k.col),
		}
	}
	isErrCell := func(k xlsxCellCoord) (string, bool) {
		if k.sheet < 0 || k.sheet >= len(wb.Sheets) || wb.Sheets[k.sheet] == nil {
			return "", false
		}
		c := wb.Sheets[k.sheet].Cell(k.row, k.col)
		if c.Type == CellError {
			code := c.Text
			if code == "" {
				code = c.Raw
			}
			return code, true
		}
		return "", false
	}
	predecessorsOf := func(u xlsxCellCoord) []xlsxCellCoord {
		if graph == nil {
			return nil
		}
		var preds []xlsxCellCoord
		seen := make(map[xlsxCellCoord]bool)
		for _, p := range graph.precedents[u] {
			if !seen[p] {
				seen[p] = true
				preds = append(preds, p)
			}
		}
		for _, rd := range graph.rangeDeps {
			if rd.dependent != u {
				continue
			}
			for si := rd.rng.sheet; si <= rd.rng.sheet+rd.rng.sheetSpan && si < len(wb.Sheets); si++ {
				if si < 0 || wb.Sheets[si] == nil {
					continue
				}
				sh := wb.Sheets[si]
				for r, cols := range sh.Rows {
					if r < rd.rng.startRow || r > rd.rng.endRow {
						continue
					}
					for c, cell := range cols {
						if c < rd.rng.startCol || c > rd.rng.endCol || cell.Type != CellError {
							continue
						}
						p := xlsxCellCoord{sheet: si, row: r, col: c}
						if !seen[p] {
							seen[p] = true
							preds = append(preds, p)
						}
					}
				}
			}
		}
		sort.Slice(preds, func(i, j int) bool {
			if preds[i].sheet != preds[j].sheet {
				return preds[i].sheet < preds[j].sheet
			}
			if preds[i].row != preds[j].row {
				return preds[i].row < preds[j].row
			}
			return preds[i].col < preds[j].col
		})
		return preds
	}
	var out []FormulaErrorTrace
	for si, sh := range wb.Sheets {
		if sh == nil || len(sh.Rows) == 0 {
			continue
		}
		rowKeys := make([]int, 0, len(sh.Rows))
		for r := range sh.Rows {
			rowKeys = append(rowKeys, r)
		}
		sort.Ints(rowKeys)
		for _, r := range rowKeys {
			cols := sh.Rows[r]
			colKeys := make([]int, 0, len(cols))
			for c := range cols {
				colKeys = append(colKeys, c)
			}
			sort.Ints(colKeys)
			for _, c := range colKeys {
				cell := cols[c]
				if cell.Type != CellError {
					continue
				}
				errCode := cell.Text
				if errCode == "" {
					errCode = cell.Raw
				}
				start := xlsxCellCoord{sheet: si, row: r, col: c}
				chain := []CellRef{makeRef(start)}
				visited := map[xlsxCellCoord]bool{start: true}
				cur := start
				curErr := errCode
				for {
					nextFound := false
					for _, p := range predecessorsOf(cur) {
						if visited[p] {
							continue
						}
						if pErr, ok := isErrCell(p); ok {
							visited[p] = true
							cur = p
							curErr = pErr
							chain = append(chain, makeRef(p))
							nextFound = true
							break
						}
					}
					if !nextFound {
						break
					}
				}
				out = append(out, FormulaErrorTrace{
					Cell:          makeRef(start),
					Formula:       cell.Formula,
					ErrorCode:     errCode,
					RootCause:     makeRef(cur),
					RootErrorCode: curErr,
					Chain:         chain,
				})
			}
		}
	}
	return out
}

// EvaluateStepByStep 按AST后序逐步求值Excel公式并记录每一步子表达式求值过程与当前整式快照
// 入参: sheet 工作表名称, ref 目标公式单元格A1引用, opts 可选公式求值选项
// 返回: []FormulaEvalStep 逐步求值步骤切片, error 工作表或单元格不存在及非公式错误
func (wb *Workbook) EvaluateStepByStep(sheet, ref string, opts ...EvalOption) ([]FormulaEvalStep, error) {
	return wb.EvaluateStepByStepContext(context.Background(), sheet, ref, opts...)
}

// EvaluateStepByStepContext 在支持上下文取消与可选求值选项的前提下按AST后序逐步求值并记录每一步子表达式求值过程与当前整式快照
// 入参: ctx 取消上下文，nil采用Background, sheet 工作表名称, ref 目标公式单元格A1引用, opts 可选公式求值选项
// 返回: []FormulaEvalStep 逐步求值步骤切片, error 工作表、单元格引用、取消或非公式错误
func (wb *Workbook) EvaluateStepByStepContext(ctx context.Context, sheet, ref string, opts ...EvalOption) ([]FormulaEvalStep, error) {
	if wb == nil {
		return nil, fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	sIdx, sh := -1, (*Sheet)(nil)
	for i, s := range wb.Sheets {
		if s != nil && MatchSheetName(s.Name, sheet) {
			sIdx, sh = i, s
			break
		}
	}
	if sIdx < 0 || sh == nil {
		return nil, fmt.Errorf("%w: sheet %q", ErrNotFound, sheet)
	}
	r, c, err := CellNameToCoordinates(ref)
	if err != nil {
		return nil, err
	}
	cell := sh.Cell(r, c)
	if !xlsxCellHasFormula(cell) {
		return nil, fmt.Errorf("%w: cell %s!%s has no formula", ErrInvalidArgument, sh.Name, ref)
	}
	evalCfg := applyEvalOptions(opts)
	ev := xlsxNewFormulaEvalWithLinks(wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904)
	ev.ctx = ctx
	ev.resolver = evalCfg.resolver
	ev.clock = evalCfg.clock
	ev.circularZero = evalCfg.circularZero
	ev.limits = evalCfg.limits
	if evalCfg.hasRandSeed {
		ev.rng = rand.New(rand.NewPCG(uint64(evalCfg.randSeed), uint64(evalCfg.randSeed)^0x9e3779b97f4a7c15))
	}
	ev.readOnly = true
	ev.preferCached = false
	ev.palette = wb.IndexedColors
	if wb.CalcProperties != nil {
		ev.r1c1Mode = strings.EqualFold(strings.TrimSpace(wb.CalcProperties.RefMode), "R1C1")
	}
	iterEnable := wb.CalcProperties != nil && wb.CalcProperties.Iterate
	if evalCfg.hasIter {
		iterEnable = evalCfg.iterEnable
	}
	if iterEnable {
		ev.iterMode = true
		ev.iterPrev = make(map[xlsxCellCoord]xlsxFormulaValue)
		for si, s := range wb.Sheets {
			if s == nil {
				continue
			}
			for sr, cols := range s.Rows {
				for sc, scell := range cols {
					if xlsxCellHasFormula(scell) && (scell.hasCachedValue || scell.Raw != "" || scell.Text != "") {
						ev.iterPrev[xlsxCellCoord{sheet: si, row: sr, col: sc}] = ev.cellToValue(scell)
					}
				}
			}
		}
	}
	formula := cell.Formula
	var ast *xlsxExpr
	if strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIndex >= 0 {
		if sAST, dr, dc, sok := ev.resolveSharedTemplate(sIdx, r, c, cell); sok {
			ast = sAST
			ev.refRowDelta = dr
			ev.refColDelta = dc
		}
	}
	if ast == nil {
		ast = ev.parseCached(formula)
	}
	if ast == nil {
		return nil, fmt.Errorf("%w: failed to parse formula %q", ErrInvalidArgument, formula)
	}
	overrides := make(map[*xlsxExpr]string)
	cachedVals := make(map[*xlsxExpr]xlsxFormulaValue)
	var steps []FormulaEvalStep
	var walk func(n *xlsxExpr, keepRef bool) xlsxFormulaValue
	walk = func(n *xlsxExpr, keepRef bool) xlsxFormulaValue {
		if n == nil || ctx.Err() != nil || ev.abortErr != nil {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		if n.kind == xlsxExprCall {
			fnUpper := strings.ToUpper(n.name)
			if fnUpper == "IF" && len(n.args) >= 2 {
				condVal := walk(n.args[0], false)
				condBool, ec := xlsxValToBool(ev.derefScalar(condVal))
				if ec == "" {
					if condBool {
						_ = walk(n.args[1], false)
					} else if len(n.args) >= 3 {
						_ = walk(n.args[2], false)
					}
				}
			} else if fnUpper == "IFERROR" && len(n.args) >= 2 {
				v0 := ev.derefScalar(walk(n.args[0], false))
				if v0.kind == xlsxValErr {
					_ = walk(n.args[1], false)
				}
			} else if fnUpper == "IFNA" && len(n.args) >= 2 {
				v0 := ev.derefScalar(walk(n.args[0], false))
				if v0.kind == xlsxValErr && v0.str == xlsxErrNA {
					_ = walk(n.args[1], false)
				}
			} else if fnUpper != "LET" && fnUpper != "LAMBDA" && fnUpper != "MAP" && fnUpper != "REDUCE" && fnUpper != "SCAN" && fnUpper != "BYROW" && fnUpper != "BYCOL" && fnUpper != "MAKEARRAY" {
				argKeepRef := fnUpper == "SUM" || fnUpper == "AVERAGE" || fnUpper == "COUNT" || fnUpper == "COUNTA" || fnUpper == "MIN" || fnUpper == "MAX" || fnUpper == "SUMIF" || fnUpper == "SUMIFS" || fnUpper == "COUNTIF" || fnUpper == "COUNTIFS" || fnUpper == "AVERAGEIF" || fnUpper == "AVERAGEIFS" || fnUpper == "INDEX" || fnUpper == "MATCH" || fnUpper == "VLOOKUP" || fnUpper == "HLOOKUP" || fnUpper == "XLOOKUP" || fnUpper == "OFFSET" || fnUpper == "ROW" || fnUpper == "COLUMN" || fnUpper == "ROWS" || fnUpper == "COLUMNS" || fnUpper == "ISREF"
				firstArgKeepRef := fnUpper == "ROW" || fnUpper == "COLUMN" || fnUpper == "ROWS" || fnUpper == "COLUMNS" || fnUpper == "ISREF" || fnUpper == "OFFSET" || fnUpper == "FORMULATEXT" || fnUpper == "ISFORMULA" || fnUpper == "SHEET"
				for idx, arg := range n.args {
					isAreaArg := arg != nil && (arg.kind == xlsxExprRange || (arg.kind == xlsxExprRef && strings.ContainsRune(arg.refText, ':')))
					if argKeepRef && isAreaArg {
						continue
					}
					if idx == 0 && firstArgKeepRef && arg != nil && (arg.kind == xlsxExprRef || arg.kind == xlsxExprName || arg.kind == xlsxExprRange) {
						continue
					}
					_ = walk(arg, false)
				}
			}
		} else {
			if n.left != nil && n.kind != xlsxExprRange {
				_ = walk(n.left, n.kind == xlsxExprField || n.kind == xlsxExprSpill)
			}
			if n.right != nil && n.kind != xlsxExprRange {
				_ = walk(n.right, false)
			}
			for _, a := range n.args {
				_ = walk(a, false)
			}
		}
		if ctx.Err() != nil || ev.abortErr != nil {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		evalNode := xlsxSubstituteCachedAST(n, cachedVals)
		if keepRef || !xlsxStepEvalNeedRecord(n) {
			return ev.evalExpr(evalNode, sIdx, r, c)
		}
		subExpr := xlsxFormatASTExpr(n, overrides)
		rawVal := ev.evalExpr(evalNode, sIdx, r, c)
		if ctx.Err() != nil || ev.abortErr != nil {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		resVal := rawVal
		if resVal.kind == xlsxValRef {
			if resVal.ref.startRow == resVal.ref.endRow && resVal.ref.startCol == resVal.ref.endCol && resVal.ref.sheetSpan == 0 {
				resVal = ev.derefScalar(resVal)
			} else if mat, ec := ev.expandToMatrix(resVal); ec == "" && len(mat) > 0 {
				resVal = xlsxMatrixToArrayValue(mat)
			}
		}
		cachedVals[n] = rawVal
		overrides[n] = xlsxFormatEvalValueAsFormula(resVal)
		steps = append(steps, FormulaEvalStep{
			Step:           len(steps) + 1,
			Expression:     subExpr,
			Result:         xlsxFormatEvalValueDisplay(resVal),
			CurrentFormula: "=" + xlsxFormatASTExpr(ast, overrides),
		})
		return resVal
	}
	_ = walk(ast, false)
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if ev.abortErr != nil {
		return nil, ev.abortErr
	}
	if len(steps) == 0 {
		val := ev.derefScalar(ev.evalRootExpr(ast, sIdx, r, c))
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if ev.abortErr != nil {
			return nil, ev.abortErr
		}
		steps = append(steps, FormulaEvalStep{
			Step:           1,
			Expression:     xlsxFormatASTExpr(ast, nil),
			Result:         xlsxFormatEvalValueDisplay(val),
			CurrentFormula: "=" + xlsxFormatEvalValueAsFormula(val),
		})
	}
	return steps, nil
}
