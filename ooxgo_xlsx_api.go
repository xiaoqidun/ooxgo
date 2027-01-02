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
	"bytes"
	"cmp"
	"context"
	"crypto/sha256"
	"encoding/hex"
	"fmt"
	"math"
	"math/rand/v2"
	"reflect"
	"slices"
	"sort"
	"strconv"
	"strings"
	"time"

	"github.com/xiaoqidun/gfxgo"
)

// WorkbookDiffKind 工作簿、工作表、单元格与定义名称差异类型枚举
const (
	WorkbookDiffAdded     WorkbookDiffKind = "added"
	WorkbookDiffRemoved   WorkbookDiffKind = "removed"
	WorkbookDiffModified  WorkbookDiffKind = "modified"
	WorkbookDiffMoved     WorkbookDiffKind = "moved"
	WorkbookDiffUnchanged WorkbookDiffKind = "unchanged"
)

// 单变量求解默认迭代上限与收敛容差常量
const (
	xlsxGoalSeekDefaultMaxIter = 100
	xlsxGoalSeekDefaultTol     = 1e-6
)

// GoalSeekOptions 配置Workbook.GoalSeek单变量求解器行为（MaxIterations<=0默认100，Tolerance<=0或非有限数默认1e-6，InitialGuess为nil时优先取可变单元格当前数值或日期序列值，无有效数值且同时设置MinValue与MaxValue时取区间中点，否则取0并按边界裁剪）
type GoalSeekOptions struct {
	MaxIterations int
	Tolerance     float64
	InitialGuess  *float64
	MinValue      *float64
	MaxValue      *float64
	EvalOptions   []EvalOption
}

// WorkbookSanitizeOptions 配置Workbook.InspectAndSanitize文档检查器的单项清理开关；RemoveHiddenRowsCols清理隐藏行列（含自动筛选隐藏行）单元格内容与样式，RemoveCustomXML清理工作表自定义属性、查询表及源包customXml/部件，RemovePrinterSettings清理源包xl/printerSettings/二进制配置部件且不删用户分页符与打印区域，RemoveHiddenObjects清理带Hidden标记的图片、形状、图表、切片器、日程表、OLE对象与ActiveX控件
type WorkbookSanitizeOptions struct {
	RemoveComments        bool
	RemoveProperties      bool
	RemovePersonalInfo    bool
	RemoveHiddenSheets    bool
	RemoveHiddenRowsCols  bool
	RemoveHeadersFooters  bool
	RemoveExternalLinks   bool
	RemoveCustomXML       bool
	RemovePrinterSettings bool
	RemoveHiddenObjects   bool
	SanitizeAll           bool
}

// WorkbookSanitizeReport 汇总Workbook.InspectAndSanitize文档检查与隐私清理统计结果
type WorkbookSanitizeReport struct {
	CommentsRemoved        int
	PropertiesCleared      bool
	PersonalInfoCleared    bool
	PeopleRemoved          int
	HiddenSheetsRemoved    int
	HiddenRowsRemoved      int
	HiddenColsRemoved      int
	HeadersFootersRemoved  int
	ExternalLinksRemoved   int
	CustomXMLRemoved       int
	PrinterSettingsRemoved int
	HiddenObjectsRemoved   int
}

// SheetReadOptions 配置Sheet.CellValueByRef、RowValues与ColValues的单元格读取行为（值优先级为Formula>Raw>显示文本；TrimTrailingEmpty仅裁剪单行或单列尾部空字符串）
type SheetReadOptions struct {
	Raw               bool
	Formula           bool
	SkipHiddenRows    bool
	SkipHiddenCols    bool
	TrimTrailingEmpty bool
}

// FormulaErrorTrace 描述单个错误单元格（含公式错误、常量错误与动态数组溢出错误）的错误码、追踪链路与最底层根因单元格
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

// WorkbookDiffKind 描述工作簿中工作表、单元格或定义名称的差异类型
type WorkbookDiffKind string

// WorkbookCompareOptions 配置两份工作簿结构与内容比较行为
type WorkbookCompareOptions struct {
	IgnoreFormatting   bool
	IgnoreComments     bool
	IgnoreHiddenSheets bool
	IgnoreSheetOrder   bool
	IgnoreFormulas     bool
	IgnoreMetadata     bool
	NumericTolerance   float64
}

// CellDiff 描述单个单元格的增删改与值、公式、样式、超链接、图片、复选框、富值及批注差异详情
type CellDiff struct {
	Kind           WorkbookDiffKind
	Row            int
	Col            int
	Ref            string
	OldValue       string
	NewValue       string
	OldFormula     string
	NewFormula     string
	StyleChanged   bool
	CommentChanged bool
	OldComment     string
	NewComment     string
	Changes        []string
}

// SheetDiff 描述两份工作簿对应工作表的增删改、重排与单元格、结构化表、条件格式及合并差异（OldIndex为基准工作簿0基索引，新增表为-1；NewIndex为目标工作簿0基索引，删除表为-1）
type SheetDiff struct {
	Kind                       WorkbookDiffKind
	OldIndex                   int
	NewIndex                   int
	OldName                    string
	NewName                    string
	HiddenChanged              bool
	CellDiffs                  []CellDiff
	TableDiffs                 []string
	ConditionalFormattingDiffs []string
	MergeDiffs                 []string
	Summary                    []string
}

// DefinedNameDiff 描述工作簿全局或工作表级定义名称的增删改差异
type DefinedNameDiff struct {
	Kind       WorkbookDiffKind
	Name       string
	Scope      string
	OldFormula string
	NewFormula string
}

// WorkbookDiff 汇总两份工作簿的整体结构与内容差异报告（AddedSheets与ModifiedSheets为目标工作簿0基索引，RemovedSheets为基准工作簿0基索引，MovedSheets元素为[2]int{基准簿0基索引,目标簿0基索引}）
type WorkbookDiff struct {
	Equal            bool
	AddedSheets      []int
	RemovedSheets    []int
	MovedSheets      [][2]int
	ModifiedSheets   []int
	Sheets           []SheetDiff
	DefinedNameDiffs []DefinedNameDiff
	MetadataChanges  []string
	ThemeChanged     bool
}

// WorkbookImportOptions 配置跨工作簿导入单张工作表时的目标表名、定义名称迁移与主题配色策略（UseDestinationTheme为零值false时跨不同主题默认烘焙源视觉RGB以保真，置true时复用目标工作簿主题配色方案）
type WorkbookImportOptions struct {
	TargetName          string
	SkipDefinedNames    bool
	UseDestinationTheme bool
}

// WorkbookAppendOptions 配置整簿追加合并工作簿时的定义名称迁移与主题配色策略（UseDestinationTheme为零值false时跨不同主题默认烘焙源视觉RGB以保真，置true时复用目标工作簿主题配色方案）
type WorkbookAppendOptions struct {
	SkipDefinedNames    bool
	UseDestinationTheme bool
}

// DataTableSpec 描述Excel模拟运算表(What-If Data Table)的行输入与列输入单元格引用配置
type DataTableSpec struct {
	RowInputRef string
	ColInputRef string
}

// xlsxSharedMasterInfo 保存共享公式主格坐标与公式文本以供比较阶段还原从格公式
type xlsxSharedMasterInfo struct {
	row     int
	col     int
	formula string
}

// xlsxFormatCellReadValue 按读取配置将单元格格式化为目标字符串值
// 入参: cell 目标单元格, raw 是否返回原始值, formula 是否优先返回公式文本
// 返回: string 读取结果字符串
func xlsxFormatCellReadValue(cell Cell, raw, formula bool) string {
	if formula {
		if f := cell.formula(); f != "" {
			if strings.HasPrefix(f, "=") {
				return f
			}
			return "=" + f
		}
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
		rows := max(v.arrRows(), 1)
		cols := max(v.arrCols(), 1)
		for r := 0; r < rows; r++ {
			if r > 0 {
				sb.WriteByte(';')
			}
			for c := 0; c < cols; c++ {
				if c > 0 {
					sb.WriteByte(',')
				}
				idx := r*cols + c
				if idx < len(v.arrItems()) {
					sb.WriteString(xlsxFormatEvalValueAsFormula(v.arrItems()[idx]))
				}
			}
		}
		sb.WriteByte('}')
		return sb.String()
	case xlsxValLambda:
		return "LAMBDA(...)"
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
	case xlsxValLambda:
		return "LAMBDA(...)"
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
		lo := (3*a + b) / 4
		hi := b
		if lo > hi {
			lo, hi = hi, lo
		}
		cond1 := s < lo || s > hi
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

// xlsxIsRowHiddenForRead 判断工作表指定行是否处于隐藏状态（涵盖显式隐藏、自动筛选隐藏、大纲折叠隐藏与ZeroHeight默认隐藏行）
// 入参: s 目标工作表指针, r 零基行号
// 返回: bool 该行是否应按隐藏行跳过或清理
func xlsxIsRowHiddenForRead(s *Sheet, r int) bool {
	if s == nil {
		return false
	}
	if s.HiddenRows[r] || s.filterHiddenRows[r] || xlsxIsRowOutlineHidden(s, r) {
		return true
	}
	if s.ZeroHeight && (s.explicitRowHidden == nil || !s.explicitRowHidden[r]) {
		if h, ok := s.RowHeights[r]; !ok || h <= 0 {
			return true
		}
	}
	return false
}

// xlsxIsColHiddenForRead 判断工作表指定列是否处于隐藏状态（涵盖显式隐藏、列范围元数据隐藏与大纲折叠隐藏）
// 入参: s 目标工作表指针, c 零基列号
// 返回: bool 该列是否应按隐藏列跳过或清理
func xlsxIsColHiddenForRead(s *Sheet, c int) bool {
	if s == nil {
		return false
	}
	return s.colHiddenAt(c) || xlsxIsColOutlineHidden(s, c)
}

// xlsxApplyLegacyCSEArrayReadOnly 在只读公式求值视图中按CSE广播规则写入传统数组公式覆盖范围，不修改工作表原单元格
// 入参: ev 只读公式求值器, si 工作表0基索引, r 主格0基行号, c 主格0基列号, refStr 数组覆盖范围引用, val 数组求值结果
func xlsxApplyLegacyCSEArrayReadOnly(ev *xlsxFormulaEval, si, r, c int, refStr string, val xlsxFormulaValue) {
	if ev.roSpillCells == nil {
		ev.roSpillCells = make(map[xlsxCellCoord]xlsxFormulaValue)
	}
	rng, ok := xlsxParseRangeRef(refStr)
	if !ok {
		sc := ev.derefScalar(val)
		coord := xlsxCellCoord{sheet: si, row: r, col: c}
		if pinned, isPinned := ev.roPinnedCells[coord]; isPinned {
			ev.roSpillCells[coord] = pinned
			ev.cache[coord] = pinned
			delete(ev.rawCache, coord)
			ev.invalidateSheetVecIndices(si)
			return
		}
		ev.roSpillCells[coord] = sc
		ev.cache[coord] = sc
		delete(ev.rawCache, coord)
		ev.invalidateSheetVecIndices(si)
		return
	}
	defer ev.invalidateSheetVecIndices(si)
	mat, ec := ev.expandToMatrix(val)
	if ec != "" {
		mat = [][]xlsxFormulaValue{{xlsxFormulaErrVal(ec)}}
	}
	mR, mC := len(mat), 0
	if mR > 0 {
		mC = len(mat[0])
	}
	stepCnt := 0
	for rr := rng.StartRow; rr <= rng.EndRow; rr++ {
		for cc := rng.StartCol; cc <= rng.EndCol; cc++ {
			if stepCnt&1023 == 0 && ev.checkAbort(nil) {
				return
			}
			stepCnt++
			dr, dc := rr-rng.StartRow, cc-rng.StartCol
			var item xlsxFormulaValue
			if mR == 0 || mC == 0 {
				item = xlsxFormulaErrVal(xlsxErrNA)
			} else {
				sr, sc := dr, dc
				if mR == 1 {
					sr = 0
				}
				if mC == 1 {
					sc = 0
				}
				if sr < mR && sc < mC {
					item = ev.derefScalar(mat[sr][sc])
				} else {
					item = xlsxFormulaErrVal(xlsxErrNA)
				}
			}
			coord := xlsxCellCoord{sheet: si, row: rr, col: cc}
			if pinned, isPinned := ev.roPinnedCells[coord]; isPinned {
				delete(ev.roClearedSpills, coord)
				ev.roSpillCells[coord] = pinned
				ev.cache[coord] = pinned
				delete(ev.rawCache, coord)
				continue
			}
			delete(ev.roClearedSpills, coord)
			ev.roSpillCells[coord] = item
			ev.cache[coord] = item
			delete(ev.rawCache, coord)
		}
	}
}

// xlsxStepEvalArgKeepRef 判断公式函数在逐步求值时是否接收区域/数组引用参数（避免普通公式隐式交集压扁）
// 入参: fnNorm 规范化大写函数名（已剥离_xlfn./_xlws.前缀）
// 返回: bool 是否保持区域参数引用
func xlsxStepEvalArgKeepRef(fnNorm string) bool {
	switch fnNorm {
	case "SUM", "AVERAGE", "AVERAGEA", "COUNT", "COUNTA", "COUNTBLANK", "MIN", "MINA", "MAX", "MAXA",
		"SUMIF", "SUMIFS", "COUNTIF", "COUNTIFS", "AVERAGEIF", "AVERAGEIFS", "MAXIFS", "MINIFS",
		"SUBTOTAL", "AGGREGATE", "SUMPRODUCT", "PRODUCT", "SUMSQ", "SUMX2MY2", "SUMX2PY2", "SUMXMY2",
		"INDEX", "MATCH", "XMATCH", "VLOOKUP", "HLOOKUP", "XLOOKUP", "LOOKUP", "OFFSET",
		"ROW", "COLUMN", "ROWS", "COLUMNS", "ISREF", "AREAS",
		"MEDIAN", "MODE", "MODE.SNGL", "MODE.MULT", "LARGE", "SMALL",
		"RANK", "RANK.EQ", "RANK.AVG",
		"STDEV", "STDEVA", "STDEVP", "STDEVPA", "STDEV.S", "STDEV.P",
		"VAR", "VARA", "VARP", "VARPA", "VAR.S", "VAR.P",
		"PERCENTILE", "PERCENTILE.INC", "PERCENTILE.EXC",
		"QUARTILE", "QUARTILE.INC", "QUARTILE.EXC",
		"PERCENTRANK", "PERCENTRANK.INC", "PERCENTRANK.EXC",
		"NPV", "IRR", "MIRR", "XIRR", "XNPV",
		"CORREL", "COVAR", "COVARIANCE.P", "COVARIANCE.S", "SLOPE", "INTERCEPT", "PEARSON", "RSQ", "STEYX",
		"FORECAST", "FORECAST.LINEAR", "LINEST", "TREND", "LOGEST", "GROWTH",
		"FREQUENCY", "MMULT", "MINVERSE", "MDETERM", "TRANSPOSE",
		"AVEDEV", "DEVSQ", "GEOMEAN", "HARMEAN", "TRIMMEAN", "KURT", "SKEW", "SKEW.P", "PROB",
		"TEXTJOIN", "CONCAT", "AND", "OR", "XOR",
		"FILTER", "SORT", "SORTBY", "UNIQUE", "TAKE", "DROP", "CHOOSEROWS", "CHOOSECOLS", "EXPAND",
		"TOCOL", "TOROW", "WRAPCOLS", "WRAPROWS", "VSTACK", "HSTACK", "GROUPBY", "PIVOTBY",
		"DSUM", "DAVERAGE", "DCOUNT", "DCOUNTA", "DMAX", "DMIN", "DPRODUCT", "DSTDEV", "DSTDEVP", "DVAR", "DVARP", "DGET",
		"CHISQ.TEST", "CHITEST", "F.TEST", "FTEST", "T.TEST", "TTEST", "Z.TEST", "ZTEST",
		"SERIESSUM", "MULTINOMIAL", "GCD", "LCM":
		return true
	}
	return false
}

// xlsxCellImageSignature 生成单元格内嵌图片的确定性内容与属性指纹
// 入参: img 单元格内嵌图片指针
// 返回: string 图片指纹字符串
func xlsxCellImageSignature(img *CellImage) string {
	if img == nil {
		return ""
	}
	sum := sha256.Sum256(img.Data)
	var sb strings.Builder
	sb.WriteString(strings.ToLower(img.Format))
	sb.WriteByte('|')
	sb.WriteString(img.Alt)
	sb.WriteByte('|')
	sb.WriteString(img.Source)
	sb.WriteByte('|')
	sb.WriteString(strconv.Itoa(img.Sizing))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatFloat(img.Width, 'f', 2, 64))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatFloat(img.Height, 'f', 2, 64))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatBool(img.WPSMode))
	sb.WriteByte('|')
	sb.WriteString(img.ID)
	sb.WriteByte('|')
	sb.WriteString(hex.EncodeToString(sum[:]))
	return sb.String()
}

// xlsxCellRichValueSignature 生成结构化富值对象的确定性递归指纹
// 入参: rv 单元格富值指针
// 返回: string 富值指纹字符串
func xlsxCellRichValueSignature(rv *CellRichValue) string {
	if rv == nil {
		return ""
	}
	var writeAny func(sb *strings.Builder, v any)
	writeAny = func(sb *strings.Builder, v any) {
		switch x := v.(type) {
		case nil:
			sb.WriteString("nil")
		case *CellRichValue:
			sb.WriteString("rv{")
			sb.WriteString(xlsxCellRichValueSignature(x))
			sb.WriteByte('}')
		case CellRichValue:
			sb.WriteString("rv{")
			sb.WriteString(xlsxCellRichValueSignature(&x))
			sb.WriteByte('}')
		case []any:
			sb.WriteByte('[')
			for i, it := range x {
				if i > 0 {
					sb.WriteByte(',')
				}
				writeAny(sb, it)
			}
			sb.WriteByte(']')
		case map[string]any:
			ks := make([]string, 0, len(x))
			for k := range x {
				ks = append(ks, k)
			}
			sort.Strings(ks)
			sb.WriteByte('{')
			for i, k := range ks {
				if i > 0 {
					sb.WriteByte(',')
				}
				sb.WriteString(k)
				sb.WriteByte('=')
				writeAny(sb, x[k])
			}
			sb.WriteByte('}')
		default:
			sb.WriteString(fmt.Sprintf("%T:%v", v, v))
		}
	}
	var sb strings.Builder
	sb.WriteString(rv.TypeName)
	sb.WriteByte('|')
	sb.WriteString(rv.DisplayText)
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatBool(rv.IsError))
	sb.WriteByte('|')
	sb.WriteString(rv.ErrorCode)
	sb.WriteByte('|')
	sb.WriteString(rv.ErrorMessage)
	sb.WriteByte('|')
	sb.WriteString(rv.ErrorSubType)
	if len(rv.Fields) > 0 {
		sb.WriteString("|f:")
		writeAny(&sb, rv.Fields)
	}
	if len(rv.Array) > 0 {
		sb.WriteString("|a:")
		writeAny(&sb, rv.Array)
	}
	return sb.String()
}

// xlsxConvertSheetDateSystem 跨1900与1904日期历法导入工作表时精确执行±1462天序列号换算并更新日期显示文本与校验条件
// 入参: s 目标工作表, srcDate1904 源历法标志, dstDate1904 目标历法标志, pal 目标工作簿64色索引调色板
func xlsxConvertSheetDateSystem(s *Sheet, srcDate1904, dstDate1904 bool, pal *[64][3]uint8) {
	if s == nil {
		return
	}
	s.date1904 = dstDate1904
	if srcDate1904 == dstDate1904 {
		return
	}
	delta := -1462.0
	if srcDate1904 && !dstDate1904 {
		delta = 1462.0
	}
	shiftSerialStr := func(raw string) (string, float64, bool) {
		tr := strings.TrimSpace(raw)
		if tr == "" {
			return "", 0, false
		}
		fv, err := strconv.ParseFloat(tr, 64)
		if err != nil || !isFiniteFloat(fv) {
			return "", 0, false
		}
		nv := fv + delta
		return xlsxFormatFloatTrim(nv, 10), nv, true
	}
	isDateCell := func(r, c int, cell Cell) bool {
		if cell.Type == CellDate {
			return true
		}
		if cell.Type == CellNumber {
			if st := s.effectiveCellStyle(r, c); st != nil && xlsxIsDateFormat(st.NumberFormatID, st.NumberFormat) {
				return true
			}
		}
		return false
	}
	for r, cols := range s.Rows {
		for c, cell := range cols {
			if !isDateCell(r, c, cell) {
				continue
			}
			newRaw, nv, ok := shiftSerialStr(cell.Raw)
			if !ok {
				continue
			}
			cell.Raw = newRaw
			numFmtID := 0
			numFmtCode := ""
			if st := s.effectiveCellStyle(r, c); st != nil {
				numFmtID = st.NumberFormatID
				numFmtCode = st.NumberFormat
			}
			if numFmtID == 0 && numFmtCode == "" {
				numFmtID = 14
			}
			cell.Text = xlsxFormatNumberFull(nv, numFmtID, numFmtCode, dstDate1904, pal).text
			cols[c] = cell
		}
		s.Rows[r] = cols
	}
	for i := range s.DataValidations {
		if !strings.EqualFold(s.DataValidations[i].Type, "date") {
			continue
		}
		if nr, _, ok := shiftSerialStr(s.DataValidations[i].Formula1); ok {
			s.DataValidations[i].Formula1 = nr
		}
		if nr, _, ok := shiftSerialStr(s.DataValidations[i].Formula2); ok {
			s.DataValidations[i].Formula2 = nr
		}
	}
	for i := range s.ConditionalFormats {
		cf := &s.ConditionalFormats[i]
		rngs := cf.Ranges
		if len(rngs) == 0 && cf.RangeRef != "" {
			for _, tok := range strings.Fields(cf.RangeRef) {
				if m, ok := xlsxParseRangeRef(tok); ok {
					rngs = append(rngs, m)
				}
			}
		}
		cfIsDate := false
		for _, rg := range rngs {
			c0 := s.Cell(rg.StartRow, rg.StartCol)
			if c0.Type == CellDate {
				cfIsDate = true
				break
			}
			if st := s.effectiveCellStyle(rg.StartRow, rg.StartCol); st != nil && xlsxIsDateFormat(st.NumberFormatID, st.NumberFormat) {
				cfIsDate = true
				break
			}
		}
		if !cfIsDate {
			continue
		}
		for ri := range cf.Rules {
			rl := &cf.Rules[ri]
			for fi := range rl.Formulas {
				if nr, _, ok := shiftSerialStr(rl.Formulas[fi]); ok {
					rl.Formulas[fi] = nr
				}
			}
			for vi := range rl.Values {
				if strings.EqualFold(rl.Values[vi].Type, "num") {
					if nr, _, ok := shiftSerialStr(rl.Values[vi].Value); ok {
						rl.Values[vi].Value = nr
					}
				}
			}
		}
	}
}

// xlsxCollectChartIdentifiers 从图表标题公式、系列全公式与原始透传XML公式中收集可能对应定义名称的小写标识符
// 入参: ch 目标图表指针, out 输出小写标识符集合
func xlsxCollectChartIdentifiers(ch *Chart, out map[string]bool) {
	if ch == nil || out == nil {
		return
	}
	collectFn := func(expr string) string {
		xlsxCollectFormulaIdentifiers(expr, out)
		return expr
	}
	if ch.TitleFormula != "" {
		xlsxCollectFormulaIdentifiers(ch.TitleFormula, out)
	}
	for i := range ch.Series {
		ser := ch.Series[i]
		xlsxRewriteChartSeriesFormulas(&ser, collectFn)
	}
	if len(ch.RawXML) > 0 {
		_, _ = xlsxRewriteRawChartFormulaXML(ch.RawXML, collectFn)
	}
}

// xlsxApplyImportedObjectRenames 按汇总的表名与透视表名重命名映射统一更新工作表内透视表、切片器与日程表的跨表引用
// 入参: cp 目标导入工作表, tableRename 小写旧结构化表名到新名映射, pivotRename 小写旧透视表名到新名映射
func xlsxApplyImportedObjectRenames(cp *Sheet, tableRename, pivotRename map[string]string) {
	if cp == nil || (len(tableRename) == 0 && len(pivotRename) == 0) {
		return
	}
	for i := range cp.PivotTables {
		if cp.PivotTables[i].SourceTable != "" {
			if nt, ok := tableRename[strings.ToLower(cp.PivotTables[i].SourceTable)]; ok {
				cp.PivotTables[i].SourceTable = nt
				cp.PivotTables[i].origModified = true
			}
		}
	}
	for i := range cp.Slicers {
		if cp.Slicers[i].TableName != "" {
			if nt, ok := tableRename[strings.ToLower(cp.Slicers[i].TableName)]; ok {
				cp.Slicers[i].TableName = nt
			}
		}
		for pi, pn := range cp.Slicers[i].PivotNames {
			if np, ok := pivotRename[strings.ToLower(pn)]; ok {
				cp.Slicers[i].PivotNames[pi] = np
			}
		}
	}
	for i := range cp.Timelines {
		for pi, pn := range cp.Timelines[i].PivotNames {
			if np, ok := pivotRename[strings.ToLower(pn)]; ok {
				cp.Timelines[i].PivotNames[pi] = np
			}
		}
	}
}

// xlsxSumRowHeightsPt 按稀疏行高映射在O(len(RowHeights))时间内精确累计闭区间[fromRow,toRow]的有效总高度（隐藏或零高行按默认行高回退）
// 入参: s 目标工作表, fromRow 起始0基行号, toRow 结束0基行号, defH 默认行高磅值
// 返回: float64 累计总高度磅值
func xlsxSumRowHeightsPt(s *Sheet, fromRow, toRow int, defH float64) float64 {
	if s == nil || toRow < fromRow {
		return 0
	}
	total := float64(toRow-fromRow+1) * defH
	for r := range s.RowHeights {
		if r < fromRow || r > toRow {
			continue
		}
		if eff := xlsxEffectiveRowHeightPt(s, r, defH); eff > 0 {
			total += eff - defH
		}
	}
	return total
}

// xlsxSumColWidthsPt 按稀疏列宽与压缩列区间在O(稀疏项+区间数)时间内精确累计闭区间[fromCol,toCol]的有效总宽度（隐藏或零宽列按默认列宽回退）
// 入参: s 目标工作表, fromCol 起始0基列号, toCol 结束0基列号, defW 默认列宽磅值
// 返回: float64 累计总宽度磅值
func xlsxSumColWidthsPt(s *Sheet, fromCol, toCol int, defW float64) float64 {
	if s == nil || toCol < fromCol {
		return 0
	}
	if len(s.colRangeMetas) == 0 {
		total := float64(toCol-fromCol+1) * defW
		for c := range s.ColWidths {
			if c < fromCol || c > toCol {
				continue
			}
			if eff := xlsxEffectiveColWidthPt(s, c, defW); eff > 0 {
				total += eff - defW
			}
		}
		return total
	}
	pts := make([]int, 0, 2+len(s.colRangeMetas)*2+len(s.ColWidths)*2+len(s.HiddenCols)*2)
	addSpan := func(lo, hi int) {
		if hi < fromCol || lo > toCol {
			return
		}
		if lo < fromCol {
			lo = fromCol
		}
		if hi > toCol {
			hi = toCol
		}
		pts = append(pts, lo)
		if hi < toCol {
			pts = append(pts, hi+1)
		}
	}
	pts = append(pts, fromCol)
	for _, rm := range s.colRangeMetas {
		if rm.maxCol >= rm.minCol {
			addSpan(max(rm.minCol, 0), rm.maxCol)
		}
	}
	for c := range s.ColWidths {
		addSpan(c, c)
	}
	for c := range s.HiddenCols {
		addSpan(c, c)
	}
	for c := range s.CollapsedCols {
		addSpan(c, c)
	}
	for c := range s.ColOutlineLevels {
		addSpan(c, c)
	}
	sort.Ints(pts)
	uniq := pts[:0]
	for _, p := range pts {
		if len(uniq) == 0 || uniq[len(uniq)-1] != p {
			uniq = append(uniq, p)
		}
	}
	total := 0.0
	for i, segLo := range uniq {
		segHi := toCol
		if i+1 < len(uniq) {
			segHi = uniq[i+1] - 1
		}
		if segHi < segLo {
			continue
		}
		cw := xlsxEffectiveColWidthPt(s, segLo, defW)
		if cw <= 0 {
			cw = defW
		}
		total += cw * float64(segHi-segLo+1)
	}
	return total
}

// xlsxFormatColorRGBA 将gfxgo.Color格式化为紧凑8位十六进制RGBA字符串
// 入参: c 目标颜色值
// 返回: string 十六进制颜色指纹
func xlsxFormatColorRGBA(c gfxgo.Color) string {
	r := uint8(math.Round(clamp01(float64(c.R)) * 255))
	g := uint8(math.Round(clamp01(float64(c.G)) * 255))
	b := uint8(math.Round(clamp01(float64(c.B)) * 255))
	a := uint8(math.Round(clamp01(float64(c.A)) * 255))
	return fmt.Sprintf("%02X%02X%02X%02X", r, g, b, a)
}

// xlsxEffectiveThemeData 将公开Theme转换为内部themeData并在缺省时回退内置默认Office主题
// 入参: t 公开Theme指针（可为nil）
// 返回: *themeData 有效主题配色与字体数据
func xlsxEffectiveThemeData(t *Theme) *themeData {
	if t != nil {
		if td := themeDataFromPublic(t); td != nil {
			return td
		}
	}
	return builtinDefaultTheme
}

// xlsxThemeFingerprint 计算工作簿有效主题配色与主次字体方案的确定性指纹
// 入参: t 公开Theme指针（可为nil）
// 返回: string 主题指纹字符串
func xlsxThemeFingerprint(t *Theme) string {
	td := xlsxEffectiveThemeData(t)
	var sb strings.Builder
	for _, slot := range xlsxThemeSlots {
		c, ok := td.Colors[slot]
		if !ok {
			c = builtinDefaultTheme.Colors[slot]
		}
		sb.WriteString(slot)
		sb.WriteByte('=')
		sb.WriteString(xlsxFormatColorRGBA(c))
		sb.WriteByte(';')
	}
	sb.WriteString("maj=")
	sb.WriteString(td.MajorFont.Latin)
	sb.WriteByte('|')
	sb.WriteString(td.MajorFont.EastAsia)
	sb.WriteByte('|')
	sb.WriteString(td.MajorFont.ComplexScript)
	sb.WriteString(";min=")
	sb.WriteString(td.MinorFont.Latin)
	sb.WriteByte('|')
	sb.WriteString(td.MinorFont.EastAsia)
	sb.WriteByte('|')
	sb.WriteString(td.MinorFont.ComplexScript)
	return sb.String()
}

// xlsxThemeColorSchemesEqual 比较两个主题的12个标准Excel颜色槽位是否完全一致
// 入参: a 源主题指针, b 目标主题指针
// 返回: bool 配色方案是否等价
func xlsxThemeColorSchemesEqual(a, b *Theme) bool {
	tdA := xlsxEffectiveThemeData(a)
	tdB := xlsxEffectiveThemeData(b)
	for _, slot := range xlsxThemeSlots {
		ca, okA := tdA.Colors[slot]
		if !okA {
			ca = builtinDefaultTheme.Colors[slot]
		}
		cb, okB := tdB.Colors[slot]
		if !okB {
			cb = builtinDefaultTheme.Colors[slot]
		}
		if xlsxFormatColorRGBA(ca) != xlsxFormatColorRGBA(cb) {
			return false
		}
	}
	return true
}

// xlsxCloneTheme 深拷贝公开Theme对象及其RawXML字节切片
// 入参: t 源主题指针
// 返回: *Theme 独立深拷贝主题指针
func xlsxCloneTheme(t *Theme) *Theme {
	if t == nil {
		return nil
	}
	cp := publicThemeFromData(themeDataFromPublic(t))
	if cp == nil {
		return nil
	}
	if len(t.RawXML) > 0 {
		cp.RawXML = bytes.Clone(t.RawXML)
	}
	return cp
}

// xlsxResolveThemeSlotColor 按指定主题数据解析Excel主题槽位索引与tint深浅偏移为静态RGBA颜色
// 入参: td 源主题配色数据, tc 主题色槽位与tint描述
// 返回: gfxgo.Color 解析后的静态RGBA颜色, bool 是否解析成功
func xlsxResolveThemeSlotColor(td *themeData, tc *CellThemeColor) (gfxgo.Color, bool) {
	if tc == nil || tc.Theme < 0 || tc.Theme >= len(xlsxThemeSlots) {
		return gfxgo.Color{}, false
	}
	th := td
	if th == nil {
		th = builtinDefaultTheme
	}
	slot := xlsxThemeSlots[tc.Theme]
	base, ok := th.Colors[slot]
	if !ok {
		base, ok = builtinDefaultTheme.Colors[slot]
		if !ok {
			return gfxgo.Color{}, false
		}
	}
	return xlsxApplyTint(base, tc.Tint), true
}

// xlsxMovedMatchMask 基于按新表序排列的旧表索引序列最长严格递增子序列(LIS)精确标记重排移动项
// 入参: oiSeq 按新工作表顺序排列的对应旧表索引切片
// 返回: []bool 与oiSeq等长的重排移动标记切片
func xlsxMovedMatchMask(oiSeq []int) []bool {
	n := len(oiSeq)
	moved := make([]bool, n)
	if n <= 1 {
		return moved
	}
	tails := make([]int, 0, n)
	prev := make([]int, n)
	for i := range prev {
		prev[i] = -1
	}
	for i, v := range oiSeq {
		lo, hi := 0, len(tails)
		for lo < hi {
			mid := (lo + hi) / 2
			if oiSeq[tails[mid]] < v {
				lo = mid + 1
			} else {
				hi = mid
			}
		}
		if lo > 0 {
			prev[i] = tails[lo-1]
		}
		if lo == len(tails) {
			tails = append(tails, i)
		} else {
			tails[lo] = i
		}
	}
	inLIS := make([]bool, n)
	for idx := tails[len(tails)-1]; idx >= 0; idx = prev[idx] {
		inLIS[idx] = true
	}
	for i := range moved {
		moved[i] = !inLIS[i]
	}
	return moved
}

// xlsxCellCompareValue 提取单元格用于比对与展示的规范化值文本
// 入参: cell 目标单元格
// 返回: string 规范化文本值
func xlsxCellCompareValue(cell Cell) string {
	switch cell.Type {
	case CellEmpty:
		if rich := cell.richText(); len(rich) > 0 {
			var sb strings.Builder
			for _, run := range rich {
				sb.WriteString(run.Text)
			}
			return sb.String()
		}
		if cell.Text != "" {
			return cell.Text
		}
		return cell.Raw
	case CellBool:
		if parseXMLBoolAttr(strings.TrimSpace(cell.Raw)) || strings.EqualFold(strings.TrimSpace(cell.Text), "true") {
			return "TRUE"
		}
		return "FALSE"
	case CellError:
		if cell.Text != "" {
			return cell.Text
		}
		return cell.Raw
	case CellNumber, CellDate:
		if cell.Raw != "" {
			return cell.Raw
		}
		return cell.Text
	default:
		if rich := cell.richText(); len(rich) > 0 {
			var sb strings.Builder
			for _, run := range rich {
				sb.WriteString(run.Text)
			}
			if sb.Len() > 0 {
				return sb.String()
			}
		}
		if cell.Text != "" {
			return cell.Text
		}
		return cell.Raw
	}
}

// xlsxCellCompareNumeric 提取数值或日期单元格的有限浮点数值以支持数值容差比较
// 入参: cell 目标单元格, date1904 所属工作簿1904历法标志
// 返回: float64 有限数值, bool 是否为可按数值容差比较的数值/日期单元格
func xlsxCellCompareNumeric(cell Cell, date1904 bool) (float64, bool) {
	if cell.Type != CellNumber && cell.Type != CellDate {
		return 0, false
	}
	raw := strings.TrimSpace(cell.Raw)
	if raw == "" {
		raw = strings.TrimSpace(cell.Text)
	}
	if raw == "" {
		return 0, false
	}
	if fv, err := strconv.ParseFloat(raw, 64); err == nil && isFiniteFloat(fv) {
		return fv, true
	}
	if cell.Type == CellDate {
		if ser, ok := xlsxParseISODate(raw, date1904); ok && isFiniteFloat(ser) {
			return ser, true
		}
	}
	return 0, false
}

// xlsxBuildSharedFormulaMasters 收集工作表内全部共享公式组的主格位置与基准公式文本
// 入参: s 目标工作表
// 返回: map[int]xlsxSharedMasterInfo 共享组索引到主格信息的映射
func xlsxBuildSharedFormulaMasters(s *Sheet) map[int]xlsxSharedMasterInfo {
	if s == nil || len(s.Rows) == 0 {
		return nil
	}
	var masters map[int]xlsxSharedMasterInfo
	for _, r := range xlsxSortedRowKeys(s.Rows) {
		cols := s.Rows[r]
		for _, c := range xlsxSortedColKeys(cols) {
			cell := cols[c]
			if !strings.EqualFold(cell.formulaType(), "shared") || cell.formulaSharedIndex() < 0 || cell.formula() == "" {
				continue
			}
			if masters == nil {
				masters = make(map[int]xlsxSharedMasterInfo)
			}
			si := cell.formulaSharedIndex()
			if _, exists := masters[si]; !exists || cell.formulaRef() != "" {
				masters[si] = xlsxSharedMasterInfo{row: r, col: c, formula: cell.formula()}
			}
		}
	}
	return masters
}

// xlsxCellFormulaDesc 返回单元格规范化公式签名（支持普通、共享展开、数组、动态数组与模拟运算表）
// 入参: r 0基行号, c 0基列号, cell 目标单元格, masters 共享公式主格映射
// 返回: string 规范化公式描述字符串
func xlsxCellFormulaDesc(r, c int, cell Cell, masters map[int]xlsxSharedMasterInfo) string {
	if !xlsxCellHasFormula(cell) {
		return ""
	}
	if strings.EqualFold(cell.formulaType(), "dataTable") {
		return fmt.Sprintf("dataTable(ref=%s,dt2D=%t,dtr=%t,r1=%s,r2=%s,del1=%t,del2=%t)", cell.formulaRef(), cell.dataTable2D(), cell.dataTableRow(), cell.dataTableR1(), cell.dataTableR2(), cell.dataTableDel1(), cell.dataTableDel2())
	}
	f := strings.TrimSpace(cell.formula())
	if strings.EqualFold(cell.formulaType(), "shared") && cell.formulaSharedIndex() >= 0 && masters != nil {
		if m, ok := masters[cell.formulaSharedIndex()]; ok && m.formula != "" {
			if f == "" {
				if r != m.row || c != m.col {
					f = strings.TrimSpace(xlsxShiftFormula(m.formula, r-m.row, c-m.col))
				} else {
					f = strings.TrimSpace(m.formula)
				}
			}
		}
	}
	f = strings.TrimPrefix(f, "=")
	if cell.DynamicArray {
		return "da:" + f
	}
	if strings.EqualFold(cell.formulaType(), "array") {
		return "array[" + cell.formulaRef() + "]:" + f
	}
	return f
}

// xlsxColorSignature 将静态颜色或主题槽位颜色归一化为确定性视觉颜色指纹
// 入参: c 静态颜色指针, tc 主题色槽位指针, td 所属工作簿有效主题数据
// 返回: string 颜色指纹文本
func xlsxColorSignature(c *gfxgo.Color, tc *CellThemeColor, td *themeData) string {
	if tc != nil {
		if rc, ok := xlsxResolveThemeSlotColor(td, tc); ok {
			return xlsxFormatColorRGBA(rc)
		}
	}
	if c != nil {
		return xlsxFormatColorRGBA(*c)
	}
	return ""
}

// xlsxBorderSignature 生成单侧或对角线边框的确定性样式指纹
// 入参: b 边框指针, td 所属工作簿有效主题数据
// 返回: string 边框样式指纹
func xlsxBorderSignature(b *CellBorder, td *themeData) string {
	if b == nil || b.Style == "" {
		return ""
	}
	return b.Style + ":" + xlsxColorSignature(b.Color, b.ThemeColor, td)
}

// xlsxNumberFormatSignature 规范化单元格样式数字格式（将内置FormatID映射至标准格式码）
// 入参: st 单元格样式指针
// 返回: string 规范化数字格式字符串
func xlsxNumberFormatSignature(st *CellStyle) string {
	if st == nil {
		return "General"
	}
	if st.NumberFormat != "" {
		return st.NumberFormat
	}
	if st.NumberFormatID > 0 {
		if code, ok := xlsxBuiltinNumFmts[st.NumberFormatID]; ok {
			return code
		}
		return "#" + strconv.Itoa(st.NumberFormatID)
	}
	return "General"
}

// xlsxStyleSignature 生成单元格有效样式的确定性完整指纹（涵盖字体、填充、渐变、边框、对齐、数字格式与保护）
// 入参: st 单元格样式指针, td 所属工作簿有效主题数据
// 返回: string 样式指纹字符串
func xlsxStyleSignature(st *CellStyle, td *themeData) string {
	if st == nil {
		return ""
	}
	var sb strings.Builder
	sb.WriteString("f:")
	sb.WriteString(st.FontFamily)
	sb.WriteByte('|')
	sb.WriteString(st.FontScheme)
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatFloat(st.FontSize, 'f', 2, 64))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatBool(st.Bold))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatBool(st.Italic))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatBool(st.Underline))
	sb.WriteByte('|')
	sb.WriteString(st.UnderlineStyle)
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatBool(st.Strikeout))
	sb.WriteByte('|')
	sb.WriteString(st.FontBaseline)
	sb.WriteByte('|')
	sb.WriteString(xlsxColorSignature(st.FontColor, st.FontThemeColor, td))
	sb.WriteString(";bg:")
	sb.WriteString(st.FillPattern)
	sb.WriteByte('|')
	sb.WriteString(xlsxColorSignature(st.FillColor, st.FillThemeColor, td))
	sb.WriteByte('|')
	sb.WriteString(xlsxColorSignature(st.FillBackgroundColor, nil, td))
	if st.GradientFill != nil {
		sb.WriteString("|g:")
		sb.WriteString(st.GradientFill.Type)
		sb.WriteByte(',')
		sb.WriteString(strconv.FormatFloat(st.GradientFill.Degree, 'f', 2, 64))
		for _, stop := range st.GradientFill.Stops {
			sb.WriteByte(',')
			sb.WriteString(strconv.FormatFloat(stop.Offset, 'f', 4, 64))
			sb.WriteByte(':')
			sb.WriteString(xlsxFormatColorRGBA(stop.Color))
		}
	}
	sb.WriteString(";bd:")
	for i := 0; i < 4; i++ {
		if i > 0 {
			sb.WriteByte(',')
		}
		sb.WriteString(xlsxBorderSignature(st.Borders[i], td))
	}
	sb.WriteByte('|')
	sb.WriteString(xlsxBorderSignature(st.Diagonal, td))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatBool(st.DiagonalUp))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatBool(st.DiagonalDown))
	sb.WriteString(";al:")
	sb.WriteString(st.Align)
	sb.WriteByte('|')
	sb.WriteString(st.VerticalAlign)
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatBool(st.WrapText))
	sb.WriteByte('|')
	sb.WriteString(strconv.Itoa(st.TextRotation))
	sb.WriteByte('|')
	sb.WriteString(strconv.Itoa(st.Indent))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatBool(st.ShrinkToFit))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatBool(st.JustifyLastLine))
	sb.WriteByte('|')
	sb.WriteString(strconv.Itoa(st.ReadingOrder))
	sb.WriteString(";nf:")
	sb.WriteString(xlsxNumberFormatSignature(st))
	if st.Locked != nil {
		sb.WriteString(";lk:")
		sb.WriteString(strconv.FormatBool(*st.Locked))
	}
	if st.Hidden != nil {
		sb.WriteString(";hd:")
		sb.WriteString(strconv.FormatBool(*st.Hidden))
	}
	return sb.String()
}

// xlsxRichRunsStyleSignature 生成富文本片段列表的样式指纹以检出纯文本不变时的字符格式变更
// 入参: runs 富文本片段切片, td 所属工作簿有效主题数据
// 返回: string 富文本样式指纹字符串
func xlsxRichRunsStyleSignature(runs []CellRichRun, td *themeData) string {
	if len(runs) == 0 {
		return ""
	}
	var sb strings.Builder
	for i, run := range runs {
		if i > 0 {
			sb.WriteByte('\x1e')
		}
		sb.WriteString(run.Text)
		sb.WriteByte('\x1f')
		sb.WriteString(run.FontFamily)
		sb.WriteByte('|')
		sb.WriteString(strconv.FormatFloat(run.FontSize, 'f', 2, 64))
		sb.WriteByte('|')
		sb.WriteString(strconv.FormatBool(run.Bold))
		sb.WriteByte('|')
		sb.WriteString(strconv.FormatBool(run.Italic))
		sb.WriteByte('|')
		sb.WriteString(strconv.FormatBool(run.Underline))
		sb.WriteByte('|')
		sb.WriteString(run.UnderlineStyle)
		sb.WriteByte('|')
		sb.WriteString(strconv.FormatBool(run.Strikeout))
		sb.WriteByte('|')
		sb.WriteString(run.FontBaseline)
		sb.WriteByte('|')
		sb.WriteString(xlsxColorSignature(run.Color, run.ThemeColor, td))
	}
	return sb.String()
}

// xlsxCellLinkSignature 提取单元格直接超链接或覆盖该格的区域超链接签名
// 入参: s 目标工作表, r 0基行号, c 0基列号, cell 单元格值
// 返回: string 超链接签名字符串
func xlsxCellLinkSignature(s *Sheet, r, c int, cell Cell) string {
	uri, loc, tip := cell.linkURI(), cell.linkLocation(), cell.linkTooltip()
	if uri == "" && loc == "" && s != nil {
		for _, rhl := range s.rangeHyperlinks {
			if r >= rhl.rng.StartRow && r <= rhl.rng.EndRow && c >= rhl.rng.StartCol && c <= rhl.rng.EndCol {
				uri, loc, tip = rhl.uri, rhl.location, rhl.tooltip
				break
			}
		}
	}
	if uri == "" && loc == "" && tip == "" {
		return ""
	}
	return uri + "|" + loc + "|" + tip
}

// xlsxBuildCommentMap 将工作表全部传统批注与现代对话式批注（含回复）按单元格坐标确定性聚合为可比较文本映射
// 入参: s 目标工作表
// 返回: map[[2]int]string 坐标到聚合批注描述文本的映射
func xlsxBuildCommentMap(s *Sheet) map[[2]int]string {
	if s == nil || len(s.Comments) == 0 {
		return nil
	}
	grouped := make(map[[2]int][]SheetComment)
	for _, cm := range s.Comments {
		k := [2]int{cm.Row, cm.Col}
		grouped[k] = append(grouped[k], cm)
	}
	out := make(map[[2]int]string, len(grouped))
	for k, list := range grouped {
		sort.Slice(list, func(i, j int) bool {
			if list[i].Threaded != list[j].Threaded {
				return !list[i].Threaded
			}
			iReply := list[i].ParentID != ""
			jReply := list[j].ParentID != ""
			if iReply != jReply {
				return !iReply
			}
			if list[i].Date != list[j].Date {
				return list[i].Date < list[j].Date
			}
			if list[i].Author != list[j].Author {
				return list[i].Author < list[j].Author
			}
			return list[i].Text < list[j].Text
		})
		var sb strings.Builder
		for i, cm := range list {
			if i > 0 {
				sb.WriteString("\n")
			}
			txt := cm.Text
			if txt == "" && len(cm.RichText) > 0 {
				var rsb strings.Builder
				for _, run := range cm.RichText {
					rsb.WriteString(run.Text)
				}
				txt = rsb.String()
			}
			if cm.Author != "" {
				sb.WriteString(cm.Author)
				sb.WriteString(": ")
			}
			if cm.Threaded && cm.Done {
				sb.WriteString("[done] ")
			}
			sb.WriteString(txt)
		}
		out[k] = sb.String()
	}
	return out
}

// xlsxCollectSheetCompareFeatures 提取单张工作表用于相似度匹配的单元格、结构化表格与合并单元格特征集合
// 入参: s 工作表指针
// 返回: map[string]struct{} 特征键集合
func xlsxCollectSheetCompareFeatures(s *Sheet) map[string]struct{} {
	if s == nil {
		return nil
	}
	feats := make(map[string]struct{})
	masters := xlsxBuildSharedFormulaMasters(s)
	for r, cols := range s.Rows {
		for c, cell := range cols {
			val := xlsxCellCompareValue(cell)
			f := xlsxCellFormulaDesc(r, c, cell, masters)
			if val == "" && f == "" {
				continue
			}
			key := strconv.Itoa(r) + "," + strconv.Itoa(c) + "=" + val + "|" + f
			feats[key] = struct{}{}
		}
	}
	for _, tbl := range s.Tables {
		feats["tbl:"+strings.ToLower(tbl.Name)+":"+xlsxFormatRangeRef(tbl.Ref)] = struct{}{}
	}
	for _, m := range s.Merges {
		feats["mrg:"+xlsxFormatRangeRef(m)] = struct{}{}
	}
	return feats
}

// xlsxSheetFeatureSimilarity 基于预提取特征集合计算两张工作表的Jaccard综合相似度[0,1]
// 入参: fa 源工作表特征集合, fb 目标工作表特征集合
// 返回: float64 综合相似度分值
func xlsxSheetFeatureSimilarity(fa, fb map[string]struct{}) float64 {
	if len(fa) == 0 || len(fb) == 0 {
		return 0
	}
	small, large := fa, fb
	if len(small) > len(large) {
		small, large = large, small
	}
	inter := 0
	for k := range small {
		if _, ok := large[k]; ok {
			inter++
		}
	}
	union := len(fa) + len(fb) - inter
	if union == 0 {
		return 0
	}
	return float64(inter) / float64(union)
}

// xlsxSheetSimilarity 计算两张工作表的内容与结构综合相似度[0,1]以支持改名工作表匹配
// 入参: a 源工作表, b 目标工作表
// 返回: float64 综合相似度分值
func xlsxSheetSimilarity(a, b *Sheet) float64 {
	if a == nil || b == nil {
		return 0
	}
	return xlsxSheetFeatureSimilarity(xlsxCollectSheetCompareFeatures(a), xlsxCollectSheetCompareFeatures(b))
}

// xlsxCompareSheetTables 比对两张工作表的结构化表格定义增删改差异
// 入参: a 源工作表, b 目标工作表, ignoreFmt 是否忽略表样式与条纹开关差异
// 返回: []string 确定性排序的表差异描述列表
func xlsxCompareSheetTables(a, b *Sheet, ignoreFmt bool) []string {
	if (a == nil || len(a.Tables) == 0) && (b == nil || len(b.Tables) == 0) {
		return nil
	}
	mapA := make(map[string]SheetTable)
	mapB := make(map[string]SheetTable)
	keys := make(map[string]struct{})
	if a != nil {
		for _, t := range a.Tables {
			k := strings.ToLower(strings.TrimSpace(t.Name))
			mapA[k] = t
			keys[k] = struct{}{}
		}
	}
	if b != nil {
		for _, t := range b.Tables {
			k := strings.ToLower(strings.TrimSpace(t.Name))
			mapB[k] = t
			keys[k] = struct{}{}
		}
	}
	sortedKeys := make([]string, 0, len(keys))
	for k := range keys {
		sortedKeys = append(sortedKeys, k)
	}
	sort.Strings(sortedKeys)
	colsSig := func(cols []SheetTableColumn) string {
		var sb strings.Builder
		for i, col := range cols {
			if i > 0 {
				sb.WriteByte('|')
			}
			sb.WriteString(col.Name)
			sb.WriteByte(':')
			sb.WriteString(col.TotalsRowLabel)
			sb.WriteByte(':')
			sb.WriteString(col.TotalsRowFunction)
			sb.WriteByte(':')
			sb.WriteString(col.TotalsRowFormula)
			sb.WriteByte(':')
			sb.WriteString(col.CalculatedColumnFormula)
		}
		return sb.String()
	}
	var diffs []string
	for _, k := range sortedKeys {
		ta, okA := mapA[k]
		tb, okB := mapB[k]
		if okA && !okB {
			diffs = append(diffs, "table removed: "+ta.Name)
			continue
		}
		if !okA && okB {
			diffs = append(diffs, "table added: "+tb.Name)
			continue
		}
		var parts []string
		if xlsxFormatRangeRef(ta.Ref) != xlsxFormatRangeRef(tb.Ref) {
			parts = append(parts, "range")
		}
		if colsSig(ta.Columns) != colsSig(tb.Columns) {
			parts = append(parts, "columns")
		}
		if ta.HeaderRowCount != tb.HeaderRowCount || ta.TotalsRowCount != tb.TotalsRowCount || ta.TotalsRowShown != tb.TotalsRowShown {
			parts = append(parts, "totals/header")
		}
		if !ignoreFmt && (ta.StyleName != tb.StyleName || ta.ShowFirstColumn != tb.ShowFirstColumn || ta.ShowLastColumn != tb.ShowLastColumn || ta.ShowRowStripes != tb.ShowRowStripes || ta.ShowColumnStripes != tb.ShowColumnStripes) {
			parts = append(parts, "style")
		}
		if len(parts) > 0 {
			diffs = append(diffs, "table modified: "+tb.Name+" ("+strings.Join(parts, ", ")+")")
		}
	}
	return diffs
}

// xlsxCFStyleSignature 生成条件格式DXF差分样式的确定性指纹
// 入参: st 条件格式差分样式指针, td 所属工作簿有效主题数据
// 返回: string DXF样式指纹字符串
func xlsxCFStyleSignature(st *ConditionalFormatStyle, td *themeData) string {
	if st == nil {
		return ""
	}
	boolPtr := func(b *bool) string {
		if b == nil {
			return "-"
		}
		return strconv.FormatBool(*b)
	}
	var sb strings.Builder
	sb.WriteString(st.FontFamily)
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatFloat(st.FontSize, 'f', 2, 64))
	sb.WriteByte('|')
	sb.WriteString(boolPtr(st.Bold))
	sb.WriteByte('|')
	sb.WriteString(boolPtr(st.Italic))
	sb.WriteByte('|')
	sb.WriteString(boolPtr(st.Underline))
	sb.WriteByte('|')
	sb.WriteString(st.UnderlineStyle)
	sb.WriteByte('|')
	sb.WriteString(boolPtr(st.Strikeout))
	sb.WriteByte('|')
	sb.WriteString(xlsxColorSignature(st.FontColor, nil, td))
	sb.WriteByte('|')
	sb.WriteString(st.FillPattern)
	sb.WriteByte('|')
	sb.WriteString(xlsxColorSignature(st.FillColor, nil, td))
	sb.WriteByte('|')
	sb.WriteString(xlsxColorSignature(st.FillBackgroundColor, nil, td))
	sb.WriteByte('|')
	for i := 0; i < 4; i++ {
		sb.WriteString(xlsxBorderSignature(st.Borders[i], td))
		sb.WriteByte(',')
	}
	sb.WriteString(xlsxBorderSignature(st.InsideH, td))
	sb.WriteByte(',')
	sb.WriteString(xlsxBorderSignature(st.InsideV, td))
	sb.WriteByte(',')
	sb.WriteString(xlsxBorderSignature(st.Diagonal, td))
	sb.WriteByte('|')
	sb.WriteString(st.NumberFormat)
	return sb.String()
}

// xlsxCompareConditionalFormats 比对两张工作表的条件格式区域、规则类型、优先级、公式与样式差异
// 入参: a 源工作表, b 目标工作表, tdA 源有效主题, tdB 目标有效主题, ignoreFmt 是否忽略DXF样式差异
// 返回: []string 确定性排序的条件格式差异描述列表
func xlsxCompareConditionalFormats(a, b *Sheet, tdA, tdB *themeData, ignoreFmt bool) []string {
	if (a == nil || len(a.ConditionalFormats) == 0) && (b == nil || len(b.ConditionalFormats) == 0) {
		return nil
	}
	normSqref := func(cf ConditionalFormatting) string {
		if len(cf.Ranges) > 0 {
			parts := make([]string, len(cf.Ranges))
			for i, r := range cf.Ranges {
				parts[i] = xlsxFormatRangeRef(r)
			}
			sort.Strings(parts)
			return strings.Join(parts, " ")
		}
		fields := strings.Fields(cf.RangeRef)
		sort.Strings(fields)
		return strings.Join(fields, " ")
	}
	ruleSig := func(rl ConditionalFormatRule, td *themeData) string {
		var sb strings.Builder
		sb.WriteString(rl.Type)
		sb.WriteByte('|')
		sb.WriteString(strconv.Itoa(rl.Priority))
		sb.WriteByte('|')
		sb.WriteString(strconv.FormatBool(rl.StopIfTrue))
		sb.WriteByte('|')
		sb.WriteString(rl.Operator)
		sb.WriteByte('|')
		sb.WriteString(strings.Join(rl.Formulas, ","))
		sb.WriteByte('|')
		sb.WriteString(rl.Text)
		sb.WriteByte('|')
		sb.WriteString(rl.TimePeriod)
		sb.WriteByte('|')
		sb.WriteString(strconv.Itoa(rl.Rank))
		sb.WriteByte('|')
		sb.WriteString(strconv.FormatBool(rl.Percent))
		sb.WriteByte('|')
		sb.WriteString(strconv.FormatBool(rl.Bottom))
		if rl.AboveAverage != nil {
			sb.WriteString("|aa=")
			sb.WriteString(strconv.FormatBool(*rl.AboveAverage))
		}
		sb.WriteByte('|')
		sb.WriteString(strconv.FormatBool(rl.EqualAverage))
		sb.WriteByte('|')
		sb.WriteString(strconv.Itoa(rl.StdDev))
		sb.WriteByte('|')
		sb.WriteString(rl.IconSetName)
		for _, v := range rl.Values {
			sb.WriteByte(';')
			sb.WriteString(v.Type)
			sb.WriteByte(':')
			sb.WriteString(v.Value)
		}
		if !ignoreFmt {
			for _, c := range rl.Colors {
				sb.WriteByte(';')
				sb.WriteString(xlsxFormatColorRGBA(c))
			}
			sb.WriteString("|st=")
			sb.WriteString(xlsxCFStyleSignature(rl.Style, td))
		}
		return sb.String()
	}
	buildMap := func(s *Sheet, td *themeData) map[string][]string {
		m := make(map[string][]string)
		if s == nil {
			return m
		}
		for _, cf := range s.ConditionalFormats {
			k := normSqref(cf)
			for _, rl := range cf.Rules {
				m[k] = append(m[k], ruleSig(rl, td))
			}
		}
		for k := range m {
			sort.Strings(m[k])
		}
		return m
	}
	mA := buildMap(a, tdA)
	mB := buildMap(b, tdB)
	keys := make(map[string]struct{}, len(mA)+len(mB))
	for k := range mA {
		keys[k] = struct{}{}
	}
	for k := range mB {
		keys[k] = struct{}{}
	}
	sortedKeys := make([]string, 0, len(keys))
	for k := range keys {
		sortedKeys = append(sortedKeys, k)
	}
	sort.Strings(sortedKeys)
	var diffs []string
	for _, k := range sortedKeys {
		ra, okA := mA[k]
		rb, okB := mB[k]
		if okA && !okB {
			diffs = append(diffs, "conditional formatting removed: "+k)
			continue
		}
		if !okA && okB {
			diffs = append(diffs, "conditional formatting added: "+k)
			continue
		}
		if !slices.Equal(ra, rb) {
			diffs = append(diffs, "conditional formatting modified: "+k)
		}
	}
	return diffs
}

// xlsxCompareMerges 比对两张工作表的合并单元格区域增删差异
// 入参: a 源工作表, b 目标工作表
// 返回: []string 确定性排序的合并区域差异描述列表
func xlsxCompareMerges(a, b *Sheet) []string {
	setA := make(map[string]struct{})
	setB := make(map[string]struct{})
	if a != nil {
		for _, m := range a.Merges {
			setA[xlsxFormatRangeRef(m)] = struct{}{}
		}
	}
	if b != nil {
		for _, m := range b.Merges {
			setB[xlsxFormatRangeRef(m)] = struct{}{}
		}
	}
	var removed, added []string
	for k := range setA {
		if _, ok := setB[k]; !ok {
			removed = append(removed, k)
		}
	}
	for k := range setB {
		if _, ok := setA[k]; !ok {
			added = append(added, k)
		}
	}
	sort.Strings(removed)
	sort.Strings(added)
	diffs := make([]string, 0, len(removed)+len(added))
	for _, k := range removed {
		diffs = append(diffs, "merge removed: "+k)
	}
	for _, k := range added {
		diffs = append(diffs, "merge added: "+k)
	}
	return diffs
}

// xlsxCompareDefinedNames 按全局与工作表作用域确定性比对两份工作簿的定义名称增删改差异（支持改名工作表作用域对齐）
// 入参: wbA 基准工作簿, wbB 目标工作簿, ignoreHidden 是否跳过隐藏工作表的局部定义名称, renamedSheets 基准簿小写旧表名到目标簿新表名映射
// 返回: []DefinedNameDiff 确定性排序的定义名称差异列表
func xlsxCompareDefinedNames(wbA, wbB *Workbook, ignoreHidden bool, renamedSheets map[string]string) []DefinedNameDiff {
	type dnItem struct {
		name    string
		scope   string
		formula string
		hidden  bool
		comment string
	}
	collect := func(wb *Workbook, renameMap map[string]string) map[string]dnItem {
		m := make(map[string]dnItem)
		if wb == nil {
			return m
		}
		for _, dn := range wb.DefinedNames {
			scope := ""
			if dn.HasLocalSheetID {
				if dn.LocalSheetID < 0 || dn.LocalSheetID >= len(wb.Sheets) || wb.Sheets[dn.LocalSheetID] == nil {
					continue
				}
				sh := wb.Sheets[dn.LocalSheetID]
				if ignoreHidden && (sh.Hidden || sh.VeryHidden) {
					continue
				}
				scope = sh.Name
				if len(renameMap) > 0 {
					if mapped, ok := renameMap[strings.ToLower(scope)]; ok {
						scope = mapped
					}
				}
			}
			key := strings.ToLower(scope) + "\x00" + strings.ToLower(dn.Name)
			m[key] = dnItem{
				name:    dn.Name,
				scope:   scope,
				formula: strings.TrimPrefix(strings.TrimSpace(dn.Formula), "="),
				hidden:  dn.Hidden,
				comment: dn.Comment,
			}
		}
		return m
	}
	mA := collect(wbA, renamedSheets)
	mB := collect(wbB, nil)
	keys := make(map[string]struct{}, len(mA)+len(mB))
	for k := range mA {
		keys[k] = struct{}{}
	}
	for k := range mB {
		keys[k] = struct{}{}
	}
	sortedKeys := make([]string, 0, len(keys))
	for k := range keys {
		sortedKeys = append(sortedKeys, k)
	}
	sort.Strings(sortedKeys)
	var diffs []DefinedNameDiff
	for _, k := range sortedKeys {
		da, okA := mA[k]
		db, okB := mB[k]
		if okA && !okB {
			diffs = append(diffs, DefinedNameDiff{Kind: WorkbookDiffRemoved, Name: da.name, Scope: da.scope, OldFormula: da.formula})
			continue
		}
		if !okA && okB {
			diffs = append(diffs, DefinedNameDiff{Kind: WorkbookDiffAdded, Name: db.name, Scope: db.scope, NewFormula: db.formula})
			continue
		}
		if da.formula != db.formula || da.hidden != db.hidden || da.comment != db.comment {
			diffs = append(diffs, DefinedNameDiff{Kind: WorkbookDiffModified, Name: db.name, Scope: db.scope, OldFormula: da.formula, NewFormula: db.formula})
		}
	}
	return diffs
}

// xlsxBakeCellStyleThemeColors 按源主题配色将CellStyle内的字体、填充与边框主题色烘焙为静态RGB颜色并清除主题槽位引用
// 入参: st 目标单元格样式指针, td 源有效主题配色数据
func xlsxBakeCellStyleThemeColors(st *CellStyle, td *themeData) {
	if st == nil {
		return
	}
	if st.FontThemeColor != nil {
		if c, ok := xlsxResolveThemeSlotColor(td, st.FontThemeColor); ok {
			st.FontColor = &c
			st.FontThemeColor = nil
			st.fontColorAuto = false
		}
	}
	if st.FillThemeColor != nil {
		if c, ok := xlsxResolveThemeSlotColor(td, st.FillThemeColor); ok {
			st.FillColor = &c
			st.FillThemeColor = nil
		}
	}
	for i := 0; i < 4; i++ {
		if st.Borders[i] != nil && st.Borders[i].ThemeColor != nil {
			if c, ok := xlsxResolveThemeSlotColor(td, st.Borders[i].ThemeColor); ok {
				st.Borders[i].Color = &c
				st.Borders[i].ThemeColor = nil
			}
		}
	}
	if st.Diagonal != nil && st.Diagonal.ThemeColor != nil {
		if c, ok := xlsxResolveThemeSlotColor(td, st.Diagonal.ThemeColor); ok {
			st.Diagonal.Color = &c
			st.Diagonal.ThemeColor = nil
		}
	}
}

// xlsxBakeRichRunsThemeColors 按源主题配色将富文本片段切片中的主题色烘焙为静态RGB颜色
// 入参: runs 富文本片段切片, td 源有效主题配色数据
func xlsxBakeRichRunsThemeColors(runs []CellRichRun, td *themeData) {
	for i := range runs {
		if runs[i].ThemeColor != nil {
			if c, ok := xlsxResolveThemeSlotColor(td, runs[i].ThemeColor); ok {
				runs[i].Color = &c
				runs[i].ThemeColor = nil
			}
		}
	}
}

// xlsxBakeCFStyleThemeColors 按源主题配色将条件格式DXF差分样式边框中的主题色烘焙为静态RGB颜色
// 入参: st 条件格式差分样式指针, td 源有效主题配色数据
func xlsxBakeCFStyleThemeColors(st *ConditionalFormatStyle, td *themeData) {
	if st == nil {
		return
	}
	bakeBorder := func(b *CellBorder) {
		if b != nil && b.ThemeColor != nil {
			if c, ok := xlsxResolveThemeSlotColor(td, b.ThemeColor); ok {
				b.Color = &c
				b.ThemeColor = nil
			}
		}
	}
	for i := 0; i < 4; i++ {
		bakeBorder(st.Borders[i])
	}
	bakeBorder(st.InsideH)
	bakeBorder(st.InsideV)
	bakeBorder(st.Diagonal)
}

// xlsxBakeChartThemeColors 按源主题accent配色为未显式设色的结构化图表系列固化静态RGB颜色并清理仍含schemeClr的透传XML部件（饼图/圆环图单系列保留按点自动配色）
// 入参: ch 目标公开图表指针, td 源有效主题配色数据
func xlsxBakeChartThemeColors(ch *Chart, td *themeData) {
	if ch == nil {
		return
	}
	accents := [6]string{"accent1", "accent2", "accent3", "accent4", "accent5", "accent6"}
	th := td
	if th == nil {
		th = builtinDefaultTheme
	}
	changed := false
	for i := range ch.Series {
		ser := &ch.Series[i]
		slot := accents[i%len(accents)]
		c, ok := th.Colors[slot]
		if !ok {
			c = builtinDefaultTheme.Colors[slot]
		}
		effType := ser.Type
		if effType == "" {
			effType = ch.Type
		}
		isPieLike := effType == ChartPie || effType == ChartPie3D || effType == ChartDoughnut || effType == ChartOfPie
		if isPieLike && len(ch.Series) == 1 && (ser.VaryColors == nil || *ser.VaryColors) {
			continue
		}
		isLineLike := effType == ChartLine || effType == ChartScatter || effType == ChartRadar
		if isLineLike {
			if ser.Stroke == nil {
				ser.Stroke = &SceneStroke{Paint: ScenePaint{Kind: ScenePaintSolid, Color: c}, Width: 2.25}
				changed = true
			}
		} else if ser.Fill == nil {
			ser.Fill = &ScenePaint{Kind: ScenePaintSolid, Color: c}
			changed = true
		}
	}
	if len(ch.Series) > 0 && (changed || bytes.Contains(ch.RawXML, []byte("schemeClr"))) {
		ch.RawXML = nil
		ch.hasOrigFingerprint = false
		ch.hasOrigSeriesFingerprint = false
	}
	if changed || bytes.Contains(ch.StyleXML, []byte("schemeClr")) {
		ch.StyleXML = nil
	}
	if changed || bytes.Contains(ch.ColorStyleXML, []byte("schemeClr")) {
		ch.ColorStyleXML = nil
	}
}

// xlsxBakeSheetThemeColors 按源主题配色统一烘焙单张导入工作表中所有单元格、行列、富文本、批注、条件格式与图表的主题色
// 入参: s 导入后的目标工作表, srcTD 源工作簿有效主题配色数据
func xlsxBakeSheetThemeColors(s *Sheet, srcTD *themeData) {
	if s == nil {
		return
	}
	for _, st := range s.RowStyles {
		xlsxBakeCellStyleThemeColors(st, srcTD)
	}
	for _, st := range s.ColStyles {
		xlsxBakeCellStyleThemeColors(st, srcTD)
	}
	for i := range s.colStyleRanges {
		xlsxBakeCellStyleThemeColors(s.colStyleRanges[i].style, srcTD)
	}
	for r, cols := range s.Rows {
		for c, cell := range cols {
			if cell.Style != nil {
				xlsxBakeCellStyleThemeColors(cell.Style, srcTD)
			}
			if rich := cell.richText(); len(rich) > 0 {
				xlsxBakeRichRunsThemeColors(rich, srcTD)
			}
			cols[c] = cell
		}
		s.Rows[r] = cols
	}
	for i := range s.Comments {
		if len(s.Comments[i].RichText) > 0 {
			xlsxBakeRichRunsThemeColors(s.Comments[i].RichText, srcTD)
		}
	}
	for i := range s.ConditionalFormats {
		for j := range s.ConditionalFormats[i].Rules {
			xlsxBakeCFStyleThemeColors(s.ConditionalFormats[i].Rules[j].Style, srcTD)
		}
	}
	for i := range s.Charts {
		xlsxBakeChartThemeColors(s.Charts[i].Chart, srcTD)
	}
}

// xlsxRewriteFormulaSheetNames 单遍词法扫描公式并将sheetMap命中的旧工作表名原子替换为新表名（跳过字符串字面量与外部链接）
// 入参: formula 原始公式或区域引用文本, sheetMap 小写旧表名到新表名的映射
// 返回: string 重写表名后的公式文本
func xlsxRewriteFormulaSheetNames(formula string, sheetMap map[string]string) string {
	if formula == "" || len(sheetMap) == 0 {
		return formula
	}
	isIdentByte := func(c byte) bool {
		return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c == '.' || c >= 0x80
	}
	var out strings.Builder
	out.Grow(len(formula) + 16)
	i := 0
	n := len(formula)
	for i < n {
		c := formula[i]
		if c == '"' {
			start := i
			i++
			for i < n {
				if formula[i] == '"' {
					if i+1 < n && formula[i+1] == '"' {
						i += 2
						continue
					}
					i++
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
			var raw strings.Builder
			for i < n {
				if formula[i] == '\'' {
					if i+1 < n && formula[i+1] == '\'' {
						raw.WriteByte('\'')
						i += 2
						continue
					}
					i++
					break
				}
				raw.WriteByte(formula[i])
				i++
			}
			if i < n && formula[i] == '!' {
				token := raw.String()
				if !strings.ContainsAny(token, "[]\\/") {
					if newName, ok := sheetMap[strings.ToLower(token)]; ok {
						out.WriteString(xlsxQuoteSheetName(newName))
						out.WriteByte('!')
						i++
						continue
					}
					if colon := strings.IndexByte(token, ':'); colon > 0 && colon < len(token)-1 {
						left := token[:colon]
						right := token[colon+1:]
						changed := false
						if nl, ok := sheetMap[strings.ToLower(left)]; ok {
							left = nl
							changed = true
						}
						if nr, ok := sheetMap[strings.ToLower(right)]; ok {
							right = nr
							changed = true
						}
						if changed {
							combined := left + ":" + right
							out.WriteByte('\'')
							out.WriteString(strings.ReplaceAll(combined, "'", "''"))
							out.WriteString("'!")
							i++
							continue
						}
					}
				}
			}
			out.WriteString(formula[start:i])
			continue
		}
		if isIdentByte(c) && (i == 0 || (!isIdentByte(formula[i-1]) && formula[i-1] != ']' && formula[i-1] != '\'')) {
			start := i
			for i < n && isIdentByte(formula[i]) {
				i++
			}
			if i < n && formula[i] == '!' {
				name := formula[start:i]
				if newName, ok := sheetMap[strings.ToLower(name)]; ok {
					out.WriteString(xlsxQuoteSheetName(newName))
					out.WriteByte('!')
					i++
					continue
				}
			}
			if i < n && formula[i] == ':' {
				j := i + 1
				for j < n && isIdentByte(formula[j]) {
					j++
				}
				if j < n && formula[j] == '!' {
					left := formula[start:i]
					right := formula[i+1 : j]
					changed := false
					if nl, ok := sheetMap[strings.ToLower(left)]; ok {
						left = nl
						changed = true
					}
					if nr, ok := sheetMap[strings.ToLower(right)]; ok {
						right = nr
						changed = true
					}
					if changed {
						needsQ := xlsxSheetNameNeedsQuotes(left) || xlsxSheetNameNeedsQuotes(right)
						if needsQ {
							out.WriteByte('\'')
							out.WriteString(strings.ReplaceAll(left, "'", "''"))
							out.WriteByte(':')
							out.WriteString(strings.ReplaceAll(right, "'", "''"))
							out.WriteString("'!")
						} else {
							out.WriteString(left)
							out.WriteByte(':')
							out.WriteString(right)
							out.WriteByte('!')
						}
						i = j + 1
						continue
					}
				}
			}
			out.WriteString(formula[start:i])
			continue
		}
		out.WriteByte(c)
		i++
	}
	return out.String()
}

// xlsxRenameTableInFormula 单遍词法扫描公式并将结构化引用OldTable[...]中的表名替换为新表名（跳过字符串与单引号表名）
// 入参: formula 原始公式文本, tableMap 小写旧表名到新表名的映射
// 返回: string 重写结构化表引用后的公式文本
func xlsxRenameTableInFormula(formula string, tableMap map[string]string) string {
	if formula == "" || len(tableMap) == 0 {
		return formula
	}
	isIdent := func(c byte) bool {
		return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c == '.' || c == '\\' || c >= 0x80
	}
	var out strings.Builder
	out.Grow(len(formula) + 16)
	i := 0
	n := len(formula)
	for i < n {
		c := formula[i]
		if c == '"' {
			start := i
			i++
			for i < n {
				if formula[i] == '"' {
					if i+1 < n && formula[i+1] == '"' {
						i += 2
						continue
					}
					i++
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
					if i+1 < n && formula[i+1] == '\'' {
						i += 2
						continue
					}
					i++
					break
				}
				i++
			}
			out.WriteString(formula[start:i])
			continue
		}
		if isIdent(c) && (i == 0 || (!isIdent(formula[i-1]) && formula[i-1] != '\'' && formula[i-1] != '!' && formula[i-1] != ']')) {
			start := i
			for i < n && isIdent(formula[i]) {
				i++
			}
			ident := formula[start:i]
			if i < n && formula[i] == '[' {
				if newName, ok := tableMap[strings.ToLower(ident)]; ok {
					out.WriteString(newName)
					continue
				}
			}
			out.WriteString(ident)
			continue
		}
		out.WriteByte(c)
		i++
	}
	return out.String()
}

// xlsxCollectFormulaIdentifiers 词法扫描公式并收集所有可能对应工作簿定义名称的小写标识符集合
// 入参: formula 待扫描公式文本, out 输出小写标识符集合
func xlsxCollectFormulaIdentifiers(formula string, out map[string]bool) {
	if formula == "" || out == nil {
		return
	}
	isIdentStart := func(c byte) bool {
		return (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || c == '_' || c == '\\' || c >= 0x80
	}
	isIdent := func(c byte) bool {
		return isIdentStart(c) || (c >= '0' && c <= '9') || c == '.' || c == '?'
	}
	i := 0
	n := len(formula)
	for i < n {
		c := formula[i]
		if c == '"' {
			i++
			for i < n {
				if formula[i] == '"' {
					if i+1 < n && formula[i+1] == '"' {
						i += 2
						continue
					}
					i++
					break
				}
				i++
			}
			continue
		}
		if c == '\'' {
			i++
			for i < n {
				if formula[i] == '\'' {
					if i+1 < n && formula[i+1] == '\'' {
						i += 2
						continue
					}
					i++
					break
				}
				i++
			}
			continue
		}
		if isIdentStart(c) && (i == 0 || (!isIdent(formula[i-1]) && formula[i-1] != '$')) {
			start := i
			for i < n && isIdent(formula[i]) {
				i++
			}
			tok := formula[start:i]
			next := byte(0)
			if i < n {
				next = formula[i]
			}
			if next == '[' || next == '!' {
				continue
			}
			if next == ':' {
				j := i + 1
				for j < n && isIdent(formula[j]) {
					j++
				}
				if j < n && formula[j] == '!' {
					continue
				}
			}
			if _, _, err := CellNameToCoordinates(tok); err == nil {
				continue
			}
			up := strings.ToUpper(tok)
			if up == "TRUE" || up == "FALSE" {
				continue
			}
			out[strings.ToLower(tok)] = true
			continue
		}
		i++
	}
}

// xlsxRewriteRawChartFormulaXML 在纯RawXML透传图表字节中安全重写<c:f>、<cx:f>与默认命名空间<f>公式节点内的工作表名引用
// 入参: raw 原始图表XML字节, rewrite 公式改写函数
// 返回: []byte 改写后的图表XML字节, bool 是否发生变化
func xlsxRewriteRawChartFormulaXML(raw []byte, rewrite func(string) string) ([]byte, bool) {
	if len(raw) == 0 || rewrite == nil {
		return raw, false
	}
	s := string(raw)
	changed := false
	for _, tag := range [3]string{"c:f", "cx:f", "f"} {
		openTok := "<" + tag
		closeTok := "</" + tag + ">"
		var sb strings.Builder
		pos := 0
		for {
			idx := strings.Index(s[pos:], openTok)
			if idx < 0 {
				sb.WriteString(s[pos:])
				break
			}
			absOpen := pos + idx
			after := absOpen + len(openTok)
			if after >= len(s) || (s[after] != '>' && s[after] != ' ' && s[after] != '\t' && s[after] != '\n' && s[after] != '\r') {
				sb.WriteString(s[pos:after])
				pos = after
				continue
			}
			gt := strings.IndexByte(s[after:], '>')
			if gt < 0 {
				sb.WriteString(s[pos:])
				break
			}
			contentStart := after + gt + 1
			if s[contentStart-2] == '/' {
				sb.WriteString(s[pos:contentStart])
				pos = contentStart
				continue
			}
			closeIdx := strings.Index(s[contentStart:], closeTok)
			if closeIdx < 0 {
				sb.WriteString(s[pos:])
				break
			}
			contentEnd := contentStart + closeIdx
			orig := s[contentStart:contentEnd]
			decoded := decodeXMLText([]byte(orig))
			upd := rewrite(decoded)
			sb.WriteString(s[pos:contentStart])
			if upd != decoded {
				changed = true
				sb.Write(appendXMLEscaped(nil, upd))
			} else {
				sb.WriteString(orig)
			}
			sb.WriteString(closeTok)
			pos = contentEnd + len(closeTok)
		}
		s = sb.String()
	}
	if !changed {
		return raw, false
	}
	return []byte(s), true
}

// xlsxRewriteSheetReferences 统一重写单张导入工作表内单元格、表列、条件格式、数据验证、迷你图、控件、透视表与图表中的表名及结构化表引用
// 入参: sh 目标工作表, sheetMap 小写旧工作表名到新工作表名映射, tableMap 小写旧结构化表格名到新结构化表格名映射
func xlsxRewriteSheetReferences(sh *Sheet, sheetMap, tableMap map[string]string) {
	if sh == nil || (len(sheetMap) == 0 && len(tableMap) == 0) {
		return
	}
	rewrite := func(expr string) string {
		if expr == "" {
			return expr
		}
		res := expr
		if len(sheetMap) > 0 {
			res = xlsxRewriteFormulaSheetNames(res, sheetMap)
		}
		if len(tableMap) > 0 {
			res = xlsxRenameTableInFormula(res, tableMap)
		}
		return res
	}
	for r, cols := range sh.Rows {
		for c, cell := range cols {
			changed := false
			if cell.Extra != nil {
				if cell.Extra.Formula != "" {
					if nf := rewrite(cell.Extra.Formula); nf != cell.Extra.Formula {
						cell.Extra.Formula = nf
						changed = true
					}
				}
				if cell.Extra.sharedShiftedFormula != "" {
					cell.Extra.sharedShiftedFormula = ""
					changed = true
				}
				if cell.Extra.DataTableR1 != "" {
					if nr := rewrite(cell.Extra.DataTableR1); nr != cell.Extra.DataTableR1 {
						cell.Extra.DataTableR1 = nr
						changed = true
					}
				}
				if cell.Extra.DataTableR2 != "" {
					if nr := rewrite(cell.Extra.DataTableR2); nr != cell.Extra.DataTableR2 {
						cell.Extra.DataTableR2 = nr
						changed = true
					}
				}
				if cell.Extra.LinkLocation != "" {
					if nl := rewrite(cell.Extra.LinkLocation); nl != cell.Extra.LinkLocation {
						cell.Extra.LinkLocation = nl
						changed = true
					}
				}
			}
			if changed {
				cols[c] = cell
			}
		}
		sh.Rows[r] = cols
	}
	for i := range sh.rangeHyperlinks {
		if sh.rangeHyperlinks[i].location != "" {
			sh.rangeHyperlinks[i].location = rewrite(sh.rangeHyperlinks[i].location)
		}
	}
	for i := range sh.ConditionalFormats {
		for j := range sh.ConditionalFormats[i].Rules {
			for k := range sh.ConditionalFormats[i].Rules[j].Formulas {
				sh.ConditionalFormats[i].Rules[j].Formulas[k] = rewrite(sh.ConditionalFormats[i].Rules[j].Formulas[k])
			}
			for v := range sh.ConditionalFormats[i].Rules[j].Values {
				if strings.EqualFold(sh.ConditionalFormats[i].Rules[j].Values[v].Type, "formula") && sh.ConditionalFormats[i].Rules[j].Values[v].Value != "" {
					sh.ConditionalFormats[i].Rules[j].Values[v].Value = rewrite(sh.ConditionalFormats[i].Rules[j].Values[v].Value)
				}
			}
		}
	}
	for i := range sh.DataValidations {
		if sh.DataValidations[i].Formula1 != "" {
			sh.DataValidations[i].Formula1 = rewrite(sh.DataValidations[i].Formula1)
		}
		if sh.DataValidations[i].Formula2 != "" {
			sh.DataValidations[i].Formula2 = rewrite(sh.DataValidations[i].Formula2)
		}
	}
	for i := range sh.SparklineGroups {
		for j := range sh.SparklineGroups[i].Sparklines {
			if sh.SparklineGroups[i].Sparklines[j].Formula != "" {
				sh.SparklineGroups[i].Sparklines[j].Formula = rewrite(sh.SparklineGroups[i].Sparklines[j].Formula)
			}
		}
		if sh.SparklineGroups[i].DateAxisFormula != "" {
			sh.SparklineGroups[i].DateAxisFormula = rewrite(sh.SparklineGroups[i].DateAxisFormula)
		}
	}
	for i := range sh.FormControls {
		if sh.FormControls[i].LinkedCell != "" {
			sh.FormControls[i].LinkedCell = rewrite(sh.FormControls[i].LinkedCell)
		}
		if sh.FormControls[i].InputRange != "" {
			sh.FormControls[i].InputRange = rewrite(sh.FormControls[i].InputRange)
		}
	}
	for i := range sh.Tables {
		for j := range sh.Tables[i].Columns {
			if sh.Tables[i].Columns[j].CalculatedColumnFormula != "" {
				sh.Tables[i].Columns[j].CalculatedColumnFormula = rewrite(sh.Tables[i].Columns[j].CalculatedColumnFormula)
			}
			if sh.Tables[i].Columns[j].TotalsRowFormula != "" {
				sh.Tables[i].Columns[j].TotalsRowFormula = rewrite(sh.Tables[i].Columns[j].TotalsRowFormula)
			}
		}
	}
	for i := range sh.PivotTables {
		if sh.PivotTables[i].SourceSheet != "" {
			if ns, ok := sheetMap[strings.ToLower(sh.PivotTables[i].SourceSheet)]; ok {
				sh.PivotTables[i].SourceSheet = ns
				sh.PivotTables[i].origModified = true
			}
		}
	}
	for i := range sh.Charts {
		ch := sh.Charts[i].Chart
		if ch == nil {
			continue
		}
		chartChanged := false
		rewriteChart := func(expr string) string {
			upd := rewrite(expr)
			if upd != expr {
				chartChanged = true
			}
			return upd
		}
		if ch.TitleFormula != "" {
			ch.TitleFormula = rewriteChart(ch.TitleFormula)
		}
		for j := range ch.Series {
			xlsxRewriteChartSeriesFormulas(&ch.Series[j], rewriteChart)
		}
		if chartChanged {
			if len(ch.Series) > 0 {
				ch.RawXML = nil
				ch.hasOrigFingerprint = false
				ch.hasOrigSeriesFingerprint = false
			} else if len(ch.RawXML) > 0 {
				ch.RawXML, _ = xlsxRewriteRawChartFormulaXML(ch.RawXML, rewrite)
			}
		} else if len(ch.RawXML) > 0 {
			if upd, ok := xlsxRewriteRawChartFormulaXML(ch.RawXML, rewrite); ok {
				if len(ch.Series) > 0 {
					ch.RawXML = nil
					ch.hasOrigFingerprint = false
					ch.hasOrigSeriesFingerprint = false
				} else {
					ch.RawXML = upd
				}
			}
		}
	}
}

// xlsxAllocUniqueSheetName 基于规范化表名分配目标工作簿内全局唯一表名（不施加31字符截断，重名时追加" (2)"等后缀）
// 入参: used 已占用小写表名集合, rawName 原始期望表名, idx 默认回退表序索引
// 返回: string 唯一合法工作表名称
func xlsxAllocUniqueSheetName(used map[string]bool, rawName string, idx int) string {
	base := xlsxSanitizeSheetName(rawName, idx)
	if !used[strings.ToLower(base)] {
		used[strings.ToLower(base)] = true
		return base
	}
	for seq := 2; ; seq++ {
		cand := base + " (" + strconv.Itoa(seq) + ")"
		if !used[strings.ToLower(cand)] {
			used[strings.ToLower(cand)] = true
			return cand
		}
	}
}

// xlsxMergePeopleAndRemapComments 将源对话式批注作者档案去重合并至目标工作簿并重映射导入表全部批注PersonID与GUID
// 入参: dst 目标工作簿, srcPeople 源工作簿人物档案快照, sheets 待处理导入工作表切片, usedCommentGUIDs 目标已有批注GUID集合
func xlsxMergePeopleAndRemapComments(dst *Workbook, srcPeople []WorkbookPerson, sheets []*Sheet, usedCommentGUIDs map[string]bool) {
	if dst == nil || len(sheets) == 0 {
		return
	}
	usedPersonIDs := make(map[string]bool, len(dst.People))
	byID := make(map[string]string, len(dst.People))
	byUserKey := make(map[string]string, len(dst.People))
	personKey := func(p WorkbookPerson) string {
		if strings.TrimSpace(p.UserID) != "" {
			return "u:" + strings.ToLower(strings.TrimSpace(p.ProviderID)) + ":" + strings.ToLower(strings.TrimSpace(p.UserID))
		}
		if strings.TrimSpace(p.DisplayName) != "" {
			return "d:" + strings.ToLower(strings.TrimSpace(p.ProviderID)) + ":" + strings.ToLower(strings.TrimSpace(p.DisplayName))
		}
		return ""
	}
	for _, p := range dst.People {
		if p.ID != "" {
			up := strings.ToUpper(strings.TrimSpace(p.ID))
			usedPersonIDs[up] = true
			byID[up] = p.ID
		}
		if pk := personKey(p); pk != "" {
			byUserKey[pk] = p.ID
		}
	}
	srcByID := make(map[string]WorkbookPerson, len(srcPeople))
	for _, p := range srcPeople {
		if p.ID != "" {
			srcByID[strings.ToUpper(strings.TrimSpace(p.ID))] = p
		}
	}
	nextPIDSeq := 0
	allocPID := func() string {
		for {
			nextPIDSeq++
			cand := "{10000000-0000-0000-0000-" + xlsxFormatPad12(nextPIDSeq) + "}"
			up := strings.ToUpper(cand)
			if !usedPersonIDs[up] {
				usedPersonIDs[up] = true
				return cand
			}
		}
	}
	personRemap := make(map[string]string)
	ensurePerson := func(oldID, fallbackAuthor string) string {
		key := strings.ToUpper(strings.TrimSpace(oldID))
		if key == "" {
			return ""
		}
		if mapped, ok := personRemap[key]; ok {
			return mapped
		}
		sp, hasSrc := srcByID[key]
		if !hasSrc {
			if existingID, ok := byID[key]; ok {
				personRemap[key] = existingID
				return existingID
			}
			sp = WorkbookPerson{ID: oldID, DisplayName: fallbackAuthor}
			if sp.DisplayName == "" {
				sp.DisplayName = "Author"
			}
		}
		if pk := personKey(sp); pk != "" {
			if existingID, ok := byUserKey[pk]; ok {
				personRemap[key] = existingID
				return existingID
			}
		}
		newID := strings.TrimSpace(sp.ID)
		if newID == "" || usedPersonIDs[strings.ToUpper(newID)] {
			newID = allocPID()
		} else {
			usedPersonIDs[strings.ToUpper(newID)] = true
		}
		sp.ID = newID
		dst.People = append(dst.People, sp)
		byID[strings.ToUpper(newID)] = newID
		if pk := personKey(sp); pk != "" {
			byUserKey[pk] = newID
		}
		personRemap[key] = newID
		return newID
	}
	nextCIDSeq := 0
	nextMIDSeq := 0
	allocCID := func() string {
		for {
			nextCIDSeq++
			cand := "{00000000-0000-0000-0000-" + xlsxFormatPad12(nextCIDSeq) + "}"
			up := strings.ToUpper(cand)
			if !usedCommentGUIDs[up] {
				usedCommentGUIDs[up] = true
				return cand
			}
		}
	}
	allocMID := func() string {
		for {
			nextMIDSeq++
			cand := "{20000000-0000-0000-0000-" + xlsxFormatPad12(nextMIDSeq) + "}"
			up := strings.ToUpper(cand)
			if !usedCommentGUIDs[up] {
				usedCommentGUIDs[up] = true
				return cand
			}
		}
	}
	for _, sh := range sheets {
		if sh == nil || len(sh.Comments) == 0 {
			continue
		}
		guidMap := make(map[string]string)
		remapCID := func(old string) string {
			k := strings.ToUpper(strings.TrimSpace(old))
			if k == "" {
				return ""
			}
			if mapped, ok := guidMap[k]; ok {
				return mapped
			}
			nv := allocCID()
			guidMap[k] = nv
			return nv
		}
		for i := range sh.Comments {
			cm := &sh.Comments[i]
			if cm.PersonID != "" {
				cm.PersonID = ensurePerson(cm.PersonID, cm.Author)
			}
			for mi := range cm.Mentions {
				if cm.Mentions[mi].PersonID != "" {
					cm.Mentions[mi].PersonID = ensurePerson(cm.Mentions[mi].PersonID, "")
				}
			}
			if !(cm.Threaded || cm.ID != "" || cm.ParentID != "" || len(cm.Mentions) > 0) {
				continue
			}
			if strings.TrimSpace(cm.ID) != "" {
				cm.ID = remapCID(cm.ID)
			} else if cm.Threaded {
				cm.ID = allocCID()
			}
			if strings.TrimSpace(cm.ParentID) != "" {
				cm.ParentID = remapCID(cm.ParentID)
			}
			for mi := range cm.Mentions {
				if strings.TrimSpace(cm.Mentions[mi].MentionID) != "" || cm.Threaded {
					cm.Mentions[mi].MentionID = allocMID()
				}
			}
		}
	}
}

// xlsxCollectWorkbookUsedObjects 扫描目标工作簿已占用的结构化表格、透视表、切片器、日程表、查询表、CodeName与批注GUID集合
// 入参: wb 目标工作簿
// 返回: 各对象名占用集合及当前最大TableID与CacheID
func xlsxCollectWorkbookUsedObjects(wb *Workbook) (usedTables, usedPivots, usedSlicers, usedSlicerCaches, usedTimelines, usedTimelineCaches, usedQueryTables, usedCodeNames, usedCommentGUIDs map[string]bool, maxTableID, maxCacheID int) {
	usedTables = make(map[string]bool)
	usedPivots = make(map[string]bool)
	usedSlicers = make(map[string]bool)
	usedSlicerCaches = make(map[string]bool)
	usedTimelines = make(map[string]bool)
	usedTimelineCaches = make(map[string]bool)
	usedQueryTables = make(map[string]bool)
	usedCodeNames = make(map[string]bool)
	usedCommentGUIDs = make(map[string]bool)
	if wb == nil {
		return
	}
	if wb.CodeName != "" {
		usedCodeNames[strings.ToLower(wb.CodeName)] = true
	}
	for _, sh := range wb.Sheets {
		if sh == nil {
			continue
		}
		if sh.CodeName != "" {
			usedCodeNames[strings.ToLower(sh.CodeName)] = true
		}
		for _, t := range sh.Tables {
			if t.ID > maxTableID {
				maxTableID = t.ID
			}
			if t.Name != "" {
				usedTables[strings.ToLower(t.Name)] = true
			}
			if t.DisplayName != "" {
				usedTables[strings.ToLower(t.DisplayName)] = true
			}
		}
		for _, pt := range sh.PivotTables {
			if pt.Name != "" {
				usedPivots[strings.ToLower(pt.Name)] = true
			}
			if pt.CacheID > maxCacheID {
				maxCacheID = pt.CacheID
			}
		}
		for _, sl := range sh.Slicers {
			if sl.Name != "" {
				usedSlicers[strings.ToLower(sl.Name)] = true
			}
			if sl.CacheName != "" {
				usedSlicerCaches[strings.ToLower(sl.CacheName)] = true
			}
		}
		for _, tl := range sh.Timelines {
			if tl.Name != "" {
				usedTimelines[strings.ToLower(tl.Name)] = true
			}
			if tl.CacheName != "" {
				usedTimelineCaches[strings.ToLower(tl.CacheName)] = true
			}
		}
		for _, qt := range sh.QueryTables {
			if qt.Name != "" {
				usedQueryTables[strings.ToLower(qt.Name)] = true
			}
		}
		for _, cm := range sh.Comments {
			if cm.ID != "" {
				usedCommentGUIDs[strings.ToUpper(strings.TrimSpace(cm.ID))] = true
			}
			if cm.ParentID != "" {
				usedCommentGUIDs[strings.ToUpper(strings.TrimSpace(cm.ParentID))] = true
			}
			for _, mt := range cm.Mentions {
				if mt.MentionID != "" {
					usedCommentGUIDs[strings.ToUpper(strings.TrimSpace(mt.MentionID))] = true
				}
			}
		}
	}
	return
}

// xlsxSanitizeImportedSheetObjects 为单张导入工作表的结构化表格、透视表、切片器、日程表、查询表与CodeName去重唯一化并返回表格及透视表重命名映射表
// 入参: cp 已深拷贝待导入的工作表, usedTables 已占用结构化表格名集合, usedPivots 已占用透视表名集合, usedSlicers 已占用切片器名集合, usedSlicerCaches 已占用切片器缓存名集合, usedTimelines 已占用日程表名集合, usedTimelineCaches 已占用日程表缓存名集合, usedQueryTables 已占用查询表名集合, usedCodeNames 已占用工作表CodeName集合, maxTableID 最大结构化表格ID指针, maxCacheID 最大透视缓存ID指针
// 返回: map[string]string 发生重命名的小写旧结构化表格名到新表名的映射, map[string]string 发生重命名的小写旧透视表名到新透视表名的映射
func xlsxSanitizeImportedSheetObjects(cp *Sheet, usedTables, usedPivots, usedSlicers, usedSlicerCaches, usedTimelines, usedTimelineCaches, usedQueryTables, usedCodeNames map[string]bool, maxTableID, maxCacheID *int) (map[string]string, map[string]string) {
	allocUnique := func(base, defPrefix string, used map[string]bool) string {
		b := strings.TrimSpace(base)
		if b == "" {
			b = defPrefix
		}
		if !used[strings.ToLower(b)] {
			used[strings.ToLower(b)] = true
			return b
		}
		for seq := 2; ; seq++ {
			cand := b + "_" + strconv.Itoa(seq)
			if !used[strings.ToLower(cand)] {
				used[strings.ToLower(cand)] = true
				return cand
			}
		}
	}
	cp.srcPartPath = ""
	cp.origSheetID = 0
	cp.origDrawingPath = ""
	cp.origQueryTablePaths = nil
	cp.origQueryTables = nil
	cp.origSlicerPaths = nil
	cp.origTimelinePaths = nil
	cp.vmlPartPath = ""
	cp.vmlRaw = nil
	cp.vmlRels = nil
	if cp.CodeName != "" {
		cp.CodeName = allocUnique(cp.CodeName, "Sheet", usedCodeNames)
	}
	for i := range cp.QueryTables {
		cp.QueryTables[i].Name = allocUnique(cp.QueryTables[i].Name, "QueryTable", usedQueryTables)
	}
	tableRename := make(map[string]string)
	for i := range cp.Tables {
		oldName := cp.Tables[i].Name
		oldDisp := cp.Tables[i].DisplayName
		baseName := oldName
		if baseName == "" {
			baseName = oldDisp
		}
		newName := allocUnique(baseName, "Table", usedTables)
		*maxTableID++
		cp.Tables[i].ID = *maxTableID
		cp.Tables[i].Name = newName
		cp.Tables[i].DisplayName = newName
		cp.Tables[i].origPartPath = ""
		cp.Tables[i].origSnapshot = nil
		if oldName != "" && !strings.EqualFold(oldName, newName) {
			tableRename[strings.ToLower(oldName)] = newName
		}
		if oldDisp != "" && !strings.EqualFold(oldDisp, newName) {
			tableRename[strings.ToLower(oldDisp)] = newName
		}
	}
	pivotRename := make(map[string]string)
	for i := range cp.PivotTables {
		oldName := cp.PivotTables[i].Name
		newName := allocUnique(oldName, "PivotTable", usedPivots)
		cp.PivotTables[i].Name = newName
		if oldName != "" && !strings.EqualFold(oldName, newName) {
			pivotRename[strings.ToLower(oldName)] = newName
		}
		*maxCacheID++
		cp.PivotTables[i].CacheID = *maxCacheID
		cp.PivotTables[i].origPartPath = ""
		cp.PivotTables[i].origCachePath = ""
		cp.PivotTables[i].origCacheRecPath = ""
		cp.PivotTables[i].origModified = true
	}
	for i := range cp.Slicers {
		cp.Slicers[i].Name = allocUnique(cp.Slicers[i].Name, "Slicer", usedSlicers)
		if cp.Slicers[i].CacheName != "" {
			cp.Slicers[i].CacheName = allocUnique(cp.Slicers[i].CacheName, "SlicerCache", usedSlicerCaches)
		}
	}
	for i := range cp.Timelines {
		cp.Timelines[i].Name = allocUnique(cp.Timelines[i].Name, "Timeline", usedTimelines)
		if cp.Timelines[i].CacheName != "" {
			cp.Timelines[i].CacheName = allocUnique(cp.Timelines[i].CacheName, "TimelineCache", usedTimelineCaches)
		}
	}
	return tableRename, pivotRename
}

// xlsxValidateDataTableInputRef 校验模拟运算表输入单元格引用（支持本表"B1"/"$B$1"或跨表"Sheet1!B1"/"'My Sheet'!$B$1"）
// 入参: ref 待校验输入单元格引用文本
// 返回: string 去除首尾空白后的引用字符串, error 非法引用错误
func xlsxValidateDataTableInputRef(ref string) (string, error) {
	trimmed := strings.TrimSpace(ref)
	if trimmed == "" {
		return "", fmt.Errorf("%w: empty data table input reference", ErrInvalidReference)
	}
	cellPart := trimmed
	if bang := strings.LastIndexByte(trimmed, '!'); bang >= 0 {
		sheetPart := strings.TrimSpace(trimmed[:bang])
		cellPart = strings.TrimSpace(trimmed[bang+1:])
		if sheetPart == "" {
			return "", fmt.Errorf("%w: empty sheet in data table input reference %q", ErrInvalidReference, ref)
		}
		if strings.HasPrefix(sheetPart, "'") {
			if len(sheetPart) < 3 || !strings.HasSuffix(sheetPart, "'") {
				return "", fmt.Errorf("%w: invalid quoted sheet in data table input reference %q", ErrInvalidReference, ref)
			}
			unquoted := strings.ReplaceAll(sheetPart[1:len(sheetPart)-1], "''", "'")
			if !xlsxIsValidSheetName(unquoted) {
				return "", fmt.Errorf("%w: invalid sheet name in data table input reference %q", ErrInvalidReference, ref)
			}
		} else if !xlsxIsValidSheetName(sheetPart) {
			return "", fmt.Errorf("%w: invalid sheet name in data table input reference %q", ErrInvalidReference, ref)
		}
	}
	if strings.ContainsRune(cellPart, ':') {
		return "", fmt.Errorf("%w: data table input reference %q must be a single cell", ErrInvalidReference, ref)
	}
	if _, _, err := CellNameToCoordinates(cellPart); err != nil {
		return "", fmt.Errorf("%w: invalid data table input cell %q", ErrInvalidReference, ref)
	}
	return trimmed, nil
}

// AddSVG 向工作表指定半开单元格范围[fromRow,toRow)x[fromCol,toCol)插入原生矢量SVG图形并验证PNG回退图生成（与SheetImage、SheetChart及CopyChartToSheet的<xdr:to>半开锚点语义对齐，写出时自动编码twoCellAnchor与asvg:svgBlip扩展）
// 入参: fromRow 起始0基行号（包含）, fromCol 起始0基列号（包含）, toRow 结束0基行号（不包含，须大于fromRow）, toCol 结束0基列号（不包含，须大于fromCol）, svgData SVG原始字节切片
// 返回: error 参数非法或无效SVG错误
func (s *Sheet) AddSVG(fromRow, fromCol, toRow, toCol int, svgData []byte) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if fromRow < 0 || fromCol < 0 || toRow <= fromRow || toCol <= fromCol {
		return fmt.Errorf("%w: invalid SVG anchor (%d,%d)-(%d,%d)", ErrInvalidArgument, fromRow, fromCol, toRow, toCol)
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
	wPt := xlsxSumColWidthsPt(s, fromCol, toCol-1, defW)
	hPt := xlsxSumRowHeightsPt(s, fromRow, toRow-1, defH)
	if wPt <= 0 {
		wPt = 144
	}
	if hPt <= 0 {
		hPt = 108
	}
	if _, _, _, err := buildSVGBlipFallbackPNG(svgData, wPt, hPt); err != nil {
		return fmt.Errorf("%w: invalid SVG data: %w", ErrInvalidArgument, err)
	}
	s.Images = append(s.Images, SheetImage{
		Data:    bytes.Clone(svgData),
		Format:  "svg",
		FromRow: fromRow,
		FromCol: fromCol,
		ToRow:   toRow,
		ToCol:   toCol,
		Width:   wPt,
		Height:  hPt,
	})
	if toRow-1 > s.MaxRow {
		s.MaxRow = toRow - 1
	}
	if toCol-1 > s.MaxCol {
		s.MaxCol = toCol - 1
	}
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// SetDataTable 在工作表指定结果区域配置单变量行输入、单变量列输入或双变量Excel模拟运算表(t="dataTable")元数据并标脏
// 入参: rng 模拟运算表结果区域（起止坐标自动规范化，左上角须至少为B2即StartRow>=1且StartCol>=1）, spec 行/列输入单元格引用配置
// 返回: error 接收者为nil、区域越界或输入引用非法错误
func (s *Sheet) SetDataTable(rng CellRange, spec DataTableSpec) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if rng.StartRow > rng.EndRow {
		rng.StartRow, rng.EndRow = rng.EndRow, rng.StartRow
	}
	if rng.StartCol > rng.EndCol {
		rng.StartCol, rng.EndCol = rng.EndCol, rng.StartCol
	}
	if rng.StartRow < 1 || rng.StartCol < 1 || rng.EndRow < rng.StartRow || rng.EndCol < rng.StartCol {
		return fmt.Errorf("%w: data table range must start at or after B2", ErrOutOfRange)
	}
	rowRaw := strings.TrimSpace(spec.RowInputRef)
	colRaw := strings.TrimSpace(spec.ColInputRef)
	if rowRaw == "" && colRaw == "" {
		return fmt.Errorf("%w: data table requires RowInputRef or ColInputRef", ErrInvalidArgument)
	}
	var rowIn, colIn string
	var err error
	if rowRaw != "" {
		rowIn, err = xlsxValidateDataTableInputRef(rowRaw)
		if err != nil {
			return err
		}
	}
	if colRaw != "" {
		colIn, err = xlsxValidateDataTableInputRef(colRaw)
		if err != nil {
			return err
		}
	}
	var dt2D, dtRow bool
	var r1, r2 string
	switch {
	case rowIn != "" && colIn != "":
		dt2D = true
		r1 = rowIn
		r2 = colIn
	case rowIn != "":
		dtRow = true
		r1 = rowIn
	default:
		r1 = colIn
	}
	if err := s.ClearDataTable(rng); err != nil {
		return err
	}
	if s.Rows == nil {
		s.Rows = make(map[int]map[int]Cell)
	}
	for r, cols := range s.Rows {
		if r < rng.StartRow || r > rng.EndRow {
			continue
		}
		for c, cell := range cols {
			if c < rng.StartCol || c > rng.EndCol || (r == rng.StartRow && c == rng.StartCol) {
				continue
			}
			if cell.Extra != nil {
				cell.Extra.Formula = ""
				cell.Extra.FormulaType = ""
				cell.Extra.FormulaRef = ""
				cell.Extra.FormulaSharedIndex = -1
				cell.Extra.DataTable2D = false
				cell.Extra.DataTableRow = false
				cell.Extra.DataTableR1 = ""
				cell.Extra.DataTableR2 = ""
				cell.Extra.DataTableDel1 = false
				cell.Extra.DataTableDel2 = false
				cell.Extra.SpillRef = ""
				cell.Extra.sharedShiftedFormula = ""
				cell.Extra.RichText = nil
			}
			cell.DynamicArray = false
			cell.IsSpill = false
			cell.Type = CellEmpty
			cell.Raw = ""
			cell.Text = ""
			cell.setFlag(cellFlagHasCachedValue, false)
			cols[c] = cell
			xlsxRemoveCalcChainCell(s, r, c)
		}
	}
	if s.Rows[rng.StartRow] == nil {
		s.Rows[rng.StartRow] = make(map[int]Cell)
	}
	master := s.Rows[rng.StartRow][rng.StartCol]
	mExt := master.ensureExtra()
	mExt.Formula = ""
	mExt.FormulaType = "dataTable"
	mExt.FormulaRef = xlsxFormatRangeRef(rng)
	mExt.FormulaSharedIndex = -1
	mExt.DataTable2D = dt2D
	mExt.DataTableRow = dtRow
	mExt.DataTableR1 = r1
	mExt.DataTableR2 = r2
	mExt.DataTableDel1 = false
	mExt.DataTableDel2 = false
	mExt.SpillRef = ""
	mExt.sharedShiftedFormula = ""
	mExt.RichText = nil
	master.DynamicArray = false
	master.IsSpill = false
	master.Type = CellEmpty
	master.Raw = ""
	master.Text = ""
	master.setFlag(cellFlagHasCachedValue, false)
	s.Rows[rng.StartRow][rng.StartCol] = master
	if rng.EndRow > s.MaxRow {
		s.MaxRow = rng.EndRow
	}
	if rng.EndCol > s.MaxCol {
		s.MaxCol = rng.EndCol
	}
	s.hasFormula = true
	s.hasUncachedFormula = true
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return nil
}

// ClearDataTable 清理与指定单元格范围相交的全部模拟运算表定义及其结果缓存值并标脏
// 入参: rng 待清理的单元格范围
// 返回: error 接收者为nil或负坐标越界错误
func (s *Sheet) ClearDataTable(rng CellRange) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if rng.StartRow > rng.EndRow {
		rng.StartRow, rng.EndRow = rng.EndRow, rng.StartRow
	}
	if rng.StartCol > rng.EndCol {
		rng.StartCol, rng.EndCol = rng.EndCol, rng.StartCol
	}
	if rng.StartRow < 0 || rng.StartCol < 0 {
		return fmt.Errorf("%w: invalid clear data table range", ErrOutOfRange)
	}
	type dtHit struct {
		row int
		col int
		rng CellRange
	}
	var hits []dtHit
	for _, r := range xlsxSortedRowKeys(s.Rows) {
		cols := s.Rows[r]
		for _, c := range xlsxSortedColKeys(cols) {
			cell := cols[c]
			if !strings.EqualFold(cell.formulaType(), "dataTable") {
				continue
			}
			dtRng := CellRange{StartRow: r, StartCol: c, EndRow: r, EndCol: c}
			if fref := cell.formulaRef(); fref != "" {
				if parsed, ok := xlsxParseRangeRef(fref); ok {
					dtRng = parsed
				}
			}
			if dtRng.EndRow < rng.StartRow || dtRng.StartRow > rng.EndRow || dtRng.EndCol < rng.StartCol || dtRng.StartCol > rng.EndCol {
				continue
			}
			hits = append(hits, dtHit{row: r, col: c, rng: dtRng})
		}
	}
	if len(hits) == 0 {
		return nil
	}
	for _, h := range hits {
		for r, cols := range s.Rows {
			if r < h.rng.StartRow || r > h.rng.EndRow {
				continue
			}
			for c, cell := range cols {
				if c < h.rng.StartCol || c > h.rng.EndCol {
					continue
				}
				if cell.Extra != nil {
					cell.Extra.Formula = ""
					cell.Extra.FormulaType = ""
					cell.Extra.FormulaRef = ""
					cell.Extra.FormulaSharedIndex = -1
					cell.Extra.DataTable2D = false
					cell.Extra.DataTableRow = false
					cell.Extra.DataTableR1 = ""
					cell.Extra.DataTableR2 = ""
					cell.Extra.DataTableDel1 = false
					cell.Extra.DataTableDel2 = false
					cell.Extra.SpillRef = ""
					cell.Extra.sharedShiftedFormula = ""
					cell.Extra.RichText = nil
				}
				cell.DynamicArray = false
				cell.IsSpill = false
				cell.Type = CellEmpty
				cell.Raw = ""
				cell.Text = ""
				cell.setFlag(cellFlagHasCachedValue, false)
				if cell.Style == nil && cell.linkURI() == "" && cell.linkLocation() == "" && cell.image() == nil && !cell.IsCheckbox {
					delete(cols, c)
				} else {
					cols[c] = cell
				}
				xlsxRemoveCalcChainCell(s, r, c)
			}
			if len(cols) == 0 {
				delete(s.Rows, r)
			}
		}
	}
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return nil
}

// RowValues 按行顺序提取工作表全部单元格文本为二维行优先矩阵（支持原始值、公式文本、跳过隐藏行列与单行尾空裁剪）
// 入参: opts 可选读取配置
// 返回: [][]string 二维行矩阵, error 接收者为nil错误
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
		if cfg.SkipHiddenRows && xlsxIsRowHiddenForRead(s, r) {
			continue
		}
		hasNonEmpty := false
		for c, cell := range cols {
			if c < 0 {
				continue
			}
			if cfg.SkipHiddenCols && xlsxIsColHiddenForRead(s, c) {
				continue
			}
			val := xlsxFormatCellReadValue(cell, cfg.Raw, cfg.Formula)
			if val != "" || cell.Type != CellEmpty || cell.formula() != "" {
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
			if !xlsxIsColHiddenForRead(s, c) {
				visCols = append(visCols, c)
			}
		}
		if len(visCols) == 0 {
			return nil, nil
		}
	}
	out := make([][]string, 0, maxRow+1)
	for r := 0; r <= maxRow; r++ {
		if cfg.SkipHiddenRows && xlsxIsRowHiddenForRead(s, r) {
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
// 返回: [][]string 二维列矩阵, error 接收者为nil错误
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
		if cfg.SkipHiddenRows && xlsxIsRowHiddenForRead(s, r) {
			continue
		}
		hasNonEmpty := false
		for c, cell := range cols {
			if c < 0 {
				continue
			}
			if cfg.SkipHiddenCols && xlsxIsColHiddenForRead(s, c) {
				continue
			}
			val := xlsxFormatCellReadValue(cell, cfg.Raw, cfg.Formula)
			if val != "" || cell.Type != CellEmpty || cell.formula() != "" {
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
			if !xlsxIsRowHiddenForRead(s, r) {
				visRows = append(visRows, r)
			}
		}
		if len(visRows) == 0 {
			return nil, nil
		}
	}
	out := make([][]string, 0, maxCol+1)
	for c := 0; c <= maxCol; c++ {
		if cfg.SkipHiddenCols && xlsxIsColHiddenForRead(s, c) {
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

// SetRowValues 从指定0基行列坐标向右连续写入一整行任意切片或数组元素
// 入参: row 起始0基行号, col 起始0基列号, values 任意切片、数组或其指针
// 返回: error 接收者为nil、坐标越界或参数类型错误
func (s *Sheet) SetRowValues(row, col int, values any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || col < 0 {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	items, err := xlsxExtractSliceItems(values)
	if err != nil {
		return err
	}
	if len(items) > 0 && col > math.MaxInt-(len(items)-1) {
		return fmt.Errorf("%w: column index overflow", ErrOutOfRange)
	}
	for i, it := range items {
		c := col + i
		if cell, isCell := it.(Cell); isCell {
			s.SetCell(row, c, cell)
		} else if cellPtr, isCellPtr := it.(*Cell); isCellPtr {
			if cellPtr != nil {
				s.SetCell(row, c, *cellPtr)
			} else {
				s.SetCellValue(row, c, nil)
			}
		} else {
			s.SetCellValue(row, c, it)
		}
	}
	return nil
}

// SetRowValuesByRef 从指定A1起始坐标向右连续写入一整行任意切片或数组元素
// 入参: startRef 起始Excel坐标（如"A2"）, values 任意切片、数组或其指针
// 返回: error 接收者为nil、坐标非法、越界或参数类型错误
func (s *Sheet) SetRowValuesByRef(startRef string, values any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r, c, err := CellNameToCoordinates(startRef)
	if err != nil {
		return err
	}
	return s.SetRowValues(r, c, values)
}

// SetColValues 从指定0基行列坐标向下连续写入一整列任意切片或数组元素
// 入参: row 起始0基行号, col 起始0基列号, values 任意切片、数组或其指针
// 返回: error 接收者为nil、坐标越界或参数类型错误
func (s *Sheet) SetColValues(row, col int, values any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if row < 0 || col < 0 {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	items, err := xlsxExtractSliceItems(values)
	if err != nil {
		return err
	}
	if len(items) > 0 && row > math.MaxInt-(len(items)-1) {
		return fmt.Errorf("%w: row index overflow", ErrOutOfRange)
	}
	for i, it := range items {
		r := row + i
		if cell, isCell := it.(Cell); isCell {
			s.SetCell(r, col, cell)
		} else if cellPtr, isCellPtr := it.(*Cell); isCellPtr {
			if cellPtr != nil {
				s.SetCell(r, col, *cellPtr)
			} else {
				s.SetCellValue(r, col, nil)
			}
		} else {
			s.SetCellValue(r, col, it)
		}
	}
	return nil
}

// SetColValuesByRef 从指定A1起始坐标向下连续写入一整列任意切片或数组元素
// 入参: startRef 起始Excel坐标（如"B1"）, values 任意切片、数组或其指针
// 返回: error 接收者为nil、坐标非法、越界或参数类型错误
func (s *Sheet) SetColValuesByRef(startRef string, values any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	r, c, err := CellNameToCoordinates(startRef)
	if err != nil {
		return err
	}
	return s.SetColValues(r, c, values)
}

// GoalSeek 通过牛顿、割线与Brent混合数值求根算法反推可变单元格数值，使目标公式单元格求值收敛至targetVal并自动回写重算；求解失败或重算失败时完整回滚可变单元格、工作表数据与脏态（默认MaxIterations=100、Tolerance=1e-6，InitialGuess为nil时优先取可变单元格当前数值或日期序列值，否则在有双边边界时取区间中点或取0并按边界裁剪）
// 入参: targetSheet 目标公式工作表名, targetRef 目标公式单元格引用, targetVal 期望目标数值, changingSheet 可变工作表名, changingRef 可变单元格引用, opts 可选求解配置（多次传入取末项）
// 返回: float64 收敛求得的可变单元格数值, error 参数、引用或无法收敛错误
func (wb *Workbook) GoalSeek(targetSheet, targetRef string, targetVal float64, changingSheet, changingRef string, opts ...GoalSeekOptions) (float64, error) {
	return wb.GoalSeekContext(context.Background(), targetSheet, targetRef, targetVal, changingSheet, changingRef, opts...)
}

// GoalSeekContext 在支持上下文取消的前提下通过牛顿、割线与Brent混合数值求根算法反推可变单元格数值，使目标公式单元格求值收敛至targetVal并自动回写重算；求解失败、取消或重算失败时完整回滚可变单元格、工作表数据与脏态（默认MaxIterations=100、Tolerance=1e-6，InitialGuess为nil时优先取可变单元格当前数值或日期序列值，否则在有双边边界时取区间中点或取0并按边界裁剪）
// 入参: ctx 取消上下文，nil采用Background, targetSheet 目标公式工作表名, targetRef 目标公式单元格引用, targetVal 期望目标数值, changingSheet 可变工作表名, changingRef 可变单元格引用, opts 可选求解配置（多次传入取末项）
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
	hadChangingRows := cSh.Rows != nil
	hadChangingRowMap := hadChangingRows && cSh.Rows[cr] != nil
	if hadChangingRowMap {
		origChanging, hadChanging = cSh.Rows[cr][cc]
	}
	if hadChanging && (xlsxCellHasFormula(origChanging) || origChanging.IsSpill) {
		return 0, fmt.Errorf("%w: changing cell %s!%s must not contain a formula or spill value", ErrInvalidArgument, cSh.Name, changingRef)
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
	hasInit := false
	initGuess := 0.0
	if opt.InitialGuess != nil {
		if !isFiniteFloat(*opt.InitialGuess) {
			return 0, fmt.Errorf("%w: initial guess must be finite", ErrInvalidArgument)
		}
		hasInit = true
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
	} else {
		parsedInit := false
		if hadChanging && (origChanging.Type == CellNumber || origChanging.Type == CellDate) {
			if fv, ok := xlsxCellCompareNumeric(origChanging, wb.Date1904); ok {
				x0 = fv
				parsedInit = true
			}
		}
		if !parsedInit && hasBounds {
			x0 = (minVal + maxVal) * 0.5
		}
	}
	x0 = clampX(x0)
	origMaxRow, origMaxCol := cSh.MaxRow, cSh.MaxCol
	origDirtyData, origDirtyFull := wb.dirtyData, wb.dirtyFull
	var origDirtyCells map[xlsxCellCoord]struct{}
	if len(wb.dirtyCells) > 0 {
		origDirtyCells = make(map[xlsxCellCoord]struct{}, len(wb.dirtyCells))
		for k, v := range wb.dirtyCells {
			origDirtyCells[k] = v
		}
	}
	type gsArrayAnchor struct {
		coord       xlsxCellCoord
		isLegacyCSE bool
		formulaRef  string
		spillRef    string
	}
	var arrayAnchors []gsArrayAnchor
	hasDataTables := false
	scanEv := xlsxNewFormulaEvalWithLinks(wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904)
	scanEv.readOnly = true
	if wb.CalcProperties != nil {
		scanEv.r1c1Mode = strings.EqualFold(strings.TrimSpace(wb.CalcProperties.RefMode), "R1C1")
	}
	for si, sh := range wb.Sheets {
		if sh == nil || len(sh.Rows) == 0 {
			continue
		}
		for _, r := range xlsxSortedRowKeys(sh.Rows) {
			cols := sh.Rows[r]
			for _, c := range xlsxSortedColKeys(cols) {
				cell := cols[c]
				if !xlsxCellHasFormula(cell) {
					continue
				}
				if strings.EqualFold(cell.formulaType(), "dataTable") && cell.formulaRef() != "" {
					hasDataTables = true
					continue
				}
				isCSE := strings.EqualFold(cell.formulaType(), "array") && cell.formulaRef() != "" && !cell.DynamicArray
				isDyn := cell.DynamicArray || cell.spillRef() != "" || cell.Raw == xlsxErrSpill
				if !isCSE && !isDyn && cell.formula() != "" {
					if ast := scanEv.parseCached(cell.formula()); ast != nil && xlsxExprIsDynamicArray(ast) {
						isDyn = true
					}
				}
				if isCSE || isDyn {
					arrayAnchors = append(arrayAnchors, gsArrayAnchor{
						coord:       xlsxCellCoord{sheet: si, row: r, col: c},
						isLegacyCSE: isCSE,
						formulaRef:  cell.formulaRef(),
						spillRef:    cell.spillRef(),
					})
				}
			}
		}
	}
	if len(arrayAnchors) > 1 {
		depG := xlsxBuildFormulaDepGraph(wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, wb.CalcProperties)
		if depG != nil {
			idxByCoord := make(map[xlsxCellCoord]int, len(arrayAnchors))
			for i, an := range arrayAnchors {
				idxByCoord[an.coord] = i
			}
			inDeg := make([]int, len(arrayAnchors))
			adj := make([][]int, len(arrayAnchors))
			for i, an := range arrayAnchors {
				seenP := make(map[int]bool)
				for _, p := range depG.precedents[an.coord] {
					src := p
					if ow, ok := xlsxDepGraphSpillOwner(depG, p); ok {
						src = ow
					}
					if pi, ok := idxByCoord[src]; ok && pi != i && !seenP[pi] {
						seenP[pi] = true
						adj[pi] = append(adj[pi], i)
						inDeg[i]++
					}
				}
			}
			queue := make([]int, 0, len(arrayAnchors))
			for i, d := range inDeg {
				if d == 0 {
					queue = append(queue, i)
				}
			}
			ordered := make([]gsArrayAnchor, 0, len(arrayAnchors))
			emitted := make([]bool, len(arrayAnchors))
			for head := 0; head < len(queue); head++ {
				u := queue[head]
				emitted[u] = true
				ordered = append(ordered, arrayAnchors[u])
				for _, v := range adj[u] {
					inDeg[v]--
					if inDeg[v] == 0 {
						queue = append(queue, v)
					}
				}
			}
			for i := range arrayAnchors {
				if !emitted[i] {
					ordered = append(ordered, arrayAnchors[i])
				}
			}
			arrayAnchors = ordered
		}
	}
	setChangingTrial := func(x float64) {
		if cSh.Rows == nil {
			cSh.Rows = make(map[int]map[int]Cell)
		}
		rowMap := cSh.Rows[cr]
		if rowMap == nil {
			rowMap = make(map[int]Cell)
			cSh.Rows[cr] = rowMap
		}
		raw := strconv.FormatFloat(x, 'g', 15, 64)
		trialCell := Cell{
			Type:  CellNumber,
			Raw:   raw,
			Text:  raw,
			Style: origChanging.Style,
		}
		if origChanging.linkURI() != "" || origChanging.linkLocation() != "" || origChanging.linkTooltip() != "" {
			ext := trialCell.ensureExtra()
			ext.FormulaSharedIndex = -1
			ext.LinkURI = origChanging.linkURI()
			ext.LinkLocation = origChanging.linkLocation()
			ext.LinkTooltip = origChanging.linkTooltip()
		}
		rowMap[cc] = trialCell
	}
	restoreChanging := func() {
		if hadChanging {
			if cSh.Rows == nil {
				cSh.Rows = make(map[int]map[int]Cell)
			}
			if cSh.Rows[cr] == nil {
				cSh.Rows[cr] = make(map[int]Cell)
			}
			cSh.Rows[cr][cc] = origChanging
		} else if cSh.Rows != nil {
			if rowMap := cSh.Rows[cr]; rowMap != nil {
				delete(rowMap, cc)
				if !hadChangingRowMap && len(rowMap) == 0 {
					delete(cSh.Rows, cr)
				}
			}
			if !hadChangingRows && len(cSh.Rows) == 0 {
				cSh.Rows = nil
			}
		}
		cSh.MaxRow = origMaxRow
		cSh.MaxCol = origMaxCol
		wb.dirtyData = origDirtyData
		wb.dirtyFull = origDirtyFull
		if origDirtyCells != nil {
			wb.dirtyCells = make(map[xlsxCellCoord]struct{}, len(origDirtyCells))
			for k, v := range origDirtyCells {
				wb.dirtyCells[k] = v
			}
		} else {
			wb.dirtyCells = nil
		}
	}
	refreshArraySpills := func(ev *xlsxFormulaEval) bool {
		if len(arrayAnchors) == 0 {
			return true
		}
		for _, an := range arrayAnchors {
			if ctx.Err() != nil || ev.abortErr != nil {
				return false
			}
			sh := wb.Sheets[an.coord.sheet]
			if sh == nil {
				continue
			}
			if !an.isLegacyCSE {
				ev.clearCellOldSpillReadOnly(sh, an.coord.sheet, an.coord.row, an.coord.col, an.spillRef)
			}
		}
		for _, an := range arrayAnchors {
			if ctx.Err() != nil || ev.abortErr != nil {
				return false
			}
			sh := wb.Sheets[an.coord.sheet]
			if sh == nil {
				continue
			}
			av := ev.evalCellRaw(an.coord.sheet, an.coord.row, an.coord.col)
			if ctx.Err() != nil || ev.abortErr != nil {
				return false
			}
			if an.isLegacyCSE {
				xlsxApplyLegacyCSEArrayReadOnly(ev, an.coord.sheet, an.coord.row, an.coord.col, an.formulaRef, av)
			} else {
				ev.applyDynamicSpillReadOnly(sh, an.coord.sheet, an.coord.row, an.coord.col, av)
			}
		}
		return ctx.Err() == nil && ev.abortErr == nil
	}
	refreshTrialState := func(ev *xlsxFormulaEval) bool {
		if !refreshArraySpills(ev) {
			return false
		}
		if hasDataTables {
			if err := xlsxEvalDataTablesReadOnly(ev, wb.Sheets, wb.Date1904); err != nil {
				return false
			}
			if len(arrayAnchors) > 0 {
				if !refreshArraySpills(ev) {
					return false
				}
			}
		}
		return ctx.Err() == nil && ev.abortErr == nil
	}
	evalAt := func(x float64) (float64, bool) {
		if ctx.Err() != nil || !isFiniteFloat(x) || !inBounds(x) {
			return 0, false
		}
		setChangingTrial(x)
		ev := xlsxNewFormulaEvalWithLinks(wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904)
		ev.ctx = ctx
		ev.resolver = evalCfg.resolver
		ev.clock = evalCfg.clock
		ev.circularZero = evalCfg.circularZero
		if evalCfg.hasRandSeed {
			ev.rng = rand.New(rand.NewPCG(uint64(evalCfg.randSeed), uint64(evalCfg.randSeed)^0x9e3779b97f4a7c15))
		}
		ev.palette = wb.IndexedColors
		ev.calcProps = wb.CalcProperties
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
			ev.iterMax = maxEvalIter
			ev.iterDelta = iterDelta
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
					clear(ev.roSpillCells)
					clear(ev.roClearedSpills)
				}
				if !refreshTrialState(ev) {
					return 0, false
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
			if !refreshTrialState(ev) {
				return 0, false
			}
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
		restoreChanging()
		type sheetSnap struct {
			rows   map[int]map[int]Cell
			maxRow int
			maxCol int
		}
		snaps := make([]sheetSnap, len(wb.Sheets))
		for si, sh := range wb.Sheets {
			if sh == nil {
				continue
			}
			var rCopy map[int]map[int]Cell
			if sh.Rows != nil {
				rCopy = make(map[int]map[int]Cell, len(sh.Rows))
				for rr, cols := range sh.Rows {
					cCopy := make(map[int]Cell, len(cols))
					for cc2, cl := range cols {
						cCopy[cc2] = cl
					}
					rCopy[rr] = cCopy
				}
			}
			snaps[si] = sheetSnap{rows: rCopy, maxRow: sh.MaxRow, maxCol: sh.MaxCol}
		}
		origDepGraph := wb.depGraph
		cSh.SetCellValue(cr, cc, sol)
		wb.dirtyData = true
		if err := wb.EvaluateFormulasContext(ctx, opt.EvalOptions...); err != nil {
			for si, sh := range wb.Sheets {
				if sh == nil {
					continue
				}
				sh.Rows = snaps[si].rows
				sh.MaxRow = snaps[si].maxRow
				sh.MaxCol = snaps[si].maxCol
			}
			wb.depGraph = origDepGraph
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
	rmHidden := all || opts.RemoveHiddenObjects
	hadPropPersonal := wb.Properties.Creator != "" || wb.Properties.LastModifiedBy != "" || wb.Properties.Company != "" || wb.Properties.Manager != ""
	if rmProps && !wb.Properties.isZero() {
		wb.Properties = DocumentProperties{}
		rep.PropertiesCleared = true
	}
	if rmPersonal {
		hadPersonal := hadPropPersonal || len(wb.People) > 0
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
				for mi := range sh.Comments[ci].Mentions {
					if sh.Comments[ci].Mentions[mi].PersonID != "" {
						sh.Comments[ci].Mentions[mi].PersonID = ""
						hadPersonal = true
					}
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
		origCount := len(wb.Sheets)
		oldToNew := make([]int, origCount)
		delOrigIDs := make(map[int]bool)
		keptOrigIDs := make(map[int]bool)
		anyOrigID := false
		var keptSheets []*Sheet
		for i, sh := range wb.Sheets {
			if sh == nil {
				oldToNew[i] = -1
				continue
			}
			if sh.origSheetID > 0 {
				anyOrigID = true
			}
			if sh.Hidden || sh.VeryHidden {
				oldToNew[i] = -1
				if sh.origSheetID > 0 {
					delOrigIDs[sh.origSheetID] = true
				}
				rep.HiddenSheetsRemoved++
				continue
			}
			oldToNew[i] = len(keptSheets)
			if sh.origSheetID > 0 {
				keptOrigIDs[sh.origSheetID] = true
			}
			keptSheets = append(keptSheets, sh)
		}
		if rep.HiddenSheetsRemoved > 0 {
			wb.Sheets = keptSheets
			if len(wb.Sheets) == 0 {
				wb.ActiveSheet = 0
			} else {
				removedBefore := 0
				for i := 0; i < wb.ActiveSheet && i < len(oldToNew); i++ {
					if oldToNew[i] < 0 {
						removedBefore++
					}
				}
				wb.ActiveSheet -= removedBefore
				if wb.ActiveSheet < 0 {
					wb.ActiveSheet = 0
				} else if wb.ActiveSheet >= len(wb.Sheets) {
					wb.ActiveSheet = len(wb.Sheets) - 1
				}
			}
			if len(wb.DefinedNames) > 0 {
				keptDN := wb.DefinedNames[:0]
				for _, dn := range wb.DefinedNames {
					if dn.HasLocalSheetID {
						if dn.LocalSheetID < 0 || dn.LocalSheetID >= len(oldToNew) || oldToNew[dn.LocalSheetID] < 0 {
							continue
						}
						dn.LocalSheetID = oldToNew[dn.LocalSheetID]
					}
					keptDN = append(keptDN, dn)
				}
				wb.DefinedNames = keptDN
			}
			if len(wb.CalcChain) > 0 {
				keptCC := wb.CalcChain[:0]
				for _, e := range wb.CalcChain {
					if anyOrigID {
						if delOrigIDs[e.SheetID] {
							continue
						}
						if !keptOrigIDs[e.SheetID] && e.SheetID >= 1 && e.SheetID <= len(oldToNew) && oldToNew[e.SheetID-1] < 0 {
							continue
						}
						keptCC = append(keptCC, e)
					} else {
						oldIdx := e.SheetID - 1
						if oldIdx < 0 || oldIdx >= len(oldToNew) || oldToNew[oldIdx] < 0 {
							continue
						}
						e.SheetID = oldToNew[oldIdx] + 1
						keptCC = append(keptCC, e)
					}
				}
				wb.CalcChain = keptCC
			}
			if len(wb.CustomViews) > 0 {
				for vi := range wb.CustomViews {
					aid := wb.CustomViews[vi].ActiveSheetID
					if aid <= 0 {
						continue
					}
					if anyOrigID {
						if delOrigIDs[aid] || (!keptOrigIDs[aid] && aid <= len(oldToNew) && oldToNew[aid-1] < 0) {
							wb.CustomViews[vi].ActiveSheetID = 0
						}
					} else {
						oldIdx := aid - 1
						if oldIdx < 0 || oldIdx >= len(oldToNew) || oldToNew[oldIdx] < 0 {
							wb.CustomViews[vi].ActiveSheetID = 0
						} else {
							wb.CustomViews[vi].ActiveSheetID = oldToNew[oldIdx] + 1
						}
					}
				}
			}
			wb.markFullDirty()
			xlsxRebindWorkbookSheets(wb)
		}
	}
	zeroHeightCleared := false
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
		if rmHiddenRC {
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
			for r := range sh.Rows {
				if xlsxIsRowHiddenForRead(sh, r) {
					hiddenRows[r] = true
				}
			}
			for r := range sh.RowOutlineLevels {
				if xlsxIsRowOutlineHidden(sh, r) {
					hiddenRows[r] = true
				}
			}
			for r := range sh.RowHeights {
				if xlsxIsRowHiddenForRead(sh, r) {
					hiddenRows[r] = true
				}
			}
			for r := range sh.RowStyles {
				if xlsxIsRowHiddenForRead(sh, r) {
					hiddenRows[r] = true
				}
			}
			if len(hiddenRows) > 0 {
				hRowKeys := make([]int, 0, len(hiddenRows))
				for r := range hiddenRows {
					hRowKeys = append(hRowKeys, r)
				}
				sort.Ints(hRowKeys)
				for _, r := range hRowKeys {
					if rowMap := sh.Rows[r]; len(rowMap) > 0 {
						for _, c := range xlsxSortedColKeys(rowMap) {
							sh.detachCellFormulaDeps(r, c, rowMap[c], false, -1)
						}
					}
					delete(sh.Rows, r)
					delete(sh.HiddenRows, r)
					delete(sh.RowHeights, r)
					delete(sh.RowStyles, r)
					delete(sh.filterHiddenRows, r)
					delete(sh.RowOutlineLevels, r)
					delete(sh.CollapsedRows, r)
					delete(sh.CustomRowHeights, r)
					delete(sh.explicitRowHidden, r)
					rep.HiddenRowsRemoved++
				}
			}
			if sh.ZeroHeight {
				sh.ZeroHeight = false
				zeroHeightCleared = true
			}
			hiddenSet := make(map[int]bool, len(sh.HiddenCols))
			for c, hid := range sh.HiddenCols {
				if hid {
					hiddenSet[c] = true
				}
			}
			for _, rowMap := range sh.Rows {
				for c := range rowMap {
					if xlsxIsColHiddenForRead(sh, c) {
						hiddenSet[c] = true
					}
				}
			}
			for c := range sh.ColOutlineLevels {
				if xlsxIsColHiddenForRead(sh, c) {
					hiddenSet[c] = true
				}
			}
			for c := range sh.ColWidths {
				if xlsxIsColHiddenForRead(sh, c) {
					hiddenSet[c] = true
				}
			}
			for c := range sh.ColStyles {
				if xlsxIsColHiddenForRead(sh, c) {
					hiddenSet[c] = true
				}
			}
			type colSpan struct {
				lo int
				hi int
			}
			var metaHiddenSpans []colSpan
			for i := range sh.colRangeMetas {
				rm := &sh.colRangeMetas[i]
				if rm.maxCol < rm.minCol || rm.maxCol < 0 {
					continue
				}
				lo := max(rm.minCol, 0)
				isMetaHidden := rm.hidden || (rm.outline > 0 && xlsxIsColOutlineHidden(sh, lo))
				if isMetaHidden {
					metaHiddenSpans = append(metaHiddenSpans, colSpan{lo: lo, hi: rm.maxCol})
					rm.hidden = false
					if rm.outline > 0 && xlsxIsColOutlineHidden(sh, lo) {
						rm.outline = 0
					}
				}
			}
			extraHiddenCols := 0
			if len(metaHiddenSpans) > 0 {
				sort.Slice(metaHiddenSpans, func(i, j int) bool {
					if metaHiddenSpans[i].lo != metaHiddenSpans[j].lo {
						return metaHiddenSpans[i].lo < metaHiddenSpans[j].lo
					}
					return metaHiddenSpans[i].hi < metaHiddenSpans[j].hi
				})
				merged := metaHiddenSpans[:0]
				for _, sp := range metaHiddenSpans {
					if len(merged) == 0 || sp.lo > merged[len(merged)-1].hi+1 {
						merged = append(merged, sp)
					} else if sp.hi > merged[len(merged)-1].hi {
						merged[len(merged)-1].hi = sp.hi
					}
				}
				for _, sp := range merged {
					cnt := sp.hi - sp.lo + 1
					for c := range hiddenSet {
						if c >= sp.lo && c <= sp.hi {
							cnt--
						}
					}
					if cnt > 0 {
						extraHiddenCols += cnt
					}
				}
			}
			if len(hiddenSet) > 0 {
				hColKeys := make([]int, 0, len(hiddenSet))
				for c := range hiddenSet {
					hColKeys = append(hColKeys, c)
				}
				sort.Ints(hColKeys)
				for _, r := range xlsxSortedRowKeys(sh.Rows) {
					rowMap := sh.Rows[r]
					for _, c := range hColKeys {
						if cell, ok := rowMap[c]; ok {
							sh.detachCellFormulaDeps(r, c, cell, false, -1)
							delete(rowMap, c)
						}
					}
					if len(rowMap) == 0 {
						delete(sh.Rows, r)
					}
				}
				for _, c := range hColKeys {
					delete(sh.HiddenCols, c)
					delete(sh.ColWidths, c)
					delete(sh.ColStyles, c)
					delete(sh.ColOutlineLevels, c)
					delete(sh.CollapsedCols, c)
				}
			}
			if len(hiddenSet)+extraHiddenCols > 0 {
				rep.HiddenColsRemoved += len(hiddenSet) + extraHiddenCols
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
		if rmHidden {
			hiddenRemoved := 0
			var keptImgs []SheetImage
			for _, img := range sh.Images {
				if img.Hidden {
					hiddenRemoved++
					continue
				}
				keptImgs = append(keptImgs, img)
			}
			var keptShapes []SheetShape
			for _, sp := range sh.Shapes {
				if sp.Hidden {
					hiddenRemoved++
					continue
				}
				keptShapes = append(keptShapes, sp)
			}
			var keptCharts []SheetChart
			for _, ch := range sh.Charts {
				if ch.Hidden {
					hiddenRemoved++
					continue
				}
				keptCharts = append(keptCharts, ch)
			}
			var keptSlicers []SheetSlicer
			for _, sl := range sh.Slicers {
				if sl.Hidden {
					hiddenRemoved++
					continue
				}
				keptSlicers = append(keptSlicers, sl)
			}
			var keptTimelines []SheetTimeline
			for _, tl := range sh.Timelines {
				if tl.Hidden {
					hiddenRemoved++
					continue
				}
				keptTimelines = append(keptTimelines, tl)
			}
			var keptOLEs []SheetOLEObject
			for _, ole := range sh.OLEObjects {
				if ole.Hidden {
					hiddenRemoved++
					continue
				}
				keptOLEs = append(keptOLEs, ole)
			}
			var keptActiveX []SheetActiveXControl
			for _, ax := range sh.ActiveXControls {
				if ax.Hidden {
					hiddenRemoved++
					continue
				}
				keptActiveX = append(keptActiveX, ax)
			}
			if hiddenRemoved > 0 {
				sh.Images = keptImgs
				sh.Shapes = keptShapes
				sh.Charts = keptCharts
				sh.Slicers = keptSlicers
				sh.Timelines = keptTimelines
				sh.OLEObjects = keptOLEs
				sh.ActiveXControls = keptActiveX
				rep.HiddenObjectsRemoved += hiddenRemoved
			}
		}
	}
	if rep.HiddenRowsRemoved > 0 || rep.HiddenColsRemoved > 0 {
		wb.markFullDirty()
	}
	if zeroHeightCleared || rep.CommentsRemoved > 0 || rep.PropertiesCleared || rep.PersonalInfoCleared || rep.PeopleRemoved > 0 || rep.HiddenSheetsRemoved > 0 || rep.HiddenRowsRemoved > 0 || rep.HiddenColsRemoved > 0 || rep.HeadersFootersRemoved > 0 || rep.ExternalLinksRemoved > 0 || rep.CustomXMLRemoved > 0 || rep.PrinterSettingsRemoved > 0 || rep.HiddenObjectsRemoved > 0 {
		wb.dirtyData = true
	}
	return rep
}

// TraceFormulaErrors 扫描全工作簿全部错误单元格（含常量错误与动态数组溢出错误）并基于当前缓存值沿公式依赖图与溢出归属单线逆向追踪首个错误前驱至根因单元格
// 返回: []FormulaErrorTrace 按工作表与行列有序排列的错误根因追踪切片
func (wb *Workbook) TraceFormulaErrors() []FormulaErrorTrace {
	if wb == nil || len(wb.Sheets) == 0 {
		return nil
	}
	graph := xlsxBuildFormulaDepGraph(wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, wb.CalcProperties)
	var rangeDepsByDep map[xlsxCellCoord][]xlsxCellRange
	if graph != nil && len(graph.rangeDeps) > 0 {
		rangeDepsByDep = make(map[xlsxCellCoord][]xlsxCellRange, len(graph.rangeDeps))
		for _, rd := range graph.rangeDeps {
			rangeDepsByDep[rd.dependent] = append(rangeDepsByDep[rd.dependent], rd.rng)
		}
	}
	type errCellEntry struct {
		coord   xlsxCellCoord
		formula string
		errCode string
	}
	var errEntries []errCellEntry
	errCodes := make(map[xlsxCellCoord]string)
	errColRows := make([]map[int][]int, len(wb.Sheets))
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
				k := xlsxCellCoord{sheet: si, row: r, col: c}
				errCodes[k] = errCode
				if errColRows[si] == nil {
					errColRows[si] = make(map[int][]int, 8)
				}
				errColRows[si][c] = append(errColRows[si][c], r)
				errEntries = append(errEntries, errCellEntry{coord: k, formula: cell.formula(), errCode: errCode})
			}
		}
	}
	if len(errEntries) == 0 {
		return nil
	}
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
	errPredecessorsOf := func(u xlsxCellCoord) []xlsxCellCoord {
		if graph == nil {
			return nil
		}
		var preds []xlsxCellCoord
		seen := make(map[xlsxCellCoord]bool)
		for _, p := range graph.precedents[u] {
			if _, isErr := errCodes[p]; !isErr || seen[p] {
				continue
			}
			seen[p] = true
			preds = append(preds, p)
		}
		for _, rng := range rangeDepsByDep[u] {
			for si := rng.sheet; si <= rng.sheet+rng.sheetSpan && si < len(wb.Sheets); si++ {
				if si < 0 || errColRows[si] == nil {
					continue
				}
				colMap := errColRows[si]
				for c, rows := range colMap {
					if c < rng.startCol || c > rng.endCol || len(rows) == 0 {
						continue
					}
					pos := sort.SearchInts(rows, rng.startRow)
					for pos < len(rows) && rows[pos] <= rng.endRow {
						p := xlsxCellCoord{sheet: si, row: rows[pos], col: c}
						if !seen[p] {
							seen[p] = true
							preds = append(preds, p)
						}
						pos++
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
	out := make([]FormulaErrorTrace, 0, len(errEntries))
	for _, entry := range errEntries {
		start := entry.coord
		chain := []CellRef{makeRef(start)}
		visited := map[xlsxCellCoord]bool{start: true}
		cur := start
		curErr := entry.errCode
		for {
			if owner, ok := xlsxDepGraphSpillOwner(graph, cur); ok && !visited[owner] {
				visited[owner] = true
				cur = owner
				if oErr, okErr := errCodes[owner]; okErr {
					curErr = oErr
				}
				chain = append(chain, makeRef(owner))
				continue
			}
			nextFound := false
			for _, p := range errPredecessorsOf(cur) {
				if visited[p] {
					continue
				}
				visited[p] = true
				cur = p
				curErr = errCodes[p]
				chain = append(chain, makeRef(p))
				nextFound = true
				break
			}
			if !nextFound {
				break
			}
		}
		out = append(out, FormulaErrorTrace{
			Cell:          makeRef(start),
			Formula:       entry.formula,
			ErrorCode:     entry.errCode,
			RootCause:     makeRef(cur),
			RootErrorCode: curErr,
			Chain:         chain,
		})
	}
	return out
}

// EvaluateStepByStep 按AST后序逐步求值Excel公式并记录每一步子表达式求值过程与当前整式快照
// 入参: sheetName 工作表名称, ref 目标公式单元格A1引用, opts 可选公式求值选项
// 返回: []FormulaEvalStep 逐步求值步骤切片, error ErrNilArgument、工作表不存在、引用非法、无公式或求值错误
func (wb *Workbook) EvaluateStepByStep(sheetName, ref string, opts ...EvalOption) ([]FormulaEvalStep, error) {
	return wb.EvaluateStepByStepContext(context.Background(), sheetName, ref, opts...)
}

// EvaluateStepByStepContext 在支持上下文取消与可选求值选项的前提下按AST后序逐步求值并记录每一步子表达式求值过程与当前整式快照
// 入参: ctx 取消上下文，nil采用Background, sheetName 工作表名称, ref 目标公式单元格A1引用, opts 可选公式求值选项
// 返回: []FormulaEvalStep 逐步求值步骤切片, error ErrNilArgument、工作表不存在、引用非法、无公式、取消或求值错误
func (wb *Workbook) EvaluateStepByStepContext(ctx context.Context, sheetName, ref string, opts ...EvalOption) ([]FormulaEvalStep, error) {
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
		if s != nil && MatchSheetName(s.Name, sheetName) {
			sIdx, sh = i, s
			break
		}
	}
	if sIdx < 0 || sh == nil {
		return nil, fmt.Errorf("%w: sheet %q", ErrNotFound, sheetName)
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
					if xlsxCellHasFormula(scell) && (scell.hasFlag(cellFlagHasCachedValue) || scell.Raw != "" || scell.Text != "") {
						ev.iterPrev[xlsxCellCoord{sheet: si, row: sr, col: sc}] = ev.cellToValue(scell)
					}
				}
			}
		}
	}
	formula := cell.formula()
	var ast *xlsxExpr
	if strings.EqualFold(cell.formulaType(), "shared") && cell.formulaSharedIndex() >= 0 {
		ev.ensureSharedTemplates(sIdx)
		if tmpl := ev.sharedTemplates[xlsxSharedKey{sheet: sIdx, si: cell.formulaSharedIndex()}]; tmpl != nil && tmpl.masterFormula != "" {
			dr, dc := r-tmpl.masterRow, c-tmpl.masterCol
			if dr != 0 || dc != 0 {
				if formula != "" && formula == cell.sharedShiftedFormula() {
					formula = cell.formula()
				} else {
					formula = xlsxShiftFormula(tmpl.masterFormula, dr, dc)
				}
			} else {
				formula = tmpl.masterFormula
			}
		}
	}
	if formula != "" {
		ast = ev.parseCached(formula)
	}
	if ast == nil {
		return nil, fmt.Errorf("%w: failed to parse formula %q", ErrInvalidArgument, formula)
	}
	isLegacyScalar := !cell.DynamicArray && !strings.EqualFold(cell.formulaType(), "array") && !xlsxExprIsDynamicArray(ast)
	if isLegacyScalar {
		ev.implicitMode = true
	}
	overrides := make(map[*xlsxExpr]string)
	cachedVals := make(map[*xlsxExpr]xlsxFormulaValue)
	var steps []FormulaEvalStep
	var walk func(n *xlsxExpr, keepRef, noImplicit bool) xlsxFormulaValue
	walk = func(n *xlsxExpr, keepRef, noImplicit bool) xlsxFormulaValue {
		if n == nil || ctx.Err() != nil || ev.abortErr != nil {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		if n.kind == xlsxExprCall {
			fnNorm := xlsxNormalizeFuncName(n.name)
			if fnNorm == "IF" && len(n.args) >= 2 {
				condVal := walk(n.args[0], false, false)
				if !ev.isMultiElementValue(condVal) {
					condBool, ec := xlsxValToBool(ev.derefScalar(condVal))
					if ec == "" {
						if condBool {
							_ = walk(n.args[1], false, noImplicit)
						} else if len(n.args) >= 3 {
							_ = walk(n.args[2], false, noImplicit)
						}
					}
				}
			} else if fnNorm == "IFS" && len(n.args) >= 2 {
				for i := 0; i+1 < len(n.args); i += 2 {
					cvRaw := walk(n.args[i], false, false)
					if ev.isMultiElementValue(cvRaw) {
						break
					}
					cv := ev.derefScalar(cvRaw)
					if cv.kind == xlsxValErr {
						break
					}
					cb, ec := xlsxValToBool(cv)
					if ec != "" {
						break
					}
					if cb {
						_ = walk(n.args[i+1], false, noImplicit)
						break
					}
				}
			} else if fnNorm == "SWITCH" && len(n.args) >= 3 {
				targetRaw := walk(n.args[0], false, false)
				if !ev.isMultiElementValue(targetRaw) {
					target := ev.derefScalar(targetRaw)
					if target.kind != xlsxValErr {
						matched := false
						i := 1
						for i+1 < len(n.args) {
							cand := ev.derefScalar(walk(n.args[i], false, false))
							if cmp, ec := xlsxCompareBinary(target, cand); ec == "" && cmp == 0 {
								_ = walk(n.args[i+1], false, noImplicit)
								matched = true
								break
							}
							i += 2
						}
						if !matched && i < len(n.args) {
							_ = walk(n.args[i], false, noImplicit)
						}
					}
				}
			} else if fnNorm == "CHOOSE" && len(n.args) >= 2 {
				idxRaw := walk(n.args[0], false, false)
				if !ev.isMultiElementValue(idxRaw) {
					idxF, ec := xlsxValToNumber(ev.derefScalar(idxRaw))
					if ec == "" && isFiniteFloat(idxF) {
						idx := int(idxF)
						if idx >= 1 && idx < len(n.args) {
							_ = walk(n.args[idx], false, noImplicit)
						}
					}
				}
			} else if fnNorm == "IFERROR" && len(n.args) >= 2 {
				v0Raw := walk(n.args[0], false, noImplicit)
				if !ev.isMultiElementValue(v0Raw) {
					v0 := ev.derefScalar(v0Raw)
					if v0.kind == xlsxValErr {
						_ = walk(n.args[1], false, noImplicit)
					}
				}
			} else if fnNorm == "IFNA" && len(n.args) >= 2 {
				v0Raw := walk(n.args[0], false, noImplicit)
				if !ev.isMultiElementValue(v0Raw) {
					v0 := ev.derefScalar(v0Raw)
					if v0.kind == xlsxValErr && v0.str == xlsxErrNA {
						_ = walk(n.args[1], false, noImplicit)
					}
				}
			} else if fnNorm != "LET" && fnNorm != "LAMBDA" && fnNorm != "MAP" && fnNorm != "REDUCE" && fnNorm != "SCAN" && fnNorm != "BYROW" && fnNorm != "BYCOL" && fnNorm != "MAKEARRAY" {
				argKeepRef := xlsxStepEvalArgKeepRef(fnNorm)
				firstArgKeepRef := fnNorm == "ROW" || fnNorm == "COLUMN" || fnNorm == "ROWS" || fnNorm == "COLUMNS" || fnNorm == "ISREF" || fnNorm == "OFFSET" || fnNorm == "FORMULATEXT" || fnNorm == "ISFORMULA" || fnNorm == "SHEET" || fnNorm == "SHEETS" || fnNorm == "CELL" || fnNorm == "TYPE"
				for idx, arg := range n.args {
					isAreaArg := arg != nil && (arg.kind == xlsxExprRange || arg.kind == xlsxExprName || arg.kind == xlsxExprSpill || arg.kind == xlsxExprUnion || (arg.kind == xlsxExprRef && (strings.ContainsRune(arg.refText, ':') || (arg.sheetRef != "" && strings.ContainsRune(arg.sheetRef, ':')))))
					if argKeepRef && isAreaArg {
						continue
					}
					if idx == 0 && firstArgKeepRef && arg != nil && (arg.kind == xlsxExprRef || arg.kind == xlsxExprName || arg.kind == xlsxExprRange || arg.kind == xlsxExprSpill || arg.kind == xlsxExprUnion) {
						continue
					}
					_ = walk(arg, false, argKeepRef)
				}
			}
		} else {
			if n.left != nil && n.kind != xlsxExprRange {
				_ = walk(n.left, n.kind == xlsxExprField || n.kind == xlsxExprSpill, noImplicit)
			}
			if n.right != nil && n.kind != xlsxExprRange {
				_ = walk(n.right, false, noImplicit)
			}
			for _, a := range n.args {
				_ = walk(a, false, noImplicit)
			}
		}
		if ctx.Err() != nil || ev.abortErr != nil {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		evalNode := xlsxSubstituteCachedAST(n, cachedVals)
		if keepRef || !xlsxStepEvalNeedRecord(n) {
			if n == ast {
				return ev.evalRootExpr(evalNode, sIdx, r, c)
			}
			return ev.evalExpr(evalNode, sIdx, r, c)
		}
		subExpr := xlsxFormatASTExpr(n, overrides)
		var rawVal xlsxFormulaValue
		if n == ast {
			rawVal = ev.evalRootExpr(evalNode, sIdx, r, c)
		} else {
			rawVal = ev.evalExpr(evalNode, sIdx, r, c)
		}
		if ctx.Err() != nil || ev.abortErr != nil {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		if !noImplicit && isLegacyScalar && rawVal.kind == xlsxValRef && (rawVal.refVal().endRow > rawVal.refVal().startRow || rawVal.refVal().endCol > rawVal.refVal().startCol || rawVal.refVal().sheetSpan > 0) {
			rawVal = ev.applyImplicitIntersection(rawVal, r, c)
		}
		resVal := rawVal
		if resVal.kind == xlsxValRef {
			if resVal.refVal().startRow == resVal.refVal().endRow && resVal.refVal().startCol == resVal.refVal().endCol && resVal.refVal().sheetSpan == 0 {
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
	_ = walk(ast, false, false)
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

// Compare 比较当前基准工作簿与目标工作簿的工作表增删改重排、单元格值/公式/样式/超链接/批注、结构化表、条件格式、合并单元格、定义名称、元数据与主题差异
// 入参: other 目标对比工作簿指针, opts 可选比较配置项（多次传入取末项）
// 返回: *WorkbookDiff 结构化工作簿差异报告, error 参数为空错误
func (wb *Workbook) Compare(other *Workbook, opts ...WorkbookCompareOptions) (*WorkbookDiff, error) {
	return wb.CompareContext(context.Background(), other, opts...)
}

// CompareContext 在支持上下文取消的前提下比较当前基准工作簿与目标工作簿的工作表增删改重排、单元格值/公式/样式/超链接/批注、结构化表、条件格式、合并单元格、定义名称、元数据与主题差异
// 入参: ctx 取消上下文，nil采用Background, other 目标对比工作簿指针, opts 可选比较配置项（多次传入取末项）
// 返回: *WorkbookDiff 结构化工作簿差异报告, error 参数为空或取消错误
func (wb *Workbook) CompareContext(ctx context.Context, other *Workbook, opts ...WorkbookCompareOptions) (*WorkbookDiff, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if wb == nil || other == nil {
		return nil, ErrNilArgument
	}
	var opt WorkbookCompareOptions
	if len(opts) > 0 {
		opt = opts[len(opts)-1]
	}
	tol := opt.NumericTolerance
	if tol < 0 || !isFiniteFloat(tol) {
		tol = 0
	}
	diff := &WorkbookDiff{Equal: true}
	tdA := xlsxEffectiveThemeData(wb.Theme)
	tdB := xlsxEffectiveThemeData(other.Theme)
	if !opt.IgnoreFormatting && xlsxThemeFingerprint(wb.Theme) != xlsxThemeFingerprint(other.Theme) {
		diff.ThemeChanged = true
		diff.Equal = false
		diff.MetadataChanges = append(diff.MetadataChanges, "theme changed")
	}
	if wb.Date1904 != other.Date1904 {
		diff.Equal = false
		diff.MetadataChanges = append(diff.MetadataChanges, "date1904 changed")
	}
	if !opt.IgnoreMetadata {
		if wb.Properties.Title != other.Properties.Title {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "title changed")
		}
		if wb.Properties.Subject != other.Properties.Subject {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "subject changed")
		}
		if wb.Properties.Creator != other.Properties.Creator {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "creator changed")
		}
		if wb.Properties.Keywords != other.Properties.Keywords {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "keywords changed")
		}
		if wb.Properties.Description != other.Properties.Description {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "description changed")
		}
		if wb.Properties.LastModifiedBy != other.Properties.LastModifiedBy {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "lastModifiedBy changed")
		}
		if wb.Properties.Category != other.Properties.Category {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "category changed")
		}
		if wb.Properties.ContentStatus != other.Properties.ContentStatus {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "contentStatus changed")
		}
		if wb.Properties.Revision != other.Properties.Revision {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "revision changed")
		}
		if wb.Properties.Identifier != other.Properties.Identifier {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "identifier changed")
		}
		if wb.Properties.Version != other.Properties.Version {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "version changed")
		}
		if wb.Properties.Company != other.Properties.Company {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "company changed")
		}
		if wb.Properties.Manager != other.Properties.Manager {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "manager changed")
		}
		if wb.Properties.Language != other.Properties.Language {
			diff.Equal = false
			diff.MetadataChanges = append(diff.MetadataChanges, "language changed")
		}
	}
	type indexedSheet struct {
		idx int
		sh  *Sheet
	}
	var oldList []indexedSheet
	for i, sh := range wb.Sheets {
		if sh == nil || (opt.IgnoreHiddenSheets && (sh.Hidden || sh.VeryHidden)) {
			continue
		}
		oldList = append(oldList, indexedSheet{idx: i, sh: sh})
	}
	var newList []indexedSheet
	for i, sh := range other.Sheets {
		if sh == nil || (opt.IgnoreHiddenSheets && (sh.Hidden || sh.VeryHidden)) {
			continue
		}
		newList = append(newList, indexedSheet{idx: i, sh: sh})
	}
	usedOld := make([]bool, len(oldList))
	usedNew := make([]bool, len(newList))
	type sheetMatch struct {
		oi int
		ni int
	}
	var matches []sheetMatch
	for ni, ns := range newList {
		for oi, os := range oldList {
			if usedOld[oi] {
				continue
			}
			if os.sh.Name == ns.sh.Name {
				usedOld[oi] = true
				usedNew[ni] = true
				matches = append(matches, sheetMatch{oi: oi, ni: ni})
				break
			}
		}
	}
	for ni, ns := range newList {
		if usedNew[ni] {
			continue
		}
		for oi, os := range oldList {
			if usedOld[oi] {
				continue
			}
			if MatchSheetName(os.sh.Name, ns.sh.Name) {
				usedOld[oi] = true
				usedNew[ni] = true
				matches = append(matches, sheetMatch{oi: oi, ni: ni})
				break
			}
		}
	}
	var oldFeats []map[string]struct{}
	var oldFeatReady []bool
	for ni, ns := range newList {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if usedNew[ni] {
			continue
		}
		newFeat := xlsxCollectSheetCompareFeatures(ns.sh)
		if len(newFeat) == 0 {
			continue
		}
		if oldFeats == nil {
			oldFeats = make([]map[string]struct{}, len(oldList))
			oldFeatReady = make([]bool, len(oldList))
		}
		bestOI := -1
		bestScore := 0.45
		for oi, os := range oldList {
			if usedOld[oi] {
				continue
			}
			if !oldFeatReady[oi] {
				oldFeats[oi] = xlsxCollectSheetCompareFeatures(os.sh)
				oldFeatReady[oi] = true
			}
			sc := xlsxSheetFeatureSimilarity(oldFeats[oi], newFeat)
			if oi == ni && sc >= 0.45 {
				sc += 0.05
			}
			if sc > bestScore {
				bestScore = sc
				bestOI = oi
			}
		}
		if bestOI >= 0 {
			usedOld[bestOI] = true
			usedNew[ni] = true
			matches = append(matches, sheetMatch{oi: bestOI, ni: ni})
		}
	}
	slices.SortFunc(matches, func(a, b sheetMatch) int {
		return cmp.Compare(a.ni, b.ni)
	})
	oiSeq := make([]int, len(matches))
	for i, m := range matches {
		oiSeq[i] = m.oi
	}
	movedMask := xlsxMovedMatchMask(oiSeq)
	for oi, os := range oldList {
		if usedOld[oi] {
			continue
		}
		diff.Equal = false
		diff.RemovedSheets = append(diff.RemovedSheets, os.idx)
		diff.Sheets = append(diff.Sheets, SheetDiff{
			Kind:     WorkbookDiffRemoved,
			OldIndex: os.idx,
			NewIndex: -1,
			OldName:  os.sh.Name,
			Summary:  []string{"sheet removed"},
		})
	}
	renamedSheets := make(map[string]string)
	for mi, m := range matches {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		os := oldList[m.oi]
		ns := newList[m.ni]
		sd := SheetDiff{
			Kind:     WorkbookDiffUnchanged,
			OldIndex: os.idx,
			NewIndex: ns.idx,
			OldName:  os.sh.Name,
			NewName:  ns.sh.Name,
		}
		moved := !opt.IgnoreSheetOrder && movedMask[mi]
		if os.sh.Name != ns.sh.Name {
			sd.Summary = append(sd.Summary, "sheet renamed")
			renamedSheets[strings.ToLower(os.sh.Name)] = ns.sh.Name
		}
		if os.sh.Hidden != ns.sh.Hidden || os.sh.VeryHidden != ns.sh.VeryHidden {
			sd.HiddenChanged = true
			sd.Summary = append(sd.Summary, "hidden state changed")
		}
		var cmA, cmB map[[2]int]string
		if !opt.IgnoreComments {
			cmA = xlsxBuildCommentMap(os.sh)
			cmB = xlsxBuildCommentMap(ns.sh)
		}
		mastersA := xlsxBuildSharedFormulaMasters(os.sh)
		mastersB := xlsxBuildSharedFormulaMasters(ns.sh)
		coordSet := make(map[[2]int]struct{})
		for r, cols := range os.sh.Rows {
			for c := range cols {
				coordSet[[2]int{r, c}] = struct{}{}
			}
		}
		for r, cols := range ns.sh.Rows {
			for c := range cols {
				coordSet[[2]int{r, c}] = struct{}{}
			}
		}
		for k := range cmA {
			coordSet[k] = struct{}{}
		}
		for k := range cmB {
			coordSet[k] = struct{}{}
		}
		addRangeHLs := func(sh *Sheet) {
			for _, rhl := range sh.rangeHyperlinks {
				if rhl.rng.EndRow < rhl.rng.StartRow || rhl.rng.EndCol < rhl.rng.StartCol {
					continue
				}
				r0, c0, r1, c1 := max(rhl.rng.StartRow, 0), max(rhl.rng.StartCol, 0), rhl.rng.EndRow, rhl.rng.EndCol
				if r1 < r0 || c1 < c0 {
					continue
				}
				rowsSpan := uint64(r1-r0) + 1
				colsSpan := uint64(c1-c0) + 1
				if rowsSpan > 65536 || colsSpan > 65536 || rowsSpan*colsSpan > 65536 {
					coordSet[[2]int{r0, c0}] = struct{}{}
					continue
				}
				for r := r0; r <= r1; r++ {
					for c := c0; c <= c1; c++ {
						coordSet[[2]int{r, c}] = struct{}{}
					}
				}
			}
		}
		if !slices.Equal(os.sh.rangeHyperlinks, ns.sh.rangeHyperlinks) {
			addRangeHLs(os.sh)
			addRangeHLs(ns.sh)
		}
		coords := make([][2]int, 0, len(coordSet))
		for k := range coordSet {
			coords = append(coords, k)
		}
		sort.Slice(coords, func(i, j int) bool {
			if coords[i][0] != coords[j][0] {
				return coords[i][0] < coords[j][0]
			}
			return coords[i][1] < coords[j][1]
		})
		for idx, rc := range coords {
			if idx&1023 == 0 {
				if err := ctx.Err(); err != nil {
					return nil, err
				}
			}
			r, c := rc[0], rc[1]
			cellA := os.sh.Cell(r, c)
			cellB := ns.sh.Cell(r, c)
			valA := xlsxCellCompareValue(cellA)
			valB := xlsxCellCompareValue(cellB)
			fA := xlsxCellFormulaDesc(r, c, cellA, mastersA)
			fB := xlsxCellFormulaDesc(r, c, cellB, mastersB)
			linkA := xlsxCellLinkSignature(os.sh, r, c, cellA)
			linkB := xlsxCellLinkSignature(ns.sh, r, c, cellB)
			imgA := xlsxCellImageSignature(cellA.image())
			imgB := xlsxCellImageSignature(cellB.image())
			rvA := xlsxCellRichValueSignature(cellA.richValue())
			rvB := xlsxCellRichValueSignature(cellB.richValue())
			comA := cmA[rc]
			comB := cmB[rc]
			stA, stB := "", ""
			if !opt.IgnoreFormatting {
				stA = xlsxStyleSignature(os.sh.effectiveCellStyle(r, c), tdA)
				stB = xlsxStyleSignature(ns.sh.effectiveCellStyle(r, c), tdB)
			}
			oldPresent := cellA.Type != CellEmpty || valA != "" || fA != "" || linkA != "" || imgA != "" || cellA.IsCheckbox || rvA != "" || comA != "" || (!opt.IgnoreFormatting && cellA.Style != nil)
			newPresent := cellB.Type != CellEmpty || valB != "" || fB != "" || linkB != "" || imgB != "" || cellB.IsCheckbox || rvB != "" || comB != "" || (!opt.IgnoreFormatting && cellB.Style != nil)
			if !oldPresent && !newPresent {
				continue
			}
			var changes []string
			valChanged := false
			if valA != valB || (cellA.Type != cellB.Type && !(cellA.Type == CellEmpty && valB == "") && !(cellB.Type == CellEmpty && valA == "")) {
				numA, okNA := xlsxCellCompareNumeric(cellA, wb.Date1904)
				numB, okNB := xlsxCellCompareNumeric(cellB, other.Date1904)
				if okNA && okNB {
					if math.Abs(numA-numB) > tol {
						valChanged = true
					}
				} else if valA != valB || cellA.Type != cellB.Type {
					valChanged = true
				}
			}
			if valChanged {
				changes = append(changes, "value changed")
			}
			formulaChanged := false
			if !opt.IgnoreFormulas && fA != fB {
				formulaChanged = true
				changes = append(changes, "formula changed")
			}
			styleChanged := false
			if !opt.IgnoreFormatting {
				if stA != stB {
					styleChanged = true
					changes = append(changes, "style changed")
				}
				if len(cellA.richText()) > 0 || len(cellB.richText()) > 0 {
					if xlsxRichRunsStyleSignature(cellA.richText(), tdA) != xlsxRichRunsStyleSignature(cellB.richText(), tdB) {
						styleChanged = true
						if !valChanged {
							changes = append(changes, "rich text formatting changed")
						}
					}
				}
			}
			if linkA != linkB {
				changes = append(changes, "hyperlink changed")
			}
			if imgA != imgB {
				changes = append(changes, "image changed")
			}
			if cellA.IsCheckbox != cellB.IsCheckbox {
				changes = append(changes, "checkbox changed")
			}
			if rvA != rvB {
				changes = append(changes, "rich value changed")
			}
			commentChanged := false
			if !opt.IgnoreComments && comA != comB {
				commentChanged = true
				changes = append(changes, "comment changed")
			}
			if len(changes) == 0 {
				continue
			}
			kind := WorkbookDiffModified
			if !oldPresent && newPresent {
				kind = WorkbookDiffAdded
			} else if oldPresent && !newPresent {
				kind = WorkbookDiffRemoved
			}
			cd := CellDiff{
				Kind:           kind,
				Row:            r,
				Col:            c,
				Ref:            xlsxFormatCellRef(r, c),
				OldValue:       valA,
				NewValue:       valB,
				StyleChanged:   styleChanged,
				CommentChanged: commentChanged,
				OldComment:     comA,
				NewComment:     comB,
				Changes:        changes,
			}
			if !opt.IgnoreFormulas || formulaChanged {
				cd.OldFormula = fA
				cd.NewFormula = fB
			}
			sd.CellDiffs = append(sd.CellDiffs, cd)
		}
		sd.TableDiffs = xlsxCompareSheetTables(os.sh, ns.sh, opt.IgnoreFormatting)
		sd.ConditionalFormattingDiffs = xlsxCompareConditionalFormats(os.sh, ns.sh, tdA, tdB, opt.IgnoreFormatting)
		sd.MergeDiffs = xlsxCompareMerges(os.sh, ns.sh)
		if len(sd.CellDiffs) > 0 {
			sd.Summary = append(sd.Summary, strconv.Itoa(len(sd.CellDiffs))+" cell diff(s)")
		}
		if len(sd.TableDiffs) > 0 {
			sd.Summary = append(sd.Summary, strconv.Itoa(len(sd.TableDiffs))+" table diff(s)")
		}
		if len(sd.ConditionalFormattingDiffs) > 0 {
			sd.Summary = append(sd.Summary, strconv.Itoa(len(sd.ConditionalFormattingDiffs))+" conditional formatting diff(s)")
		}
		if len(sd.MergeDiffs) > 0 {
			sd.Summary = append(sd.Summary, strconv.Itoa(len(sd.MergeDiffs))+" merge diff(s)")
		}
		contentChanged := os.sh.Name != ns.sh.Name || sd.HiddenChanged || len(sd.CellDiffs) > 0 || len(sd.TableDiffs) > 0 || len(sd.ConditionalFormattingDiffs) > 0 || len(sd.MergeDiffs) > 0
		if moved {
			diff.MovedSheets = append(diff.MovedSheets, [2]int{os.idx, ns.idx})
			sd.Summary = append(sd.Summary, "sheet moved")
		}
		if contentChanged {
			sd.Kind = WorkbookDiffModified
			diff.ModifiedSheets = append(diff.ModifiedSheets, ns.idx)
			diff.Equal = false
		} else if moved {
			sd.Kind = WorkbookDiffMoved
			diff.Equal = false
		}
		diff.Sheets = append(diff.Sheets, sd)
	}
	for ni, ns := range newList {
		if usedNew[ni] {
			continue
		}
		diff.Equal = false
		diff.AddedSheets = append(diff.AddedSheets, ns.idx)
		diff.Sheets = append(diff.Sheets, SheetDiff{
			Kind:     WorkbookDiffAdded,
			OldIndex: -1,
			NewIndex: ns.idx,
			NewName:  ns.sh.Name,
			Summary:  []string{"sheet added"},
		})
	}
	diff.DefinedNameDiffs = xlsxCompareDefinedNames(wb, other, opt.IgnoreHiddenSheets, renamedSheets)
	if len(diff.DefinedNameDiffs) > 0 {
		diff.Equal = false
	}
	return diff, nil
}

// ImportSheet 从源工作簿深度导入指定索引工作表至当前工作簿末尾（隔离样式与媒体句柄、跨Date1904历法精确换算、默认跨主题烘焙源视觉RGB以保真并可配置复用目标主题、去重结构化表格与对话式批注人物并迁移关联定义名称）
// 入参: src 源工作簿指针（支持同工作簿自导入）, sheetIdx 源工作表0基索引, opts 可选导入配置（多次传入取末项）
// 返回: *Sheet 导入后的新工作表指针, error 空参数或索引越界错误
func (wb *Workbook) ImportSheet(src *Workbook, sheetIdx int, opts ...WorkbookImportOptions) (*Sheet, error) {
	if wb == nil || src == nil {
		return nil, ErrNilArgument
	}
	if sheetIdx < 0 || sheetIdx >= len(src.Sheets) || src.Sheets[sheetIdx] == nil {
		return nil, fmt.Errorf("%w: sheet index %d out of [0,%d)", ErrOutOfRange, sheetIdx, len(src.Sheets))
	}
	var opt WorkbookImportOptions
	if len(opts) > 0 {
		opt = opts[len(opts)-1]
	}
	srcSheet := src.Sheets[sheetIdx]
	srcOldName := srcSheet.Name
	srcDate1904 := src.Date1904 || srcSheet.date1904
	srcPeopleSnap := append([]WorkbookPerson(nil), src.People...)
	srcDNSnap := append([]DefinedName(nil), src.DefinedNames...)
	srcThemeSnap := src.Theme
	usedNames := make(map[string]bool, len(wb.Sheets))
	for _, sh := range wb.Sheets {
		if sh != nil && sh.Name != "" {
			usedNames[strings.ToLower(sh.Name)] = true
		}
	}
	desiredName := srcOldName
	if strings.TrimSpace(opt.TargetName) != "" {
		desiredName = opt.TargetName
	}
	newName := xlsxAllocUniqueSheetName(usedNames, desiredName, len(wb.Sheets))
	usedTables, usedPivots, usedSlicers, usedSlicerCaches, usedTimelines, usedTimelineCaches, usedQueryTables, usedCodeNames, usedCommentGUIDs, maxTableID, maxCacheID := xlsxCollectWorkbookUsedObjects(wb)
	cp := xlsxCloneSheet(srcSheet)
	cp.Name = newName
	cp.wb = wb
	xlsxConvertSheetDateSystem(cp, srcDate1904, wb.Date1904, wb.IndexedColors)
	shouldBake := false
	if !opt.UseDestinationTheme {
		if len(wb.Sheets) == 0 && wb.Theme == nil && srcThemeSnap != nil {
			wb.Theme = xlsxCloneTheme(srcThemeSnap)
		} else if !xlsxThemeColorSchemesEqual(srcThemeSnap, wb.Theme) {
			shouldBake = true
		}
	}
	if shouldBake {
		xlsxBakeSheetThemeColors(cp, xlsxEffectiveThemeData(srcThemeSnap))
	}
	tableRename, pivotRename := xlsxSanitizeImportedSheetObjects(cp, usedTables, usedPivots, usedSlicers, usedSlicerCaches, usedTimelines, usedTimelineCaches, usedQueryTables, usedCodeNames, &maxTableID, &maxCacheID)
	xlsxApplyImportedObjectRenames(cp, tableRename, pivotRename)
	sheetMap := make(map[string]string, 1)
	if srcOldName != "" && !strings.EqualFold(srcOldName, newName) {
		sheetMap[strings.ToLower(srcOldName)] = newName
	}
	xlsxRewriteSheetReferences(cp, sheetMap, tableRename)
	xlsxMergePeopleAndRemapComments(wb, srcPeopleSnap, []*Sheet{cp}, usedCommentGUIDs)
	newSheetIdx := len(wb.Sheets)
	wb.Sheets = append(wb.Sheets, cp)
	if !opt.SkipDefinedNames && len(srcDNSnap) > 0 {
		rewriteDN := func(expr string) string {
			res := expr
			if len(sheetMap) > 0 {
				res = xlsxRewriteFormulaSheetNames(res, sheetMap)
			}
			if len(tableRename) > 0 {
				res = xlsxRenameTableInFormula(res, tableRename)
			}
			return res
		}
		existGlobalFormula := make(map[string]string)
		for _, dn := range wb.DefinedNames {
			if !dn.HasLocalSheetID {
				existGlobalFormula[strings.ToLower(dn.Name)] = strings.TrimPrefix(strings.TrimSpace(dn.Formula), "=")
			}
		}
		refIdents := make(map[string]bool)
		for _, cols := range cp.Rows {
			for _, cell := range cols {
				xlsxCollectFormulaIdentifiers(cell.formula(), refIdents)
				xlsxCollectFormulaIdentifiers(cell.linkLocation(), refIdents)
				xlsxCollectFormulaIdentifiers(cell.dataTableR1(), refIdents)
				xlsxCollectFormulaIdentifiers(cell.dataTableR2(), refIdents)
			}
		}
		for _, rhl := range cp.rangeHyperlinks {
			xlsxCollectFormulaIdentifiers(rhl.location, refIdents)
		}
		for _, cf := range cp.ConditionalFormats {
			for _, rl := range cf.Rules {
				for _, f := range rl.Formulas {
					xlsxCollectFormulaIdentifiers(f, refIdents)
				}
				for _, v := range rl.Values {
					if strings.EqualFold(v.Type, "formula") && v.Value != "" {
						xlsxCollectFormulaIdentifiers(v.Value, refIdents)
					}
				}
			}
		}
		for _, dv := range cp.DataValidations {
			xlsxCollectFormulaIdentifiers(dv.Formula1, refIdents)
			xlsxCollectFormulaIdentifiers(dv.Formula2, refIdents)
		}
		for _, sg := range cp.SparklineGroups {
			xlsxCollectFormulaIdentifiers(sg.DateAxisFormula, refIdents)
			for _, sp := range sg.Sparklines {
				xlsxCollectFormulaIdentifiers(sp.Formula, refIdents)
			}
		}
		for _, tbl := range cp.Tables {
			for _, col := range tbl.Columns {
				xlsxCollectFormulaIdentifiers(col.CalculatedColumnFormula, refIdents)
				xlsxCollectFormulaIdentifiers(col.TotalsRowFormula, refIdents)
			}
		}
		for _, fc := range cp.FormControls {
			xlsxCollectFormulaIdentifiers(fc.LinkedCell, refIdents)
			xlsxCollectFormulaIdentifiers(fc.InputRange, refIdents)
		}
		for _, sc := range cp.Charts {
			xlsxCollectChartIdentifiers(sc.Chart, refIdents)
		}
		importedLocal := make(map[string]bool)
		for _, dn := range srcDNSnap {
			if dn.HasLocalSheetID && dn.LocalSheetID == sheetIdx {
				xlsxCollectFormulaIdentifiers(dn.Formula, refIdents)
				cpDN := dn
				cpDN.LocalSheetID = newSheetIdx
				cpDN.HasLocalSheetID = true
				cpDN.Formula = rewriteDN(dn.Formula)
				wb.DefinedNames = append(wb.DefinedNames, cpDN)
				importedLocal[strings.ToLower(dn.Name)] = true
			}
		}
		srcGlobalByLow := make(map[string]DefinedName)
		for _, dn := range srcDNSnap {
			if !dn.HasLocalSheetID {
				srcGlobalByLow[strings.ToLower(dn.Name)] = dn
			}
		}
		queue := make([]string, 0, len(refIdents))
		for id := range refIdents {
			queue = append(queue, id)
		}
		sort.Strings(queue)
		needed := make(map[string]bool)
		for head := 0; head < len(queue); head++ {
			id := queue[head]
			if needed[id] {
				continue
			}
			dn, ok := srcGlobalByLow[id]
			if !ok {
				continue
			}
			needed[id] = true
			subIdents := make(map[string]bool)
			xlsxCollectFormulaIdentifiers(dn.Formula, subIdents)
			subKeys := make([]string, 0, len(subIdents))
			for sk := range subIdents {
				if !needed[sk] {
					subKeys = append(subKeys, sk)
				}
			}
			sort.Strings(subKeys)
			queue = append(queue, subKeys...)
		}
		for _, dn := range srcDNSnap {
			if dn.HasLocalSheetID {
				continue
			}
			low := strings.ToLower(dn.Name)
			if !needed[low] {
				continue
			}
			rewritten := rewriteDN(dn.Formula)
			normNew := strings.TrimPrefix(strings.TrimSpace(rewritten), "=")
			if oldFormula, exists := existGlobalFormula[low]; exists {
				if !strings.EqualFold(oldFormula, normNew) && !importedLocal[low] {
					cpDN := dn
					cpDN.HasLocalSheetID = true
					cpDN.LocalSheetID = newSheetIdx
					cpDN.Formula = rewritten
					wb.DefinedNames = append(wb.DefinedNames, cpDN)
					importedLocal[low] = true
				}
				continue
			}
			existGlobalFormula[low] = normNew
			cpDN := dn
			cpDN.Formula = rewritten
			wb.DefinedNames = append(wb.DefinedNames, cpDN)
		}
	}
	wb.markFullDirty()
	xlsxRebindWorkbookSheets(wb)
	return cp, nil
}

// AppendWorkbook 将源工作簿全部工作表、跨表公式/图表引用、结构化表格、对话式批注人物与全局/局部定义名称无损追加合并至当前工作簿末尾（跨Date1904历法精确换算，默认跨主题烘焙源视觉RGB以保真，可配置复用目标主题）
// 入参: src 源工作簿指针（支持同工作簿自追加）, opts 可选追加配置（多次传入取末项）
// 返回: error 空参数错误
func (wb *Workbook) AppendWorkbook(src *Workbook, opts ...WorkbookAppendOptions) error {
	if wb == nil || src == nil {
		return ErrNilArgument
	}
	var opt WorkbookAppendOptions
	if len(opts) > 0 {
		opt = opts[len(opts)-1]
	}
	srcSheetsSnap := append([]*Sheet(nil), src.Sheets...)
	srcPeopleSnap := append([]WorkbookPerson(nil), src.People...)
	srcDNSnap := append([]DefinedName(nil), src.DefinedNames...)
	srcThemeSnap := src.Theme
	srcDate1904Base := src.Date1904
	if len(srcSheetsSnap) == 0 {
		return nil
	}
	usedNames := make(map[string]bool, len(wb.Sheets)+len(srcSheetsSnap))
	for _, sh := range wb.Sheets {
		if sh != nil && sh.Name != "" {
			usedNames[strings.ToLower(sh.Name)] = true
		}
	}
	usedTables, usedPivots, usedSlicers, usedSlicerCaches, usedTimelines, usedTimelineCaches, usedQueryTables, usedCodeNames, usedCommentGUIDs, maxTableID, maxCacheID := xlsxCollectWorkbookUsedObjects(wb)
	shouldBake := false
	if !opt.UseDestinationTheme {
		if len(wb.Sheets) == 0 && wb.Theme == nil && srcThemeSnap != nil {
			wb.Theme = xlsxCloneTheme(srcThemeSnap)
		} else if !xlsxThemeColorSchemesEqual(srcThemeSnap, wb.Theme) {
			shouldBake = true
		}
	}
	srcTD := xlsxEffectiveThemeData(srcThemeSnap)
	sheetMap := make(map[string]string, len(srcSheetsSnap))
	sheetIdxMap := make(map[int]int, len(srcSheetsSnap))
	allTableRename := make(map[string]string)
	allPivotRename := make(map[string]string)
	imported := make([]*Sheet, 0, len(srcSheetsSnap))
	importedIndices := make([]int, 0, len(srcSheetsSnap))
	for oldIdx, srcSh := range srcSheetsSnap {
		if srcSh == nil {
			continue
		}
		newName := xlsxAllocUniqueSheetName(usedNames, srcSh.Name, len(wb.Sheets)+len(imported))
		cp := xlsxCloneSheet(srcSh)
		cp.Name = newName
		cp.wb = wb
		xlsxConvertSheetDateSystem(cp, srcDate1904Base || srcSh.date1904, wb.Date1904, wb.IndexedColors)
		if shouldBake {
			xlsxBakeSheetThemeColors(cp, srcTD)
		}
		tRen, pRen := xlsxSanitizeImportedSheetObjects(cp, usedTables, usedPivots, usedSlicers, usedSlicerCaches, usedTimelines, usedTimelineCaches, usedQueryTables, usedCodeNames, &maxTableID, &maxCacheID)
		for k, v := range tRen {
			allTableRename[k] = v
		}
		for k, v := range pRen {
			allPivotRename[k] = v
		}
		if srcSh.Name != "" && !strings.EqualFold(srcSh.Name, newName) {
			sheetMap[strings.ToLower(srcSh.Name)] = newName
		}
		newIdx := len(wb.Sheets) + len(imported)
		sheetIdxMap[oldIdx] = newIdx
		imported = append(imported, cp)
		importedIndices = append(importedIndices, newIdx)
	}
	for _, cp := range imported {
		xlsxApplyImportedObjectRenames(cp, allTableRename, allPivotRename)
		xlsxRewriteSheetReferences(cp, sheetMap, allTableRename)
	}
	xlsxMergePeopleAndRemapComments(wb, srcPeopleSnap, imported, usedCommentGUIDs)
	wb.Sheets = append(wb.Sheets, imported...)
	if !opt.SkipDefinedNames && len(srcDNSnap) > 0 {
		rewriteDN := func(expr string) string {
			res := expr
			if len(sheetMap) > 0 {
				res = xlsxRewriteFormulaSheetNames(res, sheetMap)
			}
			if len(allTableRename) > 0 {
				res = xlsxRenameTableInFormula(res, allTableRename)
			}
			return res
		}
		existGlobalFormula := make(map[string]string)
		for _, dn := range wb.DefinedNames {
			if !dn.HasLocalSheetID {
				existGlobalFormula[strings.ToLower(dn.Name)] = strings.TrimPrefix(strings.TrimSpace(dn.Formula), "=")
			}
		}
		importedLocals := make(map[int]map[string]bool, len(importedIndices))
		for _, dn := range srcDNSnap {
			if !dn.HasLocalSheetID {
				continue
			}
			newIdx, ok := sheetIdxMap[dn.LocalSheetID]
			if !ok {
				continue
			}
			cpDN := dn
			cpDN.LocalSheetID = newIdx
			cpDN.HasLocalSheetID = true
			cpDN.Formula = rewriteDN(dn.Formula)
			wb.DefinedNames = append(wb.DefinedNames, cpDN)
			if importedLocals[newIdx] == nil {
				importedLocals[newIdx] = make(map[string]bool)
			}
			importedLocals[newIdx][strings.ToLower(dn.Name)] = true
		}
		for _, dn := range srcDNSnap {
			if dn.HasLocalSheetID {
				continue
			}
			low := strings.ToLower(dn.Name)
			rewritten := rewriteDN(dn.Formula)
			normNew := strings.TrimPrefix(strings.TrimSpace(rewritten), "=")
			if oldFormula, exists := existGlobalFormula[low]; exists {
				if !strings.EqualFold(oldFormula, normNew) {
					for _, newIdx := range importedIndices {
						if importedLocals[newIdx] != nil && importedLocals[newIdx][low] {
							continue
						}
						cpDN := dn
						cpDN.HasLocalSheetID = true
						cpDN.LocalSheetID = newIdx
						cpDN.Formula = rewritten
						wb.DefinedNames = append(wb.DefinedNames, cpDN)
						if importedLocals[newIdx] == nil {
							importedLocals[newIdx] = make(map[string]bool)
						}
						importedLocals[newIdx][low] = true
					}
				}
				continue
			}
			existGlobalFormula[low] = normNew
			cpDN := dn
			cpDN.Formula = rewritten
			wb.DefinedNames = append(wb.DefinedNames, cpDN)
		}
	}
	wb.markFullDirty()
	xlsxRebindWorkbookSheets(wb)
	return nil
}
