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
	"math"
	"math/rand/v2"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"time"
	"unicode"
)

// Excel公式标准错误值、行列上限与词法令牌类型常量
const (
	xlsxErrDiv0                         = "#DIV/0!"
	xlsxErrNA                           = "#N/A"
	xlsxErrValue                        = "#VALUE!"
	xlsxErrRef                          = "#REF!"
	xlsxErrName                         = "#NAME?"
	xlsxErrNum                          = "#NUM!"
	xlsxErrNull                         = "#NULL!"
	xlsxErrSpill                        = "#SPILL!"
	xlsxErrCalc                         = "#CALC!"
	xlsxMaxRowIdx                       = 1048575
	xlsxMaxColIdx                       = 16383
	xlsxMaxEvalDepth                    = 128
	xlsxValEmpty     xlsxFormulaValKind = iota
	xlsxValNum
	xlsxValStr
	xlsxValBool
	xlsxValErr
	xlsxValRef
	xlsxValRefList
	xlsxValArray
	xlsxValLambda
)

// Excel公式词法令牌与抽象语法树节点类型枚举
const (
	xlsxTokEOF xlsxTokKind = iota
	xlsxTokNum
	xlsxTokStr
	xlsxTokBool
	xlsxTokErr
	xlsxTokIdent
	xlsxTokRef
	xlsxTokOp
	xlsxTokLParen
	xlsxTokRParen
	xlsxTokLBrace
	xlsxTokRBrace
	xlsxTokComma
	xlsxTokSemi
	xlsxTokColon
	xlsxTokPercent
	xlsxTokAt
	xlsxTokHash
)

// Excel公式AST节点分类枚举
const (
	xlsxExprLit xlsxExprKind = iota
	xlsxExprRef
	xlsxExprName
	xlsxExprUnary
	xlsxExprBinary
	xlsxExprPercent
	xlsxExprCall
	xlsxExprInvoke
	xlsxExprArray
	xlsxExprRange
	xlsxExprIntersect
	xlsxExprUnion
	xlsxExprImplicit
	xlsxExprSpill
)

// xlsxErrorCodes 保存Excel标准错误字面量与ERROR.TYPE编号映射
var xlsxErrorCodes = map[string]int{
	xlsxErrNull:  1,
	xlsxErrDiv0:  2,
	xlsxErrValue: 3,
	xlsxErrRef:   4,
	xlsxErrName:  5,
	xlsxErrNum:   6,
	xlsxErrNA:    7,
	xlsxErrSpill: 9,
	xlsxErrCalc:  14,
}

// xlsxFormulaValKind 表示公式求值结果的运行时类型
type xlsxFormulaValKind uint8

// xlsxTokKind 表示公式词法分析器输出的令牌类型
type xlsxTokKind uint8

// xlsxExprKind 表示公式抽象语法树节点类型
type xlsxExprKind uint8

// xlsxCellCoord 唯一标识工作簿内跨表单元格坐标
type xlsxCellCoord struct {
	sheet int
	row   int
	col   int
}

// xlsxCellRange 表示工作簿内的二维单元格区域引用（sheetSpan>0表示3D跨表，extLinkIdx>0表示外部链接）
type xlsxCellRange struct {
	sheet      int
	sheetSpan  int
	extLinkIdx int
	startRow   int
	startCol   int
	endRow     int
	endCol     int
}

// xlsxFormulaValue 表示公式引擎运行时值（空、数值、文本、布尔、错误、引用、并集、二维数组或Lambda闭包）
type xlsxFormulaValue struct {
	kind         xlsxFormulaValKind
	num          float64
	str          string
	bval         bool
	ref          xlsxCellRange
	refs         []xlsxCellRange
	rows         int
	cols         int
	items        []xlsxFormulaValue
	lambdaParams []string
	lambdaBody   *xlsxExpr
	lambdaEnv    map[string]xlsxFormulaValue
}

// xlsxToken 表示公式词法分析出的单个词法单元
type xlsxToken struct {
	kind        xlsxTokKind
	text        string
	num         float64
	bval        bool
	sheet       string
	spaceBefore bool
}

// xlsxExpr 表示Excel公式抽象语法树节点
type xlsxExpr struct {
	kind     xlsxExprKind
	lit      xlsxFormulaValue
	op       string
	name     string
	sheetRef string
	refText  string
	left     *xlsxExpr
	right    *xlsxExpr
	args     []*xlsxExpr
	arrRows  int
	arrCols  int
}

// xlsxFormulaParser 实现Excel公式递归下降语法解析器
type xlsxFormulaParser struct {
	tokens []xlsxToken
	pos    int
}

// xlsxFormulaEval 实现带循环引用防护、依赖求值、动态数组溢出与词法作用域的工作簿级Excel公式求值器
type xlsxFormulaEval struct {
	sheets        []*Sheet
	sheetIndex    map[string]int
	definedNames  []DefinedName
	externalLinks []WorkbookExternalLink
	date1904      bool
	cache         map[xlsxCellCoord]xlsxFormulaValue
	rawCache      map[xlsxCellCoord]xlsxFormulaValue
	spillRanges   map[xlsxCellCoord]xlsxCellRange
	visiting      map[xlsxCellCoord]bool
	astCache      map[string]*xlsxExpr
	regexCache    map[string]*regexp.Regexp
	envStack      []map[string]xlsxFormulaValue
	depth         int
	preferCached  bool
}

// xlsxFormulaErrVal 构造指定错误码的公式错误值
// 入参: code Excel标准错误码字符串
// 返回: xlsxFormulaValue 错误类型公式值
func xlsxFormulaErrVal(code string) xlsxFormulaValue {
	return xlsxFormulaValue{kind: xlsxValErr, str: code}
}

// xlsxFormulaNumVal 构造数值型公式求值结果并拦截NaN与无穷大
// 入参: v 浮点数值
// 返回: xlsxFormulaValue 数值型或#NUM!错误公式值
func xlsxFormulaNumVal(v float64) xlsxFormulaValue {
	if math.IsNaN(v) || math.IsInf(v, 0) {
		return xlsxFormulaErrVal(xlsxErrNum)
	}
	if v == 0 {
		v = 0
	}
	return xlsxFormulaValue{kind: xlsxValNum, num: v}
}

// xlsxFormulaStrVal 构造文本型公式求值结果
// 入参: s 文本字符串
// 返回: xlsxFormulaValue 文本型公式值
func xlsxFormulaStrVal(s string) xlsxFormulaValue {
	return xlsxFormulaValue{kind: xlsxValStr, str: s}
}

// xlsxFormulaBoolVal 构造布尔型公式求值结果
// 入参: b 布尔值
// 返回: xlsxFormulaValue 布尔型公式值
func xlsxFormulaBoolVal(b bool) xlsxFormulaValue {
	return xlsxFormulaValue{kind: xlsxValBool, bval: b}
}

// xlsxShiftFormula 按Excel相对/绝对锁定规则将公式内单元格与区域引用偏移指定行列增量
// 入参: formula 原始公式表达式, rowDelta 行偏移增量, colDelta 列偏移增量
// 返回: string 平移引用后的公式表达式
func xlsxShiftFormula(formula string, rowDelta, colDelta int) string {
	if formula == "" || (rowDelta == 0 && colDelta == 0) {
		return formula
	}
	var out strings.Builder
	out.Grow(len(formula) + 16)
	n := len(formula)
	i := 0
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
			out.WriteString(formula[start:i])
			continue
		}
		if c == '$' || (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') {
			prevOK := i == 0
			if !prevOK {
				pc := formula[i-1]
				prevOK = !((pc >= 'A' && pc <= 'Z') || (pc >= 'a' && pc <= 'z') || (pc >= '0' && pc <= '9') || pc == '_' || pc == '.')
			}
			if prevOK {
				if shifted, nextPos, ok := xlsxTryShiftRefToken(formula, i, rowDelta, colDelta); ok {
					out.WriteString(shifted)
					i = nextPos
					continue
				}
			}
		}
		out.WriteByte(c)
		i++
	}
	return out.String()
}

// xlsxTryShiftRefToken 尝试从指定偏移解析并平移单个单元格、整行或整列引用
// 入参: s 公式字符串, pos 起始字节偏移, rowDelta 行偏移增量, colDelta 列偏移增量
// 返回: string 平移后的引用文本, int 消费结束字节偏移, bool 是否命中引用令牌
func xlsxTryShiftRefToken(s string, pos, rowDelta, colDelta int) (string, int, bool) {
	n := len(s)
	if aRef, next1, ok1 := xlsxParseSingleA1At(s, pos); ok1 {
		if next1 < n && (s[next1] == '(' || s[next1] == '!' || s[next1] == '_' || s[next1] == '.') {
			return "", pos, false
		}
		if next1 < n && ((s[next1] >= 'A' && s[next1] <= 'Z') || (s[next1] >= 'a' && s[next1] <= 'z') || (s[next1] >= '0' && s[next1] <= '9')) {
			return "", pos, false
		}
		res1 := xlsxFormatShiftedA1(aRef, rowDelta, colDelta)
		if next1 < n && s[next1] == ':' {
			if bRef, next2, ok2 := xlsxParseSingleA1At(s, next1+1); ok2 {
				if next2 >= n || !((s[next2] >= 'A' && s[next2] <= 'Z') || (s[next2] >= 'a' && s[next2] <= 'z') || (s[next2] >= '0' && s[next2] <= '9') || s[next2] == '_' || s[next2] == '(') {
					res2 := xlsxFormatShiftedA1(bRef, rowDelta, colDelta)
					if res1 == xlsxErrRef || res2 == xlsxErrRef {
						return xlsxErrRef, next2, true
					}
					return res1 + ":" + res2, next2, true
				}
			}
		}
		return res1, next1, true
	}
	if col1, abs1, next1, ok1 := xlsxParseColOnlyAt(s, pos); ok1 && next1 < n && s[next1] == ':' {
		if col2, abs2, next2, ok2 := xlsxParseColOnlyAt(s, next1+1); ok2 {
			if next2 >= n || !((s[next2] >= 'A' && s[next2] <= 'Z') || (s[next2] >= 'a' && s[next2] <= 'z') || (s[next2] >= '0' && s[next2] <= '9') || s[next2] == '_' || s[next2] == '(') {
				if !abs1 {
					col1 += colDelta
				}
				if !abs2 {
					col2 += colDelta
				}
				if col1 < 0 || col1 > xlsxMaxColIdx || col2 < 0 || col2 > xlsxMaxColIdx {
					return xlsxErrRef, next2, true
				}
				var sb strings.Builder
				if abs1 {
					sb.WriteByte('$')
				}
				sb.WriteString(xlsxColIndexToName(col1))
				sb.WriteByte(':')
				if abs2 {
					sb.WriteByte('$')
				}
				sb.WriteString(xlsxColIndexToName(col2))
				return sb.String(), next2, true
			}
		}
	}
	if row1, abs1, next1, ok1 := xlsxParseRowOnlyAt(s, pos); ok1 && next1 < n && s[next1] == ':' {
		if row2, abs2, next2, ok2 := xlsxParseRowOnlyAt(s, next1+1); ok2 {
			if next2 >= n || !((s[next2] >= 'A' && s[next2] <= 'Z') || (s[next2] >= 'a' && s[next2] <= 'z') || (s[next2] >= '0' && s[next2] <= '9') || s[next2] == '_' || s[next2] == '.') {
				if !abs1 {
					row1 += rowDelta
				}
				if !abs2 {
					row2 += rowDelta
				}
				if row1 < 0 || row1 > xlsxMaxRowIdx || row2 < 0 || row2 > xlsxMaxRowIdx {
					return xlsxErrRef, next2, true
				}
				var sb strings.Builder
				if abs1 {
					sb.WriteByte('$')
				}
				sb.WriteString(strconv.Itoa(row1 + 1))
				sb.WriteByte(':')
				if abs2 {
					sb.WriteByte('$')
				}
				sb.WriteString(strconv.Itoa(row2 + 1))
				return sb.String(), next2, true
			}
		}
	}
	return "", pos, false
}

// xlsxParseSingleA1At 从字符串位置pos解析形如[$]Col[$]Row的单单元格引用
// 入参: s 公式字符串, pos 起始字节偏移
// 返回: [4]int 解析结果数组（行、列、绝对行标志、绝对列标志）, int 消费结束字节偏移, bool 是否解析成功
func xlsxParseSingleA1At(s string, pos int) ([4]int, int, bool) {
	n := len(s)
	i := pos
	absCol := 0
	if i < n && s[i] == '$' {
		absCol = 1
		i++
	}
	colStart := i
	for i < n && ((s[i] >= 'A' && s[i] <= 'Z') || (s[i] >= 'a' && s[i] <= 'z')) {
		i++
	}
	if i == colStart || i-colStart > 3 {
		return [4]int{}, pos, false
	}
	colIdx, ok := xlsxColNameToIndex(s[colStart:i])
	if !ok || colIdx > xlsxMaxColIdx {
		return [4]int{}, pos, false
	}
	absRow := 0
	if i < n && s[i] == '$' {
		absRow = 1
		i++
	}
	rowStart := i
	for i < n && s[i] >= '0' && s[i] <= '9' {
		i++
	}
	if i == rowStart || i-rowStart > 7 {
		return [4]int{}, pos, false
	}
	rowNum, err := strconv.Atoi(s[rowStart:i])
	if err != nil || rowNum < 1 || rowNum > xlsxMaxRowIdx+1 {
		return [4]int{}, pos, false
	}
	return [4]int{rowNum - 1, colIdx, absRow, absCol}, i, true
}

// xlsxFormatShiftedA1 对解析后的单个A1坐标施加行列增量并重新格式化
// 入参: ref 解析后的A1坐标与锁定标志数组, rowDelta 行偏移增量, colDelta 列偏移增量
// 返回: string 偏移并格式化后的A1引用或#REF!
func xlsxFormatShiftedA1(ref [4]int, rowDelta, colDelta int) string {
	r, c, absR, absC := ref[0], ref[1], ref[2], ref[3]
	if absR == 0 {
		r += rowDelta
	}
	if absC == 0 {
		c += colDelta
	}
	if r < 0 || r > xlsxMaxRowIdx || c < 0 || c > xlsxMaxColIdx {
		return xlsxErrRef
	}
	var sb strings.Builder
	if absC != 0 {
		sb.WriteByte('$')
	}
	sb.WriteString(xlsxColIndexToName(c))
	if absR != 0 {
		sb.WriteByte('$')
	}
	sb.WriteString(strconv.Itoa(r + 1))
	return sb.String()
}

// xlsxParseColOnlyAt 从位置pos解析可选$前缀的纯列名
// 入参: s 公式字符串, pos 起始字节偏移
// 返回: int 零基列号, bool 是否绝对锁定列, int 消费结束字节偏移, bool 是否解析成功
func xlsxParseColOnlyAt(s string, pos int) (int, bool, int, bool) {
	n := len(s)
	i := pos
	abs := false
	if i < n && s[i] == '$' {
		abs = true
		i++
	}
	start := i
	for i < n && ((s[i] >= 'A' && s[i] <= 'Z') || (s[i] >= 'a' && s[i] <= 'z')) {
		i++
	}
	if i == start || i-start > 3 {
		return 0, false, pos, false
	}
	colIdx, ok := xlsxColNameToIndex(s[start:i])
	if !ok || colIdx > xlsxMaxColIdx {
		return 0, false, pos, false
	}
	return colIdx, abs, i, true
}

// xlsxParseRowOnlyAt 从位置pos解析可选$前缀的纯行号
// 入参: s 公式字符串, pos 起始字节偏移
// 返回: int 零基行号, bool 是否绝对锁定行, int 消费结束字节偏移, bool 是否解析成功
func xlsxParseRowOnlyAt(s string, pos int) (int, bool, int, bool) {
	n := len(s)
	i := pos
	abs := false
	if i < n && s[i] == '$' {
		abs = true
		i++
	}
	start := i
	for i < n && s[i] >= '0' && s[i] <= '9' {
		i++
	}
	if i == start || i-start > 7 {
		return 0, false, pos, false
	}
	rowNum, err := strconv.Atoi(s[start:i])
	if err != nil || rowNum < 1 || rowNum > xlsxMaxRowIdx+1 {
		return 0, false, pos, false
	}
	return rowNum - 1, abs, i, true
}

// xlsxAdjustFormulaForInsertDelete 在本表指定行列位置插入或删除行列时同步平移公式内的单元格与区域引用
// 入参: formula 原始公式表达式, isRow 是否按行轴变更, at 增删起始0基位置, delta 偏移量（正增负删）
// 返回: string 调整引用后的公式表达式
func xlsxAdjustFormulaForInsertDelete(formula string, isRow bool, at, delta int) string {
	if formula == "" || delta == 0 || at < 0 {
		return formula
	}
	var out strings.Builder
	out.Grow(len(formula) + 16)
	n := len(formula)
	i := 0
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
			out.WriteString(formula[start:i])
			continue
		}
		if c == '$' || (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') {
			prevOK := i == 0
			if !prevOK {
				pc := formula[i-1]
				prevOK = !((pc >= 'A' && pc <= 'Z') || (pc >= 'a' && pc <= 'z') || (pc >= '0' && pc <= '9') || pc == '_' || pc == '.' || pc == '!')
			}
			if prevOK {
				if shifted, nextPos, ok := xlsxTryAdjustRefForInsertDelete(formula, i, isRow, at, delta); ok {
					out.WriteString(shifted)
					i = nextPos
					continue
				}
			}
		}
		out.WriteByte(c)
		i++
	}
	return out.String()
}

// xlsxAdjustAxisRangeForInsertDelete 按行列插入或删除规则调整一维零基闭区间[a,b]并返回是否整体失效
// 入参: a 区间起点0基索引, b 区间终点0基索引, at 增删起始0基位置, delta 偏移量（正增负删）, maxIdx 该轴允许的最大索引
// 返回: int 调整后起点索引, int 调整后终点索引, bool 区间是否仍有效
func xlsxAdjustAxisRangeForInsertDelete(a, b int, at, delta, maxIdx int) (int, int, bool) {
	swapped := false
	if a > b {
		a, b = b, a
		swapped = true
	}
	if delta > 0 {
		if a >= at {
			a += delta
		}
		if b >= at {
			b += delta
		}
	} else {
		delCount := -delta
		delEnd := at + delCount - 1
		if a >= at && b <= delEnd {
			return 0, 0, false
		}
		if a > delEnd {
			a -= delCount
		} else if a >= at {
			a = at
		}
		if b > delEnd {
			b -= delCount
		} else if b >= at {
			b = at - 1
		}
	}
	if a < 0 || b < 0 || a > maxIdx || b > maxIdx || a > b {
		return 0, 0, false
	}
	if swapped {
		return b, a, true
	}
	return a, b, true
}

// xlsxFormatA1Coord 按绝对锁定标志格式化零基行列坐标为Excel单元格引用字符串
// 入参: r 零基行号, c 零基列号, absR 行绝对锁定标志, absC 列绝对锁定标志
// 返回: string 格式化后的A1单元格引用
func xlsxFormatA1Coord(r, c, absR, absC int) string {
	var sb strings.Builder
	if absC != 0 {
		sb.WriteByte('$')
	}
	sb.WriteString(xlsxColIndexToName(c))
	if absR != 0 {
		sb.WriteByte('$')
	}
	sb.WriteString(strconv.Itoa(r + 1))
	return sb.String()
}

// xlsxTryAdjustRefForInsertDelete 尝试解析并调整单个单元格、区域、整列或整行引用以适应行列增删
// 入参: s 公式字符串, pos 起始字节偏移, isRow 是否按行轴变更, at 增删起始0基位置, delta 偏移量（正增负删）
// 返回: string 调整后的引用文本或#REF!, int 消费结束字节偏移, bool 是否命中引用令牌
func xlsxTryAdjustRefForInsertDelete(s string, pos int, isRow bool, at, delta int) (string, int, bool) {
	n := len(s)
	if aRef, next1, ok1 := xlsxParseSingleA1At(s, pos); ok1 {
		if next1 < n && (s[next1] == '(' || s[next1] == '!' || s[next1] == '_' || s[next1] == '.') {
			return "", pos, false
		}
		if next1 < n && ((s[next1] >= 'A' && s[next1] <= 'Z') || (s[next1] >= 'a' && s[next1] <= 'z') || (s[next1] >= '0' && s[next1] <= '9')) {
			return "", pos, false
		}
		if next1 < n && s[next1] == ':' {
			if bRef, next2, ok2 := xlsxParseSingleA1At(s, next1+1); ok2 {
				if next2 >= n || !((s[next2] >= 'A' && s[next2] <= 'Z') || (s[next2] >= 'a' && s[next2] <= 'z') || (s[next2] >= '0' && s[next2] <= '9') || s[next2] == '_' || s[next2] == '(') {
					r0, c0 := aRef[0], aRef[1]
					r1, c1 := bRef[0], bRef[1]
					var valid bool
					if isRow {
						r0, r1, valid = xlsxAdjustAxisRangeForInsertDelete(r0, r1, at, delta, xlsxMaxRowIdx)
					} else {
						c0, c1, valid = xlsxAdjustAxisRangeForInsertDelete(c0, c1, at, delta, xlsxMaxColIdx)
					}
					if !valid {
						return xlsxErrRef, next2, true
					}
					return xlsxFormatA1Coord(r0, c0, aRef[2], aRef[3]) + ":" + xlsxFormatA1Coord(r1, c1, bRef[2], bRef[3]), next2, true
				}
			}
		}
		r0, c0 := aRef[0], aRef[1]
		var valid bool
		if isRow {
			r0, _, valid = xlsxAdjustAxisRangeForInsertDelete(r0, r0, at, delta, xlsxMaxRowIdx)
		} else {
			c0, _, valid = xlsxAdjustAxisRangeForInsertDelete(c0, c0, at, delta, xlsxMaxColIdx)
		}
		if !valid {
			return xlsxErrRef, next1, true
		}
		return xlsxFormatA1Coord(r0, c0, aRef[2], aRef[3]), next1, true
	}
	if !isRow {
		if col1, abs1, next1, ok1 := xlsxParseColOnlyAt(s, pos); ok1 && next1 < n && s[next1] == ':' {
			if col2, abs2, next2, ok2 := xlsxParseColOnlyAt(s, next1+1); ok2 {
				if next2 >= n || !((s[next2] >= 'A' && s[next2] <= 'Z') || (s[next2] >= 'a' && s[next2] <= 'z') || (s[next2] >= '0' && s[next2] <= '9') || s[next2] == '_' || s[next2] == '(') {
					nc1, nc2, valid := xlsxAdjustAxisRangeForInsertDelete(col1, col2, at, delta, xlsxMaxColIdx)
					if !valid {
						return xlsxErrRef, next2, true
					}
					var sb strings.Builder
					if abs1 {
						sb.WriteByte('$')
					}
					sb.WriteString(xlsxColIndexToName(nc1))
					sb.WriteByte(':')
					if abs2 {
						sb.WriteByte('$')
					}
					sb.WriteString(xlsxColIndexToName(nc2))
					return sb.String(), next2, true
				}
			}
		}
	} else {
		if row1, abs1, next1, ok1 := xlsxParseRowOnlyAt(s, pos); ok1 && next1 < n && s[next1] == ':' {
			if row2, abs2, next2, ok2 := xlsxParseRowOnlyAt(s, next1+1); ok2 {
				if next2 >= n || !((s[next2] >= 'A' && s[next2] <= 'Z') || (s[next2] >= 'a' && s[next2] <= 'z') || (s[next2] >= '0' && s[next2] <= '9') || s[next2] == '_' || s[next2] == '.') {
					nr1, nr2, valid := xlsxAdjustAxisRangeForInsertDelete(row1, row2, at, delta, xlsxMaxRowIdx)
					if !valid {
						return xlsxErrRef, next2, true
					}
					var sb strings.Builder
					if abs1 {
						sb.WriteByte('$')
					}
					sb.WriteString(strconv.Itoa(nr1 + 1))
					sb.WriteByte(':')
					if abs2 {
						sb.WriteByte('$')
					}
					sb.WriteString(strconv.Itoa(nr2 + 1))
					return sb.String(), next2, true
				}
			}
		}
	}
	return "", pos, false
}

// xlsxTokenizeFormula 将Excel公式文本切分为词法令牌切片（支持@、#、空格交集、3D跨表与外部链接引用）
// 入参: src 原始公式文本
// 返回: []xlsxToken 词法令牌切片
func xlsxTokenizeFormula(src string) []xlsxToken {
	s := strings.TrimSpace(src)
	if strings.HasPrefix(s, "=") {
		s = strings.TrimSpace(s[1:])
	}
	if strings.HasPrefix(s, "{=") && strings.HasSuffix(s, "}") {
		s = strings.TrimSpace(s[2 : len(s)-1])
	}
	var out []xlsxToken
	n := len(s)
	i := 0
	hadSpace := false
	emit := func(tok xlsxToken) {
		tok.spaceBefore = hadSpace
		hadSpace = false
		out = append(out, tok)
	}
	for i < n {
		c := s[i]
		if c == ' ' || c == '\t' || c == '\r' || c == '\n' {
			hadSpace = true
			i++
			continue
		}
		if c == '"' {
			i++
			var sb strings.Builder
			for i < n {
				if s[i] == '"' {
					if i+1 < n && s[i+1] == '"' {
						sb.WriteByte('"')
						i += 2
						continue
					}
					i++
					break
				}
				sb.WriteByte(s[i])
				i++
			}
			emit(xlsxToken{kind: xlsxTokStr, text: sb.String()})
			continue
		}
		if c == '@' {
			emit(xlsxToken{kind: xlsxTokAt, text: "@"})
			i++
			continue
		}
		if c == '#' {
			if len(out) > 0 && !hadSpace {
				pk := out[len(out)-1].kind
				if pk == xlsxTokRef || pk == xlsxTokIdent || pk == xlsxTokRParen {
					emit(xlsxToken{kind: xlsxTokHash, text: "#"})
					i++
					continue
				}
			}
			start := i
			i++
			for i < n && (s[i] == '/' || s[i] == '!' || s[i] == '?' || (s[i] >= 'A' && s[i] <= 'Z') || (s[i] >= 'a' && s[i] <= 'z') || (s[i] >= '0' && s[i] <= '9')) {
				ch := s[i]
				i++
				if ch == '!' || ch == '?' {
					break
				}
			}
			errTxt := strings.ToUpper(s[start:i])
			emit(xlsxToken{kind: xlsxTokErr, text: errTxt})
			continue
		}
		if c == '[' {
			start := i
			j := i + 1
			for j < n && s[j] != ']' {
				j++
			}
			if j < n && s[j] == ']' {
				j++
				for j < n && s[j] != '!' && s[j] != ' ' && s[j] != ',' && s[j] != ')' && s[j] != '+' && s[j] != '-' && s[j] != '*' && s[j] != '/' {
					j++
				}
				if j < n && s[j] == '!' {
					shSpec := s[start:j]
					j++
					refStart := j
					for j < n && xlsxIsRefChar(s[j]) {
						j++
					}
					if j > refStart {
						emit(xlsxToken{kind: xlsxTokRef, sheet: shSpec, text: s[refStart:j]})
						i = j
						continue
					}
				}
			}
			i++
			continue
		}
		if c == '\'' {
			start := i
			i++
			for i < n {
				if s[i] == '\'' {
					if i+1 < n && s[i+1] == '\'' {
						i += 2
						continue
					}
					i++
					break
				}
				i++
			}
			sheetName := xlsxUnquoteSheetName(s[start:i])
			if i < n && s[i] == '!' {
				i++
				refStart := i
				for i < n && xlsxIsRefChar(s[i]) {
					i++
				}
				refText := s[refStart:i]
				if refText != "" {
					emit(xlsxToken{kind: xlsxTokRef, sheet: sheetName, text: refText})
					continue
				}
			}
			emit(xlsxToken{kind: xlsxTokIdent, text: sheetName})
			continue
		}
		if (c >= '0' && c <= '9') || (c == '.' && i+1 < n && s[i+1] >= '0' && s[i+1] <= '9') {
			start := i
			if c >= '0' && c <= '9' {
				j := i
				for j < n && s[j] >= '0' && s[j] <= '9' {
					j++
				}
				if j < n && s[j] == ':' {
					k := j + 1
					if k < n && s[k] == '$' {
						k++
					}
					r2Start := k
					for k < n && s[k] >= '0' && s[k] <= '9' {
						k++
					}
					if k > r2Start && (k >= n || (s[k] != '.' && s[k] != 'e' && s[k] != 'E')) {
						emit(xlsxToken{kind: xlsxTokRef, text: s[start:k]})
						i = k
						continue
					}
				}
			}
			hasDot := false
			for i < n && ((s[i] >= '0' && s[i] <= '9') || (s[i] == '.' && !hasDot)) {
				if s[i] == '.' {
					hasDot = true
				}
				i++
			}
			if i < n && (s[i] == 'e' || s[i] == 'E') {
				ePos := i
				i++
				if i < n && (s[i] == '+' || s[i] == '-') {
					i++
				}
				expDigits := i
				for i < n && s[i] >= '0' && s[i] <= '9' {
					i++
				}
				if i == expDigits {
					i = ePos
				}
			}
			rawNum := s[start:i]
			fv, _ := strconv.ParseFloat(rawNum, 64)
			emit(xlsxToken{kind: xlsxTokNum, text: rawNum, num: fv})
			continue
		}
		if c == '(' {
			emit(xlsxToken{kind: xlsxTokLParen, text: "("})
			i++
			continue
		}
		if c == ')' {
			emit(xlsxToken{kind: xlsxTokRParen, text: ")"})
			i++
			continue
		}
		if c == '{' {
			emit(xlsxToken{kind: xlsxTokLBrace, text: "{"})
			i++
			continue
		}
		if c == '}' {
			emit(xlsxToken{kind: xlsxTokRBrace, text: "}"})
			i++
			continue
		}
		if c == ',' {
			emit(xlsxToken{kind: xlsxTokComma, text: ","})
			i++
			continue
		}
		if c == ';' {
			emit(xlsxToken{kind: xlsxTokSemi, text: ";"})
			i++
			continue
		}
		if c == ':' {
			emit(xlsxToken{kind: xlsxTokColon, text: ":"})
			i++
			continue
		}
		if c == '%' {
			emit(xlsxToken{kind: xlsxTokPercent, text: "%"})
			i++
			continue
		}
		if c == '<' || c == '>' {
			if i+1 < n {
				two := s[i : i+2]
				if two == "<=" || two == ">=" || two == "<>" {
					emit(xlsxToken{kind: xlsxTokOp, text: two})
					i += 2
					continue
				}
			}
			emit(xlsxToken{kind: xlsxTokOp, text: s[i : i+1]})
			i++
			continue
		}
		if c == '=' || c == '+' || c == '-' || c == '*' || c == '/' || c == '^' || c == '&' {
			emit(xlsxToken{kind: xlsxTokOp, text: s[i : i+1]})
			i++
			continue
		}
		if c == '$' || c == '_' || c == '\\' || (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || c >= 0x80 {
			start := i
			for i < n {
				ch := s[i]
				if ch == '$' || ch == '_' || ch == '.' || ch == '\\' || (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch >= 0x80 {
					i++
					continue
				}
				break
			}
			word := s[start:i]
			if i < n && s[i] == ':' {
				j := i + 1
				w2Start := j
				for j < n {
					ch := s[j]
					if ch == '_' || ch == '.' || (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch >= 0x80 {
						j++
						continue
					}
					break
				}
				if j > w2Start && j < n && s[j] == '!' {
					sh3D := word + ":" + s[w2Start:j]
					j++
					refStart := j
					for j < n && xlsxIsRefChar(s[j]) {
						j++
					}
					emit(xlsxToken{kind: xlsxTokRef, sheet: sh3D, text: s[refStart:j]})
					i = j
					continue
				}
			}
			if i < n && s[i] == '!' {
				i++
				refStart := i
				for i < n && xlsxIsRefChar(s[i]) {
					i++
				}
				refText := s[refStart:i]
				emit(xlsxToken{kind: xlsxTokRef, sheet: word, text: refText})
				continue
			}
			if i < n && s[i] == '[' {
				bDepth := 0
				for i < n {
					if s[i] == '[' {
						bDepth++
					} else if s[i] == ']' {
						bDepth--
						if bDepth == 0 {
							i++
							break
						}
					}
					i++
				}
				emit(xlsxToken{kind: xlsxTokIdent, text: s[start:i]})
				continue
			}
			up := strings.ToUpper(word)
			if (up == "TRUE" || up == "FALSE") && (i >= n || s[i] != '(') {
				emit(xlsxToken{kind: xlsxTokBool, text: up, bval: up == "TRUE"})
				continue
			}
			if strings.HasPrefix(word, "$") && i < n && s[i] == ':' {
				k := i + 1
				for k < n && xlsxIsRefChar(s[k]) {
					k++
				}
				emit(xlsxToken{kind: xlsxTokRef, text: s[start:k]})
				i = k
				continue
			}
			if i >= n || s[i] != '(' {
				if _, endPos, ok := xlsxParseSingleA1At(word, 0); ok && endPos == len(word) {
					emit(xlsxToken{kind: xlsxTokRef, text: word})
					continue
				}
			}
			emit(xlsxToken{kind: xlsxTokIdent, text: word})
			continue
		}
		i++
	}
	out = append(out, xlsxToken{kind: xlsxTokEOF})
	return out
}

// xlsxIsRefChar 判断字节是否属于单元格或行列区域引用字符集合
// 入参: c 待检测ASCII字节
// 返回: bool 是否为引用字符
func xlsxIsRefChar(c byte) bool {
	return c == '$' || c == ':' || (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9')
}

// xlsxParseFormulaAST 将公式字符串解析为抽象语法树
// 入参: formula 原始公式字符串
// 返回: *xlsxExpr 公式抽象语法树根节点
func xlsxParseFormulaAST(formula string) *xlsxExpr {
	p := &xlsxFormulaParser{tokens: xlsxTokenizeFormula(formula)}
	if p.peek().kind == xlsxTokEOF {
		return &xlsxExpr{kind: xlsxExprLit, lit: xlsxFormulaValue{kind: xlsxValEmpty}}
	}
	return p.parseCompare()
}

// xlsxNewFormulaEvalWithLinks 构造含外部工作簿缓存链接的公式求值器
// 入参: sheets 工作表指针切片, definedNames 命名常量与命名区域切片, externalLinks 外部工作簿缓存链接切片, date1904 是否启用1904日期历法
// 返回: *xlsxFormulaEval 公式求值器实例
func xlsxNewFormulaEvalWithLinks(sheets []*Sheet, definedNames []DefinedName, externalLinks []WorkbookExternalLink, date1904 bool) *xlsxFormulaEval {
	idx := make(map[string]int, len(sheets))
	for i, s := range sheets {
		if s != nil {
			idx[strings.ToLower(s.Name)] = i
		}
	}
	return &xlsxFormulaEval{
		sheets:        sheets,
		sheetIndex:    idx,
		definedNames:  definedNames,
		externalLinks: externalLinks,
		date1904:      date1904,
		cache:         make(map[xlsxCellCoord]xlsxFormulaValue),
		rawCache:      make(map[xlsxCellCoord]xlsxFormulaValue),
		spillRanges:   make(map[xlsxCellCoord]xlsxCellRange),
		visiting:      make(map[xlsxCellCoord]bool),
		astCache:      make(map[string]*xlsxExpr),
		regexCache:    make(map[string]*regexp.Regexp),
	}
}

// xlsxEvalWorkbookMissingWithLinks 支持外部链接、动态数组自动溢出与#SPILL!检测的工作簿公式求值入口
// 入参: sheets 工作表指针切片, definedNames 命名常量与命名区域切片, externalLinks 外部工作簿缓存链接切片, date1904 是否启用1904日期历法, forceAll 是否强制重算已有缓存值的公式
func xlsxEvalWorkbookMissingWithLinks(sheets []*Sheet, definedNames []DefinedName, externalLinks []WorkbookExternalLink, date1904 bool, forceAll bool) {
	_ = xlsxEvalWorkbookContext(context.Background(), sheets, definedNames, externalLinks, date1904, forceAll)
}

// xlsxEvalWorkbookContext 在支持Context取消的前提下执行全工作簿公式求值与动态数组溢出写入
// 入参: ctx 取消Context，nil不检查取消, sheets 工作表指针切片, definedNames 命名常量与命名区域切片, externalLinks 外部工作簿缓存链接切片, date1904 是否启用1904日期历法, forceAll 是否强制重算已有缓存值的公式
// 返回: error Context取消错误
func xlsxEvalWorkbookContext(ctx context.Context, sheets []*Sheet, definedNames []DefinedName, externalLinks []WorkbookExternalLink, date1904 bool, forceAll bool) error {
	hasAny := false
	for _, s := range sheets {
		if s == nil {
			continue
		}
		for _, cols := range s.Rows {
			for _, cell := range cols {
				if cell.Formula != "" && (forceAll || (!cell.hasCachedValue && cell.Raw == "" && cell.Text == "")) {
					hasAny = true
					break
				}
			}
			if hasAny {
				break
			}
		}
		if hasAny {
			break
		}
	}
	if !hasAny {
		return nil
	}
	if forceAll {
		for _, s := range sheets {
			if s == nil {
				continue
			}
			for r, cols := range s.Rows {
				for c, cell := range cols {
					if !cell.DynamicArray || cell.SpillRef == "" {
						continue
					}
					if rng, ok := xlsxParseRangeRef(cell.SpillRef); ok {
						for sr := rng.StartRow; sr <= rng.EndRow; sr++ {
							rm := s.Rows[sr]
							if rm == nil {
								continue
							}
							for sc := rng.StartCol; sc <= rng.EndCol; sc++ {
								if sr == r && sc == c {
									continue
								}
								if ex, ok2 := rm[sc]; ok2 && ex.Formula == "" {
									ex.IsSpill = true
									rm[sc] = ex
								}
							}
						}
					}
				}
			}
			for r, cols := range s.Rows {
				for c, cell := range cols {
					if cell.IsSpill && cell.Formula == "" {
						if cell.Style == nil && cell.LinkURI == "" && cell.LinkLocation == "" {
							delete(cols, c)
						} else {
							cols[c] = Cell{
								Type:             CellEmpty,
								FormulaSharedIdx: -1,
								Style:            cell.Style,
								LinkURI:          cell.LinkURI,
								LinkLocation:     cell.LinkLocation,
								LinkTooltip:      cell.LinkTooltip,
							}
						}
					}
				}
				if len(cols) == 0 {
					delete(s.Rows, r)
				}
			}
		}
	}
	ev := xlsxNewFormulaEvalWithLinks(sheets, definedNames, externalLinks, date1904)
	ev.preferCached = !forceAll
	for si, s := range sheets {
		if s == nil {
			continue
		}
		rowKeys := make([]int, 0, len(s.Rows))
		for r := range s.Rows {
			rowKeys = append(rowKeys, r)
		}
		sort.Ints(rowKeys)
		for _, r := range rowKeys {
			if ctx != nil {
				if err := ctx.Err(); err != nil {
					return err
				}
			}
			cols := s.Rows[r]
			colKeys := make([]int, 0, len(cols))
			for c := range cols {
				colKeys = append(colKeys, c)
			}
			sort.Ints(colKeys)
			for _, c := range colKeys {
				cell, ok := s.Rows[r][c]
				if !ok || cell.Formula == "" {
					continue
				}
				if !forceAll && (cell.hasCachedValue || cell.Raw != "" || cell.Text != "") {
					continue
				}
				val := ev.evalCellRaw(si, r, c)
				isLegacyCSE := strings.EqualFold(cell.FormulaType, "array") && cell.FormulaRef != "" && !cell.DynamicArray
				if isLegacyCSE {
					xlsxApplyLegacyCSEArray(ev, s, si, r, c, cell.FormulaRef, val, date1904)
					continue
				}
				if val.kind == xlsxValArray && (val.rows > 1 || val.cols > 1) {
					xlsxApplyDynamicSpill(ev, s, si, r, c, val, date1904)
					continue
				}
				sc := ev.derefScalar(val)
				cell.SpillRef = ""
				xlsxWriteFormulaResultToCell(&cell, sc, date1904)
				s.Rows[r][c] = cell
			}
		}
	}
	return nil
}

// xlsxApplyLegacyCSEArray 将传统CSE固定区域数组公式结果写入FormulaRef指定矩形而不触发动态溢出或#SPILL!
// 入参: ev 公式求值器, s 目标工作表, si 工作表0基索引, r 主格0基行号, c 主格0基列号, refStr 固定数组区域引用, val 公式求值结果, date1904 是否启用1904日期历法
func xlsxApplyLegacyCSEArray(ev *xlsxFormulaEval, s *Sheet, si, r, c int, refStr string, val xlsxFormulaValue, date1904 bool) {
	rng, ok := xlsxParseRangeRef(refStr)
	if !ok {
		cell := s.Cell(r, c)
		xlsxWriteFormulaResultToCell(&cell, ev.derefScalar(val), date1904)
		s.SetCell(r, c, cell)
		return
	}
	mat, ec := ev.expandToMatrix(val)
	if ec != "" {
		mat = [][]xlsxFormulaValue{{xlsxFormulaErrVal(ec)}}
	}
	mR, mC := len(mat), 0
	if mR > 0 {
		mC = len(mat[0])
	}
	for rr := rng.StartRow; rr <= rng.EndRow; rr++ {
		for cc := rng.StartCol; cc <= rng.EndCol; cc++ {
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
			ex := s.Cell(rr, cc)
			xlsxWriteFormulaResultToCell(&ex, item, date1904)
			s.SetCell(rr, cc, ex)
			ev.cache[xlsxCellCoord{sheet: si, row: rr, col: cc}] = item
		}
	}
}

// xlsxApplyDynamicSpill 将动态数组公式结果写入主格并自动向邻格溢出（受阻时写入#SPILL!）
// 入参: ev 公式求值器, s 目标工作表, si 工作表0基索引, r 主格0基行号, c 主格0基列号, arr 动态数组求值结果, date1904 是否启用1904日期历法
func xlsxApplyDynamicSpill(ev *xlsxFormulaEval, s *Sheet, si, r, c int, arr xlsxFormulaValue, date1904 bool) {
	if arr.rows <= 0 || arr.cols <= 0 || r+arr.rows-1 > xlsxMaxRowIdx || c+arr.cols-1 > xlsxMaxColIdx {
		cell := s.Cell(r, c)
		cell.DynamicArray = true
		cell.SpillRef = ""
		xlsxWriteFormulaResultToCell(&cell, xlsxFormulaErrVal(xlsxErrSpill), date1904)
		s.SetCell(r, c, cell)
		return
	}
	blocked := false
	for dr := 0; dr < arr.rows && !blocked; dr++ {
		for dc := 0; dc < arr.cols; dc++ {
			if dr == 0 && dc == 0 {
				continue
			}
			ex := s.Cell(r+dr, c+dc)
			if !ex.IsSpill && (ex.Formula != "" || ex.Type != CellEmpty || ex.Raw != "" || ex.Text != "") {
				blocked = true
				break
			}
		}
	}
	anchor := s.Cell(r, c)
	anchor.DynamicArray = true
	if blocked {
		anchor.SpillRef = ""
		xlsxWriteFormulaResultToCell(&anchor, xlsxFormulaErrVal(xlsxErrSpill), date1904)
		s.SetCell(r, c, anchor)
		ev.cache[xlsxCellCoord{sheet: si, row: r, col: c}] = xlsxFormulaErrVal(xlsxErrSpill)
		return
	}
	spillRng := xlsxCellRange{sheet: si, startRow: r, startCol: c, endRow: r + arr.rows - 1, endCol: c + arr.cols - 1}
	spillRef := xlsxFormatRangeRef(CellRange{StartRow: spillRng.startRow, StartCol: spillRng.startCol, EndRow: spillRng.endRow, EndCol: spillRng.endCol})
	anchor.FormulaType = "array"
	anchor.FormulaRef = spillRef
	anchor.SpillRef = spillRef
	ev.spillRanges[xlsxCellCoord{sheet: si, row: r, col: c}] = spillRng
	firstVal := xlsxFormulaValue{kind: xlsxValEmpty}
	if len(arr.items) > 0 {
		firstVal = ev.derefScalar(arr.items[0])
	}
	xlsxWriteFormulaResultToCell(&anchor, firstVal, date1904)
	s.SetCell(r, c, anchor)
	ev.cache[xlsxCellCoord{sheet: si, row: r, col: c}] = firstVal
	for dr := 0; dr < arr.rows; dr++ {
		for dc := 0; dc < arr.cols; dc++ {
			if dr == 0 && dc == 0 {
				continue
			}
			idx := dr*arr.cols + dc
			iv := xlsxFormulaValue{kind: xlsxValEmpty}
			if idx < len(arr.items) {
				iv = ev.derefScalar(arr.items[idx])
			}
			ex := s.Cell(r+dr, c+dc)
			scCell := Cell{
				FormulaSharedIdx: -1,
				IsSpill:          true,
				Style:            ex.Style,
				LinkURI:          ex.LinkURI,
				LinkLocation:     ex.LinkLocation,
				LinkTooltip:      ex.LinkTooltip,
			}
			xlsxWriteFormulaResultToCell(&scCell, iv, date1904)
			s.SetCell(r+dr, c+dc, scCell)
			ev.cache[xlsxCellCoord{sheet: si, row: r + dr, col: c + dc}] = iv
		}
	}
}

// xlsxWriteFormulaResultToCell 将公式求值标量结果规范写入单元格Type、Raw、Text与条件色
// 入参: cell 目标单元格指针, val 标量公式求值结果, date1904 是否启用1904日期历法
func xlsxWriteFormulaResultToCell(cell *Cell, val xlsxFormulaValue, date1904 bool) {
	numFmt := ""
	if cell.Style != nil {
		numFmt = cell.Style.NumFmt
	}
	cell.hasCachedValue = true
	switch val.kind {
	case xlsxValNum:
		cell.Raw = strconv.FormatFloat(val.num, 'g', 15, 64)
		if xlsxIsDateFormat(0, numFmt) {
			cell.Type = CellDate
		} else {
			cell.Type = CellNumber
		}
		fv := xlsxFormatNumberFull(val.num, 0, numFmt, date1904, nil)
		cell.Text = fv.text
		cell.NumColor = fv.color
	case xlsxValStr:
		cell.Type = CellString
		cell.Raw = val.str
		if numFmt != "" {
			fv := xlsxFormatTextValue(val.str, numFmt, nil)
			cell.Text = fv.text
			cell.NumColor = fv.color
		} else {
			cell.Text = val.str
		}
	case xlsxValBool:
		cell.Type = CellBool
		if val.bval {
			cell.Raw = "1"
			cell.Text = "TRUE"
		} else {
			cell.Raw = "0"
			cell.Text = "FALSE"
		}
	case xlsxValErr:
		cell.Type = CellError
		cell.Raw = val.str
		cell.Text = val.str
	default:
		cell.Type = CellNumber
		cell.Raw = "0"
		fv := xlsxFormatNumberFull(0, 0, numFmt, date1904, nil)
		cell.Text = fv.text
		cell.NumColor = fv.color
	}
}

// xlsxMakeChartFormulaLookup 构造供ooxgo_chart.go回查真实工作簿单元格数据的回调函数
// 入参: sheets 工作表指针切片, definedNames 命名常量与命名区域切片, date1904 是否启用1904日期历法
// 返回: chartFormulaLookup 图表公式数据回查函数
func xlsxMakeChartFormulaLookup(sheets []*Sheet, definedNames []DefinedName, date1904 bool) chartFormulaLookup {
	ev := xlsxNewFormulaEvalWithLinks(sheets, definedNames, nil, date1904)
	return func(ref string) ([]string, []float64, bool) {
		s := strings.TrimSpace(ref)
		if s == "" {
			return nil, nil, false
		}
		if strings.HasPrefix(s, "(") && strings.HasSuffix(s, ")") {
			s = strings.TrimSpace(s[1 : len(s)-1])
		}
		parts := xlsxSplitFormulaList(s)
		var cats []string
		var vals []float64
		for _, part := range parts {
			rng, ok := ev.resolveRefString(0, part)
			if !ok {
				ast := ev.parseCached(part)
				v := ev.evalExpr(ast, 0, 0, 0)
				if v.kind == xlsxValRef {
					rng = v.ref
					ok = true
				} else if v.kind == xlsxValArray {
					for _, item := range v.items {
						sc := ev.derefScalar(item)
						cats = append(cats, xlsxValToString(sc))
						if n, nok := xlsxValToNumberStrict(sc); nok {
							vals = append(vals, n)
						} else {
							vals = append(vals, math.NaN())
						}
					}
					continue
				} else if v.kind != xlsxValEmpty && v.kind != xlsxValErr {
					cats = append(cats, xlsxValToString(v))
					if n, nok := xlsxValToNumberStrict(v); nok {
						vals = append(vals, n)
					} else {
						vals = append(vals, math.NaN())
					}
					continue
				}
			}
			if !ok || rng.sheet < 0 || rng.sheet >= len(ev.sheets) || ev.sheets[rng.sheet] == nil {
				continue
			}
			sh := ev.sheets[rng.sheet]
			r0, c0, r1, c1 := ev.clampRange(sh, rng)
			for r := r0; r <= r1; r++ {
				for c := c0; c <= c1; c++ {
					cell := sh.Cell(r, c)
					txt := cell.Text
					var num float64
					hasNum := false
					if cell.Formula != "" && cell.Raw == "" && cell.Text == "" {
						cv := ev.derefScalar(ev.evalCell(rng.sheet, r, c))
						txt = xlsxValToString(cv)
						num, hasNum = xlsxValToNumberStrict(cv)
					} else {
						switch cell.Type {
						case CellNumber, CellDate:
							if fv, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil {
								num = fv
								hasNum = true
							}
						case CellBool:
							if parseXMLBoolAttr(strings.TrimSpace(cell.Raw)) {
								num = 1
								hasNum = true
							} else {
								num = 0
								hasNum = true
							}
						}
					}
					cats = append(cats, txt)
					if hasNum {
						vals = append(vals, num)
					} else {
						vals = append(vals, math.NaN())
					}
				}
			}
		}
		if len(cats) == 0 && len(vals) == 0 {
			return nil, nil, false
		}
		return cats, vals, true
	}
}

// xlsxValToString 将标量公式值转换为文本表示
// 入参: v 标量公式值
// 返回: string 转换后的文本字符串
func xlsxValToString(v xlsxFormulaValue) string {
	switch v.kind {
	case xlsxValStr:
		return v.str
	case xlsxValNum:
		return xlsxFormatGeneralNumber(v.num)
	case xlsxValBool:
		if v.bval {
			return "TRUE"
		}
		return "FALSE"
	case xlsxValErr:
		return v.str
	default:
		return ""
	}
}

// xlsxValToNumber 将标量公式值按Excel算术规则强制转换为浮点数
// 入参: v 标量公式值
// 返回: float64 转换后的浮点数值, string 失败时的Excel错误码
func xlsxValToNumber(v xlsxFormulaValue) (float64, string) {
	switch v.kind {
	case xlsxValEmpty:
		return 0, ""
	case xlsxValNum:
		return v.num, ""
	case xlsxValBool:
		if v.bval {
			return 1, ""
		}
		return 0, ""
	case xlsxValStr:
		s := strings.TrimSpace(v.str)
		if s == "" {
			return 0, xlsxErrValue
		}
		isPct := false
		if strings.HasSuffix(s, "%") {
			isPct = true
			s = strings.TrimSpace(s[:len(s)-1])
		}
		s = strings.ReplaceAll(s, ",", "")
		if f, err := strconv.ParseFloat(s, 64); err == nil {
			if isPct {
				f /= 100.0
			}
			return f, ""
		}
		return 0, xlsxErrValue
	case xlsxValErr:
		return 0, v.str
	default:
		return 0, xlsxErrValue
	}
}

// xlsxValToNumberStrict 仅提取显式数值或日期序列号而不转换纯文本
// 入参: v 标量公式值
// 返回: float64 提取的浮点数值, bool 是否为显式数值
func xlsxValToNumberStrict(v xlsxFormulaValue) (float64, bool) {
	if v.kind == xlsxValNum {
		return v.num, true
	}
	return 0, false
}

// xlsxValToBool 将标量公式值按Excel条件规则转换为布尔值
// 入参: v 标量公式值
// 返回: bool 转换后的布尔值, string 失败时的Excel错误码
func xlsxValToBool(v xlsxFormulaValue) (bool, string) {
	switch v.kind {
	case xlsxValEmpty:
		return false, ""
	case xlsxValBool:
		return v.bval, ""
	case xlsxValNum:
		return v.num != 0, ""
	case xlsxValStr:
		u := strings.ToUpper(strings.TrimSpace(v.str))
		if u == "TRUE" {
			return true, ""
		}
		if u == "FALSE" {
			return false, ""
		}
		return false, xlsxErrValue
	case xlsxValErr:
		return false, v.str
	default:
		return false, xlsxErrValue
	}
}

// xlsxCompareFloatExcel 对齐IEEE754与Excel15位有效数字执行高精度浮点比较（避免极小数与0误判相等）
// 入参: a 左侧浮点值, b 右侧浮点值
// 返回: int 比较结果（-1小于、0相等、1大于）
func xlsxCompareFloatExcel(a, b float64) int {
	if a == b {
		return 0
	}
	absA, absB := math.Abs(a), math.Abs(b)
	if absA > 0 && absB > 0 {
		maxAbs := math.Max(absA, absB)
		if math.Abs(a-b) <= maxAbs*1e-14 {
			return 0
		}
	}
	if a < b {
		return -1
	}
	return 1
}

// xlsxCompareScalar 按Excel类型排序规则比较两个标量值（数字<文本<布尔）
// 入参: a 左侧标量值, b 右侧标量值
// 返回: int 比较结果（-1小于、0相等、1大于）, string 遇到错误值时的错误码
func xlsxCompareScalar(a, b xlsxFormulaValue) (int, string) {
	if a.kind == xlsxValErr {
		return 0, a.str
	}
	if b.kind == xlsxValErr {
		return 0, b.str
	}
	if a.kind == xlsxValEmpty && b.kind == xlsxValEmpty {
		return 0, ""
	}
	if a.kind == xlsxValEmpty {
		switch b.kind {
		case xlsxValNum:
			a = xlsxFormulaNumVal(0)
		case xlsxValStr:
			a = xlsxFormulaStrVal("")
		case xlsxValBool:
			a = xlsxFormulaBoolVal(false)
		}
	} else if b.kind == xlsxValEmpty {
		switch a.kind {
		case xlsxValNum:
			b = xlsxFormulaNumVal(0)
		case xlsxValStr:
			b = xlsxFormulaStrVal("")
		case xlsxValBool:
			b = xlsxFormulaBoolVal(false)
		}
	}
	if a.kind == b.kind {
		switch a.kind {
		case xlsxValNum:
			return xlsxCompareFloatExcel(a.num, b.num), ""
		case xlsxValStr:
			la, lb := strings.ToLower(a.str), strings.ToLower(b.str)
			if la < lb {
				return -1, ""
			}
			if la > lb {
				return 1, ""
			}
			return 0, ""
		case xlsxValBool:
			if a.bval == b.bval {
				return 0, ""
			}
			if !a.bval {
				return -1, ""
			}
			return 1, ""
		}
	}
	rank := func(k xlsxFormulaValKind) int {
		switch k {
		case xlsxValNum:
			return 1
		case xlsxValStr:
			return 2
		case xlsxValBool:
			return 3
		default:
			return 0
		}
	}
	ra, rb := rank(a.kind), rank(b.kind)
	if ra < rb {
		return -1, ""
	}
	return 1, ""
}

// xlsxWildcardMatch 执行Excel大小写不敏感通配符匹配（支持*、?与~转义）
// 入参: pattern 通配符模式字符串, text 待匹配目标文本
// 返回: bool 是否匹配成功
func xlsxWildcardMatch(pattern, text string) bool {
	p := []rune(strings.ToLower(pattern))
	t := []rune(strings.ToLower(text))
	return xlsxWildcardMatchRunes(p, t, 0, 0)
}

// xlsxWildcardMatchRunes 递归匹配规范化后的通配符与目标文本切片
// 入参: p 模式rune切片, t 文本rune切片, pi 当前模式下标, ti 当前文本下标
// 返回: bool 是否匹配成功
func xlsxWildcardMatchRunes(p, t []rune, pi, ti int) bool {
	for pi < len(p) {
		if p[pi] == '~' && pi+1 < len(p) {
			pi++
			if ti >= len(t) || t[ti] != p[pi] {
				return false
			}
			pi++
			ti++
			continue
		}
		if p[pi] == '*' {
			for pi < len(p) && p[pi] == '*' {
				pi++
			}
			if pi == len(p) {
				return true
			}
			for k := ti; k <= len(t); k++ {
				if xlsxWildcardMatchRunes(p, t, pi, k) {
					return true
				}
			}
			return false
		}
		if p[pi] == '?' {
			if ti >= len(t) {
				return false
			}
			pi++
			ti++
			continue
		}
		if ti >= len(t) || t[ti] != p[pi] {
			return false
		}
		pi++
		ti++
	}
	return ti == len(t)
}

// xlsxMatchCriteria 按Excel SUMIF/COUNTIF/AVERAGEIF/MAXIFS/MINIFS条件表达式判断候选值是否匹配（通配符仅匹配文本）
// 入参: val 候选单元格标量值, crit 条件表达式标量值
// 返回: bool 候选值是否满足条件
func xlsxMatchCriteria(val, crit xlsxFormulaValue) bool {
	if crit.kind == xlsxValEmpty {
		return val.kind == xlsxValEmpty || (val.kind == xlsxValStr && val.str == "")
	}
	if crit.kind == xlsxValNum {
		if val.kind == xlsxValNum {
			return xlsxCompareFloatExcel(val.num, crit.num) == 0
		}
		if val.kind == xlsxValStr {
			if fv, err := strconv.ParseFloat(strings.TrimSpace(val.str), 64); err == nil {
				return xlsxCompareFloatExcel(fv, crit.num) == 0
			}
		}
		return false
	}
	if crit.kind == xlsxValBool {
		return val.kind == xlsxValBool && val.bval == crit.bval
	}
	if crit.kind == xlsxValErr {
		return val.kind == xlsxValErr && strings.EqualFold(val.str, crit.str)
	}
	cs := crit.str
	op := ""
	rest := cs
	switch {
	case strings.HasPrefix(cs, "<>"):
		op, rest = "<>", cs[2:]
	case strings.HasPrefix(cs, ">="):
		op, rest = ">=", cs[2:]
	case strings.HasPrefix(cs, "<="):
		op, rest = "<=", cs[2:]
	case strings.HasPrefix(cs, ">"):
		op, rest = ">", cs[1:]
	case strings.HasPrefix(cs, "<"):
		op, rest = "<", cs[1:]
	case strings.HasPrefix(cs, "="):
		op, rest = "=", cs[1:]
	}
	if op == "" {
		if cs == "" {
			return val.kind == xlsxValEmpty || (val.kind == xlsxValStr && val.str == "")
		}
		if fv, err := strconv.ParseFloat(strings.TrimSpace(cs), 64); err == nil {
			if val.kind == xlsxValNum {
				return xlsxCompareFloatExcel(val.num, fv) == 0
			}
			if val.kind == xlsxValStr {
				if v2, e2 := strconv.ParseFloat(strings.TrimSpace(val.str), 64); e2 == nil {
					return xlsxCompareFloatExcel(v2, fv) == 0
				}
			}
			return false
		}
		if strings.ContainsAny(cs, "*?~") {
			if val.kind != xlsxValStr {
				return false
			}
			return xlsxWildcardMatch(cs, val.str)
		}
		if val.kind == xlsxValStr {
			return strings.EqualFold(val.str, cs)
		}
		if val.kind == xlsxValBool {
			return (strings.EqualFold(cs, "TRUE") && val.bval) || (strings.EqualFold(cs, "FALSE") && !val.bval)
		}
		return false
	}
	if rest == "" {
		isBlank := val.kind == xlsxValEmpty
		if op == "=" {
			return isBlank
		}
		if op == "<>" {
			return !isBlank
		}
		return false
	}
	if rv, err := strconv.ParseFloat(strings.TrimSpace(rest), 64); err == nil {
		if val.kind != xlsxValNum {
			if op == "<>" {
				return true
			}
			return false
		}
		cmp := xlsxCompareFloatExcel(val.num, rv)
		switch op {
		case "=":
			return cmp == 0
		case "<>":
			return cmp != 0
		case ">":
			return cmp > 0
		case ">=":
			return cmp >= 0
		case "<":
			return cmp < 0
		case "<=":
			return cmp <= 0
		}
	}
	if strings.ContainsAny(rest, "*?~") {
		if op == "=" {
			return val.kind == xlsxValStr && xlsxWildcardMatch(rest, val.str)
		}
		if op == "<>" {
			return val.kind != xlsxValStr || !xlsxWildcardMatch(rest, val.str)
		}
	}
	if strings.EqualFold(rest, "TRUE") || strings.EqualFold(rest, "FALSE") {
		tb := strings.EqualFold(rest, "TRUE")
		if val.kind == xlsxValBool {
			if op == "=" {
				return val.bval == tb
			}
			if op == "<>" {
				return val.bval != tb
			}
		} else if op == "<>" {
			return true
		} else if op == "=" {
			return false
		}
	}
	if val.kind != xlsxValStr {
		if op == "<>" {
			return true
		}
		return false
	}
	cmp, errCode := xlsxCompareScalar(val, xlsxFormulaStrVal(rest))
	if errCode != "" {
		return false
	}
	switch op {
	case "=":
		return cmp == 0
	case "<>":
		return cmp != 0
	case ">":
		return cmp > 0
	case ">=":
		return cmp >= 0
	case "<":
		return cmp < 0
	case "<=":
		return cmp <= 0
	}
	return false
}

// xlsxProperCase 按Excel PROPER规则将每个单词首字母大写其余小写
// 入参: s 原始字符串
// 返回: string 首字母大写后的字符串
func xlsxProperCase(s string) string {
	var sb strings.Builder
	sb.Grow(len(s))
	newWord := true
	for _, r := range s {
		if unicode.IsLetter(r) {
			if newWord {
				sb.WriteRune(unicode.ToUpper(r))
				newWord = false
			} else {
				sb.WriteRune(unicode.ToLower(r))
			}
		} else {
			sb.WriteRune(r)
			newWord = true
		}
	}
	return sb.String()
}

// xlsxRoundAwayFromZero 将浮点数按指定十进制位数向远离零方向舍入
// 入参: v 浮点数值, digits 保留小数位数
// 返回: float64 舍入后的浮点值
func xlsxRoundAwayFromZero(v float64, digits int) float64 {
	if v == 0 {
		return 0
	}
	sign := 1.0
	if v < 0 {
		sign = -1.0
		v = -v
	}
	p := math.Pow(10, float64(digits))
	return sign * math.Ceil(v*p-1e-12) / p
}

// xlsxRoundTowardZero 将浮点数按指定十进制位数向零方向截断
// 入参: v 浮点数值, digits 保留小数位数
// 返回: float64 截断后的浮点值
func xlsxRoundTowardZero(v float64, digits int) float64 {
	if v == 0 {
		return 0
	}
	sign := 1.0
	if v < 0 {
		sign = -1.0
		v = -v
	}
	p := math.Pow(10, float64(digits))
	return sign * math.Floor(v*p+1e-12) / p
}

// xlsxRoundHalfAwayFromZero 按Excel ROUND规则实现半数远离零四舍五入
// 入参: v 浮点数值, digits 保留小数位数
// 返回: float64 四舍五入后的浮点值
func xlsxRoundHalfAwayFromZero(v float64, digits int) float64 {
	if v == 0 {
		return 0
	}
	p := math.Pow(10, float64(digits))
	return math.Round(v*p) / p
}

// xlsxDaysInMonth 返回公历指定年月的当月天数
// 入参: year 公历年份, month 公历月份
// 返回: int 当月总天数
func xlsxDaysInMonth(year int, month time.Month) int {
	return time.Date(year, month+1, 0, 0, 0, 0, 0, time.UTC).Day()
}

// xlsxIsLeapYear 判断公历年份是否为闰年
// 入参: year 公历年份
// 返回: bool 是否为闰年
func xlsxIsLeapYear(year int) bool {
	return (year%4 == 0 && year%100 != 0) || (year%400 == 0)
}

// xlsxDays360 计算两个日期之间的30/360天数（european为true采用欧洲30E/360法，否则采用US/NASD法）
// 入参: startT 起始日期, endT 结束日期, european 是否采用欧洲30E/360法
// 返回: int 30/360规则下的相差天数
func xlsxDays360(startT, endT time.Time, european bool) int {
	sy, sm, sd := startT.Year(), int(startT.Month()), startT.Day()
	ey, em, ed := endT.Year(), int(endT.Month()), endT.Day()
	if european {
		if sd == 31 {
			sd = 30
		}
		if ed == 31 {
			ed = 30
		}
	} else {
		isLastFeb := func(y, m, d int) bool {
			return m == 2 && d == xlsxDaysInMonth(y, time.February)
		}
		if sd == 31 || isLastFeb(sy, sm, sd) {
			sd = 30
		}
		if ed == 31 && sd >= 30 {
			ed = 30
		}
	}
	return (ey-sy)*360 + (em-sm)*30 + (ed - sd)
}

// xlsxYearFrac 按Excel YEARFRAC五种计息基准(0..4)计算两个日期之间的年分数
// 入参: startSerial 起始日期序列号, endSerial 结束日期序列号, basis 计息日计数基准(0..4), date1904 是否启用1904日期历法
// 返回: float64 两日期间年分数, string 参数非法时的Excel错误码
func xlsxYearFrac(startSerial, endSerial float64, basis int, date1904 bool) (float64, string) {
	if basis < 0 || basis > 4 {
		return 0, xlsxErrNum
	}
	s := math.Floor(startSerial)
	e := math.Floor(endSerial)
	if s > e {
		s, e = e, s
	}
	if s == e {
		return 0, ""
	}
	ts := xlsxSerialToTime(s, date1904)
	te := xlsxSerialToTime(e, date1904)
	actualDays := e - s
	switch basis {
	case 0:
		sy, sm, sd := ts.Year(), int(ts.Month()), ts.Day()
		ey, em, ed := te.Year(), int(te.Month()), te.Day()
		if sd == 31 {
			sd = 30
		}
		if ed == 31 && sd >= 30 {
			ed = 30
		}
		if sm == 2 && sd == xlsxDaysInMonth(sy, time.February) {
			sd = 30
			if em == 2 && ed == xlsxDaysInMonth(ey, time.February) {
				ed = 30
			}
		}
		return float64((ey-sy)*360+(em-sm)*30+(ed-sd)) / 360.0, ""
	case 1:
		sy, ey := ts.Year(), te.Year()
		sameOrWithinOneYear := func() bool {
			if sy == ey {
				return true
			}
			if ey == sy+1 {
				if te.Month() < ts.Month() || (te.Month() == ts.Month() && te.Day() <= ts.Day()) {
					return true
				}
			}
			return false
		}
		if sameOrWithinOneYear() {
			denom := 365.0
			if xlsxIsLeapYear(sy) && ts.Month() <= 2 && (ey > sy || te.Month() > 2 || (te.Month() == 2 && te.Day() == 29)) {
				denom = 366.0
			} else if ey > sy && xlsxIsLeapYear(ey) && (te.Month() > 2 || (te.Month() == 2 && te.Day() == 29)) {
				denom = 366.0
			} else if sy == ey && xlsxIsLeapYear(sy) {
				denom = 366.0
			}
			return actualDays / denom, ""
		}
		totalYearDays := 0.0
		for y := sy; y <= ey; y++ {
			if xlsxIsLeapYear(y) {
				totalYearDays += 366.0
			} else {
				totalYearDays += 365.0
			}
		}
		avgYear := totalYearDays / float64(ey-sy+1)
		return actualDays / avgYear, ""
	case 2:
		return actualDays / 360.0, ""
	case 3:
		return actualDays / 365.0, ""
	case 4:
		return float64(xlsxDays360(ts, te, true)) / 360.0, ""
	}
	return 0, xlsxErrNum
}

// xlsxWeekendMask 解析Excel NETWORKDAYS.INTL/WORKDAY.INTL周末码或7位掩码为[7]bool（0=周日..6=周六）
// 入参: v 周末编号或7位01掩码公式值
// 返回: [7]bool 星期日至星期六的休息日标记数组, string 参数非法时的Excel错误码
func xlsxWeekendMask(v xlsxFormulaValue) ([7]bool, string) {
	var mask [7]bool
	if v.kind == xlsxValEmpty {
		mask[0] = true
		mask[6] = true
		return mask, ""
	}
	if v.kind == xlsxValStr {
		s := strings.TrimSpace(v.str)
		if len(s) == 7 {
			allOne := true
			for i := 0; i < 7; i++ {
				if s[i] != '0' && s[i] != '1' {
					return mask, xlsxErrValue
				}
				if s[i] == '0' {
					allOne = false
				}
				wd := (i + 1) % 7
				mask[wd] = s[i] == '1'
			}
			if allOne {
				return mask, xlsxErrValue
			}
			return mask, ""
		}
	}
	codeF, ec := xlsxValToNumber(v)
	if ec != "" {
		return mask, ec
	}
	switch int(codeF) {
	case 1:
		mask[6], mask[0] = true, true
	case 2:
		mask[0], mask[1] = true, true
	case 3:
		mask[1], mask[2] = true, true
	case 4:
		mask[2], mask[3] = true, true
	case 5:
		mask[3], mask[4] = true, true
	case 6:
		mask[4], mask[5] = true, true
	case 7:
		mask[5], mask[6] = true, true
	case 11:
		mask[0] = true
	case 12:
		mask[1] = true
	case 13:
		mask[2] = true
	case 14:
		mask[3] = true
	case 15:
		mask[4] = true
	case 16:
		mask[5] = true
	case 17:
		mask[6] = true
	default:
		return mask, xlsxErrNum
	}
	return mask, ""
}

// xlsxCalcPMT 计算等额定期付款金额PMT（遵循Excel现金流符号规范）
// 入参: rate 各期利率, nper 总付款期数, pv 现值, fv 终值, ptype 付款时间类型（0期末、1期初）
// 返回: float64 每期付款金额
func xlsxCalcPMT(rate, nper, pv, fv float64, ptype int) float64 {
	if rate == 0 {
		return -(pv + fv) / nper
	}
	pvif := math.Pow(1+rate, nper)
	pmt := rate / (pvif - 1) * -(pv*pvif + fv)
	if ptype == 1 {
		pmt /= (1 + rate)
	}
	return pmt
}

// xlsxCalcFV 计算投资未来值FV
// 入参: rate 各期利率, nper 总付款期数, pmt 每期付款额, pv 现值, ptype 付款时间类型（0期末、1期初）
// 返回: float64 投资未来值
func xlsxCalcFV(rate, nper, pmt, pv float64, ptype int) float64 {
	if rate == 0 {
		return -pv - pmt*nper
	}
	factor := math.Pow(1+rate, nper)
	tMul := 1.0
	if ptype == 1 {
		tMul = 1 + rate
	}
	return -pv*factor - pmt*tMul*(factor-1)/rate
}

// xlsxCalcPV 计算投资现值PV
// 入参: rate 各期利率, nper 总付款期数, pmt 每期付款额, fv 终值, ptype 付款时间类型（0期末、1期初）
// 返回: float64 投资现值
func xlsxCalcPV(rate, nper, pmt, fv float64, ptype int) float64 {
	if rate == 0 {
		return -fv - pmt*nper
	}
	factor := math.Pow(1+rate, nper)
	tMul := 1.0
	if ptype == 1 {
		tMul = 1 + rate
	}
	return (-fv - pmt*tMul*(factor-1)/rate) / factor
}

// xlsxCalcPercentile 在升序数值切片上按包容(INC)或排他(EXC)规则执行线性插值分位数计算
// 入参: sorted 已升序排列的数值切片, k 分位比例, exclusive 是否采用排他(EXC)规则
// 返回: float64 计算得到的分位数, string 越界或空数据时的Excel错误码
func xlsxCalcPercentile(sorted []float64, k float64, exclusive bool) (float64, string) {
	n := len(sorted)
	if n == 0 {
		return 0, xlsxErrNum
	}
	if exclusive {
		minK := 1.0 / float64(n+1)
		maxK := float64(n) / float64(n+1)
		if k < minK-1e-15 || k > maxK+1e-15 {
			return 0, xlsxErrNum
		}
		pos := k*float64(n+1) - 1.0
		if pos <= 0 {
			return sorted[0], ""
		}
		if pos >= float64(n-1) {
			return sorted[n-1], ""
		}
		lo := int(math.Floor(pos))
		frac := pos - float64(lo)
		return sorted[lo] + frac*(sorted[lo+1]-sorted[lo]), ""
	}
	if k < 0 || k > 1 {
		return 0, xlsxErrNum
	}
	pos := k * float64(n-1)
	lo := int(math.Floor(pos))
	if lo >= n-1 {
		return sorted[n-1], ""
	}
	frac := pos - float64(lo)
	return sorted[lo] + frac*(sorted[lo+1]-sorted[lo]), ""
}

// xlsxCalcVariance 计算样本(sample=true)或总体方差
// 入参: nums 数值切片, sample 是否按样本方差计算
// 返回: float64 方差结果, string 样本不足时的Excel错误码
func xlsxCalcVariance(nums []float64, sample bool) (float64, string) {
	n := len(nums)
	if n == 0 || (sample && n < 2) {
		return 0, xlsxErrDiv0
	}
	mean := 0.0
	for _, x := range nums {
		mean += x
	}
	mean /= float64(n)
	ss := 0.0
	for _, x := range nums {
		d := x - mean
		ss += d * d
	}
	denom := float64(n)
	if sample {
		denom = float64(n - 1)
	}
	return ss / denom, ""
}

// xlsxCalcMode 计算众数（出现次数最高且大于1次的值，无重复返回#N/A）
// 入参: nums 数值切片
// 返回: float64 众数结果, string 无重复值时的Excel错误码
func xlsxCalcMode(nums []float64) (float64, string) {
	if len(nums) < 2 {
		return 0, xlsxErrNA
	}
	counts := make(map[float64]int, len(nums))
	firstIdx := make(map[float64]int, len(nums))
	bestCount := 1
	bestIdx := len(nums)
	bestVal := 0.0
	for i, v := range nums {
		if _, ok := firstIdx[v]; !ok {
			firstIdx[v] = i
		}
		counts[v]++
		c := counts[v]
		if c > bestCount || (c == bestCount && c > 1 && firstIdx[v] < bestIdx) {
			bestCount = c
			bestIdx = firstIdx[v]
			bestVal = v
		}
	}
	if bestCount < 2 {
		return 0, xlsxErrNA
	}
	return bestVal, ""
}

// xlsxIsRefLikeExpr 判断AST节点是否属于引用类表达式（用于空格交集运算符识别）
// 入参: expr 公式抽象语法树节点
// 返回: bool 是否为引用类表达式
func xlsxIsRefLikeExpr(expr *xlsxExpr) bool {
	if expr == nil {
		return false
	}
	switch expr.kind {
	case xlsxExprRef, xlsxExprName, xlsxExprRange, xlsxExprIntersect, xlsxExprUnion, xlsxExprSpill, xlsxExprCall, xlsxExprInvoke:
		return true
	}
	return false
}

// xlsxMatrixToArrayValue 将二维xlsxFormulaValue矩阵打包为xlsxValArray（1x1矩阵可选择解包或保留）
// 入参: mat 二维公式值矩阵
// 返回: xlsxFormulaValue 打包后的数组公式值
func xlsxMatrixToArrayValue(mat [][]xlsxFormulaValue) xlsxFormulaValue {
	nR := len(mat)
	if nR == 0 {
		return xlsxFormulaErrVal(xlsxErrCalc)
	}
	nC := len(mat[0])
	if nC == 0 {
		return xlsxFormulaErrVal(xlsxErrCalc)
	}
	if nR == 1 && nC == 1 {
		return mat[0][0]
	}
	items := make([]xlsxFormulaValue, 0, nR*nC)
	for r := 0; r < nR; r++ {
		for c := 0; c < nC; c++ {
			if c < len(mat[r]) {
				items = append(items, mat[r][c])
			} else {
				items = append(items, xlsxFormulaErrVal(xlsxErrNA))
			}
		}
	}
	return xlsxFormulaValue{kind: xlsxValArray, rows: nR, cols: nC, items: items}
}

// xlsxForEachDelimMatch 单趟线性扫描文本中所有不重叠分隔符命中区间并回调原始字节起止位置（支持忽略大小写与Unicode变长对齐）
// 入参: text 目标原始文本, delims 候选分隔符切片, ignoreCase 是否忽略大小写, fn 命中每个不重叠分隔符时调用的回调函数
func xlsxForEachDelimMatch(text string, delims []string, ignoreCase bool, fn func(start, end int)) {
	if text == "" || len(delims) == 0 {
		return
	}
	patterns := make([]string, 0, len(delims))
	for _, d := range delims {
		if d == "" {
			continue
		}
		if ignoreCase {
			patterns = append(patterns, strings.ToLower(d))
		} else {
			patterns = append(patterns, d)
		}
	}
	if len(patterns) == 0 {
		return
	}
	hay := text
	var lowToOrig []int
	if ignoreCase {
		isASCII := true
		for i := 0; i < len(text); i++ {
			if text[i] >= 0x80 {
				isASCII = false
				break
			}
		}
		if isASCII {
			hay = strings.ToLower(text)
		} else {
			var sb strings.Builder
			sb.Grow(len(text))
			lowToOrig = make([]int, 0, len(text)+1)
			for origPos, r := range text {
				lr := strings.ToLower(string(r))
				sb.WriteString(lr)
				lowToOrig = append(lowToOrig, origPos)
				for k := 1; k < len(lr); k++ {
					lowToOrig = append(lowToOrig, -1)
				}
			}
			lowToOrig = append(lowToOrig, len(text))
			hay = sb.String()
		}
	}
	candStart := make([]int, len(patterns))
	candEnd := make([]int, len(patterns))
	for i := range candStart {
		candStart[i] = -1
	}
	lowPos := 0
	for lowPos <= len(hay) {
		bestIdx := -1
		bestLowEnd := 0
		bestOrigStart := 0
		bestOrigEnd := 0
		for i, pat := range patterns {
			if candStart[i] == -2 {
				continue
			}
			if candStart[i] < lowPos {
				off := lowPos
				found := false
				for off <= len(hay)-len(pat) {
					rel := strings.Index(hay[off:], pat)
					if rel < 0 {
						break
					}
					p := off + rel
					endP := p + len(pat)
					if lowToOrig == nil || (lowToOrig[p] >= 0 && lowToOrig[endP] >= 0) {
						candStart[i] = p
						candEnd[i] = endP
						found = true
						break
					}
					off = p + 1
				}
				if !found {
					candStart[i] = -2
					continue
				}
			}
			oStart, oEnd := candStart[i], candEnd[i]
			if lowToOrig != nil {
				oStart = lowToOrig[oStart]
				oEnd = lowToOrig[oEnd]
			}
			if bestIdx < 0 || oStart < bestOrigStart || (oStart == bestOrigStart && oEnd > bestOrigEnd) {
				bestIdx = i
				bestLowEnd = candEnd[i]
				bestOrigStart = oStart
				bestOrigEnd = oEnd
			}
		}
		if bestIdx < 0 {
			break
		}
		fn(bestOrigStart, bestOrigEnd)
		lowPos = bestLowEnd
	}
}

// xlsxSplitByDelims 使用一个或多个分隔符切分文本并支持大小写不敏感与忽略空段
// 入参: text 待切分文本, delims 分隔符切片, ignoreEmpty 是否忽略空分段, ignoreCase 是否忽略大小写
// 返回: []string 切分后的文本段切片
func xlsxSplitByDelims(text string, delims []string, ignoreEmpty, ignoreCase bool) []string {
	if len(delims) == 0 {
		return []string{text}
	}
	var out []string
	pos := 0
	xlsxForEachDelimMatch(text, delims, ignoreCase, func(start, end int) {
		seg := text[pos:start]
		if !ignoreEmpty || seg != "" {
			out = append(out, seg)
		}
		pos = end
	})
	seg := text[pos:]
	if !ignoreEmpty || seg != "" {
		out = append(out, seg)
	}
	return out
}

// xlsxFindAllDelimMatches 返回文本中所有不重叠分隔符出现的起止字节区间列表
// 入参: text 目标文本, delims 候选分隔符切片, ignoreCase 是否忽略大小写
// 返回: [][2]int 所有命中分隔符的起止字节位置区间切片
func xlsxFindAllDelimMatches(text string, delims []string, ignoreCase bool) [][2]int {
	var res [][2]int
	xlsxForEachDelimMatch(text, delims, ignoreCase, func(start, end int) {
		res = append(res, [2]int{start, end})
	})
	return res
}

// xlsxBinarySearchVec 在有序向量中执行二分查找（asc为true升序，false降序），支持精确(0)/下一较小(-1)/下一较大(1)
// 入参: vec 有序标量值切片, needle 待查找目标值, matchMode 匹配模式（0精确、-1下一较小、1下一较大）, asc 向量是否按升序排列
// 返回: int 命中元素的0基下标，未命中返回-1
func xlsxBinarySearchVec(vec []xlsxFormulaValue, needle xlsxFormulaValue, matchMode int, asc bool) int {
	n := len(vec)
	if n == 0 {
		return -1
	}
	lo, hi := 0, n-1
	exact := -1
	for lo <= hi {
		mid := lo + (hi-lo)/2
		cmp, ec := xlsxCompareScalar(vec[mid], needle)
		if ec != "" {
			lo = mid + 1
			continue
		}
		if cmp == 0 {
			exact = mid
			break
		}
		if (asc && cmp < 0) || (!asc && cmp > 0) {
			lo = mid + 1
		} else {
			hi = mid - 1
		}
	}
	if exact >= 0 {
		return exact
	}
	if matchMode == 0 {
		return -1
	}
	if matchMode == -1 {
		if asc {
			if hi >= 0 && hi < n && vec[hi].kind == needle.kind {
				return hi
			}
		} else {
			if lo >= 0 && lo < n && vec[lo].kind == needle.kind {
				return lo
			}
		}
		return -1
	}
	if matchMode == 1 {
		if asc {
			if lo >= 0 && lo < n && vec[lo].kind == needle.kind {
				return lo
			}
		} else {
			if hi >= 0 && hi < n && vec[hi].kind == needle.kind {
				return hi
			}
		}
	}
	return -1
}

// xlsxApproxLookupOrdered 按Excel有序近似语义查找最大<=needle(asc=true)或最小>=needle(asc=false)的元素索引
// 入参: vec 有序标量值切片, needle 待查找目标值, asc 向量是否按升序排列
// 返回: int 命中元素的0基下标，未命中返回-1
func xlsxApproxLookupOrdered(vec []xlsxFormulaValue, needle xlsxFormulaValue, asc bool) int {
	n := len(vec)
	if n == 0 {
		return -1
	}
	var sameIdx []int
	for i, v := range vec {
		if v.kind == needle.kind {
			sameIdx = append(sameIdx, i)
		}
	}
	if len(sameIdx) == 0 {
		return -1
	}
	lo, hi := 0, len(sameIdx)-1
	best := -1
	for lo <= hi {
		mid := lo + (hi-lo)/2
		cmp, ec := xlsxCompareScalar(vec[sameIdx[mid]], needle)
		if ec != "" {
			hi = mid - 1
			continue
		}
		if asc {
			if cmp <= 0 {
				best = sameIdx[mid]
				lo = mid + 1
			} else {
				hi = mid - 1
			}
		} else {
			if cmp >= 0 {
				best = sameIdx[mid]
				lo = mid + 1
			} else {
				hi = mid - 1
			}
		}
	}
	return best
}

// xlsxCollectExprDeps 从AST中静态提取当前公式直接依赖的工作簿单元格集合（支持范围、3D引用与命名区域）
// 入参: ev 公式求值器, node 当前公式AST节点, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, out 依赖坐标输出集合, depth 当前递归深度
func xlsxCollectExprDeps(ev *xlsxFormulaEval, node *xlsxExpr, sheetIdx, curRow, curCol int, out map[xlsxCellCoord]struct{}, depth int) {
	if node == nil || depth > 32 {
		return
	}
	addRange := func(rng xlsxCellRange) {
		if rng.extLinkIdx > 0 {
			return
		}
		for sOff := 0; sOff <= rng.sheetSpan; sOff++ {
			si := rng.sheet + sOff
			if si < 0 || si >= len(ev.sheets) || ev.sheets[si] == nil {
				continue
			}
			sh := ev.sheets[si]
			r0, c0, r1, c1 := ev.clampRange(sh, rng)
			if r1 < r0 || c1 < c0 {
				continue
			}
			if (r1-r0+1)*(c1-c0+1) <= 1024 {
				for r := r0; r <= r1; r++ {
					for c := c0; c <= c1; c++ {
						if sh.Cell(r, c).Formula != "" {
							out[xlsxCellCoord{sheet: si, row: r, col: c}] = struct{}{}
						}
					}
				}
			} else {
				for r, cols := range sh.Rows {
					if r < r0 || r > r1 {
						continue
					}
					for c, cell := range cols {
						if c >= c0 && c <= c1 && cell.Formula != "" {
							out[xlsxCellCoord{sheet: si, row: r, col: c}] = struct{}{}
						}
					}
				}
			}
		}
	}
	switch node.kind {
	case xlsxExprRef:
		if rng, ok := ev.resolveRefNode(sheetIdx, node.sheetRef, node.refText); ok {
			addRange(rng)
		}
	case xlsxExprRange:
		if node.left != nil && node.right != nil && node.left.kind == xlsxExprRef && node.right.kind == xlsxExprRef {
			lRng, ok1 := ev.resolveRefNode(sheetIdx, node.left.sheetRef, node.left.refText)
			rRng, ok2 := ev.resolveRefNode(sheetIdx, node.right.sheetRef, node.right.refText)
			if ok1 && ok2 {
				addRange(xlsxCellRange{
					sheet:      lRng.sheet,
					sheetSpan:  lRng.sheetSpan,
					extLinkIdx: lRng.extLinkIdx,
					startRow:   min(lRng.startRow, rRng.startRow),
					startCol:   min(lRng.startCol, rRng.startCol),
					endRow:     max(lRng.endRow, rRng.endRow),
					endCol:     max(lRng.endCol, rRng.endCol),
				})
				return
			}
		}
		xlsxCollectExprDeps(ev, node.left, sheetIdx, curRow, curCol, out, depth+1)
		xlsxCollectExprDeps(ev, node.right, sheetIdx, curRow, curCol, out, depth+1)
	case xlsxExprName:
		for i := range ev.definedNames {
			dn := &ev.definedNames[i]
			if strings.EqualFold(dn.Name, node.name) && (!dn.HasLocalID || dn.LocalSheetID == sheetIdx) && strings.TrimSpace(dn.Formula) != "" {
				xlsxCollectExprDeps(ev, ev.parseCached(dn.Formula), sheetIdx, curRow, curCol, out, depth+1)
				break
			}
		}
	case xlsxExprUnary, xlsxExprPercent, xlsxExprImplicit, xlsxExprSpill:
		xlsxCollectExprDeps(ev, node.left, sheetIdx, curRow, curCol, out, depth+1)
	case xlsxExprBinary, xlsxExprIntersect:
		xlsxCollectExprDeps(ev, node.left, sheetIdx, curRow, curCol, out, depth+1)
		xlsxCollectExprDeps(ev, node.right, sheetIdx, curRow, curCol, out, depth+1)
	case xlsxExprUnion, xlsxExprArray, xlsxExprCall:
		for _, a := range node.args {
			xlsxCollectExprDeps(ev, a, sheetIdx, curRow, curCol, out, depth+1)
		}
	case xlsxExprInvoke:
		xlsxCollectExprDeps(ev, node.left, sheetIdx, curRow, curCol, out, depth+1)
		for _, a := range node.args {
			xlsxCollectExprDeps(ev, a, sheetIdx, curRow, curCol, out, depth+1)
		}
	}
}

// xlsxParseDateText 解析常见日期字符串(ISO/斜杠/英文月份/中文年月日)为Excel日期整数序列号
// 入参: raw 待解析日期文本, date1904 是否启用1904日期历法
// 返回: float64 日期整数序列号, bool 是否解析成功
func xlsxParseDateText(raw string, date1904 bool) (float64, bool) {
	s := strings.TrimSpace(raw)
	if s == "" {
		return 0, false
	}
	if ser, ok := xlsxParseISODate(s, date1904); ok {
		return math.Floor(ser), true
	}
	if strings.Contains(s, "年") {
		norm := strings.ReplaceAll(strings.ReplaceAll(strings.ReplaceAll(s, "年", "-"), "月", "-"), "日", "")
		norm = strings.TrimSpace(strings.TrimSuffix(norm, "-"))
		if parts := strings.Split(norm, "-"); len(parts) == 3 {
			y, e1 := strconv.Atoi(strings.TrimSpace(parts[0]))
			m, e2 := strconv.Atoi(strings.TrimSpace(parts[1]))
			d, e3 := strconv.Atoi(strings.TrimSpace(parts[2]))
			if e1 == nil && e2 == nil && e3 == nil && y >= 1900 && m >= 1 && m <= 12 && d >= 1 && d <= 31 {
				t := time.Date(y, time.Month(m), d, 0, 0, 0, 0, time.UTC)
				if t.Year() == y && int(t.Month()) == m && t.Day() == d {
					return math.Floor(xlsxTimeToSerial(t, date1904)), true
				}
			}
		}
	}
	layouts := []string{
		"2006/1/2",
		"2006/01/02",
		"2006-1-2",
		"2006-01-02",
		"1/2/2006",
		"01/02/2006",
		"1-2-2006",
		"2-Jan-2006",
		"02-Jan-2006",
		"2-Jan-06",
		"Jan 2, 2006",
		"January 2, 2006",
		"2 Jan 2006",
		"2006/1/2 15:04:05",
		"2006-1-2 15:04:05",
		"1/2/2006 15:04:05",
		"2006/1/2 15:04",
		"2006-1-2 15:04",
	}
	for _, lay := range layouts {
		if t, err := time.Parse(lay, s); err == nil {
			d := time.Date(t.Year(), t.Month(), t.Day(), 0, 0, 0, 0, time.UTC)
			return math.Floor(xlsxTimeToSerial(d, date1904)), true
		}
	}
	return 0, false
}

// xlsxParseTimeText 解析常见时间或日期时间字符串为Excel一天内小数比例[0,1)
// 入参: raw 待解析时间文本
// 返回: float64 一天内小数比例, bool 是否解析成功
func xlsxParseTimeText(raw string) (float64, bool) {
	s := strings.TrimSpace(raw)
	if s == "" {
		return 0, false
	}
	if idx := strings.IndexAny(s, "T "); idx > 0 {
		tail := strings.TrimSpace(s[idx+1:])
		if strings.Contains(tail, ":") {
			s = tail
		}
	}
	layouts := []string{
		"15:04:05",
		"15:04",
		"3:04:05 PM",
		"3:04:05PM",
		"3:04 PM",
		"3:04PM",
		"3 PM",
		"3PM",
		"15:04:05.999999999",
	}
	up := strings.ToUpper(s)
	for _, lay := range layouts {
		if t, err := time.Parse(lay, up); err == nil {
			sec := float64(t.Hour()*3600+t.Minute()*60+t.Second()) + float64(t.Nanosecond())/1e9
			return math.Mod(sec/86400.0, 1.0), true
		}
	}
	return 0, false
}

// EvaluateFormulas 重新求值工作簿中全部公式单元格并按样式格式刷新显示文本
func (wb *Workbook) EvaluateFormulas() {
	if wb == nil || len(wb.Sheets) == 0 {
		return
	}
	xlsxEvalWorkbookMissingWithLinks(wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, true)
}

// EvaluateFormulasContext 在支持Context取消的前提下重新求值工作簿中全部公式单元格并刷新显示文本
// 入参: ctx 取消Context，nil不检查取消
// 返回: error 空工作簿或Context取消错误
func (wb *Workbook) EvaluateFormulasContext(ctx context.Context) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if len(wb.Sheets) == 0 {
		return nil
	}
	return xlsxEvalWorkbookContext(ctx, wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, true)
}

// CalcCellValue 构建有向依赖图、检测循环引用并仅按需重算目标单元格及其上游依赖子树后返回格式化显示文本
// 入参: sheetName 目标工作表名称, ref 目标单元格A1引用
// 返回: string 重算后的格式化显示文本, error 参数、未找到或引用非法错误
func (wb *Workbook) CalcCellValue(sheetName, ref string) (string, error) {
	return wb.CalcCellValueContext(context.Background(), sheetName, ref)
}

// CalcCellValueContext 在支持Context取消的前提下构建依赖图并按需重算目标单元格及其上游依赖子树
// 入参: ctx 取消Context，nil不检查取消, sheetName 目标工作表名称, ref 目标单元格A1引用
// 返回: string 重算后的格式化显示文本, error 参数、取消、未找到或引用非法错误
func (wb *Workbook) CalcCellValueContext(ctx context.Context, sheetName, ref string) (string, error) {
	if wb == nil {
		return "", fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return "", err
		}
	}
	si := wb.SheetIndex(sheetName)
	if si < 0 {
		return "", fmt.Errorf("%w: sheet %q", ErrNotFound, sheetName)
	}
	r, c, err := CellNameToCoordinates(ref)
	if err != nil {
		return "", err
	}
	sh := wb.Sheets[si]
	if sh == nil {
		return "", fmt.Errorf("%w: sheet %q", ErrNotFound, sheetName)
	}
	targetCell := sh.Cell(r, c)
	if targetCell.Formula == "" {
		return targetCell.Text, nil
	}
	ev := xlsxNewFormulaEvalWithLinks(wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904)
	target := xlsxCellCoord{sheet: si, row: r, col: c}
	color := make(map[xlsxCellCoord]uint8)
	cyclic := make(map[xlsxCellCoord]bool)
	var order []xlsxCellCoord
	var dfs func(u xlsxCellCoord) error
	dfs = func(u xlsxCellCoord) error {
		if ctx != nil {
			if cerr := ctx.Err(); cerr != nil {
				return cerr
			}
		}
		color[u] = 1
		if u.sheet >= 0 && u.sheet < len(wb.Sheets) && wb.Sheets[u.sheet] != nil {
			uCell := wb.Sheets[u.sheet].Cell(u.row, u.col)
			if uCell.Formula != "" {
				deps := make(map[xlsxCellCoord]struct{})
				ast := ev.parseCached(uCell.Formula)
				xlsxCollectExprDeps(ev, ast, u.sheet, u.row, u.col, deps, 0)
				depList := make([]xlsxCellCoord, 0, len(deps))
				for d := range deps {
					depList = append(depList, d)
				}
				sort.Slice(depList, func(i, j int) bool {
					if depList[i].sheet != depList[j].sheet {
						return depList[i].sheet < depList[j].sheet
					}
					if depList[i].row != depList[j].row {
						return depList[i].row < depList[j].row
					}
					return depList[i].col < depList[j].col
				})
				for _, d := range depList {
					if color[d] == 1 {
						cyclic[u] = true
						cyclic[d] = true
						continue
					}
					if color[d] == 0 {
						if derr := dfs(d); derr != nil {
							return derr
						}
					}
					if cyclic[d] {
						cyclic[u] = true
					}
				}
			}
		}
		color[u] = 2
		order = append(order, u)
		return nil
	}
	if derr := dfs(target); derr != nil {
		return "", derr
	}
	for _, u := range order {
		if ctx != nil {
			if cerr := ctx.Err(); cerr != nil {
				return "", cerr
			}
		}
		if u.sheet < 0 || u.sheet >= len(wb.Sheets) || wb.Sheets[u.sheet] == nil {
			continue
		}
		uSh := wb.Sheets[u.sheet]
		uCell := uSh.Cell(u.row, u.col)
		if uCell.Formula == "" {
			continue
		}
		if cyclic[u] {
			errVal := xlsxFormulaErrVal(xlsxErrRef)
			ev.cache[u] = errVal
			ev.rawCache[u] = errVal
			xlsxWriteFormulaResultToCell(&uCell, errVal, wb.Date1904)
			uSh.SetCell(u.row, u.col, uCell)
			continue
		}
		val := ev.evalCellRaw(u.sheet, u.row, u.col)
		if val.kind == xlsxValArray && (val.rows > 1 || val.cols > 1) {
			xlsxApplyDynamicSpill(ev, uSh, u.sheet, u.row, u.col, val, wb.Date1904)
		} else {
			sc := ev.derefScalar(val)
			xlsxWriteFormulaResultToCell(&uCell, sc, wb.Date1904)
			uSh.SetCell(u.row, u.col, uCell)
		}
	}
	return sh.Cell(r, c).Text, nil
}

// peek 返回当前位置令牌而不前进游标
// 返回: xlsxToken 当前词法令牌
func (p *xlsxFormulaParser) peek() xlsxToken {
	if p.pos >= len(p.tokens) {
		return xlsxToken{kind: xlsxTokEOF}
	}
	return p.tokens[p.pos]
}

// next 读取当前令牌并推进游标
// 返回: xlsxToken 消费的词法令牌
func (p *xlsxFormulaParser) next() xlsxToken {
	tok := p.peek()
	if p.pos < len(p.tokens) {
		p.pos++
	}
	return tok
}

// parseCompare 解析最低优先级的比较运算符表达式
// 返回: *xlsxExpr 解析得到的表达式AST节点
func (p *xlsxFormulaParser) parseCompare() *xlsxExpr {
	left := p.parseConcat()
	for {
		tok := p.peek()
		if tok.kind == xlsxTokOp && (tok.text == "=" || tok.text == "<>" || tok.text == "<" || tok.text == "<=" || tok.text == ">" || tok.text == ">=") {
			p.next()
			right := p.parseConcat()
			left = &xlsxExpr{kind: xlsxExprBinary, op: tok.text, left: left, right: right}
			continue
		}
		break
	}
	return left
}

// parseConcat 解析文本连接符&表达式
// 返回: *xlsxExpr 解析得到的表达式AST节点
func (p *xlsxFormulaParser) parseConcat() *xlsxExpr {
	left := p.parseAddSub()
	for p.peek().kind == xlsxTokOp && p.peek().text == "&" {
		p.next()
		right := p.parseAddSub()
		left = &xlsxExpr{kind: xlsxExprBinary, op: "&", left: left, right: right}
	}
	return left
}

// parseAddSub 解析加减运算符表达式
// 返回: *xlsxExpr 解析得到的表达式AST节点
func (p *xlsxFormulaParser) parseAddSub() *xlsxExpr {
	left := p.parseMulDiv()
	for p.peek().kind == xlsxTokOp && (p.peek().text == "+" || p.peek().text == "-") {
		op := p.next().text
		right := p.parseMulDiv()
		left = &xlsxExpr{kind: xlsxExprBinary, op: op, left: left, right: right}
	}
	return left
}

// parseMulDiv 解析乘除运算符表达式
// 返回: *xlsxExpr 解析得到的表达式AST节点
func (p *xlsxFormulaParser) parseMulDiv() *xlsxExpr {
	left := p.parsePower()
	for p.peek().kind == xlsxTokOp && (p.peek().text == "*" || p.peek().text == "/") {
		op := p.next().text
		right := p.parsePower()
		left = &xlsxExpr{kind: xlsxExprBinary, op: op, left: left, right: right}
	}
	return left
}

// parsePower 解析左结合乘幂运算符^表达式
// 返回: *xlsxExpr 解析得到的表达式AST节点
func (p *xlsxFormulaParser) parsePower() *xlsxExpr {
	left := p.parseUnary()
	for p.peek().kind == xlsxTokOp && p.peek().text == "^" {
		p.next()
		right := p.parseUnary()
		left = &xlsxExpr{kind: xlsxExprBinary, op: "^", left: left, right: right}
	}
	return left
}

// parseUnary 解析一元正负号与后缀百分比%表达式
// 返回: *xlsxExpr 解析得到的表达式AST节点
func (p *xlsxFormulaParser) parseUnary() *xlsxExpr {
	if p.peek().kind == xlsxTokOp && (p.peek().text == "+" || p.peek().text == "-") {
		op := p.next().text
		operand := p.parseUnary()
		return &xlsxExpr{kind: xlsxExprUnary, op: op, left: operand}
	}
	expr := p.parseIntersect()
	for p.peek().kind == xlsxTokPercent {
		p.next()
		expr = &xlsxExpr{kind: xlsxExprPercent, left: expr}
	}
	return expr
}

// parseIntersect 解析引用间的空格交集运算符表达式
// 返回: *xlsxExpr 解析得到的表达式AST节点
func (p *xlsxFormulaParser) parseIntersect() *xlsxExpr {
	left := p.parseRange()
	for {
		tok := p.peek()
		if !tok.spaceBefore || !xlsxIsRefLikeExpr(left) {
			break
		}
		if tok.kind != xlsxTokRef && tok.kind != xlsxTokIdent && tok.kind != xlsxTokLParen && tok.kind != xlsxTokAt {
			break
		}
		right := p.parseRange()
		left = &xlsxExpr{kind: xlsxExprIntersect, left: left, right: right}
	}
	return left
}

// parseRange 解析隐式交集@前缀与冒号区域范围构造表达式
// 返回: *xlsxExpr 解析得到的表达式AST节点
func (p *xlsxFormulaParser) parseRange() *xlsxExpr {
	if p.peek().kind == xlsxTokAt {
		p.next()
		return &xlsxExpr{kind: xlsxExprImplicit, left: p.parseRange()}
	}
	left := p.parsePostfix()
	for p.peek().kind == xlsxTokColon {
		p.next()
		right := p.parsePostfix()
		left = &xlsxExpr{kind: xlsxExprRange, left: left, right: right}
	}
	return left
}

// parsePostfix 解析动态数组溢出后缀#与Lambda高阶调用后缀(...)
// 返回: *xlsxExpr 解析得到的表达式AST节点
func (p *xlsxFormulaParser) parsePostfix() *xlsxExpr {
	expr := p.parsePrimary()
	for {
		if p.peek().kind == xlsxTokHash && !p.peek().spaceBefore {
			p.next()
			expr = &xlsxExpr{kind: xlsxExprSpill, left: expr}
			continue
		}
		if p.peek().kind == xlsxTokLParen && !p.peek().spaceBefore {
			args := p.parseCallArgs()
			expr = &xlsxExpr{kind: xlsxExprInvoke, left: expr, args: args}
			continue
		}
		break
	}
	return expr
}

// parseCallArgs 解析以(开始以)结束的逗号分隔函数或高阶调用参数列表
// 返回: []*xlsxExpr 参数表达式AST节点切片
func (p *xlsxFormulaParser) parseCallArgs() []*xlsxExpr {
	p.next()
	var args []*xlsxExpr
	if p.peek().kind != xlsxTokRParen && p.peek().kind != xlsxTokEOF {
		for {
			if p.peek().kind == xlsxTokComma {
				args = append(args, &xlsxExpr{kind: xlsxExprLit, lit: xlsxFormulaValue{kind: xlsxValEmpty}})
			} else if p.peek().kind == xlsxTokRParen {
				args = append(args, &xlsxExpr{kind: xlsxExprLit, lit: xlsxFormulaValue{kind: xlsxValEmpty}})
				break
			} else {
				args = append(args, p.parseCompare())
			}
			if p.peek().kind == xlsxTokComma {
				p.next()
				continue
			}
			break
		}
	}
	if p.peek().kind == xlsxTokRParen {
		p.next()
	}
	return args
}

// parsePrimary 解析原子字面量、单元格引用、命名名称、函数调用、括号/并集与数组常量
// 返回: *xlsxExpr 解析得到的原子表达式AST节点
func (p *xlsxFormulaParser) parsePrimary() *xlsxExpr {
	tok := p.peek()
	switch tok.kind {
	case xlsxTokNum:
		p.next()
		return &xlsxExpr{kind: xlsxExprLit, lit: xlsxFormulaNumVal(tok.num)}
	case xlsxTokStr:
		p.next()
		return &xlsxExpr{kind: xlsxExprLit, lit: xlsxFormulaStrVal(tok.text)}
	case xlsxTokBool:
		p.next()
		return &xlsxExpr{kind: xlsxExprLit, lit: xlsxFormulaBoolVal(tok.bval)}
	case xlsxTokErr:
		p.next()
		return &xlsxExpr{kind: xlsxExprLit, lit: xlsxFormulaErrVal(tok.text)}
	case xlsxTokRef:
		p.next()
		return &xlsxExpr{kind: xlsxExprRef, sheetRef: tok.sheet, refText: tok.text}
	case xlsxTokIdent:
		p.next()
		if p.peek().kind == xlsxTokLParen {
			args := p.parseCallArgs()
			return &xlsxExpr{kind: xlsxExprCall, name: tok.text, args: args}
		}
		return &xlsxExpr{kind: xlsxExprName, name: tok.text}
	case xlsxTokLParen:
		p.next()
		inner := p.parseCompare()
		if p.peek().kind == xlsxTokComma {
			unionArgs := []*xlsxExpr{inner}
			for p.peek().kind == xlsxTokComma {
				p.next()
				unionArgs = append(unionArgs, p.parseCompare())
			}
			if p.peek().kind == xlsxTokRParen {
				p.next()
			}
			return &xlsxExpr{kind: xlsxExprUnion, args: unionArgs}
		}
		if p.peek().kind == xlsxTokRParen {
			p.next()
		}
		return inner
	case xlsxTokLBrace:
		p.next()
		var rows [][]*xlsxExpr
		var curRow []*xlsxExpr
		for p.peek().kind != xlsxTokRBrace && p.peek().kind != xlsxTokEOF {
			curRow = append(curRow, p.parseCompare())
			if p.peek().kind == xlsxTokComma {
				p.next()
				continue
			}
			if p.peek().kind == xlsxTokSemi {
				rows = append(rows, curRow)
				curRow = nil
				p.next()
				continue
			}
			break
		}
		if len(curRow) > 0 {
			rows = append(rows, curRow)
		}
		if p.peek().kind == xlsxTokRBrace {
			p.next()
		}
		nRows := len(rows)
		nCols := 0
		for _, r := range rows {
			if len(r) > nCols {
				nCols = len(r)
			}
		}
		flat := make([]*xlsxExpr, 0, nRows*nCols)
		for _, r := range rows {
			for c := 0; c < nCols; c++ {
				if c < len(r) {
					flat = append(flat, r[c])
				} else {
					flat = append(flat, &xlsxExpr{kind: xlsxExprLit, lit: xlsxFormulaErrVal(xlsxErrNA)})
				}
			}
		}
		return &xlsxExpr{kind: xlsxExprArray, args: flat, arrRows: nRows, arrCols: nCols}
	default:
		p.next()
		return &xlsxExpr{kind: xlsxExprLit, lit: xlsxFormulaErrVal(xlsxErrValue)}
	}
}

// parseCached 缓存并返回公式文本对应的抽象语法树
// 入参: formula 公式文本
// 返回: *xlsxExpr 缓存或新解析的AST根节点
func (e *xlsxFormulaEval) parseCached(formula string) *xlsxExpr {
	if ast, ok := e.astCache[formula]; ok {
		return ast
	}
	ast := xlsxParseFormulaAST(formula)
	e.astCache[formula] = ast
	return ast
}

// findSheet 查找指定名称的工作表索引（大小写不敏感）
// 入参: name 工作表名称
// 返回: int 工作表0基索引, bool 是否命中
func (e *xlsxFormulaEval) findSheet(name string) (int, bool) {
	if name == "" {
		return -1, false
	}
	idx, ok := e.sheetIndex[strings.ToLower(xlsxUnquoteSheetName(name))]
	return idx, ok
}

// clampRange 将可能包含整行或整列的大区域安全收敛至工作表实际有效行列边界
// 入参: sh 目标工作表, rng 原始单元格区域引用
// 返回: int 起始0基行号, int 起始0基列号, int 结束0基行号, int 结束0基列号
func (e *xlsxFormulaEval) clampRange(sh *Sheet, rng xlsxCellRange) (int, int, int, int) {
	r0, c0, r1, c1 := rng.startRow, rng.startCol, rng.endRow, rng.endCol
	if r0 > r1 {
		r0, r1 = r1, r0
	}
	if c0 > c1 {
		c0, c1 = c1, c0
	}
	if r0 < 0 {
		r0 = 0
	}
	if c0 < 0 {
		c0 = 0
	}
	if sh == nil {
		return 0, 0, -1, -1
	}
	maxR := sh.MaxRow
	maxC := sh.MaxCol
	if maxR < 0 {
		for r := range sh.Rows {
			if r > maxR {
				maxR = r
			}
		}
	}
	if maxC < 0 {
		for _, cols := range sh.Rows {
			for c := range cols {
				if c > maxC {
					maxC = c
				}
			}
		}
	}
	if r1 >= xlsxMaxRowIdx-10 {
		if maxR < r0 {
			return r0, c0, r0 - 1, c1
		}
		r1 = maxR
	}
	if c1 >= xlsxMaxColIdx-10 {
		if maxC < c0 {
			return r0, c0, r1, c0 - 1
		}
		c1 = maxC
	}
	return r0, c0, r1, c1
}

// resolveRefNode 解析单表、3D跨表或外部工作簿链接的工作表与单元格区域引用
// 入参: curSheet 当前工作表0基索引, sheetRef 工作表前缀规范, refText 单元格或区域引用文本
// 返回: xlsxCellRange 解析后的单元格区域, bool 是否解析成功
func (e *xlsxFormulaEval) resolveRefNode(curSheet int, sheetRef, refText string) (xlsxCellRange, bool) {
	sh := strings.TrimSpace(xlsxUnquoteSheetName(sheetRef))
	if sh == "" {
		return e.resolveLocalRef(curSheet, refText)
	}
	if strings.HasPrefix(sh, "[") {
		rb := strings.IndexByte(sh, ']')
		if rb > 1 {
			idxStr := sh[1:rb]
			extSheetName := sh[rb+1:]
			extIdx, err := strconv.Atoi(idxStr)
			if err == nil && extIdx >= 1 {
				for _, el := range e.externalLinks {
					if el.Index == extIdx {
						targetES := -1
						for esi, es := range el.Sheets {
							if strings.EqualFold(es.Name, extSheetName) {
								targetES = esi
								break
							}
						}
						if targetES < 0 && len(el.Sheets) > 0 && extSheetName == "" {
							targetES = 0
						}
						if targetES >= 0 {
							rng, ok := e.resolveLocalRef(targetES, refText)
							if ok {
								rng.extLinkIdx = extIdx
								return rng, true
							}
						}
						break
					}
				}
			}
		}
		return xlsxCellRange{}, false
	}
	if colon := strings.IndexByte(sh, ':'); colon > 0 && colon < len(sh)-1 {
		i1, ok1 := e.findSheet(sh[:colon])
		i2, ok2 := e.findSheet(sh[colon+1:])
		if ok1 && ok2 {
			if i1 > i2 {
				i1, i2 = i2, i1
			}
			rng, ok := e.resolveLocalRef(i1, refText)
			if ok {
				rng.sheetSpan = i2 - i1
				return rng, true
			}
		}
		return xlsxCellRange{}, false
	}
	idx, ok := e.findSheet(sh)
	if !ok {
		return xlsxCellRange{}, false
	}
	return e.resolveLocalRef(idx, refText)
}

// resolveRefString 解析工作表与单元格/整行/整列/范围引用字符串为xlsxCellRange
// 入参: curSheet 当前工作表0基索引, ref 完整引用字符串
// 返回: xlsxCellRange 解析后的单元格区域, bool 是否解析成功
func (e *xlsxFormulaEval) resolveRefString(curSheet int, ref string) (xlsxCellRange, bool) {
	s := strings.TrimSpace(ref)
	if bang := strings.LastIndexByte(s, '!'); bang >= 0 {
		return e.resolveRefNode(curSheet, s[:bang], strings.TrimSpace(s[bang+1:]))
	}
	return e.resolveLocalRef(curSheet, s)
}

// resolveLocalRef 在给定工作表索引下解析本地单格、区域、整行或整列引用
// 入参: sheetIdx 目标工作表0基索引, ref 本地A1引用字符串
// 返回: xlsxCellRange 解析后的单元格区域, bool 是否解析成功
func (e *xlsxFormulaEval) resolveLocalRef(sheetIdx int, ref string) (xlsxCellRange, bool) {
	s := strings.TrimSpace(ref)
	if s == "" {
		return xlsxCellRange{}, false
	}
	parts := strings.Split(s, ":")
	if len(parts) == 1 {
		r, c, ok := xlsxParseCellRef(parts[0])
		if !ok {
			return xlsxCellRange{}, false
		}
		return xlsxCellRange{sheet: sheetIdx, startRow: r, startCol: c, endRow: r, endCol: c}, true
	}
	if len(parts) != 2 {
		return xlsxCellRange{}, false
	}
	p0, p1 := strings.TrimSpace(parts[0]), strings.TrimSpace(parts[1])
	r0, c0, ok0 := xlsxParseCellRef(p0)
	r1, c1, ok1 := xlsxParseCellRef(p1)
	if ok0 && ok1 {
		if r0 > r1 {
			r0, r1 = r1, r0
		}
		if c0 > c1 {
			c0, c1 = c1, c0
		}
		return xlsxCellRange{sheet: sheetIdx, startRow: r0, startCol: c0, endRow: r1, endCol: c1}, true
	}
	clean0 := strings.ReplaceAll(p0, "$", "")
	clean1 := strings.ReplaceAll(p1, "$", "")
	if col0, cok0 := xlsxColNameToIndex(clean0); cok0 {
		if col1, cok1 := xlsxColNameToIndex(clean1); cok1 {
			if col0 > col1 {
				col0, col1 = col1, col0
			}
			return xlsxCellRange{sheet: sheetIdx, startRow: 0, startCol: col0, endRow: xlsxMaxRowIdx, endCol: col1}, true
		}
	}
	if row0, err0 := strconv.Atoi(clean0); err0 == nil && row0 >= 1 {
		if row1, err1 := strconv.Atoi(clean1); err1 == nil && row1 >= 1 {
			if row0 > row1 {
				row0, row1 = row1, row0
			}
			return xlsxCellRange{sheet: sheetIdx, startRow: row0 - 1, startCol: 0, endRow: row1 - 1, endCol: xlsxMaxColIdx}, true
		}
	}
	return xlsxCellRange{}, false
}

// evalRangeCell 读取单表、3D或外部链接引用指定偏移处的单元格公式值
// 入参: rng 目标区域引用, sheetOff 跨表偏移量, row 零基行号, col 零基列号
// 返回: xlsxFormulaValue 单元格公式值
func (e *xlsxFormulaEval) evalRangeCell(rng xlsxCellRange, sheetOff, row, col int) xlsxFormulaValue {
	if rng.extLinkIdx > 0 {
		for _, el := range e.externalLinks {
			if el.Index == rng.extLinkIdx {
				if rng.sheet >= 0 && rng.sheet < len(el.Sheets) {
					es := el.Sheets[rng.sheet]
					if cols, ok := es.Cells[row]; ok {
						if cell, ok2 := cols[col]; ok2 {
							return e.cellToValue(cell)
						}
					}
					return xlsxFormulaValue{kind: xlsxValEmpty}
				}
				return xlsxFormulaErrVal(xlsxErrRef)
			}
		}
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	return e.evalCell(rng.sheet+sheetOff, row, col)
}

// evalCellRaw 求值单个单元格并保留可能的动态数组原始结果（供溢出与#引用消费）
// 入参: sheetIdx 工作表0基索引, row 零基行号, col 零基列号
// 返回: xlsxFormulaValue 保留动态数组结构的原始求值结果
func (e *xlsxFormulaEval) evalCellRaw(sheetIdx, row, col int) xlsxFormulaValue {
	if sheetIdx < 0 || sheetIdx >= len(e.sheets) || e.sheets[sheetIdx] == nil {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	key := xlsxCellCoord{sheet: sheetIdx, row: row, col: col}
	if cached, ok := e.rawCache[key]; ok {
		return cached
	}
	sh := e.sheets[sheetIdx]
	cell := sh.Cell(row, col)
	if cell.Formula != "" {
		if e.preferCached && (cell.hasCachedValue || cell.Raw != "" || cell.Text != "") {
			val := e.cellToValue(cell)
			e.rawCache[key] = val
			e.cache[key] = val
			return val
		}
		if e.visiting[key] || e.depth >= xlsxMaxEvalDepth {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		e.visiting[key] = true
		e.depth++
		ast := e.parseCached(cell.Formula)
		rawVal := e.evalExpr(ast, sheetIdx, row, col)
		if rawVal.kind == xlsxValRef && (rawVal.ref.endRow > rawVal.ref.startRow || rawVal.ref.endCol > rawVal.ref.startCol) {
			if mat, ec := e.expandToMatrix(rawVal); ec == "" && len(mat) > 0 {
				rawVal = xlsxMatrixToArrayValue(mat)
			}
		}
		e.depth--
		delete(e.visiting, key)
		e.rawCache[key] = rawVal
		e.cache[key] = e.derefScalar(rawVal)
		return rawVal
	}
	val := e.cellToValue(cell)
	e.rawCache[key] = val
	e.cache[key] = val
	return val
}

// evalCell 读取或递归求值单个单元格（带循环引用检测与结果记忆化缓存）
// 入参: sheetIdx 工作表0基索引, row 零基行号, col 零基列号
// 返回: xlsxFormulaValue 单元格标量求值结果
func (e *xlsxFormulaEval) evalCell(sheetIdx, row, col int) xlsxFormulaValue {
	if sheetIdx < 0 || sheetIdx >= len(e.sheets) || e.sheets[sheetIdx] == nil {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	key := xlsxCellCoord{sheet: sheetIdx, row: row, col: col}
	if cached, ok := e.cache[key]; ok {
		return cached
	}
	raw := e.evalCellRaw(sheetIdx, row, col)
	sc := e.derefScalar(raw)
	e.cache[key] = sc
	return sc
}

// cellToValue 将非公式静态Cell内容转换为运行时xlsxFormulaValue
// 入参: cell 静态单元格结构
// 返回: xlsxFormulaValue 运行时公式值
func (e *xlsxFormulaEval) cellToValue(cell Cell) xlsxFormulaValue {
	switch cell.Type {
	case CellEmpty:
		return xlsxFormulaValue{kind: xlsxValEmpty}
	case CellNumber, CellDate:
		if fv, err := strconv.ParseFloat(strings.TrimSpace(cell.Raw), 64); err == nil {
			return xlsxFormulaNumVal(fv)
		}
		if cell.Type == CellDate {
			if ser, ok := xlsxParseISODate(cell.Raw, e.date1904); ok {
				return xlsxFormulaNumVal(ser)
			}
		}
		if fv, err := strconv.ParseFloat(strings.TrimSpace(cell.Text), 64); err == nil {
			return xlsxFormulaNumVal(fv)
		}
		return xlsxFormulaStrVal(cell.Text)
	case CellBool:
		return xlsxFormulaBoolVal(parseXMLBoolAttr(strings.TrimSpace(cell.Raw)) || strings.EqualFold(strings.TrimSpace(cell.Text), "true"))
	case CellError:
		code := cell.Raw
		if code == "" {
			code = cell.Text
		}
		return xlsxFormulaErrVal(code)
	case CellString:
		if cell.Raw != "" {
			return xlsxFormulaStrVal(cell.Raw)
		}
		return xlsxFormulaStrVal(cell.Text)
	default:
		return xlsxFormulaValue{kind: xlsxValEmpty}
	}
}

// derefScalar 将单格引用或单元素数组解引用为标量公式值
// 入参: v 原始公式值
// 返回: xlsxFormulaValue 解引用后的标量公式值
func (e *xlsxFormulaEval) derefScalar(v xlsxFormulaValue) xlsxFormulaValue {
	if v.kind == xlsxValRef {
		return e.evalRangeCell(v.ref, 0, v.ref.startRow, v.ref.startCol)
	}
	if v.kind == xlsxValArray {
		if len(v.items) == 0 {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		return e.derefScalar(v.items[0])
	}
	return v
}

// expandToMatrix 将引用、外部链接引用、数组或标量展开为二维值矩阵
// 入参: v 原始公式值
// 返回: [][]xlsxFormulaValue 展开后的二维值矩阵, string 失败时的Excel错误码
func (e *xlsxFormulaEval) expandToMatrix(v xlsxFormulaValue) ([][]xlsxFormulaValue, string) {
	switch v.kind {
	case xlsxValErr:
		return nil, v.str
	case xlsxValRef:
		if v.ref.extLinkIdx > 0 {
			r0, c0, r1, c1 := v.ref.startRow, v.ref.startCol, v.ref.endRow, v.ref.endCol
			if r0 > r1 {
				r0, r1 = r1, r0
			}
			if c0 > c1 {
				c0, c1 = c1, c0
			}
			mat := make([][]xlsxFormulaValue, r1-r0+1)
			for r := r0; r <= r1; r++ {
				rowVals := make([]xlsxFormulaValue, c1-c0+1)
				for c := c0; c <= c1; c++ {
					rowVals[c-c0] = e.evalRangeCell(v.ref, 0, r, c)
				}
				mat[r-r0] = rowVals
			}
			return mat, ""
		}
		if v.ref.sheet < 0 || v.ref.sheet >= len(e.sheets) || e.sheets[v.ref.sheet] == nil {
			return nil, xlsxErrRef
		}
		sh := e.sheets[v.ref.sheet]
		r0, c0, r1, c1 := e.clampRange(sh, v.ref)
		if r1 < r0 || c1 < c0 {
			return nil, ""
		}
		mat := make([][]xlsxFormulaValue, r1-r0+1)
		for r := r0; r <= r1; r++ {
			rowVals := make([]xlsxFormulaValue, c1-c0+1)
			for c := c0; c <= c1; c++ {
				rowVals[c-c0] = e.evalCell(v.ref.sheet, r, c)
			}
			mat[r-r0] = rowVals
		}
		return mat, ""
	case xlsxValArray:
		mat := make([][]xlsxFormulaValue, v.rows)
		for r := 0; r < v.rows; r++ {
			rowVals := make([]xlsxFormulaValue, v.cols)
			for c := 0; c < v.cols; c++ {
				idx := r*v.cols + c
				if idx < len(v.items) {
					rowVals[c] = e.derefScalar(v.items[idx])
				}
			}
			mat[r] = rowVals
		}
		return mat, ""
	default:
		return [][]xlsxFormulaValue{{v}}, ""
	}
}

// isMultiElementValue 判断运行时值是否为多格引用或多元素数组（用于动态数组逐元素广播）
// 入参: v 运行时公式值
// 返回: bool 是否为多元素引用或数组
func (e *xlsxFormulaEval) isMultiElementValue(v xlsxFormulaValue) bool {
	if v.kind == xlsxValArray && (v.rows > 1 || v.cols > 1) {
		return true
	}
	if v.kind == xlsxValRef && (v.ref.endRow > v.ref.startRow || v.ref.endCol > v.ref.startCol) {
		return true
	}
	return false
}

// lookupEnv 在词法作用域栈中从内到外查找LET或LAMBDA局部变量绑定
// 入参: name 局部变量名称
// 返回: xlsxFormulaValue 绑定的变量值, bool 是否命中绑定
func (e *xlsxFormulaEval) lookupEnv(name string) (xlsxFormulaValue, bool) {
	if len(e.envStack) == 0 {
		return xlsxFormulaValue{}, false
	}
	key := strings.ToUpper(strings.TrimSpace(name))
	for i := len(e.envStack) - 1; i >= 0; i-- {
		if v, ok := e.envStack[i][key]; ok {
			return v, true
		}
	}
	return xlsxFormulaValue{}, false
}

// evalExpr 在指定单元格求值环境中计算公式抽象语法树节点
// 入参: node 公式AST节点, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 节点求值结果
func (e *xlsxFormulaEval) evalExpr(node *xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if node == nil {
		return xlsxFormulaValue{kind: xlsxValEmpty}
	}
	if e.depth >= xlsxMaxEvalDepth {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	switch node.kind {
	case xlsxExprLit:
		return node.lit
	case xlsxExprRef:
		rng, ok := e.resolveRefNode(sheetIdx, node.sheetRef, node.refText)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		return xlsxFormulaValue{kind: xlsxValRef, ref: rng}
	case xlsxExprName:
		if envVal, ok := e.lookupEnv(node.name); ok {
			return envVal
		}
		return e.evalDefinedName(node.name, sheetIdx, curRow, curCol)
	case xlsxExprRange:
		lv := e.evalExpr(node.left, sheetIdx, curRow, curCol)
		rv := e.evalExpr(node.right, sheetIdx, curRow, curCol)
		if lv.kind == xlsxValErr {
			return lv
		}
		if rv.kind == xlsxValErr {
			return rv
		}
		if lv.kind == xlsxValRef && rv.kind == xlsxValRef {
			r0 := min(lv.ref.startRow, rv.ref.startRow)
			c0 := min(lv.ref.startCol, rv.ref.startCol)
			r1 := max(lv.ref.endRow, rv.ref.endRow)
			c1 := max(lv.ref.endCol, rv.ref.endCol)
			return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: lv.ref.sheet, sheetSpan: lv.ref.sheetSpan, extLinkIdx: lv.ref.extLinkIdx, startRow: r0, startCol: c0, endRow: r1, endCol: c1}}
		}
		if node.left != nil && node.right != nil && node.left.kind == xlsxExprName && node.right.kind == xlsxExprName {
			if rng, ok := e.resolveLocalRef(sheetIdx, node.left.name+":"+node.right.name); ok {
				return xlsxFormulaValue{kind: xlsxValRef, ref: rng}
			}
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case xlsxExprIntersect:
		lv := e.evalExpr(node.left, sheetIdx, curRow, curCol)
		rv := e.evalExpr(node.right, sheetIdx, curRow, curCol)
		if lv.kind == xlsxValErr {
			return lv
		}
		if rv.kind == xlsxValErr {
			return rv
		}
		if lv.kind != xlsxValRef || rv.kind != xlsxValRef || lv.ref.sheet != rv.ref.sheet || lv.ref.extLinkIdx != rv.ref.extLinkIdx {
			return xlsxFormulaErrVal(xlsxErrNull)
		}
		r0 := max(lv.ref.startRow, rv.ref.startRow)
		c0 := max(lv.ref.startCol, rv.ref.startCol)
		r1 := min(lv.ref.endRow, rv.ref.endRow)
		c1 := min(lv.ref.endCol, rv.ref.endCol)
		if r0 > r1 || c0 > c1 {
			return xlsxFormulaErrVal(xlsxErrNull)
		}
		return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: lv.ref.sheet, extLinkIdx: lv.ref.extLinkIdx, startRow: r0, startCol: c0, endRow: r1, endCol: c1}}
	case xlsxExprUnion:
		var refs []xlsxCellRange
		for _, a := range node.args {
			v := e.evalExpr(a, sheetIdx, curRow, curCol)
			if v.kind == xlsxValErr {
				return v
			}
			if v.kind == xlsxValRef {
				refs = append(refs, v.ref)
			} else if v.kind == xlsxValRefList {
				refs = append(refs, v.refs...)
			} else {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
		}
		if len(refs) == 1 {
			return xlsxFormulaValue{kind: xlsxValRef, ref: refs[0]}
		}
		return xlsxFormulaValue{kind: xlsxValRefList, refs: refs}
	case xlsxExprImplicit:
		v := e.evalExpr(node.left, sheetIdx, curRow, curCol)
		if v.kind == xlsxValErr {
			return v
		}
		if v.kind == xlsxValRef {
			rng := v.ref
			if rng.startRow == rng.endRow && rng.startCol == rng.endCol {
				return v
			}
			if rng.startCol == rng.endCol {
				if curRow >= rng.startRow && curRow <= rng.endRow {
					return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, startRow: curRow, startCol: rng.startCol, endRow: curRow, endCol: rng.startCol}}
				}
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if rng.startRow == rng.endRow {
				if curCol >= rng.startCol && curCol <= rng.endCol {
					return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, startRow: rng.startRow, startCol: curCol, endRow: rng.startRow, endCol: curCol}}
				}
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if curRow >= rng.startRow && curRow <= rng.endRow && curCol >= rng.startCol && curCol <= rng.endCol {
				return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, startRow: curRow, startCol: curCol, endRow: curRow, endCol: curCol}}
			}
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if v.kind == xlsxValArray {
			if len(v.items) == 0 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			return e.derefScalar(v.items[0])
		}
		return v
	case xlsxExprSpill:
		base := e.evalExpr(node.left, sheetIdx, curRow, curCol)
		if base.kind == xlsxValErr {
			return base
		}
		if base.kind != xlsxValRef || base.ref.extLinkIdx > 0 {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		coord := xlsxCellCoord{sheet: base.ref.sheet, row: base.ref.startRow, col: base.ref.startCol}
		if sr, ok := e.spillRanges[coord]; ok {
			return xlsxFormulaValue{kind: xlsxValRef, ref: sr}
		}
		if coord.sheet < 0 || coord.sheet >= len(e.sheets) || e.sheets[coord.sheet] == nil {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		anchor := e.sheets[coord.sheet].Cell(coord.row, coord.col)
		if anchor.SpillRef != "" {
			if m, ok := xlsxParseRangeRef(anchor.SpillRef); ok {
				return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: coord.sheet, startRow: m.StartRow, startCol: m.StartCol, endRow: m.EndRow, endCol: m.EndCol}}
			}
		}
		if anchor.Formula == "" {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		raw := e.evalCellRaw(coord.sheet, coord.row, coord.col)
		if raw.kind == xlsxValErr {
			return raw
		}
		if raw.kind == xlsxValArray && raw.rows > 0 && raw.cols > 0 {
			sr := xlsxCellRange{sheet: coord.sheet, startRow: coord.row, startCol: coord.col, endRow: coord.row + raw.rows - 1, endCol: coord.col + raw.cols - 1}
			e.spillRanges[coord] = sr
			return xlsxFormulaValue{kind: xlsxValRef, ref: sr}
		}
		return base
	case xlsxExprUnary:
		raw := e.evalExpr(node.left, sheetIdx, curRow, curCol)
		if e.isMultiElementValue(raw) {
			mat, ec := e.expandToMatrix(raw)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			for r := range mat {
				for c := range mat[r] {
					cv := mat[r][c]
					if cv.kind == xlsxValErr {
						continue
					}
					n, nec := xlsxValToNumber(cv)
					if nec != "" {
						mat[r][c] = xlsxFormulaErrVal(nec)
					} else if node.op == "-" {
						mat[r][c] = xlsxFormulaNumVal(-n)
					} else {
						mat[r][c] = xlsxFormulaNumVal(n)
					}
				}
			}
			return xlsxMatrixToArrayValue(mat)
		}
		v := e.derefScalar(raw)
		if v.kind == xlsxValErr {
			return v
		}
		n, ec := xlsxValToNumber(v)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if node.op == "-" {
			return xlsxFormulaNumVal(-n)
		}
		return xlsxFormulaNumVal(n)
	case xlsxExprPercent:
		raw := e.evalExpr(node.left, sheetIdx, curRow, curCol)
		if e.isMultiElementValue(raw) {
			mat, ec := e.expandToMatrix(raw)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			for r := range mat {
				for c := range mat[r] {
					cv := mat[r][c]
					if cv.kind == xlsxValErr {
						continue
					}
					n, nec := xlsxValToNumber(cv)
					if nec != "" {
						mat[r][c] = xlsxFormulaErrVal(nec)
					} else {
						mat[r][c] = xlsxFormulaNumVal(n / 100.0)
					}
				}
			}
			return xlsxMatrixToArrayValue(mat)
		}
		v := e.derefScalar(raw)
		if v.kind == xlsxValErr {
			return v
		}
		n, ec := xlsxValToNumber(v)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(n / 100.0)
	case xlsxExprBinary:
		rawL := e.evalExpr(node.left, sheetIdx, curRow, curCol)
		rawR := e.evalExpr(node.right, sheetIdx, curRow, curCol)
		if e.isMultiElementValue(rawL) || e.isMultiElementValue(rawR) {
			return e.evalBinaryBroadcast(node.op, rawL, rawR)
		}
		lv := e.derefScalar(rawL)
		if lv.kind == xlsxValErr {
			return lv
		}
		rv := e.derefScalar(rawR)
		if rv.kind == xlsxValErr {
			return rv
		}
		return e.evalBinaryOp(node.op, lv, rv)
	case xlsxExprArray:
		items := make([]xlsxFormulaValue, len(node.args))
		for i, a := range node.args {
			items[i] = e.derefScalar(e.evalExpr(a, sheetIdx, curRow, curCol))
		}
		return xlsxFormulaValue{kind: xlsxValArray, rows: node.arrRows, cols: node.arrCols, items: items}
	case xlsxExprCall:
		if fnVal, ok := e.lookupEnv(node.name); ok && fnVal.kind == xlsxValLambda {
			return e.invokeLambda(fnVal, node.args, sheetIdx, curRow, curCol)
		}
		return e.evalFunction(node.name, node.args, sheetIdx, curRow, curCol)
	case xlsxExprInvoke:
		callee := e.evalExpr(node.left, sheetIdx, curRow, curCol)
		if callee.kind == xlsxValErr {
			return callee
		}
		if callee.kind != xlsxValLambda {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return e.invokeLambda(callee, node.args, sheetIdx, curRow, curCol)
	}
	return xlsxFormulaErrVal(xlsxErrValue)
}

// evalBinaryBroadcast 对包含引用区域或动态数组的二元表达式执行Excel广播逐元素运算
// 入参: op 二元运算符, rawL 左操作数原始公式值, rawR 右操作数原始公式值
// 返回: xlsxFormulaValue 逐元素广播运算后的数组或错误值
func (e *xlsxFormulaEval) evalBinaryBroadcast(op string, rawL, rawR xlsxFormulaValue) xlsxFormulaValue {
	mL, ec1 := e.expandToMatrix(rawL)
	if ec1 != "" {
		return xlsxFormulaErrVal(ec1)
	}
	mR, ec2 := e.expandToMatrix(rawR)
	if ec2 != "" {
		return xlsxFormulaErrVal(ec2)
	}
	rL, cL := len(mL), 0
	if rL > 0 {
		cL = len(mL[0])
	}
	rR, cR := len(mR), 0
	if rR > 0 {
		cR = len(mR[0])
	}
	if rL == 0 || cL == 0 || rR == 0 || cR == 0 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	outR := max(rL, rR)
	outC := max(cL, cR)
	mat := make([][]xlsxFormulaValue, outR)
	for r := 0; r < outR; r++ {
		row := make([]xlsxFormulaValue, outC)
		for c := 0; c < outC; c++ {
			lr, lc := r, c
			if rL == 1 {
				lr = 0
			}
			if cL == 1 {
				lc = 0
			}
			rr, rc := r, c
			if rR == 1 {
				rr = 0
			}
			if cR == 1 {
				rc = 0
			}
			if lr >= rL || lc >= cL || rr >= rR || rc >= cR {
				row[c] = xlsxFormulaErrVal(xlsxErrNA)
				continue
			}
			lv := mL[lr][lc]
			if lv.kind == xlsxValErr {
				row[c] = lv
				continue
			}
			rv := mR[rr][rc]
			if rv.kind == xlsxValErr {
				row[c] = rv
				continue
			}
			row[c] = e.evalBinaryOp(op, lv, rv)
		}
		mat[r] = row
	}
	return xlsxMatrixToArrayValue(mat)
}

// evalDefinedName 查找并求值工作簿或工作表级命名常量、命名区域或超级表结构化列引用
// 入参: name 命名标识符或结构化引用, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 命名定义求值结果
func (e *xlsxFormulaEval) evalDefinedName(name string, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if br := strings.IndexByte(name, '['); br > 0 && strings.HasSuffix(name, "]") {
		tblName := name[:br]
		colSpec := strings.Trim(name[br+1:len(name)-1], "[] ")
		for si, sh := range e.sheets {
			if sh == nil {
				continue
			}
			for _, tbl := range sh.Tables {
				if strings.EqualFold(tbl.Name, tblName) || strings.EqualFold(tbl.DisplayName, tblName) {
					dataStart := tbl.Ref.StartRow + tbl.HeaderRowCount
					dataEnd := tbl.Ref.EndRow - tbl.TotalsRowCount
					if dataEnd < dataStart {
						dataEnd = tbl.Ref.EndRow
					}
					for ci, cn := range tbl.Columns {
						if strings.EqualFold(cn, colSpec) {
							col := tbl.Ref.StartCol + ci
							return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: si, startRow: dataStart, startCol: col, endRow: dataEnd, endCol: col}}
						}
					}
					return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: si, startRow: dataStart, startCol: tbl.Ref.StartCol, endRow: dataEnd, endCol: tbl.Ref.EndCol}}
				}
			}
		}
	}
	var match *DefinedName
	for i := range e.definedNames {
		dn := &e.definedNames[i]
		if !strings.EqualFold(dn.Name, name) {
			continue
		}
		if dn.HasLocalID && dn.LocalSheetID == sheetIdx {
			match = dn
			break
		}
		if !dn.HasLocalID && match == nil {
			match = dn
		}
	}
	if match == nil || strings.TrimSpace(match.Formula) == "" {
		return xlsxFormulaErrVal(xlsxErrName)
	}
	e.depth++
	ast := e.parseCached(match.Formula)
	res := e.evalExpr(ast, sheetIdx, curRow, curCol)
	e.depth--
	return res
}

// evalBinaryOp 执行算术、文本连接与比较二元运算
// 入参: op 二元运算符, lv 左操作数标量值, rv 右操作数标量值
// 返回: xlsxFormulaValue 标量二元运算结果
func (e *xlsxFormulaEval) evalBinaryOp(op string, lv, rv xlsxFormulaValue) xlsxFormulaValue {
	switch op {
	case "&":
		return xlsxFormulaStrVal(xlsxValToString(lv) + xlsxValToString(rv))
	case "=", "<>", "<", "<=", ">", ">=":
		cmp, ec := xlsxCompareScalar(lv, rv)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		switch op {
		case "=":
			return xlsxFormulaBoolVal(cmp == 0)
		case "<>":
			return xlsxFormulaBoolVal(cmp != 0)
		case "<":
			return xlsxFormulaBoolVal(cmp < 0)
		case "<=":
			return xlsxFormulaBoolVal(cmp <= 0)
		case ">":
			return xlsxFormulaBoolVal(cmp > 0)
		case ">=":
			return xlsxFormulaBoolVal(cmp >= 0)
		}
	case "+", "-", "*", "/", "^":
		ln, ec1 := xlsxValToNumber(lv)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		rn, ec2 := xlsxValToNumber(rv)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		switch op {
		case "+":
			return xlsxFormulaNumVal(ln + rn)
		case "-":
			return xlsxFormulaNumVal(ln - rn)
		case "*":
			return xlsxFormulaNumVal(ln * rn)
		case "/":
			if rn == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(ln / rn)
		case "^":
			return xlsxFormulaNumVal(math.Pow(ln, rn))
		}
	}
	return xlsxFormulaErrVal(xlsxErrValue)
}

// collectNumbersOpt 展开参数列表收集参与聚合计算的数值，支持3D跨表、逗号并集、外部链接、过滤隐藏行与忽略错误值
// 入参: args 函数参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, skipHidden 是否跳过隐藏行, skipErrors 是否忽略错误值
// 返回: []float64 收集到的数值切片, string 未忽略的Excel错误码
func (e *xlsxFormulaEval) collectNumbersOpt(args []*xlsxExpr, sheetIdx, curRow, curCol int, skipHidden, skipErrors bool) ([]float64, string) {
	var nums []float64
	collectRef := func(rng xlsxCellRange) string {
		if rng.extLinkIdx > 0 {
			r0, c0, r1, c1 := rng.startRow, rng.startCol, rng.endRow, rng.endCol
			if r0 > r1 {
				r0, r1 = r1, r0
			}
			if c0 > c1 {
				c0, c1 = c1, c0
			}
			for r := r0; r <= r1; r++ {
				for c := c0; c <= c1; c++ {
					cv := e.evalRangeCell(rng, 0, r, c)
					if cv.kind == xlsxValErr {
						if skipErrors {
							continue
						}
						return cv.str
					}
					if cv.kind == xlsxValNum {
						nums = append(nums, cv.num)
					}
				}
			}
			return ""
		}
		for sOff := 0; sOff <= rng.sheetSpan; sOff++ {
			si := rng.sheet + sOff
			if si < 0 || si >= len(e.sheets) || e.sheets[si] == nil {
				if skipErrors {
					continue
				}
				return xlsxErrRef
			}
			sh := e.sheets[si]
			r0, c0, r1, c1 := e.clampRange(sh, rng)
			for r := r0; r <= r1; r++ {
				if skipHidden && sh.HiddenRows[r] {
					continue
				}
				for c := c0; c <= c1; c++ {
					cv := e.evalCell(si, r, c)
					if cv.kind == xlsxValErr {
						if skipErrors {
							continue
						}
						return cv.str
					}
					if cv.kind == xlsxValNum {
						nums = append(nums, cv.num)
					}
				}
			}
		}
		return ""
	}
	for _, arg := range args {
		v := e.evalExpr(arg, sheetIdx, curRow, curCol)
		switch v.kind {
		case xlsxValErr:
			if skipErrors {
				continue
			}
			return nil, v.str
		case xlsxValRef:
			if ec := collectRef(v.ref); ec != "" {
				return nil, ec
			}
		case xlsxValRefList:
			for _, rng := range v.refs {
				if ec := collectRef(rng); ec != "" {
					return nil, ec
				}
			}
		case xlsxValArray:
			for _, it := range v.items {
				if it.kind == xlsxValErr {
					if skipErrors {
						continue
					}
					return nil, it.str
				}
				if it.kind == xlsxValNum {
					nums = append(nums, it.num)
				}
			}
		case xlsxValEmpty:
		default:
			n, ec := xlsxValToNumber(v)
			if ec != "" {
				if skipErrors {
					continue
				}
				return nil, ec
			}
			nums = append(nums, n)
		}
	}
	return nums, ""
}

// collectNumbers 展开参数列表收集参与聚合计算的数值并支持过滤隐藏行或严格区域模式
// 入参: args 函数参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, skipHidden 是否跳过隐藏行
// 返回: []float64 收集到的数值切片, string 遇到的Excel错误码
func (e *xlsxFormulaEval) collectNumbers(args []*xlsxExpr, sheetIdx, curRow, curCol int, skipHidden bool) ([]float64, string) {
	return e.collectNumbersOpt(args, sheetIdx, curRow, curCol, skipHidden, false)
}

// evalFunction 分发并执行全部内置高频与Office365工作表函数
// 入参: rawName 原始函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 函数执行结果
func (e *xlsxFormulaEval) evalFunction(rawName string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	fn := strings.ToUpper(strings.TrimSpace(rawName))
	fn = strings.TrimPrefix(fn, "_XLFN.")
	fn = strings.TrimPrefix(fn, "_XLWS.")
	switch fn {
	case "TRUE":
		return xlsxFormulaBoolVal(true)
	case "FALSE":
		return xlsxFormulaBoolVal(false)
	case "NA":
		return xlsxFormulaErrVal(xlsxErrNA)
	case "PI":
		return xlsxFormulaNumVal(math.Pi)
	case "IF":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rawCond := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if e.isMultiElementValue(rawCond) {
			cMat, ec := e.expandToMatrix(rawCond)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			tVal := e.evalExpr(args[1], sheetIdx, curRow, curCol)
			tMat, ecT := e.expandToMatrix(tVal)
			var fMat [][]xlsxFormulaValue
			ecF := ""
			if len(args) >= 3 {
				fMat, ecF = e.expandToMatrix(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			} else {
				fMat = [][]xlsxFormulaValue{{xlsxFormulaBoolVal(false)}}
			}
			nR := len(cMat)
			nC := 0
			if nR > 0 {
				nC = len(cMat[0])
			}
			if len(tMat) > nR {
				nR = len(tMat)
			}
			if len(tMat) > 0 && len(tMat[0]) > nC {
				nC = len(tMat[0])
			}
			if len(fMat) > nR {
				nR = len(fMat)
			}
			if len(fMat) > 0 && len(fMat[0]) > nC {
				nC = len(fMat[0])
			}
			pickCell := func(m [][]xlsxFormulaValue, r, c int) xlsxFormulaValue {
				if len(m) == 0 || len(m[0]) == 0 {
					return xlsxFormulaErrVal(xlsxErrNA)
				}
				rr, cc := r, c
				if len(m) == 1 {
					rr = 0
				}
				if len(m[0]) == 1 {
					cc = 0
				}
				if rr >= len(m) || cc >= len(m[0]) {
					return xlsxFormulaErrVal(xlsxErrNA)
				}
				return m[rr][cc]
			}
			out := make([][]xlsxFormulaValue, nR)
			for r := 0; r < nR; r++ {
				row := make([]xlsxFormulaValue, nC)
				for c := 0; c < nC; c++ {
					cv := pickCell(cMat, r, c)
					if cv.kind == xlsxValErr {
						row[c] = cv
						continue
					}
					b, bec := xlsxValToBool(cv)
					if bec != "" {
						row[c] = xlsxFormulaErrVal(bec)
						continue
					}
					if b {
						if ecT != "" {
							row[c] = xlsxFormulaErrVal(ecT)
						} else {
							row[c] = pickCell(tMat, r, c)
						}
					} else {
						if ecF != "" {
							row[c] = xlsxFormulaErrVal(ecF)
						} else {
							row[c] = pickCell(fMat, r, c)
						}
					}
				}
				out[r] = row
			}
			return xlsxMatrixToArrayValue(out)
		}
		cv := e.derefScalar(rawCond)
		if cv.kind == xlsxValErr {
			return cv
		}
		cond, ec := xlsxValToBool(cv)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if cond {
			return e.evalExpr(args[1], sheetIdx, curRow, curCol)
		}
		if len(args) >= 3 {
			return e.evalExpr(args[2], sheetIdx, curRow, curCol)
		}
		return xlsxFormulaBoolVal(false)
	case "IFS":
		for i := 0; i+1 < len(args); i += 2 {
			cv := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
			if cv.kind == xlsxValErr {
				return cv
			}
			cond, ec := xlsxValToBool(cv)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			if cond {
				return e.evalExpr(args[i+1], sheetIdx, curRow, curCol)
			}
		}
		return xlsxFormulaErrVal(xlsxErrNA)
	case "SWITCH":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		target := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if target.kind == xlsxValErr {
			return target
		}
		i := 1
		for i+1 < len(args) {
			cand := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
			if cmp, ec := xlsxCompareScalar(target, cand); ec == "" && cmp == 0 {
				return e.evalExpr(args[i+1], sheetIdx, curRow, curCol)
			}
			i += 2
		}
		if i < len(args) {
			return e.evalExpr(args[i], sheetIdx, curRow, curCol)
		}
		return xlsxFormulaErrVal(xlsxErrNA)
	case "IFERROR":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		sc := e.derefScalar(v)
		if sc.kind == xlsxValErr {
			return e.evalExpr(args[1], sheetIdx, curRow, curCol)
		}
		return v
	case "IFNA":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		sc := e.derefScalar(v)
		if sc.kind == xlsxValErr && sc.str == xlsxErrNA {
			return e.evalExpr(args[1], sheetIdx, curRow, curCol)
		}
		return v
	case "AND", "OR", "XOR":
		return e.fnLogical(fn, args, sheetIdx, curRow, curCol)
	case "NOT":
		if len(args) != 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		b, ec := xlsxValToBool(v)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaBoolVal(!b)
	case "SUM":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		sum := 0.0
		for _, n := range nums {
			sum += n
		}
		return xlsxFormulaNumVal(sum)
	case "AVERAGE":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if len(nums) == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		sum := 0.0
		for _, n := range nums {
			sum += n
		}
		return xlsxFormulaNumVal(sum / float64(len(nums)))
	case "COUNT":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(float64(len(nums)))
	case "COUNTA":
		return e.fnCountA(args, sheetIdx, curRow, curCol, false)
	case "COUNTBLANK":
		return e.fnCountBlank(args, sheetIdx, curRow, curCol)
	case "MIN":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if len(nums) == 0 {
			return xlsxFormulaNumVal(0)
		}
		m := nums[0]
		for _, n := range nums[1:] {
			if n < m {
				m = n
			}
		}
		return xlsxFormulaNumVal(m)
	case "MAX":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if len(nums) == 0 {
			return xlsxFormulaNumVal(0)
		}
		m := nums[0]
		for _, n := range nums[1:] {
			if n > m {
				m = n
			}
		}
		return xlsxFormulaNumVal(m)
	case "MEDIAN":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if len(nums) == 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		sort.Float64s(nums)
		mid := len(nums) / 2
		if len(nums)%2 == 1 {
			return xlsxFormulaNumVal(nums[mid])
		}
		return xlsxFormulaNumVal((nums[mid-1] + nums[mid]) * 0.5)
	case "PRODUCT":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if len(nums) == 0 {
			return xlsxFormulaNumVal(0)
		}
		prod := 1.0
		for _, n := range nums {
			prod *= n
		}
		return xlsxFormulaNumVal(prod)
	case "SUMPRODUCT":
		return e.fnSumProduct(args, sheetIdx, curRow, curCol)
	case "SUBTOTAL":
		return e.fnSubtotal(args, sheetIdx, curRow, curCol)
	case "SUMIF", "AVERAGEIF", "COUNTIF":
		return e.fnSingleCondAgg(fn, args, sheetIdx, curRow, curCol)
	case "SUMIFS", "AVERAGEIFS", "COUNTIFS", "MAXIFS", "MINIFS":
		return e.fnMultiCondAgg(fn, args, sheetIdx, curRow, curCol)
	case "VLOOKUP":
		return e.fnVLookup(args, sheetIdx, curRow, curCol)
	case "HLOOKUP":
		return e.fnHLookup(args, sheetIdx, curRow, curCol)
	case "LOOKUP":
		return e.fnLookup(args, sheetIdx, curRow, curCol)
	case "XLOOKUP":
		return e.fnXLookup(args, sheetIdx, curRow, curCol)
	case "INDEX":
		return e.fnIndex(args, sheetIdx, curRow, curCol)
	case "MATCH":
		return e.fnMatch(args, sheetIdx, curRow, curCol)
	case "CHOOSE":
		return e.fnChoose(args, sheetIdx, curRow, curCol)
	case "OFFSET":
		return e.fnOffset(args, sheetIdx, curRow, curCol)
	case "INDIRECT":
		return e.fnIndirect(args, sheetIdx, curRow, curCol)
	case "ADDRESS":
		return e.fnAddress(args, sheetIdx, curRow, curCol)
	case "TRANSPOSE":
		return e.fnTranspose(args, sheetIdx, curRow, curCol)
	case "MMULT":
		return e.fnMMult(args, sheetIdx, curRow, curCol)
	case "ROW":
		if len(args) == 0 {
			return xlsxFormulaNumVal(float64(curRow + 1))
		}
		v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if v.kind == xlsxValRef {
			return xlsxFormulaNumVal(float64(v.ref.startRow + 1))
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case "COLUMN":
		if len(args) == 0 {
			return xlsxFormulaNumVal(float64(curCol + 1))
		}
		v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if v.kind == xlsxValRef {
			return xlsxFormulaNumVal(float64(v.ref.startCol + 1))
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case "ROWS":
		if len(args) != 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if v.kind == xlsxValRef {
			return xlsxFormulaNumVal(float64(v.ref.endRow - v.ref.startRow + 1))
		}
		if v.kind == xlsxValArray {
			return xlsxFormulaNumVal(float64(v.rows))
		}
		return xlsxFormulaNumVal(1)
	case "COLUMNS":
		if len(args) != 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if v.kind == xlsxValRef {
			return xlsxFormulaNumVal(float64(v.ref.endCol - v.ref.startCol + 1))
		}
		if v.kind == xlsxValArray {
			return xlsxFormulaNumVal(float64(v.cols))
		}
		return xlsxFormulaNumVal(1)
	case "HYPERLINK":
		if len(args) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if len(args) >= 2 {
			return e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
		}
		return e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	case "ROUND", "ROUNDUP", "ROUNDDOWN", "MROUND", "INT", "TRUNC", "ABS", "MOD", "POWER", "SQRT", "SIGN", "CEILING", "CEILING.MATH", "FLOOR", "FLOOR.MATH", "EXP", "LN", "LOG", "LOG10", "SIN", "COS", "TAN", "RAND", "RANDBETWEEN":
		return e.fnMath(fn, args, sheetIdx, curRow, curCol)
	case "CONCAT", "CONCATENATE", "TEXTJOIN", "LEFT", "RIGHT", "MID", "LEN", "FIND", "SEARCH", "TRIM", "CLEAN", "UPPER", "LOWER", "PROPER", "SUBSTITUTE", "REPLACE", "REPT", "TEXT", "VALUE", "NUMBERVALUE", "FIXED", "EXACT", "CHAR", "CODE", "T", "N":
		return e.fnText(fn, args, sheetIdx, curRow, curCol)
	case "ISBLANK", "ISNUMBER", "ISTEXT", "ISERROR", "ISERR", "ISNA", "ISLOGICAL", "ISFORMULA", "FORMULATEXT", "ERROR.TYPE":
		return e.fnInfo(fn, args, sheetIdx, curRow, curCol)
	case "DATE", "DATEVALUE", "TIMEVALUE", "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "TIME", "TODAY", "NOW", "WEEKDAY", "DATEDIF", "EOMONTH", "EDATE", "DAYS", "NETWORKDAYS", "NETWORKDAYS.INTL", "WORKDAY", "WORKDAY.INTL", "WEEKNUM", "ISOWEEKNUM", "YEARFRAC", "DAYS360":
		return e.fnDate(fn, args, sheetIdx, curRow, curCol)
	case "PMT", "PPMT", "IPMT", "PV", "FV", "NPV", "XNPV", "IRR", "XIRR", "RATE", "NPER", "SLN", "SYD", "DDB":
		return e.fnFinancial(fn, args, sheetIdx, curRow, curCol)
	case "RANK", "RANK.EQ", "RANK.AVG", "LARGE", "SMALL", "PERCENTILE", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC", "STDEV", "STDEV.S", "STDEV.P", "STDEVP", "VAR", "VAR.S", "VAR.P", "VARP", "AGGREGATE", "MODE", "MODE.SNGL", "CORREL", "SLOPE", "INTERCEPT", "FORECAST", "FORECAST.LINEAR":
		return e.fnStats(fn, args, sheetIdx, curRow, curCol)
	case "LET":
		return e.fnLet(args, sheetIdx, curRow, curCol)
	case "LAMBDA":
		return e.fnLambda(args)
	case "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY":
		return e.fnLambdaHelper(fn, args, sheetIdx, curRow, curCol)
	case "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE", "XMATCH", "VSTACK", "HSTACK", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "EXPAND", "RANDARRAY", "TEXTSPLIT", "TEXTBEFORE", "TEXTAFTER":
		return e.fnDynamicArray(fn, args, sheetIdx, curRow, curCol)
	case "REGEXTEST", "REGEXEXTRACT", "REGEXREPLACE":
		return e.fnRegex(fn, args, sheetIdx, curRow, curCol)
	default:
		return xlsxFormulaErrVal(xlsxErrName)
	}
}

// fnLogical 实现AND、OR与XOR逻辑聚合函数（支持3D引用与逗号并集）
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 逻辑聚合结果
func (e *xlsxFormulaEval) fnLogical(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	var vals []bool
	collectRef := func(rng xlsxCellRange) string {
		for sOff := 0; sOff <= rng.sheetSpan; sOff++ {
			if rng.extLinkIdx > 0 {
				for r := rng.startRow; r <= rng.endRow; r++ {
					for c := rng.startCol; c <= rng.endCol; c++ {
						cv := e.evalRangeCell(rng, 0, r, c)
						if cv.kind == xlsxValErr {
							return cv.str
						}
						if cv.kind == xlsxValBool {
							vals = append(vals, cv.bval)
						} else if cv.kind == xlsxValNum {
							vals = append(vals, cv.num != 0)
						}
					}
				}
				return ""
			}
			si := rng.sheet + sOff
			if si < 0 || si >= len(e.sheets) || e.sheets[si] == nil {
				return xlsxErrRef
			}
			sh := e.sheets[si]
			r0, c0, r1, c1 := e.clampRange(sh, rng)
			for r := r0; r <= r1; r++ {
				for c := c0; c <= c1; c++ {
					cv := e.evalCell(si, r, c)
					if cv.kind == xlsxValErr {
						return cv.str
					}
					if cv.kind == xlsxValBool {
						vals = append(vals, cv.bval)
					} else if cv.kind == xlsxValNum {
						vals = append(vals, cv.num != 0)
					}
				}
			}
		}
		return ""
	}
	for _, arg := range args {
		v := e.evalExpr(arg, sheetIdx, curRow, curCol)
		if v.kind == xlsxValErr {
			return v
		}
		if v.kind == xlsxValRef {
			if ec := collectRef(v.ref); ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			continue
		}
		if v.kind == xlsxValRefList {
			for _, rng := range v.refs {
				if ec := collectRef(rng); ec != "" {
					return xlsxFormulaErrVal(ec)
				}
			}
			continue
		}
		if v.kind == xlsxValArray {
			mat, ec := e.expandToMatrix(v)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			for _, row := range mat {
				for _, cv := range row {
					if cv.kind == xlsxValErr {
						return cv
					}
					if cv.kind == xlsxValBool {
						vals = append(vals, cv.bval)
					} else if cv.kind == xlsxValNum {
						vals = append(vals, cv.num != 0)
					}
				}
			}
			continue
		}
		b, ec := xlsxValToBool(v)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		vals = append(vals, b)
	}
	if len(vals) == 0 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	switch fn {
	case "AND":
		for _, b := range vals {
			if !b {
				return xlsxFormulaBoolVal(false)
			}
		}
		return xlsxFormulaBoolVal(true)
	case "OR":
		for _, b := range vals {
			if b {
				return xlsxFormulaBoolVal(true)
			}
		}
		return xlsxFormulaBoolVal(false)
	default:
		res := false
		for _, b := range vals {
			if b {
				res = !res
			}
		}
		return xlsxFormulaBoolVal(res)
	}
}

// fnCountA 统计所有非空单元格或参数数量（支持3D引用、并集与可选跳过隐藏行和错误值）
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, skipHidden 是否跳过隐藏行
// 返回: xlsxFormulaValue 非空计数公式值
func (e *xlsxFormulaEval) fnCountA(args []*xlsxExpr, sheetIdx, curRow, curCol int, skipHidden bool) xlsxFormulaValue {
	return e.fnCountAOpt(args, sheetIdx, curRow, curCol, skipHidden, false)
}

// fnCountAOpt 统计所有非空单元格或参数数量并支持过滤隐藏行与错误值
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, skipHidden 是否跳过隐藏行, skipErrors 是否跳过错误值
// 返回: xlsxFormulaValue 非空计数公式值
func (e *xlsxFormulaEval) fnCountAOpt(args []*xlsxExpr, sheetIdx, curRow, curCol int, skipHidden, skipErrors bool) xlsxFormulaValue {
	cnt := 0
	countRef := func(rng xlsxCellRange) string {
		for sOff := 0; sOff <= rng.sheetSpan; sOff++ {
			if rng.extLinkIdx > 0 {
				r0, c0, r1, c1 := rng.startRow, rng.startCol, rng.endRow, rng.endCol
				for r := r0; r <= r1; r++ {
					for c := c0; c <= c1; c++ {
						cv := e.evalRangeCell(rng, 0, r, c)
						if cv.kind == xlsxValEmpty {
							continue
						}
						if skipErrors && cv.kind == xlsxValErr {
							continue
						}
						cnt++
					}
				}
				return ""
			}
			si := rng.sheet + sOff
			if si < 0 || si >= len(e.sheets) || e.sheets[si] == nil {
				return xlsxErrRef
			}
			sh := e.sheets[si]
			r0, c0, r1, c1 := e.clampRange(sh, rng)
			for r := r0; r <= r1; r++ {
				if skipHidden && sh.HiddenRows[r] {
					continue
				}
				for c := c0; c <= c1; c++ {
					cv := e.evalCell(si, r, c)
					if cv.kind == xlsxValEmpty {
						continue
					}
					if skipErrors && cv.kind == xlsxValErr {
						continue
					}
					cnt++
				}
			}
		}
		return ""
	}
	for _, arg := range args {
		v := e.evalExpr(arg, sheetIdx, curRow, curCol)
		if v.kind == xlsxValRef {
			if ec := countRef(v.ref); ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			continue
		}
		if v.kind == xlsxValRefList {
			for _, rng := range v.refs {
				if ec := countRef(rng); ec != "" {
					return xlsxFormulaErrVal(ec)
				}
			}
			continue
		}
		if v.kind == xlsxValArray {
			for _, it := range v.items {
				if it.kind == xlsxValEmpty || (skipErrors && it.kind == xlsxValErr) {
					continue
				}
				cnt++
			}
			continue
		}
		if v.kind != xlsxValEmpty && !(skipErrors && v.kind == xlsxValErr) {
			cnt++
		}
	}
	return xlsxFormulaNumVal(float64(cnt))
}

// fnCountBlank 统计区域内空白单元格或空字符串单元格数量
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 空白计数公式值
func (e *xlsxFormulaEval) fnCountBlank(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) != 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
	if v.kind != xlsxValRef {
		sc := e.derefScalar(v)
		if sc.kind == xlsxValEmpty || (sc.kind == xlsxValStr && sc.str == "") {
			return xlsxFormulaNumVal(1)
		}
		return xlsxFormulaNumVal(0)
	}
	if v.ref.sheet < 0 || v.ref.sheet >= len(e.sheets) || e.sheets[v.ref.sheet] == nil {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	sh := e.sheets[v.ref.sheet]
	r0, c0, r1, c1 := e.clampRange(sh, v.ref)
	cnt := 0
	for r := r0; r <= r1; r++ {
		for c := c0; c <= c1; c++ {
			cv := e.evalCell(v.ref.sheet, r, c)
			if cv.kind == xlsxValEmpty || (cv.kind == xlsxValStr && cv.str == "") {
				cnt++
			}
		}
	}
	return xlsxFormulaNumVal(float64(cnt))
}

// fnSumProduct 计算多个等维数组对应元素乘积之和
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 乘积之和公式值
func (e *xlsxFormulaEval) fnSumProduct(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) == 0 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	mats := make([][][]xlsxFormulaValue, len(args))
	rows, cols := -1, -1
	for i, arg := range args {
		v := e.evalExpr(arg, sheetIdx, curRow, curCol)
		m, ec := e.expandToMatrix(v)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		mr := len(m)
		mc := 0
		if mr > 0 {
			mc = len(m[0])
		}
		if rows < 0 {
			rows, cols = mr, mc
		} else if mr != rows || mc != cols {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mats[i] = m
	}
	sum := 0.0
	for r := 0; r < rows; r++ {
		for c := 0; c < cols; c++ {
			prod := 1.0
			for i := range mats {
				cv := mats[i][r][c]
				if cv.kind == xlsxValErr {
					return cv
				}
				if cv.kind == xlsxValNum {
					prod *= cv.num
				} else {
					prod = 0
				}
			}
			sum += prod
		}
	}
	return xlsxFormulaNumVal(sum)
}

// fnSubtotal 实现SUBTOTAL(1..11与101..111隐藏行过滤)分组统计函数
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 分组统计公式值
func (e *xlsxFormulaEval) fnSubtotal(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 2 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	fv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	fnNumF, ec := xlsxValToNumber(fv)
	if ec != "" {
		return xlsxFormulaErrVal(ec)
	}
	fnNum := int(fnNumF)
	skipHidden := false
	if fnNum >= 101 && fnNum <= 111 {
		skipHidden = true
		fnNum -= 100
	}
	if fnNum < 1 || fnNum > 11 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	if fnNum == 3 {
		return e.fnCountA(args[1:], sheetIdx, curRow, curCol, skipHidden)
	}
	nums, ec2 := e.collectNumbers(args[1:], sheetIdx, curRow, curCol, skipHidden)
	if ec2 != "" {
		return xlsxFormulaErrVal(ec2)
	}
	switch fnNum {
	case 1:
		if len(nums) == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		s := 0.0
		for _, n := range nums {
			s += n
		}
		return xlsxFormulaNumVal(s / float64(len(nums)))
	case 2:
		return xlsxFormulaNumVal(float64(len(nums)))
	case 4:
		if len(nums) == 0 {
			return xlsxFormulaNumVal(0)
		}
		m := nums[0]
		for _, n := range nums[1:] {
			if n > m {
				m = n
			}
		}
		return xlsxFormulaNumVal(m)
	case 5:
		if len(nums) == 0 {
			return xlsxFormulaNumVal(0)
		}
		m := nums[0]
		for _, n := range nums[1:] {
			if n < m {
				m = n
			}
		}
		return xlsxFormulaNumVal(m)
	case 6:
		if len(nums) == 0 {
			return xlsxFormulaNumVal(0)
		}
		p := 1.0
		for _, n := range nums {
			p *= n
		}
		return xlsxFormulaNumVal(p)
	case 9:
		s := 0.0
		for _, n := range nums {
			s += n
		}
		return xlsxFormulaNumVal(s)
	case 7, 8, 10, 11:
		nLen := len(nums)
		if nLen == 0 || ((fnNum == 7 || fnNum == 10) && nLen < 2) {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		mean := 0.0
		for _, n := range nums {
			mean += n
		}
		mean /= float64(nLen)
		ss := 0.0
		for _, n := range nums {
			d := n - mean
			ss += d * d
		}
		denom := float64(nLen)
		if fnNum == 7 || fnNum == 10 {
			denom = float64(nLen - 1)
		}
		vr := ss / denom
		if fnNum == 7 || fnNum == 8 {
			return xlsxFormulaNumVal(math.Sqrt(vr))
		}
		return xlsxFormulaNumVal(vr)
	}
	return xlsxFormulaErrVal(xlsxErrValue)
}

// fnSingleCondAgg 实现SUMIF、AVERAGEIF与COUNTIF单条件聚合函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 单条件聚合结果
func (e *xlsxFormulaEval) fnSingleCondAgg(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 2 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	rngVal := e.evalExpr(args[0], sheetIdx, curRow, curCol)
	if rngVal.kind != xlsxValRef {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	critVal := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
	if critVal.kind == xlsxValErr {
		return critVal
	}
	sumRef := rngVal.ref
	if len(args) >= 3 && fn != "COUNTIF" {
		sv := e.evalExpr(args[2], sheetIdx, curRow, curCol)
		if sv.kind != xlsxValRef {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sumRef = sv.ref
	}
	if rngVal.ref.sheet < 0 || rngVal.ref.sheet >= len(e.sheets) || e.sheets[rngVal.ref.sheet] == nil {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	r0, c0, r1, c1 := e.clampRange(e.sheets[rngVal.ref.sheet], rngVal.ref)
	sum := 0.0
	cnt := 0
	for r := r0; r <= r1; r++ {
		for c := c0; c <= c1; c++ {
			cv := e.evalCell(rngVal.ref.sheet, r, c)
			if !xlsxMatchCriteria(cv, critVal) {
				continue
			}
			if fn == "COUNTIF" {
				cnt++
				continue
			}
			sv := e.evalCell(sumRef.sheet, sumRef.startRow+(r-r0), sumRef.startCol+(c-c0))
			if sv.kind == xlsxValNum {
				sum += sv.num
				cnt++
			}
		}
	}
	if fn == "COUNTIF" {
		return xlsxFormulaNumVal(float64(cnt))
	}
	if fn == "AVERAGEIF" {
		if cnt == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(sum / float64(cnt))
	}
	return xlsxFormulaNumVal(sum)
}

// fnMultiCondAgg 实现SUMIFS、AVERAGEIFS、COUNTIFS、MAXIFS与MINIFS多条件聚合函数（严格校验区域维度一致）
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 多条件聚合结果
func (e *xlsxFormulaEval) fnMultiCondAgg(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	var targetRef xlsxCellRange
	pairStart := 0
	if fn == "COUNTIFS" {
		if len(args) < 2 || len(args)%2 != 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v0 := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if v0.kind != xlsxValRef {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		targetRef = v0.ref
	} else {
		if len(args) < 3 || (len(args)-1)%2 != 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v0 := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if v0.kind != xlsxValRef {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		targetRef = v0.ref
		pairStart = 1
	}
	if targetRef.sheet < 0 || targetRef.sheet >= len(e.sheets) || e.sheets[targetRef.sheet] == nil {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	tRows := targetRef.endRow - targetRef.startRow + 1
	tCols := targetRef.endCol - targetRef.startCol + 1
	nPairs := (len(args) - pairStart) / 2
	critRefs := make([]xlsxCellRange, nPairs)
	critVals := make([]xlsxFormulaValue, nPairs)
	for i := 0; i < nPairs; i++ {
		rv := e.evalExpr(args[pairStart+i*2], sheetIdx, curRow, curCol)
		if rv.kind != xlsxValRef {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		cRows := rv.ref.endRow - rv.ref.startRow + 1
		cCols := rv.ref.endCol - rv.ref.startCol + 1
		if cRows != tRows || cCols != tCols {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		critRefs[i] = rv.ref
		critVals[i] = e.derefScalar(e.evalExpr(args[pairStart+i*2+1], sheetIdx, curRow, curCol))
		if critVals[i].kind == xlsxValErr {
			return critVals[i]
		}
	}
	r0, c0, r1, c1 := e.clampRange(e.sheets[targetRef.sheet], targetRef)
	sum := 0.0
	cnt := 0
	best := 0.0
	hasBest := false
	for r := r0; r <= r1; r++ {
		for c := c0; c <= c1; c++ {
			dr, dc := r-r0, c-c0
			matched := true
			for i := 0; i < nPairs; i++ {
				cv := e.evalRangeCell(critRefs[i], 0, critRefs[i].startRow+dr, critRefs[i].startCol+dc)
				if !xlsxMatchCriteria(cv, critVals[i]) {
					matched = false
					break
				}
			}
			if !matched {
				continue
			}
			if fn == "COUNTIFS" {
				cnt++
				continue
			}
			tv := e.evalRangeCell(targetRef, 0, r, c)
			if tv.kind == xlsxValNum {
				sum += tv.num
				cnt++
				if !hasBest {
					best = tv.num
					hasBest = true
				} else if fn == "MAXIFS" && tv.num > best {
					best = tv.num
				} else if fn == "MINIFS" && tv.num < best {
					best = tv.num
				}
			}
		}
	}
	switch fn {
	case "COUNTIFS":
		return xlsxFormulaNumVal(float64(cnt))
	case "AVERAGEIFS":
		if cnt == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(sum / float64(cnt))
	case "MAXIFS", "MINIFS":
		if !hasBest {
			return xlsxFormulaNumVal(0)
		}
		return xlsxFormulaNumVal(best)
	default:
		return xlsxFormulaNumVal(sum)
	}
}

// fnVLookup 实现VLOOKUP精确与有序近似纵向查找函数
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 查找命中的公式值或错误值
func (e *xlsxFormulaEval) fnVLookup(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 3 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	needle := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	if needle.kind == xlsxValErr {
		return needle
	}
	mat, ec := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
	if ec != "" {
		return xlsxFormulaErrVal(ec)
	}
	colIdxF, ec2 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol)))
	if ec2 != "" {
		return xlsxFormulaErrVal(ec2)
	}
	colIdx := int(colIdxF)
	if colIdx < 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	if len(mat) == 0 || colIdx > len(mat[0]) {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	approx := true
	if len(args) >= 4 {
		b, bec := xlsxValToBool(e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol)))
		if bec != "" {
			return xlsxFormulaErrVal(bec)
		}
		approx = b
	}
	if !approx {
		for r := 0; r < len(mat); r++ {
			cand := mat[r][0]
			if needle.kind == xlsxValStr && strings.ContainsAny(needle.str, "*?~") {
				if cand.kind == xlsxValStr && xlsxWildcardMatch(needle.str, cand.str) {
					return mat[r][colIdx-1]
				}
			} else if cmp, cec := xlsxCompareScalar(cand, needle); cec == "" && cmp == 0 {
				return mat[r][colIdx-1]
			}
		}
		return xlsxFormulaErrVal(xlsxErrNA)
	}
	colVec := make([]xlsxFormulaValue, len(mat))
	for r := range mat {
		colVec[r] = mat[r][0]
	}
	if bestRow := xlsxApproxLookupOrdered(colVec, needle, true); bestRow >= 0 {
		return mat[bestRow][colIdx-1]
	}
	return xlsxFormulaErrVal(xlsxErrNA)
}

// fnHLookup 实现HLOOKUP精确与有序近似横向查找函数
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 查找命中的公式值或错误值
func (e *xlsxFormulaEval) fnHLookup(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 3 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	needle := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	if needle.kind == xlsxValErr {
		return needle
	}
	mat, ec := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
	if ec != "" {
		return xlsxFormulaErrVal(ec)
	}
	rowIdxF, ec2 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol)))
	if ec2 != "" {
		return xlsxFormulaErrVal(ec2)
	}
	rowIdx := int(rowIdxF)
	if rowIdx < 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	if rowIdx > len(mat) || len(mat[0]) == 0 {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	approx := true
	if len(args) >= 4 {
		b, bec := xlsxValToBool(e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol)))
		if bec != "" {
			return xlsxFormulaErrVal(bec)
		}
		approx = b
	}
	if !approx {
		for c := 0; c < len(mat[0]); c++ {
			cand := mat[0][c]
			if needle.kind == xlsxValStr && strings.ContainsAny(needle.str, "*?~") {
				if cand.kind == xlsxValStr && xlsxWildcardMatch(needle.str, cand.str) {
					return mat[rowIdx-1][c]
				}
			} else if cmp, cec := xlsxCompareScalar(cand, needle); cec == "" && cmp == 0 {
				return mat[rowIdx-1][c]
			}
		}
		return xlsxFormulaErrVal(xlsxErrNA)
	}
	if bestCol := xlsxApproxLookupOrdered(mat[0], needle, true); bestCol >= 0 {
		return mat[rowIdx-1][bestCol]
	}
	return xlsxFormulaErrVal(xlsxErrNA)
}

// fnXLookup 实现XLOOKUP双向查找、2D多列/多行数组溢出返回与二分查找(search_mode=2/-2)
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 查找命中的标量、数组或错误值
func (e *xlsxFormulaEval) fnXLookup(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 3 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	needle := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	if needle.kind == xlsxValErr {
		return needle
	}
	lMat, ec1 := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
	if ec1 != "" {
		return xlsxFormulaErrVal(ec1)
	}
	rMat, ec2 := e.expandToMatrix(e.evalExpr(args[2], sheetIdx, curRow, curCol))
	if ec2 != "" {
		return xlsxFormulaErrVal(ec2)
	}
	if len(lMat) == 0 || len(lMat[0]) == 0 || len(rMat) == 0 || len(rMat[0]) == 0 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	if len(lMat) > 1 && len(lMat[0]) > 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	vertical := len(lMat[0]) == 1 && (len(lMat) > 1 || len(rMat) == 1)
	var lVec []xlsxFormulaValue
	if vertical {
		if len(rMat) != len(lMat) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		lVec = make([]xlsxFormulaValue, len(lMat))
		for r := range lMat {
			lVec[r] = lMat[r][0]
		}
	} else {
		if len(rMat[0]) != len(lMat[0]) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		lVec = lMat[0]
	}
	matchMode := 0
	if len(args) >= 5 {
		mv := e.derefScalar(e.evalExpr(args[4], sheetIdx, curRow, curCol))
		if mv.kind != xlsxValEmpty {
			mf, mec := xlsxValToNumber(mv)
			if mec != "" {
				return xlsxFormulaErrVal(mec)
			}
			matchMode = int(mf)
		}
	}
	searchMode := 1
	if len(args) >= 6 {
		sv := e.derefScalar(e.evalExpr(args[5], sheetIdx, curRow, curCol))
		if sv.kind != xlsxValEmpty {
			sf, sec := xlsxValToNumber(sv)
			if sec != "" {
				return xlsxFormulaErrVal(sec)
			}
			searchMode = int(sf)
		}
	}
	returnAt := func(idx int) xlsxFormulaValue {
		if vertical {
			row := rMat[idx]
			if len(row) == 1 {
				return row[0]
			}
			items := make([]xlsxFormulaValue, len(row))
			copy(items, row)
			return xlsxFormulaValue{kind: xlsxValArray, rows: 1, cols: len(row), items: items}
		}
		if len(rMat) == 1 {
			return rMat[0][idx]
		}
		items := make([]xlsxFormulaValue, len(rMat))
		for r := range rMat {
			items[r] = rMat[r][idx]
		}
		return xlsxFormulaValue{kind: xlsxValArray, rows: len(rMat), cols: 1, items: items}
	}
	hitIdx := -1
	if searchMode == 2 || searchMode == -2 {
		if matchMode == 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		hitIdx = xlsxBinarySearchVec(lVec, needle, matchMode, searchMode == 2)
	} else {
		start, end, step := 0, len(lVec), 1
		if searchMode == -1 {
			start, end, step = len(lVec)-1, -1, -1
		}
		bestIdx := -1
		var bestVal xlsxFormulaValue
		for i := start; i != end; i += step {
			cand := lVec[i]
			if matchMode == 2 && needle.kind == xlsxValStr {
				if cand.kind == xlsxValStr && xlsxWildcardMatch(needle.str, cand.str) {
					hitIdx = i
					break
				}
				continue
			}
			cmp, cec := xlsxCompareScalar(cand, needle)
			if cec != "" {
				continue
			}
			if cmp == 0 {
				hitIdx = i
				break
			}
			if matchMode == -1 && cmp < 0 && cand.kind == needle.kind {
				if bestIdx < 0 {
					bestIdx, bestVal = i, cand
				} else if c2, _ := xlsxCompareScalar(cand, bestVal); c2 > 0 {
					bestIdx, bestVal = i, cand
				}
			} else if matchMode == 1 && cmp > 0 && cand.kind == needle.kind {
				if bestIdx < 0 {
					bestIdx, bestVal = i, cand
				} else if c2, _ := xlsxCompareScalar(cand, bestVal); c2 < 0 {
					bestIdx, bestVal = i, cand
				}
			}
		}
		if hitIdx < 0 {
			hitIdx = bestIdx
		}
	}
	if hitIdx >= 0 {
		return returnAt(hitIdx)
	}
	if len(args) >= 4 {
		nf := e.evalExpr(args[3], sheetIdx, curRow, curCol)
		if nf.kind != xlsxValEmpty {
			return nf
		}
	}
	return xlsxFormulaErrVal(xlsxErrNA)
}

// fnIndex 实现INDEX二维区域、多区域并集(area_num)与单维向量按行列索引取值或切片引用
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 索引得到的引用、标量或错误值
func (e *xlsxFormulaEval) fnIndex(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 2 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	base := e.evalExpr(args[0], sheetIdx, curRow, curCol)
	if base.kind == xlsxValRefList {
		areaNum := 1
		if len(args) >= 4 {
			av := e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol))
			if av.kind != xlsxValEmpty {
				af, aec := xlsxValToNumber(av)
				if aec != "" {
					return xlsxFormulaErrVal(aec)
				}
				areaNum = int(af)
			}
		}
		if areaNum < 1 || areaNum > len(base.refs) {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		base = xlsxFormulaValue{kind: xlsxValRef, ref: base.refs[areaNum-1]}
	}
	rVal := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
	rNum := 0
	if rVal.kind != xlsxValEmpty {
		rf, ec := xlsxValToNumber(rVal)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		rNum = int(rf)
	}
	cNum := 0
	hasCol := false
	if len(args) >= 3 {
		cVal := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
		if cVal.kind != xlsxValEmpty {
			cf, ec := xlsxValToNumber(cVal)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			cNum = int(cf)
			hasCol = true
		}
	}
	if base.kind == xlsxValRef {
		rng := base.ref
		nRows := rng.endRow - rng.startRow + 1
		nCols := rng.endCol - rng.startCol + 1
		if !hasCol && nRows == 1 && rNum > 0 {
			cNum = rNum
			rNum = 1
		} else if !hasCol && nCols == 1 {
			cNum = 1
		}
		if rNum < 0 || cNum < 0 || rNum > nRows || cNum > nCols {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		if rNum == 0 && cNum == 0 {
			return base
		}
		if rNum == 0 {
			return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, startRow: rng.startRow, startCol: rng.startCol + cNum - 1, endRow: rng.endRow, endCol: rng.startCol + cNum - 1}}
		}
		if cNum == 0 {
			return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, startRow: rng.startRow + rNum - 1, startCol: rng.startCol, endRow: rng.startRow + rNum - 1, endCol: rng.endCol}}
		}
		return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, startRow: rng.startRow + rNum - 1, startCol: rng.startCol + cNum - 1, endRow: rng.startRow + rNum - 1, endCol: rng.startCol + cNum - 1}}
	}
	mat, ec := e.expandToMatrix(base)
	if ec != "" {
		return xlsxFormulaErrVal(ec)
	}
	if len(mat) == 0 {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	if !hasCol && len(mat) == 1 && rNum > 0 {
		cNum = rNum
		rNum = 1
	} else if !hasCol {
		cNum = 1
	}
	if rNum == 0 && cNum > 0 && cNum <= len(mat[0]) {
		colOut := make([][]xlsxFormulaValue, len(mat))
		for r := range mat {
			colOut[r] = []xlsxFormulaValue{mat[r][cNum-1]}
		}
		return xlsxMatrixToArrayValue(colOut)
	}
	if cNum == 0 && rNum > 0 && rNum <= len(mat) {
		return xlsxMatrixToArrayValue([][]xlsxFormulaValue{mat[rNum-1]})
	}
	if rNum < 1 || rNum > len(mat) || cNum < 1 || cNum > len(mat[0]) {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	return mat[rNum-1][cNum-1]
}

// fnMatch 实现MATCH精确(0)、有序升序(1)与有序降序(-1)一维位置查找函数
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 1基匹配位置或#N/A错误值
func (e *xlsxFormulaEval) fnMatch(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 2 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	needle := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	if needle.kind == xlsxValErr {
		return needle
	}
	mat, ec := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
	if ec != "" {
		return xlsxFormulaErrVal(ec)
	}
	var vec []xlsxFormulaValue
	if len(mat) == 1 {
		vec = mat[0]
	} else {
		for _, r := range mat {
			if len(r) > 0 {
				vec = append(vec, r[0])
			}
		}
	}
	matchType := 1
	if len(args) >= 3 {
		mf, mec := xlsxValToNumber(e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol)))
		if mec != "" {
			return xlsxFormulaErrVal(mec)
		}
		matchType = int(mf)
	}
	if matchType == 0 {
		for i, cand := range vec {
			if needle.kind == xlsxValStr && strings.ContainsAny(needle.str, "*?~") {
				if cand.kind == xlsxValStr && xlsxWildcardMatch(needle.str, cand.str) {
					return xlsxFormulaNumVal(float64(i + 1))
				}
			} else if cmp, cec := xlsxCompareScalar(cand, needle); cec == "" && cmp == 0 {
				return xlsxFormulaNumVal(float64(i + 1))
			}
		}
		return xlsxFormulaErrVal(xlsxErrNA)
	}
	if idx := xlsxApproxLookupOrdered(vec, needle, matchType > 0); idx >= 0 {
		return xlsxFormulaNumVal(float64(idx + 1))
	}
	return xlsxFormulaErrVal(xlsxErrNA)
}

// fnChoose 实现CHOOSE按1基索引惰性选择对应候选表达式
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 选中候选表达式求值结果
func (e *xlsxFormulaEval) fnChoose(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 2 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	idxF, ec := xlsxValToNumber(e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol)))
	if ec != "" {
		return xlsxFormulaErrVal(ec)
	}
	idx := int(idxF)
	if idx < 1 || idx >= len(args) {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	return e.evalExpr(args[idx], sheetIdx, curRow, curCol)
}

// fnOffset 实现OFFSET动态偏移区域引用函数
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 偏移后的单元格区域引用或错误值
func (e *xlsxFormulaEval) fnOffset(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 3 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	base := e.evalExpr(args[0], sheetIdx, curRow, curCol)
	if base.kind != xlsxValRef {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	drF, ec1 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol)))
	if ec1 != "" {
		return xlsxFormulaErrVal(ec1)
	}
	dcF, ec2 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol)))
	if ec2 != "" {
		return xlsxFormulaErrVal(ec2)
	}
	h := base.ref.endRow - base.ref.startRow + 1
	w := base.ref.endCol - base.ref.startCol + 1
	if len(args) >= 4 {
		hv := e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol))
		if hv.kind != xlsxValEmpty {
			hf, hec := xlsxValToNumber(hv)
			if hec != "" {
				return xlsxFormulaErrVal(hec)
			}
			h = int(hf)
		}
	}
	if len(args) >= 5 {
		wv := e.derefScalar(e.evalExpr(args[4], sheetIdx, curRow, curCol))
		if wv.kind != xlsxValEmpty {
			wf, wec := xlsxValToNumber(wv)
			if wec != "" {
				return xlsxFormulaErrVal(wec)
			}
			w = int(wf)
		}
	}
	r0 := base.ref.startRow + int(drF)
	c0 := base.ref.startCol + int(dcF)
	r1 := r0 + h - 1
	c1 := c0 + w - 1
	if h < 1 || w < 1 || r0 < 0 || c0 < 0 || r1 > xlsxMaxRowIdx || c1 > xlsxMaxColIdx {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: base.ref.sheet, startRow: r0, startCol: c0, endRow: r1, endCol: c1}}
}

// fnIndirect 实现INDIRECT文本引用动态解析函数
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 解析得到的单元格区域引用或错误值
func (e *xlsxFormulaEval) fnIndirect(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	sv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	if sv.kind == xlsxValErr {
		return sv
	}
	refStr := strings.TrimSpace(xlsxValToString(sv))
	if rng, ok := e.resolveRefString(sheetIdx, refStr); ok {
		return xlsxFormulaValue{kind: xlsxValRef, ref: rng}
	}
	return e.evalDefinedName(refStr, sheetIdx, curRow, curCol)
}

// fnMath 实现全部常用数学与舍入工作表函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 数学函数计算结果
func (e *xlsxFormulaEval) fnMath(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	numArg := func(i int) (float64, string) {
		if i >= len(args) {
			return 0, xlsxErrValue
		}
		return xlsxValToNumber(e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol)))
	}
	switch fn {
	case "ABS":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Abs(v))
	case "INT":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Floor(v))
	case "TRUNC":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		d := 0
		if len(args) >= 2 {
			df, ec2 := numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
			d = int(df)
		}
		return xlsxFormulaNumVal(xlsxRoundTowardZero(v, d))
	case "ROUND":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		d, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		return xlsxFormulaNumVal(xlsxRoundHalfAwayFromZero(v, int(d)))
	case "ROUNDUP":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		d, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		return xlsxFormulaNumVal(xlsxRoundAwayFromZero(v, int(d)))
	case "ROUNDDOWN":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		d, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		return xlsxFormulaNumVal(xlsxRoundTowardZero(v, int(d)))
	case "MOD":
		a, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		b, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if b == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(a - b*math.Floor(a/b))
	case "POWER":
		a, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		b, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		return xlsxFormulaNumVal(math.Pow(a, b))
	case "SQRT":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Sqrt(v))
	case "SIGN":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v > 0 {
			return xlsxFormulaNumVal(1)
		}
		if v < 0 {
			return xlsxFormulaNumVal(-1)
		}
		return xlsxFormulaNumVal(0)
	case "CEILING", "CEILING.MATH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		sig := 1.0
		if len(args) >= 2 {
			sf, ec2 := numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
			sig = sf
		}
		if sig == 0 {
			return xlsxFormulaNumVal(0)
		}
		if fn == "CEILING" && v > 0 && sig < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Ceil(v/sig-1e-12) * sig)
	case "FLOOR", "FLOOR.MATH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		sig := 1.0
		if len(args) >= 2 {
			sf, ec2 := numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
			sig = sf
		}
		if sig == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		if fn == "FLOOR" && v > 0 && sig < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Floor(v/sig+1e-12) * sig)
	case "EXP":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Exp(v))
	case "LN":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Log(v))
	case "LOG10":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Log10(v))
	case "LOG":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		base := 10.0
		if len(args) >= 2 {
			bf, ec2 := numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
			base = bf
		}
		if v <= 0 || base <= 0 || base == 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Log(v) / math.Log(base))
	case "SIN":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Sin(v))
	case "COS":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Cos(v))
	case "TAN":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Tan(v))
	case "MROUND":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		mult, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if mult == 0 {
			return xlsxFormulaNumVal(0)
		}
		if (v > 0 && mult < 0) || (v < 0 && mult > 0) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Round(v/mult) * mult)
	case "RAND":
		return xlsxFormulaNumVal(rand.Float64())
	case "RANDBETWEEN":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		loF, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		hiF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		lo := int64(math.Ceil(loF))
		hi := int64(math.Floor(hiF))
		if lo > hi {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(float64(lo + rand.Int64N(hi-lo+1)))
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnText 实现全部高频文本连接、截取、检索、替换与格式化函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 文本函数计算结果
func (e *xlsxFormulaEval) fnText(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	strArg := func(i int) (string, string) {
		if i >= len(args) {
			return "", xlsxErrValue
		}
		v := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
		if v.kind == xlsxValErr {
			return "", v.str
		}
		return xlsxValToString(v), ""
	}
	numArg := func(i int) (float64, string) {
		if i >= len(args) {
			return 0, xlsxErrValue
		}
		return xlsxValToNumber(e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol)))
	}
	switch fn {
	case "CONCAT", "CONCATENATE":
		var sb strings.Builder
		for _, arg := range args {
			v := e.evalExpr(arg, sheetIdx, curRow, curCol)
			if v.kind == xlsxValErr {
				return v
			}
			if fn == "CONCAT" && (v.kind == xlsxValRef || v.kind == xlsxValArray) {
				mat, ec := e.expandToMatrix(v)
				if ec != "" {
					return xlsxFormulaErrVal(ec)
				}
				for _, row := range mat {
					for _, cv := range row {
						if cv.kind == xlsxValErr {
							return cv
						}
						sb.WriteString(xlsxValToString(cv))
					}
				}
				continue
			}
			sc := e.derefScalar(v)
			if sc.kind == xlsxValErr {
				return sc
			}
			sb.WriteString(xlsxValToString(sc))
		}
		return xlsxFormulaStrVal(sb.String())
	case "TEXTJOIN":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		delim, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		ignEmpty, ec2 := xlsxValToBool(e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol)))
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		var parts []string
		for _, arg := range args[2:] {
			v := e.evalExpr(arg, sheetIdx, curRow, curCol)
			mat, ec := e.expandToMatrix(v)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			for _, row := range mat {
				for _, cv := range row {
					if cv.kind == xlsxValErr {
						return cv
					}
					ts := xlsxValToString(cv)
					if ignEmpty && ts == "" {
						continue
					}
					parts = append(parts, ts)
				}
			}
		}
		return xlsxFormulaStrVal(strings.Join(parts, delim))
	case "LEFT":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		cnt := 1
		if len(args) >= 2 {
			cf, ec2 := numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
			cnt = int(cf)
		}
		if cnt < 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rs := []rune(s)
		if cnt > len(rs) {
			cnt = len(rs)
		}
		return xlsxFormulaStrVal(string(rs[:cnt]))
	case "RIGHT":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		cnt := 1
		if len(args) >= 2 {
			cf, ec2 := numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
			cnt = int(cf)
		}
		if cnt < 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rs := []rune(s)
		if cnt > len(rs) {
			cnt = len(rs)
		}
		return xlsxFormulaStrVal(string(rs[len(rs)-cnt:]))
	case "MID":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		startF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		lenF, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		st, ln := int(startF), int(lenF)
		if st < 1 || ln < 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rs := []rune(s)
		if st-1 >= len(rs) || ln == 0 {
			return xlsxFormulaStrVal("")
		}
		end := st - 1 + ln
		if end > len(rs) {
			end = len(rs)
		}
		return xlsxFormulaStrVal(string(rs[st-1 : end]))
	case "LEN":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(float64(len([]rune(s))))
	case "FIND", "SEARCH":
		needle, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		hay, ec2 := strArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		startPos := 1
		if len(args) >= 3 {
			sf, ec3 := numArg(2)
			if ec3 != "" {
				return xlsxFormulaErrVal(ec3)
			}
			startPos = int(sf)
		}
		hr := []rune(hay)
		if startPos < 1 || startPos > len(hr)+1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if needle == "" {
			return xlsxFormulaNumVal(float64(startPos))
		}
		sub := string(hr[startPos-1:])
		if fn == "FIND" {
			idx := strings.Index(sub, needle)
			if idx < 0 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			return xlsxFormulaNumVal(float64(startPos + len([]rune(sub[:idx]))))
		}
		if strings.ContainsAny(needle, "*?~") {
			subRunes := []rune(strings.ToLower(sub))
			patRunes := []rune(strings.ToLower(needle))
			for pos := 0; pos <= len(subRunes); pos++ {
				for end := pos; end <= len(subRunes); end++ {
					if xlsxWildcardMatchRunes(patRunes, subRunes[pos:end], 0, 0) {
						return xlsxFormulaNumVal(float64(startPos + pos))
					}
				}
			}
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		lowSub := strings.ToLower(sub)
		lowNeedle := strings.ToLower(needle)
		idx := strings.Index(lowSub, lowNeedle)
		if idx < 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return xlsxFormulaNumVal(float64(startPos + len([]rune(lowSub[:idx]))))
	case "TRIM":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaStrVal(strings.Join(strings.Fields(s), " "))
	case "CLEAN":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		var sb strings.Builder
		sb.Grow(len(s))
		for _, r := range s {
			if r >= 32 {
				sb.WriteRune(r)
			}
		}
		return xlsxFormulaStrVal(sb.String())
	case "UPPER":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaStrVal(strings.ToUpper(s))
	case "LOWER":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaStrVal(strings.ToLower(s))
	case "PROPER":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaStrVal(xlsxProperCase(s))
	case "SUBSTITUTE":
		s, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		oldS, ec2 := strArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		newS, ec3 := strArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		if oldS == "" {
			return xlsxFormulaStrVal(s)
		}
		if len(args) < 4 {
			return xlsxFormulaStrVal(strings.ReplaceAll(s, oldS, newS))
		}
		instF, ec4 := numArg(3)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		inst := int(instF)
		if inst < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		pos := 0
		for k := 1; ; k++ {
			idx := strings.Index(s[pos:], oldS)
			if idx < 0 {
				return xlsxFormulaStrVal(s)
			}
			absIdx := pos + idx
			if k == inst {
				return xlsxFormulaStrVal(s[:absIdx] + newS + s[absIdx+len(oldS):])
			}
			pos = absIdx + len(oldS)
		}
	case "REPLACE":
		s, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		stF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		cntF, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		newS, ec4 := strArg(3)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		st, cnt := int(stF), int(cntF)
		if st < 1 || cnt < 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rs := []rune(s)
		p0 := min(st-1, len(rs))
		p1 := min(p0+cnt, len(rs))
		return xlsxFormulaStrVal(string(rs[:p0]) + newS + string(rs[p1:]))
	case "REPT":
		s, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		cntF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		cnt := int(cntF)
		if cnt < 0 || cnt*len(s) > 32767 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return xlsxFormulaStrVal(strings.Repeat(s, cnt))
	case "TEXT":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if v.kind == xlsxValErr {
			return v
		}
		fmtCode, ec := strArg(1)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v.kind == xlsxValStr {
			if fv, err := strconv.ParseFloat(strings.TrimSpace(v.str), 64); err == nil {
				return xlsxFormulaStrVal(xlsxFormatNumberFull(fv, 0, fmtCode, e.date1904, nil).text)
			}
			return xlsxFormulaStrVal(xlsxFormatTextValue(v.str, fmtCode, nil).text)
		}
		n, nec := xlsxValToNumber(v)
		if nec != "" {
			return xlsxFormulaStrVal(xlsxFormatTextValue(xlsxValToString(v), fmtCode, nil).text)
		}
		return xlsxFormulaStrVal(xlsxFormatNumberFull(n, 0, fmtCode, e.date1904, nil).text)
	case "VALUE":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		n, nec := xlsxValToNumber(xlsxFormulaStrVal(s))
		if nec != "" {
			return xlsxFormulaErrVal(nec)
		}
		return xlsxFormulaNumVal(n)
	case "NUMBERVALUE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		raw, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		decSep := "."
		grpSep := ","
		if len(args) >= 2 {
			d, decErr := strArg(1)
			if decErr != "" {
				return xlsxFormulaErrVal(decErr)
			}
			if d != "" {
				decSep = string([]rune(d)[0])
			}
		}
		if len(args) >= 3 {
			g, grpErr := strArg(2)
			if grpErr != "" {
				return xlsxFormulaErrVal(grpErr)
			}
			if g != "" {
				grpSep = string([]rune(g)[0])
			}
		}
		if decSep == grpSep {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		cleaned := strings.Map(func(r rune) rune {
			if unicode.IsSpace(r) {
				return -1
			}
			return r
		}, raw)
		if cleaned == "" {
			return xlsxFormulaNumVal(0)
		}
		pctCount := 0
		for strings.HasSuffix(cleaned, "%") {
			pctCount++
			cleaned = cleaned[:len(cleaned)-1]
		}
		decIdx := strings.Index(cleaned, decSep)
		if decIdx >= 0 && strings.Contains(cleaned[decIdx+len(decSep):], decSep) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if decIdx >= 0 && grpSep != "" && strings.Contains(cleaned[decIdx+len(decSep):], grpSep) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if grpSep != "" {
			if decIdx >= 0 {
				cleaned = strings.ReplaceAll(cleaned[:decIdx], grpSep, "") + "." + cleaned[decIdx+len(decSep):]
			} else {
				cleaned = strings.ReplaceAll(cleaned, grpSep, "")
			}
		} else if decIdx >= 0 {
			cleaned = cleaned[:decIdx] + "." + cleaned[decIdx+len(decSep):]
		}
		fv, err := strconv.ParseFloat(cleaned, 64)
		if err != nil {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		for i := 0; i < pctCount; i++ {
			fv /= 100.0
		}
		return xlsxFormulaNumVal(fv)
	case "FIXED":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		num, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		dec := 2
		if len(args) >= 2 {
			dv := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if dv.kind != xlsxValEmpty {
				df, ec2 := xlsxValToNumber(dv)
				if ec2 != "" {
					return xlsxFormulaErrVal(ec2)
				}
				dec = int(math.Trunc(df))
			}
		}
		noCommas := false
		if len(args) >= 3 {
			bv := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			if bv.kind != xlsxValEmpty {
				b, ec3 := xlsxValToBool(bv)
				if ec3 != "" {
					return xlsxFormulaErrVal(ec3)
				}
				noCommas = b
			}
		}
		rounded := xlsxRoundHalfAwayFromZero(num, dec)
		neg := rounded < 0
		absV := math.Abs(rounded)
		prec := max(0, dec)
		str := strconv.FormatFloat(absV, 'f', prec, 64)
		intPart := str
		fracPart := ""
		if dot := strings.IndexByte(str, '.'); dot >= 0 {
			intPart = str[:dot]
			fracPart = str[dot:]
		}
		if !noCommas {
			intPart = xlsxInsertCommas(intPart)
		}
		if neg && absV != 0 {
			intPart = "-" + intPart
		}
		return xlsxFormulaStrVal(intPart + fracPart)
	case "EXACT":
		a, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		b, ec2 := strArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		return xlsxFormulaBoolVal(a == b)
	case "CHAR":
		n, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		ci := int(n)
		if ci < 1 || ci > 255 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return xlsxFormulaStrVal(string(rune(ci)))
	case "CODE":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if s == "" {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		for _, r := range s {
			return xlsxFormulaNumVal(float64(r))
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case "T":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if v.kind == xlsxValErr {
			return v
		}
		if v.kind == xlsxValStr {
			return v
		}
		return xlsxFormulaStrVal("")
	case "N":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		switch v.kind {
		case xlsxValErr:
			return v
		case xlsxValNum:
			return v
		case xlsxValBool:
			if v.bval {
				return xlsxFormulaNumVal(1)
			}
			return xlsxFormulaNumVal(0)
		default:
			return xlsxFormulaNumVal(0)
		}
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnInfo 实现ISBLANK、ISNUMBER、ISTEXT、ISERROR、ISERR、ISNA、ISLOGICAL与ERROR.TYPE信息检查函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 信息检查结果
func (e *xlsxFormulaEval) fnInfo(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	if fn == "ISFORMULA" || fn == "FORMULATEXT" {
		raw := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if raw.kind == xlsxValErr {
			if fn == "ISFORMULA" {
				return raw
			}
			return raw
		}
		if raw.kind != xlsxValRef || raw.ref.extLinkIdx > 0 || raw.ref.sheet < 0 || raw.ref.sheet >= len(e.sheets) || e.sheets[raw.ref.sheet] == nil {
			if fn == "ISFORMULA" {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		c := e.sheets[raw.ref.sheet].Cell(raw.ref.startRow, raw.ref.startCol)
		if fn == "ISFORMULA" {
			return xlsxFormulaBoolVal(c.Formula != "")
		}
		if c.Formula == "" {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		if strings.HasPrefix(c.Formula, "=") {
			return xlsxFormulaStrVal(c.Formula)
		}
		return xlsxFormulaStrVal("=" + c.Formula)
	}
	v := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	switch fn {
	case "ISBLANK":
		return xlsxFormulaBoolVal(v.kind == xlsxValEmpty)
	case "ISNUMBER":
		return xlsxFormulaBoolVal(v.kind == xlsxValNum)
	case "ISTEXT":
		return xlsxFormulaBoolVal(v.kind == xlsxValStr)
	case "ISERROR":
		return xlsxFormulaBoolVal(v.kind == xlsxValErr)
	case "ISERR":
		return xlsxFormulaBoolVal(v.kind == xlsxValErr && v.str != xlsxErrNA)
	case "ISNA":
		return xlsxFormulaBoolVal(v.kind == xlsxValErr && v.str == xlsxErrNA)
	case "ISLOGICAL":
		return xlsxFormulaBoolVal(v.kind == xlsxValBool)
	case "ERROR.TYPE":
		if v.kind != xlsxValErr {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		if code, ok := xlsxErrorCodes[v.str]; ok {
			return xlsxFormulaNumVal(float64(code))
		}
		return xlsxFormulaErrVal(xlsxErrNA)
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnDate 实现全部日期、时间、1900闰年60兼容、工作日、周数与年分数函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 日期时间函数计算结果
func (e *xlsxFormulaEval) fnDate(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	numArg := func(i int) (float64, string) {
		if i >= len(args) {
			return 0, xlsxErrValue
		}
		return xlsxValToNumber(e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol)))
	}
	collectHolidays := func(idx int) (map[int]bool, string) {
		hols := make(map[int]bool)
		if idx >= len(args) {
			return hols, ""
		}
		v := e.evalExpr(args[idx], sheetIdx, curRow, curCol)
		if v.kind == xlsxValEmpty {
			return hols, ""
		}
		mat, ec := e.expandToMatrix(v)
		if ec != "" {
			return nil, ec
		}
		for _, row := range mat {
			for _, cv := range row {
				if cv.kind == xlsxValEmpty {
					continue
				}
				if cv.kind == xlsxValErr {
					return nil, cv.str
				}
				nf, nec := xlsxValToNumber(cv)
				if nec != "" {
					return nil, nec
				}
				hols[int(math.Floor(nf))] = true
			}
		}
		return hols, ""
	}
	switch fn {
	case "TODAY":
		now := time.Now()
		d := time.Date(now.Year(), now.Month(), now.Day(), 0, 0, 0, 0, time.UTC)
		return xlsxFormulaNumVal(xlsxTimeToSerial(d, e.date1904))
	case "NOW":
		now := time.Now()
		d := time.Date(now.Year(), now.Month(), now.Day(), now.Hour(), now.Minute(), now.Second(), now.Nanosecond(), time.UTC)
		frac := float64(now.Hour()*3600+now.Minute()*60+now.Second())/86400.0 + float64(now.Nanosecond())/(86400.0*1e9)
		dayOnly := time.Date(d.Year(), d.Month(), d.Day(), 0, 0, 0, 0, time.UTC)
		return xlsxFormulaNumVal(math.Floor(xlsxTimeToSerial(dayOnly, e.date1904)) + frac)
	case "DATE":
		yf, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		mf, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		df, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		y := int(yf)
		if y >= 0 && y < 1900 {
			y += 1900
		}
		if !e.date1904 && y == 1900 && int(mf) == 2 && int(df) == 29 {
			return xlsxFormulaNumVal(60)
		}
		t := time.Date(y, time.Month(int(mf)), int(df), 0, 0, 0, 0, time.UTC)
		return xlsxFormulaNumVal(xlsxTimeToSerial(t, e.date1904))
	case "TIME":
		hf, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		mf, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		sf, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		totalSec := int(hf)*3600 + int(mf)*60 + int(sf)
		if totalSec < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(float64(totalSec%86400) / 86400.0)
	case "YEAR":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		y, _, _, _, _, _, _ := xlsxSerialDateParts(v, e.date1904)
		return xlsxFormulaNumVal(float64(y))
	case "MONTH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		_, mo, _, _, _, _, _ := xlsxSerialDateParts(v, e.date1904)
		return xlsxFormulaNumVal(float64(mo))
	case "DAY":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		_, _, d, _, _, _, _ := xlsxSerialDateParts(v, e.date1904)
		return xlsxFormulaNumVal(float64(d))
	case "HOUR":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		_, _, _, _, h, _, _ := xlsxSerialDateParts(v, e.date1904)
		return xlsxFormulaNumVal(float64(h))
	case "MINUTE":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		_, _, _, _, _, mi, _ := xlsxSerialDateParts(v, e.date1904)
		return xlsxFormulaNumVal(float64(mi))
	case "SECOND":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		_, _, _, _, _, _, sec := xlsxSerialDateParts(v, e.date1904)
		return xlsxFormulaNumVal(float64(sec))
	case "WEEKDAY":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		retType := 1
		if len(args) >= 2 {
			rf, ec2 := numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
			retType = int(rf)
		}
		_, _, _, wd, _, _, _ := xlsxSerialDateParts(v, e.date1904)
		switch retType {
		case 1, 17:
			return xlsxFormulaNumVal(float64(wd + 1))
		case 2, 11:
			return xlsxFormulaNumVal(float64(((wd + 6) % 7) + 1))
		case 3:
			return xlsxFormulaNumVal(float64((wd + 6) % 7))
		case 12, 13, 14, 15, 16:
			startDay := retType - 10
			return xlsxFormulaNumVal(float64(((wd - startDay + 7) % 7) + 1))
		default:
			return xlsxFormulaErrVal(xlsxErrNum)
		}
	case "DAYS":
		endV, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		startV, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		return xlsxFormulaNumVal(math.Floor(endV) - math.Floor(startV))
	case "EOMONTH", "EDATE":
		v, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		mOffF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		t := xlsxSerialToTime(v, e.date1904)
		totalM := t.Year()*12 + int(t.Month()) - 1 + int(mOffF)
		ny := totalM / 12
		nm := totalM%12 + 1
		if nm <= 0 {
			ny--
			nm += 12
		}
		dim := xlsxDaysInMonth(ny, time.Month(nm))
		day := dim
		if fn == "EDATE" {
			day = min(t.Day(), dim)
		}
		out := time.Date(ny, time.Month(nm), day, 0, 0, 0, 0, time.UTC)
		return xlsxFormulaNumVal(xlsxTimeToSerial(out, e.date1904))
	case "DATEDIF":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sF, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		eF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if math.Floor(sF) > math.Floor(eF) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		uv := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
		if uv.kind == xlsxValErr {
			return uv
		}
		unit := strings.ToUpper(strings.TrimSpace(xlsxValToString(uv)))
		ts := xlsxSerialToTime(math.Floor(sF), e.date1904)
		te := xlsxSerialToTime(math.Floor(eF), e.date1904)
		switch unit {
		case "D":
			return xlsxFormulaNumVal(math.Floor(eF) - math.Floor(sF))
		case "Y":
			y := te.Year() - ts.Year()
			if te.Month() < ts.Month() || (te.Month() == ts.Month() && te.Day() < ts.Day()) {
				y--
			}
			return xlsxFormulaNumVal(float64(y))
		case "M":
			m := (te.Year()-ts.Year())*12 + int(te.Month()) - int(ts.Month())
			if te.Day() < ts.Day() {
				m--
			}
			return xlsxFormulaNumVal(float64(m))
		case "YM":
			m := (te.Year()-ts.Year())*12 + int(te.Month()) - int(ts.Month())
			if te.Day() < ts.Day() {
				m--
			}
			return xlsxFormulaNumVal(float64(m % 12))
		case "MD":
			d := te.Day() - ts.Day()
			if d < 0 {
				prevM := te.Month() - 1
				prevY := te.Year()
				if prevM < 1 {
					prevM = 12
					prevY--
				}
				d += xlsxDaysInMonth(prevY, prevM)
			}
			return xlsxFormulaNumVal(float64(d))
		case "YD":
			anniv := time.Date(te.Year(), ts.Month(), min(ts.Day(), xlsxDaysInMonth(te.Year(), ts.Month())), 0, 0, 0, 0, time.UTC)
			if anniv.After(te) {
				anniv = time.Date(te.Year()-1, ts.Month(), min(ts.Day(), xlsxDaysInMonth(te.Year()-1, ts.Month())), 0, 0, 0, 0, time.UTC)
			}
			return xlsxFormulaNumVal(math.Round(te.Sub(anniv).Hours() / 24.0))
		default:
			return xlsxFormulaErrVal(xlsxErrNum)
		}
	case "NETWORKDAYS", "NETWORKDAYS.INTL":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sF, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		eF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		mask := [7]bool{true, false, false, false, false, false, true}
		holArgIdx := 2
		if fn == "NETWORKDAYS.INTL" {
			holArgIdx = 3
			if len(args) >= 3 {
				wv := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
				if wv.kind == xlsxValErr {
					return wv
				}
				m, mec := xlsxWeekendMask(wv)
				if mec != "" {
					return xlsxFormulaErrVal(mec)
				}
				mask = m
			}
		}
		hols, hec := collectHolidays(holArgIdx)
		if hec != "" {
			return xlsxFormulaErrVal(hec)
		}
		sDay := int(math.Floor(sF))
		eDay := int(math.Floor(eF))
		sign := 1
		if sDay > eDay {
			sDay, eDay = eDay, sDay
			sign = -1
		}
		cnt := 0
		for d := sDay; d <= eDay; d++ {
			_, _, _, wd, _, _, _ := xlsxSerialDateParts(float64(d), e.date1904)
			if !mask[wd] && !hols[d] {
				cnt++
			}
		}
		return xlsxFormulaNumVal(float64(cnt * sign))
	case "WORKDAY", "WORKDAY.INTL":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sF, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		daysF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		mask := [7]bool{true, false, false, false, false, false, true}
		holArgIdx := 2
		if fn == "WORKDAY.INTL" {
			holArgIdx = 3
			if len(args) >= 3 {
				wv := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
				if wv.kind == xlsxValErr {
					return wv
				}
				m, mec := xlsxWeekendMask(wv)
				if mec != "" {
					return xlsxFormulaErrVal(mec)
				}
				mask = m
			}
		}
		hols, hec := collectHolidays(holArgIdx)
		if hec != "" {
			return xlsxFormulaErrVal(hec)
		}
		cur := int(math.Floor(sF))
		rem := int(math.Trunc(daysF))
		if rem == 0 {
			return xlsxFormulaNumVal(float64(cur))
		}
		step := 1
		if rem < 0 {
			step = -1
			rem = -rem
		}
		for rem > 0 {
			cur += step
			_, _, _, wd, _, _, _ := xlsxSerialDateParts(float64(cur), e.date1904)
			if !mask[wd] && !hols[cur] {
				rem--
			}
		}
		return xlsxFormulaNumVal(float64(cur))
	case "ISOWEEKNUM":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		t := xlsxSerialToTime(math.Floor(v), e.date1904)
		_, wk := t.ISOWeek()
		return xlsxFormulaNumVal(float64(wk))
	case "WEEKNUM":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		retType := 1
		if len(args) >= 2 {
			rf, ec2 := numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
			retType = int(rf)
		}
		t := xlsxSerialToTime(math.Floor(v), e.date1904)
		if retType == 21 {
			_, wk := t.ISOWeek()
			return xlsxFormulaNumVal(float64(wk))
		}
		startWD := 0
		switch retType {
		case 1, 17:
			startWD = 0
		case 2, 11:
			startWD = 1
		case 12:
			startWD = 2
		case 13:
			startWD = 3
		case 14:
			startWD = 4
		case 15:
			startWD = 5
		case 16:
			startWD = 6
		default:
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		jan1 := time.Date(t.Year(), time.January, 1, 0, 0, 0, 0, time.UTC)
		jan1Offset := (int(jan1.Weekday()) - startWD + 7) % 7
		dayOfYear := t.YearDay() - 1
		return xlsxFormulaNumVal(float64((dayOfYear+jan1Offset)/7 + 1))
	case "YEARFRAC":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sF, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		eF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		basis := 0
		if len(args) >= 3 {
			bf, ec3 := numArg(2)
			if ec3 != "" {
				return xlsxFormulaErrVal(ec3)
			}
			basis = int(bf)
		}
		yf, yec := xlsxYearFrac(sF, eF, basis, e.date1904)
		if yec != "" {
			return xlsxFormulaErrVal(yec)
		}
		return xlsxFormulaNumVal(yf)
	case "DAYS360":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sF, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		eF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		euro := false
		if len(args) >= 3 {
			bv, bec := xlsxValToBool(e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol)))
			if bec != "" {
				return xlsxFormulaErrVal(bec)
			}
			euro = bv
		}
		ts := xlsxSerialToTime(math.Floor(sF), e.date1904)
		te := xlsxSerialToTime(math.Floor(eF), e.date1904)
		return xlsxFormulaNumVal(float64(xlsxDays360(ts, te, euro)))
	case "DATEVALUE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if v.kind == xlsxValErr {
			return v
		}
		if v.kind != xlsxValStr {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		ser, ok := xlsxParseDateText(v.str, e.date1904)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return xlsxFormulaNumVal(ser)
	case "TIMEVALUE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if v.kind == xlsxValErr {
			return v
		}
		if v.kind != xlsxValStr {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		frac, ok := xlsxParseTimeText(v.str)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return xlsxFormulaNumVal(frac)
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnFinancial 实现PMT、PPMT、IPMT、PV、FV、NPV、XNPV、IRR、XIRR、RATE、NPER、SLN、SYD与DDB全部14个高精度财务函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 财务函数计算结果
func (e *xlsxFormulaEval) fnFinancial(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	numArg := func(i int) (float64, string) {
		if i >= len(args) {
			return 0, xlsxErrValue
		}
		return xlsxValToNumber(e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol)))
	}
	optNum := func(i int, def float64) (float64, string) {
		if i >= len(args) {
			return def, ""
		}
		v := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
		if v.kind == xlsxValEmpty {
			return def, ""
		}
		return xlsxValToNumber(v)
	}
	collectSeries := func(expr *xlsxExpr) ([]float64, string) {
		mat, ec := e.expandToMatrix(e.evalExpr(expr, sheetIdx, curRow, curCol))
		if ec != "" {
			return nil, ec
		}
		var out []float64
		for _, row := range mat {
			for _, cv := range row {
				if cv.kind == xlsxValErr {
					return nil, cv.str
				}
				if cv.kind == xlsxValNum {
					out = append(out, cv.num)
				}
			}
		}
		return out, ""
	}
	switch fn {
	case "PMT":
		rate, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		nper, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		pv, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		fv, ec4 := optNum(3, 0)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		tpF, ec5 := optNum(4, 0)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		if nper == 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		tp := 0
		if tpF != 0 {
			tp = 1
		}
		return xlsxFormulaNumVal(xlsxCalcPMT(rate, nper, pv, fv, tp))
	case "FV":
		rate, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		nper, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		pmt, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		pv, ec4 := optNum(3, 0)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		tpF, ec5 := optNum(4, 0)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		tp := 0
		if tpF != 0 {
			tp = 1
		}
		return xlsxFormulaNumVal(xlsxCalcFV(rate, nper, pmt, pv, tp))
	case "PV":
		rate, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		nper, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		pmt, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		fv, ec4 := optNum(3, 0)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		tpF, ec5 := optNum(4, 0)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		tp := 0
		if tpF != 0 {
			tp = 1
		}
		return xlsxFormulaNumVal(xlsxCalcPV(rate, nper, pmt, fv, tp))
	case "IPMT", "PPMT":
		rate, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		per, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		nper, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		pv, ec4 := numArg(3)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		fv, ec5 := optNum(4, 0)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		tpF, ec6 := optNum(5, 0)
		if ec6 != "" {
			return xlsxFormulaErrVal(ec6)
		}
		if per < 1 || per > nper || nper <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		tp := 0
		if tpF != 0 {
			tp = 1
		}
		pmt := xlsxCalcPMT(rate, nper, pv, fv, tp)
		var ipmt float64
		if tp == 1 && per == 1 {
			ipmt = 0
		} else {
			prevPer := per - 1
			if tp == 1 {
				prevPer = per - 2
			}
			bal := xlsxCalcFV(rate, prevPer, pmt, pv, 0)
			if tp == 1 {
				bal = xlsxCalcFV(rate, per-1, pmt, pv, 1) - pmt
			}
			ipmt = bal * rate
			if tp == 1 {
				ipmt /= (1 + rate)
			}
		}
		if fn == "IPMT" {
			return xlsxFormulaNumVal(ipmt)
		}
		return xlsxFormulaNumVal(pmt - ipmt)
	case "NPV":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rate, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if rate == -1 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		nums, ec2 := e.collectNumbers(args[1:], sheetIdx, curRow, curCol, false)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		npv := 0.0
		denom := 1.0 + rate
		for i, v := range nums {
			npv += v / math.Pow(denom, float64(i+1))
		}
		return xlsxFormulaNumVal(npv)
	case "XNPV":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rate, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if rate <= -1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		vals, ec2 := collectSeries(args[1])
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		dates, ec3 := collectSeries(args[2])
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		if len(vals) == 0 || len(vals) != len(dates) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		d0 := math.Floor(dates[0])
		sum := 0.0
		for i := range vals {
			di := math.Floor(dates[i])
			if di < d0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			sum += vals[i] / math.Pow(1+rate, (di-d0)/365.0)
		}
		return xlsxFormulaNumVal(sum)
	case "IRR":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		vals, ec1 := collectSeries(args[0])
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		guess, ec2 := optNum(1, 0.1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		hasPos, hasNeg := false, false
		for _, v := range vals {
			if v > 0 {
				hasPos = true
			}
			if v < 0 {
				hasNeg = true
			}
		}
		if len(vals) < 2 || !hasPos || !hasNeg {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		evalF := func(r float64) (float64, float64) {
			f, df := 0.0, 0.0
			for i, cf := range vals {
				t := float64(i)
				p := math.Pow(1+r, t)
				f += cf / p
				if i > 0 {
					df -= t * cf / (p * (1 + r))
				}
			}
			return f, df
		}
		r := guess
		for iter := 0; iter < 100; iter++ {
			if r <= -0.999999 {
				r = -0.5
			}
			f, df := evalF(r)
			if math.Abs(f) < 1e-11 {
				return xlsxFormulaNumVal(r)
			}
			if math.Abs(df) < 1e-15 {
				break
			}
			next := r - f/df
			if math.Abs(next-r) < 1e-12 {
				return xlsxFormulaNumVal(next)
			}
			r = next
		}
		lo, hi := -0.99, 10.0
		fLo, _ := evalF(lo)
		for iter := 0; iter < 200; iter++ {
			mid := (lo + hi) * 0.5
			fMid, _ := evalF(mid)
			if math.Abs(fMid) < 1e-10 || hi-lo < 1e-12 {
				return xlsxFormulaNumVal(mid)
			}
			if (fLo > 0 && fMid > 0) || (fLo < 0 && fMid < 0) {
				lo, fLo = mid, fMid
			} else {
				hi = mid
			}
		}
		return xlsxFormulaErrVal(xlsxErrNum)
	case "XIRR":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		vals, ec1 := collectSeries(args[0])
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		dates, ec2 := collectSeries(args[1])
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		guess, ec3 := optNum(2, 0.1)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		if len(vals) < 2 || len(vals) != len(dates) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		hasPos, hasNeg := false, false
		d0 := math.Floor(dates[0])
		years := make([]float64, len(dates))
		for i := range vals {
			if vals[i] > 0 {
				hasPos = true
			}
			if vals[i] < 0 {
				hasNeg = true
			}
			di := math.Floor(dates[i])
			if di < d0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			years[i] = (di - d0) / 365.0
		}
		if !hasPos || !hasNeg {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		evalF := func(r float64) (float64, float64) {
			f, df := 0.0, 0.0
			for i, cf := range vals {
				t := years[i]
				p := math.Pow(1+r, t)
				f += cf / p
				if t != 0 {
					df -= t * cf / (p * (1 + r))
				}
			}
			return f, df
		}
		r := guess
		for iter := 0; iter < 100; iter++ {
			if r <= -0.999999 {
				r = -0.5
			}
			f, df := evalF(r)
			if math.Abs(f) < 1e-10 {
				return xlsxFormulaNumVal(r)
			}
			if math.Abs(df) < 1e-15 {
				break
			}
			next := r - f/df
			if math.Abs(next-r) < 1e-12 {
				return xlsxFormulaNumVal(next)
			}
			r = next
		}
		lo, hi := -0.99, 10.0
		fLo, _ := evalF(lo)
		for iter := 0; iter < 200; iter++ {
			mid := (lo + hi) * 0.5
			fMid, _ := evalF(mid)
			if math.Abs(fMid) < 1e-10 || hi-lo < 1e-12 {
				return xlsxFormulaNumVal(mid)
			}
			if (fLo > 0 && fMid > 0) || (fLo < 0 && fMid < 0) {
				lo, fLo = mid, fMid
			} else {
				hi = mid
			}
		}
		return xlsxFormulaErrVal(xlsxErrNum)
	case "RATE":
		nper, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		pmt, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		pv, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		fv, ec4 := optNum(3, 0)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		tpF, ec5 := optNum(4, 0)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		guess, ec6 := optNum(5, 0.1)
		if ec6 != "" {
			return xlsxFormulaErrVal(ec6)
		}
		if nper <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		tp := 0
		if tpF != 0 {
			tp = 1
		}
		evalG := func(r float64) float64 {
			if math.Abs(r) < 1e-12 {
				return pv + pmt*nper + fv
			}
			f := math.Pow(1+r, nper)
			tMul := 1.0
			if tp == 1 {
				tMul = 1 + r
			}
			return pv*f + pmt*tMul*(f-1)/r + fv
		}
		r := guess
		for iter := 0; iter < 100; iter++ {
			if r <= -0.999999 {
				r = -0.5
			}
			y := evalG(r)
			if math.Abs(y) < 1e-11 {
				return xlsxFormulaNumVal(r)
			}
			eps := 1e-7
			dy := (evalG(r+eps) - evalG(r-eps)) / (2 * eps)
			if math.Abs(dy) < 1e-15 {
				break
			}
			next := r - y/dy
			if math.Abs(next-r) < 1e-12 {
				return xlsxFormulaNumVal(next)
			}
			r = next
		}
		return xlsxFormulaErrVal(xlsxErrNum)
	case "NPER":
		rate, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		pmt, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		pv, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		fv, ec4 := optNum(3, 0)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		tpF, ec5 := optNum(4, 0)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		if rate == 0 {
			if pmt == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(-(pv + fv) / pmt)
		}
		if rate <= -1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		tMul := 1.0
		if tpF != 0 {
			tMul = 1 + rate
		}
		num := pmt*tMul - fv*rate
		den := pv*rate + pmt*tMul
		if den == 0 || num/den <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Log(num/den) / math.Log(1+rate))
	case "SLN":
		cost, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		salvage, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		life, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		if life == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal((cost - salvage) / life)
	case "SYD":
		cost, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		salvage, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		life, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		per, ec4 := numArg(3)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		if life <= 0 || per <= 0 || per > life {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal((cost - salvage) * (life - per + 1) * 2.0 / (life * (life + 1)))
	case "DDB":
		cost, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		salvage, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		life, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		period, ec4 := numArg(3)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		factor, ec5 := optNum(4, 2)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		if cost < 0 || salvage < 0 || life <= 0 || period <= 0 || period > life || factor <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		rate := factor / life
		if rate > 1 {
			rate = 1
		}
		book := cost
		depr := 0.0
		pInt := int(math.Ceil(period))
		for p := 1; p <= pInt; p++ {
			step := book * rate
			if book-step < salvage {
				step = math.Max(0, book-salvage)
			}
			if p == pInt {
				frac := period - float64(p-1)
				if frac > 0 && frac < 1 {
					step *= frac
				}
				depr = step
				break
			}
			book -= step
		}
		return xlsxFormulaNumVal(depr)
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnStats 实现RANK/LARGE/SMALL/PERCENTILE/QUARTILE/STDEV/VAR/AGGREGATE/MODE/CORREL等统计函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 统计函数计算结果
func (e *xlsxFormulaEval) fnStats(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	numArg := func(i int) (float64, string) {
		if i >= len(args) {
			return 0, xlsxErrValue
		}
		return xlsxValToNumber(e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol)))
	}
	switch fn {
	case "RANK", "RANK.EQ", "RANK.AVG":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		target, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		nums, ec2 := e.collectNumbers(args[1:2], sheetIdx, curRow, curCol, false)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		asc := false
		if len(args) >= 3 {
			ord, ec3 := numArg(2)
			if ec3 != "" {
				return xlsxFormulaErrVal(ec3)
			}
			asc = ord != 0
		}
		ahead, equal := 0, 0
		for _, v := range nums {
			cmp := xlsxCompareFloatExcel(v, target)
			if cmp == 0 {
				equal++
			} else if (!asc && cmp > 0) || (asc && cmp < 0) {
				ahead++
			}
		}
		if equal == 0 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		if fn == "RANK.AVG" {
			return xlsxFormulaNumVal(float64(ahead+1) + float64(equal-1)*0.5)
		}
		return xlsxFormulaNumVal(float64(ahead + 1))
	case "LARGE", "SMALL":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nums, ec1 := e.collectNumbers(args[0:1], sheetIdx, curRow, curCol, false)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		kf, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		k := int(math.Ceil(kf))
		if len(nums) == 0 || k < 1 || k > len(nums) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		sort.Float64s(nums)
		if fn == "LARGE" {
			return xlsxFormulaNumVal(nums[len(nums)-k])
		}
		return xlsxFormulaNumVal(nums[k-1])
	case "PERCENTILE", "PERCENTILE.INC", "PERCENTILE.EXC":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nums, ec1 := e.collectNumbers(args[0:1], sheetIdx, curRow, curCol, false)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		k, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		sort.Float64s(nums)
		res, pec := xlsxCalcPercentile(nums, k, fn == "PERCENTILE.EXC")
		if pec != "" {
			return xlsxFormulaErrVal(pec)
		}
		return xlsxFormulaNumVal(res)
	case "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nums, ec1 := e.collectNumbers(args[0:1], sheetIdx, curRow, curCol, false)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		qf, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		q := int(math.Trunc(qf))
		exc := fn == "QUARTILE.EXC"
		if (exc && (q < 1 || q > 3)) || (!exc && (q < 0 || q > 4)) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		sort.Float64s(nums)
		res, pec := xlsxCalcPercentile(nums, float64(q)/4.0, exc)
		if pec != "" {
			return xlsxFormulaErrVal(pec)
		}
		return xlsxFormulaNumVal(res)
	case "STDEV", "STDEV.S", "STDEV.P", "STDEVP", "VAR", "VAR.S", "VAR.P", "VARP":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		sample := fn == "STDEV" || fn == "STDEV.S" || fn == "VAR" || fn == "VAR.S"
		vr, vec := xlsxCalcVariance(nums, sample)
		if vec != "" {
			return xlsxFormulaErrVal(vec)
		}
		if strings.HasPrefix(fn, "STDEV") {
			return xlsxFormulaNumVal(math.Sqrt(vr))
		}
		return xlsxFormulaNumVal(vr)
	case "MODE", "MODE.SNGL":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		v, mec := xlsxCalcMode(nums)
		if mec != "" {
			return xlsxFormulaErrVal(mec)
		}
		return xlsxFormulaNumVal(v)
	case "CORREL":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		m1, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		m2, ec2 := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		var v1, v2 []xlsxFormulaValue
		for _, r := range m1 {
			v1 = append(v1, r...)
		}
		for _, r := range m2 {
			v2 = append(v2, r...)
		}
		if len(v1) != len(v2) || len(v1) == 0 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		var xs, ys []float64
		for i := range v1 {
			if v1[i].kind == xlsxValErr {
				return v1[i]
			}
			if v2[i].kind == xlsxValErr {
				return v2[i]
			}
			if v1[i].kind == xlsxValNum && v2[i].kind == xlsxValNum {
				xs = append(xs, v1[i].num)
				ys = append(ys, v2[i].num)
			}
		}
		n := len(xs)
		if n < 2 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		mx, my := 0.0, 0.0
		for i := 0; i < n; i++ {
			mx += xs[i]
			my += ys[i]
		}
		mx /= float64(n)
		my /= float64(n)
		var num, dx2, dy2 float64
		for i := 0; i < n; i++ {
			dx := xs[i] - mx
			dy := ys[i] - my
			num += dx * dy
			dx2 += dx * dx
			dy2 += dy * dy
		}
		if dx2 == 0 || dy2 == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(num / math.Sqrt(dx2*dy2))
	case "SLOPE", "INTERCEPT", "FORECAST", "FORECAST.LINEAR":
		var xTarget float64
		yIdx, xIdx := 0, 1
		if fn == "FORECAST" || fn == "FORECAST.LINEAR" {
			if len(args) < 3 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			xt, xec := numArg(0)
			if xec != "" {
				return xlsxFormulaErrVal(xec)
			}
			xTarget = xt
			yIdx, xIdx = 1, 2
		} else if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mY, ecY := e.expandToMatrix(e.evalExpr(args[yIdx], sheetIdx, curRow, curCol))
		if ecY != "" {
			return xlsxFormulaErrVal(ecY)
		}
		mX, ecX := e.expandToMatrix(e.evalExpr(args[xIdx], sheetIdx, curRow, curCol))
		if ecX != "" {
			return xlsxFormulaErrVal(ecX)
		}
		var vy, vx []xlsxFormulaValue
		for _, r := range mY {
			vy = append(vy, r...)
		}
		for _, r := range mX {
			vx = append(vx, r...)
		}
		if len(vy) != len(vx) || len(vy) == 0 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		var xs, ys []float64
		for i := range vy {
			if vy[i].kind == xlsxValErr {
				return vy[i]
			}
			if vx[i].kind == xlsxValErr {
				return vx[i]
			}
			if vy[i].kind == xlsxValNum && vx[i].kind == xlsxValNum {
				xs = append(xs, vx[i].num)
				ys = append(ys, vy[i].num)
			}
		}
		n := len(xs)
		if n < 2 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		mx, my := 0.0, 0.0
		for i := 0; i < n; i++ {
			mx += xs[i]
			my += ys[i]
		}
		mx /= float64(n)
		my /= float64(n)
		var num, den float64
		for i := 0; i < n; i++ {
			dx := xs[i] - mx
			num += dx * (ys[i] - my)
			den += dx * dx
		}
		if den == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		slope := num / den
		intercept := my - slope*mx
		if fn == "SLOPE" {
			return xlsxFormulaNumVal(slope)
		}
		if fn == "INTERCEPT" {
			return xlsxFormulaNumVal(intercept)
		}
		return xlsxFormulaNumVal(intercept + slope*xTarget)
	case "AGGREGATE":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		fnNumF, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		optF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		fnNum := int(fnNumF)
		opt := int(optF)
		if fnNum < 1 || fnNum > 19 || opt < 0 || opt > 7 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		skipHidden := opt == 1 || opt == 3 || opt == 5 || opt == 7
		skipErrors := opt == 2 || opt == 3 || opt == 6 || opt == 7
		if fnNum == 3 {
			return e.fnCountAOpt(args[2:], sheetIdx, curRow, curCol, skipHidden, skipErrors)
		}
		dataArgs := args[2:]
		hasK := fnNum >= 14 && fnNum <= 19
		kVal := 0.0
		if hasK {
			if len(args) < 4 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			dataArgs = args[2:3]
			kf, kec := numArg(3)
			if kec != "" {
				return xlsxFormulaErrVal(kec)
			}
			kVal = kf
		}
		nums, nec := e.collectNumbersOpt(dataArgs, sheetIdx, curRow, curCol, skipHidden, skipErrors)
		if nec != "" {
			return xlsxFormulaErrVal(nec)
		}
		switch fnNum {
		case 1:
			if len(nums) == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			s := 0.0
			for _, x := range nums {
				s += x
			}
			return xlsxFormulaNumVal(s / float64(len(nums)))
		case 2:
			return xlsxFormulaNumVal(float64(len(nums)))
		case 4:
			if len(nums) == 0 {
				return xlsxFormulaNumVal(0)
			}
			m := nums[0]
			for _, x := range nums[1:] {
				if x > m {
					m = x
				}
			}
			return xlsxFormulaNumVal(m)
		case 5:
			if len(nums) == 0 {
				return xlsxFormulaNumVal(0)
			}
			m := nums[0]
			for _, x := range nums[1:] {
				if x < m {
					m = x
				}
			}
			return xlsxFormulaNumVal(m)
		case 6:
			if len(nums) == 0 {
				return xlsxFormulaNumVal(0)
			}
			p := 1.0
			for _, x := range nums {
				p *= x
			}
			return xlsxFormulaNumVal(p)
		case 7, 8, 10, 11:
			vr, vec := xlsxCalcVariance(nums, fnNum == 7 || fnNum == 10)
			if vec != "" {
				return xlsxFormulaErrVal(vec)
			}
			if fnNum == 7 || fnNum == 8 {
				return xlsxFormulaNumVal(math.Sqrt(vr))
			}
			return xlsxFormulaNumVal(vr)
		case 9:
			s := 0.0
			for _, x := range nums {
				s += x
			}
			return xlsxFormulaNumVal(s)
		case 12:
			if len(nums) == 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			sort.Float64s(nums)
			mid := len(nums) / 2
			if len(nums)%2 == 1 {
				return xlsxFormulaNumVal(nums[mid])
			}
			return xlsxFormulaNumVal((nums[mid-1] + nums[mid]) * 0.5)
		case 13:
			v, mec := xlsxCalcMode(nums)
			if mec != "" {
				return xlsxFormulaErrVal(mec)
			}
			return xlsxFormulaNumVal(v)
		case 14, 15:
			k := int(math.Ceil(kVal))
			if len(nums) == 0 || k < 1 || k > len(nums) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			sort.Float64s(nums)
			if fnNum == 14 {
				return xlsxFormulaNumVal(nums[len(nums)-k])
			}
			return xlsxFormulaNumVal(nums[k-1])
		case 16, 18:
			sort.Float64s(nums)
			res, pec := xlsxCalcPercentile(nums, kVal, fnNum == 18)
			if pec != "" {
				return xlsxFormulaErrVal(pec)
			}
			return xlsxFormulaNumVal(res)
		case 17, 19:
			q := int(math.Trunc(kVal))
			exc := fnNum == 19
			if (exc && (q < 1 || q > 3)) || (!exc && (q < 0 || q > 4)) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			sort.Float64s(nums)
			res, pec := xlsxCalcPercentile(nums, float64(q)/4.0, exc)
			if pec != "" {
				return xlsxFormulaErrVal(pec)
			}
			return xlsxFormulaNumVal(res)
		}
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnLet 实现Office365 LET词法作用域局部变量顺序绑定与最终表达式求值
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 最终表达式求值结果
func (e *xlsxFormulaEval) fnLet(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 3 || len(args)%2 == 0 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	scope := make(map[string]xlsxFormulaValue, len(args)/2)
	e.envStack = append(e.envStack, scope)
	defer func() {
		e.envStack = e.envStack[:len(e.envStack)-1]
	}()
	for i := 0; i < len(args)-1; i += 2 {
		if args[i] == nil || args[i].kind != xlsxExprName {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		varName := strings.ToUpper(strings.TrimSpace(args[i].name))
		val := e.evalExpr(args[i+1], sheetIdx, curRow, curCol)
		scope[varName] = val
		if val.kind == xlsxValLambda && val.lambdaEnv != nil {
			val.lambdaEnv[varName] = val
		}
	}
	return e.evalExpr(args[len(args)-1], sheetIdx, curRow, curCol)
}

// fnLambda 实现Office365 LAMBDA匿名函数闭包构造（捕获外层词法作用域）
// 入参: args 形参名与函数体AST切片
// 返回: xlsxFormulaValue LAMBDA闭包或错误值
func (e *xlsxFormulaEval) fnLambda(args []*xlsxExpr) xlsxFormulaValue {
	if len(args) < 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	params := make([]string, len(args)-1)
	for i := 0; i < len(args)-1; i++ {
		if args[i] == nil || args[i].kind != xlsxExprName {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		params[i] = strings.ToUpper(strings.TrimSpace(args[i].name))
	}
	captured := make(map[string]xlsxFormulaValue)
	for _, frame := range e.envStack {
		for k, v := range frame {
			captured[k] = v
		}
	}
	return xlsxFormulaValue{
		kind:         xlsxValLambda,
		lambdaParams: params,
		lambdaBody:   args[len(args)-1],
		lambdaEnv:    captured,
	}
}

// invokeLambda 在绑定参数与闭包环境的新作用域帧中调用LAMBDA闭包
// 入参: fnVal 待调用LAMBDA闭包值, argExprs 实参AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 闭包调用返回值
func (e *xlsxFormulaEval) invokeLambda(fnVal xlsxFormulaValue, argExprs []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if e.depth >= xlsxMaxEvalDepth {
		return xlsxFormulaErrVal(xlsxErrCalc)
	}
	if len(argExprs) != len(fnVal.lambdaParams) {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	frame := make(map[string]xlsxFormulaValue, len(fnVal.lambdaEnv)+len(fnVal.lambdaParams))
	for k, v := range fnVal.lambdaEnv {
		frame[k] = v
	}
	for i, pName := range fnVal.lambdaParams {
		frame[pName] = e.evalExpr(argExprs[i], sheetIdx, curRow, curCol)
	}
	e.depth++
	e.envStack = append(e.envStack, frame)
	res := e.evalExpr(fnVal.lambdaBody, sheetIdx, curRow, curCol)
	e.envStack = e.envStack[:len(e.envStack)-1]
	e.depth--
	return res
}

// newLambdaFrame 为LAMBDA闭包预构建可复用的词法作用域帧
// 入参: fnVal 待调用LAMBDA闭包值
// 返回: map[string]xlsxFormulaValue 预填充闭包捕获变量的作用域帧
func (e *xlsxFormulaEval) newLambdaFrame(fnVal xlsxFormulaValue) map[string]xlsxFormulaValue {
	frame := make(map[string]xlsxFormulaValue, len(fnVal.lambdaEnv)+len(fnVal.lambdaParams))
	for k, v := range fnVal.lambdaEnv {
		frame[k] = v
	}
	return frame
}

// invokeLambdaValues 使用已求值实参值切片与可复用作用域帧在闭包词法环境中调用LAMBDA函数
// 入参: fnVal 待调用LAMBDA闭包值, frame 可复用的闭包作用域帧, vals 已求值的实参值切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 闭包调用返回值
func (e *xlsxFormulaEval) invokeLambdaValues(fnVal xlsxFormulaValue, frame map[string]xlsxFormulaValue, vals []xlsxFormulaValue, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if e.depth >= xlsxMaxEvalDepth {
		return xlsxFormulaErrVal(xlsxErrCalc)
	}
	if fnVal.kind != xlsxValLambda || len(vals) != len(fnVal.lambdaParams) {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	if frame == nil {
		frame = e.newLambdaFrame(fnVal)
	}
	for i, pName := range fnVal.lambdaParams {
		frame[pName] = vals[i]
	}
	e.depth++
	e.envStack = append(e.envStack, frame)
	res := e.evalExpr(fnVal.lambdaBody, sheetIdx, curRow, curCol)
	e.envStack = e.envStack[:len(e.envStack)-1]
	e.depth--
	return res
}

// fnLambdaHelper 实现Office365高阶函数MAP、REDUCE、SCAN、BYROW、BYCOL与MAKEARRAY
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 高阶函数求值结果
func (e *xlsxFormulaEval) fnLambdaHelper(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	switch fn {
	case "MAP":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		lam := e.evalExpr(args[len(args)-1], sheetIdx, curRow, curCol)
		if lam.kind == xlsxValErr {
			return lam
		}
		if lam.kind != xlsxValLambda || len(lam.lambdaParams) != len(args)-1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mats := make([][][]xlsxFormulaValue, len(args)-1)
		nR, nC := 1, 1
		for i := 0; i < len(args)-1; i++ {
			m, ec := e.expandToMatrix(e.evalExpr(args[i], sheetIdx, curRow, curCol))
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			if len(m) == 0 || len(m[0]) == 0 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			mats[i] = m
			if len(m) > nR {
				nR = len(m)
			}
			if len(m[0]) > nC {
				nC = len(m[0])
			}
		}
		out := make([][]xlsxFormulaValue, nR)
		callArgs := make([]xlsxFormulaValue, len(mats))
		frame := e.newLambdaFrame(lam)
		for r := 0; r < nR; r++ {
			row := make([]xlsxFormulaValue, nC)
			for c := 0; c < nC; c++ {
				for mi, m := range mats {
					rr, cc := r, c
					if len(m) == 1 {
						rr = 0
					}
					if len(m[0]) == 1 {
						cc = 0
					}
					if rr < len(m) && cc < len(m[0]) {
						callArgs[mi] = m[rr][cc]
					} else {
						callArgs[mi] = xlsxFormulaErrVal(xlsxErrNA)
					}
				}
				row[c] = e.derefScalar(e.invokeLambdaValues(lam, frame, callArgs, sheetIdx, curRow, curCol))
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "REDUCE", "SCAN":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		acc := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		mat, ec := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		lam := e.evalExpr(args[2], sheetIdx, curRow, curCol)
		if lam.kind == xlsxValErr {
			return lam
		}
		if lam.kind != xlsxValLambda || len(lam.lambdaParams) != 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if len(mat) == 0 || len(mat[0]) == 0 {
			if fn == "REDUCE" {
				return acc
			}
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		var callArgs [2]xlsxFormulaValue
		frame := e.newLambdaFrame(lam)
		if fn == "REDUCE" {
			for r := range mat {
				for c := range mat[r] {
					callArgs[0] = acc
					callArgs[1] = mat[r][c]
					acc = e.derefScalar(e.invokeLambdaValues(lam, frame, callArgs[:], sheetIdx, curRow, curCol))
				}
			}
			return acc
		}
		out := make([][]xlsxFormulaValue, len(mat))
		for r := range mat {
			row := make([]xlsxFormulaValue, len(mat[r]))
			for c := range mat[r] {
				callArgs[0] = acc
				callArgs[1] = mat[r][c]
				acc = e.derefScalar(e.invokeLambdaValues(lam, frame, callArgs[:], sheetIdx, curRow, curCol))
				row[c] = acc
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "BYROW":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		lam := e.evalExpr(args[1], sheetIdx, curRow, curCol)
		if lam.kind == xlsxValErr {
			return lam
		}
		if lam.kind != xlsxValLambda || len(lam.lambdaParams) != 1 || len(mat) == 0 || len(mat[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		out := make([][]xlsxFormulaValue, len(mat))
		var callArgs [1]xlsxFormulaValue
		frame := e.newLambdaFrame(lam)
		for r := range mat {
			callArgs[0] = xlsxFormulaValue{kind: xlsxValArray, rows: 1, cols: len(mat[r]), items: mat[r]}
			res := e.invokeLambdaValues(lam, frame, callArgs[:], sheetIdx, curRow, curCol)
			if res.kind == xlsxValArray && (res.rows > 1 || res.cols > 1) {
				return xlsxFormulaErrVal(xlsxErrCalc)
			}
			out[r] = []xlsxFormulaValue{e.derefScalar(res)}
		}
		return xlsxMatrixToArrayValue(out)
	case "BYCOL":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		lam := e.evalExpr(args[1], sheetIdx, curRow, curCol)
		if lam.kind == xlsxValErr {
			return lam
		}
		if lam.kind != xlsxValLambda || len(lam.lambdaParams) != 1 || len(mat) == 0 || len(mat[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nR, nC := len(mat), len(mat[0])
		outRow := make([]xlsxFormulaValue, nC)
		var callArgs [1]xlsxFormulaValue
		frame := e.newLambdaFrame(lam)
		for c := 0; c < nC; c++ {
			colItems := make([]xlsxFormulaValue, nR)
			for r := 0; r < nR; r++ {
				colItems[r] = mat[r][c]
			}
			callArgs[0] = xlsxFormulaValue{kind: xlsxValArray, rows: nR, cols: 1, items: colItems}
			res := e.invokeLambdaValues(lam, frame, callArgs[:], sheetIdx, curRow, curCol)
			if res.kind == xlsxValArray && (res.rows > 1 || res.cols > 1) {
				return xlsxFormulaErrVal(xlsxErrCalc)
			}
			outRow[c] = e.derefScalar(res)
		}
		return xlsxMatrixToArrayValue([][]xlsxFormulaValue{outRow})
	case "MAKEARRAY":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rF, ec1 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol)))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		cF, ec2 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol)))
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		lam := e.evalExpr(args[2], sheetIdx, curRow, curCol)
		if lam.kind == xlsxValErr {
			return lam
		}
		nR, nC := int(math.Trunc(rF)), int(math.Trunc(cF))
		if lam.kind != xlsxValLambda || len(lam.lambdaParams) != 2 || nR < 1 || nC < 1 || nR*nC > 1000000 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		out := make([][]xlsxFormulaValue, nR)
		var callArgs [2]xlsxFormulaValue
		frame := e.newLambdaFrame(lam)
		for r := 0; r < nR; r++ {
			row := make([]xlsxFormulaValue, nC)
			callArgs[0] = xlsxFormulaNumVal(float64(r + 1))
			for c := 0; c < nC; c++ {
				callArgs[1] = xlsxFormulaNumVal(float64(c + 1))
				row[c] = e.derefScalar(e.invokeLambdaValues(lam, frame, callArgs[:], sheetIdx, curRow, curCol))
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnLookup 实现Excel经典LOOKUP的向量形式(3参数)与数组形式(2参数)近似查找
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 查找命中的结果值或错误值
func (e *xlsxFormulaEval) fnLookup(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 2 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	needle := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	if needle.kind == xlsxValErr {
		return needle
	}
	m1, ec1 := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
	if ec1 != "" {
		return xlsxFormulaErrVal(ec1)
	}
	if len(m1) == 0 || len(m1[0]) == 0 {
		return xlsxFormulaErrVal(xlsxErrNA)
	}
	flattenVec := func(m [][]xlsxFormulaValue) []xlsxFormulaValue {
		if len(m) == 1 {
			return m[0]
		}
		out := make([]xlsxFormulaValue, len(m))
		for r := range m {
			out[r] = m[r][0]
		}
		return out
	}
	if len(args) >= 3 {
		m2, ec2 := e.expandToMatrix(e.evalExpr(args[2], sheetIdx, curRow, curCol))
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if len(m2) == 0 || len(m2[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		lVec := flattenVec(m1)
		rVec := flattenVec(m2)
		idx := xlsxApproxLookupOrdered(lVec, needle, true)
		if idx < 0 || idx >= len(rVec) {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		return rVec[idx]
	}
	nR, nC := len(m1), len(m1[0])
	if nC > nR {
		idx := xlsxApproxLookupOrdered(m1[0], needle, true)
		if idx < 0 || idx >= nC {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		return m1[nR-1][idx]
	}
	col0 := make([]xlsxFormulaValue, nR)
	for r := 0; r < nR; r++ {
		col0[r] = m1[r][0]
	}
	idx := xlsxApproxLookupOrdered(col0, needle, true)
	if idx < 0 || idx >= nR {
		return xlsxFormulaErrVal(xlsxErrNA)
	}
	return m1[idx][nC-1]
}

// fnTranspose 实现Excel TRANSPOSE矩阵行列转置函数
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 转置后的动态数组值
func (e *xlsxFormulaEval) fnTranspose(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	mat, ec := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	if ec != "" {
		return xlsxFormulaErrVal(ec)
	}
	if len(mat) == 0 || len(mat[0]) == 0 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	nR, nC := len(mat), len(mat[0])
	out := make([][]xlsxFormulaValue, nC)
	for c := 0; c < nC; c++ {
		row := make([]xlsxFormulaValue, nR)
		for r := 0; r < nR; r++ {
			row[r] = mat[r][c]
		}
		out[c] = row
	}
	return xlsxMatrixToArrayValue(out)
}

// fnMMult 实现Excel MMULT二维矩阵乘法函数
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 矩阵乘积数组或错误值
func (e *xlsxFormulaEval) fnMMult(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 2 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	m1, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	if ec1 != "" {
		return xlsxFormulaErrVal(ec1)
	}
	m2, ec2 := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
	if ec2 != "" {
		return xlsxFormulaErrVal(ec2)
	}
	if len(m1) == 0 || len(m1[0]) == 0 || len(m2) == 0 || len(m2[0]) == 0 || len(m1[0]) != len(m2) {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	nR, nK, nC := len(m1), len(m1[0]), len(m2[0])
	a := make([][]float64, nR)
	for r := 0; r < nR; r++ {
		a[r] = make([]float64, nK)
		for k := 0; k < nK; k++ {
			if m1[r][k].kind != xlsxValNum {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			a[r][k] = m1[r][k].num
		}
	}
	b := make([][]float64, nK)
	for k := 0; k < nK; k++ {
		b[k] = make([]float64, nC)
		for c := 0; c < nC; c++ {
			if m2[k][c].kind != xlsxValNum {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			b[k][c] = m2[k][c].num
		}
	}
	out := make([][]xlsxFormulaValue, nR)
	for r := 0; r < nR; r++ {
		row := make([]xlsxFormulaValue, nC)
		for c := 0; c < nC; c++ {
			sum := 0.0
			for k := 0; k < nK; k++ {
				sum += a[r][k] * b[k][c]
			}
			row[c] = xlsxFormulaNumVal(sum)
		}
		out[r] = row
	}
	return xlsxMatrixToArrayValue(out)
}

// fnAddress 实现Excel ADDRESS(row_num, col_num, [abs_num], [a1], [sheet_text])单元格地址构造
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 构造后的地址字符串或错误值
func (e *xlsxFormulaEval) fnAddress(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 2 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	rf, ec1 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol)))
	if ec1 != "" {
		return xlsxFormulaErrVal(ec1)
	}
	cf, ec2 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol)))
	if ec2 != "" {
		return xlsxFormulaErrVal(ec2)
	}
	rowNum := int(math.Trunc(rf))
	colNum := int(math.Trunc(cf))
	if rowNum < 1 || rowNum > xlsxMaxRowIdx+1 || colNum < 1 || colNum > xlsxMaxColIdx+1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	absNum := 1
	if len(args) >= 3 {
		av := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
		if av.kind != xlsxValEmpty {
			af, ec3 := xlsxValToNumber(av)
			if ec3 != "" {
				return xlsxFormulaErrVal(ec3)
			}
			absNum = int(math.Trunc(af))
		}
	}
	if absNum < 1 || absNum > 4 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	a1Mode := true
	if len(args) >= 4 {
		bv := e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol))
		if bv.kind != xlsxValEmpty {
			b, ec4 := xlsxValToBool(bv)
			if ec4 != "" {
				return xlsxFormulaErrVal(ec4)
			}
			a1Mode = b
		}
	}
	sheetPrefix := ""
	if len(args) >= 5 {
		sv := e.derefScalar(e.evalExpr(args[4], sheetIdx, curRow, curCol))
		if sv.kind == xlsxValErr {
			return sv
		}
		if sv.kind != xlsxValEmpty {
			sn := xlsxValToString(sv)
			if sn != "" {
				needQuote := strings.ContainsAny(sn, " !'\"-+*/()[]{}:;,") || (sn[0] >= '0' && sn[0] <= '9')
				if needQuote {
					sheetPrefix = "'" + strings.ReplaceAll(sn, "'", "''") + "'!"
				} else {
					sheetPrefix = sn + "!"
				}
			}
		}
	}
	var addr string
	if a1Mode {
		colName := xlsxColIndexToName(colNum - 1)
		rowStr := strconv.Itoa(rowNum)
		switch absNum {
		case 1:
			addr = "$" + colName + "$" + rowStr
		case 2:
			addr = colName + "$" + rowStr
		case 3:
			addr = "$" + colName + rowStr
		case 4:
			addr = colName + rowStr
		}
	} else {
		rowPart := "R" + strconv.Itoa(rowNum)
		colPart := "C" + strconv.Itoa(colNum)
		if absNum == 3 || absNum == 4 {
			rowPart = "R[" + strconv.Itoa(rowNum) + "]"
		}
		if absNum == 2 || absNum == 4 {
			colPart = "C[" + strconv.Itoa(colNum) + "]"
		}
		addr = rowPart + colPart
	}
	return xlsxFormulaStrVal(sheetPrefix + addr)
}

// fnDynamicArray 实现FILTER、SORT、SORTBY、UNIQUE、SEQUENCE、XMATCH、VSTACK、HSTACK、TAKE、DROP、CHOOSECOLS、CHOOSEROWS、TOCOL、TOROW、WRAPROWS、WRAPCOLS、EXPAND、RANDARRAY、TEXTSPLIT、TEXTBEFORE与TEXTAFTER函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 动态数组函数计算结果
func (e *xlsxFormulaEval) fnDynamicArray(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	numOpt := func(i int, def float64) (float64, bool, string) {
		if i >= len(args) {
			return def, false, ""
		}
		v := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
		if v.kind == xlsxValEmpty {
			return def, false, ""
		}
		n, ec := xlsxValToNumber(v)
		return n, true, ec
	}
	boolOpt := func(i int, def bool) (bool, string) {
		if i >= len(args) {
			return def, ""
		}
		v := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
		if v.kind == xlsxValEmpty {
			return def, ""
		}
		return xlsxValToBool(v)
	}
	strListArg := func(i int) ([]string, string) {
		if i >= len(args) {
			return nil, ""
		}
		v := e.evalExpr(args[i], sheetIdx, curRow, curCol)
		if v.kind == xlsxValEmpty {
			return nil, ""
		}
		mat, ec := e.expandToMatrix(v)
		if ec != "" {
			return nil, ec
		}
		var list []string
		for _, row := range mat {
			for _, cv := range row {
				if cv.kind == xlsxValErr {
					return nil, cv.str
				}
				if cv.kind != xlsxValEmpty {
					list = append(list, xlsxValToString(cv))
				}
			}
		}
		return list, ""
	}
	switch fn {
	case "SEQUENCE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rF, _, ec1 := numOpt(0, 1)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		cF, _, ec2 := numOpt(1, 1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		startF, _, ec3 := numOpt(2, 1)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		stepF, _, ec4 := numOpt(3, 1)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		nR, nC := int(math.Trunc(rF)), int(math.Trunc(cF))
		if nR < 1 || nC < 1 || nR*nC > 1000000 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		mat := make([][]xlsxFormulaValue, nR)
		cur := startF
		for r := 0; r < nR; r++ {
			row := make([]xlsxFormulaValue, nC)
			for c := 0; c < nC; c++ {
				row[c] = xlsxFormulaNumVal(cur)
				cur += stepF
			}
			mat[r] = row
		}
		return xlsxMatrixToArrayValue(mat)
	case "FILTER":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		inc, ec2 := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if len(mat) == 0 || len(mat[0]) == 0 || len(inc) == 0 || len(inc[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nR, nC := len(mat), len(mat[0])
		var out [][]xlsxFormulaValue
		if len(inc) == nR && len(inc[0]) == 1 {
			for r := 0; r < nR; r++ {
				cv := inc[r][0]
				if cv.kind == xlsxValErr {
					return cv
				}
				b, bec := xlsxValToBool(cv)
				if bec != "" {
					return xlsxFormulaErrVal(bec)
				}
				if b {
					rowCopy := make([]xlsxFormulaValue, nC)
					copy(rowCopy, mat[r])
					out = append(out, rowCopy)
				}
			}
		} else if len(inc) == 1 && len(inc[0]) == nC {
			var keepCols []int
			for c := 0; c < nC; c++ {
				cv := inc[0][c]
				if cv.kind == xlsxValErr {
					return cv
				}
				b, bec := xlsxValToBool(cv)
				if bec != "" {
					return xlsxFormulaErrVal(bec)
				}
				if b {
					keepCols = append(keepCols, c)
				}
			}
			if len(keepCols) > 0 {
				out = make([][]xlsxFormulaValue, nR)
				for r := 0; r < nR; r++ {
					row := make([]xlsxFormulaValue, len(keepCols))
					for i, c := range keepCols {
						row[i] = mat[r][c]
					}
					out[r] = row
				}
			}
		} else {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if len(out) == 0 {
			if len(args) >= 3 {
				return e.evalExpr(args[2], sheetIdx, curRow, curCol)
			}
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		return xlsxMatrixToArrayValue(out)
	case "SORT":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if len(mat) == 0 || len(mat[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		sortIdxF, _, ec2 := numOpt(1, 1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		sortOrdF, _, ec3 := numOpt(2, 1)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		byCol, ec4 := boolOpt(3, false)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		sortIdx := int(sortIdxF)
		asc := sortOrdF >= 0
		nR, nC := len(mat), len(mat[0])
		if !byCol {
			if sortIdx < 1 || sortIdx > nC {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			order := make([]int, nR)
			for i := range order {
				order[i] = i
			}
			sort.SliceStable(order, func(i, j int) bool {
				cmp, _ := xlsxCompareScalar(mat[order[i]][sortIdx-1], mat[order[j]][sortIdx-1])
				if asc {
					return cmp < 0
				}
				return cmp > 0
			})
			out := make([][]xlsxFormulaValue, nR)
			for i, r := range order {
				out[i] = mat[r]
			}
			return xlsxMatrixToArrayValue(out)
		}
		if sortIdx < 1 || sortIdx > nR {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		order := make([]int, nC)
		for i := range order {
			order[i] = i
		}
		sort.SliceStable(order, func(i, j int) bool {
			cmp, _ := xlsxCompareScalar(mat[sortIdx-1][order[i]], mat[sortIdx-1][order[j]])
			if asc {
				return cmp < 0
			}
			return cmp > 0
		})
		out := make([][]xlsxFormulaValue, nR)
		for r := 0; r < nR; r++ {
			row := make([]xlsxFormulaValue, nC)
			for i, c := range order {
				row[i] = mat[r][c]
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "SORTBY":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if len(mat) == 0 || len(mat[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		nR, nC := len(mat), len(mat[0])
		type sortKey struct {
			vals []xlsxFormulaValue
			asc  bool
		}
		var keys []sortKey
		byCol := false
		for i := 1; i < len(args); i += 2 {
			km, kec := e.expandToMatrix(e.evalExpr(args[i], sheetIdx, curRow, curCol))
			if kec != "" {
				return xlsxFormulaErrVal(kec)
			}
			if len(km) == 0 || len(km[0]) == 0 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			asc := true
			if i+1 < len(args) {
				ov, _, oec := numOpt(i+1, 1)
				if oec != "" {
					return xlsxFormulaErrVal(oec)
				}
				asc = ov >= 0
			}
			var kv []xlsxFormulaValue
			if len(km) == nR && len(km[0]) == 1 {
				kv = make([]xlsxFormulaValue, nR)
				for r := 0; r < nR; r++ {
					kv[r] = km[r][0]
				}
			} else if len(km) == 1 && len(km[0]) == nC {
				byCol = true
				kv = km[0]
			} else {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			keys = append(keys, sortKey{vals: kv, asc: asc})
		}
		if !byCol {
			order := make([]int, nR)
			for i := range order {
				order[i] = i
			}
			sort.SliceStable(order, func(i, j int) bool {
				for _, k := range keys {
					cmp, _ := xlsxCompareScalar(k.vals[order[i]], k.vals[order[j]])
					if cmp != 0 {
						if k.asc {
							return cmp < 0
						}
						return cmp > 0
					}
				}
				return false
			})
			out := make([][]xlsxFormulaValue, nR)
			for i, r := range order {
				out[i] = mat[r]
			}
			return xlsxMatrixToArrayValue(out)
		}
		order := make([]int, nC)
		for i := range order {
			order[i] = i
		}
		sort.SliceStable(order, func(i, j int) bool {
			for _, k := range keys {
				cmp, _ := xlsxCompareScalar(k.vals[order[i]], k.vals[order[j]])
				if cmp != 0 {
					if k.asc {
						return cmp < 0
					}
					return cmp > 0
				}
			}
			return false
		})
		out := make([][]xlsxFormulaValue, nR)
		for r := 0; r < nR; r++ {
			row := make([]xlsxFormulaValue, nC)
			for i, c := range order {
				row[i] = mat[r][c]
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "UNIQUE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if len(mat) == 0 || len(mat[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		byCol, ec2 := boolOpt(1, false)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		exactOnce, ec3 := boolOpt(2, false)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		rowKey := func(vals []xlsxFormulaValue) string {
			var sb strings.Builder
			for _, v := range vals {
				sb.WriteByte(byte('0' + v.kind))
				sb.WriteByte(':')
				switch v.kind {
				case xlsxValNum:
					sb.WriteString(strconv.FormatFloat(v.num, 'g', 15, 64))
				case xlsxValStr:
					sb.WriteString(strings.ToLower(v.str))
				case xlsxValBool:
					if v.bval {
						sb.WriteByte('1')
					} else {
						sb.WriteByte('0')
					}
				case xlsxValErr:
					sb.WriteString(v.str)
				}
				sb.WriteByte('\x00')
			}
			return sb.String()
		}
		nR, nC := len(mat), len(mat[0])
		if !byCol {
			var out [][]xlsxFormulaValue
			if !exactOnce {
				seen := make(map[string]bool, nR)
				for r := 0; r < nR; r++ {
					k := rowKey(mat[r])
					if !seen[k] {
						seen[k] = true
						out = append(out, mat[r])
					}
				}
			} else {
				counts := make(map[string]int, nR)
				keys := make([]string, nR)
				for r := 0; r < nR; r++ {
					k := rowKey(mat[r])
					keys[r] = k
					counts[k]++
				}
				for r := 0; r < nR; r++ {
					if counts[keys[r]] == 1 {
						out = append(out, mat[r])
					}
				}
			}
			if len(out) == 0 {
				return xlsxFormulaErrVal(xlsxErrCalc)
			}
			return xlsxMatrixToArrayValue(out)
		}
		colBuf := make([]xlsxFormulaValue, nR)
		var keepCols []int
		if !exactOnce {
			seen := make(map[string]bool, nC)
			for c := 0; c < nC; c++ {
				for r := 0; r < nR; r++ {
					colBuf[r] = mat[r][c]
				}
				k := rowKey(colBuf)
				if !seen[k] {
					seen[k] = true
					keepCols = append(keepCols, c)
				}
			}
		} else {
			counts := make(map[string]int, nC)
			keys := make([]string, nC)
			for c := 0; c < nC; c++ {
				for r := 0; r < nR; r++ {
					colBuf[r] = mat[r][c]
				}
				k := rowKey(colBuf)
				keys[c] = k
				counts[k]++
			}
			for c := 0; c < nC; c++ {
				if counts[keys[c]] == 1 {
					keepCols = append(keepCols, c)
				}
			}
		}
		if len(keepCols) == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		out := make([][]xlsxFormulaValue, nR)
		for r := 0; r < nR; r++ {
			row := make([]xlsxFormulaValue, len(keepCols))
			for i, c := range keepCols {
				row[i] = mat[r][c]
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "XMATCH":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		needle := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if needle.kind == xlsxValErr {
			return needle
		}
		lMat, ec1 := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if len(lMat) == 0 || len(lMat[0]) == 0 || (len(lMat) > 1 && len(lMat[0]) > 1) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		var vec []xlsxFormulaValue
		if len(lMat) == 1 {
			vec = lMat[0]
		} else {
			vec = make([]xlsxFormulaValue, len(lMat))
			for r := range lMat {
				vec[r] = lMat[r][0]
			}
		}
		mmF, _, ec2 := numOpt(2, 0)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		smF, _, ec3 := numOpt(3, 1)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		matchMode, searchMode := int(mmF), int(smF)
		if searchMode == 2 || searchMode == -2 {
			if matchMode == 2 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if idx := xlsxBinarySearchVec(vec, needle, matchMode, searchMode == 2); idx >= 0 {
				return xlsxFormulaNumVal(float64(idx + 1))
			}
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		start, end, step := 0, len(vec), 1
		if searchMode == -1 {
			start, end, step = len(vec)-1, -1, -1
		}
		bestIdx := -1
		var bestVal xlsxFormulaValue
		for i := start; i != end; i += step {
			cand := vec[i]
			if matchMode == 2 && needle.kind == xlsxValStr {
				if cand.kind == xlsxValStr && xlsxWildcardMatch(needle.str, cand.str) {
					return xlsxFormulaNumVal(float64(i + 1))
				}
				continue
			}
			cmp, cec := xlsxCompareScalar(cand, needle)
			if cec != "" {
				continue
			}
			if cmp == 0 {
				return xlsxFormulaNumVal(float64(i + 1))
			}
			if matchMode == -1 && cmp < 0 && cand.kind == needle.kind {
				if bestIdx < 0 {
					bestIdx, bestVal = i, cand
				} else if c2, _ := xlsxCompareScalar(cand, bestVal); c2 > 0 {
					bestIdx, bestVal = i, cand
				}
			} else if matchMode == 1 && cmp > 0 && cand.kind == needle.kind {
				if bestIdx < 0 {
					bestIdx, bestVal = i, cand
				} else if c2, _ := xlsxCompareScalar(cand, bestVal); c2 < 0 {
					bestIdx, bestVal = i, cand
				}
			}
		}
		if bestIdx >= 0 {
			return xlsxFormulaNumVal(float64(bestIdx + 1))
		}
		return xlsxFormulaErrVal(xlsxErrNA)
	case "VSTACK":
		if len(args) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mats := make([][][]xlsxFormulaValue, len(args))
		maxCols := 0
		totalRows := 0
		for i, a := range args {
			m, ec := e.expandToMatrix(e.evalExpr(a, sheetIdx, curRow, curCol))
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			mats[i] = m
			totalRows += len(m)
			if len(m) > 0 && len(m[0]) > maxCols {
				maxCols = len(m[0])
			}
		}
		if totalRows == 0 || maxCols == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		out := make([][]xlsxFormulaValue, 0, totalRows)
		for _, m := range mats {
			for _, r := range m {
				row := make([]xlsxFormulaValue, maxCols)
				for c := 0; c < maxCols; c++ {
					if c < len(r) {
						row[c] = r[c]
					} else {
						row[c] = xlsxFormulaErrVal(xlsxErrNA)
					}
				}
				out = append(out, row)
			}
		}
		return xlsxMatrixToArrayValue(out)
	case "HSTACK":
		if len(args) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mats := make([][][]xlsxFormulaValue, len(args))
		maxRows := 0
		totalCols := 0
		for i, a := range args {
			m, ec := e.expandToMatrix(e.evalExpr(a, sheetIdx, curRow, curCol))
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			mats[i] = m
			if len(m) > maxRows {
				maxRows = len(m)
			}
			if len(m) > 0 {
				totalCols += len(m[0])
			}
		}
		if maxRows == 0 || totalCols == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		out := make([][]xlsxFormulaValue, maxRows)
		for r := 0; r < maxRows; r++ {
			row := make([]xlsxFormulaValue, 0, totalCols)
			for _, m := range mats {
				mc := 0
				if len(m) > 0 {
					mc = len(m[0])
				}
				for c := 0; c < mc; c++ {
					if r < len(m) {
						row = append(row, m[r][c])
					} else {
						row = append(row, xlsxFormulaErrVal(xlsxErrNA))
					}
				}
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "TAKE", "DROP":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if len(mat) == 0 || len(mat[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		nR, nC := len(mat), len(mat[0])
		rF, hasR, ec2 := numOpt(1, 0)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		cF, hasC, ec3 := numOpt(2, 0)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		rStart, rEnd := 0, nR
		cStart, cEnd := 0, nC
		if fn == "TAKE" {
			if hasR {
				rn := int(math.Trunc(rF))
				if rn == 0 {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				if rn > 0 {
					rEnd = min(nR, rn)
				} else {
					rStart = max(0, nR+rn)
				}
			}
			if hasC {
				cn := int(math.Trunc(cF))
				if cn == 0 {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				if cn > 0 {
					cEnd = min(nC, cn)
				} else {
					cStart = max(0, nC+cn)
				}
			}
		} else {
			if hasR {
				rn := int(math.Trunc(rF))
				if rn > 0 {
					rStart = min(nR, rn)
				} else if rn < 0 {
					rEnd = max(0, nR+rn)
				}
			}
			if hasC {
				cn := int(math.Trunc(cF))
				if cn > 0 {
					cStart = min(nC, cn)
				} else if cn < 0 {
					cEnd = max(0, nC+cn)
				}
			}
		}
		if rStart >= rEnd || cStart >= cEnd {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		out := make([][]xlsxFormulaValue, rEnd-rStart)
		for r := rStart; r < rEnd; r++ {
			row := make([]xlsxFormulaValue, cEnd-cStart)
			copy(row, mat[r][cStart:cEnd])
			out[r-rStart] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "CHOOSECOLS", "CHOOSEROWS":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if len(mat) == 0 || len(mat[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		nR, nC := len(mat), len(mat[0])
		limit := nC
		if fn == "CHOOSEROWS" {
			limit = nR
		}
		var indices []int
		for i := 1; i < len(args); i++ {
			im, iec := e.expandToMatrix(e.evalExpr(args[i], sheetIdx, curRow, curCol))
			if iec != "" {
				return xlsxFormulaErrVal(iec)
			}
			for _, row := range im {
				for _, cv := range row {
					if cv.kind == xlsxValErr {
						return cv
					}
					nf, nec := xlsxValToNumber(cv)
					if nec != "" {
						return xlsxFormulaErrVal(nec)
					}
					idx := int(math.Trunc(nf))
					if idx == 0 {
						return xlsxFormulaErrVal(xlsxErrValue)
					}
					if idx < 0 {
						idx = limit + idx + 1
					}
					if idx < 1 || idx > limit {
						return xlsxFormulaErrVal(xlsxErrValue)
					}
					indices = append(indices, idx-1)
				}
			}
		}
		if len(indices) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if fn == "CHOOSEROWS" {
			out := make([][]xlsxFormulaValue, len(indices))
			for i, r := range indices {
				rowCopy := make([]xlsxFormulaValue, nC)
				copy(rowCopy, mat[r])
				out[i] = rowCopy
			}
			return xlsxMatrixToArrayValue(out)
		}
		out := make([][]xlsxFormulaValue, nR)
		for r := 0; r < nR; r++ {
			row := make([]xlsxFormulaValue, len(indices))
			for i, c := range indices {
				row[i] = mat[r][c]
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "TOCOL", "TOROW":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		ignF, _, ec2 := numOpt(1, 0)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		ign := int(math.Trunc(ignF))
		if ign < 0 || ign > 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		scanByCol, ec3 := boolOpt(2, false)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		if len(mat) == 0 || len(mat[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		nR, nC := len(mat), len(mat[0])
		var vals []xlsxFormulaValue
		keep := func(v xlsxFormulaValue) bool {
			if (ign == 1 || ign == 3) && v.kind == xlsxValEmpty {
				return false
			}
			if (ign == 2 || ign == 3) && v.kind == xlsxValErr {
				return false
			}
			return true
		}
		if !scanByCol {
			for r := 0; r < nR; r++ {
				for c := 0; c < nC; c++ {
					if keep(mat[r][c]) {
						vals = append(vals, mat[r][c])
					}
				}
			}
		} else {
			for c := 0; c < nC; c++ {
				for r := 0; r < nR; r++ {
					if keep(mat[r][c]) {
						vals = append(vals, mat[r][c])
					}
				}
			}
		}
		if len(vals) == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		if fn == "TOROW" {
			return xlsxMatrixToArrayValue([][]xlsxFormulaValue{vals})
		}
		out := make([][]xlsxFormulaValue, len(vals))
		for i, v := range vals {
			out[i] = []xlsxFormulaValue{v}
		}
		return xlsxMatrixToArrayValue(out)
	case "WRAPROWS", "WRAPCOLS":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if len(mat) == 0 || len(mat[0]) == 0 || (len(mat) > 1 && len(mat[0]) > 1) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		wcF, _, ec2 := numOpt(1, 0)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		wc := int(math.Trunc(wcF))
		if wc < 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		padVal := xlsxFormulaErrVal(xlsxErrNA)
		if len(args) >= 3 {
			pv := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			if pv.kind != xlsxValEmpty {
				padVal = pv
			}
		}
		var vec []xlsxFormulaValue
		if len(mat) == 1 {
			vec = mat[0]
		} else {
			vec = make([]xlsxFormulaValue, len(mat))
			for r := range mat {
				vec[r] = mat[r][0]
			}
		}
		groups := (len(vec) + wc - 1) / wc
		if fn == "WRAPROWS" {
			out := make([][]xlsxFormulaValue, groups)
			for g := 0; g < groups; g++ {
				row := make([]xlsxFormulaValue, wc)
				for k := 0; k < wc; k++ {
					idx := g*wc + k
					if idx < len(vec) {
						row[k] = vec[idx]
					} else {
						row[k] = padVal
					}
				}
				out[g] = row
			}
			return xlsxMatrixToArrayValue(out)
		}
		out := make([][]xlsxFormulaValue, wc)
		for r := 0; r < wc; r++ {
			row := make([]xlsxFormulaValue, groups)
			for g := 0; g < groups; g++ {
				idx := g*wc + r
				if idx < len(vec) {
					row[g] = vec[idx]
				} else {
					row[g] = padVal
				}
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "EXPAND":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if len(mat) == 0 || len(mat[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		srcR, srcC := len(mat), len(mat[0])
		rF, hasR, ec2 := numOpt(1, float64(srcR))
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		cF, hasC, ec3 := numOpt(2, float64(srcC))
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		dstR, dstC := srcR, srcC
		if hasR {
			dstR = int(math.Trunc(rF))
		}
		if hasC {
			dstC = int(math.Trunc(cF))
		}
		if dstR < srcR || dstC < srcC || dstR*dstC > 1000000 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		padVal := xlsxFormulaErrVal(xlsxErrNA)
		if len(args) >= 4 {
			pv := e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol))
			if pv.kind != xlsxValEmpty {
				padVal = pv
			}
		}
		out := make([][]xlsxFormulaValue, dstR)
		for r := 0; r < dstR; r++ {
			row := make([]xlsxFormulaValue, dstC)
			for c := 0; c < dstC; c++ {
				if r < srcR && c < srcC {
					row[c] = mat[r][c]
				} else {
					row[c] = padVal
				}
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "RANDARRAY":
		rF, _, ec1 := numOpt(0, 1)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		cF, _, ec2 := numOpt(1, 1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		minV, _, ec3 := numOpt(2, 0)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		maxV, _, ec4 := numOpt(3, 1)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		whole, ec5 := boolOpt(4, false)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		nR, nC := int(math.Trunc(rF)), int(math.Trunc(cF))
		if nR < 1 || nC < 1 || nR*nC > 1000000 || minV > maxV {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if whole && (math.Trunc(minV) != minV || math.Trunc(maxV) != maxV) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		out := make([][]xlsxFormulaValue, nR)
		for r := 0; r < nR; r++ {
			row := make([]xlsxFormulaValue, nC)
			for c := 0; c < nC; c++ {
				if whole {
					lo, hi := int64(minV), int64(maxV)
					row[c] = xlsxFormulaNumVal(float64(lo + rand.Int64N(hi-lo+1)))
				} else {
					row[c] = xlsxFormulaNumVal(minV + rand.Float64()*(maxV-minV))
				}
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "TEXTSPLIT":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		tv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if tv.kind == xlsxValErr {
			return tv
		}
		text := xlsxValToString(tv)
		colDelims, ec1 := strListArg(1)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		rowDelims, ec2 := strListArg(2)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		ignEmpty, ec3 := boolOpt(3, false)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		mmF, _, ec4 := numOpt(4, 0)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		ignoreCase := int(mmF) == 1
		padVal := xlsxFormulaErrVal(xlsxErrNA)
		if len(args) >= 6 {
			pv := e.derefScalar(e.evalExpr(args[5], sheetIdx, curRow, curCol))
			if pv.kind != xlsxValEmpty {
				padVal = pv
			}
		}
		var rowStrs []string
		if len(rowDelims) > 0 {
			rowStrs = xlsxSplitByDelims(text, rowDelims, ignEmpty, ignoreCase)
		} else {
			rowStrs = []string{text}
		}
		rows := make([][]string, len(rowStrs))
		maxCols := 0
		for i, rs := range rowStrs {
			var cols []string
			if len(colDelims) > 0 {
				cols = xlsxSplitByDelims(rs, colDelims, ignEmpty, ignoreCase)
			} else {
				cols = []string{rs}
			}
			rows[i] = cols
			if len(cols) > maxCols {
				maxCols = len(cols)
			}
		}
		if len(rows) == 0 || maxCols == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		out := make([][]xlsxFormulaValue, len(rows))
		for r := range rows {
			row := make([]xlsxFormulaValue, maxCols)
			for c := 0; c < maxCols; c++ {
				if c < len(rows[r]) {
					row[c] = xlsxFormulaStrVal(rows[r][c])
				} else {
					row[c] = padVal
				}
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "TEXTBEFORE", "TEXTAFTER":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		tv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if tv.kind == xlsxValErr {
			return tv
		}
		text := xlsxValToString(tv)
		delims, ec1 := strListArg(1)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		instF, _, ec2 := numOpt(2, 1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		inst := int(math.Trunc(instF))
		if inst == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mmF, _, ec3 := numOpt(3, 0)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		ignoreCase := int(mmF) == 1
		meF, _, ec4 := numOpt(4, 0)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		matchEnd := int(meF) == 1
		if len(delims) == 0 {
			if fn == "TEXTBEFORE" {
				if inst > 0 {
					return xlsxFormulaStrVal("")
				}
				return xlsxFormulaStrVal(text)
			}
			if inst > 0 {
				return xlsxFormulaStrVal(text)
			}
			return xlsxFormulaStrVal("")
		}
		matches := xlsxFindAllDelimMatches(text, delims, ignoreCase)
		var pos [2]int
		found := false
		if inst > 0 {
			if inst <= len(matches) {
				pos = matches[inst-1]
				found = true
			} else if matchEnd && inst == len(matches)+1 {
				if fn == "TEXTBEFORE" {
					return xlsxFormulaStrVal(text)
				}
				return xlsxFormulaStrVal("")
			}
		} else {
			idx := len(matches) + inst
			if idx >= 0 && idx < len(matches) {
				pos = matches[idx]
				found = true
			} else if matchEnd && idx == -1 {
				if fn == "TEXTBEFORE" {
					return xlsxFormulaStrVal("")
				}
				return xlsxFormulaStrVal(text)
			}
		}
		if !found {
			if len(args) >= 6 {
				nf := e.derefScalar(e.evalExpr(args[5], sheetIdx, curRow, curCol))
				if nf.kind != xlsxValEmpty {
					return nf
				}
			}
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		if fn == "TEXTBEFORE" {
			return xlsxFormulaStrVal(text[:pos[0]])
		}
		return xlsxFormulaStrVal(text[pos[1]:])
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnRegex 实现Excel365纯Go正则表达式函数REGEXTEST、REGEXEXTRACT与REGEXREPLACE
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 正则函数计算结果
func (e *xlsxFormulaEval) fnRegex(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	strArg := func(i int) (string, string) {
		if i >= len(args) {
			return "", xlsxErrValue
		}
		v := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
		if v.kind == xlsxValErr {
			return "", v.str
		}
		return xlsxValToString(v), ""
	}
	numOpt := func(i int, def float64) (float64, string) {
		if i >= len(args) {
			return def, ""
		}
		v := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
		if v.kind == xlsxValEmpty {
			return def, ""
		}
		return xlsxValToNumber(v)
	}
	compile := func(pattern string, caseIns bool) (*regexp.Regexp, string) {
		if caseIns {
			pattern = "(?i)" + pattern
		}
		if e.regexCache == nil {
			e.regexCache = make(map[string]*regexp.Regexp)
		}
		if re, ok := e.regexCache[pattern]; ok {
			return re, ""
		}
		re, err := regexp.Compile(pattern)
		if err != nil {
			return nil, xlsxErrValue
		}
		e.regexCache[pattern] = re
		return re, ""
	}
	switch fn {
	case "REGEXTEST":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		text, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		pat, ec2 := strArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		csF, ec3 := numOpt(2, 0)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		re, cec := compile(pat, int(csF) == 1)
		if cec != "" {
			return xlsxFormulaErrVal(cec)
		}
		return xlsxFormulaBoolVal(re.MatchString(text))
	case "REGEXEXTRACT":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		text, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		pat, ec2 := strArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		rmF, ec3 := numOpt(2, 0)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		csF, ec4 := numOpt(3, 0)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		re, cec := compile(pat, int(csF) == 1)
		if cec != "" {
			return xlsxFormulaErrVal(cec)
		}
		mode := int(rmF)
		switch mode {
		case 0:
			loc := re.FindStringIndex(text)
			if loc == nil {
				return xlsxFormulaErrVal(xlsxErrNA)
			}
			return xlsxFormulaStrVal(text[loc[0]:loc[1]])
		case 1:
			all := re.FindAllString(text, -1)
			if len(all) == 0 {
				return xlsxFormulaErrVal(xlsxErrNA)
			}
			row := make([]xlsxFormulaValue, len(all))
			for i, m := range all {
				row[i] = xlsxFormulaStrVal(m)
			}
			return xlsxMatrixToArrayValue([][]xlsxFormulaValue{row})
		case 2:
			sub := re.FindStringSubmatch(text)
			if sub == nil {
				return xlsxFormulaErrVal(xlsxErrNA)
			}
			if len(sub) == 1 {
				return xlsxFormulaStrVal(sub[0])
			}
			row := make([]xlsxFormulaValue, len(sub)-1)
			for i, m := range sub[1:] {
				row[i] = xlsxFormulaStrVal(m)
			}
			return xlsxMatrixToArrayValue([][]xlsxFormulaValue{row})
		default:
			return xlsxFormulaErrVal(xlsxErrValue)
		}
	case "REGEXREPLACE":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		text, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		pat, ec2 := strArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		repl, ec3 := strArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		occF, ec4 := numOpt(3, 0)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		csF, ec5 := numOpt(4, 0)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		re, cec := compile(pat, int(csF) == 1)
		if cec != "" {
			return xlsxFormulaErrVal(cec)
		}
		occ := int(math.Trunc(occF))
		if occ == 0 {
			return xlsxFormulaStrVal(re.ReplaceAllString(text, repl))
		}
		locs := re.FindAllStringSubmatchIndex(text, -1)
		if len(locs) == 0 {
			return xlsxFormulaStrVal(text)
		}
		targetIdx := occ - 1
		if occ < 0 {
			targetIdx = len(locs) + occ
		}
		if targetIdx < 0 || targetIdx >= len(locs) {
			return xlsxFormulaStrVal(text)
		}
		loc := locs[targetIdx]
		expanded := re.ExpandString(nil, repl, text, loc)
		return xlsxFormulaStrVal(text[:loc[0]] + string(expanded) + text[loc[1]:])
	}
	return xlsxFormulaErrVal(xlsxErrName)
}
