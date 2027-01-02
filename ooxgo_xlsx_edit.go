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
	"fmt"
	"math"
	"math/bits"
	"sort"
	"strconv"
	"strings"
	"time"
	"unicode"
	"unicode/utf16"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
)

// CellRange稀疏裁剪触发阈值常量
const (
	xlsxRangeDenseTriggerCells = 1 << 20
)

// CellRangeDirectionUp 等常量定义CellRange边界跳跃的四个方向
const (
	// CellRangeDirectionUp 表示向上跳跃至数据块边界
	CellRangeDirectionUp CellRangeDirection = iota
	// CellRangeDirectionDown 表示向下跳跃至数据块边界
	CellRangeDirectionDown
	// CellRangeDirectionLeft 表示向左跳跃至数据块边界
	CellRangeDirectionLeft
	// CellRangeDirectionRight 表示向右跳跃至数据块边界
	CellRangeDirectionRight
)

// CellSpecialBlanks 等常量定义SpecialCells筛选目标单元格语义类别
const (
	// CellSpecialBlanks 表示空白单元格
	CellSpecialBlanks CellSpecialType = iota
	// CellSpecialConstants 表示非公式常量单元格
	CellSpecialConstants
	// CellSpecialFormulas 表示包含公式的单元格
	CellSpecialFormulas
	// CellSpecialErrors 表示错误值单元格
	CellSpecialErrors
	// CellSpecialVisible 表示未处于隐藏行或隐藏列的可见单元格
	CellSpecialVisible
)

// CellBorderTop 等常量定义CellRange批量边框设置的目标边位
const (
	// CellBorderTop 表示区域上边框
	CellBorderTop CellBorderSide = iota
	// CellBorderRight 表示区域右边框
	CellBorderRight
	// CellBorderBottom 表示区域下边框
	CellBorderBottom
	// CellBorderLeft 表示区域左边框
	CellBorderLeft
	// CellBorderOutline 表示区域外框四边
	CellBorderOutline
	// CellBorderInside 表示区域内部横竖分隔边框
	CellBorderInside
	// CellBorderAll 表示区域全部内外边框
	CellBorderAll
)

// SheetPasteAll 等常量定义选择性粘贴内容过滤模式
const (
	// SheetPasteAll 表示粘贴全部值、公式与样式
	SheetPasteAll SheetPasteMode = iota
	// SheetPasteValues 表示仅粘贴单元格值
	SheetPasteValues
	// SheetPasteFormats 表示仅粘贴单元格样式格式
	SheetPasteFormats
	// SheetPasteFormulas 表示仅粘贴公式与值而不覆写样式
	SheetPasteFormulas
	// SheetPasteValuesAndNumberFormats 表示粘贴值与数字格式
	SheetPasteValuesAndNumberFormats
	// SheetPasteFormulasAndNumberFormats 表示粘贴公式与数字格式
	SheetPasteFormulasAndNumberFormats
)

// SheetPasteOpNone 等常量定义选择性粘贴时的数值算术叠加运算
const (
	// SheetPasteOpNone 表示直接覆盖不执行算术运算
	SheetPasteOpNone SheetPasteOp = iota
	// SheetPasteOpAdd 表示目标值加源值
	SheetPasteOpAdd
	// SheetPasteOpSubtract 表示目标值减源值
	SheetPasteOpSubtract
	// SheetPasteOpMultiply 表示目标值乘源值
	SheetPasteOpMultiply
	// SheetPasteOpDivide 表示目标值除源值
	SheetPasteOpDivide
)

// SheetFillDefault 等常量定义AutoFill与FillSeries自动填充序列模式
const (
	// SheetFillDefault 表示智能推断序列或复制填充
	SheetFillDefault SheetFillType = iota
	// SheetFillCopy 表示仅循环复制源序列
	SheetFillCopy
	// SheetFillSeries 表示自动识别序列外推
	SheetFillSeries
	// SheetFillLinear 表示线性等差外推
	SheetFillLinear
	// SheetFillGrowth 表示几何等比外推
	SheetFillGrowth
	// SheetFillDays 表示按自然日递增填充日期
	SheetFillDays
	// SheetFillWeekdays 表示按工作日递增填充日期
	SheetFillWeekdays
	// SheetFillMonths 表示按月递增填充日期
	SheetFillMonths
	// SheetFillYears 表示按年递增填充日期
	SheetFillYears
)

// SheetFillDateDay 等常量定义日期序列填充的时间步进单位
const (
	// SheetFillDateDay 表示按日递进
	SheetFillDateDay SheetFillDateUnit = iota
	// SheetFillDateWeekday 表示按工作日递进（跳过周六周日）
	SheetFillDateWeekday
	// SheetFillDateMonth 表示按自然月递进
	SheetFillDateMonth
	// SheetFillDateYear 表示按自然年递进
	SheetFillDateYear
)

// SheetSubtotalAverage 等常量定义工作表分类汇总SUBTOTAL函数编号
const (
	// SheetSubtotalAverage 表示SUBTOTAL平均值函数(1)
	SheetSubtotalAverage SheetSubtotalFunc = 1
	// SheetSubtotalCount 表示SUBTOTAL数值计数函数(2)
	SheetSubtotalCount SheetSubtotalFunc = 2
	// SheetSubtotalCountA 表示SUBTOTAL非空计数函数(3)
	SheetSubtotalCountA SheetSubtotalFunc = 3
	// SheetSubtotalMax 表示SUBTOTAL最大值函数(4)
	SheetSubtotalMax SheetSubtotalFunc = 4
	// SheetSubtotalMin 表示SUBTOTAL最小值函数(5)
	SheetSubtotalMin SheetSubtotalFunc = 5
	// SheetSubtotalProduct 表示SUBTOTAL乘积函数(6)
	SheetSubtotalProduct SheetSubtotalFunc = 6
	// SheetSubtotalStdev 表示SUBTOTAL样本标准差函数(7)
	SheetSubtotalStdev SheetSubtotalFunc = 7
	// SheetSubtotalStdevP 表示SUBTOTAL总体标准差函数(8)
	SheetSubtotalStdevP SheetSubtotalFunc = 8
	// SheetSubtotalSum 表示SUBTOTAL求和函数(9)
	SheetSubtotalSum SheetSubtotalFunc = 9
	// SheetSubtotalVar 表示SUBTOTAL样本方差函数(10)
	SheetSubtotalVar SheetSubtotalFunc = 10
	// SheetSubtotalVarP 表示SUBTOTAL总体方差函数(11)
	SheetSubtotalVarP SheetSubtotalFunc = 11
)

// xlsxAutoFillLists 保存Excel内置中英文星期与月份自动填充循环序列
var xlsxAutoFillLists = [][]string{
	{"Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"},
	{"Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"},
	{"Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"},
	{"January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December"},
	{"周一", "周二", "周三", "周四", "周五", "周六", "周日"},
	{"星期一", "星期二", "星期三", "星期四", "星期五", "星期六", "星期日"},
	{"一月", "二月", "三月", "四月", "五月", "六月", "七月", "八月", "九月", "十月", "十一月", "十二月"},
}

// CellRangeDirection 表示CellRange.End边界跳跃方向
type CellRangeDirection uint8

// CellSpecialType 表示CellRange.SpecialCells筛选目标类型
type CellSpecialType uint8

// CellBorderSide 表示CellRange批量边框设置边位枚举
type CellBorderSide uint8

// SheetPasteMode 表示PasteSpecial粘贴内容模式
type SheetPasteMode uint8

// SheetPasteOp 表示PasteSpecial算术运算模式
type SheetPasteOp uint8

// SheetFillType 表示AutoFill与FillSeries序列填充模式
type SheetFillType uint8

// SheetFillDateUnit 表示日期序列步进单位
type SheetFillDateUnit uint8

// SheetSubtotalFunc 表示SUBTOTAL分类汇总聚合函数编号
type SheetSubtotalFunc int

// SheetPasteSpecialOptions 配置PasteSpecial的内容模式、算术运算、转置与跳过空单元格选项
type SheetPasteSpecialOptions struct {
	Mode       SheetPasteMode
	Operation  SheetPasteOp
	Transpose  bool
	SkipBlanks bool
}

// SheetFillSeriesOptions 配置FillSeries的序列类型、日期单位、步长、终止值、按行方向与趋势拟合选项
type SheetFillSeriesOptions struct {
	Type     SheetFillType
	DateUnit SheetFillDateUnit
	Step     float64
	Stop     *float64
	ByRows   bool
	Trend    bool
}

// SheetTextToColumnsOptions 配置TextToColumns的分隔符分列或固定宽度分列选项与目标起始区域
type SheetTextToColumnsOptions struct {
	FixedWidths          []int
	Delimiters           string
	Tab                  bool
	Semicolon            bool
	Comma                bool
	Space                bool
	ConsecutiveDelimiter bool
	TextQualifier        rune
	Destination          *CellRange
}

// SheetSubtotalOptions 配置工作表级分类汇总的替换已有汇总、汇总行位置与组间分页符选项
type SheetSubtotalOptions struct {
	Replace          bool
	SummaryBelowData *bool
	PageBreaks       bool
}

// NewCellRichValue 构造带自定义类型标签与显示文本的结构化富值对象
// 入参: typeName 富值类型标签(如"_stocks"/"_geography"/"_richValue"), displayText 单元格显示文本
// 返回: *CellRichValue 新建的结构化富值指针
func NewCellRichValue(typeName, displayText string) *CellRichValue {
	if strings.TrimSpace(typeName) == "" {
		typeName = "_richValue"
	}
	return &CellRichValue{
		TypeName:    typeName,
		DisplayText: displayText,
		Fields:      make(map[string]any),
	}
}

// NewCellErrorRichValue 构造携带结构化错误码、描述信息与子类型的错误富值对象
// 入参: errorCode Excel错误码(如"#FIELD!"/"#CALC!"/"#CONNECT!"), message 错误说明, subType 错误子类型标识
// 返回: *CellRichValue 错误富值指针
func NewCellErrorRichValue(errorCode, message, subType string) *CellRichValue {
	if strings.TrimSpace(errorCode) == "" {
		errorCode = "#VALUE!"
	}
	return &CellRichValue{
		TypeName:     "_error",
		DisplayText:  errorCode,
		IsError:      true,
		ErrorCode:    errorCode,
		ErrorMessage: message,
		ErrorSubType: subType,
		Fields:       make(map[string]any),
	}
}

// xlsxRangeIsCellEmpty 判断单元格是否语义为空（无值、无公式、无富文本、无内嵌图片与富值）
// 入参: c 目标单元格
// 返回: bool 是否为空单元格
func xlsxRangeIsCellEmpty(c Cell) bool {
	return c.Type == CellEmpty && c.Text == "" && c.Raw == "" && c.formula() == "" && len(c.richText()) == 0 && c.image() == nil && c.richValue() == nil
}

// xlsxRangeCellToGoVal 将单元格语义值转换为对应的Go原生值（nil/float64/bool/string）
// 入参: c 目标单元格, date1904 是否启用1904日期历法
// 返回: any Go原生值
func xlsxRangeCellToGoVal(c Cell, date1904 bool) any {
	if xlsxRangeIsCellEmpty(c) {
		return nil
	}
	switch c.Type {
	case CellNumber:
		if fv, err := strconv.ParseFloat(strings.TrimSpace(c.Raw), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			return fv
		}
		if fv, err := strconv.ParseFloat(strings.TrimSpace(c.Text), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			return fv
		}
		return c.Text
	case CellDate:
		if fv, err := strconv.ParseFloat(strings.TrimSpace(c.Raw), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			return xlsxSerialToTime(fv, date1904)
		}
		return c.Text
	case CellBool:
		raw := strings.TrimSpace(c.Raw)
		return raw == "1" || strings.EqualFold(raw, "true") || strings.EqualFold(strings.TrimSpace(c.Text), "true")
	case CellError:
		if c.Text != "" {
			return c.Text
		}
		return c.Raw
	default:
		if c.Text != "" {
			return c.Text
		}
		return c.Raw
	}
}

// xlsxRangeCellToFloat 提取单元格的有限浮点数值（支持数值与日期序列号）
// 入参: c 目标单元格
// 返回: float64 浮点数值, bool 是否为有效数值
func xlsxRangeCellToFloat(c Cell) (float64, bool) {
	if c.Type != CellNumber && c.Type != CellDate {
		return 0, false
	}
	raw := strings.TrimSpace(c.Raw)
	if raw == "" {
		raw = strings.TrimSpace(c.Text)
	}
	fv, err := strconv.ParseFloat(raw, 64)
	if err != nil || math.IsNaN(fv) || math.IsInf(fv, 0) {
		return 0, false
	}
	return fv, true
}

// xlsxApplyPasteOp 对目标与源单元格执行选择性粘贴四则运算并返回结果或除零错误码
// 入参: dstCell 目标原单元格, srcCell 源单元格, op 算术运算类型
// 返回: float64 计算结果, string 错误码(非空表示运算错误), bool 是否适用数值运算
func xlsxApplyPasteOp(dstCell, srcCell Cell, op SheetPasteOp) (float64, string, bool) {
	if op == SheetPasteOpNone {
		return 0, "", false
	}
	sv, okS := xlsxRangeCellToFloat(srcCell)
	if !okS {
		return 0, "", false
	}
	dv, okD := xlsxRangeCellToFloat(dstCell)
	if !okD {
		if xlsxRangeIsCellEmpty(dstCell) {
			dv = 0
		} else {
			return 0, "", false
		}
	}
	switch op {
	case SheetPasteOpAdd:
		return dv + sv, "", true
	case SheetPasteOpSubtract:
		return dv - sv, "", true
	case SheetPasteOpMultiply:
		return dv * sv, "", true
	case SheetPasteOpDivide:
		if sv == 0 {
			return 0, "#DIV/0!", true
		}
		return dv / sv, "", true
	default:
		return 0, "", false
	}
}

// xlsxParseTextSequenceToken 提取文本末尾或中段数字序号（支持Q1、第1项、Item 01等模式）
// 入参: s 原始文本字符串
// 返回: string 前缀, int 序号数值, int 数字最小补零宽度, string 后缀, bool 是否命中文本序号模式
func xlsxParseTextSequenceToken(s string) (string, int, int, string, bool) {
	runes := []rune(s)
	end := len(runes) - 1
	for end >= 0 && !unicode.IsDigit(runes[end]) {
		end--
	}
	if end < 0 {
		return "", 0, 0, "", false
	}
	start := end
	for start > 0 && unicode.IsDigit(runes[start-1]) {
		start--
	}
	numStr := string(runes[start : end+1])
	v, err := strconv.Atoi(numStr)
	if err != nil {
		return "", 0, 0, "", false
	}
	width := 0
	if len(numStr) > 1 && numStr[0] == '0' {
		width = len(numStr)
	}
	return string(runes[:start]), v, width, string(runes[end+1:]), true
}

// xlsxAdvanceDateByUnit 按指定日期步进单位推进时间值（工作日模式采用O(1)数学计算）
// 入参: t 基准时间, unit 步进单位(日/工作日/月/年), step 步进增量（可正可负）
// 返回: time.Time 推进后的时间值
func xlsxAdvanceDateByUnit(t time.Time, unit SheetFillDateUnit, step int) time.Time {
	switch unit {
	case SheetFillDateWeekday:
		if step == 0 {
			return t
		}
		wd := t.Weekday()
		var deltaDays int64
		if step > 0 {
			k := int64(step)
			switch wd {
			case time.Saturday:
				deltaDays = 2 + ((k-1)/5)*7 + (k-1)%5
			case time.Sunday:
				deltaDays = 1 + ((k-1)/5)*7 + (k-1)%5
			default:
				dayIdx := int64(wd) - 1
				total := dayIdx + k
				deltaDays = (total/5)*7 + total%5 - dayIdx
			}
		} else {
			k := -int64(step)
			switch wd {
			case time.Sunday:
				deltaDays = -(2 + ((k-1)/5)*7 + (k-1)%5)
			case time.Saturday:
				deltaDays = -(1 + ((k-1)/5)*7 + (k-1)%5)
			default:
				revIdx := 5 - int64(wd)
				total := revIdx + k
				deltaDays = -((total/5)*7 + total%5 - revIdx)
			}
		}
		if deltaDays > int64(math.MaxInt) {
			deltaDays = int64(math.MaxInt)
		} else if deltaDays < int64(math.MinInt) {
			deltaDays = int64(math.MinInt)
		}
		return t.AddDate(0, 0, int(deltaDays))
	case SheetFillDateMonth:
		return t.AddDate(0, step, 0)
	case SheetFillDateYear:
		return t.AddDate(step, 0, 0)
	default:
		return t.AddDate(0, 0, step)
	}
}

// xlsxMatchAutoFillList 检查一组文本是否命中内置星期或月份循环列表并返回列表索引、首项位置与步长
// 入参: texts 源文本切片
// 返回: int 命中列表下标(-1表示未命中), int 首项位置, int 步长
func xlsxMatchAutoFillList(texts []string) (int, int, int) {
	if len(texts) == 0 {
		return -1, 0, 0
	}
	for li, lst := range xlsxAutoFillLists {
		n := len(lst)
		positions := make([]int, len(texts))
		matched := true
		for i, txt := range texts {
			pos := -1
			for j, item := range lst {
				if strings.EqualFold(strings.TrimSpace(txt), item) {
					pos = j
					break
				}
			}
			if pos < 0 {
				matched = false
				break
			}
			positions[i] = pos
		}
		if !matched {
			continue
		}
		step := 1
		if len(positions) >= 2 {
			step = (positions[1] - positions[0] + n) % n
			if step == 0 {
				step = n
			}
		}
		return li, positions[0], step
	}
	return -1, 0, 0
}

// xlsxFormatTextSequence 生成带前缀、序号、补零宽度与后缀的文本序号字符串
// 入参: prefix 前缀, num 序号数值, width 最小宽度(0表示不补零), suffix 后缀
// 返回: string 拼接后的序号文本
func xlsxFormatTextSequence(prefix string, num, width int, suffix string) string {
	numStr := strconv.Itoa(num)
	if width > len(numStr) && num >= 0 {
		numStr = strings.Repeat("0", width-len(numStr)) + numStr
	}
	return prefix + numStr + suffix
}

// xlsxResetClonedFormulaMeta 重置克隆到新位置的单元格共享公式、数组公式与动态溢出元数据
// 入参: c 目标单元格指针
func xlsxResetClonedFormulaMeta(c *Cell) {
	if c == nil {
		return
	}
	if c.Extra != nil {
		c.Extra.FormulaType = ""
		c.Extra.FormulaRef = ""
		c.Extra.FormulaSharedIndex = -1
		c.Extra.sharedShiftedFormula = ""
		c.Extra.SpillRef = ""
	}
	c.DynamicArray = false
	c.IsSpill = false
}

// xlsxAdjustLocalCellRange 按局部行或列移位通道平移或沿边界拆分矩形区域
// 入参: m 原始零基矩形区域, rng 发生局部移位的区域, shiftAxisRow true表示垂直移位，false表示水平移位, delta 正值插入，负值删除
// 返回: []CellRange 调整后的有效矩形切片
func xlsxAdjustLocalCellRange(m, rng CellRange, shiftAxisRow bool, delta int) []CellRange {
	if delta == 0 || m.EndRow < m.StartRow || m.EndCol < m.StartCol {
		return nil
	}
	if shiftAxisRow {
		if m.EndCol < rng.StartCol || m.StartCol > rng.EndCol || m.EndRow < rng.StartRow {
			return []CellRange{m}
		}
		var out []CellRange
		if m.StartCol < rng.StartCol {
			out = append(out, CellRange{StartRow: m.StartRow, StartCol: m.StartCol, EndRow: m.EndRow, EndCol: rng.StartCol - 1})
		}
		mid := CellRange{StartRow: m.StartRow, StartCol: max(m.StartCol, rng.StartCol), EndRow: m.EndRow, EndCol: min(m.EndCol, rng.EndCol)}
		if adj, ok := xlsxAdjustCellRange(mid, true, rng.StartRow, delta); ok {
			out = append(out, adj)
		}
		if m.EndCol > rng.EndCol {
			out = append(out, CellRange{StartRow: m.StartRow, StartCol: rng.EndCol + 1, EndRow: m.EndRow, EndCol: m.EndCol})
		}
		return out
	}
	if m.EndRow < rng.StartRow || m.StartRow > rng.EndRow || m.EndCol < rng.StartCol {
		return []CellRange{m}
	}
	var out []CellRange
	if m.StartRow < rng.StartRow {
		out = append(out, CellRange{StartRow: m.StartRow, StartCol: m.StartCol, EndRow: rng.StartRow - 1, EndCol: m.EndCol})
	}
	mid := CellRange{StartRow: max(m.StartRow, rng.StartRow), StartCol: m.StartCol, EndRow: min(m.EndRow, rng.EndRow), EndCol: m.EndCol}
	if adj, ok := xlsxAdjustCellRange(mid, false, rng.StartCol, delta); ok {
		out = append(out, adj)
	}
	if m.EndRow > rng.EndRow {
		out = append(out, CellRange{StartRow: rng.EndRow + 1, StartCol: m.StartCol, EndRow: m.EndRow, EndCol: m.EndCol})
	}
	return out
}

// xlsxRewriteFormulaForRangeShiftWithSheets 在携带工作簿表顺序列表的前提下按局部移位精准重定向同表、跨表、3D、整行与整列引用
// 入参: formula 原始公式字符串, curSheet 公式所属工作表名, targetSheet 发生移位的目标工作表名, sheetNames 工作簿工作表顺序切片(可为空), rng 发生插入或删除的零基区域, shiftAxisRow true表示垂直下/上移，false表示水平右/左移, delta 正值表示插入移位，负值表示删除移位
// 返回: string 重定向后的公式字符串
func xlsxRewriteFormulaForRangeShiftWithSheets(formula, curSheet, targetSheet string, sheetNames []string, rng CellRange, shiftAxisRow bool, delta int) string {
	return xlsxRewriteFormulaForRangeShiftWithSheetsCtx(formula, curSheet, targetSheet, sheetNames, rng, shiftAxisRow, delta, nil)
}

// xlsxRewriteFormulaForRangeShiftWithSheetsCtx 在保护局部变量、定义名称与受控超界坐标的前提下按局部移位重定向公式引用
// 入参: formula 原始公式字符串, curSheet 公式所属工作表名, targetSheet 发生移位的目标工作表名, sheetNames 工作簿工作表顺序切片(可为空), rng 发生插入或删除的零基区域, shiftAxisRow true表示垂直下/上移，false表示水平右/左移, delta 正值表示插入移位，负值表示删除移位, ctx 引用改写上下文
// 返回: string 重定向后的公式字符串
func xlsxRewriteFormulaForRangeShiftWithSheetsCtx(formula, curSheet, targetSheet string, sheetNames []string, rng CellRange, shiftAxisRow bool, delta int, ctx *xlsxRefRewriteCtx) string {
	if formula == "" || delta == 0 {
		return formula
	}
	rctx := xlsxMergeRewriteCtxWithLocals(ctx, formula)
	isSameSheet := strings.EqualFold(curSheet, targetSheet)
	sheetMatchesTarget := func(spec string, is3D bool) bool {
		if strings.ContainsRune(spec, '[') || strings.ContainsRune(spec, ']') {
			return false
		}
		if !is3D {
			colon := strings.IndexByte(spec, ':')
			if colon < 0 {
				return strings.EqualFold(spec, targetSheet)
			}
			is3D = true
		}
		colon := strings.IndexByte(spec, ':')
		if colon <= 0 || colon >= len(spec)-1 {
			return strings.EqualFold(spec, targetSheet)
		}
		s1 := spec[:colon]
		s2 := spec[colon+1:]
		if strings.EqualFold(s1, targetSheet) || strings.EqualFold(s2, targetSheet) {
			return true
		}
		if len(sheetNames) == 0 {
			return false
		}
		i1, i2, it := -1, -1, -1
		for idx, sn := range sheetNames {
			if i1 < 0 && strings.EqualFold(sn, s1) {
				i1 = idx
			}
			if i2 < 0 && strings.EqualFold(sn, s2) {
				i2 = idx
			}
			if it < 0 && strings.EqualFold(sn, targetSheet) {
				it = idx
			}
		}
		if i1 < 0 || i2 < 0 || it < 0 {
			return false
		}
		if i1 > i2 {
			i1, i2 = i2, i1
		}
		return it >= i1 && it <= i2
	}
	shiftCoord := func(row, col int) (int, int, bool) {
		if shiftAxisRow {
			if col < rng.StartCol || col > rng.EndCol {
				return row, col, true
			}
			if delta > 0 {
				if row >= rng.StartRow {
					if row > math.MaxInt-delta {
						return 0, 0, false
					}
					return row + delta, col, true
				}
				return row, col, true
			}
			delCnt := -delta
			if row >= rng.StartRow && row < rng.StartRow+delCnt {
				return 0, 0, false
			}
			if row >= rng.StartRow+delCnt {
				return row - delCnt, col, true
			}
			return row, col, true
		}
		if row < rng.StartRow || row > rng.EndRow {
			return row, col, true
		}
		if delta > 0 {
			if col >= rng.StartCol {
				if col > math.MaxInt-delta {
					return 0, 0, false
				}
				return row, col + delta, true
			}
			return row, col, true
		}
		delCnt := -delta
		if col >= rng.StartCol && col < rng.StartCol+delCnt {
			return 0, 0, false
		}
		if col >= rng.StartCol+delCnt {
			return row, col - delCnt, true
		}
		return row, col, true
	}
	isBadTail := func(s string, pos int) bool {
		if pos >= len(s) {
			return false
		}
		ch := s[pos]
		return ch == '(' || ch == '_' || ch == '!' || ch == '[' || (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch >= 0x80
	}
	parseCellTok := func(s string, pos int) ([4]int, int, bool) {
		ref, endPos, ok := xlsxParseSingleA1At(s, pos)
		if !ok || isBadTail(s, endPos) {
			return [4]int{}, pos, false
		}
		return ref, endPos, true
	}
	formatColOnly := func(col int, abs bool) string {
		if abs {
			return "$" + xlsxColIndexToName(col)
		}
		return xlsxColIndexToName(col)
	}
	formatRowOnly := func(row int, abs bool) string {
		if abs {
			return "$" + strconv.Itoa(row+1)
		}
		return strconv.Itoa(row + 1)
	}
	var out strings.Builder
	out.Grow(len(formula) + 16)
	n := len(formula)
	for i := 0; i < n; {
		ch := formula[i]
		if ch == '"' {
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
		if ch == '[' {
			if endB, okB := xlsxScanBracketSpan(formula, i); okB {
				if prefEnd, _, okP := xlsxScanUnquotedSheetPrefixAt(formula, endB, true); okP {
					out.WriteString(formula[i:prefEnd])
					i = prefEnd
					continue
				}
				out.WriteString(formula[i:endB])
				i = endB
				continue
			}
		}
		sheetPrefix := ""
		refSheet := curSheet
		is3D := false
		refStart := i
		if ch == '\'' {
			j := i + 1
			for j < n {
				if formula[j] == '\'' {
					if j+1 < n && formula[j+1] == '\'' {
						j += 2
						continue
					}
					j++
					break
				}
				j++
			}
			if j < n && formula[j] == '!' {
				sheetPrefix = formula[i : j+1]
				refSheet = strings.ReplaceAll(formula[i+1:j-1], "''", "'")
				is3D = strings.ContainsRune(refSheet, ':')
				refStart = j + 1
			} else {
				out.WriteString(formula[i:j])
				i = j
				continue
			}
		} else if (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '_' || ch >= 0x80 {
			prevIdent := i > 0 && ((formula[i-1] >= 'A' && formula[i-1] <= 'Z') || (formula[i-1] >= 'a' && formula[i-1] <= 'z') || (formula[i-1] >= '0' && formula[i-1] <= '9') || formula[i-1] == '_' || formula[i-1] == '$' || formula[i-1] == '.' || formula[i-1] == '!' || formula[i-1] == ']' || formula[i-1] >= 0x80)
			if !prevIdent {
				if prefEnd, pref3D, okP := xlsxScanUnquotedSheetPrefixAt(formula, i, false); okP {
					sheetPrefix = formula[i:prefEnd]
					refSheet = formula[i : prefEnd-1]
					is3D = pref3D
					refStart = prefEnd
				}
			}
		}
		if sheetPrefix == "" {
			prevIdent := i > 0 && ((formula[i-1] >= 'A' && formula[i-1] <= 'Z') || (formula[i-1] >= 'a' && formula[i-1] <= 'z') || (formula[i-1] >= '0' && formula[i-1] <= '9') || formula[i-1] == '_' || formula[i-1] == '.' || formula[i-1] == '!' || formula[i-1] == ']' || formula[i-1] >= 0x80)
			if prevIdent {
				_, sz := utf8.DecodeRuneInString(formula[i:])
				out.WriteString(formula[i : i+sz])
				i += sz
				continue
			}
		}
		targetMatch := (sheetPrefix == "" && isSameSheet) || (sheetPrefix != "" && sheetMatchesTarget(refSheet, is3D))
		if ref1, e1, ok1 := parseCellTok(formula, refStart); ok1 {
			if e1 < n && formula[e1] == ':' {
				if ref2, e2, ok2 := parseCellTok(formula, e1+1); ok2 {
					raw1 := formula[refStart:e1]
					raw2 := formula[e1+1 : e2]
					allow1 := xlsxRewriteCtxAllowSingleA1(rctx, raw1, ref1, sheetPrefix != "", true)
					allow2 := xlsxRewriteCtxAllowSingleA1(rctx, raw2, ref2, false, true)
					if !targetMatch || (!allow1 && !allow2) {
						out.WriteString(formula[i:e2])
						i = e2
						continue
					}
					if allow1 && allow2 {
						r1, c1, r2, c2 := ref1[0], ref1[1], ref2[0], ref2[1]
						minR, maxR := min(r1, r2), max(r1, r2)
						minC, maxC := min(c1, c2), max(c1, c2)
						if shiftAxisRow {
							if minC >= rng.StartCol && maxC <= rng.EndCol {
								nr1, nr2, valid := xlsxAdjustAxisRangeForInsertDelete(r1, r2, rng.StartRow, delta, math.MaxInt)
								if !valid {
									out.WriteString("#REF!")
								} else {
									out.WriteString(sheetPrefix)
									out.WriteString(xlsxFormatA1Coord(nr1, c1, ref1[2], ref1[3]))
									out.WriteByte(':')
									out.WriteString(xlsxFormatA1Coord(nr2, c2, ref2[2], ref2[3]))
								}
							} else {
								out.WriteString(formula[i:e2])
							}
						} else {
							if minR >= rng.StartRow && maxR <= rng.EndRow {
								nc1, nc2, valid := xlsxAdjustAxisRangeForInsertDelete(c1, c2, rng.StartCol, delta, math.MaxInt)
								if !valid {
									out.WriteString("#REF!")
								} else {
									out.WriteString(sheetPrefix)
									out.WriteString(xlsxFormatA1Coord(r1, nc1, ref1[2], ref1[3]))
									out.WriteByte(':')
									out.WriteString(xlsxFormatA1Coord(r2, nc2, ref2[2], ref2[3]))
								}
							} else {
								out.WriteString(formula[i:e2])
							}
						}
						i = e2
						continue
					}
					res1 := raw1
					if allow1 {
						nr1, nc1, okS1 := shiftCoord(ref1[0], ref1[1])
						if !okS1 {
							out.WriteString("#REF!")
							i = e2
							continue
						}
						res1 = xlsxFormatA1Coord(nr1, nc1, ref1[2], ref1[3])
					}
					res2 := raw2
					if allow2 {
						nr2, nc2, okS2 := shiftCoord(ref2[0], ref2[1])
						if !okS2 {
							out.WriteString("#REF!")
							i = e2
							continue
						}
						res2 = xlsxFormatA1Coord(nr2, nc2, ref2[2], ref2[3])
					}
					out.WriteString(sheetPrefix)
					out.WriteString(res1)
					out.WriteByte(':')
					out.WriteString(res2)
					i = e2
					continue
				}
			}
			if !targetMatch || !xlsxRewriteCtxAllowSingleA1(rctx, formula[refStart:e1], ref1, sheetPrefix != "", false) {
				out.WriteString(formula[i:e1])
				i = e1
				continue
			}
			nr1, nc1, okS1 := shiftCoord(ref1[0], ref1[1])
			if !okS1 {
				out.WriteString("#REF!")
			} else {
				out.WriteString(sheetPrefix)
				out.WriteString(xlsxFormatA1Coord(nr1, nc1, ref1[2], ref1[3]))
			}
			i = e1
			continue
		}
		if col1, abs1, e1, ok1 := xlsxParseColOnlyAt(formula, refStart); ok1 && e1 < n && formula[e1] == ':' {
			if col2, abs2, e2, ok2 := xlsxParseColOnlyAt(formula, e1+1); ok2 && !isBadTail(formula, e2) {
				prot1 := xlsxRewriteCtxIsProtectedAxisName(rctx, formula[refStart:e1], abs1, sheetPrefix != "")
				prot2 := xlsxRewriteCtxIsProtectedAxisName(rctx, formula[e1+1:e2], abs2, false)
				if targetMatch && !shiftAxisRow && !prot1 && !prot2 {
					nc1, nc2, valid := xlsxAdjustAxisRangeForInsertDelete(col1, col2, rng.StartCol, delta, math.MaxInt)
					if !valid {
						out.WriteString("#REF!")
					} else {
						out.WriteString(sheetPrefix)
						out.WriteString(formatColOnly(nc1, abs1))
						out.WriteByte(':')
						out.WriteString(formatColOnly(nc2, abs2))
					}
				} else {
					out.WriteString(formula[i:e2])
				}
				i = e2
				continue
			}
		}
		if row1, abs1, e1, ok1 := xlsxParseRowOnlyAt(formula, refStart); ok1 && e1 < n && formula[e1] == ':' {
			if row2, abs2, e2, ok2 := xlsxParseRowOnlyAt(formula, e1+1); ok2 && !isBadTail(formula, e2) {
				if targetMatch && shiftAxisRow {
					nr1, nr2, valid := xlsxAdjustAxisRangeForInsertDelete(row1, row2, rng.StartRow, delta, math.MaxInt)
					if !valid {
						out.WriteString("#REF!")
					} else {
						out.WriteString(sheetPrefix)
						out.WriteString(formatRowOnly(nr1, abs1))
						out.WriteByte(':')
						out.WriteString(formatRowOnly(nr2, abs2))
					}
				} else {
					out.WriteString(formula[i:e2])
				}
				i = e2
				continue
			}
		}
		if sheetPrefix != "" {
			out.WriteString(sheetPrefix)
			i = refStart
			continue
		}
		_, sz := utf8.DecodeRuneInString(formula[i:])
		out.WriteString(formula[i : i+sz])
		i += sz
	}
	return out.String()
}

// xlsxUnescapeStructIdent 解转义结构化引用方括号中的单引号转义序列
// 入参: s 原始结构化引用片段
// 返回: string 解转义后的原始名称
func xlsxUnescapeStructIdent(s string) string {
	if !strings.ContainsRune(s, '\'') {
		return s
	}
	var sb strings.Builder
	sb.Grow(len(s))
	for i := 0; i < len(s); i++ {
		if s[i] == '\'' && i+1 < len(s) {
			nx := s[i+1]
			if nx == '[' || nx == ']' || nx == '#' || nx == '\'' || nx == '@' {
				sb.WriteByte(nx)
				i++
				continue
			}
		}
		sb.WriteByte(s[i])
	}
	return sb.String()
}

// xlsxEscapeStructIdent 对结构化引用列名中的特殊字符执行单引号转义
// 入参: s 原始列名
// 返回: string 转义后的结构化引用列名
func xlsxEscapeStructIdent(s string) string {
	var sb strings.Builder
	sb.Grow(len(s) + 4)
	for i := 0; i < len(s); i++ {
		ch := s[i]
		if ch == '[' || ch == ']' || ch == '#' || ch == '\'' || ch == '@' {
			sb.WriteByte('\'')
		}
		sb.WriteByte(ch)
	}
	return sb.String()
}

// xlsxFindMatchingStructBracket 识别单引号转义后查找结构化引用配对右方括号位置
// 入参: s 公式字符串, openPos 左方括号字节偏移
// 返回: int 配对右方括号字节偏移，未匹配返回-1
func xlsxFindMatchingStructBracket(s string, openPos int) int {
	depth := 0
	for j := openPos; j < len(s); j++ {
		if s[j] == '\'' && j+1 < len(s) {
			j++
			continue
		}
		if s[j] == '[' {
			depth++
		} else if s[j] == ']' {
			depth--
			if depth == 0 {
				return j
			}
		}
	}
	return -1
}

// xlsxSplitStructTopLevel 按顶层分隔符切分结构化引用内部表达式（忽略嵌套括号与单引号转义）
// 入参: s 待切分字符串, sep 顶层分隔字节
// 返回: []string 切分片段切片, bool 括号是否合法配对
func xlsxSplitStructTopLevel(s string, sep byte) ([]string, bool) {
	var parts []string
	depth := 0
	start := 0
	for i := 0; i < len(s); i++ {
		if s[i] == '\'' && i+1 < len(s) {
			i++
			continue
		}
		if s[i] == '[' {
			depth++
		} else if s[i] == ']' {
			depth--
			if depth < 0 {
				return nil, false
			}
		} else if s[i] == sep && depth == 0 {
			parts = append(parts, strings.TrimSpace(s[start:i]))
			start = i + 1
		}
	}
	if depth != 0 {
		return nil, false
	}
	parts = append(parts, strings.TrimSpace(s[start:]))
	return parts, true
}

// xlsxStripStructOuterBracket 剥离结构化引用片段成对的最外层方括号
// 入参: s 结构化引用片段
// 返回: string 剥离后的内容, bool 括号是否合法配对
func xlsxStripStructOuterBracket(s string) (string, bool) {
	s = strings.TrimSpace(s)
	if !strings.HasPrefix(s, "[") {
		return s, true
	}
	if !strings.HasSuffix(s, "]") {
		return "", false
	}
	endPos := xlsxFindMatchingStructBracket(s, 0)
	if endPos < 0 {
		return "", false
	}
	if endPos == len(s)-1 {
		return s[1 : len(s)-1], true
	}
	return s, true
}

// xlsxRewriteTableStructuredFormula 将公式中指向指定结构化表格的结构化引用全部转换为标准A1单元格或区域引用
// 入参: formula 原始公式字符串, sameSheet 公式是否与目标结构化表格位于同一工作表, tbl 目标结构化表格定义, tblSheetName 结构化表格所在工作表名, curRow 公式所在零基行号
// 返回: string 转换后的A1公式字符串
func xlsxRewriteTableStructuredFormula(formula string, sameSheet bool, tbl SheetTable, tblSheetName string, curRow int) string {
	if formula == "" {
		return formula
	}
	prefix := ""
	if !sameSheet && tblSheetName != "" {
		prefix = xlsxQuoteSheetName(tblSheetName) + "!"
	}
	hdrRows := max(0, tbl.HeaderRowCount)
	dataStart := tbl.Ref.StartRow + hdrRows
	dataEnd := tbl.Ref.EndRow
	if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
		dataEnd -= tbl.TotalsRowCount
	}
	if dataEnd < dataStart {
		dataEnd = dataStart
	}
	findCol := func(colExpr string) int {
		unwrapped, ok := xlsxStripStructOuterBracket(colExpr)
		if !ok {
			return -1
		}
		want := strings.ToLower(strings.TrimSpace(xlsxUnescapeStructIdent(unwrapped)))
		if want == "" {
			return -1
		}
		for ci, cd := range tbl.Columns {
			if strings.ToLower(strings.TrimSpace(cd.Name)) == want {
				return tbl.Ref.StartCol + ci
			}
		}
		return -1
	}
	parseColSpan := func(expr string) (int, int, bool) {
		colonParts, ok := xlsxSplitStructTopLevel(expr, ':')
		if !ok {
			return -1, -1, false
		}
		if len(colonParts) == 2 {
			c1 := findCol(colonParts[0])
			c2 := findCol(colonParts[1])
			if c1 < 0 || c2 < 0 {
				return -1, -1, false
			}
			return min(c1, c2), max(c1, c2), true
		}
		if len(colonParts) == 1 {
			c := findCol(colonParts[0])
			if c < 0 {
				return -1, -1, false
			}
			return c, c, true
		}
		return -1, -1, false
	}
	resolveSpec := func(spec string) (string, bool) {
		s := strings.TrimSpace(spec)
		if s == "" {
			return prefix + xlsxFormatRangeRef(CellRange{StartRow: dataStart, StartCol: tbl.Ref.StartCol, EndRow: dataEnd, EndCol: tbl.Ref.EndCol}), true
		}
		if strings.HasPrefix(s, "@") {
			rest := strings.TrimSpace(strings.TrimPrefix(s, "@"))
			if rest == "" {
				return prefix + xlsxFormatRangeRef(CellRange{StartRow: curRow, StartCol: tbl.Ref.StartCol, EndRow: curRow, EndCol: tbl.Ref.EndCol}), true
			}
			c0, c1, okC := parseColSpan(rest)
			if !okC {
				return "", false
			}
			if c0 == c1 {
				return prefix + xlsxFormatCellRef(curRow, c0), true
			}
			return prefix + xlsxFormatRangeRef(CellRange{StartRow: curRow, StartCol: c0, EndRow: curRow, EndCol: c1}), true
		}
		parts, okSplit := xlsxSplitStructTopLevel(s, ',')
		if !okSplit || len(parts) == 0 {
			return "", false
		}
		hasAll, hasHeaders, hasData, hasTotals, hasThisRow := false, false, false, false, false
		colStart, colEnd := tbl.Ref.StartCol, tbl.Ref.EndCol
		hasColSpec := false
		for _, p := range parts {
			if p == "" {
				continue
			}
			unwrapped, okU := xlsxStripStructOuterBracket(p)
			if !okU {
				return "", false
			}
			low := strings.ToLower(strings.TrimSpace(xlsxUnescapeStructIdent(unwrapped)))
			switch low {
			case "#all":
				hasAll = true
				continue
			case "#data":
				hasData = true
				continue
			case "#headers":
				hasHeaders = true
				continue
			case "#totals":
				hasTotals = true
				continue
			case "#this row":
				hasThisRow = true
				continue
			}
			c0, c1, okC := parseColSpan(p)
			if !okC {
				return "", false
			}
			if !hasColSpec {
				colStart, colEnd = c0, c1
				hasColSpec = true
			} else {
				colStart = min(colStart, c0)
				colEnd = max(colEnd, c1)
			}
		}
		rowStart, rowEnd := dataStart, dataEnd
		if hasThisRow {
			rowStart, rowEnd = curRow, curRow
		} else if hasAll {
			rowStart, rowEnd = tbl.Ref.StartRow, tbl.Ref.EndRow
		} else if hasHeaders || hasData || hasTotals {
			hrEnd := tbl.Ref.StartRow + max(1, hdrRows) - 1
			totStart := tbl.Ref.EndRow
			if tbl.TotalsRowCount > 1 {
				totStart = tbl.Ref.EndRow - tbl.TotalsRowCount + 1
			}
			rMin, rMax := math.MaxInt, -1
			if hasHeaders && hdrRows > 0 {
				rMin = min(rMin, tbl.Ref.StartRow)
				rMax = max(rMax, hrEnd)
			}
			if hasData {
				rMin = min(rMin, dataStart)
				rMax = max(rMax, dataEnd)
			}
			if hasTotals && tbl.TotalsRowShown {
				rMin = min(rMin, totStart)
				rMax = max(rMax, tbl.Ref.EndRow)
			}
			if rMax < rMin {
				return "", false
			}
			rowStart, rowEnd = rMin, rMax
		}
		if rowStart == rowEnd && colStart == colEnd {
			return prefix + xlsxFormatCellRef(rowStart, colStart), true
		}
		return prefix + xlsxFormatRangeRef(CellRange{StartRow: rowStart, StartCol: colStart, EndRow: rowEnd, EndCol: colEnd}), true
	}
	names := make([]string, 0, 4)
	addName := func(n string) {
		n = strings.TrimSpace(n)
		if n == "" {
			return
		}
		for _, ex := range names {
			if strings.EqualFold(ex, n) {
				return
			}
		}
		names = append(names, n)
		if esc := xlsxEscapeStructIdent(n); esc != n {
			names = append(names, esc)
		}
	}
	addName(tbl.Name)
	addName(tbl.DisplayName)
	sort.Slice(names, func(i, j int) bool { return len(names[i]) > len(names[j]) })
	isIdentPrev := func(s string, pos int) bool {
		if pos <= 0 {
			return false
		}
		r, _ := utf8.DecodeLastRuneInString(s[:pos])
		return unicode.IsLetter(r) || unicode.IsDigit(r) || r == '_' || r == '.'
	}
	var out strings.Builder
	out.Grow(len(formula) + 16)
	n := len(formula)
	for i := 0; i < n; {
		if formula[i] == '"' {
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
		matched := false
		if !isIdentPrev(formula, i) {
			for _, tn := range names {
				if i+len(tn) >= n {
					continue
				}
				if strings.EqualFold(formula[i:i+len(tn)], tn) && formula[i+len(tn)] == '[' {
					closePos := xlsxFindMatchingStructBracket(formula, i+len(tn))
					if closePos > i+len(tn) {
						if repl, ok := resolveSpec(formula[i+len(tn)+1 : closePos]); ok {
							out.WriteString(repl)
							i = closePos + 1
							matched = true
							break
						}
					}
				}
			}
		}
		if matched {
			continue
		}
		if sameSheet && curRow >= tbl.Ref.StartRow && curRow <= tbl.Ref.EndRow && formula[i] == '[' && !isIdentPrev(formula, i) {
			closePos := xlsxFindMatchingStructBracket(formula, i)
			if closePos > i {
				if _, _, isExt := xlsxScanUnquotedSheetPrefixAt(formula, closePos+1, true); isExt {
					out.WriteString(formula[i : closePos+1])
					i = closePos + 1
					continue
				}
				if repl, ok := resolveSpec(formula[i+1 : closePos]); ok {
					out.WriteString(repl)
					i = closePos + 1
					continue
				}
			}
		}
		_, sz := utf8.DecodeRuneInString(formula[i:])
		out.WriteString(formula[i : i+sz])
		i += sz
	}
	return out.String()
}

// xlsxRewriteFormulaForDeletedTableColumn 在删除结构化表格指定列时改写全工作簿指向该列的结构化引用（单列改为#REF!，跨列区间端点收缩）
// 入参: formula 原始公式字符串, sameSheet 是否与结构化表格同表, tbl 删列前的结构化表格定义, curRow 公式所在0基行号, delColIdx 被删相对0基列索引, delColName 被删列名
// 返回: string 改写后的公式字符串
func xlsxRewriteFormulaForDeletedTableColumn(formula string, sameSheet bool, tbl SheetTable, curRow, delColIdx int, delColName string) string {
	if formula == "" || strings.TrimSpace(delColName) == "" {
		return formula
	}
	nCols := tbl.Ref.EndCol - tbl.Ref.StartCol + 1
	colNameAt := func(idx int) string {
		if idx < 0 || idx >= nCols {
			return ""
		}
		if idx < len(tbl.Columns) {
			return tbl.Columns[idx].Name
		}
		return ""
	}
	findColIdx := func(colExpr string) int {
		unwrapped, ok := xlsxStripStructOuterBracket(colExpr)
		if !ok {
			return -1
		}
		want := strings.ToLower(strings.TrimSpace(xlsxUnescapeStructIdent(unwrapped)))
		if want == "" {
			return -1
		}
		for ci := 0; ci < nCols; ci++ {
			if strings.ToLower(strings.TrimSpace(colNameAt(ci))) == want {
				return ci
			}
		}
		return -1
	}
	rewriteColSpan := func(expr string) (string, bool, bool) {
		colonParts, ok := xlsxSplitStructTopLevel(expr, ':')
		if !ok {
			return expr, false, false
		}
		if len(colonParts) == 2 {
			c1 := findColIdx(colonParts[0])
			c2 := findColIdx(colonParts[1])
			if c1 < 0 || c2 < 0 {
				return expr, false, false
			}
			if c1 == delColIdx && c2 == delColIdx {
				return "", true, true
			}
			if c1 != delColIdx && c2 != delColIdx {
				return expr, false, false
			}
			lo, hi := min(c1, c2), max(c1, c2)
			if lo == delColIdx {
				lo++
			}
			if hi == delColIdx {
				hi--
			}
			if lo > hi {
				return "", true, true
			}
			n1 := "[" + xlsxEscapeStructIdent(colNameAt(lo)) + "]"
			if lo == hi {
				return n1, true, false
			}
			return n1 + ":[" + xlsxEscapeStructIdent(colNameAt(hi)) + "]", true, false
		}
		if len(colonParts) == 1 {
			if findColIdx(colonParts[0]) == delColIdx {
				return "", true, true
			}
		}
		return expr, false, false
	}
	rewriteSpec := func(spec string) (string, bool, bool) {
		s := strings.TrimSpace(spec)
		if s == "" {
			return spec, false, false
		}
		if strings.HasPrefix(s, "@") {
			rest := strings.TrimSpace(strings.TrimPrefix(s, "@"))
			if rest == "" {
				return spec, false, false
			}
			nr, changed, invalid := rewriteColSpan(rest)
			if !changed {
				return spec, false, false
			}
			if invalid {
				return "", true, true
			}
			return "@" + nr, true, false
		}
		parts, okSplit := xlsxSplitStructTopLevel(s, ',')
		if !okSplit || len(parts) == 0 {
			return spec, false, false
		}
		anyChanged := false
		for pi, p := range parts {
			nr, changed, invalid := rewriteColSpan(p)
			if invalid {
				return "", true, true
			}
			if changed {
				parts[pi] = nr
				anyChanged = true
			}
		}
		if !anyChanged {
			return spec, false, false
		}
		return strings.Join(parts, ","), true, false
	}
	names := make([]string, 0, 4)
	addName := func(n string) {
		n = strings.TrimSpace(n)
		if n == "" {
			return
		}
		for _, ex := range names {
			if strings.EqualFold(ex, n) {
				return
			}
		}
		names = append(names, n)
		if esc := xlsxEscapeStructIdent(n); esc != n {
			names = append(names, esc)
		}
	}
	addName(tbl.Name)
	addName(tbl.DisplayName)
	sort.Slice(names, func(i, j int) bool { return len(names[i]) > len(names[j]) })
	isIdentPrev := func(s string, pos int) bool {
		if pos <= 0 {
			return false
		}
		r, _ := utf8.DecodeLastRuneInString(s[:pos])
		return unicode.IsLetter(r) || unicode.IsDigit(r) || r == '_' || r == '.'
	}
	var out strings.Builder
	out.Grow(len(formula) + 8)
	n := len(formula)
	for i := 0; i < n; {
		if formula[i] == '"' {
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
		matched := false
		if !isIdentPrev(formula, i) {
			for _, tn := range names {
				if i+len(tn) >= n {
					continue
				}
				if strings.EqualFold(formula[i:i+len(tn)], tn) && formula[i+len(tn)] == '[' {
					closePos := xlsxFindMatchingStructBracket(formula, i+len(tn))
					if closePos > i+len(tn) {
						nr, changed, invalid := rewriteSpec(formula[i+len(tn)+1 : closePos])
						if invalid {
							out.WriteString("#REF!")
						} else if changed {
							out.WriteString(formula[i : i+len(tn)+1])
							out.WriteString(nr)
							out.WriteByte(']')
						} else {
							out.WriteString(formula[i : closePos+1])
						}
						i = closePos + 1
						matched = true
						break
					}
				}
			}
		}
		if matched {
			continue
		}
		if sameSheet && curRow >= tbl.Ref.StartRow && curRow <= tbl.Ref.EndRow && formula[i] == '[' && !isIdentPrev(formula, i) {
			closePos := xlsxFindMatchingStructBracket(formula, i)
			if closePos > i {
				if _, _, isExt := xlsxScanUnquotedSheetPrefixAt(formula, closePos+1, true); isExt {
					out.WriteString(formula[i : closePos+1])
					i = closePos + 1
					continue
				}
				nr, changed, invalid := rewriteSpec(formula[i+1 : closePos])
				if invalid {
					out.WriteString("#REF!")
				} else if changed {
					out.WriteByte('[')
					out.WriteString(nr)
					out.WriteByte(']')
				} else {
					out.WriteString(formula[i : closePos+1])
				}
				i = closePos + 1
				continue
			}
		}
		_, sz := utf8.DecodeRuneInString(formula[i:])
		out.WriteString(formula[i : i+sz])
		i += sz
	}
	return out.String()
}

// xlsxRewriteWorkbookFormulasWithFn 对全工作簿单元格、命名区域、条件格式、数据验证与图表公式统一应用改写函数
// 入参: s 基准工作表, defaultRow 无坐标元数据默认参考行, rewriteFn 公式改写回调(formula, sameSheet, curRow, forceSheetPrefix)
func xlsxRewriteWorkbookFormulasWithFn(s *Sheet, defaultRow int, rewriteFn func(formula string, sameSheet bool, curRow int, forceSheetPrefix bool) string) {
	if s == nil || rewriteFn == nil {
		return
	}
	sheetsToScan := []*Sheet{s}
	tblSheetIdx := 0
	if s.wb != nil && len(s.wb.Sheets) > 0 {
		sheetsToScan = s.wb.Sheets
		for i, sh := range s.wb.Sheets {
			if sh == s {
				tblSheetIdx = i
				break
			}
		}
	}
	for _, sh := range sheetsToScan {
		if sh == nil {
			continue
		}
		sameSheet := sh == s
		for r, cols := range sh.Rows {
			for c, cell := range cols {
				if f := cell.formula(); f != "" {
					nf := rewriteFn(f, sameSheet, r, false)
					if nf != f {
						cell.ensureExtra().Formula = nf
						cols[c] = cell
						if s.wb != nil {
							s.wb.markCellDirty(sh, r, c, true)
						}
					}
				}
			}
		}
		for cfi := range sh.ConditionalFormats {
			cf := &sh.ConditionalFormats[cfi]
			anchorR := defaultRow
			if len(cf.Ranges) > 0 {
				anchorR = cf.Ranges[0].StartRow
			}
			for ri := range cf.Rules {
				for fi := range cf.Rules[ri].Formulas {
					if cf.Rules[ri].Formulas[fi] != "" {
						cf.Rules[ri].Formulas[fi] = rewriteFn(cf.Rules[ri].Formulas[fi], sameSheet, anchorR, false)
					}
				}
				for vi := range cf.Rules[ri].Values {
					if strings.EqualFold(cf.Rules[ri].Values[vi].Type, "formula") && cf.Rules[ri].Values[vi].Value != "" {
						cf.Rules[ri].Values[vi].Value = rewriteFn(cf.Rules[ri].Values[vi].Value, sameSheet, anchorR, false)
					}
				}
			}
		}
		for dvi := range sh.DataValidations {
			dv := &sh.DataValidations[dvi]
			anchorR := defaultRow
			if len(dv.Ranges) > 0 {
				anchorR = dv.Ranges[0].StartRow
			}
			if dv.Formula1 != "" {
				dv.Formula1 = rewriteFn(dv.Formula1, sameSheet, anchorR, false)
			}
			if dv.Formula2 != "" {
				dv.Formula2 = rewriteFn(dv.Formula2, sameSheet, anchorR, false)
			}
		}
		for chi := range sh.Charts {
			ch := sh.Charts[chi].Chart
			if ch == nil {
				continue
			}
			if ch.TitleFormula != "" {
				ch.TitleFormula = rewriteFn(ch.TitleFormula, false, defaultRow, true)
			}
			for si := range ch.Series {
				sr := &ch.Series[si]
				if sr.NameFormula != "" {
					sr.NameFormula = rewriteFn(sr.NameFormula, false, defaultRow, true)
				}
				if sr.CategoryFormula != "" {
					sr.CategoryFormula = rewriteFn(sr.CategoryFormula, false, defaultRow, true)
				}
				if sr.ValueFormula != "" {
					sr.ValueFormula = rewriteFn(sr.ValueFormula, false, defaultRow, true)
				}
				if sr.XFormula != "" {
					sr.XFormula = rewriteFn(sr.XFormula, false, defaultRow, true)
				}
				if sr.BubbleFormula != "" {
					sr.BubbleFormula = rewriteFn(sr.BubbleFormula, false, defaultRow, true)
				}
				if sr.DataLabelsRange != "" {
					sr.DataLabelsRange = rewriteFn(sr.DataLabelsRange, false, defaultRow, true)
				}
			}
		}
	}
	if s.wb != nil {
		for di := range s.wb.DefinedNames {
			dn := &s.wb.DefinedNames[di]
			if dn.Formula == "" {
				continue
			}
			sameSheet := dn.HasLocalSheetID && dn.LocalSheetID == tblSheetIdx
			dn.Formula = rewriteFn(dn.Formula, sameSheet, defaultRow, false)
		}
	}
}

// xlsxMatchAdvancedCriterion 判断单元格值是否满足高级筛选单格条件表达式（支持比较符、通配符与空值语义）
// 入参: cell 目标数据单元格, crit 条件字符串
// 返回: bool 是否匹配该条件
func xlsxMatchAdvancedCriterion(cell Cell, crit string) bool {
	c := strings.TrimSpace(crit)
	if c == "" {
		return true
	}
	op := ""
	rhs := c
	for _, cand := range []string{">=", "<=", "<>", ">", "<", "="} {
		if strings.HasPrefix(c, cand) {
			op = cand
			rhs = strings.TrimSpace(c[len(cand):])
			break
		}
	}
	cellEmpty := xlsxRangeIsCellEmpty(cell)
	if op == "=" && rhs == "" {
		return cellEmpty
	}
	if op == "<>" && rhs == "" {
		return !cellEmpty
	}
	if cellEmpty {
		return false
	}
	cellTxt := strings.TrimSpace(cell.Text)
	if cellTxt == "" {
		cellTxt = strings.TrimSpace(cell.Raw)
	}
	if rhsNum, err := strconv.ParseFloat(rhs, 64); err == nil && !math.IsNaN(rhsNum) && !math.IsInf(rhsNum, 0) {
		if cv, okNum := xlsxRangeCellToFloat(cell); okNum {
			switch op {
			case "", "=":
				return math.Abs(cv-rhsNum) <= 1e-12
			case "<>":
				return math.Abs(cv-rhsNum) > 1e-12
			case ">":
				return cv > rhsNum
			case ">=":
				return cv >= rhsNum
			case "<":
				return cv < rhsNum
			case "<=":
				return cv <= rhsNum
			}
		}
		if op == "<>" {
			return true
		}
		return false
	}
	if op == "" {
		if strings.ContainsAny(rhs, "*?") {
			return xlsxWildcardMatch(rhs, cellTxt)
		}
		return strings.HasPrefix(strings.ToLower(cellTxt), strings.ToLower(rhs))
	}
	switch op {
	case "=":
		if strings.ContainsAny(rhs, "*?") {
			return xlsxWildcardMatch(rhs, cellTxt)
		}
		return strings.EqualFold(cellTxt, rhs)
	case "<>":
		if strings.ContainsAny(rhs, "*?") {
			return !xlsxWildcardMatch(rhs, cellTxt)
		}
		return !strings.EqualFold(cellTxt, rhs)
	case ">":
		return strings.ToLower(cellTxt) > strings.ToLower(rhs)
	case ">=":
		return strings.ToLower(cellTxt) >= strings.ToLower(rhs)
	case "<":
		return strings.ToLower(cellTxt) < strings.ToLower(rhs)
	case "<=":
		return strings.ToLower(cellTxt) <= strings.ToLower(rhs)
	}
	return false
}

// xlsxSplitDelimitedLine 按指定分隔符集、连续分隔符合并与文本限定符拆分单行文本
// 入参: line 原始文本, delims 分隔符字符集合, consecutive 是否合并连续分隔符, qualifier 文本限定符(0表示无限定符)
// 返回: []string 拆分得到的列文本切片
func xlsxSplitDelimitedLine(line, delims string, consecutive bool, qualifier rune) []string {
	if delims == "" {
		return []string{line}
	}
	isDelim := func(r rune) bool {
		return strings.ContainsRune(delims, r)
	}
	var out []string
	var cur strings.Builder
	inQuote := false
	runes := []rune(line)
	for i := 0; i < len(runes); i++ {
		r := runes[i]
		if qualifier != 0 && r == qualifier {
			if inQuote && i+1 < len(runes) && runes[i+1] == qualifier {
				cur.WriteRune(qualifier)
				i++
				continue
			}
			inQuote = !inQuote
			continue
		}
		if !inQuote && isDelim(r) {
			out = append(out, cur.String())
			cur.Reset()
			if consecutive {
				for i+1 < len(runes) && isDelim(runes[i+1]) {
					i++
				}
			}
			continue
		}
		cur.WriteRune(r)
	}
	out = append(out, cur.String())
	return out
}

// xlsxSplitFixedWidthLine 按固定字符宽度断点切片将单行文本拆分为多列
// 入参: line 原始文本, widths 每列字符宽度列表
// 返回: []string 拆分得到的列文本切片
func xlsxSplitFixedWidthLine(line string, widths []int) []string {
	runes := []rune(line)
	var out []string
	pos := 0
	for _, w := range widths {
		if w <= 0 {
			continue
		}
		if pos >= len(runes) {
			out = append(out, "")
			continue
		}
		end := pos + w
		if end > len(runes) {
			end = len(runes)
		}
		out = append(out, strings.TrimSpace(string(runes[pos:end])))
		pos = end
	}
	if pos < len(runes) {
		out = append(out, strings.TrimSpace(string(runes[pos:])))
	}
	return out
}

// xlsxSubtotalFuncLabel 返回SUBTOTAL函数编码对应的标准汇总行后缀名称
// 入参: fn 分类汇总函数编号
// 返回: string 汇总行后缀文本
func xlsxSubtotalFuncLabel(fn SheetSubtotalFunc) string {
	base := int(fn)
	if base > 100 {
		base -= 100
	}
	switch SheetSubtotalFunc(base) {
	case SheetSubtotalAverage:
		return "Average"
	case SheetSubtotalCount, SheetSubtotalCountA:
		return "Count"
	case SheetSubtotalMax:
		return "Max"
	case SheetSubtotalMin:
		return "Min"
	case SheetSubtotalProduct:
		return "Product"
	case SheetSubtotalStdev, SheetSubtotalStdevP:
		return "StdDev"
	case SheetSubtotalVar, SheetSubtotalVarP:
		return "Var"
	default:
		return "Total"
	}
}

// xlsxExtractPivotChartSeries 从透视表已刷新的单元格结果区域提取透视图分类标签、系列名称、数值与精确公式引用
// 入参: ptSheet 透视表所在工作表, pt 透视表指针
// 返回: []ChartSeries 提取得到的图表系列切片
func xlsxExtractPivotChartSeries(ptSheet *Sheet, pt *PivotTable) []ChartSeries {
	if ptSheet == nil || pt == nil {
		return nil
	}
	loc := pt.Location
	if loc.EndRow < loc.StartRow || loc.EndCol < loc.StartCol {
		return nil
	}
	hdrRows := max(1, pt.FirstDataRow)
	labelCols := max(1, pt.FirstDataCol)
	dataStartR := loc.StartRow + hdrRows
	dataEndR := loc.EndRow
	dataStartC := loc.StartCol + labelCols
	dataEndC := loc.EndCol
	if dataStartR > dataEndR || dataStartC > dataEndC {
		return nil
	}
	if dataEndR > dataStartR {
		lastLbl := strings.TrimSpace(ptSheet.Cell(dataEndR, loc.StartCol).Text)
		if strings.EqualFold(lastLbl, "Grand Total") || lastLbl == "总计" {
			dataEndR--
		}
	}
	if dataEndC > dataStartC {
		lastHdr := strings.TrimSpace(ptSheet.Cell(loc.StartRow+hdrRows-1, dataEndC).Text)
		if strings.EqualFold(lastHdr, "Grand Total") || lastHdr == "总计" {
			dataEndC--
		}
	}
	if dataStartR > dataEndR || dataStartC > dataEndC {
		return nil
	}
	qSheet := xlsxQuoteSheetName(ptSheet.Name)
	cats := make([]string, 0, dataEndR-dataStartR+1)
	var catLevels [][]string
	if labelCols > 1 {
		catLevels = make([][]string, labelCols)
		for lv := 0; lv < labelCols; lv++ {
			catLevels[lv] = make([]string, 0, dataEndR-dataStartR+1)
		}
	}
	lastLabels := make([]string, labelCols)
	for r := dataStartR; r <= dataEndR; r++ {
		var parts []string
		isSubRow := false
		for ci := 0; ci < labelCols; ci++ {
			t := strings.TrimSpace(ptSheet.Cell(r, loc.StartCol+ci).Text)
			if strings.HasSuffix(strings.ToLower(t), " total") {
				isSubRow = true
			}
			if t != "" {
				lastLabels[ci] = t
				for deep := ci + 1; deep < labelCols; deep++ {
					lastLabels[deep] = ""
				}
			} else if !isSubRow && labelCols > 1 {
				t = lastLabels[ci]
			}
			if labelCols > 1 {
				catLevels[ci] = append(catLevels[ci], t)
			}
			if t != "" {
				parts = append(parts, t)
			}
		}
		cats = append(cats, strings.Join(parts, " "))
	}
	catFormula := fmt.Sprintf("%s!$%s$%d:$%s$%d", qSheet, xlsxColIndexToName(loc.StartCol), dataStartR+1, xlsxColIndexToName(loc.StartCol+labelCols-1), dataEndR+1)
	series := make([]ChartSeries, 0, dataEndC-dataStartC+1)
	for c := dataStartC; c <= dataEndC; c++ {
		var hParts []string
		for r := loc.StartRow; r < loc.StartRow+hdrRows; r++ {
			t := strings.TrimSpace(ptSheet.Cell(r, c).Text)
			if t != "" {
				hParts = append(hParts, t)
			}
		}
		name := strings.Join(hParts, " - ")
		if name == "" {
			name = "Series " + strconv.Itoa(c-dataStartC+1)
		}
		vals := make([]float64, 0, dataEndR-dataStartR+1)
		for r := dataStartR; r <= dataEndR; r++ {
			if fv, ok := xlsxRangeCellToFloat(ptSheet.Cell(r, c)); ok {
				vals = append(vals, fv)
			} else {
				vals = append(vals, 0)
			}
		}
		colL := xlsxColIndexToName(c)
		nameFormula := fmt.Sprintf("%s!$%s$%d", qSheet, colL, loc.StartRow+hdrRows)
		valFormula := fmt.Sprintf("%s!$%s$%d:$%s$%d", qSheet, colL, dataStartR+1, colL, dataEndR+1)
		var levelsCopy [][]string
		if len(catLevels) > 0 {
			levelsCopy = make([][]string, len(catLevels))
			for li, lv := range catLevels {
				levelsCopy[li] = append([]string(nil), lv...)
			}
		}
		series = append(series, ChartSeries{
			Name:            name,
			NameFormula:     nameFormula,
			Categories:      append([]string(nil), cats...),
			CategoryLevels:  levelsCopy,
			CategoryFormula: catFormula,
			Values:          vals,
			ValueFormula:    valFormula,
		})
	}
	return series
}

// xlsxNormalizePivotSourceName 提取PivotSource名称中的纯工作表名与透视表名
// 入参: raw PivotSource名称(如"[Book1.xlsx]Sheet1!PivotTable1"或"Sheet1!PivotTable1"或"PivotTable1")
// 返回: string 工作表名(可为空), string 透视表名
func xlsxNormalizePivotSourceName(raw string) (string, string) {
	s := strings.TrimSpace(raw)
	if strings.HasPrefix(s, "[") {
		if rb := strings.IndexByte(s, ']'); rb >= 0 {
			s = s[rb+1:]
		}
	}
	if bang := strings.LastIndexByte(s, '!'); bang >= 0 {
		return xlsxUnquoteSheetName(s[:bang]), strings.TrimSpace(s[bang+1:])
	}
	return "", s
}

// xlsxRuneToUTF16Span 将文本中的rune偏移与长度转换为OOXML对话式批注标准UTF-16代码单元偏移与长度
// 入参: text 批注文本, runeStart rune起始偏移, runeLen rune长度
// 返回: int UTF-16起始偏移, int UTF-16长度
func xlsxRuneToUTF16Span(text string, runeStart, runeLen int) (int, int) {
	if runeStart < 0 {
		runeStart = 0
	}
	if runeLen <= 0 {
		return 0, 0
	}
	runes := []rune(text)
	if len(runes) == 0 {
		return runeStart, runeLen
	}
	utf16UnitLen := func(r rune) int {
		if r > 0xFFFF {
			return 2
		}
		return 1
	}
	startU16 := 0
	i := 0
	for i < len(runes) && i < runeStart {
		startU16 += utf16UnitLen(runes[i])
		i++
	}
	if i < runeStart {
		startU16 += runeStart - i
	}
	lenU16 := 0
	endRune := runeStart + runeLen
	for i < len(runes) && i < endRune {
		lenU16 += utf16UnitLen(runes[i])
		i++
	}
	if i < endRune {
		lenU16 += endRune - i
	}
	return startU16, lenU16
}

// xlsxRuneOffsetAdjust 计算文本编辑后原UTF-16偏移区间在新文本中的调整位置与长度
// 入参: oldText 编辑前文本, newText 编辑后文本, start 原UTF-16起始偏移, length 原UTF-16长度
// 返回: int 调整后UTF-16起始偏移, int 调整后UTF-16长度, bool 区间是否仍有效保留
func xlsxRuneOffsetAdjust(oldText, newText string, start, length int) (int, int, bool) {
	oldU := utf16.Encode([]rune(oldText))
	newU := utf16.Encode([]rune(newText))
	if start < 0 {
		start = 0
	}
	if length <= 0 || start >= len(oldU) {
		return 0, 0, false
	}
	end := start + length
	if end > len(oldU) {
		end = len(oldU)
	}
	pref := 0
	minLen := min(len(oldU), len(newU))
	for pref < minLen && oldU[pref] == newU[pref] {
		pref++
	}
	oldSuf := len(oldU)
	newSuf := len(newU)
	for oldSuf > pref && newSuf > pref && oldU[oldSuf-1] == newU[newSuf-1] {
		oldSuf--
		newSuf--
	}
	delta := len(newU) - len(oldU)
	if end <= pref {
		return start, end - start, true
	}
	if start >= oldSuf {
		return start + delta, end - start, true
	}
	target := oldU[start:end]
	tLen := len(target)
	for pos := 0; pos+tLen <= len(newU); pos++ {
		match := true
		for j := 0; j < tLen; j++ {
			if newU[pos+j] != target[j] {
				match = false
				break
			}
		}
		if match {
			return pos, tLen, true
		}
	}
	return 0, 0, false
}

// SetField 向结构化富值设置任意标量字段键值
// 入参: key 字段名称, val 标量值(string/int/int64/float64/bool)
// 返回: *CellRichValue 当前富值指针以便链式调用
func (rv *CellRichValue) SetField(key string, val any) *CellRichValue {
	if rv == nil || strings.TrimSpace(key) == "" {
		return rv
	}
	if rv.Fields == nil {
		rv.Fields = make(map[string]any)
	}
	rv.Fields[key] = val
	return rv
}

// SetNested 向结构化富值设置嵌套子富值字段
// 入参: key 字段名称, child 子结构化富值指针
// 返回: *CellRichValue 当前富值指针以便链式调用
func (rv *CellRichValue) SetNested(key string, child *CellRichValue) *CellRichValue {
	if rv == nil || strings.TrimSpace(key) == "" || child == nil {
		return rv
	}
	if rv.Fields == nil {
		rv.Fields = make(map[string]any)
	}
	rv.Fields[key] = child
	return rv
}

// SetArray 向结构化富值设置数组类型字段
// 入参: key 字段名称, elems 数组元素切片
// 返回: *CellRichValue 当前富值指针以便链式调用
func (rv *CellRichValue) SetArray(key string, elems []any) *CellRichValue {
	if rv == nil || strings.TrimSpace(key) == "" {
		return rv
	}
	if rv.Fields == nil {
		rv.Fields = make(map[string]any)
	}
	cp := make([]any, len(elems))
	copy(cp, elems)
	rv.Fields[key] = cp
	return rv
}

// Sheet 返回当前CellRange绑定的宿主工作表指针
// 返回: *Sheet 宿主工作表指针
func (r *CellRange) Sheet() *Sheet {
	if r == nil {
		return nil
	}
	return r.sheet
}

// Ref 返回当前CellRange的标准A1区域引用字符串
// 返回: string A1或A1:C5格式引用
func (r *CellRange) Ref() string {
	if r == nil {
		return ""
	}
	return xlsxFormatRangeRef(*r)
}

// RowCount 返回当前CellRange覆盖的总行数
// 返回: int 行数
func (r *CellRange) RowCount() int {
	if r == nil || r.EndRow < r.StartRow {
		return 0
	}
	return r.EndRow - r.StartRow + 1
}

// ColCount 返回当前CellRange覆盖的总列数
// 返回: int 列数
func (r *CellRange) ColCount() int {
	if r == nil || r.EndCol < r.StartCol {
		return 0
	}
	return r.EndCol - r.StartCol + 1
}

// Offset 返回相对当前区域行列整体平移后的新CellRange对象
// 入参: dRow 行偏移量, dCol 列偏移量
// 返回: *CellRange 平移后的新区域对象
func (r *CellRange) Offset(dRow, dCol int) *CellRange {
	if r == nil {
		return nil
	}
	clampAdd := func(base, delta int) int {
		if delta > 0 && base > math.MaxInt-delta {
			return math.MaxInt
		}
		if delta < 0 && base < -delta {
			return 0
		}
		return max(0, base+delta)
	}
	sr := clampAdd(r.StartRow, dRow)
	sc := clampAdd(r.StartCol, dCol)
	er := max(sr, clampAdd(r.EndRow, dRow))
	ec := max(sc, clampAdd(r.EndCol, dCol))
	return &CellRange{StartRow: sr, StartCol: sc, EndRow: er, EndCol: ec, sheet: r.sheet}
}

// Resize 返回以当前区域左上角为起点调整为指定行高与列宽的新CellRange对象
// 入参: rows 新行数(<=0保持当前行数), cols 新列数(<=0保持当前列数)
// 返回: *CellRange 调整尺寸后的新区域对象
func (r *CellRange) Resize(rows, cols int) *CellRange {
	if r == nil {
		return nil
	}
	if rows <= 0 {
		rows = r.RowCount()
	}
	if cols <= 0 {
		cols = r.ColCount()
	}
	rSpan := max(1, rows) - 1
	cSpan := max(1, cols) - 1
	er := math.MaxInt
	if rSpan <= math.MaxInt-max(0, r.StartRow) {
		er = max(0, r.StartRow) + rSpan
	}
	ec := math.MaxInt
	if cSpan <= math.MaxInt-max(0, r.StartCol) {
		ec = max(0, r.StartCol) + cSpan
	}
	return &CellRange{StartRow: max(0, r.StartRow), StartCol: max(0, r.StartCol), EndRow: er, EndCol: ec, sheet: r.sheet}
}

// End 按Excel Ctrl+方向键语义从区域左上角沿指定方向跳跃至连续数据块或非空边界单元格
// 入参: dir 跳跃方向(CellRangeDirectionUp/Down/Left/Right)
// 返回: *CellRange 落点单格CellRange指针
func (r *CellRange) End(dir CellRangeDirection) *CellRange {
	if r == nil || r.sheet == nil {
		return nil
	}
	s := r.sheet
	dr, dc := 0, 0
	switch dir {
	case CellRangeDirectionUp:
		dr = -1
	case CellRangeDirectionDown:
		dr = 1
	case CellRangeDirectionLeft:
		dc = -1
	case CellRangeDirectionRight:
		dc = 1
	}
	maxR := max(s.MaxRow, r.StartRow)
	maxC := max(s.MaxCol, r.StartCol)
	isNonEmpty := func(row, col int) bool {
		if row < 0 || col < 0 {
			return false
		}
		return !xlsxRangeIsCellEmpty(s.Cell(row, col))
	}
	inBounds := func(row, col int) bool {
		if row < 0 || col < 0 {
			return false
		}
		if dr > 0 && row > maxR {
			return false
		}
		if dc > 0 && col > maxC {
			return false
		}
		return true
	}
	cr, cc := r.StartRow, r.StartCol
	nr, nc := cr+dr, cc+dc
	if !inBounds(nr, nc) {
		return &CellRange{StartRow: cr, StartCol: cc, EndRow: cr, EndCol: cc, sheet: s}
	}
	curFilled := isNonEmpty(cr, cc)
	nextFilled := isNonEmpty(nr, nc)
	if curFilled && nextFilled {
		for inBounds(cr+dr, cc+dc) && isNonEmpty(cr+dr, cc+dc) {
			cr += dr
			cc += dc
		}
		return &CellRange{StartRow: cr, StartCol: cc, EndRow: cr, EndCol: cc, sheet: s}
	}
	cr, cc = nr, nc
	for inBounds(cr, cc) && !isNonEmpty(cr, cc) {
		if !inBounds(cr+dr, cc+dc) {
			break
		}
		cr += dr
		cc += dc
	}
	return &CellRange{StartRow: cr, StartCol: cc, EndRow: cr, EndCol: cc, sheet: s}
}

// SpecialCells 在当前区域内筛选匹配指定语义类别（空值/常量/公式/错误/可见格）的所有单格范围切片
// 入参: kind 特殊单元格语义类别
// 返回: []*CellRange 命中的单格CellRange切片
func (r *CellRange) SpecialCells(kind CellSpecialType) []*CellRange {
	if r == nil || r.sheet == nil || r.StartRow < 0 || r.StartCol < 0 || r.EndRow < r.StartRow || r.EndCol < r.StartCol {
		return nil
	}
	s := r.sheet
	if kind == CellSpecialConstants || kind == CellSpecialFormulas || kind == CellSpecialErrors {
		type pos struct {
			row int
			col int
		}
		var hits []pos
		for row, cols := range s.Rows {
			if row < r.StartRow || row > r.EndRow {
				continue
			}
			for col, cell := range cols {
				if col < r.StartCol || col > r.EndCol {
					continue
				}
				match := false
				switch kind {
				case CellSpecialConstants:
					match = !xlsxRangeIsCellEmpty(cell) && cell.formula() == ""
				case CellSpecialFormulas:
					match = cell.formula() != ""
				case CellSpecialErrors:
					match = cell.Type == CellError
				}
				if match {
					hits = append(hits, pos{row: row, col: col})
				}
			}
		}
		sort.Slice(hits, func(i, j int) bool {
			if hits[i].row != hits[j].row {
				return hits[i].row < hits[j].row
			}
			return hits[i].col < hits[j].col
		})
		out := make([]*CellRange, len(hits))
		for i, h := range hits {
			out[i] = &CellRange{StartRow: h.row, StartCol: h.col, EndRow: h.row, EndCol: h.col, sheet: s}
		}
		return out
	}
	sr, sc, er, ec := r.StartRow, r.StartCol, r.EndRow, r.EndCol
	rowSpan := uint64(er-sr) + 1
	colSpan := uint64(ec-sc) + 1
	hi, total := bits.Mul64(rowSpan, colSpan)
	if hi != 0 || total >= xlsxRangeDenseTriggerCells {
		used := s.UsedRange()
		if used == nil {
			return nil
		}
		sr = max(sr, used.StartRow)
		sc = max(sc, used.StartCol)
		er = min(er, used.EndRow)
		ec = min(ec, used.EndCol)
		if er < sr || ec < sc {
			return nil
		}
		rowSpan = uint64(er-sr) + 1
		colSpan = uint64(ec-sc) + 1
		hi, total = bits.Mul64(rowSpan, colSpan)
		if hi != 0 || total > uint64(math.MaxInt) {
			return nil
		}
	}
	var out []*CellRange
	if kind == CellSpecialVisible && total >= xlsxRangeDenseTriggerCells && len(s.Rows) > 0 {
		type pos struct {
			row int
			col int
		}
		var hits []pos
		for row, cols := range s.Rows {
			if row < sr || row > er || s.HiddenRows[row] {
				continue
			}
			for col, cell := range cols {
				if col < sc || col > ec || s.HiddenCols[col] {
					continue
				}
				if !xlsxRangeIsCellEmpty(cell) || cell.Style != nil {
					hits = append(hits, pos{row: row, col: col})
				}
			}
		}
		sort.Slice(hits, func(i, j int) bool {
			if hits[i].row != hits[j].row {
				return hits[i].row < hits[j].row
			}
			return hits[i].col < hits[j].col
		})
		out = make([]*CellRange, len(hits))
		for i, h := range hits {
			out[i] = &CellRange{StartRow: h.row, StartCol: h.col, EndRow: h.row, EndCol: h.col, sheet: s}
		}
		return out
	}
	for row := sr; row <= er; row++ {
		if kind == CellSpecialVisible && s.HiddenRows[row] {
			continue
		}
		rowCells := s.Rows[row]
		for col := sc; col <= ec; col++ {
			if kind == CellSpecialVisible && s.HiddenCols[col] {
				continue
			}
			match := false
			if kind == CellSpecialVisible {
				match = true
			} else if kind == CellSpecialBlanks {
				if rowCells == nil {
					match = true
				} else {
					match = xlsxRangeIsCellEmpty(rowCells[col])
				}
			}
			if match {
				out = append(out, &CellRange{StartRow: row, StartCol: col, EndRow: row, EndCol: col, sheet: s})
			}
		}
	}
	return out
}

// Values 读取当前区域内全部单元格的二维Go原生值矩阵
// 返回: [][]any 按行优先排列的二维值矩阵
func (r *CellRange) Values() [][]any {
	if r == nil || r.sheet == nil || r.StartRow < 0 || r.StartCol < 0 || r.EndRow < r.StartRow || r.EndCol < r.StartCol {
		return nil
	}
	sr, sc, er, ec := r.StartRow, r.StartCol, r.EndRow, r.EndCol
	rowSpan := uint64(er-sr) + 1
	colSpan := uint64(ec-sc) + 1
	hi, total := bits.Mul64(rowSpan, colSpan)
	if hi != 0 || total >= xlsxRangeDenseTriggerCells {
		maxR, maxC := -1, -1
		for row, cols := range r.sheet.Rows {
			if row < sr || row > er || len(cols) == 0 {
				continue
			}
			for col, cell := range cols {
				if col < sc || col > ec {
					continue
				}
				if xlsxRangeIsCellEmpty(cell) && cell.Style == nil {
					continue
				}
				if row > maxR {
					maxR = row
				}
				if col > maxC {
					maxC = col
				}
			}
		}
		if maxR < sr || maxC < sc {
			return nil
		}
		er = min(er, maxR)
		ec = min(ec, maxC)
		rowSpan = uint64(er-sr) + 1
		colSpan = uint64(ec-sc) + 1
		hi, total = bits.Mul64(rowSpan, colSpan)
		if hi != 0 || rowSpan > uint64(math.MaxInt) || colSpan > uint64(math.MaxInt) || total > uint64(math.MaxInt) {
			return nil
		}
	}
	rows := int(rowSpan)
	cols := int(colSpan)
	date1904 := r.sheet.isDate1904()
	out := make([][]any, rows)
	for i := 0; i < rows; i++ {
		rowVals := make([]any, cols)
		if rowCells := r.sheet.Rows[sr+i]; len(rowCells) > 0 {
			for col, cell := range rowCells {
				if col >= sc && col <= ec {
					rowVals[col-sc] = xlsxRangeCellToGoVal(cell, date1904)
				}
			}
		}
		out[i] = rowVals
	}
	return out
}

// SetValues 按行优先将二维值矩阵批量写入当前区域（超出区域边界的行列自动截断）
// 入参: vals 二维值矩阵
// 返回: error 空区域、坐标非法或未绑定工作表错误
func (r *CellRange) SetValues(vals [][]any) error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	if r.StartRow < 0 || r.StartCol < 0 || r.EndRow < r.StartRow || r.EndCol < r.StartCol {
		return fmt.Errorf("%w: range", ErrOutOfRange)
	}
	for i, rowVals := range vals {
		if i > r.EndRow-r.StartRow {
			break
		}
		row := r.StartRow + i
		for j, v := range rowVals {
			if j > r.EndCol-r.StartCol {
				break
			}
			col := r.StartCol + j
			r.sheet.SetCellValue(row, col, v)
		}
	}
	return nil
}

// SetStyle 为当前区域内每个单元格批量应用或叠加单元格样式
// 入参: style 待应用的单元格样式指针
// 返回: error 空区域或未绑定工作表错误
func (r *CellRange) SetStyle(style *CellStyle) error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.SetRangeStyle(r.StartRow, r.StartCol, r.EndRow, r.EndCol, style)
}

// SetBorder 为当前区域按指定边位集合批量设置单元格边框（缺省sides时默认应用全部内外边框）
// 入参: border 边框线型与颜色定义, sides 可选目标边位列表
// 返回: error 空区域、坐标非法或未绑定工作表错误
func (r *CellRange) SetBorder(border CellBorder, sides ...CellBorderSide) error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	if r.StartRow < 0 || r.StartCol < 0 || r.EndRow < r.StartRow || r.EndCol < r.StartCol {
		return fmt.Errorf("%w: border range", ErrOutOfRange)
	}
	if len(sides) == 0 {
		sides = []CellBorderSide{CellBorderAll}
	}
	var hasTop, hasRight, hasBottom, hasLeft, hasInside bool
	for _, sd := range sides {
		switch sd {
		case CellBorderTop:
			hasTop = true
		case CellBorderRight:
			hasRight = true
		case CellBorderBottom:
			hasBottom = true
		case CellBorderLeft:
			hasLeft = true
		case CellBorderOutline:
			hasTop, hasRight, hasBottom, hasLeft = true, true, true, true
		case CellBorderInside:
			hasInside = true
		case CellBorderAll:
			hasTop, hasRight, hasBottom, hasLeft, hasInside = true, true, true, true, true
		}
	}
	applyCell := func(row, col, sr, sc, er, ec int) {
		var mask uint8
		if (row == sr && hasTop) || (row > sr && hasInside) {
			mask |= 1 << 0
		}
		if (col == ec && hasRight) || (col < ec && hasInside) {
			mask |= 1 << 1
		}
		if (row == er && hasBottom) || (row < er && hasInside) {
			mask |= 1 << 2
		}
		if (col == sc && hasLeft) || (col > sc && hasInside) {
			mask |= 1 << 3
		}
		if mask == 0 {
			return
		}
		var st *CellStyle
		if eff := r.sheet.effectiveCellStyle(row, col); eff != nil {
			st = eff.Clone()
		} else {
			st = &CellStyle{}
		}
		for i := 0; i < 4; i++ {
			if mask&(1<<uint(i)) != 0 {
				st.Borders[i] = xlsxCloneBorder(&border)
			}
		}
		r.sheet.SetCellStyle(row, col, st)
	}
	sr, sc, er, ec := r.StartRow, r.StartCol, r.EndRow, r.EndCol
	rowSpan := uint64(er-sr) + 1
	colSpan := uint64(ec-sc) + 1
	hi, total := bits.Mul64(rowSpan, colSpan)
	if hi != 0 || total >= xlsxRangeDenseTriggerCells {
		var rows []int
		for row, cols := range r.sheet.Rows {
			if row < sr || row > er || len(cols) == 0 {
				continue
			}
			hasAny := false
			for col := range cols {
				if col >= sc && col <= ec {
					hasAny = true
					break
				}
			}
			if hasAny {
				rows = append(rows, row)
			}
		}
		sort.Ints(rows)
		for _, row := range rows {
			cols := r.sheet.Rows[row]
			var colKeys []int
			for col := range cols {
				if col >= sc && col <= ec {
					colKeys = append(colKeys, col)
				}
			}
			sort.Ints(colKeys)
			for _, col := range colKeys {
				applyCell(row, col, sr, sc, er, ec)
			}
		}
		return nil
	}
	for row := sr; row <= er; row++ {
		for col := sc; col <= ec; col++ {
			applyCell(row, col, sr, sc, er, ec)
		}
	}
	return nil
}

// Clear 清除当前区域内所有单元格的值、公式、富文本、超链接与样式（稀疏遍历跳过空行列防整列OOM）
// 返回: error 空区域、坐标非法或未绑定工作表错误
func (r *CellRange) Clear() error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	if r.StartRow < 0 || r.StartCol < 0 || r.EndRow < r.StartRow || r.EndCol < r.StartCol {
		return fmt.Errorf("%w: clear range", ErrOutOfRange)
	}
	if len(r.sheet.Rows) == 0 {
		return nil
	}
	var rows []int
	for row, cols := range r.sheet.Rows {
		if row >= r.StartRow && row <= r.EndRow && len(cols) > 0 {
			rows = append(rows, row)
		}
	}
	sort.Ints(rows)
	for _, row := range rows {
		cols := r.sheet.Rows[row]
		if len(cols) == 0 {
			continue
		}
		var colKeys []int
		for col := range cols {
			if col >= r.StartCol && col <= r.EndCol {
				colKeys = append(colKeys, col)
			}
		}
		sort.Ints(colKeys)
		for _, col := range colKeys {
			_ = r.sheet.ClearCell(row, col)
		}
	}
	return nil
}

// Merge 将当前区域合并为单个合并单元格
// 返回: error 空区域或合并冲突错误
func (r *CellRange) Merge() error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.MergeCells(r.StartRow, r.StartCol, r.EndRow, r.EndCol)
}

// Unmerge 解除与当前区域重叠的全部合并单元格
// 返回: error 空区域或未绑定工作表错误
func (r *CellRange) Unmerge() error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	kept := r.sheet.Merges[:0]
	for _, m := range r.sheet.Merges {
		if xlsxRangesOverlap(m, *r) {
			continue
		}
		kept = append(kept, m)
	}
	r.sheet.Merges = kept
	if r.sheet.wb != nil {
		r.sheet.wb.dirtyData = true
	}
	return nil
}

// CopyTo 将当前区域完整复制到目标区域左上角（支持同表与跨表复制并自动平移相对公式引用）
// 入参: dst 目标CellRange指针
// 返回: error 空区域或越界错误
func (r *CellRange) CopyTo(dst *CellRange) error {
	if r == nil || r.sheet == nil || dst == nil || dst.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	if r.sheet == dst.sheet {
		return r.sheet.CopyRange(r.StartRow, r.StartCol, r.EndRow, r.EndCol, dst.StartRow, dst.StartCol)
	}
	return r.PasteSpecial(dst, SheetPasteSpecialOptions{Mode: SheetPasteAll})
}

// PasteSpecial 按选择性粘贴选项将当前区域粘贴到目标区域（支持同表与跨表、转置、算术运算与跳过空白）
// 入参: dst 目标CellRange指针, opts 选择性粘贴配置选项
// 返回: error 空区域或越界错误
func (r *CellRange) PasteSpecial(dst *CellRange, opts SheetPasteSpecialOptions) error {
	if r == nil || r.sheet == nil || dst == nil || dst.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	if r.StartRow < 0 || r.StartCol < 0 || r.EndRow < r.StartRow || r.EndCol < r.StartCol {
		return fmt.Errorf("%w: source range", ErrOutOfRange)
	}
	if dst.StartRow < 0 || dst.StartCol < 0 {
		return fmt.Errorf("%w: destination range", ErrOutOfRange)
	}
	srcSheet := r.sheet
	dstSheet := dst.sheet
	rowDiff := r.EndRow - r.StartRow
	colDiff := r.EndCol - r.StartCol
	outRowDiff, outColDiff := rowDiff, colDiff
	if opts.Transpose {
		outRowDiff, outColDiff = colDiff, rowDiff
	}
	if outRowDiff > math.MaxInt-dst.StartRow || outColDiff > math.MaxInt-dst.StartCol {
		return fmt.Errorf("%w: destination range", ErrOutOfRange)
	}
	dstEndRow := dst.StartRow + outRowDiff
	dstEndCol := dst.StartCol + outColDiff
	masters := xlsxCollectSharedFormulaMasters(srcSheet)
	type relPos struct {
		r int
		c int
	}
	snapMap := make(map[relPos]Cell)
	var snapKeys []relPos
	for row, cols := range srcSheet.Rows {
		if row < r.StartRow || row > r.EndRow || len(cols) == 0 {
			continue
		}
		for col, rawCell := range cols {
			if col < r.StartCol || col > r.EndCol {
				continue
			}
			c0 := xlsxCloneCell(rawCell)
			if resolved, wasShared := xlsxResolveSharedCellFormula(masters, row, col, c0); resolved != "" && wasShared {
				c0.ensureExtra().Formula = resolved
			}
			rp := relPos{r: row - r.StartRow, c: col - r.StartCol}
			snapMap[rp] = c0
			snapKeys = append(snapKeys, rp)
		}
	}
	sort.Slice(snapKeys, func(i, j int) bool {
		if snapKeys[i].r != snapKeys[j].r {
			return snapKeys[i].r < snapKeys[j].r
		}
		return snapKeys[i].c < snapKeys[j].c
	})
	reformatPastedCell := func(tr, tc int, cell *Cell) {
		if cell == nil {
			return
		}
		numFmtID, numFmt, pal := xlsxResolveCellNumFormat(dstSheet, tr, tc, cell, nil)
		switch cell.Type {
		case CellNumber, CellDate:
			raw := strings.TrimSpace(cell.Raw)
			if raw == "" {
				raw = strings.TrimSpace(cell.Text)
			}
			if fv, err := strconv.ParseFloat(raw, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
				if xlsxIsDateFormat(numFmtID, numFmt) {
					cell.Type = CellDate
				} else {
					cell.Type = CellNumber
				}
				res := xlsxFormatNumberFull(fv, numFmtID, numFmt, dstSheet.isDate1904(), pal)
				cell.Text = res.text
				if res.color != nil {
					cell.ensureExtra().NumColor = res.color
				} else if cell.Extra != nil {
					cell.Extra.NumColor = nil
				}
			}
		case CellString:
			if len(cell.richText()) == 0 {
				rawTxt := cell.Raw
				if rawTxt == "" {
					rawTxt = cell.Text
				}
				effFmt := numFmt
				if effFmt == "" && numFmtID > 0 {
					effFmt = xlsxBuiltinNumFmts[numFmtID]
				}
				if effFmt != "" {
					res := xlsxFormatTextValue(rawTxt, effFmt, pal)
					cell.Text = res.text
					if res.color != nil {
						cell.ensureExtra().NumColor = res.color
					} else if cell.Extra != nil {
						cell.Extra.NumColor = nil
					}
				} else {
					cell.Text = rawTxt
					if cell.Extra != nil {
						cell.Extra.NumColor = nil
					}
				}
			}
		}
	}
	applyOne := func(si, sj, tr, tc int, sc Cell) {
		if opts.SkipBlanks && xlsxRangeIsCellEmpty(sc) {
			return
		}
		dc := dstSheet.Cell(tr, tc)
		switch opts.Mode {
		case SheetPasteFormats:
			if sc.Style != nil {
				dstSheet.SetCellStyle(tr, tc, sc.Style.Clone())
			} else {
				dstSheet.SetCellStyle(tr, tc, nil)
			}
		case SheetPasteValues, SheetPasteValuesAndNumberFormats:
			var next Cell
			if res, errCode, okOp := xlsxApplyPasteOp(dc, sc, opts.Operation); okOp {
				if errCode != "" {
					next = Cell{Type: CellError, Raw: errCode, Text: errCode}
				} else {
					raw := strconv.FormatFloat(res, 'g', 15, 64)
					next = Cell{Type: CellNumber, Raw: raw, Text: raw}
				}
			} else {
				next = xlsxCloneCell(sc)
				if next.Extra != nil {
					next.Extra.Formula = ""
				}
				xlsxResetClonedFormulaMeta(&next)
			}
			if dc.Style != nil {
				next.Style = dc.Style.Clone()
			} else {
				next.Style = nil
			}
			if opts.Mode == SheetPasteValuesAndNumberFormats && sc.Style != nil && (sc.Style.NumberFormat != "" || sc.Style.NumberFormatID > 0) {
				if next.Style == nil {
					next.Style = &CellStyle{}
				}
				next.Style.NumberFormat = sc.Style.NumberFormat
				next.Style.NumberFormatID = sc.Style.NumberFormatID
			}
			reformatPastedCell(tr, tc, &next)
			dstSheet.SetCell(tr, tc, next)
		case SheetPasteFormulas, SheetPasteFormulasAndNumberFormats:
			var next Cell
			if opts.Operation != SheetPasteOpNone && sc.formula() == "" {
				if res, errCode, okOp := xlsxApplyPasteOp(dc, sc, opts.Operation); okOp {
					if errCode != "" {
						next = Cell{Type: CellError, Raw: errCode, Text: errCode}
					} else {
						raw := strconv.FormatFloat(res, 'g', 15, 64)
						next = Cell{Type: CellNumber, Raw: raw, Text: raw}
					}
				} else {
					next = xlsxCloneCell(sc)
					xlsxResetClonedFormulaMeta(&next)
				}
			} else {
				next = xlsxCloneCell(sc)
				xlsxResetClonedFormulaMeta(&next)
				if f := next.formula(); f != "" {
					dr := tr - (r.StartRow + si)
					dcOff := tc - (r.StartCol + sj)
					next.ensureExtra().Formula = xlsxShiftFormulaWithCtx(f, dr, dcOff, xlsxBuildRefRewriteCtx(r.sheet.wb, r.sheet, 0, 0, false))
				}
			}
			if dc.Style != nil {
				next.Style = dc.Style.Clone()
			} else {
				next.Style = nil
			}
			if opts.Mode == SheetPasteFormulasAndNumberFormats && sc.Style != nil && (sc.Style.NumberFormat != "" || sc.Style.NumberFormatID > 0) {
				if next.Style == nil {
					next.Style = &CellStyle{}
				}
				next.Style.NumberFormat = sc.Style.NumberFormat
				next.Style.NumberFormatID = sc.Style.NumberFormatID
			}
			reformatPastedCell(tr, tc, &next)
			dstSheet.SetCell(tr, tc, next)
		default:
			var next Cell
			if opts.Operation != SheetPasteOpNone && sc.formula() == "" {
				if res, errCode, okOp := xlsxApplyPasteOp(dc, sc, opts.Operation); okOp {
					if errCode != "" {
						next = Cell{Type: CellError, Raw: errCode, Text: errCode, Style: sc.Style.Clone()}
					} else {
						raw := strconv.FormatFloat(res, 'g', 15, 64)
						next = Cell{Type: CellNumber, Raw: raw, Text: raw, Style: sc.Style.Clone()}
					}
				} else {
					next = xlsxCloneCell(sc)
					xlsxResetClonedFormulaMeta(&next)
				}
			} else {
				next = xlsxCloneCell(sc)
				xlsxResetClonedFormulaMeta(&next)
				if f := next.formula(); f != "" {
					dr := tr - (r.StartRow + si)
					dcOff := tc - (r.StartCol + sj)
					next.ensureExtra().Formula = xlsxShiftFormulaWithCtx(f, dr, dcOff, xlsxBuildRefRewriteCtx(r.sheet.wb, r.sheet, 0, 0, false))
				}
			}
			reformatPastedCell(tr, tc, &next)
			dstSheet.SetCell(tr, tc, next)
		}
	}
	if !opts.SkipBlanks {
		var clearTargets []relPos
		for tr, cols := range dstSheet.Rows {
			if tr < dst.StartRow || tr > dstEndRow || len(cols) == 0 {
				continue
			}
			for tc := range cols {
				if tc < dst.StartCol || tc > dstEndCol {
					continue
				}
				di, dj := tr-dst.StartRow, tc-dst.StartCol
				si, sj := di, dj
				if opts.Transpose {
					si, sj = dj, di
				}
				if _, exists := snapMap[relPos{r: si, c: sj}]; !exists {
					clearTargets = append(clearTargets, relPos{r: tr, c: tc})
				}
			}
		}
		sort.Slice(clearTargets, func(i, j int) bool {
			if clearTargets[i].r != clearTargets[j].r {
				return clearTargets[i].r < clearTargets[j].r
			}
			return clearTargets[i].c < clearTargets[j].c
		})
		emptyCell := Cell{Type: CellEmpty}
		for _, t := range clearTargets {
			di, dj := t.r-dst.StartRow, t.c-dst.StartCol
			si, sj := di, dj
			if opts.Transpose {
				si, sj = dj, di
			}
			applyOne(si, sj, t.r, t.c, emptyCell)
		}
	}
	for _, rp := range snapKeys {
		di, dj := rp.r, rp.c
		if opts.Transpose {
			di, dj = rp.c, rp.r
		}
		applyOne(rp.r, rp.c, dst.StartRow+di, dst.StartCol+dj, snapMap[rp])
	}
	return nil
}

// FillDown 将当前区域首行的内容、样式与相对公式向下填充至整个区域
// 返回: error 空区域或未绑定工作表错误
func (r *CellRange) FillDown() error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.FillDown(*r)
}

// FillRight 将当前区域首列的内容、样式与相对公式向右填充至整个区域
// 返回: error 空区域或未绑定工作表错误
func (r *CellRange) FillRight() error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.FillRight(*r)
}

// AutoFill 以当前区域为种子区域向目标大区域执行智能自动填充
// 入参: dst 包含源区域的扩展目标区域指针, fillType 可选填充模式枚举
// 返回: error 空区域或几何错误
func (r *CellRange) AutoFill(dst *CellRange, fillType ...SheetFillType) error {
	if r == nil || r.sheet == nil || dst == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.AutoFill(*r, *dst, fillType...)
}

// FillSeries 按等差、等比或日期步长配置填充当前区域
// 入参: opts 序列填充配置选项
// 返回: error 空区域或参数错误
func (r *CellRange) FillSeries(opts SheetFillSeriesOptions) error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.FillSeries(*r, opts)
}

// RemoveDuplicates 对当前区域按指定相对列索引组合去重并压缩空行，返回移除行数
// 入参: colIndices 相对区域左边界的0基列索引切片(空则按全部列去重), hasHeader 首行是否为表头
// 返回: int 实际移除的重复行数, error 空区域错误
func (r *CellRange) RemoveDuplicates(colIndices []int, hasHeader bool) (int, error) {
	if r == nil || r.sheet == nil {
		return 0, fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.RemoveDuplicates(*r, colIndices, hasHeader)
}

// TextToColumns 将当前单列区域按分隔符或固定宽度拆分为多列
// 入参: opts 分列配置选项
// 返回: error 空区域错误
func (r *CellRange) TextToColumns(opts SheetTextToColumnsOptions) error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.TextToColumns(*r, opts)
}

// InsertShiftRight 插入当前局部区域并将右侧同行单元格右移并重定向受影响公式
// 返回: error 空区域或越界错误
func (r *CellRange) InsertShiftRight() error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.InsertRangeShiftRight(*r)
}

// InsertShiftDown 插入当前局部区域并将下方同列单元格下移并重定向受影响公式
// 返回: error 空区域或越界错误
func (r *CellRange) InsertShiftDown() error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.InsertRangeShiftDown(*r)
}

// DeleteShiftLeft 删除当前局部区域并将右侧同行单元格左移填补并重定向受影响公式
// 返回: error 空区域或越界错误
func (r *CellRange) DeleteShiftLeft() error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.DeleteRangeShiftLeft(*r)
}

// DeleteShiftUp 删除当前局部区域并将下方同列单元格上移填补并重定向受影响公式
// 返回: error 空区域或越界错误
func (r *CellRange) DeleteShiftUp() error {
	if r == nil || r.sheet == nil {
		return fmt.Errorf("%w: range", ErrNilArgument)
	}
	return r.sheet.DeleteRangeShiftUp(*r)
}

// AddChartSheet 向工作簿追加独立图表工作表（Chartsheet）并挂载指定图表模型
// 入参: name 图表工作表名称, chart 图表定义模型
// 返回: *Sheet 新建的图表工作表指针
func (wb *Workbook) AddChartSheet(name string, chart Chart) *Sheet {
	if wb == nil {
		return nil
	}
	shName := strings.TrimSpace(name)
	if shName == "" {
		shName = fmt.Sprintf("Chart%d", len(wb.Sheets)+1)
	}
	chCopy := cloneChartPtr(&chart)
	sh := &Sheet{
		Name:             shName,
		IsChartSheet:     true,
		DefaultColWidth:  xlsxDefaultColWidthPt,
		DefaultRowHeight: xlsxDefaultRowHeightPt,
		PageSetup:        DefaultSheetPageSetup(),
		MaxRow:           -1,
		MaxCol:           -1,
		date1904:         wb.Date1904,
		wb:               wb,
		Charts: []SheetChart{{
			Name:  shName,
			Chart: chCopy,
		}},
	}
	wb.Sheets = append(wb.Sheets, sh)
	wb.markFullDirty()
	return sh
}

// UpdateNamedStyle 修改工作簿命名样式定义并级联刷新全部绑定该StyleName单元格的样式属性
// 入参: name 命名样式名称（大小写不敏感）, style 更新后的命名样式定义
// 返回: error 空工作簿、无效名称或样式未找到错误
func (wb *Workbook) UpdateNamedStyle(name string, style *CellStyle) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	want := strings.TrimSpace(name)
	if want == "" {
		return fmt.Errorf("%w: named style", ErrInvalidReference)
	}
	idx := -1
	for i := range wb.NamedStyles {
		if strings.EqualFold(wb.NamedStyles[i].Name, want) {
			idx = i
			break
		}
	}
	if idx < 0 {
		return fmt.Errorf("%w: named style %q", ErrNotFound, want)
	}
	oldSt := wb.NamedStyles[idx].Style
	newSt := style.Clone()
	wb.NamedStyles[idx].Style = newSt
	nsRef := newSt
	if nsRef == nil {
		nsRef = &CellStyle{}
	}
	colorEq := func(a, b *gfxgo.Color) bool {
		if a == nil && b == nil {
			return true
		}
		if a == nil || b == nil {
			return false
		}
		return *a == *b
	}
	themeEq := func(a, b *CellThemeColor) bool {
		if a == nil && b == nil {
			return true
		}
		if a == nil || b == nil {
			return false
		}
		return a.Theme == b.Theme && math.Abs(a.Tint-b.Tint) < 1e-9
	}
	borderEq := func(a, b *CellBorder) bool {
		if a == nil && b == nil {
			return true
		}
		if a == nil || b == nil {
			return false
		}
		return strings.EqualFold(a.Style, b.Style) && colorEq(a.Color, b.Color) && themeEq(a.ThemeColor, b.ThemeColor)
	}
	gradEq := func(a, b *CellGradientFill) bool {
		if a == nil && b == nil {
			return true
		}
		if a == nil || b == nil {
			return false
		}
		if a.Type != b.Type || math.Abs(a.Degree-b.Degree) > 1e-9 || len(a.Stops) != len(b.Stops) {
			return false
		}
		for i := range a.Stops {
			if math.Abs(a.Stops[i].Offset-b.Stops[i].Offset) > 1e-9 || a.Stops[i].Color != b.Stops[i].Color {
				return false
			}
		}
		return true
	}
	boolPtrEq := func(a, b *bool) bool {
		if a == nil && b == nil {
			return true
		}
		if a == nil || b == nil {
			return false
		}
		return *a == *b
	}
	cloneColorPtr := func(c *gfxgo.Color) *gfxgo.Color {
		if c == nil {
			return nil
		}
		cp := *c
		return &cp
	}
	cloneThemePtr := func(tc *CellThemeColor) *CellThemeColor {
		if tc == nil {
			return nil
		}
		cp := *tc
		return &cp
	}
	cloneBoolPtr := func(b *bool) *bool {
		if b == nil {
			return nil
		}
		cp := *b
		return &cp
	}
	cloneGradPtr := func(g *CellGradientFill) *CellGradientFill {
		if g == nil {
			return nil
		}
		cp := *g
		cp.Stops = append([]CellGradientStop(nil), g.Stops...)
		return &cp
	}
	for _, sh := range wb.Sheets {
		if sh == nil {
			continue
		}
		for r, cols := range sh.Rows {
			for c, cell := range cols {
				if cell.Style == nil || !strings.EqualFold(cell.Style.StyleName, want) {
					continue
				}
				cs := cell.Style
				updated := cs.Clone()
				updated.StyleName = wb.NamedStyles[idx].Name
				if cs.FontFamily == "" || (oldSt != nil && strings.EqualFold(cs.FontFamily, oldSt.FontFamily)) {
					updated.FontFamily = nsRef.FontFamily
				}
				if cs.FontScheme == "" || (oldSt != nil && cs.FontScheme == oldSt.FontScheme) {
					updated.FontScheme = nsRef.FontScheme
				}
				if cs.FontSize == 0 || (oldSt != nil && math.Abs(cs.FontSize-oldSt.FontSize) < 1e-9) {
					updated.FontSize = nsRef.FontSize
				}
				if (!cs.Bold && (oldSt == nil || !oldSt.Bold)) || (oldSt != nil && cs.Bold == oldSt.Bold) {
					updated.Bold = nsRef.Bold
				}
				if (!cs.Italic && (oldSt == nil || !oldSt.Italic)) || (oldSt != nil && cs.Italic == oldSt.Italic) {
					updated.Italic = nsRef.Italic
				}
				if (!cs.Underline && (oldSt == nil || !oldSt.Underline)) || (oldSt != nil && cs.Underline == oldSt.Underline) {
					updated.Underline = nsRef.Underline
				}
				if cs.UnderlineStyle == "" || (oldSt != nil && cs.UnderlineStyle == oldSt.UnderlineStyle) {
					updated.UnderlineStyle = nsRef.UnderlineStyle
				}
				if (!cs.Strikeout && (oldSt == nil || !oldSt.Strikeout)) || (oldSt != nil && cs.Strikeout == oldSt.Strikeout) {
					updated.Strikeout = nsRef.Strikeout
				}
				if cs.FontBaseline == "" || (oldSt != nil && cs.FontBaseline == oldSt.FontBaseline) {
					updated.FontBaseline = nsRef.FontBaseline
				}
				if cs.FontColor == nil || (oldSt != nil && colorEq(cs.FontColor, oldSt.FontColor)) {
					updated.FontColor = cloneColorPtr(nsRef.FontColor)
				}
				if cs.FontThemeColor == nil || (oldSt != nil && themeEq(cs.FontThemeColor, oldSt.FontThemeColor)) {
					updated.FontThemeColor = cloneThemePtr(nsRef.FontThemeColor)
				}
				if cs.FillColor == nil || (oldSt != nil && colorEq(cs.FillColor, oldSt.FillColor)) {
					updated.FillColor = cloneColorPtr(nsRef.FillColor)
				}
				if cs.FillThemeColor == nil || (oldSt != nil && themeEq(cs.FillThemeColor, oldSt.FillThemeColor)) {
					updated.FillThemeColor = cloneThemePtr(nsRef.FillThemeColor)
				}
				if cs.FillBackgroundColor == nil || (oldSt != nil && colorEq(cs.FillBackgroundColor, oldSt.FillBackgroundColor)) {
					updated.FillBackgroundColor = cloneColorPtr(nsRef.FillBackgroundColor)
				}
				if cs.FillPattern == "" || (oldSt != nil && cs.FillPattern == oldSt.FillPattern) {
					updated.FillPattern = nsRef.FillPattern
				}
				if cs.GradientFill == nil || (oldSt != nil && gradEq(cs.GradientFill, oldSt.GradientFill)) {
					updated.GradientFill = cloneGradPtr(nsRef.GradientFill)
				}
				if cs.Align == "" || (oldSt != nil && strings.EqualFold(cs.Align, oldSt.Align)) {
					updated.Align = nsRef.Align
				}
				if cs.VerticalAlign == "" || (oldSt != nil && strings.EqualFold(cs.VerticalAlign, oldSt.VerticalAlign)) {
					updated.VerticalAlign = nsRef.VerticalAlign
				}
				if (!cs.WrapText && (oldSt == nil || !oldSt.WrapText)) || (oldSt != nil && cs.WrapText == oldSt.WrapText) {
					updated.WrapText = nsRef.WrapText
				}
				if cs.TextRotation == 0 || (oldSt != nil && cs.TextRotation == oldSt.TextRotation) {
					updated.TextRotation = nsRef.TextRotation
				}
				if cs.Indent == 0 || (oldSt != nil && cs.Indent == oldSt.Indent) {
					updated.Indent = nsRef.Indent
				}
				if (!cs.ShrinkToFit && (oldSt == nil || !oldSt.ShrinkToFit)) || (oldSt != nil && cs.ShrinkToFit == oldSt.ShrinkToFit) {
					updated.ShrinkToFit = nsRef.ShrinkToFit
				}
				if (!cs.JustifyLastLine && (oldSt == nil || !oldSt.JustifyLastLine)) || (oldSt != nil && cs.JustifyLastLine == oldSt.JustifyLastLine) {
					updated.JustifyLastLine = nsRef.JustifyLastLine
				}
				if cs.ReadingOrder == 0 || (oldSt != nil && cs.ReadingOrder == oldSt.ReadingOrder) {
					updated.ReadingOrder = nsRef.ReadingOrder
				}
				if (cs.NumberFormat == "" && cs.NumberFormatID == 0) || (oldSt != nil && cs.NumberFormat == oldSt.NumberFormat && cs.NumberFormatID == oldSt.NumberFormatID) {
					updated.NumberFormat = nsRef.NumberFormat
					updated.NumberFormatID = nsRef.NumberFormatID
				}
				for bi := 0; bi < 4; bi++ {
					if cs.Borders[bi] == nil || (oldSt != nil && borderEq(cs.Borders[bi], oldSt.Borders[bi])) {
						updated.Borders[bi] = xlsxCloneBorder(nsRef.Borders[bi])
					}
				}
				if cs.Diagonal == nil || (oldSt != nil && borderEq(cs.Diagonal, oldSt.Diagonal)) {
					updated.Diagonal = xlsxCloneBorder(nsRef.Diagonal)
				}
				if (!cs.DiagonalUp && (oldSt == nil || !oldSt.DiagonalUp)) || (oldSt != nil && cs.DiagonalUp == oldSt.DiagonalUp) {
					updated.DiagonalUp = nsRef.DiagonalUp
				}
				if (!cs.DiagonalDown && (oldSt == nil || !oldSt.DiagonalDown)) || (oldSt != nil && cs.DiagonalDown == oldSt.DiagonalDown) {
					updated.DiagonalDown = nsRef.DiagonalDown
				}
				if cs.Locked == nil || (oldSt != nil && boolPtrEq(cs.Locked, oldSt.Locked)) {
					updated.Locked = cloneBoolPtr(nsRef.Locked)
				}
				if cs.Hidden == nil || (oldSt != nil && boolPtrEq(cs.Hidden, oldSt.Hidden)) {
					updated.Hidden = cloneBoolPtr(nsRef.Hidden)
				}
				if cs.Lang == "" || (oldSt != nil && cs.Lang == oldSt.Lang) {
					updated.Lang = nsRef.Lang
				}
				cell.Style = updated
				cols[c] = cell
				sh.Rows[r] = cols
			}
		}
	}
	wb.dirtyData = true
	return nil
}

// AddPerson 向工作簿添加现代对话式批注作者档案并在ID缺失时自动生成唯一GUID
// 入参: person 作者档案信息
// 返回: WorkbookPerson 实际注册后的作者档案
func (wb *Workbook) AddPerson(person WorkbookPerson) WorkbookPerson {
	if wb == nil {
		return person
	}
	used := make(map[string]bool, len(wb.People))
	for _, p := range wb.People {
		if p.ID != "" {
			used[strings.ToUpper(p.ID)] = true
		}
	}
	if strings.TrimSpace(person.ID) == "" {
		for seq := len(wb.People) + 1; ; seq++ {
			cand := fmt.Sprintf("{30000000-0000-0000-0000-%012d}", seq)
			if !used[strings.ToUpper(cand)] {
				person.ID = cand
				break
			}
		}
	} else {
		for i := range wb.People {
			if strings.EqualFold(wb.People[i].ID, person.ID) {
				wb.People[i] = person
				wb.dirtyData = true
				return person
			}
		}
	}
	if person.ProviderID == "" {
		person.ProviderID = "None"
	}
	wb.People = append(wb.People, person)
	wb.dirtyData = true
	return person
}

// DeletePerson 按作者ID从工作簿删除现代对话式批注作者档案
// 入参: id 待删除作者GUID
// 返回: error 空工作簿或未找到错误
func (wb *Workbook) DeletePerson(id string) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	want := strings.TrimSpace(id)
	if want == "" {
		return fmt.Errorf("%w: person id", ErrInvalidReference)
	}
	kept := wb.People[:0]
	removed := false
	for _, p := range wb.People {
		if strings.EqualFold(p.ID, want) {
			removed = true
			continue
		}
		kept = append(kept, p)
	}
	wb.People = kept
	if !removed {
		return fmt.Errorf("%w: person %q", ErrNotFound, id)
	}
	wb.dirtyData = true
	return nil
}

// UpdateDefinedName 按名称（及可选作用域LocalSheetID）更新工作簿已有定义名称的公式、注释、函数与隐藏属性
// 入参: dn 更新后的定义名称配置
// 返回: error 空工作簿、无效名称或未找到错误
func (wb *Workbook) UpdateDefinedName(dn DefinedName) error {
	if wb == nil {
		return fmt.Errorf("%w: workbook", ErrNilArgument)
	}
	if strings.TrimSpace(dn.Name) == "" {
		return fmt.Errorf("%w: defined name", ErrInvalidReference)
	}
	for i := range wb.DefinedNames {
		cur := wb.DefinedNames[i]
		if !strings.EqualFold(cur.Name, dn.Name) {
			continue
		}
		if dn.HasLocalSheetID && (!cur.HasLocalSheetID || cur.LocalSheetID != dn.LocalSheetID) {
			continue
		}
		wb.DefinedNames[i] = dn
		wb.markFullDirty()
		return nil
	}
	return fmt.Errorf("%w: defined name %q", ErrNotFound, dn.Name)
}

// syncPivotCharts 扫描工作簿中全部带PivotSource的透视图并按关联透视表最新结果网格同步刷新系列数据与缓存
func (wb *Workbook) syncPivotCharts() {
	if wb == nil {
		return
	}
	findPivot := func(raw string) (*Sheet, *PivotTable) {
		wantSheet, wantPT := xlsxNormalizePivotSourceName(raw)
		if wantPT == "" {
			return nil, nil
		}
		for _, sh := range wb.Sheets {
			if sh == nil {
				continue
			}
			if wantSheet != "" && !strings.EqualFold(sh.Name, wantSheet) {
				continue
			}
			for pi := range sh.PivotTables {
				if strings.EqualFold(sh.PivotTables[pi].Name, wantPT) {
					return sh, &sh.PivotTables[pi]
				}
			}
		}
		for _, sh := range wb.Sheets {
			if sh == nil {
				continue
			}
			for pi := range sh.PivotTables {
				if strings.EqualFold(sh.PivotTables[pi].Name, wantPT) {
					return sh, &sh.PivotTables[pi]
				}
			}
		}
		return nil, nil
	}
	for _, sh := range wb.Sheets {
		if sh == nil {
			continue
		}
		for ci := range sh.Charts {
			ch := sh.Charts[ci].Chart
			if ch == nil || ch.PivotSource == nil || strings.TrimSpace(ch.PivotSource.Name) == "" {
				continue
			}
			ptSheet, pt := findPivot(ch.PivotSource.Name)
			if ptSheet == nil || pt == nil {
				continue
			}
			newSeries := xlsxExtractPivotChartSeries(ptSheet, pt)
			if len(newSeries) == 0 {
				continue
			}
			for si := range newSeries {
				if si < len(ch.Series) {
					old := ch.Series[si]
					newSeries[si].Type = old.Type
					newSeries[si].Grouping = old.Grouping
					newSeries[si].Fill = old.Fill
					newSeries[si].Stroke = old.Stroke
					newSeries[si].DataLabels = old.DataLabels
					newSeries[si].Marker = old.Marker
				}
			}
			ch.Series = newSeries
			ch.ExternalWorkbook = nil
			ch.RawXML = nil
		}
	}
}

// SetItemCollapsed 设置透视表指定字段与成员项的展开或折叠状态
// 入参: field 字段名称（大小写不敏感）, item 成员项文本标签, collapsed true表示折叠收起，false表示展开
// 返回: error 空透视表或字段未找到错误
func (pt *PivotTable) SetItemCollapsed(field, item string, collapsed bool) error {
	if pt == nil {
		return fmt.Errorf("%w: pivot table", ErrNilArgument)
	}
	wantField := strings.ToLower(strings.TrimSpace(field))
	wantItem := strings.TrimSpace(item)
	if wantField == "" || wantItem == "" {
		return fmt.Errorf("%w: pivot field or item", ErrInvalidReference)
	}
	fi := -1
	for i := range pt.Fields {
		if strings.ToLower(strings.TrimSpace(pt.Fields[i].Name)) == wantField {
			fi = i
			break
		}
	}
	if fi < 0 {
		return fmt.Errorf("%w: pivot field %q", ErrNotFound, field)
	}
	pf := &pt.Fields[fi]
	if collapsed {
		for _, ex := range pf.CollapsedItems {
			if strings.EqualFold(strings.TrimSpace(ex), wantItem) {
				pt.origModified = true
				return nil
			}
		}
		pf.CollapsedItems = append(pf.CollapsedItems, wantItem)
		pt.origModified = true
		return nil
	}
	kept := pf.CollapsedItems[:0]
	for _, ex := range pf.CollapsedItems {
		if !strings.EqualFold(strings.TrimSpace(ex), wantItem) {
			kept = append(kept, ex)
		}
	}
	pf.CollapsedItems = kept
	pt.origModified = true
	return nil
}

// CellRange 创建绑定当前工作表的单元格区域对象
// 入参: startRow 起始零基行号, startCol 起始零基列号, endRow 结束零基行号, endCol 结束零基列号
// 返回: *CellRange 绑定当前工作表的CellRange指针
func (s *Sheet) CellRange(startRow, startCol, endRow, endCol int) *CellRange {
	if s == nil {
		return nil
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if startCol > endCol {
		startCol, endCol = endCol, startCol
	}
	startRow = max(0, startRow)
	endRow = max(startRow, endRow)
	startCol = max(0, startCol)
	endCol = max(startCol, endCol)
	return &CellRange{
		StartRow: startRow,
		StartCol: startCol,
		EndRow:   endRow,
		EndCol:   endCol,
		sheet:    s,
	}
}

// CellRangeByRef 通过A1或A1:C5引用字符串创建绑定当前工作表的单元格区域对象
// 入参: ref A1或区间引用字符串
// 返回: *CellRange 绑定当前工作表的区域指针, error 接收者为nil或引用格式错误
func (s *Sheet) CellRangeByRef(ref string) (*CellRange, error) {
	if s == nil {
		return nil, fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	rng, ok := xlsxParseRangeRef(ref)
	if !ok {
		return nil, fmt.Errorf("%w: %q", ErrInvalidReference, ref)
	}
	rng.sheet = s
	return &rng, nil
}

// UsedRange 计算并返回当前工作表中包含实际数据或样式单元格的最小外接矩形区域
// 返回: *CellRange 工作表已用区域指针（全空表返回nil）
func (s *Sheet) UsedRange() *CellRange {
	if s == nil {
		return nil
	}
	minR, minC := -1, -1
	maxR, maxC := -1, -1
	for r, cols := range s.Rows {
		for c, cell := range cols {
			if xlsxRangeIsCellEmpty(cell) && cell.Style == nil {
				continue
			}
			if minR < 0 || r < minR {
				minR = r
			}
			if r > maxR {
				maxR = r
			}
			if minC < 0 || c < minC {
				minC = c
			}
			if c > maxC {
				maxC = c
			}
		}
	}
	if minR < 0 {
		return nil
	}
	return &CellRange{StartRow: minR, StartCol: minC, EndRow: maxR, EndCol: maxC, sheet: s}
}

// CurrentRegion 从指定单元格出发按8邻域连续非空单元格扩展返回周围被空行空列包围的数据区块
// 入参: row 起点零基行号, col 起点零基列号
// 返回: *CellRange 当前数据区块CellRange指针
func (s *Sheet) CurrentRegion(row, col int) *CellRange {
	if s == nil || row < 0 || col < 0 {
		return nil
	}
	isFilled := func(r, c int) bool {
		if r < 0 || c < 0 {
			return false
		}
		return !xlsxRangeIsCellEmpty(s.Cell(r, c))
	}
	sr, sc, er, ec := row, col, row, col
	expanded := true
	for expanded {
		expanded = false
		if sr > 0 {
			maxC := ec
			if maxC < math.MaxInt {
				maxC++
			}
			for c := max(0, sc-1); c <= maxC; c++ {
				if isFilled(sr-1, c) {
					sr--
					expanded = true
					break
				}
			}
		}
		if er < math.MaxInt {
			maxC := ec
			if maxC < math.MaxInt {
				maxC++
			}
			for c := max(0, sc-1); c <= maxC; c++ {
				if isFilled(er+1, c) {
					er++
					expanded = true
					break
				}
			}
		}
		if sc > 0 {
			maxR := er
			if maxR < math.MaxInt {
				maxR++
			}
			for r := max(0, sr-1); r <= maxR; r++ {
				if isFilled(r, sc-1) {
					sc--
					expanded = true
					break
				}
			}
		}
		if ec < math.MaxInt {
			maxR := er
			if maxR < math.MaxInt {
				maxR++
			}
			for r := max(0, sr-1); r <= maxR; r++ {
				if isFilled(r, ec+1) {
					ec++
					expanded = true
					break
				}
			}
		}
	}
	return &CellRange{StartRow: sr, StartCol: sc, EndRow: er, EndCol: ec, sheet: s}
}

// PasteSpecial 在当前工作表内按指定选择性粘贴选项将源区域粘贴至目标区域
// 入参: src 源零基区域, dst 目标起始零基区域, opts 选择性粘贴配置选项
// 返回: error 接收者为nil或越界错误
func (s *Sheet) PasteSpecial(src, dst CellRange, opts SheetPasteSpecialOptions) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	src.sheet = s
	dst.sheet = s
	return src.PasteSpecial(&dst, opts)
}

// FillDown 将指定区域首行的内容、样式与公式向下填充至该区域所有后续行并自动平移相对引用
// 入参: rng 目标区域
// 返回: error 接收者为nil或区域无效错误
func (s *Sheet) FillDown(rng CellRange) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if rng.StartRow < 0 || rng.StartCol < 0 || rng.EndRow < rng.StartRow || rng.EndCol < rng.StartCol {
		return fmt.Errorf("%w: fill down range", ErrOutOfRange)
	}
	masters := xlsxCollectSharedFormulaMasters(s)
	rctx := xlsxBuildRefRewriteCtx(s.wb, s, 0, 0, false)
	for c := rng.StartCol; c <= rng.EndCol; c++ {
		src := xlsxCloneCell(s.Cell(rng.StartRow, c))
		if resolved, wasShared := xlsxResolveSharedCellFormula(masters, rng.StartRow, c, src); resolved != "" && wasShared {
			src.ensureExtra().Formula = resolved
		}
		for r := rng.StartRow + 1; r <= rng.EndRow; r++ {
			next := xlsxCloneCell(src)
			xlsxResetClonedFormulaMeta(&next)
			if f := next.formula(); f != "" {
				next.ensureExtra().Formula = xlsxShiftFormulaWithCtx(f, r-rng.StartRow, 0, rctx)
			}
			s.SetCell(r, c, next)
		}
	}
	return nil
}

// FillRight 将指定区域首列的内容、样式与公式向右填充至该区域所有后续列并自动平移相对引用
// 入参: rng 目标区域
// 返回: error 接收者为nil或区域无效错误
func (s *Sheet) FillRight(rng CellRange) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if rng.StartRow < 0 || rng.StartCol < 0 || rng.EndRow < rng.StartRow || rng.EndCol < rng.StartCol {
		return fmt.Errorf("%w: fill right range", ErrOutOfRange)
	}
	masters := xlsxCollectSharedFormulaMasters(s)
	rctx := xlsxBuildRefRewriteCtx(s.wb, s, 0, 0, false)
	for r := rng.StartRow; r <= rng.EndRow; r++ {
		src := xlsxCloneCell(s.Cell(r, rng.StartCol))
		if resolved, wasShared := xlsxResolveSharedCellFormula(masters, r, rng.StartCol, src); resolved != "" && wasShared {
			src.ensureExtra().Formula = resolved
		}
		for c := rng.StartCol + 1; c <= rng.EndCol; c++ {
			next := xlsxCloneCell(src)
			xlsxResetClonedFormulaMeta(&next)
			if f := next.formula(); f != "" {
				next.ensureExtra().Formula = xlsxShiftFormulaWithCtx(f, 0, c-rng.StartCol, rctx)
			}
			s.SetCell(r, c, next)
		}
	}
	return nil
}

// AutoFill 按Excel自动填充手柄规则将种子区域src智能外推扩展至包含src的整个目标区域dst
// 支持公式相对引用偏移、线性等差、等比、日期（日/工作日/月/年）、星期月份列表及文本序号(如Q1->Q2、第1项->第2项)
// 入参: src 源种子区域, dst 包含源区域的目标扩展区域, fillType 可选填充模式
// 返回: error 接收者为nil或区域几何不合法错误
func (s *Sheet) AutoFill(src, dst CellRange, fillType ...SheetFillType) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	ft := SheetFillDefault
	if len(fillType) > 0 {
		ft = fillType[0]
	}
	if src.StartRow < 0 || src.StartCol < 0 || src.EndRow < src.StartRow || src.EndCol < src.StartCol || dst.StartRow < 0 || dst.StartCol < 0 || dst.EndRow < dst.StartRow || dst.EndCol < dst.StartCol {
		return fmt.Errorf("%w: autofill range", ErrOutOfRange)
	}
	sameCols := src.StartCol == dst.StartCol && src.EndCol == dst.EndCol
	sameRows := src.StartRow == dst.StartRow && src.EndRow == dst.EndRow
	if !sameCols && !sameRows {
		return fmt.Errorf("%w: autofill destination must align with source rows or columns", ErrInvalidReference)
	}
	date1904 := s.isDate1904()
	autoFillCtx := xlsxBuildRefRewriteCtx(s.wb, s, 0, 0, false)
	fillLine := func(seeds []Cell, totalLen int, isRowDir bool, baseR, baseC int) {
		nSeed := len(seeds)
		if nSeed == 0 || totalLen <= nSeed {
			return
		}
		allFormula := true
		for _, sc := range seeds {
			if sc.formula() == "" {
				allFormula = false
				break
			}
		}
		if allFormula || ft == SheetFillCopy {
			for idx := nSeed; idx < totalLen; idx++ {
				srcIdx := idx % nSeed
				next := xlsxCloneCell(seeds[srcIdx])
				xlsxResetClonedFormulaMeta(&next)
				if f := next.formula(); f != "" {
					if isRowDir {
						next.ensureExtra().Formula = xlsxShiftFormulaWithCtx(f, 0, idx-srcIdx, autoFillCtx)
					} else {
						next.ensureExtra().Formula = xlsxShiftFormulaWithCtx(f, idx-srcIdx, 0, autoFillCtx)
					}
				}
				if isRowDir {
					s.SetCell(baseR, baseC+idx, next)
				} else {
					s.SetCell(baseR+idx, baseC, next)
				}
			}
			return
		}
		isDateSeed := true
		var dateTimes []time.Time
		for _, sc := range seeds {
			fv, okF := xlsxRangeCellToFloat(sc)
			isDt := sc.Type == CellDate || (sc.Style != nil && xlsxIsDateFormat(sc.Style.NumberFormatID, sc.Style.NumberFormat))
			if !okF || !isDt {
				isDateSeed = false
				break
			}
			dateTimes = append(dateTimes, xlsxSerialToTime(fv, date1904))
		}
		if isDateSeed && len(dateTimes) > 0 {
			unit := SheetFillDateDay
			step := 1
			switch ft {
			case SheetFillWeekdays:
				unit = SheetFillDateWeekday
			case SheetFillMonths:
				unit = SheetFillDateMonth
			case SheetFillYears:
				unit = SheetFillDateYear
			default:
				if len(dateTimes) >= 2 {
					d0, d1 := dateTimes[0], dateTimes[1]
					if d0.Day() == d1.Day() && d0.Month() == d1.Month() && d0.Year() != d1.Year() {
						unit = SheetFillDateYear
						step = d1.Year() - d0.Year()
					} else if d0.Day() == d1.Day() && (d1.Year()*12+int(d1.Month())) != (d0.Year()*12+int(d0.Month())) {
						unit = SheetFillDateMonth
						step = (d1.Year()*12 + int(d1.Month())) - (d0.Year()*12 + int(d0.Month()))
					} else {
						step = int(math.Round(d1.Sub(d0).Hours() / 24.0))
						if step == 0 {
							step = 1
						}
					}
				}
			}
			baseStyle := seeds[nSeed-1].Style
			for idx := nSeed; idx < totalLen; idx++ {
				tNext := xlsxAdvanceDateByUnit(dateTimes[nSeed-1], unit, step*(idx-nSeed+1))
				serial := xlsxTimeToSerial(tNext, date1904)
				raw := strconv.FormatFloat(serial, 'g', 15, 64)
				st := baseStyle.Clone()
				if st == nil {
					st = &CellStyle{NumberFormat: "yyyy-mm-dd"}
				} else if st.NumberFormat == "" && st.NumberFormatID == 0 {
					st.NumberFormat = "yyyy-mm-dd"
				}
				txt := xlsxFormatNumberFull(serial, st.NumberFormatID, st.NumberFormat, date1904, nil).text
				cell := Cell{Type: CellDate, Raw: raw, Text: txt, Style: st}
				if isRowDir {
					s.SetCell(baseR, baseC+idx, cell)
				} else {
					s.SetCell(baseR+idx, baseC, cell)
				}
			}
			return
		}
		allNum := true
		nums := make([]float64, nSeed)
		for i, sc := range seeds {
			fv, okF := xlsxRangeCellToFloat(sc)
			if !okF {
				allNum = false
				break
			}
			nums[i] = fv
		}
		if allNum {
			baseStyle := seeds[nSeed-1].Style
			for idx := nSeed; idx < totalLen; idx++ {
				var v float64
				if ft == SheetFillGrowth {
					ratio := 2.0
					if nSeed >= 2 && nums[0] != 0 {
						ratio = nums[1] / nums[0]
					}
					v = nums[0] * math.Pow(ratio, float64(idx))
				} else {
					step := 1.0
					if nSeed == 1 && ft == SheetFillDefault {
						step = 0.0
					} else if nSeed >= 2 {
						step = (nums[nSeed-1] - nums[0]) / float64(nSeed-1)
					}
					v = nums[0] + step*float64(idx)
				}
				raw := strconv.FormatFloat(v, 'g', 15, 64)
				txt := raw
				st := baseStyle.Clone()
				if st != nil && (st.NumberFormat != "" || st.NumberFormatID > 0) {
					txt = xlsxFormatNumberFull(v, st.NumberFormatID, st.NumberFormat, date1904, nil).text
				}
				cell := Cell{Type: CellNumber, Raw: raw, Text: txt, Style: st}
				if isRowDir {
					s.SetCell(baseR, baseC+idx, cell)
				} else {
					s.SetCell(baseR+idx, baseC, cell)
				}
			}
			return
		}
		texts := make([]string, nSeed)
		for i, sc := range seeds {
			if sc.Text != "" {
				texts[i] = sc.Text
			} else {
				texts[i] = sc.Raw
			}
		}
		if li, startPos, step := xlsxMatchAutoFillList(texts); li >= 0 {
			lst := xlsxAutoFillLists[li]
			n := len(lst)
			baseStyle := seeds[nSeed-1].Style
			for idx := nSeed; idx < totalLen; idx++ {
				txt := lst[(startPos+idx*step)%n]
				cell := Cell{Type: CellString, Raw: txt, Text: txt, Style: baseStyle.Clone()}
				if isRowDir {
					s.SetCell(baseR, baseC+idx, cell)
				} else {
					s.SetCell(baseR+idx, baseC, cell)
				}
			}
			return
		}
		pref0, num0, w0, suf0, okTok := xlsxParseTextSequenceToken(texts[0])
		if okTok {
			allMatchTok := true
			seqNums := make([]int, nSeed)
			seqNums[0] = num0
			for i := 1; i < nSeed; i++ {
				pi, ni, wi, si, oki := xlsxParseTextSequenceToken(texts[i])
				if !oki || pi != pref0 || si != suf0 {
					allMatchTok = false
					break
				}
				if wi > w0 {
					w0 = wi
				}
				seqNums[i] = ni
			}
			if allMatchTok {
				step := 1
				if nSeed >= 2 {
					step = seqNums[1] - seqNums[0]
				}
				baseStyle := seeds[nSeed-1].Style
				for idx := nSeed; idx < totalLen; idx++ {
					txt := xlsxFormatTextSequence(pref0, seqNums[0]+idx*step, w0, suf0)
					cell := Cell{Type: CellString, Raw: txt, Text: txt, Style: baseStyle.Clone()}
					if isRowDir {
						s.SetCell(baseR, baseC+idx, cell)
					} else {
						s.SetCell(baseR+idx, baseC, cell)
					}
				}
				return
			}
		}
		for idx := nSeed; idx < totalLen; idx++ {
			srcIdx := idx % nSeed
			next := xlsxCloneCell(seeds[srcIdx])
			xlsxResetClonedFormulaMeta(&next)
			if f := next.formula(); f != "" {
				if isRowDir {
					next.ensureExtra().Formula = xlsxShiftFormulaWithCtx(f, 0, idx-srcIdx, autoFillCtx)
				} else {
					next.ensureExtra().Formula = xlsxShiftFormulaWithCtx(f, idx-srcIdx, 0, autoFillCtx)
				}
			}
			if isRowDir {
				s.SetCell(baseR, baseC+idx, next)
			} else {
				s.SetCell(baseR+idx, baseC, next)
			}
		}
	}
	masters := xlsxCollectSharedFormulaMasters(s)
	if sameCols && dst.EndRow >= src.EndRow && dst.StartRow == src.StartRow {
		nSeed := src.EndRow - src.StartRow + 1
		total := dst.EndRow - dst.StartRow + 1
		for c := src.StartCol; c <= src.EndCol; c++ {
			seeds := make([]Cell, nSeed)
			for i := 0; i < nSeed; i++ {
				sc := xlsxCloneCell(s.Cell(src.StartRow+i, c))
				if resolved, wasShared := xlsxResolveSharedCellFormula(masters, src.StartRow+i, c, sc); resolved != "" && wasShared {
					sc.ensureExtra().Formula = resolved
				}
				seeds[i] = sc
			}
			fillLine(seeds, total, false, src.StartRow, c)
		}
		return nil
	}
	if sameRows && dst.EndCol >= src.EndCol && dst.StartCol == src.StartCol {
		nSeed := src.EndCol - src.StartCol + 1
		total := dst.EndCol - dst.StartCol + 1
		for r := src.StartRow; r <= src.EndRow; r++ {
			seeds := make([]Cell, nSeed)
			for j := 0; j < nSeed; j++ {
				sc := xlsxCloneCell(s.Cell(r, src.StartCol+j))
				if resolved, wasShared := xlsxResolveSharedCellFormula(masters, r, src.StartCol+j, sc); resolved != "" && wasShared {
					sc.ensureExtra().Formula = resolved
				}
				seeds[j] = sc
			}
			fillLine(seeds, total, true, r, src.StartCol)
		}
		return nil
	}
	return fmt.Errorf("%w: autofill must extend downward or rightward from source", ErrInvalidReference)
}

// FillSeries 按线性等差、几何等比或日期序列步长配置填充指定区域
// 入参: rng 待填充零基区域, opts 序列填充选项
// 返回: error 接收者为nil或区域越界错误
func (s *Sheet) FillSeries(rng CellRange, opts SheetFillSeriesOptions) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if rng.StartRow < 0 || rng.StartCol < 0 || rng.EndRow < rng.StartRow || rng.EndCol < rng.StartCol {
		return fmt.Errorf("%w: fill series range", ErrOutOfRange)
	}
	if math.IsNaN(opts.Step) || math.IsInf(opts.Step, 0) {
		return fmt.Errorf("%w: non-finite fill step", ErrInvalidArgument)
	}
	if opts.Stop != nil && (math.IsNaN(*opts.Stop) || math.IsInf(*opts.Stop, 0)) {
		return fmt.Errorf("%w: non-finite fill stop", ErrInvalidArgument)
	}
	if (opts.Type == SheetFillDefault || opts.Type == SheetFillSeries) && !opts.Trend {
		if opts.ByRows {
			return s.AutoFill(CellRange{StartRow: rng.StartRow, StartCol: rng.StartCol, EndRow: rng.EndRow, EndCol: rng.StartCol}, rng, SheetFillSeries)
		}
		return s.AutoFill(CellRange{StartRow: rng.StartRow, StartCol: rng.StartCol, EndRow: rng.StartRow, EndCol: rng.EndCol}, rng, SheetFillSeries)
	}
	step := opts.Step
	if step == 0 {
		if opts.Type == SheetFillGrowth {
			step = 2
		} else {
			step = 1
		}
	}
	date1904 := s.isDate1904()
	isDateMode := opts.Type == SheetFillDays || opts.Type == SheetFillWeekdays || opts.Type == SheetFillMonths || opts.Type == SheetFillYears
	dateUnit := opts.DateUnit
	switch opts.Type {
	case SheetFillDays:
		dateUnit = SheetFillDateDay
	case SheetFillWeekdays:
		dateUnit = SheetFillDateWeekday
	case SheetFillMonths:
		dateUnit = SheetFillDateMonth
	case SheetFillYears:
		dateUnit = SheetFillDateYear
	}
	fillOneLine := func(baseR, baseC, length int, byRow bool) {
		if opts.Trend {
			var xs []float64
			var ys []float64
			var baseStyle *CellStyle
			isDateTrend := isDateMode
			for i := 0; i < length; i++ {
				tr, tc := baseR, baseC
				if byRow {
					tc += i
				} else {
					tr += i
				}
				c := s.Cell(tr, tc)
				if v, ok := xlsxRangeCellToFloat(c); ok && !math.IsNaN(v) && !math.IsInf(v, 0) {
					if len(xs) == 0 {
						baseStyle = c.Style
						if c.Type == CellDate || (c.Style != nil && xlsxIsDateFormat(c.Style.NumberFormatID, c.Style.NumberFormat)) {
							isDateTrend = true
						}
					}
					xs = append(xs, float64(i))
					ys = append(ys, v)
				}
			}
			m := len(xs)
			if m == 0 {
				return
			}
			isGrowth := opts.Type == SheetFillGrowth
			if isGrowth {
				for i, y := range ys {
					if y <= 0 {
						return
					}
					ys[i] = math.Log(y)
				}
			}
			var sumX, sumY float64
			for i := 0; i < m; i++ {
				sumX += xs[i]
				sumY += ys[i]
			}
			meanX := sumX / float64(m)
			meanY := sumY / float64(m)
			var sxx, sxy float64
			for i := 0; i < m; i++ {
				dx := xs[i] - meanX
				sxx += dx * dx
				sxy += dx * (ys[i] - meanY)
			}
			slope := 0.0
			if sxx > 0 {
				slope = sxy / sxx
			}
			intercept := meanY - slope*meanX
			for i := 0; i < length; i++ {
				v := intercept + slope*float64(i)
				if isGrowth {
					v = math.Exp(v)
				}
				if math.IsNaN(v) || math.IsInf(v, 0) {
					continue
				}
				tr, tc := baseR, baseC
				if byRow {
					tc += i
				} else {
					tr += i
				}
				st := s.Cell(tr, tc).Style
				if st != nil {
					st = st.Clone()
				} else {
					st = baseStyle.Clone()
				}
				raw := strconv.FormatFloat(v, 'g', 15, 64)
				txt := raw
				ct := CellNumber
				if isDateTrend && !isGrowth {
					ct = CellDate
					if st == nil {
						st = &CellStyle{NumberFormat: "yyyy-mm-dd"}
					} else if st.NumberFormat == "" && st.NumberFormatID == 0 {
						st.NumberFormat = "yyyy-mm-dd"
					}
					txt = xlsxFormatNumberFull(v, st.NumberFormatID, st.NumberFormat, date1904, nil).text
				} else if st != nil && (st.NumberFormat != "" || st.NumberFormatID > 0) {
					txt = xlsxFormatNumberFull(v, st.NumberFormatID, st.NumberFormat, date1904, nil).text
				}
				s.SetCell(tr, tc, Cell{Type: ct, Raw: raw, Text: txt, Style: st})
			}
			return
		}
		first := s.Cell(baseR, baseC)
		startVal, ok := xlsxRangeCellToFloat(first)
		if !ok {
			return
		}
		baseStyle := first.Style
		isDateCell := isDateMode || first.Type == CellDate || (baseStyle != nil && xlsxIsDateFormat(baseStyle.NumberFormatID, baseStyle.NumberFormat))
		if isDateCell && isDateMode {
			startTime := xlsxSerialToTime(startVal, date1904)
			stepRound := math.Round(step)
			if stepRound == 0 {
				stepRound = 1
			}
			for i := 1; i < length; i++ {
				totF := stepRound * float64(i)
				if math.IsNaN(totF) || math.IsInf(totF, 0) || totF > float64(math.MaxInt/2) || totF < float64(math.MinInt/2) {
					break
				}
				tNext := xlsxAdvanceDateByUnit(startTime, dateUnit, int(totF))
				ser := xlsxTimeToSerial(tNext, date1904)
				if opts.Stop != nil && ((stepRound > 0 && ser > *opts.Stop) || (stepRound < 0 && ser < *opts.Stop)) {
					break
				}
				raw := strconv.FormatFloat(ser, 'g', 15, 64)
				st := baseStyle.Clone()
				if st == nil {
					st = &CellStyle{NumberFormat: "yyyy-mm-dd"}
				} else if st.NumberFormat == "" && st.NumberFormatID == 0 {
					st.NumberFormat = "yyyy-mm-dd"
				}
				txt := xlsxFormatNumberFull(ser, st.NumberFormatID, st.NumberFormat, date1904, nil).text
				cell := Cell{Type: CellDate, Raw: raw, Text: txt, Style: st}
				if byRow {
					s.SetCell(baseR, baseC+i, cell)
				} else {
					s.SetCell(baseR+i, baseC, cell)
				}
			}
			return
		}
		cur := startVal
		for i := 1; i < length; i++ {
			if opts.Type == SheetFillGrowth {
				cur *= step
			} else {
				cur += step
			}
			if math.IsNaN(cur) || math.IsInf(cur, 0) {
				break
			}
			if opts.Stop != nil {
				if opts.Type == SheetFillGrowth {
					stopV := *opts.Stop
					if startVal < 0 {
						if (step >= 1 && cur < stopV) || (step > 0 && step < 1 && cur > stopV) || (step < 0 && ((math.Abs(step) >= 1 && math.Abs(cur) > math.Abs(stopV)) || (math.Abs(step) < 1 && math.Abs(cur) < math.Abs(stopV)))) {
							break
						}
					} else if (step >= 1 && cur > stopV) || (step > 0 && step < 1 && cur < stopV) || (step < 0 && ((math.Abs(step) >= 1 && math.Abs(cur) > math.Abs(stopV)) || (math.Abs(step) < 1 && math.Abs(cur) < math.Abs(stopV)))) {
						break
					}
				} else if (step > 0 && cur > *opts.Stop) || (step < 0 && cur < *opts.Stop) {
					break
				}
			}
			raw := strconv.FormatFloat(cur, 'g', 15, 64)
			txt := raw
			st := baseStyle.Clone()
			if st != nil && (st.NumberFormat != "" || st.NumberFormatID > 0) {
				txt = xlsxFormatNumberFull(cur, st.NumberFormatID, st.NumberFormat, date1904, nil).text
			}
			cell := Cell{Type: CellNumber, Raw: raw, Text: txt, Style: st}
			if byRow {
				s.SetCell(baseR, baseC+i, cell)
			} else {
				s.SetCell(baseR+i, baseC, cell)
			}
		}
	}
	if opts.ByRows {
		w := rng.EndCol - rng.StartCol + 1
		for r := rng.StartRow; r <= rng.EndRow; r++ {
			fillOneLine(r, rng.StartCol, w, true)
		}
	} else {
		h := rng.EndRow - rng.StartRow + 1
		for c := rng.StartCol; c <= rng.EndCol; c++ {
			fillOneLine(rng.StartRow, c, h, false)
		}
	}
	return nil
}

// RemoveDuplicates 对指定区域按多列相对索引组合去重、上移压缩保留行并清空尾部空出区域，返回移除的重复条数
// 入参: rng 目标区域, colIndices 相对rng.StartCol的0基列索引列表（空则使用全部列）, hasHeader 首行是否为表头
// 返回: int 实际移除的重复行数, error 接收者为nil或区域越界错误
func (s *Sheet) RemoveDuplicates(rng CellRange, colIndices []int, hasHeader bool) (int, error) {
	if s == nil {
		return 0, fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if rng.StartRow < 0 || rng.StartCol < 0 || rng.EndRow < rng.StartRow || rng.EndCol < rng.StartCol {
		return 0, fmt.Errorf("%w: remove duplicates range", ErrOutOfRange)
	}
	nCols := rng.EndCol - rng.StartCol + 1
	var keyCols []int
	if len(colIndices) == 0 {
		keyCols = make([]int, nCols)
		for i := 0; i < nCols; i++ {
			keyCols[i] = i
		}
	} else {
		for _, ci := range colIndices {
			if ci >= 0 && ci < nCols {
				keyCols = append(keyCols, ci)
			}
		}
		if len(keyCols) == 0 {
			return 0, fmt.Errorf("%w: colIndices", ErrOutOfRange)
		}
	}
	dataStart := rng.StartRow
	if hasHeader {
		dataStart++
	}
	if dataStart > rng.EndRow {
		return 0, nil
	}
	type keptRowRec struct {
		origRow int
		cells   []Cell
	}
	masters := xlsxCollectSharedFormulaMasters(s)
	seen := make(map[string]struct{})
	var keptRows []keptRowRec
	removed := 0
	for r := dataStart; r <= rng.EndRow; r++ {
		var kb strings.Builder
		for idx, relC := range keyCols {
			if idx > 0 {
				kb.WriteByte('\x00')
			}
			cell := s.Cell(r, rng.StartCol+relC)
			val := strings.TrimSpace(cell.Text)
			if val == "" {
				val = strings.TrimSpace(cell.Raw)
			}
			kb.WriteString(strings.ToLower(val))
		}
		key := kb.String()
		if _, dup := seen[key]; dup {
			removed++
			continue
		}
		seen[key] = struct{}{}
		rowCells := make([]Cell, nCols)
		for c := 0; c < nCols; c++ {
			cp := xlsxCloneCell(s.Cell(r, rng.StartCol+c))
			if resolved, wasShared := xlsxResolveSharedCellFormula(masters, r, rng.StartCol+c, cp); resolved != "" && wasShared {
				cp.ensureExtra().Formula = resolved
			}
			xlsxResetClonedFormulaMeta(&cp)
			rowCells[c] = cp
		}
		keptRows = append(keptRows, keptRowRec{origRow: r, cells: rowCells})
	}
	if removed == 0 {
		return 0, nil
	}
	rctx := xlsxBuildRefRewriteCtx(s.wb, s, 0, 0, false)
	for i, rec := range keptRows {
		tr := dataStart + i
		dr := tr - rec.origRow
		for c, cell := range rec.cells {
			if dr != 0 && cell.formula() != "" {
				cell.ensureExtra().Formula = xlsxShiftFormulaWithCtx(cell.formula(), dr, 0, rctx)
			}
			s.SetCell(tr, rng.StartCol+c, cell)
		}
	}
	for r := dataStart + len(keptRows); r <= rng.EndRow; r++ {
		for c := rng.StartCol; c <= rng.EndCol; c++ {
			_ = s.ClearCell(r, c)
		}
	}
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return removed, nil
}

// TextToColumns 将单列单元格文本按分隔符模式或固定宽度模式拆分为多列并按类型写入目标区域
// 入参: colRange 源单列零基区域, opts 分列选项配置
// 返回: error 接收者为nil或区域越界错误
func (s *Sheet) TextToColumns(colRange CellRange, opts SheetTextToColumnsOptions) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if colRange.StartRow < 0 || colRange.StartCol < 0 || colRange.EndRow < colRange.StartRow {
		return fmt.Errorf("%w: text to columns range", ErrOutOfRange)
	}
	dstSheet := s
	dstStartR := colRange.StartRow
	dstStartC := colRange.StartCol
	if opts.Destination != nil {
		if opts.Destination.StartRow < 0 || opts.Destination.StartCol < 0 {
			return fmt.Errorf("%w: text to columns destination", ErrOutOfRange)
		}
		if opts.Destination.sheet != nil {
			dstSheet = opts.Destination.sheet
		}
		dstStartR = opts.Destination.StartRow
		dstStartC = opts.Destination.StartCol
	}
	delims := opts.Delimiters
	if opts.Tab {
		delims += "\t"
	}
	if opts.Semicolon {
		delims += ";"
	}
	if opts.Comma {
		delims += ","
	}
	if opts.Space {
		delims += " "
	}
	qual := opts.TextQualifier
	if qual == 0 && len(opts.FixedWidths) == 0 {
		qual = '"'
	}
	nRows := colRange.EndRow - colRange.StartRow + 1
	lines := make([]string, nRows)
	for i := 0; i < nRows; i++ {
		cell := s.Cell(colRange.StartRow+i, colRange.StartCol)
		if cell.Text != "" {
			lines[i] = cell.Text
		} else {
			lines[i] = cell.Raw
		}
	}
	for i, line := range lines {
		var parts []string
		if len(opts.FixedWidths) > 0 {
			parts = xlsxSplitFixedWidthLine(line, opts.FixedWidths)
		} else {
			parts = xlsxSplitDelimitedLine(line, delims, opts.ConsecutiveDelimiter, qual)
		}
		if i > math.MaxInt-dstStartR {
			break
		}
		tr := dstStartR + i
		for j, p := range parts {
			if j > math.MaxInt-dstStartC {
				break
			}
			tc := dstStartC + j
			trimmed := strings.TrimSpace(p)
			if trimmed == "" {
				dstSheet.SetCellValue(tr, tc, "")
			} else if fv, err := strconv.ParseFloat(trimmed, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
				dstSheet.SetCellValue(tr, tc, fv)
			} else if strings.EqualFold(trimmed, "TRUE") {
				dstSheet.SetCellValue(tr, tc, true)
			} else if strings.EqualFold(trimmed, "FALSE") {
				dstSheet.SetCellValue(tr, tc, false)
			} else {
				dstSheet.SetCellValue(tr, tc, p)
			}
		}
	}
	return nil
}

// shiftLocalRange 执行局部单元格区域水平或垂直插入/删除移位并同步重定向全工作簿受影响的公式引用与工作表元数据
// 入参: rng 目标局部区域, shiftAxisRow true表示下/上移，false表示右/左移, delta 正值插入，负值删除
// 返回: error 接收者为nil、撕裂结构冲突或坐标越界错误
func (s *Sheet) shiftLocalRange(rng CellRange, shiftAxisRow bool, delta int) error {
	return s.shiftLocalRangeWithSkip(rng, shiftAxisRow, delta, -1)
}

// shiftLocalRangeWithSkip 执行局部单元格区域移位并同步维护合并格、批注、区域超链接、验证、条件格式、自动筛选、表格与公式引用
// 入参: rng 目标局部区域, shiftAxisRow true表示下/上移，false表示右/左移, delta 正值插入，负值删除, skipTableIdx 跳过自动缩放的结构化表格索引(-1表示处理全部表格)
// 返回: error 接收者为nil、撕裂结构冲突或坐标越界错误
func (s *Sheet) shiftLocalRangeWithSkip(rng CellRange, shiftAxisRow bool, delta, skipTableIdx int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if rng.StartRow < 0 || rng.StartCol < 0 || rng.EndRow < rng.StartRow || rng.EndCol < rng.StartCol {
		return fmt.Errorf("%w: shift range", ErrOutOfRange)
	}
	if delta == 0 {
		return nil
	}
	at := rng.StartCol
	if shiftAxisRow {
		at = rng.StartRow
	}
	delEnd := at - delta - 1
	shiftAxisKey := func(k int) (int, bool) {
		if delta > 0 {
			if k >= at {
				if k > math.MaxInt-delta {
					return 0, false
				}
				return k + delta, true
			}
			return k, true
		}
		if k >= at && k <= delEnd {
			return 0, false
		}
		if k > delEnd {
			return k + delta, true
		}
		return k, true
	}
	rangeRelToBand := func(m CellRange) int {
		if shiftAxisRow {
			if m.EndRow < rng.StartRow || m.EndCol < rng.StartCol || m.StartCol > rng.EndCol {
				return 0
			}
			if m.StartCol >= rng.StartCol && m.EndCol <= rng.EndCol {
				return 1
			}
			return 2
		}
		if m.EndCol < rng.StartCol || m.EndRow < rng.StartRow || m.StartRow > rng.EndRow {
			return 0
		}
		if m.StartRow >= rng.StartRow && m.EndRow <= rng.EndRow {
			return 1
		}
		return 2
	}
	var nextMerges []CellRange
	if len(s.Merges) > 0 {
		nextMerges = make([]CellRange, 0, len(s.Merges))
		for _, m := range s.Merges {
			rel := rangeRelToBand(m)
			if rel == 2 {
				return fmt.Errorf("%w: shift range splits merged cell %s", ErrInvalidReference, xlsxFormatRangeRef(m))
			}
			if rel == 0 {
				nextMerges = append(nextMerges, m)
				continue
			}
			if adj, ok := xlsxAdjustCellRange(m, shiftAxisRow, at, delta); ok && (adj.EndRow > adj.StartRow || adj.EndCol > adj.StartCol) {
				nextMerges = append(nextMerges, adj)
			}
		}
		for i := 0; i < len(nextMerges); i++ {
			for j := i + 1; j < len(nextMerges); j++ {
				if xlsxRangesOverlap(nextMerges[i], nextMerges[j]) {
					return fmt.Errorf("%w: shift range causes overlapping merged cells", ErrInvalidReference)
				}
			}
		}
	}
	for ti, tbl := range s.Tables {
		if ti == skipTableIdx {
			continue
		}
		if rangeRelToBand(tbl.Ref) == 2 {
			return fmt.Errorf("%w: shift range splits table %q", ErrInvalidReference, tbl.Name)
		}
	}
	if s.AutoFilter != nil && s.AutoFilter.Ref != "" {
		if afRng, ok := xlsxParseRangeRef(s.AutoFilter.Ref); ok && rangeRelToBand(afRng) == 2 {
			return fmt.Errorf("%w: shift range splits autoFilter %s", ErrInvalidReference, s.AutoFilter.Ref)
		}
	}
	origMaxR, origMaxC := xlsxSheetDataBounds(s)
	rewriteCtx := xlsxBuildRefRewriteCtx(s.wb, s, origMaxR, origMaxC, true)
	if shiftAxisRow {
		var rows []int
		for r, cols := range s.Rows {
			if r >= rng.StartRow && len(cols) > 0 {
				rows = append(rows, r)
			}
		}
		spanCols := rng.EndCol - rng.StartCol + 1
		if delta > 0 {
			sort.Sort(sort.Reverse(sort.IntSlice(rows)))
			for _, r := range rows {
				srcCols := s.Rows[r]
				validNR := r <= math.MaxInt-delta
				nr := 0
				var dstCols map[int]Cell
				if validNR {
					nr = r + delta
					dstCols = s.Rows[nr]
				}
				if len(srcCols) < spanCols {
					for c, cell := range srcCols {
						if c < rng.StartCol || c > rng.EndCol {
							continue
						}
						delete(srcCols, c)
						if validNR {
							if dstCols == nil {
								dstCols = make(map[int]Cell)
								s.Rows[nr] = dstCols
							}
							dstCols[c] = cell
						}
					}
				} else {
					for c := rng.StartCol; c <= rng.EndCol; c++ {
						cell, ok := srcCols[c]
						if !ok {
							continue
						}
						delete(srcCols, c)
						if validNR {
							if dstCols == nil {
								dstCols = make(map[int]Cell)
								s.Rows[nr] = dstCols
							}
							dstCols[c] = cell
						}
					}
				}
				if len(srcCols) == 0 {
					delete(s.Rows, r)
				}
			}
		} else {
			delCnt := -delta
			sort.Ints(rows)
			for _, r := range rows {
				srcCols := s.Rows[r]
				keep := r >= rng.StartRow+delCnt
				var dstCols map[int]Cell
				if keep {
					dstCols = s.Rows[r-delCnt]
				}
				if len(srcCols) < spanCols {
					for c, cell := range srcCols {
						if c < rng.StartCol || c > rng.EndCol {
							continue
						}
						delete(srcCols, c)
						if keep {
							if dstCols == nil {
								dstCols = make(map[int]Cell)
								s.Rows[r-delCnt] = dstCols
							}
							dstCols[c] = cell
						}
					}
				} else {
					for c := rng.StartCol; c <= rng.EndCol; c++ {
						cell, ok := srcCols[c]
						if !ok {
							continue
						}
						delete(srcCols, c)
						if keep {
							if dstCols == nil {
								dstCols = make(map[int]Cell)
								s.Rows[r-delCnt] = dstCols
							}
							dstCols[c] = cell
						}
					}
				}
				if len(srcCols) == 0 {
					delete(s.Rows, r)
				}
			}
		}
	} else {
		if delta > 0 {
			for r := rng.StartRow; r <= rng.EndRow; r++ {
				cols := s.Rows[r]
				if len(cols) == 0 {
					continue
				}
				var colKeys []int
				for c := range cols {
					if c >= rng.StartCol {
						colKeys = append(colKeys, c)
					}
				}
				sort.Sort(sort.Reverse(sort.IntSlice(colKeys)))
				for _, c := range colKeys {
					cell := cols[c]
					delete(cols, c)
					if c <= math.MaxInt-delta {
						cols[c+delta] = cell
					}
				}
			}
		} else {
			delCnt := -delta
			for r := rng.StartRow; r <= rng.EndRow; r++ {
				cols := s.Rows[r]
				if len(cols) == 0 {
					continue
				}
				var colKeys []int
				for c := range cols {
					if c >= rng.StartCol {
						colKeys = append(colKeys, c)
					}
				}
				sort.Ints(colKeys)
				for _, c := range colKeys {
					cell := cols[c]
					delete(cols, c)
					if c >= rng.StartCol+delCnt {
						cols[c-delCnt] = cell
					}
				}
			}
		}
	}
	if len(s.Merges) > 0 {
		s.Merges = nextMerges
	}
	if len(s.Comments) > 0 {
		kept := s.Comments[:0]
		for _, cm := range s.Comments {
			if shiftAxisRow {
				if cm.Col >= rng.StartCol && cm.Col <= rng.EndCol {
					nr, ok := shiftAxisKey(cm.Row)
					if !ok {
						continue
					}
					cm.Row = nr
					if cm.HasAnchor {
						xlsxAdjustAnchorForInsertDelete(true, at, delta, &cm.FromCol, &cm.FromRow, &cm.ToCol, &cm.ToRow, false, false)
					}
				}
			} else {
				if cm.Row >= rng.StartRow && cm.Row <= rng.EndRow {
					nc, ok := shiftAxisKey(cm.Col)
					if !ok {
						continue
					}
					cm.Col = nc
					if cm.HasAnchor {
						xlsxAdjustAnchorForInsertDelete(false, at, delta, &cm.FromCol, &cm.FromRow, &cm.ToCol, &cm.ToRow, false, false)
					}
				}
			}
			kept = append(kept, cm)
		}
		s.Comments = kept
	}
	sheetsToUpdate := []*Sheet{s}
	var sheetNames []string
	if s.wb != nil && len(s.wb.Sheets) > 0 {
		sheetsToUpdate = s.wb.Sheets
		sheetNames = make([]string, 0, len(s.wb.Sheets))
		for _, sh := range s.wb.Sheets {
			if sh != nil {
				sheetNames = append(sheetNames, sh.Name)
			} else {
				sheetNames = append(sheetNames, "")
			}
		}
	} else {
		sheetNames = []string{s.Name}
	}
	if len(s.rangeHyperlinks) > 0 {
		var nextHLs []xlsxSheetHyperlink
		for _, hl := range s.rangeHyperlinks {
			if hl.location != "" {
				hl.location = xlsxRewriteFormulaForRangeShiftWithSheetsCtx(hl.location, s.Name, s.Name, sheetNames, rng, shiftAxisRow, delta, rewriteCtx)
			}
			for _, nr := range xlsxAdjustLocalCellRange(hl.rng, rng, shiftAxisRow, delta) {
				cp := hl
				cp.rng = nr
				nextHLs = append(nextHLs, cp)
			}
		}
		s.rangeHyperlinks = nextHLs
	}
	if len(s.DataValidations) > 0 {
		kept := s.DataValidations[:0]
		for _, dv := range s.DataValidations {
			rngs := dv.Ranges
			if len(rngs) == 0 && dv.RangeRef != "" {
				rngs = xlsxParseSqRef(dv.RangeRef)
			}
			var nextRngs []CellRange
			for _, rg := range rngs {
				nextRngs = append(nextRngs, xlsxAdjustLocalCellRange(rg, rng, shiftAxisRow, delta)...)
			}
			nextRngs = xlsxDedupCellRanges(nextRngs)
			if len(nextRngs) == 0 {
				continue
			}
			dv.Ranges = nextRngs
			dv.RangeRef = xlsxFormatSqRef(nextRngs)
			if dv.Formula1 != "" {
				dv.Formula1 = xlsxRewriteFormulaForRangeShiftWithSheetsCtx(dv.Formula1, s.Name, s.Name, sheetNames, rng, shiftAxisRow, delta, rewriteCtx)
			}
			if dv.Formula2 != "" {
				dv.Formula2 = xlsxRewriteFormulaForRangeShiftWithSheetsCtx(dv.Formula2, s.Name, s.Name, sheetNames, rng, shiftAxisRow, delta, rewriteCtx)
			}
			kept = append(kept, dv)
		}
		s.DataValidations = kept
	}
	if len(s.ConditionalFormats) > 0 {
		kept := s.ConditionalFormats[:0]
		for _, cf := range s.ConditionalFormats {
			rngs := cf.Ranges
			if len(rngs) == 0 && cf.RangeRef != "" {
				rngs = xlsxParseSqRef(cf.RangeRef)
			}
			var nextRngs []CellRange
			for _, rg := range rngs {
				nextRngs = append(nextRngs, xlsxAdjustLocalCellRange(rg, rng, shiftAxisRow, delta)...)
			}
			nextRngs = xlsxDedupCellRanges(nextRngs)
			if len(nextRngs) == 0 {
				continue
			}
			cf.Ranges = nextRngs
			cf.RangeRef = xlsxFormatSqRef(nextRngs)
			for ri := range cf.Rules {
				for fi := range cf.Rules[ri].Formulas {
					cf.Rules[ri].Formulas[fi] = xlsxRewriteFormulaForRangeShiftWithSheetsCtx(cf.Rules[ri].Formulas[fi], s.Name, s.Name, sheetNames, rng, shiftAxisRow, delta, rewriteCtx)
				}
				for vi := range cf.Rules[ri].Values {
					if strings.EqualFold(cf.Rules[ri].Values[vi].Type, "formula") && cf.Rules[ri].Values[vi].Value != "" {
						cf.Rules[ri].Values[vi].Value = xlsxRewriteFormulaForRangeShiftWithSheetsCtx(cf.Rules[ri].Values[vi].Value, s.Name, s.Name, sheetNames, rng, shiftAxisRow, delta, rewriteCtx)
					}
				}
			}
			kept = append(kept, cf)
		}
		s.ConditionalFormats = kept
	}
	adjustSortStateLocal := func(ss *SheetSortState) *SheetSortState {
		if ss == nil {
			return nil
		}
		if ss.Ref != "" {
			nr, ok2 := xlsxAdjustRangeRefText(ss.Ref, shiftAxisRow, at, delta)
			if !ok2 {
				return nil
			}
			ss.Ref = nr
		}
		if len(ss.Conditions) > 0 {
			keptConds := ss.Conditions[:0]
			for _, cond := range ss.Conditions {
				if cond.Ref != "" {
					nr, ok2 := xlsxAdjustRangeRefText(cond.Ref, shiftAxisRow, at, delta)
					if !ok2 {
						continue
					}
					cond.Ref = nr
				}
				keptConds = append(keptConds, cond)
			}
			ss.Conditions = keptConds
		}
		return ss
	}
	adjustAutoFilterLocal := func(af *SheetAutoFilter) *SheetAutoFilter {
		if af == nil || af.Ref == "" {
			return af
		}
		oldM, okM := xlsxParseRangeRef(af.Ref)
		if !okM || rangeRelToBand(oldM) != 1 {
			return af
		}
		newM, valid := xlsxAdjustCellRange(oldM, shiftAxisRow, at, delta)
		if !valid {
			return nil
		}
		af.Ref = xlsxFormatRangeRef(newM)
		if !shiftAxisRow && len(af.FilterColumns) > 0 {
			keptFC := af.FilterColumns[:0]
			for _, fc := range af.FilterColumns {
				absCol := oldM.StartCol + fc.ColID
				if newAbs, okC := shiftAxisKey(absCol); okC && newAbs >= newM.StartCol && newAbs <= newM.EndCol {
					fc.ColID = newAbs - newM.StartCol
					keptFC = append(keptFC, fc)
				}
			}
			af.FilterColumns = keptFC
		}
		af.SortState = adjustSortStateLocal(af.SortState)
		return af
	}
	if s.AutoFilter != nil {
		s.AutoFilter = adjustAutoFilterLocal(s.AutoFilter)
	}
	if len(s.Tables) > 0 {
		keptTbls := s.Tables[:0]
		for ti, tbl := range s.Tables {
			if ti == skipTableIdx || rangeRelToBand(tbl.Ref) != 1 {
				keptTbls = append(keptTbls, tbl)
				continue
			}
			oldRef := tbl.Ref
			adj, ok := xlsxAdjustCellRange(tbl.Ref, shiftAxisRow, at, delta)
			if !ok {
				continue
			}
			if !shiftAxisRow {
				oldStart, oldEnd := oldRef.StartCol, oldRef.EndCol
				if delta > 0 && at > oldStart && at <= oldEnd {
					rel := at - oldStart
					if rel <= len(tbl.Columns) {
						insDef := make([]SheetTableColumn, delta)
						for ii := 0; ii < delta; ii++ {
							insDef[ii] = SheetTableColumn{Name: "Column" + strconv.Itoa(len(tbl.Columns)+ii+1)}
						}
						tbl.Columns = append(tbl.Columns[:rel], append(insDef, tbl.Columns[rel:]...)...)
					}
				} else if delta < 0 {
					var newCols []SheetTableColumn
					for c := oldStart; c <= oldEnd; c++ {
						if c >= at && c <= delEnd {
							continue
						}
						rel := c - oldStart
						if rel < len(tbl.Columns) {
							newCols = append(newCols, tbl.Columns[rel])
						}
					}
					if len(tbl.Columns) > 0 {
						tbl.Columns = newCols
					}
				}
			}
			tbl.Ref = adj
			tbl.AutoFilter = adjustAutoFilterLocal(tbl.AutoFilter)
			tbl.SortState = adjustSortStateLocal(tbl.SortState)
			tbl.origSnapshot = nil
			keptTbls = append(keptTbls, tbl)
		}
		s.Tables = keptTbls
	}
	for _, sh := range sheetsToUpdate {
		if sh == nil {
			continue
		}
		for r, cols := range sh.Rows {
			for c, cell := range cols {
				changed := false
				if f := cell.formula(); f != "" {
					nf := xlsxRewriteFormulaForRangeShiftWithSheetsCtx(f, sh.Name, s.Name, sheetNames, rng, shiftAxisRow, delta, rewriteCtx)
					if nf != f {
						cell.ensureExtra().Formula = nf
						changed = true
					}
				}
				if loc := cell.linkLocation(); loc != "" {
					nl := xlsxRewriteFormulaForRangeShiftWithSheetsCtx(loc, sh.Name, s.Name, sheetNames, rng, shiftAxisRow, delta, rewriteCtx)
					if nl != loc {
						cell.ensureExtra().LinkLocation = nl
						changed = true
					}
				}
				if changed {
					cols[c] = cell
					if s.wb != nil {
						s.wb.markCellDirty(sh, r, c, true)
					}
				}
			}
		}
	}
	xlsxRecomputeSheetMaxBounds(s)
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return nil
}

// InsertRangeShiftRight 插入指定局部单元格区域并将同行右侧单元格向右平移且同步重定向受影响公式
// 入参: rng 待插入局部零基区域
// 返回: error 接收者为nil或区域越界错误
func (s *Sheet) InsertRangeShiftRight(rng CellRange) error {
	return s.shiftLocalRange(rng, false, rng.EndCol-rng.StartCol+1)
}

// InsertRangeShiftDown 插入指定局部单元格区域并将同列下方单元格向下平移且同步重定向受影响公式
// 入参: rng 待插入局部零基区域
// 返回: error 接收者为nil或区域越界错误
func (s *Sheet) InsertRangeShiftDown(rng CellRange) error {
	return s.shiftLocalRange(rng, true, rng.EndRow-rng.StartRow+1)
}

// DeleteRangeShiftLeft 删除指定局部单元格区域并将同行右侧单元格向左平移填补且同步重定向受影响公式
// 入参: rng 待删除局部零基区域
// 返回: error 接收者为nil或区域越界错误
func (s *Sheet) DeleteRangeShiftLeft(rng CellRange) error {
	return s.shiftLocalRange(rng, false, -(rng.EndCol - rng.StartCol + 1))
}

// DeleteRangeShiftUp 删除指定局部单元格区域并将同列下方单元格向上平移填补且同步重定向受影响公式
// 入参: rng 待删除局部零基区域
// 返回: error 接收者为nil或区域越界错误
func (s *Sheet) DeleteRangeShiftUp(rng CellRange) error {
	return s.shiftLocalRange(rng, true, -(rng.EndRow - rng.StartRow + 1))
}

// Subtotal 对指定数据区域按分组列值变化自动插入分组小计行与总计行、写入SUBTOTAL公式并建立多级行大纲分组
// 入参: rng 包含表头的源数据区域, groupByCol 相对rng.StartCol的0基分组列索引, aggFunc SUBTOTAL聚合函数码, totalCols 相对rng.StartCol的0基汇总列索引列表, opts 分类汇总选项
// 返回: error 接收者为nil或参数越界错误
func (s *Sheet) Subtotal(rng CellRange, groupByCol int, aggFunc SheetSubtotalFunc, totalCols []int, opts SheetSubtotalOptions) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if rng.StartRow < 0 || rng.StartCol < 0 || rng.EndRow <= rng.StartRow || rng.EndCol < rng.StartCol {
		return fmt.Errorf("%w: subtotal range", ErrOutOfRange)
	}
	nCols := rng.EndCol - rng.StartCol + 1
	if groupByCol < 0 || groupByCol >= nCols {
		return fmt.Errorf("%w: groupByCol %d", ErrOutOfRange, groupByCol)
	}
	if aggFunc <= 0 {
		aggFunc = SheetSubtotalSum
	}
	summaryBelow := opts.SummaryBelowData == nil || *opts.SummaryBelowData
	if opts.Replace {
		origEndR := rng.EndRow
		if len(s.RowBreaks) > 0 {
			keptBrk := s.RowBreaks[:0]
			for _, b := range s.RowBreaks {
				if b.Manual && b.hasMax && b.Min == rng.StartCol && b.Max == rng.EndCol && b.ID > rng.StartRow && b.ID <= origEndR+1 {
					continue
				}
				keptBrk = append(keptBrk, b)
			}
			s.RowBreaks = keptBrk
		}
		for r := origEndR; r > rng.StartRow; r-- {
			isSubRow := false
			for c := rng.StartCol; c <= rng.EndCol; c++ {
				f := strings.ToUpper(strings.TrimSpace(s.Cell(r, c).formula()))
				if strings.HasPrefix(f, "SUBTOTAL(") || strings.HasPrefix(f, "=SUBTOTAL(") {
					isSubRow = true
					break
				}
			}
			if isSubRow {
				_ = s.DeleteRows(r, 1)
				rng.EndRow--
			}
		}
		for r := rng.StartRow; r <= rng.EndRow; r++ {
			delete(s.RowOutlineLevels, r)
			delete(s.CollapsedRows, r)
			delete(s.HiddenRows, r)
		}
	}
	if rng.EndRow <= rng.StartRow {
		return nil
	}
	type subGroup struct {
		label    string
		startRow int
		endRow   int
	}
	var groups []subGroup
	grpColAbs := rng.StartCol + groupByCol
	dataStart := rng.StartRow + 1
	curLbl := ""
	curStart := dataStart
	for r := dataStart; r <= rng.EndRow; r++ {
		cell := s.Cell(r, grpColAbs)
		lbl := strings.TrimSpace(cell.Text)
		if lbl == "" {
			lbl = strings.TrimSpace(cell.Raw)
		}
		if r == dataStart {
			curLbl = lbl
			curStart = r
			continue
		}
		if !strings.EqualFold(lbl, curLbl) {
			groups = append(groups, subGroup{label: curLbl, startRow: curStart, endRow: r - 1})
			curLbl = lbl
			curStart = r
		}
	}
	groups = append(groups, subGroup{label: curLbl, startRow: curStart, endRow: rng.EndRow})
	suffix := xlsxSubtotalFuncLabel(aggFunc)
	fnNum := int(aggFunc)
	if s.RowOutlineLevels == nil {
		s.RowOutlineLevels = make(map[int]int)
	}
	if summaryBelow {
		below := true
		s.OutlineSummaryBelow = &below
		inserted := 0
		for gi, g := range groups {
			gs := g.startRow + inserted
			ge := g.endRow + inserted
			insAt := ge + 1
			if err := s.InsertRows(insAt, 1); err != nil {
				return err
			}
			s.SetCellValue(insAt, grpColAbs, strings.TrimSpace(g.label+" "+suffix))
			_ = s.UpdateCellStyle(insAt, grpColAbs, &CellStyle{Bold: true})
			for _, tcRel := range totalCols {
				if tcRel < 0 || tcRel >= nCols {
					continue
				}
				tcAbs := rng.StartCol + tcRel
				colL := xlsxColIndexToName(tcAbs)
				formula := fmt.Sprintf("SUBTOTAL(%d,%s%d:%s%d)", fnNum, colL, gs+1, colL, ge+1)
				s.SetCellFormula(insAt, tcAbs, formula)
				_ = s.UpdateCellStyle(insAt, tcAbs, &CellStyle{Bold: true})
			}
			for r := gs; r <= ge; r++ {
				s.RowOutlineLevels[r] = 2
			}
			s.RowOutlineLevels[insAt] = 1
			if opts.PageBreaks && gi < len(groups)-1 {
				s.RowBreaks = append(s.RowBreaks, SheetPageBreak{ID: insAt + 1, Min: rng.StartCol, Max: rng.EndCol, Manual: true, hasMax: true})
			}
			inserted++
		}
		grandRow := rng.EndRow + inserted + 1
		if err := s.InsertRows(grandRow, 1); err != nil {
			return err
		}
		s.SetCellValue(grandRow, grpColAbs, "Grand "+suffix)
		_ = s.UpdateCellStyle(grandRow, grpColAbs, &CellStyle{Bold: true})
		for _, tcRel := range totalCols {
			if tcRel < 0 || tcRel >= nCols {
				continue
			}
			tcAbs := rng.StartCol + tcRel
			colL := xlsxColIndexToName(tcAbs)
			formula := fmt.Sprintf("SUBTOTAL(%d,%s%d:%s%d)", fnNum, colL, dataStart+1, colL, grandRow)
			s.SetCellFormula(grandRow, tcAbs, formula)
			_ = s.UpdateCellStyle(grandRow, tcAbs, &CellStyle{Bold: true})
		}
		delete(s.RowOutlineLevels, grandRow)
	} else {
		below := false
		s.OutlineSummaryBelow = &below
		grandRow := dataStart
		if err := s.InsertRows(grandRow, 1); err != nil {
			return err
		}
		inserted := 1
		for gi, g := range groups {
			insAt := g.startRow + inserted
			if err := s.InsertRows(insAt, 1); err != nil {
				return err
			}
			inserted++
			gs := g.startRow + inserted
			ge := g.endRow + inserted
			s.SetCellValue(insAt, grpColAbs, strings.TrimSpace(g.label+" "+suffix))
			_ = s.UpdateCellStyle(insAt, grpColAbs, &CellStyle{Bold: true})
			for _, tcRel := range totalCols {
				if tcRel < 0 || tcRel >= nCols {
					continue
				}
				tcAbs := rng.StartCol + tcRel
				colL := xlsxColIndexToName(tcAbs)
				formula := fmt.Sprintf("SUBTOTAL(%d,%s%d:%s%d)", fnNum, colL, gs+1, colL, ge+1)
				s.SetCellFormula(insAt, tcAbs, formula)
				_ = s.UpdateCellStyle(insAt, tcAbs, &CellStyle{Bold: true})
			}
			s.RowOutlineLevels[insAt] = 1
			for r := gs; r <= ge; r++ {
				s.RowOutlineLevels[r] = 2
			}
			if opts.PageBreaks && gi > 0 {
				s.RowBreaks = append(s.RowBreaks, SheetPageBreak{ID: insAt, Min: rng.StartCol, Max: rng.EndCol, Manual: true, hasMax: true})
			}
		}
		lastDataRow := rng.EndRow + inserted
		s.SetCellValue(grandRow, grpColAbs, "Grand "+suffix)
		_ = s.UpdateCellStyle(grandRow, grpColAbs, &CellStyle{Bold: true})
		for _, tcRel := range totalCols {
			if tcRel < 0 || tcRel >= nCols {
				continue
			}
			tcAbs := rng.StartCol + tcRel
			colL := xlsxColIndexToName(tcAbs)
			formula := fmt.Sprintf("SUBTOTAL(%d,%s%d:%s%d)", fnNum, colL, grandRow+2, colL, lastDataRow+1)
			s.SetCellFormula(grandRow, tcAbs, formula)
			_ = s.UpdateCellStyle(grandRow, tcAbs, &CellStyle{Bold: true})
		}
		delete(s.RowOutlineLevels, grandRow)
	}
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return nil
}

// ShowAllData 清除当前工作表与结构化表格的全部活动筛选条件并恢复所有因筛选隐藏的行
// 返回: error 接收者为nil错误
func (s *Sheet) ShowAllData() error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if s.AutoFilter != nil {
		s.AutoFilter.FilterColumns = nil
	}
	for i := range s.Tables {
		if s.Tables[i].AutoFilter != nil {
			s.Tables[i].AutoFilter.FilterColumns = nil
		}
	}
	for r := range s.filterHiddenRows {
		delete(s.HiddenRows, r)
	}
	s.filterHiddenRows = nil
	for i := range s.Slicers {
		for j := range s.Slicers[i].Items {
			s.Slicers[i].Items[j].Selected = true
			s.Slicers[i].Items[j].NoData = false
		}
		s.syncSlicerToPivots(&s.Slicers[i])
	}
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// AdvancedFilter 按Excel高级筛选规则执行多条件AND/OR过滤，支持原地隐藏不匹配行或复制到目标区域并可选去重
// 入参: dataRange 含表头的源数据区域, criteriaRange 含字段名表头的条件区域（同行多列AND，多行OR）, copyTo 可选输出目标起始区域（nil表示原地筛选）, uniqueOnly 是否仅保留唯一记录
// 返回: error 接收者为nil或区域越界错误
func (s *Sheet) AdvancedFilter(dataRange, criteriaRange CellRange, copyTo *CellRange, uniqueOnly bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if dataRange.StartRow < 0 || dataRange.StartCol < 0 || dataRange.EndRow < dataRange.StartRow || dataRange.EndCol < dataRange.StartCol {
		return fmt.Errorf("%w: dataRange", ErrOutOfRange)
	}
	nDataCols := dataRange.EndCol - dataRange.StartCol + 1
	headerToCol := make(map[string]int, nDataCols)
	headers := make([]string, nDataCols)
	for ci := 0; ci < nDataCols; ci++ {
		hc := s.Cell(dataRange.StartRow, dataRange.StartCol+ci)
		h := strings.TrimSpace(hc.Text)
		if h == "" {
			h = strings.TrimSpace(hc.Raw)
		}
		headers[ci] = h
		if h != "" {
			headerToCol[strings.ToLower(h)] = dataRange.StartCol + ci
		}
	}
	critSheet := s
	if criteriaRange.sheet != nil {
		critSheet = criteriaRange.sheet
	}
	type critTerm struct {
		dataCol int
		expr    string
	}
	var orRows [][]critTerm
	if criteriaRange.EndRow > criteriaRange.StartRow && criteriaRange.EndCol >= criteriaRange.StartCol {
		critCols := criteriaRange.EndCol - criteriaRange.StartCol + 1
		critHeaders := make([]int, critCols)
		for ci := 0; ci < critCols; ci++ {
			hc := critSheet.Cell(criteriaRange.StartRow, criteriaRange.StartCol+ci)
			h := strings.TrimSpace(hc.Text)
			if h == "" {
				h = strings.TrimSpace(hc.Raw)
			}
			if dc, ok := headerToCol[strings.ToLower(h)]; ok {
				critHeaders[ci] = dc
			} else {
				critHeaders[ci] = -1
			}
		}
		for r := criteriaRange.StartRow + 1; r <= criteriaRange.EndRow; r++ {
			var andTerms []critTerm
			for ci := 0; ci < critCols; ci++ {
				if critHeaders[ci] < 0 {
					continue
				}
				cc := critSheet.Cell(r, criteriaRange.StartCol+ci)
				expr := strings.TrimSpace(cc.Text)
				if expr == "" {
					expr = strings.TrimSpace(cc.Raw)
				}
				if expr != "" {
					andTerms = append(andTerms, critTerm{dataCol: critHeaders[ci], expr: expr})
				}
			}
			if len(andTerms) > 0 {
				orRows = append(orRows, andTerms)
			}
		}
	}
	matchesCriteria := func(r int) bool {
		if len(orRows) == 0 {
			return true
		}
		for _, andTerms := range orRows {
			allOK := true
			for _, term := range andTerms {
				if !xlsxMatchAdvancedCriterion(s.Cell(r, term.dataCol), term.expr) {
					allOK = false
					break
				}
			}
			if allOK {
				return true
			}
		}
		return false
	}
	var outColSrc []int
	dstSheet := s
	dstStartR, dstStartC := 0, 0
	if copyTo != nil {
		if copyTo.StartRow < 0 || copyTo.StartCol < 0 {
			return fmt.Errorf("%w: copyTo", ErrOutOfRange)
		}
		if copyTo.sheet != nil {
			dstSheet = copyTo.sheet
		}
		dstStartR = copyTo.StartRow
		dstStartC = copyTo.StartCol
		if copyTo.EndCol >= copyTo.StartCol {
			allMatched := true
			var mapped []int
			for c := copyTo.StartCol; c <= copyTo.EndCol; c++ {
				hc := dstSheet.Cell(copyTo.StartRow, c)
				h := strings.TrimSpace(hc.Text)
				if h == "" {
					h = strings.TrimSpace(hc.Raw)
				}
				if h == "" {
					allMatched = false
					break
				}
				dc, ok := headerToCol[strings.ToLower(h)]
				if !ok {
					allMatched = false
					break
				}
				mapped = append(mapped, dc)
			}
			if allMatched && len(mapped) > 0 {
				outColSrc = mapped
			}
		}
		needWriteHeader := false
		if len(outColSrc) == 0 {
			outColSrc = make([]int, nDataCols)
			for i := 0; i < nDataCols; i++ {
				outColSrc[i] = dataRange.StartCol + i
			}
			needWriteHeader = true
		}
		if len(outColSrc) > 0 && len(outColSrc)-1 > math.MaxInt-dstStartC {
			return fmt.Errorf("%w: copyTo col overflow", ErrOutOfRange)
		}
		masters := xlsxCollectSharedFormulaMasters(s)
		filterCtx := xlsxBuildRefRewriteCtx(s.wb, s, 0, 0, false)
		cloneFilterCell := func(srcR, srcC, dstR, dstC int) Cell {
			cp := xlsxCloneCell(s.Cell(srcR, srcC))
			if resolved, wasShared := xlsxResolveSharedCellFormula(masters, srcR, srcC, cp); resolved != "" && wasShared {
				cp.ensureExtra().Formula = resolved
			}
			xlsxResetClonedFormulaMeta(&cp)
			if f := cp.formula(); f != "" {
				if dstSheet == s {
					cp.ensureExtra().Formula = xlsxShiftFormulaWithCtx(f, dstR-srcR, dstC-srcC, filterCtx)
				} else if cp.Extra != nil {
					cp.Extra.Formula = ""
				}
			}
			return cp
		}
		var matchedRows []int
		seenLocal := make(map[string]struct{})
		for r := dataRange.StartRow + 1; r <= dataRange.EndRow; r++ {
			if !matchesCriteria(r) {
				continue
			}
			if uniqueOnly {
				var kb strings.Builder
				for i, c := range outColSrc {
					if i > 0 {
						kb.WriteByte('\x00')
					}
					cell := s.Cell(r, c)
					t := strings.TrimSpace(cell.Text)
					if t == "" {
						t = strings.TrimSpace(cell.Raw)
					}
					kb.WriteString(strings.ToLower(t))
				}
				sig := kb.String()
				if _, dup := seenLocal[sig]; dup {
					continue
				}
				seenLocal[sig] = struct{}{}
			}
			matchedRows = append(matchedRows, r)
		}
		if len(matchedRows) > math.MaxInt-dstStartR {
			return fmt.Errorf("%w: copyTo row overflow", ErrOutOfRange)
		}
		if needWriteHeader {
			for i, sc := range outColSrc {
				dstSheet.SetCell(dstStartR, dstStartC+i, cloneFilterCell(dataRange.StartRow, sc, dstStartR, dstStartC+i))
			}
		}
		for idx, r := range matchedRows {
			outR := dstStartR + 1 + idx
			for j, sc := range outColSrc {
				dstSheet.SetCell(outR, dstStartC+j, cloneFilterCell(r, sc, outR, dstStartC+j))
			}
		}
		if dstSheet.wb != nil {
			dstSheet.wb.dirtyData = true
		}
		return nil
	}
	seenUnique := make(map[string]struct{})
	rowSignature := func(r int, cols []int) string {
		var kb strings.Builder
		for i, c := range cols {
			if i > 0 {
				kb.WriteByte('\x00')
			}
			cell := s.Cell(r, c)
			t := strings.TrimSpace(cell.Text)
			if t == "" {
				t = strings.TrimSpace(cell.Raw)
			}
			kb.WriteString(strings.ToLower(t))
		}
		return kb.String()
	}
	allCols := make([]int, nDataCols)
	for i := 0; i < nDataCols; i++ {
		allCols[i] = dataRange.StartCol + i
	}
	if s.HiddenRows == nil {
		s.HiddenRows = make(map[int]bool)
	}
	if s.filterHiddenRows == nil {
		s.filterHiddenRows = make(map[int]bool)
	}
	for r := dataRange.StartRow + 1; r <= dataRange.EndRow; r++ {
		keep := matchesCriteria(r)
		if keep && uniqueOnly {
			sig := rowSignature(r, allCols)
			if _, dup := seenUnique[sig]; dup {
				keep = false
			} else {
				seenUnique[sig] = struct{}{}
			}
		}
		if keep {
			if s.filterHiddenRows[r] {
				delete(s.HiddenRows, r)
				delete(s.filterHiddenRows, r)
			}
		} else {
			s.HiddenRows[r] = true
			s.filterHiddenRows[r] = true
		}
	}
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// ShowOutlineLevels 按Excel大纲按钮级别（1基）批量展开或折叠工作表行/列大纲分组（<=0表示该轴不改动）
// 入参: rowLevel 目标行大纲按钮级别（1仅显示OutlineLevel为0的顶层汇总并隐藏>=1的明细，n显示OutlineLevel<n的行并隐藏>=n的行，<=0忽略行大纲）, colLevel 目标列大纲按钮级别（语义同rowLevel，<=0忽略列大纲）
// 返回: error 接收者为nil错误
func (s *Sheet) ShowOutlineLevels(rowLevel, colLevel int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if rowLevel > 0 {
		if s.HiddenRows == nil {
			s.HiddenRows = make(map[int]bool)
		}
		if s.CollapsedRows == nil {
			s.CollapsedRows = make(map[int]bool)
		}
		summaryBelow := s.OutlineSummaryBelow == nil || *s.OutlineSummaryBelow
		for r, lv := range s.RowOutlineLevels {
			if lv >= rowLevel {
				s.HiddenRows[r] = true
			} else {
				delete(s.HiddenRows, r)
			}
		}
		for r := range s.CollapsedRows {
			delete(s.CollapsedRows, r)
		}
		for r, lv := range s.RowOutlineLevels {
			if lv >= rowLevel {
				sumR := r + 1
				if !summaryBelow {
					sumR = r - 1
				}
				if sumR >= 0 && s.RowOutlineLevels[sumR] < lv {
					s.CollapsedRows[sumR] = true
				}
			}
		}
	}
	if colLevel > 0 {
		if s.HiddenCols == nil {
			s.HiddenCols = make(map[int]bool)
		}
		if s.CollapsedCols == nil {
			s.CollapsedCols = make(map[int]bool)
		}
		summaryRight := s.OutlineSummaryRight == nil || *s.OutlineSummaryRight
		for c, lv := range s.ColOutlineLevels {
			if lv >= colLevel {
				s.HiddenCols[c] = true
			} else {
				delete(s.HiddenCols, c)
			}
		}
		for c := range s.CollapsedCols {
			delete(s.CollapsedCols, c)
		}
		for c, lv := range s.ColOutlineLevels {
			if lv >= colLevel {
				sumC := c + 1
				if !summaryRight {
					sumC = c - 1
				}
				if sumC >= 0 && s.ColOutlineLevels[sumC] < lv {
					s.CollapsedCols[sumC] = true
				}
			}
		}
	}
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// ConvertTableToRange 将指定结构化表格（ListObject）转换为普通单元格区域，固化保留表样式并将全工作簿结构化引用改写为A1引用
// 入参: tableName 结构化表格名称或显示名称（大小写不敏感）
// 返回: error 接收者为nil或表格未找到错误
func (s *Sheet) ConvertTableToRange(tableName string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	want := strings.TrimSpace(tableName)
	tblIdx := -1
	for i, tbl := range s.Tables {
		if strings.EqualFold(tbl.Name, want) || strings.EqualFold(tbl.DisplayName, want) {
			tblIdx = i
			break
		}
	}
	if tblIdx < 0 {
		return fmt.Errorf("%w: table %q", ErrNotFound, tableName)
	}
	tbl := s.Tables[tblIdx]
	var th *themeData
	if s.wb != nil && s.wb.Theme != nil {
		th = themeDataFromPublic(s.wb.Theme)
	}
	if th == nil {
		th = builtinDefaultTheme
	}
	for r := tbl.Ref.StartRow; r <= tbl.Ref.EndRow; r++ {
		for c := tbl.Ref.StartCol; c <= tbl.Ref.EndCol; c++ {
			ov := xlsxResolveTableOverlay(s, r, c, th, nil)
			if ov == nil {
				continue
			}
			cell := s.Cell(r, c)
			var st *CellStyle
			if cell.Style != nil {
				st = cell.Style.Clone()
			} else {
				st = &CellStyle{}
			}
			if ov.hasFill && st.FillColor == nil && st.GradientFill == nil {
				fc := ov.fillColor
				st.FillColor = &fc
				if ov.fillPattern != "" {
					st.FillPattern = ov.fillPattern
				} else {
					st.FillPattern = "solid"
				}
			}
			if ov.hasText && st.FontColor == nil {
				tc := ov.textColor
				st.FontColor = &tc
			}
			if ov.hasBold && ov.bold {
				st.Bold = true
			}
			if ov.hasItalic && ov.italic {
				st.Italic = true
			}
			for bi := 0; bi < 4; bi++ {
				if ov.borders[bi] != nil && st.Borders[bi] == nil {
					st.Borders[bi] = xlsxCloneBorder(ov.borders[bi])
				}
			}
			s.SetCellStyle(r, c, st)
		}
	}
	xlsxRewriteWorkbookFormulasWithFn(s, tbl.Ref.StartRow, func(formula string, sameSheet bool, curRow int, forceSheetPrefix bool) string {
		useSame := sameSheet && !forceSheetPrefix
		return xlsxRewriteTableStructuredFormula(formula, useSame, tbl, s.Name, curRow)
	})
	s.Tables = append(s.Tables[:tblIdx], s.Tables[tblIdx+1:]...)
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return nil
}

// AddTableColumn 在指定结构化表格的相对列位置插入新列、写入表头与可选计算列公式并同步扩展表区域与自动筛选
// 入参: tableName 结构化表格名称, colIdx 相对表左边界的0基插入位置（<0或>=列数时追加到末尾）, header 新列标题, formula 可选计算列公式
// 返回: error 接收者为nil、表未找到或越界错误
func (s *Sheet) AddTableColumn(tableName string, colIdx int, header, formula string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	want := strings.TrimSpace(tableName)
	tblIdx := -1
	for i, tbl := range s.Tables {
		if strings.EqualFold(tbl.Name, want) || strings.EqualFold(tbl.DisplayName, want) {
			tblIdx = i
			break
		}
	}
	if tblIdx < 0 {
		return fmt.Errorf("%w: table %q", ErrNotFound, tableName)
	}
	tbl := &s.Tables[tblIdx]
	nCols := tbl.Ref.EndCol - tbl.Ref.StartCol + 1
	if tbl.Ref.EndCol >= math.MaxInt {
		return fmt.Errorf("%w: table column overflow", ErrOutOfRange)
	}
	if colIdx < 0 || colIdx > nCols {
		colIdx = nCols
	}
	absCol := tbl.Ref.StartCol + colIdx
	needShift := colIdx < nCols
	if !needShift {
		appendRng := CellRange{StartRow: tbl.Ref.StartRow, StartCol: absCol, EndRow: tbl.Ref.EndRow, EndCol: absCol}
		for r := tbl.Ref.StartRow; r <= tbl.Ref.EndRow; r++ {
			if !xlsxRangeIsCellEmpty(s.Cell(r, absCol)) {
				needShift = true
				break
			}
		}
		if !needShift {
			for _, m := range s.Merges {
				if xlsxRangesOverlap(m, appendRng) {
					needShift = true
					break
				}
			}
		}
		if !needShift {
			for ti, ot := range s.Tables {
				if ti != tblIdx && xlsxRangesOverlap(ot.Ref, appendRng) {
					needShift = true
					break
				}
			}
		}
	}
	if needShift {
		if err := s.shiftLocalRangeWithSkip(CellRange{StartRow: tbl.Ref.StartRow, StartCol: absCol, EndRow: tbl.Ref.EndRow, EndCol: absCol}, false, 1, tblIdx); err != nil {
			return err
		}
		tbl = &s.Tables[tblIdx]
	}
	tbl.Ref.EndCol++
	maxID := 0
	for _, cd := range tbl.Columns {
		if cd.ID > maxID {
			maxID = cd.ID
		}
	}
	if len(tbl.Columns) < nCols {
		oldDefs := tbl.Columns
		tbl.Columns = make([]SheetTableColumn, nCols)
		copy(tbl.Columns, oldDefs)
	}
	for i := 0; i < nCols; i++ {
		if tbl.Columns[i].ID <= 0 {
			maxID++
			tbl.Columns[i].ID = maxID
		}
		if strings.TrimSpace(tbl.Columns[i].Name) == "" {
			tbl.Columns[i].Name = fmt.Sprintf("Column%d", i+1)
		}
	}
	existingCols := make(map[string]bool, len(tbl.Columns))
	for _, cd := range tbl.Columns {
		if k := strings.ToLower(strings.TrimSpace(cd.Name)); k != "" {
			existingCols[k] = true
		}
	}
	baseHeader := strings.TrimSpace(header)
	if baseHeader == "" {
		baseHeader = fmt.Sprintf("Column%d", nCols+1)
	}
	header = baseHeader
	if existingCols[strings.ToLower(header)] {
		for seq := 2; ; seq++ {
			cand := baseHeader + strconv.Itoa(seq)
			if !existingCols[strings.ToLower(cand)] {
				header = cand
				break
			}
		}
	}
	maxID++
	newColDef := SheetTableColumn{
		ID:                      maxID,
		Name:                    header,
		CalculatedColumnFormula: strings.TrimPrefix(strings.TrimSpace(formula), "="),
	}
	tbl.Columns = append(tbl.Columns[:colIdx], append([]SheetTableColumn{newColDef}, tbl.Columns[colIdx:]...)...)
	if tbl.HeaderRowCount > 0 {
		s.SetCellValue(tbl.Ref.StartRow, absCol, header)
	}
	dataStart := tbl.Ref.StartRow + max(0, tbl.HeaderRowCount)
	dataEnd := tbl.Ref.EndRow
	if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
		dataEnd -= tbl.TotalsRowCount
	}
	if strings.TrimSpace(formula) != "" {
		cleanF := strings.TrimPrefix(strings.TrimSpace(formula), "=")
		tblCtx := xlsxBuildRefRewriteCtx(s.wb, s, 0, 0, false)
		for r := dataStart; r <= dataEnd; r++ {
			rf := cleanF
			if r > dataStart {
				rf = xlsxShiftFormulaWithCtx(cleanF, r-dataStart, 0, tblCtx)
			}
			s.SetCellFormula(r, absCol, rf)
		}
	}
	adjustTableSortStateAdd := func(ss *SheetSortState) *SheetSortState {
		if ss == nil {
			return nil
		}
		if ss.Ref != "" {
			if sr, ok := xlsxParseRangeRef(ss.Ref); ok {
				sr.EndCol++
				ss.Ref = xlsxFormatRangeRef(sr)
			}
		}
		if colIdx < nCols {
			for ci := range ss.Conditions {
				if ss.Conditions[ci].Ref != "" {
					if nr, ok := xlsxAdjustRangeRefText(ss.Conditions[ci].Ref, false, absCol, 1); ok {
						ss.Conditions[ci].Ref = nr
					}
				}
			}
		}
		return ss
	}
	if tbl.AutoFilter != nil {
		tbl.AutoFilter.Ref = xlsxFormatRangeRef(CellRange{StartRow: tbl.Ref.StartRow, StartCol: tbl.Ref.StartCol, EndRow: dataEnd, EndCol: tbl.Ref.EndCol})
		if colIdx < nCols {
			for i := range tbl.AutoFilter.FilterColumns {
				if tbl.AutoFilter.FilterColumns[i].ColID >= colIdx {
					tbl.AutoFilter.FilterColumns[i].ColID++
				}
			}
		}
		tbl.AutoFilter.SortState = adjustTableSortStateAdd(tbl.AutoFilter.SortState)
	}
	tbl.SortState = adjustTableSortStateAdd(tbl.SortState)
	tbl.origSnapshot = nil
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return nil
}

// DeleteTableColumn 删除指定结构化表格的相对第colIdx列、左移后续表列数据并同步收缩表区域、自动筛选、排序状态与引用该列的结构化公式
// 入参: tableName 结构化表格名称, colIdx 相对表左边界的0基列索引
// 返回: error 接收者为nil、表未找到或列索引越界错误
func (s *Sheet) DeleteTableColumn(tableName string, colIdx int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	want := strings.TrimSpace(tableName)
	tblIdx := -1
	for i, tbl := range s.Tables {
		if strings.EqualFold(tbl.Name, want) || strings.EqualFold(tbl.DisplayName, want) {
			tblIdx = i
			break
		}
	}
	if tblIdx < 0 {
		return fmt.Errorf("%w: table %q", ErrNotFound, tableName)
	}
	tblSnap := s.Tables[tblIdx]
	tblSnap.Columns = append([]SheetTableColumn(nil), tblSnap.Columns...)
	nCols := tblSnap.Ref.EndCol - tblSnap.Ref.StartCol + 1
	if colIdx < 0 || colIdx >= nCols || nCols <= 1 {
		return fmt.Errorf("%w: table column index %d", ErrOutOfRange, colIdx)
	}
	delColName := ""
	if colIdx < len(tblSnap.Columns) {
		delColName = tblSnap.Columns[colIdx].Name
	}
	absCol := tblSnap.Ref.StartCol + colIdx
	if err := s.shiftLocalRangeWithSkip(CellRange{StartRow: tblSnap.Ref.StartRow, StartCol: absCol, EndRow: tblSnap.Ref.EndRow, EndCol: absCol}, false, -1, tblIdx); err != nil {
		return err
	}
	tbl := &s.Tables[tblIdx]
	tbl.Ref.EndCol--
	if colIdx < len(tbl.Columns) {
		tbl.Columns = append(tbl.Columns[:colIdx], tbl.Columns[colIdx+1:]...)
	}
	if delColName != "" {
		for ci := range tbl.Columns {
			if tbl.Columns[ci].CalculatedColumnFormula != "" {
				tbl.Columns[ci].CalculatedColumnFormula = xlsxRewriteFormulaForDeletedTableColumn(tbl.Columns[ci].CalculatedColumnFormula, true, tblSnap, tblSnap.Ref.StartRow+max(0, tblSnap.HeaderRowCount), colIdx, delColName)
			}
			if tbl.Columns[ci].TotalsRowFormula != "" {
				tbl.Columns[ci].TotalsRowFormula = xlsxRewriteFormulaForDeletedTableColumn(tbl.Columns[ci].TotalsRowFormula, true, tblSnap, tblSnap.Ref.EndRow, colIdx, delColName)
			}
		}
		xlsxRewriteWorkbookFormulasWithFn(s, tblSnap.Ref.StartRow, func(formula string, sameSheet bool, curRow int, _ bool) string {
			return xlsxRewriteFormulaForDeletedTableColumn(formula, sameSheet, tblSnap, curRow, colIdx, delColName)
		})
	}
	adjustTableSortStateDel := func(ss *SheetSortState) *SheetSortState {
		if ss == nil {
			return nil
		}
		if ss.Ref != "" {
			nr, ok := xlsxAdjustRangeRefText(ss.Ref, false, absCol, -1)
			if !ok {
				return nil
			}
			ss.Ref = nr
		}
		if len(ss.Conditions) > 0 {
			keptConds := ss.Conditions[:0]
			for _, cond := range ss.Conditions {
				if cond.Ref != "" {
					nr, ok := xlsxAdjustRangeRefText(cond.Ref, false, absCol, -1)
					if !ok {
						continue
					}
					cond.Ref = nr
				}
				keptConds = append(keptConds, cond)
			}
			ss.Conditions = keptConds
		}
		return ss
	}
	if tbl.AutoFilter != nil {
		dataEnd := tbl.Ref.EndRow
		if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
			dataEnd -= tbl.TotalsRowCount
		}
		tbl.AutoFilter.Ref = xlsxFormatRangeRef(CellRange{StartRow: tbl.Ref.StartRow, StartCol: tbl.Ref.StartCol, EndRow: dataEnd, EndCol: tbl.Ref.EndCol})
		keptFC := tbl.AutoFilter.FilterColumns[:0]
		for _, fc := range tbl.AutoFilter.FilterColumns {
			if fc.ColID == colIdx {
				continue
			}
			if fc.ColID > colIdx {
				fc.ColID--
			}
			keptFC = append(keptFC, fc)
		}
		tbl.AutoFilter.FilterColumns = keptFC
		tbl.AutoFilter.SortState = adjustTableSortStateDel(tbl.AutoFilter.SortState)
	}
	tbl.SortState = adjustTableSortStateDel(tbl.SortState)
	tbl.origSnapshot = nil
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return nil
}

// AddCommentMention 向指定单元格的现代对话式批注追加@成员提及记录并生成全局唯一MentionID与UTF-16代码单元偏移长度
// 入参: row 零基行号, col 零基列号, commentID 对话式批注ID(空串匹配该格首条对话式批注), personID 被提及人GUID, startIndex 文本rune起始偏移, length 提及文本rune长度
// 返回: error 接收者为nil或目标对话式批注未找到错误
func (s *Sheet) AddCommentMention(row, col int, commentID, personID string, startIndex, length int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if strings.TrimSpace(personID) == "" || startIndex < 0 || length <= 0 {
		return fmt.Errorf("%w: mention", ErrInvalidReference)
	}
	usedIDs := make(map[string]bool)
	scanSheets := []*Sheet{s}
	if s.wb != nil && len(s.wb.Sheets) > 0 {
		scanSheets = s.wb.Sheets
	}
	for _, sh := range scanSheets {
		if sh == nil {
			continue
		}
		for _, c := range sh.Comments {
			if c.ID != "" {
				usedIDs[strings.ToUpper(c.ID)] = true
			}
			for _, mt := range c.Mentions {
				if mt.MentionID != "" {
					usedIDs[strings.ToUpper(mt.MentionID)] = true
				}
			}
		}
	}
	allocMentionID := func() string {
		for seq := 1; ; seq++ {
			cand := fmt.Sprintf("{40000000-0000-0000-0000-%012d}", seq)
			if !usedIDs[strings.ToUpper(cand)] {
				usedIDs[strings.ToUpper(cand)] = true
				return cand
			}
		}
	}
	for i := range s.Comments {
		cm := &s.Comments[i]
		if cm.Row != row || cm.Col != col || !cm.Threaded {
			continue
		}
		if commentID != "" && !strings.EqualFold(cm.ID, commentID) {
			continue
		}
		u16Start, u16Len := xlsxRuneToUTF16Span(cm.Text, startIndex, length)
		cm.Mentions = append(cm.Mentions, SheetCommentMention{
			PersonID:   personID,
			MentionID:  allocMentionID(),
			StartIndex: u16Start,
			Length:     u16Len,
		})
		if s.wb != nil {
			s.wb.dirtyData = true
		}
		return nil
	}
	return fmt.Errorf("%w: threaded comment at (%d,%d)", ErrNotFound, row, col)
}

// UpdateComment 编辑指定批注的文本内容并自动修正已有Mentions的偏移位置与长度
// 入参: row 零基行号, col 零基列号, commentID 批注ID(空串优先匹配该格首条对话式批注，否则匹配首条普通批注), newText 编辑后的新文本
// 返回: error 接收者为nil或目标批注未找到错误
func (s *Sheet) UpdateComment(row, col int, commentID, newText string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	target := -1
	for i := range s.Comments {
		cm := &s.Comments[i]
		if cm.Row != row || cm.Col != col {
			continue
		}
		if commentID != "" {
			if strings.EqualFold(cm.ID, commentID) {
				target = i
				break
			}
			continue
		}
		if cm.Threaded {
			target = i
			break
		}
		if target < 0 {
			target = i
		}
	}
	if target < 0 {
		return fmt.Errorf("%w: comment at (%d,%d)", ErrNotFound, row, col)
	}
	cm := &s.Comments[target]
	oldText := cm.Text
	cm.Text = newText
	cm.RichText = nil
	if len(cm.Mentions) > 0 {
		kept := cm.Mentions[:0]
		for _, mt := range cm.Mentions {
			ns, nl, ok := xlsxRuneOffsetAdjust(oldText, newText, mt.StartIndex, mt.Length)
			if ok {
				mt.StartIndex = ns
				mt.Length = nl
				kept = append(kept, mt)
			}
		}
		cm.Mentions = kept
	}
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// SetRangeHyperlink 为整个矩形单元格区域绑定统一的区域超链接并支持写出与回读
// 入参: rng 零基单元格区域, uri 外部URL或内部位置目标（以#开头视为工作表内部位置）, tooltip 可选悬停提示文本
// 返回: error 接收者为nil或区域越界错误
func (s *Sheet) SetRangeHyperlink(rng CellRange, uri, tooltip string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	if rng.StartRow < 0 || rng.StartCol < 0 || rng.EndRow < rng.StartRow || rng.EndCol < rng.StartCol {
		return fmt.Errorf("%w: hyperlink range", ErrOutOfRange)
	}
	u := strings.TrimSpace(uri)
	if u == "" {
		return fmt.Errorf("%w: empty hyperlink uri", ErrInvalidReference)
	}
	hl := xlsxSheetHyperlink{
		rng:     CellRange{StartRow: rng.StartRow, StartCol: rng.StartCol, EndRow: rng.EndRow, EndCol: rng.EndCol},
		tooltip: tooltip,
	}
	if strings.HasPrefix(u, "#") {
		hl.location = strings.TrimPrefix(u, "#")
	} else {
		hl.uri = u
	}
	replaced := false
	for i := range s.rangeHyperlinks {
		if s.rangeHyperlinks[i].rng.StartRow == hl.rng.StartRow && s.rangeHyperlinks[i].rng.StartCol == hl.rng.StartCol && s.rangeHyperlinks[i].rng.EndRow == hl.rng.EndRow && s.rangeHyperlinks[i].rng.EndCol == hl.rng.EndCol {
			s.rangeHyperlinks[i] = hl
			replaced = true
			break
		}
	}
	if !replaced {
		s.rangeHyperlinks = append(s.rangeHyperlinks, hl)
	}
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// SetHeaderFooterImage 在指定页眉页脚槽位（如LH/CH/RH/LF/CF/RF）设置Logo或水印图片资源
// 入参: key 页眉页脚位置槽位键名, img 页眉页脚图片配置（Data不能为空）
// 返回: error 接收者为nil、无效键或空图片数据错误
func (s *Sheet) SetHeaderFooterImage(key string, img SheetHeaderFooterImage) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	k := strings.ToUpper(strings.TrimSpace(key))
	if k == "" {
		return fmt.Errorf("%w: header footer image key", ErrInvalidReference)
	}
	if len(img.Data) == 0 {
		return fmt.Errorf("%w: empty image data", ErrInvalidReference)
	}
	if img.ID == "" {
		img.ID = k
	}
	if s.HeaderFooterImages == nil {
		s.HeaderFooterImages = make(map[string]SheetHeaderFooterImage)
	}
	cp := img
	cp.Data = bytes.Clone(img.Data)
	s.HeaderFooterImages[k] = cp
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// DeleteHeaderFooterImage 按槽位键名移除工作表的页眉页脚图片资源
// 入参: key 页眉页脚位置槽位键名（大小写不敏感）
// 返回: error 接收者为nil或槽位未找到错误
func (s *Sheet) DeleteHeaderFooterImage(key string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	want := strings.TrimSpace(key)
	for k := range s.HeaderFooterImages {
		if strings.EqualFold(k, want) {
			delete(s.HeaderFooterImages, k)
			if s.wb != nil {
				s.wb.dirtyData = true
			}
			return nil
		}
	}
	return fmt.Errorf("%w: header footer image %q", ErrNotFound, key)
}

// SyncFormControlLinkedCells 双向同步工作表所有表单控件（复选框/单选/下拉/列表/微调器/滚动条）状态与其LinkedCell单元格值
// 当LinkedCell值相对上次同步发生变化时将单元格值同步到控件，否则将控件当前状态写回LinkedCell并标记脏格
// 返回: error 接收者为nil错误
func (s *Sheet) SyncFormControlLinkedCells() error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	resolveLinked := func(ref string) (*Sheet, int, int, bool) {
		r := strings.TrimSpace(ref)
		if r == "" {
			return nil, 0, 0, false
		}
		targetSheet := s
		if bang := strings.LastIndexByte(r, '!'); bang > 0 {
			sn := xlsxUnquoteSheetName(r[:bang])
			r = r[bang+1:]
			if s.wb != nil {
				found := false
				for _, sh := range s.wb.Sheets {
					if sh != nil && strings.EqualFold(sh.Name, sn) {
						targetSheet = sh
						found = true
						break
					}
				}
				if !found {
					return nil, 0, 0, false
				}
			}
		}
		row, col, ok := xlsxParseCellRef(r)
		return targetSheet, row, col, ok
	}
	radioGroups := make(map[string][]int)
	for i := range s.FormControls {
		fc := &s.FormControls[i]
		if strings.EqualFold(strings.TrimSpace(fc.ObjectType), "Radio") && strings.TrimSpace(fc.LinkedCell) != "" {
			k := strings.ToLower(strings.TrimSpace(fc.LinkedCell))
			radioGroups[k] = append(radioGroups[k], i)
		}
	}
	for _, idxs := range radioGroups {
		if len(idxs) == 0 {
			continue
		}
		first := &s.FormControls[idxs[0]]
		ts, row, col, ok := resolveLinked(first.LinkedCell)
		if !ok {
			continue
		}
		cell := ts.Cell(row, col)
		cellEmpty := xlsxRangeIsCellEmpty(cell)
		cellNum, hasCellNum := xlsxRangeCellToFloat(cell)
		cellKey := ""
		if hasCellNum {
			cellKey = strconv.Itoa(int(math.Round(cellNum)))
		}
		checkedPos := 0
		for pos, idx := range idxs {
			if s.FormControls[idx].Checked {
				checkedPos = pos + 1
				break
			}
		}
		ctrlKey := strconv.Itoa(checkedPos)
		if !cellEmpty && hasCellNum && (first.lastSyncedKey == "" && checkedPos == 0 || (first.lastSyncedKey != "" && cellKey != first.lastSyncedKey && ctrlKey == first.lastSyncedKey)) {
			sel := int(math.Round(cellNum))
			for pos, idx := range idxs {
				s.FormControls[idx].Checked = (pos + 1) == sel
				s.FormControls[idx].lastSyncedKey = cellKey
			}
		} else if checkedPos > 0 {
			ts.SetCellValue(row, col, checkedPos)
			for _, idx := range idxs {
				s.FormControls[idx].lastSyncedKey = ctrlKey
			}
		}
	}
	for i := range s.FormControls {
		fc := &s.FormControls[i]
		kind := strings.ToLower(strings.TrimSpace(fc.ObjectType))
		if kind == "radio" || strings.TrimSpace(fc.LinkedCell) == "" {
			continue
		}
		ts, row, col, ok := resolveLinked(fc.LinkedCell)
		if !ok {
			continue
		}
		cell := ts.Cell(row, col)
		cellEmpty := xlsxRangeIsCellEmpty(cell)
		switch kind {
		case "checkbox":
			ctrlKey := "0"
			if fc.Checked {
				ctrlKey = "1"
			}
			cellBool := false
			hasCellBool := false
			if !cellEmpty {
				if cell.Type == CellBool {
					raw := strings.TrimSpace(cell.Raw)
					cellBool = raw == "1" || strings.EqualFold(raw, "true") || strings.EqualFold(strings.TrimSpace(cell.Text), "true")
					hasCellBool = true
				} else if fv, okF := xlsxRangeCellToFloat(cell); okF {
					cellBool = fv != 0
					hasCellBool = true
				}
			}
			cellKey := "0"
			if cellBool {
				cellKey = "1"
			}
			if hasCellBool && fc.lastSyncedKey != "" && cellKey != fc.lastSyncedKey && ctrlKey == fc.lastSyncedKey {
				fc.Checked = cellBool
				fc.lastSyncedKey = cellKey
			} else if hasCellBool && fc.lastSyncedKey == "" && !fc.Checked && cellBool {
				fc.Checked = true
				fc.lastSyncedKey = "1"
			} else {
				ts.SetCellValue(row, col, fc.Checked)
				fc.lastSyncedKey = ctrlKey
			}
		case "drop", "dropdown", "list", "listbox":
			ctrlKey := strconv.Itoa(fc.SelectedIndex)
			cellNum, hasCellNum := xlsxRangeCellToFloat(cell)
			cellKey := ""
			if hasCellNum {
				cellKey = strconv.Itoa(int(math.Round(cellNum)))
			}
			if hasCellNum && ((fc.lastSyncedKey == "" && fc.SelectedIndex <= 0) || (fc.lastSyncedKey != "" && cellKey != fc.lastSyncedKey && ctrlKey == fc.lastSyncedKey)) {
				fc.SelectedIndex = max(0, int(math.Round(cellNum)))
				fc.lastSyncedKey = strconv.Itoa(fc.SelectedIndex)
			} else {
				ts.SetCellValue(row, col, fc.SelectedIndex)
				fc.lastSyncedKey = ctrlKey
			}
		case "spin", "spinner", "scroll", "scrollbar":
			v := fc.Value
			if fc.Max > fc.Min {
				if v < fc.Min {
					v = fc.Min
				}
				if v > fc.Max {
					v = fc.Max
				}
			}
			ctrlKey := strconv.Itoa(v)
			cellNum, hasCellNum := xlsxRangeCellToFloat(cell)
			cellKey := ""
			if hasCellNum {
				cellKey = strconv.Itoa(int(math.Round(cellNum)))
			}
			if hasCellNum && ((fc.lastSyncedKey == "" && fc.Value == 0 && int(math.Round(cellNum)) != 0) || (fc.lastSyncedKey != "" && cellKey != fc.lastSyncedKey && ctrlKey == fc.lastSyncedKey)) {
				nv := int(math.Round(cellNum))
				if fc.Max > fc.Min {
					if nv < fc.Min {
						nv = fc.Min
					}
					if nv > fc.Max {
						nv = fc.Max
					}
				}
				fc.Value = nv
				fc.lastSyncedKey = strconv.Itoa(nv)
			} else {
				fc.Value = v
				ts.SetCellValue(row, col, v)
				fc.lastSyncedKey = ctrlKey
			}
		}
	}
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// AddPivotChart 为指定数据透视表创建关联透视图（写入PivotSource并自动抽取透视表结果系列）并锚定到当前工作表
// 入参: anchor 透视图锚点与尺寸模板, pivotTableName 目标透视表名称（支持同表或跨表查找）, chartType 透视图主图表类型
// 返回: error 接收者为nil或目标透视表未找到错误
func (s *Sheet) AddPivotChart(anchor SheetChart, pivotTableName string, chartType ChartType) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	want := strings.TrimSpace(pivotTableName)
	if want == "" {
		return fmt.Errorf("%w: pivot table name", ErrInvalidReference)
	}
	var ptSheet *Sheet
	var pt *PivotTable
	for pi := range s.PivotTables {
		if strings.EqualFold(s.PivotTables[pi].Name, want) {
			ptSheet = s
			pt = &s.PivotTables[pi]
			break
		}
	}
	if pt == nil && s.wb != nil {
		for _, sh := range s.wb.Sheets {
			if sh == nil {
				continue
			}
			for pi := range sh.PivotTables {
				if strings.EqualFold(sh.PivotTables[pi].Name, want) {
					ptSheet = sh
					pt = &sh.PivotTables[pi]
					break
				}
			}
			if pt != nil {
				break
			}
		}
	}
	if pt == nil {
		return fmt.Errorf("%w: pivot table %q", ErrNotFound, pivotTableName)
	}
	if chartType == "" {
		chartType = ChartBar
	}
	showBtns := true
	srcName := pt.Name
	if ptSheet != nil && ptSheet.Name != "" {
		srcName = xlsxQuoteSheetName(ptSheet.Name) + "!" + pt.Name
	}
	ch := &Chart{
		Type: chartType,
		PivotSource: &ChartPivotSource{
			Name:             srcName,
			FormatID:         1,
			ShowFieldButtons: &showBtns,
		},
		Series: xlsxExtractPivotChartSeries(ptSheet, pt),
	}
	if anchor.Chart != nil {
		userCh := cloneChartPtr(anchor.Chart)
		userCh.Type = chartType
		userCh.PivotSource = ch.PivotSource
		if len(ch.Series) > 0 {
			userCh.Series = ch.Series
		}
		ch = userCh
	}
	sc := anchor
	sc.Chart = ch
	if sc.Name == "" {
		sc.Name = "PivotChart_" + pt.Name
	}
	s.AddChart(sc)
	return nil
}

// SetPivotItemCollapsed 设置当前工作表指定透视表的字段成员项展开或折叠状态
// 入参: pivotTableName 透视表名称, field 字段名称, item 成员项标签, collapsed true表示折叠，false表示展开
// 返回: error 接收者为nil、透视表或字段未找到错误
func (s *Sheet) SetPivotItemCollapsed(pivotTableName, field, item string, collapsed bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	for i := range s.PivotTables {
		if strings.EqualFold(s.PivotTables[i].Name, strings.TrimSpace(pivotTableName)) {
			err := s.PivotTables[i].SetItemCollapsed(field, item, collapsed)
			if err == nil && s.wb != nil {
				s.wb.dirtyData = true
			}
			return err
		}
	}
	return fmt.Errorf("%w: pivot table %q", ErrNotFound, pivotTableName)
}

// DrillDownPivotCell 按Excel ShowDetails语义钻取指定透视表数据格，按行列标签与活动筛选条件提取源明细并生成新明细工作表
// 入参: row 透视表目标零基行号, col 透视表目标零基列号, destSheetName 目标明细工作表名（空串自动分配不重名名称）
// 返回: *Sheet 新建的明细工作表指针, error 接收者为nil、坐标不在透视表内或数据源无效错误
func (s *Sheet) DrillDownPivotCell(row, col int, destSheetName string) (*Sheet, error) {
	if s == nil || s.wb == nil {
		return nil, fmt.Errorf("%w: sheet or workbook", ErrNilArgument)
	}
	var pt *PivotTable
	for i := range s.PivotTables {
		loc := s.PivotTables[i].Location
		if row >= loc.StartRow && row <= loc.EndRow && col >= loc.StartCol && col <= loc.EndCol {
			pt = &s.PivotTables[i]
			break
		}
	}
	if pt == nil {
		return nil, fmt.Errorf("%w: no pivot table covers (%d,%d)", ErrNotFound, row, col)
	}
	srcSheet, srcRng, ok := xlsxResolvePivotSource(s.wb, pt)
	if !ok || srcSheet == nil || srcRng.EndRow <= srcRng.StartRow {
		return nil, fmt.Errorf("%w: pivot source data", ErrNotFound)
	}
	nBaseCols := srcRng.EndCol - srcRng.StartCol + 1
	loc := pt.Location
	hdrRows := max(1, pt.FirstDataRow)
	labelCols := max(1, pt.FirstDataCol)
	dataStartR := loc.StartRow + hdrRows
	dataStartC := loc.StartCol + labelCols
	var rowFilters []struct {
		fieldIdx int
		val      string
	}
	var colFilters []struct {
		fieldIdx int
		val      string
	}
	rowFields := make([]int, 0, len(pt.RowFields))
	for _, rf := range pt.RowFields {
		if rf >= 0 && rf < nBaseCols {
			rowFields = append(rowFields, rf)
		}
	}
	colFields := make([]int, 0, len(pt.ColFields))
	for _, cf := range pt.ColFields {
		if cf >= 0 && cf < nBaseCols {
			colFields = append(colFields, cf)
		}
	}
	layoutMode := strings.ToLower(strings.TrimSpace(pt.Layout))
	if layoutMode != "compact" && layoutMode != "outline" && layoutMode != "tabular" {
		if pt.Compact {
			layoutMode = "compact"
		} else if pt.Outline {
			layoutMode = "outline"
		} else {
			layoutMode = "tabular"
		}
	}
	stripTotal := func(t string) (string, bool) {
		trimmed := strings.TrimSpace(t)
		if strings.EqualFold(trimmed, "Grand Total") || trimmed == "总计" {
			return "", true
		}
		if strings.HasSuffix(strings.ToLower(trimmed), " total") {
			return strings.TrimSpace(trimmed[:len(trimmed)-len(" total")]), false
		}
		return trimmed, false
	}
	if row >= dataStartR && len(rowFields) > 0 {
		firstTxt, isGrand := stripTotal(s.Cell(row, loc.StartCol).Text)
		if !isGrand {
			if layoutMode == "compact" {
				curIndent := 0
				if st := s.Cell(row, loc.StartCol).Style; st != nil {
					curIndent = st.Indent
				}
				if curIndent < len(rowFields) && firstTxt != "" {
					rowFilters = append(rowFilters, struct {
						fieldIdx int
						val      string
					}{fieldIdx: rowFields[curIndent], val: firstTxt})
				}
				needIndent := curIndent - 1
				for scanR := row - 1; scanR >= dataStartR && needIndent >= 0; scanR-- {
					ind := 0
					if st := s.Cell(scanR, loc.StartCol).Style; st != nil {
						ind = st.Indent
					}
					if ind == needIndent {
						if txt, gr := stripTotal(s.Cell(scanR, loc.StartCol).Text); !gr && txt != "" {
							rowFilters = append(rowFilters, struct {
								fieldIdx int
								val      string
							}{fieldIdx: rowFields[needIndent], val: txt})
							needIndent--
						}
					}
				}
			} else {
				for li, rf := range rowFields {
					colPos := loc.StartCol + li
					txt, isGr := stripTotal(s.Cell(row, colPos).Text)
					if isGr {
						break
					}
					if txt == "" {
						for scanR := row - 1; scanR >= dataStartR; scanR-- {
							cand := strings.TrimSpace(s.Cell(scanR, colPos).Text)
							if cand != "" {
								txt, _ = stripTotal(cand)
								break
							}
						}
					}
					if txt != "" {
						rowFilters = append(rowFilters, struct {
							fieldIdx int
							val      string
						}{fieldIdx: rf, val: txt})
					}
				}
			}
		}
	}
	if col >= dataStartC && len(colFields) > 0 {
		for li, cf := range colFields {
			hdrR := loc.StartRow + li
			if hdrR >= dataStartR {
				break
			}
			txt, isGr := stripTotal(s.Cell(hdrR, col).Text)
			if isGr {
				colFilters = nil
				break
			}
			if len(colFields) == 1 && len(pt.DataFields) > 1 {
				if idxSep := strings.Index(txt, " - "); idxSep > 0 {
					txt = strings.TrimSpace(txt[:idxSep])
				}
			}
			if txt != "" {
				colFilters = append(colFilters, struct {
					fieldIdx int
					val      string
				}{fieldIdx: cf, val: txt})
			}
		}
	}
	hiddenByField := make(map[int]map[string]bool)
	for fi, f := range pt.Fields {
		if len(f.HiddenItems) > 0 {
			m := make(map[string]bool, len(f.HiddenItems))
			for _, h := range f.HiddenItems {
				m[strings.ToLower(strings.TrimSpace(h))] = true
			}
			hiddenByField[fi] = m
		}
	}
	targetName := strings.TrimSpace(destSheetName)
	if targetName == "" {
		base := "Detail"
		for seq := 1; ; seq++ {
			cand := base + strconv.Itoa(seq)
			exists := false
			for _, sh := range s.wb.Sheets {
				if sh != nil && strings.EqualFold(sh.Name, cand) {
					exists = true
					break
				}
			}
			if !exists {
				targetName = cand
				break
			}
		}
	}
	detailSheet := s.wb.AddSheet(targetName)
	cloneDetailCell := func(src Cell) Cell {
		cp := xlsxCloneCell(src)
		if cp.Extra != nil {
			cp.Extra.Formula = ""
		}
		xlsxResetClonedFormulaMeta(&cp)
		return cp
	}
	for ci := 0; ci < nBaseCols; ci++ {
		detailSheet.SetCell(0, ci, cloneDetailCell(srcSheet.Cell(srcRng.StartRow, srcRng.StartCol+ci)))
		_ = detailSheet.UpdateCellStyle(0, ci, &CellStyle{Bold: true})
	}
	outRow := 1
	for r := srcRng.StartRow + 1; r <= srcRng.EndRow; r++ {
		cellTextAt := func(fi int) string {
			c := srcSheet.Cell(r, srcRng.StartCol+fi)
			t := strings.TrimSpace(c.Text)
			if t == "" {
				t = strings.TrimSpace(c.Raw)
			}
			return t
		}
		match := true
		for fi, wantV := range pt.PageFilterValues {
			if wantV != "" && fi >= 0 && fi < nBaseCols && !strings.EqualFold(cellTextAt(fi), wantV) {
				match = false
				break
			}
		}
		if match {
			for fi, wants := range pt.PageFilterMultiValues {
				if len(wants) == 0 || fi < 0 || fi >= nBaseCols {
					continue
				}
				v := cellTextAt(fi)
				hit := false
				for _, wv := range wants {
					if strings.EqualFold(v, wv) {
						hit = true
						break
					}
				}
				if !hit {
					match = false
					break
				}
			}
		}
		if match {
			for fi, hm := range hiddenByField {
				if fi >= 0 && fi < nBaseCols && hm[strings.ToLower(cellTextAt(fi))] {
					match = false
					break
				}
			}
		}
		if match {
			for _, rf := range rowFilters {
				if !strings.EqualFold(cellTextAt(rf.fieldIdx), rf.val) {
					match = false
					break
				}
			}
		}
		if match {
			for _, cf := range colFilters {
				if !strings.EqualFold(cellTextAt(cf.fieldIdx), cf.val) {
					match = false
					break
				}
			}
		}
		if !match {
			continue
		}
		for ci := 0; ci < nBaseCols; ci++ {
			detailSheet.SetCell(outRow, ci, cloneDetailCell(srcSheet.Cell(r, srcRng.StartCol+ci)))
		}
		outRow++
	}
	if s.wb != nil {
		s.wb.markFullDirty()
	}
	return detailSheet, nil
}

// syncSlicerToPivots 将切片器最新选中状态同步至显式绑定的跨表透视表对应字段HiddenItems
// 入参: sl 发生状态变更的切片器指针
func (s *Sheet) syncSlicerToPivots(sl *SheetSlicer) {
	if s == nil || sl == nil || len(sl.PivotNames) == 0 {
		return
	}
	fieldName := strings.TrimSpace(sl.SourceField)
	if fieldName == "" {
		fieldName = strings.TrimSpace(sl.Caption)
	}
	if fieldName == "" {
		fieldName = strings.TrimSpace(sl.Name)
	}
	if fieldName == "" {
		return
	}
	var hiddenVals []string
	for _, it := range sl.Items {
		if !it.Selected {
			hiddenVals = append(hiddenVals, it.Value)
		}
	}
	sheetsToScan := []*Sheet{s}
	if s.wb != nil && len(s.wb.Sheets) > 0 {
		sheetsToScan = s.wb.Sheets
	}
	for _, sh := range sheetsToScan {
		if sh == nil {
			continue
		}
		for pi := range sh.PivotTables {
			pt := &sh.PivotTables[pi]
			bound := false
			for _, pn := range sl.PivotNames {
				if pt.Name != "" && strings.EqualFold(strings.TrimSpace(pn), pt.Name) {
					bound = true
					break
				}
			}
			if !bound {
				continue
			}
			for fi := range pt.Fields {
				if strings.EqualFold(strings.TrimSpace(pt.Fields[fi].Name), fieldName) {
					if len(hiddenVals) == 0 {
						pt.Fields[fi].HiddenItems = nil
					} else {
						pt.Fields[fi].HiddenItems = append([]string(nil), hiddenVals...)
					}
					pt.origModified = true
					break
				}
			}
		}
	}
}

// syncSlicerToAutoFilter 将切片器当前选中状态同步写入或清理关联结构化表格与工作表AutoFilter对应列条件
// 入参: sl 发生状态变更的切片器指针
func (s *Sheet) syncSlicerToAutoFilter(sl *SheetSlicer) {
	if s == nil || sl == nil {
		return
	}
	fieldName := strings.TrimSpace(sl.SourceField)
	if fieldName == "" {
		fieldName = strings.TrimSpace(sl.Caption)
	}
	if fieldName == "" {
		fieldName = strings.TrimSpace(sl.Name)
	}
	if fieldName == "" {
		return
	}
	allSelected := true
	selBlank := false
	var selVals []string
	for _, it := range sl.Items {
		if it.Selected {
			if it.Value == "" {
				selBlank = true
			} else {
				selVals = append(selVals, it.Value)
			}
		} else {
			allSelected = false
		}
	}
	applyColFilter := func(af *SheetAutoFilter, colID int) {
		if af == nil || colID < 0 {
			return
		}
		if allSelected {
			kept := af.FilterColumns[:0]
			for _, fc := range af.FilterColumns {
				if fc.ColID != colID {
					kept = append(kept, fc)
					continue
				}
				if fc.HiddenButton || (fc.ShowButton != nil && !*fc.ShowButton) {
					fc.Blank = false
					fc.Values = nil
					fc.DateGroups = nil
					fc.CustomAnd = false
					fc.CustomFilters = nil
					fc.Top10 = nil
					fc.DynamicFilter = nil
					fc.ColorFilter = nil
					fc.IconFilter = nil
					kept = append(kept, fc)
				}
			}
			af.FilterColumns = kept
			return
		}
		updated := false
		for i := range af.FilterColumns {
			if af.FilterColumns[i].ColID == colID {
				af.FilterColumns[i].Blank = selBlank
				af.FilterColumns[i].Values = append([]string(nil), selVals...)
				af.FilterColumns[i].DateGroups = nil
				af.FilterColumns[i].CustomAnd = false
				af.FilterColumns[i].CustomFilters = nil
				af.FilterColumns[i].Top10 = nil
				af.FilterColumns[i].DynamicFilter = nil
				af.FilterColumns[i].ColorFilter = nil
				af.FilterColumns[i].IconFilter = nil
				updated = true
				break
			}
		}
		if !updated {
			af.FilterColumns = append(af.FilterColumns, SheetFilterColumn{
				ColID:  colID,
				Blank:  selBlank,
				Values: append([]string(nil), selVals...),
			})
		}
	}
	if sl.TableName != "" {
		sheetsToScan := []*Sheet{s}
		if s.wb != nil && len(s.wb.Sheets) > 0 {
			sheetsToScan = s.wb.Sheets
		}
		for _, sh := range sheetsToScan {
			if sh == nil {
				continue
			}
			for ti := range sh.Tables {
				tbl := &sh.Tables[ti]
				if !strings.EqualFold(tbl.Name, sl.TableName) && !strings.EqualFold(tbl.DisplayName, sl.TableName) {
					continue
				}
				colOffset := -1
				for ci, cd := range tbl.Columns {
					if strings.EqualFold(strings.TrimSpace(cd.Name), fieldName) {
						colOffset = ci
						break
					}
				}
				if colOffset < 0 && tbl.HeaderRowCount > 0 {
					for c := tbl.Ref.StartCol; c <= tbl.Ref.EndCol; c++ {
						hc := sh.Cell(tbl.Ref.StartRow, c)
						ht := strings.TrimSpace(hc.Text)
						if ht == "" {
							ht = strings.TrimSpace(hc.Raw)
						}
						if strings.EqualFold(ht, fieldName) {
							colOffset = c - tbl.Ref.StartCol
							break
						}
					}
				}
				if colOffset < 0 {
					continue
				}
				if !allSelected {
					afEndRow := tbl.Ref.EndRow
					if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 && afEndRow-tbl.TotalsRowCount >= tbl.Ref.StartRow {
						afEndRow -= tbl.TotalsRowCount
					}
					if tbl.AutoFilter == nil {
						tbl.AutoFilter = &SheetAutoFilter{
							Ref: xlsxFormatRangeRef(CellRange{StartRow: tbl.Ref.StartRow, StartCol: tbl.Ref.StartCol, EndRow: afEndRow, EndCol: tbl.Ref.EndCol}),
						}
					} else if strings.TrimSpace(tbl.AutoFilter.Ref) == "" {
						tbl.AutoFilter.Ref = xlsxFormatRangeRef(CellRange{StartRow: tbl.Ref.StartRow, StartCol: tbl.Ref.StartCol, EndRow: afEndRow, EndCol: tbl.Ref.EndCol})
					}
				}
				applyColFilter(tbl.AutoFilter, colOffset)
				if sh.AutoFilter != nil && strings.TrimSpace(sh.AutoFilter.Ref) != "" {
					if afRng, ok := xlsxParseRangeRef(sh.AutoFilter.Ref); ok {
						targetCol := tbl.Ref.StartCol + colOffset
						if afRng.StartRow == tbl.Ref.StartRow && targetCol >= afRng.StartCol && targetCol <= afRng.EndCol {
							applyColFilter(sh.AutoFilter, targetCol-afRng.StartCol)
						}
					}
				}
			}
		}
		return
	}
	if len(sl.PivotNames) == 0 && s.AutoFilter != nil && strings.TrimSpace(s.AutoFilter.Ref) != "" {
		if afRng, ok := xlsxParseRangeRef(s.AutoFilter.Ref); ok {
			for c := afRng.StartCol; c <= afRng.EndCol; c++ {
				hc := s.Cell(afRng.StartRow, c)
				ht := strings.TrimSpace(hc.Text)
				if ht == "" {
					ht = strings.TrimSpace(hc.Raw)
				}
				if strings.EqualFold(ht, fieldName) {
					applyColFilter(s.AutoFilter, c-afRng.StartCol)
					break
				}
			}
		}
	}
}

// SelectSlicerItems 更新指定切片器的选中项集合并自动联动刷新关联结构化表格筛选、绑定透视表HiddenItems与跨切片器CrossFilter置灰态
// 入参: slicerName 切片器名称或标题（大小写不敏感）, items 待选中项值列表, multiSelect 可选是否保留原有选中项执行多选追加
// 返回: error 接收者为nil或切片器未找到错误
func (s *Sheet) SelectSlicerItems(slicerName string, items []string, multiSelect ...bool) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	want := strings.TrimSpace(slicerName)
	idx := -1
	for i := range s.Slicers {
		if strings.EqualFold(s.Slicers[i].Name, want) || strings.EqualFold(s.Slicers[i].Caption, want) {
			idx = i
			break
		}
	}
	if idx < 0 {
		return fmt.Errorf("%w: slicer %q", ErrNotFound, slicerName)
	}
	sl := &s.Slicers[idx]
	appendMode := len(multiSelect) > 0 && multiSelect[0]
	wantSet := make(map[string]bool, len(items))
	for _, it := range items {
		wantSet[strings.ToLower(strings.TrimSpace(it))] = true
	}
	for i := range sl.Items {
		low := strings.ToLower(strings.TrimSpace(sl.Items[i].Value))
		if appendMode {
			if wantSet[low] {
				sl.Items[i].Selected = true
			}
		} else {
			sl.Items[i].Selected = wantSet[low]
		}
	}
	s.syncSlicerToAutoFilter(sl)
	if sl.TableName != "" {
		if s.wb != nil {
			for _, sh := range s.wb.Sheets {
				if sh == nil {
					continue
				}
				for _, tbl := range sh.Tables {
					if strings.EqualFold(tbl.Name, sl.TableName) || strings.EqualFold(tbl.DisplayName, sl.TableName) {
						_ = sh.ApplyAutoFilter()
						break
					}
				}
			}
		} else {
			_ = s.ApplyAutoFilter()
		}
	} else if len(sl.PivotNames) == 0 && s.AutoFilter != nil && strings.TrimSpace(s.AutoFilter.Ref) != "" {
		_ = s.ApplyAutoFilter()
	}
	s.syncSlicerToPivots(sl)
	s.updateSlicerCrossFilter()
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// ClearSlicerFilter 清除指定切片器筛选（全选所有候选项）并同步联动刷新关联结构化表格、绑定透视表HiddenItems与跨切片器置灰态
// 入参: slicerName 切片器名称或标题（大小写不敏感）
// 返回: error 接收者为nil或切片器未找到错误
func (s *Sheet) ClearSlicerFilter(slicerName string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	want := strings.TrimSpace(slicerName)
	idx := -1
	for i := range s.Slicers {
		if strings.EqualFold(s.Slicers[i].Name, want) || strings.EqualFold(s.Slicers[i].Caption, want) {
			idx = i
			break
		}
	}
	if idx < 0 {
		return fmt.Errorf("%w: slicer %q", ErrNotFound, slicerName)
	}
	sl := &s.Slicers[idx]
	for i := range sl.Items {
		sl.Items[i].Selected = true
	}
	s.syncSlicerToAutoFilter(sl)
	if sl.TableName != "" {
		if s.wb != nil {
			for _, sh := range s.wb.Sheets {
				if sh == nil {
					continue
				}
				for _, tbl := range sh.Tables {
					if strings.EqualFold(tbl.Name, sl.TableName) || strings.EqualFold(tbl.DisplayName, sl.TableName) {
						_ = sh.ApplyAutoFilter()
						break
					}
				}
			}
		} else {
			_ = s.ApplyAutoFilter()
		}
	} else if len(sl.PivotNames) == 0 && s.AutoFilter != nil && strings.TrimSpace(s.AutoFilter.Ref) != "" {
		_ = s.ApplyAutoFilter()
	}
	s.syncSlicerToPivots(sl)
	s.updateSlicerCrossFilter()
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// SetTimelineRange 设置指定日程表控件的起止日期筛选区间并标记工作簿脏态
// 入参: timelineName 日程表名称或标题（大小写不敏感）, startDate 起始日期字符串(ISO格式如"2026-01-01"), endDate 结束日期字符串
// 返回: error 接收者为nil或日程表未找到错误
func (s *Sheet) SetTimelineRange(timelineName, startDate, endDate string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	want := strings.TrimSpace(timelineName)
	for i := range s.Timelines {
		if strings.EqualFold(s.Timelines[i].Name, want) || strings.EqualFold(s.Timelines[i].Caption, want) {
			s.Timelines[i].SelectionStart = strings.TrimSpace(startDate)
			s.Timelines[i].SelectionEnd = strings.TrimSpace(endDate)
			if s.wb != nil {
				s.wb.dirtyData = true
			}
			return nil
		}
	}
	return fmt.Errorf("%w: timeline %q", ErrNotFound, timelineName)
}

// updateSlicerCrossFilter 对绑定到同一结构化表格或透视表的多个切片器计算跨切片器交叉筛选无数据项置灰状态(NoData)
func (s *Sheet) updateSlicerCrossFilter() {
	if s == nil {
		return
	}
	var allSlicers []*SheetSlicer
	var allSheets []*Sheet
	if s.wb != nil {
		allSheets = s.wb.Sheets
	} else {
		allSheets = []*Sheet{s}
	}
	for _, sh := range allSheets {
		if sh == nil {
			continue
		}
		for i := range sh.Slicers {
			allSlicers = append(allSlicers, &sh.Slicers[i])
		}
	}
	if len(allSlicers) == 0 {
		return
	}
	slicerField := func(sl *SheetSlicer) string {
		if strings.TrimSpace(sl.SourceField) != "" {
			return strings.TrimSpace(sl.SourceField)
		}
		if strings.TrimSpace(sl.Caption) != "" {
			return strings.TrimSpace(sl.Caption)
		}
		return strings.TrimSpace(sl.Name)
	}
	findColInRange := func(srcSheet *Sheet, rng CellRange, colNames []string, field string) int {
		want := strings.ToLower(strings.TrimSpace(field))
		for ci, cn := range colNames {
			if strings.ToLower(strings.TrimSpace(cn)) == want {
				return rng.StartCol + ci
			}
		}
		for c := rng.StartCol; c <= rng.EndCol; c++ {
			t := strings.TrimSpace(srcSheet.Cell(rng.StartRow, c).Text)
			if t == "" {
				t = strings.TrimSpace(srcSheet.Cell(rng.StartRow, c).Raw)
			}
			if strings.ToLower(t) == want {
				return c
			}
		}
		return -1
	}
	evalCrossForSource := func(srcSheet *Sheet, dataStart, dataEnd int, rng CellRange, colNames []string, group []*SheetSlicer) {
		if len(group) == 0 || srcSheet == nil || dataStart > dataEnd {
			return
		}
		slicerCols := make([]int, len(group))
		slicerAllows := make([]map[string]bool, len(group))
		for gi, sl := range group {
			slicerCols[gi] = findColInRange(srcSheet, rng, colNames, slicerField(sl))
			allow := make(map[string]bool, len(sl.Items))
			for _, it := range sl.Items {
				if it.Selected {
					allow[strings.ToLower(strings.TrimSpace(it.Value))] = true
				}
			}
			slicerAllows[gi] = allow
		}
		for gi, sl := range group {
			if strings.EqualFold(strings.TrimSpace(sl.CrossFilter), "none") {
				for ii := range sl.Items {
					sl.Items[ii].NoData = false
				}
				continue
			}
			myCol := slicerCols[gi]
			if myCol < 0 {
				continue
			}
			present := make(map[string]bool)
			for r := dataStart; r <= dataEnd; r++ {
				okOther := true
				for oi := range group {
					if oi == gi || slicerCols[oi] < 0 {
						continue
					}
					c := srcSheet.Cell(r, slicerCols[oi])
					t := strings.TrimSpace(c.Text)
					if t == "" {
						t = strings.TrimSpace(c.Raw)
					}
					if !slicerAllows[oi][strings.ToLower(t)] {
						okOther = false
						break
					}
				}
				if !okOther {
					continue
				}
				c := srcSheet.Cell(r, myCol)
				t := strings.TrimSpace(c.Text)
				if t == "" {
					t = strings.TrimSpace(c.Raw)
				}
				present[strings.ToLower(t)] = true
			}
			for ii := range sl.Items {
				low := strings.ToLower(strings.TrimSpace(sl.Items[ii].Value))
				sl.Items[ii].NoData = !present[low]
			}
		}
	}
	for _, sh := range allSheets {
		if sh == nil {
			continue
		}
		for _, tbl := range sh.Tables {
			var grp []*SheetSlicer
			for _, sl := range allSlicers {
				if sl.TableName != "" && (strings.EqualFold(sl.TableName, tbl.Name) || strings.EqualFold(sl.TableName, tbl.DisplayName)) {
					grp = append(grp, sl)
				}
			}
			if len(grp) > 0 {
				dataStart := tbl.Ref.StartRow + max(0, tbl.HeaderRowCount)
				dataEnd := tbl.Ref.EndRow
				if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
					dataEnd -= tbl.TotalsRowCount
				}
				colNames := make([]string, len(tbl.Columns))
				for ci, cd := range tbl.Columns {
					colNames[ci] = cd.Name
				}
				evalCrossForSource(sh, dataStart, dataEnd, tbl.Ref, colNames, grp)
			}
		}
		if s.wb != nil {
			for pi := range sh.PivotTables {
				pt := &sh.PivotTables[pi]
				var grp []*SheetSlicer
				for _, sl := range allSlicers {
					for _, pn := range sl.PivotNames {
						if pt.Name != "" && strings.EqualFold(pn, pt.Name) {
							grp = append(grp, sl)
							break
						}
					}
				}
				if len(grp) > 0 {
					srcSheet, srcRng, ok := xlsxResolvePivotSource(s.wb, pt)
					if ok && srcSheet != nil {
						var fNames []string
						for _, f := range pt.Fields {
							fNames = append(fNames, f.Name)
						}
						evalCrossForSource(srcSheet, srcRng.StartRow+1, srcRng.EndRow, srcRng, fNames, grp)
					}
				}
			}
		}
	}
}

// ApplyScenario 将工作表指定假设分析方案的各可变单元格输入值写入目标单元格并标记脏格支持公式重算
// 入参: name 方案名称（大小写不敏感）
// 返回: error 接收者为nil或方案未找到错误
func (s *Sheet) ApplyScenario(name string) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	want := strings.TrimSpace(name)
	idx := -1
	for i := range s.Scenarios {
		if strings.EqualFold(s.Scenarios[i].Name, want) {
			idx = i
			break
		}
	}
	if idx < 0 {
		return fmt.Errorf("%w: scenario %q", ErrNotFound, name)
	}
	sc := s.Scenarios[idx]
	for _, ic := range sc.InputCells {
		if ic.Deleted {
			continue
		}
		r, c, ok := xlsxParseCellRef(ic.Ref)
		if !ok {
			continue
		}
		valStr := strings.TrimSpace(ic.Value)
		if strings.HasPrefix(valStr, "=") {
			s.SetCellFormula(r, c, valStr)
		} else if fv, err := strconv.ParseFloat(valStr, 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			s.SetCellValue(r, c, fv)
		} else if strings.EqualFold(valStr, "TRUE") {
			s.SetCellValue(r, c, true)
		} else if strings.EqualFold(valStr, "FALSE") {
			s.SetCellValue(r, c, false)
		} else {
			s.SetCellValue(r, c, ic.Value)
		}
		if ic.NumberFormat != "" {
			_ = s.UpdateCellStyle(r, c, &CellStyle{NumberFormat: ic.NumberFormat})
		}
		if s.wb != nil {
			s.wb.markCellDirty(s, r, c, false)
		}
	}
	s.ScenariosCurrent = idx
	s.ScenariosShow = idx
	if s.wb != nil {
		s.wb.dirtyData = true
	}
	return nil
}

// SetCellRichValue 向指定单元格写入结构化富值（支持嵌套字段、数组、类型标签与错误富值元数据）
// 入参: row 零基行号, col 零基列号, rv 结构化富值指针
// 返回: error 接收者为nil、空富值或坐标越界错误
func (s *Sheet) SetCellRichValue(row, col int, rv *CellRichValue) error {
	if s == nil || rv == nil {
		return fmt.Errorf("%w: sheet or rich value", ErrNilArgument)
	}
	if row < 0 || col < 0 {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	existing := s.Cell(row, col)
	cp := xlsxCloneCellRichValue(rv)
	disp := cp.DisplayText
	cellType := CellString
	if cp.IsError {
		cellType = CellError
		if disp == "" {
			disp = cp.ErrorCode
		}
		if disp == "" {
			disp = "#VALUE!"
		}
	}
	cell := Cell{
		Type:  cellType,
		Raw:   disp,
		Text:  disp,
		Style: existing.Style.Clone(),
		Extra: &CellExtra{
			RichValue:          cp,
			FormulaSharedIndex: -1,
		},
	}
	s.SetCell(row, col, cell)
	return nil
}

// findTableIndexByName 按名称或显示名（大小写不敏感）查找结构化表格索引
// 入参: tableName 目标结构化表格名称
// 返回: int 命中的索引，未找到返回-1
func (s *Sheet) findTableIndexByName(tableName string) int {
	if s == nil {
		return -1
	}
	want := strings.TrimSpace(tableName)
	for i, tbl := range s.Tables {
		if strings.EqualFold(tbl.Name, want) || strings.EqualFold(tbl.DisplayName, want) {
			return i
		}
	}
	return -1
}

// AppendTableRow 向指定结构化表格的数据行末尾追加一行并自动扩展表范围、下移汇总行与刷新计算列公式
// 入参: tableName 目标结构化表格名称, values 按表列顺序排列的单元格值切片
// 返回: error 接收者为nil、表未找到或越界错误
func (s *Sheet) AppendTableRow(tableName string, values []any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	tblIdx := s.findTableIndexByName(tableName)
	if tblIdx < 0 {
		return fmt.Errorf("%w: table %q", ErrNotFound, tableName)
	}
	tbl := &s.Tables[tblIdx]
	hdrCnt := max(0, tbl.HeaderRowCount)
	totCnt := 0
	if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
		totCnt = tbl.TotalsRowCount
	}
	dataStart := tbl.Ref.StartRow + hdrCnt
	dataEnd := tbl.Ref.EndRow - totCnt
	dataRows := max(0, dataEnd-dataStart+1)
	return s.InsertTableRow(tableName, dataRows, values)
}

// InsertTableRow 在指定结构化表格的零基数据行位置插入一行并自动移位表内数据与汇总行、同步更新表范围及计算列公式
// 入参: tableName 目标结构化表格名称, dataRowIdx 零基数据行插入位置（超出末尾则追加）, values 按表列顺序排列的单元格值切片
// 返回: error 接收者为nil、表未找到或越界错误
func (s *Sheet) InsertTableRow(tableName string, dataRowIdx int, values []any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	tblIdx := s.findTableIndexByName(tableName)
	if tblIdx < 0 {
		return fmt.Errorf("%w: table %q", ErrNotFound, tableName)
	}
	tbl := &s.Tables[tblIdx]
	if tbl.Ref.EndRow >= math.MaxInt {
		return fmt.Errorf("%w: table row overflow", ErrOutOfRange)
	}
	hdrCnt := max(0, tbl.HeaderRowCount)
	totCnt := 0
	if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
		totCnt = tbl.TotalsRowCount
	}
	dataStart := tbl.Ref.StartRow + hdrCnt
	dataEnd := tbl.Ref.EndRow - totCnt
	dataRows := max(0, dataEnd-dataStart+1)
	if dataRowIdx < 0 {
		return fmt.Errorf("%w: table data row %d", ErrOutOfRange, dataRowIdx)
	}
	if dataRowIdx > dataRows {
		dataRowIdx = dataRows
	}
	insertAbsRow := dataStart + dataRowIdx
	needShift := insertAbsRow <= tbl.Ref.EndRow
	if !needShift {
		appendRng := CellRange{StartRow: insertAbsRow, StartCol: tbl.Ref.StartCol, EndRow: insertAbsRow, EndCol: tbl.Ref.EndCol}
		for c := tbl.Ref.StartCol; c <= tbl.Ref.EndCol; c++ {
			if !xlsxRangeIsCellEmpty(s.Cell(insertAbsRow, c)) {
				needShift = true
				break
			}
		}
		if !needShift {
			for _, m := range s.Merges {
				if xlsxRangesOverlap(m, appendRng) {
					needShift = true
					break
				}
			}
		}
		if !needShift {
			for ti, ot := range s.Tables {
				if ti != tblIdx && xlsxRangesOverlap(ot.Ref, appendRng) {
					needShift = true
					break
				}
			}
		}
	}
	if needShift {
		if err := s.shiftLocalRangeWithSkip(CellRange{StartRow: insertAbsRow, StartCol: tbl.Ref.StartCol, EndRow: insertAbsRow, EndCol: tbl.Ref.EndCol}, true, 1, tblIdx); err != nil {
			return err
		}
		tbl = &s.Tables[tblIdx]
	}
	newRef := tbl.Ref
	newRef.EndRow++
	if err := s.ResizeTable(tbl.Name, newRef); err != nil {
		return err
	}
	tbl = &s.Tables[tblIdx]
	nCols := tbl.Ref.EndCol - tbl.Ref.StartCol + 1
	refStyleRow := -1
	if dataRows > 0 {
		if insertAbsRow > dataStart {
			refStyleRow = insertAbsRow - 1
		} else if insertAbsRow+1 <= tbl.Ref.EndRow-totCnt {
			refStyleRow = insertAbsRow + 1
		}
	}
	for ci := 0; ci < nCols; ci++ {
		absCol := tbl.Ref.StartCol + ci
		if ci < len(values) && values[ci] != nil {
			s.SetCellValue(insertAbsRow, absCol, values[ci])
			if refStyleRow >= 0 {
				if st := s.Cell(refStyleRow, absCol).Style; st != nil {
					cur := s.Cell(insertAbsRow, absCol)
					if cur.Style == nil {
						s.SetCellStyle(insertAbsRow, absCol, st.Clone())
					}
				}
			}
		} else if ci < len(tbl.Columns) && strings.TrimSpace(tbl.Columns[ci].CalculatedColumnFormula) != "" {
			s.SetCellFormula(insertAbsRow, absCol, tbl.Columns[ci].CalculatedColumnFormula)
		} else {
			_ = s.ClearCellValue(insertAbsRow, absCol)
		}
	}
	return nil
}

// DeleteTableRow 删除指定结构化表格的零基数据行并上移下方表内数据与汇总行、同步收缩表范围
// 入参: tableName 目标结构化表格名称, dataRowIdx 待删除的零基数据行索引
// 返回: error 接收者为nil、表未找到或数据行越界错误
func (s *Sheet) DeleteTableRow(tableName string, dataRowIdx int) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	tblIdx := s.findTableIndexByName(tableName)
	if tblIdx < 0 {
		return fmt.Errorf("%w: table %q", ErrNotFound, tableName)
	}
	tbl := &s.Tables[tblIdx]
	hdrCnt := max(0, tbl.HeaderRowCount)
	totCnt := 0
	if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
		totCnt = tbl.TotalsRowCount
	}
	dataStart := tbl.Ref.StartRow + hdrCnt
	dataEnd := tbl.Ref.EndRow - totCnt
	dataRows := dataEnd - dataStart + 1
	if dataRows <= 0 || dataRowIdx < 0 || dataRowIdx >= dataRows {
		return fmt.Errorf("%w: table data row %d", ErrOutOfRange, dataRowIdx)
	}
	delAbsRow := dataStart + dataRowIdx
	if err := s.shiftLocalRangeWithSkip(CellRange{StartRow: delAbsRow, StartCol: tbl.Ref.StartCol, EndRow: delAbsRow, EndCol: tbl.Ref.EndCol}, true, -1, tblIdx); err != nil {
		return err
	}
	tbl = &s.Tables[tblIdx]
	newRef := tbl.Ref
	if newRef.EndRow > newRef.StartRow {
		newRef.EndRow--
	}
	return s.ResizeTable(tbl.Name, newRef)
}

// UpdateTableRow 按列名映射更新指定结构化表格零基数据行的对应单元格值（列名大小写不敏感）
// 入参: tableName 目标结构化表格名称, dataRowIdx 零基数据行索引, values 列名到新值的映射表
// 返回: error 接收者为nil、表未找到、数据行越界或列名未找到错误
func (s *Sheet) UpdateTableRow(tableName string, dataRowIdx int, values map[string]any) error {
	if s == nil {
		return fmt.Errorf("%w: sheet", ErrNilArgument)
	}
	tblIdx := s.findTableIndexByName(tableName)
	if tblIdx < 0 {
		return fmt.Errorf("%w: table %q", ErrNotFound, tableName)
	}
	tbl := &s.Tables[tblIdx]
	hdrCnt := max(0, tbl.HeaderRowCount)
	totCnt := 0
	if tbl.TotalsRowShown && tbl.TotalsRowCount > 0 {
		totCnt = tbl.TotalsRowCount
	}
	dataStart := tbl.Ref.StartRow + hdrCnt
	dataEnd := tbl.Ref.EndRow - totCnt
	dataRows := dataEnd - dataStart + 1
	if dataRows <= 0 || dataRowIdx < 0 || dataRowIdx >= dataRows {
		return fmt.Errorf("%w: table data row %d", ErrOutOfRange, dataRowIdx)
	}
	colMap := make(map[string]int, len(tbl.Columns))
	for ci, cd := range tbl.Columns {
		if nm := strings.ToLower(strings.TrimSpace(cd.Name)); nm != "" {
			colMap[nm] = tbl.Ref.StartCol + ci
		}
	}
	if len(colMap) == 0 && hdrCnt > 0 {
		for c := tbl.Ref.StartCol; c <= tbl.Ref.EndCol; c++ {
			hc := s.Cell(tbl.Ref.StartRow, c)
			nm := hc.Text
			if nm == "" {
				nm = hc.Raw
			}
			if k := strings.ToLower(strings.TrimSpace(nm)); k != "" {
				colMap[k] = c
			}
		}
	}
	absRow := dataStart + dataRowIdx
	for colName, val := range values {
		absCol, ok := colMap[strings.ToLower(strings.TrimSpace(colName))]
		if !ok {
			return fmt.Errorf("%w: table column %q", ErrNotFound, colName)
		}
		if val == nil {
			_ = s.ClearCellValue(absRow, absCol)
		} else {
			s.SetCellValue(absRow, absCol, val)
		}
	}
	return nil
}
