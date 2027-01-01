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
	"context"
	"fmt"
	"math"
	"path"
	"sort"
	"strconv"
	"strings"
	"time"
	"unicode"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// DOCX扩展命名空间、域标记与默认内边距常量
const (
	docxFieldSectionPagesToken = "{SECTIONPAGES}"
	docxFieldSectionToken      = "{SECTION}"
	docxFieldPageRefPrefix     = "{PAGEREF:"
	docxFieldStyleRefPrefix    = "{STYLEREF:"
	docxFieldIfPagePrefix      = "{IFPAGE:"
	docxFieldRefPrefix         = "{REF:"
	docxFieldNoteRefPrefix     = "{NOTEREF:"
	docxFieldDocVarPrefix      = "{DOCVARIABLE:"
	docxFieldDocPropPrefix     = "{DOCPROPERTY:"
	docxFieldTokenSuffix       = "}"
	docxDefaultBodyInsetLR     = 7.2
	docxDefaultBodyInsetTB     = 3.6
	docxDefaultFloatDistLR     = 9.0
	docxDefaultFloatDistTB     = 0.0
	docxFootnoteSepRatio       = 0.33
	docxFootnoteFontSize       = 9.0
	docxNSSVGBlip              = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
	docxSVGExtURI              = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
	docxMaxChicagoRepeat       = 64
	docxMaxTabLeaderCount      = 4096
	docxMaxFormulaDepSteps     = 65536
)

// 天干地支、中文大写数字、全角数字与Word边框线型权重映射表
var (
	docxHeavenlyStems      = [10]string{"甲", "乙", "丙", "丁", "戊", "己", "庚", "辛", "壬", "癸"}
	docxEarthlyBranches    = [12]string{"子", "丑", "寅", "卯", "辰", "巳", "午", "未", "申", "酉", "戌", "亥"}
	docxChineseLegalDigits = [10]string{"零", "壹", "贰", "叁", "肆", "伍", "陆", "柒", "捌", "玖"}
	docxChicagoSymbols     = [4]string{"*", "†", "‡", "§"}
	docxCardinalOnes       = [10]string{"Zero", "One", "Two", "Three", "Four", "Five", "Six", "Seven", "Eight", "Nine"}
	docxCardinalTeens      = [10]string{"Ten", "Eleven", "Twelve", "Thirteen", "Fourteen", "Fifteen", "Sixteen", "Seventeen", "Eighteen", "Nineteen"}
	docxCardinalTens       = [10]string{"", "", "Twenty", "Thirty", "Forty", "Fifty", "Sixty", "Seventy", "Eighty", "Ninety"}
	docxOrdinalOnes        = [10]string{"Zeroth", "First", "Second", "Third", "Fourth", "Fifth", "Sixth", "Seventh", "Eighth", "Ninth"}
	docxOrdinalTeens       = [10]string{"Tenth", "Eleventh", "Twelfth", "Thirteenth", "Fourteenth", "Fifteenth", "Sixteenth", "Seventeenth", "Eighteenth", "Nineteenth"}
	docxOrdinalTens        = [10]string{"", "", "Twentieth", "Thirtieth", "Fortieth", "Fiftieth", "Sixtieth", "Seventieth", "Eightieth", "Ninetieth"}
	docxRussianLower       = []rune("абвгдежзиклмнопрстуфхцчшщыэюя")
	docxRussianUpper       = []rune("АБВГДЕЖЗИКЛМНОПРСТУФХЦЧШЩЫЭЮЯ")
	docxAiueoHalf          = []rune("ｱｲｳｴｵｶｷｸｹｺｻｼｽｾｿﾀﾁﾂﾃﾄﾅﾆﾇﾈﾉﾊﾋﾌﾍﾎﾏﾐﾑﾒﾓﾔﾕﾖﾗﾘﾙﾚﾛﾜｦﾝ")
	docxAiueoFull          = []rune("アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン")
	docxIrohaHalf          = []rune("ｲﾛﾊﾆﾎﾍﾄﾁﾘﾇﾙｦﾜｶﾖﾀﾚｿﾂﾈﾅﾗﾑｳヰﾉｵｸﾔﾏｹﾌｺｴﾃｱｻｷﾕﾒﾐｼヱﾋﾓｾｽﾝ")
	docxIrohaFull          = []rune("イロハニホヘトチリヌルヲワカヨタレソツネナラムウヰノオクヤマケフコエテアサキユメミシヱヒモセスン")
	docxGanada             = []rune("가나다라마바사아자차카타파하")
	docxChosung            = []rune("ㄱㄴㄷㄹㅁㅂㅅㅇㅈㅊㅋㅌㅍㅎ")
	docxBorderStyleWeight  = map[string]int{
		"nil":                    0,
		"none":                   0,
		"single":                 10,
		"dotted":                 12,
		"dashsmallgap":           14,
		"dashed":                 16,
		"dotdash":                18,
		"dotdotdash":             20,
		"dashdotstroked":         22,
		"thick":                  25,
		"wave":                   28,
		"double":                 30,
		"doublewave":             32,
		"thinthicksmallgap":      34,
		"thickthinsmallgap":      35,
		"thinthickmediumgap":     36,
		"thickthinmediumgap":     37,
		"thinthicklargegap":      38,
		"thickthinlargegap":      39,
		"triple":                 40,
		"thinthickthinsmallgap":  42,
		"thinthickthinmediumgap": 44,
		"thinthickthinlargegap":  46,
		"threedemboss":           48,
		"threedengrave":          49,
		"outset":                 50,
		"inset":                  51,
	}
	docxBorderLineCount = map[string]int{
		"double":                 3,
		"doublewave":             3,
		"thinthicksmallgap":      3,
		"thickthinsmallgap":      3,
		"thinthickmediumgap":     3,
		"thickthinmediumgap":     3,
		"thinthicklargegap":      3,
		"thickthinlargegap":      3,
		"triple":                 5,
		"thinthickthinsmallgap":  5,
		"thinthickthinmediumgap": 5,
		"thinthickthinlargegap":  5,
	}
)

// docxDMLStyleRef 保存<wps:style>中的填充、描边、字体与效果主题样式引用
type docxDMLStyleRef struct {
	fillIdx   int
	fillColor dmlColorSpec
	hasFill   bool
	lnIdx     int
	lnColor   dmlColorSpec
	hasLn     bool
	fontColor dmlColorSpec
	hasFont   bool
	effIdx    int
	effColor  dmlColorSpec
	hasEff    bool
}

// docxDMLBodyPr 保存<wps:bodyPr>文本框内边距、垂直对齐、竖排、换行、艺术字弯曲与自动缩放属性
type docxDMLBodyPr struct {
	inset           [4]float64
	hasInset        [4]bool
	anchor          string
	vert            string
	wrap            string
	autoFit         string
	fontScale       float64
	lnSpcReduction  float64
	textWarp        string
	textWarpAdjusts map[string]float64
}

// docxDrawingItem 封装单个DrawingML解析产出的图片、形状、图表或SmartArt对象
type docxDrawingItem struct {
	image    *WordImage
	shape    *WordShape
	chart    *WordChart
	smartArt *WordSmartArt
}

// docxFieldParsed 保存Word域指令解析后的指令名、主参数、参数引号标记与开关映射
type docxFieldParsed struct {
	cmd            string
	args           []string
	argQuoted      []bool
	switches       map[string]string
	formatSwitches []string
}

// docxFormulaCellRange 表示公式依赖扫描提取的表格单元格矩形坐标闭区间[r0..r1,c0..c1]
type docxFormulaCellRange struct {
	r0 int
	r1 int
	c0 int
	c1 int
}

// docxFormulaNode 表示全文档公式依赖图中的单个表格或正文公式求值节点
type docxFormulaNode struct {
	tblIdx     int
	row        int
	col        int
	run        *WordRun
	expr       string
	numFmt     string
	textFmt    string
	bookmarks  []string
	cellDeps   [][2]int
	cellRanges []docxFormulaCellRange
	varDeps    []string
}

// docxFormulaGridCtx 传递动态域求值时所属表格的真实文本网格与单元格坐标
type docxFormulaGridCtx struct {
	grid [][]string
	row  int
	col  int
}

// docxMCSupports 判断DOCX解析器对mc:Choice所需命名空间URI的支持能力
// 入参: prefix 命名空间前缀, uri 命名空间URI
// 返回: bool 是否支持该命名空间
func docxMCSupports(prefix, uri string) bool {
	if uri != "" {
		return mceIsUnderstoodNS(uri, nil)
	}
	switch strings.ToLower(prefix) {
	case "w", "w14", "w15", "w16", "w16se", "w16cid", "w16cex", "wp", "wp14", "wps", "wpg", "wpc", "a", "a14", "a15", "a16", "asvg", "pic", "c", "c14", "c15", "c16", "cx", "cx1", "dgm", "m", "v", "o", "w10":
		return true
	}
	return false
}

// docxScanAlternateContent 按ECMA-376 Part 3 MCE规范单遍协商<mc:AlternateContent>并限制嵌套深度以防指数退化与栈溢出
// 入参: sc XML扫描器, onBranch 分支处理回调
// 返回: bool 是否成功产出有效内容
func docxScanAlternateContent(sc *xmlScanner, onBranch func(branchSc *xmlScanner) bool) bool {
	if sc == nil || sc.kind != xmlStart {
		return false
	}
	if sc.maxDepth >= 0 {
		limit := sc.maxDepth
		if limit == 0 {
			limit = docxMaxParseDepth
		}
		if sc.depth > limit {
			sc.skipElement()
			return false
		}
	}
	produced := false
	sc.scanAlternateContent(docxMCSupports, func(bSc *xmlScanner) {
		if onBranch != nil && onBranch(bSc) {
			produced = true
		}
	})
	return produced
}

// docxFormatNumberExt 按ECMA-376完整编号格式规范将非负整数格式化为目标文本
// 入参: numFmt 编号格式标识, n 待格式化整数
// 返回: string 格式化后的编号文本
func docxFormatNumberExt(numFmt string, n int) string {
	if n < 0 {
		n = 0
	}
	switch numFmt {
	case "none":
		return ""
	case "decimal", "":
		return strconv.Itoa(n)
	case "decimalZero":
		if n < 10 {
			return "0" + strconv.Itoa(n)
		}
		return strconv.Itoa(n)
	case "lowerLetter":
		return docxFormatLetters(n, false)
	case "upperLetter":
		return docxFormatLetters(n, true)
	case "lowerRoman":
		return strings.ToLower(docxFormatRoman(n))
	case "upperRoman":
		return docxFormatRoman(n)
	case "chineseCounting", "chineseCountingThousand", "taiwaneseCounting", "taiwaneseCountingThousand", "japaneseCounting", "japaneseDigitalTenThousand":
		return docxFormatChineseCountingExt(n)
	case "chineseLegalSimplified":
		return docxFormatChineseLegal(n)
	case "ideographTraditional":
		if n >= 1 {
			return docxHeavenlyStems[(n-1)%10]
		}
		return strconv.Itoa(n)
	case "ideographZodiac":
		if n >= 1 {
			return docxEarthlyBranches[(n-1)%12]
		}
		return strconv.Itoa(n)
	case "decimalEnclosedCircle", "decimalEnclosedCircleChinese":
		if n >= 1 && n <= 20 {
			return string(rune(0x2460 + n - 1))
		}
		if n >= 21 && n <= 35 {
			return string(rune(0x3251 + n - 21))
		}
		if n >= 36 && n <= 50 {
			return string(rune(0x32B1 + n - 36))
		}
		return strconv.Itoa(n)
	case "decimalEnclosedParen":
		if n >= 1 && n <= 20 {
			return string(rune(0x2474 + n - 1))
		}
		return "(" + strconv.Itoa(n) + ")"
	case "decimalEnclosedFullstop":
		if n >= 1 && n <= 20 {
			return string(rune(0x2488 + n - 1))
		}
		return strconv.Itoa(n) + "."
	case "ideographEnclosedCircle":
		if n >= 1 && n <= 10 {
			return string(rune(0x3280 + n - 1))
		}
		return docxFormatChineseCountingExt(n)
	case "decimalFullWidth", "decimalFullWidth2":
		return docxFormatFullWidthDigits(n)
	case "ordinal":
		return docxFormatOrdinal(n)
	case "cardinalText":
		return docxFormatCardinalText(n)
	case "ordinalText":
		return docxFormatOrdinalText(n)
	case "chicago":
		return docxFormatChicago(n)
	case "bullet":
		return "•"
	case "russianLower":
		if n >= 1 {
			return string(docxRussianLower[(n-1)%len(docxRussianLower)])
		}
		return strconv.Itoa(n)
	case "russianUpper":
		if n >= 1 {
			return string(docxRussianUpper[(n-1)%len(docxRussianUpper)])
		}
		return strconv.Itoa(n)
	case "aiueo":
		if n >= 1 {
			return string(docxAiueoHalf[(n-1)%len(docxAiueoHalf)])
		}
		return strconv.Itoa(n)
	case "aiueoFullWidth":
		if n >= 1 {
			return string(docxAiueoFull[(n-1)%len(docxAiueoFull)])
		}
		return strconv.Itoa(n)
	case "iroha":
		if n >= 1 {
			return string(docxIrohaHalf[(n-1)%len(docxIrohaHalf)])
		}
		return strconv.Itoa(n)
	case "irohaFullWidth":
		if n >= 1 {
			return string(docxIrohaFull[(n-1)%len(docxIrohaFull)])
		}
		return strconv.Itoa(n)
	case "ganada":
		if n >= 1 {
			return string(docxGanada[(n-1)%len(docxGanada)])
		}
		return strconv.Itoa(n)
	case "chosung":
		if n >= 1 {
			return string(docxChosung[(n-1)%len(docxChosung)])
		}
		return strconv.Itoa(n)
	case "hex":
		return strings.ToUpper(strconv.FormatInt(int64(n), 16))
	case "arabicDash", "ArabicDash", "arabicdash", "numberInDash":
		return "- " + strconv.Itoa(n) + " -"
	case "dbnum1", "DBNum1", "DBNUM1", "chinesenum1", "CHINESENUM1":
		return docxFormatChineseDigits(strconv.Itoa(n))
	case "dbnum2", "DBNum2", "DBNUM2", "chinesenum2", "CHINESENUM2":
		return docxFormatChineseLegal(n)
	case "dbnum3", "DBNum3", "DBNUM3":
		return docxFormatFullWidthDigits(n)
	case "chinesenum3", "CHINESENUM3":
		return docxFormatChineseCountingExt(n)
	case "gb1", "GB1":
		if n >= 1 && n <= 20 {
			return string(rune(0x2488 + n - 1))
		}
		return strconv.Itoa(n) + "."
	case "gb2", "GB2":
		if n >= 1 && n <= 20 {
			return string(rune(0x2474 + n - 1))
		}
		return "(" + strconv.Itoa(n) + ")"
	case "gb3", "GB3":
		if n >= 1 && n <= 20 {
			return string(rune(0x2460 + n - 1))
		}
		return strconv.Itoa(n)
	case "gb4", "GB4":
		if n >= 1 && n <= 10 {
			return string(rune(0x3220 + n - 1))
		}
		return "(" + docxFormatChineseCountingExt(n) + ")"
	case "zodiac1", "Zodiac1":
		if n >= 1 {
			return docxHeavenlyStems[(n-1)%10]
		}
		return strconv.Itoa(n)
	case "zodiac2", "Zodiac2":
		if n >= 1 {
			return docxEarthlyBranches[(n-1)%12]
		}
		return strconv.Itoa(n)
	case "zodiac3", "Zodiac3":
		if n >= 1 {
			return docxHeavenlyStems[(n-1)%10] + docxEarthlyBranches[(n-1)%12]
		}
		return strconv.Itoa(n)
	}
	return strconv.Itoa(n)
}

// docxFormatCardinalText 将非负整数格式化为英文基数词文本（One/Twenty-One等）
// 入参: n 待格式化整数
// 返回: string 英文基数词文本
func docxFormatCardinalText(n int) string {
	if n < 0 {
		return strconv.Itoa(n)
	}
	if n < 10 {
		return docxCardinalOnes[n]
	}
	if n < 20 {
		return docxCardinalTeens[n-10]
	}
	if n < 100 {
		t, u := n/10, n%10
		if u == 0 {
			return docxCardinalTens[t]
		}
		return docxCardinalTens[t] + "-" + strings.ToLower(docxCardinalOnes[u])
	}
	if n < 1000 {
		h, rem := n/100, n%100
		if rem == 0 {
			return docxCardinalOnes[h] + " hundred"
		}
		return docxCardinalOnes[h] + " hundred " + strings.ToLower(docxFormatCardinalText(rem))
	}
	if n < 1000000 {
		th, rem := n/1000, n%1000
		if rem == 0 {
			return docxFormatCardinalText(th) + " thousand"
		}
		return docxFormatCardinalText(th) + " thousand " + strings.ToLower(docxFormatCardinalText(rem))
	}
	return strconv.Itoa(n)
}

// docxFormatOrdinalText 将非负整数格式化为英文序数词文本（First/Twenty-First等）
// 入参: n 待格式化整数
// 返回: string 英文序数词文本
func docxFormatOrdinalText(n int) string {
	if n < 0 {
		return strconv.Itoa(n)
	}
	if n < 10 {
		return docxOrdinalOnes[n]
	}
	if n < 20 {
		return docxOrdinalTeens[n-10]
	}
	if n < 100 {
		t, u := n/10, n%10
		if u == 0 {
			return docxOrdinalTens[t]
		}
		return docxCardinalTens[t] + "-" + strings.ToLower(docxOrdinalOnes[u])
	}
	if n < 1000 {
		h, rem := n/100, n%100
		if rem == 0 {
			return docxCardinalOnes[h] + " hundredth"
		}
		return docxCardinalOnes[h] + " hundred " + strings.ToLower(docxFormatOrdinalText(rem))
	}
	return docxFormatOrdinal(n)
}

// docxFormatChicago 将正整数格式化为芝加哥手册脚注符号序列（*, †, ‡, 分节符号, **, ††…）
// 入参: n 待格式化正整数
// 返回: string 芝加哥脚注符号文本
func docxFormatChicago(n int) string {
	if n <= 0 {
		return ""
	}
	sym := docxChicagoSymbols[(n-1)%len(docxChicagoSymbols)]
	rep := (n-1)/len(docxChicagoSymbols) + 1
	if rep > docxMaxChicagoRepeat {
		rep = docxMaxChicagoRepeat
	}
	return strings.Repeat(sym, rep)
}

// docxIsDynamicFieldToken 判断文本是否属于内部动态域占位令牌
// 入参: text 待判断字符串
// 返回: bool 是否为动态域占位令牌
func docxIsDynamicFieldToken(text string) bool {
	return text == docxFieldPageToken ||
		text == docxFieldNumPagesToken ||
		text == docxFieldNumWordsToken ||
		text == docxFieldNumCharsToken ||
		text == docxFieldSectionPagesToken ||
		text == docxFieldSectionToken ||
		strings.HasPrefix(text, docxFieldPageRefPrefix) ||
		strings.HasPrefix(text, docxFieldStyleRefPrefix) ||
		strings.HasPrefix(text, docxFieldIfPagePrefix) ||
		strings.HasPrefix(text, docxFieldRefPrefix) ||
		strings.HasPrefix(text, docxFieldNoteRefPrefix) ||
		strings.HasPrefix(text, docxFieldDocVarPrefix) ||
		strings.HasPrefix(text, docxFieldDocPropPrefix) ||
		strings.HasPrefix(text, docxFieldComparePrefix) ||
		strings.HasPrefix(text, docxFieldAutoTextPrefix) ||
		strings.HasPrefix(text, "{{__DOCX_")
}

// docxFormatChineseCountingExt 将整数格式化为支持万亿级的简体中文数字
// 入参: n 待格式化整数
// 返回: string 简体中文数字文本
func docxFormatChineseCountingExt(n int) string {
	if n < 10000 {
		return docxFormatChineseNumber(n)
	}
	if n >= 100000000 {
		yi := n / 100000000
		rem := n % 100000000
		if rem == 0 {
			return docxFormatChineseCountingExt(yi) + "亿"
		}
		if rem < 10000000 {
			return docxFormatChineseCountingExt(yi) + "亿零" + docxFormatChineseCountingExt(rem)
		}
		return docxFormatChineseCountingExt(yi) + "亿" + docxFormatChineseCountingExt(rem)
	}
	wan := n / 10000
	rem := n % 10000
	if rem == 0 {
		return docxFormatChineseNumber(wan) + "万"
	}
	if rem < 1000 {
		return docxFormatChineseNumber(wan) + "万零" + docxFormatChineseNumber(rem)
	}
	return docxFormatChineseNumber(wan) + "万" + docxFormatChineseNumber(rem)
}

// docxFormatChineseLegal 将整数格式化为中文财务大写数字（壹贰叁肆…）
// 入参: n 待格式化整数
// 返回: string 中文财务大写数字文本
func docxFormatChineseLegal(n int) string {
	if n <= 0 {
		return docxChineseLegalDigits[0]
	}
	if n < 10 {
		return docxChineseLegalDigits[n]
	}
	if n >= 10000 {
		wan := n / 10000
		rem := n % 10000
		if rem == 0 {
			return docxFormatChineseLegal(wan) + "万"
		}
		if rem < 1000 {
			return docxFormatChineseLegal(wan) + "万零" + docxFormatChineseLegal(rem)
		}
		return docxFormatChineseLegal(wan) + "万" + docxFormatChineseLegal(rem)
	}
	units := [4]string{"", "拾", "佰", "仟"}
	var d [4]int
	d[3] = n / 1000
	d[2] = (n / 100) % 10
	d[1] = (n / 10) % 10
	d[0] = n % 10
	var sb strings.Builder
	needZero := false
	started := false
	for i := 3; i >= 0; i-- {
		v := d[i]
		if v == 0 {
			if started {
				needZero = true
			}
			continue
		}
		if needZero {
			sb.WriteString("零")
			needZero = false
		}
		sb.WriteString(docxChineseLegalDigits[v])
		sb.WriteString(units[i])
		started = true
	}
	return sb.String()
}

// docxFormatFullWidthDigits 将整数格式化为全角阿拉伯数字字符串
// 入参: n 待格式化整数
// 返回: string 全角数字文本
func docxFormatFullWidthDigits(n int) string {
	s := strconv.Itoa(n)
	var sb strings.Builder
	for _, r := range s {
		if r >= '0' && r <= '9' {
			sb.WriteRune(rune(0xFF10 + (r - '0')))
		} else {
			sb.WriteRune(r)
		}
	}
	return sb.String()
}

// docxFormatOrdinal 将正整数格式化为英文序数词（1st/2nd/3rd/4th）
// 入参: n 待格式化正整数
// 返回: string 英文序数词文本
func docxFormatOrdinal(n int) string {
	s := strconv.Itoa(n)
	mod100 := n % 100
	if mod100 >= 11 && mod100 <= 13 {
		return s + "th"
	}
	switch n % 10 {
	case 1:
		return s + "st"
	case 2:
		return s + "nd"
	case 3:
		return s + "rd"
	default:
		return s + "th"
	}
}

// docxNormalizeUnderlineStyle 将Word下划线线型值规范化为全部17种标准UnderlineStyle枚举标识
// 入参: raw 原始下划线线型属性值
// 返回: string 规范化线型标识, bool 是否启用下划线
func docxNormalizeUnderlineStyle(raw string) (string, bool) {
	v := strings.ToLower(strings.TrimSpace(raw))
	if v == "" || v == "none" || v == "0" || v == "false" {
		return "", false
	}
	switch v {
	case "single", "1", "true":
		return "single", true
	case "words":
		return "words", true
	case "double":
		return "double", true
	case "thick":
		return "thick", true
	case "dotted":
		return "dotted", true
	case "dottedheavy":
		return "dottedHeavy", true
	case "dash", "dashed":
		return "dash", true
	case "dashedheavy":
		return "dashedHeavy", true
	case "dashlong":
		return "dashLong", true
	case "dashlongheavy":
		return "dashLongHeavy", true
	case "dotdash":
		return "dotDash", true
	case "dashdotheavy":
		return "dashDotHeavy", true
	case "dotdotdash":
		return "dotDotDash", true
	case "dashdotdotheavy":
		return "dashDotDotHeavy", true
	case "wave", "wavy":
		return "wave", true
	case "wavyheavy":
		return "wavyHeavy", true
	case "wavydouble":
		return "wavyDouble", true
	default:
		return "single", true
	}
}

// docxParseBorderExt 解析Word20+种线型边框与艺术型页面边框并保留原始样式名、复合线型与冲突仲裁权重
// 入参: sc 边框元素XML扫描器, theme 文档主题数据
// 返回: docxBorderSpec 解析后的边框规格
func docxParseBorderExt(sc *xmlScanner, theme *themeData) docxBorderSpec {
	rawVal := strings.TrimSpace(sc.attrValue("val"))
	val := strings.ToLower(rawVal)
	artAttr := strings.TrimSpace(sc.attrValue("art"))
	if val == "" || val == "nil" {
		return docxBorderSpec{set: true, none: true, isNil: true, style: val}
	}
	if val == "none" && artAttr == "" {
		return docxBorderSpec{set: true, none: true, isNil: false, style: val}
	}
	rawSzVal := 0.0
	szPt := 0.5
	if sz, ok := parseFloatBytes(attrOrEmpty(sc, "sz")); ok && sz > 0 {
		rawSzVal = sz
		szPt = math.Max(sz/8.0, 0.25)
	}
	spacePt := 0.0
	if sp, ok := parseFloatBytes(attrOrEmpty(sc, "space")); ok && sp > 0 {
		spacePt = sp
	}
	shadow := parseXMLBoolAttr(sc.attrValue("shadow"))
	clr, ok := docxResolveWordColor(sc.attrValue("color"), sc.attrValue("themeColor"), sc.attrValue("themeTint"), sc.attrValue("themeShade"), theme)
	if !ok {
		clr = gfxgo.Black
	}
	artName := artAttr
	artSz := 0.0
	if artName == "" {
		if _, isKnown := docxBorderStyleWeight[val]; !isKnown && val != "wave" && val != "doublewave" {
			artName = rawVal
		}
	}
	if artName != "" {
		if rawSzVal > 0 {
			artSz = math.Max(1.0, math.Min(rawSzVal, 31.0))
		} else {
			artSz = 12.0
		}
	}
	var dash []float64
	compound := ""
	effW := szPt
	switch val {
	case "dotted":
		dash = []float64{math.Max(szPt, 1.0), math.Max(szPt*1.5, 1.5)}
	case "dashed":
		dash = []float64{math.Max(szPt*4, 3.0), math.Max(szPt*2.5, 2.0)}
	case "dashsmallgap":
		dash = []float64{math.Max(szPt*4, 3.0), math.Max(szPt*1.2, 1.2)}
	case "dotdash", "dashdotstroked":
		dash = []float64{math.Max(szPt*4, 3.0), math.Max(szPt*2, 1.5), math.Max(szPt, 1.0), math.Max(szPt*2, 1.5)}
	case "dotdotdash":
		dash = []float64{math.Max(szPt*4, 3.0), math.Max(szPt*2, 1.5), math.Max(szPt, 1.0), math.Max(szPt*2, 1.5), math.Max(szPt, 1.0), math.Max(szPt*2, 1.5)}
	case "double":
		compound = "dbl"
		effW = math.Max(szPt*2.2, 1.8)
	case "triple":
		compound = "tri"
		effW = math.Max(szPt*3.0, 2.4)
	case "thick":
		effW = math.Max(szPt*1.5, 1.5)
	case "thickthinsmallgap", "thickthinmediumgap", "thickthinlargegap":
		compound = "thickThin"
		effW = math.Max(szPt*2.2, 2.0)
	case "thinthicksmallgap", "thinthickmediumgap", "thinthicklargegap":
		compound = "thinThick"
		effW = math.Max(szPt*2.2, 2.0)
	case "thinthickthinsmallgap", "thinthickthinmediumgap", "thinthickthinlargegap":
		compound = "tri"
		effW = math.Max(szPt*3.0, 2.6)
	case "threedemboss", "outset":
		compound = "thinThick"
		effW = math.Max(szPt*1.8, 1.6)
	case "threedengrave", "inset":
		compound = "thickThin"
		effW = math.Max(szPt*1.8, 1.6)
	}
	return docxBorderSpec{
		set:     true,
		shadow:  shadow,
		style:   rawVal,
		art:     artName,
		artSize: artSz,
		space:   spacePt,
		rawSz:   szPt,
		stroke: &SceneStroke{
			Paint:      SolidScenePaint(clr),
			Width:      effW,
			Cap:        gfxgo.CapButt,
			Join:       gfxgo.JoinMiter,
			MiterLimit: 4.0,
			Dash:       dash,
			Compound:   compound,
		},
	}
}

// docxBorderScore 按ECMA-376规范17.4.40计算单个边框在共享边冲突仲裁中的综合权重
// 入参: b 边框规格
// 返回: int 可见标志, float64 有效线宽, int 线型权重, float64 颜色暗度
func docxBorderScore(b docxBorderSpec) (int, float64, int, float64) {
	if !b.set || b.none || b.isNil || b.stroke == nil {
		return 0, 0, 0, 0
	}
	low := strings.ToLower(strings.TrimSpace(b.style))
	if low == "none" || low == "nil" {
		return 0, 0, 0, 0
	}
	lines := docxBorderLineCount[low]
	if lines <= 0 {
		lines = 1
	}
	weight, ok := docxBorderStyleWeight[low]
	if !ok {
		weight = 10
	}
	w := b.rawSz
	if w <= 0 {
		w = b.stroke.Width
	}
	effW := w * float64(lines)
	darkness := 1.0
	if b.stroke.Paint.Kind == ScenePaintSolid {
		c := b.stroke.Paint.Color
		lum := 0.2126*float64(c.R) + 0.7152*float64(c.G) + 0.0722*float64(c.B)
		darkness = 1.0 - lum
	}
	return 1, effW, weight, darkness
}

// docxBorderColorMetrics 按ECMA-376规范17.4.40计算边框颜色的8位亮度(R+2G+B)、饱和度与RGB通道分量
// 入参: b 边框规格
// 返回: int 亮度值(越小越暗), int 饱和度(max-min), int 红色通道, int 绿色通道, int 蓝色通道
func docxBorderColorMetrics(b docxBorderSpec) (int, int, int, int, int) {
	if b.stroke == nil || b.stroke.Paint.Kind != ScenePaintSolid {
		return 0, 0, 0, 0, 0
	}
	c := b.stroke.Paint.Color
	r := int(math.Round(clamp01(float64(c.R)) * 255.0))
	g := int(math.Round(clamp01(float64(c.G)) * 255.0))
	bl := int(math.Round(clamp01(float64(c.B)) * 255.0))
	lum := r + 2*g + bl
	maxC := max(r, max(g, bl))
	minC := min(r, min(g, bl))
	return lum, maxC - minC, r, g, bl
}

// docxResolveBorderConflict 按ECMA-376规范17.4.40规则在两条相邻共享边框间仲裁胜者（含亮度R+2G+B、饱和度、RGB通道与方位胜者）
// 入参: a 候选边框A（上或左方位）, b 候选边框B（下或右方位）
// 返回: docxBorderSpec 仲裁胜出的边框规格
func docxResolveBorderConflict(a, b docxBorderSpec) docxBorderSpec {
	if a.fromCell && a.none && !a.isNil && !b.fromCell {
		return docxBorderSpec{set: true, none: true, style: "none"}
	}
	if b.fromCell && b.none && !b.isNil && !a.fromCell {
		return docxBorderSpec{set: true, none: true, style: "none"}
	}
	va, wa, sa, _ := docxBorderScore(a)
	vb, wb, sb, _ := docxBorderScore(b)
	if va != vb {
		if va > vb {
			return a
		}
		return b
	}
	if va == 0 {
		return docxBorderSpec{}
	}
	if math.Abs(wa-wb) > 0.05 {
		if wa > wb {
			return a
		}
		return b
	}
	if sa != sb {
		if sa > sb {
			return a
		}
		return b
	}
	lumA, satA, rA, gA, bA := docxBorderColorMetrics(a)
	lumB, satB, rB, gB, bB := docxBorderColorMetrics(b)
	if lumA != lumB {
		if lumA < lumB {
			return a
		}
		return b
	}
	if satA != satB {
		if satA > satB {
			return a
		}
		return b
	}
	if bA != bB {
		if bA > bB {
			return a
		}
		return b
	}
	if gA != gB {
		if gA > gB {
			return a
		}
		return b
	}
	if rA != rB {
		if rA > rB {
			return a
		}
		return b
	}
	return a
}

// docxEmitArtBorderMotif 向PathBuilder追加单个高频艺术边框矢量图元（星星/心形/树叶/圆点/锯齿/扇贝/方格/复古双环/菱形）
// 入参: pb 矢量路径构建器, low 艺术边框小写名, cx 中心X, cy 中心Y, ux 边方向单位X, uy 边方向单位Y, nx 法向单位X, ny 法向单位Y, r 图元半径pt
func docxEmitArtBorderMotif(pb *gfxgo.PathBuilder, low string, cx, cy, ux, uy, nx, ny, r float64) {
	switch {
	case strings.Contains(low, "star") || strings.Contains(low, "sun"):
		for k := 0; k < 10; k++ {
			ang := float64(k)*math.Pi/5.0 - math.Pi*0.5
			rad := r
			if k%2 == 1 {
				rad = r * 0.45
			}
			px := cx + math.Cos(ang)*rad
			py := cy + math.Sin(ang)*rad
			if k == 0 {
				pb.MoveTo(gfxgo.Pt(px, py))
			} else {
				pb.LineTo(gfxgo.Pt(px, py))
			}
		}
		pb.Close()
	case strings.Contains(low, "heart"):
		pb.MoveTo(gfxgo.Pt(cx, cy+r*0.85))
		pb.CubicTo(gfxgo.Pt(cx-r*1.1, cy+r*0.1), gfxgo.Pt(cx-r*1.0, cy-r*0.85), gfxgo.Pt(cx, cy-r*0.3))
		pb.CubicTo(gfxgo.Pt(cx+r*1.0, cy-r*0.85), gfxgo.Pt(cx+r*1.1, cy+r*0.1), gfxgo.Pt(cx, cy+r*0.85))
		pb.Close()
	case strings.Contains(low, "tree") || strings.Contains(low, "pine") || strings.Contains(low, "leaf") || strings.Contains(low, "flower"):
		pb.MoveTo(gfxgo.Pt(cx-nx*r, cy-ny*r))
		pb.LineTo(gfxgo.Pt(cx+ux*r*0.85+nx*r*0.5, cy+uy*r*0.85+ny*r*0.5))
		pb.LineTo(gfxgo.Pt(cx+nx*r*0.9, cy+ny*r*0.9))
		pb.LineTo(gfxgo.Pt(cx-ux*r*0.85+nx*r*0.5, cy-uy*r*0.85+ny*r*0.5))
		pb.Close()
	case strings.Contains(low, "zigzag") || strings.Contains(low, "sawtooth") || strings.Contains(low, "triangle"):
		pb.MoveTo(gfxgo.Pt(cx-ux*r, cy-uy*r))
		pb.LineTo(gfxgo.Pt(cx+nx*r, cy+ny*r))
		pb.LineTo(gfxgo.Pt(cx+ux*r, cy+uy*r))
		pb.LineTo(gfxgo.Pt(cx-nx*r*0.4, cy-ny*r*0.4))
		pb.Close()
	case strings.Contains(low, "scallop") || strings.Contains(low, "wave") || strings.Contains(low, "circle") || strings.Contains(low, "dot") || strings.Contains(low, "ball") || strings.Contains(low, "apple"):
		addEllipseArcRad(pb, cx, cy, r, r, 0, 2*math.Pi, true)
		pb.Close()
	case strings.Contains(low, "checkered") || strings.Contains(low, "square") || strings.Contains(low, "tribal") || strings.Contains(low, "classic"):
		pb.MoveTo(gfxgo.Pt(cx-ux*r*0.8-nx*r*0.8, cy-uy*r*0.8-ny*r*0.8))
		pb.LineTo(gfxgo.Pt(cx+ux*r*0.8-nx*r*0.8, cy+uy*r*0.8-ny*r*0.8))
		pb.LineTo(gfxgo.Pt(cx+ux*r*0.8+nx*r*0.8, cy+uy*r*0.8+ny*r*0.8))
		pb.LineTo(gfxgo.Pt(cx-ux*r*0.8+nx*r*0.8, cy-uy*r*0.8+ny*r*0.8))
		pb.Close()
	default:
		pb.MoveTo(gfxgo.Pt(cx+ux*r, cy+uy*r))
		pb.LineTo(gfxgo.Pt(cx+nx*r, cy+ny*r))
		pb.LineTo(gfxgo.Pt(cx-ux*r, cy-uy*r))
		pb.LineTo(gfxgo.Pt(cx-nx*r, cy-ny*r))
		pb.Close()
	}
}

// docxEmitArtBorderElements 绘制Word艺术型页面边框的平铺装饰矢量图元序列
// 入参: x0 起点X, y0 起点Y, x1 终点X, y1 终点Y, st 边框颜色描边, artName 艺术边框名称, artSize 装饰单元尺寸pt
// 返回: []SceneElement 艺术边框场景元素切片
func docxEmitArtBorderElements(x0, y0, x1, y1 float64, st *SceneStroke, artName string, artSize float64) []SceneElement {
	dx, dy := x1-x0, y1-y0
	length := math.Hypot(dx, dy)
	if length <= 1e-4 {
		return nil
	}
	clr := gfxgo.Black
	if st != nil && st.Paint.Kind == ScenePaintSolid {
		clr = st.Paint.Color
	}
	unit := artSize
	if unit < 4.0 {
		unit = 8.0
	}
	if unit > 31.0 {
		unit = 31.0
	}
	ux, uy := dx/length, dy/length
	nx, ny := -uy, ux
	step := unit * 1.15
	count := int(math.Floor(length / step))
	if count < 1 {
		count = 1
	}
	actualStep := length / float64(count)
	r := unit * 0.38
	low := strings.ToLower(strings.TrimSpace(artName))
	var pb gfxgo.PathBuilder
	for i := 0; i < count; i++ {
		t := (float64(i) + 0.5) * actualStep
		cx, cy := x0+ux*t, y0+uy*t
		docxEmitArtBorderMotif(&pb, low, cx, cy, ux, uy, nx, ny, r)
	}
	out := []SceneElement{{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     pb.Build(),
			Fill:     SolidScenePaint(clr),
			FillRule: gfxgo.FillNonZero,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		},
	}}
	frameOff := unit * 0.48
	thin := &SceneStroke{Paint: SolidScenePaint(clr), Width: 0.5, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter}
	out = append(out,
		SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: docxLinePath(x0+nx*frameOff, y0+ny*frameOff, x1+nx*frameOff, y1+ny*frameOff), Stroke: thin, Matrix: gfxgo.Identity(), Opacity: 1}},
		SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: docxLinePath(x0-nx*frameOff, y0-ny*frameOff, x1-nx*frameOff, y1-ny*frameOff), Stroke: thin, Matrix: gfxgo.Identity(), Opacity: 1}},
	)
	return out
}

// docxEmitArtCornerElement 绘制艺术边框四角衔接装饰图元
// 入参: cx 角点X, cy 角点Y, st 边框描边颜色, artName 艺术边框名称, artSize 艺术单元尺寸pt
// 返回: []SceneElement 角点装饰图元切片
func docxEmitArtCornerElement(cx, cy float64, st *SceneStroke, artName string, artSize float64) []SceneElement {
	clr := gfxgo.Black
	if st != nil && st.Paint.Kind == ScenePaintSolid {
		clr = st.Paint.Color
	}
	unit := math.Max(4.0, math.Min(artSize, 31.0))
	r := unit * 0.44
	var pb gfxgo.PathBuilder
	docxEmitArtBorderMotif(&pb, strings.ToLower(strings.TrimSpace(artName)), cx, cy, 1, 0, 0, 1, r)
	return []SceneElement{{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:     pb.Build(),
			Fill:     SolidScenePaint(clr),
			FillRule: gfxgo.FillNonZero,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
		},
	}}
}

// docxWaveLinePath 构造两点之间的正弦波浪线矢量路径
// 入参: x0 起点X坐标, y0 起点Y坐标, x1 终点X坐标, y1 终点Y坐标, amp 振幅, step 半周期步长
// 返回: gfxgo.Path 波浪线矢量路径
func docxWaveLinePath(x0, y0, x1, y1, amp, step float64) gfxgo.Path {
	dx, dy := x1-x0, y1-y0
	length := math.Hypot(dx, dy)
	if length <= 1e-4 {
		return docxLinePath(x0, y0, x1, y1)
	}
	ux, uy := dx/length, dy/length
	nx, ny := -uy, ux
	if step < 2.0 {
		step = 2.0
	}
	var pb gfxgo.PathBuilder
	pb.MoveTo(gfxgo.Pt(x0, y0))
	sign := 1.0
	for t := 0.0; t < length; t += step {
		nt := math.Min(t+step, length)
		mt := 0.5 * (t + nt)
		cx := x0 + ux*mt + nx*sign*amp
		cy := y0 + uy*mt + ny*sign*amp
		ex := x0 + ux*nt
		ey := y0 + uy*nt
		pb.QuadTo(gfxgo.Pt(cx, cy), gfxgo.Pt(ex, ey))
		sign = -sign
	}
	return pb.Build()
}

// docxEmitBorderElements 按边框样式（含波浪线、双波浪线与复合线型）构造单条边线场景元素
// 入参: x0 起点X坐标, y0 起点Y坐标, x1 终点X坐标, y1 终点Y坐标, st 描边样式, style Word边框线型名
// 返回: []SceneElement 边线场景元素切片
func docxEmitBorderElements(x0, y0, x1, y1 float64, st *SceneStroke, style string) []SceneElement {
	if st == nil || st.Width <= 0 {
		return nil
	}
	low := strings.ToLower(strings.TrimSpace(style))
	if low == "wave" || low == "doublewave" {
		amp := math.Max(st.Width*1.1, 1.0)
		step := math.Max(st.Width*3.0, 3.0)
		wStroke := *st
		wStroke.Compound = ""
		p1 := docxWaveLinePath(x0, y0, x1, y1, amp, step)
		out := []SceneElement{{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: p1, Stroke: &wStroke, Matrix: gfxgo.Identity(), Opacity: 1},
		}}
		if low == "doublewave" {
			dx, dy := x1-x0, y1-y0
			l := math.Hypot(dx, dy)
			if l > 1e-4 {
				off := math.Max(amp*1.8, 2.0)
				nx, ny := -dy/l*off, dx/l*off
				p2 := docxWaveLinePath(x0+nx, y0+ny, x1+nx, y1+ny, amp, step)
				out = append(out, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: p2, Stroke: &wStroke, Matrix: gfxgo.Identity(), Opacity: 1},
				})
			}
		}
		return out
	}
	return []SceneElement{{
		Kind: SceneElementPath,
		Path: &ScenePath{Path: docxLinePath(x0, y0, x1, y1), Stroke: st, Matrix: gfxgo.Identity(), Opacity: 1},
	}}
}

// docxEmitBorderElementsWithShadow 按边框样式与w:shadow="1"投影规则构造单条边线与2倍实影元素（含拐角延伸闭合）
// 入参: x0 起点X, y0 起点Y, x1 终点X, y1 终点Y, st 描边样式, style Word边框线型名, shadow 是否启用阴影, isBottomOrRight 是否为底边或右边
// 返回: []SceneElement 含阴影与主边线的场景元素切片
func docxEmitBorderElementsWithShadow(x0, y0, x1, y1 float64, st *SceneStroke, style string, shadow, isBottomOrRight bool) []SceneElement {
	base := docxEmitBorderElements(x0, y0, x1, y1, st, style)
	if !shadow || !isBottomOrRight || st == nil || st.Width <= 0 {
		return base
	}
	shW := math.Max(st.Width*2.0, 1.0)
	shOff := st.Width*0.5 + shW*0.5
	shStroke := &SceneStroke{
		Paint:      SolidScenePaint(gfxgo.Black),
		Width:      shW,
		Cap:        gfxgo.CapButt,
		Join:       gfxgo.JoinMiter,
		MiterLimit: 4.0,
	}
	var sx0, sy0, sx1, sy1 float64
	if math.Abs(y1-y0) <= math.Abs(x1-x0) {
		sx0 = math.Min(x0, x1) + shW
		sx1 = math.Max(x0, x1) + shOff + shW*0.5
		sy0 = y0 + shOff
		sy1 = y1 + shOff
	} else {
		sx0 = x0 + shOff
		sx1 = x1 + shOff
		sy0 = math.Min(y0, y1) + shW
		sy1 = math.Max(y0, y1) + shOff + shW*0.5
	}
	out := make([]SceneElement, 0, len(base)+1)
	out = append(out, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{Path: docxLinePath(sx0, sy0, sx1, sy1), Stroke: shStroke, Matrix: gfxgo.Identity(), Opacity: 1},
	})
	out = append(out, base...)
	return out
}

// docxFindMatchingBrace 从openIdx指向的'{'开始按嵌套花括号深度与引号规则定位配对'}'索引
// 入参: s 待扫描字符串, openIdx 左花括号字节索引
// 返回: int 配对右花括号索引，未找到返回-1
func docxFindMatchingBrace(s string, openIdx int) int {
	if openIdx < 0 || openIdx >= len(s) || s[openIdx] != '{' {
		return -1
	}
	depth := 0
	inQuote := false
	for i := openIdx; i < len(s); i++ {
		c := s[i]
		if inQuote {
			if c == '\\' && i+1 < len(s) {
				i++
				continue
			}
			if c == '"' {
				inQuote = false
			}
			continue
		}
		switch c {
		case '"':
			inQuote = true
		case '{':
			depth++
		case '}':
			depth--
			if depth == 0 {
				return i
			}
		}
	}
	return -1
}

// docxExtractLastParaID 从单个<w:comment>原始XML中提取末段落的w14:paraId属性
// 入参: raw 批注元素原始XML字节
// 返回: string 末段落paraId，未找到返回空串
func docxExtractLastParaID(raw []byte) string {
	sc := newXMLScanner(raw)
	paraID := ""
	depth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart:
			if depth == 1 && sc.isLocal("p") {
				if id := sc.attrValue("w14:paraId"); id != "" {
					paraID = id
				} else if id := sc.attrValue("paraId"); id != "" {
					paraID = id
				}
			}
			depth++
		case xmlSelfClose:
			if depth == 1 && sc.isLocal("p") {
				if id := sc.attrValue("w14:paraId"); id != "" {
					paraID = id
				} else if id := sc.attrValue("paraId"); id != "" {
					paraID = id
				}
			}
		case xmlEnd:
			if depth > 0 {
				depth--
			}
		}
	}
	return paraID
}

// docxFieldSwitchTakesNoArg 判断指定Word域命令下的反斜杠开关是否为无参布尔开关
// 入参: cmd 大写域命令名, sw 小写开关名（如"\h"）
// 返回: bool true表示该开关不接受后续参数
func docxFieldSwitchTakesNoArg(cmd, sw string) bool {
	switch cmd {
	case "REF":
		switch sw {
		case `\f`, `\h`, `\n`, `\p`, `\r`, `\t`, `\w`:
			return true
		}
	case "PAGEREF":
		switch sw {
		case `\h`, `\p`:
			return true
		}
	case "NOTEREF":
		switch sw {
		case `\f`, `\h`, `\p`:
			return true
		}
	case "STYLEREF":
		switch sw {
		case `\l`, `\n`, `\p`, `\r`, `\t`, `\w`:
			return true
		}
	case "SEQ":
		switch sw {
		case `\c`, `\h`, `\n`:
			return true
		}
	case "XE", "TA":
		switch sw {
		case `\b`, `\i`:
			return true
		}
	case "TOA":
		switch sw {
		case `\f`, `\h`, `\p`:
			return true
		}
	case "INDEX":
		switch sw {
		case `\r`, `\y`:
			return true
		}
	case "TOC":
		switch sw {
		case `\h`, `\u`, `\w`, `\x`, `\z`:
			return true
		}
	case "FILENAME":
		return sw == `\p`
	case "HYPERLINK":
		switch sw {
		case `\h`, `\m`, `\n`:
			return true
		}
	case "DATE", "TIME", "CREATEDATE", "SAVEDATE", "PRINTDATE":
		switch sw {
		case `\h`, `\l`, `\s`:
			return true
		}
	case "SYMBOL":
		switch sw {
		case `\a`, `\h`, `\j`, `\u`:
			return true
		}
	case "MERGEFIELD":
		switch sw {
		case `\m`, `\v`:
			return true
		}
	case "TC":
		return sw == `\n`
	case "INCLUDEPICTURE", "INCLUDETEXT":
		switch sw {
		case `\d`, `\!`:
			return true
		}
	}
	return false
}

// docxIsFieldSwitchToken 判断非引号词法标记是否为合法Word域反斜杠开关（含紧凑开关如\r0）
// 入参: tok 词法标记文本, quoted 该标记是否源自双引号字面量
// 返回: bool 是否为开关标记
func docxIsFieldSwitchToken(tok string, quoted bool) bool {
	if quoted || len(tok) < 2 || tok[0] != '\\' {
		return false
	}
	c := tok[1]
	return (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || c == '#' || c == '*' || c == '@' || c == '!'
}

// docxTokenizeFieldInstrTagged 将Word域指令文本拆分为带引号标识的词法标记列表
// 入参: instr 原始域指令字符串
// 返回: []string 词法标记切片, []bool 对应是否来自双引号字面量
func docxTokenizeFieldInstrTagged(instr string) ([]string, []bool) {
	var tokens []string
	var quoted []bool
	n := len(instr)
	i := 0
	for i < n {
		for i < n && (instr[i] == ' ' || instr[i] == '\t' || instr[i] == '\r' || instr[i] == '\n') {
			i++
		}
		if i >= n {
			break
		}
		if instr[i] == '"' {
			i++
			var sb strings.Builder
			for i < n && instr[i] != '"' {
				if instr[i] == '\\' && i+1 < n && (instr[i+1] == '"' || instr[i+1] == '\\') {
					i++
				}
				sb.WriteByte(instr[i])
				i++
			}
			if i < n && instr[i] == '"' {
				i++
			}
			tokens = append(tokens, sb.String())
			quoted = append(quoted, true)
			continue
		}
		if i+1 < n {
			two := instr[i : i+2]
			if two == "<>" || two == "!=" || two == "<=" || two == ">=" || two == "==" {
				tokens = append(tokens, two)
				quoted = append(quoted, false)
				i += 2
				continue
			}
		}
		if instr[i] == '=' || instr[i] == '<' || instr[i] == '>' {
			tokens = append(tokens, instr[i:i+1])
			quoted = append(quoted, false)
			i++
			continue
		}
		start := i
		for i < n && instr[i] != ' ' && instr[i] != '\t' && instr[i] != '\r' && instr[i] != '\n' && instr[i] != '=' && instr[i] != '<' && instr[i] != '>' && instr[i] != '"' {
			i++
		}
		if i > start {
			tokens = append(tokens, instr[start:i])
			quoted = append(quoted, false)
		}
	}
	return tokens, quoted
}

// docxTokenizeFieldInstr 将Word域指令文本按引号、比较运算符与反斜杠开关规则拆分为词法标记列表
// 入参: instr 原始域指令字符串
// 返回: []string 词法标记切片
func docxTokenizeFieldInstr(instr string) []string {
	tokens, _ := docxTokenizeFieldInstrTagged(instr)
	return tokens
}

// docxParseFieldInstruction 解析Word域指令为结构化的命令名、参数切片与开关映射
// 入参: raw 原始域指令字符串
// 返回: docxFieldParsed 结构化域指令对象
func docxParseFieldInstruction(raw string) docxFieldParsed {
	trimmed := strings.TrimSpace(raw)
	fp := docxFieldParsed{
		switches: make(map[string]string),
	}
	if trimmed == "" {
		return fp
	}
	setSwitch := func(key, val string) {
		if key == `\*` {
			trimmedVal := strings.TrimSpace(val)
			upVal := strings.ToUpper(trimmedVal)
			if upVal == "MERGEFORMAT" || upVal == "CHARFORMAT" {
				if fp.switches[key] == "" {
					fp.switches[key] = trimmedVal
				}
				return
			}
			fp.formatSwitches = append(fp.formatSwitches, trimmedVal)
			cur := fp.switches[key]
			curUp := strings.ToUpper(strings.TrimSpace(cur))
			if cur == "" || curUp == "MERGEFORMAT" || curUp == "CHARFORMAT" {
				fp.switches[key] = trimmedVal
			} else {
				fp.switches[key] = cur + "|" + trimmedVal
			}
			return
		}
		fp.switches[key] = val
	}
	if strings.HasPrefix(trimmed, "=") {
		fp.cmd = "="
		rest := strings.TrimSpace(trimmed[1:])
		exprEnd := len(rest)
		inQuote := false
		for i := 0; i+1 < len(rest); i++ {
			if rest[i] == '"' {
				inQuote = !inQuote
				continue
			}
			if !inQuote && rest[i] == '\\' && (rest[i+1] == '#' || rest[i+1] == '*' || rest[i+1] == '@') {
				exprEnd = i
				break
			}
		}
		expr := strings.TrimSpace(rest[:exprEnd])
		if exprEnd < len(rest) {
			swToks, swQuoted := docxTokenizeFieldInstrTagged(rest[exprEnd:])
			for i := 0; i < len(swToks); i++ {
				t := swToks[i]
				if docxIsFieldSwitchToken(t, swQuoted[i]) {
					key := strings.ToLower(t[:2])
					if len(t) > 2 {
						setSwitch(key, t[2:])
					} else if i+1 < len(swToks) && !docxIsFieldSwitchToken(swToks[i+1], swQuoted[i+1]) {
						setSwitch(key, swToks[i+1])
						i++
					} else {
						setSwitch(key, "1")
					}
				}
			}
		}
		fp.args = []string{expr}
		fp.argQuoted = []bool{false}
		return fp
	}
	toks, quoted := docxTokenizeFieldInstrTagged(trimmed)
	if len(toks) == 0 {
		return fp
	}
	fp.cmd = strings.ToUpper(toks[0])
	for i := 1; i < len(toks); i++ {
		t := toks[i]
		if docxIsFieldSwitchToken(t, quoted[i]) {
			if len(t) > 2 {
				pos := 0
				for pos < len(t) && docxIsFieldSwitchToken(t[pos:], false) {
					key := strings.ToLower(t[pos : pos+2])
					rest := t[pos+2:]
					if rest == "" {
						setSwitch(key, "1")
						break
					}
					if docxFieldSwitchTakesNoArg(fp.cmd, key) && docxIsFieldSwitchToken(rest, false) {
						setSwitch(key, "1")
						pos += 2
						continue
					}
					setSwitch(key, rest)
					break
				}
				continue
			}
			key := strings.ToLower(t)
			val := "1"
			if !docxFieldSwitchTakesNoArg(fp.cmd, key) && i+1 < len(toks) && !docxIsFieldSwitchToken(toks[i+1], quoted[i+1]) {
				val = toks[i+1]
				i++
			}
			setSwitch(key, val)
			continue
		}
		fp.args = append(fp.args, t)
		fp.argQuoted = append(fp.argQuoted, quoted[i])
	}
	return fp
}

// docxFormatChineseDigits 逐位将数字字符映射为中文一二三四五六七八九〇
// 入参: s 原始文本
// 返回: string 中文逐位数字文本
func docxFormatChineseDigits(s string) string {
	cn := [10]rune{'〇', '一', '二', '三', '四', '五', '六', '七', '八', '九'}
	var sb strings.Builder
	for _, r := range s {
		if r >= '0' && r <= '9' {
			sb.WriteRune(cn[r-'0'])
		} else {
			sb.WriteRune(r)
		}
	}
	return sb.String()
}

// docxFormatChineseLegalText 将文本中的整数段转换为中文大写数字（壹贰叁...）
// 入参: s 原始文本
// 返回: string 中文大写数字文本
func docxFormatChineseLegalText(s string) string {
	var sb strings.Builder
	rs := []rune(s)
	for i := 0; i < len(rs); {
		if rs[i] >= '0' && rs[i] <= '9' {
			j := i
			for j < len(rs) && rs[j] >= '0' && rs[j] <= '9' {
				j++
			}
			if n, err := strconv.Atoi(string(rs[i:j])); err == nil {
				sb.WriteString(docxFormatChineseLegal(n))
			} else {
				sb.WriteString(string(rs[i:j]))
			}
			i = j
			continue
		}
		sb.WriteRune(rs[i])
		i++
	}
	return sb.String()
}

// docxFormatChineseCountingText 将文本中的整数段转换为中文计数数字
// 入参: s 原始文本
// 返回: string 中文计数数字文本
func docxFormatChineseCountingText(s string) string {
	var sb strings.Builder
	rs := []rune(s)
	for i := 0; i < len(rs); {
		if rs[i] >= '0' && rs[i] <= '9' {
			j := i
			for j < len(rs) && rs[j] >= '0' && rs[j] <= '9' {
				j++
			}
			if n, err := strconv.Atoi(string(rs[i:j])); err == nil {
				sb.WriteString(docxFormatChineseCountingExt(n))
			} else {
				sb.WriteString(string(rs[i:j]))
			}
			i = j
			continue
		}
		sb.WriteRune(rs[i])
		i++
	}
	return sb.String()
}

// docxFormatFullWidthText 将文本中的ASCII数字转换为全角数字０-９
// 入参: s 原始文本
// 返回: string 全角数字文本
func docxFormatFullWidthText(s string) string {
	var sb strings.Builder
	for _, r := range s {
		if r >= '0' && r <= '9' {
			sb.WriteRune(r + 0xFEE0)
		} else {
			sb.WriteRune(r)
		}
	}
	return sb.String()
}

// docxFormatFieldText 按Word的\*文本修饰开关格式化域文本（支持Upper/Lower/FirstCap/Caps/DollarText/DBChar/SBChar/DBNum1..3/CHINESENUM1..3/MERGEFORMAT/CHARFORMAT）
// 入参: text 原始域输出文本, fmtSwitch 格式开关值
// 返回: string 格式化后的文本
func docxFormatFieldText(text, fmtSwitch string) string {
	if text == "" || strings.TrimSpace(fmtSwitch) == "" {
		return text
	}
	if strings.ContainsRune(fmtSwitch, '|') {
		res := text
		for _, part := range strings.Split(fmtSwitch, "|") {
			res = docxFormatFieldText(res, part)
		}
		return res
	}
	f := strings.ToUpper(strings.TrimSpace(fmtSwitch))
	if f == "" || f == "MERGEFORMAT" || f == "CHARFORMAT" {
		return text
	}
	switch f {
	case "UPPER":
		return strings.ToUpper(text)
	case "LOWER":
		return strings.ToLower(text)
	case "FIRSTCAP":
		runes := []rune(text)
		for i, r := range runes {
			if unicode.IsLetter(r) {
				runes[i] = unicode.ToUpper(r)
				break
			}
		}
		return string(runes)
	case "CAPS":
		runes := []rune(text)
		inWord := false
		for i, r := range runes {
			if unicode.IsLetter(r) || unicode.IsDigit(r) {
				if !inWord {
					runes[i] = unicode.ToUpper(r)
					inWord = true
				}
			} else {
				inWord = false
			}
		}
		return string(runes)
	case "DOLLARTEXT":
		if v, ok := docxExtractCellNumeric(text); ok {
			return docxFormatDollarText(v)
		}
		return text
	case "DBNUM1", "CHINESENUM1":
		return docxFormatChineseDigits(text)
	case "DBNUM2", "CHINESENUM2":
		return docxFormatChineseLegalText(text)
	case "DBNUM3":
		return docxFormatFullWidthText(text)
	case "CHINESENUM3":
		return docxFormatChineseCountingText(text)
	case "DBCHAR":
		var sb strings.Builder
		for _, r := range text {
			if r == ' ' {
				sb.WriteRune('\u3000')
			} else if r >= 0x21 && r <= 0x7E {
				sb.WriteRune(r + 0xFEE0)
			} else {
				sb.WriteRune(r)
			}
		}
		return sb.String()
	case "SBCHAR":
		var sb strings.Builder
		for _, r := range text {
			if r == '\u3000' {
				sb.WriteByte(' ')
			} else if r >= 0xFF01 && r <= 0xFF5E {
				sb.WriteRune(r - 0xFEE0)
			} else {
				sb.WriteRune(r)
			}
		}
		return sb.String()
	}
	return text
}

// docxIsNumericFieldFormatSwitch 判断域\*格式开关是否属于整数编号/序数/基数/进制类数字格式开关
// 入参: fmtSwitch 格式开关值
// 返回: bool 是否为整数数字类格式开关
func docxIsNumericFieldFormatSwitch(fmtSwitch string) bool {
	trimmed := strings.TrimSpace(fmtSwitch)
	if trimmed == "roman" || trimmed == "alphabetic" {
		return true
	}
	switch strings.ToUpper(trimmed) {
	case "ROMAN", "LOWERROMAN", "ROMANLOWER", "ALPHABETIC", "ORDINAL", "CARDTEXT", "ORDTEXT", "HEX", "ARABIC", "ARABICDASH", "GB1", "GB2", "GB3", "GB4", "ZODIAC1", "ZODIAC2", "ZODIAC3":
		return true
	}
	return false
}

// docxApplyFieldFormat 统一按Word域\*格式开关格式化文本或数值结果（同时覆盖数字编号与大小写/中文/金额文本开关）
// 入参: text 原始域结果文本, fmtSwitch 格式开关值
// 返回: string 格式化后的结果文本
func docxApplyFieldFormat(text, fmtSwitch string) string {
	trimmed := strings.TrimSpace(fmtSwitch)
	if trimmed == "" || text == "" {
		return text
	}
	if strings.ContainsRune(trimmed, '|') {
		res := text
		for _, part := range strings.Split(trimmed, "|") {
			res = docxApplyFieldFormat(res, part)
		}
		return res
	}
	if docxIsNumericFieldFormatSwitch(trimmed) {
		if v, ok := docxExtractCellNumeric(text); ok {
			return docxFormatFieldNumber(int(math.Round(v)), trimmed, "")
		}
	}
	return docxFormatFieldText(text, trimmed)
}

// docxFormatFieldNumberWithPic 结合\#数字图片开关与多\*格式开关依次格式化整数域值
// 入参: n 整数值, numPic \#数字图片格式开关, fmtSwitch \*格式开关（支持|分隔多开关）, secFmt 节默认页码格式
// 返回: string 格式化后的文本
func docxFormatFieldNumberWithPic(n int, numPic, fmtSwitch, secFmt string) string {
	if strings.TrimSpace(numPic) != "" {
		res := docxFormatFormulaNumber(float64(n), numPic)
		return docxApplyFieldFormat(res, fmtSwitch)
	}
	parts := strings.Split(fmtSwitch, "|")
	numSw := ""
	var rest []string
	for _, p := range parts {
		tp := strings.TrimSpace(p)
		if tp == "" {
			continue
		}
		up := strings.ToUpper(tp)
		if up == "MERGEFORMAT" || up == "CHARFORMAT" {
			continue
		}
		if numSw == "" && docxIsNumericFieldFormatSwitch(tp) {
			numSw = tp
			continue
		}
		rest = append(rest, tp)
	}
	res := docxFormatFieldNumber(n, numSw, secFmt)
	for _, sw := range rest {
		res = docxApplyFieldFormat(res, sw)
	}
	return res
}

// docxFormatFormulaResult 结合\#数字格式与\*通用格式开关格式化公式计算数值
// 入参: val 公式计算数值, numFmt \#数字格式开关, fmtSwitch \*格式开关
// 返回: string 格式化后的公式结果文本
func docxFormatFormulaResult(val float64, numFmt, fmtSwitch string) string {
	if math.IsNaN(val) || math.IsInf(val, 0) {
		return ""
	}
	sw := strings.TrimSpace(fmtSwitch)
	if sw != "" && strings.TrimSpace(numFmt) == "" {
		parts := strings.Split(sw, "|")
		if len(parts) > 0 && docxIsNumericFieldFormatSwitch(parts[0]) {
			r := math.Round(val)
			if math.Abs(r) <= 1e15 {
				return docxFormatFieldNumberWithPic(int(r), "", sw, "")
			}
		}
	}
	return docxApplyFieldFormat(docxFormatFormulaNumber(val, numFmt), sw)
}

// docxFormatDollarText 将浮点金额格式化为英文财务金额文本
// 入参: val 金额数值
// 返回: string 英文金额文本
func docxFormatDollarText(val float64) string {
	if math.IsNaN(val) || math.IsInf(val, 0) {
		return ""
	}
	neg := val < 0
	if neg {
		val = -val
	}
	if val > 1e13 {
		return docxFormatFormulaNumber(val, "#,##0.00")
	}
	totalCents := int(math.Round(val * 100.0))
	dollars := totalCents / 100
	cents := totalCents % 100
	words := strings.ToLower(docxFormatCardinalText(dollars))
	if len(words) > 0 {
		words = strings.ToUpper(words[:1]) + words[1:]
	}
	res := fmt.Sprintf("%s and %02d/100", words, cents)
	if neg {
		return "Minus " + strings.ToLower(res[:1]) + res[1:]
	}
	return res
}

// docxParseAdvanceField 完整解析ADVANCE域的相对位移(\l/\r/\u/\d)与绝对坐标(\x/\y)
// 入参: rawInstr ADVANCE域指令文本
// 返回: float64 相对X偏移pt, float64 相对Y偏移pt, float64 绝对X坐标pt, bool 是否指定\x, float64 绝对Y坐标pt, bool 是否指定\y
func docxParseAdvanceField(rawInstr string) (float64, float64, float64, bool, float64, bool) {
	fp := docxParseFieldInstruction(rawInstr)
	if fp.cmd != "ADVANCE" {
		return 0, 0, 0, false, 0, false
	}
	var relX, relY, absX, absY float64
	var hasAbsX, hasAbsY bool
	if v, ok := fp.switches[`\r`]; ok {
		if n, err := strconv.ParseFloat(strings.TrimSpace(v), 64); err == nil {
			relX += n
		}
	}
	if v, ok := fp.switches[`\l`]; ok {
		if n, err := strconv.ParseFloat(strings.TrimSpace(v), 64); err == nil {
			relX -= n
		}
	}
	if v, ok := fp.switches[`\d`]; ok {
		if n, err := strconv.ParseFloat(strings.TrimSpace(v), 64); err == nil {
			relY += n
		}
	}
	if v, ok := fp.switches[`\u`]; ok {
		if n, err := strconv.ParseFloat(strings.TrimSpace(v), 64); err == nil {
			relY -= n
		}
	}
	if v, ok := fp.switches[`\x`]; ok {
		if n, err := strconv.ParseFloat(strings.TrimSpace(v), 64); err == nil {
			absX = n
			hasAbsX = true
		}
	}
	if v, ok := fp.switches[`\y`]; ok {
		if n, err := strconv.ParseFloat(strings.TrimSpace(v), 64); err == nil {
			absY = n
			hasAbsY = true
		}
	}
	return relX, relY, absX, hasAbsX, absY, hasAbsY
}

// docxFormatFieldNumber 按Word域格式开关（ROMAN/roman/ALPHABETIC/CHINESENUM3等）或节页码格式格式化数字
// 入参: n 待格式化整数, formatSwitch 域格式开关值, secFmt 节默认页码格式
// 返回: string 格式化后的数字文本
func docxFormatFieldNumber(n int, formatSwitch, secFmt string) string {
	trimmed := strings.TrimSpace(formatSwitch)
	if trimmed == "roman" {
		return strings.ToLower(docxFormatRoman(n))
	}
	if trimmed == "alphabetic" {
		return docxFormatLetters(n, false)
	}
	f := strings.ToUpper(trimmed)
	if f != "" {
		switch f {
		case "ROMAN":
			return docxFormatRoman(n)
		case "LOWERROMAN", "ROMANLOWER":
			return strings.ToLower(docxFormatRoman(n))
		case "ALPHABETIC":
			return docxFormatLetters(n, true)
		case "CHINESENUM1", "DBNUM1":
			return docxFormatChineseDigits(strconv.Itoa(n))
		case "CHINESENUM2", "DBNUM2":
			return docxFormatChineseLegal(n)
		case "CHINESENUM3":
			return docxFormatChineseCountingExt(n)
		case "DBNUM3":
			return docxFormatFullWidthDigits(n)
		case "ARABICDASH":
			return "- " + strconv.Itoa(n) + " -"
		case "GB1":
			return docxFormatNumberExt("GB1", n)
		case "GB2":
			return docxFormatNumberExt("GB2", n)
		case "GB3":
			return docxFormatNumberExt("GB3", n)
		case "GB4":
			return docxFormatNumberExt("GB4", n)
		case "ZODIAC1":
			return docxFormatNumberExt("Zodiac1", n)
		case "ZODIAC2":
			return docxFormatNumberExt("Zodiac2", n)
		case "ZODIAC3":
			return docxFormatNumberExt("Zodiac3", n)
		case "MERGEFORMAT", "CHARFORMAT":
			if secFmt != "" {
				return docxFormatNumberExt(secFmt, n)
			}
			return strconv.Itoa(n)
		case "ORDINAL":
			return docxFormatOrdinal(n)
		case "CARDTEXT":
			return docxFormatCardinalText(n)
		case "ORDTEXT":
			return docxFormatOrdinalText(n)
		case "HEX":
			return strings.ToUpper(strconv.FormatInt(int64(n), 16))
		case "ARABIC":
			return strconv.Itoa(n)
		}
	}
	if secFmt != "" {
		return docxFormatNumberExt(secFmt, n)
	}
	return strconv.Itoa(n)
}

// docxJapaneseEra 返回指定日期对应的日本年号全称、简称、字母简写与年号纪年
// 入参: tm 目标日期时间
// 返回: string 全称, string 简称, string 字母代码, int 纪年序号
func docxJapaneseEra(tm time.Time) (string, string, string, int) {
	y, m, d := tm.Year(), int(tm.Month()), tm.Day()
	ymd := y*10000 + m*100 + d
	switch {
	case ymd >= 20190501:
		return "令和", "令", "R", y - 2018
	case ymd >= 19890108:
		return "平成", "平", "H", y - 1988
	case ymd >= 19261225:
		return "昭和", "昭", "S", y - 1925
	case ymd >= 19120730:
		return "大正", "大", "T", y - 1911
	default:
		yr := y - 1867
		if yr < 1 {
			yr = 1
		}
		return "明治", "明", "M", yr
	}
}

// docxFormatDateField 将ISO时间戳或当前时间按Word的\@日期时间格式开关执行单遍词法格式化（支持中文月/星期/上下午、民国年与日本年号）
// 入参: rawTime ISO时间戳字符串，为空时取当前时间, fmtSwitch 日期时间格式开关, timeOnly 无格式开关时是否仅输出时间
// 返回: string 格式化后的日期时间文本
func docxFormatDateField(rawTime, fmtSwitch string, timeOnly bool) string {
	return docxFormatDateFieldAt(time.Now(), rawTime, fmtSwitch, timeOnly)
}

// docxFormatDateFieldAt 使用指定确定性基准时钟将ISO时间戳按Word的\@日期时间格式开关执行单遍词法格式化
// 入参: baseNow 基准时钟, rawTime ISO时间戳字符串，为空时取baseNow, fmtSwitch 日期时间格式开关, timeOnly 无格式开关时是否仅输出时间
// 返回: string 格式化后的日期时间文本
func docxFormatDateFieldAt(baseNow time.Time, rawTime, fmtSwitch string, timeOnly bool) string {
	tm := baseNow
	if rawTime != "" {
		for _, layout := range []string{time.RFC3339, "2006-01-02T15:04:05Z", "2006-01-02 15:04:05", "2006-01-02"} {
			if parsed, err := time.Parse(layout, strings.TrimSpace(rawTime)); err == nil {
				tm = parsed
				break
			}
		}
	}
	if fmtSwitch == "" {
		if timeOnly {
			return tm.Format("15:04:05")
		}
		return tm.Format("2006-01-02")
	}
	cnWeekShort := [7]string{"日", "一", "二", "三", "四", "五", "六"}
	cnMonths := [13]string{"", "一月", "二月", "三月", "四月", "五月", "六月", "七月", "八月", "九月", "十月", "十一月", "十二月"}
	isCJKFmt := containsCJKRune(fmtSwitch)
	hasEraG := strings.Contains(fmtSwitch, "g") || strings.Contains(fmtSwitch, "G")
	eraFull, eraShort, eraLetter, eraYear := docxJapaneseEra(tm)
	rocYear := tm.Year() - 1911
	if rocYear < 1 {
		rocYear = 1
	}
	var out strings.Builder
	s := fmtSwitch
	n := len(s)
	for i := 0; i < n; {
		if s[i] == '\'' || s[i] == '"' {
			q := s[i]
			i++
			for i < n && s[i] != q {
				out.WriteByte(s[i])
				i++
			}
			if i < n {
				i++
			}
			continue
		}
		rem := s[i:]
		switch {
		case strings.HasPrefix(rem, "AM/PM") || strings.HasPrefix(rem, "am/pm"):
			if isCJKFmt {
				if tm.Hour() < 12 {
					out.WriteString("上午")
				} else {
					out.WriteString("下午")
				}
			} else if strings.HasPrefix(rem, "AM/PM") {
				out.WriteString(tm.Format("PM"))
			} else {
				out.WriteString(strings.ToLower(tm.Format("PM")))
			}
			i += 5
		case strings.HasPrefix(rem, "上午/下午"):
			if tm.Hour() < 12 {
				out.WriteString("上午")
			} else {
				out.WriteString("下午")
			}
			i += len("上午/下午")
		case strings.HasPrefix(rem, "ggg") || strings.HasPrefix(rem, "GGG"):
			out.WriteString(eraFull)
			i += 3
		case strings.HasPrefix(rem, "gg") || strings.HasPrefix(rem, "GG"):
			out.WriteString(eraShort)
			i += 2
		case rem[0] == 'g' || rem[0] == 'G':
			out.WriteString(eraLetter)
			i++
		case strings.HasPrefix(rem, "eee") || strings.HasPrefix(rem, "EEE"):
			if hasEraG {
				out.WriteString(strconv.Itoa(eraYear))
			} else {
				out.WriteString(strconv.Itoa(rocYear))
			}
			i += 3
		case strings.HasPrefix(rem, "ee") || strings.HasPrefix(rem, "EE"):
			yr := rocYear
			if hasEraG {
				yr = eraYear
			}
			if yr < 10 {
				out.WriteByte('0')
			}
			out.WriteString(strconv.Itoa(yr))
			i += 2
		case rem[0] == 'e' || rem[0] == 'E':
			if hasEraG {
				out.WriteString(strconv.Itoa(eraYear))
			} else {
				out.WriteString(strconv.Itoa(rocYear))
			}
			i++
		case strings.HasPrefix(rem, "yyyy") || strings.HasPrefix(rem, "YYYY"):
			out.WriteString(tm.Format("2006"))
			i += 4
		case strings.HasPrefix(rem, "yy") || strings.HasPrefix(rem, "YY"):
			out.WriteString(tm.Format("06"))
			i += 2
		case strings.HasPrefix(rem, "MMMM"):
			if isCJKFmt {
				out.WriteString(cnMonths[int(tm.Month())])
			} else {
				out.WriteString(tm.Format("January"))
			}
			i += 4
		case strings.HasPrefix(rem, "MMM"):
			if isCJKFmt {
				out.WriteString(strconv.Itoa(int(tm.Month())) + "月")
			} else {
				out.WriteString(tm.Format("Jan"))
			}
			i += 3
		case strings.HasPrefix(rem, "MM"):
			out.WriteString(tm.Format("01"))
			i += 2
		case rem[0] == 'M':
			out.WriteString(strconv.Itoa(int(tm.Month())))
			i++
		case strings.HasPrefix(rem, "dddd") || strings.HasPrefix(rem, "DDDD"):
			if isCJKFmt {
				out.WriteString("星期" + cnWeekShort[int(tm.Weekday())])
			} else {
				out.WriteString(tm.Format("Monday"))
			}
			i += 4
		case strings.HasPrefix(rem, "ddd") || strings.HasPrefix(rem, "DDD"):
			if isCJKFmt {
				out.WriteString("周" + cnWeekShort[int(tm.Weekday())])
			} else {
				out.WriteString(tm.Format("Mon"))
			}
			i += 3
		case strings.HasPrefix(rem, "dd") || strings.HasPrefix(rem, "DD"):
			out.WriteString(tm.Format("02"))
			i += 2
		case rem[0] == 'd' || rem[0] == 'D':
			out.WriteString(strconv.Itoa(tm.Day()))
			i++
		case strings.HasPrefix(rem, "aaaa"):
			out.WriteString("星期" + cnWeekShort[int(tm.Weekday())])
			i += 4
		case strings.HasPrefix(rem, "aaa"):
			out.WriteString(cnWeekShort[int(tm.Weekday())])
			i += 3
		case strings.HasPrefix(rem, "HH"):
			out.WriteString(tm.Format("15"))
			i += 2
		case rem[0] == 'H':
			out.WriteString(strconv.Itoa(tm.Hour()))
			i++
		case strings.HasPrefix(rem, "hh"):
			out.WriteString(tm.Format("03"))
			i += 2
		case rem[0] == 'h':
			h12 := tm.Hour() % 12
			if h12 == 0 {
				h12 = 12
			}
			out.WriteString(strconv.Itoa(h12))
			i++
		case strings.HasPrefix(rem, "mm"):
			out.WriteString(tm.Format("04"))
			i += 2
		case rem[0] == 'm':
			out.WriteString(strconv.Itoa(tm.Minute()))
			i++
		case strings.HasPrefix(rem, "ss"):
			out.WriteString(tm.Format("05"))
			i += 2
		case rem[0] == 's':
			out.WriteString(strconv.Itoa(tm.Second()))
			i++
		default:
			_, rsz := utf8.DecodeRuneInString(rem)
			if rsz <= 0 {
				rsz = 1
			}
			out.WriteString(s[i : i+rsz])
			i += rsz
		}
	}
	return out.String()
}

// docxWildcardMatch 执行不区分大小写的Word IF域通配符(*与?)匹配
// 入参: str 待匹配文本, pattern 通配符模式
// 返回: bool 是否匹配
func docxWildcardMatch(str, pattern string) bool {
	sr := []rune(strings.ToLower(str))
	pr := []rune(strings.ToLower(pattern))
	si, pi := 0, 0
	starIdx, matchIdx := -1, 0
	for si < len(sr) {
		if pi < len(pr) && (pr[pi] == '?' || pr[pi] == sr[si]) {
			si++
			pi++
		} else if pi < len(pr) && pr[pi] == '*' {
			starIdx = pi
			matchIdx = si
			pi++
		} else if starIdx != -1 {
			pi = starIdx + 1
			matchIdx++
			si = matchIdx
		} else {
			return false
		}
	}
	for pi < len(pr) && pr[pi] == '*' {
		pi++
	}
	return pi == len(pr)
}

// docxEvalIfCond 求值Word的IF域条件比较表达式（支持数值、通配符*与?、字符串比较）并返回布尔判定结果
// 入参: lhs 左值文本, op 比较运算符, rhs 右值文本
// 返回: bool 条件是否成立, bool 运算符是否合法
func docxEvalIfCond(lhs, op, rhs string) (bool, bool) {
	ln, errL := strconv.ParseFloat(strings.TrimSpace(lhs), 64)
	rn, errR := strconv.ParseFloat(strings.TrimSpace(rhs), 64)
	numOK := errL == nil && errR == nil
	hasWild := strings.ContainsAny(rhs, "*?")
	switch op {
	case "=", "==":
		if numOK {
			return math.Abs(ln-rn) < 1e-9, true
		}
		if hasWild {
			return docxWildcardMatch(lhs, rhs), true
		}
		return strings.EqualFold(lhs, rhs), true
	case "<>", "!=":
		if numOK {
			return math.Abs(ln-rn) >= 1e-9, true
		}
		if hasWild {
			return !docxWildcardMatch(lhs, rhs), true
		}
		return !strings.EqualFold(lhs, rhs), true
	case "<":
		if numOK {
			return ln < rn, true
		}
		return lhs < rhs, true
	case "<=":
		if numOK {
			return ln <= rn, true
		}
		return lhs <= rhs, true
	case ">":
		if numOK {
			return ln > rn, true
		}
		return lhs > rhs, true
	case ">=":
		if numOK {
			return ln >= rn, true
		}
		return lhs >= rhs, true
	}
	return false, false
}

// docxEvalIfFieldRecursive 求值支持任意深度嵌套IF及内嵌公式/REF/DOCPROPERTY的Word IF域
// 入参: rawIf 完整IF域指令文本, resolveSub 可选子域求值回调函数, depth 当前递归深度
// 返回: string 命中分支求值结果, bool 是否求值成功
func docxEvalIfFieldRecursive(rawIf string, resolveSub func(instr string) (string, bool), depth int) (string, bool) {
	return docxEvalIfFieldRecursiveContext(context.Background(), rawIf, resolveSub, depth)
}

// docxEvalIfFieldRecursiveContext 携带上下文求值支持任意深度嵌套IF及内嵌公式/REF/DOCPROPERTY的Word IF域
// 入参: ctx 取消上下文，nil采用Background, rawIf 完整IF域指令文本, resolveSub 可选子域求值回调函数, depth 当前递归深度
// 返回: string 命中分支求值结果, bool 是否求值成功
func docxEvalIfFieldRecursiveContext(ctx context.Context, rawIf string, resolveSub func(instr string) (string, bool), depth int) (string, bool) {
	if depth > 16 || (ctx != nil && ctx.Err() != nil) {
		return "", false
	}
	s := strings.TrimSpace(rawIf)
	if strings.HasPrefix(s, "{") && strings.HasSuffix(s, "}") && docxFindMatchingBrace(s, 0) == len(s)-1 {
		s = strings.TrimSpace(s[1 : len(s)-1])
	}
	var args []string
	n := len(s)
	i := 0
	for i < n {
		if ctx != nil && ctx.Err() != nil {
			return "", false
		}
		for i < n && (s[i] == ' ' || s[i] == '\t' || s[i] == '\r' || s[i] == '\n') {
			i++
		}
		if i >= n {
			break
		}
		if s[i] == '"' {
			i++
			var sb strings.Builder
			for i < n && s[i] != '"' {
				if s[i] == '\\' && i+1 < n && (s[i+1] == '"' || s[i+1] == '\\') {
					i++
				}
				sb.WriteByte(s[i])
				i++
			}
			if i < n && s[i] == '"' {
				i++
			}
			args = append(args, sb.String())
			continue
		}
		if s[i] == '{' {
			end := docxFindMatchingBrace(s, i)
			if end > i {
				args = append(args, s[i:end+1])
				i = end + 1
				continue
			}
			st := i
			i++
			for i < n && s[i] != ' ' && s[i] != '\t' && s[i] != '\r' && s[i] != '\n' && s[i] != '=' && s[i] != '<' && s[i] != '>' && s[i] != '"' && s[i] != '{' {
				i++
			}
			args = append(args, s[st:i])
			continue
		}
		if i+1 < n {
			two := s[i : i+2]
			if two == "<>" || two == "!=" || two == "<=" || two == ">=" || two == "==" {
				args = append(args, two)
				i += 2
				continue
			}
		}
		if s[i] == '=' || s[i] == '<' || s[i] == '>' {
			args = append(args, s[i:i+1])
			i++
			continue
		}
		st := i
		for i < n && s[i] != ' ' && s[i] != '\t' && s[i] != '\r' && s[i] != '\n' && s[i] != '=' && s[i] != '<' && s[i] != '>' && s[i] != '"' && s[i] != '{' {
			i++
		}
		if i > st {
			args = append(args, s[st:i])
		} else {
			i++
		}
	}
	if len(args) > 0 && strings.EqualFold(args[0], "IF") {
		args = args[1:]
	}
	if len(args) < 4 {
		return "", false
	}
	evalBranch := func(v string) string {
		if ctx != nil && ctx.Err() != nil {
			return ""
		}
		tr := strings.TrimSpace(v)
		if strings.HasPrefix(tr, "{") && strings.HasSuffix(tr, "}") && docxFindMatchingBrace(tr, 0) == len(tr)-1 {
			inner := strings.TrimSpace(tr[1 : len(tr)-1])
			if strings.HasPrefix(strings.ToUpper(inner), "IF ") || strings.HasPrefix(strings.ToUpper(inner), "IF\t") {
				if nv, ok := docxEvalIfFieldRecursiveContext(ctx, inner, resolveSub, depth+1); ok {
					return nv
				}
			}
			if resolveSub != nil {
				if nv, ok := resolveSub(inner); ok {
					return nv
				}
			}
			if strings.HasPrefix(inner, "=") {
				fp := docxParseFieldInstruction(inner)
				if len(fp.args) > 0 {
					if num, ok := docxEvalTableFormulaExprWithVars(fp.args[0], nil, 0, 0, nil); ok {
						return docxFormatFormulaResult(num, fp.switches[`\#`], fp.switches[`\*`])
					}
				}
			}
		}
		if strings.ContainsRune(v, '{') {
			var sb strings.Builder
			for p := 0; p < len(v); {
				if ctx != nil && ctx.Err() != nil {
					return ""
				}
				rel := strings.IndexByte(v[p:], '{')
				if rel < 0 {
					sb.WriteString(v[p:])
					break
				}
				sb.WriteString(v[p : p+rel])
				pos := p + rel
				end := docxFindMatchingBrace(v, pos)
				if end < 0 {
					sb.WriteString(v[pos:])
					break
				}
				inner := strings.TrimSpace(v[pos+1 : end])
				replaced := v[pos : end+1]
				handled := false
				if strings.HasPrefix(strings.ToUpper(inner), "IF ") || strings.HasPrefix(strings.ToUpper(inner), "IF\t") {
					if nv, ok := docxEvalIfFieldRecursiveContext(ctx, inner, resolveSub, depth+1); ok {
						replaced = nv
						handled = true
					}
				}
				if !handled && resolveSub != nil {
					if nv, ok := resolveSub(inner); ok {
						replaced = nv
						handled = true
					}
				}
				if !handled && strings.HasPrefix(inner, "=") {
					fp := docxParseFieldInstruction(inner)
					expr := inner
					if len(fp.args) > 0 && strings.TrimSpace(fp.args[0]) != "" {
						expr = fp.args[0]
					}
					if num, ok := docxEvalTableFormulaExprWithVars(expr, nil, 0, 0, nil); ok {
						replaced = docxFormatFormulaResult(num, fp.switches[`\#`], fp.switches[`\*`])
					}
				}
				sb.WriteString(replaced)
				p = end + 1
			}
			return sb.String()
		}
		return v
	}
	lhs := evalBranch(args[0])
	op := strings.TrimSpace(args[1])
	rhs := evalBranch(args[2])
	if ctx != nil && ctx.Err() != nil {
		return "", false
	}
	cond, ok := docxEvalIfCond(lhs, op, rhs)
	if !ok {
		return "", false
	}
	falseVal := ""
	swStart := 4
	if len(args) >= 5 && !strings.HasPrefix(args[4], `\`) {
		falseVal = args[4]
		swStart = 5
	}
	var ifFmts []string
	for k := swStart; k < len(args); k++ {
		if args[k] == `\*` && k+1 < len(args) {
			ifFmts = append(ifFmts, args[k+1])
			k++
		} else if len(args[k]) > 2 && strings.HasPrefix(args[k], `\*`) {
			ifFmts = append(ifFmts, args[k][2:])
		}
	}
	res := ""
	if cond {
		res = evalBranch(args[3])
	} else if falseVal != "" {
		res = evalBranch(falseVal)
	}
	if ctx != nil && ctx.Err() != nil {
		return "", false
	}
	for _, f := range ifFmts {
		res = docxApplyFieldFormat(res, f)
	}
	return res, true
}

// docxEvalIfField 求值Word的IF域条件比较表达式（支持数值、通配符*与?、递归嵌套IF与公式分支）并返回命中的真或假分支文本
// 入参: args 域参数切片，依次为左值、运算符、右值、真分支与可选假分支
// 返回: string 命中分支文本, bool 是否求值成功
func docxEvalIfField(args []string) (string, bool) {
	if len(args) < 4 {
		return "", false
	}
	lhs, op, rhs, trueVal := args[0], args[1], args[2], args[3]
	falseVal := ""
	if len(args) >= 5 {
		falseVal = args[4]
	}
	evalLeaf := func(val string) string {
		tr := strings.TrimSpace(val)
		if strings.HasPrefix(tr, "{") && strings.HasSuffix(tr, "}") && docxFindMatchingBrace(tr, 0) == len(tr)-1 {
			inner := strings.TrimSpace(tr[1 : len(tr)-1])
			if strings.HasPrefix(strings.ToUpper(inner), "IF ") {
				if nv, ok := docxEvalIfFieldRecursive(inner, nil, 1); ok {
					return nv
				}
			}
			if strings.HasPrefix(inner, "=") {
				fp := docxParseFieldInstruction(inner)
				if len(fp.args) > 0 {
					if num, ok := docxEvalTableFormulaExprWithVars(fp.args[0], nil, 0, 0, nil); ok {
						return docxFormatFormulaResult(num, fp.switches[`\#`], fp.switches[`\*`])
					}
				}
			}
		}
		return val
	}
	cond, ok := docxEvalIfCond(evalLeaf(lhs), op, evalLeaf(rhs))
	if !ok {
		return "", false
	}
	if cond {
		return evalLeaf(trueVal), true
	}
	return evalLeaf(falseVal), true
}

// docxEvalCompareField 求值Word的COMPARE逻辑比较域（支持数值、通配符*与?比较，真返回"1"，假返回"0"）
// 入参: args 比较域参数切片（依次为左值、运算符、右值）
// 返回: string "1"或"0", bool 是否求值成功
func docxEvalCompareField(args []string) (string, bool) {
	if len(args) < 3 {
		return "", false
	}
	lhs, op, rhs := args[0], args[1], args[2]
	if len(args) > 3 {
		rhs = strings.Join(args[2:], " ")
	}
	cond, ok := docxEvalIfCond(lhs, op, rhs)
	if !ok {
		return "", false
	}
	if cond {
		return "1", true
	}
	return "0", true
}

// docxParseQuoteCodePoint 解析QUOTE域未加引号的十进制或0x十六进制字符码点（排除UTF-16代理项并支持常见控制码）
// 入参: raw 未加引号的原始参数串
// 返回: string 对应字符文本, bool 是否为合法字符码点
func docxParseQuoteCodePoint(raw string) (string, bool) {
	trimmed := strings.TrimSpace(raw)
	if trimmed == "" {
		return "", false
	}
	var code int64
	var err error
	if len(trimmed) > 2 && (strings.HasPrefix(trimmed, "0x") || strings.HasPrefix(trimmed, "0X")) {
		hexPart := trimmed[2:]
		if hexPart == "" || hexPart[0] == '+' || hexPart[0] == '-' {
			return "", false
		}
		for i := 0; i < len(hexPart); i++ {
			c := hexPart[i]
			if !((c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F')) {
				return "", false
			}
		}
		code, err = strconv.ParseInt(hexPart, 16, 32)
	} else {
		code, err = strconv.ParseInt(trimmed, 10, 32)
		if err == nil && strconv.FormatInt(code, 10) != trimmed {
			return "", false
		}
	}
	if err != nil || code <= 0 || code > 0x10FFFF {
		return "", false
	}
	if code >= 0xD800 && code <= 0xDFFF {
		return "", false
	}
	switch code {
	case 9:
		return "\t", true
	case 10, 11, 13:
		return "\n", true
	}
	if code < 32 {
		return "", false
	}
	return string(rune(code)), true
}

// docxEvalQuoteField 求值Word的QUOTE文本域（区分引号字面量与未加引号字符码点、直接拼接多参数并支持日期与文本格式开关）
// 入参: fp 解析后的域指令结构
// 返回: string 求值后的文本
func docxEvalQuoteField(fp docxFieldParsed) string {
	var sb strings.Builder
	for i, arg := range fp.args {
		isQuoted := i < len(fp.argQuoted) && fp.argQuoted[i]
		if !isQuoted {
			if chStr, ok := docxParseQuoteCodePoint(arg); ok {
				sb.WriteString(chStr)
				continue
			}
		}
		sb.WriteString(arg)
	}
	val := sb.String()
	if dtFmt, ok := fp.switches[`\@`]; ok && dtFmt != "" {
		val = docxFormatDateField(val, dtFmt, false)
	}
	return docxFormatFieldText(val, fp.switches[`\*`])
}

// docxLookupAutoText 在文档Glossary词条库中按名称大小写不敏感查找AutoText或构建基块纯文本
// 入参: glossary 文档构建基块库指针, name 目标词条名称
// 返回: string 词条文本内容, bool 是否命中词条
func docxLookupAutoText(glossary *WordGlossary, name string) (string, bool) {
	if glossary == nil {
		return "", false
	}
	target := strings.TrimSpace(name)
	if target == "" {
		return "", false
	}
	for _, entry := range glossary.Entries {
		if strings.EqualFold(strings.TrimSpace(entry.Name), target) {
			return strings.TrimSpace(docxBlocksPlainText(entry.Blocks)), true
		}
	}
	return "", false
}

// docxNormalizeTaskCommentAnchorID 将MS-OTASKXML中CommentAnchor/@id（有符号32位十进制或十六进制）规范化为8位大写十六进制durableId键
// 入参: raw 原始CommentAnchor的id属性文本
// 返回: string 规范化后的大写键值
func docxNormalizeTaskCommentAnchorID(raw string) string {
	s := strings.TrimSpace(raw)
	if s == "" {
		return ""
	}
	if v, err := strconv.ParseInt(s, 10, 64); err == nil && v >= -0x80000000 && v <= 0xFFFFFFFF {
		return docxFormatHexUpper(uint64(uint32(v)), 8)
	}
	if len(s) <= 8 && s[0] != '+' && s[0] != '-' {
		if v, err := strconv.ParseUint(s, 16, 32); err == nil {
			return docxFormatHexUpper(v, 8)
		}
	}
	return strings.ToUpper(s)
}

// docxNormalizeDurableIDKey 将批注durableId规范化为8位大写十六进制查找键
// 入参: raw 原始durableId字符串
// 返回: string 规范化后的大写查找键
func docxNormalizeDurableIDKey(raw string) string {
	s := strings.TrimSpace(raw)
	if s == "" {
		return ""
	}
	if len(s) <= 8 && s[0] != '+' && s[0] != '-' {
		if v, err := strconv.ParseUint(s, 16, 32); err == nil {
			return docxFormatHexUpper(v, 8)
		}
	}
	return strings.ToUpper(s)
}

// docxInjectCommentExtNS 将根元素或父元素声明且被extLst片段实际引用的第三方xmlns前缀声明补写至extLst开标签
// 入参: rawExt 捕获的extLst原始XML片段, scopeNS 祖先元素上收集的第三方(prefix,uri)命名空间声明列表
// 返回: []byte 注入缺失第三方xmlns声明后的extLst XML片段
func docxInjectCommentExtNS(rawExt []byte, scopeNS [][2]string) []byte {
	if len(rawExt) == 0 || len(scopeNS) == 0 {
		return rawExt
	}
	gt := bytes.IndexByte(rawExt, '>')
	if gt <= 0 {
		return rawExt
	}
	openTag := rawExt[:gt]
	latest := make(map[string]string, len(scopeNS))
	order := make([]string, 0, len(scopeNS))
	for _, pair := range scopeNS {
		pfx := pair[0]
		if pfx == "" || pfx == "w16cex" || pfx == "w16" || pfx == "cr" || pfx == "mc" {
			continue
		}
		if _, seen := latest[pfx]; !seen {
			order = append(order, pfx)
		}
		latest[pfx] = pair[1]
	}
	var nsBuf bytes.Buffer
	for _, pfx := range order {
		declKey := []byte("xmlns:" + pfx + "=")
		if bytes.Contains(openTag, declKey) {
			continue
		}
		if !bytes.Contains(rawExt, []byte(pfx+":")) {
			continue
		}
		nsBuf.WriteString(" xmlns:")
		nsBuf.WriteString(pfx)
		nsBuf.WriteString(`="`)
		writeXMLEscaped(&nsBuf, latest[pfx])
		nsBuf.WriteByte('"')
	}
	if nsBuf.Len() == 0 {
		return rawExt
	}
	insertAt := gt
	if rawExt[gt-1] == '/' {
		insertAt = gt - 1
	}
	out := make([]byte, 0, len(rawExt)+nsBuf.Len())
	out = append(out, rawExt[:insertAt]...)
	out = append(out, nsBuf.Bytes()...)
	out = append(out, rawExt[insertAt:]...)
	return out
}

// docxInstrHasDynamicPlaceholder 判断规范化后的域指令是否包含动态占位符或需推迟至动态阶段求值的嵌套子域
// 入参: normExpr 经docxNormalizeDynamicFieldExpr规范化后的域指令串
// 返回: bool 是否包含动态占位符或动态子域
func docxInstrHasDynamicPlaceholder(normExpr string) bool {
	if strings.Contains(normExpr, docxFieldPageToken) ||
		strings.Contains(normExpr, docxFieldNumPagesToken) ||
		strings.Contains(normExpr, docxFieldNumWordsToken) ||
		strings.Contains(normExpr, docxFieldNumCharsToken) ||
		strings.Contains(normExpr, docxFieldSectionPagesToken) ||
		strings.Contains(normExpr, docxFieldSectionToken) ||
		strings.Contains(normExpr, docxFieldPageRefPrefix) ||
		strings.Contains(normExpr, docxFieldStyleRefPrefix) ||
		strings.Contains(normExpr, docxFieldRefPrefix) ||
		strings.Contains(normExpr, docxFieldNoteRefPrefix) ||
		strings.Contains(normExpr, docxFieldIfPagePrefix) ||
		strings.Contains(normExpr, docxFieldComparePrefix) ||
		strings.Contains(normExpr, docxFieldAutoTextPrefix) ||
		strings.Contains(normExpr, docxFieldDocVarPrefix) ||
		strings.Contains(normExpr, docxFieldDocPropPrefix) {
		return true
	}
	for bi := 0; bi < len(normExpr); bi++ {
		if normExpr[bi] == '{' {
			if endB := docxFindMatchingBrace(normExpr, bi); endB > bi {
				subCmd := docxParseFieldInstruction(strings.TrimSpace(normExpr[bi+1 : endB])).cmd
				switch subCmd {
				case "DATE", "TIME", "PAGE", "NUMPAGES", "NUMWORDS", "NUMCHARS", "SECTION", "SECTIONPAGES", "PAGEREF", "STYLEREF", "REF", "NOTEREF", "IF", "COMPARE", "AUTOTEXT", "QUOTE", "DOCVARIABLE", "DOCPROPERTY", "SEQ", "INCLUDETEXT", "=":
					return true
				}
			}
		}
	}
	return false
}

// docxParseDocumentTasksXML 按Microsoft [MS-OTASKXML]规范解析word/tasks.xml部件并按批注durableId重放任务历史事件
// 入参: data word/tasks.xml原始字节切片
// 返回: map[string]*WordCommentTask 大写durableId到任务元数据的映射表
func docxParseDocumentTasksXML(data []byte) map[string]*WordCommentTask {
	data = stripUTF8BOM(data)
	if len(data) == 0 {
		return nil
	}
	sc := acquireXMLScanner(data)
	defer releaseXMLScanner(sc)
	res := make(map[string]*WordCommentTask)
	var curTask *WordCommentTask
	var curAnchorKeys []string
	inTask := false
	inAnchor := false
	inHistory := false
	inEvent := false
	deleted := false
	parseUser := func(s *xmlScanner) WordCommentTaskUser {
		u := WordCommentTaskUser{
			Author:     s.attrValue("userName"),
			UserID:     s.attrValue("userId"),
			ProviderID: s.attrValue("userProvider"),
		}
		if strings.ContainsRune(u.UserID, '@') {
			u.Email = u.UserID
		}
		return u
	}
	sameUser := func(a, b WordCommentTaskUser) bool {
		if a.UserID != "" && b.UserID != "" {
			return strings.EqualFold(a.UserID, b.UserID)
		}
		if a.Email != "" && b.Email != "" {
			return strings.EqualFold(a.Email, b.Email)
		}
		return a.Author != "" && strings.EqualFold(a.Author, b.Author)
	}
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			local := strings.ToLower(string(sc.local))
			switch local {
			case "task":
				if sc.kind == xmlStart {
					curTask = &WordCommentTask{ID: sc.attrValue("id")}
					curAnchorKeys = nil
					inTask = true
					inAnchor = false
					inHistory = false
					inEvent = false
					deleted = false
				}
			case "anchor":
				if inTask && sc.kind == xmlStart {
					inAnchor = true
				}
			case "comment":
				if inAnchor {
					if cid := sc.attrValue("id"); cid != "" {
						norm := docxNormalizeTaskCommentAnchorID(cid)
						if norm != "" {
							curAnchorKeys = append(curAnchorKeys, norm)
						}
					}
				}
			case "history":
				if inTask && sc.kind == xmlStart {
					inHistory = true
				}
			case "event":
				if inHistory && sc.kind == xmlStart {
					inEvent = true
				}
			case "settitle":
				if inEvent && curTask != nil {
					if v, ok := sc.attrString("title"); ok {
						curTask.Title = v
					}
				}
			case "assign":
				if inEvent && curTask != nil {
					u := parseUser(sc)
					if u.Author != "" || u.UserID != "" || u.Email != "" {
						exists := false
						for _, ex := range curTask.AssignedTo {
							if sameUser(ex, u) {
								exists = true
								break
							}
						}
						if !exists {
							curTask.AssignedTo = append(curTask.AssignedTo, u)
						}
					}
				}
			case "unassign":
				if inEvent && curTask != nil {
					u := parseUser(sc)
					kept := curTask.AssignedTo[:0]
					for _, ex := range curTask.AssignedTo {
						if !sameUser(ex, u) {
							kept = append(kept, ex)
						}
					}
					curTask.AssignedTo = kept
				}
			case "unassignall":
				if inEvent && curTask != nil {
					curTask.AssignedTo = nil
				}
			case "schedule":
				if inEvent && curTask != nil {
					if v, ok := sc.attrString("startDate"); ok {
						curTask.StartDate = v
					} else {
						curTask.StartDate = ""
					}
					if v, ok := sc.attrString("dueDate"); ok {
						curTask.DueDate = v
					} else {
						curTask.DueDate = ""
					}
				}
			case "progress":
				if inEvent && curTask != nil {
					if v, ok := parseIntBytes(attrOrEmpty(sc, "percentComplete")); ok {
						curTask.Progress = int(v)
						curTask.Completed = curTask.Progress >= 100
					}
				}
			case "priority":
				if inEvent && curTask != nil {
					if v, ok := parseIntBytes(attrOrEmpty(sc, "value")); ok {
						curTask.Priority = int(v)
					}
				}
			case "delete":
				if inEvent {
					deleted = true
				}
			case "undelete":
				if inEvent {
					deleted = false
				}
			}
		case xmlEnd:
			local := strings.ToLower(string(sc.local))
			switch local {
			case "anchor":
				inAnchor = false
			case "event":
				inEvent = false
			case "history":
				inHistory = false
				inEvent = false
			case "task":
				if curTask != nil && !deleted && len(curAnchorKeys) > 0 {
					for _, k := range curAnchorKeys {
						res[k] = curTask
					}
				}
				curTask = nil
				curAnchorKeys = nil
				inTask = false
				inAnchor = false
				inHistory = false
				inEvent = false
				deleted = false
			}
		}
	}
	if len(res) == 0 {
		return nil
	}
	return res
}

// docxParseCommentExtMetadata 按Microsoft [MS-OREACTXML]规范解析w16cex:commentExtensible扩展子树中的批注表情反应元数据
// 入参: rawExt 原始扩展XML字节切片
// 返回: []WordCommentReaction 批注表情反应切片
func docxParseCommentExtMetadata(rawExt []byte) []WordCommentReaction {
	if len(rawExt) == 0 {
		return nil
	}
	sc := acquireXMLScanner(rawExt)
	defer releaseXMLScanner(sc)
	var reactions []WordCommentReaction
	var curRx *WordCommentReaction
	inReactions := false
	inReactionInfo := false
	curReactionDateUTC := ""
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			local := strings.ToLower(string(sc.local))
			switch local {
			case "reactions":
				if sc.kind == xmlStart {
					inReactions = true
				}
			case "reaction":
				curRx = nil
				inReactionInfo = false
				curReactionDateUTC = ""
				rtype := sc.attrValue("reactionType")
				if rtype != "" {
					reactions = append(reactions, WordCommentReaction{Type: rtype})
					if sc.kind == xmlStart {
						curRx = &reactions[len(reactions)-1]
					}
				}
			case "reactioninfo":
				if curRx == nil {
					continue
				}
				du := sc.attrValue("dateUtc")
				if sc.kind == xmlStart {
					inReactionInfo = true
					curReactionDateUTC = du
				}
			case "user":
				if curRx != nil && (inReactionInfo || inReactions) {
					u := WordCommentReactionUser{
						Author:     sc.attrValue("userName"),
						UserID:     sc.attrValue("userId"),
						ProviderID: sc.attrValue("userProvider"),
						DateUTC:    sc.attrValue("dateUtc"),
					}
					if u.DateUTC == "" && inReactionInfo {
						u.DateUTC = curReactionDateUTC
					}
					if strings.ContainsRune(u.UserID, '@') {
						u.Email = u.UserID
					}
					if u.Author != "" || u.UserID != "" {
						curRx.Users = append(curRx.Users, u)
					}
				}
			}
		case xmlEnd:
			local := strings.ToLower(string(sc.local))
			switch local {
			case "reactioninfo":
				inReactionInfo = false
				curReactionDateUTC = ""
			case "reaction":
				curRx = nil
				inReactionInfo = false
				curReactionDateUTC = ""
			case "reactions":
				inReactions = false
				curRx = nil
				inReactionInfo = false
				curReactionDateUTC = ""
			}
		}
	}
	return reactions
}

// docxEvalExternalIncludeFields 仅在显式配置WordDocument.ExternalIncludeFunc时安全求值全文档（含文本框、注音、脚注、尾注与批注）INCLUDETEXT与INCLUDEPICTURE域
// 入参: d 目标WordDocument指针
func docxEvalExternalIncludeFields(d *WordDocument) {
	if d == nil || d.ExternalIncludeFunc == nil {
		return
	}
	maxImgW := docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	if len(d.Sections) > 0 && d.Sections[0] != nil {
		if sw := d.Sections[0].PageWidth - d.Sections[0].MarginLeft - d.Sections[0].MarginRight; sw > 36.0 {
			maxImgW = sw
		}
	}
	var walkBlocks func(blks []WordBlock)
	var walkShape func(sh *WordShape)
	var walkRuns func(runs []WordRun)
	walkShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		walkBlocks(sh.Blocks)
		for _, ch := range sh.Children {
			walkShape(ch)
		}
	}
	walkRuns = func(runs []WordRun) {
		for ri := range runs {
			r := &runs[ri]
			if r.SDT != nil {
				walkRuns(r.SDT.Runs)
				walkBlocks(r.SDT.Blocks)
			}
			if r.Ruby != nil {
				walkRuns(r.Ruby.Base)
				walkRuns(r.Ruby.RubyText)
			}
			if r.Shape != nil {
				walkShape(r.Shape)
			}
			if r.VML != nil && len(r.VML.textBoxes) > 0 {
				keys := make([]string, 0, len(r.VML.textBoxes))
				for k := range r.VML.textBoxes {
					keys = append(keys, k)
				}
				sort.Strings(keys)
				for _, k := range keys {
					walkBlocks(r.VML.textBoxes[k])
				}
			}
			if r.FieldInstr == "" || r.FieldLocked {
				continue
			}
			fp := docxParseFieldInstruction(strings.TrimSpace(r.FieldInstr))
			switch fp.cmd {
			case "INCLUDETEXT":
				if len(fp.args) == 0 {
					continue
				}
				target := strings.TrimSpace(fp.args[0])
				bm := ""
				if len(fp.args) >= 2 {
					bm = strings.TrimSpace(fp.args[1])
				}
				if data, err := d.ExternalIncludeFunc("text", target, bm); err == nil {
					r.Text = docxFormatFieldText(string(data), fp.switches[`\*`])
				}
			case "INCLUDEPICTURE":
				if len(fp.args) == 0 {
					continue
				}
				target := strings.TrimSpace(fp.args[0])
				if data, err := d.ExternalIncludeFunc("picture", target, ""); err == nil && len(data) > 0 {
					det := detectSceneImageFormat(data, "")
					if det == "" {
						det = "png"
					}
					if r.Image == nil {
						if det == "svg" {
							if im, serr := docxBuildSVGImageFromBytes(data, 0, 0); serr == nil {
								r.Image = im
							}
						} else {
							w, h := 144.0, 108.0
							if info, perr := baseimg.Probe(data); perr == nil && info.Width > 0 && info.Height > 0 {
								dpiX, dpiY := info.DPIX, info.DPIY
								if dpiX <= 0 {
									dpiX = 96.0
								}
								if dpiY <= 0 {
									dpiY = 96.0
								}
								w = float64(info.Width) * 72.0 / dpiX
								h = float64(info.Height) * 72.0 / dpiY
								if w > maxImgW && w > 0 {
									scale := maxImgW / w
									w *= scale
									h *= scale
								}
							}
							r.Image = &WordImage{
								Data:   bytes.Clone(data),
								Format: det,
								Width:  w,
								Height: h,
								Inline: true,
							}
						}
					} else if det == "svg" {
						if pngData, _, _, serr := buildSVGBlipFallbackPNG(data, r.Image.Width, r.Image.Height); serr == nil {
							r.Image.Data = pngData
							r.Image.Format = "png"
							r.Image.SVGData = bytes.Clone(data)
						}
					} else {
						r.Image.Data = bytes.Clone(data)
						r.Image.Format = det
						r.Image.SVGData = nil
					}
				}
			}
		}
	}
	walkBlocks = func(blks []WordBlock) {
		for i := range blks {
			b := &blks[i]
			if b.Paragraph != nil {
				walkRuns(b.Paragraph.Runs)
			}
			if b.Table != nil {
				for ri := range b.Table.Rows {
					for ci := range b.Table.Rows[ri].Cells {
						walkBlocks(b.Table.Rows[ri].Cells[ci].Blocks)
					}
				}
			}
			if b.SDT != nil {
				walkBlocks(b.SDT.Blocks)
				walkRuns(b.SDT.Runs)
			}
			if b.AltChunk != nil {
				walkBlocks(b.AltChunk.Blocks)
			}
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		walkBlocks(sec.Blocks)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				walkBlocks(hf.Blocks)
			}
		}
	}
	for i := range d.Footnotes {
		walkBlocks(d.Footnotes[i].Blocks)
	}
	for i := range d.Endnotes {
		walkBlocks(d.Endnotes[i].Blocks)
	}
	for i := range d.Comments {
		walkBlocks(d.Comments[i].Blocks)
	}
}

// docxParseRichIfBranches 按词法切分IF域指令段的富文本Run切片，提取条件三元组与保留样式/链接/图片的真假分支切片
// 入参: runs IF域指令段内采集到的原始富文本子项切片
// 返回: string 左值, string 运算符, string 右值, []docxRawChild 真分支富文本切片, []docxRawChild 假分支富文本切片, bool 是否成功解析
func docxParseRichIfBranches(runs []docxRawChild) (string, string, string, []docxRawChild, []docxRawChild, bool) {
	if len(runs) == 0 {
		return "", "", "", nil, nil, false
	}
	var args [][]docxRawChild
	var argQuoted []bool
	var cur []docxRawChild
	inQuote := false
	curQuoted := false
	hasCur := false
	flushArg := func() {
		if hasCur || len(cur) > 0 {
			args = append(args, cur)
			argQuoted = append(argQuoted, curQuoted)
			cur = nil
			curQuoted = false
			hasCur = false
		}
	}
	appendTextSeg := func(base docxRawChild, seg string) {
		if seg == "" {
			return
		}
		cp := base
		cp.text = seg
		cp.img = nil
		cp.shape = nil
		cp.chart = nil
		cp.smartArt = nil
		cp.vml = nil
		cur = append(cur, cp)
		hasCur = true
	}
	for _, rc := range runs {
		if rc.img != nil || rc.shape != nil || rc.chart != nil || rc.smartArt != nil || rc.vml != nil || rc.math != nil || rc.ruby != nil {
			cur = append(cur, rc)
			hasCur = true
			continue
		}
		s := rc.text
		segStart := 0
		for i := 0; i < len(s); i++ {
			ch := s[i]
			if ch == '\\' && inQuote && i+1 < len(s) && (s[i+1] == '"' || s[i+1] == '\\') {
				appendTextSeg(rc, s[segStart:i])
				appendTextSeg(rc, s[i+1:i+2])
				i++
				segStart = i + 1
				continue
			}
			if ch == '"' {
				appendTextSeg(rc, s[segStart:i])
				inQuote = !inQuote
				if inQuote {
					curQuoted = true
				}
				hasCur = true
				segStart = i + 1
				continue
			}
			if !inQuote && (ch == ' ' || ch == '\t' || ch == '\r' || ch == '\n') {
				appendTextSeg(rc, s[segStart:i])
				flushArg()
				segStart = i + 1
				continue
			}
		}
		appendTextSeg(rc, s[segStart:])
	}
	flushArg()
	argPlain := func(items []docxRawChild) string {
		var sb strings.Builder
		for _, it := range items {
			sb.WriteString(it.text)
		}
		return sb.String()
	}
	if len(args) < 5 || !strings.EqualFold(strings.TrimSpace(argPlain(args[0])), "IF") {
		return "", "", "", nil, nil, false
	}
	lhs := argPlain(args[1])
	op := strings.TrimSpace(argPlain(args[2]))
	rhs := argPlain(args[3])
	trueRaw := args[4]
	var falseRaw []docxRawChild
	if len(args) >= 6 {
		cand := strings.TrimSpace(argPlain(args[5]))
		if !docxIsFieldSwitchToken(cand, argQuoted[5]) {
			falseRaw = args[5]
		}
	}
	return lhs, op, rhs, trueRaw, falseRaw, true
}

// docxSplitEQArgs 将EQ域括号内的逗号或分号分隔参数按嵌套括号安全切分
// 入参: body 括号内部参数串
// 返回: []string 顶层参数切片
func docxSplitEQArgs(body string) []string {
	var args []string
	depth := 0
	start := 0
	for i := 0; i < len(body); i++ {
		switch body[i] {
		case '(':
			depth++
		case ')':
			if depth > 0 {
				depth--
			}
		case ',', ';':
			if depth == 0 {
				args = append(args, strings.TrimSpace(body[start:i]))
				start = i + 1
			}
		}
	}
	args = append(args, strings.TrimSpace(body[start:]))
	return args
}

// docxParseEQFirstOp 从EQ域指令体提取首个排版开关命令、选项子开关与括号参数列表
// 入参: raw EQ指令全文或子片段
// 返回: string 命令字母(f/r/s/o/b/a), string 开关修饰字符串, []string 参数列表, bool 是否匹配
func docxParseEQFirstOp(raw string) (string, string, []string, bool) {
	s := strings.TrimSpace(raw)
	if len(s) >= 2 && strings.EqualFold(s[:2], "EQ") && (len(s) == 2 || s[2] == ' ' || s[2] == '\\') {
		s = strings.TrimSpace(s[2:])
	}
	bs := strings.IndexByte(s, '\\')
	if bs < 0 || bs+1 >= len(s) {
		return "", "", nil, false
	}
	cmd := strings.ToLower(s[bs+1 : bs+2])
	rest := s[bs+2:]
	lp := -1
	for i := 0; i < len(rest); {
		if rest[i] == '\\' && i+1 < len(rest) {
			if rest[i+1] == '(' {
				i += 2
				continue
			}
			i++
			continue
		}
		if rest[i] == '(' {
			lp = i
			break
		}
		i++
	}
	if lp < 0 {
		return "", "", nil, false
	}
	opts := strings.TrimSpace(rest[:lp])
	depth := 0
	rp := -1
	for i := lp; i < len(rest); i++ {
		if rest[i] == '(' {
			depth++
		} else if rest[i] == ')' {
			depth--
			if depth == 0 {
				rp = i
				break
			}
		}
	}
	if rp < 0 {
		return "", "", nil, false
	}
	return cmd, opts, docxSplitEQArgs(rest[lp+1 : rp]), true
}

// docxEQPlainText 将EQ排版域指令转换为可读纯文本表示（用于搜索、文本提取与回退显示）
// 入参: rawInstr EQ域指令全文
// 返回: string 纯文本表示
func docxEQPlainText(rawInstr string) string {
	return docxEQPlainTextDepth(rawInstr, 0)
}

// docxEQFindOptionASCII 在EQ开关串中按ASCII大小写无关查找目标开关位置并返回其后紧邻的字节偏移
// 入参: opts EQ域开关串, flag 目标ASCII开关前缀（小写，如`\lc\`或`\co`）
// 返回: int 开关值起始字节偏移，未找到返回-1
func docxEQFindOptionASCII(opts, flag string) int {
	n := len(flag)
	if n == 0 || len(opts) < n {
		return -1
	}
	for i := 0; i <= len(opts)-n; i++ {
		match := true
		for j := 0; j < n; j++ {
			c := opts[i+j]
			if c >= 'A' && c <= 'Z' {
				c += 'a' - 'A'
			}
			if c != flag[j] {
				match = false
				break
			}
		}
		if match {
			return i + n
		}
	}
	return -1
}

// docxEQExtractBracketOption 从EQ括号域开关串中按完整UTF-8码点提取\bc\、\lc\或\rc\指定的括号字符
// 入参: opts EQ域开关串, flag 括号开关前缀（`\bc\`、`\lc\`或`\rc\`）
// 返回: string 提取的完整括号字符, bool 是否命中
func docxEQExtractBracketOption(opts, flag string) (string, bool) {
	pos := docxEQFindOptionASCII(opts, flag)
	if pos < 0 || pos >= len(opts) {
		return "", false
	}
	r, sz := utf8.DecodeRuneInString(opts[pos:])
	if sz <= 0 || (r == utf8.RuneError && sz == 1) {
		return "", false
	}
	return opts[pos : pos+sz], true
}

// docxEQClosingBracket 返回左括号对应的配对右括号，非配对符号原样返回
// 入参: open 左括号字符
// 返回: string 配对右括号字符
func docxEQClosingBracket(open string) string {
	switch open {
	case "(":
		return ")"
	case "[":
		return "]"
	case "{":
		return "}"
	case "<":
		return ">"
	case "〔":
		return "〕"
	case "【":
		return "】"
	case "（":
		return "）"
	case "［":
		return "］"
	case "｛":
		return "｝"
	case "《":
		return "》"
	case "〈":
		return "〉"
	case "「":
		return "」"
	case "『":
		return "』"
	case "〖":
		return "〗"
	case "〘":
		return "〙"
	case "〚":
		return "〛"
	case "⟨":
		return "⟩"
	case "⌈":
		return "⌉"
	case "⌊":
		return "⌋"
	default:
		return open
	}
}

// docxEQExtractBrackets 从EQ括号域开关串解析左右括号字符（支持\bc\双侧配对与\lc\/\rc\单侧覆写）
// 入参: opts EQ域开关串
// 返回: string 左括号字符, string 右括号字符
func docxEQExtractBrackets(opts string) (string, string) {
	lc, rc := "(", ")"
	if v, ok := docxEQExtractBracketOption(opts, `\bc\`); ok {
		lc = v
		rc = docxEQClosingBracket(v)
	}
	if v, ok := docxEQExtractBracketOption(opts, `\lc\`); ok {
		lc = v
	}
	if v, ok := docxEQExtractBracketOption(opts, `\rc\`); ok {
		rc = v
	}
	return lc, rc
}

// docxEQExtractColsOption 从EQ数组域开关串opts中解析\co列数参数（缺省返回1）
// 入参: opts EQ域开关串
// 返回: int 合法列数（至少为1）
func docxEQExtractColsOption(opts string) int {
	pos := docxEQFindOptionASCII(opts, `\co`)
	if pos < 0 || pos >= len(opts) {
		return 1
	}
	rest := opts[pos:]
	j := 0
	for j < len(rest) && rest[j] >= '0' && rest[j] <= '9' {
		j++
	}
	if j > 0 {
		if v, err := strconv.Atoi(rest[:j]); err == nil && v > 0 {
			return v
		}
	}
	return 1
}

// docxEQPlainTextDepth 带嵌套深度限制将EQ排版域指令转换为可读纯文本表示
// 入参: rawInstr EQ域指令全文, depth 当前递归深度
// 返回: string 纯文本表示
func docxEQPlainTextDepth(rawInstr string, depth int) string {
	if depth >= docxMaxEQDepth {
		return strings.TrimSpace(rawInstr)
	}
	cmd, opts, args, ok := docxParseEQFirstOp(rawInstr)
	if !ok {
		s := strings.TrimSpace(rawInstr)
		if len(s) >= 2 && strings.EqualFold(s[:2], "EQ") {
			return strings.TrimSpace(s[2:])
		}
		return s
	}
	cleanArg := func(a string) string {
		if strings.Contains(a, `\`) && strings.Contains(a, "(") {
			return docxEQPlainTextDepth(a, depth+1)
		}
		return strings.TrimSpace(a)
	}
	switch cmd {
	case "f":
		if len(args) >= 2 {
			return cleanArg(args[0]) + "/" + cleanArg(args[1])
		}
	case "r":
		if len(args) >= 2 {
			return cleanArg(args[0]) + "√(" + cleanArg(args[1]) + ")"
		}
		if len(args) == 1 {
			return "√(" + cleanArg(args[0]) + ")"
		}
	case "s":
		if len(args) == 1 {
			return cleanArg(args[0])
		}
		var parts []string
		for _, a := range args {
			parts = append(parts, cleanArg(a))
		}
		return strings.Join(parts, "")
	case "o":
		circled := map[string]string{
			"1": "①", "2": "②", "3": "③", "4": "④", "5": "⑤", "6": "⑥", "7": "⑦", "8": "⑧", "9": "⑨", "10": "⑩",
			"11": "⑪", "12": "⑫", "13": "⑬", "14": "⑭", "15": "⑮", "16": "⑯", "17": "⑰", "18": "⑱", "19": "⑲", "20": "⑳",
		}
		hasCircle := false
		inner := ""
		for _, a := range args {
			ca := cleanArg(a)
			if ca == "○" || ca == "◯" || ca == "〇" || ca == "O" {
				hasCircle = true
			} else if ca != "" {
				inner = ca
			}
		}
		if hasCircle && inner != "" {
			if c, hit := circled[inner]; hit {
				return c
			}
			return "(" + inner + ")"
		}
		var parts []string
		for _, a := range args {
			parts = append(parts, cleanArg(a))
		}
		return strings.Join(parts, "")
	case "b":
		lc, rc := docxEQExtractBrackets(opts)
		if len(args) > 0 {
			return lc + cleanArg(args[0]) + rc
		}
	case "a":
		var parts []string
		for _, a := range args {
			parts = append(parts, cleanArg(a))
		}
		return strings.Join(parts, " ")
	}
	return strings.TrimSpace(rawInstr)
}

// docxMeasureEQField 计算EQ排版域在排版行内的精确宽度、基线上升高度与下降深度
// 入参: rawInstr EQ域指令, fonts 字体目录, fam 字族名, fontSize 字号pt, bold 是否粗体, italic 是否斜体
// 返回: float64 宽度, float64 上升高度, float64 下降深度
func docxMeasureEQField(rawInstr string, fonts *fontCatalog, fam string, fontSize float64, bold, italic bool) (float64, float64, float64) {
	cmd, opts, args, ok := docxParseEQFirstOp(rawInstr)
	if !ok {
		return 0, 0, 0
	}
	asc, desc, _ := fonts.lineMetrics(fam, bold, italic, fontSize)
	subSz := math.Max(fontSize*0.72, 5.0)
	sAsc, sDesc, _ := fonts.lineMetrics(fam, bold, italic, subSz)
	plain := func(a string) string {
		if strings.Contains(a, `\`) && strings.Contains(a, "(") {
			return docxEQPlainText(a)
		}
		return strings.TrimSpace(a)
	}
	switch cmd {
	case "f":
		if len(args) >= 2 {
			w1 := fonts.measureText(fam, bold, italic, subSz, plain(args[0]))
			w2 := fonts.measureText(fam, bold, italic, subSz, plain(args[1]))
			return math.Max(w1, w2) + 4.0, sAsc + sDesc + fontSize*0.32, sAsc + sDesc - fontSize*0.18
		}
	case "r":
		rad := ""
		deg := ""
		if len(args) >= 2 {
			deg, rad = plain(args[0]), plain(args[1])
		} else if len(args) == 1 {
			rad = plain(args[0])
		}
		rw := fonts.measureText(fam, bold, italic, fontSize, rad)
		dw := 0.0
		if deg != "" {
			dw = fonts.measureText(fam, bold, italic, subSz*0.85, deg)
		}
		return math.Max(dw, fontSize*0.55) + rw + 4.0, asc + 3.0, desc + 1.0
	case "s":
		if len(args) >= 1 {
			w := fonts.measureText(fam, bold, italic, subSz, plain(args[0]))
			return w + 1.0, asc + fontSize*0.25, desc + fontSize*0.15
		}
	case "o":
		maxW := fontSize * 1.15
		for _, a := range args {
			ca := plain(a)
			if ca == "○" || ca == "◯" || ca == "〇" {
				continue
			}
			w := fonts.measureText(fam, bold, italic, subSz, ca)
			if w+4.0 > maxW {
				maxW = w + 4.0
			}
		}
		return maxW, math.Max(asc, maxW*0.65), math.Max(desc, maxW*0.25)
	case "b":
		if len(args) >= 1 {
			lc, rc := docxEQExtractBrackets(opts)
			iw := fonts.measureText(fam, bold, italic, fontSize, lc+plain(args[0])+rc)
			return iw + 1.0, asc + 1.5, desc + 1.5
		}
	case "a":
		if len(args) >= 1 {
			cols := docxEQExtractColsOption(opts)
			rows := (len(args) + cols - 1) / cols
			maxCW := 0.0
			for _, a := range args {
				cw := fonts.measureText(fam, bold, italic, subSz, plain(a))
				if cw > maxCW {
					maxCW = cw
				}
			}
			totalW := float64(cols)*(maxCW+4.0) + 2.0
			rowH := sAsc + sDesc + 2.0
			totalH := float64(rows) * rowH
			return totalW, totalH*0.5 + fontSize*0.25, math.Max(desc, totalH*0.5-fontSize*0.25)
		}
	}
	return 0, 0, 0
}

// docxRenderEQFieldElements 将EQ排版域（分数/根号/上下标/带圈字符/括号/数组）矢量渲染为SceneElement切片
// 入参: rawInstr EQ域指令, fonts 字体目录, fam 字族名, fontSize 字号pt, bold 是否粗体, italic 是否斜体, clr 文本颜色, x 起始X坐标, baseY 基线Y坐标
// 返回: []SceneElement 渲染后的场景元素切片
func docxRenderEQFieldElements(rawInstr string, fonts *fontCatalog, fam string, fontSize float64, bold, italic bool, clr gfxgo.Color, x, baseY float64) []SceneElement {
	cmd, opts, args, ok := docxParseEQFirstOp(rawInstr)
	if !ok {
		return nil
	}
	asc, desc, _ := fonts.lineMetrics(fam, bold, italic, fontSize)
	subSz := math.Max(fontSize*0.72, 5.0)
	sAsc, sDesc, _ := fonts.lineMetrics(fam, bold, italic, subSz)
	plain := func(a string) string {
		if strings.Contains(a, `\`) && strings.Contains(a, "(") {
			return docxEQPlainText(a)
		}
		return strings.TrimSpace(a)
	}
	thin := &SceneStroke{Paint: SolidScenePaint(clr), Width: math.Max(0.55, fontSize*0.055), Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter}
	switch cmd {
	case "f":
		if len(args) < 2 {
			return nil
		}
		nTxt, dTxt := plain(args[0]), plain(args[1])
		w1 := fonts.measureText(fam, bold, italic, subSz, nTxt)
		w2 := fonts.measureText(fam, bold, italic, subSz, dTxt)
		fw := math.Max(w1, w2) + 4.0
		barY := baseY - fontSize*0.28
		numST := buildSceneText(fonts, x+(fw-w1)*0.5, barY-1.5-sDesc-sAsc, subSz, fam, bold, italic, clr, nTxt)
		numST.Baseline = barY - 1.5 - sDesc
		denST := buildSceneText(fonts, x+(fw-w2)*0.5, barY+1.5, subSz, fam, bold, italic, clr, dTxt)
		denST.Baseline = barY + 1.5 + sAsc
		return []SceneElement{
			{Kind: SceneElementText, Text: numST},
			{Kind: SceneElementPath, Path: &ScenePath{Path: docxLinePath(x+1.0, barY, x+fw-1.0, barY), Stroke: thin, Matrix: gfxgo.Identity(), Opacity: 1}},
			{Kind: SceneElementText, Text: denST},
		}
	case "r":
		rad, deg := "", ""
		if len(args) >= 2 {
			deg, rad = plain(args[0]), plain(args[1])
		} else if len(args) == 1 {
			rad = plain(args[0])
		}
		rw := fonts.measureText(fam, bold, italic, fontSize, rad)
		leadW := fontSize * 0.55
		var out []SceneElement
		if deg != "" {
			dSz := math.Max(subSz*0.85, 4.5)
			dw := fonts.measureText(fam, bold, italic, dSz, deg)
			if dw > leadW {
				leadW = dw
			}
			dAsc, _, _ := fonts.lineMetrics(fam, bold, italic, dSz)
			dst := buildSceneText(fonts, x, baseY-asc*0.55-dAsc, dSz, fam, bold, italic, clr, deg)
			dst.Baseline = baseY - asc*0.55
			out = append(out, SceneElement{Kind: SceneElementText, Text: dst})
		}
		topY := baseY - asc - 2.0
		botY := baseY + desc*0.4
		var pb gfxgo.PathBuilder
		pb.MoveTo(gfxgo.Pt(x+leadW*0.15, baseY-asc*0.35))
		pb.LineTo(gfxgo.Pt(x+leadW*0.55, botY))
		pb.LineTo(gfxgo.Pt(x+leadW, topY))
		pb.LineTo(gfxgo.Pt(x+leadW+rw+3.0, topY))
		out = append(out, SceneElement{Kind: SceneElementPath, Path: &ScenePath{Path: pb.Build(), Stroke: thin, Matrix: gfxgo.Identity(), Opacity: 1}})
		rst := buildSceneText(fonts, x+leadW+1.5, baseY-asc, fontSize, fam, bold, italic, clr, rad)
		rst.Baseline = baseY
		out = append(out, SceneElement{Kind: SceneElementText, Text: rst})
		return out
	case "s":
		if len(args) == 0 {
			return nil
		}
		lowOpts := strings.ToLower(opts)
		dy := 0.0
		if strings.Contains(lowOpts, `\up`) {
			dy = -fontSize * 0.35
		} else if strings.Contains(lowOpts, `\do`) {
			dy = fontSize * 0.2
		}
		txt := plain(args[0])
		st := buildSceneText(fonts, x, baseY+dy-sAsc, subSz, fam, bold, italic, clr, txt)
		st.Baseline = baseY + dy
		return []SceneElement{{Kind: SceneElementText, Text: st}}
	case "o":
		hasCircle := false
		inner := ""
		for _, a := range args {
			ca := plain(a)
			if ca == "○" || ca == "◯" || ca == "〇" {
				hasCircle = true
			} else if ca != "" {
				inner = ca
			}
		}
		if hasCircle {
			inSz := subSz
			if len([]rune(inner)) >= 2 {
				inSz = math.Max(fontSize*0.56, 4.5)
			}
			iw := fonts.measureText(fam, bold, italic, inSz, inner)
			iAsc, iDesc, _ := fonts.lineMetrics(fam, bold, italic, inSz)
			diam := math.Max(fontSize*1.12, iw+4.0)
			cx := x + diam*0.5
			cy := baseY - asc*0.38
			var cp gfxgo.PathBuilder
			addEllipseArcRad(&cp, cx, cy, diam*0.48, diam*0.48, 0, 2*math.Pi, true)
			cp.Close()
			ist := buildSceneText(fonts, cx-iw*0.5, cy-(iAsc+iDesc)*0.5, inSz, fam, bold, italic, clr, inner)
			ist.Baseline = cy - (iAsc+iDesc)*0.5 + iAsc
			return []SceneElement{
				{Kind: SceneElementPath, Path: &ScenePath{Path: cp.Build(), Stroke: thin, Matrix: gfxgo.Identity(), Opacity: 1}},
				{Kind: SceneElementText, Text: ist},
			}
		}
		var out []SceneElement
		maxW := 0.0
		for _, a := range args {
			w := fonts.measureText(fam, bold, italic, fontSize, plain(a))
			if w > maxW {
				maxW = w
			}
		}
		for _, a := range args {
			ca := plain(a)
			w := fonts.measureText(fam, bold, italic, fontSize, ca)
			st := buildSceneText(fonts, x+(maxW-w)*0.5, baseY-asc, fontSize, fam, bold, italic, clr, ca)
			st.Baseline = baseY
			out = append(out, SceneElement{Kind: SceneElementText, Text: st})
		}
		return out
	case "b":
		if len(args) == 0 {
			return nil
		}
		lc, rc := docxEQExtractBrackets(opts)
		txt := lc + plain(args[0]) + rc
		st := buildSceneText(fonts, x, baseY-asc, fontSize, fam, bold, italic, clr, txt)
		st.Baseline = baseY
		return []SceneElement{{Kind: SceneElementText, Text: st}}
	case "a":
		if len(args) == 0 {
			return nil
		}
		cols := docxEQExtractColsOption(opts)
		rows := (len(args) + cols - 1) / cols
		maxCW := 0.0
		for _, a := range args {
			cw := fonts.measureText(fam, bold, italic, subSz, plain(a))
			if cw > maxCW {
				maxCW = cw
			}
		}
		cellW := maxCW + 4.0
		rowH := sAsc + sDesc + 2.0
		topY := baseY - fontSize*0.25 - float64(rows)*rowH*0.5
		var out []SceneElement
		for idx, a := range args {
			r := idx / cols
			c := idx % cols
			ca := plain(a)
			cw := fonts.measureText(fam, bold, italic, subSz, ca)
			ry := topY + float64(r)*rowH
			st := buildSceneText(fonts, x+float64(c)*cellW+(cellW-cw)*0.5, ry, subSz, fam, bold, italic, clr, ca)
			st.Baseline = ry + sAsc
			out = append(out, SceneElement{Kind: SceneElementText, Text: st})
		}
		return out
	}
	return nil
}

// docxExtractCellNumeric 从表格单元格纯文本中提取首个有效数值
// 入参: text 单元格纯文本
// 返回: float64 提取出的数值, bool 是否提取成功
func docxExtractCellNumeric(text string) (float64, bool) {
	cleaned := strings.TrimSpace(text)
	if cleaned == "" {
		return 0, false
	}
	var sb strings.Builder
	hasDigit := false
	for _, r := range cleaned {
		if r == ',' || r == ' ' || r == '$' || r == '¥' || r == '￥' {
			continue
		}
		if (r >= '0' && r <= '9') || r == '.' || r == '-' || r == '+' {
			if r >= '0' && r <= '9' {
				hasDigit = true
			}
			sb.WriteRune(r)
		} else if hasDigit {
			break
		}
	}
	if !hasDigit {
		return 0, false
	}
	v, err := strconv.ParseFloat(sb.String(), 64)
	if err != nil || math.IsNaN(v) || math.IsInf(v, 0) {
		return 0, false
	}
	return v, true
}

// docxParseTableCellRef 解析表格公式中的A1形式列行引用（0基索引）
// 入参: tok A1单元格引用标记
// 返回: int 0基行索引, int 0基列索引, bool 是否解析成功
func docxParseTableCellRef(tok string) (int, int, bool) {
	s := strings.ToUpper(strings.TrimSpace(tok))
	if len(s) < 2 {
		return 0, 0, false
	}
	i := 0
	col := 0
	for i < len(s) && s[i] >= 'A' && s[i] <= 'Z' {
		d := int(s[i]-'A') + 1
		if col > (math.MaxInt-d)/26 {
			return 0, 0, false
		}
		col = col*26 + d
		i++
	}
	if col <= 0 || i >= len(s) {
		return 0, 0, false
	}
	row, err := strconv.Atoi(s[i:])
	if err != nil || row <= 0 {
		return 0, 0, false
	}
	return row - 1, col - 1, true
}

// docxParseR1C1Ref 解析表格公式中的R1C1绝对或相对行列引用（0基索引）
// 入参: tok R1C1单元格引用标记, curR 当前0基行索引, curC 当前0基列索引
// 返回: int 0基行索引, int 0基列索引, bool 是否解析成功
func docxParseR1C1Ref(tok string, curR, curC int) (int, int, bool) {
	s := strings.ToUpper(strings.TrimSpace(tok))
	if len(s) < 2 || s[0] != 'R' {
		return 0, 0, false
	}
	pos := 1
	row := curR
	hasR := false
	if pos < len(s) && s[pos] == '[' {
		end := strings.IndexByte(s[pos:], ']')
		if end <= 1 {
			return 0, 0, false
		}
		off, err := strconv.Atoi(s[pos+1 : pos+end])
		if err != nil || (off > 0 && curR > math.MaxInt-off) || (off < 0 && curR < math.MinInt-off) {
			return 0, 0, false
		}
		row = curR + off
		pos += end + 1
		hasR = true
	} else {
		st := pos
		for pos < len(s) && s[pos] >= '0' && s[pos] <= '9' {
			pos++
		}
		if pos > st {
			n, err := strconv.Atoi(s[st:pos])
			if err != nil || n <= 0 {
				return 0, 0, false
			}
			row = n - 1
			hasR = true
		}
	}
	if pos >= len(s) || s[pos] != 'C' {
		return 0, 0, false
	}
	pos++
	col := curC
	hasC := false
	if pos < len(s) && s[pos] == '[' {
		end := strings.IndexByte(s[pos:], ']')
		if end <= 1 {
			return 0, 0, false
		}
		off, err := strconv.Atoi(s[pos+1 : pos+end])
		if err != nil || (off > 0 && curC > math.MaxInt-off) || (off < 0 && curC < math.MinInt-off) {
			return 0, 0, false
		}
		col = curC + off
		pos += end + 1
		hasC = true
	} else {
		st := pos
		for pos < len(s) && s[pos] >= '0' && s[pos] <= '9' {
			pos++
		}
		if pos > st {
			n, err := strconv.Atoi(s[st:pos])
			if err != nil || n <= 0 {
				return 0, 0, false
			}
			col = n - 1
			hasC = true
		}
	}
	if pos != len(s) || (!hasR && !hasC) || row < 0 || col < 0 {
		return 0, 0, false
	}
	return row, col, true
}

// docxParseTableCellRefEx 解析表格公式中的A1或R1C1形式列行引用（0基索引）
// 入参: tok 单元格引用标记, curR 当前0基行索引, curC 当前0基列索引
// 返回: int 0基行索引, int 0基列索引, bool 是否解析成功
func docxParseTableCellRefEx(tok string, curR, curC int) (int, int, bool) {
	if r, c, ok := docxParseR1C1Ref(tok, curR, curC); ok {
		return r, c, true
	}
	return docxParseTableCellRef(tok)
}

// docxCollectTableRangeVals 收集表格公式参数（ABOVE/BELOW/LEFT/RIGHT、A1:B3或R1C1范围）对应的数值列表
// 入参: grid 表格单元格文本二维网格, curR 当前公式单元格0基行索引, curC 当前公式单元格0基列索引, arg 范围或引用参数
// 返回: []float64 收集到的数值切片
func docxCollectTableRangeVals(grid [][]string, curR, curC int, arg string) []float64 {
	var vals []float64
	parts := strings.Split(arg, ",")
	for _, part := range parts {
		p := strings.ToUpper(strings.TrimSpace(part))
		switch p {
		case "ABOVE":
			if curC >= 0 && len(grid) > 0 {
				startR := min(curR-1, len(grid)-1)
				for r := startR; r >= 0; r-- {
					if curC < len(grid[r]) {
						if v, ok := docxExtractCellNumeric(grid[r][curC]); ok {
							vals = append(vals, v)
						} else if len(vals) > 0 {
							break
						}
					}
				}
			}
		case "BELOW":
			if curC >= 0 && len(grid) > 0 {
				startR := max(curR+1, 0)
				for r := startR; r < len(grid); r++ {
					if curC < len(grid[r]) {
						if v, ok := docxExtractCellNumeric(grid[r][curC]); ok {
							vals = append(vals, v)
						} else if len(vals) > 0 {
							break
						}
					}
				}
			}
		case "LEFT":
			if curR >= 0 && curR < len(grid) && len(grid[curR]) > 0 {
				startC := min(curC-1, len(grid[curR])-1)
				for c := startC; c >= 0; c-- {
					if v, ok := docxExtractCellNumeric(grid[curR][c]); ok {
						vals = append(vals, v)
					} else if len(vals) > 0 {
						break
					}
				}
			}
		case "RIGHT":
			if curR >= 0 && curR < len(grid) {
				startC := max(curC+1, 0)
				for c := startC; c < len(grid[curR]); c++ {
					if v, ok := docxExtractCellNumeric(grid[curR][c]); ok {
						vals = append(vals, v)
					} else if len(vals) > 0 {
						break
					}
				}
			}
		default:
			if colon := strings.IndexByte(p, ':'); colon > 0 {
				r0, c0, ok0 := docxParseTableCellRefEx(p[:colon], curR, curC)
				r1, c1, ok1 := docxParseTableCellRefEx(p[colon+1:], curR, curC)
				if ok0 && ok1 && len(grid) > 0 {
					if r0 > r1 {
						r0, r1 = r1, r0
					}
					if c0 > c1 {
						c0, c1 = c1, c0
					}
					if r0 < 0 {
						r0 = 0
					}
					if r1 >= len(grid) {
						r1 = len(grid) - 1
					}
					if c0 < 0 {
						c0 = 0
					}
					for r := r0; r <= r1; r++ {
						cMax := min(c1, len(grid[r])-1)
						for c := c0; c <= cMax; c++ {
							if v, ok := docxExtractCellNumeric(grid[r][c]); ok {
								vals = append(vals, v)
							}
						}
					}
				}
			} else if r, c, ok := docxParseTableCellRefEx(p, curR, curC); ok {
				if r >= 0 && r < len(grid) && c >= 0 && c < len(grid[r]) {
					if v, okv := docxExtractCellNumeric(grid[r][c]); okv {
						vals = append(vals, v)
					}
				}
			} else if v, err := strconv.ParseFloat(p, 64); err == nil && !math.IsNaN(v) && !math.IsInf(v, 0) {
				vals = append(vals, v)
			}
		}
	}
	return vals
}

// docxEvalSimpleArith 计算不含函数的简单四则运算算术表达式并限制递归嵌套深度防栈溢出
// 入参: expr 算术表达式字符串
// 返回: float64 计算结果, bool 是否求值成功
func docxEvalSimpleArith(expr string) (float64, bool) {
	const maxArithDepth = 128
	s := strings.ReplaceAll(strings.TrimSpace(expr), " ", "")
	if s == "" {
		return 0, false
	}
	pos := 0
	var parseExpr func(depth int) (float64, bool)
	var parseTerm func(depth int) (float64, bool)
	var parseFactor func(depth int) (float64, bool)
	parseFactor = func(depth int) (float64, bool) {
		if depth > maxArithDepth || pos >= len(s) {
			return 0, false
		}
		if s[pos] == '+' {
			pos++
			return parseFactor(depth + 1)
		}
		if s[pos] == '-' {
			pos++
			v, ok := parseFactor(depth + 1)
			return -v, ok
		}
		if s[pos] == '(' {
			pos++
			v, ok := parseExpr(depth + 1)
			if !ok || pos >= len(s) || s[pos] != ')' {
				return 0, false
			}
			pos++
			return v, true
		}
		start := pos
		for pos < len(s) && ((s[pos] >= '0' && s[pos] <= '9') || s[pos] == '.') {
			pos++
		}
		if pos == start {
			return 0, false
		}
		v, err := strconv.ParseFloat(s[start:pos], 64)
		if err != nil || math.IsNaN(v) || math.IsInf(v, 0) {
			return 0, false
		}
		return v, true
	}
	parseTerm = func(depth int) (float64, bool) {
		if depth > maxArithDepth {
			return 0, false
		}
		v, ok := parseFactor(depth + 1)
		if !ok {
			return 0, false
		}
		for pos < len(s) && (s[pos] == '*' || s[pos] == '/') {
			op := s[pos]
			pos++
			rhs, ok2 := parseFactor(depth + 1)
			if !ok2 {
				return 0, false
			}
			if op == '*' {
				v *= rhs
			} else {
				if rhs == 0 {
					return 0, false
				}
				v /= rhs
			}
		}
		return v, true
	}
	parseExpr = func(depth int) (float64, bool) {
		if depth > maxArithDepth {
			return 0, false
		}
		v, ok := parseTerm(depth + 1)
		if !ok {
			return 0, false
		}
		for pos < len(s) && (s[pos] == '+' || s[pos] == '-') {
			op := s[pos]
			pos++
			rhs, ok2 := parseTerm(depth + 1)
			if !ok2 {
				return 0, false
			}
			if op == '+' {
				v += rhs
			} else {
				v -= rhs
			}
		}
		return v, true
	}
	res, ok := parseExpr(0)
	if !ok || pos != len(s) || math.IsNaN(res) || math.IsInf(res, 0) {
		return 0, false
	}
	return res, true
}

// docxFormatFormulaNumber 按Word的\#数字格式开关格式化公式计算结果（支持三段分号正负零、#省略尾随零、单引号字面量、千分位与百分比）
// 入参: val 公式计算数值, fmtSwitch 数字格式开关
// 返回: string 格式化后的数值文本
func docxFormatFormulaNumber(val float64, fmtSwitch string) string {
	if math.IsNaN(val) || math.IsInf(val, 0) {
		return ""
	}
	f := strings.TrimSpace(fmtSwitch)
	if f == "" {
		if math.Abs(val-math.Round(val)) < 1e-9 {
			r := math.Round(val)
			if r == 0 {
				r = 0
			}
			if math.Abs(r) <= 9e18 {
				return strconv.FormatInt(int64(r), 10)
			}
			return strconv.FormatFloat(r, 'f', 0, 64)
		}
		return strconv.FormatFloat(val, 'f', 2, 64)
	}
	var sections []string
	var cur strings.Builder
	var quote byte
	for i := 0; i < len(f); i++ {
		ch := f[i]
		if quote != 0 {
			cur.WriteByte(ch)
			if ch == quote {
				quote = 0
			}
			continue
		}
		if ch == '\'' || ch == '"' {
			quote = ch
			cur.WriteByte(ch)
			continue
		}
		if ch == '\\' && i+1 < len(f) {
			cur.WriteByte(ch)
			cur.WriteByte(f[i+1])
			i++
			continue
		}
		if ch == ';' {
			sections = append(sections, cur.String())
			cur.Reset()
			continue
		}
		cur.WriteByte(ch)
	}
	sections = append(sections, cur.String())
	secFmt := sections[0]
	useAbs := false
	isZero := math.Abs(val) < 1e-12
	if isZero && len(sections) >= 3 {
		secFmt = sections[2]
		useAbs = true
	} else if val < 0 && len(sections) >= 2 {
		secFmt = sections[1]
		useAbs = true
	}
	var prefixBuf, suffixBuf, numMask strings.Builder
	seenNum := false
	forcePlus := false
	hasSci := false
	sciUpper := true
	sciPlus := false
	sciDigits := 0
	quote = 0
	for i := 0; i < len(secFmt); i++ {
		ch := secFmt[i]
		if quote != 0 {
			if ch == quote {
				quote = 0
			} else if !seenNum {
				prefixBuf.WriteByte(ch)
			} else {
				suffixBuf.WriteByte(ch)
			}
			continue
		}
		if ch == '\'' || ch == '"' {
			quote = ch
			continue
		}
		if ch == '\\' && i+1 < len(secFmt) {
			i++
			if !seenNum {
				prefixBuf.WriteByte(secFmt[i])
			} else {
				suffixBuf.WriteByte(secFmt[i])
			}
			continue
		}
		if ch == '+' && !seenNum {
			forcePlus = true
			continue
		}
		if seenNum && !hasSci && (ch == 'E' || ch == 'e') && i+1 < len(secFmt) && (secFmt[i+1] == '+' || secFmt[i+1] == '-') {
			hasSci = true
			sciUpper = ch == 'E'
			sciPlus = secFmt[i+1] == '+'
			i += 2
			for i < len(secFmt) && (secFmt[i] == '0' || secFmt[i] == '#') {
				if secFmt[i] == '0' {
					sciDigits++
				}
				i++
			}
			i--
			continue
		}
		if ch == '0' || ch == '#' || ch == ',' || ch == '.' || ch == 'x' || ch == 'X' {
			seenNum = true
			numMask.WriteByte(ch)
			continue
		}
		if !seenNum {
			prefixBuf.WriteByte(ch)
		} else {
			suffixBuf.WriteByte(ch)
		}
	}
	prefix := prefixBuf.String()
	suffix := suffixBuf.String()
	mask := numMask.String()
	if mask == "" {
		return prefix + suffix
	}
	isPct := strings.Contains(prefix, "%") || strings.Contains(suffix, "%")
	effVal := val
	if useAbs {
		effVal = math.Abs(effVal)
	}
	if isPct {
		effVal *= 100.0
	}
	intMask := mask
	fracMask := ""
	if dot := strings.IndexByte(mask, '.'); dot >= 0 {
		intMask = mask[:dot]
		fracMask = mask[dot+1:]
	}
	minIntDigits := 0
	truncIntDigits := 0
	hasIntX := false
	for i := 0; i < len(intMask); i++ {
		if intMask[i] == '0' {
			minIntDigits++
		}
		if intMask[i] == 'x' || intMask[i] == 'X' {
			hasIntX = true
		}
		if intMask[i] == '0' || intMask[i] == '#' || intMask[i] == 'x' || intMask[i] == 'X' {
			truncIntDigits++
		}
	}
	minFracDigits := 0
	maxFracDigits := 0
	for i := 0; i < len(fracMask); i++ {
		if fracMask[i] == '0' {
			maxFracDigits++
			minFracDigits = maxFracDigits
		} else if fracMask[i] == '#' || fracMask[i] == 'x' || fracMask[i] == 'X' {
			maxFracDigits++
		}
	}
	neg := effVal < 0 && !useAbs
	if neg {
		effVal = -effVal
	}
	signStr := ""
	if neg {
		signStr = "-"
	} else if forcePlus && !isZero {
		signStr = "+"
	}
	if hasSci {
		sciStr := strconv.FormatFloat(effVal, 'e', maxFracDigits, 64)
		eIdx := strings.IndexByte(sciStr, 'e')
		mant := sciStr
		expSign := "+"
		expNum := 0
		if eIdx >= 0 {
			mant = sciStr[:eIdx]
			if eIdx+1 < len(sciStr) {
				expSign = sciStr[eIdx+1 : eIdx+2]
				if ev, err := strconv.Atoi(sciStr[eIdx+2:]); err == nil {
					expNum = ev
				}
			}
		}
		if dot := strings.IndexByte(mant, '.'); dot >= 0 {
			fp := mant[dot+1:]
			for len(fp) > minFracDigits && strings.HasSuffix(fp, "0") {
				fp = fp[:len(fp)-1]
			}
			if fp == "" {
				mant = mant[:dot]
			} else {
				mant = mant[:dot+1] + fp
			}
		}
		expStr := strconv.Itoa(expNum)
		for len(expStr) < sciDigits {
			expStr = "0" + expStr
		}
		eChar := "e"
		if sciUpper {
			eChar = "E"
		}
		if expSign == "+" && !sciPlus {
			expSign = ""
		}
		return signStr + prefix + mant + eChar + expSign + expStr + suffix
	}
	raw := strconv.FormatFloat(effVal, 'f', maxFracDigits, 64)
	intPart, fracPart := raw, ""
	if dot := strings.IndexByte(raw, '.'); dot >= 0 {
		intPart = raw[:dot]
		fracPart = raw[dot+1:]
	}
	if hasIntX && truncIntDigits > 0 && len(intPart) > truncIntDigits {
		intPart = intPart[len(intPart)-truncIntDigits:]
	}
	if intPart == "0" && minIntDigits == 0 && len(fracPart) > 0 {
		intPart = ""
	}
	for len(intPart) < minIntDigits {
		intPart = "0" + intPart
	}
	for len(fracPart) > minFracDigits && strings.HasSuffix(fracPart, "0") {
		fracPart = fracPart[:len(fracPart)-1]
	}
	if strings.Contains(intMask, ",") && len(intPart) > 3 {
		var sb strings.Builder
		for i := 0; i < len(intPart); i++ {
			if i > 0 && (len(intPart)-i)%3 == 0 {
				sb.WriteByte(',')
			}
			sb.WriteByte(intPart[i])
		}
		intPart = sb.String()
	}
	numStr := intPart
	if fracPart != "" {
		numStr += "." + fracPart
	}
	if numStr == "" {
		numStr = "0"
	}
	return signStr + prefix + numStr + suffix
}

// docxEvalTableFormulaExprWithVars 递归下降求值支持表格单元格范围、书签变量、函数调用与比较四则混合的Word公式表达式
// 入参: expr 公式主体表达式, grid 表格文本二维网格（正文公式传nil）, curR 当前单元格0基行索引, curC 当前单元格0基列索引, vars 书签与SET变量数值表
// 返回: float64 数值结果, bool 是否求值成功
func docxEvalTableFormulaExprWithVars(expr string, grid [][]string, curR, curC int, vars map[string]float64) (float64, bool) {
	return docxEvalTableFormulaExprWithGrids(expr, grid, curR, curC, vars, nil)
}

// docxEvalTableFormulaExprWithGrids 递归下降求值支持A1/R1C1、跨书签表格引用、DEFINED()、函数调用与比较四则混合的Word公式表达式
// 入参: expr 公式主体表达式, grid 当前表格文本二维网格, curR 当前单元格0基行索引, curC 当前单元格0基列索引, vars 书签与SET变量数值表, bmGrids 书签关联外部表格网格表
// 返回: float64 数值结果, bool 是否求值成功
func docxEvalTableFormulaExprWithGrids(expr string, grid [][]string, curR, curC int, vars map[string]float64, bmGrids map[string][][]string) (float64, bool) {
	return docxEvalTableFormulaExprWithGridsDepth(expr, grid, curR, curC, vars, bmGrids, 0)
}

// docxEvalTableFormulaExprWithGridsDepth 带递归深度上限求值支持单元格范围、书签变量与函数调用的Word公式表达式
// 入参: expr 公式主体表达式, grid 当前表格文本二维网格, curR 当前单元格0基行索引, curC 当前单元格0基列索引, vars 书签与SET变量数值表, bmGrids 书签关联外部表格网格表, depth 当前递归深度
// 返回: float64 数值结果, bool 是否求值成功
func docxEvalTableFormulaExprWithGridsDepth(expr string, grid [][]string, curR, curC int, vars map[string]float64, bmGrids map[string][][]string, depth int) (float64, bool) {
	if depth >= docxMaxFormulaDepth {
		return 0, false
	}
	s := strings.TrimSpace(expr)
	if strings.HasPrefix(s, "=") {
		s = strings.TrimSpace(s[1:])
	}
	inQuote := false
	for i := 0; i+1 < len(s); i++ {
		if s[i] == '"' {
			inQuote = !inQuote
			continue
		}
		if !inQuote && s[i] == '\\' && (s[i+1] == '#' || s[i+1] == '*' || s[i+1] == '@') {
			s = strings.TrimSpace(s[:i])
			break
		}
	}
	if s == "" {
		return 0, false
	}
	lookupVar := func(name string) (float64, bool) {
		if len(vars) == 0 {
			return 0, false
		}
		if v, ok := vars[name]; ok {
			return v, true
		}
		low := strings.ToLower(name)
		if v, ok := vars[low]; ok {
			return v, true
		}
		for k, v := range vars {
			if strings.EqualFold(k, name) {
				return v, true
			}
		}
		return 0, false
	}
	lookupBMGrid := func(name string) ([][]string, bool) {
		if len(bmGrids) == 0 {
			return nil, false
		}
		if g, ok := bmGrids[strings.ToLower(strings.TrimSpace(name))]; ok {
			return g, true
		}
		return nil, false
	}
	pos := 0
	exprDepth := depth
	skipWS := func() {
		for pos < len(s) && (s[pos] == ' ' || s[pos] == '\t' || s[pos] == '\r' || s[pos] == '\n') {
			pos++
		}
	}
	var parseCompare func() (float64, bool)
	var parseAddSub func() (float64, bool)
	var parseMulDiv func() (float64, bool)
	var parsePower func() (float64, bool)
	var parseUnary func() (float64, bool)
	var parsePrimary func() (float64, bool)
	evalFunc := func(name string, rawArgs []string) (float64, bool) {
		if exprDepth >= docxMaxFormulaDepth {
			return 0, false
		}
		collectArgs := func() ([]float64, bool) {
			var vals []float64
			for _, ra := range rawArgs {
				tr := strings.TrimSpace(ra)
				if tr == "" {
					continue
				}
				if fields := strings.Fields(tr); len(fields) == 2 {
					if extGrid, ok := lookupBMGrid(fields[0]); ok {
						vals = append(vals, docxCollectTableRangeVals(extGrid, 0, 0, fields[1])...)
						continue
					}
				}
				up := strings.ToUpper(tr)
				isPosRange := up == "ABOVE" || up == "BELOW" || up == "LEFT" || up == "RIGHT" || strings.Contains(up, ":")
				if isPosRange {
					if len(grid) == 0 {
						return nil, false
					}
					vals = append(vals, docxCollectTableRangeVals(grid, curR, curC, tr)...)
					continue
				}
				if v, ok := docxEvalTableFormulaExprWithGridsDepth(tr, grid, curR, curC, vars, bmGrids, exprDepth+1); ok {
					vals = append(vals, v)
				} else if len(grid) == 0 {
					if _, _, isRef := docxParseTableCellRefEx(tr, curR, curC); isRef {
						return nil, false
					}
				}
			}
			return vals, true
		}
		switch strings.ToUpper(name) {
		case "DEFINED":
			if len(rawArgs) == 0 {
				return 0, true
			}
			arg := strings.TrimSpace(rawArgs[0])
			if arg == "" {
				return 0, true
			}
			if _, ok := lookupVar(arg); ok {
				return 1, true
			}
			if _, ok := lookupBMGrid(arg); ok {
				return 1, true
			}
			if len(grid) > 0 {
				if r, c, ok := docxParseTableCellRefEx(arg, curR, curC); ok && r >= 0 && r < len(grid) && c >= 0 && c < len(grid[r]) && strings.TrimSpace(grid[r][c]) != "" {
					return 1, true
				}
			} else if _, _, isRef := docxParseTableCellRefEx(arg, curR, curC); isRef {
				return 0, false
			}
			if _, ok := docxEvalTableFormulaExprWithGridsDepth(arg, grid, curR, curC, vars, bmGrids, exprDepth+1); ok {
				return 1, true
			}
			return 0, true
		case "SUM":
			vals, ok := collectArgs()
			if !ok {
				return 0, false
			}
			sum := 0.0
			for _, v := range vals {
				sum += v
			}
			return sum, true
		case "AVERAGE":
			vals, ok := collectArgs()
			if !ok {
				return 0, false
			}
			if len(vals) == 0 {
				return 0, true
			}
			sum := 0.0
			for _, v := range vals {
				sum += v
			}
			return sum / float64(len(vals)), true
		case "COUNT":
			vals, ok := collectArgs()
			if !ok {
				return 0, false
			}
			return float64(len(vals)), true
		case "MIN":
			vals, ok := collectArgs()
			if !ok {
				return 0, false
			}
			if len(vals) == 0 {
				return 0, true
			}
			m := vals[0]
			for _, v := range vals[1:] {
				if v < m {
					m = v
				}
			}
			return m, true
		case "MAX":
			vals, ok := collectArgs()
			if !ok {
				return 0, false
			}
			if len(vals) == 0 {
				return 0, true
			}
			m := vals[0]
			for _, v := range vals[1:] {
				if v > m {
					m = v
				}
			}
			return m, true
		case "PRODUCT":
			vals, ok := collectArgs()
			if !ok {
				return 0, false
			}
			if len(vals) == 0 {
				return 0, true
			}
			prod := 1.0
			for _, v := range vals {
				prod *= v
			}
			return prod, true
		case "ABS":
			vals, ok := collectArgs()
			if !ok || len(vals) == 0 {
				return 0, false
			}
			return math.Abs(vals[0]), true
		case "INT":
			vals, ok := collectArgs()
			if !ok || len(vals) == 0 {
				return 0, false
			}
			return math.Trunc(vals[0]), true
		case "ROUND":
			vals, ok := collectArgs()
			if !ok || len(vals) == 0 {
				return 0, false
			}
			digits := 0.0
			if len(vals) >= 2 {
				digits = math.Trunc(vals[1])
			}
			if digits > 300 || digits < -300 {
				return 0, false
			}
			pow := math.Pow(10, digits)
			res := math.Round(vals[0]*pow) / pow
			if math.IsNaN(res) || math.IsInf(res, 0) {
				return 0, false
			}
			return res, true
		case "MOD":
			vals, ok := collectArgs()
			if !ok || len(vals) < 2 || vals[1] == 0 {
				return 0, false
			}
			return vals[0] - vals[1]*math.Floor(vals[0]/vals[1]), true
		case "SIGN":
			vals, ok := collectArgs()
			if !ok || len(vals) == 0 {
				return 0, false
			}
			if vals[0] > 0 {
				return 1, true
			}
			if vals[0] < 0 {
				return -1, true
			}
			return 0, true
		case "IF":
			if len(rawArgs) < 2 {
				return 0, false
			}
			cond, ok := docxEvalTableFormulaExprWithGridsDepth(rawArgs[0], grid, curR, curC, vars, bmGrids, exprDepth+1)
			if !ok {
				return 0, false
			}
			if cond != 0 {
				return docxEvalTableFormulaExprWithGridsDepth(rawArgs[1], grid, curR, curC, vars, bmGrids, exprDepth+1)
			}
			if len(rawArgs) >= 3 {
				return docxEvalTableFormulaExprWithGridsDepth(rawArgs[2], grid, curR, curC, vars, bmGrids, exprDepth+1)
			}
			return 0, true
		case "AND":
			vals, ok := collectArgs()
			if !ok {
				return 0, false
			}
			for _, v := range vals {
				if v == 0 {
					return 0, true
				}
			}
			return 1, true
		case "OR":
			vals, ok := collectArgs()
			if !ok {
				return 0, false
			}
			for _, v := range vals {
				if v != 0 {
					return 1, true
				}
			}
			return 0, true
		case "NOT":
			vals, ok := collectArgs()
			if !ok || len(vals) == 0 {
				return 0, false
			}
			if vals[0] == 0 {
				return 1, true
			}
			return 0, true
		}
		return 0, false
	}
	parsePrimary = func() (float64, bool) {
		skipWS()
		if pos >= len(s) {
			return 0, false
		}
		if s[pos] == '(' {
			if exprDepth >= docxMaxFormulaDepth {
				return 0, false
			}
			exprDepth++
			pos++
			v, ok := parseCompare()
			exprDepth--
			skipWS()
			if !ok || pos >= len(s) || s[pos] != ')' {
				return 0, false
			}
			pos++
			return v, true
		}
		if (s[pos] >= '0' && s[pos] <= '9') || s[pos] == '.' {
			st := pos
			hasDigit := false
			for pos < len(s) && ((s[pos] >= '0' && s[pos] <= '9') || s[pos] == '.') {
				if s[pos] >= '0' && s[pos] <= '9' {
					hasDigit = true
				}
				pos++
			}
			if hasDigit && pos < len(s) && (s[pos] == 'e' || s[pos] == 'E') {
				ep := pos + 1
				if ep < len(s) && (s[ep] == '+' || s[ep] == '-') {
					ep++
				}
				expDigits := ep
				for expDigits < len(s) && s[expDigits] >= '0' && s[expDigits] <= '9' {
					expDigits++
				}
				if expDigits > ep {
					pos = expDigits
				}
			}
			v, err := strconv.ParseFloat(s[st:pos], 64)
			if err != nil || math.IsNaN(v) || math.IsInf(v, 0) {
				return 0, false
			}
			if pos < len(s) && s[pos] == '%' {
				pos++
				v /= 100.0
			}
			return v, true
		}
		if (s[pos] >= 'A' && s[pos] <= 'Z') || (s[pos] >= 'a' && s[pos] <= 'z') || s[pos] == '_' {
			st := pos
			for pos < len(s) {
				ch := s[pos]
				if (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '_' {
					pos++
					continue
				}
				if ch == '[' && pos > st && (s[pos-1] == 'R' || s[pos-1] == 'r' || s[pos-1] == 'C' || s[pos-1] == 'c') {
					end := strings.IndexByte(s[pos:], ']')
					if end > 0 {
						pos += end + 1
						continue
					}
				}
				break
			}
			ident := s[st:pos]
			skipWS()
			if pos < len(s) && s[pos] == '(' {
				pos++
				argStart := pos
				pDepth := 1
				var rawArgs []string
				for pos < len(s) && pDepth > 0 {
					switch s[pos] {
					case '(':
						pDepth++
					case ')':
						pDepth--
						if pDepth == 0 {
							rawArgs = append(rawArgs, s[argStart:pos])
						}
					case ',':
						if pDepth == 1 {
							rawArgs = append(rawArgs, s[argStart:pos])
							argStart = pos + 1
						}
					}
					pos++
				}
				if pDepth != 0 {
					return 0, false
				}
				return evalFunc(ident, rawArgs)
			}
			if strings.EqualFold(ident, "TRUE") {
				return 1, true
			}
			if strings.EqualFold(ident, "FALSE") {
				return 0, true
			}
			if len(grid) > 0 {
				if r, c, ok := docxParseTableCellRefEx(ident, curR, curC); ok && r >= 0 && r < len(grid) && c >= 0 && c < len(grid[r]) {
					if v, okv := docxExtractCellNumeric(grid[r][c]); okv {
						return v, true
					}
					return 0, true
				}
			}
			if v, ok := lookupVar(ident); ok {
				return v, true
			}
			if len(grid) > 0 {
				if _, _, ok := docxParseTableCellRefEx(ident, curR, curC); ok {
					return 0, true
				}
			}
			return 0, false
		}
		return 0, false
	}
	parseUnary = func() (float64, bool) {
		skipWS()
		if pos < len(s) && (s[pos] == '+' || s[pos] == '-') {
			if exprDepth >= docxMaxFormulaDepth {
				return 0, false
			}
			neg := s[pos] == '-'
			pos++
			exprDepth++
			v, ok := parseUnary()
			exprDepth--
			if neg {
				return -v, ok
			}
			return v, ok
		}
		return parsePrimary()
	}
	parsePower = func() (float64, bool) {
		v, ok := parseUnary()
		if !ok {
			return 0, false
		}
		skipWS()
		if pos < len(s) && s[pos] == '^' {
			if exprDepth >= docxMaxFormulaDepth {
				return 0, false
			}
			pos++
			exprDepth++
			rhs, ok2 := parsePower()
			exprDepth--
			if !ok2 {
				return 0, false
			}
			return math.Pow(v, rhs), true
		}
		return v, true
	}
	parseMulDiv = func() (float64, bool) {
		v, ok := parsePower()
		if !ok {
			return 0, false
		}
		for {
			skipWS()
			if pos >= len(s) || (s[pos] != '*' && s[pos] != '/') {
				break
			}
			op := s[pos]
			pos++
			rhs, ok2 := parsePower()
			if !ok2 {
				return 0, false
			}
			if op == '*' {
				v *= rhs
			} else {
				if rhs == 0 {
					return 0, false
				}
				v /= rhs
			}
		}
		return v, true
	}
	parseAddSub = func() (float64, bool) {
		v, ok := parseMulDiv()
		if !ok {
			return 0, false
		}
		for {
			skipWS()
			if pos >= len(s) || (s[pos] != '+' && s[pos] != '-') {
				break
			}
			op := s[pos]
			pos++
			rhs, ok2 := parseMulDiv()
			if !ok2 {
				return 0, false
			}
			if op == '+' {
				v += rhs
			} else {
				v -= rhs
			}
		}
		return v, true
	}
	parseCompare = func() (float64, bool) {
		v, ok := parseAddSub()
		if !ok {
			return 0, false
		}
		skipWS()
		if pos >= len(s) {
			return v, true
		}
		op := ""
		if pos+1 < len(s) {
			two := s[pos : pos+2]
			if two == "<=" || two == ">=" || two == "<>" || two == "!=" || two == "==" {
				op = two
				pos += 2
			}
		}
		if op == "" && (s[pos] == '=' || s[pos] == '<' || s[pos] == '>') {
			op = s[pos : pos+1]
			pos++
		}
		if op == "" {
			return v, true
		}
		rhs, ok2 := parseAddSub()
		if !ok2 {
			return 0, false
		}
		cond := false
		switch op {
		case "=", "==":
			cond = v == rhs
		case "<>", "!=":
			cond = v != rhs
		case "<":
			cond = v < rhs
		case "<=":
			cond = v <= rhs
		case ">":
			cond = v > rhs
		case ">=":
			cond = v >= rhs
		}
		if cond {
			return 1, true
		}
		return 0, true
	}
	res, ok := parseCompare()
	skipWS()
	if !ok || pos != len(s) || math.IsNaN(res) || math.IsInf(res, 0) {
		return 0, false
	}
	return res, true
}

// docxExtractFormulaDeps 静态扫描Word公式表达式中引用的表格单元格坐标集合与书签变量名集合
// 入参: expr 公式主体表达式, numRows 所属表格行数（正文公式为0）, numCols 所属表格列数, curR 当前行索引, curC 当前列索引
// 返回: [][2]int 依赖单元格行列坐标切片, []string 依赖书签变量名切片
func docxExtractFormulaDeps(expr string, numRows, numCols, curR, curC int) ([][2]int, []string) {
	return docxExtractFormulaDepsContext(context.Background(), expr, numRows, numCols, curR, curC)
}

// docxExtractFormulaDepsRangesContext 携带上下文以O(|expr|)时间提取公式依赖的单元格矩形区间与书签变量名，彻底消除步数截断
// 入参: ctx 取消上下文, expr 公式主体表达式, numRows 所属表格行数（正文公式为0）, numCols 所属表格列数, curR 当前行索引, curC 当前列索引
// 返回: []docxFormulaCellRange 依赖单元格矩形区间切片, []string 依赖书签变量名切片
func docxExtractFormulaDepsRangesContext(ctx context.Context, expr string, numRows, numCols, curR, curC int) ([]docxFormulaCellRange, []string) {
	var ranges []docxFormulaCellRange
	var varNames []string
	seenRange := make(map[docxFormulaCellRange]bool)
	seenVar := make(map[string]bool)
	addRange := func(r0, r1, c0, c1 int) {
		if numRows <= 0 || numCols <= 0 {
			return
		}
		if r0 > r1 {
			r0, r1 = r1, r0
		}
		if c0 > c1 {
			c0, c1 = c1, c0
		}
		if r1 < 0 || c1 < 0 || r0 >= numRows || c0 >= numCols {
			return
		}
		if r0 < 0 {
			r0 = 0
		}
		if r1 >= numRows {
			r1 = numRows - 1
		}
		if c0 < 0 {
			c0 = 0
		}
		if c1 >= numCols {
			c1 = numCols - 1
		}
		rg := docxFormulaCellRange{r0: r0, r1: r1, c0: c0, c1: c1}
		if !seenRange[rg] {
			seenRange[rg] = true
			ranges = append(ranges, rg)
		}
	}
	addVar := func(name string) {
		low := strings.ToLower(strings.TrimSpace(name))
		if low == "" || low == "true" || low == "false" || seenVar[low] {
			return
		}
		seenVar[low] = true
		varNames = append(varNames, low)
	}
	s := expr
	for i := 0; i < len(s); {
		if ctx != nil && ctx.Err() != nil {
			break
		}
		ch := s[i]
		if !((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || ch == '_') {
			i++
			continue
		}
		st := i
		for i < len(s) {
			c1 := s[i]
			if (c1 >= 'A' && c1 <= 'Z') || (c1 >= 'a' && c1 <= 'z') || (c1 >= '0' && c1 <= '9') || c1 == '_' {
				i++
				continue
			}
			if c1 == '[' && i > st && (s[i-1] == 'R' || s[i-1] == 'r' || s[i-1] == 'C' || s[i-1] == 'c') {
				end := strings.IndexByte(s[i:], ']')
				if end > 0 {
					i += end + 1
					continue
				}
			}
			break
		}
		ident := s[st:i]
		j := i
		for j < len(s) && (s[j] == ' ' || s[j] == '\t') {
			j++
		}
		if j < len(s) && s[j] == '(' {
			continue
		}
		if numRows > 0 && numCols > 0 && j < len(s) && s[j] == ':' {
			k := j + 1
			for k < len(s) && (s[k] == ' ' || s[k] == '\t') {
				k++
			}
			st2 := k
			for k < len(s) {
				c2 := s[k]
				if (c2 >= 'A' && c2 <= 'Z') || (c2 >= 'a' && c2 <= 'z') || (c2 >= '0' && c2 <= '9') || c2 == '_' {
					k++
					continue
				}
				if c2 == '[' && k > st2 && (s[k-1] == 'R' || s[k-1] == 'r' || s[k-1] == 'C' || s[k-1] == 'c') {
					end := strings.IndexByte(s[k:], ']')
					if end > 0 {
						k += end + 1
						continue
					}
				}
				break
			}
			ident2 := s[st2:k]
			r0, c0, ok0 := docxParseTableCellRefEx(ident, curR, curC)
			r1, c1, ok1 := docxParseTableCellRefEx(ident2, curR, curC)
			if ok0 && ok1 {
				addRange(r0, r1, c0, c1)
				i = k
				continue
			}
		}
		up := strings.ToUpper(ident)
		if numRows > 0 && numCols > 0 {
			switch up {
			case "ABOVE":
				if curC >= 0 && curC < numCols && curR > 0 {
					addRange(0, curR-1, curC, curC)
				}
				continue
			case "BELOW":
				if curC >= 0 && curC < numCols && curR+1 < numRows {
					addRange(curR+1, numRows-1, curC, curC)
				}
				continue
			case "LEFT":
				if curR >= 0 && curR < numRows && curC > 0 {
					addRange(curR, curR, 0, curC-1)
				}
				continue
			case "RIGHT":
				if curR >= 0 && curR < numRows && curC+1 < numCols {
					addRange(curR, curR, curC+1, numCols-1)
				}
				continue
			}
			if r, c, ok := docxParseTableCellRefEx(ident, curR, curC); ok && r >= 0 && r < numRows && c >= 0 && c < numCols {
				addRange(r, r, c, c)
				continue
			}
		}
		addVar(ident)
	}
	return ranges, varNames
}

// docxExtractFormulaDepsContext 携带上下文并按表格边界安全扫描Word公式依赖单元格与书签变量集合
// 入参: ctx 取消上下文, expr 公式主体表达式, numRows 所属表格行数（正文公式为0）, numCols 所属表格列数, curR 当前行索引, curC 当前列索引
// 返回: [][2]int 依赖单元格行列坐标切片, []string 依赖书签变量名切片
func docxExtractFormulaDepsContext(ctx context.Context, expr string, numRows, numCols, curR, curC int) ([][2]int, []string) {
	ranges, varNames := docxExtractFormulaDepsRangesContext(ctx, expr, numRows, numCols, curR, curC)
	if len(ranges) == 0 {
		return nil, varNames
	}
	var cells [][2]int
	seenCell := make(map[[2]int]bool)
	steps := 0
	for _, rg := range ranges {
		for r := rg.r0; r <= rg.r1; r++ {
			for c := rg.c0; c <= rg.c1; c++ {
				steps++
				if ctx != nil && (steps&0xFF) == 0 && ctx.Err() != nil {
					return cells, varNames
				}
				if r == curR && c == curC {
					continue
				}
				k := [2]int{r, c}
				if !seenCell[k] {
					seenCell[k] = true
					cells = append(cells, k)
				}
			}
		}
	}
	return cells, varNames
}

// docxSplitFormulaExpr 从=开头的公式域指令中拆出核心表达式、\#数字格式开关与\*通用格式开关
// 入参: raw 原始公式域指令文本
// 返回: string 公式主体表达式, string 数字格式开关, string 通用格式开关
func docxSplitFormulaExpr(raw string) (string, string, string) {
	s := strings.TrimSpace(raw)
	if !strings.HasPrefix(s, "=") {
		return "", "", ""
	}
	fp := docxParseFieldInstruction(s)
	if len(fp.args) > 0 {
		return strings.TrimSpace(fp.args[0]), fp.switches[`\#`], fp.switches[`\*`]
	}
	expr := strings.TrimSpace(s[1:])
	numFmt := ""
	if idx := strings.Index(expr, `\#`); idx >= 0 {
		numFmt = strings.TrimSpace(strings.Trim(expr[idx+2:], ` "'`))
		expr = strings.TrimSpace(expr[:idx])
	}
	return expr, numFmt, fp.switches[`\*`]
}

// docxBuildTableFormulaGrid 为单个表格构建供公式求值使用的文本二维网格与列宽上限（不含未求值公式单元格的陈旧值）
// 入参: tbl 目标表格指针
// 返回: [][]string 文本网格, int 最大列数
func docxBuildTableFormulaGrid(tbl *WordTable) ([][]string, int) {
	return docxBuildTableFormulaGridWithMode(tbl, false)
}

// docxBuildTableFormulaGridCurrent 为单个表格构建包含已求值公式单元格当前文本的二维网格与列宽上限
// 入参: tbl 目标表格指针
// 返回: [][]string 文本网格, int 最大列数
func docxBuildTableFormulaGridCurrent(tbl *WordTable) ([][]string, int) {
	return docxBuildTableFormulaGridWithMode(tbl, true)
}

// docxBuildTableFormulaGridWithMode 按是否保留公式单元格当前求值文本构建表格公式二维网格
// 入参: tbl 目标表格指针, includeFormulaText 是否保留公式单元格已求值文本
// 返回: [][]string 文本网格, int 最大列数
func docxBuildTableFormulaGridWithMode(tbl *WordTable, includeFormulaText bool) ([][]string, int) {
	if tbl == nil || len(tbl.Rows) == 0 {
		return nil, 0
	}
	colCap := docxTableColCap(tbl)
	maxCols := 0
	for _, row := range tbl.Rows {
		col := docxClampGridCount(row.GridBefore, colCap)
		for _, cell := range row.Cells {
			span := max(docxClampGridCount(cell.ColSpan, colCap), 1)
			if col >= colCap {
				col = colCap
				break
			}
			if span > colCap-col {
				span = colCap - col
			}
			col += span
		}
		if col > maxCols {
			maxCols = col
		}
	}
	if maxCols <= 0 || int64(len(tbl.Rows))*int64(maxCols) > docxMaxFormulaGridCells {
		return nil, 0
	}
	grid := make([][]string, len(tbl.Rows))
	for ri, row := range tbl.Rows {
		grid[ri] = make([]string, maxCols)
		col := docxClampGridCount(row.GridBefore, maxCols)
		for _, cell := range row.Cells {
			if col >= maxCols {
				break
			}
			span := max(docxClampGridCount(cell.ColSpan, maxCols-col), 1)
			hasF := false
			if !includeFormulaText {
				var runsHaveFormula func(runs []WordRun) bool
				var blocksHaveFormula func(blks []WordBlock) bool
				runsHaveFormula = func(runs []WordRun) bool {
					for _, run := range runs {
						if strings.HasPrefix(strings.TrimSpace(run.FieldInstr), "=") {
							return true
						}
						if run.SDT != nil {
							if runsHaveFormula(run.SDT.Runs) || blocksHaveFormula(run.SDT.Blocks) {
								return true
							}
						}
					}
					return false
				}
				blocksHaveFormula = func(blks []WordBlock) bool {
					for _, blk := range blks {
						switch docxNormalizeBlockKind(blk) {
						case "paragraph":
							if blk.Paragraph != nil && runsHaveFormula(blk.Paragraph.Runs) {
								return true
							}
						case "sdt":
							if blk.SDT != nil && !blk.SDT.isTOC {
								if blocksHaveFormula(blk.SDT.Blocks) || runsHaveFormula(blk.SDT.Runs) {
									return true
								}
							}
						}
					}
					return false
				}
				hasF = blocksHaveFormula(cell.Blocks)
			}
			if includeFormulaText || !hasF {
				grid[ri][col] = strings.TrimSpace(docxBlocksPlainText(cell.Blocks))
			}
			col += span
		}
	}
	return grid, maxCols
}

// docxEvalFormulaNodesTopo 对给定表格网格与公式节点切片执行Kahn拓扑排序求值并同步更新网格与书签变量表
// 入参: grids 各表格文本二维网格切片, nodes 待求值公式节点切片, vars 书签数值表, bmTexts 可选书签文本映射表
func docxEvalFormulaNodesTopo(grids [][][]string, nodes []docxFormulaNode, vars map[string]float64, bmTexts map[string]string) {
	docxEvalFormulaNodesTopoWithBMGrids(grids, nil, nodes, vars, bmTexts)
}

// docxEvalFormulaNodesTopoWithBMGrids 对给定表格网格、书签表格网格表与公式节点切片执行Kahn拓扑排序求值并同步回填
// 入参: grids 各表格文本二维网格切片, bmGrids 书签关联外部表格网格表, nodes 待求值公式节点切片, vars 书签数值表, bmTexts 可选书签文本映射表
func docxEvalFormulaNodesTopoWithBMGrids(grids [][][]string, bmGrids map[string][][]string, nodes []docxFormulaNode, vars map[string]float64, bmTexts map[string]string) {
	if len(nodes) == 0 {
		return
	}
	if vars == nil {
		vars = make(map[string]float64)
	}
	type cellKey struct {
		tbl int
		r   int
		c   int
	}
	cellProducers := make(map[cellKey][]int, len(nodes))
	tblNodes := make(map[int][]int)
	varProducers := make(map[string][]int)
	for i := range nodes {
		nd := &nodes[i]
		if nd.tblIdx >= 0 {
			ck := cellKey{tbl: nd.tblIdx, r: nd.row, c: nd.col}
			cellProducers[ck] = append(cellProducers[ck], i)
			tblNodes[nd.tblIdx] = append(tblNodes[nd.tblIdx], i)
		}
		for _, bm := range nd.bookmarks {
			low := strings.ToLower(strings.TrimSpace(bm))
			if low != "" {
				varProducers[low] = append(varProducers[low], i)
			}
		}
	}
	adj := make([][]int, len(nodes))
	inDeg := make([]int, len(nodes))
	for i := range nodes {
		seenDep := make(map[int]bool)
		addEdge := func(dep int) {
			if dep == i || seenDep[dep] {
				return
			}
			seenDep[dep] = true
			adj[dep] = append(adj[dep], i)
			inDeg[i]++
		}
		if nodes[i].tblIdx >= 0 {
			for _, rc := range nodes[i].cellDeps {
				for _, prod := range cellProducers[cellKey{tbl: nodes[i].tblIdx, r: rc[0], c: rc[1]}] {
					addEdge(prod)
				}
			}
			if len(nodes[i].cellRanges) > 0 {
				sameTbl := tblNodes[nodes[i].tblIdx]
				for _, rg := range nodes[i].cellRanges {
					if rg.r0 == rg.r1 && rg.c0 == rg.c1 {
						if rg.r0 != nodes[i].row || rg.c0 != nodes[i].col {
							for _, prod := range cellProducers[cellKey{tbl: nodes[i].tblIdx, r: rg.r0, c: rg.c0}] {
								addEdge(prod)
							}
						}
						continue
					}
					for _, prod := range sameTbl {
						pnd := &nodes[prod]
						if pnd.row >= rg.r0 && pnd.row <= rg.r1 && pnd.col >= rg.c0 && pnd.col <= rg.c1 && (pnd.row != nodes[i].row || pnd.col != nodes[i].col) {
							addEdge(prod)
						}
					}
				}
			}
		}
		for _, vn := range nodes[i].varDeps {
			for _, prod := range varProducers[vn] {
				addEdge(prod)
			}
		}
	}
	evalOne := func(idx int) {
		nd := &nodes[idx]
		var grid [][]string
		if nd.tblIdx >= 0 && nd.tblIdx < len(grids) {
			grid = grids[nd.tblIdx]
		}
		if val, ok := docxEvalTableFormulaExprWithGrids(nd.expr, grid, nd.row, nd.col, vars, bmGrids); ok {
			formatted := docxFormatFormulaResult(val, nd.numFmt, nd.textFmt)
			nd.run.Text = formatted
			if nd.tblIdx >= 0 && nd.tblIdx < len(grids) && nd.row >= 0 && nd.row < len(grids[nd.tblIdx]) && nd.col >= 0 && nd.col < len(grids[nd.tblIdx][nd.row]) {
				if nd.textFmt != "" {
					grids[nd.tblIdx][nd.row][nd.col] = strconv.FormatFloat(val, 'f', -1, 64)
				} else {
					grids[nd.tblIdx][nd.row][nd.col] = formatted
				}
			}
			for _, bm := range nd.bookmarks {
				if bm != "" {
					vars[strings.ToLower(bm)] = val
					if bmTexts != nil {
						bmTexts[bm] = formatted
					}
				}
			}
		}
	}
	queue := make([]int, 0, len(nodes))
	for i := range nodes {
		if inDeg[i] == 0 {
			queue = append(queue, i)
		}
	}
	visited := make([]bool, len(nodes))
	inCycle := make([]bool, len(nodes))
	for head := 0; head < len(queue); head++ {
		u := queue[head]
		if visited[u] {
			continue
		}
		visited[u] = true
		evalOne(u)
		for _, v := range adj[u] {
			inDeg[v]--
			if inDeg[v] == 0 {
				queue = append(queue, v)
			}
		}
	}
	for i := range nodes {
		if !visited[i] {
			inCycle[i] = true
		}
	}
	for i := range nodes {
		if inCycle[i] && !visited[i] {
			visited[i] = true
			evalOne(i)
		}
	}
}

// docxEvalTableFormulasTopo 对单张表格内的所有=公式域构建依赖图并按拓扑序求值回填
// 入参: tbl 目标表格指针, vars 可选书签数值表
func docxEvalTableFormulasTopo(tbl *WordTable, vars map[string]float64) {
	if tbl == nil || len(tbl.Rows) == 0 {
		return
	}
	grid, maxCols := docxBuildTableFormulaGrid(tbl)
	colCap := docxTableColCap(tbl)
	numRows := len(tbl.Rows)
	var nodes []docxFormulaNode
	var collectCellRuns func(bp *WordParagraph, runs []WordRun, ri, col int)
	var collectCellBlocks func(blks []WordBlock, ri, col int)
	collectCellRuns = func(bp *WordParagraph, runs []WordRun, ri, col int) {
		for rIdx := range runs {
			run := &runs[rIdx]
			if strings.HasPrefix(strings.TrimSpace(run.FieldInstr), "=") {
				expr, numFmt, textFmt := docxSplitFormulaExpr(run.FieldInstr)
				if expr != "" {
					if textFmt == "" {
						textFmt = run.FieldFormat
					}
					cRanges, vDeps := docxExtractFormulaDepsRangesContext(context.Background(), expr, numRows, maxCols, ri, col)
					var bms []string
					if bp != nil {
						bms = append(bms, bp.Bookmarks...)
					}
					bms = append(bms, run.BookmarkNames...)
					nodes = append(nodes, docxFormulaNode{
						tblIdx:     0,
						row:        ri,
						col:        col,
						run:        run,
						expr:       expr,
						numFmt:     numFmt,
						textFmt:    textFmt,
						bookmarks:  bms,
						cellRanges: cRanges,
						varDeps:    vDeps,
					})
				}
			}
			if run.SDT != nil {
				if len(run.SDT.Runs) > 0 {
					collectCellRuns(bp, run.SDT.Runs, ri, col)
				}
				if len(run.SDT.Blocks) > 0 {
					collectCellBlocks(run.SDT.Blocks, ri, col)
				}
			}
		}
	}
	collectCellBlocks = func(blks []WordBlock, ri, col int) {
		for bi := range blks {
			switch docxNormalizeBlockKind(blks[bi]) {
			case "paragraph":
				if bp := blks[bi].Paragraph; bp != nil {
					collectCellRuns(bp, bp.Runs, ri, col)
				}
			case "sdt":
				if blks[bi].SDT != nil && !blks[bi].SDT.isTOC {
					collectCellBlocks(blks[bi].SDT.Blocks, ri, col)
					if len(blks[bi].SDT.Runs) > 0 {
						collectCellRuns(nil, blks[bi].SDT.Runs, ri, col)
					}
				}
			}
		}
	}
	for ri := range tbl.Rows {
		col := docxClampGridCount(tbl.Rows[ri].GridBefore, colCap)
		for ci := range tbl.Rows[ri].Cells {
			cell := &tbl.Rows[ri].Cells[ci]
			span := max(docxClampGridCount(cell.ColSpan, colCap), 1)
			collectCellBlocks(cell.Blocks, ri, col)
			if col < colCap {
				if span > colCap-col {
					col = colCap
				} else {
					col += span
				}
			}
		}
	}
	if len(nodes) == 0 {
		return
	}
	docxEvalFormulaNodesTopo([][][]string{grid}, nodes, vars, nil)
}

// docxEvalDocumentFormulas 统一构建整份文档的表格单元格与正文书签公式依赖图并按拓扑序求值回填
// 入参: d 文档对象指针, bmTexts 书签文本映射表（求值后同步写回）
func docxEvalDocumentFormulas(d *WordDocument, bmTexts map[string]string) {
	docxEvalDocumentFormulasContext(context.Background(), d, bmTexts)
}

// docxEvalDocumentFormulasContext 携带上下文构建整份文档的表格单元格与正文书签公式依赖图并按拓扑序求值回填
// 入参: ctx 取消上下文, d 文档对象指针, bmTexts 书签文本映射表（求值后同步写回）
func docxEvalDocumentFormulasContext(ctx context.Context, d *WordDocument, bmTexts map[string]string) {
	if d == nil {
		return
	}
	if ctx != nil && ctx.Err() != nil {
		return
	}
	docxEvalExternalIncludeFields(d)
	vars := make(map[string]float64, len(bmTexts)+len(d.bookmarkTexts)+len(d.DocVars))
	for k, v := range d.DocVars {
		if num, ok := docxExtractCellNumeric(v); ok {
			vars[strings.ToLower(strings.TrimSpace(k))] = num
		}
	}
	for k, v := range d.bookmarkTexts {
		if num, ok := docxExtractCellNumeric(v); ok {
			vars[strings.ToLower(strings.TrimSpace(k))] = num
		}
	}
	for k, v := range bmTexts {
		if num, ok := docxExtractCellNumeric(v); ok {
			vars[strings.ToLower(strings.TrimSpace(k))] = num
		}
	}
	var grids [][][]string
	bmGrids := make(map[string][][]string)
	var nodes []docxFormulaNode
	var collectBlocks func(blks []WordBlock, tblIdx, curR, curC, numRows, numCols int)
	var collectRuns func(p *WordParagraph, runs []WordRun, tblIdx, curR, curC, numRows, numCols int)
	var collectShape func(sh *WordShape)
	collectShape = func(sh *WordShape) {
		if sh == nil || (ctx != nil && ctx.Err() != nil) {
			return
		}
		if len(sh.Blocks) > 0 {
			collectBlocks(sh.Blocks, -1, -1, -1, 0, 0)
		}
		for ci := range sh.Children {
			collectShape(sh.Children[ci])
		}
	}
	collectRuns = func(p *WordParagraph, runs []WordRun, tblIdx, curR, curC, numRows, numCols int) {
		for ri := range runs {
			r := &runs[ri]
			if strings.HasPrefix(strings.TrimSpace(r.FieldInstr), "=") {
				expr, numFmt, textFmt := docxSplitFormulaExpr(r.FieldInstr)
				if expr != "" {
					if textFmt == "" {
						textFmt = r.FieldFormat
					}
					cRanges, vDeps := docxExtractFormulaDepsRangesContext(ctx, expr, numRows, numCols, curR, curC)
					bms := append([]string(nil), p.Bookmarks...)
					bms = append(bms, r.BookmarkNames...)
					nodes = append(nodes, docxFormulaNode{
						tblIdx:     tblIdx,
						row:        curR,
						col:        curC,
						run:        r,
						expr:       expr,
						numFmt:     numFmt,
						textFmt:    textFmt,
						bookmarks:  bms,
						cellRanges: cRanges,
						varDeps:    vDeps,
					})
				}
			}
			if r.Shape != nil {
				collectShape(r.Shape)
			}
			if r.VML != nil && len(r.VML.textBoxes) > 0 {
				keys := make([]string, 0, len(r.VML.textBoxes))
				for k := range r.VML.textBoxes {
					keys = append(keys, k)
				}
				sort.Strings(keys)
				for _, k := range keys {
					collectBlocks(r.VML.textBoxes[k], -1, -1, -1, 0, 0)
				}
			}
			if r.SDT != nil {
				if len(r.SDT.Runs) > 0 {
					collectRuns(p, r.SDT.Runs, tblIdx, curR, curC, numRows, numCols)
				}
				if len(r.SDT.Blocks) > 0 {
					collectBlocks(r.SDT.Blocks, tblIdx, curR, curC, numRows, numCols)
				}
			}
		}
	}
	var collectCellBMRuns func(runs []WordRun, grid [][]string)
	var collectCellBMBlocks func(blks []WordBlock, grid [][]string)
	collectCellBMRuns = func(runs []WordRun, grid [][]string) {
		for _, cr := range runs {
			for _, bm := range cr.BookmarkNames {
				if bm != "" {
					bmGrids[strings.ToLower(strings.TrimSpace(bm))] = grid
				}
			}
			if cr.SDT != nil {
				if len(cr.SDT.Runs) > 0 {
					collectCellBMRuns(cr.SDT.Runs, grid)
				}
				if len(cr.SDT.Blocks) > 0 {
					collectCellBMBlocks(cr.SDT.Blocks, grid)
				}
			}
		}
	}
	collectCellBMBlocks = func(blks []WordBlock, grid [][]string) {
		for _, cblk := range blks {
			switch docxNormalizeBlockKind(cblk) {
			case "paragraph":
				if cblk.Paragraph != nil {
					for _, bm := range cblk.Paragraph.Bookmarks {
						if bm != "" {
							bmGrids[strings.ToLower(strings.TrimSpace(bm))] = grid
						}
					}
					collectCellBMRuns(cblk.Paragraph.Runs, grid)
				}
			case "sdt":
				if cblk.SDT != nil && !cblk.SDT.isTOC {
					collectCellBMBlocks(cblk.SDT.Blocks, grid)
					if len(cblk.SDT.Runs) > 0 {
						collectCellBMRuns(cblk.SDT.Runs, grid)
					}
				}
			case "altChunk":
				if cblk.AltChunk != nil {
					collectCellBMBlocks(cblk.AltChunk.Blocks, grid)
				}
			}
		}
	}
	collectBlocks = func(blks []WordBlock, tblIdx, curR, curC, numRows, numCols int) {
		for i := range blks {
			if ctx != nil && ctx.Err() != nil {
				return
			}
			blk := &blks[i]
			switch docxNormalizeBlockKind(*blk) {
			case "paragraph":
				if blk.Paragraph == nil {
					continue
				}
				collectRuns(blk.Paragraph, blk.Paragraph.Runs, tblIdx, curR, curC, numRows, numCols)
			case "table":
				if blk.Table == nil {
					continue
				}
				tIdx := len(grids)
				grid, maxCols := docxBuildTableFormulaGrid(blk.Table)
				colCap := docxTableColCap(blk.Table)
				grids = append(grids, grid)
				tRows := len(blk.Table.Rows)
				for ri := range blk.Table.Rows {
					col := docxClampGridCount(blk.Table.Rows[ri].GridBefore, colCap)
					for ci := range blk.Table.Rows[ri].Cells {
						cell := &blk.Table.Rows[ri].Cells[ci]
						span := max(docxClampGridCount(cell.ColSpan, colCap), 1)
						collectCellBMBlocks(cell.Blocks, grid)
						collectBlocks(cell.Blocks, tIdx, ri, col, tRows, maxCols)
						if col < colCap {
							if span > colCap-col {
								col = colCap
							} else {
								col += span
							}
						}
					}
				}
			case "sdt":
				if blk.SDT != nil && !blk.SDT.isTOC {
					collectBlocks(blk.SDT.Blocks, tblIdx, curR, curC, numRows, numCols)
				}
			case "altChunk":
				if blk.AltChunk != nil {
					collectBlocks(blk.AltChunk.Blocks, tblIdx, curR, curC, numRows, numCols)
				}
			}
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		collectBlocks(sec.Blocks, -1, -1, -1, 0, 0)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				collectBlocks(hf.Blocks, -1, -1, -1, 0, 0)
			}
		}
	}
	for i := range d.Footnotes {
		collectBlocks(d.Footnotes[i].Blocks, -1, -1, -1, 0, 0)
	}
	for i := range d.Endnotes {
		collectBlocks(d.Endnotes[i].Blocks, -1, -1, -1, 0, 0)
	}
	for i := range d.Comments {
		collectBlocks(d.Comments[i].Blocks, -1, -1, -1, 0, 0)
	}
	for _, extra := range []*[]WordBlock{&d.FootnoteSeparator, &d.FootnoteContinuationSeparator, &d.FootnoteContinuationNotice, &d.EndnoteSeparator, &d.EndnoteContinuationSeparator, &d.EndnoteContinuationNotice} {
		if len(*extra) > 0 {
			collectBlocks(*extra, -1, -1, -1, 0, 0)
		}
	}
	docxEvalFormulaNodesTopoWithBMGrids(grids, bmGrids, nodes, vars, bmTexts)
}

// docxParseDMLStyle 解析<wps:style>中的fillRef、lnRef、fontRef与effectRef主题样式引用
// 入参: sc 指向style起始元素的XML扫描器
// 返回: docxDMLStyleRef 主题样式引用结构
func docxParseDMLStyle(sc *xmlScanner) docxDMLStyleRef {
	var ref docxDMLStyleRef
	if sc.kind != xmlStart {
		return ref
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "fillRef":
					ref.hasFill = true
					if idx, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
						ref.fillIdx = int(idx)
					}
					if sc.kind == xmlStart {
						ref.fillColor = scanChildDMLColor(sc)
						continue
					}
				case "lnRef":
					ref.hasLn = true
					if idx, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
						ref.lnIdx = int(idx)
					}
					if sc.kind == xmlStart {
						ref.lnColor = scanChildDMLColor(sc)
						continue
					}
				case "fontRef":
					ref.hasFont = true
					if sc.kind == xmlStart {
						ref.fontColor = scanChildDMLColor(sc)
						continue
					}
				case "effectRef":
					ref.hasEff = true
					if idx, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
						ref.effIdx = int(idx)
					}
					if sc.kind == xmlStart {
						ref.effColor = scanChildDMLColor(sc)
						continue
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return ref
}

// docxParseDMLBodyPr 解析<wps:bodyPr>文本框内边距、垂直对齐、竖排、换行与自动缩放属性
// 入参: sc 指向bodyPr元素的XML扫描器
// 返回: docxDMLBodyPr 文本框属性结构
func docxParseDMLBodyPr(sc *xmlScanner) docxDMLBodyPr {
	bp := docxDMLBodyPr{
		inset:     [4]float64{docxDefaultBodyInsetTB, docxDefaultBodyInsetLR, docxDefaultBodyInsetTB, docxDefaultBodyInsetLR},
		anchor:    strings.TrimSpace(sc.attrValue("anchor")),
		vert:      strings.TrimSpace(sc.attrValue("vert")),
		wrap:      strings.TrimSpace(sc.attrValue("wrap")),
		fontScale: 1.0,
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "tIns")); ok {
		bp.inset[0] = emuToPt(v)
		bp.hasInset[0] = true
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "rIns")); ok {
		bp.inset[1] = emuToPt(v)
		bp.hasInset[1] = true
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "bIns")); ok {
		bp.inset[2] = emuToPt(v)
		bp.hasInset[2] = true
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "lIns")); ok {
		bp.inset[3] = emuToPt(v)
		bp.hasInset[3] = true
	}
	if sc.kind != xmlStart {
		return bp
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "normAutofit":
					bp.autoFit = "norm"
					if fs, ok := parseDMLPercentBytes(attrOrEmpty(sc, "fontScale")); ok && fs > 0 {
						bp.fontScale = fs
					}
					if lr, ok := parseDMLPercentBytes(attrOrEmpty(sc, "lnSpcReduction")); ok && lr > 0 {
						bp.lnSpcReduction = lr
					}
				case "spAutoFit":
					bp.autoFit = "shape"
				case "noAutofit":
					bp.autoFit = "none"
				case "prstTxWarp":
					if pr := strings.TrimSpace(sc.attrValue("prst")); pr != "" {
						bp.textWarp = pr
					}
					if sc.kind == xmlStart {
						wDepth := 1
						for wDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("gd") {
									name := strings.TrimSpace(sc.attrValue("name"))
									fmla := strings.TrimSpace(sc.attrValue("fmla"))
									if name != "" && strings.HasPrefix(fmla, "val ") {
										if fv, err := strconv.ParseFloat(strings.TrimSpace(strings.TrimPrefix(fmla, "val ")), 64); err == nil {
											if bp.textWarpAdjusts == nil {
												bp.textWarpAdjusts = make(map[string]float64)
											}
											bp.textWarpAdjusts[name] = fv
										}
									}
								}
								if sc.kind == xmlStart {
									wDepth++
								}
							case xmlEnd:
								wDepth--
							}
						}
						continue
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return bp
}

// docxApplyDMLStyleRef 将<wps:style>中的主题填充、描边与效果引用补全至未显式定义的dmlShapeProps
// 入参: sp 目标形状属性指针, ref 主题样式引用, theme 文档主题数据
func docxApplyDMLStyleRef(sp *dmlShapeProps, ref docxDMLStyleRef, theme *themeData) {
	if sp.Fill.Kind == dmlFillInherit && ref.hasFill && ref.fillIdx > 0 && ref.fillColor.Kind != dmlColorNone {
		sp.Fill = dmlFill{Kind: dmlFillSolid, Color: ref.fillColor}
	}
	if !sp.Stroke.HasLine && ref.hasLn && ref.lnIdx > 0 && ref.lnColor.Kind != dmlColorNone {
		w := 0.75
		if ref.lnIdx == 2 {
			w = 1.5
		} else if ref.lnIdx >= 3 {
			w = 2.25
		}
		sp.Stroke = dmlStroke{
			HasLine: true,
			Width:   w,
			Fill:    dmlFill{Kind: dmlFillSolid, Color: ref.lnColor},
			Cap:     gfxgo.CapButt,
			Join:    gfxgo.JoinMiter,
		}
	}
	if !pptxHasDMLEffects(sp.Effects) && ref.hasEff && ref.effIdx > 0 && theme != nil && ref.effIdx-1 < len(theme.FmtScheme.EffectStyles) {
		var effPh *gfxgo.Color
		if ref.effColor.Kind != dmlColorNone {
			if c, ok := theme.resolveColor(ref.effColor, nil, nil); ok {
				effPh = &c
			}
		}
		sp.Effects = pptxBindPHColorEffects(theme.FmtScheme.EffectStyles[ref.effIdx-1], effPh)
	}
}

// docxTransformElementsMatrix 对场景元素切片施加统一二维仿射变换矩阵（支持旋转与缩放）
// 入参: elems 场景元素切片, m 二维仿射变换矩阵
// 返回: []SceneElement 包裹变换分组后的场景元素切片
func docxTransformElementsMatrix(elems []SceneElement, m gfxgo.Matrix) []SceneElement {
	if len(elems) == 0 || m.IsZero() || m.IsIdentity() {
		return elems
	}
	out := make([]SceneElement, 0, len(elems)+2)
	out = append(out, SceneElement{
		Kind:  SceneElementGroupPush,
		Group: &SceneGroup{Opacity: 1, Matrix: m},
	})
	out = append(out, elems...)
	out = append(out, SceneElement{Kind: SceneElementGroupPop})
	return out
}

// docxResolveAnchorRect 按wp:anchor参照系、独立相对尺寸基准、对齐方式与百分比偏移计算浮动对象页面坐标矩形（保留真实出血与负坐标）
// 入参: anc 锚点定位配置, w 对象宽度, h 对象高度, pageW 页面宽度, pageH 页面高度, minY 正文区顶边Y, maxY 正文区底边Y, pageContentL 页面正文区左边界X, pageContentR 页面正文区右边界X, baseL 当前栏左边界X, baseR 当前栏右边界X, anchorX 锚点字符横坐标X, curY 当前段落纵坐标Y, lineH 锚点所在行高, fallbackX 回退X偏移, fallbackY 回退Y偏移, isEven 是否偶数页, mirrorMargins 是否启用对称页边距
// 返回: gfxgo.Rect 页面坐标系下的目标矩形
func docxResolveAnchorRect(anc *WordAnchor, w, h, pageW, pageH, minY, maxY, pageContentL, pageContentR, baseL, baseR, anchorX, curY, lineH float64, fallbackX, fallbackY float64, isEven, mirrorMargins bool) gfxgo.Rect {
	if anc == nil {
		x := baseL + fallbackX
		y := curY + fallbackY
		return gfxgo.RectXYWH(x, y, w, h)
	}
	if anc.PctWidth > 0 {
		sizeRelH := strings.ToLower(strings.TrimSpace(anc.SizeRelFromH))
		if sizeRelH == "" {
			sizeRelH = strings.ToLower(strings.TrimSpace(anc.RelFromH))
		}
		refW := baseR - baseL
		switch sizeRelH {
		case "page":
			refW = pageW
		case "margin":
			refW = pageContentR - pageContentL
		case "leftmargin":
			refW = pageContentL
		case "rightmargin":
			refW = pageW - pageContentR
		case "insidemargin":
			if mirrorMargins && isEven {
				refW = pageW - pageContentR
			} else {
				refW = pageContentL
			}
		case "outsidemargin":
			if mirrorMargins && isEven {
				refW = pageContentL
			} else {
				refW = pageW - pageContentR
			}
		}
		if nw := refW * anc.PctWidth; nw > 1 {
			w = nw
		}
	}
	if anc.PctHeight > 0 {
		sizeRelV := strings.ToLower(strings.TrimSpace(anc.SizeRelFromV))
		if sizeRelV == "" {
			sizeRelV = strings.ToLower(strings.TrimSpace(anc.RelFromV))
		}
		refH := maxY - minY
		switch sizeRelV {
		case "page":
			refH = pageH
		case "margin":
			refH = maxY - minY
		case "topmargin":
			refH = minY
		case "bottommargin":
			refH = pageH - maxY
		case "insidemargin":
			if mirrorMargins && isEven {
				refH = pageH - maxY
			} else {
				refH = minY
			}
		case "outsidemargin":
			if mirrorMargins && isEven {
				refH = minY
			} else {
				refH = pageH - maxY
			}
		}
		if nh := refH * anc.PctHeight; nh > 1 {
			h = nh
		}
	}
	if anc.SimplePos && (anc.HasPosX || anc.HasPosY) {
		return gfxgo.RectXYWH(anc.PosX, anc.PosY, w, h)
	}
	refL, refR := baseL, baseR
	switch strings.ToLower(strings.TrimSpace(anc.RelFromH)) {
	case "page":
		refL, refR = 0, pageW
	case "margin":
		refL, refR = pageContentL, pageContentR
	case "column":
		refL, refR = baseL, baseR
	case "character":
		if anchorX > 0 {
			if anc.HorizontalAlign != "" {
				refL, refR = anchorX, anchorX
			} else {
				refL, refR = anchorX, baseR
			}
		} else {
			refL, refR = baseL, baseR
		}
	case "leftmargin":
		refL, refR = 0, pageContentL
	case "rightmargin":
		refL, refR = pageContentR, pageW
	case "insidemargin":
		if mirrorMargins && isEven {
			refL, refR = pageContentR, pageW
		} else {
			refL, refR = 0, pageContentL
		}
	case "outsidemargin":
		if mirrorMargins && isEven {
			refL, refR = 0, pageContentL
		} else {
			refL, refR = pageContentR, pageW
		}
	}
	var x float64
	if anc.HorizontalAlign != "" {
		al := strings.ToLower(strings.TrimSpace(anc.HorizontalAlign))
		if al == "inside" {
			if isEven {
				al = "right"
			} else {
				al = "left"
			}
		} else if al == "outside" {
			if isEven {
				al = "left"
			} else {
				al = "right"
			}
		}
		switch al {
		case "center":
			x = refL + (refR-refL-w)*0.5
		case "right":
			x = refR - w
		default:
			x = refL
		}
	} else if anc.HasPctPosH {
		x = refL + (refR-refL)*anc.PctPosH
	} else if anc.HasPosX {
		x = refL + anc.PosX
	} else {
		x = refL + fallbackX
	}
	refT, refB := curY, maxY
	switch strings.ToLower(strings.TrimSpace(anc.RelFromV)) {
	case "page":
		refT, refB = 0, pageH
	case "margin":
		refT, refB = minY, maxY
	case "topmargin":
		refT, refB = 0, minY
	case "bottommargin":
		refT, refB = maxY, pageH
	case "insidemargin":
		if mirrorMargins && isEven {
			refT, refB = maxY, pageH
		} else {
			refT, refB = 0, minY
		}
	case "outsidemargin":
		if mirrorMargins && isEven {
			refT, refB = 0, minY
		} else {
			refT, refB = maxY, pageH
		}
	case "paragraph":
		refT, refB = curY, maxY
	case "line":
		lh := lineH
		if lh <= 0 {
			lh = docxDefaultFontSize * 1.2
		}
		refT, refB = curY, curY+lh
	}
	var y float64
	if anc.VerticalAlign != "" {
		al := strings.ToLower(strings.TrimSpace(anc.VerticalAlign))
		if al == "inside" {
			if isEven {
				al = "bottom"
			} else {
				al = "top"
			}
		} else if al == "outside" {
			if isEven {
				al = "top"
			} else {
				al = "bottom"
			}
		}
		switch al {
		case "center":
			y = refT + (refB-refT-h)*0.5
		case "bottom":
			y = refB - h
		default:
			y = refT
		}
	} else if anc.HasPctPosV {
		y = refT + (refB-refT)*anc.PctPosV
	} else if anc.HasPosY {
		y = refT + anc.PosY
	} else {
		y = refT + fallbackY
	}
	return gfxgo.RectXYWH(x, y, w, h)
}

// docxWrapPolygonIntervals 计算wrapPolygon在扫描带[y0,y1]内的精确水平排除区间（through支持凹多边形镂空绕排）
// 入参: poly 归一化21600坐标系绕排多边形顶点, bounds 浮动对象页面包围盒, y0 扫描带顶边Y, y1 扫描带底边Y, through 是否穿越型绕排
// 返回: []docxHorizSpan 水平排除区间列表, bool 是否命中排除区域
func docxWrapPolygonIntervals(poly []gfxgo.Point, bounds gfxgo.Rect, y0, y1 float64, through bool) ([]docxHorizSpan, bool) {
	if len(poly) < 3 || bounds.Width() <= 0 || bounds.Height() <= 0 {
		return []docxHorizSpan{{L: bounds.Min.X, R: bounds.Max.X}}, true
	}
	mapPt := func(pt gfxgo.Point) gfxgo.Point {
		return gfxgo.Pt(bounds.Min.X+(pt.X/21600.0)*bounds.Width(), bounds.Min.Y+(pt.Y/21600.0)*bounds.Height())
	}
	mapped := make([]gfxgo.Point, len(poly))
	for i := range poly {
		mapped[i] = mapPt(poly[i])
	}
	if !through {
		minX := math.Inf(1)
		maxX := math.Inf(-1)
		hit := false
		for i := 0; i < len(mapped); i++ {
			a := mapped[i]
			b := mapped[(i+1)%len(mapped)]
			if a.Y >= y0 && a.Y <= y1 {
				if a.X < minX {
					minX = a.X
				}
				if a.X > maxX {
					maxX = a.X
				}
				hit = true
			}
			for _, sy := range []float64{y0, y1, 0.5 * (y0 + y1)} {
				if (a.Y <= sy && b.Y >= sy) || (b.Y <= sy && a.Y >= sy) {
					dy := b.Y - a.Y
					if math.Abs(dy) > 1e-6 {
						t := (sy - a.Y) / dy
						ix := a.X + t*(b.X-a.X)
						if ix < minX {
							minX = ix
						}
						if ix > maxX {
							maxX = ix
						}
						hit = true
					}
				}
			}
		}
		if !hit || minX > maxX {
			return nil, false
		}
		return []docxHorizSpan{{L: minX, R: maxX}}, true
	}
	sampleYs := make([]float64, 0, 17+len(mapped)*2)
	const samples = 9
	spanH := y1 - y0
	for k := 0; k < samples; k++ {
		frac := (float64(k) + 0.5) / float64(samples)
		sampleYs = append(sampleYs, y0+frac*spanH)
	}
	eps := math.Max(spanH*0.002, 0.02)
	for _, pt := range mapped {
		if pt.Y >= y0 && pt.Y <= y1 {
			if pt.Y-eps > y0 {
				sampleYs = append(sampleYs, pt.Y-eps)
			}
			if pt.Y+eps < y1 {
				sampleYs = append(sampleYs, pt.Y+eps)
			}
		}
	}
	var intervals []docxHorizSpan
	for _, sy := range sampleYs {
		var xs []float64
		for i := 0; i < len(mapped); i++ {
			a := mapped[i]
			b := mapped[(i+1)%len(mapped)]
			if (a.Y <= sy && b.Y > sy) || (b.Y <= sy && a.Y > sy) {
				t := (sy - a.Y) / (b.Y - a.Y)
				xs = append(xs, a.X+t*(b.X-a.X))
			}
		}
		if len(xs) < 2 {
			continue
		}
		sort.Float64s(xs)
		for k := 0; k+1 < len(xs); k += 2 {
			if xs[k+1] > xs[k]+0.25 {
				intervals = append(intervals, docxHorizSpan{L: xs[k], R: xs[k+1]})
			}
		}
	}
	if len(intervals) == 0 {
		return nil, false
	}
	return docxMergeHorizSpans(intervals), true
}

// docxBuildTabLeaderElements 为制表位跨度构造按页面统一网格纵向对齐的前导符场景元素
// 入参: fonts 字体目录, leader 前导符样式名, x0 起点X坐标, x1 终点X坐标, baseY 文本基线Y坐标, fontSize 字号，单位pt, color 前导符颜色
// 返回: []SceneElement 前导符场景元素切片
func docxBuildTabLeaderElements(fonts *fontCatalog, leader string, x0, x1, baseY, fontSize float64, color gfxgo.Color) []SceneElement {
	w := x1 - x0
	if w <= 2.0 || leader == "" || leader == "none" {
		return nil
	}
	if fontSize <= 0 {
		fontSize = docxDefaultFontSize
	}
	switch strings.ToLower(leader) {
	case "underscore":
		ly := baseY + math.Max(fontSize*0.12, 0.8)
		return []SceneElement{{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    docxLinePath(x0+1, ly, x1-1, ly),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(color), Width: math.Max(fontSize*0.06, 0.5), Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		}}
	case "heavy":
		ly := baseY + math.Max(fontSize*0.12, 0.8)
		return []SceneElement{{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    docxLinePath(x0+1, ly, x1-1, ly),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(color), Width: math.Max(fontSize*0.14, 1.2), Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		}}
	}
	ch := "."
	switch strings.ToLower(leader) {
	case "hyphen":
		ch = "-"
	case "middledot":
		ch = "·"
	}
	chW := fonts.measureText("Calibri", false, false, fontSize, ch)
	step := math.Max(chW, fontSize*0.35)
	if math.IsNaN(x0) || math.IsInf(x0, 0) || math.IsNaN(x1) || math.IsInf(x1, 0) || math.IsNaN(step) || math.IsInf(step, 0) || step <= 0 {
		return nil
	}
	gridStart := math.Ceil((x0+1.0)/step) * step
	endLimit := x1 - 1.0
	if gridStart+chW*0.5 > endLimit {
		return nil
	}
	rawCount := math.Floor((endLimit-gridStart)/step) + 1
	if math.IsNaN(rawCount) || math.IsInf(rawCount, 0) || rawCount <= 0 {
		return nil
	}
	if rawCount > float64(docxMaxTabLeaderCount) {
		ly := baseY - fontSize*0.08
		strokeW := math.Max(fontSize*0.09, 0.6)
		dashOn := math.Max(chW*0.45, strokeW)
		capStyle := gfxgo.CapRound
		switch strings.ToLower(leader) {
		case "hyphen":
			ly = baseY - fontSize*0.30
			dashOn = math.Max(chW*0.75, strokeW)
			capStyle = gfxgo.CapButt
		case "middledot":
			ly = baseY - fontSize*0.32
		}
		dashOff := math.Max(step-dashOn, 0.5)
		return []SceneElement{{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    docxLinePath(gridStart, ly, endLimit, ly),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(color), Width: strokeW, Cap: capStyle, Join: gfxgo.JoinMiter, Dash: []float64{dashOn, dashOff}},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		}}
	}
	count := int(rawCount)
	txt := strings.Repeat(ch, count)
	st := buildSceneText(fonts, gridStart, baseY-fontSize*0.8, fontSize, "Calibri", false, false, color, txt)
	st.Baseline = baseY
	for i := range st.Glyphs {
		st.Glyphs[i].X = float64(i) * step
	}
	st.Width = float64(count-1)*step + chW
	return []SceneElement{{Kind: SceneElementText, Text: st}}
}

// docxClipElementsVerticalWithHook 按纵坐标区间[y0,y1]递归裁剪并平移含Group与Clip的场景元素切片并回调Text指针映射
// 入参: elems 待裁剪场景元素切片, y0 区间顶边Y, y1 区间底边Y, onText Text拷贝回调(oldT,newT,dy)
// 返回: []SceneElement 裁剪并归零平移后的场景元素切片
func docxClipElementsVerticalWithHook(elems []SceneElement, y0, y1 float64, onText func(oldT, newT *SceneText, dy float64)) []SceneElement {
	if len(elems) == 0 || y1 <= y0 {
		return nil
	}
	tm := gfxgo.Translate(0, -y0)
	findMatch := func(list []SceneElement, start int, pushKind, popKind SceneElementKind) int {
		depth := 1
		for j := start + 1; j < len(list); j++ {
			if list[j].Kind == pushKind {
				depth++
			} else if list[j].Kind == popKind {
				depth--
				if depth == 0 {
					return j
				}
			}
		}
		return len(list)
	}
	var clipSlice func(list []SceneElement, parentMat gfxgo.Matrix, inGroup bool) []SceneElement
	clipSlice = func(list []SceneElement, parentMat gfxgo.Matrix, inGroup bool) []SceneElement {
		var out []SceneElement
		for i := 0; i < len(list); i++ {
			el := list[i]
			switch el.Kind {
			case SceneElementGroupPush:
				endIdx := findMatch(list, i, SceneElementGroupPush, SceneElementGroupPop)
				localMat := gfxgo.Identity()
				if el.Group != nil && !el.Group.Matrix.IsZero() {
					localMat = el.Group.Matrix
				}
				childMat := parentMat.Mul(localMat)
				sub := clipSlice(list[i+1:endIdx], childMat, true)
				if len(sub) > 0 {
					cp := SceneGroup{Opacity: 1, Matrix: gfxgo.Identity()}
					if el.Group != nil {
						cp = *el.Group
					}
					if !inGroup {
						if cp.Matrix.IsZero() || cp.Matrix.IsIdentity() {
							cp.Matrix = tm
						} else {
							cp.Matrix = tm.Mul(cp.Matrix)
						}
					}
					out = append(out, SceneElement{Kind: SceneElementGroupPush, Group: &cp})
					out = append(out, sub...)
					out = append(out, SceneElement{Kind: SceneElementGroupPop})
				}
				i = endIdx
			case SceneElementClipPush:
				endIdx := findMatch(list, i, SceneElementClipPush, SceneElementClipPop)
				sub := clipSlice(list[i+1:endIdx], parentMat, inGroup)
				if len(sub) > 0 {
					var cpPtr *SceneClip
					if el.Clip != nil {
						cp := *el.Clip
						if !inGroup {
							if cp.Matrix.IsZero() || cp.Matrix.IsIdentity() {
								cp.Matrix = tm
							} else {
								cp.Matrix = tm.Mul(cp.Matrix)
							}
						}
						cpPtr = &cp
					}
					out = append(out, SceneElement{Kind: SceneElementClipPush, Clip: cpPtr})
					out = append(out, sub...)
					out = append(out, SceneElement{Kind: SceneElementClipPop})
				}
				i = endIdx
			case SceneElementText:
				if el.Text == nil {
					continue
				}
				r := gfxgo.RectXYWH(el.Text.X, el.Text.Y, el.Text.Width, el.Text.Height)
				if !el.Text.Matrix.IsZero() && !el.Text.Matrix.IsIdentity() {
					r = r.Transform(el.Text.Matrix)
				}
				if !parentMat.IsIdentity() {
					r = r.Transform(parentMat)
				}
				midY := r.Center().Y
				if midY >= y0-0.5 && midY < y1-0.5 {
					cp := *el.Text
					dy := 0.0
					if !inGroup {
						if cp.Matrix.IsZero() || cp.Matrix.IsIdentity() {
							cp.Y -= y0
							cp.Baseline -= y0
						} else {
							cp.Matrix = tm.Mul(cp.Matrix)
						}
						dy = -y0
					}
					newT := &cp
					if onText != nil {
						onText(el.Text, newT, dy)
					}
					out = append(out, SceneElement{Kind: SceneElementText, Text: newT})
				}
			case SceneElementImage:
				if el.Image == nil {
					continue
				}
				r := el.Image.Bounds
				if !el.Image.Matrix.IsZero() && !el.Image.Matrix.IsIdentity() {
					r = r.Transform(el.Image.Matrix)
				}
				if !parentMat.IsIdentity() {
					r = r.Transform(parentMat)
				}
				midY := r.Center().Y
				if midY >= y0-0.5 && midY < y1-0.5 {
					cp := *el.Image
					if !inGroup {
						if cp.Matrix.IsZero() || cp.Matrix.IsIdentity() {
							cp.Bounds = gfxgo.RectXYWH(cp.Bounds.Min.X, cp.Bounds.Min.Y-y0, cp.Bounds.Width(), cp.Bounds.Height())
						} else {
							cp.Matrix = tm.Mul(cp.Matrix)
						}
					}
					out = append(out, SceneElement{Kind: SceneElementImage, Image: &cp})
				}
			case SceneElementPath:
				if el.Path == nil {
					continue
				}
				b := el.Path.Path.Bounds()
				m := parentMat
				if !el.Path.Matrix.IsZero() && !el.Path.Matrix.IsIdentity() {
					m = m.Mul(el.Path.Matrix)
				}
				if !m.IsIdentity() {
					b = b.Transform(m)
				}
				if b.Max.Y > y0+0.5 && b.Min.Y < y1-0.5 {
					cp := *el.Path
					if !inGroup {
						if cp.Matrix.IsZero() || cp.Matrix.IsIdentity() {
							cp.Matrix = tm
						} else {
							cp.Matrix = tm.Mul(cp.Matrix)
						}
					}
					out = append(out, SceneElement{Kind: SceneElementPath, Path: &cp})
				}
			}
		}
		return out
	}
	return clipSlice(elems, gfxgo.Identity(), false)
}

// docxElementMaxBreakY 在[y0,limitY]内查找不截断文字行的最佳垂直分页切点
// 入参: elems 场景元素切片, y0 起始纵坐标Y, limitY 最大可用纵坐标上限
// 返回: float64 最佳垂直分页切点Y坐标
func docxElementMaxBreakY(elems []SceneElement, y0, limitY float64) float64 {
	best := limitY
	for _, el := range elems {
		if el.Kind == SceneElementText && el.Text != nil {
			top := el.Text.Y
			bot := el.Text.Y + el.Text.Height
			if top < limitY-0.5 && bot > limitY+0.5 && top > y0+4.0 && top < best {
				best = top
			}
		}
	}
	if best <= y0+4.0 {
		return limitY
	}
	return best
}

// docxVerticalRuneStep 计算与渲染器buildTextRenderData完全一致的单个竖排字符纵向步进
// 入参: fonts 字体目录, r 所属文本片段, size 字号，单位pt, ch 待测量字符, vMode 竖排模式标识
// 返回: float64 字符纵向步进距离，单位pt
func docxVerticalRuneStep(fonts *fontCatalog, r WordRun, size float64, ch rune, vMode string) float64 {
	if size <= 0 {
		size = docxDefaultFontSize
	}
	scaleX := r.CharScaleX
	if scaleX <= 0 {
		scaleX = 1.0
	}
	vm := fonts.measureVerticalRune(r.FontFamily, 0, r.Bold, r.Italic, size, ch, vMode, r.Lang)
	step := vm.Step
	if step <= 0 {
		step = size * 1.12
	}
	if vMode == "eaVert" && !isCJKRune(ch) && verticalPunctStyle(ch) == vertPunctNormal && scaleX != 1.0 {
		step = math.Max(step*scaleX, size*0.6)
	}
	return step + r.CharSpacing
}

// docxScaleBlocksNorm 按字号缩放比例与行距缩减比例调整块流以实现normAutofit自动缩排
// 入参: blocks 原始块切片, fontScale 字号缩放比例, lnSpcReduction 行距缩减比例
// 返回: []WordBlock 缩放后的块切片副本
func docxScaleBlocksNorm(blocks []WordBlock, fontScale, lnSpcReduction float64) []WordBlock {
	if fontScale <= 0 {
		fontScale = 1.0
	}
	lnFactor := 1.0
	if lnSpcReduction > 0 && lnSpcReduction < 0.9 {
		lnFactor = 1.0 - lnSpcReduction
	}
	out := make([]WordBlock, len(blocks))
	for i, blk := range blocks {
		out[i].Kind = blk.Kind
		if blk.Paragraph != nil {
			cp := *blk.Paragraph
			if lnFactor < 0.999 {
				if cp.LineRule == "exact" || cp.LineRule == "atLeast" {
					if cp.LineSpacing > 0 {
						cp.LineSpacing = math.Max(4.0, cp.LineSpacing*lnFactor)
					}
				} else {
					base := cp.LineSpacing
					if base <= 0 {
						base = 1.15
					}
					cp.LineSpacing = math.Max(0.75, base*lnFactor)
				}
			}
			cp.Runs = make([]WordRun, len(blk.Paragraph.Runs))
			for j, r := range blk.Paragraph.Runs {
				if r.FontSize <= 0 {
					r.FontSize = docxDefaultFontSize
				}
				r.FontSize = math.Max(4.0, r.FontSize*fontScale)
				cp.Runs[j] = r
			}
			out[i].Paragraph = &cp
		} else {
			out[i].Table = blk.Table
			out[i].SDT = blk.SDT
			out[i].AltChunk = blk.AltChunk
		}
	}
	return out
}

// docxPrefixNoteBlocks 为脚注或尾注替换原位<w:footnoteRef/>/<w:endnoteRef/>占位符或首段前置上标序号Run
// 入参: blocks 脚注或尾注块切片, label 序号标签文本
// 返回: []WordBlock 填充序号后的块切片副本
func docxPrefixNoteBlocks(blocks []WordBlock, label string) []WordBlock {
	hasRefToken := false
	for _, blk := range blocks {
		if blk.Paragraph != nil {
			for _, r := range blk.Paragraph.Runs {
				if r.IsFootnoteRef || r.IsEndnoteRef {
					hasRefToken = true
					break
				}
			}
		}
		if hasRefToken {
			break
		}
	}
	out := make([]WordBlock, len(blocks))
	prefixed := false
	for i, blk := range blocks {
		out[i].Kind = blk.Kind
		if blk.Paragraph != nil {
			cp := *blk.Paragraph
			cp.Runs = make([]WordRun, 0, len(blk.Paragraph.Runs)+2)
			if !hasRefToken && !prefixed {
				prefixed = true
				cp.Runs = append(cp.Runs,
					WordRun{Text: label, FontFamily: "Calibri", FontSize: docxFootnoteFontSize, Superscript: true, Color: gfxgo.Black},
					WordRun{Text: " ", FontFamily: "Calibri", FontSize: docxFootnoteFontSize, Color: gfxgo.Black},
				)
			}
			for _, r := range blk.Paragraph.Runs {
				if r.IsFootnoteRef || r.IsEndnoteRef {
					r.Text = label
					r.IsFootnoteRef = false
					r.IsEndnoteRef = false
					if !r.Superscript && !r.Subscript {
						r.Superscript = true
					}
				}
				if r.FontSize <= 0 {
					r.FontSize = docxFootnoteFontSize
				}
				cp.Runs = append(cp.Runs, r)
			}
			out[i].Paragraph = &cp
		} else {
			out[i].Table = blk.Table
			out[i].SDT = blk.SDT
			out[i].AltChunk = blk.AltChunk
		}
	}
	return out
}

// sortZElements 按relativeHeight/zIndex稳定排序页面背景或前景浮动元素
// 入参: items 带Z层叠序的场景元素组切片
// 返回: []SceneElement 排序展平后的场景元素切片
func sortZElements(items []docxZElement) []SceneElement {
	if len(items) == 0 {
		return nil
	}
	sort.SliceStable(items, func(i, j int) bool {
		return items[i].z < items[j].z
	})
	total := 0
	for _, it := range items {
		total += len(it.elems)
	}
	out := make([]SceneElement, 0, total)
	for _, it := range items {
		out = append(out, it.elems...)
	}
	return out
}

// docxNormalizeDynamicFieldExpr 将嵌套花括号域表达式规范化为内部动态域令牌串
// 入参: expr 含嵌套花括号的域表达式
// 返回: string 规范化后的动态域令牌串
func docxNormalizeDynamicFieldExpr(expr string) string {
	if !strings.ContainsRune(expr, '{') {
		return expr
	}
	var sb strings.Builder
	for i := 0; i < len(expr); {
		if expr[i] != '{' {
			sb.WriteByte(expr[i])
			i++
			continue
		}
		if strings.HasPrefix(expr[i:], docxFieldPageToken) ||
			strings.HasPrefix(expr[i:], docxFieldNumPagesToken) ||
			strings.HasPrefix(expr[i:], docxFieldNumWordsToken) ||
			strings.HasPrefix(expr[i:], docxFieldNumCharsToken) ||
			strings.HasPrefix(expr[i:], docxFieldSectionPagesToken) ||
			strings.HasPrefix(expr[i:], docxFieldSectionToken) ||
			strings.HasPrefix(expr[i:], docxFieldPageRefPrefix) ||
			strings.HasPrefix(expr[i:], docxFieldStyleRefPrefix) ||
			strings.HasPrefix(expr[i:], docxFieldIfPagePrefix) ||
			strings.HasPrefix(expr[i:], docxFieldRefPrefix) ||
			strings.HasPrefix(expr[i:], docxFieldNoteRefPrefix) ||
			strings.HasPrefix(expr[i:], docxFieldDocVarPrefix) ||
			strings.HasPrefix(expr[i:], docxFieldDocPropPrefix) ||
			strings.HasPrefix(expr[i:], docxFieldComparePrefix) ||
			strings.HasPrefix(expr[i:], docxFieldAutoTextPrefix) {
			endIdx := docxFindMatchingBrace(expr, i)
			if endIdx > i {
				sb.WriteString(expr[i : endIdx+1])
				i = endIdx + 1
				continue
			}
		}
		endIdx := docxFindMatchingBrace(expr, i)
		if endIdx <= i {
			sb.WriteByte(expr[i])
			i++
			continue
		}
		inner := strings.TrimSpace(expr[i+1 : endIdx])
		normInner := docxNormalizeDynamicFieldExpr(inner)
		fp := docxParseFieldInstruction(normInner)
		switch fp.cmd {
		case "PAGE":
			sb.WriteString(docxFieldPageToken)
		case "NUMPAGES":
			sb.WriteString(docxFieldNumPagesToken)
		case "NUMWORDS":
			sb.WriteString(docxFieldNumWordsToken)
		case "NUMCHARS":
			sb.WriteString(docxFieldNumCharsToken)
		case "SECTIONPAGES":
			sb.WriteString(docxFieldSectionPagesToken)
		case "SECTION":
			sb.WriteString(docxFieldSectionToken)
		case "DOCVARIABLE":
			if len(fp.args) > 0 && len(normInner) > len("DOCVARIABLE") {
				sb.WriteString(docxFieldDocVarPrefix)
				sb.WriteString(strings.TrimSpace(normInner[len("DOCVARIABLE"):]))
				sb.WriteString(docxFieldTokenSuffix)
			} else {
				sb.WriteString(expr[i : endIdx+1])
			}
		case "DOCPROPERTY":
			if len(fp.args) > 0 && len(normInner) > len("DOCPROPERTY") {
				sb.WriteString(docxFieldDocPropPrefix)
				sb.WriteString(strings.TrimSpace(normInner[len("DOCPROPERTY"):]))
				sb.WriteString(docxFieldTokenSuffix)
			} else {
				sb.WriteString(expr[i : endIdx+1])
			}
		case "PAGEREF":
			if len(fp.args) > 0 {
				sb.WriteString(docxFieldPageRefPrefix)
				sb.WriteString(fp.args[0])
				sb.WriteString(docxFieldTokenSuffix)
			} else {
				sb.WriteString(expr[i : endIdx+1])
			}
		case "STYLEREF":
			if len(fp.args) > 0 {
				styleName := strings.TrimSpace(strings.Join(fp.args, " "))
				if lvl, err := strconv.Atoi(styleName); err == nil && lvl >= 1 && lvl <= 9 {
					styleName = "Heading" + strconv.Itoa(lvl)
				}
				sb.WriteString(docxFieldStyleRefPrefix)
				if _, rev := fp.switches[`\l`]; rev {
					sb.WriteString(`\l `)
				}
				sb.WriteString(styleName)
				sb.WriteString(docxFieldTokenSuffix)
			} else {
				sb.WriteString(expr[i : endIdx+1])
			}
		case "REF":
			if len(fp.args) > 0 {
				sb.WriteString(docxFieldRefPrefix)
				sb.WriteString(fp.args[0])
				sb.WriteString(docxFieldTokenSuffix)
			} else {
				sb.WriteString(expr[i : endIdx+1])
			}
		case "NOTEREF":
			if len(fp.args) > 0 {
				sb.WriteString(docxFieldNoteRefPrefix)
				sb.WriteString(fp.args[0])
				sb.WriteString(docxFieldTokenSuffix)
			} else {
				sb.WriteString(expr[i : endIdx+1])
			}
		case "IF":
			sb.WriteString(docxFieldIfPagePrefix)
			sb.WriteString(normInner)
			sb.WriteString(docxFieldTokenSuffix)
		case "COMPARE":
			sb.WriteString(docxFieldComparePrefix)
			sb.WriteString(normInner)
			sb.WriteString(docxFieldTokenSuffix)
		case "AUTOTEXT":
			if len(fp.args) > 0 {
				sb.WriteString(docxFieldAutoTextPrefix)
				sb.WriteString(strings.TrimSpace(strings.Join(fp.args, " ")))
				sb.WriteString(docxFieldTokenSuffix)
			} else {
				sb.WriteString(expr[i : endIdx+1])
			}
		default:
			sb.WriteString(expr[i : endIdx+1])
		}
		i = endIdx + 1
	}
	return sb.String()
}

// docxEvalDocProperty 按标准、扩展与custom.xml全部自定义属性求值DOCPROPERTY域
// 入参: props 文档属性集, name 目标属性名
// 返回: string 属性值文本, bool 是否命中
func docxEvalDocProperty(props DocumentProperties, name string) (string, bool) {
	key := strings.ToLower(strings.TrimSpace(name))
	if key == "" {
		return "", false
	}
	switch key {
	case "title":
		return props.Title, props.Title != ""
	case "author", "creator":
		return props.Creator, props.Creator != ""
	case "subject":
		return props.Subject, props.Subject != ""
	case "keywords":
		return props.Keywords, props.Keywords != ""
	case "comments", "description":
		return props.Description, props.Description != ""
	case "lastsavedby", "lastmodifiedby":
		return props.LastModifiedBy, props.LastModifiedBy != ""
	case "category":
		return props.Category, props.Category != ""
	case "company":
		return props.Company, props.Company != ""
	case "manager":
		return props.Manager, props.Manager != ""
	case "template":
		return props.Template, props.Template != ""
	case "application":
		return props.Application, props.Application != ""
	case "appversion":
		return props.AppVersion, props.AppVersion != ""
	case "contentstatus", "status":
		return props.ContentStatus, props.ContentStatus != ""
	case "revision", "revisionnumber":
		return props.Revision, props.Revision != ""
	case "identifier":
		return props.Identifier, props.Identifier != ""
	case "language":
		return props.Language, props.Language != ""
	case "version":
		return props.Version, props.Version != ""
	case "created", "createtime":
		return props.Created, props.Created != ""
	case "modified", "lastsavedtime":
		return props.Modified, props.Modified != ""
	case "pages":
		if props.Pages > 0 {
			return strconv.Itoa(props.Pages), true
		}
	case "words":
		if props.Words > 0 {
			return strconv.Itoa(props.Words), true
		}
	case "characters":
		if props.Characters > 0 {
			return strconv.Itoa(props.Characters), true
		}
	case "lines":
		if props.Lines > 0 {
			return strconv.Itoa(props.Lines), true
		}
	case "paragraphs":
		if props.Paragraphs > 0 {
			return strconv.Itoa(props.Paragraphs), true
		}
	}
	for _, cp := range props.Custom {
		if strings.EqualFold(strings.TrimSpace(cp.Name), key) {
			if cp.Value == nil {
				return "", true
			}
			return fmt.Sprint(cp.Value), true
		}
	}
	return "", false
}

// docxCountDocWordsAndChars 实时统计整份WordDocument正文的词数与字符数（CJK按单字计词，拉丁按空白分词）
// 入参: d 文档对象指针
// 返回: int 词数, int 字符数
func docxCountDocWordsAndChars(d *WordDocument) (int, int) {
	if d == nil {
		return 0, 0
	}
	words, chars := 0, 0
	countText := func(s string) {
		inWord := false
		for _, r := range s {
			if unicode.IsSpace(r) {
				inWord = false
				continue
			}
			chars++
			if isCJKRune(r) {
				words++
				inWord = false
			} else if unicode.IsLetter(r) || unicode.IsDigit(r) {
				if !inWord {
					words++
					inWord = true
				}
			} else {
				inWord = false
			}
		}
	}
	var walk func(blks []WordBlock)
	walk = func(blks []WordBlock) {
		for i := range blks {
			if blks[i].Paragraph != nil {
				countText(docxParagraphPlainText(blks[i].Paragraph))
			}
			if blks[i].Table != nil {
				for ri := range blks[i].Table.Rows {
					for ci := range blks[i].Table.Rows[ri].Cells {
						walk(blks[i].Table.Rows[ri].Cells[ci].Blocks)
					}
				}
			}
			if blks[i].SDT != nil {
				walk(blks[i].SDT.Blocks)
			}
		}
	}
	for _, sec := range d.Sections {
		if sec != nil {
			walk(sec.Blocks)
		}
	}
	return words, chars
}

// docxStripStyleRefNonDelim 按STYLEREF的\t开关抑制非分隔符前缀文字，仅保留编号核心
// 入参: s 原始编号文本
// 返回: string 过滤后的编号文本
func docxStripStyleRefNonDelim(s string) string {
	var sb strings.Builder
	for _, r := range s {
		if unicode.IsDigit(r) || r == '.' || r == '-' || r == '_' || r == '/' || r == ':' {
			sb.WriteRune(r)
		}
	}
	if sb.Len() > 0 {
		return sb.String()
	}
	return strings.TrimSpace(s)
}

// docxParseSignatureLineAttrs 从<o:signatureline>或<w:signatureLine>节点属性解析WordSignatureLine模型
// 入参: sc 指向签名行节点的XML扫描器
// 返回: *WordSignatureLine 签名行元数据指针
func docxParseSignatureLineAttrs(sc *xmlScanner) *WordSignatureLine {
	if sc == nil {
		return nil
	}
	sl := &WordSignatureLine{
		ID:                   sc.attrValue("id"),
		SuggestedSigner:      sc.attrValue("suggestedsigner"),
		SuggestedSigner2:     sc.attrValue("suggestedsigner2"),
		SuggestedSignerEmail: sc.attrValue("suggestedsigneremail"),
		SigningInstructions:  sc.attrValue("signinginstructions"),
		ShowSignDate:         parseXMLBoolAttr(sc.attrValue("showsigndate")),
		AllowComments:        parseXMLBoolAttr(sc.attrValue("allowcomments")),
		ProviderID:           sc.attrValue("provid"),
	}
	if sl.SuggestedSigner == "" {
		sl.SuggestedSigner = sc.attrValue("suggestedSigner")
	}
	if sl.SuggestedSigner2 == "" {
		sl.SuggestedSigner2 = sc.attrValue("suggestedSigner2")
	}
	if sl.SuggestedSignerEmail == "" {
		sl.SuggestedSignerEmail = sc.attrValue("suggestedSignerEmail")
	}
	if sl.SigningInstructions == "" {
		sl.SigningInstructions = sc.attrValue("signingInstructions")
	}
	if sl.ProviderID == "" {
		sl.ProviderID = sc.attrValue("provId")
	}
	if v, ok := sc.attrString("showSignDate"); ok {
		sl.ShowSignDate = parseXMLBoolAttr(v)
	}
	if v, ok := sc.attrString("allowComments"); ok {
		sl.AllowComments = parseXMLBoolAttr(v)
	}
	return sl
}

// docxExpandAltChunkDataWithOptions 携带显式深度上限与父容器配置展开altChunk（深度上限<=0或budget==nil表示不限，触限时通过父容器Warning发出诊断告警）
// 入参: data altChunk原始字节载荷, contentType OPC内容类型, partPath 部件路径, altDepth 当前altChunk嵌套深度, parseDepth 继承的解析器递归深度, budget 剩余字节预算指针（nil表示不限）, maxAltDepth 最大altChunk嵌套深度（<=0不限）, maxParseDepth 最大解析递归深度（<=0不限）, parentPkg 父OPC容器包
// 返回: []WordBlock 展开后的块列表
func docxExpandAltChunkDataWithOptions(data []byte, contentType, partPath string, altDepth, parseDepth int, budget *int64, maxAltDepth, maxParseDepth int, parentPkg *opcPackage) []WordBlock {
	if len(data) == 0 {
		return nil
	}
	if (maxAltDepth > 0 && altDepth >= maxAltDepth) || (maxParseDepth > 0 && parseDepth >= maxParseDepth) {
		if parentPkg != nil && parentPkg.warning != nil {
			parentPkg.warning(Diagnostic{Stage: "parse", Code: "docxAltChunkDepthLimit", Part: partPath, Message: fmt.Sprintf("altChunk nesting depth exceeded limit (%d/%d)", altDepth, parseDepth)})
		}
		return nil
	}
	if budget != nil {
		if int64(len(data)) > *budget {
			if parentPkg != nil && parentPkg.warning != nil {
				parentPkg.warning(Diagnostic{Stage: "parse", Code: "docxAltChunkSizeLimit", Part: partPath, Message: fmt.Sprintf("altChunk byte size %d exceeds remaining budget %d", len(data), *budget)})
			}
			return nil
		}
		*budget -= int64(len(data))
	}
	ctLow := strings.ToLower(strings.TrimSpace(contentType))
	extLow := strings.ToLower(path.Ext(partPath))
	if strings.Contains(ctLow, "wordprocessingml") || extLow == ".docx" || (len(data) >= 4 && data[0] == 'P' && data[1] == 'K' && data[2] == 0x03 && data[3] == 0x04) {
		var subLimits ContainerLimits
		if parentPkg != nil {
			subLimits.MaxPartBytes = parentPkg.rawMaxPartBytes
			subLimits.MaxDepth = parentPkg.maxDepth
			if parentPkg.maxTotalBytes == 0 {
				subLimits.MaxTotalBytes = -1
			}
		}
		if subPkg, err := openOPCWithLimits(bytes.NewReader(data), int64(len(data)), subLimits); err == nil && subPkg != nil {
			if parentPkg != nil {
				subPkg.warning = parentPkg.warning
			}
			subParser := &docxParser{
				pkg:             subPkg,
				theme:           builtinDefaultTheme,
				docVars:         make(map[string]string),
				styles:          make(map[string]*docxStyle),
				abstractNums:    make(map[int]*docxAbstractNum),
				nums:            make(map[int]*docxNumDef),
				picBullets:      make(map[int]*WordImage),
				numState:        docxNumState{counters: make(map[int][9]int), started: make(map[int][9]bool)},
				defaultTabStop:  docxDefaultTabStop,
				hfCache:         make(map[string]*WordHeaderFooter),
				styleChainCache: make(map[string][]*docxStyle),
				seqCounters:     make(map[string]int),
				activeBookmarks: make(map[string]string),
				boundBookmarks:  make(map[string]bool),
				bookmarkTexts:   make(map[string]*strings.Builder),
				styleNumMap:     make(map[string][2]int),
				parseDepth:      parseDepth + 1,
				altChunkDepth:   altDepth + 1,
				altChunkBudget:  budget,
			}
			if subDoc, err2 := subParser.parse(); err2 == nil && subDoc != nil {
				var out []WordBlock
				for _, sec := range subDoc.Sections {
					if sec != nil {
						out = append(out, docxCloneBlocks(sec.Blocks)...)
					}
				}
				return out
			}
		}
	}
	if strings.Contains(ctLow, "html") || extLow == ".html" || extLow == ".htm" || docxIndexASCIICase(string(data), "<html") >= 0 || docxIndexASCIICase(string(data), "<p") >= 0 || docxIndexASCIICase(string(data), "<body") >= 0 || docxIndexASCIICase(string(data), "<table") >= 0 {
		return docxExpandHTMLToBlocks(data)
	}
	if strings.Contains(ctLow, "text/plain") || extLow == ".txt" {
		lines := strings.Split(strings.ReplaceAll(string(data), "\r\n", "\n"), "\n")
		out := make([]WordBlock, 0, len(lines))
		for _, ln := range lines {
			out = append(out, WordBlock{Kind: "paragraph", Paragraph: &WordParagraph{Runs: []WordRun{{Text: ln}}}})
		}
		return out
	}
	return nil
}

// docxIndexASCIICase 执行不改变字节长度的ASCII大小写无关子串查找
// 入参: s 源字符串, subLower 全小写ASCII目标子串
// 返回: int 首次命中的字节偏移，未找到返回-1
func docxIndexASCIICase(s, subLower string) int {
	n := len(subLower)
	if n == 0 {
		return 0
	}
	if len(s) < n {
		return -1
	}
	for i := 0; i <= len(s)-n; i++ {
		matched := true
		for j := 0; j < n; j++ {
			b := s[i+j]
			if b >= 'A' && b <= 'Z' {
				b += 'a' - 'A'
			}
			if b != subLower[j] {
				matched = false
				break
			}
		}
		if matched {
			return i
		}
	}
	return -1
}

// docxExpandHTMLToBlocks 将HTML片段轻量解析展开为结构化WordBlock切片（支持h1-h6、p、div、li、table/tr/td/th、b/strong、i/em、br与实体解码）
// 入参: raw HTML原始字节
// 返回: []WordBlock 展开后的块列表
func docxExpandHTMLToBlocks(raw []byte) []WordBlock {
	decodeEntities := func(s string) string {
		s = strings.ReplaceAll(s, "&nbsp;", " ")
		s = strings.ReplaceAll(s, "&lt;", "<")
		s = strings.ReplaceAll(s, "&gt;", ">")
		s = strings.ReplaceAll(s, "&quot;", `"`)
		s = strings.ReplaceAll(s, "&apos;", "'")
		s = strings.ReplaceAll(s, "&#39;", "'")
		s = strings.ReplaceAll(s, "&amp;", "&")
		return s
	}
	s := string(raw)
	if idx := docxIndexASCIICase(s, "<body"); idx >= 0 {
		if gt := strings.IndexByte(s[idx:], '>'); gt >= 0 {
			s = s[idx+gt+1:]
		}
	}
	if idx := docxIndexASCIICase(s, "</body>"); idx >= 0 {
		s = s[:idx]
	}
	var out []WordBlock
	var curRuns []WordRun
	var curStyle string
	var curOutline int
	var curBold, curItalic, inHead, inScript, inStyle bool
	var curTable *WordTable
	var curRow *WordTableRow
	var curCell *WordTableCell
	flushPara := func() {
		if len(curRuns) == 0 {
			return
		}
		p := &WordParagraph{
			StyleID:      curStyle,
			OutlineLevel: curOutline,
			Runs:         curRuns,
		}
		if curCell != nil {
			curCell.Blocks = append(curCell.Blocks, WordBlock{Kind: "paragraph", Paragraph: p})
		} else {
			out = append(out, WordBlock{Kind: "paragraph", Paragraph: p})
		}
		curRuns = nil
		curStyle = ""
		curOutline = 0
	}
	for pos := 0; pos < len(s); {
		lt := strings.IndexByte(s[pos:], '<')
		textEnd := len(s)
		if lt >= 0 {
			textEnd = pos + lt
		}
		if textEnd > pos && !inHead && !inScript && !inStyle {
			txt := decodeEntities(s[pos:textEnd])
			cleaned := strings.Join(strings.Fields(txt), " ")
			if cleaned != "" {
				curRuns = append(curRuns, WordRun{Text: cleaned, Bold: curBold, Italic: curItalic})
			}
		}
		if lt < 0 {
			break
		}
		gt := strings.IndexByte(s[textEnd:], '>')
		if gt < 0 {
			break
		}
		tagBody := strings.TrimSpace(s[textEnd+1 : textEnd+gt])
		pos = textEnd + gt + 1
		if tagBody == "" || strings.HasPrefix(tagBody, "!") || strings.HasPrefix(tagBody, "?") {
			continue
		}
		isEnd := strings.HasPrefix(tagBody, "/")
		if isEnd {
			tagBody = strings.TrimSpace(tagBody[1:])
		}
		name := strings.ToLower(tagBody)
		if sp := strings.IndexAny(name, " \t\r\n/"); sp >= 0 {
			name = name[:sp]
		}
		switch name {
		case "head":
			inHead = !isEnd
		case "script":
			inScript = !isEnd
		case "style":
			inStyle = !isEnd
		case "b", "strong":
			curBold = !isEnd
		case "i", "em":
			curItalic = !isEnd
		case "br":
			curRuns = append(curRuns, WordRun{Break: true})
		case "h1", "h2", "h3", "h4", "h5", "h6":
			flushPara()
			if !isEnd {
				lvl := int(name[1] - '0')
				curStyle = "Heading" + string(name[1])
				curOutline = lvl
				curBold = true
			} else {
				curBold = false
			}
		case "p", "div", "li":
			flushPara()
		case "table":
			flushPara()
			if !isEnd {
				curTable = &WordTable{}
			} else if curTable != nil {
				if curRow != nil {
					if curCell != nil {
						curRow.Cells = append(curRow.Cells, *curCell)
						curCell = nil
					}
					curTable.Rows = append(curTable.Rows, *curRow)
					curRow = nil
				}
				out = append(out, WordBlock{Kind: "table", Table: curTable})
				curTable = nil
			}
		case "tr":
			flushPara()
			if !isEnd && curTable != nil {
				if curRow != nil {
					if curCell != nil {
						curRow.Cells = append(curRow.Cells, *curCell)
						curCell = nil
					}
					curTable.Rows = append(curTable.Rows, *curRow)
				}
				curRow = &WordTableRow{}
			} else if isEnd && curTable != nil && curRow != nil {
				if curCell != nil {
					curRow.Cells = append(curRow.Cells, *curCell)
					curCell = nil
				}
				curTable.Rows = append(curTable.Rows, *curRow)
				curRow = nil
			}
		case "td", "th":
			flushPara()
			if !isEnd && curRow != nil {
				if curCell != nil {
					curRow.Cells = append(curRow.Cells, *curCell)
				}
				curCell = &WordTableCell{}
				if name == "th" {
					curBold = true
				}
			} else if isEnd && curRow != nil && curCell != nil {
				curRow.Cells = append(curRow.Cells, *curCell)
				curCell = nil
				if name == "th" {
					curBold = false
				}
			}
		}
	}
	flushPara()
	return out
}

// docxDistributeMultiColFootnotes 按流式顺序将脚注均衡划分到各栏并最小化最大栏高
// 入参: list 脚注条目切片, cols 分栏总数
// 返回: []int 每条脚注对应的0基栏索引, float64 最大栏高pt
func docxDistributeMultiColFootnotes(list []docxPageFootnote, cols int) ([]int, float64) {
	n := len(list)
	if n == 0 {
		return nil, 0
	}
	assign := make([]int, n)
	if cols <= 1 {
		s := 0.0
		for _, fn := range list {
			s += fn.height
		}
		return assign, s
	}
	if n <= cols {
		maxH := 0.0
		for i, fn := range list {
			assign[i] = i
			if fn.height > maxH {
				maxH = fn.height
			}
		}
		return assign, maxH
	}
	pref := make([]float64, n+1)
	for i, fn := range list {
		pref[i+1] = pref[i] + fn.height
	}
	dp := make([][]float64, cols+1)
	split := make([][]int, cols+1)
	for k := 0; k <= cols; k++ {
		dp[k] = make([]float64, n+1)
		split[k] = make([]int, n+1)
		for i := 1; i <= n; i++ {
			dp[k][i] = math.Inf(1)
		}
	}
	for i := 1; i <= n; i++ {
		dp[1][i] = pref[i]
		split[1][i] = 0
	}
	for k := 2; k <= cols; k++ {
		for i := 1; i <= n; i++ {
			best := math.Inf(1)
			bestJ := 0
			for j := 0; j <= i; j++ {
				cur := math.Max(dp[k-1][j], pref[i]-pref[j])
				if cur < best {
					best = cur
					bestJ = j
				}
			}
			dp[k][i] = best
			split[k][i] = bestJ
		}
	}
	end := n
	for k := cols; k >= 1; k-- {
		start := split[k][end]
		for i := start; i < end; i++ {
			assign[i] = k - 1
		}
		end = start
	}
	return assign, dp[cols][n]
}

// docxMultiColFootnotesHeight 计算按指定栏数流式均衡排布脚注后的最大栏高
// 入参: list 脚注条目切片, cols 分栏总数
// 返回: float64 占用的最大栏高pt
func docxMultiColFootnotesHeight(list []docxPageFootnote, cols int) float64 {
	_, maxH := docxDistributeMultiColFootnotes(list, cols)
	return maxH
}

// docxFormatListNum 按LISTNUM内置列表模板格式化指定层级编号
// 入参: listName 列表模板名（NumberDefault/LegalDefault/OutlineDefault）, lvl 1基层级, cnts 各层级计数数组
// 返回: string 格式化后的列表编号文本
func docxFormatListNum(listName string, lvl int, cnts [9]int) string {
	if lvl < 1 {
		lvl = 1
	}
	if lvl > 9 {
		lvl = 9
	}
	n := cnts[lvl-1]
	if n <= 0 {
		n = 1
	}
	switch strings.ToLower(strings.TrimSpace(listName)) {
	case "legaldefault":
		var parts []string
		for i := 0; i < lvl; i++ {
			v := cnts[i]
			if v <= 0 {
				v = 1
			}
			parts = append(parts, strconv.Itoa(v))
		}
		return strings.Join(parts, ".") + "."
	case "outlinedefault":
		switch lvl {
		case 1:
			return docxFormatRoman(n) + "."
		case 2:
			return docxFormatLetters(n, true) + "."
		case 3:
			return strconv.Itoa(n) + "."
		case 4:
			return docxFormatLetters(n, false) + ")"
		default:
			return "(" + strconv.Itoa(n) + ")"
		}
	default:
		switch lvl {
		case 1:
			return strconv.Itoa(n) + ")"
		case 2:
			return docxFormatLetters(n, false) + ")"
		case 3:
			return strings.ToLower(docxFormatRoman(n)) + ")"
		default:
			return "(" + strconv.Itoa(n) + ")"
		}
	}
}

// docxRelativeListLabel 对多级列表编号生成相对上下文编号（多级如1.2.3返回末级2.3或3，单级原样返回）
// 入参: label 完整编号标签
// 返回: string 相对编号标签
func docxRelativeListLabel(label string) string {
	trimmed := strings.TrimSpace(label)
	core := strings.TrimRight(trimmed, ".")
	if idx := strings.LastIndexByte(core, '.'); idx >= 0 && idx+1 < len(core) {
		return core[idx+1:]
	}
	return trimmed
}

// docxChapSepString 将Word章节页码分隔符枚举值转换为渲染分隔字符
// 入参: sep chapSep枚举名（hyphen/period/colon/emDash/enDash）
// 返回: string 分隔字符串
func docxChapSepString(sep string) string {
	switch strings.ToLower(strings.TrimSpace(sep)) {
	case "period":
		return "."
	case "colon":
		return ":"
	case "emdash":
		return "—"
	case "endash":
		return "–"
	default:
		return "-"
	}
}

// docxRotatedAABB 计算矩形绕其中心点顺时针旋转rotDeg度后的外接轴对齐包围盒
// 入参: rect 原始矩形, rotDeg 旋转角度（度）
// 返回: gfxgo.Rect 旋转后外接矩形
func docxRotatedAABB(rect gfxgo.Rect, rotDeg float64) gfxgo.Rect {
	if rotDeg == 0 || rect.Empty() {
		return rect
	}
	cx, cy := (rect.Min.X+rect.Max.X)*0.5, (rect.Min.Y+rect.Max.Y)*0.5
	rad := rotDeg * math.Pi / 180.0
	cos, sin := math.Cos(rad), math.Sin(rad)
	corners := [4]gfxgo.Point{
		{X: rect.Min.X, Y: rect.Min.Y},
		{X: rect.Max.X, Y: rect.Min.Y},
		{X: rect.Max.X, Y: rect.Max.Y},
		{X: rect.Min.X, Y: rect.Max.Y},
	}
	minX, minY := math.Inf(1), math.Inf(1)
	maxX, maxY := math.Inf(-1), math.Inf(-1)
	for _, pt := range corners {
		dx, dy := pt.X-cx, pt.Y-cy
		rx := cx + dx*cos - dy*sin
		ry := cy + dx*sin + dy*cos
		if rx < minX {
			minX = rx
		}
		if rx > maxX {
			maxX = rx
		}
		if ry < minY {
			minY = ry
		}
		if ry > maxY {
			maxY = ry
		}
	}
	return gfxgo.Rect{Min: gfxgo.Pt(minX, minY), Max: gfxgo.Pt(maxX, maxY)}
}

// docxRotateBoundsAndWrapPolygon 将矩形及归一化21600绕排多边形同步绕中心旋转并重新映射至旋转后外接矩形
// 入参: bounds 原始包围盒, poly 原始21600坐标系多边形, rotDeg 旋转角度（度）
// 返回: gfxgo.Rect 旋转后外接包围盒, []gfxgo.Point 旋转并重新归一化后的21600多边形
func docxRotateBoundsAndWrapPolygon(bounds gfxgo.Rect, poly []gfxgo.Point, rotDeg float64) (gfxgo.Rect, []gfxgo.Point) {
	rotBox := docxRotatedAABB(bounds, rotDeg)
	if len(poly) < 3 || bounds.Width() <= 0 || bounds.Height() <= 0 || rotBox.Width() <= 0 || rotBox.Height() <= 0 {
		return rotBox, poly
	}
	cx, cy := (bounds.Min.X+bounds.Max.X)*0.5, (bounds.Min.Y+bounds.Max.Y)*0.5
	rad := rotDeg * math.Pi / 180.0
	cos, sin := math.Cos(rad), math.Sin(rad)
	out := make([]gfxgo.Point, len(poly))
	for i, pt := range poly {
		px := bounds.Min.X + (pt.X/21600.0)*bounds.Width()
		py := bounds.Min.Y + (pt.Y/21600.0)*bounds.Height()
		dx, dy := px-cx, py-cy
		rx := cx + dx*cos - dy*sin
		ry := cy + dx*sin + dy*cos
		out[i] = gfxgo.Pt(
			((rx-rotBox.Min.X)/rotBox.Width())*21600.0,
			((ry-rotBox.Min.Y)/rotBox.Height())*21600.0,
		)
	}
	return rotBox, out
}

// docxBuildShapeWrapPolygon 基于形状预设或自定义矢量轮廓自动采样生成Tight/Through绕排多边形（21600归一化坐标）
// 入参: sh 矢量形状指针, bounds 未旋转页面包围盒, rotDeg 旋转角度, wrapBox 最终目标外接包围盒
// 返回: []gfxgo.Point 自动生成的21600归一化绕排多边形
func docxBuildShapeWrapPolygon(sh *WordShape, bounds gfxgo.Rect, rotDeg float64, wrapBox gfxgo.Rect) []gfxgo.Point {
	if sh == nil || bounds.Width() <= 0 || bounds.Height() <= 0 || wrapBox.Width() <= 0 || wrapBox.Height() <= 0 {
		return nil
	}
	var p gfxgo.Path
	if sh.CustomPath != nil && !sh.CustomPath.Empty() {
		p = *sh.CustomPath
	} else {
		preset := sh.PresetGeometry
		if preset == "" || preset == "rect" {
			return nil
		}
		p = buildPresetGeometry(preset, bounds.Width(), bounds.Height(), sh.AdjustValues)
	}
	if p.Empty() {
		return nil
	}
	flat := p.Flatten(1.5)
	cx, cy := (bounds.Min.X+bounds.Max.X)*0.5, (bounds.Min.Y+bounds.Max.Y)*0.5
	rad := rotDeg * math.Pi / 180.0
	cos, sin := math.Cos(rad), math.Sin(rad)
	var pts []gfxgo.Point
	for seg := range flat.Segments() {
		if seg.Verb == gfxgo.VerbMove || seg.Verb == gfxgo.VerbLine {
			px := bounds.Min.X + seg.P0.X
			py := bounds.Min.Y + seg.P0.Y
			if rotDeg != 0 {
				dx, dy := px-cx, py-cy
				px = cx + dx*cos - dy*sin
				py = cy + dx*sin + dy*cos
			}
			pts = append(pts, gfxgo.Pt(
				((px-wrapBox.Min.X)/wrapBox.Width())*21600.0,
				((py-wrapBox.Min.Y)/wrapBox.Height())*21600.0,
			))
		}
	}
	if len(pts) < 3 {
		return nil
	}
	if len(pts) > 96 {
		step := float64(len(pts)) / 96.0
		sampled := make([]gfxgo.Point, 0, 96)
		for i := 0; i < 96; i++ {
			idx := int(float64(i) * step)
			if idx >= len(pts) {
				idx = len(pts) - 1
			}
			sampled = append(sampled, pts[idx])
		}
		pts = sampled
	}
	return pts
}

// docxBuildImageAlphaWrapPolygon 扫描带透明通道图像的有效不透明像素轮廓生成Tight/Through绕排多边形
// 入参: im 图像对象指针, bounds 未旋转页面包围盒, rotDeg 旋转角度, wrapBox 最终目标外接包围盒
// 返回: []gfxgo.Point 自动生成的21600归一化绕排多边形
func docxBuildImageAlphaWrapPolygon(im *WordImage, bounds gfxgo.Rect, rotDeg float64, wrapBox gfxgo.Rect) []gfxgo.Point {
	if im == nil || len(im.Data) == 0 || bounds.Width() <= 0 || bounds.Height() <= 0 || wrapBox.Width() <= 0 || wrapBox.Height() <= 0 {
		return nil
	}
	rgba, _, err := baseimg.Decode(im.Data)
	if err != nil || rgba == nil {
		return nil
	}
	rb := rgba.Bounds()
	imgW, imgH := rb.Dx(), rb.Dy()
	if imgW < 2 || imgH < 2 {
		return nil
	}
	const bands = 24
	var leftPts, rightPts []gfxgo.Point
	hasTransparent := false
	for b := 0; b < bands; b++ {
		y0 := rb.Min.Y + (b*imgH)/bands
		y1 := rb.Min.Y + ((b+1)*imgH)/bands
		if y1 <= y0 {
			y1 = y0 + 1
		}
		minX, maxX := imgW, -1
		for y := y0; y < y1 && y < rb.Max.Y; y++ {
			rowOff := (y - rb.Min.Y) * rgba.Stride
			for x := 0; x < imgW; x++ {
				a := rgba.Pix[rowOff+x*4+3]
				if a > 16 {
					if x < minX {
						minX = x
					}
					if x > maxX {
						maxX = x
					}
				} else {
					hasTransparent = true
				}
			}
		}
		if maxX >= minX {
			vy := (float64(b) + 0.5) / float64(bands) * 21600.0
			lx := float64(minX) / float64(imgW) * 21600.0
			rx := float64(maxX+1) / float64(imgW) * 21600.0
			leftPts = append(leftPts, gfxgo.Pt(lx, vy))
			rightPts = append(rightPts, gfxgo.Pt(rx, vy))
		}
	}
	if !hasTransparent || len(leftPts) < 2 {
		return nil
	}
	poly := make([]gfxgo.Point, 0, len(leftPts)+len(rightPts))
	poly = append(poly, leftPts...)
	for i := len(rightPts) - 1; i >= 0; i-- {
		poly = append(poly, rightPts[i])
	}
	if rotDeg != 0 {
		_, poly = docxRotateBoundsAndWrapPolygon(bounds, poly, rotDeg)
	}
	return poly
}

// docxTrimTrailingEmptyHideMarkBlock 依据<w:hideMark/>规则剔除单元格末尾无内容的空段落块
// 入参: blocks 单元格块列表
// 返回: []WordBlock 去除末尾空段标记后的块切片
func docxTrimTrailingEmptyHideMarkBlock(blocks []WordBlock) []WordBlock {
	if len(blocks) == 0 {
		return blocks
	}
	last := blocks[len(blocks)-1]
	if docxNormalizeBlockKind(last) != "paragraph" || last.Paragraph == nil {
		return blocks
	}
	p := last.Paragraph
	if p.ListLabel != "" || p.ListBulletImage != nil || p.MathPara != nil {
		return blocks
	}
	for _, r := range p.Runs {
		if r.Text != "" || r.Image != nil || r.Shape != nil || r.Chart != nil || r.SmartArt != nil || r.VML != nil || r.Math != nil || r.Ruby != nil || r.SDT != nil || r.FormField != nil || r.FootnoteID > 0 || r.EndnoteID > 0 {
			return blocks
		}
	}
	return blocks[:len(blocks)-1]
}

// docxApplyCellFitText 按<w:tcFitText/>对单元格内每行文本应用横向压缩或均匀分散以精确匹配单元格内宽
// 入参: elems 单元格已排版的场景元素切片, innerW 单元格可用内容宽度
// 返回: []SceneElement 适应文字宽度调整后的场景元素切片
func docxApplyCellFitText(elems []SceneElement, innerW float64) []SceneElement {
	if len(elems) == 0 || innerW <= 4.0 {
		return elems
	}
	type lineGroup struct {
		baseY   float64
		indices []int
	}
	var groups []lineGroup
	for i, el := range elems {
		if el.Kind != SceneElementText || el.Text == nil {
			continue
		}
		placed := false
		for gi := range groups {
			if math.Abs(groups[gi].baseY-el.Text.Baseline) <= 1.5 {
				groups[gi].indices = append(groups[gi].indices, i)
				placed = true
				break
			}
		}
		if !placed {
			groups = append(groups, lineGroup{baseY: el.Text.Baseline, indices: []int{i}})
		}
	}
	if len(groups) == 0 {
		return elems
	}
	out := append([]SceneElement(nil), elems...)
	for _, g := range groups {
		minX := math.Inf(1)
		maxX := math.Inf(-1)
		glyphTotal := 0
		for _, idx := range g.indices {
			st := out[idx].Text
			if st.X < minX {
				minX = st.X
			}
			if st.X+st.Width > maxX {
				maxX = st.X + st.Width
			}
			glyphTotal += len(st.Glyphs)
		}
		lineW := maxX - minX
		if lineW <= 0.5 || math.Abs(lineW-innerW) <= 0.5 {
			continue
		}
		if lineW > innerW {
			scale := innerW / lineW
			for _, idx := range g.indices {
				st := *out[idx].Text
				st.X = (st.X - minX) * scale
				st.Width *= scale
				if len(st.Glyphs) > 0 {
					gl := append([]SceneGlyph(nil), st.Glyphs...)
					for gi := range gl {
						gl[gi].X *= scale
						gl[gi].Advance *= scale
					}
					st.Glyphs = gl
				}
				st.Matrix = gfxgo.Scale(scale, 1.0)
				out[idx].Text = &st
			}
		} else if glyphTotal > 1 {
			extra := (innerW - lineW) / float64(glyphTotal-1)
			seq := 0
			for _, idx := range g.indices {
				st := *out[idx].Text
				shiftStart := float64(seq) * extra
				st.X = (st.X - minX) + shiftStart
				if len(st.Glyphs) > 0 {
					gl := append([]SceneGlyph(nil), st.Glyphs...)
					for gi := range gl {
						gl[gi].X += float64(gi) * extra
					}
					st.Glyphs = gl
					st.Width += float64(len(gl)-1) * extra
					seq += len(gl)
				}
				out[idx].Text = &st
			}
		}
	}
	return out
}

// docxApplyRowRevToBlocks 在审阅全显模式下将表格行级ins/del修订继承至单元格内未显式标修订的Run
// 入参: blocks 单元格块列表, rev 表格行修订指针
func docxApplyRowRevToBlocks(blocks []WordBlock, rev *WordRevision) {
	if rev == nil {
		return
	}
	for bi := range blocks {
		blk := &blocks[bi]
		if blk.Paragraph != nil {
			for ri := range blk.Paragraph.Runs {
				if blk.Paragraph.Runs[ri].Revision == nil {
					blk.Paragraph.Runs[ri].Revision = rev
				}
			}
		}
		if blk.SDT != nil {
			docxApplyRowRevToBlocks(blk.SDT.Blocks, rev)
		}
	}
}

// docxPopulateVMLStyleFlags 扫描原始VML XML为每个顶层形状提取mso-fit-shape-to-text与显式绕排边距标记
// 入参: v 目标WordVML指针, raw 原始pict/object XML字节
func docxPopulateVMLStyleFlags(v *WordVML, raw []byte) {
	if v == nil || len(raw) == 0 || len(v.shapes) == 0 {
		return
	}
	v.fitShapeToText = make([]bool, len(v.shapes))
	v.hasWrapDist = make([][4]bool, len(v.shapes))
	parseStyleFlags := func(style string) (fit bool, wd [4]bool) {
		for _, part := range strings.Split(style, ";") {
			kv := strings.SplitN(part, ":", 2)
			if len(kv) != 2 {
				continue
			}
			k := strings.ToLower(strings.TrimSpace(kv[0]))
			val := strings.ToLower(strings.TrimSpace(kv[1]))
			switch k {
			case "mso-fit-shape-to-text":
				if val == "t" || val == "true" || val == "1" {
					fit = true
				}
			case "mso-wrap-distance-top":
				wd[0] = true
			case "mso-wrap-distance-right":
				wd[1] = true
			case "mso-wrap-distance-bottom":
				wd[2] = true
			case "mso-wrap-distance-left":
				wd[3] = true
			}
		}
		return fit, wd
	}
	isVMLTopTag := func(loc string) bool {
		switch strings.ToLower(loc) {
		case "shape", "rect", "roundrect", "oval", "line", "polyline", "curve", "arc", "group", "image":
			return true
		}
		return false
	}
	sc := newXMLScanner(raw)
	rootDepth := -1
	depth := 0
	shapeIdx := -1
	inTopShapeDepth := -1
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if rootDepth < 0 && (strings.EqualFold(loc, "pict") || strings.EqualFold(loc, "object")) {
				rootDepth = depth
			} else if rootDepth >= 0 && depth == rootDepth+1 && isVMLTopTag(loc) {
				shapeIdx++
				if shapeIdx < len(v.shapes) {
					fit, wd := parseStyleFlags(sc.attrValue("style"))
					if fit {
						v.fitShapeToText[shapeIdx] = true
					}
					v.hasWrapDist[shapeIdx] = wd
				}
				if sc.kind == xmlStart {
					inTopShapeDepth = depth
				}
			} else if inTopShapeDepth >= 0 && shapeIdx >= 0 && shapeIdx < len(v.shapes) && strings.EqualFold(loc, "textbox") {
				fit, _ := parseStyleFlags(sc.attrValue("style"))
				if fit {
					v.fitShapeToText[shapeIdx] = true
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if inTopShapeDepth >= 0 && depth <= inTopShapeDepth {
				inTopShapeDepth = -1
			}
		}
	}
}

// loadFootnotes 加载并解析word/footnotes.xml脚注部件（含自定义分隔线与续注提示）
// 返回: []WordNote 脚注条目切片
func (p *docxParser) loadFootnotes() []WordNote {
	part := ""
	explicitRel := false
	if rel, ok := p.pkg.firstRelByType(p.mainPart, relTypeFootnotes); ok {
		explicitRel = true
		part = p.pkg.resolveTarget(p.mainPart, rel.Target)
	}
	if part == "" && p.pkg.hasPart("word/footnotes.xml") {
		part = "word/footnotes.xml"
	}
	if part == "" {
		return nil
	}
	return p.parseNotesPart(part, "footnote", explicitRel)
}

// loadEndnotes 加载并解析word/endnotes.xml尾注部件（含自定义分隔线与续注提示）
// 返回: []WordNote 尾注条目切片
func (p *docxParser) loadEndnotes() []WordNote {
	part := ""
	explicitRel := false
	if rel, ok := p.pkg.firstRelByType(p.mainPart, relTypeEndnotes); ok {
		explicitRel = true
		part = p.pkg.resolveTarget(p.mainPart, rel.Target)
	}
	if part == "" && p.pkg.hasPart("word/endnotes.xml") {
		part = "word/endnotes.xml"
	}
	if part == "" {
		return nil
	}
	return p.parseNotesPart(part, "endnote", explicitRel)
}

// parseNotesPart 解析footnotes.xml或endnotes.xml内的全部注释条目及自定义分隔线/续注提示
// 入参: part 注释部件路径, itemTag 条目元素本地名, explicitRel 是否由关系显式声明
// 返回: []WordNote 解析后的注释条目切片
func (p *docxParser) parseNotesPart(part, itemTag string, explicitRel bool) []WordNote {
	data, err := p.readXMLPartMCE(part)
	if err != nil {
		if explicitRel && p.mceErr == nil {
			p.recordStrictErr(fmt.Errorf("strict missing referenced notes part %q: %w", part, err))
		}
		return nil
	}
	if len(data) == 0 {
		return nil
	}
	savedStack := p.fieldStack
	p.fieldStack = nil
	defer func() { p.fieldStack = savedStack }()
	isFn := itemTag == "footnote"
	var notes []WordNote
	sc := p.newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart || !sc.isLocal(itemTag) {
			continue
		}
		id := 0
		if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
			id = int(v)
		}
		typ := strings.TrimSpace(sc.attrValue("type"))
		if typ == "" {
			typ = "normal"
		}
		raw := sc.captureElementXML()
		if typ == "separator" || typ == "continuationSeparator" || typ == "continuationNotice" {
			var blocks []WordBlock
			p.withIsolatedNumState(func() {
				blocks = p.parseBlockStream(raw, part)
			})
			hasCustom := false
			for _, blk := range blocks {
				if blk.Table != nil || blk.SDT != nil {
					hasCustom = true
					break
				}
				if blk.Paragraph != nil {
					if strings.TrimSpace(docxParagraphPlainText(blk.Paragraph)) != "" || blk.Paragraph.Borders[0] != nil || blk.Paragraph.Borders[2] != nil {
						hasCustom = true
						break
					}
					for _, r := range blk.Paragraph.Runs {
						if r.Image != nil || r.Shape != nil || r.VML != nil {
							hasCustom = true
							break
						}
					}
				}
			}
			if hasCustom {
				if isFn {
					switch typ {
					case "separator":
						p.footnoteSep = blocks
					case "continuationSeparator":
						p.footnoteContSep = blocks
					case "continuationNotice":
						p.footnoteContNotice = blocks
					}
				} else {
					switch typ {
					case "separator":
						p.endnoteSep = blocks
					case "continuationSeparator":
						p.endnoteContSep = blocks
					case "continuationNotice":
						p.endnoteContNotice = blocks
					}
				}
			}
			continue
		}
		if id <= 0 {
			continue
		}
		var blocks []WordBlock
		p.withIsolatedNumState(func() {
			blocks = p.parseBlockStream(raw, part)
		})
		notes = append(notes, WordNote{ID: id, Type: typ, Blocks: blocks})
	}
	return notes
}

// loadComments 加载并解析word/comments.xml及Office 365现代线程批注部件(commentsExtended/commentsIds/commentsExtensible/people)
// 返回: []WordComment 批注条目切片
func (p *docxParser) loadComments() []WordComment {
	part := ""
	explicitRel := false
	if rel, ok := p.pkg.firstRelByType(p.mainPart, relTypeComments); ok {
		explicitRel = true
		part = p.pkg.resolveTarget(p.mainPart, rel.Target)
	}
	if part == "" && p.pkg.hasPart("word/comments.xml") {
		part = "word/comments.xml"
	}
	if part == "" {
		return nil
	}
	data, err := p.readXMLPartMCE(part)
	if err != nil {
		if explicitRel && p.mceErr == nil {
			p.recordStrictErr(fmt.Errorf("strict missing referenced comments part %q: %w", part, err))
		}
		return nil
	}
	if len(data) == 0 {
		return nil
	}
	savedStack := p.fieldStack
	p.fieldStack = nil
	defer func() { p.fieldStack = savedStack }()
	var comments []WordComment
	sc := p.newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart || !sc.isLocal("comment") {
			continue
		}
		id := 0
		if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
			id = int(v)
		}
		author := sc.attrValue("author")
		initials := sc.attrValue("initials")
		date := sc.attrValue("date")
		raw := sc.captureElementXML()
		paraID := docxExtractLastParaID(raw)
		var blocks []WordBlock
		p.withIsolatedNumState(func() {
			blocks = p.parseBlockStream(raw, part)
		})
		comments = append(comments, WordComment{
			ID:       id,
			Author:   author,
			Initials: initials,
			Date:     date,
			ParaID:   paraID,
			Blocks:   blocks,
		})
	}
	if len(comments) == 0 {
		return comments
	}
	extPart := ""
	if rel, ok := p.pkg.firstRelByType(p.mainPart, docxRelTypeCommentsExtended); ok {
		extPart = p.pkg.resolveTarget(p.mainPart, rel.Target)
	}
	if extPart == "" && p.pkg.hasPart("word/commentsExtended.xml") {
		extPart = "word/commentsExtended.xml"
	}
	type commentExMeta struct {
		parentParaID string
		done         bool
	}
	exByPara := make(map[string]commentExMeta)
	if extPart != "" {
		if exData, rerr := p.readXMLPartMCE(extPart); rerr == nil && len(exData) > 0 {
			exSc := p.newXMLScanner(exData)
			for exSc.next() {
				if (exSc.kind == xmlStart || exSc.kind == xmlSelfClose) && exSc.isLocal("commentEx") {
					pid := exSc.attrValue("w15:paraId")
					if pid == "" {
						pid = exSc.attrValue("paraId")
					}
					if pid == "" {
						continue
					}
					ppid := exSc.attrValue("w15:paraIdParent")
					if ppid == "" {
						ppid = exSc.attrValue("paraIdParent")
					}
					doneStr := exSc.attrValue("w15:done")
					if doneStr == "" {
						doneStr = exSc.attrValue("done")
					}
					exByPara[strings.ToUpper(pid)] = commentExMeta{
						parentParaID: ppid,
						done:         doneStr == "1" || strings.EqualFold(doneStr, "true"),
					}
				}
			}
		}
	}
	idsPart := ""
	if rel, ok := p.pkg.firstRelByType(p.mainPart, docxRelTypeCommentsIDs); ok {
		idsPart = p.pkg.resolveTarget(p.mainPart, rel.Target)
	}
	if idsPart == "" && p.pkg.hasPart("word/commentsIds.xml") {
		idsPart = "word/commentsIds.xml"
	}
	durableByPara := make(map[string]string)
	if idsPart != "" {
		if idData, rerr := p.readXMLPartMCE(idsPart); rerr == nil && len(idData) > 0 {
			idSc := p.newXMLScanner(idData)
			for idSc.next() {
				if (idSc.kind == xmlStart || idSc.kind == xmlSelfClose) && idSc.isLocal("commentId") {
					pid := idSc.attrValue("w16cid:paraId")
					if pid == "" {
						pid = idSc.attrValue("paraId")
					}
					did := idSc.attrValue("w16cid:durableId")
					if did == "" {
						did = idSc.attrValue("durableId")
					}
					if pid != "" && did != "" {
						durableByPara[strings.ToUpper(pid)] = strings.ToUpper(did)
					}
				}
			}
		}
	}
	cexPart := ""
	if rel, ok := p.pkg.firstRelByType(p.mainPart, docxRelTypeCommentsExtensible); ok {
		cexPart = p.pkg.resolveTarget(p.mainPart, rel.Target)
	}
	if cexPart == "" && p.pkg.hasPart("word/commentsExtensible.xml") {
		cexPart = "word/commentsExtensible.xml"
	}
	type commentCexMeta struct {
		durableID string
		dateUTC   string
		rawExtXML []byte
	}
	cexByDurable := make(map[string]commentCexMeta)
	var cexList []commentCexMeta
	if cexPart != "" {
		if cexData, rerr := p.pkg.readPart(cexPart); rerr == nil && len(cexData) > 0 {
			cexSc := p.newXMLScanner(cexData)
			var rootNS [][2]string
			for cexSc.next() {
				if (cexSc.kind == xmlStart || cexSc.kind == xmlSelfClose) && cexSc.isLocal("commentsExtensible") {
					for _, a := range cexSc.attrs {
						if bytes.HasPrefix(a.name, []byte("xmlns:")) {
							pfx := string(a.name[6:])
							if pfx != "w16cex" && pfx != "w16" && pfx != "cr" && pfx != "mc" {
								rootNS = append(rootNS, [2]string{pfx, decodeXMLText(a.value)})
							}
						}
					}
					continue
				}
				if (cexSc.kind == xmlStart || cexSc.kind == xmlSelfClose) && cexSc.isLocal("commentExtensible") {
					scopeNS := rootNS
					for _, a := range cexSc.attrs {
						if bytes.HasPrefix(a.name, []byte("xmlns:")) {
							pfx := string(a.name[6:])
							if pfx != "w16cex" && pfx != "w16" && pfx != "cr" && pfx != "mc" {
								if len(scopeNS) == len(rootNS) {
									scopeNS = append([][2]string(nil), rootNS...)
								}
								scopeNS = append(scopeNS, [2]string{pfx, decodeXMLText(a.value)})
							}
						}
					}
					did := cexSc.attrValue("w16cex:durableId")
					if did == "" {
						did = cexSc.attrValue("durableId")
					}
					du := cexSc.attrValue("w16cex:dateUtc")
					if du == "" {
						du = cexSc.attrValue("dateUtc")
					}
					var rawExt []byte
					if cexSc.kind == xmlStart {
						cDepth := 1
						for cDepth > 0 && cexSc.next() {
							switch cexSc.kind {
							case xmlStart, xmlSelfClose:
								if cDepth == 1 && cexSc.isLocal("extLst") {
									rawExt = append(rawExt, docxInjectCommentExtNS(cexSc.captureElementXML(), scopeNS)...)
									if cexSc.kind == xmlStart {
										continue
									}
								}
								if cexSc.kind == xmlStart {
									cDepth++
								}
							case xmlEnd:
								cDepth--
							}
						}
					}
					if did != "" || du != "" || len(rawExt) > 0 {
						m := commentCexMeta{durableID: did, dateUTC: du, rawExtXML: rawExt}
						cexList = append(cexList, m)
						if did != "" {
							cexByDurable[strings.ToUpper(did)] = m
						}
					}
				}
			}
		}
	}
	tasksPart := ""
	if rel, ok := p.pkg.firstRelByType(p.mainPart, docxRelTypeTasks); ok {
		tasksPart = p.pkg.resolveTarget(p.mainPart, rel.Target)
	}
	if tasksPart == "" && p.pkg.hasPart("word/tasks.xml") {
		tasksPart = "word/tasks.xml"
	}
	var tasksByDurable map[string]*WordCommentTask
	if tasksPart != "" {
		if tData, rerr := p.pkg.readPart(tasksPart); rerr == nil && len(tData) > 0 {
			tasksByDurable = docxParseDocumentTasksXML(tData)
		}
	}
	peopleList := p.loadPeople()
	personByAuthor := make(map[string]WordPerson, len(peopleList))
	for _, person := range peopleList {
		if person.Author != "" {
			personByAuthor[person.Author] = person
		}
	}
	for i := range comments {
		upPara := strings.ToUpper(strings.TrimSpace(comments[i].ParaID))
		if upPara != "" {
			if meta, ok := exByPara[upPara]; ok {
				comments[i].ParentParaID = meta.parentParaID
				comments[i].Done = meta.done
			}
			if did, ok := durableByPara[upPara]; ok && did != "" {
				comments[i].DurableID = did
				if cm, ok2 := cexByDurable[did]; ok2 {
					comments[i].DateUTC = cm.dateUTC
					comments[i].RawExtXML = bytes.Clone(cm.rawExtXML)
				}
			}
		}
		if comments[i].DurableID == "" && len(durableByPara) == 0 && len(cexList) == len(comments) && i < len(cexList) {
			comments[i].DurableID = cexList[i].durableID
			comments[i].DateUTC = cexList[i].dateUTC
			comments[i].RawExtXML = bytes.Clone(cexList[i].rawExtXML)
		}
		if pm, ok := personByAuthor[comments[i].Author]; ok {
			comments[i].UserID = pm.UserID
			comments[i].ProviderID = pm.ProviderID
		}
		comments[i].Mentions = docxExtractCommentMentions(comments[i].Blocks, comments[i].RawExtXML)
		if len(comments[i].RawExtXML) > 0 {
			if rx := docxParseCommentExtMetadata(comments[i].RawExtXML); len(rx) > 0 {
				comments[i].Reactions = rx
			}
		}
		if len(tasksByDurable) > 0 && comments[i].DurableID != "" {
			didKey := docxNormalizeDurableIDKey(comments[i].DurableID)
			if tk, ok := tasksByDurable[didKey]; ok && tk != nil {
				cp := *tk
				if len(tk.AssignedTo) > 0 {
					cp.AssignedTo = append([]WordCommentTaskUser(nil), tk.AssignedTo...)
				}
				comments[i].Task = &cp
			}
		}
	}
	return comments
}

// loadPeople 解析word/people.xml中的人员作者与在线状态元数据列表
// 返回: []WordPerson 人员信息切片
func (p *docxParser) loadPeople() []WordPerson {
	if p == nil || p.pkg == nil {
		return nil
	}
	peoplePart := ""
	if rel, ok := p.pkg.firstRelByType(p.mainPart, docxRelTypePeople); ok {
		peoplePart = p.pkg.resolveTarget(p.mainPart, rel.Target)
	}
	if peoplePart == "" && p.pkg.hasPart("word/people.xml") {
		peoplePart = "word/people.xml"
	}
	if peoplePart == "" {
		return nil
	}
	pData, err := p.readXMLPartMCE(peoplePart)
	if err != nil || len(pData) == 0 {
		return nil
	}
	var out []WordPerson
	indexByAuthor := make(map[string]int)
	pSc := p.newXMLScanner(pData)
	curIdx := -1
	for pSc.next() {
		if pSc.kind == xmlEnd && pSc.isLocal("person") {
			curIdx = -1
			continue
		}
		if pSc.kind != xmlStart && pSc.kind != xmlSelfClose {
			continue
		}
		if pSc.isLocal("person") {
			author := pSc.attrValue("w15:author")
			if author == "" {
				author = pSc.attrValue("author")
			}
			if author == "" {
				curIdx = -1
				continue
			}
			if idx, ok := indexByAuthor[author]; ok {
				curIdx = idx
			} else {
				curIdx = len(out)
				indexByAuthor[author] = curIdx
				out = append(out, WordPerson{Author: author})
			}
			if pSc.kind == xmlSelfClose {
				curIdx = -1
			}
		} else if pSc.isLocal("presenceInfo") && curIdx >= 0 {
			uid := pSc.attrValue("w15:userId")
			if uid == "" {
				uid = pSc.attrValue("userId")
			}
			pid := pSc.attrValue("w15:providerId")
			if pid == "" {
				pid = pSc.attrValue("providerId")
			}
			if uid != "" {
				out[curIdx].UserID = uid
			}
			if pid != "" {
				out[curIdx].ProviderID = pid
			}
		}
	}
	return out
}

// resolveAbstractNum 解析支持numStyleLink与styleLink间接引用的最终abstractNum定义
// 入参: aid 抽象列表编号ID
// 返回: *docxAbstractNum 解析后的抽象列表定义
func (p *docxParser) resolveAbstractNum(aid int) *docxAbstractNum {
	visited := make(map[int]bool)
	curID := aid
	for !visited[curID] {
		visited[curID] = true
		an, ok := p.abstractNums[curID]
		if !ok || an == nil {
			return nil
		}
		if an.numStyleLink == "" {
			return an
		}
		st := p.styles[an.numStyleLink]
		if st == nil || !st.pPr.hasNum || st.pPr.numID <= 0 {
			return an
		}
		nd := p.nums[st.pPr.numID]
		if nd == nil {
			return an
		}
		curID = nd.abstractNumID
	}
	return p.abstractNums[aid]
}

// parseNumPicBullet 解析numbering.xml中的<w:numPicBullet>图片项目符号定义
// 入参: sc 指向numPicBullet元素的XML扫描器, part 当前numbering部件路径
// 返回: *WordImage 图片项目符号对象，解析失败返回nil
func (p *docxParser) parseNumPicBullet(sc *xmlScanner, part string) *WordImage {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("imagedata") || sc.isLocal("blip") {
				rid := sc.attrValue("r:id")
				if rid == "" {
					rid = sc.attrValue("r:embed")
				}
				if rid == "" {
					rid = sc.attrValue("id")
				}
				if rid == "" {
					rid = sc.attrValue("embed")
				}
				if rid != "" {
					if target, ok := p.pkg.resolveRel(part, rid); ok {
						if raw, err := p.pkg.readPart(target); err == nil && len(raw) > 0 {
							if sc.kind == xmlStart {
								depth++
							}
							for depth > 0 && sc.next() {
								if sc.kind == xmlStart {
									depth++
								} else if sc.kind == xmlEnd {
									depth--
								}
							}
							return &WordImage{
								Data:   raw,
								Format: baseimg.Detect(raw),
								Width:  9.0,
								Height: 9.0,
								Inline: true,
							}
						}
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return nil
}

// parseRubyElement 解析<w:ruby>拼音注音容器（含rubyPr、rt注音与rubyBase正文）
// 入参: sc 指向ruby元素的XML扫描器, part 所属OPC部件路径, linkURI 外层继承的超链接地址
// 返回: *WordRuby 拼音注音结构指针
func (p *docxParser) parseRubyElement(sc *xmlScanner, part string, linkURI string) *WordRuby {
	rb := &WordRuby{Align: "distributeSpace"}
	if sc.kind != xmlStart {
		return rb
	}
	if p.depthExceeded(p.parseDepth) {
		sc.skipElement()
		return rb
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "rubyPr":
					if sc.kind == xmlStart {
						pDepth := 1
						for pDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								switch string(sc.local) {
								case "rubyAlign":
									if v := strings.TrimSpace(sc.attrValue("val")); v != "" {
										rb.Align = v
									}
								case "hps":
									if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
										rb.FontSize = halfPtToPt(v)
									}
								case "hpsRaise":
									if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
										rb.Raise = halfPtToPt(v)
									}
								case "hpsBaseText":
									if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
										rb.BaseSize = halfPtToPt(v)
									}
								}
								if sc.kind == xmlStart {
									pDepth++
								}
							case xmlEnd:
								pDepth--
							}
						}
						continue
					}
				case "rt":
					if sc.kind == xmlStart {
						rb.rtRaw = p.parseRubyRuns(sc, part, linkURI)
						continue
					}
				case "rubyBase":
					if sc.kind == xmlStart {
						rb.baseRaw = p.parseRubyRuns(sc, part, linkURI)
						continue
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return rb
}

// parseRubyRuns 解析<w:rt>或<w:rubyBase>内部的<w:r>文本片段列表
// 入参: sc 指向rt或rubyBase元素的XML扫描器, part 所属OPC部件路径, linkURI 外层继承的超链接地址
// 返回: []docxRawChild 原始内联原子切片
func (p *docxParser) parseRubyRuns(sc *xmlScanner, part, linkURI string) []docxRawChild {
	if p.depthExceeded(p.parseDepth) {
		sc.skipElement()
		return nil
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	var out []docxRawChild
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.kind == xmlStart && sc.isLocal("r") {
				p.parseSingleRun(sc, part, linkURI, &out)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return out
}

// parsePictElement 解析<w:pict>VML图形、图片、印章、旋转水印与内嵌VML文本框并保留原始XML
// 入参: sc 指向pict元素的XML扫描器, part 所属OPC部件路径
// 返回: *WordVML VML图形对象，空元素返回nil
func (p *docxParser) parsePictElement(sc *xmlScanner, part string) *WordVML {
	if sc.kind != xmlStart {
		return nil
	}
	raw := sc.captureElementXML()
	if len(raw) == 0 {
		return nil
	}
	vmlSc := p.newXMLScanner(raw)
	for vmlSc.next() {
		if vmlSc.kind == xmlStart && vmlSc.isLocal("pict") {
			break
		}
	}
	shapes := parseVMLSubtreeWithTypes(vmlSc, "pict", p.vmlTypesForPart(part))
	if len(shapes) == 0 {
		return &WordVML{
			PartPath: part,
			RawXML:   raw,
			Inline:   true,
			Width:    72,
			Height:   48,
			pkg:      p.pkg,
		}
	}
	v := p.buildWordVML(shapes, part, false, "")
	v.RawXML = raw
	docxPopulateVMLStyleFlags(v, raw)
	sigSc := p.newXMLScanner(raw)
	for sigSc.next() {
		if (sigSc.kind == xmlStart || sigSc.kind == xmlSelfClose) && strings.EqualFold(string(sigSc.local), "signatureline") {
			v.SignatureLine = docxParseSignatureLineAttrs(sigSc)
			break
		}
	}
	return v
}

// parseAltChunkElement 解析<w:altChunk r:id="..."/>关联部件并自动展开内嵌子DOCX/HTML/纯文本块
// 入参: sc 指向altChunk节点的XML扫描器, part 当前所属OPC部件路径
// 返回: *WordAltChunk 解析后的altChunk对象指针
func (p *docxParser) parseAltChunkElement(sc *xmlScanner, part string) *WordAltChunk {
	if sc == nil {
		return nil
	}
	rid := sc.attrValue("r:id")
	if rid == "" {
		rid = sc.attrValue("id")
	}
	if rid == "" {
		return nil
	}
	ac := &WordAltChunk{RelID: rid}
	if p.pkg != nil {
		if target, ok := p.pkg.resolveRel(part, rid); ok && target != "" {
			ac.PartPath = target
			ac.ContentType = p.pkg.contentType(target)
			if data, err := p.pkg.readPart(target); err == nil && len(data) > 0 {
				ac.Data = bytes.Clone(data)
				subBudget := resolveOPCPartSubLimit(p.pkg, docxMaxAltChunkBytes)
				var useBudget *int64
				if subBudget > 0 {
					if p.altChunkBudget == nil {
						b := subBudget
						p.altChunkBudget = &b
					}
					useBudget = p.altChunkBudget
				}
				maxAltDepth := resolveOPCDepthLimit(p.pkg, docxMaxAltChunkDepth)
				maxParseDepth := resolveOPCDepthLimit(p.pkg, docxMaxParseDepth)
				ac.Blocks = docxExpandAltChunkDataWithOptions(data, ac.ContentType, target, p.altChunkDepth, p.parseDepth, useBudget, maxAltDepth, maxParseDepth, p.pkg)
			}
		}
	}
	return ac
}

// parseObjectElement 解析<w:object>OLE嵌入对象并提取内部VML预览图或生成OLE占位对象
// 入参: sc 指向object元素的XML扫描器, part 所属OPC部件路径
// 返回: *WordVML OLE或VML预览对象，无有效内容返回nil
func (p *docxParser) parseObjectElement(sc *xmlScanner, part string) *WordVML {
	if sc.kind != xmlStart {
		return nil
	}
	raw := sc.captureElementXML()
	if len(raw) == 0 {
		return nil
	}
	progID := ""
	metaSc := p.newXMLScanner(raw)
	for metaSc.next() {
		if (metaSc.kind == xmlStart || metaSc.kind == xmlSelfClose) && metaSc.isLocal("OLEObject") {
			if pid := metaSc.attrValue("ProgID"); pid != "" {
				progID = pid
			}
		}
	}
	vmlSc := p.newXMLScanner(raw)
	for vmlSc.next() {
		if vmlSc.kind == xmlStart && vmlSc.isLocal("object") {
			break
		}
	}
	shapes := parseVMLSubtreeWithTypes(vmlSc, "object", p.vmlTypesForPart(part))
	if len(shapes) > 0 {
		v := p.buildWordVML(shapes, part, true, progID)
		v.RawXML = raw
		docxPopulateVMLStyleFlags(v, raw)
		return v
	}
	if progID != "" {
		return &WordVML{
			PartPath:  part,
			RawXML:    raw,
			Inline:    true,
			Width:     96,
			Height:    32,
			IsOLE:     true,
			OLEProgID: progID,
			pkg:       p.pkg,
		}
	}
	return nil
}

// parseControlElement 解析<w:control>ActiveX控件节点并捕获关联OPC部件与二进制依赖供无损透传
// 入参: sc 指向control元素的XML扫描器, part 所属OPC部件路径
// 返回: *WordControl ActiveX控件对象指针
func (p *docxParser) parseControlElement(sc *xmlScanner, part string) *WordControl {
	name := sc.attrValue("name")
	shapeID := sc.attrValue("shapeid")
	rid := sc.attrValue("id")
	raw := sc.captureElementXML()
	ctrl := &WordControl{
		Name:    name,
		ShapeID: shapeID,
		RelID:   rid,
		RawXML:  raw,
		RelType: docxRelTypeControl,
	}
	if p.pkg != nil && rid != "" {
		if target, ok := p.pkg.resolveRel(part, rid); ok && target != "" {
			ctrl.PartPath = target
			ctrl.ContentType = p.pkg.contentType(target)
			if data, err := p.pkg.readPart(target); err == nil {
				ctrl.Data = bytes.Clone(data)
			}
			if rels, rerr := p.pkg.partRelsList(target); rerr == nil && len(rels) > 0 {
				ctrl.Rels = make([]OPCRelationship, 0, len(rels))
				for _, rel := range rels {
					ctrl.Rels = append(ctrl.Rels, OPCRelationship{
						ID:         rel.ID,
						Type:       rel.Type,
						Target:     rel.Target,
						TargetMode: rel.TargetMode,
					})
					if !strings.EqualFold(rel.TargetMode, "External") {
						if subTarget := p.pkg.resolveTarget(target, rel.Target); subTarget != "" {
							if subData, serr := p.pkg.readPart(subTarget); serr == nil {
								if ctrl.BinPath == "" {
									ctrl.BinPath = subTarget
									ctrl.BinData = bytes.Clone(subData)
								}
								ctrl.ExtraParts = append(ctrl.ExtraParts, OPCPart{
									Path:        subTarget,
									ContentType: p.pkg.contentType(subTarget),
									Data:        bytes.Clone(subData),
								})
							}
						}
					}
				}
			}
		}
	}
	return ctrl
}

// buildWordVML 将解析得到的VML形状列表组装为WordVML并预解析内部<w:txbxContent>文本块与顺序快照
// 入参: shapes VML形状切片, part 所属OPC部件路径, isOLE 是否为OLE嵌入对象, progID OLE程序标识
// 返回: *WordVML 组装完成的VML对象
func (p *docxParser) buildWordVML(shapes []vmlShape, part string, isOLE bool, progID string) *WordVML {
	v := &WordVML{
		PartPath:    part,
		Inline:      true,
		IsOLE:       isOLE,
		OLEProgID:   progID,
		shapes:      shapes,
		pkg:         p.pkg,
		textBoxes:   make(map[string][]WordBlock),
		textBoxOrig: make(map[string]string),
	}
	var collectBoxes func(list []vmlShape)
	collectBoxes = func(list []vmlShape) {
		for _, sh := range list {
			if sh.TextBox != nil && len(sh.TextBox.RawXML) > 0 {
				key := string(sh.TextBox.RawXML)
				v.textBoxOrder = append(v.textBoxOrder, key)
				if _, exists := v.textBoxes[key]; !exists {
					blks := p.parseBlockStream(sh.TextBox.RawXML, part)
					v.textBoxes[key] = blks
					v.textBoxOrig[key] = docxBlocksPlainText(blks)
				}
			}
			if len(sh.Children) > 0 {
				collectBoxes(sh.Children)
			}
		}
	}
	collectBoxes(shapes)
	maxW, maxH := 0.0, 0.0
	for _, sh := range shapes {
		if sh.Style.Position == "absolute" || sh.Style.HorizAlign != "" || sh.Style.VertAlign != "" || sh.Wrap != nil || (sh.Style.HasZIndex && sh.Style.ZIndex < 0) {
			v.Inline = false
		}
		if sh.Style.HasZIndex && sh.Style.ZIndex < 0 {
			v.BehindDoc = true
		}
		_, _, w, h := resolveVMLTopLevelBounds(sh, docxDefaultPageWidth, docxDefaultPageHeight)
		if w > maxW {
			maxW = w
		}
		if h > maxH {
			maxH = h
		}
	}
	if maxW <= 0 {
		maxW = 72
	}
	if maxH <= 0 {
		maxH = 48
	}
	v.Width = maxW
	v.Height = maxH
	return v
}

// parseDrawingItems 完整解析<w:drawing>内的图片、形状、连接线、组合、画布、图表与SmartArt
// 入参: sc 指向drawing元素的XML扫描器, part 所属OPC部件路径
// 返回: []docxDrawingItem 解析产出的图形条目切片
func (p *docxParser) parseDrawingItems(sc *xmlScanner, part string) []docxDrawingItem {
	var items []docxDrawingItem
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.kind == xmlStart {
				if sc.isLocal("inline") {
					items = append(items, p.parseDrawingContainer(sc, part, true)...)
					continue
				}
				if sc.isLocal("anchor") {
					items = append(items, p.parseDrawingContainer(sc, part, false)...)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return items
}

// parseDrawingContainer 解析wp:inline或wp:anchor的定位、环绕参数并按graphicData分派各类图形对象
// 入参: sc 指向inline或anchor元素的XML扫描器, part 所属OPC部件路径, inline 是否为行内对象
// 返回: []docxDrawingItem 解析产出的图形条目切片
func (p *docxParser) parseDrawingContainer(sc *xmlScanner, part string, inline bool) []docxDrawingItem {
	anc := &WordAnchor{
		BehindDoc:    parseXMLBoolAttr(sc.attrValue("behindDoc")),
		SimplePos:    parseXMLBoolAttr(sc.attrValue("simplePos")),
		LayoutInCell: true,
		AllowOverlap: true,
		DistLeft:     docxDefaultFloatDistLR,
		DistRight:    docxDefaultFloatDistLR,
		DistTop:      docxDefaultFloatDistTB,
		DistBottom:   docxDefaultFloatDistTB,
	}
	if v, ok := parseIntBytes(attrOrEmpty(sc, "relativeHeight")); ok {
		anc.RelativeHeight = int(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "distT")); ok {
		anc.DistTop = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "distB")); ok {
		anc.DistBottom = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "distL")); ok {
		anc.DistLeft = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "distR")); ok {
		anc.DistRight = emuToPt(v)
	}
	if v, ok := sc.attrString("layoutInCell"); ok {
		anc.LayoutInCell = parseXMLBoolAttr(v)
	}
	if v, ok := sc.attrString("allowOverlap"); ok {
		anc.AllowOverlap = parseXMLBoolAttr(v)
	}
	if v, ok := sc.attrString("locked"); ok {
		anc.Locked = parseXMLBoolAttr(v)
	}
	var w, h float64
	wrap := "none"
	alt := ""
	docPrName := ""
	var items []docxDrawingItem
	inPosH, inPosV := false, false
	inSizeH, inSizeV := false, false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "simplePos":
				if anc.SimplePos {
					if x, ok := parseFloatBytes(attrOrEmpty(sc, "x")); ok {
						anc.PosX = emuToPt(x)
						anc.HasPosX = true
					}
					if y, ok := parseFloatBytes(attrOrEmpty(sc, "y")); ok {
						anc.PosY = emuToPt(y)
						anc.HasPosY = true
					}
				}
			case "extent":
				if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok && cx > 0 {
					w = emuToPt(cx)
				}
				if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok && cy > 0 {
					h = emuToPt(cy)
				}
			case "effectExtent":
				if l, ok := parseFloatBytes(attrOrEmpty(sc, "l")); ok && l > 0 {
					anc.EffectExtent[0] = emuToPt(l)
				}
				if t, ok := parseFloatBytes(attrOrEmpty(sc, "t")); ok && t > 0 {
					anc.EffectExtent[1] = emuToPt(t)
				}
				if r, ok := parseFloatBytes(attrOrEmpty(sc, "r")); ok && r > 0 {
					anc.EffectExtent[2] = emuToPt(r)
				}
				if b, ok := parseFloatBytes(attrOrEmpty(sc, "b")); ok && b > 0 {
					anc.EffectExtent[3] = emuToPt(b)
				}
			case "docPr":
				if n := sc.attrValue("name"); n != "" {
					docPrName = n
				}
				if d := sc.attrValue("descr"); d != "" {
					alt = d
				} else if t := sc.attrValue("title"); t != "" {
					alt = t
				} else if docPrName != "" && alt == "" {
					alt = docPrName
				}
				if hv, ok := sc.attrString("hidden"); ok {
					anc.Hidden = parseXMLBoolAttr(hv)
				}
				if sc.kind == xmlStart {
					dpDepth := 1
					for dpDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if sc.isLocal("hlinkClick") {
								if rid := sc.attrValue("id"); rid != "" && p.pkg != nil {
									if uri, ok := p.pkg.resolveRel(part, rid); ok && uri != "" {
										anc.LinkURI = uri
									}
								}
							}
							if sc.kind == xmlStart {
								dpDepth++
							}
						case xmlEnd:
							dpDepth--
						}
					}
					continue
				}
			case "positionH":
				anc.RelFromH = sc.attrValue("relativeFrom")
				if sc.kind == xmlStart {
					inPosH = true
				}
			case "positionV":
				anc.RelFromV = sc.attrValue("relativeFrom")
				if sc.kind == xmlStart {
					inPosV = true
				}
			case "sizeRelH":
				anc.SizeRelFromH = sc.attrValue("relativeFrom")
				if sc.kind == xmlStart {
					inSizeH = true
				}
			case "sizeRelV":
				anc.SizeRelFromV = sc.attrValue("relativeFrom")
				if sc.kind == xmlStart {
					inSizeV = true
				}
			case "posOffset":
				if sc.kind == xmlStart {
					raw := strings.TrimSpace(sc.readElementText())
					if v, err := strconv.ParseFloat(raw, 64); err == nil {
						if inPosH {
							anc.PosX = emuToPt(v)
							anc.HasPosX = true
						} else if inPosV {
							anc.PosY = emuToPt(v)
							anc.HasPosY = true
						}
					}
					continue
				}
			case "align":
				if sc.kind == xmlStart {
					raw := strings.TrimSpace(sc.readElementText())
					if inPosH {
						anc.HorizontalAlign = raw
					} else if inPosV {
						anc.VerticalAlign = raw
					}
					continue
				}
			case "pctPosHOffset":
				if sc.kind == xmlStart {
					raw := strings.TrimSpace(sc.readElementText())
					if v, err := strconv.ParseFloat(raw, 64); err == nil {
						anc.PctPosH = v / 100000.0
						anc.HasPctPosH = true
					}
					continue
				}
			case "pctPosVOffset":
				if sc.kind == xmlStart {
					raw := strings.TrimSpace(sc.readElementText())
					if v, err := strconv.ParseFloat(raw, 64); err == nil {
						anc.PctPosV = v / 100000.0
						anc.HasPctPosV = true
					}
					continue
				}
			case "pctWidth":
				if sc.kind == xmlStart && inSizeH {
					raw := strings.TrimSpace(sc.readElementText())
					if v, err := strconv.ParseFloat(raw, 64); err == nil && v > 0 {
						anc.PctWidth = v / 100000.0
					}
					continue
				}
			case "pctHeight":
				if sc.kind == xmlStart && inSizeV {
					raw := strings.TrimSpace(sc.readElementText())
					if v, err := strconv.ParseFloat(raw, 64); err == nil && v > 0 {
						anc.PctHeight = v / 100000.0
					}
					continue
				}
			case "wrapNone":
				wrap = "none"
			case "wrapSquare":
				wrap = "square"
				if wt := sc.attrValue("wrapText"); wt != "" {
					anc.WrapText = wt
				}
				p.parseWrapDistAttrs(sc, anc)
			case "wrapTight":
				wrap = "tight"
				if wt := sc.attrValue("wrapText"); wt != "" {
					anc.WrapText = wt
				}
				p.parseWrapDistAttrs(sc, anc)
				if sc.kind == xmlStart {
					anc.WrapPolygon = p.parseWrapPolygon(sc)
					continue
				}
			case "wrapThrough":
				wrap = "through"
				if wt := sc.attrValue("wrapText"); wt != "" {
					anc.WrapText = wt
				}
				p.parseWrapDistAttrs(sc, anc)
				if sc.kind == xmlStart {
					anc.WrapPolygon = p.parseWrapPolygon(sc)
					continue
				}
			case "wrapTopAndBottom":
				wrap = "topAndBottom"
				p.parseWrapDistAttrs(sc, anc)
			case "graphicData":
				if sc.kind == xmlStart {
					items = append(items, p.parseGraphicData(sc, part, w, h, inline, wrap, alt, anc)...)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			switch string(sc.local) {
			case "positionH":
				inPosH = false
			case "positionV":
				inPosV = false
			case "sizeRelH":
				inSizeH = false
			case "sizeRelV":
				inSizeV = false
			}
			depth--
		}
	}
	for i := range items {
		var effAnc *WordAnchor
		if !inline {
			effAnc = anc
		} else if anc.Hidden || anc.LinkURI != "" {
			effAnc = &WordAnchor{Hidden: anc.Hidden, LinkURI: anc.LinkURI}
		}
		if items[i].image != nil {
			if items[i].image.Width <= 0 {
				items[i].image.Width = w
			}
			if items[i].image.Height <= 0 {
				items[i].image.Height = h
			}
			items[i].image.Inline = inline
			items[i].image.X = anc.PosX
			items[i].image.Y = anc.PosY
			items[i].image.Wrap = wrap
			items[i].image.BehindDoc = anc.BehindDoc
			items[i].image.Alt = alt
			if docPrName != "" && items[i].image.Name == "" {
				items[i].image.Name = docPrName
			}
			if effAnc != nil {
				cp := *effAnc
				items[i].image.Anchor = &cp
			}
		}
		if items[i].shape != nil {
			if items[i].shape.Width <= 0 {
				items[i].shape.Width = w
			}
			if items[i].shape.Height <= 0 {
				items[i].shape.Height = h
			}
			items[i].shape.Inline = inline
			items[i].shape.X = anc.PosX
			items[i].shape.Y = anc.PosY
			items[i].shape.Wrap = wrap
			items[i].shape.BehindDoc = anc.BehindDoc
			if docPrName != "" && items[i].shape.Name == "" {
				items[i].shape.Name = docPrName
			}
			if alt != "" && items[i].shape.Alt == "" {
				items[i].shape.Alt = alt
			}
			if effAnc != nil {
				cp := *effAnc
				items[i].shape.Anchor = &cp
			}
		}
		if items[i].chart != nil {
			items[i].chart.Width = w
			items[i].chart.Height = h
			items[i].chart.Inline = inline
			items[i].chart.X = anc.PosX
			items[i].chart.Y = anc.PosY
			items[i].chart.Wrap = wrap
			items[i].chart.BehindDoc = anc.BehindDoc
			items[i].chart.Alt = alt
			if effAnc != nil {
				cp := *effAnc
				items[i].chart.Anchor = &cp
			}
		}
		if items[i].smartArt != nil {
			items[i].smartArt.Width = w
			items[i].smartArt.Height = h
			items[i].smartArt.Inline = inline
			items[i].smartArt.X = anc.PosX
			items[i].smartArt.Y = anc.PosY
			items[i].smartArt.Wrap = wrap
			items[i].smartArt.BehindDoc = anc.BehindDoc
			items[i].smartArt.Alt = alt
			if effAnc != nil {
				cp := *effAnc
				items[i].smartArt.Anchor = &cp
			}
		}
	}
	return items
}

// parseWrapDistAttrs 从wrapSquare/wrapTight/wrapThrough/wrapTopAndBottom解析环绕外边距属性
// 入参: sc 指向环绕元素的XML扫描器, anc 目标锚点定位配置指针
func (p *docxParser) parseWrapDistAttrs(sc *xmlScanner, anc *WordAnchor) {
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "distT")); ok {
		anc.DistTop = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "distB")); ok {
		anc.DistBottom = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "distL")); ok {
		anc.DistLeft = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "distR")); ok {
		anc.DistRight = emuToPt(v)
	}
}

// parseWrapPolygon 解析<wp:wrapTight>或<wp:wrapThrough>内部的<wp:wrapPolygon>绕排多边形顶点
// 入参: sc 指向环绕容器元素的XML扫描器
// 返回: []gfxgo.Point 绕排多边形顶点切片
func (p *docxParser) parseWrapPolygon(sc *xmlScanner) []gfxgo.Point {
	var pts []gfxgo.Point
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("start") || sc.isLocal("lineTo") {
				x, okX := parseFloatBytes(attrOrEmpty(sc, "x"))
				y, okY := parseFloatBytes(attrOrEmpty(sc, "y"))
				if okX && okY {
					pts = append(pts, gfxgo.Pt(x, y))
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return pts
}

// parseGraphicData 按<a:graphicData>子元素分派解析pic、wsp、cxnSp、wgp、wpc、chart与SmartArt
// 入参: sc 指向graphicData元素的XML扫描器, part 所属OPC部件路径, w 容器宽度，单位pt, h 容器高度，单位pt, inline 是否为行内对象, wrap 环绕模式, alt 替代文本, anc 锚点定位配置
// 返回: []docxDrawingItem 解析产出的图形条目切片
func (p *docxParser) parseGraphicData(sc *xmlScanner, part string, w, h float64, inline bool, wrap, alt string, anc *WordAnchor) []docxDrawingItem {
	var items []docxDrawingItem
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "pic":
					if sc.kind == xmlStart {
						if im := p.parseDMLPic(sc, part, w, h); im != nil {
							items = append(items, docxDrawingItem{image: im})
						}
						continue
					}
				case "wsp":
					if sc.kind == xmlStart {
						if sh := p.parseWSPShape(sc, part, w, h, false); sh != nil {
							items = append(items, docxDrawingItem{shape: sh})
						}
						continue
					}
				case "cxnSp":
					if sc.kind == xmlStart {
						if sh := p.parseWSPShape(sc, part, w, h, true); sh != nil {
							items = append(items, docxDrawingItem{shape: sh})
						}
						continue
					}
				case "wgp":
					if sc.kind == xmlStart {
						if grp := p.parseWPGGroup(sc, part, w, h); grp != nil {
							items = append(items, docxDrawingItem{shape: grp})
						}
						continue
					}
				case "wpc":
					if sc.kind == xmlStart {
						if cnv := p.parseWPCCanvas(sc, part, w, h); cnv != nil {
							items = append(items, docxDrawingItem{shape: cnv})
						}
						continue
					}
				case "chart":
					rid := sc.attrValue("r:id")
					if rid == "" {
						rid = sc.attrValue("id")
					}
					if rid != "" {
						if target, ok := p.pkg.resolveRel(part, rid); ok && target != "" {
							wc := &WordChart{
								PartPath:  target,
								Width:     w,
								Height:    h,
								Inline:    inline,
								Wrap:      wrap,
								BehindDoc: anc.BehindDoc,
								Alt:       alt,
								pkg:       p.pkg,
								theme:     p.theme,
							}
							if raw, err := p.pkg.readPart(target); err == nil && len(raw) > 0 {
								if pc, perr := parsePublicChartXMLWithTheme(raw, p.theme); perr == nil {
									p.loadChartStyleExtras(target, pc)
									wc.Chart = pc
								}
							}
							items = append(items, docxDrawingItem{chart: wc})
						}
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "relIds":
					rids := dmlDiagramRelIDs{
						DataRID:       sc.attrValue("dm"),
						LayoutRID:     sc.attrValue("lo"),
						QuickStyleRID: sc.attrValue("qs"),
						ColorRID:      sc.attrValue("cs"),
					}
					if rids.DataRID != "" || rids.LayoutRID != "" {
						items = append(items, docxDrawingItem{
							smartArt: &WordSmartArt{
								Width:         w,
								Height:        h,
								Inline:        inline,
								Wrap:          wrap,
								BehindDoc:     anc.BehindDoc,
								Alt:           alt,
								Parts:         extractSmartArtParts(p.pkg, part, rids),
								sourcePart:    part,
								dataRID:       rids.DataRID,
								layoutRID:     rids.LayoutRID,
								quickStyleRID: rids.QuickStyleRID,
								colorRID:      rids.ColorRID,
								pkg:           p.pkg,
								theme:         p.theme,
							},
						})
					}
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return items
}

// parseDMLPic 解析<pic:pic>完整图片对象（含svgBlip、像素特效、裁剪、旋转翻转、预设形状与边框）
// 入参: sc 指向pic元素的XML扫描器, part 所属OPC部件路径, w 外部声明宽度，单位pt, h 外部声明高度，单位pt
// 返回: *WordImage 解析后的图像对象，无有效数据时返回nil
func (p *docxParser) parseDMLPic(sc *xmlScanner, part string, w, h float64) *WordImage {
	var fill dmlFill
	var spPr dmlShapeProps
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.kind == xmlStart {
				switch string(sc.local) {
				case "blipFill":
					fill = scanDMLFill(sc)
					continue
				case "spPr":
					spPr = scanDMLShapeProps(sc)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	var rawData []byte
	var format string
	if fill.BlipRID != "" {
		if target, ok := p.pkg.resolveRel(part, fill.BlipRID); ok {
			if raw, err := p.pkg.readPart(target); err == nil && len(raw) > 0 {
				rawData = raw
				format = baseimg.Detect(raw)
			}
		}
	}
	var svgData []byte
	if fill.BlipSVGRID != "" {
		if target, ok := p.pkg.resolveRel(part, fill.BlipSVGRID); ok {
			if raw, err := p.pkg.readPart(target); err == nil && len(raw) > 0 {
				svgData = raw
			}
		}
	}
	if len(rawData) == 0 && len(svgData) == 0 {
		return nil
	}
	if len(rawData) == 0 && len(svgData) > 0 {
		rawData = svgData
		format = "svg"
	}
	if w <= 0 {
		w = spPr.Transform.W
	}
	if h <= 0 {
		h = spPr.Transform.H
	}
	bounds := gfxgo.RectXYWH(0, 0, w, h)
	return &WordImage{
		Data:           rawData,
		SVGData:        svgData,
		Format:         format,
		Width:          w,
		Height:         h,
		X:              spPr.Transform.X,
		Y:              spPr.Transform.Y,
		Rotation:       spPr.Transform.Rot,
		FlipH:          spPr.Transform.FlipH,
		FlipV:          spPr.Transform.FlipV,
		PresetGeometry: spPr.PresetGeometry,
		AdjustValues:   spPr.AdjustValues,
		Stroke:         dmlStrokeToSceneStroke(spPr.Stroke, bounds, p.theme, nil, nil),
		ImageEffects:   dmlBlipEffectsToSceneImageEffects(fill, p.theme, nil, nil),
		Effects:        dmlEffectsToSceneEffects(spPr.Effects, p.theme, nil, nil),
		Crop:           dmlSrcRectToCrop(fill.SrcRect),
	}
}

// parseWSPShape 解析<wps:wsp>与<wps:cxnSp>完整形状（含spPr、style、bodyPr与txbxContent全块流）
// 入参: sc 指向wsp或cxnSp元素的XML扫描器, part 所属OPC部件路径, w 外部声明宽度，单位pt, h 外部声明高度，单位pt, isCxn 是否为连接线形状
// 返回: *WordShape 解析后的矢量形状对象
func (p *docxParser) parseWSPShape(sc *xmlScanner, part string, w, h float64, isCxn bool) *WordShape {
	if p.depthExceeded(p.parseDepth) {
		sc.skipElement()
		return nil
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	var spPr dmlShapeProps
	var styleRef docxDMLStyleRef
	bodyPr := docxDMLBodyPr{
		inset:     [4]float64{docxDefaultBodyInsetTB, docxDefaultBodyInsetLR, docxDefaultBodyInsetTB, docxDefaultBodyInsetLR},
		fontScale: 1.0,
	}
	var blocks []WordBlock
	txbxID := 0
	txbxSeq := 0
	isLinkedTxbx := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "cNvCnPr":
					isCxn = true
					if sc.kind == xmlStart {
						sc.skipElement()
						continue
					}
				case "spPr":
					if sc.kind == xmlStart {
						spPr = scanDMLShapeProps(sc)
						continue
					}
				case "style":
					if sc.kind == xmlStart {
						styleRef = docxParseDMLStyle(sc)
						continue
					}
				case "bodyPr":
					bodyPr = docxParseDMLBodyPr(sc)
					continue
				case "txbx":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && v > 0 {
						txbxID = int(v)
					}
					if sc.kind == xmlStart {
						blocks = append(blocks, p.parseTxbxElement(sc, part)...)
						continue
					}
				case "linkedTxbx":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && v > 0 {
						txbxID = int(v)
					}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "seq")); ok && v >= 0 {
						txbxSeq = int(v)
					}
					isLinkedTxbx = true
					if sc.kind == xmlStart {
						sc.skipElement()
						continue
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	docxApplyDMLStyleRef(&spPr, styleRef, p.theme)
	if w <= 0 {
		w = spPr.Transform.W
	}
	if h <= 0 {
		h = spPr.Transform.H
	}
	if spPr.Transform.W <= 0 {
		spPr.Transform.W = w
	}
	if spPr.Transform.H <= 0 {
		spPr.Transform.H = h
	}
	preset := spPr.PresetGeometry
	if preset == "" && spPr.CustomGeometry == nil {
		if isCxn {
			preset = "line"
		} else {
			preset = "rect"
		}
		spPr.PresetGeometry = preset
	}
	var customPath *gfxgo.Path
	var customTextRect *gfxgo.Rect
	if spPr.CustomGeometry != nil {
		if cp := buildCustomGeometry(*spPr.CustomGeometry, w, h); !cp.Empty() {
			customPath = &cp
		}
		if tr, ok := spPr.CustomGeometry.textRect(w, h); ok && !tr.Empty() {
			customTextRect = &tr
		}
	}
	bounds := gfxgo.RectXYWH(0, 0, w, h)
	var fontClr *gfxgo.Color
	if styleRef.hasFont && styleRef.fontColor.Kind != dmlColorNone {
		if c, ok := p.theme.resolveColor(styleRef.fontColor, nil, nil); ok {
			fontClr = &c
		}
	}
	if fontClr != nil {
		for bi := range blocks {
			if blocks[bi].Paragraph != nil {
				for ri := range blocks[bi].Paragraph.Runs {
					if blocks[bi].Paragraph.Runs[ri].Color == gfxgo.Black && !blocks[bi].Paragraph.Runs[ri].hasExplicitColor {
						blocks[bi].Paragraph.Runs[ri].Color = *fontClr
					}
				}
			}
		}
	}
	var fillPtr *ScenePaint
	if fp := dmlFillToScenePaint(spPr.Fill, bounds, p.theme, nil, nil); fp.Kind != ScenePaintNone {
		fillPtr = &fp
	}
	spCopy := spPr
	sh := &WordShape{
		PresetGeometry:           preset,
		Width:                    w,
		Height:                   h,
		X:                        spPr.Transform.X,
		Y:                        spPr.Transform.Y,
		Rotation:                 spPr.Transform.Rot,
		FlipH:                    spPr.Transform.FlipH,
		FlipV:                    spPr.Transform.FlipV,
		Fill:                     fillPtr,
		Stroke:                   dmlStrokeToSceneStroke(spPr.Stroke, bounds, p.theme, nil, nil),
		Blocks:                   blocks,
		AdjustValues:             spPr.AdjustValues,
		CustomPath:               customPath,
		CustomTextRect:           customTextRect,
		Scene3D:                  dmlScene3DToPublic(spPr.Scene3D),
		Shape3D:                  dmlShape3DToPublic(spPr.Shape3D, p.theme, nil),
		TextWarp:                 bodyPr.textWarp,
		TextWarpAdjusts:          bodyPr.textWarpAdjusts,
		TextBoxID:                txbxID,
		TextBoxSequence:          txbxSeq,
		IsLinkedTextBox:          isLinkedTxbx,
		Effects:                  dmlEffectsToSceneEffects(spPr.Effects, p.theme, nil, nil),
		TextPadding:              bodyPr.inset,
		HasTextPadding:           bodyPr.hasInset,
		TextVerticalAlign:        bodyPr.anchor,
		TextDirection:            bodyPr.vert,
		TextWrap:                 bodyPr.wrap,
		TextAutoFit:              bodyPr.autoFit,
		TextFontScale:            bodyPr.fontScale,
		TextLineSpacingReduction: bodyPr.lnSpcReduction,
		IsConnector:              isCxn,
		rawProps:                 &spCopy,
		pkg:                      p.pkg,
		theme:                    p.theme,
		part:                     part,
	}
	if spPr.Fill.Kind == dmlFillBlip {
		svgRID := spPr.Fill.BlipSVGRID
		if svgRID == "" {
			svgRID = spPr.BlipSVGRID
		}
		if svgRID != "" {
			if target, ok := p.pkg.resolveRel(part, svgRID); ok {
				if raw, err := p.pkg.readPart(target); err == nil && len(raw) > 0 {
					sh.ImageData = raw
					sh.ImageFormat = "svg"
				}
			}
		}
		if len(sh.ImageData) == 0 && spPr.Fill.BlipRID != "" {
			if target, ok := p.pkg.resolveRel(part, spPr.Fill.BlipRID); ok {
				if raw, err := p.pkg.readPart(target); err == nil && len(raw) > 0 {
					sh.ImageData = raw
					sh.ImageFormat = baseimg.Detect(raw)
				}
			}
		}
		sh.Crop = dmlSrcRectToCrop(spPr.Fill.SrcRect)
		sh.ImageEffects = dmlBlipEffectsToSceneImageEffects(spPr.Fill, p.theme, nil, nil)
	}
	return sh
}

// parseTxbxElement 解析<wps:txbx>内的<w:txbxContent>完整块流（支持段落、表格、SDT与AlternateContent）
// 入参: sc 指向txbx元素的XML扫描器, part 所属OPC部件路径
// 返回: []WordBlock 文本框内块级内容切片
func (p *docxParser) parseTxbxElement(sc *xmlScanner, part string) []WordBlock {
	var blocks []WordBlock
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("txbxContent") && sc.kind == xmlStart {
				p.withIsolatedNumState(func() {
					blocks = append(blocks, p.parseContainerBlocks(sc, part, nil)...)
				})
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return blocks
}

// parseWPGGroup 解析<wpg:wgp>组合形状及其子坐标系映射下的递归子形状与图片
// 入参: sc 指向wgp元素的XML扫描器, part 所属OPC部件路径, w 外部声明宽度，单位pt, h 外部声明高度，单位pt
// 返回: *WordShape 解析后的组合形状对象
func (p *docxParser) parseWPGGroup(sc *xmlScanner, part string, w, h float64) *WordShape {
	if p.depthExceeded(p.parseDepth) {
		sc.skipElement()
		return nil
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	grp := &WordShape{
		PresetGeometry: "rect",
		Width:          w,
		Height:         h,
		IsGroup:        true,
		pkg:            p.pkg,
		theme:          p.theme,
		part:           part,
	}
	var grpSpPr dmlShapeProps
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.kind == xmlStart {
				switch string(sc.local) {
				case "grpSpPr":
					grpSpPr = scanDMLShapeProps(sc)
					continue
				case "wsp":
					if ch := p.parseWSPShape(sc, part, 0, 0, false); ch != nil {
						grp.Children = append(grp.Children, ch)
					}
					continue
				case "cxnSp":
					if ch := p.parseWSPShape(sc, part, 0, 0, true); ch != nil {
						grp.Children = append(grp.Children, ch)
					}
					continue
				case "wgp":
					if ch := p.parseWPGGroup(sc, part, 0, 0); ch != nil {
						grp.Children = append(grp.Children, ch)
					}
					continue
				case "pic":
					if im := p.parseDMLPic(sc, part, 0, 0); im != nil {
						grp.ChildImages = append(grp.ChildImages, im)
					}
					continue
				case "graphicFrame":
					p.parseGroupGraphicFrame(sc, part, grp)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	if grp.Width <= 0 {
		grp.Width = grpSpPr.Transform.W
	}
	if grp.Height <= 0 {
		grp.Height = grpSpPr.Transform.H
	}
	grp.X = grpSpPr.Transform.X
	grp.Y = grpSpPr.Transform.Y
	grp.Rotation = grpSpPr.Transform.Rot
	grp.FlipH = grpSpPr.Transform.FlipH
	grp.FlipV = grpSpPr.Transform.FlipV
	grp.Effects = dmlEffectsToSceneEffects(grpSpPr.Effects, p.theme, nil, nil)
	xf := grpSpPr.Transform
	if xf.W <= 0 {
		xf.W = grp.Width
	}
	if xf.H <= 0 {
		xf.H = grp.Height
	}
	grp.groupXfrm = &xf
	return grp
}

// parseWPCCanvas 解析<wpc:wpc>Word画布背景、整体边框与内部子形状图片集合
// 入参: sc 指向wpc元素的XML扫描器, part 所属OPC部件路径, w 画布宽度，单位pt, h 画布高度，单位pt
// 返回: *WordShape 解析后的画布形状对象
func (p *docxParser) parseWPCCanvas(sc *xmlScanner, part string, w, h float64) *WordShape {
	if p.depthExceeded(p.parseDepth) {
		sc.skipElement()
		return nil
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	cnv := &WordShape{
		PresetGeometry: "rect",
		Width:          w,
		Height:         h,
		IsCanvas:       true,
		pkg:            p.pkg,
		theme:          p.theme,
		part:           part,
	}
	bounds := gfxgo.RectXYWH(0, 0, w, h)
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.kind == xmlStart {
				switch string(sc.local) {
				case "bg":
					bgDepth := 1
					for bgDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if bgDepth == 1 && isDMLFillTag(sc.local) {
								f := scanDMLFill(sc)
								if fp := dmlFillToScenePaint(f, bounds, p.theme, nil, nil); fp.Kind != ScenePaintNone {
									cnv.Fill = &fp
								} else {
									cnv.Fill = nil
								}
								continue
							}
							if sc.kind == xmlStart {
								bgDepth++
							}
						case xmlEnd:
							bgDepth--
						}
					}
					continue
				case "whole":
					whDepth := 1
					for whDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if whDepth == 1 && sc.isLocal("ln") {
								st := scanDMLStroke(sc)
								cnv.Stroke = dmlStrokeToSceneStroke(st, bounds, p.theme, nil, nil)
								continue
							}
							if sc.kind == xmlStart {
								whDepth++
							}
						case xmlEnd:
							whDepth--
						}
					}
					continue
				case "wsp":
					if ch := p.parseWSPShape(sc, part, 0, 0, false); ch != nil {
						cnv.Children = append(cnv.Children, ch)
					}
					continue
				case "cxnSp":
					if ch := p.parseWSPShape(sc, part, 0, 0, true); ch != nil {
						cnv.Children = append(cnv.Children, ch)
					}
					continue
				case "wgp":
					if ch := p.parseWPGGroup(sc, part, 0, 0); ch != nil {
						cnv.Children = append(cnv.Children, ch)
					}
					continue
				case "pic":
					if im := p.parseDMLPic(sc, part, 0, 0); im != nil {
						cnv.ChildImages = append(cnv.ChildImages, im)
					}
					continue
				case "graphicFrame":
					p.parseGroupGraphicFrame(sc, part, cnv)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return cnv
}

// parseGroupGraphicFrame 解析组合或画布内<wpg:graphicFrame>/<wpc:graphicFrame>包含的图表或SmartArt
// 入参: sc 指向graphicFrame元素的XML扫描器, part 所属OPC部件路径, parent 所属组合或画布对象
func (p *docxParser) parseGroupGraphicFrame(sc *xmlScanner, part string, parent *WordShape) {
	var xf dmlTransform
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "xfrm":
				if sc.kind == xmlStart {
					xf = scanDMLTransform(sc)
					continue
				}
			case "chart":
				rid := sc.attrValue("r:id")
				if rid == "" {
					rid = sc.attrValue("id")
				}
				if rid != "" {
					if target, ok := p.pkg.resolveRel(part, rid); ok && target != "" {
						wc := &WordChart{
							PartPath: target,
							X:        xf.X,
							Y:        xf.Y,
							Width:    xf.W,
							Height:   xf.H,
							pkg:      p.pkg,
							theme:    p.theme,
						}
						if raw, err := p.pkg.readPart(target); err == nil && len(raw) > 0 {
							if pc, perr := parsePublicChartXMLWithTheme(raw, p.theme); perr == nil {
								p.loadChartStyleExtras(target, pc)
								wc.Chart = pc
							}
						}
						parent.ChildCharts = append(parent.ChildCharts, wc)
					}
				}
			case "relIds":
				dm := sc.attrValue("dm")
				lo := sc.attrValue("lo")
				qs := sc.attrValue("qs")
				cs := sc.attrValue("cs")
				if dm != "" || lo != "" {
					rids := dmlDiagramRelIDs{DataRID: dm, LayoutRID: lo, QuickStyleRID: qs, ColorRID: cs}
					parent.ChildSmartArts = append(parent.ChildSmartArts, &WordSmartArt{
						X:             xf.X,
						Y:             xf.Y,
						Width:         xf.W,
						Height:        xf.H,
						Parts:         extractSmartArtParts(p.pkg, part, rids),
						sourcePart:    part,
						dataRID:       dm,
						layoutRID:     lo,
						quickStyleRID: qs,
						colorRID:      cs,
						pkg:           p.pkg,
						theme:         p.theme,
					})
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// loadChartStyleExtras 从图表部件关系中回读chartStyle与chartColorStyle扩展XML
// 入参: chartPart 图表部件路径, ch 目标图表对象指针
func (p *docxParser) loadChartStyleExtras(chartPart string, ch *Chart) {
	if p == nil || p.pkg == nil || ch == nil || chartPart == "" {
		return
	}
	rels, err := p.pkg.partRelsList(chartPart)
	if err != nil || len(rels) == 0 {
		return
	}
	for _, rel := range rels {
		t := strings.ToLower(rel.Type)
		if strings.HasSuffix(t, "/chartstyle") {
			if target := p.pkg.resolveTarget(chartPart, rel.Target); target != "" {
				if b, rerr := p.pkg.readPart(target); rerr == nil && len(b) > 0 {
					ch.StyleXML = b
				}
			}
		} else if strings.HasSuffix(t, "/chartcolorstyle") {
			if target := p.pkg.resolveTarget(chartPart, rel.Target); target != "" {
				if b, rerr := p.pkg.readPart(target); rerr == nil && len(b) > 0 {
					ch.ColorStyleXML = b
				}
			}
		}
	}
}

// evalFieldInstruction 对单条Word域指令进行解析并返回动态占位符、超链接地址或即时求值结果（全量保留FieldInstr实现无损写回）
// 入参: rawInstr 原始域指令文本, cachedResult 文档内已缓存的域显示文本
// 返回: string 求值文本或占位令牌, string 超链接目标地址, bool 是否抑制缓存显示文本, string 动态域指令, string 格式开关
func (p *docxParser) evalFieldInstruction(rawInstr, cachedResult string) (text string, linkURI string, suppressCached bool, fieldInstr string, fieldFmt string) {
	trimmedRaw := strings.TrimSpace(rawInstr)
	fp := docxParseFieldInstruction(trimmedRaw)
	if fp.cmd == "" {
		return "", "", false, "", ""
	}
	fmtSw := fp.switches[`\*`]
	switch fp.cmd {
	case "PAGE":
		return docxFieldPageToken, "", true, trimmedRaw, fmtSw
	case "NUMPAGES":
		return docxFieldNumPagesToken, "", true, trimmedRaw, fmtSw
	case "NUMWORDS":
		return docxFieldNumWordsToken, "", true, trimmedRaw, fmtSw
	case "NUMCHARS":
		return docxFieldNumCharsToken, "", true, trimmedRaw, fmtSw
	case "SECTIONPAGES":
		return docxFieldSectionPagesToken, "", true, trimmedRaw, fmtSw
	case "SECTION":
		return docxFieldSectionToken, "", true, trimmedRaw, fmtSw
	case "HYPERLINK":
		base := ""
		if len(fp.args) > 0 {
			base = strings.TrimSpace(fp.args[0])
		}
		anchor := strings.TrimSpace(fp.switches[`\l`])
		if base != "" && anchor != "" {
			if !strings.Contains(base, "#") {
				return "", base + "#" + strings.TrimPrefix(anchor, "#"), false, "", ""
			}
			return "", base, false, "", ""
		}
		if anchor != "" {
			return "", "#" + strings.TrimPrefix(anchor, "#"), false, "", ""
		}
		if base != "" {
			return "", base, false, "", ""
		}
		return "", "", false, "", ""
	case "PAGEREF":
		if len(fp.args) > 0 {
			bm := strings.TrimSpace(strings.Join(fp.args, " "))
			uri := ""
			if _, ok := fp.switches[`\h`]; ok {
				uri = "#" + bm
			}
			prefix := ""
			if _, ok := fp.switches[`\p`]; ok {
				prefix = `\p `
			}
			return docxFieldPageRefPrefix + prefix + bm + docxFieldTokenSuffix, uri, true, trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, ""
	case "STYLEREF":
		if len(fp.args) > 0 {
			styleName := strings.TrimSpace(strings.Join(fp.args, " "))
			if lvl, err := strconv.Atoi(styleName); err == nil && lvl >= 1 && lvl <= 9 {
				styleName = "Heading" + strconv.Itoa(lvl)
			}
			var flags strings.Builder
			for _, sw := range []string{`\l`, `\n`, `\r`, `\w`, `\t`, `\p`} {
				if _, ok := fp.switches[sw]; ok {
					flags.WriteString(sw)
					flags.WriteByte(' ')
				}
			}
			return docxFieldStyleRefPrefix + flags.String() + styleName + docxFieldTokenSuffix, "", true, trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, ""
	case "SET":
		if len(fp.args) >= 2 {
			bmName := strings.TrimSpace(fp.args[0])
			val := strings.Join(fp.args[1:], " ")
			if bmName != "" {
				if p.bookmarkTexts == nil {
					p.bookmarkTexts = make(map[string]*strings.Builder)
				}
				sb := &strings.Builder{}
				sb.WriteString(val)
				p.bookmarkTexts[bmName] = sb
			}
		}
		return "", "", true, trimmedRaw, ""
	case "REF":
		uri := ""
		if len(fp.args) > 0 {
			bm := strings.TrimSpace(fp.args[0])
			if _, ok := fp.switches[`\h`]; ok {
				uri = "#" + bm
			}
			if bm != "" {
				var flags strings.Builder
				for _, sw := range []string{`\n`, `\r`, `\w`, `\t`, `\p`, `\f`} {
					if _, ok := fp.switches[sw]; ok {
						flags.WriteString(sw)
						flags.WriteByte(' ')
					}
				}
				return docxFieldRefPrefix + flags.String() + bm + docxFieldTokenSuffix, uri, true, trimmedRaw, fmtSw
			}
		}
		return "", uri, false, trimmedRaw, ""
	case "NOTEREF":
		uri := ""
		if len(fp.args) > 0 {
			bm := strings.TrimSpace(fp.args[0])
			if _, ok := fp.switches[`\h`]; ok {
				uri = "#" + bm
			}
			if bm != "" {
				var flags strings.Builder
				for _, sw := range []string{`\f`, `\p`} {
					if _, ok := fp.switches[sw]; ok {
						flags.WriteString(sw)
						flags.WriteByte(' ')
					}
				}
				return docxFieldNoteRefPrefix + flags.String() + bm + docxFieldTokenSuffix, uri, true, trimmedRaw, fmtSw
			}
		}
		return "", uri, false, trimmedRaw, ""
	case "TOC", "INDEX", "TOA":
		return "", "", false, trimmedRaw, ""
	case "XE", "TA", "TC":
		return "", "", true, trimmedRaw, ""
	case "ADVANCE":
		return "", "", true, trimmedRaw, ""
	case "QUOTE":
		normQ := docxNormalizeDynamicFieldExpr(trimmedRaw)
		if docxInstrHasDynamicPlaceholder(normQ) {
			return "", "", false, trimmedRaw, fmtSw
		}
		qFP := fp
		if normQ != trimmedRaw {
			qFP = docxParseFieldInstruction(normQ)
		}
		return docxEvalQuoteField(qFP), "", true, trimmedRaw, fmtSw
	case "COMPARE":
		normCmp := docxNormalizeDynamicFieldExpr(trimmedRaw)
		if docxInstrHasDynamicPlaceholder(normCmp) {
			return docxFieldComparePrefix + normCmp + docxFieldTokenSuffix, "", true, trimmedRaw, fmtSw
		}
		if res, ok := docxEvalCompareField(fp.args); ok {
			return docxApplyFieldFormat(res, fmtSw), "", true, trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, fmtSw
	case "AUTOTEXT":
		if len(fp.args) > 0 {
			return docxFieldAutoTextPrefix + strings.TrimSpace(strings.Join(fp.args, " ")) + docxFieldTokenSuffix, "", cachedResult == "", trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, fmtSw
	case "INCLUDETEXT", "INCLUDEPICTURE":
		return "", "", false, trimmedRaw, fmtSw
	case "AUTONUM", "AUTONUMLGL", "AUTONUMOUT":
		sep := "."
		if sv, ok := fp.switches[`\s`]; ok && sv != "" {
			sep = sv
		}
		p.autoNumCounters[0]++
		n := p.autoNumCounters[0]
		out := strconv.Itoa(n) + sep
		if fp.cmd == "AUTONUMOUT" {
			out = docxFormatRoman(n) + sep
		}
		return docxFormatFieldText(out, fmtSw), "", true, trimmedRaw, fmtSw
	case "LISTNUM":
		listName := "NumberDefault"
		if len(fp.args) > 0 && strings.TrimSpace(fp.args[0]) != "" {
			listName = strings.TrimSpace(fp.args[0])
		}
		lvl := 1
		if lv, ok := fp.switches[`\l`]; ok {
			if n, err := strconv.Atoi(strings.TrimSpace(lv)); err == nil && n >= 1 && n <= 9 {
				lvl = n
			}
		}
		if p.listNumCounters == nil {
			p.listNumCounters = make(map[string][9]int)
		}
		key := strings.ToLower(listName)
		cnts := p.listNumCounters[key]
		if sv, ok := fp.switches[`\s`]; ok {
			if n, err := strconv.Atoi(strings.TrimSpace(sv)); err == nil {
				cnts[lvl-1] = n
			}
		} else {
			cnts[lvl-1]++
		}
		for k := lvl; k < 9; k++ {
			cnts[k] = 0
		}
		p.listNumCounters[key] = cnts
		return docxFormatFieldText(docxFormatListNum(listName, lvl, cnts), fmtSw), "", true, trimmedRaw, fmtSw
	case "REVNUM":
		rev := strings.TrimSpace(p.props.Revision)
		if rev == "" {
			rev = "1"
		}
		if n, err := strconv.Atoi(rev); err == nil {
			return docxFormatFieldNumberWithPic(n, fp.switches[`\#`], fmtSw, ""), "", true, trimmedRaw, fmtSw
		}
		return docxFormatFieldText(rev, fmtSw), "", true, trimmedRaw, fmtSw
	case "EDITTIME":
		mins := p.editTime
		if mins == 0 {
			if v, ok := docxEvalDocProperty(p.props, "TotalTime"); ok {
				if n, err := strconv.Atoi(strings.TrimSpace(v)); err == nil {
					mins = n
				}
			}
		}
		return docxFormatFieldNumberWithPic(mins, fp.switches[`\#`], fmtSw, ""), "", true, trimmedRaw, fmtSw
	case "PRINTDATE":
		if cachedResult != "" {
			return "", "", false, trimmedRaw, fmtSw
		}
		lp := p.lastPrinted
		if lp == "" {
			if v, ok := docxEvalDocProperty(p.props, "LastPrinted"); ok {
				lp = v
			}
		}
		if lp == "" {
			return "", "", false, trimmedRaw, fmtSw
		}
		return docxFormatFieldText(docxFormatDateField(lp, fp.switches[`\@`], false), fmtSw), "", true, trimmedRaw, fmtSw
	case "LASTSAVEDBY":
		if p.props.LastModifiedBy != "" {
			return docxFormatFieldText(p.props.LastModifiedBy, fmtSw), "", true, trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, fmtSw
	case "DATE":
		if cachedResult != "" {
			return "", "", false, trimmedRaw, fmtSw
		}
		return docxFormatFieldText(docxFormatDateField("", fp.switches[`\@`], false), fmtSw), "", true, trimmedRaw, fmtSw
	case "TIME":
		if cachedResult != "" {
			return "", "", false, trimmedRaw, fmtSw
		}
		return docxFormatFieldText(docxFormatDateField("", fp.switches[`\@`], true), fmtSw), "", true, trimmedRaw, fmtSw
	case "CREATEDATE":
		if cachedResult != "" {
			return "", "", false, trimmedRaw, fmtSw
		}
		return docxFormatFieldText(docxFormatDateField(p.props.Created, fp.switches[`\@`], false), fmtSw), "", true, trimmedRaw, fmtSw
	case "SAVEDATE":
		if cachedResult != "" {
			return "", "", false, trimmedRaw, fmtSw
		}
		return docxFormatFieldText(docxFormatDateField(p.props.Modified, fp.switches[`\@`], false), fmtSw), "", true, trimmedRaw, fmtSw
	case "AUTHOR":
		if p.props.Creator != "" {
			return docxFormatFieldText(p.props.Creator, fmtSw), "", true, trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, fmtSw
	case "TITLE":
		if p.props.Title != "" {
			return docxFormatFieldText(p.props.Title, fmtSw), "", true, trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, fmtSw
	case "SUBJECT":
		if p.props.Subject != "" {
			return docxFormatFieldText(p.props.Subject, fmtSw), "", true, trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, fmtSw
	case "KEYWORDS":
		if p.props.Keywords != "" {
			return docxFormatFieldText(p.props.Keywords, fmtSw), "", true, trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, fmtSw
	case "FILENAME":
		if cachedResult != "" {
			return "", "", false, trimmedRaw, fmtSw
		}
		name := p.props.Title
		if name == "" {
			name = "document.docx"
		}
		return docxFormatFieldText(name, fmtSw), "", true, trimmedRaw, fmtSw
	case "DOCPROPERTY":
		if len(fp.args) > 0 {
			if val, ok := docxEvalDocProperty(p.props, strings.Join(fp.args, " ")); ok {
				return docxFormatFieldText(val, fmtSw), "", true, trimmedRaw, fmtSw
			}
		}
		return "", "", false, trimmedRaw, fmtSw
	case "DOCVARIABLE":
		if len(fp.args) > 0 {
			vname := strings.TrimSpace(strings.Join(fp.args, " "))
			if val, ok := p.docVars[vname]; ok {
				return docxFormatFieldText(val, fmtSw), "", true, trimmedRaw, fmtSw
			}
			for k, v := range p.docVars {
				if strings.EqualFold(k, vname) {
					return docxFormatFieldText(v, fmtSw), "", true, trimmedRaw, fmtSw
				}
			}
		}
		return "", "", false, trimmedRaw, fmtSw
	case "MERGEFIELD":
		if cachedResult != "" {
			return "", "", false, trimmedRaw, fmtSw
		}
		if len(fp.args) > 0 {
			return "«" + fp.args[0] + "»", "", true, trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, fmtSw
	case "EQ":
		return docxEQPlainText(trimmedRaw), "", true, trimmedRaw, fmtSw
	case "SEQ":
		if len(fp.args) > 0 {
			name := strings.ToLower(fp.args[0])
			if len(fp.args) >= 2 && strings.TrimSpace(fp.args[1]) != "" {
				if _, hide := fp.switches[`\h`]; hide {
					return "", "", true, trimmedRaw, fmtSw
				}
				bmKey := strings.ToLower(strings.TrimSpace(fp.args[1]))
				if p.seqBookmarkVal != nil {
					if bmMap := p.seqBookmarkVal[name]; bmMap != nil {
						if v, ok := bmMap[bmKey]; ok {
							return docxFormatFieldNumberWithPic(v, fp.switches[`\#`], fmtSw, ""), "", true, trimmedRaw, fmtSw
						}
					}
				}
				return "", "", false, trimmedRaw, fmtSw
			}
			if sv, hasS := fp.switches[`\s`]; hasS {
				if lvl, err := strconv.Atoi(strings.TrimSpace(sv)); err == nil && lvl >= 1 && lvl <= 9 {
					if p.seqHeadingSnap == nil {
						p.seqHeadingSnap = make(map[string][9]int)
					}
					prevSnap := p.seqHeadingSnap[name]
					changed := false
					for k := 0; k < lvl; k++ {
						if prevSnap[k] != p.headingCounters[k] {
							changed = true
							break
						}
					}
					if changed {
						p.seqCounters[name] = 0
						p.seqHeadingSnap[name] = p.headingCounters
					}
				}
			}
			if _, isRepeat := fp.switches[`\c`]; isRepeat {
				cur := p.seqCounters[name]
				if _, hide := fp.switches[`\h`]; hide {
					return "", "", true, trimmedRaw, fmtSw
				}
				return docxFormatFieldNumberWithPic(cur, fp.switches[`\#`], fmtSw, ""), "", true, trimmedRaw, fmtSw
			}
			if rv, hasR := fp.switches[`\r`]; hasR {
				if v, err := strconv.Atoi(rv); err == nil {
					p.seqCounters[name] = v
				}
			} else {
				p.seqCounters[name]++
			}
			if len(p.activeBookmarks) > 0 {
				if p.seqBookmarkVal == nil {
					p.seqBookmarkVal = make(map[string]map[string]int)
				}
				if p.seqBookmarkVal[name] == nil {
					p.seqBookmarkVal[name] = make(map[string]int)
				}
				for _, bmName := range p.activeBookmarks {
					if bmKey := strings.ToLower(strings.TrimSpace(bmName)); bmKey != "" {
						p.seqBookmarkVal[name][bmKey] = p.seqCounters[name]
					}
				}
			}
			if _, hide := fp.switches[`\h`]; hide {
				return "", "", true, trimmedRaw, fmtSw
			}
			return docxFormatFieldNumberWithPic(p.seqCounters[name], fp.switches[`\#`], fmtSw, ""), "", true, trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, fmtSw
	case "SYMBOL":
		if len(fp.args) > 0 {
			codeStr := strings.TrimSpace(fp.args[0])
			var code uint64
			var err error
			if strings.HasPrefix(strings.ToLower(codeStr), "0x") {
				code, err = strconv.ParseUint(codeStr[2:], 16, 32)
			} else {
				code, err = strconv.ParseUint(codeStr, 10, 32)
			}
			if err == nil && code > 0 {
				r := rune(code)
				if fontName, ok := fp.switches[`\f`]; ok && isSymbolFontFamily(fontName) {
					r = mapSymbolFontRune(fontName, r)
				}
				return string(r), "", true, trimmedRaw, fmtSw
			}
		}
		return "", "", false, trimmedRaw, fmtSw
	case "IF":
		normIf := docxNormalizeDynamicFieldExpr(trimmedRaw)
		if docxInstrHasDynamicPlaceholder(normIf) {
			return docxFieldIfPagePrefix + normIf + docxFieldTokenSuffix, "", true, trimmedRaw, fmtSw
		}
		if res, ok := docxEvalIfField(fp.args); ok {
			return docxApplyFieldFormat(res, fmtSw), "", true, trimmedRaw, fmtSw
		}
		return "", "", false, trimmedRaw, fmtSw
	case "=":
		numFmt := fp.switches[`\#`]
		if len(fp.args) > 0 {
			vars := make(map[string]float64, len(p.bookmarkTexts)+len(p.docVars))
			for k, v := range p.docVars {
				if nv, ok := docxExtractCellNumeric(v); ok {
					vars[strings.ToLower(strings.TrimSpace(k))] = nv
				}
			}
			for k, sb := range p.bookmarkTexts {
				if sb != nil {
					if nv, ok := docxExtractCellNumeric(sb.String()); ok {
						vars[strings.ToLower(strings.TrimSpace(k))] = nv
					}
				}
			}
			if val, ok := docxEvalTableFormulaExprWithVars(fp.args[0], nil, 0, 0, vars); ok {
				return docxFormatFormulaResult(val, numFmt, fmtSw), "", true, trimmedRaw, fmtSw
			}
		}
		return "", "", false, trimmedRaw, fmtSw
	}
	return "", "", false, trimmedRaw, fmtSw
}

// resolveTableFormulas 对表格中未缓存的=公式域按依赖拓扑序求值并回填对应单元格文本
// 入参: tbl 待求值表格对象
func (p *docxParser) resolveTableFormulas(tbl *WordTable) {
	if tbl == nil || len(tbl.Rows) == 0 {
		return
	}
	var vars map[string]float64
	if len(p.bookmarkTexts) > 0 || len(p.docVars) > 0 {
		vars = make(map[string]float64, len(p.bookmarkTexts)+len(p.docVars))
		for k, v := range p.docVars {
			if nv, ok := docxExtractCellNumeric(v); ok {
				vars[strings.ToLower(strings.TrimSpace(k))] = nv
			}
		}
		for k, sb := range p.bookmarkTexts {
			if sb != nil {
				if nv, ok := docxExtractCellNumeric(sb.String()); ok {
					vars[strings.ToLower(strings.TrimSpace(k))] = nv
				}
			}
		}
	}
	docxEvalTableFormulasTopo(tbl, vars)
}

// buildImageElementsEx 将WordImage（含svgBlip、旋转翻转、预设裁剪、边框与像素/视觉效果）构建为场景元素
// 入参: im 图像对象, x 左上角X坐标, y 左上角Y坐标, w 目标宽度，单位pt, h 目标高度，单位pt
// 返回: []SceneElement 图像及裁剪边框场景元素切片
func (e *docxLayoutEngine) buildImageElementsEx(im *WordImage, x, y, w, h float64) []SceneElement {
	if im == nil || w <= 0 || h <= 0 {
		return nil
	}
	data := im.Data
	format := im.Format
	if len(im.SVGData) > 0 {
		data = im.SVGData
		format = "svg"
	}
	if len(data) == 0 {
		return nil
	}
	hasXfrm := im.Rotation != 0 || im.FlipH || im.FlipV
	needClip := im.PresetGeometry != "" && im.PresetGeometry != "rect"
	if !hasXfrm && !needClip && im.Stroke == nil {
		return []SceneElement{{
			Kind: SceneElementImage,
			Image: &SceneImage{
				Data:         data,
				Format:       format,
				Bounds:       gfxgo.RectXYWH(x, y, w, h),
				Crop:         im.Crop,
				Matrix:       gfxgo.Identity(),
				Opacity:      1,
				Alt:          im.Alt,
				ImageEffects: im.ImageEffects,
				Effects:      im.Effects,
			},
		}}
	}
	mat := dmlTransformMatrix(dmlTransform{X: x, Y: y, W: w, H: h, Rot: im.Rotation, FlipH: im.FlipH, FlipV: im.FlipV})
	localBounds := gfxgo.RectXYWH(0, 0, w, h)
	var clipPath gfxgo.Path
	if needClip {
		clipPath = buildPresetGeometry(im.PresetGeometry, w, h, im.AdjustValues)
	}
	if clipPath.Empty() {
		clipPath = docxRectPath(localBounds)
	}
	var out []SceneElement
	if needClip {
		out = append(out, SceneElement{
			Kind: SceneElementClipPush,
			Clip: &SceneClip{Path: clipPath, Rule: gfxgo.FillNonZero, Matrix: mat},
		})
	}
	out = append(out, SceneElement{
		Kind: SceneElementImage,
		Image: &SceneImage{
			Data:         data,
			Format:       format,
			Bounds:       localBounds,
			Crop:         im.Crop,
			Matrix:       mat,
			Opacity:      1,
			Alt:          im.Alt,
			ImageEffects: im.ImageEffects,
			Effects:      im.Effects,
		},
	})
	if needClip {
		out = append(out, SceneElement{Kind: SceneElementClipPop})
	}
	if im.Stroke != nil {
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    clipPath,
				Stroke:  im.Stroke,
				Matrix:  mat,
				Opacity: 1,
			},
		})
	}
	return out
}

// buildShapeElementsEx 将WordShape（含组合/画布、预设与自定义几何、图片图案填充、效果与旋转文本框）构建为场景元素与超链接
// 入参: sh 矢量形状对象, x 左上角X坐标, y 左上角Y坐标
// 返回: []SceneElement 形状及文本框场景元素切片, []SceneLink 形状内超链接切片
func (e *docxLayoutEngine) buildShapeElementsEx(sh *WordShape, x, y float64) ([]SceneElement, []SceneLink) {
	if sh == nil || (sh.Width <= 0 && sh.Height <= 0 && !sh.IsGroup && !sh.IsCanvas) {
		return nil, nil
	}
	var out []SceneElement
	var links []SceneLink
	if sh.IsGroup || sh.IsCanvas {
		if sh.IsCanvas && ((sh.Fill != nil && sh.Fill.Kind != ScenePaintNone) || sh.Stroke != nil) {
			var fill ScenePaint
			if sh.Fill != nil {
				fill = *sh.Fill
			}
			out = append(out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     docxRectPath(gfxgo.RectXYWH(x, y, sh.Width, sh.Height)),
					Fill:     fill,
					FillRule: gfxgo.FillNonZero,
					Stroke:   sh.Stroke,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
		}
		var childMat gfxgo.Matrix
		if sh.IsGroup && sh.groupXfrm != nil {
			xf := *sh.groupXfrm
			xf.X = x
			xf.Y = y
			if xf.W <= 0 {
				xf.W = sh.Width
			}
			if xf.H <= 0 {
				xf.H = sh.Height
			}
			childMat = dmlGroupChildMatrix(xf)
		} else {
			childMat = gfxgo.Translate(x, y)
		}
		var subElems []SceneElement
		for _, ch := range sh.Children {
			ce, cl := e.buildShapeElementsEx(ch, ch.X, ch.Y)
			subElems = append(subElems, ce...)
			links = append(links, cl...)
		}
		for _, im := range sh.ChildImages {
			subElems = append(subElems, e.buildImageElementsEx(im, im.X, im.Y, im.Width, im.Height)...)
		}
		for _, ch := range sh.ChildCharts {
			subElems = append(subElems, e.buildChartElements(ch, ch.X, ch.Y, ch.Width, ch.Height)...)
		}
		for _, sa := range sh.ChildSmartArts {
			subElems = append(subElems, e.buildSmartArtElements(sa, sa.X, sa.Y, sa.Width, sa.Height)...)
		}
		if len(subElems) > 0 {
			out = append(out, SceneElement{
				Kind:  SceneElementGroupPush,
				Group: &SceneGroup{Opacity: 1, Matrix: childMat, Effects: sh.Effects},
			})
			out = append(out, subElems...)
			out = append(out, SceneElement{Kind: SceneElementGroupPop})
		}
		for i := range links {
			links[i].Bounds = links[i].Bounds.Transform(childMat)
		}
		return out, links
	}
	w, h := sh.Width, sh.Height
	if w <= 0 && h <= 0 {
		return nil, nil
	}
	blocks := sh.Blocks
	resolveTextRect := func(cw, ch float64) gfxgo.Rect {
		if sh.CustomTextRect != nil && !sh.CustomTextRect.Empty() {
			if sh.Width > 0 && sh.Height > 0 && (math.Abs(cw-sh.Width) > 0.5 || math.Abs(ch-sh.Height) > 0.5) {
				sx, sy := cw/sh.Width, ch/sh.Height
				return gfxgo.RectXYWH(sh.CustomTextRect.Min.X*sx, sh.CustomTextRect.Min.Y*sy, sh.CustomTextRect.Width()*sx, sh.CustomTextRect.Height()*sy)
			}
			return *sh.CustomTextRect
		}
		if sh.rawProps != nil && sh.rawProps.CustomGeometry != nil {
			if tr, ok := sh.rawProps.CustomGeometry.textRect(cw, ch); ok && !tr.Empty() {
				return tr
			}
		}
		tr := presetTextRect(sh.PresetGeometry, cw, ch, sh.AdjustValues)
		if tr.Empty() {
			return gfxgo.RectXYWH(0, 0, cw, ch)
		}
		return tr
	}
	insT, insR, insB, insL := sh.TextPadding[0], sh.TextPadding[1], sh.TextPadding[2], sh.TextPadding[3]
	if !sh.HasTextPadding[0] && !sh.HasTextPadding[1] && !sh.HasTextPadding[2] && !sh.HasTextPadding[3] && insT == 0 && insR == 0 && insB == 0 && insL == 0 {
		insT, insB = docxDefaultBodyInsetTB, docxDefaultBodyInsetTB
		insL, insR = docxDefaultBodyInsetLR, docxDefaultBodyInsetLR
	}
	autoFit := strings.ToLower(strings.TrimSpace(sh.TextAutoFit))
	isSpAutoFit := autoFit == "shape" || autoFit == "spautofit"
	isNormAutoFit := autoFit == "norm" || autoFit == "normautofit"
	var tH float64
	var tElems []SceneElement
	var tLinks []SceneLink
	var innerX, innerY, innerW, innerH float64
	isLinkedChain := sh.TextBoxID > 0 && (e.linkedTxbxCounts[sh.TextBoxID] > 1 || sh.IsLinkedTextBox)
	if isLinkedChain {
		textRect := resolveTextRect(w, h)
		innerX = textRect.Min.X + insL
		innerY = textRect.Min.Y + insT
		innerW = math.Max(8.0, textRect.Width()-insL-insR)
		innerH = math.Max(8.0, textRect.Height()-insT-insB)
		if !sh.IsLinkedTextBox && len(blocks) > 0 {
			if e.linkedTxbxStories == nil {
				e.linkedTxbxStories = make(map[int][]WordBlock)
			}
			e.linkedTxbxStories[sh.TextBoxID] = blocks
		}
		targetPage := e.curPage
		isFloat, behind, relH := false, sh.BehindDoc, 0
		if e.curFloatActive && e.curFloatTarget != nil {
			targetPage = e.curFloatTarget
			isFloat = true
			behind = e.curFloatBehind
			relH = e.curFloatRelH
		}
		if targetPage != nil {
			slot := &docxLinkedTxbxSlot{
				storyID:   sh.TextBoxID,
				seq:       sh.TextBoxSequence,
				order:     len(e.linkedTxbxAll),
				page:      targetPage,
				isFloat:   isFloat,
				behind:    behind,
				relHeight: relH,
				x:         x,
				y:         y,
				w:         w,
				h:         h,
				innerX:    innerX,
				innerY:    innerY,
				innerW:    innerW,
				innerH:    innerH,
				rotation:  sh.Rotation,
				vAlign:    sh.TextVerticalAlign,
				textVert:  sh.TextDirection,
				textWrap:  sh.TextWrap,
				textWarp:  sh.TextWarp,
				warpAdj:   sh.TextWarpAdjusts,
			}
			if e.linkedTxbxSlots == nil {
				e.linkedTxbxSlots = make(map[int][]*docxLinkedTxbxSlot)
			}
			e.linkedTxbxSlots[sh.TextBoxID] = append(e.linkedTxbxSlots[sh.TextBoxID], slot)
			e.linkedTxbxAll = append(e.linkedTxbxAll, slot)
		}
		blocks = nil
	}
	var tbBMs []docxConstrainedBookmark
	var tbSRs []docxConstrainedStyleRef
	if len(blocks) > 0 {
		if isSpAutoFit {
			w, h = e.resolveShapeAutoFitSize(sh, w, h)
		}
		textRect := resolveTextRect(w, h)
		innerX = textRect.Min.X + insL
		innerY = textRect.Min.Y + insT
		innerW = math.Max(4.0, textRect.Width()-insL-insR)
		innerH = math.Max(4.0, textRect.Height()-insT-insB)
		layoutBlocks := blocks
		initScale := 1.0
		if isNormAutoFit && sh.TextFontScale > 0 && sh.TextFontScale < 0.999 {
			initScale = sh.TextFontScale
		}
		lnRed := 0.0
		if isNormAutoFit && sh.TextLineSpacingReduction > 0 {
			lnRed = sh.TextLineSpacingReduction
		}
		if initScale < 0.999 || lnRed > 0 {
			layoutBlocks = docxScaleBlocksNorm(blocks, initScale, lnRed)
		}
		if sh.TextDirection == "eaVert" || sh.TextDirection == "wordArtVert" || sh.TextDirection == "vert" || sh.TextDirection == "vert270" {
			if isSpAutoFit {
				needH := e.measureVerticalBlocksHeight(layoutBlocks, innerW, sh.TextDirection)
				if math.Abs(needH-innerH) > 0.5 {
					h = math.Max(4.0, h+(needH-innerH))
					textRect = resolveTextRect(w, h)
					innerX = textRect.Min.X + insL
					innerY = textRect.Min.Y + insT
					innerW = math.Max(4.0, textRect.Width()-insL-insR)
					innerH = math.Max(4.0, textRect.Height()-insT-insB)
				}
			}
			tH, tElems, tLinks = e.layoutVerticalBlocks(layoutBlocks, innerW, innerH, sh.TextDirection)
		} else {
			effW := innerW
			if strings.EqualFold(strings.TrimSpace(sh.TextWrap), "none") {
				if isSpAutoFit {
					effW = math.Max(innerW+0.5, 4.0)
				} else {
					effW = math.Max(innerW, 4000.0)
				}
			}
			prevCap := e.captureConstrainedMeta
			prevBMs := e.constrainedBMs
			prevSRs := e.constrainedStyleRefs
			e.captureConstrainedMeta = true
			e.constrainedBMs = nil
			e.constrainedStyleRefs = nil
			tH, tElems, tLinks, _ = e.layoutConstrainedBlocks(layoutBlocks, effW, "", 0, 0)
			tbBMs = e.constrainedBMs
			tbSRs = e.constrainedStyleRefs
			e.constrainedBMs = prevBMs
			e.constrainedStyleRefs = prevSRs
			e.captureConstrainedMeta = prevCap
			if isSpAutoFit && math.Abs(tH-innerH) > 0.5 {
				h = math.Max(4.0, h+(tH-innerH))
				textRect = resolveTextRect(w, h)
				innerX = textRect.Min.X + insL
				innerY = textRect.Min.Y + insT
				innerW = math.Max(4.0, textRect.Width()-insL-insR)
				innerH = math.Max(4.0, textRect.Height()-insT-insB)
			} else if isNormAutoFit && tH > innerH+0.5 && innerH > 4.0 {
				lo, hi := 0.35, initScale
				bestH, bestElems, bestLinks := tH, tElems, tLinks
				for iter := 0; iter < 7 && hi-lo > 0.015; iter++ {
					mid := 0.5 * (lo + hi)
					mh, me, ml, _ := e.layoutConstrainedBlocks(docxScaleBlocksNorm(blocks, mid, lnRed), effW, "", 0, 0)
					if mh <= innerH+0.5 {
						bestH, bestElems, bestLinks = mh, me, ml
						lo = mid
					} else {
						hi = mid
					}
				}
				if bestH > innerH+0.5 {
					bestH, bestElems, bestLinks, _ = e.layoutConstrainedBlocks(docxScaleBlocksNorm(blocks, lo, lnRed), effW, "", 0, 0)
				}
				tH, tElems, tLinks = bestH, bestElems, bestLinks
			}
		}
	}
	if sh.rawProps != nil {
		sp := *sh.rawProps
		sp.Transform.X = x
		sp.Transform.Y = y
		sp.Transform.W = w
		sp.Transform.H = h
		sp.Transform.Rot = sh.Rotation
		sp.Transform.FlipH = sh.FlipH
		sp.Transform.FlipV = sh.FlipV
		if sh.Scene3D != nil {
			sp.Scene3D = dmlScene3DFromPublic(sh.Scene3D)
		}
		if sh.Shape3D != nil {
			sp.Shape3D = dmlShape3DFromPublic(sh.Shape3D)
		}
		var resolveBlip func(rid string) ([]byte, string, bool)
		if sh.pkg != nil && sh.part != "" {
			resolveBlip = func(rid string) ([]byte, string, bool) {
				if target, ok := sh.pkg.resolveRel(sh.part, rid); ok {
					if raw, err := sh.pkg.readPart(target); err == nil && len(raw) > 0 {
						return raw, baseimg.Detect(raw), true
					}
				}
				return nil, "", false
			}
		} else if len(sh.ImageData) > 0 {
			resolveBlip = func(_ string) ([]byte, string, bool) {
				return sh.ImageData, sh.ImageFormat, true
			}
		}
		out = append(out, dmlShapeToSceneElements(sp, sh.theme, nil, nil, resolveBlip)...)
	} else {
		var path gfxgo.Path
		if sh.CustomPath != nil && !sh.CustomPath.Empty() {
			path = *sh.CustomPath
		} else {
			preset := sh.PresetGeometry
			if preset == "" {
				preset = "rect"
			}
			path = buildPresetGeometry(preset, w, h, sh.AdjustValues)
		}
		if path.Empty() {
			path = docxRectPath(gfxgo.RectXYWH(0, 0, w, h))
		}
		mat := dmlTransformMatrix(dmlTransform{X: x, Y: y, W: w, H: h, Rot: sh.Rotation, FlipH: sh.FlipH, FlipV: sh.FlipV})
		var fill ScenePaint
		if sh.Fill != nil {
			fill = *sh.Fill
		}
		var under3D, over3D []SceneElement
		drawPath := path
		if sh.Scene3D != nil || sh.Shape3D != nil {
			sp3 := dmlShape3DFromPublic(sh.Shape3D)
			sc3 := dmlScene3DFromPublic(sh.Scene3D)
			if dmlHas3DSceneOrShape(sc3, sp3) {
				th := sh.theme
				if th == nil && e.doc != nil && e.doc.Theme != nil {
					th = themeDataFromPublic(e.doc.Theme)
				}
				under3D, over3D = dmlBuild3DExtrusionElements(path, fill, sp3, sc3, mat, th, nil, nil)
				bounds := path.Bounds()
				drawPath = dmlProject3DFrontPathWithZ(path, sc3, dmlFrontFaceZ(sp3, bounds), bounds)
			}
		}
		out = append(out, under3D...)
		if (sh.Fill != nil && sh.Fill.Kind != ScenePaintNone) || sh.Stroke != nil {
			out = append(out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     drawPath,
					Fill:     fill,
					FillRule: gfxgo.FillNonZero,
					Stroke:   sh.Stroke,
					Matrix:   mat,
					Opacity:  1,
					Effects:  sh.Effects,
				},
			})
		}
		out = append(out, over3D...)
	}
	if len(blocks) > 0 {
		if sh.TextWarp != "" && sh.TextWarp != "textNoShape" && sh.TextWarp != "textPlain" {
			tElems = dmlWarpTextElements(tElems, gfxgo.RectXYWH(0, 0, innerW, math.Max(tH, innerH)), sh.TextWarp, sh.TextWarpAdjusts, e.fonts)
		}
		vOff := 0.0
		switch strings.ToLower(sh.TextVerticalAlign) {
		case "ctr", "center":
			if innerH > tH {
				vOff = (innerH - tH) * 0.5
			}
		case "b", "bottom":
			if innerH > tH {
				vOff = innerH - tH
			}
		}
		rotMat := gfxgo.Translate(x+w*0.5, y+h*0.5)
		if sh.Rotation != 0 {
			rotMat = rotMat.Mul(gfxgo.Rotate(sh.Rotation * math.Pi / 180.0))
		}
		rotMat = rotMat.Mul(gfxgo.Translate(-w*0.5+innerX, -h*0.5+innerY+vOff))
		if sh.Rotation != 0 {
			out = append(out, docxTransformElementsMatrix(tElems, rotMat)...)
			for _, lk := range tLinks {
				lk.Bounds = lk.Bounds.Transform(rotMat)
				links = append(links, lk)
			}
		} else {
			dx, dy := x+innerX, y+innerY+vOff
			if !e.inHeaderFooter {
				metaPage := e.curPage
				if e.curFloatActive && e.curFloatTarget != nil {
					metaPage = e.curFloatTarget
				}
				if metaPage != nil {
					for _, cbm := range tbBMs {
						if _, exists := e.bookmarkLocs[cbm.name]; !exists {
							e.bookmarkLocs[cbm.name] = docxBookmarkLoc{page: metaPage.index, top: dy + cbm.relY, left: dx + cbm.relX}
						}
						if cbm.listLabel != "" {
							e.bookmarkListLabel[cbm.name] = cbm.listLabel
							e.bookmarkFullLabel[cbm.name] = cbm.fullLabel
						}
					}
					for _, csr := range tbSRs {
						rec := csr.rec
						rec.page = metaPage.index
						rec.top = dy + csr.relY
						e.styleRefs = append(e.styleRefs, rec)
						for _, alias := range e.styleAliases[rec.styleKey] {
							if alias != rec.styleKey {
								ar := rec
								ar.styleKey = alias
								e.styleRefs = append(e.styleRefs, ar)
							}
						}
					}
				}
			}
			out = append(out, e.translateElementsForPage(e.curPage, tElems, dx, dy, false)...)
			for _, lk := range tLinks {
				lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+dx, lk.Bounds.Min.Y+dy, lk.Bounds.Width(), lk.Bounds.Height())
				links = append(links, lk)
			}
		}
	}
	return out, links
}

// buildChartElements 将WordChart（支持OPC图表部件与内存*Chart及chartStyle/chartColorStyle）委托给ooxgo_chart渲染为场景元素
// 入参: ch 图表对象, x 左上角X坐标, y 左上角Y坐标, w 目标宽度，单位pt, h 目标高度，单位pt
// 返回: []SceneElement 图表场景元素切片
func (e *docxLayoutEngine) buildChartElements(ch *WordChart, x, y, w, h float64) []SceneElement {
	if ch == nil || w <= 0 || h <= 0 {
		return nil
	}
	th := ch.theme
	if th == nil && e.doc != nil && e.doc.Theme != nil {
		th = themeDataFromPublic(e.doc.Theme)
	}
	rect := gfxgo.RectXYWH(x, y, w, h)
	if ch.Chart != nil {
		raw := buildChartSpaceXML(ch.Chart)
		if len(raw) > 0 {
			return renderChartXMLWithStylesToSceneElements(raw, ch.Chart.StyleXML, ch.Chart.ColorStyleXML, th, nil, e.fonts, rect, nil, nil)
		}
	}
	if ch.pkg != nil && ch.PartPath != "" {
		return renderChartPartToSceneElements(ch.pkg, ch.PartPath, th, nil, e.fonts, rect, nil, nil)
	}
	return nil
}

// buildSmartArtElements 将WordSmartArt优先按自包含SmartArtParts或源包OPC部件渲染为目标矩形内的场景元素
// 入参: sa SmartArt图示对象, x 左上角X坐标, y 左上角Y坐标, w 目标宽度，单位pt, h 目标高度，单位pt
// 返回: []SceneElement SmartArt场景元素切片
func (e *docxLayoutEngine) buildSmartArtElements(sa *WordSmartArt, x, y, w, h float64) []SceneElement {
	if sa == nil || w <= 0 || h <= 0 {
		return nil
	}
	th := sa.theme
	if th == nil && e.doc != nil && e.doc.Theme != nil {
		th = themeDataFromPublic(e.doc.Theme)
	}
	rect := gfxgo.RectXYWH(x, y, w, h)
	if sa.Parts != nil {
		if elems := renderSmartArtPartsToSceneElements(sa.Parts, th, nil, e.fonts, rect); len(elems) > 0 {
			return elems
		}
	}
	if sa.pkg == nil {
		return nil
	}
	rids := dmlDiagramRelIDs{
		DataRID:       sa.dataRID,
		LayoutRID:     sa.layoutRID,
		QuickStyleRID: sa.quickStyleRID,
		ColorRID:      sa.colorRID,
		DrawingRID:    sa.drawingRID,
	}
	return renderSmartArtToSceneElements(sa.pkg, sa.sourcePart, rids, th, nil, e.fonts, rect)
}

// measureBlocksNaturalWidth 测量块列表在不强制折行时的自然最大视觉宽度（用于spAutoFit与framePr收缩）
// 入参: blocks 块列表
// 返回: float64 自然最大内容宽度pt
func (e *docxLayoutEngine) measureBlocksNaturalWidth(blocks []WordBlock) float64 {
	prevConstrained := e.inConstrained
	e.inConstrained = true
	defer func() {
		e.inConstrained = prevConstrained
	}()
	maxW := 0.0
	isEven := e.isPageEven(e.curPage)
	for _, blk := range docxFlattenBlocks(blocks) {
		bKind := docxNormalizeBlockKind(blk)
		if bKind == "paragraph" && blk.Paragraph != nil {
			p := blk.Paragraph
			indL, indR, firstLine := e.effectiveParagraphIndents(p, isEven)
			bdrExtra := 0.0
			if p.Borders[1] != nil {
				bdrExtra += p.BorderSpace[1] + p.Borders[1].Width*0.5
			}
			if p.Borders[3] != nil {
				bdrExtra += p.BorderSpace[3] + p.Borders[3].Width*0.5
			}
			if mpNode := docxEnsureMathNode(p.MathPara); mpNode != nil && len(p.Runs) == 0 {
				mSz, mClr := e.paragraphDefaultMathStyle(p)
				mw, _, _ := measureOMMLWithPropsMaxWidth(e.resolveOMMLNode(mpNode), e.fonts, mSz, mClr, 4000.0, e.doc.MathProperties)
				if tot := mw + indL + indR + bdrExtra; tot > maxW {
					maxW = tot
				}
				continue
			}
			lines, _ := e.breakParagraph(p, 0, 4000.0, 0, false)
			for li, ln := range lines {
				lw := ln.contentW + indL + indR + bdrExtra
				if li == 0 && firstLine > 0 {
					lw += firstLine
				}
				if lw > maxW {
					maxW = lw
				}
			}
		} else if bKind == "table" && blk.Table != nil {
			_, natW := e.measureTableAutoFitBounds(blk.Table)
			if natW > maxW {
				maxW = natW
			}
		}
	}
	return maxW
}

// resolveShapeAutoFitSize 在形状启用spAutoFit时按内部实测文本块尺寸与内边距先收缩或扩展宽高
// 入参: sh 矢量形状指针, initW 初始宽度pt, initH 初始高度pt
// 返回: float64 适配后的宽度pt, float64 适配后的高度pt
func (e *docxLayoutEngine) resolveShapeAutoFitSize(sh *WordShape, initW, initH float64) (float64, float64) {
	if sh == nil || sh.IsGroup || sh.IsCanvas {
		return initW, initH
	}
	if sh.TextBoxID > 0 && (e.linkedTxbxCounts[sh.TextBoxID] > 1 || sh.IsLinkedTextBox) {
		return initW, initH
	}
	autoFit := strings.ToLower(strings.TrimSpace(sh.TextAutoFit))
	if autoFit != "shape" && autoFit != "spautofit" {
		return initW, initH
	}
	blocks := sh.Blocks
	if len(blocks) == 0 {
		return initW, initH
	}
	insT, insR, insB, insL := sh.TextPadding[0], sh.TextPadding[1], sh.TextPadding[2], sh.TextPadding[3]
	if !sh.HasTextPadding[0] && !sh.HasTextPadding[1] && !sh.HasTextPadding[2] && !sh.HasTextPadding[3] && insT == 0 && insR == 0 && insB == 0 && insL == 0 {
		insT, insB = docxDefaultBodyInsetTB, docxDefaultBodyInsetTB
		insL, insR = docxDefaultBodyInsetLR, docxDefaultBodyInsetLR
	}
	extraX, extraY := 0.0, 0.0
	if initW > 0 && initH > 0 {
		var tr gfxgo.Rect
		if sh.CustomTextRect != nil && !sh.CustomTextRect.Empty() {
			tr = *sh.CustomTextRect
		} else if sh.rawProps != nil && sh.rawProps.CustomGeometry != nil {
			if ctr, ok := sh.rawProps.CustomGeometry.textRect(initW, initH); ok && !ctr.Empty() {
				tr = ctr
			}
		}
		if tr.Empty() {
			tr = presetTextRect(sh.PresetGeometry, initW, initH, sh.AdjustValues)
		}
		if !tr.Empty() {
			extraX = math.Max(0, initW-tr.Width())
			extraY = math.Max(0, initH-tr.Height())
		}
	}
	if sh.TextDirection == "eaVert" || sh.TextDirection == "wordArtVert" || sh.TextDirection == "vert" || sh.TextDirection == "vert270" {
		innerW := math.Max(8.0, initW-extraX-insL-insR)
		needH := e.measureVerticalBlocksHeight(blocks, innerW, sh.TextDirection)
		newH := math.Max(4.0, needH+insT+insB+extraY)
		return initW, newH
	}
	if strings.EqualFold(strings.TrimSpace(sh.TextWrap), "none") {
		natW := e.measureBlocksNaturalWidth(blocks)
		newW := math.Max(1.0, natW+insL+insR+extraX)
		innerW := math.Max(1.0, natW+0.5)
		tH, _, _, _ := e.layoutConstrainedBlocks(blocks, innerW, "", 0, 0)
		newH := math.Max(4.0, tH+insT+insB+extraY)
		return newW, newH
	}
	innerW := math.Max(8.0, initW-extraX-insL-insR)
	tH, _, _, _ := e.layoutConstrainedBlocks(blocks, innerW, "", 0, 0)
	newH := math.Max(4.0, tH+insT+insB+extraY)
	return initW, newH
}

// buildVMLElements 将WordVML委托给ooxgo_vml渲染并支持内部文本框递归排版与OLE占位回退
// 入参: v VML或OLE对象, pageW 页面宽度，单位pt, pageH 页面高度，单位pt
// 返回: []SceneElement VML场景元素切片, []vmlFloatHint 浮动绕排提示切片
func (e *docxLayoutEngine) buildVMLElements(v *WordVML, pageW, pageH float64) ([]SceneElement, []vmlFloatHint) {
	if v == nil {
		return nil, nil
	}
	if v.SignatureLine != nil {
		w, h := v.Width, v.Height
		if w <= 0 {
			w = 192
		}
		if h <= 0 {
			h = 96
		}
		return e.buildSignatureLineSceneElements(v.SignatureLine, gfxgo.RectXYWH(0, 0, w, h)), nil
	}
	if len(v.shapes) == 0 && v.IsOLE {
		w, h := v.Width, v.Height
		if w <= 0 {
			w = 96
		}
		if h <= 0 {
			h = 32
		}
		label := "[OLE]"
		if v.OLEProgID != "" {
			label = "[OLE: " + v.OLEProgID + "]"
		}
		rect := gfxgo.RectXYWH(0, 0, w, h)
		elems := []SceneElement{
			{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     docxRectPath(rect),
					Fill:     SolidScenePaint(rgb8Color(245, 246, 248)),
					FillRule: gfxgo.FillNonZero,
					Stroke:   &SceneStroke{Paint: SolidScenePaint(rgb8Color(160, 165, 175)), Width: 0.75, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter},
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			},
			{
				Kind: SceneElementText,
				Text: buildSceneText(e.fonts, 4, (h-9)*0.5, 8.5, "Calibri", false, false, rgb8Color(80, 85, 95), label),
			},
		}
		return elems, nil
	}
	ctx := vmlRenderContext{
		fonts: e.fonts,
		pageW: pageW,
		pageH: pageH,
		resolveRel: func(rid string) (string, []byte, string) {
			if v.pkg == nil || rid == "" {
				return "", nil, ""
			}
			if target, ok := v.pkg.resolveRel(v.PartPath, rid); ok {
				if raw, err := v.pkg.readPart(target); err == nil && len(raw) > 0 {
					return target, raw, baseimg.Detect(raw)
				}
			}
			return "", nil, ""
		},
		resolveTextBox: func(rawXML []byte, bounds gfxgo.Rect) []SceneElement {
			blocks := v.textBoxes[string(rawXML)]
			if len(blocks) == 0 {
				return nil
			}
			_, elems, _, _ := e.layoutConstrainedBlocks(blocks, math.Max(8.0, bounds.Width()), "", 0, 0)
			return e.translateElementsForPage(e.curPage, elems, bounds.Min.X, bounds.Min.Y, false)
		},
		resolveLinkedTextBox: func(shapeID string, tb *vmlTextBox, bounds gfxgo.Rect, mat gfxgo.Matrix) ([]SceneElement, bool) {
			if tb == nil || len(e.vmlTxbxChain) == 0 {
				return nil, false
			}
			key := strings.TrimSpace(shapeID)
			info, ok := e.vmlTxbxChain[key]
			if !ok && tb.ID != "" {
				info, ok = e.vmlTxbxChain[strings.TrimSpace(tb.ID)]
			}
			if !ok {
				return nil, false
			}
			storyID, seq := info[0], info[1]
			if len(tb.RawXML) > 0 {
				if blks := v.textBoxes[string(tb.RawXML)]; len(blks) > 0 {
					if e.linkedTxbxStories == nil {
						e.linkedTxbxStories = make(map[int][]WordBlock)
					}
					if len(e.linkedTxbxStories[storyID]) == 0 || seq == 0 {
						e.linkedTxbxStories[storyID] = blks
					}
				}
			}
			targetPage := e.curPage
			if targetPage != nil {
				slot := &docxLinkedTxbxSlot{
					storyID:   storyID,
					seq:       seq,
					order:     len(e.linkedTxbxAll),
					page:      targetPage,
					x:         bounds.Min.X,
					y:         bounds.Min.Y,
					w:         bounds.Width(),
					h:         bounds.Height(),
					innerW:    math.Max(8.0, bounds.Width()),
					innerH:    math.Max(8.0, bounds.Height()),
					localMat:  mat,
					hasLocalM: !mat.IsZero() && !mat.IsIdentity(),
					isVML:     true,
				}
				if e.linkedTxbxSlots == nil {
					e.linkedTxbxSlots = make(map[int][]*docxLinkedTxbxSlot)
				}
				e.linkedTxbxSlots[storyID] = append(e.linkedTxbxSlots[storyID], slot)
				e.linkedTxbxAll = append(e.linkedTxbxAll, slot)
			}
			return nil, true
		},
	}
	return renderVMLShapesToScene(v.shapes, ctx)
}

// prescanLinkedTextBoxes 预扫描全文档DrawingML与VML链接文本框故事链，建立TextBoxID计数与VML续框序号映射
func (e *docxLayoutEngine) prescanLinkedTextBoxes() {
	if e.doc == nil {
		return
	}
	e.linkedTxbxCounts = make(map[int]int)
	e.linkedTxbxStories = make(map[int][]WordBlock)
	e.linkedTxbxSlots = make(map[int][]*docxLinkedTxbxSlot)
	e.linkedTxbxAll = nil
	e.vmlTxbxChain = make(map[string][2]int)
	vmlNext := make(map[string]string)
	vmlHasPrev := make(map[string]bool)
	vmlOrder := make([]string, 0)
	var walkShape func(sh *WordShape)
	walkShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		if sh.TextBoxID > 0 {
			e.linkedTxbxCounts[sh.TextBoxID]++
			if !sh.IsLinkedTextBox && len(sh.Blocks) > 0 {
				e.linkedTxbxStories[sh.TextBoxID] = sh.Blocks
			}
		}
		for _, ch := range sh.Children {
			walkShape(ch)
		}
	}
	var walkVML func(shapes []vmlShape)
	walkVML = func(shapes []vmlShape) {
		for i := range shapes {
			vs := &shapes[i]
			if vs.TextBox != nil && vs.TextBox.NextTextBox != "" {
				id := strings.TrimSpace(vs.ID)
				if id == "" {
					id = strings.TrimSpace(vs.TextBox.ID)
				}
				nxt := strings.TrimSpace(vs.TextBox.NextTextBox)
				if id != "" && nxt != "" && id != nxt {
					if _, seen := vmlNext[id]; !seen {
						vmlOrder = append(vmlOrder, id)
					}
					vmlNext[id] = nxt
					vmlHasPrev[nxt] = true
				}
			}
			if len(vs.Children) > 0 {
				walkVML(vs.Children)
			}
		}
	}
	var walkBlocks func(blks []WordBlock)
	walkBlocks = func(blks []WordBlock) {
		for i := range blks {
			blk := &blks[i]
			switch docxNormalizeBlockKind(*blk) {
			case "paragraph":
				if blk.Paragraph != nil {
					for ri := range blk.Paragraph.Runs {
						r := &blk.Paragraph.Runs[ri]
						if r.Shape != nil {
							walkShape(r.Shape)
						}
						if r.VML != nil {
							walkVML(r.VML.shapes)
						}
						if r.SDT != nil {
							for si := range r.SDT.Runs {
								if r.SDT.Runs[si].Shape != nil {
									walkShape(r.SDT.Runs[si].Shape)
								}
								if r.SDT.Runs[si].VML != nil {
									walkVML(r.SDT.Runs[si].VML.shapes)
								}
							}
						}
					}
				}
			case "table":
				if blk.Table != nil {
					for ri := range blk.Table.Rows {
						for ci := range blk.Table.Rows[ri].Cells {
							walkBlocks(blk.Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				}
			case "sdt":
				if blk.SDT != nil {
					walkBlocks(blk.SDT.Blocks)
				}
			}
		}
	}
	for _, sec := range e.doc.Sections {
		if sec == nil {
			continue
		}
		walkBlocks(sec.Blocks)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.FirstHeader, sec.EvenHeader, sec.Footer, sec.FirstFooter, sec.EvenFooter} {
			if hf != nil && len(hf.Blocks) > 0 {
				walkBlocks(hf.Blocks)
			}
		}
	}
	nextStory := -1
	for _, head := range vmlOrder {
		if vmlHasPrev[head] {
			continue
		}
		storyID := nextStory
		nextStory--
		seq := 0
		visited := make(map[string]bool)
		for cur := head; cur != "" && !visited[cur]; {
			visited[cur] = true
			e.vmlTxbxChain[cur] = [2]int{storyID, seq}
			seq++
			cur = vmlNext[cur]
		}
	}
}

// flushLinkedTextBoxes 按storyID与TextBoxSequence升序共享块级分页状态，将链接文本框正文流转并延迟填充至各页对应续框
func (e *docxLayoutEngine) flushLinkedTextBoxes() {
	if len(e.linkedTxbxSlots) == 0 {
		return
	}
	storyIDs := make([]int, 0, len(e.linkedTxbxSlots))
	for id := range e.linkedTxbxSlots {
		storyIDs = append(storyIDs, id)
	}
	sort.Ints(storyIDs)
	for _, id := range storyIDs {
		slots := e.linkedTxbxSlots[id]
		story := e.linkedTxbxStories[id]
		if len(slots) == 0 || len(story) == 0 {
			continue
		}
		sort.SliceStable(slots, func(i, j int) bool {
			if slots[i].seq != slots[j].seq {
				return slots[i].seq < slots[j].seq
			}
			return slots[i].order < slots[j].order
		})
		type slotDedupKey struct {
			page *docxPageBuilder
			seq  int
			xQ   int
			yQ   int
		}
		dedup := make([]*docxLinkedTxbxSlot, 0, len(slots))
		seenSlot := make(map[slotDedupKey]bool, len(slots))
		for _, sl := range slots {
			if sl == nil || sl.page == nil {
				continue
			}
			k := slotDedupKey{page: sl.page, seq: sl.seq, xQ: int(math.Round(sl.x * 2)), yQ: int(math.Round(sl.y * 2))}
			if seenSlot[k] {
				continue
			}
			seenSlot[k] = true
			dedup = append(dedup, sl)
		}
		slots = dedup
		flatBlocks := docxFlattenBlocks(story)
		st := &docxCellSplitState{
			blocks: flatBlocks,
		}
		vertUsed := false
		vertRem := flatBlocks
		prevCurPage := e.curPage
		for _, sl := range slots {
			if sl.page == nil {
				break
			}
			e.curPage = sl.page
			effW := math.Max(8.0, sl.innerW)
			if sl.textWrap == "none" {
				effW = math.Max(effW, 4000.0)
			}
			maxH := math.Max(8.0, sl.innerH)
			tv := strings.ToLower(strings.TrimSpace(sl.textVert))
			isVertSlot := tv == "eavert" || tv == "vert" || tv == "vert270" || tv == "wordartvert" || tv == "tbrl" || tv == "btlr" || tv == "lrtbv"
			var tH float64
			var tElems []SceneElement
			var tLinks []SceneLink
			if isVertSlot {
				if len(vertRem) == 0 {
					break
				}
				vertUsed = true
				take := 0
				for take < len(vertRem) {
					cand := vertRem[:take+1]
					vh, vOver, ve, vl := e.layoutVerticalBlocksEx(cand, effW, maxH, tv)
					if take > 0 && (vOver || vh > maxH+1.0) {
						break
					}
					tH, tElems, tLinks = vh, ve, vl
					take++
				}
				if take == 0 {
					take = 1
					tH, _, tElems, tLinks = e.layoutVerticalBlocksEx(vertRem[:1], effW, maxH, tv)
				}
				vertRem = vertRem[take:]
			} else {
				if vertUsed {
					st = &docxCellSplitState{blocks: vertRem}
					vertUsed = false
				}
				if st.done {
					break
				}
				st.cl.contentW = effW
				tH, tElems, tLinks, _ = e.consumeCellSplitSlice(st, maxH, "")
				vertRem = docxCellSplitRemainingBlocks(st)
			}
			if len(tElems) == 0 {
				continue
			}
			if sl.textWarp != "" && sl.textWarp != "textNoShape" && sl.textWarp != "textPlain" {
				tElems = dmlWarpTextElements(tElems, gfxgo.RectXYWH(0, 0, effW, math.Max(tH, maxH)), sl.textWarp, sl.warpAdj, e.fonts)
			}
			var placed []SceneElement
			var placedLinks []SceneLink
			if sl.isVML {
				placed = e.translateElementsForPage(sl.page, tElems, sl.x, sl.y, false)
				if sl.hasLocalM {
					placed = docxTransformElementsMatrix(placed, sl.localMat)
				}
				for _, lk := range tLinks {
					lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+sl.x, lk.Bounds.Min.Y+sl.y, lk.Bounds.Width(), lk.Bounds.Height())
					if sl.hasLocalM {
						lk.Bounds = lk.Bounds.Transform(sl.localMat)
					}
					placedLinks = append(placedLinks, lk)
				}
			} else {
				vOff := 0.0
				switch strings.ToLower(sl.vAlign) {
				case "ctr", "center":
					if sl.innerH > tH {
						vOff = (sl.innerH - tH) * 0.5
					}
				case "b", "bottom":
					if sl.innerH > tH {
						vOff = sl.innerH - tH
					}
				}
				if sl.rotation != 0 {
					cloned := e.translateElementsForPage(sl.page, tElems, 0, 0, false)
					for _, el := range cloned {
						if el.Kind == SceneElementText && el.Text != nil {
							if rec, ok := sl.page.dynamicTexts[el.Text]; ok {
								rec.refY += sl.y + sl.innerY + vOff
								e.registerDynamicText(sl.page, el.Text, rec)
							}
						}
					}
					rotMat := gfxgo.Translate(sl.x+sl.w*0.5, sl.y+sl.h*0.5).Mul(gfxgo.Rotate(sl.rotation * math.Pi / 180.0)).Mul(gfxgo.Translate(-sl.w*0.5+sl.innerX, -sl.h*0.5+sl.innerY+vOff))
					placed = docxTransformElementsMatrix(cloned, rotMat)
					for _, lk := range tLinks {
						lk.Bounds = lk.Bounds.Transform(rotMat)
						placedLinks = append(placedLinks, lk)
					}
				} else {
					dx, dy := sl.x+sl.innerX, sl.y+sl.innerY+vOff
					placed = e.translateElementsForPage(sl.page, tElems, dx, dy, false)
					for _, lk := range tLinks {
						lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+dx, lk.Bounds.Min.Y+dy, lk.Bounds.Width(), lk.Bounds.Height())
						placedLinks = append(placedLinks, lk)
					}
				}
			}
			if sl.isFloat {
				item := docxZElement{z: sl.relHeight, elems: placed}
				if sl.behind {
					sl.page.bgZFloats = append(sl.page.bgZFloats, item)
				} else {
					sl.page.fgZFloats = append(sl.page.fgZFloats, item)
				}
			} else {
				sl.page.bodyElements = append(sl.page.bodyElements, placed...)
			}
			if len(placedLinks) > 0 {
				sl.page.links = append(sl.page.links, placedLinks...)
			}
			sl.page.hasContent = true
		}
		e.curPage = prevCurPage
	}
}

// measureVerticalBlocksHeight 利用字体垂直度量估算无显式行高竖排单元格的自然所需高度
// 入参: blocks 单元格内块切片, width 容器可用宽度，单位pt, dir 竖排方向标识
// 返回: float64 估算所需高度，单位pt
func (e *docxLayoutEngine) measureVerticalBlocksHeight(blocks []WordBlock, width float64, dir string) float64 {
	if len(blocks) == 0 {
		return 24.0
	}
	d := strings.ToLower(strings.TrimSpace(dir))
	vMode := "eaVert"
	if d == "wordartvert" {
		vMode = "wordArtVert"
	}
	revMode := ""
	if e.doc != nil {
		revMode = e.doc.RevisionMode
	}
	maxColH := 0.0
	maxColStep := docxDefaultFontSize * 1.35
	totalColH := 0.0
	for _, blk := range docxFlattenBlocks(blocks) {
		if docxNormalizeBlockKind(blk) != "paragraph" || blk.Paragraph == nil {
			continue
		}
		p := blk.Paragraph
		paraH := p.IndentLeft + p.IndentRight + math.Max(0, p.FirstLine)
		paraMaxSz := docxDefaultFontSize
		if p.MathPara != nil {
			if mpNode := docxEnsureMathNode(p.MathPara); mpNode != nil {
				mSz, mClr := e.paragraphDefaultMathStyle(p)
				if mSz > paraMaxSz {
					paraMaxSz = mSz
				}
				_, mAsc, mDesc := measureOMMLWithProps(e.resolveOMMLNode(mpNode), e.fonts, mSz, mClr, e.doc.MathProperties)
				paraH += math.Max(mAsc+mDesc+2.0, mSz)
			}
		}
		for _, r := range p.Runs {
			if !docxRunVisible(r, revMode) {
				continue
			}
			sz := r.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			if sz > paraMaxSz {
				paraMaxSz = sz
			}
			if r.Math != nil {
				if rmNode := docxEnsureMathNode(r.Math); rmNode != nil {
					_, mAsc, mDesc := measureOMMLWithProps(e.resolveOMMLNode(rmNode), e.fonts, sz, docxEffectiveColor(r.Color), e.doc.MathProperties)
					paraH += math.Max(mAsc+mDesc+2.0, sz)
				}
			}
			if r.Image != nil && r.Image.Inline {
				ih := r.Image.Height
				if ih <= 0 {
					ih = sz * 1.2
				}
				paraH += ih
				continue
			}
			if r.Text == "" {
				continue
			}
			if d == "btlr" || d == "vert270" || d == "vert" {
				paraH += e.fonts.measureText(r.FontFamily, r.Bold, r.Italic, sz, r.Text)
			} else if r.EastAsianVert {
				paraH += sz * 1.15
			} else {
				_, vh := e.fonts.measureVerticalText(r.FontFamily, 0, r.Bold, r.Italic, sz, r.CharSpacing, r.CharScaleX, r.Text, vMode, r.Lang)
				if vh <= 0 {
					vh = float64(len([]rune(r.Text))) * sz * 1.12
				}
				paraH += vh
			}
		}
		if paraMaxSz*1.35 > maxColStep {
			maxColStep = paraMaxSz * 1.35
		}
		if paraH > maxColH {
			maxColH = paraH
		}
		totalColH += paraH
	}
	if maxColH <= 0 {
		return 24.0
	}
	availCols := int(math.Floor(math.Max(width, maxColStep) / maxColStep))
	if availCols < 1 {
		availCols = 1
	}
	est := maxColH
	if availCols > 1 && maxColH > 180.0 {
		perCol := math.Ceil(totalColH / float64(availCols))
		if perCol < est {
			est = math.Max(perCol, maxColStep*3.0)
		}
	}
	if est < 24.0 {
		est = 24.0
	}
	if est > 480.0 {
		est = 480.0
	}
	return est + 4.0
}

// layoutVerticalBlocks 对竖排单元格、竖排文本框或竖排页面执行完整竖排排版（支持lrTbV从左向右、btLr/vert270高度溢出反馈、竖排Ruby/Math/双行合一/kinsoku/标点压缩/中西文间距与动态域注册）
// 入参: blocks 待排版块切片, width 容器可用宽度，单位pt, height 容器可用高度，单位pt, dir 竖排方向标识
// 返回: float64 实际占用高度，单位pt, []SceneElement 排版场景元素切片, []SceneLink 排版超链接切片
func (e *docxLayoutEngine) layoutVerticalBlocks(blocks []WordBlock, width, height float64, dir string) (float64, []SceneElement, []SceneLink) {
	h, _, elems, links := e.layoutVerticalBlocksEx(blocks, width, height, dir)
	return h, elems, links
}

// layoutVerticalBlocksEx 执行竖排排版并返回水平列方向是否溢出标志及固定容器越界裁剪保护
// 入参: blocks 待排版块切片, width 容器可用宽度，单位pt, height 容器可用高度，单位pt, dir 竖排方向标识
// 返回: float64 实际占用高度，单位pt, bool 列方向是否超出容器宽度, []SceneElement 排版场景元素切片, []SceneLink 排版超链接切片
func (e *docxLayoutEngine) layoutVerticalBlocksEx(blocks []WordBlock, width, height float64, dir string) (float64, bool, []SceneElement, []SceneLink) {
	autoHeight := height <= 0
	if autoHeight {
		height = e.measureVerticalBlocksHeight(blocks, width, dir)
	}
	clipToBox := func(elems []SceneElement, w, h float64) []SceneElement {
		if len(elems) == 0 || w <= 0 || h <= 0 {
			return elems
		}
		out := make([]SceneElement, 0, len(elems)+2)
		out = append(out, SceneElement{
			Kind: SceneElementClipPush,
			Clip: &SceneClip{Path: docxRectPath(gfxgo.RectXYWH(0, 0, w, h)), Rule: gfxgo.FillNonZero},
		})
		out = append(out, elems...)
		out = append(out, SceneElement{Kind: SceneElementClipPop})
		return out
	}
	d := strings.ToLower(strings.TrimSpace(dir))
	if d == "btlr" || d == "vert270" {
		targetH := math.Max(height, 24.0)
		th, elems, links, _ := e.layoutConstrainedBlocks(blocks, targetH, "", 0, 0)
		if autoHeight && width > 12.0 && th > width+0.5 {
			for iter := 0; iter < 5 && th > width+0.5; iter++ {
				grow := math.Min(th/width, 2.2)
				targetH = math.Ceil(targetH * math.Max(grow, 1.25))
				th, elems, links, _ = e.layoutConstrainedBlocks(blocks, targetH, "", 0, 0)
			}
		}
		overflow := !autoHeight && width > 0 && th > width+0.5
		mat := gfxgo.Translate(0, targetH).Mul(gfxgo.Rotate(-math.Pi * 0.5))
		rotElems := docxTransformElementsMatrix(elems, mat)
		if overflow {
			rotElems = clipToBox(rotElems, width, targetH)
		}
		var rotLinks []SceneLink
		for _, lk := range links {
			lk.Bounds = lk.Bounds.Transform(mat)
			rotLinks = append(rotLinks, lk)
		}
		return targetH, overflow, rotElems, rotLinks
	}
	if d == "vert" {
		targetH := math.Max(height, 24.0)
		th, elems, links, _ := e.layoutConstrainedBlocks(blocks, targetH, "", 0, 0)
		if autoHeight && width > 12.0 && th > width+0.5 {
			for iter := 0; iter < 5 && th > width+0.5; iter++ {
				grow := math.Min(th/width, 2.2)
				targetH = math.Ceil(targetH * math.Max(grow, 1.25))
				th, elems, links, _ = e.layoutConstrainedBlocks(blocks, targetH, "", 0, 0)
			}
		}
		overflow := !autoHeight && width > 0 && th > width+0.5
		mat := gfxgo.Translate(width, 0).Mul(gfxgo.Rotate(math.Pi * 0.5))
		rotElems := docxTransformElementsMatrix(elems, mat)
		if overflow {
			rotElems = clipToBox(rotElems, width, targetH)
		}
		var rotLinks []SceneLink
		for _, lk := range links {
			lk.Bounds = lk.Bounds.Transform(mat)
			rotLinks = append(rotLinks, lk)
		}
		return targetH, overflow, rotElems, rotLinks
	}
	isLR := d == "lrtbv"
	vMode := "eaVert"
	if d == "wordartvert" {
		vMode = "wordArtVert"
	}
	revMode := ""
	charSpaceCtrl := ""
	customNoStart := ""
	customNoEnd := ""
	if e.doc != nil {
		revMode = e.doc.RevisionMode
		charSpaceCtrl = e.doc.CharacterSpacingControl
		customNoStart = e.doc.NoLineBreaksBefore
		customNoEnd = e.doc.NoLineBreaksAfter
	}
	type vColItem struct {
		isImage   bool
		isTCY     bool
		isRuby    bool
		isMath    bool
		isWarichu bool
		run       WordRun
		text      string
		size      float64
		stepH     float64
		img       *WordImage
		imgW      float64
		imgH      float64
		ruby      *WordRuby
		mathNode  *ommlNode
		mathW     float64
		mathAsc   float64
		mathDesc  float64
		mathColor gfxgo.Color
	}
	var out []SceneElement
	var links []SceneLink
	colX := width
	rawColX := width
	if isLR {
		colX = 0
		rawColX = 0
	}
	maxUsedH := 0.0
	prevAfter := 0.0
	for _, blk := range docxFlattenBlocks(blocks) {
		bKind := docxNormalizeBlockKind(blk)
		if bKind == "table" && blk.Table != nil {
			th, te, tl := e.layoutNestedTable(blk.Table, math.Max(height, 48.0))
			tblColW := math.Max(th, 24.0)
			if isLR {
				colX += prevAfter
				rawColX += prevAfter
				mat := gfxgo.Translate(colX+tblColW, 0).Mul(gfxgo.Rotate(math.Pi * 0.5))
				out = append(out, docxTransformElementsMatrix(te, mat)...)
				for _, lk := range tl {
					lk.Bounds = lk.Bounds.Transform(mat)
					links = append(links, lk)
				}
				colX += tblColW
				rawColX += tblColW
			} else {
				rawColX -= tblColW + prevAfter
				colX -= tblColW + prevAfter
				if colX < 0 {
					colX = 0
				}
				mat := gfxgo.Translate(colX+tblColW, 0).Mul(gfxgo.Rotate(math.Pi * 0.5))
				out = append(out, docxTransformElementsMatrix(te, mat)...)
				for _, lk := range tl {
					lk.Bounds = lk.Bounds.Transform(mat)
					links = append(links, lk)
				}
			}
			if height > maxUsedH {
				maxUsedH = height
			}
			prevAfter = 4.0
			continue
		}
		if bKind != "paragraph" || blk.Paragraph == nil {
			continue
		}
		p := blk.Paragraph
		kinsokuOn := p.Kinsoku == nil || *p.Kinsoku
		autoDE := p.AutoSpaceDE == nil || *p.AutoSpaceDE
		autoDN := p.AutoSpaceDN == nil || *p.AutoSpaceDN
		isNoStart := func(r rune) bool {
			if !kinsokuOn {
				return false
			}
			if customNoStart != "" {
				return strings.ContainsRune(customNoStart, r)
			}
			return isKinsokuLineStartForbidden(r)
		}
		isNoEnd := func(r rune) bool {
			if !kinsokuOn {
				return false
			}
			if customNoEnd != "" {
				return strings.ContainsRune(customNoEnd, r)
			}
			return isKinsokuLineEndForbidden(r)
		}
		maxSz := docxDefaultFontSize
		for _, r := range p.Runs {
			if docxRunVisible(r, revMode) && r.FontSize > maxSz {
				maxSz = r.FontSize
			}
		}
		colStep := maxSz * 1.35
		switch p.LineRule {
		case "exact":
			if p.LineSpacing > 0 {
				colStep = p.LineSpacing
			}
		case "atLeast":
			if p.LineSpacing > colStep {
				colStep = p.LineSpacing
			}
		default:
			if p.LineSpacing > 0 {
				colStep = maxSz * 1.25 * p.LineSpacing
			}
		}
		gap := math.Max(prevAfter, p.SpaceBefore)
		if isLR {
			colX += gap
			rawColX += gap
		} else {
			colX -= gap
			rawColX -= gap
		}
		mpNode := docxEnsureMathNode(p.MathPara)
		if p.MathPara != nil {
			if mpNode != nil && len(p.Runs) == 0 {
				mNode := e.resolveOMMLNode(mpNode)
				mSz, mClr := e.paragraphDefaultMathStyle(p)
				mw, mAsc, mDesc := measureOMMLWithPropsMaxWidth(mNode, e.fonts, mSz, mClr, math.Max(24.0, colStep), e.doc.MathProperties)
				colW := math.Max(colStep, mw+2.0)
				drawX := colX
				if isLR {
					colX += colW
					rawColX += colW
				} else {
					rawColX -= colW
					colX -= colW
					if colX < 0 {
						colX = 0
					}
					drawX = colX
				}
				me, _, rAsc, rDesc := renderOMMLToSceneWithProps(mNode, e.fonts, drawX+math.Max(0, (colW-mw)*0.5), p.IndentLeft+mAsc+2.0, mSz, mClr, colW, e.doc.MathProperties)
				out = append(out, me...)
				mh := p.IndentLeft + math.Max(mAsc+mDesc, rAsc+rDesc) + 4.0
				if mh > maxUsedH {
					maxUsedH = mh
				}
				prevAfter = p.SpaceAfter
				continue
			}
		}
		var allRuns []WordRun
		if p.ListLabel != "" {
			lr := WordRun{Text: p.ListLabel, FontFamily: "Calibri", FontSize: maxSz, Color: gfxgo.Black}
			if p.ListLabelRun != nil {
				lr = *p.ListLabelRun
				lr.Text = p.ListLabel
			}
			allRuns = append(allRuns, lr)
		}
		if p.MathPara != nil && mpNode != nil && len(p.Runs) > 0 {
			mSz, mClr := e.paragraphDefaultMathStyle(p)
			allRuns = append(allRuns, WordRun{Math: p.MathPara, FontSize: mSz, Color: mClr})
		}
		for _, r := range p.Runs {
			if docxRunVisible(r, revMode) {
				if r.FieldInstr != "" {
					fCmd := docxParseFieldInstruction(strings.TrimSpace(r.FieldInstr)).cmd
					if fCmd == "TC" || fCmd == "XE" || fCmd == "TA" {
						continue
					}
				}
				allRuns = append(allRuns, r)
			}
		}
		var cols [][]vColItem
		var curCol []vColItem
		colIdx := 0
		colStartY := func(ci int) float64 {
			sy := p.IndentLeft
			if ci == 0 {
				sy += p.FirstLine
			}
			if sy < 0 {
				sy = 0
			}
			return sy
		}
		colMaxY := math.Max(24.0, height-p.IndentRight)
		curY := colStartY(0)
		flushCol := func() {
			cols = append(cols, curCol)
			curCol = nil
			colIdx++
			curY = colStartY(colIdx)
		}
		var prevRune rune
		for _, r := range allRuns {
			if r.Break || r.PageBreak || r.ColumnBreak {
				flushCol()
				prevRune = 0
				continue
			}
			if r.Image != nil && r.Image.Inline {
				iw, ih := r.Image.Width, r.Image.Height
				if iw <= 0 {
					iw = maxSz * 1.2
				}
				if ih <= 0 {
					ih = maxSz * 1.2
				}
				if len(curCol) > 0 && curY+ih > colMaxY+0.5 {
					flushCol()
				}
				curCol = append(curCol, vColItem{isImage: true, run: r, img: r.Image, imgW: iw, imgH: ih, stepH: ih})
				curY += ih
				prevRune = 0
				continue
			}
			if r.Ruby != nil {
				sz := r.FontSize
				if sz <= 0 {
					sz = docxDefaultFontSize
				}
				if r.Ruby.BaseSize > 0 {
					sz = r.Ruby.BaseSize
				}
				rtSz := r.Ruby.FontSize
				if rtSz <= 0 {
					rtSz = math.Max(sz*0.5, 5.0)
				}
				baseH := 0.0
				for _, br := range r.Ruby.Base {
					bs := br.FontSize
					if bs <= 0 {
						bs = sz
					}
					for _, ch := range br.Text {
						baseH += docxVerticalRuneStep(e.fonts, br, bs, ch, vMode)
					}
				}
				rtH := 0.0
				for _, rr := range r.Ruby.RubyText {
					rs := rr.FontSize
					if rs <= 0 {
						rs = rtSz
					}
					for _, ch := range rr.Text {
						rtH += docxVerticalRuneStep(e.fonts, rr, rs, ch, vMode)
					}
				}
				rbH := math.Max(baseH, rtH)
				if rbH <= 0 {
					rbH = sz
				}
				if len(curCol) > 0 && curY+rbH > colMaxY+0.5 {
					flushCol()
				}
				curCol = append(curCol, vColItem{isRuby: true, run: r, ruby: r.Ruby, size: sz, stepH: rbH})
				curY += rbH
				prevRune = 0
				continue
			}
			if r.Math != nil {
				if rmNode := docxEnsureMathNode(r.Math); rmNode != nil {
					sz := r.FontSize
					if sz <= 0 {
						sz = docxDefaultFontSize
					}
					mc := docxEffectiveColor(r.Color)
					mNode := e.resolveOMMLNode(rmNode)
					mw, mAsc, mDesc := measureOMMLWithProps(mNode, e.fonts, sz, mc, e.doc.MathProperties)
					mh := math.Max(mAsc+mDesc+2.0, sz)
					if len(curCol) > 0 && curY+mh > colMaxY+0.5 {
						flushCol()
					}
					curCol = append(curCol, vColItem{isMath: true, run: r, mathNode: mNode, size: sz, stepH: mh, mathW: mw, mathAsc: mAsc, mathDesc: mDesc, mathColor: mc})
					curY += mh
					prevRune = 0
					continue
				}
			}
			sz := r.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			if r.FieldInstr != "" {
				estTxt := e.estimateDynamicFieldText(r.Text, r.FieldInstr)
				fH := 0.0
				for _, ch := range estTxt {
					fH += docxVerticalRuneStep(e.fonts, r, sz, ch, vMode)
				}
				if fH <= 0 {
					fH = sz
				}
				if len(curCol) > 0 && curY+fH > colMaxY+0.5 {
					flushCol()
				}
				dispTxt := r.Text
				if dispTxt == "" {
					dispTxt = estTxt
				}
				curCol = append(curCol, vColItem{run: r, text: dispTxt, size: sz, stepH: fH})
				curY += fH
				prevRune = 0
				continue
			}
			if r.Text == "" {
				continue
			}
			if r.EastAsianCombine {
				rs := []rune(r.Text)
				subSz := math.Max(sz*0.52, 4.0)
				half := (len(rs) + 1) / 2
				c1H, c2H := 0.0, 0.0
				for _, ch := range rs[:half] {
					c1H += docxVerticalRuneStep(e.fonts, r, subSz, ch, vMode)
				}
				for _, ch := range rs[half:] {
					c2H += docxVerticalRuneStep(e.fonts, r, subSz, ch, vMode)
				}
				wH := math.Max(c1H, c2H)
				if r.EastAsianCombineBrackets != "" && r.EastAsianCombineBrackets != "none" {
					wH += sz * 1.2
				}
				if len(curCol) > 0 && curY+wH > colMaxY+0.5 {
					flushCol()
				}
				curCol = append(curCol, vColItem{isWarichu: true, run: r, text: r.Text, size: sz, stepH: wH})
				curY += wH
				prevRune = 0
				continue
			}
			if r.EastAsianVert {
				asc, desc, _ := e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, sz)
				tcyH := math.Max(sz*1.12, asc+desc)
				if len(curCol) > 0 && curY+tcyH > colMaxY+0.5 {
					flushCol()
				}
				curCol = append(curCol, vColItem{isTCY: true, run: r, text: r.Text, size: sz, stepH: tcyH})
				curY += tcyH
				prevRune = 0
				continue
			}
			var segBuf strings.Builder
			segH := 0.0
			pushSeg := func() {
				if segBuf.Len() > 0 {
					curCol = append(curCol, vColItem{run: r, text: segBuf.String(), size: sz, stepH: segH})
					segBuf.Reset()
					segH = 0
				}
			}
			runes := []rune(r.Text)
			for riIdx, ch := range runes {
				if ch == '\r' {
					continue
				}
				if ch == '\n' {
					pushSeg()
					flushCol()
					prevRune = 0
					continue
				}
				stH := docxVerticalRuneStep(e.fonts, r, sz, ch, vMode)
				extraGap := 0.0
				if prevRune != 0 {
					extraGap += cjkLatinAutoSpace(prevRune, ch, sz, autoDE, autoDN)
					if comp := cjkPunctCompressionWithMode(prevRune, ch, sz, charSpaceCtrl); comp > 0 {
						extraGap -= math.Min(comp, stH*0.45)
					}
				}
				effStep := math.Max(sz*0.35, stH+extraGap)
				if (len(curCol) > 0 || segBuf.Len() > 0) && curY+effStep > colMaxY+0.5 {
					if isNoStart(ch) && curY+effStep <= colMaxY+sz*1.1 {
						segBuf.WriteRune(ch)
						segH += effStep
						curY += effStep
						prevRune = ch
						pushSeg()
						flushCol()
						prevRune = 0
						continue
					}
					if prevRune != 0 && isNoEnd(prevRune) && segBuf.Len() > utf8.RuneLen(prevRune) {
						s := segBuf.String()
						lastLen := utf8.RuneLen(prevRune)
						lastStep := docxVerticalRuneStep(e.fonts, r, sz, prevRune, vMode)
						segBuf.Reset()
						segBuf.WriteString(s[:len(s)-lastLen])
						segH = math.Max(0, segH-lastStep)
						pushSeg()
						flushCol()
						segBuf.WriteRune(prevRune)
						segH = lastStep
						curY += lastStep
						segBuf.WriteRune(ch)
						segH += stH
						curY += stH
						prevRune = ch
						continue
					}
					pushSeg()
					flushCol()
					effStep = stH
				}
				_ = riIdx
				segBuf.WriteRune(ch)
				segH += effStep
				curY += effStep
				prevRune = ch
			}
			pushSeg()
		}
		if len(curCol) > 0 || len(cols) == 0 {
			cols = append(cols, curCol)
		}
		align := strings.ToLower(p.Align)
		for ci, items := range cols {
			colW := colStep
			totalItemH := 0.0
			for _, it := range items {
				totalItemH += it.stepH
				if it.isImage && it.imgW > colW {
					colW = it.imgW + 2.0
				}
				if it.isMath && it.mathW > colW {
					colW = it.mathW + 2.0
				}
				if it.isRuby {
					rtSz := it.ruby.FontSize
					if rtSz <= 0 {
						rtSz = math.Max(it.size*0.5, 5.0)
					}
					if it.size+rtSz+2.0 > colW {
						colW = it.size + rtSz + 2.0
					}
				}
			}
			drawColX := colX
			if isLR {
				colX += colW
				rawColX += colW
			} else {
				rawColX -= colW
				colX -= colW
				if colX < 0 {
					colX = 0
				}
				drawColX = colX
			}
			startY := colStartY(ci)
			availH := math.Max(1.0, colMaxY-startY)
			y := startY
			if align == "center" && availH > totalItemH {
				y = startY + (availH-totalItemH)*0.5
			} else if align == "right" && availH > totalItemH {
				y = startY + (availH - totalItemH)
			}
			for _, it := range items {
				if it.isImage && it.img != nil {
					out = append(out, e.buildImageElementsEx(it.img, drawColX, y, it.imgW, it.imgH)...)
					if effLink := docxEffectiveRunLinkURI(&it.run); effLink != "" {
						links = append(links, SceneLink{Bounds: gfxgo.RectXYWH(drawColX, y, it.imgW, it.imgH), URI: effLink, TargetPage: -1})
					}
					y += it.stepH
				} else if it.isMath && it.mathNode != nil {
					me, _, _, _ := renderOMMLToSceneWithProps(e.resolveOMMLNode(it.mathNode), e.fonts, drawColX+math.Max(0, (colW-it.mathW)*0.5), y+it.mathAsc+1.0, it.size, it.mathColor, colW, e.doc.MathProperties)
					out = append(out, me...)
					y += it.stepH
				} else if it.isRuby && it.ruby != nil {
					rb := it.ruby
					rtSz := rb.FontSize
					if rtSz <= 0 {
						rtSz = math.Max(it.size*0.5, 5.0)
					}
					by := y
					for _, br := range rb.Base {
						bs := br.FontSize
						if bs <= 0 {
							bs = it.size
						}
						st := buildSceneText(e.fonts, drawColX, by, bs, br.FontFamily, br.Bold, br.Italic, docxEffectiveColor(br.Color), br.Text)
						st.Vertical = true
						st.VerticalMode = vMode
						st.Lang = br.Lang
						out = append(out, SceneElement{Kind: SceneElementText, Text: st})
						for _, ch := range br.Text {
							by += docxVerticalRuneStep(e.fonts, br, bs, ch, vMode)
						}
					}
					rtTotalH := 0.0
					for _, rr := range rb.RubyText {
						rs := rr.FontSize
						if rs <= 0 {
							rs = rtSz
						}
						for _, ch := range rr.Text {
							rtTotalH += docxVerticalRuneStep(e.fonts, rr, rs, ch, vMode)
						}
					}
					ry := y
					if it.stepH > rtTotalH {
						ry = y + (it.stepH-rtTotalH)*0.5
					}
					rx := drawColX + it.size*0.95
					for _, rr := range rb.RubyText {
						rs := rr.FontSize
						if rs <= 0 {
							rs = rtSz
						}
						rst := buildSceneText(e.fonts, rx, ry, rs, rr.FontFamily, rr.Bold, rr.Italic, docxEffectiveColor(rr.Color), rr.Text)
						rst.Vertical = true
						rst.VerticalMode = vMode
						rst.Lang = rr.Lang
						out = append(out, SceneElement{Kind: SceneElementText, Text: rst})
						for _, ch := range rr.Text {
							ry += docxVerticalRuneStep(e.fonts, rr, rs, ch, vMode)
						}
					}
					y += it.stepH
				} else if it.isWarichu && it.text != "" {
					r := it.run
					subSz := math.Max(it.size*0.52, 4.0)
					rs := []rune(it.text)
					half := (len(rs) + 1) / 2
					clr := docxEffectiveColor(r.Color)
					openBr, closeBr := docxWarichuBrackets(r.EastAsianCombineBrackets, it.text)
					cy := y
					if openBr != "" {
						ost := buildSceneText(e.fonts, drawColX, cy, it.size, r.FontFamily, r.Bold, r.Italic, clr, openBr)
						ost.Vertical = true
						ost.VerticalMode = vMode
						out = append(out, SceneElement{Kind: SceneElementText, Text: ost})
						cy += docxVerticalRuneStep(e.fonts, r, it.size, []rune(openBr)[0], vMode)
					}
					c1Txt := string(rs[:half])
					c2Txt := string(rs[half:])
					if c1Txt != "" {
						st1 := buildSceneText(e.fonts, drawColX+colW*0.52, cy, subSz, r.FontFamily, r.Bold, r.Italic, clr, c1Txt)
						st1.Vertical = true
						st1.VerticalMode = vMode
						out = append(out, SceneElement{Kind: SceneElementText, Text: st1})
					}
					if c2Txt != "" {
						st2 := buildSceneText(e.fonts, drawColX+colW*0.04, cy, subSz, r.FontFamily, r.Bold, r.Italic, clr, c2Txt)
						st2.Vertical = true
						st2.VerticalMode = vMode
						out = append(out, SceneElement{Kind: SceneElementText, Text: st2})
					}
					c1H, c2H := 0.0, 0.0
					for _, ch := range rs[:half] {
						c1H += docxVerticalRuneStep(e.fonts, r, subSz, ch, vMode)
					}
					for _, ch := range rs[half:] {
						c2H += docxVerticalRuneStep(e.fonts, r, subSz, ch, vMode)
					}
					cy += math.Max(c1H, c2H)
					if closeBr != "" {
						cst := buildSceneText(e.fonts, drawColX, cy, it.size, r.FontFamily, r.Bold, r.Italic, clr, closeBr)
						cst.Vertical = true
						cst.VerticalMode = vMode
						out = append(out, SceneElement{Kind: SceneElementText, Text: cst})
					}
					y += it.stepH
				} else if it.isTCY && (it.text != "" || it.run.FieldInstr != "") {
					r := it.run
					tw := e.fonts.measureText(r.FontFamily, r.Bold, r.Italic, it.size, it.text)
					scaleX := r.CharScaleX
					if scaleX <= 0 {
						scaleX = 1.0
					}
					if r.EastAsianVertCompress && tw*scaleX > colW && tw > 0 {
						scaleX = colW / tw
					}
					visW := tw * scaleX
					tx := drawColX + math.Max(0, (colW-visW)*0.5)
					st := buildSceneText(e.fonts, tx, y, it.size, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), it.text)
					st.Lang = r.Lang
					st.CharScaleX = scaleX
					st.Underline = r.Underline
					st.UnderlineStyle = r.UnderlineStyle
					st.UnderlineColor = r.UnderlineColor
					st.Strikeout = r.Strikeout
					st.DoubleStrike = r.DoubleStrike
					rLink := docxEffectiveRunLinkURI(&r)
					st.LinkURI = rLink
					out = append(out, SceneElement{Kind: SceneElementText, Text: st})
					if r.FieldInstr != "" && e.curPage != nil {
						e.registerDynamicText(e.curPage, st, docxDynamicTextRec{fieldInstr: r.FieldInstr, fieldFmt: r.FieldFormat, refY: y, leaderElemIdx: -1})
					}
					if rLink != "" {
						links = append(links, SceneLink{Bounds: gfxgo.RectXYWH(tx, y, visW, it.stepH), URI: rLink, TargetPage: -1})
					}
					y += it.stepH
				} else if it.text != "" || it.run.FieldInstr != "" {
					r := it.run
					st := buildSceneText(e.fonts, drawColX, y, it.size, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), it.text)
					st.Lang = r.Lang
					st.Vertical = true
					st.VerticalMode = vMode
					st.CharSpacing = r.CharSpacing
					st.CharScaleX = r.CharScaleX
					st.Underline = r.Underline
					st.UnderlineStyle = r.UnderlineStyle
					st.UnderlineColor = r.UnderlineColor
					st.Strikeout = r.Strikeout
					st.DoubleStrike = r.DoubleStrike
					st.EmphasisMark = r.EmphasisMark
					rLink := docxEffectiveRunLinkURI(&r)
					st.LinkURI = rLink
					out = append(out, SceneElement{Kind: SceneElementText, Text: st})
					if r.FieldInstr != "" && e.curPage != nil {
						e.registerDynamicText(e.curPage, st, docxDynamicTextRec{fieldInstr: r.FieldInstr, fieldFmt: r.FieldFormat, refY: y, leaderElemIdx: -1})
					}
					if rLink != "" {
						links = append(links, SceneLink{Bounds: gfxgo.RectXYWH(drawColX, y, colW, it.stepH), URI: rLink, TargetPage: -1})
					}
					y += it.stepH
				}
				if y > maxUsedH {
					maxUsedH = y
				}
			}
		}
		prevAfter = p.SpaceAfter
	}
	overflow := false
	if !autoHeight && width > 0 {
		if isLR {
			overflow = rawColX > width+0.5
		} else {
			overflow = rawColX < -0.5
		}
		if overflow {
			out = clipToBox(out, width, math.Max(maxUsedH, height))
		}
	}
	return math.Max(maxUsedH, height), overflow, out, links
}

// renderPageBackgroundAndBorders 为单页绘制文档/节页面背景与w:pgBorders四周边框
// 入参: pb 页面构建器, pageNum 当前页码（1基）
// 返回: gfxgo.Color 页面最终底色
func (e *docxLayoutEngine) renderPageBackgroundAndBorders(pb *docxPageBuilder, pageNum int) gfxgo.Color {
	bg := gfxgo.White
	showDocBg := e.doc == nil || e.doc.DisplayBackgroundShape == nil || *e.doc.DisplayBackgroundShape
	if showDocBg && e.doc != nil && e.doc.PageBackground != nil && e.doc.PageBackground.Kind == ScenePaintSolid {
		bg = e.doc.PageBackground.Color
		if bg.A == 0 {
			bg.A = 1
		}
	}
	bSec := pb.borderSec
	if bSec == nil {
		bSec = pb.sec
	}
	if showDocBg && bSec != nil && bSec.Background != nil {
		bg = *bSec.Background
		if bg.A == 0 {
			bg.A = 1
		}
	}
	if pb.isBlankPad {
		return bg
	}
	if showDocBg && e.doc != nil && e.doc.PageBackground != nil && e.doc.PageBackground.Kind != ScenePaintNone && e.doc.PageBackground.Kind != ScenePaintSolid {
		el := SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     docxRectPath(gfxgo.RectXYWH(0, 0, pb.width, pb.height)),
				Fill:     *e.doc.PageBackground,
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		}
		pb.bgElements = append([]SceneElement{el}, pb.bgElements...)
	}
	if bSec == nil || bSec.PageBorders == nil {
		return bg
	}
	pgb := bSec.PageBorders
	switch strings.ToLower(pgb.Display) {
	case "firstpage":
		if pb.pageInSec != 0 {
			return bg
		}
	case "notfirstpage":
		if pb.pageInSec == 0 {
			return bg
		}
	}
	var x0, y0, x1, y1 float64
	if !strings.EqualFold(pgb.OffsetFrom, "page") {
		ml, mr := e.pageContentX(pb)
		x0 = math.Max(0, ml-pgb.Space[3])
		x1 = math.Min(pb.width, mr+pgb.Space[1])
		topBase := pb.minY
		botBase := pb.origMaxY
		if botBase <= 0 {
			botBase = pb.maxY
		}
		hfSec := pb.hfSec
		if hfSec == nil {
			hfSec = pb.sec
		}
		if hfSec != nil {
			dispPage := e.displayPageNumber(pb, pageNum)
			hdr, ftr := e.resolveEffectiveHF(pb.hfSecIdx, hfSec, pb.pageInSec, dispPage)
			if hdr != nil && len(hdr.Blocks) > 0 && (e.doc == nil || !e.doc.compatBordersDoNotSurroundHeader) {
				hDist := hfSec.HeaderDist
				if !hfSec.HasHeaderDist && hDist <= 0 {
					hDist = docxDefaultHeaderDist
				}
				if hDist < topBase {
					topBase = hDist
				}
			}
			if ftr != nil && len(ftr.Blocks) > 0 && (e.doc == nil || !e.doc.compatBordersDoNotSurroundFooter) {
				fDist := hfSec.FooterDist
				if !hfSec.HasFooterDist && fDist <= 0 {
					fDist = docxDefaultFooterDist
				}
				if pb.height-fDist > botBase {
					botBase = pb.height - fDist
				}
			}
		}
		y0 = math.Max(0, topBase-pgb.Space[0])
		y1 = math.Min(pb.height, botBase+pgb.Space[2])
	} else {
		spT := math.Max(0, pgb.Space[0])
		spR := math.Max(0, pgb.Space[1])
		spB := math.Max(0, pgb.Space[2])
		spL := math.Max(0, pgb.Space[3])
		x0, y0 = spL, spT
		x1, y1 = math.Max(x0+10, pb.width-spR), math.Max(y0+10, pb.height-spB)
	}
	var bElems []SceneElement
	sideHalfW := func(side int) float64 {
		if pgb.Art[side] != "" || pgb.Borders[side] == nil || pgb.Borders[side].Width <= 0 {
			return 0
		}
		return pgb.Borders[side].Width * 0.5
	}
	emitSide := func(side int, sx0, sy0, sx1, sy1 float64) {
		if pgb.Art[side] != "" {
			u := math.Max(4.0, math.Min(pgb.ArtSize[side], 31.0)) * 0.5
			dx, dy := sx1-sx0, sy1-sy0
			l := math.Hypot(dx, dy)
			if l > u*2.5 {
				ux, uy := dx/l, dy/l
				sx0, sy0 = sx0+ux*u, sy0+uy*u
				sx1, sy1 = sx1-ux*u, sy1-uy*u
			}
			bElems = append(bElems, docxEmitArtBorderElements(sx0, sy0, sx1, sy1, pgb.Borders[side], pgb.Art[side], pgb.ArtSize[side])...)
			return
		}
		if pgb.Borders[side] != nil {
			if side == 0 || side == 2 {
				sx0 -= sideHalfW(3)
				sx1 += sideHalfW(1)
			}
			bElems = append(bElems, docxEmitBorderElementsWithShadow(sx0, sy0, sx1, sy1, pgb.Borders[side], pgb.Styles[side], pgb.Shadow[side], side == 1 || side == 2)...)
		}
	}
	emitSide(0, x0, y0, x1, y0)
	emitSide(1, x1, y0, x1, y1)
	emitSide(2, x0, y1, x1, y1)
	emitSide(3, x0, y0, x0, y1)
	emitCorner := func(cx, cy float64, sideA, sideB int) {
		if pgb.Art[sideA] != "" && pgb.Art[sideB] != "" {
			sz := math.Max(pgb.ArtSize[sideA], pgb.ArtSize[sideB])
			bElems = append(bElems, docxEmitArtCornerElement(cx, cy, pgb.Borders[sideA], pgb.Art[sideA], sz)...)
		}
	}
	emitCorner(x0, y0, 0, 3)
	emitCorner(x1, y0, 0, 1)
	emitCorner(x1, y1, 2, 1)
	emitCorner(x0, y1, 2, 3)
	if strings.EqualFold(pgb.ZOrder, "back") {
		pb.bgElements = append(pb.bgElements, bElems...)
	} else {
		pb.fgElements = append(pb.fgElements, bElems...)
	}
	_ = pageNum
	return bg
}

// renderColumnSeparators 为启用了sep="1"的多栏区域绘制栏间垂直分隔线
// 入参: pb 页面构建器
func (e *docxLayoutEngine) renderColumnSeparators(pb *docxPageBuilder) {
	for _, seg := range pb.colSeps {
		if seg.y1 > seg.y0+2.0 {
			pb.bodyElements = append(pb.bodyElements, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:    docxLinePath(seg.x, seg.y0, seg.x, seg.y1),
					Stroke:  &SceneStroke{Paint: SolidScenePaint(rgb8Color(140, 140, 140)), Width: 0.5, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			})
		}
	}
}

// effectiveNoteProps 合并文档级与节级脚注/尾注属性并返回最终生效配置
// 入参: sec 当前文档节指针, isFootnote true为脚注false为尾注
// 返回: *WordNoteProperties 合并后的生效注释属性，无配置返回nil
func (e *docxLayoutEngine) effectiveNoteProps(sec *WordSection, isFootnote bool) *WordNoteProperties {
	var docP, secP *WordNoteProperties
	if e.doc != nil {
		if isFootnote {
			docP = e.doc.FootnoteProperties
		} else {
			docP = e.doc.EndnoteProperties
		}
	}
	if sec != nil {
		if isFootnote {
			secP = sec.FootnoteProperties
		} else {
			secP = sec.EndnoteProperties
		}
	}
	if docP == nil && secP == nil {
		return nil
	}
	res := &WordNoteProperties{}
	if docP != nil {
		*res = *docP
	}
	if secP != nil {
		if secP.Position != "" {
			res.Position = secP.Position
		}
		if secP.NumberFormat != "" {
			res.NumberFormat = secP.NumberFormat
		}
		if secP.Start > 0 {
			res.Start = secP.Start
		}
		if secP.Restart != "" {
			res.Restart = secP.Restart
		}
	}
	return res
}

// formatNoteNumber 按当前节与文档级注释编号格式将脚注或尾注序号格式化为显示文本
// 入参: sec 当前文档节指针, n 注释顺序编号, isFootnote true为脚注false为尾注
// 返回: string 格式化后的注释序号文本
func (e *docxLayoutEngine) formatNoteNumber(sec *WordSection, n int, isFootnote bool) string {
	numFmt := "decimal"
	if !isFootnote {
		numFmt = "lowerRoman"
	}
	if np := e.effectiveNoteProps(sec, isFootnote); np != nil && np.NumberFormat != "" {
		numFmt = np.NumberFormat
	}
	return docxFormatNumberExt(numFmt, n)
}

// footnoteColumnWidth 返回当前页第slotIdx条脚注所在栏的实际排版宽度
// 入参: pb 页面构建器, slotIdx 脚注在当前页的0基顺序索引
// 返回: float64 对应栏的可用宽度，单位pt
func (e *docxLayoutEngine) footnoteColumnWidth(pb *docxPageBuilder, slotIdx int) float64 {
	contentL, contentR := e.pageContentX(pb)
	availW := contentR - contentL
	if e.doc != nil && e.doc.compatFootnoteLayoutLikeWW8 {
		return availW
	}
	if e.doc != nil && e.doc.footnoteColumns > 1 {
		gap := 18.0
		if pb != nil && pb.sec != nil && pb.sec.Columns != nil && (pb.sec.Columns.HasSpace || pb.sec.Columns.Space > 0) {
			gap = math.Max(0, pb.sec.Columns.Space)
		}
		return math.Max(48.0, (availW-gap*float64(e.doc.footnoteColumns-1))/float64(e.doc.footnoteColumns))
	}
	if e.doc != nil && e.doc.footnoteColumns == 1 {
		return availW
	}
	if pb != nil && pb.colCount > 1 && len(pb.colBounds) >= pb.colCount {
		ci := slotIdx % pb.colCount
		if ci < 0 {
			ci = 0
		}
		return math.Max(48.0, pb.colBounds[ci][1]-pb.colBounds[ci][0])
	}
	return availW
}

// measureFootnoteHeightAt 按目标脚注槽位所在实际栏宽预测量单条脚注高度以支持不等宽多栏防覆盖预检
// 入参: pb 页面构建器, noteID 脚注原始ID, num 脚注显示序号, slotIdx 目标脚注槽位索引
// 返回: float64 脚注排版高度，单位pt
func (e *docxLayoutEngine) measureFootnoteHeightAt(pb *docxPageBuilder, noteID, num, slotIdx int) float64 {
	note := e.footnoteByID[noteID]
	if note == nil || pb == nil {
		return 0
	}
	fnColW := e.footnoteColumnWidth(pb, slotIdx)
	prefixed := docxPrefixNoteBlocks(note.Blocks, e.formatNoteNumber(pb.sec, num, true))
	nh, _, _, _ := e.layoutConstrainedBlocks(prefixed, fnColW, "", 0, 0)
	return nh
}

// measureNoteNoticeHeight 测量脚注或尾注延续提示块在指定宽度下的实际高度（供页底预留防溢出）
// 入参: blocks 延续提示块切片, availW 可用宽度pt
// 返回: float64 延续提示占用高度pt
func (e *docxLayoutEngine) measureNoteNoticeHeight(blocks []WordBlock, availW float64) float64 {
	if len(blocks) == 0 || availW <= 8.0 {
		return 0
	}
	h, _, _, _ := e.layoutConstrainedBlocks(blocks, availW, "", 0, 0)
	if h < 0 {
		return 0
	}
	return h
}

// enqueueFootnote 登记当前页引用的脚注、按多栏实际所在栏宽排版并校验预留空间与延续提示高度，支持超长脚注跨页延续
// 入参: pb 页面构建器, noteID 脚注原始ID
// 返回: int 分配给该脚注的顺序显示编号
func (e *docxLayoutEngine) enqueueFootnote(pb *docxPageBuilder, noteID int) int {
	e.footnoteSeq++
	num := e.footnoteSeq
	note := e.footnoteByID[noteID]
	if note == nil {
		return num
	}
	contentL, contentR := e.pageContentX(pb)
	availW := contentR - contentL
	fnColW := e.footnoteColumnWidth(pb, len(pb.footnotes))
	prefixed := docxPrefixNoteBlocks(note.Blocks, e.formatNoteNumber(pb.sec, num, true))
	nh, elems, links, _ := e.layoutConstrainedBlocks(prefixed, fnColW, "", 0, 0)
	if nh <= 0 {
		return num
	}
	if len(e.pendingFootnotes) > 0 {
		fnState := &docxCellSplitState{
			cl:     docxCellLayout{contentW: fnColW},
			blocks: docxFlattenBlocks(prefixed),
		}
		e.pendingFootnotes = append(e.pendingFootnotes, docxPageFootnote{num: num, height: nh, layoutW: fnColW, blocks: prefixed, splitState: fnState})
		return num
	}
	sepExtra := 0.0
	if len(pb.footnotes) == 0 {
		sepExtra = e.footnoteSeparatorHeight(pb, false)
	}
	noticeH := 0.0
	if e.doc != nil && len(e.doc.FootnoteContinuationNotice) > 0 {
		noticeH = e.measureNoteNoticeHeight(e.doc.FootnoteContinuationNotice, availW)
	}
	usedBottom := pb.curY
	if pb.colCount > 1 && pb.colMaxBottom > usedBottom {
		usedBottom = pb.colMaxBottom
	}
	pageMaxY := pb.maxY
	if e.balancingMode && e.balancePageMaxY > 0 {
		pageMaxY = e.balancePageMaxY
	}
	avail := pageMaxY - usedBottom - 6.0
	fnCols := 1
	if e.doc == nil || !e.doc.compatFootnoteLayoutLikeWW8 {
		if e.doc != nil && e.doc.footnoteColumns > 0 {
			fnCols = e.doc.footnoteColumns
		} else if pb.colCount > 1 {
			fnCols = pb.colCount
		}
	}
	deltaH := nh + sepExtra
	if fnCols > 1 && len(pb.footnotes) > 0 {
		prevColMax := docxMultiColFootnotesHeight(pb.footnotes, fnCols)
		nextColMax := docxMultiColFootnotesHeight(append(append([]docxPageFootnote(nil), pb.footnotes...), docxPageFootnote{height: nh}), fnCols)
		deltaH = math.Max(0, nextColMax-prevColMax) + sepExtra
	}
	if deltaH <= avail {
		if e.balancingMode && e.balancePageMaxY > 0 {
			e.balancePageMaxY -= deltaH
			if pb.maxY > e.balancePageMaxY {
				pb.maxY = e.balancePageMaxY
			}
		} else {
			pb.maxY -= deltaH
		}
		pb.footnotes = append(pb.footnotes, docxPageFootnote{num: num, height: nh, layoutW: fnColW, blocks: prefixed, elems: elems, links: links})
		return num
	}
	fnState := &docxCellSplitState{
		cl:     docxCellLayout{contentW: fnColW},
		blocks: docxFlattenBlocks(prefixed),
	}
	if avail > sepExtra+noticeH+14.0 {
		partH, headElems, headLinks, _ := e.consumeCellSplitSlice(fnState, avail-sepExtra-noticeH, "")
		if partH > 0 || len(headElems) > 0 {
			deduct := partH + sepExtra
			if !fnState.done {
				deduct += noticeH
			}
			if e.balancingMode && e.balancePageMaxY > 0 {
				e.balancePageMaxY -= deduct
				if pb.maxY > e.balancePageMaxY {
					pb.maxY = e.balancePageMaxY
				}
			} else {
				pb.maxY -= deduct
			}
			pb.footnotes = append(pb.footnotes, docxPageFootnote{num: num, height: partH, layoutW: fnColW, elems: headElems, links: headLinks})
			if !fnState.done {
				e.pendingFootnotes = append(e.pendingFootnotes, docxPageFootnote{num: num, height: math.Max(14.0, nh-partH), layoutW: fnColW, continued: true, splitState: fnState})
			}
			return num
		}
	}
	e.pendingFootnotes = append(e.pendingFootnotes, docxPageFootnote{num: num, height: nh, layoutW: fnColW, blocks: prefixed, splitState: fnState})
	return num
}

// renderFootnotesForPage 在当前页正文下方或页面底部绘制脚注分隔线、多栏/单栏脚注内容及延续提示（不等宽多栏按目标栏宽精准重排）
// 入参: pb 页面构建器
func (e *docxLayoutEngine) renderFootnotesForPage(pb *docxPageBuilder) {
	if len(pb.footnotes) == 0 {
		return
	}
	contentL, contentR := e.pageContentX(pb)
	availW := contentR - contentL
	fnCols := 1
	var fnColBounds [][2]float64
	if e.doc == nil || !e.doc.compatFootnoteLayoutLikeWW8 {
		if e.doc != nil && e.doc.footnoteColumns > 1 {
			fnCols = e.doc.footnoteColumns
			gap := 18.0
			if pb.sec != nil && pb.sec.Columns != nil && (pb.sec.Columns.HasSpace || pb.sec.Columns.Space > 0) {
				gap = math.Max(0, pb.sec.Columns.Space)
			}
			eachW := math.Max(48.0, (availW-gap*float64(fnCols-1))/float64(fnCols))
			fnColBounds = make([][2]float64, fnCols)
			for ci := 0; ci < fnCols; ci++ {
				x0 := contentL + float64(ci)*(eachW+gap)
				fnColBounds[ci] = [2]float64{x0, x0 + eachW}
			}
		} else if (e.doc == nil || e.doc.footnoteColumns == 0) && pb.colCount > 1 && len(pb.colBounds) >= pb.colCount {
			fnCols = pb.colCount
			fnColBounds = pb.colBounds[:pb.colCount]
		}
	}
	useMultiCol := fnCols > 1 && len(fnColBounds) >= fnCols
	hasCont := false
	for _, fn := range pb.footnotes {
		if fn.continued {
			hasCont = true
		}
	}
	var colAssign []int
	totalH := 0.0
	if useMultiCol {
		colAssign, totalH = docxDistributeMultiColFootnotes(pb.footnotes, fnCols)
		needRecomputeH := false
		for idx := range pb.footnotes {
			ci := 0
			if idx < len(colAssign) {
				ci = colAssign[idx]
			}
			if ci < 0 || ci >= len(fnColBounds) {
				ci = 0
			}
			targetW := math.Max(48.0, fnColBounds[ci][1]-fnColBounds[ci][0])
			if len(pb.footnotes[idx].blocks) > 0 && math.Abs(targetW-pb.footnotes[idx].layoutW) > 0.5 {
				nh, elems, links, _ := e.layoutConstrainedBlocks(pb.footnotes[idx].blocks, targetW, "", 0, 0)
				if nh > 0 {
					pb.footnotes[idx].height = nh
					pb.footnotes[idx].elems = elems
					pb.footnotes[idx].links = links
					pb.footnotes[idx].layoutW = targetW
					needRecomputeH = true
				}
			}
		}
		if needRecomputeH {
			colSums := make([]float64, fnCols)
			totalH = 0
			for idx, fn := range pb.footnotes {
				ci := 0
				if idx < len(colAssign) {
					ci = colAssign[idx]
				}
				if ci < 0 || ci >= fnCols {
					ci = 0
				}
				colSums[ci] += fn.height
				if colSums[ci] > totalH {
					totalH = colSums[ci]
				}
			}
		}
	} else {
		for idx := range pb.footnotes {
			if len(pb.footnotes[idx].blocks) > 0 && pb.footnotes[idx].layoutW > 0 && math.Abs(availW-pb.footnotes[idx].layoutW) > 0.5 {
				nh, elems, links, _ := e.layoutConstrainedBlocks(pb.footnotes[idx].blocks, availW, "", 0, 0)
				if nh > 0 {
					pb.footnotes[idx].height = nh
					pb.footnotes[idx].elems = elems
					pb.footnotes[idx].links = links
					pb.footnotes[idx].layoutW = availW
				}
			}
			totalH += pb.footnotes[idx].height
		}
	}
	nextHasCont := false
	if e.doc != nil && len(e.doc.FootnoteContinuationNotice) > 0 && pb.index+1 < len(e.pages) && e.pages[pb.index+1] != nil {
		for _, nfn := range e.pages[pb.index+1].footnotes {
			if nfn.continued {
				nextHasCont = true
				break
			}
		}
	}
	noticeH := 0.0
	if nextHasCont {
		noticeH = e.measureNoteNoticeHeight(e.doc.FootnoteContinuationNotice, availW)
	}
	var customSep []WordBlock
	if e.doc != nil {
		if hasCont && len(e.doc.FootnoteContinuationSeparator) > 0 {
			customSep = e.doc.FootnoteContinuationSeparator
		} else if len(e.doc.FootnoteSeparator) > 0 {
			customSep = e.doc.FootnoteSeparator
		}
	}
	sepH := docxDefaultFootnoteSepH * 0.6
	sepReserve := docxDefaultFootnoteSepH
	var sepElems []SceneElement
	var sepLinks []SceneLink
	if len(customSep) > 0 {
		var sh float64
		sh, sepElems, sepLinks, _ = e.layoutConstrainedBlocks(customSep, availW, "", 0, 0)
		sepH = math.Max(sh, docxDefaultFootnoteSepH*0.6)
		sepReserve = math.Max(sh+4.0, docxDefaultFootnoteSepH)
	}
	startY := pb.origMaxY - totalH - noticeH - sepReserve
	if fnProps := e.effectiveNoteProps(pb.sec, true); fnProps != nil && strings.EqualFold(fnProps.Position, "beneathText") {
		textBot := pb.curY
		if pb.colMaxBottom > textBot {
			textBot = pb.colMaxBottom
		}
		beneathY := textBot + 8.0
		if beneathY < startY {
			startY = beneathY
		}
	}
	if startY < pb.maxY+2.0 {
		startY = pb.maxY + 2.0
	}
	y := startY + sepH
	if len(customSep) > 0 {
		pb.bodyElements = append(pb.bodyElements, e.translateElementsForPage(pb, sepElems, contentL, startY, false)...)
		for _, lk := range sepLinks {
			lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+contentL, lk.Bounds.Min.Y+startY, lk.Bounds.Width(), lk.Bounds.Height())
			pb.links = append(pb.links, lk)
		}
	} else {
		sepW := availW * docxFootnoteSepRatio
		if hasCont {
			sepW = availW
		}
		pb.bodyElements = append(pb.bodyElements, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    docxLinePath(contentL, startY, contentL+sepW, startY),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(gfxgo.Black), Width: 0.5, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
	}
	if useMultiCol {
		colY := make([]float64, fnCols)
		for ci := range colY {
			colY[ci] = y
		}
		maxEndY := y
		for idx, fn := range pb.footnotes {
			ci := 0
			if idx < len(colAssign) {
				ci = colAssign[idx]
			}
			if ci < 0 || ci >= len(fnColBounds) {
				ci = 0
			}
			cx := fnColBounds[ci][0]
			cy := colY[ci]
			pb.bodyElements = append(pb.bodyElements, e.translateElementsForPage(pb, fn.elems, cx, cy, false)...)
			for _, lk := range fn.links {
				lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+cx, lk.Bounds.Min.Y+cy, lk.Bounds.Width(), lk.Bounds.Height())
				pb.links = append(pb.links, lk)
			}
			colY[ci] += fn.height
			if colY[ci] > maxEndY {
				maxEndY = colY[ci]
			}
		}
		y = maxEndY
	} else {
		for _, fn := range pb.footnotes {
			pb.bodyElements = append(pb.bodyElements, e.translateElementsForPage(pb, fn.elems, contentL, y, false)...)
			for _, lk := range fn.links {
				lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+contentL, lk.Bounds.Min.Y+y, lk.Bounds.Width(), lk.Bounds.Height())
				pb.links = append(pb.links, lk)
			}
			y += fn.height
		}
	}
	if nextHasCont {
		_, ne, nl, _ := e.layoutConstrainedBlocks(e.doc.FootnoteContinuationNotice, availW, "", 0, 0)
		noticeY := math.Min(y, pb.origMaxY-noticeH)
		pb.bodyElements = append(pb.bodyElements, e.translateElementsForPage(pb, ne, contentL, noticeY, false)...)
		for _, lk := range nl {
			lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+contentL, lk.Bounds.Min.Y+noticeY, lk.Bounds.Width(), lk.Bounds.Height())
			pb.links = append(pb.links, lk)
		}
	}
}

// renderEndnoteListWithContinuations 统一输出尾注条目列表并在尾注跨多页时在续页顶预留并绘制EndnoteContinuationSeparator、在所有非末页底绘制EndnoteContinuationNotice
// 入参: ctx 取消上下文, sec 所属节指针, ids 待输出的尾注ID列表
func (e *docxLayoutEngine) renderEndnoteListWithContinuations(ctx context.Context, sec *WordSection, ids []int) {
	if len(ids) == 0 || e.curPage == nil {
		return
	}
	pb := e.curPage
	if pb.hasContent && pb.curY+24.0 > pb.maxY {
		pb = e.advanceColumnOrPage()
	}
	_, availW := e.currentColSpan(pb)
	noticeH := 0.0
	if e.doc != nil && len(e.doc.EndnoteContinuationNotice) > 0 {
		noticeH = e.measureNoteNoticeHeight(e.doc.EndnoteContinuationNotice, availW)
	}
	contSepH := 8.0
	if e.doc != nil && len(e.doc.EndnoteContinuationSeparator) > 0 {
		sh, _, _, _ := e.layoutConstrainedBlocks(e.doc.EndnoteContinuationSeparator, availW, "", 0, 0)
		contSepH = math.Max(sh, 8.0)
	}
	drawEndnoteSep := func(target *docxPageBuilder, cont bool) {
		cL, aW := e.currentColSpan(target)
		sepY := target.curY + 8.0
		if cont {
			sepY = target.minY
		}
		var customSep []WordBlock
		if e.doc != nil {
			if cont && len(e.doc.EndnoteContinuationSeparator) > 0 {
				customSep = e.doc.EndnoteContinuationSeparator
			} else if !cont && len(e.doc.EndnoteSeparator) > 0 {
				customSep = e.doc.EndnoteSeparator
			}
		}
		if len(customSep) > 0 {
			sh, se, sl, _ := e.layoutConstrainedBlocks(customSep, aW, "", 0, 0)
			target.bodyElements = append(target.bodyElements, e.translateElementsForPage(target, se, cL, sepY, false)...)
			for _, lk := range sl {
				lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+cL, lk.Bounds.Min.Y+sepY, lk.Bounds.Width(), lk.Bounds.Height())
				target.links = append(target.links, lk)
			}
			target.curY = sepY + math.Max(sh, 8.0)
		} else {
			sepW := aW * docxFootnoteSepRatio
			if cont {
				sepW = aW
			}
			target.bodyElements = append(target.bodyElements, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:    docxLinePath(cL, sepY, cL+sepW, sepY),
					Stroke:  &SceneStroke{Paint: SolidScenePaint(gfxgo.Black), Width: 0.5, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter},
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			})
			target.curY = sepY + 8.0
		}
		if target.curY > target.colMaxBottom {
			target.colMaxBottom = target.curY
		}
		if target.colIdx >= 0 && target.colIdx < len(target.colBottoms) && target.curY > target.colBottoms[target.colIdx] {
			target.colBottoms[target.colIdx] = target.curY
		}
		target.hasContent = true
	}
	drawEndnoteSep(pb, false)
	startPageIdx := pb.index
	prevReserveTop, prevReserveBot := e.endnoteContReserveTop, e.endnoteContReserveBot
	e.endnoteContReserveTop = contSepH
	if noticeH > 0 {
		e.endnoteContReserveBot = noticeH + 4.0
	} else {
		e.endnoteContReserveBot = 0
	}
	defer func() {
		e.endnoteContReserveTop = prevReserveTop
		e.endnoteContReserveBot = prevReserveBot
	}()
	for idx, nid := range ids {
		if err := ctx.Err(); err != nil {
			return
		}
		note := e.endnoteByID[nid]
		if note == nil {
			continue
		}
		seq := e.usedEndnoteSet[nid]
		if seq <= 0 {
			seq = idx + 1
		}
		lbl := e.formatNoteNumber(sec, seq, false)
		prefixed := docxPrefixNoteBlocks(docxFlattenBlocks(note.Blocks), lbl)
		for bi := range prefixed {
			if noticeH > 0 && e.curPage != nil {
				e.curPage.maxY = math.Max(e.curPage.minY+24.0, e.curPage.origMaxY-noticeH-4.0)
			}
			cL, aW := e.currentColSpan(e.curPage)
			if docxNormalizeBlockKind(prefixed[bi]) == "paragraph" && prefixed[bi].Paragraph != nil {
				e.layoutFlowParagraph(prefixed[bi].Paragraph, cL, aW, 0)
			} else if docxNormalizeBlockKind(prefixed[bi]) == "table" && prefixed[bi].Table != nil {
				e.layoutFlowTable(prefixed[bi].Table, cL, aW)
			}
		}
	}
	if e.curPage != nil && e.curPage.index > startPageIdx {
		for pi := startPageIdx + 1; pi <= e.curPage.index && pi < len(e.pages); pi++ {
			tp := e.pages[pi]
			if tp == nil {
				continue
			}
			cL, cR := e.pageContentX(tp)
			aW := cR - cL
			sepH := 8.0
			var sepElems []SceneElement
			var sepLinks []SceneLink
			if e.doc != nil && len(e.doc.EndnoteContinuationSeparator) > 0 {
				sh, se, sl, _ := e.layoutConstrainedBlocks(e.doc.EndnoteContinuationSeparator, aW, "", 0, 0)
				sepH = math.Max(sh, 8.0)
				sepElems = e.translateElementsForPage(tp, se, cL, tp.minY, false)
				for _, lk := range sl {
					lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+cL, lk.Bounds.Min.Y+tp.minY, lk.Bounds.Width(), lk.Bounds.Height())
					sepLinks = append(sepLinks, lk)
				}
			} else {
				sepElems = []SceneElement{{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path:    docxLinePath(cL, tp.minY+2.0, cL+aW, tp.minY+2.0),
						Stroke:  &SceneStroke{Paint: SolidScenePaint(gfxgo.Black), Width: 0.5, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter},
						Matrix:  gfxgo.Identity(),
						Opacity: 1,
					},
				}}
			}
			extraShift := sepH - contSepH
			if extraShift > 0.5 {
				tp.bgElements = e.translateElementsForPage(tp, tp.bgElements, 0, extraShift, true)
				tp.bodyElements = append(sepElems, e.translateElementsForPage(tp, tp.bodyElements, 0, extraShift, true)...)
				tp.fgElements = e.translateElementsForPage(tp, tp.fgElements, 0, extraShift, true)
				for zi := range tp.bgZFloats {
					tp.bgZFloats[zi].elems = e.translateElementsForPage(tp, tp.bgZFloats[zi].elems, 0, extraShift, true)
				}
				for zi := range tp.fgZFloats {
					tp.fgZFloats[zi].elems = e.translateElementsForPage(tp, tp.fgZFloats[zi].elems, 0, extraShift, true)
				}
				for li := range tp.links {
					tp.links[li].Bounds = gfxgo.RectXYWH(tp.links[li].Bounds.Min.X, tp.links[li].Bounds.Min.Y+extraShift, tp.links[li].Bounds.Width(), tp.links[li].Bounds.Height())
				}
				for ti := range tp.tables {
					tp.tables[ti].Bounds = gfxgo.RectXYWH(tp.tables[ti].Bounds.Min.X, tp.tables[ti].Bounds.Min.Y+extraShift, tp.tables[ti].Bounds.Width(), tp.tables[ti].Bounds.Height())
					for ci := range tp.tables[ti].Cells {
						b := tp.tables[ti].Cells[ci].Bounds
						tp.tables[ti].Cells[ci].Bounds = gfxgo.RectXYWH(b.Min.X, b.Min.Y+extraShift, b.Width(), b.Height())
					}
				}
				for ri := range tp.revBars {
					tp.revBars[ri][0] += extraShift
					tp.revBars[ri][1] += extraShift
				}
				for bi := range tp.formatBalloons {
					tp.formatBalloons[bi].y += extraShift
					tp.formatBalloons[bi].anchor.Y += extraShift
				}
				for cid, ay := range tp.commentAnchors {
					tp.commentAnchors[cid] = gfxgo.Pt(ay.X, ay.Y+extraShift)
				}
				for cid, rc := range tp.commentAnchorBounds {
					tp.commentAnchorBounds[cid] = gfxgo.RectXYWH(rc.Min.X, rc.Min.Y+extraShift, rc.Width(), rc.Height())
				}
				tp.curY += extraShift
			} else {
				tp.bodyElements = append(sepElems, tp.bodyElements...)
			}
			tp.links = append(sepLinks, tp.links...)
		}
		if noticeH > 0 && e.doc != nil && len(e.doc.EndnoteContinuationNotice) > 0 {
			for pi := startPageIdx; pi < e.curPage.index && pi < len(e.pages); pi++ {
				cp := e.pages[pi]
				if cp == nil {
					continue
				}
				cL, cR := e.pageContentX(cp)
				_, ne, nl, _ := e.layoutConstrainedBlocks(e.doc.EndnoteContinuationNotice, cR-cL, "", 0, 0)
				ny := math.Max(cp.curY+2.0, cp.origMaxY-noticeH)
				cp.bodyElements = append(cp.bodyElements, e.translateElementsForPage(cp, ne, cL, ny, false)...)
				for _, lk := range nl {
					lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+cL, lk.Bounds.Min.Y+ny, lk.Bounds.Width(), lk.Bounds.Height())
					cp.links = append(cp.links, lk)
				}
			}
		}
	}
}

// renderSectionEndnotes 当尾注放置位置配置为sectEnd时在当前节末尾渲染本节累积的尾注条目
// 入参: ctx 取消上下文, sec 当前文档节指针
func (e *docxLayoutEngine) renderSectionEndnotes(ctx context.Context, sec *WordSection) {
	if len(e.secEndnotes) == 0 || e.curPage == nil {
		return
	}
	rendered := make(map[int]bool, len(e.secEndnotes))
	unique := make([]int, 0, len(e.secEndnotes))
	for _, nid := range e.secEndnotes {
		if !rendered[nid] {
			rendered[nid] = true
			unique = append(unique, nid)
		}
	}
	e.renderEndnoteListWithContinuations(ctx, sec, unique)
	rem := e.usedEndnotes[:0]
	for _, nid := range e.usedEndnotes {
		if !rendered[nid] {
			rem = append(rem, nid)
		}
	}
	e.usedEndnotes = rem
	e.secEndnotes = nil
}

// renderEndnotesSection 在文档末尾顺序排版尚未按节输出的全文档尾注条目
// 入参: ctx 取消上下文
func (e *docxLayoutEngine) renderEndnotesSection(ctx context.Context) {
	if len(e.usedEndnotes) == 0 || e.curPage == nil {
		return
	}
	e.renderEndnoteListWithContinuations(ctx, e.curPage.sec, e.usedEndnotes)
}

// resolveDynamicTextTokenAtDepth 带递归深度上限与防环集合求值动态域令牌并单遍推进游标
// 入参: text 待替换文本, pb 所属页面构建器, pageNum 绝对页码（1基）, totalPages 全文档总页数, secPages 当前节总页数, fieldFmt 域格式开关, refY 当前引用纵坐标pt, depth 当前递归深度, seen 活跃防环键集合
// 返回: string 求值后的文本, bool 是否发生替换
func (e *docxLayoutEngine) resolveDynamicTextTokenAtDepth(text string, pb *docxPageBuilder, pageNum, totalPages, secPages int, fieldFmt string, refY float64, depth int, seen map[string]bool) (string, bool) {
	return e.resolveDynamicTextTokenWithGridAtDepth(text, pb, pageNum, totalPages, secPages, fieldFmt, refY, depth, seen, nil)
}

// resolveDynamicTextTokenWithGridAtDepth 携带可选表格公式网格上下文求值动态域令牌并单遍推进游标
// 入参: text 待替换文本, pb 所属页面构建器, pageNum 绝对页码（1基）, totalPages 全文档总页数, secPages 当前节总页数, fieldFmt 域格式开关, refY 当前引用纵坐标pt, depth 当前递归深度, seen 活跃防环键集合, tblCtx 可选表格网格上下文
// 返回: string 求值后的文本, bool 是否发生替换
func (e *docxLayoutEngine) resolveDynamicTextTokenWithGridAtDepth(text string, pb *docxPageBuilder, pageNum, totalPages, secPages int, fieldFmt string, refY float64, depth int, seen map[string]bool, tblCtx *docxFormulaGridCtx) (string, bool) {
	return e.resolveDynamicTextTokenWithNumPicAtDepth(text, pb, pageNum, totalPages, secPages, fieldFmt, "", refY, depth, seen, tblCtx)
}

// resolveDynamicTextTokenWithNumPicAtDepth 带\#数字图片开关递归求值文本中的全部动态域占位令牌
// 入参: text 待替换文本, pb 所属页面构建器, pageNum 绝对页码（1基）, totalPages 全文档总页数, secPages 当前节总页数, fieldFmt 域\*格式开关, numPic 域\#数字图片开关, refY 引用纵坐标pt, depth 当前递归深度, seen 活跃防环键集合, tblCtx 可选表格网格上下文
// 返回: string 替换后文本, bool 是否发生替换
func (e *docxLayoutEngine) resolveDynamicTextTokenWithNumPicAtDepth(text string, pb *docxPageBuilder, pageNum, totalPages, secPages int, fieldFmt, numPic string, refY float64, depth int, seen map[string]bool, tblCtx *docxFormulaGridCtx) (string, bool) {
	const maxDynamicFieldDepth = 16
	if depth >= maxDynamicFieldDepth || !strings.ContainsRune(text, '{') {
		return text, false
	}
	if seen == nil {
		seen = make(map[string]bool)
	}
	changed := false
	secFmt := ""
	if pb != nil && pb.sec != nil {
		secFmt = pb.sec.PageNumFormat
	}
	dispPage := e.displayPageNumber(pb, pageNum)
	relPosLabel := func(targetPage int, targetTop float64) string {
		curPageIdx := pageNum - 1
		isAbove := targetPage < curPageIdx || (targetPage == curPageIdx && refY >= 0 && targetTop <= refY)
		isZH := e.doc != nil && strings.HasPrefix(strings.ToLower(strings.TrimSpace(e.doc.Properties.Language)), "zh")
		if isAbove {
			if isZH {
				return "上文"
			}
			return "above"
		}
		if isZH {
			return "下文"
		}
		return "below"
	}
	for pos := 0; pos < len(text); {
		rel := strings.Index(text[pos:], docxFieldIfPagePrefix)
		if rel < 0 {
			break
		}
		idx := pos + rel
		endIdx := docxFindMatchingBrace(text, idx)
		if endIdx < 0 {
			break
		}
		rawIf := text[idx+len(docxFieldIfPagePrefix) : endIdx]
		key := "ifpage:" + rawIf
		rep := ""
		if !seen[key] {
			seen[key] = true
			resolvedIf, _ := e.resolveDynamicTextTokenWithGridAtDepth(rawIf, pb, pageNum, totalPages, secPages, "", refY, depth+1, seen, tblCtx)
			resolveSub := func(inner string) (string, bool) {
				subRes, chg := e.resolveFieldInstrDynamic("", inner, pb, pageNum, totalPages, secPages, "", refY, depth+1, seen, tblCtx, true)
				if chg {
					return subRes, true
				}
				fpSub := docxParseFieldInstruction(inner)
				if fpSub.cmd == "DOCPROPERTY" && e.doc != nil && len(fpSub.args) > 0 {
					if v, ok := docxEvalDocProperty(e.doc.Properties, strings.Join(fpSub.args, " ")); ok {
						return docxApplyFieldFormat(v, fpSub.switches[`\*`]), true
					}
				}
				return "", false
			}
			if res, ok := docxEvalIfFieldRecursive(resolvedIf, resolveSub, depth); ok {
				if fieldFmt != "" && docxParseFieldInstruction(rawIf).switches[`\*`] == "" {
					rep = docxApplyFieldFormat(res, fieldFmt)
				} else {
					rep = res
				}
			}
			delete(seen, key)
		}
		text = text[:idx] + rep + text[endIdx+1:]
		pos = idx + len(rep)
		changed = true
	}
	for pos := 0; pos < len(text); {
		rel := strings.Index(text[pos:], docxFieldComparePrefix)
		if rel < 0 {
			break
		}
		idx := pos + rel
		endIdx := docxFindMatchingBrace(text, idx)
		if endIdx < 0 {
			break
		}
		rawCmp := strings.TrimSpace(text[idx+len(docxFieldComparePrefix) : endIdx])
		key := "compare:" + rawCmp
		rep := ""
		if !seen[key] {
			seen[key] = true
			resolvedCmp, _ := e.resolveDynamicTextTokenWithGridAtDepth(rawCmp, pb, pageNum, totalPages, secPages, "", refY, depth+1, seen, tblCtx)
			if strings.ContainsRune(resolvedCmp, '{') {
				var expanded strings.Builder
				for bi := 0; bi < len(resolvedCmp); {
					if resolvedCmp[bi] == '{' {
						if endB := docxFindMatchingBrace(resolvedCmp, bi); endB > bi {
							inner := strings.TrimSpace(resolvedCmp[bi+1 : endB])
							if sv, ok := e.resolveFieldInstrDynamic("", inner, pb, pageNum, totalPages, secPages, "", refY, depth+1, seen, tblCtx, true); ok {
								expanded.WriteString(sv)
								bi = endB + 1
								continue
							}
						}
					}
					expanded.WriteByte(resolvedCmp[bi])
					bi++
				}
				resolvedCmp = expanded.String()
			}
			fpCmp := docxParseFieldInstruction(resolvedCmp)
			if fpCmp.cmd != "COMPARE" {
				fpCmp = docxParseFieldInstruction("COMPARE " + resolvedCmp)
			}
			if res, ok := docxEvalCompareField(fpCmp.args); ok {
				sw := fpCmp.switches[`\*`]
				if sw == "" {
					sw = fieldFmt
				}
				rep = docxApplyFieldFormat(res, sw)
			}
			delete(seen, key)
		}
		text = text[:idx] + rep + text[endIdx+1:]
		pos = idx + len(rep)
		changed = true
	}
	for pos := 0; pos < len(text); {
		rel := strings.Index(text[pos:], docxFieldAutoTextPrefix)
		if rel < 0 {
			break
		}
		idx := pos + rel
		endIdx := docxFindMatchingBrace(text, idx)
		if endIdx < 0 {
			break
		}
		rawSpec := strings.TrimSpace(text[idx+len(docxFieldAutoTextPrefix) : endIdx])
		key := "autotext:" + strings.ToLower(rawSpec)
		rep := ""
		if !seen[key] {
			seen[key] = true
			fpAT := docxParseFieldInstruction("AUTOTEXT " + rawSpec)
			name := rawSpec
			if len(fpAT.args) > 0 {
				name = strings.TrimSpace(strings.Join(fpAT.args, " "))
			}
			if e.doc != nil && name != "" {
				if v, ok := docxLookupAutoText(e.doc.Glossary, name); ok {
					rep = v
					if strings.ContainsRune(rep, '{') {
						rep, _ = e.resolveDynamicTextTokenWithGridAtDepth(rep, pb, pageNum, totalPages, secPages, "", refY, depth+1, seen, tblCtx)
					}
				}
			}
			if sw := fpAT.switches[`\*`]; sw != "" {
				rep = docxApplyFieldFormat(rep, sw)
			}
			delete(seen, key)
		}
		rep = docxApplyFieldFormat(rep, fieldFmt)
		text = text[:idx] + rep + text[endIdx+1:]
		pos = idx + len(rep)
		changed = true
	}
	if strings.Contains(text, docxFieldPageToken) {
		pgStr := docxFormatFieldNumberWithPic(dispPage, numPic, fieldFmt, secFmt)
		if pb != nil && pb.sec != nil && pb.sec.PageNumChapStyle >= 1 && pb.sec.PageNumChapStyle <= 9 {
			chap := e.lookupStyleRefFull("Heading"+strconv.Itoa(pb.sec.PageNumChapStyle), pageNum-1, -1, false, "n", true, false)
			if chap != "" {
				pgStr = chap + docxChapSepString(pb.sec.PageNumChapSep) + pgStr
			}
		}
		text = strings.ReplaceAll(text, docxFieldPageToken, pgStr)
		changed = true
	}
	if strings.Contains(text, docxFieldNumPagesToken) {
		text = strings.ReplaceAll(text, docxFieldNumPagesToken, docxFormatFieldNumberWithPic(totalPages, numPic, fieldFmt, ""))
		changed = true
	}
	if strings.Contains(text, docxFieldNumWordsToken) || strings.Contains(text, docxFieldNumCharsToken) {
		nw, nc := docxCountDocWordsAndChars(e.doc)
		if strings.Contains(text, docxFieldNumWordsToken) {
			text = strings.ReplaceAll(text, docxFieldNumWordsToken, docxFormatFieldNumberWithPic(nw, numPic, fieldFmt, ""))
			changed = true
		}
		if strings.Contains(text, docxFieldNumCharsToken) {
			text = strings.ReplaceAll(text, docxFieldNumCharsToken, docxFormatFieldNumberWithPic(nc, numPic, fieldFmt, ""))
			changed = true
		}
	}
	if strings.Contains(text, docxFieldSectionPagesToken) {
		text = strings.ReplaceAll(text, docxFieldSectionPagesToken, docxFormatFieldNumberWithPic(secPages, numPic, fieldFmt, ""))
		changed = true
	}
	if strings.Contains(text, docxFieldSectionToken) {
		secNo := 1
		if pb != nil {
			secNo = pb.secIdx + 1
		}
		text = strings.ReplaceAll(text, docxFieldSectionToken, docxFormatFieldNumberWithPic(secNo, numPic, fieldFmt, ""))
		changed = true
	}
	for pos := 0; pos < len(text); {
		rel := strings.Index(text[pos:], docxFieldPageRefPrefix)
		if rel < 0 {
			break
		}
		idx := pos + rel
		endIdx := docxFindMatchingBrace(text, idx)
		if endIdx < 0 {
			break
		}
		spec := strings.TrimSpace(text[idx+len(docxFieldPageRefPrefix) : endIdx])
		wantPos := false
		if strings.HasPrefix(strings.ToLower(spec), `\p `) {
			wantPos = true
			spec = strings.TrimSpace(spec[3:])
		}
		bm := spec
		rep := "1"
		if loc, ok := e.lookupBookmark(bm); ok {
			if wantPos {
				rep = docxApplyFieldFormat(relPosLabel(loc.page, loc.top), fieldFmt)
			} else {
				targetPageNum := loc.page + 1
				targetFmt := ""
				if loc.page >= 0 && loc.page < len(e.pages) && e.pages[loc.page] != nil {
					targetPB := e.pages[loc.page]
					targetPageNum = e.displayPageNumber(targetPB, loc.page+1)
					if targetPB.sec != nil {
						targetFmt = targetPB.sec.PageNumFormat
					}
				}
				rep = docxFormatFieldNumberWithPic(targetPageNum, numPic, fieldFmt, targetFmt)
				if loc.page >= 0 && loc.page < len(e.pages) && e.pages[loc.page] != nil && e.pages[loc.page].sec != nil {
					tsec := e.pages[loc.page].sec
					if tsec.PageNumChapStyle >= 1 && tsec.PageNumChapStyle <= 9 {
						chap := e.lookupStyleRefFull("Heading"+strconv.Itoa(tsec.PageNumChapStyle), loc.page, -1, false, "n", true, false)
						if chap != "" {
							rep = chap + docxChapSepString(tsec.PageNumChapSep) + rep
						}
					}
				}
			}
		} else {
			rep = "Error! Bookmark not defined."
		}
		text = text[:idx] + rep + text[endIdx+1:]
		pos = idx + len(rep)
		changed = true
	}
	for pos := 0; pos < len(text); {
		rel := strings.Index(text[pos:], docxFieldStyleRefPrefix)
		if rel < 0 {
			break
		}
		idx := pos + rel
		endIdx := docxFindMatchingBrace(text, idx)
		if endIdx < 0 {
			break
		}
		rawSpec := strings.TrimSpace(text[idx+len(docxFieldStyleRefPrefix) : endIdx])
		key := "styleref:" + strings.ToLower(rawSpec)
		rep := ""
		if !seen[key] {
			seen[key] = true
			spec := rawSpec
			reverse, stripNonDelim, wantPos := false, false, false
			numMode := ""
			for {
				lowSpec := strings.ToLower(spec)
				if strings.HasPrefix(lowSpec, `\l `) {
					reverse = true
					spec = strings.TrimSpace(spec[3:])
				} else if strings.HasPrefix(lowSpec, `\n `) {
					numMode = "n"
					spec = strings.TrimSpace(spec[3:])
				} else if strings.HasPrefix(lowSpec, `\r `) {
					numMode = "r"
					spec = strings.TrimSpace(spec[3:])
				} else if strings.HasPrefix(lowSpec, `\w `) {
					numMode = "w"
					spec = strings.TrimSpace(spec[3:])
				} else if strings.HasPrefix(lowSpec, `\t `) {
					stripNonDelim = true
					spec = strings.TrimSpace(spec[3:])
				} else if strings.HasPrefix(lowSpec, `\p `) {
					wantPos = true
					spec = strings.TrimSpace(spec[3:])
				} else {
					break
				}
			}
			rep = e.lookupStyleRefFull(spec, pageNum-1, refY, reverse, numMode, stripNonDelim, wantPos)
			if strings.ContainsRune(rep, '{') {
				rep, _ = e.resolveDynamicTextTokenAtDepth(rep, pb, pageNum, totalPages, secPages, fieldFmt, refY, depth+1, seen)
			}
			delete(seen, key)
		}
		rep = docxFormatFieldText(rep, fieldFmt)
		text = text[:idx] + rep + text[endIdx+1:]
		pos = idx + len(rep)
		changed = true
	}
	for pos := 0; pos < len(text); {
		rel := strings.Index(text[pos:], docxFieldRefPrefix)
		if rel < 0 {
			break
		}
		idx := pos + rel
		endIdx := docxFindMatchingBrace(text, idx)
		if endIdx < 0 {
			break
		}
		rawSpec := strings.TrimSpace(text[idx+len(docxFieldRefPrefix) : endIdx])
		key := "ref:" + strings.ToLower(rawSpec)
		rep := ""
		if !seen[key] {
			seen[key] = true
			spec := rawSpec
			numMode := ""
			stripNonDelim, wantPos, wantNote := false, false, false
			for {
				lowSpec := strings.ToLower(spec)
				if strings.HasPrefix(lowSpec, `\n `) {
					numMode = "n"
					spec = strings.TrimSpace(spec[3:])
				} else if strings.HasPrefix(lowSpec, `\r `) {
					numMode = "r"
					spec = strings.TrimSpace(spec[3:])
				} else if strings.HasPrefix(lowSpec, `\w `) {
					numMode = "w"
					spec = strings.TrimSpace(spec[3:])
				} else if strings.HasPrefix(lowSpec, `\t `) {
					stripNonDelim = true
					spec = strings.TrimSpace(spec[3:])
				} else if strings.HasPrefix(lowSpec, `\p `) {
					wantPos = true
					spec = strings.TrimSpace(spec[3:])
				} else if strings.HasPrefix(lowSpec, `\f `) {
					wantNote = true
					spec = strings.TrimSpace(spec[3:])
				} else {
					break
				}
			}
			bm := spec
			if wantNote {
				if seq, isFoot, ok := e.lookupBookmarkNote(bm); ok {
					var sec *WordSection
					if pb != nil {
						sec = pb.sec
					}
					rep = e.formatNoteNumber(sec, seq, isFoot)
				}
			} else if numMode != "" {
				if lbl, ok := e.lookupBookmarkLabel(bm, numMode == "w"); ok {
					if numMode == "r" {
						lbl = docxRelativeListLabel(lbl)
					}
					if stripNonDelim {
						lbl = docxStripStyleRefNonDelim(lbl)
					}
					rep = lbl
				}
			}
			if rep == "" && e.doc != nil && len(e.doc.bookmarkTexts) > 0 {
				if v, ok := e.doc.bookmarkTexts[bm]; ok {
					rep = v
				} else {
					for k, v := range e.doc.bookmarkTexts {
						if strings.EqualFold(k, bm) {
							rep = v
							break
						}
					}
				}
			}
			if wantPos {
				if loc, ok := e.lookupBookmark(bm); ok {
					posTxt := relPosLabel(loc.page, loc.top)
					if rep != "" {
						rep = rep + " " + posTxt
					} else {
						rep = posTxt
					}
				}
			}
			if strings.ContainsRune(rep, '{') {
				rep, _ = e.resolveDynamicTextTokenAtDepth(rep, pb, pageNum, totalPages, secPages, fieldFmt, refY, depth+1, seen)
			}
			delete(seen, key)
		}
		rep = docxFormatFieldText(rep, fieldFmt)
		text = text[:idx] + rep + text[endIdx+1:]
		pos = idx + len(rep)
		changed = true
	}
	for pos := 0; pos < len(text); {
		rel := strings.Index(text[pos:], docxFieldNoteRefPrefix)
		if rel < 0 {
			break
		}
		idx := pos + rel
		endIdx := docxFindMatchingBrace(text, idx)
		if endIdx < 0 {
			break
		}
		spec := strings.TrimSpace(text[idx+len(docxFieldNoteRefPrefix) : endIdx])
		wantPos := false
		for {
			lowSpec := strings.ToLower(spec)
			if strings.HasPrefix(lowSpec, `\f `) {
				spec = strings.TrimSpace(spec[3:])
			} else if strings.HasPrefix(lowSpec, `\p `) {
				wantPos = true
				spec = strings.TrimSpace(spec[3:])
			} else {
				break
			}
		}
		bm := spec
		rep := ""
		if seq, isFoot, ok := e.lookupBookmarkNote(bm); ok {
			var sec *WordSection
			if pb != nil {
				sec = pb.sec
			}
			rep = e.formatNoteNumber(sec, seq, isFoot)
			if wantPos {
				if loc, lok := e.lookupBookmark(bm); lok {
					rep = rep + " " + relPosLabel(loc.page, loc.top)
				}
			}
		}
		rep = docxFormatFieldText(rep, fieldFmt)
		text = text[:idx] + rep + text[endIdx+1:]
		pos = idx + len(rep)
		changed = true
	}
	for pos := 0; pos < len(text); {
		rel := strings.Index(text[pos:], docxFieldDocVarPrefix)
		if rel < 0 {
			break
		}
		idx := pos + rel
		endIdx := docxFindMatchingBrace(text, idx)
		if endIdx < 0 {
			break
		}
		spec := strings.TrimSpace(text[idx+len(docxFieldDocVarPrefix) : endIdx])
		fp := docxParseFieldInstruction("DOCVARIABLE " + spec)
		rep := ""
		if e.doc != nil && e.doc.DocVars != nil && len(fp.args) > 0 {
			vn := strings.TrimSpace(strings.Join(fp.args, " "))
			if v, ok := e.doc.DocVars[vn]; ok {
				rep = v
			} else {
				for k, v := range e.doc.DocVars {
					if strings.EqualFold(strings.TrimSpace(k), vn) {
						rep = v
						break
					}
				}
			}
		}
		if sw := fp.switches[`\*`]; sw != "" {
			rep = docxApplyFieldFormat(rep, sw)
		}
		rep = docxApplyFieldFormat(rep, fieldFmt)
		text = text[:idx] + rep + text[endIdx+1:]
		pos = idx + len(rep)
		changed = true
	}
	for pos := 0; pos < len(text); {
		rel := strings.Index(text[pos:], docxFieldDocPropPrefix)
		if rel < 0 {
			break
		}
		idx := pos + rel
		endIdx := docxFindMatchingBrace(text, idx)
		if endIdx < 0 {
			break
		}
		spec := strings.TrimSpace(text[idx+len(docxFieldDocPropPrefix) : endIdx])
		fp := docxParseFieldInstruction("DOCPROPERTY " + spec)
		rep := ""
		if e.doc != nil && len(fp.args) > 0 {
			if v, ok := docxEvalDocProperty(e.doc.Properties, strings.Join(fp.args, " ")); ok {
				rep = v
			}
		}
		if sw := fp.switches[`\*`]; sw != "" {
			rep = docxApplyFieldFormat(rep, sw)
		}
		rep = docxApplyFieldFormat(rep, fieldFmt)
		text = text[:idx] + rep + text[endIdx+1:]
		pos = idx + len(rep)
		changed = true
	}
	return text, changed
}

// lookupBookmarkNote 按精确或大小写不敏感名查询书签关联的脚注或尾注序号及类型
// 入参: name 书签名称
// 返回: int 1基注释序号, bool 是否为脚注（false表示尾注）, bool 是否命中
func (e *docxLayoutEngine) lookupBookmarkNote(name string) (int, bool, bool) {
	if len(e.bookmarkNoteSeq) == 0 {
		return 0, true, false
	}
	if seq, ok := e.bookmarkNoteSeq[name]; ok && seq > 0 {
		isFoot, hasFlag := e.bookmarkNoteIsFoot[name]
		if !hasFlag {
			isFoot = true
		}
		return seq, isFoot, true
	}
	for k, seq := range e.bookmarkNoteSeq {
		if strings.EqualFold(k, name) && seq > 0 {
			isFoot, hasFlag := e.bookmarkNoteIsFoot[k]
			if !hasFlag {
				isFoot = true
			}
			return seq, isFoot, true
		}
	}
	return 0, true, false
}

// lookupBookmarkLabel 查询书签所在段落的列表编号标签
// 入参: name 书签名称, full 是否返回完整上下文编号
// 返回: string 编号标签文本, bool 是否命中
func (e *docxLayoutEngine) lookupBookmarkLabel(name string, full bool) (string, bool) {
	m := e.bookmarkListLabel
	if full && len(e.bookmarkFullLabel) > 0 {
		m = e.bookmarkFullLabel
	}
	if v, ok := m[name]; ok && v != "" {
		return v, true
	}
	for k, v := range m {
		if strings.EqualFold(k, name) && v != "" {
			return v, true
		}
	}
	return "", false
}

// displayPageNumber 按当前节的pgNumType起始页码与跨节连续页码规则计算逻辑显示页码
// 入参: pb 页面构建器, absPageNum 绝对物理页码（1基）
// 返回: int 逻辑显示页码
func (e *docxLayoutEngine) displayPageNumber(pb *docxPageBuilder, absPageNum int) int {
	if pb == nil {
		return absPageNum
	}
	if pb.dispPageNum > 0 {
		return pb.dispPageNum
	}
	if pb.sec != nil && pb.sec.HasPageNumStart {
		return pb.sec.PageNumStart + pb.pageInSec
	}
	return absPageNum
}

// lookupBookmark 按精确名或大小写不敏感名查询书签落页坐标
// 入参: name 书签名称
// 返回: docxBookmarkLoc 书签落页位置, bool 是否找到
func (e *docxLayoutEngine) lookupBookmark(name string) (docxBookmarkLoc, bool) {
	if loc, ok := e.bookmarkLocs[name]; ok {
		return loc, true
	}
	low := strings.ToLower(strings.TrimSpace(name))
	for k, v := range e.bookmarkLocs {
		if strings.ToLower(k) == low {
			return v, true
		}
	}
	return docxBookmarkLoc{}, false
}

// lookupStyleRefFull 按Word规范查找匹配段落或字符样式的文本、编号或相对位置（支持\l/\n/\r/\w/\t/\p及前向未命中向后回退）
// 入参: styleName 目标样式名或标题级别数字, pageIdx 当前0基页索引, refY 当前引用纵坐标pt, reverse 是否逆序查找, numMode 编号模式(""/n/r/w), stripNonDelim 是否过滤非分隔符, wantPos 是否输出相对位置
// 返回: string 命中的样式引用文本
func (e *docxLayoutEngine) lookupStyleRefFull(styleName string, pageIdx int, refY float64, reverse bool, numMode string, stripNonDelim, wantPos bool) string {
	trimmed := strings.TrimSpace(styleName)
	if lvl, err := strconv.Atoi(trimmed); err == nil && lvl >= 1 && lvl <= 9 {
		trimmed = "Heading" + strconv.Itoa(lvl)
	}
	want := strings.ToLower(strings.ReplaceAll(trimmed, " ", ""))
	if want == "" {
		return ""
	}
	keys := map[string]bool{want: true}
	if strings.HasPrefix(want, "heading") && len(want) == 8 && want[7] >= '1' && want[7] <= '9' {
		keys["标题"+want[7:8]] = true
	} else if strings.HasPrefix(want, "标题") {
		num := strings.TrimPrefix(want, "标题")
		if len(num) == 1 && num[0] >= '1' && num[0] <= '9' {
			keys["heading"+num] = true
		}
	}
	for _, a := range e.styleAliases[want] {
		keys[a] = true
	}
	formatRec := func(rec docxStyleRefRec) string {
		if wantPos {
			isAbove := rec.page < pageIdx || (rec.page == pageIdx && refY >= 0 && rec.top <= refY)
			isZH := e.doc != nil && strings.HasPrefix(strings.ToLower(strings.TrimSpace(e.doc.Properties.Language)), "zh")
			if isAbove {
				if isZH {
					return "上文"
				}
				return "above"
			}
			if isZH {
				return "下文"
			}
			return "below"
		}
		if numMode == "" {
			return rec.text
		}
		num := strings.TrimSpace(rec.listLabel)
		if numMode == "w" && strings.TrimSpace(rec.fullLabel) != "" {
			num = strings.TrimSpace(rec.fullLabel)
		}
		if num == "" {
			fields := strings.Fields(rec.text)
			if len(fields) > 0 {
				num = fields[0]
			}
		}
		if numMode == "r" {
			num = docxRelativeListLabel(num)
		}
		if stripNonDelim {
			return docxStripStyleRefNonDelim(num)
		}
		return num
	}
	if refY >= 0 {
		var bestAbove docxStyleRefRec
		hasAbove := false
		for _, rec := range e.styleRefs {
			if !keys[rec.styleKey] {
				continue
			}
			if rec.page < pageIdx || (rec.page == pageIdx && rec.top <= refY+1.0) {
				bestAbove = rec
				hasAbove = true
			}
		}
		if hasAbove {
			return formatRec(bestAbove)
		}
		for _, rec := range e.styleRefs {
			if !keys[rec.styleKey] {
				continue
			}
			if (rec.page == pageIdx && rec.top > refY+1.0) || rec.page > pageIdx {
				return formatRec(rec)
			}
		}
		return ""
	}
	if reverse {
		for i := len(e.styleRefs) - 1; i >= 0; i-- {
			rec := e.styleRefs[i]
			if rec.page == pageIdx && keys[rec.styleKey] {
				return formatRec(rec)
			}
		}
	} else {
		for _, rec := range e.styleRefs {
			if rec.page == pageIdx && keys[rec.styleKey] {
				return formatRec(rec)
			}
		}
	}
	var bestRec docxStyleRefRec
	hasBest := false
	for _, rec := range e.styleRefs {
		if rec.page > pageIdx {
			break
		}
		if keys[rec.styleKey] {
			bestRec = rec
			hasBest = true
		}
	}
	if hasBest {
		return formatRec(bestRec)
	}
	for _, rec := range e.styleRefs {
		if rec.page > pageIdx && keys[rec.styleKey] {
			return formatRec(rec)
		}
	}
	return ""
}

// currentTime 返回排版引擎当前使用的确定性基准时间
// 返回: time.Time 基准时间
func (e *docxLayoutEngine) currentTime() time.Time {
	if e != nil && e.nowFn != nil {
		return e.nowFn()
	}
	return time.Now()
}

// resolveFieldInstrDynamic 完整求值动态令牌或FieldInstr域指令（支持\#数字图片、多\*开关、确定性时钟与缓存保留）
// 入参: text 原始显示文本, instr 域指令文本, pb 所属页面构建器, pageNum 绝对页码（1基）, totalPages 全文档总页数, secPages 当前节总页数, fieldFmt 域格式开关, refY 当前引用纵坐标pt, depth 当前递归深度, seen 活跃防环键集合, tblCtx 可选表格网格上下文, dirty 是否强制更新缓存
// 返回: string 求值后的文本, bool 是否发生替换
func (e *docxLayoutEngine) resolveFieldInstrDynamic(text, instr string, pb *docxPageBuilder, pageNum, totalPages, secPages int, fieldFmt string, refY float64, depth int, seen map[string]bool, tblCtx *docxFormulaGridCtx, dirty bool) (string, bool) {
	const maxDynamicFieldDepth = 16
	if depth >= maxDynamicFieldDepth {
		return text, false
	}
	if seen == nil {
		seen = make(map[string]bool)
	}
	norm := docxNormalizeDynamicFieldExpr(strings.TrimSpace(instr))
	var fp docxFieldParsed
	numPic := ""
	fmtSw := fieldFmt
	if norm != "" {
		fp = docxParseFieldInstruction(norm)
		numPic = fp.switches[`\#`]
		if fp.switches[`\*`] != "" && (fmtSw == "" || strings.ContainsRune(fp.switches[`\*`], '|')) {
			fmtSw = fp.switches[`\*`]
		}
	}
	if nt, ok := e.resolveDynamicTextTokenWithNumPicAtDepth(text, pb, pageNum, totalPages, secPages, fmtSw, numPic, refY, depth, seen, tblCtx); ok {
		return nt, true
	}
	if norm == "" {
		return text, false
	}
	switch fp.cmd {
	case "PAGE":
		return e.resolveDynamicTextTokenWithNumPicAtDepth(docxFieldPageToken, pb, pageNum, totalPages, secPages, fmtSw, numPic, refY, depth+1, seen, tblCtx)
	case "NUMPAGES":
		return e.resolveDynamicTextTokenWithNumPicAtDepth(docxFieldNumPagesToken, pb, pageNum, totalPages, secPages, fmtSw, numPic, refY, depth+1, seen, tblCtx)
	case "NUMWORDS":
		return e.resolveDynamicTextTokenWithNumPicAtDepth(docxFieldNumWordsToken, pb, pageNum, totalPages, secPages, fmtSw, numPic, refY, depth+1, seen, tblCtx)
	case "NUMCHARS":
		return e.resolveDynamicTextTokenWithNumPicAtDepth(docxFieldNumCharsToken, pb, pageNum, totalPages, secPages, fmtSw, numPic, refY, depth+1, seen, tblCtx)
	case "SECTIONPAGES":
		return e.resolveDynamicTextTokenWithNumPicAtDepth(docxFieldSectionPagesToken, pb, pageNum, totalPages, secPages, fmtSw, numPic, refY, depth+1, seen, tblCtx)
	case "SECTION":
		return e.resolveDynamicTextTokenWithNumPicAtDepth(docxFieldSectionToken, pb, pageNum, totalPages, secPages, fmtSw, numPic, refY, depth+1, seen, tblCtx)
	case "PAGEREF":
		if len(fp.args) > 0 {
			if _, ok := e.lookupBookmark(fp.args[0]); !ok {
				if !dirty && text != "" && !docxIsDynamicFieldToken(text) {
					return text, false
				}
				return "Error! Bookmark not defined.", true
			}
			prefix := ""
			if _, ok := fp.switches[`\p`]; ok {
				prefix = `\p `
			}
			return e.resolveDynamicTextTokenWithNumPicAtDepth(docxFieldPageRefPrefix+prefix+fp.args[0]+docxFieldTokenSuffix, pb, pageNum, totalPages, secPages, fmtSw, numPic, refY, depth+1, seen, tblCtx)
		}
	case "SEQ":
		if len(fp.args) > 0 {
			seqName := strings.ToLower(strings.TrimSpace(fp.args[0]))
			if len(fp.args) >= 2 && e.seqBookmarkVal != nil {
				bmKey := strings.ToLower(strings.TrimSpace(fp.args[1]))
				if bmMap := e.seqBookmarkVal[seqName]; bmMap != nil {
					if v, ok := bmMap[bmKey]; ok {
						if _, hide := fp.switches[`\h`]; hide {
							return "", true
						}
						return docxFormatFieldNumberWithPic(v, numPic, fmtSw, ""), true
					}
				}
			}
			if _, isRepeat := fp.switches[`\c`]; isRepeat {
				if pb != nil && e.seqPageSnap != nil {
					for pIdx := pb.index; pIdx >= 0; pIdx-- {
						if snap := e.seqPageSnap[pIdx]; snap != nil {
							if v, ok := snap[seqName]; ok {
								if _, hide := fp.switches[`\h`]; hide {
									return "", true
								}
								return docxFormatFieldNumberWithPic(v, numPic, fmtSw, ""), true
							}
						}
					}
				}
				if e.seqRuntimeCounters != nil {
					if v, ok := e.seqRuntimeCounters[seqName]; ok {
						if _, hide := fp.switches[`\h`]; hide {
							return "", true
						}
						return docxFormatFieldNumberWithPic(v, numPic, fmtSw, ""), true
					}
				}
			}
		}
	case "STYLEREF":
		if len(fp.args) > 0 {
			styleName := strings.TrimSpace(strings.Join(fp.args, " "))
			if lvl, err := strconv.Atoi(styleName); err == nil && lvl >= 1 && lvl <= 9 {
				styleName = "Heading" + strconv.Itoa(lvl)
			}
			var flags strings.Builder
			for _, sw := range []string{`\l`, `\n`, `\r`, `\w`, `\t`, `\p`} {
				if _, ok := fp.switches[sw]; ok {
					flags.WriteString(sw)
					flags.WriteByte(' ')
				}
			}
			return e.resolveDynamicTextTokenAtDepth(docxFieldStyleRefPrefix+flags.String()+styleName+docxFieldTokenSuffix, pb, pageNum, totalPages, secPages, fmtSw, refY, depth+1, seen)
		}
	case "REF":
		if len(fp.args) > 0 {
			var flags strings.Builder
			for _, sw := range []string{`\n`, `\r`, `\w`, `\t`, `\p`, `\f`} {
				if _, ok := fp.switches[sw]; ok {
					flags.WriteString(sw)
					flags.WriteByte(' ')
				}
			}
			return e.resolveDynamicTextTokenAtDepth(docxFieldRefPrefix+flags.String()+fp.args[0]+docxFieldTokenSuffix, pb, pageNum, totalPages, secPages, fmtSw, refY, depth+1, seen)
		}
	case "NOTEREF":
		if len(fp.args) > 0 {
			var flags strings.Builder
			for _, sw := range []string{`\f`, `\p`} {
				if _, ok := fp.switches[sw]; ok {
					flags.WriteString(sw)
					flags.WriteByte(' ')
				}
			}
			return e.resolveDynamicTextTokenAtDepth(docxFieldNoteRefPrefix+flags.String()+fp.args[0]+docxFieldTokenSuffix, pb, pageNum, totalPages, secPages, fmtSw, refY, depth+1, seen)
		}
	case "IF":
		return e.resolveDynamicTextTokenWithGridAtDepth(docxFieldIfPagePrefix+norm+docxFieldTokenSuffix, pb, pageNum, totalPages, secPages, fmtSw, refY, depth+1, seen, tblCtx)
	case "COMPARE":
		if res, ok := e.resolveDynamicTextTokenWithGridAtDepth(docxFieldComparePrefix+norm+docxFieldTokenSuffix, pb, pageNum, totalPages, secPages, fmtSw, refY, depth+1, seen, tblCtx); ok && (res != "" || text == "" || docxIsDynamicFieldToken(text)) {
			return res, true
		}
	case "QUOTE":
		qExpr := norm
		if strings.ContainsRune(qExpr, '{') {
			var expanded strings.Builder
			inQ := false
			for bi := 0; bi < len(qExpr); {
				ch := qExpr[bi]
				if ch == '\\' && inQ && bi+1 < len(qExpr) && (qExpr[bi+1] == '"' || qExpr[bi+1] == '\\') {
					expanded.WriteByte(ch)
					expanded.WriteByte(qExpr[bi+1])
					bi += 2
					continue
				}
				if ch == '"' {
					inQ = !inQ
					expanded.WriteByte(ch)
					bi++
					continue
				}
				if ch == '{' {
					if endB := docxFindMatchingBrace(qExpr, bi); endB > bi {
						tok := qExpr[bi : endB+1]
						val, ok := e.resolveDynamicTextTokenWithGridAtDepth(tok, pb, pageNum, totalPages, secPages, "", refY, depth+1, seen, tblCtx)
						if !ok {
							inner := strings.TrimSpace(qExpr[bi+1 : endB])
							val, ok = e.resolveFieldInstrDynamic("", inner, pb, pageNum, totalPages, secPages, "", refY, depth+1, seen, tblCtx, true)
						}
						if ok {
							if !inQ {
								expanded.WriteByte('"')
							}
							for vi := 0; vi < len(val); vi++ {
								if val[vi] == '\\' || val[vi] == '"' {
									expanded.WriteByte('\\')
								}
								expanded.WriteByte(val[vi])
							}
							if !inQ {
								expanded.WriteByte('"')
							}
							bi = endB + 1
							continue
						}
					}
				}
				expanded.WriteByte(ch)
				bi++
			}
			return docxEvalQuoteField(docxParseFieldInstruction(expanded.String())), true
		}
		return docxEvalQuoteField(fp), true
	case "AUTOTEXT":
		if e.doc != nil && len(fp.args) > 0 {
			if v, ok := docxLookupAutoText(e.doc.Glossary, strings.Join(fp.args, " ")); ok {
				if strings.ContainsRune(v, '{') {
					v, _ = e.resolveDynamicTextTokenWithGridAtDepth(v, pb, pageNum, totalPages, secPages, "", refY, depth+1, seen, tblCtx)
				}
				return docxApplyFieldFormat(v, fmtSw), true
			}
		}
	case "INCLUDETEXT":
		if e.doc != nil && e.doc.ExternalIncludeFunc != nil && len(fp.args) > 0 {
			target := strings.TrimSpace(fp.args[0])
			bm := ""
			if len(fp.args) >= 2 {
				bm = strings.TrimSpace(fp.args[1])
			}
			if data, err := e.doc.ExternalIncludeFunc("text", target, bm); err == nil {
				return docxApplyFieldFormat(string(data), fmtSw), true
			}
		}
	case "DOCPROPERTY":
		if e.doc != nil && len(fp.args) > 0 {
			if v, ok := docxEvalDocProperty(e.doc.Properties, strings.Join(fp.args, " ")); ok {
				return docxApplyFieldFormat(v, fmtSw), true
			}
		}
	case "DOCVARIABLE":
		if e.doc != nil && e.doc.DocVars != nil && len(fp.args) > 0 {
			vn := strings.TrimSpace(strings.Join(fp.args, " "))
			if v, ok := e.doc.DocVars[vn]; ok {
				return docxApplyFieldFormat(v, fmtSw), true
			}
			for k, v := range e.doc.DocVars {
				if strings.EqualFold(strings.TrimSpace(k), vn) {
					return docxApplyFieldFormat(v, fmtSw), true
				}
			}
		}
	case "DATE":
		forceUpdate := dirty || text == "" || (e.doc != nil && e.doc.UpdateFieldsOnOpen)
		if !forceUpdate {
			return text, false
		}
		return docxApplyFieldFormat(docxFormatDateFieldAt(e.currentTime(), "", fp.switches[`\@`], false), fmtSw), true
	case "TIME":
		forceUpdate := dirty || text == "" || (e.doc != nil && e.doc.UpdateFieldsOnOpen)
		if !forceUpdate {
			return text, false
		}
		return docxApplyFieldFormat(docxFormatDateFieldAt(e.currentTime(), "", fp.switches[`\@`], true), fmtSw), true
	case "REVNUM":
		if e.doc != nil {
			rev := strings.TrimSpace(e.doc.Properties.Revision)
			if rev == "" {
				rev = "1"
			}
			if n, err := strconv.Atoi(rev); err == nil {
				return docxFormatFieldNumberWithPic(n, numPic, fmtSw, ""), true
			}
			return docxApplyFieldFormat(rev, fmtSw), true
		}
	case "=":
		if len(fp.args) > 0 {
			resolvedExpr, _ := e.resolveDynamicTextTokenWithGridAtDepth(fp.args[0], pb, pageNum, totalPages, secPages, "", refY, depth+1, seen, tblCtx)
			vars := make(map[string]float64)
			if e.doc != nil {
				for k, v := range e.doc.DocVars {
					if num, ok := docxExtractCellNumeric(v); ok {
						vars[strings.ToLower(strings.TrimSpace(k))] = num
					}
				}
				for k, v := range e.doc.bookmarkTexts {
					if num, ok := docxExtractCellNumeric(v); ok {
						vars[strings.ToLower(strings.TrimSpace(k))] = num
					}
				}
			}
			var grid [][]string
			curR, curC := 0, 0
			if tblCtx != nil {
				grid = tblCtx.grid
				curR = tblCtx.row
				curC = tblCtx.col
			}
			if val, ok := docxEvalTableFormulaExprWithGrids(resolvedExpr, grid, curR, curC, vars, e.bmGrids); ok {
				return docxFormatFormulaResult(val, numPic, fmtSw), true
			}
			if val, ok := docxEvalSimpleArith(resolvedExpr); ok {
				return docxFormatFormulaResult(val, numPic, fmtSw), true
			}
		}
	}
	return text, false
}

// rebuildDynamicSceneText 在动态域文本变化后保留原CharSpacing、CharScaleX、OpenType、RTL与多字槽字体重建SceneText
// 入参: t 原SceneText指针, rec 动态域元数据, newText 新求值文本
// 返回: *SceneText 重建后的SceneText指针
func (e *docxLayoutEngine) rebuildDynamicSceneText(t *SceneText, rec docxDynamicTextRec, newText string) *SceneText {
	scaleX := t.CharScaleX
	if scaleX <= 0 {
		scaleX = 1.0
	}
	hasSlotFonts := rec.runFontASCII != "" || rec.runFontHighANSI != "" || rec.runFontEastAsia != "" || rec.runFontCS != ""
	var glyphs []SceneGlyph
	curX := 0.0
	seenBase := false
	useRTL := rec.runRTL || containsRTLRune(newText)
	if hasSlotFonts {
		asciiF := rec.runFontASCII
		if asciiF == "" {
			asciiF = t.FontFamily
		}
		hAnsiF := rec.runFontHighANSI
		if hAnsiF == "" {
			hAnsiF = asciiF
		}
		eaF := rec.runFontEastAsia
		if eaF == "" {
			eaF = asciiF
		}
		csF := rec.runFontCS
		if csF == "" {
			csF = asciiF
		}
		segs := docxSplitTextBySlots(newText, asciiF, hAnsiF, eaF, csF, "")
		if len(segs) == 0 {
			segs = []docxSlotSegment{{Text: newText, Family: t.FontFamily}}
		}
		for _, sg := range segs {
			fam := sg.Family
			if fam == "" {
				fam = t.FontFamily
			}
			pgl, _ := e.fonts.measureRunesWithOpenTypeOpts(fam, t.Weight, t.Bold, t.Italic, t.FontSize, sg.Text, useRTL, t.OpenType, t.Lang, true)
			for _, pg := range pgl {
				isMark := pg.Advance == 0 && isCombiningMarkRune(pg.Rune)
				if !isMark {
					if seenBase {
						curX += t.CharSpacing
					}
					seenBase = true
				}
				scG := buildSceneGlyph(e.fonts, pg, 0, fam, t.Bold, t.Italic)
				scG.X = curX / scaleX
				glyphs = append(glyphs, scG)
				curX += pg.Advance * scaleX
			}
		}
	} else {
		pgl, _ := e.fonts.measureRunesWithOpenTypeOpts(t.FontFamily, t.Weight, t.Bold, t.Italic, t.FontSize, newText, useRTL, t.OpenType, t.Lang, true)
		glyphs = e.allocSceneGlyphs(len(pgl))
		for gi, pg := range pgl {
			isMark := pg.Advance == 0 && isCombiningMarkRune(pg.Rune)
			if !isMark {
				if seenBase {
					curX += t.CharSpacing
				}
				seenBase = true
			}
			scG := buildSceneGlyph(e.fonts, pg, 0, t.FontFamily, t.Bold, t.Italic)
			scG.X = curX / scaleX
			glyphs[gi] = scG
			curX += pg.Advance * scaleX
		}
	}
	rebuilt := e.allocSceneText()
	*rebuilt = *t
	rebuilt.Text = newText
	rebuilt.Width = math.Max(0, curX)
	rebuilt.Glyphs = glyphs
	return rebuilt
}

// resolvePageFieldsAndLinks 扫描页面全层与浮动文本框内已登记的动态域并回填、精准右/中/小数点贴齐复合制表段与前导点线
// 入参: pb 页面构建器, pageNum 绝对页码（1基）, totalPages 全文档总页数, secPages 当前节总页数
func (e *docxLayoutEngine) resolvePageFieldsAndLinks(pb *docxPageBuilder, pageNum, totalPages, secPages int) {
	fixElems := func(elems *[]SceneElement) {
		slice := *elems
		type rowUpdate struct {
			baseline float64
			lineL    float64
			lineR    float64
			align    string
		}
		changedOldW := make(map[int]float64)
		var pendingRows []rowUpdate
		seenRow := make(map[string]bool)
		dirtySegs := make([]*docxTabSegmentState, 0)
		seenSeg := make(map[*docxTabSegmentState]bool)
		oldPos := make(map[*SceneText]float64)
		for i := range slice {
			if slice[i].Kind != SceneElementText || slice[i].Text == nil {
				continue
			}
			t := slice[i].Text
			rec, isDyn := pb.dynamicTexts[t]
			if !isDyn && e.allDynamicTexts != nil {
				rec, isDyn = e.allDynamicTexts[t]
			}
			if !isDyn || rec.fieldLocked {
				continue
			}
			var tblCtx *docxFormulaGridCtx
			if rec.tableID != "" && e.tableGrids != nil {
				if grid, okG := e.tableGrids[rec.tableID]; okG {
					tblCtx = &docxFormulaGridCtx{grid: grid, row: rec.tableRow, col: rec.tableCol}
				}
			}
			newText, changed := e.resolveFieldInstrDynamic(t.Text, rec.fieldInstr, pb, pageNum, totalPages, secPages, rec.fieldFmt, rec.refY, 0, nil, tblCtx, rec.fieldDirty)
			if !changed || newText == t.Text {
				continue
			}
			oldX, oldW := t.X, t.Width
			rebuilt := e.rebuildDynamicSceneText(t, rec, newText)
			slice[i].Text = rebuilt
			if rec.tabSeg != nil {
				seg := rec.tabSeg
				for mi := range seg.members {
					if seg.members[mi] == t {
						oldPos[rebuilt] = oldX
						seg.members[mi] = rebuilt
					}
				}
				if !seenSeg[seg] {
					seenSeg[seg] = true
					dirtySegs = append(dirtySegs, seg)
				}
				continue
			}
			if rec.hasTabAnchor {
				if rec.tabAlign == "right" {
					rebuilt.X = rec.tabTargetX - rebuilt.Width
				} else if rec.tabAlign == "center" {
					rebuilt.X = rec.tabTargetX - rebuilt.Width*0.5
				}
				if t.LinkURI != "" {
					for li := range pb.links {
						if pb.links[li].URI == t.LinkURI && math.Abs(pb.links[li].Bounds.Min.X-oldX) < 2.5 && math.Abs(pb.links[li].Bounds.Min.Y-t.Y) < 4.0 {
							pb.links[li].Bounds = gfxgo.RectXYWH(rebuilt.X, rebuilt.Y, rebuilt.Width, rebuilt.Height)
						}
					}
				}
				if rec.tabLeader != "" && rec.tabLeader != "none" {
					leaders := docxBuildTabLeaderElements(e.fonts, rec.tabLeader, rec.tabStartX, rebuilt.X, t.Baseline, rec.leaderFontSize, rec.leaderColor)
					leaderIdx := -1
					if rec.leaderText != nil || rec.leaderPath != nil {
						for li := range slice {
							if (rec.leaderText != nil && slice[li].Kind == SceneElementText && slice[li].Text == rec.leaderText) ||
								(rec.leaderPath != nil && slice[li].Kind == SceneElementPath && slice[li].Path == rec.leaderPath) {
								leaderIdx = li
								break
							}
						}
					} else if rec.leaderElemIdx >= 0 && rec.leaderElemIdx < len(slice) {
						leaderIdx = rec.leaderElemIdx
					}
					if leaderIdx >= 0 {
						if len(leaders) > 0 {
							slice[leaderIdx] = leaders[0]
						} else {
							slice[leaderIdx] = SceneElement{}
						}
					} else if len(leaders) > 0 {
						slice = append(slice, leaders...)
					}
				}
				continue
			}
			if math.Abs(rebuilt.Width-oldW) > 0.5 || e.hasDynamicPageRef {
				if rec.dynKey != "" {
					if e.resolvedDynFieldTexts == nil {
						e.resolvedDynFieldTexts = make(map[string]string)
					}
					if prev, exists := e.resolvedDynFieldTexts[rec.dynKey]; !exists || prev != newText {
						e.resolvedDynFieldTexts[rec.dynKey] = newText
						if e.hasDynamicPageRef && math.Abs(rebuilt.Width-oldW) > 0.5 && e.convergePass+1 < docxMaxConvergeRounds {
							e.needConverge = true
						}
					}
				}
				if math.Abs(rebuilt.Width-oldW) > 0.5 {
					changedOldW[i] = oldW
					align := rec.lineAlign
					if align == "" {
						align = pb.lineAlignByY[int(math.Round(t.Baseline*2.0))]
					}
					lineL, lineR := rec.lineAvailL, rec.lineAvailR
					if lineR <= lineL {
						lineL, lineR = e.pageContentX(pb)
					}
					rk := fmt.Sprintf("%d:%d:%d", int(math.Round(t.Baseline*2.0)), int(math.Round(lineL*2.0)), int(math.Round(lineR*2.0)))
					if !seenRow[rk] {
						seenRow[rk] = true
						pendingRows = append(pendingRows, rowUpdate{baseline: t.Baseline, lineL: lineL, lineR: lineR, align: align})
					}
				}
			}
		}
		for _, seg := range dirtySegs {
			if len(seg.members) == 0 {
				continue
			}
			segW := 0.0
			for mi, mt := range seg.members {
				if mt == nil {
					continue
				}
				if mi > 0 && mi < len(seg.gaps) {
					segW += seg.gaps[mi]
				}
				segW += mt.Width
			}
			newStartX := seg.members[0].X
			switch seg.align {
			case "right":
				newStartX = seg.targetX - segW
			case "center":
				newStartX = seg.targetX - segW*0.5
			case "decimal":
				decW := segW
				acc := 0.0
				foundDec := false
				docLang := ""
				if e.doc != nil {
					docLang = e.doc.Properties.Language
					if docLang == "" {
						docLang = e.doc.ThemeFontLang
					}
				}
				decSep := docxDecimalSepForLocale(docLang)
				for mi, mt := range seg.members {
					if mt == nil {
						continue
					}
					if mi > 0 && mi < len(seg.gaps) {
						acc += seg.gaps[mi]
					}
					if dot := strings.IndexByte(mt.Text, decSep); dot >= 0 {
						pw := e.fonts.measureText(mt.FontFamily, mt.Bold, mt.Italic, mt.FontSize, mt.Text[:dot])
						decW = acc + pw
						foundDec = true
						break
					}
					acc += mt.Width
				}
				if foundDec {
					newStartX = seg.targetX - decW
				} else {
					newStartX = seg.targetX - segW
				}
			}
			placeX := newStartX
			for mi, mt := range seg.members {
				if mt == nil {
					continue
				}
				if mi > 0 && mi < len(seg.gaps) {
					placeX += seg.gaps[mi]
				}
				origX := mt.X
				if ox, ok := oldPos[mt]; ok {
					origX = ox
				}
				mt.X = placeX
				if mt.LinkURI != "" {
					for li := range pb.links {
						if pb.links[li].URI == mt.LinkURI && math.Abs(pb.links[li].Bounds.Min.X-origX) < 2.5 && math.Abs(pb.links[li].Bounds.Min.Y-mt.Y) < 4.0 {
							pb.links[li].Bounds = gfxgo.RectXYWH(mt.X, mt.Y, mt.Width, mt.Height)
						}
					}
				}
				placeX += mt.Width
			}
			if seg.isTabSeg && seg.leader != "" && seg.leader != "none" && len(seg.members) > 0 && seg.members[0] != nil {
				baseY := seg.members[0].Baseline
				leaders := docxBuildTabLeaderElements(e.fonts, seg.leader, seg.startX, newStartX, baseY, seg.leaderFontSize, seg.leaderColor)
				leaderIdx := -1
				if seg.leaderText != nil || seg.leaderPath != nil {
					for li := range slice {
						if (seg.leaderText != nil && slice[li].Kind == SceneElementText && slice[li].Text == seg.leaderText) ||
							(seg.leaderPath != nil && slice[li].Kind == SceneElementPath && slice[li].Path == seg.leaderPath) {
							leaderIdx = li
							break
						}
					}
				}
				if leaderIdx >= 0 {
					if len(leaders) > 0 {
						slice[leaderIdx] = leaders[0]
						if leaders[0].Kind == SceneElementText {
							seg.leaderText = leaders[0].Text
							seg.leaderPath = nil
						} else if leaders[0].Kind == SceneElementPath {
							seg.leaderPath = leaders[0].Path
							seg.leaderText = nil
						}
					} else {
						slice[leaderIdx] = SceneElement{}
					}
				} else if len(leaders) > 0 {
					slice = append(slice, leaders...)
				}
			}
		}
		for _, ru := range pendingRows {
			type lineEntry struct {
				idx  int
				orig float64
				gap  float64
			}
			var rowEntries []lineEntry
			for j := range slice {
				if slice[j].Kind != SceneElementText || slice[j].Text == nil {
					continue
				}
				et := slice[j].Text
				if math.Abs(et.Baseline-ru.baseline) > 1.5 {
					continue
				}
				if et.X+et.Width < ru.lineL-4.0 || et.X > ru.lineR+4.0 {
					continue
				}
				rowEntries = append(rowEntries, lineEntry{idx: j, orig: et.X})
			}
			sort.SliceStable(rowEntries, func(a, b int) bool {
				return rowEntries[a].orig < rowEntries[b].orig
			})
			if len(rowEntries) == 0 {
				continue
			}
			for k := 1; k < len(rowEntries); k++ {
				prevIdx := rowEntries[k-1].idx
				prevW := slice[prevIdx].Text.Width
				if ow, ok := changedOldW[prevIdx]; ok {
					prevW = ow
				}
				g := rowEntries[k].orig - (rowEntries[k-1].orig + prevW)
				if g < 0 {
					g = 0
				}
				rowEntries[k].gap = g
			}
			firstOrigX := rowEntries[0].orig
			curX := firstOrigX
			for k := range rowEntries {
				if k > 0 {
					curX += rowEntries[k].gap
				}
				curX += slice[rowEntries[k].idx].Text.Width
			}
			newTotalW := curX - firstOrigX
			availW := ru.lineR - ru.lineL
			if availW > 8.0 && newTotalW > availW+0.5 {
				if e.convergePass+1 < docxMaxConvergeRounds {
					e.needConverge = true
				}
				scaleX := availW / newTotalW
				if scaleX < 0.72 {
					scaleX = 0.72
				}
				for k := range rowEntries {
					et := slice[rowEntries[k].idx].Text
					if et.CharScaleX <= 0 {
						et.CharScaleX = 1.0
					}
					et.CharScaleX *= scaleX
					et.Width *= scaleX
					for gi := range et.Glyphs {
						et.Glyphs[gi].X *= scaleX
						et.Glyphs[gi].XOffset *= scaleX
						et.Glyphs[gi].Advance *= scaleX
					}
					rowEntries[k].gap *= scaleX
				}
				newTotalW *= scaleX
			}
			startX := firstOrigX
			switch ru.align {
			case "right":
				startX = ru.lineR - newTotalW
			case "center":
				startX = ru.lineL + (availW-newTotalW)*0.5
			default:
				if startX+newTotalW > ru.lineR+0.5 && newTotalW <= availW+0.5 {
					startX = math.Max(ru.lineL, ru.lineR-newTotalW)
				}
			}
			placeX := startX
			for k := range rowEntries {
				if k > 0 {
					placeX += rowEntries[k].gap
				}
				idx := rowEntries[k].idx
				et := slice[idx].Text
				oldEX := rowEntries[k].orig
				et.X = placeX
				_, wasChanged := changedOldW[idx]
				if et.LinkURI != "" && (math.Abs(placeX-oldEX) > 0.25 || wasChanged) {
					for li := range pb.links {
						if pb.links[li].URI == et.LinkURI && math.Abs(pb.links[li].Bounds.Min.X-oldEX) < 2.5 && math.Abs(pb.links[li].Bounds.Min.Y-et.Y) < 4.0 {
							pb.links[li].Bounds = gfxgo.RectXYWH(et.X, et.Y, et.Width, et.Height)
						}
					}
				}
				placeX += et.Width
			}
		}
		*elems = slice
	}
	if len(pb.dynamicTexts) > 0 || len(e.allDynamicTexts) > 0 {
		fixElems(&pb.bodyElements)
		fixElems(&pb.hfElements)
		fixElems(&pb.bgElements)
		fixElems(&pb.fgElements)
		for k := range pb.bgZFloats {
			fixElems(&pb.bgZFloats[k].elems)
		}
		for k := range pb.fgZFloats {
			fixElems(&pb.fgZFloats[k].elems)
		}
	}
	for i := range pb.links {
		if strings.HasPrefix(pb.links[i].URI, "#") {
			bm := strings.TrimPrefix(pb.links[i].URI, "#")
			if loc, ok := e.lookupBookmark(bm); ok {
				pb.links[i].TargetPage = loc.page
				pb.links[i].TargetY = loc.top
				pb.links[i].URI = ""
			} else {
				pb.links[i].TargetPage = -1
			}
		} else {
			pb.links[i].TargetPage = -1
		}
	}
}

// cloneBlocksWithFieldsExt 克隆块树（含SDT、形状/组合文本框与VML文本框）并将页眉页脚内所有动态域求值为当前页实值
// 入参: blocks 原始块切片, pb 所属页面构建器, pageNum 绝对页码（1基）, totalPages 全文档总页数, secPages 当前节总页数
// 返回: []WordBlock 求值替换后的块切片副本
func (e *docxLayoutEngine) cloneBlocksWithFieldsExt(blocks []WordBlock, pb *docxPageBuilder, pageNum, totalPages, secPages int) []WordBlock {
	var cloneShape func(sh *WordShape) *WordShape
	cloneShape = func(sh *WordShape) *WordShape {
		if sh == nil {
			return nil
		}
		cp := *sh
		if len(sh.Blocks) > 0 {
			cp.Blocks = e.cloneBlocksWithFieldsExt(sh.Blocks, pb, pageNum, totalPages, secPages)
		}
		if len(sh.Children) > 0 {
			cp.Children = make([]*WordShape, len(sh.Children))
			for i, ch := range sh.Children {
				cp.Children[i] = cloneShape(ch)
			}
		}
		return &cp
	}
	var cloneRuns func(runs []WordRun) []WordRun
	cloneRuns = func(runs []WordRun) []WordRun {
		out := make([]WordRun, len(runs))
		for j, r := range runs {
			if r.SDT != nil {
				sc := *r.SDT
				sc.Runs = cloneRuns(r.SDT.Runs)
				r.SDT = &sc
			} else if !r.FieldLocked && (r.Text != "" || r.FieldInstr != "") {
				if nt, ok := e.resolveFieldInstrDynamic(r.Text, r.FieldInstr, pb, pageNum, totalPages, secPages, r.FieldFormat, -1, 0, nil, nil, r.FieldDirty); ok {
					r.Text = nt
					r.FieldInstr = ""
					r.FieldFormat = ""
				}
			}
			if r.Shape != nil {
				r.Shape = cloneShape(r.Shape)
			}
			if r.VML != nil && len(r.VML.textBoxes) > 0 {
				vc := *r.VML
				vc.textBoxes = make(map[string][]WordBlock, len(r.VML.textBoxes))
				for k, tb := range r.VML.textBoxes {
					vc.textBoxes[k] = e.cloneBlocksWithFieldsExt(tb, pb, pageNum, totalPages, secPages)
				}
				r.VML = &vc
			}
			out[j] = r
		}
		return out
	}
	out := make([]WordBlock, len(blocks))
	for i, blk := range blocks {
		out[i].Kind = blk.Kind
		if blk.Paragraph != nil {
			cp := *blk.Paragraph
			cp.Runs = cloneRuns(blk.Paragraph.Runs)
			out[i].Paragraph = &cp
		}
		if blk.Table != nil {
			ct := *blk.Table
			ct.Rows = make([]WordTableRow, len(blk.Table.Rows))
			for ri, row := range blk.Table.Rows {
				row.Cells = make([]WordTableCell, len(blk.Table.Rows[ri].Cells))
				for ci, cell := range blk.Table.Rows[ri].Cells {
					cell.Blocks = e.cloneBlocksWithFieldsExt(cell.Blocks, pb, pageNum, totalPages, secPages)
					row.Cells[ci] = cell
				}
				ct.Rows[ri] = row
			}
			out[i].Table = &ct
		}
		if blk.SDT != nil {
			sc := *blk.SDT
			sc.Blocks = e.cloneBlocksWithFieldsExt(blk.SDT.Blocks, pb, pageNum, totalPages, secPages)
			out[i].SDT = &sc
		}
	}
	return out
}

// renderRevisionBarsForPage 在审阅全显或简单标记模式下为页面含修订文本行绘制左侧页边修订竖线
// 入参: pb 页面构建器指针
func (e *docxLayoutEngine) renderRevisionBarsForPage(pb *docxPageBuilder) {
	if pb == nil || e.doc == nil || len(pb.revBars) == 0 {
		return
	}
	rm := strings.ToLower(strings.TrimSpace(e.doc.RevisionMode))
	if rm != "all" && rm != "simple" {
		return
	}
	bars := append([][2]float64(nil), pb.revBars...)
	sort.Slice(bars, func(i, j int) bool { return bars[i][0] < bars[j][0] })
	merged := make([][2]float64, 0, len(bars))
	for _, b := range bars {
		if len(merged) == 0 || b[0] > merged[len(merged)-1][1]+2.0 {
			merged = append(merged, b)
		} else if b[1] > merged[len(merged)-1][1] {
			merged[len(merged)-1][1] = b[1]
		}
	}
	contentL, _ := e.pageContentX(pb)
	barX := math.Max(12.0, contentL-12.0)
	stroke := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xB5, 0x08, 0x2E)), Width: 1.5, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter}
	for _, b := range merged {
		if b[1] > b[0]+0.5 {
			pb.fgElements = append(pb.fgElements, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:    docxLinePath(barX, b[0], barX, b[1]),
					Stroke:  stroke,
					Matrix:  gfxgo.Identity(),
					Opacity: 1,
				},
			})
		}
	}
}

// renderCommentBalloonsForPage 绘制批注与格式变更审阅边栏气泡、保留超链接、超页高时自动紧凑排布或续列防溢底裁切
// 入参: pb 页面构建器指针
// 返回: float64 右侧新增批注气泡栏总宽度pt
func (e *docxLayoutEngine) renderCommentBalloonsForPage(pb *docxPageBuilder) float64 {
	if pb == nil || e.doc == nil {
		return 0
	}
	rm := strings.ToLower(strings.TrimSpace(e.doc.RevisionMode))
	isBalloonRev := rm == "all" || rm == "simple"
	hasComments := e.doc.ShowComments && len(pb.commentOrder) > 0 && len(e.doc.Comments) > 0
	hasFmtBalloons := isBalloonRev && len(pb.formatBalloons) > 0
	if !hasComments && !hasFmtBalloons {
		return 0
	}
	byID := make(map[int]WordComment, len(e.doc.Comments))
	repliesByParent := make(map[string][]WordComment)
	for _, c := range e.doc.Comments {
		byID[c.ID] = c
		if pp := strings.ToUpper(strings.TrimSpace(c.ParentParaID)); pp != "" {
			repliesByParent[pp] = append(repliesByParent[pp], c)
		}
	}
	const marginAreaW = 156.0
	const padX = 8.0
	cardX := pb.width + padX
	cardW := marginAreaW - padX*2
	type commentCard struct {
		comment WordComment
		effX    float64
		effW    float64
		y       float64
		groupY  float64
		h       float64
		ac      gfxgo.Color
		bgFill  gfxgo.Color
		elems   []SceneElement
		links   []SceneLink
		anchor  *gfxgo.Point
	}
	var cards []commentCard
	rendered := make(map[int]bool)
	var normalizeCommentBlocks func(blks []WordBlock) []WordBlock
	normalizeCommentBlocks = func(blks []WordBlock) []WordBlock {
		cloned := docxCloneBlocks(blks)
		for bi := range cloned {
			if cloned[bi].Paragraph != nil {
				p := cloned[bi].Paragraph
				for ri := range p.Runs {
					r := &p.Runs[ri]
					if r.FontFamily == "" {
						r.FontFamily = "Calibri"
					}
					if r.FontSize <= 0 {
						r.FontSize = 8.5
					}
					if !r.hasExplicitColor && r.Color == (gfxgo.Color{}) {
						r.Color = rgb8Color(40, 44, 52)
					}
				}
			} else if cloned[bi].SDT != nil {
				cloned[bi].SDT.Blocks = normalizeCommentBlocks(cloned[bi].SDT.Blocks)
			}
		}
		return cloned
	}
	collectCard := func(c WordComment, indent float64, anchor *gfxgo.Point, groupY float64) float64 {
		if rendered[c.ID] {
			return groupY
		}
		rendered[c.ID] = true
		ac := docxReviewAuthorColor(c.Author)
		header := c.Author
		if header == "" {
			header = "Comment #" + strconv.Itoa(c.ID)
		}
		if c.Date != "" {
			dShort := c.Date
			if len(dShort) > 10 {
				dShort = dShort[:10]
			}
			header += " · " + dShort
		}
		if c.Done {
			header += " [已解决]"
		}
		effX := cardX + indent
		effW := math.Max(60.0, cardW-indent)
		headerP := &WordParagraph{SpaceAfter: 2.0, Runs: []WordRun{{Text: header, FontFamily: "Calibri", FontSize: 8.0, Bold: true, Color: ac}}}
		cardBlocks := make([]WordBlock, 0, len(c.Blocks)+1)
		cardBlocks = append(cardBlocks, WordBlock{Kind: "paragraph", Paragraph: headerP})
		richBlocks := normalizeCommentBlocks(c.Blocks)
		if !docxBlocksHasRenderableContent(richBlocks) {
			cardBlocks = append(cardBlocks, WordBlock{Kind: "paragraph", Paragraph: &WordParagraph{Runs: []WordRun{{Text: "(空批注)", FontFamily: "Calibri", FontSize: 8.5, Color: rgb8Color(40, 44, 52)}}}})
		} else {
			cardBlocks = append(cardBlocks, richBlocks...)
		}
		if c.Task != nil {
			status := "进行中"
			if c.Task.Completed || c.Task.Progress >= 100 {
				status = "已完成"
			}
			taskSummary := "任务: " + c.Task.Title
			if len(c.Task.AssignedTo) > 0 && c.Task.AssignedTo[0].Author != "" {
				taskSummary += " @" + c.Task.AssignedTo[0].Author
			}
			taskSummary += " [" + status + "]"
			cardBlocks = append(cardBlocks, WordBlock{Kind: "paragraph", Paragraph: &WordParagraph{SpaceBefore: 2.0, Runs: []WordRun{{Text: taskSummary, FontFamily: "Calibri", FontSize: 7.5, Italic: true, Color: rgb8Color(36, 86, 152)}}}})
		}
		if len(c.Reactions) > 0 {
			var rsb strings.Builder
			for ri, rx := range c.Reactions {
				if ri > 0 {
					rsb.WriteString("  ")
				}
				rsb.WriteString(rx.Type)
				if len(rx.Users) > 0 {
					rsb.WriteString("×")
					rsb.WriteString(strconv.Itoa(len(rx.Users)))
				}
			}
			cardBlocks = append(cardBlocks, WordBlock{Kind: "paragraph", Paragraph: &WordParagraph{SpaceBefore: 2.0, Runs: []WordRun{{Text: rsb.String(), FontFamily: "Calibri", FontSize: 7.5, Color: rgb8Color(90, 96, 110)}}}})
		}
		bh, be, bl, _ := e.layoutConstrainedBlocks(cardBlocks, effW-10.0, "", 0, 0)
		cardH := math.Max(26.0, bh+10.0)
		bgFill := rgb8Color(255, 252, 235)
		if c.Done {
			bgFill = rgb8Color(238, 244, 240)
		}
		desiredY := math.Max(18.0, pb.minY)
		if anchor != nil {
			desiredY = math.Max(12.0, anchor.Y-10.0)
		} else if groupY >= 0 {
			desiredY = groupY
		} else if len(cards) > 0 {
			prev := cards[len(cards)-1]
			desiredY = prev.y + prev.h + 6.0
		}
		if groupY < 0 {
			groupY = desiredY
		}
		cards = append(cards, commentCard{
			comment: c,
			effX:    effX,
			effW:    effW,
			y:       desiredY,
			groupY:  groupY,
			h:       cardH,
			ac:      ac,
			bgFill:  bgFill,
			elems:   be,
			links:   bl,
			anchor:  anchor,
		})
		return groupY
	}
	visiting := make(map[int]bool)
	var collectThread func(c WordComment, depth int, anchor *gfxgo.Point, groupY float64)
	collectThread = func(c WordComment, depth int, anchor *gfxgo.Point, groupY float64) {
		if rendered[c.ID] || visiting[c.ID] || depth > 64 {
			return
		}
		visiting[c.ID] = true
		defer delete(visiting, c.ID)
		gy := collectCard(c, math.Min(float64(depth)*10.0, 24.0), anchor, groupY)
		if pid := strings.ToUpper(strings.TrimSpace(c.ParaID)); pid != "" {
			for _, rep := range repliesByParent[pid] {
				if !rendered[rep.ID] && !visiting[rep.ID] {
					collectThread(rep, depth+1, nil, gy)
				}
			}
		}
	}
	if hasComments {
		for _, cid := range pb.commentOrder {
			c, ok := byID[cid]
			if !ok || rendered[cid] {
				continue
			}
			if strings.TrimSpace(c.ParentParaID) != "" {
				continue
			}
			anc := pb.commentAnchors[cid]
			collectThread(c, 0, &anc, -1)
		}
		for _, cid := range pb.commentOrder {
			c, ok := byID[cid]
			if !ok || rendered[cid] {
				continue
			}
			anc := pb.commentAnchors[cid]
			collectCard(c, 0, &anc, -1)
		}
	}
	if hasFmtBalloons {
		seenFmt := make(map[string]bool)
		for _, fb := range pb.formatBalloons {
			fk := fmt.Sprintf("%.0f|%s|%s", fb.y, fb.author, fb.text)
			if seenFmt[fk] {
				continue
			}
			seenFmt[fk] = true
			ac := docxReviewAuthorColor(fb.author)
			hdr := fb.author
			if hdr == "" {
				hdr = "审阅修订"
			}
			if fb.date != "" {
				dShort := fb.date
				if len(dShort) > 10 {
					dShort = dShort[:10]
				}
				hdr += " · " + dShort
			}
			fbBlocks := []WordBlock{
				{Kind: "paragraph", Paragraph: &WordParagraph{SpaceAfter: 2.0, Runs: []WordRun{{Text: hdr, FontFamily: "Calibri", FontSize: 8.0, Bold: true, Color: ac}}}},
				{Kind: "paragraph", Paragraph: &WordParagraph{Runs: []WordRun{{Text: fb.text, FontFamily: "Calibri", FontSize: 8.0, Color: rgb8Color(40, 44, 52)}}}},
			}
			bh, be, bl, _ := e.layoutConstrainedBlocks(fbBlocks, cardW-10.0, "", 0, 0)
			cardH := math.Max(24.0, bh+8.0)
			anc := fb.anchor
			fy := math.Max(12.0, fb.y-6.0)
			cards = append(cards, commentCard{
				effX:   cardX,
				effW:   cardW,
				y:      fy,
				groupY: fy,
				h:      cardH,
				ac:     ac,
				bgFill: rgb8Color(242, 246, 255),
				elems:  be,
				links:  bl,
				anchor: &anc,
			})
		}
	}
	if len(cards) > 1 {
		sort.SliceStable(cards, func(i, j int) bool {
			return cards[i].groupY < cards[j].groupY
		})
	}
	totalExtraW := marginAreaW
	if len(cards) > 0 {
		const topBound = 12.0
		botBound := math.Max(topBound+30.0, pb.height-12.0)
		availColH := botBound - topBound
		gap := 6.0
		totalH := 0.0
		for _, c := range cards {
			totalH += c.h
		}
		if totalH+gap*float64(len(cards)-1) > availColH {
			gap = 2.0
		}
		if totalH+gap*float64(len(cards)-1) <= availColH {
			if cards[0].y < topBound {
				cards[0].y = topBound
			}
			for i := 1; i < len(cards); i++ {
				minY := cards[i-1].y + cards[i-1].h + gap
				if cards[i].y < minY {
					cards[i].y = minY
				}
			}
			last := len(cards) - 1
			if cards[last].y+cards[last].h > botBound {
				cards[last].y = botBound - cards[last].h
				for i := last - 1; i >= 0; i-- {
					maxY := cards[i+1].y - gap - cards[i].h
					if cards[i].y > maxY {
						cards[i].y = maxY
					}
				}
				if cards[0].y < topBound {
					cards[0].y = topBound
					for i := 1; i < len(cards); i++ {
						minY := cards[i-1].y + cards[i-1].h + gap
						if cards[i].y < minY {
							cards[i].y = minY
						}
					}
				}
			}
		} else {
			colIdx := 0
			curY := topBound
			for i := range cards {
				if curY > topBound && curY+cards[i].h > botBound {
					colIdx++
					curY = topBound
				}
				cards[i].effX += float64(colIdx) * marginAreaW
				cards[i].y = curY
				curY += cards[i].h + gap
			}
			totalExtraW = float64(colIdx+1) * marginAreaW
		}
	}
	sepLine := &SceneStroke{Paint: SolidScenePaint(rgb8Color(210, 214, 222)), Width: 0.6, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter}
	pb.bgElements = append(pb.bgElements,
		SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     docxRectPath(gfxgo.RectXYWH(pb.width, 0, totalExtraW, pb.height)),
				Fill:     SolidScenePaint(rgb8Color(248, 249, 251)),
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		},
		SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    docxLinePath(pb.width, 0, pb.width, pb.height),
				Stroke:  sepLine,
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		},
	)
	for _, c := range cards {
		cardRect := gfxgo.RectXYWH(c.effX, c.y, c.effW, c.h)
		pb.fgElements = append(pb.fgElements, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:     docxRectPath(cardRect),
				Fill:     SolidScenePaint(c.bgFill),
				FillRule: gfxgo.FillNonZero,
				Stroke:   &SceneStroke{Paint: SolidScenePaint(c.ac), Width: 0.75, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter},
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
			},
		})
		pb.fgElements = append(pb.fgElements, e.translateElementsForPage(pb, c.elems, c.effX+5.0, c.y+5.0, false)...)
		for _, lk := range c.links {
			lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+c.effX+5.0, lk.Bounds.Min.Y+c.y+5.0, lk.Bounds.Width(), lk.Bounds.Height())
			pb.links = append(pb.links, lk)
		}
		if c.anchor != nil {
			connY := c.y + math.Min(12.0, c.h*0.5)
			var lp gfxgo.PathBuilder
			lp.MoveTo(*c.anchor)
			lp.LineTo(gfxgo.Pt(pb.width-2.0, c.anchor.Y))
			lp.LineTo(gfxgo.Pt(c.effX, connY))
			pb.fgElements = append(pb.fgElements, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:    lp.Build(),
					Stroke:  &SceneStroke{Paint: SolidScenePaint(c.ac), Width: 0.6, Dash: []float64{2.5, 2.0}, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter},
					Matrix:  gfxgo.Identity(),
					Opacity: 0.85,
				},
			})
		}
	}
	return totalExtraW
}
