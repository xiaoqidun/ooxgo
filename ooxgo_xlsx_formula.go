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
	"encoding/xml"
	"errors"
	"fmt"
	"io"
	"math"
	"math/cmplx"
	"math/rand/v2"
	"net/url"
	"regexp"
	"runtime"
	"sort"
	"strconv"
	"strings"
	"sync"
	"time"
	"unicode"
	"unicode/utf8"
)

// Excel公式标准错误值、行列上限与词法令牌类型常量
const (
	xlsxErrDiv0                            = "#DIV/0!"
	xlsxErrNA                              = "#N/A"
	xlsxErrValue                           = "#VALUE!"
	xlsxErrRef                             = "#REF!"
	xlsxErrName                            = "#NAME?"
	xlsxErrNum                             = "#NUM!"
	xlsxErrNull                            = "#NULL!"
	xlsxErrSpill                           = "#SPILL!"
	xlsxErrCalc                            = "#CALC!"
	xlsxMaxRowIdx                          = 1048575
	xlsxMaxColIdx                          = 16383
	xlsxMaxEvalDepth                       = 256
	xlsxMaxParseDepth                      = 512
	xlsxMaxASTWalkDepth                    = 256
	xlsxMaxArrayCells                      = 1000000
	xlsxValEmpty        xlsxFormulaValKind = iota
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

// xlsxFullToHalfKana 保存Excel ASC函数全角片假名到半角片假名只读映射表
var xlsxFullToHalfKana = map[rune]string{
	'。': "｡", '「': "｢", '」': "｣", '、': "､", '・': "･",
	'ヲ': "ｦ", 'ァ': "ｧ", 'ィ': "ｨ", 'ゥ': "ｩ", 'ェ': "ｪ", 'ォ': "ｫ",
	'ャ': "ｬ", 'ュ': "ｭ", 'ョ': "ｮ", 'ッ': "ｯ", 'ー': "ｰ",
	'ア': "ｱ", 'イ': "ｲ", 'ウ': "ｳ", 'エ': "ｴ", 'オ': "ｵ",
	'カ': "ｶ", 'キ': "ｷ", 'ク': "ｸ", 'ケ': "ｹ", 'コ': "ｺ",
	'サ': "ｻ", 'シ': "ｼ", 'ス': "ｽ", 'セ': "ｾ", 'ソ': "ｿ",
	'タ': "ﾀ", 'チ': "ﾁ", 'ツ': "ﾂ", 'テ': "ﾃ", 'ト': "ﾄ",
	'ナ': "ﾅ", 'ニ': "ﾆ", 'ヌ': "ﾇ", 'ネ': "ﾈ", 'ノ': "ﾉ",
	'ハ': "ﾊ", 'ヒ': "ﾋ", 'フ': "ﾌ", 'ヘ': "ﾍ", 'ホ': "ﾎ",
	'マ': "ﾏ", 'ミ': "ﾐ", 'ム': "ﾑ", 'メ': "ﾒ", 'モ': "ﾓ",
	'ヤ': "ﾔ", 'ユ': "ﾕ", 'ヨ': "ﾖ",
	'ラ': "ﾗ", 'リ': "ﾘ", 'ル': "ﾙ", 'レ': "ﾚ", 'ロ': "ﾛ",
	'ワ': "ﾜ", 'ン': "ﾝ", '゛': "ﾞ", '゜': "ﾟ",
	'ガ': "ｶﾞ", 'ギ': "ｷﾞ", 'グ': "ｸﾞ", 'ゲ': "ｹﾞ", 'ゴ': "ｺﾞ",
	'ザ': "ｻﾞ", 'ジ': "ｼﾞ", 'ズ': "ｽﾞ", 'ゼ': "ｾﾞ", 'ゾ': "ｿﾞ",
	'ダ': "ﾀﾞ", 'ヂ': "ﾁﾞ", 'ヅ': "ﾂﾞ", 'デ': "ﾃﾞ", 'ド': "ﾄﾞ",
	'バ': "ﾊﾞ", 'ビ': "ﾋﾞ", 'ブ': "ﾌﾞ", 'ベ': "ﾍﾞ", 'ボ': "ﾎﾞ",
	'パ': "ﾊﾟ", 'ピ': "ﾋﾟ", 'プ': "ﾌﾟ", 'ペ': "ﾍﾟ", 'ポ': "ﾎﾟ",
	'ヴ': "ｳﾞ",
}

// xlsxHalfToFullKana 保存Excel DBCS/JIS函数半角片假名到全角片假名只读映射表
var xlsxHalfToFullKana = map[rune]rune{
	'｡': '。', '｢': '「', '｣': '」', '､': '、', '･': '・',
	'ｦ': 'ヲ', 'ｧ': 'ァ', 'ｨ': 'ィ', 'ｩ': 'ゥ', 'ｪ': 'ェ', 'ｫ': 'ォ',
	'ｬ': 'ャ', 'ｭ': 'ュ', 'ｮ': 'ョ', 'ｯ': 'ッ', 'ｰ': 'ー',
	'ｱ': 'ア', 'ｲ': 'イ', 'ｳ': 'ウ', 'ｴ': 'エ', 'ｵ': 'オ',
	'ｶ': 'カ', 'ｷ': 'キ', 'ｸ': 'ク', 'ｹ': 'ケ', 'ｺ': 'コ',
	'ｻ': 'サ', 'ｼ': 'シ', 'ｽ': 'ス', 'ｾ': 'セ', 'ｿ': 'ソ',
	'ﾀ': 'タ', 'ﾁ': 'チ', 'ﾂ': 'ツ', 'ﾃ': 'テ', 'ﾄ': 'ト',
	'ﾅ': 'ナ', 'ﾆ': 'ニ', 'ﾇ': 'ヌ', 'ﾈ': 'ネ', 'ﾉ': 'ノ',
	'ﾊ': 'ハ', 'ﾋ': 'ヒ', 'ﾌ': 'フ', 'ﾍ': 'ヘ', 'ﾎ': 'ホ',
	'ﾏ': 'マ', 'ﾐ': 'ミ', 'ﾑ': 'ム', 'ﾒ': 'メ', 'ﾓ': 'モ',
	'ﾔ': 'ヤ', 'ﾕ': 'ユ', 'ﾖ': 'ヨ',
	'ﾗ': 'ラ', 'ﾘ': 'リ', 'ﾙ': 'ル', 'ﾚ': 'レ', 'ﾛ': 'ロ',
	'ﾜ': 'ワ', 'ﾝ': 'ン', 'ﾞ': '゛', 'ﾟ': '゜',
}

// xlsxKanaDakuten 保存半角片假名浊音合成只读映射表
var xlsxKanaDakuten = map[rune]rune{
	'ｳ': 'ヴ', 'ｶ': 'ガ', 'ｷ': 'ギ', 'ｸ': 'グ', 'ｹ': 'ゲ', 'ｺ': 'ゴ',
	'ｻ': 'ザ', 'ｼ': 'ジ', 'ｽ': 'ズ', 'ｾ': 'ゼ', 'ｿ': 'ゾ',
	'ﾀ': 'ダ', 'ﾁ': 'ヂ', 'ﾂ': 'ヅ', 'ﾃ': 'デ', 'ﾄ': 'ド',
	'ﾊ': 'バ', 'ﾋ': 'ビ', 'ﾌ': 'ブ', 'ﾍ': 'ベ', 'ﾎ': 'ボ',
}

// xlsxKanaHandakuten 保存半角片假名半浊音合成只读映射表
var xlsxKanaHandakuten = map[rune]rune{
	'ﾊ': 'パ', 'ﾋ': 'ピ', 'ﾌ': 'プ', 'ﾍ': 'ペ', 'ﾎ': 'ポ',
}

// xlsxRomanTable 保存Excel ROMAN函数各简化级别的数值符号只读对照表
var xlsxRomanTable = []struct {
	val int
	sym string
	lvl int
}{
	{1000, "M", 0},
	{999, "IM", 4}, {995, "VM", 3}, {990, "XM", 2}, {950, "LM", 1}, {900, "CM", 0},
	{500, "D", 0},
	{499, "ID", 4}, {495, "VD", 3}, {490, "XD", 2}, {450, "LD", 1}, {400, "CD", 0},
	{100, "C", 0},
	{99, "IC", 2}, {95, "VC", 1}, {90, "XC", 0},
	{50, "L", 0},
	{49, "IL", 2}, {45, "VL", 1}, {40, "XL", 0},
	{10, "X", 0},
	{9, "IX", 0}, {5, "V", 0}, {4, "IV", 0}, {1, "I", 0},
}

// xlsxLiftableScalarFuncs 定义支持Excel动态数组逐元素广播(Lifting)的标量工作表函数集合
var xlsxLiftableScalarFuncs = map[string]bool{
	"ABS": true, "INT": true, "TRUNC": true, "ROUND": true, "ROUNDUP": true, "ROUNDDOWN": true,
	"MROUND": true, "MOD": true, "POWER": true, "SQRT": true, "SIGN": true,
	"CEILING": true, "CEILING.MATH": true, "CEILING.PRECISE": true, "ISO.CEILING": true,
	"FLOOR": true, "FLOOR.MATH": true, "FLOOR.PRECISE": true,
	"EXP": true, "LN": true, "LOG": true, "LOG10": true,
	"SIN": true, "COS": true, "TAN": true, "ASIN": true, "ACOS": true, "ATAN": true, "ATAN2": true,
	"SINH": true, "COSH": true, "TANH": true, "ASINH": true, "ACOSH": true, "ATANH": true,
	"COT": true, "CSC": true, "SEC": true, "COTH": true, "CSCH": true, "SECH": true, "ACOT": true, "ACOTH": true,
	"DEGREES": true, "RADIANS": true, "SQRTPI": true,
	"FACT": true, "FACTDOUBLE": true, "COMBIN": true, "COMBINA": true, "PERMUT": true,
	"EVEN": true, "ODD": true, "QUOTIENT": true, "ROMAN": true, "ARABIC": true, "BASE": true, "DECIMAL": true,
	"DEC2HEX": true, "HEX2DEC": true, "DEC2BIN": true, "BIN2DEC": true, "DEC2OCT": true, "OCT2DEC": true,
	"BIN2HEX": true, "HEX2BIN": true, "BIN2OCT": true, "OCT2BIN": true, "OCT2HEX": true, "HEX2OCT": true,
	"BITAND": true, "BITOR": true, "BITXOR": true, "BITLSHIFT": true, "BITRSHIFT": true,
	"DELTA": true, "GESTEP": true, "ERF": true, "ERF.PRECISE": true, "ERFC": true, "ERFC.PRECISE": true,
	"BESSELI": true, "BESSELJ": true, "BESSELK": true, "BESSELY": true, "CONVERT": true,
	"COMPLEX": true, "IMREAL": true, "IMAGINARY": true, "IMABS": true, "IMARGUMENT": true, "IMCONJUGATE": true,
	"IMSUB": true, "IMDIV": true, "IMPOWER": true, "IMSQRT": true, "IMEXP": true, "IMLN": true,
	"IMLOG10": true, "IMLOG2": true, "IMSIN": true, "IMCOS": true, "IMTAN": true,
	"IMCSC": true, "IMSEC": true, "IMCOT": true, "IMSINH": true, "IMCOSH": true, "IMCSCH": true, "IMSECH": true,
	"PERMUTATIONA": true,
	"LEFT":         true, "RIGHT": true, "MID": true, "LEN": true, "FIND": true, "SEARCH": true,
	"TRIM": true, "CLEAN": true, "UPPER": true, "LOWER": true, "PROPER": true,
	"SUBSTITUTE": true, "REPLACE": true, "REPT": true, "TEXT": true, "VALUE": true, "NUMBERVALUE": true,
	"FIXED": true, "EXACT": true, "CHAR": true, "CODE": true, "T": true, "N": true,
	"UNICODE": true, "UNICHAR": true, "ASC": true, "DBCS": true, "JIS": true,
	"LENB": true, "LEFTB": true, "RIGHTB": true, "MIDB": true, "FINDB": true, "SEARCHB": true, "REPLACEB": true,
	"RMB": true, "DOLLAR": true, "VALUETOTEXT": true, "NUMBERSTRING": true, "DATESTRING": true,
	"BAHTTEXT": true, "ENCODEURL": true, "CONCATENATE": true,
	"TEXTBEFORE": true, "TEXTAFTER": true,
	"REGEXTEST": true, "REGEXEXTRACT": true, "REGEXREPLACE": true, "REGEXMATCH": true,
	"DATE": true, "DATEVALUE": true, "TIMEVALUE": true, "YEAR": true, "MONTH": true, "DAY": true,
	"HOUR": true, "MINUTE": true, "SECOND": true, "TIME": true, "WEEKDAY": true, "DATEDIF": true,
	"EOMONTH": true, "EDATE": true, "DAYS": true, "WEEKNUM": true, "ISOWEEKNUM": true, "YEARFRAC": true, "DAYS360": true,
	"ISBLANK": true, "ISNUMBER": true, "ISTEXT": true, "ISERROR": true, "ISERR": true, "ISNA": true,
	"ISLOGICAL": true, "ISODD": true, "ISEVEN": true, "ISNONTEXT": true, "ISFORMULA": true, "FORMULATEXT": true, "ERROR.TYPE": true, "NOT": true,
	"PMT": true, "FV": true, "PV": true, "NPV": true, "RATE": true, "NPER": true, "IPMT": true, "PPMT": true,
	"SLN": true, "SYD": true, "DB": true, "DDB": true, "EFFECT": true, "NOMINAL": true,
	"ISPMT": true, "PDURATION": true, "RRI": true, "CUMIPMT": true, "CUMPRINC": true, "VDB": true,
	"PRICE": true, "YIELD": true, "ODDFPRICE": true, "ODDFYIELD": true, "ODDLPRICE": true, "ODDLYIELD": true,
	"DISC": true, "INTRATE": true, "PRICEDISC": true, "PRICEMAT": true, "YIELDDISC": true, "YIELDMAT": true,
	"TBILLEQ": true, "TBILLPRICE": true, "TBILLYIELD": true, "ACCRINT": true, "ACCRINTM": true,
	"COUPDAYBS": true, "COUPDAYS": true, "COUPDAYSNC": true, "COUPNCD": true, "COUPNUM": true, "COUPPCD": true,
	"DURATION": true, "MDURATION": true, "AMORDEGRC": true, "AMORLINC": true,
	"NORM.DIST": true, "NORMDIST": true, "NORM.S.DIST": true, "NORMSDIST": true,
	"NORM.INV": true, "NORMINV": true, "NORM.S.INV": true, "NORMSINV": true,
	"T.DIST": true, "T.DIST.2T": true, "T.DIST.RT": true, "TDIST": true,
	"T.INV": true, "T.INV.2T": true, "TINV": true,
	"CHISQ.DIST": true, "CHISQ.DIST.RT": true, "CHIDIST": true,
	"CHISQ.INV": true, "CHISQ.INV.RT": true, "CHIINV": true,
	"F.DIST": true, "F.DIST.RT": true, "FDIST": true, "F.INV": true, "F.INV.RT": true, "FINV": true,
	"BINOM.DIST": true, "BINOMDIST": true, "BINOM.INV": true, "CRITBINOM": true, "BINOM.DIST.RANGE": true,
	"POISSON.DIST": true, "POISSON": true, "EXPON.DIST": true, "EXPONDIST": true,
	"GAMMA.DIST": true, "GAMMADIST": true, "GAMMA.INV": true, "GAMMAINV": true,
	"BETA.DIST": true, "BETADIST": true, "BETA.INV": true, "BETAINV": true,
	"WEIBULL.DIST": true, "WEIBULL": true, "LOGNORM.DIST": true, "LOGNORMDIST": true,
	"LOGNORM.INV": true, "LOGINV": true, "HYPGEOM.DIST": true, "HYPGEOMDIST": true,
	"NEGBINOM.DIST": true, "NEGBINOMDIST": true, "CONFIDENCE": true, "CONFIDENCE.NORM": true, "CONFIDENCE.T": true,
	"GAMMA": true, "GAMMALN": true, "GAMMALN.PRECISE": true, "FISHER": true, "FISHERINV": true, "PHI": true, "GAUSS": true,
	"STANDARDIZE": true, "DOLLARDE": true, "DOLLARFR": true,
}

// xlsxConvertUnitDef 描述CONVERT工程单位换算的物理维度、到基准单位的乘数因子与前缀许可标志
var xlsxConvertUnits = map[string]xlsxConvertUnit{
	"g": {dim: "mass", factor: 1.0, si: true}, "sg": {dim: "mass", factor: 14593.902937206365},
	"lbm": {dim: "mass", factor: 453.59237}, "u": {dim: "mass", factor: 1.66053906660e-24, si: true},
	"ozm": {dim: "mass", factor: 28.349523125}, "grain": {dim: "mass", factor: 0.06479891},
	"cwt": {dim: "mass", factor: 45359.237}, "shweight": {dim: "mass", factor: 45359.237},
	"uk_cwt": {dim: "mass", factor: 50802.34544}, "lcwt": {dim: "mass", factor: 50802.34544},
	"hweight": {dim: "mass", factor: 50802.34544}, "stone": {dim: "mass", factor: 6350.29318},
	"ton": {dim: "mass", factor: 907184.74}, "uk_ton": {dim: "mass", factor: 1016046.9088},
	"LTON": {dim: "mass", factor: 1016046.9088}, "brton": {dim: "mass", factor: 1016046.9088},
	"m": {dim: "len", factor: 1.0, si: true}, "mi": {dim: "len", factor: 1609.344},
	"Nmi": {dim: "len", factor: 1852.0}, "in": {dim: "len", factor: 0.0254},
	"ft": {dim: "len", factor: 0.3048}, "yd": {dim: "len", factor: 0.9144},
	"ang": {dim: "len", factor: 1e-10, si: true}, "ell": {dim: "len", factor: 1.143},
	"ly": {dim: "len", factor: 9.4607304725808e15}, "parsec": {dim: "len", factor: 3.0856775814913673e16, si: true},
	"pc": {dim: "len", factor: 3.0856775814913673e16, si: true}, "Picapt": {dim: "len", factor: 0.0254 / 72.0},
	"Pica": {dim: "len", factor: 0.0254 / 6.0}, "pica": {dim: "len", factor: 0.0254 / 6.0},
	"survey_mi": {dim: "len", factor: 1609.3472186944373},
	"yr":        {dim: "time", factor: 31557600.0}, "day": {dim: "time", factor: 86400.0},
	"d": {dim: "time", factor: 86400.0}, "hr": {dim: "time", factor: 3600.0},
	"mn": {dim: "time", factor: 60.0}, "min": {dim: "time", factor: 60.0},
	"sec": {dim: "time", factor: 1.0, si: true}, "s": {dim: "time", factor: 1.0, si: true},
	"Pa": {dim: "press", factor: 1.0, si: true}, "p": {dim: "press", factor: 1.0, si: true},
	"atm": {dim: "press", factor: 101325.0, si: true}, "at": {dim: "press", factor: 98066.5, si: true},
	"mmHg": {dim: "press", factor: 133.32236842105263, si: true}, "psi": {dim: "press", factor: 6894.757293168361},
	"Torr": {dim: "press", factor: 101325.0 / 760.0, si: true},
	"N":    {dim: "force", factor: 1.0, si: true}, "dyn": {dim: "force", factor: 1e-5, si: true},
	"dy": {dim: "force", factor: 1e-5, si: true}, "lbf": {dim: "force", factor: 4.4482216152605},
	"pond": {dim: "force", factor: 9.80665e-3, si: true},
	"J":    {dim: "energy", factor: 1.0, si: true}, "e": {dim: "energy", factor: 1e-7, si: true},
	"c": {dim: "energy", factor: 4.184, si: true}, "cal": {dim: "energy", factor: 4.1868, si: true},
	"eV": {dim: "energy", factor: 1.602176634e-19, si: true}, "ev": {dim: "energy", factor: 1.602176634e-19, si: true},
	"HPh": {dim: "energy", factor: 2684519.5376961727}, "hh": {dim: "energy", factor: 2684519.5376961727},
	"Wh": {dim: "energy", factor: 3600.0, si: true}, "wh": {dim: "energy", factor: 3600.0, si: true},
	"flb": {dim: "energy", factor: 1.3558179483314004}, "BTU": {dim: "energy", factor: 1055.05585262},
	"btu": {dim: "energy", factor: 1055.05585262},
	"HP":  {dim: "power", factor: 745.6998715822702}, "h": {dim: "power", factor: 745.6998715822702},
	"PS": {dim: "power", factor: 735.49875}, "W": {dim: "power", factor: 1.0, si: true}, "w": {dim: "power", factor: 1.0, si: true},
	"T": {dim: "mag", factor: 1.0, si: true}, "ga": {dim: "mag", factor: 1e-4, si: true},
	"tsp": {dim: "vol", factor: 4.92892159375e-6}, "tspm": {dim: "vol", factor: 5e-6},
	"tbs": {dim: "vol", factor: 1.478676478125e-5}, "oz": {dim: "vol", factor: 2.95735295625e-5},
	"cup": {dim: "vol", factor: 2.365882365e-4}, "pt": {dim: "vol", factor: 4.73176473e-4},
	"us_pt": {dim: "vol", factor: 4.73176473e-4}, "uk_pt": {dim: "vol", factor: 5.6826125e-4},
	"qt": {dim: "vol", factor: 9.46352946e-4}, "uk_qt": {dim: "vol", factor: 1.1365225e-3},
	"gal": {dim: "vol", factor: 3.785411784e-3}, "uk_gal": {dim: "vol", factor: 4.54609e-3},
	"l": {dim: "vol", factor: 1e-3, si: true}, "L": {dim: "vol", factor: 1e-3, si: true}, "lt": {dim: "vol", factor: 1e-3, si: true},
	"ang3": {dim: "vol", factor: 1e-30}, "barrel": {dim: "vol", factor: 0.158987294928},
	"bushel": {dim: "vol", factor: 0.03523907016688}, "ft3": {dim: "vol", factor: 0.028316846592},
	"in3": {dim: "vol", factor: 1.6387064e-5}, "ly3": {dim: "vol", factor: 8.467866646237152e47},
	"m3": {dim: "vol", factor: 1.0, si: true, siPow: 3}, "mi3": {dim: "vol", factor: 4168181825.44058},
	"yd3": {dim: "vol", factor: 0.764554857984}, "Nmi3": {dim: "vol", factor: 6352182208.0},
	"Picapt3": {dim: "vol", factor: (0.0254 / 72.0) * (0.0254 / 72.0) * (0.0254 / 72.0)},
	"Pica3":   {dim: "vol", factor: (0.0254 / 6.0) * (0.0254 / 6.0) * (0.0254 / 6.0)},
	"GRT":     {dim: "vol", factor: 2.8316846592}, "regton": {dim: "vol", factor: 2.8316846592},
	"MTON":    {dim: "vol", factor: 1.13267386368},
	"uk_acre": {dim: "area", factor: 4046.8564224}, "us_acre": {dim: "area", factor: 4046.872609874252},
	"ang2": {dim: "area", factor: 1e-20}, "ar": {dim: "area", factor: 100.0, si: true},
	"ft2": {dim: "area", factor: 0.09290304}, "ha": {dim: "area", factor: 10000.0},
	"in2": {dim: "area", factor: 6.4516e-4}, "ly2": {dim: "area", factor: 8.950542107481892e31},
	"m2": {dim: "area", factor: 1.0, si: true, siPow: 2}, "Morgen": {dim: "area", factor: 2500.0},
	"mi2": {dim: "area", factor: 2589988.110336}, "Nmi2": {dim: "area", factor: 3429904.0},
	"Picapt2": {dim: "area", factor: (0.0254 / 72.0) * (0.0254 / 72.0)},
	"Pica2":   {dim: "area", factor: (0.0254 / 6.0) * (0.0254 / 6.0)}, "yd2": {dim: "area", factor: 0.83612736},
	"bit": {dim: "info", factor: 1.0, si: true, bin: true}, "byte": {dim: "info", factor: 8.0, si: true, bin: true},
	"admkn": {dim: "speed", factor: 1853.184 / 3600.0}, "kn": {dim: "speed", factor: 1852.0 / 3600.0},
	"m/h": {dim: "speed", factor: 1.0 / 3600.0, si: true}, "m/hr": {dim: "speed", factor: 1.0 / 3600.0, si: true},
	"m/s": {dim: "speed", factor: 1.0, si: true}, "m/sec": {dim: "speed", factor: 1.0, si: true},
	"mph": {dim: "speed", factor: 1609.344 / 3600.0},
}

// xlsxConvertSIPrefixes 保存CONVERT十进制SI前缀乘数映射表
var xlsxConvertSIPrefixes = map[string]float64{
	"Y": 1e24, "Z": 1e21, "E": 1e18, "P": 1e15, "T": 1e12, "G": 1e9, "M": 1e6, "k": 1e3, "h": 1e2, "da": 1e1, "e": 1e1,
	"d": 1e-1, "c": 1e-2, "m": 1e-3, "u": 1e-6, "n": 1e-9, "p": 1e-12, "f": 1e-15, "a": 1e-18, "z": 1e-21, "y": 1e-24,
}

// xlsxConvertBinPrefixes 保存CONVERT二进制IEC信息前缀乘数映射表
var xlsxConvertBinPrefixes = map[string]float64{
	"Yi": 1208925819614629174706176.0, "Zi": 1180591620717411303424.0, "Ei": 1152921504606846976.0,
	"Pi": 1125899906842624.0, "Ti": 1099511627776.0, "Gi": 1073741824.0, "Mi": 1048576.0, "Ki": 1024.0, "ki": 1024.0,
}

// xlsxEtaBuiltinFuncs 定义允许作为Eta-reduced Lambda直接传入高阶函数的内置工作表函数名集合
var xlsxEtaBuiltinFuncs = map[string]bool{
	"SUM": true, "AVERAGE": true, "AVERAGEA": true, "COUNT": true, "COUNTA": true, "COUNTBLANK": true,
	"MAX": true, "MAXA": true, "MIN": true, "MINA": true, "PRODUCT": true, "MEDIAN": true,
	"MODE": true, "MODE.SNGL": true, "STDEV": true, "STDEV.S": true, "STDEV.P": true, "STDEVP": true,
	"STDEVA": true, "STDEVPA": true, "VAR": true, "VAR.S": true, "VAR.P": true, "VARP": true,
	"VARA": true, "VARPA": true, "GEOMEAN": true, "HARMEAN": true, "AVEDEV": true, "DEVSQ": true,
	"SKEW": true, "SKEW.P": true, "KURT": true, "SUMSQ": true,
	"AND": true, "OR": true, "XOR": true, "NOT": true,
	"CONCAT": true, "CONCATENATE": true, "ARRAYTOTEXT": true, "VALUETOTEXT": true,
	"VSTACK": true, "HSTACK": true, "PERCENTOF": true, "EXACT": true,
	"ABS": true, "SIGN": true, "SQRT": true, "SQRTPI": true, "EXP": true, "LN": true, "LOG": true, "LOG10": true,
	"SIN": true, "COS": true, "TAN": true, "ASIN": true, "ACOS": true, "ATAN": true, "ATAN2": true,
	"SINH": true, "COSH": true, "TANH": true, "ASINH": true, "ACOSH": true, "ATANH": true,
	"DEGREES": true, "RADIANS": true, "COT": true, "CSC": true, "SEC": true, "COTH": true, "CSCH": true, "SECH": true, "ACOT": true, "ACOTH": true,
	"INT": true, "TRUNC": true, "EVEN": true, "ODD": true, "FACT": true, "FACTDOUBLE": true,
	"ROUND": true, "ROUNDUP": true, "ROUNDDOWN": true, "MROUND": true, "MOD": true, "POWER": true, "QUOTIENT": true,
	"GCD": true, "LCM": true, "COMBIN": true, "COMBINA": true, "PERMUT": true,
	"CEILING": true, "CEILING.MATH": true, "CEILING.PRECISE": true, "ISO.CEILING": true,
	"FLOOR": true, "FLOOR.MATH": true, "FLOOR.PRECISE": true,
	"LEN": true, "LENB": true, "TRIM": true, "CLEAN": true, "UPPER": true, "LOWER": true, "PROPER": true,
	"CODE": true, "UNICODE": true, "CHAR": true, "UNICHAR": true, "VALUE": true, "T": true, "N": true,
	"ASC": true, "DBCS": true, "JIS": true, "LEFT": true, "RIGHT": true, "REPT": true, "FIND": true, "SEARCH": true,
	"ISBLANK": true, "ISNUMBER": true, "ISTEXT": true, "ISERROR": true, "ISERR": true, "ISNA": true,
	"ISLOGICAL": true, "ISODD": true, "ISEVEN": true, "ISNONTEXT": true, "ISREF": true, "TYPE": true, "ERROR.TYPE": true,
	"YEAR": true, "MONTH": true, "DAY": true, "HOUR": true, "MINUTE": true, "SECOND": true, "WEEKDAY": true,
	"DATEVALUE": true, "TIMEVALUE": true, "IFERROR": true, "IFNA": true,
	"BITAND": true, "BITOR": true, "BITXOR": true, "BITLSHIFT": true, "BITRSHIFT": true,
	"DELTA": true, "GESTEP": true, "ERF": true, "ERF.PRECISE": true, "ERFC": true, "ERFC.PRECISE": true,
	"GAMMA": true, "GAMMALN": true, "GAMMALN.PRECISE": true, "PHI": true, "GAUSS": true, "FISHER": true, "FISHERINV": true,
	"ENCODEURL": true, "BAHTTEXT": true, "WEBSERVICE": true, "SINGLE": true,
	"PERMUTATIONA": true, "IMCSCH": true, "IMSECH": true, "REGEXMATCH": true, "REGEXTEST": true,
	"TDIST": true, "TINV": true, "CHIDIST": true, "CHIINV": true,
	"ODDFPRICE": true, "ODDFYIELD": true, "ODDLPRICE": true, "ODDLYIELD": true,
	"ISFORMULA": true, "FORMULATEXT": true, "PHONETIC": true,
}

// StockHistoryRequest 描述Excel STOCKHISTORY外部行情查询函数的只读请求参数
type StockHistoryRequest struct {
	Stock      string
	StartDate  time.Time
	EndDate    time.Time
	HasEndDate bool
	Interval   int
	Headers    int
	Properties []int
}

// FormulaResolver 定义公式引擎外部数据函数(WEBSERVICE/STOCKHISTORY)与扩展函数的纯只读回调Interface
type FormulaResolver interface {
	ResolveWebService(ctx context.Context, rawURL string) (string, error)
	ResolveStockHistory(ctx context.Context, req StockHistoryRequest) ([][]any, error)
	ResolveFunction(ctx context.Context, name string, args []any) (any, bool, error)
}

// ExtendedFormulaResolver 定义IMAGE、TRANSLATE、DETECTLANGUAGE、CUBE函数族与RTD的强类型纯只读扩展回调Interface
type ExtendedFormulaResolver interface {
	ResolveImage(ctx context.Context, source, altText string, sizing int, height, width float64) (string, error)
	ResolveTranslate(ctx context.Context, text, srcLang, dstLang string) (string, error)
	ResolveDetectLanguage(ctx context.Context, text string) (string, error)
	ResolveCube(ctx context.Context, fnName string, args []string) (string, error)
	ResolveRTD(ctx context.Context, progID, server string, topics []string) (string, error)
}

// FormulaResolverFuncs 通过可选函数字段按需实现FormulaResolver与ExtendedFormulaResolver Interface
type FormulaResolverFuncs struct {
	WebService     func(ctx context.Context, rawURL string) (string, error)
	StockHistory   func(ctx context.Context, req StockHistoryRequest) ([][]any, error)
	Function       func(ctx context.Context, name string, args []any) (any, bool, error)
	Image          func(ctx context.Context, source, altText string, sizing int, height, width float64) (string, error)
	Translate      func(ctx context.Context, text, srcLang, dstLang string) (string, error)
	DetectLanguage func(ctx context.Context, text string) (string, error)
	Cube           func(ctx context.Context, fnName string, args []string) (string, error)
	RTD            func(ctx context.Context, progID, server string, topics []string) (string, error)
}

// formulaResolverCtxKey 作为在Context中携带FormulaResolver的私有键类型
type formulaResolverCtxKey struct{}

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
	str            string
	refs           []xlsxCellRange
	items          []xlsxFormulaValue
	lambdaParams   []string
	lambdaBody     *xlsxExpr
	lambdaEnv      map[string]xlsxFormulaValue
	num            float64
	ref            xlsxCellRange
	rows           int
	cols           int
	lambdaRowDelta int
	lambdaColDelta int
	kind           xlsxFormulaValKind
	bval           bool
	omitted        bool
}

// xlsxToken 表示公式词法分析出的单个词法单元
type xlsxToken struct {
	text        string
	sheet       string
	num         float64
	kind        xlsxTokKind
	bval        bool
	spaceBefore bool
}

// xlsxParsedRef 保存预解析的可偏移Excel单元格、区域、整列或整行引用元信息
type xlsxParsedRef struct {
	r0    int32
	c0    int32
	r1    int32
	c1    int32
	kind  uint8
	absR0 bool
	absC0 bool
	absR1 bool
	absC1 bool
}

// xlsxExpr 表示Excel公式抽象语法树节点
type xlsxExpr struct {
	left       *xlsxExpr
	right      *xlsxExpr
	args       []*xlsxExpr
	litVal     *xlsxFormulaValue
	op         string
	name       string
	sheetRef   string
	refText    string
	litNum     float64
	parsed     xlsxParsedRef
	arrRows    int
	arrCols    int
	kind       xlsxExprKind
	litKind    xlsxFormulaValKind
	litBool    bool
	litOmitted bool
}

// xlsxSharedKey 唯一标识工作表内的共享公式分组编号
type xlsxSharedKey struct {
	sheet int
	si    int
}

// xlsxSharedTemplate 保存共享公式主单元格的坐标与已编译抽象语法树模板
type xlsxSharedTemplate struct {
	masterRow     int
	masterCol     int
	masterFormula string
	ast           *xlsxExpr
}

// xlsxVecKey 唯一标识单次求值会话中的一维单列或单行向量索引键
type xlsxVecKey struct {
	sheet      int
	extLinkIdx int
	vertical   bool
	fixed      int
	start      int
	end        int
}

// xlsxNumIdx 记录数值与在向量中的0基下标供有序二分与容差区间查询使用
type xlsxNumIdx struct {
	val float64
	pos int
}

// xlsxStrIdx 记录小写规范化文本与在向量中的0基下标供有序二分查找使用
type xlsxStrIdx struct {
	low string
	pos int
}

// xlsxVecIndex 保存单次公式求值会话中惰性构建的一维行列向量哈希与有序索引
type xlsxVecIndex struct {
	vals          []xlsxFormulaValue
	numPos        []int
	strPos        []int
	boolPos       []int
	emptyPos      []int
	numFirst      map[float64]int
	numLast       map[float64]int
	strFirst      map[string]int
	strLast       map[string]int
	firstEmpty    int
	lastEmpty     int
	firstFalse    int
	lastFalse     int
	firstTrue     int
	lastTrue      int
	sortedOnce    sync.Once
	hasNearDupNum bool
	sortedNums    []xlsxNumIdx
	sortedStrs    []xlsxStrIdx
	critOnce      sync.Once
	strAll        map[string][]int
	critNumAll    map[float64][]int
	critNumSorted []xlsxNumIdx
	hasNearCrit   bool
	emptyOrBlank  []int
	trueAll       []int
	falseAll      []int
	errAll        map[string][]int
}

// xlsxFormulaParser 实现Excel公式递归下降语法解析器
type xlsxFormulaParser struct {
	tokens   []xlsxToken
	pos      int
	eval     *xlsxFormulaEval
	nodes    []xlsxExpr
	depth    int
	overflow bool
}

// xlsxConvertUnit 描述CONVERT单位换算条目
type xlsxConvertUnit struct {
	dim    string
	factor float64
	si     bool
	bin    bool
	siPow  uint8
}

// xlsxXMLNode 表示FILTERXML本地解析的轻量XML文档树节点
type xlsxXMLNode struct {
	name     string
	attrs    map[string]string
	text     strings.Builder
	children []*xlsxXMLNode
	parent   *xlsxXMLNode
}

// xlsxGroupAggSpec 描述GROUPBY/PIVOTBY解析后的单个聚合函数项及其展示标题
type xlsxGroupAggSpec struct {
	name      string
	label     string
	lambda    xlsxFormulaValue
	hasLambda bool
}

// xlsxFormulaEval 实现带循环引用防护、依赖求值、动态数组溢出、惰性行列索引、共享公式模板、词法作用域与迭代收敛的工作簿级Excel公式求值器
type xlsxFormulaEval struct {
	ctx             context.Context
	abortErr        error
	resolver        FormulaResolver
	palette         *[64][3]uint8
	sheets          []*Sheet
	sheetIndex      map[string]int
	definedNames    []DefinedName
	externalLinks   []WorkbookExternalLink
	date1904        bool
	r1c1Mode        bool
	implicitMode    bool
	implicitMissed  bool
	cache           map[xlsxCellCoord]xlsxFormulaValue
	rawCache        map[xlsxCellCoord]xlsxFormulaValue
	spillRanges     map[xlsxCellCoord]xlsxCellRange
	visiting        map[xlsxCellCoord]bool
	astCache        map[string]*xlsxExpr
	regexCache      map[string]*regexp.Regexp
	vecIndices      map[xlsxVecKey]*xlsxVecIndex
	sharedTemplates map[xlsxSharedKey]*xlsxSharedTemplate
	sharedScanned   map[int]bool
	envStack        []map[string]xlsxFormulaValue
	depth           int
	refRowDelta     int
	refColDelta     int
	preferCached    bool
	iterMode        bool
	iterPrev        map[xlsxCellCoord]xlsxFormulaValue
	tokScratch      []xlsxToken
	exprChunk       []xlsxExpr
	argChunk        []*xlsxExpr
	parentCache     map[xlsxCellCoord]xlsxFormulaValue
	parentRawCache  map[xlsxCellCoord]xlsxFormulaValue
	parentAST       map[string]*xlsxExpr
	sharedVecMu     *sync.RWMutex
	sharedVec       map[xlsxVecKey]*xlsxVecIndex
}

// xlsxSheetFormulaIndex 保存单张工作表按列归类的有序公式行号索引以加速大范围依赖收集
type xlsxSheetFormulaIndex struct {
	colRows map[int][]int
}

// xlsxDAGNode 描述公式拓扑分层并发求值图中的单个公式单元格节点及其共享偏移信息
type xlsxDAGNode struct {
	coord xlsxCellCoord
	ast   *xlsxExpr
	dr    int
	dc    int
}

// xlsxDAGLevelResult 保存同层并发Worker求值并并行格式化完成的单元格快照
type xlsxDAGLevelResult struct {
	rawVal  xlsxFormulaValue
	scalar  xlsxFormulaValue
	cell    Cell
	isSpill bool
}

// WithFormulaResolver 将纯只读外部数据公式回调FormulaResolver绑定到Context中
// 入参: ctx 基础Context（nil时自动使用context.Background）, resolver 外部数据公式回调Interface
// 返回: context.Context 携带FormulaResolver的新Context
func WithFormulaResolver(ctx context.Context, resolver FormulaResolver) context.Context {
	if ctx == nil {
		ctx = context.Background()
	}
	return context.WithValue(ctx, formulaResolverCtxKey{}, resolver)
}

// FormulaResolverFromContext 从Context中提取已绑定的FormulaResolver回调Interface
// 入参: ctx 目标Context
// 返回: FormulaResolver 绑定回调，未设置返回nil
func FormulaResolverFromContext(ctx context.Context) FormulaResolver {
	if ctx == nil {
		return nil
	}
	r, _ := ctx.Value(formulaResolverCtxKey{}).(FormulaResolver)
	return r
}

// xlsxAnyToFormulaValue 将外部只读回调返回的Go标量、时间或一维/二维切片转换为公式运行时值
// 入参: v 回调返回的任意Go值, date1904 是否启用1904日期历法
// 返回: xlsxFormulaValue 转换后的公式运行时值
func xlsxAnyToFormulaValue(v any, date1904 bool) xlsxFormulaValue {
	switch x := v.(type) {
	case nil:
		return xlsxFormulaValue{kind: xlsxValEmpty}
	case bool:
		return xlsxFormulaBoolVal(x)
	case string:
		if _, isErr := xlsxErrorCodes[x]; isErr {
			return xlsxFormulaErrVal(x)
		}
		return xlsxFormulaStrVal(x)
	case float64:
		return xlsxFormulaNumVal(x)
	case float32:
		return xlsxFormulaNumVal(float64(x))
	case int:
		return xlsxFormulaNumVal(float64(x))
	case int64:
		return xlsxFormulaNumVal(float64(x))
	case int32:
		return xlsxFormulaNumVal(float64(x))
	case uint:
		return xlsxFormulaNumVal(float64(x))
	case uint64:
		return xlsxFormulaNumVal(float64(x))
	case uint32:
		return xlsxFormulaNumVal(float64(x))
	case time.Time:
		return xlsxFormulaNumVal(xlsxTimeToSerial(x, date1904))
	case []any:
		if len(x) == 0 {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		items := make([]xlsxFormulaValue, len(x))
		for i, elem := range x {
			items[i] = xlsxAnyToFormulaValue(elem, date1904)
		}
		return xlsxFormulaValue{kind: xlsxValArray, rows: 1, cols: len(items), items: items}
	case [][]any:
		if len(x) == 0 {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		maxCols := 0
		for _, row := range x {
			if len(row) > maxCols {
				maxCols = len(row)
			}
		}
		if maxCols == 0 {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		mat := make([][]xlsxFormulaValue, len(x))
		for r, row := range x {
			outRow := make([]xlsxFormulaValue, maxCols)
			for c := 0; c < maxCols; c++ {
				if c < len(row) {
					outRow[c] = xlsxAnyToFormulaValue(row[c], date1904)
				} else {
					outRow[c] = xlsxFormulaValue{kind: xlsxValEmpty}
				}
			}
			mat[r] = outRow
		}
		return xlsxMatrixToArrayValue(mat)
	default:
		return xlsxFormulaStrVal(fmt.Sprint(v))
	}
}

// xlsxMakeEtaLambda 为Eta-reduced内置函数名合成等价指定元数的LAMBDA闭包值
// 入参: fn 规范化大写函数名, arity 闭包参数个数
// 返回: xlsxFormulaValue 合成的LAMBDA闭包值
func xlsxMakeEtaLambda(fn string, arity int) xlsxFormulaValue {
	params := make([]string, arity)
	callArgs := make([]*xlsxExpr, arity)
	for i := 0; i < arity; i++ {
		pName := "__ETA_" + strconv.Itoa(i)
		params[i] = pName
		callArgs[i] = &xlsxExpr{kind: xlsxExprName, name: pName}
	}
	return xlsxFormulaValue{
		kind:         xlsxValLambda,
		lambdaParams: params,
		lambdaBody:   &xlsxExpr{kind: xlsxExprCall, name: fn, args: callArgs},
	}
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

// xlsxScanBracketSpan 从位置pos扫描配对的方括号片段（支持嵌套方括号与结构化引用单引号转义）
// 入参: s 公式字符串, pos 起始字节偏移（须指向'['）
// 返回: int 扫描结束字节偏移, bool 是否成功匹配完整闭合方括号
func xlsxScanBracketSpan(s string, pos int) (int, bool) {
	n := len(s)
	if pos < 0 || pos >= n || s[pos] != '[' {
		return pos, false
	}
	depth := 0
	i := pos
	for i < n {
		if s[i] == '\'' && i+1 < n {
			i += 2
			continue
		}
		if s[i] == '[' {
			depth++
		} else if s[i] == ']' {
			depth--
			if depth == 0 {
				return i + 1, true
			}
		}
		i++
	}
	return pos, false
}

// xlsxScanUnquotedSheetPrefixAt 从位置pos探测无引号单表或3D跨表工作表前缀（以!结束）
// 入参: s 公式字符串, pos 起始字节偏移, allowEmpty 是否允许直接匹配空表名（仅用于[1]!形式）
// 返回: int 消费结束字节偏移（紧跟!之后）, bool 是否命中3D跨表前缀, bool 是否命中工作表前缀
func xlsxScanUnquotedSheetPrefixAt(s string, pos int, allowEmpty bool) (int, bool, bool) {
	n := len(s)
	if pos < 0 || pos >= n {
		return pos, false, false
	}
	isSheetChar := func(ch byte) bool {
		return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '_' || ch == '.' || ch >= 0x80
	}
	j := pos
	for j < n && isSheetChar(s[j]) {
		j++
	}
	if j < n && s[j] == '!' && (j > pos || allowEmpty) {
		return j + 1, false, true
	}
	if j > pos && j < n && s[j] == ':' && (j+1 >= n || s[j+1] != '.') {
		k := j + 1
		for k < n && isSheetChar(s[k]) {
			k++
		}
		if k > j+1 && k < n && s[k] == '!' {
			return k + 1, true, true
		}
	}
	return pos, false, false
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
			if i < n && formula[i] == '!' {
				rawPrefix := formula[start : i+1]
				i++
				if shifted, nextPos, ok := xlsxTryShiftRefToken(formula, i, rowDelta, colDelta); ok {
					if shifted == xlsxErrRef {
						out.WriteString(xlsxErrRef)
					} else {
						out.WriteString(rawPrefix)
						out.WriteString(shifted)
					}
					i = nextPos
					continue
				}
				out.WriteString(rawPrefix)
				continue
			}
			out.WriteString(formula[start:i])
			continue
		}
		if c == '[' {
			if endB, okB := xlsxScanBracketSpan(formula, i); okB {
				if prefEnd, _, okP := xlsxScanUnquotedSheetPrefixAt(formula, endB, true); okP {
					rawPrefix := formula[i:prefEnd]
					i = prefEnd
					if shifted, nextPos, ok := xlsxTryShiftRefToken(formula, i, rowDelta, colDelta); ok {
						if shifted == xlsxErrRef {
							out.WriteString(xlsxErrRef)
						} else {
							out.WriteString(rawPrefix)
							out.WriteString(shifted)
						}
						i = nextPos
						continue
					}
					out.WriteString(rawPrefix)
					continue
				}
				out.WriteString(formula[i:endB])
				i = endB
				continue
			}
		}
		if c == '$' || c == '_' || (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c >= 0x80 {
			prevOK := i == 0
			if !prevOK {
				pc := formula[i-1]
				prevOK = !((pc >= 'A' && pc <= 'Z') || (pc >= 'a' && pc <= 'z') || (pc >= '0' && pc <= '9') || pc == '_' || pc == '.' || pc == ']')
			}
			if prevOK {
				if c != '$' {
					if prefEnd, _, okP := xlsxScanUnquotedSheetPrefixAt(formula, i, false); okP {
						rawPrefix := formula[i:prefEnd]
						i = prefEnd
						if shifted, nextPos, ok := xlsxTryShiftRefToken(formula, i, rowDelta, colDelta); ok {
							if shifted == xlsxErrRef {
								out.WriteString(xlsxErrRef)
							} else {
								out.WriteString(rawPrefix)
								out.WriteString(shifted)
							}
							i = nextPos
							continue
						}
						out.WriteString(rawPrefix)
						continue
					}
				}
				if c == '$' || (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') {
					if shifted, nextPos, ok := xlsxTryShiftRefToken(formula, i, rowDelta, colDelta); ok {
						out.WriteString(shifted)
						i = nextPos
						continue
					}
				}
			}
		}
		out.WriteByte(c)
		i++
	}
	return out.String()
}

// xlsxScanTrimOpAt 从字符串位置pos识别普通冒号或Trim Reference运算符(:、.:、:.、.:.)
// 入参: s 公式字符串, pos 起始字节偏移
// 返回: string 命中的运算符文本, int 消费字节长度
func xlsxScanTrimOpAt(s string, pos int) (string, int) {
	n := len(s)
	if pos < 0 || pos >= n {
		return "", 0
	}
	if s[pos] == '.' && pos+1 < n && s[pos+1] == ':' {
		if pos+2 < n && s[pos+2] == '.' {
			return ".:.", 3
		}
		return ".:", 2
	}
	if s[pos] == ':' {
		if pos+1 < n && s[pos+1] == '.' {
			return ":.", 2
		}
		return ":", 1
	}
	return "", 0
}

// xlsxScanR1C1AtomAt 从位置pos扫描非孤立单字母的R1C1原子引用（如R1C1、RC、R[1]C[-2]、R1、C[-1]）
// 入参: s 公式字符串, pos 起始字节偏移
// 返回: int 扫描结束字节偏移, bool 是否命中合法R1C1引用原子
func xlsxScanR1C1AtomAt(s string, pos int) (int, bool) {
	n := len(s)
	i := pos
	hasR, hasC, hasDetail := false, false, false
	if i < n && (s[i] == 'R' || s[i] == 'r') {
		hasR = true
		i++
		if i < n && s[i] == '[' {
			j := i + 1
			if j < n && (s[j] == '+' || s[j] == '-') {
				j++
			}
			dStart := j
			for j < n && s[j] >= '0' && s[j] <= '9' {
				j++
			}
			if j > dStart && j < n && s[j] == ']' {
				i = j + 1
				hasDetail = true
			} else {
				return pos, false
			}
		} else {
			dStart := i
			for i < n && s[i] >= '0' && s[i] <= '9' {
				i++
			}
			if i > dStart {
				hasDetail = true
			}
		}
	}
	if i < n && (s[i] == 'C' || s[i] == 'c') {
		hasC = true
		i++
		if i < n && s[i] == '[' {
			j := i + 1
			if j < n && (s[j] == '+' || s[j] == '-') {
				j++
			}
			dStart := j
			for j < n && s[j] >= '0' && s[j] <= '9' {
				j++
			}
			if j > dStart && j < n && s[j] == ']' {
				i = j + 1
				hasDetail = true
			} else {
				return pos, false
			}
		} else {
			dStart := i
			for i < n && s[i] >= '0' && s[i] <= '9' {
				i++
			}
			if i > dStart {
				hasDetail = true
			}
		}
	}
	if !hasR && !hasC {
		return pos, false
	}
	if !(hasR && hasC) && !hasDetail {
		return pos, false
	}
	if i < n {
		ch := s[i]
		if (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '_' || ch == '(' || ch == '!' || ch == '[' {
			return pos, false
		}
		if ch == '.' && (i+1 >= n || s[i+1] != ':') {
			return pos, false
		}
	}
	return i, true
}

// xlsxScanRefAfterBang 在工作表分隔符!之后扫描单元格或区域引用，遇到Trim运算符或跨表冒号右端工作表名时安全停止
// 入参: s 公式字符串, pos 起始字节偏移, r1c1 是否启用R1C1引用模式
// 返回: int 扫描结束字节偏移
func xlsxScanRefAfterBang(s string, pos int, r1c1 bool) int {
	n := len(s)
	if r1c1 {
		if end1, ok1 := xlsxScanR1C1AtomAt(s, pos); ok1 {
			if end1 < n && s[end1] == ':' && (end1+1 >= n || s[end1+1] != '.') {
				if end2, ok2 := xlsxScanR1C1AtomAt(s, end1+1); ok2 {
					return end2
				}
			}
			return end1
		}
		if pos < n && (s[pos] == 'R' || s[pos] == 'r' || s[pos] == 'C' || s[pos] == 'c') {
			next := pos + 1
			if next >= n || !((s[next] >= 'A' && s[next] <= 'Z') || (s[next] >= 'a' && s[next] <= 'z') || (s[next] >= '0' && s[next] <= '9') || s[next] == '_' || s[next] == '(' || s[next] == '!') {
				if next < n && s[next] == ':' && next+1 < n && (s[next+1] == 'R' || s[next+1] == 'r' || s[next+1] == 'C' || s[next+1] == 'c') {
					after := next + 2
					if after >= n || !((s[after] >= 'A' && s[after] <= 'Z') || (s[after] >= 'a' && s[after] <= 'z') || (s[after] >= '0' && s[after] <= '9') || s[after] == '_' || s[after] == '(' || s[after] == '!') {
						return after
					}
				}
				return next
			}
		}
	}
	k := pos
	for k < n && xlsxIsRefChar(s[k]) {
		if s[k] == ':' {
			if k+1 < n && (s[k+1] == '.' || s[k+1] == '\'' || s[k+1] == '[') {
				break
			}
			m := k + 1
			for m < n {
				ch := s[m]
				if ch == '$' || ch == '_' || ch == '.' || ch == '\\' || (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch >= 0x80 {
					m++
					continue
				}
				break
			}
			if m < n && (s[m] == '!' || s[m] == '(') {
				break
			}
			leftSeg := s[pos:k]
			rightSeg := s[k+1 : m]
			pairOK := false
			if _, lEnd, okL := xlsxParseSingleA1At(leftSeg, 0); okL && lEnd == len(leftSeg) {
				if _, rEnd, okR := xlsxParseSingleA1At(rightSeg, 0); okR && rEnd == len(rightSeg) {
					pairOK = true
				}
			} else if _, _, lEnd, okL := xlsxParseColOnlyAt(leftSeg, 0); okL && lEnd == len(leftSeg) {
				if _, _, rEnd, okR := xlsxParseColOnlyAt(rightSeg, 0); okR && rEnd == len(rightSeg) {
					pairOK = true
				}
			} else if _, _, lEnd, okL := xlsxParseRowOnlyAt(leftSeg, 0); okL && lEnd == len(leftSeg) {
				if _, _, rEnd, okR := xlsxParseRowOnlyAt(rightSeg, 0); okR && rEnd == len(rightSeg) {
					pairOK = true
				}
			}
			if !pairOK {
				break
			}
		}
		k++
	}
	return k
}

// xlsxTryShiftRefToken 尝试从指定偏移解析并平移单个单元格、整行或整列引用（支持Trim Reference运算符）
// 入参: s 公式字符串, pos 起始字节偏移, rowDelta 行偏移增量, colDelta 列偏移增量
// 返回: string 平移后的引用文本, int 消费结束字节偏移, bool 是否命中引用令牌
func xlsxTryShiftRefToken(s string, pos, rowDelta, colDelta int) (string, int, bool) {
	n := len(s)
	isBadTail := func(idx int) bool {
		if idx >= n {
			return false
		}
		ch := s[idx]
		return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '_' || ch == '(' || ch == '!' || ch == '.'
	}
	if aRef, next1, ok1 := xlsxParseSingleA1At(s, pos); ok1 {
		op, opLen := xlsxScanTrimOpAt(s, next1)
		if next1 < n && (s[next1] == '(' || s[next1] == '!' || s[next1] == '_' || (s[next1] == '.' && opLen == 0)) {
			return "", pos, false
		}
		if next1 < n && ((s[next1] >= 'A' && s[next1] <= 'Z') || (s[next1] >= 'a' && s[next1] <= 'z') || (s[next1] >= '0' && s[next1] <= '9')) {
			return "", pos, false
		}
		res1 := xlsxFormatShiftedA1(aRef, rowDelta, colDelta)
		if opLen > 0 {
			if bRef, next2, ok2 := xlsxParseSingleA1At(s, next1+opLen); ok2 {
				if next2 < n && s[next2] == '!' && op == ":" {
					return "", pos, false
				}
				if !isBadTail(next2) {
					res2 := xlsxFormatShiftedA1(bRef, rowDelta, colDelta)
					if res1 == xlsxErrRef || res2 == xlsxErrRef {
						return xlsxErrRef, next2, true
					}
					return res1 + op + res2, next2, true
				}
			}
		}
		return res1, next1, true
	}
	if col1, abs1, next1, ok1 := xlsxParseColOnlyAt(s, pos); ok1 {
		if op, opLen := xlsxScanTrimOpAt(s, next1); opLen > 0 {
			if col2, abs2, next2, ok2 := xlsxParseColOnlyAt(s, next1+opLen); ok2 {
				if !isBadTail(next2) {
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
					sb.WriteString(op)
					if abs2 {
						sb.WriteByte('$')
					}
					sb.WriteString(xlsxColIndexToName(col2))
					return sb.String(), next2, true
				}
			}
		}
	}
	if row1, abs1, next1, ok1 := xlsxParseRowOnlyAt(s, pos); ok1 {
		if op, opLen := xlsxScanTrimOpAt(s, next1); opLen > 0 {
			if row2, abs2, next2, ok2 := xlsxParseRowOnlyAt(s, next1+opLen); ok2 {
				if !isBadTail(next2) {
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
					sb.WriteString(op)
					if abs2 {
						sb.WriteByte('$')
					}
					sb.WriteString(strconv.Itoa(row2 + 1))
					return sb.String(), next2, true
				}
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

// xlsxAdjustFormulaForInsertDeleteSheet 在目标工作表插入或删除行列时同步重写当前表公式中的同表与跨表单元格区域引用
// 入参: formula 原始公式表达式, curSheetName 公式所在工作表名称, targetSheetName 发生行列变更的目标工作表名称, isRow 是否按行轴变更, at 增删起始0基位置, delta 偏移量（正增负删）
// 返回: string 调整引用后的公式表达式
func xlsxAdjustFormulaForInsertDeleteSheet(formula, curSheetName, targetSheetName string, isRow bool, at, delta int) string {
	if formula == "" || delta == 0 || at < 0 {
		return formula
	}
	sameSheet := curSheetName == "" && targetSheetName == "" || strings.EqualFold(curSheetName, targetSheetName)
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
			if i < n && formula[i] == '!' {
				rawSheet := formula[start:i]
				i++
				unquoted := xlsxUnquoteSheetName(rawSheet)
				if targetSheetName != "" && strings.EqualFold(unquoted, targetSheetName) {
					if shifted, nextPos, ok := xlsxTryAdjustRefForInsertDelete(formula, i, isRow, at, delta); ok {
						if shifted == xlsxErrRef {
							out.WriteString(xlsxErrRef)
						} else {
							out.WriteString(rawSheet)
							out.WriteByte('!')
							out.WriteString(shifted)
						}
						i = nextPos
						continue
					}
				} else {
					if _, nextPos, ok := xlsxTryAdjustRefForInsertDelete(formula, i, isRow, at, delta); ok {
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
					if _, nextPos, ok := xlsxTryAdjustRefForInsertDelete(formula, i, isRow, at, delta); ok {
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
				if prefEnd, is3D, okP := xlsxScanUnquotedSheetPrefixAt(formula, i, false); okP {
					sName := formula[i : prefEnd-1]
					i = prefEnd
					if !is3D && targetSheetName != "" && strings.EqualFold(sName, targetSheetName) {
						if shifted, nextPos, ok := xlsxTryAdjustRefForInsertDelete(formula, i, isRow, at, delta); ok {
							if shifted == xlsxErrRef {
								out.WriteString(xlsxErrRef)
							} else {
								out.WriteString(sName)
								out.WriteByte('!')
								out.WriteString(shifted)
							}
							i = nextPos
							continue
						}
					} else {
						if _, nextPos, ok := xlsxTryAdjustRefForInsertDelete(formula, i, isRow, at, delta); ok {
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

// xlsxTryAdjustRefForInsertDelete 尝试解析并调整单个单元格、区域、整列或整行引用以适应行列增删（支持Trim Reference运算符）
// 入参: s 公式字符串, pos 起始字节偏移, isRow 是否按行轴变更, at 增删起始0基位置, delta 偏移量（正增负删）
// 返回: string 调整后的引用文本或#REF!, int 消费结束字节偏移, bool 是否命中引用令牌
func xlsxTryAdjustRefForInsertDelete(s string, pos int, isRow bool, at, delta int) (string, int, bool) {
	n := len(s)
	isBadTail := func(idx int) bool {
		if idx >= n {
			return false
		}
		ch := s[idx]
		return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '_' || ch == '(' || ch == '!' || ch == '.'
	}
	if aRef, next1, ok1 := xlsxParseSingleA1At(s, pos); ok1 {
		op, opLen := xlsxScanTrimOpAt(s, next1)
		if next1 < n && (s[next1] == '(' || s[next1] == '!' || s[next1] == '_' || (s[next1] == '.' && opLen == 0)) {
			return "", pos, false
		}
		if next1 < n && ((s[next1] >= 'A' && s[next1] <= 'Z') || (s[next1] >= 'a' && s[next1] <= 'z') || (s[next1] >= '0' && s[next1] <= '9')) {
			return "", pos, false
		}
		if opLen > 0 {
			if bRef, next2, ok2 := xlsxParseSingleA1At(s, next1+opLen); ok2 {
				if next2 < n && s[next2] == '!' && op == ":" {
					return "", pos, false
				}
				if !isBadTail(next2) {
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
					return xlsxFormatA1Coord(r0, c0, aRef[2], aRef[3]) + op + xlsxFormatA1Coord(r1, c1, bRef[2], bRef[3]), next2, true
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
		if col1, abs1, next1, ok1 := xlsxParseColOnlyAt(s, pos); ok1 {
			if op, opLen := xlsxScanTrimOpAt(s, next1); opLen > 0 {
				if col2, abs2, next2, ok2 := xlsxParseColOnlyAt(s, next1+opLen); ok2 {
					if !isBadTail(next2) {
						nc1, nc2, valid := xlsxAdjustAxisRangeForInsertDelete(col1, col2, at, delta, xlsxMaxColIdx)
						if !valid {
							return xlsxErrRef, next2, true
						}
						var sb strings.Builder
						if abs1 {
							sb.WriteByte('$')
						}
						sb.WriteString(xlsxColIndexToName(nc1))
						sb.WriteString(op)
						if abs2 {
							sb.WriteByte('$')
						}
						sb.WriteString(xlsxColIndexToName(nc2))
						return sb.String(), next2, true
					}
				}
			}
		}
	} else {
		if row1, abs1, next1, ok1 := xlsxParseRowOnlyAt(s, pos); ok1 {
			if op, opLen := xlsxScanTrimOpAt(s, next1); opLen > 0 {
				if row2, abs2, next2, ok2 := xlsxParseRowOnlyAt(s, next1+opLen); ok2 {
					if !isBadTail(next2) {
						nr1, nr2, valid := xlsxAdjustAxisRangeForInsertDelete(row1, row2, at, delta, xlsxMaxRowIdx)
						if !valid {
							return xlsxErrRef, next2, true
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
						return sb.String(), next2, true
					}
				}
			}
		}
	}
	return "", pos, false
}

// xlsxTokenizeFormulaIntoMode 按指定引用模式(A1或R1C1)将Excel公式文本切分为词法令牌（原生支持Trim References）
// 入参: src 原始公式文本, out 可复用的词法令牌缓冲切片, r1c1 是否启用R1C1引用解析
// 返回: []xlsxToken 切分后的词法令牌切片
func xlsxTokenizeFormulaIntoMode(src string, out []xlsxToken, r1c1 bool) []xlsxToken {
	s := strings.TrimSpace(src)
	if strings.HasPrefix(s, "=") {
		s = strings.TrimSpace(s[1:])
	}
	if strings.HasPrefix(s, "{=") && strings.HasSuffix(s, "}") {
		s = strings.TrimSpace(s[2 : len(s)-1])
	}
	n := len(s)
	if cap(out) == 0 {
		capGuess := n/2 + 4
		if capGuess < 8 {
			capGuess = 8
		} else if capGuess > 64 {
			capGuess = 64
		}
		out = make([]xlsxToken, 0, capGuess)
	} else {
		out = out[:0]
	}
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
				k := j + 1
				for k < n {
					ch := s[k]
					if ch == '_' || ch == '.' || (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch >= 0x80 {
						k++
						continue
					}
					break
				}
				if k < n && s[k] == '!' {
					shSpec := s[start:k]
					k++
					refEnd := xlsxScanRefAfterBang(s, k, r1c1)
					if refEnd > k {
						emit(xlsxToken{kind: xlsxTokRef, sheet: shSpec, text: s[k:refEnd]})
						i = refEnd
						continue
					}
				}
			}
			bDepth := 0
			m := i
			for m < n {
				if s[m] == '\'' && m+1 < n {
					m += 2
					continue
				}
				if s[m] == '[' {
					bDepth++
				} else if s[m] == ']' {
					bDepth--
					if bDepth == 0 {
						m++
						break
					}
				}
				m++
			}
			if bDepth == 0 && m > i+1 {
				emit(xlsxToken{kind: xlsxTokIdent, text: s[start:m]})
				i = m
				continue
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
				refEnd := xlsxScanRefAfterBang(s, refStart, r1c1)
				if refEnd > refStart {
					emit(xlsxToken{kind: xlsxTokRef, sheet: sheetName, text: s[refStart:refEnd]})
					i = refEnd
					continue
				}
			}
			emit(xlsxToken{kind: xlsxTokIdent, text: sheetName})
			continue
		}
		if c == '.' && i+1 < n && s[i+1] == ':' {
			if i+2 < n && s[i+2] == '.' {
				emit(xlsxToken{kind: xlsxTokColon, text: ".:."})
				i += 3
				continue
			}
			emit(xlsxToken{kind: xlsxTokColon, text: ".:"})
			i += 2
			continue
		}
		if (c >= '0' && c <= '9') || (c == '.' && i+1 < n && s[i+1] >= '0' && s[i+1] <= '9') {
			start := i
			if !r1c1 && c >= '0' && c <= '9' {
				j := i
				for j < n && s[j] >= '0' && s[j] <= '9' {
					j++
				}
				if j < n && s[j] == ':' && (j+1 >= n || s[j+1] != '.') {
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
			for i < n && ((s[i] >= '0' && s[i] <= '9') || (s[i] == '.' && !hasDot && (i+1 >= n || s[i+1] != ':'))) {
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
			if i+1 < n && s[i+1] == '.' {
				emit(xlsxToken{kind: xlsxTokColon, text: ":."})
				i += 2
				continue
			}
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
		if r1c1 && (c == 'R' || c == 'r' || c == 'C' || c == 'c') {
			if endPos, ok := xlsxScanR1C1AtomAt(s, i); ok {
				is3DSheet := false
				if endPos < n && s[endPos] == ':' && (endPos+1 >= n || s[endPos+1] != '.') {
					j := endPos + 1
					for j < n {
						ch := s[j]
						if ch == '_' || ch == '.' || (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch >= 0x80 {
							j++
							continue
						}
						break
					}
					if j > endPos+1 && j < n && s[j] == '!' {
						is3DSheet = true
					}
				}
				if !is3DSheet {
					emit(xlsxToken{kind: xlsxTokRef, text: s[i:endPos]})
					i = endPos
					continue
				}
			}
		}
		if c == '$' || c == '_' || c == '\\' || (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || c >= 0x80 {
			start := i
			for i < n {
				ch := s[i]
				if ch == '.' && i+1 < n && s[i+1] == ':' {
					break
				}
				if ch == '$' || ch == '_' || ch == '.' || ch == '\\' || (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch >= 0x80 {
					i++
					continue
				}
				break
			}
			word := s[start:i]
			if i < n && s[i] == ':' && (i+1 >= n || s[i+1] != '.') {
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
					refStart := j + 1
					refEnd := xlsxScanRefAfterBang(s, refStart, r1c1)
					isColAxisSplit := false
					if !r1c1 {
						if _, _, wEnd, okW := xlsxParseColOnlyAt(word, 0); okW && wEnd == len(word) {
							refTxt := s[refStart:refEnd]
							if _, _, rEnd, okR := xlsxParseColOnlyAt(refTxt, 0); okR && rEnd == len(refTxt) {
								isColAxisSplit = true
							}
						}
					}
					if !isColAxisSplit {
						sh3D := word + ":" + s[w2Start:j]
						emit(xlsxToken{kind: xlsxTokRef, sheet: sh3D, text: s[refStart:refEnd]})
						i = refEnd
						continue
					}
				}
			}
			if i < n && s[i] == '!' {
				i++
				refStart := i
				refEnd := xlsxScanRefAfterBang(s, refStart, r1c1)
				emit(xlsxToken{kind: xlsxTokRef, sheet: word, text: s[refStart:refEnd]})
				i = refEnd
				continue
			}
			if i < n && s[i] == '[' {
				bDepth := 0
				for i < n {
					if s[i] == '\'' && i+1 < n {
						i += 2
						continue
					}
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
			if !r1c1 && strings.HasPrefix(word, "$") && i < n && s[i] == ':' && (i+1 >= n || s[i+1] != '.') {
				isBadRefTail := func(pos int) bool {
					if pos >= n {
						return false
					}
					ch := s[pos]
					return (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || (ch >= '0' && ch <= '9') || ch == '_' || ch == '(' || ch == '!' || ch == '.'
				}
				if _, lEnd, okL := xlsxParseSingleA1At(word, 0); okL && lEnd == len(word) {
					if _, rEnd, okR := xlsxParseSingleA1At(s, i+1); okR && !isBadRefTail(rEnd) {
						emit(xlsxToken{kind: xlsxTokRef, text: s[start:rEnd]})
						i = rEnd
						continue
					}
				} else if _, _, lEnd, okL := xlsxParseColOnlyAt(word, 0); okL && lEnd == len(word) {
					if _, _, rEnd, okR := xlsxParseColOnlyAt(s, i+1); okR && !isBadRefTail(rEnd) {
						emit(xlsxToken{kind: xlsxTokRef, text: s[start:rEnd]})
						i = rEnd
						continue
					}
				} else if _, _, lEnd, okL := xlsxParseRowOnlyAt(word, 0); okL && lEnd == len(word) {
					if _, _, rEnd, okR := xlsxParseRowOnlyAt(s, i+1); okR && !isBadRefTail(rEnd) {
						emit(xlsxToken{kind: xlsxTokRef, text: s[start:rEnd]})
						i = rEnd
						continue
					}
				}
			}
			if !r1c1 && (i >= n || s[i] != '(') {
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

// xlsxNormalizeFuncName 将原始工作表函数名零分配规范化为大写并剥离_XLFN./_XLWS.前缀
// 入参: rawName 原始公式函数名
// 返回: string 规范化大写函数名
func xlsxNormalizeFuncName(rawName string) string {
	n := len(rawName)
	if n == 0 {
		return ""
	}
	fast := true
	if rawName[0] == '_' && n > 6 && (rawName[1] == 'X' || rawName[1] == 'x') {
		fast = false
	} else {
		for i := 0; i < n; i++ {
			c := rawName[i]
			if !((c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '_' || c == '.') {
				fast = false
				break
			}
		}
	}
	if fast {
		return rawName
	}
	fn := strings.ToUpper(strings.TrimSpace(rawName))
	fn = strings.TrimPrefix(fn, "_XLFN.")
	fn = strings.TrimPrefix(fn, "_XLWS.")
	return fn
}

// xlsxParseShiftableRef 预解析A1单格、区域、整列或整行引用文本及其绝对锁定标志以支持零分配求值与共享公式偏移
// 入参: ref 本地引用文本
// 返回: xlsxParsedRef 预解析引用结构
func xlsxParseShiftableRef(ref string) xlsxParsedRef {
	s := strings.TrimSpace(ref)
	if s == "" {
		return xlsxParsedRef{}
	}
	colon := strings.IndexByte(s, ':')
	if colon < 0 {
		a, next, ok := xlsxParseSingleA1At(s, 0)
		if !ok || next != len(s) {
			return xlsxParsedRef{}
		}
		return xlsxParsedRef{kind: 1, r0: int32(a[0]), c0: int32(a[1]), absR0: a[2] != 0, absC0: a[3] != 0}
	}
	p0 := strings.TrimSpace(s[:colon])
	p1 := strings.TrimSpace(s[colon+1:])
	if a0, n0, ok0 := xlsxParseSingleA1At(p0, 0); ok0 && n0 == len(p0) {
		if a1, n1, ok1 := xlsxParseSingleA1At(p1, 0); ok1 && n1 == len(p1) {
			return xlsxParsedRef{
				kind:  2,
				r0:    int32(a0[0]),
				c0:    int32(a0[1]),
				r1:    int32(a1[0]),
				c1:    int32(a1[1]),
				absR0: a0[2] != 0,
				absC0: a0[3] != 0,
				absR1: a1[2] != 0,
				absC1: a1[3] != 0,
			}
		}
	}
	if col0, abs0, n0, ok0 := xlsxParseColOnlyAt(p0, 0); ok0 && n0 == len(p0) {
		if col1, abs1, n1, ok1 := xlsxParseColOnlyAt(p1, 0); ok1 && n1 == len(p1) {
			return xlsxParsedRef{kind: 3, c0: int32(col0), c1: int32(col1), absC0: abs0, absC1: abs1}
		}
	}
	if row0, abs0, n0, ok0 := xlsxParseRowOnlyAt(p0, 0); ok0 && n0 == len(p0) {
		if row1, abs1, n1, ok1 := xlsxParseRowOnlyAt(p1, 0); ok1 && n1 == len(p1) {
			return xlsxParsedRef{kind: 4, r0: int32(row0), r1: int32(row1), absR0: abs0, absR1: abs1}
		}
	}
	return xlsxParsedRef{}
}

// xlsxNewFormulaEvalWithLinks 构造含外部工作簿缓存链接的公式求值器
// 入参: sheets 工作表指针切片, definedNames 命名常量与命名区域切片, externalLinks 外部工作簿缓存链接切片, date1904 是否启用1904日期历法
// 返回: *xlsxFormulaEval 公式求值器实例
func xlsxNewFormulaEvalWithLinks(sheets []*Sheet, definedNames []DefinedName, externalLinks []WorkbookExternalLink, date1904 bool) *xlsxFormulaEval {
	idx := make(map[string]int, len(sheets))
	estRows := 0
	for i, s := range sheets {
		if s != nil {
			idx[strings.ToLower(s.Name)] = i
			estRows += len(s.Rows)
		}
	}
	if estRows > 4096 {
		estRows = 4096
	}
	return &xlsxFormulaEval{
		sheets:          sheets,
		sheetIndex:      idx,
		definedNames:    definedNames,
		externalLinks:   externalLinks,
		date1904:        date1904,
		cache:           make(map[xlsxCellCoord]xlsxFormulaValue, estRows),
		rawCache:        make(map[xlsxCellCoord]xlsxFormulaValue),
		spillRanges:     make(map[xlsxCellCoord]xlsxCellRange),
		visiting:        make(map[xlsxCellCoord]bool, 16),
		astCache:        make(map[string]*xlsxExpr, estRows),
		regexCache:      make(map[string]*regexp.Regexp),
		vecIndices:      make(map[xlsxVecKey]*xlsxVecIndex),
		sharedTemplates: make(map[xlsxSharedKey]*xlsxSharedTemplate),
		sharedScanned:   make(map[int]bool),
	}
}

// xlsxCellHasFormula 判断单元格是否包含显式公式或未展开的共享公式从格定义
// 入参: c 目标单元格结构
// 返回: bool 单元格是否具备公式
func xlsxCellHasFormula(c Cell) bool {
	return c.Formula != "" || (strings.EqualFold(c.FormulaType, "shared") && c.FormulaSharedIdx >= 0)
}

// xlsxClearCellOldSpill 清除动态数组主格在旧SpillRef范围内残留的溢出从格并失效所在工作表的向量索引缓存
// 入参: ev 公式求值器, s 目标工作表, si 工作表0基索引, r 主格0基行号, c 主格0基列号, spillRef 旧溢出区域引用
func xlsxClearCellOldSpill(ev *xlsxFormulaEval, s *Sheet, si, r, c int, spillRef string) {
	if s == nil || spillRef == "" {
		return
	}
	rng, ok := xlsxParseRangeRef(spillRef)
	if !ok {
		return
	}
	for sr := rng.StartRow; sr <= rng.EndRow; sr++ {
		rm := s.Rows[sr]
		if rm == nil {
			continue
		}
		for sc := rng.StartCol; sc <= rng.EndCol; sc++ {
			if sr == r && sc == c {
				continue
			}
			ex, ok2 := rm[sc]
			if !ok2 || !ex.IsSpill || xlsxCellHasFormula(ex) {
				continue
			}
			if ex.Style == nil && ex.LinkURI == "" && ex.LinkLocation == "" {
				delete(rm, sc)
			} else {
				rm[sc] = Cell{
					Type:             CellEmpty,
					FormulaSharedIdx: -1,
					Style:            ex.Style,
					LinkURI:          ex.LinkURI,
					LinkLocation:     ex.LinkLocation,
					LinkTooltip:      ex.LinkTooltip,
				}
			}
			if ev != nil {
				k := xlsxCellCoord{sheet: si, row: sr, col: sc}
				delete(ev.cache, k)
				delete(ev.rawCache, k)
			}
		}
		if len(rm) == 0 {
			delete(s.Rows, sr)
		}
	}
	if ev != nil {
		delete(ev.spillRanges, xlsxCellCoord{sheet: si, row: r, col: c})
		ev.invalidateSheetVecIndices(si)
	}
}

// xlsxRandIntRange 在闭区间[ceil(loF),floor(hiF)]内生成安全无溢出的均匀随机整数
// 入参: loF 下界浮点数, hiF 上界浮点数
// 返回: float64 随机整数值, bool 区间是否合法
func xlsxRandIntRange(loF, hiF float64) (float64, bool) {
	if math.IsNaN(loF) || math.IsNaN(hiF) || math.IsInf(loF, 0) || math.IsInf(hiF, 0) {
		return 0, false
	}
	lo := math.Ceil(loF)
	hi := math.Floor(hiF)
	if lo > hi {
		return 0, false
	}
	if lo == hi {
		return lo, true
	}
	const minI64F = -9223372036854775808.0
	const maxI64SafeF = 9223372036854774784.0
	if lo >= minI64F && hi <= maxI64SafeF {
		loI := int64(lo)
		hiI := int64(hi)
		diff := uint64(hiI) - uint64(loI)
		if diff == math.MaxUint64 {
			return float64(int64(rand.Uint64())), true
		}
		return float64(int64(uint64(loI) + rand.Uint64N(diff+1))), true
	}
	span := hi - lo + 1.0
	if math.IsInf(span, 0) || span <= 0 {
		v := lo + rand.Float64()*(hi-lo)
		return math.Floor(v), true
	}
	v := math.Floor(lo + rand.Float64()*span)
	if v > hi {
		v = hi
	}
	return v, true
}

// xlsxEvalWorkbookContextWithCalcPal 在携带工作簿自定义调色板的前提下执行全工作簿公式求值与动态数组溢出写入
// 入参: ctx 取消Context，nil不检查取消, sheets 工作表指针切片, definedNames 命名常量与命名区域切片, externalLinks 外部工作簿缓存链接切片, date1904 是否启用1904日期历法, calcProps 工作簿计算属性, forceAll 是否强制重算已有缓存值的公式, pal 工作簿自定义索引调色板
// 返回: error Context取消错误
func xlsxEvalWorkbookContextWithCalcPal(ctx context.Context, sheets []*Sheet, definedNames []DefinedName, externalLinks []WorkbookExternalLink, date1904 bool, calcProps *WorkbookCalcProperties, forceAll bool, pal *[64][3]uint8) error {
	hasAny := false
	for _, s := range sheets {
		if s == nil {
			continue
		}
		if pal == nil && s.wb != nil && s.wb.IndexedColors != nil {
			pal = s.wb.IndexedColors
		}
		for _, cols := range s.Rows {
			for _, cell := range cols {
				hasFormula := cell.Formula != "" || (strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0)
				if hasFormula && (forceAll || (!cell.hasCachedValue && cell.Raw == "" && cell.Text == "")) {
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
					if cell.IsSpill && !xlsxCellHasFormula(cell) {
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
						continue
					}
					if cell.SpillRef != "" && xlsxCellHasFormula(cell) {
						cell.SpillRef = ""
						cols[c] = cell
					}
				}
				if len(cols) == 0 {
					delete(s.Rows, r)
				}
			}
		}
	}
	ev := xlsxNewFormulaEvalWithLinks(sheets, definedNames, externalLinks, date1904)
	ev.ctx = ctx
	ev.resolver = FormulaResolverFromContext(ctx)
	ev.palette = pal
	ev.r1c1Mode = calcProps != nil && strings.EqualFold(strings.TrimSpace(calcProps.RefMode), "R1C1")
	ev.preferCached = !forceAll
	maxIter := 1
	iterDelta := 0.001
	if calcProps != nil && calcProps.Iterate {
		ev.iterMode = true
		ev.iterPrev = make(map[xlsxCellCoord]xlsxFormulaValue)
		maxIter = calcProps.IterateCount
		if maxIter <= 0 {
			maxIter = 100
		}
		if calcProps.IterateDelta > 0 {
			iterDelta = calcProps.IterateDelta
		}
	}
	if !ev.iterMode && !ev.r1c1Mode && ev.resolver == nil && runtime.GOMAXPROCS(0) > 1 {
		done, err := xlsxEvalWorkbookLevelizedDAG(ctx, ev, sheets, date1904, forceAll)
		if err != nil {
			return err
		}
		if done {
			return nil
		}
	}
	for iter := 0; iter < maxIter; iter++ {
		if iter > 0 {
			for k, v := range ev.cache {
				ev.iterPrev[k] = v
			}
			ev.cache = make(map[xlsxCellCoord]xlsxFormulaValue)
			ev.rawCache = make(map[xlsxCellCoord]xlsxFormulaValue)
			ev.vecIndices = make(map[xlsxVecKey]*xlsxVecIndex)
			ev.preferCached = false
		}
		maxDiff := 0.0
		for si, s := range sheets {
			if s == nil {
				continue
			}
			rowKeys := make([]int, 0, len(s.Rows))
			for r := range s.Rows {
				rowKeys = append(rowKeys, r)
			}
			sort.Ints(rowKeys)
			var colKeys []int
			for _, r := range rowKeys {
				if ctx != nil {
					if err := ctx.Err(); err != nil {
						return err
					}
				}
				cols := s.Rows[r]
				colKeys = colKeys[:0]
				for c := range cols {
					colKeys = append(colKeys, c)
				}
				sort.Ints(colKeys)
				for _, c := range colKeys {
					cell, ok := cols[c]
					hasFormula := ok && (cell.Formula != "" || (strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0))
					if !hasFormula {
						continue
					}
					if iter == 0 && !forceAll && (cell.hasCachedValue || cell.Raw != "" || cell.Text != "") {
						continue
					}
					val := ev.evalCellRaw(si, r, c)
					if ev.abortErr != nil {
						return ev.abortErr
					}
					if ev.iterMode {
						scNow := ev.derefScalar(val)
						key := xlsxCellCoord{sheet: si, row: r, col: c}
						if prev, pok := ev.iterPrev[key]; pok {
							if scNow.kind == xlsxValNum && prev.kind == xlsxValNum {
								if d := math.Abs(scNow.num - prev.num); d > maxDiff {
									maxDiff = d
								}
							} else if scNow.kind != prev.kind || scNow.str != prev.str || scNow.bval != prev.bval {
								maxDiff = iterDelta + 1
							}
						} else {
							maxDiff = iterDelta + 1
						}
					}
					isLegacyCSE := strings.EqualFold(cell.FormulaType, "array") && cell.FormulaRef != "" && !cell.DynamicArray
					if isLegacyCSE {
						xlsxApplyLegacyCSEArray(ev, s, si, r, c, cell.FormulaRef, val, date1904)
						continue
					}
					if val.kind == xlsxValArray && (val.rows > 1 || val.cols > 1) {
						if cell.SpillRef != "" {
							xlsxClearCellOldSpill(ev, s, si, r, c, cell.SpillRef)
						}
						xlsxApplyDynamicSpill(ev, s, si, r, c, val, date1904)
						continue
					}
					if cell.SpillRef != "" {
						xlsxClearCellOldSpill(ev, s, si, r, c, cell.SpillRef)
						cell.SpillRef = ""
					}
					if cell.DynamicArray {
						cell.DynamicArray = false
						if strings.EqualFold(cell.FormulaType, "array") {
							cell.FormulaType = ""
							cell.FormulaRef = ""
						}
					}
					sc := ev.derefScalar(val)
					delete(ev.rawCache, xlsxCellCoord{sheet: si, row: r, col: c})
					delete(ev.spillRanges, xlsxCellCoord{sheet: si, row: r, col: c})
					xlsxWriteFormulaResultToCell(s, r, c, &cell, sc, date1904, ev.palette)
					cols[c] = cell
					ev.invalidateVecIndices(si, r, c)
				}
			}
		}
		if !ev.iterMode || (iter > 0 && maxDiff <= iterDelta) {
			break
		}
	}
	return nil
}

// xlsxBuildFormulaIndices 按工作表构建列级有序公式行号索引，消除大范围依赖收集的全表扫描退化
// 入参: sheets 工作表切片
// 返回: []xlsxSheetFormulaIndex 各工作表对应的列级公式行号索引
func xlsxBuildFormulaIndices(sheets []*Sheet) []xlsxSheetFormulaIndex {
	res := make([]xlsxSheetFormulaIndex, len(sheets))
	for si, s := range sheets {
		if s == nil || len(s.Rows) == 0 {
			continue
		}
		var colRows map[int][]int
		for r, cols := range s.Rows {
			for c, cell := range cols {
				if xlsxCellHasFormula(cell) || cell.IsSpill {
					if colRows == nil {
						colRows = make(map[int][]int, 8)
					}
					colRows[c] = append(colRows[c], r)
				}
			}
		}
		for c, rows := range colRows {
			sort.Ints(rows)
			colRows[c] = rows
		}
		res[si] = xlsxSheetFormulaIndex{colRows: colRows}
	}
	return res
}

// xlsxExprIsDynamicArray 判断公式AST是否显式使用现代动态数组函数、数组常量、溢出引用或Trim Reference
// 入参: node 公式AST节点
// 返回: bool 是否属于现代动态数组公式
func xlsxExprIsDynamicArray(node *xlsxExpr) bool {
	return xlsxExprIsDynamicArrayDepth(node, 0)
}

// xlsxExprIsDynamicArrayDepth 带递归深度上限保护地判断公式AST是否属于现代动态数组公式
// 入参: node 公式AST节点, depth 当前递归深度
// 返回: bool 是否属于现代动态数组公式
func xlsxExprIsDynamicArrayDepth(node *xlsxExpr, depth int) bool {
	if node == nil {
		return false
	}
	if depth >= xlsxMaxASTWalkDepth {
		return true
	}
	switch node.kind {
	case xlsxExprArray, xlsxExprSpill:
		return true
	case xlsxExprRange:
		if node.op == ".:" || node.op == ":." || node.op == ".:." {
			return true
		}
		return xlsxExprIsDynamicArrayDepth(node.left, depth+1) || xlsxExprIsDynamicArrayDepth(node.right, depth+1)
	case xlsxExprCall:
		switch xlsxNormalizeFuncName(node.name) {
		case "SEQUENCE", "FILTER", "UNIQUE", "SORT", "SORTBY", "XLOOKUP", "XMATCH",
			"VSTACK", "HSTACK", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "TOCOL", "TOROW",
			"WRAPROWS", "WRAPCOLS", "EXPAND", "RANDARRAY", "TEXTSPLIT", "GROUPBY", "PIVOTBY",
			"TRIMRANGE", "MAP", "SCAN", "REDUCE", "BYROW", "BYCOL", "MAKEARRAY", "LET", "LAMBDA",
			"STOCKHISTORY", "TRANSPOSE", "MMULT", "MINVERSE", "MUNIT", "LINEST", "LOGEST",
			"TREND", "GROWTH", "FREQUENCY", "MODE.MULT", "REGEXEXTRACT", "FILTERXML":
			return true
		}
		for _, a := range node.args {
			if xlsxExprIsDynamicArrayDepth(a, depth+1) {
				return true
			}
		}
		return false
	case xlsxExprUnary, xlsxExprPercent, xlsxExprImplicit:
		return xlsxExprIsDynamicArrayDepth(node.left, depth+1)
	case xlsxExprBinary, xlsxExprIntersect:
		return xlsxExprIsDynamicArrayDepth(node.left, depth+1) || xlsxExprIsDynamicArrayDepth(node.right, depth+1)
	case xlsxExprUnion:
		for _, a := range node.args {
			if xlsxExprIsDynamicArrayDepth(a, depth+1) {
				return true
			}
		}
		return false
	case xlsxExprInvoke:
		return true
	}
	return false
}

// xlsxEvalDAGNode 直接基于预解析AST与共享偏移求值拓扑层节点，设置visiting自引用保护并兼容传统非动态数组公式隐式交集
// 入参: we 公式求值器, nd 预解析的DAG节点
// 返回: xlsxFormulaValue 保留动态数组结构的原始求值结果
func xlsxEvalDAGNode(we *xlsxFormulaEval, nd *xlsxDAGNode) xlsxFormulaValue {
	we.visiting[nd.coord] = true
	defer func() {
		delete(we.visiting, nd.coord)
		we.refRowDelta = 0
		we.refColDelta = 0
	}()
	we.refRowDelta = nd.dr
	we.refColDelta = nd.dc
	rawVal := we.evalExpr(nd.ast, nd.coord.sheet, nd.coord.row, nd.coord.col)
	cell := we.sheets[nd.coord.sheet].Rows[nd.coord.row][nd.coord.col]
	isLegacyScalar := !cell.DynamicArray && !strings.EqualFold(cell.FormulaType, "array") && !xlsxExprIsDynamicArray(nd.ast)
	if rawVal.kind == xlsxValRef && (rawVal.ref.endRow > rawVal.ref.startRow || rawVal.ref.endCol > rawVal.ref.startCol || rawVal.ref.sheetSpan > 0) {
		if isLegacyScalar {
			return we.applyImplicitIntersection(rawVal, nd.coord.row, nd.coord.col)
		}
		if mat, ec := we.expandToMatrix(rawVal); ec == "" && len(mat) > 0 {
			rawVal = xlsxMatrixToArrayValue(mat)
		}
	} else if isLegacyScalar && rawVal.kind == xlsxValArray && (rawVal.rows > 1 || rawVal.cols > 1) {
		prevImp, prevMiss := we.implicitMode, we.implicitMissed
		we.implicitMode = true
		we.implicitMissed = false
		impVal := we.evalExpr(nd.ast, nd.coord.sheet, nd.coord.row, nd.coord.col)
		missed := we.implicitMissed
		we.implicitMode, we.implicitMissed = prevImp, prevMiss
		if !missed {
			if impVal.kind == xlsxValRef && (impVal.ref.endRow > impVal.ref.startRow || impVal.ref.endCol > impVal.ref.startCol || impVal.ref.sheetSpan > 0) {
				return we.applyImplicitIntersection(impVal, nd.coord.row, nd.coord.col)
			}
			if impVal.kind != xlsxValArray || (impVal.rows <= 1 && impVal.cols <= 1) {
				return impVal
			}
		}
	}
	if rawVal.kind == xlsxValRef {
		rawVal = we.derefScalar(rawVal)
	}
	return rawVal
}

// xlsxEvalWorkbookLevelizedDAG 对无动态引用且无环的公式DAG按CSR建图与Kahn拓扑分层多核并发求值，含环或溢出节点自动安全回退串行
// 入参: ctx 取消Context, ev 主公式求值器, sheets 工作表列表, date1904 是否启用1904日期历法, forceAll 是否强制全量重算
// 返回: bool 是否已完成全部公式求值（false表示检测到动态引用需回退串行）, error Context取消错误
func xlsxEvalWorkbookLevelizedDAG(ctx context.Context, ev *xlsxFormulaEval, sheets []*Sheet, date1904, forceAll bool) (bool, error) {
	var nodes []xlsxDAGNode
	fidx := make([]xlsxSheetFormulaIndex, len(sheets))
	for si, s := range sheets {
		ev.ensureSharedTemplates(si)
		if s == nil || len(s.Rows) == 0 {
			continue
		}
		rowKeys := make([]int, 0, len(s.Rows))
		for r := range s.Rows {
			rowKeys = append(rowKeys, r)
		}
		sort.Ints(rowKeys)
		var colKeys []int
		var colRows map[int][]int
		for _, r := range rowKeys {
			if ctx != nil {
				if err := ctx.Err(); err != nil {
					return false, err
				}
			}
			cols := s.Rows[r]
			colKeys = colKeys[:0]
			for c := range cols {
				colKeys = append(colKeys, c)
			}
			sort.Ints(colKeys)
			for _, c := range colKeys {
				cell, ok := cols[c]
				hasShared := ok && strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0
				if !ok || (cell.Formula == "" && !hasShared) {
					continue
				}
				if !forceAll && (cell.hasCachedValue || cell.Raw != "" || cell.Text != "") {
					continue
				}
				if cell.DynamicArray || (strings.EqualFold(cell.FormulaType, "array") && cell.FormulaRef != "") {
					return false, nil
				}
				var ast *xlsxExpr
				dr, dc := 0, 0
				if hasShared {
					if sAST, sdr, sdc, sok := ev.resolveSharedTemplate(si, r, c, cell); sok {
						ast = sAST
						dr, dc = sdr, sdc
					}
				}
				if ast == nil && cell.Formula != "" {
					ast = ev.parseCached(cell.Formula)
				}
				if ast == nil {
					continue
				}
				if colRows == nil {
					colRows = make(map[int][]int, 8)
				}
				colRows[c] = append(colRows[c], r)
				nodes = append(nodes, xlsxDAGNode{coord: xlsxCellCoord{sheet: si, row: r, col: c}, ast: ast, dr: dr, dc: dc})
			}
		}
		fidx[si] = xlsxSheetFormulaIndex{colRows: colRows}
	}
	n := len(nodes)
	if n < 128 {
		return false, nil
	}
	for _, tmpl := range ev.sharedTemplates {
		if tmpl != nil && tmpl.masterFormula != "" && tmpl.ast == nil {
			tmpl.ast = ev.parseCached(tmpl.masterFormula)
		}
	}
	coordToIdx := make(map[xlsxCellCoord]int, n)
	for i := range n {
		coordToIdx[nodes[i].coord] = i
	}
	inDegree := make([]int, n)
	outCount := make([]int, n)
	edgeSrc := make([]int, 0, n*2)
	edgeDst := make([]int, 0, n*2)
	seen := make([]int, n)
	var depsBuf []int
	for i := range n {
		if i&255 == 0 && ctx != nil {
			if err := ctx.Err(); err != nil {
				return false, err
			}
		}
		nd := &nodes[i]
		depsBuf = depsBuf[:0]
		prevDR, prevDC := ev.refRowDelta, ev.refColDelta
		ev.refRowDelta, ev.refColDelta = nd.dr, nd.dc
		safe := xlsxCollectDAGDeps(ev, fidx, nd.ast, nd.coord.sheet, coordToIdx, seen, i+1, &depsBuf, 0)
		ev.refRowDelta, ev.refColDelta = prevDR, prevDC
		if !safe {
			return false, nil
		}
		for _, depIdx := range depsBuf {
			if depIdx == i {
				inDegree[i]++
				continue
			}
			edgeSrc = append(edgeSrc, depIdx)
			edgeDst = append(edgeDst, i)
			outCount[depIdx]++
			inDegree[i]++
		}
	}
	outHead := make([]int, n+1)
	for i := range n {
		outHead[i+1] = outHead[i] + outCount[i]
	}
	outEdges := make([]int, len(edgeSrc))
	outCur := make([]int, n)
	copy(outCur, outHead[:n])
	for ei := range edgeSrc {
		src := edgeSrc[ei]
		outEdges[outCur[src]] = edgeDst[ei]
		outCur[src]++
	}
	if len(ev.cache) == 0 {
		ev.cache = make(map[xlsxCellCoord]xlsxFormulaValue, n)
	}
	curLevel := make([]int, 0, n)
	for i := range n {
		if inDegree[i] == 0 {
			curLevel = append(curLevel, i)
		}
	}
	evaluated := make([]bool, n)
	evalCount := 0
	var nextLevel []int
	var levelRes []xlsxDAGLevelResult
	var vecMu sync.RWMutex
	maxWorkers := runtime.GOMAXPROCS(0)
	workerPool := make([]*xlsxFormulaEval, 0, maxWorkers)
	abortedBySpill := false
	for len(curLevel) > 0 {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return false, err
			}
		}
		levelLen := len(curLevel)
		if cap(levelRes) < levelLen {
			levelRes = make([]xlsxDAGLevelResult, levelLen)
		} else {
			levelRes = levelRes[:levelLen]
		}
		workers := min(maxWorkers, levelLen/64)
		if workers >= 2 {
			for len(workerPool) < workers {
				workerPool = append(workerPool, &xlsxFormulaEval{
					ctx:             ev.ctx,
					palette:         ev.palette,
					sheets:          ev.sheets,
					sheetIndex:      ev.sheetIndex,
					definedNames:    ev.definedNames,
					externalLinks:   ev.externalLinks,
					date1904:        ev.date1904,
					r1c1Mode:        ev.r1c1Mode,
					cache:           make(map[xlsxCellCoord]xlsxFormulaValue, 4),
					rawCache:        make(map[xlsxCellCoord]xlsxFormulaValue, 4),
					spillRanges:     make(map[xlsxCellCoord]xlsxCellRange),
					visiting:        make(map[xlsxCellCoord]bool, 4),
					astCache:        make(map[string]*xlsxExpr, 4),
					regexCache:      make(map[string]*regexp.Regexp),
					vecIndices:      nil,
					sharedTemplates: ev.sharedTemplates,
					sharedScanned:   ev.sharedScanned,
					preferCached:    ev.preferCached,
					sharedVecMu:     &vecMu,
					sharedVec:       ev.vecIndices,
				})
			}
			for wi := range workers {
				we := workerPool[wi]
				clear(we.cache)
				clear(we.rawCache)
				clear(we.visiting)
				clear(we.spillRanges)
				for k, v := range ev.spillRanges {
					we.spillRanges[k] = v
				}
			}
			var errMu sync.Mutex
			var firstErr error
			recordErr := func(e error) {
				if e == nil {
					return
				}
				errMu.Lock()
				if firstErr == nil {
					firstErr = e
				}
				errMu.Unlock()
			}
			runSlice := func(wIdx, start, end int) {
				we := workerPool[wIdx]
				we.parentCache = ev.cache
				we.parentRawCache = ev.rawCache
				we.parentAST = ev.astCache
				we.abortErr = nil
				for pos := start; pos < end; pos++ {
					if pos&63 == 0 && ctx != nil {
						if cerr := ctx.Err(); cerr != nil {
							recordErr(cerr)
							return
						}
					}
					nd := &nodes[curLevel[pos]]
					val := xlsxEvalDAGNode(we, nd)
					if we.abortErr != nil {
						recordErr(we.abortErr)
						return
					}
					if val.kind == xlsxValArray && (val.rows > 1 || val.cols > 1) {
						levelRes[pos] = xlsxDAGLevelResult{rawVal: val, isSpill: true}
						continue
					}
					sc := we.derefScalar(val)
					sh := sheets[nd.coord.sheet]
					cell := sh.Rows[nd.coord.row][nd.coord.col]
					cell.SpillRef = ""
					xlsxWriteFormulaResultToCell(sh, nd.coord.row, nd.coord.col, &cell, sc, date1904, we.palette)
					levelRes[pos] = xlsxDAGLevelResult{rawVal: val, scalar: sc, cell: cell}
				}
			}
			var wg sync.WaitGroup
			for w := 1; w < workers; w++ {
				start := w * levelLen / workers
				end := (w + 1) * levelLen / workers
				wg.Add(1)
				go func(wi, s, e int) {
					defer wg.Done()
					runSlice(wi, s, e)
				}(w, start, end)
			}
			runSlice(0, 0, levelLen/workers)
			wg.Wait()
			if firstErr != nil {
				return false, firstErr
			}
		} else {
			for pos, idx := range curLevel {
				if ctx != nil {
					if err := ctx.Err(); err != nil {
						return false, err
					}
				}
				nd := &nodes[idx]
				val := xlsxEvalDAGNode(ev, nd)
				if ev.abortErr != nil {
					return false, ev.abortErr
				}
				if val.kind == xlsxValArray && (val.rows > 1 || val.cols > 1) {
					levelRes[pos] = xlsxDAGLevelResult{rawVal: val, isSpill: true}
					abortedBySpill = true
					break
				}
				sc := ev.derefScalar(val)
				sh := sheets[nd.coord.sheet]
				cell := sh.Rows[nd.coord.row][nd.coord.col]
				cell.SpillRef = ""
				xlsxWriteFormulaResultToCell(sh, nd.coord.row, nd.coord.col, &cell, sc, date1904, ev.palette)
				levelRes[pos] = xlsxDAGLevelResult{rawVal: val, scalar: sc, cell: cell}
			}
		}
		if !abortedBySpill {
			for pos := range curLevel {
				if levelRes[pos].isSpill {
					abortedBySpill = true
					break
				}
			}
		}
		if abortedBySpill {
			clear(ev.cache)
			clear(ev.rawCache)
			clear(ev.vecIndices)
			clear(ev.spillRanges)
			for i := range n {
				if !evaluated[i] {
					continue
				}
				evaluated[i] = false
				nd := &nodes[i]
				s := sheets[nd.coord.sheet]
				if cols := s.Rows[nd.coord.row]; cols != nil {
					if cell, ok := cols[nd.coord.col]; ok {
						cell.hasCachedValue = false
						cell.Raw = ""
						cell.Text = ""
						cell.Type = CellEmpty
						cell.SpillRef = ""
						cols[nd.coord.col] = cell
					}
				}
			}
			evalCount = 0
			break
		}
		for pos, idx := range curLevel {
			nd := &nodes[idx]
			res := &levelRes[pos]
			s := sheets[nd.coord.sheet]
			cols := s.Rows[nd.coord.row]
			if orig := cols[nd.coord.col]; orig.SpillRef != "" {
				xlsxClearCellOldSpill(ev, s, nd.coord.sheet, nd.coord.row, nd.coord.col, orig.SpillRef)
			}
			if res.cell.DynamicArray {
				res.cell.DynamicArray = false
				if strings.EqualFold(res.cell.FormulaType, "array") {
					res.cell.FormulaType = ""
					res.cell.FormulaRef = ""
				}
			}
			if res.rawVal.kind >= xlsxValRef {
				ev.rawCache[nd.coord] = res.rawVal
			} else {
				delete(ev.rawCache, nd.coord)
			}
			ev.cache[nd.coord] = res.scalar
			cols[nd.coord.col] = res.cell
			ev.invalidateVecIndices(nd.coord.sheet, nd.coord.row, nd.coord.col)
			evaluated[idx] = true
			evalCount++
		}
		nextLevel = nextLevel[:0]
		for _, u := range curLevel {
			for ei := outHead[u]; ei < outHead[u+1]; ei++ {
				v := outEdges[ei]
				inDegree[v]--
				if inDegree[v] == 0 {
					nextLevel = append(nextLevel, v)
				}
			}
		}
		if len(nextLevel) > 1 {
			sort.Ints(nextLevel)
		}
		curLevel, nextLevel = nextLevel, curLevel[:0]
	}
	if evalCount < n {
		for i := range n {
			if evaluated[i] {
				continue
			}
			if ctx != nil {
				if err := ctx.Err(); err != nil {
					return false, err
				}
			}
			nd := &nodes[i]
			val := ev.evalCellRaw(nd.coord.sheet, nd.coord.row, nd.coord.col)
			if ev.abortErr != nil {
				return false, ev.abortErr
			}
			s := sheets[nd.coord.sheet]
			cols := s.Rows[nd.coord.row]
			cell := cols[nd.coord.col]
			isLegacyCSE := strings.EqualFold(cell.FormulaType, "array") && cell.FormulaRef != "" && !cell.DynamicArray
			if isLegacyCSE {
				xlsxApplyLegacyCSEArray(ev, s, nd.coord.sheet, nd.coord.row, nd.coord.col, cell.FormulaRef, val, date1904)
				continue
			}
			if val.kind == xlsxValArray && (val.rows > 1 || val.cols > 1) {
				if cell.SpillRef != "" {
					xlsxClearCellOldSpill(ev, s, nd.coord.sheet, nd.coord.row, nd.coord.col, cell.SpillRef)
				}
				xlsxApplyDynamicSpill(ev, s, nd.coord.sheet, nd.coord.row, nd.coord.col, val, date1904)
				continue
			}
			if cell.SpillRef != "" {
				xlsxClearCellOldSpill(ev, s, nd.coord.sheet, nd.coord.row, nd.coord.col, cell.SpillRef)
				cell.SpillRef = ""
			}
			if cell.DynamicArray {
				cell.DynamicArray = false
				if strings.EqualFold(cell.FormulaType, "array") {
					cell.FormulaType = ""
					cell.FormulaRef = ""
				}
			}
			sc := ev.derefScalar(val)
			delete(ev.rawCache, nd.coord)
			delete(ev.spillRanges, nd.coord)
			xlsxWriteFormulaResultToCell(s, nd.coord.row, nd.coord.col, &cell, sc, date1904, ev.palette)
			cols[nd.coord.col] = cell
			ev.invalidateVecIndices(nd.coord.sheet, nd.coord.row, nd.coord.col)
		}
	}
	return true, nil
}

// xlsxCollectDAGDeps 借助列级公式索引提取AST依赖节点并检查是否存在动态引用或易失随机函数以判定能否并发求值
// 入参: ev 公式求值器, fidx 工作表公式列索引切片, node 当前公式AST节点, sheetIdx 当前工作表0基索引, coordToIdx 待求值坐标映射, seen 去重标记切片, stamp 当前去重戳, deps 输出上游节点下标切片指针, depth 当前递归深度
// 返回: bool 该表达式是否静态可确定依赖且适合并发DAG求值
func xlsxCollectDAGDeps(ev *xlsxFormulaEval, fidx []xlsxSheetFormulaIndex, node *xlsxExpr, sheetIdx int, coordToIdx map[xlsxCellCoord]int, seen []int, stamp int, deps *[]int, depth int) bool {
	if node == nil {
		return true
	}
	if depth > 32 {
		return false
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
			if r0 == r1 && c0 == c1 {
				if dIdx, ok := coordToIdx[xlsxCellCoord{sheet: si, row: r0, col: c0}]; ok && seen[dIdx] != stamp {
					seen[dIdx] = stamp
					*deps = append(*deps, dIdx)
				}
				continue
			}
			colMap := fidx[si].colRows
			if len(colMap) == 0 {
				continue
			}
			if c1-c0+1 <= len(colMap) {
				for c := c0; c <= c1; c++ {
					rows := colMap[c]
					if len(rows) == 0 {
						continue
					}
					pos := sort.SearchInts(rows, r0)
					for pos < len(rows) && rows[pos] <= r1 {
						if dIdx, ok := coordToIdx[xlsxCellCoord{sheet: si, row: rows[pos], col: c}]; ok && seen[dIdx] != stamp {
							seen[dIdx] = stamp
							*deps = append(*deps, dIdx)
						}
						pos++
					}
				}
			} else {
				for c, rows := range colMap {
					if c < c0 || c > c1 || len(rows) == 0 {
						continue
					}
					pos := sort.SearchInts(rows, r0)
					for pos < len(rows) && rows[pos] <= r1 {
						if dIdx, ok := coordToIdx[xlsxCellCoord{sheet: si, row: rows[pos], col: c}]; ok && seen[dIdx] != stamp {
							seen[dIdx] = stamp
							*deps = append(*deps, dIdx)
						}
						pos++
					}
				}
			}
		}
	}
	isMultiOperand := func(sub *xlsxExpr) bool {
		if sub == nil {
			return false
		}
		switch sub.kind {
		case xlsxExprArray, xlsxExprSpill, xlsxExprUnion:
			return true
		case xlsxExprRef:
			if rng, ok := ev.resolveExprRef(sheetIdx, sub); ok {
				return rng.endRow > rng.startRow || rng.endCol > rng.startCol || rng.sheetSpan > 0
			}
		case xlsxExprRange:
			return true
		}
		return false
	}
	switch node.kind {
	case xlsxExprRef:
		if rng, ok := ev.resolveExprRef(sheetIdx, node); ok {
			addRange(rng)
		}
		return true
	case xlsxExprRange:
		if node.op == ".:" || node.op == ":." || node.op == ".:." {
			return false
		}
		if node.left != nil && node.right != nil && node.left.kind == xlsxExprRef && node.right.kind == xlsxExprRef {
			lRng, ok1 := ev.resolveExprRef(sheetIdx, node.left)
			rRng, ok2 := ev.resolveExprRef(sheetIdx, node.right)
			if ok1 && ok2 {
				if node.right.sheetRef != "" && (lRng.sheet != rRng.sheet || lRng.sheetSpan != rRng.sheetSpan || lRng.extLinkIdx != rRng.extLinkIdx) {
					return true
				}
				addRange(xlsxCellRange{
					sheet:      lRng.sheet,
					sheetSpan:  lRng.sheetSpan,
					extLinkIdx: lRng.extLinkIdx,
					startRow:   min(lRng.startRow, rRng.startRow),
					startCol:   min(lRng.startCol, rRng.startCol),
					endRow:     max(lRng.endRow, rRng.endRow),
					endCol:     max(lRng.endCol, rRng.endCol),
				})
				return true
			}
		}
		return false
	case xlsxExprName:
		if strings.IndexByte(node.name, '[') >= 0 {
			return false
		}
		if dn := ev.lookupDefinedName(node.name, sheetIdx); dn != nil && strings.TrimSpace(dn.Formula) != "" {
			prevDR, prevDC := ev.refRowDelta, ev.refColDelta
			ev.refRowDelta, ev.refColDelta = 0, 0
			ok := xlsxCollectDAGDeps(ev, fidx, ev.parseCached(dn.Formula), sheetIdx, coordToIdx, seen, stamp, deps, depth+1)
			ev.refRowDelta, ev.refColDelta = prevDR, prevDC
			return ok
		}
		return true
	case xlsxExprSpill, xlsxExprArray:
		return false
	case xlsxExprUnary, xlsxExprPercent:
		if isMultiOperand(node.left) {
			return false
		}
		return xlsxCollectDAGDeps(ev, fidx, node.left, sheetIdx, coordToIdx, seen, stamp, deps, depth+1)
	case xlsxExprImplicit:
		return xlsxCollectDAGDeps(ev, fidx, node.left, sheetIdx, coordToIdx, seen, stamp, deps, depth+1)
	case xlsxExprBinary:
		if isMultiOperand(node.left) || isMultiOperand(node.right) {
			return false
		}
		return xlsxCollectDAGDeps(ev, fidx, node.left, sheetIdx, coordToIdx, seen, stamp, deps, depth+1) && xlsxCollectDAGDeps(ev, fidx, node.right, sheetIdx, coordToIdx, seen, stamp, deps, depth+1)
	case xlsxExprIntersect:
		return xlsxCollectDAGDeps(ev, fidx, node.left, sheetIdx, coordToIdx, seen, stamp, deps, depth+1) && xlsxCollectDAGDeps(ev, fidx, node.right, sheetIdx, coordToIdx, seen, stamp, deps, depth+1)
	case xlsxExprUnion:
		for _, a := range node.args {
			if !xlsxCollectDAGDeps(ev, fidx, a, sheetIdx, coordToIdx, seen, stamp, deps, depth+1) {
				return false
			}
		}
		return true
	case xlsxExprCall:
		if ev.lookupDefinedName(node.name, sheetIdx) != nil {
			return false
		}
		fn := xlsxNormalizeFuncName(node.name)
		switch fn {
		case "INDIRECT", "OFFSET", "RAND", "RANDBETWEEN", "RANDARRAY", "CELL", "INFO", "GETPIVOTDATA",
			"SEQUENCE", "FILTER", "UNIQUE", "SORT", "SORTBY", "TOCOL", "TOROW", "WRAPCOLS", "WRAPROWS",
			"VSTACK", "HSTACK", "EXPAND", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "TEXTSPLIT",
			"MMULT", "TRANSPOSE", "MUNIT", "MINVERSE", "FREQUENCY", "LINEST", "LOGEST", "TREND", "GROWTH",
			"MAKEARRAY", "BYROW", "BYCOL", "MAP", "SCAN", "REDUCE", "LAMBDA", "LET",
			"GROUPBY", "PIVOTBY", "TRIMRANGE", "XLOOKUP", "XMATCH", "INDEX", "ROW", "COLUMN",
			"REGEXEXTRACT", "MODE.MULT", "STOCKHISTORY", "FILTERXML", "CHOOSE",
			"WEBSERVICE", "IMAGE", "TRANSLATE", "DETECTLANGUAGE", "RTD",
			"CUBEVALUE", "CUBEMEMBER", "CUBESET", "CUBESETCOUNT", "CUBERANKEDMEMBER", "CUBEMEMBERPROPERTY", "CUBEKPIMEMBER":
			return false
		case "IF", "IFS", "SWITCH", "IFERROR", "IFNA", "NPV":
			for _, a := range node.args {
				if isMultiOperand(a) {
					return false
				}
			}
		case "SUMIF", "AVERAGEIF":
			if len(node.args) >= 3 {
				resolveStaticRange := func(expr *xlsxExpr) (xlsxCellRange, bool) {
					if expr == nil {
						return xlsxCellRange{}, false
					}
					if expr.kind == xlsxExprRef {
						return ev.resolveExprRef(sheetIdx, expr)
					}
					if expr.kind == xlsxExprRange && expr.left != nil && expr.right != nil && expr.left.kind == xlsxExprRef && expr.right.kind == xlsxExprRef {
						lRng, ok1 := ev.resolveExprRef(sheetIdx, expr.left)
						rRng, ok2 := ev.resolveExprRef(sheetIdx, expr.right)
						if ok1 && ok2 {
							return xlsxCellRange{
								sheet:      lRng.sheet,
								sheetSpan:  lRng.sheetSpan,
								extLinkIdx: lRng.extLinkIdx,
								startRow:   min(lRng.startRow, rRng.startRow),
								startCol:   min(lRng.startCol, rRng.startCol),
								endRow:     max(lRng.endRow, rRng.endRow),
								endCol:     max(lRng.endCol, rRng.endCol),
							}, true
						}
					}
					return xlsxCellRange{}, false
				}
				critRng, ok1 := resolveStaticRange(node.args[0])
				sumRng, ok2 := resolveStaticRange(node.args[2])
				if !ok1 || !ok2 || critRng.sheetSpan != 0 || sumRng.sheetSpan != 0 {
					return false
				}
				sr0, sc0 := min(sumRng.startRow, sumRng.endRow), min(sumRng.startCol, sumRng.endCol)
				cr0, cc0, cr1, cc1 := critRng.startRow, critRng.startCol, critRng.endRow, critRng.endCol
				if critRng.extLinkIdx == 0 && critRng.sheet >= 0 && critRng.sheet < len(ev.sheets) && ev.sheets[critRng.sheet] != nil {
					cr0, cc0, cr1, cc1 = ev.clampRange(ev.sheets[critRng.sheet], critRng)
				}
				if cr1 >= cr0 && cc1 >= cc0 {
					addRange(xlsxCellRange{
						sheet:      sumRng.sheet,
						extLinkIdx: sumRng.extLinkIdx,
						startRow:   sr0,
						startCol:   sc0,
						endRow:     min(xlsxMaxRowIdx, sr0+(cr1-cr0)),
						endCol:     min(xlsxMaxColIdx, sc0+(cc1-cc0)),
					})
				}
			}
		default:
			if xlsxLiftableScalarFuncs[fn] {
				for _, a := range node.args {
					if isMultiOperand(a) {
						return false
					}
				}
			}
		}
		for _, a := range node.args {
			if !xlsxCollectDAGDeps(ev, fidx, a, sheetIdx, coordToIdx, seen, stamp, deps, depth+1) {
				return false
			}
		}
		return true
	case xlsxExprInvoke:
		return false
	}
	return true
}

// xlsxColNameToIndexSkipDollar 原地跳过'$'符号解析Excel列字母为0基列号（零分配）
// 入参: s 原始列引用字符串（可含'$'）
// 返回: int 0基列号, bool 是否为合法纯列字母引用
func xlsxColNameToIndexSkipDollar(s string) (int, bool) {
	col := 0
	hasLetter := false
	for i := 0; i < len(s); i++ {
		c := s[i]
		if c == '$' {
			continue
		}
		if c >= 'a' && c <= 'z' {
			c -= 'a' - 'A'
		}
		if c < 'A' || c > 'Z' {
			return 0, false
		}
		hasLetter = true
		col = col*26 + int(c-'A'+1)
		if col-1 > xlsxMaxColIdx {
			return 0, false
		}
	}
	if !hasLetter {
		return 0, false
	}
	return col - 1, true
}

// xlsxParseRowNumSkipDollar 原地跳过'$'符号解析Excel 1基正整数行号（零分配）
// 入参: s 原始行引用字符串（可含'$'）
// 返回: int 1基正整数行号, bool 是否为合法纯数字行引用
func xlsxParseRowNumSkipDollar(s string) (int, bool) {
	row := 0
	hasDigit := false
	for i := 0; i < len(s); i++ {
		c := s[i]
		if c == '$' {
			continue
		}
		if c < '0' || c > '9' {
			return 0, false
		}
		hasDigit = true
		row = row*10 + int(c-'0')
		if row > xlsxMaxRowIdx+1 {
			return 0, false
		}
	}
	if !hasDigit || row < 1 {
		return 0, false
	}
	return row, true
}

// xlsxFormulaHasNestedSubtotal 检测公式字符串中是否嵌套调用SUBTOTAL或AGGREGATE函数（跳过字符串字面量）
// 入参: formula 单元格公式文本, checkAggregate 是否同时检测AGGREGATE调用
// 返回: bool 是否包含嵌套汇总函数调用
func xlsxFormulaHasNestedSubtotal(formula string, checkAggregate bool) bool {
	if formula == "" {
		return false
	}
	inStr := false
	n := len(formula)
	for i := 0; i < n; {
		ch := formula[i]
		if ch == '"' {
			inStr = !inStr
			i++
			continue
		}
		if !inStr && ((ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || ch == '_') {
			start := i
			for i < n {
				c := formula[i]
				if (c >= 'A' && c <= 'Z') || (c >= 'a' && c <= 'z') || (c >= '0' && c <= '9') || c == '_' || c == '.' {
					i++
					continue
				}
				break
			}
			j := i
			for j < n && formula[j] == ' ' {
				j++
			}
			if j < n && formula[j] == '(' {
				name := strings.ToUpper(formula[start:i])
				name = strings.TrimPrefix(name, "_XLFN.")
				name = strings.TrimPrefix(name, "_XLWS.")
				if name == "SUBTOTAL" || (checkAggregate && name == "AGGREGATE") {
					return true
				}
			}
			continue
		}
		i++
	}
	return false
}

// xlsxSheetRowIsFilterHidden 判断隐藏行是否落在工作表或超级表的自动筛选数据区内（属于筛选隐藏而非手动隐藏）
// 入参: sh 目标工作表, row 零基行号
// 返回: bool 该行是否因自动筛选被隐藏
func xlsxSheetRowIsFilterHidden(sh *Sheet, row int) bool {
	if sh == nil || !sh.HiddenRows[row] {
		return false
	}
	if sh.AutoFilter != nil && sh.AutoFilter.Ref != "" {
		if rng, ok := xlsxParseRangeRef(sh.AutoFilter.Ref); ok {
			if row > rng.StartRow && row <= rng.EndRow {
				return true
			}
		}
	}
	for i := range sh.Tables {
		tbl := &sh.Tables[i]
		if tbl.AutoFilter != nil && tbl.AutoFilter.Ref != "" {
			if rng, ok := xlsxParseRangeRef(tbl.AutoFilter.Ref); ok {
				if row > rng.StartRow && row <= rng.EndRow {
					return true
				}
			}
		}
	}
	return false
}

// xlsxApplyLegacyCSEArray 将传统CSE固定区域数组公式结果写入FormulaRef指定矩形而不触发动态溢出或#SPILL!
// 入参: ev 公式求值器, s 目标工作表, si 工作表0基索引, r 主格0基行号, c 主格0基列号, refStr 固定数组区域引用, val 公式求值结果, date1904 是否启用1904日期历法
func xlsxApplyLegacyCSEArray(ev *xlsxFormulaEval, s *Sheet, si, r, c int, refStr string, val xlsxFormulaValue, date1904 bool) {
	rng, ok := xlsxParseRangeRef(refStr)
	if !ok {
		sc := ev.derefScalar(val)
		cell := s.Cell(r, c)
		xlsxWriteFormulaResultToCell(s, r, c, &cell, sc, date1904, ev.palette)
		s.SetCell(r, c, cell)
		coord := xlsxCellCoord{sheet: si, row: r, col: c}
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
			xlsxWriteFormulaResultToCell(s, rr, cc, &ex, item, date1904, ev.palette)
			s.SetCell(rr, cc, ex)
			coord := xlsxCellCoord{sheet: si, row: rr, col: cc}
			ev.cache[coord] = item
			delete(ev.rawCache, coord)
		}
	}
}

// xlsxApplyDynamicSpill 将动态数组公式结果写入主格并自动向邻格溢出（完整检测合并单元格、超级表、内嵌图片、复选框与已有内容阻挡并报#SPILL!）
// 入参: ev 公式求值器, s 目标工作表, si 工作表0基索引, r 主格0基行号, c 主格0基列号, arr 动态数组求值结果, date1904 是否启用1904日期历法
func xlsxApplyDynamicSpill(ev *xlsxFormulaEval, s *Sheet, si, r, c int, arr xlsxFormulaValue, date1904 bool) {
	coord := xlsxCellCoord{sheet: si, row: r, col: c}
	if arr.rows <= 0 || arr.cols <= 0 || r+arr.rows-1 > xlsxMaxRowIdx || c+arr.cols-1 > xlsxMaxColIdx {
		cell := s.Cell(r, c)
		cell.DynamicArray = true
		cell.SpillRef = ""
		cell.FormulaRef = ""
		xlsxWriteFormulaResultToCell(s, r, c, &cell, xlsxFormulaErrVal(xlsxErrSpill), date1904, ev.palette)
		s.SetCell(r, c, cell)
		ev.cache[coord] = xlsxFormulaErrVal(xlsxErrSpill)
		delete(ev.rawCache, coord)
		delete(ev.spillRanges, coord)
		ev.invalidateSheetVecIndices(si)
		return
	}
	rEnd, cEnd := r+arr.rows-1, c+arr.cols-1
	blocked := false
	for _, m := range s.Merges {
		if m.EndRow >= m.StartRow && m.EndCol >= m.StartCol && m.StartRow <= rEnd && m.EndRow >= r && m.StartCol <= cEnd && m.EndCol >= c {
			blocked = true
			break
		}
	}
	if !blocked {
		for i := range s.Tables {
			tr := s.Tables[i].Ref
			if tr.EndRow >= tr.StartRow && tr.EndCol >= tr.StartCol && tr.StartRow <= rEnd && tr.EndRow >= r && tr.StartCol <= cEnd && tr.EndCol >= c {
				blocked = true
				break
			}
		}
	}
	for dr := 0; dr < arr.rows && !blocked; dr++ {
		for dc := 0; dc < arr.cols; dc++ {
			if dr == 0 && dc == 0 {
				continue
			}
			ex := s.Cell(r+dr, c+dc)
			if xlsxCellHasFormula(ex) || (ex.Image != nil && len(ex.Image.Data) > 0) || ex.IsCheckbox || ex.IsSpill || ex.Type != CellEmpty || ex.Raw != "" || ex.Text != "" || len(ex.RichText) > 0 {
				blocked = true
				break
			}
		}
	}
	anchor := s.Cell(r, c)
	anchor.DynamicArray = true
	if blocked {
		anchor.SpillRef = ""
		anchor.FormulaRef = ""
		xlsxWriteFormulaResultToCell(s, r, c, &anchor, xlsxFormulaErrVal(xlsxErrSpill), date1904, ev.palette)
		s.SetCell(r, c, anchor)
		ev.cache[coord] = xlsxFormulaErrVal(xlsxErrSpill)
		delete(ev.rawCache, coord)
		delete(ev.spillRanges, coord)
		ev.invalidateSheetVecIndices(si)
		return
	}
	spillRng := xlsxCellRange{sheet: si, startRow: r, startCol: c, endRow: rEnd, endCol: cEnd}
	defer ev.invalidateSheetVecIndices(si)
	spillRef := xlsxFormatRangeRef(CellRange{StartRow: spillRng.startRow, StartCol: spillRng.startCol, EndRow: spillRng.endRow, EndCol: spillRng.endCol})
	anchor.FormulaType = "array"
	anchor.FormulaRef = spillRef
	anchor.SpillRef = spillRef
	ev.spillRanges[xlsxCellCoord{sheet: si, row: r, col: c}] = spillRng
	firstVal := xlsxFormulaValue{kind: xlsxValEmpty}
	if len(arr.items) > 0 {
		firstVal = ev.derefScalar(arr.items[0])
	}
	xlsxWriteFormulaResultToCell(s, r, c, &anchor, firstVal, date1904, ev.palette)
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
			xlsxWriteFormulaResultToCell(s, r+dr, c+dc, &scCell, iv, date1904, ev.palette)
			s.SetCell(r+dr, c+dc, scCell)
			ev.cache[xlsxCellCoord{sheet: si, row: r + dr, col: c + dc}] = iv
		}
	}
}

// xlsxResolveCellNumFormat 按单元格样式、行默认样式、列默认样式与列范围样式优先级解析数字格式编号、格式码及工作簿调色板
// 入参: s 目标工作表, r 零基行号, c 零基列号, cell 目标单元格指针, fallbackPal 备选工作簿索引调色板
// 返回: int 生效的数字格式编号, string 生效的数字格式码, *[64][3]uint8 生效的工作簿索引调色板
func xlsxResolveCellNumFormat(s *Sheet, r, c int, cell *Cell, fallbackPal *[64][3]uint8) (int, string, *[64][3]uint8) {
	pal := fallbackPal
	if s != nil && s.wb != nil && s.wb.IndexedColors != nil {
		pal = s.wb.IndexedColors
	}
	if cell != nil && cell.Style != nil && (cell.Style.NumFmt != "" || cell.Style.NumFmtID > 0) {
		return cell.Style.NumFmtID, cell.Style.NumFmt, pal
	}
	if s != nil {
		if rs := s.RowStyles[r]; rs != nil && (rs.NumFmt != "" || rs.NumFmtID > 0) {
			return rs.NumFmtID, rs.NumFmt, pal
		}
		if cs := s.ColStyles[c]; cs != nil && (cs.NumFmt != "" || cs.NumFmtID > 0) {
			return cs.NumFmtID, cs.NumFmt, pal
		}
		for i := len(s.colStyleRanges) - 1; i >= 0; i-- {
			rng := s.colStyleRanges[i]
			if c >= rng.minCol && c <= rng.maxCol && rng.style != nil && (rng.style.NumFmt != "" || rng.style.NumFmtID > 0) {
				return rng.style.NumFmtID, rng.style.NumFmt, pal
			}
		}
	}
	if cell != nil && cell.Style != nil {
		return cell.Style.NumFmtID, cell.Style.NumFmt, pal
	}
	return 0, "", pal
}

// xlsxWriteFormulaResultToCell 将公式求值标量结果按单元格/行列默认样式的NumFmtID、格式码与工作簿调色板规范写入单元格Type、Raw、Text与条件色
// 入参: s 目标工作表, r 零基行号, c 零基列号, cell 目标单元格指针, val 标量公式求值结果, date1904 是否启用1904日期历法, pal 工作簿索引调色板
func xlsxWriteFormulaResultToCell(s *Sheet, r, c int, cell *Cell, val xlsxFormulaValue, date1904 bool, pal *[64][3]uint8) {
	numFmtID, numFmt, usePal := xlsxResolveCellNumFormat(s, r, c, cell, pal)
	cell.hasCachedValue = true
	switch val.kind {
	case xlsxValNum:
		cell.Raw = strconv.FormatFloat(val.num, 'g', 15, 64)
		if xlsxIsDateFormat(numFmtID, numFmt) {
			cell.Type = CellDate
		} else {
			cell.Type = CellNumber
		}
		fv := xlsxFormatNumberFull(val.num, numFmtID, numFmt, date1904, usePal)
		cell.Text = fv.text
		cell.NumColor = fv.color
	case xlsxValStr:
		cell.Type = CellString
		cell.Raw = val.str
		code := numFmt
		if code == "" && numFmtID > 0 {
			code = xlsxBuiltinNumFmts[numFmtID]
		}
		if code != "" {
			fv := xlsxFormatTextValue(val.str, code, usePal)
			cell.Text = fv.text
			cell.NumColor = fv.color
		} else {
			cell.Text = val.str
			cell.NumColor = nil
		}
	case xlsxValBool:
		cell.Type = CellBool
		cell.NumColor = nil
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
		cell.NumColor = nil
	default:
		cell.Type = CellNumber
		cell.Raw = "0"
		fv := xlsxFormatNumberFull(0, numFmtID, numFmt, date1904, usePal)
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

// xlsxParseFiniteFloat 严格解析有限十进制浮点数并拒绝NaN与Inf字面量
// 入参: s 待解析数值文本
// 返回: float64 有限浮点数值, bool 是否为合法有限浮点数
func xlsxParseFiniteFloat(s string) (float64, bool) {
	fv, err := strconv.ParseFloat(strings.TrimSpace(s), 64)
	if err != nil || math.IsNaN(fv) || math.IsInf(fv, 0) {
		return 0, false
	}
	return fv, true
}

// xlsxErrorSortRank 返回Excel标准错误码的确定排序秩以维持严格全序
// 入参: code 错误码字符串
// 返回: int 错误码排序秩
func xlsxErrorSortRank(code string) int {
	switch strings.ToUpper(strings.TrimSpace(code)) {
	case xlsxErrNull:
		return 1
	case xlsxErrDiv0:
		return 2
	case xlsxErrValue:
		return 3
	case xlsxErrRef:
		return 4
	case xlsxErrName:
		return 5
	case xlsxErrNum:
		return 6
	case xlsxErrNA:
		return 7
	case xlsxErrSpill:
		return 8
	case xlsxErrCalc:
		return 9
	default:
		return 10
	}
}

// xlsxCompareScalar 按严格全序规则比较两个标量值（数字<文本<布尔<错误<空），始终满足严格弱序且返回错误码供调用方按需传播
// 入参: a 左侧标量值, b 右侧标量值
// 返回: int 严格全序比较结果（-1小于、0相等、1大于）, string 遇到错误值时的首个错误码
func xlsxCompareScalar(a, b xlsxFormulaValue) (int, string) {
	errCode := ""
	if a.kind == xlsxValErr {
		errCode = a.str
	} else if b.kind == xlsxValErr {
		errCode = b.str
	}
	if a.kind == b.kind {
		switch a.kind {
		case xlsxValEmpty:
			return 0, ""
		case xlsxValNum:
			aNaN, bNaN := math.IsNaN(a.num), math.IsNaN(b.num)
			if aNaN || bNaN {
				if aNaN && bNaN {
					return 0, ""
				}
				if aNaN {
					return 1, ""
				}
				return -1, ""
			}
			if a.num < b.num {
				return -1, ""
			}
			if a.num > b.num {
				return 1, ""
			}
			return 0, ""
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
		case xlsxValErr:
			ra, rb := xlsxErrorSortRank(a.str), xlsxErrorSortRank(b.str)
			if ra < rb {
				return -1, errCode
			}
			if ra > rb {
				return 1, errCode
			}
			ua, ub := strings.ToUpper(a.str), strings.ToUpper(b.str)
			if ua < ub {
				return -1, errCode
			}
			if ua > ub {
				return 1, errCode
			}
			return 0, errCode
		default:
			return 0, errCode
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
		case xlsxValErr:
			return 4
		case xlsxValEmpty:
			return 5
		default:
			return 6
		}
	}
	ra, rb := rank(a.kind), rank(b.kind)
	if ra < rb {
		return -1, errCode
	}
	if ra > rb {
		return 1, errCode
	}
	return 0, errCode
}

// xlsxCompareBinary 按Excel公式比较运算符规则比较两个标量（空按对端类型隐式转换，数值支持15位精度容差）
// 入参: a 左侧标量值, b 右侧标量值
// 返回: int 比较结果（-1小于、0相等、1大于）, string 遇到错误值时的错误码
func xlsxCompareBinary(a, b xlsxFormulaValue) (int, string) {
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
	if a.kind == xlsxValNum && b.kind == xlsxValNum {
		return xlsxCompareFloatExcel(a.num, b.num), ""
	}
	return xlsxCompareScalar(a, b)
}

// xlsxSortCompare 按Excel SORT/SORTBY顺序比较两个标量值（维持错误码有序且空单元格始终排在末尾）
// 入参: a 左侧标量值, b 右侧标量值, asc 是否升序
// 返回: int 排序比较结果（-1在前、0相等、1在后）
func xlsxSortCompare(a, b xlsxFormulaValue, asc bool) int {
	if a.kind == xlsxValEmpty && b.kind == xlsxValEmpty {
		return 0
	}
	if a.kind == xlsxValEmpty {
		return 1
	}
	if b.kind == xlsxValEmpty {
		return -1
	}
	cmp, _ := xlsxCompareScalar(a, b)
	if asc {
		return cmp
	}
	return -cmp
}

// xlsxExactMatchScalar 按Excel精确查找规则判断两个标量值是否相等（空单元格不与0/""/FALSE判等）
// 入参: cand 候选值, needle 目标值
// 返回: bool 是否精确相等
func xlsxExactMatchScalar(cand, needle xlsxFormulaValue) bool {
	if cand.kind != needle.kind || cand.kind == xlsxValErr {
		return false
	}
	if cand.kind == xlsxValNum {
		return xlsxCompareFloatExcel(cand.num, needle.num) == 0
	}
	cmp, ec := xlsxCompareScalar(cand, needle)
	return ec == "" && cmp == 0
}

// xlsxWildcardMatch 执行Excel大小写不敏感通配符匹配（支持*、?与~转义）
// 入参: pattern 通配符模式字符串, text 待匹配目标文本
// 返回: bool 是否匹配成功
func xlsxWildcardMatch(pattern, text string) bool {
	p := []rune(strings.ToLower(pattern))
	t := []rune(strings.ToLower(text))
	return xlsxWildcardMatchRunes(p, t)
}

// xlsxWildcardMatchRunes 使用双指针迭代线性算法匹配规范化后的通配符与目标文本切片（支持*、?与~转义）
// 入参: p 模式rune切片, t 文本rune切片
// 返回: bool 是否匹配成功
func xlsxWildcardMatchRunes(p, t []rune) bool {
	pi, ti := 0, 0
	starP, starT := -1, 0
	for ti < len(t) {
		if pi < len(p) && p[pi] == '~' && pi+1 < len(p) {
			if t[ti] == p[pi+1] {
				pi += 2
				ti++
				continue
			}
		} else if pi < len(p) && p[pi] == '*' {
			for pi < len(p) && p[pi] == '*' {
				pi++
			}
			starP = pi
			starT = ti
			continue
		} else if pi < len(p) && (p[pi] == '?' || p[pi] == t[ti]) {
			pi++
			ti++
			continue
		}
		if starP >= 0 {
			starT++
			ti = starT
			pi = starP
			continue
		}
		return false
	}
	for pi < len(p) && p[pi] == '*' {
		pi++
	}
	return pi == len(p)
}

// xlsxAppendWildcardSuffix 为SEARCH/SEARCHB通配符模式尾部安全追加未转义通配符*以支持前缀子串线性匹配
// 入参: p 小写规范化后的模式rune切片
// 返回: []rune 尾部含未转义通配符*的模式切片
func xlsxAppendWildcardSuffix(p []rune) []rune {
	n := len(p)
	if n == 0 {
		return []rune{'*'}
	}
	if p[n-1] == '*' {
		tildes := 0
		for i := n - 2; i >= 0 && p[i] == '~'; i-- {
			tildes++
		}
		if tildes%2 == 0 {
			return p
		}
		return append(p, '*')
	}
	tildes := 0
	for i := n - 1; i >= 0 && p[i] == '~'; i-- {
		tildes++
	}
	if tildes%2 == 1 {
		return append(p, '~', '*')
	}
	return append(p, '*')
}

// xlsxHasPrefixFold 零分配判断目标字符串是否按大小写不敏感规则以指定前缀开头
// 入参: s 目标字符串, prefix 前缀字符串
// 返回: bool 是否匹配该前缀
func xlsxHasPrefixFold(s, prefix string) bool {
	if len(prefix) == 0 {
		return true
	}
	if len(s) >= len(prefix) && strings.EqualFold(s[:len(prefix)], prefix) {
		return true
	}
	si, pi := 0, 0
	for pi < len(prefix) {
		if si >= len(s) {
			return false
		}
		sr, sn := utf8.DecodeRuneInString(s[si:])
		pr, pn := utf8.DecodeRuneInString(prefix[pi:])
		if sr != pr && unicode.ToLower(sr) != unicode.ToLower(pr) {
			return false
		}
		si += sn
		pi += pn
	}
	return true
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
			if fv, ok := xlsxParseFiniteFloat(val.str); ok {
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
		if fv, ok := xlsxParseFiniteFloat(cs); ok {
			if val.kind == xlsxValNum {
				return xlsxCompareFloatExcel(val.num, fv) == 0
			}
			if val.kind == xlsxValStr {
				if v2, ok2 := xlsxParseFiniteFloat(val.str); ok2 {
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
	if rv, ok := xlsxParseFiniteFloat(rest); ok {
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

// xlsxCollectExprDepsIndexed 借助列级公式索引提取AST依赖单元格集合，避免对纯数据列执行全表扫描
// 入参: ev 公式求值器, fidx 工作表公式列索引切片（可为nil）, node 当前公式AST节点, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, out 依赖坐标输出集合, depth 当前递归深度
func xlsxCollectExprDepsIndexed(ev *xlsxFormulaEval, fidx []xlsxSheetFormulaIndex, node *xlsxExpr, sheetIdx, curRow, curCol int, out map[xlsxCellCoord]struct{}, depth int) {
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
			if fidx != nil && si < len(fidx) {
				colMap := fidx[si].colRows
				if len(colMap) == 0 {
					continue
				}
				if c1-c0+1 <= len(colMap) {
					for c := c0; c <= c1; c++ {
						rows := colMap[c]
						if len(rows) == 0 {
							continue
						}
						pos := sort.SearchInts(rows, r0)
						for pos < len(rows) && rows[pos] <= r1 {
							out[xlsxCellCoord{sheet: si, row: rows[pos], col: c}] = struct{}{}
							pos++
						}
					}
				} else {
					for c, rows := range colMap {
						if c < c0 || c > c1 || len(rows) == 0 {
							continue
						}
						pos := sort.SearchInts(rows, r0)
						for pos < len(rows) && rows[pos] <= r1 {
							out[xlsxCellCoord{sheet: si, row: rows[pos], col: c}] = struct{}{}
							pos++
						}
					}
				}
				continue
			}
			if (r1-r0+1)*(c1-c0+1) <= 1024 {
				for r := r0; r <= r1; r++ {
					for c := c0; c <= c1; c++ {
						cell := sh.Cell(r, c)
						if xlsxCellHasFormula(cell) || cell.IsSpill {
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
						if c >= c0 && c <= c1 && (xlsxCellHasFormula(cell) || cell.IsSpill) {
							out[xlsxCellCoord{sheet: si, row: r, col: c}] = struct{}{}
						}
					}
				}
			}
		}
	}
	resolveDepRange := func(expr *xlsxExpr) (xlsxCellRange, bool) {
		if expr == nil {
			return xlsxCellRange{}, false
		}
		if expr.kind == xlsxExprRef {
			return ev.resolveExprRefAt(sheetIdx, curRow, curCol, expr)
		}
		if expr.kind == xlsxExprName && strings.IndexByte(expr.name, '[') >= 0 {
			if sv, ok := ev.evalStructuredRef(expr.name, sheetIdx, curRow, curCol); ok && sv.kind == xlsxValRef {
				return sv.ref, true
			}
			return xlsxCellRange{}, false
		}
		if expr.kind == xlsxExprRange && expr.left != nil && expr.right != nil {
			if expr.left.kind == xlsxExprRef && expr.right.kind == xlsxExprRef {
				lRng, ok1 := ev.resolveExprRefAt(sheetIdx, curRow, curCol, expr.left)
				rRng, ok2 := ev.resolveExprRefAt(sheetIdx, curRow, curCol, expr.right)
				if ok1 && ok2 {
					leftPlain := expr.left.sheetRef == ""
					rightPlain := expr.right.sheetRef == ""
					ts, tsp, te := lRng.sheet, lRng.sheetSpan, lRng.extLinkIdx
					if leftPlain && !rightPlain {
						ts, tsp, te = rRng.sheet, rRng.sheetSpan, rRng.extLinkIdx
					} else if !rightPlain && (lRng.sheet != rRng.sheet || lRng.sheetSpan != rRng.sheetSpan || lRng.extLinkIdx != rRng.extLinkIdx) {
						return xlsxCellRange{}, false
					}
					return xlsxCellRange{
						sheet:      ts,
						sheetSpan:  tsp,
						extLinkIdx: te,
						startRow:   min(lRng.startRow, rRng.startRow),
						startCol:   min(lRng.startCol, rRng.startCol),
						endRow:     max(lRng.endRow, rRng.endRow),
						endCol:     max(lRng.endCol, rRng.endCol),
					}, true
				}
			}
			if !ev.r1c1Mode {
				extractAxis := func(sub *xlsxExpr, wantCol bool) (int, bool, int, int, int, bool, bool) {
					if sub == nil {
						return 0, false, sheetIdx, 0, 0, false, false
					}
					ts, tsp, te, hasS := sheetIdx, 0, 0, false
					raw := ""
					switch sub.kind {
					case xlsxExprName:
						raw = strings.TrimSpace(sub.name)
						if wantCol && ev.lookupDefinedName(raw, sheetIdx) != nil {
							return 0, false, sheetIdx, 0, 0, false, false
						}
					case xlsxExprRef:
						raw = strings.TrimSpace(sub.refText)
						if sub.sheetRef != "" {
							sIdx, sSpan, sExt, ok := ev.resolveSheetTarget(sheetIdx, sub.sheetRef)
							if !ok {
								return 0, false, 0, 0, 0, true, false
							}
							ts, tsp, te, hasS = sIdx, sSpan, sExt, true
						}
					case xlsxExprLit:
						if !wantCol && sub.litKind == xlsxValNum && sub.litNum >= 1 && sub.litNum <= float64(xlsxMaxRowIdx+1) && math.Trunc(sub.litNum) == sub.litNum {
							return int(sub.litNum) - 1, false, sheetIdx, 0, 0, false, true
						}
						return 0, false, sheetIdx, 0, 0, false, false
					default:
						return 0, false, sheetIdx, 0, 0, false, false
					}
					if wantCol {
						cIdx, abs, endPos, ok := xlsxParseColOnlyAt(raw, 0)
						if !ok || endPos != len(raw) {
							return 0, false, sheetIdx, 0, 0, hasS, false
						}
						return cIdx, abs, ts, tsp, te, hasS, true
					}
					rIdx, abs, endPos, ok := xlsxParseRowOnlyAt(raw, 0)
					if !ok || endPos != len(raw) {
						return 0, false, sheetIdx, 0, 0, hasS, false
					}
					return rIdx, abs, ts, tsp, te, hasS, true
				}
				if c0, abs0, ls, lsp, le, lHasS, ok0 := extractAxis(expr.left, true); ok0 {
					if c1, abs1, rs, rsp, re, rHasS, ok1 := extractAxis(expr.right, true); ok1 {
						if !lHasS || !rHasS || (rs == ls && rsp == lsp && re == le) {
							if !abs0 {
								c0 += ev.refColDelta
							}
							if !abs1 {
								c1 += ev.refColDelta
							}
							if c0 >= 0 && c0 <= xlsxMaxColIdx && c1 >= 0 && c1 <= xlsxMaxColIdx {
								if c0 > c1 {
									c0, c1 = c1, c0
								}
								ts, tsp, te := ls, lsp, le
								if !lHasS && rHasS {
									ts, tsp, te = rs, rsp, re
								}
								return xlsxCellRange{sheet: ts, sheetSpan: tsp, extLinkIdx: te, startRow: 0, startCol: c0, endRow: xlsxMaxRowIdx, endCol: c1}, true
							}
						}
					}
				}
				if r0, abs0, ls, lsp, le, lHasS, ok0 := extractAxis(expr.left, false); ok0 {
					if r1, abs1, rs, rsp, re, rHasS, ok1 := extractAxis(expr.right, false); ok1 {
						if !lHasS || !rHasS || (rs == ls && rsp == lsp && re == le) {
							if !abs0 {
								r0 += ev.refRowDelta
							}
							if !abs1 {
								r1 += ev.refRowDelta
							}
							if r0 >= 0 && r0 <= xlsxMaxRowIdx && r1 >= 0 && r1 <= xlsxMaxRowIdx {
								if r0 > r1 {
									r0, r1 = r1, r0
								}
								ts, tsp, te := ls, lsp, le
								if !lHasS && rHasS {
									ts, tsp, te = rs, rsp, re
								}
								return xlsxCellRange{sheet: ts, sheetSpan: tsp, extLinkIdx: te, startRow: r0, startCol: 0, endRow: r1, endCol: xlsxMaxColIdx}, true
							}
						}
					}
				}
			}
		}
		return xlsxCellRange{}, false
	}
	switch node.kind {
	case xlsxExprRef:
		if rng, ok := ev.resolveExprRefAt(sheetIdx, curRow, curCol, node); ok {
			addRange(rng)
		}
	case xlsxExprRange:
		if rng, ok := resolveDepRange(node); ok {
			addRange(rng)
			return
		}
		xlsxCollectExprDepsIndexed(ev, fidx, node.left, sheetIdx, curRow, curCol, out, depth+1)
		xlsxCollectExprDepsIndexed(ev, fidx, node.right, sheetIdx, curRow, curCol, out, depth+1)
	case xlsxExprName:
		if strings.IndexByte(node.name, '[') >= 0 {
			if sv, ok := ev.evalStructuredRef(node.name, sheetIdx, curRow, curCol); ok && sv.kind == xlsxValRef {
				addRange(sv.ref)
			}
			return
		}
		if dn := ev.lookupDefinedName(node.name, sheetIdx); dn != nil && strings.TrimSpace(dn.Formula) != "" {
			prevDR, prevDC := ev.refRowDelta, ev.refColDelta
			ev.refRowDelta, ev.refColDelta = 0, 0
			xlsxCollectExprDepsIndexed(ev, fidx, ev.parseCached(dn.Formula), sheetIdx, curRow, curCol, out, depth+1)
			ev.refRowDelta, ev.refColDelta = prevDR, prevDC
		}
	case xlsxExprUnary, xlsxExprPercent, xlsxExprImplicit, xlsxExprSpill:
		xlsxCollectExprDepsIndexed(ev, fidx, node.left, sheetIdx, curRow, curCol, out, depth+1)
	case xlsxExprBinary, xlsxExprIntersect:
		xlsxCollectExprDepsIndexed(ev, fidx, node.left, sheetIdx, curRow, curCol, out, depth+1)
		xlsxCollectExprDepsIndexed(ev, fidx, node.right, sheetIdx, curRow, curCol, out, depth+1)
	case xlsxExprUnion, xlsxExprArray:
		for _, a := range node.args {
			xlsxCollectExprDepsIndexed(ev, fidx, a, sheetIdx, curRow, curCol, out, depth+1)
		}
	case xlsxExprCall:
		fn := xlsxNormalizeFuncName(node.name)
		if (fn == "SUMIF" || fn == "AVERAGEIF") && len(node.args) >= 3 {
			if critRng, ok1 := resolveDepRange(node.args[0]); ok1 && critRng.sheetSpan == 0 {
				if sumRng, ok2 := resolveDepRange(node.args[2]); ok2 && sumRng.sheetSpan == 0 {
					sr0, sc0 := min(sumRng.startRow, sumRng.endRow), min(sumRng.startCol, sumRng.endCol)
					cr0, cc0, cr1, cc1 := critRng.startRow, critRng.startCol, critRng.endRow, critRng.endCol
					if critRng.extLinkIdx == 0 && critRng.sheet >= 0 && critRng.sheet < len(ev.sheets) && ev.sheets[critRng.sheet] != nil {
						cr0, cc0, cr1, cc1 = ev.clampRange(ev.sheets[critRng.sheet], critRng)
					}
					if cr1 >= cr0 && cc1 >= cc0 {
						addRange(xlsxCellRange{
							sheet:      sumRng.sheet,
							extLinkIdx: sumRng.extLinkIdx,
							startRow:   sr0,
							startCol:   sc0,
							endRow:     min(xlsxMaxRowIdx, sr0+(cr1-cr0)),
							endCol:     min(xlsxMaxColIdx, sc0+(cc1-cc0)),
						})
					}
				}
			}
		}
		if dn := ev.lookupDefinedName(node.name, sheetIdx); dn != nil && strings.TrimSpace(dn.Formula) != "" {
			prevDR, prevDC := ev.refRowDelta, ev.refColDelta
			ev.refRowDelta, ev.refColDelta = 0, 0
			xlsxCollectExprDepsIndexed(ev, fidx, ev.parseCached(dn.Formula), sheetIdx, curRow, curCol, out, depth+1)
			ev.refRowDelta, ev.refColDelta = prevDR, prevDC
		}
		for _, a := range node.args {
			xlsxCollectExprDepsIndexed(ev, fidx, a, sheetIdx, curRow, curCol, out, depth+1)
		}
	case xlsxExprInvoke:
		xlsxCollectExprDepsIndexed(ev, fidx, node.left, sheetIdx, curRow, curCol, out, depth+1)
		for _, a := range node.args {
			xlsxCollectExprDepsIndexed(ev, fidx, a, sheetIdx, curRow, curCol, out, depth+1)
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

// xlsxDBCSCharBytes 返回单个Unicode字符在Excel DBCS字节函数中的字节数（ASCII与半角片假名为1，其余为2）
// 入参: r Unicode码点
// 返回: int DBCS字节数(1或2)
func xlsxDBCSCharBytes(r rune) int {
	if r <= 0x7F || (r >= 0xFF61 && r <= 0xFF9F) {
		return 1
	}
	return 2
}

// xlsxDBCSByteLen 计算字符串的Excel DBCS字节总长度
// 入参: s 目标字符串
// 返回: int DBCS字节总长度
func xlsxDBCSByteLen(s string) int {
	total := 0
	for _, r := range s {
		total += xlsxDBCSCharBytes(r)
	}
	return total
}

// xlsxASCText 将全角ASCII字母数字标点、全角空格与全角片假名转换为半角字符（Excel ASC语义）
// 入参: s 原始文本字符串
// 返回: string 半角转换后的字符串
func xlsxASCText(s string) string {
	var sb strings.Builder
	sb.Grow(len(s))
	for _, r := range s {
		if r == 0x3000 {
			sb.WriteByte(' ')
		} else if r >= 0xFF01 && r <= 0xFF5E {
			sb.WriteRune(r - 0xFEE0)
		} else if h, ok := xlsxFullToHalfKana[r]; ok {
			sb.WriteString(h)
		} else {
			sb.WriteRune(r)
		}
	}
	return sb.String()
}

// xlsxDBCSText 将半角ASCII字母数字标点、空格与半角片假名（含浊/半浊音合成）转换为全角字符（Excel DBCS/JIS语义）
// 入参: s 原始文本字符串
// 返回: string 全角转换后的字符串
func xlsxDBCSText(s string) string {
	rs := []rune(s)
	var sb strings.Builder
	sb.Grow(len(s) * 2)
	for i := 0; i < len(rs); i++ {
		r := rs[i]
		if r == ' ' {
			sb.WriteRune(0x3000)
			continue
		}
		if r >= 0x21 && r <= 0x7E {
			sb.WriteRune(r + 0xFEE0)
			continue
		}
		if i+1 < len(rs) {
			if rs[i+1] == 'ﾞ' {
				if comb, ok := xlsxKanaDakuten[r]; ok {
					sb.WriteRune(comb)
					i++
					continue
				}
			} else if rs[i+1] == 'ﾟ' {
				if comb, ok := xlsxKanaHandakuten[r]; ok {
					sb.WriteRune(comb)
					i++
					continue
				}
			}
		}
		if f, ok := xlsxHalfToFullKana[r]; ok {
			sb.WriteRune(f)
			continue
		}
		sb.WriteRune(r)
	}
	return sb.String()
}

// xlsxFormatValueToText 按Excel365 VALUETOTEXT规范将标量公式值格式化为简洁或严格文本表示
// 入参: v 标量公式值, strict 是否采用严格模式(format=1)
// 返回: string 文本表示
func xlsxFormatValueToText(v xlsxFormulaValue, strict bool) string {
	switch v.kind {
	case xlsxValEmpty:
		return ""
	case xlsxValNum:
		return xlsxFormatGeneralNumber(v.num)
	case xlsxValBool:
		if v.bval {
			return "TRUE"
		}
		return "FALSE"
	case xlsxValErr:
		return v.str
	case xlsxValStr:
		if strict {
			return `"` + strings.ReplaceAll(v.str, `"`, `""`) + `"`
		}
		return v.str
	default:
		return ""
	}
}

// xlsxCalcIPMT 计算等额本息或等额期初年金指定期次的利息部分
// 入参: rate 每期利率, per 目标期次, nper 总期数, pv 现值, fv 终值, tp 付款时间类型(0期末1期初)
// 返回: float64 该期利息金额
func xlsxCalcIPMT(rate, per, nper, pv, fv float64, tp int) float64 {
	pmt := xlsxCalcPMT(rate, nper, pv, fv, tp)
	if tp == 1 && per == 1 {
		return 0
	}
	var bal float64
	if tp == 1 {
		bal = xlsxCalcFV(rate, per-1, pmt, pv, 1) - pmt
	} else {
		bal = xlsxCalcFV(rate, per-1, pmt, pv, 0)
	}
	ipmt := bal * rate
	if tp == 1 {
		ipmt /= (1 + rate)
	}
	return ipmt
}

// xlsxCalcBondPrice 根据付息期数与计息参数计算每百元面值债券净价
// 入参: n 剩余付息次数, dsc 距下次付息天数, eDays 付息周期天数, aDays 已计息天数, rate 票面年利率, yld 到期收益率, redemption 到期兑付价, freq 年付息频率
// 返回: float64 债券净价
func xlsxCalcBondPrice(n int, dsc, eDays, aDays, rate, yld, redemption float64, freq int) float64 {
	ff := float64(freq)
	cpn := 100.0 * rate / ff
	if n == 1 {
		t1 := redemption + cpn
		t2 := (yld/ff)*(dsc/eDays) + 1.0
		return t1/t2 - cpn*(aDays/eDays)
	}
	base := 1.0 + yld/ff
	frac := dsc / eDays
	sum := redemption / math.Pow(base, float64(n-1)+frac)
	for k := 1; k <= n; k++ {
		sum += cpn / math.Pow(base, float64(k-1)+frac)
	}
	return sum - cpn*(aDays/eDays)
}

// xlsxNormPDF 计算标准正态分布概率密度函数值
// 入参: z 标准正态随机变量值
// 返回: float64 概率密度值
func xlsxNormPDF(z float64) float64 {
	return math.Exp(-0.5*z*z) / math.Sqrt(2.0*math.Pi)
}

// xlsxNormCDF 计算标准正态分布累积分布函数值
// 入参: z 标准正态随机变量值
// 返回: float64 累积概率值
func xlsxNormCDF(z float64) float64 {
	return 0.5 * math.Erfc(-z/math.Sqrt2)
}

// xlsxNormSInv 使用Acklam有理逼近与Halley迭代求解标准正态分布反函数（误差小于1e-14）
// 入参: p 累积概率值(0<p<1)
// 返回: float64 对应的标准正态分位点, bool 参数是否合法
func xlsxNormSInv(p float64) (float64, bool) {
	if p <= 0 || p >= 1 || math.IsNaN(p) {
		return 0, false
	}
	const (
		a1 = -3.969683028665376e+01
		a2 = 2.209460984245205e+02
		a3 = -2.759285104469687e+02
		a4 = 1.383577518672690e+02
		a5 = -3.066479806614716e+01
		a6 = 2.506628277459239e+00
		b1 = -5.447609879822406e+01
		b2 = 1.615858368580409e+02
		b3 = -1.556989798598866e+02
		b4 = 6.680131188771972e+01
		b5 = -1.328068155288572e+01
		c1 = -7.784894002430293e-03
		c2 = -3.223964580411365e-01
		c3 = -2.400758277161838e+00
		c4 = -2.549732539343734e+00
		c5 = 4.374664141464968e+00
		c6 = 2.938163982698783e+00
		d1 = 7.784695709041462e-03
		d2 = 3.224671290700398e-01
		d3 = 2.445134137142996e+00
		d4 = 3.754408661907416e+00
	)
	const pLow = 0.02425
	const pHigh = 1.0 - pLow
	var x float64
	if p < pLow {
		q := math.Sqrt(-2.0 * math.Log(p))
		x = (((((c1*q+c2)*q+c3)*q+c4)*q+c5)*q + c6) / ((((d1*q+d2)*q+d3)*q+d4)*q + 1.0)
	} else if p <= pHigh {
		q := p - 0.5
		r := q * q
		x = (((((a1*r+a2)*r+a3)*r+a4)*r+a5)*r + a6) * q / (((((b1*r+b2)*r+b3)*r+b4)*r+b5)*r + 1.0)
	} else {
		q := math.Sqrt(-2.0 * math.Log(1.0-p))
		x = -(((((c1*q+c2)*q+c3)*q+c4)*q+c5)*q + c6) / ((((d1*q+d2)*q+d3)*q+d4)*q + 1.0)
	}
	for iter := 0; iter < 2; iter++ {
		err := xlsxNormCDF(x) - p
		pdf := xlsxNormPDF(x)
		if pdf == 0 {
			break
		}
		u := err / pdf
		x -= u / (1.0 + 0.5*x*u)
	}
	return x, true
}

// xlsxBetaCF 使用Modified Lentz算法计算正则化不完全Beta函数的连分数因子
// 入参: a 形状参数a, b 形状参数b, x 自变量值
// 返回: float64 连分数因子
func xlsxBetaCF(a, b, x float64) float64 {
	const fpMin = 1e-300
	const eps = 3e-15
	qab := a + b
	qap := a + 1.0
	qam := a - 1.0
	c := 1.0
	d := 1.0 - qab*x/qap
	if math.Abs(d) < fpMin {
		d = fpMin
	}
	d = 1.0 / d
	h := d
	for m := 1; m <= 200; m++ {
		mf := float64(m)
		m2 := 2.0 * mf
		aa := mf * (b - mf) * x / ((qam + m2) * (a + m2))
		d = 1.0 + aa*d
		if math.Abs(d) < fpMin {
			d = fpMin
		}
		c = 1.0 + aa/c
		if math.Abs(c) < fpMin {
			c = fpMin
		}
		d = 1.0 / d
		h *= d * c
		aa = -(a + mf) * (qab + mf) * x / ((a + m2) * (qap + m2))
		d = 1.0 + aa*d
		if math.Abs(d) < fpMin {
			d = fpMin
		}
		c = 1.0 + aa/c
		if math.Abs(c) < fpMin {
			c = fpMin
		}
		d = 1.0 / d
		del := d * c
		h *= del
		if math.Abs(del-1.0) < eps {
			break
		}
	}
	return h
}

// xlsxRegIncompleteBeta 计算正则化不完全Beta函数I_x(a,b)
// 入参: a 形状参数a(>0), b 形状参数b(>0), x 上限值[0,1]
// 返回: float64 正则化不完全Beta函数值
func xlsxRegIncompleteBeta(a, b, x float64) float64 {
	if x <= 0 {
		return 0
	}
	if x >= 1 {
		return 1
	}
	la, _ := math.Lgamma(a)
	lb, _ := math.Lgamma(b)
	lab, _ := math.Lgamma(a + b)
	bt := math.Exp(lab - la - lb + a*math.Log(x) + b*math.Log(1.0-x))
	if x < (a+1.0)/(a+b+2.0) {
		return bt * xlsxBetaCF(a, b, x) / a
	}
	return 1.0 - bt*xlsxBetaCF(b, a, 1.0-x)/b
}

// xlsxRegIncompleteGammaPQ 计算下正则化与上正则化不完全Gamma函数P(a,x)和Q(a,x)
// 入参: a 形状参数a(>0), x 非负自变量值
// 返回: float64 下正则化P(a,x), float64 上正则化Q(a,x)
func xlsxRegIncompleteGammaPQ(a, x float64) (float64, float64) {
	if x <= 0 {
		return 0, 1
	}
	const eps = 3e-15
	const fpMin = 1e-300
	la, _ := math.Lgamma(a)
	if x < a+1.0 {
		ap := a
		sum := 1.0 / a
		del := sum
		for n := 1; n <= 500; n++ {
			ap += 1.0
			del *= x / ap
			sum += del
			if math.Abs(del) < math.Abs(sum)*eps {
				break
			}
		}
		p := sum * math.Exp(-x+a*math.Log(x)-la)
		if p > 1 {
			p = 1
		}
		if p < 0 {
			p = 0
		}
		return p, 1.0 - p
	}
	b := x + 1.0 - a
	c := 1.0 / fpMin
	d := 1.0 / b
	h := d
	for i := 1; i <= 500; i++ {
		an := -float64(i) * (float64(i) - a)
		b += 2.0
		d = an*d + b
		if math.Abs(d) < fpMin {
			d = fpMin
		}
		c = b + an/c
		if math.Abs(c) < fpMin {
			c = fpMin
		}
		d = 1.0 / d
		del := d * c
		h *= del
		if math.Abs(del-1.0) < eps {
			break
		}
	}
	q := math.Exp(-x+a*math.Log(x)-la) * h
	if q > 1 {
		q = 1
	}
	if q < 0 {
		q = 0
	}
	return 1.0 - q, q
}

// xlsxTDistPDF 计算学生t分布概率密度函数值
// 入参: x 随机变量值, df 自由度(>=1)
// 返回: float64 概率密度值
func xlsxTDistPDF(x, df float64) float64 {
	l1, _ := math.Lgamma((df + 1.0) * 0.5)
	l2, _ := math.Lgamma(df * 0.5)
	return math.Exp(l1 - l2 - 0.5*math.Log(df*math.Pi) - 0.5*(df+1.0)*math.Log(1.0+x*x/df))
}

// xlsxTDistCDF 计算学生t分布左尾累积分布函数值
// 入参: x 随机变量值, df 自由度(>=1)
// 返回: float64 累积概率值
func xlsxTDistCDF(x, df float64) float64 {
	if x == 0 {
		return 0.5
	}
	ib := xlsxRegIncompleteBeta(df*0.5, 0.5, df/(df+x*x))
	if x > 0 {
		return 1.0 - 0.5*ib
	}
	return 0.5 * ib
}

// xlsxTInv 使用对称化二分与Newton法高精度求解学生t分布左尾反函数
// 入参: p 左尾累积概率(0<p<1), df 自由度(>=1)
// 返回: float64 对应t分位点, bool 参数是否有效
func xlsxTInv(p, df float64) (float64, bool) {
	if p <= 0 || p >= 1 || df < 1 || math.IsNaN(p) || math.IsNaN(df) {
		return 0, false
	}
	if math.Abs(p-0.5) < 1e-15 {
		return 0, true
	}
	sign := 1.0
	target := p
	if p < 0.5 {
		sign = -1.0
		target = 1.0 - p
	}
	if df == 1 {
		return sign * math.Tan(math.Pi*(target-0.5)), true
	}
	z, ok := xlsxNormSInv(target)
	if !ok {
		return 0, false
	}
	x := z + (z*z*z+z)/(4.0*df)
	if x < 0 {
		x = 0
	}
	lo, hi := 0.0, math.Max(x*2.0, 2.0)
	for xlsxTDistCDF(hi, df) < target && hi < 1e12 {
		hi *= 2.0
	}
	for iter := 0; iter < 60; iter++ {
		if x <= lo || x >= hi {
			x = 0.5 * (lo + hi)
		}
		f := xlsxTDistCDF(x, df) - target
		if math.Abs(f) < 1e-14 {
			break
		}
		if f < 0 {
			lo = x
		} else {
			hi = x
		}
		pdf := xlsxTDistPDF(x, df)
		if pdf > 1e-300 {
			next := x - f/pdf
			if next > lo && next < hi {
				if math.Abs(next-x) < 1e-13*(1.0+math.Abs(x)) {
					x = next
					break
				}
				x = next
				continue
			}
		}
		x = 0.5 * (lo + hi)
	}
	return sign * x, true
}

// xlsxChisqPDF 计算卡方分布概率密度函数值
// 入参: x 非负随机变量值, df 自由度(>=1)
// 返回: float64 概率密度值
func xlsxChisqPDF(x, df float64) float64 {
	if x < 0 {
		return 0
	}
	k := df * 0.5
	if x == 0 {
		if df == 2 {
			return 0.5
		}
		if df > 2 {
			return 0
		}
		return math.Inf(1)
	}
	lk, _ := math.Lgamma(k)
	return math.Exp((k-1.0)*math.Log(x) - 0.5*x - k*math.Ln2 - lk)
}

// xlsxChisqInv 使用Wilson-Hilferty初值与带界Newton法求解卡方分布左尾反函数
// 入参: p 左尾累积概率[0,1), df 自由度(>=1)
// 返回: float64 对应卡方分位点, bool 参数是否有效
func xlsxChisqInv(p, df float64) (float64, bool) {
	if p < 0 || p >= 1 || df < 1 || math.IsNaN(p) || math.IsNaN(df) {
		return 0, false
	}
	if p == 0 {
		return 0, true
	}
	k := df * 0.5
	z, _ := xlsxNormSInv(p)
	t := 1.0 - 2.0/(9.0*df) + z*math.Sqrt(2.0/(9.0*df))
	x := df * t * t * t
	if t <= 0 || x <= 0 || math.IsNaN(x) {
		x = math.Max(1e-6, df*0.1)
	}
	lo, hi := 0.0, math.Max(x*2.0, df+10.0)
	for {
		cp, _ := xlsxRegIncompleteGammaPQ(k, hi*0.5)
		if cp >= p || hi > 1e12 {
			break
		}
		hi *= 2.0
	}
	for iter := 0; iter < 80; iter++ {
		if x <= lo || x >= hi {
			x = 0.5 * (lo + hi)
		}
		cp, _ := xlsxRegIncompleteGammaPQ(k, x*0.5)
		f := cp - p
		if math.Abs(f) < 1e-14 {
			break
		}
		if f < 0 {
			lo = x
		} else {
			hi = x
		}
		pdf := xlsxChisqPDF(x, df)
		if pdf > 1e-300 && !math.IsInf(pdf, 0) {
			next := x - f/pdf
			if next > lo && next < hi {
				if math.Abs(next-x) < 1e-13*(1.0+math.Abs(x)) {
					x = next
					break
				}
				x = next
				continue
			}
		}
		x = 0.5 * (lo + hi)
	}
	return x, true
}

// xlsxMatrixDet 使用部分选主元高斯消元计算n×n实数方阵行列式
// 入参: mat n×n实数方阵
// 返回: float64 行列式值
func xlsxMatrixDet(mat [][]float64) float64 {
	n := len(mat)
	a := make([][]float64, n)
	for i := 0; i < n; i++ {
		a[i] = append([]float64(nil), mat[i]...)
	}
	det := 1.0
	for col := 0; col < n; col++ {
		pivot := col
		maxAbs := math.Abs(a[col][col])
		for r := col + 1; r < n; r++ {
			if v := math.Abs(a[r][col]); v > maxAbs {
				maxAbs = v
				pivot = r
			}
		}
		if maxAbs < 1e-15 {
			return 0
		}
		if pivot != col {
			a[col], a[pivot] = a[pivot], a[col]
			det = -det
		}
		pivVal := a[col][col]
		det *= pivVal
		for r := col + 1; r < n; r++ {
			factor := a[r][col] / pivVal
			for c := col + 1; c < n; c++ {
				a[r][c] -= factor * a[col][c]
			}
		}
	}
	return det
}

// xlsxMatrixInverse 使用部分选主元Gauss-Jordan消元计算n×n实数方阵逆矩阵
// 入参: mat n×n实数方阵
// 返回: [][]float64 逆矩阵, bool 矩阵是否可逆
func xlsxMatrixInverse(mat [][]float64) ([][]float64, bool) {
	n := len(mat)
	aug := make([][]float64, n)
	for i := 0; i < n; i++ {
		row := make([]float64, 2*n)
		copy(row[:n], mat[i])
		row[n+i] = 1.0
		aug[i] = row
	}
	for col := 0; col < n; col++ {
		pivot := col
		maxAbs := math.Abs(aug[col][col])
		for r := col + 1; r < n; r++ {
			if v := math.Abs(aug[r][col]); v > maxAbs {
				maxAbs = v
				pivot = r
			}
		}
		if maxAbs < 1e-12 {
			return nil, false
		}
		if pivot != col {
			aug[col], aug[pivot] = aug[pivot], aug[col]
		}
		pivVal := aug[col][col]
		for c := 0; c < 2*n; c++ {
			aug[col][c] /= pivVal
		}
		for r := 0; r < n; r++ {
			if r == col {
				continue
			}
			factor := aug[r][col]
			if factor == 0 {
				continue
			}
			for c := 0; c < 2*n; c++ {
				aug[r][c] -= factor * aug[col][c]
			}
		}
	}
	inv := make([][]float64, n)
	for i := 0; i < n; i++ {
		inv[i] = append([]float64(nil), aug[i][n:]...)
	}
	return inv, true
}

// xlsxLinestSolve 对多元线性回归设计矩阵求解最小二乘系数、标准误与完整方差分析统计量
// 入参: ys 因变量向量, xs 自变量矩阵(每行一个观测、每列一个特征), withConst 是否包含截距项
// 返回: []float64 按Excel逆序排列的系数[mp..m1,b], []float64 对应标准误切片, [6]float64 统计量[R2,seY,F,df,ssReg,ssResid], string 错误码
func xlsxLinestSolve(ys []float64, xs [][]float64, withConst bool) ([]float64, []float64, [6]float64, string) {
	n := len(ys)
	if n == 0 || len(xs) != n {
		return nil, nil, [6]float64{}, xlsxErrValue
	}
	p := len(xs[0])
	cols := p
	if withConst {
		cols = p + 1
	}
	if cols == 0 {
		return nil, nil, [6]float64{}, xlsxErrValue
	}
	design := make([][]float64, n)
	for i := 0; i < n; i++ {
		row := make([]float64, cols)
		for j := 0; j < p; j++ {
			row[j] = xs[i][p-1-j]
		}
		if withConst {
			row[p] = 1.0
		}
		design[i] = row
	}
	xtx := make([][]float64, cols)
	xty := make([]float64, cols)
	for i := 0; i < cols; i++ {
		xtx[i] = make([]float64, cols)
		for j := 0; j < cols; j++ {
			s := 0.0
			for k := 0; k < n; k++ {
				s += design[k][i] * design[k][j]
			}
			xtx[i][j] = s
		}
		sy := 0.0
		for k := 0; k < n; k++ {
			sy += design[k][i] * ys[k]
		}
		xty[i] = sy
	}
	inv, ok := xlsxMatrixInverse(xtx)
	if !ok {
		return nil, nil, [6]float64{}, xlsxErrNum
	}
	beta := make([]float64, cols)
	for i := 0; i < cols; i++ {
		s := 0.0
		for j := 0; j < cols; j++ {
			s += inv[i][j] * xty[j]
		}
		beta[i] = s
	}
	outBeta := make([]float64, p+1)
	if withConst {
		copy(outBeta, beta)
	} else {
		copy(outBeta[:p], beta)
		outBeta[p] = 0
	}
	meanY := 0.0
	for _, y := range ys {
		meanY += y
	}
	meanY /= float64(n)
	ssResid := 0.0
	ssTotal := 0.0
	for i := 0; i < n; i++ {
		yhat := 0.0
		for j := 0; j < cols; j++ {
			yhat += design[i][j] * beta[j]
		}
		res := ys[i] - yhat
		ssResid += res * res
		if withConst {
			dy := ys[i] - meanY
			ssTotal += dy * dy
		} else {
			ssTotal += ys[i] * ys[i]
		}
	}
	ssReg := ssTotal - ssResid
	if ssReg < 0 {
		ssReg = 0
	}
	r2 := 1.0
	if ssTotal > 0 {
		r2 = ssReg / ssTotal
	}
	df := float64(n - cols)
	seY := 0.0
	fStat := math.NaN()
	if df > 0 {
		mse := ssResid / df
		seY = math.Sqrt(math.Max(0, mse))
		if mse > 0 && p > 0 {
			fStat = (ssReg / float64(p)) / mse
		}
	}
	seOut := make([]float64, p+1)
	for i := 0; i < p+1; i++ {
		seOut[i] = math.NaN()
	}
	if df > 0 {
		mse := ssResid / df
		for i := 0; i < cols; i++ {
			seOut[i] = math.Sqrt(math.Max(0, inv[i][i]*mse))
		}
	}
	return outBeta, seOut, [6]float64{r2, seY, fStat, df, ssReg, ssResid}, ""
}

// xlsxGCDUint64 计算两个非负64位整数的最大公约数
// 入参: a 第一个整数, b 第二个整数
// 返回: uint64 最大公约数
func xlsxGCDUint64(a, b uint64) uint64 {
	for b != 0 {
		a, b = b, a%b
	}
	return a
}

// xlsxToRoman 将0..3999整数按Excel指定简化级别(0..4)转换为罗马数字字符串
// 入参: n 整数值(0..3999), form 简化级别(0经典..4最简)
// 返回: string 罗马数字字符串, bool 参数是否合法
func xlsxToRoman(n, form int) (string, bool) {
	if n < 0 || n > 3999 || form < 0 || form > 4 {
		return "", false
	}
	if n == 0 {
		return "", true
	}
	var sb strings.Builder
	rem := n
	for _, it := range xlsxRomanTable {
		if it.lvl > form {
			continue
		}
		for rem >= it.val {
			sb.WriteString(it.sym)
			rem -= it.val
		}
	}
	return sb.String(), true
}

// xlsxFromRoman 将标准或简化罗马数字字符串（支持可选前导负号）解析为阿拉伯整数
// 入参: s 罗马数字文本
// 返回: float64 对应的阿拉伯整数值, bool 是否解析成功
func xlsxFromRoman(s string) (float64, bool) {
	t := strings.ToUpper(strings.TrimSpace(s))
	if t == "" {
		return 0, true
	}
	neg := false
	if strings.HasPrefix(t, "-") {
		neg = true
		t = strings.TrimSpace(t[1:])
		if t == "" {
			return 0, false
		}
	}
	valOf := func(c byte) int {
		switch c {
		case 'I':
			return 1
		case 'V':
			return 5
		case 'X':
			return 10
		case 'L':
			return 50
		case 'C':
			return 100
		case 'D':
			return 500
		case 'M':
			return 1000
		}
		return 0
	}
	total := 0
	prev := 0
	for i := 0; i < len(t); i++ {
		v := valOf(t[i])
		if v == 0 {
			return 0, false
		}
		if prev > 0 {
			if prev < v {
				total -= prev
			} else {
				total += prev
			}
		}
		prev = v
	}
	total += prev
	if neg {
		return float64(-total), true
	}
	return float64(total), true
}

// xlsxParseEngBase 将Excel工程2/8/16进制补码字符串（最多10位）解析为有符号int64
// 入参: raw 原始进制字符串, base 源进制(2/8/16), bits 补码位宽(10/30/40)
// 返回: int64 有符号整数值, string Excel错误码
func xlsxParseEngBase(raw string, base int, bits uint) (int64, string) {
	s := strings.ToUpper(strings.TrimSpace(raw))
	if s == "" || len(s) > 10 {
		return 0, xlsxErrNum
	}
	var u uint64
	for i := 0; i < len(s); i++ {
		c := s[i]
		var d int
		if c >= '0' && c <= '9' {
			d = int(c - '0')
		} else if c >= 'A' && c <= 'F' {
			d = int(c-'A') + 10
		} else {
			return 0, xlsxErrNum
		}
		if d >= base {
			return 0, xlsxErrNum
		}
		u = u*uint64(base) + uint64(d)
	}
	signBit := uint64(1) << (bits - 1)
	if u&signBit != 0 {
		return int64(u) - int64(uint64(1)<<bits), ""
	}
	return int64(u), ""
}

// xlsxFormatEngBase 将有符号int64按Excel工程2/8/16进制补码规则与可选places宽度格式化
// 入参: v 有符号整数值, base 目标进制(2/8/16), bits 补码位宽(10/30/40), hasPlaces 是否指定显示位数, places 最小显示位数(1..10)
// 返回: string 格式化后的大写进制字符串, string Excel错误码
func xlsxFormatEngBase(v int64, base int, bits uint, hasPlaces bool, places int) (string, string) {
	minV := -(int64(1) << (bits - 1))
	maxV := (int64(1) << (bits - 1)) - 1
	if v < minV || v > maxV {
		return "", xlsxErrNum
	}
	if hasPlaces && (places < 1 || places > 10) {
		return "", xlsxErrNum
	}
	if v < 0 {
		u := uint64(v + (int64(1) << bits))
		out := strings.ToUpper(strconv.FormatUint(u, base))
		if len(out) < 10 {
			out = strings.Repeat("0", 10-len(out)) + out
		}
		return out, ""
	}
	out := strings.ToUpper(strconv.FormatInt(v, base))
	if hasPlaces {
		if len(out) > places {
			return "", xlsxErrNum
		}
		if len(out) < places {
			out = strings.Repeat("0", places-len(out)) + out
		}
	}
	return out, ""
}

// xlsxCellFormatCodeForCELL 将Excel数字格式码映射为CELL("format")标准格式代码字符串
// 入参: code 单元格数字格式码字符串
// 返回: string CELL("format")标准格式代码
func xlsxCellFormatCodeForCELL(code string) string {
	c := strings.TrimSpace(code)
	if c == "" || strings.EqualFold(c, "General") || strings.EqualFold(c, "G/通用格式") {
		return "G"
	}
	if xlsxIsDateFormat(0, c) {
		lc := strings.ToLower(c)
		switch {
		case strings.Contains(lc, "h") && strings.Contains(lc, "s") && strings.Contains(lc, "am/pm"):
			return "D7"
		case strings.Contains(lc, "h") && strings.Contains(lc, "am/pm"):
			return "D6"
		case strings.Contains(lc, "h") && strings.Contains(lc, "s"):
			return "D8"
		case strings.Contains(lc, "h") && !strings.Contains(lc, "y") && !strings.Contains(lc, "d"):
			return "D9"
		case strings.Contains(lc, "y") && strings.Contains(lc, "m") && strings.Contains(lc, "d"):
			return "D4"
		default:
			return "D1"
		}
	}
	sec := xlsxSplitFormatSections(c)[0]
	dec := 0
	if dot := strings.IndexByte(sec, '.'); dot >= 0 {
		for i := dot + 1; i < len(sec); i++ {
			if sec[i] == '0' || sec[i] == '#' || sec[i] == '?' {
				dec++
			} else if sec[i] != '"' && sec[i] != '_' {
				break
			}
		}
	}
	suffix := strconv.Itoa(dec)
	switch {
	case strings.Contains(sec, "%"):
		return "P" + suffix
	case strings.ContainsAny(sec, "Ee") && (strings.Contains(sec, "E+") || strings.Contains(sec, "E-") || strings.Contains(sec, "e+") || strings.Contains(sec, "e-")):
		return "S" + suffix
	case strings.ContainsAny(sec, "$¥￥€£"):
		return "C" + suffix
	case strings.Contains(sec, ","):
		return "," + suffix
	case strings.ContainsAny(sec, "0#"):
		return "F" + suffix
	}
	return "G"
}

// xlsxParseComplex 解析Excel复数文本（支持a+bi、a-bj、纯实数、纯虚数与i/j后缀，拒绝NaN与Inf）
// 入参: s 复数字符串
// 返回: complex128 解析出的复数值, string 虚部单位后缀("i"或"j"), bool 是否解析成功
func xlsxParseComplex(s string) (complex128, string, bool) {
	str := strings.TrimSpace(s)
	if str == "" {
		return 0, "i", false
	}
	if fv, ok := xlsxParseFiniteFloat(str); ok {
		return complex(fv, 0), "i", true
	}
	last := str[len(str)-1]
	if last != 'i' && last != 'j' {
		return 0, "i", false
	}
	suffix := string(last)
	body := str[:len(str)-1]
	if body == "" || body == "+" {
		return complex(0, 1), suffix, true
	}
	if body == "-" {
		return complex(0, -1), suffix, true
	}
	splitIdx := -1
	for i := len(body) - 1; i > 0; i-- {
		if (body[i] == '+' || body[i] == '-') && body[i-1] != 'e' && body[i-1] != 'E' {
			splitIdx = i
			break
		}
	}
	if splitIdx < 0 {
		im, ok := xlsxParseFiniteFloat(body)
		if !ok {
			return 0, suffix, false
		}
		return complex(0, im), suffix, true
	}
	reStr := body[:splitIdx]
	imStr := body[splitIdx:]
	re, ok1 := xlsxParseFiniteFloat(reStr)
	if !ok1 {
		return 0, suffix, false
	}
	var im float64
	if imStr == "+" {
		im = 1
	} else if imStr == "-" {
		im = -1
	} else {
		var ok2 bool
		im, ok2 = xlsxParseFiniteFloat(imStr)
		if !ok2 {
			return 0, suffix, false
		}
	}
	return complex(re, im), suffix, true
}

// xlsxFormatComplex 将complex128格式化为Excel标准复数字符串
// 入参: z 复数值, suffix 虚部单位后缀("i"或"j")
// 返回: string 格式化后的复数文本
func xlsxFormatComplex(z complex128, suffix string) string {
	if suffix != "j" {
		suffix = "i"
	}
	re, im := real(z), imag(z)
	if math.Abs(re) < 1e-15 {
		re = 0
	}
	if math.Abs(im) < 1e-15 {
		im = 0
	}
	fmtF := func(v float64) string {
		if v == 0 {
			return "0"
		}
		return strconv.FormatFloat(v, 'g', 15, 64)
	}
	if im == 0 {
		return fmtF(re)
	}
	if re == 0 {
		if im == 1 {
			return suffix
		}
		if im == -1 {
			return "-" + suffix
		}
		return fmtF(im) + suffix
	}
	if im == 1 {
		return fmtF(re) + "+" + suffix
	}
	if im == -1 {
		return fmtF(re) + "-" + suffix
	}
	if im > 0 {
		return fmtF(re) + "+" + fmtF(im) + suffix
	}
	return fmtF(re) + fmtF(im) + suffix
}

// xlsxSafeMatrixDims 校验浮点矩阵维度并防整数乘法溢出与超大内存分配
// 入参: rF 行数浮点值, cF 列数浮点值, maxCells 允许的最大单元格总数
// 返回: int 安全行数, int 安全列数, bool 维度是否合法且在安全预算内
func xlsxSafeMatrixDims(rF, cF float64, maxCells int) (int, int, bool) {
	if math.IsNaN(rF) || math.IsInf(rF, 0) || math.IsNaN(cF) || math.IsInf(cF, 0) {
		return 0, 0, false
	}
	rt := math.Trunc(rF)
	ct := math.Trunc(cF)
	if rt < 1 || ct < 1 || rt > float64(maxCells) || ct > float64(maxCells) {
		return 0, 0, false
	}
	r := int(rt)
	c := int(ct)
	if r > maxCells/c {
		return 0, 0, false
	}
	return r, c, true
}

// xlsxNormalizeRegexRepl 将Excel365正则替换模板中的$&规范化为Go regexp的${0}并保留$$转义与$1捕获组语义
// 入参: repl 原始Excel替换模板字符串
// 返回: string 适配Go regexp的替换模板字符串
func xlsxNormalizeRegexRepl(repl string) string {
	if !strings.Contains(repl, "$&") {
		return repl
	}
	var sb strings.Builder
	sb.Grow(len(repl) + 8)
	n := len(repl)
	for i := 0; i < n; i++ {
		if repl[i] == '$' && i+1 < n {
			nx := repl[i+1]
			if nx == '$' {
				sb.WriteString("$$")
				i++
				continue
			}
			if nx == '&' {
				sb.WriteString("${0}")
				i++
				continue
			}
		}
		sb.WriteByte(repl[i])
	}
	return sb.String()
}

// xlsxBesselI 计算整数阶修正第一类贝塞尔函数I_n(x)
// 入参: x 实数自变量, n 非负整数阶数
// 返回: float64 I_n(x)函数值
func xlsxBesselI(x float64, n int) float64 {
	if n < 0 {
		return math.NaN()
	}
	sign := 1.0
	if x < 0 {
		if n%2 == 1 {
			sign = -1.0
		}
		x = -x
	}
	if x == 0 {
		if n == 0 {
			return 1
		}
		return 0
	}
	if x <= 12.0+float64(n) {
		half := x * 0.5
		lg, _ := math.Lgamma(float64(n + 1))
		term := math.Exp(float64(n)*math.Log(half) - lg)
		sum := term
		h2 := half * half
		for k := 1; k <= 200; k++ {
			term *= h2 / (float64(k) * float64(n+k))
			sum += term
			if math.Abs(term) <= math.Abs(sum)*1e-15 {
				break
			}
		}
		return sign * sum
	}
	mu := 4.0 * float64(n) * float64(n)
	inv8x := 1.0 / (8.0 * x)
	term := 1.0
	sum := 1.0
	for k := 1; k <= 30; k++ {
		num := mu - float64((2*k-1)*(2*k-1))
		next := -term * num * inv8x / float64(k)
		if math.Abs(next) > math.Abs(term) && k > 4 {
			break
		}
		term = next
		sum += term
		if math.Abs(term) <= math.Abs(sum)*1e-15 {
			break
		}
	}
	return sign * (math.Exp(x) / math.Sqrt(2.0*math.Pi*x)) * sum
}

// xlsxBesselKContext 在支持Context取消的前提下计算整数阶修正第二类贝塞尔函数K_n(x)
// 入参: ctx 取消Context，nil不检查取消, x 正实数自变量, n 非负整数阶数
// 返回: float64 K_n(x)函数值, error Context取消错误
func xlsxBesselKContext(ctx context.Context, x float64, n int) (float64, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return math.NaN(), err
		}
	}
	if x <= 0 || n < 0 {
		return math.NaN(), nil
	}
	const eulerGamma = 0.5772156649015328606
	k0 := func(v float64) float64 {
		if v <= 2.0 {
			y := v * v * 0.25
			i0 := xlsxBesselI(v, 0)
			return -math.Log(v*0.5)*i0 - eulerGamma + y*(0.42278420+y*(0.23069756+y*(0.03488590+y*(0.00262698+y*(0.00010750+y*0.00000740)))))
		}
		y := 2.0 / v
		return (math.Exp(-v) / math.Sqrt(v)) * (1.25331414 + y*(-0.07832358+y*(0.02189568+y*(-0.01062446+y*(0.00587872+y*(-0.00251540+y*0.00053208))))))
	}
	k1 := func(v float64) float64 {
		if v <= 2.0 {
			y := v * v * 0.25
			i1 := xlsxBesselI(v, 1)
			return math.Log(v*0.5)*i1 + (1.0/v)*(1.0+y*(0.15443144+y*(-0.67278579+y*(-0.18156897+y*(-0.01919402+y*(-0.00110404+y*(-0.00004686)))))))
		}
		y := 2.0 / v
		return (math.Exp(-v) / math.Sqrt(v)) * (1.25331414 + y*(0.23498619+y*(-0.03655620+y*(0.01504268+y*(-0.00780353+y*(0.00325614+y*(-0.00068245)))))))
	}
	if n == 0 {
		return k0(x), nil
	}
	if n == 1 {
		return k1(x), nil
	}
	bkm := k0(x)
	bk := k1(x)
	tox := 2.0 / x
	for j := 1; j < n; j++ {
		if j&1023 == 0 && ctx != nil {
			if err := ctx.Err(); err != nil {
				return math.NaN(), err
			}
		}
		bkp := bkm + float64(j)*tox*bk
		bkm = bk
		bk = bkp
		if math.IsInf(bk, 0) || math.IsNaN(bk) {
			return bk, nil
		}
	}
	return bk, nil
}

// xlsxResolveConvertUnit 解析CONVERT单位字符串（含十进制SI前缀与二进制IEC前缀，面积/体积SI前缀按平方/立方换算）返回物理维度与到基准单位的换算因子
// 入参: u 单位名称字符串
// 返回: string 物理维度标识, float64 换算因子, bool 是否为已知合法单位
func xlsxResolveConvertUnit(u string) (string, float64, bool) {
	if def, ok := xlsxConvertUnits[u]; ok {
		return def.dim, def.factor, true
	}
	applySI := func(def xlsxConvertUnit, mult float64) float64 {
		switch def.siPow {
		case 2:
			return def.factor * mult * mult
		case 3:
			return def.factor * mult * mult * mult
		default:
			return def.factor * mult
		}
	}
	if len(u) > 2 {
		p2 := u[:2]
		rest2 := u[2:]
		if mult, ok := xlsxConvertBinPrefixes[p2]; ok {
			if def, ok2 := xlsxConvertUnits[rest2]; ok2 && def.bin {
				return def.dim, def.factor * mult, true
			}
		}
		if mult, ok := xlsxConvertSIPrefixes[p2]; ok {
			if def, ok2 := xlsxConvertUnits[rest2]; ok2 && def.si {
				return def.dim, applySI(def, mult), true
			}
		}
	}
	if len(u) > 1 {
		p1 := u[:1]
		rest1 := u[1:]
		if mult, ok := xlsxConvertSIPrefixes[p1]; ok {
			if def, ok2 := xlsxConvertUnits[rest1]; ok2 && def.si {
				return def.dim, applySI(def, mult), true
			}
		}
	}
	return "", 0, false
}

// xlsxConvertTemp 执行温度单位之间的精确线性仿射换算（支持C/F/K/Rank/Reau及其缩写）
// 入参: v 源温度值, from 源温度单位, to 目标温度单位
// 返回: float64 换算后温度值, bool 两个单位是否均为温度单位
func xlsxConvertTemp(v float64, from, to string) (float64, bool) {
	toKelvin := func(val float64, u string) (float64, bool) {
		switch u {
		case "C", "cel":
			return val + 273.15, true
		case "F", "fah":
			return (val-32.0)*5.0/9.0 + 273.15, true
		case "K", "kel":
			return val, true
		case "Rank":
			return val * 5.0 / 9.0, true
		case "Reau":
			return val*1.25 + 273.15, true
		}
		return 0, false
	}
	fromKelvin := func(k float64, u string) (float64, bool) {
		switch u {
		case "C", "cel":
			return k - 273.15, true
		case "F", "fah":
			return (k-273.15)*9.0/5.0 + 32.0, true
		case "K", "kel":
			return k, true
		case "Rank":
			return k * 9.0 / 5.0, true
		case "Reau":
			return (k - 273.15) * 0.8, true
		}
		return 0, false
	}
	k, ok1 := toKelvin(v, from)
	if !ok1 {
		return 0, false
	}
	res, ok2 := fromKelvin(k, to)
	if !ok2 {
		return 0, false
	}
	return res, true
}

// xlsxAddMonthsEOM 将日期沿月数偏移并在源日期为月末时对齐目标月月末（证券付息日标准规则）
// 入参: t 基准日期, months 月偏移量, keepEOM 是否保持月末对齐
// 返回: time.Time 偏移后的日期
func xlsxAddMonthsEOM(t time.Time, months int, keepEOM bool) time.Time {
	total := (t.Year()*12 + int(t.Month()) - 1) + months
	ny := total / 12
	nm := total%12 + 1
	if total < 0 && total%12 != 0 {
		ny--
		nm += 12
	}
	maxD := xlsxDaysInMonth(ny, time.Month(nm))
	nd := t.Day()
	if keepEOM || nd > maxD {
		nd = maxD
	}
	return time.Date(ny, time.Month(nm), nd, 0, 0, 0, 0, time.UTC)
}

// xlsxDayCountDiff 按Excel日计数基准basis(0..4)计算两个日期之间的计息天数
// 入参: d1 起始日期, d2 结束日期, basis 日计数基准(0=US30/360,1=实际/实际,2=实际/360,3=实际/365,4=欧式30/360)
// 返回: float64 计息天数
func xlsxDayCountDiff(d1, d2 time.Time, basis int) float64 {
	if basis == 1 || basis == 2 || basis == 3 {
		return d2.Sub(d1).Hours() / 24.0
	}
	y1, m1, day1 := d1.Year(), int(d1.Month()), d1.Day()
	y2, m2, day2 := d2.Year(), int(d2.Month()), d2.Day()
	if basis == 4 {
		if day1 == 31 {
			day1 = 30
		}
		if day2 == 31 {
			day2 = 30
		}
	} else {
		eom1 := day1 == xlsxDaysInMonth(y1, time.Month(m1))
		eom2 := day2 == xlsxDaysInMonth(y2, time.Month(m2))
		if m1 == 2 && eom1 && m2 == 2 && eom2 {
			day2 = 30
		}
		if day1 == 31 || (m1 == 2 && eom1) {
			day1 = 30
		}
		if day2 == 31 && day1 == 30 {
			day2 = 30
		}
	}
	return float64((y2-y1)*360 + (m2-m1)*30 + (day2 - day1))
}

// xlsxCouponSchedule 计算固定收益证券的上次付息日PCD、下次付息日NCD、剩余付息次数N以及各计息期天数
// 入参: settlement 结算日序列号, maturity 到期日序列号, freq 年付息频次(1/2/4), basis 日计数基准(0..4), date1904 是否启用1904历法
// 返回: time.Time PCD, time.Time NCD, int 剩余付息次数, float64 E付息期天数, float64 A已计息天数, float64 DSC距下次付息天数, bool 参数是否合法
func xlsxCouponSchedule(settlement, maturity float64, freq, basis int, date1904 bool) (time.Time, time.Time, int, float64, float64, float64, bool) {
	if (freq != 1 && freq != 2 && freq != 4) || basis < 0 || basis > 4 {
		return time.Time{}, time.Time{}, 0, 0, 0, 0, false
	}
	sDay := math.Floor(settlement)
	mDay := math.Floor(maturity)
	if sDay >= mDay {
		return time.Time{}, time.Time{}, 0, 0, 0, 0, false
	}
	ts := xlsxSerialToTime(sDay, date1904)
	tm := xlsxSerialToTime(mDay, date1904)
	ts = time.Date(ts.Year(), ts.Month(), ts.Day(), 0, 0, 0, 0, time.UTC)
	tm = time.Date(tm.Year(), tm.Month(), tm.Day(), 0, 0, 0, 0, time.UTC)
	stepM := 12 / freq
	keepEOM := tm.Day() == xlsxDaysInMonth(tm.Year(), tm.Month())
	ncd := tm
	const maxCouponIter = 40000
	for n := 1; n <= maxCouponIter; n++ {
		prev := xlsxAddMonthsEOM(tm, -n*stepM, keepEOM)
		if !prev.Before(ncd) {
			return time.Time{}, time.Time{}, 0, 0, 0, 0, false
		}
		if !prev.After(ts) {
			pcd := prev
			var eDays, aDays, dscDays float64
			switch basis {
			case 0, 4:
				eDays = 360.0 / float64(freq)
				aDays = xlsxDayCountDiff(pcd, ts, basis)
				dscDays = eDays - aDays
				if dscDays < 0 {
					dscDays = 0
				}
			case 1:
				eDays = ncd.Sub(pcd).Hours() / 24.0
				aDays = ts.Sub(pcd).Hours() / 24.0
				dscDays = ncd.Sub(ts).Hours() / 24.0
			case 2:
				eDays = 360.0 / float64(freq)
				aDays = ts.Sub(pcd).Hours() / 24.0
				dscDays = ncd.Sub(ts).Hours() / 24.0
			case 3:
				eDays = 365.0 / float64(freq)
				aDays = ts.Sub(pcd).Hours() / 24.0
				dscDays = ncd.Sub(ts).Hours() / 24.0
			}
			if eDays <= 0 {
				return time.Time{}, time.Time{}, 0, 0, 0, 0, false
			}
			return pcd, ncd, n, eDays, aDays, dscDays, true
		}
		ncd = prev
	}
	return time.Time{}, time.Time{}, 0, 0, 0, 0, false
}

// xlsxQuasiPeriodDays 按Excel证券计息基准basis(0..4)计算单个准付息周期的标准长度天数
// 入参: d1 准周期起始日期, d2 准周期结束日期, freq 年付息频次(1/2/4), basis 日计数基准(0..4)
// 返回: float64 准付息周期天数
func xlsxQuasiPeriodDays(d1, d2 time.Time, freq, basis int) float64 {
	switch basis {
	case 1:
		return d2.Sub(d1).Hours() / 24.0
	case 3:
		return 365.0 / float64(freq)
	default:
		return 360.0 / float64(freq)
	}
}

// xlsxOddFirstCouponPriceCore 计算首期畸零(短/长)付息债券每百元面值净价（支持准付息期拆分与basis 0..4）
// 入参: settlement 结算日序列号, maturity 到期日序列号, issue 发行日序列号, firstCoupon 首付息日序列号, rate 票面年利率, yld 到期收益率, redemption 到期兑付价, freq 年付息频次(1/2/4), basis 日计数基准(0..4), date1904 是否启用1904历法
// 返回: float64 债券净价, bool 参数与计算是否有效
func xlsxOddFirstCouponPriceCore(settlement, maturity, issue, firstCoupon, rate, yld, redemption float64, freq, basis int, date1904 bool) (float64, bool) {
	if (freq != 1 && freq != 2 && freq != 4) || basis < 0 || basis > 4 || rate < 0 || redemption <= 0 {
		return 0, false
	}
	ff := float64(freq)
	base := 1.0 + yld/ff
	if base <= 0 {
		return 0, false
	}
	sDay := math.Floor(settlement)
	mDay := math.Floor(maturity)
	iDay := math.Floor(issue)
	fDay := math.Floor(firstCoupon)
	if iDay > sDay || sDay >= fDay || fDay >= mDay {
		return 0, false
	}
	toUTCDate := func(ser float64) time.Time {
		t := xlsxSerialToTime(ser, date1904)
		return time.Date(t.Year(), t.Month(), t.Day(), 0, 0, 0, 0, time.UTC)
	}
	ts, tm, ti, tf := toUTCDate(sDay), toUTCDate(mDay), toUTCDate(iDay), toUTCDate(fDay)
	stepM := 12 / freq
	matEOM := tm.Day() == xlsxDaysInMonth(tm.Year(), tm.Month())
	fcEOM := tf.Day() == xlsxDaysInMonth(tf.Year(), tf.Month())
	const maxCouponIter = 40000
	n := 0
	for k := 1; k <= maxCouponIter; k++ {
		prevEOM := xlsxAddMonthsEOM(tm, -k*stepM, matEOM)
		if prevEOM.Equal(tf) {
			n = k + 1
			break
		}
		if matEOM && !fcEOM {
			prevFixed := xlsxAddMonthsEOM(tm, -k*stepM, false)
			if prevFixed.Equal(tf) {
				n = k + 1
				break
			}
			if prevEOM.Before(tf) && prevFixed.Before(tf) {
				return 0, false
			}
		} else if prevEOM.Before(tf) {
			return 0, false
		}
	}
	if n <= 0 {
		return 0, false
	}
	qRev := []time.Time{tf}
	for k := 1; k <= maxCouponIter; k++ {
		prev := xlsxAddMonthsEOM(tf, -k*stepM, fcEOM)
		qRev = append(qRev, prev)
		if !prev.After(ti) {
			break
		}
	}
	if len(qRev) < 2 || qRev[len(qRev)-1].After(ti) {
		return 0, false
	}
	nc := len(qRev) - 1
	qDates := make([]time.Time, len(qRev))
	for i := range qRev {
		qDates[i] = qRev[len(qRev)-1-i]
	}
	tCoupon := 0.0
	tAccrued := 0.0
	x := 0.0
	foundSettle := false
	for i := 1; i <= nc; i++ {
		qPrev := qDates[i-1]
		qNext := qDates[i]
		nl := xlsxQuasiPeriodDays(qPrev, qNext, freq, basis)
		if nl <= 0 {
			return 0, false
		}
		startI := qPrev
		if ti.After(startI) {
			startI = ti
		}
		dc := xlsxDayCountDiff(startI, qNext, basis)
		tCoupon += dc / nl
		if ts.After(startI) {
			if !ts.Before(qNext) {
				tAccrued += dc / nl
			} else {
				tAccrued += xlsxDayCountDiff(startI, ts, basis) / nl
			}
		}
		if !ts.Before(qPrev) && ts.Before(qNext) {
			dsc := xlsxDayCountDiff(ts, qNext, basis)
			x = dsc/nl + float64(nc-i)
			foundSettle = true
		}
	}
	if !foundSettle {
		return 0, false
	}
	cpn := 100.0 * rate / ff
	price := redemption/math.Pow(base, float64(n-1)+x) + (cpn*tCoupon)/math.Pow(base, x)
	for k := 2; k <= n; k++ {
		price += cpn / math.Pow(base, float64(k-1)+x)
	}
	price -= cpn * tAccrued
	if math.IsNaN(price) || math.IsInf(price, 0) {
		return 0, false
	}
	return price, true
}

// xlsxOddFirstCouponYield 使用牛顿迭代与自适应区间二分高精度求解首期畸零付息债券到期收益率
// 入参: settlement 结算日序列号, maturity 到期日序列号, issue 发行日序列号, firstCoupon 首付息日序列号, rate 票面年利率, pr 每百元债券净价, redemption 到期兑付价, freq 年付息频次(1/2/4), basis 日计数基准(0..4), date1904 是否启用1904历法
// 返回: float64 到期收益率, bool 是否求解成功
func xlsxOddFirstCouponYield(settlement, maturity, issue, firstCoupon, rate, pr, redemption float64, freq, basis int, date1904 bool) (float64, bool) {
	if pr <= 0 {
		return 0, false
	}
	evalF := func(yld float64) (float64, bool) {
		p, ok := xlsxOddFirstCouponPriceCore(settlement, maturity, issue, firstCoupon, rate, yld, redemption, freq, basis, date1904)
		if !ok {
			return 0, false
		}
		return p - pr, true
	}
	y := rate
	if y <= 0 {
		y = 0.05
	}
	if _, ok := evalF(y); !ok {
		return 0, false
	}
	minY := -float64(freq) + 1e-6
	for iter := 0; iter < 100; iter++ {
		f, ok := evalF(y)
		if !ok {
			break
		}
		if math.Abs(f) < 1e-11 {
			return y, true
		}
		eps := 1e-7
		fPlus, ok1 := evalF(y + eps)
		fMinus, ok2 := evalF(y - eps)
		if !ok1 || !ok2 {
			break
		}
		df := (fPlus - fMinus) / (2.0 * eps)
		if math.Abs(df) < 1e-15 {
			break
		}
		next := y - f/df
		if next <= minY {
			next = 0.5 * (y + minY)
		}
		if math.Abs(next-y) < 1e-12 {
			if fn, ok3 := evalF(next); ok3 && math.Abs(fn) < 1e-8 {
				return next, true
			}
			break
		}
		y = next
	}
	lo := minY
	hi := math.Max(1.0, rate*2.0+0.1)
	fLo, okL := evalF(lo)
	fHi, okH := evalF(hi)
	if !okL || !okH {
		return 0, false
	}
	for expand := 0; expand < 40 && fLo*fHi > 0; expand++ {
		hi *= 2.0
		fHi, okH = evalF(hi)
		if !okH {
			return 0, false
		}
	}
	if fLo*fHi > 0 {
		return 0, false
	}
	for iter := 0; iter < 120; iter++ {
		mid := 0.5 * (lo + hi)
		fMid, okM := evalF(mid)
		if !okM {
			return 0, false
		}
		if math.Abs(fMid) < 1e-11 || hi-lo < 1e-12 {
			return mid, true
		}
		if fLo*fMid <= 0 {
			hi = mid
		} else {
			lo = mid
			fLo = fMid
		}
	}
	return 0.5 * (lo + hi), true
}

// xlsxOddLastCouponTerms 计算尾期畸零(短/长)付息债券跨准付息期的总票息份额、应计份额与剩余折现份额
// 入参: settlement 结算日序列号, maturity 到期日序列号, lastInterest 上次付息日序列号, freq 年付息频次(1/2/4), basis 日计数基准(0..4), date1904 是否启用1904历法
// 返回: float64 总票息份额, float64 应计利息份额, float64 剩余折现份额, bool 参数是否合法
func xlsxOddLastCouponTerms(settlement, maturity, lastInterest float64, freq, basis int, date1904 bool) (float64, float64, float64, bool) {
	if (freq != 1 && freq != 2 && freq != 4) || basis < 0 || basis > 4 {
		return 0, 0, 0, false
	}
	sDay := math.Floor(settlement)
	mDay := math.Floor(maturity)
	lDay := math.Floor(lastInterest)
	if lDay >= sDay || sDay >= mDay {
		return 0, 0, 0, false
	}
	toUTCDate := func(ser float64) time.Time {
		t := xlsxSerialToTime(ser, date1904)
		return time.Date(t.Year(), t.Month(), t.Day(), 0, 0, 0, 0, time.UTC)
	}
	ts, tm, tl := toUTCDate(sDay), toUTCDate(mDay), toUTCDate(lDay)
	stepM := 12 / freq
	liEOM := tl.Day() == xlsxDaysInMonth(tl.Year(), tl.Month())
	const maxCouponIter = 40000
	qDates := []time.Time{tl}
	for k := 1; k <= maxCouponIter; k++ {
		next := xlsxAddMonthsEOM(tl, k*stepM, liEOM)
		qDates = append(qDates, next)
		if !next.Before(tm) {
			break
		}
	}
	if len(qDates) < 2 || qDates[len(qDates)-1].Before(tm) {
		return 0, 0, 0, false
	}
	tTotal, tAccrued, tRem := 0.0, 0.0, 0.0
	for i := 1; i < len(qDates); i++ {
		qPrev := qDates[i-1]
		qNext := qDates[i]
		nl := xlsxQuasiPeriodDays(qPrev, qNext, freq, basis)
		if nl <= 0 {
			return 0, 0, 0, false
		}
		endAll := qNext
		if tm.Before(endAll) {
			endAll = tm
		}
		if endAll.After(qPrev) {
			tTotal += xlsxDayCountDiff(qPrev, endAll, basis) / nl
		}
		if ts.After(qPrev) {
			endAcc := qNext
			if ts.Before(endAcc) {
				endAcc = ts
			}
			tAccrued += xlsxDayCountDiff(qPrev, endAcc, basis) / nl
		}
		if endAll.After(ts) && qNext.After(ts) {
			startRem := qPrev
			if ts.After(startRem) {
				startRem = ts
			}
			if endAll.After(startRem) {
				tRem += xlsxDayCountDiff(startRem, endAll, basis) / nl
			}
		}
	}
	if tRem <= 0 {
		return 0, 0, 0, false
	}
	return tTotal, tAccrued, tRem, true
}

// xlsxOddLastCouponPrice 计算尾期畸零(短/长)付息债券每百元面值净价
// 入参: settlement 结算日序列号, maturity 到期日序列号, lastInterest 上次付息日序列号, rate 票面年利率, yld 到期收益率, redemption 到期兑付价, freq 年付息频次(1/2/4), basis 日计数基准(0..4), date1904 是否启用1904历法
// 返回: float64 债券净价, bool 参数与计算是否有效
func xlsxOddLastCouponPrice(settlement, maturity, lastInterest, rate, yld, redemption float64, freq, basis int, date1904 bool) (float64, bool) {
	if rate < 0 || yld < 0 || redemption <= 0 {
		return 0, false
	}
	tTotal, tAccrued, tRem, ok := xlsxOddLastCouponTerms(settlement, maturity, lastInterest, freq, basis, date1904)
	if !ok {
		return 0, false
	}
	ff := float64(freq)
	cpn := 100.0 * rate / ff
	denom := 1.0 + (yld/ff)*tRem
	if denom <= 0 {
		return 0, false
	}
	price := (redemption+cpn*tTotal)/denom - cpn*tAccrued
	if math.IsNaN(price) || math.IsInf(price, 0) {
		return 0, false
	}
	return price, true
}

// xlsxOddLastCouponYield 按闭式单利折现公式反解尾期畸零(短/长)付息债券到期收益率
// 入参: settlement 结算日序列号, maturity 到期日序列号, lastInterest 上次付息日序列号, rate 票面年利率, pr 每百元债券净价, redemption 到期兑付价, freq 年付息频次(1/2/4), basis 日计数基准(0..4), date1904 是否启用1904历法
// 返回: float64 到期收益率, bool 参数与计算是否有效
func xlsxOddLastCouponYield(settlement, maturity, lastInterest, rate, pr, redemption float64, freq, basis int, date1904 bool) (float64, bool) {
	if rate < 0 || pr <= 0 || redemption <= 0 {
		return 0, false
	}
	tTotal, tAccrued, tRem, ok := xlsxOddLastCouponTerms(settlement, maturity, lastInterest, freq, basis, date1904)
	if !ok {
		return 0, false
	}
	ff := float64(freq)
	cpn := 100.0 * rate / ff
	denom := pr + cpn*tAccrued
	if denom <= 0 {
		return 0, false
	}
	yld := ((redemption+cpn*tTotal)/denom - 1.0) * (ff / tRem)
	if math.IsNaN(yld) || math.IsInf(yld, 0) {
		return 0, false
	}
	return yld, true
}

// xlsxBetaInv 使用二分夹逼与牛顿迭代高精度求解Beta分布分位数I_x(a,b)=p
// 入参: p 累积概率(0..1), a 形状参数a(>0), b 形状参数b(>0)
// 返回: float64 分位数值x, bool 是否求解成功
func xlsxBetaInv(p, a, b float64) (float64, bool) {
	if p < 0 || p > 1 || a <= 0 || b <= 0 {
		return 0, false
	}
	if p == 0 {
		return 0, true
	}
	if p == 1 {
		return 1, true
	}
	lo, hi := 0.0, 1.0
	x := a / (a + b)
	la, _ := math.Lgamma(a)
	lb, _ := math.Lgamma(b)
	lab, _ := math.Lgamma(a + b)
	logNorm := lab - la - lb
	fTol := math.Max(1e-300, 1e-13*math.Min(p, 1.0-p))
	for iter := 0; iter < 200; iter++ {
		fx := xlsxRegIncompleteBeta(a, b, x) - p
		if math.Abs(fx) <= fTol {
			return x, true
		}
		if fx < 0 {
			lo = x
		} else {
			hi = x
		}
		pdf := math.Exp(logNorm + (a-1.0)*math.Log(x) + (b-1.0)*math.Log(1.0-x))
		next := x
		if pdf > 1e-300 && !math.IsInf(pdf, 0) && !math.IsNaN(pdf) {
			next = x - fx/pdf
		}
		if next <= lo || next >= hi || math.IsNaN(next) {
			next = 0.5 * (lo + hi)
		}
		if hi-lo <= 1e-14*math.Max(math.Abs(next), 1e-300)+1e-300 {
			return next, true
		}
		x = next
	}
	return 0.5 * (lo + hi), true
}

// xlsxGammaInv 使用二分夹逼与牛顿迭代高精度求解Gamma分布分位数P(alpha, x/beta)=p
// 入参: p 累积概率[0,1), alpha 形状参数(>0), beta 尺度参数(>0)
// 返回: float64 分位数值x, bool 是否求解成功
func xlsxGammaInv(p, alpha, beta float64) (float64, bool) {
	if p < 0 || p >= 1 || alpha <= 0 || beta <= 0 {
		return 0, false
	}
	if p == 0 {
		return 0, true
	}
	lo := 0.0
	hi := math.Max(1.0, alpha)
	for {
		cp, _ := xlsxRegIncompleteGammaPQ(alpha, hi)
		if cp >= p || hi > 1e100 {
			break
		}
		lo = hi
		hi *= 2.0
	}
	x := 0.5 * (lo + hi)
	la, _ := math.Lgamma(alpha)
	fTol := math.Max(1e-300, 1e-13*math.Min(p, 1.0-p))
	for iter := 0; iter < 200; iter++ {
		cp, _ := xlsxRegIncompleteGammaPQ(alpha, x)
		fx := cp - p
		if math.Abs(fx) <= fTol {
			return x * beta, true
		}
		if fx < 0 {
			lo = x
		} else {
			hi = x
		}
		pdf := math.Exp((alpha-1.0)*math.Log(x) - x - la)
		next := x
		if pdf > 1e-300 && !math.IsInf(pdf, 0) && !math.IsNaN(pdf) {
			next = x - fx/pdf
		}
		if next <= lo || next >= hi || math.IsNaN(next) {
			next = 0.5 * (lo + hi)
		}
		if hi-lo <= 1e-14*math.Max(math.Abs(next), 1e-300)+1e-300 {
			return next * beta, true
		}
		x = next
	}
	return 0.5 * (lo + hi) * beta, true
}

// xlsxFInv 基于Beta分位数变换求解F分布左尾分位数F_inv(p, d1, d2)
// 入参: p 左尾累积概率(0..1), d1 分子自由度(>0), d2 分母自由度(>0)
// 返回: float64 F分布分位数值, bool 是否求解成功
func xlsxFInv(p, d1, d2 float64) (float64, bool) {
	if p <= 0 || p >= 1 || d1 <= 0 || d2 <= 0 {
		if p == 0 && d1 > 0 && d2 > 0 {
			return 0, true
		}
		return 0, false
	}
	bx, ok := xlsxBetaInv(p, d1*0.5, d2*0.5)
	if !ok || bx >= 1.0 {
		return 0, false
	}
	return (d2 * bx) / (d1 * (1.0 - bx)), true
}

// xlsxNumberToBahtText 将数值格式化为标准泰语泰铢货币文字（Excel BAHTTEXT）
// 入参: v 金额数值
// 返回: string 泰语货币描述文本
func xlsxNumberToBahtText(v float64) string {
	digits := [10]string{"ศูนย์", "หนึ่ง", "สอง", "สาม", "สี่", "ห้า", "หก", "เจ็ด", "แปด", "เก้า"}
	places := [6]string{"", "สิบ", "ร้อย", "พัน", "หมื่น", "แสน"}
	readInt := func(n int64) string {
		if n == 0 {
			return ""
		}
		var parts []string
		chunkIdx := 0
		for n > 0 {
			chunk := int(n % 1000000)
			n /= 1000000
			var sb strings.Builder
			if chunk > 0 {
				var digs [6]int
				tmp := chunk
				for p := 0; p < 6; p++ {
					digs[p] = tmp % 10
					tmp /= 10
				}
				hasHigher := false
				for p := 5; p >= 0; p-- {
					d := digs[p]
					if d == 0 {
						continue
					}
					if p == 0 && d == 1 && hasHigher {
						sb.WriteString("เอ็ด")
					} else if p == 1 && d == 2 {
						sb.WriteString("ยี่สิบ")
					} else if p == 1 && d == 1 {
						sb.WriteString("สิบ")
					} else {
						sb.WriteString(digits[d])
						sb.WriteString(places[p])
					}
					hasHigher = true
				}
			}
			if chunkIdx > 0 && (sb.Len() > 0 || len(parts) > 0) {
				sb.WriteString("ล้าน")
			}
			parts = append(parts, sb.String())
			chunkIdx++
		}
		var out strings.Builder
		for i := len(parts) - 1; i >= 0; i-- {
			out.WriteString(parts[i])
		}
		return out.String()
	}
	neg := v < 0
	if neg {
		v = -v
	}
	satangTotal := int64(math.Round(v * 100.0))
	baht := satangTotal / 100
	satang := satangTotal % 100
	var res strings.Builder
	if neg && satangTotal > 0 {
		res.WriteString("ลบ")
	}
	if baht == 0 && satang == 0 {
		return "ศูนย์บาทถ้วน"
	}
	if baht > 0 {
		res.WriteString(readInt(baht))
		res.WriteString("บาท")
	}
	if satang == 0 {
		res.WriteString("ถ้วน")
	} else {
		res.WriteString(readInt(satang))
		res.WriteString("สตางค์")
	}
	return res.String()
}

// xlsxEvalFilterXML 安全解析本地XML字符串并按常用XPath子集求值返回匹配节点文本序列
// 入参: xmlStr 原始XML字符串, xpath XPath查询表达式
// 返回: []string 匹配到的节点或属性文本切片, bool 解析与查询是否有效
func xlsxEvalFilterXML(xmlStr, xpath string) ([]string, bool) {
	if strings.TrimSpace(xmlStr) == "" || strings.TrimSpace(xpath) == "" {
		return nil, false
	}
	const maxXMLNodes = 100000
	const maxXMLDepth = 256
	const maxXMLTextBytes = 16 << 20
	dec := xml.NewDecoder(bytes.NewReader([]byte(xmlStr)))
	dec.Strict = true
	doc := &xlsxXMLNode{name: "#document"}
	cur := doc
	nodeCount := 0
	depth := 0
	totalText := 0
	for {
		tok, err := dec.Token()
		if err != nil {
			if errors.Is(err, io.EOF) {
				break
			}
			return nil, false
		}
		switch t := tok.(type) {
		case xml.StartElement:
			depth++
			nodeCount++
			if depth > maxXMLDepth || nodeCount > maxXMLNodes {
				return nil, false
			}
			node := &xlsxXMLNode{
				name:   t.Name.Local,
				attrs:  make(map[string]string, len(t.Attr)),
				parent: cur,
			}
			for _, a := range t.Attr {
				node.attrs[a.Name.Local] = a.Value
			}
			cur.children = append(cur.children, node)
			cur = node
		case xml.EndElement:
			if depth > 0 {
				depth--
			}
			if cur.parent != nil {
				cur = cur.parent
			}
		case xml.CharData:
			if cur != doc {
				totalText += len(t)
				if totalText > maxXMLTextBytes {
					return nil, false
				}
				cur.text.Write(t)
			}
		}
	}
	if len(doc.children) == 0 {
		return nil, false
	}
	textCache := make(map[*xlsxXMLNode]string)
	nodeText := func(root *xlsxXMLNode) string {
		if root == nil {
			return ""
		}
		if s, ok := textCache[root]; ok {
			return s
		}
		if len(root.children) == 0 {
			s := root.text.String()
			textCache[root] = s
			return s
		}
		type frame struct {
			node *xlsxXMLNode
			done bool
		}
		stack := []frame{{node: root}}
		for len(stack) > 0 {
			top := stack[len(stack)-1]
			stack = stack[:len(stack)-1]
			if _, ok := textCache[top.node]; ok {
				continue
			}
			if !top.done {
				if len(top.node.children) == 0 {
					textCache[top.node] = top.node.text.String()
					continue
				}
				stack = append(stack, frame{node: top.node, done: true})
				for i := len(top.node.children) - 1; i >= 0; i-- {
					ch := top.node.children[i]
					if _, ok := textCache[ch]; !ok {
						stack = append(stack, frame{node: ch})
					}
				}
				continue
			}
			if top.node.text.Len() == 0 && len(top.node.children) == 1 {
				textCache[top.node] = textCache[top.node.children[0]]
				continue
			}
			var sb strings.Builder
			sb.WriteString(top.node.text.String())
			for _, ch := range top.node.children {
				sb.WriteString(textCache[ch])
			}
			textCache[top.node] = sb.String()
		}
		return textCache[root]
	}
	collectDesc := func(root *xlsxXMLNode) []*xlsxXMLNode {
		var acc []*xlsxXMLNode
		if root == nil || len(root.children) == 0 {
			return acc
		}
		stack := make([]*xlsxXMLNode, 0, len(root.children))
		for i := len(root.children) - 1; i >= 0; i-- {
			stack = append(stack, root.children[i])
		}
		for len(stack) > 0 {
			top := stack[len(stack)-1]
			stack = stack[:len(stack)-1]
			acc = append(acc, top)
			for i := len(top.children) - 1; i >= 0; i-- {
				stack = append(stack, top.children[i])
			}
		}
		return acc
	}
	splitUnion := func(p string) ([]string, bool) {
		var parts []string
		start := 0
		inBr := 0
		var quote byte
		for i := 0; i < len(p); i++ {
			c := p[i]
			if quote != 0 {
				if c == quote {
					quote = 0
				}
				continue
			}
			if c == '\'' || c == '"' {
				quote = c
				continue
			}
			if c == '[' {
				inBr++
			} else if c == ']' {
				inBr--
				if inBr < 0 {
					return nil, false
				}
			} else if c == '|' && inBr == 0 {
				parts = append(parts, p[start:i])
				start = i + 1
			}
		}
		if quote != 0 || inBr != 0 {
			return nil, false
		}
		parts = append(parts, p[start:])
		return parts, true
	}
	parseStepPredicates := func(expr string) (string, []string, bool) {
		n := len(expr)
		br := -1
		var quote byte
		for i := 0; i < n; i++ {
			c := expr[i]
			if quote != 0 {
				if c == quote {
					quote = 0
				}
				continue
			}
			if c == '\'' || c == '"' {
				quote = c
				continue
			}
			if c == '[' {
				br = i
				break
			}
		}
		if quote != 0 {
			return "", nil, false
		}
		if br < 0 {
			return strings.TrimSpace(expr), nil, true
		}
		tag := strings.TrimSpace(expr[:br])
		var preds []string
		i := br
		for i < n {
			for i < n && (expr[i] == ' ' || expr[i] == '\t') {
				i++
			}
			if i >= n {
				break
			}
			if expr[i] != '[' {
				return "", nil, false
			}
			start := i + 1
			depthBr := 0
			var q byte
			closed := false
			for i < n {
				c := expr[i]
				if q != 0 {
					if c == q {
						q = 0
					}
					i++
					continue
				}
				if c == '\'' || c == '"' {
					q = c
					i++
					continue
				}
				if c == '[' {
					depthBr++
				} else if c == ']' {
					depthBr--
					if depthBr == 0 {
						preds = append(preds, strings.TrimSpace(expr[start:i]))
						i++
						closed = true
						break
					}
				}
				i++
			}
			if !closed || q != 0 {
				return "", nil, false
			}
		}
		return tag, preds, true
	}
	unquoteVal := func(s string) string {
		s = strings.TrimSpace(s)
		if len(s) >= 2 && ((s[0] == '\'' && s[len(s)-1] == '\'') || (s[0] == '"' && s[len(s)-1] == '"')) {
			return s[1 : len(s)-1]
		}
		return s
	}
	type xpathStep struct {
		descendant bool
		expr       string
	}
	splitSteps := func(p string) []xpathStep {
		var steps []xpathStep
		i := 0
		n := len(p)
		for i < n {
			desc := false
			if p[i] == '/' {
				if i+1 < n && p[i+1] == '/' {
					desc = true
					i += 2
				} else {
					i++
				}
			}
			start := i
			inBr := 0
			var quote byte
			for i < n {
				c := p[i]
				if quote != 0 {
					if c == quote {
						quote = 0
					}
					i++
					continue
				}
				if c == '\'' || c == '"' {
					quote = c
					i++
					continue
				}
				if c == '[' {
					inBr++
				} else if c == ']' && inBr > 0 {
					inBr--
				} else if c == '/' && inBr == 0 {
					break
				}
				i++
			}
			seg := strings.TrimSpace(p[start:i])
			if seg != "" {
				steps = append(steps, xpathStep{descendant: desc, expr: seg})
			}
		}
		return steps
	}
	evalBranch := func(branch string) ([]string, bool) {
		b := strings.TrimSpace(branch)
		if b == "" {
			return nil, false
		}
		steps := splitSteps(b)
		if len(steps) == 0 {
			return nil, false
		}
		curNodes := []*xlsxXMLNode{doc}
		var attrResults []string
		isAttrFinal := false
		for si, st := range steps {
			if strings.HasPrefix(st.expr, "@") {
				if si != len(steps)-1 {
					return nil, false
				}
				aname := strings.TrimSpace(st.expr[1:])
				isAttrFinal = true
				targets := curNodes
				if st.descendant {
					var expanded []*xlsxXMLNode
					seenAttr := make(map[*xlsxXMLNode]bool)
					for _, cn := range curNodes {
						if cn != doc && !seenAttr[cn] {
							seenAttr[cn] = true
							expanded = append(expanded, cn)
						}
						for _, d := range collectDesc(cn) {
							if !seenAttr[d] {
								seenAttr[d] = true
								expanded = append(expanded, d)
							}
						}
					}
					targets = expanded
				}
				for _, cn := range targets {
					if aname == "*" {
						keys := make([]string, 0, len(cn.attrs))
						for k := range cn.attrs {
							keys = append(keys, k)
						}
						sort.Strings(keys)
						for _, k := range keys {
							attrResults = append(attrResults, cn.attrs[k])
						}
					} else if av, ok := cn.attrs[aname]; ok {
						attrResults = append(attrResults, av)
					}
				}
				break
			}
			if st.expr == "." {
				continue
			}
			if st.expr == ".." {
				var next []*xlsxXMLNode
				for _, cn := range curNodes {
					if cn.parent != nil {
						next = append(next, cn.parent)
					}
				}
				curNodes = next
				continue
			}
			tag, preds, okPred := parseStepPredicates(st.expr)
			if !okPred || tag == "" {
				return nil, false
			}
			var next []*xlsxXMLNode
			var seen map[*xlsxXMLNode]bool
			if st.descendant && len(curNodes) > 1 {
				seen = make(map[*xlsxXMLNode]bool)
			}
			for _, cn := range curNodes {
				var cands []*xlsxXMLNode
				if st.descendant {
					cands = collectDesc(cn)
				} else {
					cands = cn.children
				}
				var matched []*xlsxXMLNode
				for _, ch := range cands {
					if tag == "*" || ch.name == tag {
						matched = append(matched, ch)
					}
				}
				for _, pred := range preds {
					if pred == "" {
						continue
					}
					if idx, err := strconv.Atoi(pred); err == nil {
						if idx >= 1 && idx <= len(matched) {
							matched = []*xlsxXMLNode{matched[idx-1]}
						} else {
							matched = nil
						}
					} else if eq := strings.IndexByte(pred, '='); eq > 0 {
						lhs := strings.TrimSpace(pred[:eq])
						rhs := unquoteVal(pred[eq+1:])
						var filt []*xlsxXMLNode
						for _, m := range matched {
							if strings.HasPrefix(lhs, "@") {
								if av, ok := m.attrs[strings.TrimSpace(lhs[1:])]; ok && av == rhs {
									filt = append(filt, m)
								}
							} else if lhs == "text()" || lhs == "." {
								if nodeText(m) == rhs {
									filt = append(filt, m)
								}
							} else {
								for _, sub := range m.children {
									if sub.name == lhs && nodeText(sub) == rhs {
										filt = append(filt, m)
										break
									}
								}
							}
						}
						matched = filt
					} else if strings.HasPrefix(pred, "@") {
						an := strings.TrimSpace(pred[1:])
						var filt []*xlsxXMLNode
						for _, m := range matched {
							if _, ok := m.attrs[an]; ok {
								filt = append(filt, m)
							}
						}
						matched = filt
					}
				}
				if seen != nil {
					for _, m := range matched {
						if !seen[m] {
							seen[m] = true
							next = append(next, m)
						}
					}
				} else {
					next = append(next, matched...)
				}
			}
			curNodes = next
		}
		if isAttrFinal {
			return attrResults, true
		}
		out := make([]string, 0, len(curNodes))
		for _, cn := range curNodes {
			out = append(out, nodeText(cn))
		}
		return out, true
	}
	branches, okSplit := splitUnion(xpath)
	if !okSplit {
		return nil, false
	}
	var all []string
	for _, br := range branches {
		res, ok := evalBranch(br)
		if !ok {
			return nil, false
		}
		all = append(all, res...)
	}
	return all, true
}

// xlsxCalcETSContext 在支持Context取消的前提下执行FORECAST.ETS全族Holt-Winters预测与统计指标计算
// 入参: ctx 取消Context，nil不检查取消, vals 历史数值序列, timeline 对应时间序列, targetX 目标预测时间点, seasonality 季节周期(1=自动检测,0=无季节,>1=固定周期)
// 返回: float64 预测值, float64 alpha, float64 beta, float64 gamma, float64 MASE, float64 SMAPE, float64 MAE, float64 RMSE, int 有效季节周期, float64 多步预测误差放大系数, bool 是否计算成功, error Context取消错误
func xlsxCalcETSContext(ctx context.Context, vals, timeline []float64, targetX float64, seasonality int) (float64, float64, float64, float64, float64, float64, float64, float64, int, float64, bool, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, false, err
		}
	}
	n := len(vals)
	if n < 2 || len(timeline) != n {
		return 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, false, nil
	}
	type pair struct {
		x float64
		y float64
	}
	ps := make([]pair, n)
	for i := 0; i < n; i++ {
		ps[i] = pair{x: timeline[i], y: vals[i]}
	}
	sort.Slice(ps, func(i, j int) bool {
		return ps[i].x < ps[j].x
	})
	step := ps[1].x - ps[0].x
	if step <= 0 {
		return 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, false, nil
	}
	for i := 2; i < n; i++ {
		d := ps[i].x - ps[i-1].x
		if d > 0 && d < step {
			step = d
		}
	}
	y := make([]float64, n)
	for i := 0; i < n; i++ {
		y[i] = ps[i].y
	}
	seasonLen := seasonality
	if seasonLen < 0 {
		return 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, false, nil
	}
	if seasonLen == 1 {
		seasonLen = 0
		if n >= 6 {
			mean := 0.0
			for _, v := range y {
				mean += v
			}
			mean /= float64(n)
			denom := 0.0
			for _, v := range y {
				d := v - mean
				denom += d * d
			}
			if denom > 1e-12 {
				bestLag := 0
				bestACF := 0.35
				maxLag := min(n/2, 24)
				for lag := 2; lag <= maxLag; lag++ {
					if ctx != nil {
						if err := ctx.Err(); err != nil {
							return 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, false, err
						}
					}
					num := 0.0
					for i := lag; i < n; i++ {
						num += (y[i] - mean) * (y[i-lag] - mean)
					}
					acf := num / denom
					if acf > bestACF {
						bestACF = acf
						bestLag = lag
					}
				}
				seasonLen = bestLag
			}
		}
	}
	if seasonLen > 0 && n < 2*seasonLen {
		seasonLen = 0
	}
	fitHW := func(alpha, beta, gamma float64) (float64, float64, []float64, []float64) {
		fitted := make([]float64, n)
		if seasonLen >= 2 {
			season := make([]float64, seasonLen)
			avg1 := 0.0
			for i := 0; i < seasonLen; i++ {
				avg1 += y[i]
			}
			avg1 /= float64(seasonLen)
			avg2 := 0.0
			for i := seasonLen; i < 2*seasonLen; i++ {
				avg2 += y[i]
			}
			avg2 /= float64(seasonLen)
			trend := (avg2 - avg1) / float64(seasonLen)
			l0 := avg1 - trend*float64(seasonLen-1)*0.5
			for i := 0; i < seasonLen; i++ {
				season[i] = y[i] - (l0 + float64(i)*trend)
			}
			level := l0 - trend
			for i := 0; i < n; i++ {
				si := i % seasonLen
				fitted[i] = level + trend + season[si]
				prevLevel := level
				level = alpha*(y[i]-season[si]) + (1.0-alpha)*(level+trend)
				trend = beta*(level-prevLevel) + (1.0-beta)*trend
				season[si] = gamma*(y[i]-level) + (1.0-gamma)*season[si]
			}
			return level, trend, season, fitted
		}
		level := y[0]
		trend := y[1] - y[0]
		fitted[0] = y[0]
		for i := 1; i < n; i++ {
			fitted[i] = level + trend
			prevLevel := level
			level = alpha*y[i] + (1.0-alpha)*(level+trend)
			trend = beta*(level-prevLevel) + (1.0-beta)*trend
		}
		return level, trend, nil, fitted
	}
	bestAlpha, bestBeta, bestGamma := 0.3, 0.1, 0.1
	bestSSE := math.Inf(1)
	grid := []float64{0.1, 0.3, 0.5, 0.7, 0.9}
	gGrid := []float64{0.0}
	if seasonLen >= 2 {
		gGrid = []float64{0.1, 0.3, 0.5, 0.7}
	}
	for _, a := range grid {
		for _, b := range grid {
			for _, g := range gGrid {
				if ctx != nil {
					if err := ctx.Err(); err != nil {
						return 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, false, err
					}
				}
				_, _, _, fitted := fitHW(a, b, g)
				sse := 0.0
				for i := 1; i < n; i++ {
					e := y[i] - fitted[i]
					sse += e * e
				}
				if sse < bestSSE {
					bestSSE = sse
					bestAlpha, bestBeta, bestGamma = a, b, g
				}
			}
		}
	}
	level, trend, season, fitted := fitHW(bestAlpha, bestBeta, bestGamma)
	hSteps := (targetX - ps[n-1].x) / step
	forecast := level + hSteps*trend
	if seasonLen >= 2 {
		hIdx := math.Round(hSteps)
		slF := float64(seasonLen)
		siF := math.Mod(math.Mod(float64(n-1)+hIdx, slF)+slF, slF)
		si := int(siF)
		if si >= 0 && si < seasonLen {
			forecast += season[si]
		}
	}
	sumAbsErr, sumSqErr, sumSmape, naiveAbs := 0.0, 0.0, 0.0, 0.0
	cnt := 0
	for i := 1; i < n; i++ {
		ae := math.Abs(y[i] - fitted[i])
		sumAbsErr += ae
		sumSqErr += ae * ae
		den := math.Abs(y[i]) + math.Abs(fitted[i])
		if den > 1e-12 {
			sumSmape += 2.0 * ae / den
		}
		naiveAbs += math.Abs(y[i] - y[i-1])
		cnt++
	}
	mae := sumAbsErr / float64(max(1, cnt))
	rmse := math.Sqrt(sumSqErr / float64(max(1, cnt)))
	smape := sumSmape / float64(max(1, cnt))
	mase := 0.0
	if naiveAbs > 1e-12 {
		mase = sumAbsErr / naiveAbs
	}
	confScale := 1.0
	if hSteps > 1.0 {
		hFullF := math.Floor(hSteps)
		varFactor := 1.0
		if hFullF <= 1000000.0 {
			hFull := int(hFullF)
			for j := 1; j < hFull; j++ {
				if j&1023 == 0 && ctx != nil {
					if err := ctx.Err(); err != nil {
						return 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, false, err
					}
				}
				cj := bestAlpha + float64(j)*bestAlpha*bestBeta
				if seasonLen >= 2 && j%seasonLen == 0 {
					cj += bestGamma
				}
				varFactor += cj * cj
			}
		} else {
			m := hFullF - 1.0
			a := bestAlpha
			b := bestAlpha * bestBeta
			varFactor += m*a*a + a*b*m*(m+1.0) + b*b*m*(m+1.0)*(2.0*m+1.0)/6.0
			if seasonLen >= 2 {
				slF := float64(seasonLen)
				q := math.Floor(m / slF)
				g := bestGamma
				varFactor += q*g*g + 2.0*g*a*q + g*b*slF*q*(q+1.0)
			}
		}
		if frac := hSteps - hFullF; frac > 0 && hFullF >= 1.0 {
			cj := bestAlpha + hFullF*bestAlpha*bestBeta
			if seasonLen >= 2 && math.Mod(hFullF, float64(seasonLen)) == 0 {
				cj += bestGamma
			}
			varFactor += frac * cj * cj
		}
		confScale = math.Sqrt(varFactor)
	}
	return forecast, bestAlpha, bestBeta, bestGamma, mase, smape, mae, rmse, seasonLen, confScale, true, nil
}

// EvaluateFormulas 重新求值工作簿中全部公式单元格并按样式格式刷新显示文本
func (wb *Workbook) EvaluateFormulas() {
	if wb == nil || len(wb.Sheets) == 0 {
		return
	}
	_ = xlsxEvalWorkbookContextWithCalcPal(context.Background(), wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, wb.CalcProps, true, wb.IndexedColors)
	wb.dirtyData = false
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
	err := xlsxEvalWorkbookContextWithCalcPal(ctx, wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904, wb.CalcProps, true, wb.IndexedColors)
	if err == nil {
		wb.dirtyData = false
	}
	return err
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
	spillOwner := make(map[xlsxCellCoord]xlsxCellCoord)
	for sIdx, s := range wb.Sheets {
		if s == nil {
			continue
		}
		for sr, cols := range s.Rows {
			for sc, cell := range cols {
				refSpan := ""
				if cell.SpillRef != "" && xlsxCellHasFormula(cell) {
					refSpan = cell.SpillRef
				} else if strings.EqualFold(cell.FormulaType, "array") && cell.FormulaRef != "" && !cell.DynamicArray && xlsxCellHasFormula(cell) {
					refSpan = cell.FormulaRef
				}
				if refSpan == "" {
					continue
				}
				if rng, ok := xlsxParseRangeRef(refSpan); ok {
					anchor := xlsxCellCoord{sheet: sIdx, row: sr, col: sc}
					for rr := rng.StartRow; rr <= rng.EndRow; rr++ {
						for cc := rng.StartCol; cc <= rng.EndCol; cc++ {
							if rr == sr && cc == sc {
								continue
							}
							if !xlsxCellHasFormula(s.Cell(rr, cc)) {
								spillOwner[xlsxCellCoord{sheet: sIdx, row: rr, col: cc}] = anchor
							}
						}
					}
				}
			}
		}
	}
	target := xlsxCellCoord{sheet: si, row: r, col: c}
	root := target
	targetCell := sh.Cell(r, c)
	if !xlsxCellHasFormula(targetCell) {
		if anchor, ok := spillOwner[target]; ok {
			root = anchor
		} else {
			return targetCell.Text, nil
		}
	}
	ev := xlsxNewFormulaEvalWithLinks(wb.Sheets, wb.DefinedNames, wb.ExternalLinks, wb.Date1904)
	ev.ctx = ctx
	ev.resolver = FormulaResolverFromContext(ctx)
	ev.palette = wb.IndexedColors
	ev.r1c1Mode = wb.CalcProps != nil && strings.EqualFold(strings.TrimSpace(wb.CalcProps.RefMode), "R1C1")
	maxIter := 1
	iterDelta := 0.001
	if wb.CalcProps != nil && wb.CalcProps.Iterate {
		ev.iterMode = true
		ev.iterPrev = make(map[xlsxCellCoord]xlsxFormulaValue)
		maxIter = wb.CalcProps.IterateCount
		if maxIter <= 0 {
			maxIter = 100
		}
		if wb.CalcProps.IterateDelta > 0 {
			iterDelta = wb.CalcProps.IterateDelta
		}
	}
	fidx := xlsxBuildFormulaIndices(wb.Sheets)
	color := make(map[xlsxCellCoord]uint8)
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
			if xlsxCellHasFormula(uCell) {
				var ast *xlsxExpr
				dr, dc := 0, 0
				if strings.EqualFold(uCell.FormulaType, "shared") && uCell.FormulaSharedIdx >= 0 {
					if sAST, sdr, sdc, sok := ev.resolveSharedTemplate(u.sheet, u.row, u.col, uCell); sok {
						ast = sAST
						dr, dc = sdr, sdc
					}
				}
				if ast == nil && uCell.Formula != "" {
					ast = ev.parseCached(uCell.Formula)
				}
				if ast != nil {
					deps := make(map[xlsxCellCoord]struct{})
					prevDR, prevDC := ev.refRowDelta, ev.refColDelta
					ev.refRowDelta, ev.refColDelta = dr, dc
					xlsxCollectExprDepsIndexed(ev, fidx, ast, u.sheet, u.row, u.col, deps, 0)
					ev.refRowDelta, ev.refColDelta = prevDR, prevDC
					if len(spillOwner) > 0 {
						for sc, anc := range spillOwner {
							if _, exists := deps[anc]; exists {
								continue
							}
							if sc != u {
								if _, hit := deps[sc]; hit {
									deps[anc] = struct{}{}
								}
							}
						}
					}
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
						if color[d] == 0 {
							if derr := dfs(d); derr != nil {
								return derr
							}
						}
					}
				}
			}
		}
		color[u] = 2
		order = append(order, u)
		return nil
	}
	if derr := dfs(root); derr != nil {
		return "", derr
	}
	for iter := 0; iter < maxIter; iter++ {
		if iter > 0 {
			for k, v := range ev.cache {
				ev.iterPrev[k] = v
			}
			ev.cache = make(map[xlsxCellCoord]xlsxFormulaValue)
			ev.rawCache = make(map[xlsxCellCoord]xlsxFormulaValue)
			ev.vecIndices = make(map[xlsxVecKey]*xlsxVecIndex)
			ev.spillRanges = make(map[xlsxCellCoord]xlsxCellRange)
		}
		maxDiff := 0.0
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
			if !xlsxCellHasFormula(uCell) {
				continue
			}
			val := ev.evalCellRaw(u.sheet, u.row, u.col)
			if ev.abortErr != nil {
				return "", ev.abortErr
			}
			if ev.iterMode {
				scNow := ev.derefScalar(val)
				if prev, pok := ev.iterPrev[u]; pok {
					if scNow.kind == xlsxValNum && prev.kind == xlsxValNum {
						if d := math.Abs(scNow.num - prev.num); d > maxDiff {
							maxDiff = d
						}
					} else if scNow.kind != prev.kind || scNow.str != prev.str || scNow.bval != prev.bval {
						maxDiff = iterDelta + 1
					}
				} else {
					maxDiff = iterDelta + 1
				}
			}
			isLegacyCSE := strings.EqualFold(uCell.FormulaType, "array") && uCell.FormulaRef != "" && !uCell.DynamicArray
			if isLegacyCSE {
				xlsxApplyLegacyCSEArray(ev, uSh, u.sheet, u.row, u.col, uCell.FormulaRef, val, wb.Date1904)
				continue
			}
			if val.kind == xlsxValArray && (val.rows > 1 || val.cols > 1) {
				if uCell.SpillRef != "" {
					xlsxClearCellOldSpill(ev, uSh, u.sheet, u.row, u.col, uCell.SpillRef)
				}
				xlsxApplyDynamicSpill(ev, uSh, u.sheet, u.row, u.col, val, wb.Date1904)
				continue
			}
			if uCell.SpillRef != "" {
				xlsxClearCellOldSpill(ev, uSh, u.sheet, u.row, u.col, uCell.SpillRef)
				uCell.SpillRef = ""
			}
			if uCell.DynamicArray {
				uCell.DynamicArray = false
				if strings.EqualFold(uCell.FormulaType, "array") {
					uCell.FormulaType = ""
					uCell.FormulaRef = ""
				}
			}
			sc := ev.derefScalar(val)
			delete(ev.rawCache, u)
			delete(ev.spillRanges, u)
			xlsxWriteFormulaResultToCell(uSh, u.row, u.col, &uCell, sc, wb.Date1904, ev.palette)
			uSh.SetCell(u.row, u.col, uCell)
			ev.invalidateVecIndices(u.sheet, u.row, u.col)
		}
		if !ev.iterMode || (iter > 0 && maxDiff <= iterDelta) {
			break
		}
	}
	return sh.Cell(r, c).Text, nil
}

// EvaluateFormulasWithResolver 注入纯只读FormulaResolver回调并重新求值工作簿中全部公式单元格
// 入参: ctx 取消Context（nil不检查取消）, resolver 外部数据公式回调Interface
// 返回: error 空工作簿或Context取消错误
func (wb *Workbook) EvaluateFormulasWithResolver(ctx context.Context, resolver FormulaResolver) error {
	return wb.EvaluateFormulasContext(WithFormulaResolver(ctx, resolver))
}

// CalcCellValueWithResolver 注入纯只读FormulaResolver回调并按需重算目标单元格及其上游依赖子树
// 入参: ctx 取消Context（nil不检查取消）, sheetName 目标工作表名称, ref 目标单元格A1引用, resolver 外部数据公式回调Interface
// 返回: string 重算后的格式化显示文本, error 参数、取消、未找到或引用非法错误
func (wb *Workbook) CalcCellValueWithResolver(ctx context.Context, sheetName, ref string, resolver FormulaResolver) (string, error) {
	return wb.CalcCellValueContext(WithFormulaResolver(ctx, resolver), sheetName, ref)
}

// literalValue 将字面量AST节点还原为运行时xlsxFormulaValue
// 返回: xlsxFormulaValue 字面量对应的运行时公式值
func (n *xlsxExpr) literalValue() xlsxFormulaValue {
	if n.litVal != nil {
		return *n.litVal
	}
	switch n.litKind {
	case xlsxValNum:
		return xlsxFormulaValue{kind: xlsxValNum, num: n.litNum}
	case xlsxValStr, xlsxValErr:
		return xlsxFormulaValue{kind: n.litKind, str: n.name}
	case xlsxValBool:
		return xlsxFormulaValue{kind: xlsxValBool, bval: n.litBool}
	default:
		return xlsxFormulaValue{kind: n.litKind, omitted: n.litOmitted}
	}
}

// isEmptyLit 判断当前AST节点是否为空字面量（常用于检测省略的可选参数）
// 返回: bool 是否为空字面量节点
func (n *xlsxExpr) isEmptyLit() bool {
	if n.kind != xlsxExprLit {
		return false
	}
	if n.litVal != nil {
		return n.litVal.kind == xlsxValEmpty
	}
	return n.litKind == xlsxValEmpty
}

// isOmittedLit 判断当前AST节点是否为显式省略的逗号占位参数
// 返回: bool 是否为省略字面量节点
func (n *xlsxExpr) isOmittedLit() bool {
	if n.kind != xlsxExprLit {
		return false
	}
	if n.litVal != nil {
		return n.litVal.omitted
	}
	return n.litOmitted
}

// alloc 从解析器连续节点缓冲区或求值器分块Arena分配AST节点以消除逐节点堆分配
// 入参: e 待写入的AST节点值
// 返回: *xlsxExpr 已分配的AST节点指针
func (p *xlsxFormulaParser) alloc(e xlsxExpr) *xlsxExpr {
	if p.eval != nil {
		return p.eval.allocExpr(e)
	}
	if len(p.nodes) < cap(p.nodes) {
		idx := len(p.nodes)
		p.nodes = append(p.nodes, e)
		return &p.nodes[idx]
	}
	cp := e
	return &cp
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
	if p.overflow || p.depth >= xlsxMaxParseDepth {
		p.overflow = true
		p.pos = len(p.tokens)
		return p.alloc(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValErr, name: xlsxErrValue})
	}
	p.depth++
	defer func() {
		p.depth--
	}()
	left := p.parseConcat()
	for {
		tok := p.peek()
		if tok.kind == xlsxTokOp && (tok.text == "=" || tok.text == "<>" || tok.text == "<" || tok.text == "<=" || tok.text == ">" || tok.text == ">=") {
			p.next()
			right := p.parseConcat()
			left = p.alloc(xlsxExpr{kind: xlsxExprBinary, op: tok.text, left: left, right: right})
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
		left = p.alloc(xlsxExpr{kind: xlsxExprBinary, op: "&", left: left, right: right})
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
		left = p.alloc(xlsxExpr{kind: xlsxExprBinary, op: op, left: left, right: right})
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
		left = p.alloc(xlsxExpr{kind: xlsxExprBinary, op: op, left: left, right: right})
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
		left = p.alloc(xlsxExpr{kind: xlsxExprBinary, op: "^", left: left, right: right})
	}
	return left
}

// parseUnary 解析一元正负号与后缀百分比%表达式
// 返回: *xlsxExpr 解析得到的表达式AST节点
func (p *xlsxFormulaParser) parseUnary() *xlsxExpr {
	if p.overflow || p.depth >= xlsxMaxParseDepth {
		p.overflow = true
		p.pos = len(p.tokens)
		return p.alloc(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValErr, name: xlsxErrValue})
	}
	if p.peek().kind == xlsxTokOp && (p.peek().text == "+" || p.peek().text == "-") {
		p.depth++
		defer func() {
			p.depth--
		}()
		op := p.next().text
		operand := p.parseUnary()
		return p.alloc(xlsxExpr{kind: xlsxExprUnary, op: op, left: operand})
	}
	expr := p.parseIntersect()
	for p.peek().kind == xlsxTokPercent {
		p.next()
		expr = p.alloc(xlsxExpr{kind: xlsxExprPercent, left: expr})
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
		left = p.alloc(xlsxExpr{kind: xlsxExprIntersect, left: left, right: right})
	}
	return left
}

// parseRange 解析隐式交集@前缀与冒号/Trim Reference区域范围构造表达式
// 返回: *xlsxExpr 解析得到的表达式AST节点
func (p *xlsxFormulaParser) parseRange() *xlsxExpr {
	if p.overflow || p.depth >= xlsxMaxParseDepth {
		p.overflow = true
		p.pos = len(p.tokens)
		return p.alloc(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValErr, name: xlsxErrValue})
	}
	if p.peek().kind == xlsxTokAt {
		p.depth++
		defer func() {
			p.depth--
		}()
		p.next()
		return p.alloc(xlsxExpr{kind: xlsxExprImplicit, left: p.parseRange()})
	}
	left := p.parsePostfix()
	for p.peek().kind == xlsxTokColon {
		op := p.next().text
		right := p.parsePostfix()
		left = p.alloc(xlsxExpr{kind: xlsxExprRange, op: op, left: left, right: right})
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
			expr = p.alloc(xlsxExpr{kind: xlsxExprSpill, left: expr})
			continue
		}
		if p.peek().kind == xlsxTokLParen && !p.peek().spaceBefore {
			args := p.parseCallArgs()
			expr = p.alloc(xlsxExpr{kind: xlsxExprInvoke, left: expr, args: args})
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
	if p.peek().kind == xlsxTokRParen {
		p.next()
		return nil
	}
	var stackBuf [8]*xlsxExpr
	args := stackBuf[:0]
	if p.peek().kind != xlsxTokEOF {
		for {
			if p.peek().kind == xlsxTokComma {
				args = append(args, p.alloc(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValEmpty, litOmitted: true}))
			} else if p.peek().kind == xlsxTokRParen {
				args = append(args, p.alloc(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValEmpty, litOmitted: true}))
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
	if len(args) == 0 {
		return nil
	}
	if p.eval != nil {
		return p.eval.allocArgs(args)
	}
	out := make([]*xlsxExpr, len(args))
	copy(out, args)
	return out
}

// parsePrimary 解析原子字面量、单元格引用、命名名称、函数调用、括号/并集与数组常量
// 返回: *xlsxExpr 解析得到的原子表达式AST节点
func (p *xlsxFormulaParser) parsePrimary() *xlsxExpr {
	tok := p.peek()
	switch tok.kind {
	case xlsxTokNum:
		p.next()
		return p.alloc(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValNum, litNum: tok.num})
	case xlsxTokStr:
		p.next()
		return p.alloc(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValStr, name: tok.text})
	case xlsxTokBool:
		p.next()
		return p.alloc(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValBool, litBool: tok.bval})
	case xlsxTokErr:
		p.next()
		return p.alloc(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValErr, name: tok.text})
	case xlsxTokRef:
		p.next()
		return p.alloc(xlsxExpr{kind: xlsxExprRef, sheetRef: tok.sheet, refText: tok.text, parsed: xlsxParseShiftableRef(tok.text)})
	case xlsxTokIdent:
		p.next()
		if p.peek().kind == xlsxTokLParen {
			args := p.parseCallArgs()
			return p.alloc(xlsxExpr{kind: xlsxExprCall, name: tok.text, args: args})
		}
		return p.alloc(xlsxExpr{kind: xlsxExprName, name: tok.text})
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
			return p.alloc(xlsxExpr{kind: xlsxExprUnion, args: unionArgs})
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
					flat = append(flat, p.alloc(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValErr, name: xlsxErrNA}))
				}
			}
		}
		return p.alloc(xlsxExpr{kind: xlsxExprArray, args: flat, arrRows: nRows, arrCols: nCols})
	default:
		p.next()
		return p.alloc(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValErr, name: xlsxErrValue})
	}
}

// allocExpr 从求值器分块Arena连续分配单个AST节点
// 入参: node 待存储的AST节点值
// 返回: *xlsxExpr 已分配的AST节点指针
func (e *xlsxFormulaEval) allocExpr(node xlsxExpr) *xlsxExpr {
	if len(e.exprChunk) == cap(e.exprChunk) {
		e.exprChunk = make([]xlsxExpr, 0, 256)
	}
	idx := len(e.exprChunk)
	e.exprChunk = append(e.exprChunk, node)
	return &e.exprChunk[idx]
}

// allocArgs 从求值器参数切片Arena连续分配函数参数列表视图
// 入参: src 临时收集的参数AST节点切片
// 返回: []*xlsxExpr 独立容量边界的参数AST节点切片
func (e *xlsxFormulaEval) allocArgs(src []*xlsxExpr) []*xlsxExpr {
	n := len(src)
	if n == 0 {
		return nil
	}
	if len(e.argChunk)+n > cap(e.argChunk) {
		capSize := 256
		if n > capSize {
			capSize = n
		}
		e.argChunk = make([]*xlsxExpr, 0, capSize)
	}
	start := len(e.argChunk)
	e.argChunk = append(e.argChunk, src...)
	return e.argChunk[start : start+n : start+n]
}

// parseCached 缓存并返回公式文本对应的抽象语法树（复用词法缓冲与分块节点Arena）
// 入参: formula 公式文本
// 返回: *xlsxExpr 缓存或新解析的AST根节点
func (e *xlsxFormulaEval) parseCached(formula string) *xlsxExpr {
	if e.parentAST != nil {
		if ast, ok := e.parentAST[formula]; ok {
			return ast
		}
	}
	if ast, ok := e.astCache[formula]; ok {
		return ast
	}
	e.tokScratch = xlsxTokenizeFormulaIntoMode(formula, e.tokScratch[:0], e.r1c1Mode)
	var ast *xlsxExpr
	if len(e.tokScratch) == 0 {
		ast = e.allocExpr(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValEmpty})
	} else {
		p := xlsxFormulaParser{tokens: e.tokScratch, eval: e}
		ast = p.parseCompare()
		if p.overflow {
			ast = e.allocExpr(xlsxExpr{kind: xlsxExprLit, litKind: xlsxValErr, name: xlsxErrValue})
		}
	}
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

// clampExternalRange 将外部工作簿链接区域安全收敛至其缓存数据的实际有效行列边界
// 入参: rng 外部工作簿单元格区域引用
// 返回: int 起始0基行号, int 起始0基列号, int 结束0基行号, int 结束0基列号, bool 外部工作表是否存在
func (e *xlsxFormulaEval) clampExternalRange(rng xlsxCellRange) (int, int, int, int, bool) {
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
	var target *WorkbookExternalLinkSheet
	for i := range e.externalLinks {
		if e.externalLinks[i].Index == rng.extLinkIdx {
			if rng.sheet >= 0 && rng.sheet < len(e.externalLinks[i].Sheets) {
				target = &e.externalLinks[i].Sheets[rng.sheet]
			}
			break
		}
	}
	if target == nil {
		return 0, 0, -1, -1, false
	}
	if r1 >= xlsxMaxRowIdx-10 || c1 >= xlsxMaxColIdx-10 {
		maxR, maxC := -1, -1
		for r, cols := range target.Cells {
			if r > maxR {
				maxR = r
			}
			for c := range cols {
				if c > maxC {
					maxC = c
				}
			}
		}
		if r1 >= xlsxMaxRowIdx-10 {
			if maxR < r0 {
				return r0, c0, r0 - 1, c1, true
			}
			r1 = maxR
		}
		if c1 >= xlsxMaxColIdx-10 {
			if maxC < c0 {
				return r0, c0, r1, c0 - 1, true
			}
			c1 = maxC
		}
	}
	return r0, c0, r1, c1, true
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

// resolveLocalRef 在给定工作表索引下零分配解析本地单格、区域、整行或整列引用
// 入参: sheetIdx 目标工作表0基索引, ref 本地A1引用字符串
// 返回: xlsxCellRange 解析后的单元格区域, bool 是否解析成功
func (e *xlsxFormulaEval) resolveLocalRef(sheetIdx int, ref string) (xlsxCellRange, bool) {
	s := strings.TrimSpace(ref)
	if s == "" {
		return xlsxCellRange{}, false
	}
	colon := strings.IndexByte(s, ':')
	if colon < 0 {
		r, c, ok := xlsxParseCellRef(s)
		if !ok {
			return xlsxCellRange{}, false
		}
		return xlsxCellRange{sheet: sheetIdx, startRow: r, startCol: c, endRow: r, endCol: c}, true
	}
	rest := s[colon+1:]
	if strings.IndexByte(rest, ':') >= 0 {
		return xlsxCellRange{}, false
	}
	p0, p1 := strings.TrimSpace(s[:colon]), strings.TrimSpace(rest)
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
	if col0, cok0 := xlsxColNameToIndexSkipDollar(p0); cok0 {
		if col1, cok1 := xlsxColNameToIndexSkipDollar(p1); cok1 {
			if col0 > col1 {
				col0, col1 = col1, col0
			}
			return xlsxCellRange{sheet: sheetIdx, startRow: 0, startCol: col0, endRow: xlsxMaxRowIdx, endCol: col1}, true
		}
	}
	if row0, rok0 := xlsxParseRowNumSkipDollar(p0); rok0 {
		if row1, rok1 := xlsxParseRowNumSkipDollar(p1); rok1 {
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

// ensureSharedTemplates 惰性扫描工作表中的共享公式分组并登记主公式AST模板以复用偏移求值
// 入参: sheetIdx 工作表0基索引
func (e *xlsxFormulaEval) ensureSharedTemplates(sheetIdx int) {
	if sheetIdx < 0 || sheetIdx >= len(e.sheets) || e.sheets[sheetIdx] == nil {
		return
	}
	if e.sharedScanned[sheetIdx] {
		return
	}
	e.sharedScanned[sheetIdx] = true
	sh := e.sheets[sheetIdx]
	for r, cols := range sh.Rows {
		for c, cell := range cols {
			if !strings.EqualFold(cell.FormulaType, "shared") || cell.FormulaSharedIdx < 0 || cell.Formula == "" {
				continue
			}
			sk := xlsxSharedKey{sheet: sheetIdx, si: cell.FormulaSharedIdx}
			isMaster := cell.FormulaRef != ""
			if isMaster {
				if rng, ok := xlsxParseRangeRef(cell.FormulaRef); ok && (rng.StartRow != r || rng.StartCol != c) {
					isMaster = false
				}
			}
			cur := e.sharedTemplates[sk]
			if isMaster {
				e.sharedTemplates[sk] = &xlsxSharedTemplate{masterRow: r, masterCol: c, masterFormula: cell.Formula}
			} else if cur == nil && cell.sharedShiftedFormula == "" {
				e.sharedTemplates[sk] = &xlsxSharedTemplate{masterRow: r, masterCol: c, masterFormula: cell.Formula}
			} else if cur != nil && cell.sharedShiftedFormula == "" && (r < cur.masterRow || (r == cur.masterRow && c < cur.masterCol)) {
				if curCell := sh.Cell(cur.masterRow, cur.masterCol); curCell.FormulaRef == "" {
					e.sharedTemplates[sk] = &xlsxSharedTemplate{masterRow: r, masterCol: c, masterFormula: cell.Formula}
				}
			}
		}
	}
}

// resolveCellFormulaText 获取单元格有效公式文本（共享公式从格自动通过主公式平移还原实际公式）
// 入参: sheetIdx 工作表0基索引, row 零基行号, col 零基列号, cell 目标单元格结构
// 返回: string 还原后的公式文本, bool 单元格是否包含有效公式
func (e *xlsxFormulaEval) resolveCellFormulaText(sheetIdx, row, col int, cell Cell) (string, bool) {
	if cell.Formula != "" {
		return cell.Formula, true
	}
	if strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0 {
		e.ensureSharedTemplates(sheetIdx)
		if tmpl := e.sharedTemplates[xlsxSharedKey{sheet: sheetIdx, si: cell.FormulaSharedIdx}]; tmpl != nil && tmpl.masterFormula != "" {
			return xlsxShiftFormula(tmpl.masterFormula, row-tmpl.masterRow, col-tmpl.masterCol), true
		}
	}
	return "", false
}

// resolveSharedTemplate 为共享公式单元格匹配可复用的主公式AST模板及相对偏移增量
// 入参: sheetIdx 工作表0基索引, row 零基行号, col 零基列号, cell 目标单元格结构
// 返回: *xlsxExpr 可复用的主公式AST, int 行偏移增量, int 列偏移增量, bool 是否命中共享模板
func (e *xlsxFormulaEval) resolveSharedTemplate(sheetIdx, row, col int, cell Cell) (*xlsxExpr, int, int, bool) {
	if !strings.EqualFold(cell.FormulaType, "shared") || cell.FormulaSharedIdx < 0 {
		return nil, 0, 0, false
	}
	e.ensureSharedTemplates(sheetIdx)
	tmpl := e.sharedTemplates[xlsxSharedKey{sheet: sheetIdx, si: cell.FormulaSharedIdx}]
	if tmpl == nil || tmpl.masterFormula == "" {
		return nil, 0, 0, false
	}
	isMaster := row == tmpl.masterRow && col == tmpl.masterCol && cell.Formula == tmpl.masterFormula
	isUnmodifiedSlave := cell.Formula == "" || (cell.sharedShiftedFormula != "" && cell.Formula == cell.sharedShiftedFormula)
	if !isMaster && !isUnmodifiedSlave {
		return nil, 0, 0, false
	}
	if tmpl.ast == nil {
		tmpl.ast = e.parseCached(tmpl.masterFormula)
	}
	return tmpl.ast, row - tmpl.masterRow, col - tmpl.masterCol, true
}

// applyParsedRef 根据预解析引用元信息与行列偏移增量构造目标单元格区域
// 入参: sheetIdx 目标工作表0基索引, pr 预解析引用元信息, dr 行偏移增量, dc 列偏移增量
// 返回: xlsxCellRange 偏移后的单元格区域, bool 是否合法未越界
func (e *xlsxFormulaEval) applyParsedRef(sheetIdx int, pr xlsxParsedRef, dr, dc int) (xlsxCellRange, bool) {
	switch pr.kind {
	case 1:
		r, c := int(pr.r0), int(pr.c0)
		if !pr.absR0 {
			r += dr
		}
		if !pr.absC0 {
			c += dc
		}
		if r < 0 || r > xlsxMaxRowIdx || c < 0 || c > xlsxMaxColIdx {
			return xlsxCellRange{}, false
		}
		return xlsxCellRange{sheet: sheetIdx, startRow: r, startCol: c, endRow: r, endCol: c}, true
	case 2:
		r0, c0, r1, c1 := int(pr.r0), int(pr.c0), int(pr.r1), int(pr.c1)
		if !pr.absR0 {
			r0 += dr
		}
		if !pr.absC0 {
			c0 += dc
		}
		if !pr.absR1 {
			r1 += dr
		}
		if !pr.absC1 {
			c1 += dc
		}
		if r0 < 0 || r0 > xlsxMaxRowIdx || c0 < 0 || c0 > xlsxMaxColIdx || r1 < 0 || r1 > xlsxMaxRowIdx || c1 < 0 || c1 > xlsxMaxColIdx {
			return xlsxCellRange{}, false
		}
		if r0 > r1 {
			r0, r1 = r1, r0
		}
		if c0 > c1 {
			c0, c1 = c1, c0
		}
		return xlsxCellRange{sheet: sheetIdx, startRow: r0, startCol: c0, endRow: r1, endCol: c1}, true
	case 3:
		c0, c1 := int(pr.c0), int(pr.c1)
		if !pr.absC0 {
			c0 += dc
		}
		if !pr.absC1 {
			c1 += dc
		}
		if c0 < 0 || c0 > xlsxMaxColIdx || c1 < 0 || c1 > xlsxMaxColIdx {
			return xlsxCellRange{}, false
		}
		if c0 > c1 {
			c0, c1 = c1, c0
		}
		return xlsxCellRange{sheet: sheetIdx, startRow: 0, startCol: c0, endRow: xlsxMaxRowIdx, endCol: c1}, true
	case 4:
		r0, r1 := int(pr.r0), int(pr.r1)
		if !pr.absR0 {
			r0 += dr
		}
		if !pr.absR1 {
			r1 += dr
		}
		if r0 < 0 || r0 > xlsxMaxRowIdx || r1 < 0 || r1 > xlsxMaxRowIdx {
			return xlsxCellRange{}, false
		}
		if r0 > r1 {
			r0, r1 = r1, r0
		}
		return xlsxCellRange{sheet: sheetIdx, startRow: r0, startCol: 0, endRow: r1, endCol: xlsxMaxColIdx}, true
	}
	return xlsxCellRange{}, false
}

// resolveSheetTarget 解析单表、3D跨表或外部工作簿链接的工作表前缀为(sheetIdx,sheetSpan,extLinkIdx)
// 入参: curSheet 当前工作表0基索引, sheetRef 工作表前缀字符串
// 返回: int 目标工作表0基索引, int 3D跨表跨度, int 外部链接编号, bool 是否解析成功
func (e *xlsxFormulaEval) resolveSheetTarget(curSheet int, sheetRef string) (int, int, int, bool) {
	sh := strings.TrimSpace(xlsxUnquoteSheetName(sheetRef))
	if sh == "" {
		return curSheet, 0, 0, true
	}
	if strings.HasPrefix(sh, "[") {
		rb := strings.IndexByte(sh, ']')
		if rb > 1 {
			extIdx, err := strconv.Atoi(sh[1:rb])
			extSheetName := sh[rb+1:]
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
							return targetES, 0, extIdx, true
						}
						break
					}
				}
			}
		}
		return 0, 0, 0, false
	}
	if colon := strings.IndexByte(sh, ':'); colon > 0 && colon < len(sh)-1 {
		i1, ok1 := e.findSheet(sh[:colon])
		i2, ok2 := e.findSheet(sh[colon+1:])
		if ok1 && ok2 {
			if i1 > i2 {
				i1, i2 = i2, i1
			}
			return i1, i2 - i1, 0, true
		}
		return 0, 0, 0, false
	}
	idx, ok := e.findSheet(sh)
	if !ok {
		return 0, 0, 0, false
	}
	return idx, 0, 0, true
}

// resolveExprRefAt 结合当前单元格坐标与引用模式(A1或R1C1)解析xlsxExprRef节点对应的单元格区域
// 入参: curSheet 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, node 引用AST节点
// 返回: xlsxCellRange 解析后的单元格区域, bool 是否解析成功
func (e *xlsxFormulaEval) resolveExprRefAt(curSheet, curRow, curCol int, node *xlsxExpr) (xlsxCellRange, bool) {
	if e.r1c1Mode && node != nil {
		tSheet, tSpan, tExt, ok := e.resolveSheetTarget(curSheet, node.sheetRef)
		if !ok {
			return xlsxCellRange{}, false
		}
		if rng, rok := e.resolveR1C1RefString(tSheet, curRow, curCol, node.refText); rok {
			rng.sheet = tSheet
			rng.sheetSpan = tSpan
			rng.extLinkIdx = tExt
			return rng, true
		}
		return xlsxCellRange{}, false
	}
	return e.resolveExprRef(curSheet, node)
}

// resolveExprRef 结合当前共享公式偏移增量快速解析xlsxExprRef节点对应的单元格区域
// 入参: curSheet 当前工作表0基索引, node 引用AST节点
// 返回: xlsxCellRange 解析后的单元格区域, bool 是否解析成功
func (e *xlsxFormulaEval) resolveExprRef(curSheet int, node *xlsxExpr) (xlsxCellRange, bool) {
	if node.parsed.kind == 0 {
		if e.refRowDelta != 0 || e.refColDelta != 0 {
			shifted := xlsxShiftFormula(node.refText, e.refRowDelta, e.refColDelta)
			if shifted == xlsxErrRef {
				return xlsxCellRange{}, false
			}
			return e.resolveRefNode(curSheet, node.sheetRef, shifted)
		}
		return e.resolveRefNode(curSheet, node.sheetRef, node.refText)
	}
	if node.sheetRef == "" {
		return e.applyParsedRef(curSheet, node.parsed, e.refRowDelta, e.refColDelta)
	}
	sh := strings.TrimSpace(xlsxUnquoteSheetName(node.sheetRef))
	if sh == "" {
		return e.applyParsedRef(curSheet, node.parsed, e.refRowDelta, e.refColDelta)
	}
	if strings.HasPrefix(sh, "[") {
		rb := strings.IndexByte(sh, ']')
		if rb > 1 {
			extIdx, err := strconv.Atoi(sh[1:rb])
			extSheetName := sh[rb+1:]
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
							rng, ok := e.applyParsedRef(targetES, node.parsed, e.refRowDelta, e.refColDelta)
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
			rng, ok := e.applyParsedRef(i1, node.parsed, e.refRowDelta, e.refColDelta)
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
	return e.applyParsedRef(idx, node.parsed, e.refRowDelta, e.refColDelta)
}

// invalidateVecIndices 按被修改单元格(sheet,row,col)精确过滤并仅失效覆盖该坐标的一维向量索引快照
// 入参: sheetIdx 工作表0基索引, row 被修改0基行号, col 被修改0基列号
func (e *xlsxFormulaEval) invalidateVecIndices(sheetIdx, row, col int) {
	for k := range e.vecIndices {
		if k.extLinkIdx != 0 || k.sheet != sheetIdx {
			continue
		}
		if k.vertical {
			if k.fixed == col && row >= k.start && row <= k.end {
				delete(e.vecIndices, k)
			}
		} else if k.fixed == row && col >= k.start && col <= k.end {
			delete(e.vecIndices, k)
		}
	}
}

// invalidateSheetVecIndices 失效指定工作表上的全部一维向量索引快照，防止批量溢出或数组改写命中脏索引
// 入参: sheetIdx 工作表0基索引
func (e *xlsxFormulaEval) invalidateSheetVecIndices(sheetIdx int) {
	for k := range e.vecIndices {
		if k.extLinkIdx == 0 && k.sheet == sheetIdx {
			delete(e.vecIndices, k)
		}
	}
}

// getVecIndex 在单次求值会话内惰性构建并缓存一维单列或单行向量索引（含并发共享安全与自引用污染隔离防护）
// 入参: key 向量索引定位键
// 返回: *xlsxVecIndex 一维向量索引实例
func (e *xlsxFormulaEval) getVecIndex(key xlsxVecKey) *xlsxVecIndex {
	if e.sharedVecMu != nil {
		e.sharedVecMu.RLock()
		cached, ok := e.sharedVec[key]
		e.sharedVecMu.RUnlock()
		if ok {
			return cached
		}
	} else if cached, ok := e.vecIndices[key]; ok {
		return cached
	}
	n := key.end - key.start + 1
	if n < 0 {
		n = 0
	}
	idx := &xlsxVecIndex{
		vals:       make([]xlsxFormulaValue, n),
		firstEmpty: -1,
		lastEmpty:  -1,
		firstFalse: -1,
		lastFalse:  -1,
		firstTrue:  -1,
		lastTrue:   -1,
	}
	tainted := false
	if key.extLinkIdx == 0 && key.sheet >= 0 && key.sheet < len(e.sheets) && e.sheets[key.sheet] != nil {
		sh := e.sheets[key.sheet]
		if key.vertical {
			col := key.fixed
			for i := 0; i < n; i++ {
				r := key.start + i
				var v xlsxFormulaValue
				if rowMap := sh.Rows[r]; rowMap != nil {
					if cell, exists := rowMap[col]; exists {
						hasShared := strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0
						if cell.Formula == "" && !hasShared {
							v = e.cellToValue(cell)
						} else {
							coord := xlsxCellCoord{sheet: key.sheet, row: r, col: col}
							if e.visiting[coord] {
								tainted = true
								v = xlsxFormulaErrVal(xlsxErrRef)
							} else {
								v = e.evalCell(key.sheet, r, col)
							}
						}
					}
				}
				idx.appendVal(i, v)
			}
		} else {
			row := key.fixed
			rowMap := sh.Rows[row]
			for i := 0; i < n; i++ {
				c := key.start + i
				var v xlsxFormulaValue
				if rowMap != nil {
					if cell, exists := rowMap[c]; exists {
						hasShared := strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0
						if cell.Formula == "" && !hasShared {
							v = e.cellToValue(cell)
						} else {
							coord := xlsxCellCoord{sheet: key.sheet, row: row, col: c}
							if e.visiting[coord] {
								tainted = true
								v = xlsxFormulaErrVal(xlsxErrRef)
							} else {
								v = e.evalCell(key.sheet, row, c)
							}
						}
					}
				}
				idx.appendVal(i, v)
			}
		}
	} else {
		rng := xlsxCellRange{sheet: key.sheet, extLinkIdx: key.extLinkIdx}
		for i := 0; i < n; i++ {
			var v xlsxFormulaValue
			if key.vertical {
				v = e.evalRangeCell(rng, 0, key.start+i, key.fixed)
			} else {
				v = e.evalRangeCell(rng, 0, key.fixed, key.start+i)
			}
			idx.appendVal(i, v)
		}
	}
	if !tainted {
		if e.sharedVecMu != nil {
			e.sharedVecMu.Lock()
			if old, ok := e.sharedVec[key]; ok {
				e.sharedVecMu.Unlock()
				return old
			}
			e.sharedVec[key] = idx
			e.sharedVecMu.Unlock()
		} else {
			e.vecIndices[key] = idx
		}
	}
	return idx
}

// evalCellRaw 求值单个单元格并保留可能的动态数组原始结果（静态常量与空单元格直出免写缓存，支持共享公式模板AST偏移复用）
// 入参: sheetIdx 工作表0基索引, row 零基行号, col 零基列号
// 返回: xlsxFormulaValue 保留动态数组结构的原始求值结果
func (e *xlsxFormulaEval) evalCellRaw(sheetIdx, row, col int) xlsxFormulaValue {
	if sheetIdx < 0 || sheetIdx >= len(e.sheets) || e.sheets[sheetIdx] == nil {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	sh := e.sheets[sheetIdx]
	rowMap := sh.Rows[row]
	if rowMap == nil {
		return xlsxFormulaValue{kind: xlsxValEmpty}
	}
	cell, exists := rowMap[col]
	if !exists {
		return xlsxFormulaValue{kind: xlsxValEmpty}
	}
	hasShared := strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0
	if cell.Formula == "" && !hasShared {
		return e.cellToValue(cell)
	}
	key := xlsxCellCoord{sheet: sheetIdx, row: row, col: col}
	if len(e.rawCache) > 0 {
		if cached, ok := e.rawCache[key]; ok {
			return cached
		}
	}
	if len(e.parentRawCache) > 0 {
		if cached, ok := e.parentRawCache[key]; ok {
			return cached
		}
	}
	if cached, ok := e.cache[key]; ok {
		return cached
	}
	if len(e.parentCache) > 0 {
		if cached, ok := e.parentCache[key]; ok {
			return cached
		}
	}
	if e.preferCached && (cell.hasCachedValue || cell.Raw != "" || cell.Text != "") {
		val := e.cellToValue(cell)
		e.cache[key] = val
		return val
	}
	if e.visiting[key] {
		if e.iterMode {
			if prev, ok := e.iterPrev[key]; ok {
				return prev
			}
			return xlsxFormulaNumVal(0)
		}
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	if e.depth >= xlsxMaxEvalDepth {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	var ast *xlsxExpr
	newDR, newDC := 0, 0
	if hasShared {
		if sAST, dr, dc, ok := e.resolveSharedTemplate(sheetIdx, row, col, cell); ok {
			ast = sAST
			newDR = dr
			newDC = dc
		}
	}
	if ast == nil {
		if cell.Formula == "" {
			return e.cellToValue(cell)
		}
		ast = e.parseCached(cell.Formula)
	}
	e.visiting[key] = true
	e.depth++
	prevDR, prevDC := e.refRowDelta, e.refColDelta
	e.refRowDelta, e.refColDelta = newDR, newDC
	rawVal := e.evalExpr(ast, sheetIdx, row, col)
	isLegacyScalar := !cell.DynamicArray && !strings.EqualFold(cell.FormulaType, "array") && !xlsxExprIsDynamicArray(ast)
	if rawVal.kind == xlsxValRef && (rawVal.ref.endRow > rawVal.ref.startRow || rawVal.ref.endCol > rawVal.ref.startCol || rawVal.ref.sheetSpan > 0) {
		if isLegacyScalar {
			rawVal = e.applyImplicitIntersection(rawVal, row, col)
		} else if mat, ec := e.expandToMatrix(rawVal); ec == "" && len(mat) > 0 {
			rawVal = xlsxMatrixToArrayValue(mat)
		}
	} else if isLegacyScalar && rawVal.kind == xlsxValArray && (rawVal.rows > 1 || rawVal.cols > 1) {
		prevImp, prevMiss := e.implicitMode, e.implicitMissed
		e.implicitMode = true
		e.implicitMissed = false
		impVal := e.evalExpr(ast, sheetIdx, row, col)
		missed := e.implicitMissed
		e.implicitMode, e.implicitMissed = prevImp, prevMiss
		if !missed {
			if impVal.kind == xlsxValRef && (impVal.ref.endRow > impVal.ref.startRow || impVal.ref.endCol > impVal.ref.startCol || impVal.ref.sheetSpan > 0) {
				rawVal = e.applyImplicitIntersection(impVal, row, col)
			} else if impVal.kind != xlsxValArray || (impVal.rows <= 1 && impVal.cols <= 1) {
				rawVal = impVal
			}
		}
	}
	sc := rawVal
	if rawVal.kind == xlsxValRef {
		sc = e.derefScalar(rawVal)
		rawVal = sc
	} else if rawVal.kind == xlsxValArray {
		sc = e.derefScalar(rawVal)
	}
	e.refRowDelta, e.refColDelta = prevDR, prevDC
	e.depth--
	delete(e.visiting, key)
	if e.abortErr != nil {
		return rawVal
	}
	if rawVal.kind >= xlsxValRef {
		e.rawCache[key] = rawVal
		e.cache[key] = sc
	} else {
		e.cache[key] = sc
	}
	return rawVal
}

// evalCell 读取或递归求值单个单元格（静态常量与空单元格零缓存直出，公式单元格带循环检测与记忆化）
// 入参: sheetIdx 工作表0基索引, row 零基行号, col 零基列号
// 返回: xlsxFormulaValue 单元格标量求值结果
func (e *xlsxFormulaEval) evalCell(sheetIdx, row, col int) xlsxFormulaValue {
	if e.abortErr != nil {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	if sheetIdx < 0 || sheetIdx >= len(e.sheets) || e.sheets[sheetIdx] == nil {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	sh := e.sheets[sheetIdx]
	rowMap := sh.Rows[row]
	if rowMap == nil {
		return xlsxFormulaValue{kind: xlsxValEmpty}
	}
	cell, exists := rowMap[col]
	if !exists {
		return xlsxFormulaValue{kind: xlsxValEmpty}
	}
	if cell.Formula == "" && !(strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0) {
		return e.cellToValue(cell)
	}
	key := xlsxCellCoord{sheet: sheetIdx, row: row, col: col}
	if cached, ok := e.cache[key]; ok {
		return cached
	}
	if len(e.parentCache) > 0 {
		if cached, ok := e.parentCache[key]; ok {
			return cached
		}
	}
	raw := e.evalCellRaw(sheetIdx, row, col)
	if e.abortErr != nil {
		return raw
	}
	if cached, ok := e.cache[key]; ok {
		return cached
	}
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

// evalCtx 返回当前求值器的有效Context
// 返回: context.Context 非空Context实例
func (e *xlsxFormulaEval) evalCtx() context.Context {
	if e != nil && e.ctx != nil {
		return e.ctx
	}
	return context.Background()
}

// checkAbort 检测回调返回的取消/超时错误或Context取消状态，命中时记录粘滞中止错误并指示短路退出
// 入参: err 回调返回的错误
// 返回: bool 是否应中止求值并透传取消或超时错误
func (e *xlsxFormulaEval) checkAbort(err error) bool {
	if e == nil {
		return false
	}
	if e.abortErr != nil {
		return true
	}
	if err != nil && (errors.Is(err, context.Canceled) || errors.Is(err, context.DeadlineExceeded)) {
		e.abortErr = err
		return true
	}
	if e.ctx != nil {
		if cerr := e.ctx.Err(); cerr != nil {
			e.abortErr = cerr
			return true
		}
	}
	return false
}

// derefReduceValue 仅对单单元格引用按需解引用，完整保留动态数组及多单元格区域展开后的数组形态（供REDUCE累加器使用）
// 入参: v 原始公式值
// 返回: xlsxFormulaValue 保留数组形态的公式值
func (e *xlsxFormulaEval) derefReduceValue(v xlsxFormulaValue) xlsxFormulaValue {
	if v.kind == xlsxValRef {
		if v.ref.startRow == v.ref.endRow && v.ref.startCol == v.ref.endCol && v.ref.sheetSpan == 0 {
			return e.evalRangeCell(v.ref, 0, v.ref.startRow, v.ref.startCol)
		}
		mat, ec := e.expandToMatrix(v)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if len(mat) == 0 || len(mat[0]) == 0 {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		return xlsxMatrixToArrayValue(mat)
	}
	return v
}

// formulaValueToAny 将运行时公式值转换为面向FormulaResolver回调的纯只读Go值
// 入参: v 运行时公式值
// 返回: any 标量或二维切片Go值
func (e *xlsxFormulaEval) formulaValueToAny(v xlsxFormulaValue) any {
	if v.kind == xlsxValRef || v.kind == xlsxValArray {
		if e.isMultiElementValue(v) {
			mat, ec := e.expandToMatrix(v)
			if ec != "" {
				return ec
			}
			rows := make([][]any, len(mat))
			for r := range mat {
				row := make([]any, len(mat[r]))
				for c := range mat[r] {
					row[c] = e.formulaValueToAny(mat[r][c])
				}
				rows[r] = row
			}
			return rows
		}
		v = e.derefScalar(v)
	}
	switch v.kind {
	case xlsxValNum:
		return v.num
	case xlsxValStr:
		return v.str
	case xlsxValBool:
		return v.bval
	case xlsxValErr:
		return v.str
	default:
		return nil
	}
}

// resolveLambdaArg 解析高阶函数的Lambda参数，优先匹配词法变量与定义名，否则对合法内置函数标识符合成Eta-reduced闭包
// 入参: arg Lambda参数AST节点, arity 期望参数元数, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 解析或合成的LAMBDA闭包或错误值
func (e *xlsxFormulaEval) resolveLambdaArg(arg *xlsxExpr, arity int, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if arg == nil {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	if arg.kind == xlsxExprName {
		if envVal, ok := e.lookupEnv(arg.name); ok {
			return envVal
		}
		if e.lookupDefinedName(arg.name, sheetIdx) != nil {
			return e.evalDefinedName(arg.name, sheetIdx, curRow, curCol)
		}
		fn := xlsxNormalizeFuncName(arg.name)
		if xlsxEtaBuiltinFuncs[fn] || (e.resolver != nil && fn != "") {
			return xlsxMakeEtaLambda(fn, arity)
		}
		return xlsxFormulaErrVal(xlsxErrName)
	}
	return e.evalExpr(arg, sheetIdx, curRow, curCol)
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

// expandToMatrix 将引用、3D跨表引用、外部链接引用、数组或标量展开为二维值矩阵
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
		if v.ref.sheetSpan > 0 {
			maxCols := 0
			type sheetBounds struct {
				si int
				r0 int
				c0 int
				r1 int
				c1 int
			}
			bounds := make([]sheetBounds, 0, v.ref.sheetSpan+1)
			totalRows := 0
			for sOff := 0; sOff <= v.ref.sheetSpan; sOff++ {
				si := v.ref.sheet + sOff
				if si < 0 || si >= len(e.sheets) || e.sheets[si] == nil {
					return nil, xlsxErrRef
				}
				r0, c0, r1, c1 := e.clampRange(e.sheets[si], v.ref)
				if r1 < r0 || c1 < c0 {
					continue
				}
				cols := c1 - c0 + 1
				if cols > maxCols {
					maxCols = cols
				}
				totalRows += r1 - r0 + 1
				bounds = append(bounds, sheetBounds{si: si, r0: r0, c0: c0, r1: r1, c1: c1})
			}
			if totalRows == 0 || maxCols == 0 {
				return nil, ""
			}
			mat := make([][]xlsxFormulaValue, 0, totalRows)
			for _, b := range bounds {
				for r := b.r0; r <= b.r1; r++ {
					rowVals := make([]xlsxFormulaValue, maxCols)
					for c := b.c0; c <= b.c1; c++ {
						rowVals[c-b.c0] = e.evalCell(b.si, r, c)
					}
					mat = append(mat, rowVals)
				}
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
	if v.kind == xlsxValRef && (v.ref.endRow > v.ref.startRow || v.ref.endCol > v.ref.startCol || v.ref.sheetSpan > 0) {
		return true
	}
	return false
}

// applyImplicitIntersectionWithHit 对公式值执行Excel经典隐式交集并回报是否命中有效交点
// 入参: v 待交集的公式值, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 交集后的单格引用/标量或#VALUE!, bool 是否成功命中交点
func (e *xlsxFormulaEval) applyImplicitIntersectionWithHit(v xlsxFormulaValue, curRow, curCol int) (xlsxFormulaValue, bool) {
	if v.kind == xlsxValErr {
		return v, true
	}
	if v.kind == xlsxValRef {
		rng := v.ref
		if rng.sheetSpan > 0 {
			return xlsxFormulaErrVal(xlsxErrValue), false
		}
		r0, r1 := rng.startRow, rng.endRow
		if r0 > r1 {
			r0, r1 = r1, r0
		}
		c0, c1 := rng.startCol, rng.endCol
		if c0 > c1 {
			c0, c1 = c1, c0
		}
		if r0 == r1 && c0 == c1 {
			return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, startRow: r0, startCol: c0, endRow: r0, endCol: c0}}, true
		}
		if c0 == c1 {
			if curRow >= r0 && curRow <= r1 {
				return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, startRow: curRow, startCol: c0, endRow: curRow, endCol: c0}}, true
			}
			return xlsxFormulaErrVal(xlsxErrValue), false
		}
		if r0 == r1 {
			if curCol >= c0 && curCol <= c1 {
				return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, startRow: r0, startCol: curCol, endRow: r0, endCol: curCol}}, true
			}
			return xlsxFormulaErrVal(xlsxErrValue), false
		}
		if curRow >= r0 && curRow <= r1 && curCol >= c0 && curCol <= c1 {
			return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, startRow: curRow, startCol: curCol, endRow: curRow, endCol: curCol}}, true
		}
		return xlsxFormulaErrVal(xlsxErrValue), false
	}
	if v.kind == xlsxValRefList {
		return xlsxFormulaErrVal(xlsxErrValue), false
	}
	if v.kind == xlsxValArray {
		if len(v.items) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue), false
		}
		return e.derefScalar(v.items[0]), true
	}
	return v, true
}

// applyImplicitIntersection 对公式值执行Excel经典隐式交集（供@、_xlfn.SINGLE与传统公式复用）
// 入参: v 待交集的公式值, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 交集后的单格引用/标量或#VALUE!
func (e *xlsxFormulaEval) applyImplicitIntersection(v xlsxFormulaValue, curRow, curCol int) xlsxFormulaValue {
	res, _ := e.applyImplicitIntersectionWithHit(v, curRow, curCol)
	return res
}

// trimCellRange 按Excel365 Trim Reference运算符(.:去首空、:.去尾空、.:.首尾去空)裁剪区域外缘全空行列
// 入参: rng 原始单元格区域, op Trim运算符文本(.:、:.或.:.)
// 返回: xlsxFormulaValue 裁剪后的单元格区域引用或空值
func (e *xlsxFormulaEval) trimCellRange(rng xlsxCellRange, op string) xlsxFormulaValue {
	trimLead := op == ".:" || op == ".:."
	trimTrail := op == ":." || op == ".:."
	isCellBlank := func(cv xlsxFormulaValue) bool {
		return cv.kind == xlsxValEmpty || (cv.kind == xlsxValStr && cv.str == "")
	}
	r0, c0, r1, c1 := rng.startRow, rng.startCol, rng.endRow, rng.endCol
	if r0 > r1 {
		r0, r1 = r1, r0
	}
	if c0 > c1 {
		c0, c1 = c1, c0
	}
	if rng.extLinkIdx == 0 {
		maxR, maxC := -1, -1
		for sOff := 0; sOff <= rng.sheetSpan; sOff++ {
			si := rng.sheet + sOff
			if si < 0 || si >= len(e.sheets) || e.sheets[si] == nil {
				return xlsxFormulaErrVal(xlsxErrRef)
			}
			sh := e.sheets[si]
			_, _, cr1, cc1 := e.clampRange(sh, rng)
			if cr1 > maxR {
				maxR = cr1
			}
			if cc1 > maxC {
				maxC = cc1
			}
		}
		if r1 >= xlsxMaxRowIdx-10 {
			r1 = maxR
		}
		if c1 >= xlsxMaxColIdx-10 {
			c1 = maxC
		}
		if trimTrail && maxR < r1 {
			r1 = maxR
		}
		if trimTrail && maxC < c1 {
			c1 = maxC
		}
	}
	if r1 < r0 || c1 < c0 {
		return xlsxFormulaValue{kind: xlsxValEmpty}
	}
	rowAllBlank := func(r int) bool {
		for sOff := 0; sOff <= rng.sheetSpan; sOff++ {
			if rng.extLinkIdx > 0 {
				for c := c0; c <= c1; c++ {
					if !isCellBlank(e.evalRangeCell(rng, 0, r, c)) {
						return false
					}
				}
				continue
			}
			si := rng.sheet + sOff
			sh := e.sheets[si]
			rowMap := sh.Rows[r]
			if rowMap == nil {
				continue
			}
			for c := c0; c <= c1; c++ {
				if _, ok := rowMap[c]; !ok {
					continue
				}
				if !isCellBlank(e.evalCell(si, r, c)) {
					return false
				}
			}
		}
		return true
	}
	colAllBlank := func(c int) bool {
		for sOff := 0; sOff <= rng.sheetSpan; sOff++ {
			if rng.extLinkIdx > 0 {
				for r := r0; r <= r1; r++ {
					if !isCellBlank(e.evalRangeCell(rng, 0, r, c)) {
						return false
					}
				}
				continue
			}
			si := rng.sheet + sOff
			sh := e.sheets[si]
			for r := r0; r <= r1; r++ {
				rowMap := sh.Rows[r]
				if rowMap == nil {
					continue
				}
				if _, ok := rowMap[c]; !ok {
					continue
				}
				if !isCellBlank(e.evalCell(si, r, c)) {
					return false
				}
			}
		}
		return true
	}
	if trimLead {
		for r0 <= r1 && rowAllBlank(r0) {
			r0++
		}
	}
	if trimTrail {
		for r1 >= r0 && rowAllBlank(r1) {
			r1--
		}
	}
	if r0 > r1 {
		return xlsxFormulaValue{kind: xlsxValEmpty}
	}
	if trimLead {
		for c0 <= c1 && colAllBlank(c0) {
			c0++
		}
	}
	if trimTrail {
		for c1 >= c0 && colAllBlank(c1) {
			c1--
		}
	}
	if c0 > c1 {
		return xlsxFormulaValue{kind: xlsxValEmpty}
	}
	return xlsxFormulaValue{
		kind: xlsxValRef,
		ref: xlsxCellRange{
			sheet:      rng.sheet,
			sheetSpan:  rng.sheetSpan,
			extLinkIdx: rng.extLinkIdx,
			startRow:   r0,
			startCol:   c0,
			endRow:     r1,
			endCol:     c1,
		},
	}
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
	if e.abortErr != nil {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	if node == nil {
		return xlsxFormulaValue{kind: xlsxValEmpty}
	}
	if node.kind == xlsxExprLit {
		return node.literalValue()
	}
	if node.kind == xlsxExprRef {
		rng, ok := e.resolveExprRefAt(sheetIdx, curRow, curCol, node)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		return xlsxFormulaValue{kind: xlsxValRef, ref: rng}
	}
	if e.depth >= xlsxMaxEvalDepth {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	e.depth++
	defer func() {
		e.depth--
	}()
	switch node.kind {
	case xlsxExprName:
		if envVal, ok := e.lookupEnv(node.name); ok {
			return envVal
		}
		if e.r1c1Mode && (strings.EqualFold(node.name, "R") || strings.EqualFold(node.name, "C")) {
			if e.lookupDefinedName(node.name, sheetIdx) == nil {
				if rng, ok := e.resolveR1C1RefString(sheetIdx, curRow, curCol, node.name); ok {
					return xlsxFormulaValue{kind: xlsxValRef, ref: rng}
				}
			}
		}
		return e.evalDefinedName(node.name, sheetIdx, curRow, curCol)
	case xlsxExprRange:
		finishRange := func(rng xlsxCellRange) xlsxFormulaValue {
			if node.op == ".:" || node.op == ":." || node.op == ".:." {
				return e.trimCellRange(rng, node.op)
			}
			return xlsxFormulaValue{kind: xlsxValRef, ref: rng}
		}
		extractAxis := func(expr *xlsxExpr, wantCol bool) (int, bool, int, int, int, bool, bool) {
			if expr == nil {
				return 0, false, sheetIdx, 0, 0, false, false
			}
			tSheet, tSpan, tExt := sheetIdx, 0, 0
			hasSheet := false
			raw := ""
			switch expr.kind {
			case xlsxExprName:
				raw = strings.TrimSpace(expr.name)
				if wantCol {
					if _, inEnv := e.lookupEnv(raw); inEnv || e.lookupDefinedName(raw, sheetIdx) != nil {
						return 0, false, sheetIdx, 0, 0, false, false
					}
				}
			case xlsxExprRef:
				raw = strings.TrimSpace(expr.refText)
				if expr.sheetRef != "" {
					ts, tsp, te, ok := e.resolveSheetTarget(sheetIdx, expr.sheetRef)
					if !ok {
						return 0, false, 0, 0, 0, true, false
					}
					tSheet, tSpan, tExt, hasSheet = ts, tsp, te, true
				}
			case xlsxExprLit:
				if !wantCol && expr.litKind == xlsxValNum && expr.litNum >= 1 && expr.litNum <= float64(xlsxMaxRowIdx+1) && math.Trunc(expr.litNum) == expr.litNum {
					return int(expr.litNum) - 1, false, sheetIdx, 0, 0, false, true
				}
				return 0, false, sheetIdx, 0, 0, false, false
			default:
				return 0, false, sheetIdx, 0, 0, false, false
			}
			if wantCol {
				cIdx, abs, endPos, ok := xlsxParseColOnlyAt(raw, 0)
				if !ok || endPos != len(raw) {
					return 0, false, sheetIdx, 0, 0, hasSheet, false
				}
				return cIdx, abs, tSheet, tSpan, tExt, hasSheet, true
			}
			rIdx, abs, endPos, ok := xlsxParseRowOnlyAt(raw, 0)
			if !ok || endPos != len(raw) {
				return 0, false, sheetIdx, 0, 0, hasSheet, false
			}
			return rIdx, abs, tSheet, tSpan, tExt, hasSheet, true
		}
		if !e.r1c1Mode {
			if c0, abs0, ls, lsp, le, lHasS, ok0 := extractAxis(node.left, true); ok0 {
				if c1, abs1, rs, rsp, re, rHasS, ok1 := extractAxis(node.right, true); ok1 {
					if lHasS && rHasS && (rs != ls || rsp != lsp || re != le) {
						return xlsxFormulaErrVal(xlsxErrValue)
					}
					if !abs0 {
						c0 += e.refColDelta
					}
					if !abs1 {
						c1 += e.refColDelta
					}
					if c0 < 0 || c0 > xlsxMaxColIdx || c1 < 0 || c1 > xlsxMaxColIdx {
						return xlsxFormulaErrVal(xlsxErrRef)
					}
					if c0 > c1 {
						c0, c1 = c1, c0
					}
					targetSheet, targetSpan, targetExt := ls, lsp, le
					if !lHasS && rHasS {
						targetSheet, targetSpan, targetExt = rs, rsp, re
					}
					return finishRange(xlsxCellRange{sheet: targetSheet, sheetSpan: targetSpan, extLinkIdx: targetExt, startRow: 0, startCol: c0, endRow: xlsxMaxRowIdx, endCol: c1})
				}
			}
			if r0, abs0, ls, lsp, le, lHasS, ok0 := extractAxis(node.left, false); ok0 {
				if r1, abs1, rs, rsp, re, rHasS, ok1 := extractAxis(node.right, false); ok1 {
					if lHasS && rHasS && (rs != ls || rsp != lsp || re != le) {
						return xlsxFormulaErrVal(xlsxErrValue)
					}
					if !abs0 {
						r0 += e.refRowDelta
					}
					if !abs1 {
						r1 += e.refRowDelta
					}
					if r0 < 0 || r0 > xlsxMaxRowIdx || r1 < 0 || r1 > xlsxMaxRowIdx {
						return xlsxFormulaErrVal(xlsxErrRef)
					}
					if r0 > r1 {
						r0, r1 = r1, r0
					}
					targetSheet, targetSpan, targetExt := ls, lsp, le
					if !lHasS && rHasS {
						targetSheet, targetSpan, targetExt = rs, rsp, re
					}
					return finishRange(xlsxCellRange{sheet: targetSheet, sheetSpan: targetSpan, extLinkIdx: targetExt, startRow: r0, startCol: 0, endRow: r1, endCol: xlsxMaxColIdx})
				}
			}
		}
		lv := e.evalExpr(node.left, sheetIdx, curRow, curCol)
		rv := e.evalExpr(node.right, sheetIdx, curRow, curCol)
		if lv.kind == xlsxValErr {
			return lv
		}
		if rv.kind == xlsxValErr {
			return rv
		}
		if lv.kind == xlsxValRef && rv.kind == xlsxValRef {
			leftPlain := node.left != nil && node.left.kind == xlsxExprRef && node.left.sheetRef == ""
			rightPlain := node.right != nil && node.right.kind == xlsxExprRef && node.right.sheetRef == ""
			targetSheet, targetSpan, targetExt := lv.ref.sheet, lv.ref.sheetSpan, lv.ref.extLinkIdx
			if leftPlain && !rightPlain {
				targetSheet, targetSpan, targetExt = rv.ref.sheet, rv.ref.sheetSpan, rv.ref.extLinkIdx
			} else if !rightPlain && (lv.ref.sheet != rv.ref.sheet || lv.ref.sheetSpan != rv.ref.sheetSpan || lv.ref.extLinkIdx != rv.ref.extLinkIdx) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			r0 := min(lv.ref.startRow, rv.ref.startRow)
			c0 := min(lv.ref.startCol, rv.ref.startCol)
			r1 := max(lv.ref.endRow, rv.ref.endRow)
			c1 := max(lv.ref.endCol, rv.ref.endCol)
			return finishRange(xlsxCellRange{sheet: targetSheet, sheetSpan: targetSpan, extLinkIdx: targetExt, startRow: r0, startCol: c0, endRow: r1, endCol: c1})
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
		return e.applyImplicitIntersection(v, curRow, curCol)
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
		sh := e.sheets[coord.sheet]
		anchor := sh.Cell(coord.row, coord.col)
		if e.preferCached && anchor.SpillRef != "" {
			if m, ok := xlsxParseRangeRef(anchor.SpillRef); ok {
				sr := xlsxCellRange{sheet: coord.sheet, startRow: m.StartRow, startCol: m.StartCol, endRow: m.EndRow, endCol: m.EndCol}
				e.spillRanges[coord] = sr
				return xlsxFormulaValue{kind: xlsxValRef, ref: sr}
			}
		}
		if !xlsxCellHasFormula(anchor) {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		raw := e.evalCellRaw(coord.sheet, coord.row, coord.col)
		if e.abortErr != nil {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if raw.kind == xlsxValErr {
			return raw
		}
		isLegacyCSE := strings.EqualFold(anchor.FormulaType, "array") && anchor.FormulaRef != "" && !anchor.DynamicArray
		if !isLegacyCSE && raw.kind == xlsxValArray && (raw.rows > 1 || raw.cols > 1) {
			if anchor.SpillRef != "" {
				xlsxClearCellOldSpill(e, sh, coord.sheet, coord.row, coord.col, anchor.SpillRef)
			}
			xlsxApplyDynamicSpill(e, sh, coord.sheet, coord.row, coord.col, raw, e.date1904)
			if sr, ok := e.spillRanges[coord]; ok {
				return xlsxFormulaValue{kind: xlsxValRef, ref: sr}
			}
			if cv, ok := e.cache[coord]; ok && cv.kind == xlsxValErr {
				return cv
			}
			return xlsxFormulaErrVal(xlsxErrSpill)
		}
		if anchor.SpillRef != "" {
			xlsxClearCellOldSpill(e, sh, coord.sheet, coord.row, coord.col, anchor.SpillRef)
			anchor.SpillRef = ""
			if anchor.DynamicArray {
				anchor.DynamicArray = false
				if strings.EqualFold(anchor.FormulaType, "array") {
					anchor.FormulaType = ""
					anchor.FormulaRef = ""
				}
			}
			sh.SetCell(coord.row, coord.col, anchor)
		}
		return base
	case xlsxExprUnary:
		raw := e.evalExpr(node.left, sheetIdx, curRow, curCol)
		if e.implicitMode && raw.kind == xlsxValRef && e.isMultiElementValue(raw) {
			iv, hit := e.applyImplicitIntersectionWithHit(raw, curRow, curCol)
			if !hit {
				e.implicitMissed = true
			}
			raw = iv
		}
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
		if e.implicitMode && raw.kind == xlsxValRef && e.isMultiElementValue(raw) {
			iv, hit := e.applyImplicitIntersectionWithHit(raw, curRow, curCol)
			if !hit {
				e.implicitMissed = true
			}
			raw = iv
		}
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
		if e.implicitMode {
			if rawL.kind == xlsxValRef && e.isMultiElementValue(rawL) {
				iv, hit := e.applyImplicitIntersectionWithHit(rawL, curRow, curCol)
				if !hit {
					e.implicitMissed = true
				}
				rawL = iv
			}
			if rawR.kind == xlsxValRef && e.isMultiElementValue(rawR) {
				iv, hit := e.applyImplicitIntersectionWithHit(rawR, curRow, curCol)
				if !hit {
					e.implicitMissed = true
				}
				rawR = iv
			}
		}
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
		if fnVal, ok := e.lookupDefinedLambda(node.name, sheetIdx, curRow, curCol); ok {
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

// lookupDefinedName 按当前工作表局部定义优先、无局部定义时匹配工作簿全局定义的顺序查找DefinedName
// 入参: name 命名区域或命名函数标识符, sheetIdx 当前工作表0基索引
// 返回: *DefinedName 命中的命名定义指针，未命中返回nil
func (e *xlsxFormulaEval) lookupDefinedName(name string, sheetIdx int) *DefinedName {
	if len(e.definedNames) == 0 || name == "" {
		return nil
	}
	var match *DefinedName
	for i := range e.definedNames {
		dn := &e.definedNames[i]
		if !strings.EqualFold(dn.Name, name) {
			continue
		}
		if dn.HasLocalID && dn.LocalSheetID == sheetIdx {
			return dn
		}
		if !dn.HasLocalID && match == nil {
			match = dn
		}
	}
	return match
}

// lookupDefinedLambda 在工作表与工作簿DefinedNames中查找并求值命名LAMBDA定义
// 入参: name 命名函数名称, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 求值得到的Lambda闭包值, bool 是否命中命名Lambda
func (e *xlsxFormulaEval) lookupDefinedLambda(name string, sheetIdx, curRow, curCol int) (xlsxFormulaValue, bool) {
	if len(e.definedNames) == 0 || name == "" || e.depth >= xlsxMaxEvalDepth {
		return xlsxFormulaValue{}, false
	}
	match := e.lookupDefinedName(name, sheetIdx)
	if match == nil || strings.TrimSpace(match.Formula) == "" {
		return xlsxFormulaValue{}, false
	}
	e.depth++
	prevDR, prevDC := e.refRowDelta, e.refColDelta
	e.refRowDelta, e.refColDelta = 0, 0
	ast := e.parseCached(match.Formula)
	res := e.evalExpr(ast, sheetIdx, curRow, curCol)
	e.refRowDelta, e.refColDelta = prevDR, prevDC
	e.depth--
	if res.kind == xlsxValLambda {
		return res, true
	}
	return xlsxFormulaValue{}, false
}

// evalStructuredRef 完整解析超级表结构化引用（支持空表、非法列/修饰符组合校验、无表名[@Col]、#All/#Headers/#Data/#Totals/#This Row/@、多列范围与单引号转义）
// 入参: name 结构化引用字符串, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 解析得到的单元格区域引用或错误值, bool 是否按结构化引用格式匹配处理
func (e *xlsxFormulaEval) evalStructuredRef(name string, sheetIdx, curRow, curCol int) (xlsxFormulaValue, bool) {
	br := strings.IndexByte(name, '[')
	if br < 0 || !strings.HasSuffix(name, "]") || br >= len(name)-1 {
		return xlsxFormulaValue{}, false
	}
	tblName := strings.TrimSpace(name[:br])
	inner := name[br+1 : len(name)-1]
	var targetTbl *SheetTable
	targetSheetIdx := -1
	if tblName == "" {
		if sheetIdx >= 0 && sheetIdx < len(e.sheets) && e.sheets[sheetIdx] != nil {
			sh := e.sheets[sheetIdx]
			for ti := range sh.Tables {
				t := &sh.Tables[ti]
				if curRow >= t.Ref.StartRow && curRow <= t.Ref.EndRow && curCol >= t.Ref.StartCol && curCol <= t.Ref.EndCol {
					targetTbl = t
					targetSheetIdx = sheetIdx
					break
				}
			}
		}
		if targetTbl == nil {
			return xlsxFormulaErrVal(xlsxErrRef), true
		}
	} else {
		for si, sh := range e.sheets {
			if sh == nil {
				continue
			}
			for ti := range sh.Tables {
				t := &sh.Tables[ti]
				if strings.EqualFold(t.Name, tblName) || strings.EqualFold(t.DisplayName, tblName) {
					targetTbl = t
					targetSheetIdx = si
					break
				}
			}
			if targetTbl != nil {
				break
			}
		}
		if targetTbl == nil {
			return xlsxFormulaValue{}, false
		}
	}
	if targetTbl.Ref.StartRow < 0 || targetTbl.Ref.StartCol < 0 || targetTbl.Ref.EndRow < targetTbl.Ref.StartRow || targetTbl.Ref.EndCol < targetTbl.Ref.StartCol {
		return xlsxFormulaErrVal(xlsxErrRef), true
	}
	hdrRows := max(0, targetTbl.HeaderRowCount)
	totRows := max(0, targetTbl.TotalsRowCount)
	unescapeStruct := func(s string) string {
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
	splitTop := func(s string, sep byte) ([]string, bool) {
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
	stripOuterBrackets := func(s string) (string, bool) {
		s = strings.TrimSpace(s)
		if strings.HasPrefix(s, "[") {
			if !strings.HasSuffix(s, "]") {
				return "", false
			}
			depth := 0
			matchedOuter := true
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
						return "", false
					}
					if depth == 0 && i < len(s)-1 {
						matchedOuter = false
						break
					}
				}
			}
			if depth != 0 {
				return "", false
			}
			if matchedOuter {
				return s[1 : len(s)-1], true
			}
		}
		return s, true
	}
	findColIdx := func(colName string) int {
		unwrapped, ok := stripOuterBrackets(colName)
		if !ok {
			return -1
		}
		want := unescapeStruct(strings.TrimSpace(unwrapped))
		if want == "" {
			return -1
		}
		if len(targetTbl.ColumnDefs) > 0 {
			for i, cd := range targetTbl.ColumnDefs {
				if strings.EqualFold(cd.Name, want) {
					return i
				}
			}
		}
		for i, cn := range targetTbl.Columns {
			if strings.EqualFold(cn, want) {
				return i
			}
		}
		return -1
	}
	hasAll, hasHeaders, hasData, hasTotals, hasThisRow := false, false, false, false, false
	colStartIdx, colEndIdx := -1, -1
	hasUnescapedBracket := func(s string) bool {
		for i := 0; i < len(s); i++ {
			if s[i] == '\'' && i+1 < len(s) {
				i++
				continue
			}
			if s[i] == '[' || s[i] == ']' {
				return true
			}
		}
		return false
	}
	rawInner := strings.TrimSpace(inner)
	if rawInner != "" {
		if strings.HasPrefix(rawInner, "@") {
			hasThisRow = true
			rawInner = strings.TrimSpace(rawInner[1:])
		}
		matchedWholeSingle := false
		if rawInner != "" && !hasUnescapedBracket(rawInner) {
			if idx := findColIdx(rawInner); idx >= 0 {
				colStartIdx, colEndIdx = idx, idx
				matchedWholeSingle = true
			}
		}
		if rawInner != "" && !matchedWholeSingle {
			items, okSplit := splitTop(rawInner, ',')
			if !okSplit {
				return xlsxFormulaErrVal(xlsxErrValue), true
			}
			for _, it := range items {
				it = strings.TrimSpace(it)
				if it == "" {
					return xlsxFormulaErrVal(xlsxErrValue), true
				}
				if strings.HasPrefix(it, "@") {
					if hasThisRow {
						return xlsxFormulaErrVal(xlsxErrValue), true
					}
					hasThisRow = true
					it = strings.TrimSpace(it[1:])
					if it == "" {
						continue
					}
				}
				colonParts, okColon := splitTop(it, ':')
				if !okColon || len(colonParts) > 2 {
					return xlsxFormulaErrVal(xlsxErrValue), true
				}
				if len(colonParts) == 2 {
					if colStartIdx >= 0 {
						return xlsxFormulaErrVal(xlsxErrValue), true
					}
					c1 := findColIdx(colonParts[0])
					c2 := findColIdx(colonParts[1])
					if c1 < 0 || c2 < 0 {
						return xlsxFormulaErrVal(xlsxErrRef), true
					}
					if c1 > c2 {
						c1, c2 = c2, c1
					}
					colStartIdx, colEndIdx = c1, c2
					continue
				}
				rawTok, okTok := stripOuterBrackets(it)
				if !okTok {
					return xlsxFormulaErrVal(xlsxErrValue), true
				}
				rawTok = strings.TrimSpace(rawTok)
				if rawTok == "" {
					return xlsxFormulaErrVal(xlsxErrValue), true
				}
				isEscapedHash := strings.HasPrefix(rawTok, "'#")
				if !isEscapedHash && strings.HasPrefix(rawTok, "#") {
					switch strings.ToLower(rawTok) {
					case "#all":
						if hasAll {
							return xlsxFormulaErrVal(xlsxErrValue), true
						}
						hasAll = true
						continue
					case "#headers":
						if hasHeaders {
							return xlsxFormulaErrVal(xlsxErrValue), true
						}
						hasHeaders = true
						continue
					case "#data":
						if hasData {
							return xlsxFormulaErrVal(xlsxErrValue), true
						}
						hasData = true
						continue
					case "#totals":
						if hasTotals {
							return xlsxFormulaErrVal(xlsxErrValue), true
						}
						hasTotals = true
						continue
					case "#this row":
						if hasThisRow {
							return xlsxFormulaErrVal(xlsxErrValue), true
						}
						hasThisRow = true
						continue
					default:
						return xlsxFormulaErrVal(xlsxErrRef), true
					}
				}
				if colStartIdx >= 0 {
					return xlsxFormulaErrVal(xlsxErrValue), true
				}
				ci := findColIdx(rawTok)
				if ci < 0 {
					return xlsxFormulaErrVal(xlsxErrRef), true
				}
				colStartIdx, colEndIdx = ci, ci
			}
		}
	}
	if hasAll && (hasHeaders || hasData || hasTotals || hasThisRow) {
		return xlsxFormulaErrVal(xlsxErrValue), true
	}
	if hasThisRow && (hasHeaders || hasData || hasTotals) {
		return xlsxFormulaErrVal(xlsxErrValue), true
	}
	if hasHeaders && hasTotals && !hasData {
		return xlsxFormulaErrVal(xlsxErrValue), true
	}
	dataStart := targetTbl.Ref.StartRow + hdrRows
	dataEnd := targetTbl.Ref.EndRow - totRows
	r0, r1 := dataStart, dataEnd
	if hasThisRow {
		if dataEnd < dataStart || curRow < dataStart || curRow > dataEnd {
			return xlsxFormulaErrVal(xlsxErrValue), true
		}
		r0, r1 = curRow, curRow
	} else if hasAll {
		r0, r1 = targetTbl.Ref.StartRow, targetTbl.Ref.EndRow
	} else if hasHeaders || hasData || hasTotals {
		if hasHeaders && hdrRows <= 0 {
			return xlsxFormulaErrVal(xlsxErrRef), true
		}
		if hasTotals && totRows <= 0 {
			return xlsxFormulaErrVal(xlsxErrRef), true
		}
		minR := targetTbl.Ref.EndRow + 1
		maxR := targetTbl.Ref.StartRow - 1
		if hasHeaders {
			hr0 := targetTbl.Ref.StartRow
			hr1 := min(targetTbl.Ref.EndRow, targetTbl.Ref.StartRow+hdrRows-1)
			if hr1 >= hr0 {
				if hr0 < minR {
					minR = hr0
				}
				if hr1 > maxR {
					maxR = hr1
				}
			}
		}
		if hasData {
			if dataEnd >= dataStart {
				if dataStart < minR {
					minR = dataStart
				}
				if dataEnd > maxR {
					maxR = dataEnd
				}
			}
		}
		if hasTotals {
			tr0 := max(targetTbl.Ref.StartRow, targetTbl.Ref.EndRow-totRows+1)
			tr1 := targetTbl.Ref.EndRow
			if tr1 >= tr0 {
				if tr0 < minR {
					minR = tr0
				}
				if tr1 > maxR {
					maxR = tr1
				}
			}
		}
		if maxR < minR {
			return xlsxFormulaErrVal(xlsxErrRef), true
		}
		r0, r1 = minR, maxR
	} else if r1 < r0 {
		return xlsxFormulaErrVal(xlsxErrRef), true
	}
	c0, c1 := targetTbl.Ref.StartCol, targetTbl.Ref.EndCol
	if colStartIdx >= 0 && colEndIdx >= colStartIdx {
		c0 = targetTbl.Ref.StartCol + colStartIdx
		c1 = targetTbl.Ref.StartCol + colEndIdx
		if c0 < targetTbl.Ref.StartCol || c1 > targetTbl.Ref.EndCol {
			return xlsxFormulaErrVal(xlsxErrRef), true
		}
	}
	return xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: targetSheetIdx, startRow: r0, startCol: c0, endRow: r1, endCol: c1}}, true
}

// evalDefinedName 查找并求值工作簿或工作表级命名常量、命名区域或超级表结构化列引用
// 入参: name 命名标识符或结构化引用, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 命名定义求值结果
func (e *xlsxFormulaEval) evalDefinedName(name string, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if res, ok := e.evalStructuredRef(name, sheetIdx, curRow, curCol); ok {
		return res
	}
	match := e.lookupDefinedName(name, sheetIdx)
	if match == nil || strings.TrimSpace(match.Formula) == "" {
		return xlsxFormulaErrVal(xlsxErrName)
	}
	e.depth++
	prevDR, prevDC := e.refRowDelta, e.refColDelta
	e.refRowDelta, e.refColDelta = 0, 0
	ast := e.parseCached(match.Formula)
	res := e.evalExpr(ast, sheetIdx, curRow, curCol)
	e.refRowDelta, e.refColDelta = prevDR, prevDC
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
		cmp, ec := xlsxCompareBinary(lv, rv)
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

// visitNumbersOpt 流式遍历参数列表中的所有参与聚合数值，跳过稀疏空行空列且不物化中间切片
// 入参: args 函数参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, skipHidden 是否跳过隐藏行, skipErrors 是否忽略错误值, visit 每个数值的流式处理回调
// 返回: string 未忽略的Excel错误码
func (e *xlsxFormulaEval) visitNumbersOpt(args []*xlsxExpr, sheetIdx, curRow, curCol int, skipHidden, skipErrors bool, visit func(float64)) string {
	visitRef := func(rng xlsxCellRange) string {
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
						visit(cv.num)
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
				rowMap := sh.Rows[r]
				if rowMap == nil {
					continue
				}
				for c := c0; c <= c1; c++ {
					cell, exists := rowMap[c]
					if !exists {
						continue
					}
					var cv xlsxFormulaValue
					if cell.Formula == "" && !(strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0) {
						cv = e.cellToValue(cell)
					} else {
						cv = e.evalCell(si, r, c)
					}
					if cv.kind == xlsxValErr {
						if skipErrors {
							continue
						}
						return cv.str
					}
					if cv.kind == xlsxValNum {
						visit(cv.num)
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
			return v.str
		case xlsxValRef:
			if ec := visitRef(v.ref); ec != "" {
				return ec
			}
		case xlsxValRefList:
			for _, rng := range v.refs {
				if ec := visitRef(rng); ec != "" {
					return ec
				}
			}
		case xlsxValArray:
			for _, it := range v.items {
				if it.kind == xlsxValErr {
					if skipErrors {
						continue
					}
					return it.str
				}
				if it.kind == xlsxValNum {
					visit(it.num)
				}
			}
		case xlsxValEmpty:
		default:
			n, ec := xlsxValToNumber(v)
			if ec != "" {
				if skipErrors {
					continue
				}
				return ec
			}
			visit(n)
		}
	}
	return ""
}

// collectNumbersOpt 展开参数列表收集参与聚合计算的数值，支持3D跨表、逗号并集、外部链接、过滤隐藏行与忽略错误值
// 入参: args 函数参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, skipHidden 是否跳过隐藏行, skipErrors 是否忽略错误值
// 返回: []float64 收集到的数值切片, string 未忽略的Excel错误码
func (e *xlsxFormulaEval) collectNumbersOpt(args []*xlsxExpr, sheetIdx, curRow, curCol int, skipHidden, skipErrors bool) ([]float64, string) {
	var nums []float64
	ec := e.visitNumbersOpt(args, sheetIdx, curRow, curCol, skipHidden, skipErrors, func(v float64) {
		nums = append(nums, v)
	})
	if ec != "" {
		return nil, ec
	}
	return nums, ""
}

// collectNumbers 展开参数列表收集参与聚合计算的数值并支持过滤隐藏行或严格区域模式
// 入参: args 函数参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, skipHidden 是否跳过隐藏行
// 返回: []float64 收集到的数值切片, string 遇到的Excel错误码
func (e *xlsxFormulaEval) collectNumbers(args []*xlsxExpr, sheetIdx, curRow, curCol int, skipHidden bool) ([]float64, string) {
	return e.collectNumbersOpt(args, sheetIdx, curRow, curCol, skipHidden, false)
}

// collectPairedNumbers 按矩阵同位置同步遍历两个数组参数，仅收集同位均为数值的配对样本并传播任意元素错误
// 入参: arg1 第一数组AST节点, arg2 第二数组AST节点, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: []float64 第一组配对数值, []float64 第二组配对数值, string 形状不匹配或数组内错误码
func (e *xlsxFormulaEval) collectPairedNumbers(arg1, arg2 *xlsxExpr, sheetIdx, curRow, curCol int) ([]float64, []float64, string) {
	m1, ec1 := e.expandToMatrix(e.evalExpr(arg1, sheetIdx, curRow, curCol))
	if ec1 != "" {
		return nil, nil, ec1
	}
	m2, ec2 := e.expandToMatrix(e.evalExpr(arg2, sheetIdx, curRow, curCol))
	if ec2 != "" {
		return nil, nil, ec2
	}
	var flat1, flat2 []xlsxFormulaValue
	for _, r := range m1 {
		flat1 = append(flat1, r...)
	}
	for _, r := range m2 {
		flat2 = append(flat2, r...)
	}
	if len(flat1) != len(flat2) {
		return nil, nil, xlsxErrNA
	}
	xs := make([]float64, 0, len(flat1))
	ys := make([]float64, 0, len(flat2))
	for i := range flat1 {
		if flat1[i].kind == xlsxValErr {
			return nil, nil, flat1[i].str
		}
		if flat2[i].kind == xlsxValErr {
			return nil, nil, flat2[i].str
		}
		if flat1[i].kind == xlsxValNum && flat2[i].kind == xlsxValNum {
			xs = append(xs, flat1[i].num)
			ys = append(ys, flat2[i].num)
		}
	}
	return xs, ys, ""
}

// cellHasNestedSubtotal 检测单元格（含共享公式从格）是否调用了SUBTOTAL或AGGREGATE嵌套汇总函数
// 入参: sheetIdx 工作表0基索引, cell 目标单元格, checkAggregate 是否同时检测AGGREGATE调用
// 返回: bool 是否为嵌套汇总公式单元格
func (e *xlsxFormulaEval) cellHasNestedSubtotal(sheetIdx int, cell Cell, checkAggregate bool) bool {
	if cell.Formula != "" {
		return xlsxFormulaHasNestedSubtotal(cell.Formula, checkAggregate)
	}
	if strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0 {
		e.ensureSharedTemplates(sheetIdx)
		if tmpl := e.sharedTemplates[xlsxSharedKey{sheet: sheetIdx, si: cell.FormulaSharedIdx}]; tmpl != nil && tmpl.masterFormula != "" {
			return xlsxFormulaHasNestedSubtotal(tmpl.masterFormula, checkAggregate)
		}
	}
	return false
}

// visitNumbersFiltered 流式遍历参数列表中的参与聚合数值，支持按SUBTOTAL/AGGREGATE规则过滤嵌套汇总、筛选隐藏行、手动隐藏行与错误值
// 入参: args 函数参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, skipFilterHidden 是否忽略筛选隐藏行, skipManualHidden 是否忽略手动隐藏行, skipErrors 是否忽略错误值, skipNestedSub 是否忽略嵌套SUBTOTAL, skipNestedAgg 是否忽略嵌套AGGREGATE, visit 数值回调
// 返回: string 未忽略的Excel错误码
func (e *xlsxFormulaEval) visitNumbersFiltered(args []*xlsxExpr, sheetIdx, curRow, curCol int, skipFilterHidden, skipManualHidden, skipErrors, skipNestedSub, skipNestedAgg bool, visit func(float64)) string {
	visitRef := func(rng xlsxCellRange) string {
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
						visit(cv.num)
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
				if sh.HiddenRows[r] {
					isFilt := xlsxSheetRowIsFilterHidden(sh, r)
					if (isFilt && skipFilterHidden) || (!isFilt && skipManualHidden) {
						continue
					}
				}
				rowMap := sh.Rows[r]
				if rowMap == nil {
					continue
				}
				for c := c0; c <= c1; c++ {
					cell, exists := rowMap[c]
					if !exists {
						continue
					}
					if (skipNestedSub || skipNestedAgg) && e.cellHasNestedSubtotal(si, cell, skipNestedAgg) {
						continue
					}
					var cv xlsxFormulaValue
					if cell.Formula == "" && !(strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0) {
						cv = e.cellToValue(cell)
					} else {
						cv = e.evalCell(si, r, c)
					}
					if cv.kind == xlsxValErr {
						if skipErrors {
							continue
						}
						return cv.str
					}
					if cv.kind == xlsxValNum {
						visit(cv.num)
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
			return v.str
		case xlsxValRef:
			if ec := visitRef(v.ref); ec != "" {
				return ec
			}
		case xlsxValRefList:
			for _, rng := range v.refs {
				if ec := visitRef(rng); ec != "" {
					return ec
				}
			}
		case xlsxValArray:
			for _, it := range v.items {
				if it.kind == xlsxValErr {
					if skipErrors {
						continue
					}
					return it.str
				}
				if it.kind == xlsxValNum {
					visit(it.num)
				}
			}
		case xlsxValEmpty:
		default:
			n, ec := xlsxValToNumber(v)
			if ec != "" {
				if skipErrors {
					continue
				}
				return ec
			}
			visit(n)
		}
	}
	return ""
}

// collectNumbersFiltered 收集经嵌套汇总、隐藏行与错误过滤后的参与聚合数值切片
// 入参: args 函数参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, skipFilterHidden 是否忽略筛选隐藏行, skipManualHidden 是否忽略手动隐藏行, skipErrors 是否忽略错误值, skipNestedSub 是否忽略嵌套SUBTOTAL, skipNestedAgg 是否忽略嵌套AGGREGATE
// 返回: []float64 收集到的数值切片, string 未忽略的Excel错误码
func (e *xlsxFormulaEval) collectNumbersFiltered(args []*xlsxExpr, sheetIdx, curRow, curCol int, skipFilterHidden, skipManualHidden, skipErrors, skipNestedSub, skipNestedAgg bool) ([]float64, string) {
	var nums []float64
	ec := e.visitNumbersFiltered(args, sheetIdx, curRow, curCol, skipFilterHidden, skipManualHidden, skipErrors, skipNestedSub, skipNestedAgg, func(v float64) {
		nums = append(nums, v)
	})
	if ec != "" {
		return nil, ec
	}
	return nums, ""
}

// fnCountAFiltered 统计经嵌套汇总、隐藏行与错误过滤后的非空单元格数量
// 入参: args 函数参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, skipFilterHidden 是否忽略筛选隐藏行, skipManualHidden 是否忽略手动隐藏行, skipErrors 是否忽略错误值, skipNestedSub 是否忽略嵌套SUBTOTAL, skipNestedAgg 是否忽略嵌套AGGREGATE
// 返回: xlsxFormulaValue 非空计数公式值
func (e *xlsxFormulaEval) fnCountAFiltered(args []*xlsxExpr, sheetIdx, curRow, curCol int, skipFilterHidden, skipManualHidden, skipErrors, skipNestedSub, skipNestedAgg bool) xlsxFormulaValue {
	cnt := 0
	countRef := func(rng xlsxCellRange) string {
		for sOff := 0; sOff <= rng.sheetSpan; sOff++ {
			if rng.extLinkIdx > 0 {
				for r := rng.startRow; r <= rng.endRow; r++ {
					for c := rng.startCol; c <= rng.endCol; c++ {
						cv := e.evalRangeCell(rng, 0, r, c)
						if cv.kind == xlsxValEmpty || (skipErrors && cv.kind == xlsxValErr) {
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
				if sh.HiddenRows[r] {
					isFilt := xlsxSheetRowIsFilterHidden(sh, r)
					if (isFilt && skipFilterHidden) || (!isFilt && skipManualHidden) {
						continue
					}
				}
				rowMap := sh.Rows[r]
				if rowMap == nil {
					continue
				}
				for c := c0; c <= c1; c++ {
					cell, exists := rowMap[c]
					if !exists {
						continue
					}
					if (skipNestedSub || skipNestedAgg) && e.cellHasNestedSubtotal(si, cell, skipNestedAgg) {
						continue
					}
					var cv xlsxFormulaValue
					if cell.Formula == "" && !(strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0) {
						cv = e.cellToValue(cell)
					} else {
						cv = e.evalCell(si, r, c)
					}
					if cv.kind == xlsxValEmpty || (skipErrors && cv.kind == xlsxValErr) {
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
		switch v.kind {
		case xlsxValRef:
			if ec := countRef(v.ref); ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		case xlsxValRefList:
			for _, rng := range v.refs {
				if ec := countRef(rng); ec != "" {
					return xlsxFormulaErrVal(ec)
				}
			}
		case xlsxValArray:
			for _, it := range v.items {
				if it.kind == xlsxValEmpty || (skipErrors && it.kind == xlsxValErr) {
					continue
				}
				cnt++
			}
		case xlsxValEmpty:
		case xlsxValErr:
			if !skipErrors {
				cnt++
			}
		default:
			cnt++
		}
	}
	return xlsxFormulaNumVal(float64(cnt))
}

// expandRefToCellMatrix 将多单元格区域引用展开为逐格单格xlsxValRef矩阵（供ISFORMULA/FORMULATEXT广播保留坐标）
// 入参: rng 源单元格区域引用
// 返回: [][]xlsxFormulaValue 逐格单格引用矩阵, string 错误码
func (e *xlsxFormulaEval) expandRefToCellMatrix(rng xlsxCellRange) ([][]xlsxFormulaValue, string) {
	if rng.extLinkIdx > 0 {
		r0, c0, r1, c1 := rng.startRow, rng.startCol, rng.endRow, rng.endCol
		if r0 > r1 {
			r0, r1 = r1, r0
		}
		if c0 > c1 {
			c0, c1 = c1, c0
		}
		mat := make([][]xlsxFormulaValue, r1-r0+1)
		for r := r0; r <= r1; r++ {
			row := make([]xlsxFormulaValue, c1-c0+1)
			for c := c0; c <= c1; c++ {
				row[c-c0] = xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, startRow: r, startCol: c, endRow: r, endCol: c}}
			}
			mat[r-r0] = row
		}
		return mat, ""
	}
	var mat [][]xlsxFormulaValue
	for sOff := 0; sOff <= rng.sheetSpan; sOff++ {
		si := rng.sheet + sOff
		if si < 0 || si >= len(e.sheets) || e.sheets[si] == nil {
			return nil, xlsxErrRef
		}
		r0, c0, r1, c1 := e.clampRange(e.sheets[si], rng)
		if r1 < r0 || c1 < c0 {
			continue
		}
		for r := r0; r <= r1; r++ {
			row := make([]xlsxFormulaValue, c1-c0+1)
			for c := c0; c <= c1; c++ {
				row[c-c0] = xlsxFormulaValue{kind: xlsxValRef, ref: xlsxCellRange{sheet: si, startRow: r, startCol: c, endRow: r, endCol: c}}
			}
			mat = append(mat, row)
		}
	}
	return mat, ""
}

// evalScalarBroadcast 对标量函数在存在多元素入参时执行Excel动态数组逐元素广播求值
// 入参: fn 规范化大写函数名, argVals 已求值的全部实参切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 广播求值后的二维数组或错误值
func (e *xlsxFormulaEval) evalScalarBroadcast(fn string, argVals []xlsxFormulaValue, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	preserveRef := fn == "ISFORMULA" || fn == "FORMULATEXT"
	mats := make([][][]xlsxFormulaValue, len(argVals))
	outR, outC := 1, 1
	for i, v := range argVals {
		var m [][]xlsxFormulaValue
		var ec string
		if preserveRef && i == 0 && v.kind == xlsxValRef {
			m, ec = e.expandRefToCellMatrix(v.ref)
		} else {
			m, ec = e.expandToMatrix(v)
		}
		if ec != "" {
			m = [][]xlsxFormulaValue{{xlsxFormulaErrVal(ec)}}
		}
		if len(m) == 0 || len(m[0]) == 0 {
			m = [][]xlsxFormulaValue{{{kind: xlsxValEmpty}}}
		}
		mats[i] = m
		if len(m) > outR {
			outR = len(m)
		}
		if len(m[0]) > outC {
			outC = len(m[0])
		}
	}
	litNodes := make([]xlsxExpr, len(argVals))
	litExprs := make([]*xlsxExpr, len(argVals))
	for i := range argVals {
		litNodes[i].kind = xlsxExprLit
		litExprs[i] = &litNodes[i]
	}
	out := make([][]xlsxFormulaValue, outR)
	for r := 0; r < outR; r++ {
		row := make([]xlsxFormulaValue, outC)
		for c := 0; c < outC; c++ {
			oob := false
			for i, m := range mats {
				rr, cc := r, c
				if len(m) == 1 {
					rr = 0
				}
				if len(m[0]) == 1 {
					cc = 0
				}
				if rr >= len(m) || cc >= len(m[0]) {
					oob = true
					break
				}
				litExprs[i].litVal = &m[rr][cc]
			}
			if oob {
				row[c] = xlsxFormulaErrVal(xlsxErrNA)
				continue
			}
			row[c] = e.evalFunctionScalar(fn, litExprs, sheetIdx, curRow, curCol)
		}
		out[r] = row
	}
	return xlsxMatrixToArrayValue(out)
}

// evalFunction 分发并执行全部内置高频、工程、财务、统计、信息与Office365工作表函数（自动支持标量函数动态数组逐元素广播）
// 入参: rawName 原始函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 函数执行结果
func (e *xlsxFormulaEval) evalFunction(rawName string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	fn := xlsxNormalizeFuncName(rawName)
	switch fn {
	case "IF", "SUM", "AVERAGE", "COUNT", "COUNTA", "COUNTIF", "COUNTIFS", "SUMIF", "SUMIFS", "MIN", "MAX", "AND", "OR", "VLOOKUP", "HLOOKUP", "INDEX", "MATCH", "XLOOKUP":
		return e.evalFunctionScalar(fn, args, sheetIdx, curRow, curCol)
	case "TEXTBEFORE", "TEXTAFTER":
		if len(args) < 2 {
			return e.evalFunctionScalar(fn, args, sheetIdx, curRow, curCol)
		}
		argVals := make([]xlsxFormulaValue, len(args))
		hasMultiBroadcast := false
		for i, a := range args {
			v := e.evalExpr(a, sheetIdx, curRow, curCol)
			if i != 1 && e.implicitMode && v.kind == xlsxValRef && e.isMultiElementValue(v) {
				iv, hit := e.applyImplicitIntersectionWithHit(v, curRow, curCol)
				if !hit {
					e.implicitMissed = true
				}
				v = iv
			}
			argVals[i] = v
			if i != 1 && e.isMultiElementValue(argVals[i]) {
				hasMultiBroadcast = true
			}
		}
		if !hasMultiBroadcast {
			litNodes := make([]xlsxExpr, len(argVals))
			litExprs := make([]*xlsxExpr, len(argVals))
			for i := range argVals {
				litNodes[i] = xlsxExpr{kind: xlsxExprLit, litVal: &argVals[i]}
				litExprs[i] = &litNodes[i]
			}
			return e.evalFunctionScalar(fn, litExprs, sheetIdx, curRow, curCol)
		}
		mats := make([][][]xlsxFormulaValue, len(argVals))
		outR, outC := 1, 1
		for i, v := range argVals {
			if i == 1 {
				continue
			}
			m, ec := e.expandToMatrix(v)
			if ec != "" {
				m = [][]xlsxFormulaValue{{xlsxFormulaErrVal(ec)}}
			}
			if len(m) == 0 || len(m[0]) == 0 {
				m = [][]xlsxFormulaValue{{{kind: xlsxValEmpty}}}
			}
			mats[i] = m
			if len(m) > outR {
				outR = len(m)
			}
			if len(m[0]) > outC {
				outC = len(m[0])
			}
		}
		litNodes := make([]xlsxExpr, len(argVals))
		litExprs := make([]*xlsxExpr, len(argVals))
		for i := range argVals {
			litNodes[i].kind = xlsxExprLit
			litExprs[i] = &litNodes[i]
		}
		litExprs[1].litVal = &argVals[1]
		out := make([][]xlsxFormulaValue, outR)
		for r := 0; r < outR; r++ {
			row := make([]xlsxFormulaValue, outC)
			for c := 0; c < outC; c++ {
				oob := false
				for i, m := range mats {
					if i == 1 {
						continue
					}
					rr, cc := r, c
					if len(m) == 1 {
						rr = 0
					}
					if len(m[0]) == 1 {
						cc = 0
					}
					if rr >= len(m) || cc >= len(m[0]) {
						oob = true
						break
					}
					litExprs[i].litVal = &m[rr][cc]
				}
				if oob {
					row[c] = xlsxFormulaErrVal(xlsxErrNA)
					continue
				}
				row[c] = e.evalFunctionScalar(fn, litExprs, sheetIdx, curRow, curCol)
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "REGEXEXTRACT":
		if len(args) >= 3 && args[2] != nil && !args[2].isEmptyLit() {
			rmVal := e.evalExpr(args[2], sheetIdx, curRow, curCol)
			if !e.isMultiElementValue(rmVal) {
				scRM := e.derefScalar(rmVal)
				if scRM.kind == xlsxValErr {
					return scRM
				}
				if scRM.kind != xlsxValEmpty {
					if rmF, ec := xlsxValToNumber(scRM); ec == "" && int(math.Trunc(rmF)) != 0 {
						return e.evalFunctionScalar(fn, args, sheetIdx, curRow, curCol)
					}
				}
			}
		}
	case "NPV":
		if len(args) >= 2 {
			rateVal := e.evalExpr(args[0], sheetIdx, curRow, curCol)
			if e.implicitMode && rateVal.kind == xlsxValRef && e.isMultiElementValue(rateVal) {
				iv, hit := e.applyImplicitIntersectionWithHit(rateVal, curRow, curCol)
				if !hit {
					e.implicitMissed = true
				}
				rateVal = iv
			}
			if e.isMultiElementValue(rateVal) {
				rm, ec := e.expandToMatrix(rateVal)
				if ec != "" {
					return xlsxFormulaErrVal(ec)
				}
				callArgs := make([]*xlsxExpr, len(args))
				copy(callArgs[1:], args[1:])
				litRate := xlsxExpr{kind: xlsxExprLit}
				callArgs[0] = &litRate
				out := make([][]xlsxFormulaValue, len(rm))
				for r := range rm {
					row := make([]xlsxFormulaValue, len(rm[r]))
					for c := range rm[r] {
						litRate.litVal = &rm[r][c]
						row[c] = e.evalFunctionScalar("NPV", callArgs, sheetIdx, curRow, curCol)
					}
					out[r] = row
				}
				return xlsxMatrixToArrayValue(out)
			}
		}
		return e.evalFunctionScalar(fn, args, sheetIdx, curRow, curCol)
	}
	if len(args) > 0 && xlsxLiftableScalarFuncs[fn] {
		argVals := make([]xlsxFormulaValue, len(args))
		hasMulti := false
		for i, a := range args {
			v := e.evalExpr(a, sheetIdx, curRow, curCol)
			if e.implicitMode && v.kind == xlsxValRef && e.isMultiElementValue(v) {
				iv, hit := e.applyImplicitIntersectionWithHit(v, curRow, curCol)
				if !hit {
					e.implicitMissed = true
				}
				v = iv
			}
			argVals[i] = v
			if e.isMultiElementValue(argVals[i]) {
				hasMulti = true
			}
		}
		if hasMulti {
			return e.evalScalarBroadcast(fn, argVals, sheetIdx, curRow, curCol)
		}
		litNodes := make([]xlsxExpr, len(argVals))
		litExprs := make([]*xlsxExpr, len(argVals))
		for i := range argVals {
			litNodes[i] = xlsxExpr{kind: xlsxExprLit, litVal: &argVals[i]}
			litExprs[i] = &litNodes[i]
		}
		return e.evalFunctionScalar(fn, litExprs, sheetIdx, curRow, curCol)
	}
	return e.evalFunctionScalar(fn, args, sheetIdx, curRow, curCol)
}

// evalFunctionScalar 按规范化大写函数名执行单次工作表函数求值（不做重复标量广播检测）
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 函数执行结果
func (e *xlsxFormulaEval) evalFunctionScalar(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	switch fn {
	case "TRUE":
		return xlsxFormulaBoolVal(true)
	case "FALSE":
		return xlsxFormulaBoolVal(false)
	case "NA":
		return xlsxFormulaErrVal(xlsxErrNA)
	case "PI":
		return xlsxFormulaNumVal(math.Pi)
	case "SINGLE":
		if len(args) != 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return e.applyImplicitIntersection(e.evalExpr(args[0], sheetIdx, curRow, curCol), curRow, curCol)
	case "IF":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rawCond := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if e.implicitMode && rawCond.kind == xlsxValRef && e.isMultiElementValue(rawCond) {
			iv, hit := e.applyImplicitIntersectionWithHit(rawCond, curRow, curCol)
			if !hit {
				e.implicitMissed = true
			}
			rawCond = iv
		}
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
		if len(args) < 2 || len(args)%2 != 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		for i := 0; i+1 < len(args); i += 2 {
			v := e.evalExpr(args[i], sheetIdx, curRow, curCol)
			if e.abortErr != nil {
				return v
			}
			if e.implicitMode && v.kind == xlsxValRef && e.isMultiElementValue(v) {
				iv, hit := e.applyImplicitIntersectionWithHit(v, curRow, curCol)
				if !hit {
					e.implicitMissed = true
				}
				v = iv
			}
			if e.isMultiElementValue(v) {
				subVals := make([]xlsxFormulaValue, len(args)-i)
				subVals[0] = v
				for j := 1; j < len(subVals); j++ {
					subVals[j] = e.evalExpr(args[i+j], sheetIdx, curRow, curCol)
				}
				return e.evalScalarBroadcast("IFS", subVals, sheetIdx, curRow, curCol)
			}
			cv := e.derefScalar(v)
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
		rawTarget := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if e.implicitMode && rawTarget.kind == xlsxValRef && e.isMultiElementValue(rawTarget) {
			iv, hit := e.applyImplicitIntersectionWithHit(rawTarget, curRow, curCol)
			if !hit {
				e.implicitMissed = true
			}
			rawTarget = iv
		}
		if e.isMultiElementValue(rawTarget) {
			argVals := make([]xlsxFormulaValue, len(args))
			argVals[0] = rawTarget
			for i := 1; i < len(args); i++ {
				argVals[i] = e.evalExpr(args[i], sheetIdx, curRow, curCol)
			}
			return e.evalScalarBroadcast("SWITCH", argVals, sheetIdx, curRow, curCol)
		}
		target := e.derefScalar(rawTarget)
		if target.kind == xlsxValErr {
			return target
		}
		i := 1
		for i+1 < len(args) {
			cand := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
			if cmp, ec := xlsxCompareBinary(target, cand); ec == "" && cmp == 0 {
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
		if e.abortErr != nil {
			return v
		}
		if e.implicitMode && v.kind == xlsxValRef && e.isMultiElementValue(v) {
			iv, hit := e.applyImplicitIntersectionWithHit(v, curRow, curCol)
			if !hit {
				e.implicitMissed = true
			}
			v = iv
		}
		if e.isMultiElementValue(v) {
			fb := e.evalExpr(args[1], sheetIdx, curRow, curCol)
			return e.evalScalarBroadcast("IFERROR", []xlsxFormulaValue{v, fb}, sheetIdx, curRow, curCol)
		}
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
		if e.abortErr != nil {
			return v
		}
		if e.implicitMode && v.kind == xlsxValRef && e.isMultiElementValue(v) {
			iv, hit := e.applyImplicitIntersectionWithHit(v, curRow, curCol)
			if !hit {
				e.implicitMissed = true
			}
			v = iv
		}
		if e.isMultiElementValue(v) {
			fb := e.evalExpr(args[1], sheetIdx, curRow, curCol)
			return e.evalScalarBroadcast("IFNA", []xlsxFormulaValue{v, fb}, sheetIdx, curRow, curCol)
		}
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
		sum := 0.0
		ec := e.visitNumbersOpt(args, sheetIdx, curRow, curCol, false, false, func(n float64) {
			sum += n
		})
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(sum)
	case "AVERAGE":
		sum := 0.0
		cnt := 0
		ec := e.visitNumbersOpt(args, sheetIdx, curRow, curCol, false, false, func(n float64) {
			sum += n
			cnt++
		})
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if cnt == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(sum / float64(cnt))
	case "COUNT":
		cnt := 0
		ec := e.visitNumbersOpt(args, sheetIdx, curRow, curCol, false, true, func(_ float64) {
			cnt++
		})
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(float64(cnt))
	case "COUNTA":
		return e.fnCountA(args, sheetIdx, curRow, curCol, false)
	case "COUNTBLANK":
		return e.fnCountBlank(args, sheetIdx, curRow, curCol)
	case "MIN":
		m := 0.0
		has := false
		ec := e.visitNumbersOpt(args, sheetIdx, curRow, curCol, false, false, func(n float64) {
			if !has || n < m {
				m = n
				has = true
			}
		})
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if !has {
			return xlsxFormulaNumVal(0)
		}
		return xlsxFormulaNumVal(m)
	case "MAX":
		m := 0.0
		has := false
		ec := e.visitNumbersOpt(args, sheetIdx, curRow, curCol, false, false, func(n float64) {
			if !has || n > m {
				m = n
				has = true
			}
		})
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if !has {
			return xlsxFormulaNumVal(0)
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
		prod := 1.0
		has := false
		ec := e.visitNumbersOpt(args, sheetIdx, curRow, curCol, false, false, func(n float64) {
			prod *= n
			has = true
		})
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if !has {
			return xlsxFormulaNumVal(0)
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
	case "MDETERM", "MINVERSE":
		return e.fnMatrix(fn, args, sheetIdx, curRow, curCol)
	case "ROW":
		if len(args) == 0 {
			return xlsxFormulaNumVal(float64(curRow + 1))
		}
		v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if v.kind == xlsxValErr {
			return v
		}
		if v.kind == xlsxValRef {
			r0, r1 := v.ref.startRow, v.ref.endRow
			if r0 > r1 {
				r0, r1 = r1, r0
			}
			if r1 == r0 {
				return xlsxFormulaNumVal(float64(r0 + 1))
			}
			if r1 >= xlsxMaxRowIdx && v.ref.extLinkIdx == 0 && v.ref.sheet >= 0 && v.ref.sheet < len(e.sheets) && e.sheets[v.ref.sheet] != nil {
				r1 = min(r1, max(r0, e.sheets[v.ref.sheet].MaxRow))
			}
			cnt := r1 - r0 + 1
			items := make([]xlsxFormulaValue, cnt)
			for i := 0; i < cnt; i++ {
				items[i] = xlsxFormulaNumVal(float64(r0 + i + 1))
			}
			return xlsxFormulaValue{kind: xlsxValArray, rows: cnt, cols: 1, items: items}
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case "COLUMN":
		if len(args) == 0 {
			return xlsxFormulaNumVal(float64(curCol + 1))
		}
		v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if v.kind == xlsxValErr {
			return v
		}
		if v.kind == xlsxValRef {
			c0, c1 := v.ref.startCol, v.ref.endCol
			if c0 > c1 {
				c0, c1 = c1, c0
			}
			if c1 == c0 {
				return xlsxFormulaNumVal(float64(c0 + 1))
			}
			if c1 >= xlsxMaxColIdx && v.ref.extLinkIdx == 0 && v.ref.sheet >= 0 && v.ref.sheet < len(e.sheets) && e.sheets[v.ref.sheet] != nil {
				c1 = min(c1, max(c0, e.sheets[v.ref.sheet].MaxCol))
			}
			cnt := c1 - c0 + 1
			items := make([]xlsxFormulaValue, cnt)
			for i := 0; i < cnt; i++ {
				items[i] = xlsxFormulaNumVal(float64(c0 + i + 1))
			}
			return xlsxFormulaValue{kind: xlsxValArray, rows: 1, cols: cnt, items: items}
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case "ROWS":
		if len(args) != 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if v.kind == xlsxValErr {
			return v
		}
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
		if v.kind == xlsxValErr {
			return v
		}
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
	case "ROUND", "ROUNDUP", "ROUNDDOWN", "MROUND", "INT", "TRUNC", "ABS", "MOD", "POWER", "SQRT", "SIGN", "CEILING", "CEILING.MATH", "FLOOR", "FLOOR.MATH", "EXP", "LN", "LOG", "LOG10", "SIN", "COS", "TAN", "ASIN", "ACOS", "ATAN", "ATAN2", "SINH", "COSH", "TANH", "ASINH", "ACOSH", "ATANH", "RAND", "RANDBETWEEN", "SUMSQ", "GCD", "LCM", "FACT", "COMBIN", "COMBINA", "PERMUT", "PERMUTATIONA", "EVEN", "ODD", "QUOTIENT", "ROMAN", "ARABIC", "BASE", "DECIMAL", "DEC2HEX", "HEX2DEC", "DEC2BIN", "BIN2DEC", "DEC2OCT", "OCT2DEC", "BIN2HEX", "HEX2BIN", "BIN2OCT", "OCT2BIN", "OCT2HEX", "HEX2OCT":
		return e.fnMath(fn, args, sheetIdx, curRow, curCol)
	case "DEGREES", "RADIANS", "COT", "CSC", "SEC", "COTH", "CSCH", "SECH", "ACOT", "ACOTH", "SQRTPI", "FACTDOUBLE", "SERIESSUM", "MULTINOMIAL", "MUNIT", "SUMX2MY2", "SUMX2PY2", "SUMXMY2", "CEILING.PRECISE", "ISO.CEILING", "FLOOR.PRECISE":
		return e.fnMathExt(fn, args, sheetIdx, curRow, curCol)
	case "CONCAT", "CONCATENATE", "TEXTJOIN", "LEFT", "RIGHT", "MID", "LEN", "FIND", "SEARCH", "TRIM", "CLEAN", "UPPER", "LOWER", "PROPER", "SUBSTITUTE", "REPLACE", "REPT", "TEXT", "VALUE", "NUMBERVALUE", "FIXED", "EXACT", "CHAR", "CODE", "T", "N", "UNICODE", "UNICHAR", "ASC", "DBCS", "JIS", "LENB", "LEFTB", "RIGHTB", "MIDB", "FINDB", "SEARCHB", "REPLACEB", "RMB", "DOLLAR", "VALUETOTEXT", "ARRAYTOTEXT":
		return e.fnText(fn, args, sheetIdx, curRow, curCol)
	case "NUMBERSTRING", "DATESTRING", "DISPIMG", "IMAGE", "GETPIVOTDATA":
		return e.fnChineseReport(fn, args, sheetIdx, curRow, curCol)
	case "ISBLANK", "ISNUMBER", "ISTEXT", "ISERROR", "ISERR", "ISNA", "ISLOGICAL", "ISFORMULA", "FORMULATEXT", "ERROR.TYPE", "ISODD", "ISEVEN", "ISNONTEXT", "ISREF", "TYPE", "CELL", "SHEET", "SHEETS", "AREAS", "ISOMITTED":
		return e.fnInfo(fn, args, sheetIdx, curRow, curCol)
	case "INFO", "PHONETIC", "BAHTTEXT", "ENCODEURL", "FILTERXML":
		return e.fnInfoExt(fn, args, sheetIdx, curRow, curCol)
	case "WEBSERVICE", "STOCKHISTORY", "TRANSLATE", "DETECTLANGUAGE", "RTD", "CUBEVALUE", "CUBEMEMBER", "CUBESET", "CUBESETCOUNT", "CUBERANKEDMEMBER", "CUBEMEMBERPROPERTY", "CUBEKPIMEMBER":
		return e.fnExternalData(fn, args, sheetIdx, curRow, curCol)
	case "DATE", "DATEVALUE", "TIMEVALUE", "YEAR", "MONTH", "DAY", "HOUR", "MINUTE", "SECOND", "TIME", "TODAY", "NOW", "WEEKDAY", "DATEDIF", "EOMONTH", "EDATE", "DAYS", "NETWORKDAYS", "NETWORKDAYS.INTL", "WORKDAY", "WORKDAY.INTL", "WEEKNUM", "ISOWEEKNUM", "YEARFRAC", "DAYS360":
		return e.fnDate(fn, args, sheetIdx, curRow, curCol)
	case "CONVERT", "BITAND", "BITOR", "BITXOR", "BITLSHIFT", "BITRSHIFT", "COMPLEX", "IMREAL", "IMAGINARY", "IMABS", "IMARGUMENT", "IMCONJUGATE", "IMSUM", "IMSUB", "IMPRODUCT", "IMDIV", "IMPOWER", "IMSQRT", "IMEXP", "IMLN", "IMLOG10", "IMLOG2", "IMSIN", "IMCOS", "IMTAN", "IMCSC", "IMSEC", "IMCOT", "IMSINH", "IMCOSH", "IMCSCH", "IMSECH", "ERF", "ERF.PRECISE", "ERFC", "ERFC.PRECISE", "BESSELI", "BESSELJ", "BESSELK", "BESSELY", "DELTA", "GESTEP":
		return e.fnEngineering(fn, args, sheetIdx, curRow, curCol)
	case "PMT", "PPMT", "IPMT", "PV", "FV", "NPV", "XNPV", "IRR", "XIRR", "RATE", "NPER", "SLN", "SYD", "DDB", "MIRR", "EFFECT", "NOMINAL", "CUMIPMT", "CUMPRINC", "PRICE", "YIELD", "VDB":
		return e.fnFinancial(fn, args, sheetIdx, curRow, curCol)
	case "DB", "FVSCHEDULE", "ISPMT", "PDURATION", "RRI", "ACCRINT", "ACCRINTM", "COUPDAYBS", "COUPDAYS", "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD", "DURATION", "MDURATION", "DISC", "INTRATE", "PRICEDISC", "PRICEMAT", "YIELDDISC", "YIELDMAT", "TBILLEQ", "TBILLPRICE", "TBILLYIELD", "DOLLARDE", "DOLLARFR", "AMORDEGRC", "AMORLINC", "ODDFPRICE", "ODDFYIELD", "ODDLPRICE", "ODDLYIELD":
		return e.fnFinancialExt(fn, args, sheetIdx, curRow, curCol)
	case "RANK", "RANK.EQ", "RANK.AVG", "LARGE", "SMALL", "PERCENTILE", "PERCENTILE.INC", "PERCENTILE.EXC", "QUARTILE", "QUARTILE.INC", "QUARTILE.EXC", "STDEV", "STDEV.S", "STDEV.P", "STDEVP", "VAR", "VAR.S", "VAR.P", "VARP", "AGGREGATE", "MODE", "MODE.SNGL", "CORREL", "SLOPE", "INTERCEPT", "FORECAST", "FORECAST.LINEAR", "AVERAGEA", "MAXA", "MINA", "GEOMEAN", "HARMEAN", "TRIMMEAN", "PERCENTRANK", "PERCENTRANK.INC", "PERCENTRANK.EXC", "FREQUENCY", "COVARIANCE.P", "COVARIANCE.S", "COVAR", "PEARSON", "RSQ", "STEYX", "LINEST", "TREND", "GROWTH", "NORM.DIST", "NORM.INV", "NORM.S.DIST", "NORM.S.INV", "NORMDIST", "NORMINV", "NORMSDIST", "NORMSINV", "T.DIST", "T.DIST.2T", "T.DIST.RT", "TDIST", "T.INV", "T.INV.2T", "TINV", "CHISQ.DIST", "CHISQ.DIST.RT", "CHIDIST", "CHISQ.INV", "CHISQ.INV.RT", "CHIINV", "BINOM.DIST", "BINOMDIST", "POISSON.DIST", "POISSON":
		return e.fnStats(fn, args, sheetIdx, curRow, curCol)
	case "F.DIST", "F.DIST.RT", "FDIST", "F.INV", "F.INV.RT", "FINV", "F.TEST", "FTEST", "BETA.DIST", "BETADIST", "BETA.INV", "BETAINV", "GAMMA", "GAMMA.DIST", "GAMMADIST", "GAMMA.INV", "GAMMAINV", "GAMMALN", "GAMMALN.PRECISE", "EXPON.DIST", "EXPONDIST", "LOGNORM.DIST", "LOGNORMDIST", "LOGNORM.INV", "LOGINV", "WEIBULL.DIST", "WEIBULL", "HYPGEOM.DIST", "HYPGEOMDIST", "NEGBINOM.DIST", "NEGBINOMDIST", "BINOM.INV", "CRITBINOM", "BINOM.DIST.RANGE", "T.TEST", "TTEST", "Z.TEST", "ZTEST", "CHISQ.TEST", "CHITEST", "CONFIDENCE.NORM", "CONFIDENCE", "CONFIDENCE.T", "SKEW", "SKEW.P", "KURT", "AVEDEV", "DEVSQ", "STANDARDIZE", "FISHER", "FISHERINV", "PHI", "GAUSS", "PROB", "MODE.MULT", "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT", "LOGEST", "STDEVA", "STDEVPA", "VARA", "VARPA":
		return e.fnStatsExt(fn, args, sheetIdx, curRow, curCol)
	case "DSUM", "DAVERAGE", "DCOUNT", "DCOUNTA", "DMAX", "DMIN", "DGET", "DPRODUCT", "DSTDEV", "DSTDEVP", "DVAR", "DVARP":
		return e.fnDatabase(fn, args, sheetIdx, curRow, curCol)
	case "LET":
		return e.fnLet(args, sheetIdx, curRow, curCol)
	case "LAMBDA":
		return e.fnLambda(args)
	case "MAP", "REDUCE", "SCAN", "BYROW", "BYCOL", "MAKEARRAY":
		return e.fnLambdaHelper(fn, args, sheetIdx, curRow, curCol)
	case "FILTER", "SORT", "SORTBY", "UNIQUE", "SEQUENCE", "XMATCH", "VSTACK", "HSTACK", "TAKE", "DROP", "CHOOSECOLS", "CHOOSEROWS", "TOCOL", "TOROW", "WRAPROWS", "WRAPCOLS", "EXPAND", "RANDARRAY", "TEXTSPLIT", "TEXTBEFORE", "TEXTAFTER":
		return e.fnDynamicArray(fn, args, sheetIdx, curRow, curCol)
	case "GROUPBY", "PIVOTBY", "PERCENTOF", "TRIMRANGE":
		return e.fnGroupPivot(fn, args, sheetIdx, curRow, curCol)
	case "REGEXTEST", "REGEXEXTRACT", "REGEXREPLACE", "REGEXMATCH":
		return e.fnRegex(fn, args, sheetIdx, curRow, curCol)
	default:
		if e.resolver != nil {
			if e.checkAbort(nil) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			goArgs := make([]any, len(args))
			for i, a := range args {
				goArgs[i] = e.formulaValueToAny(e.evalExpr(a, sheetIdx, curRow, curCol))
				if e.checkAbort(nil) {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
			}
			res, handled, err := e.resolver.ResolveFunction(e.evalCtx(), fn, goArgs)
			if e.checkAbort(err) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if handled {
				if err != nil {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				return xlsxAnyToFormulaValue(res, e.date1904)
			}
		}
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
				rowMap := sh.Rows[r]
				if rowMap == nil {
					continue
				}
				for c := c0; c <= c1; c++ {
					cell, exists := rowMap[c]
					if !exists {
						continue
					}
					var cv xlsxFormulaValue
					if cell.Formula == "" && !(strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0) {
						cv = e.cellToValue(cell)
					} else {
						cv = e.evalCell(si, r, c)
					}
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

// fnCountBlank 统计单表、3D跨表或外部链接区域内空白单元格或空字符串单元格数量
// 入参: args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 空白计数公式值
func (e *xlsxFormulaEval) fnCountBlank(args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) != 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
	if v.kind == xlsxValErr {
		return v
	}
	if v.kind == xlsxValArray {
		cnt := 0
		for _, item := range v.items {
			sc := e.derefScalar(item)
			if sc.kind == xlsxValEmpty || (sc.kind == xlsxValStr && sc.str == "") {
				cnt++
			}
		}
		return xlsxFormulaNumVal(float64(cnt))
	}
	if v.kind != xlsxValRef {
		sc := e.derefScalar(v)
		if sc.kind == xlsxValEmpty || (sc.kind == xlsxValStr && sc.str == "") {
			return xlsxFormulaNumVal(1)
		}
		return xlsxFormulaNumVal(0)
	}
	cnt := 0
	if v.ref.extLinkIdx > 0 {
		r0, c0, r1, c1 := v.ref.startRow, v.ref.startCol, v.ref.endRow, v.ref.endCol
		if r0 > r1 {
			r0, r1 = r1, r0
		}
		if c0 > c1 {
			c0, c1 = c1, c0
		}
		for r := r0; r <= r1; r++ {
			for c := c0; c <= c1; c++ {
				cv := e.evalRangeCell(v.ref, 0, r, c)
				if cv.kind == xlsxValEmpty || (cv.kind == xlsxValStr && cv.str == "") {
					cnt++
				}
			}
		}
		return xlsxFormulaNumVal(float64(cnt))
	}
	for sOff := 0; sOff <= v.ref.sheetSpan; sOff++ {
		si := v.ref.sheet + sOff
		if si < 0 || si >= len(e.sheets) || e.sheets[si] == nil {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		sh := e.sheets[si]
		r0, c0, r1, c1 := e.clampRange(sh, v.ref)
		if r1 < r0 || c1 < c0 {
			continue
		}
		width := c1 - c0 + 1
		for r := r0; r <= r1; r++ {
			rowMap := sh.Rows[r]
			if rowMap == nil {
				cnt += width
				continue
			}
			for c := c0; c <= c1; c++ {
				cell, exists := rowMap[c]
				if !exists {
					cnt++
					continue
				}
				var cv xlsxFormulaValue
				if cell.Formula == "" && !(strings.EqualFold(cell.FormulaType, "shared") && cell.FormulaSharedIdx >= 0) {
					cv = e.cellToValue(cell)
				} else {
					cv = e.evalCell(si, r, c)
				}
				if cv.kind == xlsxValEmpty || (cv.kind == xlsxValStr && cv.str == "") {
					cnt++
				}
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
	skipManualHidden := false
	if fnNum >= 101 && fnNum <= 111 {
		skipManualHidden = true
		fnNum -= 100
	}
	if fnNum < 1 || fnNum > 11 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	if fnNum == 3 {
		return e.fnCountAFiltered(args[1:], sheetIdx, curRow, curCol, true, skipManualHidden, false, true, false)
	}
	nums, ec2 := e.collectNumbersFiltered(args[1:], sheetIdx, curRow, curCol, true, skipManualHidden, fnNum == 2, true, false)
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

// fnSingleCondAgg 实现SUMIF、AVERAGEIF与COUNTIF单条件聚合函数（单维区域走会话级惰性索引免全表线性扫描）
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 单条件聚合结果
func (e *xlsxFormulaEval) fnSingleCondAgg(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 2 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	rngVal := e.evalExpr(args[0], sheetIdx, curRow, curCol)
	if rngVal.kind == xlsxValErr {
		return rngVal
	}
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
		if sv.kind == xlsxValErr {
			return sv
		}
		if sv.kind != xlsxValRef {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sumRef = sv.ref
	}
	var r0, c0, r1, c1 int
	if rngVal.ref.extLinkIdx > 0 {
		var okExt bool
		r0, c0, r1, c1, okExt = e.clampExternalRange(rngVal.ref)
		if !okExt {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
	} else {
		if rngVal.ref.sheet < 0 || rngVal.ref.sheet >= len(e.sheets) || e.sheets[rngVal.ref.sheet] == nil {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		r0, c0, r1, c1 = e.clampRange(e.sheets[rngVal.ref.sheet], rngVal.ref)
	}
	if r1 < r0 || c1 < c0 {
		if fn == "AVERAGEIF" {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(0)
	}
	if rngVal.ref.extLinkIdx == 0 && rngVal.ref.sheetSpan == 0 && (c0 == c1 || r0 == r1) {
		vertical := c0 == c1
		var cKey xlsxVecKey
		if vertical {
			cKey = xlsxVecKey{sheet: rngVal.ref.sheet, vertical: true, fixed: c0, start: r0, end: r1}
		} else {
			cKey = xlsxVecKey{sheet: rngVal.ref.sheet, vertical: false, fixed: r0, start: c0, end: c1}
		}
		cIdx := e.getVecIndex(cKey)
		positions, indexed := cIdx.matchCriteriaPositions(critVal, fn != "COUNTIF")
		if fn == "COUNTIF" {
			if indexed {
				return xlsxFormulaNumVal(float64(len(positions)))
			}
			cnt := 0
			for _, cv := range cIdx.vals {
				if xlsxMatchCriteria(cv, critVal) {
					cnt++
				}
			}
			return xlsxFormulaNumVal(float64(cnt))
		}
		var sumVals []xlsxFormulaValue
		if sumRef.extLinkIdx == 0 && sumRef.sheetSpan == 0 && sumRef.sheet >= 0 && sumRef.sheet < len(e.sheets) && e.sheets[sumRef.sheet] != nil {
			var sKey xlsxVecKey
			if vertical {
				sKey = xlsxVecKey{sheet: sumRef.sheet, vertical: true, fixed: sumRef.startCol, start: sumRef.startRow, end: sumRef.startRow + (r1 - r0)}
			} else {
				sKey = xlsxVecKey{sheet: sumRef.sheet, vertical: false, fixed: sumRef.startRow, start: sumRef.startCol, end: sumRef.startCol + (c1 - c0)}
			}
			sumVals = e.getVecIndex(sKey).vals
		}
		sum := 0.0
		cnt := 0
		if indexed {
			for _, pos := range positions {
				sumR, sumC := sumRef.startRow, sumRef.startCol
				if vertical {
					sumR += pos
				} else {
					sumC += pos
				}
				var sv xlsxFormulaValue
				if sumVals != nil {
					sv = sumVals[pos]
				} else {
					sv = e.evalRangeCell(sumRef, 0, sumR, sumC)
				}
				if sv.kind == xlsxValErr {
					if sumRef.extLinkIdx == 0 && e.visiting[xlsxCellCoord{sheet: sumRef.sheet, row: sumR, col: sumC}] {
						continue
					}
					return sv
				}
				if sv.kind == xlsxValNum {
					sum += sv.num
					cnt++
				}
			}
		} else {
			for pos, cv := range cIdx.vals {
				if !xlsxMatchCriteria(cv, critVal) {
					continue
				}
				sumR, sumC := sumRef.startRow, sumRef.startCol
				if vertical {
					sumR += pos
				} else {
					sumC += pos
				}
				var sv xlsxFormulaValue
				if sumVals != nil {
					sv = sumVals[pos]
				} else {
					sv = e.evalRangeCell(sumRef, 0, sumR, sumC)
				}
				if sv.kind == xlsxValErr {
					if sumRef.extLinkIdx == 0 && e.visiting[xlsxCellCoord{sheet: sumRef.sheet, row: sumR, col: sumC}] {
						continue
					}
					return sv
				}
				if sv.kind == xlsxValNum {
					sum += sv.num
					cnt++
				}
			}
		}
		if fn == "AVERAGEIF" {
			if cnt == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(sum / float64(cnt))
		}
		return xlsxFormulaNumVal(sum)
	}
	sum := 0.0
	cnt := 0
	for r := r0; r <= r1; r++ {
		for c := c0; c <= c1; c++ {
			cv := e.evalRangeCell(rngVal.ref, 0, r, c)
			if !xlsxMatchCriteria(cv, critVal) {
				continue
			}
			if fn == "COUNTIF" {
				cnt++
				continue
			}
			sumR, sumC := sumRef.startRow+(r-r0), sumRef.startCol+(c-c0)
			sv := e.evalRangeCell(sumRef, 0, sumR, sumC)
			if sv.kind == xlsxValErr {
				if sumRef.extLinkIdx == 0 && e.visiting[xlsxCellCoord{sheet: sumRef.sheet, row: sumR, col: sumC}] {
					continue
				}
				return sv
			}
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

// fnMultiCondAgg 实现SUMIFS、AVERAGEIFS、COUNTIFS、MAXIFS与MINIFS多条件聚合函数（单维区域走最小候选集交集索引加速）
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
		if v0.kind == xlsxValErr {
			return v0
		}
		if v0.kind != xlsxValRef {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		targetRef = v0.ref
	} else {
		if len(args) < 3 || (len(args)-1)%2 != 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v0 := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if v0.kind == xlsxValErr {
			return v0
		}
		if v0.kind != xlsxValRef {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		targetRef = v0.ref
		pairStart = 1
	}
	tRows := targetRef.endRow - targetRef.startRow + 1
	tCols := targetRef.endCol - targetRef.startCol + 1
	nPairs := (len(args) - pairStart) / 2
	critRefs := make([]xlsxCellRange, nPairs)
	critVals := make([]xlsxFormulaValue, nPairs)
	for i := 0; i < nPairs; i++ {
		rv := e.evalExpr(args[pairStart+i*2], sheetIdx, curRow, curCol)
		if rv.kind == xlsxValErr {
			return rv
		}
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
	var r0, c0, r1, c1 int
	if targetRef.extLinkIdx > 0 {
		var okExt bool
		r0, c0, r1, c1, okExt = e.clampExternalRange(targetRef)
		if !okExt {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
	} else {
		if targetRef.sheet < 0 || targetRef.sheet >= len(e.sheets) || e.sheets[targetRef.sheet] == nil {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		r0, c0, r1, c1 = e.clampRange(e.sheets[targetRef.sheet], targetRef)
	}
	if r1 < r0 || c1 < c0 {
		if fn == "AVERAGEIFS" {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(0)
	}
	canIndex := targetRef.extLinkIdx == 0 && targetRef.sheetSpan == 0 && (c0 == c1 || r0 == r1)
	if canIndex {
		for i := 0; i < nPairs; i++ {
			if critRefs[i].extLinkIdx != 0 || critRefs[i].sheetSpan != 0 || critRefs[i].sheet < 0 || critRefs[i].sheet >= len(e.sheets) || e.sheets[critRefs[i].sheet] == nil {
				canIndex = false
				break
			}
		}
	}
	if canIndex {
		vertical := c0 == c1
		nLen := r1 - r0 + 1
		if !vertical {
			nLen = c1 - c0 + 1
		}
		critIndices := make([]*xlsxVecIndex, nPairs)
		driverIdx := -1
		var driverPos []int
		needOrder := fn == "SUMIFS" || fn == "AVERAGEIFS"
		for i := 0; i < nPairs; i++ {
			var ck xlsxVecKey
			if vertical {
				ck = xlsxVecKey{sheet: critRefs[i].sheet, vertical: true, fixed: critRefs[i].startCol, start: critRefs[i].startRow, end: critRefs[i].startRow + nLen - 1}
			} else {
				ck = xlsxVecKey{sheet: critRefs[i].sheet, vertical: false, fixed: critRefs[i].startRow, start: critRefs[i].startCol, end: critRefs[i].startCol + nLen - 1}
			}
			ci := e.getVecIndex(ck)
			critIndices[i] = ci
			if posList, ok := ci.matchCriteriaPositions(critVals[i], needOrder); ok {
				if driverIdx < 0 || len(posList) < len(driverPos) {
					driverIdx = i
					driverPos = posList
				}
			}
		}
		if driverIdx >= 0 && len(driverPos) == 0 {
			if fn == "AVERAGEIFS" {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(0)
		}
		var targetVals []xlsxFormulaValue
		if fn != "COUNTIFS" {
			var tk xlsxVecKey
			if vertical {
				tk = xlsxVecKey{sheet: targetRef.sheet, vertical: true, fixed: c0, start: r0, end: r1}
			} else {
				tk = xlsxVecKey{sheet: targetRef.sheet, vertical: false, fixed: r0, start: c0, end: c1}
			}
			targetVals = e.getVecIndex(tk).vals
		}
		sum := 0.0
		cnt := 0
		best := 0.0
		hasBest := false
		var firstErr xlsxFormulaValue
		processPos := func(pos int) {
			if firstErr.kind == xlsxValErr {
				return
			}
			for i := 0; i < nPairs; i++ {
				if i == driverIdx {
					continue
				}
				if !xlsxMatchCriteria(critIndices[i].vals[pos], critVals[i]) {
					return
				}
			}
			if fn == "COUNTIFS" {
				cnt++
				return
			}
			tv := targetVals[pos]
			if tv.kind == xlsxValErr {
				tr, tc := r0, c0
				if vertical {
					tr += pos
				} else {
					tc += pos
				}
				if targetRef.extLinkIdx == 0 && e.visiting[xlsxCellCoord{sheet: targetRef.sheet, row: tr, col: tc}] {
					return
				}
				firstErr = tv
				return
			}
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
		if driverIdx >= 0 {
			for _, pos := range driverPos {
				processPos(pos)
				if firstErr.kind == xlsxValErr {
					return firstErr
				}
			}
		} else {
			for pos := 0; pos < nLen; pos++ {
				processPos(pos)
				if firstErr.kind == xlsxValErr {
					return firstErr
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
			if tv.kind == xlsxValErr {
				if targetRef.extLinkIdx == 0 && e.visiting[xlsxCellCoord{sheet: targetRef.sheet, row: r, col: c}] {
					continue
				}
				return tv
			}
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

// fnVLookup 实现VLOOKUP精确与有序近似纵向查找函数（单元格引用走首列惰性索引免全表物化）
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
	tableVal := e.evalExpr(args[1], sheetIdx, curRow, curCol)
	if tableVal.kind == xlsxValErr {
		return tableVal
	}
	colIdxF, ec2 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol)))
	if ec2 != "" {
		return xlsxFormulaErrVal(ec2)
	}
	colIdx := int(colIdxF)
	if colIdx < 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	approx := true
	if len(args) >= 4 {
		b, bec := xlsxValToBool(e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol)))
		if bec != "" {
			return xlsxFormulaErrVal(bec)
		}
		approx = b
	}
	if tableVal.kind == xlsxValRef && tableVal.ref.sheetSpan == 0 {
		rng := tableVal.ref
		origC0, origC1 := rng.startCol, rng.endCol
		if origC0 > origC1 {
			origC0, origC1 = origC1, origC0
		}
		if colIdx > origC1-origC0+1 {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		var r0, c0, r1, c1 int
		if rng.extLinkIdx > 0 {
			var okExt bool
			r0, c0, r1, c1, okExt = e.clampExternalRange(rng)
			if !okExt {
				return xlsxFormulaErrVal(xlsxErrRef)
			}
		} else {
			if rng.sheet < 0 || rng.sheet >= len(e.sheets) || e.sheets[rng.sheet] == nil {
				return xlsxFormulaErrVal(xlsxErrRef)
			}
			r0, c0, r1, c1 = e.clampRange(e.sheets[rng.sheet], rng)
		}
		if r1 < r0 || c1 < c0 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		idx := e.getVecIndex(xlsxVecKey{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, vertical: true, fixed: origC0, start: r0, end: r1})
		hitRow := -1
		if !approx {
			if needle.kind == xlsxValStr && strings.ContainsAny(needle.str, "*?~") {
				hitRow = idx.wildcardLookup(needle.str, false)
			} else {
				hitRow = idx.exactLookup(needle, false)
			}
		} else {
			hitRow = idx.approxLookupOrdered(needle, true)
		}
		if hitRow < 0 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		return e.evalRangeCell(rng, 0, r0+hitRow, origC0+colIdx-1)
	}
	mat, ec := e.expandToMatrix(tableVal)
	if ec != "" {
		return xlsxFormulaErrVal(ec)
	}
	if len(mat) == 0 || colIdx > len(mat[0]) {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	if !approx {
		for r := 0; r < len(mat); r++ {
			cand := mat[r][0]
			if needle.kind == xlsxValStr && strings.ContainsAny(needle.str, "*?~") {
				if cand.kind == xlsxValStr && xlsxWildcardMatch(needle.str, cand.str) {
					return mat[r][colIdx-1]
				}
			} else if xlsxExactMatchScalar(cand, needle) {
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

// fnHLookup 实现HLOOKUP精确与有序近似横向查找函数（单元格引用走首行惰性索引免全表物化）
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
	tableVal := e.evalExpr(args[1], sheetIdx, curRow, curCol)
	if tableVal.kind == xlsxValErr {
		return tableVal
	}
	rowIdxF, ec2 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol)))
	if ec2 != "" {
		return xlsxFormulaErrVal(ec2)
	}
	rowIdx := int(rowIdxF)
	if rowIdx < 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	approx := true
	if len(args) >= 4 {
		b, bec := xlsxValToBool(e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol)))
		if bec != "" {
			return xlsxFormulaErrVal(bec)
		}
		approx = b
	}
	if tableVal.kind == xlsxValRef && tableVal.ref.sheetSpan == 0 {
		rng := tableVal.ref
		origR0, origR1 := rng.startRow, rng.endRow
		if origR0 > origR1 {
			origR0, origR1 = origR1, origR0
		}
		if rowIdx > origR1-origR0+1 {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		var r0, c0, r1, c1 int
		if rng.extLinkIdx > 0 {
			var okExt bool
			r0, c0, r1, c1, okExt = e.clampExternalRange(rng)
			if !okExt {
				return xlsxFormulaErrVal(xlsxErrRef)
			}
		} else {
			if rng.sheet < 0 || rng.sheet >= len(e.sheets) || e.sheets[rng.sheet] == nil {
				return xlsxFormulaErrVal(xlsxErrRef)
			}
			r0, c0, r1, c1 = e.clampRange(e.sheets[rng.sheet], rng)
		}
		if r1 < r0 || c1 < c0 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		idx := e.getVecIndex(xlsxVecKey{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, vertical: false, fixed: origR0, start: c0, end: c1})
		hitCol := -1
		if !approx {
			if needle.kind == xlsxValStr && strings.ContainsAny(needle.str, "*?~") {
				hitCol = idx.wildcardLookup(needle.str, false)
			} else {
				hitCol = idx.exactLookup(needle, false)
			}
		} else {
			hitCol = idx.approxLookupOrdered(needle, true)
		}
		if hitCol < 0 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		return e.evalRangeCell(rng, 0, origR0+rowIdx-1, c0+hitCol)
	}
	mat, ec := e.expandToMatrix(tableVal)
	if ec != "" {
		return xlsxFormulaErrVal(ec)
	}
	if rowIdx > len(mat) || len(mat[0]) == 0 {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	if !approx {
		for c := 0; c < len(mat[0]); c++ {
			cand := mat[0][c]
			if needle.kind == xlsxValStr && strings.ContainsAny(needle.str, "*?~") {
				if cand.kind == xlsxValStr && xlsxWildcardMatch(needle.str, cand.str) {
					return mat[rowIdx-1][c]
				}
			} else if xlsxExactMatchScalar(cand, needle) {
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

// fnXLookup 实现XLOOKUP双向查找、2D多列/多行数组溢出返回与二分查找（单元格引用走惰性向量索引免全表物化）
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
	lArgVal := e.evalExpr(args[1], sheetIdx, curRow, curCol)
	if lArgVal.kind == xlsxValErr {
		return lArgVal
	}
	rArgVal := e.evalExpr(args[2], sheetIdx, curRow, curCol)
	if rArgVal.kind == xlsxValErr {
		return rArgVal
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
	if lArgVal.kind == xlsxValRef && rArgVal.kind == xlsxValRef && lArgVal.ref.sheetSpan == 0 && rArgVal.ref.sheetSpan == 0 && lArgVal.ref.extLinkIdx == 0 && rArgVal.ref.extLinkIdx == 0 {
		lRng, rRng := lArgVal.ref, rArgVal.ref
		if lRng.sheet < 0 || lRng.sheet >= len(e.sheets) || e.sheets[lRng.sheet] == nil || rRng.sheet < 0 || rRng.sheet >= len(e.sheets) || e.sheets[rRng.sheet] == nil {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		rawLR0, rawLC0, rawLR1, rawLC1 := min(lRng.startRow, lRng.endRow), min(lRng.startCol, lRng.endCol), max(lRng.startRow, lRng.endRow), max(lRng.startCol, lRng.endCol)
		rawRR0, rawRC0, rawRR1, rawRC1 := min(rRng.startRow, rRng.endRow), min(rRng.startCol, rRng.endCol), max(rRng.startRow, rRng.endRow), max(rRng.startCol, rRng.endCol)
		rawLRows, rawLCols := rawLR1-rawLR0+1, rawLC1-rawLC0+1
		rawRRows, rawRCols := rawRR1-rawRR0+1, rawRC1-rawRC0+1
		if rawLRows > 1 && rawLCols > 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		vertical := rawLCols == 1 && (rawLRows > 1 || rawRRows == 1)
		if vertical {
			if rawRRows != rawLRows {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
		} else {
			if rawRCols != rawLCols {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
		}
		lr0, lc0, lr1, lc1 := e.clampRange(e.sheets[lRng.sheet], lRng)
		_, _, rr1, rc1 := e.clampRange(e.sheets[rRng.sheet], rRng)
		hitIdx := -1
		if vertical {
			if lr1 >= lr0 && lc1 >= lc0 {
				lKey := xlsxVecKey{sheet: lRng.sheet, vertical: true, fixed: rawLC0, start: rawLR0, end: lr1}
				idx := e.getVecIndex(lKey)
				if searchMode == 2 || searchMode == -2 {
					if matchMode == 2 {
						return xlsxFormulaErrVal(xlsxErrValue)
					}
					hitIdx = xlsxBinarySearchVec(idx.vals, needle, matchMode, searchMode == 2)
				} else {
					fromLast := searchMode == -1
					if matchMode == 2 && needle.kind == xlsxValStr {
						hitIdx = idx.wildcardLookup(needle.str, fromLast)
					} else {
						hitIdx = idx.exactLookup(needle, fromLast)
						if hitIdx < 0 && (matchMode == -1 || matchMode == 1) {
							hitIdx = idx.approxUnorderedLookup(needle, matchMode, fromLast)
						}
					}
				}
			}
			if hitIdx >= 0 {
				row := rawRR0 + hitIdx
				retC1 := rawRC1
				if retC1 >= xlsxMaxColIdx-10 {
					retC1 = max(rawRC0, rc1)
				}
				retCols := retC1 - rawRC0 + 1
				if retCols == 1 {
					return e.evalCell(rRng.sheet, row, rawRC0)
				}
				items := make([]xlsxFormulaValue, retCols)
				for c := 0; c < retCols; c++ {
					items[c] = e.evalCell(rRng.sheet, row, rawRC0+c)
				}
				return xlsxFormulaValue{kind: xlsxValArray, rows: 1, cols: retCols, items: items}
			}
		} else {
			if lr1 >= lr0 && lc1 >= lc0 {
				lKey := xlsxVecKey{sheet: lRng.sheet, vertical: false, fixed: rawLR0, start: rawLC0, end: lc1}
				idx := e.getVecIndex(lKey)
				if searchMode == 2 || searchMode == -2 {
					if matchMode == 2 {
						return xlsxFormulaErrVal(xlsxErrValue)
					}
					hitIdx = xlsxBinarySearchVec(idx.vals, needle, matchMode, searchMode == 2)
				} else {
					fromLast := searchMode == -1
					if matchMode == 2 && needle.kind == xlsxValStr {
						hitIdx = idx.wildcardLookup(needle.str, fromLast)
					} else {
						hitIdx = idx.exactLookup(needle, fromLast)
						if hitIdx < 0 && (matchMode == -1 || matchMode == 1) {
							hitIdx = idx.approxUnorderedLookup(needle, matchMode, fromLast)
						}
					}
				}
			}
			if hitIdx >= 0 {
				col := rawRC0 + hitIdx
				retR1 := rawRR1
				if retR1 >= xlsxMaxRowIdx-10 {
					retR1 = max(rawRR0, rr1)
				}
				retRows := retR1 - rawRR0 + 1
				if retRows == 1 {
					return e.evalCell(rRng.sheet, rawRR0, col)
				}
				items := make([]xlsxFormulaValue, retRows)
				for r := 0; r < retRows; r++ {
					items[r] = e.evalCell(rRng.sheet, rawRR0+r, col)
				}
				return xlsxFormulaValue{kind: xlsxValArray, rows: retRows, cols: 1, items: items}
			}
		}
		if len(args) >= 4 {
			nf := e.evalExpr(args[3], sheetIdx, curRow, curCol)
			if nf.kind != xlsxValEmpty {
				return nf
			}
		}
		return xlsxFormulaErrVal(xlsxErrNA)
	}
	lMat, ec1 := e.expandToMatrix(lArgVal)
	if ec1 != "" {
		return xlsxFormulaErrVal(ec1)
	}
	rMat, ec2 := e.expandToMatrix(rArgVal)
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
			if xlsxExactMatchScalar(cand, needle) {
				hitIdx = i
				break
			}
			cmp, cec := xlsxCompareScalar(cand, needle)
			if cec != "" {
				continue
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
	if len(mat) == 0 || len(mat[0]) == 0 {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	if !hasCol && len(mat) == 1 && rNum > 0 {
		cNum = rNum
		rNum = 1
	} else if !hasCol && len(mat[0]) == 1 {
		cNum = 1
	}
	if rNum < 0 || cNum < 0 || rNum > len(mat) || cNum > len(mat[0]) {
		return xlsxFormulaErrVal(xlsxErrRef)
	}
	if rNum == 0 && cNum == 0 {
		return xlsxMatrixToArrayValue(mat)
	}
	if rNum == 0 {
		colOut := make([][]xlsxFormulaValue, len(mat))
		for r := range mat {
			colOut[r] = []xlsxFormulaValue{mat[r][cNum-1]}
		}
		return xlsxMatrixToArrayValue(colOut)
	}
	if cNum == 0 {
		return xlsxMatrixToArrayValue([][]xlsxFormulaValue{mat[rNum-1]})
	}
	return mat[rNum-1][cNum-1]
}

// fnMatch 实现MATCH精确(0)、有序升序(1)与有序降序(-1)一维位置查找函数（单元格引用走惰性向量索引免全表物化）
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
	arrVal := e.evalExpr(args[1], sheetIdx, curRow, curCol)
	if arrVal.kind == xlsxValErr {
		return arrVal
	}
	matchType := 1
	if len(args) >= 3 {
		mf, mec := xlsxValToNumber(e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol)))
		if mec != "" {
			return xlsxFormulaErrVal(mec)
		}
		matchType = int(mf)
	}
	if arrVal.kind == xlsxValRef && arrVal.ref.sheetSpan == 0 {
		rng := arrVal.ref
		var r0, c0, r1, c1 int
		if rng.extLinkIdx > 0 {
			r0, c0, r1, c1 = rng.startRow, rng.startCol, rng.endRow, rng.endCol
			if r0 > r1 {
				r0, r1 = r1, r0
			}
			if c0 > c1 {
				c0, c1 = c1, c0
			}
		} else {
			if rng.sheet < 0 || rng.sheet >= len(e.sheets) || e.sheets[rng.sheet] == nil {
				return xlsxFormulaErrVal(xlsxErrRef)
			}
			r0, c0, r1, c1 = e.clampRange(e.sheets[rng.sheet], rng)
		}
		if r1 < r0 || c1 < c0 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		var vk xlsxVecKey
		if r0 == r1 {
			vk = xlsxVecKey{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, vertical: false, fixed: r0, start: c0, end: c1}
		} else {
			vk = xlsxVecKey{sheet: rng.sheet, extLinkIdx: rng.extLinkIdx, vertical: true, fixed: c0, start: r0, end: r1}
		}
		idx := e.getVecIndex(vk)
		if matchType == 0 {
			hit := -1
			if needle.kind == xlsxValStr && strings.ContainsAny(needle.str, "*?~") {
				hit = idx.wildcardLookup(needle.str, false)
			} else {
				hit = idx.exactLookup(needle, false)
			}
			if hit >= 0 {
				return xlsxFormulaNumVal(float64(hit + 1))
			}
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		if hit := idx.approxLookupOrdered(needle, matchType > 0); hit >= 0 {
			return xlsxFormulaNumVal(float64(hit + 1))
		}
		return xlsxFormulaErrVal(xlsxErrNA)
	}
	mat, ec := e.expandToMatrix(arrVal)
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
	if matchType == 0 {
		for i, cand := range vec {
			if needle.kind == xlsxValStr && strings.ContainsAny(needle.str, "*?~") {
				if cand.kind == xlsxValStr && xlsxWildcardMatch(needle.str, cand.str) {
					return xlsxFormulaNumVal(float64(i + 1))
				}
			} else if xlsxExactMatchScalar(cand, needle) {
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
	if base.kind == xlsxValErr {
		return base
	}
	if base.kind != xlsxValRef {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	if base.ref.extLinkIdx > 0 {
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

// resolveR1C1RefString 解析Excel R1C1格式单格、区域、整行、整列、3D跨表与外部链接引用字符串
// 入参: sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号, refStr R1C1引用文本
// 返回: xlsxCellRange 解析后的零基单元格区域, bool 是否解析成功
func (e *xlsxFormulaEval) resolveR1C1RefString(sheetIdx, curRow, curCol int, refStr string) (xlsxCellRange, bool) {
	s := strings.TrimSpace(refStr)
	if s == "" {
		return xlsxCellRange{}, false
	}
	targetSheet, targetSpan, targetExt := sheetIdx, 0, 0
	if bang := strings.LastIndexByte(s, '!'); bang >= 0 {
		ts, tsp, te, ok := e.resolveSheetTarget(sheetIdx, s[:bang])
		if !ok {
			return xlsxCellRange{}, false
		}
		targetSheet, targetSpan, targetExt = ts, tsp, te
		s = strings.TrimSpace(s[bang+1:])
	}
	parseRC := func(tok string) (row int, hasR bool, col int, hasC bool, ok bool) {
		u := strings.ToUpper(strings.TrimSpace(tok))
		if u == "" {
			return 0, false, 0, false, false
		}
		i := 0
		n := len(u)
		if i < n && u[i] == 'R' {
			hasR = true
			i++
			if i < n && u[i] == '[' {
				end := strings.IndexByte(u[i+1:], ']')
				if end < 0 {
					return 0, false, 0, false, false
				}
				off, err := strconv.Atoi(u[i+1 : i+1+end])
				if err != nil {
					return 0, false, 0, false, false
				}
				row = curRow + off
				i += end + 2
			} else {
				j := i
				for j < n && u[j] >= '0' && u[j] <= '9' {
					j++
				}
				if j > i {
					v, err := strconv.Atoi(u[i:j])
					if err != nil || v < 1 {
						return 0, false, 0, false, false
					}
					row = v - 1
					i = j
				} else {
					row = curRow
				}
			}
		}
		if i < n && u[i] == 'C' {
			hasC = true
			i++
			if i < n && u[i] == '[' {
				end := strings.IndexByte(u[i+1:], ']')
				if end < 0 {
					return 0, false, 0, false, false
				}
				off, err := strconv.Atoi(u[i+1 : i+1+end])
				if err != nil {
					return 0, false, 0, false, false
				}
				col = curCol + off
				i += end + 2
			} else {
				j := i
				for j < n && u[j] >= '0' && u[j] <= '9' {
					j++
				}
				if j > i {
					v, err := strconv.Atoi(u[i:j])
					if err != nil || v < 1 {
						return 0, false, 0, false, false
					}
					col = v - 1
					i = j
				} else {
					col = curCol
				}
			}
		}
		if i != n || (!hasR && !hasC) {
			return 0, false, 0, false, false
		}
		if hasR && (row < 0 || row > xlsxMaxRowIdx) {
			return 0, false, 0, false, false
		}
		if hasC && (col < 0 || col > xlsxMaxColIdx) {
			return 0, false, 0, false, false
		}
		return row, hasR, col, hasC, true
	}
	parts := strings.Split(s, ":")
	if len(parts) == 1 {
		r, hasR, c, hasC, ok := parseRC(parts[0])
		if !ok {
			return xlsxCellRange{}, false
		}
		if hasR && hasC {
			return xlsxCellRange{sheet: targetSheet, sheetSpan: targetSpan, extLinkIdx: targetExt, startRow: r, startCol: c, endRow: r, endCol: c}, true
		}
		if hasR {
			return xlsxCellRange{sheet: targetSheet, sheetSpan: targetSpan, extLinkIdx: targetExt, startRow: r, startCol: 0, endRow: r, endCol: xlsxMaxColIdx}, true
		}
		return xlsxCellRange{sheet: targetSheet, sheetSpan: targetSpan, extLinkIdx: targetExt, startRow: 0, startCol: c, endRow: xlsxMaxRowIdx, endCol: c}, true
	}
	if len(parts) == 2 {
		r0, hasR0, c0, hasC0, ok0 := parseRC(parts[0])
		r1, hasR1, c1, hasC1, ok1 := parseRC(parts[1])
		if !ok0 || !ok1 || hasR0 != hasR1 || hasC0 != hasC1 {
			return xlsxCellRange{}, false
		}
		if hasR0 && hasC0 {
			if r0 > r1 {
				r0, r1 = r1, r0
			}
			if c0 > c1 {
				c0, c1 = c1, c0
			}
			return xlsxCellRange{sheet: targetSheet, sheetSpan: targetSpan, extLinkIdx: targetExt, startRow: r0, startCol: c0, endRow: r1, endCol: c1}, true
		}
		if hasR0 {
			if r0 > r1 {
				r0, r1 = r1, r0
			}
			return xlsxCellRange{sheet: targetSheet, sheetSpan: targetSpan, extLinkIdx: targetExt, startRow: r0, startCol: 0, endRow: r1, endCol: xlsxMaxColIdx}, true
		}
		if c0 > c1 {
			c0, c1 = c1, c0
		}
		return xlsxCellRange{sheet: targetSheet, sheetSpan: targetSpan, extLinkIdx: targetExt, startRow: 0, startCol: c0, endRow: xlsxMaxRowIdx, endCol: c1}, true
	}
	return xlsxCellRange{}, false
}

// fnIndirect 实现INDIRECT文本引用动态解析函数（完整支持A1样式与a1=FALSE的R1C1绝对/相对样式）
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
	a1Style := true
	if len(args) >= 2 {
		av := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
		if av.kind == xlsxValErr {
			return av
		}
		b, bec := xlsxValToBool(av)
		if bec != "" {
			return xlsxFormulaErrVal(bec)
		}
		a1Style = b
	}
	refStr := strings.TrimSpace(xlsxValToString(sv))
	if !a1Style {
		if rng, ok := e.resolveR1C1RefString(sheetIdx, curRow, curCol, refStr); ok {
			return xlsxFormulaValue{kind: xlsxValRef, ref: rng}
		}
		return xlsxFormulaErrVal(xlsxErrRef)
	}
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
	case "CEILING":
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
		if sig == 0 || v == 0 {
			return xlsxFormulaNumVal(0)
		}
		if v > 0 && sig < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		q := v / sig
		if rq := math.Round(q); rq != 0 && math.Abs(q-rq) <= math.Abs(rq)*1e-14 {
			q = rq
		}
		return xlsxFormulaNumVal(math.Ceil(q) * sig)
	case "CEILING.MATH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		sig := 1.0
		if len(args) >= 2 && args[1] != nil && !args[1].isEmptyLit() {
			sv := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if sv.kind == xlsxValErr {
				return sv
			}
			if sv.kind != xlsxValEmpty {
				sf, ec2 := xlsxValToNumber(sv)
				if ec2 != "" {
					return xlsxFormulaErrVal(ec2)
				}
				sig = sf
			}
		}
		mode := 0.0
		if len(args) >= 3 && args[2] != nil && !args[2].isEmptyLit() {
			mv := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			if mv.kind == xlsxValErr {
				return mv
			}
			if mv.kind != xlsxValEmpty {
				mf, ec3 := xlsxValToNumber(mv)
				if ec3 != "" {
					return xlsxFormulaErrVal(ec3)
				}
				mode = mf
			}
		}
		sig = math.Abs(sig)
		if sig == 0 || v == 0 {
			return xlsxFormulaNumVal(0)
		}
		q := v / sig
		if rq := math.Round(q); rq != 0 && math.Abs(q-rq) <= math.Abs(rq)*1e-14 {
			q = rq
		}
		if v < 0 && mode != 0 {
			return xlsxFormulaNumVal(math.Floor(q) * sig)
		}
		return xlsxFormulaNumVal(math.Ceil(q) * sig)
	case "FLOOR":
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
		if v == 0 {
			return xlsxFormulaNumVal(0)
		}
		if v > 0 && sig < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		q := v / sig
		if rq := math.Round(q); rq != 0 && math.Abs(q-rq) <= math.Abs(rq)*1e-14 {
			q = rq
		}
		return xlsxFormulaNumVal(math.Floor(q) * sig)
	case "FLOOR.MATH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		sig := 1.0
		if len(args) >= 2 && args[1] != nil && !args[1].isEmptyLit() {
			sv := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if sv.kind == xlsxValErr {
				return sv
			}
			if sv.kind != xlsxValEmpty {
				sf, ec2 := xlsxValToNumber(sv)
				if ec2 != "" {
					return xlsxFormulaErrVal(ec2)
				}
				sig = sf
			}
		}
		mode := 0.0
		if len(args) >= 3 && args[2] != nil && !args[2].isEmptyLit() {
			mv := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			if mv.kind == xlsxValErr {
				return mv
			}
			if mv.kind != xlsxValEmpty {
				mf, ec3 := xlsxValToNumber(mv)
				if ec3 != "" {
					return xlsxFormulaErrVal(ec3)
				}
				mode = mf
			}
		}
		sig = math.Abs(sig)
		if sig == 0 || v == 0 {
			return xlsxFormulaNumVal(0)
		}
		q := v / sig
		if rq := math.Round(q); rq != 0 && math.Abs(q-rq) <= math.Abs(rq)*1e-14 {
			q = rq
		}
		if v < 0 && mode != 0 {
			return xlsxFormulaNumVal(math.Ceil(q) * sig)
		}
		return xlsxFormulaNumVal(math.Floor(q) * sig)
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
	case "ASIN":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v < -1 || v > 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Asin(v))
	case "ACOS":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v < -1 || v > 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Acos(v))
	case "ATAN":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Atan(v))
	case "ATAN2":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		xv, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		yv, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if xv == 0 && yv == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(math.Atan2(yv, xv))
	case "SINH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Sinh(v))
	case "COSH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Cosh(v))
	case "TANH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Tanh(v))
	case "ASINH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Asinh(v))
	case "ACOSH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v < 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Acosh(v))
	case "ATANH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v <= -1 || v >= 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Atanh(v))
	case "SUMSQ":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		sum := 0.0
		for _, x := range nums {
			sum += x * x
		}
		return xlsxFormulaNumVal(sum)
	case "GCD", "LCM":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if len(nums) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		const maxExact = 9007199254740992.0
		var acc uint64
		for i, x := range nums {
			if x < 0 || x >= maxExact {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			u := uint64(math.Trunc(x))
			if i == 0 {
				acc = u
				continue
			}
			if fn == "GCD" {
				acc = xlsxGCDUint64(acc, u)
			} else {
				if acc == 0 || u == 0 {
					acc = 0
				} else {
					g := xlsxGCDUint64(acc, u)
					q := acc / g
					if u > 0 && q > math.MaxUint64/u {
						return xlsxFormulaErrVal(xlsxErrNum)
					}
					acc = q * u
				}
			}
		}
		return xlsxFormulaNumVal(float64(acc))
	case "FACT":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v < 0 || v > 170 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		n := int(math.Trunc(v))
		res := 1.0
		for i := 2; i <= n; i++ {
			res *= float64(i)
		}
		return xlsxFormulaNumVal(res)
	case "PERMUTATIONA":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nf, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		kf, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		nF := math.Trunc(nf)
		kF := math.Trunc(kf)
		if nF < 0 || kF < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if kF == 0 {
			return xlsxFormulaNumVal(1)
		}
		if nF == 0 {
			return xlsxFormulaNumVal(0)
		}
		return xlsxFormulaNumVal(math.Pow(nF, kF))
	case "COMBIN", "COMBINA", "PERMUT":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nf, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		kf, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		nF := math.Trunc(nf)
		kF := math.Trunc(kf)
		if fn == "COMBINA" {
			if nF < 0 || kF < 0 || (nF == 0 && kF > 0) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			if kF == 0 {
				return xlsxFormulaNumVal(1)
			}
			nF = nF + kF - 1
		} else if nF < 0 || kF < 0 || kF > nF {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if kF == 0 {
			return xlsxFormulaNumVal(1)
		}
		if fn == "PERMUT" {
			lgN, _ := math.Lgamma(nF + 1)
			lgNK, _ := math.Lgamma(nF - kF + 1)
			if lgN-lgNK > 709.782712893384 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			res := 1.0
			for i := 0.0; i < kF; i++ {
				res *= nF - i
				if math.IsInf(res, 0) || math.IsNaN(res) {
					return xlsxFormulaErrVal(xlsxErrNum)
				}
			}
			return xlsxFormulaNumVal(res)
		}
		if kF > nF-kF {
			kF = nF - kF
		}
		if kF == 0 {
			return xlsxFormulaNumVal(1)
		}
		if kF == 1 {
			return xlsxFormulaNumVal(nF)
		}
		lgN, _ := math.Lgamma(nF + 1)
		lgK, _ := math.Lgamma(kF + 1)
		lgNK, _ := math.Lgamma(nF - kF + 1)
		logC := lgN - lgK - lgNK
		if logC > 709.782712893384 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		res := 1.0
		for i := 1.0; i <= kF; i++ {
			res = res * (nF - kF + i) / i
			if math.IsInf(res, 0) || math.IsNaN(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
		}
		return xlsxFormulaNumVal(math.Round(res))
	case "EVEN":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v == 0 {
			return xlsxFormulaNumVal(0)
		}
		sign := 1.0
		if v < 0 {
			sign = -1.0
			v = -v
		}
		return xlsxFormulaNumVal(sign * math.Ceil(v/2.0) * 2.0)
	case "ODD":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v == 0 {
			return xlsxFormulaNumVal(1)
		}
		sign := 1.0
		if v < 0 {
			sign = -1.0
			v = -v
		}
		c := math.Ceil(v)
		if math.Mod(c, 2.0) == 0 {
			c += 1.0
		}
		return xlsxFormulaNumVal(sign * c)
	case "QUOTIENT":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		num, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		den, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if den == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(math.Trunc(num / den))
	case "ROMAN":
		nf, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		form := 0
		if len(args) >= 2 {
			fv := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if fv.kind == xlsxValErr {
				return fv
			}
			if fv.kind == xlsxValBool {
				if !fv.bval {
					form = 4
				}
			} else if fv.kind != xlsxValEmpty {
				ff, fec := xlsxValToNumber(fv)
				if fec != "" {
					return xlsxFormulaErrVal(fec)
				}
				form = int(math.Trunc(ff))
			}
		}
		res, ok := xlsxToRoman(int(math.Trunc(nf)), form)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return xlsxFormulaStrVal(res)
	case "ARABIC":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if sv.kind == xlsxValErr {
			return sv
		}
		res, ok := xlsxFromRoman(xlsxValToString(sv))
		if !ok {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return xlsxFormulaNumVal(res)
	case "BASE":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nf, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		rf, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		radix := int(math.Trunc(rf))
		if nf < 0 || nf >= 9007199254740992.0 || radix < 2 || radix > 36 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		minLen := 0
		if len(args) >= 3 {
			mv := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			if mv.kind != xlsxValEmpty {
				mf, mec := xlsxValToNumber(mv)
				if mec != "" {
					return xlsxFormulaErrVal(mec)
				}
				minLen = int(math.Trunc(mf))
				if minLen < 0 || minLen > 255 {
					return xlsxFormulaErrVal(xlsxErrNum)
				}
			}
		}
		out := strings.ToUpper(strconv.FormatUint(uint64(math.Trunc(nf)), radix))
		if len(out) < minLen {
			out = strings.Repeat("0", minLen-len(out)) + out
		}
		return xlsxFormulaStrVal(out)
	case "DECIMAL":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		tv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if tv.kind == xlsxValErr {
			return tv
		}
		rf, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		radix := int(math.Trunc(rf))
		if radix < 2 || radix > 36 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		s := strings.ToUpper(strings.TrimSpace(xlsxValToString(tv)))
		if s == "" || len(s) > 255 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		val := 0.0
		for i := 0; i < len(s); i++ {
			c := s[i]
			var d int
			if c >= '0' && c <= '9' {
				d = int(c - '0')
			} else if c >= 'A' && c <= 'Z' {
				d = int(c-'A') + 10
			} else {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			if d >= radix {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			val = val*float64(radix) + float64(d)
		}
		return xlsxFormulaNumVal(val)
	case "DEC2HEX", "DEC2BIN", "DEC2OCT", "HEX2DEC", "BIN2DEC", "OCT2DEC", "BIN2HEX", "HEX2BIN", "BIN2OCT", "OCT2BIN", "OCT2HEX", "HEX2OCT":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		srcBase, dstBase := 10, 10
		srcBits, dstBits := uint(0), uint(0)
		switch fn[:3] {
		case "BIN":
			srcBase, srcBits = 2, 10
		case "OCT":
			srcBase, srcBits = 8, 30
		case "HEX":
			srcBase, srcBits = 16, 40
		}
		switch fn[4:] {
		case "BIN":
			dstBase, dstBits = 2, 10
		case "OCT":
			dstBase, dstBits = 8, 30
		case "HEX":
			dstBase, dstBits = 16, 40
		}
		var iv int64
		if srcBase == 10 {
			nf, ec := numArg(0)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			if nf < -549755813888.0 || nf > 549755813887.0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			iv = int64(math.Trunc(nf))
		} else {
			sv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
			if sv.kind == xlsxValErr {
				return sv
			}
			var pec string
			iv, pec = xlsxParseEngBase(xlsxValToString(sv), srcBase, srcBits)
			if pec != "" {
				return xlsxFormulaErrVal(pec)
			}
		}
		if dstBase == 10 {
			return xlsxFormulaNumVal(float64(iv))
		}
		hasPlaces := false
		places := 0
		if len(args) >= 2 {
			pv := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if pv.kind == xlsxValErr {
				return pv
			}
			if pv.kind != xlsxValEmpty {
				pf, pec := xlsxValToNumber(pv)
				if pec != "" {
					return xlsxFormulaErrVal(pec)
				}
				hasPlaces = true
				places = int(math.Trunc(pf))
			}
		}
		out, fec := xlsxFormatEngBase(iv, dstBase, dstBits, hasPlaces, places)
		if fec != "" {
			return xlsxFormulaErrVal(fec)
		}
		return xlsxFormulaStrVal(out)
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
		v, ok := xlsxRandIntRange(loF, hiF)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(v)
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
			patRunes := xlsxAppendWildcardSuffix([]rune(strings.ToLower(needle)))
			for pos := 0; pos <= len(subRunes); pos++ {
				if xlsxWildcardMatchRunes(patRunes, subRunes[pos:]) {
					return xlsxFormulaNumVal(float64(startPos + pos))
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
		if math.IsNaN(cntF) || math.IsInf(cntF, 0) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		t := math.Trunc(cntF)
		if t < 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if t == 0 || len(s) == 0 {
			return xlsxFormulaStrVal("")
		}
		if t > 32767 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		cnt := int(t)
		if cnt > 32767/len(s) {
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
	case "UNICODE":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if s == "" {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		r, _ := utf8.DecodeRuneInString(s)
		return xlsxFormulaNumVal(float64(r))
	case "UNICHAR":
		nf, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		cp := int(math.Trunc(nf))
		if cp < 1 || cp > 0x10FFFF || (cp >= 0xD800 && cp <= 0xDFFF) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return xlsxFormulaStrVal(string(rune(cp)))
	case "ASC":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaStrVal(xlsxASCText(s))
	case "DBCS", "JIS":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaStrVal(xlsxDBCSText(s))
	case "LENB":
		s, ec := strArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(float64(xlsxDBCSByteLen(s)))
	case "LEFTB":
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
			cnt = int(math.Trunc(cf))
		}
		if cnt < 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		var sb strings.Builder
		acc := 0
		for _, r := range s {
			w := xlsxDBCSCharBytes(r)
			if acc+w > cnt {
				break
			}
			sb.WriteRune(r)
			acc += w
		}
		return xlsxFormulaStrVal(sb.String())
	case "RIGHTB":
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
			cnt = int(math.Trunc(cf))
		}
		if cnt < 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rs := []rune(s)
		acc := 0
		startIdx := len(rs)
		for i := len(rs) - 1; i >= 0; i-- {
			w := xlsxDBCSCharBytes(rs[i])
			if acc+w > cnt {
				break
			}
			acc += w
			startIdx = i
		}
		return xlsxFormulaStrVal(string(rs[startIdx:]))
	case "MIDB":
		s, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		stF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		lenF, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		st, ln := int(math.Trunc(stF)), int(math.Trunc(lenF))
		if st < 1 || ln < 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if ln == 0 {
			return xlsxFormulaStrVal("")
		}
		lo, hi := st, st+ln-1
		var sb strings.Builder
		pos := 1
		for _, r := range s {
			w := xlsxDBCSCharBytes(r)
			a, b := pos, pos+w-1
			pos += w
			if b < lo || a > hi {
				continue
			}
			if a >= lo && b <= hi {
				sb.WriteRune(r)
			} else {
				sb.WriteByte(' ')
			}
		}
		return xlsxFormulaStrVal(sb.String())
	case "FINDB", "SEARCHB":
		needle, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		hay, ec2 := strArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		startByte := 1
		if len(args) >= 3 {
			sf, ec3 := numArg(2)
			if ec3 != "" {
				return xlsxFormulaErrVal(ec3)
			}
			startByte = int(math.Trunc(sf))
		}
		totalBytes := xlsxDBCSByteLen(hay)
		if startByte < 1 || startByte > totalBytes+1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if needle == "" {
			return xlsxFormulaNumVal(float64(startByte))
		}
		hr := []rune(hay)
		runeByteOff := make([]int, len(hr)+1)
		for i, r := range hr {
			runeByteOff[i+1] = runeByteOff[i] + xlsxDBCSCharBytes(r)
		}
		startRune := len(hr)
		for i := range hr {
			if runeByteOff[i]+1 >= startByte {
				startRune = i
				break
			}
		}
		sub := string(hr[startRune:])
		matchRelRune := -1
		if fn == "FINDB" {
			if idx := strings.Index(sub, needle); idx >= 0 {
				matchRelRune = len([]rune(sub[:idx]))
			}
		} else if strings.ContainsAny(needle, "*?~") {
			subRunes := []rune(strings.ToLower(sub))
			patRunes := xlsxAppendWildcardSuffix([]rune(strings.ToLower(needle)))
			for pos := 0; pos <= len(subRunes); pos++ {
				if xlsxWildcardMatchRunes(patRunes, subRunes[pos:]) {
					matchRelRune = pos
					break
				}
			}
		} else {
			lowSub := strings.ToLower(sub)
			lowNeedle := strings.ToLower(needle)
			if idx := strings.Index(lowSub, lowNeedle); idx >= 0 {
				matchRelRune = len([]rune(lowSub[:idx]))
			}
		}
		if matchRelRune < 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return xlsxFormulaNumVal(float64(runeByteOff[startRune+matchRelRune] + 1))
	case "REPLACEB":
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
		st, cnt := int(math.Trunc(stF)), int(math.Trunc(cntF))
		if st < 1 || cnt < 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		repLo, repHi := st, st+cnt-1
		var pre, suf strings.Builder
		pos := 1
		for _, r := range s {
			w := xlsxDBCSCharBytes(r)
			a, b := pos, pos+w-1
			pos += w
			if cnt == 0 {
				if b < repLo {
					pre.WriteRune(r)
				} else if a >= repLo {
					suf.WriteRune(r)
				} else {
					pre.WriteByte(' ')
					suf.WriteByte(' ')
				}
				continue
			}
			if b < repLo {
				pre.WriteRune(r)
			} else if a > repHi {
				suf.WriteRune(r)
			} else if a < repLo && b >= repLo {
				pre.WriteByte(' ')
			} else if a <= repHi && b > repHi {
				suf.WriteByte(' ')
			}
		}
		return xlsxFormulaStrVal(pre.String() + newS + suf.String())
	case "DOLLAR", "RMB":
		num, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		dec := 2
		if len(args) >= 2 {
			dv := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if dv.kind == xlsxValErr {
				return dv
			}
			if dv.kind != xlsxValEmpty {
				df, ec2 := xlsxValToNumber(dv)
				if ec2 != "" {
					return xlsxFormulaErrVal(ec2)
				}
				dec = int(math.Trunc(df))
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
		body := xlsxInsertCommas(intPart) + fracPart
		if fn == "RMB" {
			if neg && absV != 0 {
				return xlsxFormulaStrVal("-￥" + body)
			}
			return xlsxFormulaStrVal("￥" + body)
		}
		if neg && absV != 0 {
			return xlsxFormulaStrVal("($" + body + ")")
		}
		return xlsxFormulaStrVal("$" + body)
	case "VALUETOTEXT":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		mode := 0
		if len(args) >= 2 {
			mv := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if mv.kind == xlsxValErr {
				return mv
			}
			if mv.kind != xlsxValEmpty {
				mf, mec := xlsxValToNumber(mv)
				if mec != "" {
					return xlsxFormulaErrVal(mec)
				}
				mode = int(math.Trunc(mf))
			}
		}
		if mode != 0 && mode != 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return xlsxFormulaStrVal(xlsxFormatValueToText(v, mode == 1))
	case "ARRAYTOTEXT":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		mode := 0
		if len(args) >= 2 {
			mv := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if mv.kind == xlsxValErr {
				return mv
			}
			if mv.kind != xlsxValEmpty {
				mf, mec := xlsxValToNumber(mv)
				if mec != "" {
					return xlsxFormulaErrVal(mec)
				}
				mode = int(math.Trunc(mf))
			}
		}
		if mode != 0 && mode != 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if mode == 1 {
			rowStrs := make([]string, len(mat))
			for r, row := range mat {
				cols := make([]string, len(row))
				for c, cv := range row {
					cols[c] = xlsxFormatValueToText(cv, true)
				}
				rowStrs[r] = strings.Join(cols, ",")
			}
			return xlsxFormulaStrVal("{" + strings.Join(rowStrs, ";") + "}")
		}
		var flat []string
		for _, row := range mat {
			for _, cv := range row {
				flat = append(flat, xlsxFormatValueToText(cv, false))
			}
		}
		return xlsxFormulaStrVal(strings.Join(flat, ", "))
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnInfo 实现ISBLANK、ISNUMBER、ISTEXT、ISNONTEXT、ISERROR、ISERR、ISNA、ISLOGICAL、ISODD、ISEVEN、ISREF、ISFORMULA、FORMULATEXT、ERROR.TYPE、TYPE、CELL、SHEET、SHEETS、AREAS与ISOMITTED信息与引用函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 信息检查结果
func (e *xlsxFormulaEval) fnInfo(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	switch fn {
	case "SHEET":
		if len(args) == 0 {
			return xlsxFormulaNumVal(float64(sheetIdx + 1))
		}
		raw := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if raw.kind == xlsxValErr {
			return raw
		}
		if raw.kind == xlsxValRef {
			if raw.ref.extLinkIdx > 0 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			return xlsxFormulaNumVal(float64(raw.ref.sheet + 1))
		}
		if raw.kind == xlsxValRefList && len(raw.refs) > 0 {
			if raw.refs[0].extLinkIdx > 0 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			return xlsxFormulaNumVal(float64(raw.refs[0].sheet + 1))
		}
		sc := e.derefScalar(raw)
		if sc.kind == xlsxValStr {
			key := strings.ToLower(strings.TrimSpace(sc.str))
			if idx, ok := e.sheetIndex[key]; ok {
				return xlsxFormulaNumVal(float64(idx + 1))
			}
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case "SHEETS":
		if len(args) == 0 {
			return xlsxFormulaNumVal(float64(len(e.sheets)))
		}
		raw := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if raw.kind == xlsxValErr {
			return raw
		}
		if raw.kind == xlsxValRef {
			if raw.ref.extLinkIdx > 0 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			return xlsxFormulaNumVal(float64(raw.ref.sheetSpan + 1))
		}
		if raw.kind == xlsxValRefList {
			seen := make(map[int]bool)
			for _, rng := range raw.refs {
				if rng.extLinkIdx > 0 {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				for off := 0; off <= rng.sheetSpan; off++ {
					seen[rng.sheet+off] = true
				}
			}
			return xlsxFormulaNumVal(float64(len(seen)))
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case "ISOMITTED":
		if len(args) != 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		arg := args[0]
		if arg == nil {
			return xlsxFormulaBoolVal(true)
		}
		if arg.isOmittedLit() {
			return xlsxFormulaBoolVal(true)
		}
		if arg.kind == xlsxExprName {
			if val, ok := e.lookupEnv(arg.name); ok {
				return xlsxFormulaBoolVal(val.omitted)
			}
			return xlsxFormulaBoolVal(false)
		}
		raw := e.evalExpr(arg, sheetIdx, curRow, curCol)
		return xlsxFormulaBoolVal(raw.omitted)
	}
	if len(args) < 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	switch fn {
	case "ISREF":
		raw := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		return xlsxFormulaBoolVal(raw.kind == xlsxValRef || raw.kind == xlsxValRefList)
	case "AREAS":
		raw := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if raw.kind == xlsxValErr {
			return raw
		}
		if raw.kind == xlsxValRef {
			return xlsxFormulaNumVal(1)
		}
		if raw.kind == xlsxValRefList {
			return xlsxFormulaNumVal(float64(len(raw.refs)))
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case "TYPE":
		raw := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if raw.kind == xlsxValArray || (raw.kind == xlsxValRef && (raw.ref.endRow > raw.ref.startRow || raw.ref.endCol > raw.ref.startCol)) || raw.kind == xlsxValRefList {
			return xlsxFormulaNumVal(64)
		}
		if raw.kind == xlsxValLambda {
			return xlsxFormulaNumVal(128)
		}
		sc := e.derefScalar(raw)
		switch sc.kind {
		case xlsxValEmpty, xlsxValNum:
			return xlsxFormulaNumVal(1)
		case xlsxValStr:
			return xlsxFormulaNumVal(2)
		case xlsxValBool:
			return xlsxFormulaNumVal(4)
		case xlsxValErr:
			return xlsxFormulaNumVal(16)
		case xlsxValLambda:
			return xlsxFormulaNumVal(128)
		default:
			return xlsxFormulaNumVal(64)
		}
	case "CELL":
		infoV := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if infoV.kind == xlsxValErr {
			return infoV
		}
		infoType := strings.ToLower(strings.TrimSpace(xlsxValToString(infoV)))
		tSheet, tRow, tCol, tExt := sheetIdx, curRow, curCol, 0
		if len(args) >= 2 {
			raw := e.evalExpr(args[1], sheetIdx, curRow, curCol)
			if raw.kind == xlsxValErr {
				return raw
			}
			if raw.kind == xlsxValRef {
				tSheet, tRow, tCol, tExt = raw.ref.sheet, raw.ref.startRow, raw.ref.startCol, raw.ref.extLinkIdx
			} else if raw.kind == xlsxValRefList && len(raw.refs) > 0 {
				tSheet, tRow, tCol, tExt = raw.refs[0].sheet, raw.refs[0].startRow, raw.refs[0].startCol, raw.refs[0].extLinkIdx
			} else {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
		}
		if tExt > 0 {
			extRng := xlsxCellRange{sheet: tSheet, extLinkIdx: tExt, startRow: tRow, startCol: tCol, endRow: tRow, endCol: tCol}
			var extSheetName string
			foundExt := false
			for _, el := range e.externalLinks {
				if el.Index == tExt && tSheet >= 0 && tSheet < len(el.Sheets) {
					extSheetName = el.Sheets[tSheet].Name
					foundExt = true
					break
				}
			}
			if !foundExt {
				return xlsxFormulaErrVal(xlsxErrRef)
			}
			switch infoType {
			case "address", "coord":
				addr := "$" + xlsxColIndexToName(tCol) + "$" + strconv.Itoa(tRow+1)
				return xlsxFormulaStrVal("[" + strconv.Itoa(tExt) + "]" + extSheetName + "!" + addr)
			case "col":
				return xlsxFormulaNumVal(float64(tCol + 1))
			case "row":
				return xlsxFormulaNumVal(float64(tRow + 1))
			case "contents":
				return e.evalRangeCell(extRng, 0, tRow, tCol)
			case "type":
				cv := e.evalRangeCell(extRng, 0, tRow, tCol)
				if cv.kind == xlsxValEmpty {
					return xlsxFormulaStrVal("b")
				}
				if cv.kind == xlsxValStr {
					return xlsxFormulaStrVal("l")
				}
				return xlsxFormulaStrVal("v")
			default:
				return xlsxFormulaErrVal(xlsxErrValue)
			}
		}
		if tSheet < 0 || tSheet >= len(e.sheets) || e.sheets[tSheet] == nil {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		sh := e.sheets[tSheet]
		st := sh.effectiveCellStyle(tRow, tCol)
		switch infoType {
		case "address", "coord":
			addr := "$" + xlsxColIndexToName(tCol) + "$" + strconv.Itoa(tRow+1)
			if tSheet != sheetIdx {
				addr = xlsxQuoteSheetName(sh.Name) + "!" + addr
			}
			return xlsxFormulaStrVal(addr)
		case "col":
			return xlsxFormulaNumVal(float64(tCol + 1))
		case "row":
			return xlsxFormulaNumVal(float64(tRow + 1))
		case "contents":
			return e.evalCell(tSheet, tRow, tCol)
		case "type":
			cv := e.evalCell(tSheet, tRow, tCol)
			if cv.kind == xlsxValEmpty {
				return xlsxFormulaStrVal("b")
			}
			if cv.kind == xlsxValStr {
				return xlsxFormulaStrVal("l")
			}
			return xlsxFormulaStrVal("v")
		case "prefix":
			cv := e.evalCell(tSheet, tRow, tCol)
			if cv.kind != xlsxValStr {
				return xlsxFormulaStrVal("")
			}
			h := ""
			if st != nil {
				h = strings.ToLower(strings.TrimSpace(st.HAlign))
			}
			switch h {
			case "right":
				return xlsxFormulaStrVal(`"`)
			case "center", "centercontinuous":
				return xlsxFormulaStrVal("^")
			case "fill":
				return xlsxFormulaStrVal(`\`)
			default:
				return xlsxFormulaStrVal("'")
			}
		case "width":
			wPt := sh.DefaultColWidth
			if wPt <= 0 {
				wPt = xlsxDefaultColWidthPt
			}
			if cw, ok := sh.ColWidths[tCol]; ok && cw > 0 {
				wPt = cw
			}
			return xlsxFormulaNumVal(math.Round(xlsxColWidthPtToChars(wPt, 0)))
		case "format":
			code := ""
			if st != nil {
				code = st.NumFmt
				if code == "" && st.NumFmtID > 0 {
					code = xlsxBuiltinNumFmts[st.NumFmtID]
				}
			}
			return xlsxFormulaStrVal(xlsxCellFormatCodeForCELL(code))
		case "color":
			code := ""
			if st != nil {
				code = st.NumFmt
				if code == "" && st.NumFmtID > 0 {
					code = xlsxBuiltinNumFmts[st.NumFmtID]
				}
			}
			secs := xlsxSplitFormatSections(code)
			if len(secs) >= 2 {
				_, clr, _, _, _, _, _ := xlsxExtractSectionMeta(secs[1], nil)
				if clr != nil {
					return xlsxFormulaNumVal(1)
				}
			}
			return xlsxFormulaNumVal(0)
		case "parentheses":
			code := ""
			if st != nil {
				code = st.NumFmt
				if code == "" && st.NumFmtID > 0 {
					code = xlsxBuiltinNumFmts[st.NumFmtID]
				}
			}
			secs := xlsxSplitFormatSections(code)
			if len(secs) >= 1 && strings.Contains(secs[0], "(") {
				return xlsxFormulaNumVal(1)
			}
			return xlsxFormulaNumVal(0)
		case "protect":
			if st != nil && st.Locked != nil && !*st.Locked {
				return xlsxFormulaNumVal(0)
			}
			return xlsxFormulaNumVal(1)
		case "filename":
			return xlsxFormulaStrVal("[Workbook]" + sh.Name)
		default:
			return xlsxFormulaErrVal(xlsxErrValue)
		}
	case "ISFORMULA", "FORMULATEXT":
		raw := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if raw.kind == xlsxValErr {
			return raw
		}
		if raw.kind != xlsxValRef || raw.ref.extLinkIdx > 0 || raw.ref.sheet < 0 || raw.ref.sheet >= len(e.sheets) || e.sheets[raw.ref.sheet] == nil {
			if fn == "ISFORMULA" {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		c := e.sheets[raw.ref.sheet].Cell(raw.ref.startRow, raw.ref.startCol)
		fText, hasF := e.resolveCellFormulaText(raw.ref.sheet, raw.ref.startRow, raw.ref.startCol, c)
		if fn == "ISFORMULA" {
			return xlsxFormulaBoolVal(hasF)
		}
		if !hasF {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		if strings.HasPrefix(fText, "=") {
			return xlsxFormulaStrVal(fText)
		}
		return xlsxFormulaStrVal("=" + fText)
	}
	v := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	switch fn {
	case "ISBLANK":
		return xlsxFormulaBoolVal(v.kind == xlsxValEmpty)
	case "ISNUMBER":
		return xlsxFormulaBoolVal(v.kind == xlsxValNum)
	case "ISTEXT":
		return xlsxFormulaBoolVal(v.kind == xlsxValStr)
	case "ISNONTEXT":
		return xlsxFormulaBoolVal(v.kind != xlsxValStr)
	case "ISERROR":
		return xlsxFormulaBoolVal(v.kind == xlsxValErr)
	case "ISERR":
		return xlsxFormulaBoolVal(v.kind == xlsxValErr && v.str != xlsxErrNA)
	case "ISNA":
		return xlsxFormulaBoolVal(v.kind == xlsxValErr && v.str == xlsxErrNA)
	case "ISLOGICAL":
		return xlsxFormulaBoolVal(v.kind == xlsxValBool)
	case "ISODD", "ISEVEN":
		if v.kind == xlsxValErr {
			return v
		}
		if v.kind == xlsxValBool {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		n, ec := xlsxValToNumber(v)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		isEven := math.Mod(math.Trunc(n), 2.0) == 0
		if fn == "ISEVEN" {
			return xlsxFormulaBoolVal(isEven)
		}
		return xlsxFormulaBoolVal(!isEven)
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
			m := (te.Year()-ts.Year())*12 + int(te.Month()) - int(ts.Month())
			if te.Day() < ts.Day() {
				m--
			}
			if m < 0 {
				m = 0
			}
			totalM := (ts.Year()*12 + int(ts.Month()) - 1) + m
			ay := totalM / 12
			am := time.Month(totalM%12 + 1)
			aDay := min(ts.Day(), xlsxDaysInMonth(ay, am))
			anchor := time.Date(ay, am, aDay, 0, 0, 0, 0, time.UTC)
			d := math.Round(te.Sub(anchor).Hours() / 24.0)
			if d < 0 {
				d = 0
			}
			return xlsxFormulaNumVal(d)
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
		if e.checkAbort(nil) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sFloor := math.Floor(sF)
		eFloor := math.Floor(eF)
		if math.IsNaN(sFloor) || math.IsInf(sFloor, 0) || math.IsNaN(eFloor) || math.IsInf(eFloor, 0) || math.Abs(sFloor) > 1e12 || math.Abs(eFloor) > 1e12 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		sDay := int(sFloor)
		eDay := int(eFloor)
		sign := 1
		if sDay > eDay {
			sDay, eDay = eDay, sDay
			sign = -1
		}
		workPerWeek := 0
		for _, isOff := range mask {
			if !isOff {
				workPerWeek++
			}
		}
		totalDays := eDay - sDay + 1
		fullWeeks := totalDays / 7
		remDays := totalDays % 7
		cnt := fullWeeks * workPerWeek
		for d := sDay + fullWeeks*7; d < sDay+fullWeeks*7+remDays; d++ {
			_, _, _, wd, _, _, _ := xlsxSerialDateParts(float64(d), e.date1904)
			if !mask[wd] {
				cnt++
			}
		}
		hChecked := 0
		for hd := range hols {
			if hChecked&1023 == 0 && e.checkAbort(nil) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			hChecked++
			if hd >= sDay && hd <= eDay {
				_, _, _, wd, _, _, _ := xlsxSerialDateParts(float64(hd), e.date1904)
				if !mask[wd] {
					cnt--
				}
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
		if e.checkAbort(nil) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sFloor := math.Floor(sF)
		daysTrunc := math.Trunc(daysF)
		if math.IsNaN(sFloor) || math.IsInf(sFloor, 0) || math.IsNaN(daysTrunc) || math.IsInf(daysTrunc, 0) || math.Abs(sFloor) > 1e12 || math.Abs(daysTrunc) > 1e9 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		hasWorkday := false
		for _, isOff := range mask {
			if !isOff {
				hasWorkday = true
				break
			}
		}
		if !hasWorkday {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		cur := int(sFloor)
		rem := int(daysTrunc)
		if rem == 0 {
			return xlsxFormulaNumVal(float64(cur))
		}
		step := 1
		if rem < 0 {
			step = -1
			rem = -rem
		}
		iterCnt := 0
		for rem > 0 {
			if iterCnt&1023 == 0 && e.checkAbort(nil) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			iterCnt++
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

// fnFinancial 实现PMT、PPMT、IPMT、PV、FV、NPV、XNPV、IRR、XIRR、RATE、NPER、SLN、SYD、DDB、MIRR、EFFECT、NOMINAL、CUMIPMT、CUMPRINC、PRICE、YIELD与VDB全部22个高精度财务函数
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
		ipmt := xlsxCalcIPMT(rate, per, nper, pv, fv, tp)
		if fn == "IPMT" {
			return xlsxFormulaNumVal(ipmt)
		}
		return xlsxFormulaNumVal(pmt - ipmt)
	case "TEXTBEFORE", "TEXTAFTER":
		if len(args) < 2 {
			return e.evalFunctionScalar(fn, args, sheetIdx, curRow, curCol)
		}
		argVals := make([]xlsxFormulaValue, len(args))
		hasMultiBroadcast := false
		for i, a := range args {
			v := e.evalExpr(a, sheetIdx, curRow, curCol)
			if i != 1 && e.implicitMode && v.kind == xlsxValRef && e.isMultiElementValue(v) {
				iv, hit := e.applyImplicitIntersectionWithHit(v, curRow, curCol)
				if !hit {
					e.implicitMissed = true
				}
				v = iv
			}
			argVals[i] = v
			if i != 1 && e.isMultiElementValue(argVals[i]) {
				hasMultiBroadcast = true
			}
		}
		if !hasMultiBroadcast {
			litNodes := make([]xlsxExpr, len(argVals))
			litExprs := make([]*xlsxExpr, len(argVals))
			for i := range argVals {
				litNodes[i] = xlsxExpr{kind: xlsxExprLit, litVal: &argVals[i]}
				litExprs[i] = &litNodes[i]
			}
			return e.evalFunctionScalar(fn, litExprs, sheetIdx, curRow, curCol)
		}
		mats := make([][][]xlsxFormulaValue, len(argVals))
		outR, outC := 1, 1
		for i, v := range argVals {
			if i == 1 {
				continue
			}
			m, ec := e.expandToMatrix(v)
			if ec != "" {
				m = [][]xlsxFormulaValue{{xlsxFormulaErrVal(ec)}}
			}
			if len(m) == 0 || len(m[0]) == 0 {
				m = [][]xlsxFormulaValue{{{kind: xlsxValEmpty}}}
			}
			mats[i] = m
			if len(m) > outR {
				outR = len(m)
			}
			if len(m[0]) > outC {
				outC = len(m[0])
			}
		}
		litNodes := make([]xlsxExpr, len(argVals))
		litExprs := make([]*xlsxExpr, len(argVals))
		for i := range argVals {
			litNodes[i].kind = xlsxExprLit
			litExprs[i] = &litNodes[i]
		}
		litExprs[1].litVal = &argVals[1]
		out := make([][]xlsxFormulaValue, outR)
		for r := 0; r < outR; r++ {
			row := make([]xlsxFormulaValue, outC)
			for c := 0; c < outC; c++ {
				oob := false
				for i, m := range mats {
					if i == 1 {
						continue
					}
					rr, cc := r, c
					if len(m) == 1 {
						rr = 0
					}
					if len(m[0]) == 1 {
						cc = 0
					}
					if rr >= len(m) || cc >= len(m[0]) {
						oob = true
						break
					}
					litExprs[i].litVal = &m[rr][cc]
				}
				if oob {
					row[c] = xlsxFormulaErrVal(xlsxErrNA)
					continue
				}
				row[c] = e.evalFunctionScalar(fn, litExprs, sheetIdx, curRow, curCol)
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "REGEXEXTRACT":
		if len(args) >= 3 && args[2] != nil && !args[2].isEmptyLit() {
			rmVal := e.evalExpr(args[2], sheetIdx, curRow, curCol)
			if !e.isMultiElementValue(rmVal) {
				scRM := e.derefScalar(rmVal)
				if scRM.kind == xlsxValErr {
					return scRM
				}
				if scRM.kind != xlsxValEmpty {
					if rmF, ec := xlsxValToNumber(scRM); ec == "" && int(math.Trunc(rmF)) != 0 {
						return e.evalFunctionScalar(fn, args, sheetIdx, curRow, curCol)
					}
				}
			}
		}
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
			if next > -1.0 && math.Abs(next-r) < 1e-12 {
				if fnv, _ := evalF(next); math.Abs(fnv) < 1e-7 {
					return xlsxFormulaNumVal(next)
				}
				break
			}
			r = next
		}
		grid := []float64{-0.999, -0.99, -0.9, -0.5, -0.2, 0.0, 0.1, 0.5, 1.0, 2.0, 5.0, 10.0, 50.0, 100.0, 1000.0}
		lo, hi := 0.0, 0.0
		fLo := 0.0
		foundBracket := false
		prevX := grid[0]
		prevF, _ := evalF(prevX)
		if math.Abs(prevF) < 1e-10 {
			return xlsxFormulaNumVal(prevX)
		}
		for _, gx := range grid[1:] {
			gf, _ := evalF(gx)
			if math.Abs(gf) < 1e-10 {
				return xlsxFormulaNumVal(gx)
			}
			if !math.IsNaN(prevF) && !math.IsInf(prevF, 0) && !math.IsNaN(gf) && !math.IsInf(gf, 0) && ((prevF > 0 && gf < 0) || (prevF < 0 && gf > 0)) {
				lo, hi, fLo, foundBracket = prevX, gx, prevF, true
				break
			}
			prevX, prevF = gx, gf
		}
		if !foundBracket {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		for iter := 0; iter < 200; iter++ {
			mid := (lo + hi) * 0.5
			fMid, _ := evalF(mid)
			if math.Abs(fMid) < 1e-10 || hi-lo < 1e-12 {
				if math.Abs(fMid) < 1e-6 {
					return xlsxFormulaNumVal(mid)
				}
				return xlsxFormulaErrVal(xlsxErrNum)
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
			if next > -1.0 && math.Abs(next-r) < 1e-12 {
				if fnv, _ := evalF(next); math.Abs(fnv) < 1e-6 {
					return xlsxFormulaNumVal(next)
				}
				break
			}
			r = next
		}
		grid := []float64{-0.999, -0.99, -0.9, -0.5, -0.2, 0.0, 0.1, 0.5, 1.0, 2.0, 5.0, 10.0, 50.0, 100.0, 1000.0}
		lo, hi := 0.0, 0.0
		fLo := 0.0
		foundBracket := false
		prevX := grid[0]
		prevF, _ := evalF(prevX)
		if math.Abs(prevF) < 1e-10 {
			return xlsxFormulaNumVal(prevX)
		}
		for _, gx := range grid[1:] {
			gf, _ := evalF(gx)
			if math.Abs(gf) < 1e-10 {
				return xlsxFormulaNumVal(gx)
			}
			if !math.IsNaN(prevF) && !math.IsInf(prevF, 0) && !math.IsNaN(gf) && !math.IsInf(gf, 0) && ((prevF > 0 && gf < 0) || (prevF < 0 && gf > 0)) {
				lo, hi, fLo, foundBracket = prevX, gx, prevF, true
				break
			}
			prevX, prevF = gx, gf
		}
		if !foundBracket {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		for iter := 0; iter < 200; iter++ {
			mid := (lo + hi) * 0.5
			fMid, _ := evalF(mid)
			if math.Abs(fMid) < 1e-10 || hi-lo < 1e-12 {
				if math.Abs(fMid) < 1e-6 {
					return xlsxFormulaNumVal(mid)
				}
				return xlsxFormulaErrVal(xlsxErrNum)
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
	case "MIRR":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		vals, ec1 := collectSeries(args[0])
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		finRate, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		reinvRate, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		n := len(vals)
		if n < 2 || finRate == -1 || reinvRate == -1 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		fvPos, pvNeg := 0.0, 0.0
		hasPos, hasNeg := false, false
		for i, v := range vals {
			if v > 0 {
				hasPos = true
				fvPos += v * math.Pow(1.0+reinvRate, float64(n-1-i))
			} else if v < 0 {
				hasNeg = true
				pvNeg += v / math.Pow(1.0+finRate, float64(i))
			}
		}
		if !hasPos || !hasNeg || pvNeg == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(math.Pow(-fvPos/pvNeg, 1.0/float64(n-1)) - 1.0)
	case "EFFECT":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nom, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		npF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		npery := math.Trunc(npF)
		if nom <= 0 || npery < 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Pow(1.0+nom/npery, npery) - 1.0)
	case "NOMINAL":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		eff, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		npF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		npery := math.Trunc(npF)
		if eff <= 0 || npery < 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(npery * (math.Pow(1.0+eff, 1.0/npery) - 1.0))
	case "CUMIPMT", "CUMPRINC":
		if len(args) < 6 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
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
		spF, ec4 := numArg(3)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		epF, ec5 := numArg(4)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		tpF, ec6 := numArg(5)
		if ec6 != "" {
			return xlsxFormulaErrVal(ec6)
		}
		tp := int(math.Trunc(tpF))
		sp := int(math.Trunc(spF))
		ep := int(math.Trunc(epF))
		if rate <= 0 || nper <= 0 || pv <= 0 || sp < 1 || ep < 1 || sp > ep || float64(ep) > nper || (tp != 0 && tp != 1) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		pmt := xlsxCalcPMT(rate, nper, pv, 0, tp)
		sum := 0.0
		for p := sp; p <= ep; p++ {
			ip := xlsxCalcIPMT(rate, float64(p), nper, pv, 0, tp)
			if fn == "CUMIPMT" {
				sum += ip
			} else {
				sum += pmt - ip
			}
		}
		return xlsxFormulaNumVal(sum)
	case "PRICE", "YIELD":
		if len(args) < 6 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		settle, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		mat, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		rate, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		arg3, ec4 := numArg(3)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		redemp, ec5 := numArg(4)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		freqF, ec6 := numArg(5)
		if ec6 != "" {
			return xlsxFormulaErrVal(ec6)
		}
		basisF, ec7 := optNum(6, 0)
		if ec7 != "" {
			return xlsxFormulaErrVal(ec7)
		}
		freq := int(math.Trunc(freqF))
		basis := int(math.Trunc(basisF))
		_, _, n, eDays, aDays, dsc, ok := xlsxCouponSchedule(settle, mat, freq, basis, e.date1904)
		if !ok || rate < 0 || redemp <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if fn == "PRICE" {
			if arg3 < 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(xlsxCalcBondPrice(n, dsc, eDays, aDays, rate, arg3, redemp, freq))
		}
		pr := arg3
		if pr <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if n == 1 {
			ff := float64(freq)
			num := redemp/100.0 + rate/ff
			den := pr/100.0 + (aDays/eDays)*(rate/ff)
			if den <= 0 || dsc <= 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(((num / den) - 1.0) * ff * (eDays / dsc))
		}
		y := rate
		if y <= 0 {
			y = 0.05
		}
		evalF := func(yld float64) float64 {
			return xlsxCalcBondPrice(n, dsc, eDays, aDays, rate, yld, redemp, freq) - pr
		}
		for iter := 0; iter < 100; iter++ {
			f := evalF(y)
			if math.Abs(f) < 1e-11 {
				return xlsxFormulaNumVal(y)
			}
			eps := 1e-7
			df := (evalF(y+eps) - evalF(y-eps)) / (2.0 * eps)
			if math.Abs(df) < 1e-15 {
				break
			}
			next := y - f/df
			if next <= -float64(freq)+1e-6 {
				next = (y - float64(freq) + 1e-4) * 0.5
			}
			if math.Abs(next-y) < 1e-12 {
				return xlsxFormulaNumVal(next)
			}
			y = next
		}
		lo, hi := -float64(freq)+1e-4, 10.0
		fLo, fHi := evalF(lo), evalF(hi)
		if fLo*fHi > 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		for iter := 0; iter < 100; iter++ {
			mid := 0.5 * (lo + hi)
			fMid := evalF(mid)
			if math.Abs(fMid) < 1e-11 || hi-lo < 1e-12 {
				return xlsxFormulaNumVal(mid)
			}
			if fLo*fMid <= 0 {
				hi = mid
			} else {
				lo = mid
				fLo = fMid
			}
		}
		return xlsxFormulaNumVal(0.5 * (lo + hi))
	case "VDB":
		if len(args) < 5 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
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
		startP, ec4 := numArg(3)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		endP, ec5 := numArg(4)
		if ec5 != "" {
			return xlsxFormulaErrVal(ec5)
		}
		factor, ec6 := optNum(5, 2)
		if ec6 != "" {
			return xlsxFormulaErrVal(ec6)
		}
		noSwitch := false
		if len(args) >= 7 {
			nsV := e.derefScalar(e.evalExpr(args[6], sheetIdx, curRow, curCol))
			if nsV.kind == xlsxValErr {
				return nsV
			}
			if nsV.kind != xlsxValEmpty {
				b, bec := xlsxValToBool(nsV)
				if bec != "" {
					return xlsxFormulaErrVal(bec)
				}
				noSwitch = b
			}
		}
		if cost < 0 || salvage < 0 || life <= 0 || startP < 0 || endP < startP || endP > life || factor <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if startP == endP {
			return xlsxFormulaNumVal(0)
		}
		rate := math.Min(factor/life, 1.0)
		book := cost
		switched := false
		slnPer := 0.0
		total := 0.0
		maxP := int(math.Ceil(endP))
		for p := 1; p <= maxP; p++ {
			var step float64
			if switched {
				step = slnPer
			} else {
				ddbStep := book * rate
				if book-ddbStep < salvage {
					ddbStep = math.Max(0, book-salvage)
				}
				remLife := life - float64(p-1)
				slnStep := 0.0
				if remLife > 0 {
					slnStep = math.Max(0, (book-salvage)/remLife)
				}
				if !noSwitch && slnStep > ddbStep {
					switched = true
					slnPer = slnStep
					step = slnStep
				} else {
					step = ddbStep
				}
			}
			if book-step < salvage {
				step = math.Max(0, book-salvage)
			}
			ov := math.Min(float64(p), endP) - math.Max(float64(p-1), startP)
			if ov > 0 {
				total += step * ov
			}
			book -= step
		}
		return xlsxFormulaNumVal(total)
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
		skipNested := opt <= 3
		skipHidden := opt == 1 || opt == 3 || opt == 5 || opt == 7
		skipErrors := opt == 2 || opt == 3 || opt == 6 || opt == 7
		if fnNum == 3 {
			return e.fnCountAFiltered(args[2:], sheetIdx, curRow, curCol, skipHidden, skipHidden, skipErrors, skipNested, skipNested)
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
		nums, nec := e.collectNumbersFiltered(dataArgs, sheetIdx, curRow, curCol, skipHidden, skipHidden, skipErrors || fnNum == 2, skipNested, skipNested)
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
	case "AVERAGEA", "MAXA", "MINA":
		var vals []float64
		for _, arg := range args {
			raw := e.evalExpr(arg, sheetIdx, curRow, curCol)
			if raw.kind == xlsxValErr {
				return raw
			}
			if raw.kind == xlsxValRef || raw.kind == xlsxValRefList || raw.kind == xlsxValArray {
				pushItem := func(cv xlsxFormulaValue) string {
					switch cv.kind {
					case xlsxValErr:
						return cv.str
					case xlsxValEmpty:
					case xlsxValNum:
						vals = append(vals, cv.num)
					case xlsxValBool:
						if cv.bval {
							vals = append(vals, 1)
						} else {
							vals = append(vals, 0)
						}
					case xlsxValStr:
						vals = append(vals, 0)
					}
					return ""
				}
				if raw.kind == xlsxValRefList {
					for _, rng := range raw.refs {
						mat, ec := e.expandToMatrix(xlsxFormulaValue{kind: xlsxValRef, ref: rng})
						if ec != "" {
							return xlsxFormulaErrVal(ec)
						}
						for _, row := range mat {
							for _, cv := range row {
								if ec2 := pushItem(cv); ec2 != "" {
									return xlsxFormulaErrVal(ec2)
								}
							}
						}
					}
				} else {
					mat, ec := e.expandToMatrix(raw)
					if ec != "" {
						return xlsxFormulaErrVal(ec)
					}
					for _, row := range mat {
						for _, cv := range row {
							if ec2 := pushItem(cv); ec2 != "" {
								return xlsxFormulaErrVal(ec2)
							}
						}
					}
				}
				continue
			}
			if raw.kind == xlsxValEmpty {
				continue
			}
			n, ec := xlsxValToNumber(raw)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			vals = append(vals, n)
		}
		if len(vals) == 0 {
			if fn == "AVERAGEA" {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(0)
		}
		if fn == "AVERAGEA" {
			sum := 0.0
			for _, x := range vals {
				sum += x
			}
			return xlsxFormulaNumVal(sum / float64(len(vals)))
		}
		best := vals[0]
		for _, x := range vals[1:] {
			if (fn == "MAXA" && x > best) || (fn == "MINA" && x < best) {
				best = x
			}
		}
		return xlsxFormulaNumVal(best)
	case "GEOMEAN", "HARMEAN":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if len(nums) == 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		sum := 0.0
		for _, x := range nums {
			if x <= 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			if fn == "GEOMEAN" {
				sum += math.Log(x)
			} else {
				sum += 1.0 / x
			}
		}
		if fn == "GEOMEAN" {
			return xlsxFormulaNumVal(math.Exp(sum / float64(len(nums))))
		}
		return xlsxFormulaNumVal(float64(len(nums)) / sum)
	case "TRIMMEAN":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nums, ec1 := e.collectNumbers(args[0:1], sheetIdx, curRow, curCol, false)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		pct, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if len(nums) == 0 || pct < 0 || pct >= 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		sort.Float64s(nums)
		trimTotal := int(math.Floor(float64(len(nums)) * pct))
		trimEach := trimTotal / 2
		kept := nums[trimEach : len(nums)-trimEach]
		if len(kept) == 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		sum := 0.0
		for _, x := range kept {
			sum += x
		}
		return xlsxFormulaNumVal(sum / float64(len(kept)))
	case "PERCENTRANK", "PERCENTRANK.INC", "PERCENTRANK.EXC":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nums, ec1 := e.collectNumbers(args[0:1], sheetIdx, curRow, curCol, false)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		x, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		sig := 3
		if len(args) >= 3 {
			sv := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			if sv.kind == xlsxValErr {
				return sv
			}
			if sv.kind != xlsxValEmpty {
				sf, ec3 := xlsxValToNumber(sv)
				if ec3 != "" {
					return xlsxFormulaErrVal(ec3)
				}
				sig = int(math.Trunc(sf))
			}
		}
		if sig < 1 || len(nums) == 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		sort.Float64s(nums)
		n := len(nums)
		if x < nums[0] || x > nums[n-1] {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		exc := fn == "PERCENTRANK.EXC"
		var rank float64
		if n == 1 {
			if exc {
				rank = 0.5
			} else {
				rank = 1.0
			}
		} else {
			matched := -1
			for i := 0; i < n; i++ {
				if xlsxCompareFloatExcel(nums[i], x) == 0 {
					matched = i
					break
				}
			}
			if matched >= 0 {
				if exc {
					rank = float64(matched+1) / float64(n+1)
				} else {
					rank = float64(matched) / float64(n-1)
				}
			} else {
				lo := 0
				for i := 0; i+1 < n; i++ {
					if nums[i] < x && x < nums[i+1] {
						lo = i
						break
					}
				}
				frac := (x - nums[lo]) / (nums[lo+1] - nums[lo])
				if exc {
					rank = (float64(lo+1) + frac) / float64(n+1)
				} else {
					rank = (float64(lo) + frac) / float64(n-1)
				}
			}
		}
		p10 := math.Pow10(sig)
		return xlsxFormulaNumVal(math.Floor(rank*p10+1e-12) / p10)
	case "FREQUENCY":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		data, ec1 := e.collectNumbers(args[0:1], sheetIdx, curRow, curCol, false)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		bins, ec2 := e.collectNumbers(args[1:2], sheetIdx, curRow, curCol, false)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		m := len(bins)
		type binItem struct {
			val float64
			idx int
		}
		ordered := make([]binItem, m)
		for i, b := range bins {
			ordered[i] = binItem{val: b, idx: i}
		}
		sort.SliceStable(ordered, func(i, j int) bool {
			return ordered[i].val < ordered[j].val
		})
		counts := make([]int, m+1)
		for _, v := range data {
			placed := false
			for _, bi := range ordered {
				if v <= bi.val {
					counts[bi.idx]++
					placed = true
					break
				}
			}
			if !placed {
				counts[m]++
			}
		}
		out := make([][]xlsxFormulaValue, m+1)
		for i := 0; i <= m; i++ {
			out[i] = []xlsxFormulaValue{xlsxFormulaNumVal(float64(counts[i]))}
		}
		return xlsxMatrixToArrayValue(out)
	case "COVARIANCE.P", "COVARIANCE.S", "COVAR", "PEARSON", "RSQ", "STEYX":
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
		var ys, xs []float64
		for i := range v1 {
			if v1[i].kind == xlsxValErr {
				return v1[i]
			}
			if v2[i].kind == xlsxValErr {
				return v2[i]
			}
			if v1[i].kind == xlsxValNum && v2[i].kind == xlsxValNum {
				ys = append(ys, v1[i].num)
				xs = append(xs, v2[i].num)
			}
		}
		n := len(xs)
		if fn == "COVARIANCE.P" || fn == "COVAR" {
			if n < 1 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
		} else if fn == "STEYX" {
			if n < 3 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
		} else if n < 2 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		mx, my := 0.0, 0.0
		for i := 0; i < n; i++ {
			mx += xs[i]
			my += ys[i]
		}
		mx /= float64(n)
		my /= float64(n)
		var sxy, sxx, syy float64
		for i := 0; i < n; i++ {
			dx := xs[i] - mx
			dy := ys[i] - my
			sxy += dx * dy
			sxx += dx * dx
			syy += dy * dy
		}
		switch fn {
		case "COVARIANCE.P", "COVAR":
			return xlsxFormulaNumVal(sxy / float64(n))
		case "COVARIANCE.S":
			return xlsxFormulaNumVal(sxy / float64(n-1))
		case "PEARSON":
			if sxx == 0 || syy == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(sxy / math.Sqrt(sxx*syy))
		case "RSQ":
			if sxx == 0 || syy == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal((sxy * sxy) / (sxx * syy))
		case "STEYX":
			if sxx == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			resid := syy - (sxy*sxy)/sxx
			if resid < 0 {
				resid = 0
			}
			return xlsxFormulaNumVal(math.Sqrt(resid / float64(n-2)))
		}
	case "LINEST", "TREND", "GROWTH":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mY, ecY := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ecY != "" {
			return xlsxFormulaErrVal(ecY)
		}
		yR, yC := len(mY), 0
		if yR > 0 {
			yC = len(mY[0])
		}
		if yR == 0 || yC == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rowMode := yR == 1 && yC > 1
		var ys []float64
		for r := 0; r < yR; r++ {
			for c := 0; c < yC; c++ {
				if mY[r][c].kind == xlsxValErr {
					return mY[r][c]
				}
				if mY[r][c].kind != xlsxValNum {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				ys = append(ys, mY[r][c].num)
			}
		}
		n := len(ys)
		if fn == "GROWTH" {
			for i := range ys {
				if ys[i] <= 0 {
					return xlsxFormulaErrVal(xlsxErrNum)
				}
				ys[i] = math.Log(ys[i])
			}
		}
		extractX := func(m [][]xlsxFormulaValue) ([][]float64, string) {
			if len(m) == 0 || len(m[0]) == 0 {
				return nil, xlsxErrValue
			}
			if rowMode {
				p := len(m)
				obs := len(m[0])
				res := make([][]float64, obs)
				for i := 0; i < obs; i++ {
					res[i] = make([]float64, p)
					for j := 0; j < p; j++ {
						if m[j][i].kind == xlsxValErr {
							return nil, m[j][i].str
						}
						if m[j][i].kind != xlsxValNum {
							return nil, xlsxErrValue
						}
						res[i][j] = m[j][i].num
					}
				}
				return res, ""
			}
			if yR > 1 && yC > 1 && len(m) == yR && len(m[0]) == yC {
				res := make([][]float64, n)
				idx := 0
				for r := 0; r < yR; r++ {
					for c := 0; c < yC; c++ {
						if m[r][c].kind == xlsxValErr {
							return nil, m[r][c].str
						}
						if m[r][c].kind != xlsxValNum {
							return nil, xlsxErrValue
						}
						res[idx] = []float64{m[r][c].num}
						idx++
					}
				}
				return res, ""
			}
			obs := len(m)
			p := len(m[0])
			res := make([][]float64, obs)
			for i := 0; i < obs; i++ {
				res[i] = make([]float64, p)
				for j := 0; j < p; j++ {
					if m[i][j].kind == xlsxValErr {
						return nil, m[i][j].str
					}
					if m[i][j].kind != xlsxValNum {
						return nil, xlsxErrValue
					}
					res[i][j] = m[i][j].num
				}
			}
			return res, ""
		}
		var xs [][]float64
		hasX := len(args) >= 2 && args[1] != nil && !args[1].isEmptyLit()
		if hasX {
			mX, ecX := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if ecX != "" {
				return xlsxFormulaErrVal(ecX)
			}
			var xec string
			xs, xec = extractX(mX)
			if xec != "" {
				return xlsxFormulaErrVal(xec)
			}
			if len(xs) != n {
				return xlsxFormulaErrVal(xlsxErrRef)
			}
		} else {
			xs = make([][]float64, n)
			for i := 0; i < n; i++ {
				xs[i] = []float64{float64(i + 1)}
			}
		}
		constIdx := 2
		if fn == "TREND" || fn == "GROWTH" {
			constIdx = 3
		}
		withConst := true
		if len(args) > constIdx {
			cv := e.derefScalar(e.evalExpr(args[constIdx], sheetIdx, curRow, curCol))
			if cv.kind == xlsxValErr {
				return cv
			}
			if cv.kind != xlsxValEmpty {
				b, bec := xlsxValToBool(cv)
				if bec != "" {
					return xlsxFormulaErrVal(bec)
				}
				withConst = b
			}
		}
		beta, seOut, stats, sec := xlsxLinestSolve(ys, xs, withConst)
		if sec != "" {
			return xlsxFormulaErrVal(sec)
		}
		if fn == "LINEST" {
			showStats := false
			if len(args) >= 4 {
				sv := e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol))
				if sv.kind == xlsxValErr {
					return sv
				}
				if sv.kind != xlsxValEmpty {
					b, bec := xlsxValToBool(sv)
					if bec != "" {
						return xlsxFormulaErrVal(bec)
					}
					showStats = b
				}
			}
			nCols := len(beta)
			if !showStats {
				row0 := make([]xlsxFormulaValue, nCols)
				for i, b := range beta {
					row0[i] = xlsxFormulaNumVal(b)
				}
				return xlsxMatrixToArrayValue([][]xlsxFormulaValue{row0})
			}
			out := make([][]xlsxFormulaValue, 5)
			for r := 0; r < 5; r++ {
				out[r] = make([]xlsxFormulaValue, nCols)
				for c := 0; c < nCols; c++ {
					out[r][c] = xlsxFormulaErrVal(xlsxErrNA)
				}
			}
			for i, b := range beta {
				out[0][i] = xlsxFormulaNumVal(b)
				if !math.IsNaN(seOut[i]) {
					out[1][i] = xlsxFormulaNumVal(seOut[i])
				}
			}
			out[2][0] = xlsxFormulaNumVal(stats[0])
			if nCols > 1 {
				out[2][1] = xlsxFormulaNumVal(stats[1])
			}
			if !math.IsNaN(stats[2]) {
				out[3][0] = xlsxFormulaNumVal(stats[2])
			}
			if nCols > 1 {
				out[3][1] = xlsxFormulaNumVal(stats[3])
			}
			out[4][0] = xlsxFormulaNumVal(stats[4])
			if nCols > 1 {
				out[4][1] = xlsxFormulaNumVal(stats[5])
			}
			return xlsxMatrixToArrayValue(out)
		}
		newXs := xs
		if len(args) >= 3 && args[2] != nil && !args[2].isEmptyLit() {
			mNew, ecN := e.expandToMatrix(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			if ecN != "" {
				return xlsxFormulaErrVal(ecN)
			}
			var nec string
			newXs, nec = extractX(mNew)
			if nec != "" {
				return xlsxFormulaErrVal(nec)
			}
			if len(newXs) == 0 || len(newXs[0]) != len(xs[0]) {
				return xlsxFormulaErrVal(xlsxErrRef)
			}
		}
		p := len(xs[0])
		b0 := beta[p]
		preds := make([]xlsxFormulaValue, len(newXs))
		for i, row := range newXs {
			val := b0
			for j := 0; j < p; j++ {
				val += beta[p-1-j] * row[j]
			}
			if fn == "GROWTH" {
				val = math.Exp(val)
			}
			preds[i] = xlsxFormulaNumVal(val)
		}
		if rowMode {
			return xlsxMatrixToArrayValue([][]xlsxFormulaValue{preds})
		}
		out := make([][]xlsxFormulaValue, len(preds))
		for i, pv := range preds {
			out[i] = []xlsxFormulaValue{pv}
		}
		return xlsxMatrixToArrayValue(out)
	case "NORM.DIST", "NORMDIST":
		if len(args) < 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		mean, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		sd, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		cum, ec4 := xlsxValToBool(e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol)))
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		if sd <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		z := (x - mean) / sd
		if cum {
			return xlsxFormulaNumVal(xlsxNormCDF(z))
		}
		return xlsxFormulaNumVal(xlsxNormPDF(z) / sd)
	case "NORM.INV", "NORMINV":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		p, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		mean, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		sd, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		if sd <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		z, ok := xlsxNormSInv(p)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(mean + sd*z)
	case "NORM.S.DIST", "NORMSDIST":
		z, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if fn == "NORMSDIST" {
			return xlsxFormulaNumVal(xlsxNormCDF(z))
		}
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		cum, ec2 := xlsxValToBool(e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol)))
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if cum {
			return xlsxFormulaNumVal(xlsxNormCDF(z))
		}
		return xlsxFormulaNumVal(xlsxNormPDF(z))
	case "NORM.S.INV", "NORMSINV":
		p, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		z, ok := xlsxNormSInv(p)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(z)
	case "T.DIST", "T.DIST.2T", "T.DIST.RT", "TDIST":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		dfF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		df := math.Trunc(dfF)
		if df < 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		switch fn {
		case "TDIST":
			if len(args) < 3 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			tailsF, ec3 := numArg(2)
			if ec3 != "" {
				return xlsxFormulaErrVal(ec3)
			}
			tails := int(math.Trunc(tailsF))
			if x < 0 || (tails != 1 && tails != 2) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			if tails == 1 {
				return xlsxFormulaNumVal(1.0 - xlsxTDistCDF(x, df))
			}
			return xlsxFormulaNumVal(xlsxRegIncompleteBeta(df*0.5, 0.5, df/(df+x*x)))
		case "T.DIST":
			if len(args) < 3 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			cum, ec3 := xlsxValToBool(e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol)))
			if ec3 != "" {
				return xlsxFormulaErrVal(ec3)
			}
			if cum {
				return xlsxFormulaNumVal(xlsxTDistCDF(x, df))
			}
			return xlsxFormulaNumVal(xlsxTDistPDF(x, df))
		case "T.DIST.RT":
			return xlsxFormulaNumVal(1.0 - xlsxTDistCDF(x, df))
		case "T.DIST.2T":
			if x < 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(xlsxRegIncompleteBeta(df*0.5, 0.5, df/(df+x*x)))
		}
	case "T.INV", "T.INV.2T", "TINV":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		p, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		dfF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		df := math.Trunc(dfF)
		if fn == "T.INV.2T" || fn == "TINV" {
			if p <= 0 || p > 1 || df < 1 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			if p == 1 {
				return xlsxFormulaNumVal(0)
			}
			res, ok := xlsxTInv(1.0-p*0.5, df)
			if !ok {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(res)
		}
		res, ok := xlsxTInv(p, df)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(res)
	case "CHISQ.DIST", "CHISQ.DIST.RT", "CHIDIST":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		dfF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		df := math.Trunc(dfF)
		if x < 0 || df < 1 || df > 1e10 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if fn == "CHISQ.DIST.RT" || fn == "CHIDIST" {
			_, q := xlsxRegIncompleteGammaPQ(df*0.5, x*0.5)
			return xlsxFormulaNumVal(q)
		}
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		cum, ec3 := xlsxValToBool(e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol)))
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		if cum {
			p, _ := xlsxRegIncompleteGammaPQ(df*0.5, x*0.5)
			return xlsxFormulaNumVal(p)
		}
		return xlsxFormulaNumVal(xlsxChisqPDF(x, df))
	case "CHISQ.INV", "CHISQ.INV.RT", "CHIINV":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		p, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		dfF, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		df := math.Trunc(dfF)
		if fn == "CHISQ.INV.RT" || fn == "CHIINV" {
			if p <= 0 || p > 1 || df < 1 || df > 1e10 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			if p == 1 {
				return xlsxFormulaNumVal(0)
			}
			res, ok := xlsxChisqInv(1.0-p, df)
			if !ok {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(res)
		}
		res, ok := xlsxChisqInv(p, df)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(res)
	case "BINOM.DIST", "BINOMDIST":
		if len(args) < 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		kf, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		nf, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		p, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		cum, ec4 := xlsxValToBool(e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol)))
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		k := math.Trunc(kf)
		n := math.Trunc(nf)
		if k < 0 || n < 0 || k > n || p < 0 || p > 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if cum {
			if k >= n {
				return xlsxFormulaNumVal(1)
			}
			if p == 0 {
				return xlsxFormulaNumVal(1)
			}
			if p == 1 {
				return xlsxFormulaNumVal(0)
			}
			return xlsxFormulaNumVal(xlsxRegIncompleteBeta(n-k, k+1.0, 1.0-p))
		}
		if p == 0 {
			if k == 0 {
				return xlsxFormulaNumVal(1)
			}
			return xlsxFormulaNumVal(0)
		}
		if p == 1 {
			if k == n {
				return xlsxFormulaNumVal(1)
			}
			return xlsxFormulaNumVal(0)
		}
		ln, _ := math.Lgamma(n + 1.0)
		lk, _ := math.Lgamma(k + 1.0)
		lnk, _ := math.Lgamma(n - k + 1.0)
		return xlsxFormulaNumVal(math.Exp(ln - lk - lnk + k*math.Log(p) + (n-k)*math.Log(1.0-p)))
	case "POISSON.DIST", "POISSON":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		xf, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		mean, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		cum, ec3 := xlsxValToBool(e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol)))
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		k := math.Trunc(xf)
		if k < 0 || mean < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if mean == 0 {
			if cum || k == 0 {
				return xlsxFormulaNumVal(1)
			}
			return xlsxFormulaNumVal(0)
		}
		if cum {
			_, q := xlsxRegIncompleteGammaPQ(k+1.0, mean)
			return xlsxFormulaNumVal(q)
		}
		lk, _ := math.Lgamma(k + 1.0)
		return xlsxFormulaNumVal(math.Exp(-mean + k*math.Log(mean) - lk))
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
		if val.kind == xlsxValLambda && val.lambdaEnv != nil {
			isDirectLambda := args[i+1] != nil && args[i+1].kind == xlsxExprCall && xlsxNormalizeFuncName(args[i+1].name) == "LAMBDA"
			_, alreadyCaptured := val.lambdaEnv[varName]
			if isDirectLambda || !alreadyCaptured {
				cloned := make(map[string]xlsxFormulaValue, len(val.lambdaEnv)+1)
				for k, v := range val.lambdaEnv {
					cloned[k] = v
				}
				val.lambdaEnv = cloned
				cloned[varName] = val
			}
		}
		scope[varName] = val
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
		kind:           xlsxValLambda,
		lambdaParams:   params,
		lambdaBody:     args[len(args)-1],
		lambdaEnv:      captured,
		lambdaRowDelta: e.refRowDelta,
		lambdaColDelta: e.refColDelta,
	}
}

// invokeLambda 在绑定参数与闭包环境的新作用域帧中调用LAMBDA闭包
// 入参: fnVal 待调用LAMBDA闭包值, argExprs 实参AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 闭包调用返回值
func (e *xlsxFormulaEval) invokeLambda(fnVal xlsxFormulaValue, argExprs []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if e.depth >= xlsxMaxEvalDepth {
		return xlsxFormulaErrVal(xlsxErrCalc)
	}
	if len(argExprs) > len(fnVal.lambdaParams) {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	frame := make(map[string]xlsxFormulaValue, len(fnVal.lambdaEnv)+len(fnVal.lambdaParams))
	for k, v := range fnVal.lambdaEnv {
		frame[k] = v
	}
	for i, pName := range fnVal.lambdaParams {
		if i < len(argExprs) {
			frame[pName] = e.evalExpr(argExprs[i], sheetIdx, curRow, curCol)
		} else {
			frame[pName] = xlsxFormulaValue{kind: xlsxValEmpty, omitted: true}
		}
	}
	e.depth++
	prevDR, prevDC := e.refRowDelta, e.refColDelta
	e.refRowDelta, e.refColDelta = fnVal.lambdaRowDelta, fnVal.lambdaColDelta
	e.envStack = append(e.envStack, frame)
	res := e.evalExpr(fnVal.lambdaBody, sheetIdx, curRow, curCol)
	e.envStack = e.envStack[:len(e.envStack)-1]
	e.refRowDelta, e.refColDelta = prevDR, prevDC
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
	prevDR, prevDC := e.refRowDelta, e.refColDelta
	e.refRowDelta, e.refColDelta = fnVal.lambdaRowDelta, fnVal.lambdaColDelta
	e.envStack = append(e.envStack, frame)
	res := e.evalExpr(fnVal.lambdaBody, sheetIdx, curRow, curCol)
	e.envStack = e.envStack[:len(e.envStack)-1]
	e.refRowDelta, e.refColDelta = prevDR, prevDC
	e.depth--
	return res
}

// fnLambdaHelper 实现Office365高阶函数MAP、REDUCE、SCAN、BYROW、BYCOL与MAKEARRAY（支持Eta-reduced Lambda与REDUCE数组累加）
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 高阶函数求值结果
func (e *xlsxFormulaEval) fnLambdaHelper(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	switch fn {
	case "MAP":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		lam := e.resolveLambdaArg(args[len(args)-1], len(args)-1, sheetIdx, curRow, curCol)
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
		if nR < 1 || nC < 1 || nR > xlsxMaxArrayCells/nC {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		out := make([][]xlsxFormulaValue, nR)
		callArgs := make([]xlsxFormulaValue, len(mats))
		frame := e.newLambdaFrame(lam)
		stepCnt := 0
		for r := 0; r < nR; r++ {
			row := make([]xlsxFormulaValue, nC)
			for c := 0; c < nC; c++ {
				if stepCnt&255 == 0 && e.checkAbort(nil) {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				stepCnt++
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
				if e.abortErr != nil {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	case "REDUCE", "SCAN":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rawInit := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		var acc xlsxFormulaValue
		if fn == "REDUCE" {
			acc = e.derefReduceValue(rawInit)
		} else {
			acc = e.derefScalar(rawInit)
		}
		mat, ec := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		lam := e.resolveLambdaArg(args[2], 2, sheetIdx, curRow, curCol)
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
					acc = e.derefReduceValue(e.invokeLambdaValues(lam, frame, callArgs[:], sheetIdx, curRow, curCol))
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
		lam := e.resolveLambdaArg(args[1], 1, sheetIdx, curRow, curCol)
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
		lam := e.resolveLambdaArg(args[1], 1, sheetIdx, curRow, curCol)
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
		lam := e.resolveLambdaArg(args[2], 2, sheetIdx, curRow, curCol)
		if lam.kind == xlsxValErr {
			return lam
		}
		nR, nC, dimsOK := xlsxSafeMatrixDims(rF, cF, xlsxMaxArrayCells)
		if lam.kind != xlsxValLambda || len(lam.lambdaParams) != 2 || !dimsOK {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		out := make([][]xlsxFormulaValue, nR)
		var callArgs [2]xlsxFormulaValue
		frame := e.newLambdaFrame(lam)
		stepCnt := 0
		for r := 0; r < nR; r++ {
			row := make([]xlsxFormulaValue, nC)
			callArgs[0] = xlsxFormulaNumVal(float64(r + 1))
			for c := 0; c < nC; c++ {
				if stepCnt&255 == 0 && e.checkAbort(nil) {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				stepCnt++
				callArgs[1] = xlsxFormulaNumVal(float64(c + 1))
				row[c] = e.derefScalar(e.invokeLambdaValues(lam, frame, callArgs[:], sheetIdx, curRow, curCol))
				if e.abortErr != nil {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
			}
			out[r] = row
		}
		return xlsxMatrixToArrayValue(out)
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnExternalData 通过纯只读FormulaResolver回调求值WEBSERVICE与STOCKHISTORY外部数据函数（不内置任何网络请求）
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 回调返回结果或标准错误值
func (e *xlsxFormulaEval) fnExternalData(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	switch fn {
	case "WEBSERVICE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		uv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if uv.kind == xlsxValErr {
			return uv
		}
		rawURL := strings.TrimSpace(xlsxValToString(uv))
		if rawURL == "" || e.resolver == nil {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		resp, err := e.resolver.ResolveWebService(e.evalCtx(), rawURL)
		if e.checkAbort(err) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if err != nil {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		return xlsxFormulaStrVal(resp)
	case "STOCKHISTORY":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if sv.kind == xlsxValErr {
			return sv
		}
		stock := strings.TrimSpace(xlsxValToString(sv))
		if stock == "" {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		parseDateVal := func(v xlsxFormulaValue) (time.Time, string) {
			if v.kind == xlsxValErr {
				return time.Time{}, v.str
			}
			if v.kind == xlsxValNum {
				return xlsxSerialToTime(math.Floor(v.num), e.date1904), ""
			}
			if v.kind == xlsxValStr {
				if ser, ok := xlsxParseDateText(v.str, e.date1904); ok {
					return xlsxSerialToTime(math.Floor(ser), e.date1904), ""
				}
			}
			n, ec := xlsxValToNumber(v)
			if ec != "" {
				return time.Time{}, ec
			}
			return xlsxSerialToTime(math.Floor(n), e.date1904), ""
		}
		startTime, ecStart := parseDateVal(e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol)))
		if ecStart != "" {
			return xlsxFormulaErrVal(ecStart)
		}
		req := StockHistoryRequest{
			Stock:     stock,
			StartDate: startTime,
			Headers:   1,
		}
		if len(args) >= 3 && args[2] != nil && !args[2].isEmptyLit() {
			ev := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			if ev.kind != xlsxValEmpty {
				endTime, ecEnd := parseDateVal(ev)
				if ecEnd != "" {
					return xlsxFormulaErrVal(ecEnd)
				}
				if endTime.Before(startTime) {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				req.EndDate = endTime
				req.HasEndDate = true
			}
		}
		if len(args) >= 4 && args[3] != nil && !args[3].isEmptyLit() {
			iv := e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol))
			if iv.kind != xlsxValEmpty {
				n, ec := xlsxValToNumber(iv)
				if ec != "" {
					return xlsxFormulaErrVal(ec)
				}
				ivInt := int(math.Trunc(n))
				if ivInt < 0 || ivInt > 2 {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				req.Interval = ivInt
			}
		}
		if len(args) >= 5 && args[4] != nil && !args[4].isEmptyLit() {
			hv := e.derefScalar(e.evalExpr(args[4], sheetIdx, curRow, curCol))
			if hv.kind != xlsxValEmpty {
				n, ec := xlsxValToNumber(hv)
				if ec != "" {
					return xlsxFormulaErrVal(ec)
				}
				hvInt := int(math.Trunc(n))
				if hvInt < 0 || hvInt > 2 {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				req.Headers = hvInt
			}
		}
		for i := 5; i < len(args); i++ {
			if args[i] == nil || args[i].isEmptyLit() {
				continue
			}
			pv := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
			if pv.kind == xlsxValEmpty {
				continue
			}
			n, ec := xlsxValToNumber(pv)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			pvInt := int(math.Trunc(n))
			if pvInt < 0 || pvInt > 5 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			req.Properties = append(req.Properties, pvInt)
		}
		if len(req.Properties) == 0 {
			req.Properties = []int{0, 1}
		}
		if e.resolver == nil {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		rows, err := e.resolver.ResolveStockHistory(e.evalCtx(), req)
		if e.checkAbort(err) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if err != nil {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		hasCols := false
		for _, row := range rows {
			if len(row) > 0 {
				hasCols = true
				break
			}
		}
		if len(rows) == 0 || !hasCols {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		return xlsxAnyToFormulaValue(rows, e.date1904)
	case "TRANSLATE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		tv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if tv.kind == xlsxValErr {
			return tv
		}
		text := xlsxValToString(tv)
		srcLang, dstLang := "", ""
		if len(args) >= 2 && args[1] != nil && !args[1].isEmptyLit() {
			sv := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if sv.kind == xlsxValErr {
				return sv
			}
			srcLang = strings.TrimSpace(xlsxValToString(sv))
		}
		if len(args) >= 3 && args[2] != nil && !args[2].isEmptyLit() {
			dv := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			if dv.kind == xlsxValErr {
				return dv
			}
			dstLang = strings.TrimSpace(xlsxValToString(dv))
		}
		if e.resolver == nil {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if ext, ok := e.resolver.(ExtendedFormulaResolver); ok {
			res, err := ext.ResolveTranslate(e.evalCtx(), text, srcLang, dstLang)
			if e.checkAbort(err) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if err == nil {
				return xlsxAnyToFormulaValue(res, e.date1904)
			}
			if !errors.Is(err, errors.ErrUnsupported) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
		}
		res, handled, err := e.resolver.ResolveFunction(e.evalCtx(), fn, []any{text, srcLang, dstLang})
		if e.checkAbort(err) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if handled && err == nil {
			return xlsxAnyToFormulaValue(res, e.date1904)
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case "DETECTLANGUAGE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		tv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if tv.kind == xlsxValErr {
			return tv
		}
		text := xlsxValToString(tv)
		if e.resolver == nil {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if ext, ok := e.resolver.(ExtendedFormulaResolver); ok {
			res, err := ext.ResolveDetectLanguage(e.evalCtx(), text)
			if e.checkAbort(err) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if err == nil {
				return xlsxAnyToFormulaValue(res, e.date1904)
			}
			if !errors.Is(err, errors.ErrUnsupported) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
		}
		res, handled, err := e.resolver.ResolveFunction(e.evalCtx(), fn, []any{text})
		if e.checkAbort(err) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if handled && err == nil {
			return xlsxAnyToFormulaValue(res, e.date1904)
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case "RTD":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		pv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if pv.kind == xlsxValErr {
			return pv
		}
		sv := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
		if sv.kind == xlsxValErr {
			return sv
		}
		progID := xlsxValToString(pv)
		server := xlsxValToString(sv)
		topics := make([]string, 0, len(args)-2)
		for i := 2; i < len(args); i++ {
			tv := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
			if tv.kind == xlsxValErr {
				return tv
			}
			topics = append(topics, xlsxValToString(tv))
		}
		if e.resolver == nil {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if ext, ok := e.resolver.(ExtendedFormulaResolver); ok {
			res, err := ext.ResolveRTD(e.evalCtx(), progID, server, topics)
			if e.checkAbort(err) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if err == nil {
				return xlsxAnyToFormulaValue(res, e.date1904)
			}
			if !errors.Is(err, errors.ErrUnsupported) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
		}
		goArgs := make([]any, 0, len(args))
		goArgs = append(goArgs, progID, server)
		for _, t := range topics {
			goArgs = append(goArgs, t)
		}
		res, handled, err := e.resolver.ResolveFunction(e.evalCtx(), fn, goArgs)
		if e.checkAbort(err) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if handled && err == nil {
			return xlsxAnyToFormulaValue(res, e.date1904)
		}
		return xlsxFormulaErrVal(xlsxErrValue)
	case "CUBEVALUE", "CUBEMEMBER", "CUBESET", "CUBESETCOUNT", "CUBERANKEDMEMBER", "CUBEMEMBERPROPERTY", "CUBEKPIMEMBER":
		minArgs := 2
		switch fn {
		case "CUBEVALUE", "CUBESETCOUNT":
			minArgs = 1
		case "CUBERANKEDMEMBER", "CUBEMEMBERPROPERTY", "CUBEKPIMEMBER":
			minArgs = 3
		}
		if len(args) < minArgs {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		strArgs := make([]string, len(args))
		for i, a := range args {
			av := e.derefScalar(e.evalExpr(a, sheetIdx, curRow, curCol))
			if av.kind == xlsxValErr {
				return av
			}
			strArgs[i] = xlsxValToString(av)
		}
		if e.resolver == nil {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		if ext, ok := e.resolver.(ExtendedFormulaResolver); ok {
			res, err := ext.ResolveCube(e.evalCtx(), fn, strArgs)
			if e.checkAbort(err) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if err == nil {
				if _, isErr := xlsxErrorCodes[res]; isErr {
					return xlsxFormulaErrVal(res)
				}
				if fn == "CUBEVALUE" || fn == "CUBESETCOUNT" {
					trimmed := strings.TrimSpace(res)
					if fv, perr := strconv.ParseFloat(trimmed, 64); perr == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) && trimmed != "" {
						return xlsxFormulaNumVal(fv)
					}
				}
				return xlsxFormulaStrVal(res)
			}
			if !errors.Is(err, errors.ErrUnsupported) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
		}
		goArgs := make([]any, len(strArgs))
		for i, s := range strArgs {
			goArgs[i] = s
		}
		res, handled, err := e.resolver.ResolveFunction(e.evalCtx(), fn, goArgs)
		if e.checkAbort(err) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if handled && err == nil {
			return xlsxAnyToFormulaValue(res, e.date1904)
		}
		return xlsxFormulaErrVal(xlsxErrNA)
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
			if m1[r][k].kind == xlsxValErr {
				return m1[r][k]
			}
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
			if m2[k][c].kind == xlsxValErr {
				return m2[k][c]
			}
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
		nR, nC, dimsOK := xlsxSafeMatrixDims(rF, cF, xlsxMaxArrayCells)
		if !dimsOK {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		mat := make([][]xlsxFormulaValue, nR)
		cur := startF
		for r := 0; r < nR; r++ {
			if r&255 == 0 && e.checkAbort(nil) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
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
				return xlsxSortCompare(mat[order[i]][sortIdx-1], mat[order[j]][sortIdx-1], asc) < 0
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
			return xlsxSortCompare(mat[sortIdx-1][order[i]], mat[sortIdx-1][order[j]], asc) < 0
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
		axis := 0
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
			isColKey := len(km) == nR && len(km[0]) == 1
			isRowKey := len(km) == 1 && len(km[0]) == nC
			if isColKey && isRowKey {
				if axis == 2 {
					kv = km[0]
				} else {
					if axis == 0 {
						axis = 1
					}
					kv = make([]xlsxFormulaValue, nR)
					for r := 0; r < nR; r++ {
						kv[r] = km[r][0]
					}
				}
			} else if isColKey {
				if axis == 2 {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				axis = 1
				kv = make([]xlsxFormulaValue, nR)
				for r := 0; r < nR; r++ {
					kv[r] = km[r][0]
				}
			} else if isRowKey {
				if axis == 1 {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				axis = 2
				kv = km[0]
			} else {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			keys = append(keys, sortKey{vals: kv, asc: asc})
		}
		byCol := axis == 2
		if !byCol {
			order := make([]int, nR)
			for i := range order {
				order[i] = i
			}
			sort.SliceStable(order, func(i, j int) bool {
				for _, k := range keys {
					if cmp := xlsxSortCompare(k.vals[order[i]], k.vals[order[j]], k.asc); cmp != 0 {
						return cmp < 0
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
				if cmp := xlsxSortCompare(k.vals[order[i]], k.vals[order[j]], k.asc); cmp != 0 {
					return cmp < 0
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
			if xlsxExactMatchScalar(cand, needle) {
				return xlsxFormulaNumVal(float64(i + 1))
			}
			cmp, cec := xlsxCompareScalar(cand, needle)
			if cec != "" {
				continue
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
			av := e.evalExpr(a, sheetIdx, curRow, curCol)
			if av.kind == xlsxValErr && av.str == xlsxErrName && a != nil && a.kind == xlsxExprName {
				if nf := xlsxNormalizeFuncName(a.name); xlsxEtaBuiltinFuncs[nf] {
					arity := 1
					if nf == "PERCENTOF" {
						arity = 2
					}
					av = xlsxMakeEtaLambda(nf, arity)
				}
			}
			m, ec := e.expandToMatrix(av)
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
		var mats [][][]xlsxFormulaValue
		maxRows := 0
		totalCols := 0
		for _, a := range args {
			av := e.evalExpr(a, sheetIdx, curRow, curCol)
			if av.kind == xlsxValErr && av.str == xlsxErrName && a != nil && a.kind == xlsxExprName {
				if nf := xlsxNormalizeFuncName(a.name); xlsxEtaBuiltinFuncs[nf] {
					arity := 1
					if nf == "PERCENTOF" {
						arity = 2
					}
					av = xlsxMakeEtaLambda(nf, arity)
				}
			}
			if av.kind == xlsxValRef && av.ref.sheetSpan > 0 && av.ref.extLinkIdx == 0 {
				for sOff := 0; sOff <= av.ref.sheetSpan; sOff++ {
					subRef := av.ref
					subRef.sheet = av.ref.sheet + sOff
					subRef.sheetSpan = 0
					m, ec := e.expandToMatrix(xlsxFormulaValue{kind: xlsxValRef, ref: subRef})
					if ec != "" {
						return xlsxFormulaErrVal(ec)
					}
					mats = append(mats, m)
					if len(m) > maxRows {
						maxRows = len(m)
					}
					if len(m) > 0 {
						totalCols += len(m[0])
					}
				}
				continue
			}
			m, ec := e.expandToMatrix(av)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			mats = append(mats, m)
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
		srcVal := e.evalExpr(args[0], sheetIdx, curRow, curCol)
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
		collectMat := func(mat [][]xlsxFormulaValue) {
			if len(mat) == 0 || len(mat[0]) == 0 {
				return
			}
			nR, nC := len(mat), len(mat[0])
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
		}
		if srcVal.kind == xlsxValRef && srcVal.ref.sheetSpan > 0 && srcVal.ref.extLinkIdx == 0 {
			for sOff := 0; sOff <= srcVal.ref.sheetSpan; sOff++ {
				subRef := srcVal.ref
				subRef.sheet = srcVal.ref.sheet + sOff
				subRef.sheetSpan = 0
				m, ec1 := e.expandToMatrix(xlsxFormulaValue{kind: xlsxValRef, ref: subRef})
				if ec1 != "" {
					return xlsxFormulaErrVal(ec1)
				}
				collectMat(m)
			}
		} else {
			mat, ec1 := e.expandToMatrix(srcVal)
			if ec1 != "" {
				return xlsxFormulaErrVal(ec1)
			}
			if len(mat) == 0 || len(mat[0]) == 0 {
				return xlsxFormulaErrVal(xlsxErrCalc)
			}
			collectMat(mat)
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
		if math.IsNaN(wcF) || math.IsInf(wcF, 0) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		wcT := math.Trunc(wcF)
		if wcT < 1 || wcT > float64(xlsxMaxArrayCells) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		wc := int(wcT)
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
		if len(vec) == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		groups := (len(vec)-1)/wc + 1
		if groups > xlsxMaxArrayCells/wc {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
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
		dstRF := float64(srcR)
		dstCF := float64(srcC)
		if hasR {
			dstRF = rF
		}
		if hasC {
			dstCF = cF
		}
		dstR, dstC, dimsOK := xlsxSafeMatrixDims(dstRF, dstCF, xlsxMaxArrayCells)
		if !dimsOK || dstR < srcR || dstC < srcC {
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
		nR, nC, dimsOK := xlsxSafeMatrixDims(rF, cF, xlsxMaxArrayCells)
		if !dimsOK || minV > maxV {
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
					rv, ok := xlsxRandIntRange(minV, maxV)
					if !ok {
						return xlsxFormulaErrVal(xlsxErrValue)
					}
					row[c] = xlsxFormulaNumVal(rv)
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
	case "REGEXTEST", "REGEXMATCH":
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
		if math.Trunc(csF) != csF || (csF != 0 && csF != 1) {
			return xlsxFormulaErrVal(xlsxErrValue)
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
		if math.Trunc(csF) != csF || (csF != 0 && csF != 1) {
			return xlsxFormulaErrVal(xlsxErrValue)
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
		if math.Trunc(csF) != csF || (csF != 0 && csF != 1) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		re, cec := compile(pat, int(csF) == 1)
		if cec != "" {
			return xlsxFormulaErrVal(cec)
		}
		goRepl := xlsxNormalizeRegexRepl(repl)
		occ := int(math.Trunc(occF))
		if occ == 0 {
			return xlsxFormulaStrVal(re.ReplaceAllString(text, goRepl))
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
		expanded := re.ExpandString(nil, goRepl, text, loc)
		return xlsxFormulaStrVal(text[:loc[0]] + string(expanded) + text[loc[1]:])
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnDatabase 实现Excel标准数据库聚合函数DSUM、DAVERAGE、DCOUNT、DCOUNTA、DMAX、DMIN、DGET、DPRODUCT、DSTDEV、DSTDEVP、DVAR与DVARP
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 数据库函数计算结果
func (e *xlsxFormulaEval) fnDatabase(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 3 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	dbMat, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	if ec1 != "" {
		return xlsxFormulaErrVal(ec1)
	}
	if len(dbMat) < 2 || len(dbMat[0]) == 0 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	critMat, ec3 := e.expandToMatrix(e.evalExpr(args[2], sheetIdx, curRow, curCol))
	if ec3 != "" {
		return xlsxFormulaErrVal(ec3)
	}
	if len(critMat) < 2 || len(critMat[0]) == 0 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	headerCol := make(map[string]int, len(dbMat[0]))
	for c, hv := range dbMat[0] {
		name := strings.ToLower(strings.TrimSpace(xlsxValToString(hv)))
		if name != "" {
			if _, exists := headerCol[name]; !exists {
				headerCol[name] = c
			}
		}
	}
	fieldCol := -1
	fieldVal := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
	if fieldVal.kind == xlsxValErr {
		return fieldVal
	}
	if fieldVal.kind == xlsxValEmpty {
		if fn != "DCOUNT" && fn != "DCOUNTA" {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
	} else if fieldVal.kind == xlsxValNum {
		idx := int(math.Trunc(fieldVal.num)) - 1
		if idx < 0 || idx >= len(dbMat[0]) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		fieldCol = idx
	} else {
		key := strings.ToLower(strings.TrimSpace(xlsxValToString(fieldVal)))
		idx, ok := headerCol[key]
		if !ok {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		fieldCol = idx
	}
	critCols := make([]int, len(critMat[0]))
	for cc, chv := range critMat[0] {
		key := strings.ToLower(strings.TrimSpace(xlsxValToString(chv)))
		if idx, ok := headerCol[key]; ok {
			critCols[cc] = idx
		} else {
			critCols[cc] = -1
		}
	}
	type dbCritTerm struct {
		colIdx     int
		val        xlsxFormulaValue
		prefixText string
		isPrefix   bool
	}
	var critRows [][]dbCritTerm
	hasMatchAllRow := false
	for cr := 1; cr < len(critMat); cr++ {
		var terms []dbCritTerm
		rowAllEmpty := true
		rowImpossible := false
		for cc := 0; cc < len(critMat[cr]); cc++ {
			cv := critMat[cr][cc]
			if cv.kind == xlsxValEmpty || (cv.kind == xlsxValStr && cv.str == "") {
				continue
			}
			rowAllEmpty = false
			if critCols[cc] < 0 {
				b, bec := xlsxValToBool(cv)
				if bec != "" || !b {
					rowImpossible = true
					break
				}
				continue
			}
			term := dbCritTerm{colIdx: critCols[cc], val: cv}
			if cv.kind == xlsxValStr {
				s := cv.str
				if !strings.HasPrefix(s, ">") && !strings.HasPrefix(s, "<") && !strings.HasPrefix(s, "=") && !strings.ContainsAny(s, "*?~") {
					term.isPrefix = true
					term.prefixText = s
				}
			}
			terms = append(terms, term)
		}
		if rowAllEmpty || (!rowImpossible && len(terms) == 0) {
			hasMatchAllRow = true
			break
		}
		if !rowImpossible {
			critRows = append(critRows, terms)
		}
	}
	rowMatches := func(row []xlsxFormulaValue) bool {
		if hasMatchAllRow {
			return true
		}
		for _, terms := range critRows {
			okRow := true
			for _, tm := range terms {
				cellV := row[tm.colIdx]
				if tm.isPrefix && cellV.kind == xlsxValStr {
					if !xlsxHasPrefixFold(cellV.str, tm.prefixText) {
						okRow = false
						break
					}
				} else if !xlsxMatchCriteria(cellV, tm.val) {
					okRow = false
					break
				}
			}
			if okRow {
				return true
			}
		}
		return false
	}
	var matchedVals []xlsxFormulaValue
	var nums []float64
	matchedRows := 0
	for r := 1; r < len(dbMat); r++ {
		if !rowMatches(dbMat[r]) {
			continue
		}
		matchedRows++
		if fieldCol < 0 {
			continue
		}
		v := dbMat[r][fieldCol]
		if v.kind == xlsxValErr {
			if fn == "DCOUNT" {
				continue
			}
			if fn == "DCOUNTA" || fn == "DGET" {
				matchedVals = append(matchedVals, v)
				continue
			}
			return v
		}
		matchedVals = append(matchedVals, v)
		if v.kind == xlsxValNum {
			nums = append(nums, v.num)
		}
	}
	switch fn {
	case "DGET":
		if matchedRows == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if matchedRows > 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return matchedVals[0]
	case "DCOUNT":
		if fieldCol < 0 {
			return xlsxFormulaNumVal(float64(matchedRows))
		}
		return xlsxFormulaNumVal(float64(len(nums)))
	case "DCOUNTA":
		if fieldCol < 0 {
			return xlsxFormulaNumVal(float64(matchedRows))
		}
		cnt := 0
		for _, v := range matchedVals {
			if v.kind != xlsxValEmpty && !(v.kind == xlsxValStr && v.str == "") {
				cnt++
			}
		}
		return xlsxFormulaNumVal(float64(cnt))
	case "DSUM":
		sum := 0.0
		for _, x := range nums {
			sum += x
		}
		return xlsxFormulaNumVal(sum)
	case "DAVERAGE":
		if len(nums) == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		sum := 0.0
		for _, x := range nums {
			sum += x
		}
		return xlsxFormulaNumVal(sum / float64(len(nums)))
	case "DMAX":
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
	case "DMIN":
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
	case "DPRODUCT":
		if len(nums) == 0 {
			return xlsxFormulaNumVal(0)
		}
		p := 1.0
		for _, x := range nums {
			p *= x
		}
		return xlsxFormulaNumVal(p)
	case "DSTDEV", "DSTDEVP", "DVAR", "DVARP":
		sample := fn == "DSTDEV" || fn == "DVAR"
		vr, vec := xlsxCalcVariance(nums, sample)
		if vec != "" {
			return xlsxFormulaErrVal(vec)
		}
		if fn == "DSTDEV" || fn == "DSTDEVP" {
			return xlsxFormulaNumVal(math.Sqrt(vr))
		}
		return xlsxFormulaNumVal(vr)
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnMatrix 实现Excel MDETERM方阵行列式与MINVERSE方阵求逆函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 矩阵运算结果
func (e *xlsxFormulaEval) fnMatrix(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	if len(args) < 1 {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	mat, ec := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
	if ec != "" {
		return xlsxFormulaErrVal(ec)
	}
	n := len(mat)
	if n == 0 || len(mat[0]) != n {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	a := make([][]float64, n)
	for r := 0; r < n; r++ {
		a[r] = make([]float64, n)
		for c := 0; c < n; c++ {
			if mat[r][c].kind == xlsxValErr {
				return mat[r][c]
			}
			if mat[r][c].kind != xlsxValNum {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			a[r][c] = mat[r][c].num
		}
	}
	if fn == "MDETERM" {
		return xlsxFormulaNumVal(xlsxMatrixDet(a))
	}
	inv, ok := xlsxMatrixInverse(a)
	if !ok {
		return xlsxFormulaErrVal(xlsxErrNum)
	}
	out := make([][]xlsxFormulaValue, n)
	for r := 0; r < n; r++ {
		out[r] = make([]xlsxFormulaValue, n)
		for c := 0; c < n; c++ {
			out[r][c] = xlsxFormulaNumVal(inv[r][c])
		}
	}
	return xlsxMatrixToArrayValue(out)
}

// resolveGroupAggSpecs 解析GROUPBY/PIVOTBY的聚合函数参数（支持单函数、字符串函数名、自定义LAMBDA、HSTACK/VSTACK与数组组合）
// 入参: fnExpr 聚合函数参数AST节点, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: []xlsxGroupAggSpec 聚合函数规格切片, bool 是否纵向堆叠(VSTACK/列数组), string 错误码
func (e *xlsxFormulaEval) resolveGroupAggSpecs(fnExpr *xlsxExpr, sheetIdx, curRow, curCol int) ([]xlsxGroupAggSpec, bool, string) {
	if fnExpr == nil {
		return nil, false, xlsxErrValue
	}
	specFromVal := func(v xlsxFormulaValue, fallbackLabel string) (xlsxGroupAggSpec, string) {
		if v.kind == xlsxValErr {
			return xlsxGroupAggSpec{}, v.str
		}
		if v.kind == xlsxValLambda {
			lbl := fallbackLabel
			if lbl == "" {
				if v.lambdaBody != nil && v.lambdaBody.kind == xlsxExprCall && v.lambdaBody.name != "" {
					lbl = xlsxNormalizeFuncName(v.lambdaBody.name)
				} else {
					lbl = "LAMBDA"
				}
			}
			return xlsxGroupAggSpec{label: lbl, lambda: v, hasLambda: true}, ""
		}
		if v.kind == xlsxValStr {
			nf := xlsxNormalizeFuncName(v.str)
			if nf == "" {
				return xlsxGroupAggSpec{}, xlsxErrValue
			}
			return xlsxGroupAggSpec{name: nf, label: nf}, ""
		}
		return xlsxGroupAggSpec{}, xlsxErrValue
	}
	if fnExpr.kind == xlsxExprCall {
		callName := xlsxNormalizeFuncName(fnExpr.name)
		if callName == "HSTACK" || callName == "VSTACK" {
			if len(fnExpr.args) == 0 {
				return nil, false, xlsxErrValue
			}
			var out []xlsxGroupAggSpec
			for _, sub := range fnExpr.args {
				subSpecs, _, ec := e.resolveGroupAggSpecs(sub, sheetIdx, curRow, curCol)
				if ec != "" {
					return nil, false, ec
				}
				out = append(out, subSpecs...)
			}
			return out, callName == "VSTACK", ""
		}
	}
	if fnExpr.kind == xlsxExprArray {
		if len(fnExpr.args) == 0 {
			return nil, false, xlsxErrValue
		}
		var out []xlsxGroupAggSpec
		for _, sub := range fnExpr.args {
			subSpecs, _, ec := e.resolveGroupAggSpecs(sub, sheetIdx, curRow, curCol)
			if ec != "" {
				return nil, false, ec
			}
			out = append(out, subSpecs...)
		}
		return out, fnExpr.arrRows > 1 && fnExpr.arrCols == 1, ""
	}
	if fnExpr.kind == xlsxExprName {
		if envVal, ok := e.lookupEnv(fnExpr.name); ok {
			if envVal.kind == xlsxValArray {
				var out []xlsxGroupAggSpec
				for _, it := range envVal.items {
					sp, ec := specFromVal(it, "")
					if ec != "" {
						return nil, false, ec
					}
					out = append(out, sp)
				}
				return out, envVal.rows > 1 && envVal.cols == 1, ""
			}
			sp, ec := specFromVal(envVal, fnExpr.name)
			if ec != "" {
				return nil, false, ec
			}
			return []xlsxGroupAggSpec{sp}, false, ""
		}
		if e.lookupDefinedName(fnExpr.name, sheetIdx) != nil {
			dv := e.evalDefinedName(fnExpr.name, sheetIdx, curRow, curCol)
			if dv.kind == xlsxValArray {
				var out []xlsxGroupAggSpec
				for _, it := range dv.items {
					sp, ec := specFromVal(it, "")
					if ec != "" {
						return nil, false, ec
					}
					out = append(out, sp)
				}
				return out, dv.rows > 1 && dv.cols == 1, ""
			}
			sp, ec := specFromVal(dv, fnExpr.name)
			if ec != "" {
				return nil, false, ec
			}
			return []xlsxGroupAggSpec{sp}, false, ""
		}
		nf := xlsxNormalizeFuncName(fnExpr.name)
		if nf == "" {
			return nil, false, xlsxErrName
		}
		return []xlsxGroupAggSpec{{name: nf, label: nf}}, false, ""
	}
	lv := e.evalExpr(fnExpr, sheetIdx, curRow, curCol)
	if lv.kind == xlsxValErr {
		return nil, false, lv.str
	}
	if lv.kind == xlsxValArray {
		if len(lv.items) == 0 {
			return nil, false, xlsxErrValue
		}
		var out []xlsxGroupAggSpec
		for _, it := range lv.items {
			sp, ec := specFromVal(it, "")
			if ec != "" {
				return nil, false, ec
			}
			out = append(out, sp)
		}
		return out, lv.rows > 1 && lv.cols == 1, ""
	}
	sp, ec := specFromVal(lv, "")
	if ec != "" {
		return nil, false, ec
	}
	return []xlsxGroupAggSpec{sp}, false, ""
}

// evalGroupAggSpec 对分组或透视的值切片执行指定聚合规格（支持高频快路径、通用内置函数回退与自定义LAMBDA）
// 入参: spec 聚合函数规格, subset 当前分组标量值切片, allVals 全量或父级对比值切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 聚合计算标量结果
func (e *xlsxFormulaEval) evalGroupAggSpec(spec xlsxGroupAggSpec, subset, allVals []xlsxFormulaValue, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	makeColVec := func(items []xlsxFormulaValue) xlsxFormulaValue {
		if len(items) == 0 {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		cp := make([]xlsxFormulaValue, len(items))
		copy(cp, items)
		return xlsxFormulaValue{kind: xlsxValArray, rows: len(cp), cols: 1, items: cp}
	}
	if spec.hasLambda {
		subArr := makeColVec(subset)
		isTwoArg := len(spec.lambda.lambdaParams) == 2 || (spec.lambda.lambdaBody != nil && spec.lambda.lambdaBody.kind == xlsxExprCall && strings.EqualFold(xlsxNormalizeFuncName(spec.lambda.lambdaBody.name), "PERCENTOF"))
		if isTwoArg {
			allArr := makeColVec(allVals)
			return e.derefScalar(e.invokeLambdaValues(spec.lambda, nil, []xlsxFormulaValue{subArr, allArr}, sheetIdx, curRow, curCol))
		}
		return e.derefScalar(e.invokeLambdaValues(spec.lambda, nil, []xlsxFormulaValue{subArr}, sheetIdx, curRow, curCol))
	}
	name := spec.name
	if name == "" {
		return xlsxFormulaErrVal(xlsxErrValue)
	}
	var nums []float64
	for _, v := range subset {
		if v.kind == xlsxValErr {
			return v
		}
		if v.kind == xlsxValNum {
			nums = append(nums, v.num)
		}
	}
	switch name {
	case "SUM":
		s := 0.0
		for _, x := range nums {
			s += x
		}
		return xlsxFormulaNumVal(s)
	case "AVERAGE":
		if len(nums) == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		s := 0.0
		for _, x := range nums {
			s += x
		}
		return xlsxFormulaNumVal(s / float64(len(nums)))
	case "COUNT":
		return xlsxFormulaNumVal(float64(len(nums)))
	case "COUNTA":
		cnt := 0
		for _, v := range subset {
			if v.kind != xlsxValEmpty {
				cnt++
			}
		}
		return xlsxFormulaNumVal(float64(cnt))
	case "MAX":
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
	case "MIN":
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
	case "MEDIAN":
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
		if len(nums) == 0 {
			return xlsxFormulaNumVal(0)
		}
		p := 1.0
		for _, x := range nums {
			p *= x
		}
		return xlsxFormulaNumVal(p)
	case "STDEV", "STDEV.S", "STDEV.P", "STDEVP", "VAR", "VAR.S", "VAR.P", "VARP":
		sample := name == "STDEV" || name == "STDEV.S" || name == "VAR" || name == "VAR.S"
		vr, vec := xlsxCalcVariance(nums, sample)
		if vec != "" {
			return xlsxFormulaErrVal(vec)
		}
		if strings.HasPrefix(name, "STDEV") {
			return xlsxFormulaNumVal(math.Sqrt(vr))
		}
		return xlsxFormulaNumVal(vr)
	case "MODE", "MODE.SNGL":
		v, mec := xlsxCalcMode(nums)
		if mec != "" {
			return xlsxFormulaErrVal(mec)
		}
		return xlsxFormulaNumVal(v)
	case "PERCENTOF":
		subSum, allSum := 0.0, 0.0
		for _, x := range nums {
			subSum += x
		}
		for _, v := range allVals {
			if v.kind == xlsxValErr {
				return v
			}
			if v.kind == xlsxValNum {
				allSum += v.num
			}
		}
		if allSum == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(subSum / allSum)
	case "CONCAT":
		var sb strings.Builder
		for _, v := range subset {
			sb.WriteString(xlsxValToString(v))
		}
		return xlsxFormulaStrVal(sb.String())
	case "ARRAYTOTEXT":
		parts := make([]string, len(subset))
		for i, v := range subset {
			parts[i] = xlsxFormatValueToText(v, false)
		}
		return xlsxFormulaStrVal(strings.Join(parts, ", "))
	default:
		subArr := makeColVec(subset)
		litSub := xlsxExpr{kind: xlsxExprLit, litVal: &subArr}
		return e.derefScalar(e.evalFunctionScalar(name, []*xlsxExpr{&litSub}, sheetIdx, curRow, curCol))
	}
}

// fnGroupPivot 实现Excel365 GROUPBY、PIVOTBY、PERCENTOF与TRIMRANGE现代动态数组聚合与裁剪函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 动态数组聚合或裁剪结果
func (e *xlsxFormulaEval) fnGroupPivot(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	optInt := func(i, def int) (int, bool, string) {
		if i >= len(args) || args[i] == nil {
			return def, false, ""
		}
		v := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
		if v.kind == xlsxValErr {
			return 0, false, v.str
		}
		if v.kind == xlsxValEmpty {
			return def, false, ""
		}
		n, ec := xlsxValToNumber(v)
		if ec != "" {
			return 0, false, ec
		}
		return int(math.Trunc(n)), true, ""
	}
	isRowEmpty := func(row []xlsxFormulaValue) bool {
		for _, cv := range row {
			if cv.kind != xlsxValEmpty && !(cv.kind == xlsxValStr && cv.str == "") {
				return false
			}
		}
		return true
	}
	tupleKey := func(vals []xlsxFormulaValue) string {
		var sb strings.Builder
		for i, v := range vals {
			if i > 0 {
				sb.WriteByte(0x1f)
			}
			sb.WriteByte(byte('0' + v.kind))
			sb.WriteByte(':')
			if v.kind == xlsxValStr {
				sb.WriteString(strings.ToLower(v.str))
			} else {
				sb.WriteString(xlsxValToString(v))
			}
		}
		return sb.String()
	}
	compareRows := func(a, b []xlsxFormulaValue, colIdx int, desc bool) int {
		if colIdx >= 0 && colIdx < len(a) && colIdx < len(b) {
			if cmp := xlsxSortCompare(a[colIdx], b[colIdx], !desc); cmp != 0 {
				return cmp
			}
		}
		for i := 0; i < len(a) && i < len(b); i++ {
			if cmp := xlsxSortCompare(a[i], b[i], !desc); cmp != 0 {
				return cmp
			}
		}
		return 0
	}
	switch fn {
	case "PERCENTOF":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sub, ec1 := e.collectNumbers(args[0:1], sheetIdx, curRow, curCol, false)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		all, ec2 := e.collectNumbers(args[1:2], sheetIdx, curRow, curCol, false)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		subSum, allSum := 0.0, 0.0
		for _, x := range sub {
			subSum += x
		}
		for _, x := range all {
			allSum += x
		}
		if allSum == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(subSum / allSum)
	case "TRIMRANGE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mat, ec := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		trimR, _, ec1 := optInt(1, 3)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		trimC, _, ec2 := optInt(2, 3)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if trimR < 0 || trimR > 3 || trimC < 0 || trimC > 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if len(mat) == 0 || len(mat[0]) == 0 {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		r0, r1 := 0, len(mat)-1
		if trimR == 1 || trimR == 3 {
			for r0 <= r1 && isRowEmpty(mat[r0]) {
				r0++
			}
		}
		if trimR == 2 || trimR == 3 {
			for r1 >= r0 && isRowEmpty(mat[r1]) {
				r1--
			}
		}
		if r0 > r1 {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		c0, c1 := 0, len(mat[0])-1
		isColEmpty := func(c int) bool {
			for r := r0; r <= r1; r++ {
				cv := mat[r][c]
				if cv.kind != xlsxValEmpty && !(cv.kind == xlsxValStr && cv.str == "") {
					return false
				}
			}
			return true
		}
		if trimC == 1 || trimC == 3 {
			for c0 <= c1 && isColEmpty(c0) {
				c0++
			}
		}
		if trimC == 2 || trimC == 3 {
			for c1 >= c0 && isColEmpty(c1) {
				c1--
			}
		}
		if c0 > c1 {
			return xlsxFormulaValue{kind: xlsxValEmpty}
		}
		out := make([][]xlsxFormulaValue, r1-r0+1)
		for r := r0; r <= r1; r++ {
			out[r-r0] = append([]xlsxFormulaValue(nil), mat[r][c0:c1+1]...)
		}
		return xlsxMatrixToArrayValue(out)
	case "GROUPBY":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rfMat, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		valMat, ec2 := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		nR := len(rfMat)
		if nR == 0 || len(rfMat[0]) == 0 || len(valMat) != nR || len(valMat[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		specs, isVertFuncs, ecSpec := e.resolveGroupAggSpecs(args[2], sheetIdx, curRow, curCol)
		if ecSpec != "" {
			return xlsxFormulaErrVal(ecSpec)
		}
		if len(specs) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nRF, nV, nF := len(rfMat[0]), len(valMat[0]), len(specs)
		hdrMode, hasHdrArg, ecH := optInt(3, 0)
		if ecH != "" {
			return xlsxFormulaErrVal(ecH)
		}
		totDepth, _, ecT := optInt(4, 1)
		if ecT != "" {
			return xlsxFormulaErrVal(ecT)
		}
		if totDepth < -2 || totDepth > 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sortOrder, hasSort, ecS := optInt(5, 1)
		if ecS != "" {
			return xlsxFormulaErrVal(ecS)
		}
		if !hasHdrArg {
			if nR >= 2 && rfMat[0][0].kind == xlsxValStr && valMat[0][0].kind == xlsxValStr && valMat[1][0].kind == xlsxValNum {
				hdrMode = 3
			}
		}
		dataStart := 0
		if hdrMode == 1 || hdrMode == 3 {
			dataStart = 1
		}
		var filterMask []bool
		if len(args) >= 7 && args[6] != nil && !args[6].isEmptyLit() {
			fMat, ecF := e.expandToMatrix(e.evalExpr(args[6], sheetIdx, curRow, curCol))
			if ecF != "" {
				return xlsxFormulaErrVal(ecF)
			}
			if len(fMat) != nR {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			filterMask = make([]bool, nR)
			for r := dataStart; r < nR; r++ {
				b, bec := xlsxValToBool(fMat[r][0])
				if bec != "" {
					return xlsxFormulaErrVal(bec)
				}
				filterMask[r] = b
			}
		}
		type grpEntry struct {
			keys    []xlsxFormulaValue
			valCols [][]xlsxFormulaValue
			evalRow []xlsxFormulaValue
		}
		grpIdx := make(map[string]int)
		var groups []*grpEntry
		allCols := make([][]xlsxFormulaValue, nV)
		prefixBuckets := make([]map[string][][]xlsxFormulaValue, nRF)
		needSubtotals := (totDepth == 2 || totDepth == -2) && nRF >= 2
		if needSubtotals {
			for lvl := 1; lvl < nRF; lvl++ {
				prefixBuckets[lvl] = make(map[string][][]xlsxFormulaValue)
			}
		}
		for r := dataStart; r < nR; r++ {
			if filterMask != nil && !filterMask[r] {
				continue
			}
			k := tupleKey(rfMat[r])
			gi, ok := grpIdx[k]
			if !ok {
				gi = len(groups)
				grpIdx[k] = gi
				groups = append(groups, &grpEntry{
					keys:    append([]xlsxFormulaValue(nil), rfMat[r]...),
					valCols: make([][]xlsxFormulaValue, nV),
				})
			}
			for vc := 0; vc < nV; vc++ {
				groups[gi].valCols[vc] = append(groups[gi].valCols[vc], valMat[r][vc])
				allCols[vc] = append(allCols[vc], valMat[r][vc])
			}
			if needSubtotals {
				for lvl := 1; lvl < nRF; lvl++ {
					pk := tupleKey(rfMat[r][:lvl])
					pb := prefixBuckets[lvl][pk]
					if pb == nil {
						pb = make([][]xlsxFormulaValue, nV)
						prefixBuckets[lvl][pk] = pb
					}
					for vc := 0; vc < nV; vc++ {
						pb[vc] = append(pb[vc], valMat[r][vc])
					}
				}
			}
		}
		vertLayout := isVertFuncs && nF > 1
		aggCols := nV * nF
		if vertLayout {
			aggCols = nV
		}
		for _, g := range groups {
			row := make([]xlsxFormulaValue, nRF+nV*nF)
			copy(row, g.keys)
			for fi, sp := range specs {
				for vc := 0; vc < nV; vc++ {
					row[nRF+fi*nV+vc] = e.evalGroupAggSpec(sp, g.valCols[vc], allCols[vc], sheetIdx, curRow, curCol)
				}
			}
			g.evalRow = row
		}
		if !hasSort || sortOrder != 0 {
			desc := sortOrder < 0
			colIdx := sortOrder
			if colIdx < 0 {
				colIdx = -colIdx
			}
			colIdx--
			sort.SliceStable(groups, func(i, j int) bool {
				if needSubtotals {
					for lvl := 0; lvl < nRF-1; lvl++ {
						if cmp := xlsxSortCompare(groups[i].keys[lvl], groups[j].keys[lvl], !desc); cmp != 0 {
							return cmp < 0
						}
					}
				}
				return compareRows(groups[i].evalRow, groups[j].evalRow, colIdx, desc) < 0
			})
		}
		var out [][]xlsxFormulaValue
		emitHeaderRows := func() {
			if hdrMode != 2 && hdrMode != 3 {
				return
			}
			if vertLayout {
				hdr := make([]xlsxFormulaValue, nRF+1+nV)
				if hdrMode == 3 {
					copy(hdr[:nRF], rfMat[0])
					hdr[nRF] = xlsxFormulaStrVal("Function")
					copy(hdr[nRF+1:], valMat[0])
				} else {
					for i := 0; i < nRF; i++ {
						hdr[i] = xlsxFormulaStrVal("Row Field " + strconv.Itoa(i+1))
					}
					hdr[nRF] = xlsxFormulaStrVal("Function")
					for i := 0; i < nV; i++ {
						hdr[nRF+1+i] = xlsxFormulaStrVal("Value " + strconv.Itoa(i+1))
					}
				}
				out = append(out, hdr)
				return
			}
			if nF > 1 {
				fnHdr := make([]xlsxFormulaValue, nRF+aggCols)
				for i := 0; i < nRF; i++ {
					fnHdr[i] = xlsxFormulaStrVal("")
				}
				for fi, sp := range specs {
					for vc := 0; vc < nV; vc++ {
						fnHdr[nRF+fi*nV+vc] = xlsxFormulaStrVal(sp.label)
					}
				}
				out = append(out, fnHdr)
			}
			hdr := make([]xlsxFormulaValue, nRF+aggCols)
			if hdrMode == 3 {
				copy(hdr[:nRF], rfMat[0])
				for fi := 0; fi < nF; fi++ {
					copy(hdr[nRF+fi*nV:nRF+(fi+1)*nV], valMat[0])
				}
			} else {
				for i := 0; i < nRF; i++ {
					hdr[i] = xlsxFormulaStrVal("Row Field " + strconv.Itoa(i+1))
				}
				for fi := 0; fi < nF; fi++ {
					for vc := 0; vc < nV; vc++ {
						hdr[nRF+fi*nV+vc] = xlsxFormulaStrVal("Value " + strconv.Itoa(vc+1))
					}
				}
			}
			out = append(out, hdr)
		}
		emitAggEntry := func(labelKeys []xlsxFormulaValue, valCols [][]xlsxFormulaValue) {
			if vertLayout {
				for _, sp := range specs {
					r := make([]xlsxFormulaValue, nRF+1+nV)
					copy(r[:nRF], labelKeys)
					r[nRF] = xlsxFormulaStrVal(sp.label)
					for vc := 0; vc < nV; vc++ {
						r[nRF+1+vc] = e.evalGroupAggSpec(sp, valCols[vc], allCols[vc], sheetIdx, curRow, curCol)
					}
					out = append(out, r)
				}
				return
			}
			r := make([]xlsxFormulaValue, nRF+aggCols)
			copy(r[:nRF], labelKeys)
			for fi, sp := range specs {
				for vc := 0; vc < nV; vc++ {
					r[nRF+fi*nV+vc] = e.evalGroupAggSpec(sp, valCols[vc], allCols[vc], sheetIdx, curRow, curCol)
				}
			}
			out = append(out, r)
		}
		makePrefixKeys := func(keys []xlsxFormulaValue, lvl int) []xlsxFormulaValue {
			res := make([]xlsxFormulaValue, nRF)
			for i := 0; i < nRF; i++ {
				if i < lvl {
					res[i] = keys[i]
				} else {
					res[i] = xlsxFormulaStrVal("")
				}
			}
			return res
		}
		makeGrandKeys := func() []xlsxFormulaValue {
			res := make([]xlsxFormulaValue, nRF)
			res[0] = xlsxFormulaStrVal("Total")
			for i := 1; i < nRF; i++ {
				res[i] = xlsxFormulaStrVal("")
			}
			return res
		}
		emitHeaderRows()
		if totDepth < 0 {
			emitAggEntry(makeGrandKeys(), allCols)
		}
		for i, g := range groups {
			if needSubtotals && totDepth == -2 {
				for lvl := 1; lvl < nRF; lvl++ {
					if i == 0 || tupleKey(g.keys[:lvl]) != tupleKey(groups[i-1].keys[:lvl]) {
						emitAggEntry(makePrefixKeys(g.keys, lvl), prefixBuckets[lvl][tupleKey(g.keys[:lvl])])
					}
				}
			}
			if vertLayout {
				emitAggEntry(g.keys, g.valCols)
			} else {
				out = append(out, g.evalRow)
			}
			if needSubtotals && totDepth == 2 {
				for lvl := nRF - 1; lvl >= 1; lvl-- {
					if i == len(groups)-1 || tupleKey(g.keys[:lvl]) != tupleKey(groups[i+1].keys[:lvl]) {
						emitAggEntry(makePrefixKeys(g.keys, lvl), prefixBuckets[lvl][tupleKey(g.keys[:lvl])])
					}
				}
			}
		}
		if totDepth > 0 {
			emitAggEntry(makeGrandKeys(), allCols)
		}
		if len(out) == 0 {
			return xlsxFormulaErrVal(xlsxErrCalc)
		}
		return xlsxMatrixToArrayValue(out)
	case "PIVOTBY":
		if len(args) < 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		valMat, ecV := e.expandToMatrix(e.evalExpr(args[2], sheetIdx, curRow, curCol))
		if ecV != "" {
			return xlsxFormulaErrVal(ecV)
		}
		nR := len(valMat)
		if nR == 0 || len(valMat[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nV := len(valMat[0])
		hasRF := args[0] != nil && !args[0].isEmptyLit()
		hasCF := args[1] != nil && !args[1].isEmptyLit()
		if !hasRF && !hasCF {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		var rfMat, cfMat [][]xlsxFormulaValue
		nRF, nCF := 0, 0
		if hasRF {
			var ec1 string
			rfMat, ec1 = e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
			if ec1 != "" {
				return xlsxFormulaErrVal(ec1)
			}
			if len(rfMat) != nR || len(rfMat[0]) == 0 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			nRF = len(rfMat[0])
		}
		if hasCF {
			var ec2 string
			cfMat, ec2 = e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
			if len(cfMat) != nR || len(cfMat[0]) == 0 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			nCF = len(cfMat[0])
		}
		specs, _, ecSpec := e.resolveGroupAggSpecs(args[3], sheetIdx, curRow, curCol)
		if ecSpec != "" {
			return xlsxFormulaErrVal(ecSpec)
		}
		if len(specs) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nF := len(specs)
		hdrMode, hasHdrArg, ecH := optInt(4, 0)
		if ecH != "" {
			return xlsxFormulaErrVal(ecH)
		}
		rowTotDepth, _, ecRT := optInt(5, 1)
		if ecRT != "" {
			return xlsxFormulaErrVal(ecRT)
		}
		rowSort, hasRS, ecRS := optInt(6, 1)
		if ecRS != "" {
			return xlsxFormulaErrVal(ecRS)
		}
		colTotDepth, _, ecCT := optInt(7, 1)
		if ecCT != "" {
			return xlsxFormulaErrVal(ecCT)
		}
		colSort, hasCS, ecCS := optInt(8, 1)
		if ecCS != "" {
			return xlsxFormulaErrVal(ecCS)
		}
		relTo, _, ecRel := optInt(10, 0)
		if ecRel != "" {
			return xlsxFormulaErrVal(ecRel)
		}
		if rowTotDepth < -2 || rowTotDepth > 2 || colTotDepth < -2 || colTotDepth > 2 || relTo < 0 || relTo > 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if !hasHdrArg && nR >= 2 && valMat[0][0].kind == xlsxValStr && valMat[1][0].kind == xlsxValNum {
			hdrMode = 3
		}
		dataStart := 0
		if hdrMode == 1 || hdrMode == 3 {
			dataStart = 1
		}
		var filterMask []bool
		if len(args) >= 10 && args[9] != nil && !args[9].isEmptyLit() {
			fMat, ecF := e.expandToMatrix(e.evalExpr(args[9], sheetIdx, curRow, curCol))
			if ecF != "" {
				return xlsxFormulaErrVal(ecF)
			}
			if len(fMat) != nR {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			filterMask = make([]bool, nR)
			for r := dataStart; r < nR; r++ {
				b, bec := xlsxValToBool(fMat[r][0])
				if bec != "" {
					return xlsxFormulaErrVal(bec)
				}
				filterMask[r] = b
			}
		}
		type keyBucket struct {
			vals []xlsxFormulaValue
		}
		type pivotPrefixKey struct {
			rLvl int
			rKey string
			cLvl int
			cKey string
		}
		type pivotAxisSlot struct {
			kind      uint8
			level     int
			keys      []xlsxFormulaValue
			exactKey  string
			parentLvl int
			parentKey string
		}
		rMap := make(map[string]int)
		cMap := make(map[string]int)
		var rKeys, cKeys []keyBucket
		buckets := make(map[pivotPrefixKey][][]xlsxFormulaValue)
		addBucketVal := func(pk pivotPrefixKey, vc int, v xlsxFormulaValue) {
			b := buckets[pk]
			if b == nil {
				b = make([][]xlsxFormulaValue, nV)
				buckets[pk] = b
			}
			b[vc] = append(b[vc], v)
		}
		for r := dataStart; r < nR; r++ {
			if filterMask != nil && !filterMask[r] {
				continue
			}
			var rTuple, cTuple []xlsxFormulaValue
			rPrefKeys := make([]string, nRF+1)
			cPrefKeys := make([]string, nCF+1)
			if hasRF {
				rTuple = rfMat[r]
				for lvl := 1; lvl <= nRF; lvl++ {
					rPrefKeys[lvl] = tupleKey(rTuple[:lvl])
				}
				rk := rPrefKeys[nRF]
				if _, ok := rMap[rk]; !ok {
					rMap[rk] = len(rKeys)
					rKeys = append(rKeys, keyBucket{vals: append([]xlsxFormulaValue(nil), rTuple...)})
				}
			} else if len(rKeys) == 0 {
				rKeys = append(rKeys, keyBucket{})
			}
			if hasCF {
				cTuple = cfMat[r]
				for lvl := 1; lvl <= nCF; lvl++ {
					cPrefKeys[lvl] = tupleKey(cTuple[:lvl])
				}
				ck := cPrefKeys[nCF]
				if _, ok := cMap[ck]; !ok {
					cMap[ck] = len(cKeys)
					cKeys = append(cKeys, keyBucket{vals: append([]xlsxFormulaValue(nil), cTuple...)})
				}
			} else if len(cKeys) == 0 {
				cKeys = append(cKeys, keyBucket{})
			}
			for rLvl := 0; rLvl <= nRF; rLvl++ {
				for cLvl := 0; cLvl <= nCF; cLvl++ {
					pk := pivotPrefixKey{rLvl: rLvl, rKey: rPrefKeys[rLvl], cLvl: cLvl, cKey: cPrefKeys[cLvl]}
					for vc := 0; vc < nV; vc++ {
						addBucketVal(pk, vc, valMat[r][vc])
					}
				}
			}
		}
		grandAll := buckets[pivotPrefixKey{rLvl: 0, rKey: "", cLvl: 0, cKey: ""}]
		if grandAll == nil {
			grandAll = make([][]xlsxFormulaValue, nV)
		}
		if hasRF && (!hasRS || rowSort != 0) {
			desc := rowSort < 0
			colIdx := rowSort
			if colIdx < 0 {
				colIdx = -colIdx
			}
			colIdx--
			rSortRows := make([][]xlsxFormulaValue, len(rKeys))
			needValSort := colIdx >= nRF
			for i, rk := range rKeys {
				if !needValSort {
					rSortRows[i] = rk.vals
					continue
				}
				row := make([]xlsxFormulaValue, nRF+nF*nV)
				copy(row, rk.vals)
				b := buckets[pivotPrefixKey{rLvl: nRF, rKey: tupleKey(rk.vals), cLvl: 0, cKey: ""}]
				for fi, sp := range specs {
					for vc := 0; vc < nV; vc++ {
						var sub []xlsxFormulaValue
						if b != nil {
							sub = b[vc]
						}
						row[nRF+fi*nV+vc] = e.evalGroupAggSpec(sp, sub, grandAll[vc], sheetIdx, curRow, curCol)
					}
				}
				rSortRows[i] = row
			}
			needRowSub := (rowTotDepth == 2 || rowTotDepth == -2) && nRF >= 2
			rOrder := make([]int, len(rKeys))
			for i := range rOrder {
				rOrder[i] = i
			}
			sort.SliceStable(rOrder, func(i, j int) bool {
				ai, bi := rOrder[i], rOrder[j]
				if needRowSub {
					for lvl := 0; lvl < nRF-1; lvl++ {
						if cmp := xlsxSortCompare(rKeys[ai].vals[lvl], rKeys[bi].vals[lvl], !desc); cmp != 0 {
							return cmp < 0
						}
					}
				}
				return compareRows(rSortRows[ai], rSortRows[bi], colIdx, desc) < 0
			})
			sortedRK := make([]keyBucket, len(rKeys))
			for i, idx := range rOrder {
				sortedRK[i] = rKeys[idx]
			}
			rKeys = sortedRK
		}
		if hasCF && (!hasCS || colSort != 0) {
			desc := colSort < 0
			colIdx := colSort
			if colIdx < 0 {
				colIdx = -colIdx
			}
			colIdx--
			cSortRows := make([][]xlsxFormulaValue, len(cKeys))
			needValSort := colIdx >= nCF
			for i, ck := range cKeys {
				if !needValSort {
					cSortRows[i] = ck.vals
					continue
				}
				row := make([]xlsxFormulaValue, nCF+nF*nV)
				copy(row, ck.vals)
				b := buckets[pivotPrefixKey{rLvl: 0, rKey: "", cLvl: nCF, cKey: tupleKey(ck.vals)}]
				for fi, sp := range specs {
					for vc := 0; vc < nV; vc++ {
						var sub []xlsxFormulaValue
						if b != nil {
							sub = b[vc]
						}
						row[nCF+fi*nV+vc] = e.evalGroupAggSpec(sp, sub, grandAll[vc], sheetIdx, curRow, curCol)
					}
				}
				cSortRows[i] = row
			}
			needColSub := (colTotDepth == 2 || colTotDepth == -2) && nCF >= 2
			cOrder := make([]int, len(cKeys))
			for i := range cOrder {
				cOrder[i] = i
			}
			sort.SliceStable(cOrder, func(i, j int) bool {
				ai, bi := cOrder[i], cOrder[j]
				if needColSub {
					for lvl := 0; lvl < nCF-1; lvl++ {
						if cmp := xlsxSortCompare(cKeys[ai].vals[lvl], cKeys[bi].vals[lvl], !desc); cmp != 0 {
							return cmp < 0
						}
					}
				}
				return compareRows(cSortRows[ai], cSortRows[bi], colIdx, desc) < 0
			})
			sortedCK := make([]keyBucket, len(cKeys))
			for i, idx := range cOrder {
				sortedCK[i] = cKeys[idx]
			}
			cKeys = sortedCK
		}
		buildAxisSlots := func(items []keyBucket, nFields, totDepth int, enabled bool) []pivotAxisSlot {
			var slots []pivotAxisSlot
			makeGrand := func() pivotAxisSlot {
				ks := make([]xlsxFormulaValue, max(1, nFields))
				for i := range ks {
					ks[i] = xlsxFormulaStrVal("")
				}
				ks[0] = xlsxFormulaStrVal("Total")
				return pivotAxisSlot{kind: 2, level: 0, keys: ks}
			}
			makeSub := func(vals []xlsxFormulaValue, lvl int) pivotAxisSlot {
				ks := make([]xlsxFormulaValue, nFields)
				for i := 0; i < nFields; i++ {
					if i < lvl {
						ks[i] = vals[i]
					} else {
						ks[i] = xlsxFormulaStrVal("")
					}
				}
				pKey := ""
				if lvl-1 > 0 {
					pKey = tupleKey(vals[:lvl-1])
				}
				return pivotAxisSlot{kind: 1, level: lvl, keys: ks, exactKey: tupleKey(vals[:lvl]), parentLvl: lvl - 1, parentKey: pKey}
			}
			makeDetail := func(vals []xlsxFormulaValue) pivotAxisSlot {
				exKey := ""
				if nFields > 0 {
					exKey = tupleKey(vals)
				}
				pLvl, pKey := 0, ""
				if nFields >= 2 {
					pLvl = nFields - 1
					pKey = tupleKey(vals[:pLvl])
				}
				return pivotAxisSlot{kind: 0, level: nFields, keys: vals, exactKey: exKey, parentLvl: pLvl, parentKey: pKey}
			}
			needSub := enabled && (totDepth == 2 || totDepth == -2) && nFields >= 2
			if enabled && totDepth < 0 {
				slots = append(slots, makeGrand())
			}
			for i, it := range items {
				if needSub && totDepth == -2 {
					for lvl := 1; lvl < nFields; lvl++ {
						if i == 0 || tupleKey(it.vals[:lvl]) != tupleKey(items[i-1].vals[:lvl]) {
							slots = append(slots, makeSub(it.vals, lvl))
						}
					}
				}
				slots = append(slots, makeDetail(it.vals))
				if needSub && totDepth == 2 {
					for lvl := nFields - 1; lvl >= 1; lvl-- {
						if i == len(items)-1 || tupleKey(it.vals[:lvl]) != tupleKey(items[i+1].vals[:lvl]) {
							slots = append(slots, makeSub(it.vals, lvl))
						}
					}
				}
			}
			if enabled && totDepth > 0 {
				slots = append(slots, makeGrand())
			}
			return slots
		}
		rowSlots := buildAxisSlots(rKeys, nRF, rowTotDepth, hasRF)
		colSlots := buildAxisSlots(cKeys, nCF, colTotDepth, hasCF)
		subColsPerSlot := nF * nV
		multiAgg := subColsPerSlot > 1
		colHdrRows := max(1, nCF)
		extraMetaRows := 0
		if multiAgg {
			if nF > 1 && nV > 1 {
				extraMetaRows = 2
			} else {
				extraMetaRows = 1
			}
		}
		totalCols := nRF + len(colSlots)*subColsPerSlot
		var out [][]xlsxFormulaValue
		for hr := 0; hr < colHdrRows; hr++ {
			hRow := make([]xlsxFormulaValue, totalCols)
			for i := range hRow {
				hRow[i] = xlsxFormulaStrVal("")
			}
			if hr == colHdrRows-1 && extraMetaRows == 0 && hdrMode == 3 && hasRF {
				copy(hRow[:nRF], rfMat[0])
			}
			for ci, cs := range colSlots {
				baseCol := nRF + ci*subColsPerSlot
				if cs.kind == 2 {
					if hr == colHdrRows-1 {
						hRow[baseCol] = xlsxFormulaStrVal("Total")
					}
				} else if hr < len(cs.keys) {
					hRow[baseCol] = cs.keys[hr]
				}
			}
			out = append(out, hRow)
		}
		if extraMetaRows > 0 {
			if nF > 1 {
				fRow := make([]xlsxFormulaValue, totalCols)
				for i := range fRow {
					fRow[i] = xlsxFormulaStrVal("")
				}
				if extraMetaRows == 1 && hdrMode == 3 && hasRF {
					copy(fRow[:nRF], rfMat[0])
				}
				for ci := range colSlots {
					baseCol := nRF + ci*subColsPerSlot
					for fi, sp := range specs {
						for vc := 0; vc < nV; vc++ {
							fRow[baseCol+fi*nV+vc] = xlsxFormulaStrVal(sp.label)
						}
					}
				}
				out = append(out, fRow)
			}
			if nV > 1 {
				vRow := make([]xlsxFormulaValue, totalCols)
				for i := range vRow {
					vRow[i] = xlsxFormulaStrVal("")
				}
				if hdrMode == 3 && hasRF {
					copy(vRow[:nRF], rfMat[0])
				}
				for ci := range colSlots {
					baseCol := nRF + ci*subColsPerSlot
					for fi := 0; fi < nF; fi++ {
						for vc := 0; vc < nV; vc++ {
							if hdrMode == 3 {
								vRow[baseCol+fi*nV+vc] = valMat[0][vc]
							} else {
								vRow[baseCol+fi*nV+vc] = xlsxFormulaStrVal("Value " + strconv.Itoa(vc+1))
							}
						}
					}
				}
				out = append(out, vRow)
			}
		}
		getBucket := func(rLvl int, rKey string, cLvl int, cKey string, vc int) []xlsxFormulaValue {
			b := buckets[pivotPrefixKey{rLvl: rLvl, rKey: rKey, cLvl: cLvl, cKey: cKey}]
			if b == nil || vc >= len(b) {
				return nil
			}
			return b[vc]
		}
		denomBucketFor := func(rs, cs pivotAxisSlot, vc int) []xlsxFormulaValue {
			switch relTo {
			case 1:
				if cs.kind == 2 {
					return getBucket(0, "", 0, "", vc)
				}
				return getBucket(rs.level, rs.exactKey, 0, "", vc)
			case 2:
				return getBucket(0, "", 0, "", vc)
			case 3:
				if rs.kind == 2 {
					return getBucket(0, "", 0, "", vc)
				}
				if rs.parentLvl > 0 {
					return getBucket(rs.parentLvl, rs.parentKey, cs.level, cs.exactKey, vc)
				}
				return getBucket(0, "", cs.level, cs.exactKey, vc)
			case 4:
				if cs.kind == 2 {
					return getBucket(0, "", 0, "", vc)
				}
				if cs.parentLvl > 0 {
					return getBucket(rs.level, rs.exactKey, cs.parentLvl, cs.parentKey, vc)
				}
				return getBucket(rs.level, rs.exactKey, 0, "", vc)
			default:
				if rs.kind == 2 {
					return getBucket(0, "", 0, "", vc)
				}
				return getBucket(0, "", cs.level, cs.exactKey, vc)
			}
		}
		for _, rs := range rowSlots {
			row := make([]xlsxFormulaValue, totalCols)
			for i := range row {
				row[i] = xlsxFormulaStrVal("")
			}
			if nRF > 0 {
				copy(row[:nRF], rs.keys)
			}
			for ci, cs := range colSlots {
				baseCol := nRF + ci*subColsPerSlot
				for fi, sp := range specs {
					for vc := 0; vc < nV; vc++ {
						sub := getBucket(rs.level, rs.exactKey, cs.level, cs.exactKey, vc)
						if len(sub) == 0 && rs.kind == 0 && cs.kind == 0 {
							row[baseCol+fi*nV+vc] = xlsxFormulaValue{kind: xlsxValEmpty}
						} else {
							den := denomBucketFor(rs, cs, vc)
							row[baseCol+fi*nV+vc] = e.evalGroupAggSpec(sp, sub, den, sheetIdx, curRow, curCol)
						}
					}
				}
			}
			out = append(out, row)
		}
		return xlsxMatrixToArrayValue(out)
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnChineseReport 实现NUMBERSTRING、DATESTRING、DISPIMG、IMAGE与GETPIVOTDATA中文报表与透视函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 函数求值结果
func (e *xlsxFormulaEval) fnChineseReport(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	switch fn {
	case "DISPIMG":
		return xlsxFormulaStrVal("")
	case "IMAGE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if sv.kind == xlsxValErr {
			return sv
		}
		source := xlsxValToString(sv)
		if strings.TrimSpace(source) == "" {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		altText := ""
		if len(args) >= 2 && args[1] != nil && !args[1].isEmptyLit() {
			alt := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if alt.kind == xlsxValErr {
				return alt
			}
			altText = xlsxValToString(alt)
		}
		sizing := 0
		if len(args) >= 3 && args[2] != nil && !args[2].isEmptyLit() {
			szV := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			if szV.kind == xlsxValErr {
				return szV
			}
			if szV.kind != xlsxValEmpty {
				n, ec := xlsxValToNumber(szV)
				if ec != "" {
					return xlsxFormulaErrVal(ec)
				}
				sizing = int(math.Trunc(n))
				if sizing < 0 || sizing > 3 {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
			}
		}
		height, width := 0.0, 0.0
		hasHeight, hasWidth := false, false
		if len(args) >= 4 && args[3] != nil && !args[3].isEmptyLit() {
			hv := e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol))
			if hv.kind == xlsxValErr {
				return hv
			}
			if hv.kind != xlsxValEmpty {
				n, ec := xlsxValToNumber(hv)
				if ec != "" {
					return xlsxFormulaErrVal(ec)
				}
				hasHeight = true
				height = n
			}
		}
		if len(args) >= 5 && args[4] != nil && !args[4].isEmptyLit() {
			wv := e.derefScalar(e.evalExpr(args[4], sheetIdx, curRow, curCol))
			if wv.kind == xlsxValErr {
				return wv
			}
			if wv.kind != xlsxValEmpty {
				n, ec := xlsxValToNumber(wv)
				if ec != "" {
					return xlsxFormulaErrVal(ec)
				}
				hasWidth = true
				width = n
			}
		}
		if sizing == 3 {
			if !hasHeight || !hasWidth || height <= 0 || width <= 0 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
		} else if hasHeight || hasWidth {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if e.resolver != nil {
			if e.checkAbort(nil) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if ext, ok := e.resolver.(ExtendedFormulaResolver); ok {
				res, err := ext.ResolveImage(e.evalCtx(), source, altText, sizing, height, width)
				if e.checkAbort(err) {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				if err == nil {
					return xlsxAnyToFormulaValue(res, e.date1904)
				}
				if !errors.Is(err, errors.ErrUnsupported) {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
			}
			res, handled, err := e.resolver.ResolveFunction(e.evalCtx(), "IMAGE", []any{source, altText, sizing, height, width})
			if e.checkAbort(err) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if handled {
				if err != nil {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				return xlsxAnyToFormulaValue(res, e.date1904)
			}
		}
		return xlsxFormulaStrVal(altText)
	case "NUMBERSTRING":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nv, ec1 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol)))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		tv, ec2 := xlsxValToNumber(e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol)))
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if nv < 0 || math.IsNaN(nv) || math.IsInf(nv, 0) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		t := int(math.Trunc(tv))
		intStr := strconv.FormatFloat(math.Trunc(nv), 'f', 0, 64)
		switch t {
		case 1:
			return xlsxFormulaStrVal(strings.ReplaceAll(xlsxConvertIntegerDBNum(intStr, 1), "〇", "零"))
		case 2:
			return xlsxFormulaStrVal(xlsxConvertIntegerDBNum(intStr, 2))
		case 3:
			return xlsxFormulaStrVal(strings.ReplaceAll(xlsxReplaceDigitsDBNum(intStr, 1), "〇", "零"))
		default:
			return xlsxFormulaErrVal(xlsxErrValue)
		}
	case "DATESTRING":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		ser, ec := xlsxValToNumber(e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol)))
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if !e.date1904 && ser < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		y, mo, d, _, _, _, _ := xlsxSerialDateParts(ser, e.date1904)
		return xlsxFormulaStrVal(fmt.Sprintf("%02d年%02d月%02d日", y%100, mo, d))
	case "GETPIVOTDATA":
		if len(args) < 2 || len(args)%2 != 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		dfVal := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if dfVal.kind == xlsxValErr {
			return dfVal
		}
		dataFieldName := strings.TrimSpace(xlsxValToString(dfVal))
		ptRefVal := e.evalExpr(args[1], sheetIdx, curRow, curCol)
		if ptRefVal.kind != xlsxValRef {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		pSheetIdx := ptRefVal.ref.sheet
		if pSheetIdx < 0 || pSheetIdx >= len(e.sheets) || e.sheets[pSheetIdx] == nil {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		pSheet := e.sheets[pSheetIdx]
		var targetPT *PivotTable
		for pi := range pSheet.PivotTables {
			pt := &pSheet.PivotTables[pi]
			if ptRefVal.ref.startRow >= pt.Location.StartRow && ptRefVal.ref.startRow <= pt.Location.EndRow && ptRefVal.ref.startCol >= pt.Location.StartCol && ptRefVal.ref.startCol <= pt.Location.EndCol {
				targetPT = pt
				break
			}
		}
		if targetPT == nil {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		type kvCond struct {
			field string
			item  string
		}
		var conds []kvCond
		for i := 2; i+1 < len(args); i += 2 {
			fv := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
			iv := e.derefScalar(e.evalExpr(args[i+1], sheetIdx, curRow, curCol))
			if fv.kind == xlsxValErr {
				return fv
			}
			if iv.kind == xlsxValErr {
				return iv
			}
			conds = append(conds, kvCond{field: strings.TrimSpace(xlsxValToString(fv)), item: strings.TrimSpace(xlsxValToString(iv))})
		}
		srcSheet := pSheet
		if targetPT.SourceSheet != "" {
			if si, ok := e.sheetIndex[strings.ToLower(targetPT.SourceSheet)]; ok && si >= 0 && si < len(e.sheets) && e.sheets[si] != nil {
				srcSheet = e.sheets[si]
			}
		}
		srcRng, ok := xlsxParseRangeRef(targetPT.SourceRef)
		if !ok && targetPT.SourceTable != "" {
			for _, sh := range e.sheets {
				if sh == nil {
					continue
				}
				for ti := range sh.Tables {
					t := &sh.Tables[ti]
					if strings.EqualFold(t.Name, targetPT.SourceTable) || strings.EqualFold(t.DisplayName, targetPT.SourceTable) {
						srcSheet = sh
						srcRng = t.Ref
						if t.TotalsRowCount > 0 {
							srcRng.EndRow -= t.TotalsRowCount
						}
						ok = srcRng.EndRow >= srcRng.StartRow && srcRng.EndCol >= srcRng.StartCol
						break
					}
				}
				if ok {
					break
				}
			}
		}
		if !ok || srcSheet == nil {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		srcSheetIdx := -1
		for si, sh := range e.sheets {
			if sh == srcSheet {
				srcSheetIdx = si
				break
			}
		}
		readSrcVal := func(r, c int) xlsxFormulaValue {
			cell := srcSheet.Cell(r, c)
			if srcSheetIdx >= 0 && xlsxCellHasFormula(cell) {
				return e.evalCell(srcSheetIdx, r, c)
			}
			return e.cellToValue(cell)
		}
		readSrcText := func(r, c int) string {
			cell := srcSheet.Cell(r, c)
			if srcSheetIdx >= 0 && xlsxCellHasFormula(cell) {
				return strings.TrimSpace(xlsxValToString(e.evalCell(srcSheetIdx, r, c)))
			}
			return strings.TrimSpace(cell.Text)
		}
		headers := make(map[string]int)
		headerOrder := make([]string, 0, srcRng.EndCol-srcRng.StartCol+1)
		for c := srcRng.StartCol; c <= srcRng.EndCol; c++ {
			hdr := readSrcText(srcRng.StartRow, c)
			low := strings.ToLower(hdr)
			if low != "" {
				headers[low] = c
				headerOrder = append(headerOrder, hdr)
			}
		}
		calcMap := make(map[string]PivotCalculatedField, len(targetPT.CalculatedFields))
		for _, cf := range targetPT.CalculatedFields {
			if cf.Name != "" {
				calcMap[strings.ToLower(strings.TrimSpace(cf.Name))] = cf
			}
		}
		stripAggPrefix := func(s string) string {
			trimmed := strings.TrimSpace(s)
			for _, pfx := range []string{"sum of ", "average of ", "count of ", "max of ", "min of ", "product of ", "求和项:", "求和项：", "平均值项:", "平均值项：", "计数项:", "计数项："} {
				si, pi := 0, 0
				matched := true
				for pi < len(pfx) {
					if si >= len(trimmed) {
						matched = false
						break
					}
					sr, sn := utf8.DecodeRuneInString(trimmed[si:])
					pr, pn := utf8.DecodeRuneInString(pfx[pi:])
					if sr != pr && unicode.ToLower(sr) != unicode.ToLower(pr) {
						matched = false
						break
					}
					si += sn
					pi += pn
				}
				if matched {
					return strings.TrimSpace(trimmed[si:])
				}
			}
			return trimmed
		}
		aggType := "sum"
		valCol := -1
		var matchedCF *PivotCalculatedField
		var matchedDF *PivotDataField
		if cf, exists := calcMap[strings.ToLower(dataFieldName)]; exists {
			cp := cf
			matchedCF = &cp
		} else if cf, exists := calcMap[strings.ToLower(stripAggPrefix(dataFieldName))]; exists {
			cp := cf
			matchedCF = &cp
		}
		if colIdx, exists := headers[strings.ToLower(dataFieldName)]; exists {
			valCol = colIdx
		}
		for i := range targetPT.DataFields {
			df := &targetPT.DataFields[i]
			fName := ""
			if df.FieldIdx >= 0 && df.FieldIdx < len(targetPT.Fields) {
				fName = targetPT.Fields[df.FieldIdx].Name
			}
			if strings.EqualFold(df.Name, dataFieldName) || (fName != "" && strings.EqualFold(fName, dataFieldName)) || strings.EqualFold(stripAggPrefix(df.Name), dataFieldName) {
				matchedDF = df
				if df.Subtotal != "" {
					aggType = strings.ToLower(df.Subtotal)
				}
				if fName != "" {
					if cf, exists := calcMap[strings.ToLower(fName)]; exists {
						cp := cf
						matchedCF = &cp
					} else if colIdx, exists := headers[strings.ToLower(fName)]; exists {
						valCol = colIdx
					}
				} else if df.FieldIdx >= 0 && srcRng.StartCol+df.FieldIdx <= srcRng.EndCol {
					valCol = srcRng.StartCol + df.FieldIdx
				}
				break
			}
		}
		if matchedCF == nil && valCol < 0 {
			return xlsxFormulaErrVal(xlsxErrRef)
		}
		for _, cd := range conds {
			if _, exists := headers[strings.ToLower(cd.field)]; !exists {
				return xlsxFormulaErrVal(xlsxErrRef)
			}
		}
		resolveFieldCol := func(fi int) int {
			if fi >= 0 && fi < len(targetPT.Fields) && targetPT.Fields[fi].Name != "" {
				if cIdx, exists := headers[strings.ToLower(targetPT.Fields[fi].Name)]; exists {
					return cIdx
				}
			}
			if fi >= 0 && srcRng.StartCol+fi <= srcRng.EndCol {
				return srcRng.StartCol + fi
			}
			return -1
		}
		resolveFieldName := func(fi int) string {
			if fi >= 0 && fi < len(targetPT.Fields) && targetPT.Fields[fi].Name != "" {
				return targetPT.Fields[fi].Name
			}
			if fi >= 0 && fi < len(headerOrder) {
				return headerOrder[fi]
			}
			return ""
		}
		type colFilterRule struct {
			col  int
			want string
		}
		var pageRules []colFilterRule
		for fi, want := range targetPT.PageFilterValues {
			if want == "" {
				continue
			}
			if cIdx := resolveFieldCol(fi); cIdx >= 0 {
				pageRules = append(pageRules, colFilterRule{col: cIdx, want: want})
			}
		}
		type colMultiFilterRule struct {
			col     int
			allowed map[string]bool
		}
		var pageMultiRules []colMultiFilterRule
		for fi, wants := range targetPT.PageFilterMultiValues {
			if len(wants) == 0 {
				continue
			}
			if cIdx := resolveFieldCol(fi); cIdx >= 0 {
				am := make(map[string]bool, len(wants))
				for _, w := range wants {
					am[strings.ToLower(strings.TrimSpace(w))] = true
				}
				pageMultiRules = append(pageMultiRules, colMultiFilterRule{col: cIdx, allowed: am})
			}
		}
		type hiddenColRule struct {
			col    int
			hidden map[string]bool
		}
		var hiddenRules []hiddenColRule
		for fi, f := range targetPT.Fields {
			if len(f.HiddenItems) == 0 {
				continue
			}
			if cIdx := resolveFieldCol(fi); cIdx >= 0 {
				hm := make(map[string]bool, len(f.HiddenItems))
				for _, hi := range f.HiddenItems {
					hm[strings.ToLower(hi)] = true
				}
				hiddenRules = append(hiddenRules, hiddenColRule{col: cIdx, hidden: hm})
			}
		}
		collectMatchedRows := func(activeConds []kvCond) ([]int, bool) {
			var rows []int
			for r := srcRng.StartRow + 1; r <= srcRng.EndRow; r++ {
				if (r-srcRng.StartRow)&1023 == 0 && e.checkAbort(nil) {
					return nil, false
				}
				okRow := true
				for _, pr := range pageRules {
					if !strings.EqualFold(readSrcText(r, pr.col), pr.want) {
						okRow = false
						break
					}
				}
				if !okRow {
					continue
				}
				for _, pmr := range pageMultiRules {
					if !pmr.allowed[strings.ToLower(readSrcText(r, pmr.col))] {
						okRow = false
						break
					}
				}
				if !okRow {
					continue
				}
				for _, hr := range hiddenRules {
					if hr.hidden[strings.ToLower(readSrcText(r, hr.col))] {
						okRow = false
						break
					}
				}
				if !okRow {
					continue
				}
				for _, cd := range activeConds {
					cIdx := headers[strings.ToLower(cd.field)]
					if !strings.EqualFold(readSrcText(r, cIdx), cd.item) {
						okRow = false
						break
					}
				}
				if okRow {
					rows = append(rows, r)
				}
			}
			return rows, true
		}
		type calcCacheEntry struct {
			val float64
			ec  string
		}
		var evalCalcField func(cf PivotCalculatedField, rows []int, visiting map[string]bool, memo map[string]calcCacheEntry) (float64, string)
		evalCalcField = func(cf PivotCalculatedField, rows []int, visiting map[string]bool, memo map[string]calcCacheEntry) (float64, string) {
			if e.checkAbort(nil) {
				return 0, xlsxErrValue
			}
			ck := strings.ToLower(strings.TrimSpace(cf.Name))
			if cached, okC := memo[ck]; okC {
				return cached.val, cached.ec
			}
			if visiting[ck] {
				return 0, xlsxErrRef
			}
			visiting[ck] = true
			defer delete(visiting, ck)
			s := strings.TrimSpace(cf.Formula)
			s = strings.TrimPrefix(s, "=")
			var sb strings.Builder
			sb.Grow(len(s) + 16)
			aliasByField := make(map[string]string)
			frame := make(map[string]xlsxFormulaValue)
			seq := 0
			bindField := func(rawName string) (string, string, bool) {
				low := strings.ToLower(strings.TrimSpace(rawName))
				if al, okA := aliasByField[low]; okA {
					return al, "", true
				}
				if low == ck {
					return "", xlsxErrRef, true
				}
				if subCF, okCF := calcMap[low]; okCF {
					if visiting[low] {
						return "", xlsxErrRef, true
					}
					seq++
					al := "__PVCF_" + strconv.Itoa(seq)
					aliasByField[low] = al
					sv, sec := evalCalcField(subCF, rows, visiting, memo)
					if e.abortErr != nil {
						return "", xlsxErrValue, true
					}
					if sec == "" {
						frame[al] = xlsxFormulaNumVal(sv)
					} else {
						frame[al] = xlsxFormulaErrVal(sec)
					}
					return al, "", true
				}
				if colIdx, okH := headers[low]; okH {
					seq++
					al := "__PVCF_" + strconv.Itoa(seq)
					aliasByField[low] = al
					colSum := 0.0
					for ri, r := range rows {
						if ri&1023 == 0 && e.checkAbort(nil) {
							return "", xlsxErrValue, true
						}
						if n, ec := xlsxValToNumber(readSrcVal(r, colIdx)); ec == "" {
							colSum += n
						}
					}
					frame[al] = xlsxFormulaNumVal(colSum)
					return al, "", true
				}
				return "", "", false
			}
			n := len(s)
			for i := 0; i < n; {
				ch := s[i]
				if ch == '"' {
					start := i
					i++
					for i < n {
						if s[i] == '"' {
							i++
							if i < n && s[i] == '"' {
								i++
								continue
							}
							break
						}
						i++
					}
					sb.WriteString(s[start:i])
					continue
				}
				if ch == '\'' {
					start := i
					i++
					for i < n {
						if s[i] == '\'' {
							i++
							if i < n && s[i] == '\'' {
								i++
								continue
							}
							break
						}
						i++
					}
					unq := xlsxUnquoteSheetName(s[start:i])
					if al, bec, matched := bindField(unq); matched {
						if bec != "" {
							return 0, bec
						}
						sb.WriteString(al)
					} else {
						sb.WriteString(s[start:i])
					}
					continue
				}
				if ch == '_' || (ch >= 'A' && ch <= 'Z') || (ch >= 'a' && ch <= 'z') || ch >= 0x80 {
					start := i
					for i < n {
						c2 := s[i]
						if c2 == '_' || c2 == '.' || (c2 >= 'A' && c2 <= 'Z') || (c2 >= 'a' && c2 <= 'z') || (c2 >= '0' && c2 <= '9') || c2 >= 0x80 {
							i++
							continue
						}
						break
					}
					word := s[start:i]
					if i >= n || s[i] != '(' {
						if al, bec, matched := bindField(word); matched {
							if bec != "" {
								return 0, bec
							}
							sb.WriteString(al)
							continue
						}
					}
					sb.WriteString(word)
					continue
				}
				sb.WriteByte(ch)
				i++
			}
			rewritten := sb.String()
			toks := xlsxTokenizeFormulaIntoMode(rewritten, nil, false)
			var ast *xlsxExpr
			if len(toks) == 0 {
				ast = &xlsxExpr{kind: xlsxExprLit, litKind: xlsxValEmpty}
			} else {
				p := xlsxFormulaParser{tokens: toks}
				ast = p.parseCompare()
				if p.overflow {
					return 0, xlsxErrValue
				}
			}
			e.envStack = append(e.envStack, frame)
			prevDR, prevDC := e.refRowDelta, e.refColDelta
			e.refRowDelta, e.refColDelta = 0, 0
			res := e.derefScalar(e.evalExpr(ast, pSheetIdx, curRow, curCol))
			e.refRowDelta, e.refColDelta = prevDR, prevDC
			e.envStack = e.envStack[:len(e.envStack)-1]
			if e.abortErr != nil {
				return 0, xlsxErrValue
			}
			if res.kind == xlsxValErr {
				memo[ck] = calcCacheEntry{ec: res.str}
				return 0, res.str
			}
			nv, nec := xlsxValToNumber(res)
			if nec != "" {
				memo[ck] = calcCacheEntry{ec: nec}
				return 0, nec
			}
			memo[ck] = calcCacheEntry{val: nv}
			return nv, ""
		}
		evalBucket := func(activeConds []kvCond) (float64, string) {
			rows, okRows := collectMatchedRows(activeConds)
			if !okRows {
				return 0, xlsxErrValue
			}
			if len(rows) == 0 {
				return 0, xlsxErrRef
			}
			if matchedCF != nil {
				return evalCalcField(*matchedCF, rows, make(map[string]bool), make(map[string]calcCacheEntry))
			}
			var matched []float64
			countAll := 0
			for ri, r := range rows {
				if ri&1023 == 0 && e.checkAbort(nil) {
					return 0, xlsxErrValue
				}
				cv := readSrcVal(r, valCol)
				if cv.kind != xlsxValEmpty {
					countAll++
				}
				if n, ec := xlsxValToNumber(cv); ec == "" {
					matched = append(matched, n)
				}
			}
			if countAll == 0 && len(matched) == 0 {
				return 0, xlsxErrRef
			}
			switch aggType {
			case "count":
				return float64(countAll), ""
			case "countnums":
				return float64(len(matched)), ""
			case "average":
				if len(matched) == 0 {
					return 0, xlsxErrDiv0
				}
				s := 0.0
				for _, v := range matched {
					s += v
				}
				return s / float64(len(matched)), ""
			case "max":
				if len(matched) == 0 {
					return 0, ""
				}
				m := matched[0]
				for _, v := range matched[1:] {
					if v > m {
						m = v
					}
				}
				return m, ""
			case "min":
				if len(matched) == 0 {
					return 0, ""
				}
				m := matched[0]
				for _, v := range matched[1:] {
					if v < m {
						m = v
					}
				}
				return m, ""
			case "product":
				if len(matched) == 0 {
					return 0, ""
				}
				p := 1.0
				for _, v := range matched {
					p *= v
				}
				return p, ""
			case "stddev", "stdev":
				vr, ec := xlsxCalcVariance(matched, true)
				if ec != "" {
					return 0, ec
				}
				return math.Sqrt(vr), ""
			case "stddevp", "stdevp":
				vr, ec := xlsxCalcVariance(matched, false)
				if ec != "" {
					return 0, ec
				}
				return math.Sqrt(vr), ""
			case "var":
				return xlsxCalcVariance(matched, true)
			case "varp":
				return xlsxCalcVariance(matched, false)
			default:
				s := 0.0
				for _, v := range matched {
					s += v
				}
				return s, ""
			}
		}
		curVal, curEC := evalBucket(conds)
		if curEC != "" {
			return xlsxFormulaErrVal(curEC)
		}
		showAs := ""
		if matchedDF != nil {
			showAs = strings.ToLower(strings.TrimSpace(matchedDF.ShowDataAs))
		}
		if showAs == "" || showAs == "normal" {
			return xlsxFormulaNumVal(curVal)
		}
		rowFieldSet := make(map[string]bool, len(targetPT.RowFields))
		for _, fi := range targetPT.RowFields {
			if fn := resolveFieldName(fi); fn != "" {
				rowFieldSet[strings.ToLower(fn)] = true
			}
		}
		colFieldSet := make(map[string]bool, len(targetPT.ColFields))
		for _, fi := range targetPT.ColFields {
			if fn := resolveFieldName(fi); fn != "" {
				colFieldSet[strings.ToLower(fn)] = true
			}
		}
		filterCondsBySet := func(keep map[string]bool) []kvCond {
			var out []kvCond
			for _, cd := range conds {
				if keep[strings.ToLower(cd.field)] {
					out = append(out, cd)
				}
			}
			return out
		}
		dropFieldCond := func(dropName string) []kvCond {
			var out []kvCond
			for _, cd := range conds {
				if !strings.EqualFold(cd.field, dropName) {
					out = append(out, cd)
				}
			}
			return out
		}
		replaceFieldCond := func(fName, newItem string) []kvCond {
			out := make([]kvCond, len(conds))
			copy(out, conds)
			for i := range out {
				if strings.EqualFold(out[i].field, fName) {
					out[i].item = newItem
					return out
				}
			}
			return append(out, kvCond{field: fName, item: newItem})
		}
		orderedFieldItems := func(fi int, fName string) []string {
			if fi >= 0 && fi < len(targetPT.Fields) && len(targetPT.Fields[fi].Items) > 0 {
				hm := make(map[string]bool, len(targetPT.Fields[fi].HiddenItems))
				for _, h := range targetPT.Fields[fi].HiddenItems {
					hm[strings.ToLower(h)] = true
				}
				var items []string
				for _, it := range targetPT.Fields[fi].Items {
					if !hm[strings.ToLower(it)] {
						items = append(items, it)
					}
				}
				return items
			}
			cIdx, exists := headers[strings.ToLower(fName)]
			if !exists {
				return nil
			}
			seen := make(map[string]bool)
			var items []string
			matchedRows, okRows := collectMatchedRows(dropFieldCond(fName))
			if !okRows {
				return nil
			}
			for _, r := range matchedRows {
				txt := readSrcText(r, cIdx)
				low := strings.ToLower(txt)
				if !seen[low] {
					seen[low] = true
					items = append(items, txt)
				}
			}
			return items
		}
		pickBaseField := func() (int, string, string) {
			bfIdx := -1
			bfName := ""
			if matchedDF != nil && matchedDF.BaseField >= 0 {
				bfIdx = matchedDF.BaseField
				bfName = resolveFieldName(bfIdx)
			}
			if bfName == "" && len(targetPT.RowFields) > 0 {
				bfIdx = targetPT.RowFields[0]
				bfName = resolveFieldName(bfIdx)
			}
			if bfName == "" && len(conds) > 0 {
				bfName = conds[len(conds)-1].field
			}
			curItem := ""
			for _, cd := range conds {
				if strings.EqualFold(cd.field, bfName) {
					curItem = cd.item
					break
				}
			}
			return bfIdx, bfName, curItem
		}
		switch showAs {
		case "percentoftotal":
			tot, ec := evalBucket(nil)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			if tot == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(curVal / tot)
		case "percentofrow":
			tot, ec := evalBucket(filterCondsBySet(rowFieldSet))
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			if tot == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(curVal / tot)
		case "percentofcol":
			tot, ec := evalBucket(filterCondsBySet(colFieldSet))
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			if tot == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(curVal / tot)
		case "percentofparentrow", "percentofparentcol", "percentofparent":
			var parentConds []kvCond
			if showAs == "percentofparentrow" {
				lastIdx := -1
				for i, cd := range conds {
					if rowFieldSet[strings.ToLower(cd.field)] {
						lastIdx = i
					}
				}
				for i, cd := range conds {
					if i != lastIdx {
						parentConds = append(parentConds, cd)
					}
				}
			} else if showAs == "percentofparentcol" {
				lastIdx := -1
				for i, cd := range conds {
					if colFieldSet[strings.ToLower(cd.field)] {
						lastIdx = i
					}
				}
				for i, cd := range conds {
					if i != lastIdx {
						parentConds = append(parentConds, cd)
					}
				}
			} else {
				_, bfName, _ := pickBaseField()
				parentConds = dropFieldCond(bfName)
			}
			tot, ec := evalBucket(parentConds)
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			if tot == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(curVal / tot)
		case "difference", "percentdiff", "percent":
			bfIdx, bfName, curItem := pickBaseField()
			if bfName == "" {
				return xlsxFormulaErrVal(xlsxErrNA)
			}
			items := orderedFieldItems(bfIdx, bfName)
			baseItemIdx := 0
			if matchedDF != nil {
				baseItemIdx = matchedDF.BaseItem
			}
			targetItem := ""
			if baseItemIdx == 1048828 || baseItemIdx == 1048829 {
				pos := -1
				for i, it := range items {
					if strings.EqualFold(it, curItem) {
						pos = i
						break
					}
				}
				if baseItemIdx == 1048828 {
					pos--
				} else {
					pos++
				}
				if pos < 0 || pos >= len(items) {
					return xlsxFormulaErrVal(xlsxErrNA)
				}
				targetItem = items[pos]
			} else if baseItemIdx >= 0 && baseItemIdx < len(items) {
				targetItem = items[baseItemIdx]
			} else {
				return xlsxFormulaErrVal(xlsxErrNA)
			}
			baseVal, ec := evalBucket(replaceFieldCond(bfName, targetItem))
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			if showAs == "difference" {
				return xlsxFormulaNumVal(curVal - baseVal)
			}
			if baseVal == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			if showAs == "percentdiff" {
				return xlsxFormulaNumVal((curVal - baseVal) / baseVal)
			}
			return xlsxFormulaNumVal(curVal / baseVal)
		case "runtotal", "percentofrunningtotal":
			bfIdx, bfName, curItem := pickBaseField()
			if bfName == "" || curItem == "" {
				return xlsxFormulaErrVal(xlsxErrNA)
			}
			items := orderedFieldItems(bfIdx, bfName)
			runSum := 0.0
			found := false
			for _, it := range items {
				if v, ec := evalBucket(replaceFieldCond(bfName, it)); ec == "" {
					runSum += v
				}
				if strings.EqualFold(it, curItem) {
					found = true
					break
				}
			}
			if !found {
				return xlsxFormulaErrVal(xlsxErrNA)
			}
			if showAs == "runtotal" {
				return xlsxFormulaNumVal(runSum)
			}
			allTot, ec := evalBucket(dropFieldCond(bfName))
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
			if allTot == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(runSum / allTot)
		case "index":
			grand, ecG := evalBucket(nil)
			rowTot, ecR := evalBucket(filterCondsBySet(rowFieldSet))
			colTot, ecC := evalBucket(filterCondsBySet(colFieldSet))
			if ecG != "" {
				return xlsxFormulaErrVal(ecG)
			}
			if ecR != "" {
				return xlsxFormulaErrVal(ecR)
			}
			if ecC != "" {
				return xlsxFormulaErrVal(ecC)
			}
			denom := rowTot * colTot
			if denom == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal((curVal * grand) / denom)
		case "rankascending", "rankdescending":
			bfIdx, bfName, _ := pickBaseField()
			if bfName == "" {
				return xlsxFormulaErrVal(xlsxErrNA)
			}
			items := orderedFieldItems(bfIdx, bfName)
			rank := 1
			for _, it := range items {
				v, ec := evalBucket(replaceFieldCond(bfName, it))
				if ec != "" {
					continue
				}
				if showAs == "rankascending" {
					if v < curVal {
						rank++
					}
				} else if v > curVal {
					rank++
				}
			}
			return xlsxFormulaNumVal(float64(rank))
		default:
			return xlsxFormulaNumVal(curVal)
		}
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnEngineering 实现CONVERT单位换算、位运算、复数全族(24个)、误差函数、贝塞尔函数与阶跃工程函数族
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 工程函数计算结果
func (e *xlsxFormulaEval) fnEngineering(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	numArg := func(i int) (float64, string) {
		if i >= len(args) {
			return 0, xlsxErrValue
		}
		return xlsxValToNumber(e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol)))
	}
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
	const maxBitVal = float64((uint64(1) << 48) - 1)
	switch fn {
	case "CONVERT":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		fromU, ec1 := strArg(1)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		toU, ec2 := strArg(2)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if res, ok := xlsxConvertTemp(v, fromU, toU); ok {
			return xlsxFormulaNumVal(res)
		}
		d1, f1, ok1 := xlsxResolveConvertUnit(fromU)
		d2, f2, ok2 := xlsxResolveConvertUnit(toU)
		if !ok1 || !ok2 || d1 != d2 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		return xlsxFormulaNumVal(v * f1 / f2)
	case "BITAND", "BITOR", "BITXOR":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		a, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		b, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if a < 0 || b < 0 || a > maxBitVal || b > maxBitVal || a != math.Trunc(a) || b != math.Trunc(b) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		ua, ub := uint64(a), uint64(b)
		switch fn {
		case "BITAND":
			return xlsxFormulaNumVal(float64(ua & ub))
		case "BITOR":
			return xlsxFormulaNumVal(float64(ua | ub))
		default:
			return xlsxFormulaNumVal(float64(ua ^ ub))
		}
	case "BITLSHIFT", "BITRSHIFT":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		a, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		s, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if a < 0 || a > maxBitVal || a != math.Trunc(a) || math.Abs(s) > 53 || s != math.Trunc(s) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		ua := uint64(a)
		shift := int(s)
		if fn == "BITRSHIFT" {
			shift = -shift
		}
		if shift >= 0 {
			const maxBitU64 = (uint64(1) << 48) - 1
			if ua != 0 && (shift >= 48 || ua > (maxBitU64>>uint(shift))) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			res := ua << uint(shift)
			return xlsxFormulaNumVal(float64(res))
		}
		rsh := uint(-shift)
		if rsh >= 64 {
			return xlsxFormulaNumVal(0)
		}
		return xlsxFormulaNumVal(float64(ua >> rsh))
	case "DELTA":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		a, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		b := 0.0
		if len(args) >= 2 {
			var ec2 string
			b, ec2 = numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
		}
		if a == b {
			return xlsxFormulaNumVal(1)
		}
		return xlsxFormulaNumVal(0)
	case "GESTEP":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		a, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		step := 0.0
		if len(args) >= 2 {
			var ec2 string
			step, ec2 = numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
		}
		if a >= step {
			return xlsxFormulaNumVal(1)
		}
		return xlsxFormulaNumVal(0)
	case "ERF", "ERF.PRECISE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		lo, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if fn == "ERF" && len(args) >= 2 {
			hi, ec2 := numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
			return xlsxFormulaNumVal(math.Erf(hi) - math.Erf(lo))
		}
		return xlsxFormulaNumVal(math.Erf(lo))
	case "ERFC", "ERFC.PRECISE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Erfc(x))
	case "BESSELI", "BESSELJ", "BESSELK", "BESSELY":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		nf, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if math.IsNaN(nf) || math.IsInf(nf, 0) || nf < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		nTrunc := math.Trunc(nf)
		if (fn == "BESSELJ" || fn == "BESSELY") && nTrunc > 1e6 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if nTrunc > 1e7 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		n := int(nTrunc)
		switch fn {
		case "BESSELI":
			return xlsxFormulaNumVal(xlsxBesselI(x, n))
		case "BESSELJ":
			return xlsxFormulaNumVal(math.Jn(n, x))
		case "BESSELK":
			if x <= 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			kv, kerr := xlsxBesselKContext(e.ctx, x, n)
			if e.checkAbort(kerr) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			return xlsxFormulaNumVal(kv)
		default:
			if x <= 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(math.Yn(n, x))
		}
	case "COMPLEX":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		re, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		im, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		suf := "i"
		if len(args) >= 3 {
			s, ecs := strArg(2)
			if ecs != "" {
				return xlsxFormulaErrVal(ecs)
			}
			if s != "i" && s != "j" {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			suf = s
		}
		return xlsxFormulaStrVal(xlsxFormatComplex(complex(re, im), suf))
	case "IMSUM", "IMPRODUCT":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		var vals []complex128
		suf := "i"
		hasSuf := false
		collectC := func(v xlsxFormulaValue) string {
			if v.kind == xlsxValErr {
				return v.str
			}
			if v.kind == xlsxValEmpty {
				return ""
			}
			z, s, ok := xlsxParseComplex(xlsxValToString(v))
			if !ok {
				return xlsxErrNum
			}
			if !hasSuf && imag(z) != 0 {
				suf = s
				hasSuf = true
			}
			vals = append(vals, z)
			return ""
		}
		for _, a := range args {
			v := e.evalExpr(a, sheetIdx, curRow, curCol)
			if v.kind == xlsxValRef || v.kind == xlsxValArray {
				mat, ec := e.expandToMatrix(v)
				if ec != "" {
					return xlsxFormulaErrVal(ec)
				}
				for _, row := range mat {
					for _, cv := range row {
						if cec := collectC(cv); cec != "" {
							return xlsxFormulaErrVal(cec)
						}
					}
				}
			} else {
				if cec := collectC(e.derefScalar(v)); cec != "" {
					return xlsxFormulaErrVal(cec)
				}
			}
		}
		if fn == "IMSUM" {
			acc := complex(0, 0)
			for _, z := range vals {
				acc += z
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(acc, suf))
		}
		acc := complex(1, 0)
		for _, z := range vals {
			acc *= z
		}
		return xlsxFormulaStrVal(xlsxFormatComplex(acc, suf))
	case "IMSUB", "IMDIV":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		s1, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		s2, ec2 := strArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		z1, suf1, ok1 := xlsxParseComplex(s1)
		z2, suf2, ok2 := xlsxParseComplex(s2)
		if !ok1 || !ok2 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		suf := suf1
		if imag(z1) == 0 && imag(z2) != 0 {
			suf = suf2
		}
		if fn == "IMSUB" {
			return xlsxFormulaStrVal(xlsxFormatComplex(z1-z2, suf))
		}
		if z2 == 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaStrVal(xlsxFormatComplex(z1/z2, suf))
	case "IMPOWER":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		s1, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		p, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		z, suf, ok := xlsxParseComplex(s1)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		res := cmplx.Pow(z, complex(p, 0))
		if cmplx.IsNaN(res) || cmplx.IsInf(res) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
	default:
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		s1, ec1 := strArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		z, suf, ok := xlsxParseComplex(s1)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		switch fn {
		case "IMREAL":
			return xlsxFormulaNumVal(real(z))
		case "IMAGINARY":
			return xlsxFormulaNumVal(imag(z))
		case "IMABS":
			return xlsxFormulaNumVal(cmplx.Abs(z))
		case "IMARGUMENT":
			if z == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			return xlsxFormulaNumVal(cmplx.Phase(z))
		case "IMCONJUGATE":
			return xlsxFormulaStrVal(xlsxFormatComplex(cmplx.Conj(z), suf))
		case "IMSQRT":
			return xlsxFormulaStrVal(xlsxFormatComplex(cmplx.Sqrt(z), suf))
		case "IMEXP":
			res := cmplx.Exp(z)
			if cmplx.IsNaN(res) || cmplx.IsInf(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
		case "IMLN":
			if z == 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(cmplx.Log(z), suf))
		case "IMLOG10":
			if z == 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(cmplx.Log10(z), suf))
		case "IMLOG2":
			if z == 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(cmplx.Log(z)/complex(math.Ln2, 0), suf))
		case "IMSIN":
			res := cmplx.Sin(z)
			if cmplx.IsNaN(res) || cmplx.IsInf(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
		case "IMCOS":
			res := cmplx.Cos(z)
			if cmplx.IsNaN(res) || cmplx.IsInf(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
		case "IMTAN":
			res := cmplx.Tan(z)
			if cmplx.IsNaN(res) || cmplx.IsInf(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
		case "IMCSC":
			sn := cmplx.Sin(z)
			if sn == 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			res := 1 / sn
			if cmplx.IsNaN(res) || cmplx.IsInf(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
		case "IMSEC":
			cs := cmplx.Cos(z)
			if cs == 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			res := 1 / cs
			if cmplx.IsNaN(res) || cmplx.IsInf(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
		case "IMCOT":
			tn := cmplx.Tan(z)
			if tn == 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			res := 1 / tn
			if cmplx.IsNaN(res) || cmplx.IsInf(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
		case "IMSINH":
			res := cmplx.Sinh(z)
			if cmplx.IsNaN(res) || cmplx.IsInf(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
		case "IMCOSH":
			res := cmplx.Cosh(z)
			if cmplx.IsNaN(res) || cmplx.IsInf(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
		case "IMCSCH":
			sh := cmplx.Sinh(z)
			if sh == 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			res := 1 / sh
			if cmplx.IsNaN(res) || cmplx.IsInf(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
		case "IMSECH":
			ch := cmplx.Cosh(z)
			if ch == 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			res := 1 / ch
			if cmplx.IsNaN(res) || cmplx.IsInf(res) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaStrVal(xlsxFormatComplex(res, suf))
		}
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnMathExt 实现DEGREES/RADIANS、余切/余割/正割与双曲族、SQRTPI、FACTDOUBLE、SERIESSUM、MULTINOMIAL、MUNIT、SUMX2MY2/PY2/SUMXMY2及PRECISE舍入扩展数学函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 数学扩展计算结果
func (e *xlsxFormulaEval) fnMathExt(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	numArg := func(i int) (float64, string) {
		if i >= len(args) {
			return 0, xlsxErrValue
		}
		return xlsxValToNumber(e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol)))
	}
	switch fn {
	case "DEGREES":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(v * 180.0 / math.Pi)
	case "RADIANS":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(v * math.Pi / 180.0)
	case "COT":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		t := math.Tan(v)
		if t == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(1.0 / t)
	case "CSC":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		s := math.Sin(v)
		if s == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(1.0 / s)
	case "SEC":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		c := math.Cos(v)
		if c == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(1.0 / c)
	case "COTH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(1.0 / math.Tanh(v))
	case "CSCH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(1.0 / math.Sinh(v))
	case "SECH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(1.0 / math.Cosh(v))
	case "ACOT":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		res := math.Pi*0.5 - math.Atan(v)
		return xlsxFormulaNumVal(res)
	case "ACOTH":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if math.Abs(v) <= 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(0.5 * math.Log((v+1.0)/(v-1.0)))
	case "SQRTPI":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Sqrt(v * math.Pi))
	case "FACTDOUBLE":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if v < -1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		n := int(math.Trunc(v))
		if n <= 0 {
			return xlsxFormulaNumVal(1)
		}
		res := 1.0
		for k := n; k > 1; k -= 2 {
			res *= float64(k)
			if math.IsInf(res, 0) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
		}
		return xlsxFormulaNumVal(res)
	case "SERIESSUM":
		if len(args) < 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		n0, ec2 := numArg(1)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		m, ec3 := numArg(2)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		coeffs, ec4 := e.collectNumbers(args[3:4], sheetIdx, curRow, curCol, false)
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		sum := 0.0
		for i, a := range coeffs {
			p := n0 + float64(i)*m
			term := a * math.Pow(x, p)
			if math.IsNaN(term) || math.IsInf(term, 0) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			sum += term
		}
		return xlsxFormulaNumVal(sum)
	case "MULTINOMIAL":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		sumN := 0
		denLog := 0.0
		for _, v := range nums {
			if v < 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			iv := int(math.Trunc(v))
			sumN += iv
			lg, _ := math.Lgamma(float64(iv + 1))
			denLog += lg
		}
		numLog, _ := math.Lgamma(float64(sumN + 1))
		return xlsxFormulaNumVal(math.Round(math.Exp(numLog - denLog)))
	case "MUNIT":
		v, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if math.IsNaN(v) || math.IsInf(v, 0) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		t := math.Trunc(v)
		if t < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if t > 1000 || t > float64(xlsxMaxColIdx+1) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		dim := int(t)
		if dim > xlsxMaxArrayCells/dim {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		items := make([]xlsxFormulaValue, dim*dim)
		for r := 0; r < dim; r++ {
			for c := 0; c < dim; c++ {
				if r == c {
					items[r*dim+c] = xlsxFormulaNumVal(1)
				} else {
					items[r*dim+c] = xlsxFormulaNumVal(0)
				}
			}
		}
		return xlsxFormulaValue{kind: xlsxValArray, rows: dim, cols: dim, items: items}
	case "SUMX2MY2", "SUMX2PY2", "SUMXMY2":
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
		var flat1, flat2 []xlsxFormulaValue
		for _, r := range m1 {
			flat1 = append(flat1, r...)
		}
		for _, r := range m2 {
			flat2 = append(flat2, r...)
		}
		if len(flat1) != len(flat2) {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		sum := 0.0
		for i := range flat1 {
			if flat1[i].kind == xlsxValErr {
				return flat1[i]
			}
			if flat2[i].kind == xlsxValErr {
				return flat2[i]
			}
			if flat1[i].kind == xlsxValNum && flat2[i].kind == xlsxValNum {
				x, y := flat1[i].num, flat2[i].num
				switch fn {
				case "SUMX2MY2":
					sum += x*x - y*y
				case "SUMX2PY2":
					sum += x*x + y*y
				default:
					d := x - y
					sum += d * d
				}
			}
		}
		return xlsxFormulaNumVal(sum)
	case "CEILING.PRECISE", "ISO.CEILING", "FLOOR.PRECISE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		sig := 1.0
		if len(args) >= 2 {
			sv, ec2 := numArg(1)
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
			sig = math.Abs(sv)
		}
		if sig == 0 || x == 0 {
			return xlsxFormulaNumVal(0)
		}
		q := x / sig
		tol := math.Abs(q) * 1e-12
		if fn == "FLOOR.PRECISE" {
			return xlsxFormulaNumVal(math.Floor(q+tol) * sig)
		}
		return xlsxFormulaNumVal(math.Ceil(q-tol) * sig)
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnInfoExt 实现INFO、PHONETIC、BAHTTEXT、ENCODEURL与本地安全XML XPath求值FILTERXML
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 信息扩展计算结果
func (e *xlsxFormulaEval) fnInfoExt(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	switch fn {
	case "INFO":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if v.kind == xlsxValErr {
			return v
		}
		switch strings.ToLower(strings.TrimSpace(xlsxValToString(v))) {
		case "directory":
			return xlsxFormulaStrVal("./")
		case "numfile":
			return xlsxFormulaNumVal(float64(len(e.sheets)))
		case "origin":
			return xlsxFormulaStrVal("$A:$A$1")
		case "osversion":
			return xlsxFormulaStrVal("Windows (64-bit) NT 10.00")
		case "recalc":
			return xlsxFormulaStrVal("Automatic")
		case "release":
			return xlsxFormulaStrVal("16.0")
		case "system":
			return xlsxFormulaStrVal("pcdos")
		default:
			return xlsxFormulaErrVal(xlsxErrValue)
		}
	case "PHONETIC":
		if len(args) != 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.evalExpr(args[0], sheetIdx, curRow, curCol)
		if v.kind == xlsxValErr {
			return v
		}
		if v.kind != xlsxValRef {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		var sb strings.Builder
		appendCellPhonetic := func(cell Cell) {
			if cell.Phonetic != "" {
				sb.WriteString(cell.Phonetic)
				return
			}
			if !xlsxCellHasFormula(cell) && cell.Type == CellString {
				if cell.Raw != "" {
					sb.WriteString(cell.Raw)
				} else {
					sb.WriteString(cell.Text)
				}
			}
		}
		if v.ref.extLinkIdx > 0 {
			for _, el := range e.externalLinks {
				if el.Index == v.ref.extLinkIdx && v.ref.sheet >= 0 && v.ref.sheet < len(el.Sheets) {
					es := el.Sheets[v.ref.sheet]
					r0, c0, r1, c1 := v.ref.startRow, v.ref.startCol, v.ref.endRow, v.ref.endCol
					if r0 > r1 {
						r0, r1 = r1, r0
					}
					if c0 > c1 {
						c0, c1 = c1, c0
					}
					for r := r0; r <= r1; r++ {
						if cols, ok := es.Cells[r]; ok {
							for c := c0; c <= c1; c++ {
								if cell, ok2 := cols[c]; ok2 {
									appendCellPhonetic(cell)
								}
							}
						}
					}
					break
				}
			}
			return xlsxFormulaStrVal(sb.String())
		}
		for sOff := 0; sOff <= v.ref.sheetSpan; sOff++ {
			si := v.ref.sheet + sOff
			if si < 0 || si >= len(e.sheets) || e.sheets[si] == nil {
				return xlsxFormulaErrVal(xlsxErrRef)
			}
			sh := e.sheets[si]
			r0, c0, r1, c1 := e.clampRange(sh, v.ref)
			for r := r0; r <= r1; r++ {
				rowMap := sh.Rows[r]
				if rowMap == nil {
					continue
				}
				for c := c0; c <= c1; c++ {
					if cell, exists := rowMap[c]; exists {
						appendCellPhonetic(cell)
					}
				}
			}
		}
		return xlsxFormulaStrVal(sb.String())
	case "BAHTTEXT":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		n, ec := xlsxValToNumber(e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol)))
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaStrVal(xlsxNumberToBahtText(n))
	case "ENCODEURL":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		v := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if v.kind == xlsxValErr {
			return v
		}
		encoded := url.QueryEscape(xlsxValToString(v))
		encoded = strings.ReplaceAll(encoded, "+", "%20")
		encoded = strings.ReplaceAll(encoded, "%7E", "~")
		return xlsxFormulaStrVal(encoded)
	case "FILTERXML":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		xv := e.derefScalar(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if xv.kind == xlsxValErr {
			return xv
		}
		pv := e.derefScalar(e.evalExpr(args[1], sheetIdx, curRow, curCol))
		if pv.kind == xlsxValErr {
			return pv
		}
		matches, ok := xlsxEvalFilterXML(xlsxValToString(xv), xlsxValToString(pv))
		if !ok || len(matches) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if len(matches) == 1 {
			if fv, err := strconv.ParseFloat(strings.TrimSpace(matches[0]), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
				return xlsxFormulaNumVal(fv)
			}
			return xlsxFormulaStrVal(matches[0])
		}
		items := make([]xlsxFormulaValue, len(matches))
		for i, m := range matches {
			if fv, err := strconv.ParseFloat(strings.TrimSpace(m), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
				items[i] = xlsxFormulaNumVal(fv)
			} else {
				items[i] = xlsxFormulaStrVal(m)
			}
		}
		return xlsxFormulaValue{kind: xlsxValArray, rows: len(items), cols: 1, items: items}
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnFinancialExt 实现DB/FVSCHEDULE/ISPMT/PDURATION/RRI/COUP*/ACCRINT*/DURATION/DISC/TBILL*/DOLLAR*/AMOR*等扩展财务证券折旧函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 财务函数计算结果
func (e *xlsxFormulaEval) fnFinancialExt(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	numArg := func(i int) (float64, string) {
		if i >= len(args) {
			return 0, xlsxErrValue
		}
		return xlsxValToNumber(e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol)))
	}
	optNum := func(i int, def float64) (float64, string) {
		if i >= len(args) || args[i] == nil || args[i].isEmptyLit() {
			return def, ""
		}
		v := e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol))
		if v.kind == xlsxValEmpty {
			return def, ""
		}
		return xlsxValToNumber(v)
	}
	switch fn {
	case "DB":
		if len(args) < 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		cost, ec1 := numArg(0)
		salvage, ec2 := numArg(1)
		life, ec3 := numArg(2)
		period, ec4 := numArg(3)
		month, ec5 := optNum(4, 12)
		for _, ec := range []string{ec1, ec2, ec3, ec4, ec5} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		m := math.Trunc(month)
		per := int(math.Trunc(period))
		lf := int(math.Trunc(life))
		if cost < 0 || salvage < 0 || lf <= 0 || per <= 0 || m < 1 || m > 12 || (m == 12 && per > lf) || (m < 12 && per > lf+1) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if cost == 0 {
			return xlsxFormulaNumVal(0)
		}
		rate := 1.0 - math.Pow(salvage/cost, 1.0/float64(lf))
		rate = math.Round(rate*1000.0) / 1000.0
		total := 0.0
		dep := 0.0
		for p := 1; p <= per; p++ {
			if p == 1 {
				dep = cost * rate * m / 12.0
			} else if p == lf+1 {
				dep = (cost - total) * rate * (12.0 - m) / 12.0
			} else {
				dep = (cost - total) * rate
			}
			total += dep
		}
		return xlsxFormulaNumVal(dep)
	case "FVSCHEDULE":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		principal, ec1 := numArg(0)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		rates, ec2 := e.collectNumbers(args[1:2], sheetIdx, curRow, curCol, false)
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		res := principal
		for _, r := range rates {
			res *= (1.0 + r)
		}
		return xlsxFormulaNumVal(res)
	case "ISPMT":
		if len(args) < 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rate, ec1 := numArg(0)
		per, ec2 := numArg(1)
		nper, ec3 := numArg(2)
		pv, ec4 := numArg(3)
		for _, ec := range []string{ec1, ec2, ec3, ec4} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		if nper == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		return xlsxFormulaNumVal(-pv * rate * (1.0 - per/nper))
	case "PDURATION":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rate, ec1 := numArg(0)
		pv, ec2 := numArg(1)
		fv, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		if rate <= 0 || pv <= 0 || fv <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal((math.Log(fv) - math.Log(pv)) / math.Log(1.0+rate))
	case "RRI":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nper, ec1 := numArg(0)
		pv, ec2 := numArg(1)
		fv, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		if nper <= 0 || pv == 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if fv == 0 {
			return xlsxFormulaNumVal(-1)
		}
		ratio := fv / pv
		if ratio < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Pow(ratio, 1.0/nper) - 1.0)
	case "DOLLARDE", "DOLLARFR":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		val, ec1 := numArg(0)
		fracRaw, ec2 := numArg(1)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		frac := math.Trunc(fracRaw)
		if frac < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if frac == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		if frac < 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		pow10 := math.Pow(10.0, math.Ceil(math.Log10(frac)))
		if frac == 1 {
			pow10 = 1.0
		}
		sign := 1.0
		if val < 0 {
			sign = -1.0
			val = -val
		}
		intPart := math.Floor(val)
		fracPart := val - intPart
		if fn == "DOLLARDE" {
			return xlsxFormulaNumVal(sign * (intPart + fracPart*pow10/frac))
		}
		return xlsxFormulaNumVal(sign * (intPart + fracPart*frac/pow10))
	case "COUPDAYBS", "COUPDAYS", "COUPDAYSNC", "COUPNCD", "COUPNUM", "COUPPCD":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		settlement, ec1 := numArg(0)
		maturity, ec2 := numArg(1)
		freqF, ec3 := numArg(2)
		basisF, ec4 := optNum(3, 0)
		for _, ec := range []string{ec1, ec2, ec3, ec4} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		pcd, ncd, n, eDays, aDays, dscDays, ok := xlsxCouponSchedule(settlement, maturity, int(math.Trunc(freqF)), int(math.Trunc(basisF)), e.date1904)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		switch fn {
		case "COUPDAYBS":
			return xlsxFormulaNumVal(aDays)
		case "COUPDAYS":
			return xlsxFormulaNumVal(eDays)
		case "COUPDAYSNC":
			return xlsxFormulaNumVal(dscDays)
		case "COUPNCD":
			return xlsxFormulaNumVal(xlsxTimeToSerial(ncd, e.date1904))
		case "COUPNUM":
			return xlsxFormulaNumVal(float64(n))
		default:
			return xlsxFormulaNumVal(xlsxTimeToSerial(pcd, e.date1904))
		}
	case "ACCRINT":
		if len(args) < 6 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		issue, ec1 := numArg(0)
		firstInt, ec2 := numArg(1)
		settlement, ec3 := numArg(2)
		rate, ec4 := numArg(3)
		par, ec5 := optNum(4, 1000)
		freqF, ec6 := numArg(5)
		basisF, ec7 := optNum(6, 0)
		for _, ec := range []string{ec1, ec2, ec3, ec4, ec5, ec6, ec7} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		calcMethod := true
		if len(args) >= 8 {
			cv := e.derefScalar(e.evalExpr(args[7], sheetIdx, curRow, curCol))
			if cv.kind == xlsxValErr {
				return cv
			}
			if cv.kind != xlsxValEmpty {
				b, bec := xlsxValToBool(cv)
				if bec != "" {
					return xlsxFormulaErrVal(bec)
				}
				calcMethod = b
			}
		}
		freq := int(math.Trunc(freqF))
		basis := int(math.Trunc(basisF))
		if rate <= 0 || par <= 0 || (freq != 1 && freq != 2 && freq != 4) || basis < 0 || basis > 4 || math.Floor(settlement) <= math.Floor(issue) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		startDate := issue
		if !calcMethod && math.Floor(settlement) > math.Floor(firstInt) {
			startDate = firstInt
		}
		toUTCDate := func(ser float64) time.Time {
			t := xlsxSerialToTime(math.Floor(ser), e.date1904)
			return time.Date(t.Year(), t.Month(), t.Day(), 0, 0, 0, 0, time.UTC)
		}
		tStart := toUTCDate(startDate)
		tSettle := toUTCDate(settlement)
		tFirst := toUTCDate(firstInt)
		if !tSettle.After(tStart) {
			return xlsxFormulaNumVal(0)
		}
		stepM := 12 / freq
		fcEOM := tFirst.Day() == xlsxDaysInMonth(tFirst.Year(), tFirst.Month())
		const maxCouponIter = 40000
		var qDates []time.Time
		if tStart.Before(tFirst) {
			qRev := []time.Time{tFirst}
			for k := 1; k <= maxCouponIter; k++ {
				prev := xlsxAddMonthsEOM(tFirst, -k*stepM, fcEOM)
				qRev = append(qRev, prev)
				if !prev.After(tStart) {
					break
				}
			}
			if qRev[len(qRev)-1].After(tStart) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			qDates = make([]time.Time, len(qRev))
			for i := range qRev {
				qDates[i] = qRev[len(qRev)-1-i]
			}
		} else {
			qDates = []time.Time{tFirst}
		}
		lastQ := qDates[len(qDates)-1]
		if tSettle.After(lastQ) {
			for k := 1; k <= maxCouponIter; k++ {
				nextQ := xlsxAddMonthsEOM(tFirst, k*stepM, fcEOM)
				qDates = append(qDates, nextQ)
				if !nextQ.Before(tSettle) {
					break
				}
			}
			if qDates[len(qDates)-1].Before(tSettle) {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
		}
		totalFrac := 0.0
		for i := 1; i < len(qDates); i++ {
			qPrev := qDates[i-1]
			qNext := qDates[i]
			segStart := qPrev
			if tStart.After(segStart) {
				segStart = tStart
			}
			segEnd := qNext
			if tSettle.Before(segEnd) {
				segEnd = tSettle
			}
			if !segEnd.After(segStart) {
				continue
			}
			nl := xlsxQuasiPeriodDays(qPrev, qNext, freq, basis)
			if nl <= 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			totalFrac += xlsxDayCountDiff(segStart, segEnd, basis) / nl
		}
		return xlsxFormulaNumVal(par * (rate / float64(freq)) * totalFrac)
	case "ACCRINTM":
		if len(args) < 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		issue, ec1 := numArg(0)
		settlement, ec2 := numArg(1)
		rate, ec3 := numArg(2)
		par, ec4 := numArg(3)
		basisF, ec5 := optNum(4, 0)
		for _, ec := range []string{ec1, ec2, ec3, ec4, ec5} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		basis := int(math.Trunc(basisF))
		if rate <= 0 || par <= 0 || basis < 0 || basis > 4 || math.Floor(settlement) <= math.Floor(issue) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		yf, yec := xlsxYearFrac(issue, settlement, basis, e.date1904)
		if yec != "" {
			return xlsxFormulaErrVal(yec)
		}
		return xlsxFormulaNumVal(par * rate * yf)
	case "DURATION", "MDURATION":
		if len(args) < 5 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		settlement, ec1 := numArg(0)
		maturity, ec2 := numArg(1)
		coupon, ec3 := numArg(2)
		yld, ec4 := numArg(3)
		freqF, ec5 := numArg(4)
		basisF, ec6 := optNum(5, 0)
		for _, ec := range []string{ec1, ec2, ec3, ec4, ec5, ec6} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		freq := int(math.Trunc(freqF))
		basis := int(math.Trunc(basisF))
		if coupon < 0 || yld < 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		_, _, n, eDays, _, dscDays, ok := xlsxCouponSchedule(settlement, maturity, freq, basis, e.date1904)
		if !ok || eDays <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		ff := float64(freq)
		frac := dscDays / eDays
		base := 1.0 + yld/ff
		cpn := 100.0 * coupon / ff
		pvSum := 0.0
		tPvSum := 0.0
		for k := 1; k <= n; k++ {
			tPer := float64(k-1) + frac
			cf := cpn
			if k == n {
				cf += 100.0
			}
			pv := cf / math.Pow(base, tPer)
			pvSum += pv
			tPvSum += (tPer / ff) * pv
		}
		if pvSum == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		mac := tPvSum / pvSum
		if fn == "MDURATION" {
			return xlsxFormulaNumVal(mac / base)
		}
		return xlsxFormulaNumVal(mac)
	case "DISC", "INTRATE", "PRICEDISC", "YIELDDISC":
		if len(args) < 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		settlement, ec1 := numArg(0)
		maturity, ec2 := numArg(1)
		a3, ec3 := numArg(2)
		redemption, ec4 := numArg(3)
		basisF, ec5 := optNum(4, 0)
		for _, ec := range []string{ec1, ec2, ec3, ec4, ec5} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		basis := int(math.Trunc(basisF))
		if a3 <= 0 || redemption <= 0 || basis < 0 || basis > 4 || math.Floor(settlement) >= math.Floor(maturity) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		yf, yec := xlsxYearFrac(settlement, maturity, basis, e.date1904)
		if yec != "" || yf <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		switch fn {
		case "DISC":
			return xlsxFormulaNumVal((redemption - a3) / redemption / yf)
		case "INTRATE":
			return xlsxFormulaNumVal((redemption - a3) / a3 / yf)
		case "PRICEDISC":
			return xlsxFormulaNumVal(redemption - a3*redemption*yf)
		default:
			return xlsxFormulaNumVal((redemption - a3) / a3 / yf)
		}
	case "PRICEMAT", "YIELDMAT":
		if len(args) < 5 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		settlement, ec1 := numArg(0)
		maturity, ec2 := numArg(1)
		issue, ec3 := numArg(2)
		rate, ec4 := numArg(3)
		a5, ec5 := numArg(4)
		basisF, ec6 := optNum(5, 0)
		for _, ec := range []string{ec1, ec2, ec3, ec4, ec5, ec6} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		basis := int(math.Trunc(basisF))
		if rate < 0 || (fn == "PRICEMAT" && a5 < 0) || (fn == "YIELDMAT" && a5 <= 0) || basis < 0 || basis > 4 || math.Floor(settlement) >= math.Floor(maturity) || math.Floor(issue) > math.Floor(settlement) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		yfSM, ecSM := xlsxYearFrac(settlement, maturity, basis, e.date1904)
		yfIM, ecIM := xlsxYearFrac(issue, maturity, basis, e.date1904)
		yfIS, ecIS := xlsxYearFrac(issue, settlement, basis, e.date1904)
		if ecSM != "" || ecIM != "" || ecIS != "" || yfSM <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if fn == "PRICEMAT" {
			return xlsxFormulaNumVal(100.0*(1.0+yfIM*rate)/(1.0+yfSM*a5) - 100.0*yfIS*rate)
		}
		denom := a5 + 100.0*yfIS*rate
		if denom <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(((100.0*(1.0+yfIM*rate))/denom - 1.0) / yfSM)
	case "TBILLPRICE", "TBILLYIELD", "TBILLEQ":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		settlement, ec1 := numArg(0)
		maturity, ec2 := numArg(1)
		a3, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		dsm := math.Floor(maturity) - math.Floor(settlement)
		if a3 <= 0 || dsm <= 0 || dsm > 366 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		switch fn {
		case "TBILLPRICE":
			pr := 100.0 * (1.0 - a3*dsm/360.0)
			if pr <= 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(pr)
		case "TBILLYIELD":
			return xlsxFormulaNumVal(((100.0 - a3) / a3) * (360.0 / dsm))
		default:
			if dsm <= 182 {
				denom := 360.0 - a3*dsm
				if denom <= 0 {
					return xlsxFormulaErrVal(xlsxErrNum)
				}
				return xlsxFormulaNumVal((365.0 * a3) / denom)
			}
			pr := 100.0 * (1.0 - a3*dsm/360.0)
			if pr <= 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			t := dsm / 365.0
			a := t - 0.5
			b := 2.0 * t
			c := 2.0 * (1.0 - 100.0/pr)
			disc := b*b - 4.0*a*c
			if disc < 0 || a == 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal((-b + math.Sqrt(disc)) / (2.0 * a))
		}
	case "AMORLINC", "AMORDEGRC":
		if len(args) < 6 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		cost, ec1 := numArg(0)
		datePurch, ec2 := numArg(1)
		firstPer, ec3 := numArg(2)
		salvage, ec4 := numArg(3)
		periodF, ec5 := numArg(4)
		rate, ec6 := numArg(5)
		basisF, ec7 := optNum(6, 0)
		for _, ec := range []string{ec1, ec2, ec3, ec4, ec5, ec6, ec7} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		period := int(math.Trunc(periodF))
		basis := int(math.Trunc(basisF))
		if cost < 0 || salvage < 0 || salvage > cost || period < 0 || rate <= 0 || basis < 0 || basis > 4 || basis == 2 || math.Floor(datePurch) > math.Floor(firstPer) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		yf0, yec := xlsxYearFrac(datePurch, firstPer, basis, e.date1904)
		if yec != "" {
			return xlsxFormulaErrVal(yec)
		}
		if fn == "AMORLINC" {
			d0 := cost * rate * yf0
			if period == 0 {
				return xlsxFormulaNumVal(math.Min(d0, cost-salvage))
			}
			rem := cost - salvage - d0
			if rem <= 0 {
				return xlsxFormulaNumVal(0)
			}
			step := cost * rate
			rem -= float64(period-1) * step
			if rem <= 0 {
				return xlsxFormulaNumVal(0)
			}
			return xlsxFormulaNumVal(math.Min(step, rem))
		}
		assetLife := 1.0 / rate
		coeff := 1.0
		switch {
		case assetLife >= 3 && assetLife < 5:
			coeff = 1.5
		case assetLife >= 5 && assetLife <= 6:
			coeff = 2.0
		case assetLife > 6:
			coeff = 2.5
		}
		effRate := rate * coeff
		dep0 := math.Round(cost * effRate * yf0)
		if maxDep := cost - salvage; dep0 > maxDep {
			dep0 = math.Max(0, maxDep)
		}
		if period == 0 {
			return xlsxFormulaNumVal(dep0)
		}
		remVal := cost - dep0
		totalLife := int(math.Round(assetLife))
		var curDep float64
		for p := 1; p <= period; p++ {
			left := totalLife - p
			if left <= 0 {
				curDep = 0
				break
			}
			if left == 2 {
				curDep = math.Round(remVal * 0.5)
			} else if left == 1 {
				curDep = math.Round(remVal)
			} else {
				curDep = math.Round(remVal * effRate)
			}
			if remVal-curDep < salvage {
				curDep = math.Max(0, math.Round(remVal-salvage))
			}
			remVal -= curDep
		}
		return xlsxFormulaNumVal(curDep)
	case "ODDFPRICE", "ODDFYIELD":
		if len(args) < 8 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		settle, ec1 := numArg(0)
		mat, ec2 := numArg(1)
		issue, ec3 := numArg(2)
		firstCpn, ec4 := numArg(3)
		rate, ec5 := numArg(4)
		arg5, ec6 := numArg(5)
		redemp, ec7 := numArg(6)
		freqF, ec8 := numArg(7)
		basisF, ec9 := optNum(8, 0)
		for _, ec := range []string{ec1, ec2, ec3, ec4, ec5, ec6, ec7, ec8, ec9} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		freq := int(math.Trunc(freqF))
		basis := int(math.Trunc(basisF))
		if fn == "ODDFPRICE" {
			if arg5 < 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			p, ok := xlsxOddFirstCouponPriceCore(settle, mat, issue, firstCpn, rate, arg5, redemp, freq, basis, e.date1904)
			if !ok {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(p)
		}
		y, ok := xlsxOddFirstCouponYield(settle, mat, issue, firstCpn, rate, arg5, redemp, freq, basis, e.date1904)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(y)
	case "ODDLPRICE", "ODDLYIELD":
		if len(args) < 7 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		settle, ec1 := numArg(0)
		mat, ec2 := numArg(1)
		lastInt, ec3 := numArg(2)
		rate, ec4 := numArg(3)
		arg4, ec5 := numArg(4)
		redemp, ec6 := numArg(5)
		freqF, ec7 := numArg(6)
		basisF, ec8 := optNum(7, 0)
		for _, ec := range []string{ec1, ec2, ec3, ec4, ec5, ec6, ec7, ec8} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		freq := int(math.Trunc(freqF))
		basis := int(math.Trunc(basisF))
		if fn == "ODDLPRICE" {
			p, ok := xlsxOddLastCouponPrice(settle, mat, lastInt, rate, arg4, redemp, freq, basis, e.date1904)
			if !ok {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(p)
		}
		y, ok := xlsxOddLastCouponYield(settle, mat, lastInt, rate, arg4, redemp, freq, basis, e.date1904)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(y)
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// fnStatsExt 实现F/BETA/GAMMA/EXPON/LOGNORM/WEIBULL/HYPGEOM/NEGBINOM/假设检验/置信区间/偏度峰度/ETS预测/LOGEST等扩展统计函数
// 入参: fn 规范化大写函数名, args 参数AST切片, sheetIdx 当前工作表0基索引, curRow 当前单元格0基行号, curCol 当前单元格0基列号
// 返回: xlsxFormulaValue 统计函数计算结果
func (e *xlsxFormulaEval) fnStatsExt(fn string, args []*xlsxExpr, sheetIdx, curRow, curCol int) xlsxFormulaValue {
	numArg := func(i int) (float64, string) {
		if i >= len(args) {
			return 0, xlsxErrValue
		}
		return xlsxValToNumber(e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol)))
	}
	boolArg := func(i int) (bool, string) {
		if i >= len(args) {
			return false, xlsxErrValue
		}
		return xlsxValToBool(e.derefScalar(e.evalExpr(args[i], sheetIdx, curRow, curCol)))
	}
	logChoose := func(n, k float64) float64 {
		ln, _ := math.Lgamma(n + 1.0)
		lk, _ := math.Lgamma(k + 1.0)
		lnk, _ := math.Lgamma(n - k + 1.0)
		return ln - lk - lnk
	}
	collectValuesA := func(list []*xlsxExpr) ([]float64, string) {
		var nums []float64
		addVal := func(v xlsxFormulaValue, fromRef bool) string {
			switch v.kind {
			case xlsxValErr:
				return v.str
			case xlsxValNum:
				nums = append(nums, v.num)
			case xlsxValBool:
				if v.bval {
					nums = append(nums, 1)
				} else {
					nums = append(nums, 0)
				}
			case xlsxValStr:
				if fromRef {
					nums = append(nums, 0)
				} else {
					nv, ec := xlsxValToNumber(v)
					if ec != "" {
						return ec
					}
					nums = append(nums, nv)
				}
			}
			return ""
		}
		for _, arg := range list {
			v := e.evalExpr(arg, sheetIdx, curRow, curCol)
			if v.kind == xlsxValErr {
				return nil, v.str
			}
			if v.kind == xlsxValRef || v.kind == xlsxValRefList {
				refs := []xlsxCellRange{v.ref}
				if v.kind == xlsxValRefList {
					refs = v.refs
				}
				for _, rng := range refs {
					for sOff := 0; sOff <= rng.sheetSpan; sOff++ {
						if rng.extLinkIdx > 0 {
							for r := rng.startRow; r <= rng.endRow; r++ {
								for c := rng.startCol; c <= rng.endCol; c++ {
									if ec := addVal(e.evalRangeCell(rng, 0, r, c), true); ec != "" {
										return nil, ec
									}
								}
							}
							continue
						}
						si := rng.sheet + sOff
						if si < 0 || si >= len(e.sheets) || e.sheets[si] == nil {
							return nil, xlsxErrRef
						}
						sh := e.sheets[si]
						r0, c0, r1, c1 := e.clampRange(sh, rng)
						for r := r0; r <= r1; r++ {
							for c := c0; c <= c1; c++ {
								if ec := addVal(e.evalCell(si, r, c), true); ec != "" {
									return nil, ec
								}
							}
						}
					}
				}
				continue
			}
			if v.kind == xlsxValArray {
				for _, it := range v.items {
					if ec := addVal(it, true); ec != "" {
						return nil, ec
					}
				}
				continue
			}
			if ec := addVal(v, false); ec != "" {
				return nil, ec
			}
		}
		return nums, ""
	}
	switch fn {
	case "F.DIST", "F.DIST.RT", "FDIST":
		if fn == "F.DIST" {
			if len(args) < 4 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			x, ec1 := numArg(0)
			d1, ec2 := numArg(1)
			d2, ec3 := numArg(2)
			cum, ec4 := boolArg(3)
			for _, ec := range []string{ec1, ec2, ec3, ec4} {
				if ec != "" {
					return xlsxFormulaErrVal(ec)
				}
			}
			d1 = math.Trunc(d1)
			d2 = math.Trunc(d2)
			if x < 0 || d1 < 1 || d2 < 1 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			if cum {
				if x == 0 {
					return xlsxFormulaNumVal(0)
				}
				return xlsxFormulaNumVal(xlsxRegIncompleteBeta(d1*0.5, d2*0.5, (d1*x)/(d1*x+d2)))
			}
			if x == 0 {
				if d1 == 2 {
					return xlsxFormulaNumVal(1)
				}
				if d1 > 2 {
					return xlsxFormulaNumVal(0)
				}
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			l12, _ := math.Lgamma((d1 + d2) * 0.5)
			l1, _ := math.Lgamma(d1 * 0.5)
			l2, _ := math.Lgamma(d2 * 0.5)
			logPDF := l12 - l1 - l2 + (d1*0.5)*math.Log(d1/d2) + (d1*0.5-1.0)*math.Log(x) - ((d1+d2)*0.5)*math.Log(1.0+(d1/d2)*x)
			return xlsxFormulaNumVal(math.Exp(logPDF))
		}
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		d1, ec2 := numArg(1)
		d2, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		d1 = math.Trunc(d1)
		d2 = math.Trunc(d2)
		if x < 0 || d1 < 1 || d2 < 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if x == 0 {
			return xlsxFormulaNumVal(1)
		}
		return xlsxFormulaNumVal(xlsxRegIncompleteBeta(d2*0.5, d1*0.5, d2/(d2+d1*x)))
	case "F.INV", "F.INV.RT", "FINV":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		p, ec1 := numArg(0)
		d1, ec2 := numArg(1)
		d2, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		d1 = math.Trunc(d1)
		d2 = math.Trunc(d2)
		if p <= 0 || p >= 1 || d1 < 1 || d2 < 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		lp := p
		if fn != "F.INV" {
			lp = 1.0 - p
		}
		res, ok := xlsxFInv(lp, d1, d2)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(res)
	case "F.TEST", "FTEST":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		a1, ec1 := e.collectNumbers(args[0:1], sheetIdx, curRow, curCol, false)
		a2, ec2 := e.collectNumbers(args[1:2], sheetIdx, curRow, curCol, false)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if len(a1) < 2 || len(a2) < 2 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		v1, vec1 := xlsxCalcVariance(a1, true)
		v2, vec2 := xlsxCalcVariance(a2, true)
		if vec1 != "" || vec2 != "" || v1 == 0 || v2 == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		f := v1 / v2
		d1 := float64(len(a1) - 1)
		d2 := float64(len(a2) - 1)
		rt := xlsxRegIncompleteBeta(d2*0.5, d1*0.5, d2/(d2+d1*f))
		p := 2.0 * math.Min(rt, 1.0-rt)
		if p > 1.0 {
			p = 1.0
		}
		return xlsxFormulaNumVal(p)
	case "BETA.DIST", "BETADIST":
		isNew := fn == "BETA.DIST"
		minArgs := 3
		if isNew {
			minArgs = 4
		}
		if len(args) < minArgs {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		a, ec2 := numArg(1)
		b, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		cum := true
		loIdx := 3
		if isNew {
			var cec string
			cum, cec = boolArg(3)
			if cec != "" {
				return xlsxFormulaErrVal(cec)
			}
			loIdx = 4
		}
		lo, hi := 0.0, 1.0
		if len(args) > loIdx && args[loIdx] != nil && !args[loIdx].isEmptyLit() {
			var lec string
			lo, lec = numArg(loIdx)
			if lec != "" {
				return xlsxFormulaErrVal(lec)
			}
		}
		if len(args) > loIdx+1 && args[loIdx+1] != nil && !args[loIdx+1].isEmptyLit() {
			var hec string
			hi, hec = numArg(loIdx + 1)
			if hec != "" {
				return xlsxFormulaErrVal(hec)
			}
		}
		if a <= 0 || b <= 0 || lo >= hi || x < lo || x > hi {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		u := (x - lo) / (hi - lo)
		if cum {
			return xlsxFormulaNumVal(xlsxRegIncompleteBeta(a, b, u))
		}
		if u == 0 || u == 1 {
			if (u == 0 && a == 1) || (u == 1 && b == 1) {
				if u == 0 {
					return xlsxFormulaNumVal(b / (hi - lo))
				}
				return xlsxFormulaNumVal(a / (hi - lo))
			}
			if (u == 0 && a > 1) || (u == 1 && b > 1) {
				return xlsxFormulaNumVal(0)
			}
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		la, _ := math.Lgamma(a)
		lb, _ := math.Lgamma(b)
		lab, _ := math.Lgamma(a + b)
		pdf := math.Exp(lab-la-lb+(a-1.0)*math.Log(u)+(b-1.0)*math.Log(1.0-u)) / (hi - lo)
		return xlsxFormulaNumVal(pdf)
	case "BETA.INV", "BETAINV":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		p, ec1 := numArg(0)
		a, ec2 := numArg(1)
		b, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		lo, hi := 0.0, 1.0
		if len(args) >= 4 && args[3] != nil && !args[3].isEmptyLit() {
			var lec string
			lo, lec = numArg(3)
			if lec != "" {
				return xlsxFormulaErrVal(lec)
			}
		}
		if len(args) >= 5 && args[4] != nil && !args[4].isEmptyLit() {
			var hec string
			hi, hec = numArg(4)
			if hec != "" {
				return xlsxFormulaErrVal(hec)
			}
		}
		if p <= 0 || p >= 1 || a <= 0 || b <= 0 || lo >= hi {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		u, ok := xlsxBetaInv(p, a, b)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(lo + u*(hi-lo))
	case "GAMMA":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if x <= 0 && x == math.Trunc(x) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		g := math.Gamma(x)
		if math.IsNaN(g) || math.IsInf(g, 0) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(g)
	case "GAMMALN", "GAMMALN.PRECISE":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if x <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		lg, _ := math.Lgamma(x)
		return xlsxFormulaNumVal(lg)
	case "GAMMA.DIST", "GAMMADIST":
		if len(args) < 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		alpha, ec2 := numArg(1)
		beta, ec3 := numArg(2)
		cum, ec4 := boolArg(3)
		for _, ec := range []string{ec1, ec2, ec3, ec4} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		if x < 0 || alpha <= 0 || beta <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if cum {
			p, _ := xlsxRegIncompleteGammaPQ(alpha, x/beta)
			return xlsxFormulaNumVal(p)
		}
		if x == 0 {
			if alpha == 1 {
				return xlsxFormulaNumVal(1.0 / beta)
			}
			if alpha > 1 {
				return xlsxFormulaNumVal(0)
			}
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		la, _ := math.Lgamma(alpha)
		return xlsxFormulaNumVal(math.Exp((alpha-1.0)*math.Log(x) - x/beta - alpha*math.Log(beta) - la))
	case "GAMMA.INV", "GAMMAINV":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		p, ec1 := numArg(0)
		alpha, ec2 := numArg(1)
		beta, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		res, ok := xlsxGammaInv(p, alpha, beta)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(res)
	case "EXPON.DIST", "EXPONDIST":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		lam, ec2 := numArg(1)
		cum, ec3 := boolArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		if x < 0 || lam <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if cum {
			return xlsxFormulaNumVal(1.0 - math.Exp(-lam*x))
		}
		return xlsxFormulaNumVal(lam * math.Exp(-lam*x))
	case "LOGNORM.DIST", "LOGNORMDIST":
		isNew := fn == "LOGNORM.DIST"
		if (isNew && len(args) < 4) || (!isNew && len(args) < 3) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		mean, ec2 := numArg(1)
		sd, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		cum := true
		if isNew {
			var cec string
			cum, cec = boolArg(3)
			if cec != "" {
				return xlsxFormulaErrVal(cec)
			}
		}
		if x <= 0 || sd <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		z := (math.Log(x) - mean) / sd
		if cum {
			return xlsxFormulaNumVal(xlsxNormCDF(z))
		}
		return xlsxFormulaNumVal(xlsxNormPDF(z) / (x * sd))
	case "LOGNORM.INV", "LOGINV":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		p, ec1 := numArg(0)
		mean, ec2 := numArg(1)
		sd, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		if p <= 0 || p >= 1 || sd <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		z, ok := xlsxNormSInv(p)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(math.Exp(mean + sd*z))
	case "WEIBULL.DIST", "WEIBULL":
		if len(args) < 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		alpha, ec2 := numArg(1)
		beta, ec3 := numArg(2)
		cum, ec4 := boolArg(3)
		for _, ec := range []string{ec1, ec2, ec3, ec4} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		if x < 0 || alpha <= 0 || beta <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if cum {
			return xlsxFormulaNumVal(1.0 - math.Exp(-math.Pow(x/beta, alpha)))
		}
		if x == 0 {
			if alpha == 1 {
				return xlsxFormulaNumVal(1.0 / beta)
			}
			if alpha > 1 {
				return xlsxFormulaNumVal(0)
			}
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal((alpha / beta) * math.Pow(x/beta, alpha-1.0) * math.Exp(-math.Pow(x/beta, alpha)))
	case "HYPGEOM.DIST", "HYPGEOMDIST":
		isNew := fn == "HYPGEOM.DIST"
		if (isNew && len(args) < 5) || (!isNew && len(args) < 4) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		sf, ec1 := numArg(0)
		nf, ec2 := numArg(1)
		mf, ec3 := numArg(2)
		pf, ec4 := numArg(3)
		for _, ec := range []string{ec1, ec2, ec3, ec4} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		cum := false
		if isNew {
			var cec string
			cum, cec = boolArg(4)
			if cec != "" {
				return xlsxFormulaErrVal(cec)
			}
		}
		s := math.Trunc(sf)
		n := math.Trunc(nf)
		m := math.Trunc(mf)
		pop := math.Trunc(pf)
		if s < 0 || s > math.Min(n, m) || s < n-pop+m || n <= 0 || n > pop || m <= 0 || m > pop || pop <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		pmf := func(k float64) float64 {
			if k < 0 || k > m || n-k < 0 || n-k > pop-m {
				return 0
			}
			return math.Exp(logChoose(m, k) + logChoose(pop-m, n-k) - logChoose(pop, n))
		}
		if !cum {
			return xlsxFormulaNumVal(pmf(s))
		}
		lo := math.Max(0, n-pop+m)
		hi := math.Min(n, m)
		const maxExactFloat = 9007199254740992.0
		const maxDistIter = 1000000
		if s == hi {
			return xlsxFormulaNumVal(1)
		}
		if s < maxExactFloat && hi < maxExactFloat {
			loI, sI, hiI := int64(lo), int64(s), int64(hi)
			leftSpan := sI - loI
			rightSpan := hiI - sI
			if leftSpan <= maxDistIter && leftSpan <= rightSpan {
				sum := 0.0
				for ki := loI; ki <= sI; ki++ {
					if (ki-loI)&1023 == 0 && e.checkAbort(nil) {
						return xlsxFormulaErrVal(xlsxErrValue)
					}
					sum += pmf(float64(ki))
				}
				if sum > 1.0 {
					sum = 1.0
				}
				return xlsxFormulaNumVal(sum)
			}
			if rightSpan <= maxDistIter {
				tail := 0.0
				for ki := sI + 1; ki <= hiI; ki++ {
					if (ki-sI)&1023 == 0 && e.checkAbort(nil) {
						return xlsxFormulaErrVal(xlsxErrValue)
					}
					tail += pmf(float64(ki))
				}
				res := 1.0 - tail
				if res < 0 {
					res = 0
				} else if res > 1 {
					res = 1
				}
				return xlsxFormulaNumVal(res)
			}
		}
		if pop <= 1 {
			return xlsxFormulaNumVal(1)
		}
		pRatio := m / pop
		mu := n * pRatio
		variance := n * pRatio * (1.0 - pRatio) * ((pop - n) / (pop - 1.0))
		if variance <= 0 {
			if s >= mu {
				return xlsxFormulaNumVal(1)
			}
			return xlsxFormulaNumVal(0)
		}
		z := (s + 0.5 - mu) / math.Sqrt(variance)
		return xlsxFormulaNumVal(0.5 * math.Erfc(-z/math.Sqrt2))
	case "NEGBINOM.DIST", "NEGBINOMDIST":
		isNew := fn == "NEGBINOM.DIST"
		if (isNew && len(args) < 4) || (!isNew && len(args) < 3) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		ff, ec1 := numArg(0)
		sf, ec2 := numArg(1)
		p, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		cum := false
		if isNew {
			var cec string
			cum, cec = boolArg(3)
			if cec != "" {
				return xlsxFormulaErrVal(cec)
			}
		}
		f := math.Trunc(ff)
		s := math.Trunc(sf)
		if f < 0 || s < 1 || p <= 0 || p >= 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		pmf := func(k float64) float64 {
			return math.Exp(logChoose(k+s-1.0, s-1.0) + s*math.Log(p) + k*math.Log(1.0-p))
		}
		if !cum {
			return xlsxFormulaNumVal(pmf(f))
		}
		if f <= 1000 {
			sum := 0.0
			fI := int64(f)
			for ki := int64(0); ki <= fI; ki++ {
				sum += pmf(float64(ki))
			}
			if sum > 1.0 {
				sum = 1.0
			}
			return xlsxFormulaNumVal(sum)
		}
		return xlsxFormulaNumVal(xlsxRegIncompleteBeta(s, f+1.0, p))
	case "BINOM.INV", "CRITBINOM":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		tf, ec1 := numArg(0)
		p, ec2 := numArg(1)
		alpha, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		n := math.Trunc(tf)
		if n < 0 || p < 0 || p > 1 || alpha <= 0 || alpha >= 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if n == 0 || p == 0 {
			return xlsxFormulaNumVal(0)
		}
		if p == 1 {
			return xlsxFormulaNumVal(n)
		}
		if n <= 1000 {
			cdf := 0.0
			nI := int64(n)
			for ki := int64(0); ki <= nI; ki++ {
				k := float64(ki)
				cdf += math.Exp(logChoose(n, k) + k*math.Log(p) + (n-k)*math.Log(1.0-p))
				if cdf >= alpha-1e-15 {
					return xlsxFormulaNumVal(k)
				}
			}
			return xlsxFormulaNumVal(n)
		}
		binomCDF := func(k float64) float64 {
			if k < 0 {
				return 0
			}
			if k >= n {
				return 1
			}
			return xlsxRegIncompleteBeta(n-k, k+1, 1.0-p)
		}
		const maxExactFloat = 9007199254740992.0
		if n <= maxExactFloat {
			lo, hi := int64(0), int64(n)
			if z, ok := xlsxNormSInv(alpha); ok {
				mu := n * p
				sd := math.Sqrt(n * p * (1.0 - p))
				estF := math.Round(mu + z*sd)
				spanF := math.Max(16.0, 6.0*sd)
				loCand := math.Max(0, math.Min(n, estF-spanF))
				hiCand := math.Max(0, math.Min(n, estF+spanF))
				if loI := int64(loCand); loI > lo && binomCDF(float64(loI)) < alpha-1e-15 {
					lo = loI
				}
				if hiI := int64(hiCand); hiI < hi && binomCDF(float64(hiI)) >= alpha-1e-15 {
					hi = hiI
				}
			}
			for lo < hi {
				mid := lo + (hi-lo)/2
				if binomCDF(float64(mid)) >= alpha-1e-15 {
					hi = mid
				} else {
					lo = mid + 1
				}
			}
			return xlsxFormulaNumVal(float64(lo))
		}
		loF, hiF := 0.0, n
		if z, ok := xlsxNormSInv(alpha); ok {
			mu := n * p
			sd := math.Sqrt(n * p * (1.0 - p))
			estF := math.Round(mu + z*sd)
			spanF := math.Max(16.0, 6.0*sd)
			if cLo := math.Max(0, estF-spanF); cLo > loF && cLo < hiF {
				if v := binomCDF(cLo); !math.IsNaN(v) && v < alpha-1e-15 {
					loF = cLo
				}
			}
			if cHi := math.Min(n, estF+spanF); cHi < hiF && cHi > loF {
				if v := binomCDF(cHi); !math.IsNaN(v) && v >= alpha-1e-15 {
					hiF = cHi
				}
			}
		}
		for iter := 0; iter < 120; iter++ {
			mid := math.Floor(loF + 0.5*(hiF-loF))
			if mid <= loF || mid >= hiF {
				break
			}
			cv := binomCDF(mid)
			if math.IsNaN(cv) {
				if z, ok := xlsxNormSInv(alpha); ok {
					est := math.Round(n*p + z*math.Sqrt(n*p*(1.0-p)))
					return xlsxFormulaNumVal(math.Max(0, math.Min(n, est)))
				}
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			if cv >= alpha-1e-15 {
				hiF = mid
			} else {
				loF = mid
			}
		}
		return xlsxFormulaNumVal(hiF)
	case "BINOM.DIST.RANGE":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		tf, ec1 := numArg(0)
		p, ec2 := numArg(1)
		s1f, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		n := math.Trunc(tf)
		s1 := math.Trunc(s1f)
		s2 := s1
		if len(args) >= 4 && args[3] != nil && !args[3].isEmptyLit() {
			s2f, ec4 := numArg(3)
			if ec4 != "" {
				return xlsxFormulaErrVal(ec4)
			}
			s2 = math.Trunc(s2f)
		}
		if n < 0 || p < 0 || p > 1 || s1 < 0 || s1 > n || s2 < s1 || s2 > n {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if p == 0 {
			if s1 == 0 {
				return xlsxFormulaNumVal(1)
			}
			return xlsxFormulaNumVal(0)
		}
		if p == 1 {
			if s2 == n {
				return xlsxFormulaNumVal(1)
			}
			return xlsxFormulaNumVal(0)
		}
		const maxExactFloat = 9007199254740992.0
		if s2 < maxExactFloat && s2-s1 <= 10000 {
			sum := 0.0
			s1I, s2I := int64(s1), int64(s2)
			for ki := s1I; ki <= s2I; ki++ {
				if (ki-s1I)&1023 == 0 && e.checkAbort(nil) {
					return xlsxFormulaErrVal(xlsxErrValue)
				}
				k := float64(ki)
				sum += math.Exp(logChoose(n, k) + k*math.Log(p) + (n-k)*math.Log(1.0-p))
			}
			if sum > 1.0 {
				sum = 1.0
			}
			return xlsxFormulaNumVal(sum)
		}
		if s1 == s2 {
			v := math.Exp(logChoose(n, s1) + s1*math.Log(p) + (n-s1)*math.Log(1.0-p))
			if v > 1.0 {
				v = 1.0
			}
			return xlsxFormulaNumVal(v)
		}
		cdf := func(k float64) float64 {
			if k < 0 {
				return 0
			}
			if k >= n {
				return 1
			}
			return xlsxRegIncompleteBeta(n-k, k+1.0, 1.0-p)
		}
		res := cdf(s2) - cdf(s1-1.0)
		if res < 0 {
			res = 0
		} else if res > 1 {
			res = 1
		}
		return xlsxFormulaNumVal(res)
	case "T.TEST", "TTEST":
		if len(args) < 4 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		tailsF, ec3 := numArg(2)
		typeF, ec4 := numArg(3)
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		if ec4 != "" {
			return xlsxFormulaErrVal(ec4)
		}
		tails := int(math.Trunc(tailsF))
		ttype := int(math.Trunc(typeF))
		if (tails != 1 && tails != 2) || (ttype != 1 && ttype != 2 && ttype != 3) {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		var a1, a2 []float64
		if ttype == 1 {
			var ecp string
			a1, a2, ecp = e.collectPairedNumbers(args[0], args[1], sheetIdx, curRow, curCol)
			if ecp != "" {
				return xlsxFormulaErrVal(ecp)
			}
		} else {
			var ec1, ec2 string
			a1, ec1 = e.collectNumbers(args[0:1], sheetIdx, curRow, curCol, false)
			a2, ec2 = e.collectNumbers(args[1:2], sheetIdx, curRow, curCol, false)
			if ec1 != "" {
				return xlsxFormulaErrVal(ec1)
			}
			if ec2 != "" {
				return xlsxFormulaErrVal(ec2)
			}
		}
		var tStat, df float64
		switch ttype {
		case 1:
			if len(a1) != len(a2) {
				return xlsxFormulaErrVal(xlsxErrNA)
			}
			if len(a1) < 2 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			diffs := make([]float64, len(a1))
			meanD := 0.0
			for i := range a1 {
				diffs[i] = a1[i] - a2[i]
				meanD += diffs[i]
			}
			meanD /= float64(len(diffs))
			vd, vec := xlsxCalcVariance(diffs, true)
			if vec != "" || vd == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			tStat = math.Abs(meanD) / math.Sqrt(vd/float64(len(diffs)))
			df = float64(len(diffs) - 1)
		case 2:
			n1, n2 := float64(len(a1)), float64(len(a2))
			if n1 < 2 || n2 < 2 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			m1, m2 := 0.0, 0.0
			for _, v := range a1 {
				m1 += v
			}
			for _, v := range a2 {
				m2 += v
			}
			m1 /= n1
			m2 /= n2
			v1, _ := xlsxCalcVariance(a1, true)
			v2, _ := xlsxCalcVariance(a2, true)
			df = n1 + n2 - 2.0
			sp2 := ((n1-1.0)*v1 + (n2-1.0)*v2) / df
			se := math.Sqrt(sp2 * (1.0/n1 + 1.0/n2))
			if se == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			tStat = math.Abs(m1-m2) / se
		case 3:
			n1, n2 := float64(len(a1)), float64(len(a2))
			if n1 < 2 || n2 < 2 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			m1, m2 := 0.0, 0.0
			for _, v := range a1 {
				m1 += v
			}
			for _, v := range a2 {
				m2 += v
			}
			m1 /= n1
			m2 /= n2
			v1, _ := xlsxCalcVariance(a1, true)
			v2, _ := xlsxCalcVariance(a2, true)
			s1, s2 := v1/n1, v2/n2
			if s1+s2 == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			tStat = math.Abs(m1-m2) / math.Sqrt(s1+s2)
			df = ((s1 + s2) * (s1 + s2)) / ((s1*s1)/(n1-1.0) + (s2*s2)/(n2-1.0))
		}
		pOne := 1.0 - xlsxTDistCDF(tStat, df)
		if tails == 2 {
			return xlsxFormulaNumVal(math.Min(1.0, 2.0*pOne))
		}
		return xlsxFormulaNumVal(pOne)
	case "Z.TEST", "ZTEST":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		nums, ec1 := e.collectNumbers(args[0:1], sheetIdx, curRow, curCol, false)
		x, ec2 := numArg(1)
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if len(nums) == 0 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		mean := 0.0
		for _, v := range nums {
			mean += v
		}
		mean /= float64(len(nums))
		var sigma float64
		if len(args) >= 3 && args[2] != nil && !args[2].isEmptyLit() {
			var ec3 string
			sigma, ec3 = numArg(2)
			if ec3 != "" {
				return xlsxFormulaErrVal(ec3)
			}
			if sigma <= 0 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
		} else {
			vr, vec := xlsxCalcVariance(nums, true)
			if vec != "" || vr == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			sigma = math.Sqrt(vr)
		}
		z := (mean - x) / (sigma / math.Sqrt(float64(len(nums))))
		return xlsxFormulaNumVal(1.0 - xlsxNormCDF(z))
	case "CHISQ.TEST", "CHITEST":
		if len(args) < 2 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mObs, ec1 := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		mExp, ec2 := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
		if ec1 != "" {
			return xlsxFormulaErrVal(ec1)
		}
		if ec2 != "" {
			return xlsxFormulaErrVal(ec2)
		}
		if len(mObs) == 0 || len(mObs) != len(mExp) || len(mObs[0]) != len(mExp[0]) {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		rows, cols := len(mObs), len(mObs[0])
		chi2 := 0.0
		for r := 0; r < rows; r++ {
			for c := 0; c < cols; c++ {
				if mObs[r][c].kind == xlsxValErr {
					return mObs[r][c]
				}
				if mExp[r][c].kind == xlsxValErr {
					return mExp[r][c]
				}
				if mObs[r][c].kind != xlsxValNum || mExp[r][c].kind != xlsxValNum {
					continue
				}
				ex := mExp[r][c].num
				if ex < 0 {
					return xlsxFormulaErrVal(xlsxErrNum)
				}
				if ex == 0 {
					return xlsxFormulaErrVal(xlsxErrDiv0)
				}
				d := mObs[r][c].num - ex
				chi2 += d * d / ex
			}
		}
		df := 0.0
		if rows > 1 && cols > 1 {
			df = float64((rows - 1) * (cols - 1))
		} else if rows == 1 && cols > 1 {
			df = float64(cols - 1)
		} else if cols == 1 && rows > 1 {
			df = float64(rows - 1)
		} else {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		_, q := xlsxRegIncompleteGammaPQ(df*0.5, chi2*0.5)
		return xlsxFormulaNumVal(q)
	case "CONFIDENCE.NORM", "CONFIDENCE", "CONFIDENCE.T":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		alpha, ec1 := numArg(0)
		sd, ec2 := numArg(1)
		sizeF, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		n := math.Trunc(sizeF)
		if alpha <= 0 || alpha >= 1 || sd <= 0 || n < 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		if fn == "CONFIDENCE.T" {
			if n < 2 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			tVal, ok := xlsxTInv(1.0-alpha*0.5, n-1.0)
			if !ok {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(tVal * sd / math.Sqrt(n))
		}
		z, ok := xlsxNormSInv(1.0 - alpha*0.5)
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(z * sd / math.Sqrt(n))
	case "SKEW", "SKEW.P", "KURT":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		n := len(nums)
		if (fn == "SKEW" && n < 3) || (fn == "SKEW.P" && n < 3) || (fn == "KURT" && n < 4) {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		nf := float64(n)
		mean := 0.0
		for _, v := range nums {
			mean += v
		}
		mean /= nf
		if fn == "SKEW.P" {
			vr, vec := xlsxCalcVariance(nums, false)
			if vec != "" || vr == 0 {
				return xlsxFormulaErrVal(xlsxErrDiv0)
			}
			sd := math.Sqrt(vr)
			m3 := 0.0
			for _, v := range nums {
				z := (v - mean) / sd
				m3 += z * z * z
			}
			return xlsxFormulaNumVal(m3 / nf)
		}
		vr, vec := xlsxCalcVariance(nums, true)
		if vec != "" || vr == 0 {
			return xlsxFormulaErrVal(xlsxErrDiv0)
		}
		sd := math.Sqrt(vr)
		if fn == "SKEW" {
			s3 := 0.0
			for _, v := range nums {
				z := (v - mean) / sd
				s3 += z * z * z
			}
			return xlsxFormulaNumVal((nf / ((nf - 1.0) * (nf - 2.0))) * s3)
		}
		s4 := 0.0
		for _, v := range nums {
			z := (v - mean) / sd
			s4 += z * z * z * z
		}
		term1 := (nf * (nf + 1.0)) / ((nf - 1.0) * (nf - 2.0) * (nf - 3.0)) * s4
		term2 := (3.0 * (nf - 1.0) * (nf - 1.0)) / ((nf - 2.0) * (nf - 3.0))
		return xlsxFormulaNumVal(term1 - term2)
	case "AVEDEV", "DEVSQ":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if len(nums) == 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		mean := 0.0
		for _, v := range nums {
			mean += v
		}
		mean /= float64(len(nums))
		if fn == "AVEDEV" {
			sum := 0.0
			for _, v := range nums {
				sum += math.Abs(v - mean)
			}
			return xlsxFormulaNumVal(sum / float64(len(nums)))
		}
		sum := 0.0
		for _, v := range nums {
			d := v - mean
			sum += d * d
		}
		return xlsxFormulaNumVal(sum)
	case "STANDARDIZE":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec1 := numArg(0)
		mean, ec2 := numArg(1)
		sd, ec3 := numArg(2)
		for _, ec := range []string{ec1, ec2, ec3} {
			if ec != "" {
				return xlsxFormulaErrVal(ec)
			}
		}
		if sd <= 0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal((x - mean) / sd)
	case "FISHER":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if x <= -1.0 || x >= 1.0 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(0.5 * math.Log((1.0+x)/(1.0-x)))
	case "FISHERINV":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		y, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(math.Tanh(y))
	case "PHI":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		x, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(xlsxNormPDF(x))
	case "GAUSS":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		z, ec := numArg(0)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		return xlsxFormulaNumVal(xlsxNormCDF(z) - 0.5)
	case "PROB":
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		xs, ps, ecp := e.collectPairedNumbers(args[0], args[1], sheetIdx, curRow, curCol)
		lo, ec3 := numArg(2)
		if ecp != "" {
			return xlsxFormulaErrVal(ecp)
		}
		if ec3 != "" {
			return xlsxFormulaErrVal(ec3)
		}
		hi := lo
		if len(args) >= 4 && args[3] != nil && !args[3].isEmptyLit() {
			var ec4 string
			hi, ec4 = numArg(3)
			if ec4 != "" {
				return xlsxFormulaErrVal(ec4)
			}
		}
		if len(xs) != len(ps) || len(xs) == 0 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		pSum := 0.0
		for _, p := range ps {
			if p < 0 || p > 1 {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			pSum += p
		}
		if math.Abs(pSum-1.0) > 1e-6 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		res := 0.0
		for i, x := range xs {
			if x >= lo && x <= hi {
				res += ps[i]
			}
		}
		return xlsxFormulaNumVal(res)
	case "MODE.MULT":
		nums, ec := e.collectNumbers(args, sheetIdx, curRow, curCol, false)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		if len(nums) < 2 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		counts := make(map[float64]int, len(nums))
		var order []float64
		maxCnt := 0
		for _, v := range nums {
			if v == 0 {
				v = 0
			}
			if counts[v] == 0 {
				order = append(order, v)
			}
			counts[v]++
			if counts[v] > maxCnt {
				maxCnt = counts[v]
			}
		}
		if maxCnt < 2 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		var modes []xlsxFormulaValue
		for _, v := range order {
			if counts[v] == maxCnt {
				modes = append(modes, xlsxFormulaNumVal(v))
			}
		}
		if len(modes) == 1 {
			return modes[0]
		}
		return xlsxFormulaValue{kind: xlsxValArray, rows: len(modes), cols: 1, items: modes}
	case "STDEVA", "STDEVPA", "VARA", "VARPA":
		nums, ec := collectValuesA(args)
		if ec != "" {
			return xlsxFormulaErrVal(ec)
		}
		sample := fn == "STDEVA" || fn == "VARA"
		vr, vec := xlsxCalcVariance(nums, sample)
		if vec != "" {
			return xlsxFormulaErrVal(vec)
		}
		if fn == "STDEVA" || fn == "STDEVPA" {
			return xlsxFormulaNumVal(math.Sqrt(vr))
		}
		return xlsxFormulaNumVal(vr)
	case "FORECAST.ETS", "FORECAST.ETS.CONFINT", "FORECAST.ETS.SEASONALITY", "FORECAST.ETS.STAT":
		if fn == "FORECAST.ETS.SEASONALITY" {
			if len(args) < 2 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			vals, tl, ecp := e.collectPairedNumbers(args[0], args[1], sheetIdx, curRow, curCol)
			if ecp != "" {
				return xlsxFormulaErrVal(ecp)
			}
			if len(vals) < 2 {
				return xlsxFormulaErrVal(xlsxErrNA)
			}
			_, _, _, _, _, _, _, _, sl, _, ok, err := xlsxCalcETSContext(e.ctx, vals, tl, tl[len(tl)-1], 1)
			if e.checkAbort(err) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if !ok {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(float64(sl))
		}
		if fn == "FORECAST.ETS.STAT" {
			if len(args) < 3 {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			vals, tl, ecp := e.collectPairedNumbers(args[0], args[1], sheetIdx, curRow, curCol)
			stF, ec3 := numArg(2)
			if ecp != "" {
				return xlsxFormulaErrVal(ecp)
			}
			if ec3 != "" {
				return xlsxFormulaErrVal(ec3)
			}
			seasonality := 1
			if len(args) >= 4 && args[3] != nil && !args[3].isEmptyLit() {
				sf, ec4 := numArg(3)
				if ec4 != "" {
					return xlsxFormulaErrVal(ec4)
				}
				seasonality = int(math.Trunc(sf))
			}
			if len(vals) < 2 {
				return xlsxFormulaErrVal(xlsxErrNA)
			}
			_, alpha, beta, gamma, mase, smape, mae, rmse, sl, _, ok, err := xlsxCalcETSContext(e.ctx, vals, tl, tl[len(tl)-1], seasonality)
			if e.checkAbort(err) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if !ok {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			switch int(math.Trunc(stF)) {
			case 1:
				return xlsxFormulaNumVal(alpha)
			case 2:
				return xlsxFormulaNumVal(beta)
			case 3:
				return xlsxFormulaNumVal(gamma)
			case 4:
				return xlsxFormulaNumVal(mase)
			case 5:
				return xlsxFormulaNumVal(smape)
			case 6:
				return xlsxFormulaNumVal(mae)
			case 7:
				return xlsxFormulaNumVal(rmse)
			case 8:
				return xlsxFormulaNumVal(float64(sl))
			default:
				return xlsxFormulaErrVal(xlsxErrNum)
			}
		}
		if len(args) < 3 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		targetX, ec0 := numArg(0)
		vals, tl, ecp := e.collectPairedNumbers(args[1], args[2], sheetIdx, curRow, curCol)
		if ec0 != "" {
			return xlsxFormulaErrVal(ec0)
		}
		if ecp != "" {
			return xlsxFormulaErrVal(ecp)
		}
		if len(vals) < 2 {
			return xlsxFormulaErrVal(xlsxErrNA)
		}
		if fn == "FORECAST.ETS" {
			seasonality := 1
			if len(args) >= 4 && args[3] != nil && !args[3].isEmptyLit() {
				sf, ec3 := numArg(3)
				if ec3 != "" {
					return xlsxFormulaErrVal(ec3)
				}
				seasonality = int(math.Trunc(sf))
			}
			pred, _, _, _, _, _, _, _, _, _, ok, err := xlsxCalcETSContext(e.ctx, vals, tl, targetX, seasonality)
			if e.checkAbort(err) {
				return xlsxFormulaErrVal(xlsxErrValue)
			}
			if !ok {
				return xlsxFormulaErrVal(xlsxErrNum)
			}
			return xlsxFormulaNumVal(pred)
		}
		confLevel := 0.95
		if len(args) >= 4 && args[3] != nil && !args[3].isEmptyLit() {
			cl, ec3 := numArg(3)
			if ec3 != "" {
				return xlsxFormulaErrVal(ec3)
			}
			confLevel = cl
		}
		if confLevel <= 0 || confLevel >= 1 {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		seasonality := 1
		if len(args) >= 5 && args[4] != nil && !args[4].isEmptyLit() {
			sf, ec4 := numArg(4)
			if ec4 != "" {
				return xlsxFormulaErrVal(ec4)
			}
			seasonality = int(math.Trunc(sf))
		}
		_, _, _, _, _, _, _, rmse, _, confScale, ok, err := xlsxCalcETSContext(e.ctx, vals, tl, targetX, seasonality)
		if e.checkAbort(err) {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		if !ok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		z, zok := xlsxNormSInv(0.5 + confLevel*0.5)
		if !zok {
			return xlsxFormulaErrVal(xlsxErrNum)
		}
		return xlsxFormulaNumVal(z * rmse * confScale)
	case "LOGEST":
		if len(args) < 1 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		mY, ecY := e.expandToMatrix(e.evalExpr(args[0], sheetIdx, curRow, curCol))
		if ecY != "" {
			return xlsxFormulaErrVal(ecY)
		}
		if len(mY) == 0 || len(mY[0]) == 0 {
			return xlsxFormulaErrVal(xlsxErrValue)
		}
		rowMode := len(mY) == 1 && len(mY[0]) > 1
		var ys []float64
		for _, row := range mY {
			for _, v := range row {
				if v.kind == xlsxValErr {
					return v
				}
				nv, nec := xlsxValToNumber(v)
				if nec != "" {
					return xlsxFormulaErrVal(nec)
				}
				if nv <= 0 {
					return xlsxFormulaErrVal(xlsxErrNum)
				}
				ys = append(ys, math.Log(nv))
			}
		}
		n := len(ys)
		var xs [][]float64
		if len(args) >= 2 && args[1] != nil && !args[1].isEmptyLit() {
			mX, ecX := e.expandToMatrix(e.evalExpr(args[1], sheetIdx, curRow, curCol))
			if ecX != "" {
				return xlsxFormulaErrVal(ecX)
			}
			if rowMode {
				p := len(mX)
				if p == 0 || len(mX[0]) != n {
					return xlsxFormulaErrVal(xlsxErrRef)
				}
				xs = make([][]float64, n)
				for j := 0; j < n; j++ {
					xs[j] = make([]float64, p)
					for i := 0; i < p; i++ {
						nv, nec := xlsxValToNumber(mX[i][j])
						if nec != "" {
							return xlsxFormulaErrVal(nec)
						}
						xs[j][i] = nv
					}
				}
			} else {
				if len(mX) != n || len(mX[0]) == 0 {
					return xlsxFormulaErrVal(xlsxErrRef)
				}
				p := len(mX[0])
				xs = make([][]float64, n)
				for i := 0; i < n; i++ {
					xs[i] = make([]float64, p)
					for j := 0; j < p; j++ {
						nv, nec := xlsxValToNumber(mX[i][j])
						if nec != "" {
							return xlsxFormulaErrVal(nec)
						}
						xs[i][j] = nv
					}
				}
			}
		} else {
			xs = make([][]float64, n)
			for i := 0; i < n; i++ {
				xs[i] = []float64{float64(i + 1)}
			}
		}
		withConst := true
		if len(args) >= 3 {
			cv := e.derefScalar(e.evalExpr(args[2], sheetIdx, curRow, curCol))
			if cv.kind == xlsxValErr {
				return cv
			}
			if cv.kind != xlsxValEmpty {
				b, bec := xlsxValToBool(cv)
				if bec != "" {
					return xlsxFormulaErrVal(bec)
				}
				withConst = b
			}
		}
		showStats := false
		if len(args) >= 4 {
			sv := e.derefScalar(e.evalExpr(args[3], sheetIdx, curRow, curCol))
			if sv.kind == xlsxValErr {
				return sv
			}
			if sv.kind != xlsxValEmpty {
				b, bec := xlsxValToBool(sv)
				if bec != "" {
					return xlsxFormulaErrVal(bec)
				}
				showStats = b
			}
		}
		beta, seOut, stats, sec := xlsxLinestSolve(ys, xs, withConst)
		if sec != "" {
			return xlsxFormulaErrVal(sec)
		}
		nCols := len(beta)
		if !showStats {
			row0 := make([]xlsxFormulaValue, nCols)
			for i, b := range beta {
				row0[i] = xlsxFormulaNumVal(math.Exp(b))
			}
			return xlsxMatrixToArrayValue([][]xlsxFormulaValue{row0})
		}
		out := make([][]xlsxFormulaValue, 5)
		for r := 0; r < 5; r++ {
			out[r] = make([]xlsxFormulaValue, nCols)
			for c := 0; c < nCols; c++ {
				out[r][c] = xlsxFormulaErrVal(xlsxErrNA)
			}
		}
		for i, b := range beta {
			out[0][i] = xlsxFormulaNumVal(math.Exp(b))
			if !math.IsNaN(seOut[i]) {
				out[1][i] = xlsxFormulaNumVal(seOut[i])
			}
		}
		out[2][0] = xlsxFormulaNumVal(stats[0])
		if nCols > 1 {
			out[2][1] = xlsxFormulaNumVal(stats[1])
		}
		if !math.IsNaN(stats[2]) {
			out[3][0] = xlsxFormulaNumVal(stats[2])
		}
		if nCols > 1 {
			out[3][1] = xlsxFormulaNumVal(stats[3])
		}
		out[4][0] = xlsxFormulaNumVal(stats[4])
		if nCols > 1 {
			out[4][1] = xlsxFormulaNumVal(stats[5])
		}
		return xlsxMatrixToArrayValue(out)
	}
	return xlsxFormulaErrVal(xlsxErrName)
}

// appendVal 向一维向量索引追加第i个标量值并同步更新精确查找哈希表与类型下标切片
// 入参: i 元素在向量中的0基下标, v 标量公式值
func (idx *xlsxVecIndex) appendVal(i int, v xlsxFormulaValue) {
	idx.vals[i] = v
	switch v.kind {
	case xlsxValNum:
		nv := v.num
		if nv == 0 {
			nv = 0
		}
		idx.numPos = append(idx.numPos, i)
		if idx.numFirst == nil {
			idx.numFirst = make(map[float64]int, 64)
			idx.numLast = make(map[float64]int, 64)
		}
		if _, exists := idx.numFirst[nv]; !exists {
			idx.numFirst[nv] = i
		}
		idx.numLast[nv] = i
	case xlsxValStr:
		low := strings.ToLower(v.str)
		idx.strPos = append(idx.strPos, i)
		if idx.strFirst == nil {
			idx.strFirst = make(map[string]int, 64)
			idx.strLast = make(map[string]int, 64)
		}
		if _, exists := idx.strFirst[low]; !exists {
			idx.strFirst[low] = i
		}
		idx.strLast[low] = i
	case xlsxValBool:
		idx.boolPos = append(idx.boolPos, i)
		if v.bval {
			if idx.firstTrue < 0 {
				idx.firstTrue = i
			}
			idx.lastTrue = i
		} else {
			if idx.firstFalse < 0 {
				idx.firstFalse = i
			}
			idx.lastFalse = i
		}
	case xlsxValEmpty:
		idx.emptyPos = append(idx.emptyPos, i)
		if idx.firstEmpty < 0 {
			idx.firstEmpty = i
		}
		idx.lastEmpty = i
	}
}

// ensureSorted 并发安全地惰性构建按值排序的数值与文本辅助索引以支持容差精确匹配、范围比较与无序近似二分查找
func (idx *xlsxVecIndex) ensureSorted() {
	idx.sortedOnce.Do(func() {
		if len(idx.numPos) > 0 {
			sn := make([]xlsxNumIdx, len(idx.numPos))
			for k, p := range idx.numPos {
				nv := idx.vals[p].num
				if nv == 0 {
					nv = 0
				}
				sn[k] = xlsxNumIdx{val: nv, pos: p}
			}
			sort.Slice(sn, func(i, j int) bool {
				if sn[i].val != sn[j].val {
					return sn[i].val < sn[j].val
				}
				return sn[i].pos < sn[j].pos
			})
			for i := 1; i < len(sn); i++ {
				if sn[i].val != sn[i-1].val && xlsxCompareFloatExcel(sn[i].val, sn[i-1].val) == 0 {
					idx.hasNearDupNum = true
					break
				}
			}
			idx.sortedNums = sn
		}
		if len(idx.strPos) > 0 {
			ss := make([]xlsxStrIdx, len(idx.strPos))
			for k, p := range idx.strPos {
				ss[k] = xlsxStrIdx{low: strings.ToLower(idx.vals[p].str), pos: p}
			}
			sort.Slice(ss, func(i, j int) bool {
				if ss[i].low != ss[j].low {
					return ss[i].low < ss[j].low
				}
				return ss[i].pos < ss[j].pos
			})
			idx.sortedStrs = ss
		}
	})
}

// ensureCrit 并发安全地惰性构建条件聚合倒排索引以支持SUMIF/COUNTIF/SUMIFS/COUNTIFS等O(1)匹配
func (idx *xlsxVecIndex) ensureCrit() {
	idx.critOnce.Do(func() {
		for i, v := range idx.vals {
			switch v.kind {
			case xlsxValEmpty:
				idx.emptyOrBlank = append(idx.emptyOrBlank, i)
			case xlsxValNum:
				nv := v.num
				if nv == 0 {
					nv = 0
				}
				if idx.critNumAll == nil {
					idx.critNumAll = make(map[float64][]int, 64)
				}
				idx.critNumAll[nv] = append(idx.critNumAll[nv], i)
				idx.critNumSorted = append(idx.critNumSorted, xlsxNumIdx{val: nv, pos: i})
			case xlsxValStr:
				if v.str == "" {
					idx.emptyOrBlank = append(idx.emptyOrBlank, i)
				}
				low := strings.ToLower(v.str)
				if idx.strAll == nil {
					idx.strAll = make(map[string][]int, 64)
				}
				idx.strAll[low] = append(idx.strAll[low], i)
				if fv, err := strconv.ParseFloat(strings.TrimSpace(v.str), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
					if fv == 0 {
						fv = 0
					}
					if idx.critNumAll == nil {
						idx.critNumAll = make(map[float64][]int, 64)
					}
					idx.critNumAll[fv] = append(idx.critNumAll[fv], i)
					idx.critNumSorted = append(idx.critNumSorted, xlsxNumIdx{val: fv, pos: i})
				}
			case xlsxValBool:
				if v.bval {
					idx.trueAll = append(idx.trueAll, i)
				} else {
					idx.falseAll = append(idx.falseAll, i)
				}
			case xlsxValErr:
				low := strings.ToLower(v.str)
				if idx.errAll == nil {
					idx.errAll = make(map[string][]int, 8)
				}
				idx.errAll[low] = append(idx.errAll[low], i)
			}
		}
		if len(idx.critNumSorted) > 0 {
			sort.Slice(idx.critNumSorted, func(i, j int) bool {
				if idx.critNumSorted[i].val != idx.critNumSorted[j].val {
					return idx.critNumSorted[i].val < idx.critNumSorted[j].val
				}
				return idx.critNumSorted[i].pos < idx.critNumSorted[j].pos
			})
			for i := 1; i < len(idx.critNumSorted); i++ {
				if idx.critNumSorted[i].val != idx.critNumSorted[i-1].val && xlsxCompareFloatExcel(idx.critNumSorted[i].val, idx.critNumSorted[i-1].val) == 0 {
					idx.hasNearCrit = true
					break
				}
			}
		}
	})
}

// exactNum 按Excel浮点15位有效数字容差语义在向量中精确查找数值位置
// 入参: target 目标浮点值, fromLast 是否返回最后一次出现的位置
// 返回: int 命中的0基位置，未命中返回-1
func (idx *xlsxVecIndex) exactNum(target float64, fromLast bool) int {
	if len(idx.numPos) == 0 {
		return -1
	}
	if target == 0 {
		target = 0
	}
	idx.ensureSorted()
	if !idx.hasNearDupNum {
		if fromLast {
			if p, ok := idx.numLast[target]; ok {
				return p
			}
		} else if p, ok := idx.numFirst[target]; ok {
			return p
		}
	}
	sn := idx.sortedNums
	tol := math.Abs(target) * 2e-14
	lo := sort.Search(len(sn), func(i int) bool {
		return sn[i].val >= target-tol
	})
	best := -1
	hiVal := target + tol
	for i := lo; i < len(sn) && sn[i].val <= hiVal; i++ {
		if xlsxCompareFloatExcel(sn[i].val, target) == 0 {
			if best < 0 || (fromLast && sn[i].pos > best) || (!fromLast && sn[i].pos < best) {
				best = sn[i].pos
			}
		}
	}
	return best
}

// exactLookup 按Excel标量相等语义在向量索引中执行O(1)或O(logN)精确查找（空单元格不与0/""/FALSE判等）
// 入参: needle 待查找目标标量值, fromLast 是否从尾部反向查找
// 返回: int 命中的0基下标，未命中返回-1
func (idx *xlsxVecIndex) exactLookup(needle xlsxFormulaValue, fromLast bool) int {
	emptyHit := idx.firstEmpty
	if fromLast {
		emptyHit = idx.lastEmpty
	}
	switch needle.kind {
	case xlsxValErr:
		return -1
	case xlsxValEmpty:
		return emptyHit
	case xlsxValNum:
		return idx.exactNum(needle.num, fromLast)
	case xlsxValStr:
		low := strings.ToLower(needle.str)
		if idx.strFirst != nil {
			if fromLast {
				if p, ok := idx.strLast[low]; ok {
					return p
				}
			} else if p, ok := idx.strFirst[low]; ok {
				return p
			}
		}
		return -1
	case xlsxValBool:
		if needle.bval {
			if fromLast {
				return idx.lastTrue
			}
			return idx.firstTrue
		}
		if fromLast {
			return idx.lastFalse
		}
		return idx.firstFalse
	default:
		return -1
	}
}

// wildcardLookup 仅遍历向量中的字符串项执行Excel通配符查找
// 入参: pattern 含通配符的匹配模式, fromLast 是否逆序查找
// 返回: int 命中的0基下标，未命中返回-1
func (idx *xlsxVecIndex) wildcardLookup(pattern string, fromLast bool) int {
	if len(idx.strPos) == 0 {
		return -1
	}
	pRunes := []rune(strings.ToLower(pattern))
	if fromLast {
		for k := len(idx.strPos) - 1; k >= 0; k-- {
			pos := idx.strPos[k]
			if xlsxWildcardMatchRunes(pRunes, []rune(strings.ToLower(idx.vals[pos].str))) {
				return pos
			}
		}
		return -1
	}
	for _, pos := range idx.strPos {
		if xlsxWildcardMatchRunes(pRunes, []rune(strings.ToLower(idx.vals[pos].str))) {
			return pos
		}
	}
	return -1
}

// approxLookupOrdered 按Excel有序近似语义在同类型下标切片上执行零分配O(logN)二分查找
// 入参: needle 待查找目标标量值, asc 是否按升序查找最大<=needle（false为降序查找最小>=needle）
// 返回: int 命中的0基下标，未命中返回-1
func (idx *xlsxVecIndex) approxLookupOrdered(needle xlsxFormulaValue, asc bool) int {
	var sameIdx []int
	switch needle.kind {
	case xlsxValNum:
		sameIdx = idx.numPos
	case xlsxValStr:
		sameIdx = idx.strPos
	case xlsxValBool:
		sameIdx = idx.boolPos
	case xlsxValEmpty:
		sameIdx = idx.emptyPos
	default:
		return -1
	}
	if len(sameIdx) == 0 {
		return -1
	}
	lo, hi := 0, len(sameIdx)-1
	best := -1
	for lo <= hi {
		mid := lo + (hi-lo)/2
		cmp, ec := xlsxCompareScalar(idx.vals[sameIdx[mid]], needle)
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

// approxUnorderedLookup 在无序向量中执行XLOOKUP下一较小(-1)或下一较大(1)O(logN)二分查找
// 入参: needle 待查找目标标量值, matchMode 匹配模式（-1下一较小、1下一较大）, fromLast 重复最值时是否优先最后出现位置
// 返回: int 命中的0基下标，未命中返回-1
func (idx *xlsxVecIndex) approxUnorderedLookup(needle xlsxFormulaValue, matchMode int, fromLast bool) int {
	switch needle.kind {
	case xlsxValNum:
		if len(idx.numPos) == 0 {
			return -1
		}
		idx.ensureSorted()
		sn := idx.sortedNums
		if matchMode == -1 {
			pos := sort.Search(len(sn), func(i int) bool {
				return xlsxCompareFloatExcel(sn[i].val, needle.num) >= 0
			}) - 1
			if pos < 0 {
				return -1
			}
			bestVal := sn[pos].val
			bestPos := sn[pos].pos
			for i := pos - 1; i >= 0 && xlsxCompareFloatExcel(sn[i].val, bestVal) == 0; i-- {
				if (fromLast && sn[i].pos > bestPos) || (!fromLast && sn[i].pos < bestPos) {
					bestPos = sn[i].pos
				}
			}
			return bestPos
		}
		pos := sort.Search(len(sn), func(i int) bool {
			return xlsxCompareFloatExcel(sn[i].val, needle.num) > 0
		})
		if pos >= len(sn) {
			return -1
		}
		bestVal := sn[pos].val
		bestPos := sn[pos].pos
		for i := pos + 1; i < len(sn) && xlsxCompareFloatExcel(sn[i].val, bestVal) == 0; i++ {
			if (fromLast && sn[i].pos > bestPos) || (!fromLast && sn[i].pos < bestPos) {
				bestPos = sn[i].pos
			}
		}
		return bestPos
	case xlsxValStr:
		if len(idx.strPos) == 0 {
			return -1
		}
		idx.ensureSorted()
		ss := idx.sortedStrs
		low := strings.ToLower(needle.str)
		if matchMode == -1 {
			pos := sort.Search(len(ss), func(i int) bool {
				return ss[i].low >= low
			}) - 1
			if pos < 0 {
				return -1
			}
			bestLow := ss[pos].low
			bestPos := ss[pos].pos
			for i := pos - 1; i >= 0 && ss[i].low == bestLow; i-- {
				if (fromLast && ss[i].pos > bestPos) || (!fromLast && ss[i].pos < bestPos) {
					bestPos = ss[i].pos
				}
			}
			return bestPos
		}
		pos := sort.Search(len(ss), func(i int) bool {
			return ss[i].low > low
		})
		if pos >= len(ss) {
			return -1
		}
		bestLow := ss[pos].low
		bestPos := ss[pos].pos
		for i := pos + 1; i < len(ss) && ss[i].low == bestLow; i++ {
			if (fromLast && ss[i].pos > bestPos) || (!fromLast && ss[i].pos < bestPos) {
				bestPos = ss[i].pos
			}
		}
		return bestPos
	case xlsxValBool:
		if matchMode == -1 && needle.bval {
			if fromLast {
				return idx.lastFalse
			}
			return idx.firstFalse
		}
		if matchMode == 1 && !needle.bval {
			if fromLast {
				return idx.lastTrue
			}
			return idx.firstTrue
		}
		return -1
	default:
		return -1
	}
}

// matchCritNum 按SUMIF/COUNTIF数值等价语义（含数字字符串与1e-14容差）返回所有匹配下标
// 入参: target 目标浮点值, needOrder 是否要求返回下标按原始表升序排列
// 返回: []int 匹配的元素0基下标切片
func (idx *xlsxVecIndex) matchCritNum(target float64, needOrder bool) []int {
	if len(idx.critNumSorted) == 0 {
		return nil
	}
	if target == 0 {
		target = 0
	}
	if !idx.hasNearCrit {
		if list, ok := idx.critNumAll[target]; ok {
			return list
		}
	}
	sn := idx.critNumSorted
	tol := math.Abs(target) * 2e-14
	lo := sort.Search(len(sn), func(i int) bool {
		return sn[i].val >= target-tol
	})
	var out []int
	hiVal := target + tol
	for i := lo; i < len(sn) && sn[i].val <= hiVal; i++ {
		if xlsxCompareFloatExcel(sn[i].val, target) == 0 {
			out = append(out, sn[i].pos)
		}
	}
	if needOrder && len(out) > 1 {
		sort.Ints(out)
	}
	return out
}

// matchPureNumRange 在纯数值有序索引上按比较运算符检索满足条件的所有下标
// 入参: op 比较运算符（=、>、>=、<、<=）, target 比较目标数值, needOrder 是否要求返回下标按原始表升序排列
// 返回: []int 匹配的元素0基下标切片
func (idx *xlsxVecIndex) matchPureNumRange(op string, target float64, needOrder bool) []int {
	if len(idx.numPos) == 0 {
		return nil
	}
	if target == 0 {
		target = 0
	}
	idx.ensureSorted()
	sn := idx.sortedNums
	var out []int
	switch op {
	case "=":
		tol := math.Abs(target) * 2e-14
		lo := sort.Search(len(sn), func(i int) bool {
			return sn[i].val >= target-tol
		})
		hiVal := target + tol
		for i := lo; i < len(sn) && sn[i].val <= hiVal; i++ {
			if xlsxCompareFloatExcel(sn[i].val, target) == 0 {
				out = append(out, sn[i].pos)
			}
		}
	case ">":
		lo := sort.Search(len(sn), func(i int) bool {
			return xlsxCompareFloatExcel(sn[i].val, target) > 0
		})
		out = make([]int, len(sn)-lo)
		for i := lo; i < len(sn); i++ {
			out[i-lo] = sn[i].pos
		}
	case ">=":
		lo := sort.Search(len(sn), func(i int) bool {
			return xlsxCompareFloatExcel(sn[i].val, target) >= 0
		})
		out = make([]int, len(sn)-lo)
		for i := lo; i < len(sn); i++ {
			out[i-lo] = sn[i].pos
		}
	case "<":
		hi := sort.Search(len(sn), func(i int) bool {
			return xlsxCompareFloatExcel(sn[i].val, target) >= 0
		})
		out = make([]int, hi)
		for i := 0; i < hi; i++ {
			out[i] = sn[i].pos
		}
	case "<=":
		hi := sort.Search(len(sn), func(i int) bool {
			return xlsxCompareFloatExcel(sn[i].val, target) > 0
		})
		out = make([]int, hi)
		for i := 0; i < hi; i++ {
			out[i] = sn[i].pos
		}
	}
	if needOrder && len(out) > 1 {
		sort.Ints(out)
	}
	return out
}

// matchCriteriaPositions 使用条件倒排或有序索引快速返回满足Excel条件表达式的全部0基下标
// 入参: crit 条件表达式标量值, needOrder 是否要求返回下标保持原表升序
// 返回: []int 匹配下标切片, bool 是否命中索引加速路径（false时回退线性扫描）
func (idx *xlsxVecIndex) matchCriteriaPositions(crit xlsxFormulaValue, needOrder bool) ([]int, bool) {
	idx.ensureCrit()
	switch crit.kind {
	case xlsxValEmpty:
		return idx.emptyOrBlank, true
	case xlsxValNum:
		return idx.matchCritNum(crit.num, needOrder), true
	case xlsxValBool:
		if crit.bval {
			return idx.trueAll, true
		}
		return idx.falseAll, true
	case xlsxValErr:
		return idx.errAll[strings.ToLower(crit.str)], true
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
			return idx.emptyOrBlank, true
		}
		if fv, err := strconv.ParseFloat(strings.TrimSpace(cs), 64); err == nil && !math.IsNaN(fv) && !math.IsInf(fv, 0) {
			return idx.matchCritNum(fv, needOrder), true
		}
		if strings.ContainsAny(cs, "*?~") {
			return nil, false
		}
		if strings.EqualFold(cs, "TRUE") || strings.EqualFold(cs, "FALSE") {
			return nil, false
		}
		return idx.strAll[strings.ToLower(cs)], true
	}
	if op == "<>" {
		return nil, false
	}
	if rest == "" {
		if op == "=" {
			return idx.emptyPos, true
		}
		return nil, true
	}
	if rv, err := strconv.ParseFloat(strings.TrimSpace(rest), 64); err == nil && !math.IsNaN(rv) && !math.IsInf(rv, 0) {
		return idx.matchPureNumRange(op, rv, needOrder), true
	}
	if strings.ContainsAny(rest, "*?~") {
		return nil, false
	}
	if strings.EqualFold(rest, "TRUE") || strings.EqualFold(rest, "FALSE") {
		if op == "=" {
			if strings.EqualFold(rest, "TRUE") {
				return idx.trueAll, true
			}
			return idx.falseAll, true
		}
		return nil, false
	}
	if op == "=" {
		return idx.strAll[strings.ToLower(rest)], true
	}
	return nil, false
}

// ResolveWebService 调用已配置的WebService回调，未配置时返回errors.ErrUnsupported
// 入参: ctx 取消Context, rawURL 请求URL字符串
// 返回: string 外部只读文本响应, error 回调或不支持错误
func (f FormulaResolverFuncs) ResolveWebService(ctx context.Context, rawURL string) (string, error) {
	if f.WebService == nil {
		return "", errors.ErrUnsupported
	}
	return f.WebService(ctx, rawURL)
}

// ResolveStockHistory 调用已配置的StockHistory回调，未配置时返回errors.ErrUnsupported
// 入参: ctx 取消Context, req 行情查询请求参数
// 返回: [][]any 二维表格结果数据, error 回调或不支持错误
func (f FormulaResolverFuncs) ResolveStockHistory(ctx context.Context, req StockHistoryRequest) ([][]any, error) {
	if f.StockHistory == nil {
		return nil, errors.ErrUnsupported
	}
	return f.StockHistory(ctx, req)
}

// ResolveFunction 调用已配置的通用扩展函数回调，未配置时返回未处理标志
// 入参: ctx 取消Context, name 规范化大写函数名, args 已求值Go参数切片
// 返回: any 返回值, bool 是否已处理, error 执行错误
func (f FormulaResolverFuncs) ResolveFunction(ctx context.Context, name string, args []any) (any, bool, error) {
	if f.Function == nil {
		return nil, false, nil
	}
	return f.Function(ctx, name, args)
}

// ResolveImage 调用已配置的IMAGE图片公式回调，未配置时返回errors.ErrUnsupported
// 入参: ctx 取消Context, source 图片URL或资源标识, altText 替代文本, sizing 缩放模式(0..3), height 自定义高度, width 自定义宽度
// 返回: string 图片公式求值结果文本, error 回调或不支持错误
func (f FormulaResolverFuncs) ResolveImage(ctx context.Context, source, altText string, sizing int, height, width float64) (string, error) {
	if f.Image == nil {
		return "", errors.ErrUnsupported
	}
	return f.Image(ctx, source, altText, sizing, height, width)
}

// ResolveTranslate 调用已配置的TRANSLATE翻译回调，未配置时返回errors.ErrUnsupported
// 入参: ctx 取消Context, text 待翻译文本, srcLang 源语言代码, dstLang 目标语言代码
// 返回: string 翻译结果文本, error 回调或不支持错误
func (f FormulaResolverFuncs) ResolveTranslate(ctx context.Context, text, srcLang, dstLang string) (string, error) {
	if f.Translate == nil {
		return "", errors.ErrUnsupported
	}
	return f.Translate(ctx, text, srcLang, dstLang)
}

// ResolveDetectLanguage 调用已配置的DETECTLANGUAGE语言识别回调，未配置时返回errors.ErrUnsupported
// 入参: ctx 取消Context, text 待检测文本
// 返回: string 识别出的语言代码, error 回调或不支持错误
func (f FormulaResolverFuncs) ResolveDetectLanguage(ctx context.Context, text string) (string, error) {
	if f.DetectLanguage == nil {
		return "", errors.ErrUnsupported
	}
	return f.DetectLanguage(ctx, text)
}

// ResolveCube 调用已配置的CUBE多维数据模型函数族回调，未配置时返回errors.ErrUnsupported
// 入参: ctx 取消Context, fnName 规范化大写CUBE函数名, args 已求值的文本参数列表
// 返回: string 多维模型查询结果文本, error 回调或不支持错误
func (f FormulaResolverFuncs) ResolveCube(ctx context.Context, fnName string, args []string) (string, error) {
	if f.Cube == nil {
		return "", errors.ErrUnsupported
	}
	return f.Cube(ctx, fnName, args)
}

// ResolveRTD 调用已配置的RTD实时数据回调，未配置时返回errors.ErrUnsupported
// 入参: ctx 取消Context, progID 实时数据服务ProgID, server 服务器名称, topics 主题参数切片
// 返回: string 实时数据返回值文本, error 回调或不支持错误
func (f FormulaResolverFuncs) ResolveRTD(ctx context.Context, progID, server string, topics []string) (string, error) {
	if f.RTD == nil {
		return "", errors.ErrUnsupported
	}
	return f.RTD(ctx, progID, server, topics)
}
