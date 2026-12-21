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
	"crypto/sha256"
	"encoding/binary"
	"fmt"
	"io/fs"
	"math"
	"strings"
	"sync"
	"unicode"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
	basefont "github.com/xiaoqidun/ooxgo/internal/base/font"
)

// EOT内嵌字体格式魔数、版本、标志及合成粗体步进比例常量
const (
	eotMagicNumber                = 0x504C
	eotVersion1                   = 0x00010000
	eotVersion201                 = 0x00020001
	eotVersion202                 = 0x00020002
	eotFlagCompressed             = 0x00000001
	eotFlagXOREncrypt             = 0x10000000
	eotXORMask                    = 0x50
	fontSyntheticBoldAdvanceRatio = 0.032
)

// UAX #9双向算法字符方向类型枚举
const (
	bidiL bidiType = iota
	bidiR
	bidiAL
	bidiEN
	bidiES
	bidiET
	bidiAN
	bidiCS
	bidiNSM
	bidiBN
	bidiB
	bidiS
	bidiWS
	bidiON
	bidiLRE
	bidiLRO
	bidiRLE
	bidiRLO
	bidiPDF
	bidiLRI
	bidiRLI
	bidiFSI
	bidiPDI
)

// fontFamilyReplacer 移除字体族名规范化时忽略的空白与标点分隔符
var fontFamilyReplacer = strings.NewReplacer(" ", "", "-", "", "_", "", ",", "", ".", "", "(", "", ")", "", "（", "", "）", "")

// officeFontAliases 保存Office度量等价字体与中英字体族名双向映射表
var officeFontAliases = map[string][]string{
	"calibri":        {"Calibri", "Carlito", "DengXian", "Microsoft YaHei", "Liberation Sans", "Arial"},
	"calibrilight":   {"Calibri Light", "Calibri", "Carlito", "DengXian", "Microsoft YaHei", "Liberation Sans"},
	"aptos":          {"Aptos", "Calibri", "Carlito", "DengXian", "Liberation Sans", "Arial"},
	"cambria":        {"Cambria", "Caladea", "SimSun", "Liberation Serif", "Times New Roman"},
	"arial":          {"Arial", "Liberation Sans", "Helvetica", "DejaVu Sans"},
	"helvetica":      {"Helvetica", "Arial", "Liberation Sans", "DejaVu Sans"},
	"timesnewroman":  {"Times New Roman", "Liberation Serif", "Times", "DejaVu Serif"},
	"times":          {"Times", "Times New Roman", "Liberation Serif", "DejaVu Serif"},
	"consolas":       {"Consolas", "Courier New", "Liberation Mono", "DejaVu Sans Mono"},
	"couriernew":     {"Courier New", "Consolas", "Liberation Mono", "DejaVu Sans Mono"},
	"courier":        {"Courier", "Courier New", "Liberation Mono", "DejaVu Sans Mono"},
	"宋体":             {"宋体", "SimSun", "NSimSun", "新宋体", "STSong", "Noto Serif CJK SC"},
	"simsun":         {"SimSun", "宋体", "NSimSun", "新宋体", "STSong", "Noto Serif CJK SC"},
	"新宋体":            {"新宋体", "NSimSun", "SimSun", "宋体", "STSong"},
	"nsimsun":        {"NSimSun", "新宋体", "SimSun", "宋体", "STSong"},
	"仿宋":             {"仿宋", "FangSong", "SimFang", "仿宋_GB2312", "STFangsong"},
	"fangsong":       {"FangSong", "仿宋", "SimFang", "仿宋_GB2312", "STFangsong"},
	"fangsonggb2312": {"仿宋_GB2312", "FangSong", "仿宋", "SimFang", "STFangsong"},
	"simfang":        {"SimFang", "FangSong", "仿宋", "STFangsong"},
	"楷体":             {"楷体", "KaiTi", "SimKai", "楷体_GB2312", "STKaiti"},
	"kaiti":          {"KaiTi", "楷体", "SimKai", "楷体_GB2312", "STKaiti"},
	"kaitigb2312":    {"楷体_GB2312", "KaiTi", "楷体", "SimKai", "STKaiti"},
	"simkai":         {"SimKai", "KaiTi", "楷体", "STKaiti"},
	"黑体":             {"黑体", "SimHei", "STHeiti", "Microsoft YaHei", "Noto Sans CJK SC"},
	"simhei":         {"SimHei", "黑体", "STHeiti", "Microsoft YaHei", "Noto Sans CJK SC"},
	"微软雅黑":           {"微软雅黑", "Microsoft YaHei", "Microsoft YaHei UI", "PingFang SC", "Noto Sans CJK SC", "SimHei"},
	"microsoftyahei": {"Microsoft YaHei", "微软雅黑", "Microsoft YaHei UI", "PingFang SC", "Noto Sans CJK SC", "SimHei"},
	"等线":             {"等线", "DengXian", "Microsoft YaHei", "SimHei", "Noto Sans CJK SC"},
	"dengxian":       {"DengXian", "等线", "Microsoft YaHei", "SimHei", "Noto Sans CJK SC"},
	"等线light":        {"等线 Light", "DengXian Light", "DengXian", "等线", "Microsoft YaHei"},
	"dengxianlight":  {"DengXian Light", "等线 Light", "DengXian", "等线", "Microsoft YaHei"},
}

// cjkFallbackFamilies 保存中日韩缺字回退候选字体族列表
var cjkFallbackFamilies = []string{
	"Microsoft YaHei",
	"SimSun",
	"DengXian",
	"SimHei",
	"PingFang SC",
	"Noto Sans CJK SC",
	"Noto Serif CJK SC",
	"FangSong",
	"KaiTi",
}

// latinFallbackFamilies 保存西文与符号缺字回退候选字体族列表
var latinFallbackFamilies = []string{
	"Calibri",
	"Arial",
	"Segoe UI",
	"Times New Roman",
	"Segoe UI Symbol",
	"Cambria Math",
	"Liberation Sans",
	"DejaVu Sans",
	"Microsoft YaHei",
	"SimSun",
}

// symbolFallbackFamilies 保存符号字体PUA映射为标准Unicode后的优先回退字体族列表
var symbolFallbackFamilies = []string{
	"Segoe UI Symbol",
	"Cambria Math",
	"DejaVu Sans",
	"Arial",
	"Calibri",
	"Microsoft YaHei",
	"SimSun",
}

// emojiFallbackFamilies 保存彩色Emoji与符号优先回退字体族列表
var emojiFallbackFamilies = []string{
	"Segoe UI Emoji",
	"Apple Color Emoji",
	"Noto Color Emoji",
	"Segoe UI Symbol",
	"DejaVu Sans",
}

// arabicFallbackFamilies 保存阿拉伯语优先回退字体族列表
var arabicFallbackFamilies = []string{
	"Segoe UI",
	"Tahoma",
	"Arial",
	"Traditional Arabic",
	"Simplified Arabic",
	"Noto Naskh Arabic",
	"Noto Sans Arabic",
	"DejaVu Sans",
}

// hebrewFallbackFamilies 保存希伯来语优先回退字体族列表
var hebrewFallbackFamilies = []string{
	"Segoe UI",
	"Arial",
	"David",
	"Tahoma",
	"Times New Roman",
	"Noto Sans Hebrew",
	"DejaVu Sans",
}

// thaiFallbackFamilies 保存泰语优先回退字体族列表
var thaiFallbackFamilies = []string{
	"Leelawadee UI",
	"Tahoma",
	"Cordia New",
	"Angsana New",
	"Noto Sans Thai",
	"Thonburi",
	"DejaVu Sans",
}

// devanagariFallbackFamilies 保存天城文优先回退字体族列表
var devanagariFallbackFamilies = []string{
	"Nirmala UI",
	"Mangal",
	"Kokila",
	"Noto Sans Devanagari",
	"Kohinoor Devanagari",
	"DejaVu Sans",
}

// asciiWidthCalibri 保存Calibri在1000-EM空间中的95个ASCII字符(0x20..0x7E)精确步进宽度表
var asciiWidthCalibri = [95]uint16{
	226, 326, 401, 498, 507, 715, 682, 221, 303, 303, 498, 498, 250, 306, 252, 386,
	507, 507, 507, 507, 507, 507, 507, 507, 507, 507, 268, 268, 498, 498, 498, 463,
	894, 579, 544, 533, 615, 488, 459, 631, 623, 252, 319, 520, 420, 855, 646, 662,
	517, 673, 543, 459, 487, 642, 567, 890, 519, 487, 468, 307, 386, 307, 498, 498,
	291, 479, 525, 423, 525, 498, 305, 471, 525, 230, 239, 455, 230, 799, 525, 527,
	525, 525, 349, 391, 335, 525, 452, 715, 433, 453, 395, 314, 460, 314, 498,
}

// asciiWidthArial 保存Arial在1000-EM空间中的95个ASCII字符(0x20..0x7E)精确步进宽度表
var asciiWidthArial = [95]uint16{
	278, 278, 355, 556, 556, 889, 667, 191, 333, 333, 389, 584, 278, 333, 278, 278,
	556, 556, 556, 556, 556, 556, 556, 556, 556, 556, 278, 278, 584, 584, 584, 556,
	1015, 667, 667, 722, 722, 667, 611, 778, 722, 278, 500, 667, 556, 833, 722, 778,
	667, 778, 722, 667, 611, 722, 667, 944, 667, 667, 611, 278, 278, 278, 469, 556,
	333, 556, 556, 500, 556, 556, 278, 556, 556, 222, 222, 500, 222, 833, 556, 556,
	556, 556, 333, 500, 278, 556, 500, 722, 500, 500, 500, 334, 260, 334, 584,
}

// asciiWidthTimesNewRoman 保存Times New Roman在1000-EM空间中的95个ASCII字符(0x20..0x7E)精确步进宽度表
var asciiWidthTimesNewRoman = [95]uint16{
	250, 333, 408, 500, 500, 833, 778, 180, 333, 333, 500, 564, 250, 333, 250, 278,
	500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 278, 278, 564, 564, 564, 444,
	921, 722, 667, 667, 722, 611, 556, 722, 722, 333, 389, 722, 611, 889, 722, 722,
	556, 722, 667, 556, 611, 722, 722, 944, 722, 722, 611, 333, 278, 333, 469, 500,
	333, 444, 500, 444, 500, 444, 333, 500, 500, 278, 278, 500, 278, 778, 500, 500,
	500, 500, 333, 389, 278, 500, 500, 722, 500, 500, 444, 480, 200, 480, 541,
}

// asciiWidthCourierNew 保存Courier New在1000-EM空间中的95个ASCII字符等宽表
var asciiWidthCourierNew = [95]uint16{
	600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600,
	600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600,
	600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600,
	600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600,
	600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600,
	600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600, 600,
}

// arabicFormMap 定义阿拉伯语及波斯语/乌尔都语扩展字母的四形(独立/词尾/词首/词中)与左右连接属性
var arabicFormMap = map[rune]arabicFormSpec{
	0x0621: {iso: 0xFE80},
	0x0622: {iso: 0xFE81, fin: 0xFE82, joinRight: true},
	0x0623: {iso: 0xFE83, fin: 0xFE84, joinRight: true},
	0x0624: {iso: 0xFE85, fin: 0xFE86, joinRight: true},
	0x0625: {iso: 0xFE87, fin: 0xFE88, joinRight: true},
	0x0626: {iso: 0xFE89, fin: 0xFE8A, ini: 0xFE8B, med: 0xFE8C, joinRight: true, joinLeft: true},
	0x0627: {iso: 0xFE8D, fin: 0xFE8E, joinRight: true},
	0x0628: {iso: 0xFE8F, fin: 0xFE90, ini: 0xFE91, med: 0xFE92, joinRight: true, joinLeft: true},
	0x0629: {iso: 0xFE93, fin: 0xFE94, joinRight: true},
	0x062A: {iso: 0xFE95, fin: 0xFE96, ini: 0xFE97, med: 0xFE98, joinRight: true, joinLeft: true},
	0x062B: {iso: 0xFE99, fin: 0xFE9A, ini: 0xFE9B, med: 0xFE9C, joinRight: true, joinLeft: true},
	0x062C: {iso: 0xFE9D, fin: 0xFE9E, ini: 0xFE9F, med: 0xFEA0, joinRight: true, joinLeft: true},
	0x062D: {iso: 0xFEA1, fin: 0xFEA2, ini: 0xFEA3, med: 0xFEA4, joinRight: true, joinLeft: true},
	0x062E: {iso: 0xFEA5, fin: 0xFEA6, ini: 0xFEA7, med: 0xFEA8, joinRight: true, joinLeft: true},
	0x062F: {iso: 0xFEA9, fin: 0xFEAA, joinRight: true},
	0x0630: {iso: 0xFEAB, fin: 0xFEAC, joinRight: true},
	0x0631: {iso: 0xFEAD, fin: 0xFEAE, joinRight: true},
	0x0632: {iso: 0xFEAF, fin: 0xFEB0, joinRight: true},
	0x0633: {iso: 0xFEB1, fin: 0xFEB2, ini: 0xFEB3, med: 0xFEB4, joinRight: true, joinLeft: true},
	0x0634: {iso: 0xFEB5, fin: 0xFEB6, ini: 0xFEB7, med: 0xFEB8, joinRight: true, joinLeft: true},
	0x0635: {iso: 0xFEB9, fin: 0xFEBA, ini: 0xFEBB, med: 0xFEBC, joinRight: true, joinLeft: true},
	0x0636: {iso: 0xFEBD, fin: 0xFEBE, ini: 0xFEBF, med: 0xFEC0, joinRight: true, joinLeft: true},
	0x0637: {iso: 0xFEC1, fin: 0xFEC2, ini: 0xFEC3, med: 0xFEC4, joinRight: true, joinLeft: true},
	0x0638: {iso: 0xFEC5, fin: 0xFEC6, ini: 0xFEC7, med: 0xFEC8, joinRight: true, joinLeft: true},
	0x0639: {iso: 0xFEC9, fin: 0xFECA, ini: 0xFECB, med: 0xFECC, joinRight: true, joinLeft: true},
	0x063A: {iso: 0xFECD, fin: 0xFECE, ini: 0xFECF, med: 0xFED0, joinRight: true, joinLeft: true},
	0x0640: {iso: 0x0640, fin: 0x0640, ini: 0x0640, med: 0x0640, joinRight: true, joinLeft: true},
	0x0641: {iso: 0xFED1, fin: 0xFED2, ini: 0xFED3, med: 0xFED4, joinRight: true, joinLeft: true},
	0x0642: {iso: 0xFED5, fin: 0xFED6, ini: 0xFED7, med: 0xFED8, joinRight: true, joinLeft: true},
	0x0643: {iso: 0xFED9, fin: 0xFEDA, ini: 0xFEDB, med: 0xFEDC, joinRight: true, joinLeft: true},
	0x0644: {iso: 0xFEDD, fin: 0xFEDE, ini: 0xFEDF, med: 0xFEE0, joinRight: true, joinLeft: true},
	0x0645: {iso: 0xFEE1, fin: 0xFEE2, ini: 0xFEE3, med: 0xFEE4, joinRight: true, joinLeft: true},
	0x0646: {iso: 0xFEE5, fin: 0xFEE6, ini: 0xFEE7, med: 0xFEE8, joinRight: true, joinLeft: true},
	0x0647: {iso: 0xFEE9, fin: 0xFEEA, ini: 0xFEEB, med: 0xFEEC, joinRight: true, joinLeft: true},
	0x0648: {iso: 0xFEED, fin: 0xFEEE, joinRight: true},
	0x0649: {iso: 0xFEEF, fin: 0xFEF0, joinRight: true},
	0x064A: {iso: 0xFEF1, fin: 0xFEF2, ini: 0xFEF3, med: 0xFEF4, joinRight: true, joinLeft: true},
	0x0671: {iso: 0xFB50, fin: 0xFB51, joinRight: true},
	0x0679: {iso: 0xFB66, fin: 0xFB67, ini: 0xFB68, med: 0xFB69, joinRight: true, joinLeft: true},
	0x067E: {iso: 0xFB56, fin: 0xFB57, ini: 0xFB58, med: 0xFB59, joinRight: true, joinLeft: true},
	0x0686: {iso: 0xFB7A, fin: 0xFB7B, ini: 0xFB7C, med: 0xFB7D, joinRight: true, joinLeft: true},
	0x0688: {iso: 0xFB88, fin: 0xFB89, joinRight: true},
	0x0691: {iso: 0xFB8C, fin: 0xFB8D, joinRight: true},
	0x0698: {iso: 0xFB8A, fin: 0xFB8B, joinRight: true},
	0x06A9: {iso: 0xFB8E, fin: 0xFB8F, ini: 0xFB90, med: 0xFB91, joinRight: true, joinLeft: true},
	0x06AF: {iso: 0xFB92, fin: 0xFB93, ini: 0xFB94, med: 0xFB95, joinRight: true, joinLeft: true},
	0x06BA: {iso: 0xFB9E, fin: 0xFB9F, joinRight: true},
	0x06BE: {iso: 0xFBAA, fin: 0xFBAB, ini: 0xFBAC, med: 0xFBAD, joinRight: true, joinLeft: true},
	0x06C0: {iso: 0xFBA4, fin: 0xFBA5, joinRight: true},
	0x06C1: {iso: 0xFBA6, fin: 0xFBA7, ini: 0xFBA8, med: 0xFBA9, joinRight: true, joinLeft: true},
	0x06C2: {iso: 0xFBA4, fin: 0xFBA5, joinRight: true},
	0x06C3: {iso: 0x06C3, fin: 0x06C3, joinRight: true},
	0x06CC: {iso: 0xFBFC, fin: 0xFBFD, ini: 0xFBFE, med: 0xFBFF, joinRight: true, joinLeft: true},
	0x06D2: {iso: 0xFBAE, fin: 0xFBAF, joinRight: true},
	0x06D3: {iso: 0xFBB0, fin: 0xFBB1, joinRight: true},
	0x06D5: {iso: 0xFEE9, fin: 0xFEEA, joinRight: true},
}

// arabicLamAlefMap 定义阿拉伯语Lam与4种Alef变体的强制连字独立/词尾形映射
var arabicLamAlefMap = map[rune][2]rune{
	0x0622: {0xFEF5, 0xFEF6},
	0x0623: {0xFEF7, 0xFEF8},
	0x0625: {0xFEF9, 0xFEFA},
	0x0627: {0xFEFB, 0xFEFC},
}

// bidiMirrorMap 定义标准Unicode Bidi_Mirrored成对括号与不等号镜像表
var bidiMirrorMap = map[rune]rune{
	'(': ')', ')': '(',
	'[': ']', ']': '[',
	'{': '}', '}': '{',
	'<': '>', '>': '<',
	'«': '»', '»': '«',
	'‹': '›', '›': '‹',
	'（': '）', '）': '（',
	'《': '》', '》': '《',
	'〈': '〉', '〉': '〈',
	'【': '】', '】': '【',
	'「': '」', '」': '「',
	'『': '』', '』': '『',
	'〔': '〕', '〕': '〔',
	'〖': '〗', '〗': '〖',
	'［': '］', '］': '［',
	'｛': '｝', '｝': '｛',
	'≤': '≥', '≥': '≤',
	'⊂': '⊃', '⊃': '⊂',
	'⊆': '⊇', '⊇': '⊆',
}

// bidiBracketOpenToClose 定义UAX #9 N0配对括号算法的开括号到闭括号映射表
var bidiBracketOpenToClose = map[rune]rune{
	'(': ')',
	'[': ']',
	'{': '}',
	'<': '>',
	'«': '»',
	'‹': '›',
	'（': '）',
	'［': '］',
	'｛': '｝',
	'【': '】',
	'《': '》',
	'〈': '〉',
	'「': '」',
	'『': '』',
	'〔': '〕',
	'〖': '〗',
}

// bidiBracketCloseSet 定义UAX #9 N0配对括号算法的闭括号快速查询集合
var bidiBracketCloseSet = map[rune]bool{
	')': true,
	']': true,
	'}': true,
	'>': true,
	'»': true,
	'›': true,
	'）': true,
	'］': true,
	'｝': true,
	'】': true,
	'》': true,
	'〉': true,
	'」': true,
	'』': true,
	'〕': true,
	'〗': true,
}

// symbolFontMap 定义Adobe Symbol编码到标准Unicode码点的完整映射表
var symbolFontMap = [256]rune{
	0x20: ' ', 0x21: '!', 0x22: '\u2200', 0x23: '#', 0x24: '\u2203', 0x25: '%', 0x26: '&', 0x27: '\u220B',
	0x28: '(', 0x29: ')', 0x2A: '\u2217', 0x2B: '+', 0x2C: ',', 0x2D: '\u2212', 0x2E: '.', 0x2F: '/',
	0x30: '0', 0x31: '1', 0x32: '2', 0x33: '3', 0x34: '4', 0x35: '5', 0x36: '6', 0x37: '7',
	0x38: '8', 0x39: '9', 0x3A: ':', 0x3B: ';', 0x3C: '<', 0x3D: '=', 0x3E: '>', 0x3F: '?',
	0x40: '\u2245', 0x41: '\u0391', 0x42: '\u0392', 0x43: '\u03A7', 0x44: '\u0394', 0x45: '\u0395', 0x46: '\u03A6', 0x47: '\u0393',
	0x48: '\u0397', 0x49: '\u0399', 0x4A: '\u03D1', 0x4B: '\u039A', 0x4C: '\u039B', 0x4D: '\u039C', 0x4E: '\u039D', 0x4F: '\u039F',
	0x50: '\u03A0', 0x51: '\u0398', 0x52: '\u03A1', 0x53: '\u03A3', 0x54: '\u03A4', 0x55: '\u03A5', 0x56: '\u03C2', 0x57: '\u03A9',
	0x58: '\u039E', 0x59: '\u03A8', 0x5A: '\u0396', 0x5B: '[', 0x5C: '\u2234', 0x5D: ']', 0x5E: '\u22A5', 0x5F: '_',
	0x60: '\u203E', 0x61: '\u03B1', 0x62: '\u03B2', 0x63: '\u03C7', 0x64: '\u03B4', 0x65: '\u03B5', 0x66: '\u03C6', 0x67: '\u03B3',
	0x68: '\u03B7', 0x69: '\u03B9', 0x6A: '\u03D5', 0x6B: '\u03BA', 0x6C: '\u03BB', 0x6D: '\u03BC', 0x6E: '\u03BD', 0x6F: '\u03BF',
	0x70: '\u03C0', 0x71: '\u03B8', 0x72: '\u03C1', 0x73: '\u03C3', 0x74: '\u03C4', 0x75: '\u03C5', 0x76: '\u03D6', 0x77: '\u03C9',
	0x78: '\u03BE', 0x79: '\u03C8', 0x7A: '\u03B6', 0x7B: '{', 0x7C: '|', 0x7D: '}', 0x7E: '\u223C',
	0xA0: '\u20AC', 0xA1: '\u03D2', 0xA2: '\u2032', 0xA3: '\u2264', 0xA4: '\u2044', 0xA5: '\u221E', 0xA6: '\u0192', 0xA7: '\u2663',
	0xA8: '\u2666', 0xA9: '\u2665', 0xAA: '\u2660', 0xAB: '\u2194', 0xAC: '\u2190', 0xAD: '\u2191', 0xAE: '\u2192', 0xAF: '\u2193',
	0xB0: '\u00B0', 0xB1: '\u00B1', 0xB2: '\u2033', 0xB3: '\u2265', 0xB4: '\u00D7', 0xB5: '\u221D', 0xB6: '\u2202', 0xB7: '\u2022',
	0xB8: '\u00F7', 0xB9: '\u2260', 0xBA: '\u2261', 0xBB: '\u2248', 0xBC: '\u2026', 0xBD: '\u23D0', 0xBE: '\u23AF', 0xBF: '\u21B5',
	0xC0: '\u2135', 0xC1: '\u2111', 0xC2: '\u211C', 0xC3: '\u2118', 0xC4: '\u2297', 0xC5: '\u2295', 0xC6: '\u2205', 0xC7: '\u2229',
	0xC8: '\u222A', 0xC9: '\u2283', 0xCA: '\u2287', 0xCB: '\u2284', 0xCC: '\u2282', 0xCD: '\u2286', 0xCE: '\u2208', 0xCF: '\u2209',
	0xD0: '\u2220', 0xD1: '\u2207', 0xD2: '\u00AE', 0xD3: '\u00A9', 0xD4: '\u2122', 0xD5: '\u220F', 0xD6: '\u221A', 0xD7: '\u22C5',
	0xD8: '\u00AC', 0xD9: '\u2227', 0xDA: '\u2228', 0xDB: '\u21D4', 0xDC: '\u21D0', 0xDD: '\u21D1', 0xDE: '\u21D2', 0xDF: '\u21D3',
	0xE0: '\u25CA', 0xE1: '\u2329', 0xE2: '\u00AE', 0xE3: '\u00A9', 0xE4: '\u2122', 0xE5: '\u2211', 0xE6: '\u239B', 0xE7: '\u239C',
	0xE8: '\u239D', 0xE9: '\u23A1', 0xEA: '\u23A2', 0xEB: '\u23A3', 0xEC: '\u23A7', 0xED: '\u23A8', 0xEE: '\u23A9', 0xEF: '\u23AA',
	0xF1: '\u232A', 0xF2: '\u222B', 0xF3: '\u2320', 0xF4: '\u23AE', 0xF5: '\u2321', 0xF6: '\u239E', 0xF7: '\u239F', 0xF8: '\u23A0',
	0xF9: '\u23A4', 0xFA: '\u23A5', 0xFB: '\u23A6', 0xFC: '\u23AB', 0xFD: '\u23AC', 0xFE: '\u23AD',
}

// wingdingsFontMap 定义Microsoft Wingdings编码到标准Unicode码点的完整映射表
var wingdingsFontMap = [256]rune{
	0x20: ' ', 0x21: '\u270F', 0x22: '\u2702', 0x23: '\u2701', 0x24: '\U0001F453', 0x25: '\U0001F56D', 0x26: '\U0001F56E', 0x27: '\U0001F56F',
	0x28: '\u260E', 0x29: '\u2706', 0x2A: '\u2709', 0x2B: '\u2709', 0x2C: '\U0001F4EA', 0x2D: '\U0001F4EB', 0x2E: '\U0001F4EC', 0x2F: '\U0001F4ED',
	0x30: '\U0001F4C1', 0x31: '\U0001F4C2', 0x32: '\U0001F4C4', 0x33: '\U0001F5CF', 0x34: '\U0001F5D0', 0x35: '\U0001F5C4', 0x36: '\u231B', 0x37: '\u2328',
	0x38: '\U0001F5B1', 0x39: '\U0001F5B2', 0x3A: '\U0001F5A5', 0x3B: '\U0001F5A8', 0x3C: '\U0001F4E0', 0x3D: '\U0001F5AD', 0x3E: '\U0001F4BE', 0x3F: '\U0001F5B4',
	0x40: '\u270D', 0x41: '\u270C', 0x42: '\U0001F44C', 0x43: '\U0001F44D', 0x44: '\U0001F44E', 0x45: '\u261C', 0x46: '\u261E', 0x47: '\u261D',
	0x48: '\u261F', 0x49: '\u270B', 0x4A: '\u263A', 0x4B: '\U0001F610', 0x4C: '\u2639', 0x4D: '\U0001F4A3', 0x4E: '\u2620', 0x4F: '\u2690',
	0x50: '\u2691', 0x51: '\u2708', 0x52: '\u263C', 0x53: '\U0001F4A7', 0x54: '\u2744', 0x55: '\u271E', 0x56: '\u271E', 0x57: '\u2720',
	0x58: '\u2721', 0x59: '\u262A', 0x5A: '\u262F', 0x5B: '\U0001F549', 0x5C: '\u2638', 0x5D: '\u2648', 0x5E: '\u2649', 0x5F: '\u264A',
	0x60: '\u264B', 0x61: '\u264C', 0x62: '\u264D', 0x63: '\u264E', 0x64: '\u264F', 0x65: '\u2650', 0x66: '\u2651', 0x67: '\u2652',
	0x68: '\u2653', 0x69: '\u2756', 0x6A: '\u2756', 0x6B: '\u25CF', 0x6C: '\u25CF', 0x6D: '\u274D', 0x6E: '\u25A0', 0x6F: '\u25A1',
	0x70: '\u25A1', 0x71: '\u2751', 0x72: '\u2752', 0x73: '\u25C6', 0x74: '\u25C6', 0x75: '\u25C6', 0x76: '\u2756', 0x77: '\u25C7',
	0x78: '\u2327', 0x79: '\u2353', 0x7A: '\u2318', 0x7B: '\u2740', 0x7C: '\u273F', 0x7D: '\u275D', 0x7E: '\u275E',
	0x80: '\u24EA', 0x81: '\u2460', 0x82: '\u2461', 0x83: '\u2462', 0x84: '\u2463', 0x85: '\u2464', 0x86: '\u2465', 0x87: '\u2466',
	0x88: '\u2467', 0x89: '\u2468', 0x8A: '\u2469', 0x8B: '\u24FF', 0x8C: '\u2776', 0x8D: '\u2777', 0x8E: '\u2778', 0x8F: '\u2779',
	0x90: '\u277A', 0x91: '\u277B', 0x92: '\u277C', 0x93: '\u277D', 0x94: '\u277E', 0x95: '\u277F', 0x9E: '\u00B7', 0x9F: '\u2022',
	0xA0: '\u25AA', 0xA1: '\u25CB', 0xA2: '\u25CB', 0xA3: '\u25CB', 0xA4: '\u25C9', 0xA5: '\u25CE', 0xA6: '\u274F', 0xA7: '\u25AA',
	0xA8: '\u25A1', 0xA9: '\u2605', 0xAA: '\u2726', 0xAB: '\u2605', 0xAC: '\u2736', 0xAD: '\u2734', 0xAE: '\u2739', 0xAF: '\u2735',
	0xB0: '\u2316', 0xB1: '\u2316', 0xB2: '\u2727', 0xB3: '\u2726', 0xB4: '\u2753', 0xB5: '\u272A', 0xB6: '\u2730',
	0xB7: '\U0001F550', 0xB8: '\U0001F551', 0xB9: '\U0001F552', 0xBA: '\U0001F553', 0xBB: '\U0001F554', 0xBC: '\U0001F555',
	0xBD: '\U0001F556', 0xBE: '\U0001F557', 0xBF: '\U0001F558', 0xC0: '\U0001F559', 0xC1: '\U0001F55A', 0xC2: '\U0001F55B',
	0xD5: '\u232B', 0xD6: '\u2326', 0xD8: '\u27A2', 0xD9: '\u27A3', 0xDA: '\u27A4', 0xDF: '\u2190',
	0xE0: '\u2192', 0xE1: '\u2191', 0xE2: '\u2193', 0xE3: '\u2196', 0xE4: '\u2197', 0xE5: '\u2199', 0xE6: '\u2198', 0xE7: '\u21E6',
	0xE8: '\u21E8', 0xE9: '\u21E7', 0xEA: '\u21E9', 0xEB: '\u21F3', 0xEC: '\u2B04', 0xED: '\u2B05', 0xEE: '\u27A1', 0xEF: '\u21E6',
	0xF0: '\u21E8', 0xF1: '\u21E7', 0xF2: '\u21E9', 0xF3: '\u2194', 0xF4: '\u2195', 0xF5: '\u2196', 0xF6: '\u2197', 0xF7: '\u2199',
	0xF8: '\u2198', 0xF9: '\u25AD', 0xFA: '\u25AA', 0xFB: '\u2717', 0xFC: '\u2713', 0xFD: '\u2612', 0xFE: '\u2611',
}

// wingdings2FontMap 定义Microsoft Wingdings 2编码到标准Unicode码点的完整映射表
var wingdings2FontMap = [256]rune{
	0x20: ' ', 0x21: '\u270E', 0x22: '\u270F', 0x23: '\u2710', 0x24: '\u2711', 0x25: '\u2702', 0x26: '\u2704', 0x27: '\u2701',
	0x28: '\u260E', 0x29: '\u2706', 0x2A: '\u2709', 0x36: '\u261C', 0x37: '\u261E', 0x38: '\u261D', 0x39: '\u261F',
	0x4F: '\u2717', 0x50: '\u2713', 0x51: '\u2717', 0x52: '\u2611', 0x53: '\u2612', 0x54: '\u2612', 0x55: '\u2297', 0x56: '\u2298',
	0x57: '\u2295', 0x58: '\u2296', 0x59: '\u2299', 0x5A: '\u229B', 0x5B: '\u2609', 0x5C: '\u263D', 0x5D: '\u263E', 0x5E: '\u263C',
	0x6A: '\u24EA', 0x6B: '\u2460', 0x6C: '\u2461', 0x6D: '\u2462', 0x6E: '\u2463', 0x6F: '\u2464', 0x70: '\u2465', 0x71: '\u2466',
	0x72: '\u2467', 0x73: '\u2468', 0x74: '\u2469', 0x75: '\u24FF', 0x76: '\u2776', 0x77: '\u2777', 0x78: '\u2778', 0x79: '\u2779',
	0x7A: '\u277A', 0x7B: '\u277B', 0x7C: '\u277C', 0x7D: '\u277D', 0x7E: '\u277E', 0x7F: '\u277F',
	0x80: '\u24EA', 0x81: '\u2780', 0x82: '\u2781', 0x83: '\u2782', 0x84: '\u2783', 0x85: '\u2784', 0x86: '\u2785', 0x87: '\u2786',
	0x88: '\u2787', 0x89: '\u2788', 0x8A: '\u2789', 0x8B: '\u24FF', 0x8C: '\u278A', 0x8D: '\u278B', 0x8E: '\u278C', 0x8F: '\u278D',
	0x90: '\u278E', 0x91: '\u278F', 0x92: '\u2790', 0x93: '\u2791', 0x94: '\u2792', 0x95: '\u2793',
	0x96: '\u2022', 0x97: '\u2022', 0x98: '\u25CF', 0x99: '\u25CB', 0x9A: '\u25CF', 0x9B: '\u25CB', 0x9C: '\u25CE', 0x9D: '\u25C9',
	0x9E: '\u25AA', 0x9F: '\u25A0', 0xA0: '\u25A1', 0xA1: '\u25A1', 0xA2: '\u25A0', 0xA3: '\u25A0', 0xA4: '\u25A1', 0xA5: '\u25A3',
	0xA6: '\u25B2', 0xA7: '\u25B3', 0xA8: '\u25BC', 0xA9: '\u25BD', 0xAA: '\u25C0', 0xAB: '\u25C1', 0xAC: '\u25B6', 0xAD: '\u25B7',
	0xAE: '\u25C6', 0xAF: '\u25C6', 0xB0: '\u25C7', 0xB1: '\u25C6', 0xB2: '\u25C7', 0xB3: '\u25C8', 0xB4: '\u2756',
	0xBA: '\u2605', 0xBB: '\u2606', 0xBC: '\u2726', 0xBD: '\u2727', 0xBE: '\u2734', 0xBF: '\u2736',
	0xC0: '\u2737', 0xC1: '\u2738', 0xC2: '\u2739', 0xC3: '\u273A', 0xC4: '\u273B', 0xC5: '\u273C', 0xC6: '\u273D', 0xC7: '\u273E',
	0xC8: '\u273F', 0xC9: '\u2740', 0xCA: '\u2741', 0xCB: '\u2742', 0xCC: '\u2743', 0xCD: '\u2744', 0xCE: '\u2745', 0xCF: '\u2746',
	0xD0: '\u2747', 0xD1: '\u2748', 0xD2: '\u2749', 0xD3: '\u274A', 0xD4: '\u274B',
}

// wingdings3FontMap 定义Microsoft Wingdings 3方向箭头到标准Unicode码点的完整映射表
var wingdings3FontMap = [256]rune{
	0x20: ' ', 0x21: '\u2190', 0x22: '\u2192', 0x23: '\u2191', 0x24: '\u2193', 0x25: '\u2196', 0x26: '\u2197', 0x27: '\u2199',
	0x28: '\u2198', 0x29: '\u21E4', 0x2A: '\u21E5', 0x2B: '\u2912', 0x2C: '\u2913', 0x2D: '\u2194', 0x2E: '\u2195', 0x2F: '\u21B0',
	0x30: '\u21B1', 0x31: '\u21B2', 0x32: '\u21B3', 0x33: '\u21B5', 0x34: '\u21A9', 0x35: '\u21AA', 0x36: '\u21BB', 0x37: '\u21BA',
	0x38: '\u21C6', 0x39: '\u21C5', 0x3A: '\u21CC', 0x3B: '\u21CB', 0x3C: '\u21D0', 0x3D: '\u21D2', 0x3E: '\u21D1', 0x3F: '\u21D3',
	0x40: '\u21D4', 0x41: '\u21D5', 0x42: '\u21D6', 0x43: '\u21D7', 0x44: '\u21D9', 0x45: '\u21D8', 0x46: '\u21E6', 0x47: '\u21E8',
	0x48: '\u21E7', 0x49: '\u21E9', 0x4A: '\u21F3', 0x4B: '\u2B04', 0x4C: '\u2B05', 0x4D: '\u27A1', 0x4E: '\u2B06', 0x4F: '\u2B07',
	0x50: '\u25B2', 0x51: '\u25BC', 0x52: '\u25B3', 0x53: '\u25BD', 0x54: '\u25C0', 0x55: '\u25B6', 0x56: '\u25C1', 0x57: '\u25B7',
	0x58: '\u25B4', 0x59: '\u25BE', 0x5A: '\u25C2', 0x5B: '\u25B8', 0x5C: '\u25B5', 0x5D: '\u25BF', 0x5E: '\u25C3', 0x5F: '\u25B9',
	0x60: '\u25B2', 0x61: '\u25BC', 0x62: '\u25C0', 0x63: '\u25B6', 0x64: '\u25B3', 0x65: '\u25BD', 0x66: '\u25C1', 0x67: '\u25B7',
	0x68: '\u2190', 0x69: '\u2192', 0x6A: '\u2191', 0x6B: '\u2193', 0x6C: '\u2196', 0x6D: '\u2197', 0x6E: '\u2199', 0x6F: '\u2198',
	0x70: '\u25B2', 0x71: '\u25BC', 0x72: '\u25C4', 0x73: '\u25BA', 0x74: '\u25B3', 0x75: '\u25BD', 0x76: '\u25C1', 0x77: '\u25B7',
	0x78: '\u2794', 0x79: '\u27A1', 0x7A: '\u2B05', 0x7B: '\u2B06', 0x7C: '\u2B07', 0x7D: '\u27A2', 0x7E: '\u27A4',
	0x80: '\u2190', 0x81: '\u2192', 0x82: '\u2191', 0x83: '\u2193', 0x84: '\u2194', 0x85: '\u2195', 0x86: '\u2196', 0x87: '\u2197',
	0x88: '\u2199', 0x89: '\u2198', 0x8A: '\u21D0', 0x8B: '\u21D2', 0x8C: '\u21D1', 0x8D: '\u21D3', 0x8E: '\u21D4', 0x8F: '\u21D5',
	0xA0: '\u21E6', 0xA1: '\u21E8', 0xA2: '\u21E7', 0xA3: '\u21E9', 0xA4: '\u21F3', 0xA5: '\u2B04', 0xA6: '\u2B05', 0xA7: '\u27A1',
	0xA8: '\u2B06', 0xA9: '\u2B07', 0xAA: '\u2794', 0xAB: '\u2799', 0xAC: '\u279B', 0xAD: '\u279C', 0xAE: '\u279D', 0xAF: '\u279E',
	0xB0: '\u279F', 0xB1: '\u27A0', 0xB2: '\u27A2', 0xB3: '\u27A3', 0xB4: '\u27A4', 0xB5: '\u27A5', 0xB6: '\u27A6', 0xB7: '\u27A7',
}

// webdingsFontMap 定义Microsoft Webdings图标编码到标准Unicode码点的完整映射表
var webdingsFontMap = [256]rune{
	0x20: ' ', 0x21: '\U0001F577', 0x22: '\U0001F578', 0x23: '\U0001F572', 0x24: '\U0001F576', 0x25: '\U0001F3C6', 0x26: '\U0001F396',
	0x28: '\U0001F5E8', 0x29: '\U0001F5E9', 0x2A: '\U0001F5EA', 0x2B: '\U0001F5EB', 0x2C: '\U0001F336', 0x2D: '\U0001F397',
	0x31: '\U0001F5D5', 0x32: '\U0001F5D6', 0x33: '\u25C0', 0x34: '\u25B6', 0x35: '\u25B2', 0x36: '\u25BC', 0x37: '\u23EA',
	0x38: '\u23E9', 0x39: '\u23EE', 0x3A: '\u23ED', 0x3B: '\u23F8', 0x3C: '\u23F9', 0x3D: '\u23FA', 0x3E: '\U0001F5DA',
	0x41: '\u2708', 0x42: '\U0001F3E0', 0x43: '\U0001F3D8', 0x44: '\U0001F3E2', 0x45: '\U0001F3ED', 0x47: '\U0001F3DE', 0x48: '\U0001F3E0',
	0x4A: '\U0001F3DD', 0x4B: '\U0001F6E3', 0x4C: '\U0001F50D', 0x4D: '\U0001F3D4', 0x4E: '\U0001F441', 0x4F: '\U0001F442',
	0x50: '\U0001F3DE', 0x51: '\U0001F3D5', 0x52: '\U0001F6E4', 0x53: '\U0001F3DF', 0x54: '\U0001F6F3', 0x55: '\U0001F56C',
	0x56: '\U0001F508', 0x57: '\U0001F50A', 0x58: '\U0001F509', 0x59: '\u2665', 0x5A: '\U0001F490', 0x5B: '\U0001F5E8', 0x5C: '\U0001F5E9',
	0x61: '\u2713', 0x62: '\U0001F6B2', 0x63: '\u25A1', 0x64: '\U0001F6E1', 0x65: '\U0001F4E6', 0x66: '\U0001F692', 0x67: '\u25A0',
	0x68: '\U0001F691', 0x69: '\u2139', 0x6A: '\U0001F6E9', 0x6B: '\U0001F6F0', 0x6C: '\U0001F7C8', 0x6D: '\U0001F574', 0x6E: '\u25CF',
	0x6F: '\U0001F6A4', 0x70: '\U0001F694', 0x71: '\u2756', 0x72: '\u2717', 0x73: '\u2753', 0x74: '\U0001F69B', 0x75: '\U0001F68C',
	0x76: '\U0001F68D', 0x77: '\u2691', 0x78: '\u2716', 0x79: '\u2665', 0x7A: '\u2605', 0x7B: '\u2740', 0x7C: '\u2502', 0x7D: '\u275D', 0x7E: '\u275E',
	0xA1: '\u2663', 0xA2: '\u2666', 0xA3: '\u2665', 0xA4: '\u2660', 0xA7: '\u25AA', 0xA8: '\u25A1', 0xB7: '\u2022', 0xFC: '\u2713', 0xFE: '\u2611',
}

// latinOnlyOfficeCJKFallback 映射纯西文Office字体在无本地字库时的默认东亚字体族
var latinOnlyOfficeCJKFallback = map[string]string{
	"":              "DengXian",
	"calibri":       "DengXian",
	"calibrilight":  "DengXian",
	"aptos":         "DengXian",
	"aptosdisplay":  "DengXian",
	"arial":         "DengXian",
	"helvetica":     "DengXian",
	"verdana":       "DengXian",
	"tahoma":        "DengXian",
	"trebuchetms":   "DengXian",
	"segoeui":       "DengXian",
	"consolas":      "DengXian",
	"couriernew":    "DengXian",
	"courier":       "DengXian",
	"cambria":       "SimSun",
	"timesnewroman": "SimSun",
	"times":         "SimSun",
	"georgia":       "SimSun",
}

// bidiType 表示UAX #9双向字符分类类型
type bidiType uint8

// arabicFormSpec 描述单个阿拉伯字母的四形呈现码点与左右连接能力
type arabicFormSpec struct {
	iso       rune
	fin       rune
	ini       rune
	med       rune
	joinRight bool
	joinLeft  bool
}

// bidiRun 描述经过UAX #9双向算法重排后的单段视觉顺序文本及其RTL方向与嵌入层级
type bidiRun struct {
	Text  string
	RTL   bool
	Level int
}

// bidiClusterItem 保存参与UAX #9分级与视觉重排的单个字形簇单元
type bidiClusterItem struct {
	text          string
	firstRune     rune
	origT         bidiType
	curT          bidiType
	level         int
	runIdx        int
	byteStart     int
	byteEnd       int
	isVirtual     bool
	isIsolateInit bool
	pairedPDI     int
	pairedInit    int
}

// bidiVisualSpan 描述经UAX#9段落级解析后的一段同向视觉切片（精确回溯原始Run与字节区间）
type bidiVisualSpan struct {
	runIdx int
	start  int
	end    int
	level  uint8
	rtl    bool
}

// bidiStackFrame 保存UAX #9 X1-X8方向嵌入与隔离栈帧状态
type bidiStackFrame struct {
	level    int
	override bidiType
	isolate  bool
	initIdx  int
}

// bidiLevelRun 保存UAX #9 X10单个同层级连续字符下标切片
type bidiLevelRun struct {
	level   int
	indices []int
}

// bidiBracketEntry 保存UAX #9 N0配对括号扫描栈中的单个开括号记录
type bidiBracketEntry struct {
	pos   int
	close rune
}

// bidiBracketPair 保存UAX #9 N0算法匹配出的一对开闭括号在IRS中的位置
type bidiBracketPair struct {
	openPos  int
	closePos int
}

// FontQuery 描述外部自定义字体查找回调的查询条件
type FontQuery struct {
	Family string
	Bold   bool
	Italic bool
	Rune   rune
}

// FontLookupFunc 允许调用方按字体族名、样式与字符码点返回外部字体字节及TTC索引
type FontLookupFunc func(FontQuery) (data []byte, faceIndex int, err error)

// FontOptions 配置字体目录、文件系统、自定义回调与系统字体开关
type FontOptions struct {
	Dirs          []string
	FS            []fs.FS
	Lookup        FontLookupFunc
	DisableSystem bool
}

// positionedGlyph 表示完成字符映射、连字、字偶距、附标定位与彩色信息提取后的单个字形结果
type positionedGlyph struct {
	Face          *basefont.Face
	GID           uint16
	X             float64
	XOffset       float64
	YOffset       float64
	Advance       float64
	Rune          rune
	Cluster       string
	ColorLayers   []basefont.ColorGlyphLayer
	BitmapData    []byte
	BitmapFormat  string
	BitmapMetrics SceneColorGlyphMetrics
}

// scriptRun 表示按字符脚本拆分后的同字族连续文本片段
type scriptRun struct {
	Text   string
	Script string
	Family string
}

// fontStyleKey 标识规范化字体族名与粗斜体组合键
type fontStyleKey struct {
	family string
	bold   bool
	italic bool
}

// fontRuneKey 标识字体族名、样式与单个Unicode码点的缓存键
type fontRuneKey struct {
	family string
	bold   bool
	italic bool
	r      rune
}

// fontBlobKey 按内容SHA-256摘要与TTC集合索引唯一标识已解析字体面
type fontBlobKey struct {
	sum   [32]byte
	index int
}

// outlineCacheKey 标识字体面与字形编号对应的矢量轮廓缓存键
type outlineCacheKey struct {
	face *basefont.Face
	gid  uint16
}

// cachedGlyphOutline 保存单个字形的1-EM矢量轮廓缓存结果
type cachedGlyphOutline struct {
	path gfxgo.Path
	ok   bool
}

// resolvedGlyph 保存缺字回退解析后的有效字体面与字形编号
type resolvedGlyph struct {
	face *basefont.Face
	gid  uint16
}

// embeddedFontEntry 保存文档内嵌字体及其规范化族名与粗斜体属性
type embeddedFontEntry struct {
	family string
	norm   string
	bold   bool
	italic bool
	face   *basefont.Face
}

// fontCatalog 提供并发安全的文档内嵌、用户回调、文件系统、目录与系统字体目录
type fontCatalog struct {
	opts           FontOptions
	lookup         FontLookupFunc
	disableSystem  bool
	warning        WarningFunc
	fsResolver     *basefont.Resolver
	dirResolver    *basefont.Resolver
	resolver       *basefont.Resolver
	mu             sync.RWMutex
	embedded       map[fontStyleKey]*basefont.Face
	embeddedList   []embeddedFontEntry
	parsedByHash   map[fontBlobKey]*basefont.Face
	resolveCache   map[fontStyleKey]*basefont.Face
	runeCache      map[fontRuneKey]resolvedGlyph
	outlineCache   map[outlineCacheKey]cachedGlyphOutline
	warnedFallback map[string]bool
}

// cloneFontOptions 深拷贝FontOptions中的切片字段以避免调用方后续修改引发数据竞争
// 入参: opts 原始字体配置选项
// 返回: FontOptions 深拷贝后的字体配置选项
func cloneFontOptions(opts FontOptions) FontOptions {
	cp := opts
	if len(opts.Dirs) > 0 {
		cp.Dirs = append([]string(nil), opts.Dirs...)
	}
	if len(opts.FS) > 0 {
		cp.FS = append([]fs.FS(nil), opts.FS...)
	}
	return cp
}

// newFontCatalogWithOptions 使用完整FontOptions与可选诊断回调创建并发安全字体目录
// 入参: opts 字体配置选项, warn 非致命诊断回调函数
// 返回: *fontCatalog 并发安全字体目录实例
func newFontCatalogWithOptions(opts FontOptions, warn WarningFunc) *fontCatalog {
	cp := cloneFontOptions(opts)
	var fsRes *basefont.Resolver
	if len(cp.FS) > 0 {
		fsRes = basefont.NewResolver(basefont.Options{FS: cp.FS, DisableSystem: true})
	}
	var dirRes *basefont.Resolver
	if len(cp.Dirs) > 0 {
		dirRes = basefont.NewResolver(basefont.Options{Dirs: cp.Dirs, DisableSystem: true})
	}
	var sysRes *basefont.Resolver
	if !cp.DisableSystem {
		sysRes = basefont.NewResolver(basefont.Options{DisableSystem: false})
	}
	return &fontCatalog{
		opts:          cp,
		lookup:        cp.Lookup,
		disableSystem: cp.DisableSystem,
		warning:       warn,
		fsResolver:    fsRes,
		dirResolver:   dirRes,
		resolver:      sysRes,
		embedded:      make(map[fontStyleKey]*basefont.Face),
		parsedByHash:  make(map[fontBlobKey]*basefont.Face),
		resolveCache:  make(map[fontStyleKey]*basefont.Face),
		runeCache:     make(map[fontRuneKey]resolvedGlyph),
		outlineCache:  make(map[outlineCacheKey]cachedGlyphOutline),
	}
}

// normalizeFontFamily 将字体族名规范化为小写无分隔符查找键
// 入参: family 原始字体族名
// 返回: string 规范化后的字体查找键
func normalizeFontFamily(family string) string {
	cleaned := basefont.StripSubsetPrefix(strings.TrimSpace(family))
	return strings.ToLower(fontFamilyReplacer.Replace(cleaned))
}

// parseFontStyleFlags 从样式名解析粗体与斜体标志
// 入参: style 字体样式名称字符串
// 返回: bool 是否粗体, bool 是否斜体
func parseFontStyleFlags(style string) (bold, italic bool) {
	low := strings.ToLower(strings.TrimSpace(style))
	if strings.Contains(low, "bold") || strings.Contains(low, "black") || strings.Contains(low, "heavy") || strings.Contains(low, "semibold") || strings.Contains(low, "demibold") {
		bold = true
	}
	if strings.Contains(low, "italic") || strings.Contains(low, "oblique") || strings.Contains(low, "slanted") {
		italic = true
	}
	return bold, italic
}

// officeAliasCandidates 返回给定字体族对应的Office等价与中英别名候选列表
// 入参: family 原始字体族名
// 返回: []string 按优先级排列的候选字体族名切片
func officeAliasCandidates(family string) []string {
	norm := normalizeFontFamily(family)
	if norm == "" {
		return nil
	}
	if list, ok := officeFontAliases[norm]; ok {
		return list
	}
	return []string{strings.TrimSpace(family)}
}

// cjkFamilyForLatinFont 返回纯西文Office字体对应的默认东亚字体族名，非纯西文字体返回空串
// 入参: family 西文字体族名
// 返回: string 对应的默认东亚字体族名
func cjkFamilyForLatinFont(family string) string {
	return latinOnlyOfficeCJKFallback[normalizeFontFamily(family)]
}

// isCJKRune 判断Unicode码点是否属于中日韩表意文字或全角标点区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于中日韩文字或全角标点
func isCJKRune(r rune) bool {
	if r >= 0x4E00 && r <= 0x9FFF {
		return true
	}
	if r >= 0x3400 && r <= 0x4DBF {
		return true
	}
	if r >= 0x3000 && r <= 0x30FF {
		return true
	}
	if r >= 0xFF00 && r <= 0xFFEF {
		return true
	}
	if r >= 0xAC00 && r <= 0xD7AF {
		return true
	}
	if r >= 0x20000 && r <= 0x2FA1F {
		return true
	}
	return unicode.Is(unicode.Han, r) || unicode.Is(unicode.Hiragana, r) || unicode.Is(unicode.Katakana, r) || unicode.Is(unicode.Hangul, r)
}

// isCJKTextRune 判断码点是否为中日韩正文表意文字或假名/谚文（不含标点符号）
// 入参: r 待判断Unicode码点
// 返回: bool 是否为中日韩正文字符
func isCJKTextRune(r rune) bool {
	return unicode.Is(unicode.Han, r) || unicode.Is(unicode.Hiragana, r) || unicode.Is(unicode.Katakana, r) || unicode.Is(unicode.Hangul, r)
}

// isEmojiRune 判断码点是否属于Unicode Emoji或扩展象形符号区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于Emoji或扩展象形符号
func isEmojiRune(r rune) bool {
	if (r >= 0x1F000 && r <= 0x1FAFF) || (r >= 0x2600 && r <= 0x27BF) || (r >= 0x2300 && r <= 0x23FF) || (r >= 0x2B00 && r <= 0x2BFF) {
		return true
	}
	if r >= 0x1F1E6 && r <= 0x1F1FF {
		return true
	}
	switch r {
	case 0x00A9, 0x00AE, 0x203C, 0x2049, 0x2122, 0x2139, 0x2194, 0x2195, 0x2196, 0x2197, 0x2198, 0x2199, 0x21A9, 0x21AA, 0x25AA, 0x25AB, 0x25B6, 0x25C0, 0x25FB, 0x25FC, 0x25FD, 0x25FE, 0x3030, 0x303D, 0x3297, 0x3299:
		return true
	}
	return false
}

// isRegionalIndicator 判断码点是否为Unicode国旗区域指示符(U+1F1E6..U+1F1FF)
// 入参: r 待判断Unicode码点
// 返回: bool 是否为区域指示符
func isRegionalIndicator(r rune) bool {
	return r >= 0x1F1E6 && r <= 0x1F1FF
}

// isEmojiModifier 判断码点是否为Fitzpatrick肤色修饰符(U+1F3FB..U+1F3FF)
// 入参: r 待判断Unicode码点
// 返回: bool 是否为肤色修饰符
func isEmojiModifier(r rune) bool {
	return r >= 0x1F3FB && r <= 0x1F3FF
}

// isGraphemeExtend 判断码点在UAX #29中是否属于Extend延展类（含组合附标、肤色修饰符、变体选择符与键帽组合符）
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于字形簇Extend延展类
func isGraphemeExtend(r rune) bool {
	if r == 0xFE0E || r == 0xFE0F || r == 0x20E3 || r == 0x200C || isEmojiModifier(r) {
		return true
	}
	if (r >= 0xE0020 && r <= 0xE007F) || (r >= 0xE0100 && r <= 0xE01EF) || (r >= 0xFE00 && r <= 0xFE0F) {
		return true
	}
	return unicode.Is(unicode.Mn, r) || unicode.Is(unicode.Me, r)
}

// isGraphemeSpacingMark 判断码点在UAX #29中是否属于SpacingMark类
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于SpacingMark类
func isGraphemeSpacingMark(r rune) bool {
	return unicode.Is(unicode.Mc, r)
}

// isHangulL 判断码点是否为韩文初声字母(L)
// 入参: r 待判断Unicode码点
// 返回: bool 是否为韩文初声字母
func isHangulL(r rune) bool {
	return (r >= 0x1100 && r <= 0x115F) || (r >= 0xA960 && r <= 0xA97C)
}

// isHangulV 判断码点是否为韩文中声元音(V)
// 入参: r 待判断Unicode码点
// 返回: bool 是否为韩文中声元音
func isHangulV(r rune) bool {
	return (r >= 0x1160 && r <= 0x11A7) || (r >= 0xD7B0 && r <= 0xD7C6)
}

// isHangulT 判断码点是否为韩文终声辅音(T)
// 入参: r 待判断Unicode码点
// 返回: bool 是否为韩文终声辅音
func isHangulT(r rune) bool {
	return (r >= 0x11A8 && r <= 0x11FF) || (r >= 0xD7CB && r <= 0xD7FB)
}

// isHangulLV 判断码点是否为无终声预组合韩语音节(LV)
// 入参: r 待判断Unicode码点
// 返回: bool 是否为预组合LV韩语音节
func isHangulLV(r rune) bool {
	return r >= 0xAC00 && r <= 0xD7A3 && (r-0xAC00)%28 == 0
}

// isHangulLVT 判断码点是否为带终声预组合韩语音节(LVT)
// 入参: r 待判断Unicode码点
// 返回: bool 是否为预组合LVT韩语音节
func isHangulLVT(r rune) bool {
	return r >= 0xAC00 && r <= 0xD7A3 && (r-0xAC00)%28 != 0
}

// nextGraphemeCluster 按UAX #29扩展字形簇规则从字符串头部切出单个不可拆分字形簇及剩余子串
// 入参: s 输入UTF-8字符串
// 返回: string 头部单个扩展字形簇, string 剩余未切分子串
func nextGraphemeCluster(s string) (cluster string, rest string) {
	if s == "" {
		return "", ""
	}
	r0, sz0 := utf8.DecodeRuneInString(s)
	pos := sz0
	if r0 == '\r' {
		if pos < len(s) && s[pos] == '\n' {
			pos++
		}
		return s[:pos], s[pos:]
	}
	if r0 == '\n' {
		return s[:pos], s[pos:]
	}
	prev := r0
	riCount := 0
	if isRegionalIndicator(r0) {
		riCount = 1
	}
	inExtPict := isEmojiRune(r0)
	afterZWJ := false
	for pos < len(s) {
		r, sz := utf8.DecodeRuneInString(s[pos:])
		if r == '\r' || r == '\n' {
			break
		}
		if afterZWJ {
			if isEmojiRune(r) || isRegionalIndicator(r) {
				pos += sz
				prev = r
				inExtPict = true
				afterZWJ = false
				continue
			}
			break
		}
		if r == 0x200D {
			pos += sz
			prev = r
			afterZWJ = inExtPict
			continue
		}
		if isGraphemeExtend(r) || isGraphemeSpacingMark(r) {
			pos += sz
			prev = r
			continue
		}
		if isRegionalIndicator(r) && riCount == 1 {
			pos += sz
			prev = r
			riCount = 2
			continue
		}
		if isHangulL(prev) && (isHangulL(r) || isHangulV(r) || isHangulLV(r) || isHangulLVT(r)) {
			pos += sz
			prev = r
			continue
		}
		if (isHangulLV(prev) || isHangulV(prev)) && (isHangulV(r) || isHangulT(r)) {
			pos += sz
			prev = r
			continue
		}
		if (isHangulLVT(prev) || isHangulT(prev)) && isHangulT(r) {
			pos += sz
			prev = r
			continue
		}
		break
	}
	return s[:pos], s[pos:]
}

// splitGraphemeClusters 按UAX #29扩展字形簇规则将字符串切分为不可拆分字形簇切片
// 入参: s 输入UTF-8字符串
// 返回: []string 扩展字形簇切片
func splitGraphemeClusters(s string) []string {
	if s == "" {
		return nil
	}
	out := make([]string, 0, utf8.RuneCountInString(s))
	for s != "" {
		var cluster string
		cluster, s = nextGraphemeCluster(s)
		out = append(out, cluster)
	}
	return out
}

// isArabicRune 判断码点是否属于阿拉伯语书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于阿拉伯语区间
func isArabicRune(r rune) bool {
	return (r >= 0x0600 && r <= 0x06FF) || (r >= 0x0750 && r <= 0x077F) || (r >= 0x08A0 && r <= 0x08FF) || (r >= 0xFB50 && r <= 0xFDFF) || (r >= 0xFE70 && r <= 0xFEFF)
}

// isHebrewRune 判断码点是否属于希伯来语书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于希伯来语区间
func isHebrewRune(r rune) bool {
	return (r >= 0x0590 && r <= 0x05FF) || (r >= 0xFB1D && r <= 0xFB4F)
}

// isThaiRune 判断码点是否属于泰语书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于泰语区间
func isThaiRune(r rune) bool {
	return r >= 0x0E00 && r <= 0x0E7F
}

// isDevanagariRune 判断码点是否属于天城文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于天城文区间
func isDevanagariRune(r rune) bool {
	return (r >= 0x0900 && r <= 0x097F) || (r >= 0xA8E0 && r <= 0xA8FF)
}

// containsRTLRune 判断字符串中是否包含任意希伯来、阿拉伯或显式双向控制字符
// 入参: s 待检测字符串
// 返回: bool 是否包含RTL或双向控制字符
func containsRTLRune(s string) bool {
	for _, r := range s {
		switch classifyBiDiRune(r) {
		case bidiR, bidiAL, bidiRLE, bidiRLO, bidiRLI, bidiLRE, bidiLRO, bidiLRI, bidiFSI, bidiPDF, bidiPDI:
			return true
		}
	}
	return false
}

// classifyBiDiRune 按UAX #9将单个Unicode码点分类为双向方向类型
// 入参: r 待分类Unicode码点
// 返回: bidiType 对应的双向字符方向类型
func classifyBiDiRune(r rune) bidiType {
	switch r {
	case '\n', '\r', 0x0085, 0x2029:
		return bidiB
	case '\t':
		return bidiS
	case ' ', '\f', 0x1680, 0x2028, 0x205F, 0x3000:
		return bidiWS
	case 0x200E:
		return bidiL
	case 0x200F:
		return bidiR
	case 0x061C:
		return bidiAL
	case 0x202A:
		return bidiLRE
	case 0x202B:
		return bidiRLE
	case 0x202C:
		return bidiPDF
	case 0x202D:
		return bidiLRO
	case 0x202E:
		return bidiRLO
	case 0x2066:
		return bidiLRI
	case 0x2067:
		return bidiRLI
	case 0x2068:
		return bidiFSI
	case 0x2069:
		return bidiPDI
	case '+', '-':
		return bidiES
	case '#', '$', '%', 0x00A2, 0x00A3, 0x00A4, 0x00A5, 0x00B0, 0x00B1, 0x20AC, 0x2030:
		return bidiET
	case ',', '.', ':', '/', 0x00A0, 0x060C, 0x202F, 0xFF0C, 0xFF0E, 0xFF1A:
		return bidiCS
	case 0x200B, 0x200C, 0x200D, 0x2060, 0xFEFF:
		return bidiBN
	}
	if r >= 0x2000 && r <= 0x200A {
		return bidiWS
	}
	if r >= '0' && r <= '9' {
		return bidiEN
	}
	if (r >= 0x0660 && r <= 0x0669) || (r >= 0x06F0 && r <= 0x06F9) {
		return bidiAN
	}
	if unicode.Is(unicode.Mn, r) || unicode.Is(unicode.Me, r) {
		return bidiNSM
	}
	if isHebrewRune(r) || (r >= 0x07C0 && r <= 0x085F) {
		return bidiR
	}
	if isArabicRune(r) || (r >= 0x0700 && r <= 0x074F) {
		return bidiAL
	}
	if unicode.IsLetter(r) || isCJKRune(r) {
		if unicode.IsPunct(r) || unicode.IsSymbol(r) {
			return bidiON
		}
		return bidiL
	}
	if unicode.IsDigit(r) {
		return bidiEN
	}
	return bidiON
}

// isArabicTransparent 判断码点在阿拉伯语连写语境中是否为透明附标（不含ZWNJ与ZWJ）
// 入参: r 待判断Unicode码点
// 返回: bool 是否为连写透明附标
func isArabicTransparent(r rune) bool {
	return unicode.Is(unicode.Mn, r) || unicode.Is(unicode.Me, r) || r == 0x00AD || r == 0x034F
}

// arabicJoinFormForIndex 按逻辑顺序语境返回指定位置阿拉伯/波斯/乌尔都字母对应的GSUB呈现形式标签
// 入参: runes 逻辑顺序码点切片, idx 目标字母索引
// 返回: string 呈现形式标签（isol/fina/init/medi），非目标字母返回空串
func arabicJoinFormForIndex(runes []rune, idx int) string {
	if idx < 0 || idx >= len(runes) {
		return ""
	}
	spec, ok := arabicFormMap[runes[idx]]
	if !ok {
		return ""
	}
	prevJoinLeft := false
	for j := idx - 1; j >= 0; j-- {
		if isArabicTransparent(runes[j]) {
			continue
		}
		if runes[j] == 0x200D {
			prevJoinLeft = true
		} else if runes[j] != 0x200C {
			if ps, pok := arabicFormMap[runes[j]]; pok && ps.joinLeft {
				prevJoinLeft = true
			}
		}
		break
	}
	nextJoinRight := false
	for j := idx + 1; j < len(runes); j++ {
		if isArabicTransparent(runes[j]) {
			continue
		}
		if runes[j] == 0x200D {
			nextJoinRight = true
		} else if runes[j] != 0x200C {
			if ns, nok := arabicFormMap[runes[j]]; nok && ns.joinRight {
				nextJoinRight = true
			}
		}
		break
	}
	canPrev := prevJoinLeft && spec.joinRight
	canNext := nextJoinRight && spec.joinLeft
	switch {
	case canPrev && canNext && (spec.med != 0 || spec.joinLeft):
		return "medi"
	case canPrev && (spec.fin != 0 || spec.joinRight):
		return "fina"
	case canNext && (spec.ini != 0 || spec.joinLeft):
		return "init"
	default:
		return "isol"
	}
}

// detectOpenTypeScript 根据字符序列中的主导书写系统返回4字节OpenType脚本标签
// 入参: runes 待检测码点切片
// 返回: string 4字节OpenType脚本标签
func detectOpenTypeScript(runes []rune) string {
	for _, r := range runes {
		if isArabicRune(r) {
			return "arab"
		}
		if isHebrewRune(r) {
			return "hebr"
		}
		if isCJKRune(r) {
			return "hani"
		}
		if unicode.IsLetter(r) {
			return "latn"
		}
	}
	return "DFLT"
}

// shapeArabicPresentationForms 将逻辑顺序阿拉伯/波斯/乌尔都字母按连写语境与ZWNJ/ZWJ规则转换为呈现形式并执行Lam+Alef强制连字
// 入参: s 逻辑顺序文本字符串
// 返回: string 转换为呈现形式后的文本字符串
func shapeArabicPresentationForms(s string) string {
	hasArabic := false
	for _, r := range s {
		if _, ok := arabicFormMap[r]; ok {
			hasArabic = true
			break
		}
	}
	if !hasArabic {
		return s
	}
	runes := []rune(s)
	n := len(runes)
	var out strings.Builder
	out.Grow(len(s) * 2)
	prevJoinLeft := false
	for i := 0; i < n; i++ {
		r := runes[i]
		if isArabicTransparent(r) {
			out.WriteRune(r)
			continue
		}
		if r == 0x200C {
			out.WriteRune(r)
			prevJoinLeft = false
			continue
		}
		if r == 0x200D {
			out.WriteRune(r)
			prevJoinLeft = true
			continue
		}
		if r == 0x0644 {
			nextIdx := i + 1
			for nextIdx < n && isArabicTransparent(runes[nextIdx]) {
				nextIdx++
			}
			if nextIdx < n {
				if la, ok := arabicLamAlefMap[runes[nextIdx]]; ok {
					if prevJoinLeft {
						out.WriteRune(la[1])
					} else {
						out.WriteRune(la[0])
					}
					for k := i + 1; k < nextIdx; k++ {
						out.WriteRune(runes[k])
					}
					i = nextIdx
					prevJoinLeft = false
					continue
				}
			}
		}
		spec, ok := arabicFormMap[r]
		if !ok {
			out.WriteRune(r)
			prevJoinLeft = false
			continue
		}
		nextJoinRight := false
		for j := i + 1; j < n; j++ {
			if isArabicTransparent(runes[j]) {
				continue
			}
			if runes[j] == 0x200D {
				nextJoinRight = true
			} else if runes[j] != 0x200C {
				if ns, nok := arabicFormMap[runes[j]]; nok && ns.joinRight {
					nextJoinRight = true
				}
			}
			break
		}
		canPrev := prevJoinLeft && spec.joinRight
		canNext := nextJoinRight && spec.joinLeft
		var shaped rune
		switch {
		case canPrev && canNext && spec.med != 0:
			shaped = spec.med
		case canPrev && spec.fin != 0:
			shaped = spec.fin
		case canNext && spec.ini != 0:
			shaped = spec.ini
		default:
			shaped = spec.iso
		}
		if shaped == 0 {
			shaped = r
		}
		out.WriteRune(shaped)
		prevJoinLeft = spec.joinLeft
	}
	return out.String()
}

// mirrorBiDiBrackets 对字符串中的Unicode Bidi_Mirrored成对括号与符号执行镜像翻转
// 入参: s 待镜像处理的文本字符串
// 返回: string 镜像翻转后的文本字符串
func mirrorBiDiBrackets(s string) string {
	changed := false
	for _, r := range s {
		if _, ok := bidiMirrorMap[r]; ok {
			changed = true
			break
		}
	}
	if !changed {
		return s
	}
	var sb strings.Builder
	sb.Grow(len(s))
	for _, r := range s {
		if m, ok := bidiMirrorMap[r]; ok {
			sb.WriteRune(m)
		} else {
			sb.WriteRune(r)
		}
	}
	return sb.String()
}

// isBiDiExplicitControl 判断方向类型是否为UAX #9显式格式控制字符
// 入参: t 双向字符方向类型
// 返回: bool 是否为显式双向控制字符
func isBiDiExplicitControl(t bidiType) bool {
	switch t {
	case bidiLRE, bidiLRO, bidiRLE, bidiRLO, bidiPDF, bidiLRI, bidiRLI, bidiFSI, bidiPDI, bidiBN:
		return true
	}
	return false
}

// isBiDiX9Removed 判断方向类型在UAX #9 X9阶段是否从逻辑流中移除
// 入参: t 双向字符方向类型
// 返回: bool 是否在X9阶段移除
func isBiDiX9Removed(t bidiType) bool {
	switch t {
	case bidiLRE, bidiLRO, bidiRLE, bidiRLO, bidiPDF, bidiBN:
		return true
	}
	return false
}

// isBiDiIsolateInitiator 判断方向类型是否为UAX #9隔离发起符(LRI/RLI/FSI)
// 入参: t 双向字符方向类型
// 返回: bool 是否为隔离发起符
func isBiDiIsolateInitiator(t bidiType) bool {
	return t == bidiLRI || t == bidiRLI || t == bidiFSI
}

// resolveFSIAsRTL 按UAX #9 P2/P3/X5c在FSI与其配对PDI之间扫描顶层首个强方向字符
// 入参: items 双向字形簇元素切片, fsiIdx FSI控制符所在索引
// 返回: bool 首个顶层强方向字符是否为RTL
func resolveFSIAsRTL(items []bidiClusterItem, fsiIdx int) bool {
	depth := 0
	for i := fsiIdx + 1; i < len(items); i++ {
		bt := items[i].origT
		if isBiDiIsolateInitiator(bt) {
			depth++
			continue
		}
		if bt == bidiPDI {
			if depth == 0 {
				return false
			}
			depth--
			continue
		}
		if depth > 0 {
			continue
		}
		switch bt {
		case bidiL:
			return false
		case bidiR, bidiAL:
			return true
		}
	}
	return false
}

// bidiStrongForNeutral 将UAX #9解析后类型归约为中性/括号判断使用的强方向(L/R/ON)
// 入参: t 解析后的双向字符方向类型
// 返回: bidiType 归约后的强方向或中性类型
func bidiStrongForNeutral(t bidiType) bidiType {
	switch t {
	case bidiL:
		return bidiL
	case bidiR, bidiEN, bidiAN:
		return bidiR
	default:
		return bidiON
	}
}

// resolveBidiIRS 对UAX #9 X10单个隔离运行序列(IRS)依次执行W1-W7、N0配对括号与N1-N2解析
// 入参: items 双向字形簇元素切片, seq 当前IRS对应的元素下标切片, level 当前嵌入层级, sos 序列起始强方向, eos 序列结束强方向
func resolveBidiIRS(items []bidiClusterItem, seq []int, level int, sos, eos bidiType) {
	m := len(seq)
	if m == 0 {
		return
	}
	embedDir := bidiL
	oppDir := bidiR
	if level%2 == 1 {
		embedDir = bidiR
		oppDir = bidiL
	}
	prevType := sos
	for pos := 0; pos < m; pos++ {
		idx := seq[pos]
		t := items[idx].curT
		if t == bidiNSM {
			if isBiDiIsolateInitiator(prevType) || prevType == bidiPDI {
				items[idx].curT = bidiON
			} else {
				items[idx].curT = prevType
			}
		} else {
			prevType = t
		}
	}
	lastStrong := sos
	for pos := 0; pos < m; pos++ {
		idx := seq[pos]
		switch items[idx].curT {
		case bidiL, bidiR, bidiAL:
			lastStrong = items[idx].curT
		case bidiEN:
			if lastStrong == bidiAL {
				items[idx].curT = bidiAN
			}
		}
	}
	for pos := 0; pos < m; pos++ {
		idx := seq[pos]
		if items[idx].curT == bidiAL {
			items[idx].curT = bidiR
		}
	}
	for pos := 1; pos+1 < m; pos++ {
		cur := items[seq[pos]].curT
		prev := items[seq[pos-1]].curT
		next := items[seq[pos+1]].curT
		if cur == bidiES && prev == bidiEN && next == bidiEN {
			items[seq[pos]].curT = bidiEN
		} else if cur == bidiCS {
			if prev == bidiEN && next == bidiEN {
				items[seq[pos]].curT = bidiEN
			} else if prev == bidiAN && next == bidiAN {
				items[seq[pos]].curT = bidiAN
			}
		}
	}
	for pos := 0; pos < m; pos++ {
		if items[seq[pos]].curT != bidiET {
			continue
		}
		j := pos
		for j < m && items[seq[j]].curT == bidiET {
			j++
		}
		if (pos > 0 && items[seq[pos-1]].curT == bidiEN) || (j < m && items[seq[j]].curT == bidiEN) {
			for k := pos; k < j; k++ {
				items[seq[k]].curT = bidiEN
			}
		}
		pos = j - 1
	}
	for pos := 0; pos < m; pos++ {
		t := items[seq[pos]].curT
		if t == bidiES || t == bidiET || t == bidiCS {
			items[seq[pos]].curT = bidiON
		}
	}
	lastStrong = sos
	for pos := 0; pos < m; pos++ {
		idx := seq[pos]
		switch items[idx].curT {
		case bidiL, bidiR:
			lastStrong = items[idx].curT
		case bidiEN:
			if lastStrong == bidiL {
				items[idx].curT = bidiL
			}
		}
	}
	var brkStack []bidiBracketEntry
	var pairs []bidiBracketPair
	for pos := 0; pos < m; pos++ {
		it := items[seq[pos]]
		if it.curT != bidiON {
			continue
		}
		r := it.firstRune
		if closeR, isOpen := bidiBracketOpenToClose[r]; isOpen {
			if len(brkStack) >= 63 {
				break
			}
			brkStack = append(brkStack, bidiBracketEntry{pos: pos, close: closeR})
			continue
		}
		if bidiBracketCloseSet[r] {
			for s := len(brkStack) - 1; s >= 0; s-- {
				if brkStack[s].close == r {
					pairs = append(pairs, bidiBracketPair{openPos: brkStack[s].pos, closePos: pos})
					brkStack = brkStack[:s]
					break
				}
			}
		}
	}
	if len(pairs) > 1 {
		for a := 1; a < len(pairs); a++ {
			key := pairs[a]
			b := a - 1
			for b >= 0 && pairs[b].openPos > key.openPos {
				pairs[b+1] = pairs[b]
				b--
			}
			pairs[b+1] = key
		}
	}
	setBracketAndNSM := func(pos int, dir bidiType) {
		items[seq[pos]].curT = dir
		for k := pos + 1; k < m && items[seq[k]].origT == bidiNSM; k++ {
			items[seq[k]].curT = dir
		}
	}
	for _, pr := range pairs {
		foundEmbed := false
		foundOpp := false
		for k := pr.openPos + 1; k < pr.closePos; k++ {
			st := bidiStrongForNeutral(items[seq[k]].curT)
			if st == embedDir {
				foundEmbed = true
				break
			}
			if st == oppDir {
				foundOpp = true
			}
		}
		if foundEmbed {
			setBracketAndNSM(pr.openPos, embedDir)
			setBracketAndNSM(pr.closePos, embedDir)
			continue
		}
		if foundOpp {
			ctxDir := sos
			for k := pr.openPos - 1; k >= 0; k-- {
				if st := bidiStrongForNeutral(items[seq[k]].curT); st != bidiON {
					ctxDir = st
					break
				}
			}
			chosen := embedDir
			if ctxDir == oppDir {
				chosen = oppDir
			}
			setBracketAndNSM(pr.openPos, chosen)
			setBracketAndNSM(pr.closePos, chosen)
		}
	}
	for pos := 0; pos < m; pos++ {
		if bidiStrongForNeutral(items[seq[pos]].curT) != bidiON {
			continue
		}
		j := pos
		for j < m && bidiStrongForNeutral(items[seq[j]].curT) == bidiON {
			j++
		}
		left := sos
		if pos > 0 {
			if st := bidiStrongForNeutral(items[seq[pos-1]].curT); st != bidiON {
				left = st
			}
		}
		right := eos
		if j < m {
			if st := bidiStrongForNeutral(items[seq[j]].curT); st != bidiON {
				right = st
			}
		}
		for k := pos; k < j; k++ {
			if left == right {
				items[seq[k]].curT = left
			} else {
				items[seq[k]].curT = embedDir
			}
		}
		pos = j - 1
	}
}

// resolveBidiItems 对逻辑顺序元素切片执行完整UAX #9(X1-X10,W1-W7,N0-N2,I1-I2,L1)层级解析
// 入参: items 逻辑顺序双向字形簇切片, baseLevel 段落基础嵌入层级(0为LTR、1为RTL)
func resolveBidiItems(items []bidiClusterItem, baseLevel int) {
	n := len(items)
	if n == 0 {
		return
	}
	stack := make([]bidiStackFrame, 1, 16)
	stack[0] = bidiStackFrame{level: baseLevel, override: bidiON, initIdx: -1}
	overflowIsolate := 0
	overflowEmbed := 0
	validIsolate := 0
	for i := 0; i < n; i++ {
		items[i].pairedPDI = -1
		items[i].pairedInit = -1
		bt := items[i].origT
		top := stack[len(stack)-1]
		switch bt {
		case bidiLRE, bidiRLE, bidiLRO, bidiRLO:
			items[i].level = top.level
			nextLvl := top.level + 1
			if bt == bidiLRE || bt == bidiLRO {
				if nextLvl%2 == 1 {
					nextLvl++
				}
			} else if nextLvl%2 == 0 {
				nextLvl++
			}
			if nextLvl <= 125 && overflowIsolate == 0 && overflowEmbed == 0 {
				ov := bidiON
				if bt == bidiLRO {
					ov = bidiL
				} else if bt == bidiRLO {
					ov = bidiR
				}
				stack = append(stack, bidiStackFrame{level: nextLvl, override: ov, initIdx: -1})
			} else if overflowIsolate == 0 {
				overflowEmbed++
			}
		case bidiLRI, bidiRLI, bidiFSI:
			items[i].level = top.level
			if top.override != bidiON {
				items[i].curT = top.override
			}
			isRTL := bt == bidiRLI || (bt == bidiFSI && resolveFSIAsRTL(items, i))
			nextLvl := top.level + 1
			if isRTL {
				if nextLvl%2 == 0 {
					nextLvl++
				}
			} else if nextLvl%2 == 1 {
				nextLvl++
			}
			if nextLvl <= 125 && overflowIsolate == 0 && overflowEmbed == 0 {
				validIsolate++
				items[i].isIsolateInit = true
				stack = append(stack, bidiStackFrame{level: nextLvl, override: bidiON, isolate: true, initIdx: i})
			} else {
				overflowIsolate++
			}
		case bidiPDF:
			items[i].level = top.level
			if overflowIsolate == 0 {
				if overflowEmbed > 0 {
					overflowEmbed--
				} else if len(stack) >= 2 && !top.isolate {
					stack = stack[:len(stack)-1]
				}
			}
		case bidiPDI:
			if overflowIsolate > 0 {
				overflowIsolate--
			} else if validIsolate > 0 {
				overflowEmbed = 0
				for len(stack) > 1 && !stack[len(stack)-1].isolate {
					stack = stack[:len(stack)-1]
				}
				initIdx := stack[len(stack)-1].initIdx
				stack = stack[:len(stack)-1]
				validIsolate--
				if initIdx >= 0 {
					items[initIdx].pairedPDI = i
					items[i].pairedInit = initIdx
				}
			}
			curTop := stack[len(stack)-1]
			items[i].level = curTop.level
			if curTop.override != bidiON {
				items[i].curT = curTop.override
			}
		case bidiB:
			items[i].level = baseLevel
			stack = stack[:1]
			overflowIsolate = 0
			overflowEmbed = 0
			validIsolate = 0
		default:
			items[i].level = top.level
			if top.override != bidiON && bt != bidiBN {
				items[i].curT = top.override
			}
		}
	}
	var levelRuns []bidiLevelRun
	runOfIdx := make([]int, n)
	for i := range runOfIdx {
		runOfIdx[i] = -1
	}
	for i := 0; i < n; i++ {
		if isBiDiX9Removed(items[i].origT) {
			continue
		}
		if len(levelRuns) == 0 || levelRuns[len(levelRuns)-1].level != items[i].level || items[i].origT == bidiB {
			levelRuns = append(levelRuns, bidiLevelRun{level: items[i].level, indices: []int{i}})
		} else {
			last := len(levelRuns) - 1
			levelRuns[last].indices = append(levelRuns[last].indices, i)
		}
		runOfIdx[i] = len(levelRuns) - 1
	}
	prevNonRemovedLevel := func(pos int) int {
		for k := pos - 1; k >= 0; k-- {
			if !isBiDiX9Removed(items[k].origT) {
				if items[k].origT == bidiB {
					return baseLevel
				}
				return items[k].level
			}
		}
		return baseLevel
	}
	nextNonRemovedLevel := func(pos int) int {
		for k := pos + 1; k < n; k++ {
			if !isBiDiX9Removed(items[k].origT) {
				if items[k].origT == bidiB {
					return baseLevel
				}
				return items[k].level
			}
		}
		return baseLevel
	}
	for rIdx, lr := range levelRuns {
		firstItem := lr.indices[0]
		if items[firstItem].origT == bidiPDI && items[firstItem].pairedInit >= 0 {
			initRun := runOfIdx[items[firstItem].pairedInit]
			if initRun >= 0 && initRun != rIdx {
				initSlice := levelRuns[initRun].indices
				if initSlice[len(initSlice)-1] == items[firstItem].pairedInit {
					continue
				}
			}
		}
		seq := make([]int, 0, len(lr.indices))
		curRun := rIdx
		for {
			curSlice := levelRuns[curRun].indices
			seq = append(seq, curSlice...)
			lastItem := curSlice[len(curSlice)-1]
			pdiIdx := items[lastItem].pairedPDI
			if items[lastItem].isIsolateInit && pdiIdx >= 0 {
				nextRun := runOfIdx[pdiIdx]
				if nextRun >= 0 && nextRun != curRun && levelRuns[nextRun].indices[0] == pdiIdx {
					curRun = nextRun
					continue
				}
			}
			break
		}
		sosLvl := max(lr.level, prevNonRemovedLevel(seq[0]))
		lastSeqIdx := seq[len(seq)-1]
		eosLvl := lr.level
		if items[lastSeqIdx].isIsolateInit && items[lastSeqIdx].pairedPDI < 0 {
			eosLvl = max(lr.level, baseLevel)
		} else {
			eosLvl = max(lr.level, nextNonRemovedLevel(lastSeqIdx))
		}
		sos := bidiL
		if sosLvl%2 == 1 {
			sos = bidiR
		}
		eos := bidiL
		if eosLvl%2 == 1 {
			eos = bidiR
		}
		resolveBidiIRS(items, seq, lr.level, sos, eos)
	}
	for i := 0; i < n; i++ {
		if isBiDiX9Removed(items[i].origT) {
			continue
		}
		if items[i].level%2 == 0 {
			switch items[i].curT {
			case bidiR:
				items[i].level++
			case bidiAN, bidiEN:
				items[i].level += 2
			}
		} else {
			switch items[i].curT {
			case bidiL, bidiEN, bidiAN:
				items[i].level++
			}
		}
	}
	resetTrailing := func(end int) {
		for k := end; k >= 0; k-- {
			ot := items[k].origT
			if ot == bidiWS || ot == bidiFSI || ot == bidiLRI || ot == bidiRLI || ot == bidiPDI || isBiDiX9Removed(ot) {
				items[k].level = baseLevel
			} else {
				break
			}
		}
	}
	for i := 0; i < n; i++ {
		if items[i].origT == bidiB || items[i].origT == bidiS {
			items[i].level = baseLevel
			resetTrailing(i - 1)
		}
	}
	resetTrailing(n - 1)
	for i := 0; i < n; i++ {
		if !isBiDiX9Removed(items[i].origT) {
			continue
		}
		prevLvl := -1
		for k := i - 1; k >= 0; k-- {
			if !isBiDiX9Removed(items[k].origT) {
				prevLvl = items[k].level
				break
			}
		}
		nextLvl := -1
		for k := i + 1; k < n; k++ {
			if !isBiDiX9Removed(items[k].origT) {
				nextLvl = items[k].level
				break
			}
		}
		if prevLvl >= 0 && nextLvl >= 0 {
			items[i].level = min(prevLvl, nextLvl)
		} else if prevLvl >= 0 {
			items[i].level = prevLvl
		} else if nextLvl >= 0 {
			items[i].level = nextLvl
		} else {
			items[i].level = baseLevel
		}
	}
}

// reorderBidiItemsL2 按UAX #9 L2规则将已定级切片按视觉从左到右顺序原地重排
// 入参: items 已定级的双向字形簇切片
func reorderBidiItemsL2(items []bidiClusterItem) {
	n := len(items)
	if n <= 1 {
		return
	}
	maxLevel := 0
	minOdd := 127
	for i := 0; i < n; i++ {
		if items[i].level > maxLevel {
			maxLevel = items[i].level
		}
		if items[i].level%2 == 1 && items[i].level < minOdd {
			minOdd = items[i].level
		}
	}
	if minOdd > maxLevel {
		return
	}
	for lvl := maxLevel; lvl >= minOdd; lvl-- {
		i := 0
		for i < n {
			if items[i].level < lvl {
				i++
				continue
			}
			j := i + 1
			for j < n && items[j].level >= lvl {
				j++
			}
			for l, r := i, j-1; l < r; l, r = l+1, r-1 {
				items[l], items[r] = items[r], items[l]
			}
			i = j
		}
	}
}

// shapeBiDiText 按UAX #9双向算法对文本执行阿拉伯语连写、括号镜像与视觉顺序重排并返回分向运行列表
// 入参: text 逻辑顺序文本, paragraphRTL 段落基础方向是否为RTL
// 返回: []bidiRun 视觉顺序分向文本运行切片
func shapeBiDiText(text string, paragraphRTL bool) []bidiRun {
	if text == "" {
		return nil
	}
	if !paragraphRTL && !containsRTLRune(text) {
		return []bidiRun{{Text: text, RTL: false, Level: 0}}
	}
	shapedText := shapeArabicPresentationForms(text)
	clusters := splitGraphemeClusters(shapedText)
	n := len(clusters)
	if n == 0 {
		return nil
	}
	baseLevel := 0
	if paragraphRTL {
		baseLevel = 1
	}
	items := make([]bidiClusterItem, n)
	for i, cl := range clusters {
		r0, _ := utf8.DecodeRuneInString(cl)
		bt := classifyBiDiRune(r0)
		items[i] = bidiClusterItem{text: cl, firstRune: r0, origT: bt, curT: bt, level: baseLevel}
	}
	resolveBidiItems(items, baseLevel)
	for i := 0; i < n; i++ {
		if items[i].level%2 == 1 {
			items[i].text = mirrorBiDiBrackets(items[i].text)
		}
	}
	reorderBidiItemsL2(items)
	var runs []bidiRun
	var sb strings.Builder
	curLevel := -1
	for _, it := range items {
		if isBiDiExplicitControl(it.origT) {
			continue
		}
		if curLevel == -1 {
			curLevel = it.level
			sb.WriteString(it.text)
			continue
		}
		if it.level != curLevel {
			runs = append(runs, bidiRun{Text: sb.String(), RTL: curLevel%2 == 1, Level: curLevel})
			sb.Reset()
			curLevel = it.level
		}
		sb.WriteString(it.text)
	}
	if sb.Len() > 0 {
		runs = append(runs, bidiRun{Text: sb.String(), RTL: curLevel%2 == 1, Level: curLevel})
	}
	return runs
}

// reorderBidiRuns 按UAX #9段落级双向算法重排多个逻辑Run并回溯精确视觉切片区间
// 入参: texts 逻辑顺序文本片段切片, runRTL 各文本片段显式RTL标志切片, paraRTL 段落基础方向是否为RTL
// 返回: []bidiVisualSpan 视觉顺序回溯切片列表
func reorderBidiRuns(texts []string, runRTL []bool, paraRTL bool) []bidiVisualSpan {
	if len(texts) == 0 {
		return nil
	}
	effRunRTL := func(idx int) bool {
		if idx < len(runRTL) {
			return runRTL[idx]
		}
		return paraRTL
	}
	needsBidi := paraRTL
	if !needsBidi {
		for i, txt := range texts {
			if txt == "" {
				continue
			}
			if effRunRTL(i) || containsRTLRune(txt) {
				needsBidi = true
				break
			}
		}
	}
	if !needsBidi {
		spans := make([]bidiVisualSpan, 0, len(texts))
		for i, txt := range texts {
			if txt == "" {
				continue
			}
			spans = append(spans, bidiVisualSpan{runIdx: i, start: 0, end: len(txt), level: 0, rtl: false})
		}
		return spans
	}
	baseLevel := 0
	if paraRTL {
		baseLevel = 1
	}
	items := make([]bidiClusterItem, 0, len(texts)*8)
	i := 0
	for i < len(texts) {
		if texts[i] == "" {
			i++
			continue
		}
		grpRTL := effRunRTL(i)
		j := i + 1
		for j < len(texts) {
			if texts[j] == "" {
				j++
				continue
			}
			if effRunRTL(j) != grpRTL {
				break
			}
			j++
		}
		wrapEmbed := grpRTL != paraRTL
		if wrapEmbed {
			ctrl := bidiLRE
			ctrlRune := rune(0x202A)
			if grpRTL {
				ctrl = bidiRLE
				ctrlRune = 0x202B
			}
			items = append(items, bidiClusterItem{firstRune: ctrlRune, origT: ctrl, curT: ctrl, level: baseLevel, runIdx: -1, isVirtual: true})
		}
		for k := i; k < j; k++ {
			txt := texts[k]
			off := 0
			for off < len(txt) {
				cl, rest := nextGraphemeCluster(txt[off:])
				endOff := len(txt) - len(rest)
				r0, _ := utf8.DecodeRuneInString(cl)
				bt := classifyBiDiRune(r0)
				items = append(items, bidiClusterItem{
					text:      cl,
					firstRune: r0,
					origT:     bt,
					curT:      bt,
					level:     baseLevel,
					runIdx:    k,
					byteStart: off,
					byteEnd:   endOff,
				})
				off = endOff
			}
		}
		if wrapEmbed {
			items = append(items, bidiClusterItem{firstRune: 0x202C, origT: bidiPDF, curT: bidiPDF, level: baseLevel, runIdx: -1, isVirtual: true})
		}
		i = j
	}
	if len(items) == 0 {
		return nil
	}
	resolveBidiItems(items, baseLevel)
	reorderBidiItemsL2(items)
	spans := make([]bidiVisualSpan, 0, len(texts))
	for _, it := range items {
		if it.isVirtual || it.runIdx < 0 {
			continue
		}
		if isBiDiExplicitControl(it.origT) && it.origT != bidiBN {
			continue
		}
		lvl := uint8(it.level)
		isRTL := it.level%2 == 1
		if len(spans) > 0 {
			last := &spans[len(spans)-1]
			if last.runIdx == it.runIdx && last.level == lvl {
				if !isRTL && last.end == it.byteStart {
					last.end = it.byteEnd
					continue
				}
				if isRTL && it.byteEnd == last.start {
					last.start = it.byteStart
					continue
				}
			}
		}
		spans = append(spans, bidiVisualSpan{
			runIdx: it.runIdx,
			start:  it.byteStart,
			end:    it.byteEnd,
			level:  lvl,
			rtl:    isRTL,
		})
	}
	return spans
}

// isKinsokuLineStartForbidden 判断字符是否属于东亚行首禁则集合（含中文标点与日文小假名/长音符）
// 入参: r 待判断Unicode码点
// 返回: bool 是否禁止出现在行首
func isKinsokuLineStartForbidden(r rune) bool {
	switch r {
	case '。', '，', '、', '；', '：', '？', '！', '）', '】', '》', '」', '』', '〕', '〉', '｝', '］', '”', '’', '．', '％', '‰', '℃', '℉', '…', '‥', '—', '～', '〜', '·', '‧', '〃', '々', '〆', '〇',
		'.', ',', ';', ':', '?', '!', ')', ']', '}', '%',
		'ぁ', 'ぃ', 'ぅ', 'ぇ', 'ぉ', 'っ', 'ゃ', 'ゅ', 'ょ', 'ゎ', 'ゕ', 'ゖ',
		'ァ', 'ィ', 'ゥ', 'ェ', 'ォ', 'ッ', 'ャ', 'ュ', 'ョ', 'ヮ', 'ヵ', 'ヶ',
		'ー', 'ヽ', 'ヾ', 'ゝ', 'ゞ':
		return true
	}
	return false
}

// isKinsokuLineEndForbidden 判断字符是否属于东亚行尾禁则集合（开括号、开引号与前置货币符号）
// 入参: r 待判断Unicode码点
// 返回: bool 是否禁止出现在行尾
func isKinsokuLineEndForbidden(r rune) bool {
	switch r {
	case '（', '【', '《', '「', '『', '〔', '〈', '｛', '［', '“', '‘', '￥', '＄', '￡', '(', '[', '{', '$', '¥', '£', '€', '§', '№':
		return true
	}
	return false
}

// isFullWidthOpenPunct 判断字符是否为全角开括号或开引号
// 入参: r 待判断Unicode码点
// 返回: bool 是否为全角开括号或开引号
func isFullWidthOpenPunct(r rune) bool {
	switch r {
	case '（', '【', '《', '「', '『', '〔', '〈', '｛', '［', '“', '‘':
		return true
	}
	return false
}

// isFullWidthCloseOrStopPunct 判断字符是否为全角闭括号、闭引号或句读标点
// 入参: r 待判断Unicode码点
// 返回: bool 是否为全角闭括号、闭引号或句读标点
func isFullWidthCloseOrStopPunct(r rune) bool {
	switch r {
	case '）', '】', '》', '」', '』', '〕', '〉', '｝', '］', '”', '’', '。', '，', '、', '；', '：', '！', '？':
		return true
	}
	return false
}

// cjkLatinAutoSpace 计算中日韩正文字符与西文字母或数字之间自动插入的四分之一字距(0.25*sizePt)
// 入参: prev 前一字符码点, cur 当前字符码点, sizePt 字号pt, autoDE 是否启用中西文自动间距, autoDN 是否启用中文数字自动间距
// 返回: float64 额外插入的间距宽度pt
func cjkLatinAutoSpace(prev, cur rune, sizePt float64, autoDE, autoDN bool) float64 {
	if sizePt <= 0 || (!autoDE && !autoDN) {
		return 0
	}
	pCJK := isCJKTextRune(prev)
	cCJK := isCJKTextRune(cur)
	if pCJK == cCJK {
		return 0
	}
	other := cur
	if cCJK {
		other = prev
	}
	if autoDN && ((other >= '0' && other <= '9') || (unicode.IsDigit(other) && !isCJKRune(other))) {
		return 0.25 * sizePt
	}
	if autoDE && unicode.IsLetter(other) && !isCJKRune(other) {
		return 0.25 * sizePt
	}
	return 0
}

// cjkPunctCompression 返回连续全角标点应挤压的半字宽压缩量(0.5*sizePt，无需挤压时返回0)
// 入参: prev 前一字符码点, cur 当前字符码点, sizePt 字号pt
// 返回: float64 标点挤压量pt
func cjkPunctCompression(prev, cur rune, sizePt float64) float64 {
	if sizePt <= 0 {
		return 0
	}
	if isFullWidthCloseOrStopPunct(prev) && (isFullWidthCloseOrStopPunct(cur) || isFullWidthOpenPunct(cur)) {
		return 0.5 * sizePt
	}
	if isFullWidthOpenPunct(prev) && isFullWidthOpenPunct(cur) {
		return 0.5 * sizePt
	}
	return 0
}

// isBreakableWordRune 判断字符是否属于不应在内部拆断的非CJK连续词成分（覆盖重音欧洲词、西里尔、希腊、NBSP与不间断连字符）
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于连续词成分字符
func isBreakableWordRune(r rune) bool {
	if r == 0x00A0 || r == 0x2011 || r == 0x2060 || r == 0xFEFF {
		return true
	}
	if r == '-' || r == 0x2010 {
		return false
	}
	if isCJKRune(r) {
		return false
	}
	if unicode.IsLetter(r) || unicode.IsDigit(r) || unicode.Is(unicode.Mn, r) || unicode.Is(unicode.Mc, r) {
		return true
	}
	return r == '\'' || r == 0x2019 || r == '_'
}

// splitLineBreakTokens 按UAX #14、UAX #29字形簇与连字符/不间断空格规则将文本拆分为可折行片段列表
// 入参: s 输入文本字符串
// 返回: []string 可折行词元切片
func splitLineBreakTokens(s string) []string {
	if s == "" {
		return nil
	}
	clusters := splitGraphemeClusters(s)
	var out []string
	var cur strings.Builder
	inWord := false
	flush := func() {
		if cur.Len() > 0 {
			out = append(out, cur.String())
			cur.Reset()
		}
		inWord = false
	}
	for _, cl := range clusters {
		r0, _ := utf8.DecodeRuneInString(cl)
		if r0 == '\r' || r0 == '\n' {
			flush()
			out = append(out, cl)
			continue
		}
		if r0 == 0x00A0 || r0 == 0x2011 || r0 == 0x2060 {
			cur.WriteString(cl)
			inWord = true
			continue
		}
		if r0 == '-' || r0 == 0x2010 {
			cur.WriteString(cl)
			flush()
			continue
		}
		if isBreakableWordRune(r0) {
			if !inWord && cur.Len() > 0 {
				flush()
			}
			cur.WriteString(cl)
			inWord = true
			continue
		}
		flush()
		out = append(out, cl)
	}
	flush()
	return out
}

// isSFNTHeader 判断字节切片是否以SFNT/TTC或裸CFF字体头开始
// 入参: data 字体原始字节
// 返回: bool 是否具备有效SFNT/TTC/CFF文件头
func isSFNTHeader(data []byte) bool {
	if len(data) >= 12 {
		switch string(data[:4]) {
		case "\x00\x01\x00\x00", "OTTO", "true", "ttcf":
			return true
		}
	}
	return len(data) >= 4 && data[0] == 1 && data[1] == 0 && data[2] >= 4 && data[3] >= 1 && data[3] <= 4
}

// extractEOTFontData 按W3C EOT规范解包PowerPoint内嵌.fntdata并剥离XOR脱敏提取内部SFNT字节
// 入参: data EOT容器原始字节
// 返回: []byte 提取出的SFNT字体字节, bool 是否解包成功
func extractEOTFontData(data []byte) ([]byte, bool) {
	if len(data) < 82 {
		return nil, false
	}
	fontDataSize := binary.LittleEndian.Uint32(data[4:8])
	version := binary.LittleEndian.Uint32(data[8:12])
	flags := binary.LittleEndian.Uint32(data[12:16])
	magic := binary.LittleEndian.Uint16(data[34:36])
	if magic != eotMagicNumber {
		return nil, false
	}
	if version != eotVersion1 && version != eotVersion201 && version != eotVersion202 {
		return nil, false
	}
	if flags&eotFlagCompressed != 0 || fontDataSize == 0 {
		return nil, false
	}
	pos := 82
	skipStr := func() bool {
		if pos+2 > len(data) {
			return false
		}
		sz := int(binary.LittleEndian.Uint16(data[pos : pos+2]))
		pos += 2
		if pos+sz > len(data) {
			return false
		}
		pos += sz
		return true
	}
	skipPad := func() bool {
		if pos+2 > len(data) {
			return false
		}
		pos += 2
		return true
	}
	if !skipStr() || !skipPad() || !skipStr() || !skipPad() || !skipStr() || !skipPad() || !skipStr() {
		return nil, false
	}
	if version == eotVersion201 || version == eotVersion202 {
		if !skipPad() || !skipStr() {
			return nil, false
		}
	}
	if version == eotVersion202 {
		if pos+10 > len(data) {
			return nil, false
		}
		pos += 8
		if !skipPad() || !skipStr() {
			return nil, false
		}
		if pos+8 > len(data) {
			return nil, false
		}
		eudcSize := binary.LittleEndian.Uint32(data[pos+4 : pos+8])
		pos += 8
		if uint64(pos)+uint64(eudcSize) > uint64(len(data)) {
			return nil, false
		}
		pos += int(eudcSize)
	}
	if pos >= len(data) {
		return nil, false
	}
	avail := len(data) - pos
	want := int(fontDataSize)
	if want > avail {
		return nil, false
	}
	raw := data[pos : pos+want]
	var out []byte
	if flags&eotFlagXOREncrypt != 0 {
		out = make([]byte, len(raw))
		for i, b := range raw {
			out[i] = b ^ eotXORMask
		}
	} else {
		out = bytes.Clone(raw)
	}
	if !isSFNTHeader(out) {
		return nil, false
	}
	return out, true
}

// isSymbolFontFamily 判断字体族名是否为Symbol、Wingdings系列或Webdings专有符号字体
// 入参: family 字体族名
// 返回: bool 是否为专有符号字体
func isSymbolFontFamily(family string) bool {
	switch normalizeFontFamily(family) {
	case "symbol", "mtsymbol", "symbolmt", "wingdings", "wingdings2", "wingdings3", "webdings":
		return true
	}
	return false
}

// mapSymbolFontRune 将Symbol、Wingdings系列及Webdings的PUA或单字节码点映射为标准Unicode码点
// 入参: family 专有符号字体族名, r 原始符号码点
// 返回: rune 映射后的标准Unicode码点
func mapSymbolFontRune(family string, r rune) rune {
	var table *[256]rune
	switch normalizeFontFamily(family) {
	case "symbol", "mtsymbol", "symbolmt":
		table = &symbolFontMap
	case "wingdings":
		table = &wingdingsFontMap
	case "wingdings2":
		table = &wingdings2FontMap
	case "wingdings3":
		table = &wingdings3FontMap
	case "webdings":
		table = &webdingsFontMap
	default:
		return r
	}
	var idx int
	if r >= 0xF000 && r <= 0xF0FF {
		idx = int(r & 0xFF)
	} else if r >= 0x20 && r <= 0xFF {
		idx = int(r)
	} else {
		return r
	}
	if mapped := table[idx]; mapped != 0 {
		return mapped
	}
	return r
}

// classifyRuneScript 将单个Unicode码点归类为东亚ea、复杂脚本cs或西文latin三类
// 入参: r 待分类Unicode码点
// 返回: string 脚本类别标识（ea、cs或latin）
func classifyRuneScript(r rune) string {
	if isCJKRune(r) ||
		(r >= 0x1100 && r <= 0x11FF) ||
		(r >= 0x2E80 && r <= 0x2FDF) ||
		(r >= 0x3100 && r <= 0x33FF) ||
		(r >= 0xA960 && r <= 0xA97F) ||
		(r >= 0xD7B0 && r <= 0xD7FF) ||
		(r >= 0xF900 && r <= 0xFAFF) ||
		(r >= 0xFE10 && r <= 0xFE6F) {
		return "ea"
	}
	if (r >= 0x0590 && r <= 0x109F) ||
		(r >= 0x1780 && r <= 0x17FF) ||
		(r >= 0x1800 && r <= 0x18AF) ||
		(r >= 0xFB1D && r <= 0xFDFF) ||
		(r >= 0xFE70 && r <= 0xFEFF) {
		return "cs"
	}
	return "latin"
}

// pickScriptFamily 按脚本类型在拉丁、东亚与复杂脚本字族中选取有效字体族名
// 入参: script 脚本类别标识, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名
// 返回: string 选中的有效字体族名
func pickScriptFamily(script, latin, ea, cs string) string {
	switch script {
	case "ea":
		if ea != "" {
			return ea
		}
		if latin != "" {
			return latin
		}
		return cs
	case "cs":
		if cs != "" {
			return cs
		}
		if latin != "" {
			return latin
		}
		return ea
	default:
		if latin != "" {
			return latin
		}
		if ea != "" {
			return ea
		}
		return cs
	}
}

// splitTextByScript 按字符脚本将混排文本拆分为连续同脚本同字族的scriptRun切片
// 入参: text 混排输入文本, latin 拉丁字体族名, ea 东亚字体族名, cs 复杂脚本字体族名
// 返回: []scriptRun 按脚本拆分后的连续文本运行切片
func splitTextByScript(text string, latin, ea, cs string) []scriptRun {
	if text == "" {
		return nil
	}
	var out []scriptRun
	runStart := 0
	curScript := ""
	curFamily := ""
	for i, r := range text {
		sc := classifyRuneScript(r)
		if curScript != "" && (r == ' ' || r == '\t') {
			sc = curScript
		}
		fam := pickScriptFamily(sc, latin, ea, cs)
		if curScript == "" {
			curScript = sc
			curFamily = fam
			runStart = i
			continue
		}
		if sc != curScript || fam != curFamily {
			out = append(out, scriptRun{Text: text[runStart:i], Script: curScript, Family: curFamily})
			runStart = i
			curScript = sc
			curFamily = fam
		}
	}
	if runStart < len(text) {
		out = append(out, scriptRun{Text: text[runStart:], Script: curScript, Family: curFamily})
	}
	return out
}

// asciiWidthTableForFamily 按字体族名挑选最匹配的内置ASCII千分EM字宽表
// 入参: family 字体族名
// 返回: *[95]uint16 对应的95字符ASCII步进宽度表指针
func asciiWidthTableForFamily(family string) *[95]uint16 {
	norm := normalizeFontFamily(family)
	switch {
	case strings.Contains(norm, "courier") || strings.Contains(norm, "consolas") || strings.Contains(norm, "mono") || strings.Contains(norm, "menlo") || strings.Contains(norm, "monaco"):
		return &asciiWidthCourierNew
	case strings.Contains(norm, "times") || strings.Contains(norm, "cambria") || strings.Contains(norm, "georgia") || strings.Contains(norm, "garamond") || strings.Contains(norm, "palatino") || strings.Contains(norm, "simsun") || strings.Contains(norm, "song") || (!strings.Contains(norm, "sans") && strings.Contains(norm, "serif")):
		return &asciiWidthTimesNewRoman
	case strings.Contains(norm, "arial") || strings.Contains(norm, "helvetica") || strings.Contains(norm, "verdana") || strings.Contains(norm, "tahoma") || strings.Contains(norm, "segoe") || strings.Contains(norm, "liberationsans") || strings.Contains(norm, "dejavusans"):
		return &asciiWidthArial
	default:
		return &asciiWidthCalibri
	}
}

// estimateRuneAdvanceForFamily 按字族精确查表估算无本地字体或WASM环境下的单字符前进宽度
// 入参: family 字体族名, r 字符Unicode码点, sizePt 字号pt
// 返回: float64 估算字符前进宽度pt
func estimateRuneAdvanceForFamily(family string, r rune, sizePt float64) float64 {
	if r == '\r' || r == '\n' || r == 0 || r == '\u200B' || r == '\u200C' || r == '\u200D' || r == '\u200E' || r == '\u200F' || r == '\uFEFF' || r == '\uFE0E' || r == '\uFE0F' || (r >= 0x202A && r <= 0x202E) || (r >= 0x2066 && r <= 0x2069) || unicode.Is(unicode.Mn, r) || unicode.Is(unicode.Me, r) {
		return 0
	}
	if r == '\t' {
		return sizePt * 2.0
	}
	if r >= 0x20 && r <= 0x7E {
		tbl := asciiWidthTableForFamily(family)
		return float64(tbl[r-0x20]) * sizePt / 1000.0
	}
	if isEmojiRune(r) {
		return sizePt
	}
	if isCJKRune(r) {
		return sizePt
	}
	if r >= 0x2190 && r <= 0x27BF {
		return sizePt * 0.72
	}
	return sizePt * 0.52
}

// estimateRuneAdvance 在无可用字体面时估算单个字符的前进宽度
// 入参: r 字符Unicode码点, sizePt 字号pt
// 返回: float64 估算字符前进宽度pt
func estimateRuneAdvance(r rune, sizePt float64) float64 {
	return estimateRuneAdvanceForFamily("Calibri", r, sizePt)
}

// reverseRTLGlyphClusters 将逻辑顺序整形完成的字形与附标簇反转为视觉从左到右顺序并保持附标锚点位移
// 入参: glyphs 逻辑顺序定位字形切片
// 返回: []positionedGlyph 视觉从左到右定位字形切片, float64 总前进宽度pt
func reverseRTLGlyphClusters(glyphs []positionedGlyph) ([]positionedGlyph, float64) {
	if len(glyphs) == 0 {
		return glyphs, 0
	}
	type clusterSpan struct {
		start int
		end   int
		adv   float64
		baseX float64
	}
	isMarkGlyph := func(g positionedGlyph) bool {
		return (g.Face != nil && g.GID != 0 && g.Face.IsMarkGlyph(g.GID)) || unicode.Is(unicode.Mn, g.Rune) || unicode.Is(unicode.Me, g.Rune)
	}
	var clusters []clusterSpan
	for i := 0; i < len(glyphs); {
		j := i + 1
		adv := glyphs[i].Advance
		for j < len(glyphs) && isMarkGlyph(glyphs[j]) {
			adv += glyphs[j].Advance
			j++
		}
		clusters = append(clusters, clusterSpan{start: i, end: j, adv: adv, baseX: glyphs[i].X})
		i = j
	}
	out := make([]positionedGlyph, 0, len(glyphs))
	x := 0.0
	for c := len(clusters) - 1; c >= 0; c-- {
		cl := clusters[c]
		baseG := glyphs[cl.start]
		baseG.X = x
		out = append(out, baseG)
		markX := x + baseG.Advance
		for k := cl.start + 1; k < cl.end; k++ {
			mg := glyphs[k]
			relX := (mg.X + mg.XOffset) - cl.baseX
			mg.X = markX
			mg.XOffset = (x + relX) - markX
			out = append(out, mg)
			markX += mg.Advance
		}
		x += cl.adv
	}
	return out, x
}

// toSceneColorGlyphMetrics 将底层字体位图彩色字形度量转换为公开SceneColorGlyphMetrics结构
// 入参: m 底层字体彩色位图度量
// 返回: SceneColorGlyphMetrics 场景彩色位图度量结构
func toSceneColorGlyphMetrics(m basefont.ColorGlyphMetrics) SceneColorGlyphMetrics {
	var ppem uint16
	if m.PPEM > 0 {
		if m.PPEM > math.MaxUint16 {
			ppem = math.MaxUint16
		} else {
			ppem = uint16(m.PPEM)
		}
	}
	return SceneColorGlyphMetrics{
		HasMetrics:   m.HasMetrics,
		PPEM:         ppem,
		Width:        m.Width,
		Height:       m.Height,
		BearingX:     m.BearingX,
		BearingY:     m.BearingY,
		OriginX:      m.OriginX,
		OriginY:      m.OriginY,
		IsOriginOnly: m.IsOriginOnly,
	}
}

// convertBaseColorLayer 将底层COLR v0/v1彩色图层转换为带1-EM轮廓、渐变、裁切框与合成模式的SceneColorGlyphLayer
// 入参: fonts 字体目录（可为nil）, face 源字体面, cl 底层彩色字形图层
// 返回: SceneColorGlyphLayer 转换后的场景彩色图层, bool 是否转换成功
func convertBaseColorLayer(fonts *fontCatalog, face *basefont.Face, cl basefont.ColorGlyphLayer) (SceneColorGlyphLayer, bool) {
	if face == nil {
		return SceneColorGlyphLayer{}, false
	}
	var p gfxgo.Path
	var ok bool
	if fonts != nil {
		p, ok = fonts.glyphOutline(face, cl.GID)
	} else if op, ook, oerr := face.Outline(cl.GID); oerr == nil && ook {
		p, ok = op, true
	}
	if !ok || p.Empty() {
		return SceneColorGlyphLayer{}, false
	}
	if cl.HasTransform {
		lm := gfxgo.Affine(cl.Transform[0], cl.Transform[1], cl.Transform[2], cl.Transform[3], cl.Transform[4], cl.Transform[5])
		p = p.Transform(lm)
	}
	alpha := cl.Alpha
	if alpha == 0 && cl.PaintKind == basefont.ColorPaintSolid && !cl.UseForeground && cl.Color[3] > 0 {
		alpha = 1
	}
	layer := SceneColorGlyphLayer{
		Outline:       p,
		Color:         gfxgo.RGBA8(cl.Color[0], cl.Color[1], cl.Color[2], cl.Color[3]),
		UseForeground: cl.UseForeground,
		Alpha:         alpha,
		CompositeMode: cl.CompositeMode,
		HasComposite:  cl.HasComposite,
	}
	if cl.HasClipBox {
		layer.HasClipBox = true
		layer.ClipBox = gfxgo.Rect{Min: gfxgo.Pt(cl.ClipBox[0], cl.ClipBox[1]), Max: gfxgo.Pt(cl.ClipBox[2], cl.ClipBox[3])}
	}
	if cl.HasClipGID {
		var cp gfxgo.Path
		var cok bool
		if fonts != nil {
			cp, cok = fonts.glyphOutline(face, cl.ClipGID)
		} else if op, ook, oerr := face.Outline(cl.ClipGID); oerr == nil && ook {
			cp, cok = op, true
		}
		if cok && !cp.Empty() {
			cm := gfxgo.Affine(cl.ClipTransform[0], cl.ClipTransform[1], cl.ClipTransform[2], cl.ClipTransform[3], cl.ClipTransform[4], cl.ClipTransform[5])
			if !cm.IsZero() && !cm.IsIdentity() {
				cp = cp.Transform(cm)
			}
			layer.ClipOutline = cp
		}
	}
	if cl.PaintKind != basefont.ColorPaintSolid && len(cl.Stops) > 0 {
		stops := make([]SceneGradientStop, len(cl.Stops))
		useFg := make([]bool, len(cl.Stops))
		for i, st := range cl.Stops {
			stops[i] = SceneGradientStop{
				Offset: st.Offset,
				Color:  gfxgo.RGBA8(st.Color[0], st.Color[1], st.Color[2], st.Color[3]),
			}
			if st.UseForeground {
				stops[i].Color.A = float32(clamp01(st.Alpha))
			}
			useFg[i] = st.UseForeground
		}
		sp := &ScenePaint{
			Spread: cl.Extend,
			Stops:  stops,
		}
		switch cl.PaintKind {
		case basefont.ColorPaintLinearGradient:
			sp.Kind = ScenePaintLinear
			sp.Start = gfxgo.Pt(cl.X0, cl.Y0)
			sp.End = gfxgo.Pt(cl.X1, cl.Y1)
		case basefont.ColorPaintRadialGradient:
			sp.Kind = ScenePaintRadial
			sp.Start = gfxgo.Pt(cl.X0, cl.Y0)
			sp.End = gfxgo.Pt(cl.X1, cl.Y1)
			sp.StartRadius = cl.R0
			sp.Radius = cl.R1
		case basefont.ColorPaintSweepGradient:
			sp.Kind = ScenePaintSweep
			sp.Start = gfxgo.Pt(cl.X0, cl.Y0)
			sp.StartAngle = cl.StartAngle
			sp.EndAngle = cl.EndAngle
		}
		layer.Paint = sp
		layer.StopUseFg = useFg
	}
	return layer, true
}

// cloneWithOptions 克隆当前内嵌字体表并应用新的FontOptions与诊断回调
// 入参: opts 新的字体配置选项, warn 非致命诊断回调函数
// 返回: *fontCatalog 派生后的字体目录实例
func (c *fontCatalog) cloneWithOptions(opts FontOptions, warn WarningFunc) *fontCatalog {
	dst := newFontCatalogWithOptions(opts, warn)
	if c == nil {
		return dst
	}
	c.mu.RLock()
	for k, f := range c.embedded {
		dst.embedded[k] = f
	}
	dst.embeddedList = append(dst.embeddedList, c.embeddedList...)
	for k, f := range c.parsedByHash {
		dst.parsedByHash[k] = f
	}
	c.mu.RUnlock()
	return dst
}

// addEmbedded 注册文档内嵌字体，自动解包EOT与ODTTF混淆字体
// 入参: family 字体族名, style 字体样式名, data 字体原始字节, odttfGUID ODTTF去混淆GUID（无混淆时为空）
// 返回: error 解包或解析失败错误
func (c *fontCatalog) addEmbedded(family, style string, data []byte, odttfGUID string) error {
	return c.registerEmbedded(family, style, data, odttfGUID)
}

// registerEmbedded 注册文档内嵌字体，自动识别EOT解包并在提供odttfGUID时执行ECMA-376 ODTTF去混淆
// 入参: family 字体族名, style 字体样式名, data 字体原始字节, odttfGUID ODTTF去混淆GUID（无混淆时为空）
// 返回: error 去混淆或字体解析错误
func (c *fontCatalog) registerEmbedded(family, style string, data []byte, odttfGUID string) error {
	raw := data
	if sfnt, ok := extractEOTFontData(raw); ok {
		raw = sfnt
	} else if odttfGUID != "" {
		var err error
		raw, err = basefont.DeobfuscateODTTF(data, odttfGUID)
		if err != nil {
			return err
		}
		if sfnt, ok := extractEOTFontData(raw); ok {
			raw = sfnt
		}
	}
	face, err := c.parseAndCache(raw, 0)
	if err != nil {
		return err
	}
	bold, italic := parseFontStyleFlags(style)
	if strings.TrimSpace(style) == "" {
		bold = face.Info.Bold
		italic = face.Info.Italic
	}
	fam := strings.TrimSpace(family)
	if fam == "" {
		fam = face.Info.Family
	}
	norm := normalizeFontFamily(fam)
	c.mu.Lock()
	c.embedded[fontStyleKey{family: norm, bold: bold, italic: italic}] = face
	if infoNorm := normalizeFontFamily(face.Info.Family); infoNorm != "" && infoNorm != norm {
		c.embedded[fontStyleKey{family: infoNorm, bold: bold, italic: italic}] = face
	}
	c.embeddedList = append(c.embeddedList, embeddedFontEntry{
		family: fam,
		norm:   norm,
		bold:   bold,
		italic: italic,
		face:   face,
	})
	clear(c.resolveCache)
	clear(c.runeCache)
	c.mu.Unlock()
	return nil
}

// parseAndCache 按内容摘要去重解析并缓存字体面
// 入参: data 字体原始字节, faceIndex TTC字体集合索引
// 返回: *basefont.Face 解析后的字体面, error 解析错误
func (c *fontCatalog) parseAndCache(data []byte, faceIndex int) (*basefont.Face, error) {
	key := fontBlobKey{sum: sha256.Sum256(data), index: faceIndex}
	c.mu.RLock()
	if cached, ok := c.parsedByHash[key]; ok {
		c.mu.RUnlock()
		return cached, nil
	}
	c.mu.RUnlock()
	face, err := basefont.Parse(data, faceIndex)
	if err != nil {
		return nil, err
	}
	c.mu.Lock()
	if cached, ok := c.parsedByHash[key]; ok {
		c.mu.Unlock()
		return cached, nil
	}
	c.parsedByHash[key] = face
	c.mu.Unlock()
	return face, nil
}

// lookupEmbedded 在已注册文档内嵌字体中按精确样式、同族样式与Office别名匹配
// 入参: family 目标字体族名, bold 是否粗体, italic 是否斜体
// 返回: *basefont.Face 匹配的内嵌字体面，未命中时返回nil
func (c *fontCatalog) lookupEmbedded(family string, bold, italic bool) *basefont.Face {
	candidates := officeAliasCandidates(family)
	if len(candidates) == 0 {
		return nil
	}
	c.mu.RLock()
	defer c.mu.RUnlock()
	if len(c.embeddedList) == 0 {
		return nil
	}
	for _, cand := range candidates {
		norm := normalizeFontFamily(cand)
		if f, ok := c.embedded[fontStyleKey{family: norm, bold: bold, italic: italic}]; ok {
			return f
		}
	}
	bestScore := 0
	var best *basefont.Face
	for ci, cand := range candidates {
		norm := normalizeFontFamily(cand)
		for _, e := range c.embeddedList {
			if e.norm != norm && normalizeFontFamily(e.face.Info.Family) != norm {
				continue
			}
			sc := 100 - ci*5
			if sc < 10 {
				sc = 10
			}
			if e.bold == bold {
				sc += 4
			}
			if e.italic == italic {
				sc += 2
			}
			if sc > bestScore {
				bestScore = sc
				best = e.face
			}
		}
	}
	return best
}

// lookupCustom 通过用户自定义FontLookupFunc按字体族与别名查找字体面
// 入参: family 目标字体族名, bold 是否粗体, italic 是否斜体, r 目标Unicode码点
// 返回: *basefont.Face 查找到的外部字体面，未命中时返回nil
func (c *fontCatalog) lookupCustom(family string, bold, italic bool, r rune) *basefont.Face {
	if c.lookup == nil {
		return nil
	}
	if data, idx, err := c.lookup(FontQuery{Family: family, Bold: bold, Italic: italic, Rune: r}); err == nil && len(data) > 0 {
		if face, perr := c.parseAndCache(data, idx); perr == nil {
			return face
		}
	}
	for _, cand := range officeAliasCandidates(family) {
		if strings.EqualFold(cand, family) {
			continue
		}
		if data, idx, err := c.lookup(FontQuery{Family: cand, Bold: bold, Italic: italic, Rune: r}); err == nil && len(data) > 0 {
			if face, perr := c.parseAndCache(data, idx); perr == nil {
				return face
			}
		}
	}
	return nil
}

// hasNoExternalSource 判断当前字体目录是否未配置任何外部或系统字体来源
// 返回: bool 是否无外部与系统字体来源
func (c *fontCatalog) hasNoExternalSource() bool {
	return c.disableSystem && c.lookup == nil && c.fsResolver == nil && c.dirResolver == nil
}

// warnFontFallback 在配置诊断回调时去重发射字体回退非致命诊断
// 入参: key 去重诊断键值, requested 请求的原始字体族名, fallback 回退命中的字体面（可为nil）
func (c *fontCatalog) warnFontFallback(key, requested string, fallback *basefont.Face) {
	if c == nil || c.warning == nil {
		return
	}
	c.mu.Lock()
	if c.warnedFallback == nil {
		c.warnedFallback = make(map[string]bool)
	}
	if c.warnedFallback[key] {
		c.mu.Unlock()
		return
	}
	c.warnedFallback[key] = true
	c.mu.Unlock()
	msg := fmt.Sprintf("font %q not found, fallback to metrics estimation", requested)
	if fallback != nil && fallback.Info.Family != "" {
		msg = fmt.Sprintf("font %q not found, fallback to %q", requested, fallback.Info.Family)
	}
	c.warning(Diagnostic{
		Stage:   "font",
		Code:    "fontFallback",
		Message: msg,
	})
}

// lookupResolver 通过指定字体解析器按原始族名与Office度量等价别名查找字体面
// 入参: res 底层字体解析器, family 目标字体族名, bold 是否粗体, italic 是否斜体
// 返回: *basefont.Face 命中的字体面，未命中时返回nil
func (c *fontCatalog) lookupResolver(res *basefont.Resolver, family string, bold, italic bool) *basefont.Face {
	if res == nil {
		return nil
	}
	if f := res.Resolve(basefont.Query{Name: family, Bold: bold, Italic: italic}); f != nil {
		return f
	}
	for _, cand := range officeAliasCandidates(family) {
		if strings.EqualFold(cand, family) {
			continue
		}
		if f := res.Resolve(basefont.Query{Name: cand, Bold: bold, Italic: italic}); f != nil {
			return f
		}
	}
	return nil
}

// lookupSystem 通过系统字体解析器按原始族名与Office度量等价别名查找字体面
// 入参: family 目标字体族名, bold 是否粗体, italic 是否斜体
// 返回: *basefont.Face 命中的系统字体面，禁用或未命中时返回nil
func (c *fontCatalog) lookupSystem(family string, bold, italic bool) *basefont.Face {
	if c.disableSystem {
		return nil
	}
	return c.lookupResolver(c.resolver, family, bold, italic)
}

// lookupDirect 按embedded->Lookup->FS->Dirs->system严格优先级精确或别名查找字体面
// 入参: fam 目标字体族名, bold 是否粗体, italic 是否斜体
// 返回: *basefont.Face 命中的字体面，未命中时返回nil
func (c *fontCatalog) lookupDirect(fam string, bold, italic bool) *basefont.Face {
	face := c.lookupEmbedded(fam, bold, italic)
	if face == nil {
		face = c.lookupCustom(fam, bold, italic, 0)
	}
	if face == nil {
		face = c.lookupResolver(c.fsResolver, fam, bold, italic)
	}
	if face == nil {
		face = c.lookupResolver(c.dirResolver, fam, bold, italic)
	}
	if face == nil {
		face = c.lookupSystem(fam, bold, italic)
	}
	return face
}

// resolveFace 按embedded->Lookup->FS->Dirs->system优先级解析首选字体面并在发生回退时发射诊断
// 入参: family 目标字体族名, bold 是否粗体, italic 是否斜体
// 返回: *basefont.Face 解析或回退得到的字体面，无可用字体时返回nil
func (c *fontCatalog) resolveFace(family string, bold, italic bool) *basefont.Face {
	if c == nil {
		return nil
	}
	fam := strings.TrimSpace(family)
	if fam == "" {
		fam = "Calibri"
	}
	if c.hasNoExternalSource() {
		c.mu.RLock()
		empty := len(c.embeddedList) == 0
		c.mu.RUnlock()
		if empty {
			if c.warning != nil {
				c.warnFontFallback("face:"+normalizeFontFamily(fam), fam, nil)
			}
			return nil
		}
	}
	inferredB, inferredI := basefont.ParseStyleFromName(fam)
	bold = bold || inferredB
	italic = italic || inferredI
	key := fontStyleKey{family: normalizeFontFamily(fam), bold: bold, italic: italic}
	c.mu.RLock()
	if cached, ok := c.resolveCache[key]; ok {
		c.mu.RUnlock()
		return cached
	}
	c.mu.RUnlock()
	face := c.lookupDirect(fam, bold, italic)
	if face == nil {
		q := basefont.Query{Name: fam, Bold: bold, Italic: italic}
		if c.fsResolver != nil {
			face = c.fsResolver.FallbackForQuery(q)
		}
		if face == nil && c.dirResolver != nil {
			face = c.dirResolver.FallbackForQuery(q)
		}
		if face == nil && !c.disableSystem && c.resolver != nil {
			face = c.resolver.FallbackForQuery(q)
		}
		if face == nil {
			c.mu.RLock()
			if len(c.embeddedList) > 0 {
				face = c.embeddedList[0].face
			}
			c.mu.RUnlock()
		}
		if c.warning != nil {
			c.warnFontFallback("face:"+key.family, fam, face)
		}
	}
	c.mu.Lock()
	c.resolveCache[key] = face
	c.mu.Unlock()
	return face
}

// resolveGlyph 查找包含指定Unicode码点有效字形的字体面及字形编号，缺字与符号字体自动按脚本多级回退
// 入参: family 目标字体族名, bold 是否粗体, italic 是否斜体, r 目标Unicode码点
// 返回: *basefont.Face 命中的字体面, uint16 对应字形编号
func (c *fontCatalog) resolveGlyph(family string, bold, italic bool, r rune) (*basefont.Face, uint16) {
	if c == nil {
		return nil, 0
	}
	fam := strings.TrimSpace(family)
	if fam == "" {
		fam = "Calibri"
	}
	if c.hasNoExternalSource() {
		c.mu.RLock()
		empty := len(c.embeddedList) == 0
		c.mu.RUnlock()
		if empty {
			if c.warning != nil {
				c.warnFontFallback("face:"+normalizeFontFamily(fam), fam, nil)
			}
			return nil, 0
		}
	}
	key := fontRuneKey{family: normalizeFontFamily(fam), bold: bold, italic: italic, r: r}
	c.mu.RLock()
	if cached, ok := c.runeCache[key]; ok {
		c.mu.RUnlock()
		return cached.face, cached.gid
	}
	c.mu.RUnlock()
	primary := c.resolveFace(fam, bold, italic)
	isSymFam := isSymbolFontFamily(fam)
	mappedR := r
	useMapped := false
	if isSymFam {
		mappedR = mapSymbolFontRune(fam, r)
		if primary != nil && isSymbolFontFamily(primary.Info.Family) {
			if gid, ok := primary.GlyphID(r); ok && gid != 0 {
				c.storeRuneCache(key, primary, gid)
				return primary, gid
			}
		}
		useMapped = mappedR != r
	} else if primary != nil {
		if gid, ok := primary.GlyphID(r); ok && gid != 0 {
			c.storeRuneCache(key, primary, gid)
			return primary, gid
		}
	}
	targetR := r
	if useMapped {
		targetR = mappedR
	}
	if useMapped && primary != nil && !isSymbolFontFamily(primary.Info.Family) {
		if gid, ok := primary.GlyphID(targetR); ok && gid != 0 {
			c.storeRuneCache(key, primary, gid)
			return primary, gid
		}
	}
	if c.lookup != nil {
		if data, idx, err := c.lookup(FontQuery{Family: fam, Bold: bold, Italic: italic, Rune: targetR}); err == nil && len(data) > 0 {
			if f, perr := c.parseAndCache(data, idx); perr == nil {
				if gid, ok := f.GlyphID(targetR); ok && gid != 0 {
					c.storeRuneCache(key, f, gid)
					return f, gid
				}
			}
		}
	}
	c.mu.RLock()
	embList := make([]*basefont.Face, len(c.embeddedList))
	for i := range c.embeddedList {
		embList[i] = c.embeddedList[i].face
	}
	c.mu.RUnlock()
	for _, ef := range embList {
		if ef == primary {
			continue
		}
		if gid, ok := ef.GlyphID(targetR); ok && gid != 0 {
			c.storeRuneCache(key, ef, gid)
			if c.warning != nil && primary != nil {
				c.warnFontFallback("glyph:"+key.family+"->"+normalizeFontFamily(ef.Info.Family), fam, ef)
			}
			return ef, gid
		}
	}
	pool := latinFallbackFamilies
	switch {
	case useMapped || isSymFam:
		pool = symbolFallbackFamilies
	case isEmojiRune(targetR):
		pool = emojiFallbackFamilies
	case isArabicRune(targetR):
		pool = arabicFallbackFamilies
	case isHebrewRune(targetR):
		pool = hebrewFallbackFamilies
	case isThaiRune(targetR):
		pool = thaiFallbackFamilies
	case isDevanagariRune(targetR):
		pool = devanagariFallbackFamilies
	case isCJKRune(targetR):
		pool = cjkFallbackFamilies
	}
	for _, fbFam := range pool {
		f := c.lookupDirect(fbFam, bold, italic)
		if f == nil || f == primary {
			continue
		}
		if gid, ok := f.GlyphID(targetR); ok && gid != 0 {
			c.storeRuneCache(key, f, gid)
			if c.warning != nil && primary != nil {
				c.warnFontFallback("glyph:"+key.family+"->"+normalizeFontFamily(f.Info.Family), fam, f)
			}
			return f, gid
		}
	}
	for _, res := range []*basefont.Resolver{c.fsResolver, c.dirResolver, c.resolver} {
		if res == nil || (res == c.resolver && c.disableSystem) {
			continue
		}
		if f := res.Fallback(); f != nil && f != primary {
			if gid, ok := f.GlyphID(targetR); ok && gid != 0 {
				c.storeRuneCache(key, f, gid)
				if c.warning != nil && primary != nil {
					c.warnFontFallback("glyph:"+key.family+"->"+normalizeFontFamily(f.Info.Family), fam, f)
				}
				return f, gid
			}
		}
	}
	if primary != nil {
		if gid, ok := primary.GlyphID(targetR); ok {
			c.storeRuneCache(key, primary, gid)
			return primary, gid
		}
		if targetR != r {
			if gid, ok := primary.GlyphID(r); ok {
				c.storeRuneCache(key, primary, gid)
				return primary, gid
			}
		}
	}
	c.storeRuneCache(key, primary, 0)
	return primary, 0
}

// storeRuneCache 将码点回退结果写入并发安全缓存
// 入参: key 字体样式与码点组合缓存键, face 命中的字体面, gid 对应字形编号
func (c *fontCatalog) storeRuneCache(key fontRuneKey, face *basefont.Face, gid uint16) {
	c.mu.Lock()
	c.runeCache[key] = resolvedGlyph{face: face, gid: gid}
	c.mu.Unlock()
}

// measureRunes 将文本按连字、字偶距、组合附标定位与彩色Emoji提取为定位字形序列
// 入参: family 字体族名, bold 是否粗体, italic 是否斜体, sizePt 字号pt, text 待整形文本
// 返回: []positionedGlyph 定位字形切片, float64 文本总前进宽度pt
func (c *fontCatalog) measureRunes(family string, bold, italic bool, sizePt float64, text string) ([]positionedGlyph, float64) {
	return c.measureRunesForDir(family, bold, italic, sizePt, text, false)
}

// measureRunesForDir 按指定逻辑方向执行脚本感知GSUB连字、阿拉伯四形、4分量GPOS与多分量附标定位并在RTL模式下视觉反转
// 入参: family 字体族名, bold 是否粗体, italic 是否斜体, sizePt 字号pt, text 待整形文本, rtl 是否按从右到左方向整形
// 返回: []positionedGlyph 视觉定位字形切片, float64 文本总前进宽度pt
func (c *fontCatalog) measureRunesForDir(family string, bold, italic bool, sizePt float64, text string, rtl bool) ([]positionedGlyph, float64) {
	if text == "" || sizePt <= 0 {
		return nil, 0
	}
	type rawItem struct {
		r       rune
		face    *basefont.Face
		gid     uint16
		zero    bool
		isMark  bool
		compIdx int
	}
	inText := text
	runes := []rune(inText)
	script := detectOpenTypeScript(runes)
	useArabicGSUB := false
	if script == "arab" {
		primary := c.resolveFace(family, bold, italic)
		if primary != nil && primary.HasArabicGSUB() {
			useArabicGSUB = true
		} else if rtl {
			inText = shapeArabicPresentationForms(inText)
			runes = []rune(inText)
		}
	}
	if rtl {
		for i, r := range runes {
			if m, ok := bidiMirrorMap[r]; ok {
				runes[i] = m
			}
		}
	}
	raw := make([]rawItem, len(runes))
	for i, r := range runes {
		if r == '\r' || r == '\n' || r == 0 || r == '\u200B' || r == '\u200C' || r == '\u200D' || r == '\u200E' || r == '\u200F' || r == '\uFEFF' || r == '\uFE0E' || r == '\uFE0F' || (r >= 0x202A && r <= 0x202E) || (r >= 0x2066 && r <= 0x2069) {
			raw[i] = rawItem{r: r, zero: true, compIdx: -1}
			continue
		}
		face, gid := c.resolveGlyph(family, bold, italic, r)
		if useArabicGSUB && face != nil && gid != 0 {
			if form := arabicJoinFormForIndex(runes, i); form != "" {
				if repl, ok := face.ArabicFormGlyph(gid, form); ok && repl != 0 {
					gid = repl
				}
			}
		}
		mk := (face != nil && gid != 0 && face.IsMarkGlyph(gid)) || unicode.Is(unicode.Mn, r) || unicode.Is(unicode.Me, r)
		raw[i] = rawItem{r: r, face: face, gid: gid, isMark: mk, compIdx: -1}
	}
	if useArabicGSUB && len(raw) > 0 {
		for s := 0; s < len(raw); {
			if raw[s].zero || raw[s].face == nil || raw[s].gid == 0 || !raw[s].face.HasArabicGSUB() {
				s++
				continue
			}
			f := raw[s].face
			e := s + 1
			for e < len(raw) && !raw[e].zero && raw[e].face == f && raw[e].gid != 0 && !raw[e].isMark {
				e++
			}
			seq := make([]uint16, e-s)
			for k := s; k < e; k++ {
				seq[k-s] = raw[k].gid
			}
			after := f.ApplyGSUBFeatures("arab", seq, "ccmp", "calt")
			if len(after) == len(seq) {
				for k := range after {
					raw[s+k].gid = after[k]
				}
			}
			s = e
		}
	}
	type shapedItem struct {
		r       rune
		cluster string
		face    *basefont.Face
		gid     uint16
		zero    bool
		isMark  bool
		compIdx int
	}
	shaped := make([]shapedItem, 0, len(raw))
	for i := 0; i < len(raw); {
		it := raw[i]
		if it.r == '\uFE0E' || it.r == '\uFE0F' {
			j := i + 1
			for j < len(raw) && (raw[j].r == '\uFE0E' || raw[j].r == '\uFE0F') {
				j++
			}
			if len(shaped) > 0 {
				var cb strings.Builder
				cb.Grow(len(shaped[len(shaped)-1].cluster) + (j-i)*3)
				cb.WriteString(shaped[len(shaped)-1].cluster)
				for k := i; k < j; k++ {
					cb.WriteRune(raw[k].r)
				}
				shaped[len(shaped)-1].cluster = cb.String()
			}
			i = j
			continue
		}
		if it.zero {
			shaped = append(shaped, shapedItem{r: it.r, cluster: string(it.r), zero: true, compIdx: -1})
			i++
			continue
		}
		face := it.face
		gid := it.gid
		if !it.isMark && face != nil && gid != 0 {
			var seq [8]uint16
			var basePos [8]int
			seqLen := 0
			for j := i; j < len(raw) && seqLen < len(seq); j++ {
				if raw[j].zero {
					if raw[j].r == '\u200C' {
						break
					}
					continue
				}
				if raw[j].face != face || raw[j].gid == 0 {
					break
				}
				if raw[j].isMark {
					if seqLen == 0 {
						break
					}
					continue
				}
				seq[seqLen] = raw[j].gid
				basePos[seqLen] = j
				seqLen++
			}
			if seqLen >= 2 {
				if ligGID, cnt, ok := face.MatchLigatureForScript(script, seq[:seqLen]); ok && cnt >= 2 {
					lastPos := basePos[cnt-1]
					var clBuf strings.Builder
					for k := i; k <= lastPos; k++ {
						if !raw[k].isMark {
							clBuf.WriteRune(raw[k].r)
						}
					}
					shaped = append(shaped, shapedItem{r: it.r, cluster: clBuf.String(), face: face, gid: ligGID, compIdx: -1})
					for cIdx := 0; cIdx < cnt-1; cIdx++ {
						for k := basePos[cIdx] + 1; k < basePos[cIdx+1]; k++ {
							if raw[k].isMark {
								shaped = append(shaped, shapedItem{
									r:       raw[k].r,
									cluster: string(raw[k].r),
									face:    raw[k].face,
									gid:     raw[k].gid,
									isMark:  true,
									compIdx: cIdx,
								})
							}
						}
					}
					nextPos := lastPos + 1
					for nextPos < len(raw) && raw[nextPos].isMark {
						shaped = append(shaped, shapedItem{
							r:       raw[nextPos].r,
							cluster: string(raw[nextPos].r),
							face:    raw[nextPos].face,
							gid:     raw[nextPos].gid,
							isMark:  true,
							compIdx: cnt - 1,
						})
						nextPos++
					}
					i = nextPos
					continue
				}
			}
		}
		shaped = append(shaped, shapedItem{
			r:       it.r,
			cluster: string(it.r),
			face:    face,
			gid:     gid,
			isMark:  it.isMark,
			compIdx: it.compIdx,
		})
		i++
	}
	glyphs := make([]positionedGlyph, 0, len(shaped))
	x := 0.0
	isSym := isSymbolFontFamily(family)
	ppem := max(16, int(math.Round(sizePt*2.0)))
	lastBaseIdx := -1
	lastPrevIdx := -1
	lastBaseMarkCount := 0
	for _, it := range shaped {
		if it.zero {
			glyphs = append(glyphs, positionedGlyph{X: x, Rune: it.r, Cluster: it.cluster})
			continue
		}
		face := it.face
		gid := it.gid
		isMark := it.isMark
		var curXOff, curYOff, curAdvAdj float64
		if !isMark && lastBaseIdx >= 0 && face != nil && gid != 0 {
			prev := &glyphs[lastBaseIdx]
			if prev.Face == face && prev.GID != 0 {
				if adj, ok := face.PairAdjustmentForScript(script, prev.GID, gid); ok {
					scale := sizePt / 1000.0
					dx1 := adj.XPlacement1 * scale
					dy1 := adj.YPlacement1 * scale
					dAdv1 := adj.XAdvance1 * scale
					prev.XOffset += dx1
					prev.YOffset += dy1
					prev.Advance += dAdv1
					x += dAdv1
					for mIdx := lastBaseIdx + 1; mIdx < len(glyphs); mIdx++ {
						glyphs[mIdx].X += dAdv1
						glyphs[mIdx].XOffset += dx1 - dAdv1
						glyphs[mIdx].YOffset += dy1
					}
					curXOff += adj.XPlacement2 * scale
					curYOff += adj.YPlacement2 * scale
					curAdvAdj += adj.XAdvance2 * scale
				}
			}
		}
		var adv float64
		if face != nil && (gid != 0 || it.r == ' ') {
			adv = face.Advance(gid)*sizePt/1000.0 + curAdvAdj
		} else {
			estR := it.r
			if isSym {
				estR = mapSymbolFontRune(family, it.r)
			}
			adv = estimateRuneAdvanceForFamily(family, estR, sizePt)
		}
		if bold && it.r != ' ' && it.r != '\t' && !isMark && adv > 0 && (face == nil || !face.Info.Bold) {
			adv += sizePt * fontSyntheticBoldAdvanceRatio
		}
		xOff := curXOff
		yOff := curYOff
		if isMark && face != nil && gid != 0 {
			placed := false
			comp := it.compIdx
			if comp < 0 && lastBaseIdx >= 0 {
				if lastPrevIdx >= 0 && lastPrevIdx != lastBaseIdx && glyphs[lastPrevIdx].Face == face && glyphs[lastPrevIdx].GID != 0 {
					if dx, dy, ok := face.MarkOffsetForScript(script, glyphs[lastPrevIdx].GID, gid, -1); ok {
						anchor := glyphs[lastPrevIdx]
						xOff = (anchor.X + anchor.XOffset - x) + dx*sizePt/1000.0
						yOff = anchor.YOffset + dy*sizePt/1000.0
						adv = 0
						placed = true
					}
				}
			}
			if !placed && lastBaseIdx >= 0 && glyphs[lastBaseIdx].Face == face && glyphs[lastBaseIdx].GID != 0 {
				tryComp := comp
				if tryComp < 0 && lastBaseMarkCount > 0 {
					tryComp = lastBaseMarkCount
				}
				if dx, dy, ok := face.MarkOffsetForScript(script, glyphs[lastBaseIdx].GID, gid, tryComp); ok {
					anchor := glyphs[lastBaseIdx]
					xOff = (anchor.X + anchor.XOffset - x) + dx*sizePt/1000.0
					yOff = anchor.YOffset + dy*sizePt/1000.0
					adv = 0
					placed = true
				} else if tryComp > 0 {
					if dx, dy, ok := face.MarkOffsetForScript(script, glyphs[lastBaseIdx].GID, gid, 0); ok {
						anchor := glyphs[lastBaseIdx]
						xOff = (anchor.X + anchor.XOffset - x) + dx*sizePt/1000.0
						yOff = anchor.YOffset + dy*sizePt/1000.0
						adv = 0
						placed = true
					}
				}
			}
			if placed {
				lastBaseMarkCount++
			}
		}
		var colorLayers []basefont.ColorGlyphLayer
		var bmpData []byte
		var bmpFmt string
		var bmpMetrics SceneColorGlyphMetrics
		if face != nil && gid != 0 {
			if layers, ok := face.ColorGlyphLayers(gid); ok && len(layers) > 0 {
				colorLayers = layers
			} else if data, format, metrics, ok := face.ColorGlyphBitmapWithMetrics(gid, ppem); ok && len(data) > 0 {
				bmpData = data
				bmpFmt = format
				bmpMetrics = toSceneColorGlyphMetrics(metrics)
			}
		}
		glyphs = append(glyphs, positionedGlyph{
			Face:          face,
			GID:           gid,
			X:             x,
			XOffset:       xOff,
			YOffset:       yOff,
			Advance:       adv,
			Rune:          it.r,
			Cluster:       it.cluster,
			ColorLayers:   colorLayers,
			BitmapData:    bmpData,
			BitmapFormat:  bmpFmt,
			BitmapMetrics: bmpMetrics,
		})
		curIdx := len(glyphs) - 1
		lastPrevIdx = curIdx
		if !isMark {
			lastBaseIdx = curIdx
			lastBaseMarkCount = 0
		}
		x += adv
	}
	if rtl {
		return reverseRTLGlyphClusters(glyphs)
	}
	return glyphs, x
}

// measureText 计算指定字族、样式与字号下文本字符串的总排版宽度（单位pt）
// 入参: family 字体族名, bold 是否粗体, italic 是否斜体, sizePt 字号pt, text 待测量文本
// 返回: float64 文本总排版宽度pt
func (c *fontCatalog) measureText(family string, bold, italic bool, sizePt float64, text string) float64 {
	_, totalW := c.measureRunes(family, bold, italic, sizePt, text)
	return totalW
}

// lineMetrics 严格按OS/2 USE_TYPO_METRICS标志返回精确单倍行距上升高度、下降深度与行间距（单位pt）
// 入参: family 字体族名, bold 是否粗体, italic 是否斜体, sizePt 字号pt
// 返回: float64 上升高度pt, float64 下降深度pt, float64 行间距pt
func (c *fontCatalog) lineMetrics(family string, bold, italic bool, sizePt float64) (ascent, descent, lineGap float64) {
	if sizePt <= 0 || math.IsNaN(sizePt) || math.IsInf(sizePt, 0) {
		return 0, 0, 0
	}
	face := c.resolveFace(family, bold, italic)
	if face == nil {
		return sizePt * 0.85, sizePt * 0.20, sizePt * 0.15
	}
	var asc, desc, gap float64
	if face.UseTypoMetrics() {
		asc = face.TypoAscent()
		desc = -face.TypoDescent()
		gap = face.TypoLineGap()
		if asc <= 0 && desc <= 0 {
			asc = face.Ascent()
			desc = math.Abs(face.Descent())
		}
	} else {
		asc = face.WinAscent()
		desc = face.WinDescent()
		if asc <= 0 && desc <= 0 {
			asc = face.Ascent()
			desc = math.Abs(face.Descent())
		}
		gap = 0
	}
	if asc <= 0 || math.IsNaN(asc) || math.IsInf(asc, 0) {
		asc = 800
	}
	if desc < 0 || math.IsNaN(desc) || math.IsInf(desc, 0) {
		desc = 0
	}
	if gap < 0 || math.IsNaN(gap) || math.IsInf(gap, 0) {
		gap = 0
	}
	scale := sizePt / 1000.0
	return asc * scale, desc * scale, gap * scale
}

// glyphOutline 并发安全地查询并缓存字体面单字形的1-EM空间矢量轮廓路径
// 入参: face 目标字体面, gid 字形编号
// 返回: gfxgo.Path 1-EM矢量轮廓路径, bool 是否存在有效轮廓
func (c *fontCatalog) glyphOutline(face *basefont.Face, gid uint16) (gfxgo.Path, bool) {
	if face == nil {
		return gfxgo.Path{}, false
	}
	key := outlineCacheKey{face: face, gid: gid}
	if c != nil {
		c.mu.RLock()
		if cached, ok := c.outlineCache[key]; ok {
			c.mu.RUnlock()
			return cached.path, cached.ok
		}
		c.mu.RUnlock()
	}
	path, ok, err := face.Outline(gid)
	if err != nil {
		ok = false
		path = gfxgo.Path{}
	}
	if c != nil {
		c.mu.Lock()
		c.outlineCache[key] = cachedGlyphOutline{path: path, ok: ok}
		c.mu.Unlock()
	}
	return path, ok
}
