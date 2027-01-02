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
	"hash/maphash"
	"io/fs"
	"math"
	"strings"
	"sync"
	"sync/atomic"
	"unicode"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
	basefont "github.com/xiaoqidun/ooxgo/internal/base/font"
)

// EOT内嵌字体格式魔数、版本、合成粗斜体补偿比例及目录缓存上限常量
const (
	eotMagicNumber                   = 0x504C
	eotVersion1                      = 0x00010000
	eotVersion201                    = 0x00020001
	eotVersion202                    = 0x00020002
	fontSyntheticBoldAdvanceRatio    = 0.032
	fontSyntheticItalicOverhangRatio = 0.15
	fontCatalogMaxParsedFaces        = 128
	fontCatalogMaxResolveEntries     = 2048
	fontCatalogMaxRuneEntries        = 32768
	fontCatalogMaxVarFaceEntries     = 1024
	fontCatalogMaxLineMetricsEntries = 2048
	fontCatalogMaxStyleEntries       = 2048
	fontCatalogMaxWarnedEntries      = 1024
	fontCatalogExternalResolverBytes = 64 << 20
	blobExactCompareMaxBytes         = 64 << 10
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

// OpenType复杂脚本逐字形特征位掩码与阿拉伯语连接分类常量
const (
	otMaskIsol uint32 = 1 << iota
	otMaskInit
	otMaskMedi
	otMaskFina
	otMaskMed2
	otMaskFin2
	otMaskFin3
	otMaskStch
	otMaskJalt
	otMaskRphf
	otMaskRkrf
	otMaskPref
	otMaskBlwf
	otMaskAbvf
	otMaskHalf
	otMaskPstf
	otMaskVatu
	otMaskCjct
	otMaskCfar
	arabJoinU uint8 = 0
	arabJoinR uint8 = 1
	arabJoinD uint8 = 2
	arabJoinC uint8 = 3
	arabJoinT uint8 = 4
)

// 样式桶无指针uint64字形位布局与字体面预计算OT标志常量
const (
	packedGlyphGIDMask     uint64 = 0xFFFF
	packedGlyphFaceShift          = 16
	packedGlyphFaceMask    uint64 = 0xFFF
	packedGlyphMaxFaceIdx         = 0xFFF
	packedGlyphValid       uint64 = 1 << 28
	packedGlyphIsMark      uint64 = 1 << 29
	packedGlyphHasColor    uint64 = 1 << 30
	packedGlyphPlainOTSafe uint64 = 1 << 31
	packedGlyphAdvShift           = 32
	faceFlagBold           uint16 = 1 << 0
	faceFlagItalic         uint16 = 1 << 1
	faceFlagHasColor       uint16 = 1 << 2
	faceFlagPlainDFLTGSUB  uint16 = 1 << 3
	faceFlagPlainLatnGSUB  uint16 = 1 << 4
	faceFlagPlainHaniGSUB  uint16 = 1 << 5
	faceFlagPlainDFLTGPOS  uint16 = 1 << 6
	faceFlagPlainLatnGPOS  uint16 = 1 << 7
	faceFlagPlainHaniGPOS  uint16 = 1 << 8
)

// officeFontAliases 保存Office度量等价字体与中英字体族名双向映射表
var officeFontAliases = map[string][]string{
	"calibri":               {"Calibri", "Carlito", "DengXian", "Microsoft YaHei", "Liberation Sans", "DejaVu Sans", "Noto Sans", "Arial"},
	"calibrilight":          {"Calibri Light", "Calibri", "Carlito", "DengXian", "Microsoft YaHei", "Liberation Sans", "Noto Sans"},
	"carlito":               {"Carlito", "Calibri", "Liberation Sans", "DejaVu Sans", "Noto Sans", "Arial"},
	"aptos":                 {"Aptos", "Calibri", "Carlito", "DengXian", "Liberation Sans", "Noto Sans", "Arial"},
	"aptosdisplay":          {"Aptos Display", "Aptos", "Calibri Light", "Calibri", "Carlito", "Liberation Sans", "Arial"},
	"aptosnarrow":           {"Aptos Narrow", "Aptos", "Arial Narrow", "Calibri", "Liberation Sans"},
	"aptosserif":            {"Aptos Serif", "Cambria", "Caladea", "Georgia", "Times New Roman", "Liberation Serif", "Noto Serif"},
	"aptosmono":             {"Aptos Mono", "Consolas", "Courier New", "Liberation Mono", "DejaVu Sans Mono", "Noto Sans Mono"},
	"cambria":               {"Cambria", "Caladea", "SimSun", "Liberation Serif", "DejaVu Serif", "Noto Serif", "Times New Roman"},
	"caladea":               {"Caladea", "Cambria", "Liberation Serif", "DejaVu Serif", "Noto Serif", "Times New Roman"},
	"segoeui":               {"Segoe UI", "Segoe UI Variable", "Calibri", "Arial", "Liberation Sans", "DejaVu Sans", "Noto Sans"},
	"segoeuivariable":       {"Segoe UI Variable", "Segoe UI", "Calibri", "Arial", "Liberation Sans", "Noto Sans"},
	"bahnschrift":           {"Bahnschrift", "Segoe UI", "Arial", "Liberation Sans", "Noto Sans"},
	"segoeuilight":          {"Segoe UI Light", "Segoe UI", "Calibri Light", "Arial", "Liberation Sans"},
	"segoeuisemilight":      {"Segoe UI Semilight", "Segoe UI Light", "Segoe UI", "Calibri", "Liberation Sans"},
	"segoeuisemibold":       {"Segoe UI Semibold", "Segoe UI", "Calibri", "Arial", "Liberation Sans"},
	"segoeuibold":           {"Segoe UI Bold", "Segoe UI", "Calibri", "Arial", "Liberation Sans"},
	"segoeuiblack":          {"Segoe UI Black", "Segoe UI Bold", "Segoe UI", "Arial Black", "Liberation Sans"},
	"arial":                 {"Arial", "Liberation Sans", "Nimbus Sans", "FreeSans", "Helvetica", "DejaVu Sans", "Noto Sans"},
	"helvetica":             {"Helvetica", "Arial", "Liberation Sans", "Nimbus Sans", "FreeSans", "DejaVu Sans", "Noto Sans"},
	"liberationsans":        {"Liberation Sans", "Arial", "Helvetica", "Nimbus Sans", "FreeSans", "DejaVu Sans", "Noto Sans"},
	"nimbussans":            {"Nimbus Sans", "Liberation Sans", "Helvetica", "Arial", "FreeSans", "DejaVu Sans"},
	"freesans":              {"FreeSans", "Liberation Sans", "Nimbus Sans", "Arial", "DejaVu Sans", "Noto Sans"},
	"dejavusans":            {"DejaVu Sans", "Liberation Sans", "Noto Sans", "Arial", "Helvetica"},
	"notosans":              {"Noto Sans", "Liberation Sans", "DejaVu Sans", "Arial", "Helvetica"},
	"verdana":               {"Verdana", "DejaVu Sans", "Liberation Sans", "Noto Sans", "Arial"},
	"tahoma":                {"Tahoma", "DejaVu Sans", "Liberation Sans", "Noto Sans", "Arial"},
	"trebuchetms":           {"Trebuchet MS", "Liberation Sans", "DejaVu Sans", "Noto Sans", "Arial"},
	"timesnewroman":         {"Times New Roman", "Liberation Serif", "Nimbus Roman", "FreeSerif", "Times", "DejaVu Serif", "Noto Serif"},
	"times":                 {"Times", "Times New Roman", "Liberation Serif", "Nimbus Roman", "FreeSerif", "DejaVu Serif", "Noto Serif"},
	"georgia":               {"Georgia", "Gelasio", "Caladea", "Liberation Serif", "DejaVu Serif", "Noto Serif", "Times New Roman"},
	"liberationserif":       {"Liberation Serif", "Times New Roman", "Nimbus Roman", "FreeSerif", "DejaVu Serif", "Noto Serif"},
	"nimbusroman":           {"Nimbus Roman", "Liberation Serif", "Times New Roman", "FreeSerif", "DejaVu Serif"},
	"freeserif":             {"FreeSerif", "Liberation Serif", "Nimbus Roman", "Times New Roman", "DejaVu Serif", "Noto Serif"},
	"dejavuserif":           {"DejaVu Serif", "Liberation Serif", "Noto Serif", "Times New Roman"},
	"notoserif":             {"Noto Serif", "Liberation Serif", "DejaVu Serif", "Times New Roman"},
	"consolas":              {"Consolas", "Courier New", "Liberation Mono", "DejaVu Sans Mono", "Noto Sans Mono", "FreeMono"},
	"couriernew":            {"Courier New", "Consolas", "Liberation Mono", "Nimbus Mono PS", "FreeMono", "DejaVu Sans Mono", "Noto Sans Mono"},
	"courier":               {"Courier", "Courier New", "Liberation Mono", "Nimbus Mono PS", "FreeMono", "DejaVu Sans Mono"},
	"liberationmono":        {"Liberation Mono", "Courier New", "Nimbus Mono PS", "FreeMono", "DejaVu Sans Mono", "Noto Sans Mono"},
	"nimbusmonops":          {"Nimbus Mono PS", "Liberation Mono", "Courier New", "FreeMono", "DejaVu Sans Mono"},
	"freemono":              {"FreeMono", "Liberation Mono", "Nimbus Mono PS", "Courier New", "DejaVu Sans Mono"},
	"dejavusansmono":        {"DejaVu Sans Mono", "Liberation Mono", "Noto Sans Mono", "Consolas", "Courier New"},
	"notosansmono":          {"Noto Sans Mono", "Liberation Mono", "DejaVu Sans Mono", "Consolas", "Courier New"},
	"宋体":                    {"宋体", "SimSun", "NSimSun", "新宋体", "华文宋体", "STSong", "Noto Serif CJK SC", "AR PL UMing CN", "FandolSong"},
	"simsun":                {"SimSun", "宋体", "NSimSun", "新宋体", "STSong", "华文宋体", "Noto Serif CJK SC", "AR PL UMing CN", "FandolSong"},
	"新宋体":                   {"新宋体", "NSimSun", "SimSun", "宋体", "STSong", "AR PL UMing CN", "FandolSong"},
	"nsimsun":               {"NSimSun", "新宋体", "SimSun", "宋体", "STSong", "AR PL UMing CN", "FandolSong"},
	"arplumingcn":           {"AR PL UMing CN", "FandolSong", "Noto Serif CJK SC", "SimSun", "宋体", "STSong"},
	"fandolsong":            {"FandolSong", "AR PL UMing CN", "Noto Serif CJK SC", "SimSun", "宋体", "STSong"},
	"仿宋":                    {"仿宋", "FangSong", "SimFang", "仿宋_GB2312", "FangSong_GB2312", "华文仿宋", "STFangsong", "FandolFang", "AR PL UMing CN"},
	"fangsong":              {"FangSong", "仿宋", "SimFang", "仿宋_GB2312", "FangSong_GB2312", "STFangsong", "华文仿宋", "FandolFang", "AR PL UMing CN"},
	"仿宋gb2312":              {"仿宋_GB2312", "FangSong_GB2312", "FangSong", "SimFang", "仿宋", "华文仿宋", "STFangsong", "FandolFang", "AR PL UMing CN"},
	"fangsonggb2312":        {"FangSong_GB2312", "仿宋_GB2312", "FangSong", "SimFang", "仿宋", "STFangsong", "华文仿宋", "FandolFang", "AR PL UMing CN"},
	"simfang":               {"SimFang", "FangSong", "仿宋", "仿宋_GB2312", "STFangsong", "FandolFang", "AR PL UMing CN"},
	"fandolfang":            {"FandolFang", "FangSong", "仿宋", "STFangsong", "AR PL UMing CN", "SimSun"},
	"楷体":                    {"楷体", "KaiTi", "SimKai", "楷体_GB2312", "KaiTi_GB2312", "华文楷体", "STKaiti", "AR PL UKai CN", "FandolKai"},
	"kaiti":                 {"KaiTi", "楷体", "SimKai", "楷体_GB2312", "KaiTi_GB2312", "STKaiti", "华文楷体", "AR PL UKai CN", "FandolKai"},
	"楷体gb2312":              {"楷体_GB2312", "KaiTi_GB2312", "KaiTi", "SimKai", "楷体", "华文楷体", "STKaiti", "AR PL UKai CN", "FandolKai"},
	"kaitigb2312":           {"KaiTi_GB2312", "楷体_GB2312", "KaiTi", "SimKai", "楷体", "STKaiti", "华文楷体", "AR PL UKai CN", "FandolKai"},
	"simkai":                {"SimKai", "KaiTi", "楷体", "楷体_GB2312", "STKaiti", "AR PL UKai CN", "FandolKai"},
	"arplukaicn":            {"AR PL UKai CN", "FandolKai", "KaiTi", "楷体", "STKaiti"},
	"fandolkai":             {"FandolKai", "AR PL UKai CN", "KaiTi", "楷体", "STKaiti"},
	"黑体":                    {"黑体", "SimHei", "华文黑体", "STHeiti", "Microsoft YaHei", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei"},
	"simhei":                {"SimHei", "黑体", "STHeiti", "华文黑体", "Microsoft YaHei", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei"},
	"wenquanyimicrohei":     {"WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "Noto Sans CJK SC", "FandolHei", "Microsoft YaHei", "SimHei"},
	"wenquanyizenhei":       {"WenQuanYi Zen Hei", "WenQuanYi Micro Hei", "Noto Sans CJK SC", "FandolHei", "Microsoft YaHei", "SimHei"},
	"fandolhei":             {"FandolHei", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "Noto Sans CJK SC", "SimHei", "Microsoft YaHei"},
	"微软雅黑":                  {"微软雅黑", "Microsoft YaHei", "Microsoft YaHei UI", "PingFang SC", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei", "SimHei"},
	"microsoftyahei":        {"Microsoft YaHei", "微软雅黑", "Microsoft YaHei UI", "PingFang SC", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei", "SimHei"},
	"微软雅黑light":             {"微软雅黑 Light", "Microsoft YaHei Light", "Microsoft YaHei UI Light", "微软雅黑", "Microsoft YaHei", "等线 Light", "WenQuanYi Micro Hei"},
	"microsoftyaheilight":   {"Microsoft YaHei Light", "微软雅黑 Light", "Microsoft YaHei UI Light", "Microsoft YaHei", "微软雅黑", "DengXian Light", "WenQuanYi Micro Hei"},
	"microsoftyaheiui":      {"Microsoft YaHei UI", "Microsoft YaHei", "微软雅黑", "PingFang SC", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei"},
	"microsoftyaheiuilight": {"Microsoft YaHei UI Light", "Microsoft YaHei Light", "微软雅黑 Light", "Microsoft YaHei UI", "Microsoft YaHei", "WenQuanYi Micro Hei"},
	"等线":                    {"等线", "DengXian", "Microsoft YaHei", "SimHei", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei"},
	"dengxian":              {"DengXian", "等线", "Microsoft YaHei", "SimHei", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei"},
	"等线light":               {"等线 Light", "DengXian Light", "DengXian", "等线", "Microsoft YaHei", "WenQuanYi Micro Hei"},
	"dengxianlight":         {"DengXian Light", "等线 Light", "DengXian", "等线", "Microsoft YaHei", "WenQuanYi Micro Hei"},
	"方正小标宋简体":               {"方正小标宋简体", "FZXiaoBiaoSong-B05S", "方正小标宋_GBK", "小标宋", "SimSun", "宋体", "STSong", "FandolSong", "AR PL UMing CN"},
	"方正小标宋gbk":              {"方正小标宋_GBK", "方正小标宋简体", "FZXiaoBiaoSong-B05S", "小标宋", "SimSun", "宋体", "STSong", "FandolSong", "AR PL UMing CN"},
	"小标宋":                   {"方正小标宋简体", "FZXiaoBiaoSong-B05S", "小标宋", "SimSun", "宋体", "STSong", "FandolSong", "AR PL UMing CN"},
	"fzxiaobiaosongb05s":    {"FZXiaoBiaoSong-B05S", "方正小标宋简体", "小标宋", "SimSun", "宋体", "STSong", "FandolSong", "AR PL UMing CN"},
	"华文宋体":                  {"华文宋体", "STSong", "SimSun", "宋体", "Noto Serif CJK SC", "AR PL UMing CN", "FandolSong"},
	"stsong":                {"STSong", "华文宋体", "SimSun", "宋体", "Noto Serif CJK SC", "AR PL UMing CN", "FandolSong"},
	"华文仿宋":                  {"华文仿宋", "STFangsong", "FangSong", "仿宋", "SimFang", "FandolFang", "AR PL UMing CN"},
	"stfangsong":            {"STFangsong", "华文仿宋", "FangSong", "仿宋", "SimFang", "FandolFang", "AR PL UMing CN"},
	"华文楷体":                  {"华文楷体", "STKaiti", "KaiTi", "楷体", "SimKai", "AR PL UKai CN", "FandolKai"},
	"stkaiti":               {"STKaiti", "华文楷体", "KaiTi", "楷体", "SimKai", "AR PL UKai CN", "FandolKai"},
	"华文中宋":                  {"华文中宋", "STZhongsong", "STSong", "华文宋体", "SimSun", "宋体", "Noto Serif CJK SC", "AR PL UMing CN", "FandolSong"},
	"stzhongsong":           {"STZhongsong", "华文中宋", "STSong", "华文宋体", "SimSun", "宋体", "Noto Serif CJK SC", "AR PL UMing CN", "FandolSong"},
	"华文黑体":                  {"华文黑体", "STHeiti", "SimHei", "黑体", "Microsoft YaHei", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei"},
	"stheiti":               {"STHeiti", "华文黑体", "SimHei", "黑体", "Microsoft YaHei", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei"},
	"隶书":                    {"隶书", "LiSu", "华文隶书", "STLiti", "KaiTi", "SimSun", "AR PL UKai CN", "FandolKai"},
	"lisu":                  {"LiSu", "隶书", "STLiti", "华文隶书", "KaiTi", "SimSun", "AR PL UKai CN", "FandolKai"},
	"幼圆":                    {"幼圆", "YouYuan", "STYuanti", "Microsoft YaHei", "SimHei", "WenQuanYi Micro Hei"},
	"youyuan":               {"YouYuan", "幼圆", "STYuanti", "Microsoft YaHei", "SimHei", "WenQuanYi Micro Hei"},
	"思源黑体":                  {"思源黑体", "Source Han Sans SC", "Source Han Sans CN", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei", "Microsoft YaHei", "微软雅黑", "SimHei"},
	"sourcehansanssc":       {"Source Han Sans SC", "思源黑体", "Source Han Sans CN", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei", "Microsoft YaHei", "微软雅黑", "SimHei"},
	"sourcehansanscn":       {"Source Han Sans CN", "Source Han Sans SC", "思源黑体", "Noto Sans CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei", "Microsoft YaHei", "SimHei"},
	"notosanscjksc":         {"Noto Sans CJK SC", "Source Han Sans SC", "思源黑体", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "FandolHei", "Microsoft YaHei", "微软雅黑", "SimHei"},
	"思源宋体":                  {"思源宋体", "Source Han Serif SC", "Source Han Serif CN", "Noto Serif CJK SC", "AR PL UMing CN", "FandolSong", "SimSun", "宋体", "STSong"},
	"sourcehanserifsc":      {"Source Han Serif SC", "思源宋体", "Source Han Serif CN", "Noto Serif CJK SC", "AR PL UMing CN", "FandolSong", "SimSun", "宋体", "STSong"},
	"sourcehanserifcn":      {"Source Han Serif CN", "Source Han Serif SC", "思源宋体", "Noto Serif CJK SC", "AR PL UMing CN", "FandolSong", "SimSun", "宋体", "STSong"},
	"notoserifcjksc":        {"Noto Serif CJK SC", "Source Han Serif SC", "思源宋体", "AR PL UMing CN", "FandolSong", "SimSun", "宋体", "STSong"},
	"微軟正黑體":                 {"微軟正黑體", "Microsoft JhengHei", "Microsoft JhengHei UI", "PingFang TC", "Noto Sans CJK TC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "Microsoft YaHei"},
	"微软正黑体":                 {"微軟正黑體", "Microsoft JhengHei", "Microsoft JhengHei UI", "PingFang TC", "Noto Sans CJK TC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "Microsoft YaHei"},
	"microsoftjhenghei":     {"Microsoft JhengHei", "微軟正黑體", "Microsoft JhengHei UI", "PingFang TC", "Noto Sans CJK TC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "Microsoft YaHei"},
	"microsoftjhengheiui":   {"Microsoft JhengHei UI", "Microsoft JhengHei", "微軟正黑體", "PingFang TC", "Noto Sans CJK TC", "WenQuanYi Micro Hei"},
	"新細明體":                  {"新細明體", "PMingLiU", "細明體", "MingLiU", "Noto Serif CJK TC", "AR PL UMing CN", "FandolSong", "SimSun"},
	"新细明体":                  {"新細明體", "PMingLiU", "細明體", "MingLiU", "Noto Serif CJK TC", "AR PL UMing CN", "FandolSong", "SimSun"},
	"pmingliu":              {"PMingLiU", "新細明體", "MingLiU", "細明體", "Noto Serif CJK TC", "AR PL UMing CN", "FandolSong", "SimSun"},
	"細明體":                   {"細明體", "MingLiU", "PMingLiU", "新細明體", "Noto Serif CJK TC", "AR PL UMing CN", "FandolSong", "SimSun"},
	"细明体":                   {"細明體", "MingLiU", "PMingLiU", "新細明體", "Noto Serif CJK TC", "AR PL UMing CN", "FandolSong", "SimSun"},
	"mingliu":               {"MingLiU", "細明體", "PMingLiU", "新細明體", "Noto Serif CJK TC", "AR PL UMing CN", "FandolSong", "SimSun"},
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
	"WenQuanYi Micro Hei",
	"WenQuanYi Zen Hei",
	"AR PL UMing CN",
	"AR PL UKai CN",
	"FandolSong",
	"FandolHei",
	"FandolKai",
	"FandolFang",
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
	"Noto Sans",
	"Nimbus Sans",
	"FreeSans",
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

// laoFallbackFamilies 保存老挝语优先回退字体族列表
var laoFallbackFamilies = []string{
	"Leelawadee UI",
	"DokChampa",
	"Lao UI",
	"Noto Sans Lao",
	"Noto Serif Lao",
	"Lao MN",
	"Lao Sangam MN",
	"Phetsarath OT",
	"Saysettha OT",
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

// bengaliFallbackFamilies 保存孟加拉文优先回退字体族列表
var bengaliFallbackFamilies = []string{
	"Nirmala UI",
	"Vrinda",
	"Shonar Bangla",
	"Noto Sans Bengali",
	"Kohinoor Bangla",
	"DejaVu Sans",
}

// tamilFallbackFamilies 保存泰米尔文优先回退字体族列表
var tamilFallbackFamilies = []string{
	"Nirmala UI",
	"Latha",
	"Vijaya",
	"Noto Sans Tamil",
	"Tamil Sangam MN",
	"DejaVu Sans",
}

// oriyaFallbackFamilies 保存奥里亚文优先回退字体族列表
var oriyaFallbackFamilies = []string{
	"Nirmala UI",
	"Kalinga",
	"Noto Sans Oriya",
	"Oriya MN",
	"Oriya Sangam MN",
	"DejaVu Sans",
}

// malayalamFallbackFamilies 保存马拉雅拉姆文优先回退字体族列表
var malayalamFallbackFamilies = []string{
	"Nirmala UI",
	"Kartika",
	"Noto Sans Malayalam",
	"Malayalam MN",
	"Malayalam Sangam MN",
	"DejaVu Sans",
}

// myanmarFallbackFamilies 保存缅甸文优先回退字体族列表
var myanmarFallbackFamilies = []string{
	"Myanmar Text",
	"Padauk",
	"Noto Sans Myanmar",
	"Myanmar MN",
	"DejaVu Sans",
}

// khmerFallbackFamilies 保存高棉文优先回退字体族列表
var khmerFallbackFamilies = []string{
	"Leelawadee UI",
	"DaunPenh",
	"Khmer UI",
	"Noto Sans Khmer",
	"Khmer Sangam MN",
	"DejaVu Sans",
}

// tibetanFallbackFamilies 保存藏文优先回退字体族列表
var tibetanFallbackFamilies = []string{
	"Microsoft Himalaya",
	"Noto Serif Tibetan",
	"Kailasa",
	"DejaVu Sans",
}

// gujaratiFallbackFamilies 保存古吉拉特文优先回退字体族列表
var gujaratiFallbackFamilies = []string{
	"Nirmala UI",
	"Shruti",
	"Noto Sans Gujarati",
	"Gujarati Sangam MN",
	"DejaVu Sans",
}

// gurmukhiFallbackFamilies 保存果鲁穆奇文优先回退字体族列表
var gurmukhiFallbackFamilies = []string{
	"Nirmala UI",
	"Raavi",
	"Noto Sans Gurmukhi",
	"Gurmukhi Sangam MN",
	"DejaVu Sans",
}

// teluguFallbackFamilies 保存泰卢固文优先回退字体族列表
var teluguFallbackFamilies = []string{
	"Nirmala UI",
	"Gautami",
	"Vani",
	"Noto Sans Telugu",
	"Telugu Sangam MN",
	"DejaVu Sans",
}

// kannadaFallbackFamilies 保存卡纳达文优先回退字体族列表
var kannadaFallbackFamilies = []string{
	"Nirmala UI",
	"Tunga",
	"Noto Sans Kannada",
	"Kannada Sangam MN",
	"DejaVu Sans",
}

// sinhalaFallbackFamilies 保存僧伽罗文优先回退字体族列表
var sinhalaFallbackFamilies = []string{
	"Nirmala UI",
	"Iskoola Pota",
	"Noto Sans Sinhala",
	"Sinhala Sangam MN",
	"DejaVu Sans",
}

// mongolianFallbackFamilies 保存传统蒙古文优先回退字体族列表
var mongolianFallbackFamilies = []string{
	"Mongolian Baiti",
	"Noto Sans Mongolian",
	"DejaVu Sans",
}

// mathFallbackFamilies 保存数学运算符与符号优先回退字体族列表
var mathFallbackFamilies = []string{
	"Cambria Math",
	"Segoe UI Symbol",
	"STIX Two Math",
	"Latin Modern Math",
	"DejaVu Sans",
	"Arial Unicode MS",
	"SimSun",
}

// boxDrawingFallbackFamilies 保存制表框线与方块元素优先回退字体族列表
var boxDrawingFallbackFamilies = []string{
	"Consolas",
	"SimSun",
	"NSimSun",
	"Courier New",
	"Segoe UI Symbol",
	"DejaVu Sans Mono",
	"DejaVu Sans",
}

// enclosedFallbackFamilies 保存带圈序号与括号字母优先回退字体族列表
var enclosedFallbackFamilies = []string{
	"SimSun",
	"Microsoft YaHei",
	"Segoe UI Symbol",
	"Arial Unicode MS",
	"MS Gothic",
	"DejaVu Sans",
}

// greekCyrillicFallbackFamilies 保存希腊与西里尔字母优先回退字体族列表
var greekCyrillicFallbackFamilies = []string{
	"Times New Roman",
	"Arial",
	"Calibri",
	"Segoe UI",
	"Cambria",
	"Liberation Sans",
	"DejaVu Sans",
}

// japaneseFallbackFamilies 保存日文平假名与片假名优先回退字体族列表
var japaneseFallbackFamilies = []string{
	"Yu Gothic",
	"Meiryo",
	"MS Gothic",
	"MS Mincho",
	"Hiragino Sans",
	"Noto Sans CJK JP",
	"Microsoft YaHei",
	"SimSun",
}

// koreanFallbackFamilies 保存韩文谚文音节与字母优先回退字体族列表
var koreanFallbackFamilies = []string{
	"Malgun Gothic",
	"Gulim",
	"Batang",
	"Apple SD Gothic Neo",
	"Noto Sans CJK KR",
	"Microsoft YaHei",
	"SimSun",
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

// asciiWidthSimSun 保存宋体/仿宋/楷体在1000-EM空间中的95个半角等宽ASCII步进宽度表
var asciiWidthSimSun = [95]uint16{
	500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500,
	500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500,
	500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500,
	500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500,
	500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500,
	500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500, 500,
}

// asciiWidthCambria 保存Cambria在1000-EM空间中的95个ASCII字符(0x20..0x7E)精确步进宽度表
var asciiWidthCambria = [95]uint16{
	220, 286, 393, 619, 506, 890, 688, 237, 382, 382, 427, 554, 205, 332, 205, 490,
	554, 554, 554, 554, 554, 554, 554, 554, 554, 554, 264, 264, 554, 554, 554, 422,
	885, 623, 611, 563, 662, 575, 537, 611, 687, 324, 307, 629, 537, 815, 681, 653,
	568, 653, 621, 496, 593, 648, 604, 921, 571, 570, 538, 350, 490, 350, 554, 371,
	285, 488, 547, 441, 555, 488, 303, 494, 552, 278, 266, 524, 271, 832, 558, 531,
	556, 547, 414, 430, 338, 552, 504, 774, 483, 504, 455, 387, 316, 387, 712,
}

// asciiWidthAptos 保存Aptos在1000-EM空间中的95个ASCII字符(0x20..0x7E)精确步进宽度表
var asciiWidthAptos = [95]uint16{
	203, 293, 370, 537, 534, 826, 643, 210, 293, 293, 457, 534, 286, 340, 286, 339,
	534, 534, 534, 534, 534, 534, 534, 534, 534, 534, 286, 286, 534, 534, 534, 501,
	895, 589, 604, 692, 686, 556, 524, 708, 707, 260, 331, 568, 500, 790, 706, 732,
	577, 732, 606, 566, 479, 681, 585, 892, 553, 540, 516, 294, 339, 294, 534, 460,
	552, 531, 561, 525, 561, 527, 301, 484, 551, 239, 239, 487, 260, 853, 551, 552,
	561, 561, 334, 486, 323, 559, 452, 721, 442, 452, 438, 294, 270, 294, 534,
}

// asciiWidthSegoeUI 保存Segoe UI在1000-EM空间中的95个ASCII字符(0x20..0x7E)精确步进宽度表
var asciiWidthSegoeUI = [95]uint16{
	274, 284, 392, 591, 539, 818, 800, 230, 302, 302, 417, 684, 217, 400, 217, 390,
	539, 539, 539, 539, 539, 539, 539, 539, 539, 539, 217, 217, 684, 684, 684, 448,
	955, 645, 573, 619, 701, 506, 488, 686, 710, 266, 357, 580, 471, 898, 748, 754,
	560, 754, 598, 531, 524, 687, 621, 934, 590, 553, 570, 302, 379, 302, 684, 415,
	268, 509, 588, 462, 589, 523, 313, 589, 566, 242, 242, 497, 242, 861, 566, 586,
	588, 589, 348, 424, 339, 566, 479, 723, 459, 484, 452, 302, 239, 302, 684,
}

// asciiWidthMicrosoftYaHei 保存Microsoft YaHei在1000-EM空间中的95个ASCII字符(0x20..0x7E)精确步进宽度表
var asciiWidthMicrosoftYaHei = [95]uint16{
	296, 313, 436, 638, 586, 890, 870, 256, 334, 334, 455, 742, 241, 433, 241, 427,
	586, 586, 586, 586, 586, 586, 586, 586, 586, 586, 241, 241, 742, 742, 742, 483,
	1031, 704, 627, 669, 762, 550, 531, 744, 773, 294, 396, 635, 513, 977, 813, 815,
	612, 815, 653, 577, 573, 747, 676, 1018, 645, 604, 620, 334, 416, 334, 742, 448,
	295, 553, 639, 501, 640, 567, 347, 640, 616, 266, 267, 544, 266, 937, 616, 636,
	639, 640, 382, 463, 373, 616, 525, 790, 507, 529, 492, 334, 269, 334, 742,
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
	"":                 "DengXian",
	"calibri":          "DengXian",
	"calibrilight":     "DengXian",
	"aptos":            "DengXian",
	"aptosdisplay":     "DengXian",
	"aptosnarrow":      "DengXian",
	"aptosmono":        "DengXian",
	"aptosserif":       "SimSun",
	"arial":            "DengXian",
	"helvetica":        "DengXian",
	"verdana":          "DengXian",
	"tahoma":           "DengXian",
	"trebuchetms":      "DengXian",
	"segoeui":          "DengXian",
	"segoeuilight":     "DengXian",
	"segoeuisemilight": "DengXian",
	"segoeuisemibold":  "DengXian",
	"segoeuibold":      "DengXian",
	"segoeuiblack":     "DengXian",
	"consolas":         "DengXian",
	"couriernew":       "DengXian",
	"courier":          "DengXian",
	"cambria":          "SimSun",
	"timesnewroman":    "SimSun",
	"times":            "SimSun",
	"georgia":          "SimSun",
}

// openTypeStylisticSetTags 定义OpenType ss01至ss20风格集标签查找表
var openTypeStylisticSetTags = [20]string{
	"ss01", "ss02", "ss03", "ss04", "ss05",
	"ss06", "ss07", "ss08", "ss09", "ss10",
	"ss11", "ss12", "ss13", "ss14", "ss15",
	"ss16", "ss17", "ss18", "ss19", "ss20",
}

// nextFontCatalogID 为每个fontCatalog实例分配全局唯一递增标识
var nextFontCatalogID atomic.Uint64

// blobHashSeed1至blobHashSeed4提供进程级随机双组128位maphash种子用于字体与图像高速查重及复核
var (
	blobHashSeed1 = maphash.MakeSeed()
	blobHashSeed2 = maphash.MakeSeed()
	blobHashSeed3 = maphash.MakeSeed()
	blobHashSeed4 = maphash.MakeSeed()
)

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

// bidiShapedRun 描述经统一UAX #9分向与OpenType字体级塑形后的视觉片段及其定位字形序列
type bidiShapedRun struct {
	Text   string
	RTL    bool
	Level  int
	Glyphs []positionedGlyph
	Width  float64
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

// FontQuery 描述外部自定义字体查找回调的查询条件，Weight为0时按Bold推断(700/400)
type FontQuery struct {
	Family string
	Weight int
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

// positionedGlyphColor 保存彩色字形（COLR/CBDT/sbix/SVG）的可选冷载荷以保持常规单色positionedGlyph紧凑
type positionedGlyphColor struct {
	ColorLayers   []basefont.ColorGlyphLayer
	BitmapData    []byte
	BitmapFormat  string
	BitmapMetrics SceneColorGlyphMetrics
}

// positionedGlyph 表示完成字符映射、连字、字偶距、附标定位与可选彩色信息提取后的单个字形结果
type positionedGlyph struct {
	Face    *basefont.Face
	Cluster string
	Color   *positionedGlyphColor
	X       float64
	XOffset float64
	YOffset float64
	Advance float64
	Rune    rune
	GID     uint16
}

// verticalGlyphMetrics 描述单个字形在竖排模式下的替换字形、竖直步进、标点模式与定位参数
type verticalGlyphMetrics struct {
	Face        *basefont.Face
	GID         uint16
	UsedVertSub bool
	Step        float64
	YOffset     float64
	PunctKind   vertPunctKind
	RotateLatin bool
	VOriginY    float64
	HasVOrigin  bool
	TSB         float64
	HasTSB      bool
	HorzAdvance float64
}

// scriptRun 表示按字符脚本拆分后的同字族连续文本片段
type scriptRun struct {
	Text   string
	Script string
	Family string
}

// fontStyleKey 标识规范化字体族名、字重与斜体组合键
type fontStyleKey struct {
	family string
	weight int
	italic bool
}

// fontRuneKey 标识字体族名、字重、斜体与单个Unicode码点的缓存键
type fontRuneKey struct {
	family string
	weight int
	italic bool
	r      rune
}

// blobHash128 保存双种子128位maphash指纹与字节长度
type blobHash128 struct {
	h1 uint64
	h2 uint64
	n  int
}

// blobVerify 保存缓存条目的内容复核凭据（小切片存独立副本精确比对，大切片存独立双种子128位复核摘要）
type blobVerify struct {
	raw   []byte
	alt   blobHash128
	exact bool
}

// fontBlobKey 按128位maphash指纹与TTC集合索引标识已解析字体面桶键
type fontBlobKey struct {
	hash  blobHash128
	index int
}

// fontBlobEntry 保存哈希桶内单个字体的内容复核凭据与已解析字体面
type fontBlobEntry struct {
	verify blobVerify
	face   *basefont.Face
}

// fontFaceSlot 保存无锁字面表中的字体面指针与预计算OpenType默认特性位掩码
type fontFaceSlot struct {
	face  *basefont.Face
	flags uint16
}

// sceneGlyphFontKey 标识共享只读SceneGlyphFont缓存键
type sceneGlyphFontKey struct {
	face   *basefont.Face
	family string
	weight int
}

// fontVarFaceKey 按基础字体面唯一ID、有效字重与斜体状态标识可变字体实例缓存键
type fontVarFaceKey struct {
	baseID uint64
	weight int
	italic bool
}

// resolvedGlyph 保存缺字回退解析后的有效字体面、字形编号与预缓存度量
type resolvedGlyph struct {
	face     *basefont.Face
	gid      uint16
	adv1000  float64
	isMark   bool
	hasColor bool
}

// fontBMPPage 为单个BMP 256码点页提供100%无指针noscan原子打包字形缓存
type fontBMPPage struct {
	slots [256]atomic.Uint64
}

// embeddedFontEntry 保存文档内嵌字体及其规范化族名、字重与粗斜体属性
type embeddedFontEntry struct {
	family   string
	norm     string
	infoNorm string
	typoNorm string
	weight   int
	bold     bool
	italic   bool
	face     *basefont.Face
}

// fontLineMetricsKey 按原始族名、字重与粗斜体标识1000-EM行度量缓存键
type fontLineMetricsKey struct {
	family string
	weight int
	bold   bool
	italic bool
}

// fontLineMetricsVal 保存归一化到1000-EM空间的上升高度、下降深度与外行距缓存值
type fontLineMetricsVal struct {
	asc1000  float64
	desc1000 float64
	gap1000  float64
}

// fontStyleBucket 为单个规范化字体样式提供无指针uint64打包ASCII与BMP 256-rune懒分页无锁快查缓存
type fontStyleBucket struct {
	ascii    [128]atomic.Uint64
	bmpPages [256]atomic.Pointer[fontBMPPage]
}

// resolvedFontStyle 缓存原始族名与样式解析后的规范化族名、有效字重粗斜体及无锁快查桶
type resolvedFontStyle struct {
	fam       string
	norm      string
	effWeight int
	effBold   bool
	effItalic bool
	bucket    *fontStyleBucket
}

// complexSyllableGlyph 保存Indic/USE音节状态机划分后的单字形角色、特征掩码、音节编号与原索引
type complexSyllableGlyph struct {
	origIdx     int
	r           rune
	gid         uint16
	syllable    uint16
	mask        uint32
	isReph      bool
	isPreVowel  bool
	isPreMedial bool
	isPreSub    bool
	isRobat     bool
	isKinzi     bool
	isModifier  bool
	isBase      bool
	isHalant    bool
	isNukta     bool
	isJoinCtrl  bool
	dupSource   bool
}

// resolvedFaceEntry 保存字体解析缓存结果及其是否经由替代回退路径命中
type resolvedFaceEntry struct {
	face     *basefont.Face
	fallback bool
}

// FontCache 提供可跨多次文档打开、渲染与元文件展开复用的并发安全共享字体缓存句柄
type FontCache struct {
	mu      sync.RWMutex
	opts    FontOptions
	catalog *fontCatalog
	closed  bool
}

// fontCatalog 提供并发安全的文档内嵌、用户回调、文件系统、目录与系统字体目录
type fontCatalog struct {
	id                uint64
	opts              FontOptions
	lookup            FontLookupFunc
	disableSystem     bool
	warning           WarningFunc
	fsResolver        *basefont.Resolver
	dirResolver       *basefont.Resolver
	resolver          *basefont.Resolver
	sharedBase        *fontCatalog
	faceSlots         atomic.Pointer[[]fontFaceSlot]
	mu                sync.RWMutex
	cacheGen          uint64
	embedded          map[fontStyleKey]*basefont.Face
	embeddedList      []embeddedFontEntry
	parsedByHash      map[fontBlobKey][]fontBlobEntry
	faceSlotIndex     map[*basefont.Face]uint16
	glyphFontCache    map[sceneGlyphFontKey]*SceneGlyphFont
	resolveCache      map[fontStyleKey]resolvedFaceEntry
	runeCache         map[fontRuneKey]resolvedGlyph
	styleBuckets      map[fontStyleKey]*fontStyleBucket
	varFaceCache      map[fontVarFaceKey]*basefont.Face
	varFaceCoordCache map[string]*basefont.Face
	lineMetricsCache  map[fontLineMetricsKey]fontLineMetricsVal
	styleCache        map[fontLineMetricsKey]resolvedFontStyle
	warnedFallback    map[string]bool
}

// hashBlob128 计算字节切片的128位双maphash摘要
// 入参: data 待计算摘要的字节切片
// 返回: blobHash128 128位摘要与长度
func hashBlob128(data []byte) blobHash128 {
	return blobHash128{
		h1: maphash.Bytes(blobHashSeed1, data),
		h2: maphash.Bytes(blobHashSeed2, data),
		n:  len(data),
	}
}

// hashBlob128Alt 使用第二组独立随机种子计算字节切片的128位maphash复核摘要
// 入参: data 待计算摘要的字节切片
// 返回: blobHash128 128位复核摘要与长度
func hashBlob128Alt(data []byte) blobHash128 {
	return blobHash128{
		h1: maphash.Bytes(blobHashSeed3, data),
		h2: maphash.Bytes(blobHashSeed4, data),
		n:  len(data),
	}
}

// makeBlobVerify 构造不强引用外部可变缓冲的缓存内容复核凭据
// 入参: data 原始字节切片
// 返回: blobVerify 内容复核凭据
func makeBlobVerify(data []byte) blobVerify {
	if len(data) <= blobExactCompareMaxBytes {
		return blobVerify{raw: bytes.Clone(data), exact: true}
	}
	return blobVerify{alt: hashBlob128Alt(data)}
}

// blobVerifyMatches 校验目标字节切片是否与缓存内容复核凭据完全匹配
// 入参: v 缓存内容复核凭据, data 待校验字节切片
// 返回: bool 内容是否一致
func blobVerifyMatches(v blobVerify, data []byte) bool {
	if v.exact {
		return bytes.Equal(v.raw, data)
	}
	return len(data) > blobExactCompareMaxBytes && v.alt == hashBlob128Alt(data)
}

// computeFaceDefaultOTFlags 预计算字体面物理粗斜体、彩色表及默认语言下常见脚本GSUB/GPOS活性位掩码
// 入参: face 目标字体面
// 返回: uint16 预计算标志位掩码
func computeFaceDefaultOTFlags(face *basefont.Face) uint16 {
	if face == nil {
		return 0
	}
	var fl uint16
	if face.Info.Bold || basefont.EffectiveWeight(face.Info.Weight, face.Info.Bold) >= 600 {
		fl |= faceFlagBold
	}
	if face.Info.Italic {
		fl |= faceFlagItalic
	}
	if face.HasColorTable() {
		fl |= faceFlagHasColor
	}
	if face.HasActiveGSUBForLang("DFLT", "", "ccmp", "rlig") {
		fl |= faceFlagPlainDFLTGSUB
	}
	if face.HasActiveGSUBForLang("latn", "", "ccmp", "rlig", "calt") {
		fl |= faceFlagPlainLatnGSUB
	}
	if face.HasActiveGSUBForLang("hani", "", "ccmp", "rlig") {
		fl |= faceFlagPlainHaniGSUB
	}
	if face.HasActiveGPOSForPlainLang("DFLT", "", false, false, false) {
		fl |= faceFlagPlainDFLTGPOS
	}
	if face.HasActiveGPOSForPlainLang("latn", "", false, false, false) {
		fl |= faceFlagPlainLatnGPOS
	}
	if face.HasActiveGPOSForPlainLang("hani", "", false, false, false) {
		fl |= faceFlagPlainHaniGPOS
	}
	return fl
}

// isPlainFastGlyphRune 判断码点是否允许参与零栈帧纯宽度快路（排除控制符、变体选择符、Emoji、复杂脚本、组合附标与压缩标点）
// 入参: r 目标Unicode码点
// 返回: bool 是否允许参与纯宽度快路
func isPlainFastGlyphRune(r rune) bool {
	if r < 0 || r > 0xFFFF {
		return false
	}
	if r < 0x80 {
		return r != '\r' && r != '\n' && r != 0
	}
	if r == '\u200B' || r == '\u200C' || r == '\u200D' || r == '\u200E' || r == '\u200F' || r == '\uFEFF' || isVariationSelectorRune(r) || isEmojiRegionalIndicator(r) || isEmojiRune(r) || (r >= 0x202A && r <= 0x202E) || (r >= 0x2066 && r <= 0x2069) || isCombiningMarkRune(r) {
		return false
	}
	if r >= 0x0590 && classifyComplexOpenTypeScript(r) != "" {
		return false
	}
	return cjkPunctCompressionKind(r) == 0
}

// isPlainOTSafeGlyph 判断单字形在默认无语言无Kern无标点压缩条件下是否绝不受GSUB与GPOS影响
// 入参: r 原始码点, face 字体面, faceFlags 预计算字面位掩码, gid 字形编号, isMark 是否附标, hasColor 是否彩色表字体
// 返回: bool 是否可直接累加前进宽度而免GSUB/GPOS塑形
func isPlainOTSafeGlyph(r rune, face *basefont.Face, faceFlags uint16, gid uint16, isMark, hasColor bool) bool {
	if face == nil || gid == 0 || isMark || hasColor || !isPlainFastGlyphRune(r) {
		return false
	}
	var sc string
	if r < 0x80 {
		if (r >= 'a' && r <= 'z') || (r >= 'A' && r <= 'Z') {
			sc = "latn"
		}
	} else {
		sc = classifyBasicOpenTypeScript(r)
	}
	var gidArr [1]uint16
	gidArr[0] = gid
	switch sc {
	case "latn":
		if faceFlags&faceFlagPlainLatnGSUB != 0 && face.IsAnyGIDAffectedByGSUBForLang("latn", "", gidArr[:], "ccmp", "rlig", "calt") {
			return false
		}
		if faceFlags&faceFlagPlainLatnGPOS != 0 && face.IsGIDAffectedByGPOSForPlainLang("latn", "", gid, false, false, false) {
			return false
		}
		return true
	case "hani":
		if faceFlags&faceFlagPlainHaniGSUB != 0 && face.IsAnyGIDAffectedByGSUBForLang("hani", "", gidArr[:], "ccmp", "rlig") {
			return false
		}
		if faceFlags&faceFlagPlainHaniGPOS != 0 && face.IsGIDAffectedByGPOSForPlainLang("hani", "", gid, false, false, false) {
			return false
		}
		return true
	case "":
		if faceFlags&faceFlagPlainDFLTGSUB != 0 && face.IsAnyGIDAffectedByGSUBForLang("DFLT", "", gidArr[:], "ccmp", "rlig") {
			return false
		}
		if faceFlags&faceFlagPlainDFLTGPOS != 0 && face.IsGIDAffectedByGPOSForPlainLang("DFLT", "", gid, false, false, false) {
			return false
		}
		if faceFlags&faceFlagPlainLatnGSUB != 0 && face.IsAnyGIDAffectedByGSUBForLang("latn", "", gidArr[:], "ccmp", "rlig", "calt") {
			return false
		}
		if faceFlags&faceFlagPlainLatnGPOS != 0 && face.IsGIDAffectedByGPOSForPlainLang("latn", "", gid, false, false, false) {
			return false
		}
		if faceFlags&faceFlagPlainHaniGSUB != 0 && face.IsAnyGIDAffectedByGSUBForLang("hani", "", gidArr[:], "ccmp", "rlig") {
			return false
		}
		if faceFlags&faceFlagPlainHaniGPOS != 0 && face.IsGIDAffectedByGPOSForPlainLang("hani", "", gid, false, false, false) {
			return false
		}
		return true
	default:
		if sc == "cyrl" || sc == "grek" {
			if face.HasActiveGSUBForLang(sc, "", "ccmp", "rlig", "calt") && face.IsAnyGIDAffectedByGSUBForLang(sc, "", gidArr[:], "ccmp", "rlig", "calt") {
				return false
			}
		} else {
			if face.HasActiveGSUBForLang(sc, "", "ccmp", "rlig") && face.IsAnyGIDAffectedByGSUBForLang(sc, "", gidArr[:], "ccmp", "rlig") {
				return false
			}
		}
		if face.HasActiveGPOSForPlainLang(sc, "", false, false, false) && face.IsGIDAffectedByGPOSForPlainLang(sc, "", gid, false, false, false) {
			return false
		}
		return true
	}
}

// packResolvedGlyph 将解析后的字形与字体槽索引打包为无指针uint64缓存值
// 入参: r 原始码点, faceIdx 1基字面槽索引, faceFlags 预计算字面位掩码, rg 已计算字形缓存记录
// 返回: uint64 打包值（不可入桶时返回0）
func packResolvedGlyph(r rune, faceIdx uint16, faceFlags uint16, rg resolvedGlyph) uint64 {
	if rg.face != nil && faceIdx == 0 {
		return 0
	}
	v := uint64(rg.gid) | (uint64(faceIdx) << packedGlyphFaceShift) | packedGlyphValid | (uint64(math.Float32bits(float32(rg.adv1000))) << packedGlyphAdvShift)
	if rg.isMark {
		v |= packedGlyphIsMark
	}
	if rg.hasColor {
		v |= packedGlyphHasColor
	}
	if isPlainOTSafeGlyph(r, rg.face, faceFlags, rg.gid, rg.isMark, rg.hasColor) {
		v |= packedGlyphPlainOTSafe
	}
	return v
}

// makeSceneGlyphFont 构造单个只读SceneGlyphFont实例
// 入参: face 底层字体面指针（可为nil）, family 目标字体族名, weight 请求字重
// 返回: *SceneGlyphFont 只读字体引用对象
func makeSceneGlyphFont(face *basefont.Face, family string, weight int) *SceneGlyphFont {
	gf := &SceneGlyphFont{
		Family: family,
		Weight: weight,
	}
	if face != nil {
		gf.face = face
		gf.Data = face.RawData()
		gf.Index = face.FaceIndex()
		gf.Bold = face.Info.Bold || basefont.EffectiveWeight(face.Info.Weight, face.Info.Bold) >= 600
		gf.Italic = face.Info.Italic
		if face.Info.Family != "" {
			gf.Family = face.Info.Family
		}
		if nc := face.NormalizedCoords(); len(nc) > 0 {
			vc := make([]float32, len(nc))
			for i, v := range nc {
				vc[i] = float32(v)
			}
			gf.VariationCoords = vc
		}
	}
	return gf
}

// unpackFaceFromSlots 按打包字形值从无锁字面槽快照解析字体面指针与字形编号
// 入参: slotsPtr 无锁字面槽切片指针, packed 打包字形值
// 返回: *basefont.Face 字体面指针, uint16 字形编号, bool 槽索引是否有效
func unpackFaceFromSlots(slotsPtr *[]fontFaceSlot, packed uint64) (*basefont.Face, uint16, bool) {
	if packed&packedGlyphValid == 0 {
		return nil, 0, false
	}
	gid := uint16(packed & packedGlyphGIDMask)
	fidx := int((packed >> packedGlyphFaceShift) & packedGlyphFaceMask)
	if fidx == 0 {
		return nil, gid, true
	}
	if slotsPtr == nil || fidx > len(*slotsPtr) {
		return nil, 0, false
	}
	return (*slotsPtr)[fidx-1].face, gid, true
}

// makeResolvedGlyph 构造包含预计算1000-EM前进宽度、附标与彩色表标志的缓存字形记录
// 入参: face 命中的字体面, gid 对应字形编号
// 返回: resolvedGlyph 填充度量后的字形缓存记录
func makeResolvedGlyph(face *basefont.Face, gid uint16) resolvedGlyph {
	rg := resolvedGlyph{face: face, gid: gid}
	if face != nil && gid != 0 {
		rg.adv1000 = face.Advance(gid)
		rg.isMark = face.IsMarkGlyph(gid)
		rg.hasColor = face.HasColorTable()
	}
	return rg
}

// NewFontCache 使用指定FontOptions创建可跨多次打开、渲染与元文件展开复用的共享字体缓存句柄
// 入参: opts 字体查找策略配置
// 返回: *FontCache 并发安全的共享字体缓存句柄
func NewFontCache(opts FontOptions) *FontCache {
	cp := cloneFontOptions(opts)
	return &FontCache{
		opts:    cp,
		catalog: newFontCatalogWithOptions(cp, nil),
	}
}

// evictMapBatch 在缓存映射达到容量上限时按批淘汰约四分之一旧项以防止无界增长与抖动
// 入参: m 待控容的缓存映射, limit 映射允许的最大条目数
func evictMapBatch[K comparable, V any](m map[K]V, limit int) {
	if len(m) < limit {
		return
	}
	drop := limit / 4
	if drop < 1 {
		drop = 1
	}
	for k := range m {
		delete(m, k)
		drop--
		if drop == 0 {
			break
		}
	}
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
		fsRes = basefont.NewResolver(basefont.Options{FS: cp.FS, DisableSystem: true, MaxCacheBytes: fontCatalogExternalResolverBytes})
	}
	var dirRes *basefont.Resolver
	if len(cp.Dirs) > 0 {
		dirRes = basefont.NewResolver(basefont.Options{Dirs: cp.Dirs, DisableSystem: true, MaxCacheBytes: fontCatalogExternalResolverBytes})
	}
	var sysRes *basefont.Resolver
	if !cp.DisableSystem {
		sysRes = basefont.DefaultSystemResolver()
	}
	return &fontCatalog{
		id:                nextFontCatalogID.Add(1),
		opts:              cp,
		lookup:            cp.Lookup,
		disableSystem:     cp.DisableSystem,
		warning:           warn,
		fsResolver:        fsRes,
		dirResolver:       dirRes,
		resolver:          sysRes,
		embedded:          make(map[fontStyleKey]*basefont.Face),
		parsedByHash:      make(map[fontBlobKey][]fontBlobEntry),
		faceSlotIndex:     make(map[*basefont.Face]uint16),
		glyphFontCache:    make(map[sceneGlyphFontKey]*SceneGlyphFont),
		resolveCache:      make(map[fontStyleKey]resolvedFaceEntry),
		runeCache:         make(map[fontRuneKey]resolvedGlyph),
		styleBuckets:      make(map[fontStyleKey]*fontStyleBucket),
		varFaceCache:      make(map[fontVarFaceKey]*basefont.Face),
		varFaceCoordCache: make(map[string]*basefont.Face),
		lineMetricsCache:  make(map[fontLineMetricsKey]fontLineMetricsVal),
		styleCache:        make(map[fontLineMetricsKey]resolvedFontStyle),
	}
}

// normalizeFontFamily 将字体族名经栈上单遍扫描规范化为小写无分隔符查找键
// 入参: family 原始字体族名
// 返回: string 规范化后的字体查找键
func normalizeFontFamily(family string) string {
	cleaned := basefont.StripSubsetPrefix(strings.TrimSpace(family))
	if cleaned == "" {
		return ""
	}
	var stack [64]byte
	out := stack[:0]
	changed := false
	for i := 0; i < len(cleaned); {
		b := cleaned[i]
		if b < 0x80 {
			switch b {
			case ' ', '-', '_', ',', '.', '(', ')':
				changed = true
				i++
				continue
			}
			if b >= 'A' && b <= 'Z' {
				b += 'a' - 'A'
				changed = true
			}
			out = append(out, b)
			i++
			continue
		}
		r, sz := utf8.DecodeRuneInString(cleaned[i:])
		i += sz
		if r == '（' || r == '）' {
			changed = true
			continue
		}
		if r < 0x3000 || r > 0x9FFF {
			if lr := unicode.ToLower(r); lr != r {
				r = lr
				changed = true
			}
		}
		out = utf8.AppendRune(out, r)
	}
	if !changed {
		return cleaned
	}
	return string(out)
}

// resolveEffectiveStyle 综合字体族名内嵌样式与显式字重/粗斜体参数得到有效100..900字重与样式标志
// 入参: family 字体族名, weight 显式字重（0按bold与族名推断）, bold 是否粗体, italic 是否斜体
// 返回: int 有效字重(100..900), bool 有效粗体标志, bool 有效斜体标志
func resolveEffectiveStyle(family string, weight int, bold, italic bool) (effWeight int, effBold, effItalic bool) {
	inferredW, inferredB, inferredI := basefont.ParseStyleFromName(family)
	effItalic = italic || inferredI
	if weight > 0 {
		effWeight = basefont.EffectiveWeight(weight, bold)
		return effWeight, effWeight >= 600, effItalic
	}
	if bold {
		if inferredW > 700 {
			return inferredW, true, effItalic
		}
		return 700, true, effItalic
	}
	if inferredW > 0 {
		return inferredW, inferredB, effItalic
	}
	return 400, false, effItalic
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

// isCombiningMarkRune 快速判断码点是否为非占位组合附标(Mn/Me)，对ASCII与CJK常用汉字零查表直接拒绝
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于组合附标类别
func isCombiningMarkRune(r rune) bool {
	if r < 0x0300 || (r >= 0x4E00 && r <= 0x9FFF) || (r >= 0x3400 && r <= 0x4DBF) {
		return false
	}
	return unicode.Is(unicode.Mn, r) || unicode.Is(unicode.Me, r)
}

// isCJKRune 判断Unicode码点是否属于中日韩表意文字、部首、注音、兼容汉字或全角/竖排标点区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于中日韩文字或标点
func isCJKRune(r rune) bool {
	if (r >= 0x4E00 && r <= 0x9FFF) ||
		(r >= 0x3400 && r <= 0x4DBF) ||
		(r >= 0x2E80 && r <= 0x2FDF) ||
		(r >= 0x3000 && r <= 0x33FF) ||
		(r >= 0xAC00 && r <= 0xD7AF) ||
		(r >= 0xF900 && r <= 0xFAFF) ||
		(r >= 0xFE10 && r <= 0xFE1F) ||
		(r >= 0xFE30 && r <= 0xFE4F) ||
		(r >= 0xFF00 && r <= 0xFFEF) ||
		(r >= 0x20000 && r <= 0x2FA1F) {
		return true
	}
	return unicode.Is(unicode.Han, r) || unicode.Is(unicode.Hiragana, r) || unicode.Is(unicode.Katakana, r) || unicode.Is(unicode.Hangul, r)
}

// containsCJKRune 判断文本中是否包含中日韩表意文字、假名或全角标点字符
// 入参: s 待检测文本字符串
// 返回: bool 是否包含中日韩字符
func containsCJKRune(s string) bool {
	for _, r := range s {
		if isCJKRune(r) {
			return true
		}
	}
	return false
}

// isMathSymbolRune 判断Unicode码点是否属于数学运算符或数学专用符号区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于数学符号区间
func isMathSymbolRune(r rune) bool {
	return (r >= 0x2200 && r <= 0x22FF) ||
		(r >= 0x27C0 && r <= 0x27EF) ||
		(r >= 0x2980 && r <= 0x2AFF) ||
		(r >= 0x1D400 && r <= 0x1D7FF)
}

// isBoxDrawingRune 判断Unicode码点是否属于制表框线或方块元素区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于制表框线区间
func isBoxDrawingRune(r rune) bool {
	return (r >= 0x2500 && r <= 0x257F) || (r >= 0x2580 && r <= 0x259F)
}

// isEnclosedRune 判断Unicode码点是否属于带圈序号或括号字母数字区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于带圈序号区间
func isEnclosedRune(r rune) bool {
	return (r >= 0x2460 && r <= 0x24FF) || (r >= 0x3200 && r <= 0x32FF)
}

// isGreekOrCyrillicRune 判断Unicode码点是否属于希腊语或西里尔字母区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于希腊或西里尔字母
func isGreekOrCyrillicRune(r rune) bool {
	return (r >= 0x0370 && r <= 0x03FF) || (r >= 0x1F00 && r <= 0x1FFF) || (r >= 0x0400 && r <= 0x052F)
}

// isJapaneseKanaRune 判断Unicode码点是否属于日文平假名或片假名区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于日文假名
func isJapaneseKanaRune(r rune) bool {
	return (r >= 0x3040 && r <= 0x30FF) || (r >= 0x31F0 && r <= 0x31FF)
}

// isKoreanRune 判断Unicode码点是否属于韩文谚文音节或字母区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于韩文谚文
func isKoreanRune(r rune) bool {
	return (r >= 0xAC00 && r <= 0xD7AF) || (r >= 0x1100 && r <= 0x11FF) || (r >= 0x3130 && r <= 0x318F)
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

// isArabicRune 判断码点是否属于阿拉伯语书写区间（含扩展A/B与补充区）
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于阿拉伯语区间
func isArabicRune(r rune) bool {
	return (r >= 0x0600 && r <= 0x06FF) || (r >= 0x0750 && r <= 0x077F) || (r >= 0x0870 && r <= 0x08FF) || (r >= 0xFB50 && r <= 0xFDFF) || (r >= 0xFE70 && r <= 0xFEFF)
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

// isLaoRune 判断码点是否属于老挝语书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于老挝语区间
func isLaoRune(r rune) bool {
	return r >= 0x0E80 && r <= 0x0EFF
}

// isDevanagariRune 判断码点是否属于天城文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于天城文区间
func isDevanagariRune(r rune) bool {
	return (r >= 0x0900 && r <= 0x097F) || (r >= 0xA8E0 && r <= 0xA8FF)
}

// isBengaliRune 判断码点是否属于孟加拉文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于孟加拉文区间
func isBengaliRune(r rune) bool {
	return r >= 0x0980 && r <= 0x09FF
}

// isTamilRune 判断码点是否属于泰米尔文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于泰米尔文区间
func isTamilRune(r rune) bool {
	return r >= 0x0B80 && r <= 0x0BFF
}

// isOriyaRune 判断码点是否属于奥里亚文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于奥里亚文区间
func isOriyaRune(r rune) bool {
	return r >= 0x0B00 && r <= 0x0B7F
}

// isMalayalamRune 判断码点是否属于马拉雅拉姆文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于马拉雅拉姆文区间
func isMalayalamRune(r rune) bool {
	return r >= 0x0D00 && r <= 0x0D7F
}

// isMyanmarRune 判断码点是否属于缅甸文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于缅甸文区间
func isMyanmarRune(r rune) bool {
	return (r >= 0x1000 && r <= 0x109F) || (r >= 0xA9E0 && r <= 0xA9FF) || (r >= 0xAA60 && r <= 0xAA7F)
}

// isKhmerRune 判断码点是否属于高棉文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于高棉文区间
func isKhmerRune(r rune) bool {
	return (r >= 0x1780 && r <= 0x17FF) || (r >= 0x19E0 && r <= 0x19FF)
}

// isTibetanRune 判断码点是否属于藏文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于藏文区间
func isTibetanRune(r rune) bool {
	return r >= 0x0F00 && r <= 0x0FFF
}

// isGujaratiRune 判断码点是否属于古吉拉特文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于古吉拉特文区间
func isGujaratiRune(r rune) bool {
	return r >= 0x0A80 && r <= 0x0AFF
}

// isGurmukhiRune 判断码点是否属于果鲁穆奇文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于果鲁穆奇文区间
func isGurmukhiRune(r rune) bool {
	return r >= 0x0A00 && r <= 0x0A7F
}

// isTeluguRune 判断码点是否属于泰卢固文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于泰卢固文区间
func isTeluguRune(r rune) bool {
	return r >= 0x0C00 && r <= 0x0C7F
}

// isKannadaRune 判断码点是否属于卡纳达文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于卡纳达文区间
func isKannadaRune(r rune) bool {
	return r >= 0x0C80 && r <= 0x0CFF
}

// isSinhalaRune 判断码点是否属于僧伽罗文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于僧伽罗文区间
func isSinhalaRune(r rune) bool {
	return r >= 0x0D80 && r <= 0x0DFF
}

// isMongolianRune 判断码点是否属于传统蒙古文书写区间
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于蒙古文区间
func isMongolianRune(r rune) bool {
	return (r >= 0x1800 && r <= 0x18AF) || (r >= 0x11660 && r <= 0x1167F)
}

// cjkPunctCompressionKind 判断字符是否为可参与上下文标点挤压的CJK全角标点（1开标点、2闭或句读标点、0其他）
// 入参: r 待检测Unicode码点
// 返回: uint8 标点挤压分类编号
func cjkPunctCompressionKind(r rune) uint8 {
	switch r {
	case '（', '〔', '［', '｛', '〈', '《', '「', '『', '【', '〖', '“', '‘':
		return 1
	case '）', '〕', '］', '｝', '〉', '》', '」', '』', '】', '〗', '”', '’', '。', '，', '、', '；', '：', '！', '？':
		return 2
	default:
		return 0
	}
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

// isArabicStretchSign 判断码点是否为阿拉伯语经文拉伸符号(stch特性目标字符)
// 入参: r 待判断Unicode码点
// 返回: bool 是否为经文拉伸符号
func isArabicStretchSign(r rune) bool {
	return (r >= 0x0600 && r <= 0x0605) || r == 0x06DD || r == 0x070F || r == 0x08E2
}

// isArabicTransparent 判断码点在阿拉伯语连写语境中是否为透明附标（不含ZWNJ与ZWJ）
// 入参: r 待判断Unicode码点
// 返回: bool 是否为连写透明附标
func isArabicTransparent(r rune) bool {
	return unicode.Is(unicode.Mn, r) || unicode.Is(unicode.Me, r) || r == 0x00AD || r == 0x034F || isArabicStretchSign(r)
}

// arabicJoinClass 返回阿拉伯/波斯/乌尔都全Unicode码点的Joining_Type分类（U/R/D/C/T）
// 入参: r 待分类Unicode码点
// 返回: uint8 连接类常量（arabJoinU/R/D/C/T）
func arabicJoinClass(r rune) uint8 {
	if r == 0x200C {
		return arabJoinU
	}
	if r == 0x200D || r == 0x0640 || (r >= 0x0883 && r <= 0x0885) {
		return arabJoinC
	}
	if isArabicTransparent(r) {
		return arabJoinT
	}
	if spec, ok := arabicFormMap[r]; ok {
		if spec.joinLeft && spec.joinRight {
			return arabJoinD
		}
		if spec.joinRight {
			return arabJoinR
		}
		return arabJoinU
	}
	switch {
	case (r >= 0x0622 && r <= 0x0625) || r == 0x0627 || r == 0x0629 || (r >= 0x062F && r <= 0x0632) || r == 0x0648 || r == 0x0649:
		return arabJoinR
	case (r >= 0x0671 && r <= 0x0673) || (r >= 0x0675 && r <= 0x0677) || (r >= 0x0688 && r <= 0x0699) || r == 0x06C0 || (r >= 0x06C2 && r <= 0x06CB) || r == 0x06CD || r == 0x06CF || r == 0x06D2 || r == 0x06D3 || r == 0x06D5 || r == 0x06EE || r == 0x06EF:
		return arabJoinR
	case (r >= 0x0759 && r <= 0x075B) || r == 0x076B || r == 0x076C || r == 0x0771 || r == 0x0773 || r == 0x0774 || r == 0x0778 || r == 0x0779:
		return arabJoinR
	case (r >= 0x0870 && r <= 0x0882) || (r >= 0x08AA && r <= 0x08AC) || r == 0x08AE || r == 0x08B1 || r == 0x08B2 || r == 0x08B9 || r == 0x08C8:
		return arabJoinR
	case r == 0x0626 || r == 0x0628 || (r >= 0x062A && r <= 0x062E) || (r >= 0x0633 && r <= 0x063F) || (r >= 0x0641 && r <= 0x0647) || r == 0x064A:
		return arabJoinD
	case r == 0x066E || r == 0x066F || (r >= 0x0678 && r <= 0x0687) || (r >= 0x069A && r <= 0x06BF) || r == 0x06C1 || r == 0x06CC || r == 0x06CE || r == 0x06D0 || r == 0x06D1 || (r >= 0x06FA && r <= 0x06FC) || r == 0x06FF:
		return arabJoinD
	case (r >= 0x0750 && r <= 0x0758) || (r >= 0x075C && r <= 0x076A) || (r >= 0x076D && r <= 0x0770) || r == 0x0772 || (r >= 0x0775 && r <= 0x0777) || (r >= 0x077A && r <= 0x077F):
		return arabJoinD
	case r == 0x0886 || (r >= 0x0889 && r <= 0x088E) || (r >= 0x08A0 && r <= 0x08A9) || r == 0x08AF || r == 0x08B0 || (r >= 0x08B3 && r <= 0x08B8) || (r >= 0x08BA && r <= 0x08C7):
		return arabJoinD
	}
	return arabJoinU
}

// arabicJoinMaskForIndex 按全Unicode连接类与上下文计算单个阿拉伯/波斯/乌尔都字形的逐字形特征位掩码（含med2/fin2/fin3/stch/jalt）
// 入参: runes 逻辑顺序码点切片, idx 目标字母索引
// 返回: uint32 逐字形GSUB特征位掩码
func arabicJoinMaskForIndex(runes []rune, idx int) uint32 {
	if idx < 0 || idx >= len(runes) {
		return 0
	}
	r := runes[idx]
	if isArabicStretchSign(r) {
		return otMaskStch
	}
	curCls := arabicJoinClass(r)
	if curCls == arabJoinT {
		return 0
	}
	if curCls == arabJoinU {
		if r == 0x0621 {
			return otMaskIsol
		}
		return 0
	}
	prevCls := arabJoinU
	for j := idx - 1; j >= 0; j-- {
		c := arabicJoinClass(runes[j])
		if c == arabJoinT {
			continue
		}
		prevCls = c
		break
	}
	nextCls := arabJoinU
	for j := idx + 1; j < len(runes); j++ {
		c := arabicJoinClass(runes[j])
		if c == arabJoinT {
			continue
		}
		nextCls = c
		break
	}
	canPrev := (prevCls == arabJoinD || prevCls == arabJoinC) && (curCls == arabJoinR || curCls == arabJoinD || curCls == arabJoinC)
	canNext := (nextCls == arabJoinR || nextCls == arabJoinD || nextCls == arabJoinC) && (curCls == arabJoinD || curCls == arabJoinC)
	switch {
	case canPrev && canNext:
		return otMaskMedi | otMaskMed2 | otMaskJalt
	case canPrev:
		return otMaskFina | otMaskFin2 | otMaskFin3 | otMaskJalt
	case canNext:
		return otMaskInit | otMaskJalt
	default:
		mask := otMaskIsol | otMaskJalt
		if prevCls == arabJoinR {
			mask |= otMaskFin2 | otMaskFin3
		}
		return mask
	}
}

// mongolianJoinClass 返回传统蒙古文字符的连接类型分类（U/D/C/T）
// 入参: r 待分类Unicode码点
// 返回: uint8 连接类常量
func mongolianJoinClass(r rune) uint8 {
	if r == 0x200C || r == 0x180E {
		return arabJoinU
	}
	if r == 0x200D || r == 0x180A {
		return arabJoinC
	}
	if (r >= 0x180B && r <= 0x180D) || r == 0x180F || unicode.Is(unicode.Mn, r) {
		return arabJoinT
	}
	if (r >= 0x1820 && r <= 0x1878) || (r >= 0x1887 && r <= 0x18AA) {
		return arabJoinD
	}
	return arabJoinU
}

// mongolianJoinMaskForIndex 计算传统蒙古文单个字母的逐字形isol/init/medi/fina特征位掩码
// 入参: runes 逻辑顺序码点切片, idx 目标字母索引
// 返回: uint32 逐字形特征位掩码
func mongolianJoinMaskForIndex(runes []rune, idx int) uint32 {
	if idx < 0 || idx >= len(runes) {
		return 0
	}
	curCls := mongolianJoinClass(runes[idx])
	if curCls != arabJoinD && curCls != arabJoinC {
		return 0
	}
	prevJoin := false
	for j := idx - 1; j >= 0; j-- {
		c := mongolianJoinClass(runes[j])
		if c == arabJoinT {
			continue
		}
		prevJoin = c == arabJoinD || c == arabJoinC
		break
	}
	nextJoin := false
	for j := idx + 1; j < len(runes); j++ {
		c := mongolianJoinClass(runes[j])
		if c == arabJoinT {
			continue
		}
		nextJoin = c == arabJoinD || c == arabJoinC
		break
	}
	switch {
	case prevJoin && nextJoin:
		return otMaskMedi
	case prevJoin:
		return otMaskFina
	case nextJoin:
		return otMaskInit
	default:
		return otMaskIsol
	}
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

// resolveBIDIIRS 对UAX #9 X10单个隔离运行序列(IRS)依次执行W1-W7、N0配对括号与N1-N2解析
// 入参: items 双向字形簇元素切片, seq 当前IRS对应的元素下标切片, level 当前嵌入层级, sos 序列起始强方向, eos 序列结束强方向
func resolveBIDIIRS(items []bidiClusterItem, seq []int, level int, sos, eos bidiType) {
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

// resolveBIDIItems 对逻辑顺序元素切片执行完整UAX #9(X1-X10,W1-W7,N0-N2,I1-I2,L1)层级解析
// 入参: items 逻辑顺序双向字形簇切片, baseLevel 段落基础嵌入层级(0为LTR、1为RTL)
func resolveBIDIItems(items []bidiClusterItem, baseLevel int) {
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
		resolveBIDIIRS(items, seq, lr.level, sos, eos)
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

// reorderBIDIItemsL2 按UAX #9 L2规则将已定级切片按视觉从左到右顺序原地重排
// 入参: items 已定级的双向字形簇切片
func reorderBIDIItemsL2(items []bidiClusterItem) {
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

// shapeBiDiText 按UAX #9双向算法对文本执行阿拉伯语连写、括号镜像与视觉顺序重排并返回分向文本片段列表
// 入参: text 逻辑顺序文本, paragraphRTL 段落基础方向是否为RTL
// 返回: []bidiRun 视觉顺序分向文本片段切片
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
	resolveBIDIItems(items, baseLevel)
	for i := 0; i < n; i++ {
		if items[i].level%2 == 1 {
			items[i].text = mirrorBiDiBrackets(items[i].text)
		}
	}
	reorderBIDIItemsL2(items)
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

// reorderBIDIRuns 按UAX #9段落级双向算法重排多个逻辑Run并回溯精确视觉切片区间
// 入参: texts 逻辑顺序文本片段切片, runRTL 各文本片段显式RTL标志切片, paraRTL 段落基础方向是否为RTL
// 返回: []bidiVisualSpan 视觉顺序回溯切片列表
func reorderBIDIRuns(texts []string, runRTL []bool, paraRTL bool) []bidiVisualSpan {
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
	resolveBIDIItems(items, baseLevel)
	reorderBIDIItemsL2(items)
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
	case '。', '，', '、', '；', '：', '？', '！', '）', '】', '》', '」', '』', '〕', '〉', '｝', '］', '〗', '〙', '〛', '”', '’', '〞', '．', '％', '‰', '℃', '℉', '…', '‥', '—', '～', '〜', '·', '‧', '〃', '々', '〆', '〇',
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
	case '（', '【', '《', '「', '『', '〔', '〈', '｛', '［', '〖', '〘', '〚', '“', '‘', '〝', '￥', '＄', '￡', '(', '[', '{', '$', '¥', '£', '€', '§', '№':
		return true
	}
	return false
}

// isFullWidthOpenPunct 判断字符是否为全角开括号或开引号
// 入参: r 待判断Unicode码点
// 返回: bool 是否为全角开括号或开引号
func isFullWidthOpenPunct(r rune) bool {
	switch r {
	case '（', '【', '《', '「', '『', '〔', '〈', '｛', '［', '〖', '〘', '〚', '“', '‘', '〝':
		return true
	}
	return false
}

// isFullWidthCloseOrStopPunct 判断字符是否为全角闭括号、闭引号或句读标点
// 入参: r 待判断Unicode码点
// 返回: bool 是否为全角闭括号、闭引号或句读标点
func isFullWidthCloseOrStopPunct(r rune) bool {
	switch r {
	case '）', '】', '》', '」', '』', '〕', '〉', '｝', '］', '〗', '〙', '〛', '”', '’', '〞', '。', '，', '、', '；', '：', '！', '？', '．':
		return true
	}
	return false
}

// isJapaneseSmallKanaRune 判断字符是否为日文小假名或长音符
// 入参: r 待判断Unicode码点
// 返回: bool 是否为日文小假名或长音符
func isJapaneseSmallKanaRune(r rune) bool {
	switch r {
	case 'ぁ', 'ぃ', 'ぅ', 'ぇ', 'ぉ', 'っ', 'ゃ', 'ゅ', 'ょ', 'ゎ', 'ゕ', 'ゖ',
		'ァ', 'ィ', 'ゥ', 'ェ', 'ォ', 'ッ', 'ャ', 'ュ', 'ョ', 'ヮ', 'ヵ', 'ヶ', 'ー':
		return true
	}
	return false
}

// cjkLatinAutoSpace 计算中日韩正文字符与西文字母或数字之间自动插入的四分之一字距(sizePt/4.0)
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
		return sizePt / 4.0
	}
	if autoDE && unicode.IsLetter(other) && !isCJKRune(other) {
		return sizePt / 4.0
	}
	return 0
}

// cjkPunctCompressionWithMode 按characterSpacingControl压缩模式计算连续全角标点与日文假名挤压量
// 入参: prev 前一字符码点, cur 当前字符码点, sizePt 字号pt, mode 字符间距控制模式(doNotCompress/compressPunctuation/compressPunctuationAndJapaneseKana)
// 返回: float64 挤压压缩量pt
func cjkPunctCompressionWithMode(prev, cur rune, sizePt float64, mode string) float64 {
	if sizePt <= 0 || prev < 0x2018 || cur < 0x2018 {
		return 0
	}
	pClose := isFullWidthCloseOrStopPunct(prev)
	pOpen := !pClose && isFullWidthOpenPunct(prev)
	pKana := !pClose && !pOpen && isJapaneseKanaRune(prev)
	if !pClose && !pOpen && !pKana {
		return 0
	}
	cClose := isFullWidthCloseOrStopPunct(cur)
	cOpen := !cClose && isFullWidthOpenPunct(cur)
	cKana := !cClose && !cOpen && isJapaneseKanaRune(cur)
	if !cClose && !cOpen && !cKana {
		return 0
	}
	m := strings.TrimSpace(mode)
	if strings.EqualFold(m, "doNotCompress") {
		return 0
	}
	if (pClose && (cClose || cOpen)) || (pOpen && cOpen) {
		return 0.5 * sizePt
	}
	if strings.EqualFold(m, "compressPunctuationAndJapaneseKana") {
		if pKana && cKana {
			if isJapaneseSmallKanaRune(prev) || isJapaneseSmallKanaRune(cur) {
				return 0.25 * sizePt
			}
			return 0.125 * sizePt
		}
		if (pKana && cOpen) || (pClose && cKana) {
			return 0.25 * sizePt
		}
	}
	return 0
}

// isBreakableWordRune 判断字符是否属于不应在内部拆断的非CJK连续词成分（覆盖重音欧洲词、西里尔、希腊、ZWNJ/ZWJ、NBSP与不间断连字符）
// 入参: r 待判断Unicode码点
// 返回: bool 是否属于连续词成分字符
func isBreakableWordRune(r rune) bool {
	if r == 0x00A0 || r == 0x200C || r == 0x200D || r == 0x2011 || r == 0x2060 || r == 0xFEFF {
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

// appendLineBreakTokens 按UAX #14、UAX #29字形簇与ZWSP/ZWNJ/NBSP/连字符规则将文本拆分为可折行片段追加至dst，零中间切片直切原串
// 入参: dst 可复用输出切片, s 输入文本字符串
// 返回: []string 追加后的可折行词元切片
func appendLineBreakTokens(dst []string, s string) []string {
	if s == "" {
		return dst
	}
	wordStart := -1
	prevTokStart := -1
	prevTokEnd := -1
	prevTokJoinable := false
	glueNext := false
	pos := 0
	for pos < len(s) {
		cl, _ := nextGraphemeCluster(s[pos:])
		nextPos := pos + len(cl)
		r0, _ := utf8.DecodeRuneInString(cl)
		if r0 == '\r' || r0 == '\n' {
			if wordStart >= 0 {
				dst = append(dst, s[wordStart:pos])
				wordStart = -1
			}
			dst = append(dst, cl)
			prevTokStart, prevTokEnd, prevTokJoinable = -1, -1, false
			glueNext = false
			pos = nextPos
			continue
		}
		if r0 == 0x200B {
			if wordStart >= 0 {
				dst = append(dst, s[wordStart:pos])
				wordStart = -1
			}
			prevTokStart, prevTokEnd, prevTokJoinable = -1, -1, false
			glueNext = false
			pos = nextPos
			continue
		}
		if r0 == 0x00A0 || r0 == 0x2011 || r0 == 0x2060 {
			if wordStart < 0 {
				if prevTokJoinable && prevTokEnd == pos && len(dst) > 0 {
					dst = dst[:len(dst)-1]
					wordStart = prevTokStart
				} else {
					wordStart = pos
				}
			}
			glueNext = true
			pos = nextPos
			continue
		}
		if glueNext {
			glueNext = false
			if !(unicode.IsSpace(r0) && r0 != 0x00A0) {
				if wordStart < 0 {
					wordStart = pos
				}
				pos = nextPos
				continue
			}
		}
		if r0 == '-' || r0 == 0x2010 {
			if wordStart < 0 {
				wordStart = pos
			}
			dst = append(dst, s[wordStart:nextPos])
			prevTokStart, prevTokEnd, prevTokJoinable = wordStart, nextPos, false
			wordStart = -1
			pos = nextPos
			continue
		}
		if isBreakableWordRune(r0) {
			if wordStart < 0 {
				wordStart = pos
			}
			pos = nextPos
			continue
		}
		if wordStart >= 0 {
			dst = append(dst, s[wordStart:pos])
			prevTokStart, prevTokEnd, prevTokJoinable = wordStart, pos, true
			wordStart = -1
		}
		dst = append(dst, cl)
		prevTokStart = pos
		prevTokEnd = nextPos
		prevTokJoinable = !(unicode.IsSpace(r0) && r0 != 0x00A0)
		pos = nextPos
	}
	if wordStart >= 0 {
		dst = append(dst, s[wordStart:])
	}
	return dst
}

// splitLineBreakTokens 按UAX #14、UAX #29字形簇与连字符/不间断空格规则将文本拆分为可折行片段列表
// 入参: s 输入文本字符串
// 返回: []string 可折行词元切片
func splitLineBreakTokens(s string) []string {
	if s == "" {
		return nil
	}
	return appendLineBreakTokens(make([]string, 0, min(len(s), 64)), s)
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

// extractEOTFontData 按W3C EOT规范解包PowerPoint内嵌.fntdata，支持XOR混淆与MicroType Express(MTX/LZCOMP)解压
// 入参: data EOT容器原始字节
// 返回: []byte 提取出的SFNT字体字节, bool 是否解包成功
func extractEOTFontData(data []byte) ([]byte, bool) {
	out, err := basefont.DecodeEOT(data)
	if err != nil || !isSFNTHeader(out) {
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
// 返回: []scriptRun 按脚本拆分后的连续文本片段切片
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
	case strings.Contains(norm, "simsun") || strings.Contains(norm, "nsimsun") || strings.Contains(norm, "宋体") || strings.Contains(norm, "fangsong") || strings.Contains(norm, "仿宋") || strings.Contains(norm, "simfang") || strings.Contains(norm, "kaiti") || strings.Contains(norm, "楷体") || strings.Contains(norm, "simkai") || strings.Contains(norm, "song"):
		return &asciiWidthSimSun
	case strings.Contains(norm, "courier") || strings.Contains(norm, "consolas") || strings.Contains(norm, "mono") || strings.Contains(norm, "menlo") || strings.Contains(norm, "monaco"):
		return &asciiWidthCourierNew
	case strings.Contains(norm, "cambria") || norm == "aptosserif":
		return &asciiWidthCambria
	case strings.Contains(norm, "aptos"):
		return &asciiWidthAptos
	case strings.Contains(norm, "segoe"):
		return &asciiWidthSegoeUI
	case strings.Contains(norm, "yahei") || strings.Contains(norm, "雅黑") || strings.Contains(norm, "msyh"):
		return &asciiWidthMicrosoftYaHei
	case strings.Contains(norm, "times") || strings.Contains(norm, "georgia") || strings.Contains(norm, "garamond") || strings.Contains(norm, "palatino") || (!strings.Contains(norm, "sans") && strings.Contains(norm, "serif")):
		return &asciiWidthTimesNewRoman
	case strings.Contains(norm, "arial") || strings.Contains(norm, "helvetica") || strings.Contains(norm, "verdana") || strings.Contains(norm, "tahoma") || strings.Contains(norm, "liberationsans") || strings.Contains(norm, "dejavusans"):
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
			relX := (mg.X + mg.XOffset) - (cl.baseX + baseG.XOffset)
			mg.X = markX
			mg.XOffset = (x + baseG.XOffset + relX) - markX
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
		DrawOutlines: m.DrawOutlines,
	}
}

// convertBaseColorLayer 将底层COLR v0/v1彩色图层转换为带1-EM轮廓、渐变、裁切框与离屏复合组指令的SceneColorGlyphLayer
// 入参: fonts 字体目录（可为nil）, face 源字体面, cl 底层彩色字形图层
// 返回: SceneColorGlyphLayer 转换后的场景彩色图层, bool 是否转换成功
func convertBaseColorLayer(fonts *fontCatalog, face *basefont.Face, cl basefont.ColorGlyphLayer) (SceneColorGlyphLayer, bool) {
	if face == nil {
		return SceneColorGlyphLayer{}, false
	}
	if cl.LayerOp != basefont.ColorLayerDraw {
		layer := SceneColorGlyphLayer{
			Alpha:         cl.Alpha,
			CompositeMode: ColorGlyphCompositeMode(cl.CompositeMode),
			HasComposite:  cl.HasComposite,
			LayerOp:       ColorGlyphLayerOp(cl.LayerOp),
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
		return layer, true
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
		CompositeMode: ColorGlyphCompositeMode(cl.CompositeMode),
		HasComposite:  cl.HasComposite,
		LayerOp:       ColorGlyphLayerOp(cl.LayerOp),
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
		ext := &ScenePaintExtra{
			Spread: colrExtendToSpread(cl.Extend),
			Stops:  stops,
		}
		sp := &ScenePaint{Extra: ext}
		switch cl.PaintKind {
		case basefont.ColorPaintLinearGradient:
			sp.Kind = ScenePaintLinear
			ext.Start = gfxgo.Pt(cl.X0, cl.Y0)
			ext.End = gfxgo.Pt(cl.X1, cl.Y1)
		case basefont.ColorPaintRadialGradient:
			sp.Kind = ScenePaintRadial
			ext.Start = gfxgo.Pt(cl.X0, cl.Y0)
			ext.End = gfxgo.Pt(cl.X1, cl.Y1)
			ext.StartRadius = cl.R0
			ext.Radius = cl.R1
		case basefont.ColorPaintSweepGradient:
			sp.Kind = ScenePaintSweep
			ext.Start = gfxgo.Pt(cl.X0, cl.Y0)
			ext.StartAngle = cl.StartAngle
			ext.EndAngle = cl.EndAngle
		}
		layer.Paint = sp
		layer.StopUseForeground = useFg
	}
	return layer, true
}

// resolveVerticalGlyphMetrics 按字体GSUB竖排替换、vmtx步进、VORG/TSB与竖排标点规则计算单字形竖排布局度量
// 入参: face 字体面, gid 原始字形编号, r 字符码点, sizePt 字号pt, horzAdv 横排步进宽度pt, mode 竖排模式(eaVert或wordArtVert), lang OpenType语言系统或BCP47语言码
// 返回: verticalGlyphMetrics 与渲染器完全同步的竖排字形度量
func resolveVerticalGlyphMetrics(face *basefont.Face, gid uint16, r rune, sizePt, horzAdv float64, mode, lang string) verticalGlyphMetrics {
	if mode == "" {
		mode = "eaVert"
	}
	res := verticalGlyphMetrics{
		Face:        face,
		GID:         gid,
		Step:        sizePt * 1.12,
		HorzAdvance: horzAdv,
	}
	if face != nil && gid != 0 {
		if vGID, ok := face.VerticalGlyphForLang(gid, lang); ok && vGID != 0 && vGID != gid {
			res.GID = vGID
			res.UsedVertSub = true
		}
	}
	if face != nil && res.GID != 0 {
		if vAdv, ok := face.VerticalAdvance(res.GID); ok && vAdv > 0 {
			res.Step = vAdv * sizePt / 1000.0
		}
		if vOrig, ok := face.VerticalOriginY(res.GID); ok {
			res.VOriginY = vOrig
			res.HasVOrigin = true
		}
		if tsb, ok := face.VerticalTopSideBearing(res.GID); ok {
			res.TSB = tsb
			res.HasTSB = true
		}
	}
	if !res.UsedVertSub {
		res.PunctKind = verticalPunctStyle(r)
	}
	if !res.UsedVertSub && res.PunctKind == vertPunctNormal && (mode == "eaVert" || mode == "mongolianVert") && !isCJKRune(r) {
		res.RotateLatin = true
		if mode == "mongolianVert" || isMongolianRune(r) {
			if horzAdv > 0 {
				res.Step = horzAdv
			} else {
				res.Step = sizePt * 0.5
			}
		} else {
			res.Step = math.Max(horzAdv, sizePt*0.6)
		}
	}
	return res
}

// hasExtraOpenTypeGSUBFeatures 判断OpenTypeFeatures是否启用了除默认ccmp/rlig外的可选GSUB特性
// 入参: ot Run级OpenType高级排版特性（可为nil）
// 返回: bool 是否启用了额外GSUB特性
func hasExtraOpenTypeGSUBFeatures(ot *OpenTypeFeatures) bool {
	if ot == nil {
		return false
	}
	if ot.SmallCaps || ot.StylisticSetMask != 0 {
		return true
	}
	if ot.ContextualAlts != nil && *ot.ContextualAlts {
		return true
	}
	if lig := strings.TrimSpace(ot.Ligatures); lig != "" && !strings.EqualFold(lig, "none") {
		return true
	}
	if nf := strings.TrimSpace(ot.NumForm); strings.EqualFold(nf, "lining") || strings.EqualFold(nf, "oldstyle") {
		return true
	}
	if ns := strings.TrimSpace(ot.NumSpacing); strings.EqualFold(ns, "proportional") || strings.EqualFold(ns, "tabular") {
		return true
	}
	return false
}

// buildOpenTypeGSUBFeaturesWithLang 按脚本、可选语言标签与Run级OpenTypeFeatures构造待执行GSUB特性标签列表
// 入参: script OpenType脚本标签, ot Run级OpenType高级排版特性（可为nil）, lang BCP47或OpenType语言标签
// 返回: []string 有序GSUB特性标签切片
func buildOpenTypeGSUBFeaturesWithLang(script string, ot *OpenTypeFeatures, lang string) []string {
	var feats []string
	defaultCalt := false
	hasLang := strings.TrimSpace(lang) != ""
	switch script {
	case "arab":
		feats = append(feats, "rlig", "rclt", "jalt")
		defaultCalt = true
	case "dev2", "deva":
		if hasLang {
			feats = append(feats, "locl")
		}
		feats = append(feats, "ccmp", "nukt", "akhn", "rphf", "rkrf", "pref", "blwf", "abvf", "half", "pstf", "vatu", "cjct", "pres", "abvs", "blws", "psts", "haln")
		defaultCalt = true
	case "bng2", "beng", "tml2", "taml", "ory2", "orya", "mlm2", "mlym", "gjr2", "gujr", "gur2", "guru", "tel2", "telu", "knd2", "knda", "sinh":
		feats = append(feats, "locl", "ccmp", "nukt", "akhn", "rphf", "rkrf", "pref", "blwf", "abvf", "half", "pstf", "vatu", "cjct", "pres", "abvs", "blws", "psts", "haln")
		defaultCalt = true
	case "mym2", "mymr":
		feats = append(feats, "locl", "ccmp", "rphf", "pref", "blwf", "pstf", "pres", "abvs", "blws", "psts", "clig")
		defaultCalt = true
	case "khmr":
		feats = append(feats, "locl", "ccmp", "pref", "blwf", "abvf", "pstf", "cfar", "pres", "abvs", "blws", "psts", "clig")
		defaultCalt = true
	case "tibt":
		feats = append(feats, "locl", "ccmp", "abvs", "blws", "liga")
		defaultCalt = true
	case "mong":
		feats = append(feats, "locl", "ccmp", "isol", "init", "medi", "fina", "rlig")
		defaultCalt = true
	case "thai", "lao ", "lao":
		if hasLang {
			feats = append(feats, "locl")
		}
		feats = append(feats, "ccmp")
		defaultCalt = true
	case "latn", "cyrl", "grek":
		if hasLang {
			feats = append(feats, "locl")
		}
		feats = append(feats, "ccmp", "rlig")
		defaultCalt = true
	default:
		if hasLang {
			feats = append(feats, "locl")
		}
		feats = append(feats, "ccmp", "rlig")
	}
	enableCalt := defaultCalt
	if ot != nil && ot.ContextualAlts != nil {
		enableCalt = *ot.ContextualAlts
	}
	if enableCalt {
		feats = append(feats, "calt")
	}
	if ot != nil {
		lig := strings.ToLower(strings.TrimSpace(ot.Ligatures))
		if lig == "all" {
			feats = append(feats, "liga", "clig", "dlig", "hlig")
		} else if lig != "" && lig != "none" {
			if strings.Contains(lig, "standard") {
				feats = append(feats, "liga")
			}
			if strings.Contains(lig, "contextual") {
				feats = append(feats, "clig")
			}
			if strings.Contains(lig, "discretional") || strings.Contains(lig, "discretionary") {
				feats = append(feats, "dlig")
			}
			if strings.Contains(lig, "historical") {
				feats = append(feats, "hlig")
			}
		}
		switch strings.ToLower(strings.TrimSpace(ot.NumForm)) {
		case "lining":
			feats = append(feats, "lnum")
		case "oldstyle":
			feats = append(feats, "onum")
		}
		switch strings.ToLower(strings.TrimSpace(ot.NumSpacing)) {
		case "proportional":
			feats = append(feats, "pnum")
		case "tabular":
			feats = append(feats, "tnum")
		}
		if ot.SmallCaps {
			feats = append(feats, "smcp")
		}
		if mask := ot.StylisticSetMask; mask != 0 {
			for i := 0; i < 20; i++ {
				if mask&(1<<uint(i)) != 0 {
					feats = append(feats, openTypeStylisticSetTags[i])
				}
			}
		}
	}
	return feats
}

// classifyComplexOpenTypeScript 判断码点所属强复杂OpenType脚本标签（阿语/希伯来/泰文/天城文/古吉拉特/果鲁穆奇/泰卢固/卡纳达/僧伽罗/蒙古文与USE脚本）
// 入参: r Unicode码点
// 返回: string 复杂脚本标签，非复杂脚本返回空串
func classifyComplexOpenTypeScript(r rune) string {
	if isArabicRune(r) {
		return "arab"
	}
	if isHebrewRune(r) {
		return "hebr"
	}
	if isDevanagariRune(r) {
		return "dev2"
	}
	if isBengaliRune(r) {
		return "bng2"
	}
	if isGurmukhiRune(r) {
		return "gur2"
	}
	if isGujaratiRune(r) {
		return "gjr2"
	}
	if isOriyaRune(r) {
		return "ory2"
	}
	if isTamilRune(r) {
		return "tml2"
	}
	if isTeluguRune(r) {
		return "tel2"
	}
	if isKannadaRune(r) {
		return "knd2"
	}
	if isMalayalamRune(r) {
		return "mlm2"
	}
	if isSinhalaRune(r) {
		return "sinh"
	}
	if isMyanmarRune(r) {
		return "mym2"
	}
	if isKhmerRune(r) {
		return "khmr"
	}
	if isTibetanRune(r) {
		return "tibt"
	}
	if isThaiRune(r) {
		return "thai"
	}
	if isLaoRune(r) {
		return "lao "
	}
	if isMongolianRune(r) {
		return "mong"
	}
	return ""
}

// isVariationSelectorRune 判断码点是否为Unicode变体选择符（UVS U+FE00..U+FE0F或CJK IVS U+E0100..U+E01EF）
// 入参: r Unicode码点
// 返回: bool 是否为变体选择符
func isVariationSelectorRune(r rune) bool {
	return (r >= 0xFE00 && r <= 0xFE0F) || (r >= 0xE0100 && r <= 0xE01EF)
}

// isEmojiRegionalIndicator 判断码点是否为Emoji国旗区域指示符（U+1F1E6..U+1F1FF）
// 入参: r Unicode码点
// 返回: bool 是否为区域指示符
func isEmojiRegionalIndicator(r rune) bool {
	return r >= 0x1F1E6 && r <= 0x1F1FF
}

// classifyBasicOpenTypeScript 识别非复杂文字码点对应的OpenType基本脚本标签（hani/cyrl/grek/latn）
// 入参: r Unicode码点
// 返回: string 基本脚本标签，数字或标点等中性字符返回空串
func classifyBasicOpenTypeScript(r rune) string {
	if isCJKRune(r) {
		return "hani"
	}
	if unicode.Is(unicode.Cyrillic, r) {
		return "cyrl"
	}
	if unicode.Is(unicode.Greek, r) {
		return "grek"
	}
	if unicode.IsLetter(r) {
		return "latn"
	}
	return ""
}

// complexMarkVerticalDir 返回阿拉伯文、泰文、天城文及USE复杂脚本非间隔附标的堆叠方向（+1上方、-1下方、0非目标附标）
// 入参: r 附标Unicode码点
// 返回: int 垂直堆叠方向
func complexMarkVerticalDir(r rune) int {
	switch {
	case (r >= 0x0610 && r <= 0x061A) || (r >= 0x064B && r <= 0x065F) || r == 0x0670 || (r >= 0x06D6 && r <= 0x06ED):
		switch r {
		case 0x064D, 0x0650, 0x0655, 0x0656, 0x065C, 0x06EA, 0x06ED:
			return -1
		default:
			return 1
		}
	case r == 0x0E31 || (r >= 0x0E34 && r <= 0x0E3A) || (r >= 0x0E47 && r <= 0x0E4E):
		if r >= 0x0E38 && r <= 0x0E3A {
			return -1
		}
		return 1
	case r == 0x0EB1 || (r >= 0x0EB4 && r <= 0x0EBC) || (r >= 0x0EC8 && r <= 0x0ECD):
		if (r >= 0x0EB8 && r <= 0x0EBA) || r == 0x0EBC {
			return -1
		}
		return 1
	case (r >= 0x0900 && r <= 0x0902) || r == 0x093A || r == 0x093C || (r >= 0x0941 && r <= 0x0948) || r == 0x094D || (r >= 0x0951 && r <= 0x0957) || r == 0x0962 || r == 0x0963:
		switch r {
		case 0x093C, 0x0941, 0x0942, 0x0943, 0x0944, 0x094D, 0x0952, 0x0956, 0x0957, 0x0962, 0x0963:
			return -1
		default:
			return 1
		}
	case r == 0x0981 || r == 0x09BC || (r >= 0x09C1 && r <= 0x09C4) || r == 0x09CD || r == 0x09E2 || r == 0x09E3:
		if r == 0x0981 {
			return 1
		}
		return -1
	case r == 0x0A01 || r == 0x0A02 || r == 0x0A3C || (r >= 0x0A41 && r <= 0x0A4D) || r == 0x0A51 || r == 0x0A70 || r == 0x0A71 || r == 0x0A75:
		if r == 0x0A3C || r == 0x0A41 || r == 0x0A42 || r == 0x0A4D || r == 0x0A75 {
			return -1
		}
		return 1
	case r == 0x0A81 || r == 0x0A82 || r == 0x0ABC || (r >= 0x0AC1 && r <= 0x0AC8) || r == 0x0ACD || r == 0x0AE2 || r == 0x0AE3:
		if r == 0x0ABC || (r >= 0x0AC1 && r <= 0x0AC4) || r == 0x0ACD || r == 0x0AE2 || r == 0x0AE3 {
			return -1
		}
		return 1
	case r == 0x0B82 || r == 0x0BC0 || r == 0x0BCD:
		return 1
	case (r >= 0x0C3E && r <= 0x0C40) || (r >= 0x0C46 && r <= 0x0C4D) || r == 0x0C55 || r == 0x0C56:
		if r == 0x0C56 || r == 0x0C4D {
			return -1
		}
		return 1
	case r == 0x0CBC || r == 0x0CBF || r == 0x0CC6 || r == 0x0CCC || r == 0x0CCD:
		if r == 0x0CBC || r == 0x0CCD {
			return -1
		}
		return 1
	case r == 0x0DCA || (r >= 0x0DD2 && r <= 0x0DD6):
		if r == 0x0DD4 || r == 0x0DD6 {
			return -1
		}
		return 1
	case (r >= 0x102D && r <= 0x1030) || (r >= 0x1032 && r <= 0x1037) || r == 0x1039 || r == 0x103A || r == 0x103D || r == 0x103E:
		if r == 0x102F || r == 0x1030 || r == 0x1037 || r == 0x103D || r == 0x103E {
			return -1
		}
		return 1
	case (r >= 0x17B7 && r <= 0x17BD) || r == 0x17C6 || (r >= 0x17C9 && r <= 0x17D3) || r == 0x17DD:
		if r >= 0x17BB && r <= 0x17BD {
			return -1
		}
		return 1
	case (r >= 0x0F71 && r <= 0x0F84) || (r >= 0x0F8D && r <= 0x0FBC):
		if r == 0x0F71 || r == 0x0F74 || r == 0x0F75 || (r >= 0x0F8D && r <= 0x0FBC) {
			return -1
		}
		return 1
	}
	return 0
}

// isDevanagariConsonant 判断码点是否为天城文辅音字母
// 入参: r Unicode码点
// 返回: bool 是否为天城文辅音
func isDevanagariConsonant(r rune) bool {
	return (r >= 0x0915 && r <= 0x0939) || (r >= 0x0958 && r <= 0x095F)
}

// isUSEBaseConsonant 判断码点是否为指定Indic或USE复杂脚本的基辅音字母
// 入参: script OpenType脚本标签, r Unicode码点
// 返回: bool 是否为基辅音
func isUSEBaseConsonant(script string, r rune) bool {
	switch script {
	case "dev2", "deva":
		return isDevanagariConsonant(r)
	case "bng2", "beng":
		return (r >= 0x0995 && r <= 0x09B9) || (r >= 0x09DC && r <= 0x09DF) || r == 0x09F0 || r == 0x09F1
	case "gur2", "guru":
		return (r >= 0x0A15 && r <= 0x0A39) || (r >= 0x0A59 && r <= 0x0A5E)
	case "gjr2", "gujr":
		return r >= 0x0A95 && r <= 0x0AB9
	case "ory2", "orya":
		return (r >= 0x0B15 && r <= 0x0B39) || r == 0x0B5C || r == 0x0B5D || r == 0x0B5F || r == 0x0B71
	case "tml2", "taml":
		return r >= 0x0B95 && r <= 0x0BB9
	case "tel2", "telu":
		return (r >= 0x0C15 && r <= 0x0C39) || (r >= 0x0C58 && r <= 0x0C5A)
	case "knd2", "knda":
		return (r >= 0x0C95 && r <= 0x0CB9) || r == 0x0CDE
	case "mlm2", "mlym":
		return r >= 0x0D15 && r <= 0x0D3A
	case "sinh":
		return r >= 0x0D9A && r <= 0x0DC6
	case "mym2", "mymr":
		return (r >= 0x1000 && r <= 0x1021) || r == 0x103F || (r >= 0x1050 && r <= 0x1055) || (r >= 0x105A && r <= 0x105D) || r == 0x1061 || r == 0x1065 || r == 0x1066 || (r >= 0x106E && r <= 0x1070) || (r >= 0x1075 && r <= 0x1081) || r == 0x108E
	case "khmr":
		return r >= 0x1780 && r <= 0x17A2
	case "tibt":
		return r >= 0x0F40 && r <= 0x0F6C
	default:
		return false
	}
}

// indicScriptRa 判断码点是否为指定Indic/USE脚本触发Reph或Rakar的Ra辅音
// 入参: script OpenType脚本标签, r Unicode码点
// 返回: bool 是否为Ra辅音
func indicScriptRa(script string, r rune) bool {
	switch script {
	case "dev2", "deva":
		return r == 0x0930
	case "bng2", "beng":
		return r == 0x09B0 || r == 0x09F0
	case "gur2", "guru":
		return r == 0x0A30
	case "gjr2", "gujr":
		return r == 0x0AB0
	case "ory2", "orya":
		return r == 0x0B30
	case "tel2", "telu":
		return r == 0x0C30
	case "knd2", "knda":
		return r == 0x0CB0
	case "mlm2", "mlym":
		return r == 0x0D30
	case "sinh":
		return r == 0x0DBB
	default:
		return false
	}
}

// indicSupportsReph 判断指定Indic/USE脚本是否启用音节首Ra+Halant重排Reph
// 入参: script OpenType脚本标签
// 返回: bool 是否支持Reph重排
func indicSupportsReph(script string) bool {
	switch script {
	case "dev2", "deva", "bng2", "beng", "gjr2", "gujr", "ory2", "orya", "knd2", "knda", "mlm2", "mlym", "sinh":
		return true
	default:
		return false
	}
}

// isIndicSyllableModifier 判断码点是否为Indic/USE音节尾部修饰符（Anusvara/Chandrabindu/Visarga等）
// 入参: script OpenType脚本标签, r Unicode码点
// 返回: bool 是否为音节尾部修饰符
func isIndicSyllableModifier(script string, r rune) bool {
	switch script {
	case "dev2", "deva":
		return r >= 0x0900 && r <= 0x0903
	case "bng2", "beng":
		return r >= 0x0981 && r <= 0x0983
	case "gur2", "guru":
		return (r >= 0x0A01 && r <= 0x0A03) || r == 0x0A70 || r == 0x0A71
	case "gjr2", "gujr":
		return r >= 0x0A81 && r <= 0x0A83
	case "ory2", "orya":
		return r >= 0x0B01 && r <= 0x0B03
	case "tml2", "taml":
		return r == 0x0B82 || r == 0x0B83
	case "tel2", "telu":
		return r >= 0x0C00 && r <= 0x0C04
	case "knd2", "knda":
		return r >= 0x0C80 && r <= 0x0C83
	case "mlm2", "mlym":
		return r >= 0x0D00 && r <= 0x0D03
	case "sinh":
		return r == 0x0D82 || r == 0x0D83
	case "khmr":
		return r == 0x17C6 || r == 0x17C7 || r == 0x17C8
	case "mym2", "mymr":
		return r == 0x1036 || r == 0x1037 || r == 0x1038
	default:
		return false
	}
}

// useClusterRole 返回Indic/USE复杂脚本字符在音节聚类中的结构角色（1基辅音、2连字符/Halant、3Nukta、4左置元音、5左置介音、6藏文下加字、7藏文下元音、8藏文上元音）
// 入参: script OpenType脚本标签, r Unicode码点
// 返回: uint8 USE结构角色编号
func useClusterRole(script string, r rune) uint8 {
	if isUSEBaseConsonant(script, r) {
		return 1
	}
	switch script {
	case "dev2", "deva":
		switch r {
		case 0x094D:
			return 2
		case 0x093C:
			return 3
		case 0x093F, 0x094E:
			return 4
		}
	case "bng2", "beng":
		switch r {
		case 0x09CD:
			return 2
		case 0x09BC:
			return 3
		case 0x09BF, 0x09C7, 0x09C8:
			return 4
		}
	case "gur2", "guru":
		switch r {
		case 0x0A4D:
			return 2
		case 0x0A3C:
			return 3
		case 0x0A3F:
			return 4
		}
	case "gjr2", "gujr":
		switch r {
		case 0x0ACD:
			return 2
		case 0x0ABC:
			return 3
		case 0x0ABF:
			return 4
		}
	case "tml2", "taml":
		switch r {
		case 0x0BCD:
			return 2
		case 0x0BC6, 0x0BC7, 0x0BC8:
			return 4
		}
	case "ory2", "orya":
		switch r {
		case 0x0B4D:
			return 2
		case 0x0B3C:
			return 3
		case 0x0B47:
			return 4
		}
	case "tel2", "telu":
		if r == 0x0C4D {
			return 2
		}
	case "knd2", "knda":
		switch r {
		case 0x0CCD:
			return 2
		case 0x0CBC:
			return 3
		}
	case "mlm2", "mlym":
		switch r {
		case 0x0D4D:
			return 2
		case 0x0D46, 0x0D47, 0x0D48:
			return 4
		}
	case "sinh":
		switch r {
		case 0x0DCA:
			return 2
		case 0x0DD9, 0x0DDB:
			return 4
		}
	case "mym2", "mymr":
		switch r {
		case 0x1039:
			return 2
		case 0x1031, 0x1084:
			return 4
		case 0x103C:
			return 5
		}
	case "khmr":
		switch r {
		case 0x17D2:
			return 2
		case 0x17C1, 0x17C2, 0x17C3:
			return 4
		}
	case "tibt":
		switch {
		case r >= 0x0F90 && r <= 0x0FBC:
			return 6
		case r == 0x0F71 || r == 0x0F74 || r == 0x0F75:
			return 7
		case (r >= 0x0F72 && r <= 0x0F73) || (r >= 0x0F7A && r <= 0x0F81):
			return 8
		}
	}
	return 0
}

// decomposeUSESplitVowel 将孟加拉/泰米尔/奥里亚/泰卢固/卡纳达/马拉雅拉姆/僧伽罗/高棉/缅甸的两段或三段式分裂元音拆分为规范组成码点
// 入参: script OpenType脚本标签, r 待检测元音码点
// 返回: [3]rune 拆分后的组成码点数组, int 有效码点数量（0表示非分裂元音）
func decomposeUSESplitVowel(script string, r rune) ([3]rune, int) {
	switch script {
	case "bng2", "beng":
		switch r {
		case 0x09CB:
			return [3]rune{0x09C7, 0x09BE}, 2
		case 0x09CC:
			return [3]rune{0x09C7, 0x09D7}, 2
		}
	case "tml2", "taml":
		switch r {
		case 0x0BCA:
			return [3]rune{0x0BC6, 0x0BBE}, 2
		case 0x0BCB:
			return [3]rune{0x0BC7, 0x0BBE}, 2
		case 0x0BCC:
			return [3]rune{0x0BC6, 0x0BD7}, 2
		}
	case "ory2", "orya":
		switch r {
		case 0x0B48:
			return [3]rune{0x0B47, 0x0B56}, 2
		case 0x0B4B:
			return [3]rune{0x0B47, 0x0B3E}, 2
		case 0x0B4C:
			return [3]rune{0x0B47, 0x0B57}, 2
		}
	case "tel2", "telu":
		if r == 0x0C48 {
			return [3]rune{0x0C46, 0x0C56}, 2
		}
	case "knd2", "knda":
		switch r {
		case 0x0CC0:
			return [3]rune{0x0CBF, 0x0CD5}, 2
		case 0x0CC7:
			return [3]rune{0x0CC6, 0x0CD5}, 2
		case 0x0CC8:
			return [3]rune{0x0CC6, 0x0CD6}, 2
		case 0x0CCA:
			return [3]rune{0x0CC6, 0x0CC2}, 2
		case 0x0CCB:
			return [3]rune{0x0CC6, 0x0CC2, 0x0CD5}, 3
		}
	case "mlm2", "mlym":
		switch r {
		case 0x0D4A:
			return [3]rune{0x0D46, 0x0D3E}, 2
		case 0x0D4B:
			return [3]rune{0x0D47, 0x0D3E}, 2
		case 0x0D4C:
			return [3]rune{0x0D46, 0x0D57}, 2
		}
	case "sinh":
		switch r {
		case 0x0DDA:
			return [3]rune{0x0DD9, 0x0DCA}, 2
		case 0x0DDC:
			return [3]rune{0x0DD9, 0x0DCF}, 2
		case 0x0DDD:
			return [3]rune{0x0DD9, 0x0DCF, 0x0DCA}, 3
		case 0x0DDE:
			return [3]rune{0x0DD9, 0x0DDF}, 2
		}
	case "khmr":
		switch r {
		case 0x17BE, 0x17BF, 0x17C0, 0x17C5:
			return [3]rune{0x17C1, r}, 2
		case 0x17C4:
			return [3]rune{0x17C1, 0x17B6}, 2
		}
	case "mym2", "mymr":
		if r == 0x1026 {
			return [3]rune{0x1025, 0x102E}, 2
		}
	}
	return [3]rune{}, 0
}

// decomposeAndReorderThaiSaraAm 按OpenType泰文规则将SARA AM(U+0E33)分解为NIKHAHIT(U+0E4D)+SARA AA(U+0E32)并将前置声调重排至两者之间
// 入参: runes 泰文片段逻辑顺序码点切片, allowSplit 判断字体是否支持拆分目标码点的可选回调（nil表示允许）
// 返回: []rune 分解并重排后的泰文码点切片, []int 各产出码点回溯至原runes的下标切片
func decomposeAndReorderThaiSaraAm(runes []rune, allowSplit func(r rune) bool) ([]rune, []int) {
	canDecompose := allowSplit == nil || (allowSplit(0x0E4D) && allowSplit(0x0E32))
	if !canDecompose {
		orig := make([]int, len(runes))
		for i := range runes {
			orig[i] = i
		}
		return append([]rune(nil), runes...), orig
	}
	outRunes := make([]rune, 0, len(runes)+2)
	outOrig := make([]int, 0, len(runes)+2)
	for i, r := range runes {
		if r != 0x0E33 {
			outRunes = append(outRunes, r)
			outOrig = append(outOrig, i)
			continue
		}
		toneStart := len(outRunes)
		for toneStart > 0 && outRunes[toneStart-1] >= 0x0E48 && outRunes[toneStart-1] <= 0x0E4B {
			toneStart--
		}
		if toneStart < len(outRunes) {
			tones := append([]rune(nil), outRunes[toneStart:]...)
			toneOrig := append([]int(nil), outOrig[toneStart:]...)
			outRunes = outRunes[:toneStart]
			outOrig = outOrig[:toneStart]
			outRunes = append(outRunes, 0x0E4D)
			outOrig = append(outOrig, i)
			outRunes = append(outRunes, tones...)
			outOrig = append(outOrig, toneOrig...)
			outRunes = append(outRunes, 0x0E32)
			outOrig = append(outOrig, i)
		} else {
			outRunes = append(outRunes, 0x0E4D, 0x0E32)
			outOrig = append(outOrig, i, i)
		}
	}
	return outRunes, outOrig
}

// decomposeAndReorderLaoAm 按OpenType老挝文规则将AM(U+0EB3)分解为NIGGAHITA(U+0ECD)+AA(U+0EB2)并将前置声调重排至两者之间
// 入参: runes 老挝文片段逻辑顺序码点切片, allowSplit 判断字体是否支持拆分目标码点的可选回调（nil表示允许）
// 返回: []rune 分解并重排后的老挝文码点切片, []int 各产出码点回溯至原runes的下标切片
func decomposeAndReorderLaoAm(runes []rune, allowSplit func(r rune) bool) ([]rune, []int) {
	canDecompose := allowSplit == nil || (allowSplit(0x0ECD) && allowSplit(0x0EB2))
	if !canDecompose {
		orig := make([]int, len(runes))
		for i := range runes {
			orig[i] = i
		}
		return append([]rune(nil), runes...), orig
	}
	outRunes := make([]rune, 0, len(runes)+2)
	outOrig := make([]int, 0, len(runes)+2)
	for i, r := range runes {
		if r != 0x0EB3 {
			outRunes = append(outRunes, r)
			outOrig = append(outOrig, i)
			continue
		}
		toneStart := len(outRunes)
		for toneStart > 0 && outRunes[toneStart-1] >= 0x0EC8 && outRunes[toneStart-1] <= 0x0ECB {
			toneStart--
		}
		if toneStart < len(outRunes) {
			tones := append([]rune(nil), outRunes[toneStart:]...)
			toneOrig := append([]int(nil), outOrig[toneStart:]...)
			outRunes = outRunes[:toneStart]
			outOrig = outOrig[:toneStart]
			outRunes = append(outRunes, 0x0ECD)
			outOrig = append(outOrig, i)
			outRunes = append(outRunes, tones...)
			outOrig = append(outOrig, toneOrig...)
			outRunes = append(outRunes, 0x0EB2)
			outOrig = append(outOrig, i)
		} else {
			outRunes = append(outRunes, 0x0ECD, 0x0EB2)
			outOrig = append(outOrig, i, i)
		}
	}
	return outRunes, outOrig
}

// reorderTibetanSyllables 参照OpenType藏文整形规范将音节内的下加字、下元音与上元音按结构角色重排
// 入参: runes 藏文片段逻辑顺序码点切片
// 返回: []int 重排后的原始索引顺序切片
func reorderTibetanSyllables(runes []rune) []int {
	n := len(runes)
	order := make([]int, n)
	for i := 0; i < n; i++ {
		order[i] = i
	}
	if n <= 1 {
		return order
	}
	for i := 0; i < n; {
		if useClusterRole("tibt", runes[order[i]]) != 1 {
			i++
			continue
		}
		j := i + 1
		for j < n && useClusterRole("tibt", runes[order[j]]) >= 6 {
			j++
		}
		if j-i > 2 {
			sub := order[i+1 : j]
			for a := 1; a < len(sub); a++ {
				key := sub[a]
				keyRole := useClusterRole("tibt", runes[key])
				b := a - 1
				for b >= 0 && useClusterRole("tibt", runes[sub[b]]) > keyRole {
					sub[b+1] = sub[b]
					b--
				}
				sub[b+1] = key
			}
		}
		i = j
	}
	return order
}

// planComplexSyllables 对Indic/USE脚本执行音节划分状态机并逐字形分配特征位掩码（支持Eyelash Ra、ZWNJ/ZWJ、Reph、Robat、Coeng+Ro/cfar与Kinzi）
// 入参: script OpenType脚本标签, runes 逻辑顺序码点切片, allowSplit 分裂元音允许回调（nil表示全部允许）
// 返回: []complexSyllableGlyph 带音节编号、角色标记与逐字形Feature Mask的规划字形切片
func planComplexSyllables(script string, runes []rune, allowSplit func(orig rune, parts []rune) bool) []complexSyllableGlyph {
	if len(runes) == 0 {
		return nil
	}
	expanded := make([]complexSyllableGlyph, 0, len(runes)+2)
	for i, r := range runes {
		if parts, cnt := decomposeUSESplitVowel(script, r); cnt > 0 && (allowSplit == nil || allowSplit(r, parts[:cnt])) {
			for j := 0; j < cnt; j++ {
				expanded = append(expanded, complexSyllableGlyph{origIdx: i, r: parts[j], dupSource: j > 0})
			}
			continue
		}
		expanded = append(expanded, complexSyllableGlyph{origIdx: i, r: r, isJoinCtrl: r == 0x200C || r == 0x200D})
	}
	n := len(expanded)
	if script == "tibt" {
		rs := make([]rune, n)
		for i := range expanded {
			rs[i] = expanded[i].r
		}
		order := reorderTibetanSyllables(rs)
		out := make([]complexSyllableGlyph, n)
		syl := uint16(1)
		for i, idx := range order {
			g := expanded[idx]
			if i > 0 && useClusterRole(script, g.r) == 1 {
				syl++
			}
			g.syllable = syl
			out[i] = g
		}
		return out
	}
	var sylID uint16
	for i := 0; i < n; {
		sylID++
		role := useClusterRole(script, expanded[i].r)
		if role != 1 {
			expanded[i].syllable = sylID
			i++
			continue
		}
		cStart := i
		cEnd := i + 1
		for cEnd < n {
			r := expanded[cEnd].r
			rr := useClusterRole(script, r)
			if rr == 1 {
				if cEnd >= 2 && useClusterRole(script, expanded[cEnd-1].r) == 2 && !expanded[cEnd-1].dupSource {
					cEnd++
					continue
				}
				if cEnd >= 3 && (expanded[cEnd-1].r == 0x200D || expanded[cEnd-1].r == 0x200C) && useClusterRole(script, expanded[cEnd-2].r) == 2 && !expanded[cEnd-2].dupSource {
					cEnd++
					continue
				}
				break
			}
			if (script == "mym2" || script == "mymr") && r == 0x103A {
				cEnd++
				continue
			}
			if script == "khmr" && r == 0x17CC {
				cEnd++
				continue
			}
			if r == 0x200C || r == 0x200D {
				if (cEnd > cStart && useClusterRole(script, expanded[cEnd-1].r) == 2 && !expanded[cEnd-1].dupSource) || (cEnd+1 < n && useClusterRole(script, expanded[cEnd+1].r) == 1) {
					cEnd++
					continue
				}
				break
			}
			if rr != 0 || unicode.Is(unicode.Mn, r) || unicode.Is(unicode.Mc, r) || isIndicSyllableModifier(script, r) {
				cEnd++
				continue
			}
			break
		}
		for k := cStart; k < cEnd; k++ {
			expanded[k].syllable = sylID
			r := expanded[k].r
			if r == 0x200C || r == 0x200D {
				expanded[k].isJoinCtrl = true
			}
			if isIndicSyllableModifier(script, r) {
				expanded[k].isModifier = true
			}
			switch useClusterRole(script, r) {
			case 2:
				expanded[k].isHalant = true
			case 3:
				expanded[k].isNukta = true
			case 4:
				expanded[k].isPreVowel = true
			case 5:
				expanded[k].isPreMedial = true
			}
			if script == "khmr" && r == 0x17CC {
				expanded[k].isRobat = true
				expanded[k].mask |= otMaskRphf | otMaskAbvf
			}
		}
		bodyStart := cStart
		if (script == "mym2" || script == "mymr") && cStart+3 < cEnd && (expanded[cStart].r == 0x1004 || expanded[cStart].r == 0x101B || expanded[cStart].r == 0x105A) && expanded[cStart+1].r == 0x103A && expanded[cStart+2].r == 0x1039 && isUSEBaseConsonant(script, expanded[cStart+3].r) {
			for j := cStart; j < cStart+3; j++ {
				expanded[j].isKinzi = true
				expanded[j].mask |= otMaskRphf
			}
			bodyStart = cStart + 3
		} else if indicSupportsReph(script) && cStart+2 < cEnd && indicScriptRa(script, expanded[cStart].r) && expanded[cStart+1].isHalant {
			if expanded[cStart+2].r == 0x200D {
				expanded[cStart].mask |= otMaskHalf
				expanded[cStart+1].mask |= otMaskHalf
				bodyStart = cStart + 3
			} else if expanded[cStart+2].r == 0x200C {
				bodyStart = cStart + 3
			} else if isUSEBaseConsonant(script, expanded[cStart+2].r) {
				expanded[cStart].isReph = true
				expanded[cStart+1].isReph = true
				expanded[cStart].mask |= otMaskRphf
				expanded[cStart+1].mask |= otMaskRphf
				bodyStart = cStart + 2
			}
		}
		basePos := bodyStart
		if script == "khmr" || script == "mym2" || script == "mymr" {
			for k := bodyStart; k < cEnd; k++ {
				if isUSEBaseConsonant(script, expanded[k].r) {
					basePos = k
					break
				}
			}
		} else {
			lastCons := bodyStart
			for k := bodyStart; k < cEnd; k++ {
				if isUSEBaseConsonant(script, expanded[k].r) {
					if k >= bodyStart+2 && expanded[k-1].isHalant && indicScriptRa(script, expanded[k].r) && (script == "dev2" || script == "deva" || script == "gjr2" || script == "gujr" || script == "bng2" || script == "beng" || script == "ory2" || script == "orya") {
						continue
					}
					lastCons = k
				}
			}
			basePos = lastCons
		}
		if basePos >= cStart && basePos < cEnd {
			expanded[basePos].isBase = true
		}
		hasKhmerCoengRo := false
		for k := bodyStart; k < cEnd; k++ {
			if expanded[k].isJoinCtrl {
				continue
			}
			if script == "khmr" {
				if expanded[k].r == 0x17D2 && k+1 < cEnd && expanded[k+1].r == 0x179A {
					expanded[k].isPreSub = true
					expanded[k+1].isPreSub = true
					expanded[k].mask |= otMaskPref
					expanded[k+1].mask |= otMaskPref
					hasKhmerCoengRo = true
					k++
					continue
				}
				if expanded[k].r == 0x17D2 && k+1 < cEnd && isUSEBaseConsonant(script, expanded[k+1].r) {
					expanded[k].mask |= otMaskBlwf | otMaskPstf
					expanded[k+1].mask |= otMaskBlwf | otMaskPstf
					k++
					continue
				}
				if hasKhmerCoengRo && k > basePos {
					expanded[k].mask |= otMaskCfar
				}
				continue
			}
			if script == "mym2" || script == "mymr" {
				if expanded[k].isPreMedial {
					expanded[k].mask |= otMaskPref
				} else if k > basePos {
					expanded[k].mask |= otMaskBlwf | otMaskPstf | otMaskAbvf
				}
				continue
			}
			if k < basePos {
				zwnjAfter := false
				zwjAfter := false
				if k+1 < cEnd && expanded[k+1].isHalant {
					if k+2 < cEnd && expanded[k+2].r == 0x200C {
						zwnjAfter = true
					} else if k+2 < cEnd && expanded[k+2].r == 0x200D {
						zwjAfter = true
					}
				} else if expanded[k].isHalant && k+1 < cEnd {
					if expanded[k+1].r == 0x200C {
						zwnjAfter = true
					} else if expanded[k+1].r == 0x200D {
						zwjAfter = true
					}
				}
				if !zwnjAfter {
					expanded[k].mask |= otMaskHalf
					if !zwjAfter {
						expanded[k].mask |= otMaskCjct | otMaskRkrf | otMaskVatu
					}
				}
			} else if k > basePos {
				zwnjAfter := k+1 < cEnd && expanded[k+1].r == 0x200C
				if !zwnjAfter {
					expanded[k].mask |= otMaskBlwf | otMaskAbvf | otMaskPstf | otMaskPref | otMaskRkrf | otMaskVatu | otMaskCjct
				}
			} else {
				expanded[k].mask |= otMaskRkrf | otMaskVatu | otMaskCjct
			}
		}
		if script == "khmr" && hasKhmerCoengRo {
			for k := basePos + 1; k < cEnd; k++ {
				if !expanded[k].isPreSub {
					expanded[k].mask |= otMaskCfar
				}
			}
		}
		i = cEnd
	}
	return expanded
}

// shapeComplexSyllablesMasked 对Indic/USE规划音节执行基础形态掩码阶段、音节内最终重排与呈现形态阶段
// 入参: f 字体面, script OpenType脚本标签, lang 语言标签, plan 音节规划切片, ot Run级OpenType高级特性
// 返回: []basefont.ShapedGlyph 完成分阶段掩码替换与重排的字形序列, []int 与阶段三视觉顺序对齐的plan原始索引切片
func shapeComplexSyllablesMasked(f *basefont.Face, script, lang string, plan []complexSyllableGlyph, ot *OpenTypeFeatures) ([]basefont.ShapedGlyph, []int) {
	if len(plan) == 0 {
		return nil, nil
	}
	items := make([]basefont.ShapedGlyph, 0, len(plan))
	stage3Bar := make([]uint16, len(plan))
	barrier := uint16(1)
	s3Bar := uint16(1)
	for idx, pg := range plan {
		if pg.isJoinCtrl {
			barrier++
			if pg.r == 0x200C {
				s3Bar++
			} else {
				prevSyl, nextSyl := uint16(0), uint16(0)
				for p := idx - 1; p >= 0; p-- {
					if !plan[p].isJoinCtrl {
						prevSyl = plan[p].syllable
						break
					}
				}
				for q := idx + 1; q < len(plan); q++ {
					if !plan[q].isJoinCtrl {
						nextSyl = plan[q].syllable
						break
					}
				}
				if prevSyl == 0 || nextSyl == 0 || prevSyl != nextSyl {
					s3Bar++
				}
			}
			stage3Bar[idx] = s3Bar
			continue
		}
		stage3Bar[idx] = s3Bar
		items = append(items, basefont.ShapedGlyph{
			GID:         pg.gid,
			SourceIndex: idx,
			SourceEnd:   idx + 1,
			CompIndex:   -1,
			Mask:        pg.mask,
			Syllable:    pg.syllable,
			Barrier:     barrier,
		})
	}
	if len(items) == 0 {
		return nil, nil
	}
	hasLang := strings.TrimSpace(lang) != ""
	var basicSpecs []basefont.MaskedFeatureSpec
	if hasLang {
		basicSpecs = append(basicSpecs, basefont.MaskedFeatureSpec{Tag: "locl", Mask: 0})
	}
	basicSpecs = append(basicSpecs, basefont.MaskedFeatureSpec{Tag: "ccmp", Mask: 0})
	switch script {
	case "khmr":
		basicSpecs = append(basicSpecs,
			basefont.MaskedFeatureSpec{Tag: "pref", Mask: otMaskPref, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "blwf", Mask: otMaskBlwf, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "abvf", Mask: otMaskAbvf, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "pstf", Mask: otMaskPstf, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "cfar", Mask: otMaskCfar, SyllableOnly: true},
		)
	case "mym2", "mymr":
		basicSpecs = append(basicSpecs,
			basefont.MaskedFeatureSpec{Tag: "rphf", Mask: otMaskRphf, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "pref", Mask: otMaskPref, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "blwf", Mask: otMaskBlwf, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "pstf", Mask: otMaskPstf, SyllableOnly: true},
		)
	case "tibt":
		basicSpecs = append(basicSpecs,
			basefont.MaskedFeatureSpec{Tag: "abvs", Mask: 0, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "blws", Mask: 0, SyllableOnly: true},
		)
	default:
		basicSpecs = append(basicSpecs,
			basefont.MaskedFeatureSpec{Tag: "nukt", Mask: 0, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "akhn", Mask: 0, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "rphf", Mask: otMaskRphf, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "rkrf", Mask: otMaskRkrf, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "pref", Mask: otMaskPref, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "blwf", Mask: otMaskBlwf, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "abvf", Mask: otMaskAbvf, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "half", Mask: otMaskHalf, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "pstf", Mask: otMaskPstf, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "vatu", Mask: otMaskVatu, SyllableOnly: true},
			basefont.MaskedFeatureSpec{Tag: "cjct", Mask: otMaskCjct, SyllableOnly: true},
		)
	}
	items = f.ApplyGSUBMaskedForLang(script, lang, items, basicSpecs...)
	for i := range items {
		s0 := items[i].SourceIndex
		if s0 >= 0 && s0 < len(stage3Bar) {
			items[i].Barrier = stage3Bar[s0]
		}
	}
	if script != "tibt" {
		for s := 0; s < len(items); {
			syl := plan[items[s].SourceIndex].syllable
			e := s + 1
			for e < len(items) && plan[items[e].SourceIndex].syllable == syl {
				e++
			}
			if e-s > 1 {
				var preVowels, preMedials, preSubs, kinzi, reph, rest, mods []basefont.ShapedGlyph
				for k := s; k < e; k++ {
					it := items[k]
					pg := plan[it.SourceIndex]
					switch {
					case pg.isPreVowel:
						preVowels = append(preVowels, it)
					case pg.isPreMedial:
						preMedials = append(preMedials, it)
					case pg.isPreSub:
						preSubs = append(preSubs, it)
					case pg.isKinzi:
						kinzi = append(kinzi, it)
					case pg.isReph:
						reph = append(reph, it)
					case pg.isModifier:
						mods = append(mods, it)
					default:
						rest = append(rest, it)
					}
				}
				if len(preVowels) > 0 || len(preMedials) > 0 || len(preSubs) > 0 || len(kinzi) > 0 || len(reph) > 0 {
					frontBar := items[s].Barrier
					if len(rest) > 0 {
						frontBar = rest[0].Barrier
					} else if len(kinzi) > 0 {
						frontBar = kinzi[0].Barrier
					} else if len(reph) > 0 {
						frontBar = reph[0].Barrier
					}
					pos := s
					for _, g := range preVowels {
						g.Barrier = frontBar
						items[pos] = g
						pos++
					}
					for _, g := range preMedials {
						g.Barrier = frontBar
						items[pos] = g
						pos++
					}
					for _, g := range preSubs {
						g.Barrier = frontBar
						items[pos] = g
						pos++
					}
					if len(kinzi) > 0 && len(rest) > 0 {
						baseEnd := 1
						for baseEnd < len(rest) && !plan[rest[baseEnd].SourceIndex].isBase {
							if plan[rest[baseEnd].SourceIndex].isHalant {
								baseEnd++
								if baseEnd < len(rest) {
									baseEnd++
								}
								continue
							}
							break
						}
						for _, g := range rest[:baseEnd] {
							items[pos] = g
							pos++
						}
						kinziBar := rest[baseEnd-1].Barrier
						for _, g := range kinzi {
							g.Barrier = kinziBar
							items[pos] = g
							pos++
						}
						for _, g := range rest[baseEnd:] {
							items[pos] = g
							pos++
						}
					} else {
						for _, g := range rest {
							items[pos] = g
							pos++
						}
						kinziBar := frontBar
						if pos > s {
							kinziBar = items[pos-1].Barrier
						}
						for _, g := range kinzi {
							g.Barrier = kinziBar
							items[pos] = g
							pos++
						}
					}
					rephBar := frontBar
					if pos > s {
						rephBar = items[pos-1].Barrier
					}
					for _, g := range reph {
						g.Barrier = rephBar
						items[pos] = g
						pos++
					}
					modBar := frontBar
					if pos > s {
						modBar = items[pos-1].Barrier
					}
					for _, g := range mods {
						g.Barrier = modBar
						items[pos] = g
						pos++
					}
				}
			}
			s = e
		}
	}
	claimedSingle := make([]bool, len(plan))
	for i := range items {
		s0 := items[i].SourceIndex
		e0 := items[i].SourceEnd
		if s0 >= 0 && s0 < len(plan) && e0 == s0+1 {
			claimedSingle[s0] = true
		}
	}
	sourceOrder := make([]int, 0, len(plan))
	for i := range items {
		s0 := items[i].SourceIndex
		e0 := items[i].SourceEnd
		if s0 < 0 {
			s0 = 0
		}
		if s0 >= len(plan) {
			s0 = len(plan) - 1
		}
		if e0 <= s0 {
			e0 = s0 + 1
		}
		if e0 > len(plan) {
			e0 = len(plan)
		}
		newStart := len(sourceOrder)
		for k := s0; k < e0; k++ {
			if e0-s0 > 1 && k > s0 && k < e0-1 && claimedSingle[k] {
				continue
			}
			sourceOrder = append(sourceOrder, k)
		}
		items[i].SourceIndex = newStart
		items[i].SourceEnd = len(sourceOrder)
		if items[i].Syllable == 0 {
			items[i].Syllable = plan[s0].syllable
		}
	}
	var presSpecs []basefont.MaskedFeatureSpec
	for _, tag := range []string{"pres", "abvs", "blws", "psts", "haln"} {
		presSpecs = append(presSpecs, basefont.MaskedFeatureSpec{Tag: tag, Mask: 0, SyllableOnly: true})
	}
	if script == "khmr" || script == "mym2" || script == "mymr" {
		presSpecs = append(presSpecs, basefont.MaskedFeatureSpec{Tag: "clig", Mask: 0})
	}
	if script == "tibt" {
		presSpecs = append(presSpecs, basefont.MaskedFeatureSpec{Tag: "liga", Mask: 0})
	}
	enableCalt := true
	if ot != nil && ot.ContextualAlts != nil {
		enableCalt = *ot.ContextualAlts
	}
	if enableCalt {
		presSpecs = append(presSpecs, basefont.MaskedFeatureSpec{Tag: "calt", Mask: 0})
	}
	if ot != nil {
		for _, extra := range buildOpenTypeGSUBFeaturesWithLang("DFLT", ot, "") {
			switch extra {
			case "liga", "clig", "dlig", "hlig", "lnum", "onum", "pnum", "tnum", "smcp":
				presSpecs = append(presSpecs, basefont.MaskedFeatureSpec{Tag: extra, Mask: 0})
			default:
				if strings.HasPrefix(extra, "ss") {
					presSpecs = append(presSpecs, basefont.MaskedFeatureSpec{Tag: extra, Mask: 0})
				}
			}
		}
	}
	return f.ApplyGSUBMaskedForLang(script, lang, items, presSpecs...), sourceOrder
}

// applyCJKPunctCompression 对未经chws调整的连续CJK全角标点对按字体GPOS halt特性执行精准宽度与偏移挤压
// 入参: glyphs 已定位字形切片, gposAdjusted 各字形是否已受GPOS位移或前进调整, sizePt 字号pt, totalW 当前总排版宽度pt
// 返回: float64 挤压调整后的总排版宽度pt
func applyCJKPunctCompression(glyphs []positionedGlyph, gposAdjusted []bool, sizePt, totalW float64) float64 {
	if len(glyphs) < 2 || sizePt <= 0 {
		return totalW
	}
	scale := sizePt / 1000.0
	shift := 0.0
	for i := 0; i < len(glyphs); i++ {
		if shift != 0 {
			glyphs[i].X += shift
		}
		if i+1 >= len(glyphs) {
			continue
		}
		cur := &glyphs[i]
		nxt := &glyphs[i+1]
		k1 := cjkPunctCompressionKind(cur.Rune)
		k2 := cjkPunctCompressionKind(nxt.Rune)
		if k1 == 0 || k2 == 0 {
			continue
		}
		if k1 == 2 && (k2 == 1 || k2 == 2) {
			if i < len(gposAdjusted) && gposAdjusted[i] {
				continue
			}
			if cur.Face != nil && cur.GID != 0 {
				if xOff, xAdv, ok := cur.Face.HalfWidthAdjustment("hani", cur.GID, false); ok && xAdv < 0 {
					dxAdv := xAdv * scale
					cur.XOffset += xOff * scale
					cur.Advance += dxAdv
					shift += dxAdv
				}
			}
		} else if k1 == 1 && k2 == 1 {
			if i+1 < len(gposAdjusted) && gposAdjusted[i+1] {
				continue
			}
			if nxt.Face != nil && nxt.GID != 0 {
				if xOff, xAdv, ok := nxt.Face.HalfWidthAdjustment("hani", nxt.GID, false); ok && xAdv < 0 {
					dxAdv := xAdv * scale
					nxt.XOffset += xOff * scale
					nxt.Advance += dxAdv
					if i+1 < len(gposAdjusted) {
						gposAdjusted[i+1] = true
					}
					for m := i + 2; m < len(glyphs); m++ {
						glyphs[m].X += dxAdv
					}
					totalW += dxAdv
				}
			}
		}
	}
	if shift != 0 {
		totalW += shift
		if totalW < 0 {
			totalW = 0
		}
	}
	return totalW
}

// adjustUnattachedComplexMarks 对阿拉伯文、泰文与天城文缺失GPOS锚点或跨字体回退的附标执行基字居中与防重叠垂直堆叠定位
// 入参: glyphs 已定位字形切片, gposPos 与字形等长的GPOS定位标记切片, sizePt 字号pt, totalW 当前总排版宽度pt
// 返回: float64 调整后的总排版宽度pt
func adjustUnattachedComplexMarks(glyphs []positionedGlyph, gposPos []bool, sizePt, totalW float64) float64 {
	if len(glyphs) == 0 || sizePt <= 0 {
		return totalW
	}
	lastBaseIdx := -1
	aboveCount := 0
	belowCount := 0
	lastAboveY := 0.0
	lastBelowY := 0.0
	xShift := 0.0
	stackStep := sizePt * 0.24
	for i := range glyphs {
		glyphs[i].X += xShift
		g := &glyphs[i]
		isMk := (g.Face != nil && g.GID != 0 && g.Face.IsMarkGlyph(g.GID)) || (g.Rune >= 0x0300 && (unicode.Is(unicode.Mn, g.Rune) || unicode.Is(unicode.Me, g.Rune)))
		if !isMk {
			if g.Face == nil && g.GID == 0 && (g.Rune == '\u200C' || g.Rune == '\u200D') {
				lastBaseIdx = -1
			} else {
				lastBaseIdx = i
			}
			aboveCount = 0
			belowCount = 0
			lastAboveY = 0
			lastBelowY = 0
			continue
		}
		dir := complexMarkVerticalDir(g.Rune)
		if dir == 0 {
			continue
		}
		if i < len(gposPos) && gposPos[i] {
			if dir > 0 {
				if aboveCount == 0 || g.YOffset > lastAboveY {
					lastAboveY = g.YOffset
				}
				aboveCount++
			} else {
				if belowCount == 0 || g.YOffset < lastBelowY {
					lastBelowY = g.YOffset
				}
				belowCount++
			}
			continue
		}
		if g.Advance > 0 {
			xShift -= g.Advance
			g.Advance = 0
		}
		if lastBaseIdx >= 0 {
			base := &glyphs[lastBaseIdx]
			baseCenterX := base.X + base.XOffset + base.Advance*0.5
			if base.Face != nil && base.GID != 0 {
				if op, ok, err := base.Face.Outline(base.GID); err == nil && ok && !op.Empty() {
					baseCenterX = base.X + base.XOffset + op.Bounds().Center().X*sizePt
				}
			}
			markCenterLocal := 0.0
			if g.Face != nil && g.GID != 0 {
				if mp, ok, err := g.Face.Outline(g.GID); err == nil && ok && !mp.Empty() {
					markCenterLocal = mp.Bounds().Center().X * sizePt
				}
			}
			g.XOffset = (baseCenterX - markCenterLocal) - g.X
			if dir > 0 {
				if aboveCount > 0 {
					g.YOffset = lastAboveY + stackStep
				}
				lastAboveY = g.YOffset
				aboveCount++
			} else {
				if belowCount > 0 {
					g.YOffset = lastBelowY - stackStep
				}
				lastBelowY = g.YOffset
				belowCount++
			}
		}
	}
	if xShift != 0 {
		totalW += xShift
		if totalW < 0 {
			totalW = 0
		}
	}
	return totalW
}

// classifyBasicOpenTypeScriptFast 快速识别非复杂码点的OpenType基本脚本标签（对ASCII字母与常用数字标点零查表内联判断）
// 入参: r Unicode码点
// 返回: string 基本脚本标签，数字或标点等中性字符返回空串
func classifyBasicOpenTypeScriptFast(r rune) string {
	if r < 0x80 {
		if (r >= 'a' && r <= 'z') || (r >= 'A' && r <= 'Z') {
			return "latn"
		}
		return ""
	}
	return classifyBasicOpenTypeScript(r)
}

// loadPacked 从样式桶按ASCII或BMP 256-rune懒分页原子读取无指针打包字形值
// 入参: r 目标Unicode码点
// 返回: uint64 打包字形值（未命中或非BMP码点返回0）
func (b *fontStyleBucket) loadPacked(r rune) uint64 {
	if b == nil || r < 0 || r > 0xFFFF {
		return 0
	}
	if r < 128 {
		return b.ascii[r].Load()
	}
	if pg := b.bmpPages[r>>8].Load(); pg != nil {
		return pg.slots[r&0xFF].Load()
	}
	return 0
}

// storePacked 向样式桶ASCII数组或按需懒分配的BMP 256-rune noscan页写入无指针打包字形值
// 入参: r 目标Unicode码点, packed 打包字形值
func (b *fontStyleBucket) storePacked(r rune, packed uint64) {
	if b == nil || packed == 0 || r < 0 || r > 0xFFFF {
		return
	}
	if r < 128 {
		b.ascii[r].Store(packed)
		return
	}
	pageIdx := r >> 8
	pg := b.bmpPages[pageIdx].Load()
	if pg == nil {
		next := new(fontBMPPage)
		if b.bmpPages[pageIdx].CompareAndSwap(nil, next) {
			pg = next
		} else {
			pg = b.bmpPages[pageIdx].Load()
		}
	}
	pg.slots[r&0xFF].Store(packed)
}

// internSceneGlyphFont 在字体目录内按(face, family, weight)并发安全共享只读SceneGlyphFont实例
// 入参: face 底层字体面指针（可为nil）, family 目标字体族名, weight 请求字重
// 返回: *SceneGlyphFont 共享只读字体引用对象
func (c *fontCatalog) internSceneGlyphFont(face *basefont.Face, family string, weight int) *SceneGlyphFont {
	if c == nil {
		return makeSceneGlyphFont(face, family, weight)
	}
	key := sceneGlyphFontKey{face: face, family: family, weight: weight}
	if face != nil && face.Info.Family != "" {
		key.family = ""
	}
	c.mu.RLock()
	if gf, ok := c.glyphFontCache[key]; ok {
		c.mu.RUnlock()
		return gf
	}
	c.mu.RUnlock()
	gf := makeSceneGlyphFont(face, family, weight)
	c.mu.Lock()
	if c.glyphFontCache == nil {
		c.glyphFontCache = make(map[sceneGlyphFontKey]*SceneGlyphFont, 16)
	}
	if existing, ok := c.glyphFontCache[key]; ok {
		c.mu.Unlock()
		return existing
	}
	evictMapBatch(c.glyphFontCache, fontCatalogMaxStyleEntries)
	c.glyphFontCache[key] = gf
	c.mu.Unlock()
	return gf
}

// registerFaceSlotLocked 在持有c.mu写锁前提下为字体面登记无锁槽索引与预计算OT标志
// 入参: face 目标字体面指针
// 返回: uint16 1基槽索引（face为nil或超4095时返回0）, uint16 预计算字面位掩码
func (c *fontCatalog) registerFaceSlotLocked(face *basefont.Face) (uint16, uint16) {
	if face == nil {
		return 0, 0
	}
	if c.faceSlotIndex != nil {
		if idx, ok := c.faceSlotIndex[face]; ok {
			if cur := c.faceSlots.Load(); cur != nil && int(idx) <= len(*cur) {
				return idx, (*cur)[idx-1].flags
			}
		}
	}
	var cur []fontFaceSlot
	if p := c.faceSlots.Load(); p != nil {
		cur = *p
	}
	if len(cur) >= packedGlyphMaxFaceIdx {
		return 0, 0
	}
	fl := computeFaceDefaultOTFlags(face)
	next := make([]fontFaceSlot, len(cur)+1)
	copy(next, cur)
	next[len(cur)] = fontFaceSlot{face: face, flags: fl}
	idx := uint16(len(next))
	if c.faceSlotIndex == nil {
		c.faceSlotIndex = make(map[*basefont.Face]uint16, 16)
	}
	c.faceSlotIndex[face] = idx
	c.faceSlots.Store(&next)
	return idx, fl
}

// MemoryBytes 估算共享字体缓存句柄当前已缓存字体的去重总字节数，nil或已关闭时安全返回0
// 返回: int64 已缓存字体字节总量估算值
func (c *FontCache) MemoryBytes() int64 {
	if c == nil {
		return 0
	}
	c.mu.RLock()
	closed := c.closed
	cat := c.catalog
	c.mu.RUnlock()
	if closed || cat == nil {
		return 0
	}
	cat.mu.RLock()
	defer cat.mu.RUnlock()
	seenBlobs := make(map[sceneBlobRef]struct{}, len(cat.parsedByHash)+len(cat.resolveCache))
	seenFaces := make(map[*basefont.Face]struct{}, len(cat.parsedByHash)+len(cat.resolveCache))
	var total int64
	addFace := func(face *basefont.Face) {
		if face == nil {
			return
		}
		if _, ok := seenFaces[face]; ok {
			return
		}
		seenFaces[face] = struct{}{}
		raw := face.RawData()
		if len(raw) == 0 {
			return
		}
		ref := sceneBlobRef{ptr: &raw[0], n: len(raw)}
		if _, ok := seenBlobs[ref]; ok {
			return
		}
		seenBlobs[ref] = struct{}{}
		total += int64(len(raw))
	}
	for _, list := range cat.parsedByHash {
		for _, ent := range list {
			addFace(ent.face)
		}
	}
	for _, ent := range cat.resolveCache {
		addFace(ent.face)
	}
	for _, rg := range cat.runeCache {
		addFace(rg.face)
	}
	if slotsPtr := cat.faceSlots.Load(); slotsPtr != nil {
		for _, sl := range *slotsPtr {
			addFace(sl.face)
		}
	}
	for _, f := range cat.varFaceCache {
		addFace(f)
	}
	for _, f := range cat.varFaceCoordCache {
		addFace(f)
	}
	for _, f := range cat.embedded {
		addFace(f)
	}
	for _, e := range cat.embeddedList {
		addFace(e.face)
	}
	return total
}

// PreloadFamilies 预热并缓存指定字体族的常规体（weight 400）字体面以降低首次排版延迟
// 入参: families 待预热的字体族名称列表
func (c *FontCache) PreloadFamilies(families ...string) {
	if c == nil || len(families) == 0 {
		return
	}
	c.mu.RLock()
	closed := c.closed
	cat := c.catalog
	c.mu.RUnlock()
	if closed || cat == nil {
		return
	}
	for _, family := range families {
		fam := strings.TrimSpace(family)
		if fam == "" {
			continue
		}
		cat.resolveFaceWithWeight(fam, 400, false, false)
	}
}

// Clear 清空共享字体缓存句柄中已解析的字体面、码点回退、行度量与外部解析器缓存，并同时释放进程共享的本地字体文件常驻强引用缓存
func (c *FontCache) Clear() {
	if c == nil {
		return
	}
	c.mu.RLock()
	closed := c.closed
	cat := c.catalog
	c.mu.RUnlock()
	if closed || cat == nil {
		return
	}
	cat.clearCaches()
	basefont.ReleaseLocalFontFilePins()
}

// Close 幂等关闭共享字体缓存句柄并立即释放其持有的全部字体面与解析器缓存引用
// 返回: error 关闭过程中的错误（当前恒为nil）
func (c *FontCache) Close() error {
	if c == nil {
		return nil
	}
	c.mu.Lock()
	if c.closed {
		c.mu.Unlock()
		return nil
	}
	c.closed = true
	cat := c.catalog
	c.catalog = nil
	c.mu.Unlock()
	if cat != nil {
		cat.clearCaches()
	}
	return nil
}

// catalogFor 按给定诊断回调派生复用底层外部与系统解析器且隔离文档内嵌字体的fontCatalog实例
// 入参: warn 非致命诊断回调函数
// 返回: *fontCatalog 派生后的字体目录指针，句柄已关闭时返回nil
func (c *FontCache) catalogFor(warn WarningFunc) *fontCatalog {
	if c == nil {
		return nil
	}
	c.mu.RLock()
	cat := c.catalog
	closed := c.closed
	opts := c.opts
	c.mu.RUnlock()
	if closed || cat == nil {
		return nil
	}
	return &fontCatalog{
		id:                nextFontCatalogID.Add(1),
		opts:              opts,
		lookup:            cat.lookup,
		disableSystem:     cat.disableSystem,
		warning:           warn,
		fsResolver:        cat.fsResolver,
		dirResolver:       cat.dirResolver,
		resolver:          cat.resolver,
		sharedBase:        cat,
		embedded:          make(map[fontStyleKey]*basefont.Face),
		parsedByHash:      make(map[fontBlobKey][]fontBlobEntry),
		faceSlotIndex:     make(map[*basefont.Face]uint16),
		glyphFontCache:    make(map[sceneGlyphFontKey]*SceneGlyphFont),
		resolveCache:      make(map[fontStyleKey]resolvedFaceEntry),
		runeCache:         make(map[fontRuneKey]resolvedGlyph),
		styleBuckets:      make(map[fontStyleKey]*fontStyleBucket),
		varFaceCache:      make(map[fontVarFaceKey]*basefont.Face),
		varFaceCoordCache: make(map[string]*basefont.Face),
		lineMetricsCache:  make(map[fontLineMetricsKey]fontLineMetricsVal),
		styleCache:        make(map[fontLineMetricsKey]resolvedFontStyle),
	}
}

// clearCaches 清空字体目录内部运行时缓存并同步清空其独占的外部目录与fs.FS解析器缓存
func (c *fontCatalog) clearCaches() {
	if c == nil {
		return
	}
	c.mu.Lock()
	c.cacheGen++
	clear(c.parsedByHash)
	clear(c.faceSlotIndex)
	c.faceSlots.Store(nil)
	clear(c.glyphFontCache)
	clear(c.resolveCache)
	clear(c.runeCache)
	clear(c.styleBuckets)
	clear(c.varFaceCache)
	clear(c.varFaceCoordCache)
	clear(c.lineMetricsCache)
	clear(c.styleCache)
	clear(c.warnedFallback)
	c.mu.Unlock()
	if c.fsResolver != nil {
		c.fsResolver.ClearCache()
	}
	if c.dirResolver != nil {
		c.dirResolver.ClearCache()
	}
}

// applyFaceVariation 对OpenType可变字体按100..900字重与斜体状态并发安全缓存复用实例化字体面
// 入参: face 原始字体面指针, effWeight 有效字重(100..900), effItalic 有效斜体标志
// 返回: *basefont.Face 应用可变字体轴坐标后的稳定复用字体面指针
func (c *fontCatalog) applyFaceVariation(face *basefont.Face, effWeight int, effItalic bool) *basefont.Face {
	if face == nil || !face.IsVariable() {
		return face
	}
	if c == nil {
		return face.WithWeight(effWeight, effItalic)
	}
	baseID := face.ID()
	key := fontVarFaceKey{baseID: baseID, weight: effWeight, italic: effItalic}
	c.mu.RLock()
	gen := c.cacheGen
	if cached, ok := c.varFaceCache[key]; ok {
		c.mu.RUnlock()
		return cached
	}
	c.mu.RUnlock()
	inst := face.WithWeight(effWeight, effItalic)
	coords := inst.NormalizedCoords()
	var sb strings.Builder
	sb.Grow(32 + len(coords)*12)
	fmt.Fprintf(&sb, "%d|%d|%t|%t", baseID, inst.Info.Weight, inst.Info.Bold, inst.Info.Italic)
	for _, v := range coords {
		fmt.Fprintf(&sb, "|%d", int64(math.Round(v*1e6)))
	}
	coordKey := sb.String()
	c.mu.Lock()
	if c.cacheGen != gen {
		c.mu.Unlock()
		return inst
	}
	if c.varFaceCache == nil {
		c.varFaceCache = make(map[fontVarFaceKey]*basefont.Face)
	}
	if c.varFaceCoordCache == nil {
		c.varFaceCoordCache = make(map[string]*basefont.Face)
	}
	if cached, ok := c.varFaceCache[key]; ok {
		c.mu.Unlock()
		return cached
	}
	if existing, ok := c.varFaceCoordCache[coordKey]; ok {
		evictMapBatch(c.varFaceCache, fontCatalogMaxVarFaceEntries)
		c.varFaceCache[key] = existing
		c.mu.Unlock()
		return existing
	}
	evictMapBatch(c.varFaceCoordCache, fontCatalogMaxVarFaceEntries)
	evictMapBatch(c.varFaceCache, fontCatalogMaxVarFaceEntries)
	c.varFaceCoordCache[coordKey] = inst
	c.varFaceCache[key] = inst
	c.mu.Unlock()
	return inst
}

// cloneWithSharedCatalog 克隆当前文档内嵌字体表并优先复用指定共享FontCache派生的选项与外部解析器
// 入参: shared 由FontCache派生的共享字体目录, warn 非致命诊断回调函数
// 返回: *fontCatalog 绑定共享缓存与文档内嵌字体的新目录实例
func (c *fontCatalog) cloneWithSharedCatalog(shared *fontCatalog, warn WarningFunc) *fontCatalog {
	if shared == nil {
		return c.cloneWithOptions(FontOptions{}, warn)
	}
	sharedBase := shared.sharedBase
	if sharedBase == nil {
		shared.mu.RLock()
		hasEmb := len(shared.embedded) > 0 || len(shared.embeddedList) > 0
		shared.mu.RUnlock()
		if !hasEmb {
			sharedBase = shared
		}
	}
	dst := &fontCatalog{
		id:                nextFontCatalogID.Add(1),
		opts:              cloneFontOptions(shared.opts),
		lookup:            shared.lookup,
		disableSystem:     shared.disableSystem,
		warning:           warn,
		fsResolver:        shared.fsResolver,
		dirResolver:       shared.dirResolver,
		resolver:          shared.resolver,
		sharedBase:        sharedBase,
		embedded:          make(map[fontStyleKey]*basefont.Face),
		parsedByHash:      make(map[fontBlobKey][]fontBlobEntry),
		faceSlotIndex:     make(map[*basefont.Face]uint16),
		glyphFontCache:    make(map[sceneGlyphFontKey]*SceneGlyphFont),
		resolveCache:      make(map[fontStyleKey]resolvedFaceEntry),
		runeCache:         make(map[fontRuneKey]resolvedGlyph),
		styleBuckets:      make(map[fontStyleKey]*fontStyleBucket),
		varFaceCache:      make(map[fontVarFaceKey]*basefont.Face),
		varFaceCoordCache: make(map[string]*basefont.Face),
		lineMetricsCache:  make(map[fontLineMetricsKey]fontLineMetricsVal),
		styleCache:        make(map[fontLineMetricsKey]resolvedFontStyle),
	}
	if c == nil {
		return dst
	}
	c.mu.RLock()
	for k, f := range c.embedded {
		dst.embedded[k] = f
	}
	dst.embeddedList = append(dst.embeddedList, c.embeddedList...)
	for k, list := range c.parsedByHash {
		dst.parsedByHash[k] = append([]fontBlobEntry(nil), list...)
	}
	c.mu.RUnlock()
	return dst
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
	for k, list := range c.parsedByHash {
		dst.parsedByHash[k] = append([]fontBlobEntry(nil), list...)
	}
	c.mu.RUnlock()
	return dst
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
	var weight int
	var bold, italic bool
	if strings.TrimSpace(style) == "" {
		weight = basefont.EffectiveWeight(face.Info.Weight, face.Info.Bold)
		bold = face.Info.Bold || weight >= 600
		italic = face.Info.Italic
	} else {
		sw, sb, si := basefont.ParseStyleFromName(style)
		if sw > 0 {
			weight = sw
		} else if sb {
			weight = 700
		} else if face.Info.Weight > 0 {
			weight = face.Info.Weight
		} else {
			weight = 400
		}
		bold = sb || weight >= 600
		italic = si
	}
	fam := strings.TrimSpace(family)
	if fam == "" {
		fam = face.Info.Family
	}
	norm := normalizeFontFamily(fam)
	infoNorm := normalizeFontFamily(face.Info.Family)
	typoNorm := normalizeFontFamily(face.Info.TypographicFamily)
	c.mu.Lock()
	c.embedded[fontStyleKey{family: norm, weight: weight, italic: italic}] = face
	if infoNorm != "" && infoNorm != norm {
		c.embedded[fontStyleKey{family: infoNorm, weight: weight, italic: italic}] = face
	}
	if typoNorm != "" && typoNorm != norm {
		c.embedded[fontStyleKey{family: typoNorm, weight: weight, italic: italic}] = face
	}
	c.embeddedList = append(c.embeddedList, embeddedFontEntry{
		family:   fam,
		norm:     norm,
		infoNorm: infoNorm,
		typoNorm: typoNorm,
		weight:   weight,
		bold:     bold,
		italic:   italic,
		face:     face,
	})
	c.cacheGen++
	clear(c.resolveCache)
	clear(c.runeCache)
	clear(c.styleBuckets)
	clear(c.glyphFontCache)
	clear(c.varFaceCache)
	clear(c.varFaceCoordCache)
	clear(c.lineMetricsCache)
	clear(c.styleCache)
	c.mu.Unlock()
	return nil
}

// parseAndCache 按全内容128位maphash与独立内容复核凭据去重解析并缓存字体面
// 入参: data 字体原始字节, faceIndex TTC字体集合索引
// 返回: *basefont.Face 解析后的字体面, error 解析错误
func (c *fontCatalog) parseAndCache(data []byte, faceIndex int) (*basefont.Face, error) {
	if len(data) == 0 {
		return basefont.Parse(data, faceIndex)
	}
	if c.sharedBase != nil {
		return c.sharedBase.parseAndCache(data, faceIndex)
	}
	hKey := fontBlobKey{hash: hashBlob128(data), index: faceIndex}
	c.mu.RLock()
	gen := c.cacheGen
	if bucket := c.parsedByHash[hKey]; len(bucket) > 0 {
		for _, ent := range bucket {
			if blobVerifyMatches(ent.verify, data) {
				face := ent.face
				c.mu.RUnlock()
				return face, nil
			}
		}
	}
	c.mu.RUnlock()
	face, err := basefont.Parse(data, faceIndex)
	if err != nil {
		return nil, err
	}
	verify := makeBlobVerify(data)
	c.mu.Lock()
	if c.cacheGen != gen {
		c.mu.Unlock()
		return face, nil
	}
	if c.parsedByHash == nil {
		c.parsedByHash = make(map[fontBlobKey][]fontBlobEntry, 8)
	}
	for _, ent := range c.parsedByHash[hKey] {
		if blobVerifyMatches(ent.verify, data) {
			c.mu.Unlock()
			return ent.face, nil
		}
	}
	evictMapBatch(c.parsedByHash, fontCatalogMaxParsedFaces)
	c.parsedByHash[hKey] = append(c.parsedByHash[hKey], fontBlobEntry{verify: verify, face: face})
	c.mu.Unlock()
	return face, nil
}

// lookupEmbedded 在已注册文档内嵌字体中按精确字重样式、同族字重距离与Office别名择优匹配
// 入参: family 目标字体族名, weight 有效100..900字重, bold 是否粗体, italic 是否斜体
// 返回: *basefont.Face 匹配的内嵌字体面，未命中时返回nil
func (c *fontCatalog) lookupEmbedded(family string, weight int, bold, italic bool) *basefont.Face {
	candidates := officeAliasCandidates(family)
	if len(candidates) == 0 {
		return nil
	}
	effWeight := basefont.EffectiveWeight(weight, bold)
	c.mu.RLock()
	defer c.mu.RUnlock()
	if len(c.embeddedList) == 0 {
		return nil
	}
	var normBuf [8]string
	candNorms := normBuf[:0]
	if len(candidates) > len(normBuf) {
		candNorms = make([]string, 0, len(candidates))
	}
	for _, cand := range candidates {
		norm := normalizeFontFamily(cand)
		candNorms = append(candNorms, norm)
		if f, ok := c.embedded[fontStyleKey{family: norm, weight: effWeight, italic: italic}]; ok {
			return f
		}
	}
	bestScore := -1
	var best *basefont.Face
	for ci, norm := range candNorms {
		for _, e := range c.embeddedList {
			if e.norm != norm && e.infoNorm != norm && (e.typoNorm == "" || e.typoNorm != norm) {
				continue
			}
			sc := 200 - ci*10
			if sc < 20 {
				sc = 20
			}
			ew := basefont.EffectiveWeight(e.weight, e.bold)
			diff := ew - effWeight
			if diff < 0 {
				diff = -diff
			}
			wBonus := 100 - diff/5
			if wBonus < 0 {
				wBonus = 0
			}
			sc += wBonus
			if e.italic == italic {
				sc += 40
			}
			if sc > bestScore {
				bestScore = sc
				best = e.face
			}
		}
	}
	return best
}

// lookupCustom 通过用户自定义FontLookupFunc按字体族、字重与别名查找字体面
// 入参: family 目标字体族名, weight 有效100..900字重, bold 是否粗体, italic 是否斜体, r 目标Unicode码点
// 返回: *basefont.Face 查找到的外部字体面，未命中时返回nil
func (c *fontCatalog) lookupCustom(family string, weight int, bold, italic bool, r rune) *basefont.Face {
	if c.lookup == nil {
		return nil
	}
	effWeight := basefont.EffectiveWeight(weight, bold)
	effBold := effWeight >= 600
	if data, idx, err := c.lookup(FontQuery{Family: family, Weight: effWeight, Bold: effBold, Italic: italic, Rune: r}); err == nil && len(data) > 0 {
		if face, perr := c.parseAndCache(data, idx); perr == nil {
			return face
		}
	}
	for _, cand := range officeAliasCandidates(family) {
		if strings.EqualFold(cand, family) {
			continue
		}
		if data, idx, err := c.lookup(FontQuery{Family: cand, Weight: effWeight, Bold: effBold, Italic: italic, Rune: r}); err == nil && len(data) > 0 {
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
	evictMapBatch(c.warnedFallback, fontCatalogMaxWarnedEntries)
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

// lookupResolver 通过指定字体解析器按原始族名、字重与Office度量等价别名查找字体面
// 入参: res 底层字体解析器, family 目标字体族名, weight 有效100..900字重, bold 是否粗体, italic 是否斜体
// 返回: *basefont.Face 命中的字体面，未命中时返回nil
func (c *fontCatalog) lookupResolver(res *basefont.Resolver, family string, weight int, bold, italic bool) *basefont.Face {
	if res == nil {
		return nil
	}
	if f := res.Resolve(basefont.Query{Name: family, Weight: weight, Bold: bold, Italic: italic}); f != nil {
		return f
	}
	for _, cand := range officeAliasCandidates(family) {
		if strings.EqualFold(cand, family) {
			continue
		}
		if f := res.Resolve(basefont.Query{Name: cand, Weight: weight, Bold: bold, Italic: italic}); f != nil {
			return f
		}
	}
	return nil
}

// lookupSystem 通过系统字体解析器按原始族名、字重与Office度量等价别名查找字体面
// 入参: family 目标字体族名, weight 有效100..900字重, bold 是否粗体, italic 是否斜体
// 返回: *basefont.Face 命中的系统字体面，禁用或未命中时返回nil
func (c *fontCatalog) lookupSystem(family string, weight int, bold, italic bool) *basefont.Face {
	if c.disableSystem {
		return nil
	}
	return c.lookupResolver(c.resolver, family, weight, bold, italic)
}

// lookupDirect 按embedded->Lookup->FS->Dirs->system严格优先级精确或别名查找字体面
// 入参: fam 目标字体族名, weight 有效100..900字重, bold 是否粗体, italic 是否斜体
// 返回: *basefont.Face 命中的字体面，未命中时返回nil
func (c *fontCatalog) lookupDirect(fam string, weight int, bold, italic bool) *basefont.Face {
	face := c.lookupEmbedded(fam, weight, bold, italic)
	if face == nil {
		face = c.lookupCustom(fam, weight, bold, italic, 0)
	}
	if face == nil {
		face = c.lookupResolver(c.fsResolver, fam, weight, bold, italic)
	}
	if face == nil {
		face = c.lookupResolver(c.dirResolver, fam, weight, bold, italic)
	}
	if face == nil {
		face = c.lookupSystem(fam, weight, bold, italic)
	}
	return c.applyFaceVariation(face, basefont.EffectiveWeight(weight, bold), italic)
}

// resolveFace 按embedded->Lookup->FS->Dirs->system优先级解析首选字体面并在发生回退时发射诊断
// 入参: family 目标字体族名, bold 是否粗体, italic 是否斜体
// 返回: *basefont.Face 解析或回退得到的字体面，无可用字体时返回nil
func (c *fontCatalog) resolveFace(family string, bold, italic bool) *basefont.Face {
	return c.resolveFaceWithWeight(family, 0, bold, italic)
}

// resolveFaceWithWeight 按100..900精确字重与严格优先级解析首选字体面，未命中时不误用无关内嵌字体以免影响行高
// 入参: family 目标字体族名, weight 显式100..900字重（0按bold与族名推断）, bold 是否粗体, italic 是否斜体
// 返回: *basefont.Face 解析或回退得到的字体面，无可用字体时返回nil
func (c *fontCatalog) resolveFaceWithWeight(family string, weight int, bold, italic bool) *basefont.Face {
	if c == nil {
		return nil
	}
	st := c.resolveCachedStyle(family, weight, bold, italic)
	if c.hasNoExternalSource() {
		c.mu.RLock()
		empty := len(c.embeddedList) == 0
		c.mu.RUnlock()
		if empty {
			if c.warning != nil {
				c.warnFontFallback("face:"+st.norm, st.fam, nil)
			}
			return nil
		}
	}
	return c.resolveFaceNormalized(st.fam, st.norm, st.effWeight, st.effBold, st.effItalic)
}

// resolveFaceNormalized 使用已规范化的字体族名与有效样式参数解析并缓存首选字体面
// 入参: fam 去空白后的字体族名, norm 规范化字体族名键, effWeight 有效100..900字重, effBold 有效粗体标志, effItalic 有效斜体标志
// 返回: *basefont.Face 解析或回退得到的字体面，无可用字体时返回nil
func (c *fontCatalog) resolveFaceNormalized(fam, norm string, effWeight int, effBold, effItalic bool) *basefont.Face {
	face, _ := c.resolveFaceNormalizedDetailed(fam, norm, effWeight, effBold, effItalic)
	return face
}

// resolveFaceNormalizedDetailed 解析并缓存首选字体面同时返回是否触发了替代字体回退，确保共享FontCache派生目录不丢失回退诊断
// 入参: fam 去空白后的字体族名, norm 规范化字体族名键, effWeight 有效100..900字重, effBold 有效粗体标志, effItalic 有效斜体标志
// 返回: *basefont.Face 解析或回退得到的字体面, bool 是否经由替代回退命中
func (c *fontCatalog) resolveFaceNormalizedDetailed(fam, norm string, effWeight int, effBold, effItalic bool) (*basefont.Face, bool) {
	key := fontStyleKey{family: norm, weight: effWeight, italic: effItalic}
	c.mu.RLock()
	gen := c.cacheGen
	if cached, ok := c.resolveCache[key]; ok {
		c.mu.RUnlock()
		return cached.face, cached.fallback
	}
	hasEmbedded := len(c.embeddedList) > 0
	c.mu.RUnlock()
	if c.sharedBase != nil && !hasEmbedded {
		face, fallback := c.sharedBase.resolveFaceNormalizedDetailed(fam, norm, effWeight, effBold, effItalic)
		if c.warning != nil && fallback {
			c.warnFontFallback("face:"+key.family, fam, face)
		}
		c.mu.Lock()
		if c.cacheGen == gen {
			evictMapBatch(c.resolveCache, fontCatalogMaxResolveEntries)
			c.resolveCache[key] = resolvedFaceEntry{face: face, fallback: fallback}
		}
		c.mu.Unlock()
		return face, fallback
	}
	face := c.lookupDirect(fam, effWeight, effBold, effItalic)
	fallback := false
	if face == nil {
		fallback = true
		q := basefont.Query{Name: fam, Weight: effWeight, Bold: effBold, Italic: effItalic}
		if c.fsResolver != nil {
			face = c.fsResolver.FallbackForQuery(q)
		}
		if face == nil && c.dirResolver != nil {
			face = c.dirResolver.FallbackForQuery(q)
		}
		if face == nil && !c.disableSystem && c.resolver != nil {
			face = c.resolver.FallbackForQuery(q)
		}
		face = c.applyFaceVariation(face, effWeight, effItalic)
		if c.warning != nil {
			c.warnFontFallback("face:"+key.family, fam, face)
		}
	}
	c.mu.Lock()
	if c.cacheGen == gen {
		evictMapBatch(c.resolveCache, fontCatalogMaxResolveEntries)
		c.resolveCache[key] = resolvedFaceEntry{face: face, fallback: fallback}
	}
	c.mu.Unlock()
	return face, fallback
}

// resolveGlyph 查找包含指定Unicode码点有效字形的字体面及字形编号，缺字与符号字体自动按脚本多级回退
// 入参: family 目标字体族名, bold 是否粗体, italic 是否斜体, r 目标Unicode码点
// 返回: *basefont.Face 命中的字体面, uint16 对应字形编号
func (c *fontCatalog) resolveGlyph(family string, bold, italic bool, r rune) (*basefont.Face, uint16) {
	return c.resolveGlyphWithWeight(family, 0, bold, italic, r)
}

// resolveGlyphWithWeight 按100..900精确字重查找包含指定码点有效字形的字体面及字形编号，回退时保留字重与斜体并支持已索引字体字形扫描
// 入参: family 目标字体族名, weight 显式100..900字重（0按bold与族名推断）, bold 是否粗体, italic 是否斜体, r 目标Unicode码点
// 返回: *basefont.Face 命中的字体面, uint16 对应字形编号
func (c *fontCatalog) resolveGlyphWithWeight(family string, weight int, bold, italic bool, r rune) (*basefont.Face, uint16) {
	if c == nil {
		return nil, 0
	}
	st := c.resolveCachedStyle(family, weight, bold, italic)
	if st.bucket != nil {
		if packed := st.bucket.loadPacked(r); packed != 0 {
			if face, gid, ok := unpackFaceFromSlots(c.faceSlots.Load(), packed); ok {
				return face, gid
			}
		}
	}
	if c.hasNoExternalSource() {
		c.mu.RLock()
		empty := len(c.embeddedList) == 0
		c.mu.RUnlock()
		if empty {
			if c.warning != nil {
				c.warnFontFallback("face:"+st.norm, st.fam, nil)
			}
			return nil, 0
		}
	}
	return c.resolveGlyphNormalized(st.fam, st.norm, st.effWeight, st.effBold, st.effItalic, r)
}

// resolveGlyphNormalized 使用已规范化的字体族名与有效样式参数解析并缓存目标码点的字体面与字形编号
// 入参: fam 去空白后的字体族名, norm 规范化字体族名键, effWeight 有效100..900字重, effBold 有效粗体标志, effItalic 有效斜体标志, r 目标Unicode码点
// 返回: *basefont.Face 命中的字体面, uint16 对应字形编号
func (c *fontCatalog) resolveGlyphNormalized(fam, norm string, effWeight int, effBold, effItalic bool, r rune) (*basefont.Face, uint16) {
	key := fontRuneKey{family: norm, weight: effWeight, italic: effItalic, r: r}
	sKey := fontStyleKey{family: norm, weight: effWeight, italic: effItalic}
	var gen uint64
	if r >= 0 && r <= 0xFFFF {
		c.mu.RLock()
		gen = c.cacheGen
		bkt := c.styleBuckets[sKey]
		c.mu.RUnlock()
		if bkt != nil {
			if packed := bkt.loadPacked(r); packed != 0 {
				if face, gid, ok := unpackFaceFromSlots(c.faceSlots.Load(), packed); ok {
					return face, gid
				}
			}
		}
		if r >= 128 {
			c.mu.RLock()
			if cached, ok := c.runeCache[key]; ok {
				c.mu.RUnlock()
				return cached.face, cached.gid
			}
			c.mu.RUnlock()
		}
	} else {
		c.mu.RLock()
		gen = c.cacheGen
		if cached, ok := c.runeCache[key]; ok {
			c.mu.RUnlock()
			return cached.face, cached.gid
		}
		c.mu.RUnlock()
	}
	primary := c.resolveFaceNormalized(fam, norm, effWeight, effBold, effItalic)
	isSymFam := isSymbolFontFamily(fam)
	mappedR := r
	useMapped := false
	if isSymFam {
		mappedR = mapSymbolFontRune(fam, r)
		if primary != nil && isSymbolFontFamily(primary.Info.Family) {
			if gid, ok := primary.GlyphID(r); ok && gid != 0 {
				c.storeRuneCacheGen(key, primary, gid, gen)
				return primary, gid
			}
		}
		useMapped = mappedR != r
	} else if primary != nil {
		if gid, ok := primary.GlyphID(r); ok && gid != 0 {
			c.storeRuneCacheGen(key, primary, gid, gen)
			return primary, gid
		}
	}
	targetR := r
	if useMapped {
		targetR = mappedR
	}
	if useMapped && primary != nil && !isSymbolFontFamily(primary.Info.Family) {
		if gid, ok := primary.GlyphID(targetR); ok && gid != 0 {
			c.storeRuneCacheGen(key, primary, gid, gen)
			return primary, gid
		}
	}
	if c.lookup != nil {
		if data, idx, err := c.lookup(FontQuery{Family: fam, Weight: effWeight, Bold: effBold, Italic: effItalic, Rune: targetR}); err == nil && len(data) > 0 {
			if f, perr := c.parseAndCache(data, idx); perr == nil {
				f = c.applyFaceVariation(f, effWeight, effItalic)
				if gid, ok := f.GlyphID(targetR); ok && gid != 0 {
					c.storeRuneCacheGen(key, f, gid, gen)
					return f, gid
				}
			}
		}
	}
	pools := make([][]string, 0, 2)
	switch {
	case useMapped || isSymFam:
		pools = append(pools, symbolFallbackFamilies)
	case isEmojiRune(targetR):
		pools = append(pools, emojiFallbackFamilies)
	case isMathSymbolRune(targetR):
		pools = append(pools, mathFallbackFamilies)
	case isBoxDrawingRune(targetR):
		pools = append(pools, boxDrawingFallbackFamilies)
	case isEnclosedRune(targetR):
		pools = append(pools, enclosedFallbackFamilies, cjkFallbackFamilies)
	case isArabicRune(targetR):
		pools = append(pools, arabicFallbackFamilies)
	case isHebrewRune(targetR):
		pools = append(pools, hebrewFallbackFamilies)
	case isThaiRune(targetR):
		pools = append(pools, thaiFallbackFamilies)
	case isLaoRune(targetR):
		pools = append(pools, laoFallbackFamilies)
	case isDevanagariRune(targetR):
		pools = append(pools, devanagariFallbackFamilies)
	case isBengaliRune(targetR):
		pools = append(pools, bengaliFallbackFamilies)
	case isGurmukhiRune(targetR):
		pools = append(pools, gurmukhiFallbackFamilies)
	case isGujaratiRune(targetR):
		pools = append(pools, gujaratiFallbackFamilies)
	case isTamilRune(targetR):
		pools = append(pools, tamilFallbackFamilies)
	case isOriyaRune(targetR):
		pools = append(pools, oriyaFallbackFamilies)
	case isTeluguRune(targetR):
		pools = append(pools, teluguFallbackFamilies)
	case isKannadaRune(targetR):
		pools = append(pools, kannadaFallbackFamilies)
	case isMalayalamRune(targetR):
		pools = append(pools, malayalamFallbackFamilies)
	case isSinhalaRune(targetR):
		pools = append(pools, sinhalaFallbackFamilies)
	case isMyanmarRune(targetR):
		pools = append(pools, myanmarFallbackFamilies)
	case isKhmerRune(targetR):
		pools = append(pools, khmerFallbackFamilies)
	case isTibetanRune(targetR):
		pools = append(pools, tibetanFallbackFamilies)
	case isMongolianRune(targetR):
		pools = append(pools, mongolianFallbackFamilies)
	case isKoreanRune(targetR):
		pools = append(pools, koreanFallbackFamilies, cjkFallbackFamilies)
	case isJapaneseKanaRune(targetR):
		pools = append(pools, japaneseFallbackFamilies, cjkFallbackFamilies)
	case isCJKRune(targetR):
		pools = append(pools, cjkFallbackFamilies)
	case isGreekOrCyrillicRune(targetR):
		pools = append(pools, greekCyrillicFallbackFamilies)
	default:
		pools = append(pools, latinFallbackFamilies)
	}
	for _, pool := range pools {
		for _, fbFam := range pool {
			f := c.lookupDirect(fbFam, effWeight, effBold, effItalic)
			if f == nil || f == primary {
				continue
			}
			if gid, ok := f.GlyphID(targetR); ok && gid != 0 {
				c.storeRuneCacheGen(key, f, gid, gen)
				if c.warning != nil && primary != nil {
					c.warnFontFallback("glyph:"+key.family+"->"+normalizeFontFamily(f.Info.Family), fam, f)
				}
				return f, gid
			}
		}
	}
	c.mu.RLock()
	embList := append([]embeddedFontEntry(nil), c.embeddedList...)
	c.mu.RUnlock()
	bestEmbScore := -1
	var bestEmbFace *basefont.Face
	var bestEmbGID uint16
	for _, e := range embList {
		if e.face == nil || e.face == primary {
			continue
		}
		if !isSymFam && !useMapped && (isSymbolFontFamily(e.family) || isSymbolFontFamily(e.face.Info.Family)) {
			continue
		}
		gid, ok := e.face.GlyphID(targetR)
		if !ok || gid == 0 {
			continue
		}
		ew := basefont.EffectiveWeight(e.weight, e.bold)
		diff := ew - effWeight
		if diff < 0 {
			diff = -diff
		}
		sc := 100 - diff/5
		if sc < 0 {
			sc = 0
		}
		if e.italic == effItalic {
			sc += 40
		}
		if sc > bestEmbScore {
			bestEmbScore = sc
			bestEmbFace = e.face
			bestEmbGID = gid
		}
	}
	if bestEmbFace != nil {
		bestEmbFace = c.applyFaceVariation(bestEmbFace, effWeight, effItalic)
		c.storeRuneCacheGen(key, bestEmbFace, bestEmbGID, gen)
		if c.warning != nil && primary != nil {
			c.warnFontFallback("glyph:"+key.family+"->"+normalizeFontFamily(bestEmbFace.Info.Family), fam, bestEmbFace)
		}
		return bestEmbFace, bestEmbGID
	}
	for _, res := range []*basefont.Resolver{c.fsResolver, c.dirResolver, c.resolver} {
		if res == nil || (res == c.resolver && c.disableSystem) {
			continue
		}
		if f, gid := res.FindGlyphFallback(targetR, effWeight, effBold, effItalic); f != nil && f != primary && gid != 0 {
			f = c.applyFaceVariation(f, effWeight, effItalic)
			c.storeRuneCacheGen(key, f, gid, gen)
			if c.warning != nil && primary != nil {
				c.warnFontFallback("glyph:"+key.family+"->"+normalizeFontFamily(f.Info.Family), fam, f)
			}
			return f, gid
		}
	}
	if primary != nil {
		if gid, ok := primary.GlyphID(targetR); ok {
			c.storeRuneCacheGen(key, primary, gid, gen)
			return primary, gid
		}
		if targetR != r {
			if gid, ok := primary.GlyphID(r); ok {
				c.storeRuneCacheGen(key, primary, gid, gen)
				return primary, gid
			}
		}
	}
	c.storeRuneCacheGen(key, primary, 0, gen)
	return primary, 0
}

// evictStyleBucketsLocked 在持有写锁前提下按批淘汰styleBuckets并同步清理styleCache中指向已淘汰桶的失效引用
func (c *fontCatalog) evictStyleBucketsLocked() {
	if len(c.styleBuckets) < fontCatalogMaxStyleEntries {
		return
	}
	drop := fontCatalogMaxStyleEntries / 4
	if drop < 1 {
		drop = 1
	}
	evicted := make(map[*fontStyleBucket]struct{}, drop)
	for k, bkt := range c.styleBuckets {
		delete(c.styleBuckets, k)
		if bkt != nil {
			evicted[bkt] = struct{}{}
		}
		drop--
		if drop == 0 {
			break
		}
	}
	if len(evicted) > 0 && len(c.styleCache) > 0 {
		for sk, st := range c.styleCache {
			if _, gone := evicted[st.bucket]; gone {
				delete(c.styleCache, sk)
			}
		}
	}
}

// storeRuneCache 将码点回退结果写入ASCII无锁分桶或并发安全非ASCII映射缓存
// 入参: key 字体样式与码点组合缓存键, face 命中的字体面, gid 对应字形编号
func (c *fontCatalog) storeRuneCache(key fontRuneKey, face *basefont.Face, gid uint16) {
	c.mu.RLock()
	gen := c.cacheGen
	c.mu.RUnlock()
	c.storeRuneCacheGen(key, face, gid, gen)
}

// storeRuneCacheGen 按缓存代次校验将码点回退结果打包写入ASCII/BMP无指针noscan分桶与并发安全映射缓存
// 入参: key 字体样式与码点组合缓存键, face 命中的字体面, gid 对应字形编号, gen 发起解析时的缓存代次
func (c *fontCatalog) storeRuneCacheGen(key fontRuneKey, face *basefont.Face, gid uint16, gen uint64) {
	rg := makeResolvedGlyph(face, gid)
	sKey := fontStyleKey{family: key.family, weight: key.weight, italic: key.italic}
	isBMP := key.r >= 0 && key.r <= 0xFFFF
	if isBMP {
		c.mu.RLock()
		if c.cacheGen != gen {
			c.mu.RUnlock()
			return
		}
		bkt := c.styleBuckets[sKey]
		var fidx, fflags uint16
		haveSlot := face == nil
		if face != nil && c.faceSlotIndex != nil {
			if idx, ok := c.faceSlotIndex[face]; ok {
				if cur := c.faceSlots.Load(); cur != nil && int(idx) <= len(*cur) {
					fidx = idx
					fflags = (*cur)[idx-1].flags
					haveSlot = true
				}
			}
		}
		if bkt != nil && haveSlot {
			c.mu.RUnlock()
			if packed := packResolvedGlyph(key.r, fidx, fflags, rg); packed != 0 {
				bkt.storePacked(key.r, packed)
				return
			}
		} else {
			c.mu.RUnlock()
		}
		c.mu.Lock()
		if c.cacheGen != gen {
			c.mu.Unlock()
			return
		}
		if c.styleBuckets == nil {
			c.styleBuckets = make(map[fontStyleKey]*fontStyleBucket, 16)
		}
		bkt = c.styleBuckets[sKey]
		if bkt == nil {
			c.evictStyleBucketsLocked()
			bkt = &fontStyleBucket{}
			c.styleBuckets[sKey] = bkt
		}
		fidx, fflags = c.registerFaceSlotLocked(face)
		c.mu.Unlock()
		if packed := packResolvedGlyph(key.r, fidx, fflags, rg); packed != 0 {
			bkt.storePacked(key.r, packed)
			return
		}
	}
	c.mu.Lock()
	if c.cacheGen == gen {
		evictMapBatch(c.runeCache, fontCatalogMaxRuneEntries)
		c.runeCache[key] = rg
	}
	c.mu.Unlock()
}

// resolveGlyphVariant 按优先主字体与已注册嵌入式字体的顺序查找OpenType cmap Format 14变体选择符字形映射
// 入参: primary 当前基础字符所属字体面, effWeight 有效字重, effItalic 有效斜体标志, baseR 基础码点, vs 变体选择符码点
// 返回: *basefont.Face 命中的字体面, uint16 目标字形编号, bool 是否命中Format 14变体映射
func (c *fontCatalog) resolveGlyphVariant(primary *basefont.Face, effWeight int, effItalic bool, baseR, vs rune) (*basefont.Face, uint16, bool) {
	if primary != nil && primary.HasUVS() {
		if gid, ok := primary.GlyphVariantID(baseR, vs); ok && gid != 0 {
			return primary, gid, true
		}
	}
	if c == nil {
		return nil, 0, false
	}
	c.mu.RLock()
	embList := append([]embeddedFontEntry(nil), c.embeddedList...)
	c.mu.RUnlock()
	bestScore := -1
	var bestFace *basefont.Face
	var bestGID uint16
	for _, e := range embList {
		if e.face == nil || e.face == primary || !e.face.HasUVS() {
			continue
		}
		gid, ok := e.face.GlyphVariantID(baseR, vs)
		if !ok || gid == 0 {
			continue
		}
		ew := basefont.EffectiveWeight(e.weight, e.bold)
		diff := ew - effWeight
		if diff < 0 {
			diff = -diff
		}
		sc := 100 - diff/5
		if sc < 0 {
			sc = 0
		}
		if e.italic == effItalic {
			sc += 40
		}
		if sc > bestScore {
			bestScore = sc
			bestFace = e.face
			bestGID = gid
		}
	}
	if bestFace != nil {
		return c.applyFaceVariation(bestFace, effWeight, effItalic), bestGID, true
	}
	return nil, 0, false
}

// measureRunesWithWeight 按100..900精确字重、实际分段字体GSUB变长替换、完整GPOS定位与尾端合成斜体防裁切补偿完成文本塑形
// 入参: family 字体族名, weight 显式100..900字重（0按bold与族名推断）, bold 是否粗体, italic 是否斜体, sizePt 字号pt, text 待整形文本, rtl 是否按从右到左方向整形
// 返回: []positionedGlyph 视觉定位字形切片, float64 文本总排版宽度pt
func (c *fontCatalog) measureRunesWithWeight(family string, weight int, bold, italic bool, sizePt float64, text string, rtl bool) ([]positionedGlyph, float64) {
	return c.measureRunesWithOpenType(family, weight, bold, italic, sizePt, text, rtl, nil)
}

// resolveCachedStyle 查询或缓存原始族名与样式对应的规范化键、有效字重粗斜体及ASCII无锁快查桶
// 入参: family 原始字体族名, weight 显式字重, bold 是否粗体, italic 是否斜体
// 返回: resolvedFontStyle 解析并缓存的字体样式
func (c *fontCatalog) resolveCachedStyle(family string, weight int, bold, italic bool) resolvedFontStyle {
	if c != nil {
		key := fontLineMetricsKey{family: family, weight: weight, bold: bold, italic: italic}
		c.mu.RLock()
		gen := c.cacheGen
		if st, ok := c.styleCache[key]; ok {
			c.mu.RUnlock()
			return st
		}
		c.mu.RUnlock()
		fam := strings.TrimSpace(family)
		if fam == "" {
			fam = "Calibri"
		}
		norm := normalizeFontFamily(fam)
		ew, eb, ei := resolveEffectiveStyle(fam, weight, bold, italic)
		sKey := fontStyleKey{family: norm, weight: ew, italic: ei}
		c.mu.Lock()
		if c.cacheGen != gen {
			c.mu.Unlock()
			return resolvedFontStyle{fam: fam, norm: norm, effWeight: ew, effBold: eb, effItalic: ei}
		}
		if st, ok := c.styleCache[key]; ok {
			c.mu.Unlock()
			return st
		}
		if c.styleCache == nil {
			c.styleCache = make(map[fontLineMetricsKey]resolvedFontStyle, 16)
		}
		if c.styleBuckets == nil {
			c.styleBuckets = make(map[fontStyleKey]*fontStyleBucket, 16)
		}
		bkt := c.styleBuckets[sKey]
		if bkt == nil {
			c.evictStyleBucketsLocked()
			bkt = &fontStyleBucket{}
			c.styleBuckets[sKey] = bkt
		}
		st := resolvedFontStyle{fam: fam, norm: norm, effWeight: ew, effBold: eb, effItalic: ei, bucket: bkt}
		evictMapBatch(c.styleCache, fontCatalogMaxStyleEntries)
		c.styleCache[key] = st
		c.mu.Unlock()
		return st
	}
	fam := strings.TrimSpace(family)
	if fam == "" {
		fam = "Calibri"
	}
	norm := normalizeFontFamily(fam)
	ew, eb, ei := resolveEffectiveStyle(fam, weight, bold, italic)
	return resolvedFontStyle{fam: fam, norm: norm, effWeight: ew, effBold: eb, effItalic: ei}
}

// measureRunesWithOpenType 按字重、脚本感知GSUB可选特性与kern阈值控制完成完整OpenType文本塑形
// 入参: family 字体族名, weight 显式100..900字重（0按bold与族名推断）, bold 是否粗体, italic 是否斜体, sizePt 字号pt, text 待整形文本, rtl 是否按从右到左方向整形, ot Run级OpenType高级排版特性（可为nil）
// 返回: []positionedGlyph 视觉定位字形切片, float64 文本总排版宽度pt
func (c *fontCatalog) measureRunesWithOpenType(family string, weight int, bold, italic bool, sizePt float64, text string, rtl bool, ot *OpenTypeFeatures) ([]positionedGlyph, float64) {
	return c.measureRunesWithOpenTypeOpts(family, weight, bold, italic, sizePt, text, rtl, ot, "", false)
}

// measureRunesWithOpenTypeOpts 按字重、语言系统locl、OpenType特性与显式标点压缩开关完成完整OpenType文本塑形
// 入参: family 字体族名, weight 显式100..900字重（0按bold与族名推断）, bold 是否粗体, italic 是否斜体, sizePt 字号pt, text 待整形文本, rtl 是否按从右到左方向整形, ot Run级OpenType高级排版特性（可为nil）, lang BCP47或OpenType语言标签, disablePunctCompress 是否禁用内置CJK连续标点与chws压缩
// 返回: []positionedGlyph 视觉定位字形切片, float64 文本总排版宽度pt
func (c *fontCatalog) measureRunesWithOpenTypeOpts(family string, weight int, bold, italic bool, sizePt float64, text string, rtl bool, ot *OpenTypeFeatures, lang string, disablePunctCompress bool) ([]positionedGlyph, float64) {
	if text == "" || sizePt <= 0 {
		return nil, 0
	}
	st := c.resolveCachedStyle(family, weight, bold, italic)
	fam, norm, effWeight, effBold, effItalic := st.fam, st.norm, st.effWeight, st.effBold, st.effItalic
	type rawItem struct {
		r           rune
		byteStart   int
		byteEnd     int
		origIdx     int
		face        *basefont.Face
		gid         uint16
		zero        bool
		isIgnorable bool
		isMark      bool
		cached      bool
		dupSource   bool
		extraVS     string
	}
	var rawStack [128]rawItem
	var raw []rawItem
	if len(text) <= len(rawStack) {
		raw = rawStack[:0]
	} else {
		raw = make([]rawItem, 0, utf8.RuneCountInString(text))
	}
	hasNonZero := false
	hasZero := false
	hasIgnorable := false
	hasMirrored := false
	idx := 0
	for off := 0; off < len(text); {
		r, sz := utf8.DecodeRuneInString(text[off:])
		if rtl {
			if m, ok := bidiMirrorMap[r]; ok {
				r = m
				hasMirrored = true
			}
		}
		if r == '\r' || r == '\n' || r == 0 || r == '\u200B' || r == '\u200C' || r == '\u200E' || r == '\u200F' || r == '\uFEFF' || (r >= 0x202A && r <= 0x202E) || (r >= 0x2066 && r <= 0x2069) {
			raw = append(raw, rawItem{r: r, byteStart: off, byteEnd: off + sz, origIdx: idx, zero: true})
			hasZero = true
		} else if r == '\u200D' || isVariationSelectorRune(r) {
			raw = append(raw, rawItem{r: r, byteStart: off, byteEnd: off + sz, origIdx: idx, isIgnorable: true})
			hasIgnorable = true
		} else {
			raw = append(raw, rawItem{r: r, byteStart: off, byteEnd: off + sz, origIdx: idx})
			hasNonZero = true
		}
		off += sz
		idx++
	}
	if c != nil && hasNonZero {
		noExt := c.hasNoExternalSource()
		bkt := st.bucket
		needRuneLock := false
		needSlow := false
		if bkt != nil {
			slotsPtr := c.faceSlots.Load()
			for i := range raw {
				if raw[i].zero || raw[i].isIgnorable {
					continue
				}
				r := raw[i].r
				if r >= 0 && r <= 0xFFFF {
					if packed := bkt.loadPacked(r); packed != 0 {
						if face, gid, ok := unpackFaceFromSlots(slotsPtr, packed); ok {
							raw[i].face = face
							raw[i].gid = gid
							raw[i].cached = true
							continue
						}
					}
					if r < 128 {
						needSlow = true
					} else {
						needRuneLock = true
					}
				} else {
					needRuneLock = true
				}
			}
		} else {
			needRuneLock = true
		}
		emptyEmbedded := false
		if needRuneLock || (noExt && needSlow) {
			baseKey := fontRuneKey{family: norm, weight: effWeight, italic: effItalic}
			c.mu.RLock()
			emptyEmbedded = noExt && len(c.embeddedList) == 0
			if !emptyEmbedded && needRuneLock {
				for i := range raw {
					if raw[i].zero || raw[i].isIgnorable || raw[i].cached {
						continue
					}
					baseKey.r = raw[i].r
					if cached, ok := c.runeCache[baseKey]; ok {
						raw[i].face = cached.face
						raw[i].gid = cached.gid
						raw[i].cached = true
					} else {
						needSlow = true
					}
				}
			}
			c.mu.RUnlock()
		}
		if emptyEmbedded {
			if c.warning != nil {
				c.warnFontFallback("face:"+norm, fam, nil)
			}
		} else if needSlow {
			for i := range raw {
				if raw[i].zero || raw[i].isIgnorable || raw[i].cached {
					continue
				}
				raw[i].face, raw[i].gid = c.resolveGlyphNormalized(fam, norm, effWeight, effBold, effItalic, raw[i].r)
			}
		}
	}
	if hasIgnorable {
		appendVS := func(prev *rawItem, it rawItem) {
			if hasMirrored {
				prev.extraVS += string(it.r)
				return
			}
			if prev.extraVS == "" && prev.byteEnd == it.byteStart {
				prev.byteEnd = it.byteEnd
				return
			}
			prev.extraVS += string(it.r)
		}
		w := 0
		for i := 0; i < len(raw); i++ {
			it := raw[i]
			if !isVariationSelectorRune(it.r) {
				raw[w] = it
				w++
				continue
			}
			if w == 0 || raw[w-1].zero || raw[w-1].r == '\u200D' {
				it.zero = true
				it.isIgnorable = false
				hasZero = true
				raw[w] = it
				w++
				continue
			}
			prev := &raw[w-1]
			if isVariationSelectorRune(prev.r) {
				appendVS(prev, it)
				continue
			}
			vs := it.r
			if prev.face != nil && prev.face.HasUVS() {
				if vGID, ok := prev.face.GlyphVariantID(prev.r, vs); ok && vGID != 0 {
					prev.gid = vGID
					appendVS(prev, it)
					continue
				}
			}
			if prev.face != nil && (vs == '\uFE0E' || vs == '\uFE0F') {
				if vsGID, ok := prev.face.GlyphID(vs); ok && vsGID != 0 {
					it.face = prev.face
					it.gid = vsGID
					it.zero = false
					it.isIgnorable = true
					raw[w] = it
					w++
					continue
				}
			}
			if c != nil {
				if vFace, vGID, ok := c.resolveGlyphVariant(prev.face, effWeight, effItalic, prev.r, vs); ok && vFace != nil && vGID != 0 {
					prev.face = vFace
					prev.gid = vGID
					appendVS(prev, it)
					continue
				}
			}
			appendVS(prev, it)
		}
		raw = raw[:w]
		for i := range raw {
			raw[i].origIdx = i
			if raw[i].r != '\u200D' {
				continue
			}
			prevIdx := -1
			for p := i - 1; p >= 0; p-- {
				if raw[p].zero {
					break
				}
				if raw[p].r == '\u200D' {
					continue
				}
				prevIdx = p
				break
			}
			nextIdx := -1
			for n := i + 1; n < len(raw); n++ {
				if raw[n].zero {
					break
				}
				if raw[n].r == '\u200D' {
					continue
				}
				nextIdx = n
				break
			}
			bound := false
			if prevIdx >= 0 && nextIdx >= 0 {
				pf := raw[prevIdx].face
				if pf != nil && raw[nextIdx].face == pf && classifyComplexOpenTypeScript(raw[prevIdx].r) == "" && classifyComplexOpenTypeScript(raw[nextIdx].r) == "" {
					if zwjGID, ok := pf.GlyphID('\u200D'); ok && zwjGID != 0 {
						raw[i].face = pf
						raw[i].gid = zwjGID
						raw[i].zero = false
						raw[i].isIgnorable = true
						bound = true
					}
				}
			}
			if !bound {
				raw[i].zero = true
				raw[i].isIgnorable = false
				hasZero = true
			}
		}
	}
	scale := sizePt / 1000.0
	enableKern := ot != nil && ot.KernThreshold > 0 && sizePt >= ot.KernThreshold
	hasLang := strings.TrimSpace(lang) != ""
	if !rtl && !hasZero && !hasIgnorable && len(raw) > 0 && !hasExtraOpenTypeGSUBFeatures(ot) {
		caltAllowed := ot == nil || ot.ContextualAlts == nil || *ot.ContextualAlts
		fastOK := true
		prevCJKPunct := uint8(0)
		for i := range raw {
			it := &raw[i]
			f := it.face
			if f == nil || it.gid == 0 || f.HasColorTable() {
				fastOK = false
				break
			}
			if f.IsMarkGlyph(it.gid) || isCombiningMarkRune(it.r) {
				fastOK = false
				break
			}
			if !disablePunctCompress {
				curPunct := cjkPunctCompressionKind(it.r)
				if prevCJKPunct != 0 && curPunct != 0 {
					fastOK = false
					break
				}
				prevCJKPunct = curPunct
			}
			r := it.r
			if (r >= 0x0590 && classifyComplexOpenTypeScript(r) != "") || isEmojiRegionalIndicator(r) || isEmojiRune(r) {
				fastOK = false
				break
			}
		}
		if fastOK {
			for s := 0; s < len(raw); {
				f := raw[s].face
				firstBasic := classifyBasicOpenTypeScriptFast(raw[s].r)
				segHasPunct := !disablePunctCompress && cjkPunctCompressionKind(raw[s].r) != 0
				e := s + 1
				for e < len(raw) && raw[e].face == f {
					nb := classifyBasicOpenTypeScriptFast(raw[e].r)
					if firstBasic != "" && nb != "" && nb != firstBasic {
						break
					}
					if firstBasic == "" && nb != "" {
						firstBasic = nb
					}
					if !disablePunctCompress && !segHasPunct && cjkPunctCompressionKind(raw[e].r) != 0 {
						segHasPunct = true
					}
					e++
				}
				segScript := firstBasic
				if segScript == "" {
					segScript = "DFLT"
				}
				if f.HasActiveGPOSForPlainLang(segScript, lang, enableKern, false, segHasPunct) {
					gposHit := false
					for k := s; k < e; k++ {
						if f.IsGIDAffectedByGPOSForPlainLang(segScript, lang, raw[k].gid, enableKern, false, segHasPunct) {
							gposHit = true
							break
						}
					}
					if gposHit {
						fastOK = false
						break
					}
				}
				hasGSUB := f.HasActiveGSUBForLang(segScript, lang, "ccmp", "rlig")
				if hasLang && !hasGSUB {
					hasGSUB = f.HasActiveGSUBForLang(segScript, lang, "locl")
				}
				enableCalt := caltAllowed && (segScript == "latn" || segScript == "cyrl" || segScript == "grek")
				if enableCalt && !hasGSUB {
					hasGSUB = f.HasActiveGSUBForLang(segScript, lang, "calt")
				}
				if hasGSUB {
					var gidBuf [64]uint16
					segLen := e - s
					var segGIDs []uint16
					if segLen <= len(gidBuf) {
						segGIDs = gidBuf[:segLen]
					} else {
						segGIDs = make([]uint16, segLen)
					}
					for k := 0; k < segLen; k++ {
						segGIDs[k] = raw[s+k].gid
					}
					var featBuf [4]string
					feats := featBuf[:0]
					if hasLang {
						feats = append(feats, "locl")
					}
					feats = append(feats, "ccmp", "rlig")
					if enableCalt {
						feats = append(feats, "calt")
					}
					if f.IsAnyGIDAffectedByGSUBForLang(segScript, lang, segGIDs, feats...) {
						fastOK = false
						break
					}
				}
				s = e
			}
		}
		if fastOK {
			glyphs := make([]positionedGlyph, len(raw))
			synBoldEM := fontSyntheticBoldAdvanceRatio * 1000.0
			var lastFace *basefont.Face
			needSynBold := false
			x := 0.0
			for i := range raw {
				it := raw[i]
				f := it.face
				if f != lastFace {
					lastFace = f
					needSynBold = effBold && !f.Info.Bold && basefont.EffectiveWeight(f.Info.Weight, f.Info.Bold) < 600
				}
				advEM := f.Advance(it.gid)
				if needSynBold && it.r != ' ' && it.r != '\t' && advEM > 0 {
					advEM += synBoldEM
				}
				adv := advEM * scale
				glyphs[i] = positionedGlyph{
					Face:    f,
					GID:     it.gid,
					X:       x,
					Advance: adv,
					Rune:    it.r,
					Cluster: text[it.byteStart:it.byteEnd],
				}
				x += adv
			}
			totalW := x
			if effItalic {
				overhang := sizePt * fontSyntheticItalicOverhangRatio
				for i := len(glyphs) - 1; i >= 0; i-- {
					g := glyphs[i]
					if g.Rune == 0 || g.Rune == ' ' || g.Rune == '\t' || g.Rune == '\r' || g.Rune == '\n' {
						continue
					}
					if g.Face == nil || !g.Face.Info.Italic {
						if rightEdge := g.X + g.Advance + overhang; rightEdge > totalW {
							totalW = rightEdge
						}
					}
					break
				}
			}
			return glyphs, totalW
		}
	}
	for i := range raw {
		if raw[i].zero || raw[i].isIgnorable {
			continue
		}
		raw[i].isMark = (raw[i].face != nil && raw[i].gid != 0 && raw[i].face.IsMarkGlyph(raw[i].gid)) || isCombiningMarkRune(raw[i].r)
	}
	type shapedItem struct {
		r       rune
		cluster string
		face    *basefont.Face
		gid     uint16
		script  string
		zero    bool
		isMark  bool
		compIdx int
	}
	var shapedStack [128]shapedItem
	var shaped []shapedItem
	if len(raw) <= len(shapedStack) {
		shaped = shapedStack[:0]
	} else {
		shaped = make([]shapedItem, 0, len(raw))
	}
	sliceCluster := func(seg []rawItem, sIdx, eIdx int, isMk bool, claimedMark []bool) string {
		if eIdx-sIdx == 1 {
			it := seg[sIdx]
			if it.dupSource {
				return ""
			}
			if !hasMirrored && it.byteStart >= 0 && it.byteStart <= it.byteEnd && it.byteEnd <= len(text) {
				if it.extraVS == "" {
					return text[it.byteStart:it.byteEnd]
				}
				return text[it.byteStart:it.byteEnd] + it.extraVS
			}
			if it.extraVS != "" {
				return string(it.r) + it.extraVS
			}
			return string(it.r)
		}
		minStart := len(text)
		maxEnd := 0
		sumBytes := 0
		hasExtraVS := false
		var seenOrigStack [8]int
		seenOrig := seenOrigStack[:0]
		var keepIdxStack [8]int
		keepIdx := keepIdxStack[:0]
		for k := sIdx; k < eIdx; k++ {
			if !isMk && k > sIdx && k < eIdx-1 && seg[k].isMark && (claimedMark == nil || claimedMark[k]) {
				continue
			}
			if seg[k].dupSource {
				continue
			}
			oi := seg[k].origIdx
			dup := false
			for _, prev := range seenOrig {
				if prev == oi {
					dup = true
					break
				}
			}
			if dup {
				continue
			}
			seenOrig = append(seenOrig, oi)
			keepIdx = append(keepIdx, k)
			if seg[k].extraVS != "" {
				hasExtraVS = true
			}
			bs, be := seg[k].byteStart, seg[k].byteEnd
			if bs < minStart {
				minStart = bs
			}
			if be > maxEnd {
				maxEnd = be
			}
			if be >= bs {
				sumBytes += be - bs
			}
		}
		if len(keepIdx) == 0 {
			return ""
		}
		if !hasMirrored && !hasExtraVS && minStart >= 0 && minStart <= maxEnd && maxEnd <= len(text) && maxEnd-minStart == sumBytes {
			return text[minStart:maxEnd]
		}
		for i := 1; i < len(keepIdx); i++ {
			key := keepIdx[i]
			keyOrig := seg[key].origIdx
			j := i - 1
			for j >= 0 && seg[keepIdx[j]].origIdx > keyOrig {
				keepIdx[j+1] = keepIdx[j]
				j--
			}
			keepIdx[j+1] = key
		}
		var cb strings.Builder
		for _, k := range keepIdx {
			it := seg[k]
			if !hasMirrored && it.byteStart >= 0 && it.byteStart <= it.byteEnd && it.byteEnd <= len(text) {
				cb.WriteString(text[it.byteStart:it.byteEnd])
			} else {
				cb.WriteRune(it.r)
			}
			if it.extraVS != "" {
				cb.WriteString(it.extraVS)
			}
		}
		return cb.String()
	}
	emitMapped := func(f *basefont.Face, seg []rawItem, segScript string, out []basefont.ShapedGlyph, mapSource func(int) (int, int)) {
		var claimedStack [128]bool
		var claimedMark []bool
		if len(seg) > 2 && len(out) > 1 {
			if len(seg) <= len(claimedStack) {
				claimedMark = claimedStack[:len(seg)]
				clear(claimedMark)
			} else {
				claimedMark = make([]bool, len(seg))
			}
			for _, sg := range out {
				s0, e0 := mapSource(sg.SourceIndex)
				if sg.SourceEnd > sg.SourceIndex {
					_, e2 := mapSource(sg.SourceEnd - 1)
					if e2 > e0 {
						e0 = e2
					}
				}
				if s0 >= 0 && s0 < len(seg) && e0 == s0+1 {
					if seg[s0].isMark || (f != nil && sg.GID != 0 && f.IsMarkGlyph(sg.GID)) {
						claimedMark[s0] = true
					}
				}
			}
		}
		prevStart, prevEnd := -1, -1
		for _, sg := range out {
			sIdx, eIdx := mapSource(sg.SourceIndex)
			if sg.SourceEnd > sg.SourceIndex {
				_, e2 := mapSource(sg.SourceEnd - 1)
				if e2 > eIdx {
					eIdx = e2
				}
			}
			if sIdx < 0 {
				sIdx = 0
			}
			if sIdx >= len(seg) {
				sIdx = len(seg) - 1
			}
			if eIdx <= sIdx {
				eIdx = sIdx + 1
			}
			if eIdx > len(seg) {
				eIdx = len(seg)
			}
			if eIdx-sIdx == 1 && seg[sIdx].zero && sg.GID == 0 {
				cl := sliceCluster(seg, sIdx, eIdx, false, claimedMark)
				shaped = append(shaped, shapedItem{
					r:       seg[sIdx].r,
					cluster: cl,
					zero:    true,
					compIdx: -1,
				})
				continue
			}
			if eIdx-sIdx == 1 && seg[sIdx].isIgnorable && sg.GID == seg[sIdx].gid {
				cl := sliceCluster(seg, sIdx, eIdx, false, claimedMark)
				if isVariationSelectorRune(seg[sIdx].r) && len(shaped) > 0 {
					shaped[len(shaped)-1].cluster += cl
				} else {
					shaped = append(shaped, shapedItem{
						r:       seg[sIdx].r,
						cluster: cl,
						zero:    true,
						compIdx: -1,
					})
				}
				continue
			}
			isMk := (f != nil && sg.GID != 0 && f.IsMarkGlyph(sg.GID)) || (eIdx-sIdx == 1 && seg[sIdx].isMark)
			cluster := ""
			if sIdx != prevStart || eIdx != prevEnd || isMk {
				cluster = sliceCluster(seg, sIdx, eIdx, isMk, claimedMark)
			}
			if !isMk {
				prevStart, prevEnd = sIdx, eIdx
			}
			shaped = append(shaped, shapedItem{
				r:       seg[sIdx].r,
				cluster: cluster,
				face:    f,
				gid:     sg.GID,
				script:  segScript,
				isMark:  isMk,
				compIdx: sg.CompIndex,
			})
		}
	}
	var allRunes []rune
	for s := 0; s < len(raw); {
		it := raw[s]
		if it.zero {
			cl := text[it.byteStart:it.byteEnd]
			if hasMirrored {
				cl = string(it.r) + it.extraVS
			} else if it.extraVS != "" {
				cl += it.extraVS
			}
			shaped = append(shaped, shapedItem{r: it.r, cluster: cl, zero: true, compIdx: -1})
			s++
			continue
		}
		if it.face == nil || it.gid == 0 {
			cl := text[it.byteStart:it.byteEnd]
			if hasMirrored {
				cl = string(it.r) + it.extraVS
			} else if it.extraVS != "" {
				cl += it.extraVS
			}
			shaped = append(shaped, shapedItem{r: it.r, cluster: cl, face: it.face, gid: it.gid, isMark: it.isMark, compIdx: -1})
			s++
			continue
		}
		isEmojiSegRune := func(r rune) bool {
			return r == '\u200D' || isEmojiRegionalIndicator(r) || isEmojiRune(r) || isEmojiModifier(r) || r == '\u20E3' || (r >= 0xE0020 && r <= 0xE007F)
		}
		f := it.face
		firstComplex := classifyComplexOpenTypeScript(it.r)
		firstBasic := ""
		firstEmoji := false
		if firstComplex == "" {
			firstBasic = classifyBasicOpenTypeScript(it.r)
			if firstBasic == "" {
				firstEmoji = isEmojiSegRune(it.r)
			}
		}
		e := s + 1
		for e < len(raw) {
			if raw[e].zero {
				if firstComplex != "" && firstComplex != "arab" && firstComplex != "hebr" && firstComplex != "mong" && firstComplex != "thai" && firstComplex != "lao " && (raw[e].r == '\u200C' || raw[e].r == '\u200D') {
					e++
					continue
				}
				break
			}
			if raw[e].face != f || raw[e].gid == 0 {
				break
			}
			nextComplex := classifyComplexOpenTypeScript(raw[e].r)
			if firstComplex == "" && nextComplex != "" {
				break
			}
			if firstComplex != "" && nextComplex != "" && nextComplex != firstComplex {
				break
			}
			if firstComplex != "" && nextComplex == "" && (unicode.IsLetter(raw[e].r) || isCJKRune(raw[e].r) || isEmojiRune(raw[e].r) || isEmojiRegionalIndicator(raw[e].r)) {
				break
			}
			if firstComplex == "" {
				nb := classifyBasicOpenTypeScript(raw[e].r)
				ne := nb == "" && isEmojiSegRune(raw[e].r)
				if firstEmoji {
					if nb != "" {
						break
					}
				} else if firstBasic != "" {
					if ne || (nb != "" && nb != firstBasic) {
						break
					}
				} else {
					if ne {
						firstEmoji = true
					} else if nb != "" {
						firstBasic = nb
					}
				}
			}
			e++
		}
		for e > s+1 && raw[e-1].zero {
			e--
		}
		seg := raw[s:e]
		segScript := firstComplex
		if segScript == "" {
			if firstBasic != "" {
				segScript = firstBasic
			} else {
				segScript = "DFLT"
			}
		}
		switch {
		case segScript == "arab":
			if f.HasArabicGSUB() {
				if allRunes == nil {
					allRunes = make([]rune, len(raw))
					for k := range raw {
						allRunes[k] = raw[k].r
					}
				}
				items := make([]basefont.ShapedGlyph, len(seg))
				for k := range seg {
					items[k] = basefont.ShapedGlyph{
						GID:         seg[k].gid,
						SourceIndex: k,
						SourceEnd:   k + 1,
						CompIndex:   -1,
						Mask:        arabicJoinMaskForIndex(allRunes, seg[k].origIdx),
					}
				}
				var stage1 []basefont.MaskedFeatureSpec
				if hasLang {
					stage1 = append(stage1, basefont.MaskedFeatureSpec{Tag: "locl", Mask: 0})
				}
				stage1 = append(stage1,
					basefont.MaskedFeatureSpec{Tag: "ccmp", Mask: 0},
					basefont.MaskedFeatureSpec{Tag: "stch", Mask: otMaskStch},
				)
				items = f.ApplyGSUBMaskedForLang("arab", lang, items, stage1...)
				stage2 := []basefont.MaskedFeatureSpec{
					{Tag: "isol", Mask: otMaskIsol},
					{Tag: "init", Mask: otMaskInit},
					{Tag: "medi", Mask: otMaskMedi},
					{Tag: "med2", Mask: otMaskMed2},
					{Tag: "fina", Mask: otMaskFina},
					{Tag: "fin2", Mask: otMaskFin2},
					{Tag: "fin3", Mask: otMaskFin3},
				}
				items = f.ApplyGSUBMaskedForLang("arab", lang, items, stage2...)
				arabFeats := buildOpenTypeGSUBFeaturesWithLang("arab", ot, lang)
				stage3 := make([]basefont.MaskedFeatureSpec, 0, len(arabFeats))
				for _, ft := range arabFeats {
					if ft == "jalt" {
						stage3 = append(stage3, basefont.MaskedFeatureSpec{Tag: ft, Mask: otMaskJalt})
					} else {
						stage3 = append(stage3, basefont.MaskedFeatureSpec{Tag: ft, Mask: 0})
					}
				}
				items = f.ApplyGSUBMaskedForLang("arab", lang, items, stage3...)
				emitMapped(f, seg, "arab", items, func(idx int) (int, int) {
					return idx, idx + 1
				})
			} else {
				segRunes := make([]rune, len(seg))
				for k := range seg {
					segRunes[k] = seg[k].r
				}
				fbRunes := []rune(shapeArabicPresentationForms(string(segRunes)))
				for _, r := range fbRunes {
					var rf *basefont.Face
					var rgid uint16
					if c != nil {
						rf, rgid = c.resolveGlyphNormalized(fam, norm, effWeight, effBold, effItalic, r)
					}
					mk := (rf != nil && rgid != 0 && rf.IsMarkGlyph(rgid)) || unicode.Is(unicode.Mn, r) || unicode.Is(unicode.Me, r)
					shaped = append(shaped, shapedItem{
						r:       r,
						cluster: string(r),
						face:    rf,
						gid:     rgid,
						script:  "arab",
						isMark:  mk,
						compIdx: -1,
					})
				}
			}
		case segScript == "mong":
			if allRunes == nil {
				allRunes = make([]rune, len(raw))
				for k := range raw {
					allRunes[k] = raw[k].r
				}
			}
			items := make([]basefont.ShapedGlyph, len(seg))
			for k := range seg {
				items[k] = basefont.ShapedGlyph{
					GID:         seg[k].gid,
					SourceIndex: k,
					SourceEnd:   k + 1,
					CompIndex:   -1,
					Mask:        mongolianJoinMaskForIndex(allRunes, seg[k].origIdx),
					Syllable:    1,
					Barrier:     1,
				}
			}
			var stage1 []basefont.MaskedFeatureSpec
			if hasLang {
				stage1 = append(stage1, basefont.MaskedFeatureSpec{Tag: "locl", Mask: 0})
			}
			stage1 = append(stage1, basefont.MaskedFeatureSpec{Tag: "ccmp", Mask: 0})
			items = f.ApplyGSUBMaskedForLang("mong", lang, items, stage1...)
			items = f.ApplyGSUBMaskedForLang("mong", lang, items,
				basefont.MaskedFeatureSpec{Tag: "isol", Mask: otMaskIsol},
				basefont.MaskedFeatureSpec{Tag: "init", Mask: otMaskInit},
				basefont.MaskedFeatureSpec{Tag: "medi", Mask: otMaskMedi},
				basefont.MaskedFeatureSpec{Tag: "fina", Mask: otMaskFina},
			)
			items = f.ApplyGSUBMaskedForLang("mong", lang, items,
				basefont.MaskedFeatureSpec{Tag: "rlig", Mask: 0},
				basefont.MaskedFeatureSpec{Tag: "calt", Mask: 0},
			)
			emitMapped(f, seg, "mong", items, func(idx int) (int, int) {
				return idx, idx + 1
			})
		case segScript == "thai":
			hasSaraAm := false
			for k := range seg {
				if seg[k].r == 0x0E33 {
					hasSaraAm = true
					break
				}
			}
			workSeg := seg
			if hasSaraAm {
				segRunes := make([]rune, len(seg))
				for k := range seg {
					segRunes[k] = seg[k].r
				}
				allowThai := func(r rune) bool {
					gid, ok := f.GlyphID(r)
					return ok && gid != 0
				}
				expRunes, origIdx := decomposeAndReorderThaiSaraAm(segRunes, allowThai)
				workSeg = make([]rawItem, len(expRunes))
				seenSeg := make([]bool, len(seg))
				for k, si := range origIdx {
					item := seg[si]
					if r := expRunes[k]; r != item.r {
						if gid, ok := f.GlyphID(r); ok && gid != 0 {
							item.r = r
							item.gid = gid
							item.isMark = f.IsMarkGlyph(gid) || isCombiningMarkRune(r)
						}
					}
					if seenSeg[si] {
						item.dupSource = true
					} else {
						seenSeg[si] = true
					}
					workSeg[k] = item
				}
			}
			feats := buildOpenTypeGSUBFeaturesWithLang("thai", ot, lang)
			if !f.HasActiveGSUBForLang("thai", lang, feats...) {
				for k := range workSeg {
					cl := ""
					if !workSeg[k].dupSource {
						cl = text[workSeg[k].byteStart:workSeg[k].byteEnd]
						if hasMirrored {
							cl = string(workSeg[k].r)
						}
					}
					if workSeg[k].zero {
						shaped = append(shaped, shapedItem{
							r:       workSeg[k].r,
							cluster: cl,
							zero:    true,
							compIdx: -1,
						})
						continue
					}
					shaped = append(shaped, shapedItem{
						r:       workSeg[k].r,
						cluster: cl,
						face:    f,
						gid:     workSeg[k].gid,
						script:  "thai",
						isMark:  workSeg[k].isMark,
						compIdx: -1,
					})
				}
			} else {
				items := make([]basefont.ShapedGlyph, len(workSeg))
				for k := range workSeg {
					items[k] = basefont.ShapedGlyph{
						GID:         workSeg[k].gid,
						SourceIndex: k,
						SourceEnd:   k + 1,
						CompIndex:   -1,
						Barrier:     1,
					}
				}
				specs := make([]basefont.MaskedFeatureSpec, len(feats))
				for i, ft := range feats {
					specs[i] = basefont.MaskedFeatureSpec{Tag: ft}
				}
				out := f.ApplyGSUBMaskedForLang("thai", lang, items, specs...)
				emitMapped(f, workSeg, "thai", out, func(idx int) (int, int) {
					return idx, idx + 1
				})
			}
		case segScript == "lao ":
			hasLaoAm := false
			for k := range seg {
				if seg[k].r == 0x0EB3 {
					hasLaoAm = true
					break
				}
			}
			workSeg := seg
			if hasLaoAm {
				segRunes := make([]rune, len(seg))
				for k := range seg {
					segRunes[k] = seg[k].r
				}
				allowLao := func(r rune) bool {
					gid, ok := f.GlyphID(r)
					return ok && gid != 0
				}
				expRunes, origIdx := decomposeAndReorderLaoAm(segRunes, allowLao)
				workSeg = make([]rawItem, len(expRunes))
				seenSeg := make([]bool, len(seg))
				for k, si := range origIdx {
					item := seg[si]
					if r := expRunes[k]; r != item.r {
						if gid, ok := f.GlyphID(r); ok && gid != 0 {
							item.r = r
							item.gid = gid
							item.isMark = f.IsMarkGlyph(gid) || isCombiningMarkRune(r)
						}
					}
					if seenSeg[si] {
						item.dupSource = true
					} else {
						seenSeg[si] = true
					}
					workSeg[k] = item
				}
			}
			feats := buildOpenTypeGSUBFeaturesWithLang("lao ", ot, lang)
			if !f.HasActiveGSUBForLang("lao ", lang, feats...) {
				for k := range workSeg {
					cl := ""
					if !workSeg[k].dupSource {
						cl = text[workSeg[k].byteStart:workSeg[k].byteEnd]
						if hasMirrored {
							cl = string(workSeg[k].r)
						}
					}
					if workSeg[k].zero {
						shaped = append(shaped, shapedItem{
							r:       workSeg[k].r,
							cluster: cl,
							zero:    true,
							compIdx: -1,
						})
						continue
					}
					shaped = append(shaped, shapedItem{
						r:       workSeg[k].r,
						cluster: cl,
						face:    f,
						gid:     workSeg[k].gid,
						script:  "lao ",
						isMark:  workSeg[k].isMark,
						compIdx: -1,
					})
				}
			} else {
				items := make([]basefont.ShapedGlyph, len(workSeg))
				for k := range workSeg {
					items[k] = basefont.ShapedGlyph{
						GID:         workSeg[k].gid,
						SourceIndex: k,
						SourceEnd:   k + 1,
						CompIndex:   -1,
						Barrier:     1,
					}
				}
				specs := make([]basefont.MaskedFeatureSpec, len(feats))
				for i, ft := range feats {
					specs[i] = basefont.MaskedFeatureSpec{Tag: ft}
				}
				out := f.ApplyGSUBMaskedForLang("lao ", lang, items, specs...)
				emitMapped(f, workSeg, "lao ", out, func(idx int) (int, int) {
					return idx, idx + 1
				})
			}
		case segScript == "dev2" || segScript == "bng2" || segScript == "gur2" || segScript == "gjr2" || segScript == "tml2" || segScript == "ory2" || segScript == "tel2" || segScript == "knd2" || segScript == "mlm2" || segScript == "sinh" || segScript == "mym2" || segScript == "khmr" || segScript == "tibt":
			allowSelfSplit := segScript != "khmr" || f.HasActiveGSUBForLang(segScript, lang, "abvs", "psts")
			canSplit := func(origR rune, parts []rune) bool {
				for _, pr := range parts {
					if pr == origR && !allowSelfSplit {
						return false
					}
					gid, ok := f.GlyphID(pr)
					if !ok || gid == 0 {
						return false
					}
				}
				return true
			}
			segRunes := make([]rune, len(seg))
			for k := range seg {
				segRunes[k] = seg[k].r
			}
			plan := planComplexSyllables(segScript, segRunes, canSplit)
			workSeg := make([]rawItem, len(plan))
			seenSeg := make([]bool, len(seg))
			for k := range plan {
				si := plan[k].origIdx
				item := seg[si]
				if plan[k].isJoinCtrl {
					item.zero = true
				} else if r := plan[k].r; r != item.r {
					if gid, ok := f.GlyphID(r); ok && gid != 0 {
						item.r = r
						item.gid = gid
						item.isMark = f.IsMarkGlyph(gid) || isCombiningMarkRune(r)
					}
				}
				if seenSeg[si] || plan[k].dupSource {
					item.dupSource = true
				} else {
					seenSeg[si] = true
				}
				plan[k].gid = item.gid
				workSeg[k] = item
			}
			out, sourceOrder := shapeComplexSyllablesMasked(f, segScript, lang, plan, ot)
			visualSeg := make([]rawItem, len(sourceOrder))
			usedPlan := make([]bool, len(workSeg))
			for k, pi := range sourceOrder {
				it := workSeg[pi]
				if usedPlan[pi] {
					it.dupSource = true
				} else {
					usedPlan[pi] = true
				}
				visualSeg[k] = it
			}
			emitMapped(f, visualSeg, segScript, out, func(idx int) (int, int) {
				return idx, idx + 1
			})
		default:
			feats := buildOpenTypeGSUBFeaturesWithLang(segScript, ot, lang)
			if segScript == "DFLT" && (ot == nil || strings.TrimSpace(ot.Ligatures) == "") {
				needEmojiLiga := f.HasColorTable()
				if !needEmojiLiga {
					for k := range seg {
						if seg[k].r == '\u200D' || isVariationSelectorRune(seg[k].r) || isEmojiRegionalIndicator(seg[k].r) || isEmojiRune(seg[k].r) {
							needEmojiLiga = true
							break
						}
					}
				}
				if needEmojiLiga {
					feats = append(feats, "liga")
				}
			}
			if !f.HasActiveGSUBForLang(segScript, lang, feats...) {
				for k := range seg {
					cl := text[seg[k].byteStart:seg[k].byteEnd]
					if hasMirrored {
						cl = string(seg[k].r) + seg[k].extraVS
					} else if seg[k].extraVS != "" {
						cl += seg[k].extraVS
					}
					if seg[k].zero {
						shaped = append(shaped, shapedItem{
							r:       seg[k].r,
							cluster: cl,
							zero:    true,
							compIdx: -1,
						})
						continue
					}
					if seg[k].isIgnorable {
						if isVariationSelectorRune(seg[k].r) && len(shaped) > 0 {
							shaped[len(shaped)-1].cluster += cl
						} else {
							shaped = append(shaped, shapedItem{
								r:       seg[k].r,
								cluster: cl,
								zero:    true,
								compIdx: -1,
							})
						}
						continue
					}
					shaped = append(shaped, shapedItem{
						r:       seg[k].r,
						cluster: cl,
						face:    f,
						gid:     seg[k].gid,
						script:  segScript,
						isMark:  seg[k].isMark,
						compIdx: -1,
					})
				}
			} else {
				hasSegZero := false
				for k := range seg {
					if seg[k].zero {
						hasSegZero = true
						break
					}
				}
				if !hasSegZero {
					var gidStack [128]uint16
					var gsubStack [128]basefont.ShapedGlyph
					var gids []uint16
					if len(seg) <= len(gidStack) {
						gids = gidStack[:len(seg)]
					} else {
						gids = make([]uint16, len(seg))
					}
					for k := range seg {
						gids[k] = seg[k].gid
					}
					out := f.ApplyGSUBFeaturesForLangInto(gsubStack[:0], segScript, lang, gids, feats...)
					emitMapped(f, seg, segScript, out, func(idx int) (int, int) {
						return idx, idx + 1
					})
				} else {
					for subS := 0; subS < len(seg); {
						if seg[subS].zero {
							cl := text[seg[subS].byteStart:seg[subS].byteEnd]
							if hasMirrored {
								cl = string(seg[subS].r)
							}
							shaped = append(shaped, shapedItem{
								r:       seg[subS].r,
								cluster: cl,
								zero:    true,
								compIdx: -1,
							})
							subS++
							continue
						}
						subE := subS + 1
						for subE < len(seg) && !seg[subE].zero {
							subE++
						}
						subSeg := seg[subS:subE]
						gids := make([]uint16, len(subSeg))
						for k := range subSeg {
							gids[k] = subSeg[k].gid
						}
						out := f.ApplyGSUBFeaturesForLangInto(nil, segScript, lang, gids, feats...)
						emitMapped(f, subSeg, segScript, out, func(idx int) (int, int) {
							return idx, idx + 1
						})
						subS = subE
					}
				}
			}
		}
		s = e
	}
	hasComplexMark := false
	hasAdjPunct := false
	prevPunct := uint8(0)
	for i := range shaped {
		if shaped[i].isMark && complexMarkVerticalDir(shaped[i].r) != 0 {
			hasComplexMark = true
		}
		pk := cjkPunctCompressionKind(shaped[i].r)
		if prevPunct != 0 && pk != 0 {
			hasAdjPunct = true
		}
		prevPunct = pk
	}
	var gposPositioned []bool
	if hasComplexMark || hasAdjPunct {
		gposPositioned = make([]bool, 0, len(shaped))
	}
	glyphs := make([]positionedGlyph, 0, len(shaped))
	x := 0.0
	isSym := isSymbolFontFamily(family)
	ppem := max(16, int(math.Round(sizePt*2.0)))
	for s := 0; s < len(shaped); {
		it := shaped[s]
		if it.zero {
			glyphs = append(glyphs, positionedGlyph{X: x, Rune: it.r, Cluster: it.cluster})
			if hasComplexMark || hasAdjPunct {
				gposPositioned = append(gposPositioned, false)
			}
			s++
			continue
		}
		if it.face == nil || (it.gid == 0 && it.r != ' ') {
			estR := it.r
			if isSym {
				estR = mapSymbolFontRune(family, it.r)
			}
			adv := estimateRuneAdvanceForFamily(family, estR, sizePt)
			if effBold && it.r != ' ' && it.r != '\t' && !it.isMark && adv > 0 {
				adv += sizePt * fontSyntheticBoldAdvanceRatio
			}
			glyphs = append(glyphs, positionedGlyph{
				Face:    it.face,
				GID:     it.gid,
				X:       x,
				Advance: adv,
				Rune:    it.r,
				Cluster: it.cluster,
			})
			if hasComplexMark || hasAdjPunct {
				gposPositioned = append(gposPositioned, false)
			}
			x += adv
			s++
			continue
		}
		f := it.face
		segScript := it.script
		e := s + 1
		for e < len(shaped) && !shaped[e].zero && shaped[e].face == f && shaped[e].script == segScript && (shaped[e].gid != 0 || shaped[e].r == ' ') {
			e++
		}
		seg := shaped[s:e]
		segLen := len(seg)
		needSynBoldFace := effBold && !f.Info.Bold && basefont.EffectiveWeight(f.Info.Weight, f.Info.Bold) < 600
		synBoldEM := fontSyntheticBoldAdvanceRatio * 1000.0
		hasColor := f.HasColorTable()
		segHasMark := false
		segHasPunct := false
		for _, si := range seg {
			if si.isMark {
				segHasMark = true
			}
			if !disablePunctCompress && !segHasPunct && cjkPunctCompressionKind(si.r) != 0 {
				segHasPunct = true
			}
		}
		needGPOS := f.HasActiveGPOSForPlainLang(segScript, lang, enableKern, segHasMark, segHasPunct)
		if needGPOS {
			gposHit := false
			for _, si := range seg {
				if f.IsGIDAffectedByGPOSForPlainLang(segScript, lang, si.gid, enableKern, segHasMark, segHasPunct) {
					gposHit = true
					break
				}
			}
			needGPOS = gposHit
		}
		if !needGPOS {
			for _, si := range seg {
				advEM := f.Advance(si.gid)
				if needSynBoldFace && si.r != ' ' && si.r != '\t' && !si.isMark && advEM > 0 {
					advEM += synBoldEM
				}
				adv := advEM * scale
				var colorInfo *positionedGlyphColor
				if hasColor && si.gid != 0 {
					if layers, ok := f.ColorGlyphWithPalette(si.gid, 0); ok && len(layers) > 0 {
						colorInfo = &positionedGlyphColor{ColorLayers: layers}
					} else if data, format, metrics, ok := f.ColorGlyphBitmapWithMetrics(si.gid, ppem); ok && len(data) > 0 {
						colorInfo = &positionedGlyphColor{
							BitmapData:    data,
							BitmapFormat:  format,
							BitmapMetrics: toSceneColorGlyphMetrics(metrics),
						}
					}
				}
				glyphs = append(glyphs, positionedGlyph{
					Face:    f,
					GID:     si.gid,
					X:       x,
					Advance: adv,
					Rune:    si.r,
					Cluster: si.cluster,
					Color:   colorInfo,
				})
				if hasComplexMark || hasAdjPunct {
					gposPositioned = append(gposPositioned, false)
				}
				x += adv
			}
			s = e
			continue
		}
		var gidStack [128]uint16
		var advStack [128]float64
		var compStack [128]int
		var posStack [128]basefont.GlyphPos
		var gids []uint16
		var origAdvs []float64
		var compIdxs []int
		if segLen <= len(gidStack) {
			gids = gidStack[:segLen]
			origAdvs = advStack[:segLen]
			compIdxs = compStack[:segLen]
		} else {
			gids = make([]uint16, segLen)
			origAdvs = make([]float64, segLen)
			compIdxs = make([]int, segLen)
		}
		for k, si := range seg {
			gids[k] = si.gid
			compIdxs[k] = si.compIdx
			advEM := f.Advance(si.gid)
			if needSynBoldFace && si.r != ' ' && si.r != '\t' && !si.isMark && advEM > 0 {
				advEM += synBoldEM
			}
			origAdvs[k] = advEM
		}
		var posList []basefont.GlyphPos
		if disablePunctCompress {
			posList = f.ApplyGPOSWithDirForLangInto(posStack[:0], segScript, lang, gids, origAdvs, compIdxs, enableKern, rtl)
		} else {
			posList = f.ApplyGPOSWithDirForLangInto(posStack[:0], segScript, lang, gids, origAdvs, compIdxs, enableKern, rtl, "chws")
		}
		for k, si := range seg {
			gp := posList[k]
			adv := (origAdvs[k] + gp.XAdvance) * scale
			if gp.Attached {
				adv = 0
			}
			var colorInfo *positionedGlyphColor
			if hasColor && si.gid != 0 {
				if layers, ok := f.ColorGlyphWithPalette(si.gid, 0); ok && len(layers) > 0 {
					colorInfo = &positionedGlyphColor{ColorLayers: layers}
				} else if data, format, metrics, ok := f.ColorGlyphBitmapWithMetrics(si.gid, ppem); ok && len(data) > 0 {
					colorInfo = &positionedGlyphColor{
						BitmapData:    data,
						BitmapFormat:  format,
						BitmapMetrics: toSceneColorGlyphMetrics(metrics),
					}
				}
			}
			glyphs = append(glyphs, positionedGlyph{
				Face:    f,
				GID:     si.gid,
				X:       x,
				XOffset: gp.XOffset * scale,
				YOffset: gp.YOffset * scale,
				Advance: adv,
				Rune:    si.r,
				Cluster: si.cluster,
				Color:   colorInfo,
			})
			if hasComplexMark || hasAdjPunct {
				gposPositioned = append(gposPositioned, gp.Attached || gp.XOffset != 0 || gp.YOffset != 0 || gp.XAdvance != 0)
			}
			x += adv
		}
		s = e
	}
	totalW := x
	if hasAdjPunct && !disablePunctCompress {
		totalW = applyCJKPunctCompression(glyphs, gposPositioned, sizePt, totalW)
	}
	if hasComplexMark {
		totalW = adjustUnattachedComplexMarks(glyphs, gposPositioned, sizePt, totalW)
	}
	if rtl {
		glyphs, totalW = reverseRTLGlyphClusters(glyphs)
	}
	if effItalic {
		overhang := sizePt * fontSyntheticItalicOverhangRatio
		for i := len(glyphs) - 1; i >= 0; i-- {
			g := glyphs[i]
			if g.Rune == 0 || g.Rune == ' ' || g.Rune == '\t' || g.Rune == '\r' || g.Rune == '\n' {
				continue
			}
			isMk := (g.Face != nil && g.GID != 0 && g.Face.IsMarkGlyph(g.GID)) || unicode.Is(unicode.Mn, g.Rune) || unicode.Is(unicode.Me, g.Rune)
			if isMk {
				continue
			}
			if g.Face == nil || !g.Face.Info.Italic {
				if rightEdge := g.X + g.XOffset + g.Advance + overhang; rightEdge > totalW {
					totalW = rightEdge
				}
			}
			break
		}
	}
	return glyphs, totalW
}

// shapeBiDiTextRuns 按UAX #9段落级双向算法分向后对每段执行统一OpenType GSUB/GPOS塑形，供DOCX/PPTX/XLSX直接复用
// 入参: family 字体族名, weight 显式100..900字重（0按bold与族名推断）, bold 是否粗体, italic 是否斜体, sizePt 字号pt, text 逻辑顺序混合文本, paraRTL 段落基础方向是否为RTL
// 返回: []bidiShapedRun 视觉从左到右排列的已塑形片段切片, float64 整段总排版宽度pt
func (c *fontCatalog) shapeBiDiTextRuns(family string, weight int, bold, italic bool, sizePt float64, text string, paraRTL bool) ([]bidiShapedRun, float64) {
	if text == "" || sizePt <= 0 {
		return nil, 0
	}
	spans := reorderBIDIRuns([]string{text}, []bool{paraRTL}, paraRTL)
	if len(spans) == 0 {
		return nil, 0
	}
	out := make([]bidiShapedRun, 0, len(spans))
	totalW := 0.0
	for _, sp := range spans {
		sub := text[sp.start:sp.end]
		if sub == "" {
			continue
		}
		gs, w := c.measureRunesWithWeight(family, weight, bold, italic, sizePt, sub, sp.rtl)
		out = append(out, bidiShapedRun{
			Text:   sub,
			RTL:    sp.rtl,
			Level:  int(sp.level),
			Glyphs: gs,
			Width:  w,
		})
		totalW += w
	}
	return out, totalW
}

// measureVerticalRune 计算单个字符在竖排模式下的字形替换与垂直步进度量，与渲染器完全同步
// 入参: family 字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体, sizePt 字号pt, r 目标码点, mode 竖排模式(eaVert或wordArtVert), lang OpenType语言系统或BCP47语言码
// 返回: verticalGlyphMetrics 单字符竖排度量
func (c *fontCatalog) measureVerticalRune(family string, weight int, bold, italic bool, sizePt float64, r rune, mode, lang string) verticalGlyphMetrics {
	if sizePt <= 0 {
		return verticalGlyphMetrics{}
	}
	st := c.resolveCachedStyle(family, weight, bold, italic)
	face, gid := c.resolveGlyphWithWeight(st.fam, st.effWeight, st.effBold, st.effItalic, r)
	var horzAdv float64
	if face != nil && (gid != 0 || r == ' ') {
		horzAdv = face.Advance(gid) * sizePt / 1000.0
	} else {
		horzAdv = estimateRuneAdvanceForFamily(family, r, sizePt)
	}
	return resolveVerticalGlyphMetrics(face, gid, r, sizePt, horzAdv, mode, lang)
}

// measureVerticalText 计算整段文本在竖排模式下的逐字形竖排度量与精确列总高度，接入GPOS vkrn/vpal/vchw与vhal竖排挤压调整
// 入参: family 字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体, sizePt 字号pt, charSpacing 字符间距pt, charScaleX 横向缩放系数, text 文本内容, mode 竖排模式(eaVert或wordArtVert), lang 语言码
// 返回: []verticalGlyphMetrics 逐字形竖排度量切片, float64 竖排整列精确总高度pt
func (c *fontCatalog) measureVerticalText(family string, weight int, bold, italic bool, sizePt, charSpacing, charScaleX float64, text, mode, lang string) ([]verticalGlyphMetrics, float64) {
	if text == "" || sizePt <= 0 {
		return nil, 0
	}
	if charScaleX <= 0 {
		charScaleX = 1.0
	}
	posGlyphs, _ := c.measureRunesWithOpenTypeOpts(family, weight, bold, italic, sizePt, text, false, nil, lang, true)
	n := len(posGlyphs)
	out := make([]verticalGlyphMetrics, n)
	isMark := make([]bool, n)
	vAdjusted := make([]bool, n)
	for i, pg := range posGlyphs {
		mk := (pg.Face != nil && pg.GID != 0 && pg.Face.IsMarkGlyph(pg.GID)) || unicode.Is(unicode.Mn, pg.Rune) || unicode.Is(unicode.Me, pg.Rune)
		vm := resolveVerticalGlyphMetrics(pg.Face, pg.GID, pg.Rune, sizePt, pg.Advance*charScaleX, mode, lang)
		if mk {
			vm.Step = 0
		}
		out[i] = vm
		isMark[i] = mk
	}
	scale := sizePt / 1000.0
	for s := 0; s < n; {
		if isMark[s] || out[s].RotateLatin || out[s].Face == nil || out[s].GID == 0 {
			s++
			continue
		}
		f := out[s].Face
		e := s + 1
		for e < n && !isMark[e] && !out[e].RotateLatin && out[e].Face == f && out[e].GID != 0 {
			e++
		}
		segScript := "hani"
		if !f.HasGPOSFeatureForLang(segScript, lang, "vkrn") && !f.HasGPOSFeatureForLang(segScript, lang, "vpal") && !f.HasGPOSFeatureForLang(segScript, lang, "vchw") {
			segScript = "DFLT"
		}
		if f.HasGPOSFeatureForLang(segScript, lang, "vkrn") || f.HasGPOSFeatureForLang(segScript, lang, "vpal") || f.HasGPOSFeatureForLang(segScript, lang, "vchw") {
			segLen := e - s
			vGIDs := make([]uint16, segLen)
			vAdvs := make([]float64, segLen)
			for k := 0; k < segLen; k++ {
				vGIDs[k] = out[s+k].GID
				vAdvs[k] = out[s+k].Step / scale
			}
			posList := f.ApplyGPOSWithFeaturesForLang(segScript, lang, vGIDs, vAdvs, nil, false, "vkrn", "vpal", "vchw")
			for k, gp := range posList {
				if gp.YOffset != 0 {
					out[s+k].YOffset += gp.YOffset * scale
				}
				if gp.YAdvance != 0 {
					if adj := out[s+k].Step + gp.YAdvance*scale; adj > 0 {
						out[s+k].Step = adj
					}
					vAdjusted[s+k] = true
				}
			}
		}
		s = e
	}
	for i := 0; i < n; i++ {
		if isMark[i] || out[i].Face == nil || out[i].GID == 0 {
			continue
		}
		nxt := -1
		for j := i + 1; j < n; j++ {
			if !isMark[j] {
				nxt = j
				break
			}
		}
		if nxt < 0 {
			break
		}
		k1 := cjkPunctCompressionKind(posGlyphs[i].Rune)
		k2 := cjkPunctCompressionKind(posGlyphs[nxt].Rune)
		if k1 == 2 && (k2 == 1 || k2 == 2) && !vAdjusted[i] {
			if yPlace, yAdv, ok := out[i].Face.HalfWidthAdjustment("hani", out[i].GID, true); ok && yAdv < 0 {
				if adj := out[i].Step + yAdv*scale; adj > 0 {
					out[i].Step = adj
					out[i].YOffset += yPlace * scale
					vAdjusted[i] = true
				}
			}
		} else if k1 == 1 && k2 == 1 && !vAdjusted[nxt] && out[nxt].Face != nil && out[nxt].GID != 0 {
			if yPlace, yAdv, ok := out[nxt].Face.HalfWidthAdjustment("hani", out[nxt].GID, true); ok && yAdv < 0 {
				if adj := out[nxt].Step + yAdv*scale; adj > 0 {
					out[nxt].Step = adj
					out[nxt].YOffset += yPlace * scale
					vAdjusted[nxt] = true
				}
			}
		}
	}
	totalH := 0.0
	seenBase := false
	for i := 0; i < n; i++ {
		if isMark[i] {
			continue
		}
		if seenBase {
			totalH += charSpacing
		}
		totalH += out[i].Step
		seenBase = true
	}
	return out, totalH
}

// measureTextWidthWithOpenType 计算文本总排版宽度（常规无复杂特性文本走零分配纯advance快路径免构造字形切片）
// 入参: family 字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体, sizePt 字号pt, text 待测量文本, ot Run级OpenType特性（可为nil）
// 返回: float64 文本总排版宽度pt
func (c *fontCatalog) measureTextWidthWithOpenType(family string, weight int, bold, italic bool, sizePt float64, text string, ot *OpenTypeFeatures) float64 {
	return c.measureTextWidthWithOpenTypeOpts(family, weight, bold, italic, sizePt, text, ot, "", false)
}

// measurePlainTextWidthFast 极小栈帧无锁纯宽度累加快路，命中预计算无GSUB/GPOS安全标记时零堆分配直算返回
// 入参: st 已解析样式与无锁快查桶, sizePt 字号pt, text 待测量文本
// 返回: float64 文本总排版宽度pt, bool 是否完全命中快路
func (c *fontCatalog) measurePlainTextWidthFast(st resolvedFontStyle, sizePt float64, text string) (float64, bool) {
	bkt := st.bucket
	if bkt == nil {
		return 0, false
	}
	slotsPtr := c.faceSlots.Load()
	if slotsPtr == nil {
		return 0, false
	}
	slots := *slotsPtr
	effBold := st.effBold
	effItalic := st.effItalic
	synBoldEM := fontSyntheticBoldAdvanceRatio * 1000.0
	var totalEM float64
	var lastNonSpaceEM float64
	var lastNonSpaceFaceIdx int
	hasNonSpace := false
	hasNeutral := false
	hasOtherScript := false
	for off := 0; off < len(text); {
		var r rune
		var packed uint64
		if b := text[off]; b < 0x80 {
			r = rune(b)
			off++
			packed = bkt.ascii[r].Load()
			if !((r >= 'a' && r <= 'z') || (r >= 'A' && r <= 'Z')) {
				hasNeutral = true
			}
		} else {
			var sz int
			r, sz = utf8.DecodeRuneInString(text[off:])
			off += sz
			if r > 0xFFFF {
				return 0, false
			}
			pg := bkt.bmpPages[r>>8].Load()
			if pg == nil {
				return 0, false
			}
			packed = pg.slots[r&0xFF].Load()
			if !((r >= 0x4E00 && r <= 0x9FFF) || (r >= 0x3400 && r <= 0x4DBF) || (r >= 0xF900 && r <= 0xFAFF)) {
				hasOtherScript = true
			}
		}
		if packed&packedGlyphPlainOTSafe == 0 {
			return 0, false
		}
		if hasNeutral && hasOtherScript {
			return 0, false
		}
		fidx := int((packed >> packedGlyphFaceShift) & packedGlyphFaceMask)
		if fidx == 0 || fidx > len(slots) {
			return 0, false
		}
		advEM := float64(math.Float32frombits(uint32(packed >> packedGlyphAdvShift)))
		if effBold && r != ' ' && r != '\t' && advEM > 0 && slots[fidx-1].flags&faceFlagBold == 0 {
			advEM += synBoldEM
		}
		totalEM += advEM
		if r != ' ' && r != '\t' {
			lastNonSpaceEM = totalEM
			lastNonSpaceFaceIdx = fidx
			hasNonSpace = true
		}
	}
	scale := sizePt / 1000.0
	totalW := totalEM * scale
	if effItalic && hasNonSpace && slots[lastNonSpaceFaceIdx-1].flags&faceFlagItalic == 0 {
		if rightEdge := lastNonSpaceEM*scale + sizePt*fontSyntheticItalicOverhangRatio; rightEdge > totalW {
			totalW = rightEdge
		}
	}
	return totalW, true
}

// measureTextWidthWithOpenTypeOpts 按语言系统locl与显式标点压缩开关计算文本总排版宽度（优先走极小栈帧无锁快路）
// 入参: family 字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体, sizePt 字号pt, text 待测量文本, ot Run级OpenType特性（可为nil）, lang BCP47或OpenType语言标签, disablePunctCompress 是否禁用CJK标点压缩
// 返回: float64 文本总排版宽度pt
func (c *fontCatalog) measureTextWidthWithOpenTypeOpts(family string, weight int, bold, italic bool, sizePt float64, text string, ot *OpenTypeFeatures, lang string, disablePunctCompress bool) float64 {
	if text == "" || sizePt <= 0 {
		return 0
	}
	if c != nil && !hasExtraOpenTypeGSUBFeatures(ot) {
		st := c.resolveCachedStyle(family, weight, bold, italic)
		if lang == "" && (ot == nil || (!(ot.KernThreshold > 0 && sizePt >= ot.KernThreshold) && (ot.ContextualAlts == nil || *ot.ContextualAlts))) {
			if w, ok := c.measurePlainTextWidthFast(st, sizePt, text); ok {
				return w
			}
		}
		if w, ok := c.measureTextWidthWithOpenTypeSlow(st, sizePt, text, ot, lang, disablePunctCompress); ok {
			return w
		}
	}
	_, totalW := c.measureRunesWithOpenTypeOpts(family, weight, bold, italic, sizePt, text, false, ot, lang, disablePunctCompress)
	return totalW
}

// measureTextWidthWithOpenTypeSlow 处理冷启动填桶、带语言/Kern/标点压缩与精确单GID GSUB/GPOS覆盖过滤的宽度计算路径
// 入参: st 已解析样式与无锁快查桶, sizePt 字号pt, text 待测量文本, ot Run级OpenType特性, lang 语言标签, disablePunctCompress 是否禁用CJK标点压缩
// 返回: float64 文本总排版宽度pt, bool 是否在纯宽度管线内完成
func (c *fontCatalog) measureTextWidthWithOpenTypeSlow(st resolvedFontStyle, sizePt float64, text string, ot *OpenTypeFeatures, lang string, disablePunctCompress bool) (float64, bool) {
	fam, norm, effWeight, effBold, effItalic, bkt := st.fam, st.norm, st.effWeight, st.effBold, st.effItalic, st.bucket
	noExt := c.hasNoExternalSource()
	slotsPtr := c.faceSlots.Load()
	type plainWidthItem struct {
		face    *basefont.Face
		r       rune
		gid     uint16
		adv1000 float64
		script  string
		punct   uint8
		cached  bool
		hasMeta bool
	}
	var itemStack [128]plainWidthItem
	var items []plainWidthItem
	if len(text) <= len(itemStack) {
		items = itemStack[:0]
	} else {
		items = make([]plainWidthItem, 0, utf8.RuneCountInString(text))
	}
	fastOK := true
	needRuneLock := false
	needSlow := false
	prevPunct := uint8(0)
	for off := 0; off < len(text); {
		var r rune
		var sz int
		if b := text[off]; b < 0x80 {
			r = rune(b)
			sz = 1
		} else {
			r, sz = utf8.DecodeRuneInString(text[off:])
		}
		off += sz
		if r < 0x80 {
			if r == '\r' || r == '\n' || r == 0 {
				fastOK = false
				break
			}
			prevPunct = 0
			it := plainWidthItem{r: r}
			if (r >= 'a' && r <= 'z') || (r >= 'A' && r <= 'Z') {
				it.script = "latn"
			}
			if bkt != nil {
				if packed := bkt.ascii[r].Load(); packed != 0 {
					if face, gid, ok := unpackFaceFromSlots(slotsPtr, packed); ok {
						if face == nil || gid == 0 || packed&(packedGlyphHasColor|packedGlyphIsMark) != 0 {
							fastOK = false
							break
						}
						it.face = face
						it.gid = gid
						it.adv1000 = float64(math.Float32frombits(uint32(packed >> packedGlyphAdvShift)))
						it.cached = true
						it.hasMeta = true
					} else {
						needSlow = true
					}
				} else {
					needSlow = true
				}
			} else {
				needRuneLock = true
			}
			items = append(items, it)
			continue
		}
		if r == '\u200B' || r == '\u200C' || r == '\u200D' || r == '\u200E' || r == '\u200F' || r == '\uFEFF' || isVariationSelectorRune(r) || isEmojiRegionalIndicator(r) || isEmojiRune(r) || (r >= 0x202A && r <= 0x202E) || (r >= 0x2066 && r <= 0x2069) || isCombiningMarkRune(r) {
			fastOK = false
			break
		}
		if r >= 0x0590 && classifyComplexOpenTypeScript(r) != "" {
			fastOK = false
			break
		}
		curPunct := cjkPunctCompressionKind(r)
		if !disablePunctCompress && prevPunct != 0 && curPunct != 0 {
			fastOK = false
			break
		}
		prevPunct = curPunct
		it := plainWidthItem{r: r, script: classifyBasicOpenTypeScript(r), punct: curPunct}
		if bkt != nil && r <= 0xFFFF {
			if packed := bkt.loadPacked(r); packed != 0 {
				if face, gid, ok := unpackFaceFromSlots(slotsPtr, packed); ok {
					if face == nil || gid == 0 || packed&(packedGlyphHasColor|packedGlyphIsMark) != 0 {
						fastOK = false
						break
					}
					it.face = face
					it.gid = gid
					it.adv1000 = float64(math.Float32frombits(uint32(packed >> packedGlyphAdvShift)))
					it.cached = true
					it.hasMeta = true
				} else {
					needRuneLock = true
				}
			} else {
				needRuneLock = true
			}
		} else {
			needRuneLock = true
		}
		items = append(items, it)
	}
	if !fastOK || len(items) == 0 {
		return 0, false
	}
	emptyEmbedded := false
	if needRuneLock || (noExt && needSlow) {
		baseKey := fontRuneKey{family: norm, weight: effWeight, italic: effItalic}
		c.mu.RLock()
		emptyEmbedded = noExt && len(c.embeddedList) == 0
		if !emptyEmbedded && needRuneLock {
			for i := range items {
				if items[i].cached {
					continue
				}
				baseKey.r = items[i].r
				if cached, ok := c.runeCache[baseKey]; ok {
					items[i].face = cached.face
					items[i].gid = cached.gid
					items[i].adv1000 = cached.adv1000
					items[i].cached = true
					items[i].hasMeta = true
					if cached.face == nil || cached.gid == 0 || cached.hasColor || cached.isMark {
						fastOK = false
						break
					}
				} else {
					needSlow = true
				}
			}
		}
		c.mu.RUnlock()
	}
	if emptyEmbedded || !fastOK {
		return 0, false
	}
	if needSlow {
		for i := range items {
			if items[i].cached {
				continue
			}
			items[i].face, items[i].gid = c.resolveGlyphNormalized(fam, norm, effWeight, effBold, effItalic, items[i].r)
		}
		for i := range items {
			if items[i].hasMeta {
				continue
			}
			f := items[i].face
			if f == nil || items[i].gid == 0 || f.HasColorTable() || f.IsMarkGlyph(items[i].gid) {
				return 0, false
			}
			items[i].adv1000 = f.Advance(items[i].gid)
			items[i].hasMeta = true
		}
	}
	scale := sizePt / 1000.0
	enableKern := ot != nil && ot.KernThreshold > 0 && sizePt >= ot.KernThreshold
	hasLang := strings.TrimSpace(lang) != ""
	caltAllowed := ot == nil || ot.ContextualAlts == nil || *ot.ContextualAlts
	synBoldEM := fontSyntheticBoldAdvanceRatio * 1000.0
	totalW := 0.0
	lastNonSpaceEnd := 0.0
	var lastNonSpaceFace *basefont.Face
	hasNonSpace := false
	var gidStack [128]uint16
	var gsubStack [128]basefont.ShapedGlyph
	var advStack [128]float64
	var compStack [128]int
	var posStack [128]basefont.GlyphPos
	for s := 0; s < len(items); {
		f := items[s].face
		firstBasic := items[s].script
		segHasPunct := !disablePunctCompress && items[s].punct != 0
		e := s + 1
		for e < len(items) && items[e].face == f {
			nb := items[e].script
			if firstBasic != "" && nb != "" && nb != firstBasic {
				break
			}
			if firstBasic == "" && nb != "" {
				firstBasic = nb
			}
			if !disablePunctCompress && !segHasPunct && items[e].punct != 0 {
				segHasPunct = true
			}
			e++
		}
		segScript := firstBasic
		if segScript == "" {
			segScript = "DFLT"
		}
		needSynBold := effBold && !f.Info.Bold && basefont.EffectiveWeight(f.Info.Weight, f.Info.Bold) < 600
		needGSUB := f.HasActiveGSUBForLang(segScript, lang, "ccmp", "rlig")
		if hasLang && !needGSUB {
			needGSUB = f.HasActiveGSUBForLang(segScript, lang, "locl")
		}
		enableCalt := caltAllowed && (segScript == "latn" || segScript == "cyrl" || segScript == "grek")
		if enableCalt && !needGSUB {
			needGSUB = f.HasActiveGSUBForLang(segScript, lang, "calt")
		}
		needGPOS := f.HasActiveGPOSForPlainLang(segScript, lang, enableKern, false, segHasPunct)
		if needGSUB {
			segLen := e - s
			var segGIDs []uint16
			if segLen <= len(gidStack) {
				segGIDs = gidStack[:segLen]
			} else {
				segGIDs = make([]uint16, segLen)
			}
			for k := 0; k < segLen; k++ {
				segGIDs[k] = items[s+k].gid
			}
			var featBuf [4]string
			feats := featBuf[:0]
			if hasLang {
				feats = append(feats, "locl")
			}
			feats = append(feats, "ccmp", "rlig")
			if enableCalt {
				feats = append(feats, "calt")
			}
			if !f.IsAnyGIDAffectedByGSUBForLang(segScript, lang, segGIDs, feats...) {
				needGSUB = false
			}
		}
		if !needGSUB && needGPOS {
			gposHit := false
			for k := s; k < e; k++ {
				if f.IsGIDAffectedByGPOSForPlainLang(segScript, lang, items[k].gid, enableKern, false, segHasPunct) {
					gposHit = true
					break
				}
			}
			needGPOS = gposHit
		}
		if !needGSUB && !needGPOS {
			for k := s; k < e; k++ {
				it := items[k]
				advEM := it.adv1000
				if needSynBold && it.r != ' ' && it.r != '\t' && advEM > 0 {
					advEM += synBoldEM
				}
				totalW += advEM * scale
				if it.r != ' ' && it.r != '\t' {
					lastNonSpaceEnd = totalW
					lastNonSpaceFace = f
					hasNonSpace = true
				}
			}
			s = e
			continue
		}
		segLen := e - s
		var segGIDs []uint16
		if segLen <= len(gidStack) {
			segGIDs = gidStack[:segLen]
		} else {
			segGIDs = make([]uint16, segLen)
		}
		for k := 0; k < segLen; k++ {
			segGIDs[k] = items[s+k].gid
		}
		var shapedOut []basefont.ShapedGlyph
		outLen := segLen
		if needGSUB {
			var featBuf [4]string
			feats := featBuf[:0]
			if hasLang {
				feats = append(feats, "locl")
			}
			feats = append(feats, "ccmp", "rlig")
			if enableCalt {
				feats = append(feats, "calt")
			}
			shapedOut = f.ApplyGSUBFeaturesForLangInto(gsubStack[:0], segScript, lang, segGIDs, feats...)
			outLen = len(shapedOut)
			segHasMark := false
			for _, sg := range shapedOut {
				if sg.GID != 0 && f.IsMarkGlyph(sg.GID) {
					segHasMark = true
					break
				}
			}
			if !needGPOS && segHasMark {
				needGPOS = f.HasActiveGPOSForPlainLang(segScript, lang, enableKern, true, segHasPunct)
			}
			if needGPOS {
				gposHit := false
				for _, sg := range shapedOut {
					if f.IsGIDAffectedByGPOSForPlainLang(segScript, lang, sg.GID, enableKern, segHasMark, segHasPunct) {
						gposHit = true
						break
					}
				}
				needGPOS = gposHit
			}
		}
		if !needGPOS {
			for _, sg := range shapedOut {
				srcIdx := sg.SourceIndex
				if srcIdx < 0 {
					srcIdx = 0
				} else if srcIdx >= segLen {
					srcIdx = segLen - 1
				}
				r := items[s+srcIdx].r
				isMk := sg.GID != 0 && f.IsMarkGlyph(sg.GID)
				advEM := f.Advance(sg.GID)
				if needSynBold && r != ' ' && r != '\t' && !isMk && advEM > 0 {
					advEM += synBoldEM
				}
				totalW += advEM * scale
				if !isMk && r != ' ' && r != '\t' {
					lastNonSpaceEnd = totalW
					lastNonSpaceFace = f
					hasNonSpace = true
				}
			}
			s = e
			continue
		}
		var gposGIDs []uint16
		var origAdvs []float64
		var compIdxs []int
		if outLen <= len(gidStack) {
			gposGIDs = gidStack[:outLen]
			origAdvs = advStack[:outLen]
			compIdxs = compStack[:outLen]
		} else {
			gposGIDs = make([]uint16, outLen)
			origAdvs = make([]float64, outLen)
			compIdxs = make([]int, outLen)
		}
		if needGSUB {
			for k, sg := range shapedOut {
				srcIdx := sg.SourceIndex
				if srcIdx < 0 {
					srcIdx = 0
				} else if srcIdx >= segLen {
					srcIdx = segLen - 1
				}
				r := items[s+srcIdx].r
				isMk := sg.GID != 0 && f.IsMarkGlyph(sg.GID)
				gposGIDs[k] = sg.GID
				compIdxs[k] = sg.CompIndex
				advEM := f.Advance(sg.GID)
				if needSynBold && r != ' ' && r != '\t' && !isMk && advEM > 0 {
					advEM += synBoldEM
				}
				origAdvs[k] = advEM
			}
		} else {
			for k := 0; k < segLen; k++ {
				it := items[s+k]
				gposGIDs[k] = it.gid
				compIdxs[k] = -1
				advEM := it.adv1000
				if needSynBold && it.r != ' ' && it.r != '\t' && advEM > 0 {
					advEM += synBoldEM
				}
				origAdvs[k] = advEM
			}
		}
		var posList []basefont.GlyphPos
		if disablePunctCompress {
			posList = f.ApplyGPOSWithDirForLangInto(posStack[:0], segScript, lang, gposGIDs, origAdvs, compIdxs, enableKern, false)
		} else {
			posList = f.ApplyGPOSWithDirForLangInto(posStack[:0], segScript, lang, gposGIDs, origAdvs, compIdxs, enableKern, false, "chws")
		}
		for k := 0; k < outLen; k++ {
			gp := posList[k]
			adv := (origAdvs[k] + gp.XAdvance) * scale
			if gp.Attached {
				adv = 0
			}
			var r rune
			var isMk bool
			if needGSUB {
				srcIdx := shapedOut[k].SourceIndex
				if srcIdx < 0 {
					srcIdx = 0
				} else if srcIdx >= segLen {
					srcIdx = segLen - 1
				}
				r = items[s+srcIdx].r
				isMk = shapedOut[k].GID != 0 && f.IsMarkGlyph(shapedOut[k].GID)
			} else {
				r = items[s+k].r
			}
			if !isMk && r != ' ' && r != '\t' {
				lastNonSpaceEnd = totalW + gp.XOffset*scale + adv
				lastNonSpaceFace = f
				hasNonSpace = true
			}
			totalW += adv
		}
		s = e
	}
	if effItalic && hasNonSpace && (lastNonSpaceFace == nil || !lastNonSpaceFace.Info.Italic) {
		if rightEdge := lastNonSpaceEnd + sizePt*fontSyntheticItalicOverhangRatio; rightEdge > totalW {
			totalW = rightEdge
		}
	}
	return totalW, true
}

// measureText 计算指定字族、样式与字号下文本字符串的总排版宽度（单位pt）
// 入参: family 字体族名, bold 是否粗体, italic 是否斜体, sizePt 字号pt, text 待测量文本
// 返回: float64 文本总排版宽度pt
func (c *fontCatalog) measureText(family string, bold, italic bool, sizePt float64, text string) float64 {
	return c.measureTextWidthWithOpenType(family, 0, bold, italic, sizePt, text, nil)
}

// measureTextWithWeight 计算指定字族、100..900字重、样式与字号下文本字符串的总排版宽度（单位pt）
// 入参: family 字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体, sizePt 字号pt, text 待测量文本
// 返回: float64 文本总排版宽度pt
func (c *fontCatalog) measureTextWithWeight(family string, weight int, bold, italic bool, sizePt float64, text string) float64 {
	return c.measureTextWidthWithOpenType(family, weight, bold, italic, sizePt, text, nil)
}

// lineMetrics 严格按OS/2 USE_TYPO_METRICS与Windows GDI外行距规则返回精确上升高度、下降深度与行间距（单位pt）
// 入参: family 字体族名, bold 是否粗体, italic 是否斜体, sizePt 字号pt
// 返回: float64 上升高度pt, float64 下降深度pt, float64 行间距pt
func (c *fontCatalog) lineMetrics(family string, bold, italic bool, sizePt float64) (ascent, descent, lineGap float64) {
	return c.lineMetricsWithWeight(family, 0, bold, italic, sizePt)
}

// lineMetricsWithWeight 按100..900字重与OS/2 USE_TYPO_METRICS/Windows GDI tmExternalLeading规则返回精确垂直行度量（单位pt）
// 入参: family 字体族名, weight 显式100..900字重, bold 是否粗体, italic 是否斜体, sizePt 字号pt
// 返回: float64 上升高度pt, float64 下降深度pt, float64 行间距pt
func (c *fontCatalog) lineMetricsWithWeight(family string, weight int, bold, italic bool, sizePt float64) (ascent, descent, lineGap float64) {
	if sizePt <= 0 || math.IsNaN(sizePt) || math.IsInf(sizePt, 0) {
		return 0, 0, 0
	}
	scale := sizePt / 1000.0
	var key fontLineMetricsKey
	var gen uint64
	if c != nil {
		key = fontLineMetricsKey{family: family, weight: weight, bold: bold, italic: italic}
		c.mu.RLock()
		gen = c.cacheGen
		if mv, ok := c.lineMetricsCache[key]; ok {
			c.mu.RUnlock()
			return mv.asc1000 * scale, mv.desc1000 * scale, mv.gap1000 * scale
		}
		c.mu.RUnlock()
	}
	face := c.resolveFaceWithWeight(family, weight, bold, italic)
	var asc, desc, gap float64
	if face == nil {
		asc, desc, gap = 850, 200, 150
	} else if face.UseTypoMetrics() {
		asc = face.TypoAscent()
		desc = -face.TypoDescent()
		gap = face.TypoLineGap()
		if asc <= 0 && desc <= 0 {
			asc = face.HheaAscent()
			desc = -face.HheaDescent()
			gap = face.HheaLineGap()
		}
		if asc <= 0 && desc <= 0 {
			asc = face.Ascent()
			desc = math.Abs(face.Descent())
		}
	} else {
		winAsc := face.WinAscent()
		winDesc := face.WinDescent()
		hheaAsc := face.HheaAscent()
		hheaDesc := face.HheaDescent()
		hheaGap := face.HheaLineGap()
		if winAsc > 0 || winDesc > 0 {
			asc = winAsc
			desc = winDesc
			if hheaAsc != 0 || hheaDesc != 0 || hheaGap != 0 {
				extLeading := (hheaAsc - hheaDesc + hheaGap) - (winAsc + winDesc)
				if extLeading > 0 {
					gap = extLeading
				}
			}
		} else {
			asc = hheaAsc
			desc = -hheaDesc
			gap = hheaGap
			if asc <= 0 && desc <= 0 {
				asc = face.Ascent()
				desc = math.Abs(face.Descent())
			}
		}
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
	if c != nil {
		c.mu.Lock()
		if c.cacheGen == gen {
			if c.lineMetricsCache == nil {
				c.lineMetricsCache = make(map[fontLineMetricsKey]fontLineMetricsVal, 16)
			}
			evictMapBatch(c.lineMetricsCache, fontCatalogMaxLineMetricsEntries)
			c.lineMetricsCache[key] = fontLineMetricsVal{asc1000: asc, desc1000: desc, gap1000: gap}
		}
		c.mu.Unlock()
	}
	return asc * scale, desc * scale, gap * scale
}

// glyphOutline 直接委托无锁分段缓存的Face.Outline查询单字形1-EM空间矢量轮廓路径
// 入参: face 目标字体面, gid 字形编号
// 返回: gfxgo.Path 1-EM矢量轮廓路径, bool 是否存在有效轮廓
func (c *fontCatalog) glyphOutline(face *basefont.Face, gid uint16) (gfxgo.Path, bool) {
	if face == nil {
		return gfxgo.Path{}, false
	}
	path, ok, err := face.Outline(gid)
	if err != nil {
		return gfxgo.Path{}, false
	}
	return path, ok
}
