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

package font

import (
	"cmp"
	"encoding/binary"
	"io"
	"io/fs"
	"math"
	"os"
	"path/filepath"
	"runtime"
	"slices"
	"strconv"
	"strings"
	"sync"
	"unicode"
	"unicode/utf8"
	"unsafe"
	"weak"
)

// 全局本地字体文件弱缓存单文件上限、本地文件常驻强引用缓存LRU上限、系统共享解析器强LRU驻留上限与负缓存容量上限常量
const (
	maxCachedFontFileBytes      = 64 << 20
	defaultLocalFontPinMaxBytes = 64 << 20
	defaultSystemPinMaxBytes    = 64 << 20
	maxBoundedNegQueryEntries   = 1024
	maxBoundedNegScriptEntries  = 256
	maxBoundedNegGlyphFBEntries = 2048
	maxResolverFaceEntries      = 256
	maxResolverQueryEntries     = 2048
	maxResolverScriptFBEntries  = 256
	maxResolverGlyphFBEntries   = 4096
)

// indexedPathCache 缓存已按需解析的单个本地字体文件元数据，避免重复打开文件
var indexedPathCache sync.Map

// fileCmapCache 仅用于缓存系统字体路径的轻量cmap子表列表以加速全量缺字回退扫描
var fileCmapCache sync.Map

// localFontFileCache 按路径弱引用缓存本地只读字体字节，消除TTC多面与并发加载重复读盘且不阻挡GC回收
var localFontFileCache sync.Map

// localFontPinMu 保护本地字体文件有界常驻强引用缓存，与弱缓存协同防止GC后反复重读常用大字体
var (
	localFontPinMu       sync.Mutex
	localFontPinNodes    []localFontPinNode
	localFontPinBytes    int64
	localFontPinMaxBytes int64 = defaultLocalFontPinMaxBytes
)

// defaultSystemResolverMu 保护进程级共享系统字体解析器的惰性构造与缓存重置
var (
	defaultSystemResolverMu   sync.Mutex
	defaultSystemResolverInst *Resolver
	systemEntriesMu           sync.RWMutex
	systemEntriesLoaded       bool
	systemEntriesCache        []candidateEntry
)

// styleSuffixList 保存按从长到短排列的字体样式与字重后缀列表
var styleSuffixList = []string{
	"semibolditalic", "demibolditalic", "extrabolditalic", "ultrabolditalic",
	"semilightitalic", "extralightitalic", "ultralightitalic",
	"boldoblique", "bolditalic", "mediumitalic", "lightitalic", "blackitalic", "heavyitalic", "thinitalic",
	"semibold", "demibold", "extrabold", "ultrabold", "semilight", "demilight", "extralight", "ultralight",
	"regular", "normal", "roman", "medium", "book", "light", "heavy", "black", "ultra", "thin", "hairline",
	"bold", "demi", "italic", "oblique", "slanted",
	"psmt", "mt", "std", "pro", "lt",
}

// builtinRules 保存常见西文、Office与中文公文字体跨平台规范化映射规则
var builtinRules = []matchRule{
	{
		keys:  []string{"helvetica", "arial", "arialmt", "helveticaneue"},
		names: []string{"helvetica", "arial", "liberationsans", "nimbussans", "dejavusans", "notosans"},
		files: []string{"arial.ttf", "arialbd.ttf", "ariali.ttf", "arialbi.ttf", "liberationsans*", "nimbussans*", "dejavusans*"},
	},
	{
		keys:  []string{"times", "timesroman", "timesnewroman", "timesnewromanps", "timesnewromanpsmt"},
		names: []string{"timesnewroman", "times", "liberationserif", "nimbusroman", "dejavuserif", "notoserif"},
		files: []string{"times.ttf", "timesbd.ttf", "timesi.ttf", "timesbi.ttf", "liberationserif*", "nimbusroman*", "dejavuserif*"},
	},
	{
		keys:  []string{"courier", "couriernew", "couriernewps", "aptosmono"},
		names: []string{"couriernew", "courier", "consolas", "aptosmono", "liberationmono", "nimbusmonops", "dejavusansmono"},
		files: []string{"cour.ttf", "courbd.ttf", "couri.ttf", "courbi.ttf", "consola*", "liberationmono*", "dejavusansmono*"},
	},
	{
		keys:  []string{"symbol"},
		names: []string{"symbol", "segoeuisymbol", "applesymbols", "standardsymbolsps", "dejavusans"},
		files: []string{"symbol.ttf", "seguisym.ttf", "standardsymbolsps*"},
	},
	{
		keys:  []string{"zapfdingbats", "dingbats"},
		names: []string{"zapfdingbats", "segoeuisymbol", "wingdings", "d050000l", "dejavusans"},
		files: []string{"seguisym.ttf", "wingding.ttf", "d050000l*"},
	},
	{
		keys:  []string{"simsun", "nsimsun", "宋体", "新宋体", "stsong", "华文宋体", "stsonglight", "stzhongsong", "华文中宋", "adobesongstd", "songti", "fzss", "方正书宋", "书宋", "song", "arplumingcn", "fandolsong"},
		names: []string{"simsun", "nsimsun", "宋体", "新宋体", "stsong", "华文宋体", "stzhongsong", "华文中宋", "songtisc", "notoserifcjksc", "sourcehanserifsc", "arplumingcn", "fandolsong"},
		files: []string{"simsun.ttc", "simsun.ttf", "stsong.ttf", "stzongs.ttf", "notoserifcjk*", "uming*", "fandolsong*"},
	},
	{
		keys:  []string{"simhei", "黑体", "stheiti", "华文黑体", "heiti", "adobeheitistd", "fzht", "方正黑体", "wenquanyizenhei", "wenquanyimicrohei", "fandolhei"},
		names: []string{"simhei", "黑体", "stheiti", "华文黑体", "heitisc", "microsoftyahei", "pingfangsc", "notosanscjksc", "wenquanyimicrohei", "wenquanyizenhei", "fandolhei"},
		files: []string{"simhei.ttf", "stxihei.ttf", "msyh.ttc", "notosanscjk*", "wqy-*", "fandolhei*"},
	},
	{
		keys:  []string{"kaiti", "simkai", "楷体", "楷体gb2312", "kaitigb2312", "stkaiti", "华文楷体", "adobekaitistd", "fzkt", "方正楷体", "arplukaicn", "fandolkai"},
		names: []string{"kaiti", "simkai", "楷体", "楷体gb2312", "kaitigb2312", "stkaiti", "华文楷体", "kaitisc", "arplukaicn", "fandolkai"},
		files: []string{"simkai.ttf", "kaiti.ttf", "stkaiti.ttf", "ukai*", "fandolkai*"},
	},
	{
		keys:  []string{"fangsong", "simfang", "仿宋", "仿宋gb2312", "fangsonggb2312", "stfangsong", "华文仿宋", "adobefangsongstd", "fzfs", "方正仿宋", "fandolfang"},
		names: []string{"fangsong", "simfang", "仿宋", "仿宋gb2312", "fangsonggb2312", "stfangsong", "华文仿宋", "fandolfang", "arplumingcn"},
		files: []string{"simfang.ttf", "fangsong.ttf", "stfangso.ttf", "fandolfang*"},
	},
	{
		keys:  []string{"microsoftyahei", "microsoftyaheiui", "微软雅黑", "yahei", "msyh"},
		names: []string{"microsoftyahei", "microsoftyaheiui", "微软雅黑", "pingfangsc", "notosanscjksc", "wenquanyimicrohei", "wenquanyizenhei", "simhei"},
		files: []string{"msyh.ttc", "msyhbd.ttc", "msyhl.ttc", "msyh.ttf", "wqy-*"},
	},
	{
		keys:  []string{"思源黑体", "sourcehansanssc", "sourcehansanscn", "notosanscjksc"},
		names: []string{"思源黑体", "sourcehansanssc", "sourcehansanscn", "notosanscjksc", "microsoftyahei", "微软雅黑", "simhei"},
		files: []string{"sourcehansans*", "notosanscjk*", "msyh.ttc", "simhei.ttf"},
	},
	{
		keys:  []string{"思源宋体", "sourcehanserifsc", "sourcehanserifcn", "notoserifcjksc"},
		names: []string{"思源宋体", "sourcehanserifsc", "sourcehanserifcn", "notoserifcjksc", "simsun", "宋体", "stsong"},
		files: []string{"sourcehanserif*", "notoserifcjk*", "simsun.ttc", "stsong.ttf"},
	},
	{
		keys:  []string{"小标宋", "方正小标宋", "方正小标宋简体", "方正小标宋gbk", "xiaobiaosong", "fzxiaobiaosong", "fzxiaobiaosongb05s", "fzxbs"},
		names: []string{"fzxiaobiaosongb05s", "fzxiaobiaosongb05", "方正小标宋简体", "小标宋体", "simsun", "stsong"},
		files: []string{"fzxbsjw.ttf", "fzxbs*", "simsun.ttc"},
	},
	{
		keys:  []string{"隶书", "lisu", "华文隶书", "stliti"},
		names: []string{"lisu", "隶书", "stliti", "华文隶书", "simkai", "simsun"},
		files: []string{"simli.ttf", "stliti.ttf", "simkai.ttf"},
	},
	{
		keys:  []string{"幼圆", "youyuan", "styuanti"},
		names: []string{"youyuan", "幼圆", "styuanti", "microsoftyahei", "simhei"},
		files: []string{"simyou.ttf", "msyh.ttc", "simhei.ttf"},
	},
	{
		keys:  []string{"微軟正黑體", "微软正黑体", "microsoftjhenghei", "microsoftjhengheiui"},
		names: []string{"microsoftjhenghei", "microsoftjhengheiui", "微軟正黑體", "pingfangtc", "notosanscjktc", "microsoftyahei"},
		files: []string{"msjh.ttc", "msjhbd.ttc", "msjhl.ttc", "msyh.ttc"},
	},
	{
		keys:  []string{"msung", "msunglight", "mingliu", "pmingliu", "细明体", "新细明体", "細明體", "新細明體"},
		names: []string{"pmingliu", "mingliu", "新細明體", "細明體", "simsun", "notoserifcjktc"},
		files: []string{"mingliu.ttc", "simsun.ttc"},
	},
	{
		keys:  []string{"dengxian", "等线"},
		names: []string{"dengxian", "等线", "microsoftyahei", "simhei"},
		files: []string{"deng.ttf", "dengb.ttf", "dengl.ttf"},
	},
	{
		keys:  []string{"calibri", "aptos", "aptosdisplay", "aptosnarrow"},
		names: []string{"aptos", "aptosdisplay", "aptosnarrow", "calibri", "carlito", "arial", "liberationsans"},
		files: []string{"calibri.ttf", "calibrib.ttf", "calibril.ttf", "calibrii.ttf", "calibriz.ttf", "carlito*"},
	},
	{
		keys:  []string{"cambria", "aptosserif"},
		names: []string{"cambria", "aptosserif", "caladea", "timesnewroman", "liberationserif"},
		files: []string{"cambria.ttc", "cambriab.ttf", "cambriai.ttf", "cambriaz.ttf", "caladea*"},
	},
	{
		keys:  []string{"segoeui", "roboto", "opensans", "lato", "inter", "notosans", "tahoma", "verdana", "trebuchetms"},
		names: []string{"segoeui", "calibri", "arial", "liberationsans", "dejavusans", "notosans"},
		files: []string{"segoeui.ttf", "segoeuib.ttf", "segoeuil.ttf", "segoeuisl.ttf", "seguisb.ttf", "seguibl.ttf", "segoeuii.ttf", "calibri.ttf", "arial.ttf", "liberationsans*", "dejavusans*"},
	},
	{
		keys:  []string{"georgia", "garamond", "palatino", "bookantiqua", "notoserif"},
		names: []string{"georgia", "cambria", "timesnewroman", "liberationserif", "dejavuserif", "notoserif"},
		files: []string{"georgia.ttf", "cambria.ttc", "times.ttf", "liberationserif*", "dejavuserif*"},
	},
	{
		keys:  []string{"segoeuiemoji", "notocoloremoji", "applecoloremoji", "twemoji", "emojione"},
		names: []string{"segoeuiemoji", "notocoloremoji", "applecoloremoji", "segoeuisymbol"},
		files: []string{"seguiemj.ttf", "notocoloremoji*", "applecoloremoji*"},
	},
	{
		keys:  []string{"traditionalarabic", "simplifiedarabic", "andalus", "arabic", "notonaskharabic", "notosansarabic"},
		names: []string{"traditionalarabic", "simplifiedarabic", "segoeui", "tahoma", "arial", "notonaskharabic", "notosansarabic", "dejavusans"},
		files: []string{"trado.ttf", "simpo.ttf", "tahoma.ttf", "segoeui.ttf", "arial.ttf", "notonaskharabic*", "notosansarabic*"},
	},
	{
		keys:  []string{"david", "miriam", "frankruehl", "gisha", "hebrew", "notosanshebrew"},
		names: []string{"david", "miriam", "segoeui", "arial", "tahoma", "notosanshebrew", "dejavusans"},
		files: []string{"david.ttf", "miri.ttf", "segoeui.ttf", "arial.ttf", "notosanshebrew*"},
	},
	{
		keys:  []string{"leelawadee", "leelawadeeui", "cordianew", "angsananew", "browallianew", "thai", "notosansthai"},
		names: []string{"leelawadeeui", "leelawadee", "tahoma", "cordianew", "angsananew", "notosansthai", "thonburi"},
		files: []string{"leelawui.ttf", "leelawad.ttf", "tahoma.ttf", "cordia.ttf", "angsana.ttf", "notosansthai*"},
	},
	{
		keys:  []string{"dokchampa", "laoui", "phetsarathot", "saysetthaot", "lao", "notosanslao", "notoseriflao"},
		names: []string{"leelawadeeui", "dokchampa", "laoui", "notosanslao", "notoseriflao", "laomn", "phetsarathot", "saysetthaot"},
		files: []string{"leelawui.ttf", "dokchamp.ttf", "laoui.ttf", "notosanslao*", "phetsarath*"},
	},
	{
		keys:  []string{"nirmalaui", "mangal", "kokila", "aparajita", "devanagari", "notosansdevanagari"},
		names: []string{"nirmalaui", "mangal", "kokila", "notosansdevanagari", "kohinoordevanagari", "dejavusans"},
		files: []string{"nirmala.ttf", "mangal.ttf", "kokila.ttf", "notosansdevanagari*"},
	},
}

// 按脚本与字形风格划分的系统字体回退池及大覆盖系统回退表
var (
	sansLatinFallbackPool  = []string{"Calibri", "Arial", "Segoe UI", "Helvetica", "Liberation Sans", "DejaVu Sans", "Noto Sans"}
	serifLatinFallbackPool = []string{"Times New Roman", "Cambria", "Georgia", "Liberation Serif", "DejaVu Serif", "Noto Serif"}
	monoLatinFallbackPool  = []string{"Consolas", "Courier New", "Liberation Mono", "DejaVu Sans Mono", "Menlo"}
	cjkFallbackPool        = []string{"Microsoft YaHei", "DengXian", "SimSun", "PingFang SC", "Noto Sans CJK SC", "Noto Serif CJK SC", "WenQuanYi Micro Hei", "WenQuanYi Zen Hei", "AR PL UMing CN", "AR PL UKai CN", "FandolSong", "FandolHei", "SimHei"}
	emojiFallbackPool      = []string{"Segoe UI Emoji", "Noto Color Emoji", "Apple Color Emoji", "Segoe UI Symbol"}
	arabicFallbackPool     = []string{"Segoe UI", "Tahoma", "Arial", "Traditional Arabic", "Simplified Arabic", "Noto Naskh Arabic", "Noto Sans Arabic", "DejaVu Sans"}
	hebrewFallbackPool     = []string{"Segoe UI", "Arial", "David", "Tahoma", "Times New Roman", "Noto Sans Hebrew", "DejaVu Sans"}
	thaiFallbackPool       = []string{"Leelawadee UI", "Tahoma", "Cordia New", "Angsana New", "Noto Sans Thai", "Thonburi", "DejaVu Sans"}
	laoFallbackPool        = []string{"Leelawadee UI", "DokChampa", "Lao UI", "Noto Sans Lao", "Noto Serif Lao", "Lao MN", "Phetsarath OT", "DejaVu Sans"}
	devanagariFallbackPool = []string{"Nirmala UI", "Mangal", "Kokila", "Noto Sans Devanagari", "Kohinoor Devanagari", "DejaVu Sans"}
	broadCoveragePool      = []string{
		"Segoe UI Symbol", "Cambria Math", "Arial Unicode MS", "Segoe UI", "Microsoft YaHei",
		"SimSun", "SimSun-ExtB", "Nirmala UI", "Leelawadee UI", "Malgun Gothic", "Yu Gothic",
		"DejaVu Sans", "Noto Sans", "Noto Sans Symbols", "Segoe UI Emoji",
	}
)

// systemFontRef 保存由系统注册表构建的轻量字体路径索引，不提前打开字体文件
type systemFontRef struct {
	path      string
	baseLower string
	normNames []string
	baseNames []string
}

// Query 描述字体查找条件，Weight为0时按Bold推断(700/400)
type Query struct {
	Name   string
	Weight int
	Bold   bool
	Italic bool
}

// LookupFunc 允许调用方按查询条件返回外部字体字节及TTC集合索引
type LookupFunc func(Query) (data []byte, faceIndex int, err error)

// Options 配置三级外部与系统字体查找策略
type Options struct {
	Dirs          []string
	FS            []fs.FS
	Lookup        LookupFunc
	DisableSystem bool
	MaxCacheBytes int64
}

// candidateEntry 保存单个可寻址字体面的元数据、规范化名称及物理来源
type candidateEntry struct {
	path      string
	fsys      fs.FS
	fsIndex   int
	faceIndex int
	info      FaceInfo
	baseLower string
	normNames []string
	baseNames []string
}

// matchRule 描述字体族名称与多平台文件别名映射
type matchRule struct {
	keys  []string
	names []string
	files []string
}

// matchSpec 缓存单次字体查询的规范化名称与别名展开结果
type matchSpec struct {
	q          Query
	norm       string
	baseNorm   string
	aliases    map[string]bool
	aliasFiles []string
}

// entryCmap 保存单个字体面的轻量cmap子表以便零解析快速探测码点覆盖
type entryCmap struct {
	faceIndex int
	cmap      []byte
	symbolic  bool
}

// glyphFallbackKey 标识已索引字形覆盖扫描的缓存键
type glyphFallbackKey struct {
	r      rune
	weight int
	italic bool
}

// glyphFallbackResult 保存已索引字形覆盖扫描的命中结果（支持负缓存）
type glyphFallbackResult struct {
	face *Face
	gid  uint16
}

// cachedFontFile 保存已读取本地字体文件的元信息快照与只读字节切片
type cachedFontFile struct {
	size    int64
	modTime int64
	data    []byte
}

// localFontPinNode 保存本地字体文件有界常驻强引用缓存LRU链表中的单个文件条目
type localFontPinNode struct {
	path  string
	entry *cachedFontFile
}

// weakFaceEntry 保存弱引用字体缓存命中状态，区分负缓存与GC回收失效
type weakFaceEntry struct {
	wp    weak.Pointer[Face]
	isNil bool
}

// weakGlyphFBEntry 保存弱引用缺字回退扫描命中状态
type weakGlyphFBEntry struct {
	wp    weak.Pointer[Face]
	gid   uint16
	isNil bool
}

// localFontFileCleanupArg 携带本地字体文件弱缓存GC回收后的自清理参数
type localFontFileCleanupArg struct {
	path string
	wp   weak.Pointer[cachedFontFile]
}

// weakFaceCacheCleanupArg 携带字体面弱引用缓存GC回收后的自清理参数
type weakFaceCacheCleanupArg struct {
	r   weak.Pointer[Resolver]
	key string
	wp  weak.Pointer[Face]
}

// weakQueryCleanupArg 携带查询弱引用缓存GC回收后的自清理参数
type weakQueryCleanupArg struct {
	r   weak.Pointer[Resolver]
	key Query
	wp  weak.Pointer[Face]
}

// weakScriptFBCleanupArg 携带脚本回退弱引用缓存GC回收后的自清理参数
type weakScriptFBCleanupArg struct {
	r   weak.Pointer[Resolver]
	key string
	wp  weak.Pointer[Face]
}

// weakGlyphFBCleanupArg 携带缺字回退弱引用缓存GC回收后的自清理参数
type weakGlyphFBCleanupArg struct {
	r   weak.Pointer[Resolver]
	key glyphFallbackKey
	wp  weak.Pointer[Face]
}

// pinnedFaceNode 保存系统共享解析器有界强LRU链表中的活跃字体面节点
type pinnedFaceNode struct {
	face    *Face
	dataPtr uintptr
	bytes   int64
}

// loadedFaceEntry 保存已加载字体缓存键与对应字体面指针以供确定性排序扫描
type loadedFaceEntry struct {
	key  string
	face *Face
}

// Resolver 提供并发安全的外部目录、fs.FS、回调与系统字体三级查找及缓存
type Resolver struct {
	opts           Options
	bounded        bool
	pinMaxBytes    int64
	extOnce        sync.Once
	extEntries     []candidateEntry
	mu             sync.RWMutex
	cacheGen       uint64
	faceCache      map[string]*Face
	faceWeak       map[string]weak.Pointer[Face]
	pinNodes       []pinnedFaceNode
	pinBytes       int64
	queryCache     map[Query]*Face
	queryWeak      map[Query]weakFaceEntry
	negQueryKeys   []Query
	scriptFB       map[string]*Face
	scriptFBWeak   map[string]weakFaceEntry
	negScriptKeys  []string
	glyphFBCache   map[glyphFallbackKey]glyphFallbackResult
	glyphFBWeak    map[glyphFallbackKey]weakGlyphFBEntry
	negGlyphFBKeys []glyphFallbackKey
	fallback       *Face
	fallbackWeak   weakFaceEntry
	fbChecked      bool
}

// DefaultSystemResolver 返回进程级共享的只读系统字体解析器
// 返回: *Resolver 全局只读系统字体解析器实例
func DefaultSystemResolver() *Resolver {
	defaultSystemResolverMu.Lock()
	defer defaultSystemResolverMu.Unlock()
	if defaultSystemResolverInst == nil {
		r := NewResolver(Options{DisableSystem: false})
		r.bounded = true
		r.pinMaxBytes = defaultSystemPinMaxBytes
		r.faceWeak = make(map[string]weak.Pointer[Face])
		r.queryWeak = make(map[Query]weakFaceEntry)
		r.scriptFBWeak = make(map[string]weakFaceEntry)
		r.glyphFBWeak = make(map[glyphFallbackKey]weakGlyphFBEntry)
		defaultSystemResolverInst = r
	}
	return defaultSystemResolverInst
}

// ReleaseLocalFontFilePins 释放本地字体文件有界常驻强引用缓存持有的强引用，使未被引用的弱缓存可被GC回收
func ReleaseLocalFontFilePins() {
	localFontPinMu.Lock()
	clear(localFontPinNodes)
	localFontPinNodes = nil
	localFontPinBytes = 0
	localFontPinMu.Unlock()
}

// pinLocalFontFile 将本地字体文件条目纳入有界常驻强引用缓存并在超限时按LRU顺序淘汰旧条目
// 入参: path 本地字体文件路径, entry 已读取的只读字体文件缓存条目
func pinLocalFontFile(path string, entry *cachedFontFile) {
	if entry == nil || entry.size <= 0 {
		return
	}
	localFontPinMu.Lock()
	maxBytes := localFontPinMaxBytes
	if maxBytes <= 0 || entry.size > maxBytes {
		localFontPinMu.Unlock()
		return
	}
	n := len(localFontPinNodes)
	for i := n - 1; i >= 0; i-- {
		if localFontPinNodes[i].path == path {
			if localFontPinNodes[i].entry == entry {
				if i != n-1 {
					node := localFontPinNodes[i]
					copy(localFontPinNodes[i:], localFontPinNodes[i+1:])
					localFontPinNodes[n-1] = node
				}
				localFontPinMu.Unlock()
				return
			}
			localFontPinBytes -= localFontPinNodes[i].entry.size
			copy(localFontPinNodes[i:], localFontPinNodes[i+1:])
			localFontPinNodes[n-1] = localFontPinNode{}
			localFontPinNodes = localFontPinNodes[:n-1]
			break
		}
	}
	for len(localFontPinNodes) > 0 && localFontPinBytes+entry.size > maxBytes {
		ev := localFontPinNodes[0]
		copy(localFontPinNodes, localFontPinNodes[1:])
		localFontPinNodes[len(localFontPinNodes)-1] = localFontPinNode{}
		localFontPinNodes = localFontPinNodes[:len(localFontPinNodes)-1]
		localFontPinBytes -= ev.entry.size
	}
	localFontPinNodes = append(localFontPinNodes, localFontPinNode{path: path, entry: entry})
	localFontPinBytes += entry.size
	localFontPinMu.Unlock()
}

// ResetSystemFontCache 清空全局系统字体目录索引、路径元数据缓存、cmap索引缓存、平台注册表索引及默认系统解析器缓存
func ResetSystemFontCache() {
	resetSystemFontRefs()
	ReleaseLocalFontFilePins()
	systemEntriesMu.Lock()
	systemEntriesCache = nil
	systemEntriesLoaded = false
	systemEntriesMu.Unlock()
	indexedPathCache.Range(func(k, _ any) bool {
		indexedPathCache.Delete(k)
		return true
	})
	fileCmapCache.Range(func(k, _ any) bool {
		fileCmapCache.Delete(k)
		return true
	})
	localFontFileCache.Range(func(k, _ any) bool {
		localFontFileCache.Delete(k)
		return true
	})
	defaultSystemResolverMu.Lock()
	inst := defaultSystemResolverInst
	defaultSystemResolverMu.Unlock()
	if inst != nil {
		inst.ClearCache()
	}
}

// getSystemEntries 按需惰性构建全局只读系统字体元数据索引并支持跟随软链接且防环路
// 返回: []candidateEntry 系统字体候选条目只读切片
func getSystemEntries() []candidateEntry {
	if !CanLoadSystemFonts() {
		return nil
	}
	systemEntriesMu.RLock()
	if systemEntriesLoaded {
		entries := systemEntriesCache
		systemEntriesMu.RUnlock()
		return entries
	}
	systemEntriesMu.RUnlock()
	systemEntriesMu.Lock()
	defer systemEntriesMu.Unlock()
	if systemEntriesLoaded {
		return systemEntriesCache
	}
	var entries []candidateEntry
	visitedDirs := make(map[string]bool)
	seenFiles := make(map[string]bool)
	for _, dir := range systemFontDirs() {
		walkFontDir(dir, visitedDirs, seenFiles, func(p string) {
			entries = append(entries, indexFilePathCached(p)...)
		})
	}
	systemEntriesCache = entries
	systemEntriesLoaded = true
	return entries
}

// walkFontDir 遍历本地字体目录树并跟随软链接目录与文件，同时通过EvalSymlinks记录真实目录防环路死循环
// 入参: root 起始目录路径, visitedDirs 已访问真实目录集合, seenFiles 已索引真实文件集合, onFile 命中字体文件的处理回调
func walkFontDir(root string, visitedDirs, seenFiles map[string]bool, onFile func(string)) {
	if root == "" {
		return
	}
	queue := []string{root}
	for len(queue) > 0 {
		curDir := queue[0]
		queue = queue[1:]
		realDir, err := filepath.EvalSymlinks(curDir)
		if err != nil {
			continue
		}
		if absDir, aerr := filepath.Abs(realDir); aerr == nil {
			realDir = absDir
		}
		st, err := os.Stat(realDir)
		if err != nil || !st.IsDir() || visitedDirs[realDir] {
			continue
		}
		visitedDirs[realDir] = true
		items, err := os.ReadDir(curDir)
		if err != nil {
			continue
		}
		for _, item := range items {
			p := filepath.Join(curDir, item.Name())
			if item.IsDir() {
				queue = append(queue, p)
				continue
			}
			isFont := isFontFileName(p)
			if item.Type()&fs.ModeSymlink != 0 {
				fi, serr := os.Stat(p)
				if serr != nil {
					continue
				}
				if fi.IsDir() {
					queue = append(queue, p)
					continue
				}
				if !isFont {
					rp, rerr := filepath.EvalSymlinks(p)
					if rerr != nil || !isFontFileName(rp) {
						continue
					}
					isFont = true
				}
			}
			if !isFont {
				continue
			}
			fileKey := p
			if rp, rerr := filepath.EvalSymlinks(p); rerr == nil {
				if absF, aerr := filepath.Abs(rp); aerr == nil {
					fileKey = absF
				} else {
					fileKey = rp
				}
			}
			if seenFiles[fileKey] {
				continue
			}
			seenFiles[fileKey] = true
			onFile(p)
		}
	}
}

// cleanupLocalFontFile 在cachedFontFile被GC回收后安全移除localFontFileCache中已失效的弱键
// 入参: arg 包含路径与弱指针快照的清理参数
func cleanupLocalFontFile(arg localFontFileCleanupArg) {
	localFontFileCache.CompareAndDelete(arg.path, arg.wp)
}

// cleanupFaceWeak 在Face被GC回收后安全移除Resolver.faceWeak中已失效的弱键
// 入参: arg 包含解析器弱引用、缓存键与字体面弱指针快照的清理参数
func cleanupFaceWeak(arg weakFaceCacheCleanupArg) {
	r := arg.r.Value()
	if r == nil {
		return
	}
	r.mu.Lock()
	if cur, ok := r.faceWeak[arg.key]; ok && cur == arg.wp {
		delete(r.faceWeak, arg.key)
	}
	r.mu.Unlock()
}

// cleanupQueryWeak 在Face被GC回收后安全移除Resolver.queryWeak中已失效的弱键
// 入参: arg 包含解析器弱引用、查询键与字体面弱指针快照的清理参数
func cleanupQueryWeak(arg weakQueryCleanupArg) {
	r := arg.r.Value()
	if r == nil {
		return
	}
	r.mu.Lock()
	if cur, ok := r.queryWeak[arg.key]; ok && !cur.isNil && cur.wp == arg.wp {
		delete(r.queryWeak, arg.key)
	}
	r.mu.Unlock()
}

// cleanupScriptFBWeak 在Face被GC回收后安全移除Resolver.scriptFBWeak中已失效的弱键
// 入参: arg 包含解析器弱引用、脚本键与字体面弱指针快照的清理参数
func cleanupScriptFBWeak(arg weakScriptFBCleanupArg) {
	r := arg.r.Value()
	if r == nil {
		return
	}
	r.mu.Lock()
	if cur, ok := r.scriptFBWeak[arg.key]; ok && !cur.isNil && cur.wp == arg.wp {
		delete(r.scriptFBWeak, arg.key)
	}
	r.mu.Unlock()
}

// cleanupGlyphFBWeak 在Face被GC回收后安全移除Resolver.glyphFBWeak中已失效的弱键
// 入参: arg 包含解析器弱引用、缺字键与字体面弱指针快照的清理参数
func cleanupGlyphFBWeak(arg weakGlyphFBCleanupArg) {
	r := arg.r.Value()
	if r == nil {
		return
	}
	r.mu.Lock()
	if cur, ok := r.glyphFBWeak[arg.key]; ok && !cur.isNil && cur.wp == arg.wp {
		delete(r.glyphFBWeak, arg.key)
	}
	r.mu.Unlock()
}

// readLocalFontFileCached 通过单次打开句柄Stat与定长ReadFull零放大读盘，并通过有界常驻强引用缓存与弱缓存复用本地只读字体字节
// 入参: path 本地字体文件路径
// 返回: []byte 只读字体字节切片, *cachedFontFile 供Face强引用的缓存条目锚点, error 读取错误
func readLocalFontFileCached(path string) ([]byte, *cachedFontFile, error) {
	f, err := os.Open(path)
	if err != nil {
		return nil, nil, err
	}
	defer f.Close()
	fi, err := f.Stat()
	if err != nil {
		return nil, nil, err
	}
	sz := fi.Size()
	mt := fi.ModTime().UnixNano()
	if cached, ok := localFontFileCache.Load(path); ok {
		if cf := cached.(weak.Pointer[cachedFontFile]).Value(); cf != nil && cf.size == sz && cf.modTime == mt {
			pinLocalFontFile(path, cf)
			return cf.data, cf, nil
		}
	}
	var data []byte
	if sz > 0 && sz <= int64(math.MaxInt) {
		data = make([]byte, sz)
		n, rerr := io.ReadFull(f, data)
		if rerr != nil {
			if rerr != io.EOF && rerr != io.ErrUnexpectedEOF {
				return nil, nil, rerr
			}
			data = data[:n]
		}
	} else {
		var rerr error
		data, rerr = io.ReadAll(f)
		if rerr != nil {
			return nil, nil, rerr
		}
	}
	if int64(len(data)) <= maxCachedFontFileBytes && int64(len(data)) == sz {
		entry := &cachedFontFile{size: sz, modTime: mt, data: data}
		wp := weak.Make(entry)
		localFontFileCache.Store(path, wp)
		runtime.AddCleanup(entry, cleanupLocalFontFile, localFontFileCleanupArg{path: path, wp: wp})
		pinLocalFontFile(path, entry)
		return data, entry, nil
	}
	return data, nil, nil
}

// evictResolverMap 在映射缓存触及容量上限时按批淘汰四分之一旧项以防止无界增长
// 入参: m 目标缓存映射, limit 允许的最大条目数
func evictResolverMap[K comparable, V any](m map[K]V, limit int) {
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

// NewResolver 构造字体解析器
// 入参: opts 字体查找策略配置
// 返回: *Resolver 并发安全的字体解析器实例
func NewResolver(opts Options) *Resolver {
	r := &Resolver{
		opts:         opts,
		faceCache:    make(map[string]*Face),
		queryCache:   make(map[Query]*Face),
		scriptFB:     make(map[string]*Face),
		glyphFBCache: make(map[glyphFallbackKey]glyphFallbackResult),
	}
	if opts.MaxCacheBytes > 0 {
		r.bounded = true
		r.pinMaxBytes = opts.MaxCacheBytes
		r.faceWeak = make(map[string]weak.Pointer[Face])
		r.queryWeak = make(map[Query]weakFaceEntry)
		r.scriptFBWeak = make(map[string]weakFaceEntry)
		r.glyphFBWeak = make(map[glyphFallbackKey]weakGlyphFBEntry)
	}
	return r
}

// StripSubsetPrefix 剥离6位大写子集前缀（如ABCDEF+SimSun）
// 入参: name 原始字体名称
// 返回: string 去除子集前缀后的字体名称
func StripSubsetPrefix(name string) string {
	if len(name) > 7 && name[6] == '+' {
		valid := true
		for i := 0; i < 6; i++ {
			if name[i] < 'A' || name[i] > 'Z' {
				valid = false
				break
			}
		}
		if valid {
			return name[7:]
		}
	}
	return name
}

// EffectiveWeight 将显式字重与Bold标志归约为100..900范围的有效字重
// 入参: weight 显式字重（0表示按bold推断）, bold 是否粗体
// 返回: int 100..900范围内的有效字重值
func EffectiveWeight(weight int, bold bool) int {
	if weight > 0 {
		if weight < 100 {
			return 100
		}
		if weight > 900 {
			return 900
		}
		return weight
	}
	if bold {
		return 700
	}
	return 400
}

// ParseStyleFromName 从字体名称或子样式中精确提取100..900字重、粗体与斜体标志
// 入参: name 字体名称或子样式名称
// 返回: int 提取到的字重值（未含显式字重词时返回0）, bool 是否为粗体, bool 是否为斜体
func ParseStyleFromName(name string) (weight int, bold, italic bool) {
	compact := normalizeFontName(StripSubsetPrefix(name))
	switch {
	case strings.Contains(compact, "extralight") || strings.Contains(compact, "ultralight") || strings.Contains(compact, "极细"):
		weight = 200
	case strings.Contains(compact, "semilight") || strings.Contains(compact, "demilight"):
		weight = 350
	case strings.Contains(compact, "hairline") || strings.Contains(compact, "thin") || strings.Contains(compact, "纤细"):
		weight = 100
	case strings.Contains(compact, "light") || strings.Contains(compact, "细体"):
		weight = 300
	case strings.Contains(compact, "extrabold") || strings.Contains(compact, "ultrabold") || strings.Contains(compact, "特粗"):
		weight = 800
	case strings.Contains(compact, "semibold") || strings.Contains(compact, "demibold") || strings.Contains(compact, "半粗"):
		weight = 600
	case strings.Contains(compact, "black") || strings.Contains(compact, "heavy") || strings.Contains(compact, "特黑") || strings.Contains(compact, "粗黑"):
		weight = 900
	case strings.Contains(compact, "bold") || strings.Contains(compact, "粗体"):
		weight = 700
	case strings.Contains(compact, "medium") || strings.Contains(compact, "中黑") || strings.Contains(compact, "中等"):
		weight = 500
	case strings.Contains(compact, "regular") || strings.Contains(compact, "normal") || strings.Contains(compact, "roman") || strings.Contains(compact, "book") || strings.Contains(compact, "常规"):
		weight = 400
	}
	if weight >= 600 {
		bold = true
	}
	if strings.Contains(compact, "italic") || strings.Contains(compact, "oblique") || strings.Contains(compact, "slanted") || strings.Contains(compact, "斜体") {
		italic = true
	}
	return weight, bold, italic
}

// resolveQueryStyle 规范化查询中的字体名、显式字重、粗体与斜体标志
// 入参: q 原始字体查询条件
// 返回: Query 补齐有效字重与样式后的查询条件
func resolveQueryStyle(q Query) Query {
	q.Name = StripSubsetPrefix(strings.TrimSpace(q.Name))
	inferredW, inferredB, inferredI := ParseStyleFromName(q.Name)
	q.Italic = q.Italic || inferredI
	if q.Weight > 0 {
		q.Weight = EffectiveWeight(q.Weight, q.Bold)
		q.Bold = q.Weight >= 600
		return q
	}
	if q.Bold {
		if inferredW > 700 {
			q.Weight = inferredW
		} else {
			q.Weight = 700
		}
		return q
	}
	if inferredW > 0 {
		q.Weight = inferredW
		q.Bold = inferredB
		return q
	}
	q.Weight = 400
	return q
}

// indexFilePathCached 返回缓存的单个字体文件元数据列表，首次访问时按需解析，IO失败不写入负缓存
// 入参: p 本地字体文件路径
// 返回: []candidateEntry 字体文件内全部字体面候选条目列表
func indexFilePathCached(p string) []candidateEntry {
	if cached, ok := indexedPathCache.Load(p); ok {
		return cached.([]candidateEntry)
	}
	entries := indexFilePath(p)
	if len(entries) == 0 {
		return nil
	}
	actual, _ := indexedPathCache.LoadOrStore(p, entries)
	return actual.([]candidateEntry)
}

// readFileCmapsCached 返回缓存的系统字体路径轻量cmap子表列表，IO失败不写入负缓存
// 入参: p 系统字体文件路径
// 返回: []entryCmap 字体文件内各字体面的轻量cmap列表
func readFileCmapsCached(p string) []entryCmap {
	if cached, ok := fileCmapCache.Load(p); ok {
		return cached.([]entryCmap)
	}
	f, err := os.Open(p)
	if err != nil {
		return nil
	}
	defer f.Close()
	fi, err := f.Stat()
	if err != nil || fi.Size() < 12 {
		return nil
	}
	cmaps := readFaceCmapsFromReaderAt(f, fi.Size())
	actual, _ := fileCmapCache.LoadOrStore(p, cmaps)
	return actual.([]entryCmap)
}

// readFaceCmapsFromReaderAt 仅读取SFNT/TTC各字体面的cmap表切片以便轻量探测字符覆盖
// 入参: ra 字体文件随机读取器, size 文件字节总长度
// 返回: []entryCmap 各字体面对应的最佳cmap子表列表
func readFaceCmapsFromReaderAt(ra io.ReaderAt, size int64) []entryCmap {
	var hdr [12]byte
	if _, err := ra.ReadAt(hdr[:], 0); err != nil {
		return nil
	}
	var offsets []int64
	switch string(hdr[:4]) {
	case "\x00\x01\x00\x00", "OTTO", "true":
		offsets = []int64{0}
	case "ttcf":
		count64 := uint64(binary.BigEndian.Uint32(hdr[8:12]))
		if count64 == 0 || size < 12 || count64 > uint64(size-12)/4 || count64 > uint64(math.MaxInt/4) {
			return nil
		}
		count := int(count64)
		buf := make([]byte, count*4)
		if _, err := ra.ReadAt(buf, 12); err != nil {
			return nil
		}
		offsets = make([]int64, count)
		for i := 0; i < count; i++ {
			offsets[i] = int64(binary.BigEndian.Uint32(buf[i*4:]))
		}
	default:
		return nil
	}
	out := make([]entryCmap, 0, len(offsets))
	for idx, off := range offsets {
		if off < 0 || off+12 > size {
			continue
		}
		var sfHdr [12]byte
		if _, err := ra.ReadAt(sfHdr[:], off); err != nil {
			continue
		}
		numTables := int(binary.BigEndian.Uint16(sfHdr[4:6]))
		if numTables <= 0 || int64(numTables)*16 > size-off-12 {
			continue
		}
		dir := make([]byte, numTables*16)
		if _, err := ra.ReadAt(dir, off+12); err != nil {
			continue
		}
		for i := 0; i < numTables; i++ {
			rec := i * 16
			if string(dir[rec:rec+4]) != "cmap" {
				continue
			}
			tOff := int64(binary.BigEndian.Uint32(dir[rec+8:]))
			tLen := int64(binary.BigEndian.Uint32(dir[rec+12:]))
			if tOff < 0 || tLen < 4 || tOff > size || tLen > size-tOff || tLen > int64(math.MaxInt) {
				break
			}
			buf := make([]byte, tLen)
			if _, err := ra.ReadAt(buf, tOff); err == nil {
				if sub, sym := selectCmapSubtable(buf); len(sub) >= 4 {
					out = append(out, entryCmap{faceIndex: idx, cmap: sub, symbolic: sym})
				}
			}
			break
		}
	}
	return out
}

// prepareMatchSpec 预计算单次字体匹配所需的规范化名称、基础族名与别名展开结果
// 入参: q 已规范化样式的字体查询条件
// 返回: matchSpec 预计算完成的匹配规格
func prepareMatchSpec(q Query) matchSpec {
	norm := normalizeFontName(q.Name)
	baseNorm := stripStyleSuffixes(norm)
	aliases, aliasFiles := expandAliases(norm, baseNorm)
	return matchSpec{
		q:          q,
		norm:       norm,
		baseNorm:   baseNorm,
		aliases:    aliases,
		aliasFiles: aliasFiles,
	}
}

// resolveSystemOnDemand 在支持注册表索引的平台上按需定位并仅打开命中的少量字体文件
// 入参: spec 预计算完成的字体匹配规格
// 返回: candidateEntry 最佳匹配字体候选条目, bool 是否匹配成功
func resolveSystemOnDemand(spec *matchSpec) (candidateEntry, bool) {
	refs := getSystemFontRefs()
	if len(refs) == 0 || spec.q.Name == "" {
		return candidateEntry{}, false
	}
	var matched []candidateEntry
	for _, ref := range refs {
		hit := false
		for _, n := range ref.normNames {
			if n == spec.norm || n == spec.baseNorm || spec.aliases[n] {
				hit = true
				break
			}
		}
		if !hit {
			for _, bn := range ref.baseNames {
				if (bn == spec.baseNorm && spec.baseNorm != "") || spec.aliases[bn] {
					hit = true
					break
				}
			}
		}
		if !hit && len(spec.aliasFiles) > 0 {
			for _, f := range spec.aliasFiles {
				if ref.baseLower == f || (strings.HasSuffix(f, "*") && strings.HasPrefix(ref.baseLower, strings.TrimSuffix(f, "*"))) {
					hit = true
					break
				}
			}
		}
		if hit {
			matched = append(matched, indexFilePathCached(ref.path)...)
		}
	}
	if len(matched) == 0 {
		return candidateEntry{}, false
	}
	return matchBestCandidate(matched, spec)
}

// systemFontDirs 返回当前操作系统的标准系统字体目录列表
// 返回: []string 系统字体目录路径列表
func systemFontDirs() []string {
	home, err := os.UserHomeDir()
	return systemFontDirsFor(runtime.GOOS, home, err == nil && home != "", os.Getenv)
}

// appendXDGFontDirs 向类Unix系统字体目录列表追加用户主目录与XDG规范字体路径
// 入参: dirs 基础系统字体目录列表, home 用户主目录路径, homeOK 用户主目录是否有效可用, getenv 环境变量读取函数
// 返回: []string 追加用户与XDG目录后的字体目录列表
func appendXDGFontDirs(dirs []string, home string, homeOK bool, getenv func(string) string) []string {
	if homeOK {
		dirs = append(dirs, filepath.Join(home, ".fonts"))
	}
	data := getenv("XDG_DATA_HOME")
	if data == "" && homeOK {
		data = filepath.Join(home, ".local", "share")
	}
	if data != "" {
		dirs = append(dirs, filepath.Join(data, "fonts"))
	}
	for _, dir := range filepath.SplitList(getenv("XDG_DATA_DIRS")) {
		if dir != "" {
			dirs = append(dirs, filepath.Join(dir, "fonts"))
		}
	}
	return dirs
}

// systemFontDirsFor 按指定操作系统类型、主目录状态与环境变量查询函数构造标准系统字体目录列表
// 入参: goos 目标操作系统标识, home 用户主目录路径, homeOK 用户主目录是否有效可用, getenv 环境变量读取函数
// 返回: []string 系统字体目录路径列表
func systemFontDirsFor(goos, home string, homeOK bool, getenv func(string) string) []string {
	switch goos {
	case "windows":
		win := getenv("WINDIR")
		if win == "" {
			win = `C:\Windows`
		}
		dirs := []string{filepath.Join(win, "Fonts")}
		if local := getenv("LOCALAPPDATA"); local != "" {
			dirs = append(dirs, filepath.Join(local, "Microsoft", "Windows", "Fonts"))
		}
		return dirs
	case "darwin", "ios":
		dirs := []string{"/System/Library/Fonts", "/Library/Fonts"}
		if homeOK {
			dirs = append(dirs, filepath.Join(home, "Library", "Fonts"))
		}
		return dirs
	case "android":
		return []string{"/product/fonts", "/system/fonts"}
	case "linux":
		return appendXDGFontDirs([]string{"/usr/share/fonts", "/usr/local/share/fonts"}, home, homeOK, getenv)
	case "freebsd":
		return appendXDGFontDirs([]string{"/usr/local/share/fonts", "/usr/share/fonts"}, home, homeOK, getenv)
	case "openbsd":
		return appendXDGFontDirs([]string{"/usr/local/share/fonts", "/usr/X11R6/lib/X11/fonts", "/usr/share/fonts"}, home, homeOK, getenv)
	case "netbsd":
		return appendXDGFontDirs([]string{"/usr/pkg/share/fonts", "/usr/X11R7/lib/X11/fonts", "/usr/local/share/fonts", "/usr/share/fonts"}, home, homeOK, getenv)
	case "solaris", "illumos":
		return appendXDGFontDirs([]string{"/usr/share/fonts", "/usr/X11/lib/X11/fonts", "/usr/openwin/lib/X11/fonts", "/usr/local/share/fonts"}, home, homeOK, getenv)
	}
	return nil
}

// isFontFileName 按扩展名判断文件是否为支持的矢量字体
// 入参: p 文件路径或文件名
// 返回: bool 是否为支持的字体文件扩展名
func isFontFileName(p string) bool {
	switch strings.ToLower(filepath.Ext(p)) {
	case ".ttf", ".otf", ".ttc", ".otc":
		return true
	}
	return false
}

// indexFilePath 通过随机读取头与元数据表为本地字体文件建立轻量索引
// 入参: p 本地字体文件路径
// 返回: []candidateEntry 字体面候选条目列表
func indexFilePath(p string) []candidateEntry {
	f, err := os.Open(p)
	if err != nil {
		return nil
	}
	defer f.Close()
	fi, err := f.Stat()
	if err != nil || fi.Size() < 12 {
		return nil
	}
	faces, err := readFacesFromReaderAt(f, fi.Size())
	if err != nil || len(faces) == 0 {
		return []candidateEntry{makeCandidate(p, nil, FaceInfo{Index: 0, Family: strings.TrimSuffix(filepath.Base(p), filepath.Ext(p)), Weight: 400})}
	}
	out := make([]candidateEntry, 0, len(faces))
	for _, info := range faces {
		out = append(out, makeCandidate(p, nil, info))
	}
	return out
}

// indexFSFile 为fs.FS中的字体文件建立轻量索引
// 入参: fsys 只读文件系统, fsIndex 文件系统在配置切片中的索引, p 文件系统内路径
// 返回: []candidateEntry 字体面候选条目列表
func indexFSFile(fsys fs.FS, fsIndex int, p string) []candidateEntry {
	f, err := fsys.Open(p)
	if err != nil {
		return nil
	}
	defer f.Close()
	if ra, ok := f.(io.ReaderAt); ok {
		if st, serr := f.Stat(); serr == nil && st.Size() >= 12 {
			if faces, ferr := readFacesFromReaderAt(ra, st.Size()); ferr == nil && len(faces) > 0 {
				out := make([]candidateEntry, 0, len(faces))
				for _, info := range faces {
					c := makeCandidate(p, fsys, info)
					c.fsIndex = fsIndex
					out = append(out, c)
				}
				return out
			}
		}
	}
	data, err := io.ReadAll(f)
	if err != nil || len(data) < 12 {
		return nil
	}
	faces, err := ReadFaces(data)
	if err != nil || len(faces) == 0 {
		c := makeCandidate(p, fsys, FaceInfo{Index: 0, Family: strings.TrimSuffix(filepath.Base(p), filepath.Ext(p)), Weight: 400})
		c.fsIndex = fsIndex
		return []candidateEntry{c}
	}
	out := make([]candidateEntry, 0, len(faces))
	for _, info := range faces {
		c := makeCandidate(p, fsys, info)
		c.fsIndex = fsIndex
		out = append(out, c)
	}
	return out
}

// readFacesFromReaderAt 仅读取SFNT/TTC头部与name/head/OS2三个小表提取元数据
// 入参: ra 字体文件随机读取器, size 文件字节总长度
// 返回: []FaceInfo 全部字体面元信息列表, error 读取或格式错误
func readFacesFromReaderAt(ra io.ReaderAt, size int64) ([]FaceInfo, error) {
	var hdr [12]byte
	if _, err := ra.ReadAt(hdr[:], 0); err != nil {
		return nil, err
	}
	var offsets []int64
	switch string(hdr[:4]) {
	case "\x00\x01\x00\x00", "OTTO", "true":
		offsets = []int64{0}
	case "ttcf":
		count64 := uint64(binary.BigEndian.Uint32(hdr[8:12]))
		if count64 == 0 || size < 12 || count64 > uint64(size-12)/4 || count64 > uint64(math.MaxInt/4) {
			return nil, io.ErrUnexpectedEOF
		}
		count := int(count64)
		buf := make([]byte, count*4)
		if _, err := ra.ReadAt(buf, 12); err != nil {
			return nil, err
		}
		offsets = make([]int64, count)
		for i := 0; i < count; i++ {
			offsets[i] = int64(binary.BigEndian.Uint32(buf[i*4:]))
		}
	default:
		return nil, io.ErrUnexpectedEOF
	}
	out := make([]FaceInfo, 0, len(offsets))
	for idx, off := range offsets {
		if off < 0 || off+12 > size {
			continue
		}
		var sfHdr [12]byte
		if _, err := ra.ReadAt(sfHdr[:], off); err != nil {
			continue
		}
		numTables := int(binary.BigEndian.Uint16(sfHdr[4:6]))
		if numTables <= 0 || int64(numTables)*16 > size-off-12 {
			continue
		}
		dir := make([]byte, numTables*16)
		if _, err := ra.ReadAt(dir, off+12); err != nil {
			continue
		}
		tables := make(map[string][]byte, 3)
		for i := 0; i < numTables; i++ {
			rec := i * 16
			tag := string(dir[rec : rec+4])
			if tag != "name" && tag != "head" && tag != "OS/2" {
				continue
			}
			tOff := int64(binary.BigEndian.Uint32(dir[rec+8:]))
			tLen := int64(binary.BigEndian.Uint32(dir[rec+12:]))
			if tOff < 0 || tLen <= 0 || tOff > size || tLen > size-tOff || tLen > int64(math.MaxInt) {
				continue
			}
			buf := make([]byte, tLen)
			if _, err := ra.ReadAt(buf, tOff); err == nil {
				tables[tag] = buf
			}
		}
		out = append(out, extractFaceInfo(tables, idx))
	}
	return out, nil
}

// makeCandidate 构造带规范化名称与去样式族名缓存的字体候选条目
// 入参: p 字体文件路径, fsys 所属fs.FS（本地文件为nil）, info 字体面元信息
// 返回: candidateEntry 构造后的候选条目
func makeCandidate(p string, fsys fs.FS, info FaceInfo) candidateEntry {
	base := strings.ToLower(filepath.Base(p))
	seenNorm := make(map[string]bool)
	seenBase := make(map[string]bool)
	var norms, bases []string
	add := func(s string) {
		n := normalizeFontName(s)
		if n != "" && !seenNorm[n] {
			seenNorm[n] = true
			norms = append(norms, n)
			bn := stripStyleSuffixes(n)
			if bn != "" && !seenBase[bn] {
				seenBase[bn] = true
				bases = append(bases, bn)
			}
		}
	}
	add(info.FullName)
	add(info.Family)
	add(info.TypographicFamily)
	if info.TypographicFamily != "" && info.TypographicStyle != "" {
		add(info.TypographicFamily + " " + info.TypographicStyle)
	}
	add(info.PostScriptName)
	for _, n := range info.Names {
		add(n)
	}
	add(strings.TrimSuffix(base, filepath.Ext(base)))
	return candidateEntry{
		path:      p,
		fsys:      fsys,
		faceIndex: info.Index,
		info:      info,
		baseLower: base,
		normNames: norms,
		baseNames: bases,
	}
}

// normalizeFontName 将字体名经栈上单遍扫描规范化为小写无分隔符字符串
// 入参: name 原始字体名称
// 返回: string 规范化字体名称
func normalizeFontName(name string) string {
	s := strings.TrimSpace(name)
	if s == "" {
		return ""
	}
	var stack [64]byte
	out := stack[:0]
	changed := false
	for i := 0; i < len(s); {
		b := s[i]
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
		r, sz := utf8.DecodeRuneInString(s[i:])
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
		return s
	}
	return string(out)
}

// stripStyleSuffixes 循环剥离全部复合字重与斜体后缀以便按基础族名匹配
// 入参: norm 规范化后的字体名称
// 返回: string 去除样式后缀后的基础族名
func stripStyleSuffixes(norm string) string {
	for {
		changed := false
		for _, suf := range styleSuffixList {
			if strings.HasSuffix(norm, suf) && len(norm) > len(suf)+1 {
				norm = strings.TrimSuffix(norm, suf)
				changed = true
				break
			}
		}
		if !changed {
			break
		}
	}
	return norm
}

// absDiffInt 返回两个整数的绝对差值
// 入参: a 整数a, b 整数b
// 返回: int 绝对差值
func absDiffInt(a, b int) int {
	if a > b {
		return a - b
	}
	return b - a
}

// styleMatchScore 按字重距离与斜体一致性计算样式匹配附加得分（最高40分）
// 入参: candWeight 候选字重, candItalic 候选是否斜体, reqWeight 目标字重, reqItalic 目标是否斜体
// 返回: int 样式匹配得分
func styleMatchScore(candWeight int, candItalic bool, reqWeight int, reqItalic bool) int {
	sc := -absDiffInt(candWeight, reqWeight) / 5
	if candItalic == reqItalic {
		sc += 40
	}
	return sc
}

// matchBestCandidate 按精确名称、规则别名与100..900字重距离和斜体得分从候选中挑选最佳字体面
// 入参: entries 候选字体条目列表, spec 预计算完成的字体匹配规格
// 返回: candidateEntry 得分最高的字体候选条目, bool 是否命中有效候选
func matchBestCandidate(entries []candidateEntry, spec *matchSpec) (candidateEntry, bool) {
	if len(entries) == 0 || spec.q.Name == "" {
		return candidateEntry{}, false
	}
	bestScore := -1 << 30
	found := false
	var best candidateEntry
	for _, e := range entries {
		sc := 0
		for _, n := range e.normNames {
			if n == spec.norm {
				sc = 1000
				break
			}
			if n == spec.baseNorm && spec.baseNorm != "" {
				sc = max(sc, 980)
			} else if spec.aliases[n] {
				sc = max(sc, 800)
			}
		}
		if sc < 960 {
			for _, bn := range e.baseNames {
				if bn == spec.baseNorm && spec.baseNorm != "" {
					sc = max(sc, 960)
				} else if spec.aliases[bn] {
					sc = max(sc, 760)
				}
			}
		}
		if sc == 0 && len(spec.aliasFiles) > 0 {
			for _, f := range spec.aliasFiles {
				if e.baseLower == f || (strings.HasSuffix(f, "*") && strings.HasPrefix(e.baseLower, strings.TrimSuffix(f, "*"))) {
					sc = 700
					break
				}
			}
		}
		if sc == 0 {
			continue
		}
		candW := EffectiveWeight(e.info.Weight, e.info.Bold)
		total := sc + styleMatchScore(candW, e.info.Italic, spec.q.Weight, spec.q.Italic)
		if !found || total > bestScore {
			bestScore = total
			best = e
			found = true
		}
	}
	return best, found
}

// expandAliases 根据内置规则扩展字体匹配别名
// 入参: norm 规范化完整字体名, baseNorm 去除样式后缀后的基础族名
// 返回: map[string]bool 扩展别名集合, []string 关联文件名匹配模式列表
func expandAliases(norm, baseNorm string) (map[string]bool, []string) {
	names := make(map[string]bool)
	var files []string
	for _, rule := range builtinRules {
		matched := false
		for _, k := range rule.keys {
			if norm == k || baseNorm == k || strings.HasPrefix(norm, k) {
				matched = true
				break
			}
		}
		if !matched {
			continue
		}
		for _, n := range rule.names {
			names[n] = true
		}
		files = append(files, rule.files...)
	}
	return names, files
}

// fallbackScriptForFontName 根据请求字族名称推断对应的脚本或字形风格回退类别
// 入参: name 请求的字体族名称
// 返回: string 推断的回退脚本或风格类别名
func fallbackScriptForFontName(name string) string {
	for _, r := range name {
		if (r >= 0x3000 && r <= 0x9FFF) || (r >= 0xAC00 && r <= 0xD7AF) || (r >= 0xF900 && r <= 0xFAFF) {
			return "cjk"
		}
	}
	norm := normalizeFontName(name)
	if norm == "" {
		return "sans"
	}
	if strings.Contains(norm, "emoji") {
		return "emoji"
	}
	for _, k := range []string{"arab", "naskh", "kufi", "andalus", "amiri", "scheherazade"} {
		if strings.Contains(norm, k) {
			return "arabic"
		}
	}
	for _, k := range []string{"hebr", "david", "miriam", "frankruehl", "aharoni", "gisha", "narkisim"} {
		if strings.Contains(norm, k) {
			return "hebrew"
		}
	}
	for _, k := range []string{"thai", "cordia", "angsana", "browallia", "leelawadee", "thonburi", "sarabun"} {
		if strings.Contains(norm, k) {
			return "thai"
		}
	}
	for _, k := range []string{"lao", "dokchampa", "phetsarath", "saysettha"} {
		if strings.Contains(norm, k) {
			return "lao"
		}
	}
	for _, k := range []string{"devanagari", "mangal", "nirmala", "kokila", "aparajita", "utsaah", "kohinoor"} {
		if strings.Contains(norm, k) {
			return "devanagari"
		}
	}
	for _, k := range []string{"simsun", "nsimsun", "simhei", "simkai", "simfang", "kaiti", "fangsong", "yahei", "msyh", "dengxian", "song", "heiti", "mingliu", "jhenghei", "lisu", "youyuan", "pingfang", "hiragino", "meiryo", "gothic", "mincho", "malgun", "gulim", "batang", "cjk", "sourcehan", "wenquanyi"} {
		if strings.Contains(norm, k) {
			return "cjk"
		}
	}
	for _, k := range []string{"mono", "courier", "consolas", "menlo", "monaco", "fixed", "firacode", "jetbrains"} {
		if strings.Contains(norm, k) {
			return "mono"
		}
	}
	if !strings.Contains(norm, "sans") {
		for _, k := range []string{"serif", "times", "cambria", "georgia", "garamond", "palatino", "baskerville", "didot", "bodoni", "bookantiqua", "century", "constantia", "sylfaen", "roman"} {
			if strings.Contains(norm, k) {
				return "serif"
			}
		}
	}
	return "sans"
}

// fallbackPoolForScript 返回指定小写脚本或风格类别对应的有序回退字族池
// 入参: script 已规范化的小写脚本或风格类别名
// 返回: []string 有序回退字体族名称列表
func fallbackPoolForScript(script string) []string {
	switch script {
	case "serif":
		return serifLatinFallbackPool
	case "mono":
		return monoLatinFallbackPool
	case "cjk":
		return cjkFallbackPool
	case "emoji":
		return emojiFallbackPool
	case "arabic":
		return arabicFallbackPool
	case "hebrew":
		return hebrewFallbackPool
	case "thai":
		return thaiFallbackPool
	case "lao":
		return laoFallbackPool
	case "devanagari":
		return devanagariFallbackPool
	default:
		return sansLatinFallbackPool
	}
}

// isSymbolOnlyPath 判断本地字体文件名或族名是否属于专有符号字体（常规缺字扫描时跳过）
// 入参: baseLower 小写文件名
// 返回: bool 是否为专有符号字体文件
func isSymbolOnlyPath(baseLower string) bool {
	return strings.HasPrefix(baseLower, "wingd") || strings.HasPrefix(baseLower, "webd") || baseLower == "symbol.ttf" || baseLower == "marlett.ttf" || baseLower == "holomdl2.ttf" || baseLower == "segmdl2.ttf"
}

// isSymbolOnlyFace 判断已解析字体面是否属于符号编码或专有符号字体（常规缺字扫描时跳过）
// 入参: cacheKey 字体缓存键（可为空）, f 已解析字体面指针
// 返回: bool 是否为专有符号字体
func isSymbolOnlyFace(cacheKey string, f *Face) bool {
	if f == nil {
		return true
	}
	if f.sfnt != nil && f.sfnt.cmapSymbolic {
		return true
	}
	if cacheKey != "" {
		p := cacheKey
		if idx := strings.LastIndexByte(p, '#'); idx >= 0 {
			p = p[:idx]
		}
		if isSymbolOnlyPath(strings.ToLower(filepath.Base(p))) {
			return true
		}
	}
	switch normalizeFontName(f.Info.Family) {
	case "wingdings", "wingdings2", "wingdings3", "webdings", "symbol", "marlett", "segoemdl2assets", "hololensmdl2assets":
		return true
	}
	return false
}

// ClearCache 清空解析器内部字体面、查询、脚本回退与缺字回退缓存以释放强引用驻留内存
func (r *Resolver) ClearCache() {
	if r == nil {
		return
	}
	r.mu.Lock()
	r.cacheGen++
	clear(r.faceCache)
	clear(r.faceWeak)
	clear(r.pinNodes)
	r.pinNodes = nil
	r.pinBytes = 0
	clear(r.queryCache)
	clear(r.queryWeak)
	clear(r.negQueryKeys)
	r.negQueryKeys = nil
	clear(r.scriptFB)
	clear(r.scriptFBWeak)
	clear(r.negScriptKeys)
	r.negScriptKeys = nil
	clear(r.glyphFBCache)
	clear(r.glyphFBWeak)
	clear(r.negGlyphFBKeys)
	r.negGlyphFBKeys = nil
	r.fallback = nil
	r.fallbackWeak = weakFaceEntry{}
	r.fbChecked = false
	r.mu.Unlock()
}

// Resolve 按外部回调、外部目录/fs.FS与系统字体顺序解析字体面
// 入参: q 字体查询条件
// 返回: *Face 命中的只读字体面，未命中返回nil
func (r *Resolver) Resolve(q Query) *Face {
	q = resolveQueryStyle(q)
	r.mu.RLock()
	gen := r.cacheGen
	if r.bounded {
		if ent, ok := r.queryWeak[q]; ok {
			if ent.isNil {
				r.mu.RUnlock()
				return nil
			}
			if f := ent.wp.Value(); f != nil {
				needPin := r.needsPinRLocked(f)
				r.mu.RUnlock()
				if needPin {
					r.ensurePinned(f)
				}
				return f
			}
		}
	} else if face, ok := r.queryCache[q]; ok {
		r.mu.RUnlock()
		return face
	}
	r.mu.RUnlock()
	var face *Face
	if r.opts.Lookup != nil {
		if data, idx, err := r.opts.Lookup(q); err == nil && len(data) > 0 {
			if parsed, perr := Parse(data, idx); perr == nil {
				face = parsed
			}
		}
	}
	if face == nil {
		spec := prepareMatchSpec(q)
		r.extOnce.Do(r.buildExternalIndex)
		if entry, ok := matchBestCandidate(r.extEntries, &spec); ok {
			face = r.loadCandidate(entry)
		}
		if face == nil && !r.opts.DisableSystem && CanLoadSystemFonts() {
			if entry, ok := resolveSystemOnDemand(&spec); ok {
				face = r.loadCandidate(entry)
			} else if entry, ok := matchBestCandidate(getSystemEntries(), &spec); ok {
				face = r.loadCandidate(entry)
			}
		}
	}
	var addCleanup bool
	var cleanupWP weak.Pointer[Face]
	r.mu.Lock()
	if r.cacheGen == gen {
		if r.bounded {
			if face == nil {
				r.storeNegQueryLocked(q)
			} else {
				wp := weak.Make(face)
				if prev, ok := r.queryWeak[q]; !ok || prev.isNil || prev.wp != wp {
					r.queryWeak[q] = weakFaceEntry{wp: wp}
					addCleanup = true
					cleanupWP = wp
				}
				r.pinFaceLocked(face)
			}
		} else {
			evictResolverMap(r.queryCache, maxResolverQueryEntries)
			r.queryCache[q] = face
		}
	}
	r.mu.Unlock()
	if addCleanup {
		runtime.AddCleanup(face, cleanupQueryWeak, weakQueryCleanupArg{r: weak.Make(r), key: q, wp: cleanupWP})
	}
	return face
}

// Fallback 返回当前可用来源中的通用无衬线西文优先默认回退字体面
// 返回: *Face 通用回退字体面，无可用字体返回nil
func (r *Resolver) Fallback() *Face {
	r.mu.RLock()
	gen := r.cacheGen
	if r.fbChecked {
		if r.bounded {
			if r.fallbackWeak.isNil {
				r.mu.RUnlock()
				return nil
			}
			if f := r.fallbackWeak.wp.Value(); f != nil {
				needPin := r.needsPinRLocked(f)
				r.mu.RUnlock()
				if needPin {
					r.ensurePinned(f)
				}
				return f
			}
		} else {
			f := r.fallback
			r.mu.RUnlock()
			return f
		}
	}
	r.mu.RUnlock()
	picked := r.resolveFromPool(sansLatinFallbackPool, 400, false, false)
	if picked == nil {
		picked = r.resolveFromPool(cjkFallbackPool, 400, false, false)
	}
	if picked == nil {
		r.extOnce.Do(r.buildExternalIndex)
		if len(r.extEntries) > 0 {
			picked = r.loadCandidate(r.extEntries[0])
		}
	}
	if picked == nil && !r.opts.DisableSystem && CanLoadSystemFonts() {
		if entries := getSystemEntries(); len(entries) > 0 {
			picked = r.loadCandidate(entries[0])
		}
	}
	r.mu.Lock()
	if r.cacheGen == gen {
		if r.bounded {
			if picked == nil {
				r.fallbackWeak = weakFaceEntry{isNil: true}
			} else {
				r.fallbackWeak = weakFaceEntry{wp: weak.Make(picked)}
				r.pinFaceLocked(picked)
			}
		} else {
			r.fallback = picked
		}
		r.fbChecked = true
	}
	r.mu.Unlock()
	return picked
}

// FallbackForQuery 按请求字体名风格与脚本类别返回匹配的回退字体面，避免未知无衬线西文误回退到宋体
// 入参: q 字体查询条件
// 返回: *Face 匹配的回退字体面，无可用字体返回nil
func (r *Resolver) FallbackForQuery(q Query) *Face {
	q = resolveQueryStyle(q)
	script := fallbackScriptForFontName(q.Name)
	return r.FallbackForScriptWithWeight(script, q.Weight, q.Bold, q.Italic)
}

// FallbackForScriptWithWeight 按脚本类别与显式字重返回匹配的回退字体面
// 入参: script 脚本或风格类别名, weight 目标字重(100..900), bold 是否优先粗体, italic 是否优先斜体
// 返回: *Face 匹配的回退字体面，无可用字体返回nil
func (r *Resolver) FallbackForScriptWithWeight(script string, weight int, bold, italic bool) *Face {
	key := strings.ToLower(strings.TrimSpace(script))
	if key == "" {
		key = "sans"
	}
	effW := EffectiveWeight(weight, bold)
	cacheKey := key + ":" + strconv.Itoa(effW)
	if italic {
		cacheKey += ":i"
	}
	r.mu.RLock()
	gen := r.cacheGen
	if r.bounded {
		if ent, ok := r.scriptFBWeak[cacheKey]; ok {
			if ent.isNil {
				r.mu.RUnlock()
				return nil
			}
			if f := ent.wp.Value(); f != nil {
				needPin := r.needsPinRLocked(f)
				r.mu.RUnlock()
				if needPin {
					r.ensurePinned(f)
				}
				return f
			}
		}
	} else if f, ok := r.scriptFB[cacheKey]; ok {
		r.mu.RUnlock()
		return f
	}
	r.mu.RUnlock()
	pool := fallbackPoolForScript(key)
	picked := r.resolveFromPool(pool, effW, bold, italic)
	if picked == nil && (effW != 400 || italic) {
		picked = r.resolveFromPool(pool, 400, false, false)
	}
	if picked == nil && key != "sans" {
		picked = r.resolveFromPool(sansLatinFallbackPool, effW, bold, italic)
	}
	if picked == nil {
		picked = r.Fallback()
	}
	var addCleanup bool
	var cleanupWP weak.Pointer[Face]
	r.mu.Lock()
	if r.cacheGen == gen {
		if r.bounded {
			if picked == nil {
				r.storeNegScriptLocked(cacheKey)
			} else {
				wp := weak.Make(picked)
				if prev, ok := r.scriptFBWeak[cacheKey]; !ok || prev.isNil || prev.wp != wp {
					r.scriptFBWeak[cacheKey] = weakFaceEntry{wp: wp}
					addCleanup = true
					cleanupWP = wp
				}
				r.pinFaceLocked(picked)
			}
		} else {
			evictResolverMap(r.scriptFB, maxResolverScriptFBEntries)
			r.scriptFB[cacheKey] = picked
		}
	}
	r.mu.Unlock()
	if addCleanup {
		runtime.AddCleanup(picked, cleanupScriptFBWeak, weakScriptFBCleanupArg{r: weak.Make(r), key: cacheKey, wp: cleanupWP})
	}
	return picked
}

// FindGlyphFallback 在已加载缓存、外部索引与已索引系统字体中按字形覆盖扫描命中目标码点并带并发缓存
// 入参: ch 目标Unicode码点, weight 目标字重(0按bold推断), bold 是否粗体, italic 是否斜体
// 返回: *Face 包含目标字形的字体面, uint16 对应字形编号
func (r *Resolver) FindGlyphFallback(ch rune, weight int, bold, italic bool) (*Face, uint16) {
	if r == nil || ch <= 0 {
		return nil, 0
	}
	effW := EffectiveWeight(weight, bold)
	key := glyphFallbackKey{r: ch, weight: effW, italic: italic}
	r.mu.RLock()
	gen := r.cacheGen
	var loaded []loadedFaceEntry
	if r.bounded {
		if ent, ok := r.glyphFBWeak[key]; ok {
			if ent.isNil {
				r.mu.RUnlock()
				return nil, 0
			}
			if f := ent.wp.Value(); f != nil {
				needPin := r.needsPinRLocked(f)
				r.mu.RUnlock()
				if needPin {
					r.ensurePinned(f)
				}
				return f, ent.gid
			}
		}
		loaded = make([]loadedFaceEntry, 0, len(r.faceWeak))
		for k, wp := range r.faceWeak {
			if f := wp.Value(); f != nil && !isSymbolOnlyFace(k, f) {
				loaded = append(loaded, loadedFaceEntry{key: k, face: f})
			}
		}
	} else {
		if res, ok := r.glyphFBCache[key]; ok {
			r.mu.RUnlock()
			return res.face, res.gid
		}
		loaded = make([]loadedFaceEntry, 0, len(r.faceCache))
		for k, f := range r.faceCache {
			if f != nil && !isSymbolOnlyFace(k, f) {
				loaded = append(loaded, loadedFaceEntry{key: k, face: f})
			}
		}
	}
	r.mu.RUnlock()
	slices.SortFunc(loaded, func(a, b loadedFaceEntry) int {
		return cmp.Compare(a.key, b.key)
	})
	var bestFace *Face
	var bestGID uint16
	bestScore := -1 << 30
	considerFace := func(f *Face) {
		if isSymbolOnlyFace("", f) {
			return
		}
		if gid, ok := f.GlyphID(ch); ok && gid != 0 {
			cw := EffectiveWeight(f.Info.Weight, f.Info.Bold)
			sc := styleMatchScore(cw, f.Info.Italic, effW, italic)
			if bestFace == nil || sc > bestScore {
				bestFace = f
				bestGID = gid
				bestScore = sc
			}
		}
	}
	for _, ent := range loaded {
		considerFace(ent.face)
	}
	if bestFace == nil {
		r.extOnce.Do(r.buildExternalIndex)
		for _, e := range r.extEntries {
			if isSymbolOnlyPath(e.baseLower) {
				continue
			}
			if f := r.loadCandidate(e); f != nil {
				considerFace(f)
			}
		}
	}
	if bestFace == nil && !r.opts.DisableSystem && CanLoadSystemFonts() {
		for _, fam := range broadCoveragePool {
			if f := r.Resolve(Query{Name: fam, Weight: effW, Bold: effW >= 600, Italic: italic}); f != nil {
				considerFace(f)
				if bestFace != nil && bestScore >= 40 {
					break
				}
			}
		}
	}
	if bestFace == nil && !r.opts.DisableSystem && CanLoadSystemFonts() {
		scanSystemCmap := func(path string) bool {
			for _, cm := range readFileCmapsCached(path) {
				if cm.symbolic {
					continue
				}
				if gid, ok := lookupCmapSubtable(cm.cmap, uint32(ch)); ok && gid != 0 {
					if f := r.loadCandidate(candidateEntry{path: path, faceIndex: cm.faceIndex}); f != nil {
						considerFace(f)
					}
				}
			}
			return bestFace != nil && bestScore >= 40
		}
		if refs := getSystemFontRefs(); len(refs) > 0 {
			for _, ref := range refs {
				if !isSymbolOnlyPath(ref.baseLower) && scanSystemCmap(ref.path) {
					break
				}
			}
		} else {
			seenPath := make(map[string]bool)
			for _, e := range getSystemEntries() {
				if seenPath[e.path] || isSymbolOnlyPath(e.baseLower) {
					continue
				}
				seenPath[e.path] = true
				if scanSystemCmap(e.path) {
					break
				}
			}
		}
	}
	var addCleanup bool
	var cleanupWP weak.Pointer[Face]
	r.mu.Lock()
	if r.cacheGen == gen {
		if r.bounded {
			if bestFace == nil {
				r.storeNegGlyphFBLocked(key)
			} else {
				wp := weak.Make(bestFace)
				if prev, ok := r.glyphFBWeak[key]; !ok || prev.isNil || prev.wp != wp {
					r.glyphFBWeak[key] = weakGlyphFBEntry{wp: wp, gid: bestGID}
					addCleanup = true
					cleanupWP = wp
				}
				r.pinFaceLocked(bestFace)
			}
		} else {
			evictResolverMap(r.glyphFBCache, maxResolverGlyphFBEntries)
			r.glyphFBCache[key] = glyphFallbackResult{face: bestFace, gid: bestGID}
		}
	}
	r.mu.Unlock()
	if addCleanup {
		runtime.AddCleanup(bestFace, cleanupGlyphFBWeak, weakGlyphFBCleanupArg{r: weak.Make(r), key: key, wp: cleanupWP})
	}
	return bestFace, bestGID
}

// resolveFromPool 按优先级顺序尝试解析给定字体族列表中的首个可用字体面
// 入参: pool 有序候选字体族名称列表, weight 目标字重(100..900), bold 是否优先粗体, italic 是否优先斜体
// 返回: *Face 首个命中的字体面，均未命中返回nil
func (r *Resolver) resolveFromPool(pool []string, weight int, bold, italic bool) *Face {
	for _, name := range pool {
		if f := r.Resolve(Query{Name: name, Weight: weight, Bold: bold, Italic: italic}); f != nil {
			return f
		}
	}
	return nil
}

// buildExternalIndex 扫描用户配置的外部字体目录与fs.FS建立轻量元数据索引
func (r *Resolver) buildExternalIndex() {
	visitedDirs := make(map[string]bool)
	seenFiles := make(map[string]bool)
	for _, dir := range r.opts.Dirs {
		walkFontDir(dir, visitedDirs, seenFiles, func(p string) {
			r.extEntries = append(r.extEntries, indexFilePath(p)...)
		})
	}
	for idx, fsys := range r.opts.FS {
		if fsys == nil {
			continue
		}
		_ = fs.WalkDir(fsys, ".", func(p string, d fs.DirEntry, err error) error {
			if err != nil || d.IsDir() || !isFontFileName(p) {
				return nil
			}
			r.extEntries = append(r.extEntries, indexFSFile(fsys, idx, p)...)
			return nil
		})
	}
}

// storeNegQueryLocked 在持有r.mu写锁时以有界FIFO方式写入查询负缓存，防止长期运行内存单调增长
// 入参: q 未命中的字体查询键
func (r *Resolver) storeNegQueryLocked(q Query) {
	if prev, ok := r.queryWeak[q]; ok && prev.isNil {
		return
	}
	r.queryWeak[q] = weakFaceEntry{isNil: true}
	r.negQueryKeys = append(r.negQueryKeys, q)
	if len(r.negQueryKeys) > maxBoundedNegQueryEntries {
		ev := r.negQueryKeys[0]
		copy(r.negQueryKeys, r.negQueryKeys[1:])
		r.negQueryKeys[len(r.negQueryKeys)-1] = Query{}
		r.negQueryKeys = r.negQueryKeys[:len(r.negQueryKeys)-1]
		if cur, ok := r.queryWeak[ev]; ok && cur.isNil {
			delete(r.queryWeak, ev)
		}
	}
}

// storeNegScriptLocked 在持有r.mu写锁时以有界FIFO方式写入脚本回退负缓存
// 入参: cacheKey 未命中的脚本回退缓存键
func (r *Resolver) storeNegScriptLocked(cacheKey string) {
	if prev, ok := r.scriptFBWeak[cacheKey]; ok && prev.isNil {
		return
	}
	r.scriptFBWeak[cacheKey] = weakFaceEntry{isNil: true}
	r.negScriptKeys = append(r.negScriptKeys, cacheKey)
	if len(r.negScriptKeys) > maxBoundedNegScriptEntries {
		ev := r.negScriptKeys[0]
		copy(r.negScriptKeys, r.negScriptKeys[1:])
		r.negScriptKeys[len(r.negScriptKeys)-1] = ""
		r.negScriptKeys = r.negScriptKeys[:len(r.negScriptKeys)-1]
		if cur, ok := r.scriptFBWeak[ev]; ok && cur.isNil {
			delete(r.scriptFBWeak, ev)
		}
	}
}

// storeNegGlyphFBLocked 在持有r.mu写锁时以有界FIFO方式写入缺字回退负缓存
// 入参: key 未命中的缺字回退缓存键
func (r *Resolver) storeNegGlyphFBLocked(key glyphFallbackKey) {
	if prev, ok := r.glyphFBWeak[key]; ok && prev.isNil {
		return
	}
	r.glyphFBWeak[key] = weakGlyphFBEntry{isNil: true}
	r.negGlyphFBKeys = append(r.negGlyphFBKeys, key)
	if len(r.negGlyphFBKeys) > maxBoundedNegGlyphFBEntries {
		ev := r.negGlyphFBKeys[0]
		copy(r.negGlyphFBKeys, r.negGlyphFBKeys[1:])
		r.negGlyphFBKeys[len(r.negGlyphFBKeys)-1] = glyphFallbackKey{}
		r.negGlyphFBKeys = r.negGlyphFBKeys[:len(r.negGlyphFBKeys)-1]
		if cur, ok := r.glyphFBWeak[ev]; ok && cur.isNil {
			delete(r.glyphFBWeak, ev)
		}
	}
}

// needsPinRLocked 在持有r.mu读锁时判断存活弱引用字体是否未驻留或滑落至LRU旧半段需重pin
// 入参: face 命中的存活字体面
// 返回: bool 是否需要升级写锁执行重pin或LRU提升
func (r *Resolver) needsPinRLocked(face *Face) bool {
	if !r.bounded || face == nil || r.pinMaxBytes <= 0 || int64(len(face.Data)) > r.pinMaxBytes {
		return false
	}
	n := len(r.pinNodes)
	for i := n - 1; i >= 0; i-- {
		if r.pinNodes[i].face == face {
			return n > 1 && i < n/2
		}
	}
	return true
}

// ensurePinned 对读命中未pin或滑落旧区的存活字体面加写锁重pin以维持有效LRU
// 入参: face 命中的存活字体面
func (r *Resolver) ensurePinned(face *Face) {
	r.mu.Lock()
	r.pinFaceLocked(face)
	r.mu.Unlock()
}

// pinFaceLocked 在持有r.mu写锁时维护有界强LRU驻留列表并按原始数据指针去重计费
// 入参: face 已解析的字体面
func (r *Resolver) pinFaceLocked(face *Face) {
	if !r.bounded || face == nil || r.pinMaxBytes <= 0 {
		return
	}
	var ptr uintptr
	if len(face.Data) > 0 {
		ptr = uintptr(unsafe.Pointer(unsafe.SliceData(face.Data)))
	}
	for i := range r.pinNodes {
		if r.pinNodes[i].face == face {
			n := r.pinNodes[i]
			copy(r.pinNodes[i:], r.pinNodes[i+1:])
			r.pinNodes[len(r.pinNodes)-1] = n
			return
		}
	}
	cost := int64(len(face.Data))
	if cost > r.pinMaxBytes {
		return
	}
	if ptr != 0 {
		for i := range r.pinNodes {
			if r.pinNodes[i].dataPtr == ptr {
				cost = 0
				break
			}
		}
	}
	for len(r.pinNodes) > 0 && r.pinBytes+cost > r.pinMaxBytes {
		ev := r.pinNodes[0]
		copy(r.pinNodes, r.pinNodes[1:])
		r.pinNodes[len(r.pinNodes)-1] = pinnedFaceNode{}
		r.pinNodes = r.pinNodes[:len(r.pinNodes)-1]
		r.pinBytes -= ev.bytes
		if ev.bytes > 0 && ev.dataPtr != 0 {
			for i := range r.pinNodes {
				if r.pinNodes[i].dataPtr == ev.dataPtr && r.pinNodes[i].bytes == 0 {
					r.pinNodes[i].bytes = ev.bytes
					r.pinBytes += ev.bytes
					break
				}
			}
		}
	}
	r.pinNodes = append(r.pinNodes, pinnedFaceNode{face: face, dataPtr: ptr, bytes: cost})
	r.pinBytes += cost
}

// loadCandidate 加载并缓存命中候选对应的完整字体面
// 入参: entry 命中的候选字体条目
// 返回: *Face 解析后的只读字体面，加载或解析失败返回nil
func (r *Resolver) loadCandidate(entry candidateEntry) *Face {
	cacheKey := entry.path + "#" + strconv.Itoa(entry.faceIndex)
	if entry.fsys != nil {
		cacheKey = "fs:" + strconv.Itoa(entry.fsIndex) + ":" + cacheKey
	}
	r.mu.RLock()
	gen := r.cacheGen
	if r.bounded {
		if wp, ok := r.faceWeak[cacheKey]; ok {
			if face := wp.Value(); face != nil {
				needPin := r.needsPinRLocked(face)
				r.mu.RUnlock()
				if needPin {
					r.ensurePinned(face)
				}
				return face
			}
		}
	} else if face, ok := r.faceCache[cacheKey]; ok {
		r.mu.RUnlock()
		return face
	}
	r.mu.RUnlock()
	var data []byte
	var anchor *cachedFontFile
	var err error
	if entry.fsys != nil {
		data, err = fs.ReadFile(entry.fsys, entry.path)
	} else {
		data, anchor, err = readLocalFontFileCached(entry.path)
	}
	if err != nil {
		return nil
	}
	face, err := Parse(data, entry.faceIndex)
	if err != nil {
		return nil
	}
	face.fileAnchor = anchor
	var addCleanup bool
	var cleanupWP weak.Pointer[Face]
	r.mu.Lock()
	if r.cacheGen == gen {
		if r.bounded {
			if wp, ok := r.faceWeak[cacheKey]; ok {
				if old := wp.Value(); old != nil {
					r.pinFaceLocked(old)
					r.mu.Unlock()
					return old
				}
			}
			wp := weak.Make(face)
			r.faceWeak[cacheKey] = wp
			r.pinFaceLocked(face)
			addCleanup = true
			cleanupWP = wp
		} else {
			evictResolverMap(r.faceCache, maxResolverFaceEntries)
			r.faceCache[cacheKey] = face
		}
	}
	r.mu.Unlock()
	if addCleanup {
		runtime.AddCleanup(face, cleanupFaceWeak, weakFaceCacheCleanupArg{r: weak.Make(r), key: cacheKey, wp: cleanupWP})
	}
	return face
}
