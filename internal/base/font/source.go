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

package font

import (
	"encoding/binary"
	"io"
	"io/fs"
	"os"
	"path/filepath"
	"runtime"
	"strconv"
	"strings"
	"sync"
)

// nameReplacer 移除字体名称匹配时忽略的分隔符与括号
var nameReplacer = strings.NewReplacer(" ", "", "-", "", "_", "", ",", "", "(", "", ")", "", "（", "", "）", "", ".", "")

// indexedPathCache 缓存已按需解析的单个本地字体文件元数据，避免重复打开文件
var indexedPathCache sync.Map

// getSystemEntries 按需惰性构建全局只读系统字体元数据索引
var getSystemEntries = sync.OnceValue(func() []candidateEntry {
	if !CanLoadSystemFonts() {
		return nil
	}
	var entries []candidateEntry
	seen := make(map[string]bool)
	for _, dir := range systemFontDirs() {
		_ = filepath.WalkDir(dir, func(p string, d fs.DirEntry, err error) error {
			if err != nil || d.IsDir() || !isFontFileName(p) || seen[p] {
				return nil
			}
			seen[p] = true
			entries = append(entries, indexFilePathCached(p)...)
			return nil
		})
	}
	return entries
})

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
		keys:  []string{"courier", "couriernew", "couriernewps"},
		names: []string{"couriernew", "courier", "liberationmono", "nimbusmonops", "dejavusansmono", "consolas"},
		files: []string{"cour.ttf", "courbd.ttf", "couri.ttf", "courbi.ttf", "liberationmono*", "dejavusansmono*"},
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
		keys:  []string{"simsun", "nsimsun", "宋体", "新宋体", "stsong", "stsonglight", "adobesongstd", "songti", "fzss", "方正书宋", "书宋", "song"},
		names: []string{"simsun", "nsimsun", "宋体", "新宋体", "stsong", "songtisc", "notoserifcjksc", "sourcehanserifsc", "arplumingcn"},
		files: []string{"simsun.ttc", "simsun.ttf", "stsong.ttf", "notoserifcjk*"},
	},
	{
		keys:  []string{"simhei", "黑体", "stheiti", "heiti", "adobeheitistd", "fzht", "方正黑体"},
		names: []string{"simhei", "黑体", "stheiti", "heitisc", "microsoftyahei", "pingfangsc", "notosanscjksc", "wenquanyizenhei"},
		files: []string{"simhei.ttf", "stxihei.ttf", "msyh.ttc", "notosanscjk*"},
	},
	{
		keys:  []string{"kaiti", "simkai", "楷体", "stkaiti", "adobekaitistd", "fzkt", "方正楷体"},
		names: []string{"kaiti", "simkai", "楷体", "stkaiti", "kaitisc", "arplukaicn"},
		files: []string{"simkai.ttf", "kaiti.ttf", "stkaiti.ttf"},
	},
	{
		keys:  []string{"fangsong", "simfang", "仿宋", "stfangsong", "adobefangsongstd", "fzfs", "方正仿宋"},
		names: []string{"fangsong", "simfang", "仿宋", "stfangsong", "fangsonggb2312"},
		files: []string{"simfang.ttf", "fangsong.ttf", "stfangso.ttf"},
	},
	{
		keys:  []string{"microsoftyahei", "微软雅黑", "yahei", "msyh"},
		names: []string{"microsoftyahei", "微软雅黑", "pingfangsc", "notosanscjksc", "simhei"},
		files: []string{"msyh.ttc", "msyhbd.ttc", "msyh.ttf"},
	},
	{
		keys:  []string{"小标宋", "方正小标宋", "xiaobiaosong", "fzxiaobiaosong", "fzxbs"},
		names: []string{"fzxiaobiaosongb05s", "fzxiaobiaosongb05", "方正小标宋简体", "小标宋体", "simsun", "stsong"},
		files: []string{"fzxbsjw.ttf", "fzxbs*", "simsun.ttc"},
	},
	{
		keys:  []string{"dengxian", "等线"},
		names: []string{"dengxian", "等线", "microsoftyahei", "simhei"},
		files: []string{"deng.ttf", "dengb.ttf", "dengl.ttf"},
	},
	{
		keys:  []string{"calibri", "aptos"},
		names: []string{"calibri", "aptos", "carlito", "arial", "liberationsans"},
		files: []string{"calibri.ttf", "calibrib.ttf", "carlito*"},
	},
	{
		keys:  []string{"cambria"},
		names: []string{"cambria", "caladea", "timesnewroman", "liberationserif"},
		files: []string{"cambria.ttc", "cambriab.ttf", "caladea*"},
	},
	{
		keys:  []string{"msung", "msunglight", "mingliu", "pmingliu", "细明体", "新细明体"},
		names: []string{"mingliu", "pmingliu", "simsun", "notoserifcjktc"},
		files: []string{"mingliu.ttc", "simsun.ttc"},
	},
	{
		keys:  []string{"segoeui", "roboto", "opensans", "lato", "inter", "notosans", "tahoma", "verdana", "trebuchetms"},
		names: []string{"segoeui", "calibri", "arial", "liberationsans", "dejavusans", "notosans"},
		files: []string{"segoeui.ttf", "segoeuib.ttf", "calibri.ttf", "arial.ttf", "liberationsans*", "dejavusans*"},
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
		keys:  []string{"nirmalaui", "mangal", "kokila", "aparajita", "devanagari", "notosansdevanagari"},
		names: []string{"nirmalaui", "mangal", "kokila", "notosansdevanagari", "kohinoordevanagari", "dejavusans"},
		files: []string{"nirmala.ttf", "mangal.ttf", "kokila.ttf", "notosansdevanagari*"},
	},
}

// 按脚本与字形风格划分的系统字体回退池
var (
	sansLatinFallbackPool  = []string{"Calibri", "Arial", "Segoe UI", "Helvetica", "Liberation Sans", "DejaVu Sans", "Noto Sans"}
	serifLatinFallbackPool = []string{"Times New Roman", "Cambria", "Georgia", "Liberation Serif", "DejaVu Serif", "Noto Serif"}
	monoLatinFallbackPool  = []string{"Consolas", "Courier New", "Liberation Mono", "DejaVu Sans Mono", "Menlo"}
	cjkFallbackPool        = []string{"Microsoft YaHei", "DengXian", "SimSun", "PingFang SC", "Noto Sans CJK SC", "Noto Serif CJK SC", "SimHei"}
	emojiFallbackPool      = []string{"Segoe UI Emoji", "Noto Color Emoji", "Apple Color Emoji", "Segoe UI Symbol"}
	arabicFallbackPool     = []string{"Segoe UI", "Tahoma", "Arial", "Traditional Arabic", "Simplified Arabic", "Noto Naskh Arabic", "Noto Sans Arabic", "DejaVu Sans"}
	hebrewFallbackPool     = []string{"Segoe UI", "Arial", "David", "Tahoma", "Times New Roman", "Noto Sans Hebrew", "DejaVu Sans"}
	thaiFallbackPool       = []string{"Leelawadee UI", "Tahoma", "Cordia New", "Angsana New", "Noto Sans Thai", "Thonburi", "DejaVu Sans"}
	devanagariFallbackPool = []string{"Nirmala UI", "Mangal", "Kokila", "Noto Sans Devanagari", "Kohinoor Devanagari", "DejaVu Sans"}
)

// systemFontRef 保存由系统注册表构建的轻量字体路径索引，不提前打开字体文件
type systemFontRef struct {
	path      string
	baseLower string
	normNames []string
	baseNames []string
}

// Query 描述字体查找条件
type Query struct {
	Name   string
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

// Resolver 提供并发安全的外部目录、fs.FS、回调与系统字体三级查找及缓存
type Resolver struct {
	opts       Options
	extOnce    sync.Once
	extEntries []candidateEntry
	mu         sync.RWMutex
	faceCache  map[string]*Face
	queryCache map[Query]*Face
	scriptFB   map[string]*Face
	fallback   *Face
	fbChecked  bool
}

// NewResolver 构造字体解析器
// 入参: opts 字体查找策略配置
// 返回: *Resolver 并发安全的字体解析器实例
func NewResolver(opts Options) *Resolver {
	return &Resolver{
		opts:       opts,
		faceCache:  make(map[string]*Face),
		queryCache: make(map[Query]*Face),
		scriptFB:   make(map[string]*Face),
	}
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

// ParseStyleFromName 从字体名中推断粗体与斜体标志
// 入参: name 字体名称
// 返回: bool 是否为粗体, bool 是否为斜体
func ParseStyleFromName(name string) (bold, italic bool) {
	lower := strings.ToLower(StripSubsetPrefix(name))
	if strings.Contains(lower, "bold") || strings.Contains(lower, "black") || strings.Contains(lower, "heavy") || strings.Contains(lower, "semibold") || strings.Contains(lower, "demibold") {
		bold = true
	}
	if strings.Contains(lower, "italic") || strings.Contains(lower, "oblique") || strings.Contains(lower, "slanted") {
		italic = true
	}
	return bold, italic
}

// indexFilePathCached 返回缓存的单个字体文件元数据列表，首次访问时按需解析
// 入参: p 本地字体文件路径
// 返回: []candidateEntry 字体文件内全部字体面候选条目列表
func indexFilePathCached(p string) []candidateEntry {
	if cached, ok := indexedPathCache.Load(p); ok {
		return cached.([]candidateEntry)
	}
	entries := indexFilePath(p)
	actual, _ := indexedPathCache.LoadOrStore(p, entries)
	return actual.([]candidateEntry)
}

// resolveSystemOnDemand 在支持注册表索引的平台上按需定位并仅打开命中的少量字体文件
// 入参: q 字体查询条件
// 返回: candidateEntry 最佳匹配字体候选条目, bool 是否匹配成功
func resolveSystemOnDemand(q Query) (candidateEntry, bool) {
	refs := getSystemFontRefs()
	if len(refs) == 0 || q.Name == "" {
		return candidateEntry{}, false
	}
	norm := normalizeFontName(q.Name)
	baseNorm := stripStyleSuffixes(norm)
	aliases, aliasFiles := expandAliases(norm, baseNorm)
	var matched []candidateEntry
	for _, ref := range refs {
		hit := false
		for _, n := range ref.normNames {
			if n == norm || n == baseNorm || aliases[n] {
				hit = true
				break
			}
		}
		if !hit {
			for _, bn := range ref.baseNames {
				if (bn == baseNorm && baseNorm != "") || aliases[bn] {
					hit = true
					break
				}
			}
		}
		if !hit && len(aliasFiles) > 0 {
			for _, f := range aliasFiles {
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
	return matchBestCandidate(matched, q)
}

// systemFontDirs 返回当前操作系统的标准系统字体目录列表
// 返回: []string 系统字体目录路径列表
func systemFontDirs() []string {
	home, _ := os.UserHomeDir()
	switch runtime.GOOS {
	case "windows":
		win := os.Getenv("WINDIR")
		if win == "" {
			win = `C:\Windows`
		}
		dirs := []string{filepath.Join(win, "Fonts")}
		if local := os.Getenv("LOCALAPPDATA"); local != "" {
			dirs = append(dirs, filepath.Join(local, "Microsoft", "Windows", "Fonts"))
		}
		return dirs
	case "darwin":
		return []string{"/System/Library/Fonts", "/Library/Fonts", filepath.Join(home, "Library", "Fonts")}
	case "android":
		return []string{"/product/fonts", "/system/fonts"}
	case "linux":
		dirs := []string{"/usr/share/fonts", "/usr/local/share/fonts", filepath.Join(home, ".fonts")}
		data := os.Getenv("XDG_DATA_HOME")
		if data == "" {
			data = filepath.Join(home, ".local", "share")
		}
		dirs = append(dirs, filepath.Join(data, "fonts"))
		for _, dir := range filepath.SplitList(os.Getenv("XDG_DATA_DIRS")) {
			if dir != "" {
				dirs = append(dirs, filepath.Join(dir, "fonts"))
			}
		}
		return dirs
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
		return []candidateEntry{makeCandidate(p, nil, FaceInfo{Index: 0, Family: strings.TrimSuffix(filepath.Base(p), filepath.Ext(p))})}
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
		c := makeCandidate(p, fsys, FaceInfo{Index: 0, Family: strings.TrimSuffix(filepath.Base(p), filepath.Ext(p))})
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
		count := int(binary.BigEndian.Uint32(hdr[8:12]))
		if count <= 0 || count > 256 || int64(12+count*4) > size {
			return nil, io.ErrUnexpectedEOF
		}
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
		if numTables <= 0 || numTables > 512 || off+12+int64(numTables*16) > size {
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
			if tOff < 0 || tLen <= 0 || tLen > 2<<20 || tOff+tLen > size {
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

// normalizeFontName 将字体名规范化为小写无分隔符字符串
// 入参: name 原始字体名称
// 返回: string 规范化字体名称
func normalizeFontName(name string) string {
	return strings.ToLower(nameReplacer.Replace(strings.TrimSpace(name)))
}

// stripStyleSuffixes 剥离常见粗斜体后缀以便按族名匹配
// 入参: norm 规范化后的字体名称
// 返回: string 去除样式后缀后的基础族名
func stripStyleSuffixes(norm string) string {
	for _, suf := range []string{"bolditalic", "boldoblique", "semibolditalic", "regular", "normal", "roman", "medium", "book", "light", "semibold", "demibold", "extrabold", "bold", "italic", "oblique", "mt", "psmt", "std", "pro", "lt"} {
		if strings.HasSuffix(norm, suf) && len(norm) > len(suf)+1 {
			norm = strings.TrimSuffix(norm, suf)
		}
	}
	return norm
}

// matchBestCandidate 按精确名称、规则别名与样式得分从候选中挑选最佳字体面
// 入参: entries 候选字体条目列表, q 字体查询条件
// 返回: candidateEntry 得分最高的字体候选条目, bool 是否命中有效候选
func matchBestCandidate(entries []candidateEntry, q Query) (candidateEntry, bool) {
	if len(entries) == 0 || q.Name == "" {
		return candidateEntry{}, false
	}
	norm := normalizeFontName(q.Name)
	baseNorm := stripStyleSuffixes(norm)
	aliases, aliasFiles := expandAliases(norm, baseNorm)
	type scored struct {
		entry candidateEntry
		score int
	}
	var best scored
	for _, e := range entries {
		sc := 0
		for _, n := range e.normNames {
			if n == norm {
				sc = 100
				break
			}
			if n == baseNorm {
				sc = max(sc, 90)
			} else if aliases[n] {
				sc = max(sc, 80)
			}
		}
		if sc < 75 {
			for _, bn := range e.baseNames {
				if bn == baseNorm && baseNorm != "" {
					sc = max(sc, 75)
				} else if aliases[bn] {
					sc = max(sc, 70)
				}
			}
		}
		if sc == 0 && len(aliasFiles) > 0 {
			for _, f := range aliasFiles {
				if e.baseLower == f || (strings.HasSuffix(f, "*") && strings.HasPrefix(e.baseLower, strings.TrimSuffix(f, "*"))) {
					sc = 65
					break
				}
			}
		}
		if sc == 0 {
			continue
		}
		if e.info.Bold == q.Bold {
			sc += 8
		}
		if e.info.Italic == q.Italic {
			sc += 6
		}
		if sc > best.score {
			best = scored{entry: e, score: sc}
		}
	}
	if best.score == 0 {
		return candidateEntry{}, false
	}
	return best.entry, true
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
	for _, k := range []string{"devanagari", "mangal", "nirmala", "kokila", "aparajita", "utsaah", "kohinoor"} {
		if strings.Contains(norm, k) {
			return "devanagari"
		}
	}
	for _, k := range []string{"simsun", "nsimsun", "simhei", "simkai", "simfang", "kaiti", "fangsong", "yahei", "msyh", "dengxian", "song", "heiti", "mingliu", "pingfang", "hiragino", "meiryo", "gothic", "mincho", "malgun", "gulim", "batang", "cjk", "sourcehan", "wenquanyi"} {
		if strings.Contains(norm, k) {
			return "cjk"
		}
	}
	for _, k := range []string{"mono", "courier", "consolas", "menlo", "monaco", "fixed", "firacode", "jetbrains"} {
		if strings.Contains(norm, k) {
			return "mono"
		}
	}
	for _, k := range []string{"serif", "times", "cambria", "georgia", "garamond", "palatino", "baskerville", "didot", "bodoni", "bookantiqua", "century", "constantia", "sylfaen", "roman"} {
		if !strings.Contains(norm, "sans") && strings.Contains(norm, k) {
			return "serif"
		}
	}
	return "sans"
}

// fallbackPoolForScript 返回指定脚本或风格类别对应的有序回退字族池
// 入参: script 脚本或风格类别名
// 返回: []string 有序回退字体族名称列表
func fallbackPoolForScript(script string) []string {
	switch strings.ToLower(strings.TrimSpace(script)) {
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
	case "devanagari":
		return devanagariFallbackPool
	default:
		return sansLatinFallbackPool
	}
}

// Resolve 按外部回调、外部目录/fs.FS与系统字体顺序解析字体面
// 入参: q 字体查询条件
// 返回: *Face 命中的只读字体面，未命中返回nil
func (r *Resolver) Resolve(q Query) *Face {
	q.Name = StripSubsetPrefix(strings.TrimSpace(q.Name))
	inferredBold, inferredItalic := ParseStyleFromName(q.Name)
	q.Bold = q.Bold || inferredBold
	q.Italic = q.Italic || inferredItalic
	r.mu.RLock()
	if face, ok := r.queryCache[q]; ok {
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
		r.extOnce.Do(r.buildExternalIndex)
		if entry, ok := matchBestCandidate(r.extEntries, q); ok {
			face = r.loadCandidate(entry)
		}
	}
	if face == nil && !r.opts.DisableSystem && CanLoadSystemFonts() {
		if entry, ok := resolveSystemOnDemand(q); ok {
			face = r.loadCandidate(entry)
		} else if entry, ok := matchBestCandidate(getSystemEntries(), q); ok {
			face = r.loadCandidate(entry)
		}
	}
	r.mu.Lock()
	r.queryCache[q] = face
	r.mu.Unlock()
	return face
}

// Fallback 返回当前可用来源中的通用无衬线西文优先兜底字体面
// 返回: *Face 通用兜底字体面，无可用字体返回nil
func (r *Resolver) Fallback() *Face {
	r.mu.RLock()
	if r.fbChecked {
		f := r.fallback
		r.mu.RUnlock()
		return f
	}
	r.mu.RUnlock()
	picked := r.resolveFromPool(sansLatinFallbackPool, false, false)
	if picked == nil {
		picked = r.resolveFromPool(cjkFallbackPool, false, false)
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
	r.fallback = picked
	r.fbChecked = true
	r.mu.Unlock()
	return picked
}

// FallbackForQuery 按请求字体名风格与脚本类别返回匹配的兜底字体面，避免未知无衬线西文误回退到宋体
// 入参: q 字体查询条件
// 返回: *Face 匹配的兜底字体面，无可用字体返回nil
func (r *Resolver) FallbackForQuery(q Query) *Face {
	script := fallbackScriptForFontName(q.Name)
	return r.FallbackForScript(script, q.Bold, q.Italic)
}

// FallbackForScript 按脚本或风格类别(sans/serif/mono/cjk/emoji/arabic/hebrew/thai/devanagari)返回兜底字体面
// 入参: script 脚本或风格类别名, bold 是否优先粗体, italic 是否优先斜体
// 返回: *Face 匹配的兜底字体面，无可用字体返回nil
func (r *Resolver) FallbackForScript(script string, bold, italic bool) *Face {
	key := strings.ToLower(strings.TrimSpace(script))
	if key == "" {
		key = "sans"
	}
	cacheKey := key
	if bold {
		cacheKey += ":b"
	}
	if italic {
		cacheKey += ":i"
	}
	r.mu.RLock()
	if f, ok := r.scriptFB[cacheKey]; ok {
		r.mu.RUnlock()
		return f
	}
	r.mu.RUnlock()
	pool := fallbackPoolForScript(key)
	picked := r.resolveFromPool(pool, bold, italic)
	if picked == nil && (bold || italic) {
		picked = r.resolveFromPool(pool, false, false)
	}
	if picked == nil && key != "sans" {
		picked = r.resolveFromPool(sansLatinFallbackPool, bold, italic)
	}
	if picked == nil {
		picked = r.Fallback()
	}
	r.mu.Lock()
	r.scriptFB[cacheKey] = picked
	r.mu.Unlock()
	return picked
}

// resolveFromPool 按优先级顺序尝试解析给定字体族列表中的首个可用字体面
// 入参: pool 有序候选字体族名称列表, bold 是否优先粗体, italic 是否优先斜体
// 返回: *Face 首个命中的字体面，均未命中返回nil
func (r *Resolver) resolveFromPool(pool []string, bold, italic bool) *Face {
	for _, name := range pool {
		if f := r.Resolve(Query{Name: name, Bold: bold, Italic: italic}); f != nil {
			return f
		}
	}
	return nil
}

// buildExternalIndex 扫描用户配置的外部字体目录与fs.FS建立轻量元数据索引
func (r *Resolver) buildExternalIndex() {
	seen := make(map[string]bool)
	for _, dir := range r.opts.Dirs {
		if dir == "" {
			continue
		}
		_ = filepath.WalkDir(dir, func(p string, d fs.DirEntry, err error) error {
			if err != nil || d.IsDir() || !isFontFileName(p) || seen[p] {
				return nil
			}
			seen[p] = true
			r.extEntries = append(r.extEntries, indexFilePath(p)...)
			return nil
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

// loadCandidate 加载并缓存命中候选对应的完整字体面
// 入参: entry 命中的候选字体条目
// 返回: *Face 解析后的只读字体面，加载或解析失败返回nil
func (r *Resolver) loadCandidate(entry candidateEntry) *Face {
	cacheKey := entry.path + "#" + strconv.Itoa(entry.faceIndex)
	if entry.fsys != nil {
		cacheKey = "fs:" + strconv.Itoa(entry.fsIndex) + ":" + cacheKey
	}
	r.mu.RLock()
	if face, ok := r.faceCache[cacheKey]; ok {
		r.mu.RUnlock()
		return face
	}
	r.mu.RUnlock()
	var data []byte
	var err error
	if entry.fsys != nil {
		data, err = fs.ReadFile(entry.fsys, entry.path)
	} else {
		data, err = os.ReadFile(entry.path)
	}
	if err != nil {
		return nil
	}
	face, err := Parse(data, entry.faceIndex)
	if err != nil {
		return nil
	}
	r.mu.Lock()
	r.faceCache[cacheKey] = face
	r.mu.Unlock()
	return face
}
