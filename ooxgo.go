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

// Package ooxgo 全功能、全平台、纯 Go 原生高性能 Office 引擎
package ooxgo

import (
	"bufio"
	"bytes"
	"context"
	"crypto"
	"crypto/x509"
	"errors"
	"fmt"
	"io"
	"math"
	"os"
	"regexp"
	"runtime"
	"sort"
	"strings"
	"sync"
	"time"
	"unicode"
	"weak"

	"github.com/xiaoqidun/gfxgo"
)

// FormatDOCX 等常量表示支持的OOXML顶层文档格式标识
const (
	// FormatDOCX 表示Word DOCX文档格式
	FormatDOCX = "docx"
	// FormatXLSX 表示Excel XLSX工作簿格式
	FormatXLSX = "xlsx"
	// FormatPPTX 表示PowerPoint PPTX演示文稿格式
	FormatPPTX = "pptx"
)

// RevisionModeFinal 等常量定义Word文档修订痕迹视图模式标准标识
const (
	// RevisionModeFinal 表示采用最终接受修订后的内容视图
	RevisionModeFinal = "final"
	// RevisionModeOriginal 表示回退至修订前的原始内容视图
	RevisionModeOriginal = "original"
	// RevisionModeAll 表示完整展示所有修订插入、删除与格式标记
	RevisionModeAll = "all"
	// RevisionModeSimple 表示展示简洁修订标记视图
	RevisionModeSimple = "simple"
	// RevisionModeNone 表示隐藏全部修订标记
	RevisionModeNone = "none"
)

// PageA4Width 等常量定义常用纸张与幻灯片标准尺寸（单位pt）
const (
	// PageA4Width 表示A4纵向页面标准宽度（磅）
	PageA4Width = 595.28
	// PageA4Height 表示A4纵向页面标准高度（磅）
	PageA4Height = 841.89
	// PageLetterWidth 表示Letter纵向页面标准宽度（磅）
	PageLetterWidth = 612.0
	// PageLetterHeight 表示Letter纵向页面标准高度（磅）
	PageLetterHeight = 792.0
	// Slide16x9Width 表示16:9宽屏幻灯片标准宽度（磅）
	Slide16x9Width = 960.0
	// Slide16x9Height 表示16:9宽屏幻灯片标准高度（磅）
	Slide16x9Height = 540.0
	// Slide4x3Width 表示4:3标准幻灯片宽度（磅）
	Slide4x3Width = 720.0
	// Slide4x3Height 表示4:3标准幻灯片高度（磅）
	Slide4x3Height = 540.0
)

// OpenReader内存转临时文件阈值、分块读取缓冲尺寸与流式输入安全上限常量
const (
	openReaderMemLimit             = 16 << 20
	openReaderChunkSize            = 32 * 1024
	openReaderMaxMemBytesDefault   = int64(256 << 20)
	openReaderMaxTotalBytesDefault = int64(2 << 30)
	readerSceneCacheCap            = 8
)

// 顶层预定义错误
var (
	// ErrOutOfRange 表示请求的页码、工作表或元素索引超出有效范围
	ErrOutOfRange = errors.New("index out of range")
	// ErrNotFound 表示请求的目标对象不存在
	ErrNotFound = errors.New("not found")
	// ErrPartNotFound 表示指定的OPC容器部件不存在
	ErrPartNotFound = errors.New("opc part not found")
	// ErrInvalidReference 表示单元格、区域或关系引用格式非法
	ErrInvalidReference = errors.New("invalid reference")
	// ErrNilArgument 表示传入的必要参数为nil
	ErrNilArgument = errors.New("nil argument")
	// ErrInvalidArgument 表示传入的参数取值非法
	ErrInvalidArgument = errors.New("invalid argument")
	// ErrLimitExceeded 表示容器条目数、解压字节数或内存缓冲超出安全上限
	ErrLimitExceeded = errors.New("resource limit exceeded")
)

// openReaderSpillLimit 等变量定义OpenReader溢盘阈值及内存与总读取安全上限
var (
	openReaderSpillLimit    int64 = openReaderMemLimit
	openReaderMaxMemBytes   int64 = openReaderMaxMemBytesDefault
	openReaderMaxTotalBytes int64 = openReaderMaxTotalBytesDefault
	openReaderBufWriterPool       = sync.Pool{
		New: func() any {
			return bufio.NewWriterSize(io.Discard, 64*1024)
		},
	}
)

// 编译期校验WordDocument、Workbook、Presentation与OPCPackage均实现io.WriterTo
var (
	_ io.WriterTo = (*WordDocument)(nil)
	_ io.WriterTo = (*Workbook)(nil)
	_ io.WriterTo = (*Presentation)(nil)
	_ io.WriterTo = (*OPCPackage)(nil)
)

// Diagnostic 表示OOXML解析、字体回退、布局或渲染过程中的非致命诊断信息
type Diagnostic struct {
	Stage   string
	Code    string
	Part    string
	Message string
}

// WarningFunc 定义接收非致命诊断信息的回调函数类型
type WarningFunc func(Diagnostic)

// EncryptionInfo 描述OOXML文档的MS-OFFCRYPTO加密元数据
// Mode为"agile"/"standard"/"rc4CryptoAPI"/"binaryRC4"，Chaining在流密码RC4模式下为空串
type EncryptionInfo struct {
	Mode                 string
	Cipher               string
	Chaining             string
	Hash                 string
	KeyBits              int
	SpinCount            int
	PasswordProtected    bool
	CertificateProtected bool
}

// ReaderOption 配置OOXML文档打开与解析参数
type ReaderOption func(*readerConfig)

// WriteOption 配置OOXML文档写出元数据与加密参数
type WriteOption func(*writeConfig)

// OPCRelationship 表示OPC容器部件或包级关系条目
type OPCRelationship struct {
	ID         string
	Type       string
	Target     string
	TargetMode string
}

// OPCPart 表示待写入或挂载至OPC容器的自定义部件
type OPCPart struct {
	Path        string
	ContentType string
	Data        []byte
}

// ExtractedImage 表示从OOXML文档OPC容器中提取的图像媒体资源与引用关系
type ExtractedImage struct {
	Path        string
	Format      string
	ContentType string
	Data        []byte
	Width       int
	Height      int
	UsedBy      []string
}

// ExtractedMedia 表示从OOXML文档OPC容器中提取的图像、音频、视频及嵌入媒体资源与引用关系
type ExtractedMedia struct {
	Path        string
	Name        string
	Kind        string
	Format      string
	ContentType string
	Data        []byte
	Width       int
	Height      int
	UsedBy      []string
}

// ExtractedTable 表示从OOXML文档中提取的结构化表格数据
type ExtractedTable struct {
	Location    string
	SheetOrPage string
	Headers     []string
	Rows        [][]string
}

// EmbeddedObject 表示从OOXML文档OPC容器中提取的嵌入OLE对象或嵌入文档包
type EmbeddedObject struct {
	PartPath    string
	Name        string
	ContentType string
	SourcePart  string
	RelID       string
	Data        []byte
}

// DocumentOverview 表示免全量DOM解析快速探测到的OOXML文档宏观安全与结构元数据
type DocumentOverview struct {
	Format             string
	Variant            string
	Encrypted          bool
	Encryption         *EncryptionInfo
	HasMacros          bool
	HasSignatures      bool
	SignaturePartCount int
	HasComments        bool
	HasBookmarks       bool
	HasDefinedNames    bool
	HasNotes           bool
	HasEmbeddedFonts   bool
	HasEmbeddings      bool
	ExternalLinks      []string
	PartCount          int
}

// SearchOptions 配置跨格式全文搜索的大小写敏感、全词、正则、页码范围与最大命中数
// StartPage与EndPage为0基页码半开区间[StartPage,EndPage)，EndPage<=0表示搜索至末页
type SearchOptions struct {
	CaseSensitive bool
	WholeWord     bool
	Regexp        bool
	StartPage     int
	EndPage       int
	MaxMatches    int
}

// SearchMatch 表示跨格式全文搜索的单个命中结果及在0基页码上的精确高亮矩形集合
type SearchMatch struct {
	Page       int
	Text       string
	Rects      []gfxgo.Rect
	MatchIndex int
}

// StructuredBlock 统一描述跨DOCX/XLSX/PPTX文档的结构化语义内容块
// Type取值为"heading"/"paragraph"/"list"/"table"/"math"/"comment"/"header"/"footer"/"footnote"/"endnote"/"chart"/"smartart"/"notes"/"pivot"/"image"
// Page、Location与Level均为1基语义（0表示不适用或无层级）；表格块Headers存放表头行，Rows存放不含表头的数据行且RowSpans/ColSpans与Rows逐行对齐
type StructuredBlock struct {
	Type     string
	Text     string
	Level    int
	Location string
	Page     int
	Hidden   bool
	LinkURI  string
	Formula  string
	Author   string
	Date     string
	Headers  []string
	Rows     [][]string
	RowSpans [][]int
	ColSpans [][]int
	MathXML  string
	ListItem string
}

// sceneSearchSpan 保存单个SceneText变换至页坐标后的逐字符序列与字形矩形
type sceneSearchSpan struct {
	runes    []rune
	rects    []gfxgo.Rect
	bounds   gfxgo.Rect
	fontSize float64
	isVert   bool
	tableID  string
	tableRow int
	tableCol int
	order    int
}

// sceneSearchLine 保存同一视觉行拼接后的连续字符与逐字符页内高亮矩形
type sceneSearchLine struct {
	runes  []rune
	rects  []gfxgo.Rect
	isVert bool
}

// extraOPCRel 保存通过WriteOption挂载的自定义关系来源与条目
type extraOPCRel struct {
	sourcePart string
	rel        OPCRelationship
}

// extraOPCContentType 保存通过WriteOption挂载的扩展名默认内容类型
type extraOPCContentType struct {
	ext         string
	contentType string
}

// ContainerLimits 配置OPC容器、嵌套深度与流式输入读取的安全上限，零值使用默认防崩溃安全值，负值表示不限
// MaxEntries限制容器最大条目总数，MaxPartBytes/MaxTotalBytes/MaxStreamPartBytes/MaxRelsBytes分别限制单部件、整包累计、流式单部件与关系部件解压字节上限，MaxReaderMemoryBytes与MaxReaderTotalBytes限制OpenReader流式打开的内存暂存与总输入上限，MaxDepth限制XML、MCE与递归结构最大嵌套深度
type ContainerLimits struct {
	MaxEntries           int
	MaxPartBytes         int64
	MaxTotalBytes        int64
	MaxStreamPartBytes   int64
	MaxRelsBytes         int64
	MaxReaderMemoryBytes int64
	MaxReaderTotalBytes  int64
	MaxDepth             int
}

// readerConfig 保存打开OOXML阅读器时的内部配置项
type readerConfig struct {
	password             []byte
	fontOpts             FontOptions
	fontCache            *FontCache
	warning              WarningFunc
	sharedFonts          *fontCatalog
	strict               bool
	skipIntegrity        bool
	skipHiddenSlides     bool
	includeNotesPages    bool
	decryptionKey        crypto.Decrypter
	excelFitToWidth      int
	excelAutoLandscape   bool
	excelShowGridLines   *bool
	excelEvalFilter      bool
	excelLayoutMode      SheetLayoutMode
	excelMaxPageHeightPt float64
	sourceFileName       string
	sheetFilter          []string
	revisionMode         string
	showComments         *bool
	limits               ContainerLimits
	tempDir              string
	disableTempFiles     bool
	sceneOutlineMode     SceneOutlineMode
	evalFormulasOnOpen   bool
	zeroCopyReadOnly     bool
	layoutWorkers        int
	maxPages             int
}

// writeConfig 保存写出OOXML文档时的内部配置项
type writeConfig struct {
	encrypted             bool
	encryption            EncryptionOptions
	signatures            []DigitalSignatureOptions
	hasProps              bool
	props                 DocumentProperties
	extraParts            []OPCPart
	extraRels             []extraOPCRel
	extraContentTypes     []extraOPCContentType
	customXMLParts        []CustomXMLPart
	preserveOriginalSet   bool
	preserveOriginal      bool
	postProcessOutputOnly bool
	hasCompressionLevel   bool
	compressionLevel      int
	documentVariant       string
	vbaProject            []byte
	stripMacros           bool
	stripPrinterSettings  bool
	stripExternalLinks    bool
	hasThumbnail          bool
	thumbnailData         []byte
	thumbnailFormat       string
	strictConformance     bool
	deterministic         bool
	deterministicModTime  time.Time
	tempDir               string
	disableTempFiles      bool
	maxMemoryBytes        int64
	sensitivityLabels     []SensitivityLabel
	warning               WarningFunc
}

// PageInfo 描述单个逻辑渲染页与底层物理幻灯片、备注页、工作表或Word节的精确对应关系
type PageInfo struct {
	PageIndex      int
	Width          float64
	Height         float64
	SlideIndex     int
	IsNotes        bool
	Hidden         bool
	HasNotes       bool
	PartPath       string
	NotesPartPath  string
	SheetIndex     int
	SheetName      string
	SheetPageIndex int
	SheetPageCount int
	SectionIndex   int
}

// SheetPageRange 描述单个Excel工作表在逻辑分页视图中的精确页码区间与部件路径
type SheetPageRange struct {
	SheetIndex int
	SheetName  string
	PartPath   string
	StartPage  int
	PageCount  int
	Hidden     bool
	VeryHidden bool
}

// documentProvider 定义DOCX/XLSX/PPTX具体文档引擎与顶层Reader解耦的内部接口
type documentProvider interface {
	pageCount(ctx context.Context, fonts *fontCatalog) (int, error)
	pageSize(ctx context.Context, index int, fonts *fontCatalog) (float64, float64, error)
	pageScene(ctx context.Context, index int, fonts *fontCatalog) (*PageScene, error)
	extractText(ctx context.Context) (string, error)
	outlines(ctx context.Context) ([]OutlineItem, error)
	close() error
}

// pagesInfoProvider 定义可选的逻辑渲染页与底层物理结构映射查询内部接口
type pagesInfoProvider interface {
	pagesInfo(ctx context.Context, fonts *fontCatalog) ([]PageInfo, error)
}

// sheetPageRangesProvider 定义可选的Excel工作表逻辑分页区间查询内部接口
type sheetPageRangesProvider interface {
	sheetPageRanges(ctx context.Context, fonts *fontCatalog) ([]SheetPageRange, error)
}

// tableExtractor 定义可选的文档结构化表格提取内部接口
type tableExtractor interface {
	extractTables(ctx context.Context) ([]ExtractedTable, error)
}

// Reader 表示已打开的统一OOXML文档只读阅读器（支持DOCX/XLSX/PPTX与透明解密）
type Reader struct {
	pkg              *opcPackage
	format           string
	encrypted        bool
	encInfo          *EncryptionInfo
	fontOpts         FontOptions
	fontCache        *FontCache
	warning          WarningFunc
	fonts            *fontCatalog
	provider         documentProvider
	decCloser        io.Closer
	file             *os.File
	tempPath         string
	sceneOutlineMode SceneOutlineMode
	zeroCopyReadOnly bool
	sceneCacheMu     sync.Mutex
	sceneCache       []readerSceneCacheEntry
	sceneFlights     map[int]*readerSceneFlight
	mu               sync.Mutex
	closed           bool
	activeReads      int
	closeWait        chan struct{}
	closeDone        chan struct{}
}

// readerPartReadCloser 包装Reader.OpenPart返回的部件解压流并在关闭时幂等释放Reader读引用计数
type readerPartReadCloser struct {
	rc      io.ReadCloser
	reader  *Reader
	relOnce sync.Once
}

// readerSceneCacheEntry 表示Reader页面场景有界LRU缓存中的单页条目
type readerSceneCacheEntry struct {
	index int
	scene *PageScene
}

// readerSceneFlight 表示Reader单页场景并发构建的并发去重同步状态
type readerSceneFlight struct {
	done  chan struct{}
	scene *PageScene
	err   error
}

// WithPassword 配置打开受MS-OFFCRYPTO加密保护文档的口令
// 入参: pw 解密口令字节切片
// 返回: ReaderOption 阅读器配置项
func WithPassword(pw []byte) ReaderOption {
	sealed := newSealedSecret(pw)
	return func(c *readerConfig) {
		clear(c.password)
		c.password = sealed.reveal()
	}
}

// WithFonts 配置完整外部字体目录、fs.FS、回调与系统字体开关
// 入参: opts 外部字体查找配置
// 返回: ReaderOption 阅读器配置项
func WithFonts(opts FontOptions) ReaderOption {
	cp := cloneFontOptions(opts)
	return func(c *readerConfig) {
		c.fontOpts = cp
	}
}

// WithFontCache 配置跨多次文档打开与渲染共享复用的外部字体缓存句柄
// 入参: cache 并发安全的共享字体缓存句柄
// 返回: ReaderOption 阅读器配置项
func WithFontCache(cache *FontCache) ReaderOption {
	return func(c *readerConfig) {
		c.fontCache = cache
	}
}

// WithWarning 配置解析、字体回退与布局过程中的非致命诊断回调函数
// 入参: fn 非致命诊断回调函数
// 返回: ReaderOption 阅读器配置项
func WithWarning(fn WarningFunc) ReaderOption {
	return func(c *readerConfig) {
		c.warning = fn
	}
}

// WithStrictValidation 配置是否启用严格OOXML解析校验模式
// 入参: strict 是否启用严格校验模式
// 返回: ReaderOption 阅读器配置项
func WithStrictValidation(strict bool) ReaderOption {
	return func(c *readerConfig) {
		c.strict = strict
	}
}

// WithSkipIntegrityCheck 配置打开加密文档时是否跳过初始全盘HMAC完整性扫描
// 入参: skip 是否跳过完整性校验
// 返回: ReaderOption 阅读器配置项
func WithSkipIntegrityCheck(skip bool) ReaderOption {
	return func(c *readerConfig) {
		c.skipIntegrity = skip
	}
}

// WithSkipHiddenSlides 配置打开演示文稿时是否跳过隐藏幻灯片
// 入参: skip 是否跳过隐藏幻灯片
// 返回: ReaderOption 阅读器配置项
func WithSkipHiddenSlides(skip bool) ReaderOption {
	return func(c *readerConfig) {
		c.skipHiddenSlides = skip
	}
}

// WithIncludeNotesPages 配置打开演示文稿时是否将演讲者备注页纳入统一分页序列
// 入参: include 是否包含演讲者备注页
// 返回: ReaderOption 阅读器配置项
func WithIncludeNotesPages(include bool) ReaderOption {
	return func(c *readerConfig) {
		c.includeNotesPages = include
	}
}

// WithDecryptionKey 配置打开X.509证书加密文档时使用的私钥解密器
// 入参: key 实现crypto.Decrypter的私钥解密器
// 返回: ReaderOption 阅读器配置项
func WithDecryptionKey(key crypto.Decrypter) ReaderOption {
	return func(c *readerConfig) {
		c.decryptionKey = key
	}
}

// WithSheetFitToWidth 配置电子表格分页渲染时按列自适应缩放的页宽页数
// 入参: cols 横向缩放目标页数
// 返回: ReaderOption 阅读器配置项
func WithSheetFitToWidth(cols int) ReaderOption {
	return func(c *readerConfig) {
		c.excelFitToWidth = cols
	}
}

// WithSheetAutoLandscape 配置电子表格分页渲染时是否根据宽表自动切换横向页面
// 入参: enable 是否启用自动横向切换
// 返回: ReaderOption 阅读器配置项
func WithSheetAutoLandscape(enable bool) ReaderOption {
	return func(c *readerConfig) {
		c.excelAutoLandscape = enable
	}
}

// WithSheetShowGridLines 配置电子表格分页渲染时是否强制显示或隐藏网格线
// 入参: show 是否显示网格线
// 返回: ReaderOption 阅读器配置项
func WithSheetShowGridLines(show bool) ReaderOption {
	return func(c *readerConfig) {
		v := show
		c.excelShowGridLines = &v
	}
}

// WithSheetEvaluateAutoFilter 配置电子表格分页渲染时是否按自动筛选条件实时隐藏不匹配行
// 入参: enable 是否启用运行时自动筛选求值
// 返回: ReaderOption 阅读器配置项
func WithSheetEvaluateAutoFilter(enable bool) ReaderOption {
	return func(c *readerConfig) {
		c.excelEvalFilter = enable
	}
}

// WithSheetLayoutMode 配置电子表格渲染成页的布局模式
// 入参: mode 工作表布局模式（SheetLayoutPaged或SheetLayoutSheet）
// 返回: ReaderOption 阅读器配置项
func WithSheetLayoutMode(mode SheetLayoutMode) ReaderOption {
	return func(c *readerConfig) {
		c.excelLayoutMode = mode
	}
}

// WithSheetMaxPageHeight 配置工作表整表模式（SheetLayoutSheet）的纵向续页高度上限（单位pt；0采用ISO 32000-1标准14400pt，负值表示整表单页不竖向切页）
// 入参: pt 纵向续页高度上限（磅）
// 返回: ReaderOption 阅读器配置项
func WithSheetMaxPageHeight(pt float64) ReaderOption {
	return func(c *readerConfig) {
		c.excelMaxPageHeightPt = pt
	}
}

// WithSourceFileName 配置源文档文件名或路径（用于电子表格页眉页脚&F/&Z等文件名域）
// 入参: name 源文件名或路径
// 返回: ReaderOption 阅读器配置项
func WithSourceFileName(name string) ReaderOption {
	return func(c *readerConfig) {
		c.sourceFileName = name
	}
}

// WithSheetFilter 配置打开Excel工作簿时仅保留解析与渲染的指定工作表名称列表
// 入参: names 目标工作表名称列表
// 返回: ReaderOption 阅读器配置项
func WithSheetFilter(names ...string) ReaderOption {
	cloned := append([]string(nil), names...)
	return func(c *readerConfig) {
		c.sheetFilter = append([]string(nil), cloned...)
	}
}

// WithSheetEvaluateFormulasOnOpen 配置Excel工作簿解析与渲染时是否强制重算全部公式（默认false直接读取缓存值，文件显式声明fullCalcOnLoad="1"时按标准自动重算，为true时不阻塞Open阶段而在工作簿解析或渲染时统一强制重算）
// 入参: enable 是否强制重算全部公式
// 返回: ReaderOption 阅读器配置项
func WithSheetEvaluateFormulasOnOpen(enable bool) ReaderOption {
	return func(c *readerConfig) {
		c.evalFormulasOnOpen = enable
	}
}

// WithRevisionMode 配置打开Word文档时的修订痕迹视图模式（如final/original/all）
// 入参: mode 修订视图模式名称
// 返回: ReaderOption 阅读器配置项
func WithRevisionMode(mode string) ReaderOption {
	return func(c *readerConfig) {
		c.revisionMode = mode
	}
}

// WithShowComments 配置打开文档时是否渲染批注标记与批注气泡
// 入参: show 是否显示批注
// 返回: ReaderOption 阅读器配置项
func WithShowComments(show bool) ReaderOption {
	return func(c *readerConfig) {
		v := show
		c.showComments = &v
	}
}

// WithContainerLimits 配置打开OOXML文档时的OPC容器、嵌套深度与流式输入安全上限（零值使用默认安全值，负值表示不限）
// 入参: limits 容器、嵌套深度与流式读取限额配置
// 返回: ReaderOption 阅读器配置项
func WithContainerLimits(limits ContainerLimits) ReaderOption {
	return func(c *readerConfig) {
		c.limits = limits
	}
}

// WithReaderTempDir 配置流式打开OOXML文档溢盘时使用的临时文件目录
// 入参: dir 临时文件目录路径
// 返回: ReaderOption 阅读器配置项
func WithReaderTempDir(dir string) ReaderOption {
	return func(c *readerConfig) {
		c.tempDir = dir
	}
}

// WithReaderDisableTempFiles 配置流式打开OOXML文档时禁止创建磁盘临时文件并受控使用内存缓冲
// 返回: ReaderOption 阅读器配置项
func WithReaderDisableTempFiles() ReaderOption {
	return func(c *readerConfig) {
		c.disableTempFiles = true
	}
}

// WithSceneOutlineMode 配置PageScene与ViewPageScene中字形1-EM矢量轮廓与预解码位图的生成模式
// 入参: mode 轮廓生成模式（SceneOutlineAuto/SceneOutlineSkip/SceneOutlineAlways）
// 返回: ReaderOption 阅读器配置项
func WithSceneOutlineMode(mode SceneOutlineMode) ReaderOption {
	return func(c *readerConfig) {
		c.sceneOutlineMode = mode
	}
}

// WithZeroCopyReadOnly 配置是否启用只读零拷贝模式，启用后PageScene()、Workbook()与Word()均进入只读零拷贝模式，调用方不得修改返回对象且不适用于编辑写回
// 入参: enable 是否启用只读零拷贝模式
// 返回: ReaderOption 阅读器配置项
func WithZeroCopyReadOnly(enable bool) ReaderOption {
	return func(c *readerConfig) {
		c.zeroCopyReadOnly = enable
	}
}

// WithLayoutWorkers 配置分页与多页布局并行度（<=0表示按需自动并行）
// 入参: workers 并行工作协程数
// 返回: ReaderOption 阅读器配置项
func WithLayoutWorkers(workers int) ReaderOption {
	return func(c *readerConfig) {
		c.layoutWorkers = workers
	}
}

// WithMaxPages 配置分页引擎最大排布页数上限（>0时排满指定页数即提前终止）
// 入参: maxPages 最大排布页数
// 返回: ReaderOption 阅读器配置项
func WithMaxPages(maxPages int) ReaderOption {
	return func(c *readerConfig) {
		c.maxPages = maxPages
	}
}

// WithEncryption 配置写出OOXML文档时启用的MS-OFFCRYPTO加密参数
// 入参: opts 加密写出参数配置
// 返回: WriteOption 写出配置项
func WithEncryption(opts EncryptionOptions) WriteOption {
	var certs []*x509.Certificate
	if len(opts.Certificates) > 0 {
		certs = append([]*x509.Certificate(nil), opts.Certificates...)
	}
	sealed := newSealedSecret(opts.Password)
	cp := EncryptionOptions{
		Certificates: certs,
		SpinCount:    opts.SpinCount,
		Mode:         opts.Mode,
		Cipher:       opts.Cipher,
		Chaining:     opts.Chaining,
		Hash:         opts.Hash,
		RSAOAEP:      opts.RSAOAEP,
	}
	return func(c *writeConfig) {
		clear(c.encryption.Password)
		next := cp
		next.Password = sealed.reveal()
		if len(cp.Certificates) > 0 {
			next.Certificates = append([]*x509.Certificate(nil), cp.Certificates...)
		}
		c.encrypted = true
		c.encryption = next
	}
}

// WithDigitalSignature 配置写出OOXML文档时签发的XML-DSig/XAdES数字签名参数，可多次传入叠加多签名
// 入参: opts 数字签名签发参数配置
// 返回: WriteOption 写出配置项
func WithDigitalSignature(opts DigitalSignatureOptions) WriteOption {
	cp := opts
	if len(opts.Certificates) > 0 {
		cp.Certificates = append([]*x509.Certificate(nil), opts.Certificates...)
	}
	cp.SignatureImage = bytes.Clone(opts.SignatureImage)
	cp.PolicyHash = bytes.Clone(opts.PolicyHash)
	if len(opts.EncapsulatedCerts) > 0 {
		cp.EncapsulatedCerts = make([][]byte, len(opts.EncapsulatedCerts))
		for i, b := range opts.EncapsulatedCerts {
			cp.EncapsulatedCerts[i] = bytes.Clone(b)
		}
	}
	if len(opts.EncapsulatedCRLs) > 0 {
		cp.EncapsulatedCRLs = make([][]byte, len(opts.EncapsulatedCRLs))
		for i, b := range opts.EncapsulatedCRLs {
			cp.EncapsulatedCRLs[i] = bytes.Clone(b)
		}
	}
	if len(opts.EncapsulatedOCSPs) > 0 {
		cp.EncapsulatedOCSPs = make([][]byte, len(opts.EncapsulatedOCSPs))
		for i, b := range opts.EncapsulatedOCSPs {
			cp.EncapsulatedOCSPs[i] = bytes.Clone(b)
		}
	}
	return func(c *writeConfig) {
		c.signatures = append(c.signatures, cp)
	}
}

// WithProperties 配置写出OOXML文档时写入的核心与扩展文档属性
// 入参: props 文档元数据属性
// 返回: WriteOption 写出配置项
func WithProperties(props DocumentProperties) WriteOption {
	cp := cloneDocProperties(props)
	return func(c *writeConfig) {
		c.hasProps = true
		c.props = cloneDocProperties(cp)
	}
}

// WithExtraPart 配置写出OOXML文档时额外挂载的自定义OPC部件
// 入参: part 自定义OPC部件定义
// 返回: WriteOption 写出配置项
func WithExtraPart(part OPCPart) WriteOption {
	cp := OPCPart{
		Path:        part.Path,
		ContentType: part.ContentType,
		Data:        bytes.Clone(part.Data),
	}
	return func(c *writeConfig) {
		c.extraParts = append(c.extraParts, cp)
	}
}

// WithExtraRelationship 配置写出OOXML文档时额外挂载的OPC包级或部件级关系
// 入参: sourcePart 源部件路径，空串表示根级关系, rel 关系条目定义
// 返回: WriteOption 写出配置项
func WithExtraRelationship(sourcePart string, rel OPCRelationship) WriteOption {
	return func(c *writeConfig) {
		c.extraRels = append(c.extraRels, extraOPCRel{
			sourcePart: sourcePart,
			rel:        rel,
		})
	}
}

// WithExtraContentType 配置写出OOXML文档时额外注册的扩展名默认MIME内容类型
// 入参: ext 文件扩展名, contentType MIME内容类型
// 返回: WriteOption 写出配置项
func WithExtraContentType(ext, contentType string) WriteOption {
	return func(c *writeConfig) {
		c.extraContentTypes = append(c.extraContentTypes, extraOPCContentType{
			ext:         ext,
			contentType: contentType,
		})
	}
}

// WithCustomXML 配置写出OOXML文档时嵌入的自定义XML数据部件及其属性元数据
// 入参: part 自定义XML部件定义
// 返回: WriteOption 写出配置项
func WithCustomXML(part CustomXMLPart) WriteOption {
	var uris []string
	if len(part.SchemaURIs) > 0 {
		uris = make([]string, len(part.SchemaURIs))
		copy(uris, part.SchemaURIs)
	}
	cp := CustomXMLPart{
		Path:          part.Path,
		ItemPropsPath: part.ItemPropsPath,
		ItemID:        part.ItemID,
		SchemaURIs:    uris,
		Data:          bytes.Clone(part.Data),
		PropsXML:      bytes.Clone(part.PropsXML),
	}
	return func(c *writeConfig) {
		c.customXMLParts = append(c.customXMLParts, cp)
	}
}

// WithPreserveOriginalParts 配置写出源文档时是否保留未受管的原始OPC部件与关系
// 入参: preserve 是否保留未受管原始部件与关系
// 返回: WriteOption 写出配置项
func WithPreserveOriginalParts(preserve bool) WriteOption {
	return func(c *writeConfig) {
		c.preserveOriginalSet = true
		c.preserveOriginal = preserve
	}
}

// WithCompressionLevel 配置写出OOXML文档时使用的ZIP/DEFLATE压缩级别（支持flate.DefaultCompression与0..9）
// 入参: level DEFLATE压缩级别
// 返回: WriteOption 写出配置项
func WithCompressionLevel(level int) WriteOption {
	return func(c *writeConfig) {
		if isValidCompressionLevel(level) {
			c.hasCompressionLevel = true
			c.compressionLevel = level
		}
	}
}

// WithDocumentVariant 配置写出OOXML文档的主内容类型变体（document/template/macro/macroTemplate/show/macroShow/addin/slide/macroSlide）
// 入参: variant 目标文档变体标识或扩展名
// 返回: WriteOption 写出配置项
func WithDocumentVariant(variant string) WriteOption {
	return func(c *writeConfig) {
		c.documentVariant = variant
	}
}

// WithVBAProject 配置写出OOXML文档时嵌入的VBA宏工程二进制数据
// 入参: data VBA宏工程原始字节
// 返回: WriteOption 写出配置项
func WithVBAProject(data []byte) WriteOption {
	cloned := bytes.Clone(data)
	return func(c *writeConfig) {
		c.vbaProject = cloned
	}
}

// WithStripMacros 配置写出OOXML文档时自动剥离全部VBA宏部件、VBA关系并将主内容类型降级为非宏变体
// 返回: WriteOption 写出配置项
func WithStripMacros() WriteOption {
	return func(c *writeConfig) {
		c.stripMacros = true
	}
}

// WithThumbnail 配置写出OOXML文档时写入或清空（空data）包级缩略图部件与关系
// 入参: data 缩略图原始字节, format 缩略图格式提示（如jpeg/png/wmf/emf，可为空自动探测）
// 返回: WriteOption 写出配置项
func WithThumbnail(data []byte, format string) WriteOption {
	cloned := bytes.Clone(data)
	return func(c *writeConfig) {
		c.hasThumbnail = true
		c.thumbnailData = cloned
		c.thumbnailFormat = format
	}
}

// WithStrictConformance 配置写出OOXML文档时是否将输出包完整转换为ISO/IEC 29500 Strict OOXML一致性格式
// 入参: strict 是否启用Strict一致性
// 返回: WriteOption 写出配置项
func WithStrictConformance(strict bool) WriteOption {
	return func(c *writeConfig) {
		c.strictConformance = strict
	}
}

// WithSensitivityLabels 配置写出OOXML文档时同步写入的MIP敏感度标签（写入docProps/custom.xml与customXml clbl:labelList）
// 入参: labels 敏感度标签列表
// 返回: WriteOption 写出配置项
func WithSensitivityLabels(labels ...SensitivityLabel) WriteOption {
	cloned := append([]SensitivityLabel(nil), labels...)
	return func(c *writeConfig) {
		c.sensitivityLabels = append(c.sensitivityLabels, cloned...)
	}
}

// WithWriteWarning 配置写出OOXML文档期间接收无盘降级与内存溢盘阈值诊断的回调函数
// 入参: fn 非致命诊断回调函数
// 返回: WriteOption 写出配置项
func WithWriteWarning(fn WarningFunc) WriteOption {
	return func(c *writeConfig) {
		c.warning = fn
	}
}

// WithWriteTempDir 配置写出OOXML文档期间后处理、签名或加密暂存使用的临时文件目录
// 入参: dir 临时文件目录路径
// 返回: WriteOption 写出配置项
func WithWriteTempDir(dir string) WriteOption {
	return func(c *writeConfig) {
		c.tempDir = dir
	}
}

// WithWriteDisableTempFiles 配置写出OOXML文档期间禁止创建磁盘临时文件并启用受控内存降级与告警
// 返回: WriteOption 写出配置项
func WithWriteDisableTempFiles() WriteOption {
	return func(c *writeConfig) {
		c.disableTempFiles = true
	}
}

// WithWriteMaxMemoryBytes 配置写出OOXML文档无盘降级时的内存缓冲安全字节上限（零值使用默认安全值，负值表示不限）
// 入参: limit 内存缓冲字节上限
// 返回: WriteOption 写出配置项
func WithWriteMaxMemoryBytes(limit int64) WriteOption {
	return func(c *writeConfig) {
		c.maxMemoryBytes = limit
	}
}

// WithDeterministic 配置写出OOXML文档启用字节级确定性打包（固定ZIP修改时间、规范字典序与确定性CustomXML UUID）
// 入参: modTime 统一ZIP条目修改时间（零值默认使用2000-01-01T00:00:00Z）
// 返回: WriteOption 写出配置项
func WithDeterministic(modTime time.Time) WriteOption {
	return func(c *writeConfig) {
		c.deterministic = true
		if !modTime.IsZero() {
			c.deterministicModTime = modTime.UTC()
		} else {
			c.deterministicModTime = defaultDeterministicModTime
		}
	}
}

// WithStripPrinterSettings 配置写出OOXML文档时剥离打印机二进制配置部件及其关系以防内网打印机名与UNC路径泄露
// 返回: WriteOption 写出配置项
func WithStripPrinterSettings() WriteOption {
	return func(c *writeConfig) {
		c.stripPrinterSettings = true
	}
}

// WithStripExternalLinks 配置写出OOXML文档时剥离全部TargetMode="External"外链关系以防外链跟踪像素与远端资源泄露
// 返回: WriteOption 写出配置项
func WithStripExternalLinks() WriteOption {
	return func(c *writeConfig) {
		c.stripExternalLinks = true
	}
}

// applyReaderOptions 汇总阅读器选项为内部readerConfig结构
// 入参: opts 阅读器配置项列表
// 返回: readerConfig 汇总后的内部阅读配置
func applyReaderOptions(opts []ReaderOption) readerConfig {
	var cfg readerConfig
	for _, opt := range opts {
		if opt != nil {
			opt(&cfg)
		}
	}
	return cfg
}

// applyWriteOptions 汇总写出选项为内部writeConfig结构
// 入参: opts 写出配置项列表
// 返回: writeConfig 汇总后的内部写出配置
func applyWriteOptions(opts []WriteOption) writeConfig {
	var cfg writeConfig
	for _, opt := range opts {
		if opt != nil {
			opt(&cfg)
		}
	}
	return cfg
}

// NormalizeRevisionMode 将修订视图模式字符串及其别名规范化为标准修订模式常量
// 入参: mode 原始修订视图模式字符串
// 返回: string 规范化后的标准模式（空串保持为空）, bool 是否为合法修订视图模式
func NormalizeRevisionMode(mode string) (string, bool) {
	switch strings.ToLower(strings.TrimSpace(mode)) {
	case "":
		return "", true
	case RevisionModeFinal, "accept":
		return RevisionModeFinal, true
	case RevisionModeOriginal, "reject":
		return RevisionModeOriginal, true
	case RevisionModeAll, "markup":
		return RevisionModeAll, true
	case RevisionModeSimple:
		return RevisionModeSimple, true
	case RevisionModeNone:
		return RevisionModeNone, true
	default:
		return "", false
	}
}

// MatchSheetName 判断工作表名称是否匹配筛选名称（优先精确相等，再忽略首尾空白与大小写比较）
// 入参: sheetName 工作表实际名称, filter 筛选目标名称
// 返回: bool 是否匹配
func MatchSheetName(sheetName, filter string) bool {
	if sheetName == filter {
		return true
	}
	return strings.EqualFold(strings.TrimSpace(sheetName), strings.TrimSpace(filter))
}

// DetectFormat 探测输入流是否为MS-OFFCRYPTO加密包、IRM保护文档或DOCX/XLSX/PPTX未加密OPC文档
// 入参: r 随机读取器, size 输入字节总长度, limits 可选容器安全限额配置
// 返回: string 识别到的文档格式标识, bool 是否为加密文档, error 探测、IRM或格式错误
func DetectFormat(r io.ReaderAt, size int64, limits ...ContainerLimits) (string, bool, error) {
	return DetectFormatContext(context.Background(), r, size, limits...)
}

// DetectFormatContext 携带上下文探测输入流是否为MS-OFFCRYPTO加密包、IRM保护文档或DOCX/XLSX/PPTX未加密OPC文档
// 入参: ctx 取消上下文, r 随机读取器, size 输入字节总长度, limits 可选容器安全限额配置
// 返回: string 识别到的文档格式标识, bool 是否为加密文档, error 探测、IRM、取消或格式错误
func DetectFormatContext(ctx context.Context, r io.ReaderAt, size int64, limits ...ContainerLimits) (string, bool, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return "", false, err
	}
	if r == nil || size <= 0 {
		return "", false, ErrUnsupportedFormat
	}
	var lim ContainerLimits
	if len(limits) > 0 {
		lim = limits[0]
	}
	enc, err := isEncryptedCFBContextWithLimits(ctx, r, size, lim)
	if err != nil {
		if errors.Is(err, ErrIRMProtected) {
			return "", true, err
		}
		if errors.Is(err, ErrLimitExceeded) || errors.Is(err, context.Canceled) || errors.Is(err, context.DeadlineExceeded) {
			return "", false, err
		}
		return "", false, fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	if enc {
		return "", true, nil
	}
	if err := ctx.Err(); err != nil {
		return "", false, err
	}
	pkg, err := openOPCWithLimits(r, size, lim)
	if err != nil {
		if errors.Is(err, ErrLimitExceeded) {
			return "", false, err
		}
		return "", false, fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	if err := ctx.Err(); err != nil {
		return "", false, err
	}
	format := pkg.detectFormat()
	if format == "" {
		return "", false, ErrUnsupportedFormat
	}
	return format, false, nil
}

// DetectFormatBytes 探测字节切片是否为MS-OFFCRYPTO加密包、IRM保护文档或DOCX/XLSX/PPTX未加密OPC文档
// 入参: data 文档原始字节切片, limits 可选容器安全限额配置
// 返回: string 识别到的文档格式标识, bool 是否为加密文档, error 探测、IRM或格式错误
func DetectFormatBytes(data []byte, limits ...ContainerLimits) (string, bool, error) {
	return DetectFormatBytesContext(context.Background(), data, limits...)
}

// DetectFormatBytesContext 携带上下文探测字节切片是否为MS-OFFCRYPTO加密包、IRM保护文档或DOCX/XLSX/PPTX未加密OPC文档
// 入参: ctx 取消上下文, data 文档原始字节切片, limits 可选容器安全限额配置
// 返回: string 识别到的文档格式标识, bool 是否为加密文档, error 探测、IRM、取消或格式错误
func DetectFormatBytesContext(ctx context.Context, data []byte, limits ...ContainerLimits) (string, bool, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return "", false, err
	}
	if len(data) == 0 {
		return "", false, ErrUnsupportedFormat
	}
	return DetectFormatContext(ctx, bytes.NewReader(data), int64(len(data)), limits...)
}

// Open 从随机读取器打开OOXML文档，自动透明处理MS-OFFCRYPTO标准与敏捷解密
// 当基于该Reader提取可写文档并启用增量保真写出（WithPreserveOriginalParts(true)）时，请在完成写出后再调用Reader.Close()
// 入参: r 随机读取器, size 输入字节总长度, opts 可选配置项
// 返回: *Reader 只读阅读器实例, error 打开或解密错误
func Open(r io.ReaderAt, size int64, opts ...ReaderOption) (*Reader, error) {
	return OpenContext(context.Background(), r, size, opts...)
}

// OpenContext 携带上下文从随机读取器打开OOXML文档，在打开与解密期间响应取消信号
// 当基于该Reader提取可写文档并启用增量保真写出时，请在完成写出后再调用Reader.Close()
// 入参: ctx 取消上下文, r 随机读取器, size 输入字节总长度, opts 可选配置项
// 返回: *Reader 只读阅读器实例, error 打开、解密或取消错误
func OpenContext(ctx context.Context, r io.ReaderAt, size int64, opts ...ReaderOption) (*Reader, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if r == nil || size <= 0 {
		return nil, ErrUnsupportedFormat
	}
	cfg := applyReaderOptions(opts)
	defer func() {
		clear(cfg.password)
		cfg.password = nil
	}()
	enc, err := isEncryptedCFBContextWithLimits(ctx, r, size, cfg.limits)
	if err != nil {
		if errors.Is(err, ErrIRMProtected) || errors.Is(err, ErrLimitExceeded) || errors.Is(err, context.Canceled) || errors.Is(err, context.DeadlineExceeded) {
			return nil, err
		}
		return nil, fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	srcRA := r
	srcSize := size
	encrypted := false
	var encInfo *EncryptionInfo
	var decCloser io.Closer
	closeDec := func() {
		if decCloser != nil {
			_ = decCloser.Close()
			decCloser = nil
		}
	}
	if enc {
		decRA, plainSize, info, derr := decryptOOXMLWithKeyContextWithLimits(ctx, r, size, cfg.password, cfg.decryptionKey, cfg.skipIntegrity, cfg.limits)
		clear(cfg.password)
		cfg.password = nil
		if derr != nil {
			return nil, derr
		}
		if c, ok := decRA.(io.Closer); ok {
			decCloser = c
		}
		if err := ctx.Err(); err != nil {
			closeDec()
			return nil, err
		}
		srcRA = decRA
		srcSize = plainSize
		encrypted = true
		encInfo = info
	} else {
		clear(cfg.password)
		cfg.password = nil
	}
	pkg, err := openOPCWithLimits(srcRA, srcSize, cfg.limits)
	if err != nil {
		closeDec()
		if errors.Is(err, ErrLimitExceeded) {
			return nil, err
		}
		return nil, fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	pkg.warning = cfg.warning
	pkg.strict = cfg.strict
	if cfg.strict {
		if err := pkg.validateStrict(); err != nil {
			closeDec()
			return nil, err
		}
	}
	format := pkg.detectFormat()
	if format == "" {
		closeDec()
		return nil, ErrUnsupportedFormat
	}
	if err := ctx.Err(); err != nil {
		closeDec()
		return nil, err
	}
	var fonts *fontCatalog
	if cfg.fontCache != nil {
		fonts = cfg.fontCache.catalogFor(cfg.warning)
		if fonts == nil {
			closeDec()
			return nil, os.ErrClosed
		}
	} else {
		fonts = newFontCatalogWithOptions(cfg.fontOpts, cfg.warning)
	}
	fonts.applyContainerLimits(cfg.limits)
	cfg.sharedFonts = fonts
	var provider documentProvider
	switch format {
	case FormatDOCX:
		provider, err = newDOCXProvider(pkg, &cfg)
	case FormatXLSX:
		provider, err = newXLSXProvider(pkg, &cfg)
	case FormatPPTX:
		provider, err = newPPTXProvider(pkg, &cfg)
		variant := pkg.detectVariant()
		if (err != nil || (provider != nil && len(provider.(*pptxProvider).slidePaths) == 0)) && (variant == "slide" || variant == "macroSlide") {
			if sp := openStandaloneSlideProvider(pkg, &cfg); sp != nil {
				provider = sp
				err = nil
			}
		}
	default:
		closeDec()
		return nil, ErrUnsupportedFormat
	}
	if err != nil {
		closeDec()
		return nil, err
	}
	return &Reader{
		pkg:              pkg,
		format:           format,
		encrypted:        encrypted,
		encInfo:          encInfo,
		fontOpts:         fonts.opts,
		fontCache:        cfg.fontCache,
		warning:          cfg.warning,
		fonts:            fonts,
		provider:         provider,
		decCloser:        decCloser,
		sceneOutlineMode: cfg.sceneOutlineMode,
		zeroCopyReadOnly: cfg.zeroCopyReadOnly,
	}, nil
}

// OpenBytes 从内存字节切片打开OOXML文档，自动透明处理MS-OFFCRYPTO加密
// 入参: data 文档原始字节切片, opts 可选配置项
// 返回: *Reader 只读阅读器实例, error 打开或解密错误
func OpenBytes(data []byte, opts ...ReaderOption) (*Reader, error) {
	return OpenBytesContext(context.Background(), data, opts...)
}

// OpenBytesContext 携带上下文从内存字节切片打开OOXML文档
// 入参: ctx 取消上下文, data 文档原始字节切片, opts 可选配置项
// 返回: *Reader 只读阅读器实例, error 打开、解密或取消错误
func OpenBytesContext(ctx context.Context, data []byte, opts ...ReaderOption) (*Reader, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if len(data) == 0 {
		return nil, ErrUnsupportedFormat
	}
	return OpenContext(ctx, bytes.NewReader(data), int64(len(data)), opts...)
}

// OpenFile 打开指定路径的本地OOXML文件并在Reader关闭时自动释放文件句柄
// 若后续提取文档模型并启用增量保真写出，请在保存写出完成后再调用Reader.Close()以免源包读取失败
// 入参: path 本地文件路径, opts 可选配置项
// 返回: *Reader 只读阅读器实例, error 打开或解密错误
func OpenFile(path string, opts ...ReaderOption) (*Reader, error) {
	return OpenFileContext(context.Background(), path, opts...)
}

// OpenFileContext 携带上下文打开本地OOXML文件并在Reader关闭时自动释放文件句柄
// 若后续提取文档模型并启用增量保真写出，请在保存写出完成后再调用Reader.Close()
// 入参: ctx 取消上下文, path 本地文件路径, opts 可选配置项
// 返回: *Reader 只读阅读器实例, error 打开、解密或取消错误
func OpenFileContext(ctx context.Context, path string, opts ...ReaderOption) (*Reader, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	f, err := os.Open(path)
	if err != nil {
		return nil, err
	}
	fi, err := f.Stat()
	if err != nil {
		_ = f.Close()
		return nil, err
	}
	openOpts := make([]ReaderOption, 0, len(opts)+1)
	openOpts = append(openOpts, WithSourceFileName(path))
	openOpts = append(openOpts, opts...)
	rd, err := OpenContext(ctx, f, fi.Size(), openOpts...)
	if err != nil {
		_ = f.Close()
		return nil, err
	}
	rd.file = f
	return rd, nil
}

// OpenReader 从纯流式io.Reader打开OOXML文档，超阈值时自动落盘临时文件并在Reader.Close时清理
// 入参: r 顺序输入流, opts 可选配置项
// 返回: *Reader 只读阅读器实例, error 读取、打开或解密错误
func OpenReader(r io.Reader, opts ...ReaderOption) (*Reader, error) {
	return OpenReaderContext(context.Background(), r, opts...)
}

// OpenReaderContext 携带上下文从纯流式io.Reader打开OOXML文档，在读取与解密期间响应取消信号
// 入参: ctx 取消上下文, r 顺序输入流, opts 可选配置项
// 返回: *Reader 只读阅读器实例, error 读取、打开、解密或取消错误
func OpenReaderContext(ctx context.Context, r io.Reader, opts ...ReaderOption) (*Reader, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if r == nil {
		return nil, ErrNilArgument
	}
	cfg := applyReaderOptions(opts)
	clear(cfg.password)
	cfg.password = nil
	maxTotalBytes := resolveContainerLimit(cfg.limits.MaxReaderTotalBytes, openReaderMaxTotalBytes)
	maxMemBytes := resolveContainerLimit(cfg.limits.MaxReaderMemoryBytes, openReaderMaxMemBytes)
	spillLimit := openReaderSpillLimit
	if maxMemBytes > 0 && (spillLimit <= 0 || maxMemBytes < spillLimit) {
		spillLimit = maxMemBytes
	}
	if br, ok := r.(*bytes.Reader); ok && br != nil {
		rem := int64(br.Len())
		if maxTotalBytes > 0 && rem > maxTotalBytes {
			return nil, fmt.Errorf("%w: reader input size exceeds limit %d", ErrLimitExceeded, maxTotalBytes)
		}
		if (spillLimit <= 0 || rem <= spillLimit) && (maxMemBytes <= 0 || rem <= maxMemBytes) {
			pos := br.Size() - rem
			var ra io.ReaderAt = br
			if pos > 0 {
				ra = io.NewSectionReader(br, pos, rem)
			}
			return OpenContext(ctx, ra, rem, opts...)
		}
	}
	var memBuf bytes.Buffer
	var tmpFile *os.File
	var tmpBW *bufio.Writer
	var tmpPath string
	var totalSize int64
	spillFailed := false
	nextMemWarn := streamMemWarnLimit
	releaseBW := func() {
		if tmpBW != nil {
			tmpBW.Reset(io.Discard)
			openReaderBufWriterPool.Put(tmpBW)
			tmpBW = nil
		}
	}
	cleanupTmp := func() {
		releaseBW()
		if tmpFile != nil {
			_ = tmpFile.Close()
			tmpFile = nil
		}
		if tmpPath != "" {
			_ = os.Remove(tmpPath)
			tmpPath = ""
		}
	}
	chunk := make([]byte, openReaderChunkSize)
	emptyReads := 0
	for {
		if err := ctx.Err(); err != nil {
			cleanupTmp()
			return nil, err
		}
		n, rerr := r.Read(chunk)
		if n > 0 {
			emptyReads = 0
			nextTotal := totalSize + int64(n)
			if maxTotalBytes > 0 && nextTotal > maxTotalBytes {
				cleanupTmp()
				return nil, fmt.Errorf("%w: reader input size exceeds limit %d", ErrLimitExceeded, maxTotalBytes)
			}
			data := chunk[:n]
			if tmpFile == nil && !spillFailed && nextTotal > spillLimit {
				if cfg.disableTempFiles {
					spillFailed = true
					emitStreamWarning(cfg.warning, "disklessFallback", "temp files disabled by option, keeping OpenReader data in memory")
				} else {
					f, cerr := createTempFile(cfg.tempDir, "ooxgo-read-*")
					if cerr != nil {
						spillFailed = true
						emitStreamWarning(cfg.warning, "disklessFallback", fmt.Sprintf("temp file unavailable for OpenReader spill, keeping data in memory: %v", cerr))
					} else {
						tmpFile = f
						tmpPath = f.Name()
						tmpBW = openReaderBufWriterPool.Get().(*bufio.Writer)
						tmpBW.Reset(tmpFile)
						if memBuf.Len() > 0 {
							if _, werr := tmpBW.Write(memBuf.Bytes()); werr != nil {
								cleanupTmp()
								return nil, werr
							}
							memBuf.Reset()
						}
					}
				}
			}
			if tmpBW != nil {
				if _, werr := tmpBW.Write(data); werr != nil {
					cleanupTmp()
					return nil, werr
				}
			} else {
				if maxMemBytes > 0 && int64(memBuf.Len())+int64(n) > maxMemBytes {
					cleanupTmp()
					return nil, fmt.Errorf("%w: reader in-memory buffer exceeds limit %d", ErrLimitExceeded, maxMemBytes)
				}
				memBuf.Write(data)
				if spillFailed && nextMemWarn > 0 && int64(memBuf.Len()) >= nextMemWarn {
					emitStreamWarning(cfg.warning, "memorySpillThreshold", fmt.Sprintf("OpenReader in-memory buffer reached %d bytes without disk spill", memBuf.Len()))
					nextMemWarn *= 2
				}
			}
			totalSize = nextTotal
		} else if rerr == nil {
			emptyReads++
			if emptyReads >= xmlStreamMaxEmptyReads {
				cleanupTmp()
				return nil, io.ErrNoProgress
			}
		}
		if rerr != nil {
			if errors.Is(rerr, io.EOF) {
				break
			}
			cleanupTmp()
			return nil, rerr
		}
	}
	if tmpFile != nil {
		if tmpBW != nil {
			if err := tmpBW.Flush(); err != nil {
				cleanupTmp()
				return nil, err
			}
			releaseBW()
		}
		rd, err := OpenContext(ctx, tmpFile, totalSize, opts...)
		if err != nil {
			cleanupTmp()
			return nil, err
		}
		rd.file = tmpFile
		rd.tempPath = tmpPath
		return rd, nil
	}
	raw := memBuf.Bytes()
	return OpenContext(ctx, bytes.NewReader(raw), int64(len(raw)), opts...)
}

// openStandaloneSlideProvider 为独立幻灯片文件(.sldx/.sldm)构造单页pptxProvider实例
// 入参: pkg 只读OPC容器包, cfg 阅读器配置
// 返回: documentProvider 独立幻灯片文档提供者，无法定位幻灯片部件时返回nil
func openStandaloneSlideProvider(pkg *opcPackage, cfg *readerConfig) documentProvider {
	if pkg == nil {
		return nil
	}
	slidePath := pkg.mainPartPath()
	if slidePath == "" || !pkg.hasPart(slidePath) {
		return nil
	}
	strict := cfg != nil && cfg.strict
	skipHidden := cfg != nil && cfg.skipHiddenSlides
	var showComments *bool
	if cfg != nil && cfg.showComments != nil {
		v := *cfg.showComments
		showComments = &v
	}
	return &pptxProvider{
		pkg:              pkg,
		strict:           strict,
		skipHiddenSlides: skipHidden,
		showComments:     showComments,
		presPath:         "",
		width:            pptxDefaultWidthPt,
		height:           pptxDefaultHeightPt,
		notesWidth:       pptxDefaultNotesWidthPt,
		notesHeight:      pptxDefaultNotesHeightPt,
		firstSlideNum:    1,
		slidePaths:       []string{slidePath},
		slideIDs:         []int64{256},
		slideRIDs:        []string{"rId1"},
		themes:           make(map[string]*pptxThemeStyle),
		themeOverrides:   make(map[string]*pptxThemeStyle),
		masters:          make(map[string]*pptxMaster),
		layouts:          make(map[string]*pptxLayout),
		slideCache:       make(map[int]*pptxParsedSlide),
		bgCache:          make(map[pptxMasterBgCacheKey]*pptxCachedBgResult),
		decorCache:       make(map[pptxDecorCacheKey]*pptxResolvedElement),
		fontInitCatalog:  make(map[weak.Pointer[fontCatalog]]*pptxFontInitState),
	}
}

// isSearchWordRune 判断Unicode码点是否属于全词匹配中的单词字符
// 入参: r Unicode码点
// 返回: bool 是否为字母、数字或下划线
func isSearchWordRune(r rune) bool {
	return unicode.IsLetter(r) || unicode.IsDigit(r) || r == '_'
}

// canonicalFoldRune 将单个Unicode码点折叠为与Unicode SimpleFold完全一致的规范码点
// 入参: r 原始Unicode码点
// 返回: rune 折叠后的规范码点
func canonicalFoldRune(r rune) rune {
	if r < unicode.MaxASCII {
		if r >= 'A' && r <= 'Z' {
			return r + ('a' - 'A')
		}
		return r
	}
	best := r
	for next := unicode.SimpleFold(r); next != r; next = unicode.SimpleFold(next) {
		if next < best {
			best = next
		}
	}
	if best >= 'A' && best <= 'Z' {
		return best + ('a' - 'A')
	}
	return best
}

// foldSearchRunes 对Unicode码点序列执行一致的大小写折叠并记录每个折叠码点对应的原始码点下标
// 入参: runes 原始Unicode码点切片
// 返回: []rune 折叠后的码点切片, []int 与折叠码点等长的原始码点下标映射表
func foldSearchRunes(runes []rune) ([]rune, []int) {
	if len(runes) == 0 {
		return nil, nil
	}
	folded := make([]rune, 0, len(runes))
	origIdx := make([]int, 0, len(runes))
	for i, r := range runes {
		switch r {
		case '\u0130':
			folded = append(folded, 'i', '\u0307')
			origIdx = append(origIdx, i, i)
		case '\u00DF', '\u1E9E':
			folded = append(folded, 's', 's')
			origIdx = append(origIdx, i, i)
		default:
			folded = append(folded, canonicalFoldRune(r))
			origIdx = append(origIdx, i)
		}
	}
	return folded, origIdx
}

// sceneTextRuneRects 基于SceneText精确字形坐标计算每个Unicode字符的页内高亮矩形
// 入参: t 场景文本图元, effMat 累积生效变换矩阵, fonts 字体目录
// 返回: []rune 文本码点切片, []gfxgo.Rect 逐字符页内矩形切片, gfxgo.Rect 整体页内边界矩形
func sceneTextRuneRects(t *SceneText, effMat gfxgo.Matrix, fonts *fontCatalog) ([]rune, []gfxgo.Rect, gfxgo.Rect) {
	runes := []rune(t.Text)
	if len(runes) == 0 {
		return nil, nil, gfxgo.Rect{}
	}
	size := t.FontSize
	if size <= 0 {
		size = 12.0
	}
	height := t.Height
	if height <= 0 {
		height = size * 1.2
	}
	width := t.Width
	if width <= 0 {
		width = size * 0.5 * float64(len(runes))
	}
	hasMat := !effMat.IsZero() && !effMat.IsIdentity()
	vMode := t.VerticalMode
	if t.Vertical && vMode == "" {
		vMode = "eaVert"
	}
	isStackVert := t.Vertical && isVerticalStackMode(vMode) && !t.Kumimoji
	rects := make([]gfxgo.Rect, len(runes))
	if isStackVert {
		scaleX := resolveTextScaleX(t, size, 0, fonts)
		step := height / float64(len(runes))
		if step <= 0 {
			step = size * 1.12
		}
		colW := t.Width
		if colW <= 0 {
			colW = size * scaleX
		}
		for i := range runes {
			rc := gfxgo.Rect{
				Min: gfxgo.Pt(t.X, t.Y+float64(i)*step),
				Max: gfxgo.Pt(t.X+colW, t.Y+float64(i+1)*step),
			}
			if hasMat {
				rc = rc.Transform(effMat)
			}
			rects[i] = rc
		}
		all := gfxgo.RectXYWH(t.X, t.Y, colW, height)
		if hasMat {
			all = all.Transform(effMat)
		}
		return runes, rects, all
	}
	glyphs := t.Glyphs
	if len(glyphs) == 0 && fonts != nil {
		built := buildSceneTextWithOpenType(fonts, t.X, t.Y, size, t.FontFamily, t.Weight, t.Bold, t.Italic, t.Color, t.Text, t.OpenType)
		glyphs = built.Glyphs
	}
	rawGlyphSpan := 0.0
	for i := range glyphs {
		if endX := glyphs[i].X + glyphs[i].Advance; endX > rawGlyphSpan {
			rawGlyphSpan = endX
		}
	}
	scaleX := resolveTextScaleX(t, size, rawGlyphSpan, fonts)
	if len(glyphs) > 0 {
		gStart := make([]float64, len(glyphs))
		gEnd := make([]float64, len(glyphs))
		spacingAcc := 0.0
		seenBase := false
		visualW := 0.0
		for i := range glyphs {
			g := &glyphs[i]
			isMark := isCombiningMarkRune(g.Rune)
			if !isMark {
				if seenBase {
					spacingAcc += t.CharSpacing
				}
				seenBase = true
			}
			x0 := t.X + g.X*scaleX + spacingAcc + g.XOffset*scaleX
			adv := g.Advance * scaleX
			gStart[i] = x0
			gEnd[i] = x0 + adv
			if !isMark && gEnd[i]-t.X > visualW {
				visualW = gEnd[i] - t.X
			}
		}
		if visualW > 0 {
			width = visualW
		} else if t.Vertical && t.Kumimoji && scaleX < 1.0-1e-4 && width > size {
			width *= scaleX
		}
		for i := range glyphs {
			if gEnd[i] <= gStart[i] {
				nextX := t.X + width
				for j := i + 1; j < len(glyphs); j++ {
					if gStart[j] > gStart[i] {
						nextX = gStart[j]
						break
					}
				}
				if nextX > gStart[i] {
					gEnd[i] = nextX
				} else {
					gEnd[i] = gStart[i] + width/float64(len(runes))
				}
			}
		}
		if rStart, rEnd, ok := alignGlyphClustersToLogicalRunes(runes, glyphs, gStart, gEnd, t.X, width); ok {
			for i := range runes {
				rc := gfxgo.Rect{
					Min: gfxgo.Pt(rStart[i], t.Y),
					Max: gfxgo.Pt(rEnd[i], t.Y+height),
				}
				if hasMat {
					rc = rc.Transform(effMat)
				}
				rects[i] = rc
			}
		} else if len(glyphs) == len(runes) {
			for i := range runes {
				rc := gfxgo.Rect{
					Min: gfxgo.Pt(gStart[i], t.Y),
					Max: gfxgo.Pt(gEnd[i], t.Y+height),
				}
				if hasMat {
					rc = rc.Transform(effMat)
				}
				rects[i] = rc
			}
		} else {
			assigned := make([]bool, len(runes))
			rStart := make([]float64, len(runes))
			rEnd := make([]float64, len(runes))
			gi := 0
			for ri, ch := range runes {
				for gi < len(glyphs) && glyphs[gi].Rune != 0 && glyphs[gi].Rune != ch && isCombiningMarkRune(glyphs[gi].Rune) {
					gi++
				}
				if gi < len(glyphs) && (glyphs[gi].Rune == ch || glyphs[gi].Rune == 0) {
					rStart[ri] = gStart[gi]
					rEnd[ri] = gEnd[gi]
					assigned[ri] = true
					gi++
				}
			}
			for ri := 0; ri < len(runes); {
				if assigned[ri] {
					ri++
					continue
				}
				endRun := ri + 1
				for endRun < len(runes) && !assigned[endRun] {
					endRun++
				}
				leftX := t.X
				if ri > 0 {
					leftX = rEnd[ri-1]
				}
				rightX := t.X + width
				if endRun < len(runes) {
					rightX = rStart[endRun]
				}
				if rightX < leftX {
					rightX = leftX
				}
				segW := (rightX - leftX) / float64(endRun-ri)
				for k := ri; k < endRun; k++ {
					rStart[k] = leftX + float64(k-ri)*segW
					rEnd[k] = leftX + float64(k-ri+1)*segW
				}
				ri = endRun
			}
			for i := range runes {
				rc := gfxgo.Rect{
					Min: gfxgo.Pt(rStart[i], t.Y),
					Max: gfxgo.Pt(rEnd[i], t.Y+height),
				}
				if hasMat {
					rc = rc.Transform(effMat)
				}
				rects[i] = rc
			}
		}
	} else {
		if t.Width <= 0 {
			width = size*0.5*float64(len(runes))*scaleX + float64(max(len(runes)-1, 0))*t.CharSpacing
		} else if t.Vertical && t.Kumimoji && scaleX < 1.0-1e-4 && width > size {
			width *= scaleX
		}
		step := width / float64(len(runes))
		for i := range runes {
			rc := gfxgo.Rect{
				Min: gfxgo.Pt(t.X+float64(i)*step, t.Y),
				Max: gfxgo.Pt(t.X+float64(i+1)*step, t.Y+height),
			}
			if hasMat {
				rc = rc.Transform(effMat)
			}
			rects[i] = rc
		}
	}
	all := gfxgo.RectXYWH(t.X, t.Y, width, height)
	if hasMat {
		all = all.Transform(effMat)
	}
	return runes, rects, all
}

// collectPageSearchLines 将单页PageScene中的全部SceneText图元按视觉行聚类并拼接为连续搜索行序列
// 入参: scene 目标页面场景, fonts 字体目录
// 返回: []sceneSearchLine 视觉行序列
func collectPageSearchLines(scene *PageScene, fonts *fontCatalog) []sceneSearchLine {
	if scene == nil || len(scene.Elements) == 0 {
		return nil
	}
	matStack := make([]gfxgo.Matrix, 0, 8)
	curMat := gfxgo.Identity()
	var spans []sceneSearchSpan
	for _, el := range scene.Elements {
		switch el.Kind {
		case SceneElementGroupPush:
			matStack = append(matStack, curMat)
			if el.Group != nil && !el.Group.Matrix.IsZero() && !el.Group.Matrix.IsIdentity() {
				curMat = curMat.Mul(el.Group.Matrix)
			}
		case SceneElementGroupPop:
			if len(matStack) > 0 {
				curMat = matStack[len(matStack)-1]
				matStack = matStack[:len(matStack)-1]
			}
		case SceneElementText:
			if el.Text == nil || el.Text.Text == "" {
				continue
			}
			t := el.Text
			effMat := curMat
			if !t.Matrix.IsZero() && !t.Matrix.IsIdentity() {
				effMat = effMat.Mul(t.Matrix)
			}
			if t.Vertical && isVerticalRotateMode(t.VerticalMode) {
				effMat = effMat.Mul(verticalRotateMatrix(t))
			}
			runes, rects, bounds := sceneTextRuneRects(t, effMat, fonts)
			if len(runes) == 0 {
				continue
			}
			effSize := t.FontSize
			if effSize <= 0 {
				effSize = 12.0
			}
			if !effMat.IsZero() && !effMat.IsIdentity() {
				ap := effMat.AffineParams()
				if sy := math.Hypot(ap[2], ap[3]); sy > 1e-6 {
					effSize *= sy
				}
			}
			spans = append(spans, sceneSearchSpan{
				runes:    runes,
				rects:    rects,
				bounds:   bounds,
				fontSize: effSize,
				isVert:   t.Vertical,
				tableID:  t.TableID,
				tableRow: t.TableRow,
				tableCol: t.TableCol,
				order:    len(spans),
			})
		}
	}
	if len(spans) == 0 {
		return nil
	}
	type lineGroup struct {
		spans  []sceneSearchSpan
		refY   float64
		refX   float64
		refH   float64
		refW   float64
		isVert bool
	}
	var groups []lineGroup
	for _, sp := range spans {
		spMidY := (sp.bounds.Min.Y + sp.bounds.Max.Y) * 0.5
		spMidX := (sp.bounds.Min.X + sp.bounds.Max.X) * 0.5
		spH := sp.bounds.Max.Y - sp.bounds.Min.Y
		spW := sp.bounds.Max.X - sp.bounds.Min.X
		matched := -1
		for gi := len(groups) - 1; gi >= 0; gi-- {
			g := &groups[gi]
			if g.isVert != sp.isVert {
				continue
			}
			if !sp.isVert {
				tol := math.Max(math.Min(g.refH, spH)*0.5, 4.0)
				if math.Abs(spMidY-g.refY) <= tol {
					matched = gi
					break
				}
			} else {
				tol := math.Max(math.Min(g.refW, spW)*0.5, 4.0)
				if math.Abs(spMidX-g.refX) <= tol {
					matched = gi
					break
				}
			}
		}
		if matched >= 0 {
			g := &groups[matched]
			g.spans = append(g.spans, sp)
			if spH > g.refH {
				g.refH = spH
			}
			if spW > g.refW {
				g.refW = spW
			}
		} else {
			groups = append(groups, lineGroup{
				spans:  []sceneSearchSpan{sp},
				refY:   spMidY,
				refX:   spMidX,
				refH:   spH,
				refW:   spW,
				isVert: sp.isVert,
			})
		}
	}
	lines := make([]sceneSearchLine, 0, len(groups))
	for _, g := range groups {
		if len(g.spans) > 1 {
			sort.SliceStable(g.spans, func(i, j int) bool {
				if !g.isVert {
					if math.Abs(g.spans[i].bounds.Min.X-g.spans[j].bounds.Min.X) > 0.5 {
						return g.spans[i].bounds.Min.X < g.spans[j].bounds.Min.X
					}
					return g.spans[i].order < g.spans[j].order
				}
				if math.Abs(g.spans[i].bounds.Min.Y-g.spans[j].bounds.Min.Y) > 0.5 {
					return g.spans[i].bounds.Min.Y < g.spans[j].bounds.Min.Y
				}
				return g.spans[i].order < g.spans[j].order
			})
		}
		var line sceneSearchLine
		line.isVert = g.isVert
		for si, sp := range g.spans {
			if si > 0 {
				prev := g.spans[si-1]
				needSep := false
				if prev.tableID != "" && sp.tableID == prev.tableID && (prev.tableRow != sp.tableRow || prev.tableCol != sp.tableCol) {
					needSep = true
				} else if !g.isVert {
					gap := sp.bounds.Min.X - prev.bounds.Max.X
					avgFS := (prev.fontSize + sp.fontSize) * 0.5
					if gap > math.Max(avgFS*0.6, 6.0) {
						lastPrev := prev.runes[len(prev.runes)-1]
						firstCur := sp.runes[0]
						if !unicode.IsSpace(lastPrev) && !unicode.IsSpace(firstCur) {
							needSep = true
						}
					}
				}
				if needSep {
					line.runes = append(line.runes, ' ')
					line.rects = append(line.rects, gfxgo.Rect{})
				}
			}
			line.runes = append(line.runes, sp.runes...)
			line.rects = append(line.rects, sp.rects...)
		}
		lines = append(lines, line)
	}
	return lines
}

// mergeSearchMatchRects 将命中区间内的逐字符矩形合并为连续紧凑的高亮矩形列表
// 入参: rects 命中字符矩形切片, isVert 是否为竖排视觉行
// 返回: []gfxgo.Rect 合并后的高亮矩形列表
func mergeSearchMatchRects(rects []gfxgo.Rect, isVert bool) []gfxgo.Rect {
	var out []gfxgo.Rect
	for _, rc := range rects {
		if rc.Empty() {
			continue
		}
		if len(out) == 0 {
			out = append(out, rc)
			continue
		}
		last := &out[len(out)-1]
		if !isVert {
			lastH := last.Max.Y - last.Min.Y
			rcH := rc.Max.Y - rc.Min.Y
			tolY := math.Max(math.Min(lastH, rcH)*0.5, 3.0)
			tolGap := math.Max(math.Max(lastH, rcH)*1.2, 12.0)
			if math.Abs(last.Min.Y-rc.Min.Y) <= tolY && math.Abs(last.Max.Y-rc.Max.Y) <= tolY && rc.Min.X >= last.Min.X-2.0 && rc.Min.X-last.Max.X <= tolGap {
				*last = last.Union(rc)
				continue
			}
		} else {
			lastW := last.Max.X - last.Min.X
			rcW := rc.Max.X - rc.Min.X
			tolX := math.Max(math.Min(lastW, rcW)*0.5, 3.0)
			tolGap := math.Max(math.Max(lastW, rcW)*1.2, 12.0)
			if math.Abs(last.Min.X-rc.Min.X) <= tolX && math.Abs(last.Max.X-rc.Max.X) <= tolX && rc.Min.Y >= last.Min.Y-2.0 && rc.Min.Y-last.Max.Y <= tolGap {
				*last = last.Union(rc)
				continue
			}
		}
		out = append(out, rc)
	}
	return out
}

// searchPageScene 在单页矢量场景的视觉行中执行字面/正则/忽略大小写/全词搜索并收集精确高亮矩形
// 入参: scene 目标页面场景, fonts 字体目录, page 0基页码, qRunes 预处理字面码点切片, re 已编译正则对象, opt 搜索选项, nextIdx 全局匹配序号指针, out 命中结果输出切片指针
func searchPageScene(scene *PageScene, fonts *fontCatalog, page int, qRunes []rune, re *regexp.Regexp, opt SearchOptions, nextIdx *int, out *[]SearchMatch) {
	lines := collectPageSearchLines(scene, fonts)
	if len(lines) == 0 {
		return
	}
	checkWholeWord := func(runes []rune, start, end int) bool {
		if !opt.WholeWord || start >= end {
			return true
		}
		if isSearchWordRune(runes[start]) && start > 0 && isSearchWordRune(runes[start-1]) {
			return false
		}
		if isSearchWordRune(runes[end-1]) && end < len(runes) && isSearchWordRune(runes[end]) {
			return false
		}
		return true
	}
	for _, line := range lines {
		if opt.MaxMatches > 0 && len(*out) >= opt.MaxMatches {
			return
		}
		if len(line.runes) == 0 {
			continue
		}
		if re != nil {
			lineStr := string(line.runes)
			byteToRune := make([]int, len(lineStr)+1)
			rIdx := 0
			for bIdx := range lineStr {
				byteToRune[bIdx] = rIdx
				rIdx++
			}
			byteToRune[len(lineStr)] = len(line.runes)
			locs := re.FindAllStringIndex(lineStr, -1)
			for _, loc := range locs {
				if opt.MaxMatches > 0 && len(*out) >= opt.MaxMatches {
					return
				}
				if loc[0] >= loc[1] {
					continue
				}
				rs, reIdx := byteToRune[loc[0]], byteToRune[loc[1]]
				if !checkWholeWord(line.runes, rs, reIdx) {
					continue
				}
				*out = append(*out, SearchMatch{
					Page:       page,
					Text:       string(line.runes[rs:reIdx]),
					Rects:      mergeSearchMatchRects(line.rects[rs:reIdx], line.isVert),
					MatchIndex: *nextIdx,
				})
				*nextIdx++
			}
			continue
		}
		qLen := len(qRunes)
		if qLen == 0 {
			continue
		}
		if opt.CaseSensitive {
			if len(line.runes) < qLen {
				continue
			}
			for pos := 0; pos <= len(line.runes)-qLen; {
				if opt.MaxMatches > 0 && len(*out) >= opt.MaxMatches {
					return
				}
				matched := true
				for k := 0; k < qLen; k++ {
					if line.runes[pos+k] != qRunes[k] {
						matched = false
						break
					}
				}
				if !matched {
					pos++
					continue
				}
				end := pos + qLen
				if !checkWholeWord(line.runes, pos, end) {
					pos++
					continue
				}
				*out = append(*out, SearchMatch{
					Page:       page,
					Text:       string(line.runes[pos:end]),
					Rects:      mergeSearchMatchRects(line.rects[pos:end], line.isVert),
					MatchIndex: *nextIdx,
				})
				*nextIdx++
				pos = end
			}
			continue
		}
		foldedLine, origIdx := foldSearchRunes(line.runes)
		if len(foldedLine) < qLen {
			continue
		}
		for pos := 0; pos <= len(foldedLine)-qLen; {
			if opt.MaxMatches > 0 && len(*out) >= opt.MaxMatches {
				return
			}
			if pos > 0 && origIdx[pos] == origIdx[pos-1] {
				pos++
				continue
			}
			matched := true
			for k := 0; k < qLen; k++ {
				if foldedLine[pos+k] != qRunes[k] {
					matched = false
					break
				}
			}
			if !matched {
				pos++
				continue
			}
			end := pos + qLen
			if end < len(foldedLine) && origIdx[end] == origIdx[end-1] {
				pos++
				continue
			}
			origStart := origIdx[pos]
			origEnd := origIdx[end-1] + 1
			if !checkWholeWord(line.runes, origStart, origEnd) {
				pos++
				continue
			}
			*out = append(*out, SearchMatch{
				Page:       page,
				Text:       string(line.runes[origStart:origEnd]),
				Rects:      mergeSearchMatchRects(line.rects[origStart:origEnd], line.isVert),
				MatchIndex: *nextIdx,
			})
			*nextIdx++
			pos = end
		}
	}
}

// summarizeChartForStructuredBlock 将Chart模型的标题与系列数据汇总为可读语义文本
// 入参: ch 图表模型指针
// 返回: string 汇总后的图表语义文本
func summarizeChartForStructuredBlock(ch *Chart) string {
	if ch == nil {
		return ""
	}
	var sb strings.Builder
	if t := strings.TrimSpace(ch.Title); t != "" {
		sb.WriteString(t)
	}
	for _, s := range ch.Series {
		var parts []string
		if name := strings.TrimSpace(s.Name); name != "" {
			parts = append(parts, name)
		}
		if len(s.Categories) > 0 {
			parts = append(parts, strings.Join(s.Categories, ", "))
		}
		if len(s.Values) > 0 {
			vals := make([]string, len(s.Values))
			for i, v := range s.Values {
				vals[i] = fmt.Sprintf("%g", v)
			}
			parts = append(parts, strings.Join(vals, ", "))
		}
		if len(parts) > 0 {
			if sb.Len() > 0 {
				sb.WriteByte('\n')
			}
			sb.WriteString(strings.Join(parts, ": "))
		}
	}
	return strings.TrimSpace(sb.String())
}

// extractSmartArtPartsPlainText 从SmartArtParts的DataXML或DrawingXML中按顺序提取全部节点纯文本
// 入参: parts SmartArt自包含部件包指针
// 返回: string 提取后的节点文本（换行分隔）
func extractSmartArtPartsPlainText(parts *SmartArtParts) string {
	txt, err := extractSmartArtPartsPlainTextWithDepth(parts, 0)
	if err != nil {
		return ""
	}
	return txt
}

// extractSmartArtPartsPlainTextWithDepth 按指定嵌套深度上限从SmartArtParts的DataXML或DrawingXML中提取全部节点纯文本并传播MCE与XML超限错误
// 入参: parts SmartArt自包含部件包指针, maxDepth 最大嵌套深度上限（<0不限，0采用默认值）
// 返回: string 提取后的节点文本（换行分隔）, error MCE校验或嵌套深度超限错误
func extractSmartArtPartsPlainTextWithDepth(parts *SmartArtParts, maxDepth int) (string, error) {
	if parts == nil {
		return "", nil
	}
	raw := parts.DataXML
	if len(raw) == 0 {
		raw = parts.DrawingXML
	}
	if len(raw) == 0 {
		return "", nil
	}
	var mceOpts []mceOption
	if maxDepth != 0 {
		mceOpts = append(mceOpts, mceWithMaxDepth(maxDepth))
	}
	processed, err := preprocessMCEXML(raw, mceOpts...)
	if err != nil {
		return "", err
	}
	var lines []string
	var cur strings.Builder
	inPara := false
	var scanErr error
	var scan func(sc *xmlScanner)
	scan = func(sc *xmlScanner) {
		for sc.next() {
			if scanErr != nil {
				return
			}
			switch sc.kind {
			case xmlStart:
				if sc.isLocal("AlternateContent") {
					sc.scanAlternateContent(docxMCSupports, func(b *xmlScanner) {
						if b.kind == xmlStart {
							depth := 1
							for depth > 0 && b.next() {
								if scanErr != nil {
									return
								}
								switch b.kind {
								case xmlStart:
									if b.isLocal("AlternateContent") {
										b.scanAlternateContent(docxMCSupports, func(nb *xmlScanner) {
											if nb.kind == xmlStart {
												rawSub := nb.captureElementXML()
												if len(rawSub) > 0 {
													scan(newXMLScannerWithDepth(rawSub, maxDepth))
												}
											}
										})
										continue
									}
									if b.isLocal("p") {
										cur.Reset()
										inPara = true
									} else if b.isLocal("t") {
										txt := b.readElementText()
										if inPara {
											cur.WriteString(txt)
										} else if tr := strings.TrimSpace(txt); tr != "" {
											lines = append(lines, tr)
										}
										continue
									}
									depth++
								case xmlEnd:
									if b.isLocal("p") && inPara {
										if tr := strings.TrimSpace(cur.String()); tr != "" {
											lines = append(lines, tr)
										}
										cur.Reset()
										inPara = false
									}
									depth--
								}
							}
						}
					})
					continue
				}
				if sc.isLocal("p") {
					cur.Reset()
					inPara = true
				} else if sc.isLocal("t") {
					txt := sc.readElementText()
					if inPara {
						cur.WriteString(txt)
					} else if tr := strings.TrimSpace(txt); tr != "" {
						lines = append(lines, tr)
					}
				}
			case xmlEnd:
				if sc.isLocal("p") && inPara {
					if tr := strings.TrimSpace(cur.String()); tr != "" {
						lines = append(lines, tr)
					}
					cur.Reset()
					inPara = false
				}
			}
		}
		if scanErr == nil && sc.strictErr != nil {
			scanErr = sc.strictErr
		}
	}
	scan(newXMLScannerWithDepth(processed, maxDepth))
	if scanErr != nil {
		return "", scanErr
	}
	return strings.Join(lines, "\n"), nil
}

// resolveWordBlockKind 解析WordBlock有效类型，未显式填写Kind时按非空子块字段自动推断
// 入参: blk Word块结构
// 返回: string 规范块类型名称
func resolveWordBlockKind(blk WordBlock) string {
	return docxNormalizeBlockKind(blk)
}

// docxStructuredBlocksPlainText 按指定修订模式提取WordBlock序列纯文本并兼容未显式填写Kind的手工构造块
// 入参: blocks Word块序列, revMode 修订显示模式
// 返回: string 汇总纯文本
func docxStructuredBlocksPlainText(blocks []WordBlock, revMode string) string {
	var sb strings.Builder
	for _, blk := range blocks {
		switch resolveWordBlockKind(blk) {
		case "paragraph":
			if blk.Paragraph != nil {
				if sb.Len() > 0 {
					sb.WriteByte('\n')
				}
				sb.WriteString(docxParagraphPlainTextWithMode(blk.Paragraph, revMode))
			}
		case "table":
			if blk.Table != nil {
				for _, row := range blk.Table.Rows {
					if sb.Len() > 0 {
						sb.WriteByte('\n')
					}
					firstCell := true
					for _, cell := range row.Cells {
						if cell.VMergeContinue {
							continue
						}
						if !firstCell {
							sb.WriteByte('\t')
						}
						firstCell = false
						sb.WriteString(strings.ReplaceAll(docxStructuredBlocksPlainText(cell.Blocks, revMode), "\n", " "))
					}
				}
			}
		case "sdt":
			if blk.SDT != nil && len(blk.SDT.Blocks) > 0 {
				if st := docxStructuredBlocksPlainText(blk.SDT.Blocks, revMode); st != "" {
					if sb.Len() > 0 {
						sb.WriteByte('\n')
					}
					sb.WriteString(st)
				}
			}
		case "altChunk":
			if blk.AltChunk != nil && len(blk.AltChunk.Blocks) > 0 {
				if st := docxStructuredBlocksPlainText(blk.AltChunk.Blocks, revMode); st != "" {
					if sb.Len() > 0 {
						sb.WriteByte('\n')
					}
					sb.WriteString(st)
				}
			}
		}
	}
	return sb.String()
}

// docxParagraphNonMathTextWithMode 提取DOCX段落中除OMML数学公式外的可见纯文本与首条超链接，避免与独立math语义块重复
// 入参: p Word段落指针, revMode 修订显示模式
// 返回: string 不含公式的纯文本, string 段落中发现的首条超链接URI
func docxParagraphNonMathTextWithMode(p *WordParagraph, revMode string) (string, string) {
	if p == nil {
		return "", ""
	}
	var sb strings.Builder
	firstLink := ""
	if p.ListLabel != "" {
		sb.WriteString(p.ListLabel)
		if p.ListSuffix == "tab" && !strings.HasSuffix(p.ListLabel, "\t") && !strings.HasSuffix(p.ListLabel, " ") {
			sb.WriteByte(' ')
		}
	}
	var visitRuns func(runs []WordRun)
	visitRuns = func(runs []WordRun) {
		for _, r := range runs {
			if !docxRunVisible(r, revMode) {
				continue
			}
			if firstLink == "" && r.LinkURI != "" {
				firstLink = r.LinkURI
			}
			if r.SDT != nil {
				visitRuns(r.SDT.Runs)
				continue
			}
			if r.Tab || r.PosTab != nil {
				sb.WriteByte('\t')
			}
			if r.Text != "" {
				sb.WriteString(r.Text)
			}
			if r.Ruby != nil {
				for _, br := range r.Ruby.Base {
					sb.WriteString(br.Text)
				}
			}
			if r.Break || r.PageBreak || r.ColumnBreak {
				sb.WriteByte('\n')
			}
		}
	}
	visitRuns(p.Runs)
	return strings.TrimSpace(sb.String()), firstLink
}

// appendDOCXShapeStructuredBlocksWithDepth 按指定嵌套深度上限递归从WordShape及其子对象提取语义块并传播SmartArt错误
// 入参: sh Word形状指针, revMode 修订显示模式, loc 位置标识, maxDepth XML最大嵌套深度, out 语义块输出切片指针
// 返回: error SmartArt内MCE或深度超限错误
func appendDOCXShapeStructuredBlocksWithDepth(sh *WordShape, revMode, loc string, maxDepth int, out *[]StructuredBlock) error {
	if sh == nil {
		return nil
	}
	if len(sh.Blocks) > 0 {
		if err := appendDOCXStructuredBlocksWithDepth(sh.Blocks, revMode, loc, maxDepth, out); err != nil {
			return err
		}
	}
	for _, ch := range sh.ChildCharts {
		if ch != nil {
			txt := summarizeChartForStructuredBlock(ch.Chart)
			if txt == "" {
				txt = strings.TrimSpace(ch.Alt)
			}
			if txt != "" {
				*out = append(*out, StructuredBlock{Type: "chart", Text: txt, Location: loc})
			}
		}
	}
	for _, sa := range sh.ChildSmartArts {
		if sa != nil {
			txt, err := extractSmartArtPartsPlainTextWithDepth(sa.Parts, maxDepth)
			if err != nil {
				return err
			}
			if txt == "" {
				txt = strings.TrimSpace(sa.Alt)
			}
			if txt != "" {
				*out = append(*out, StructuredBlock{Type: "smartart", Text: txt, Location: loc})
			}
		}
	}
	for _, img := range sh.ChildImages {
		if img != nil {
			if alt := strings.TrimSpace(img.Alt); alt != "" {
				*out = append(*out, StructuredBlock{Type: "image", Text: alt, Location: loc})
			}
		}
	}
	for _, child := range sh.Children {
		if err := appendDOCXShapeStructuredBlocksWithDepth(child, revMode, loc, maxDepth, out); err != nil {
			return err
		}
	}
	return nil
}

// appendDOCXStructuredBlocks 递归遍历WordBlock序列提取标题、段落、列表、合并格对齐表格、数学公式、图表、SmartArt与图像Alt语义块
// 入参: blocks Word块序列, revMode 修订显示模式, loc 位置标识, out 语义块输出切片指针
func appendDOCXStructuredBlocks(blocks []WordBlock, revMode, loc string, out *[]StructuredBlock) {
	_ = appendDOCXStructuredBlocksWithDepth(blocks, revMode, loc, 0, out)
}

// appendDOCXStructuredBlocksWithDepth 按指定嵌套深度上限递归遍历WordBlock序列提取统一语义块并传播SmartArt内MCE错误
// 入参: blocks Word块序列, revMode 修订显示模式, loc 位置标识, maxDepth XML最大嵌套深度, out 语义块输出切片指针
// 返回: error SmartArt内MCE或深度超限错误
func appendDOCXStructuredBlocksWithDepth(blocks []WordBlock, revMode, loc string, maxDepth int, out *[]StructuredBlock) error {
	for _, blk := range blocks {
		switch resolveWordBlockKind(blk) {
		case "paragraph":
			p := blk.Paragraph
			if p == nil {
				continue
			}
			if p.MathPara != nil {
				*out = append(*out, StructuredBlock{
					Type:     "math",
					Text:     strings.TrimSpace(p.MathPara.PlainText()),
					Location: loc,
					MathXML:  string(p.MathPara.RawXML),
				})
			}
			var visitRunObjects func(runs []WordRun) error
			visitRunObjects = func(runs []WordRun) error {
				for _, run := range runs {
					if !docxRunVisible(run, revMode) {
						continue
					}
					if run.SDT != nil {
						if err := visitRunObjects(run.SDT.Runs); err != nil {
							return err
						}
						continue
					}
					if run.Math != nil {
						*out = append(*out, StructuredBlock{
							Type:     "math",
							Text:     strings.TrimSpace(run.Math.PlainText()),
							Location: loc,
							MathXML:  string(run.Math.RawXML),
						})
					}
					if run.Chart != nil {
						txt := summarizeChartForStructuredBlock(run.Chart.Chart)
						if txt == "" {
							txt = strings.TrimSpace(run.Chart.Alt)
						}
						if txt != "" {
							*out = append(*out, StructuredBlock{Type: "chart", Text: txt, Location: loc})
						}
					}
					if run.SmartArt != nil {
						txt, err := extractSmartArtPartsPlainTextWithDepth(run.SmartArt.Parts, maxDepth)
						if err != nil {
							return err
						}
						if txt == "" {
							txt = strings.TrimSpace(run.SmartArt.Alt)
						}
						if txt != "" {
							*out = append(*out, StructuredBlock{Type: "smartart", Text: txt, Location: loc})
						}
					}
					if run.Shape != nil {
						if err := appendDOCXShapeStructuredBlocksWithDepth(run.Shape, revMode, loc, maxDepth, out); err != nil {
							return err
						}
					}
					if run.Image != nil {
						if alt := strings.TrimSpace(run.Image.Alt); alt != "" {
							*out = append(*out, StructuredBlock{Type: "image", Text: alt, Location: loc})
						}
					}
					if run.VML != nil && len(run.VML.textBoxes) > 0 {
						seenTB := make(map[string]bool, len(run.VML.textBoxes))
						for _, k := range run.VML.textBoxOrder {
							if blks, ok := run.VML.textBoxes[k]; ok && !seenTB[k] {
								seenTB[k] = true
								if err := appendDOCXStructuredBlocksWithDepth(blks, revMode, loc, maxDepth, out); err != nil {
									return err
								}
							}
						}
						if len(seenTB) < len(run.VML.textBoxes) {
							remKeys := make([]string, 0, len(run.VML.textBoxes)-len(seenTB))
							for k := range run.VML.textBoxes {
								if !seenTB[k] {
									remKeys = append(remKeys, k)
								}
							}
							sort.Strings(remKeys)
							for _, k := range remKeys {
								if err := appendDOCXStructuredBlocksWithDepth(run.VML.textBoxes[k], revMode, loc, maxDepth, out); err != nil {
									return err
								}
							}
						}
					}
				}
				return nil
			}
			txt, linkURI := docxParagraphNonMathTextWithMode(p, revMode)
			emitParaBlock := func() {
				if txt == "" {
					return
				}
				if p.OutlineLevel > 0 {
					*out = append(*out, StructuredBlock{
						Type:     "heading",
						Text:     txt,
						Level:    p.OutlineLevel,
						Location: loc,
						LinkURI:  linkURI,
					})
				} else if p.ListID > 0 || p.ListLabel != "" {
					*out = append(*out, StructuredBlock{
						Type:     "list",
						Text:     txt,
						Level:    p.ListLevel + 1,
						Location: loc,
						LinkURI:  linkURI,
						ListItem: p.ListLabel,
					})
				} else {
					*out = append(*out, StructuredBlock{
						Type:     "paragraph",
						Text:     txt,
						Location: loc,
						LinkURI:  linkURI,
					})
				}
			}
			textBeforeObj := false
			for _, run := range p.Runs {
				if !docxRunVisible(run, revMode) {
					continue
				}
				if run.Math != nil || run.Chart != nil || run.SmartArt != nil || run.Shape != nil || run.Image != nil || run.VML != nil {
					break
				}
				if strings.TrimSpace(run.Text) != "" {
					textBeforeObj = true
					break
				}
			}
			if textBeforeObj {
				emitParaBlock()
				if err := visitRunObjects(p.Runs); err != nil {
					return err
				}
			} else {
				if err := visitRunObjects(p.Runs); err != nil {
					return err
				}
				emitParaBlock()
			}
		case "table":
			tbl := blk.Table
			if tbl == nil || len(tbl.Rows) == 0 {
				continue
			}
			numCols := len(tbl.ColWidths)
			for _, row := range tbl.Rows {
				c := max(row.GridBefore, 0)
				for _, cell := range row.Cells {
					span := cell.ColSpan
					if span < 1 {
						span = 1
					}
					c += span
				}
				if c > numCols {
					numCols = c
				}
			}
			if numCols <= 0 {
				continue
			}
			var headers []string
			rows := make([][]string, len(tbl.Rows))
			rowSpans := make([][]int, len(tbl.Rows))
			colSpans := make([][]int, len(tbl.Rows))
			hasMerge := false
			vMergeAnchorRow := make([]int, numCols)
			vMergeAnchorCol := make([]int, numCols)
			for ci := range vMergeAnchorRow {
				vMergeAnchorRow[ci] = -1
				vMergeAnchorCol[ci] = -1
			}
			var sb strings.Builder
			for ri, row := range tbl.Rows {
				cells := make([]string, numCols)
				rs := make([]int, numCols)
				cs := make([]int, numCols)
				col := max(row.GridBefore, 0)
				for _, cell := range row.Cells {
					span := cell.ColSpan
					if span < 1 {
						span = 1
					}
					if span > 1 {
						hasMerge = true
					}
					if col >= numCols {
						break
					}
					if col+span > numCols {
						span = numCols - col
					}
					if cell.VMergeContinue {
						hasMerge = true
						if ar := vMergeAnchorRow[col]; ar >= 0 && ar < ri {
							if ac := vMergeAnchorCol[col]; ac >= 0 && ac < numCols {
								if need := ri - ar + 1; need > rowSpans[ar][ac] {
									rowSpans[ar][ac] = need
								}
							}
						}
					} else {
						cells[col] = strings.TrimSpace(docxStructuredBlocksPlainText(cell.Blocks, revMode))
						rs[col] = max(cell.RowSpan, 1)
						if rs[col] > 1 {
							hasMerge = true
						}
						cs[col] = span
						for k := col; k < col+span; k++ {
							vMergeAnchorRow[k] = ri
							vMergeAnchorCol[k] = col
						}
					}
					col += span
				}
				for ci := col; ci < numCols; ci++ {
					vMergeAnchorRow[ci] = -1
					vMergeAnchorCol[ci] = -1
				}
				if ri == 0 && row.IsHeader {
					headers = append([]string(nil), cells...)
				}
				rows[ri] = cells
				rowSpans[ri] = rs
				colSpans[ri] = cs
				if sb.Len() > 0 {
					sb.WriteByte('\n')
				}
				sb.WriteString(strings.Join(cells, "\t"))
			}
			dataRows := rows
			bodyRowSpans := rowSpans
			bodyColSpans := colSpans
			if len(headers) > 0 {
				if len(rows) > 1 {
					dataRows = rows[1:]
					bodyRowSpans = rowSpans[1:]
					bodyColSpans = colSpans[1:]
				} else {
					dataRows = nil
					bodyRowSpans = nil
					bodyColSpans = nil
				}
			}
			tb := StructuredBlock{
				Type:     "table",
				Text:     sb.String(),
				Location: loc,
				Headers:  headers,
				Rows:     dataRows,
			}
			if hasMerge && len(dataRows) > 0 {
				tb.RowSpans = bodyRowSpans
				tb.ColSpans = bodyColSpans
			}
			*out = append(*out, tb)
		case "sdt":
			if blk.SDT != nil {
				if err := appendDOCXStructuredBlocksWithDepth(blk.SDT.Blocks, revMode, loc, maxDepth, out); err != nil {
					return err
				}
			}
		case "altChunk":
			if blk.AltChunk != nil {
				if err := appendDOCXStructuredBlocksWithDepth(blk.AltChunk.Blocks, revMode, loc, maxDepth, out); err != nil {
					return err
				}
			}
		}
	}
	return nil
}

// extractDOCXStructuredBlocks 从WordDocument提取页眉、正文、页脚、脚注、尾注与批注语义块
// 入参: doc Word文档模型
// 返回: []StructuredBlock 统一结构化语义块列表
func extractDOCXStructuredBlocks(doc *WordDocument) []StructuredBlock {
	blocks, _ := extractDOCXStructuredBlocksWithDepth(doc, 0)
	return blocks
}

// extractDOCXStructuredBlocksWithDepth 按指定嵌套深度上限从WordDocument提取统一结构化语义块并传播SmartArt内MCE错误
// 入参: doc Word文档模型, maxDepth XML最大嵌套深度上限（<0不限，0采用默认值）
// 返回: []StructuredBlock 统一结构化语义块列表, error MCE校验或深度超限错误
func extractDOCXStructuredBlocksWithDepth(doc *WordDocument, maxDepth int) ([]StructuredBlock, error) {
	if doc == nil {
		return nil, nil
	}
	var out []StructuredBlock
	seenHF := make(map[*WordHeaderFooter]bool)
	emitHF := func(kind, loc string, hf *WordHeaderFooter) {
		if hf == nil || seenHF[hf] {
			return
		}
		seenHF[hf] = true
		txt := strings.TrimSpace(docxStructuredBlocksPlainText(hf.Blocks, doc.RevisionMode))
		if txt == "" {
			return
		}
		out = append(out, StructuredBlock{
			Type:     kind,
			Text:     txt,
			Location: loc,
		})
	}
	for si, sec := range doc.Sections {
		if sec == nil {
			continue
		}
		secLoc := fmt.Sprintf("section:%d", si+1)
		emitHF("header", secLoc+"/header", sec.Header)
		emitHF("header", secLoc+"/firstHeader", sec.FirstHeader)
		emitHF("header", secLoc+"/evenHeader", sec.EvenHeader)
		if err := appendDOCXStructuredBlocksWithDepth(sec.Blocks, doc.RevisionMode, secLoc, maxDepth, &out); err != nil {
			return nil, err
		}
		emitHF("footer", secLoc+"/footer", sec.Footer)
		emitHF("footer", secLoc+"/firstFooter", sec.FirstFooter)
		emitHF("footer", secLoc+"/evenFooter", sec.EvenFooter)
	}
	for _, fn := range doc.Footnotes {
		if fn.Type == "separator" || fn.Type == "continuationSeparator" || fn.Type == "continuationNotice" {
			continue
		}
		txt := strings.TrimSpace(docxStructuredBlocksPlainText(fn.Blocks, doc.RevisionMode))
		if txt == "" {
			continue
		}
		out = append(out, StructuredBlock{
			Type:     "footnote",
			Text:     txt,
			Location: fmt.Sprintf("footnote:%d", fn.ID),
		})
	}
	for _, en := range doc.Endnotes {
		if en.Type == "separator" || en.Type == "continuationSeparator" || en.Type == "continuationNotice" {
			continue
		}
		txt := strings.TrimSpace(docxStructuredBlocksPlainText(en.Blocks, doc.RevisionMode))
		if txt == "" {
			continue
		}
		out = append(out, StructuredBlock{
			Type:     "endnote",
			Text:     txt,
			Location: fmt.Sprintf("endnote:%d", en.ID),
		})
	}
	for _, c := range doc.Comments {
		txt := strings.TrimSpace(docxStructuredBlocksPlainText(c.Blocks, doc.RevisionMode))
		if txt == "" {
			continue
		}
		out = append(out, StructuredBlock{
			Type:     "comment",
			Text:     txt,
			Author:   c.Author,
			Date:     c.Date,
			Location: fmt.Sprintf("comment:%d", c.ID),
		})
	}
	return out, nil
}

// extractXLSXStructuredBlocks 从Workbook提取各工作表的页眉、数据表（含合并跨度与隐藏标记）、图表、透视表、图片Alt、形状文本/公式、页脚与单元格批注语义块
// 入参: wb Excel工作簿模型
// 返回: []StructuredBlock 统一结构化语义块列表
func extractXLSXStructuredBlocks(wb *Workbook) []StructuredBlock {
	if wb == nil {
		return nil
	}
	var out []StructuredBlock
	for _, s := range wb.Sheets {
		if s == nil {
			continue
		}
		isHidden := s.Hidden || s.VeryHidden
		hf := s.PageSetup.HeaderFooter
		for _, hdr := range []string{hf.OddHeader, hf.EvenHeader, hf.FirstHeader} {
			if txt := strings.TrimSpace(hdr); txt != "" {
				out = append(out, StructuredBlock{Type: "header", Text: txt, Location: s.Name, Hidden: isHidden})
			}
		}
		if len(s.Rows) > 0 {
			cellText := func(cell Cell) string {
				val := strings.TrimSpace(cell.Text)
				if val == "" {
					val = strings.TrimSpace(cell.Raw)
				}
				return val
			}
			rowIdxs := make([]int, 0, len(s.Rows))
			usedColSet := make(map[int]struct{})
			maxCol := -1
			totalNonEmpty := 0
			firstFormula := ""
			firstLink := ""
			for rIdx, cols := range s.Rows {
				rowHas := false
				for cIdx, cell := range cols {
					if cIdx < 0 {
						continue
					}
					if firstFormula == "" && strings.TrimSpace(cell.Formula) != "" {
						firstFormula = strings.TrimSpace(cell.Formula)
					}
					if firstLink == "" && strings.TrimSpace(cell.LinkURI) != "" {
						firstLink = strings.TrimSpace(cell.LinkURI)
					}
					if cellText(cell) != "" {
						rowHas = true
						totalNonEmpty++
						usedColSet[cIdx] = struct{}{}
						if cIdx > maxCol {
							maxCol = cIdx
						}
					}
				}
				if rowHas {
					rowIdxs = append(rowIdxs, rIdx)
				}
			}
			sort.Ints(rowIdxs)
			if len(rowIdxs) > 0 && len(usedColSet) > 0 {
				rowSet := make(map[int]bool, len(rowIdxs))
				for _, rIdx := range rowIdxs {
					rowSet[rIdx] = true
				}
				for _, mr := range s.Merges {
					if mr.StartRow < 0 || mr.StartCol < 0 || mr.EndRow < mr.StartRow || mr.EndCol < mr.StartCol {
						continue
					}
					if !rowSet[mr.StartRow] {
						continue
					}
					if _, hasStartCol := usedColSet[mr.StartCol]; !hasStartCol {
						continue
					}
					if mr.EndCol > maxCol {
						maxCol = mr.EndCol
					}
					for rr := mr.StartRow + 1; rr <= mr.EndRow; rr++ {
						if !rowSet[rr] {
							rowSet[rr] = true
							rowIdxs = append(rowIdxs, rr)
						}
					}
				}
				sort.Ints(rowIdxs)
				rows := make([][]string, 0, len(rowIdxs))
				var sb strings.Builder
				gridLimit := max(int64(totalNonEmpty)*16, int64(1<<18))
				useDensePerRow := int64(len(usedColSet)) > gridLimit/int64(len(rowIdxs))
				var colList []int
				if useDensePerRow {
					for _, rIdx := range rowIdxs {
						colMap := s.Rows[rIdx]
						rowCols := make([]int, 0, len(colMap))
						for cIdx, cell := range colMap {
							if cIdx >= 0 && cellText(cell) != "" {
								rowCols = append(rowCols, cIdx)
							}
						}
						sort.Ints(rowCols)
						rowVals := make([]string, len(rowCols))
						for i, cIdx := range rowCols {
							rowVals[i] = cellText(colMap[cIdx])
						}
						rows = append(rows, rowVals)
						if sb.Len() > 0 {
							sb.WriteByte('\n')
						}
						sb.WriteString(strings.Join(rowVals, "\t"))
					}
				} else {
					if int64(maxCol+1) <= gridLimit/int64(len(rowIdxs)) {
						colList = make([]int, maxCol+1)
						for i := range colList {
							colList[i] = i
						}
					} else {
						colList = make([]int, 0, len(usedColSet))
						for cIdx := range usedColSet {
							colList = append(colList, cIdx)
						}
						sort.Ints(colList)
					}
					for _, rIdx := range rowIdxs {
						colMap := s.Rows[rIdx]
						rowVals := make([]string, len(colList))
						for i, cIdx := range colList {
							if cell, ok := colMap[cIdx]; ok {
								rowVals[i] = cellText(cell)
							}
						}
						rows = append(rows, rowVals)
						if sb.Len() > 0 {
							sb.WriteByte('\n')
						}
						sb.WriteString(strings.Join(rowVals, "\t"))
					}
				}
				if len(rows) > 0 {
					var headers []string
					dataRows := rows
					if len(rows) > 1 {
						headers = append([]string(nil), rows[0]...)
						dataRows = rows[1:]
					}
					tb := StructuredBlock{
						Type:     "table",
						Text:     sb.String(),
						Location: s.Name,
						Hidden:   isHidden,
						LinkURI:  firstLink,
						Formula:  firstFormula,
						Headers:  headers,
						Rows:     dataRows,
					}
					if !useDensePerRow && len(s.Merges) > 0 && len(colList) > 0 {
						rowMap := make(map[int]int, len(rowIdxs))
						for ri, rIdx := range rowIdxs {
							rowMap[rIdx] = ri
						}
						colMapIdx := make(map[int]int, len(colList))
						for ci, cIdx := range colList {
							colMapIdx[cIdx] = ci
						}
						rowSpans := make([][]int, len(rows))
						colSpans := make([][]int, len(rows))
						for ri := range rows {
							rowSpans[ri] = make([]int, len(colList))
							colSpans[ri] = make([]int, len(colList))
							for ci := range colList {
								rowSpans[ri][ci] = 1
								colSpans[ri][ci] = 1
							}
						}
						hasSpan := false
						for _, mr := range s.Merges {
							rSpan := mr.EndRow - mr.StartRow + 1
							cSpan := mr.EndCol - mr.StartCol + 1
							if rSpan <= 1 && cSpan <= 1 {
								continue
							}
							ri, rOK := rowMap[mr.StartRow]
							ci, cOK := colMapIdx[mr.StartCol]
							if !rOK || !cOK {
								continue
							}
							hasSpan = true
							rowSpans[ri][ci] = rSpan
							colSpans[ri][ci] = cSpan
							for rr := mr.StartRow; rr <= mr.EndRow; rr++ {
								rPos, okR := rowMap[rr]
								if !okR {
									continue
								}
								for cc := mr.StartCol; cc <= mr.EndCol; cc++ {
									if rr == mr.StartRow && cc == mr.StartCol {
										continue
									}
									if cPos, okC := colMapIdx[cc]; okC {
										rowSpans[rPos][cPos] = 0
										colSpans[rPos][cPos] = 0
									}
								}
							}
						}
						if hasSpan && len(dataRows) > 0 {
							if len(headers) > 0 {
								tb.RowSpans = rowSpans[1:]
								tb.ColSpans = colSpans[1:]
							} else {
								tb.RowSpans = rowSpans
								tb.ColSpans = colSpans
							}
						}
					}
					out = append(out, tb)
				}
			}
		}
		for _, ch := range s.Charts {
			txt := summarizeChartForStructuredBlock(ch.Chart)
			if txt == "" {
				txt = strings.TrimSpace(ch.Name)
			}
			if txt != "" {
				out = append(out, StructuredBlock{
					Type:     "chart",
					Text:     txt,
					Location: s.Name,
					Hidden:   isHidden,
				})
			}
		}
		for _, pt := range s.PivotTables {
			var parts []string
			if name := strings.TrimSpace(pt.Name); name != "" {
				parts = append(parts, name)
			}
			if pt.SourceSheet != "" || pt.SourceRef != "" {
				parts = append(parts, strings.TrimSpace(pt.SourceSheet+"!"+pt.SourceRef))
			} else if pt.SourceTable != "" {
				parts = append(parts, strings.TrimSpace(pt.SourceTable))
			}
			if txt := strings.Join(parts, " "); txt != "" {
				out = append(out, StructuredBlock{
					Type:     "pivot",
					Text:     txt,
					Location: s.Name,
					Hidden:   isHidden,
				})
			}
		}
		for _, img := range s.Images {
			if alt := strings.TrimSpace(img.Alt); alt != "" {
				out = append(out, StructuredBlock{
					Type:     "image",
					Text:     alt,
					Location: s.Name,
					Hidden:   isHidden,
				})
			}
		}
		for _, sh := range s.Shapes {
			if sh.MathFormula != nil {
				out = append(out, StructuredBlock{
					Type:     "math",
					Text:     strings.TrimSpace(sh.MathFormula.PlainText()),
					Location: s.Name,
					Hidden:   isHidden,
					MathXML:  string(sh.MathFormula.RawXML),
				})
			}
			if txt := strings.TrimSpace(sh.Text); txt != "" {
				out = append(out, StructuredBlock{
					Type:     "paragraph",
					Text:     txt,
					Location: s.Name,
					Hidden:   isHidden,
				})
			}
		}
		for _, ftr := range []string{hf.OddFooter, hf.EvenFooter, hf.FirstFooter} {
			if txt := strings.TrimSpace(ftr); txt != "" {
				out = append(out, StructuredBlock{Type: "footer", Text: txt, Location: s.Name, Hidden: isHidden})
			}
		}
		for _, c := range s.Comments {
			txt := strings.TrimSpace(c.Text)
			if txt == "" {
				continue
			}
			out = append(out, StructuredBlock{
				Type:     "comment",
				Text:     txt,
				Author:   c.Author,
				Date:     c.Date,
				Location: s.Name + "!" + xlsxFormatCellRef(c.Row, c.Col),
				Hidden:   isHidden,
			})
		}
	}
	return out
}

// slideParagraphPlainText 汇总幻灯片段落中全部Run的纯文本内容
// 入参: p 幻灯片段落
// 返回: string 拼接后的纯文本
func slideParagraphPlainText(p SlideParagraph) string {
	var sb strings.Builder
	for _, r := range p.Runs {
		if r.Text != "" {
			sb.WriteString(r.Text)
		} else if r.Math != nil {
			sb.WriteString(r.Math.PlainText())
		}
	}
	return strings.TrimSpace(sb.String())
}

// slideParagraphNonMathText 提取幻灯片段落中不含数学公式的纯文本与首条超链接，避免与独立math语义块重复
// 入参: p 幻灯片段落
// 返回: string 非公式纯文本, string 段落首条超链接URI
func slideParagraphNonMathText(p SlideParagraph) (string, string) {
	var sb strings.Builder
	firstLink := ""
	for _, r := range p.Runs {
		if firstLink == "" && r.LinkURI != "" {
			firstLink = r.LinkURI
		}
		if r.Math != nil {
			continue
		}
		if r.Text != "" {
			sb.WriteString(r.Text)
		}
	}
	return strings.TrimSpace(sb.String()), firstLink
}

// sortSlideElementsVisualOrder 按标题优先及视觉坐标(Y升序、X升序)稳定重排幻灯片元素列表
// 入参: elems 原始幻灯片元素切片
// 返回: []*SlideElement 按阅读视觉顺序排序后的切片副本
func sortSlideElementsVisualOrder(elems []*SlideElement) []*SlideElement {
	if len(elems) <= 1 {
		return elems
	}
	type indexedElem struct {
		el    *SlideElement
		prio  int
		y     float64
		x     float64
		order int
	}
	items := make([]indexedElem, len(elems))
	for i, el := range elems {
		prio := 2
		y, x := 0.0, 0.0
		if el != nil {
			ph := strings.ToLower(strings.TrimSpace(el.Placeholder))
			if ph == "title" || ph == "ctrtitle" {
				prio = 0
			} else if ph == "subtitle" {
				prio = 1
			} else if ph == "ftr" || ph == "sldnum" || ph == "dt" {
				prio = 3
			}
			y = el.Bounds.Min.Y
			x = el.Bounds.Min.X
		}
		items[i] = indexedElem{el: el, prio: prio, y: y, x: x, order: i}
	}
	sort.SliceStable(items, func(i, j int) bool {
		if items[i].prio != items[j].prio {
			return items[i].prio < items[j].prio
		}
		if math.Abs(items[i].y-items[j].y) > 8.0 {
			return items[i].y < items[j].y
		}
		if math.Abs(items[i].x-items[j].x) > 8.0 {
			return items[i].x < items[j].x
		}
		return items[i].order < items[j].order
	})
	out := make([]*SlideElement, len(items))
	for i, it := range items {
		out[i] = it.el
	}
	return out
}

// appendPPTXSlideStructuredBlocksWithDepth 按指定嵌套深度上限递归遍历幻灯片元素提取统一语义块并传播SmartArt内MCE错误
// 入参: elems 幻灯片元素列表, loc 幻灯片位置标识, page 1基幻灯片页码, slideHidden 所属幻灯片是否隐藏, maxDepth XML最大嵌套深度, out 语义块输出切片指针
// 返回: error SmartArt内MCE或深度超限错误
func appendPPTXSlideStructuredBlocksWithDepth(elems []*SlideElement, loc string, page int, slideHidden bool, maxDepth int, out *[]StructuredBlock) error {
	ordered := sortSlideElementsVisualOrder(elems)
	for _, el := range ordered {
		if el == nil || el.Hidden {
			continue
		}
		if len(el.Children) > 0 {
			childPtrs := make([]*SlideElement, len(el.Children))
			for i := range el.Children {
				childPtrs[i] = &el.Children[i]
			}
			if err := appendPPTXSlideStructuredBlocksWithDepth(childPtrs, loc, page, slideHidden, maxDepth, out); err != nil {
				return err
			}
		}
		if el.Chart != nil {
			txt := summarizeChartForStructuredBlock(el.Chart)
			if txt == "" {
				txt = strings.TrimSpace(el.Alt)
			}
			if txt != "" {
				*out = append(*out, StructuredBlock{
					Type:     "chart",
					Text:     txt,
					Location: loc,
					Page:     page,
					Hidden:   slideHidden,
					LinkURI:  el.LinkURI,
				})
			}
		}
		if el.SmartArt != nil {
			txt, err := extractSmartArtPartsPlainTextWithDepth(el.SmartArt, maxDepth)
			if err != nil {
				return err
			}
			if txt == "" {
				txt = strings.TrimSpace(el.Alt)
			}
			if txt != "" {
				*out = append(*out, StructuredBlock{
					Type:     "smartart",
					Text:     txt,
					Location: loc,
					Page:     page,
					Hidden:   slideHidden,
					LinkURI:  el.LinkURI,
				})
			}
		}
		if el.Table != nil && len(el.Table.Rows) > 0 {
			var headers []string
			rows := make([][]string, 0, len(el.Table.Rows))
			rowSpans := make([][]int, 0, len(el.Table.Rows))
			colSpans := make([][]int, 0, len(el.Table.Rows))
			hasMerge := false
			var sb strings.Builder
			for ri, row := range el.Table.Rows {
				cells := make([]string, 0, len(row))
				rs := make([]int, 0, len(row))
				cs := make([]int, 0, len(row))
				for _, cell := range row {
					if cell.Merged {
						hasMerge = true
						cells = append(cells, "")
						rs = append(rs, 0)
						cs = append(cs, 0)
						continue
					}
					txt := strings.TrimSpace(cell.Text)
					if txt == "" && len(cell.Paragraphs) > 0 {
						var cb strings.Builder
						for _, cp := range cell.Paragraphs {
							if pt := slideParagraphPlainText(cp); pt != "" {
								if cb.Len() > 0 {
									cb.WriteByte('\n')
								}
								cb.WriteString(pt)
							}
						}
						txt = cb.String()
					}
					rSpan := max(cell.RowSpan, 1)
					cSpan := max(cell.ColSpan, 1)
					if rSpan > 1 || cSpan > 1 {
						hasMerge = true
					}
					cells = append(cells, txt)
					rs = append(rs, rSpan)
					cs = append(cs, cSpan)
				}
				if ri == 0 && el.Table.FirstRow {
					headers = append([]string(nil), cells...)
				}
				rows = append(rows, cells)
				rowSpans = append(rowSpans, rs)
				colSpans = append(colSpans, cs)
				if sb.Len() > 0 {
					sb.WriteByte('\n')
				}
				sb.WriteString(strings.Join(cells, "\t"))
			}
			dataRows := rows
			bodyRowSpans := rowSpans
			bodyColSpans := colSpans
			if len(headers) > 0 {
				if len(rows) > 1 {
					dataRows = rows[1:]
					bodyRowSpans = rowSpans[1:]
					bodyColSpans = colSpans[1:]
				} else {
					dataRows = nil
					bodyRowSpans = nil
					bodyColSpans = nil
				}
			}
			tb := StructuredBlock{
				Type:     "table",
				Text:     sb.String(),
				Location: loc,
				Page:     page,
				Hidden:   slideHidden,
				Headers:  headers,
				Rows:     dataRows,
			}
			if hasMerge && len(dataRows) > 0 {
				tb.RowSpans = bodyRowSpans
				tb.ColSpans = bodyColSpans
			}
			*out = append(*out, tb)
		}
		if el.Kind == "image" && el.Chart == nil && el.SmartArt == nil {
			if alt := strings.TrimSpace(el.Alt); alt != "" {
				*out = append(*out, StructuredBlock{
					Type:     "image",
					Text:     alt,
					Location: loc,
					Page:     page,
					Hidden:   slideHidden,
					LinkURI:  el.LinkURI,
				})
			}
		}
		ph := strings.ToLower(strings.TrimSpace(el.Placeholder))
		for _, para := range el.Paragraphs {
			for _, run := range para.Runs {
				if run.Math != nil {
					*out = append(*out, StructuredBlock{
						Type:     "math",
						Text:     strings.TrimSpace(run.Math.PlainText()),
						Location: loc,
						Page:     page,
						Hidden:   slideHidden,
						MathXML:  string(run.Math.RawXML),
					})
				}
			}
			txt, pLink := slideParagraphNonMathText(para)
			if txt == "" {
				continue
			}
			linkURI := pLink
			if linkURI == "" {
				linkURI = el.LinkURI
			}
			switch ph {
			case "title", "ctrtitle":
				*out = append(*out, StructuredBlock{Type: "heading", Text: txt, Level: 1, Location: loc, Page: page, Hidden: slideHidden, LinkURI: linkURI})
			case "subtitle":
				*out = append(*out, StructuredBlock{Type: "heading", Text: txt, Level: 2, Location: loc, Page: page, Hidden: slideHidden, LinkURI: linkURI})
			case "hdr":
				*out = append(*out, StructuredBlock{Type: "header", Text: txt, Location: loc, Page: page, Hidden: slideHidden, LinkURI: linkURI})
			case "ftr", "sldnum", "dt":
				*out = append(*out, StructuredBlock{Type: "footer", Text: txt, Location: loc, Page: page, Hidden: slideHidden, LinkURI: linkURI})
			default:
				if !para.BulletNone && (para.Bullet != "" || para.BulletAutoType != "") {
					*out = append(*out, StructuredBlock{
						Type:     "list",
						Text:     txt,
						Level:    max(para.Level, 0) + 1,
						Location: loc,
						Page:     page,
						Hidden:   slideHidden,
						LinkURI:  linkURI,
						ListItem: para.Bullet,
					})
				} else {
					lvl := 0
					if para.Level > 0 {
						lvl = para.Level + 1
					}
					*out = append(*out, StructuredBlock{
						Type:     "paragraph",
						Text:     txt,
						Level:    lvl,
						Location: loc,
						Page:     page,
						Hidden:   slideHidden,
						LinkURI:  linkURI,
					})
				}
			}
		}
	}
	return nil
}

// appendPPTXCommentsStructuredBlocks 递归展开幻灯片传统与线程批注（含回复）为统一语义块
// 入参: comments 幻灯片批注列表, loc 幻灯片位置标识, page 1基幻灯片页码, slideHidden 所属幻灯片是否隐藏, out 语义块输出切片指针
func appendPPTXCommentsStructuredBlocks(comments []SlideComment, loc string, page int, slideHidden bool, out *[]StructuredBlock) {
	for _, c := range comments {
		txt := strings.TrimSpace(c.Text)
		if txt == "" && len(c.Paragraphs) > 0 {
			var sb strings.Builder
			for _, p := range c.Paragraphs {
				if pt := slideParagraphPlainText(p); pt != "" {
					if sb.Len() > 0 {
						sb.WriteByte('\n')
					}
					sb.WriteString(pt)
				}
			}
			txt = sb.String()
		}
		if txt != "" {
			*out = append(*out, StructuredBlock{
				Type:     "comment",
				Text:     txt,
				Author:   c.Author,
				Date:     c.Date,
				Location: loc,
				Page:     page,
				Hidden:   slideHidden,
			})
		}
		if len(c.Replies) > 0 {
			appendPPTXCommentsStructuredBlocks(c.Replies, loc, page, slideHidden, out)
		}
	}
}

// extractPPTXStructuredBlocks 从Presentation提取全部幻灯片的正文、图表、SmartArt、表格、公式、备注、批注与隐藏标记语义块
// 入参: pres PowerPoint演示文稿模型
// 返回: []StructuredBlock 统一结构化语义块列表
func extractPPTXStructuredBlocks(pres *Presentation) []StructuredBlock {
	blocks, _ := extractPPTXStructuredBlocksWithDepth(pres, 0)
	return blocks
}

// extractPPTXStructuredBlocksWithDepth 按指定嵌套深度上限从Presentation提取全部幻灯片语义块并传播SmartArt内MCE错误
// 入参: pres PowerPoint演示文稿模型, maxDepth XML最大嵌套深度上限（<0不限，0采用默认值）
// 返回: []StructuredBlock 统一结构化语义块列表, error MCE校验或深度超限错误
func extractPPTXStructuredBlocksWithDepth(pres *Presentation, maxDepth int) ([]StructuredBlock, error) {
	if pres == nil {
		return nil, nil
	}
	var out []StructuredBlock
	for si, slide := range pres.Slides {
		if slide == nil {
			continue
		}
		pageNum := si + 1
		loc := fmt.Sprintf("slide:%d", pageNum)
		if err := appendPPTXSlideStructuredBlocksWithDepth(slide.Elements, loc, pageNum, slide.Hidden, maxDepth, &out); err != nil {
			return nil, err
		}
		notesTxt := strings.TrimSpace(slide.Notes)
		if notesTxt == "" && len(slide.NotesParagraphs) > 0 {
			var nb strings.Builder
			for _, np := range slide.NotesParagraphs {
				if pt := slideParagraphPlainText(np); pt != "" {
					if nb.Len() > 0 {
						nb.WriteByte('\n')
					}
					nb.WriteString(pt)
				}
			}
			notesTxt = nb.String()
		}
		if notesTxt == "" && len(slide.NotesElements) > 0 {
			var nb strings.Builder
			for _, nel := range slide.NotesElements {
				if nel == nil || nel.Hidden {
					continue
				}
				for _, np := range nel.Paragraphs {
					if pt := slideParagraphPlainText(np); pt != "" {
						if nb.Len() > 0 {
							nb.WriteByte('\n')
						}
						nb.WriteString(pt)
					}
				}
			}
			notesTxt = nb.String()
		}
		if notesTxt != "" {
			out = append(out, StructuredBlock{
				Type:     "notes",
				Text:     notesTxt,
				Location: loc + "/notes",
				Page:     pageNum,
				Hidden:   slide.Hidden,
			})
		}
		appendPPTXCommentsStructuredBlocks(slide.Comments, loc, pageNum, slide.Hidden, &out)
	}
	return out, nil
}

// cloneOutlineItems 递归深拷贝文档大纲目录树切片以避免共享内部缓存
// 入参: items 源大纲目录树切片
// 返回: []OutlineItem 独立深拷贝的大纲目录树切片
func cloneOutlineItems(items []OutlineItem) []OutlineItem {
	if len(items) == 0 {
		return nil
	}
	out := make([]OutlineItem, len(items))
	for i, item := range items {
		item.Children = cloneOutlineItems(item.Children)
		out[i] = item
	}
	return out
}

// validate 校验写出配置项之间是否存在互斥冲突或空加密凭据
// 返回: error 参数非法或互斥冲突错误
func (c writeConfig) validate() error {
	if c.stripMacros && len(c.vbaProject) > 0 {
		return fmt.Errorf("%w: WithStripMacros and WithVBAProject cannot be used together", ErrInvalidArgument)
	}
	if c.encrypted {
		if err := validateEncryptionCredentials(c.encryption); err != nil {
			return err
		}
	}
	return nil
}

// shouldPreserveOriginal 返回写出时是否默认透传源包未受管OPC部件与关系
// 返回: bool 是否保留未受管原始部件与关系
func (c writeConfig) shouldPreserveOriginal() bool {
	if !c.preserveOriginalSet {
		return true
	}
	return c.preserveOriginal
}

// effectiveDeterministicModTime 返回生效的确定性ZIP修改时间，零值回退至2000-01-01T00:00:00Z
// 返回: time.Time 生效的UTC修改时间
func (c writeConfig) effectiveDeterministicModTime() time.Time {
	if !c.deterministicModTime.IsZero() {
		return c.deterministicModTime.UTC()
	}
	return defaultDeterministicModTime
}

// needsStreamPostProcess 判断流式输出目标是否需要在FinishContext执行剥宏、隐私清理、确定性重排、变体、额外部件覆写、缩略图、VBA、Strict、属性清空或MIP后处理规范化重写
// 返回: bool 是否需要后处理重写
func (c writeConfig) needsStreamPostProcess() bool {
	return c.stripMacros || c.stripPrinterSettings || c.stripExternalLinks || c.deterministic || (c.hasProps && c.props.isZero()) || c.documentVariant != "" || len(c.vbaProject) > 0 || c.hasThumbnail || len(c.sensitivityLabels) > 0 || c.strictConformance || len(c.extraParts) > 0
}

// Format 返回识别到的OOXML文档格式标识（docx/xlsx/pptx）
// 返回: string 文档格式标识
func (r *Reader) Format() string {
	if r == nil {
		return ""
	}
	return r.format
}

// Variant 返回识别到的OOXML文档变体标识（document/template/macro/macroTemplate/show/macroShow/addin/slide/macroSlide）
// 返回: string 文档变体标识
func (r *Reader) Variant() string {
	if !r.acquireRead() {
		return ""
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return ""
	}
	return r.pkg.detectVariant()
}

// IsTemplate 判断当前OOXML文档是否为模板变体（.dotx/.dotm/.xltx/.xltm/.potx/.potm）
// 返回: bool 是否为模板文档
func (r *Reader) IsTemplate() bool {
	v := r.Variant()
	return v == "template" || v == "macroTemplate"
}

// IsStrictOOXML 判断当前文档是否使用ISO/IEC 29500 Strict OOXML命名空间与一致性规范
// 返回: bool 是否为Strict OOXML文档
func (r *Reader) IsStrictOOXML() bool {
	if !r.acquireRead() {
		return false
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return false
	}
	return r.pkg.isStrictOOXML()
}

// IsEncrypted 返回当前文档打开时是否经过MS-OFFCRYPTO解密
// 返回: bool 是否经过解密
func (r *Reader) IsEncrypted() bool {
	if r == nil {
		return false
	}
	return r.encrypted
}

// EncryptionInfo 返回当前已解密文档的MS-OFFCRYPTO加密元数据副本，未加密或已关闭返回nil
// 返回: *EncryptionInfo 加密元数据副本
func (r *Reader) EncryptionInfo() *EncryptionInfo {
	if !r.acquireRead() {
		return nil
	}
	defer r.releaseRead()
	if r.encInfo == nil {
		return nil
	}
	cp := *r.encInfo
	return &cp
}

// Properties 返回文档核心、扩展与自定义元数据属性隔离副本并在关闭后返回os.ErrClosed
// 返回: DocumentProperties 文档元数据属性, error 读取或关闭错误
func (r *Reader) Properties() (DocumentProperties, error) {
	if !r.acquireRead() {
		return DocumentProperties{}, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return DocumentProperties{}, os.ErrClosed
	}
	return r.pkg.propertiesStrict()
}

// ListParts 返回OPC容器内所有部件路径列表并在关闭后返回os.ErrClosed
// 返回: []string 部件路径列表, error 查询或关闭错误
func (r *Reader) ListParts() ([]string, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	return r.pkg.partNames(), nil
}

// HasPart 判断OPC容器是否包含指定路径部件
// 入参: name OPC部件路径
// 返回: bool 是否存在该部件
func (r *Reader) HasPart(name string) bool {
	if !r.acquireRead() {
		return false
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return false
	}
	return r.pkg.hasPart(name)
}

// OpenPart 打开OPC容器内指定路径部件的只读流并在流关闭前持续持有Reader活跃读引用
// 入参: name OPC部件路径
// 返回: io.ReadCloser 部件只读解压流, error 打开或关闭错误
func (r *Reader) OpenPart(name string) (io.ReadCloser, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	if r.pkg == nil {
		r.releaseRead()
		return nil, os.ErrClosed
	}
	rc, err := r.pkg.openPart(name)
	if err != nil {
		r.releaseRead()
		return nil, err
	}
	return &readerPartReadCloser{rc: rc, reader: r}, nil
}

// ReadPart 读取OPC容器内指定路径部件的完整字节内容
// 入参: name OPC部件路径
// 返回: []byte 部件完整字节内容, error 读取或关闭错误
func (r *Reader) ReadPart(name string) ([]byte, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	return r.pkg.readPart(name)
}

// PartContentType 查询OPC容器内指定路径部件的MIME内容类型
// 入参: name OPC部件路径
// 返回: string MIME内容类型
func (r *Reader) PartContentType(name string) string {
	if !r.acquireRead() {
		return ""
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return ""
	}
	return r.pkg.contentType(name)
}

// Relationships 返回OPC容器内指定源部件的全部关系列表（空串表示根级关系）
// 入参: part 源部件路径，空串表示根级关系
// 返回: []OPCRelationship 关系条目列表, error 读取或关闭错误
func (r *Reader) Relationships(part string) ([]OPCRelationship, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	rels, err := r.pkg.partRelsList(part)
	if err != nil {
		return nil, err
	}
	if len(rels) == 0 {
		return nil, nil
	}
	out := make([]OPCRelationship, len(rels))
	for i, item := range rels {
		out[i] = OPCRelationship{
			ID:         item.ID,
			Type:       item.Type,
			Target:     item.Target,
			TargetMode: item.TargetMode,
		}
	}
	return out, nil
}

// CustomXMLParts 返回OPC容器内嵌入的全部自定义XML部件及其属性元数据
// 返回: []CustomXMLPart 自定义XML部件列表, error 读取或关闭错误
func (r *Reader) CustomXMLParts() ([]CustomXMLPart, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	return r.pkg.customXMLParts()
}

// DigitalSignatures 解析并验证OPC容器内的全部XML-DSig数字签名与部件摘要
// 返回: []DigitalSignatureInfo 数字签名信息与验签结果列表, error 读取或关闭错误
func (r *Reader) DigitalSignatures() ([]DigitalSignatureInfo, error) {
	return r.DigitalSignaturesContext(context.Background())
}

// DigitalSignaturesContext 携带上下文解析并验证OPC容器内的全部XML-DSig数字签名与部件摘要
// 入参: ctx 取消上下文
// 返回: []DigitalSignatureInfo 数字签名信息与验签结果列表, error 读取、取消或关闭错误
func (r *Reader) DigitalSignaturesContext(ctx context.Context) ([]DigitalSignatureInfo, error) {
	return r.VerifyDigitalSignaturesContext(ctx, nil)
}

// VerifyDigitalSignatures 解析并验证OPC容器内全部XML-DSig数字签名，传入非nil选项时同步校验X.509证书链
// 入参: opts 可选X.509证书链校验选项
// 返回: []DigitalSignatureInfo 数字签名信息与验签结果列表, error 读取或关闭错误
func (r *Reader) VerifyDigitalSignatures(opts *x509.VerifyOptions) ([]DigitalSignatureInfo, error) {
	return r.VerifyDigitalSignaturesContext(context.Background(), opts)
}

// VerifyDigitalSignaturesContext 携带上下文解析并验证OPC容器内全部XML-DSig数字签名，传入非nil选项时同步校验X.509证书链
// 入参: ctx 取消上下文, opts 可选X.509证书链校验选项
// 返回: []DigitalSignatureInfo 数字签名信息与验签结果列表, error 读取、取消或关闭错误
func (r *Reader) VerifyDigitalSignaturesContext(ctx context.Context, opts *x509.VerifyOptions) ([]DigitalSignatureInfo, error) {
	return r.VerifyDigitalSignaturesWithOptionsContext(ctx, DigitalSignatureVerifyOptions{X509: opts})
}

// VerifyDigitalSignaturesWithOptions 验证OPC容器内全部XML-DSig/XAdES数字签名、证书链与CRL/OCSP吊销状态
// 入参: opts 完整验证与吊销回调配置
// 返回: []DigitalSignatureInfo 数字签名信息与验签结果列表, error 读取或关闭错误
func (r *Reader) VerifyDigitalSignaturesWithOptions(opts DigitalSignatureVerifyOptions) ([]DigitalSignatureInfo, error) {
	return r.VerifyDigitalSignaturesWithOptionsContext(context.Background(), opts)
}

// VerifyDigitalSignaturesWithOptionsContext 携带上下文验证OPC容器内全部XML-DSig/XAdES数字签名、证书链与CRL/OCSP吊销状态
// 入参: ctx 取消上下文, opts 完整验证与吊销回调配置
// 返回: []DigitalSignatureInfo 数字签名信息与验签结果列表, error 读取、取消或关闭错误
func (r *Reader) VerifyDigitalSignaturesWithOptionsContext(ctx context.Context, opts DigitalSignatureVerifyOptions) ([]DigitalSignatureInfo, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return r.pkg.verifyDigitalSignaturesWithOptions(ctx, opts)
}

// SensitivityLabels 解析并返回文档中的Microsoft Information Protection(MIP)敏感度标签列表
// 返回: []SensitivityLabel 敏感度标签列表, error 读取或关闭错误
func (r *Reader) SensitivityLabels() ([]SensitivityLabel, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	return r.pkg.sensitivityLabels()
}

// Thumbnail 提取OPC容器内的包级缩略图原始字节及规范图像格式标识，不存在时返回ErrNotFound
// 返回: []byte 缩略图原始字节, string 图像格式标识, error 查找、读取或关闭错误
func (r *Reader) Thumbnail() ([]byte, string, error) {
	if !r.acquireRead() {
		return nil, "", os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, "", os.ErrClosed
	}
	return r.pkg.thumbnail()
}

// Search 跨DOCX/XLSX/PPTX基于PageScene字形坐标执行全文搜索并返回每个命中子串的精确页内高亮矩形
// 入参: ctx 取消上下文, query 搜索关键字或正则表达式, opts 可选搜索配置项
// 返回: []SearchMatch 命中结果列表, error 关闭、取消、正则非法或渲染场景错误
func (r *Reader) Search(ctx context.Context, query string, opts ...SearchOptions) ([]SearchMatch, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.provider == nil {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if query == "" {
		return nil, nil
	}
	var opt SearchOptions
	if len(opts) > 0 {
		opt = opts[0]
	}
	var re *regexp.Regexp
	var qRunes []rune
	if opt.Regexp {
		pat := query
		if !opt.CaseSensitive {
			pat = "(?i)" + pat
		}
		var err error
		re, err = regexp.Compile(pat)
		if err != nil {
			return nil, fmt.Errorf("%w: %w", ErrInvalidArgument, err)
		}
	} else {
		if opt.CaseSensitive {
			qRunes = []rune(query)
		} else {
			qRunes, _ = foldSearchRunes([]rune(query))
		}
	}
	pageCount, err := r.provider.pageCount(ctx, r.fonts)
	if err != nil {
		return nil, err
	}
	startPage := opt.StartPage
	if startPage < 0 {
		startPage = 0
	}
	endPage := pageCount
	if opt.EndPage > 0 && opt.EndPage < endPage {
		endPage = opt.EndPage
	}
	if startPage >= endPage {
		return nil, nil
	}
	var matches []SearchMatch
	nextIdx := 0
	pageSpan := endPage - startPage
	workers := min(runtime.GOMAXPROCS(0), pageSpan, 8)
	if pageSpan >= 4 && workers >= 2 {
		type pageSearchResult struct {
			matches []SearchMatch
			err     error
		}
		for batchStart := startPage; batchStart < endPage; batchStart += workers {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
			if opt.MaxMatches > 0 && len(matches) >= opt.MaxMatches {
				break
			}
			batchEnd := min(batchStart+workers, endPage)
			batchLen := batchEnd - batchStart
			results := make([]pageSearchResult, batchLen)
			var wg sync.WaitGroup
			wg.Add(batchLen)
			for i := 0; i < batchLen; i++ {
				go func(slot, page int) {
					defer wg.Done()
					if err := ctx.Err(); err != nil {
						results[slot].err = err
						return
					}
					scene, serr := r.provider.pageScene(ctx, page, r.fonts)
					if serr != nil {
						results[slot].err = serr
						return
					}
					localIdx := 0
					var localMatches []SearchMatch
					pageOpt := opt
					if opt.MaxMatches > 0 {
						pageOpt.MaxMatches = opt.MaxMatches - len(matches)
					}
					searchPageScene(scene, r.fonts, page, qRunes, re, pageOpt, &localIdx, &localMatches)
					results[slot].matches = localMatches
				}(i, batchStart+i)
			}
			wg.Wait()
			for i := 0; i < batchLen; i++ {
				if opt.MaxMatches > 0 && len(matches) >= opt.MaxMatches {
					return matches, nil
				}
				if results[i].err != nil {
					return nil, results[i].err
				}
				for _, m := range results[i].matches {
					if opt.MaxMatches > 0 && len(matches) >= opt.MaxMatches {
						return matches, nil
					}
					m.MatchIndex = nextIdx
					nextIdx++
					matches = append(matches, m)
				}
			}
		}
		return matches, nil
	}
	for page := startPage; page < endPage; page++ {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if opt.MaxMatches > 0 && len(matches) >= opt.MaxMatches {
			break
		}
		scene, serr := r.provider.pageScene(ctx, page, r.fonts)
		if serr != nil {
			return nil, serr
		}
		searchPageScene(scene, r.fonts, page, qRunes, re, opt, &nextIdx, &matches)
	}
	return matches, nil
}

// StructuredBlocks 跨DOCX/XLSX/PPTX提取统一结构化语义块列表（heading/paragraph/list/table/math/comment/header/footer/footnote/endnote/chart/smartart/notes/pivot/image）
// 入参: ctx 取消上下文
// 返回: []StructuredBlock 统一语义块列表, error 关闭、取消或解析错误
func (r *Reader) StructuredBlocks(ctx context.Context) ([]StructuredBlock, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	maxDepth := 0
	if r.pkg != nil {
		maxDepth = r.pkg.maxDepth
	}
	switch r.format {
	case FormatDOCX:
		doc, err := r.wordLocked(ctx)
		if err != nil {
			return nil, err
		}
		return extractDOCXStructuredBlocksWithDepth(doc, maxDepth)
	case FormatXLSX:
		wb, err := r.workbookLocked(ctx)
		if err != nil {
			return nil, err
		}
		return extractXLSXStructuredBlocks(wb), nil
	case FormatPPTX:
		pres, err := r.presentationLocked(ctx)
		if err != nil {
			return nil, err
		}
		return extractPPTXStructuredBlocksWithDepth(pres, maxDepth)
	default:
		return nil, ErrUnsupportedFormat
	}
}

// HasMacros 判断当前OOXML文档是否为启用宏变体或包含VBA宏工程
// 返回: bool 是否包含宏
func (r *Reader) HasMacros() bool {
	if !r.acquireRead() {
		return false
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return false
	}
	switch r.pkg.detectVariant() {
	case "macro", "macroTemplate", "macroShow", "addin", "macroSlide":
		return true
	}
	return r.pkg.hasMacros()
}

// VBAProject 提取当前OOXML文档中的VBA宏工程二进制数据，不存在时返回ErrNotFound
// 返回: []byte VBA宏工程原始字节, error 查找、读取或关闭错误
func (r *Reader) VBAProject() ([]byte, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	return r.pkg.vbaProject()
}

// ExtractImages 遍历OPC容器提取全部图像媒体部件、探测格式尺寸并反查关系引用来源
// 入参: ctx 取消上下文
// 返回: []ExtractedImage 提取的图像媒体资源列表, error 提取或取消错误
func (r *Reader) ExtractImages(ctx context.Context) ([]ExtractedImage, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return r.pkg.extractImages(ctx)
}

// ExtractMedia 遍历OPC容器提取包含图像、音频、视频及嵌入对象的完整媒体资源清单
// 入参: ctx 取消上下文
// 返回: []ExtractedMedia 提取的完整媒体资源列表, error 提取或取消错误
func (r *Reader) ExtractMedia(ctx context.Context) ([]ExtractedMedia, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return r.pkg.extractMedia(ctx)
}

// ExtractEmbeddings 跨DOCX/XLSX/PPTX提取OPC容器内的全部嵌入OLE对象与嵌入文档包
// 入参: ctx 取消上下文
// 返回: []EmbeddedObject 提取的嵌入对象列表, error 提取、取消或关闭错误
func (r *Reader) ExtractEmbeddings(ctx context.Context) ([]EmbeddedObject, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return r.pkg.extractEmbeddings(ctx)
}

// InspectOverview 免全量DOM解析快速探测当前OOXML文档的宏观安全与结构元数据概览
// 入参: ctx 取消上下文
// 返回: *DocumentOverview 文档宏观元数据概览, error 探测、取消或关闭错误
func (r *Reader) InspectOverview(ctx context.Context) (*DocumentOverview, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return r.pkg.inspectOverview(ctx, r.format, r.encrypted, r.encInfo)
}

// ExtractTables 提取当前OOXML文档中的结构化表格数据，未实现表格提取的格式返回nil
// 入参: ctx 取消上下文
// 返回: []ExtractedTable 提取的结构化表格列表, error 提取或取消错误
func (r *Reader) ExtractTables(ctx context.Context) ([]ExtractedTable, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if te, ok := r.provider.(tableExtractor); ok {
		return te.extractTables(ctx)
	}
	return nil, nil
}

// PageCount 返回文档逻辑总页数
// 入参: ctx 取消上下文
// 返回: int 文档总页数, error 查询或取消错误
func (r *Reader) PageCount(ctx context.Context) (int, error) {
	if !r.acquireRead() {
		return 0, os.ErrClosed
	}
	defer r.releaseRead()
	if r.provider == nil {
		return 0, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	return r.provider.pageCount(ctx, r.fonts)
}

// PageSize 返回指定索引页面的宽高尺寸（磅）并在关闭后返回os.ErrClosed
// 入参: ctx 取消上下文, index 零基页面索引
// 返回: float64 页面宽度（磅）, float64 页面高度（磅）, error 查询或取消错误
func (r *Reader) PageSize(ctx context.Context, index int) (float64, float64, error) {
	if !r.acquireRead() {
		return 0, 0, os.ErrClosed
	}
	defer r.releaseRead()
	if r.provider == nil {
		return 0, 0, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return 0, 0, err
	}
	return r.provider.pageSize(ctx, index, r.fonts)
}

// PagesInfo 返回文档全部逻辑渲染页与底层物理幻灯片、备注页、工作表或Word节的精确对应关系
// 入参: ctx 取消上下文
// 返回: []PageInfo 逻辑页元数据切片, error 查询、关闭或取消错误
func (r *Reader) PagesInfo(ctx context.Context) ([]PageInfo, error) {
	return r.pagesInfoWithFonts(ctx, nil)
}

// PageInfo 返回指定0基逻辑页索引对应的物理结构元数据
// 入参: ctx 取消上下文, index 零基页面索引
// 返回: PageInfo 逻辑页元数据, error 越界、关闭或取消错误
func (r *Reader) PageInfo(ctx context.Context, index int) (PageInfo, error) {
	if index < 0 {
		return PageInfo{}, ErrOutOfRange
	}
	infos, err := r.pagesInfoWithFonts(ctx, nil)
	if err != nil {
		return PageInfo{}, err
	}
	if index >= len(infos) {
		return PageInfo{}, ErrOutOfRange
	}
	return infos[index], nil
}

// SheetPageRanges 返回Excel工作簿各工作表在逻辑分页视图中的精确页码区间与部件路径（非XLSX格式返回nil,nil）
// 入参: ctx 取消上下文
// 返回: []SheetPageRange 工作表分页区间切片, error 查询、关闭或取消错误
func (r *Reader) SheetPageRanges(ctx context.Context) ([]SheetPageRange, error) {
	return r.sheetPageRangesWithFonts(ctx, nil)
}

// pagesInfoWithFonts 使用指定字体目录（nil回退Reader默认字体）查询逻辑页元数据映射
// 入参: ctx 取消上下文, fonts 可选覆盖字体目录
// 返回: []PageInfo 逻辑页元数据切片, error 查询、关闭或取消错误
func (r *Reader) pagesInfoWithFonts(ctx context.Context, fonts *fontCatalog) ([]PageInfo, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.provider == nil {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if fonts == nil {
		fonts = r.fonts
	}
	if pip, ok := r.provider.(pagesInfoProvider); ok {
		infos, err := pip.pagesInfo(ctx, fonts)
		if err != nil {
			return nil, err
		}
		out := make([]PageInfo, len(infos))
		copy(out, infos)
		return out, nil
	}
	cnt, err := r.provider.pageCount(ctx, fonts)
	if err != nil {
		return nil, err
	}
	out := make([]PageInfo, cnt)
	for i := 0; i < cnt; i++ {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		w, h, serr := r.provider.pageSize(ctx, i, fonts)
		if serr != nil {
			return nil, serr
		}
		out[i] = PageInfo{
			PageIndex:      i,
			Width:          w,
			Height:         h,
			SlideIndex:     -1,
			SheetIndex:     -1,
			SheetPageIndex: -1,
			SectionIndex:   -1,
		}
	}
	return out, nil
}

// sheetPageRangesWithFonts 使用指定字体目录（nil回退Reader默认字体）查询XLSX工作表分页区间映射
// 入参: ctx 取消上下文, fonts 可选覆盖字体目录
// 返回: []SheetPageRange 工作表分页区间切片, error 查询、关闭或取消错误
func (r *Reader) sheetPageRangesWithFonts(ctx context.Context, fonts *fontCatalog) ([]SheetPageRange, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.provider == nil {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	sp, ok := r.provider.(sheetPageRangesProvider)
	if !ok {
		return nil, nil
	}
	if fonts == nil {
		fonts = r.fonts
	}
	ranges, err := sp.sheetPageRanges(ctx, fonts)
	if err != nil {
		return nil, err
	}
	out := make([]SheetPageRange, len(ranges))
	copy(out, ranges)
	return out, nil
}

// buildPageSceneForFlight 在并发去重领头协程内构建单页场景、按需安全生成只读轮廓并原子写入有界LRU缓存
// 入参: ctx 取消上下文, index 零基页面索引, fl 当前页并发去重同步句柄
// 返回: *PageScene 页面场景指针, error 构建或取消错误
func (r *Reader) buildPageSceneForFlight(ctx context.Context, index int, fl *readerSceneFlight) (*PageScene, error) {
	completed := false
	defer func() {
		if !completed {
			r.sceneCacheMu.Lock()
			delete(r.sceneFlights, index)
			fl.err = errors.New("panic while building page scene")
			close(fl.done)
			r.sceneCacheMu.Unlock()
		}
	}()
	scene, err := r.provider.pageScene(ctx, index, r.fonts)
	if err == nil && scene != nil && r.zeroCopyReadOnly && r.sceneOutlineMode != SceneOutlineSkip {
		switch r.provider.(type) {
		case *xlsxProvider, *pptxProvider:
			materializeSceneElementsOutlines(scene.Elements)
		default:
			scene = clonePageSceneForPublic(scene, true, true, nil)
		}
	}
	r.sceneCacheMu.Lock()
	delete(r.sceneFlights, index)
	if err == nil && scene != nil {
		if len(r.sceneCache) >= readerSceneCacheCap {
			copy(r.sceneCache, r.sceneCache[1:])
			r.sceneCache[len(r.sceneCache)-1] = readerSceneCacheEntry{index: index, scene: scene}
		} else {
			r.sceneCache = append(r.sceneCache, readerSceneCacheEntry{index: index, scene: scene})
		}
	}
	fl.scene = scene
	fl.err = err
	completed = true
	close(fl.done)
	r.sceneCacheMu.Unlock()
	return scene, err
}

// getOrBuildPageScene 并发安全按页并发去重懒构建并以有界LRU缓存指定页码的只读PageScene供零拷贝视图与隔离克隆复用
// 入参: ctx 取消上下文, index 零基页面索引
// 返回: *PageScene 缓存的只读页面场景指针, error 构建或取消错误
func (r *Reader) getOrBuildPageScene(ctx context.Context, index int) (*PageScene, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	for {
		r.sceneCacheMu.Lock()
		for i := len(r.sceneCache) - 1; i >= 0; i-- {
			if r.sceneCache[i].index == index && r.sceneCache[i].scene != nil {
				ent := r.sceneCache[i]
				if i != len(r.sceneCache)-1 {
					copy(r.sceneCache[i:], r.sceneCache[i+1:])
					r.sceneCache[len(r.sceneCache)-1] = ent
				}
				r.sceneCacheMu.Unlock()
				return ent.scene, nil
			}
		}
		if fl := r.sceneFlights[index]; fl != nil {
			r.sceneCacheMu.Unlock()
			select {
			case <-fl.done:
				if fl.err != nil {
					if ctx.Err() != nil {
						return nil, ctx.Err()
					}
					if errors.Is(fl.err, context.Canceled) || errors.Is(fl.err, context.DeadlineExceeded) {
						continue
					}
					return nil, fl.err
				}
				return fl.scene, nil
			case <-ctx.Done():
				return nil, ctx.Err()
			}
		}
		fl := &readerSceneFlight{done: make(chan struct{})}
		if r.sceneFlights == nil {
			r.sceneFlights = make(map[int]*readerSceneFlight)
		}
		r.sceneFlights[index] = fl
		r.sceneCacheMu.Unlock()
		return r.buildPageSceneForFlight(ctx, index, fl)
	}
}

// PageScene 返回指定索引页面的矢量场景树并在关闭后返回os.ErrClosed（启用WithZeroCopyReadOnly时直接零克隆返回只读缓存场景，非零拷贝模式仍零拷贝共享不可变字体原始字节）
// 入参: ctx 取消上下文, index 零基页面索引
// 返回: *PageScene 页面矢量场景树, error 构建或取消错误
func (r *Reader) PageScene(ctx context.Context, index int) (*PageScene, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.provider == nil {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	scene, err := r.getOrBuildPageScene(ctx, index)
	if err != nil {
		return nil, err
	}
	if r.zeroCopyReadOnly {
		return scene, nil
	}
	materialize := r.sceneOutlineMode != SceneOutlineSkip
	return clonePageSceneForPublic(scene, true, materialize, nil), nil
}

// ViewPageScene 以零拷贝只读视图方式将指定0基页码的页面场景安全传递给回调函数并在整个回调期间持有读引用计数防并发Close
// 回调中收到的*PageScene及其图元、图像Data与只读字体字节严禁修改，且不得保留引用逃逸到回调之外
// 入参: ctx 取消上下文, pageIndex 零基页面索引, fn 只读场景访问回调函数
// 返回: error 构建、取消、关闭或回调返回的错误
func (r *Reader) ViewPageScene(ctx context.Context, pageIndex int, fn func(*PageScene) error) error {
	if fn == nil {
		return fmt.Errorf("%w: nil callback", ErrNilArgument)
	}
	if !r.acquireRead() {
		return os.ErrClosed
	}
	defer r.releaseRead()
	if r.provider == nil {
		return os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	scene, err := r.getOrBuildPageScene(ctx, pageIndex)
	if err != nil {
		return err
	}
	if r.sceneOutlineMode == SceneOutlineAlways && !r.zeroCopyReadOnly {
		scene = materializePageSceneOutlinesWithFontBlobs(scene, true, nil)
	}
	return fn(scene)
}

// ExtractText 提取文档全部纯文本内容
// 入参: ctx 取消上下文
// 返回: string 文档纯文本内容, error 提取或取消错误
func (r *Reader) ExtractText(ctx context.Context) (string, error) {
	if !r.acquireRead() {
		return "", os.ErrClosed
	}
	defer r.releaseRead()
	if r.provider == nil {
		return "", os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return "", err
	}
	return r.provider.extractText(ctx)
}

// Outlines 返回文档大纲目录树深拷贝隔离副本
// 入参: ctx 取消上下文
// 返回: []OutlineItem 文档大纲节点列表副本, error 提取或取消错误
func (r *Reader) Outlines(ctx context.Context) ([]OutlineItem, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.provider == nil {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	items, err := r.provider.outlines(ctx)
	if err != nil {
		return nil, err
	}
	return cloneOutlineItems(items), nil
}

// Close 关闭阅读器并等待全部活跃读操作完成后释放内部提供者、底层文件句柄及OpenReader创建的临时文件
// 返回: error 释放过程中遇到的首个错误
func (r *Reader) Close() error {
	if r == nil {
		return nil
	}
	r.mu.Lock()
	if r.closed {
		doneCh := r.closeDone
		r.mu.Unlock()
		if doneCh != nil {
			<-doneCh
		}
		return nil
	}
	r.closed = true
	doneCh := make(chan struct{})
	r.closeDone = doneCh
	var waitCh chan struct{}
	if r.activeReads > 0 {
		waitCh = make(chan struct{})
		r.closeWait = waitCh
	}
	r.mu.Unlock()
	defer close(doneCh)
	if waitCh != nil {
		<-waitCh
	}
	r.mu.Lock()
	prov := r.provider
	decCloser := r.decCloser
	f := r.file
	tempPath := r.tempPath
	r.decCloser = nil
	r.file = nil
	r.tempPath = ""
	r.mu.Unlock()
	r.sceneCacheMu.Lock()
	clear(r.sceneCache)
	r.sceneCache = nil
	clear(r.sceneFlights)
	r.sceneFlights = nil
	r.sceneCacheMu.Unlock()
	var firstErr error
	if prov != nil {
		if err := prov.close(); err != nil {
			firstErr = err
		}
	}
	if decCloser != nil {
		if err := decCloser.Close(); err != nil && firstErr == nil {
			firstErr = err
		}
	}
	if f != nil {
		if err := f.Close(); err != nil && firstErr == nil {
			firstErr = err
		}
	}
	if tempPath != "" {
		if err := os.Remove(tempPath); err != nil && !errors.Is(err, os.ErrNotExist) && firstErr == nil {
			firstErr = err
		}
	}
	return firstErr
}

// propertiesLocked 在调用方已持有活跃读计数的前提下严格读取文档元数据属性副本
// 返回: DocumentProperties 文档元数据属性副本, error 属性XML读取或MCE预处理错误
func (r *Reader) propertiesLocked() (DocumentProperties, error) {
	if r == nil || r.pkg == nil {
		return DocumentProperties{}, nil
	}
	return r.pkg.propertiesStrict()
}

// wordLocked 在调用方已持有活跃读计数的前提下解析并返回WordDocument（启用WithZeroCopyReadOnly时返回零拷贝只读浅壳，常规模式返回深拷贝副本），避免嵌套acquireRead被并发Close截断
// 入参: ctx 取消上下文
// 返回: *WordDocument 文档副本或只读零拷贝壳指针, error 解析或取消错误
func (r *Reader) wordLocked(ctx context.Context) (*WordDocument, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if r.format != FormatDOCX {
		return nil, ErrUnsupportedFormat
	}
	prov, ok := r.provider.(*docxProvider)
	if !ok {
		return nil, ErrUnsupportedFormat
	}
	doc, err := prov.ensureParsed()
	if err != nil {
		return nil, err
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	prov.ensureFontsRegistered(r.fonts)
	prov.mu.Lock()
	cachedBMs := prov.bookmarksCache
	snapPkg := prov.detachedPkg
	prov.mu.Unlock()
	if r.zeroCopyReadOnly {
		shallow := *doc
		if len(doc.Bookmarks) > 0 {
			shallow.Bookmarks = append([]WordBookmark(nil), doc.Bookmarks...)
			if len(cachedBMs) > 0 && len(shallow.Bookmarks) == len(cachedBMs) {
				for i := range shallow.Bookmarks {
					shallow.Bookmarks[i].Page = cachedBMs[i].Page
					shallow.Bookmarks[i].Top = cachedBMs[i].Top
					shallow.Bookmarks[i].Left = cachedBMs[i].Left
				}
			}
		}
		if len(doc.Comments) > 0 {
			shallow.Comments = append([]WordComment(nil), doc.Comments...)
		}
		return &shallow, nil
	}
	cloned := docxCloneDocument(doc)
	if snapPkg == nil && prov.pkg != nil {
		if built := opcSnapshotPackage(prov.pkg); built != nil {
			prov.mu.Lock()
			if !prov.closed && prov.detachedPkg == nil {
				prov.detachedPkg = built
			}
			if prov.detachedPkg != nil {
				snapPkg = prov.detachedPkg
			} else {
				snapPkg = built
			}
			prov.mu.Unlock()
		}
	}
	if snapPkg != nil {
		docxRebindDocumentPkg(cloned, snapPkg)
	}
	if len(cachedBMs) > 0 && len(cloned.Bookmarks) == len(cachedBMs) {
		for i := range cloned.Bookmarks {
			cloned.Bookmarks[i].Page = cachedBMs[i].Page
			cloned.Bookmarks[i].Top = cachedBMs[i].Top
		}
	}
	return cloned, nil
}

// presentationLocked 在调用方已持有活跃读计数的前提下解析并返回Presentation模型（启用WithZeroCopyReadOnly时复用共享只读滑片并避免冗余克隆），避免嵌套acquireRead被并发Close截断
// 入参: ctx 取消上下文
// 返回: *Presentation 结构化演示文稿模型, error 解析或取消错误
func (r *Reader) presentationLocked(ctx context.Context) (*Presentation, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	prov, ok := r.provider.(*pptxProvider)
	if !ok || prov == nil {
		return nil, ErrUnsupportedFormat
	}
	props, err := r.propertiesLocked()
	if err != nil {
		return nil, err
	}
	return prov.pptxBuildPresentationContextWithOpts(ctx, props, r.zeroCopyReadOnly)
}

// acquireRead 登记一次活跃读操作并在阅读器已关闭或未初始化时返回false
// 返回: bool 是否成功进入活跃读状态
func (r *Reader) acquireRead() bool {
	if r == nil {
		return false
	}
	r.mu.Lock()
	if r.closed || (r.pkg == nil && r.provider == nil) {
		r.mu.Unlock()
		return false
	}
	r.activeReads++
	r.mu.Unlock()
	return true
}

// releaseRead 注销一次活跃读操作并在全部读操作退出时唤醒等待中的Close
func (r *Reader) releaseRead() {
	r.mu.Lock()
	r.activeReads--
	if r.activeReads == 0 && r.closeWait != nil {
		close(r.closeWait)
		r.closeWait = nil
	}
	r.mu.Unlock()
}

// isClosed 判断阅读器是否已经关闭或未初始化
// 返回: bool 是否已关闭或未初始化
func (r *Reader) isClosed() bool {
	if r == nil {
		return true
	}
	r.mu.Lock()
	closed := r.closed || (r.pkg == nil && r.provider == nil)
	r.mu.Unlock()
	return closed
}

// Read 从底层OPC部件只读流读取解压字节
// 入参: p 目标接收缓冲区
// 返回: int 实际读取字节数, error 读取、关闭或EOF错误
func (r *readerPartReadCloser) Read(p []byte) (int, error) {
	return r.rc.Read(p)
}

// Close 关闭底层OPC部件解压流并幂等释放关联Reader的活跃读引用计数
// 返回: error 底层流关闭错误
func (r *readerPartReadCloser) Close() error {
	err := r.rc.Close()
	r.relOnce.Do(func() {
		r.reader.releaseRead()
	})
	return err
}
