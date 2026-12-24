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

// Package ooxgo 全功能、全平台、纯 Go 原生高性能 Office 引擎
package ooxgo

import (
	"bytes"
	"context"
	"crypto"
	"crypto/x509"
	"errors"
	"fmt"
	"io"
	"os"
	"sync"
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

// OpenReader内存转临时文件阈值与分块读取缓冲尺寸常量
const (
	openReaderMemLimit  = 16 << 20
	openReaderChunkSize = 32 * 1024
)

// 顶层导出哨兵错误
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
)

// openReaderSpillLimit 定义OpenReader内存缓冲自动切换至临时文件的字节阈值
var openReaderSpillLimit int64 = openReaderMemLimit

// 编译期校验WordDocument、Workbook与Presentation均实现io.WriterTo
var (
	_ io.WriterTo = (*WordDocument)(nil)
	_ io.WriterTo = (*Workbook)(nil)
	_ io.WriterTo = (*Presentation)(nil)
)

// Diagnostic 表示OOXML解析、字体回退、布局或渲染过程中的非致命诊断信息
type Diagnostic struct {
	Stage   string `json:"stage"`
	Code    string `json:"code"`
	Part    string `json:"part,omitempty"`
	Message string `json:"message"`
}

// WarningFunc 定义接收非致命诊断信息的回调函数类型
type WarningFunc func(Diagnostic)

// EncryptionInfo 描述已解密OOXML文档的MS-OFFCRYPTO加密元数据
// Mode为"agile"/"standard"/"rc4CryptoAPI"/"binaryRC4"，Chaining在流密码RC4模式下为空串
type EncryptionInfo struct {
	Mode      string `json:"mode"`
	Cipher    string `json:"cipher"`
	Chaining  string `json:"chaining,omitempty"`
	Hash      string `json:"hash"`
	KeyBits   int    `json:"keyBits"`
	SpinCount int    `json:"spinCount,omitempty"`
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
	Path        string   `json:"path"`
	Format      string   `json:"format"`
	ContentType string   `json:"contentType"`
	Data        []byte   `json:"-"`
	Width       int      `json:"width,omitempty"`
	Height      int      `json:"height,omitempty"`
	UsedBy      []string `json:"usedBy,omitempty"`
}

// ExtractedTable 表示从OOXML文档中提取的结构化表格数据
type ExtractedTable struct {
	Location    string     `json:"location"`
	SheetOrPage string     `json:"sheetOrPage"`
	Headers     []string   `json:"headers,omitempty"`
	Rows        [][]string `json:"rows,omitempty"`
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

// readerConfig 保存打开OOXML阅读器时的内部配置项
type readerConfig struct {
	password           []byte
	fontOpts           FontOptions
	warning            WarningFunc
	sharedFonts        *fontCatalog
	strict             bool
	skipIntegrity      bool
	skipHiddenSlides   bool
	decryptionKey      crypto.Decrypter
	excelFitToWidth    int
	excelAutoLandscape bool
	excelShowGridLines *bool
	sheetFilter        []string
}

// writeConfig 保存写出OOXML文档时的内部配置项
type writeConfig struct {
	encrypted           bool
	encryption          EncryptionOptions
	signatures          []DigitalSignatureOptions
	hasProps            bool
	props               DocProperties
	extraParts          []OPCPart
	extraRels           []extraOPCRel
	extraContentTypes   []extraOPCContentType
	customXMLParts      []CustomXMLPart
	preserveOriginalSet bool
	preserveOriginal    bool
	hasCompressionLevel bool
	compressionLevel    int
}

// documentProvider 定义DOCX/XLSX/PPTX具体文档引擎与顶层Reader解耦的内部Interface
type documentProvider interface {
	pageCount(ctx context.Context, fonts *fontCatalog) (int, error)
	pageSize(ctx context.Context, index int, fonts *fontCatalog) (float64, float64, error)
	pageScene(ctx context.Context, index int, fonts *fontCatalog) (*PageScene, error)
	extractText(ctx context.Context) (string, error)
	outlines(ctx context.Context) ([]OutlineItem, error)
	close() error
}

// tableExtractor 定义可选的文档结构化表格提取内部Interface
type tableExtractor interface {
	extractTables(ctx context.Context) ([]ExtractedTable, error)
}

// Reader 表示已打开的统一OOXML文档只读阅读器（支持DOCX/XLSX/PPTX与透明解密）
type Reader struct {
	pkg       *opcPackage
	format    string
	encrypted bool
	encInfo   *EncryptionInfo
	fontOpts  FontOptions
	warning   WarningFunc
	fonts     *fontCatalog
	provider  documentProvider
	file      *os.File
	tempPath  string
	mu        sync.RWMutex
	closed    bool
}

// WithPassword 配置打开受MS-OFFCRYPTO加密保护文档的口令
// 入参: pw 解密口令字节切片
// 返回: ReaderOption 阅读器配置项
func WithPassword(pw []byte) ReaderOption {
	cloned := bytes.Clone(pw)
	return func(c *readerConfig) {
		c.password = cloned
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

// WithWarning 配置解析、字体回退与布局过程中的非致命诊断回调函数
// 入参: fn 非致命诊断回调函数
// 返回: ReaderOption 阅读器配置项
func WithWarning(fn WarningFunc) ReaderOption {
	return func(c *readerConfig) {
		c.warning = fn
	}
}

// WithStrict 配置是否启用严格OOXML解析校验模式
// 入参: strict 是否启用严格校验模式
// 返回: ReaderOption 阅读器配置项
func WithStrict(strict bool) ReaderOption {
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

// WithSheetFilter 配置打开Excel工作簿时仅保留解析与渲染的指定工作表名称列表
// 入参: names 目标工作表名称列表
// 返回: ReaderOption 阅读器配置项
func WithSheetFilter(names ...string) ReaderOption {
	cloned := append([]string(nil), names...)
	return func(c *readerConfig) {
		c.sheetFilter = append([]string(nil), cloned...)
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
	cp := EncryptionOptions{
		Password:     bytes.Clone(opts.Password),
		Certificates: certs,
		SpinCount:    opts.SpinCount,
		Mode:         opts.Mode,
		Cipher:       opts.Cipher,
		Chaining:     opts.Chaining,
		Hash:         opts.Hash,
	}
	return func(c *writeConfig) {
		c.encrypted = true
		c.encryption = cp
	}
}

// WithDigitalSignature 配置写出OOXML文档时签发的XML-DSig数字签名参数，可多次传入叠加多签名
// 入参: opts 数字签名签发参数配置
// 返回: WriteOption 写出配置项
func WithDigitalSignature(opts DigitalSignatureOptions) WriteOption {
	cp := opts
	if len(opts.Certificates) > 0 {
		cp.Certificates = append([]*x509.Certificate(nil), opts.Certificates...)
	}
	cp.SignatureImage = bytes.Clone(opts.SignatureImage)
	return func(c *writeConfig) {
		c.signatures = append(c.signatures, cp)
	}
}

// WithProperties 配置写出OOXML文档时写入的核心与扩展文档属性
// 入参: props 文档元数据属性
// 返回: WriteOption 写出配置项
func WithProperties(props DocProperties) WriteOption {
	return func(c *writeConfig) {
		c.hasProps = true
		c.props = props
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

// DetectFormat 探测输入流是否为MS-OFFCRYPTO加密包或DOCX/XLSX/PPTX未加密OPC文档
// 入参: r 随机读取器, size 输入字节总长度
// 返回: string 识别到的文档格式标识, bool 是否为加密文档, error 探测或格式错误
func DetectFormat(r io.ReaderAt, size int64) (string, bool, error) {
	if r == nil || size <= 0 {
		return "", false, ErrUnsupportedFormat
	}
	enc, err := isEncryptedCFB(r, size)
	if err != nil {
		return "", false, ErrUnsupportedFormat
	}
	if enc {
		return "", true, nil
	}
	pkg, err := openOPC(r, size)
	if err != nil {
		return "", false, fmt.Errorf("%w: %v", ErrUnsupportedFormat, err)
	}
	format := pkg.detectFormat()
	if format == "" {
		return "", false, ErrUnsupportedFormat
	}
	return format, false, nil
}

// DetectFormatBytes 探测字节切片是否为MS-OFFCRYPTO加密包或DOCX/XLSX/PPTX未加密OPC文档
// 入参: data 文档原始字节切片
// 返回: string 识别到的文档格式标识, bool 是否为加密文档, error 探测或格式错误
func DetectFormatBytes(data []byte) (string, bool, error) {
	if len(data) == 0 {
		return "", false, ErrUnsupportedFormat
	}
	return DetectFormat(bytes.NewReader(data), int64(len(data)))
}

// Open 从随机读取器打开OOXML文档，自动透明处理MS-OFFCRYPTO标准与敏捷解密
// 当基于该Reader提取可写文档并启用增量保真写出（WithPreserveOriginalParts(true)）时，请在完成写出后再调用Reader.Close()
// 入参: r 随机读取器, size 输入字节总长度, opts 可选配置项
// 返回: *Reader 只读阅读器实例, error 打开或解密错误
func Open(r io.ReaderAt, size int64, opts ...ReaderOption) (*Reader, error) {
	return OpenContext(context.Background(), r, size, opts...)
}

// OpenContext 携带Context从随机读取器打开OOXML文档，在打开与解密期间响应取消信号
// 当基于该Reader提取可写文档并启用增量保真写出时，请在完成写出后再调用Reader.Close()
// 入参: ctx 取消Context, r 随机读取器, size 输入字节总长度, opts 可选配置项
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
	enc, err := isEncryptedCFB(r, size)
	if err != nil {
		return nil, ErrUnsupportedFormat
	}
	srcRA := r
	srcSize := size
	encrypted := false
	var encInfo *EncryptionInfo
	if enc {
		decRA, plainSize, info, derr := decryptOOXMLWithKeyContext(ctx, r, size, cfg.password, cfg.decryptionKey, cfg.skipIntegrity)
		if derr != nil {
			return nil, derr
		}
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		srcRA = decRA
		srcSize = plainSize
		encrypted = true
		encInfo = info
	}
	pkg, err := openOPC(srcRA, srcSize)
	if err != nil {
		return nil, fmt.Errorf("%w: %v", ErrUnsupportedFormat, err)
	}
	pkg.warning = cfg.warning
	pkg.strict = cfg.strict
	if cfg.strict {
		if err := pkg.validateStrict(); err != nil {
			return nil, err
		}
	}
	format := pkg.detectFormat()
	if format == "" {
		return nil, ErrUnsupportedFormat
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	fonts := newFontCatalogWithOptions(cfg.fontOpts, cfg.warning)
	cfg.sharedFonts = fonts
	var provider documentProvider
	switch format {
	case FormatDOCX:
		provider, err = newDOCXProvider(pkg, &cfg)
	case FormatXLSX:
		provider, err = newXLSXProvider(pkg, &cfg)
	case FormatPPTX:
		provider, err = newPPTXProvider(pkg, &cfg)
	default:
		return nil, ErrUnsupportedFormat
	}
	if err != nil {
		return nil, err
	}
	return &Reader{
		pkg:       pkg,
		format:    format,
		encrypted: encrypted,
		encInfo:   encInfo,
		fontOpts:  fonts.opts,
		warning:   cfg.warning,
		fonts:     fonts,
		provider:  provider,
	}, nil
}

// OpenBytes 从内存字节切片打开OOXML文档，自动透明处理MS-OFFCRYPTO加密
// 入参: data 文档原始字节切片, opts 可选配置项
// 返回: *Reader 只读阅读器实例, error 打开或解密错误
func OpenBytes(data []byte, opts ...ReaderOption) (*Reader, error) {
	return OpenBytesContext(context.Background(), data, opts...)
}

// OpenBytesContext 携带Context从内存字节切片打开OOXML文档
// 入参: ctx 取消Context, data 文档原始字节切片, opts 可选配置项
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

// OpenFileContext 携带Context打开本地OOXML文件并在Reader关闭时自动释放文件句柄
// 若后续提取文档模型并启用增量保真写出，请在保存写出完成后再调用Reader.Close()
// 入参: ctx 取消Context, path 本地文件路径, opts 可选配置项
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
	rd, err := OpenContext(ctx, f, fi.Size(), opts...)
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

// OpenReaderContext 携带Context从纯流式io.Reader打开OOXML文档，在读取与解密期间响应取消信号
// 入参: ctx 取消Context, r 顺序输入流, opts 可选配置项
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
	var memBuf bytes.Buffer
	var tmpFile *os.File
	var tmpPath string
	var totalSize int64
	spillFailed := false
	cleanupTmp := func() {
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
			data := chunk[:n]
			if tmpFile == nil && !spillFailed && totalSize+int64(n) > openReaderSpillLimit {
				f, cerr := createTempFile("", "ooxgo-read-*")
				if cerr != nil {
					spillFailed = true
				} else {
					tmpFile = f
					tmpPath = f.Name()
					if memBuf.Len() > 0 {
						if _, werr := tmpFile.Write(memBuf.Bytes()); werr != nil {
							cleanupTmp()
							return nil, werr
						}
						memBuf.Reset()
					}
				}
			}
			if tmpFile != nil {
				if _, werr := tmpFile.Write(data); werr != nil {
					cleanupTmp()
					return nil, werr
				}
			} else {
				memBuf.Write(data)
			}
			totalSize += int64(n)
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

// shouldPreserveOriginal 返回写出时是否默认透传源包未受管OPC部件与关系
// 返回: bool 是否保留未受管原始部件与关系
func (c writeConfig) shouldPreserveOriginal() bool {
	if !c.preserveOriginalSet {
		return true
	}
	return c.preserveOriginal
}

// Format 返回识别到的OOXML文档格式标识（docx/xlsx/pptx）
// 返回: string 文档格式标识
func (r *Reader) Format() string {
	if r == nil {
		return ""
	}
	return r.format
}

// Encrypted 返回当前文档打开时是否经过MS-OFFCRYPTO解密
// 返回: bool 是否经过解密
func (r *Reader) Encrypted() bool {
	if r == nil {
		return false
	}
	return r.encrypted
}

// EncryptionInfo 返回当前已解密文档的MS-OFFCRYPTO加密元数据副本，未加密或已关闭返回nil
// 返回: *EncryptionInfo 加密元数据副本
func (r *Reader) EncryptionInfo() *EncryptionInfo {
	if r.isClosed() || r.encInfo == nil {
		return nil
	}
	cp := *r.encInfo
	return &cp
}

// Properties 返回文档核心、扩展与自定义元数据属性并在关闭后返回os.ErrClosed
// 返回: DocProperties 文档元数据属性, error 读取或关闭错误
func (r *Reader) Properties() (DocProperties, error) {
	if r.isClosed() {
		return DocProperties{}, os.ErrClosed
	}
	return r.pkg.properties(), nil
}

// ListParts 返回OPC容器内所有部件路径列表并在关闭后返回os.ErrClosed
// 返回: []string 部件路径列表, error 查询或关闭错误
func (r *Reader) ListParts() ([]string, error) {
	if r.isClosed() {
		return nil, os.ErrClosed
	}
	return r.pkg.partNames(), nil
}

// HasPart 判断OPC容器是否包含指定路径部件
// 入参: name OPC部件路径
// 返回: bool 是否存在该部件
func (r *Reader) HasPart(name string) bool {
	if r.isClosed() {
		return false
	}
	return r.pkg.hasPart(name)
}

// OpenPart 打开OPC容器内指定路径部件的只读流
// 入参: name OPC部件路径
// 返回: io.ReadCloser 部件只读解压流, error 打开或关闭错误
func (r *Reader) OpenPart(name string) (io.ReadCloser, error) {
	if r.isClosed() {
		return nil, os.ErrClosed
	}
	return r.pkg.openPart(name)
}

// ReadPart 读取OPC容器内指定路径部件的完整字节内容
// 入参: name OPC部件路径
// 返回: []byte 部件完整字节内容, error 读取或关闭错误
func (r *Reader) ReadPart(name string) ([]byte, error) {
	if r.isClosed() {
		return nil, os.ErrClosed
	}
	return r.pkg.readPart(name)
}

// PartContentType 查询OPC容器内指定路径部件的MIME内容类型
// 入参: name OPC部件路径
// 返回: string MIME内容类型
func (r *Reader) PartContentType(name string) string {
	if r.isClosed() {
		return ""
	}
	return r.pkg.contentType(name)
}

// PartRelationships 返回OPC容器内指定源部件的全部关系列表（空串表示根级关系）
// 入参: part 源部件路径，空串表示根级关系
// 返回: []OPCRelationship 关系条目列表, error 读取或关闭错误
func (r *Reader) PartRelationships(part string) ([]OPCRelationship, error) {
	if r.isClosed() {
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
	if r.isClosed() {
		return nil, os.ErrClosed
	}
	return r.pkg.customXMLParts()
}

// DigitalSignatures 解析并验证OPC容器内的全部XML-DSig数字签名与部件摘要
// 返回: []DigitalSignatureInfo 数字签名信息与验签结果列表, error 读取或关闭错误
func (r *Reader) DigitalSignatures() ([]DigitalSignatureInfo, error) {
	return r.VerifyDigitalSignatures(nil)
}

// VerifyDigitalSignatures 解析并验证OPC容器内全部XML-DSig数字签名，传入非nil选项时同步校验X.509证书链
// 入参: opts 可选X.509证书链校验选项
// 返回: []DigitalSignatureInfo 数字签名信息与验签结果列表, error 读取或关闭错误
func (r *Reader) VerifyDigitalSignatures(opts *x509.VerifyOptions) ([]DigitalSignatureInfo, error) {
	if r.isClosed() {
		return nil, os.ErrClosed
	}
	return r.pkg.verifyDigitalSignatures(opts)
}

// HasMacros 检测当前OOXML文档是否包含VBA宏工程或启用宏的主文档内容类型
// 返回: bool 是否包含宏
func (r *Reader) HasMacros() bool {
	if r.isClosed() {
		return false
	}
	return r.pkg.hasMacros()
}

// VBAProject 提取当前OOXML文档中的VBA宏工程二进制数据，不存在时返回ErrNotFound
// 返回: []byte VBA宏工程原始字节, error 查找、读取或关闭错误
func (r *Reader) VBAProject() ([]byte, error) {
	if r.isClosed() {
		return nil, os.ErrClosed
	}
	return r.pkg.vbaProject()
}

// ExtractImages 遍历OPC容器提取全部图像媒体部件、探测格式尺寸并反查关系引用来源
// 入参: ctx 取消Context
// 返回: []ExtractedImage 提取的图像媒体资源列表, error 提取或取消错误
func (r *Reader) ExtractImages(ctx context.Context) ([]ExtractedImage, error) {
	if r.isClosed() {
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

// ExtractTables 提取当前OOXML文档中的结构化表格数据，未实现表格提取的格式返回nil
// 入参: ctx 取消Context
// 返回: []ExtractedTable 提取的结构化表格列表, error 提取或取消错误
func (r *Reader) ExtractTables(ctx context.Context) ([]ExtractedTable, error) {
	if r.isClosed() {
		return nil, os.ErrClosed
	}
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
// 入参: ctx 取消Context
// 返回: int 文档总页数, error 查询或取消错误
func (r *Reader) PageCount(ctx context.Context) (int, error) {
	if r.isClosed() {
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
// 入参: ctx 取消Context, index 零基页面索引
// 返回: float64 页面宽度（磅）, float64 页面高度（磅）, error 查询或取消错误
func (r *Reader) PageSize(ctx context.Context, index int) (float64, float64, error) {
	if r.isClosed() {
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

// PageScene 返回指定索引页面的矢量场景树并在关闭后返回os.ErrClosed
// 入参: ctx 取消Context, index 零基页面索引
// 返回: *PageScene 页面矢量场景树, error 构建或取消错误
func (r *Reader) PageScene(ctx context.Context, index int) (*PageScene, error) {
	if r.isClosed() {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	scene, err := r.provider.pageScene(ctx, index, r.fonts)
	if err != nil {
		return nil, err
	}
	_, shared := r.provider.(*docxProvider)
	return materializePageSceneOutlines(scene, shared), nil
}

// ExtractText 提取文档全部纯文本内容
// 入参: ctx 取消Context
// 返回: string 文档纯文本内容, error 提取或取消错误
func (r *Reader) ExtractText(ctx context.Context) (string, error) {
	if r.isClosed() {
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

// Outlines 返回文档大纲目录树
// 入参: ctx 取消Context
// 返回: []OutlineItem 文档大纲节点列表, error 提取或取消错误
func (r *Reader) Outlines(ctx context.Context) ([]OutlineItem, error) {
	if r.isClosed() {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	return r.provider.outlines(ctx)
}

// Close 关闭阅读器并释放内部提供者、底层文件句柄及OpenReader创建的临时文件
// 返回: error 释放过程中遇到的首个错误
func (r *Reader) Close() error {
	if r == nil {
		return nil
	}
	r.mu.Lock()
	if r.closed {
		r.mu.Unlock()
		return nil
	}
	r.closed = true
	prov := r.provider
	f := r.file
	tempPath := r.tempPath
	r.file = nil
	r.tempPath = ""
	r.mu.Unlock()
	var firstErr error
	if prov != nil {
		if err := prov.close(); err != nil {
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

// isClosed 判断阅读器是否已经关闭
// 返回: bool 是否已关闭
func (r *Reader) isClosed() bool {
	if r == nil {
		return true
	}
	r.mu.RLock()
	closed := r.closed
	r.mu.RUnlock()
	return closed
}
