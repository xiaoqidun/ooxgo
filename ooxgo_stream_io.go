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
	"archive/zip"
	"bytes"
	"compress/flate"
	"context"
	"errors"
	"fmt"
	"io"
	"os"
	"path"
	"path/filepath"
	"sort"
	"strconv"
	"strings"
	"time"

	"github.com/xiaoqidun/gfxgo"
)

// 流式XML扫描器初始缓冲、空读保护与文本分片阈值常量
const (
	xmlStreamInitBufSize     = 64 * 1024
	xmlStreamTextChunkSize   = 32 * 1024
	xmlStreamMinProbeBuf     = 16
	xmlStreamMinFreeSpace    = 4096
	xmlStreamMaxEmptyReads   = 100
	xmlStreamMaxEntityLen    = 16
	xmlStreamMaxTokenBufSize = 16 << 20
	xmlStreamMaxElemTextSize = 64 << 20
	xmlStreamMaxCaptureSize  = 128 << 20
	xmlStreamMaxDepth        = 2048
	xmlStreamMaxNSStack      = 16384
	xmlStreamNSLinearLimit   = 16
	streamMemWarnDefault     = int64(64 << 20)
	streamMaxMemBytesDefault = int64(256 << 20)
)

// createTempFile 指向创建临时文件的底层函数，供无盘降级路径复用与测试注入
var (
	createTempFile             = os.CreateTemp
	streamMemWarnLimit         = streamMemWarnDefault
	streamMaxMemBytes          = streamMaxMemBytesDefault
	errXMLStreamTokenTooLarge  = fmt.Errorf("%w: xml token exceeds size limit", ErrLimitExceeded)
	errXMLStreamElemTooLarge   = fmt.Errorf("%w: xml element exceeds size limit", ErrLimitExceeded)
	errXMLStreamDepthTooDeep   = fmt.Errorf("%w: xml element nesting exceeds limit", ErrLimitExceeded)
	errXMLStreamNSStackTooDeep = fmt.Errorf("%w: xml namespace stack exceeds limit", ErrLimitExceeded)
)

// xmlStreamNSBinding 保存流式XML扫描器的命名空间作用域绑定（脱离滑动缓冲独立持有）
type xmlStreamNSBinding struct {
	prefix string
	uri    string
	depth  int
	prev   int
}

// xmlAttrSpan 记录单遍扫描开始标签时单个属性名与属性值相对tokStart的字节偏移区间
type xmlAttrSpan struct {
	nameStart int
	nameEnd   int
	valStart  int
	valEnd    int
}

// xmlStreamScanner 提供面向io.Reader的增量滑动缓冲零反射XML扫描器
type xmlStreamScanner struct {
	r               io.Reader
	buf             []byte
	pos             int
	end             int
	tokStart        int
	eof             bool
	readErr         error
	bomChecked      bool
	inCDATAStream   bool
	depth           int
	nsMaxDepth      int
	pendingPop      bool
	kind            xmlEventKind
	rawName         []byte
	local           []byte
	text            []byte
	attrs           []xmlAttr
	attrScratch     [16]xmlAttr
	attrSpanScratch [16]xmlAttrSpan
	nsStack         []xmlStreamNSBinding
	nsScratch       [16]xmlStreamNSBinding
	nsIndex         map[string]int
	textScratch     []byte
	inCDATA         bool
	capture         *bytes.Buffer
	capPos          int
	maxTokenBuf     int
	maxElemText     int
	maxCapture      int
	maxDepth        int
	maxNSStack      int
}

// opcStreamOverride 记录流式OPC写出器已写入部件的Override内容类型
type opcStreamOverride struct {
	name        string
	contentType string
}

// opcStreamWriter 提供O(1)常数内存真流式OPC ZIP写出器
type opcStreamWriter struct {
	zw                   *zip.Writer
	sink                 *ooxmlStreamSink
	compressionLevel     int
	defaults             map[string]string
	overrides            []opcStreamOverride
	overrideIdx          map[string]int
	written              map[string]bool
	partNames            map[string]string
	rootRels             []opcRel
	rootRelIdx           map[string]int
	rootNextRelSeq       int
	partRels             map[string][]opcRel
	partRelIdx           map[string]map[string]int
	partRelCanon         map[string]string
	partNextRelSeq       map[string]int
	hasProps             bool
	props                DocumentProperties
	stripMacros          bool
	stripPrinterSettings bool
	stripExternalLinks   bool
	deterministic        bool
	deterministicModTime time.Time
	hasStreamLimits      bool
	maxStreamPartBytes   int64
	maxCopyTotalBytes    int64
	copyTracker          opcDecompTracker
	overlapTracker       opcDecompTracker
	overlapDet           opcOverlapTracker
	partGen              uint64
	stickyErr            error
	closed               bool
}

// opcStreamPartWriter 封装单个流式OPC部件的受控io.Writer以校验部件生命周期与写错误
type opcStreamPartWriter struct {
	parent *opcStreamWriter
	dst    io.Writer
	gen    uint64
}

// streamCountingWriter 统计写入底层io.Writer的精确字节数
type streamCountingWriter struct {
	w io.Writer
	n int64
}

// limitedMemBuffer 封装无盘降级内存缓冲并在写入期间强制执行内存上限保护与阈值告警
type limitedMemBuffer struct {
	buf       bytes.Buffer
	limit     int64
	warning   WarningFunc
	nextWarn  int64
	warnLabel string
}

// ooxmlStreamSink 提供明文零拷贝或后处理/签名/加密临时文件与无盘内存降级流式写出输出目标，支持安全收尾、内存阈值诊断与错误中止清理
type ooxmlStreamSink struct {
	plainCW                    *streamCountingWriter
	outCW                      *streamCountingWriter
	tmpFile                    *os.File
	tmpPath                    string
	memBuf                     *bytes.Buffer
	pendingPostBuf             bool
	cfg                        writeConfig
	warning                    WarningFunc
	maxMemBytes                int64
	nextMemWarn                int64
	inlineExtraApplied         bool
	inlineStrictApplied        bool
	inlineDeterministicApplied bool
	finished                   bool
	aborted                    bool
	finishErr                  error
}

// newXMLStreamScanner 创建面向io.Reader的增量滑动缓冲零反射XML扫描器
// 入参: r 顺序输入流
// 返回: *xmlStreamScanner 流式XML扫描器实例
func newXMLStreamScanner(r io.Reader) *xmlStreamScanner {
	s := &xmlStreamScanner{
		r:           r,
		buf:         make([]byte, xmlStreamInitBufSize),
		maxTokenBuf: xmlStreamMaxTokenBufSize,
		maxElemText: xmlStreamMaxElemTextSize,
		maxCapture:  xmlStreamMaxCaptureSize,
		maxDepth:    xmlStreamMaxDepth,
		maxNSStack:  xmlStreamMaxNSStack,
	}
	s.attrs = s.attrScratch[:0]
	s.nsStack = s.nsScratch[:0]
	if r == nil {
		s.eof = true
	}
	return s
}

// newOPCStreamWriter 创建直接包裹池化DEFLATE压缩流的真流式OPC写出器
// 入参: w 目标输出流
// 返回: *opcStreamWriter 流式OPC写出器实例
func newOPCStreamWriter(w io.Writer) *opcStreamWriter {
	zw := zip.NewWriter(w)
	var sink *ooxmlStreamSink
	if s, ok := w.(*ooxmlStreamSink); ok {
		sink = s
	}
	sw := &opcStreamWriter{
		zw:               zw,
		sink:             sink,
		compressionLevel: gfxgo.FlateDefaultCompression,
		defaults: map[string]string{
			"rels": ctRels,
			"xml":  ctXML,
		},
		overrideIdx:    make(map[string]int),
		written:        make(map[string]bool),
		partNames:      make(map[string]string),
		rootRelIdx:     make(map[string]int),
		partRels:       make(map[string][]opcRel),
		partRelIdx:     make(map[string]map[string]int),
		partRelCanon:   make(map[string]string),
		partNextRelSeq: make(map[string]int),
	}
	if sink != nil {
		sw.stripMacros = sink.cfg.stripMacros
		sw.stripPrinterSettings = sink.cfg.stripPrinterSettings
		sw.stripExternalLinks = sink.cfg.stripExternalLinks
		if sink.cfg.deterministic {
			sw.deterministic = true
			sw.deterministicModTime = sink.cfg.effectiveDeterministicModTime()
		}
	}
	zw.RegisterCompressor(zip.Deflate, func(dst io.Writer) (io.WriteCloser, error) {
		lvl := sw.compressionLevel
		if !isValidCompressionLevel(lvl) {
			lvl = gfxgo.FlateDefaultCompression
		}
		return &pooledFlateWriteCloser{fw: gfxgo.AcquireFlateWriter(dst, lvl)}, nil
	})
	return sw
}

// emitStreamWarning 在配置诊断回调时向调用方报告流式缓冲或无盘降级诊断信息
// 入参: fn 诊断回调函数, code 诊断码, msg 诊断详情
func emitStreamWarning(fn WarningFunc, code, msg string) {
	if fn == nil {
		return
	}
	fn(Diagnostic{
		Stage:   "stream",
		Code:    code,
		Message: msg,
	})
}

// newOOXMLStreamSink 创建明文零拷贝或后处理/签名/加密临时文件流式写出目标，仅在确实需要暂存时建盘或触发无盘内存降级诊断
// 入参: w 目标输出流, cfg 内部写出配置
// 返回: *ooxmlStreamSink 流式输出目标实例, error 参数或初始化错误
func newOOXMLStreamSink(w io.Writer, cfg writeConfig) (*ooxmlStreamSink, error) {
	if w == nil {
		clear(cfg.encryption.Password)
		return nil, fmt.Errorf("%w: nil writer", ErrNilArgument)
	}
	outCW := &streamCountingWriter{w: w}
	maxMem := resolveContainerLimit(cfg.maxMemoryBytes, streamMaxMemBytes)
	if !cfg.encrypted && len(cfg.signatures) == 0 && !cfg.needsStreamPostProcess() {
		return &ooxmlStreamSink{
			plainCW:     outCW,
			outCW:       outCW,
			cfg:         cfg,
			warning:     cfg.warning,
			maxMemBytes: maxMem,
		}, nil
	}
	if !cfg.encrypted && len(cfg.signatures) == 0 {
		return &ooxmlStreamSink{
			outCW:          outCW,
			pendingPostBuf: true,
			cfg:            cfg,
			warning:        cfg.warning,
			maxMemBytes:    maxMem,
			nextMemWarn:    streamMemWarnLimit,
		}, nil
	}
	if cfg.disableTempFiles {
		emitStreamWarning(cfg.warning, "disklessFallback", "temp files disabled by option, buffering stream output in memory")
		memBuf := &bytes.Buffer{}
		return &ooxmlStreamSink{
			plainCW:     &streamCountingWriter{w: memBuf},
			outCW:       outCW,
			memBuf:      memBuf,
			cfg:         cfg,
			warning:     cfg.warning,
			maxMemBytes: maxMem,
			nextMemWarn: streamMemWarnLimit,
		}, nil
	}
	tmpFile, err := createTempFile(cfg.tempDir, "ooxgo-enc-*")
	if err != nil {
		emitStreamWarning(cfg.warning, "disklessFallback", fmt.Sprintf("temp file unavailable, falling back to memory buffer: %v", err))
		memBuf := &bytes.Buffer{}
		return &ooxmlStreamSink{
			plainCW:     &streamCountingWriter{w: memBuf},
			outCW:       outCW,
			memBuf:      memBuf,
			cfg:         cfg,
			warning:     cfg.warning,
			maxMemBytes: maxMem,
			nextMemWarn: streamMemWarnLimit,
		}, nil
	}
	return &ooxmlStreamSink{
		plainCW:     &streamCountingWriter{w: tmpFile},
		outCW:       outCW,
		tmpFile:     tmpFile,
		tmpPath:     tmpFile.Name(),
		cfg:         cfg,
		warning:     cfg.warning,
		maxMemBytes: maxMem,
		nextMemWarn: streamMemWarnLimit,
	}, nil
}

// saveOOXMLFileAtomic 通过同目录临时文件原子落盘OOXML文档，无盘环境下自动降级为受内存上限保护的缓冲写出
// 入参: ctx 取消上下文, filePath 目标文件路径, writeFn 执行实际流式写出的回调函数
// 返回: error 写出、超限、原子替换或取消错误
func saveOOXMLFileAtomic(ctx context.Context, filePath string, writeFn func(io.Writer) (int64, error)) error {
	return saveOOXMLFileAtomicWithConfig(ctx, filePath, writeConfig{}, writeFn)
}

// saveOOXMLFileAtomicWithConfig 携带可选无盘开关与内存上限配置原子落盘OOXML文档，防无盘回退无界内存缓冲OOM
// 入参: ctx 取消上下文, filePath 目标文件路径, cfg 写出配置（使用disableTempFiles、maxMemoryBytes与warning）, writeFn 执行实际流式写出的回调函数
// 返回: error 写出、超限、原子替换或取消错误
func saveOOXMLFileAtomicWithConfig(ctx context.Context, filePath string, cfg writeConfig, writeFn func(io.Writer) (int64, error)) error {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if strings.TrimSpace(filePath) == "" {
		return fmt.Errorf("%w: empty file path", ErrInvalidReference)
	}
	if writeFn == nil {
		return fmt.Errorf("%w: nil write callback", ErrNilArgument)
	}
	mode := os.FileMode(0o644)
	if info, serr := os.Stat(filePath); serr == nil && info.Mode().IsRegular() {
		mode = info.Mode().Perm()
	}
	dir := filepath.Dir(filePath)
	var tmpFile *os.File
	var err error
	if !cfg.disableTempFiles {
		tmpFile, err = createTempFile(dir, ".ooxgo-save-*")
	}
	if cfg.disableTempFiles || err != nil {
		maxMem := resolveContainerLimit(cfg.maxMemoryBytes, streamMaxMemBytes)
		buf := limitedMemBuffer{
			limit:     maxMem,
			warning:   cfg.warning,
			nextWarn:  streamMemWarnLimit,
			warnLabel: "in-memory atomic save buffer",
		}
		if _, werr := writeFn(&buf); werr != nil {
			clear(buf.buf.Bytes())
			return werr
		}
		if cerr := ctx.Err(); cerr != nil {
			clear(buf.buf.Bytes())
			return cerr
		}
		data := buf.buf.Bytes()
		werr := os.WriteFile(filePath, data, mode)
		clear(data)
		return werr
	}
	tmpPath := tmpFile.Name()
	cleanup := true
	defer func() {
		if cleanup {
			_ = os.Remove(tmpPath)
		}
	}()
	if _, werr := writeFn(tmpFile); werr != nil {
		_ = tmpFile.Close()
		return werr
	}
	if cerr := ctx.Err(); cerr != nil {
		_ = tmpFile.Close()
		return cerr
	}
	_ = tmpFile.Chmod(mode)
	if cerr := tmpFile.Close(); cerr != nil {
		return cerr
	}
	if cerr := ctx.Err(); cerr != nil {
		return cerr
	}
	if rerr := os.Rename(tmpPath, filePath); rerr != nil {
		if errors.Is(rerr, os.ErrExist) {
			bakPath := tmpPath + ".bak"
			if berr := os.Rename(filePath, bakPath); berr == nil {
				if rerr2 := os.Rename(tmpPath, filePath); rerr2 == nil {
					cleanup = false
					_ = os.Remove(bakPath)
					return nil
				}
				_ = os.Rename(bakPath, filePath)
			}
		}
		return rerr
	}
	cleanup = false
	return nil
}

// isXMLEntityBodyByte 判断字节是否可能出现在XML标准或数字实体名称内部
// 入参: b 待判定字节
// 返回: bool 是否为合法XML实体主体字节
func isXMLEntityBodyByte(b byte) bool {
	return (b >= 'a' && b <= 'z') || (b >= 'A' && b <= 'Z') || (b >= '0' && b <= '9') || b == '#'
}

// xmlSafeTextCut 计算流式文本分片的安全字节截断点以防劈裂UTF-8字符或XML实体
// 入参: b 待分片文本字节切片
// 返回: int 安全截断字节长度
func xmlSafeTextCut(b []byte) int {
	cut := len(b)
	if cut == 0 {
		return 0
	}
	for back := 1; back <= 3 && back <= cut; back++ {
		c := b[cut-back]
		if c&0xC0 != 0x80 {
			var seqLen int
			switch {
			case c < 0x80:
				seqLen = 1
			case c&0xE0 == 0xC0:
				seqLen = 2
			case c&0xF0 == 0xE0:
				seqLen = 3
			case c&0xF8 == 0xF0:
				seqLen = 4
			default:
				seqLen = 1
			}
			if back < seqLen {
				cut -= back
			}
			break
		}
	}
	winStart := cut - (xmlStreamMaxEntityLen - 1)
	if winStart < 0 {
		winStart = 0
	}
	if amp := bytes.LastIndexByte(b[winStart:cut], '&'); amp >= 0 {
		ampPos := winStart + amp
		if ampPos > 0 && bytes.IndexByte(b[ampPos:cut], ';') < 0 {
			maybeEntity := true
			for i := ampPos + 1; i < cut; i++ {
				if !isXMLEntityBodyByte(b[i]) {
					maybeEntity = false
					break
				}
			}
			if maybeEntity {
				cut = ampPos
			}
		}
	}
	return cut
}

// resolveStreamXMLBufferLimit 按流式优先原则计算流式XML与MCE单标签缓冲上限（-1不限，0默认）
// 入参: rawPartBytes 原始内存单部件上限, streamBytes 生效流式单部件上限
// 返回: int64 生效流式XML/MCE缓冲上限（<0表示不限，>0表示显式上限，0表示维持默认）
func resolveStreamXMLBufferLimit(rawPartBytes, streamBytes int64) int64 {
	if streamBytes < 0 {
		return -1
	}
	if streamBytes > 0 {
		return streamBytes
	}
	if rawPartBytes < 0 {
		return -1
	}
	if rawPartBytes > 0 {
		return rawPartBytes
	}
	return 0
}

// xmlSafeUTF8Cut 计算流式CDATA分片的安全UTF-8字节截断点
// 入参: b 待分片字节切片
// 返回: int 安全UTF-8截断字节长度
func xmlSafeUTF8Cut(b []byte) int {
	cut := len(b)
	if cut == 0 {
		return 0
	}
	for back := 1; back <= 3 && back <= cut; back++ {
		c := b[cut-back]
		if c&0xC0 != 0x80 {
			var seqLen int
			switch {
			case c < 0x80:
				seqLen = 1
			case c&0xE0 == 0xC0:
				seqLen = 2
			case c&0xF0 == 0xE0:
				seqLen = 3
			case c&0xF8 == 0xF0:
				seqLen = 4
			default:
				seqLen = 1
			}
			if back < seqLen {
				cut -= back
			}
			break
		}
	}
	return cut
}

// tokenBufLimit 返回流式扫描器单标签缓冲字节上限（0表示不限）
// 返回: int 最大标签缓冲字节数
func (s *xmlStreamScanner) tokenBufLimit() int {
	if s.maxTokenBuf < 0 {
		return 0
	}
	if s.maxTokenBuf > 0 {
		return s.maxTokenBuf
	}
	return xmlStreamMaxTokenBufSize
}

// effectiveBufLimit 返回流式扫描器物理滑动缓冲容量上限（不低于最小词法前瞻窗口）
// 返回: int 物理滑动缓冲最大字节数（0表示不限）
func (s *xmlStreamScanner) effectiveBufLimit() int {
	maxBuf := s.tokenBufLimit()
	if maxBuf > 0 && maxBuf < xmlStreamMinProbeBuf {
		return xmlStreamMinProbeBuf
	}
	return maxBuf
}

// textChunkThreshold 返回流式文本与空白动态分片字节阈值
// 返回: int 文本分片触发字节数
func (s *xmlStreamScanner) textChunkThreshold() int {
	chunk := xmlStreamTextChunkSize
	if eff := s.effectiveBufLimit(); eff > 0 && eff < chunk {
		return eff
	}
	return chunk
}

// cdataChunkThreshold 返回流式CDATA动态分片字节阈值
// 返回: int CDATA分片触发字节数
func (s *xmlStreamScanner) cdataChunkThreshold() int {
	chunk := xmlStreamTextChunkSize + 2
	if eff := s.effectiveBufLimit(); eff > 0 && eff < chunk {
		return eff
	}
	return chunk
}

// setTokenBufLimit 同步设置流式扫描器单标签、文本与捕获字节上限并在未开始读取时安全收缩物理缓冲
// 入参: limit 缓冲上限（<0不限，>0显式上限）
func (s *xmlStreamScanner) setTokenBufLimit(limit int) {
	if s == nil || limit == 0 {
		return
	}
	if limit < 0 {
		s.maxTokenBuf = -1
		s.maxElemText = -1
		s.maxCapture = -1
		return
	}
	s.maxTokenBuf = limit
	s.maxElemText = limit
	s.maxCapture = limit
	bufSize := limit
	if bufSize < xmlStreamMinProbeBuf {
		bufSize = xmlStreamMinProbeBuf
	}
	if s.end == 0 && bufSize < len(s.buf) {
		s.buf = make([]byte, bufSize)
	}
}

// elemTextLimit 返回流式扫描器单元素文本收集字节上限（0表示不限）
// 返回: int 最大元素文本字节数
func (s *xmlStreamScanner) elemTextLimit() int {
	if s.maxElemText < 0 {
		return 0
	}
	if s.maxElemText > 0 {
		return s.maxElemText
	}
	return xmlStreamMaxElemTextSize
}

// captureLimit 返回流式扫描器单元素原始XML子树捕获字节上限（0表示不限）
// 返回: int 最大子树捕获字节数
func (s *xmlStreamScanner) captureLimit() int {
	if s.maxCapture < 0 {
		return 0
	}
	if s.maxCapture > 0 {
		return s.maxCapture
	}
	return xmlStreamMaxCaptureSize
}

// depthLimit 返回流式扫描器最大元素嵌套深度上限（0表示不限）
// 返回: int 最大嵌套深度
func (s *xmlStreamScanner) depthLimit() int {
	if s.maxDepth < 0 {
		return 0
	}
	if s.maxDepth > 0 {
		return s.maxDepth
	}
	return xmlStreamMaxDepth
}

// nsStackLimit 返回流式扫描器活跃命名空间栈条目总数上限（0表示不限）
// 返回: int 最大命名空间栈条目数
func (s *xmlStreamScanner) nsStackLimit() int {
	if s.maxNSStack < 0 {
		return 0
	}
	if s.maxNSStack > 0 {
		return s.maxNSStack
	}
	return xmlStreamMaxNSStack
}

// applyOPCPackageLimits 按已打开OPC容器的流式单部件与嵌套深度配置同步流式XML扫描器安全上限
// 入参: pkg 只读OPC容器包（可为nil）
func (s *xmlStreamScanner) applyOPCPackageLimits(pkg *opcPackage) {
	if s == nil || pkg == nil {
		return
	}
	effBufLim := resolveStreamXMLBufferLimit(pkg.rawMaxPartBytes, pkg.maxStreamBytes)
	if effBufLim < 0 {
		s.setTokenBufLimit(-1)
	} else if effBufLim > 0 {
		maxInt := int64(int(^uint(0) >> 1))
		lim := effBufLim
		if lim > maxInt {
			lim = maxInt
		}
		if int(lim) > 0 {
			s.setTokenBufLimit(int(lim))
		}
	}
	if pkg.maxDepth < 0 {
		s.maxDepth = -1
		s.maxNSStack = -1
	} else if pkg.maxDepth > 0 {
		s.maxDepth = pkg.maxDepth
		if pkg.maxDepth > xmlStreamMaxNSStack/2 {
			s.maxNSStack = pkg.maxDepth * 2
		}
	}
}

// failLimit 记录流式扫描器安全上限错误并立即置为终止态
// 入参: err 安全上限错误
// 返回: bool 固定返回false中止事件流
func (s *xmlStreamScanner) failLimit(err error) bool {
	if s.readErr == nil {
		s.readErr = err
	}
	s.eof = true
	s.pos = s.end
	s.kind = xmlEOF
	s.rawName = nil
	s.local = nil
	s.text = nil
	s.attrs = s.attrScratch[:0]
	s.inCDATA = false
	s.inCDATAStream = false
	s.pendingPop = false
	return false
}

// pushNS 向流式扫描器压入命名空间作用域绑定并在超限时中止，超过线性阈值自动启用O(1)前缀索引
// 入参: prefix 命名空间前缀, uri 命名空间URI
// 返回: bool 是否压栈成功
func (s *xmlStreamScanner) pushNS(prefix, uri string) bool {
	if nsLim := s.nsStackLimit(); nsLim > 0 && len(s.nsStack) >= nsLim {
		return s.failLimit(errXMLStreamNSStackTooDeep)
	}
	if s.nsIndex == nil && len(s.nsStack) >= xmlStreamNSLinearLimit {
		idxMap := make(map[string]int, len(s.nsStack)+8)
		for i := range s.nsStack {
			p := s.nsStack[i].prefix
			if old, ok := idxMap[p]; ok {
				s.nsStack[i].prev = old
			} else {
				s.nsStack[i].prev = -1
			}
			idxMap[p] = i
		}
		s.nsIndex = idxMap
	}
	prev := -1
	if s.nsIndex != nil {
		if old, ok := s.nsIndex[prefix]; ok {
			prev = old
		}
		s.nsIndex[prefix] = len(s.nsStack)
	}
	s.nsStack = append(s.nsStack, xmlStreamNSBinding{
		prefix: prefix,
		uri:    uri,
		depth:  s.depth,
		prev:   prev,
	})
	s.nsMaxDepth = s.depth
	return true
}

// compact 平移滑动缓冲丢弃drop之前的已消费字节并同步刷新捕获缓冲
// 入参: drop 待丢弃的前缀字节数
func (s *xmlStreamScanner) compact(drop int) {
	if drop <= 0 {
		return
	}
	if drop > s.end {
		drop = s.end
	}
	if s.capture != nil && drop > s.capPos {
		capLimit := s.captureLimit()
		addLen := drop - s.capPos
		if capLimit > 0 && s.capture.Len() > capLimit-addLen {
			if s.readErr == nil {
				s.readErr = errXMLStreamElemTooLarge
			}
			s.eof = true
			s.capture = nil
			s.capPos = 0
		} else {
			s.capture.Write(s.buf[s.capPos:drop])
			s.capPos = drop
		}
	}
	copy(s.buf, s.buf[drop:s.end])
	s.end -= drop
	s.pos -= drop
	if s.tokStart >= drop {
		s.tokStart -= drop
	} else {
		s.tokStart = 0
	}
	if s.capture != nil {
		s.capPos -= drop
	}
}

// fillMore 在保留keepFrom起有效字节的前提下从底层io.Reader增量读入更多数据
// 入参: keepFrom 必须保留的数据起始偏移
// 返回: int 缓冲压缩平移字节数, bool 是否成功读入新数据
func (s *xmlStreamScanner) fillMore(keepFrom int) (int, bool) {
	if s.eof {
		return 0, false
	}
	shifted := 0
	if keepFrom > 0 && (s.end == len(s.buf) || len(s.buf)-s.end < xmlStreamMinFreeSpace) {
		s.compact(keepFrom)
		shifted = keepFrom
		if s.eof {
			return shifted, false
		}
	}
	if s.end == len(s.buf) {
		maxBuf := s.effectiveBufLimit()
		if maxBuf > 0 && len(s.buf) >= maxBuf {
			if s.readErr == nil {
				s.readErr = errXMLStreamTokenTooLarge
			}
			s.eof = true
			return shifted, false
		}
		newCap := len(s.buf) * 2
		if newCap <= len(s.buf) {
			if maxBuf > 0 {
				newCap = maxBuf
			} else {
				if s.readErr == nil {
					s.readErr = errXMLStreamTokenTooLarge
				}
				s.eof = true
				return shifted, false
			}
		} else if maxBuf > 0 && newCap > maxBuf {
			newCap = maxBuf
		}
		grown := make([]byte, newCap)
		copy(grown, s.buf[:s.end])
		s.buf = grown
	}
	for tries := 0; tries < xmlStreamMaxEmptyReads; tries++ {
		n, err := s.r.Read(s.buf[s.end:])
		if n > 0 {
			s.end += n
		}
		if err != nil {
			if !errors.Is(err, io.EOF) && s.readErr == nil {
				s.readErr = err
			}
			s.eof = true
			return shifted, n > 0
		}
		if n > 0 {
			return shifted, true
		}
	}
	if s.readErr == nil {
		s.readErr = io.ErrNoProgress
	}
	s.eof = true
	return shifted, false
}

// ensureAvail 确保当前位置s.pos起至少有need字节可读或已到达流末尾
// 入参: need 期望可用的最小字节数
// 返回: bool 是否满足可用字节数要求
func (s *xmlStreamScanner) ensureAvail(need int) bool {
	for s.end-s.pos < need {
		if _, ok := s.fillMore(s.pos); !ok {
			return s.end-s.pos >= need
		}
	}
	return true
}

// popNSScope 弹出当前结束元素深度的全部命名空间作用域绑定并同步恢复O(1)前缀索引与活跃最大深度
func (s *xmlStreamScanner) popNSScope() {
	n := len(s.nsStack)
	for n > 0 && s.nsStack[n-1].depth >= s.depth {
		n--
		b := s.nsStack[n]
		if s.nsIndex != nil {
			if b.prev >= 0 {
				s.nsIndex[b.prefix] = b.prev
			} else {
				delete(s.nsIndex, b.prefix)
			}
		}
		s.nsStack[n] = xmlStreamNSBinding{}
	}
	s.nsStack = s.nsStack[:n]
	if n > 0 {
		s.nsMaxDepth = s.nsStack[n-1].depth
	} else {
		s.nsMaxDepth = 0
	}
	if s.depth > 0 {
		s.depth--
	}
	s.pendingPop = false
}

// nextCDATAChunk 读取当前CDATA流中的下一个完整或安全分片文本事件
// 返回: bool 是否产出有效文本事件
func (s *xmlStreamScanner) nextCDATAChunk() bool {
	s.tokStart = s.pos
	scanPos := s.pos
	for {
		searchStart := scanPos
		if searchStart > s.tokStart+2 {
			searchStart -= 2
		} else {
			searchStart = s.tokStart
		}
		if idx := bytes.Index(s.buf[searchStart:s.end], []byte("]]>")); idx >= 0 {
			endPos := searchStart + idx
			s.text = s.buf[s.tokStart:endPos]
			s.pos = endPos + 3
			s.inCDATAStream = false
			s.kind = xmlText
			s.rawName = nil
			s.local = nil
			s.attrs = s.attrScratch[:0]
			s.inCDATA = true
			return true
		}
		if s.eof {
			return s.failLimit(fmt.Errorf("unterminated xml cdata section: %w", io.ErrUnexpectedEOF))
		}
		avail := s.end - s.tokStart
		if avail >= s.cdataChunkThreshold() {
			safeLimit := avail - 2
			cut := xmlSafeUTF8Cut(s.buf[s.tokStart : s.tokStart+safeLimit])
			if cut > 0 {
				s.text = s.buf[s.tokStart : s.tokStart+cut]
				s.pos = s.tokStart + cut
				s.kind = xmlText
				s.rawName = nil
				s.local = nil
				s.attrs = s.attrScratch[:0]
				s.inCDATA = true
				return true
			}
		}
		scanPos = s.end
		shifted, ok := s.fillMore(s.tokStart)
		scanPos -= shifted
		if !ok {
			continue
		}
	}
}

// skipComment 流式跳过XML注释直至-->闭合，EOF未闭合时记录截断错误
func (s *xmlStreamScanner) skipComment() {
	s.pos += 4
	for {
		if idx := bytes.Index(s.buf[s.pos:s.end], []byte("-->")); idx >= 0 {
			s.pos += idx + 3
			return
		}
		if s.eof {
			s.failLimit(fmt.Errorf("unterminated xml comment: %w", io.ErrUnexpectedEOF))
			return
		}
		if s.end-s.pos > 2 {
			s.pos = s.end - 2
		}
		_, _ = s.fillMore(s.pos)
	}
}

// skipPI 流式跳过XML处理指令直至?>闭合，EOF未闭合时记录截断错误
func (s *xmlStreamScanner) skipPI() {
	s.pos += 2
	for {
		if idx := bytes.Index(s.buf[s.pos:s.end], []byte("?>")); idx >= 0 {
			s.pos += idx + 2
			return
		}
		if s.eof {
			s.failLimit(fmt.Errorf("unterminated xml processing instruction: %w", io.ErrUnexpectedEOF))
			return
		}
		if s.end-s.pos > 1 {
			s.pos = s.end - 1
		}
		_, _ = s.fillMore(s.pos)
	}
}

// skipDeclaration 流式跳过DOCTYPE等<!声明并正确处理内部注释、处理指令、引号与嵌套>，EOF未闭合时记录截断错误
func (s *xmlStreamScanner) skipDeclaration() {
	s.pos += 2
	depth := 1
	var quote byte
	for depth > 0 {
		if s.readErr != nil {
			s.pos = s.end
			return
		}
		if !s.ensureAvail(1) {
			s.failLimit(fmt.Errorf("unterminated xml declaration: %w", io.ErrUnexpectedEOF))
			return
		}
		b := s.buf[s.pos]
		if quote != 0 {
			s.pos++
			if b == quote {
				quote = 0
			}
			continue
		}
		switch b {
		case '"', '\'':
			quote = b
			s.pos++
		case '<':
			if s.ensureAvail(4) && s.buf[s.pos+1] == '!' && s.buf[s.pos+2] == '-' && s.buf[s.pos+3] == '-' {
				s.skipComment()
				continue
			}
			if s.ensureAvail(2) && s.buf[s.pos+1] == '?' {
				s.skipPI()
				continue
			}
			depth++
			s.pos++
		case '>':
			depth--
			s.pos++
		default:
			s.pos++
		}
	}
}

// scanEndTag 流式扫描并解析完整XML结束标签（优先缓冲内单步直扫，遇到未闭合EOF截断时返回语法错误）
// 返回: bool 是否成功解析结束标签事件
func (s *xmlStreamScanner) scanEndTag() bool {
	s.tokStart = s.pos
	if s.pos+2 < s.end {
		if gt := bytes.IndexByte(s.buf[s.pos+2:s.end], '>'); gt >= 0 {
			closePos := s.pos + 2 + gt
			if maxBuf := s.tokenBufLimit(); maxBuf > 0 && closePos+1-s.tokStart > maxBuf {
				return s.failLimit(errXMLStreamTokenTooLarge)
			}
			data := s.buf
			p := s.pos + 2
			for p < closePos && isXMLSpace(data[p]) {
				p++
			}
			nameStart := p
			colonPos := -1
			for p < closePos && !isXMLSpace(data[p]) {
				if data[p] == ':' {
					colonPos = p
				}
				p++
			}
			s.rawName = data[nameStart:p]
			if colonPos >= 0 {
				s.local = data[colonPos+1 : p]
			} else {
				s.local = s.rawName
			}
			s.pos = closePos + 1
			s.kind = xmlEnd
			s.pendingPop = true
			s.text = nil
			s.attrs = s.attrScratch[:0]
			s.inCDATA = false
			return true
		}
	}
	scanPos := s.pos + 2
	closePos := -1
	closed := false
	for {
		if gt := bytes.IndexByte(s.buf[scanPos:s.end], '>'); gt >= 0 {
			closePos = scanPos + gt
			closed = true
			break
		}
		if s.eof {
			break
		}
		scanPos = s.end
		shifted, _ := s.fillMore(s.tokStart)
		scanPos -= shifted
	}
	if !closed {
		return s.failLimit(fmt.Errorf("unterminated xml end tag: %w", io.ErrUnexpectedEOF))
	}
	if maxBuf := s.tokenBufLimit(); maxBuf > 0 && closePos+1-s.tokStart > maxBuf {
		return s.failLimit(errXMLStreamTokenTooLarge)
	}
	p := s.tokStart + 2
	for p < closePos && isXMLSpace(s.buf[p]) {
		p++
	}
	nameStart := p
	for p < closePos && !isXMLSpace(s.buf[p]) && s.buf[p] != '>' {
		p++
	}
	s.rawName = s.buf[nameStart:p]
	s.local = xmlLocalNameBytes(s.rawName)
	s.pos = closePos + 1
	s.kind = xmlEnd
	s.pendingPop = true
	s.text = nil
	s.attrs = s.attrScratch[:0]
	s.inCDATA = false
	return true
}

// ensureRel 确保相对当前tokStart的rel偏移处至少有一字节可读或已到达流末尾
// 入参: rel 相对s.tokStart的字节偏移
// 返回: bool 是否存在可读字节
func (s *xmlStreamScanner) ensureRel(rel int) bool {
	for s.tokStart+rel >= s.end {
		if _, ok := s.fillMore(s.tokStart); !ok {
			return s.tokStart+rel < s.end
		}
	}
	return true
}

// scanStartTagFast 对完全落在当前滑动缓冲内的开始或自闭合标签执行单遍零二次拷贝直扫
// 返回: bool 是否已在快路径完成处理（false表示跨缓冲需交由慢路径继续）, bool 快路径处理时是否成功解析出有效标签事件（false表示出错或终止）
func (s *xmlStreamScanner) scanStartTagFast() (bool, bool) {
	base := s.pos
	end := s.end
	if base+2 >= end {
		return false, false
	}
	data := s.buf
	p := base + 1
	nameStart := p
	colonPos := -1
	for p < end {
		b := data[p]
		if isXMLSpace(b) || b == '>' || b == '/' {
			break
		}
		if b == ':' {
			colonPos = p
		}
		p++
	}
	if p >= end {
		return false, false
	}
	nameEnd := p
	attrs := s.attrScratch[:0]
	selfClose := false
	hasNS := false
	for {
		for p < end && isXMLSpace(data[p]) {
			p++
		}
		if p >= end {
			return false, false
		}
		b := data[p]
		if b == '>' {
			p++
			break
		}
		if b == '/' {
			selfClose = true
			p++
			for p < end && isXMLSpace(data[p]) {
				p++
			}
			if p >= end {
				return false, false
			}
			if data[p] != '>' {
				return false, false
			}
			p++
			break
		}
		anStart := p
		for p < end {
			c := data[p]
			if isXMLSpace(c) || c == '=' || c == '>' || c == '/' {
				break
			}
			p++
		}
		if p >= end {
			return false, false
		}
		anEnd := p
		for p < end && isXMLSpace(data[p]) {
			p++
		}
		if p >= end {
			return false, false
		}
		avStart, avEnd := p, p
		if data[p] == '=' {
			p++
			for p < end && isXMLSpace(data[p]) {
				p++
			}
			if p >= end {
				return false, false
			}
			q := data[p]
			if q == '"' || q == '\'' {
				p++
				avStart = p
				idx := bytes.IndexByte(data[p:end], q)
				if idx < 0 {
					return false, false
				}
				avEnd = p + idx
				p = avEnd + 1
			} else {
				avStart = p
				for p < end {
					c := data[p]
					if isXMLSpace(c) || c == '>' || c == '/' {
						break
					}
					p++
				}
				if p >= end {
					return false, false
				}
				avEnd = p
			}
		}
		if anEnd > anStart {
			an := data[anStart:anEnd]
			attrs = append(attrs, xmlAttr{name: an, value: data[avStart:avEnd]})
			if len(an) >= 5 && an[0] == 'x' && an[1] == 'm' && an[2] == 'l' && an[3] == 'n' && an[4] == 's' {
				hasNS = true
			}
		}
	}
	if maxBuf := s.tokenBufLimit(); maxBuf > 0 && p-base > maxBuf {
		return true, s.failLimit(errXMLStreamTokenTooLarge)
	}
	if s.readErr != nil && p >= end {
		s.pos = end
		s.kind = xmlEOF
		s.rawName = nil
		s.local = nil
		s.text = nil
		s.attrs = s.attrScratch[:0]
		s.inCDATA = false
		return true, false
	}
	if dLim := s.depthLimit(); dLim > 0 && s.depth >= dLim {
		return true, s.failLimit(errXMLStreamDepthTooDeep)
	}
	s.tokStart = base
	s.rawName = data[nameStart:nameEnd]
	if colonPos >= 0 {
		s.local = data[colonPos+1 : nameEnd]
	} else {
		s.local = s.rawName
	}
	s.text = nil
	s.inCDATA = false
	s.depth++
	s.attrs = attrs
	if hasNS {
		for i := range attrs {
			an := attrs[i].name
			if len(an) >= 5 && an[0] == 'x' && an[1] == 'm' && an[2] == 'l' && an[3] == 'n' && an[4] == 's' {
				if len(an) == 5 {
					if !s.pushNS("", decodeXMLText(attrs[i].value)) {
						return true, false
					}
				} else if len(an) > 6 && an[5] == ':' {
					if !s.pushNS(string(an[6:]), decodeXMLText(attrs[i].value)) {
						return true, false
					}
				}
			}
		}
	}
	s.pos = p
	if selfClose {
		s.kind = xmlSelfClose
		s.pendingPop = true
	} else {
		s.kind = xmlStart
	}
	return true, true
}

// scanStartTag 单遍零分配状态机流式扫描并解析XML开始或自闭合标签及属性与命名空间绑定
// 返回: bool 是否成功解析开始或自闭合标签事件
func (s *xmlStreamScanner) scanStartTag() bool {
	if handled, ok := s.scanStartTagFast(); handled {
		return ok
	}
	s.tokStart = s.pos
	rel := 1
	nameStart := 1
	for {
		base := s.tokStart
		avail := s.end - base
		data := s.buf
		for rel < avail {
			b := data[base+rel]
			if isXMLSpace(b) || b == '>' || b == '/' {
				break
			}
			rel++
		}
		if rel < avail {
			break
		}
		if !s.ensureRel(rel) {
			break
		}
	}
	nameEnd := rel
	spans := s.attrSpanScratch[:0]
	selfClose := false
	tagClosed := false
	for {
		for {
			base := s.tokStart
			avail := s.end - base
			data := s.buf
			for rel < avail && isXMLSpace(data[base+rel]) {
				rel++
			}
			if rel < avail || !s.ensureRel(rel) {
				break
			}
		}
		if s.tokStart+rel >= s.end {
			break
		}
		b := s.buf[s.tokStart+rel]
		if b == '>' {
			rel++
			tagClosed = true
			break
		}
		if b == '/' {
			selfClose = true
			rel++
			for {
				base := s.tokStart
				avail := s.end - base
				data := s.buf
				for rel < avail && isXMLSpace(data[base+rel]) {
					rel++
				}
				if rel < avail || !s.ensureRel(rel) {
					break
				}
			}
			if s.tokStart+rel < s.end && s.buf[s.tokStart+rel] == '>' {
				rel++
				tagClosed = true
			}
			break
		}
		anStart := rel
		for {
			base := s.tokStart
			avail := s.end - base
			data := s.buf
			for rel < avail {
				c := data[base+rel]
				if isXMLSpace(c) || c == '=' || c == '>' || c == '/' {
					break
				}
				rel++
			}
			if rel < avail || !s.ensureRel(rel) {
				break
			}
		}
		anEnd := rel
		for {
			base := s.tokStart
			avail := s.end - base
			data := s.buf
			for rel < avail && isXMLSpace(data[base+rel]) {
				rel++
			}
			if rel < avail || !s.ensureRel(rel) {
				break
			}
		}
		avStart, avEnd := rel, rel
		if s.tokStart+rel < s.end && s.buf[s.tokStart+rel] == '=' {
			rel++
			for {
				base := s.tokStart
				avail := s.end - base
				data := s.buf
				for rel < avail && isXMLSpace(data[base+rel]) {
					rel++
				}
				if rel < avail || !s.ensureRel(rel) {
					break
				}
			}
			if s.tokStart+rel < s.end {
				q := s.buf[s.tokStart+rel]
				if q == '"' || q == '\'' {
					rel++
					avStart = rel
					for {
						base := s.tokStart
						idx := bytes.IndexByte(s.buf[base+rel:s.end], q)
						if idx >= 0 {
							avEnd = rel + idx
							rel = avEnd + 1
							break
						}
						rel = s.end - base
						if !s.ensureRel(rel) {
							avEnd = rel
							break
						}
					}
				} else {
					avStart = rel
					for {
						base := s.tokStart
						avail := s.end - base
						data := s.buf
						for rel < avail {
							c := data[base+rel]
							if isXMLSpace(c) || c == '>' || c == '/' {
								break
							}
							rel++
						}
						if rel < avail || !s.ensureRel(rel) {
							break
						}
					}
					avEnd = rel
				}
			}
		}
		if anEnd > anStart {
			spans = append(spans, xmlAttrSpan{
				nameStart: anStart,
				nameEnd:   anEnd,
				valStart:  avStart,
				valEnd:    avEnd,
			})
		}
	}
	base := s.tokStart
	if !tagClosed {
		return s.failLimit(fmt.Errorf("unterminated xml start tag: %w", io.ErrUnexpectedEOF))
	}
	if maxBuf := s.tokenBufLimit(); maxBuf > 0 && rel > maxBuf {
		return s.failLimit(errXMLStreamTokenTooLarge)
	}
	if s.readErr != nil && base+rel >= s.end {
		s.pos = s.end
		s.kind = xmlEOF
		s.rawName = nil
		s.local = nil
		s.text = nil
		s.attrs = s.attrScratch[:0]
		s.inCDATA = false
		return false
	}
	data := s.buf
	if dLim := s.depthLimit(); dLim > 0 && s.depth >= dLim {
		return s.failLimit(errXMLStreamDepthTooDeep)
	}
	s.rawName = data[base+nameStart : base+nameEnd]
	s.local = xmlLocalNameBytes(s.rawName)
	s.text = nil
	s.inCDATA = false
	s.depth++
	s.attrs = s.attrScratch[:0]
	for i := range spans {
		sp := spans[i]
		an := data[base+sp.nameStart : base+sp.nameEnd]
		av := data[base+sp.valStart : base+sp.valEnd]
		s.attrs = append(s.attrs, xmlAttr{name: an, value: av})
		if len(an) >= 5 && an[0] == 'x' && an[1] == 'm' && an[2] == 'l' && an[3] == 'n' && an[4] == 's' {
			if len(an) == 5 {
				if !s.pushNS("", decodeXMLText(av)) {
					return false
				}
			} else if len(an) > 6 && an[5] == ':' {
				if !s.pushNS(string(an[6:]), decodeXMLText(av)) {
					return false
				}
			}
		}
	}
	s.pos = base + rel
	if selfClose {
		s.kind = xmlSelfClose
		s.pendingPop = true
	} else {
		s.kind = xmlStart
	}
	return true
}

// next 推进流式XML扫描器至下一个事件节点
// 返回: bool 是否成功读取到下一个事件
func (s *xmlStreamScanner) next() bool {
	if s.readErr != nil {
		s.kind = xmlEOF
		s.rawName = nil
		s.local = nil
		s.text = nil
		s.attrs = s.attrScratch[:0]
		s.inCDATA = false
		return false
	}
	if s.pendingPop {
		if s.nsMaxDepth >= s.depth {
			s.popNSScope()
		} else {
			if s.depth > 0 {
				s.depth--
			}
			s.pendingPop = false
		}
	}
	if !s.bomChecked {
		s.bomChecked = true
		if s.ensureAvail(3) && s.buf[s.pos] == 0xEF && s.buf[s.pos+1] == 0xBB && s.buf[s.pos+2] == 0xBF {
			s.pos += 3
		}
	}
	for {
		if s.inCDATAStream {
			if s.nextCDATAChunk() {
				return true
			}
			continue
		}
		if !s.ensureAvail(1) {
			break
		}
		if s.buf[s.pos] != '<' {
			s.tokStart = s.pos
			scanPos := s.pos
			for {
				if lt := bytes.IndexByte(s.buf[scanPos:s.end], '<'); lt >= 0 {
					s.pos = scanPos + lt
					s.kind = xmlText
					s.rawName = nil
					s.local = nil
					s.text = s.buf[s.tokStart:s.pos]
					s.attrs = s.attrScratch[:0]
					s.inCDATA = false
					return true
				}
				if s.eof {
					s.pos = s.end
					s.kind = xmlText
					s.rawName = nil
					s.local = nil
					s.text = s.buf[s.tokStart:s.pos]
					s.attrs = s.attrScratch[:0]
					s.inCDATA = false
					return len(s.text) > 0
				}
				if s.end-s.tokStart >= s.textChunkThreshold() {
					cut := xmlSafeTextCut(s.buf[s.tokStart:s.end])
					if cut > 0 {
						s.pos = s.tokStart + cut
						s.kind = xmlText
						s.rawName = nil
						s.local = nil
						s.text = s.buf[s.tokStart:s.pos]
						s.attrs = s.attrScratch[:0]
						s.inCDATA = false
						return true
					}
				}
				scanPos = s.end
				shifted, _ := s.fillMore(s.tokStart)
				scanPos -= shifted
			}
		}
		if !s.ensureAvail(2) {
			return s.failLimit(fmt.Errorf("unterminated xml tag: %w", io.ErrUnexpectedEOF))
		}
		switch s.buf[s.pos+1] {
		case '!':
			if s.ensureAvail(4) && s.buf[s.pos+2] == '-' && s.buf[s.pos+3] == '-' {
				s.skipComment()
				if s.readErr != nil {
					return false
				}
				continue
			}
			if s.ensureAvail(9) && bytes.Equal(s.buf[s.pos+2:s.pos+9], []byte("[CDATA[")) {
				s.pos += 9
				s.inCDATAStream = true
				if s.nextCDATAChunk() {
					return true
				}
				if s.readErr != nil {
					return false
				}
				continue
			}
			s.skipDeclaration()
			if s.readErr != nil {
				return false
			}
			continue
		case '?':
			s.skipPI()
			if s.readErr != nil {
				return false
			}
			continue
		case '/':
			return s.scanEndTag()
		default:
			return s.scanStartTag()
		}
	}
	s.kind = xmlEOF
	s.rawName = nil
	s.local = nil
	s.text = nil
	s.attrs = s.attrScratch[:0]
	s.inCDATA = false
	return false
}

// err 返回底层流式读取过程中遇到的非EOF错误
// 返回: error 底层读取错误
func (s *xmlStreamScanner) err() error {
	return s.readErr
}

// event 返回当前XML扫描事件类型
// 返回: xmlEventKind 当前事件类型
func (s *xmlStreamScanner) event() xmlEventKind {
	return s.kind
}

// localName 返回当前标签去除命名空间前缀后的本地名切片视图
// 返回: []byte 本地名原始字节切片
func (s *xmlStreamScanner) localName() []byte {
	return s.local
}

// prefix 返回当前标签的命名空间前缀切片视图，无前缀返回nil
// 返回: []byte 命名空间前缀字节切片
func (s *xmlStreamScanner) prefix() []byte {
	return xmlPrefixBytes(s.rawName)
}

// isLocal 判断当前标签本地名是否等于指定名称
// 入参: name 目标本地名称
// 返回: bool 是否匹配
func (s *xmlStreamScanner) isLocal(name string) bool {
	return len(s.local) == len(name) && string(s.local) == name
}

// resolvePrefixBytes 按当前命名空间作用域栈解析前缀字节切片对应的URI
// 入参: pfx 命名空间前缀字节切片
// 返回: string 对应的命名空间URI
func (s *xmlStreamScanner) resolvePrefixBytes(pfx []byte) string {
	if len(pfx) == 3 && pfx[0] == 'x' && pfx[1] == 'm' && pfx[2] == 'l' {
		return "http://www.w3.org/XML/1998/namespace"
	}
	if len(pfx) == 5 && pfx[0] == 'x' && pfx[1] == 'm' && pfx[2] == 'l' && pfx[3] == 'n' && pfx[4] == 's' {
		return "http://www.w3.org/2000/xmlns/"
	}
	if s.nsIndex != nil {
		if idx, ok := s.nsIndex[string(pfx)]; ok {
			return s.nsStack[idx].uri
		}
		return ""
	}
	for i := len(s.nsStack) - 1; i >= 0; i-- {
		if len(s.nsStack[i].prefix) == len(pfx) && s.nsStack[i].prefix == string(pfx) {
			return s.nsStack[i].uri
		}
	}
	return ""
}

// resolvePrefix 按当前命名空间作用域栈解析前缀字符串对应的URI
// 入参: prefix 命名空间前缀字符串
// 返回: string 对应的命名空间URI
func (s *xmlStreamScanner) resolvePrefix(prefix string) string {
	if prefix == "xml" {
		return "http://www.w3.org/XML/1998/namespace"
	}
	if prefix == "xmlns" {
		return "http://www.w3.org/2000/xmlns/"
	}
	if s.nsIndex != nil {
		if idx, ok := s.nsIndex[prefix]; ok {
			return s.nsStack[idx].uri
		}
		return ""
	}
	for i := len(s.nsStack) - 1; i >= 0; i-- {
		if s.nsStack[i].prefix == prefix {
			return s.nsStack[i].uri
		}
	}
	return ""
}

// namespaceURI 返回当前标签名称对应的命名空间URI
// 返回: string 命名空间URI
func (s *xmlStreamScanner) namespaceURI() string {
	return s.resolvePrefixBytes(xmlPrefixBytes(s.rawName))
}

// textValue 返回当前文本事件解码后的字符串（CDATA原样返回）
// 返回: string 解码后的文本字符串
func (s *xmlStreamScanner) textValue() string {
	if s.inCDATA {
		return string(s.text)
	}
	return decodeXMLText(s.text)
}

// attr 按属性名查找当前元素的原始属性字节切片（精确优先，无前缀时兼容本地名）
// 入参: name 属性名称
// 返回: []byte 属性原始值字节切片, bool 是否存在该属性
func (s *xmlStreamScanner) attr(name string) ([]byte, bool) {
	for i := range s.attrs {
		if len(s.attrs[i].name) == len(name) && string(s.attrs[i].name) == name {
			return s.attrs[i].value, true
		}
	}
	if strings.IndexByte(name, ':') < 0 {
		for i := range s.attrs {
			loc := xmlLocalNameBytes(s.attrs[i].name)
			if len(loc) == len(name) && string(loc) == name {
				return s.attrs[i].value, true
			}
		}
	}
	return nil, false
}

// attrString 查找并实体解码当前元素的指定属性值
// 入参: name 属性名称
// 返回: string 解码后的属性值, bool 是否存在该属性
func (s *xmlStreamScanner) attrString(name string) (string, bool) {
	v, ok := s.attr(name)
	if !ok {
		return "", false
	}
	return decodeXMLText(v), true
}

// attrValue 查找并实体解码当前元素的指定属性值，缺失返回空字符串
// 入参: name 属性名称
// 返回: string 解码后的属性值
func (s *xmlStreamScanner) attrValue(name string) string {
	v, ok := s.attr(name)
	if !ok {
		return ""
	}
	return decodeXMLText(v)
}

// attrByLocal 按本地名查找当前元素的非命名空间声明属性原始字节切片
// 入参: local 属性本地名称
// 返回: []byte 属性原始值字节切片, bool 是否存在该属性
func (s *xmlStreamScanner) attrByLocal(local string) ([]byte, bool) {
	for i := range s.attrs {
		pfx := xmlPrefixBytes(s.attrs[i].name)
		if len(pfx) == 5 && string(pfx) == "xmlns" {
			continue
		}
		if len(pfx) == 0 && len(s.attrs[i].name) == 5 && string(s.attrs[i].name) == "xmlns" && local != "xmlns" {
			continue
		}
		loc := xmlLocalNameBytes(s.attrs[i].name)
		if len(loc) == len(local) && string(loc) == local {
			return s.attrs[i].value, true
		}
	}
	return nil, false
}

// skipElement 流式跳过当前已进入开始标签对应的整个子树
// 返回: error 底层流读取错误
func (s *xmlStreamScanner) skipElement() error {
	if s.kind != xmlStart {
		return s.readErr
	}
	depth := 1
	for depth > 0 && s.next() {
		switch s.kind {
		case xmlStart:
			depth++
		case xmlEnd:
			depth--
		}
	}
	return s.readErr
}

// readElementBytes 零分配将当前已进入开始标签内的解码文本收集至内部复用缓冲并消耗至对应结束标签
// 返回: []byte 复用缓冲中的解码文本切片（下次调用前有效）, error 底层流读取或超限错误
func (s *xmlStreamScanner) readElementBytes() ([]byte, error) {
	if s.kind != xmlStart {
		return nil, s.readErr
	}
	limit := s.elemTextLimit()
	dst := s.textScratch[:0]
	depth := 1
	for depth > 0 && s.next() {
		switch s.kind {
		case xmlStart:
			depth++
		case xmlEnd:
			depth--
		case xmlText:
			if len(s.text) == 0 {
				continue
			}
			if s.inCDATA || bytes.IndexByte(s.text, '&') < 0 {
				if limit > 0 && len(dst) > limit-len(s.text) {
					if s.readErr == nil {
						s.readErr = errXMLStreamElemTooLarge
					}
					s.eof = true
					s.textScratch = nil
					return nil, s.readErr
				}
				dst = append(dst, s.text...)
			} else {
				dec := decodeXMLText(s.text)
				if limit > 0 && len(dst) > limit-len(dec) {
					if s.readErr == nil {
						s.readErr = errXMLStreamElemTooLarge
					}
					s.eof = true
					s.textScratch = nil
					return nil, s.readErr
				}
				dst = append(dst, dec...)
			}
		}
	}
	if errors.Is(s.readErr, errXMLStreamElemTooLarge) || errors.Is(s.readErr, errXMLStreamTokenTooLarge) {
		s.textScratch = nil
		return nil, s.readErr
	}
	s.textScratch = dst
	return dst, s.readErr
}

// readElementText 流式读取当前已进入开始标签内的全部合并解码文本并消耗至对应结束标签
// 返回: string 合并解码后的文本内容, error 底层流读取或超限错误
func (s *xmlStreamScanner) readElementText() (string, error) {
	if s.kind != xmlStart {
		return "", s.readErr
	}
	limit := s.elemTextLimit()
	var first string
	hasFirst := false
	totalLen := 0
	var sb strings.Builder
	depth := 1
	for depth > 0 && s.next() {
		switch s.kind {
		case xmlStart:
			depth++
		case xmlEnd:
			depth--
		case xmlText:
			chunk := s.textValue()
			if chunk == "" {
				continue
			}
			if limit > 0 && totalLen > limit-len(chunk) {
				if s.readErr == nil {
					s.readErr = errXMLStreamElemTooLarge
				}
				s.eof = true
				return "", s.readErr
			}
			totalLen += len(chunk)
			if !hasFirst {
				first = chunk
				hasFirst = true
			} else {
				if sb.Len() == 0 {
					sb.WriteString(first)
				}
				sb.WriteString(chunk)
			}
		}
	}
	if errors.Is(s.readErr, errXMLStreamElemTooLarge) || errors.Is(s.readErr, errXMLStreamTokenTooLarge) {
		return "", s.readErr
	}
	if sb.Len() > 0 {
		return sb.String(), s.readErr
	}
	return first, s.readErr
}

// captureElementXML 捕获当前开始或自闭合标签对应的完整原始XML字节片段并消耗至该元素结束
// 返回: []byte 完整元素原始XML字节切片, error 底层流读取或超限错误
func (s *xmlStreamScanner) captureElementXML() ([]byte, error) {
	if s.kind != xmlStart && s.kind != xmlSelfClose {
		return nil, s.readErr
	}
	limit := s.captureLimit()
	if limit > 0 && s.pos-s.tokStart > limit {
		if s.readErr == nil {
			s.readErr = errXMLStreamElemTooLarge
		}
		s.eof = true
		return nil, s.readErr
	}
	if s.kind == xmlSelfClose {
		return bytes.Clone(s.buf[s.tokStart:s.pos]), s.readErr
	}
	var out bytes.Buffer
	out.Write(s.buf[s.tokStart:s.pos])
	s.capture = &out
	s.capPos = s.pos
	depth := 1
	for depth > 0 && s.next() {
		pending := s.pos - s.capPos
		if pending < 0 {
			pending = 0
		}
		if s.capture == nil || (limit > 0 && out.Len() > limit-pending) {
			if s.readErr == nil {
				s.readErr = errXMLStreamElemTooLarge
			}
			s.eof = true
			s.capture = nil
			s.capPos = 0
			return nil, s.readErr
		}
		switch s.kind {
		case xmlStart:
			depth++
		case xmlEnd:
			depth--
		}
	}
	if s.capture == nil {
		if s.readErr == nil {
			s.readErr = errXMLStreamElemTooLarge
		}
		return nil, s.readErr
	}
	if s.pos > s.capPos {
		tailLen := s.pos - s.capPos
		if limit > 0 && out.Len() > limit-tailLen {
			if s.readErr == nil {
				s.readErr = errXMLStreamElemTooLarge
			}
			s.eof = true
			s.capture = nil
			s.capPos = 0
			return nil, s.readErr
		}
		out.Write(s.buf[s.capPos:s.pos])
	}
	s.capture = nil
	s.capPos = 0
	if errors.Is(s.readErr, errXMLStreamElemTooLarge) || errors.Is(s.readErr, errXMLStreamTokenTooLarge) {
		return nil, s.readErr
	}
	return out.Bytes(), s.readErr
}

// setCompressionLevel 设置流式OPC写出器使用的DEFLATE压缩级别（仅有效级别生效）
// 入参: level DEFLATE压缩级别
func (w *opcStreamWriter) setCompressionLevel(level int) {
	if w == nil || !isValidCompressionLevel(level) {
		return
	}
	w.compressionLevel = level
}

// setOverride 按归一化部件路径以O(1)索引更新或追加Override内容类型注册并防止重复条目
// 入参: name 规范化部件路径, contentType 部件MIME内容类型
func (w *opcStreamWriter) setOverride(name, contentType string) {
	if w == nil || name == "" {
		return
	}
	if w.overrideIdx == nil {
		w.overrideIdx = make(map[string]int)
	}
	key := strings.ToLower(name)
	if idx, ok := w.overrideIdx[key]; ok {
		if contentType == "" {
			last := len(w.overrides) - 1
			if idx != last {
				moved := w.overrides[last]
				w.overrides[idx] = moved
				w.overrideIdx[strings.ToLower(moved.name)] = idx
			}
			w.overrides = w.overrides[:last]
			delete(w.overrideIdx, key)
		} else {
			w.overrides[idx].name = name
			w.overrides[idx].contentType = contentType
		}
		return
	}
	if contentType != "" {
		w.overrideIdx[key] = len(w.overrides)
		w.overrides = append(w.overrides, opcStreamOverride{name: name, contentType: contentType})
	}
}

// rebuildRootRelIdx 重建根级关系的O(1)关系ID索引表
func (w *opcStreamWriter) rebuildRootRelIdx() {
	if w.rootRelIdx == nil {
		w.rootRelIdx = make(map[string]int, len(w.rootRels))
	} else {
		clear(w.rootRelIdx)
	}
	for i, r := range w.rootRels {
		w.rootRelIdx[r.ID] = i
	}
}

// rebuildPartRelIdx 重建指定源部件局部关系的O(1)关系ID索引表
// 入参: part 规范化源部件路径
func (w *opcStreamWriter) rebuildPartRelIdx(part string) {
	if w.partRelIdx == nil {
		w.partRelIdx = make(map[string]map[string]int)
	}
	if w.partRelCanon == nil {
		w.partRelCanon = make(map[string]string)
	}
	rels := w.partRels[part]
	if len(rels) == 0 {
		delete(w.partRelIdx, part)
		delete(w.partRelCanon, strings.ToLower(part))
		return
	}
	idxMap := w.partRelIdx[part]
	if idxMap == nil {
		idxMap = make(map[string]int, len(rels))
		w.partRelIdx[part] = idxMap
	} else {
		clear(idxMap)
	}
	for i, r := range rels {
		idxMap[r.ID] = i
	}
	w.partRelCanon[strings.ToLower(part)] = part
}

// nextRootRelID 以摊还O(1)复杂度分配首个未占用的包级关系ID
// 返回: string 新分配的唯一关系ID
func (w *opcStreamWriter) nextRootRelID() string {
	if len(w.rootRelIdx) != len(w.rootRels) {
		w.rebuildRootRelIdx()
	}
	for {
		w.rootNextRelSeq++
		id := "rId" + strconv.Itoa(w.rootNextRelSeq)
		if _, exists := w.rootRelIdx[id]; !exists {
			return id
		}
	}
}

// nextPartRelID 以摊还O(1)复杂度为指定源部件分配首个未占用的局部关系ID
// 入参: part 规范化源部件路径
// 返回: string 新分配的唯一关系ID
func (w *opcStreamWriter) nextPartRelID(part string) string {
	idxMap := w.partRelIdx[part]
	if len(idxMap) != len(w.partRels[part]) {
		w.rebuildPartRelIdx(part)
		idxMap = w.partRelIdx[part]
	}
	if w.partNextRelSeq == nil {
		w.partNextRelSeq = make(map[string]int)
	}
	seq := w.partNextRelSeq[part]
	for {
		seq++
		id := "rId" + strconv.Itoa(seq)
		if _, exists := idxMap[id]; !exists {
			w.partNextRelSeq[part] = seq
			return id
		}
	}
}

// resolveRelSourceKey 将流式写出器关系源部件路径按大小写无关规则以O(1)索引归并至规范部件名
// 入参: part 源部件路径
// 返回: string 规范化源部件路径（空串表示包级根关系）
func (w *opcStreamWriter) resolveRelSourceKey(part string) string {
	cleaned := cleanOPCPartPath(part)
	if cleaned == "" {
		return ""
	}
	norm := strings.ToLower(cleaned)
	if w.partRelCanon == nil {
		w.partRelCanon = make(map[string]string)
	}
	if canon, ok := w.partNames[norm]; ok {
		if oldKey, exists := w.partRelCanon[norm]; exists && oldKey != canon {
			if oldRels := w.partRels[oldKey]; len(oldRels) > 0 {
				dst := w.partRels[canon]
				for _, r := range oldRels {
					dst = upsertOPCRel(dst, r)
				}
				w.partRels[canon] = dst
				delete(w.partRels, oldKey)
				delete(w.partRelIdx, oldKey)
				w.rebuildPartRelIdx(canon)
			}
			w.partRelCanon[norm] = canon
		}
		return canon
	}
	if _, exists := w.partRels[cleaned]; exists {
		w.partRelCanon[norm] = cleaned
		return cleaned
	}
	if prev, ok := w.partRelCanon[norm]; ok {
		return prev
	}
	return cleaned
}

// Abort 中止流式OPC写出器并记录关闭粘性错误，防止后续误收尾静默返回nil
func (w *opcStreamWriter) Abort() {
	if w == nil {
		return
	}
	w.partGen++
	if w.stickyErr == nil {
		w.stickyErr = os.ErrClosed
	}
	w.closed = true
}

// deferPostProcessToSink 判断流式写出器是否应将全部可改写或追加的后处理项唯一交由ooxmlStreamSink后处理阶段执行
// 返回: bool 是否延迟至sink后处理阶段执行
func (w *opcStreamWriter) deferPostProcessToSink() bool {
	return w != nil && w.sink != nil && w.sink.hasPostBuffer() && w.sink.needsPostProcess()
}

// CreatePart 开启新的流式OPC部件条目并返回受控io.Writer，自动封闭前一个流式部件并记录Override内容类型
// 入参: partPath OPC部件路径, contentType 部件MIME内容类型
// 返回: io.Writer 受控部件写入器, error 创建或状态错误
func (w *opcStreamWriter) CreatePart(partPath, contentType string) (io.Writer, error) {
	if w == nil {
		return nil, os.ErrClosed
	}
	if w.stickyErr != nil {
		return nil, w.stickyErr
	}
	if w.closed {
		return nil, os.ErrClosed
	}
	if isOPCEscapingPath(partPath) {
		return nil, fmt.Errorf("%w: invalid opc part path %q", ErrInvalidArgument, partPath)
	}
	cleaned := cleanOPCPartPath(partPath)
	if cleaned == "" {
		return nil, fmt.Errorf("%w: empty opc part path", ErrInvalidArgument)
	}
	if (w.stripMacros && isOPCMacroPart(cleaned)) || (w.stripPrinterSettings && isOPCPrinterSettingsPart(cleaned)) {
		return io.Discard, nil
	}
	key := strings.ToLower(cleaned)
	if w.written[key] {
		return nil, fmt.Errorf("%w: duplicate opc part %q", ErrInvalidArgument, cleaned)
	}
	w.partGen++
	var ew io.Writer
	var err error
	method := zip.Deflate
	if w.compressionLevel == flate.NoCompression || opcShouldStorePart(cleaned) {
		method = zip.Store
	}
	if w.deterministic {
		ew, err = w.zw.CreateHeader(&zip.FileHeader{Name: cleaned, Method: method, Modified: w.deterministicModTime})
	} else if method == zip.Store {
		ew, err = w.zw.CreateHeader(&zip.FileHeader{Name: cleaned, Method: zip.Store})
	} else {
		ew, err = w.zw.Create(cleaned)
	}
	if err != nil {
		w.stickyErr = err
		return nil, err
	}
	w.written[key] = true
	if w.partNames == nil {
		w.partNames = make(map[string]string)
	}
	w.partNames[key] = cleaned
	if contentType != "" {
		w.setOverride(cleaned, contentType)
	}
	return &opcStreamPartWriter{parent: w, dst: ew, gen: w.partGen}, nil
}

// AddPart 将完整字节切片作为一个OPC部件流式写入底层ZIP
// 入参: partPath OPC部件路径, contentType 部件MIME内容类型, data 部件字节内容
// 返回: error 写入错误
func (w *opcStreamWriter) AddPart(partPath, contentType string, data []byte) error {
	pw, err := w.CreatePart(partPath, contentType)
	if err != nil {
		return err
	}
	if len(data) == 0 {
		return nil
	}
	_, err = pw.Write(data)
	return err
}

// SetContainerLimits 为流式OPC写出器配置拷贝ZIP条目时生效的解压安全上限
// 入参: limits 容器安全限额配置
func (w *opcStreamWriter) SetContainerLimits(limits ContainerLimits) {
	if w == nil {
		return
	}
	w.hasStreamLimits = true
	w.maxStreamPartBytes = limits.MaxStreamPartBytes
	w.maxCopyTotalBytes = limits.MaxTotalBytes
}

// CopyZipFile 将源ZIP条目写入流式OPC写出器，满足零解压直通条件时直接调用zip.Writer.Copy原样透传压缩流，否则按受限解压流拷贝
// 入参: zf 源ZIP条目指针, partPath 目标OPC部件路径（为空时自动清洗zf.Name）, contentType 部件MIME内容类型
// 返回: error 拷贝或写入错误
func (w *opcStreamWriter) CopyZipFile(zf *zip.File, partPath, contentType string) error {
	return w.copyZipFileBounded(zf, partPath, contentType, nil)
}

// copyFastEntryBounded 携带可选源容器安全限额直接从自研高速只读ZIP容器零重压直拷或受限流式拷贝单个条目
// 入参: fz 高速只读ZIP读取器, fidx 条目下标, partPath 目标OPC部件路径, contentType 部件MIME内容类型, srcPkg 可选源OPC容器
// 返回: error 拷贝、超限或写入错误
func (w *opcStreamWriter) copyFastEntryBounded(fz *opcFastZipReader, fidx int, partPath, contentType string, srcPkg *opcPackage) error {
	if w == nil {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.closed {
		return os.ErrClosed
	}
	if fz == nil || fidx < 0 || fidx >= len(fz.entries) {
		return fmt.Errorf("%w: nil fast zip entry", ErrNilArgument)
	}
	rawName := fz.rawName(fidx)
	if partPath == "" {
		partPath = rawName
	}
	if isOPCEscapingPath(partPath) {
		return fmt.Errorf("%w: invalid opc part path %q", ErrInvalidArgument, partPath)
	}
	cleaned := cleanOPCPartPath(partPath)
	if cleaned == "" {
		return fmt.Errorf("%w: empty opc part path", ErrInvalidArgument)
	}
	if (w.stripMacros && isOPCMacroPart(cleaned)) || (w.stripPrinterSettings && isOPCPrinterSettingsPart(cleaned)) {
		return nil
	}
	key := strings.ToLower(cleaned)
	if w.written[key] {
		return fmt.Errorf("%w: duplicate opc part %q", ErrInvalidArgument, cleaned)
	}
	rawSize := int64(0)
	if srcPkg != nil {
		rawSize = srcPkg.rawSize
	}
	overlapped := w.overlapDet.recordFast(key, fz, fidx, rawSize)
	if srcPkg != nil {
		srcKey := fz.key(fidx)
		if srcKey == "" {
			srcKey = key
		}
		if srcPkg.overlapDet.checkForReadFast(srcKey, fz, fidx, rawSize, w.copyTracker.currentPeak(), srcPkg.overlapTracker.limit) || (srcKey != key && srcPkg.overlapDet.isOverlapped(key)) {
			overlapped = true
		}
	}
	if !overlapped && !w.deterministic && opcCanCopyFastEntry(fz, fidx, cleaned, w.compressionLevel) {
		w.partGen++
		if err := fz.copyEntryRawToZip(w.zw, fidx, cleaned); err != nil {
			w.stickyErr = err
			return err
		}
		w.written[key] = true
		if w.partNames == nil {
			w.partNames = make(map[string]string)
		}
		w.partNames[key] = cleaned
		if contentType != "" {
			w.setOverride(cleaned, contentType)
		}
		return nil
	}
	rawRC, err := fz.open(fidx, 0)
	if err != nil {
		w.stickyErr = err
		return err
	}
	explicitStream := opcMaxStreamPartBytes
	if w.hasStreamLimits {
		explicitStream = w.maxStreamPartBytes
	} else if srcPkg != nil && srcPkg.maxStreamBytes != 0 {
		explicitStream = srcPkg.maxStreamBytes
	}
	e := fz.entries[fidx]
	partLimit := resolveStreamPartLimitForFastEntry(e, rawSize, explicitStream)
	var totalTracker *opcDecompTracker
	var extraTracker *opcDecompTracker
	if explicitStream >= 0 && (overlapped || e.method != zip.Store) {
		var totalLimit int64
		if w.hasStreamLimits {
			if w.maxCopyTotalBytes > 0 {
				totalLimit = w.maxCopyTotalBytes
			} else if w.maxCopyTotalBytes == 0 {
				totalLimit = resolveStreamCopyTotalLimit(uint64(max(rawSize, int64(0))), rawSize, true, false, explicitStream)
			}
		} else if srcPkg != nil && srcPkg.hasExplicitMaxTotal && srcPkg.maxTotalBytes > 0 {
			totalLimit = srcPkg.maxTotalBytes
		} else {
			totalLimit = resolveStreamCopyTotalLimit(uint64(max(rawSize, int64(0))), rawSize, true, false, explicitStream)
		}
		if totalLimit > 0 {
			if w.copyTracker.limit == 0 || totalLimit < w.copyTracker.limit {
				w.copyTracker.limit = totalLimit
			}
			if w.copyTracker.errPrefix == "" {
				w.copyTracker.errPrefix = "opc stream copy decompressed size"
			}
			totalTracker = &w.copyTracker
		}
		if overlapped {
			ovLimit := resolveOverlapLimit(rawSize, totalLimit, explicitStream)
			if ovLimit > 0 {
				if w.overlapTracker.limit == 0 || ovLimit < w.overlapTracker.limit {
					w.overlapTracker.limit = ovLimit
				}
				if w.overlapTracker.errPrefix == "" {
					w.overlapTracker.errPrefix = "opc overlapping zip entries decompressed size"
				}
				extraTracker = &w.overlapTracker
			}
		}
	}
	rc := rawRC
	if partLimit > 0 || totalTracker != nil || extraTracker != nil {
		rc = newOPCLimitedReadCloser(rawRC, key, partLimit, totalTracker, extraTracker)
	}
	if !overlapped && srcPkg != nil && explicitStream >= 0 && !srcPkg.overlapDet.isPrescanned() {
		ovLim := resolveOverlapLimit(rawSize, 0, explicitStream)
		if ovLim > 0 {
			if w.overlapTracker.limit == 0 || ovLim < w.overlapTracker.limit {
				w.overlapTracker.limit = ovLim
			}
			if w.overlapTracker.errPrefix == "" {
				w.overlapTracker.errPrefix = "opc overlapping zip entries decompressed size"
			}
			if limRC, ok := rc.(*opcLimitedReadCloser); ok {
				limRC.lazyOverlapDet = &srcPkg.overlapDet
				limRC.lazyOverlapTracker = &w.overlapTracker
			} else {
				limRC := newOPCLimitedReadCloser(rc, key, 0, nil, nil).(*opcLimitedReadCloser)
				limRC.lazyOverlapDet = &srcPkg.overlapDet
				limRC.lazyOverlapTracker = &w.overlapTracker
				rc = limRC
			}
		}
	}
	pw, err := w.CreatePart(cleaned, contentType)
	if err != nil {
		_ = rc.Close()
		if w.stickyErr == nil {
			w.stickyErr = err
		}
		return err
	}
	_, copyErr := io.Copy(pw, rc)
	closeErr := rc.Close()
	if copyErr != nil {
		w.stickyErr = copyErr
		return copyErr
	}
	if closeErr != nil {
		w.stickyErr = closeErr
		return closeErr
	}
	return nil
}

// copyZipFileBounded 携带可选源容器安全限额拷贝源ZIP条目，优先复用自研高速只读ZIP零重压直拷，非重叠Store条目不计入解压放大预算
// 入参: zf 源ZIP条目指针, partPath 目标OPC部件路径, contentType 部件MIME内容类型, srcPkg 可选源OPC容器
// 返回: error 拷贝、超限或写入错误
func (w *opcStreamWriter) copyZipFileBounded(zf *zip.File, partPath, contentType string, srcPkg *opcPackage) error {
	if zf != nil && srcPkg != nil && srcPkg.fastZip != nil {
		lookupKey := canonicalOPCPartKey(zf.Name)
		if lookupKey == "" {
			lookupKey = normalizeOPCPartName(zf.Name)
		}
		if fidx, ok := srcPkg.fastZip.lookup(lookupKey); ok && srcPkg.fastZip.rawName(fidx) == zf.Name {
			return w.copyFastEntryBounded(srcPkg.fastZip, fidx, partPath, contentType, srcPkg)
		}
	}
	if w == nil {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.closed {
		return os.ErrClosed
	}
	if zf == nil {
		return fmt.Errorf("%w: nil zip file", ErrNilArgument)
	}
	if partPath == "" {
		partPath = zf.Name
	}
	if isOPCEscapingPath(partPath) {
		return fmt.Errorf("%w: invalid opc part path %q", ErrInvalidArgument, partPath)
	}
	cleaned := cleanOPCPartPath(partPath)
	if cleaned == "" {
		return fmt.Errorf("%w: empty opc part path", ErrInvalidArgument)
	}
	if (w.stripMacros && isOPCMacroPart(cleaned)) || (w.stripPrinterSettings && isOPCPrinterSettingsPart(cleaned)) {
		return nil
	}
	key := strings.ToLower(cleaned)
	if w.written[key] {
		return fmt.Errorf("%w: duplicate opc part %q", ErrInvalidArgument, cleaned)
	}
	rawSize := int64(0)
	if srcPkg != nil {
		rawSize = srcPkg.rawSize
	}
	overlapped := w.overlapDet.record(key, zf, rawSize)
	if srcPkg != nil {
		srcKey := canonicalOPCPartKey(zf.Name)
		if srcKey == "" {
			srcKey = key
		}
		if srcPkg.overlapDet.checkForRead(srcKey, zf, rawSize, w.copyTracker.currentPeak(), srcPkg.overlapTracker.limit) || (srcKey != key && srcPkg.overlapDet.isOverlapped(key)) {
			overlapped = true
		}
	}
	if !overlapped && !w.deterministic && opcCanCopyZipFile(zf, cleaned, w.compressionLevel) {
		w.partGen++
		if err := w.zw.Copy(zf); err != nil {
			w.stickyErr = err
			return err
		}
		w.written[key] = true
		if w.partNames == nil {
			w.partNames = make(map[string]string)
		}
		w.partNames[key] = cleaned
		if contentType != "" {
			w.setOverride(cleaned, contentType)
		}
		return nil
	}
	rawRC, err := zf.Open()
	if err != nil {
		w.stickyErr = err
		return err
	}
	explicitStream := opcMaxStreamPartBytes
	if w.hasStreamLimits {
		explicitStream = w.maxStreamPartBytes
	} else if srcPkg != nil && srcPkg.maxStreamBytes != 0 {
		explicitStream = srcPkg.maxStreamBytes
	}
	partLimit := resolveStreamPartLimit(zf, rawSize, explicitStream)
	var totalTracker *opcDecompTracker
	var extraTracker *opcDecompTracker
	if explicitStream >= 0 && (overlapped || zf.Method != zip.Store) {
		var totalLimit int64
		if w.hasStreamLimits {
			if w.maxCopyTotalBytes > 0 {
				totalLimit = w.maxCopyTotalBytes
			} else if w.maxCopyTotalBytes == 0 {
				totalLimit = resolveStreamCopyTotalLimit(uint64(max(rawSize, int64(0))), rawSize, true, false, explicitStream)
			}
		} else if srcPkg != nil && srcPkg.hasExplicitMaxTotal && srcPkg.maxTotalBytes > 0 {
			totalLimit = srcPkg.maxTotalBytes
		} else {
			totalLimit = resolveStreamCopyTotalLimit(uint64(max(rawSize, int64(0))), rawSize, true, false, explicitStream)
		}
		if totalLimit > 0 {
			if w.copyTracker.limit == 0 || totalLimit < w.copyTracker.limit {
				w.copyTracker.limit = totalLimit
			}
			if w.copyTracker.errPrefix == "" {
				w.copyTracker.errPrefix = "opc stream copy decompressed size"
			}
			totalTracker = &w.copyTracker
		}
		if overlapped {
			ovLimit := resolveOverlapLimit(rawSize, totalLimit, explicitStream)
			if ovLimit > 0 {
				if w.overlapTracker.limit == 0 || ovLimit < w.overlapTracker.limit {
					w.overlapTracker.limit = ovLimit
				}
				if w.overlapTracker.errPrefix == "" {
					w.overlapTracker.errPrefix = "opc overlapping zip entries decompressed size"
				}
				extraTracker = &w.overlapTracker
			}
		}
	}
	rc := rawRC
	if partLimit > 0 || totalTracker != nil || extraTracker != nil {
		rc = newOPCLimitedReadCloser(rawRC, key, partLimit, totalTracker, extraTracker)
	}
	if !overlapped && srcPkg != nil && explicitStream >= 0 && !srcPkg.overlapDet.isPrescanned() {
		ovLim := resolveOverlapLimit(rawSize, 0, explicitStream)
		if ovLim > 0 {
			if w.overlapTracker.limit == 0 || ovLim < w.overlapTracker.limit {
				w.overlapTracker.limit = ovLim
			}
			if w.overlapTracker.errPrefix == "" {
				w.overlapTracker.errPrefix = "opc overlapping zip entries decompressed size"
			}
			if limRC, ok := rc.(*opcLimitedReadCloser); ok {
				limRC.lazyOverlapDet = &srcPkg.overlapDet
				limRC.lazyOverlapTracker = &w.overlapTracker
			} else {
				limRC := newOPCLimitedReadCloser(rc, key, 0, nil, nil).(*opcLimitedReadCloser)
				limRC.lazyOverlapDet = &srcPkg.overlapDet
				limRC.lazyOverlapTracker = &w.overlapTracker
				rc = limRC
			}
		}
	}
	pw, err := w.CreatePart(cleaned, contentType)
	if err != nil {
		_ = rc.Close()
		if w.stickyErr == nil {
			w.stickyErr = err
		}
		return err
	}
	_, copyErr := io.Copy(pw, rc)
	closeErr := rc.Close()
	if copyErr != nil {
		w.stickyErr = copyErr
		return copyErr
	}
	if closeErr != nil {
		w.stickyErr = closeErr
		return closeErr
	}
	return nil
}

// validatePreservedXMLFastEntry 以常数内存流式校验待保真拷贝高速ZIP XML条目的MCE MustUnderstand与嵌套深度上限
// 入参: fz 高速只读ZIP读取器, fidx 条目下标, partPath 部件路径, srcPkg 源OPC容器
// 返回: error MCE不支持、深度超限或解压读取错误
func (w *opcStreamWriter) validatePreservedXMLFastEntry(fz *opcFastZipReader, fidx int, partPath string, srcPkg *opcPackage) error {
	if fz == nil || fidx < 0 || fidx >= len(fz.entries) {
		return nil
	}
	rawSize := int64(0)
	maxDepth := 0
	if srcPkg != nil {
		rawSize = srcPkg.rawSize
		maxDepth = srcPkg.maxDepth
	}
	explicitStream := opcMaxStreamPartBytes
	if w.hasStreamLimits {
		explicitStream = w.maxStreamPartBytes
	} else if srcPkg != nil && srcPkg.maxStreamBytes != 0 {
		explicitStream = srcPkg.maxStreamBytes
	}
	partLimit := resolveStreamPartLimitForFastEntry(fz.entries[fidx], rawSize, explicitStream)
	key := normalizeOPCPartName(partPath)
	var ovTracker *opcDecompTracker
	overlapped := false
	if srcPkg != nil {
		srcKey := fz.key(fidx)
		if srcKey == "" {
			srcKey = key
		}
		if srcPkg.overlapDet.checkForReadFast(srcKey, fz, fidx, rawSize, srcPkg.streamTracker.currentPeak(), srcPkg.overlapTracker.limit) || (srcKey != key && srcPkg.overlapDet.isOverlapped(key)) {
			overlapped = true
			if ovLim := resolveOverlapLimit(rawSize, 0, explicitStream); ovLim > 0 {
				if w.overlapTracker.limit == 0 || ovLim < w.overlapTracker.limit {
					w.overlapTracker.limit = ovLim
				}
				if w.overlapTracker.errPrefix == "" {
					w.overlapTracker.errPrefix = "opc overlapping zip entries decompressed size"
				}
				ovTracker = &w.overlapTracker
			}
		}
	}
	rawRC, err := fz.open(fidx, 0)
	if err != nil {
		return err
	}
	rc := rawRC
	if partLimit > 0 || ovTracker != nil {
		rc = newOPCLimitedReadCloser(rawRC, key, partLimit, nil, ovTracker)
	}
	if !overlapped && srcPkg != nil && explicitStream >= 0 && !srcPkg.overlapDet.isPrescanned() {
		if ovLim := resolveOverlapLimit(rawSize, 0, explicitStream); ovLim > 0 {
			if w.overlapTracker.limit == 0 || ovLim < w.overlapTracker.limit {
				w.overlapTracker.limit = ovLim
			}
			if w.overlapTracker.errPrefix == "" {
				w.overlapTracker.errPrefix = "opc overlapping zip entries decompressed size"
			}
			if limRC, ok := rc.(*opcLimitedReadCloser); ok {
				limRC.lazyOverlapDet = &srcPkg.overlapDet
				limRC.lazyOverlapTracker = &w.overlapTracker
			} else {
				limRC := newOPCLimitedReadCloser(rc, key, 0, nil, nil).(*opcLimitedReadCloser)
				limRC.lazyOverlapDet = &srcPkg.overlapDet
				limRC.lazyOverlapTracker = &w.overlapTracker
				rc = limRC
			}
		}
	}
	var mceOpts []mceOption
	if maxDepth != 0 {
		mceOpts = append(mceOpts, mceWithMaxDepth(maxDepth))
	}
	var rawPart int64
	if srcPkg != nil {
		rawPart = srcPkg.rawMaxPartBytes
	}
	if effBufLim := resolveStreamXMLBufferLimit(rawPart, explicitStream); effBufLim < 0 {
		mceOpts = append(mceOpts, mceWithMaxTokenBuf(-1))
	} else if effBufLim > 0 {
		mceOpts = append(mceOpts, mceWithMaxTokenBuf(effBufLim))
	}
	mr := newMCEXMLReader(rc, mceOpts...)
	_, copyErr := io.Copy(io.Discard, mr)
	closeErr := rc.Close()
	if copyErr != nil {
		return copyErr
	}
	return closeErr
}

// validatePreservedXMLZipFile 以常数内存流式校验待保真拷贝XML ZIP条目的MCE MustUnderstand与嵌套深度上限
// 入参: zf 源ZIP条目指针, partPath 部件路径, srcPkg 源OPC容器
// 返回: error MCE不支持、深度超限或解压读取错误
func (w *opcStreamWriter) validatePreservedXMLZipFile(zf *zip.File, partPath string, srcPkg *opcPackage) error {
	if zf == nil {
		return nil
	}
	rawSize := int64(0)
	maxDepth := 0
	if srcPkg != nil {
		rawSize = srcPkg.rawSize
		maxDepth = srcPkg.maxDepth
	}
	explicitStream := opcMaxStreamPartBytes
	if w.hasStreamLimits {
		explicitStream = w.maxStreamPartBytes
	} else if srcPkg != nil && srcPkg.maxStreamBytes != 0 {
		explicitStream = srcPkg.maxStreamBytes
	}
	partLimit := resolveStreamPartLimit(zf, rawSize, explicitStream)
	key := normalizeOPCPartName(partPath)
	var ovTracker *opcDecompTracker
	overlapped := false
	if srcPkg != nil {
		srcKey := canonicalOPCPartKey(zf.Name)
		if srcKey == "" {
			srcKey = key
		}
		if srcPkg.overlapDet.checkForRead(srcKey, zf, rawSize, srcPkg.streamTracker.currentPeak(), srcPkg.overlapTracker.limit) || (srcKey != key && srcPkg.overlapDet.isOverlapped(key)) {
			overlapped = true
			if ovLim := resolveOverlapLimit(rawSize, 0, explicitStream); ovLim > 0 {
				if w.overlapTracker.limit == 0 || ovLim < w.overlapTracker.limit {
					w.overlapTracker.limit = ovLim
				}
				if w.overlapTracker.errPrefix == "" {
					w.overlapTracker.errPrefix = "opc overlapping zip entries decompressed size"
				}
				ovTracker = &w.overlapTracker
			}
		}
	}
	rawRC, err := zf.Open()
	if err != nil {
		return err
	}
	rc := rawRC
	if partLimit > 0 || ovTracker != nil {
		rc = newOPCLimitedReadCloser(rawRC, key, partLimit, nil, ovTracker)
	}
	if !overlapped && srcPkg != nil && explicitStream >= 0 && !srcPkg.overlapDet.isPrescanned() {
		if ovLim := resolveOverlapLimit(rawSize, 0, explicitStream); ovLim > 0 {
			if w.overlapTracker.limit == 0 || ovLim < w.overlapTracker.limit {
				w.overlapTracker.limit = ovLim
			}
			if w.overlapTracker.errPrefix == "" {
				w.overlapTracker.errPrefix = "opc overlapping zip entries decompressed size"
			}
			if limRC, ok := rc.(*opcLimitedReadCloser); ok {
				limRC.lazyOverlapDet = &srcPkg.overlapDet
				limRC.lazyOverlapTracker = &w.overlapTracker
			} else {
				limRC := newOPCLimitedReadCloser(rc, key, 0, nil, nil).(*opcLimitedReadCloser)
				limRC.lazyOverlapDet = &srcPkg.overlapDet
				limRC.lazyOverlapTracker = &w.overlapTracker
				rc = limRC
			}
		}
	}
	var mceOpts []mceOption
	if maxDepth != 0 {
		mceOpts = append(mceOpts, mceWithMaxDepth(maxDepth))
	}
	var rawPart int64
	if srcPkg != nil {
		rawPart = srcPkg.rawMaxPartBytes
	}
	if effBufLim := resolveStreamXMLBufferLimit(rawPart, explicitStream); effBufLim < 0 {
		mceOpts = append(mceOpts, mceWithMaxTokenBuf(-1))
	} else if effBufLim > 0 {
		mceOpts = append(mceOpts, mceWithMaxTokenBuf(effBufLim))
	}
	mr := newMCEXMLReader(rc, mceOpts...)
	_, copyErr := io.Copy(io.Discard, mr)
	closeErr := rc.Close()
	if copyErr != nil {
		return copyErr
	}
	return closeErr
}

// CopyPreservedParts 从源OPC容器增量零解压透传全部未受管部件、默认内容类型与关系并自动清除数字签名与被剥离的宏部件
// 入参: srcPkg 源OPC容器, managedParts 已受管部件路径集合, managedRootRelTypes 已受管根级关系类型集合
// 返回: error 透传、MCE校验或读取关系错误
func (w *opcStreamWriter) CopyPreservedParts(srcPkg *opcPackage, managedParts map[string]bool, managedRootRelTypes map[string]bool) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if srcPkg == nil {
		return nil
	}
	for ext, ct := range srcPkg.defaultContentTypes() {
		if isOPCSignatureContentType(ct) {
			continue
		}
		if w.stripMacros && isOPCMacroContentType(ct) {
			continue
		}
		if w.stripPrinterSettings && isOPCPrinterSettingsContentType(ct) {
			continue
		}
		if _, exists := w.defaults[ext]; !exists && ext != "" && ct != "" {
			w.defaults[ext] = ct
		}
	}
	managedNorm := make(map[string]bool, len(managedParts))
	for k, v := range managedParts {
		if v {
			if norm := normalizeOPCPartName(k); norm != "" {
				managedNorm[norm] = true
			}
		}
	}
	customNorm := normalizeOPCPartName(opcCustomPropsPath(srcPkg))
	coreNorm := normalizeOPCPartName(opcCorePropsPath(srcPkg))
	appNorm := normalizeOPCPartName(opcAppPropsPath(srcPkg))
	hasActiveNonDefaultCustom := customNorm != "" && customNorm != "docprops/custom.xml" && srcPkg.hasPart(customNorm)
	mainNorm := normalizeOPCPartName(srcPkg.mainPartPath())
	macroRelTargets := make(map[string]bool)
	printerRelTargets := make(map[string]bool)
	if w.stripMacros || w.stripPrinterSettings {
		collectRelTargets := func(srcPart string, rels []opcRel) {
			for _, r := range rels {
				if strings.EqualFold(r.TargetMode, "External") {
					continue
				}
				tgt := resolveOPCRelTargetPath(srcPart, r.Target)
				if tgt == "" || tgt == mainNorm {
					continue
				}
				if w.stripMacros && isOPCMacroRel(nil, srcPart, r) {
					macroRelTargets[tgt] = true
				}
				if w.stripPrinterSettings && isOPCPrinterSettingsRel(nil, srcPart, r) {
					printerRelTargets[tgt] = true
				}
			}
		}
		if rr, rerr := srcPkg.partRelsList(""); rerr == nil {
			collectRelTargets("", rr)
		}
		for _, part := range srcPkg.listParts() {
			pNorm := normalizeOPCPartName(part)
			if pNorm == "" || pNorm == "[content_types].xml" || strings.HasSuffix(pNorm, ".rels") {
				continue
			}
			if pr, rerr := srcPkg.partRelsList(part); rerr == nil && len(pr) > 0 {
				collectRelTargets(part, pr)
			}
		}
	}
	clearAllProps := w.hasProps && w.props.isZero()
	for _, part := range srcPkg.listParts() {
		norm := normalizeOPCPartName(part)
		if norm == "" || norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") || isOPCSignaturePart(norm) {
			continue
		}
		overrideCT := srcPkg.partOverrideContentType(part)
		if w.stripMacros && (isOPCMacroPart(norm) || macroRelTargets[norm] || (norm != mainNorm && overrideCT != "" && isOPCMacroContentType(overrideCT))) {
			continue
		}
		if w.stripPrinterSettings && (isOPCPrinterSettingsPart(norm) || printerRelTargets[norm] || (norm != mainNorm && overrideCT != "" && isOPCPrinterSettingsContentType(overrideCT))) {
			continue
		}
		if managedNorm[norm] || w.written[norm] {
			continue
		}
		if clearAllProps && (norm == "docprops/core.xml" || norm == "docprops/app.xml" || norm == "docprops/custom.xml" || (coreNorm != "" && norm == coreNorm) || (appNorm != "" && norm == appNorm) || (customNorm != "" && norm == customNorm)) {
			continue
		}
		if w.hasProps && (norm == "docprops/core.xml" || (coreNorm != "" && norm == coreNorm)) {
			continue
		}
		if w.hasProps && (norm == "docprops/app.xml" || (appNorm != "" && norm == appNorm)) {
			continue
		}
		if w.hasProps && (norm == "docprops/custom.xml" || (customNorm != "" && norm == customNorm)) {
			if hasActiveNonDefaultCustom && norm == "docprops/custom.xml" {
				continue
			}
			raw, rerr := srcPkg.readPart(part)
			if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
				w.stickyErr = rerr
				return rerr
			}
			if rerr == nil && len(raw) > 0 {
				existing, perr := parseCustomPropsXMLStrictWithDepth(raw, srcPkg.maxDepth)
				if perr != nil {
					w.stickyErr = perr
					return perr
				}
				w.props.Custom = mergeCustomPropsWithLabels(existing, true, w.props.Custom, nil)
			}
			continue
		}
		ct := srcPkg.partOverrideContentType(part)
		if ct == "" {
			ext := strings.TrimPrefix(path.Ext(norm), ".")
			if _, ok := w.defaults[ext]; !ok {
				ct = srcPkg.contentType(part)
			}
		}
		if (w.stripMacros && isOPCMacroContentType(ct)) || (w.stripPrinterSettings && isOPCPrinterSettingsContentType(ct)) {
			ct = "application/octet-stream"
		}
		isXMLPart := strings.HasSuffix(norm, ".xml") || strings.Contains(strings.ToLower(ct), "xml")
		if srcPkg.fastZip != nil {
			if fidx, fok := srcPkg.fastZip.lookup(norm); fok {
				if isXMLPart {
					if merr := w.validatePreservedXMLFastEntry(srcPkg.fastZip, fidx, part, srcPkg); merr != nil {
						w.stickyErr = merr
						return merr
					}
				}
				if err := w.copyFastEntryBounded(srcPkg.fastZip, fidx, part, ct, srcPkg); err != nil {
					return err
				}
				if err := w.mergePreservedPartRels(srcPkg, part, nil); err != nil {
					return err
				}
				continue
			}
		}
		if zf, ok := srcPkg.files[norm]; ok && zf != nil {
			if isXMLPart {
				if merr := w.validatePreservedXMLZipFile(zf, part, srcPkg); merr != nil {
					w.stickyErr = merr
					return merr
				}
			}
			if err := w.copyZipFileBounded(zf, part, ct, srcPkg); err != nil {
				return err
			}
		} else {
			data, err := srcPkg.readPart(part)
			if err != nil {
				return err
			}
			if isXMLPart {
				var mceOpts []mceOption
				if srcPkg.maxDepth != 0 {
					mceOpts = append(mceOpts, mceWithMaxDepth(srcPkg.maxDepth))
				}
				if _, merr := preprocessMCEXML(data, mceOpts...); merr != nil {
					w.stickyErr = merr
					return merr
				}
			}
			if err := w.AddPart(part, ct, data); err != nil {
				return err
			}
		}
		if err := w.mergePreservedPartRels(srcPkg, part, nil); err != nil {
			return err
		}
	}
	return w.mergePreservedPartRels(srcPkg, "", managedRootRelTypes)
}

// mergePreservedPartRels 将源OPC容器中指定部件原有关系（过滤指定类型、数字签名与被剥离的VBA宏关系并去重）合并至流式写出器
// 入参: srcPkg 源OPC容器, partName 源部件路径，空串表示根级关系, skipRelTypes 需过滤的关系类型集合
// 返回: error 读取源关系错误
func (w *opcStreamWriter) mergePreservedPartRels(srcPkg *opcPackage, partName string, skipRelTypes map[string]bool) error {
	if srcPkg == nil {
		return nil
	}
	cleaned := w.resolveRelSourceKey(partName)
	srcRels, err := srcPkg.partRelsList(cleaned)
	if err != nil || len(srcRels) == 0 {
		return err
	}
	var dst []opcRel
	if cleaned == "" {
		dst = w.rootRels
	} else {
		dst = w.partRels[cleaned]
	}
	usedIDs := make(map[string]bool, len(dst)+len(srcRels))
	reservedIDs := make(map[string]bool, len(dst)+len(srcRels))
	reservedLower := make(map[string]bool, len(dst)+len(srcRels))
	seenKeys := make(map[string]bool, len(dst)+len(srcRels))
	for _, r := range dst {
		if r.ID != "" {
			usedIDs[r.ID] = true
			reservedIDs[r.ID] = true
			reservedLower[strings.ToLower(r.ID)] = true
		}
		seenKeys[opcRelDedupKey(srcPkg, cleaned, r)] = true
	}
	for _, r := range srcRels {
		if r.ID != "" {
			reservedIDs[r.ID] = true
			reservedLower[strings.ToLower(r.ID)] = true
		}
	}
	nextRID := func() string {
		for i := 1; ; i++ {
			id := "rId" + strconv.Itoa(i)
			low := strings.ToLower(id)
			if !usedIDs[id] && !reservedIDs[id] && !reservedLower[low] {
				usedIDs[id] = true
				reservedIDs[id] = true
				reservedLower[low] = true
				return id
			}
		}
	}
	for _, r := range srcRels {
		if isOPCSignatureRel(srcPkg, cleaned, r) {
			continue
		}
		if w.stripMacros && isOPCMacroRel(srcPkg, cleaned, r) {
			continue
		}
		if w.stripPrinterSettings && isOPCPrinterSettingsRel(srcPkg, cleaned, r) {
			continue
		}
		if w.stripExternalLinks && isOPCExternalLinkRel(r) {
			continue
		}
		if cleaned == "" && w.hasProps && w.props.isZero() {
			if matchRelType(r.Type, relTypeCoreProps) || matchRelType(r.Type, relTypeExtProps) || matchRelType(r.Type, relTypeCustomProps) {
				continue
			}
		}
		if opcRelMatchesSet(r.Type, skipRelTypes) {
			continue
		}
		key := opcRelDedupKey(srcPkg, cleaned, r)
		if seenKeys[key] {
			continue
		}
		id := r.ID
		if id == "" || usedIDs[id] {
			id = nextRID()
		} else {
			usedIDs[id] = true
		}
		seenKeys[key] = true
		dst = append(dst, opcRel{
			ID:         id,
			Type:       r.Type,
			Target:     r.Target,
			TargetMode: r.TargetMode,
		})
	}
	if cleaned == "" {
		w.rootRels = dst
		w.rebuildRootRelIdx()
	} else {
		w.partRels[cleaned] = dst
		w.rebuildPartRelIdx(cleaned)
	}
	return nil
}

// SetDefaultContentType 注册或更新扩展名对应的默认MIME内容类型
// 入参: ext 文件扩展名, ct MIME内容类型
func (w *opcStreamWriter) SetDefaultContentType(ext, ct string) {
	if w == nil {
		return
	}
	key := strings.ToLower(strings.TrimPrefix(ext, "."))
	if key != "" && ct != "" {
		w.defaults[key] = ct
	}
}

// AddRootRel 以O(1)索引追加根级OPC包关系条目并自动去重、保留可选TargetMode与补全合法非空ID
// 入参: id 关系ID, relType 关系类型URI, target 目标路径, targetMode 可选目标模式
func (w *opcStreamWriter) AddRootRel(id, relType, target string, targetMode ...string) {
	if w == nil {
		return
	}
	if len(w.rootRelIdx) != len(w.rootRels) {
		w.rebuildRootRelIdx()
	}
	id = strings.TrimSpace(id)
	if id == "" || !isValidXMLNCName(id) {
		id = w.nextRootRelID()
	}
	mode := ""
	if len(targetMode) > 0 {
		mode = strings.TrimSpace(targetMode[0])
	}
	rel := opcRel{ID: id, Type: relType, Target: target, TargetMode: mode}
	if idx, ok := w.rootRelIdx[id]; ok {
		w.rootRels[idx] = rel
		return
	}
	w.rootRelIdx[id] = len(w.rootRels)
	w.rootRels = append(w.rootRels, rel)
}

// AddPartRel 以O(1)索引追加指定部件的局部OPC关系条目（支持可选TargetMode、自动去重与补全合法非空ID）
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径或外部链接, targetMode 目标模式
func (w *opcStreamWriter) AddPartRel(part, id, relType, target, targetMode string) {
	if w == nil {
		return
	}
	cleaned := w.resolveRelSourceKey(part)
	if cleaned == "" {
		w.AddRootRel(id, relType, target, targetMode)
		return
	}
	if w.partRelIdx == nil {
		w.partRelIdx = make(map[string]map[string]int)
	}
	if w.partRelCanon == nil {
		w.partRelCanon = make(map[string]string)
	}
	existing := w.partRels[cleaned]
	idxMap := w.partRelIdx[cleaned]
	if len(idxMap) != len(existing) {
		w.rebuildPartRelIdx(cleaned)
		idxMap = w.partRelIdx[cleaned]
	}
	if idxMap == nil {
		idxMap = make(map[string]int)
		w.partRelIdx[cleaned] = idxMap
	}
	id = strings.TrimSpace(id)
	if id == "" || !isValidXMLNCName(id) {
		id = w.nextPartRelID(cleaned)
	}
	rel := opcRel{
		ID:         id,
		Type:       relType,
		Target:     target,
		TargetMode: targetMode,
	}
	if idx, ok := idxMap[id]; ok {
		existing[idx] = rel
		w.partRels[cleaned] = existing
		return
	}
	idxMap[id] = len(existing)
	w.partRels[cleaned] = append(existing, rel)
	w.partRelCanon[strings.ToLower(cleaned)] = cleaned
}

// SetProperties 设置关闭时自动生成的文档核心与扩展属性元数据
// 入参: props 文档元数据属性
func (w *opcStreamWriter) SetProperties(props DocumentProperties) {
	if w == nil {
		return
	}
	w.props = props
	w.hasProps = true
}

// ApplyExtra 应用通过WriteOption挂载的压缩级别、剥宏、自定义内容类型、自定义XML与自定义关系
// 当写入目标为启用后处理的ooxmlStreamSink时，仅应用流式压缩与宏过滤参数，其余后处理项唯一交由sink.FinishContext执行
// 入参: cfg 内部写出配置
// 返回: error 应用或写入错误
func (w *opcStreamWriter) ApplyExtra(cfg writeConfig) error {
	if w == nil {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if w.closed {
		return os.ErrClosed
	}
	for _, ep := range cfg.extraParts {
		if isOPCEscapingPath(ep.Path) {
			err := fmt.Errorf("%w: invalid extra part path %q", ErrInvalidArgument, ep.Path)
			w.stickyErr = err
			return err
		}
		cleaned := cleanOPCPartPath(ep.Path)
		if cleaned == "" {
			if strings.Trim(strings.TrimSpace(ep.Path), "/\\") != "" {
				err := fmt.Errorf("%w: invalid extra part path %q", ErrInvalidArgument, ep.Path)
				w.stickyErr = err
				return err
			}
			continue
		}
		norm := strings.ToLower(cleaned)
		if norm == "[content_types].xml" {
			err := fmt.Errorf("%w: cannot override [Content_Types].xml via extra part", ErrInvalidArgument)
			w.stickyErr = err
			return err
		}
		if strings.HasSuffix(norm, ".rels") {
			if _, isRels := opcSourcePartFromRelsPath(cleaned); !isRels {
				err := fmt.Errorf("%w: invalid relationships part path %q", ErrInvalidArgument, ep.Path)
				w.stickyErr = err
				return err
			}
		}
	}
	for _, er := range cfg.extraRels {
		if strings.TrimSpace(er.rel.Type) == "" || strings.TrimSpace(er.rel.Target) == "" {
			continue
		}
		if isOPCEscapingPath(er.sourcePart) || (strings.Trim(strings.TrimSpace(er.sourcePart), "/\\") != "" && cleanOPCPartPath(er.sourcePart) == "") {
			err := fmt.Errorf("%w: invalid extra relationship source %q", ErrInvalidArgument, er.sourcePart)
			w.stickyErr = err
			return err
		}
		if !strings.EqualFold(er.rel.TargetMode, "External") && resolveOPCRelTargetPath(er.sourcePart, er.rel.Target) == "" {
			err := fmt.Errorf("%w: invalid extra relationship target %q", ErrInvalidArgument, er.rel.Target)
			w.stickyErr = err
			return err
		}
	}
	if cfg.hasCompressionLevel {
		w.setCompressionLevel(cfg.compressionLevel)
	}
	if cfg.deterministic {
		w.deterministic = true
		w.deterministicModTime = cfg.effectiveDeterministicModTime()
	}
	if w.sink != nil && w.sink.hasPostBuffer() && cfg.needsStreamPostProcess() {
		w.sink.adoptDeferredPostProcess(cfg)
	}
	if w.deferPostProcessToSink() {
		if cfg.stripMacros {
			w.stripMacros = true
		}
		if cfg.stripPrinterSettings {
			w.stripPrinterSettings = true
		}
		if cfg.stripExternalLinks {
			w.stripExternalLinks = true
		}
		return nil
	}
	if cfg.stripMacros {
		w.stripMacros = true
	}
	if cfg.stripPrinterSettings {
		w.stripPrinterSettings = true
	}
	if cfg.stripExternalLinks {
		w.stripExternalLinks = true
	}
	for _, ct := range cfg.extraContentTypes {
		if w.stripMacros && isOPCMacroContentType(ct.contentType) {
			continue
		}
		if w.stripPrinterSettings && isOPCPrinterSettingsContentType(ct.contentType) {
			continue
		}
		w.SetDefaultContentType(ct.ext, ct.contentType)
	}
	if cfg.hasThumbnail {
		kept := make([]opcRel, 0, len(w.rootRels))
		for _, r := range w.rootRels {
			if matchRelType(r.Type, relTypeThumbnail) {
				if !strings.EqualFold(r.TargetMode, "External") {
					if target := cleanOPCPartPath(r.Target); target != "" {
						w.setOverride(target, "")
					}
				}
				continue
			}
			kept = append(kept, r)
		}
		w.rootRels = kept
		w.rebuildRootRelIdx()
		for _, cand := range opcThumbnailFallbackPaths() {
			w.setOverride(cand, "")
		}
		if len(cfg.thumbnailData) > 0 {
			ext, ct := normalizeImageExtAndCT(cfg.thumbnailData, cfg.thumbnailFormat)
			thumbPath := "docProps/thumbnail." + ext
			w.SetDefaultContentType(ext, ct)
			if err := w.AddPart(thumbPath, "", cfg.thumbnailData); err != nil {
				return err
			}
			w.AddRootRel("", relTypeThumbnail, thumbPath)
		}
	}
	if len(cfg.customXMLParts) > 0 {
		mainPart := findMainDocumentPartFromRootRels(w.rootRels)
		hasWritten := func(norm string) bool {
			return w.written[normalizeOPCPartName(norm)]
		}
		for _, cp := range cfg.customXMLParts {
			itemPath, propsPath := allocCustomXMLPaths(cp, hasWritten)
			if err := w.AddPart(itemPath, ctXML, cp.Data); err != nil {
				return err
			}
			propsData := cp.PropsXML
			if len(propsData) == 0 {
				propsData = buildCustomXMLPropsWithDeterministic(cp.ItemID, cp.SchemaURIs, cp.Data, w.deterministic)
			}
			if err := w.AddPart(propsPath, ctCustomXMLProps, propsData); err != nil {
				return err
			}
			propsRelTarget := opcRelRelativePath(itemPath, propsPath)
			w.AddPartRel(itemPath, "", relTypeCustomXMLProps, propsRelTarget, "")
			if mainPart != "" {
				itemRelTarget := opcRelRelativePath(mainPart, itemPath)
				w.AddPartRel(mainPart, "", relTypeCustomXML, itemRelTarget, "")
			} else {
				w.AddRootRel("", relTypeCustomXML, itemPath)
			}
		}
	}
	for _, er := range cfg.extraRels {
		if strings.TrimSpace(er.rel.Type) == "" || strings.TrimSpace(er.rel.Target) == "" {
			continue
		}
		rel := opcRel{
			ID:         er.rel.ID,
			Type:       er.rel.Type,
			Target:     er.rel.Target,
			TargetMode: er.rel.TargetMode,
		}
		if w.stripMacros && isOPCMacroRel(nil, er.sourcePart, rel) {
			continue
		}
		if w.stripPrinterSettings && isOPCPrinterSettingsRel(nil, er.sourcePart, rel) {
			continue
		}
		if w.stripExternalLinks && isOPCExternalLinkRel(rel) {
			continue
		}
		if cleanOPCPartPath(er.sourcePart) == "" {
			w.AddRootRel(rel.ID, rel.Type, rel.Target, rel.TargetMode)
		} else {
			w.AddPartRel(er.sourcePart, rel.ID, rel.Type, rel.Target, rel.TargetMode)
		}
	}
	return nil
}

// FinishContext 携带上下文过滤宏关系与宏默认类型、写出文档属性/关系表与[Content_Types].xml并关闭底层ZIP写出器
// 入参: ctx 取消上下文
// 返回: error 写出、关闭或取消错误
func (w *opcStreamWriter) FinishContext(ctx context.Context) error {
	if w == nil {
		return nil
	}
	if w.closed {
		return w.stickyErr
	}
	if ctx == nil {
		ctx = context.Background()
	}
	fail := func(err error) error {
		if w.stickyErr == nil {
			w.stickyErr = err
		}
		w.closed = true
		_ = w.zw.Close()
		return w.stickyErr
	}
	if err := ctx.Err(); err != nil {
		return fail(err)
	}
	w.partGen++
	if w.stickyErr != nil {
		return fail(w.stickyErr)
	}
	if w.sink != nil && w.sink.aborted {
		return fail(os.ErrClosed)
	}
	if w.stripMacros {
		w.rootRels = filterMacroOPCRels(w.rootRels, "")
		for sp, rels := range w.partRels {
			if isOPCMacroPart(sp) {
				delete(w.partRels, sp)
				continue
			}
			filtered := filterMacroOPCRels(rels, sp)
			if len(filtered) == 0 {
				delete(w.partRels, sp)
			} else {
				w.partRels[sp] = filtered
			}
		}
		mainNorm := normalizeOPCPartName(findMainDocumentPartFromRootRels(w.rootRels))
		ovSet := make(map[string]bool, len(w.overrides))
		keptOv := w.overrides[:0]
		clear(w.overrideIdx)
		for _, ov := range w.overrides {
			if isOPCMacroPart(ov.name) {
				continue
			}
			ovNorm := normalizeOPCPartName(ov.name)
			if ovNorm != mainNorm && isOPCMacroContentType(ov.contentType) {
				ov.contentType = "application/octet-stream"
			}
			ovSet[ovNorm] = true
			if w.overrideIdx != nil {
				w.overrideIdx[ovNorm] = len(keptOv)
			}
			keptOv = append(keptOv, ov)
		}
		w.overrides = keptOv
		opcStripMacroDefaults(w.defaults, func(ext string) bool {
			for partNorm := range w.written {
				if partNorm == "[content_types].xml" || strings.HasSuffix(partNorm, ".rels") || ovSet[partNorm] {
					continue
				}
				if strings.TrimPrefix(path.Ext(partNorm), ".") == ext {
					return true
				}
			}
			return false
		})
	}
	if w.stripPrinterSettings {
		w.rootRels = filterPrinterSettingsOPCRels(w.rootRels, "")
		for sp, rels := range w.partRels {
			if isOPCPrinterSettingsPart(sp) {
				delete(w.partRels, sp)
				continue
			}
			filtered := filterPrinterSettingsOPCRels(rels, sp)
			if len(filtered) == 0 {
				delete(w.partRels, sp)
			} else {
				w.partRels[sp] = filtered
			}
		}
		ovSet := make(map[string]bool, len(w.overrides))
		keptOv := w.overrides[:0]
		clear(w.overrideIdx)
		for _, ov := range w.overrides {
			if isOPCPrinterSettingsPart(ov.name) {
				continue
			}
			ovNorm := normalizeOPCPartName(ov.name)
			if isOPCPrinterSettingsContentType(ov.contentType) {
				ov.contentType = "application/octet-stream"
			}
			ovSet[ovNorm] = true
			if w.overrideIdx != nil {
				w.overrideIdx[ovNorm] = len(keptOv)
			}
			keptOv = append(keptOv, ov)
		}
		w.overrides = keptOv
		opcStripPrinterSettingsDefaults(w.defaults, func(ext string) bool {
			for partNorm := range w.written {
				if partNorm == "[content_types].xml" || strings.HasSuffix(partNorm, ".rels") || ovSet[partNorm] {
					continue
				}
				if strings.TrimPrefix(path.Ext(partNorm), ".") == ext {
					return true
				}
			}
			return false
		})
	}
	if w.stripExternalLinks {
		w.rootRels = filterExternalLinkOPCRels(w.rootRels)
		for sp, rels := range w.partRels {
			filtered := filterExternalLinkOPCRels(rels)
			if len(filtered) == 0 {
				delete(w.partRels, sp)
			} else {
				w.partRels[sp] = filtered
			}
		}
	}
	if w.hasProps {
		usedIDs := make(map[string]bool, len(w.rootRels)+3)
		for _, r := range w.rootRels {
			if strings.TrimSpace(r.ID) != "" {
				usedIDs[r.ID] = true
			}
		}
		nextRID := func() string {
			for i := 1; ; i++ {
				id := "rId" + strconv.Itoa(i)
				if !usedIDs[id] {
					usedIDs[id] = true
					return id
				}
			}
		}
		resolvePropTarget := func(relType, defaultTarget string) (string, int) {
			firstIdx := -1
			for i, r := range w.rootRels {
				if !matchRelType(r.Type, relType) {
					continue
				}
				if firstIdx < 0 {
					firstIdx = i
				}
				if cleaned := resolveSafeInternalPropTarget(r.Target, r.TargetMode); cleaned != "" {
					return cleaned, i
				}
			}
			return defaultTarget, firstIdx
		}
		syncSinglePropRel := func(relType string, keepIdx int, target string) {
			kept := make([]opcRel, 0, len(w.rootRels))
			for i, r := range w.rootRels {
				if matchRelType(r.Type, relType) {
					if i == keepIdx && target != "" {
						id := strings.TrimSpace(r.ID)
						if id == "" || !isValidXMLNCName(id) {
							id = nextRID()
						}
						r.ID = id
						r.Target = target
						r.TargetMode = ""
						kept = append(kept, r)
					}
					continue
				}
				kept = append(kept, r)
			}
			w.rootRels = kept
		}
		if w.props.isZero() {
			kept := w.rootRels[:0]
			hasWrittenCoreRel := false
			for _, r := range w.rootRels {
				if matchRelType(r.Type, relTypeCoreProps) || matchRelType(r.Type, relTypeExtProps) || matchRelType(r.Type, relTypeCustomProps) {
					tgt := strings.ToLower(resolveSafeInternalPropTarget(r.Target, r.TargetMode))
					if tgt == "" || !w.written[tgt] {
						continue
					}
					if matchRelType(r.Type, relTypeCoreProps) {
						hasWrittenCoreRel = true
					}
				}
				kept = append(kept, r)
			}
			w.rootRels = kept
			if !hasWrittenCoreRel {
				if !w.written["docprops/core.xml"] {
					if err := w.AddPart("docProps/core.xml", ctCoreProps, buildCorePropsXML(w.props)); err != nil {
						return fail(err)
					}
				}
				w.rootRels = append(w.rootRels, opcRel{ID: nextRID(), Type: relTypeCoreProps, Target: "docProps/core.xml"})
			}
			w.rebuildRootRelIdx()
		} else {
			coreTarget, coreIdx := resolvePropTarget(relTypeCoreProps, "docProps/core.xml")
			coreNorm := strings.ToLower(coreTarget)
			if !w.written[coreNorm] {
				if err := w.AddPart(coreTarget, ctCoreProps, buildCorePropsXML(w.props)); err != nil {
					return fail(err)
				}
			}
			if coreIdx >= 0 {
				syncSinglePropRel(relTypeCoreProps, coreIdx, coreTarget)
			} else {
				w.rootRels = append(w.rootRels, opcRel{ID: nextRID(), Type: relTypeCoreProps, Target: coreTarget})
			}
			appTarget, appIdx := resolvePropTarget(relTypeExtProps, "docProps/app.xml")
			appNorm := strings.ToLower(appTarget)
			if w.props.hasAppProps() {
				if !w.written[appNorm] {
					if err := w.AddPart(appTarget, ctExtProps, buildAppPropsXML(w.props)); err != nil {
						return fail(err)
					}
				}
				if appIdx >= 0 {
					syncSinglePropRel(relTypeExtProps, appIdx, appTarget)
				} else {
					w.rootRels = append(w.rootRels, opcRel{ID: nextRID(), Type: relTypeExtProps, Target: appTarget})
				}
			} else if w.written[appNorm] && appIdx >= 0 {
				syncSinglePropRel(relTypeExtProps, appIdx, appTarget)
			} else if !w.written[appNorm] {
				syncSinglePropRel(relTypeExtProps, -1, "")
			}
			customTarget, customIdx := resolvePropTarget(relTypeCustomProps, "docProps/custom.xml")
			customNorm := strings.ToLower(customTarget)
			if len(w.props.Custom) > 0 {
				if !w.written[customNorm] {
					if err := w.AddPart(customTarget, ctCustomProps, buildCustomPropsXML(w.props.Custom)); err != nil {
						return fail(err)
					}
				}
				if customIdx >= 0 {
					syncSinglePropRel(relTypeCustomProps, customIdx, customTarget)
				} else {
					w.rootRels = append(w.rootRels, opcRel{ID: nextRID(), Type: relTypeCustomProps, Target: customTarget})
				}
			} else if w.written[customNorm] && customIdx >= 0 {
				syncSinglePropRel(relTypeCustomProps, customIdx, customTarget)
			} else if !w.written[customNorm] {
				syncSinglePropRel(relTypeCustomProps, -1, "")
			}
			w.rebuildRootRelIdx()
		}
	}
	mergedRels := make(map[string][]opcRel, len(w.partRels))
	relCanonByNorm := make(map[string]string, len(w.partRels))
	rawRelKeys := make([]string, 0, len(w.partRels))
	for p := range w.partRels {
		rawRelKeys = append(rawRelKeys, p)
	}
	sort.Strings(rawRelKeys)
	for _, rp := range rawRelKeys {
		rels := w.partRels[rp]
		if len(rels) == 0 {
			continue
		}
		cleaned := cleanOPCPartPath(rp)
		if cleaned == "" {
			for _, r := range rels {
				w.rootRels = upsertOPCRel(w.rootRels, r)
			}
			continue
		}
		norm := strings.ToLower(cleaned)
		canon, ok := relCanonByNorm[norm]
		if !ok {
			canon = cleaned
			if pn, exists := w.partNames[norm]; exists {
				canon = pn
			}
			relCanonByNorm[norm] = canon
		}
		dst := mergedRels[canon]
		for _, r := range rels {
			dst = upsertOPCRel(dst, r)
		}
		mergedRels[canon] = dst
	}
	if len(w.rootRels) > 0 && !w.written["_rels/.rels"] {
		if err := w.AddPart("_rels/.rels", "", buildRelsXML(w.rootRels)); err != nil {
			return fail(err)
		}
	}
	relParts := make([]string, 0, len(mergedRels))
	for p := range mergedRels {
		relParts = append(relParts, p)
	}
	sort.Strings(relParts)
	for _, rp := range relParts {
		rels := mergedRels[rp]
		if len(rels) == 0 {
			continue
		}
		relsPath := opcRelsPathFor(rp)
		if w.written[strings.ToLower(relsPath)] {
			continue
		}
		if err := w.AddPart(relsPath, "", buildRelsXML(rels)); err != nil {
			return fail(err)
		}
	}
	if !w.written["[content_types].xml"] {
		ctBuf := make([]byte, 0, 256+len(w.overrides)*96)
		ctBuf = append(ctBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
		ctBuf = append(ctBuf, `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`...)
		exts := make([]string, 0, len(w.defaults))
		for ext := range w.defaults {
			exts = append(exts, ext)
		}
		sort.Strings(exts)
		for _, ext := range exts {
			ctBuf = append(ctBuf, `<Default Extension="`...)
			ctBuf = appendXMLEscaped(ctBuf, ext)
			ctBuf = append(ctBuf, `" ContentType="`...)
			ctBuf = appendXMLEscaped(ctBuf, w.defaults[ext])
			ctBuf = append(ctBuf, `"/>`...)
		}
		ovList := w.overrides
		if w.deterministic && len(ovList) > 1 {
			ovList = append([]opcStreamOverride(nil), w.overrides...)
			sort.Slice(ovList, func(i, j int) bool {
				li := strings.ToLower(ovList[i].name)
				lj := strings.ToLower(ovList[j].name)
				if li != lj {
					return li < lj
				}
				return ovList[i].name < ovList[j].name
			})
		}
		for _, ov := range ovList {
			ctBuf = append(ctBuf, `<Override PartName="/`...)
			ctBuf = appendXMLEscaped(ctBuf, ov.name)
			ctBuf = append(ctBuf, `" ContentType="`...)
			ctBuf = appendXMLEscaped(ctBuf, ov.contentType)
			ctBuf = append(ctBuf, `"/>`...)
		}
		ctBuf = append(ctBuf, `</Types>`...)
		if err := w.AddPart("[Content_Types].xml", "", ctBuf); err != nil {
			return fail(err)
		}
	}
	w.closed = true
	if err := w.zw.Close(); err != nil {
		w.stickyErr = err
		return err
	}
	return nil
}

// Close 写出文档属性、关系表与[Content_Types].xml并关闭底层ZIP写出器
// 返回: error 写出或关闭错误
func (w *opcStreamWriter) Close() error {
	return w.FinishContext(context.Background())
}

// Write 将字节写入当前活跃流式OPC部件并在部件已被封闭或关闭时拒绝写入
// 入参: b 待写入字节切片
// 返回: int 实际写入字节数, error 写入或关闭错误
func (p *opcStreamPartWriter) Write(b []byte) (int, error) {
	if p == nil || p.parent == nil || p.parent.closed || p.gen != p.parent.partGen {
		return 0, os.ErrClosed
	}
	n, err := p.dst.Write(b)
	if err != nil && p.parent.stickyErr == nil {
		p.parent.stickyErr = err
	}
	return n, err
}

// Write 透传写入底层io.Writer并累计写入总字节数
// 入参: p 待写入字节切片
// 返回: int 实际写入字节数, error 底层写入错误
func (c *streamCountingWriter) Write(p []byte) (int, error) {
	n, err := c.w.Write(p)
	c.n += int64(n)
	return n, err
}

// Write 向受控内存缓冲写入字节并在超出安全上限时返回ErrLimitExceeded
// 入参: p 待写入字节切片
// 返回: int 实际写入字节数, error 内存超限错误
func (b *limitedMemBuffer) Write(p []byte) (int, error) {
	if b.limit > 0 && int64(b.buf.Len())+int64(len(p)) > b.limit {
		label := b.warnLabel
		if label == "" {
			label = "in-memory buffer"
		}
		return 0, fmt.Errorf("%w: %s exceeds limit %d", ErrLimitExceeded, label, b.limit)
	}
	n, err := b.buf.Write(p)
	if b.nextWarn > 0 && int64(b.buf.Len()) >= b.nextWarn {
		label := b.warnLabel
		if label == "" {
			label = "in-memory buffer"
		}
		emitStreamWarning(b.warning, "memorySpillThreshold", fmt.Sprintf("%s reached %d bytes without disk spill", label, b.buf.Len()))
		b.nextWarn *= 2
	}
	return n, err
}

// hasPostBuffer 判断流式输出目标是否持有或已预约可二次读取的后处理暂存缓冲
// 返回: bool 是否具备后处理暂存缓冲
func (s *ooxmlStreamSink) hasPostBuffer() bool {
	return s != nil && !s.aborted && !s.finished && (s.tmpFile != nil || s.memBuf != nil || s.pendingPostBuf)
}

// ensurePostBuffer 在流式输出目标首次实际写入暂存数据时按需建盘或降级内存缓冲并按需发出disklessFallback诊断
func (s *ooxmlStreamSink) ensurePostBuffer() {
	if s == nil || !s.pendingPostBuf || s.aborted || s.finished {
		return
	}
	s.pendingPostBuf = false
	if !s.cfg.encrypted && len(s.cfg.signatures) == 0 && !s.needsPostProcess() {
		s.plainCW = s.outCW
		return
	}
	if s.cfg.disableTempFiles {
		emitStreamWarning(s.warning, "disklessFallback", "temp files disabled by option, buffering stream output in memory")
		memBuf := &bytes.Buffer{}
		s.memBuf = memBuf
		s.plainCW = &streamCountingWriter{w: memBuf}
		return
	}
	tmpFile, err := createTempFile(s.cfg.tempDir, "ooxgo-enc-*")
	if err != nil {
		emitStreamWarning(s.warning, "disklessFallback", fmt.Sprintf("temp file unavailable, falling back to memory buffer: %v", err))
		memBuf := &bytes.Buffer{}
		s.memBuf = memBuf
		s.plainCW = &streamCountingWriter{w: memBuf}
		return
	}
	s.tmpFile = tmpFile
	s.tmpPath = tmpFile.Name()
	s.plainCW = &streamCountingWriter{w: tmpFile}
}

// adoptDeferredPostProcess 在流式输出目标已具备暂存缓冲时同步接收完整后处理配置以防上游部分清空sinkCfg导致漏执行或绕过剥宏
// 入参: cfg 上游完整写出配置
func (s *ooxmlStreamSink) adoptDeferredPostProcess(cfg writeConfig) {
	if s == nil || s.aborted || s.finished || s.inlineExtraApplied || !s.hasPostBuffer() {
		return
	}
	s.cfg.stripMacros = cfg.stripMacros
	s.cfg.stripPrinterSettings = cfg.stripPrinterSettings
	s.cfg.stripExternalLinks = cfg.stripExternalLinks
	s.cfg.documentVariant = cfg.documentVariant
	s.cfg.vbaProject = cfg.vbaProject
	s.cfg.hasThumbnail = cfg.hasThumbnail
	s.cfg.thumbnailData = cfg.thumbnailData
	s.cfg.thumbnailFormat = cfg.thumbnailFormat
	s.cfg.sensitivityLabels = cfg.sensitivityLabels
	s.cfg.strictConformance = cfg.strictConformance
	s.cfg.deterministic = cfg.deterministic
	s.cfg.deterministicModTime = cfg.deterministicModTime
	s.cfg.tempDir = cfg.tempDir
	s.cfg.disableTempFiles = cfg.disableTempFiles
	s.cfg.maxMemoryBytes = cfg.maxMemoryBytes
	s.maxMemBytes = resolveContainerLimit(cfg.maxMemoryBytes, streamMaxMemBytes)
	s.cfg.extraParts = cfg.extraParts
	s.cfg.extraRels = cfg.extraRels
	s.cfg.extraContentTypes = cfg.extraContentTypes
	s.cfg.customXMLParts = cfg.customXMLParts
	s.cfg.hasProps = cfg.hasProps
	s.cfg.props = cfg.props
	if cfg.hasCompressionLevel {
		s.cfg.hasCompressionLevel = true
		s.cfg.compressionLevel = cfg.compressionLevel
	}
}

// needsPostProcess 判断流式输出目标在FinishContext阶段是否仍需执行OPCPackage后处理重写
// 返回: bool 是否仍需后处理重写
func (s *ooxmlStreamSink) needsPostProcess() bool {
	if s == nil {
		return false
	}
	if s.inlineExtraApplied {
		if s.cfg.strictConformance && !s.inlineStrictApplied {
			return true
		}
		if s.cfg.deterministic && !s.inlineDeterministicApplied {
			return true
		}
		return false
	}
	return s.cfg.needsStreamPostProcess()
}

// markInlineExtraAppliedFull 通知流式输出目标内存写包器已完成内联extra、Strict与确定性输出，无签名加密且尚未写入时切回零拷贝直出而不触发建盘与无盘告警
// 入参: strictDone 内存写包器是否已完成Strict一致性转换, deterministicDone 内存写包器是否已完成确定性输出
func (s *ooxmlStreamSink) markInlineExtraAppliedFull(strictDone, deterministicDone bool) {
	if s == nil || s.aborted || s.finished {
		return
	}
	s.inlineExtraApplied = true
	if strictDone {
		s.inlineStrictApplied = true
	}
	if deterministicDone {
		s.inlineDeterministicApplied = true
	}
	if !s.cfg.encrypted && len(s.cfg.signatures) == 0 && !s.needsPostProcess() {
		if s.pendingPostBuf {
			s.pendingPostBuf = false
			s.plainCW = s.outCW
			return
		}
		if s.plainCW != s.outCW && s.plainCW != nil && s.plainCW.n == 0 {
			if s.tmpFile != nil {
				_ = s.tmpFile.Close()
				s.tmpFile = nil
			}
			if s.tmpPath != "" {
				_ = os.Remove(s.tmpPath)
				s.tmpPath = ""
			}
			if s.memBuf != nil {
				clear(s.memBuf.Bytes())
				s.memBuf.Reset()
				s.memBuf = nil
			}
			s.plainCW = s.outCW
		}
	}
}

// Write 将OOXML明文流写入目标输出流或加密临时缓存文件，并在无盘内存缓冲越过上限或告警阈值时执行保护与诊断提示
// 入参: p 待写入明文字节切片
// 返回: int 实际写入字节数, error 写入、超限或关闭错误
func (s *ooxmlStreamSink) Write(p []byte) (int, error) {
	if s == nil || s.aborted || s.finished {
		return 0, os.ErrClosed
	}
	if s.pendingPostBuf {
		s.ensurePostBuffer()
	}
	if s.plainCW == nil {
		return 0, os.ErrClosed
	}
	if s.memBuf != nil && s.maxMemBytes > 0 && s.plainCW.n+int64(len(p)) > s.maxMemBytes {
		err := fmt.Errorf("%w: in-memory stream buffer exceeds limit %d", ErrLimitExceeded, s.maxMemBytes)
		s.finishErr = err
		return 0, err
	}
	n, err := s.plainCW.Write(p)
	if s.memBuf != nil && s.nextMemWarn > 0 && s.plainCW.n >= s.nextMemWarn {
		emitStreamWarning(s.warning, "memorySpillThreshold", fmt.Sprintf("in-memory stream buffer reached %d bytes without disk spill", s.plainCW.n))
		s.nextMemWarn *= 2
	}
	return n, err
}

// clearSecrets 清零流式输出目标持有的加密明文口令副本
func (s *ooxmlStreamSink) clearSecrets() {
	if s == nil {
		return
	}
	clear(s.cfg.encryption.Password)
	s.cfg.encryption.Password = nil
}

// FinishContext 携带上下文完成流式输出目标收尾，按Office标准顺序执行剥宏/变体规范化、签名与加密写出并清理临时资源与明文口令
// 入参: ctx 取消上下文
// 返回: int64 最终写入目标流的字节总数, error 后处理、签名、加密、收尾或取消错误
func (s *ooxmlStreamSink) FinishContext(ctx context.Context) (int64, error) {
	if s == nil {
		return 0, fmt.Errorf("%w: nil stream sink", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if s.finished {
		return s.outCW.n, s.finishErr
	}
	if s.aborted {
		s.clearSecrets()
		return 0, os.ErrClosed
	}
	defer s.clearSecrets()
	if err := ctx.Err(); err != nil {
		s.Abort()
		return s.outCW.n, err
	}
	s.finished = true
	s.pendingPostBuf = false
	needsPost := s.needsPostProcess()
	if !s.cfg.encrypted && len(s.cfg.signatures) == 0 && !needsPost {
		if s.memBuf != nil {
			clear(s.memBuf.Bytes())
			s.memBuf.Reset()
			s.memBuf = nil
		}
		return s.outCW.n, nil
	}
	curFile := s.tmpFile
	curPath := s.tmpPath
	hasSrc := curFile != nil || s.memBuf != nil
	var curMem []byte
	var curSize int64
	if curFile != nil {
		curSize = s.plainCW.n
	} else if s.memBuf != nil {
		curMem = s.memBuf.Bytes()
		curSize = int64(len(curMem))
	}
	s.tmpFile = nil
	s.tmpPath = ""
	s.memBuf = nil
	releaseCur := func() {
		if curFile != nil {
			_ = curFile.Close()
			curFile = nil
		}
		if curPath != "" {
			_ = os.Remove(curPath)
			curPath = ""
		}
		if len(curMem) > 0 {
			clear(curMem)
		}
		curMem = nil
		curSize = 0
	}
	defer releaseCur()
	if !hasSrc {
		s.finishErr = os.ErrClosed
		return s.outCW.n, s.finishErr
	}
	postLimits := ContainerLimits{
		MaxEntries:         -1,
		MaxPartBytes:       -1,
		MaxTotalBytes:      -1,
		MaxStreamPartBytes: -1,
		MaxRelsBytes:       -1,
		MaxDepth:           -1,
	}
	detMod := s.cfg.effectiveDeterministicModTime()
	if needsPost {
		var srcRA io.ReaderAt
		if curFile != nil {
			srcRA = curFile
		} else {
			srcRA = bytes.NewReader(curMem)
		}
		editPkg, perr := OpenOPCPackageContext(ctx, srcRA, curSize, WithContainerLimits(postLimits), WithWarning(s.warning))
		if perr != nil {
			s.finishErr = perr
			return s.outCW.n, perr
		}
		postCfg := s.cfg
		postCfg.postProcessOutputOnly = true
		postCfg.preserveOriginalSet = false
		postCfg.preserveOriginal = true
		if perr := editPkg.applyPostProcess(postCfg); perr != nil {
			_ = editPkg.Close()
			s.finishErr = perr
			return s.outCW.n, perr
		}
		level := gfxgo.FlateDefaultCompression
		if s.cfg.hasCompressionLevel {
			level = s.cfg.compressionLevel
		}
		if !s.cfg.encrypted && len(s.cfg.signatures) == 0 {
			werr := editPkg.writePlainZipWithConfigContext(ctx, s.outCW, level, s.cfg.deterministic, detMod)
			_ = editPkg.Close()
			if werr != nil {
				s.finishErr = werr
				if ctx.Err() != nil {
					s.Abort()
				}
				return s.outCW.n, werr
			}
			return s.outCW.n, nil
		}
		var nextFile *os.File
		var terr error
		if !s.cfg.disableTempFiles {
			nextFile, terr = createTempFile(s.cfg.tempDir, "ooxgo-post-*")
		}
		if nextFile != nil && terr == nil {
			nextPath := nextFile.Name()
			nextCW := &streamCountingWriter{w: nextFile}
			werr := editPkg.writePlainZipWithConfigContext(ctx, nextCW, level, s.cfg.deterministic, detMod)
			_ = editPkg.Close()
			if werr != nil {
				_ = nextFile.Close()
				_ = os.Remove(nextPath)
				s.finishErr = werr
				if ctx.Err() != nil {
					s.Abort()
				}
				return s.outCW.n, werr
			}
			releaseCur()
			curFile = nextFile
			curPath = nextPath
			curSize = nextCW.n
		} else {
			if s.cfg.disableTempFiles {
				emitStreamWarning(s.warning, "disklessFallback", "temp files disabled during post-process, buffering in memory")
			} else {
				emitStreamWarning(s.warning, "disklessFallback", fmt.Sprintf("temp file unavailable during post-process, falling back to memory buffer: %v", terr))
			}
			nextBuf := limitedMemBuffer{limit: s.maxMemBytes, warning: s.warning, nextWarn: s.nextMemWarn, warnLabel: "in-memory post-process buffer"}
			werr := editPkg.writePlainZipWithConfigContext(ctx, &nextBuf, level, s.cfg.deterministic, detMod)
			_ = editPkg.Close()
			if werr != nil {
				clear(nextBuf.buf.Bytes())
				s.finishErr = werr
				if ctx.Err() != nil {
					s.Abort()
				}
				return s.outCW.n, werr
			}
			s.nextMemWarn = nextBuf.nextWarn
			releaseCur()
			curMem = nextBuf.buf.Bytes()
			curSize = int64(len(curMem))
		}
	}
	if len(s.cfg.signatures) > 0 {
		if err := ctx.Err(); err != nil {
			s.finishErr = err
			s.Abort()
			return s.outCW.n, err
		}
		var srcRA io.ReaderAt
		if curFile != nil {
			srcRA = curFile
		} else {
			srcRA = bytes.NewReader(curMem)
		}
		if !s.cfg.encrypted {
			if serr := signOPCPackageMultiWithOptions(ctx, srcRA, curSize, s.outCW, s.cfg.signatures, s.cfg.compressionLevel, s.cfg.hasCompressionLevel, s.cfg.deterministic, detMod, postLimits); serr != nil {
				s.finishErr = serr
				if ctx.Err() != nil {
					s.Abort()
				}
				return s.outCW.n, serr
			}
			return s.outCW.n, nil
		}
		var nextFile *os.File
		var terr error
		if !s.cfg.disableTempFiles {
			nextFile, terr = createTempFile(s.cfg.tempDir, "ooxgo-sig-*")
		}
		if nextFile != nil && terr == nil {
			nextPath := nextFile.Name()
			nextCW := &streamCountingWriter{w: nextFile}
			if serr := signOPCPackageMultiWithOptions(ctx, srcRA, curSize, nextCW, s.cfg.signatures, s.cfg.compressionLevel, s.cfg.hasCompressionLevel, s.cfg.deterministic, detMod, postLimits); serr != nil {
				_ = nextFile.Close()
				_ = os.Remove(nextPath)
				s.finishErr = serr
				if ctx.Err() != nil {
					s.Abort()
				}
				return s.outCW.n, serr
			}
			releaseCur()
			curFile = nextFile
			curPath = nextPath
			curSize = nextCW.n
		} else {
			if s.cfg.disableTempFiles {
				emitStreamWarning(s.warning, "disklessFallback", "temp files disabled during signing, buffering in memory")
			} else {
				emitStreamWarning(s.warning, "disklessFallback", fmt.Sprintf("temp file unavailable during signing, falling back to memory buffer: %v", terr))
			}
			nextBuf := limitedMemBuffer{limit: s.maxMemBytes, warning: s.warning, nextWarn: s.nextMemWarn, warnLabel: "in-memory signing buffer"}
			if serr := signOPCPackageMultiWithOptions(ctx, srcRA, curSize, &nextBuf, s.cfg.signatures, s.cfg.compressionLevel, s.cfg.hasCompressionLevel, s.cfg.deterministic, detMod, postLimits); serr != nil {
				clear(nextBuf.buf.Bytes())
				s.finishErr = serr
				if ctx.Err() != nil {
					s.Abort()
				}
				return s.outCW.n, serr
			}
			s.nextMemWarn = nextBuf.nextWarn
			releaseCur()
			curMem = nextBuf.buf.Bytes()
			curSize = int64(len(curMem))
		}
	}
	ecfg := cryptoStreamConfig{
		tempDir:          s.cfg.tempDir,
		disableTempFiles: s.cfg.disableTempFiles,
		maxMemBytes:      s.maxMemBytes,
		warning:          s.warning,
	}
	if curFile != nil {
		if _, serr := curFile.Seek(0, io.SeekStart); serr != nil {
			s.finishErr = serr
			return s.outCW.n, serr
		}
		if eerr := encryptOOXMLStreamWithConfig(ctx, s.outCW, curFile, curSize, s.cfg.encryption, ecfg); eerr != nil {
			s.finishErr = eerr
			if ctx.Err() != nil {
				s.Abort()
			}
			return s.outCW.n, eerr
		}
		return s.outCW.n, nil
	}
	if eerr := encryptOOXMLStreamWithConfig(ctx, s.outCW, bytes.NewReader(curMem), curSize, s.cfg.encryption, ecfg); eerr != nil {
		s.finishErr = eerr
		if ctx.Err() != nil {
			s.Abort()
		}
		return s.outCW.n, eerr
	}
	return s.outCW.n, nil
}

// Abort 中止流式输出目标并幂等清理临时加密文件、内存缓冲与明文口令副本，不执行加密且不向目标输出流写入损坏字节
func (s *ooxmlStreamSink) Abort() {
	if s == nil {
		return
	}
	s.clearSecrets()
	if s.aborted {
		return
	}
	s.aborted = true
	s.pendingPostBuf = false
	if s.memBuf != nil {
		clear(s.memBuf.Bytes())
		s.memBuf.Reset()
		s.memBuf = nil
	}
	if s.tmpFile != nil {
		_ = s.tmpFile.Close()
		s.tmpFile = nil
	}
	if s.tmpPath != "" {
		_ = os.Remove(s.tmpPath)
		s.tmpPath = ""
	}
}
