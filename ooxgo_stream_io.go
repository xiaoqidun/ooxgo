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

	"github.com/xiaoqidun/gfxgo"
)

// 流式XML扫描器初始缓冲、空读保护与文本分片阈值常量
const (
	xmlStreamInitBufSize   = 64 * 1024
	xmlStreamTextChunkSize = 32 * 1024
	xmlStreamMinFreeSpace  = 4096
	xmlStreamMaxEmptyReads = 100
	xmlStreamMaxEntityLen  = 16
)

// createTempFile 指向创建临时文件的底层函数，供无盘降级路径复用与测试注入
var createTempFile = os.CreateTemp

// xmlStreamNSBinding 保存流式XML扫描器的命名空间作用域绑定（脱离滑动缓冲独立持有）
type xmlStreamNSBinding struct {
	prefix string
	uri    string
	depth  int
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
	textScratch     []byte
	inCDATA         bool
	capture         *bytes.Buffer
	capPos          int
}

// opcStreamOverride 记录流式OPC写出器已写入部件的Override内容类型
type opcStreamOverride struct {
	name        string
	contentType string
}

// opcStreamWriter 提供O(1)常数内存真流式OPC ZIP写出器
type opcStreamWriter struct {
	zw               *zip.Writer
	compressionLevel int
	defaults         map[string]string
	overrides        []opcStreamOverride
	written          map[string]bool
	rootRels         []opcRel
	partRels         map[string][]opcRel
	hasProps         bool
	props            DocProperties
	partGen          uint64
	stickyErr        error
	closed           bool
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

// ooxmlStreamSink 提供明文零拷贝或加密临时文件/无盘内存降级流式写出输出目标，支持安全收尾与错误中止清理
type ooxmlStreamSink struct {
	plainCW   *streamCountingWriter
	outCW     *streamCountingWriter
	tmpFile   *os.File
	tmpPath   string
	memBuf    *bytes.Buffer
	cfg       writeConfig
	finished  bool
	aborted   bool
	finishErr error
}

// newXMLStreamScanner 创建面向io.Reader的增量滑动缓冲零反射XML扫描器
// 入参: r 顺序输入流
// 返回: *xmlStreamScanner 流式XML扫描器实例
func newXMLStreamScanner(r io.Reader) *xmlStreamScanner {
	s := &xmlStreamScanner{
		r:   r,
		buf: make([]byte, xmlStreamInitBufSize),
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
	sw := &opcStreamWriter{
		zw:               zw,
		compressionLevel: gfxgo.FlateDefaultCompression,
		defaults: map[string]string{
			"rels": ctRels,
			"xml":  ctXML,
		},
		written:  make(map[string]bool),
		partRels: make(map[string][]opcRel),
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

// newOOXMLStreamSink 创建明文零拷贝或签名/加密临时文件流式写出目标，无盘环境下自动降级为内存缓冲
// 入参: w 目标输出流, cfg 内部写出配置
// 返回: *ooxmlStreamSink 流式输出目标实例, error 参数或初始化错误
func newOOXMLStreamSink(w io.Writer, cfg writeConfig) (*ooxmlStreamSink, error) {
	if w == nil {
		return nil, fmt.Errorf("%w: nil writer", ErrNilArgument)
	}
	outCW := &streamCountingWriter{w: w}
	if !cfg.encrypted && len(cfg.signatures) == 0 {
		return &ooxmlStreamSink{
			plainCW: outCW,
			outCW:   outCW,
			cfg:     cfg,
		}, nil
	}
	tmpFile, err := createTempFile("", "ooxgo-enc-*")
	if err != nil {
		memBuf := &bytes.Buffer{}
		return &ooxmlStreamSink{
			plainCW: &streamCountingWriter{w: memBuf},
			outCW:   outCW,
			memBuf:  memBuf,
			cfg:     cfg,
		}, nil
	}
	return &ooxmlStreamSink{
		plainCW: &streamCountingWriter{w: tmpFile},
		outCW:   outCW,
		tmpFile: tmpFile,
		tmpPath: tmpFile.Name(),
		cfg:     cfg,
	}, nil
}

// saveOOXMLFileAtomic 通过同目录临时文件原子落盘OOXML文档，无盘环境下自动降级为内存缓冲写出
// 入参: ctx 取消Context, filePath 目标文件路径, writeFn 执行实际流式写出的回调函数
// 返回: error 写出、原子替换或取消错误
func saveOOXMLFileAtomic(ctx context.Context, filePath string, writeFn func(io.Writer) (int64, error)) error {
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
	tmpFile, err := createTempFile(dir, ".ooxgo-save-*")
	if err != nil {
		var buf bytes.Buffer
		if _, werr := writeFn(&buf); werr != nil {
			return werr
		}
		if cerr := ctx.Err(); cerr != nil {
			return cerr
		}
		return os.WriteFile(filePath, buf.Bytes(), mode)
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
		s.capture.Write(s.buf[s.capPos:drop])
		s.capPos = drop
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
	}
	if s.end == len(s.buf) {
		grown := make([]byte, len(s.buf)*2)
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

// popNSScope 弹出当前结束元素深度的全部命名空间作用域绑定
func (s *xmlStreamScanner) popNSScope() {
	n := len(s.nsStack)
	for n > 0 && s.nsStack[n-1].depth >= s.depth {
		n--
	}
	s.nsStack = s.nsStack[:n]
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
			s.text = s.buf[s.tokStart:s.end]
			s.pos = s.end
			s.inCDATAStream = false
			s.kind = xmlText
			s.rawName = nil
			s.local = nil
			s.attrs = s.attrScratch[:0]
			s.inCDATA = true
			return len(s.text) > 0
		}
		avail := s.end - s.tokStart
		if avail >= xmlStreamTextChunkSize+2 {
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

// skipComment 流式跳过XML注释直至-->闭合
func (s *xmlStreamScanner) skipComment() {
	s.pos += 4
	for {
		if idx := bytes.Index(s.buf[s.pos:s.end], []byte("-->")); idx >= 0 {
			s.pos += idx + 3
			return
		}
		if s.eof {
			s.pos = s.end
			return
		}
		if s.end-s.pos > 2 {
			s.pos = s.end - 2
		}
		_, _ = s.fillMore(s.pos)
	}
}

// skipPI 流式跳过XML处理指令直至?>闭合
func (s *xmlStreamScanner) skipPI() {
	s.pos += 2
	for {
		if idx := bytes.Index(s.buf[s.pos:s.end], []byte("?>")); idx >= 0 {
			s.pos += idx + 2
			return
		}
		if s.eof {
			s.pos = s.end
			return
		}
		if s.end-s.pos > 1 {
			s.pos = s.end - 1
		}
		_, _ = s.fillMore(s.pos)
	}
}

// skipDeclaration 流式跳过DOCTYPE等<!声明并正确处理内部注释、处理指令、引号与嵌套>
func (s *xmlStreamScanner) skipDeclaration() {
	s.pos += 2
	depth := 1
	var quote byte
	for depth > 0 {
		if !s.ensureAvail(1) {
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

// scanEndTag 流式扫描并解析完整XML结束标签
// 返回: bool 是否成功解析结束标签事件
func (s *xmlStreamScanner) scanEndTag() bool {
	s.tokStart = s.pos
	scanPos := s.pos + 2
	closePos := -1
	for {
		if gt := bytes.IndexByte(s.buf[scanPos:s.end], '>'); gt >= 0 {
			closePos = scanPos + gt
			break
		}
		if s.eof {
			closePos = s.end
			break
		}
		scanPos = s.end
		shifted, _ := s.fillMore(s.tokStart)
		scanPos -= shifted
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
	if closePos < s.end && s.buf[closePos] == '>' {
		s.pos = closePos + 1
	} else {
		s.pos = closePos
	}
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

// scanStartTag 单遍零分配状态机流式扫描并解析XML开始或自闭合标签及属性与命名空间绑定
// 返回: bool 是否成功解析开始或自闭合标签事件
func (s *xmlStreamScanner) scanStartTag() bool {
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
	data := s.buf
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
				s.nsStack = append(s.nsStack, xmlStreamNSBinding{prefix: "", uri: decodeXMLText(av), depth: s.depth})
			} else if len(an) > 6 && an[5] == ':' {
				s.nsStack = append(s.nsStack, xmlStreamNSBinding{prefix: string(an[6:]), uri: decodeXMLText(av), depth: s.depth})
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
	if s.pendingPop {
		s.popNSScope()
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
				if s.end-s.tokStart >= xmlStreamTextChunkSize {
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
			s.pos = s.end
			break
		}
		switch s.buf[s.pos+1] {
		case '!':
			if s.ensureAvail(4) && s.buf[s.pos+2] == '-' && s.buf[s.pos+3] == '-' {
				s.skipComment()
				continue
			}
			if s.ensureAvail(9) && bytes.Equal(s.buf[s.pos+2:s.pos+9], []byte("[CDATA[")) {
				s.pos += 9
				s.inCDATAStream = true
				if s.nextCDATAChunk() {
					return true
				}
				continue
			}
			s.skipDeclaration()
			continue
		case '?':
			s.skipPI()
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
// 返回: []byte 复用缓冲中的解码文本切片（下次调用前有效）, error 底层流读取错误
func (s *xmlStreamScanner) readElementBytes() ([]byte, error) {
	if s.kind != xmlStart {
		return nil, s.readErr
	}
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
				dst = append(dst, s.text...)
			} else {
				dst = append(dst, decodeXMLText(s.text)...)
			}
		}
	}
	s.textScratch = dst
	return dst, s.readErr
}

// readElementText 流式读取当前已进入开始标签内的全部合并解码文本并消耗至对应结束标签
// 返回: string 合并解码后的文本内容, error 底层流读取错误
func (s *xmlStreamScanner) readElementText() (string, error) {
	if s.kind != xmlStart {
		return "", s.readErr
	}
	var first string
	hasFirst := false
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
	if sb.Len() > 0 {
		return sb.String(), s.readErr
	}
	return first, s.readErr
}

// captureElementXML 捕获当前开始或自闭合标签对应的完整原始XML字节片段并消耗至该元素结束
// 返回: []byte 完整元素原始XML字节切片, error 底层流读取错误
func (s *xmlStreamScanner) captureElementXML() ([]byte, error) {
	if s.kind != xmlStart && s.kind != xmlSelfClose {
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
		switch s.kind {
		case xmlStart:
			depth++
		case xmlEnd:
			depth--
		}
	}
	if s.pos > s.capPos {
		out.Write(s.buf[s.capPos:s.pos])
	}
	s.capture = nil
	s.capPos = 0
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

// CreatePart 开启新的流式OPC部件条目并返回受控io.Writer，自动封闭前一个流式部件并记录Override内容类型
// 入参: partPath OPC部件路径, contentType 部件MIME内容类型
// 返回: io.Writer 受控部件写入器, error 创建或状态错误
func (w *opcStreamWriter) CreatePart(partPath, contentType string) (io.Writer, error) {
	if w == nil || w.closed {
		return nil, os.ErrClosed
	}
	if w.stickyErr != nil {
		return nil, w.stickyErr
	}
	cleaned := cleanOPCPartPath(partPath)
	if cleaned == "" {
		return nil, fmt.Errorf("empty opc part path")
	}
	key := strings.ToLower(cleaned)
	if w.written[key] {
		return nil, fmt.Errorf("duplicate opc part %q", cleaned)
	}
	w.partGen++
	var ew io.Writer
	var err error
	if w.compressionLevel == flate.NoCompression || opcShouldStorePart(cleaned) {
		ew, err = w.zw.CreateHeader(&zip.FileHeader{Name: cleaned, Method: zip.Store})
	} else {
		ew, err = w.zw.Create(cleaned)
	}
	if err != nil {
		w.stickyErr = err
		return nil, err
	}
	w.written[key] = true
	if contentType != "" {
		w.overrides = append(w.overrides, opcStreamOverride{name: cleaned, contentType: contentType})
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

// CopyZipFile 将源ZIP条目写入流式OPC写出器，满足零解压直通条件时直接调用zip.Writer.Copy原样透传压缩流
// 入参: zf 源ZIP条目指针, partPath 目标OPC部件路径（为空时自动清洗zf.Name）, contentType 部件MIME内容类型
// 返回: error 拷贝或写入错误
func (w *opcStreamWriter) CopyZipFile(zf *zip.File, partPath, contentType string) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if w.stickyErr != nil {
		return w.stickyErr
	}
	if zf == nil {
		return fmt.Errorf("%w: nil zip file", ErrNilArgument)
	}
	if partPath == "" {
		partPath = zf.Name
	}
	cleaned := cleanOPCPartPath(partPath)
	if cleaned == "" {
		return fmt.Errorf("empty opc part path")
	}
	key := strings.ToLower(cleaned)
	if w.written[key] {
		return fmt.Errorf("duplicate opc part %q", cleaned)
	}
	if opcCanCopyZipFile(zf, cleaned, w.compressionLevel) {
		w.partGen++
		if err := w.zw.Copy(zf); err != nil {
			w.stickyErr = err
			return err
		}
		w.written[key] = true
		if contentType != "" {
			w.overrides = append(w.overrides, opcStreamOverride{name: cleaned, contentType: contentType})
		}
		return nil
	}
	rc, err := zf.Open()
	if err != nil {
		w.stickyErr = err
		return err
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

// CopyPreservedParts 从源OPC容器增量零解压透传全部未受管部件、默认内容类型与关系并自动清除数字签名
// 入参: srcPkg 源OPC容器, managedParts 已受管部件路径集合, managedRootRelTypes 已受管根级关系类型集合
// 返回: error 透传或读取关系错误
func (w *opcStreamWriter) CopyPreservedParts(srcPkg *opcPackage, managedParts map[string]bool, managedRootRelTypes map[string]bool) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if srcPkg == nil {
		return nil
	}
	for ext, ct := range srcPkg.defaultContentTypes() {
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
	for _, part := range srcPkg.listParts() {
		norm := normalizeOPCPartName(part)
		if norm == "" || norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") || isOPCSignaturePart(norm) {
			continue
		}
		if managedNorm[norm] || w.written[norm] {
			continue
		}
		ct := srcPkg.partOverrideContentType(part)
		if ct == "" {
			ext := strings.TrimPrefix(path.Ext(norm), ".")
			if _, ok := w.defaults[ext]; !ok {
				ct = srcPkg.contentType(part)
			}
		}
		if zf, ok := srcPkg.files[norm]; ok && zf != nil {
			if err := w.CopyZipFile(zf, part, ct); err != nil {
				return err
			}
		} else {
			data, err := srcPkg.readPart(part)
			if err != nil {
				return err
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

// mergePreservedPartRels 将源OPC容器中指定部件原有关系（过滤指定类型与数字签名并去重）合并至流式写出器
// 入参: srcPkg 源OPC容器, partName 源部件路径，空串表示根级关系, skipRelTypes 需过滤的关系类型集合
// 返回: error 读取源关系错误
func (w *opcStreamWriter) mergePreservedPartRels(srcPkg *opcPackage, partName string, skipRelTypes map[string]bool) error {
	if srcPkg == nil {
		return nil
	}
	cleaned := cleanOPCPartPath(partName)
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
	seenKeys := make(map[string]bool, len(dst)+len(srcRels))
	for _, r := range dst {
		if r.ID != "" {
			usedIDs[r.ID] = true
		}
		seenKeys[opcRelDedupKey(srcPkg, cleaned, r)] = true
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
	for _, r := range srcRels {
		if isOPCSignatureRel(srcPkg, cleaned, r) {
			continue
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
	} else {
		w.partRels[cleaned] = dst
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

// AddRootRel 追加根级OPC包关系条目并自动去重
// 入参: id 关系ID, relType 关系类型URI, target 目标路径
func (w *opcStreamWriter) AddRootRel(id, relType, target string) {
	if w == nil {
		return
	}
	rel := opcRel{ID: id, Type: relType, Target: target}
	for i := range w.rootRels {
		if w.rootRels[i] == rel {
			return
		}
		if id != "" && w.rootRels[i].ID == id {
			w.rootRels[i] = rel
			return
		}
	}
	w.rootRels = append(w.rootRels, rel)
}

// AddPartRel 追加指定部件的局部OPC关系条目（支持可选TargetMode并自动去重）
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径或外部链接, targetMode 目标模式
func (w *opcStreamWriter) AddPartRel(part, id, relType, target, targetMode string) {
	if w == nil {
		return
	}
	cleaned := cleanOPCPartPath(part)
	rel := opcRel{
		ID:         id,
		Type:       relType,
		Target:     target,
		TargetMode: targetMode,
	}
	existing := w.partRels[cleaned]
	for i := range existing {
		if existing[i] == rel {
			return
		}
		if id != "" && existing[i].ID == id {
			existing[i] = rel
			w.partRels[cleaned] = existing
			return
		}
	}
	w.partRels[cleaned] = append(existing, rel)
}

// SetProperties 设置关闭时自动生成的文档核心与扩展属性元数据
// 入参: props 文档元数据属性
func (w *opcStreamWriter) SetProperties(props DocProperties) {
	if w == nil {
		return
	}
	w.props = props
	w.hasProps = true
}

// ApplyExtra 应用通过WriteOption挂载的压缩级别、自定义内容类型、额外部件、自定义XML与自定义关系
// 入参: cfg 内部写出配置
// 返回: error 应用或写入错误
func (w *opcStreamWriter) ApplyExtra(cfg writeConfig) error {
	if w == nil || w.closed {
		return os.ErrClosed
	}
	if cfg.hasCompressionLevel {
		w.setCompressionLevel(cfg.compressionLevel)
	}
	for _, ct := range cfg.extraContentTypes {
		w.SetDefaultContentType(ct.ext, ct.contentType)
	}
	for _, ep := range cfg.extraParts {
		cleaned := cleanOPCPartPath(ep.Path)
		if cleaned == "" || w.written[strings.ToLower(cleaned)] {
			continue
		}
		if err := w.AddPart(cleaned, ep.ContentType, ep.Data); err != nil {
			return err
		}
	}
	for _, er := range cfg.extraRels {
		rel := opcRel{
			ID:         er.rel.ID,
			Type:       er.rel.Type,
			Target:     er.rel.Target,
			TargetMode: er.rel.TargetMode,
		}
		if cleanOPCPartPath(er.sourcePart) == "" {
			w.rootRels = upsertOPCRel(w.rootRels, rel)
		} else {
			cleaned := cleanOPCPartPath(er.sourcePart)
			w.partRels[cleaned] = upsertOPCRel(w.partRels[cleaned], rel)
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
				propsData = buildCustomXMLProps(cp.ItemID, cp.SchemaURIs)
			}
			if err := w.AddPart(propsPath, ctCustomXMLProps, propsData); err != nil {
				return err
			}
			propsRelTarget := opcRelRelativePath(itemPath, propsPath)
			propsRID := nextAvailableRelID(w.partRels[itemPath])
			w.AddPartRel(itemPath, propsRID, relTypeCustomXMLProps, propsRelTarget, "")
			if mainPart != "" {
				itemRelTarget := opcRelRelativePath(mainPart, itemPath)
				mainRID := nextAvailableRelID(w.partRels[mainPart])
				w.AddPartRel(mainPart, mainRID, relTypeCustomXML, itemRelTarget, "")
			} else {
				rootRID := nextAvailableRelID(w.rootRels)
				w.AddRootRel(rootRID, relTypeCustomXML, itemPath)
			}
		}
	}
	return nil
}

// Close 写出文档属性、关系表与[Content_Types].xml并关闭底层ZIP写出器
// 返回: error 写出或关闭错误
func (w *opcStreamWriter) Close() error {
	if w == nil || w.closed {
		return nil
	}
	w.partGen++
	if w.stickyErr != nil {
		w.closed = true
		_ = w.zw.Close()
		return w.stickyErr
	}
	if w.hasProps {
		usedIDs := make(map[string]bool, len(w.rootRels)+3)
		hasCoreRel := false
		hasAppRel := false
		hasCustomRel := false
		for _, r := range w.rootRels {
			usedIDs[r.ID] = true
			if matchRelType(r.Type, relTypeCoreProps) {
				hasCoreRel = true
			} else if matchRelType(r.Type, relTypeExtProps) {
				hasAppRel = true
			} else if matchRelType(r.Type, relTypeCustomProps) {
				hasCustomRel = true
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
		if !w.written["docprops/core.xml"] {
			if err := w.AddPart("docProps/core.xml", ctCoreProps, buildCorePropsXML(w.props)); err != nil {
				w.closed = true
				_ = w.zw.Close()
				return err
			}
			if !hasCoreRel {
				w.rootRels = append(w.rootRels, opcRel{ID: nextRID(), Type: relTypeCoreProps, Target: "docProps/core.xml"})
			}
		}
		if w.props.hasAppProps() && !w.written["docprops/app.xml"] {
			if err := w.AddPart("docProps/app.xml", ctExtProps, buildAppPropsXML(w.props)); err != nil {
				w.closed = true
				_ = w.zw.Close()
				return err
			}
			if !hasAppRel {
				w.rootRels = append(w.rootRels, opcRel{ID: nextRID(), Type: relTypeExtProps, Target: "docProps/app.xml"})
			}
		}
		if len(w.props.Custom) > 0 && !w.written["docprops/custom.xml"] {
			if err := w.AddPart("docProps/custom.xml", ctCustomProps, buildCustomPropsXML(w.props.Custom)); err != nil {
				w.closed = true
				_ = w.zw.Close()
				return err
			}
			if !hasCustomRel {
				w.rootRels = append(w.rootRels, opcRel{ID: nextRID(), Type: relTypeCustomProps, Target: "docProps/custom.xml"})
			}
		}
	}
	if len(w.rootRels) > 0 && !w.written["_rels/.rels"] {
		if err := w.AddPart("_rels/.rels", "", buildRelsXML(w.rootRels)); err != nil {
			w.closed = true
			_ = w.zw.Close()
			return err
		}
	}
	relParts := make([]string, 0, len(w.partRels))
	for p := range w.partRels {
		relParts = append(relParts, p)
	}
	sort.Strings(relParts)
	for _, rp := range relParts {
		rels := w.partRels[rp]
		if len(rels) == 0 {
			continue
		}
		relsPath := opcRelsPathFor(rp)
		if w.written[strings.ToLower(relsPath)] {
			continue
		}
		if err := w.AddPart(relsPath, "", buildRelsXML(rels)); err != nil {
			w.closed = true
			_ = w.zw.Close()
			return err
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
		for _, ov := range w.overrides {
			ctBuf = append(ctBuf, `<Override PartName="/`...)
			ctBuf = appendXMLEscaped(ctBuf, ov.name)
			ctBuf = append(ctBuf, `" ContentType="`...)
			ctBuf = appendXMLEscaped(ctBuf, ov.contentType)
			ctBuf = append(ctBuf, `"/>`...)
		}
		ctBuf = append(ctBuf, `</Types>`...)
		if err := w.AddPart("[Content_Types].xml", "", ctBuf); err != nil {
			w.closed = true
			_ = w.zw.Close()
			return err
		}
	}
	w.closed = true
	return w.zw.Close()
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

// Write 将OOXML明文流写入目标输出流或加密临时缓存文件
// 入参: p 待写入明文字节切片
// 返回: int 实际写入字节数, error 写入或关闭错误
func (s *ooxmlStreamSink) Write(p []byte) (int, error) {
	if s == nil || s.aborted || s.finished || s.plainCW == nil {
		return 0, os.ErrClosed
	}
	return s.plainCW.Write(p)
}

// Finish 完成流式输出目标收尾，明文返回已写字节数，加密则执行流式加密写出并清理临时文件或内存缓冲
// 返回: int64 最终写入目标流的字节总数, error 加密或收尾错误
func (s *ooxmlStreamSink) Finish() (int64, error) {
	return s.FinishContext(context.Background())
}

// FinishContext 携带Context完成流式输出目标收尾，按Office标准顺序执行签名与加密写出并清理临时资源
// 入参: ctx 取消Context
// 返回: int64 最终写入目标流的字节总数, error 签名、加密、收尾或取消错误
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
		return 0, os.ErrClosed
	}
	if err := ctx.Err(); err != nil {
		s.Abort()
		return s.outCW.n, err
	}
	s.finished = true
	if !s.cfg.encrypted && len(s.cfg.signatures) == 0 {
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
		curMem = nil
		curSize = 0
	}
	defer releaseCur()
	if !hasSrc {
		s.finishErr = os.ErrClosed
		return s.outCW.n, s.finishErr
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
			if serr := signOPCPackageMulti(ctx, srcRA, curSize, s.outCW, s.cfg.signatures, s.cfg.compressionLevel, s.cfg.hasCompressionLevel); serr != nil {
				s.finishErr = serr
				if ctx.Err() != nil {
					s.Abort()
				}
				return s.outCW.n, serr
			}
			return s.outCW.n, nil
		}
		nextFile, terr := createTempFile("", "ooxgo-sig-*")
		if terr == nil {
			nextPath := nextFile.Name()
			nextCW := &streamCountingWriter{w: nextFile}
			if serr := signOPCPackageMulti(ctx, srcRA, curSize, nextCW, s.cfg.signatures, s.cfg.compressionLevel, s.cfg.hasCompressionLevel); serr != nil {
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
			var nextBuf bytes.Buffer
			if serr := signOPCPackageMulti(ctx, srcRA, curSize, &nextBuf, s.cfg.signatures, s.cfg.compressionLevel, s.cfg.hasCompressionLevel); serr != nil {
				s.finishErr = serr
				if ctx.Err() != nil {
					s.Abort()
				}
				return s.outCW.n, serr
			}
			releaseCur()
			curMem = nextBuf.Bytes()
			curSize = int64(len(curMem))
		}
	}
	if curFile != nil {
		if _, serr := curFile.Seek(0, io.SeekStart); serr != nil {
			s.finishErr = serr
			return s.outCW.n, serr
		}
		if eerr := encryptOOXMLStreamContext(ctx, s.outCW, curFile, curSize, s.cfg.encryption); eerr != nil {
			s.finishErr = eerr
			if ctx.Err() != nil {
				s.Abort()
			}
			return s.outCW.n, eerr
		}
		return s.outCW.n, nil
	}
	if eerr := encryptOOXMLStreamContext(ctx, s.outCW, bytes.NewReader(curMem), curSize, s.cfg.encryption); eerr != nil {
		s.finishErr = eerr
		if ctx.Err() != nil {
			s.Abort()
		}
		return s.outCW.n, eerr
	}
	return s.outCW.n, nil
}

// Abort 中止流式输出目标并幂等清理临时加密文件或内存缓冲，不执行加密且不向目标输出流写入损坏字节
func (s *ooxmlStreamSink) Abort() {
	if s == nil || s.aborted {
		return
	}
	s.aborted = true
	s.memBuf = nil
	if s.tmpFile != nil {
		_ = s.tmpFile.Close()
		s.tmpFile = nil
	}
	if s.tmpPath != "" {
		_ = os.Remove(s.tmpPath)
		s.tmpPath = ""
	}
}
