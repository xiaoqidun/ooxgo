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
	"encoding/binary"
	"errors"
	"fmt"
	"io"
	"math"
	"path"
	"sort"
	"strconv"
	"strings"
	"sync"
	"time"
	"unicode/utf16"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
)

// XML扫描事件类型枚举
const (
	xmlEOF xmlEventKind = iota
	xmlStart
	xmlEnd
	xmlSelfClose
	xmlText
)

// OOXML常用关系类型与内容类型常量
const (
	relPrefixTransitional       = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
	relPrefixStrict             = "http://purl.oclc.org/ooxml/officeDocument/relationships/"
	nsMarkupCompat              = "http://schemas.openxmlformats.org/markup-compatibility/2006"
	relTypeOfficeDocument       = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
	relTypeStrictOfficeDocument = "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument"
	relTypeCoreProps            = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
	relTypeExtProps             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
	relTypeCustomProps          = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
	relTypeTheme                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
	relTypeThemeOverride        = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride"
	relTypeImage                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
	relTypeHyperlink            = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
	relTypeChart                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
	relTypeChartEx              = "http://schemas.microsoft.com/office/2014/relationships/chartEx"
	relTypeDiagramDrawing       = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing"
	relTypeDiagramData          = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData"
	relTypeDiagramLayout        = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout"
	relTypeDiagramColors        = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors"
	relTypeDiagramQuickStyle    = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle"
	relTypeVMLDrawing           = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"
	relTypeFootnotes            = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
	relTypeEndnotes             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes"
	relTypeComments             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
	relTypeTable                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"
	relTypeTableStyles          = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles"
	relTypeNotesSlide           = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
	relTypeDrawing              = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
	relTypeFont                 = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"
	relTypeStyles               = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
	relTypeSharedStrings        = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
	ctRels                      = "application/vnd.openxmlformats-package.relationships+xml"
	ctCoreProps                 = "application/vnd.openxmlformats-package.core-properties+xml"
	ctExtProps                  = "application/vnd.openxmlformats-officedocument.extended-properties+xml"
	ctCustomProps               = "application/vnd.openxmlformats-officedocument.custom-properties+xml"
	customPropsDefaultFmtID     = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
	xmlMaxEntityScanLen         = 16
	ctXML                       = "application/xml"
	ctWordMain                  = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
	ctExcelMain                 = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
	ctExcelMacro                = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
	ctExcelTemplate             = "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"
	ctExcelMacroTemplate        = "application/vnd.ms-excel.template.macroEnabled.main+xml"
	ctPPTMain                   = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
)

// OOXML常用度量单位换算与OPC读取预分配上限常量
const (
	emuPerPt              = 12700.0
	twipsPerPt            = 20.0
	halfPtPerPt           = 2.0
	opcReadPartMaxInitCap = 4 << 20
)

// OPC容器媒体魔数与标记兼容性默认支持命名空间集合
var (
	asfHeaderGUID        = [16]byte{0x30, 0x26, 0xB2, 0x75, 0x8E, 0x66, 0xCF, 0x11, 0xA6, 0xD9, 0x00, 0xAA, 0x00, 0x62, 0xCE, 0x6C}
	asfVideoStreamGUID   = [16]byte{0xC0, 0xEF, 0x19, 0xBC, 0x4D, 0x5B, 0xCF, 0x11, 0xA8, 0xFD, 0x00, 0x80, 0x5F, 0x5C, 0x44, 0x2B}
	mcKnownSupportedURIs = map[string]bool{
		"http://schemas.openxmlformats.org/wordprocessingml/2006/main":           true,
		"http://purl.oclc.org/ooxml/wordprocessingml/main":                       true,
		"http://schemas.openxmlformats.org/spreadsheetml/2006/main":              true,
		"http://purl.oclc.org/ooxml/spreadsheetml/main":                          true,
		"http://schemas.openxmlformats.org/presentationml/2006/main":             true,
		"http://purl.oclc.org/ooxml/presentationml/main":                         true,
		"http://schemas.openxmlformats.org/drawingml/2006/main":                  true,
		"http://purl.oclc.org/ooxml/drawingml/main":                              true,
		"http://schemas.openxmlformats.org/drawingml/2006/chart":                 true,
		"http://purl.oclc.org/ooxml/drawingml/chart":                             true,
		"http://schemas.openxmlformats.org/drawingml/2006/diagram":               true,
		"http://purl.oclc.org/ooxml/drawingml/diagram":                           true,
		"http://schemas.openxmlformats.org/drawingml/2006/picture":               true,
		"http://purl.oclc.org/ooxml/drawingml/picture":                           true,
		"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing": true,
		"http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing":             true,
		"http://schemas.openxmlformats.org/officeDocument/2006/math":             true,
		"http://purl.oclc.org/ooxml/officeDocument/math":                         true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup":      true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas":     true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingShape":      true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing":    true,
		"http://schemas.microsoft.com/office/word/2010/wordml":                   true,
		"http://schemas.microsoft.com/office/word/2012/wordml":                   true,
		"http://schemas.microsoft.com/office/drawing/2010/main":                  true,
		"http://schemas.microsoft.com/office/drawing/2016/SVG/main":              true,
		"http://schemas.microsoft.com/office/drawing/2007/8/2/chart":             true,
		"http://schemas.microsoft.com/office/drawing/2012/chart":                 true,
		"http://schemas.microsoft.com/office/drawing/2014/chartex":               true,
		"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex":           true,
		"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main":          true,
		"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac":            true,
		"http://schemas.microsoft.com/office/powerpoint/2010/main":               true,
		"http://schemas.microsoft.com/office/powerpoint/2012/main":               true,
		"urn:schemas-microsoft-com:vml":                                          true,
		"urn:schemas-microsoft-com:office:office":                                true,
	}
)

// DocCustomProperty 表示OOXML文档自定义属性条目（docProps/custom.xml）
type DocCustomProperty struct {
	Name     string `json:"name"`
	Type     string `json:"type"`
	Value    any    `json:"value,omitempty"`
	FormatID string `json:"formatId,omitempty"`
}

// DocProperties 表示OOXML文档核心、扩展与自定义元数据属性
type DocProperties struct {
	Title          string              `json:"title,omitempty"`
	Subject        string              `json:"subject,omitempty"`
	Creator        string              `json:"creator,omitempty"`
	Keywords       string              `json:"keywords,omitempty"`
	Description    string              `json:"description,omitempty"`
	LastModifiedBy string              `json:"lastModifiedBy,omitempty"`
	Created        string              `json:"created,omitempty"`
	Modified       string              `json:"modified,omitempty"`
	Application    string              `json:"application,omitempty"`
	Custom         []DocCustomProperty `json:"custom,omitempty"`
}

// opcRel 表示OPC部件关系条目
type opcRel struct {
	ID         string
	Type       string
	Target     string
	TargetMode string
}

// opcPackage 表示基于ZIP的只读OPC文档容器
type opcPackage struct {
	files          map[string]*zip.File
	warning        WarningFunc
	relsMu         sync.RWMutex
	relsCache      map[string]map[string]opcRel
	relsOrderCache map[string][]opcRel
	ctOnce         sync.Once
	contentTypes   map[string]string
	defaultTypes   map[string]string
	propsOnce      sync.Once
	props          DocProperties
}

// opcWriterPart 表示待写入OPC容器的单个部件
type opcWriterPart struct {
	name        string
	contentType string
	data        []byte
}

// opcWriter 表示高速流式OPC容器写出器
type opcWriter struct {
	parts            []opcWriterPart
	partIndex        map[string]int
	defaults         map[string]string
	rootRels         []opcRel
	partRels         map[string][]opcRel
	hasProps         bool
	props            DocProperties
	compressionLevel int
}

// pooledFlateReadCloser 封装池化FlateReader以便关闭时自动归还
type pooledFlateReadCloser struct {
	fr     *gfxgo.FlateReader
	closed bool
}

// pooledFlateWriteCloser 封装池化FlateWriter以便关闭时刷出并归还
type pooledFlateWriteCloser struct {
	fw     *gfxgo.FlateWriter
	closed bool
}

// xmlEventKind 表示XML流扫描事件类型
type xmlEventKind uint8

// xmlAttr 表示零分配XML属性名值切片视图
type xmlAttr struct {
	name  []byte
	value []byte
}

// xmlNSBinding 表示零分配XML命名空间前缀与URI作用域绑定条目
type xmlNSBinding struct {
	prefix []byte
	uri    []byte
	depth  int
}

// xmlScanner 提供面向OOXML热路径的零反射字节流XML扫描器
type xmlScanner struct {
	data        []byte
	pos         int
	tagStart    int
	depth       int
	pendingPop  bool
	kind        xmlEventKind
	rawName     []byte
	local       []byte
	text        []byte
	attrs       []xmlAttr
	attrScratch [16]xmlAttr
	nsStack     []xmlNSBinding
	nsScratch   [16]xmlNSBinding
	inCDATA     bool
}

// openOPC 打开只读OPC ZIP容器并注册池化高速DEFLATE解压器
// 入参: r 随机读取器, size 输入字节总长度
// 返回: *opcPackage 只读OPC容器实例, error 打开或解析错误
func openOPC(r io.ReaderAt, size int64) (*opcPackage, error) {
	zr, err := zip.NewReader(r, size)
	if err != nil {
		return nil, err
	}
	zr.RegisterDecompressor(zip.Deflate, func(rc io.Reader) io.ReadCloser {
		return &pooledFlateReadCloser{fr: gfxgo.AcquireFlateReader(rc)}
	})
	files := make(map[string]*zip.File, len(zr.File))
	for _, f := range zr.File {
		norm := normalizeOPCPartName(f.Name)
		if norm != "" {
			files[norm] = f
		}
	}
	return &opcPackage{
		files:          files,
		relsCache:      make(map[string]map[string]opcRel),
		relsOrderCache: make(map[string][]opcRel),
	}, nil
}

// isValidCompressionLevel 判断压缩级别是否属于合法的DEFLATE级别区间
// 入参: level DEFLATE压缩级别
// 返回: bool 是否合法
func isValidCompressionLevel(level int) bool {
	return level == flate.DefaultCompression || (level >= flate.NoCompression && level <= flate.BestCompression)
}

// opcShouldStorePart 判断OPC部件是否属于已高熵压缩的媒体或归档格式，应以ZIP Store直存避免无效二次压缩
// 入参: name OPC部件路径
// 返回: bool 是否应直接Store存储
func opcShouldStorePart(name string) bool {
	ext := strings.ToLower(path.Ext(name))
	switch ext {
	case ".png", ".jpg", ".jpeg", ".gif", ".webp", ".jxl", ".jp2", ".jpx", ".jxr", ".wdp", ".hdp", ".mp3", ".mp4", ".m4a", ".m4v", ".ogg", ".opus", ".webm", ".zip", ".gz", ".woff", ".woff2":
		return true
	}
	return false
}

// newOPCWriter 创建新的OPC容器写出器
// 返回: *opcWriter OPC容器写出器实例
func newOPCWriter() *opcWriter {
	return &opcWriter{
		partIndex: make(map[string]int),
		defaults: map[string]string{
			"rels": ctRels,
			"xml":  ctXML,
		},
		partRels:         make(map[string][]opcRel),
		compressionLevel: gfxgo.FlateDefaultCompression,
	}
}

// newXMLScanner 创建零反射字节流XML扫描器
// 入参: data XML原始字节切片
// 返回: *xmlScanner XML扫描器实例
func newXMLScanner(data []byte) *xmlScanner {
	s := &xmlScanner{}
	s.reset(data)
	return s
}

// normalizeOPCPartName 将OPC部件路径归一化为小写正斜杠且无前导斜杠格式
// 入参: name 原始OPC部件路径
// 返回: string 归一化后的小写部件路径
func normalizeOPCPartName(name string) string {
	cleaned := cleanOPCPartPath(name)
	if cleaned == "" {
		return ""
	}
	return strings.ToLower(cleaned)
}

// cleanOPCPartPath 规范化OPC部件路径但保留原始大小写
// 入参: name 原始OPC部件路径
// 返回: string 规范化后的部件路径
func cleanOPCPartPath(name string) string {
	if name == "" {
		return ""
	}
	if strings.ContainsRune(name, '\\') {
		name = strings.ReplaceAll(name, "\\", "/")
	}
	for len(name) > 0 && name[0] == '/' {
		name = name[1:]
	}
	if name == "" {
		return ""
	}
	cleaned := path.Clean(name)
	if cleaned == "." || cleaned == "/" {
		return ""
	}
	for len(cleaned) > 0 && cleaned[0] == '/' {
		cleaned = cleaned[1:]
	}
	return cleaned
}

// opcRelsPathFor 返回指定部件对应的关系文件路径
// 入参: part 源部件路径，空串表示包级根关系
// 返回: string 对应的.rels关系部件路径
func opcRelsPathFor(part string) string {
	cleaned := cleanOPCPartPath(part)
	if cleaned == "" {
		return "_rels/.rels"
	}
	dir, file := path.Split(cleaned)
	return dir + "_rels/" + file + ".rels"
}

// xmlLocalNameBytes 提取XML带前缀名称的本地名切片
// 入参: name 完整XML标签或属性名字节切片
// 返回: []byte 本地名字节切片
func xmlLocalNameBytes(name []byte) []byte {
	for i := len(name) - 1; i >= 0; i-- {
		if name[i] == ':' {
			return name[i+1:]
		}
	}
	return name
}

// xmlPrefixBytes 提取XML带前缀名称的命名空间前缀切片，无前缀返回nil
// 入参: name 完整XML标签或属性名字节切片
// 返回: []byte 命名空间前缀字节切片
func xmlPrefixBytes(name []byte) []byte {
	for i := len(name) - 1; i >= 0; i-- {
		if name[i] == ':' {
			return name[:i]
		}
	}
	return nil
}

// relTypeTail 提取关系类型URI的相对后缀，返回后缀以及是否为标准relationships URI
// 入参: u 关系类型URI或名称
// 返回: string 相对后缀, bool 是否为标准relationships URI
func relTypeTail(u string) (string, bool) {
	if strings.HasPrefix(u, relPrefixTransitional) {
		return u[len(relPrefixTransitional):], true
	}
	if strings.HasPrefix(u, relPrefixStrict) {
		return u[len(relPrefixStrict):], true
	}
	const marker = "/relationships/"
	if idx := strings.Index(u, marker); idx >= 0 {
		return u[idx+len(marker):], true
	}
	if strings.Contains(u, "://") {
		return "", false
	}
	return strings.TrimPrefix(u, "/"), false
}

// matchRelType 判断两个OPC关系类型是否语义等价（兼容Transitional、Strict OOXML及后缀匹配）
// 入参: a 首个关系类型, b 目标关系类型
// 返回: bool 是否语义等价
func matchRelType(a, b string) bool {
	if a == "" || b == "" {
		return false
	}
	if a == b {
		return true
	}
	ta, isRelA := relTypeTail(a)
	tb, isRelB := relTypeTail(b)
	if ta == "" || tb == "" {
		return false
	}
	if strings.Contains(a, "://") && !isRelA {
		return false
	}
	if strings.Contains(b, "://") && !isRelB {
		return false
	}
	if ta == tb {
		return true
	}
	la := ta
	if i := strings.LastIndexByte(ta, '/'); i >= 0 {
		la = ta[i+1:]
	}
	lb := tb
	if i := strings.LastIndexByte(tb, '/'); i >= 0 {
		lb = tb[i+1:]
	}
	if (strings.IndexByte(ta, '/') < 0 || strings.IndexByte(tb, '/') < 0) && la != "" && la == lb {
		return true
	}
	return false
}

// mcKnownNamespaceSupported 判断命名空间URI是否在默认支持的OOXML扩展集合中
// 入参: prefix 命名空间前缀, uri 命名空间URI
// 返回: bool 是否受支持
func mcKnownNamespaceSupported(prefix, uri string) bool {
	return uri != "" && mcKnownSupportedURIs[uri]
}

// parseXStringEscape 解析位置pos处的ECMA-376十六进制转义序列_xHHHH_
// 入参: s 源字符串, pos 起始字节偏移
// 返回: uint16 解码后的UTF-16码元, bool 是否为有效转义序列
func parseXStringEscape(s string, pos int) (uint16, bool) {
	if pos+7 > len(s) || s[pos] != '_' || s[pos+1] != 'x' || s[pos+6] != '_' {
		return 0, false
	}
	var v uint16
	for i := 2; i < 6; i++ {
		c := s[pos+i]
		var d uint16
		switch {
		case c >= '0' && c <= '9':
			d = uint16(c - '0')
		case c >= 'A' && c <= 'F':
			d = uint16(c-'A') + 10
		case c >= 'a' && c <= 'f':
			d = uint16(c-'a') + 10
		default:
			return 0, false
		}
		v = (v << 4) | d
	}
	return v, true
}

// needsXStringEscape 判断码点是否属于需以ST_Xstring转义保护的XML 1.0非法或易失控制字符
// 入参: r 待检测Unicode码点
// 返回: bool 是否需要转义
func needsXStringEscape(r rune) bool {
	if r < 0x20 {
		return r != '\t' && r != '\n'
	}
	return r == 0xFFFE || r == 0xFFFF || (r >= 0xD800 && r <= 0xDFFF)
}

// decodeXString 按ECMA-376 ST_Xstring规范单趟解码_xHHHH_十六进制转义与UTF-16代理对
// 入参: s 待解码字符串
// 返回: string 解码后的字符串
func decodeXString(s string) string {
	if !strings.Contains(s, "_x") {
		return s
	}
	var sb strings.Builder
	sb.Grow(len(s))
	for i := 0; i < len(s); {
		if v, ok := parseXStringEscape(s, i); ok {
			if v >= 0xD800 && v <= 0xDBFF {
				if v2, ok2 := parseXStringEscape(s, i+7); ok2 && v2 >= 0xDC00 && v2 <= 0xDFFF {
					sb.WriteRune(utf16.DecodeRune(rune(v), rune(v2)))
					i += 14
					continue
				}
			}
			sb.WriteRune(rune(v))
			i += 7
			continue
		}
		r, sz := utf8.DecodeRuneInString(s[i:])
		sb.WriteRune(r)
		i += sz
	}
	return sb.String()
}

// encodeXString 按ECMA-376 ST_Xstring规范编码控制字符并转义字面_xHHHH_防歧义嵌套
// 入参: s 待编码字符串
// 返回: string 编码后的字符串
func encodeXString(s string) string {
	const hexDigits = "0123456789ABCDEF"
	need := false
	for i := 0; i < len(s); {
		if s[i] == '_' {
			if _, ok := parseXStringEscape(s, i); ok {
				need = true
				break
			}
		}
		r, sz := utf8.DecodeRuneInString(s[i:])
		if needsXStringEscape(r) {
			need = true
			break
		}
		i += sz
	}
	if !need {
		return s
	}
	var sb strings.Builder
	sb.Grow(len(s) + 16)
	for i := 0; i < len(s); {
		if s[i] == '_' {
			if _, ok := parseXStringEscape(s, i); ok {
				sb.WriteString("_x005F_")
				i++
				continue
			}
		}
		r, sz := utf8.DecodeRuneInString(s[i:])
		if needsXStringEscape(r) {
			u := uint16(r)
			sb.WriteByte('_')
			sb.WriteByte('x')
			sb.WriteByte(hexDigits[(u>>12)&0xF])
			sb.WriteByte(hexDigits[(u>>8)&0xF])
			sb.WriteByte(hexDigits[(u>>4)&0xF])
			sb.WriteByte(hexDigits[u&0xF])
			sb.WriteByte('_')
			i += sz
			continue
		}
		sb.WriteString(s[i : i+sz])
		i += sz
	}
	return sb.String()
}

// isXMLSpace 判断字节是否为XML空白字符
// 入参: b 待判定字节
// 返回: bool 是否为XML空白字符
func isXMLSpace(b byte) bool {
	return b == ' ' || b == '\t' || b == '\r' || b == '\n'
}

// decodeXMLText 高效解码XML文本或属性值中的标准与数字实体
// 入参: raw 原始XML文本字节切片
// 返回: string 实体解码后的字符串
func decodeXMLText(raw []byte) string {
	amp := bytes.IndexByte(raw, '&')
	if amp < 0 {
		return string(raw)
	}
	out := make([]byte, 0, len(raw))
	pos := 0
	for pos < len(raw) {
		idx := bytes.IndexByte(raw[pos:], '&')
		if idx < 0 {
			out = append(out, raw[pos:]...)
			break
		}
		out = append(out, raw[pos:pos+idx]...)
		pos += idx
		limit := pos + xmlMaxEntityScanLen
		if limit > len(raw) {
			limit = len(raw)
		}
		semi := -1
		for j := pos + 1; j < limit; j++ {
			c := raw[j]
			if c == ';' {
				semi = j - pos
				break
			}
			if c == '&' || c == '<' || isXMLSpace(c) {
				break
			}
		}
		if semi <= 1 {
			out = append(out, '&')
			pos++
			continue
		}
		ent := raw[pos+1 : pos+semi]
		if decoded, ok := decodeXMLEntity(ent); ok {
			out = utf8.AppendRune(out, decoded)
			pos += semi + 1
			continue
		}
		out = append(out, '&')
		pos++
	}
	return string(out)
}

// decodeXMLEntity 解析单个不含&与;的XML实体为Unicode码点
// 入参: ent 实体名称或数字引用字节切片
// 返回: rune 解码后的Unicode码点, bool 是否解码成功
func decodeXMLEntity(ent []byte) (rune, bool) {
	switch len(ent) {
	case 2:
		if ent[0] == 'l' && ent[1] == 't' {
			return '<', true
		}
		if ent[0] == 'g' && ent[1] == 't' {
			return '>', true
		}
	case 3:
		if ent[0] == 'a' && ent[1] == 'm' && ent[2] == 'p' {
			return '&', true
		}
	case 4:
		if ent[0] == 'q' && ent[1] == 'u' && ent[2] == 'o' && ent[3] == 't' {
			return '"', true
		}
		if ent[0] == 'a' && ent[1] == 'p' && ent[2] == 'o' && ent[3] == 's' {
			return '\'', true
		}
	}
	if len(ent) >= 2 && ent[0] == '#' {
		var v uint64
		var err error
		if ent[1] == 'x' || ent[1] == 'X' {
			if len(ent) < 3 {
				return 0, false
			}
			v, err = strconv.ParseUint(string(ent[2:]), 16, 32)
		} else {
			v, err = strconv.ParseUint(string(ent[1:]), 10, 32)
		}
		if err == nil && v <= utf8.MaxRune {
			return rune(v), true
		}
	}
	return 0, false
}

// appendXMLEscaped 将字符串按XML转义规则追加至目标字节缓冲并单遍过滤XML 1.0非法控制字符
// 入参: dst 目标字节缓冲, s 待转义字符串
// 返回: []byte 追加后的字节缓冲
func appendXMLEscaped(dst []byte, s string) []byte {
	last := 0
	n := len(s)
	for i := 0; i < n; i++ {
		b := s[i]
		if b >= 0x20 && b != '&' && b != '<' && b != '>' && b != '"' && b != '\'' && b != 0xEF {
			continue
		}
		if b == 0xEF {
			if i+2 < n && s[i+1] == 0xBF && (s[i+2] == 0xBE || s[i+2] == 0xBF) {
				if last < i {
					dst = append(dst, s[last:i]...)
				}
				i += 2
				last = i + 1
			}
			continue
		}
		if b < 0x20 {
			if b == '\t' || b == '\n' || b == '\r' {
				continue
			}
			if last < i {
				dst = append(dst, s[last:i]...)
			}
			last = i + 1
			continue
		}
		if last < i {
			dst = append(dst, s[last:i]...)
		}
		switch b {
		case '&':
			dst = append(dst, "&amp;"...)
		case '<':
			dst = append(dst, "&lt;"...)
		case '>':
			dst = append(dst, "&gt;"...)
		case '"':
			dst = append(dst, "&quot;"...)
		case '\'':
			dst = append(dst, "&apos;"...)
		}
		last = i + 1
	}
	if last < n {
		dst = append(dst, s[last:]...)
	}
	return dst
}

// appendXMLTag 将单个文本标签追加至目标XML缓冲
// 入参: dst 目标字节缓冲, tag 标签名称, value 标签文本值
// 返回: []byte 追加后的字节缓冲
func appendXMLTag(dst []byte, tag, value string) []byte {
	if value == "" {
		return dst
	}
	dst = append(dst, '<')
	dst = append(dst, tag...)
	dst = append(dst, '>')
	dst = appendXMLEscaped(dst, value)
	dst = append(dst, "</"...)
	dst = append(dst, tag...)
	dst = append(dst, '>')
	return dst
}

// buildRelsXML 生成OPC标准关系XML字节切片
// 入参: rels 关系条目列表
// 返回: []byte 序列化后的关系XML字节切片
func buildRelsXML(rels []opcRel) []byte {
	buf := make([]byte, 0, 128+len(rels)*128)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`...)
	for _, r := range rels {
		buf = append(buf, `<Relationship Id="`...)
		buf = appendXMLEscaped(buf, r.ID)
		buf = append(buf, `" Type="`...)
		buf = appendXMLEscaped(buf, r.Type)
		buf = append(buf, `" Target="`...)
		buf = appendXMLEscaped(buf, r.Target)
		if r.TargetMode != "" {
			buf = append(buf, `" TargetMode="`...)
			buf = appendXMLEscaped(buf, r.TargetMode)
		}
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</Relationships>`...)
	return buf
}

// buildCorePropsXML 生成OPC核心属性docProps/core.xml字节切片
// 入参: props 文档元数据属性
// 返回: []byte 序列化后的core.xml字节切片
func buildCorePropsXML(props DocProperties) []byte {
	buf := make([]byte, 0, 512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">`...)
	buf = appendXMLTag(buf, "dc:title", props.Title)
	buf = appendXMLTag(buf, "dc:subject", props.Subject)
	buf = appendXMLTag(buf, "dc:creator", props.Creator)
	buf = appendXMLTag(buf, "cp:keywords", props.Keywords)
	buf = appendXMLTag(buf, "dc:description", props.Description)
	buf = appendXMLTag(buf, "cp:lastModifiedBy", props.LastModifiedBy)
	if props.Created != "" {
		buf = append(buf, `<dcterms:created xsi:type="dcterms:W3CDTF">`...)
		buf = appendXMLEscaped(buf, props.Created)
		buf = append(buf, `</dcterms:created>`...)
	}
	if props.Modified != "" {
		buf = append(buf, `<dcterms:modified xsi:type="dcterms:W3CDTF">`...)
		buf = appendXMLEscaped(buf, props.Modified)
		buf = append(buf, `</dcterms:modified>`...)
	}
	buf = append(buf, `</cp:coreProperties>`...)
	return buf
}

// buildAppPropsXML 生成OPC扩展属性docProps/app.xml字节切片
// 入参: app 应用程序名称
// 返回: []byte 序列化后的app.xml字节切片
func buildAppPropsXML(app string) []byte {
	buf := make([]byte, 0, 256)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">`...)
	buf = appendXMLTag(buf, "Application", app)
	buf = append(buf, `</Properties>`...)
	return buf
}

// parseCustomPropsXML 解析docProps/custom.xml中的自定义属性集合
// 入参: data custom.xml原始字节切片
// 返回: []DocCustomProperty 解析后的自定义属性列表
func parseCustomPropsXML(data []byte) []DocCustomProperty {
	sc := newXMLScanner(data)
	var out []DocCustomProperty
	for sc.next() {
		if sc.kind != xmlStart || !sc.isLocal("property") {
			continue
		}
		prop := DocCustomProperty{
			Name:     sc.attrValue("name"),
			FormatID: sc.attrValue("fmtid"),
		}
		propDepth := sc.depth
		for sc.next() {
			if sc.kind == xmlEnd && sc.depth == propDepth {
				break
			}
			if sc.depth < propDepth {
				break
			}
			if sc.depth != propDepth+1 || (sc.kind != xmlStart && sc.kind != xmlSelfClose) {
				continue
			}
			vtType := string(sc.local)
			var rawVal string
			if sc.kind == xmlStart {
				rawVal = sc.readElementText()
			}
			prop.Type = vtType
			prop.Value = parseCustomPropValue(vtType, rawVal)
		}
		if prop.Name != "" || prop.Type != "" {
			out = append(out, prop)
		}
	}
	return out
}

// parseCustomPropValue 按OOXML docPropsVTypes类型将文本值转换为对应Go值
// 入参: vtType 变体类型名, raw 原始文本值
// 返回: any 转换后的属性Go值
func parseCustomPropValue(vtType, raw string) any {
	switch vtType {
	case "i4", "i1", "i2", "int":
		if v, err := strconv.ParseInt(strings.TrimSpace(raw), 10, 32); err == nil {
			return int32(v)
		}
		return raw
	case "i8":
		if v, err := strconv.ParseInt(strings.TrimSpace(raw), 10, 64); err == nil {
			return v
		}
		return raw
	case "ui1", "ui2", "ui4", "uint":
		if v, err := strconv.ParseUint(strings.TrimSpace(raw), 10, 32); err == nil {
			return uint32(v)
		}
		return raw
	case "ui8":
		if v, err := strconv.ParseUint(strings.TrimSpace(raw), 10, 64); err == nil {
			return v
		}
		return raw
	case "r8", "r4":
		if v, err := strconv.ParseFloat(strings.TrimSpace(raw), 64); err == nil {
			return v
		}
		return raw
	case "bool":
		low := strings.ToLower(strings.TrimSpace(raw))
		if low == "true" || low == "1" {
			return true
		}
		if low == "false" || low == "0" {
			return false
		}
		return raw
	case "filetime", "lpwstr", "lpstr", "bstr":
		return raw
	default:
		return raw
	}
}

// formatCustomPropValue 规范化自定义属性变体类型名并格式化XML文本值
// 入参: prop 自定义属性条目
// 返回: string 规范变体类型名, string 格式化后的XML文本值
func formatCustomPropValue(prop DocCustomProperty) (string, string) {
	vtType := strings.TrimSpace(prop.Type)
	if vtType == "" {
		switch prop.Value.(type) {
		case bool:
			vtType = "bool"
		case int, int8, int16, int32, int64, uint, uint8, uint16, uint32, uint64:
			vtType = "i4"
		case float32, float64:
			vtType = "r8"
		case time.Time:
			vtType = "filetime"
		default:
			vtType = "lpwstr"
		}
	} else {
		switch strings.ToLower(vtType) {
		case "string", "str", "text":
			vtType = "lpwstr"
		case "int", "int32", "integer":
			vtType = "i4"
		case "int64":
			vtType = "i8"
		case "float", "float64", "double":
			vtType = "r8"
		case "float32":
			vtType = "r4"
		case "bool", "boolean":
			vtType = "bool"
		case "date", "datetime", "time":
			vtType = "filetime"
		}
	}
	if prop.Value == nil {
		return vtType, ""
	}
	switch vtType {
	case "bool":
		switch v := prop.Value.(type) {
		case bool:
			if v {
				return vtType, "true"
			}
			return vtType, "false"
		case string:
			low := strings.ToLower(strings.TrimSpace(v))
			if low == "1" || low == "true" {
				return vtType, "true"
			}
			return vtType, "false"
		default:
			return vtType, fmt.Sprint(v)
		}
	case "i4":
		switch v := prop.Value.(type) {
		case int:
			return vtType, strconv.Itoa(v)
		case int8:
			return vtType, strconv.FormatInt(int64(v), 10)
		case int16:
			return vtType, strconv.FormatInt(int64(v), 10)
		case int32:
			return vtType, strconv.FormatInt(int64(v), 10)
		case int64:
			return vtType, strconv.FormatInt(v, 10)
		case uint:
			return vtType, strconv.FormatUint(uint64(v), 10)
		case uint8:
			return vtType, strconv.FormatUint(uint64(v), 10)
		case uint16:
			return vtType, strconv.FormatUint(uint64(v), 10)
		case uint32:
			return vtType, strconv.FormatUint(uint64(v), 10)
		case uint64:
			return vtType, strconv.FormatUint(v, 10)
		case float64:
			return vtType, strconv.FormatInt(int64(v), 10)
		case string:
			return vtType, strings.TrimSpace(v)
		default:
			return vtType, fmt.Sprint(v)
		}
	case "r8":
		switch v := prop.Value.(type) {
		case float64:
			return vtType, strconv.FormatFloat(v, 'g', -1, 64)
		case float32:
			return vtType, strconv.FormatFloat(float64(v), 'g', -1, 32)
		case int:
			return vtType, strconv.Itoa(v)
		case int32:
			return vtType, strconv.FormatInt(int64(v), 10)
		case int64:
			return vtType, strconv.FormatInt(v, 10)
		case string:
			return vtType, strings.TrimSpace(v)
		default:
			return vtType, fmt.Sprint(v)
		}
	case "filetime":
		switch v := prop.Value.(type) {
		case time.Time:
			return vtType, v.UTC().Format("2006-01-02T15:04:05Z")
		case string:
			return vtType, strings.TrimSpace(v)
		default:
			return vtType, fmt.Sprint(v)
		}
	default:
		if s, ok := prop.Value.(string); ok {
			return vtType, s
		}
		return vtType, fmt.Sprint(prop.Value)
	}
}

// buildCustomPropsXML 生成OPC自定义属性docProps/custom.xml字节切片
// 入参: custom 自定义属性列表
// 返回: []byte 序列化后的custom.xml字节切片
func buildCustomPropsXML(custom []DocCustomProperty) []byte {
	buf := make([]byte, 0, 256+len(custom)*128)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`...)
	pid := 2
	for _, prop := range custom {
		fmtID := strings.TrimSpace(prop.FormatID)
		if fmtID == "" {
			fmtID = customPropsDefaultFmtID
		}
		vtType, valStr := formatCustomPropValue(prop)
		buf = append(buf, `<property fmtid="`...)
		buf = appendXMLEscaped(buf, fmtID)
		buf = append(buf, `" pid="`...)
		buf = strconv.AppendInt(buf, int64(pid), 10)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, prop.Name)
		buf = append(buf, `"><vt:`...)
		buf = append(buf, vtType...)
		buf = append(buf, '>')
		buf = appendXMLEscaped(buf, valStr)
		buf = append(buf, `</vt:`...)
		buf = append(buf, vtType...)
		buf = append(buf, `></property>`...)
		pid++
	}
	buf = append(buf, `</Properties>`...)
	return buf
}

// isOPCSignaturePart 判断规范化OPC部件路径是否属于数字签名目录
// 入参: norm 归一化后的小写部件路径
// 返回: bool 是否为数字签名部件
func isOPCSignaturePart(norm string) bool {
	return strings.HasPrefix(norm, "_xmlsignatures/")
}

// isOPCSignatureRel 判断OPC关系条目是否为数字签名关系或指向数字签名部件
// 入参: srcPkg 源OPC容器, sourcePart 源部件路径, r 关系条目
// 返回: bool 是否为数字签名相关关系
func isOPCSignatureRel(srcPkg *opcPackage, sourcePart string, r opcRel) bool {
	if strings.Contains(strings.ToLower(r.Type), "digital-signature") {
		return true
	}
	if !strings.EqualFold(r.TargetMode, "External") && srcPkg != nil {
		return isOPCSignaturePart(srcPkg.resolveTarget(sourcePart, r.Target))
	}
	return false
}

// opcRelMatchesSet 判断关系类型是否命中待过滤或受管关系类型集合
// 入参: relType 关系类型URI, set 关系类型过滤集合
// 返回: bool 是否命中集合
func opcRelMatchesSet(relType string, set map[string]bool) bool {
	if len(set) == 0 {
		return false
	}
	if set[relType] {
		return true
	}
	for k, ok := range set {
		if ok && matchRelType(relType, k) {
			return true
		}
	}
	return false
}

// opcRelDedupKey 生成用于关系去重的规范化(Type,Target,TargetMode)键
// 入参: srcPkg 源OPC容器, sourcePart 源部件路径, r 关系条目
// 返回: string 规范化去重键
func opcRelDedupKey(srcPkg *opcPackage, sourcePart string, r opcRel) string {
	mode := strings.ToLower(strings.TrimSpace(r.TargetMode))
	target := r.Target
	if mode != "external" {
		if srcPkg != nil {
			target = srcPkg.resolveTarget(sourcePart, r.Target)
		} else {
			target = normalizeOPCPartName(r.Target)
		}
	}
	typeKey := r.Type
	if tail, ok := relTypeTail(r.Type); ok && tail != "" {
		typeKey = strings.ToLower(tail)
	} else {
		typeKey = strings.ToLower(r.Type)
	}
	return typeKey + "\x00" + target + "\x00" + mode
}

// mediaMIMETypeByExt 根据文件扩展名返回标准媒体MIME类型
// 入参: ext 文件扩展名
// 返回: string 标准MIME类型，未知返回空串
func mediaMIMETypeByExt(ext string) string {
	switch strings.ToLower(strings.TrimPrefix(strings.TrimSpace(ext), ".")) {
	case "png":
		return "image/png"
	case "jpg", "jpeg":
		return "image/jpeg"
	case "gif":
		return "image/gif"
	case "bmp":
		return "image/bmp"
	case "tif", "tiff":
		return "image/tiff"
	case "webp":
		return "image/webp"
	case "avif":
		return "image/avif"
	case "svg":
		return "image/svg+xml"
	case "emf":
		return "image/x-emf"
	case "wmf":
		return "image/x-wmf"
	case "wdp", "jxr", "hdp":
		return "image/vnd.ms-photo"
	case "ico":
		return "image/x-icon"
	case "mp3":
		return "audio/mpeg"
	case "wav":
		return "audio/wav"
	case "m4a":
		return "audio/mp4"
	case "ogg", "oga":
		return "audio/ogg"
	case "wma":
		return "audio/x-ms-wma"
	case "flac":
		return "audio/flac"
	case "aac":
		return "audio/aac"
	case "mp4", "m4v":
		return "video/mp4"
	case "mov":
		return "video/quicktime"
	case "wmv":
		return "video/x-ms-wmv"
	case "avi":
		return "video/x-msvideo"
	case "webm":
		return "video/webm"
	case "mkv":
		return "video/x-matroska"
	default:
		return ""
	}
}

// detectMediaExtAndMIME 按二进制魔数探测常见图像与音视频的规范扩展名与MIME类型
// 入参: data 媒体原始字节切片, fallbackExt 回退扩展名
// 返回: string 规范扩展名, string MIME内容类型
func detectMediaExtAndMIME(data []byte, fallbackExt string) (string, string) {
	fb := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(fallbackExt), "."))
	if len(data) >= 8 && bytes.Equal(data[:8], []byte{0x89, 'P', 'N', 'G', '\r', '\n', 0x1A, '\n'}) {
		return "png", "image/png"
	}
	if len(data) >= 3 && data[0] == 0xFF && data[1] == 0xD8 && data[2] == 0xFF {
		return "jpeg", "image/jpeg"
	}
	if len(data) >= 6 && (bytes.HasPrefix(data, []byte("GIF87a")) || bytes.HasPrefix(data, []byte("GIF89a"))) {
		return "gif", "image/gif"
	}
	if len(data) >= 14 && data[0] == 'B' && data[1] == 'M' {
		return "bmp", "image/bmp"
	}
	if len(data) >= 4 && data[0] == 'I' && data[1] == 'I' && data[2] == 0xBC && data[3] == 0x01 {
		return "wdp", "image/vnd.ms-photo"
	}
	if len(data) >= 4 && ((data[0] == 'I' && data[1] == 'I' && (data[2] == 0x2A || data[2] == 0x2B) && data[3] == 0x00) ||
		(data[0] == 'M' && data[1] == 'M' && data[2] == 0x00 && (data[3] == 0x2A || data[3] == 0x2B))) {
		return "tiff", "image/tiff"
	}
	if len(data) >= 12 && bytes.Equal(data[:4], []byte("RIFF")) {
		switch string(data[8:12]) {
		case "WEBP":
			return "webp", "image/webp"
		case "WAVE":
			return "wav", "audio/wav"
		case "AVI ":
			return "avi", "video/x-msvideo"
		}
	}
	if len(data) >= 12 && bytes.Equal(data[4:8], []byte("ftyp")) {
		boxSize := int(binary.BigEndian.Uint32(data[0:4]))
		if boxSize < 12 || boxSize > len(data) {
			boxSize = len(data)
		}
		if boxSize > 64 {
			boxSize = 64
		}
		major := string(data[8:12])
		hasBrand := func(target string) bool {
			if major == target {
				return true
			}
			for off := 16; off+4 <= boxSize; off += 4 {
				if string(data[off:off+4]) == target {
					return true
				}
			}
			return false
		}
		if hasBrand("avif") || hasBrand("avis") {
			return "avif", "image/avif"
		}
		if hasBrand("qt  ") {
			return "mov", "video/quicktime"
		}
		if hasBrand("M4A ") || hasBrand("m4a ") {
			return "m4a", "audio/mp4"
		}
		if fb == "m4a" {
			return "m4a", "audio/mp4"
		}
		if fb == "mov" {
			return "mov", "video/quicktime"
		}
		return "mp4", "video/mp4"
	}
	if len(data) >= 44 && binary.LittleEndian.Uint32(data[0:4]) == 1 && bytes.Equal(data[40:44], []byte(" EMF")) {
		return "emf", "image/x-emf"
	}
	if (len(data) >= 22 && binary.LittleEndian.Uint32(data[0:4]) == 0x9AC6CDD7) ||
		(len(data) >= 18 && (binary.LittleEndian.Uint16(data[0:2]) == 1 || binary.LittleEndian.Uint16(data[0:2]) == 2) &&
			binary.LittleEndian.Uint16(data[2:4]) == 9 &&
			(binary.LittleEndian.Uint16(data[4:6]) == 0x0100 || binary.LittleEndian.Uint16(data[4:6]) == 0x0300)) {
		return "wmf", "image/x-wmf"
	}
	if len(data) >= 16 && bytes.Equal(data[:16], asfHeaderGUID[:]) {
		if fb == "wma" {
			return "wma", "audio/x-ms-wma"
		}
		if fb == "wmv" {
			return "wmv", "video/x-ms-wmv"
		}
		scanLen := len(data)
		if scanLen > 4096 {
			scanLen = 4096
		}
		if bytes.Contains(data[:scanLen], asfVideoStreamGUID[:]) {
			return "wmv", "video/x-ms-wmv"
		}
		return "wma", "audio/x-ms-wma"
	}
	if len(data) >= 4 && bytes.Equal(data[:4], []byte("OggS")) {
		return "ogg", "audio/ogg"
	}
	if len(data) >= 3 && bytes.Equal(data[:3], []byte("ID3")) {
		return "mp3", "audio/mpeg"
	}
	if len(data) >= 2 && data[0] == 0xFF && (data[1]&0xE0) == 0xE0 && (data[1]&0x18) != 0x08 && (data[1]&0x06) != 0x00 {
		return "mp3", "audio/mpeg"
	}
	trimmed := bytes.TrimPrefix(data, []byte{0xEF, 0xBB, 0xBF})
	trimmed = bytes.TrimSpace(trimmed)
	if len(trimmed) >= 4 && trimmed[0] == '<' {
		head := trimmed
		if len(head) > 1024 {
			head = head[:1024]
		}
		low := bytes.ToLower(head)
		if bytes.HasPrefix(low, []byte("<svg")) || bytes.Contains(low, []byte("<svg")) {
			return "svg", "image/svg+xml"
		}
	}
	if fb != "" {
		if m := mediaMIMETypeByExt(fb); m != "" {
			return fb, m
		}
		return fb, "application/octet-stream"
	}
	return "bin", "application/octet-stream"
}

// formatFromContentType 根据OOXML内容类型识别文档格式
// 入参: ct 部件MIME内容类型
// 返回: string 文档格式标识（docx/xlsx/pptx），无法识别返回空串
func formatFromContentType(ct string) string {
	low := strings.ToLower(ct)
	switch {
	case strings.Contains(low, "wordprocessingml.document.main"),
		strings.Contains(low, "wordprocessingml.template.main"),
		strings.Contains(low, "ms-word.document.macroenabled.main"),
		strings.Contains(low, "ms-word.template.macroenabledtemplate.main"):
		return "docx"
	case strings.Contains(low, "spreadsheetml.sheet.main"),
		strings.Contains(low, "spreadsheetml.template.main"),
		strings.Contains(low, "ms-excel.sheet.macroenabled.main"),
		strings.Contains(low, "ms-excel.template.macroenabled.main"):
		return "xlsx"
	case strings.Contains(low, "presentationml.presentation.main"),
		strings.Contains(low, "presentationml.template.main"),
		strings.Contains(low, "presentationml.slideshow.main"),
		strings.Contains(low, "ms-powerpoint.presentation.macroenabled.main"),
		strings.Contains(low, "ms-powerpoint.template.macroenabled.main"),
		strings.Contains(low, "ms-powerpoint.slideshow.macroenabled.main"):
		return "pptx"
	}
	return ""
}

// emuToPt 将EMU单位转换为PostScript磅值
// 入参: emu EMU长度值
// 返回: float64 对应的磅值
func emuToPt(emu float64) float64 {
	return emu / emuPerPt
}

// ptToEMU 将PostScript磅值四舍五入转换为DrawingML整数EMU单位
// 入参: pt 磅值长度
// 返回: int64 对应的整数EMU值
func ptToEMU(pt float64) int64 {
	return int64(math.Round(pt * emuPerPt))
}

// formatHexRGB 将gfxgo.Color格式化为6位大写十六进制RRGGBB字符串
// 入参: c RGBA颜色值
// 返回: string 6位大写十六进制RGB字符串
func formatHexRGB(c gfxgo.Color) string {
	r := uint8(math.Round(clamp01(float64(c.R)) * 255.0))
	g := uint8(math.Round(clamp01(float64(c.G)) * 255.0))
	b := uint8(math.Round(clamp01(float64(c.B)) * 255.0))
	const hexDigits = "0123456789ABCDEF"
	var out [6]byte
	out[0] = hexDigits[r>>4]
	out[1] = hexDigits[r&0x0F]
	out[2] = hexDigits[g>>4]
	out[3] = hexDigits[g&0x0F]
	out[4] = hexDigits[b>>4]
	out[5] = hexDigits[b&0x0F]
	return string(out[:])
}

// normalizeImageExtAndCT 基于魔数与回退扩展名规范化图像扩展名与MIME内容类型，默认回退png
// 入参: data 图像原始字节切片, fallbackExt 回退扩展名
// 返回: string 规范图像扩展名, string MIME内容类型
func normalizeImageExtAndCT(data []byte, fallbackExt string) (ext string, contentType string) {
	ext, contentType = detectMediaExtAndMIME(data, fallbackExt)
	if ext == "jpg" {
		ext = "jpeg"
	} else if ext == "tif" {
		ext = "tiff"
	}
	if ext == "" || ext == "bin" || contentType == "" || contentType == "application/octet-stream" {
		return "png", "image/png"
	}
	return ext, contentType
}

// twipsToPt 将Twips单位转换为PostScript磅值
// 入参: twips Twips长度值
// 返回: float64 对应的磅值
func twipsToPt(twips float64) float64 {
	return twips / twipsPerPt
}

// halfPtToPt 将半磅单位转换为PostScript磅值
// 入参: hp 半磅值
// 返回: float64 对应的磅值
func halfPtToPt(hp float64) float64 {
	return hp / halfPtPerPt
}

// parseIntBytes 从字节切片快速解析十进制有符号整数
// 入参: b 十进制整数字节切片
// 返回: int64 解析后的整数值, bool 是否解析成功
func parseIntBytes(b []byte) (int64, bool) {
	b = bytes.TrimSpace(b)
	if len(b) == 0 {
		return 0, false
	}
	v, err := strconv.ParseInt(string(b), 10, 64)
	return v, err == nil
}

// parseFloatBytes 从字节切片快速解析浮点数
// 入参: b 浮点数字节切片
// 返回: float64 解析后的浮点数值, bool 是否解析成功
func parseFloatBytes(b []byte) (float64, bool) {
	b = bytes.TrimSpace(b)
	if len(b) == 0 {
		return 0, false
	}
	v, err := strconv.ParseFloat(string(b), 64)
	return v, err == nil
}

// upsertOPCRel 按ID更新或追加OPC关系条目
// 入参: rels 现有关系列表, rel 待插入或更新的关系条目
// 返回: []opcRel 更新后的关系列表
func upsertOPCRel(rels []opcRel, rel opcRel) []opcRel {
	if rel.ID != "" {
		for i := range rels {
			if rels[i].ID == rel.ID {
				rels[i] = rel
				return rels
			}
		}
	}
	return append(rels, rel)
}

// isZero 判断文档核心、扩展与自定义元数据属性是否全部为空
// 返回: bool 是否全为空
func (p DocProperties) isZero() bool {
	return p.Title == "" && p.Subject == "" && p.Creator == "" && p.Keywords == "" &&
		p.Description == "" && p.LastModifiedBy == "" && p.Created == "" &&
		p.Modified == "" && p.Application == "" && len(p.Custom) == 0
}

// Read 从池化FlateReader读取解压后字节
// 入参: b 目标接收缓冲区
// 返回: int 实际读取字节数, error 读取或EOF错误
func (p *pooledFlateReadCloser) Read(b []byte) (int, error) {
	return p.fr.Read(b)
}

// Close 关闭并归还FlateReader至gfxgo复用池
// 返回: error 关闭错误
func (p *pooledFlateReadCloser) Close() error {
	if p.closed {
		return nil
	}
	p.closed = true
	err := p.fr.Close()
	gfxgo.ReleaseFlateReader(p.fr)
	p.fr = nil
	return err
}

// Write 将未压缩字节写入池化FlateWriter
// 入参: b 待压缩字节切片
// 返回: int 实际写入字节数, error 写入错误
func (p *pooledFlateWriteCloser) Write(b []byte) (int, error) {
	return p.fw.Write(b)
}

// Close 结束DEFLATE流并归还FlateWriter至gfxgo复用池
// 返回: error 刷出或关闭错误
func (p *pooledFlateWriteCloser) Close() error {
	if p.closed {
		return nil
	}
	p.closed = true
	err := p.fw.Close()
	gfxgo.ReleaseFlateWriter(p.fw)
	p.fw = nil
	return err
}

// warn 在配置诊断回调时发射OPC解析非致命诊断
// 入参: stage 处理阶段名, code 诊断错误码, part 相关部件路径, msg 诊断详情
func (p *opcPackage) warn(stage, code, part, msg string) {
	if p == nil || p.warning == nil {
		return
	}
	p.warning(Diagnostic{
		Stage:   stage,
		Code:    code,
		Part:    part,
		Message: msg,
	})
}

// hasPart 判断OPC容器是否包含指定路径部件
// 入参: name 部件路径
// 返回: bool 是否存在该部件
func (p *opcPackage) hasPart(name string) bool {
	_, ok := p.files[normalizeOPCPartName(name)]
	return ok
}

// partNames 返回OPC容器内去重排序后的全部部件路径列表
// 返回: []string 排序后的部件路径列表
func (p *opcPackage) partNames() []string {
	names := make([]string, 0, len(p.files))
	for _, f := range p.files {
		if cleaned := cleanOPCPartPath(f.Name); cleaned != "" {
			names = append(names, cleaned)
		}
	}
	sort.Strings(names)
	return names
}

// listParts 返回排好序的全部非[Content_Types].xml、非.rels部件路径列表
// 返回: []string 过滤并排序后的业务部件路径列表
func (p *opcPackage) listParts() []string {
	names := make([]string, 0, len(p.files))
	for _, f := range p.files {
		cleaned := cleanOPCPartPath(f.Name)
		if cleaned == "" {
			continue
		}
		norm := strings.ToLower(cleaned)
		if norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") {
			continue
		}
		names = append(names, cleaned)
	}
	sort.Strings(names)
	return names
}

// openPart 打开指定路径部件的流式只读解压流
// 入参: name 部件路径
// 返回: io.ReadCloser 部件只读解压流, error 查找或解压打开错误
func (p *opcPackage) openPart(name string) (io.ReadCloser, error) {
	f, ok := p.files[normalizeOPCPartName(name)]
	if !ok {
		return nil, ErrPartNotFound
	}
	return f.Open()
}

// partOverrideContentType 查询指定部件在原包[Content_Types].xml中的显式Override内容类型
// 入参: name 部件路径
// 返回: string 显式Override内容类型，未声明返回空串
func (p *opcPackage) partOverrideContentType(name string) string {
	p.ensureContentTypes()
	return p.contentTypes[normalizeOPCPartName(name)]
}

// defaultContentTypes 返回原包[Content_Types].xml中的默认扩展名内容类型映射副本
// 返回: map[string]string 扩展名到MIME类型映射副本
func (p *opcPackage) defaultContentTypes() map[string]string {
	p.ensureContentTypes()
	out := make(map[string]string, len(p.defaultTypes))
	for k, v := range p.defaultTypes {
		out[k] = v
	}
	return out
}

// partRelsList 按原序返回指定部件的全部关系列表（空串表示包根_rels/.rels）
// 入参: part 源部件路径，空串表示根级关系
// 返回: []opcRel 原序关系条目列表, error 读取关系错误
func (p *opcPackage) partRelsList(part string) ([]opcRel, error) {
	if _, err := p.relsFor(part); err != nil {
		return nil, err
	}
	key := normalizeOPCPartName(part)
	p.relsMu.RLock()
	ordered := p.relsOrderCache[key]
	p.relsMu.RUnlock()
	if len(ordered) == 0 {
		return nil, nil
	}
	out := make([]opcRel, len(ordered))
	copy(out, ordered)
	return out, nil
}

// readPart 读取指定路径部件的完整字节内容，初始预分配上限封顶为4MB以防恶意ZIP头诱发OOM
// 入参: name 部件路径
// 返回: []byte 部件完整字节内容, error 查找或读取错误
func (p *opcPackage) readPart(name string) ([]byte, error) {
	f, ok := p.files[normalizeOPCPartName(name)]
	if !ok {
		return nil, ErrPartNotFound
	}
	rc, err := f.Open()
	if err != nil {
		return nil, err
	}
	defer rc.Close()
	if f.UncompressedSize64 > 0 {
		initCap := int(min(f.UncompressedSize64, uint64(opcReadPartMaxInitCap)))
		buf := make([]byte, 0, initCap)
		var tmp [32768]byte
		for {
			n, rerr := rc.Read(tmp[:])
			if n > 0 {
				buf = append(buf, tmp[:n]...)
			}
			if rerr == io.EOF {
				return buf, nil
			}
			if rerr != nil {
				return nil, rerr
			}
		}
	}
	return io.ReadAll(rc)
}

// ensureContentTypes 延迟解析[Content_Types].xml并缓存默认及覆盖类型表
func (p *opcPackage) ensureContentTypes() {
	p.ctOnce.Do(func() {
		p.contentTypes = make(map[string]string)
		p.defaultTypes = make(map[string]string)
		data, err := p.readPart("[Content_Types].xml")
		if err != nil {
			p.warn("opc", "missingPart", "[Content_Types].xml", err.Error())
			return
		}
		sc := newXMLScanner(data)
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			if sc.isLocal("Override") {
				pn := normalizeOPCPartName(sc.attrValue("PartName"))
				ct := sc.attrValue("ContentType")
				if pn != "" && ct != "" {
					p.contentTypes[pn] = ct
				}
			} else if sc.isLocal("Default") {
				ext := strings.ToLower(strings.TrimPrefix(sc.attrValue("Extension"), "."))
				ct := sc.attrValue("ContentType")
				if ext != "" && ct != "" {
					p.defaultTypes[ext] = ct
				}
			}
		}
	})
}

// contentType 查询指定部件的MIME内容类型
// 入参: part 部件路径
// 返回: string MIME内容类型
func (p *opcPackage) contentType(part string) string {
	p.ensureContentTypes()
	norm := normalizeOPCPartName(part)
	if ct, ok := p.contentTypes[norm]; ok {
		return ct
	}
	ext := strings.TrimPrefix(path.Ext(norm), ".")
	return p.defaultTypes[ext]
}

// detectFormat 根据[Content_Types].xml与根关系识别docx/xlsx/pptx格式
// 返回: string 识别到的文档格式标识
func (p *opcPackage) detectFormat() string {
	p.ensureContentTypes()
	for _, ct := range p.contentTypes {
		if f := formatFromContentType(ct); f != "" {
			return f
		}
	}
	if rels, err := p.relsFor(""); err == nil {
		for _, r := range rels {
			if matchRelType(r.Type, relTypeOfficeDocument) {
				target := p.resolveTarget("", r.Target)
				if f := formatFromContentType(p.contentType(target)); f != "" {
					return f
				}
				switch {
				case strings.HasPrefix(target, "word/"):
					return "docx"
				case strings.HasPrefix(target, "xl/"):
					return "xlsx"
				case strings.HasPrefix(target, "ppt/"):
					return "pptx"
				}
			}
		}
	}
	switch {
	case p.hasPart("word/document.xml"):
		return "docx"
	case p.hasPart("xl/workbook.xml"):
		return "xlsx"
	case p.hasPart("ppt/presentation.xml"):
		return "pptx"
	}
	return ""
}

// relsFor 解析并缓存指定部件的关系映射表（以关系ID为键）
// 入参: part 源部件路径，空串表示根级关系
// 返回: map[string]opcRel 关系ID到关系条目映射, error 读取关系错误
func (p *opcPackage) relsFor(part string) (map[string]opcRel, error) {
	key := normalizeOPCPartName(part)
	p.relsMu.RLock()
	if cached, ok := p.relsCache[key]; ok {
		p.relsMu.RUnlock()
		return cached, nil
	}
	p.relsMu.RUnlock()
	relsPath := opcRelsPathFor(key)
	data, err := p.readPart(relsPath)
	rels := make(map[string]opcRel)
	var ordered []opcRel
	if err != nil {
		if !errors.Is(err, ErrPartNotFound) {
			return nil, err
		}
		if key == "" {
			p.warn("opc", "missingPart", relsPath, err.Error())
		}
		p.relsMu.Lock()
		p.relsCache[key] = rels
		p.relsOrderCache[key] = nil
		p.relsMu.Unlock()
		return rels, nil
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("Relationship") {
			r := opcRel{
				ID:         sc.attrValue("Id"),
				Type:       sc.attrValue("Type"),
				Target:     sc.attrValue("Target"),
				TargetMode: sc.attrValue("TargetMode"),
			}
			if r.ID != "" {
				rels[r.ID] = r
				ordered = append(ordered, r)
			}
		}
	}
	p.relsMu.Lock()
	p.relsCache[key] = rels
	p.relsOrderCache[key] = ordered
	p.relsMu.Unlock()
	return rels, nil
}

// relsByType 按关系类型查询指定部件的所有匹配关系（兼容Transitional与Strict OOXML）
// 入参: part 源部件路径, relType 目标关系类型URI
// 返回: []opcRel 匹配的关系列表, error 读取关系错误
func (p *opcPackage) relsByType(part, relType string) ([]opcRel, error) {
	rels, err := p.relsFor(part)
	if err != nil {
		return nil, err
	}
	var out []opcRel
	for _, r := range rels {
		if matchRelType(r.Type, relType) {
			out = append(out, r)
		}
	}
	if len(out) > 1 {
		sort.Slice(out, func(i, j int) bool { return out[i].ID < out[j].ID })
	}
	return out, nil
}

// firstRelByType 按关系类型返回指定部件的首条匹配关系（兼容Transitional与Strict OOXML）
// 入参: part 源部件路径, relType 目标关系类型URI
// 返回: opcRel 命中的首条关系条目, bool 是否匹配成功
func (p *opcPackage) firstRelByType(part, relType string) (opcRel, bool) {
	rels, err := p.relsFor(part)
	if err != nil {
		return opcRel{}, false
	}
	var exact, matched opcRel
	hasExact, hasMatch := false, false
	for _, r := range rels {
		if r.Type == relType {
			if !hasExact || r.ID < exact.ID {
				exact = r
				hasExact = true
			}
		} else if matchRelType(r.Type, relType) {
			if !hasMatch || r.ID < matched.ID {
				matched = r
				hasMatch = true
			}
		}
	}
	if hasExact {
		return exact, true
	}
	if hasMatch {
		return matched, true
	}
	return opcRel{}, false
}

// resolveTarget 相对源部件路径解析目标路径并规范化处理上级目录引用
// 入参: part 源部件路径, target 相对或绝对目标路径
// 返回: string 归一化后的目标部件路径
func (p *opcPackage) resolveTarget(part, target string) string {
	if target == "" {
		return ""
	}
	if strings.ContainsRune(target, '\\') {
		target = strings.ReplaceAll(target, "\\", "/")
	}
	if target[0] == '/' {
		return normalizeOPCPartName(target)
	}
	normPart := normalizeOPCPartName(part)
	if normPart == "" {
		return normalizeOPCPartName(target)
	}
	dir := path.Dir(normPart)
	if dir == "." || dir == "/" {
		return normalizeOPCPartName(target)
	}
	return normalizeOPCPartName(dir + "/" + target)
}

// resolveRel 按源部件与关系ID解析目标路径或外部链接
// 入参: part 源部件路径, rid 关系ID
// 返回: string 目标部件路径或外部链接, bool 是否解析成功
func (p *opcPackage) resolveRel(part, rid string) (string, bool) {
	rels, err := p.relsFor(part)
	if err != nil {
		return "", false
	}
	r, ok := rels[rid]
	if !ok {
		return "", false
	}
	if strings.EqualFold(r.TargetMode, "External") {
		return r.Target, true
	}
	return p.resolveTarget(part, r.Target), true
}

// properties 解析并缓存docProps/core.xml、docProps/app.xml与docProps/custom.xml文档元数据
// 返回: DocProperties 文档元数据属性
func (p *opcPackage) properties() DocProperties {
	p.propsOnce.Do(func() {
		corePath := "docProps/core.xml"
		appPath := "docProps/app.xml"
		customPath := "docProps/custom.xml"
		hasCoreRel := false
		hasAppRel := false
		hasCustomRel := false
		if rels, err := p.relsFor(""); err == nil {
			for _, r := range rels {
				if matchRelType(r.Type, relTypeCoreProps) {
					corePath = p.resolveTarget("", r.Target)
					hasCoreRel = true
				} else if matchRelType(r.Type, relTypeExtProps) {
					appPath = p.resolveTarget("", r.Target)
					hasAppRel = true
				} else if matchRelType(r.Type, relTypeCustomProps) {
					customPath = p.resolveTarget("", r.Target)
					hasCustomRel = true
				}
			}
		}
		if data, err := p.readPart(corePath); err == nil {
			sc := newXMLScanner(data)
			for sc.next() {
				if sc.kind != xmlStart {
					continue
				}
				switch string(sc.local) {
				case "title":
					p.props.Title = sc.readElementText()
				case "subject":
					p.props.Subject = sc.readElementText()
				case "creator":
					p.props.Creator = sc.readElementText()
				case "keywords":
					p.props.Keywords = sc.readElementText()
				case "description":
					p.props.Description = sc.readElementText()
				case "lastModifiedBy":
					p.props.LastModifiedBy = sc.readElementText()
				case "created":
					p.props.Created = sc.readElementText()
				case "modified":
					p.props.Modified = sc.readElementText()
				}
			}
		} else if hasCoreRel {
			p.warn("opc", "missingPart", corePath, err.Error())
		}
		if data, err := p.readPart(appPath); err == nil {
			sc := newXMLScanner(data)
			for sc.next() {
				if sc.kind == xmlStart && sc.isLocal("Application") {
					p.props.Application = sc.readElementText()
					break
				}
			}
		} else if hasAppRel {
			p.warn("opc", "missingPart", appPath, err.Error())
		}
		if data, err := p.readPart(customPath); err == nil {
			p.props.Custom = parseCustomPropsXML(data)
		} else if hasCustomRel {
			p.warn("opc", "missingPart", customPath, err.Error())
		}
	})
	return p.props
}

// addPart 向OPC写出器添加或更新部件数据与内容类型
// 入参: name 部件路径, contentType MIME内容类型, data 部件字节内容
func (w *opcWriter) addPart(name, contentType string, data []byte) {
	cleaned := cleanOPCPartPath(name)
	if cleaned == "" {
		return
	}
	key := strings.ToLower(cleaned)
	if idx, exists := w.partIndex[key]; exists {
		w.parts[idx] = opcWriterPart{name: cleaned, contentType: contentType, data: data}
		return
	}
	w.partIndex[key] = len(w.parts)
	w.parts = append(w.parts, opcWriterPart{name: cleaned, contentType: contentType, data: data})
}

// addRootRel 向OPC写出器添加根级关系条目
// 入参: id 关系ID, relType 关系类型URI, target 目标路径
func (w *opcWriter) addRootRel(id, relType, target string) {
	w.rootRels = append(w.rootRels, opcRel{ID: id, Type: relType, Target: target})
}

// addPartRel 向OPC写出器添加指定部件的局部关系条目
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径
func (w *opcWriter) addPartRel(part, id, relType, target string) {
	cleaned := cleanOPCPartPath(part)
	w.partRels[cleaned] = append(w.partRels[cleaned], opcRel{ID: id, Type: relType, Target: target})
}

// addPartRelWithMode 向OPC写出器添加带可选TargetMode的部件局部关系条目
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径或外部链接, targetMode 目标模式
func (w *opcWriter) addPartRelWithMode(part, id, relType, target, targetMode string) {
	cleaned := cleanOPCPartPath(part)
	w.partRels[cleaned] = append(w.partRels[cleaned], opcRel{ID: id, Type: relType, Target: target, TargetMode: targetMode})
}

// setCompressionLevel 设置OPC写出器使用的DEFLATE压缩级别（仅有效级别生效）
// 入参: level DEFLATE压缩级别
func (w *opcWriter) setCompressionLevel(level int) {
	if w == nil || !isValidCompressionLevel(level) {
		return
	}
	w.compressionLevel = level
}

// applyExtra 应用通过WriteOption挂载的压缩级别、自定义内容类型、额外部件与自定义关系
// 入参: cfg 内部写出配置
func (w *opcWriter) applyExtra(cfg writeConfig) {
	if cfg.hasCompressionLevel {
		w.setCompressionLevel(cfg.compressionLevel)
	}
	for _, ct := range cfg.extraContentTypes {
		w.setDefaultContentType(ct.ext, ct.contentType)
	}
	for _, ep := range cfg.extraParts {
		w.addPart(ep.Path, ep.ContentType, ep.Data)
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
}

// hasPart 判断OPC写出器是否已写入指定路径部件
// 入参: name 部件路径
// 返回: bool 是否已存在该部件
func (w *opcWriter) hasPart(name string) bool {
	_, ok := w.partIndex[normalizeOPCPartName(name)]
	return ok
}

// copyPreservedParts 从源OPC容器增量透传全部未受管部件、其局部关系、默认类型与根级关系并自动清除数字签名
// 入参: srcPkg 源OPC容器, managedParts 已受管部件路径集合, managedRootRelTypes 已受管根级关系类型集合
// 返回: error 读取源部件或合并关系错误
func (w *opcWriter) copyPreservedParts(srcPkg *opcPackage, managedParts map[string]bool, managedRootRelTypes map[string]bool) error {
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
		if managedNorm[norm] || w.hasPart(norm) {
			continue
		}
		data, err := srcPkg.readPart(part)
		if err != nil {
			return err
		}
		ct := srcPkg.partOverrideContentType(part)
		if ct == "" {
			ext := strings.TrimPrefix(path.Ext(norm), ".")
			if _, ok := w.defaults[ext]; !ok {
				ct = srcPkg.contentType(part)
			}
		}
		w.addPart(part, ct, data)
		if err := w.mergePreservedPartRels(srcPkg, part, nil); err != nil {
			return err
		}
	}
	return w.mergePreservedPartRels(srcPkg, "", managedRootRelTypes)
}

// mergePreservedPartRels 将源OPC容器中指定部件原有关系（过滤指定类型与数字签名并去重）合并至写出器
// 入参: srcPkg 源OPC容器, partName 源部件路径，空串表示根级关系, skipRelTypes 需过滤的关系类型集合
// 返回: error 读取源关系错误
func (w *opcWriter) mergePreservedPartRels(srcPkg *opcPackage, partName string, skipRelTypes map[string]bool) error {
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

// setDefaultContentType 设置扩展名默认MIME内容类型
// 入参: ext 文件扩展名, contentType MIME内容类型
func (w *opcWriter) setDefaultContentType(ext, contentType string) {
	key := strings.ToLower(strings.TrimPrefix(ext, "."))
	if key != "" && contentType != "" {
		w.defaults[key] = contentType
	}
}

// setProperties 设置待写入的文档元数据属性
// 入参: props 文档元数据属性
func (w *opcWriter) setProperties(props DocProperties) {
	w.props = props
	w.hasProps = true
}

// writeTo 将完整OPC容器以高速池化DEFLATE流写出至目标Writer
// 入参: out 目标输出流
// 返回: error 压缩或写出错误
func (w *opcWriter) writeTo(out io.Writer) error {
	parts := make([]opcWriterPart, len(w.parts))
	copy(parts, w.parts)
	partExists := make(map[string]bool, len(parts)+2)
	for _, pt := range parts {
		partExists[strings.ToLower(pt.name)] = true
	}
	rootRels := make([]opcRel, len(w.rootRels))
	copy(rootRels, w.rootRels)
	if w.hasProps {
		usedIDs := make(map[string]bool, len(rootRels)+3)
		hasCoreRel := false
		hasAppRel := false
		hasCustomRel := false
		for _, r := range rootRels {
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
		if !partExists["docprops/core.xml"] {
			parts = append(parts, opcWriterPart{
				name:        "docProps/core.xml",
				contentType: ctCoreProps,
				data:        buildCorePropsXML(w.props),
			})
			partExists["docprops/core.xml"] = true
			if !hasCoreRel {
				rootRels = append(rootRels, opcRel{ID: nextRID(), Type: relTypeCoreProps, Target: "docProps/core.xml"})
			}
		}
		if w.props.Application != "" && !partExists["docprops/app.xml"] {
			parts = append(parts, opcWriterPart{
				name:        "docProps/app.xml",
				contentType: ctExtProps,
				data:        buildAppPropsXML(w.props.Application),
			})
			partExists["docprops/app.xml"] = true
			if !hasAppRel {
				rootRels = append(rootRels, opcRel{ID: nextRID(), Type: relTypeExtProps, Target: "docProps/app.xml"})
			}
		}
		if len(w.props.Custom) > 0 && !partExists["docprops/custom.xml"] {
			parts = append(parts, opcWriterPart{
				name:        "docProps/custom.xml",
				contentType: ctCustomProps,
				data:        buildCustomPropsXML(w.props.Custom),
			})
			partExists["docprops/custom.xml"] = true
			if !hasCustomRel {
				rootRels = append(rootRels, opcRel{ID: nextRID(), Type: relTypeCustomProps, Target: "docProps/custom.xml"})
			}
		}
	}
	ctBuf := make([]byte, 0, 256+len(parts)*96)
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
	for _, pt := range parts {
		if pt.contentType == "" {
			continue
		}
		ctBuf = append(ctBuf, `<Override PartName="/`...)
		ctBuf = appendXMLEscaped(ctBuf, pt.name)
		ctBuf = append(ctBuf, `" ContentType="`...)
		ctBuf = appendXMLEscaped(ctBuf, pt.contentType)
		ctBuf = append(ctBuf, `"/>`...)
	}
	ctBuf = append(ctBuf, `</Types>`...)
	level := w.compressionLevel
	if !isValidCompressionLevel(level) {
		level = gfxgo.FlateDefaultCompression
	}
	zw := zip.NewWriter(out)
	zw.RegisterCompressor(zip.Deflate, func(dst io.Writer) (io.WriteCloser, error) {
		return &pooledFlateWriteCloser{fw: gfxgo.AcquireFlateWriter(dst, level)}, nil
	})
	writeEntry := func(name string, payload []byte) error {
		var ew io.Writer
		var err error
		if level == flate.NoCompression || opcShouldStorePart(name) {
			ew, err = zw.CreateHeader(&zip.FileHeader{Name: name, Method: zip.Store})
		} else {
			ew, err = zw.Create(name)
		}
		if err != nil {
			return err
		}
		_, err = ew.Write(payload)
		return err
	}
	if err := writeEntry("[Content_Types].xml", ctBuf); err != nil {
		_ = zw.Close()
		return err
	}
	if len(rootRels) > 0 {
		if err := writeEntry("_rels/.rels", buildRelsXML(rootRels)); err != nil {
			_ = zw.Close()
			return err
		}
	}
	for _, pt := range parts {
		if err := writeEntry(pt.name, pt.data); err != nil {
			_ = zw.Close()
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
		if err := writeEntry(opcRelsPathFor(rp), buildRelsXML(rels)); err != nil {
			_ = zw.Close()
			return err
		}
	}
	return zw.Close()
}

// reset 重置XML扫描器至新的输入字节切片
// 入参: data XML原始字节切片
func (s *xmlScanner) reset(data []byte) {
	if len(data) >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF {
		data = data[3:]
	}
	s.data = data
	s.pos = 0
	s.tagStart = 0
	s.depth = 0
	s.pendingPop = false
	s.kind = xmlEOF
	s.rawName = nil
	s.local = nil
	s.text = nil
	s.attrs = s.attrScratch[:0]
	s.nsStack = s.nsScratch[:0]
	s.inCDATA = false
}

// popNSScope 弹出当前结束元素深度的全部命名空间绑定
func (s *xmlScanner) popNSScope() {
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

// next 推进扫描器到下一个XML事件节点
// 返回: bool 是否读取到下一个事件
func (s *xmlScanner) next() bool {
	if s.pendingPop {
		s.popNSScope()
	}
	data := s.data
	n := len(data)
	for s.pos < n {
		if data[s.pos] != '<' {
			start := s.pos
			lt := bytes.IndexByte(data[start:], '<')
			if lt < 0 {
				s.pos = n
			} else {
				s.pos = start + lt
			}
			s.tagStart = start
			s.kind = xmlText
			s.rawName = nil
			s.local = nil
			s.text = data[start:s.pos]
			s.attrs = s.attrScratch[:0]
			s.inCDATA = false
			return true
		}
		if s.pos+3 < n && data[s.pos+1] == '!' && data[s.pos+2] == '-' && data[s.pos+3] == '-' {
			end := bytes.Index(data[s.pos+4:], []byte("-->"))
			if end < 0 {
				s.pos = n
				break
			}
			s.pos += 4 + end + 3
			continue
		}
		if s.pos+8 < n && data[s.pos+1] == '!' && bytes.HasPrefix(data[s.pos+2:], []byte("[CDATA[")) {
			s.tagStart = s.pos
			contentStart := s.pos + 9
			end := bytes.Index(data[contentStart:], []byte("]]>"))
			if end < 0 {
				s.text = data[contentStart:]
				s.pos = n
			} else {
				s.text = data[contentStart : contentStart+end]
				s.pos = contentStart + end + 3
			}
			s.kind = xmlText
			s.rawName = nil
			s.local = nil
			s.attrs = s.attrScratch[:0]
			s.inCDATA = true
			return true
		}
		if s.pos+1 < n && data[s.pos+1] == '?' {
			end := bytes.Index(data[s.pos+2:], []byte("?>"))
			if end < 0 {
				s.pos = n
				break
			}
			s.pos += 2 + end + 2
			continue
		}
		if s.pos+1 < n && data[s.pos+1] == '!' {
			s.pos += 2
			depth := 1
			for s.pos < n && depth > 0 {
				switch data[s.pos] {
				case '<':
					if s.pos+3 < n && data[s.pos+1] == '!' && data[s.pos+2] == '-' && data[s.pos+3] == '-' {
						end := bytes.Index(data[s.pos+4:], []byte("-->"))
						if end < 0 {
							s.pos = n
						} else {
							s.pos += 4 + end + 3
						}
						continue
					}
					if s.pos+1 < n && data[s.pos+1] == '?' {
						end := bytes.Index(data[s.pos+2:], []byte("?>"))
						if end < 0 {
							s.pos = n
						} else {
							s.pos += 2 + end + 2
						}
						continue
					}
					depth++
					s.pos++
				case '>':
					depth--
					s.pos++
				case '"', '\'':
					q := data[s.pos]
					s.pos++
					for s.pos < n && data[s.pos] != q {
						s.pos++
					}
					if s.pos < n {
						s.pos++
					}
				default:
					s.pos++
				}
			}
			continue
		}
		if s.pos+1 < n && data[s.pos+1] == '/' {
			s.tagStart = s.pos
			s.pos += 2
			for s.pos < n && isXMLSpace(data[s.pos]) {
				s.pos++
			}
			nameStart := s.pos
			for s.pos < n && !isXMLSpace(data[s.pos]) && data[s.pos] != '>' {
				s.pos++
			}
			s.rawName = data[nameStart:s.pos]
			s.local = xmlLocalNameBytes(s.rawName)
			gt := bytes.IndexByte(data[s.pos:], '>')
			if gt < 0 {
				s.pos = n
			} else {
				s.pos += gt + 1
			}
			s.kind = xmlEnd
			s.pendingPop = true
			s.text = nil
			s.attrs = s.attrScratch[:0]
			s.inCDATA = false
			return true
		}
		s.tagStart = s.pos
		s.pos++
		nameStart := s.pos
		for s.pos < n && !isXMLSpace(data[s.pos]) && data[s.pos] != '>' && data[s.pos] != '/' {
			s.pos++
		}
		s.rawName = data[nameStart:s.pos]
		s.local = xmlLocalNameBytes(s.rawName)
		s.text = nil
		s.inCDATA = false
		s.attrs = s.attrScratch[:0]
		s.depth++
		selfClose := false
		for s.pos < n {
			for s.pos < n && isXMLSpace(data[s.pos]) {
				s.pos++
			}
			if s.pos >= n {
				break
			}
			if data[s.pos] == '>' {
				s.pos++
				break
			}
			if data[s.pos] == '/' {
				selfClose = true
				s.pos++
				if s.pos < n && data[s.pos] == '>' {
					s.pos++
				}
				break
			}
			anStart := s.pos
			for s.pos < n && !isXMLSpace(data[s.pos]) && data[s.pos] != '=' && data[s.pos] != '>' && data[s.pos] != '/' {
				s.pos++
			}
			an := data[anStart:s.pos]
			for s.pos < n && isXMLSpace(data[s.pos]) {
				s.pos++
			}
			var av []byte
			if s.pos < n && data[s.pos] == '=' {
				s.pos++
				for s.pos < n && isXMLSpace(data[s.pos]) {
					s.pos++
				}
				if s.pos < n && (data[s.pos] == '"' || data[s.pos] == '\'') {
					q := data[s.pos]
					s.pos++
					avStart := s.pos
					end := bytes.IndexByte(data[avStart:], q)
					if end < 0 {
						av = data[avStart:]
						s.pos = n
					} else {
						av = data[avStart : avStart+end]
						s.pos = avStart + end + 1
					}
				} else {
					avStart := s.pos
					for s.pos < n && !isXMLSpace(data[s.pos]) && data[s.pos] != '>' && data[s.pos] != '/' {
						s.pos++
					}
					av = data[avStart:s.pos]
				}
			}
			if len(an) > 0 {
				s.attrs = append(s.attrs, xmlAttr{name: an, value: av})
				if len(an) >= 5 && an[0] == 'x' && an[1] == 'm' && an[2] == 'l' && an[3] == 'n' && an[4] == 's' {
					if len(an) == 5 {
						s.nsStack = append(s.nsStack, xmlNSBinding{prefix: nil, uri: av, depth: s.depth})
					} else if len(an) > 6 && an[5] == ':' {
						s.nsStack = append(s.nsStack, xmlNSBinding{prefix: an[6:], uri: av, depth: s.depth})
					}
				}
			}
		}
		if selfClose {
			s.kind = xmlSelfClose
			s.pendingPop = true
		} else {
			s.kind = xmlStart
		}
		return true
	}
	s.kind = xmlEOF
	s.rawName = nil
	s.local = nil
	s.text = nil
	s.attrs = s.attrScratch[:0]
	s.inCDATA = false
	return false
}

// localName 返回当前标签去除命名空间前缀后的本地名切片视图
// 返回: []byte 本地名字节切片
func (s *xmlScanner) localName() []byte {
	return s.local
}

// prefix 返回当前标签的命名空间前缀切片视图，无前缀返回nil
// 返回: []byte 命名空间前缀字节切片
func (s *xmlScanner) prefix() []byte {
	return xmlPrefixBytes(s.rawName)
}

// resolvePrefixBytes 按当前命名空间作用域栈解析前缀字节切片对应的URI
// 入参: pfx 命名空间前缀字节切片
// 返回: string 对应的命名空间URI
func (s *xmlScanner) resolvePrefixBytes(pfx []byte) string {
	if len(pfx) == 3 && pfx[0] == 'x' && pfx[1] == 'm' && pfx[2] == 'l' {
		return "http://www.w3.org/XML/1998/namespace"
	}
	if len(pfx) == 5 && pfx[0] == 'x' && pfx[1] == 'm' && pfx[2] == 'l' && pfx[3] == 'n' && pfx[4] == 's' {
		return "http://www.w3.org/2000/xmlns/"
	}
	for i := len(s.nsStack) - 1; i >= 0; i-- {
		if bytes.Equal(s.nsStack[i].prefix, pfx) {
			return decodeXMLText(s.nsStack[i].uri)
		}
	}
	return ""
}

// resolvePrefix 按当前命名空间作用域栈解析前缀字符串对应的URI，空串解析默认命名空间
// 入参: prefix 命名空间前缀字符串
// 返回: string 对应的命名空间URI
func (s *xmlScanner) resolvePrefix(prefix string) string {
	if prefix == "xml" {
		return "http://www.w3.org/XML/1998/namespace"
	}
	if prefix == "xmlns" {
		return "http://www.w3.org/2000/xmlns/"
	}
	for i := len(s.nsStack) - 1; i >= 0; i-- {
		if len(s.nsStack[i].prefix) == len(prefix) && string(s.nsStack[i].prefix) == prefix {
			return decodeXMLText(s.nsStack[i].uri)
		}
	}
	return ""
}

// namespaceURI 返回当前标签名称对应的命名空间URI
// 返回: string 命名空间URI
func (s *xmlScanner) namespaceURI() string {
	return s.resolvePrefixBytes(xmlPrefixBytes(s.rawName))
}

// isLocal 判断当前标签本地名是否等于指定名称
// 入参: name 目标本地名称
// 返回: bool 是否匹配
func (s *xmlScanner) isLocal(name string) bool {
	return len(s.local) == len(name) && string(s.local) == name
}

// attrByLocal 按本地名查找当前元素的非命名空间声明属性原始字节切片
// 入参: local 属性本地名称
// 返回: []byte 属性原始值字节切片, bool 是否存在该属性
func (s *xmlScanner) attrByLocal(local string) ([]byte, bool) {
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

// mcSupportsRequiresWith 使用自定义回调校验空格分隔的Requires前缀列表是否全部受支持
// 入参: requires 空格分隔的前缀列表字符串, supports 自定义命名空间支持判断回调
// 返回: bool 是否全部受支持
func (s *xmlScanner) mcSupportsRequiresWith(requires string, supports func(prefix, uri string) bool) bool {
	fields := strings.Fields(requires)
	if len(fields) == 0 {
		return false
	}
	if supports == nil {
		supports = mcKnownNamespaceSupported
	}
	for _, pfx := range fields {
		if !supports(pfx, s.resolvePrefix(pfx)) {
			return false
		}
	}
	return true
}

// scanAlternateContent 协商<mc:AlternateContent>分支并将首个命中的Choice或Fallback交由回调处理
// 入参: supports 自定义命名空间支持判断回调, onBranch 命中分支的处理回调
func (s *xmlScanner) scanAlternateContent(supports func(prefix, uri string) bool, onBranch func(sc *xmlScanner)) {
	if s.kind != xmlStart {
		return
	}
	acDepth := s.depth
	selected := false
	for s.next() {
		if s.kind == xmlEnd && s.depth == acDepth {
			return
		}
		if s.depth < acDepth {
			return
		}
		if s.depth != acDepth+1 || (s.kind != xmlStart && s.kind != xmlSelfClose) {
			continue
		}
		matched := false
		if !selected {
			if s.isLocal("Choice") {
				matched = s.mcSupportsRequiresWith(s.attrValue("Requires"), supports)
			} else if s.isLocal("Fallback") {
				matched = true
			}
		}
		if matched {
			selected = true
			branchDepth := s.depth
			if s.kind == xmlStart {
				if onBranch != nil {
					onBranch(s)
				}
				if !(s.kind == xmlEnd && s.depth == branchDepth) && s.depth >= branchDepth {
					for s.next() {
						if s.kind == xmlEnd && s.depth == branchDepth {
							break
						}
						if s.depth <= acDepth {
							return
						}
					}
				}
			}
			continue
		}
		if s.kind == xmlStart {
			s.skipElement()
		}
	}
}

// captureElementXML 捕获当前开始或自闭合标签对应的完整原始XML字节片段并消耗至该元素结束
// 返回: []byte 完整元素原始XML字节切片
func (s *xmlScanner) captureElementXML() []byte {
	if s.kind != xmlStart && s.kind != xmlSelfClose {
		return nil
	}
	start := s.tagStart
	if s.kind == xmlStart {
		s.skipElement()
	}
	if start < 0 || start > s.pos || s.pos > len(s.data) {
		return nil
	}
	return bytes.Clone(s.data[start:s.pos])
}

// attr 按属性名查找当前元素的原始属性字节切片（精确优先，无前缀时兼容本地名）
// 入参: name 属性名称
// 返回: []byte 属性原始值字节切片, bool 是否存在该属性
func (s *xmlScanner) attr(name string) ([]byte, bool) {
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
func (s *xmlScanner) attrString(name string) (string, bool) {
	v, ok := s.attr(name)
	if !ok {
		return "", false
	}
	return decodeXMLText(v), true
}

// attrValue 查找并实体解码当前元素的指定属性值，缺失返回空字符串
// 入参: name 属性名称
// 返回: string 解码后的属性值
func (s *xmlScanner) attrValue(name string) string {
	v, ok := s.attr(name)
	if !ok {
		return ""
	}
	return decodeXMLText(v)
}

// textValue 返回当前文本事件解码后的字符串（CDATA原样返回）
// 返回: string 解码后的文本字符串
func (s *xmlScanner) textValue() string {
	if s.inCDATA {
		return string(s.text)
	}
	return decodeXMLText(s.text)
}

// skipElement 跳过当前已进入的开始标签对应的整个子树
func (s *xmlScanner) skipElement() {
	if s.kind != xmlStart {
		return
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
}

// readElementText 读取当前已进入开始标签内的全部合并解码文本并消耗至对应结束标签
// 返回: string 合并解码后的文本内容
func (s *xmlScanner) readElementText() string {
	if s.kind != xmlStart {
		return ""
	}
	var sb strings.Builder
	depth := 1
	for depth > 0 && s.next() {
		switch s.kind {
		case xmlStart:
			depth++
		case xmlEnd:
			depth--
		case xmlText:
			sb.WriteString(s.textValue())
		}
	}
	return sb.String()
}
