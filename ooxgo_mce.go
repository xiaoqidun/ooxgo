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
	"encoding/xml"
	"fmt"
	"io"
	"sort"
	"strings"
)

// ECMA-376 Part 3 MCE预处理常量定义
const (
	mceNamespaceURI         = nsMarkupCompat
	mceDefaultMaxDepth      = 512
	mceStreamFastChunkBytes = 32 * 1024
	mceStreamMaxZeroReads   = 100
)

// MCE元素处理动作枚举
const (
	mceActionEmit mceElemAction = iota
	mceActionSkipSubtree
	mceActionUnwrap
	mceActionAC
)

// MCE流式快路径词法状态枚举
const (
	mceFastText mceFastLexState = iota
	mceFastComment
	mceFastCDATA
	mceFastPI
	mceFastDOCTYPE
)

// OOXML已知命名空间全集与ISO/IEC 29500 Strict到Transitional命名空间映射表
var (
	mceStrictToTransitionalNS = map[string]string{
		"http://purl.oclc.org/ooxml/wordprocessingml/main":              "http://schemas.openxmlformats.org/wordprocessingml/2006/main",
		"http://purl.oclc.org/ooxml/spreadsheetml/main":                 "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
		"http://purl.oclc.org/ooxml/presentationml/main":                "http://schemas.openxmlformats.org/presentationml/2006/main",
		"http://purl.oclc.org/ooxml/drawingml/main":                     "http://schemas.openxmlformats.org/drawingml/2006/main",
		"http://purl.oclc.org/ooxml/drawingml/chart":                    "http://schemas.openxmlformats.org/drawingml/2006/chart",
		"http://purl.oclc.org/ooxml/drawingml/chartDrawing":             "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing",
		"http://purl.oclc.org/ooxml/drawingml/diagram":                  "http://schemas.openxmlformats.org/drawingml/2006/diagram",
		"http://purl.oclc.org/ooxml/drawingml/picture":                  "http://schemas.openxmlformats.org/drawingml/2006/picture",
		"http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing":    "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing",
		"http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing":       "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing",
		"http://purl.oclc.org/ooxml/drawingml/lockedCanvas":             "http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas",
		"http://purl.oclc.org/ooxml/drawingml/compatibility":            "http://schemas.openxmlformats.org/drawingml/2006/compatibility",
		"http://purl.oclc.org/ooxml/drawingml/table":                    "http://schemas.openxmlformats.org/drawingml/2006/table",
		"http://purl.oclc.org/ooxml/officeDocument/relationships":       "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
		"http://purl.oclc.org/ooxml/officeDocument/math":                "http://schemas.openxmlformats.org/officeDocument/2006/math",
		"http://purl.oclc.org/ooxml/officeDocument/extended-properties": "http://schemas.openxmlformats.org/officeDocument/2006/extended-properties",
		"http://purl.oclc.org/ooxml/officeDocument/custom-properties":   "http://schemas.openxmlformats.org/officeDocument/2006/custom-properties",
		"http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes":      "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes",
		"http://purl.oclc.org/ooxml/officeDocument/bibliography":        "http://schemas.openxmlformats.org/officeDocument/2006/bibliography",
		"http://purl.oclc.org/ooxml/officeDocument/customXml":           "http://schemas.openxmlformats.org/officeDocument/2006/customXml",
		"http://purl.oclc.org/ooxml/officeDocument/sharedTypes":         "http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes",
		"http://purl.oclc.org/ooxml/officeDocument/characteristics":     "http://schemas.openxmlformats.org/officeDocument/2006/characteristics",
		"http://purl.oclc.org/ooxml/schemaLibrary/main":                 "http://schemas.openxmlformats.org/schemaLibrary/2006/main",
	}
	mceDefaultUnderstoodNS = map[string]bool{
		"http://www.w3.org/XML/1998/namespace":                                      true,
		"http://www.w3.org/2000/xmlns/":                                             true,
		"http://www.w3.org/2001/XMLSchema-instance":                                 true,
		"http://purl.org/dc/elements/1.1/":                                          true,
		"http://purl.org/dc/terms/":                                                 true,
		"http://purl.org/dc/dcmitype/":                                              true,
		"http://schemas.openxmlformats.org/markup-compatibility/2006":               true,
		"http://schemas.openxmlformats.org/package/2006/content-types":              true,
		"http://schemas.openxmlformats.org/package/2006/relationships":              true,
		"http://schemas.openxmlformats.org/package/2006/metadata/core-properties":   true,
		"http://schemas.openxmlformats.org/package/2006/digital-signature":          true,
		"http://schemas.openxmlformats.org/wordprocessingml/2006/main":              true,
		"http://schemas.openxmlformats.org/spreadsheetml/2006/main":                 true,
		"http://schemas.openxmlformats.org/presentationml/2006/main":                true,
		"http://schemas.openxmlformats.org/presentationml/2006/ole":                 true,
		"http://schemas.openxmlformats.org/drawingml/2006/main":                     true,
		"http://schemas.openxmlformats.org/drawingml/2006/chart":                    true,
		"http://schemas.openxmlformats.org/drawingml/2006/chartDrawing":             true,
		"http://schemas.openxmlformats.org/drawingml/2006/diagram":                  true,
		"http://schemas.openxmlformats.org/drawingml/2006/picture":                  true,
		"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing":    true,
		"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing":       true,
		"http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas":             true,
		"http://schemas.openxmlformats.org/drawingml/2006/compatibility":            true,
		"http://schemas.openxmlformats.org/drawingml/2006/table":                    true,
		"http://schemas.openxmlformats.org/officeDocument/2006/relationships":       true,
		"http://schemas.openxmlformats.org/officeDocument/2006/math":                true,
		"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties": true,
		"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties":   true,
		"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes":      true,
		"http://schemas.openxmlformats.org/officeDocument/2006/bibliography":        true,
		"http://schemas.openxmlformats.org/officeDocument/2006/customXml":           true,
		"http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes":         true,
		"http://schemas.openxmlformats.org/officeDocument/2006/characteristics":     true,
		"http://schemas.openxmlformats.org/schemaLibrary/2006/main":                 true,
		"http://purl.oclc.org/ooxml/wordprocessingml/main":                          true,
		"http://purl.oclc.org/ooxml/spreadsheetml/main":                             true,
		"http://purl.oclc.org/ooxml/presentationml/main":                            true,
		"http://purl.oclc.org/ooxml/drawingml/main":                                 true,
		"http://purl.oclc.org/ooxml/drawingml/chart":                                true,
		"http://purl.oclc.org/ooxml/drawingml/chartDrawing":                         true,
		"http://purl.oclc.org/ooxml/drawingml/diagram":                              true,
		"http://purl.oclc.org/ooxml/drawingml/picture":                              true,
		"http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing":                true,
		"http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing":                   true,
		"http://purl.oclc.org/ooxml/drawingml/lockedCanvas":                         true,
		"http://purl.oclc.org/ooxml/drawingml/compatibility":                        true,
		"http://purl.oclc.org/ooxml/drawingml/table":                                true,
		"http://purl.oclc.org/ooxml/officeDocument/relationships":                   true,
		"http://purl.oclc.org/ooxml/officeDocument/math":                            true,
		"http://purl.oclc.org/ooxml/officeDocument/extended-properties":             true,
		"http://purl.oclc.org/ooxml/officeDocument/custom-properties":               true,
		"http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes":                  true,
		"http://purl.oclc.org/ooxml/officeDocument/bibliography":                    true,
		"http://purl.oclc.org/ooxml/officeDocument/customXml":                       true,
		"http://purl.oclc.org/ooxml/officeDocument/sharedTypes":                     true,
		"http://purl.oclc.org/ooxml/officeDocument/characteristics":                 true,
		"http://purl.oclc.org/ooxml/schemaLibrary/main":                             true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup":         true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas":        true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingShape":         true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing":       true,
		"http://schemas.microsoft.com/office/word/2010/wordml":                      true,
		"http://schemas.microsoft.com/office/word/2012/wordml":                      true,
		"http://schemas.microsoft.com/office/word/2015/wordml/symex":                true,
		"http://schemas.microsoft.com/office/word/2016/wordml/cid":                  true,
		"http://schemas.microsoft.com/office/word/2018/wordml":                      true,
		"http://schemas.microsoft.com/office/word/2018/wordml/cex":                  true,
		"http://schemas.microsoft.com/office/word/2020/wordml/sdtdatahash":          true,
		"http://schemas.microsoft.com/office/word/2023/wordml/word16du":             true,
		"http://schemas.microsoft.com/office/drawing/2007/8/2/chart":                true,
		"http://schemas.microsoft.com/office/drawing/2008/diagram":                  true,
		"http://schemas.microsoft.com/office/drawing/2010/main":                     true,
		"http://schemas.microsoft.com/office/drawing/2010/slicer":                   true,
		"http://schemas.microsoft.com/office/drawing/2012/chart":                    true,
		"http://schemas.microsoft.com/office/drawing/2012/chartStyle":               true,
		"http://schemas.microsoft.com/office/drawing/2012/main":                     true,
		"http://schemas.microsoft.com/office/drawing/2012/timeline":                 true,
		"http://schemas.microsoft.com/office/drawing/2014/chart":                    true,
		"http://schemas.microsoft.com/office/drawing/2014/chartex":                  true,
		"http://schemas.microsoft.com/office/drawing/2014/main":                     true,
		"http://schemas.microsoft.com/office/drawing/2015/06/chart":                 true,
		"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex":              true,
		"http://schemas.microsoft.com/office/drawing/2015/10/21/chartex":            true,
		"http://schemas.microsoft.com/office/drawing/2016/5/9/chartex":              true,
		"http://schemas.microsoft.com/office/drawing/2016/5/10/chartex":             true,
		"http://schemas.microsoft.com/office/drawing/2016/5/11/chartex":             true,
		"http://schemas.microsoft.com/office/drawing/2016/5/12/chartex":             true,
		"http://schemas.microsoft.com/office/drawing/2016/5/13/chartex":             true,
		"http://schemas.microsoft.com/office/drawing/2016/5/14/chartex":             true,
		"http://schemas.microsoft.com/office/drawing/2016/11/main":                  true,
		"http://schemas.microsoft.com/office/drawing/2016/ink":                      true,
		"http://schemas.microsoft.com/office/drawing/2016/SVG/main":                 true,
		"http://schemas.microsoft.com/office/drawing/2017/decorative":               true,
		"http://schemas.microsoft.com/office/drawing/2017/model3d":                  true,
		"http://schemas.microsoft.com/office/drawing/2018/hyperlinkcolor":           true,
		"http://schemas.microsoft.com/office/drawing/2018/sketchyshapes":            true,
		"http://schemas.microsoft.com/office/thememl/2012/main":                     true,
		"http://schemas.microsoft.com/office/excel/2006/main":                       true,
		"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main":             true,
		"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac":               true,
		"http://schemas.microsoft.com/office/spreadsheetml/2010/11/main":            true,
		"http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac":              true,
		"http://schemas.microsoft.com/office/spreadsheetml/2014/revision":           true,
		"http://schemas.microsoft.com/office/spreadsheetml/2015/02/main":            true,
		"http://schemas.microsoft.com/office/spreadsheetml/2015/revision2":          true,
		"http://schemas.microsoft.com/office/spreadsheetml/2016/revision3":          true,
		"http://schemas.microsoft.com/office/spreadsheetml/2016/revision6":          true,
		"http://schemas.microsoft.com/office/spreadsheetml/2016/revision10":         true,
		"http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray":       true,
		"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata":           true,
		"http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2":          true,
		"http://schemas.microsoft.com/office/spreadsheetml/2018/calcfeatures":       true,
		"http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments":   true,
		"http://schemas.microsoft.com/office/spreadsheetml/2020/richdatawebimage":   true,
		"http://schemas.microsoft.com/office/spreadsheetml/2022/featurepropertybag": true,
		"http://schemas.microsoft.com/office/spreadsheetml/2022/richvaluerel":       true,
		"http://schemas.microsoft.com/office/spreadsheetml/2022/xfcontrols":         true,
		"http://schemas.microsoft.com/office/powerpoint/2010/main":                  true,
		"http://schemas.microsoft.com/office/powerpoint/2012/main":                  true,
		"http://schemas.microsoft.com/office/powerpoint/2013/main/command":          true,
		"http://schemas.microsoft.com/office/powerpoint/2015/main":                  true,
		"http://schemas.microsoft.com/office/powerpoint/2015/09/main":               true,
		"http://schemas.microsoft.com/office/powerpoint/2018/8/main":                true,
		"http://schemas.microsoft.com/office/2006/activeX":                          true,
		"http://schemas.microsoft.com/office/2020/mipLabelMetadata":                 true,
		"urn:schemas-microsoft-com:vml":                                             true,
		"urn:schemas-microsoft-com:office:office":                                   true,
		"urn:schemas-microsoft-com:office:word":                                     true,
		"urn:schemas-microsoft-com:office:excel":                                    true,
	}
	mceNSURIMarkerBytes = []byte(nsMarkupCompat)
)

// mceElemAction 表示MCE预处理器对当前XML元素的流式处置动作
type mceElemAction uint8

// mceFastLexState 表示流式MCE快路径词法扫描器的当前上下文状态
type mceFastLexState uint8

// mceFastAncestor 表示流式快路径透传期间记录的未闭合祖先元素及其命名空间声明
type mceFastAncestor struct {
	rawName string
	ns      []mceNSBinding
}

// mceQName 表示命名空间URI与本地名的限定匹配对（local为"*"时通配该命名空间全部名称）
type mceQName struct {
	nsURI string
	local string
}

// mceNSBinding 表示单个作用域内的XML命名空间前缀绑定条目
type mceNSBinding struct {
	prefix string
	uri    string
}

// mceRawAttr 表示未经实体二次编码的原始XML属性项（用于保真透传）
type mceRawAttr struct {
	rawName string
	prefix  string
	local   string
	value   string
	rawVal  []byte
}

// mceConfig 定义ECMA-376 Part 3 MCE预处理器的策略配置
type mceConfig struct {
	understoodNS   map[string]bool
	onlyUnderstood bool
	preserveMode   bool
	preserveElems  []mceQName
	preserveAttrs  []mceQName
	preserveAC     func(raw []byte) bool
	maxDepth       int
	mustUnderstand bool
	keepMCEAttrs   bool
}

// mceOption 定义函数式MCE预处理器配置选项
type mceOption func(*mceConfig)

// mceScope 保存单层XML元素作用域内的命名空间、可忽略集、内容提升、保留规则与待补写命名空间
type mceScope struct {
	rawName        string
	nsURI          string
	local          string
	action         mceElemAction
	nsBaseLen      int
	ignorable      map[string]bool
	processContent []mceQName
	preserveElems  []mceQName
	preserveAttrs  []mceQName
	pendingNS      map[string]string
	emittedNS      []mceNSBinding
	acSelected     bool
}

// mceStartResult 描述MCE状态机对单个开始元素的裁决结果与过滤后属性列表
type mceStartResult struct {
	action   mceElemAction
	nsURI    string
	attrs    []mceRawAttr
	injected []mceNSBinding
}

// mceState 实现ECMA-376 Part 3单遍栈式MCE状态机（零整树开销，供Token与字节流形态共享）
type mceState struct {
	cfg       mceConfig
	nsStack   []mceNSBinding
	scopes    []mceScope
	skipDepth int
	acDepth   int
}

// mceTokenDecoder 包装标准xml.Decoder并提供实时流式ECMA-376 Part 3 MCE预处理Token视图
type mceTokenDecoder struct {
	dec      *xml.Decoder
	st       *mceState
	tagStack []string
}

// mceXMLNode 表示经MCE预处理后的轻量通用XML树节点
type mceXMLNode struct {
	Space    string
	Local    string
	Attrs    []xml.Attr
	Text     string
	Children []*mceXMLNode
}

// mceXMLReader 包装io.Reader并以常数内存单遍流式执行ECMA-376 Part 3 MCE过滤与前缀保真重序列化
type mceXMLReader struct {
	src            io.Reader
	closer         io.Closer
	opts           []mceOption
	fastDone       bool
	fastEOF        bool
	fastSrcErr     error
	everEmitted    bool
	pendingSwitch  bool
	fastBuf        []byte
	fastRead       int
	fastReady      int
	fastScanPos    int
	fastState      mceFastLexState
	fastDocQuote   byte
	fastDocBracket int
	fastDocComment bool
	fastAncestors  []mceFastAncestor
	sc             *xmlStreamScanner
	st             *mceState
	tagStack       []string
	buf            bytes.Buffer
	eof            bool
	err            error
}

// mceErrReader 在耗尽前置缓冲后向调用方透传既定底层读取错误
type mceErrReader struct {
	err error
}

// mceRetryReader 包装io.Reader并对连续(0,nil)返回执行有限次重试以避免提前截断
type mceRetryReader struct {
	r io.Reader
}

// mceIsUnderstoodNS 判断给定命名空间URI（兼容Strict到Transitional映射）是否在已知命名空间集合中
// 入参: uri 待校验命名空间URI, custom 可选自定义已知命名空间集合（nil使用默认全量集合）
// 返回: bool 是否为已知受支持命名空间
func mceIsUnderstoodNS(uri string, custom map[string]bool) bool {
	if uri == "" {
		return false
	}
	set := custom
	if set == nil {
		set = mceDefaultUnderstoodNS
	}
	if set[uri] {
		return true
	}
	if mapped, ok := mceStrictToTransitionalNS[uri]; ok && set[mapped] {
		return true
	}
	return false
}

// mceWithPreserve 开启或关闭mc:PreserveElements与mc:PreserveAttributes保留模式
// 入参: enabled 是否启用保留模式
// 返回: mceOption 配置选项
func mceWithPreserve(enabled bool) mceOption {
	return func(c *mceConfig) {
		c.preserveMode = enabled
	}
}

// mceWithKeepMCEAttrs 控制是否在预处理输出中保留原始mc:*控制属性
// 入参: keep 是否保留控制属性
// 返回: mceOption 配置选项
func mceWithKeepMCEAttrs(keep bool) mceOption {
	return func(c *mceConfig) {
		c.keepMCEAttrs = keep
	}
}

// mceWithPreserveAC 注册AlternateContent原样保真判定回调（仅用于需无损往返的现代图形、切换与控件分支，仍严格校验MustUnderstand与嵌套深度）
// 入参: fn 接收原始AlternateContent完整字节并返回是否原样保留的判定函数
// 返回: mceOption 配置选项
func mceWithPreserveAC(fn func(raw []byte) bool) mceOption {
	return func(c *mceConfig) {
		c.preserveAC = fn
	}
}

// newMCEConfig 按默认策略与可选配置列表构建生效的MCE配置
// 入参: opts 可选配置函数列表
// 返回: mceConfig 合并后的配置结构
func newMCEConfig(opts ...mceOption) mceConfig {
	cfg := mceConfig{
		preserveMode:   true,
		maxDepth:       mceDefaultMaxDepth,
		mustUnderstand: true,
	}
	for _, opt := range opts {
		if opt != nil {
			opt(&cfg)
		}
	}
	return cfg
}

// newMCEState 创建新的ECMA-376 Part 3栈式MCE状态机
// 入参: opts 可选配置函数列表
// 返回: *mceState 状态机实例
func newMCEState(opts ...mceOption) *mceState {
	return &mceState{cfg: newMCEConfig(opts...)}
}

// newMCETokenDecoder 基于io.Reader创建流式Token级ECMA-376 Part 3 MCE预处理解码器
// 入参: r 输入XML字节流, opts 可选MCE配置项
// 返回: *mceTokenDecoder 流式MCE Token解码器
func newMCETokenDecoder(r io.Reader, opts ...mceOption) *mceTokenDecoder {
	dec := xml.NewDecoder(r)
	dec.Strict = true
	return newMCETokenDecoderFromXML(dec, opts...)
}

// newMCETokenDecoderFromXML 包装已有*xml.Decoder创建流式Token级ECMA-376 Part 3 MCE预处理解码器
// 入参: dec 底层标准XML解码器, opts 可选MCE配置项
// 返回: *mceTokenDecoder 流式MCE Token解码器
func newMCETokenDecoderFromXML(dec *xml.Decoder, opts ...mceOption) *mceTokenDecoder {
	return &mceTokenDecoder{
		dec: dec,
		st:  newMCEState(opts...),
	}
}

// parseMCEXMLTree 基于mceTokenDecoder单遍解析XML字节切片为经MCE预处理后的轻量节点树
// 入参: data XML原始字节切片, opts 可选MCE配置项
// 返回: *mceXMLNode 根元素节点, error 解析或MCE校验错误
func parseMCEXMLTree(data []byte, opts ...mceOption) (*mceXMLNode, error) {
	if len(data) >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF {
		data = data[3:]
	}
	dec := newMCETokenDecoder(bytes.NewReader(data), opts...)
	var root *mceXMLNode
	var stack []*mceXMLNode
	for {
		tok, err := dec.Token()
		if err != nil {
			if err == io.EOF {
				break
			}
			return nil, err
		}
		switch t := tok.(type) {
		case xml.StartElement:
			node := &mceXMLNode{
				Space: t.Name.Space,
				Local: t.Name.Local,
				Attrs: append([]xml.Attr(nil), t.Attr...),
			}
			if len(stack) == 0 {
				root = node
			} else {
				par := stack[len(stack)-1]
				par.Children = append(par.Children, node)
			}
			stack = append(stack, node)
		case xml.EndElement:
			if len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
		case xml.CharData:
			if len(stack) > 0 {
				stack[len(stack)-1].Text += string(t)
			}
		}
	}
	if root == nil {
		return nil, fmt.Errorf("%w: empty xml document", ErrUnsupportedFormat)
	}
	return root, nil
}

// mceSplitQName 将原始限定名拆分为前缀与本地名
// 入参: raw 原始XML限定名字符串
// 返回: string 前缀（无前缀为空串）, string 本地名
func mceSplitQName(raw string) (string, string) {
	if idx := strings.IndexByte(raw, ':'); idx >= 0 {
		return raw[:idx], raw[idx+1:]
	}
	return "", raw
}

// mceMatchQNameList 判断目标命名空间与本地名是否命中限定名规则列表（支持通配符"*"）
// 入参: list 限定名规则列表, nsURI 目标命名空间URI, local 目标本地名
// 返回: bool 是否命中
func mceMatchQNameList(list []mceQName, nsURI, local string) bool {
	if nsURI == "" || len(list) == 0 {
		return false
	}
	for _, q := range list {
		if q.nsURI == nsURI && (q.local == "*" || q.local == local) {
			return true
		}
	}
	return false
}

// mceWriteXMLAttrValue 向缓冲区安全写出单个XML属性值（优先保真原字节）
// 入参: buf 目标字节缓冲区, name 完整属性名, rawVal 原始属性字节（可为nil）, decodedVal 已解码属性值
func mceWriteXMLAttrValue(buf *bytes.Buffer, name string, rawVal []byte, decodedVal string) {
	buf.WriteByte(' ')
	buf.WriteString(name)
	buf.WriteByte('=')
	if rawVal != nil {
		if bytes.IndexByte(rawVal, '"') < 0 {
			buf.WriteByte('"')
			buf.Write(rawVal)
			buf.WriteByte('"')
			return
		}
		if bytes.IndexByte(rawVal, '\'') < 0 {
			buf.WriteByte('\'')
			buf.Write(rawVal)
			buf.WriteByte('\'')
			return
		}
		buf.WriteByte('"')
		for _, b := range rawVal {
			if b == '"' {
				buf.WriteString("&quot;")
			} else {
				buf.WriteByte(b)
			}
		}
		buf.WriteByte('"')
		return
	}
	buf.WriteByte('"')
	writeXMLEscaped(buf, decodedVal)
	buf.WriteByte('"')
}

// mceWriteStartTag 向缓冲区序列化经过MCE过滤与命名空间补齐后的开始或自闭合XML标签
// 入参: buf 目标字节缓冲区, rawName 原始元素限定名, res MCE开始裁决结果, selfClose 是否自闭合标签
func mceWriteStartTag(buf *bytes.Buffer, rawName string, res mceStartResult, selfClose bool) {
	buf.WriteByte('<')
	buf.WriteString(rawName)
	for _, a := range res.attrs {
		mceWriteXMLAttrValue(buf, a.rawName, a.rawVal, a.value)
	}
	for _, inj := range res.injected {
		name := "xmlns"
		if inj.prefix != "" {
			name = "xmlns:" + inj.prefix
		}
		mceWriteXMLAttrValue(buf, name, nil, inj.uri)
	}
	if selfClose {
		buf.WriteString("/>")
	} else {
		buf.WriteByte('>')
	}
}

// mceValidatePreservedAC 在继承父级作用域与命名空间前提下校验保真AlternateContent片段的MustUnderstand与深度合法性
// 入参: parent 当前外层MCE状态机, rawAC 原始AlternateContent完整字节切片
// 返回: error MustUnderstand不支持、深度超限或语法错误
func mceValidatePreservedAC(parent *mceState, rawAC []byte) error {
	cloneCfg := parent.cfg
	cloneCfg.preserveAC = nil
	clone := &mceState{
		cfg:     cloneCfg,
		nsStack: append([]mceNSBinding(nil), parent.nsStack...),
		scopes:  append([]mceScope(nil), parent.scopes...),
		acDepth: parent.acDepth,
	}
	sub := newXMLScanner(rawAC)
	var rawAttrs []mceRawAttr
	for sub.next() {
		switch sub.kind {
		case xmlStart, xmlSelfClose:
			selfClose := sub.kind == xmlSelfClose
			rawName := string(sub.rawName)
			pfx, loc := mceSplitQName(rawName)
			rawAttrs = rawAttrs[:0]
			for i := range sub.attrs {
				an := string(sub.attrs[i].name)
				ap, al := mceSplitQName(an)
				rawAttrs = append(rawAttrs, mceRawAttr{
					rawName: an,
					prefix:  ap,
					local:   al,
					value:   decodeXMLText(sub.attrs[i].value),
					rawVal:  sub.attrs[i].value,
				})
			}
			if _, err := clone.enterStart(rawName, pfx, loc, rawAttrs, selfClose); err != nil {
				return err
			}
		case xmlEnd:
			clone.leaveEnd()
		}
	}
	if sub.strictErr != nil {
		return sub.strictErr
	}
	return nil
}

// mceWritePreservedAC 向缓冲区写出经校验的原样保真AlternateContent并按需补齐外层提升的pendingNS命名空间绑定
// 入参: buf 目标字节缓冲区, rawAC 原始AlternateContent完整字节切片, pending 待补写命名空间映射
func mceWritePreservedAC(buf *bytes.Buffer, rawAC []byte, pending map[string]string) {
	rawAC = stripUTF8BOM(rawAC)
	if len(pending) == 0 {
		buf.Write(rawAC)
		return
	}
	sub := newXMLScanner(rawAC)
	if !sub.next() || sub.kind != xmlStart {
		buf.Write(rawAC)
		return
	}
	declared := make(map[string]bool, len(sub.attrs))
	for i := range sub.attrs {
		an := string(sub.attrs[i].name)
		ap, al := mceSplitQName(an)
		if ap == "" && al == "xmlns" {
			declared[""] = true
		} else if ap == "xmlns" && al != "" {
			declared[al] = true
		}
	}
	var keys []string
	for k := range pending {
		if !declared[k] {
			keys = append(keys, k)
		}
	}
	if len(keys) == 0 {
		buf.Write(rawAC)
		return
	}
	sort.Strings(keys)
	gtPos := sub.pos - 1
	if gtPos < 0 || gtPos >= len(rawAC) || rawAC[gtPos] != '>' {
		buf.Write(rawAC)
		return
	}
	buf.Write(rawAC[:gtPos])
	for _, k := range keys {
		name := "xmlns"
		if k != "" {
			name = "xmlns:" + k
		}
		mceWriteXMLAttrValue(buf, name, nil, pending[k])
	}
	buf.Write(rawAC[gtPos:])
}

// mceCollectMissingNSForRaw 汇总原样保真AlternateContent片段所需但尚未在外层已发射祖先中绑定的命名空间声明
// 入参: st 当前外层MCE状态机, rawAC 原始AlternateContent完整字节切片
// 返回: map[string]string 需补写到rawAC根开标签的命名空间映射
func mceCollectMissingNSForRaw(st *mceState, rawAC []byte) map[string]string {
	rawAC = stripUTF8BOM(rawAC)
	var need map[string]string
	addNeed := func(pfx, uri string) {
		if uri == "" || pfx == "xml" || pfx == "xmlns" {
			return
		}
		if st.isPrefixEmittedWithURI(pfx, uri) {
			return
		}
		if need == nil {
			need = make(map[string]string)
		}
		need[pfx] = uri
	}
	if len(st.scopes) > 0 && len(st.scopes[len(st.scopes)-1].pendingNS) > 0 {
		for k, v := range st.scopes[len(st.scopes)-1].pendingNS {
			addNeed(k, v)
		}
	}
	type localFrame struct {
		nsBase int
	}
	var localNS []mceNSBinding
	var frames []localFrame
	hasLocalPrefix := func(pfx string) (string, bool) {
		for i := len(localNS) - 1; i >= 0; i-- {
			if localNS[i].prefix == pfx {
				return localNS[i].uri, true
			}
		}
		return "", false
	}
	resolveEffective := func(pfx string) string {
		if u, ok := hasLocalPrefix(pfx); ok {
			return u
		}
		return st.resolvePrefix(pfx)
	}
	requirePrefix := func(pfx string) {
		if pfx == "xml" || pfx == "xmlns" {
			return
		}
		if _, ok := hasLocalPrefix(pfx); ok {
			return
		}
		if uri := st.resolvePrefix(pfx); uri != "" {
			addNeed(pfx, uri)
		}
	}
	sub := newXMLScanner(rawAC)
	for sub.next() {
		switch sub.kind {
		case xmlStart, xmlSelfClose:
			base := len(localNS)
			for i := range sub.attrs {
				an := string(sub.attrs[i].name)
				ap, al := mceSplitQName(an)
				if ap == "" && al == "xmlns" {
					localNS = append(localNS, mceNSBinding{prefix: "", uri: decodeXMLText(sub.attrs[i].value)})
				} else if ap == "xmlns" && al != "" {
					localNS = append(localNS, mceNSBinding{prefix: al, uri: decodeXMLText(sub.attrs[i].value)})
				}
			}
			pfx, loc := mceSplitQName(string(sub.rawName))
			if pfx != "" || resolveEffective("") != "" {
				requirePrefix(pfx)
			}
			elemNS := resolveEffective(pfx)
			for i := range sub.attrs {
				an := string(sub.attrs[i].name)
				ap, al := mceSplitQName(an)
				if ap == "xmlns" || (ap == "" && al == "xmlns") {
					continue
				}
				if ap != "" {
					requirePrefix(ap)
					if resolveEffective(ap) == mceNamespaceURI {
						val := decodeXMLText(sub.attrs[i].value)
						switch al {
						case "Ignorable", "MustUnderstand":
							for _, tok := range strings.Fields(val) {
								requirePrefix(tok)
							}
						case "ProcessContent", "PreserveElements", "PreserveAttributes":
							for _, tok := range strings.Fields(val) {
								if qp, _ := mceSplitQName(tok); qp != "" {
									requirePrefix(qp)
								}
							}
						}
					}
				} else if al == "Requires" && elemNS == mceNamespaceURI && loc == "Choice" {
					for _, tok := range strings.Fields(decodeXMLText(sub.attrs[i].value)) {
						requirePrefix(tok)
					}
				}
			}
			if sub.kind == xmlStart {
				frames = append(frames, localFrame{nsBase: base})
			} else {
				localNS = localNS[:base]
			}
		case xmlEnd:
			if len(frames) > 0 {
				top := frames[len(frames)-1]
				frames = frames[:len(frames)-1]
				localNS = localNS[:top.nsBase]
			}
		}
	}
	return need
}

// mceMayContainEncodedNS 检测XML字节中是否存在含字符或实体引用的xmlns声明以防止快路径被编码URI绕过
// 入参: data XML原始字节切片
// 返回: bool 是否可能包含字符引用编码的命名空间URI
func mceMayContainEncodedNS(data []byte) bool {
	if !bytes.Contains(data, []byte("&#")) {
		return false
	}
	idx := 0
	for idx < len(data) {
		off := bytes.Index(data[idx:], []byte("xmlns"))
		if off < 0 {
			return false
		}
		pos := idx + off + 5
		for pos < len(data) && data[pos] != '=' && data[pos] != '>' && data[pos] != '<' && data[pos] != ' ' && data[pos] != '\t' && data[pos] != '\r' && data[pos] != '\n' {
			pos++
		}
		for pos < len(data) && (data[pos] == ' ' || data[pos] == '\t' || data[pos] == '\r' || data[pos] == '\n') {
			pos++
		}
		if pos < len(data) && data[pos] == '=' {
			pos++
			for pos < len(data) && (data[pos] == ' ' || data[pos] == '\t' || data[pos] == '\r' || data[pos] == '\n') {
				pos++
			}
			if pos < len(data) && (data[pos] == '"' || data[pos] == '\'') {
				q := data[pos]
				valStart := pos + 1
				endOff := bytes.IndexByte(data[valStart:], q)
				if endOff < 0 {
					return bytes.IndexByte(data[valStart:], '&') >= 0
				}
				if bytes.IndexByte(data[valStart:valStart+endOff], '&') >= 0 {
					return true
				}
				idx = valStart + endOff + 1
				continue
			}
		}
		idx = idx + off + 5
	}
	return false
}

// mceNeedsPreprocess 判断XML字节是否需要进入完整ECMA-376 Part 3 MCE预处理流程
// 入参: data XML原始字节切片
// 返回: bool 是否需要执行MCE预处理
func mceNeedsPreprocess(data []byte) bool {
	if len(data) == 0 {
		return false
	}
	return bytes.Contains(data, mceNSURIMarkerBytes) || mceMayContainEncodedNS(data)
}

// mceSkipDOCTYPE 从<!声明起始后跳过包含内部子集、引号字符串与注释的完整XML声明直至匹配结束符>
// 入参: data XML字节切片, start 紧跟<!之后的起始偏移
// 返回: int 跳过后的下一个字节偏移, bool 声明是否在data内完整闭合
func mceSkipDOCTYPE(data []byte, start int) (int, bool) {
	n := len(data)
	bracketDepth := 0
	var quote byte
	for j := start; j < n; {
		if quote != 0 {
			if data[j] == quote {
				quote = 0
			}
			j++
			continue
		}
		if data[j] == '<' && j+4 <= n && bytes.Equal(data[j:j+4], []byte("<!--")) {
			end := bytes.Index(data[j+4:], []byte("-->"))
			if end < 0 {
				return 0, false
			}
			j += 4 + end + 3
			continue
		}
		switch data[j] {
		case '"', '\'':
			quote = data[j]
		case '[':
			bracketDepth++
		case ']':
			if bracketDepth > 0 {
				bracketDepth--
			}
		case '>':
			if bracketDepth == 0 {
				return j + 1, true
			}
		}
		j++
	}
	return 0, false
}

// mceExtractRootNS 从XML流开头字节提取根元素开始标签上声明的全部xmlns命名空间绑定
// 入参: data XML开头字节切片
// 返回: []mceNSBinding 根元素命名空间绑定切片, bool 是否已定位并解析完根元素开标签
func mceExtractRootNS(data []byte) ([]mceNSBinding, bool) {
	data = stripUTF8BOM(data)
	i := 0
	n := len(data)
	for i < n {
		lt := bytes.IndexByte(data[i:], '<')
		if lt < 0 {
			return nil, false
		}
		i += lt
		if i+1 >= n {
			return nil, false
		}
		next := data[i+1]
		if next == '?' {
			end := bytes.Index(data[i+2:], []byte("?>"))
			if end < 0 {
				return nil, false
			}
			i += 2 + end + 2
			continue
		}
		if next == '!' {
			if i+4 <= n && bytes.Equal(data[i:i+4], []byte("<!--")) {
				end := bytes.Index(data[i+4:], []byte("-->"))
				if end < 0 {
					return nil, false
				}
				i += 4 + end + 3
				continue
			}
			if i+9 <= n && bytes.Equal(data[i:i+9], []byte("<![CDATA[")) {
				end := bytes.Index(data[i+9:], []byte("]]>"))
				if end < 0 {
					return nil, false
				}
				i += 9 + end + 3
				continue
			}
			after, ok := mceSkipDOCTYPE(data, i+2)
			if !ok {
				return nil, false
			}
			i = after
			continue
		}
		if next == '/' {
			return nil, true
		}
		var quote byte
		tagEnd := -1
		for j := i + 1; j < n; j++ {
			b := data[j]
			if quote != 0 {
				if b == quote {
					quote = 0
				}
				continue
			}
			if b == '"' || b == '\'' {
				quote = b
			} else if b == '>' {
				tagEnd = j
				break
			}
		}
		if tagEnd < 0 {
			return nil, false
		}
		sc := newXMLScanner(data[i : tagEnd+1])
		if !sc.next() || (sc.kind != xmlStart && sc.kind != xmlSelfClose) {
			return nil, true
		}
		var bindings []mceNSBinding
		for ai := range sc.attrs {
			an := string(sc.attrs[ai].name)
			ap, al := mceSplitQName(an)
			if ap == "" && al == "xmlns" {
				bindings = append(bindings, mceNSBinding{prefix: "", uri: decodeXMLText(sc.attrs[ai].value)})
			} else if ap == "xmlns" && al != "" {
				bindings = append(bindings, mceNSBinding{prefix: al, uri: decodeXMLText(sc.attrs[ai].value)})
			}
		}
		return bindings, true
	}
	return nil, false
}

// preprocessMCEXML 对内存中的XML字节切片执行零整树ECMA-376 Part 3 MCE预处理（不含MCE命名空间时零分配直通）
// 入参: data 原始XML字节切片, opts 可选MCE配置项
// 返回: []byte 预处理后的XML字节切片, error MCE校验、深度超限或语法错误
func preprocessMCEXML(data []byte, opts ...mceOption) ([]byte, error) {
	if !mceNeedsPreprocess(data) {
		return data, nil
	}
	data = stripUTF8BOM(data)
	st := newMCEState(opts...)
	sc := newXMLScanner(data)
	sc.emitComments = true
	sc.emitPI = true
	var out bytes.Buffer
	out.Grow(len(data))
	var rawAttrs []mceRawAttr
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			selfClose := sc.kind == xmlSelfClose
			rawName := string(sc.rawName)
			pfx, loc := mceSplitQName(rawName)
			rawAttrs = rawAttrs[:0]
			for i := range sc.attrs {
				an := string(sc.attrs[i].name)
				ap, al := mceSplitQName(an)
				rawAttrs = append(rawAttrs, mceRawAttr{
					rawName: an,
					prefix:  ap,
					local:   al,
					value:   decodeXMLText(sc.attrs[i].value),
					rawVal:  sc.attrs[i].value,
				})
			}
			if st.cfg.preserveAC != nil && !selfClose && st.skipDepth == 0 && loc == "AlternateContent" {
				parentIsAC := len(st.scopes) > 0 && st.scopes[len(st.scopes)-1].action == mceActionAC
				if !parentIsAC {
					elemNS := st.resolvePrefix(pfx)
					for _, a := range rawAttrs {
						if pfx == "" && a.prefix == "" && a.local == "xmlns" {
							elemNS = a.value
						} else if pfx != "" && a.prefix == "xmlns" && a.local == pfx {
							elemNS = a.value
						}
					}
					if elemNS == mceNamespaceURI && sc.tagStart >= 0 && sc.tagStart < len(data) {
						sub := newXMLScanner(data[sc.tagStart:])
						if sub.next() && sub.kind == xmlStart {
							sub.skipElement()
							rawAC := data[sc.tagStart : sc.tagStart+sub.pos]
							if st.cfg.preserveAC(rawAC) {
								if verr := mceValidatePreservedAC(st, rawAC); verr != nil {
									return nil, verr
								}
								pending := mceCollectMissingNSForRaw(st, rawAC)
								mceWritePreservedAC(&out, rawAC, pending)
								sc.skipElement()
								continue
							}
						}
					}
				}
			}
			res, err := st.enterStart(rawName, pfx, loc, rawAttrs, selfClose)
			if err != nil {
				return nil, err
			}
			if res.action == mceActionEmit {
				mceWriteStartTag(&out, rawName, res, selfClose)
			}
		case xmlEnd:
			if emit, rawName := st.leaveEnd(); emit {
				out.WriteString("</")
				out.WriteString(rawName)
				out.WriteByte('>')
			}
		case xmlText:
			if st.shouldEmitContent() {
				if sc.inCDATA {
					out.WriteString("<![CDATA[")
					out.Write(sc.text)
					out.WriteString("]]>")
				} else {
					out.Write(sc.text)
				}
			}
		case xmlComment:
			if st.shouldEmitContent() {
				out.WriteString("<!--")
				out.Write(sc.text)
				out.WriteString("-->")
			}
		case xmlPI:
			if st.shouldEmitContent() {
				out.WriteString("<?")
				out.Write(sc.rawName)
				if len(sc.text) > 0 {
					out.WriteByte(' ')
					out.Write(sc.text)
				}
				out.WriteString("?>")
			}
		}
	}
	if sc.strictErr != nil {
		return nil, sc.strictErr
	}
	return out.Bytes(), nil
}

// newMCEXMLReader 包装io.Reader返回常数内存流式ECMA-376 Part 3 MCE过滤读取器（无MCE命名空间时零双重解析直通）
// 入参: r 底层XML输入流, opts 可选MCE配置项
// 返回: io.Reader 流式MCE过滤读取器
func newMCEXMLReader(r io.Reader, opts ...mceOption) io.Reader {
	var copied []mceOption
	if len(opts) > 0 {
		copied = append([]mceOption(nil), opts...)
	}
	return &mceXMLReader{
		src:  r,
		opts: copied,
	}
}

// newMCEXMLReadCloser 包装io.ReadCloser返回带关闭透传的常数内存流式MCE过滤读取器（无MCE命名空间时零双重解析直通）
// 入参: rc 底层XML输入流, opts 可选MCE配置项
// 返回: io.ReadCloser 流式MCE过滤读取关闭器
func newMCEXMLReadCloser(rc io.ReadCloser, opts ...mceOption) io.ReadCloser {
	var copied []mceOption
	if len(opts) > 0 {
		copied = append([]mceOption(nil), opts...)
	}
	return &mceXMLReader{
		src:    rc,
		closer: rc,
		opts:   copied,
	}
}

// isUnderstood 判断命名空间URI在当前状态机配置下是否属于已知受支持命名空间
// 入参: uri 命名空间URI
// 返回: bool 是否受支持
func (s *mceState) isUnderstood(uri string) bool {
	if uri == "" {
		return false
	}
	if s.cfg.onlyUnderstood {
		return mceIsUnderstoodNS(uri, s.cfg.understoodNS)
	}
	if mceIsUnderstoodNS(uri, nil) {
		return true
	}
	if len(s.cfg.understoodNS) > 0 {
		return mceIsUnderstoodNS(uri, s.cfg.understoodNS)
	}
	return false
}

// resolvePrefix 按当前命名空间作用域栈解析前缀对应的URI（空前缀解析默认命名空间）
// 入参: prefix 命名空间前缀
// 返回: string 绑定URI，未绑定返回空串
func (s *mceState) resolvePrefix(prefix string) string {
	if prefix == "xml" {
		return xmlNSURI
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

// isIgnorable 判断目标命名空间URI在当前作用域栈中是否被标记为可忽略
// 入参: uri 命名空间URI
// 返回: bool 是否可忽略
func (s *mceState) isIgnorable(uri string) bool {
	if uri == "" {
		return false
	}
	for i := len(s.scopes) - 1; i >= 0; i-- {
		if s.scopes[i].ignorable != nil && s.scopes[i].ignorable[uri] {
			return true
		}
	}
	return false
}

// isProcessContent 判断目标命名空间与本地名在当前作用域栈中是否命中mc:ProcessContent
// 入参: uri 命名空间URI, local 元素本地名
// 返回: bool 是否应跳过元素本身并处理其子内容
func (s *mceState) isProcessContent(uri, local string) bool {
	for i := len(s.scopes) - 1; i >= 0; i-- {
		if mceMatchQNameList(s.scopes[i].processContent, uri, local) {
			return true
		}
	}
	return false
}

// isPreserveElement 判断目标可忽略元素在保留模式下是否命中mc:PreserveElements
// 入参: uri 命名空间URI, local 元素本地名
// 返回: bool 是否保留该元素
func (s *mceState) isPreserveElement(uri, local string) bool {
	if !s.cfg.preserveMode {
		return false
	}
	if mceMatchQNameList(s.cfg.preserveElems, uri, local) {
		return true
	}
	for i := len(s.scopes) - 1; i >= 0; i-- {
		if mceMatchQNameList(s.scopes[i].preserveElems, uri, local) {
			return true
		}
	}
	return false
}

// isPreserveAttr 判断目标可忽略属性在保留模式下是否命中mc:PreserveAttributes
// 入参: uri 命名空间URI, local 属性本地名
// 返回: bool 是否保留该属性
func (s *mceState) isPreserveAttr(uri, local string) bool {
	if !s.cfg.preserveMode {
		return false
	}
	if mceMatchQNameList(s.cfg.preserveAttrs, uri, local) {
		return true
	}
	for i := len(s.scopes) - 1; i >= 0; i-- {
		if mceMatchQNameList(s.scopes[i].preserveAttrs, uri, local) {
			return true
		}
	}
	return false
}

// parseQNameList 按当前作用域解析空格分隔的prefix:local或prefix:*限定名列表
// 入参: raw 原始空格分隔属性值
// 返回: []mceQName 解析后的限定名规则列表
func (s *mceState) parseQNameList(raw string) []mceQName {
	fields := strings.Fields(raw)
	if len(fields) == 0 {
		return nil
	}
	out := make([]mceQName, 0, len(fields))
	for _, tok := range fields {
		pfx, loc := mceSplitQName(tok)
		if pfx == "" || loc == "" {
			continue
		}
		if uri := s.resolvePrefix(pfx); uri != "" {
			out = append(out, mceQName{nsURI: uri, local: loc})
		}
	}
	return out
}

// shouldEmitContent 返回当前所处MCE作用域是否允许向外发射文本、注释或处理指令
// 返回: bool 是否允许发射内容事件
func (s *mceState) shouldEmitContent() bool {
	if s.skipDepth > 0 {
		return false
	}
	if len(s.scopes) > 0 && s.scopes[len(s.scopes)-1].action == mceActionAC {
		return false
	}
	return true
}

// isPrefixEmittedWithURI 判断给定前缀是否已在当前输出文档的已发射祖先元素中绑定为指定URI
// 入参: prefix 命名空间前缀, uri 期望绑定的命名空间URI
// 返回: bool 外层已发射祖先中该前缀当前生效绑定是否等于uri
func (s *mceState) isPrefixEmittedWithURI(prefix, uri string) bool {
	if prefix == "xml" {
		return uri == xmlNSURI
	}
	for i := len(s.scopes) - 1; i >= 0; i-- {
		if s.scopes[i].action != mceActionEmit {
			continue
		}
		for j := len(s.scopes[i].emittedNS) - 1; j >= 0; j-- {
			if s.scopes[i].emittedNS[j].prefix == prefix {
				return s.scopes[i].emittedNS[j].uri == uri
			}
		}
	}
	return false
}

// enterStart 对当前开始或自闭合元素执行完整的ECMA-376 Part 3规则判定、作用域入栈与属性过滤
// 入参: rawName 原始元素限定名, prefix 元素前缀, local 元素本地名, attrs 原始属性列表, selfClose 是否为自闭合元素
// 返回: mceStartResult 处置动作与过滤后属性, error MustUnderstand拒绝或深度超限错误
func (s *mceState) enterStart(rawName, prefix, local string, attrs []mceRawAttr, selfClose bool) (mceStartResult, error) {
	if s.skipDepth > 0 {
		if !selfClose {
			s.skipDepth++
		}
		return mceStartResult{action: mceActionSkipSubtree}, nil
	}
	if len(s.scopes) >= s.cfg.maxDepth {
		return mceStartResult{}, fmt.Errorf("%w: mce nesting depth exceeds limit %d", ErrLimitExceeded, s.cfg.maxDepth)
	}
	nsBase := len(s.nsStack)
	var declaredNS []mceNSBinding
	declaredSet := make(map[string]bool)
	for _, a := range attrs {
		if a.prefix == "" && a.local == "xmlns" {
			s.nsStack = append(s.nsStack, mceNSBinding{prefix: "", uri: a.value})
			declaredNS = append(declaredNS, mceNSBinding{prefix: "", uri: a.value})
			declaredSet[""] = true
		} else if a.prefix == "xmlns" && a.local != "" {
			s.nsStack = append(s.nsStack, mceNSBinding{prefix: a.local, uri: a.value})
			declaredNS = append(declaredNS, mceNSBinding{prefix: a.local, uri: a.value})
			declaredSet[a.local] = true
		}
	}
	elemNS := s.resolvePrefix(prefix)
	parentIsAC := len(s.scopes) > 0 && s.scopes[len(s.scopes)-1].action == mceActionAC
	if parentIsAC {
		par := &s.scopes[len(s.scopes)-1]
		if elemNS == mceNamespaceURI && local == "Choice" {
			matched := false
			if !par.acSelected {
				var reqStr string
				for _, a := range attrs {
					if a.prefix == "" && a.local == "Requires" {
						reqStr = a.value
						break
					}
				}
				fields := strings.Fields(reqStr)
				if len(fields) > 0 {
					matched = true
					for _, rp := range fields {
						ru := s.resolvePrefix(rp)
						if ru == "" || !s.isUnderstood(ru) {
							matched = false
							break
						}
					}
				}
			}
			if !matched {
				s.nsStack = s.nsStack[:nsBase]
				if !selfClose {
					s.skipDepth = 1
				}
				return mceStartResult{action: mceActionSkipSubtree}, nil
			}
			par.acSelected = true
		} else if elemNS == mceNamespaceURI && local == "Fallback" {
			if par.acSelected {
				s.nsStack = s.nsStack[:nsBase]
				if !selfClose {
					s.skipDepth = 1
				}
				return mceStartResult{action: mceActionSkipSubtree}, nil
			}
			par.acSelected = true
		} else {
			s.nsStack = s.nsStack[:nsBase]
			if !selfClose {
				s.skipDepth = 1
			}
			return mceStartResult{action: mceActionSkipSubtree}, nil
		}
	}
	scope := mceScope{
		rawName:   rawName,
		nsURI:     elemNS,
		local:     local,
		nsBaseLen: nsBase,
	}
	var mustUnderstandVals []string
	for _, a := range attrs {
		if a.prefix == "" || a.prefix == "xmlns" {
			continue
		}
		if s.resolvePrefix(a.prefix) != mceNamespaceURI {
			continue
		}
		switch a.local {
		case "MustUnderstand":
			mustUnderstandVals = append(mustUnderstandVals, a.value)
		case "Ignorable":
			for _, ip := range strings.Fields(a.value) {
				if iu := s.resolvePrefix(ip); iu != "" {
					if scope.ignorable == nil {
						scope.ignorable = make(map[string]bool)
					}
					scope.ignorable[iu] = true
				}
			}
		case "ProcessContent":
			if list := s.parseQNameList(a.value); len(list) > 0 {
				scope.processContent = append(scope.processContent, list...)
			}
		case "PreserveElements":
			if list := s.parseQNameList(a.value); len(list) > 0 {
				scope.preserveElems = append(scope.preserveElems, list...)
			}
		case "PreserveAttributes":
			if list := s.parseQNameList(a.value); len(list) > 0 {
				scope.preserveAttrs = append(scope.preserveAttrs, list...)
			}
		}
	}
	s.scopes = append(s.scopes, scope)
	cur := &s.scopes[len(s.scopes)-1]
	action := mceActionEmit
	if parentIsAC {
		action = mceActionUnwrap
	} else if elemNS == mceNamespaceURI && local == "AlternateContent" {
		if s.acDepth >= s.cfg.maxDepth {
			s.scopes = s.scopes[:len(s.scopes)-1]
			s.nsStack = s.nsStack[:nsBase]
			return mceStartResult{}, fmt.Errorf("%w: mce AlternateContent nesting depth exceeds limit %d", ErrLimitExceeded, s.cfg.maxDepth)
		}
		action = mceActionAC
	} else if elemNS != "" && s.isIgnorable(elemNS) && !s.isUnderstood(elemNS) {
		if s.isPreserveElement(elemNS, local) {
			action = mceActionEmit
		} else if s.isProcessContent(elemNS, local) {
			action = mceActionUnwrap
		} else {
			action = mceActionSkipSubtree
		}
	}
	cur.action = action
	if action == mceActionSkipSubtree {
		s.scopes = s.scopes[:len(s.scopes)-1]
		s.nsStack = s.nsStack[:nsBase]
		if !selfClose {
			s.skipDepth = 1
		}
		return mceStartResult{action: mceActionSkipSubtree}, nil
	}
	if s.cfg.mustUnderstand && len(mustUnderstandVals) > 0 {
		for _, val := range mustUnderstandVals {
			for _, mp := range strings.Fields(val) {
				mu := s.resolvePrefix(mp)
				if mu == "" || !s.isUnderstood(mu) {
					s.scopes = s.scopes[:len(s.scopes)-1]
					s.nsStack = s.nsStack[:nsBase]
					return mceStartResult{}, fmt.Errorf("%w: mce mustUnderstand namespace %q (%s) is not understood", ErrUnsupportedFormat, mp, mu)
				}
			}
		}
	}
	var res mceStartResult
	res.action = action
	res.nsURI = elemNS
	if action == mceActionEmit {
		filtered := make([]mceRawAttr, 0, len(attrs))
		for _, a := range attrs {
			if a.prefix == "xmlns" || (a.prefix == "" && a.local == "xmlns") {
				filtered = append(filtered, a)
				continue
			}
			if a.prefix != "" {
				ans := s.resolvePrefix(a.prefix)
				if ans == mceNamespaceURI {
					if !s.cfg.keepMCEAttrs {
						continue
					}
				} else if ans != "" && s.isIgnorable(ans) && !s.isUnderstood(ans) {
					if !s.isPreserveAttr(ans, a.local) {
						continue
					}
				}
			}
			filtered = append(filtered, a)
		}
		res.attrs = filtered
		var injectMap map[string]string
		addInject := func(pfx, uri string) {
			if uri == "" || pfx == "xml" || pfx == "xmlns" || declaredSet[pfx] {
				return
			}
			if injectMap == nil {
				injectMap = make(map[string]string)
			}
			injectMap[pfx] = uri
		}
		if len(s.scopes) >= 2 && len(s.scopes[len(s.scopes)-2].pendingNS) > 0 {
			for k, v := range s.scopes[len(s.scopes)-2].pendingNS {
				addInject(k, v)
			}
		}
		ensureEmittedPrefix := func(pfx string) {
			if pfx == "xml" || pfx == "xmlns" || declaredSet[pfx] {
				return
			}
			if uri := s.resolvePrefix(pfx); uri != "" && !s.isPrefixEmittedWithURI(pfx, uri) {
				addInject(pfx, uri)
			}
		}
		if prefix != "" || elemNS != "" {
			ensureEmittedPrefix(prefix)
		}
		for _, a := range filtered {
			if a.prefix == "" || a.prefix == "xmlns" {
				continue
			}
			ensureEmittedPrefix(a.prefix)
			if s.cfg.keepMCEAttrs && s.resolvePrefix(a.prefix) == mceNamespaceURI {
				switch a.local {
				case "Ignorable", "MustUnderstand":
					for _, tok := range strings.Fields(a.value) {
						ensureEmittedPrefix(tok)
					}
				case "ProcessContent", "PreserveElements", "PreserveAttributes":
					for _, tok := range strings.Fields(a.value) {
						if qp, _ := mceSplitQName(tok); qp != "" {
							ensureEmittedPrefix(qp)
						}
					}
				}
			}
		}
		if len(injectMap) > 0 {
			keys := make([]string, 0, len(injectMap))
			for k := range injectMap {
				keys = append(keys, k)
			}
			sort.Strings(keys)
			for _, k := range keys {
				res.injected = append(res.injected, mceNSBinding{prefix: k, uri: injectMap[k]})
			}
		}
		if len(declaredNS) > 0 || len(res.injected) > 0 {
			cur.emittedNS = make([]mceNSBinding, 0, len(declaredNS)+len(res.injected))
			cur.emittedNS = append(cur.emittedNS, declaredNS...)
			cur.emittedNS = append(cur.emittedNS, res.injected...)
		}
	} else {
		var inherited map[string]string
		if len(s.scopes) >= 2 && len(s.scopes[len(s.scopes)-2].pendingNS) > 0 {
			inherited = make(map[string]string, len(s.scopes[len(s.scopes)-2].pendingNS)+len(declaredNS))
			for k, v := range s.scopes[len(s.scopes)-2].pendingNS {
				inherited[k] = v
			}
		}
		for _, b := range declaredNS {
			if b.uri == mceNamespaceURI {
				continue
			}
			if inherited == nil {
				inherited = make(map[string]string, len(declaredNS))
			}
			inherited[b.prefix] = b.uri
		}
		cur.pendingNS = inherited
	}
	if selfClose {
		s.scopes = s.scopes[:len(s.scopes)-1]
		s.nsStack = s.nsStack[:nsBase]
		return res, nil
	}
	if action == mceActionAC {
		s.acDepth++
	}
	return res, nil
}

// leaveEnd 处理当前元素结束事件并弹出对应MCE作用域栈帧
// 返回: bool 是否应向外发射结束标签, string 对应原始结束标签名
func (s *mceState) leaveEnd() (bool, string) {
	if s.skipDepth > 0 {
		s.skipDepth--
		return false, ""
	}
	if len(s.scopes) == 0 {
		return false, ""
	}
	top := s.scopes[len(s.scopes)-1]
	s.scopes = s.scopes[:len(s.scopes)-1]
	s.nsStack = s.nsStack[:top.nsBaseLen]
	if top.action == mceActionAC && s.acDepth > 0 {
		s.acDepth--
	}
	return top.action == mceActionEmit, top.rawName
}

// currentEndNS 返回栈顶元素解析后的命名空间URI与本地名（供Token模式构造EndElement）
// 返回: string 命名空间URI, string 本地名
func (s *mceState) currentEndNS() (string, string) {
	if s.skipDepth > 0 || len(s.scopes) == 0 {
		return "", ""
	}
	top := s.scopes[len(s.scopes)-1]
	return top.nsURI, top.local
}

// InputOffset 返回底层XML流已读取的字节偏移量
// 返回: int64 字节偏移量
func (d *mceTokenDecoder) InputOffset() int64 {
	if d == nil || d.dec == nil {
		return 0
	}
	return d.dec.InputOffset()
}

// Token 返回经过ECMA-376 Part 3 MCE预处理且已解析命名空间URI的下一个标准xml.Token
// 返回: xml.Token 下一个有效Token, error 读取、语法或MCE错误
func (d *mceTokenDecoder) Token() (xml.Token, error) {
	return d.nextToken(true)
}

// RawToken 返回经过ECMA-376 Part 3 MCE预处理且保留原始命名空间前缀与补齐声明的下一个xml.Token
// 返回: xml.Token 下一个有效Token, error 读取、语法或MCE错误
func (d *mceTokenDecoder) RawToken() (xml.Token, error) {
	return d.nextToken(false)
}

// nextToken 按是否解析命名空间URI流式推进mceTokenDecoder直至产出下一个有效Token或结束
// 入参: resolveNS true返回已解析URI的标准Token，false保留原始前缀
// 返回: xml.Token 下一个有效Token, error 读取、语法或MCE错误
func (d *mceTokenDecoder) nextToken(resolveNS bool) (xml.Token, error) {
	if d == nil || d.dec == nil || d.st == nil {
		return nil, io.EOF
	}
	for {
		tok, err := d.dec.RawToken()
		if err != nil {
			if err == io.EOF && len(d.tagStack) > 0 {
				return nil, fmt.Errorf("%w: unexpected EOF with unclosed xml element %q", ErrUnsupportedFormat, d.tagStack[len(d.tagStack)-1])
			}
			return nil, err
		}
		switch t := tok.(type) {
		case xml.StartElement:
			rawName := t.Name.Local
			if t.Name.Space != "" {
				rawName = t.Name.Space + ":" + t.Name.Local
			}
			d.tagStack = append(d.tagStack, rawName)
			rawAttrs := make([]mceRawAttr, 0, len(t.Attr))
			for _, a := range t.Attr {
				rn := a.Name.Local
				if a.Name.Space != "" {
					rn = a.Name.Space + ":" + a.Name.Local
				}
				rawAttrs = append(rawAttrs, mceRawAttr{
					rawName: rn,
					prefix:  a.Name.Space,
					local:   a.Name.Local,
					value:   a.Value,
				})
			}
			res, merr := d.st.enterStart(rawName, t.Name.Space, t.Name.Local, rawAttrs, false)
			if merr != nil {
				return nil, merr
			}
			if res.action != mceActionEmit {
				continue
			}
			outAttrs := make([]xml.Attr, 0, len(res.attrs)+len(res.injected))
			for _, a := range res.attrs {
				if resolveNS {
					sp := ""
					if a.prefix == "xmlns" {
						sp = "xmlns"
					} else if a.prefix != "" {
						sp = d.st.resolvePrefix(a.prefix)
					}
					outAttrs = append(outAttrs, xml.Attr{Name: xml.Name{Space: sp, Local: a.local}, Value: a.value})
				} else {
					outAttrs = append(outAttrs, xml.Attr{Name: xml.Name{Space: a.prefix, Local: a.local}, Value: a.value})
				}
			}
			for _, inj := range res.injected {
				if inj.prefix == "" {
					outAttrs = append(outAttrs, xml.Attr{Name: xml.Name{Local: "xmlns"}, Value: inj.uri})
				} else {
					outAttrs = append(outAttrs, xml.Attr{Name: xml.Name{Space: "xmlns", Local: inj.prefix}, Value: inj.uri})
				}
			}
			name := t.Name
			if resolveNS {
				name = xml.Name{Space: res.nsURI, Local: t.Name.Local}
			}
			return xml.StartElement{Name: name, Attr: outAttrs}, nil
		case xml.EndElement:
			rawName := t.Name.Local
			if t.Name.Space != "" {
				rawName = t.Name.Space + ":" + t.Name.Local
			}
			if len(d.tagStack) == 0 || d.tagStack[len(d.tagStack)-1] != rawName {
				return nil, fmt.Errorf("%w: mismatched xml closing tag </%s>", ErrUnsupportedFormat, rawName)
			}
			d.tagStack = d.tagStack[:len(d.tagStack)-1]
			nsURI, loc := d.st.currentEndNS()
			emit, _ := d.st.leaveEnd()
			if !emit {
				continue
			}
			if resolveNS {
				return xml.EndElement{Name: xml.Name{Space: nsURI, Local: loc}}, nil
			}
			return t, nil
		case xml.CharData, xml.Comment, xml.ProcInst, xml.Directive:
			if d.st.shouldEmitContent() {
				return xml.CopyToken(t), nil
			}
		}
	}
}

// Read 以常数内存流式读取经ECMA-376 Part 3 MCE预处理后的XML字节切片（不含MCE命名空间时走零双重解析块透传）
// 入参: p 目标接收字节切片
// 返回: int 实际写入字节数, error 读取、语法、闭合错配或MCE错误
func (r *mceXMLReader) Read(p []byte) (int, error) {
	if r == nil {
		return 0, io.EOF
	}
	if !r.fastDone {
		n, err, switched := r.readFast(p)
		if !switched {
			return n, err
		}
	}
	for r.buf.Len() == 0 {
		if r.err != nil {
			return 0, r.err
		}
		if r.eof {
			return 0, io.EOF
		}
		if !r.pumpOne() {
			if r.err != nil {
				return 0, r.err
			}
			if r.buf.Len() == 0 {
				return 0, io.EOF
			}
		}
	}
	return r.buf.Read(p)
}

// Close 关闭底层XML输入流（若实现了io.Closer）
// 返回: error 关闭错误
func (r *mceXMLReader) Close() error {
	if r != nil && r.closer != nil {
		return r.closer.Close()
	}
	return nil
}

// readFast 在尚未检测到markup-compatibility/2006命名空间时以词法感知固定内存窗透传原始字节并维护完整祖先命名空间栈，命中MCE或超长标签时无缝切换至完整状态机
// 入参: p 目标接收字节切片
// 返回: int 实际写入字节数, error 读取错误或EOF, bool 是否已切换至完整MCE状态机
func (r *mceXMLReader) readFast(p []byte) (int, error, bool) {
	for {
		if r.fastRead < r.fastReady {
			n := copy(p, r.fastBuf[r.fastRead:r.fastReady])
			r.fastRead += n
			if n > 0 {
				r.everEmitted = true
			}
			return n, nil, false
		}
		if r.fastRead > 0 {
			rem := copy(r.fastBuf, r.fastBuf[r.fastRead:])
			r.fastBuf = r.fastBuf[:rem]
			r.fastScanPos -= r.fastRead
			if r.fastScanPos < 0 {
				r.fastScanPos = 0
			}
			r.fastRead = 0
			r.fastReady = 0
		}
		if r.pendingSwitch {
			r.pendingSwitch = false
			r.switchToMCE(0)
			return 0, nil, true
		}
		if r.fastEOF && len(r.fastBuf) == 0 {
			if r.fastSrcErr != nil {
				err := r.fastSrcErr
				r.err = err
				return 0, err, false
			}
			r.eof = true
			return 0, io.EOF, false
		}
		if !r.fastEOF {
			if cap(r.fastBuf) < mceStreamFastChunkBytes {
				nb := make([]byte, len(r.fastBuf), mceStreamFastChunkBytes)
				copy(nb, r.fastBuf)
				r.fastBuf = nb
			}
			zeroReads := 0
			for len(r.fastBuf) < mceStreamFastChunkBytes {
				n, rerr := r.src.Read(r.fastBuf[len(r.fastBuf):cap(r.fastBuf)])
				if n > 0 {
					r.fastBuf = r.fastBuf[:len(r.fastBuf)+n]
					zeroReads = 0
				}
				if rerr != nil {
					if rerr != io.EOF {
						r.fastSrcErr = rerr
					}
					r.fastEOF = true
					break
				}
				if n == 0 {
					zeroReads++
					if zeroReads >= mceStreamMaxZeroReads {
						r.fastSrcErr = io.ErrNoProgress
						r.fastEOF = true
						break
					}
				}
			}
		}
		if len(r.fastBuf) == 0 {
			if r.fastSrcErr != nil {
				err := r.fastSrcErr
				r.err = err
				return 0, err, false
			}
			r.eof = true
			return 0, io.EOF, false
		}
		if r.advanceFastScan() {
			return 0, nil, true
		}
	}
}

// advanceFastScan 按XML词法边界推进流式快路径缓冲区，维护祖先命名空间栈并在命中MCE命名空间或超长标签时触发安全切换
// 返回: bool 是否已立即切换至完整MCE状态机
func (r *mceXMLReader) advanceFastScan() bool {
	buf := r.fastBuf
	n := len(buf)
	pos := r.fastScanPos
	for pos < n {
		switch r.fastState {
		case mceFastText:
			lt := bytes.IndexByte(buf[pos:], '<')
			if lt < 0 {
				r.fastScanPos = n
				r.fastReady = n
				return false
			}
			pos += lt
			if pos+1 >= n {
				if r.fastEOF {
					r.fastScanPos = n
					r.fastReady = n
					return false
				}
				r.fastScanPos = pos
				r.fastReady = pos
				return false
			}
			next := buf[pos+1]
			if next == '!' {
				rem := buf[pos:]
				if !r.fastEOF && len(rem) < 9 && (bytes.HasPrefix([]byte("<![CDATA["), rem) || bytes.HasPrefix([]byte("<!--"), rem)) {
					if pos > 0 {
						r.fastScanPos = pos
						r.fastReady = pos
						return false
					}
				}
				if bytes.HasPrefix(rem, []byte("<!--")) {
					r.fastState = mceFastComment
					pos += 4
					continue
				}
				if bytes.HasPrefix(rem, []byte("<![CDATA[")) {
					r.fastState = mceFastCDATA
					pos += 9
					continue
				}
				r.fastState = mceFastDOCTYPE
				r.fastDocQuote = 0
				r.fastDocBracket = 0
				r.fastDocComment = false
				pos += 2
				continue
			}
			if next == '?' {
				r.fastState = mceFastPI
				pos += 2
				continue
			}
			if next == '/' {
				gt := bytes.IndexByte(buf[pos+2:], '>')
				if gt < 0 {
					if r.fastEOF {
						r.fastScanPos = n
						r.fastReady = n
						return false
					}
					if pos > 0 {
						r.fastScanPos = pos
						r.fastReady = pos
						return false
					}
					r.switchToMCE(0)
					return true
				}
				endName := string(bytes.TrimSpace(buf[pos+2 : pos+2+gt]))
				if len(r.fastAncestors) > 0 && r.fastAncestors[len(r.fastAncestors)-1].rawName == endName {
					r.fastAncestors = r.fastAncestors[:len(r.fastAncestors)-1]
				}
				pos += 2 + gt + 1
				continue
			}
			var quote byte
			tagEnd := -1
			for j := pos + 1; j < n; j++ {
				b := buf[j]
				if quote != 0 {
					if b == quote {
						quote = 0
					}
					continue
				}
				if b == '"' || b == '\'' {
					quote = b
				} else if b == '>' {
					tagEnd = j
					break
				}
			}
			if tagEnd < 0 {
				if r.fastEOF {
					r.fastScanPos = n
					r.fastReady = n
					return false
				}
				if pos > 0 {
					r.fastScanPos = pos
					r.fastReady = pos
					return false
				}
				r.switchToMCE(0)
				return true
			}
			tag := buf[pos : tagEnd+1]
			selfClose := tagEnd > pos+1 && buf[tagEnd-1] == '/'
			nameEnd := pos + 1
			for nameEnd < tagEnd && buf[nameEnd] != ' ' && buf[nameEnd] != '\t' && buf[nameEnd] != '\r' && buf[nameEnd] != '\n' && buf[nameEnd] != '/' {
				nameEnd++
			}
			rawName := string(buf[pos+1 : nameEnd])
			var nsBindings []mceNSBinding
			if bytes.Contains(tag, []byte("xmlns")) {
				tsc := newXMLScanner(tag)
				if tsc.next() && (tsc.kind == xmlStart || tsc.kind == xmlSelfClose) {
					selfClose = tsc.kind == xmlSelfClose
					rawName = string(tsc.rawName)
					for ai := range tsc.attrs {
						an := string(tsc.attrs[ai].name)
						ap, al := mceSplitQName(an)
						if ap == "" && al == "xmlns" {
							uri := decodeXMLText(tsc.attrs[ai].value)
							if uri == mceNamespaceURI {
								if !r.everEmitted {
									r.switchToMCE(0)
									return true
								}
								if pos > 0 {
									r.fastScanPos = pos
									r.fastReady = pos
									r.pendingSwitch = true
									return false
								}
								r.switchToMCE(0)
								return true
							}
							nsBindings = append(nsBindings, mceNSBinding{prefix: "", uri: uri})
						} else if ap == "xmlns" && al != "" {
							uri := decodeXMLText(tsc.attrs[ai].value)
							if uri == mceNamespaceURI {
								if !r.everEmitted {
									r.switchToMCE(0)
									return true
								}
								if pos > 0 {
									r.fastScanPos = pos
									r.fastReady = pos
									r.pendingSwitch = true
									return false
								}
								r.switchToMCE(0)
								return true
							}
							nsBindings = append(nsBindings, mceNSBinding{prefix: al, uri: uri})
						}
					}
				}
			}
			if !selfClose && rawName != "" {
				r.fastAncestors = append(r.fastAncestors, mceFastAncestor{
					rawName: rawName,
					ns:      nsBindings,
				})
			}
			pos = tagEnd + 1
		case mceFastComment:
			end := bytes.Index(buf[pos:], []byte("-->"))
			if end >= 0 {
				pos += end + 3
				r.fastState = mceFastText
				continue
			}
			if r.fastEOF {
				r.fastScanPos = n
				r.fastReady = n
				return false
			}
			safe := n - 2
			if safe > pos {
				pos = safe
			}
			r.fastScanPos = pos
			r.fastReady = pos
			return false
		case mceFastCDATA:
			end := bytes.Index(buf[pos:], []byte("]]>"))
			if end >= 0 {
				pos += end + 3
				r.fastState = mceFastText
				continue
			}
			if r.fastEOF {
				r.fastScanPos = n
				r.fastReady = n
				return false
			}
			safe := n - 2
			if safe > pos {
				pos = safe
			}
			r.fastScanPos = pos
			r.fastReady = pos
			return false
		case mceFastPI:
			end := bytes.Index(buf[pos:], []byte("?>"))
			if end >= 0 {
				pos += end + 2
				r.fastState = mceFastText
				continue
			}
			if r.fastEOF {
				r.fastScanPos = n
				r.fastReady = n
				return false
			}
			safe := n - 1
			if safe > pos {
				pos = safe
			}
			r.fastScanPos = pos
			r.fastReady = pos
			return false
		case mceFastDOCTYPE:
			if r.fastDocComment {
				end := bytes.Index(buf[pos:], []byte("-->"))
				if end >= 0 {
					pos += end + 3
					r.fastDocComment = false
					continue
				}
				if r.fastEOF {
					r.fastScanPos = n
					r.fastReady = n
					return false
				}
				safe := n - 2
				if safe > pos {
					pos = safe
				}
				r.fastScanPos = pos
				r.fastReady = pos
				return false
			}
			if r.fastDocQuote != 0 {
				q := bytes.IndexByte(buf[pos:], r.fastDocQuote)
				if q >= 0 {
					pos += q + 1
					r.fastDocQuote = 0
					continue
				}
				r.fastScanPos = n
				r.fastReady = n
				return false
			}
			b := buf[pos]
			if b == '<' {
				rem := buf[pos:]
				if !r.fastEOF && len(rem) < 4 && bytes.HasPrefix([]byte("<!--"), rem) {
					r.fastScanPos = pos
					r.fastReady = pos
					return false
				}
				if bytes.HasPrefix(rem, []byte("<!--")) {
					r.fastDocComment = true
					pos += 4
					continue
				}
				pos++
				continue
			}
			switch b {
			case '"', '\'':
				r.fastDocQuote = b
				pos++
			case '[':
				r.fastDocBracket++
				pos++
			case ']':
				if r.fastDocBracket > 0 {
					r.fastDocBracket--
				}
				pos++
			case '>':
				pos++
				if r.fastDocBracket == 0 {
					r.fastState = mceFastText
				}
			default:
				pos++
			}
		}
	}
	r.fastScanPos = pos
	r.fastReady = pos
	return false
}

// switchToMCE 将流式读取器从词法感知块透传模式无缝切换至完整ECMA-376 Part 3流式MCE状态机并恢复全部祖先命名空间栈
// 入参: offset fastBuf中尚未透传数据的起始偏移
func (r *mceXMLReader) switchToMCE(offset int) {
	tail := bytes.Clone(r.fastBuf[offset:])
	r.fastBuf = nil
	r.fastRead = 0
	r.fastReady = 0
	r.fastScanPos = 0
	var readers []io.Reader
	if len(tail) > 0 {
		readers = append(readers, bytes.NewReader(tail))
	}
	if !r.fastEOF {
		readers = append(readers, &mceRetryReader{r: r.src})
	} else if r.fastSrcErr != nil {
		readers = append(readers, &mceErrReader{err: r.fastSrcErr})
	}
	var merged io.Reader
	if len(readers) == 0 {
		merged = bytes.NewReader(nil)
	} else if len(readers) == 1 {
		merged = readers[0]
	} else {
		merged = io.MultiReader(readers...)
	}
	r.sc = newXMLStreamScanner(merged)
	r.st = newMCEState(r.opts...)
	if r.everEmitted {
		for _, anc := range r.fastAncestors {
			nsBase := len(r.st.nsStack)
			r.st.nsStack = append(r.st.nsStack, anc.ns...)
			pfx, loc := mceSplitQName(anc.rawName)
			r.st.scopes = append(r.st.scopes, mceScope{
				rawName:   anc.rawName,
				nsURI:     r.st.resolvePrefix(pfx),
				local:     loc,
				action:    mceActionEmit,
				nsBaseLen: nsBase,
				emittedNS: append([]mceNSBinding(nil), anc.ns...),
			})
			r.tagStack = append(r.tagStack, anc.rawName)
		}
	}
	r.fastAncestors = nil
	r.fastDone = true
}

// pumpOne 从流式XML扫描器拉取并经MCE状态机过滤一个事件写入内部输出缓冲
// 返回: bool 是否继续有后续事件可拉取
func (r *mceXMLReader) pumpOne() bool {
	if !r.sc.next() {
		if serr := r.sc.err(); serr != nil {
			r.err = serr
		} else if len(r.tagStack) > 0 {
			r.err = io.ErrUnexpectedEOF
		} else {
			r.eof = true
		}
		return false
	}
	switch r.sc.event() {
	case xmlStart, xmlSelfClose:
		selfClose := r.sc.event() == xmlSelfClose
		rawName := string(r.sc.rawName)
		if !selfClose {
			r.tagStack = append(r.tagStack, rawName)
		}
		pfx, loc := mceSplitQName(rawName)
		rawAttrs := make([]mceRawAttr, 0, len(r.sc.attrs))
		for i := range r.sc.attrs {
			an := string(r.sc.attrs[i].name)
			ap, al := mceSplitQName(an)
			rawAttrs = append(rawAttrs, mceRawAttr{
				rawName: an,
				prefix:  ap,
				local:   al,
				value:   decodeXMLText(r.sc.attrs[i].value),
				rawVal:  r.sc.attrs[i].value,
			})
		}
		res, err := r.st.enterStart(rawName, pfx, loc, rawAttrs, selfClose)
		if err != nil {
			r.err = err
			return false
		}
		if res.action == mceActionEmit {
			mceWriteStartTag(&r.buf, rawName, res, selfClose)
		}
	case xmlEnd:
		endName := string(r.sc.rawName)
		if len(r.tagStack) == 0 || r.tagStack[len(r.tagStack)-1] != endName {
			r.err = fmt.Errorf("%w: malformed xml: mismatched closing tag </%s>", ErrUnsupportedFormat, endName)
			return false
		}
		r.tagStack = r.tagStack[:len(r.tagStack)-1]
		if emit, rawName := r.st.leaveEnd(); emit {
			r.buf.WriteString("</")
			r.buf.WriteString(rawName)
			r.buf.WriteByte('>')
		}
	case xmlText:
		if r.st.shouldEmitContent() {
			if r.sc.inCDATA {
				r.buf.WriteString("<![CDATA[")
				r.buf.Write(r.sc.text)
				r.buf.WriteString("]]>")
			} else {
				r.buf.Write(r.sc.text)
			}
		}
	}
	return true
}

// Read 直接返回既定底层读取错误
// 入参: p 目标字节切片
// 返回: int 恒为0, error 既定错误
func (e *mceErrReader) Read(p []byte) (int, error) {
	return 0, e.err
}

// Read 包装底层io.Reader并对连续(0,nil)返回重试有限次以遵守io.Reader契约
// 入参: p 目标字节切片
// 返回: int 实际读取字节数, error 读取错误或io.ErrNoProgress
func (r *mceRetryReader) Read(p []byte) (int, error) {
	if r == nil || r.r == nil {
		return 0, io.EOF
	}
	for i := 0; i < mceStreamMaxZeroReads; i++ {
		n, err := r.r.Read(p)
		if n > 0 || err != nil {
			return n, err
		}
	}
	return 0, io.ErrNoProgress
}
