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
	"io"
	"sort"
	"strings"
)

// ECMA-376 Part 3 MCE预处理常量定义
const (
	mceNamespaceURI         = nsMarkupCompat
	mceStreamFastChunkBytes = 32 * 1024
	mceStreamMaxZeroReads   = 100
	mceBypassPeekBytes      = 4096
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
	mceNSURIMarkerBytes      = []byte(nsMarkupCompat)
	mceFeatureXmlns          = []byte("xmlns")
	mceFeatureIgnorable      = []byte("Ignorable")
	mceFeatureAC             = []byte("AlternateContent")
	mceFeatureProcessContent = []byte("ProcessContent")
	mceFeaturePreserveElems  = []byte("PreserveElements")
	mceFeaturePreserveAttrs  = []byte("PreserveAttributes")
	mceFeatureMCPrefix       = []byte("mc:")
	mceFeatureCharRef        = []byte("&#")
)

// mceElemAction 表示MCE预处理器对当前XML元素的流式处置动作
type mceElemAction uint8

// mceFastLexState 表示流式MCE快路径词法扫描器的当前上下文状态
type mceFastLexState uint8

// mceFastAncestor 表示流式快路径透传期间记录的未闭合祖先元素名称偏移与命名空间声明
type mceFastAncestor struct {
	nameOff int
	nameLen int
	ns      []mceNSBinding
}

// mceQName 表示命名空间URI与本地名的限定匹配对（local为"*"时通配该命名空间全部名称）
type mceQName struct {
	nsURI string
	local string
}

// mceNSBinding 表示单个作用域内的XML命名空间前缀绑定条目
type mceNSBinding struct {
	prefix     string
	uri        string
	isMCE      bool
	understood bool
	emitted    bool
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
	mustUnderstand bool
	keepMCEAttrs   bool
}

// mceOption 定义函数式MCE预处理器配置选项
type mceOption func(*mceConfig)

// mceScope 保存单层XML元素作用域内的命名空间、可忽略集、内容提升、保留规则与待补写命名空间
type mceScope struct {
	rawName         string
	nsURI           string
	local           string
	action          mceElemAction
	nsBaseLen       int
	ignorable       map[string]bool
	processContent  []mceQName
	preserveElems   []mceQName
	preserveAttrs   []mceQName
	pendingNS       map[string]string
	emittedNS       []mceNSBinding
	acSelected      bool
	fastPassthrough bool
	hasIgnorable    bool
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
	cfg             mceConfig
	nsStack         []mceNSBinding
	scopes          []mceScope
	skipDepth       int
	acDepth         int
	activeIgnorable int
}

// mceXMLReader 包装io.Reader并以常数内存单遍流式执行ECMA-376 Part 3 MCE过滤与前缀保真重序列化
type mceXMLReader struct {
	src             io.Reader
	closer          io.Closer
	opts            []mceOption
	fastDone        bool
	fastEOF         bool
	fastSrcErr      error
	everEmitted     bool
	pendingSwitch   bool
	fastBuf         []byte
	fastRead        int
	fastReady       int
	fastScanPos     int
	fastState       mceFastLexState
	fastDocQuote    byte
	fastDocBracket  int
	fastDocComment  bool
	fastDocPI       bool
	fastAncestors   []mceFastAncestor
	fastNameBuf     []byte
	sc              *xmlStreamScanner
	st              *mceState
	tagStack        []string
	rawAttrsScratch []mceRawAttr
	buf             bytes.Buffer
	eof             bool
	err             error
}

// mceBypassReadCloser 对不含MCE特征或仅根元素含已理解mc:Ignorable的XML流实施前4KB窥视与按词法边界直通旁路，延迟命中MCE时无缝切换完整状态机
type mceBypassReadCloser struct {
	src           io.ReadCloser
	opts          []mceOption
	inited        bool
	fallback      io.ReadCloser
	buf           []byte
	readPos       int
	readyPos      int
	scanPos       int
	lexState      mceFastLexState
	docQuote      byte
	docBracket    int
	docComment    bool
	docPI         bool
	ancestors     []mceFastAncestor
	nameBuf       []byte
	everEmitted   bool
	srcEOF        bool
	srcErr        error
	err           error
	pendingSwitch bool
	closed        bool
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

// mceWithPreserveAC 注册AlternateContent原样保真判定回调（仅用于需无损往返的现代图形、切换与控件分支，仍严格校验MustUnderstand）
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

// mceSplitQName 将原始限定名拆分为前缀与本地名
// 入参: raw 原始XML限定名字符串
// 返回: string 前缀（无前缀为空串）, string 本地名
func mceSplitQName(raw string) (string, string) {
	if idx := strings.IndexByte(raw, ':'); idx >= 0 {
		return raw[:idx], raw[idx+1:]
	}
	return "", raw
}

// mceSplitQNameBytes 零分配将原始限定名字节切片拆分为前缀与本地名字节视图
// 入参: raw 原始XML限定名字节切片
// 返回: []byte 前缀字节视图（无前缀为nil）, []byte 本地名字节视图
func mceSplitQNameBytes(raw []byte) ([]byte, []byte) {
	if idx := bytes.IndexByte(raw, ':'); idx >= 0 {
		return raw[:idx], raw[idx+1:]
	}
	return nil, raw
}

// mceAppendXMLAttrValue 向目标字节切片追加安全转义后的单个XML属性（优先保真原字节）
// 入参: dst 目标字节切片, name 完整属性名, rawVal 原始属性字节（可为nil）, decodedVal 已解码属性值
// 返回: []byte 追加后的字节切片
func mceAppendXMLAttrValue(dst []byte, name string, rawVal []byte, decodedVal string) []byte {
	dst = append(dst, ' ')
	dst = append(dst, name...)
	dst = append(dst, '=')
	if rawVal != nil {
		if bytes.IndexByte(rawVal, '"') < 0 {
			dst = append(dst, '"')
			dst = append(dst, rawVal...)
			return append(dst, '"')
		}
		if bytes.IndexByte(rawVal, '\'') < 0 {
			dst = append(dst, '\'')
			dst = append(dst, rawVal...)
			return append(dst, '\'')
		}
		dst = append(dst, '"')
		for _, b := range rawVal {
			if b == '"' {
				dst = append(dst, "&quot;"...)
			} else {
				dst = append(dst, b)
			}
		}
		return append(dst, '"')
	}
	dst = append(dst, '"')
	dst = appendXMLEscaped(dst, decodedVal)
	return append(dst, '"')
}

// mceAppendStartTag 向目标字节切片追加经过MCE过滤与命名空间补齐后的开始或自闭合XML标签
// 入参: dst 目标字节切片, rawName 原始元素限定名字节切片, res MCE开始裁决结果, selfClose 是否自闭合标签
// 返回: []byte 追加后的字节切片
func mceAppendStartTag(dst, rawName []byte, res mceStartResult, selfClose bool) []byte {
	dst = append(dst, '<')
	dst = append(dst, rawName...)
	for _, a := range res.attrs {
		dst = mceAppendXMLAttrValue(dst, a.rawName, a.rawVal, a.value)
	}
	for _, inj := range res.injected {
		name := "xmlns"
		if inj.prefix != "" {
			name = "xmlns:" + inj.prefix
		}
		dst = mceAppendXMLAttrValue(dst, name, nil, inj.uri)
	}
	if selfClose {
		return append(dst, '/', '>')
	}
	return append(dst, '>')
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

// mceScanPreservedAC 单遍状态机同步完成AlternateContent边界定位、MustUnderstand与标签闭合校验、缺失命名空间汇总与根开标签闭合位记录
// 入参: parent 外层MCE状态机, data 从AlternateContent起始处开始的字节切片, fullSlice 是否为已截断的完整片段
// 返回: int AlternateContent结束字节偏移, map[string]string 需补写到根开标签的命名空间映射, int 根开标签'>'相对偏移, error 校验或闭合错误
func mceScanPreservedAC(parent *mceState, data []byte, fullSlice bool) (int, map[string]string, int, error) {
	if fullSlice {
		data = stripUTF8BOM(data)
	}
	cloneCfg := parent.cfg
	cloneCfg.preserveAC = nil
	baseScopes := len(parent.scopes)
	clone := &mceState{
		cfg:     cloneCfg,
		nsStack: append([]mceNSBinding(nil), parent.nsStack...),
		scopes:  append([]mceScope(nil), parent.scopes...),
		acDepth: parent.acDepth,
	}
	var need map[string]string
	addNeed := func(pfx, uri string) {
		if (uri == "" && pfx != "") || pfx == "xml" || pfx == "xmlns" {
			return
		}
		if parent.isPrefixEmittedWithURI(pfx, uri) {
			return
		}
		if need == nil {
			need = make(map[string]string)
		}
		need[pfx] = uri
	}
	if len(parent.scopes) > 0 && len(parent.scopes[len(parent.scopes)-1].pendingNS) > 0 {
		for k, v := range parent.scopes[len(parent.scopes)-1].pendingNS {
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
		return parent.resolvePrefix(pfx)
	}
	requirePrefix := func(pfx string) {
		if pfx == "xml" || pfx == "xmlns" {
			return
		}
		if _, ok := hasLocalPrefix(pfx); ok {
			return
		}
		uri := parent.resolvePrefix(pfx)
		if uri != "" || pfx == "" {
			addNeed(pfx, uri)
		}
	}
	sub := acquireXMLScanner(data)
	defer releaseXMLScanner(sub)
	var rawAttrs []mceRawAttr
	var tagStack []string
	var rootDeclared map[string]bool
	var valErr error
	hasRoot := false
	gtPos := -1
	acEnd := 0
	for sub.next() {
		switch sub.kind {
		case xmlStart, xmlSelfClose:
			selfClose := sub.kind == xmlSelfClose
			isRoot := !hasRoot
			hasRoot = true
			if isRoot && sub.kind == xmlStart {
				gtPos = sub.pos - 1
			}
			rawName := string(sub.rawName)
			if !selfClose {
				tagStack = append(tagStack, rawName)
			}
			pfx, loc := mceSplitQName(rawName)
			nsBase := len(localNS)
			rawAttrs = rawAttrs[:0]
			for i := range sub.attrs {
				an := string(sub.attrs[i].name)
				ap, al := mceSplitQName(an)
				val := decodeXMLText(sub.attrs[i].value)
				rawAttrs = append(rawAttrs, mceRawAttr{
					rawName: an,
					prefix:  ap,
					local:   al,
					value:   val,
					rawVal:  sub.attrs[i].value,
				})
				if ap == "" && al == "xmlns" {
					localNS = append(localNS, mceNSBinding{prefix: "", uri: val})
					if isRoot {
						if rootDeclared == nil {
							rootDeclared = make(map[string]bool, 4)
						}
						rootDeclared[""] = true
					}
				} else if ap == "xmlns" && al != "" {
					localNS = append(localNS, mceNSBinding{prefix: al, uri: val})
					if isRoot {
						if rootDeclared == nil {
							rootDeclared = make(map[string]bool, 4)
						}
						rootDeclared[al] = true
					}
				}
			}
			if valErr == nil {
				if _, err := clone.enterStart(rawName, pfx, loc, rawAttrs, selfClose); err != nil {
					if fullSlice {
						return 0, nil, -1, err
					}
					valErr = err
				}
			}
			requirePrefix(pfx)
			elemNS := resolveEffective(pfx)
			for i := range rawAttrs {
				a := &rawAttrs[i]
				if a.prefix == "xmlns" || (a.prefix == "" && a.local == "xmlns") {
					continue
				}
				if a.prefix != "" {
					requirePrefix(a.prefix)
					if resolveEffective(a.prefix) == mceNamespaceURI {
						switch a.local {
						case "Ignorable", "MustUnderstand":
							for _, tok := range strings.Fields(a.value) {
								requirePrefix(tok)
							}
						case "ProcessContent", "PreserveElements", "PreserveAttributes":
							for _, tok := range strings.Fields(a.value) {
								if qp, _ := mceSplitQName(tok); qp != "" {
									requirePrefix(qp)
								}
							}
						}
					}
				} else if a.local == "Requires" && elemNS == mceNamespaceURI && loc == "Choice" {
					for _, tok := range strings.Fields(a.value) {
						requirePrefix(tok)
					}
				}
			}
			if selfClose {
				localNS = localNS[:nsBase]
				if isRoot {
					acEnd = sub.pos
					if !fullSlice {
						goto done
					}
				}
			} else {
				frames = append(frames, localFrame{nsBase: nsBase})
			}
		case xmlEnd:
			endName := string(sub.rawName)
			if len(tagStack) == 0 || tagStack[len(tagStack)-1] != endName {
				return 0, nil, -1, fmt.Errorf("%w: malformed xml: mismatched closing tag </%s>", ErrUnsupportedFormat, endName)
			}
			tagStack = tagStack[:len(tagStack)-1]
			if valErr == nil {
				clone.leaveEnd()
			}
			if len(frames) > 0 {
				top := frames[len(frames)-1]
				frames = frames[:len(frames)-1]
				localNS = localNS[:top.nsBase]
			}
			if !fullSlice && hasRoot && len(tagStack) == 0 {
				acEnd = sub.pos
				goto done
			}
		}
	}
done:
	if sub.strictErr != nil {
		return acEnd, nil, -1, sub.strictErr
	}
	if valErr != nil {
		return acEnd, nil, -1, valErr
	}
	if !hasRoot || len(tagStack) > 0 || clone.skipDepth > 0 || len(clone.scopes) != baseScopes {
		return acEnd, nil, -1, fmt.Errorf("%w: unclosed preserved AlternateContent element", io.ErrUnexpectedEOF)
	}
	if len(need) > 0 && len(rootDeclared) > 0 {
		for k := range rootDeclared {
			delete(need, k)
		}
		if len(need) == 0 {
			need = nil
		}
	}
	if fullSlice {
		acEnd = len(data)
	}
	return acEnd, need, gtPos, nil
}

// mceProcessSubtreeInto 在当前MCE状态机上下文中对捕获的AlternateContent原始子树执行常规MCE协商并直接写出至目标缓冲
// 入参: st 当前MCE状态机, buf 目标字节缓冲区, raw 捕获的完整元素原始字节切片
// 返回: error MCE校验、闭合错配或截断错误
func mceProcessSubtreeInto(st *mceState, buf *bytes.Buffer, raw []byte) error {
	raw = stripUTF8BOM(raw)
	baseScopes := len(st.scopes)
	sub := acquireXMLScanner(raw)
	defer releaseXMLScanner(sub)
	var rawAttrs []mceRawAttr
	var tagStack []string
	hasRoot := false
	for sub.next() {
		switch sub.kind {
		case xmlStart, xmlSelfClose:
			hasRoot = true
			selfClose := sub.kind == xmlSelfClose
			rawName := string(sub.rawName)
			if !selfClose {
				tagStack = append(tagStack, rawName)
			}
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
			res, err := st.enterStart(rawName, pfx, loc, rawAttrs, selfClose)
			if err != nil {
				return err
			}
			if res.action == mceActionEmit {
				mceWriteStartTag(buf, rawName, res, selfClose)
			}
		case xmlEnd:
			endName := string(sub.rawName)
			if len(tagStack) == 0 || tagStack[len(tagStack)-1] != endName {
				return fmt.Errorf("%w: malformed xml: mismatched closing tag </%s>", ErrUnsupportedFormat, endName)
			}
			tagStack = tagStack[:len(tagStack)-1]
			if emit, rawName := st.leaveEnd(); emit {
				buf.WriteString("</")
				buf.WriteString(rawName)
				buf.WriteByte('>')
			}
		case xmlText:
			if st.shouldEmitContent() {
				if sub.inCDATA {
					buf.WriteString("<![CDATA[")
					buf.Write(sub.text)
					buf.WriteString("]]>")
				} else {
					buf.Write(sub.text)
				}
			}
		}
	}
	if sub.strictErr != nil {
		return sub.strictErr
	}
	if !hasRoot || len(tagStack) > 0 || st.skipDepth > 0 || len(st.scopes) != baseScopes {
		return fmt.Errorf("%w: unclosed AlternateContent element", io.ErrUnexpectedEOF)
	}
	return nil
}

// mceWritePreservedACAt 向缓冲区写出经校验的原样保真AlternateContent并利用已定位gtPos零二次扫描补写pending命名空间
// 入参: buf 目标字节缓冲区, rawAC 原始AlternateContent完整字节切片, gtPos 根开标签闭合符'>'相对偏移, pending 已过滤待补写命名空间映射
func mceWritePreservedACAt(buf *bytes.Buffer, rawAC []byte, gtPos int, pending map[string]string) {
	rawAC = stripUTF8BOM(rawAC)
	if len(pending) == 0 || gtPos < 0 || gtPos >= len(rawAC) || rawAC[gtPos] != '>' {
		buf.Write(rawAC)
		return
	}
	keys := make([]string, 0, len(pending))
	for k := range pending {
		keys = append(keys, k)
	}
	sort.Strings(keys)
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

// mceStripRootTagAttrsInPlace 在XML开始标签字节切片中原地用ASCII空格覆写指定名称集合的属性区间实现零拷贝剥离
// 入参: tag 开始或自闭合标签完整字节切片, dropNames 需剥离的属性完整限定名集合
// 返回: bool 是否全部命中并安全覆写
func mceStripRootTagAttrsInPlace(tag []byte, dropNames map[string]bool) bool {
	if len(tag) < 2 || tag[0] != '<' || len(dropNames) == 0 {
		return false
	}
	pos := 1
	n := len(tag)
	for pos < n && !isXMLSpace(tag[pos]) && tag[pos] != '>' && tag[pos] != '/' {
		pos++
	}
	dropped := 0
	for pos < n {
		for pos < n && isXMLSpace(tag[pos]) {
			pos++
		}
		if pos >= n || tag[pos] == '>' || tag[pos] == '/' {
			break
		}
		attrStart := pos
		for pos < n && !isXMLSpace(tag[pos]) && tag[pos] != '=' && tag[pos] != '>' && tag[pos] != '/' {
			pos++
		}
		nameBytes := tag[attrStart:pos]
		for pos < n && isXMLSpace(tag[pos]) {
			pos++
		}
		if pos >= n || tag[pos] != '=' {
			return false
		}
		pos++
		for pos < n && isXMLSpace(tag[pos]) {
			pos++
		}
		if pos >= n || (tag[pos] != '"' && tag[pos] != '\'') {
			return false
		}
		q := tag[pos]
		pos++
		end := bytes.IndexByte(tag[pos:], q)
		if end < 0 {
			return false
		}
		pos += end + 1
		if dropNames[string(nameBytes)] {
			for i := attrStart; i < pos; i++ {
				tag[i] = ' '
			}
			dropped++
		}
	}
	return dropped == len(dropNames)
}

// mceTryFastStripRootIgnorable 检测XML是否仅根开标签含mc:Ignorable且正文无任何未理解忽略前缀与MCE元素，命中则跳过正文全量XML扫描
// 入参: data 原始XML字节切片, cfg MCE配置, inPlace 是否允许原地空格覆写根开标签属性实现零拷贝返回
// 返回: []byte 处理后的XML字节切片, bool 是否命中快路
func mceTryFastStripRootIgnorable(data []byte, cfg mceConfig, inPlace bool) ([]byte, bool) {
	if cfg.onlyUnderstood || cfg.keepMCEAttrs {
		return nil, false
	}
	rootStart, rootEnd, ok := mceFindRootStartTag(data)
	if !ok || rootEnd > len(data) {
		return nil, false
	}
	tail := data[rootEnd:]
	if bytes.Contains(tail, mceFeatureXmlns) ||
		bytes.Contains(tail, mceNSURIMarkerBytes) ||
		bytes.Contains(tail, mceFeatureAC) ||
		bytes.Contains(tail, mceFeatureMCPrefix) ||
		bytes.Contains(tail, mceFeatureCharRef) {
		return nil, false
	}
	rootTag := data[rootStart:rootEnd]
	sc := acquireXMLScanner(rootTag)
	if !sc.next() || (sc.kind != xmlStart && sc.kind != xmlSelfClose) || sc.strictErr != nil || sc.pos != len(rootTag) {
		releaseXMLScanner(sc)
		return nil, false
	}
	selfClose := sc.kind == xmlSelfClose
	rawName := string(sc.rawName)
	pfx, loc := mceSplitQName(rawName)
	rawAttrs := make([]mceRawAttr, 0, len(sc.attrs))
	nsMap := make(map[string]string, 8)
	var mcPrefixes []string
	for i := range sc.attrs {
		an := string(sc.attrs[i].name)
		ap, al := mceSplitQName(an)
		val := decodeXMLText(sc.attrs[i].value)
		rawAttrs = append(rawAttrs, mceRawAttr{
			rawName: an,
			prefix:  ap,
			local:   al,
			value:   val,
			rawVal:  sc.attrs[i].value,
		})
		if ap == "" && al == "xmlns" {
			nsMap[""] = val
			if val == mceNamespaceURI {
				releaseXMLScanner(sc)
				return nil, false
			}
		} else if ap == "xmlns" && al != "" {
			nsMap[al] = val
			if val == mceNamespaceURI {
				mcPrefixes = append(mcPrefixes, al)
			}
		}
	}
	releaseXMLScanner(sc)
	if len(mcPrefixes) == 0 {
		return nil, false
	}
	elemNS := nsMap[pfx]
	if elemNS == mceNamespaceURI {
		return nil, false
	}
	for _, mp := range mcPrefixes {
		if mp != "mc" && bytes.Contains(tail, []byte(mp+":")) {
			return nil, false
		}
	}
	hasIgnorable := false
	for _, a := range rawAttrs {
		if a.prefix == "" || a.prefix == "xmlns" {
			continue
		}
		if nsMap[a.prefix] != mceNamespaceURI {
			continue
		}
		if a.local != "Ignorable" {
			return nil, false
		}
		hasIgnorable = true
		for _, ip := range strings.Fields(a.value) {
			iu := nsMap[ip]
			if iu == "" {
				continue
			}
			if !mceIsUnderstoodNS(iu, cfg.understoodNS) {
				if ip == pfx || bytes.Contains(tail, []byte(ip+":")) {
					return nil, false
				}
			}
		}
	}
	if !hasIgnorable {
		return nil, false
	}
	st := &mceState{cfg: cfg}
	res, err := st.enterStart(rawName, pfx, loc, rawAttrs, selfClose)
	if err != nil || res.action != mceActionEmit || len(res.injected) > 0 {
		return nil, false
	}
	if len(res.attrs) == len(rawAttrs) {
		return data, true
	}
	if inPlace {
		kept := make(map[string]bool, len(res.attrs))
		for _, ka := range res.attrs {
			kept[ka.rawName] = true
		}
		dropNames := make(map[string]bool, len(rawAttrs)-len(res.attrs))
		for _, ra := range rawAttrs {
			if !kept[ra.rawName] {
				dropNames[ra.rawName] = true
			}
		}
		if mceStripRootTagAttrsInPlace(rootTag, dropNames) {
			return data, true
		}
	}
	out := make([]byte, 0, len(data))
	out = append(out, data[:rootStart]...)
	out = mceAppendStartTag(out, []byte(rawName), res, selfClose)
	out = append(out, tail...)
	return out, true
}

// mceMayContainEncodedNS 按XML词法跳过注释、CDATA、PI与DOCTYPE并准确识别元素开始标签内含字符引用的xmlns声明以防止快路径绕过
// 入参: data XML原始字节切片
// 返回: bool 是否可能包含字符引用编码的命名空间URI
func mceMayContainEncodedNS(data []byte) bool {
	if !bytes.Contains(data, []byte("&#")) {
		return false
	}
	n := len(data)
	for i := 0; i < n; {
		lt := bytes.IndexByte(data[i:], '<')
		if lt < 0 {
			return false
		}
		i += lt
		if i+1 >= n {
			return false
		}
		next := data[i+1]
		if next == '!' {
			if i+4 <= n && bytes.Equal(data[i:i+4], []byte("<!--")) {
				end := bytes.Index(data[i+4:], []byte("-->"))
				if end < 0 {
					return false
				}
				i += 4 + end + 3
				continue
			}
			if i+9 <= n && bytes.Equal(data[i:i+9], []byte("<![CDATA[")) {
				end := bytes.Index(data[i+9:], []byte("]]>"))
				if end < 0 {
					return false
				}
				i += 9 + end + 3
				continue
			}
			after, ok := mceSkipDOCTYPE(data, i+2)
			if !ok {
				return false
			}
			i = after
			continue
		}
		if next == '?' {
			end := bytes.Index(data[i+2:], []byte("?>"))
			if end < 0 {
				return false
			}
			i += 2 + end + 2
			continue
		}
		if next == '/' {
			gt := bytes.IndexByte(data[i+2:], '>')
			if gt < 0 {
				return false
			}
			i += 2 + gt + 1
			continue
		}
		p := i + 1
		for p < n && !isXMLSpace(data[p]) && data[p] != '>' && data[p] != '/' {
			p++
		}
		for p < n {
			for p < n && isXMLSpace(data[p]) {
				p++
			}
			if p >= n {
				break
			}
			if data[p] == '>' {
				p++
				break
			}
			if data[p] == '/' {
				p++
				for p < n && isXMLSpace(data[p]) {
					p++
				}
				if p < n && data[p] == '>' {
					p++
				}
				break
			}
			anStart := p
			for p < n && !isXMLSpace(data[p]) && data[p] != '=' && data[p] != '>' && data[p] != '/' {
				p++
			}
			anEnd := p
			for p < n && isXMLSpace(data[p]) {
				p++
			}
			if p < n && data[p] == '=' {
				p++
				for p < n && isXMLSpace(data[p]) {
					p++
				}
				if p < n && (data[p] == '"' || data[p] == '\'') {
					q := data[p]
					p++
					valStart := p
					endOff := bytes.IndexByte(data[p:], q)
					var valEnd int
					if endOff < 0 {
						valEnd = n
						p = n
					} else {
						valEnd = valStart + endOff
						p = valEnd + 1
					}
					an := data[anStart:anEnd]
					if (len(an) == 5 && bytes.Equal(an, []byte("xmlns"))) || (len(an) > 6 && bytes.Equal(an[:6], []byte("xmlns:"))) {
						if bytes.IndexByte(data[valStart:valEnd], '&') >= 0 {
							return true
						}
					}
				} else {
					for p < n && !isXMLSpace(data[p]) && data[p] != '>' && data[p] != '/' {
						p++
					}
				}
			} else if anEnd == anStart {
				p++
			}
		}
		i = p
	}
	return false
}

// mceHasFeatureBytes 采用SIMD块扫描判断字节切片是否包含任何ECMA-376 Part 3 MCE特征标记
// 入参: data 待检测XML字节切片
// 返回: bool 是否命中MCE特征标记
func mceHasFeatureBytes(data []byte) bool {
	if len(data) == 0 {
		return false
	}
	if bytes.Contains(data, mceNSURIMarkerBytes) ||
		bytes.Contains(data, mceFeatureAC) ||
		bytes.Contains(data, mceFeatureIgnorable) ||
		bytes.Contains(data, mceFeatureProcessContent) ||
		bytes.Contains(data, mceFeaturePreserveElems) ||
		bytes.Contains(data, mceFeaturePreserveAttrs) ||
		bytes.Contains(data, mceFeatureMCPrefix) {
		return true
	}
	if bytes.Contains(data, mceFeatureXmlns) && bytes.Contains(data, mceFeatureCharRef) {
		return true
	}
	return false
}

// mceNeedsPreprocess 判断XML字节是否需要进入完整ECMA-376 Part 3 MCE预处理流程
// 入参: data XML原始字节切片
// 返回: bool 是否需要执行MCE预处理
func mceNeedsPreprocess(data []byte) bool {
	if len(data) == 0 || !bytes.Contains(data, mceFeatureXmlns) {
		return false
	}
	return bytes.Contains(data, mceNSURIMarkerBytes) || mceMayContainEncodedNS(data)
}

// mceSkipDOCTYPE 从<!声明起始后跳过包含内部子集、引号字符串、处理指令与注释的完整XML声明直至匹配结束符>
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
		if data[j] == '<' && j+2 <= n && data[j+1] == '?' {
			end := bytes.Index(data[j+2:], []byte("?>"))
			if end < 0 {
				return 0, false
			}
			j += 2 + end + 2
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

// preprocessMCEXML 对内存中的XML字节切片执行字节Span零拷贝拼接ECMA-376 Part 3 MCE预处理（未命中改写时零拷贝直通，不修改调用方入参切片）
// 入参: data 原始XML字节切片, opts 可选MCE配置项
// 返回: []byte 预处理后的XML字节切片, error MCE校验或语法错误
func preprocessMCEXML(data []byte, opts ...mceOption) ([]byte, error) {
	return preprocessMCEXMLCore(data, false, opts...)
}

// preprocessMCEXMLOwned 对调用方独占持有的XML字节切片执行ECMA-376 Part 3 MCE预处理，仅含mc:Ignorable属性时原地零拷贝剥离
// 入参: data 独占原始XML字节切片, opts 可选MCE配置项
// 返回: []byte 预处理后的XML字节切片, error MCE校验或语法错误
func preprocessMCEXMLOwned(data []byte, opts ...mceOption) ([]byte, error) {
	return preprocessMCEXMLCore(data, true, opts...)
}

// preprocessMCEXMLCore 执行内存XML字节切片ECMA-376 Part 3 MCE预处理核心逻辑
// 入参: data 原始XML字节切片, inPlace 是否允许根标签原地零拷贝剥离, opts 可选MCE配置项
// 返回: []byte 预处理后的XML字节切片, error MCE校验或语法错误
func preprocessMCEXMLCore(data []byte, inPlace bool, opts ...mceOption) ([]byte, error) {
	if !mceNeedsPreprocess(data) {
		return data, nil
	}
	data = stripUTF8BOM(data)
	cfg := newMCEConfig(opts...)
	if fastOut, ok := mceTryFastStripRootIgnorable(data, cfg, inPlace); ok {
		return fastOut, nil
	}
	st := &mceState{cfg: cfg}
	sc := acquireXMLScanner(data)
	defer releaseXMLScanner(sc)
	sc.emitComments = true
	sc.emitPI = true
	var out []byte
	flushPos := 0
	modified := false
	ensureOut := func() {
		if out == nil {
			out = make([]byte, 0, len(data))
		}
	}
	skipSpan := func(start, end int) {
		ensureOut()
		if start > flushPos {
			out = append(out, data[flushPos:start]...)
		}
		if end > flushPos {
			flushPos = end
		}
		modified = true
	}
	var rawAttrs []mceRawAttr
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			selfClose := sc.kind == xmlSelfClose
			if st.skipDepth > 0 {
				if !selfClose {
					st.skipDepth++
				}
				if sc.pos > flushPos {
					flushPos = sc.pos
				}
				continue
			}
			if st.tryFastPassthrough(sc.rawName, sc.attrs, selfClose) {
				continue
			}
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
						acStart := sc.tagStart
						acEnd, pending, gtPos, acErr := mceScanPreservedAC(st, data[acStart:], false)
						if acEnd > 0 {
							rawAC := data[acStart : acStart+acEnd]
							if st.cfg.preserveAC(rawAC) {
								if acErr != nil {
									return nil, acErr
								}
								sc.pos = acStart + acEnd
								sc.pendingPop = true
								if len(pending) > 0 {
									ensureOut()
									if acStart > flushPos {
										out = append(out, data[flushPos:acStart]...)
									}
									var tmp bytes.Buffer
									mceWritePreservedACAt(&tmp, rawAC, gtPos, pending)
									out = append(out, tmp.Bytes()...)
									flushPos = sc.pos
									modified = true
								}
								continue
							}
						} else if acErr != nil {
							return nil, acErr
						}
					}
				}
			}
			res, err := st.enterStart(rawName, pfx, loc, rawAttrs, selfClose)
			if err != nil {
				return nil, err
			}
			if res.action != mceActionEmit {
				skipSpan(sc.tagStart, sc.pos)
			} else if len(res.attrs) != len(rawAttrs) || len(res.injected) > 0 {
				ensureOut()
				if sc.tagStart > flushPos {
					out = append(out, data[flushPos:sc.tagStart]...)
				}
				out = mceAppendStartTag(out, sc.rawName, res, selfClose)
				flushPos = sc.pos
				modified = true
			}
		case xmlEnd:
			if st.skipDepth > 0 {
				st.skipDepth--
				if sc.pos > flushPos {
					flushPos = sc.pos
				}
				continue
			}
			if n := len(st.scopes); n > 0 && st.scopes[n-1].fastPassthrough {
				st.scopes = st.scopes[:n-1]
				continue
			}
			if emit, rawName := st.leaveEnd(); !emit {
				skipSpan(sc.tagStart, sc.pos)
			} else if len(sc.rawName) != len(rawName) || string(sc.rawName) != rawName {
				ensureOut()
				if sc.tagStart > flushPos {
					out = append(out, data[flushPos:sc.tagStart]...)
				}
				out = append(out, '<', '/')
				out = append(out, rawName...)
				out = append(out, '>')
				flushPos = sc.pos
				modified = true
			}
		case xmlText, xmlComment, xmlPI:
			if st.skipDepth > 0 {
				if sc.pos > flushPos {
					flushPos = sc.pos
				}
				continue
			}
			if !st.shouldEmitContent() {
				skipSpan(sc.tagStart, sc.pos)
			}
		}
	}
	if sc.strictErr != nil {
		return nil, sc.strictErr
	}
	if !modified {
		return data, nil
	}
	if flushPos < len(data) {
		out = append(out, data[flushPos:]...)
	}
	return out, nil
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

// newMCEBypassReadCloser 包装io.ReadCloser对无MCE特征或仅根标签含已理解mc:Ignorable的XML流按XML词法边界直通旁路，延迟命中MCE时无缝切换完整状态机
// 入参: rc 底层XML输入流, opts 可选MCE配置项
// 返回: io.ReadCloser 高速直通或完整MCE过滤读取关闭器
func newMCEBypassReadCloser(rc io.ReadCloser, opts ...mceOption) io.ReadCloser {
	var copied []mceOption
	if len(opts) > 0 {
		copied = append([]mceOption(nil), opts...)
	}
	cfg := newMCEConfig(copied...)
	if cfg.preserveAC != nil || cfg.onlyUnderstood || len(cfg.understoodNS) > 0 {
		return newMCEXMLReadCloser(rc, copied...)
	}
	return &mceBypassReadCloser{
		src:  rc,
		opts: copied,
	}
}

// mceScanTagEndFast 使用SIMD快速定位XML开始标签的闭合符>，引号包裹>时自动精扫
// 入参: buf 缓冲区切片, start 标签起始<的下标
// 返回: int 闭合符>的下标，未闭合返回-1
func mceScanTagEndFast(buf []byte, start int) int {
	n := len(buf)
	p := start + 1
	for p < n {
		gt := bytes.IndexByte(buf[p:], '>')
		if gt < 0 {
			return -1
		}
		cand := p + gt
		seg := buf[start+1 : cand]
		if bytes.IndexByte(seg, '"') < 0 && bytes.IndexByte(seg, '\'') < 0 {
			return cand
		}
		var quote byte
		for j := start + 1; j < n; j++ {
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
				return j
			}
		}
		return -1
	}
	return -1
}

// mceFindRootStartTag 在前导探测窗口内跳过BOM、空白、处理指令、注释与DOCTYPE声明并定位首个已闭合的根元素起始标签区间
// 入参: data 前导探测字节切片
// 返回: int 根元素起始标签<的下标, int 根元素起始标签闭合符>的下标, bool 是否已在data内确认出现并闭合
func mceFindRootStartTag(data []byte) (int, int, bool) {
	n := len(data)
	p := 0
	if n >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF {
		p = 3
	}
	for p < n {
		for p < n && isXMLSpace(data[p]) {
			p++
		}
		if p >= n || data[p] != '<' || p+1 >= n {
			return 0, 0, false
		}
		switch data[p+1] {
		case '?':
			idx := bytes.Index(data[p+2:], []byte("?>"))
			if idx < 0 {
				return 0, 0, false
			}
			p += 2 + idx + 2
		case '!':
			if p+4 <= n && data[p+2] == '-' && data[p+3] == '-' {
				idx := bytes.Index(data[p+4:], []byte("-->"))
				if idx < 0 {
					return 0, 0, false
				}
				p += 4 + idx + 3
				continue
			}
			if p+9 <= n && bytes.Equal(data[p+2:p+9], []byte("DOCTYPE")) {
				nextPos, ok := mceSkipDOCTYPE(data, p+2)
				if !ok {
					return 0, 0, false
				}
				p = nextPos
				continue
			}
			return 0, 0, false
		case '/':
			return 0, 0, false
		default:
			if isXMLSpace(data[p+1]) || data[p+1] == '<' || data[p+1] == '>' {
				return 0, 0, false
			}
			end := mceScanTagEndFast(data, p)
			if end < 0 {
				return 0, 0, false
			}
			return p, end, true
		}
	}
	return 0, 0, false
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
	return prefix == "" && uri == ""
}

// lookupPrefixBytes 在命名空间作用域栈上零分配查找指定前缀字节切片的当前生效绑定条目
// 入参: pfx 命名空间前缀字节切片（空切片表示默认命名空间）
// 返回: *mceNSBinding 命中的绑定条目指针，未声明返回nil
func (s *mceState) lookupPrefixBytes(pfx []byte) *mceNSBinding {
	for i := len(s.nsStack) - 1; i >= 0; i-- {
		if len(s.nsStack[i].prefix) == len(pfx) && string(pfx) == s.nsStack[i].prefix {
			return &s.nsStack[i]
		}
	}
	return nil
}

// tryFastPassthrough 零分配判定当前开始/自闭合元素是否完全无需MCE改写、属性过滤或命名空间注入，命中则直接压入轻量透传栈帧
// 入参: rawName 原始元素限定名字节切片, attrs 原始属性切片, selfClose 是否自闭合
// 返回: bool 是否可直接走字节Span零拷贝透传快路径
func (s *mceState) tryFastPassthrough(rawName []byte, attrs []xmlAttr, selfClose bool) bool {
	if s.skipDepth > 0 {
		return false
	}
	if n := len(s.scopes); n > 0 {
		top := &s.scopes[n-1]
		if top.action == mceActionAC || len(top.pendingNS) > 0 {
			return false
		}
	}
	pfx, _ := mceSplitQNameBytes(rawName)
	if len(pfx) == 0 {
		if b := s.lookupPrefixBytes(nil); b != nil {
			if b.isMCE || !b.emitted || (!b.understood && s.activeIgnorable > 0) {
				return false
			}
		}
	} else {
		if len(pfx) == 5 && string(pfx) == "xmlns" {
			return false
		}
		if len(pfx) != 3 || string(pfx) != "xml" {
			b := s.lookupPrefixBytes(pfx)
			if b == nil || b.isMCE || !b.emitted || (!b.understood && s.activeIgnorable > 0) {
				return false
			}
		}
	}
	for i := range attrs {
		ap, al := mceSplitQNameBytes(attrs[i].name)
		if len(ap) == 0 {
			if len(al) == 5 && string(al) == "xmlns" {
				return false
			}
			continue
		}
		if len(ap) == 5 && string(ap) == "xmlns" {
			return false
		}
		if len(ap) == 3 && string(ap) == "xml" {
			continue
		}
		b := s.lookupPrefixBytes(ap)
		if b == nil || b.isMCE || !b.emitted || (!b.understood && s.activeIgnorable > 0) {
			return false
		}
	}
	if !selfClose {
		s.scopes = append(s.scopes, mceScope{
			action:          mceActionEmit,
			nsBaseLen:       len(s.nsStack),
			fastPassthrough: true,
		})
	}
	return true
}

// enterStart 对当前开始或自闭合元素执行完整的ECMA-376 Part 3规则判定、作用域入栈与属性过滤
// 入参: rawName 原始元素限定名, prefix 元素前缀, local 元素本地名, attrs 原始属性列表, selfClose 是否为自闭合元素
// 返回: mceStartResult 处置动作与过滤后属性, error MustUnderstand拒绝错误
func (s *mceState) enterStart(rawName, prefix, local string, attrs []mceRawAttr, selfClose bool) (mceStartResult, error) {
	if s.skipDepth > 0 {
		if !selfClose {
			s.skipDepth++
		}
		return mceStartResult{action: mceActionSkipSubtree}, nil
	}
	nsBase := len(s.nsStack)
	var declaredNS []mceNSBinding
	var declaredSet map[string]bool
	for _, a := range attrs {
		if a.prefix == "" && a.local == "xmlns" {
			b := mceNSBinding{prefix: "", uri: a.value, isMCE: a.value == mceNamespaceURI, understood: s.isUnderstood(a.value)}
			s.nsStack = append(s.nsStack, b)
			declaredNS = append(declaredNS, b)
			if declaredSet == nil {
				declaredSet = make(map[string]bool, 4)
			}
			declaredSet[""] = true
		} else if a.prefix == "xmlns" && a.local != "" {
			b := mceNSBinding{prefix: a.local, uri: a.value, isMCE: a.value == mceNamespaceURI, understood: s.isUnderstood(a.value)}
			s.nsStack = append(s.nsStack, b)
			declaredNS = append(declaredNS, b)
			if declaredSet == nil {
				declaredSet = make(map[string]bool, 4)
			}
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
			if (uri == "" && pfx != "") || pfx == "xml" || pfx == "xmlns" || declaredSet[pfx] {
				return
			}
			if s.isPrefixEmittedWithURI(pfx, uri) {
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
			uri := s.resolvePrefix(pfx)
			if (uri != "" || pfx == "") && !s.isPrefixEmittedWithURI(pfx, uri) {
				addInject(pfx, uri)
			}
		}
		ensureEmittedPrefix(prefix)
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
			for i := nsBase; i < len(s.nsStack); i++ {
				s.nsStack[i].emitted = true
			}
			for _, inj := range res.injected {
				s.nsStack = append(s.nsStack, mceNSBinding{
					prefix:     inj.prefix,
					uri:        inj.uri,
					isMCE:      inj.uri == mceNamespaceURI,
					understood: s.isUnderstood(inj.uri),
					emitted:    true,
				})
			}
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
	if len(cur.ignorable) > 0 {
		cur.hasIgnorable = true
		s.activeIgnorable++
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
	if top.hasIgnorable && s.activeIgnorable > 0 {
		s.activeIgnorable--
	}
	if top.action == mceActionAC && s.acDepth > 0 {
		s.acDepth--
	}
	return top.action == mceActionEmit, top.rawName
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

// readFast 在尚未检测到markup-compatibility/2006命名空间时按XML词法边界的固定内存窗透传原始字节并维护完整祖先命名空间栈，命中MCE或超长标签时无缝切换至完整状态机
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
		if r.err != nil {
			return 0, r.err, false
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
			if len(r.fastAncestors) > 0 || r.fastState != mceFastText {
				r.err = io.ErrUnexpectedEOF
				return 0, r.err, false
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
			if len(r.fastAncestors) > 0 || r.fastState != mceFastText {
				r.err = io.ErrUnexpectedEOF
				return 0, r.err, false
			}
			r.eof = true
			return 0, io.EOF, false
		}
		if r.advanceFastScan() {
			return 0, nil, true
		}
	}
}

// setFastEOFErr 在快路径触达流尾且词法未闭合时优先透传底层读取错误，否则记录io.ErrUnexpectedEOF
func (r *mceXMLReader) setFastEOFErr() {
	if r.fastSrcErr != nil {
		r.err = r.fastSrcErr
		return
	}
	r.err = io.ErrUnexpectedEOF
}

// advanceFastScan 按XML词法边界推进流式快路径缓冲区，采用零分配字节栈与块级SIMD xmlns预检，命中MCE或超长标签时无缝切换
// 返回: bool 是否已立即切换至完整MCE状态机
func (r *mceXMLReader) advanceFastScan() bool {
	buf := r.fastBuf
	n := len(buf)
	pos := r.fastScanPos
	chunkHasXmlns := bytes.Index(buf[pos:], mceFeatureXmlns) >= 0
	for pos < n {
		switch r.fastState {
		case mceFastText:
			lt := bytes.IndexByte(buf[pos:], '<')
			if lt < 0 {
				r.fastScanPos = n
				r.fastReady = n
				if r.fastEOF && len(r.fastAncestors) > 0 {
					r.setFastEOFErr()
				}
				return false
			}
			pos += lt
			if pos+1 >= n {
				r.fastScanPos = pos
				r.fastReady = pos
				if r.fastEOF {
					r.setFastEOFErr()
				}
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
				r.fastDocPI = false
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
						r.fastScanPos = pos
						r.fastReady = pos
						r.setFastEOFErr()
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
				endNameBytes := bytes.TrimSpace(buf[pos+2 : pos+2+gt])
				ancLen := len(r.fastAncestors)
				if ancLen == 0 {
					r.fastScanPos = pos
					r.fastReady = pos
					r.err = fmt.Errorf("%w: malformed xml: mismatched closing tag </%s>", ErrUnsupportedFormat, string(endNameBytes))
					return false
				}
				top := r.fastAncestors[ancLen-1]
				if top.nameLen != len(endNameBytes) || !bytes.Equal(r.fastNameBuf[top.nameOff:top.nameOff+top.nameLen], endNameBytes) {
					r.fastScanPos = pos
					r.fastReady = pos
					r.err = fmt.Errorf("%w: malformed xml: mismatched closing tag </%s>", ErrUnsupportedFormat, string(endNameBytes))
					return false
				}
				r.fastAncestors[ancLen-1].ns = nil
				r.fastAncestors = r.fastAncestors[:ancLen-1]
				r.fastNameBuf = r.fastNameBuf[:top.nameOff]
				pos += 2 + gt + 1
				continue
			}
			tagEnd := mceScanTagEndFast(buf, pos)
			if tagEnd < 0 {
				if r.fastEOF {
					r.fastScanPos = pos
					r.fastReady = pos
					r.setFastEOFErr()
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
			for nameEnd < tagEnd && buf[nameEnd] > ' ' && buf[nameEnd] != '/' {
				nameEnd++
			}
			rawNameBytes := buf[pos+1 : nameEnd]
			var nsBindings []mceNSBinding
			if chunkHasXmlns && bytes.Contains(tag, mceFeatureXmlns) {
				tsc := acquireXMLScanner(tag)
				if tsc.next() && (tsc.kind == xmlStart || tsc.kind == xmlSelfClose) {
					selfClose = tsc.kind == xmlSelfClose
					rawNameBytes = tsc.rawName
					for ai := range tsc.attrs {
						an := tsc.attrs[ai].name
						if len(an) < 5 || an[0] != 'x' || an[1] != 'm' || an[2] != 'l' || an[3] != 'n' || an[4] != 's' {
							continue
						}
						if len(an) == 5 {
							uri := decodeXMLText(tsc.attrs[ai].value)
							if uri == mceNamespaceURI {
								releaseXMLScanner(tsc)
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
						} else if len(an) > 6 && an[5] == ':' {
							uri := decodeXMLText(tsc.attrs[ai].value)
							if uri == mceNamespaceURI {
								releaseXMLScanner(tsc)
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
							nsBindings = append(nsBindings, mceNSBinding{prefix: string(an[6:]), uri: uri})
						}
					}
				}
				releaseXMLScanner(tsc)
			}
			if !selfClose && len(rawNameBytes) > 0 {
				nameOff := len(r.fastNameBuf)
				r.fastNameBuf = append(r.fastNameBuf, rawNameBytes...)
				r.fastAncestors = append(r.fastAncestors, mceFastAncestor{
					nameOff: nameOff,
					nameLen: len(rawNameBytes),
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
				r.fastScanPos = pos
				r.fastReady = pos
				r.setFastEOFErr()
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
				r.fastScanPos = pos
				r.fastReady = pos
				r.setFastEOFErr()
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
				r.fastScanPos = pos
				r.fastReady = pos
				r.setFastEOFErr()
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
					r.fastScanPos = pos
					r.fastReady = pos
					r.setFastEOFErr()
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
			if r.fastDocPI {
				end := bytes.Index(buf[pos:], []byte("?>"))
				if end >= 0 {
					pos += end + 2
					r.fastDocPI = false
					continue
				}
				if r.fastEOF {
					r.fastScanPos = pos
					r.fastReady = pos
					r.setFastEOFErr()
					return false
				}
				safe := n - 1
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
				if r.fastEOF {
					r.fastScanPos = pos
					r.fastReady = pos
					r.setFastEOFErr()
					return false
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
				if !r.fastEOF && len(rem) < 2 {
					r.fastScanPos = pos
					r.fastReady = pos
					return false
				}
				if bytes.HasPrefix(rem, []byte("<?")) {
					r.fastDocPI = true
					pos += 2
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
	if r.fastEOF && !r.pendingSwitch && (len(r.fastAncestors) > 0 || r.fastState != mceFastText) {
		r.setFastEOFErr()
	}
	return false
}

// switchToMCE 将流式读取器从按XML词法边界块透传模式无缝切换至完整ECMA-376 Part 3流式MCE状态机并恢复全部祖先命名空间栈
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
	r.st = newMCEState(r.opts...)
	r.sc = newXMLStreamScanner(merged)
	if r.everEmitted {
		for _, anc := range r.fastAncestors {
			ancName := string(r.fastNameBuf[anc.nameOff : anc.nameOff+anc.nameLen])
			nsBase := len(r.st.nsStack)
			var emitted []mceNSBinding
			if len(anc.ns) > 0 {
				emitted = make([]mceNSBinding, 0, len(anc.ns))
				for _, nb := range anc.ns {
					b := mceNSBinding{
						prefix:     nb.prefix,
						uri:        nb.uri,
						isMCE:      nb.uri == mceNamespaceURI,
						understood: r.st.isUnderstood(nb.uri),
						emitted:    true,
					}
					r.st.nsStack = append(r.st.nsStack, b)
					emitted = append(emitted, b)
				}
			}
			pfx, loc := mceSplitQName(ancName)
			r.st.scopes = append(r.st.scopes, mceScope{
				rawName:   ancName,
				nsURI:     r.st.resolvePrefix(pfx),
				local:     loc,
				action:    mceActionEmit,
				nsBaseLen: nsBase,
				emittedNS: emitted,
			})
			r.tagStack = append(r.tagStack, ancName)
		}
		r.sc.depth = len(r.fastAncestors)
	}
	r.fastAncestors = nil
	r.fastNameBuf = nil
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
		pfx, loc := mceSplitQName(rawName)
		rawAttrs := r.rawAttrsScratch[:0]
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
		r.rawAttrsScratch = rawAttrs
		if r.st.cfg.preserveAC != nil && !selfClose && r.st.skipDepth == 0 && loc == "AlternateContent" {
			parentIsAC := len(r.st.scopes) > 0 && r.st.scopes[len(r.st.scopes)-1].action == mceActionAC
			if !parentIsAC {
				elemNS := r.st.resolvePrefix(pfx)
				for _, a := range rawAttrs {
					if pfx == "" && a.prefix == "" && a.local == "xmlns" {
						elemNS = a.value
					} else if pfx != "" && a.prefix == "xmlns" && a.local == pfx {
						elemNS = a.value
					}
				}
				if elemNS == mceNamespaceURI {
					rawAC, cerr := r.sc.captureElementXML()
					if cerr != nil {
						r.err = cerr
						return false
					}
					if r.st.cfg.preserveAC(rawAC) {
						_, pending, gtPos, verr := mceScanPreservedAC(r.st, rawAC, true)
						if verr != nil {
							r.err = verr
							return false
						}
						mceWritePreservedACAt(&r.buf, rawAC, gtPos, pending)
						return true
					}
					if perr := mceProcessSubtreeInto(r.st, &r.buf, rawAC); perr != nil {
						r.err = perr
						return false
					}
					return true
				}
			}
		}
		if !selfClose {
			r.tagStack = append(r.tagStack, rawName)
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

// setEOFErr 在直通旁路触达流尾且XML词法未闭合时优先透传底层读取错误，否则记录io.ErrUnexpectedEOF
func (b *mceBypassReadCloser) setEOFErr() {
	if b.srcErr != nil {
		b.err = b.srcErr
		return
	}
	b.err = io.ErrUnexpectedEOF
}

// initPeek 窥视输入流前4KB确认首个非声明/非注释根元素起始标签已闭合且无MCE特征，否则立即切换至完整流式MCE状态机
func (b *mceBypassReadCloser) initPeek() {
	b.inited = true
	head := make([]byte, 0, mceBypassPeekBytes)
	zeroReads := 0
	for len(head) < mceBypassPeekBytes {
		n, err := b.src.Read(head[len(head):cap(head)])
		if n > 0 {
			head = head[:len(head)+n]
			zeroReads = 0
		}
		if err != nil {
			if err != io.EOF {
				b.srcErr = err
			}
			b.srcEOF = true
			break
		}
		if n == 0 {
			zeroReads++
			if zeroReads >= mceStreamMaxZeroReads {
				b.srcErr = io.ErrNoProgress
				b.srcEOF = true
				break
			}
		}
	}
	if mceHasFeatureBytes(head) {
		if !b.tryFastStripHeadIgnorable(head) {
			b.activateFallback(head, false)
			return
		}
	}
	_, _, hasRoot := mceFindRootStartTag(head)
	if !hasRoot {
		b.activateFallback(head, false)
		return
	}
	b.buf = head
	if b.scanSafeWindow() {
		return
	}
	if b.pendingSwitch {
		b.pendingSwitch = false
		b.activateFallback(b.buf, false)
	}
}

// tryFastStripHeadIgnorable 在流式窥视窗口内检查是否仅根开标签含已理解前缀的mc:Ignorable，命中则原地零拷贝剥离以保持直通旁路
// 入参: head 流式窥视前导缓冲字节切片
// 返回: bool 是否成功原地剥离并允许继续旁路直通
func (b *mceBypassReadCloser) tryFastStripHeadIgnorable(head []byte) bool {
	cfg := newMCEConfig(b.opts...)
	if cfg.keepMCEAttrs || cfg.onlyUnderstood {
		return false
	}
	rootStart, rootEnd, ok := mceFindRootStartTag(head)
	if !ok || rootEnd > len(head) {
		return false
	}
	tail := head[rootEnd:]
	if bytes.Contains(tail, mceFeatureXmlns) ||
		bytes.Contains(tail, mceNSURIMarkerBytes) ||
		bytes.Contains(tail, mceFeatureAC) ||
		bytes.Contains(tail, mceFeatureMCPrefix) ||
		bytes.Contains(tail, mceFeatureCharRef) {
		return false
	}
	rootTag := head[rootStart:rootEnd]
	sc := acquireXMLScanner(rootTag)
	if !sc.next() || (sc.kind != xmlStart && sc.kind != xmlSelfClose) || sc.strictErr != nil || sc.pos != len(rootTag) {
		releaseXMLScanner(sc)
		return false
	}
	rawName := string(sc.rawName)
	pfx, _ := mceSplitQName(rawName)
	nsMap := make(map[string]string, 8)
	var mcPrefix string
	mcCount := 0
	var dropNames map[string]bool
	hasIgnorable := false
	for i := range sc.attrs {
		an := string(sc.attrs[i].name)
		ap, al := mceSplitQName(an)
		val := decodeXMLText(sc.attrs[i].value)
		if ap == "" && al == "xmlns" {
			nsMap[""] = val
			if val == mceNamespaceURI {
				releaseXMLScanner(sc)
				return false
			}
		} else if ap == "xmlns" && al != "" {
			nsMap[al] = val
			if val == mceNamespaceURI {
				mcPrefix = al
				mcCount++
				if dropNames == nil {
					dropNames = make(map[string]bool, 2)
				}
				dropNames[an] = true
			}
		}
	}
	if mcCount != 1 || mcPrefix != "mc" || nsMap[pfx] == mceNamespaceURI {
		releaseXMLScanner(sc)
		return false
	}
	for i := range sc.attrs {
		an := string(sc.attrs[i].name)
		ap, al := mceSplitQName(an)
		if ap == "" || ap == "xmlns" || nsMap[ap] != mceNamespaceURI {
			continue
		}
		if al != "Ignorable" {
			releaseXMLScanner(sc)
			return false
		}
		hasIgnorable = true
		dropNames[an] = true
		for _, ip := range strings.Fields(decodeXMLText(sc.attrs[i].value)) {
			iu := nsMap[ip]
			if iu == "" || !mceIsUnderstoodNS(iu, cfg.understoodNS) {
				releaseXMLScanner(sc)
				return false
			}
		}
	}
	releaseXMLScanner(sc)
	if !hasIgnorable {
		return false
	}
	return mceStripRootTagAttrsInPlace(rootTag, dropNames)
}

// activateFallback 将尚未交付的完整词法前缀、活跃祖先局部命名空间栈与剩余底层流无缝衔接至完整mceXMLReader状态机
// 入参: prefix 尚未交付的起始字节切片, keepEmitted 是否已向调用方交付过前导字节
func (b *mceBypassReadCloser) activateFallback(prefix []byte, keepEmitted bool) {
	if keepEmitted {
		mr := newMCEXMLReader(b.src, b.opts...).(*mceXMLReader)
		mr.closer = b.src
		mr.fastBuf = bytes.Clone(prefix)
		mr.fastEOF = b.srcEOF
		mr.fastSrcErr = b.srcErr
		mr.everEmitted = true
		if len(b.ancestors) > 0 {
			mr.fastNameBuf = bytes.Clone(b.nameBuf)
			mr.fastAncestors = make([]mceFastAncestor, len(b.ancestors))
			for i, anc := range b.ancestors {
				cpAnc := anc
				if len(anc.ns) > 0 {
					cpAnc.ns = append([]mceNSBinding(nil), anc.ns...)
				}
				mr.fastAncestors[i] = cpAnc
			}
		}
		mr.switchToMCE(0)
		b.fallback = mr
	} else {
		var readers []io.Reader
		if len(prefix) > 0 {
			readers = append(readers, bytes.NewReader(bytes.Clone(prefix)))
		}
		if !b.srcEOF {
			readers = append(readers, &mceRetryReader{r: b.src})
		} else if b.srcErr != nil {
			readers = append(readers, &mceErrReader{err: b.srcErr})
		}
		var merged io.Reader
		if len(readers) == 0 {
			merged = bytes.NewReader(nil)
		} else if len(readers) == 1 {
			merged = readers[0]
		} else {
			merged = io.MultiReader(readers...)
		}
		mr := newMCEXMLReader(merged, b.opts...).(*mceXMLReader)
		mr.closer = b.src
		b.fallback = mr
	}
	b.buf = nil
	b.readPos = 0
	b.readyPos = 0
	b.scanPos = 0
	b.ancestors = nil
	b.nameBuf = nil
	b.pendingSwitch = false
}

// scanSafeWindow 按完整XML词法边界推进可安全交付前缀、维护活跃祖先局部命名空间栈并在发现延迟MCE特征时于标签起点无缝切换
// 返回: bool 是否已立即切换至完整MCE状态机
func (b *mceBypassReadCloser) scanSafeWindow() bool {
	buf := b.buf
	n := len(buf)
	pos := b.scanPos
	chunkHasXmlns := bytes.Index(buf[pos:], mceFeatureXmlns) >= 0
	chunkHasAC := bytes.Index(buf[pos:], mceFeatureAC) >= 0
	chunkHasMC := bytes.Index(buf[pos:], mceFeatureMCPrefix) >= 0
	for pos < n {
		switch b.lexState {
		case mceFastText:
			lt := bytes.IndexByte(buf[pos:], '<')
			if lt < 0 {
				pos = n
				continue
			}
			pos += lt
			if pos+1 >= n {
				b.scanPos = pos
				b.readyPos = pos
				if b.srcEOF {
					b.setEOFErr()
				}
				return false
			}
			next := buf[pos+1]
			if next == '!' {
				rem := buf[pos:]
				if !b.srcEOF && len(rem) < 9 && (bytes.HasPrefix([]byte("<![CDATA["), rem) || bytes.HasPrefix([]byte("<!--"), rem)) {
					b.scanPos = pos
					b.readyPos = pos
					return false
				}
				if bytes.HasPrefix(rem, []byte("<!--")) {
					b.lexState = mceFastComment
					pos += 4
					continue
				}
				if bytes.HasPrefix(rem, []byte("<![CDATA[")) {
					b.lexState = mceFastCDATA
					pos += 9
					continue
				}
				b.lexState = mceFastDOCTYPE
				b.docQuote = 0
				b.docBracket = 0
				b.docComment = false
				b.docPI = false
				pos += 2
				continue
			}
			if next == '?' {
				b.lexState = mceFastPI
				pos += 2
				continue
			}
			if next == '/' {
				gt := bytes.IndexByte(buf[pos+2:], '>')
				if gt < 0 {
					b.scanPos = pos
					b.readyPos = pos
					if b.srcEOF {
						b.setEOFErr()
						return false
					}
					return false
				}
				endNameBytes := bytes.TrimSpace(buf[pos+2 : pos+2+gt])
				ancLen := len(b.ancestors)
				if ancLen == 0 {
					b.scanPos = pos
					b.readyPos = pos
					b.err = fmt.Errorf("%w: malformed xml: mismatched closing tag </%s>", ErrUnsupportedFormat, string(endNameBytes))
					return false
				}
				top := b.ancestors[ancLen-1]
				if top.nameLen != len(endNameBytes) || !bytes.Equal(b.nameBuf[top.nameOff:top.nameOff+top.nameLen], endNameBytes) {
					b.scanPos = pos
					b.readyPos = pos
					b.err = fmt.Errorf("%w: malformed xml: mismatched closing tag </%s>", ErrUnsupportedFormat, string(endNameBytes))
					return false
				}
				b.ancestors[ancLen-1].ns = nil
				b.ancestors = b.ancestors[:ancLen-1]
				b.nameBuf = b.nameBuf[:top.nameOff]
				pos += 2 + gt + 1
				continue
			}
			tagEnd := mceScanTagEndFast(buf, pos)
			if tagEnd < 0 {
				if !b.srcEOF {
					b.scanPos = pos
					b.readyPos = pos
					return false
				}
				if mceHasFeatureBytes(buf[pos:]) {
					if !b.everEmitted && b.readPos == 0 {
						b.activateFallback(buf, false)
						return true
					}
					if pos > b.readPos {
						b.scanPos = pos
						b.readyPos = pos
						b.pendingSwitch = true
						return false
					}
					b.activateFallback(buf[pos:], b.everEmitted)
					return true
				}
				b.scanPos = pos
				b.readyPos = pos
				b.setEOFErr()
				return false
			}
			tag := buf[pos : tagEnd+1]
			hitMCE := (chunkHasAC && bytes.Contains(tag, mceFeatureAC)) || (chunkHasMC && bytes.Contains(tag, mceFeatureMCPrefix))
			selfClose := tagEnd > pos+1 && buf[tagEnd-1] == '/'
			nameEnd := pos + 1
			for nameEnd < tagEnd && buf[nameEnd] > ' ' && buf[nameEnd] != '/' {
				nameEnd++
			}
			rawNameBytes := buf[pos+1 : nameEnd]
			var nsBindings []mceNSBinding
			if !hitMCE && chunkHasXmlns && bytes.Contains(tag, mceFeatureXmlns) {
				tsc := acquireXMLScanner(tag)
				if tsc.next() && (tsc.kind == xmlStart || tsc.kind == xmlSelfClose) {
					selfClose = tsc.kind == xmlSelfClose
					rawNameBytes = tsc.rawName
					for ai := range tsc.attrs {
						an := tsc.attrs[ai].name
						if len(an) < 5 || an[0] != 'x' || an[1] != 'm' || an[2] != 'l' || an[3] != 'n' || an[4] != 's' {
							continue
						}
						if len(an) == 5 {
							uri := decodeXMLText(tsc.attrs[ai].value)
							if uri == mceNamespaceURI {
								hitMCE = true
								break
							}
							nsBindings = append(nsBindings, mceNSBinding{prefix: "", uri: uri})
						} else if len(an) > 6 && an[5] == ':' {
							uri := decodeXMLText(tsc.attrs[ai].value)
							if uri == mceNamespaceURI {
								hitMCE = true
								break
							}
							nsBindings = append(nsBindings, mceNSBinding{prefix: string(an[6:]), uri: uri})
						}
					}
				}
				releaseXMLScanner(tsc)
			}
			if hitMCE {
				if !b.everEmitted && b.readPos == 0 {
					b.activateFallback(buf, false)
					return true
				}
				if pos > b.readPos {
					b.scanPos = pos
					b.readyPos = pos
					b.pendingSwitch = true
					return false
				}
				b.activateFallback(buf[pos:], b.everEmitted)
				return true
			}
			if !selfClose && len(rawNameBytes) > 0 {
				nameOff := len(b.nameBuf)
				b.nameBuf = append(b.nameBuf, rawNameBytes...)
				b.ancestors = append(b.ancestors, mceFastAncestor{
					nameOff: nameOff,
					nameLen: len(rawNameBytes),
					ns:      nsBindings,
				})
			}
			pos = tagEnd + 1
		case mceFastComment:
			end := bytes.Index(buf[pos:], []byte("-->"))
			if end >= 0 {
				pos += end + 3
				b.lexState = mceFastText
				continue
			}
			if b.srcEOF {
				b.scanPos = pos
				b.readyPos = pos
				b.setEOFErr()
				return false
			}
			safe := n - 2
			if safe > pos {
				pos = safe
			}
			b.scanPos = pos
			b.readyPos = pos
			return false
		case mceFastCDATA:
			end := bytes.Index(buf[pos:], []byte("]]>"))
			if end >= 0 {
				pos += end + 3
				b.lexState = mceFastText
				continue
			}
			if b.srcEOF {
				b.scanPos = pos
				b.readyPos = pos
				b.setEOFErr()
				return false
			}
			safe := n - 2
			if safe > pos {
				pos = safe
			}
			b.scanPos = pos
			b.readyPos = pos
			return false
		case mceFastPI:
			end := bytes.Index(buf[pos:], []byte("?>"))
			if end >= 0 {
				pos += end + 2
				b.lexState = mceFastText
				continue
			}
			if b.srcEOF {
				b.scanPos = pos
				b.readyPos = pos
				b.setEOFErr()
				return false
			}
			safe := n - 1
			if safe > pos {
				pos = safe
			}
			b.scanPos = pos
			b.readyPos = pos
			return false
		case mceFastDOCTYPE:
			if b.docComment {
				end := bytes.Index(buf[pos:], []byte("-->"))
				if end >= 0 {
					pos += end + 3
					b.docComment = false
					continue
				}
				if b.srcEOF {
					b.scanPos = pos
					b.readyPos = pos
					b.setEOFErr()
					return false
				}
				safe := n - 2
				if safe > pos {
					pos = safe
				}
				b.scanPos = pos
				b.readyPos = pos
				return false
			}
			if b.docPI {
				end := bytes.Index(buf[pos:], []byte("?>"))
				if end >= 0 {
					pos += end + 2
					b.docPI = false
					continue
				}
				if b.srcEOF {
					b.scanPos = pos
					b.readyPos = pos
					b.setEOFErr()
					return false
				}
				safe := n - 1
				if safe > pos {
					pos = safe
				}
				b.scanPos = pos
				b.readyPos = pos
				return false
			}
			if b.docQuote != 0 {
				q := bytes.IndexByte(buf[pos:], b.docQuote)
				if q >= 0 {
					pos += q + 1
					b.docQuote = 0
					continue
				}
				if b.srcEOF {
					b.scanPos = pos
					b.readyPos = pos
					b.setEOFErr()
					return false
				}
				b.scanPos = n
				b.readyPos = n
				return false
			}
			ch := buf[pos]
			if ch == '<' {
				rem := buf[pos:]
				if !b.srcEOF && len(rem) < 4 && bytes.HasPrefix([]byte("<!--"), rem) {
					b.scanPos = pos
					b.readyPos = pos
					return false
				}
				if bytes.HasPrefix(rem, []byte("<!--")) {
					b.docComment = true
					pos += 4
					continue
				}
				if !b.srcEOF && len(rem) < 2 {
					b.scanPos = pos
					b.readyPos = pos
					return false
				}
				if bytes.HasPrefix(rem, []byte("<?")) {
					b.docPI = true
					pos += 2
					continue
				}
				pos++
				continue
			}
			switch ch {
			case '"', '\'':
				b.docQuote = ch
				pos++
			case '[':
				b.docBracket++
				pos++
			case ']':
				if b.docBracket > 0 {
					b.docBracket--
				}
				pos++
			case '>':
				pos++
				if b.docBracket == 0 {
					b.lexState = mceFastText
				}
			default:
				pos++
			}
		}
	}
	b.scanPos = pos
	b.readyPos = pos
	if b.srcEOF && !b.pendingSwitch && (len(b.ancestors) > 0 || b.lexState != mceFastText) {
		b.setEOFErr()
	}
	return false
}

// Read 在无MCE特征时按完整XML词法边界高速直通返回原始XML流，延迟出现MCE时携完整未交付标签与活跃祖先局部命名空间栈无缝切换至完整状态机
// 入参: p 目标接收缓冲区
// 返回: int 实际读取字节数, error 读取错误或EOF
func (b *mceBypassReadCloser) Read(p []byte) (int, error) {
	if b == nil || b.closed {
		return 0, io.EOF
	}
	if !b.inited {
		b.initPeek()
	}
	if b.fallback != nil {
		return b.fallback.Read(p)
	}
	if len(p) == 0 {
		return 0, nil
	}
	for {
		if b.readPos < b.readyPos {
			n := copy(p, b.buf[b.readPos:b.readyPos])
			b.readPos += n
			if n > 0 {
				b.everEmitted = true
			}
			return n, nil
		}
		if b.err != nil {
			return 0, b.err
		}
		if b.readPos > 0 {
			rem := copy(b.buf, b.buf[b.readPos:])
			b.buf = b.buf[:rem]
			b.scanPos -= b.readPos
			if b.scanPos < 0 {
				b.scanPos = 0
			}
			b.readPos = 0
			b.readyPos = 0
		}
		if b.pendingSwitch {
			b.pendingSwitch = false
			b.activateFallback(b.buf, b.everEmitted)
			return b.fallback.Read(p)
		}
		if b.srcEOF {
			if len(b.buf) > 0 {
				if b.scanSafeWindow() {
					return b.fallback.Read(p)
				}
				continue
			}
			if b.srcErr != nil {
				return 0, b.srcErr
			}
			if len(b.ancestors) > 0 || b.lexState != mceFastText {
				b.err = io.ErrUnexpectedEOF
				return 0, b.err
			}
			return 0, io.EOF
		}
		if cap(b.buf) < mceStreamFastChunkBytes {
			nb := make([]byte, len(b.buf), mceStreamFastChunkBytes)
			copy(nb, b.buf)
			b.buf = nb
		}
		if len(b.buf) == cap(b.buf) {
			b.activateFallback(b.buf, b.everEmitted)
			return b.fallback.Read(p)
		}
		zeroReads := 0
		for {
			n, err := b.src.Read(b.buf[len(b.buf):cap(b.buf)])
			if n > 0 {
				b.buf = b.buf[:len(b.buf)+n]
			}
			if err != nil {
				if err != io.EOF {
					b.srcErr = err
				}
				b.srcEOF = true
				break
			}
			if n > 0 {
				break
			}
			zeroReads++
			if zeroReads >= mceStreamMaxZeroReads {
				b.srcErr = io.ErrNoProgress
				b.srcEOF = true
				break
			}
		}
		if b.scanSafeWindow() {
			return b.fallback.Read(p)
		}
	}
}

// Close 关闭底层XML输入流与可能激活的完整MCE状态机
// 返回: error 关闭错误
func (b *mceBypassReadCloser) Close() error {
	if b == nil || b.closed {
		return nil
	}
	b.closed = true
	if b.fallback != nil {
		return b.fallback.Close()
	}
	if b.src != nil {
		return b.src.Close()
	}
	return nil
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
