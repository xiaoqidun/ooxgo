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
	"fmt"
	"math"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
)

// OMML语法树节点类型枚举
const (
	ommlKindMath ommlNodeKind = iota
	ommlKindMathPara
	ommlKindArg
	ommlKindRun
	ommlKindFrac
	ommlKindRad
	ommlKindSSup
	ommlKindSSub
	ommlKindSSubSup
	ommlKindSPre
	ommlKindNary
	ommlKindDelim
	ommlKindMatrix
	ommlKindMatrixRow
	ommlKindEqArr
	ommlKindFunc
	ommlKindLimLow
	ommlKindLimUpp
	ommlKindAcc
	ommlKindBar
	ommlKindGroupChr
	ommlKindBox
	ommlKindBorderBox
	ommlKindPhant
	ommlKindBreak
)

// OMML数学排版默认字体与几何比例常量
const (
	ommlNSMath          = "http://schemas.openxmlformats.org/officeDocument/2006/math"
	ommlNSWord          = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
	ommlDefaultFont     = "Cambria Math"
	ommlDefaultSizePt   = 12.0
	ommlMinScriptSizePt = 4.5
	ommlScriptScale     = 0.72
	ommlAxisRatio       = 0.28
	ommlRuleThickRatio  = 0.055
	ommlMinRuleThickPt  = 0.55
	ommlMaxParseDepth   = 512
)

// ommlDoubleStruckExceptions 映射黑板粗体位于BMP字母符号区的特例码点
var ommlDoubleStruckExceptions = map[rune]rune{
	'C': '\u2102', 'H': '\u210D', 'N': '\u2115', 'P': '\u2119',
	'Q': '\u211A', 'R': '\u211D', 'Z': '\u2124',
}

// ommlScriptExceptions 映射数学手写体位于BMP字母符号区的特例码点
var ommlScriptExceptions = map[rune]rune{
	'B': '\u212C', 'E': '\u2130', 'F': '\u2131', 'H': '\u210B', 'I': '\u2110',
	'L': '\u2112', 'M': '\u2133', 'R': '\u211B', 'e': '\u212F', 'g': '\u210A', 'o': '\u2134',
}

// ommlFrakturExceptions 映射数学哥特体位于BMP字母符号区的特例码点
var ommlFrakturExceptions = map[rune]rune{
	'C': '\u212D', 'H': '\u210C', 'I': '\u2111', 'R': '\u211C', 'Z': '\u2128',
}

// ommlTextSymbols 映射常见数学希腊字母与运算关系符号宏名到Unicode字符
var ommlTextSymbols = map[string]string{
	"alpha": "\u03B1", "beta": "\u03B2", "gamma": "\u03B3", "delta": "\u03B4",
	"epsilon": "\u03B5", "varepsilon": "\u03B5", "zeta": "\u03B6", "eta": "\u03B7",
	"theta": "\u03B8", "vartheta": "\u03D1", "iota": "\u03B9", "kappa": "\u03BA",
	"lambda": "\u03BB", "mu": "\u03BC", "nu": "\u03BD", "xi": "\u03BE",
	"omicron": "\u03BF", "pi": "\u03C0", "varpi": "\u03D6", "rho": "\u03C1",
	"sigma": "\u03C3", "varsigma": "\u03C2", "tau": "\u03C4", "upsilon": "\u03C5",
	"phi": "\u03C6", "varphi": "\u03C6", "chi": "\u03C7", "psi": "\u03C8", "omega": "\u03C9",
	"Alpha": "\u0391", "Beta": "\u0392", "Gamma": "\u0393", "Delta": "\u0394",
	"Epsilon": "\u0395", "Zeta": "\u0396", "Eta": "\u0397", "Theta": "\u0398",
	"Iota": "\u0399", "Kappa": "\u039A", "Lambda": "\u039B", "Mu": "\u039C",
	"Nu": "\u039D", "Xi": "\u039E", "Omicron": "\u039F", "Pi": "\u03A0",
	"Rho": "\u03A1", "Sigma": "\u03A3", "Tau": "\u03A4", "Upsilon": "\u03A5",
	"Phi": "\u03A6", "Chi": "\u03A7", "Psi": "\u03A8", "Omega": "\u03A9",
	"pm": "\u00B1", "mp": "\u2213", "times": "\u00D7", "cdot": "\u22C5", "div": "\u00F7",
	"le": "\u2264", "leq": "\u2264", "ge": "\u2265", "geq": "\u2265",
	"ne": "\u2260", "neq": "\u2260", "approx": "\u2248", "equiv": "\u2261",
	"sim": "\u223C", "simeq": "\u2243", "cong": "\u2245", "propto": "\u221D",
	"infty": "\u221E", "partial": "\u2202", "nabla": "\u2207",
	"forall": "\u2200", "exists": "\u2203", "in": "\u2208", "notin": "\u2209", "ni": "\u220B",
	"subset": "\u2282", "subseteq": "\u2286", "supset": "\u2283", "supseteq": "\u2287",
	"cup": "\u222A", "cap": "\u2229", "emptyset": "\u2205", "varnothing": "\u2205",
	"to": "\u2192", "rightarrow": "\u2192", "leftarrow": "\u2190", "leftrightarrow": "\u2194",
	"Rightarrow": "\u21D2", "Leftarrow": "\u21D0", "Leftrightarrow": "\u21D4",
	"implies": "\u21D2", "iff": "\u21D4", "mapsto": "\u21A6",
	"ldots": "\u2026", "cdots": "\u22EF", "dots": "\u2026",
	"deg": "\u00B0", "angle": "\u2220", "perp": "\u22A5", "parallel": "\u2225",
	"therefore": "\u2234", "because": "\u2235", "hbar": "\u210F", "ell": "\u2113",
	"oplus": "\u2295", "otimes": "\u2297", "circ": "\u2218", "bullet": "\u2219",
	"land": "\u2227", "lor": "\u2228", "lnot": "\u00AC", "neg": "\u00AC",
}

// ommlKnownFuncs 定义数学文本解析器自动识别为直立函数名的集合
var ommlKnownFuncs = map[string]bool{
	"sin": true, "cos": true, "tan": true, "cot": true, "sec": true, "csc": true,
	"arcsin": true, "arccos": true, "arctan": true,
	"sinh": true, "cosh": true, "tanh": true, "coth": true,
	"log": true, "ln": true, "lg": true, "exp": true,
	"det": true, "gcd": true, "lcm": true, "max": true, "min": true,
	"sup": true, "inf": true, "arg": true, "dim": true, "ker": true, "lim": true,
}

// ommlAccentMacros 映射顶标重音宏名到组合重音字符
var ommlAccentMacros = map[string]string{
	"hat": "\u0302", "bar": "\u0304", "vec": "\u20D7", "tilde": "\u0303",
	"dot": "\u0307", "ddot": "\u0308", "acute": "\u0301", "grave": "\u0300",
	"check": "\u030C", "breve": "\u0306",
}

// ommlNaryMacros 映射N元大型运算符宏名到标准数学运算符字符
var ommlNaryMacros = map[string]string{
	"sum": "\u2211", "prod": "\u220F", "coprod": "\u2210",
	"int": "\u222B", "iint": "\u222C", "iiint": "\u222D", "oint": "\u222E",
	"bigcup": "\u22C3", "bigcap": "\u22C2",
}

// MathFormula 表示可跨DOCX/XLSX/PPTX复用的公开OMML数学公式模型
type MathFormula struct {
	RawXML    []byte
	node      *ommlNode
	parsedRaw []byte
}

// ommlTextParser 表示线性与LaTeX风格数学文本递归下降解析器
type ommlTextParser struct {
	s     string
	pos   int
	depth int
}

// ommlNodeKind 定义OMML公式语法树节点类型
type ommlNodeKind uint8

// ommlRunProps 表示<m:rPr>及继承的<w:rPr>/<a:rPr>数学文本样式属性
type ommlRunProps struct {
	Sty        string
	Scr        string
	Nor        bool
	Lit        bool
	FontFamily string
	FontSize   float64
	HasSize    bool
	Color      gfxgo.Color
	HasColor   bool
	Bold       bool
	HasBold    bool
	Italic     bool
	HasItalic  bool
}

// ommlNode 表示OMML数学公式完整语法树节点
type ommlNode struct {
	Kind       ommlNodeKind
	Text       string
	RunProps   ommlRunProps
	Children   []*ommlNode
	Num        *ommlNode
	Den        *ommlNode
	Deg        *ommlNode
	Base       *ommlNode
	Sub        *ommlNode
	Sup        *ommlNode
	Lim        *ommlNode
	FuncName   *ommlNode
	JC         string
	FracType   string
	DegHide    bool
	Chr        string
	LimLoc     string
	Grow       bool
	HasGrow    bool
	SubHide    bool
	SupHide    bool
	BegChr     string
	HasBegChr  bool
	EndChr     string
	HasEndChr  bool
	SepChr     string
	HasSepChr  bool
	Pos        string
	VertJc     string
	ColAligns  []string
	RowSpace   float64
	ColSpace   float64
	HideTop    bool
	HideBot    bool
	HideLeft   bool
	HideRight  bool
	StrikeH    bool
	StrikeV    bool
	StrikeBLTR bool
	StrikeTLBR bool
	Show       bool
	ZeroWid    bool
	ZeroAsc    bool
	ZeroDesc   bool
}

// ommlLayoutCtx 保存OMML递归框排版上下文参数
type ommlLayoutCtx struct {
	fonts       *fontCatalog
	fontSize    float64
	scale       float64
	color       gfxgo.Color
	forceNormal bool
	inAlign     bool
	depth       int
}

// ommlBoxLayout 保存单个OMML节点以基线y=0、左边缘x=0为原点的排版结果
type ommlBoxLayout struct {
	W     float64
	Asc   float64
	Desc  float64
	Elems []SceneElement
}

// ParseOMML 单遍严格校验并解析OMML XML字节(<m:oMath>或<m:oMathPara>)返回公开MathFormula模型
// 入参: data OMML公式XML原始字节
// 返回: *MathFormula 解析出的公式模型, error 解析失败错误
func ParseOMML(data []byte) (*MathFormula, error) {
	if len(bytes.TrimSpace(data)) == 0 {
		return nil, fmt.Errorf("%w: empty omml xml", ErrUnsupportedFormat)
	}
	sc := newStrictXMLScanner(data)
	var n *ommlNode
	for sc.next() {
		if n == nil && (sc.kind == xmlStart || sc.kind == xmlSelfClose) {
			if sc.isLocal("oMathPara") || sc.isLocal("oMath") {
				n = parseOMMLMath(sc)
			}
		}
	}
	if sc.strictErr != nil {
		return nil, fmt.Errorf("%w: %w", ErrUnsupportedFormat, sc.strictErr)
	}
	if n == nil {
		return nil, fmt.Errorf("%w: missing oMath or oMathPara element", ErrUnsupportedFormat)
	}
	raw := bytes.Clone(data)
	return &MathFormula{
		RawXML:    raw,
		node:      n,
		parsedRaw: bytes.Clone(raw),
	}, nil
}

// NewMathFormulaFromText 将线性或LaTeX风格数学表达式解析为标准OMML公式模型
// 入参: expr 数学表达式文本（支持分数、上下标、根号、希腊字母、函数、定界符及求和积分）
// 返回: *MathFormula 生成的数学公式模型
func NewMathFormulaFromText(expr string) *MathFormula {
	root := parseOMMLTextExpr(expr)
	raw := marshalOMMLNode(root)
	return &MathFormula{
		RawXML:    raw,
		node:      root,
		parsedRaw: bytes.Clone(raw),
	}
}

// marshalOMMLNode 将完整ommlNode语法树无损序列化为标准m:命名空间OMML XML字节
// 入参: n OMML语法树根节点
// 返回: []byte 序列化后的XML字节切片
func marshalOMMLNode(n *ommlNode) []byte {
	if n == nil {
		return nil
	}
	includeWordNS := ommlNodeHasHostRunProps(n)
	buf := make([]byte, 0, 256)
	return appendOMMLNodeXML(buf, n, true, includeWordNS)
}

// renderMathFormulaToScene 将公开MathFormula排版渲染为统一场景元素序列供三格式绘图与文本框共享调用
// 入参: mf 公开数学公式模型指针, fonts 字体目录, x 起始横坐标, baselineY 基线纵坐标, fontSize 基准字号(pt), color 默认颜色, maxWidth 最大可用宽度(0表示不限)
// 返回: []SceneElement 排版生成的场景元素切片, float64 公式总宽度, float64 基线上升高度, float64 基线下降深度
func renderMathFormulaToScene(mf *MathFormula, fonts *fontCatalog, x, baselineY, fontSize float64, color gfxgo.Color, maxWidth float64) ([]SceneElement, float64, float64, float64) {
	if mf == nil {
		return nil, 0, 0, 0
	}
	return renderOMMLToScene(mf.resolvedNode(), fonts, x, baselineY, fontSize, color, maxWidth)
}

// ommlNodeHasHostRunProps 递归检测OMML节点树是否包含需声明w:命名空间的宿主字体样式属性
// 入参: n OMML语法树节点
// 返回: bool 是否包含宿主Run属性
func ommlNodeHasHostRunProps(n *ommlNode) bool {
	if n == nil {
		return false
	}
	if n.Kind == ommlKindRun {
		rp := n.RunProps
		if rp.FontFamily != "" || rp.HasSize || rp.HasColor || rp.HasBold || rp.HasItalic {
			return true
		}
	}
	for _, ch := range n.Children {
		if ommlNodeHasHostRunProps(ch) {
			return true
		}
	}
	return ommlNodeHasHostRunProps(n.Num) ||
		ommlNodeHasHostRunProps(n.Den) ||
		ommlNodeHasHostRunProps(n.Deg) ||
		ommlNodeHasHostRunProps(n.Base) ||
		ommlNodeHasHostRunProps(n.Sub) ||
		ommlNodeHasHostRunProps(n.Sup) ||
		ommlNodeHasHostRunProps(n.Lim) ||
		ommlNodeHasHostRunProps(n.FuncName)
}

// appendOMMLValTag 写出带m:val属性的自闭合OMML属性子标签
// 入参: buf 目标XML字节缓冲, tag 标签名, val 属性值
// 返回: []byte 追加完成后的XML字节缓冲
func appendOMMLValTag(buf []byte, tag, val string) []byte {
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, ` m:val="`...)
	buf = appendXMLEscaped(buf, val)
	return append(buf, `"/>`...)
}

// appendOMMLBoolTag 写出带0/1布尔m:val属性的自闭合OMML属性子标签
// 入参: buf 目标XML字节缓冲, tag 标签名, val 布尔值
// 返回: []byte 追加完成后的XML字节缓冲
func appendOMMLBoolTag(buf []byte, tag string, val bool) []byte {
	if val {
		return appendOMMLValTag(buf, tag, "1")
	}
	return appendOMMLValTag(buf, tag, "0")
}

// appendOMMLArgXML 写出OMML参数容器元素（如m:e、m:num、m:den、m:sub、m:sup等）
// 入参: buf 目标XML字节缓冲, tag 参数容器标签名, arg 参数节点指针
// 返回: []byte 追加完成后的XML字节缓冲
func appendOMMLArgXML(buf []byte, tag string, arg *ommlNode) []byte {
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, '>')
	if arg != nil {
		if arg.Kind == ommlKindArg {
			for _, ch := range arg.Children {
				buf = appendOMMLNodeXML(buf, ch, false, false)
			}
		} else {
			buf = appendOMMLNodeXML(buf, arg, false, false)
		}
	}
	buf = append(buf, "</"...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// appendOMMLRunPropsXML 写出<m:rPr>数学专用样式与可选<w:rPr>宿主文本样式
// 入参: buf 目标XML字节缓冲, rp 数学Run样式属性
// 返回: []byte 追加完成后的XML字节缓冲
func appendOMMLRunPropsXML(buf []byte, rp ommlRunProps) []byte {
	if rp.Nor || rp.Lit || rp.Scr != "" || rp.Sty != "" {
		buf = append(buf, `<m:rPr>`...)
		if rp.Nor {
			buf = append(buf, `<m:nor/>`...)
		}
		if rp.Lit {
			buf = append(buf, `<m:lit/>`...)
		}
		if rp.Scr != "" {
			buf = appendOMMLValTag(buf, "m:scr", rp.Scr)
		}
		if rp.Sty != "" {
			buf = appendOMMLValTag(buf, "m:sty", rp.Sty)
		}
		buf = append(buf, `</m:rPr>`...)
	}
	if rp.FontFamily != "" || rp.HasSize || rp.HasColor || rp.HasBold || rp.HasItalic {
		buf = append(buf, `<w:rPr>`...)
		if rp.FontFamily != "" {
			buf = append(buf, `<w:rFonts w:ascii="`...)
			buf = appendXMLEscaped(buf, rp.FontFamily)
			buf = append(buf, `" w:hAnsi="`...)
			buf = appendXMLEscaped(buf, rp.FontFamily)
			buf = append(buf, `"/>`...)
		}
		if rp.HasBold {
			if rp.Bold {
				buf = append(buf, `<w:b/>`...)
			} else {
				buf = append(buf, `<w:b w:val="0"/>`...)
			}
		}
		if rp.HasItalic {
			if rp.Italic {
				buf = append(buf, `<w:i/>`...)
			} else {
				buf = append(buf, `<w:i w:val="0"/>`...)
			}
		}
		if rp.HasColor {
			const hexDigits = "0123456789ABCDEF"
			r := uint8(math.Round(clamp01(float64(rp.Color.R)) * 255))
			g := uint8(math.Round(clamp01(float64(rp.Color.G)) * 255))
			b := uint8(math.Round(clamp01(float64(rp.Color.B)) * 255))
			var hx [6]byte
			hx[0] = hexDigits[r>>4]
			hx[1] = hexDigits[r&0xF]
			hx[2] = hexDigits[g>>4]
			hx[3] = hexDigits[g&0xF]
			hx[4] = hexDigits[b>>4]
			hx[5] = hexDigits[b&0xF]
			buf = append(buf, `<w:color w:val="`...)
			buf = append(buf, hx[:]...)
			buf = append(buf, `"/>`...)
		}
		if rp.HasSize && rp.FontSize > 0 {
			buf = append(buf, `<w:sz w:val="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(rp.FontSize*halfPtPerPt)), 10)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</w:rPr>`...)
	}
	return buf
}

// appendOMMLNodeXML 递归序列化任意OMML语法树节点为标准XML字节
// 入参: buf 目标XML字节缓冲, n 待序列化节点, isRoot 是否为根节点, includeWordNS 根节点是否附加w:命名空间声明
// 返回: []byte 追加完成后的XML字节缓冲
func appendOMMLNodeXML(buf []byte, n *ommlNode, isRoot, includeWordNS bool) []byte {
	if n == nil {
		return buf
	}
	appendRootNS := func(b []byte) []byte {
		if !isRoot {
			return b
		}
		b = append(b, ` xmlns:m="`+ommlNSMath+`"`...)
		if includeWordNS {
			b = append(b, ` xmlns:w="`+ommlNSWord+`"`...)
		}
		return b
	}
	switch n.Kind {
	case ommlKindMathPara:
		buf = append(buf, `<m:oMathPara`...)
		buf = appendRootNS(buf)
		buf = append(buf, '>')
		if n.JC != "" {
			buf = append(buf, `<m:oMathParaPr>`...)
			buf = appendOMMLValTag(buf, "m:jc", n.JC)
			buf = append(buf, `</m:oMathParaPr>`...)
		}
		for _, ch := range n.Children {
			buf = appendOMMLNodeXML(buf, ch, false, false)
		}
		return append(buf, `</m:oMathPara>`...)
	case ommlKindMath:
		buf = append(buf, `<m:oMath`...)
		buf = appendRootNS(buf)
		buf = append(buf, '>')
		for _, ch := range n.Children {
			buf = appendOMMLNodeXML(buf, ch, false, false)
		}
		return append(buf, `</m:oMath>`...)
	case ommlKindArg:
		for _, ch := range n.Children {
			buf = appendOMMLNodeXML(buf, ch, false, false)
		}
		return buf
	case ommlKindRun:
		buf = append(buf, `<m:r>`...)
		buf = appendOMMLRunPropsXML(buf, n.RunProps)
		if len(n.Text) > 0 && (n.Text[0] == ' ' || n.Text[len(n.Text)-1] == ' ' || strings.ContainsAny(n.Text, "\t\n\r")) {
			buf = append(buf, `<m:t xml:space="preserve">`...)
		} else {
			buf = append(buf, `<m:t>`...)
		}
		buf = appendXMLEscaped(buf, n.Text)
		return append(buf, `</m:t></m:r>`...)
	case ommlKindFrac:
		buf = append(buf, `<m:f>`...)
		if n.FracType != "" {
			buf = append(buf, `<m:fPr>`...)
			buf = appendOMMLValTag(buf, "m:type", n.FracType)
			buf = append(buf, `</m:fPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:num", n.Num)
		buf = appendOMMLArgXML(buf, "m:den", n.Den)
		return append(buf, `</m:f>`...)
	case ommlKindRad:
		buf = append(buf, `<m:rad><m:radPr>`...)
		buf = appendOMMLBoolTag(buf, "m:degHide", n.DegHide)
		buf = append(buf, `</m:radPr>`...)
		buf = appendOMMLArgXML(buf, "m:deg", n.Deg)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:rad>`...)
	case ommlKindSSup:
		buf = append(buf, `<m:sSup>`...)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		buf = appendOMMLArgXML(buf, "m:sup", n.Sup)
		return append(buf, `</m:sSup>`...)
	case ommlKindSSub:
		buf = append(buf, `<m:sSub>`...)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		buf = appendOMMLArgXML(buf, "m:sub", n.Sub)
		return append(buf, `</m:sSub>`...)
	case ommlKindSSubSup:
		buf = append(buf, `<m:sSubSup>`...)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		buf = appendOMMLArgXML(buf, "m:sub", n.Sub)
		buf = appendOMMLArgXML(buf, "m:sup", n.Sup)
		return append(buf, `</m:sSubSup>`...)
	case ommlKindSPre:
		buf = append(buf, `<m:sPre>`...)
		buf = appendOMMLArgXML(buf, "m:sub", n.Sub)
		buf = appendOMMLArgXML(buf, "m:sup", n.Sup)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:sPre>`...)
	case ommlKindNary:
		buf = append(buf, `<m:nary><m:naryPr>`...)
		if n.Chr != "" {
			buf = appendOMMLValTag(buf, "m:chr", n.Chr)
		}
		if n.LimLoc != "" {
			buf = appendOMMLValTag(buf, "m:limLoc", n.LimLoc)
		}
		if n.HasGrow {
			buf = appendOMMLBoolTag(buf, "m:grow", n.Grow)
		}
		if n.SubHide {
			buf = appendOMMLBoolTag(buf, "m:subHide", true)
		}
		if n.SupHide {
			buf = appendOMMLBoolTag(buf, "m:supHide", true)
		}
		buf = append(buf, `</m:naryPr>`...)
		buf = appendOMMLArgXML(buf, "m:sub", n.Sub)
		buf = appendOMMLArgXML(buf, "m:sup", n.Sup)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:nary>`...)
	case ommlKindDelim:
		buf = append(buf, `<m:d>`...)
		if n.HasBegChr || n.HasEndChr || n.HasSepChr || n.HasGrow || n.BegChr != "(" || n.EndChr != ")" || n.SepChr != "|" {
			buf = append(buf, `<m:dPr>`...)
			if n.HasBegChr || n.BegChr != "(" {
				buf = appendOMMLValTag(buf, "m:begChr", n.BegChr)
			}
			if n.HasSepChr || n.SepChr != "|" {
				buf = appendOMMLValTag(buf, "m:sepChr", n.SepChr)
			}
			if n.HasEndChr || n.EndChr != ")" {
				buf = appendOMMLValTag(buf, "m:endChr", n.EndChr)
			}
			if n.HasGrow {
				buf = appendOMMLBoolTag(buf, "m:grow", n.Grow)
			}
			buf = append(buf, `</m:dPr>`...)
		}
		for _, ch := range n.Children {
			buf = appendOMMLArgXML(buf, "m:e", ch)
		}
		return append(buf, `</m:d>`...)
	case ommlKindMatrix:
		buf = append(buf, `<m:m>`...)
		if len(n.ColAligns) > 0 || n.RowSpace > 0 || n.ColSpace > 0 {
			buf = append(buf, `<m:mPr>`...)
			if n.RowSpace > 0 {
				buf = appendOMMLValTag(buf, "m:rSp", strconv.FormatInt(int64(math.Round(n.RowSpace*twipsPerPt)), 10))
			}
			if n.ColSpace > 0 {
				buf = appendOMMLValTag(buf, "m:cSp", strconv.FormatInt(int64(math.Round(n.ColSpace*twipsPerPt)), 10))
			}
			if len(n.ColAligns) > 0 {
				buf = append(buf, `<m:mcs>`...)
				i := 0
				for i < len(n.ColAligns) {
					jc := n.ColAligns[i]
					j := i + 1
					for j < len(n.ColAligns) && n.ColAligns[j] == jc {
						j++
					}
					buf = append(buf, `<m:mc><m:mcPr>`...)
					buf = appendOMMLValTag(buf, "m:count", strconv.Itoa(j-i))
					if jc != "" {
						buf = appendOMMLValTag(buf, "m:mcJc", jc)
					}
					buf = append(buf, `</m:mcPr></m:mc>`...)
					i = j
				}
				buf = append(buf, `</m:mcs>`...)
			}
			buf = append(buf, `</m:mPr>`...)
		}
		for _, row := range n.Children {
			buf = append(buf, `<m:mr>`...)
			if row != nil {
				for _, cell := range row.Children {
					buf = appendOMMLArgXML(buf, "m:e", cell)
				}
			}
			buf = append(buf, `</m:mr>`...)
		}
		return append(buf, `</m:m>`...)
	case ommlKindEqArr:
		buf = append(buf, `<m:eqArr>`...)
		if n.RowSpace > 0 {
			buf = append(buf, `<m:eqArrPr>`...)
			buf = appendOMMLValTag(buf, "m:rSp", strconv.FormatInt(int64(math.Round(n.RowSpace*twipsPerPt)), 10))
			buf = append(buf, `</m:eqArrPr>`...)
		}
		for _, ch := range n.Children {
			buf = appendOMMLArgXML(buf, "m:e", ch)
		}
		return append(buf, `</m:eqArr>`...)
	case ommlKindFunc:
		buf = append(buf, `<m:func>`...)
		buf = appendOMMLArgXML(buf, "m:fName", n.FuncName)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:func>`...)
	case ommlKindLimLow:
		buf = append(buf, `<m:limLow>`...)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		buf = appendOMMLArgXML(buf, "m:lim", n.Lim)
		return append(buf, `</m:limLow>`...)
	case ommlKindLimUpp:
		buf = append(buf, `<m:limUpp>`...)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		buf = appendOMMLArgXML(buf, "m:lim", n.Lim)
		return append(buf, `</m:limUpp>`...)
	case ommlKindAcc:
		buf = append(buf, `<m:acc>`...)
		if n.Chr != "" {
			buf = append(buf, `<m:accPr>`...)
			buf = appendOMMLValTag(buf, "m:chr", n.Chr)
			buf = append(buf, `</m:accPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:acc>`...)
	case ommlKindBar:
		buf = append(buf, `<m:bar>`...)
		if n.Pos != "" {
			buf = append(buf, `<m:barPr>`...)
			buf = appendOMMLValTag(buf, "m:pos", n.Pos)
			buf = append(buf, `</m:barPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:bar>`...)
	case ommlKindGroupChr:
		buf = append(buf, `<m:groupChr><m:groupChrPr>`...)
		if n.Chr != "" {
			buf = appendOMMLValTag(buf, "m:chr", n.Chr)
		}
		if n.Pos != "" {
			buf = appendOMMLValTag(buf, "m:pos", n.Pos)
		}
		if n.VertJc != "" {
			buf = appendOMMLValTag(buf, "m:vertJc", n.VertJc)
		}
		buf = append(buf, `</m:groupChrPr>`...)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:groupChr>`...)
	case ommlKindBox:
		buf = append(buf, `<m:box>`...)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:box>`...)
	case ommlKindBorderBox:
		buf = append(buf, `<m:borderBox>`...)
		if n.HideTop || n.HideBot || n.HideLeft || n.HideRight || n.StrikeH || n.StrikeV || n.StrikeBLTR || n.StrikeTLBR {
			buf = append(buf, `<m:borderBoxPr>`...)
			if n.HideTop {
				buf = appendOMMLBoolTag(buf, "m:hideTop", true)
			}
			if n.HideBot {
				buf = appendOMMLBoolTag(buf, "m:hideBot", true)
			}
			if n.HideLeft {
				buf = appendOMMLBoolTag(buf, "m:hideLeft", true)
			}
			if n.HideRight {
				buf = appendOMMLBoolTag(buf, "m:hideRight", true)
			}
			if n.StrikeH {
				buf = appendOMMLBoolTag(buf, "m:strikeH", true)
			}
			if n.StrikeV {
				buf = appendOMMLBoolTag(buf, "m:strikeV", true)
			}
			if n.StrikeBLTR {
				buf = appendOMMLBoolTag(buf, "m:strikeBLTR", true)
			}
			if n.StrikeTLBR {
				buf = appendOMMLBoolTag(buf, "m:strikeTLBR", true)
			}
			buf = append(buf, `</m:borderBoxPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:borderBox>`...)
	case ommlKindPhant:
		buf = append(buf, `<m:phant><m:phantPr>`...)
		buf = appendOMMLBoolTag(buf, "m:show", n.Show)
		if n.ZeroWid {
			buf = appendOMMLBoolTag(buf, "m:zeroWid", true)
		}
		if n.ZeroAsc {
			buf = appendOMMLBoolTag(buf, "m:zeroAsc", true)
		}
		if n.ZeroDesc {
			buf = appendOMMLBoolTag(buf, "m:zeroDesc", true)
		}
		buf = append(buf, `</m:phantPr>`...)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:phant>`...)
	case ommlKindBreak:
		return append(buf, `<m:brk/>`...)
	}
	return buf
}

// ommlWrapArg 将零个或多个子节点封装为标准的ommlKindArg参数容器节点
// 入参: nodes 子节点切片
// 返回: *ommlNode 参数容器节点
func ommlWrapArg(nodes ...*ommlNode) *ommlNode {
	arg := &ommlNode{Kind: ommlKindArg}
	for _, n := range nodes {
		if n == nil {
			continue
		}
		if n.Kind == ommlKindArg {
			arg.Children = append(arg.Children, n.Children...)
		} else {
			arg.Children = append(arg.Children, n)
		}
	}
	return arg
}

// ommlStripOuterDelim 若节点为单圆括号定界符则解包其内部参数用于线性分数a/b的分子分母简化
// 入参: n 待检查节点
// 返回: *ommlNode 解包后的参数容器节点
func ommlStripOuterDelim(n *ommlNode) *ommlNode {
	if n != nil && n.Kind == ommlKindDelim && n.BegChr == "(" && n.EndChr == ")" && len(n.Children) == 1 {
		return n.Children[0]
	}
	return ommlWrapArg(n)
}

// parseOMMLTextExpr 将线性或LaTeX风格数学表达式文本解析为标准ommlKindMath语法树
// 入参: expr 原始数学表达式字符串
// 返回: *ommlNode 解析生成的ommlKindMath根节点
func parseOMMLTextExpr(expr string) *ommlNode {
	p := &ommlTextParser{s: strings.TrimSpace(expr)}
	children := p.parseSeq(0)
	if len(children) == 0 && expr != "" {
		children = []*ommlNode{{Kind: ommlKindRun, Text: expr}}
	}
	return &ommlNode{Kind: ommlKindMath, Children: children}
}

// parseOMMLBytes 从XML字节片段解析<m:oMath>或<m:oMathPara>数学公式树
// 入参: data OMML公式XML原始字节
// 返回: *ommlNode 解析出的公式根节点，未找到返回nil
func parseOMMLBytes(data []byte) *ommlNode {
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			if sc.isLocal("oMathPara") || sc.isLocal("oMath") {
				return parseOMMLMath(sc)
			}
		}
	}
	return nil
}

// parseOMMLMath 从已位于<m:oMath>或<m:oMathPara>事件的xmlScanner解析完整OMML语法树并消耗至结束标签
// 入参: sc XML流式扫描器
// 返回: *ommlNode 解析出的公式根节点
func parseOMMLMath(sc *xmlScanner) *ommlNode {
	return parseOMMLMathDepth(sc, 0)
}

// parseOMMLMathDepth 携带递归深度上限从xmlScanner解析<m:oMath>或<m:oMathPara>完整OMML语法树
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的公式根节点
func parseOMMLMathDepth(sc *xmlScanner, parseDepth int) *ommlNode {
	if sc == nil || (sc.kind != xmlStart && sc.kind != xmlSelfClose) {
		return nil
	}
	if parseDepth >= ommlMaxParseDepth {
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return nil
	}
	if sc.isLocal("oMathPara") {
		node := &ommlNode{Kind: ommlKindMathPara, JC: "center"}
		if sc.kind != xmlStart {
			return node
		}
		depth := 1
		for depth > 0 && sc.next() {
			switch sc.kind {
			case xmlEnd:
				depth--
			case xmlStart, xmlSelfClose:
				if depth == 1 {
					switch string(sc.local) {
					case "oMathParaPr":
						if sc.kind == xmlStart {
							parseOMMLMathParaPr(sc, node)
						}
						continue
					case "oMath":
						if child := parseOMMLMathDepth(sc, parseDepth+1); child != nil {
							node.Children = append(node.Children, child)
						}
						continue
					}
				}
				if sc.kind == xmlStart {
					depth++
				}
			}
		}
		return node
	}
	node := &ommlNode{Kind: ommlKindMath}
	if sc.kind != xmlStart {
		return node
	}
	node.Children = parseOMMLChildren(sc, parseDepth+1)
	return node
}

// parseOMMLMathParaPr 解析<m:oMathParaPr>块级对齐属性
// 入参: sc XML流式扫描器, node 目标oMathPara节点指针
func parseOMMLMathParaPr(sc *xmlScanner, node *ommlNode) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if sc.isLocal("jc") {
				if v := ommlAttrVal(sc); v != "" {
					node.JC = v
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
}

// parseOMMLChildren 解析当前容器元素内部全部OMML子表达式并消耗至对应结束标签
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: []*ommlNode 解析出的子节点切片
func parseOMMLChildren(sc *xmlScanner, parseDepth int) []*ommlNode {
	var out []*ommlNode
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if parseDepth >= ommlMaxParseDepth {
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
				if child, handled := parseOMMLElement(sc, parseDepth); handled {
					if child != nil {
						out = append(out, child)
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return out
}

// parseOMMLArg 解析<m:e>/<m:num>/<m:den>/<m:deg>/<m:sub>/<m:sup>/<m:lim>/<m:fName>参数容器
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的参数容器节点
func parseOMMLArg(sc *xmlScanner, parseDepth int) *ommlNode {
	arg := &ommlNode{Kind: ommlKindArg}
	if sc.kind == xmlStart {
		if parseDepth >= ommlMaxParseDepth {
			sc.skipElement()
			return arg
		}
		arg.Children = parseOMMLChildren(sc, parseDepth+1)
	}
	return arg
}

// parseOMMLElement 按标签本地名分发解析单个OMML数学结构节点
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的结构节点, bool 当前元素是否已被识别处理
func parseOMMLElement(sc *xmlScanner, parseDepth int) (*ommlNode, bool) {
	if parseDepth >= ommlMaxParseDepth {
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return nil, true
	}
	switch string(sc.local) {
	case "r":
		return parseOMMLRun(sc), true
	case "f":
		return parseOMMLFrac(sc, parseDepth), true
	case "rad":
		return parseOMMLRad(sc, parseDepth), true
	case "sSup":
		return parseOMMLScript(sc, ommlKindSSup, parseDepth), true
	case "sSub":
		return parseOMMLScript(sc, ommlKindSSub, parseDepth), true
	case "sSubSup":
		return parseOMMLScript(sc, ommlKindSSubSup, parseDepth), true
	case "sPre":
		return parseOMMLScript(sc, ommlKindSPre, parseDepth), true
	case "nary":
		return parseOMMLNary(sc, parseDepth), true
	case "d":
		return parseOMMLDelim(sc, parseDepth), true
	case "m":
		return parseOMMLMatrix(sc, parseDepth), true
	case "eqArr":
		return parseOMMLEqArr(sc, parseDepth), true
	case "func":
		return parseOMMLFunc(sc, parseDepth), true
	case "limLow":
		return parseOMMLLim(sc, ommlKindLimLow, parseDepth), true
	case "limUpp":
		return parseOMMLLim(sc, ommlKindLimUpp, parseDepth), true
	case "acc":
		return parseOMMLAcc(sc, parseDepth), true
	case "bar":
		return parseOMMLBar(sc, parseDepth), true
	case "groupChr":
		return parseOMMLGroupChr(sc, parseDepth), true
	case "box":
		return parseOMMLBox(sc, parseDepth), true
	case "borderBox":
		return parseOMMLBorderBox(sc, parseDepth), true
	case "phant":
		return parseOMMLPhant(sc, parseDepth), true
	case "oMath":
		return parseOMMLMathDepth(sc, parseDepth+1), true
	case "brk":
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return &ommlNode{Kind: ommlKindBreak}, true
	case "argPr", "ctrlPr", "rPr", "fPr", "radPr", "sSupPr", "sSubPr", "sSubSupPr", "sPrePr", "naryPr", "dPr", "mPr", "eqArrPr", "funcPr", "limLowPr", "limUppPr", "accPr", "barPr", "groupChrPr", "boxPr", "borderBoxPr", "phantPr":
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return nil, true
	}
	return nil, false
}

// ommlAttrVal 读取OMML属性val或m:val的解码字符串
// 入参: sc XML流式扫描器
// 返回: string 属性值字符串，未找到返回空串
func ommlAttrVal(sc *xmlScanner) string {
	if v, ok := sc.attrString("m:val"); ok {
		return v
	}
	if v, ok := sc.attrString("val"); ok {
		return v
	}
	return ""
}

// ommlAttrBool 解析OMML开关元素（无val属性默认为true，0/off/false为false）
// 入参: sc XML流式扫描器
// 返回: bool 解析后的布尔开关值
func ommlAttrBool(sc *xmlScanner) bool {
	v, ok := sc.attrString("m:val")
	if !ok {
		v, ok = sc.attrString("val")
	}
	if !ok || v == "" {
		return true
	}
	low := strings.ToLower(strings.TrimSpace(v))
	return low != "0" && low != "false" && low != "off"
}

// parseOMMLRun 解析<m:r>数学文本片段及其<m:rPr>/<w:rPr>/<a:rPr>样式
// 入参: sc XML流式扫描器
// 返回: *ommlNode 解析出的文本片段节点
func parseOMMLRun(sc *xmlScanner) *ommlNode {
	n := &ommlNode{Kind: ommlKindRun}
	if sc.kind != xmlStart {
		return n
	}
	var sb strings.Builder
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "rPr":
					pfx := string(sc.prefix())
					if pfx == "m" {
						if sc.kind == xmlStart {
							parseOMMLMathRunProps(sc, &n.RunProps)
						}
					} else {
						parseOMMLHostRunProps(sc, &n.RunProps)
					}
					continue
				case "t":
					if sc.kind == xmlStart {
						sb.WriteString(sc.readElementText())
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	n.Text = sb.String()
	return n
}

// parseOMMLMathRunProps 解析<m:rPr>数学专用样式属性
// 入参: sc XML流式扫描器, rp 待填充的数学文本样式指针
func parseOMMLMathRunProps(sc *xmlScanner, rp *ommlRunProps) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "sty":
				rp.Sty = ommlAttrVal(sc)
			case "scr":
				rp.Scr = ommlAttrVal(sc)
			case "nor":
				rp.Nor = ommlAttrBool(sc)
			case "lit":
				rp.Lit = ommlAttrBool(sc)
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
}

// parseOMMLHostRunProps 解析<w:rPr>或<a:rPr>字号、字体、颜色与粗斜体属性
// 入参: sc XML流式扫描器, rp 待填充的数学文本样式指针
func parseOMMLHostRunProps(sc *xmlScanner, rp *ommlRunProps) {
	if szStr, ok := sc.attrString("sz"); ok && szStr != "" {
		if v, err := strconv.ParseFloat(szStr, 64); err == nil && v > 0 {
			rp.FontSize = v / 100.0
			rp.HasSize = true
		}
	}
	if bStr, ok := sc.attrString("b"); ok {
		rp.Bold = parseVMLBool(bStr, true)
		rp.HasBold = true
	}
	if iStr, ok := sc.attrString("i"); ok {
		rp.Italic = parseVMLBool(iStr, true)
		rp.HasItalic = true
	}
	if sc.kind != xmlStart {
		return
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "sz":
				if v, err := strconv.ParseFloat(ommlAttrVal(sc), 64); err == nil && v > 0 {
					rp.FontSize = halfPtToPt(v)
					rp.HasSize = true
				}
			case "color":
				if c, ok := parseHexRGB(ommlAttrVal(sc)); ok {
					rp.Color = c
					rp.HasColor = true
				}
			case "srgbClr":
				if c, ok := parseHexRGB(ommlAttrVal(sc)); ok {
					rp.Color = c
					rp.HasColor = true
				}
			case "rFonts":
				if fam := vmlAttrAny(sc, "w:ascii", "ascii", "w:hAnsi", "hAnsi", "w:eastAsia", "eastAsia"); fam != "" {
					rp.FontFamily = fam
				}
			case "latin":
				if tf := sc.attrValue("typeface"); tf != "" {
					rp.FontFamily = tf
				}
			case "b":
				rp.Bold = ommlAttrBool(sc)
				rp.HasBold = true
			case "i":
				rp.Italic = ommlAttrBool(sc)
				rp.HasItalic = true
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
}

// parseOMMLFrac 解析<m:f>分数结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的分数节点
func parseOMMLFrac(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindFrac, FracType: "bar"}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "fPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								if sc.isLocal("type") {
									if v := ommlAttrVal(sc); v != "" {
										n.FracType = v
									}
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				case "num":
					n.Num = parseOMMLArg(sc, parseDepth)
					continue
				case "den":
					n.Den = parseOMMLArg(sc, parseDepth)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLRad 解析<m:rad>根号结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的根号节点
func parseOMMLRad(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindRad}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "radPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								if sc.isLocal("degHide") {
									n.DegHide = ommlAttrBool(sc)
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				case "deg":
					n.Deg = parseOMMLArg(sc, parseDepth)
					continue
				case "e":
					n.Base = parseOMMLArg(sc, parseDepth)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLScript 解析<m:sSup>/<m:sSub>/<m:sSubSup>/<m:sPre>上下标结构
// 入参: sc XML流式扫描器, kind 上下标节点类型枚举, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的上下标节点
func parseOMMLScript(sc *xmlScanner, kind ommlNodeKind, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: kind}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "e":
					n.Base = parseOMMLArg(sc, parseDepth)
					continue
				case "sup":
					n.Sup = parseOMMLArg(sc, parseDepth)
					continue
				case "sub":
					n.Sub = parseOMMLArg(sc, parseDepth)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLNary 解析<m:nary>积分/求和/连乘等N元运算符结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的N元运算符节点
func parseOMMLNary(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindNary, Chr: "\u222B", Grow: true}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "naryPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								switch string(sc.local) {
								case "chr":
									if v := ommlAttrVal(sc); v != "" {
										n.Chr = v
									}
								case "limLoc":
									if v := ommlAttrVal(sc); v != "" {
										n.LimLoc = v
									}
								case "grow":
									n.Grow = ommlAttrBool(sc)
									n.HasGrow = true
								case "subHide":
									n.SubHide = ommlAttrBool(sc)
								case "supHide":
									n.SupHide = ommlAttrBool(sc)
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				case "sub":
					n.Sub = parseOMMLArg(sc, parseDepth)
					continue
				case "sup":
					n.Sup = parseOMMLArg(sc, parseDepth)
					continue
				case "e":
					n.Base = parseOMMLArg(sc, parseDepth)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	if n.LimLoc == "" {
		if n.Chr == "\u222B" || n.Chr == "\u222C" || n.Chr == "\u222D" || n.Chr == "\u222E" {
			n.LimLoc = "subSup"
		} else {
			n.LimLoc = "undOvr"
		}
	}
	return n
}

// parseOMMLDelim 解析<m:d>自适应定界符结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的定界符节点
func parseOMMLDelim(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindDelim, BegChr: "(", EndChr: ")", SepChr: "|", Grow: true}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "dPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								switch string(sc.local) {
								case "begChr":
									n.BegChr = ommlAttrVal(sc)
									n.HasBegChr = true
								case "endChr":
									n.EndChr = ommlAttrVal(sc)
									n.HasEndChr = true
								case "sepChr":
									n.SepChr = ommlAttrVal(sc)
									n.HasSepChr = true
								case "grow":
									n.Grow = ommlAttrBool(sc)
									n.HasGrow = true
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				case "e":
					n.Children = append(n.Children, parseOMMLArg(sc, parseDepth))
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLMatrix 解析<m:m>矩阵及列对齐属性
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的矩阵节点
func parseOMMLMatrix(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindMatrix}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "mPr":
					if sc.kind == xmlStart {
						prD := 1
						curCount := 1
						curJc := "center"
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								if prD == 3 && sc.isLocal("mc") {
									for k := 0; k < curCount; k++ {
										n.ColAligns = append(n.ColAligns, curJc)
									}
									curCount = 1
									curJc = "center"
								}
								prD--
							case xmlStart, xmlSelfClose:
								switch string(sc.local) {
								case "count":
									if v, err := strconv.Atoi(ommlAttrVal(sc)); err == nil && v > 0 {
										curCount = v
									}
								case "mcJc":
									if v := ommlAttrVal(sc); v != "" {
										curJc = v
									}
								case "rSp":
									if v, err := strconv.ParseFloat(ommlAttrVal(sc), 64); err == nil && v > 0 {
										n.RowSpace = twipsToPt(v)
									}
								case "cSp":
									if v, err := strconv.ParseFloat(ommlAttrVal(sc), 64); err == nil && v > 0 {
										n.ColSpace = twipsToPt(v)
									}
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				case "mr":
					row := &ommlNode{Kind: ommlKindMatrixRow}
					if sc.kind == xmlStart {
						rD := 1
						for rD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								rD--
							case xmlStart, xmlSelfClose:
								if rD == 1 && sc.isLocal("e") {
									row.Children = append(row.Children, parseOMMLArg(sc, parseDepth))
									continue
								}
								if sc.kind == xmlStart {
									rD++
								}
							}
						}
					}
					n.Children = append(n.Children, row)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLEqArr 解析<m:eqArr>多行方程组结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的方程组节点
func parseOMMLEqArr(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindEqArr}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "eqArrPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								if sc.isLocal("rSp") {
									if v, err := strconv.ParseFloat(ommlAttrVal(sc), 64); err == nil && v > 0 {
										n.RowSpace = twipsToPt(v)
									}
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				case "e":
					n.Children = append(n.Children, parseOMMLArg(sc, parseDepth))
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLFunc 解析<m:func>数学函数结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的函数应用节点
func parseOMMLFunc(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindFunc}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "fName":
					n.FuncName = parseOMMLArg(sc, parseDepth)
					continue
				case "e":
					n.Base = parseOMMLArg(sc, parseDepth)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLLim 解析<m:limLow>/<m:limUpp>上下限结构
// 入参: sc XML流式扫描器, kind 上限或下限节点类型枚举, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的上下限节点
func parseOMMLLim(sc *xmlScanner, kind ommlNodeKind, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: kind}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "e":
					n.Base = parseOMMLArg(sc, parseDepth)
					continue
				case "lim":
					n.Lim = parseOMMLArg(sc, parseDepth)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLAcc 解析<m:acc>顶标重音结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的顶标重音节点
func parseOMMLAcc(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindAcc, Chr: "\u0302"}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "accPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								if sc.isLocal("chr") {
									if v := ommlAttrVal(sc); v != "" {
										n.Chr = v
									}
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				case "e":
					n.Base = parseOMMLArg(sc, parseDepth)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLBar 解析<m:bar>上/下横线结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的横线修饰节点
func parseOMMLBar(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindBar, Pos: "top"}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "barPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								if sc.isLocal("pos") {
									if v := ommlAttrVal(sc); v != "" {
										n.Pos = v
									}
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				case "e":
					n.Base = parseOMMLArg(sc, parseDepth)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLGroupChr 解析<m:groupChr>水平大括号结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的水平大括号节点
func parseOMMLGroupChr(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindGroupChr, Chr: "\u23DF", Pos: "bot", VertJc: "top"}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "groupChrPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								switch string(sc.local) {
								case "chr":
									if v := ommlAttrVal(sc); v != "" {
										n.Chr = v
									}
								case "pos":
									if v := ommlAttrVal(sc); v != "" {
										n.Pos = v
									}
								case "vertJc":
									if v := ommlAttrVal(sc); v != "" {
										n.VertJc = v
									}
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				case "e":
					n.Base = parseOMMLArg(sc, parseDepth)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLBox 解析<m:box>包装框结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的包装框节点
func parseOMMLBox(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindBox}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("e") {
				n.Base = parseOMMLArg(sc, parseDepth)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLBorderBox 解析<m:borderBox>带可隐藏边框与删除线的数学框
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的带边框数学框节点
func parseOMMLBorderBox(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindBorderBox}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "borderBoxPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								switch string(sc.local) {
								case "hideTop":
									n.HideTop = ommlAttrBool(sc)
								case "hideBot":
									n.HideBot = ommlAttrBool(sc)
								case "hideLeft":
									n.HideLeft = ommlAttrBool(sc)
								case "hideRight":
									n.HideRight = ommlAttrBool(sc)
								case "strikeH":
									n.StrikeH = ommlAttrBool(sc)
								case "strikeV":
									n.StrikeV = ommlAttrBool(sc)
								case "strikeBLTR":
									n.StrikeBLTR = ommlAttrBool(sc)
								case "strikeTLBR":
									n.StrikeTLBR = ommlAttrBool(sc)
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				case "e":
					n.Base = parseOMMLArg(sc, parseDepth)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// parseOMMLPhant 解析<m:phant>占位隐形框结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的隐形占位节点
func parseOMMLPhant(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindPhant, Show: false}
	if sc.kind != xmlStart {
		return n
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "phantPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								switch string(sc.local) {
								case "show":
									n.Show = ommlAttrBool(sc)
								case "zeroWid":
									n.ZeroWid = ommlAttrBool(sc)
								case "zeroAsc":
									n.ZeroAsc = ommlAttrBool(sc)
								case "zeroDesc":
									n.ZeroDesc = ommlAttrBool(sc)
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				case "e":
					n.Base = parseOMMLArg(sc, parseDepth)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return n
}

// ommlExtractPlainText 从OMML公式树提取清晰可读的纯数学文本表示
// 入参: node 公式语法树根节点
// 返回: string 格式化后的纯数学文本
func ommlExtractPlainText(node *ommlNode) string {
	if node == nil {
		return ""
	}
	var sb strings.Builder
	writeOMMLPlainTextMode(&sb, node, false)
	return sb.String()
}

// ommlExtractPlainTextMode 按是否剥离对齐锚&从OMML子树提取纯文本表示
// 入参: node 公式子树节点, stripAmp 是否去除对齐标记&
// 返回: string 提取出的纯数学文本
func ommlExtractPlainTextMode(node *ommlNode, stripAmp bool) string {
	if node == nil {
		return ""
	}
	var sb strings.Builder
	writeOMMLPlainTextMode(&sb, node, stripAmp)
	return sb.String()
}

// ommlNeedsParens 判断分子分母文本是否含加减或空格需加括号消歧
// 入参: s 待判断的表达式文本
// 返回: bool 是否需要外加圆括号
func ommlNeedsParens(s string) bool {
	if len(s) <= 1 {
		return false
	}
	if strings.HasPrefix(s, "(") && strings.HasSuffix(s, ")") {
		return false
	}
	return strings.ContainsAny(s, "+-−= ")
}

// ommlFormatScriptToken 将单字符或复合上下标格式化为简洁可读后缀
// 入参: s 上下标内容文本, alwaysBrace 单字符时是否仍用花括号包裹
// 返回: string 格式化后的上下标文本
func ommlFormatScriptToken(s string, alwaysBrace bool) string {
	if s == "" {
		return ""
	}
	if !alwaysBrace && len([]rune(s)) == 1 {
		return s
	}
	return "{" + s + "}"
}

// writeOMMLPlainTextMode 递归将OMML语法树序列化为可读纯数学文本（仅在对齐结构中剥离&对齐锚）
// 入参: sb 字符串构建器指针, n 当前公式节点, stripAmp 是否去除对齐标记&
func writeOMMLPlainTextMode(sb *strings.Builder, n *ommlNode, stripAmp bool) {
	if n == nil {
		return
	}
	switch n.Kind {
	case ommlKindMath, ommlKindArg:
		for _, ch := range n.Children {
			writeOMMLPlainTextMode(sb, ch, stripAmp)
		}
	case ommlKindMathPara:
		lines := expandOMMLMathParaLines(n)
		for i, ch := range lines {
			if i > 0 {
				sb.WriteByte('\n')
			}
			writeOMMLPlainTextMode(sb, ch, stripAmp)
		}
	case ommlKindBreak:
		sb.WriteByte('\n')
	case ommlKindRun:
		txt := n.Text
		if stripAmp {
			txt = strings.ReplaceAll(txt, "&", "")
		}
		sb.WriteString(txt)
	case ommlKindFrac:
		num := ommlExtractPlainTextMode(n.Num, stripAmp)
		den := ommlExtractPlainTextMode(n.Den, stripAmp)
		if n.FracType == "noBar" {
			sb.WriteString("C(")
			sb.WriteString(num)
			sb.WriteString(",")
			sb.WriteString(den)
			sb.WriteByte(')')
			return
		}
		if ommlNeedsParens(num) {
			sb.WriteByte('(')
			sb.WriteString(num)
			sb.WriteByte(')')
		} else {
			sb.WriteString(num)
		}
		sb.WriteByte('/')
		if ommlNeedsParens(den) {
			sb.WriteByte('(')
			sb.WriteString(den)
			sb.WriteByte(')')
		} else {
			sb.WriteString(den)
		}
	case ommlKindRad:
		deg := ommlExtractPlainTextMode(n.Deg, stripAmp)
		body := ommlExtractPlainTextMode(n.Base, stripAmp)
		if !n.DegHide && deg != "" {
			sb.WriteString(deg)
		}
		sb.WriteString("√(")
		sb.WriteString(body)
		sb.WriteByte(')')
	case ommlKindSSup:
		writeOMMLPlainTextMode(sb, n.Base, stripAmp)
		if sup := ommlExtractPlainTextMode(n.Sup, stripAmp); sup != "" {
			sb.WriteByte('^')
			sb.WriteString(ommlFormatScriptToken(sup, false))
		}
	case ommlKindSSub:
		writeOMMLPlainTextMode(sb, n.Base, stripAmp)
		if sub := ommlExtractPlainTextMode(n.Sub, stripAmp); sub != "" {
			sb.WriteByte('_')
			sb.WriteString(ommlFormatScriptToken(sub, false))
		}
	case ommlKindSSubSup:
		writeOMMLPlainTextMode(sb, n.Base, stripAmp)
		if sub := ommlExtractPlainTextMode(n.Sub, stripAmp); sub != "" {
			sb.WriteByte('_')
			sb.WriteString(ommlFormatScriptToken(sub, false))
		}
		if sup := ommlExtractPlainTextMode(n.Sup, stripAmp); sup != "" {
			sb.WriteByte('^')
			sb.WriteString(ommlFormatScriptToken(sup, false))
		}
	case ommlKindSPre:
		if sub := ommlExtractPlainTextMode(n.Sub, stripAmp); sub != "" {
			sb.WriteByte('_')
			sb.WriteString(ommlFormatScriptToken(sub, false))
		}
		if sup := ommlExtractPlainTextMode(n.Sup, stripAmp); sup != "" {
			sb.WriteByte('^')
			sb.WriteString(ommlFormatScriptToken(sup, false))
		}
		writeOMMLPlainTextMode(sb, n.Base, stripAmp)
	case ommlKindNary:
		sb.WriteString(n.Chr)
		if !n.SubHide {
			if sub := ommlExtractPlainTextMode(n.Sub, stripAmp); sub != "" {
				sb.WriteByte('_')
				sb.WriteString(ommlFormatScriptToken(sub, true))
			}
		}
		if !n.SupHide {
			if sup := ommlExtractPlainTextMode(n.Sup, stripAmp); sup != "" {
				sb.WriteByte('^')
				sb.WriteString(ommlFormatScriptToken(sup, true))
			}
		}
		if body := ommlExtractPlainTextMode(n.Base, stripAmp); body != "" {
			sb.WriteByte(' ')
			sb.WriteString(body)
		}
	case ommlKindDelim:
		sb.WriteString(n.BegChr)
		for i, ch := range n.Children {
			if i > 0 {
				sb.WriteString(n.SepChr)
			}
			writeOMMLPlainTextMode(sb, ch, stripAmp)
		}
		sb.WriteString(n.EndChr)
	case ommlKindMatrix:
		sb.WriteByte('[')
		for ri, row := range n.Children {
			if ri > 0 {
				sb.WriteString("; ")
			}
			for ci, cell := range row.Children {
				if ci > 0 {
					sb.WriteString(", ")
				}
				writeOMMLPlainTextMode(sb, cell, stripAmp)
			}
		}
		sb.WriteByte(']')
	case ommlKindEqArr:
		for i, row := range n.Children {
			if i > 0 {
				sb.WriteByte('\n')
			}
			writeOMMLPlainTextMode(sb, row, true)
		}
	case ommlKindFunc:
		fn := ommlExtractPlainTextMode(n.FuncName, stripAmp)
		sb.WriteString(fn)
		body := ommlExtractPlainTextMode(n.Base, stripAmp)
		if body != "" {
			if !strings.HasPrefix(body, "(") {
				sb.WriteByte(' ')
			}
			sb.WriteString(body)
		}
	case ommlKindLimLow:
		writeOMMLPlainTextMode(sb, n.Base, stripAmp)
		if lim := ommlExtractPlainTextMode(n.Lim, stripAmp); lim != "" {
			sb.WriteByte('_')
			sb.WriteString(ommlFormatScriptToken(lim, true))
		}
	case ommlKindLimUpp:
		writeOMMLPlainTextMode(sb, n.Base, stripAmp)
		if lim := ommlExtractPlainTextMode(n.Lim, stripAmp); lim != "" {
			sb.WriteByte('^')
			sb.WriteString(ommlFormatScriptToken(lim, true))
		}
	case ommlKindAcc, ommlKindBar, ommlKindGroupChr, ommlKindBox, ommlKindBorderBox:
		writeOMMLPlainTextMode(sb, n.Base, stripAmp)
	case ommlKindPhant:
		if n.Show {
			writeOMMLPlainTextMode(sb, n.Base, stripAmp)
		}
	}
}

// splitOMMLMathLines 将含<m:brk/>或\\换行的单个oMath表达式拆分为多行oMath节点切片
// 入参: node 待拆分的公式节点
// 返回: []*ommlNode 拆分后的逐行公式节点切片
func splitOMMLMathLines(node *ommlNode) []*ommlNode {
	if node == nil {
		return nil
	}
	if node.Kind != ommlKindMath && node.Kind != ommlKindArg {
		return []*ommlNode{node}
	}
	hasBreak := false
	for _, ch := range node.Children {
		if ch.Kind == ommlKindBreak || (ch.Kind == ommlKindRun && strings.Contains(ch.Text, `\\`)) {
			hasBreak = true
			break
		}
	}
	if !hasBreak {
		return []*ommlNode{node}
	}
	lines := []*ommlNode{{Kind: ommlKindMath}}
	for _, ch := range node.Children {
		if ch.Kind == ommlKindBreak {
			lines = append(lines, &ommlNode{Kind: ommlKindMath})
			continue
		}
		if ch.Kind == ommlKindRun && strings.Contains(ch.Text, `\\`) {
			parts := strings.Split(ch.Text, `\\`)
			for i, part := range parts {
				if i > 0 {
					lines = append(lines, &ommlNode{Kind: ommlKindMath})
				}
				if part != "" {
					cp := *ch
					cp.Text = part
					lines[len(lines)-1].Children = append(lines[len(lines)-1].Children, &cp)
				}
			}
			continue
		}
		lines[len(lines)-1].Children = append(lines[len(lines)-1].Children, ch)
	}
	out := make([]*ommlNode, 0, len(lines))
	for _, ln := range lines {
		if len(ln.Children) > 0 {
			out = append(out, ln)
		}
	}
	if len(out) == 0 {
		return []*ommlNode{node}
	}
	return out
}

// expandOMMLMathParaLines 展开<m:oMathPara>中的全部<m:oMath>与显式换行标记为扁平多行列表
// 入参: node 块级公式段落节点
// 返回: []*ommlNode 展开后的扁平公式行切片
func expandOMMLMathParaLines(node *ommlNode) []*ommlNode {
	if node == nil || len(node.Children) == 0 {
		return nil
	}
	out := make([]*ommlNode, 0, len(node.Children))
	for _, ch := range node.Children {
		out = append(out, splitOMMLMathLines(ch)...)
	}
	return out
}

// ommlSubCtx 基于父排版上下文按比例缩减字号并累积嵌套缩放系数（受最小字号保护）
// 入参: ctx 父级公式排版上下文, ratio 子级字号缩放比例
// 返回: ommlLayoutCtx 生成的子级排版上下文
func ommlSubCtx(ctx ommlLayoutCtx, ratio float64) ommlLayoutCtx {
	sub := ctx
	sc := ctx.scale
	if sc <= 0 {
		sc = 1.0
	}
	sub.scale = sc * ratio
	sub.fontSize = math.Max(ctx.fontSize*ratio, ommlMinScriptSizePt)
	sub.depth = ctx.depth + 1
	return sub
}

// measureOMML 测量OMML公式在指定字体与字号下的总宽度、基线上升高度与下降深度
// 入参: node 公式根节点, fonts 字体目录, fontSize 基准字号(pt), color 默认文字颜色
// 返回: float64 公式总宽度, float64 基线以上上升高度, float64 基线以下下降深度
func measureOMML(node *ommlNode, fonts *fontCatalog, fontSize float64, color gfxgo.Color) (width, ascent, descent float64) {
	if node == nil {
		return 0, 0, 0
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
	}
	if fontSize <= 0 {
		fontSize = ommlDefaultSizePt
	}
	box := layoutOMMLNode(node, ommlLayoutCtx{fonts: fonts, fontSize: fontSize, scale: 1.0, color: color})
	return box.W, box.Asc, box.Desc
}

// renderOMMLToScene 将OMML公式排版为精准定位的SceneElement切片并返回占宽、上升高度与下降深度
// 入参: node 公式根节点, fonts 字体目录, x 起始横坐标, baselineY 基线纵坐标, fontSize 基准字号(pt), color 默认颜色, maxWidth 最大可用宽度(0表示不限)
// 返回: []SceneElement 排版生成的场景元素切片, float64 公式总宽度, float64 基线上升高度, float64 基线下降深度
func renderOMMLToScene(node *ommlNode, fonts *fontCatalog, x, baselineY, fontSize float64, color gfxgo.Color, maxWidth float64) ([]SceneElement, float64, float64, float64) {
	if node == nil {
		return nil, 0, 0, 0
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
	}
	if fontSize <= 0 {
		fontSize = ommlDefaultSizePt
	}
	if node.Kind == ommlKindMathPara {
		return renderOMMLMathPara(node, fonts, x, baselineY, fontSize, color, maxWidth)
	}
	box := layoutOMMLNode(node, ommlLayoutCtx{fonts: fonts, fontSize: fontSize, scale: 1.0, color: color})
	if maxWidth > 0 && box.W > maxWidth && box.W > 1e-6 {
		ratio := maxWidth / box.W
		scaledSize := math.Max(fontSize*ratio, ommlMinScriptSizePt)
		box = layoutOMMLNode(node, ommlLayoutCtx{fonts: fonts, fontSize: scaledSize, scale: scaledSize / fontSize, color: color})
	}
	elems := shiftOMMLElems(box.Elems, x, baselineY)
	return elems, box.W, box.Asc, box.Desc
}

// layoutOMMLMathPara 测量并排版单行或多行<m:oMathPara>块级公式返回真实合并宽度与逐行总高度
// 入参: node 块级公式段落节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的公式盒子结果
func layoutOMMLMathPara(node *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	lines := expandOMMLMathParaLines(node)
	if len(lines) == 0 {
		return ommlBoxLayout{}
	}
	if len(lines) == 1 {
		return layoutOMMLNode(lines[0], ctx)
	}
	boxes := make([]ommlBoxLayout, len(lines))
	maxW := 0.0
	for i, ln := range lines {
		boxes[i] = layoutOMMLNode(ln, ctx)
		if boxes[i].W > maxW {
			maxW = boxes[i].W
		}
	}
	lineGap := ctx.fontSize * 0.45
	var out []SceneElement
	curY := 0.0
	firstAsc := 0.0
	totalDesc := 0.0
	for i, b := range boxes {
		if i == 0 {
			firstAsc = b.Asc
		} else {
			curY += b.Asc + lineGap
		}
		dx := 0.0
		if maxW > b.W {
			switch node.JC {
			case "right":
				dx = maxW - b.W
			case "left":
				dx = 0
			default:
				dx = (maxW - b.W) * 0.5
			}
		}
		out = append(out, shiftOMMLElems(b.Elems, dx, curY)...)
		totalDesc = curY + b.Desc
		curY += b.Desc
	}
	return ommlBoxLayout{W: maxW, Asc: firstAsc, Desc: totalDesc, Elems: out}
}

// renderOMMLMathPara 排版块级<m:oMathPara>公式并支持多行换行、居中/右对齐及右对齐公式编号
// 入参: node 块级公式段落节点, fonts 字体目录, x 起始横坐标, baselineY 首行基线纵坐标, fontSize 基准字号(pt), color 默认颜色, maxWidth 最大可用宽度
// 返回: []SceneElement 排版生成的场景元素切片, float64 块级公式总宽度, float64 首行基线上升高度, float64 首行基线以下总高度
func renderOMMLMathPara(node *ommlNode, fonts *fontCatalog, x, baselineY, fontSize float64, color gfxgo.Color, maxWidth float64) ([]SceneElement, float64, float64, float64) {
	lines := expandOMMLMathParaLines(node)
	if len(lines) == 0 {
		return nil, 0, 0, 0
	}
	baseCtx := ommlLayoutCtx{fonts: fonts, fontSize: fontSize, scale: 1.0, color: color}
	if len(lines) == 1 {
		child := lines[0]
		mainNode, numNode := splitOMMLEquationNumber(child)
		if numNode != nil && maxWidth > 0 {
			mBox := layoutOMMLNode(mainNode, baseCtx)
			nBox := layoutOMMLNode(numNode, baseCtx)
			availMain := math.Max(maxWidth-nBox.W-fontSize, fontSize)
			if mBox.W > availMain && mBox.W > 1e-6 {
				sc := math.Max(fontSize*(availMain/mBox.W), ommlMinScriptSizePt)
				mBox = layoutOMMLNode(mainNode, ommlLayoutCtx{fonts: fonts, fontSize: sc, scale: sc / fontSize, color: color})
			}
			mainX := x + (maxWidth-mBox.W)*0.5
			if mainX+mBox.W+fontSize*0.5 > x+maxWidth-nBox.W {
				mainX = x + math.Max(0, (availMain-mBox.W)*0.5)
			}
			numX := x + maxWidth - nBox.W
			var out []SceneElement
			out = append(out, shiftOMMLElems(mBox.Elems, mainX, baselineY)...)
			out = append(out, shiftOMMLElems(nBox.Elems, numX, baselineY)...)
			return out, maxWidth, math.Max(mBox.Asc, nBox.Asc), math.Max(mBox.Desc, nBox.Desc)
		}
		box := layoutOMMLNode(child, baseCtx)
		if maxWidth > 0 && box.W > maxWidth && box.W > 1e-6 {
			sc := math.Max(fontSize*(maxWidth/box.W), ommlMinScriptSizePt)
			box = layoutOMMLNode(child, ommlLayoutCtx{fonts: fonts, fontSize: sc, scale: sc / fontSize, color: color})
		}
		dx := x
		if maxWidth > box.W {
			switch node.JC {
			case "right":
				dx = x + maxWidth - box.W
			case "left":
				dx = x
			default:
				dx = x + (maxWidth-box.W)*0.5
			}
		}
		return shiftOMMLElems(box.Elems, dx, baselineY), box.W, box.Asc, box.Desc
	}
	boxes := make([]ommlBoxLayout, len(lines))
	maxW := 0.0
	for i, ch := range lines {
		b := layoutOMMLNode(ch, baseCtx)
		if maxWidth > 0 && b.W > maxWidth && b.W > 1e-6 {
			sc := math.Max(fontSize*(maxWidth/b.W), ommlMinScriptSizePt)
			b = layoutOMMLNode(ch, ommlLayoutCtx{fonts: fonts, fontSize: sc, scale: sc / fontSize, color: color})
		}
		boxes[i] = b
		if b.W > maxW {
			maxW = b.W
		}
	}
	alignW := maxW
	if maxWidth > alignW {
		alignW = maxWidth
	}
	var out []SceneElement
	curY := baselineY
	firstAsc := 0.0
	totalH := 0.0
	lineGap := fontSize * 0.45
	for i, b := range boxes {
		if i == 0 {
			firstAsc = b.Asc
		} else {
			curY += b.Asc + lineGap
		}
		dx := x
		if alignW > b.W {
			switch node.JC {
			case "right":
				dx = x + alignW - b.W
			case "left":
				dx = x
			default:
				dx = x + (alignW-b.W)*0.5
			}
		}
		out = append(out, shiftOMMLElems(b.Elems, dx, curY)...)
		totalH = (curY - baselineY) + b.Desc
		curY += b.Desc
	}
	return out, maxW, firstAsc, totalH
}

// splitOMMLEquationNumber 识别末尾以#分隔的块级公式编号（如E=mc^2#(1)）并拆分主公式与编号节点
// 入参: mathNode 单行公式节点
// 返回: *ommlNode 主公式节点, *ommlNode 右对齐公式编号节点，无编号返回nil
func splitOMMLEquationNumber(mathNode *ommlNode) (*ommlNode, *ommlNode) {
	if mathNode == nil || len(mathNode.Children) < 2 {
		return mathNode, nil
	}
	for i := len(mathNode.Children) - 1; i >= 1; i-- {
		ch := mathNode.Children[i]
		if ch.Kind == ommlKindRun && strings.ContainsRune(ch.Text, '#') {
			idx := strings.IndexRune(ch.Text, '#')
			before := strings.TrimSpace(ch.Text[:idx])
			after := strings.TrimSpace(ch.Text[idx+1:])
			mainKids := make([]*ommlNode, 0, i+1)
			mainKids = append(mainKids, mathNode.Children[:i]...)
			if before != "" {
				cp := *ch
				cp.Text = before
				mainKids = append(mainKids, &cp)
			}
			var numKids []*ommlNode
			if after != "" {
				cp := *ch
				cp.Text = after
				numKids = append(numKids, &cp)
			}
			numKids = append(numKids, mathNode.Children[i+1:]...)
			if len(numKids) > 0 {
				return &ommlNode{Kind: ommlKindMath, Children: mainKids}, &ommlNode{Kind: ommlKindMath, Children: numKids}
			}
		}
	}
	return mathNode, nil
}

// shiftOMMLElems 将场景元素切片中的所有矢量路径与文本整体平移(dx,dy)
// 入参: elems 待平移的场景元素切片, dx 横向平移量, dy 纵向平移量
// 返回: []SceneElement 平移后的场景元素切片
func shiftOMMLElems(elems []SceneElement, dx, dy float64) []SceneElement {
	if len(elems) == 0 || (dx == 0 && dy == 0) {
		return elems
	}
	m := gfxgo.Translate(dx, dy)
	out := make([]SceneElement, len(elems))
	for i, el := range elems {
		switch el.Kind {
		case SceneElementPath:
			if el.Path == nil {
				out[i] = el
				continue
			}
			cp := *el.Path
			cp.Path = cp.Path.Transform(m)
			out[i] = SceneElement{Kind: SceneElementPath, Path: &cp}
		case SceneElementText:
			if el.Text == nil {
				out[i] = el
				continue
			}
			ct := *el.Text
			ct.X += dx
			ct.Y += dy
			ct.Baseline += dy
			out[i] = SceneElement{Kind: SceneElementText, Text: &ct}
		default:
			out[i] = el
		}
	}
	return out
}

// layoutOMMLNode 递归执行OMML节点测量与相对坐标排版
// 入参: n 当前公式节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的公式盒子结果
func layoutOMMLNode(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	if n == nil {
		return ommlBoxLayout{}
	}
	switch n.Kind {
	case ommlKindMath, ommlKindArg:
		return layoutOMMLSequence(n.Children, ctx)
	case ommlKindMathPara:
		return layoutOMMLMathPara(n, ctx)
	case ommlKindRun:
		return layoutOMMLRun(n, ctx)
	case ommlKindFrac:
		return layoutOMMLFrac(n, ctx)
	case ommlKindRad:
		return layoutOMMLRad(n, ctx)
	case ommlKindSSup, ommlKindSSub, ommlKindSSubSup, ommlKindSPre:
		return layoutOMMLScripts(n, ctx)
	case ommlKindNary:
		return layoutOMMLNary(n, ctx)
	case ommlKindDelim:
		return layoutOMMLDelim(n, ctx)
	case ommlKindMatrix:
		return layoutOMMLMatrix(n, ctx)
	case ommlKindEqArr:
		return layoutOMMLEqArr(n, ctx)
	case ommlKindFunc:
		return layoutOMMLFunc(n, ctx)
	case ommlKindLimLow, ommlKindLimUpp:
		return layoutOMMLLim(n, ctx)
	case ommlKindAcc:
		return layoutOMMLAcc(n, ctx)
	case ommlKindBar:
		return layoutOMMLBar(n, ctx)
	case ommlKindGroupChr:
		return layoutOMMLGroupChr(n, ctx)
	case ommlKindBox:
		return layoutOMMLNode(n.Base, ctx)
	case ommlKindBorderBox:
		return layoutOMMLBorderBox(n, ctx)
	case ommlKindPhant:
		return layoutOMMLPhant(n, ctx)
	}
	return ommlBoxLayout{}
}

// layoutOMMLSequence 水平拼接一系列OMML子节点
// 入参: children 子公式节点切片, ctx 公式排版上下文
// 返回: ommlBoxLayout 拼接后的公式盒子结果
func layoutOMMLSequence(children []*ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	if len(children) == 0 {
		return ommlBoxLayout{}
	}
	var out ommlBoxLayout
	for _, ch := range children {
		b := layoutOMMLNode(ch, ctx)
		if len(b.Elems) > 0 {
			out.Elems = append(out.Elems, shiftOMMLElems(b.Elems, out.W, 0)...)
		}
		out.W += b.W
		if b.Asc > out.Asc {
			out.Asc = b.Asc
		}
		if b.Desc > out.Desc {
			out.Desc = b.Desc
		}
	}
	return out
}

// isOMMLMathItalicRune 判断码点在默认数学排版中是否自动使用数学斜体（拉丁字母与小写希腊字母）
// 入参: r 待判断的Unicode码点
// 返回: bool 是否应默认斜体显示
func isOMMLMathItalicRune(r rune) bool {
	if (r >= 'a' && r <= 'z') || (r >= 'A' && r <= 'Z') {
		return true
	}
	return r >= 0x03B1 && r <= 0x03C9
}

// isOMMLBinaryOpRune 判断码点是否为需要在两侧增加数学呼吸间距的二元关系或算术运算符
// 入参: r 待判断的Unicode码点
// 返回: bool 是否为二元运算符
func isOMMLBinaryOpRune(r rune) bool {
	switch r {
	case '+', '-', '\u2212', '=', '\u2260', '<', '>', '\u2264', '\u2265', '\u00D7', '\u00F7',
		'\u00B1', '\u2213', '\u2248', '\u2261', '\u2208', '\u2209', '\u2282', '\u2283',
		'\u2286', '\u2287', '\u222A', '\u2229', '\u2192', '\u21D2', '\u21D4', '\u221D':
		return true
	}
	return false
}

// mapOMMLMathScriptRune 按m:scr数学字体变体将ASCII字母或数字映射为Unicode数学字母数字符号
// 入参: r 原始ASCII码点, scr 数学字体变体名
// 返回: rune 映射后的Unicode码点
func mapOMMLMathScriptRune(r rune, scr string) rune {
	switch scr {
	case "double-struck":
		if ex, ok := ommlDoubleStruckExceptions[r]; ok {
			return ex
		}
		if r >= 'A' && r <= 'Z' {
			return 0x1D538 + (r - 'A')
		}
		if r >= 'a' && r <= 'z' {
			return 0x1D552 + (r - 'a')
		}
		if r >= '0' && r <= '9' {
			return 0x1D7D8 + (r - '0')
		}
	case "script":
		if ex, ok := ommlScriptExceptions[r]; ok {
			return ex
		}
		if r >= 'A' && r <= 'Z' {
			return 0x1D49C + (r - 'A')
		}
		if r >= 'a' && r <= 'z' {
			return 0x1D4B6 + (r - 'a')
		}
	case "fraktur":
		if ex, ok := ommlFrakturExceptions[r]; ok {
			return ex
		}
		if r >= 'A' && r <= 'Z' {
			return 0x1D504 + (r - 'A')
		}
		if r >= 'a' && r <= 'z' {
			return 0x1D51E + (r - 'a')
		}
	}
	return r
}

// layoutOMMLRun 将单个<m:r>数学文本片段按数学斜体、字体变体、嵌套字号缩减与运算符间距排版为SceneText序列
// 入参: n 数学文本片段节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的文本盒子结果
func layoutOMMLRun(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	text := n.Text
	if ctx.inAlign {
		text = strings.ReplaceAll(text, "&", "")
	}
	if text == "" {
		return ommlBoxLayout{}
	}
	rp := n.RunProps
	fSize := ctx.fontSize
	if rp.HasSize && rp.FontSize > 0 {
		sc := ctx.scale
		if sc <= 0 {
			sc = 1.0
		}
		fSize = math.Max(rp.FontSize*sc, ommlMinScriptSizePt)
	}
	col := ctx.color
	if rp.HasColor {
		col = rp.Color
	}
	fam := rp.FontFamily
	if fam == "" {
		fam = ommlDefaultFont
	}
	switch rp.Scr {
	case "sans-serif":
		fam = "Arial"
	case "monospace":
		fam = "Courier New"
	}
	explicitStyle := rp.Nor || ctx.forceNormal || rp.Sty != "" || rp.HasBold || rp.HasItalic || rp.Scr == "double-struck" || rp.Scr == "script" || rp.Scr == "fraktur" || rp.Scr == "monospace"
	bold := rp.Bold
	italic := rp.Italic
	switch rp.Sty {
	case "p":
		bold, italic = false, false
	case "b":
		bold, italic = true, false
	case "i":
		bold, italic = false, true
	case "bi":
		bold, italic = true, true
	}
	if rp.Nor || ctx.forceNormal || rp.Scr == "monospace" || rp.Scr == "double-struck" || rp.Scr == "fraktur" {
		italic = false
	}
	var out ommlBoxLayout
	emitChunk := func(chunk string, b, it bool) {
		if chunk == "" {
			return
		}
		st := buildSceneText(ctx.fonts, out.W, 0, fSize, fam, b, it, col, chunk)
		asc := st.Baseline - st.Y
		desc := st.Height - asc
		st.Y = -asc
		st.Baseline = 0
		out.Elems = append(out.Elems, SceneElement{Kind: SceneElementText, Text: st})
		out.W += st.Width
		if asc > out.Asc {
			out.Asc = asc
		}
		if desc > out.Desc {
			out.Desc = desc
		}
	}
	if rp.Scr == "double-struck" || rp.Scr == "script" || rp.Scr == "fraktur" {
		var mapped strings.Builder
		for _, r := range text {
			mapped.WriteRune(mapOMMLMathScriptRune(r, rp.Scr))
		}
		emitChunk(mapped.String(), bold, italic)
		return out
	}
	opPad := fSize * 0.14
	punctPad := fSize * 0.10
	var cur strings.Builder
	curIt := italic
	flush := func() {
		if cur.Len() > 0 {
			emitChunk(cur.String(), bold, curIt)
			cur.Reset()
		}
	}
	for _, r := range text {
		if isOMMLBinaryOpRune(r) && !rp.Nor && !ctx.forceNormal {
			flush()
			out.W += opPad
			emitChunk(string(r), bold, false)
			out.W += opPad
			continue
		}
		if (r == ',' || r == ';') && !rp.Nor && !ctx.forceNormal {
			flush()
			emitChunk(string(r), bold, false)
			out.W += punctPad
			continue
		}
		rIt := italic
		if !explicitStyle {
			rIt = isOMMLMathItalicRune(r)
		}
		if cur.Len() > 0 && rIt != curIt {
			flush()
		}
		curIt = rIt
		cur.WriteRune(r)
	}
	flush()
	return out
}

// ommlRuleThickness 返回给定字号下的数学分数线与装饰线标准线宽
// 入参: fontSize 当前字号(pt)
// 返回: float64 线宽(pt)
func ommlRuleThickness(fontSize float64) float64 {
	return math.Max(fontSize*ommlRuleThickRatio, ommlMinRuleThickPt)
}

// layoutOMMLFrac 排版<m:f>分数（bar横线/skw斜分式/lin行内/noBar无横线）
// 入参: n 分数节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的分数盒子结果
func layoutOMMLFrac(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	axis := ctx.fontSize * ommlAxisRatio
	thick := ommlRuleThickness(ctx.fontSize)
	if n.FracType == "skw" {
		sCtx := ommlSubCtx(ctx, 0.72)
		numS := layoutOMMLNode(n.Num, sCtx)
		denS := layoutOMMLNode(n.Den, sCtx)
		slashW := ctx.fontSize * 0.36
		topY := -(axis + numS.Desc + ctx.fontSize*0.08)
		botY := -(axis - denS.Asc - ctx.fontSize*0.08)
		totalW := numS.W + slashW + denS.W
		asc := math.Max(-topY+numS.Asc, ctx.fontSize*0.82)
		desc := math.Max(botY+denS.Desc, ctx.fontSize*0.22)
		var pb gfxgo.PathBuilder
		pb.MoveTo(gfxgo.Pt(numS.W+slashW*0.85, -asc*0.92))
		pb.LineTo(gfxgo.Pt(numS.W+slashW*0.15, desc*0.85))
		elems := make([]SceneElement, 0, len(numS.Elems)+len(denS.Elems)+1)
		elems = append(elems, shiftOMMLElems(numS.Elems, 0, topY)...)
		elems = append(elems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    pb.Build(),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(ctx.color), Width: thick, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
		elems = append(elems, shiftOMMLElems(denS.Elems, numS.W+slashW, botY)...)
		return ommlBoxLayout{W: totalW, Asc: asc, Desc: desc, Elems: elems}
	}
	subScale := 0.88
	if ctx.depth > 0 {
		subScale = 0.78
	}
	subCtx := ommlSubCtx(ctx, subScale)
	num := layoutOMMLNode(n.Num, subCtx)
	den := layoutOMMLNode(n.Den, subCtx)
	if n.FracType == "lin" {
		slash := layoutOMMLNode(&ommlNode{Kind: ommlKindRun, Text: "/", RunProps: ommlRunProps{Nor: true}}, ctx)
		return layoutOMMLBoxRow([]ommlBoxLayout{num, slash, den}, 0)
	}
	padX := ctx.fontSize * 0.14
	gap := math.Max(ctx.fontSize*0.13, 1.5)
	contentW := math.Max(num.W, den.W)
	totalW := contentW + padX*2
	numX := padX + (contentW-num.W)*0.5
	denX := padX + (contentW-den.W)*0.5
	numBaseY := -axis - thick*0.5 - gap - num.Desc
	denBaseY := -axis + thick*0.5 + gap + den.Asc
	elems := make([]SceneElement, 0, len(num.Elems)+len(den.Elems)+1)
	elems = append(elems, shiftOMMLElems(num.Elems, numX, numBaseY)...)
	elems = append(elems, shiftOMMLElems(den.Elems, denX, denBaseY)...)
	if n.FracType != "noBar" {
		var pb gfxgo.PathBuilder
		pb.AddRect(gfxgo.RectXYWH(padX*0.5, -axis-thick*0.5, totalW-padX, thick))
		elems = append(elems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(ctx.color), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
		})
	}
	asc := math.Max(-numBaseY+num.Asc, axis+gap)
	desc := math.Max(denBaseY+den.Desc, 0)
	return ommlBoxLayout{W: totalW, Asc: asc, Desc: desc, Elems: elems}
}

// layoutOMMLBoxRow 水平拼接多个已排版ommlBoxLayout
// 入参: boxes 待拼接的公式盒子切片, gap 相邻盒子间的水平间距
// 返回: ommlBoxLayout 拼接后的公式盒子结果
func layoutOMMLBoxRow(boxes []ommlBoxLayout, gap float64) ommlBoxLayout {
	var out ommlBoxLayout
	for i, b := range boxes {
		if i > 0 {
			out.W += gap
		}
		out.Elems = append(out.Elems, shiftOMMLElems(b.Elems, out.W, 0)...)
		out.W += b.W
		if b.Asc > out.Asc {
			out.Asc = b.Asc
		}
		if b.Desc > out.Desc {
			out.Desc = b.Desc
		}
	}
	return out
}

// layoutOMMLRad 排版<m:rad>矢量根号与可选次方根指数
// 入参: n 根号节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的根号盒子结果
func layoutOMMLRad(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	body := layoutOMMLNode(n.Base, ctx)
	if body.Asc < ctx.fontSize*0.72 {
		body.Asc = ctx.fontSize * 0.72
	}
	thick := ommlRuleThickness(ctx.fontSize)
	topGap := math.Max(ctx.fontSize*0.14, 1.4)
	rightPad := ctx.fontSize * 0.12
	radTopY := -(body.Asc + topGap)
	radBotY := body.Desc + ctx.fontSize*0.04
	radH := radBotY - radTopY
	hookW := math.Max(ctx.fontSize*0.62, math.Min(radH*0.42, ctx.fontSize*1.05))
	var degBox ommlBoxLayout
	hasDeg := !n.DegHide && n.Deg != nil && len(n.Deg.Children) > 0
	if hasDeg {
		dCtx := ommlSubCtx(ctx, 0.60)
		degBox = layoutOMMLNode(n.Deg, dCtx)
	}
	leftPad := 0.0
	if hasDeg && degBox.W > hookW*0.55 {
		leftPad = degBox.W - hookW*0.55 + ctx.fontSize*0.06
	}
	bodyX := leftPad + hookW + ctx.fontSize*0.08
	endX := bodyX + body.W + rightPad
	hookY := radTopY + radH*0.56
	var pb gfxgo.PathBuilder
	pb.MoveTo(gfxgo.Pt(leftPad+hookW*0.06, hookY+radH*0.04))
	pb.LineTo(gfxgo.Pt(leftPad+hookW*0.26, hookY-radH*0.04))
	pb.LineTo(gfxgo.Pt(leftPad+hookW*0.54, radBotY))
	pb.LineTo(gfxgo.Pt(leftPad+hookW*0.95, radTopY))
	pb.LineTo(gfxgo.Pt(endX, radTopY))
	elems := make([]SceneElement, 0, len(body.Elems)+len(degBox.Elems)+1)
	elems = append(elems, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:    pb.Build(),
			Stroke:  &SceneStroke{Paint: SolidScenePaint(ctx.color), Width: thick, Cap: gfxgo.CapRound, Join: gfxgo.JoinMiter, MiterLimit: 8},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		},
	})
	elems = append(elems, shiftOMMLElems(body.Elems, bodyX, 0)...)
	asc := -radTopY + thick*0.5
	if hasDeg {
		degX := leftPad + hookW*0.55 - degBox.W
		degBaseY := hookY - radH*0.14 - degBox.Desc
		elems = append(elems, shiftOMMLElems(degBox.Elems, degX, degBaseY)...)
		if -degBaseY+degBox.Asc > asc {
			asc = -degBaseY + degBox.Asc
		}
	}
	return ommlBoxLayout{W: endX, Asc: asc, Desc: math.Max(radBotY+thick*0.5, body.Desc), Elems: elems}
}

// layoutOMMLScripts 排版<m:sSup>/<m:sSub>/<m:sSubSup>/<m:sPre>上下标与前上下标
// 入参: n 上下标节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的上下标盒子结果
func layoutOMMLScripts(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	base := layoutOMMLNode(n.Base, ctx)
	sCtx := ommlSubCtx(ctx, ommlScriptScale)
	var sup, sub ommlBoxLayout
	hasSup := n.Sup != nil && len(n.Sup.Children) > 0
	hasSub := n.Sub != nil && len(n.Sub.Children) > 0
	if hasSup {
		sup = layoutOMMLNode(n.Sup, sCtx)
	}
	if hasSub {
		sub = layoutOMMLNode(n.Sub, sCtx)
	}
	supShift := math.Max(base.Asc-sCtx.fontSize*0.32, ctx.fontSize*0.42)
	subShift := math.Max(base.Desc+sCtx.fontSize*0.26, ctx.fontSize*0.24)
	if hasSup && hasSub {
		minGap := ctx.fontSize * 0.10
		supBot := -supShift + sup.Desc
		subTop := subShift - sub.Asc
		if subTop-supBot < minGap {
			adjust := (minGap - (subTop - supBot)) * 0.5
			supShift += adjust
			subShift += adjust
		}
	}
	gapX := ctx.fontSize * 0.05
	scriptW := math.Max(sup.W, sub.W)
	var elems []SceneElement
	asc := base.Asc
	desc := base.Desc
	if n.Kind == ommlKindSPre {
		if hasSup {
			elems = append(elems, shiftOMMLElems(sup.Elems, scriptW-sup.W, -supShift)...)
			if supShift+sup.Asc > asc {
				asc = supShift + sup.Asc
			}
		}
		if hasSub {
			elems = append(elems, shiftOMMLElems(sub.Elems, scriptW-sub.W, subShift)...)
			if subShift+sub.Desc > desc {
				desc = subShift + sub.Desc
			}
		}
		elems = append(elems, shiftOMMLElems(base.Elems, scriptW+gapX, 0)...)
		return ommlBoxLayout{W: scriptW + gapX + base.W, Asc: asc, Desc: desc, Elems: elems}
	}
	elems = append(elems, base.Elems...)
	sx := base.W + gapX
	if hasSup {
		elems = append(elems, shiftOMMLElems(sup.Elems, sx, -supShift)...)
		if supShift+sup.Asc > asc {
			asc = supShift + sup.Asc
		}
	}
	if hasSub {
		elems = append(elems, shiftOMMLElems(sub.Elems, sx, subShift)...)
		if subShift+sub.Desc > desc {
			desc = subShift + sub.Desc
		}
	}
	totalW := base.W
	if scriptW > 0 {
		totalW = sx + scriptW
	}
	return ommlBoxLayout{W: totalW, Asc: asc, Desc: desc, Elems: elems}
}

// layoutOMMLNary 排版<m:nary>积分/求和/连乘等大号运算符及上下限
// 入参: n N元运算符节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的运算符盒子结果
func layoutOMMLNary(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	opScale := 1.55
	if n.Chr == "\u222B" || n.Chr == "\u222C" || n.Chr == "\u222D" || n.Chr == "\u222E" {
		opScale = 1.75
	}
	opSize := ctx.fontSize * opScale
	st := buildSceneText(ctx.fonts, 0, 0, opSize, ommlDefaultFont, false, false, ctx.color, n.Chr)
	opAsc := st.Baseline - st.Y
	opDesc := st.Height - opAsc
	axis := ctx.fontSize * ommlAxisRatio
	opMid := (opAsc - opDesc) * 0.5
	opShiftY := opMid - axis
	st.Y = -opAsc + opShiftY
	st.Baseline = opShiftY
	opBox := ommlBoxLayout{
		W:     st.Width,
		Asc:   opAsc - opShiftY,
		Desc:  opDesc + opShiftY,
		Elems: []SceneElement{{Kind: SceneElementText, Text: st}},
	}
	limCtx := ommlSubCtx(ctx, 0.66)
	var sub, sup ommlBoxLayout
	hasSub := !n.SubHide && n.Sub != nil && len(n.Sub.Children) > 0
	hasSup := !n.SupHide && n.Sup != nil && len(n.Sup.Children) > 0
	if hasSub {
		sub = layoutOMMLNode(n.Sub, limCtx)
	}
	if hasSup {
		sup = layoutOMMLNode(n.Sup, limCtx)
	}
	body := layoutOMMLNode(n.Base, ctx)
	var head ommlBoxLayout
	if n.LimLoc == "undOvr" {
		colW := math.Max(opBox.W, math.Max(sub.W, sup.W))
		vGap := ctx.fontSize * 0.08
		head.W = colW
		head.Asc = opBox.Asc
		head.Desc = opBox.Desc
		head.Elems = append(head.Elems, shiftOMMLElems(opBox.Elems, (colW-opBox.W)*0.5, 0)...)
		if hasSup {
			sy := -(opBox.Asc + vGap + sup.Desc)
			head.Elems = append(head.Elems, shiftOMMLElems(sup.Elems, (colW-sup.W)*0.5, sy)...)
			head.Asc = -sy + sup.Asc
		}
		if hasSub {
			by := opBox.Desc + vGap + sub.Asc
			head.Elems = append(head.Elems, shiftOMMLElems(sub.Elems, (colW-sub.W)*0.5, by)...)
			head.Desc = by + sub.Desc
		}
	} else {
		head = opBox
		limW := math.Max(sub.W, sup.W)
		if limW > 0 {
			lx := opBox.W + ctx.fontSize*0.04
			if hasSup {
				sy := -(opBox.Asc - limCtx.fontSize*0.25)
				head.Elems = append(head.Elems, shiftOMMLElems(sup.Elems, lx, sy)...)
				if -sy+sup.Asc > head.Asc {
					head.Asc = -sy + sup.Asc
				}
			}
			if hasSub {
				by := opBox.Desc - limCtx.fontSize*0.15 + sub.Asc*0.5
				head.Elems = append(head.Elems, shiftOMMLElems(sub.Elems, lx, by)...)
				if by+sub.Desc > head.Desc {
					head.Desc = by + sub.Desc
				}
			}
			head.W = lx + limW
		}
	}
	if body.W == 0 && len(body.Elems) == 0 {
		return head
	}
	return layoutOMMLBoxRow([]ommlBoxLayout{head, body}, ctx.fontSize*0.14)
}

// buildOMMLDelimBox 构造自适应高度的矢量定界符（括号/方括号/花括号/竖线/尖括号/取整符号）
// 入参: fonts 字体目录, ch 定界符字符, topY 定界符顶部纵坐标, botY 定界符底部纵坐标, fontSize 基准字号(pt), color 线条颜色
// 返回: ommlBoxLayout 构造后的定界符盒子结果
func buildOMMLDelimBox(fonts *fontCatalog, ch string, topY, botY, fontSize float64, color gfxgo.Color) ommlBoxLayout {
	if ch == "" {
		return ommlBoxLayout{}
	}
	h := botY - topY
	if h < fontSize {
		h = fontSize
	}
	thick := math.Max(fontSize*0.06, 0.65)
	w := math.Max(fontSize*0.36, math.Min(h*0.18, fontSize*0.62))
	var pb gfxgo.PathBuilder
	midY := 0.5 * (topY + botY)
	switch ch {
	case "(":
		pb.MoveTo(gfxgo.Pt(w*0.85, topY))
		pb.CubicTo(gfxgo.Pt(w*0.12, topY+h*0.22), gfxgo.Pt(w*0.12, botY-h*0.22), gfxgo.Pt(w*0.85, botY))
	case ")":
		pb.MoveTo(gfxgo.Pt(w*0.15, topY))
		pb.CubicTo(gfxgo.Pt(w*0.88, topY+h*0.22), gfxgo.Pt(w*0.88, botY-h*0.22), gfxgo.Pt(w*0.15, botY))
	case "[":
		pb.MoveTo(gfxgo.Pt(w*0.85, topY))
		pb.LineTo(gfxgo.Pt(w*0.25, topY))
		pb.LineTo(gfxgo.Pt(w*0.25, botY))
		pb.LineTo(gfxgo.Pt(w*0.85, botY))
	case "]":
		pb.MoveTo(gfxgo.Pt(w*0.15, topY))
		pb.LineTo(gfxgo.Pt(w*0.75, topY))
		pb.LineTo(gfxgo.Pt(w*0.75, botY))
		pb.LineTo(gfxgo.Pt(w*0.15, botY))
	case "{":
		w = math.Max(w, fontSize*0.44)
		pb.MoveTo(gfxgo.Pt(w*0.85, topY))
		pb.CubicTo(gfxgo.Pt(w*0.42, topY), gfxgo.Pt(w*0.50, midY-h*0.04), gfxgo.Pt(w*0.12, midY))
		pb.CubicTo(gfxgo.Pt(w*0.50, midY+h*0.04), gfxgo.Pt(w*0.42, botY), gfxgo.Pt(w*0.85, botY))
	case "}":
		w = math.Max(w, fontSize*0.44)
		pb.MoveTo(gfxgo.Pt(w*0.15, topY))
		pb.CubicTo(gfxgo.Pt(w*0.58, topY), gfxgo.Pt(w*0.50, midY-h*0.04), gfxgo.Pt(w*0.88, midY))
		pb.CubicTo(gfxgo.Pt(w*0.50, midY+h*0.04), gfxgo.Pt(w*0.58, botY), gfxgo.Pt(w*0.15, botY))
	case "|":
		w = math.Max(fontSize*0.24, thick*3)
		pb.MoveTo(gfxgo.Pt(w*0.5, topY))
		pb.LineTo(gfxgo.Pt(w*0.5, botY))
	case "\u2016", "||":
		w = math.Max(fontSize*0.38, thick*5)
		pb.MoveTo(gfxgo.Pt(w*0.32, topY))
		pb.LineTo(gfxgo.Pt(w*0.32, botY))
		pb.MoveTo(gfxgo.Pt(w*0.68, topY))
		pb.LineTo(gfxgo.Pt(w*0.68, botY))
	case "\u27E8", "\u2329", "<":
		pb.MoveTo(gfxgo.Pt(w*0.85, topY))
		pb.LineTo(gfxgo.Pt(w*0.18, midY))
		pb.LineTo(gfxgo.Pt(w*0.85, botY))
	case "\u27E9", "\u232A", ">":
		pb.MoveTo(gfxgo.Pt(w*0.15, topY))
		pb.LineTo(gfxgo.Pt(w*0.82, midY))
		pb.LineTo(gfxgo.Pt(w*0.15, botY))
	case "\u2308":
		pb.MoveTo(gfxgo.Pt(w*0.85, topY))
		pb.LineTo(gfxgo.Pt(w*0.25, topY))
		pb.LineTo(gfxgo.Pt(w*0.25, botY))
	case "\u2309":
		pb.MoveTo(gfxgo.Pt(w*0.15, topY))
		pb.LineTo(gfxgo.Pt(w*0.75, topY))
		pb.LineTo(gfxgo.Pt(w*0.75, botY))
	case "\u230A":
		pb.MoveTo(gfxgo.Pt(w*0.25, topY))
		pb.LineTo(gfxgo.Pt(w*0.25, botY))
		pb.LineTo(gfxgo.Pt(w*0.85, botY))
	case "\u230B":
		pb.MoveTo(gfxgo.Pt(w*0.75, topY))
		pb.LineTo(gfxgo.Pt(w*0.75, botY))
		pb.LineTo(gfxgo.Pt(w*0.15, botY))
	default:
		st := buildSceneText(fonts, 0, 0, fontSize, ommlDefaultFont, false, false, color, ch)
		asc := st.Baseline - st.Y
		desc := st.Height - asc
		st.Y = -asc
		st.Baseline = 0
		return ommlBoxLayout{W: st.Width, Asc: asc, Desc: desc, Elems: []SceneElement{{Kind: SceneElementText, Text: st}}}
	}
	return ommlBoxLayout{
		W:    w,
		Asc:  math.Max(-topY, 0),
		Desc: math.Max(botY, 0),
		Elems: []SceneElement{{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    pb.Build(),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(color), Width: thick, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		}},
	}
}

// layoutOMMLDelim 排版<m:d>自适应定界符与多分隔项
// 入参: n 定界符节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的定界符盒子结果
func layoutOMMLDelim(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	items := make([]ommlBoxLayout, len(n.Children))
	maxAsc := ctx.fontSize * 0.72
	maxDesc := ctx.fontSize * 0.18
	for i, ch := range n.Children {
		items[i] = layoutOMMLNode(ch, ctx)
		if items[i].Asc > maxAsc {
			maxAsc = items[i].Asc
		}
		if items[i].Desc > maxDesc {
			maxDesc = items[i].Desc
		}
	}
	axis := ctx.fontSize * ommlAxisRatio
	halfH := math.Max(maxAsc-axis, maxDesc+axis) + ctx.fontSize*0.06
	if !n.Grow {
		halfH = ctx.fontSize * 0.56
	}
	topY := -axis - halfH
	botY := -axis + halfH
	var parts []ommlBoxLayout
	if n.BegChr != "" {
		parts = append(parts, buildOMMLDelimBox(ctx.fonts, n.BegChr, topY, botY, ctx.fontSize, ctx.color))
	}
	for i, item := range items {
		if i > 0 && n.SepChr != "" {
			parts = append(parts, buildOMMLDelimBox(ctx.fonts, n.SepChr, topY, botY, ctx.fontSize, ctx.color))
		}
		parts = append(parts, item)
	}
	if n.EndChr != "" {
		parts = append(parts, buildOMMLDelimBox(ctx.fonts, n.EndChr, topY, botY, ctx.fontSize, ctx.color))
	}
	return layoutOMMLBoxRow(parts, ctx.fontSize*0.06)
}

// layoutOMMLMatrix 排版<m:m>矩阵并自动对齐列宽与行基线
// 入参: n 矩阵节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的矩阵盒子结果
func layoutOMMLMatrix(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	nRows := len(n.Children)
	if nRows == 0 {
		return ommlBoxLayout{}
	}
	nCols := 0
	for _, row := range n.Children {
		if len(row.Children) > nCols {
			nCols = len(row.Children)
		}
	}
	if nCols == 0 {
		return ommlBoxLayout{}
	}
	grid := make([][]ommlBoxLayout, nRows)
	colW := make([]float64, nCols)
	rowAsc := make([]float64, nRows)
	rowDesc := make([]float64, nRows)
	minAsc := ctx.fontSize * 0.72
	minDesc := ctx.fontSize * 0.20
	for r, row := range n.Children {
		grid[r] = make([]ommlBoxLayout, nCols)
		rowAsc[r] = minAsc
		rowDesc[r] = minDesc
		for c := 0; c < len(row.Children); c++ {
			b := layoutOMMLNode(row.Children[c], ctx)
			grid[r][c] = b
			if b.W > colW[c] {
				colW[c] = b.W
			}
			if b.Asc > rowAsc[r] {
				rowAsc[r] = b.Asc
			}
			if b.Desc > rowDesc[r] {
				rowDesc[r] = b.Desc
			}
		}
	}
	colGap := n.ColSpace
	if colGap <= 0 {
		colGap = ctx.fontSize * 0.55
	}
	rowGap := n.RowSpace
	if rowGap <= 0 {
		rowGap = ctx.fontSize * 0.32
	}
	totalW := 0.0
	for c := 0; c < nCols; c++ {
		totalW += colW[c]
		if c+1 < nCols {
			totalW += colGap
		}
	}
	totalH := 0.0
	for r := 0; r < nRows; r++ {
		totalH += rowAsc[r] + rowDesc[r]
		if r+1 < nRows {
			totalH += rowGap
		}
	}
	axis := ctx.fontSize * ommlAxisRatio
	topY := -axis - totalH*0.5
	var elems []SceneElement
	curY := topY
	for r := 0; r < nRows; r++ {
		baseY := curY + rowAsc[r]
		curX := 0.0
		for c := 0; c < nCols; c++ {
			b := grid[r][c]
			align := "center"
			if c < len(n.ColAligns) && n.ColAligns[c] != "" {
				align = n.ColAligns[c]
			}
			dx := curX
			switch align {
			case "left":
				dx = curX
			case "right":
				dx = curX + colW[c] - b.W
			default:
				dx = curX + (colW[c]-b.W)*0.5
			}
			elems = append(elems, shiftOMMLElems(b.Elems, dx, baseY)...)
			curX += colW[c] + colGap
		}
		curY += rowAsc[r] + rowDesc[r] + rowGap
	}
	return ommlBoxLayout{
		W:     totalW,
		Asc:   math.Max(-topY, 0),
		Desc:  math.Max(topY+totalH, 0),
		Elems: elems,
	}
}

// splitOMMLRowByAmpersand 按对齐标记&将单行OMML子节点拆分为对齐列列表
// 入参: row 方程组单行公式节点
// 返回: [][]*ommlNode 按对齐列分组的二维子节点切片
func splitOMMLRowByAmpersand(row *ommlNode) [][]*ommlNode {
	if row == nil || len(row.Children) == 0 {
		return nil
	}
	cols := [][]*ommlNode{{}}
	for _, ch := range row.Children {
		if ch.Kind == ommlKindRun && strings.ContainsRune(ch.Text, '&') {
			parts := strings.Split(ch.Text, "&")
			for i, p := range parts {
				if i > 0 {
					cols = append(cols, nil)
				}
				if p != "" {
					cp := *ch
					cp.Text = p
					cols[len(cols)-1] = append(cols[len(cols)-1], &cp)
				}
			}
			continue
		}
		cols[len(cols)-1] = append(cols[len(cols)-1], ch)
	}
	return cols
}

// layoutOMMLEqArr 排版<m:eqArr>多行方程组并按&对齐点执行左右交替对齐
// 入参: n 方程组节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的方程组盒子结果
func layoutOMMLEqArr(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	nRows := len(n.Children)
	if nRows == 0 {
		return ommlBoxLayout{}
	}
	splitRows := make([][][]*ommlNode, nRows)
	maxCols := 1
	for i, row := range n.Children {
		splitRows[i] = splitOMMLRowByAmpersand(row)
		if len(splitRows[i]) > maxCols {
			maxCols = len(splitRows[i])
		}
	}
	grid := make([][]ommlBoxLayout, nRows)
	colW := make([]float64, maxCols)
	rowAsc := make([]float64, nRows)
	rowDesc := make([]float64, nRows)
	minAsc := ctx.fontSize * 0.72
	minDesc := ctx.fontSize * 0.20
	eqCtx := ctx
	eqCtx.inAlign = true
	for r := 0; r < nRows; r++ {
		grid[r] = make([]ommlBoxLayout, maxCols)
		rowAsc[r] = minAsc
		rowDesc[r] = minDesc
		for c := 0; c < len(splitRows[r]); c++ {
			b := layoutOMMLSequence(splitRows[r][c], eqCtx)
			grid[r][c] = b
			if b.W > colW[c] {
				colW[c] = b.W
			}
			if b.Asc > rowAsc[r] {
				rowAsc[r] = b.Asc
			}
			if b.Desc > rowDesc[r] {
				rowDesc[r] = b.Desc
			}
		}
	}
	rowGap := n.RowSpace
	if rowGap <= 0 {
		rowGap = ctx.fontSize * 0.35
	}
	totalW := 0.0
	for c := 0; c < maxCols; c++ {
		totalW += colW[c]
	}
	totalH := 0.0
	for r := 0; r < nRows; r++ {
		totalH += rowAsc[r] + rowDesc[r]
		if r+1 < nRows {
			totalH += rowGap
		}
	}
	axis := ctx.fontSize * ommlAxisRatio
	topY := -axis - totalH*0.5
	var elems []SceneElement
	curY := topY
	for r := 0; r < nRows; r++ {
		baseY := curY + rowAsc[r]
		curX := 0.0
		for c := 0; c < maxCols; c++ {
			b := grid[r][c]
			dx := curX
			if maxCols > 1 && c%2 == 0 {
				dx = curX + colW[c] - b.W
			}
			elems = append(elems, shiftOMMLElems(b.Elems, dx, baseY)...)
			curX += colW[c]
		}
		curY += rowAsc[r] + rowDesc[r] + rowGap
	}
	return ommlBoxLayout{W: totalW, Asc: math.Max(-topY, 0), Desc: math.Max(topY+totalH, 0), Elems: elems}
}

// layoutOMMLFunc 排版<m:func>正体函数名及后续参数
// 入参: n 数学函数节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的函数盒子结果
func layoutOMMLFunc(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	fnCtx := ctx
	fnCtx.forceNormal = true
	fn := layoutOMMLNode(n.FuncName, fnCtx)
	arg := layoutOMMLNode(n.Base, ctx)
	return layoutOMMLBoxRow([]ommlBoxLayout{fn, arg}, ctx.fontSize*0.15)
}

// layoutOMMLLim 排版<m:limLow>/<m:limUpp>上下限结构
// 入参: n 上下限节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的上下限盒子结果
func layoutOMMLLim(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	base := layoutOMMLNode(n.Base, ctx)
	limCtx := ommlSubCtx(ctx, 0.70)
	lim := layoutOMMLNode(n.Lim, limCtx)
	colW := math.Max(base.W, lim.W)
	vGap := ctx.fontSize * 0.08
	var elems []SceneElement
	elems = append(elems, shiftOMMLElems(base.Elems, (colW-base.W)*0.5, 0)...)
	asc, desc := base.Asc, base.Desc
	if n.Kind == ommlKindLimLow {
		by := base.Desc + vGap + lim.Asc
		elems = append(elems, shiftOMMLElems(lim.Elems, (colW-lim.W)*0.5, by)...)
		desc = by + lim.Desc
	} else {
		ty := -(base.Asc + vGap + lim.Desc)
		elems = append(elems, shiftOMMLElems(lim.Elems, (colW-lim.W)*0.5, ty)...)
		asc = -ty + lim.Asc
	}
	return ommlBoxLayout{W: colW, Asc: asc, Desc: desc, Elems: elems}
}

// layoutOMMLAcc 排版<m:acc>自适应宽度顶标矢量重音（帽/箭头/波浪/点/双点/横线）
// 入参: n 顶标重音节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的重音盒子结果
func layoutOMMLAcc(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	base := layoutOMMLNode(n.Base, ctx)
	w := math.Max(base.W, ctx.fontSize*0.42)
	dx := (w - base.W) * 0.5
	thick := ommlRuleThickness(ctx.fontSize)
	gap := ctx.fontSize * 0.12
	accH := ctx.fontSize * 0.22
	topY := -(base.Asc + gap + accH)
	botY := -(base.Asc + gap)
	x0 := w * 0.08
	x1 := w * 0.92
	xm := w * 0.5
	var elems []SceneElement
	elems = append(elems, shiftOMMLElems(base.Elems, dx, 0)...)
	var pb gfxgo.PathBuilder
	drawn := true
	switch n.Chr {
	case "^", "\u0302", "\u02C6":
		pb.MoveTo(gfxgo.Pt(x0, botY))
		pb.LineTo(gfxgo.Pt(xm, topY))
		pb.LineTo(gfxgo.Pt(x1, botY))
	case "\u030C", "\u02C7":
		pb.MoveTo(gfxgo.Pt(x0, topY))
		pb.LineTo(gfxgo.Pt(xm, botY))
		pb.LineTo(gfxgo.Pt(x1, topY))
	case "~", "\u0303", "\u02DC":
		ym := 0.5 * (topY + botY)
		pb.MoveTo(gfxgo.Pt(x0, ym))
		pb.CubicTo(gfxgo.Pt(x0+(x1-x0)*0.33, topY-accH*0.25), gfxgo.Pt(x0+(x1-x0)*0.67, botY+accH*0.25), gfxgo.Pt(x1, ym))
	case "\u20D7", "\u2192":
		ym := 0.5 * (topY + botY)
		ah := accH * 0.55
		pb.MoveTo(gfxgo.Pt(x0, ym))
		pb.LineTo(gfxgo.Pt(x1, ym))
		pb.MoveTo(gfxgo.Pt(x1-ah, ym-ah*0.75))
		pb.LineTo(gfxgo.Pt(x1, ym))
		pb.LineTo(gfxgo.Pt(x1-ah, ym+ah*0.75))
	case "\u20D6", "\u2190":
		ym := 0.5 * (topY + botY)
		ah := accH * 0.55
		pb.MoveTo(gfxgo.Pt(x0, ym))
		pb.LineTo(gfxgo.Pt(x1, ym))
		pb.MoveTo(gfxgo.Pt(x0+ah, ym-ah*0.75))
		pb.LineTo(gfxgo.Pt(x0, ym))
		pb.LineTo(gfxgo.Pt(x0+ah, ym+ah*0.75))
	case "\u20E1", "\u2194":
		ym := 0.5 * (topY + botY)
		ah := accH * 0.50
		pb.MoveTo(gfxgo.Pt(x0, ym))
		pb.LineTo(gfxgo.Pt(x1, ym))
		pb.MoveTo(gfxgo.Pt(x0+ah, ym-ah*0.75))
		pb.LineTo(gfxgo.Pt(x0, ym))
		pb.LineTo(gfxgo.Pt(x0+ah, ym+ah*0.75))
		pb.MoveTo(gfxgo.Pt(x1-ah, ym-ah*0.75))
		pb.LineTo(gfxgo.Pt(x1, ym))
		pb.LineTo(gfxgo.Pt(x1-ah, ym+ah*0.75))
	case "\u0304", "\u00AF", "\u203E":
		ym := 0.5 * (topY + botY)
		pb.MoveTo(gfxgo.Pt(x0, ym))
		pb.LineTo(gfxgo.Pt(x1, ym))
	case "\u0306", "\u02D8":
		pb.MoveTo(gfxgo.Pt(x0, topY))
		pb.QuadTo(gfxgo.Pt(xm, botY+accH*0.2), gfxgo.Pt(x1, topY))
	case "\u0307", "\u02D9":
		r := math.Max(thick*0.95, 0.9)
		pb.AddCircle(gfxgo.Pt(xm, 0.5*(topY+botY)), r)
		elems = append(elems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(ctx.color), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
		})
		return ommlBoxLayout{W: w, Asc: -topY + r, Desc: base.Desc, Elems: elems}
	case "\u0308", "\u00A8":
		r := math.Max(thick*0.9, 0.85)
		sep := math.Max(r*2.4, w*0.22)
		ym := 0.5 * (topY + botY)
		pb.AddCircle(gfxgo.Pt(xm-sep*0.5, ym), r)
		pb.AddCircle(gfxgo.Pt(xm+sep*0.5, ym), r)
		elems = append(elems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(ctx.color), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
		})
		return ommlBoxLayout{W: w, Asc: -topY + r, Desc: base.Desc, Elems: elems}
	default:
		drawn = false
	}
	if drawn {
		elems = append(elems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    pb.Build(),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(ctx.color), Width: thick, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
		return ommlBoxLayout{W: w, Asc: -topY + thick*0.5, Desc: base.Desc, Elems: elems}
	}
	st := buildSceneText(ctx.fonts, 0, 0, ctx.fontSize*0.8, ommlDefaultFont, false, false, ctx.color, n.Chr)
	st.X = (w - st.Width) * 0.5
	st.Y = topY
	st.Baseline = botY
	elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
	return ommlBoxLayout{W: w, Asc: -topY, Desc: base.Desc, Elems: elems}
}

// layoutOMMLBar 排版<m:bar>上横线或下横线
// 入参: n 横线修饰节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的横线盒子结果
func layoutOMMLBar(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	base := layoutOMMLNode(n.Base, ctx)
	thick := ommlRuleThickness(ctx.fontSize)
	gap := math.Max(ctx.fontSize*0.12, 1.2)
	var pb gfxgo.PathBuilder
	asc, desc := base.Asc, base.Desc
	if n.Pos == "bot" {
		y := base.Desc + gap
		pb.AddRect(gfxgo.RectXYWH(0, y, base.W, thick))
		desc = y + thick
	} else {
		y := -(base.Asc + gap + thick)
		pb.AddRect(gfxgo.RectXYWH(0, y, base.W, thick))
		asc = -y
	}
	elems := make([]SceneElement, 0, len(base.Elems)+1)
	elems = append(elems, base.Elems...)
	elems = append(elems, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{Path: pb.Build(), Fill: SolidScenePaint(ctx.color), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
	})
	return ommlBoxLayout{W: base.W, Asc: asc, Desc: desc, Elems: elems}
}

// layoutOMMLGroupChr 排版<m:groupChr>水平上下大括号
// 入参: n 水平大括号节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的大括号盒子结果
func layoutOMMLGroupChr(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	base := layoutOMMLNode(n.Base, ctx)
	w := math.Max(base.W, ctx.fontSize*0.6)
	thick := ommlRuleThickness(ctx.fontSize)
	gap := ctx.fontSize * 0.10
	braceH := ctx.fontSize * 0.30
	var pb gfxgo.PathBuilder
	asc, desc := base.Asc, base.Desc
	isTop := n.Pos == "top" || n.Chr == "\u23DE"
	if isTop {
		yBot := -(base.Asc + gap)
		yTop := yBot - braceH
		xm := w * 0.5
		pb.MoveTo(gfxgo.Pt(0, yBot))
		pb.CubicTo(gfxgo.Pt(0, yTop+braceH*0.4), gfxgo.Pt(xm-w*0.04, yBot-braceH*0.3), gfxgo.Pt(xm, yTop))
		pb.CubicTo(gfxgo.Pt(xm+w*0.04, yBot-braceH*0.3), gfxgo.Pt(w, yTop+braceH*0.4), gfxgo.Pt(w, yBot))
		asc = -yTop + thick*0.5
	} else {
		yTop := base.Desc + gap
		yBot := yTop + braceH
		xm := w * 0.5
		pb.MoveTo(gfxgo.Pt(0, yTop))
		pb.CubicTo(gfxgo.Pt(0, yBot-braceH*0.4), gfxgo.Pt(xm-w*0.04, yTop+braceH*0.3), gfxgo.Pt(xm, yBot))
		pb.CubicTo(gfxgo.Pt(xm+w*0.04, yTop+braceH*0.3), gfxgo.Pt(w, yBot-braceH*0.4), gfxgo.Pt(w, yTop))
		desc = yBot + thick*0.5
	}
	elems := make([]SceneElement, 0, len(base.Elems)+1)
	elems = append(elems, shiftOMMLElems(base.Elems, (w-base.W)*0.5, 0)...)
	elems = append(elems, SceneElement{
		Kind: SceneElementPath,
		Path: &ScenePath{
			Path:    pb.Build(),
			Stroke:  &SceneStroke{Paint: SolidScenePaint(ctx.color), Width: thick, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		},
	})
	return ommlBoxLayout{W: w, Asc: asc, Desc: desc, Elems: elems}
}

// layoutOMMLBorderBox 排版<m:borderBox>带独立显隐边及水平/垂直/斜向删除线的数学框
// 入参: n 边框数学框节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的边框盒子结果
func layoutOMMLBorderBox(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	base := layoutOMMLNode(n.Base, ctx)
	padX := ctx.fontSize * 0.16
	padY := ctx.fontSize * 0.14
	thick := ommlRuleThickness(ctx.fontSize)
	x0, x1 := 0.0, base.W+padX*2
	y0, y1 := -(base.Asc + padY), base.Desc+padY
	var pb gfxgo.PathBuilder
	if !n.HideTop {
		pb.MoveTo(gfxgo.Pt(x0, y0))
		pb.LineTo(gfxgo.Pt(x1, y0))
	}
	if !n.HideBot {
		pb.MoveTo(gfxgo.Pt(x0, y1))
		pb.LineTo(gfxgo.Pt(x1, y1))
	}
	if !n.HideLeft {
		pb.MoveTo(gfxgo.Pt(x0, y0))
		pb.LineTo(gfxgo.Pt(x0, y1))
	}
	if !n.HideRight {
		pb.MoveTo(gfxgo.Pt(x1, y0))
		pb.LineTo(gfxgo.Pt(x1, y1))
	}
	if n.StrikeH {
		ym := 0.5 * (y0 + y1)
		pb.MoveTo(gfxgo.Pt(x0, ym))
		pb.LineTo(gfxgo.Pt(x1, ym))
	}
	if n.StrikeV {
		xm := 0.5 * (x0 + x1)
		pb.MoveTo(gfxgo.Pt(xm, y0))
		pb.LineTo(gfxgo.Pt(xm, y1))
	}
	if n.StrikeBLTR {
		pb.MoveTo(gfxgo.Pt(x0, y1))
		pb.LineTo(gfxgo.Pt(x1, y0))
	}
	if n.StrikeTLBR {
		pb.MoveTo(gfxgo.Pt(x0, y0))
		pb.LineTo(gfxgo.Pt(x1, y1))
	}
	elems := make([]SceneElement, 0, len(base.Elems)+1)
	elems = append(elems, shiftOMMLElems(base.Elems, padX, 0)...)
	if p := pb.Build(); !p.Empty() {
		elems = append(elems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    p,
				Stroke:  &SceneStroke{Paint: SolidScenePaint(ctx.color), Width: thick, Cap: gfxgo.CapSquare, Join: gfxgo.JoinMiter, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
	}
	return ommlBoxLayout{W: x1, Asc: -y0 + thick*0.5, Desc: y1 + thick*0.5, Elems: elems}
}

// layoutOMMLPhant 排版<m:phant>隐形或归零占位框
// 入参: n 隐形占位节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的占位盒子结果
func layoutOMMLPhant(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	base := layoutOMMLNode(n.Base, ctx)
	if !n.Show {
		base.Elems = nil
	}
	if n.ZeroWid {
		base.W = 0
	}
	if n.ZeroAsc {
		base.Asc = 0
	}
	if n.ZeroDesc {
		base.Desc = 0
	}
	return base
}

// resolvedNode 无副作用解析并返回当前MathFormula对应的语法树根节点
// 返回: *ommlNode 解析后的公式根节点
func (m *MathFormula) resolvedNode() *ommlNode {
	if m == nil {
		return nil
	}
	if len(m.RawXML) > 0 {
		if m.node != nil && bytes.Equal(m.RawXML, m.parsedRaw) {
			return m.node
		}
		if n := parseOMMLBytes(m.RawXML); n != nil {
			return n
		}
		if m.node != nil && len(m.parsedRaw) == 0 {
			return m.node
		}
		return nil
	}
	if m.node != nil && len(m.parsedRaw) == 0 {
		return m.node
	}
	return nil
}

// PlainText 提取当前数学公式的可读纯数学文本表示
// 返回: string 格式化后的纯数学文本
func (m *MathFormula) PlainText() string {
	if m == nil {
		return ""
	}
	return ommlExtractPlainText(m.resolvedNode())
}

// MarshalXMLBytes 将当前数学公式模型序列化为标准OMML XML字节切片
// 返回: []byte 标准OMML XML字节切片, error 参数或模型无效错误
func (m *MathFormula) MarshalXMLBytes() ([]byte, error) {
	if m == nil {
		return nil, ErrNilArgument
	}
	if n := m.resolvedNode(); n != nil {
		return marshalOMMLNode(n), nil
	}
	if len(m.RawXML) > 0 {
		return bytes.Clone(m.RawXML), nil
	}
	return nil, fmt.Errorf("%w: empty math formula", ErrUnsupportedFormat)
}

// skipSpaces 跳过数学表达式中的ASCII空白字符
func (p *ommlTextParser) skipSpaces() {
	for p.pos < len(p.s) && (p.s[p.pos] == ' ' || p.s[p.pos] == '\t' || p.s[p.pos] == '\r' || p.s[p.pos] == '\n') {
		p.pos++
	}
}

// peekRune 预读当前位置的Unicode码点及其字节宽度
// 返回: rune 当前码点, int 字节宽度
func (p *ommlTextParser) peekRune() (rune, int) {
	if p.pos >= len(p.s) {
		return 0, 0
	}
	return utf8.DecodeRuneInString(p.s[p.pos:])
}

// parseSeq 解析表达式序列直至遇到指定结束定界符或字符串结尾
// 入参: stop 停止字符(0表示解析至结尾)
// 返回: []*ommlNode 解析生成的节点切片
func (p *ommlTextParser) parseSeq(stop byte) []*ommlNode {
	if p.depth >= ommlMaxParseDepth {
		p.pos = len(p.s)
		return nil
	}
	p.depth++
	defer func() { p.depth-- }()
	var out []*ommlNode
	for {
		p.skipSpaces()
		if p.pos >= len(p.s) {
			break
		}
		if stop != 0 && p.s[p.pos] == stop {
			p.pos++
			break
		}
		if stop == 0 && strings.HasPrefix(p.s[p.pos:], `\right`) {
			break
		}
		term := p.parseFracOrScript()
		if term != nil {
			out = append(out, term)
		} else if p.pos < len(p.s) {
			r, sz := p.peekRune()
			p.pos += sz
			out = append(out, &ommlNode{Kind: ommlKindRun, Text: string(r)})
		}
	}
	return out
}

// parseFracOrScript 解析带中缀分数(a/b)与上下标绑定(^/_)的项
// 返回: *ommlNode 解析生成的语法树节点
func (p *ommlTextParser) parseFracOrScript() *ommlNode {
	left := p.parseScripted()
	if left == nil {
		return nil
	}
	for {
		save := p.pos
		p.skipSpaces()
		if p.pos < len(p.s) && p.s[p.pos] == '/' {
			p.pos++
			right := p.parseScripted()
			if right != nil {
				left = &ommlNode{
					Kind:     ommlKindFrac,
					FracType: "bar",
					Num:      ommlStripOuterDelim(left),
					Den:      ommlStripOuterDelim(right),
				}
				continue
			}
		}
		p.pos = save
		break
	}
	return left
}

// parseScripted 解析单个原子及其紧随的上标(^)和下标(_)修饰
// 返回: *ommlNode 解析生成的语法树节点
func (p *ommlTextParser) parseScripted() *ommlNode {
	base := p.parseAtom()
	if base == nil {
		return nil
	}
	if base.Kind == ommlKindNary {
		return base
	}
	var sub, sup *ommlNode
	for {
		save := p.pos
		p.skipSpaces()
		if p.pos >= len(p.s) {
			p.pos = save
			break
		}
		ch := p.s[p.pos]
		if ch == '_' && sub == nil {
			p.pos++
			sub = p.parseGroupOrAtom()
			continue
		}
		if ch == '^' && sup == nil {
			p.pos++
			sup = p.parseGroupOrAtom()
			continue
		}
		p.pos = save
		break
	}
	if sub != nil && sup != nil {
		return &ommlNode{Kind: ommlKindSSubSup, Base: ommlWrapArg(base), Sub: ommlWrapArg(sub), Sup: ommlWrapArg(sup)}
	}
	if sup != nil {
		return &ommlNode{Kind: ommlKindSSup, Base: ommlWrapArg(base), Sup: ommlWrapArg(sup)}
	}
	if sub != nil {
		if base.Kind == ommlKindRun && base.Text == "lim" {
			return &ommlNode{Kind: ommlKindLimLow, Base: ommlWrapArg(base), Lim: ommlWrapArg(sub)}
		}
		return &ommlNode{Kind: ommlKindSSub, Base: ommlWrapArg(base), Sub: ommlWrapArg(sub)}
	}
	return base
}

// parseGroupOrAtom 解析{...}分组参数或单个基础原子
// 返回: *ommlNode 解析生成的参数容器或原子节点
func (p *ommlTextParser) parseGroupOrAtom() *ommlNode {
	p.skipSpaces()
	if p.pos >= len(p.s) {
		return ommlWrapArg()
	}
	if p.s[p.pos] == '{' {
		p.pos++
		return ommlWrapArg(p.parseSeq('}')...)
	}
	return ommlWrapArg(p.parseAtom())
}

// parseAtom 解析单个基础原子（命令宏、定界符、根号、大型运算符、函数、数字、变量或符号）
// 返回: *ommlNode 解析生成的原子节点
func (p *ommlTextParser) parseAtom() *ommlNode {
	if p.depth >= ommlMaxParseDepth {
		p.pos = len(p.s)
		return nil
	}
	p.depth++
	defer func() { p.depth-- }()
	p.skipSpaces()
	if p.pos >= len(p.s) {
		return nil
	}
	ch := p.s[p.pos]
	if ch == '\\' {
		return p.parseCommand()
	}
	if ch == '{' {
		p.pos++
		return ommlWrapArg(p.parseSeq('}')...)
	}
	if ch == '(' || ch == '[' {
		closeCh := byte(')')
		endStr := ")"
		begStr := "("
		if ch == '[' {
			closeCh = ']'
			begStr = "["
			endStr = "]"
		}
		p.pos++
		inner := p.parseSeq(closeCh)
		return &ommlNode{
			Kind:      ommlKindDelim,
			BegChr:    begStr,
			HasBegChr: true,
			EndChr:    endStr,
			HasEndChr: true,
			SepChr:    "|",
			Grow:      true,
			Children:  []*ommlNode{ommlWrapArg(inner...)},
		}
	}
	r, sz := p.peekRune()
	if r == '\u221A' {
		p.pos += sz
		p.skipSpaces()
		var inner *ommlNode
		if p.pos < len(p.s) && p.s[p.pos] == '(' {
			inner = ommlStripOuterDelim(p.parseAtom())
		} else {
			inner = p.parseGroupOrAtom()
		}
		return &ommlNode{Kind: ommlKindRad, DegHide: true, Base: inner}
	}
	if r == '\u2211' || r == '\u220F' || r == '\u222B' || r == '\u222E' {
		p.pos += sz
		return p.parseNaryTail(string(r))
	}
	if unicode.IsDigit(r) {
		start := p.pos
		for p.pos < len(p.s) {
			nr, nsz := p.peekRune()
			if unicode.IsDigit(nr) || nr == '.' {
				p.pos += nsz
			} else {
				break
			}
		}
		return &ommlNode{Kind: ommlKindRun, Text: p.s[start:p.pos]}
	}
	if unicode.IsLetter(r) {
		start := p.pos
		for p.pos < len(p.s) {
			nr, nsz := p.peekRune()
			if unicode.IsLetter(nr) {
				p.pos += nsz
			} else {
				break
			}
		}
		word := p.s[start:p.pos]
		if word == "sqrt" {
			p.skipSpaces()
			if p.pos < len(p.s) && p.s[p.pos] == '(' {
				return &ommlNode{Kind: ommlKindRad, DegHide: true, Base: ommlStripOuterDelim(p.parseAtom())}
			}
			return &ommlNode{Kind: ommlKindRad, DegHide: true, Base: p.parseGroupOrAtom()}
		}
		if ommlKnownFuncs[word] {
			fnRun := &ommlNode{Kind: ommlKindRun, Text: word, RunProps: ommlRunProps{Sty: "p"}}
			if word == "lim" {
				return fnRun
			}
			save := p.pos
			p.skipSpaces()
			if p.pos < len(p.s) {
				nr, _ := p.peekRune()
				if nr == '(' || nr == '{' || nr == '\\' || unicode.IsLetter(nr) || unicode.IsDigit(nr) {
					arg := p.parseScripted()
					if arg != nil {
						return &ommlNode{Kind: ommlKindFunc, FuncName: ommlWrapArg(fnRun), Base: ommlWrapArg(arg)}
					}
				}
			}
			p.pos = save
			return fnRun
		}
		if sym, ok := ommlTextSymbols[word]; ok {
			return &ommlNode{Kind: ommlKindRun, Text: sym}
		}
		return &ommlNode{Kind: ommlKindRun, Text: word}
	}
	p.pos += sz
	if r == '<' && p.pos < len(p.s) && p.s[p.pos] == '=' {
		p.pos++
		return &ommlNode{Kind: ommlKindRun, Text: "\u2264"}
	}
	if r == '>' && p.pos < len(p.s) && p.s[p.pos] == '=' {
		p.pos++
		return &ommlNode{Kind: ommlKindRun, Text: "\u2265"}
	}
	if r == '!' && p.pos < len(p.s) && p.s[p.pos] == '=' {
		p.pos++
		return &ommlNode{Kind: ommlKindRun, Text: "\u2260"}
	}
	if r == '-' && p.pos < len(p.s) && p.s[p.pos] == '>' {
		p.pos++
		return &ommlNode{Kind: ommlKindRun, Text: "\u2192"}
	}
	if r == '+' && p.pos < len(p.s) && p.s[p.pos] == '-' {
		p.pos++
		return &ommlNode{Kind: ommlKindRun, Text: "\u00B1"}
	}
	if r == '-' {
		return &ommlNode{Kind: ommlKindRun, Text: "\u2212"}
	}
	return &ommlNode{Kind: ommlKindRun, Text: string(r)}
}

// parseCommand 解析反斜杠引导的LaTeX风格数学命令宏
// 返回: *ommlNode 解析生成的OMML节点
func (p *ommlTextParser) parseCommand() *ommlNode {
	p.pos++
	if p.pos >= len(p.s) {
		return &ommlNode{Kind: ommlKindRun, Text: `\`}
	}
	r, sz := p.peekRune()
	if !unicode.IsLetter(r) {
		p.pos += sz
		if r == '{' || r == '}' || r == '|' {
			return &ommlNode{Kind: ommlKindRun, Text: string(r)}
		}
		if r == ',' || r == ';' || r == ' ' {
			return &ommlNode{Kind: ommlKindRun, Text: " "}
		}
		return &ommlNode{Kind: ommlKindRun, Text: string(r)}
	}
	start := p.pos
	for p.pos < len(p.s) {
		nr, nsz := p.peekRune()
		if unicode.IsLetter(nr) {
			p.pos += nsz
		} else {
			break
		}
	}
	cmd := p.s[start:p.pos]
	switch cmd {
	case "frac", "dfrac", "tfrac":
		num := p.parseGroupOrAtom()
		den := p.parseGroupOrAtom()
		return &ommlNode{Kind: ommlKindFrac, FracType: "bar", Num: num, Den: den}
	case "sqrt":
		p.skipSpaces()
		var deg *ommlNode
		degHide := true
		if p.pos < len(p.s) && p.s[p.pos] == '[' {
			p.pos++
			deg = ommlWrapArg(p.parseSeq(']')...)
			degHide = false
		}
		base := p.parseGroupOrAtom()
		return &ommlNode{Kind: ommlKindRad, DegHide: degHide, Deg: deg, Base: base}
	case "overline":
		return &ommlNode{Kind: ommlKindBar, Pos: "top", Base: p.parseGroupOrAtom()}
	case "underline":
		return &ommlNode{Kind: ommlKindBar, Pos: "bot", Base: p.parseGroupOrAtom()}
	case "left":
		p.skipSpaces()
		beg := "("
		if p.pos < len(p.s) {
			if p.s[p.pos] == '\\' && p.pos+1 < len(p.s) {
				beg = string(p.s[p.pos+1])
				p.pos += 2
			} else if p.s[p.pos] == '.' {
				beg = ""
				p.pos++
			} else {
				dr, dsz := p.peekRune()
				beg = string(dr)
				p.pos += dsz
			}
		}
		inner := p.parseSeq(0)
		end := ")"
		if strings.HasPrefix(p.s[p.pos:], `\right`) {
			p.pos += len(`\right`)
			p.skipSpaces()
			if p.pos < len(p.s) {
				if p.s[p.pos] == '\\' && p.pos+1 < len(p.s) {
					end = string(p.s[p.pos+1])
					p.pos += 2
				} else if p.s[p.pos] == '.' {
					end = ""
					p.pos++
				} else {
					dr, dsz := p.peekRune()
					end = string(dr)
					p.pos += dsz
				}
			}
		}
		return &ommlNode{
			Kind:      ommlKindDelim,
			BegChr:    beg,
			HasBegChr: true,
			EndChr:    end,
			HasEndChr: true,
			SepChr:    "|",
			Grow:      true,
			Children:  []*ommlNode{ommlWrapArg(inner...)},
		}
	case "text", "mathrm":
		arg := p.parseGroupOrAtom()
		return &ommlNode{Kind: ommlKindRun, Text: ommlExtractPlainText(arg), RunProps: ommlRunProps{Nor: true, Sty: "p"}}
	}
	if op, ok := ommlNaryMacros[cmd]; ok {
		return p.parseNaryTail(op)
	}
	if acc, ok := ommlAccentMacros[cmd]; ok {
		return &ommlNode{Kind: ommlKindAcc, Chr: acc, Base: p.parseGroupOrAtom()}
	}
	if ommlKnownFuncs[cmd] {
		fnRun := &ommlNode{Kind: ommlKindRun, Text: cmd, RunProps: ommlRunProps{Sty: "p"}}
		if cmd == "lim" {
			return fnRun
		}
		save := p.pos
		p.skipSpaces()
		if p.pos < len(p.s) {
			nr, _ := p.peekRune()
			if nr == '(' || nr == '{' || nr == '\\' || unicode.IsLetter(nr) || unicode.IsDigit(nr) {
				arg := p.parseScripted()
				if arg != nil {
					return &ommlNode{Kind: ommlKindFunc, FuncName: ommlWrapArg(fnRun), Base: ommlWrapArg(arg)}
				}
			}
		}
		p.pos = save
		return fnRun
	}
	if sym, ok := ommlTextSymbols[cmd]; ok {
		return &ommlNode{Kind: ommlKindRun, Text: sym}
	}
	return &ommlNode{Kind: ommlKindRun, Text: cmd}
}

// parseNaryTail 解析N元运算符的上下限与被积/求和体
// 入参: op 运算符Unicode字符
// 返回: *ommlNode 构造完成的ommlKindNary节点
func (p *ommlTextParser) parseNaryTail(op string) *ommlNode {
	if p.depth >= ommlMaxParseDepth {
		p.pos = len(p.s)
		return nil
	}
	p.depth++
	defer func() { p.depth-- }()
	var sub, sup *ommlNode
	for {
		save := p.pos
		p.skipSpaces()
		if p.pos >= len(p.s) {
			p.pos = save
			break
		}
		if p.s[p.pos] == '_' && sub == nil {
			p.pos++
			sub = p.parseGroupOrAtom()
			continue
		}
		if p.s[p.pos] == '^' && sup == nil {
			p.pos++
			sup = p.parseGroupOrAtom()
			continue
		}
		p.pos = save
		break
	}
	limLoc := "undOvr"
	if op == "\u222B" || op == "\u222C" || op == "\u222D" || op == "\u222E" {
		limLoc = "subSup"
	}
	body := p.parseFracOrScript()
	return &ommlNode{
		Kind:    ommlKindNary,
		Chr:     op,
		LimLoc:  limLoc,
		Grow:    true,
		HasGrow: true,
		SubHide: sub == nil,
		SupHide: sup == nil,
		Sub:     sub,
		Sup:     sup,
		Base:    ommlWrapArg(body),
	}
}
