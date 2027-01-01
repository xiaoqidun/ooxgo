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
	"math"
	"strconv"
	"strings"
	"unicode"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
	basefont "github.com/xiaoqidun/ooxgo/internal/base/font"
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
	ommlKindAlign
)

// OMML公开结构化AST节点类型枚举
const (
	// OMMLNodeText 表示数学文本或符号片段节点
	OMMLNodeText OMMLNodeKind = "text"
	// OMMLNodeFrac 表示分式节点
	OMMLNodeFrac OMMLNodeKind = "frac"
	// OMMLNodeRad 表示根式节点
	OMMLNodeRad OMMLNodeKind = "rad"
	// OMMLNodeSub 表示下标节点
	OMMLNodeSub OMMLNodeKind = "sub"
	// OMMLNodeSup 表示上标节点
	OMMLNodeSup OMMLNodeKind = "sup"
	// OMMLNodeSubSup 表示上下标节点
	OMMLNodeSubSup OMMLNodeKind = "subSup"
	// OMMLNodePre 表示前后标中的前上下标节点
	OMMLNodePre OMMLNodeKind = "pre"
	// OMMLNodeNary 表示求和与积分等大型算子节点
	OMMLNodeNary OMMLNodeKind = "nary"
	// OMMLNodeDelim 表示括号与竖线等定界符节点
	OMMLNodeDelim OMMLNodeKind = "delim"
	// OMMLNodeMatrix 表示矩阵节点
	OMMLNodeMatrix OMMLNodeKind = "matrix"
	// OMMLNodeMatrixRow 表示矩阵行节点
	OMMLNodeMatrixRow OMMLNodeKind = "matrixRow"
	// OMMLNodeBar 表示上划线或下划线节点
	OMMLNodeBar OMMLNodeKind = "bar"
	// OMMLNodeAccent 表示重音符号节点
	OMMLNodeAccent OMMLNodeKind = "accent"
	// OMMLNodeBox 表示公式组合盒子节点
	OMMLNodeBox OMMLNodeKind = "box"
	// OMMLNodeBorderBox 表示带边框与删除线盒子节点
	OMMLNodeBorderBox OMMLNodeKind = "borderBox"
	// OMMLNodeGroupChar 表示上下花括号等组字符节点
	OMMLNodeGroupChar OMMLNodeKind = "groupChar"
	// OMMLNodeFunc 表示函数应用节点
	OMMLNodeFunc OMMLNodeKind = "func"
	// OMMLNodeLimLow 表示下极限节点
	OMMLNodeLimLow OMMLNodeKind = "limLow"
	// OMMLNodeLimUpp 表示上极限节点
	OMMLNodeLimUpp OMMLNodeKind = "limUpp"
	// OMMLNodeEqArr 表示方程组对齐节点
	OMMLNodeEqArr OMMLNodeKind = "eqArr"
	// OMMLNodePhant 表示占位幻影节点
	OMMLNodePhant OMMLNodeKind = "phant"
	// OMMLNodeBreak 表示公式手动换行节点
	OMMLNodeBreak OMMLNodeKind = "break"
	// OMMLNodeAlign 表示公式对齐锚点节点
	OMMLNodeAlign OMMLNodeKind = "align"
)

// OMML数学排版默认字体与几何比例常量
const (
	ommlNSMath          = "http://schemas.openxmlformats.org/officeDocument/2006/math"
	ommlNSWord          = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
	ommlDefaultFont     = "Cambria Math"
	ommlDefaultSizePt   = 12.0
	ommlMinFontSizePt   = 0.5
	ommlMinScriptSizePt = 4.5
	ommlScriptScale     = 0.72
	ommlAxisRatio       = 0.28
	ommlRuleThickRatio  = 0.055
	ommlMinRuleThickPt  = 0.55
	ommlMaxParseDepth   = 512
	ommlMaxSpacingPt    = 1e6
	ommlMaxFontSizePt   = 4096.0
	ommlMinScale        = 0.05
	ommlMaxScale        = 64.0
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
	"int": "\u222B", "iint": "\u222C", "iiint": "\u222D", "iiiint": "\u2A0C",
	"oint": "\u222E", "oiint": "\u222F", "oiiint": "\u2230",
	"bigcup": "\u22C3", "bigcap": "\u22C2",
}

// OMMLNodeKind 表示公开结构化OMML数学公式AST节点类型
type OMMLNodeKind string

// OMMLNode 表示用于结构化构造标准OMML数学公式的公开AST节点
type OMMLNode struct {
	Kind        OMMLNodeKind
	Text        string
	Operator    string
	BeginChar   string
	EndChar     string
	SepChar     string
	BarType     string
	Sub         *OMMLNode
	Sup         *OMMLNode
	Num         *OMMLNode
	Den         *OMMLNode
	Deg         *OMMLNode
	Base        *OMMLNode
	Children    []OMMLNode
	Rows        [][]OMMLNode
	Italic      bool
	Bold        bool
	Normal      bool
	Script      string
	Hidden      bool
	ZeroWidth   bool
	ZeroAscent  bool
	ZeroDescent bool
}

// MathFormula 表示可跨DOCX/XLSX/PPTX复用的公开OMML数学公式模型
type MathFormula struct {
	RawXML     []byte
	Display    bool
	Align      string
	node       *ommlNode
	parsedRaw  []byte
	origRawXML []byte
}

// ommlTextParser 表示线性与LaTeX风格数学文本递归下降解析器
type ommlTextParser struct {
	s        string
	pos      int
	depth    int
	maxDepth int
}

// ommlNodeKind 定义OMML公式语法树节点类型
type ommlNodeKind uint8

// ommlRunProps 表示<m:rPr>及继承的<w:rPr>/<a:rPr>数学文本样式属性
type ommlRunProps struct {
	Sty           string
	Scr           string
	FontFamily    string
	ThemeColor    string
	ThemeTint     string
	ThemeShade    string
	Underline     string
	HighlightName string
	RawFontFamily string
	ColorSpec     *dmlColorSpec
	HighlightSpec *dmlColorSpec
	FontSize      float64
	BrkAlnAt      int
	ArgSz         int
	Color         gfxgo.Color
	Highlight     gfxgo.Color
	Nor           bool
	Lit           bool
	Brk           bool
	Aln           bool
	HasArgSz      bool
	HasSize       bool
	HasColor      bool
	Bold          bool
	HasBold       bool
	Italic        bool
	HasItalic     bool
	Strike        bool
	DoubleStrike  bool
	HasHighlight  bool
}

// WordMathProperties 表示Word文档settings.xml中<m:mathPr>全局数学公式排版属性
type WordMathProperties struct {
	MathFont               string
	DefaultAlign           string
	LeftMargin             float64
	RightMargin            float64
	BreakBinary            string
	BreakBinarySubtraction string
	WrapIndent             float64
	WrapRight              bool
	IntegralLimit          string
	NaryLimit              string
	SmallFraction          bool
}

// ommlMatrixColSpan 表示矩阵<m:mc>连续列对齐游程配置
type ommlMatrixColSpan struct {
	Count int
	JC    string
}

// ommlNode 表示OMML数学公式完整语法树节点
type ommlNode struct {
	RunProps        ommlRunProps
	CtrlProps       *ommlRunProps
	Num             *ommlNode
	Den             *ommlNode
	Deg             *ommlNode
	Base            *ommlNode
	Sub             *ommlNode
	Sup             *ommlNode
	Lim             *ommlNode
	FuncName        *ommlNode
	Children        []*ommlNode
	ColAligns       []string
	ColSpans        []ommlMatrixColSpan
	Text            string
	JC              string
	FracType        string
	Chr             string
	LimLoc          string
	BegChr          string
	EndChr          string
	SepChr          string
	DelimShape      string
	Pos             string
	VertJc          string
	BaseJc          string
	RowSpace        float64
	ColSpace        float64
	ColGap          float64
	ArgSz           int
	RowSpaceRule    int
	ColGapRule      int
	BrkAlnAt        int
	Kind            ommlNodeKind
	HasArgSz        bool
	HasJC           bool
	DegHide         bool
	HasLimLoc       bool
	Grow            bool
	HasGrow         bool
	SubHide         bool
	SupHide         bool
	HasBegChr       bool
	HasEndChr       bool
	HasSepChr       bool
	HasPos          bool
	HasVertJc       bool
	HasRowSpaceRule bool
	HasColGapRule   bool
	PlcHide         bool
	MaxDist         bool
	ObjDist         bool
	OpEMU           bool
	NoBreak         bool
	Diff            bool
	HasBrk          bool
	HasAln          bool
	HideTop         bool
	HideBot         bool
	HideLeft        bool
	HideRight       bool
	StrikeH         bool
	StrikeV         bool
	StrikeBLTR      bool
	StrikeTLBR      bool
	Show            bool
	HasShow         bool
	ZeroWid         bool
	ZeroAsc         bool
	ZeroDesc        bool
}

// ommlLayoutCtx 保存OMML递归框排版上下文参数
type ommlLayoutCtx struct {
	fonts       *fontCatalog
	fontSize    float64
	scale       float64
	color       gfxgo.Color
	props       *WordMathProperties
	mathFace    *basefont.Face
	mathConst   *basefont.MathConstants
	mathUPM     float64
	forceNormal bool
	inAlign     bool
	measureOnly bool
	depth       int
}

// ommlBoxLayout 保存单个OMML节点以基线y=0、左边缘x=0为原点的排版结果
type ommlBoxLayout struct {
	W     float64
	Asc   float64
	Desc  float64
	Elems []SceneElement
}

// ommlWrapToken 表示块级公式顶层自动折行扫描用的原子片段与可断点标记
type ommlWrapToken struct {
	node   *ommlNode
	isOp   bool
	opRune rune
	w      float64
}

// ommlWrappedLine 表示自动折行后的单行公式节点及其续行标记
type ommlWrappedLine struct {
	node   *ommlNode
	isCont bool
}

// ommlParaLineLayout 表示块级多行公式按可用宽度排版后的单视觉行结果
type ommlParaLineLayout struct {
	box     ommlBoxLayout
	dx      float64
	lineGap float64
	numBox  *ommlBoxLayout
	numDX   float64
}

// ommlEffectiveMaxDepth 按ContainerLimits.MaxDepth语义计算OMML生效深度上限（<0表示不限返回0，0采用默认值512）
// 入参: maxDepth 外部深度上限配置
// 返回: int 生效深度上限（0表示不限）
func ommlEffectiveMaxDepth(maxDepth int) int {
	if maxDepth < 0 {
		return 0
	}
	if maxDepth > 0 {
		return maxDepth
	}
	return ommlMaxParseDepth
}

// ommlScannerMaxDepth 从xmlScanner继承OMML递归解析深度上限（0表示不限）
// 入参: sc XML流式扫描器
// 返回: int 生效深度上限（0表示不限）
func ommlScannerMaxDepth(sc *xmlScanner) int {
	if sc == nil {
		return ommlMaxParseDepth
	}
	return ommlEffectiveMaxDepth(sc.maxDepth)
}

// ommlMCEOptsForDepth 按指定深度配置构造透传给preprocessMCEXML的选项列表
// 入参: maxDepth 深度上限配置（0维持默认，负值不限，正值显式上限）
// 返回: []mceOption MCE选项切片
func ommlMCEOptsForDepth(maxDepth int) []mceOption {
	if maxDepth != 0 {
		return []mceOption{mceWithMaxDepth(maxDepth)}
	}
	return nil
}

// ParseOMML 单遍严格校验并解析OMML XML字节(<m:oMath>或<m:oMathPara>)返回公开MathFormula模型
// 入参: data OMML公式XML原始字节
// 返回: *MathFormula 解析出的公式模型, error 解析失败错误
func ParseOMML(data []byte) (*MathFormula, error) {
	return parseOMMLWithDepth(data, 0)
}

// parseOMMLWithDepth 按指定深度上限严格预处理并解析OMML XML字节返回公开MathFormula模型
// 入参: data OMML公式XML原始字节, maxDepth 最大嵌套深度上限（<0不限，0默认）
// 返回: *MathFormula 解析出的公式模型, error 解析失败错误
func parseOMMLWithDepth(data []byte, maxDepth int) (*MathFormula, error) {
	if len(bytes.TrimSpace(data)) == 0 {
		return nil, fmt.Errorf("%w: empty omml xml", ErrUnsupportedFormat)
	}
	processed, err := preprocessMCEXML(data, ommlMCEOptsForDepth(maxDepth)...)
	if err != nil {
		return nil, err
	}
	sc := acquireStrictXMLScannerWithDepth(processed, maxDepth)
	defer releaseXMLScanner(sc)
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
	snap := bytes.Clone(raw)
	display := n.Kind == ommlKindMathPara
	align := ""
	if display && n.HasJC {
		align = n.JC
	}
	return &MathFormula{
		RawXML:     raw,
		Display:    display,
		Align:      align,
		node:       n,
		parsedRaw:  snap,
		origRawXML: snap,
	}, nil
}

// NewMathFormulaFromText 将线性或LaTeX风格数学表达式解析为标准OMML公式模型
// 入参: expr 数学表达式文本（支持分数、上下标、根号、希腊字母、函数、定界符及求和积分）
// 返回: *MathFormula 生成的数学公式模型
func NewMathFormulaFromText(expr string) *MathFormula {
	root := parseOMMLTextExpr(expr)
	raw := marshalOMMLNode(root)
	snap := bytes.Clone(raw)
	return &MathFormula{
		RawXML:     raw,
		node:       root,
		parsedRaw:  snap,
		origRawXML: snap,
	}
}

// NewMathFormulaFromNodes 由结构化OMML AST节点列表构造标准OMML数学公式模型
// 入参: nodes 顶层OMML节点序列
// 返回: *MathFormula 生成的数学公式模型, error 节点类型非法或递归超限错误
func NewMathFormulaFromNodes(nodes ...OMMLNode) (*MathFormula, error) {
	if len(nodes) == 0 {
		return nil, fmt.Errorf("%w: empty omml nodes", ErrInvalidArgument)
	}
	children := make([]*ommlNode, 0, len(nodes))
	for i := range nodes {
		nd, err := convertPublicOMMLNode(&nodes[i], 0)
		if err != nil {
			return nil, err
		}
		children = append(children, nd)
	}
	root := &ommlNode{Kind: ommlKindMath, Children: children}
	raw := marshalOMMLNode(root)
	snap := bytes.Clone(raw)
	return &MathFormula{
		RawXML:     raw,
		node:       root,
		parsedRaw:  snap,
		origRawXML: snap,
	}, nil
}

// NewOMMLText 构造OMML数学文本片段AST节点
// 入参: text 数学文本或符号内容
// 返回: OMMLNode 文本片段节点
func NewOMMLText(text string) OMMLNode {
	return OMMLNode{Kind: OMMLNodeText, Text: text}
}

// NewOMMLFrac 构造OMML标准分式AST节点
// 入参: num 分子节点, den 分母节点
// 返回: OMMLNode 分式节点
func NewOMMLFrac(num, den OMMLNode) OMMLNode {
	n := num
	d := den
	return OMMLNode{Kind: OMMLNodeFrac, Num: &n, Den: &d}
}

// NewOMMLRad 构造OMML根式AST节点（省略deg表示平方根）
// 入参: base 被开方数节点, deg 可选根次节点
// 返回: OMMLNode 根式节点
func NewOMMLRad(base OMMLNode, deg ...OMMLNode) OMMLNode {
	b := base
	node := OMMLNode{Kind: OMMLNodeRad, Base: &b}
	if len(deg) > 0 {
		d := deg[0]
		node.Deg = &d
	}
	return node
}

// NewOMMLNary 构造OMML求和、连乘或积分等大型算子AST节点
// 入参: op 算子符号（如∑、∏、∫）, base 被作用表达式节点, sub 可选下限节点, sup 可选上限节点
// 返回: OMMLNode 大型算子节点
func NewOMMLNary(op string, base OMMLNode, sub, sup *OMMLNode) OMMLNode {
	b := base
	node := OMMLNode{Kind: OMMLNodeNary, Operator: op, Base: &b}
	if sub != nil {
		s := *sub
		node.Sub = &s
	}
	if sup != nil {
		u := *sup
		node.Sup = &u
	}
	return node
}

// NewOMMLSubSup 构造OMML下标、上标或上下标AST节点
// 入参: base 基底节点, sub 可选下标节点, sup 可选上标节点
// 返回: OMMLNode 上下标节点
func NewOMMLSubSup(base OMMLNode, sub, sup *OMMLNode) OMMLNode {
	b := base
	node := OMMLNode{Base: &b}
	if sub != nil {
		s := *sub
		node.Sub = &s
	}
	if sup != nil {
		u := *sup
		node.Sup = &u
	}
	switch {
	case sub != nil && sup != nil:
		node.Kind = OMMLNodeSubSup
	case sub != nil:
		node.Kind = OMMLNodeSub
	case sup != nil:
		node.Kind = OMMLNodeSup
	default:
		node.Kind = OMMLNodeBox
	}
	return node
}

// NewOMMLDelim 构造OMML定界符括号AST节点
// 入参: beginChar 左定界符, endChar 右定界符, children 括号内元素序列
// 返回: OMMLNode 定界符节点
func NewOMMLDelim(beginChar, endChar string, children ...OMMLNode) OMMLNode {
	return OMMLNode{
		Kind:      OMMLNodeDelim,
		BeginChar: beginChar,
		EndChar:   endChar,
		Children:  append([]OMMLNode(nil), children...),
	}
}

// NewOMMLMatrix 构造OMML矩阵AST节点
// 入参: rows 二维矩阵行与单元格节点切片
// 返回: OMMLNode 矩阵节点
func NewOMMLMatrix(rows [][]OMMLNode) OMMLNode {
	cloned := make([][]OMMLNode, len(rows))
	for i, row := range rows {
		cloned[i] = append([]OMMLNode(nil), row...)
	}
	return OMMLNode{Kind: OMMLNodeMatrix, Rows: cloned}
}

// normalizeOMMLBarPos 将上/下划线或组字符位置标识规范化为OMML标准top或bot
// 入参: raw 原始位置标识
// 返回: string 规范化后的位置标识
func normalizeOMMLBarPos(raw string) string {
	switch strings.ToLower(strings.TrimSpace(raw)) {
	case "bot", "bottom", "under", "underline":
		return "bot"
	case "top", "over", "overline":
		return "top"
	default:
		return strings.TrimSpace(raw)
	}
}

// convertPublicOMMLArg 将公开OMMLNode指针转换为内部ommlKindArg参数容器节点
// 入参: n 公开AST节点指针, depth 当前递归深度
// 返回: *ommlNode 内部参数容器节点, error 节点非法或超深错误
func convertPublicOMMLArg(n *OMMLNode, depth int) (*ommlNode, error) {
	if n == nil {
		return &ommlNode{Kind: ommlKindArg}, nil
	}
	if n.Kind == "" && len(n.Children) > 0 {
		arg := &ommlNode{Kind: ommlKindArg, Children: make([]*ommlNode, 0, len(n.Children))}
		for i := range n.Children {
			ch, err := convertPublicOMMLNode(&n.Children[i], depth+1)
			if err != nil {
				return nil, err
			}
			arg.Children = append(arg.Children, ch)
		}
		return arg, nil
	}
	nd, err := convertPublicOMMLNode(n, depth+1)
	if err != nil {
		return nil, err
	}
	return ommlWrapArg(nd), nil
}

// convertPublicOMMLNode 将单个公开OMMLNode递归转换为内部ommlNode语法树节点
// 入参: n 公开AST节点指针, depth 当前递归深度
// 返回: *ommlNode 内部语法树节点, error 节点类型非法或深度超限错误
func convertPublicOMMLNode(n *OMMLNode, depth int) (*ommlNode, error) {
	if n == nil {
		return nil, fmt.Errorf("%w: nil omml node", ErrInvalidArgument)
	}
	if depth >= ommlMaxParseDepth {
		return nil, fmt.Errorf("%w: omml node nesting depth exceeds limit %d", ErrLimitExceeded, ommlMaxParseDepth)
	}
	convertChildrenToArg := func(base *OMMLNode, children []OMMLNode) (*ommlNode, error) {
		if base != nil {
			return convertPublicOMMLArg(base, depth)
		}
		arg := &ommlNode{Kind: ommlKindArg, Children: make([]*ommlNode, 0, len(children))}
		for i := range children {
			ch, err := convertPublicOMMLNode(&children[i], depth+1)
			if err != nil {
				return nil, err
			}
			arg.Children = append(arg.Children, ch)
		}
		return arg, nil
	}
	switch n.Kind {
	case OMMLNodeText:
		rp := ommlRunProps{Scr: strings.TrimSpace(n.Script), Nor: n.Normal}
		if n.Bold && n.Italic {
			rp.Sty = "bi"
			rp.HasBold, rp.Bold = true, true
			rp.HasItalic, rp.Italic = true, true
		} else if n.Bold {
			rp.Sty = "b"
			rp.HasBold, rp.Bold = true, true
		} else if n.Italic {
			rp.Sty = "i"
			rp.HasItalic, rp.Italic = true, true
		}
		return &ommlNode{Kind: ommlKindRun, Text: n.Text, RunProps: rp}, nil
	case OMMLNodeFrac:
		num, err := convertPublicOMMLArg(n.Num, depth)
		if err != nil {
			return nil, err
		}
		den, err := convertPublicOMMLArg(n.Den, depth)
		if err != nil {
			return nil, err
		}
		return &ommlNode{Kind: ommlKindFrac, FracType: strings.TrimSpace(n.BarType), Num: num, Den: den}, nil
	case OMMLNodeRad:
		base, err := convertChildrenToArg(n.Base, n.Children)
		if err != nil {
			return nil, err
		}
		deg, err := convertPublicOMMLArg(n.Deg, depth)
		if err != nil {
			return nil, err
		}
		return &ommlNode{Kind: ommlKindRad, Deg: deg, DegHide: n.Deg == nil, Base: base}, nil
	case OMMLNodeSub:
		base, err := convertPublicOMMLArg(n.Base, depth)
		if err != nil {
			return nil, err
		}
		sub, err := convertPublicOMMLArg(n.Sub, depth)
		if err != nil {
			return nil, err
		}
		return &ommlNode{Kind: ommlKindSSub, Base: base, Sub: sub}, nil
	case OMMLNodeSup:
		base, err := convertPublicOMMLArg(n.Base, depth)
		if err != nil {
			return nil, err
		}
		sup, err := convertPublicOMMLArg(n.Sup, depth)
		if err != nil {
			return nil, err
		}
		return &ommlNode{Kind: ommlKindSSup, Base: base, Sup: sup}, nil
	case OMMLNodeSubSup:
		base, err := convertPublicOMMLArg(n.Base, depth)
		if err != nil {
			return nil, err
		}
		sub, err := convertPublicOMMLArg(n.Sub, depth)
		if err != nil {
			return nil, err
		}
		sup, err := convertPublicOMMLArg(n.Sup, depth)
		if err != nil {
			return nil, err
		}
		return &ommlNode{Kind: ommlKindSSubSup, Base: base, Sub: sub, Sup: sup}, nil
	case OMMLNodePre:
		base, err := convertPublicOMMLArg(n.Base, depth)
		if err != nil {
			return nil, err
		}
		sub, err := convertPublicOMMLArg(n.Sub, depth)
		if err != nil {
			return nil, err
		}
		sup, err := convertPublicOMMLArg(n.Sup, depth)
		if err != nil {
			return nil, err
		}
		return &ommlNode{Kind: ommlKindSPre, Base: base, Sub: sub, Sup: sup}, nil
	case OMMLNodeNary:
		base, err := convertChildrenToArg(n.Base, n.Children)
		if err != nil {
			return nil, err
		}
		sub, err := convertPublicOMMLArg(n.Sub, depth)
		if err != nil {
			return nil, err
		}
		sup, err := convertPublicOMMLArg(n.Sup, depth)
		if err != nil {
			return nil, err
		}
		op := n.Operator
		if op == "" {
			op = "\u222B"
		}
		limLoc := strings.TrimSpace(n.BarType)
		return &ommlNode{
			Kind:      ommlKindNary,
			Chr:       op,
			LimLoc:    limLoc,
			HasLimLoc: limLoc != "",
			Grow:      true,
			Sub:       sub,
			Sup:       sup,
			SubHide:   n.Sub == nil,
			SupHide:   n.Sup == nil,
			Base:      base,
		}, nil
	case OMMLNodeDelim:
		beg := n.BeginChar
		end := n.EndChar
		sep := n.SepChar
		hasBeg := beg != "" || end != ""
		hasEnd := beg != "" || end != ""
		if !hasBeg {
			beg = "("
			end = ")"
		}
		hasSep := sep != ""
		if !hasSep {
			sep = "|"
		}
		var items []*ommlNode
		if len(n.Children) > 0 {
			items = make([]*ommlNode, 0, len(n.Children))
			for i := range n.Children {
				arg, err := convertPublicOMMLArg(&n.Children[i], depth)
				if err != nil {
					return nil, err
				}
				items = append(items, arg)
			}
		} else if n.Base != nil {
			arg, err := convertPublicOMMLArg(n.Base, depth)
			if err != nil {
				return nil, err
			}
			items = []*ommlNode{arg}
		} else {
			items = []*ommlNode{{Kind: ommlKindArg}}
		}
		return &ommlNode{
			Kind:      ommlKindDelim,
			BegChr:    beg,
			HasBegChr: hasBeg,
			EndChr:    end,
			HasEndChr: hasEnd,
			SepChr:    sep,
			HasSepChr: hasSep,
			Grow:      true,
			Children:  items,
		}, nil
	case OMMLNodeMatrix:
		rows := make([]*ommlNode, 0, len(n.Rows)+len(n.Children))
		for ri := range n.Rows {
			mr := &ommlNode{Kind: ommlKindMatrixRow, Children: make([]*ommlNode, 0, len(n.Rows[ri]))}
			for ci := range n.Rows[ri] {
				cell, err := convertPublicOMMLArg(&n.Rows[ri][ci], depth)
				if err != nil {
					return nil, err
				}
				mr.Children = append(mr.Children, cell)
			}
			rows = append(rows, mr)
		}
		for i := range n.Children {
			ch := &n.Children[i]
			if ch.Kind != OMMLNodeMatrixRow {
				return nil, fmt.Errorf("%w: matrix child must be matrixRow, got %q", ErrInvalidArgument, ch.Kind)
			}
			if depth+1 >= ommlMaxParseDepth {
				return nil, fmt.Errorf("%w: omml node nesting depth exceeds limit %d", ErrLimitExceeded, ommlMaxParseDepth)
			}
			mr := &ommlNode{Kind: ommlKindMatrixRow, Children: make([]*ommlNode, 0, len(ch.Children))}
			for ci := range ch.Children {
				cell, err := convertPublicOMMLArg(&ch.Children[ci], depth+1)
				if err != nil {
					return nil, err
				}
				mr.Children = append(mr.Children, cell)
			}
			rows = append(rows, mr)
		}
		return &ommlNode{Kind: ommlKindMatrix, Children: rows}, nil
	case OMMLNodeMatrixRow:
		return nil, fmt.Errorf("%w: matrixRow node must be direct child of matrix", ErrInvalidArgument)
	case OMMLNodeBar:
		base, err := convertChildrenToArg(n.Base, n.Children)
		if err != nil {
			return nil, err
		}
		pos := normalizeOMMLBarPos(n.BarType)
		if pos == "" {
			pos = "top"
		}
		return &ommlNode{Kind: ommlKindBar, Pos: pos, HasPos: true, Base: base}, nil
	case OMMLNodeAccent:
		base, err := convertChildrenToArg(n.Base, n.Children)
		if err != nil {
			return nil, err
		}
		chr := n.Operator
		if chr == "" {
			chr = "\u0302"
		}
		return &ommlNode{Kind: ommlKindAcc, Chr: chr, Base: base}, nil
	case OMMLNodeBox:
		base, err := convertChildrenToArg(n.Base, n.Children)
		if err != nil {
			return nil, err
		}
		return &ommlNode{Kind: ommlKindBox, Base: base}, nil
	case OMMLNodeBorderBox:
		base, err := convertChildrenToArg(n.Base, n.Children)
		if err != nil {
			return nil, err
		}
		return &ommlNode{Kind: ommlKindBorderBox, Base: base}, nil
	case OMMLNodeGroupChar:
		base, err := convertChildrenToArg(n.Base, n.Children)
		if err != nil {
			return nil, err
		}
		chr := n.Operator
		if chr == "" {
			chr = "\u23DF"
		}
		pos := normalizeOMMLBarPos(n.BarType)
		return &ommlNode{Kind: ommlKindGroupChr, Chr: chr, Pos: pos, HasPos: pos != "", Base: base}, nil
	case OMMLNodeFunc:
		base, err := convertChildrenToArg(n.Base, n.Children)
		if err != nil {
			return nil, err
		}
		fnName := n.Operator
		if fnName == "" {
			fnName = n.Text
		}
		fnArg := ommlWrapArg(&ommlNode{Kind: ommlKindRun, Text: fnName, RunProps: ommlRunProps{Nor: true}})
		return &ommlNode{Kind: ommlKindFunc, FuncName: fnArg, Base: base}, nil
	case OMMLNodeLimLow:
		base, err := convertPublicOMMLArg(n.Base, depth)
		if err != nil {
			return nil, err
		}
		lim, err := convertPublicOMMLArg(n.Sub, depth)
		if err != nil {
			return nil, err
		}
		return &ommlNode{Kind: ommlKindLimLow, Base: base, Lim: lim}, nil
	case OMMLNodeLimUpp:
		base, err := convertPublicOMMLArg(n.Base, depth)
		if err != nil {
			return nil, err
		}
		lim, err := convertPublicOMMLArg(n.Sup, depth)
		if err != nil {
			return nil, err
		}
		return &ommlNode{Kind: ommlKindLimUpp, Base: base, Lim: lim}, nil
	case OMMLNodeEqArr:
		var lines []*ommlNode
		for i := range n.Children {
			arg, err := convertPublicOMMLArg(&n.Children[i], depth)
			if err != nil {
				return nil, err
			}
			lines = append(lines, arg)
		}
		for ri := range n.Rows {
			arg := &ommlNode{Kind: ommlKindArg, Children: make([]*ommlNode, 0, len(n.Rows[ri]))}
			for ci := range n.Rows[ri] {
				ch, err := convertPublicOMMLNode(&n.Rows[ri][ci], depth+1)
				if err != nil {
					return nil, err
				}
				arg.Children = append(arg.Children, ch)
			}
			lines = append(lines, arg)
		}
		return &ommlNode{Kind: ommlKindEqArr, Children: lines}, nil
	case OMMLNodePhant:
		base, err := convertChildrenToArg(n.Base, n.Children)
		if err != nil {
			return nil, err
		}
		return &ommlNode{
			Kind:     ommlKindPhant,
			Show:     !n.Hidden,
			HasShow:  n.Hidden,
			ZeroWid:  n.ZeroWidth,
			ZeroAsc:  n.ZeroAscent,
			ZeroDesc: n.ZeroDescent,
			Base:     base,
		}, nil
	case OMMLNodeBreak:
		return &ommlNode{Kind: ommlKindBreak}, nil
	case OMMLNodeAlign:
		return &ommlNode{Kind: ommlKindAlign}, nil
	default:
		return nil, fmt.Errorf("%w: unsupported omml node kind %q", ErrInvalidArgument, n.Kind)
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

// ommlUnwrapMathParaNodes 将oMathPara节点解包为一个或多个内联oMath节点以符合行内与修订Schema要求
// 入参: n 待解包的OMML语法树节点
// 返回: []*ommlNode 解包后的oMath节点切片
func ommlUnwrapMathParaNodes(n *ommlNode) []*ommlNode {
	if n == nil {
		return nil
	}
	if n.Kind != ommlKindMathPara {
		return []*ommlNode{n}
	}
	var out []*ommlNode
	for _, ch := range n.Children {
		if ch != nil && ch.Kind == ommlKindMath {
			out = append(out, ch)
		}
	}
	if len(out) > 0 {
		return out
	}
	if len(n.Children) > 0 {
		return []*ommlNode{{Kind: ommlKindMath, Children: n.Children}}
	}
	return nil
}

// marshalOMMLNodeInline 将OMML节点序列化为不含oMathPara外壳的一个或多个标准oMath XML片段
// 入参: n 待序列化的OMML语法树节点
// 返回: []byte 序列化后的oMath XML字节切片
func marshalOMMLNodeInline(n *ommlNode) []byte {
	nodes := ommlUnwrapMathParaNodes(n)
	if len(nodes) == 0 {
		return nil
	}
	if len(nodes) == 1 {
		return marshalOMMLNode(nodes[0])
	}
	var buf bytes.Buffer
	for _, nd := range nodes {
		buf.Write(marshalOMMLNode(nd))
	}
	return buf.Bytes()
}

// parseOMMLFiniteFloat 解析OMML数值属性并拦截NaN与Inf非有限值
// 入参: s 属性值字符串
// 返回: float64 有限浮点值, bool 是否解析成功
func parseOMMLFiniteFloat(s string) (float64, bool) {
	v, err := strconv.ParseFloat(strings.TrimSpace(s), 64)
	if err != nil || math.IsNaN(v) || math.IsInf(v, 0) {
		return 0, false
	}
	return v, true
}

// ommlMatrixColAlign 按列索引懒查矩阵列对齐方式（同时兼容ColAligns与游程ColSpans）
// 入参: n 矩阵节点, col 0基列索引
// 返回: string 列对齐方式，未指定返回"center"
func ommlMatrixColAlign(n *ommlNode, col int) string {
	if n == nil || col < 0 {
		return "center"
	}
	if col < len(n.ColAligns) && n.ColAligns[col] != "" {
		return n.ColAligns[col]
	}
	cur := 0
	for _, sp := range n.ColSpans {
		if sp.Count <= 0 {
			continue
		}
		if col < cur+sp.Count {
			if sp.JC != "" {
				return sp.JC
			}
			return "center"
		}
		cur += sp.Count
	}
	return "center"
}

// ParseOMMLPropertiesXML 从独立<m:mathPr>片段或完整Word settings.xml中解析全局数学公式排版属性
// 入参: data XML原始字节
// 返回: *WordMathProperties 解析出的全局数学属性（未含mathPr时为nil）, error 空输入或XML语法错误
func ParseOMMLPropertiesXML(data []byte) (*WordMathProperties, error) {
	return parseOMMLPropertiesXMLWithDepth(data, 0)
}

// parseOMMLPropertiesXMLWithDepth 按指定深度上限从独立<m:mathPr>片段或Word settings.xml中解析全局数学公式排版属性
// 入参: data XML原始字节, maxDepth 最大嵌套深度上限（<0不限，0默认）
// 返回: *WordMathProperties 解析出的全局数学属性（未含mathPr时为nil）, error 空输入或XML语法错误
func parseOMMLPropertiesXMLWithDepth(data []byte, maxDepth int) (*WordMathProperties, error) {
	if len(bytes.TrimSpace(data)) == 0 {
		return nil, fmt.Errorf("%w: empty math properties xml", ErrInvalidArgument)
	}
	processed, err := preprocessMCEXML(data, ommlMCEOptsForDepth(maxDepth)...)
	if err != nil {
		return nil, err
	}
	sc := acquireStrictXMLScannerWithDepth(processed, maxDepth)
	defer releaseXMLScanner(sc)
	var props *WordMathProperties
	for sc.next() {
		if props == nil && (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("mathPr") {
			p := &WordMathProperties{}
			if sc.kind == xmlStart {
				depth := 1
				for depth > 0 && sc.next() {
					switch sc.kind {
					case xmlEnd:
						depth--
					case xmlStart, xmlSelfClose:
						if depth == 1 {
							switch string(sc.local) {
							case "mathFont":
								p.MathFont = ommlAttrVal(sc)
							case "defJc":
								p.DefaultAlign = ommlAttrVal(sc)
							case "lMargin":
								if v, ok := parseOMMLFiniteFloat(ommlAttrVal(sc)); ok && v >= 0 {
									p.LeftMargin = twipsToPt(v)
								}
							case "rMargin":
								if v, ok := parseOMMLFiniteFloat(ommlAttrVal(sc)); ok && v >= 0 {
									p.RightMargin = twipsToPt(v)
								}
							case "brkBin":
								p.BreakBinary = ommlAttrVal(sc)
							case "brkBinSub":
								p.BreakBinarySubtraction = ommlAttrVal(sc)
							case "wrapIndent":
								if v, ok := parseOMMLFiniteFloat(ommlAttrVal(sc)); ok && v >= 0 {
									p.WrapIndent = twipsToPt(v)
								}
							case "wrapRight":
								p.WrapRight = ommlAttrBool(sc)
							case "intLim":
								p.IntegralLimit = ommlAttrVal(sc)
							case "naryLim":
								p.NaryLimit = ommlAttrVal(sc)
							case "smallFrac":
								p.SmallFraction = ommlAttrBool(sc)
							}
						}
						if sc.kind == xmlStart {
							depth++
						}
					}
				}
			}
			props = p
		}
	}
	if sc.strictErr != nil {
		return nil, fmt.Errorf("%w: %w", ErrUnsupportedFormat, sc.strictErr)
	}
	return props, nil
}

// MarshalOMMLPropertiesXML 将WordMathProperties序列化为带xmlns:m声明的独立标准<m:mathPr>XML字节片段
// 入参: props 全局数学公式排版属性指针
// 返回: []byte 序列化后的<m:mathPr>XML字节切片
func MarshalOMMLPropertiesXML(props *WordMathProperties) []byte {
	if props == nil {
		return nil
	}
	buf := make([]byte, 0, 256)
	buf = append(buf, `<m:mathPr xmlns:m="`+ommlNSMath+`">`...)
	if props.MathFont != "" {
		buf = appendOMMLValTag(buf, "m:mathFont", props.MathFont)
	}
	if props.BreakBinary != "" {
		buf = appendOMMLValTag(buf, "m:brkBin", props.BreakBinary)
	}
	if props.BreakBinarySubtraction != "" {
		buf = appendOMMLValTag(buf, "m:brkBinSub", props.BreakBinarySubtraction)
	}
	if props.SmallFraction {
		buf = appendOMMLBoolTag(buf, "m:smallFrac", true)
	}
	if props.LeftMargin > 0 && isFiniteFloat(props.LeftMargin) {
		buf = appendOMMLValTag(buf, "m:lMargin", strconv.FormatInt(scaleFloatToInt64Sat(props.LeftMargin, twipsPerPt), 10))
	}
	if props.RightMargin > 0 && isFiniteFloat(props.RightMargin) {
		buf = appendOMMLValTag(buf, "m:rMargin", strconv.FormatInt(scaleFloatToInt64Sat(props.RightMargin, twipsPerPt), 10))
	}
	if props.DefaultAlign != "" {
		buf = appendOMMLValTag(buf, "m:defJc", props.DefaultAlign)
	}
	if props.WrapRight {
		buf = appendOMMLBoolTag(buf, "m:wrapRight", true)
	}
	if props.WrapIndent > 0 && isFiniteFloat(props.WrapIndent) {
		buf = appendOMMLValTag(buf, "m:wrapIndent", strconv.FormatInt(scaleFloatToInt64Sat(props.WrapIndent, twipsPerPt), 10))
	}
	if props.IntegralLimit != "" {
		buf = appendOMMLValTag(buf, "m:intLim", props.IntegralLimit)
	}
	if props.NaryLimit != "" {
		buf = appendOMMLValTag(buf, "m:naryLim", props.NaryLimit)
	}
	return append(buf, `</m:mathPr>`...)
}

// renderMathFormulaToScene 将公开MathFormula排版渲染为统一场景元素序列供三格式绘图与文本框共享调用
// 入参: mf 公开数学公式模型指针, fonts 字体目录, x 起始横坐标, baselineY 基线纵坐标, fontSize 基准字号(pt), color 默认颜色, maxWidth 最大可用宽度(0表示不限)
// 返回: []SceneElement 排版生成的场景元素切片, float64 公式总宽度, float64 基线上升高度, float64 基线下降深度
func renderMathFormulaToScene(mf *MathFormula, fonts *fontCatalog, x, baselineY, fontSize float64, color gfxgo.Color, maxWidth float64) ([]SceneElement, float64, float64, float64) {
	return renderMathFormulaToSceneWithProps(mf, fonts, x, baselineY, fontSize, color, maxWidth, nil)
}

// renderMathFormulaToSceneWithProps 按文档级WordMathProperties将公开MathFormula排版渲染为统一场景元素序列
// 入参: mf 公开数学公式模型指针, fonts 字体目录, x 起始横坐标, baselineY 基线纵坐标, fontSize 基准字号(pt), color 默认颜色, maxWidth 最大可用宽度(0表示不限), props 文档级数学属性
// 返回: []SceneElement 排版生成的场景元素切片, float64 公式总宽度, float64 基线上升高度, float64 基线下降深度
func renderMathFormulaToSceneWithProps(mf *MathFormula, fonts *fontCatalog, x, baselineY, fontSize float64, color gfxgo.Color, maxWidth float64, props *WordMathProperties) ([]SceneElement, float64, float64, float64) {
	if mf == nil {
		return nil, 0, 0, 0
	}
	return renderOMMLToSceneWithProps(mf.resolvedNode(), fonts, x, baselineY, fontSize, color, maxWidth, props)
}

// ommlNodeHasHostRunProps 递归检测OMML节点树是否包含需声明w:命名空间的宿主字体样式属性
// 入参: n OMML语法树节点
// 返回: bool 是否包含宿主Run属性
func ommlNodeHasHostRunProps(n *ommlNode) bool {
	if n == nil {
		return false
	}
	hasHost := func(rp ommlRunProps) bool {
		return rp.FontFamily != "" || rp.HasSize || rp.HasColor || rp.ThemeColor != "" || rp.HasBold || rp.HasItalic || rp.Underline != "" || rp.Strike || rp.DoubleStrike || rp.HasHighlight
	}
	if n.Kind == ommlKindRun && hasHost(n.RunProps) {
		return true
	}
	if n.CtrlProps != nil && hasHost(*n.CtrlProps) {
		return true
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
		buf = appendOMMLNodeXML(buf, arg, false, false)
	}
	buf = append(buf, "</"...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// appendOMMLHostRunPropsXML 写出<w:rPr>宿主文本样式属性
// 入参: buf 目标XML字节缓冲, rp 宿主文本样式属性
// 返回: []byte 追加完成后的XML字节缓冲
func appendOMMLHostRunPropsXML(buf []byte, rp ommlRunProps) []byte {
	if rp.FontFamily == "" && !rp.HasSize && !rp.HasColor && rp.ThemeColor == "" && !rp.HasBold && !rp.HasItalic && rp.Underline == "" && !rp.Strike && !rp.DoubleStrike && !rp.HasHighlight {
		return buf
	}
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
	if rp.Strike {
		buf = append(buf, `<w:strike/>`...)
	}
	if rp.DoubleStrike {
		buf = append(buf, `<w:dstrike/>`...)
	}
	if rp.Underline != "" && !strings.EqualFold(rp.Underline, "none") {
		buf = append(buf, `<w:u w:val="`...)
		buf = appendXMLEscaped(buf, rp.Underline)
		buf = append(buf, `"/>`...)
	}
	if rp.HasColor || rp.ThemeColor != "" {
		buf = append(buf, `<w:color`...)
		appendHexColor := func(c gfxgo.Color) {
			const hexDigits = "0123456789ABCDEF"
			r := uint8(math.Round(clamp01(float64(c.R)) * 255))
			g := uint8(math.Round(clamp01(float64(c.G)) * 255))
			b := uint8(math.Round(clamp01(float64(c.B)) * 255))
			var hx [6]byte
			hx[0] = hexDigits[r>>4]
			hx[1] = hexDigits[r&0xF]
			hx[2] = hexDigits[g>>4]
			hx[3] = hexDigits[g&0xF]
			hx[4] = hexDigits[b>>4]
			hx[5] = hexDigits[b&0xF]
			buf = append(buf, ` w:val="`...)
			buf = append(buf, hx[:]...)
			buf = append(buf, '"')
		}
		if rp.HasColor {
			appendHexColor(rp.Color)
		} else if c, ok := docxResolveWordColor("", rp.ThemeColor, rp.ThemeTint, rp.ThemeShade, builtinDefaultTheme); ok {
			appendHexColor(c)
		} else {
			buf = append(buf, ` w:val="auto"`...)
		}
		if rp.ThemeColor != "" {
			buf = append(buf, ` w:themeColor="`...)
			buf = appendXMLEscaped(buf, rp.ThemeColor)
			buf = append(buf, '"')
		}
		if rp.ThemeTint != "" {
			buf = append(buf, ` w:themeTint="`...)
			buf = appendXMLEscaped(buf, rp.ThemeTint)
			buf = append(buf, '"')
		}
		if rp.ThemeShade != "" {
			buf = append(buf, ` w:themeShade="`...)
			buf = appendXMLEscaped(buf, rp.ThemeShade)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
	}
	if rp.HasHighlight {
		if rp.HighlightName != "" {
			buf = append(buf, `<w:highlight w:val="`...)
			buf = appendXMLEscaped(buf, rp.HighlightName)
			buf = append(buf, `"/>`...)
		} else {
			const hexDigits = "0123456789ABCDEF"
			r := uint8(math.Round(clamp01(float64(rp.Highlight.R)) * 255))
			g := uint8(math.Round(clamp01(float64(rp.Highlight.G)) * 255))
			b := uint8(math.Round(clamp01(float64(rp.Highlight.B)) * 255))
			var hx [6]byte
			hx[0] = hexDigits[r>>4]
			hx[1] = hexDigits[r&0xF]
			hx[2] = hexDigits[g>>4]
			hx[3] = hexDigits[g&0xF]
			hx[4] = hexDigits[b>>4]
			hx[5] = hexDigits[b&0xF]
			buf = append(buf, `<w:shd w:val="clear" w:fill="`...)
			buf = append(buf, hx[:]...)
			buf = append(buf, `"/>`...)
		}
	}
	if rp.HasSize && isFiniteFloat(rp.FontSize) && rp.FontSize > 0 {
		buf = append(buf, `<w:sz w:val="`...)
		buf = strconv.AppendInt(buf, scaleFloatToInt64Sat(rp.FontSize, halfPtPerPt), 10)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</w:rPr>`...)
}

// appendOMMLRunPropsXML 写出<m:rPr>数学专用样式与可选<w:rPr>宿主文本样式
// 入参: buf 目标XML字节缓冲, rp 数学Run样式属性
// 返回: []byte 追加完成后的XML字节缓冲
func appendOMMLRunPropsXML(buf []byte, rp ommlRunProps) []byte {
	if rp.Nor || rp.Lit || rp.Scr != "" || rp.Sty != "" || rp.Brk || rp.Aln || rp.HasArgSz {
		buf = append(buf, `<m:rPr>`...)
		if rp.Nor {
			buf = append(buf, `<m:nor/>`...)
		} else {
			if rp.Lit {
				buf = append(buf, `<m:lit/>`...)
			}
			if rp.Scr != "" {
				buf = appendOMMLValTag(buf, "m:scr", rp.Scr)
			}
			if rp.Sty != "" {
				buf = appendOMMLValTag(buf, "m:sty", rp.Sty)
			}
		}
		if rp.Brk {
			if rp.BrkAlnAt > 0 {
				buf = append(buf, `<m:brk m:alnAt="`...)
				buf = strconv.AppendInt(buf, int64(rp.BrkAlnAt), 10)
				buf = append(buf, `"/>`...)
			} else {
				buf = append(buf, `<m:brk/>`...)
			}
		}
		if rp.Aln {
			buf = append(buf, `<m:aln/>`...)
		}
		if rp.HasArgSz {
			buf = appendOMMLValTag(buf, "m:argSz", strconv.Itoa(clampOMMLArgSz(rp.ArgSz)))
		}
		buf = append(buf, `</m:rPr>`...)
	}
	return appendOMMLHostRunPropsXML(buf, rp)
}

// appendOMMLCtrlPrXML 写出结构节点属性中的<m:ctrlPr>控制样式节点
// 入参: buf 目标XML字节缓冲, cp 控制样式指针
// 返回: []byte 追加完成后的XML字节缓冲
func appendOMMLCtrlPrXML(buf []byte, cp *ommlRunProps) []byte {
	if cp == nil {
		return buf
	}
	inner := appendOMMLHostRunPropsXML(nil, *cp)
	if len(inner) == 0 {
		return buf
	}
	buf = append(buf, `<m:ctrlPr>`...)
	buf = append(buf, inner...)
	return append(buf, `</m:ctrlPr>`...)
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
		if n.HasJC && n.JC != "" {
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
		if n.HasArgSz {
			buf = append(buf, `<m:argPr>`...)
			buf = appendOMMLValTag(buf, "m:argSz", strconv.Itoa(clampOMMLArgSz(n.ArgSz)))
			buf = append(buf, `</m:argPr>`...)
		}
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
		ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps)
		if n.FracType != "" || len(ctrlXML) > 0 {
			buf = append(buf, `<m:fPr>`...)
			if n.FracType != "" {
				buf = appendOMMLValTag(buf, "m:type", n.FracType)
			}
			buf = append(buf, ctrlXML...)
			buf = append(buf, `</m:fPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:num", n.Num)
		buf = appendOMMLArgXML(buf, "m:den", n.Den)
		return append(buf, `</m:f>`...)
	case ommlKindRad:
		buf = append(buf, `<m:rad><m:radPr>`...)
		buf = appendOMMLBoolTag(buf, "m:degHide", n.DegHide)
		buf = appendOMMLCtrlPrXML(buf, n.CtrlProps)
		buf = append(buf, `</m:radPr>`...)
		buf = appendOMMLArgXML(buf, "m:deg", n.Deg)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:rad>`...)
	case ommlKindSSup:
		buf = append(buf, `<m:sSup>`...)
		if ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps); len(ctrlXML) > 0 {
			buf = append(buf, `<m:sSupPr>`...)
			buf = append(buf, ctrlXML...)
			buf = append(buf, `</m:sSupPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		buf = appendOMMLArgXML(buf, "m:sup", n.Sup)
		return append(buf, `</m:sSup>`...)
	case ommlKindSSub:
		buf = append(buf, `<m:sSub>`...)
		if ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps); len(ctrlXML) > 0 {
			buf = append(buf, `<m:sSubPr>`...)
			buf = append(buf, ctrlXML...)
			buf = append(buf, `</m:sSubPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		buf = appendOMMLArgXML(buf, "m:sub", n.Sub)
		return append(buf, `</m:sSub>`...)
	case ommlKindSSubSup:
		buf = append(buf, `<m:sSubSup>`...)
		if ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps); len(ctrlXML) > 0 {
			buf = append(buf, `<m:sSubSupPr>`...)
			buf = append(buf, ctrlXML...)
			buf = append(buf, `</m:sSubSupPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		buf = appendOMMLArgXML(buf, "m:sub", n.Sub)
		buf = appendOMMLArgXML(buf, "m:sup", n.Sup)
		return append(buf, `</m:sSubSup>`...)
	case ommlKindSPre:
		buf = append(buf, `<m:sPre>`...)
		if ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps); len(ctrlXML) > 0 {
			buf = append(buf, `<m:sPrePr>`...)
			buf = append(buf, ctrlXML...)
			buf = append(buf, `</m:sPrePr>`...)
		}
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
		buf = appendOMMLCtrlPrXML(buf, n.CtrlProps)
		buf = append(buf, `</m:naryPr>`...)
		buf = appendOMMLArgXML(buf, "m:sub", n.Sub)
		buf = appendOMMLArgXML(buf, "m:sup", n.Sup)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:nary>`...)
	case ommlKindDelim:
		buf = append(buf, `<m:d>`...)
		if n.HasBegChr || n.HasEndChr || n.HasSepChr || n.HasGrow || n.DelimShape != "" || n.CtrlProps != nil || n.BegChr != "(" || n.EndChr != ")" || n.SepChr != "|" {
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
			if n.DelimShape != "" {
				buf = appendOMMLValTag(buf, "m:shp", n.DelimShape)
			}
			buf = appendOMMLCtrlPrXML(buf, n.CtrlProps)
			buf = append(buf, `</m:dPr>`...)
		}
		for _, ch := range n.Children {
			buf = appendOMMLArgXML(buf, "m:e", ch)
		}
		return append(buf, `</m:d>`...)
	case ommlKindMatrix:
		buf = append(buf, `<m:m>`...)
		hasRowSpace := isFiniteFloat(n.RowSpace) && n.RowSpace > 0
		hasColSpace := isFiniteFloat(n.ColSpace) && n.ColSpace > 0
		hasColGap := isFiniteFloat(n.ColGap) && n.ColGap > 0
		if n.BaseJc != "" || len(n.ColAligns) > 0 || len(n.ColSpans) > 0 || hasRowSpace || hasColSpace || hasColGap || n.HasColGapRule || n.HasRowSpaceRule || n.PlcHide || n.CtrlProps != nil {
			buf = append(buf, `<m:mPr>`...)
			if n.BaseJc != "" {
				buf = appendOMMLValTag(buf, "m:baseJc", n.BaseJc)
			}
			if n.PlcHide {
				buf = appendOMMLBoolTag(buf, "m:plcHide", true)
			}
			if n.HasRowSpaceRule {
				buf = appendOMMLValTag(buf, "m:rSpRule", strconv.Itoa(n.RowSpaceRule))
			}
			if n.HasColGapRule {
				buf = appendOMMLValTag(buf, "m:cGpRule", strconv.Itoa(n.ColGapRule))
			}
			if hasRowSpace {
				buf = appendOMMLValTag(buf, "m:rSp", strconv.FormatInt(scaleFloatToInt64Sat(n.RowSpace, twipsPerPt), 10))
			}
			if hasColSpace {
				buf = appendOMMLValTag(buf, "m:cSp", strconv.FormatInt(scaleFloatToInt64Sat(n.ColSpace, twipsPerPt), 10))
			}
			if hasColGap {
				buf = appendOMMLValTag(buf, "m:cGp", strconv.FormatInt(scaleFloatToInt64Sat(n.ColGap, 1), 10))
			}
			if len(n.ColSpans) > 0 {
				buf = append(buf, `<m:mcs>`...)
				for _, sp := range n.ColSpans {
					if sp.Count <= 0 {
						continue
					}
					buf = append(buf, `<m:mc><m:mcPr>`...)
					buf = appendOMMLValTag(buf, "m:count", strconv.Itoa(sp.Count))
					if sp.JC != "" {
						buf = appendOMMLValTag(buf, "m:mcJc", sp.JC)
					}
					buf = append(buf, `</m:mcPr></m:mc>`...)
				}
				buf = append(buf, `</m:mcs>`...)
			} else if len(n.ColAligns) > 0 {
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
			buf = appendOMMLCtrlPrXML(buf, n.CtrlProps)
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
	case ommlKindMatrixRow:
		for _, cell := range n.Children {
			buf = appendOMMLNodeXML(buf, cell, false, false)
		}
		return buf
	case ommlKindEqArr:
		buf = append(buf, `<m:eqArr>`...)
		hasRowSpace := isFiniteFloat(n.RowSpace) && n.RowSpace > 0
		if n.BaseJc != "" || hasRowSpace || n.HasRowSpaceRule || n.MaxDist || n.ObjDist || n.CtrlProps != nil {
			buf = append(buf, `<m:eqArrPr>`...)
			if n.BaseJc != "" {
				buf = appendOMMLValTag(buf, "m:baseJc", n.BaseJc)
			}
			if n.MaxDist {
				buf = appendOMMLBoolTag(buf, "m:maxDist", true)
			}
			if n.ObjDist {
				buf = appendOMMLBoolTag(buf, "m:objDist", true)
			}
			if n.HasRowSpaceRule {
				buf = appendOMMLValTag(buf, "m:rSpRule", strconv.Itoa(n.RowSpaceRule))
			}
			if hasRowSpace {
				buf = appendOMMLValTag(buf, "m:rSp", strconv.FormatInt(scaleFloatToInt64Sat(n.RowSpace, twipsPerPt), 10))
			}
			buf = appendOMMLCtrlPrXML(buf, n.CtrlProps)
			buf = append(buf, `</m:eqArrPr>`...)
		}
		for _, ch := range n.Children {
			buf = appendOMMLArgXML(buf, "m:e", ch)
		}
		return append(buf, `</m:eqArr>`...)
	case ommlKindFunc:
		buf = append(buf, `<m:func>`...)
		if ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps); len(ctrlXML) > 0 {
			buf = append(buf, `<m:funcPr>`...)
			buf = append(buf, ctrlXML...)
			buf = append(buf, `</m:funcPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:fName", n.FuncName)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:func>`...)
	case ommlKindLimLow:
		buf = append(buf, `<m:limLow>`...)
		if ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps); len(ctrlXML) > 0 {
			buf = append(buf, `<m:limLowPr>`...)
			buf = append(buf, ctrlXML...)
			buf = append(buf, `</m:limLowPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		buf = appendOMMLArgXML(buf, "m:lim", n.Lim)
		return append(buf, `</m:limLow>`...)
	case ommlKindLimUpp:
		buf = append(buf, `<m:limUpp>`...)
		if ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps); len(ctrlXML) > 0 {
			buf = append(buf, `<m:limUppPr>`...)
			buf = append(buf, ctrlXML...)
			buf = append(buf, `</m:limUppPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		buf = appendOMMLArgXML(buf, "m:lim", n.Lim)
		return append(buf, `</m:limUpp>`...)
	case ommlKindAcc:
		buf = append(buf, `<m:acc>`...)
		ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps)
		if n.Chr != "" || len(ctrlXML) > 0 {
			buf = append(buf, `<m:accPr>`...)
			if n.Chr != "" {
				buf = appendOMMLValTag(buf, "m:chr", n.Chr)
			}
			buf = append(buf, ctrlXML...)
			buf = append(buf, `</m:accPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:acc>`...)
	case ommlKindBar:
		buf = append(buf, `<m:bar>`...)
		ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps)
		if n.Pos != "" || len(ctrlXML) > 0 {
			buf = append(buf, `<m:barPr>`...)
			if n.Pos != "" {
				buf = appendOMMLValTag(buf, "m:pos", n.Pos)
			}
			buf = append(buf, ctrlXML...)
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
		buf = appendOMMLCtrlPrXML(buf, n.CtrlProps)
		buf = append(buf, `</m:groupChrPr>`...)
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:groupChr>`...)
	case ommlKindBox:
		buf = append(buf, `<m:box>`...)
		if n.OpEMU || n.NoBreak || n.Diff || n.HasBrk || n.HasAln || n.CtrlProps != nil {
			buf = append(buf, `<m:boxPr>`...)
			if n.OpEMU {
				buf = appendOMMLBoolTag(buf, "m:opEmu", true)
			}
			if n.NoBreak {
				buf = appendOMMLBoolTag(buf, "m:noBreak", true)
			}
			if n.Diff {
				buf = appendOMMLBoolTag(buf, "m:diff", true)
			}
			if n.HasBrk {
				if n.BrkAlnAt > 0 {
					buf = append(buf, `<m:brk m:alnAt="`...)
					buf = strconv.AppendInt(buf, int64(n.BrkAlnAt), 10)
					buf = append(buf, `"/>`...)
				} else {
					buf = append(buf, `<m:brk/>`...)
				}
			}
			if n.HasAln {
				buf = append(buf, `<m:aln/>`...)
			}
			buf = appendOMMLCtrlPrXML(buf, n.CtrlProps)
			buf = append(buf, `</m:boxPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:box>`...)
	case ommlKindBorderBox:
		buf = append(buf, `<m:borderBox>`...)
		ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps)
		if n.HideTop || n.HideBot || n.HideLeft || n.HideRight || n.StrikeH || n.StrikeV || n.StrikeBLTR || n.StrikeTLBR || len(ctrlXML) > 0 {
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
			buf = append(buf, ctrlXML...)
			buf = append(buf, `</m:borderBoxPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:borderBox>`...)
	case ommlKindPhant:
		buf = append(buf, `<m:phant>`...)
		show := n.Show || !n.HasShow
		ctrlXML := appendOMMLCtrlPrXML(nil, n.CtrlProps)
		if !show || n.HasShow || n.ZeroWid || n.ZeroAsc || n.ZeroDesc || len(ctrlXML) > 0 {
			buf = append(buf, `<m:phantPr>`...)
			if !show || n.HasShow {
				buf = appendOMMLBoolTag(buf, "m:show", show)
			}
			if n.ZeroWid {
				buf = appendOMMLBoolTag(buf, "m:zeroWid", true)
			}
			if n.ZeroAsc {
				buf = appendOMMLBoolTag(buf, "m:zeroAsc", true)
			}
			if n.ZeroDesc {
				buf = appendOMMLBoolTag(buf, "m:zeroDesc", true)
			}
			buf = append(buf, ctrlXML...)
			buf = append(buf, `</m:phantPr>`...)
		}
		buf = appendOMMLArgXML(buf, "m:e", n.Base)
		return append(buf, `</m:phant>`...)
	case ommlKindBreak:
		if n.BrkAlnAt > 0 {
			buf = append(buf, `<m:brk m:alnAt="`...)
			buf = strconv.AppendInt(buf, int64(n.BrkAlnAt), 10)
			return append(buf, `"/>`...)
		}
		return append(buf, `<m:brk/>`...)
	case ommlKindAlign:
		return append(buf, `<m:aln/>`...)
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
	return parseOMMLTextExprWithDepth(expr, 0)
}

// parseOMMLTextExprWithDepth 按指定深度上限将线性或LaTeX风格数学表达式文本解析为标准ommlKindMath语法树
// 入参: expr 原始数学表达式字符串, maxDepth 最大嵌套深度上限（<0不限，0默认）
// 返回: *ommlNode 解析生成的ommlKindMath根节点
func parseOMMLTextExprWithDepth(expr string, maxDepth int) *ommlNode {
	p := &ommlTextParser{s: strings.TrimSpace(expr), maxDepth: maxDepth}
	children := p.parseSeq(0)
	if len(children) == 0 && expr != "" {
		children = []*ommlNode{{Kind: ommlKindRun, Text: expr}}
	}
	return &ommlNode{Kind: ommlKindMath, Children: children}
}

// parseOMMLBytesStrict 严格预处理并从XML字节片段解析<m:oMath>或<m:oMathPara>数学公式树（传播MCE校验与深度错误）
// 入参: data OMML公式XML原始字节
// 返回: *ommlNode 解析出的公式根节点, error MCE校验或超限错误
func parseOMMLBytesStrict(data []byte) (*ommlNode, error) {
	return parseOMMLBytesStrictWithDepth(data, 0)
}

// parseOMMLBytesStrictWithDepth 按指定深度上限严格预处理并从XML字节片段解析<m:oMath>或<m:oMathPara>数学公式树
// 入参: data OMML公式XML原始字节, maxDepth 最大嵌套深度上限（<0不限，0默认）
// 返回: *ommlNode 解析出的公式根节点, error MCE校验或超限错误
func parseOMMLBytesStrictWithDepth(data []byte, maxDepth int) (*ommlNode, error) {
	processed, err := preprocessMCEXML(data, ommlMCEOptsForDepth(maxDepth)...)
	if err != nil {
		return nil, err
	}
	sc := acquireXMLScannerWithDepth(processed, maxDepth)
	defer releaseXMLScanner(sc)
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			if sc.isLocal("oMathPara") || sc.isLocal("oMath") {
				return parseOMMLMath(sc), nil
			}
		}
	}
	if sc.strictErr != nil {
		return nil, sc.strictErr
	}
	return nil, nil
}

// parseOMMLBytes 从XML字节片段解析<m:oMath>或<m:oMathPara>数学公式树（MCE校验失败时返回nil且不回退原始XML）
// 入参: data OMML公式XML原始字节
// 返回: *ommlNode 解析出的公式根节点，未找到或MCE非法时返回nil
func parseOMMLBytes(data []byte) *ommlNode {
	node, err := parseOMMLBytesStrict(data)
	if err != nil {
		return nil
	}
	return node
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
	if lim := ommlScannerMaxDepth(sc); lim > 0 && parseDepth >= lim {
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
					if children, handled := parseOMMLContainerNodes(sc, parseDepth+1); handled {
						for _, ch := range children {
							if ch == nil {
								continue
							}
							if ch.Kind == ommlKindMath {
								node.Children = append(node.Children, ch)
							} else {
								node.Children = append(node.Children, &ommlNode{Kind: ommlKindMath, Children: []*ommlNode{ch}})
							}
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
					node.HasJC = true
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
}

// parseOMMLContainerNodes 解包透传Word修订、超链接、内容控件与MCE容错分支容器并跳过已删除修订与元数据节点
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: []*ommlNode 解包出的子表达式节点切片, bool 当前元素是否已被识别处理
func parseOMMLContainerNodes(sc *xmlScanner, parseDepth int) ([]*ommlNode, bool) {
	if lim := ommlScannerMaxDepth(sc); lim > 0 && parseDepth >= lim {
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return nil, true
	}
	switch string(sc.local) {
	case "del", "moveFrom", "sdtPr", "sdtEndPr", "bookmarkStart", "bookmarkEnd", "commentRangeStart", "commentRangeEnd", "proofErr", "permStart", "permEnd", "customXmlPr", "smartTagPr", "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd":
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return nil, true
	case "ins", "moveTo", "hyperlink", "sdt", "sdtContent", "smartTag", "customXml", "fldSimple", "Choice", "Fallback":
		if sc.kind != xmlStart {
			return nil, true
		}
		return parseOMMLChildren(sc, parseDepth+1), true
	case "AlternateContent":
		if sc.kind != xmlStart {
			return nil, true
		}
		var out []*ommlNode
		sc.scanAlternateContent(docxMCSupports, func(b *xmlScanner) {
			if b.kind == xmlStart {
				out = append(out, parseOMMLChildren(b, parseDepth+1)...)
			}
		})
		return out, true
	}
	return nil, false
}

// parseOMMLChildren 解析当前容器元素内部全部OMML子表达式并消耗至对应结束标签
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: []*ommlNode 解析出的子节点切片
func parseOMMLChildren(sc *xmlScanner, parseDepth int) []*ommlNode {
	var out []*ommlNode
	depth := 1
	maxLim := ommlScannerMaxDepth(sc)
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if maxLim > 0 && parseDepth >= maxLim {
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
				if children, handled := parseOMMLContainerNodes(sc, parseDepth); handled {
					if len(children) > 0 {
						out = append(out, children...)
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

// parseOMMLArg 解析<m:e>/<m:num>/<m:den>/<m:deg>/<m:sub>/<m:sup>/<m:lim>/<m:fName>参数容器并提取<m:argPr>字号级差
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的参数容器节点
func parseOMMLArg(sc *xmlScanner, parseDepth int) *ommlNode {
	arg := &ommlNode{Kind: ommlKindArg}
	if sc.kind != xmlStart {
		return arg
	}
	if lim := ommlScannerMaxDepth(sc); lim > 0 && parseDepth >= lim {
		sc.skipElement()
		return arg
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("argPr") {
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								if sc.isLocal("argSz") {
									if v, err := strconv.Atoi(strings.TrimSpace(ommlAttrVal(sc))); err == nil {
										arg.ArgSz = clampOMMLArgSz(v)
										arg.HasArgSz = true
									}
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
				}
				if child, handled := parseOMMLElement(sc, parseDepth+1); handled {
					if child != nil {
						arg.Children = append(arg.Children, child)
					}
					continue
				}
				if children, handled := parseOMMLContainerNodes(sc, parseDepth+1); handled {
					if len(children) > 0 {
						arg.Children = append(arg.Children, children...)
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	return arg
}

// parseOMMLElement 按标签本地名分发解析单个OMML数学结构节点
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的结构节点, bool 当前元素是否已被识别处理
func parseOMMLElement(sc *xmlScanner, parseDepth int) (*ommlNode, bool) {
	if lim := ommlScannerMaxDepth(sc); lim > 0 && parseDepth >= lim {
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
		alnAt := parseOMMLBrkAlnAt(sc)
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return &ommlNode{Kind: ommlKindBreak, BrkAlnAt: alnAt}, true
	case "aln":
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return &ommlNode{Kind: ommlKindAlign}, true
	case "argPr", "ctrlPr", "rPr", "fPr", "radPr", "sSupPr", "sSubPr", "sSubSupPr", "sPrePr", "naryPr", "dPr", "mPr", "eqArrPr", "funcPr", "limLowPr", "limUppPr", "accPr", "barPr", "groupChrPr", "boxPr", "borderBoxPr", "phantPr":
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		return nil, true
	}
	return nil, false
}

// isOMMLNamespaceURI 判断命名空间URI是否属于ECMA-376过渡或严格OMML数学命名空间
// 入参: uri 命名空间URI
// 返回: bool 是否为OMML数学命名空间
func isOMMLNamespaceURI(uri string) bool {
	return uri == "http://schemas.openxmlformats.org/officeDocument/2006/math" ||
		uri == "http://purl.oclc.org/ooxml/officeDocument/math"
}

// isOMMLMathRunProps 判断位于<r>内的<rPr>节点是OMML数学属性还是宿主WordML/DrawingML属性
// 入参: sc 位于<rPr>事件的XML扫描器, runNS 父级<r>命名空间URI, runPfx 父级<r>命名空间前缀
// 返回: bool 是否为OMML数学属性<rPr>
func isOMMLMathRunProps(sc *xmlScanner, runNS, runPfx string) bool {
	rprNS := sc.namespaceURI()
	if rprNS != "" {
		return isOMMLNamespaceURI(rprNS)
	}
	if runNS != "" {
		return false
	}
	rprPfx := string(sc.prefix())
	if rprPfx != runPfx {
		return false
	}
	if rprPfx == "" {
		if _, ok := sc.attr("sz"); ok {
			return false
		}
		if _, ok := sc.attr("b"); ok {
			return false
		}
		if _, ok := sc.attr("i"); ok {
			return false
		}
	}
	return true
}

// ommlAttrVal 读取OMML属性val或任意前缀*:val的解码字符串
// 入参: sc XML流式扫描器
// 返回: string 属性值字符串，未找到返回空串
func ommlAttrVal(sc *xmlScanner) string {
	if v, ok := sc.attrString("val"); ok {
		return v
	}
	if raw, ok := sc.attrByLocal("val"); ok {
		return decodeXMLText(raw)
	}
	return ""
}

// ommlAttrBool 解析OMML开关元素（无val属性默认为true，0/off/false为false）
// 入参: sc XML流式扫描器
// 返回: bool 解析后的布尔开关值
func ommlAttrBool(sc *xmlScanner) bool {
	v, ok := sc.attrString("val")
	if !ok {
		if raw, lok := sc.attrByLocal("val"); lok {
			v = decodeXMLText(raw)
			ok = true
		}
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
	runPfxBytes := sc.prefix()
	var runNS string
	var runPfx string
	runNSResolved := false
	var firstText string
	var sb strings.Builder
	useBuilder := false
	parseOMMLRunBody(sc, n, runPfxBytes, &runNS, &runPfx, &runNSResolved, &firstText, &sb, &useBuilder, 0)
	if useBuilder {
		n.Text = sb.String()
	} else {
		n.Text = firstText
	}
	return n
}

// parseOMMLRunBody 递归消费<m:r>及其内嵌修订/内容控件容器中的属性与文本片段
// 入参: s XML流式扫描器, n 目标文本节点指针, runPfxBytes 父<r>前缀字节, runNS 延迟解析命名空间URI指针, runPfx 延迟解析前缀字符串指针, runNSResolved 命名空间是否已解析标志指针, firstText 首段文本缓存指针, sb 多段文本构建器指针, useBuilder 是否已启用构建器标志指针, recDepth 当前递归深度
func parseOMMLRunBody(s *xmlScanner, n *ommlNode, runPfxBytes []byte, runNS, runPfx *string, runNSResolved *bool, firstText *string, sb *strings.Builder, useBuilder *bool, recDepth int) {
	depth := 1
	for depth > 0 && s.next() {
		switch s.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(s.local) {
				case "rPr":
					if !*runNSResolved {
						*runNS = s.resolvePrefixBytes(runPfxBytes)
						*runPfx = string(runPfxBytes)
						*runNSResolved = true
					}
					if isOMMLMathRunProps(s, *runNS, *runPfx) {
						if s.kind == xmlStart {
							parseOMMLMathRunProps(s, &n.RunProps)
						}
					} else {
						parseOMMLHostRunProps(s, &n.RunProps)
					}
					continue
				case "t":
					if s.kind == xmlStart {
						txt := s.readElementText()
						if txt != "" {
							if !*useBuilder {
								if *firstText == "" {
									*firstText = txt
								} else {
									sb.WriteString(*firstText)
									sb.WriteString(txt)
									*useBuilder = true
								}
							} else {
								sb.WriteString(txt)
							}
						}
					}
					continue
				case "del", "moveFrom", "delText", "sdtPr", "sdtEndPr":
					if s.kind == xmlStart {
						s.skipElement()
					}
					continue
				case "ins", "moveTo", "hyperlink", "sdt", "sdtContent", "smartTag", "customXml", "Choice", "Fallback":
					if s.kind == xmlStart {
						if lim := ommlScannerMaxDepth(s); lim == 0 || recDepth < lim {
							parseOMMLRunBody(s, n, runPfxBytes, runNS, runPfx, runNSResolved, firstText, sb, useBuilder, recDepth+1)
						} else {
							s.skipElement()
						}
					}
					continue
				case "AlternateContent":
					if s.kind == xmlStart {
						if lim := ommlScannerMaxDepth(s); lim == 0 || recDepth < lim {
							s.scanAlternateContent(docxMCSupports, func(b *xmlScanner) {
								if b.kind == xmlStart {
									parseOMMLRunBody(b, n, runPfxBytes, runNS, runPfx, runNSResolved, firstText, sb, useBuilder, recDepth+1)
								}
							})
						} else {
							s.skipElement()
						}
					}
					continue
				}
			}
			if s.kind == xmlStart {
				depth++
			}
		}
	}
}

// parseOMMLBrkAlnAt 读取<m:brk>元素上的m:alnAt对齐运算符序号属性
// 入参: sc 位于<m:brk>的XML扫描器
// 返回: int 解析出的对齐序号，未设置返回0
func parseOMMLBrkAlnAt(sc *xmlScanner) int {
	if raw, ok := sc.attrByLocal("alnAt"); ok {
		if v, err := strconv.Atoi(strings.TrimSpace(decodeXMLText(raw))); err == nil && v > 0 {
			return v
		}
	}
	return 0
}

// parseOMMLCtrlPr 解析<m:ctrlPr>内嵌的<w:rPr>或<a:rPr>控制样式属性
// 入参: sc 位于<m:ctrlPr>的XML扫描器
// 返回: *ommlRunProps 解析出的控制样式指针，无有效属性返回nil
func parseOMMLCtrlPr(sc *xmlScanner) *ommlRunProps {
	if sc.kind != xmlStart {
		return nil
	}
	var rp ommlRunProps
	hasAny := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			depth--
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("rPr") {
				parseOMMLHostRunProps(sc, &rp)
				hasAny = true
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
	if !hasAny {
		return nil
	}
	return &rp
}

// parseOMMLMathRunProps 解析<m:rPr>数学专用样式属性（含brk/argSz/ctrlPr）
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
			case "brk":
				rp.Brk = true
				rp.BrkAlnAt = parseOMMLBrkAlnAt(sc)
			case "aln":
				rp.Aln = ommlAttrBool(sc)
			case "argSz":
				if v, err := strconv.Atoi(strings.TrimSpace(ommlAttrVal(sc))); err == nil {
					rp.ArgSz = clampOMMLArgSz(v)
					rp.HasArgSz = true
				}
			case "ctrlPr":
				if cp := parseOMMLCtrlPr(sc); cp != nil {
					if rp.FontFamily == "" && cp.FontFamily != "" {
						rp.FontFamily = cp.FontFamily
					}
					if !rp.HasSize && cp.HasSize {
						rp.FontSize = cp.FontSize
						rp.HasSize = true
					}
					if !rp.HasColor && cp.HasColor {
						rp.Color = cp.Color
						rp.HasColor = true
					}
					if rp.ThemeColor == "" && cp.ThemeColor != "" {
						rp.ThemeColor = cp.ThemeColor
						rp.ThemeTint = cp.ThemeTint
						rp.ThemeShade = cp.ThemeShade
					}
					if !rp.HasBold && cp.HasBold {
						rp.Bold = cp.Bold
						rp.HasBold = true
					}
					if !rp.HasItalic && cp.HasItalic {
						rp.Italic = cp.Italic
						rp.HasItalic = true
					}
					if rp.Underline == "" && cp.Underline != "" {
						rp.Underline = cp.Underline
					}
					if !rp.Strike && cp.Strike {
						rp.Strike = true
					}
					if !rp.DoubleStrike && cp.DoubleStrike {
						rp.DoubleStrike = true
					}
					if !rp.HasHighlight && cp.HasHighlight {
						rp.Highlight = cp.Highlight
						rp.HasHighlight = true
						rp.HighlightName = cp.HighlightName
					}
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
}

// parseOMMLHostRunProps 解析<w:rPr>或<a:rPr>字号、字体、颜色/主题色、粗斜体、下划线、删除线与高亮属性
// 入参: sc XML流式扫描器, rp 待填充的数学文本样式指针
func parseOMMLHostRunProps(sc *xmlScanner, rp *ommlRunProps) {
	parseOMMLHostRunPropsWithTheme(sc, rp, nil, nil)
}

// parseOMMLHostRunPropsWithTheme 按可选主题与颜色映射表解析<w:rPr>或<a:rPr>样式属性并保留DrawingML颜色修饰链与主题字体别名
// 入参: sc XML流式扫描器, rp 待填充的数学文本样式指针, theme 可选文档主题数据, clrMap 可选颜色映射表
func parseOMMLHostRunPropsWithTheme(sc *xmlScanner, rp *ommlRunProps, theme *themeData, clrMap map[string]string) {
	if szStr, ok := sc.attrString("sz"); ok && szStr != "" {
		if v, ok := parseOMMLFiniteFloat(szStr); ok && v > 0 {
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
	if uStr, ok := sc.attrString("u"); ok && uStr != "" && !strings.EqualFold(uStr, "none") {
		rp.Underline = uStr
	}
	if stStr, ok := sc.attrString("strike"); ok && stStr != "" && !strings.EqualFold(stStr, "noStrike") {
		if strings.EqualFold(stStr, "dblStrike") {
			rp.DoubleStrike = true
		} else {
			rp.Strike = true
		}
	}
	if sc.kind != xmlStart {
		return
	}
	depth := 1
	inHighlight := false
	inSolidFill := false
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlEnd:
			if depth == 2 {
				if sc.isLocal("highlight") {
					inHighlight = false
				} else if sc.isLocal("solidFill") {
					inSolidFill = false
				}
			}
			depth--
		case xmlStart, xmlSelfClose:
			localName := string(sc.local)
			if depth == 1 {
				if localName == "rPrChange" || localName == "ln" || localName == "uLn" || localName == "uFill" || localName == "effectLst" || localName == "effectDag" || localName == "gradFill" || localName == "pattFill" || localName == "blipFill" {
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
				switch localName {
				case "solidFill":
					if sc.kind == xmlStart {
						inSolidFill = true
						depth++
					}
					continue
				case "sz":
					if v, ok := parseOMMLFiniteFloat(ommlAttrVal(sc)); ok && v > 0 {
						rp.FontSize = halfPtToPt(v)
						rp.HasSize = true
					}
				case "color":
					if tc, ok := sc.attrByLocal("themeColor"); ok {
						rp.ThemeColor = decodeXMLText(tc)
					}
					if tt, ok := sc.attrByLocal("themeTint"); ok {
						rp.ThemeTint = decodeXMLText(tt)
					}
					if ts, ok := sc.attrByLocal("themeShade"); ok {
						rp.ThemeShade = decodeXMLText(ts)
					}
					if c, ok := docxResolveWordColor(ommlAttrVal(sc), rp.ThemeColor, rp.ThemeTint, rp.ThemeShade, theme); ok {
						rp.Color = c
						rp.HasColor = true
					}
				case "rFonts":
					if tf := vmlAttrAny(sc, "w:asciiTheme", "asciiTheme", "w:hAnsiTheme", "hAnsiTheme", "w:eastAsiaTheme", "eastAsiaTheme", "w:cstheme", "cstheme"); tf != "" {
						rp.RawFontFamily = tf
						rp.FontFamily = ommlResolveThemeFontAlias(tf, theme)
					} else if fam := vmlAttrAny(sc, "w:ascii", "ascii", "w:hAnsi", "hAnsi", "w:eastAsia", "eastAsia", "w:cs", "cs"); fam != "" {
						rp.RawFontFamily = fam
						rp.FontFamily = ommlResolveThemeFontAlias(fam, theme)
					}
				case "latin", "ea", "cs":
					if tf := sc.attrValue("typeface"); tf != "" && (localName == "latin" || rp.RawFontFamily == "") {
						rp.RawFontFamily = tf
						rp.FontFamily = ommlResolveThemeFontAlias(tf, theme)
					}
				case "b":
					rp.Bold = ommlAttrBool(sc)
					rp.HasBold = true
				case "i":
					rp.Italic = ommlAttrBool(sc)
					rp.HasItalic = true
				case "u":
					uv := ommlAttrVal(sc)
					if uv == "" {
						uv = "single"
					}
					if !strings.EqualFold(uv, "none") {
						rp.Underline = uv
					} else {
						rp.Underline = ""
					}
				case "strike":
					rp.Strike = ommlAttrBool(sc)
				case "dstrike":
					rp.DoubleStrike = ommlAttrBool(sc)
				case "highlight":
					if hv := strings.ToLower(strings.TrimSpace(ommlAttrVal(sc))); hv != "" && hv != "none" {
						if rgb, ok := docxHighlightColors[hv]; ok {
							rp.Highlight = gfxgo.RGBA8(rgb[0], rgb[1], rgb[2], 255)
							rp.HasHighlight = true
							rp.HighlightName = hv
						}
					} else if sc.kind == xmlStart {
						inHighlight = true
					}
				case "shd":
					if fillRaw, ok := sc.attrByLocal("fill"); ok {
						if c, ok := parseHexRGB(decodeXMLText(fillRaw)); ok {
							rp.Highlight = c
							rp.HasHighlight = true
						}
					}
				}
			} else if depth == 2 && (inSolidFill || inHighlight) {
				switch localName {
				case "srgbClr", "schemeClr", "prstClr", "sysClr", "hslClr":
					spec := scanDMLColorElement(sc)
					if spec.Kind != dmlColorNone {
						effTh := theme
						if effTh == nil {
							effTh = builtinDefaultTheme
						}
						if inHighlight {
							specCopy := spec
							rp.HighlightSpec = &specCopy
							if c, ok := effTh.resolveColor(spec, clrMap, nil); ok {
								rp.Highlight = c
								rp.HasHighlight = true
							}
						} else {
							specCopy := spec
							rp.ColorSpec = &specCopy
							if spec.Kind == dmlColorScheme {
								rp.ThemeColor = spec.Scheme
							}
							if c, ok := effTh.resolveColor(spec, clrMap, nil); ok {
								rp.Color = c
								rp.HasColor = true
							}
						}
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		}
	}
}

// ommlResolveThemeFontAlias 将DrawingML与WordprocessingML主题字体别名解析为真实字体家族名
// 入参: alias 原始字体名或主题别名, theme 可选文档主题数据
// 返回: string 解析后的字体家族名
func ommlResolveThemeFontAlias(alias string, theme *themeData) string {
	if theme == nil || alias == "" {
		return alias
	}
	switch strings.ToLower(strings.TrimSpace(alias)) {
	case "+mj-lt", "majorascii", "majorhansi":
		if theme.MajorFont.Latin != "" {
			return theme.MajorFont.Latin
		}
	case "+mj-ea", "majoreastasia":
		if theme.MajorFont.EastAsia != "" {
			return theme.MajorFont.EastAsia
		}
		if theme.MajorFont.Latin != "" {
			return theme.MajorFont.Latin
		}
	case "+mj-cs", "majorbidi":
		if theme.MajorFont.ComplexScript != "" {
			return theme.MajorFont.ComplexScript
		}
		if theme.MajorFont.Latin != "" {
			return theme.MajorFont.Latin
		}
	case "+mn-lt", "minorascii", "minorhansi":
		if theme.MinorFont.Latin != "" {
			return theme.MinorFont.Latin
		}
	case "+mn-ea", "minoreastasia":
		if theme.MinorFont.EastAsia != "" {
			return theme.MinorFont.EastAsia
		}
		if theme.MinorFont.Latin != "" {
			return theme.MinorFont.Latin
		}
	case "+mn-cs", "minorbidi":
		if theme.MinorFont.ComplexScript != "" {
			return theme.MinorFont.ComplexScript
		}
		if theme.MinorFont.Latin != "" {
			return theme.MinorFont.Latin
		}
	}
	return alias
}

// ommlCloneColorSpec 复制dmlColorSpec指针并隔离其修饰切片
// 入参: s 源颜色规范指针
// 返回: *dmlColorSpec 克隆后的独立颜色规范指针
func ommlCloneColorSpec(s *dmlColorSpec) *dmlColorSpec {
	if s == nil {
		return nil
	}
	cp := *s
	if len(s.Mods) > 0 {
		cp.Mods = append([]dmlColorMod(nil), s.Mods...)
	}
	return &cp
}

// ommlCloneNode 深度克隆OMML语法树以在主题着色求值时隔离共享母版节点
// 入参: n 源OMML节点指针
// 返回: *ommlNode 克隆后的独立节点指针
func ommlCloneNode(n *ommlNode) *ommlNode {
	if n == nil {
		return nil
	}
	cp := *n
	cp.RunProps.ColorSpec = ommlCloneColorSpec(n.RunProps.ColorSpec)
	cp.RunProps.HighlightSpec = ommlCloneColorSpec(n.RunProps.HighlightSpec)
	if n.CtrlProps != nil {
		ctrl := *n.CtrlProps
		ctrl.ColorSpec = ommlCloneColorSpec(n.CtrlProps.ColorSpec)
		ctrl.HighlightSpec = ommlCloneColorSpec(n.CtrlProps.HighlightSpec)
		cp.CtrlProps = &ctrl
	}
	if len(n.Children) > 0 {
		cp.Children = make([]*ommlNode, len(n.Children))
		for i, ch := range n.Children {
			cp.Children[i] = ommlCloneNode(ch)
		}
	}
	if len(n.ColAligns) > 0 {
		cp.ColAligns = append([]string(nil), n.ColAligns...)
	}
	if len(n.ColSpans) > 0 {
		cp.ColSpans = append([]ommlMatrixColSpan(nil), n.ColSpans...)
	}
	cp.Num = ommlCloneNode(n.Num)
	cp.Den = ommlCloneNode(n.Den)
	cp.Deg = ommlCloneNode(n.Deg)
	cp.Base = ommlCloneNode(n.Base)
	cp.Sub = ommlCloneNode(n.Sub)
	cp.Sup = ommlCloneNode(n.Sup)
	cp.Lim = ommlCloneNode(n.Lim)
	cp.FuncName = ommlCloneNode(n.FuncName)
	return &cp
}

// ommlApplyThemeToRunProps 使用幻灯片真实主题与颜色映射表重新求值数学文本样式的颜色修饰链与主题字体别名
// 入参: rp 待更新的数学文本样式指针, theme 文档主题数据, clrMap 颜色映射表
func ommlApplyThemeToRunProps(rp *ommlRunProps, theme *themeData, clrMap map[string]string) {
	if rp == nil {
		return
	}
	effTh := theme
	if effTh == nil {
		effTh = builtinDefaultTheme
	}
	if rp.ColorSpec != nil && rp.ColorSpec.Kind != dmlColorNone {
		if c, ok := effTh.resolveColor(*rp.ColorSpec, clrMap, nil); ok {
			rp.Color = c
			rp.HasColor = true
		}
	} else if rp.ThemeColor != "" {
		if c, ok := docxResolveWordColor("", rp.ThemeColor, rp.ThemeTint, rp.ThemeShade, effTh); ok {
			rp.Color = c
			rp.HasColor = true
		} else {
			spec := dmlColorSpec{Kind: dmlColorScheme, Scheme: rp.ThemeColor}
			if c, ok := effTh.resolveColor(spec, clrMap, nil); ok {
				rp.Color = c
				rp.HasColor = true
			}
		}
	}
	if rp.HighlightSpec != nil && rp.HighlightSpec.Kind != dmlColorNone {
		if c, ok := effTh.resolveColor(*rp.HighlightSpec, clrMap, nil); ok {
			rp.Highlight = c
			rp.HasHighlight = true
		}
	}
	if rp.RawFontFamily != "" {
		rp.FontFamily = ommlResolveThemeFontAlias(rp.RawFontFamily, effTh)
	} else if rp.FontFamily != "" {
		rp.FontFamily = ommlResolveThemeFontAlias(rp.FontFamily, effTh)
	}
}

// ommlBindThemeNode 为OMML语法树克隆并绑定指定文档主题字体与配色方案（零副作用修改原节点）
// 入参: n 源OMML节点指针, theme 文档主题数据
// 返回: *ommlNode 绑定主题后的OMML节点指针
func ommlBindThemeNode(n *ommlNode, theme *themeData) *ommlNode {
	if n == nil || theme == nil {
		return n
	}
	cp := ommlCloneNode(n)
	ommlResolveNodeTheme(cp, theme, nil)
	return cp
}

// ommlResolveNodeTheme 递归将OMML语法树中的所有颜色修饰链与主题字体别名按真实主题与clrMap求值
// 入参: n 待求值的OMML节点指针, theme 文档主题数据, clrMap 颜色映射表
func ommlResolveNodeTheme(n *ommlNode, theme *themeData, clrMap map[string]string) {
	if n == nil {
		return
	}
	ommlApplyThemeToRunProps(&n.RunProps, theme, clrMap)
	if n.CtrlProps != nil {
		ommlApplyThemeToRunProps(n.CtrlProps, theme, clrMap)
	}
	for _, ch := range n.Children {
		ommlResolveNodeTheme(ch, theme, clrMap)
	}
	ommlResolveNodeTheme(n.Num, theme, clrMap)
	ommlResolveNodeTheme(n.Den, theme, clrMap)
	ommlResolveNodeTheme(n.Deg, theme, clrMap)
	ommlResolveNodeTheme(n.Base, theme, clrMap)
	ommlResolveNodeTheme(n.Sub, theme, clrMap)
	ommlResolveNodeTheme(n.Sup, theme, clrMap)
	ommlResolveNodeTheme(n.Lim, theme, clrMap)
	ommlResolveNodeTheme(n.FuncName, theme, clrMap)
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
								switch string(sc.local) {
								case "type":
									if v := ommlAttrVal(sc); v != "" {
										n.FracType = v
									}
								case "ctrlPr":
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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
								switch string(sc.local) {
								case "degHide":
									n.DegHide = ommlAttrBool(sc)
								case "ctrlPr":
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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
				case "sSupPr", "sSubPr", "sSubSupPr", "sPrePr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								if sc.isLocal("ctrlPr") {
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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
										n.HasLimLoc = true
									}
								case "grow":
									n.Grow = ommlAttrBool(sc)
									n.HasGrow = true
								case "subHide":
									n.SubHide = ommlAttrBool(sc)
								case "supHide":
									n.SupHide = ommlAttrBool(sc)
								case "ctrlPr":
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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
								case "shp":
									if v := ommlAttrVal(sc); v != "" {
										n.DelimShape = v
									}
								case "ctrlPr":
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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

// parseOMMLMatrixCol 解析单个<m:mc>矩阵列定义（兼容自闭合标签与mc:AlternateContent嵌套）
// 入参: sc 位于<m:mc>的XML流式扫描器, parseDepth 当前递归深度
// 返回: ommlMatrixColSpan 解析出的列游程定义
func parseOMMLMatrixCol(sc *xmlScanner, parseDepth int) ommlMatrixColSpan {
	sp := ommlMatrixColSpan{Count: 1, JC: "center"}
	if sc.kind != xmlStart {
		return sp
	}
	var scanMC func(s *xmlScanner, stopDepth int, acDepth int)
	scanMC = func(s *xmlScanner, stopDepth int, acDepth int) {
		for s.next() {
			if s.kind == xmlEnd && s.depth == stopDepth {
				return
			}
			if s.depth < stopDepth {
				return
			}
			if s.kind != xmlStart && s.kind != xmlSelfClose {
				continue
			}
			switch string(s.local) {
			case "AlternateContent":
				if s.kind == xmlStart {
					if lim := ommlScannerMaxDepth(s); lim == 0 || acDepth < lim {
						s.scanAlternateContent(nil, func(b *xmlScanner) {
							scanMC(b, b.depth, acDepth+1)
						})
					} else {
						s.skipElement()
					}
				}
			case "count":
				if v, err := strconv.Atoi(strings.TrimSpace(ommlAttrVal(s))); err == nil && v > 0 {
					sp.Count = v
				}
			case "mcJc":
				if v := ommlAttrVal(s); v != "" {
					sp.JC = v
				}
			}
		}
	}
	scanMC(sc, sc.depth, parseDepth)
	return sp
}

// parseOMMLMatrixProps 解析<m:mPr>矩阵属性及嵌套列定义（兼容自闭合mc与mc:AlternateContent包裹）
// 入参: sc 位于<m:mPr>的XML流式扫描器, n 目标矩阵节点, parseDepth 当前递归深度
func parseOMMLMatrixProps(sc *xmlScanner, n *ommlNode, parseDepth int) {
	if sc.kind != xmlStart {
		return
	}
	var scanProps func(s *xmlScanner, stopDepth int, acDepth int)
	scanProps = func(s *xmlScanner, stopDepth int, acDepth int) {
		for s.next() {
			if s.kind == xmlEnd && s.depth == stopDepth {
				return
			}
			if s.depth < stopDepth {
				return
			}
			if s.kind != xmlStart && s.kind != xmlSelfClose {
				continue
			}
			switch string(s.local) {
			case "AlternateContent":
				if s.kind == xmlStart {
					if lim := ommlScannerMaxDepth(s); lim == 0 || acDepth < lim {
						s.scanAlternateContent(nil, func(b *xmlScanner) {
							scanProps(b, b.depth, acDepth+1)
						})
					} else {
						s.skipElement()
					}
				}
			case "baseJc":
				if v := ommlAttrVal(s); v != "" {
					n.BaseJc = v
				}
			case "plcHide":
				n.PlcHide = ommlAttrBool(s)
			case "rSpRule":
				if v, err := strconv.Atoi(strings.TrimSpace(ommlAttrVal(s))); err == nil {
					n.RowSpaceRule = v
					n.HasRowSpaceRule = true
				}
			case "cGpRule":
				if v, err := strconv.Atoi(strings.TrimSpace(ommlAttrVal(s))); err == nil {
					n.ColGapRule = v
					n.HasColGapRule = true
				}
			case "cGp":
				if v, ok := parseOMMLFiniteFloat(ommlAttrVal(s)); ok && v >= 0 {
					n.ColGap = v
				}
			case "rSp":
				if v, ok := parseOMMLFiniteFloat(ommlAttrVal(s)); ok && v > 0 {
					n.RowSpace = twipsToPt(v)
				}
			case "cSp":
				if v, ok := parseOMMLFiniteFloat(ommlAttrVal(s)); ok && v > 0 {
					n.ColSpace = twipsToPt(v)
				}
			case "mc":
				n.ColSpans = append(n.ColSpans, parseOMMLMatrixCol(s, acDepth))
			case "ctrlPr":
				n.CtrlProps = parseOMMLCtrlPr(s)
			}
		}
	}
	scanProps(sc, sc.depth, parseDepth)
}

// parseOMMLMatrix 解析<m:m>矩阵及游程编码列对齐属性（不展开畸形超大count防OOM）
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的矩阵节点
func parseOMMLMatrix(sc *xmlScanner, parseDepth int) *ommlNode {
	n := &ommlNode{Kind: ommlKindMatrix}
	if sc.kind != xmlStart {
		return n
	}
	maxCols := 0
	var scanMatrix func(s *xmlScanner, stopDepth int, acDepth int)
	scanMatrix = func(s *xmlScanner, stopDepth int, acDepth int) {
		for s.next() {
			if s.kind == xmlEnd && s.depth == stopDepth {
				return
			}
			if s.depth < stopDepth {
				return
			}
			if s.depth != stopDepth+1 || (s.kind != xmlStart && s.kind != xmlSelfClose) {
				continue
			}
			switch string(s.local) {
			case "AlternateContent":
				if s.kind == xmlStart {
					if lim := ommlScannerMaxDepth(s); lim == 0 || acDepth < lim {
						s.scanAlternateContent(nil, func(b *xmlScanner) {
							scanMatrix(b, b.depth, acDepth+1)
						})
					} else {
						s.skipElement()
					}
				}
			case "mPr":
				parseOMMLMatrixProps(s, n, acDepth)
			case "mr":
				row := &ommlNode{Kind: ommlKindMatrixRow}
				if s.kind == xmlStart {
					rD := 1
					for rD > 0 && s.next() {
						switch s.kind {
						case xmlEnd:
							rD--
						case xmlStart, xmlSelfClose:
							if rD == 1 && s.isLocal("e") {
								row.Children = append(row.Children, parseOMMLArg(s, parseDepth))
								continue
							}
							if s.kind == xmlStart {
								rD++
							}
						}
					}
				}
				if len(row.Children) > maxCols {
					maxCols = len(row.Children)
				}
				n.Children = append(n.Children, row)
			}
		}
	}
	scanMatrix(sc, sc.depth, parseDepth)
	if maxCols > 0 && len(n.ColSpans) > 0 {
		n.ColAligns = make([]string, 0, maxCols)
		for _, sp := range n.ColSpans {
			rem := maxCols - len(n.ColAligns)
			if rem <= 0 {
				break
			}
			take := sp.Count
			if take > rem {
				take = rem
			}
			for k := 0; k < take; k++ {
				n.ColAligns = append(n.ColAligns, sp.JC)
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
								switch string(sc.local) {
								case "baseJc":
									if v := ommlAttrVal(sc); v != "" {
										n.BaseJc = v
									}
								case "maxDist":
									n.MaxDist = ommlAttrBool(sc)
								case "objDist":
									n.ObjDist = ommlAttrBool(sc)
								case "rSpRule":
									if v, err := strconv.Atoi(strings.TrimSpace(ommlAttrVal(sc))); err == nil {
										n.RowSpaceRule = v
										n.HasRowSpaceRule = true
									}
								case "rSp":
									if v, ok := parseOMMLFiniteFloat(ommlAttrVal(sc)); ok && v > 0 {
										n.RowSpace = twipsToPt(v)
									}
								case "ctrlPr":
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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
				case "funcPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								if sc.isLocal("ctrlPr") {
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
								}
								if sc.kind == xmlStart {
									prD++
								}
							}
						}
					}
					continue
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
				case "limLowPr", "limUppPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								if sc.isLocal("ctrlPr") {
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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
								switch string(sc.local) {
								case "chr":
									if v := ommlAttrVal(sc); v != "" {
										n.Chr = v
									}
								case "ctrlPr":
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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
								switch string(sc.local) {
								case "pos":
									if v := ommlAttrVal(sc); v != "" {
										n.Pos = v
									}
								case "ctrlPr":
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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

// parseOMMLGroupChr 解析<m:groupChr>水平大括号与分组符号结构
// 入参: sc XML流式扫描器, parseDepth 当前递归深度
// 返回: *ommlNode 解析出的水平分组符号节点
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
										n.HasPos = true
									}
								case "vertJc":
									if v := ommlAttrVal(sc); v != "" {
										n.VertJc = v
										n.HasVertJc = true
									}
								case "ctrlPr":
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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
	if !n.HasPos && (n.Chr == "\u23DE" || n.Chr == "\u23B4" || n.Chr == "\u23DC") {
		n.Pos = "top"
	}
	if !n.HasVertJc {
		if n.Pos == "top" {
			n.VertJc = "bot"
		} else {
			n.VertJc = "top"
		}
	}
	return n
}

// parseOMMLBox 解析<m:box>包装框及其<m:boxPr>完整属性(opEmu/noBreak/diff/brk/aln/ctrlPr)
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
			if depth == 1 {
				switch string(sc.local) {
				case "boxPr":
					if sc.kind == xmlStart {
						prD := 1
						for prD > 0 && sc.next() {
							switch sc.kind {
							case xmlEnd:
								prD--
							case xmlStart, xmlSelfClose:
								switch string(sc.local) {
								case "opEmu":
									n.OpEMU = ommlAttrBool(sc)
								case "noBreak":
									n.NoBreak = ommlAttrBool(sc)
								case "diff":
									n.Diff = ommlAttrBool(sc)
								case "brk":
									n.HasBrk = true
									n.BrkAlnAt = parseOMMLBrkAlnAt(sc)
								case "aln":
									n.HasAln = true
								case "ctrlPr":
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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
								case "ctrlPr":
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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
	n := &ommlNode{Kind: ommlKindPhant, Show: true}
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
									n.HasShow = true
								case "zeroWid":
									n.ZeroWid = ommlAttrBool(sc)
								case "zeroAsc":
									n.ZeroAsc = ommlAttrBool(sc)
								case "zeroDesc":
									n.ZeroDesc = ommlAttrBool(sc)
								case "ctrlPr":
									n.CtrlProps = parseOMMLCtrlPr(sc)
									continue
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
		if ch.Kind == ommlKindBreak || (ch.Kind == ommlKindRun && (ch.RunProps.Brk || strings.Contains(ch.Text, `\\`))) || (ch.Kind == ommlKindBox && ch.HasBrk) {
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
		if ch.Kind == ommlKindBox && ch.HasBrk {
			if len(lines[len(lines)-1].Children) > 0 {
				lines = append(lines, &ommlNode{Kind: ommlKindMath})
			}
			cp := *ch
			cp.HasBrk = false
			lines[len(lines)-1].Children = append(lines[len(lines)-1].Children, &cp)
			continue
		}
		if ch.Kind == ommlKindRun && ch.RunProps.Brk {
			if len(lines[len(lines)-1].Children) > 0 {
				lines = append(lines, &ommlNode{Kind: ommlKindMath})
			}
			cp := *ch
			cp.RunProps.Brk = false
			ch = &cp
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

// clampOMMLFontSize 校验OMML字号有限性并钳制至安全排版区间[0.5,4096]pt
// 入参: size 原始字号(pt)
// 返回: float64 归一化后的有效字号(pt)
func clampOMMLFontSize(size float64) float64 {
	if !isFiniteFloat(size) || size <= 0 {
		return ommlDefaultSizePt
	}
	if size < ommlMinFontSizePt {
		return ommlMinFontSizePt
	}
	if size > ommlMaxFontSizePt {
		return ommlMaxFontSizePt
	}
	return size
}

// clampOMMLScale 校验OMML相对缩放因子有限性并钳制至安全区间
// 入参: scale 原始缩放系数
// 返回: float64 归一化后的有效缩放系数
func clampOMMLScale(scale float64) float64 {
	if !isFiniteFloat(scale) || scale <= 0 {
		return 1.0
	}
	if scale < ommlMinScale {
		return ommlMinScale
	}
	if scale > ommlMaxScale {
		return ommlMaxScale
	}
	return scale
}

// ommlSubCtx 基于父排版上下文按比例缩减字号并累积嵌套缩放系数（受最小字号保护）
// 入参: ctx 父级公式排版上下文, ratio 子级字号缩放比例
// 返回: ommlLayoutCtx 生成的子级排版上下文
func ommlSubCtx(ctx ommlLayoutCtx, ratio float64) ommlLayoutCtx {
	sub := ctx
	sc := clampOMMLScale(ctx.scale)
	r := ratio
	if !isFiniteFloat(r) || r <= 0 {
		r = ommlScriptScale
	}
	sub.scale = clampOMMLScale(sc * r)
	sub.fontSize = clampOMMLFontSize(math.Max(clampOMMLFontSize(ctx.fontSize)*r, ommlMinScriptSizePt))
	sub.depth = ctx.depth + 1
	return sub
}

// ommlEffectiveMathFont 返回当前排版上下文的有效数学字体族名
// 入参: ctx 公式排版上下文
// 返回: string 生效的数学字体族名
func ommlEffectiveMathFont(ctx ommlLayoutCtx) string {
	if ctx.props != nil && ctx.props.MathFont != "" {
		return ctx.props.MathFont
	}
	return ommlDefaultFont
}

// ommlNewLayoutCtx 构造OMML排版上下文并尝试从数学字体加载OpenType MATH表常量
// 入参: fonts 字体目录, fontSize 基准字号(pt), scale 相对顶层缩放比例, color 默认文字颜色, props 文档级数学属性
// 返回: ommlLayoutCtx 初始化完成的排版上下文
func ommlNewLayoutCtx(fonts *fontCatalog, fontSize, scale float64, color gfxgo.Color, props *WordMathProperties) ommlLayoutCtx {
	ctx := ommlLayoutCtx{fonts: fonts, fontSize: clampOMMLFontSize(fontSize), scale: clampOMMLScale(scale), color: color, props: props}
	if fonts != nil {
		if face := fonts.resolveFace(ommlEffectiveMathFont(ctx), false, false); face != nil {
			if mc := face.MathConstants(); mc != nil {
				if upm := face.UnitsPerEm(); upm > 0 {
					ctx.mathFace = face
					ctx.mathConst = mc
					ctx.mathUPM = upm
				}
			}
		}
	}
	return ctx
}

// ommlMathUnitPt 将OpenType MATH表设计单位度量按当前字号换算为pt值
// 入参: ctx 公式排版上下文, designVal 设计单位数值
// 返回: float64 换算后的pt值
func ommlMathUnitPt(ctx ommlLayoutCtx, designVal int16) float64 {
	if ctx.mathUPM <= 0 {
		return 0
	}
	return float64(designVal) * ctx.fontSize / ctx.mathUPM
}

// ommlAxisHeight 返回当前字号下的数学轴相对基线高度（优先使用MATH表AxisHeight）
// 入参: ctx 公式排版上下文
// 返回: float64 数学轴高度(pt)
func ommlAxisHeight(ctx ommlLayoutCtx) float64 {
	if ctx.mathConst != nil && ctx.mathConst.AxisHeight > 0 {
		return ommlMathUnitPt(ctx, ctx.mathConst.AxisHeight)
	}
	return ctx.fontSize * ommlAxisRatio
}

// ommlFracRuleThickness 返回分数线线宽（优先使用MATH表FractionRuleThickness）
// 入参: ctx 公式排版上下文
// 返回: float64 分数线线宽(pt)
func ommlFracRuleThickness(ctx ommlLayoutCtx) float64 {
	if ctx.mathConst != nil && ctx.mathConst.FractionRuleThickness > 0 {
		return math.Max(ommlMathUnitPt(ctx, ctx.mathConst.FractionRuleThickness), ommlMinRuleThickPt)
	}
	return ommlRuleThickness(ctx.fontSize)
}

// ommlFracGaps 返回分子与分母相对分数线的最小垂直间距（优先使用MATH表常量）
// 入参: ctx 公式排版上下文
// 返回: float64 分子与分数线间距(pt), float64 分母与分数线间距(pt)
func ommlFracGaps(ctx ommlLayoutCtx) (numGap, denGap float64) {
	defGap := math.Max(ctx.fontSize*0.13, 1.5)
	if ctx.mathConst == nil {
		return defGap, defGap
	}
	numVal := ctx.mathConst.FractionNumeratorGapMin
	denVal := ctx.mathConst.FractionDenominatorGapMin
	if ctx.depth == 0 {
		if ctx.mathConst.FractionNumDisplayStyleGapMin > 0 {
			numVal = ctx.mathConst.FractionNumDisplayStyleGapMin
		}
		if ctx.mathConst.FractionDenomDisplayStyleGapMin > 0 {
			denVal = ctx.mathConst.FractionDenomDisplayStyleGapMin
		}
	}
	numGap, denGap = defGap, defGap
	if numVal > 0 {
		numGap = math.Max(ommlMathUnitPt(ctx, numVal), 1.0)
	}
	if denVal > 0 {
		denGap = math.Max(ommlMathUnitPt(ctx, denVal), 1.0)
	}
	return numGap, denGap
}

// ommlScriptScaleFactor 返回当前嵌套深度对应的上下标缩放比例（优先使用MATH表百分比常量）
// 入参: ctx 公式排版上下文
// 返回: float64 上下标相对字号比例
func ommlScriptScaleFactor(ctx ommlLayoutCtx) float64 {
	if ctx.mathConst != nil {
		if ctx.depth == 0 && ctx.mathConst.ScriptPercentScaleDown > 0 {
			r := float64(ctx.mathConst.ScriptPercentScaleDown) / 100.0
			if r >= 0.50 && r <= 0.90 {
				return r
			}
		}
		if ctx.depth > 0 && ctx.mathConst.ScriptScriptPercentScaleDown > 0 && ctx.mathConst.ScriptPercentScaleDown > 0 {
			r := float64(ctx.mathConst.ScriptScriptPercentScaleDown) / float64(ctx.mathConst.ScriptPercentScaleDown)
			if r >= 0.50 && r <= 0.90 {
				return r
			}
		}
	}
	return ommlScriptScale
}

// ommlRadicalMetrics 返回根号顶线间距与根号线宽（优先使用MATH表常量）
// 入参: ctx 公式排版上下文
// 返回: float64 被开方体到顶线垂直间距(pt), float64 根号线宽(pt)
func ommlRadicalMetrics(ctx ommlLayoutCtx) (topGap, thick float64) {
	topGap = math.Max(ctx.fontSize*0.14, 1.4)
	thick = ommlRuleThickness(ctx.fontSize)
	if ctx.mathConst == nil {
		return topGap, thick
	}
	gv := ctx.mathConst.RadicalVerticalGap
	if ctx.depth == 0 && ctx.mathConst.RadicalDisplayStyleVerticalGap > 0 {
		gv = ctx.mathConst.RadicalDisplayStyleVerticalGap
	}
	if gv > 0 {
		topGap = math.Max(ommlMathUnitPt(ctx, gv), 1.0)
	}
	if ctx.mathConst.RadicalRuleThickness > 0 {
		thick = math.Max(ommlMathUnitPt(ctx, ctx.mathConst.RadicalRuleThickness), ommlMinRuleThickPt)
	}
	return topGap, thick
}

// ommlBarMetrics 返回上下横线的垂直间距与线宽（优先使用MATH表常量）
// 入参: ctx 公式排版上下文, isBot 是否为下横线
// 返回: float64 垂直间距(pt), float64 横线线宽(pt)
func ommlBarMetrics(ctx ommlLayoutCtx, isBot bool) (gap, thick float64) {
	gap = math.Max(ctx.fontSize*0.12, 1.2)
	thick = ommlRuleThickness(ctx.fontSize)
	if ctx.mathConst == nil {
		return gap, thick
	}
	if isBot {
		if ctx.mathConst.UnderbarVerticalGap > 0 {
			gap = math.Max(ommlMathUnitPt(ctx, ctx.mathConst.UnderbarVerticalGap), 0.9)
		}
		if ctx.mathConst.UnderbarRuleThickness > 0 {
			thick = math.Max(ommlMathUnitPt(ctx, ctx.mathConst.UnderbarRuleThickness), ommlMinRuleThickPt)
		}
		return gap, thick
	}
	if ctx.mathConst.OverbarVerticalGap > 0 {
		gap = math.Max(ommlMathUnitPt(ctx, ctx.mathConst.OverbarVerticalGap), 0.9)
	}
	if ctx.mathConst.OverbarRuleThickness > 0 {
		thick = math.Max(ommlMathUnitPt(ctx, ctx.mathConst.OverbarRuleThickness), ommlMinRuleThickPt)
	}
	return gap, thick
}

// ommlLimitGaps 返回上限与下限垂直间距（优先使用MATH表UpperLimitGapMin/LowerLimitGapMin）
// 入参: ctx 公式排版上下文
// 返回: float64 上限间距(pt), float64 下限间距(pt)
func ommlLimitGaps(ctx ommlLayoutCtx) (uppGap, lowGap float64) {
	defGap := ctx.fontSize * 0.08
	if ctx.mathConst == nil {
		return defGap, defGap
	}
	uppGap, lowGap = defGap, defGap
	if ctx.mathConst.UpperLimitGapMin > 0 {
		uppGap = math.Max(ommlMathUnitPt(ctx, ctx.mathConst.UpperLimitGapMin), 0.6)
	}
	if ctx.mathConst.LowerLimitGapMin > 0 {
		lowGap = math.Max(ommlMathUnitPt(ctx, ctx.mathConst.LowerLimitGapMin), 0.6)
	}
	return uppGap, lowGap
}

// ommlNaryItalicsCorrection 查询大运算符在指定字号下的OpenType MATH斜体校正水平偏移
// 入参: ctx 公式排版上下文, chr 运算符字符, opSize 运算符实际字号(pt)
// 返回: float64 斜体校正水平偏移(pt)
func ommlNaryItalicsCorrection(ctx ommlLayoutCtx, chr string, opSize float64) float64 {
	if ctx.mathFace == nil || ctx.mathUPM <= 0 || chr == "" {
		return 0
	}
	r, _ := utf8.DecodeRuneInString(chr)
	gid, ok := ctx.mathFace.GlyphID(r)
	if !ok || gid == 0 {
		return 0
	}
	ic, okIC := ctx.mathFace.MathItalicsCorrection(gid)
	if !okIC || ic <= 0 {
		return 0
	}
	return float64(ic) * opSize / ctx.mathUPM
}

// ommlTopAccentCenterX 返回重音标中心横坐标（单字符基座优先查询MATH表MathTopAccentAttachment）
// 入参: ctx 公式排版上下文, base 被修饰基座节点, boxW 基座外包宽度, baseDX 基座水平居中偏移
// 返回: float64 重音符号中心横坐标
func ommlTopAccentCenterX(ctx ommlLayoutCtx, base *ommlNode, boxW, baseDX float64) float64 {
	xm := boxW * 0.5
	if ctx.mathFace == nil || ctx.mathUPM <= 0 || base == nil {
		return xm
	}
	txt := strings.TrimSpace(ommlExtractPlainText(base))
	if utf8.RuneCountInString(txt) != 1 {
		return xm
	}
	r, _ := utf8.DecodeRuneInString(txt)
	gid, ok := ctx.mathFace.GlyphID(r)
	if !ok || gid == 0 {
		return xm
	}
	att, okAtt := ctx.mathFace.MathTopAccentAttachment(gid)
	if !okAtt || att <= 0 {
		return xm
	}
	ax := baseDX + ommlMathUnitPt(ctx, att)
	if ax >= boxW*0.18 && ax <= boxW*0.82 {
		return ax
	}
	return xm
}

// ommlCalcStackTopY 按m:baseJc属性计算矩阵或方程组垂直堆叠的顶部相对基线坐标
// 入参: baseJc 垂直基线对齐模式(top/center/bot), axis 数学轴高度, totalH 堆叠总高度, firstAsc 首行上升高度, lastDesc 末行下降深度
// 返回: float64 堆叠顶部相对外部基线y=0的纵坐标
func ommlCalcStackTopY(baseJc string, axis, totalH, firstAsc, lastDesc float64) float64 {
	switch baseJc {
	case "top":
		return -firstAsc
	case "bot":
		return -(totalH - lastDesc)
	default:
		return -axis - totalH*0.5
	}
}

// isOMMLBreakOpRune 判断码点是否为允许块级公式自动折行的顶层二元或关系运算符
// 入参: r 待判断的Unicode码点
// 返回: bool 是否为可折行二元或关系运算符
func isOMMLBreakOpRune(r rune) bool {
	switch r {
	case '+', '-', '\u2212', '=', '<', '>', '\u2264', '\u2265', '\u2260', '\u00D7', '\u00B7', '\u22C5',
		'\u00B1', '\u2213', '\u2248', '\u2261', '\u2192', '\u21D2', '\u21D4':
		return true
	}
	return false
}

// ommlIsUnaryBreakOp 判断码点在表达式首部或紧随运算符后是否表现为一元正负号
// 入参: r 待判断的Unicode码点
// 返回: bool 是否可能作为一元正负号
func ommlIsUnaryBreakOp(r rune) bool {
	return r == '+' || r == '-' || r == '\u2212' || r == '\u00B1' || r == '\u2213'
}

// splitOMMLTopLevelTokens 将单行oMath的顶层子节点切分为供自动折行测量的原子片段与可断点序列
// 入参: node 单行公式节点, ctx 公式排版上下文
// 返回: []ommlWrapToken 原子片段切片
func splitOMMLTopLevelTokens(node *ommlNode, ctx ommlLayoutCtx) []ommlWrapToken {
	if node == nil || (node.Kind != ommlKindMath && node.Kind != ommlKindArg) || len(node.Children) == 0 {
		return nil
	}
	mCtx := ctx
	mCtx.measureOnly = true
	tokens := make([]ommlWrapToken, 0, len(node.Children)*2)
	prevWasOperand := false
	appendNodeToken := func(nd *ommlNode, isOp bool, opRune rune) {
		w := layoutOMMLNode(nd, mCtx).W
		tokens = append(tokens, ommlWrapToken{node: nd, isOp: isOp, opRune: opRune, w: w})
		if isOp {
			prevWasOperand = false
		} else if nd.Kind != ommlKindRun || strings.TrimSpace(nd.Text) != "" {
			prevWasOperand = true
		}
	}
	for _, ch := range node.Children {
		if ch.Kind == ommlKindBox && ch.NoBreak {
			appendNodeToken(ch, false, 0)
			continue
		}
		if ch.Kind != ommlKindRun || ch.RunProps.Nor || ch.RunProps.Lit {
			appendNodeToken(ch, false, 0)
			continue
		}
		var seg strings.Builder
		flushSeg := func() {
			if seg.Len() == 0 {
				return
			}
			cp := *ch
			cp.Text = seg.String()
			seg.Reset()
			appendNodeToken(&cp, false, 0)
		}
		for _, r := range ch.Text {
			if isOMMLBreakOpRune(r) {
				if seg.Len() > 0 {
					flushSeg()
				}
				if !prevWasOperand && ommlIsUnaryBreakOp(r) {
					seg.WriteRune(r)
					continue
				}
				cp := *ch
				cp.Text = string(r)
				appendNodeToken(&cp, true, r)
				continue
			}
			seg.WriteRune(r)
		}
		flushSeg()
	}
	return tokens
}

// ommlMakeRepeatSubTokens 按m:brkBinSub规则为重复断行的减号运算符生成行尾与行首节点副本
// 入参: opNode 原始运算符节点, opRune 运算符码点, brkBinSub 减号重复规则(--/-+/+-)
// 返回: *ommlNode 上一行行尾运算符节点, *ommlNode 下一行行首运算符节点
func ommlMakeRepeatSubTokens(opNode *ommlNode, opRune rune, brkBinSub string) (*ommlNode, *ommlNode) {
	endCopy := *opNode
	startCopy := *opNode
	if opRune == '-' || opRune == '\u2212' {
		minusStr := opNode.Text
		switch brkBinSub {
		case "-+":
			endCopy.Text = minusStr
			startCopy.Text = "+"
		case "+-":
			endCopy.Text = "+"
			startCopy.Text = minusStr
		default:
			endCopy.Text = minusStr
			startCopy.Text = minusStr
		}
	}
	return &endCopy, &startCopy
}

// ommlBuildLineFromTokens 将token区间与可选首尾重复运算符组装为单个ommlKindMath节点
// 入参: prefix 可选行首前缀运算符节点, toks 原子片段切片, suffix 可选行尾后缀运算符节点
// 返回: *ommlNode 组装完成的单行公式节点
func ommlBuildLineFromTokens(prefix *ommlNode, toks []ommlWrapToken, suffix *ommlNode) *ommlNode {
	kids := make([]*ommlNode, 0, len(toks)+2)
	if prefix != nil {
		kids = append(kids, prefix)
	}
	for _, tk := range toks {
		kids = append(kids, tk.node)
	}
	if suffix != nil {
		kids = append(kids, suffix)
	}
	return &ommlNode{Kind: ommlKindMath, Children: kids}
}

// wrapOMMLMathLine 按m:brkBin与m:brkBinSub规则在顶层二元或关系运算符处将超宽块级公式自动折行
// 入参: node 单行公式节点, ctx 公式排版上下文, maxWidth 首行最大可用宽度, contAvailW 续行最大可用宽度
// 返回: []ommlWrappedLine 折行后的公式行切片，若无可断点返回nil
func wrapOMMLMathLine(node *ommlNode, ctx ommlLayoutCtx, maxWidth, contAvailW float64) []ommlWrappedLine {
	tokens := splitOMMLTopLevelTokens(node, ctx)
	if len(tokens) < 3 {
		return nil
	}
	brkBin := "before"
	brkBinSub := "--"
	if ctx.props != nil {
		if ctx.props.BreakBinary != "" {
			brkBin = ctx.props.BreakBinary
		}
		if ctx.props.BreakBinarySubtraction != "" {
			brkBinSub = ctx.props.BreakBinarySubtraction
		}
	}
	var lines []ommlWrappedLine
	start := 0
	var pendingPrefix *ommlNode
	pendingPrefixW := 0.0
	for start < len(tokens) {
		isCont := len(lines) > 0
		avail := maxWidth
		if isCont {
			avail = contAvailW
		}
		curW := pendingPrefixW
		lastBreakIdx := -1
		exceeded := false
		for i := start; i < len(tokens); i++ {
			tk := tokens[i]
			nextW := curW + tk.w
			if nextW > avail && i > start {
				exceeded = true
				break
			}
			curW = nextW
			if tk.isOp && i > start && i+1 < len(tokens) {
				if brkBin == "before" {
					lastBreakIdx = i
				} else if nextW <= avail {
					lastBreakIdx = i
				}
			}
		}
		if !exceeded {
			lines = append(lines, ommlWrappedLine{
				node:   ommlBuildLineFromTokens(pendingPrefix, tokens[start:], nil),
				isCont: isCont,
			})
			break
		}
		breakIdx := lastBreakIdx
		if breakIdx < 0 {
			for j := start + 1; j+1 < len(tokens); j++ {
				if tokens[j].isOp {
					breakIdx = j
					break
				}
			}
		}
		if breakIdx < 0 {
			if len(lines) == 0 {
				return nil
			}
			lines = append(lines, ommlWrappedLine{
				node:   ommlBuildLineFromTokens(pendingPrefix, tokens[start:], nil),
				isCont: isCont,
			})
			break
		}
		opTok := tokens[breakIdx]
		switch brkBin {
		case "after":
			lines = append(lines, ommlWrappedLine{
				node:   ommlBuildLineFromTokens(pendingPrefix, tokens[start:breakIdx+1], nil),
				isCont: isCont,
			})
			pendingPrefix = nil
			pendingPrefixW = 0
			start = breakIdx + 1
		case "repeat":
			endOp, startOp := ommlMakeRepeatSubTokens(opTok.node, opTok.opRune, brkBinSub)
			lines = append(lines, ommlWrappedLine{
				node:   ommlBuildLineFromTokens(pendingPrefix, tokens[start:breakIdx], endOp),
				isCont: isCont,
			})
			pendingPrefix = startOp
			mCtx := ctx
			mCtx.measureOnly = true
			pendingPrefixW = layoutOMMLNode(startOp, mCtx).W
			start = breakIdx + 1
		default:
			lines = append(lines, ommlWrappedLine{
				node:   ommlBuildLineFromTokens(pendingPrefix, tokens[start:breakIdx], nil),
				isCont: isCont,
			})
			pendingPrefix = nil
			pendingPrefixW = 0
			start = breakIdx
		}
	}
	if len(lines) < 2 {
		return nil
	}
	return lines
}

// measureOMML 测量OMML公式在指定字体与字号下的总宽度、基线上升高度与下降深度
// 入参: node 公式根节点, fonts 字体目录, fontSize 基准字号(pt), color 默认文字颜色
// 返回: float64 公式总宽度, float64 基线以上上升高度, float64 基线以下下降深度
func measureOMML(node *ommlNode, fonts *fontCatalog, fontSize float64, color gfxgo.Color) (width, ascent, descent float64) {
	return measureOMMLWithProps(node, fonts, fontSize, color, nil)
}

// measureOMMLWithProps 按文档级WordMathProperties以零图元纯测量模式计算OMML公式总宽与基线上下高度
// 入参: node 公式根节点, fonts 字体目录, fontSize 基准字号(pt), color 默认文字颜色, props 文档级数学属性
// 返回: float64 公式总宽度, float64 基线以上上升高度, float64 基线以下下降深度
func measureOMMLWithProps(node *ommlNode, fonts *fontCatalog, fontSize float64, color gfxgo.Color, props *WordMathProperties) (width, ascent, descent float64) {
	if node == nil {
		return 0, 0, 0
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
	}
	fontSize = clampOMMLFontSize(fontSize)
	ctx := ommlNewLayoutCtx(fonts, fontSize, 1.0, color, props)
	ctx.measureOnly = true
	box := layoutOMMLNode(node, ctx)
	return box.W, box.Asc, box.Desc
}

// layoutOMMLBoxWithProps 按文档级WordMathProperties与最大可用宽度一次性排版OMML公式并返回相对原点盒子
// 入参: node 公式根节点, fonts 字体目录, fontSize 基准字号(pt), color 默认颜色, maxWidth 最大可用宽度(0表示不限), props 文档级数学属性
// 返回: ommlBoxLayout 排版后的公式盒子
func layoutOMMLBoxWithProps(node *ommlNode, fonts *fontCatalog, fontSize float64, color gfxgo.Color, maxWidth float64, props *WordMathProperties) ommlBoxLayout {
	if node == nil {
		return ommlBoxLayout{}
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
	}
	fontSize = clampOMMLFontSize(fontSize)
	if !isFiniteFloat(maxWidth) || maxWidth < 0 {
		maxWidth = 0
	}
	if node.Kind == ommlKindMathPara {
		elems, w, asc, desc := renderOMMLMathPara(node, fonts, 0, 0, fontSize, color, maxWidth, props)
		return ommlBoxLayout{W: w, Asc: asc, Desc: desc, Elems: elems}
	}
	box := layoutOMMLNode(node, ommlNewLayoutCtx(fonts, fontSize, 1.0, color, props))
	if maxWidth > 0 && box.W > maxWidth && box.W > 1e-6 {
		ratio := maxWidth / box.W
		scaledSize := math.Max(fontSize*ratio, ommlMinScriptSizePt)
		box = layoutOMMLNode(node, ommlNewLayoutCtx(fonts, scaledSize, scaledSize/fontSize, color, props))
	}
	return box
}

// renderOMMLBoxToScene 将已排好的ommlBoxLayout直接平移至目标坐标输出，免重复排版
// 入参: box 已排版的OMML公式盒子, x 起始横坐标, baselineY 基线纵坐标
// 返回: []SceneElement 平移定位后的场景元素切片, float64 公式总宽度, float64 基线上升高度, float64 基线下降深度
func renderOMMLBoxToScene(box ommlBoxLayout, x, baselineY float64) ([]SceneElement, float64, float64, float64) {
	return shiftOMMLElems(box.Elems, x, baselineY), box.W, box.Asc, box.Desc
}

// renderOMMLToSceneWithProps 按文档级WordMathProperties将OMML公式排版为精准定位的SceneElement切片
// 入参: node 公式根节点, fonts 字体目录, x 起始横坐标, baselineY 基线纵坐标, fontSize 基准字号(pt), color 默认颜色, maxWidth 最大可用宽度(0表示不限), props 文档级数学属性
// 返回: []SceneElement 排版生成的场景元素切片, float64 公式总宽度, float64 基线上升高度, float64 基线下降深度
func renderOMMLToSceneWithProps(node *ommlNode, fonts *fontCatalog, x, baselineY, fontSize float64, color gfxgo.Color, maxWidth float64, props *WordMathProperties) ([]SceneElement, float64, float64, float64) {
	if node == nil {
		return nil, 0, 0, 0
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
	}
	fontSize = clampOMMLFontSize(fontSize)
	if !isFiniteFloat(maxWidth) || maxWidth < 0 {
		maxWidth = 0
	}
	if node.Kind == ommlKindMathPara {
		return renderOMMLMathPara(node, fonts, x, baselineY, fontSize, color, maxWidth, props)
	}
	box := layoutOMMLBoxWithProps(node, fonts, fontSize, color, maxWidth, props)
	return renderOMMLBoxToScene(box, x, baselineY)
}

// layoutOMMLStackedLines 将多行公式节点按指定水平对齐方式垂直堆叠排版
// 入参: lines 公式行节点切片, jc 水平对齐方式(left/right/center), ctx 公式排版上下文
// 返回: ommlBoxLayout 垂直堆叠后的合并公式盒子
func layoutOMMLStackedLines(lines []*ommlNode, jc string, ctx ommlLayoutCtx) ommlBoxLayout {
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
			switch jc {
			case "right":
				dx = maxW - b.W
			case "left":
				dx = 0
			default:
				dx = (maxW - b.W) * 0.5
			}
		}
		if !ctx.measureOnly {
			out = append(out, shiftOMMLElems(b.Elems, dx, curY)...)
		}
		totalDesc = curY + b.Desc
		curY += b.Desc
	}
	return ommlBoxLayout{W: maxW, Asc: firstAsc, Desc: totalDesc, Elems: out}
}

// layoutOMMLMathPara 测量并排版单行或多行<m:oMathPara>块级公式返回真实合并宽度与逐行总高度
// 入参: node 块级公式段落节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的公式盒子结果
func layoutOMMLMathPara(node *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	return layoutOMMLStackedLines(expandOMMLMathParaLines(node), ommlResolveParaJC(node, ctx.props), ctx)
}

// ommlResolveParaJC 结合段落显式对齐与全局WordMathProperties解析块级公式水平对齐方式
// 入参: node 块级公式段落节点, props 文档级数学属性
// 返回: string 归一化后的对齐模式(left/right/center)
func ommlResolveParaJC(node *ommlNode, props *WordMathProperties) string {
	jc := node.JC
	if !node.HasJC && props != nil && props.DefaultAlign != "" {
		jc = props.DefaultAlign
	}
	switch jc {
	case "left", "right":
		return jc
	default:
		return "center"
	}
}

// ommlCalcWrapLayoutMetrics 按WordMathProperties计算续行缩进量与续行可用宽度
// 入参: fontSize 基准字号(pt), maxWidth 容器可用总宽度, props 文档级数学属性
// 返回: float64 续行缩进量, float64 续行最大可用宽度, bool 续行是否右对齐
func ommlCalcWrapLayoutMetrics(fontSize, maxWidth float64, props *WordMathProperties) (indent, contAvailW float64, wrapRight bool) {
	if props != nil && props.WrapRight {
		return 0, maxWidth, true
	}
	if props != nil && isFiniteFloat(props.WrapIndent) && props.WrapIndent > 0 {
		indent = math.Min(props.WrapIndent, maxWidth*0.45)
	} else {
		indent = math.Min(fontSize*1.5, maxWidth*0.25)
	}
	contAvailW = math.Max(maxWidth-indent, maxWidth*0.45)
	return indent, contAvailW, false
}

// measureOMMLWithPropsMaxWidth 按文档级WordMathProperties与最大可用宽度精确测量公式宽与折行后总高度
// 入参: node 公式根节点, fonts 字体目录, fontSize 基准字号(pt), color 默认文字颜色, maxWidth 最大可用宽度(0表示不限), props 文档级数学属性
// 返回: float64 公式总宽度, float64 首行基线以上上升高度, float64 首行基线以下总深度
func measureOMMLWithPropsMaxWidth(node *ommlNode, fonts *fontCatalog, fontSize float64, color gfxgo.Color, maxWidth float64, props *WordMathProperties) (width, ascent, descent float64) {
	if node == nil {
		return 0, 0, 0
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
	}
	fontSize = clampOMMLFontSize(fontSize)
	if !isFiniteFloat(maxWidth) || maxWidth < 0 {
		maxWidth = 0
	}
	if node.Kind == ommlKindMathPara {
		plines, maxW := layoutOMMLMathParaLinesEx(node, fonts, fontSize, color, maxWidth, props, true)
		if len(plines) == 0 {
			return 0, 0, 0
		}
		firstAsc := plines[0].box.Asc
		if plines[0].numBox != nil && plines[0].numBox.Asc > firstAsc {
			firstAsc = plines[0].numBox.Asc
		}
		curY := 0.0
		totalDesc := 0.0
		for i, pl := range plines {
			if i > 0 {
				curY += pl.box.Asc + pl.lineGap
			}
			lineDesc := (curY) + pl.box.Desc
			if pl.numBox != nil && pl.numBox.Desc > lineDesc {
				lineDesc = pl.numBox.Desc
			}
			if lineDesc > totalDesc {
				totalDesc = lineDesc
			}
			curY += pl.box.Desc
		}
		return maxW, firstAsc, totalDesc
	}
	mCtx := ommlNewLayoutCtx(fonts, fontSize, 1.0, color, props)
	mCtx.measureOnly = true
	box := layoutOMMLNode(node, mCtx)
	if maxWidth > 0 && box.W > maxWidth && box.W > 1e-6 {
		ratio := maxWidth / box.W
		scaledSize := math.Max(fontSize*ratio, ommlMinScriptSizePt)
		sCtx := ommlNewLayoutCtx(fonts, scaledSize, scaledSize/fontSize, color, props)
		sCtx.measureOnly = true
		box = layoutOMMLNode(node, sCtx)
	}
	return box.W, box.Asc, box.Desc
}

// wrapOMMLInlineMath 按首行剩余宽度与续行行宽在顶层运算符处拆分超宽行内公式，无法拆分返回nil
// 入参: node 行内公式节点, fonts 字体目录, fontSize 字号(pt), color 文字颜色, firstAvailW 首行剩余宽度, contAvailW 续行可用宽度, props 文档级数学属性
// 返回: []*ommlNode 拆分后的行内公式段切片，无需或无法拆分返回nil
func wrapOMMLInlineMath(node *ommlNode, fonts *fontCatalog, fontSize float64, color gfxgo.Color, firstAvailW, contAvailW float64, props *WordMathProperties) []*ommlNode {
	if node == nil || !isFiniteFloat(firstAvailW) || !isFiniteFloat(contAvailW) || firstAvailW <= 0 || contAvailW <= 0 {
		return nil
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
	}
	fontSize = clampOMMLFontSize(fontSize)
	target := node
	if node.Kind == ommlKindMathPara && len(node.Children) == 1 {
		target = node.Children[0]
	}
	ctx := ommlNewLayoutCtx(fonts, fontSize, 1.0, color, props)
	wrapped := wrapOMMLMathLine(target, ctx, firstAvailW, contAvailW)
	if len(wrapped) < 2 {
		return nil
	}
	out := make([]*ommlNode, 0, len(wrapped))
	for _, wl := range wrapped {
		if wl.node != nil {
			out = append(out, wl.node)
		}
	}
	if len(out) < 2 {
		return nil
	}
	return out
}

// layoutOMMLMathParaLines 按最大可用宽度展开、自动折行并排版块级公式的每一视觉行以支持精确测高与跨页拆分
// 入参: node 块级公式段落节点, fonts 字体目录, fontSize 基准字号(pt), color 默认颜色, maxWidth 最大可用宽度, props 文档级数学属性
// 返回: []ommlParaLineLayout 逐视觉行排版结果切片, float64 块级公式有效总宽度
func layoutOMMLMathParaLines(node *ommlNode, fonts *fontCatalog, fontSize float64, color gfxgo.Color, maxWidth float64, props *WordMathProperties) ([]ommlParaLineLayout, float64) {
	return layoutOMMLMathParaLinesEx(node, fonts, fontSize, color, maxWidth, props, false)
}

// layoutOMMLMathParaLinesEx 按可选纯测量模式展开、自动折行并排版块级公式的每一视觉行
// 入参: node 块级公式段落节点, fonts 字体目录, fontSize 基准字号(pt), color 默认颜色, maxWidth 最大可用宽度, props 文档级数学属性, measureOnly 是否跳过图元构建
// 返回: []ommlParaLineLayout 逐视觉行排版结果切片, float64 块级公式有效总宽度
func layoutOMMLMathParaLinesEx(node *ommlNode, fonts *fontCatalog, fontSize float64, color gfxgo.Color, maxWidth float64, props *WordMathProperties, measureOnly bool) ([]ommlParaLineLayout, float64) {
	lines := expandOMMLMathParaLines(node)
	if len(lines) == 0 {
		return nil, 0
	}
	if fonts == nil {
		fonts = getDefaultMetafileFonts()
	}
	fontSize = clampOMMLFontSize(fontSize)
	if !isFiniteFloat(maxWidth) || maxWidth < 0 {
		maxWidth = 0
	}
	lOff := 0.0
	effMaxW := maxWidth
	if props != nil && effMaxW > 0 {
		lM := math.Max(props.LeftMargin, 0)
		rM := math.Max(props.RightMargin, 0)
		if effMaxW > lM+rM+fontSize {
			lOff = lM
			effMaxW -= lM + rM
		}
	}
	paraJC := ommlResolveParaJC(node, props)
	baseCtx := ommlNewLayoutCtx(fonts, fontSize, 1.0, color, props)
	baseCtx.measureOnly = measureOnly
	probeCtx := baseCtx
	probeCtx.measureOnly = true
	lineGap := fontSize * 0.45
	layoutFit := func(nd *ommlNode, limit float64) ommlBoxLayout {
		b := layoutOMMLNode(nd, baseCtx)
		if limit > 0 && b.W > limit && b.W > 1e-6 {
			sc := math.Max(fontSize*(limit/b.W), ommlMinScriptSizePt)
			sCtx := ommlNewLayoutCtx(fonts, sc, sc/fontSize, color, props)
			sCtx.measureOnly = measureOnly
			b = layoutOMMLNode(nd, sCtx)
		}
		return b
	}
	if len(lines) == 1 {
		child := lines[0]
		mainNode, numNode := splitOMMLEquationNumber(child)
		if numNode != nil && effMaxW > 0 {
			mBox := layoutOMMLNode(mainNode, baseCtx)
			nBox := layoutOMMLNode(numNode, baseCtx)
			availMain := math.Max(effMaxW-nBox.W-fontSize, fontSize)
			numDX := lOff + effMaxW - nBox.W
			if mBox.W > availMain {
				indent, contAvailW, wrapRight := ommlCalcWrapLayoutMetrics(fontSize, availMain, props)
				if wrapped := wrapOMMLMathLine(mainNode, baseCtx, availMain, contAvailW); len(wrapped) > 1 {
					out := make([]ommlParaLineLayout, 0, len(wrapped))
					for i, wl := range wrapped {
						lim := availMain
						if wl.isCont {
							lim = contAvailW
						}
						b := layoutFit(wl.node, lim)
						dx := lOff
						if wl.isCont {
							if wrapRight {
								dx = lOff + math.Max(0, availMain-b.W)
							} else {
								dx = lOff + math.Min(indent, math.Max(0, availMain-b.W))
							}
						}
						pl := ommlParaLineLayout{box: b, dx: dx, lineGap: lineGap}
						if i == 0 {
							nb := nBox
							pl.numBox = &nb
							pl.numDX = numDX
						}
						out = append(out, pl)
					}
					return out, effMaxW
				}
				mBox = layoutFit(mainNode, availMain)
			}
			mainDX := lOff + (effMaxW-mBox.W)*0.5
			if mainDX-lOff+mBox.W+fontSize*0.5 > effMaxW-nBox.W {
				mainDX = lOff + math.Max(0, (availMain-mBox.W)*0.5)
			}
			nb := nBox
			return []ommlParaLineLayout{{box: mBox, dx: mainDX, lineGap: lineGap, numBox: &nb, numDX: numDX}}, effMaxW
		}
		box := layoutOMMLNode(child, baseCtx)
		if effMaxW > 0 && box.W > effMaxW {
			indent, contAvailW, wrapRight := ommlCalcWrapLayoutMetrics(fontSize, effMaxW, props)
			if wrapped := wrapOMMLMathLine(child, baseCtx, effMaxW, contAvailW); len(wrapped) > 1 {
				out := make([]ommlParaLineLayout, 0, len(wrapped))
				maxLineW := 0.0
				for _, wl := range wrapped {
					lim := effMaxW
					if wl.isCont {
						lim = contAvailW
					}
					b := layoutFit(wl.node, lim)
					dx := lOff
					if wl.isCont {
						if wrapRight {
							dx = lOff + math.Max(0, effMaxW-b.W)
						} else {
							dx = lOff + math.Min(indent, math.Max(0, effMaxW-b.W))
						}
					} else if effMaxW > b.W {
						switch paraJC {
						case "right":
							dx = lOff + effMaxW - b.W
						case "left":
							dx = lOff
						default:
							dx = lOff + (effMaxW-b.W)*0.5
						}
					}
					if endW := (dx - lOff) + b.W; endW > maxLineW {
						maxLineW = endW
					}
					out = append(out, ommlParaLineLayout{box: b, dx: dx, lineGap: lineGap})
				}
				return out, maxLineW
			}
			box = layoutFit(child, effMaxW)
		}
		dx := lOff
		if effMaxW > box.W {
			switch paraJC {
			case "right":
				dx = lOff + effMaxW - box.W
			case "left":
				dx = lOff
			default:
				dx = lOff + (effMaxW-box.W)*0.5
			}
		}
		return []ommlParaLineLayout{{box: box, dx: dx, lineGap: lineGap}}, box.W
	}
	indent, contAvailW, wrapRight := ommlCalcWrapLayoutMetrics(fontSize, effMaxW, props)
	expanded := make([]ommlWrappedLine, 0, len(lines))
	for _, ch := range lines {
		if effMaxW > 0 {
			if b := layoutOMMLNode(ch, probeCtx); b.W > effMaxW {
				if wrapped := wrapOMMLMathLine(ch, probeCtx, effMaxW, contAvailW); len(wrapped) > 1 {
					expanded = append(expanded, wrapped...)
					continue
				}
			}
		}
		expanded = append(expanded, ommlWrappedLine{node: ch, isCont: false})
	}
	boxes := make([]ommlBoxLayout, len(expanded))
	maxW := 0.0
	for i, wl := range expanded {
		lim := effMaxW
		if wl.isCont && effMaxW > 0 {
			lim = contAvailW
		}
		b := layoutFit(wl.node, lim)
		boxes[i] = b
		if b.W > maxW {
			maxW = b.W
		}
	}
	alignW := maxW
	if effMaxW > alignW {
		alignW = effMaxW
	}
	out := make([]ommlParaLineLayout, 0, len(boxes))
	for i, b := range boxes {
		dx := lOff
		if expanded[i].isCont {
			if wrapRight {
				dx = lOff + math.Max(0, alignW-b.W)
			} else {
				dx = lOff + math.Min(indent, math.Max(0, alignW-b.W))
			}
		} else if alignW > b.W {
			switch paraJC {
			case "right":
				dx = lOff + alignW - b.W
			case "left":
				dx = lOff
			default:
				dx = lOff + (alignW-b.W)*0.5
			}
		}
		out = append(out, ommlParaLineLayout{box: b, dx: dx, lineGap: lineGap})
	}
	return out, maxW
}

// renderOMMLMathPara 排版块级<m:oMathPara>公式并支持自动折行、多行换行、对齐边距及右对齐公式编号
// 入参: node 块级公式段落节点, fonts 字体目录, x 起始横坐标, baselineY 首行基线纵坐标, fontSize 基准字号(pt), color 默认颜色, maxWidth 最大可用宽度, props 文档级数学属性
// 返回: []SceneElement 排版生成的场景元素切片, float64 块级公式总宽度, float64 首行基线上升高度, float64 首行基线以下总高度
func renderOMMLMathPara(node *ommlNode, fonts *fontCatalog, x, baselineY, fontSize float64, color gfxgo.Color, maxWidth float64, props *WordMathProperties) ([]SceneElement, float64, float64, float64) {
	fontSize = clampOMMLFontSize(fontSize)
	if !isFiniteFloat(maxWidth) || maxWidth < 0 {
		maxWidth = 0
	}
	plines, maxW := layoutOMMLMathParaLines(node, fonts, fontSize, color, maxWidth, props)
	if len(plines) == 0 {
		return nil, 0, 0, 0
	}
	var out []SceneElement
	curY := baselineY
	firstAsc := 0.0
	totalH := 0.0
	for i, pl := range plines {
		if i == 0 {
			firstAsc = pl.box.Asc
			if pl.numBox != nil && pl.numBox.Asc > firstAsc {
				firstAsc = pl.numBox.Asc
			}
		} else {
			curY += pl.box.Asc + pl.lineGap
		}
		out = append(out, shiftOMMLElems(pl.box.Elems, x+pl.dx, curY)...)
		if pl.numBox != nil {
			out = append(out, shiftOMMLElems(pl.numBox.Elems, x+pl.numDX, curY)...)
		}
		lineDesc := (curY - baselineY) + pl.box.Desc
		if pl.numBox != nil && (curY-baselineY)+pl.numBox.Desc > lineDesc {
			lineDesc = (curY - baselineY) + pl.numBox.Desc
		}
		if lineDesc > totalH {
			totalH = lineDesc
		}
		curY += pl.box.Desc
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

// clampOMMLArgSz 将OMML参数字号级差钳制到ECMA-376规范ST_Integer2区间[-2,2]
// 入参: v 原始参数字号级差整数值
// 返回: int 钳制到[-2,2]后的级差值
func clampOMMLArgSz(v int) int {
	if v < -2 {
		return -2
	}
	if v > 2 {
		return 2
	}
	return v
}

// ommlApplyNodeProps 将节点携带的m:ctrlPr控制样式与m:argSz字号级差应用到排版上下文
// 入参: ctx 当前公式排版上下文, n 目标OMML节点
// 返回: ommlLayoutCtx 应用节点级样式后的排版上下文
func ommlApplyNodeProps(ctx ommlLayoutCtx, n *ommlNode) ommlLayoutCtx {
	if n == nil {
		return ctx
	}
	ctx.fontSize = clampOMMLFontSize(ctx.fontSize)
	ctx.scale = clampOMMLScale(ctx.scale)
	if n.CtrlProps != nil {
		cp := n.CtrlProps
		if cp.HasColor {
			ctx.color = cp.Color
		} else if cp.ThemeColor != "" {
			if c, ok := docxResolveWordColor("", cp.ThemeColor, cp.ThemeTint, cp.ThemeShade, nil); ok {
				ctx.color = c
			}
		}
		if cp.HasSize && isFiniteFloat(cp.FontSize) && cp.FontSize > 0 {
			sc := clampOMMLScale(ctx.scale)
			baseSz := clampOMMLFontSize(cp.FontSize)
			ctx.fontSize = clampOMMLFontSize(math.Max(baseSz*sc, ommlMinScriptSizePt))
		}
	}
	if n.HasArgSz && n.ArgSz != 0 {
		argSz := clampOMMLArgSz(n.ArgSz)
		step := ommlScriptScale
		if argSz < 0 {
			for k := 0; k < -argSz; k++ {
				ctx = ommlSubCtx(ctx, step)
			}
		} else {
			inv := 1.0 / step
			for k := 0; k < argSz; k++ {
				ctx.fontSize = clampOMMLFontSize(ctx.fontSize * inv)
				ctx.scale = clampOMMLScale(ctx.scale * inv)
			}
		}
	}
	return ctx
}

// layoutOMMLNode 递归执行OMML节点测量与相对坐标排版
// 入参: n 当前公式节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的公式盒子结果
func layoutOMMLNode(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	if n == nil {
		return ommlBoxLayout{}
	}
	ctx = ommlApplyNodeProps(ctx, n)
	switch n.Kind {
	case ommlKindMath:
		lines := splitOMMLMathLines(n)
		if len(lines) > 1 {
			return layoutOMMLStackedLines(lines, ommlResolveParaJC(n, ctx.props), ctx)
		}
		return layoutOMMLSequence(n.Children, ctx)
	case ommlKindArg, ommlKindMatrixRow:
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
		b := layoutOMMLNode(n.Base, ctx)
		if n.OpEMU {
			pad := ctx.fontSize * 0.14
			b.Elems = shiftOMMLElems(b.Elems, pad, 0)
			b.W += pad * 2
		}
		return b
	case ommlKindBorderBox:
		return layoutOMMLBorderBox(n, ctx)
	case ommlKindPhant:
		return layoutOMMLPhant(n, ctx)
	case ommlKindAlign:
		return ommlBoxLayout{}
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
		if !ctx.measureOnly && len(b.Elems) > 0 {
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

// mapOMMLMathStyleRune 按m:scr数学字体变体与粗斜体样式映射拉丁字母、数字及希腊字母为Unicode数学字母数字符号
// 入参: r 原始Unicode码点, scr 数学字体变体名, bold 是否粗体, italic 是否斜体
// 返回: rune 映射后的Unicode码点
func mapOMMLMathStyleRune(r rune, scr string, bold, italic bool) rune {
	mapGreek := func(gr rune, capBase, lowBase, nabla, partial, eps, theta, kappa, phi, rho, pi rune) (rune, bool) {
		if gr >= 0x0391 && gr <= 0x03A1 {
			return capBase + (gr - 0x0391), true
		}
		if gr == 0x03F4 {
			return capBase + 17, true
		}
		if gr >= 0x03A3 && gr <= 0x03A9 {
			return capBase + (gr - 0x0391), true
		}
		if gr == 0x2207 {
			return nabla, true
		}
		if gr >= 0x03B1 && gr <= 0x03C9 {
			return lowBase + (gr - 0x03B1), true
		}
		switch gr {
		case 0x2202:
			return partial, true
		case 0x03F5:
			return eps, true
		case 0x03D1:
			return theta, true
		case 0x03F0:
			return kappa, true
		case 0x03D5:
			return phi, true
		case 0x03F1:
			return rho, true
		case 0x03D6:
			return pi, true
		}
		return gr, false
	}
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
		if bold {
			if r >= 'A' && r <= 'Z' {
				return 0x1D4D0 + (r - 'A')
			}
			if r >= 'a' && r <= 'z' {
				return 0x1D4EA + (r - 'a')
			}
			return r
		}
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
		if bold {
			if r >= 'A' && r <= 'Z' {
				return 0x1D56C + (r - 'A')
			}
			if r >= 'a' && r <= 'z' {
				return 0x1D586 + (r - 'a')
			}
			return r
		}
		if ex, ok := ommlFrakturExceptions[r]; ok {
			return ex
		}
		if r >= 'A' && r <= 'Z' {
			return 0x1D504 + (r - 'A')
		}
		if r >= 'a' && r <= 'z' {
			return 0x1D51E + (r - 'a')
		}
	case "sans-serif":
		if bold && italic {
			if r >= 'A' && r <= 'Z' {
				return 0x1D63C + (r - 'A')
			}
			if r >= 'a' && r <= 'z' {
				return 0x1D656 + (r - 'a')
			}
			if gr, ok := mapGreek(r, 0x1D790, 0x1D7AA, 0x1D7A9, 0x1D7C3, 0x1D7C4, 0x1D7C5, 0x1D7C6, 0x1D7C7, 0x1D7C8, 0x1D7C9); ok {
				return gr
			}
			return r
		}
		if bold {
			if r >= 'A' && r <= 'Z' {
				return 0x1D5D4 + (r - 'A')
			}
			if r >= 'a' && r <= 'z' {
				return 0x1D5EE + (r - 'a')
			}
			if r >= '0' && r <= '9' {
				return 0x1D7EC + (r - '0')
			}
			if gr, ok := mapGreek(r, 0x1D756, 0x1D770, 0x1D76F, 0x1D789, 0x1D78A, 0x1D78B, 0x1D78C, 0x1D78D, 0x1D78E, 0x1D78F); ok {
				return gr
			}
			return r
		}
		if italic {
			if r >= 'A' && r <= 'Z' {
				return 0x1D608 + (r - 'A')
			}
			if r >= 'a' && r <= 'z' {
				return 0x1D622 + (r - 'a')
			}
			return r
		}
		if r >= 'A' && r <= 'Z' {
			return 0x1D5A0 + (r - 'A')
		}
		if r >= 'a' && r <= 'z' {
			return 0x1D5BA + (r - 'a')
		}
		if r >= '0' && r <= '9' {
			return 0x1D7E2 + (r - '0')
		}
	case "monospace":
		if r >= 'A' && r <= 'Z' {
			return 0x1D670 + (r - 'A')
		}
		if r >= 'a' && r <= 'z' {
			return 0x1D68A + (r - 'a')
		}
		if r >= '0' && r <= '9' {
			return 0x1D7F6 + (r - '0')
		}
	case "", "roman", "p":
		if bold && italic {
			if gr, ok := mapGreek(r, 0x1D71C, 0x1D736, 0x1D735, 0x1D74F, 0x1D750, 0x1D751, 0x1D752, 0x1D753, 0x1D754, 0x1D755); ok {
				return gr
			}
		} else if bold {
			if gr, ok := mapGreek(r, 0x1D6A8, 0x1D6C2, 0x1D6C1, 0x1D6DB, 0x1D6DC, 0x1D6DD, 0x1D6DE, 0x1D6DF, 0x1D6E0, 0x1D6E1); ok {
				return gr
			}
		} else if italic {
			if gr, ok := mapGreek(r, 0x1D6E2, 0x1D6FC, 0x1D6FB, 0x1D715, 0x1D716, 0x1D717, 0x1D718, 0x1D719, 0x1D71A, 0x1D71B); ok {
				return gr
			}
		}
	}
	return r
}

// ommlMathAlnumRuneStyle 判断Unicode数学字母数字符号码点自身是否已编码粗体或斜体字形
// 入参: r 待判断的Unicode码点
// 返回: bool 是否已自带粗体字形, bool 是否已自带斜体或花体字形
func ommlMathAlnumRuneStyle(r rune) (bool, bool) {
	switch {
	case r >= 0x1D400 && r <= 0x1D433:
		return true, false
	case r >= 0x1D434 && r <= 0x1D467, r == 0x210E:
		return false, true
	case r >= 0x1D468 && r <= 0x1D49B:
		return true, true
	case r >= 0x1D49C && r <= 0x1D4CF:
		return false, true
	case r >= 0x1D4D0 && r <= 0x1D503:
		return true, true
	case r >= 0x1D56C && r <= 0x1D59F:
		return true, false
	case r >= 0x1D5D4 && r <= 0x1D607:
		return true, false
	case r >= 0x1D608 && r <= 0x1D63B:
		return false, true
	case r >= 0x1D63C && r <= 0x1D66F:
		return true, true
	case r == 0x1D6A4 || r == 0x1D6A5:
		return false, true
	case r >= 0x1D6A8 && r <= 0x1D6E1:
		return true, false
	case r >= 0x1D6E2 && r <= 0x1D71B:
		return false, true
	case r >= 0x1D71C && r <= 0x1D755:
		return true, true
	case r >= 0x1D756 && r <= 0x1D78F:
		return true, false
	case r >= 0x1D790 && r <= 0x1D7C9:
		return true, true
	case r == 0x1D7CA || r == 0x1D7CB:
		return true, false
	case r >= 0x1D7CE && r <= 0x1D7D7:
		return true, false
	case r >= 0x1D7EC && r <= 0x1D7F5:
		return true, false
	case r == 0x212C || r == 0x2130 || r == 0x2131 || r == 0x210B || r == 0x2110 || r == 0x2112 || r == 0x2133 || r == 0x211B || r == 0x212F || r == 0x210A || r == 0x2134:
		return false, true
	default:
		return false, false
	}
}

// layoutOMMLRun 将单个<m:r>数学文本片段按数学斜体、字面模式、字体变体、下划线/删除线/高亮与运算符间距排版为SceneElement序列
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
	fSize := clampOMMLFontSize(ctx.fontSize)
	if rp.HasSize && isFiniteFloat(rp.FontSize) && rp.FontSize > 0 {
		sc := clampOMMLScale(ctx.scale)
		baseSz := clampOMMLFontSize(rp.FontSize)
		fSize = clampOMMLFontSize(math.Max(baseSz*sc, ommlMinScriptSizePt))
	}
	if rp.HasArgSz && rp.ArgSz != 0 {
		argSz := clampOMMLArgSz(rp.ArgSz)
		if argSz < 0 {
			for k := 0; k < -argSz; k++ {
				fSize = math.Max(fSize*ommlScriptScale, ommlMinScriptSizePt)
			}
		} else {
			for k := 0; k < argSz; k++ {
				fSize = clampOMMLFontSize(fSize / ommlScriptScale)
			}
		}
	}
	col := ctx.color
	if rp.HasColor {
		col = rp.Color
	} else if rp.ThemeColor != "" {
		if c, ok := docxResolveWordColor("", rp.ThemeColor, rp.ThemeTint, rp.ThemeShade, nil); ok {
			col = c
		}
	}
	fam := rp.FontFamily
	if fam == "" {
		fam = ommlEffectiveMathFont(ctx)
	}
	if rp.Scr == "sans-serif" && ctx.mathFace == nil {
		fam = "Arial"
	} else if rp.Scr == "monospace" && ctx.mathFace == nil {
		fam = "Courier New"
	}
	explicitStyle := rp.Nor || rp.Lit || ctx.forceNormal || rp.Sty != "" || rp.HasBold || rp.HasItalic || rp.Scr == "double-struck" || rp.Scr == "script" || rp.Scr == "fraktur" || rp.Scr == "sans-serif" || rp.Scr == "monospace"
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
	if rp.Lit && rp.Sty == "" && !rp.HasItalic {
		italic = false
	}
	var out ommlBoxLayout
	emitChunk := func(chunk string, b, it bool) {
		if chunk == "" {
			return
		}
		if ctx.measureOnly {
			asc, desc, _ := ctx.fonts.lineMetricsWithWeight(fam, 0, b, it, fSize)
			_, totalW := ctx.fonts.measureRunesWithOpenType(fam, 0, b, it, fSize, chunk, false, nil)
			out.W += totalW
			if asc > out.Asc {
				out.Asc = asc
			}
			if desc > out.Desc {
				out.Desc = desc
			}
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
	decorateRun := func(box ommlBoxLayout) ommlBoxLayout {
		if box.W <= 0 {
			return box
		}
		thick := ommlRuleThickness(fSize)
		if ctx.measureOnly {
			if rp.Underline != "" && !strings.EqualFold(rp.Underline, "none") {
				uy := math.Max(box.Desc*0.35, thick*1.6)
				if strings.EqualFold(rp.Underline, "double") || strings.EqualFold(rp.Underline, "dbl") {
					if uy+thick*2.5 > box.Desc {
						box.Desc = uy + thick*2.5
					}
				} else if uy+thick*0.5 > box.Desc {
					box.Desc = uy + thick*0.5
				}
			}
			return box
		}
		var bgElems []SceneElement
		if rp.HasHighlight {
			var hpb gfxgo.PathBuilder
			hpb.AddRect(gfxgo.RectXYWH(0, -box.Asc, box.W, box.Asc+box.Desc))
			bgElems = append(bgElems, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: hpb.Build(), Fill: SolidScenePaint(rp.Highlight), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
			})
		}
		var fgElems []SceneElement
		if rp.Underline != "" && !strings.EqualFold(rp.Underline, "none") {
			var upb gfxgo.PathBuilder
			uy := math.Max(box.Desc*0.35, thick*1.6)
			upb.MoveTo(gfxgo.Pt(0, uy))
			upb.LineTo(gfxgo.Pt(box.W, uy))
			if strings.EqualFold(rp.Underline, "double") || strings.EqualFold(rp.Underline, "dbl") {
				upb.MoveTo(gfxgo.Pt(0, uy+thick*2.0))
				upb.LineTo(gfxgo.Pt(box.W, uy+thick*2.0))
				if uy+thick*2.5 > box.Desc {
					box.Desc = uy + thick*2.5
				}
			} else if uy+thick*0.5 > box.Desc {
				box.Desc = uy + thick*0.5
			}
			fgElems = append(fgElems, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: upb.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(col), Width: thick, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1},
			})
		}
		if rp.Strike || rp.DoubleStrike {
			var spb gfxgo.PathBuilder
			sy := -ommlAxisHeight(ctx)
			if rp.DoubleStrike {
				spb.MoveTo(gfxgo.Pt(0, sy-thick))
				spb.LineTo(gfxgo.Pt(box.W, sy-thick))
				spb.MoveTo(gfxgo.Pt(0, sy+thick))
				spb.LineTo(gfxgo.Pt(box.W, sy+thick))
			} else {
				spb.MoveTo(gfxgo.Pt(0, sy))
				spb.LineTo(gfxgo.Pt(box.W, sy))
			}
			fgElems = append(fgElems, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: spb.Build(), Stroke: &SceneStroke{Paint: SolidScenePaint(col), Width: thick, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}, Matrix: gfxgo.Identity(), Opacity: 1},
			})
		}
		if len(bgElems) > 0 || len(fgElems) > 0 {
			merged := make([]SceneElement, 0, len(bgElems)+len(box.Elems)+len(fgElems))
			merged = append(merged, bgElems...)
			merged = append(merged, box.Elems...)
			merged = append(merged, fgElems...)
			box.Elems = merged
		}
		return box
	}
	if rp.Scr == "double-struck" || rp.Scr == "script" || rp.Scr == "fraktur" || rp.Scr == "sans-serif" || rp.Scr == "monospace" {
		var cur strings.Builder
		curBold, curIt := false, false
		flushScr := func() {
			if cur.Len() > 0 {
				emitChunk(cur.String(), curBold, curIt)
				cur.Reset()
			}
		}
		for _, r := range text {
			mr := mapOMMLMathStyleRune(r, rp.Scr, bold, italic)
			if mr != r && (rp.Scr == "sans-serif" || rp.Scr == "monospace") && ctx.mathFace != nil {
				if gid, ok := ctx.mathFace.GlyphID(mr); !ok || gid == 0 {
					mr = r
				}
			}
			rBold, rIt := bold, italic
			hasStyledBold, hasStyledIt := ommlMathAlnumRuneStyle(mr)
			if hasStyledBold {
				rBold = false
			}
			if hasStyledIt {
				rIt = false
			}
			if cur.Len() > 0 && (rBold != curBold || rIt != curIt) {
				flushScr()
			}
			curBold, curIt = rBold, rIt
			cur.WriteRune(mr)
		}
		flushScr()
		return decorateRun(out)
	}
	if rp.Lit {
		var cur strings.Builder
		curBold, curIt := false, false
		flushLit := func() {
			if cur.Len() > 0 {
				emitChunk(cur.String(), curBold, curIt)
				cur.Reset()
			}
		}
		for _, r := range text {
			rBold, rIt := bold, italic
			hasStyledBold, hasStyledIt := ommlMathAlnumRuneStyle(r)
			if hasStyledBold {
				rBold = false
			}
			if hasStyledIt {
				rIt = false
			}
			if cur.Len() > 0 && (rBold != curBold || rIt != curIt) {
				flushLit()
			}
			curBold, curIt = rBold, rIt
			cur.WriteRune(r)
		}
		flushLit()
		return decorateRun(out)
	}
	opPad := fSize * 0.14
	punctPad := fSize * 0.10
	var cur strings.Builder
	curBold, curIt := bold, italic
	flush := func() {
		if cur.Len() > 0 {
			emitChunk(cur.String(), curBold, curIt)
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
		rBold := bold
		rIt := italic
		if !explicitStyle {
			rIt = isOMMLMathItalicRune(r)
		}
		mr := r
		if (rBold || rIt) && ctx.mathFace != nil {
			cand := mapOMMLMathStyleRune(r, "roman", rBold, rIt)
			if cand != r {
				if gid, ok := ctx.mathFace.GlyphID(cand); ok && gid != 0 {
					mr = cand
				}
			}
		}
		hasStyledBold, hasStyledIt := ommlMathAlnumRuneStyle(mr)
		if hasStyledBold {
			rBold = false
		}
		if hasStyledIt {
			rIt = false
		}
		if cur.Len() > 0 && (rBold != curBold || rIt != curIt) {
			flush()
		}
		curBold, curIt = rBold, rIt
		cur.WriteRune(mr)
	}
	flush()
	return decorateRun(out)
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
	axis := ommlAxisHeight(ctx)
	thick := ommlFracRuleThickness(ctx)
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
		if ctx.measureOnly {
			return ommlBoxLayout{W: totalW, Asc: asc, Desc: desc}
		}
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
	if ctx.props != nil && ctx.props.SmallFraction {
		subScale = 0.72
		if ctx.depth > 0 {
			subScale = 0.66
		}
	} else if ctx.depth > 0 {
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
	numGap, denGap := ommlFracGaps(ctx)
	contentW := math.Max(num.W, den.W)
	totalW := contentW + padX*2
	numX := padX + (contentW-num.W)*0.5
	denX := padX + (contentW-den.W)*0.5
	numBaseY := -axis - thick*0.5 - numGap - num.Desc
	denBaseY := -axis + thick*0.5 + denGap + den.Asc
	asc := math.Max(-numBaseY+num.Asc, axis+numGap)
	desc := math.Max(denBaseY+den.Desc, 0)
	if ctx.measureOnly {
		return ommlBoxLayout{W: totalW, Asc: asc, Desc: desc}
	}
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
	topGap, thick := ommlRadicalMetrics(ctx)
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
	asc := -radTopY + thick*0.5
	if ctx.measureOnly {
		if hasDeg {
			degBaseY := hookY - radH*0.14 - degBox.Desc
			if -degBaseY+degBox.Asc > asc {
				asc = -degBaseY + degBox.Asc
			}
		}
		return ommlBoxLayout{W: endX, Asc: asc, Desc: math.Max(radBotY+thick*0.5, body.Desc)}
	}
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
	sCtx := ommlSubCtx(ctx, ommlScriptScaleFactor(ctx))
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
	minGap := ctx.fontSize * 0.10
	spaceAfter := 0.0
	if ctx.mathConst != nil {
		if ctx.mathConst.SuperscriptShiftUp > 0 {
			supShift = math.Max(supShift, ommlMathUnitPt(ctx, ctx.mathConst.SuperscriptShiftUp))
		}
		if ctx.mathConst.SubscriptShiftDown > 0 {
			subShift = math.Max(subShift, ommlMathUnitPt(ctx, ctx.mathConst.SubscriptShiftDown))
		}
		if ctx.mathConst.SubSuperscriptGapMin > 0 {
			minGap = math.Max(minGap, ommlMathUnitPt(ctx, ctx.mathConst.SubSuperscriptGapMin))
		}
		if ctx.mathConst.SpaceAfterScript > 0 {
			spaceAfter = ommlMathUnitPt(ctx, ctx.mathConst.SpaceAfterScript)
		}
	}
	if hasSup && hasSub {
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
			if !ctx.measureOnly {
				elems = append(elems, shiftOMMLElems(sup.Elems, scriptW-sup.W, -supShift)...)
			}
			if supShift+sup.Asc > asc {
				asc = supShift + sup.Asc
			}
		}
		if hasSub {
			if !ctx.measureOnly {
				elems = append(elems, shiftOMMLElems(sub.Elems, scriptW-sub.W, subShift)...)
			}
			if subShift+sub.Desc > desc {
				desc = subShift + sub.Desc
			}
		}
		if !ctx.measureOnly {
			elems = append(elems, shiftOMMLElems(base.Elems, scriptW+gapX, 0)...)
		}
		return ommlBoxLayout{W: scriptW + gapX + base.W, Asc: asc, Desc: desc, Elems: elems}
	}
	if !ctx.measureOnly {
		elems = append(elems, base.Elems...)
	}
	sx := base.W + gapX
	if hasSup {
		if !ctx.measureOnly {
			elems = append(elems, shiftOMMLElems(sup.Elems, sx, -supShift)...)
		}
		if supShift+sup.Asc > asc {
			asc = supShift + sup.Asc
		}
	}
	if hasSub {
		if !ctx.measureOnly {
			elems = append(elems, shiftOMMLElems(sub.Elems, sx, subShift)...)
		}
		if subShift+sub.Desc > desc {
			desc = subShift + sub.Desc
		}
	}
	totalW := base.W
	if scriptW > 0 {
		totalW = sx + scriptW + spaceAfter
	}
	return ommlBoxLayout{W: totalW, Asc: asc, Desc: desc, Elems: elems}
}

// buildOMMLMathVariantVerticalNary 利用OpenType MATH表MathVariants垂直变体或组装构造N元大型运算符并返回斜体校正
// 入参: ctx 公式排版上下文, ch 运算符字符, targetH 目标垂直高度(pt)
// 返回: ommlBoxLayout 排版后的运算符盒子, float64 变体字形斜体校正(pt), bool 是否命中MATH表构造
func buildOMMLMathVariantVerticalNary(ctx ommlLayoutCtx, ch string, targetH float64) (ommlBoxLayout, float64, bool) {
	if ctx.fonts == nil || ctx.mathFace == nil || ctx.mathUPM <= 0 || utf8.RuneCountInString(ch) != 1 {
		return ommlBoxLayout{}, 0, false
	}
	mv := ctx.mathFace.MathVariants()
	if mv == nil {
		return ommlBoxLayout{}, 0, false
	}
	r, _ := utf8.DecodeRuneInString(ch)
	gid, gok := ctx.mathFace.GlyphID(r)
	if !gok || gid == 0 {
		return ommlBoxLayout{}, 0, false
	}
	cons, ok := mv.VerticalConstruction(gid)
	if !ok || cons == nil {
		return ommlBoxLayout{}, 0, false
	}
	axis := ommlAxisHeight(ctx)
	minH := ctx.fontSize * 1.35
	if ctx.mathConst != nil && ctx.mathConst.DisplayOperatorMinHeight > 0 {
		if dm := float64(ctx.mathConst.DisplayOperatorMinHeight) * ctx.fontSize / ctx.mathUPM; dm > minH {
			minH = dm
		}
	}
	if targetH < minH {
		targetH = minH
	}
	targetDesign := targetH * ctx.mathUPM / ctx.fontSize
	emitBox := func(raw gfxgo.Path, minAdvPt, icPt float64) (ommlBoxLayout, float64, bool) {
		if raw.Empty() {
			return ommlBoxLayout{}, 0, false
		}
		b := raw.Bounds()
		if b.Empty() {
			return ommlBoxLayout{}, 0, false
		}
		dx := -b.Min.X
		dy := -axis - b.Center().Y
		placed := raw.Transform(gfxgo.Translate(dx, dy))
		pb := placed.Bounds()
		w := math.Max(pb.Width(), minAdvPt)
		return ommlBoxLayout{
			W:    w,
			Asc:  math.Max(-pb.Min.Y, 0),
			Desc: math.Max(pb.Max.Y, 0),
			Elems: []SceneElement{{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     placed,
					Fill:     SolidScenePaint(ctx.color),
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			}},
		}, icPt, true
	}
	for _, v := range cons.Variants {
		if v.VariantGlyph == 0 || float64(v.AdvanceMeasurement) < targetDesign {
			continue
		}
		if outline, ook := ctx.fonts.glyphOutline(ctx.mathFace, v.VariantGlyph); ook && !outline.Empty() {
			scaled := outline.Transform(gfxgo.Affine(ctx.fontSize, 0, 0, -ctx.fontSize, 0, 0))
			advPt := ctx.mathFace.Advance(v.VariantGlyph) * ctx.fontSize / 1000.0
			icPt := 0.0
			if ic, okIC := ctx.mathFace.MathItalicsCorrection(v.VariantGlyph); okIC && ic > 0 {
				icPt = float64(ic) * ctx.fontSize / ctx.mathUPM
			}
			return emitBox(scaled, advPt, icPt)
		}
	}
	if cons.Assembly != nil && len(cons.Assembly.Parts) > 0 {
		halfH := targetH * 0.5
		if box, okAsm := buildOMMLMathVariantVerticalDelim(ctx, ch, -axis-halfH, -axis+halfH); okAsm {
			icPt := 0.0
			if cons.Assembly.ItalicsCorrection > 0 {
				icPt = float64(cons.Assembly.ItalicsCorrection) * ctx.fontSize / ctx.mathUPM
			}
			return box, icPt, true
		}
	}
	return ommlBoxLayout{}, 0, false
}

// buildOMMLMathVariantHorizontal 利用OpenType MATH表MathVariants水平变体或组装构造可拉伸水平符号
// 入参: ctx 公式排版上下文, ch 符号字符, targetW 目标水平宽度(pt)
// 返回: ommlBoxLayout 构造后的水平符号盒子, bool 是否成功命中MATH表水平构造
func buildOMMLMathVariantHorizontal(ctx ommlLayoutCtx, ch string, targetW float64) (ommlBoxLayout, bool) {
	if ctx.fonts == nil || ctx.mathFace == nil || ctx.mathUPM <= 0 || utf8.RuneCountInString(ch) != 1 {
		return ommlBoxLayout{}, false
	}
	mv := ctx.mathFace.MathVariants()
	if mv == nil {
		return ommlBoxLayout{}, false
	}
	r, _ := utf8.DecodeRuneInString(ch)
	gid, gok := ctx.mathFace.GlyphID(r)
	if !gok || gid == 0 {
		return ommlBoxLayout{}, false
	}
	cons, ok := mv.HorizontalConstruction(gid)
	if !ok || cons == nil {
		return ommlBoxLayout{}, false
	}
	if targetW < ctx.fontSize*0.35 {
		targetW = ctx.fontSize * 0.35
	}
	targetDesign := targetW * ctx.mathUPM / ctx.fontSize
	emitBox := func(raw gfxgo.Path) (ommlBoxLayout, bool) {
		if raw.Empty() {
			return ommlBoxLayout{}, false
		}
		b := raw.Bounds()
		if b.Empty() {
			return ommlBoxLayout{}, false
		}
		placed := raw.Transform(gfxgo.Translate(-b.Min.X, -b.Max.Y))
		pb := placed.Bounds()
		return ommlBoxLayout{
			W:    pb.Width(),
			Asc:  math.Max(-pb.Min.Y, 0),
			Desc: 0,
			Elems: []SceneElement{{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     placed,
					Fill:     SolidScenePaint(ctx.color),
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			}},
		}, true
	}
	for _, v := range cons.Variants {
		if v.VariantGlyph == 0 || float64(v.AdvanceMeasurement) < targetDesign {
			continue
		}
		if outline, ook := ctx.fonts.glyphOutline(ctx.mathFace, v.VariantGlyph); ook && !outline.Empty() {
			scaled := outline.Transform(gfxgo.Affine(ctx.fontSize, 0, 0, -ctx.fontSize, 0, 0))
			return emitBox(scaled)
		}
	}
	if cons.Assembly == nil || len(cons.Assembly.Parts) == 0 {
		return ommlBoxLayout{}, false
	}
	parts := cons.Assembly.Parts
	hasExt := false
	for _, pt := range parts {
		if pt.IsExtender() {
			hasExt = true
			break
		}
	}
	minOv := float64(mv.MinConnectorOverlap)
	buildSeq := func(reps int) ([]basefont.MathGlyphPart, float64, float64) {
		seq := make([]basefont.MathGlyphPart, 0, len(parts)+reps)
		for _, pt := range parts {
			if pt.IsExtender() {
				for k := 0; k < reps; k++ {
					seq = append(seq, pt)
				}
			} else {
				seq = append(seq, pt)
			}
		}
		if len(seq) == 0 {
			return nil, 0, 0
		}
		maxW := float64(seq[0].FullAdvance)
		minW := float64(seq[0].FullAdvance)
		for i := 1; i < len(seq); i++ {
			maxOv := math.Min(float64(seq[i-1].EndConnectorLength), float64(seq[i].StartConnectorLength))
			effMinOv := math.Min(minOv, maxOv)
			maxW += float64(seq[i].FullAdvance) - effMinOv
			minW += float64(seq[i].FullAdvance) - maxOv
		}
		return seq, minW, maxW
	}
	maxReps := 0
	if hasExt {
		maxReps = 64
	}
	var chosen []basefont.MathGlyphPart
	var chosenMinW, chosenMaxW float64
	for reps := 0; reps <= maxReps; reps++ {
		seq, minW, maxW := buildSeq(reps)
		if len(seq) == 0 {
			continue
		}
		chosen, chosenMinW, chosenMaxW = seq, minW, maxW
		if maxW >= targetDesign {
			break
		}
	}
	if len(chosen) == 0 {
		return ommlBoxLayout{}, false
	}
	ratio := 1.0
	if chosenMaxW > chosenMinW && targetDesign < chosenMaxW {
		ratio = clamp01((targetDesign - chosenMinW) / (chosenMaxW - chosenMinW))
	}
	var pb gfxgo.PathBuilder
	curDesignX := 0.0
	for i, pt := range chosen {
		if i > 0 {
			maxOv := math.Min(float64(chosen[i-1].EndConnectorLength), float64(pt.StartConnectorLength))
			effMinOv := math.Min(minOv, maxOv)
			ov := maxOv - (maxOv-effMinOv)*ratio
			curDesignX += float64(chosen[i-1].FullAdvance) - ov
		}
		if outline, ook := ctx.fonts.glyphOutline(ctx.mathFace, pt.GlyphID); ook && !outline.Empty() {
			xPt := curDesignX * ctx.fontSize / ctx.mathUPM
			pb.AddPath(outline, gfxgo.Affine(ctx.fontSize, 0, 0, -ctx.fontSize, xPt, 0))
		}
	}
	return emitBox(pb.Build())
}

// layoutOMMLNary 排版<m:nary>积分/求和/连乘等大号运算符及上下限并优先接入OpenType MATH表垂直变体/组装
// 入参: n N元运算符节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的运算符盒子结果
func layoutOMMLNary(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	body := layoutOMMLNode(n.Base, ctx)
	isInt := n.Chr == "\u222B" || n.Chr == "\u222C" || n.Chr == "\u222D" || n.Chr == "\u222E" || n.Chr == "\u222F" || n.Chr == "\u2230" || n.Chr == "\u2A0C" || n.Chr == "\u2231" || n.Chr == "\u2232" || n.Chr == "\u2233"
	opScale := 1.55
	if isInt {
		opScale = 1.75
	}
	growEnabled := !n.HasGrow || n.Grow
	if !growEnabled {
		opScale = 1.22
		if isInt {
			opScale = 1.32
		}
	}
	mathFont := ommlEffectiveMathFont(ctx)
	opSize := ctx.fontSize * opScale
	axis := ommlAxisHeight(ctx)
	targetH := opSize
	if growEnabled && (body.Asc > 0 || body.Desc > 0) {
		bodySpan := body.Asc + body.Desc
		bodyHalf := math.Max(body.Asc-axis, body.Desc+axis)
		targetH = math.Max(targetH, math.Max(bodySpan, bodyHalf*2.0))
	}
	var opBox ommlBoxLayout
	ic := 0.0
	usedVariant := false
	if growEnabled {
		if vb, vIC, ok := buildOMMLMathVariantVerticalNary(ctx, n.Chr, targetH); ok {
			opBox = vb
			ic = vIC
			usedVariant = true
		}
	}
	if !usedVariant {
		st := buildSceneText(ctx.fonts, 0, 0, opSize, mathFont, false, false, ctx.color, n.Chr)
		if growEnabled && (body.Asc > 0 || body.Desc > 0) {
			baseH := st.Height
			if baseH <= 0 {
				baseH = opSize
			}
			if targetH > baseH*1.04 {
				growFactor := math.Min((targetH/baseH)*1.08, 2.35)
				grownSize := math.Min(opSize*growFactor, ctx.fontSize*3.8)
				if grownSize > opSize*1.03 {
					opSize = grownSize
					st = buildSceneText(ctx.fonts, 0, 0, opSize, mathFont, false, false, ctx.color, n.Chr)
				}
			}
		}
		opAsc := st.Baseline - st.Y
		opDesc := st.Height - opAsc
		opMid := (opAsc - opDesc) * 0.5
		opShiftY := opMid - axis
		st.Y = -opAsc + opShiftY
		st.Baseline = opShiftY
		opBox = ommlBoxLayout{
			W:     st.Width,
			Asc:   opAsc - opShiftY,
			Desc:  opDesc + opShiftY,
			Elems: []SceneElement{{Kind: SceneElementText, Text: st}},
		}
		ic = ommlNaryItalicsCorrection(ctx, n.Chr, opSize)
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
	limLoc := n.LimLoc
	if limLoc == "" && ctx.props != nil {
		if isInt {
			limLoc = ctx.props.IntegralLimit
		} else {
			limLoc = ctx.props.NaryLimit
		}
	}
	if limLoc == "" {
		if isInt {
			limLoc = "subSup"
		} else {
			limLoc = "undOvr"
		}
	}
	var head ommlBoxLayout
	uppGap, lowGap := ommlLimitGaps(ctx)
	if limLoc == "undOvr" {
		colW := math.Max(opBox.W, math.Max(sub.W, sup.W))
		head.W = colW
		head.Asc = opBox.Asc
		head.Desc = opBox.Desc
		head.Elems = append(head.Elems, shiftOMMLElems(opBox.Elems, (colW-opBox.W)*0.5, 0)...)
		if hasSup {
			sy := -(opBox.Asc + uppGap + sup.Desc)
			head.Elems = append(head.Elems, shiftOMMLElems(sup.Elems, (colW-sup.W)*0.5, sy)...)
			head.Asc = -sy + sup.Asc
		}
		if hasSub {
			by := opBox.Desc + lowGap + sub.Asc
			head.Elems = append(head.Elems, shiftOMMLElems(sub.Elems, (colW-sub.W)*0.5, by)...)
			head.Desc = by + sub.Desc
		}
	} else {
		head = opBox
		limW := math.Max(sub.W, sup.W)
		if limW > 0 {
			supX := opBox.W + ctx.fontSize*0.04 + ic*0.35
			subX := math.Max(opBox.W*0.65, opBox.W+ctx.fontSize*0.04-ic*0.55)
			maxRight := opBox.W
			if hasSup {
				sy := -(opBox.Asc - limCtx.fontSize*0.25)
				head.Elems = append(head.Elems, shiftOMMLElems(sup.Elems, supX, sy)...)
				if -sy+sup.Asc > head.Asc {
					head.Asc = -sy + sup.Asc
				}
				if supX+sup.W > maxRight {
					maxRight = supX + sup.W
				}
			}
			if hasSub {
				by := opBox.Desc - limCtx.fontSize*0.15 + sub.Asc*0.5
				head.Elems = append(head.Elems, shiftOMMLElems(sub.Elems, subX, by)...)
				if by+sub.Desc > head.Desc {
					head.Desc = by + sub.Desc
				}
				if subX+sub.W > maxRight {
					maxRight = subX + sub.W
				}
			}
			head.W = maxRight
		}
	}
	if body.W == 0 && (n.Base == nil || len(n.Base.Children) == 0) {
		return head
	}
	return layoutOMMLBoxRow([]ommlBoxLayout{head, body}, ctx.fontSize*0.14)
}

// buildOMMLDelimBox 构造自适应高度的矢量定界符（括号/方括号/花括号/竖线/尖括号/取整符号）
// 入参: fonts 字体目录, mathFont 数学字体族名, ch 定界符字符, topY 定界符顶部纵坐标, botY 定界符底部纵坐标, fontSize 基准字号(pt), color 线条颜色
// 返回: ommlBoxLayout 构造后的定界符盒子结果
func buildOMMLDelimBox(fonts *fontCatalog, mathFont, ch string, topY, botY, fontSize float64, color gfxgo.Color) ommlBoxLayout {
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
		st := buildSceneText(fonts, 0, 0, fontSize, mathFont, false, false, color, ch)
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

// buildOMMLMathVariantVerticalDelim 优先利用OpenType MATH表MathVariants离散尺寸变体或部件组装构造垂直拉伸定界符
// 入参: ctx 公式排版上下文, ch 定界符字符, topY 目标顶部纵坐标, botY 目标底部纵坐标
// 返回: ommlBoxLayout 构造后的定界符盒子, bool 是否成功命中MATH表变体或组装配方
func buildOMMLMathVariantVerticalDelim(ctx ommlLayoutCtx, ch string, topY, botY float64) (ommlBoxLayout, bool) {
	if ctx.fonts == nil || ctx.mathFace == nil || ctx.mathUPM <= 0 || utf8.RuneCountInString(ch) != 1 {
		return ommlBoxLayout{}, false
	}
	mv := ctx.mathFace.MathVariants()
	if mv == nil {
		return ommlBoxLayout{}, false
	}
	r, _ := utf8.DecodeRuneInString(ch)
	gid, gok := ctx.mathFace.GlyphID(r)
	if !gok || gid == 0 {
		return ommlBoxLayout{}, false
	}
	cons, ok := mv.VerticalConstruction(gid)
	if !ok || cons == nil {
		return ommlBoxLayout{}, false
	}
	targetH := botY - topY
	if targetH < ctx.fontSize {
		targetH = ctx.fontSize
	}
	targetDesign := targetH * ctx.mathUPM / ctx.fontSize
	midY := 0.5 * (topY + botY)
	emitPathBox := func(raw gfxgo.Path, minAdvPt float64) (ommlBoxLayout, bool) {
		if raw.Empty() {
			return ommlBoxLayout{}, false
		}
		b := raw.Bounds()
		if b.Empty() {
			return ommlBoxLayout{}, false
		}
		dx := -b.Min.X
		dy := midY - b.Center().Y
		placed := raw.Transform(gfxgo.Translate(dx, dy))
		pb := placed.Bounds()
		w := math.Max(pb.Width(), minAdvPt)
		return ommlBoxLayout{
			W:    w,
			Asc:  math.Max(-topY, -pb.Min.Y),
			Desc: math.Max(botY, pb.Max.Y),
			Elems: []SceneElement{{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     placed,
					Fill:     SolidScenePaint(ctx.color),
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			}},
		}, true
	}
	for _, v := range cons.Variants {
		if v.VariantGlyph == 0 || float64(v.AdvanceMeasurement) < targetDesign {
			continue
		}
		if outline, ook := ctx.fonts.glyphOutline(ctx.mathFace, v.VariantGlyph); ook && !outline.Empty() {
			scaled := outline.Transform(gfxgo.Affine(ctx.fontSize, 0, 0, -ctx.fontSize, 0, 0))
			advPt := ctx.mathFace.Advance(v.VariantGlyph) * ctx.fontSize / 1000.0
			return emitPathBox(scaled, advPt)
		}
	}
	if cons.Assembly == nil || len(cons.Assembly.Parts) == 0 {
		return ommlBoxLayout{}, false
	}
	parts := cons.Assembly.Parts
	hasExt := false
	for _, pt := range parts {
		if pt.IsExtender() {
			hasExt = true
			break
		}
	}
	minOv := float64(mv.MinConnectorOverlap)
	buildSeq := func(reps int) ([]basefont.MathGlyphPart, float64, float64) {
		seq := make([]basefont.MathGlyphPart, 0, len(parts)+reps)
		for _, pt := range parts {
			if pt.IsExtender() {
				for k := 0; k < reps; k++ {
					seq = append(seq, pt)
				}
			} else {
				seq = append(seq, pt)
			}
		}
		if len(seq) == 0 {
			return nil, 0, 0
		}
		maxH := float64(seq[0].FullAdvance)
		minH := float64(seq[0].FullAdvance)
		for i := 1; i < len(seq); i++ {
			maxOv := math.Min(float64(seq[i-1].EndConnectorLength), float64(seq[i].StartConnectorLength))
			effMinOv := math.Min(minOv, maxOv)
			maxH += float64(seq[i].FullAdvance) - effMinOv
			minH += float64(seq[i].FullAdvance) - maxOv
		}
		return seq, minH, maxH
	}
	maxReps := 0
	if hasExt {
		maxReps = 64
	}
	var chosen []basefont.MathGlyphPart
	var chosenMinH, chosenMaxH float64
	for reps := 0; reps <= maxReps; reps++ {
		seq, minH, maxH := buildSeq(reps)
		if len(seq) == 0 {
			continue
		}
		chosen, chosenMinH, chosenMaxH = seq, minH, maxH
		if maxH >= targetDesign {
			break
		}
	}
	if len(chosen) == 0 {
		return ommlBoxLayout{}, false
	}
	ratio := 1.0
	if chosenMaxH > chosenMinH && targetDesign < chosenMaxH {
		ratio = clamp01((targetDesign - chosenMinH) / (chosenMaxH - chosenMinH))
	}
	var pb gfxgo.PathBuilder
	curDesignY := 0.0
	maxAdvPt := 0.0
	for i, pt := range chosen {
		if i > 0 {
			maxOv := math.Min(float64(chosen[i-1].EndConnectorLength), float64(pt.StartConnectorLength))
			effMinOv := math.Min(minOv, maxOv)
			ov := maxOv - (maxOv-effMinOv)*ratio
			curDesignY += float64(chosen[i-1].FullAdvance) - ov
		}
		if outline, ook := ctx.fonts.glyphOutline(ctx.mathFace, pt.GlyphID); ook && !outline.Empty() {
			yPt := -curDesignY * ctx.fontSize / ctx.mathUPM
			pb.AddPath(outline, gfxgo.Affine(ctx.fontSize, 0, 0, -ctx.fontSize, 0, yPt))
			if adv := ctx.mathFace.Advance(pt.GlyphID) * ctx.fontSize / 1000.0; adv > maxAdvPt {
				maxAdvPt = adv
			}
		}
	}
	return emitPathBox(pb.Build(), maxAdvPt)
}

// layoutOMMLDelim 排版<m:d>自适应定界符与多分隔项（优先使用MATH表MathVariants拉伸组装）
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
	axis := ommlAxisHeight(ctx)
	growEnabled := !n.HasGrow || n.Grow
	var topY, botY float64
	if !growEnabled {
		halfH := ctx.fontSize * 0.56
		topY = -axis - halfH
		botY = -axis + halfH
	} else if strings.EqualFold(n.DelimShape, "match") {
		pad := ctx.fontSize * 0.06
		topY = -maxAsc - pad
		botY = maxDesc + pad
	} else {
		halfH := math.Max(maxAsc-axis, maxDesc+axis) + ctx.fontSize*0.06
		topY = -axis - halfH
		botY = -axis + halfH
	}
	mathFont := ommlEffectiveMathFont(ctx)
	makeDelim := func(ch string) ommlBoxLayout {
		if growEnabled {
			if box, ok := buildOMMLMathVariantVerticalDelim(ctx, ch, topY, botY); ok {
				return box
			}
		}
		return buildOMMLDelimBox(ctx.fonts, mathFont, ch, topY, botY, ctx.fontSize, ctx.color)
	}
	var parts []ommlBoxLayout
	if n.BegChr != "" {
		parts = append(parts, makeDelim(n.BegChr))
	}
	for i, item := range items {
		if i > 0 && n.SepChr != "" {
			parts = append(parts, makeDelim(n.SepChr))
		}
		parts = append(parts, item)
	}
	if n.EndChr != "" {
		parts = append(parts, makeDelim(n.EndChr))
	}
	return layoutOMMLBoxRow(parts, ctx.fontSize*0.06)
}

// ommlResolveRuleSpacing 按OMML的rSpRule或cGpRule规则计算实际行距或列间隙(pt)
// 入参: hasRule 是否显式指定规则, rule 规则编号(0..4), val 关联数值, defGap 默认单倍间距, fontSize 当前字号, valIsTwips 关联数值是否以twips为单位
// 返回: float64 计算后的间距(pt)
func ommlResolveRuleSpacing(hasRule bool, rule int, val, defGap, fontSize float64, valIsTwips bool) float64 {
	if !isFiniteFloat(defGap) || defGap < 0 {
		defGap = 0
	}
	if defGap > ommlMaxSpacingPt {
		defGap = ommlMaxSpacingPt
	}
	clampGap := func(g float64) float64 {
		if !isFiniteFloat(g) || g <= 0 {
			return defGap
		}
		if g > ommlMaxSpacingPt {
			return ommlMaxSpacingPt
		}
		return g
	}
	if !hasRule {
		if isFiniteFloat(val) && val > 0 {
			if valIsTwips {
				return clampGap(val)
			}
			return clampGap(twipsToPt(val))
		}
		return defGap
	}
	switch rule {
	case 0:
		return defGap
	case 1:
		return clampGap(defGap * 1.5)
	case 2:
		return clampGap(defGap * 2.0)
	case 3:
		if isFiniteFloat(val) && val > 0 {
			if valIsTwips {
				return clampGap(val)
			}
			return clampGap(twipsToPt(val))
		}
		return defGap
	case 4:
		if isFiniteFloat(val) && val > 0 {
			mult := val
			if valIsTwips {
				mult = val * twipsPerPt
			}
			if !isFiniteFloat(mult) || mult <= 0 {
				return clampGap(defGap * 2.0)
			}
			return clampGap(defGap * math.Max(mult*0.5, 0.5))
		}
		return clampGap(defGap * 2.0)
	default:
		return defGap
	}
}

// layoutOMMLMatrix 排版<m:m>矩阵并支持rSpRule/cGpRule/cGp/plcHide与列对齐基线定位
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
			if b.W == 0 && (row.Children[c] == nil || len(row.Children[c].Children) == 0) && !n.PlcHide {
				b.W = ctx.fontSize * 0.45
			}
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
	colGap := ommlResolveRuleSpacing(n.HasColGapRule, n.ColGapRule, n.ColGap, ctx.fontSize*0.55, ctx.fontSize, false)
	if !n.HasColGapRule && (!isFiniteFloat(n.ColGap) || n.ColGap <= 0) && isFiniteFloat(n.ColSpace) && n.ColSpace > 0 {
		colGap = math.Min(n.ColSpace, ommlMaxSpacingPt)
	}
	rowGap := ommlResolveRuleSpacing(n.HasRowSpaceRule, n.RowSpaceRule, n.RowSpace, ctx.fontSize*0.32, ctx.fontSize, true)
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
	axis := ommlAxisHeight(ctx)
	topY := ommlCalcStackTopY(n.BaseJc, axis, totalH, rowAsc[0], rowDesc[nRows-1])
	if ctx.measureOnly {
		return ommlBoxLayout{W: totalW, Asc: math.Max(-topY, 0), Desc: math.Max(topY+totalH, 0)}
	}
	var elems []SceneElement
	curY := topY
	for r := 0; r < nRows; r++ {
		baseY := curY + rowAsc[r]
		curX := 0.0
		for c := 0; c < nCols; c++ {
			b := grid[r][c]
			align := ommlMatrixColAlign(n, c)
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

// splitOMMLRowByAmpersand 按对齐标记&与<m:aln/>节点将单行OMML子节点拆分为对齐列列表
// 入参: row 方程组单行公式节点
// 返回: [][]*ommlNode 按对齐列分组的二维子节点切片
func splitOMMLRowByAmpersand(row *ommlNode) [][]*ommlNode {
	if row == nil || len(row.Children) == 0 {
		return nil
	}
	cols := [][]*ommlNode{{}}
	for _, ch := range row.Children {
		if ch.Kind == ommlKindAlign {
			cols = append(cols, nil)
			continue
		}
		if ch.Kind == ommlKindBox && ch.HasAln {
			cols = append(cols, nil)
			cp := *ch
			cp.HasAln = false
			cols[len(cols)-1] = append(cols[len(cols)-1], &cp)
			continue
		}
		if ch.Kind == ommlKindRun && ch.RunProps.Aln {
			cols = append(cols, nil)
			cp := *ch
			cp.RunProps.Aln = false
			ch = &cp
		}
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

// layoutOMMLEqArr 排版<m:eqArr>多行方程组并支持&/<m:aln/>对齐、多列quad间隙、rSpRule与maxDist/objDist分布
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
	rowGap := ommlResolveRuleSpacing(n.HasRowSpaceRule, n.RowSpaceRule, n.RowSpace, ctx.fontSize*0.35, ctx.fontSize, true)
	quadGap := 0.0
	if maxCols > 2 {
		quadGap = ctx.fontSize * 1.0
		if n.MaxDist || n.ObjDist {
			quadGap = ctx.fontSize * 1.6
		}
	}
	colX := make([]float64, maxCols)
	curX := 0.0
	for c := 0; c < maxCols; c++ {
		if c > 0 && c%2 == 0 {
			curX += quadGap
		}
		colX[c] = curX
		curX += colW[c]
	}
	totalW := curX
	totalH := 0.0
	for r := 0; r < nRows; r++ {
		totalH += rowAsc[r] + rowDesc[r]
		if r+1 < nRows {
			totalH += rowGap
		}
	}
	axis := ommlAxisHeight(ctx)
	topY := ommlCalcStackTopY(n.BaseJc, axis, totalH, rowAsc[0], rowDesc[nRows-1])
	if ctx.measureOnly {
		return ommlBoxLayout{W: totalW, Asc: math.Max(-topY, 0), Desc: math.Max(topY+totalH, 0)}
	}
	var elems []SceneElement
	curY := topY
	for r := 0; r < nRows; r++ {
		baseY := curY + rowAsc[r]
		for c := 0; c < maxCols; c++ {
			b := grid[r][c]
			dx := colX[c]
			if maxCols > 1 && c%2 == 0 {
				dx = colX[c] + colW[c] - b.W
			} else if maxCols == 1 && (n.MaxDist || n.ObjDist) {
				dx = colX[c] + (colW[c]-b.W)*0.5
			}
			elems = append(elems, shiftOMMLElems(b.Elems, dx, baseY)...)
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
	uppGap, lowGap := ommlLimitGaps(ctx)
	var elems []SceneElement
	if !ctx.measureOnly {
		elems = append(elems, shiftOMMLElems(base.Elems, (colW-base.W)*0.5, 0)...)
	}
	asc, desc := base.Asc, base.Desc
	if n.Kind == ommlKindLimLow {
		by := base.Desc + lowGap + lim.Asc
		if !ctx.measureOnly {
			elems = append(elems, shiftOMMLElems(lim.Elems, (colW-lim.W)*0.5, by)...)
		}
		desc = by + lim.Desc
	} else {
		ty := -(base.Asc + uppGap + lim.Desc)
		if !ctx.measureOnly {
			elems = append(elems, shiftOMMLElems(lim.Elems, (colW-lim.W)*0.5, ty)...)
		}
		asc = -ty + lim.Asc
	}
	return ommlBoxLayout{W: colW, Asc: asc, Desc: desc, Elems: elems}
}

// layoutOMMLAcc 排版<m:acc>自适应宽度顶标重音并优先接入OpenType MATH表水平变体/组装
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
	xm := ommlTopAccentCenterX(ctx, n.Base, w, dx)
	var elems []SceneElement
	elems = append(elems, shiftOMMLElems(base.Elems, dx, 0)...)
	accCands := []string{n.Chr}
	switch n.Chr {
	case "\u0302":
		accCands = append(accCands, "\u02C6", "^")
	case "\u030C":
		accCands = append(accCands, "\u02C7")
	case "\u0303":
		accCands = append(accCands, "\u02DC", "~")
	case "\u20D7":
		accCands = append(accCands, "\u2192")
	case "\u20D6":
		accCands = append(accCands, "\u2190")
	case "\u20E1":
		accCands = append(accCands, "\u2194")
	case "\u0304":
		accCands = append(accCands, "\u00AF", "\u203E")
	}
	for _, cand := range accCands {
		if hBox, ok := buildOMMLMathVariantHorizontal(ctx, cand, base.W); ok {
			totalW := math.Max(w, hBox.W)
			if shiftX := (totalW - w) * 0.5; shiftX > 0 {
				elems = shiftOMMLElems(elems, shiftX, 0)
			}
			ax := (totalW - hBox.W) * 0.5
			ay := -(base.Asc + gap)
			elems = append(elems, shiftOMMLElems(hBox.Elems, ax, ay)...)
			return ommlBoxLayout{W: totalW, Asc: -ay + hBox.Asc, Desc: base.Desc, Elems: elems}
		}
	}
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
	st := buildSceneText(ctx.fonts, 0, 0, ctx.fontSize*0.8, ommlEffectiveMathFont(ctx), false, false, ctx.color, n.Chr)
	stAsc := st.Baseline - st.Y
	if stAsc <= 0 {
		stAsc = st.Height * 0.8
	}
	stH := math.Max(st.Height, accH)
	totalW := math.Max(w, st.Width)
	if shiftX := (totalW - w) * 0.5; shiftX > 0 {
		elems = shiftOMMLElems(elems, shiftX, 0)
	}
	accBot := -(base.Asc + gap)
	accTop := accBot - stH
	st.X = (totalW - st.Width) * 0.5
	st.Y = accTop
	st.Baseline = accTop + stAsc
	elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
	return ommlBoxLayout{W: totalW, Asc: -accTop, Desc: base.Desc, Elems: elems}
}

// layoutOMMLBar 排版<m:bar>上横线或下横线
// 入参: n 横线修饰节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的横线盒子结果
func layoutOMMLBar(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	base := layoutOMMLNode(n.Base, ctx)
	gap, thick := ommlBarMetrics(ctx, n.Pos == "bot")
	asc, desc := base.Asc, base.Desc
	if ctx.measureOnly {
		if n.Pos == "bot" {
			desc = base.Desc + gap + thick
		} else {
			asc = base.Asc + gap + thick
		}
		return ommlBoxLayout{W: base.W, Asc: asc, Desc: desc}
	}
	var pb gfxgo.PathBuilder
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

// buildOMMLGroupChrPath 按m:groupChr的真实字符构造自适应宽度的水平分组矢量符号路径
// 入参: chr 分组符号字符, isTop 是否位于基座上方, w 符号占宽, yTop 符号区域顶部纵坐标, yBot 符号区域底部纵坐标
// 返回: gfxgo.Path 构造完成的矢量路径, bool 是否已匹配内置矢量符号
func buildOMMLGroupChrPath(chr string, isTop bool, w, yTop, yBot float64) (gfxgo.Path, bool) {
	h := yBot - yTop
	xm := w * 0.5
	ym := 0.5 * (yTop + yBot)
	ah := math.Min(h*0.75, w*0.24)
	var pb gfxgo.PathBuilder
	switch chr {
	case "\u23DE", "\u23DF", "":
		upTip := chr == "\u23DE" || (chr != "\u23DF" && isTop)
		if upTip {
			pb.MoveTo(gfxgo.Pt(0, yBot))
			pb.CubicTo(gfxgo.Pt(0, yTop+h*0.4), gfxgo.Pt(xm-w*0.04, yBot-h*0.3), gfxgo.Pt(xm, yTop))
			pb.CubicTo(gfxgo.Pt(xm+w*0.04, yBot-h*0.3), gfxgo.Pt(w, yTop+h*0.4), gfxgo.Pt(w, yBot))
		} else {
			pb.MoveTo(gfxgo.Pt(0, yTop))
			pb.CubicTo(gfxgo.Pt(0, yBot-h*0.4), gfxgo.Pt(xm-w*0.04, yTop+h*0.3), gfxgo.Pt(xm, yBot))
			pb.CubicTo(gfxgo.Pt(xm+w*0.04, yTop+h*0.3), gfxgo.Pt(w, yBot-h*0.4), gfxgo.Pt(w, yTop))
		}
		return pb.Build(), true
	case "\u23B4":
		pb.MoveTo(gfxgo.Pt(0, yBot))
		pb.LineTo(gfxgo.Pt(0, yTop))
		pb.LineTo(gfxgo.Pt(w, yTop))
		pb.LineTo(gfxgo.Pt(w, yBot))
		return pb.Build(), true
	case "\u23B5":
		pb.MoveTo(gfxgo.Pt(0, yTop))
		pb.LineTo(gfxgo.Pt(0, yBot))
		pb.LineTo(gfxgo.Pt(w, yBot))
		pb.LineTo(gfxgo.Pt(w, yTop))
		return pb.Build(), true
	case "\u23DC":
		pb.MoveTo(gfxgo.Pt(0, yBot))
		pb.CubicTo(gfxgo.Pt(w*0.25, yTop-h*0.15), gfxgo.Pt(w*0.75, yTop-h*0.15), gfxgo.Pt(w, yBot))
		return pb.Build(), true
	case "\u23DD":
		pb.MoveTo(gfxgo.Pt(0, yTop))
		pb.CubicTo(gfxgo.Pt(w*0.25, yBot+h*0.15), gfxgo.Pt(w*0.75, yBot+h*0.15), gfxgo.Pt(w, yTop))
		return pb.Build(), true
	case "\u2190", "\u27F5":
		pb.MoveTo(gfxgo.Pt(0, ym))
		pb.LineTo(gfxgo.Pt(w, ym))
		pb.MoveTo(gfxgo.Pt(ah, ym-ah*0.65))
		pb.LineTo(gfxgo.Pt(0, ym))
		pb.LineTo(gfxgo.Pt(ah, ym+ah*0.65))
		return pb.Build(), true
	case "\u2192", "\u27F6":
		pb.MoveTo(gfxgo.Pt(0, ym))
		pb.LineTo(gfxgo.Pt(w, ym))
		pb.MoveTo(gfxgo.Pt(w-ah, ym-ah*0.65))
		pb.LineTo(gfxgo.Pt(w, ym))
		pb.LineTo(gfxgo.Pt(w-ah, ym+ah*0.65))
		return pb.Build(), true
	case "\u2194", "\u27F7":
		pb.MoveTo(gfxgo.Pt(0, ym))
		pb.LineTo(gfxgo.Pt(w, ym))
		pb.MoveTo(gfxgo.Pt(ah, ym-ah*0.65))
		pb.LineTo(gfxgo.Pt(0, ym))
		pb.LineTo(gfxgo.Pt(ah, ym+ah*0.65))
		pb.MoveTo(gfxgo.Pt(w-ah, ym-ah*0.65))
		pb.LineTo(gfxgo.Pt(w, ym))
		pb.LineTo(gfxgo.Pt(w-ah, ym+ah*0.65))
		return pb.Build(), true
	case "\u21D0", "\u27F8":
		sep := math.Max(h*0.22, 0.9)
		pb.MoveTo(gfxgo.Pt(ah*0.55, ym-sep))
		pb.LineTo(gfxgo.Pt(w, ym-sep))
		pb.MoveTo(gfxgo.Pt(ah*0.55, ym+sep))
		pb.LineTo(gfxgo.Pt(w, ym+sep))
		pb.MoveTo(gfxgo.Pt(ah, ym-ah*0.75))
		pb.LineTo(gfxgo.Pt(0, ym))
		pb.LineTo(gfxgo.Pt(ah, ym+ah*0.75))
		return pb.Build(), true
	case "\u21D2", "\u27F9":
		sep := math.Max(h*0.22, 0.9)
		pb.MoveTo(gfxgo.Pt(0, ym-sep))
		pb.LineTo(gfxgo.Pt(w-ah*0.55, ym-sep))
		pb.MoveTo(gfxgo.Pt(0, ym+sep))
		pb.LineTo(gfxgo.Pt(w-ah*0.55, ym+sep))
		pb.MoveTo(gfxgo.Pt(w-ah, ym-ah*0.75))
		pb.LineTo(gfxgo.Pt(w, ym))
		pb.LineTo(gfxgo.Pt(w-ah, ym+ah*0.75))
		return pb.Build(), true
	case "\u21D4", "\u27FA":
		sep := math.Max(h*0.22, 0.9)
		pb.MoveTo(gfxgo.Pt(ah*0.55, ym-sep))
		pb.LineTo(gfxgo.Pt(w-ah*0.55, ym-sep))
		pb.MoveTo(gfxgo.Pt(ah*0.55, ym+sep))
		pb.LineTo(gfxgo.Pt(w-ah*0.55, ym+sep))
		pb.MoveTo(gfxgo.Pt(ah, ym-ah*0.75))
		pb.LineTo(gfxgo.Pt(0, ym))
		pb.LineTo(gfxgo.Pt(ah, ym+ah*0.75))
		pb.MoveTo(gfxgo.Pt(w-ah, ym-ah*0.75))
		pb.LineTo(gfxgo.Pt(w, ym))
		pb.LineTo(gfxgo.Pt(w-ah, ym+ah*0.75))
		return pb.Build(), true
	case "\u0304", "\u00AF", "\u203E", "\u0332", "_", "-", "\u2500":
		pb.MoveTo(gfxgo.Pt(0, ym))
		pb.LineTo(gfxgo.Pt(w, ym))
		return pb.Build(), true
	}
	return gfxgo.Path{}, false
}

// layoutOMMLGroupChr 排版<m:groupChr>水平大括号、方括号、圆弧、长箭头等分组符号并严格按m:vertJc定位基线
// 入参: n 水平分组符号节点, ctx 公式排版上下文
// 返回: ommlBoxLayout 排版后的分组符号盒子结果
func layoutOMMLGroupChr(n *ommlNode, ctx ommlLayoutCtx) ommlBoxLayout {
	base := layoutOMMLNode(n.Base, ctx)
	w := math.Max(base.W, ctx.fontSize*0.6)
	thick := ommlRuleThickness(ctx.fontSize)
	gap := ctx.fontSize * 0.10
	symH := ctx.fontSize * 0.30
	isTop := n.Pos == "top"
	if !n.HasPos && (n.Chr == "\u23DE" || n.Chr == "\u23B4" || n.Chr == "\u23DC") {
		isTop = true
	}
	var yTop, yBot float64
	if isTop {
		yBot = -(base.Asc + gap)
		yTop = yBot - symH
	} else {
		yTop = base.Desc + gap
		yBot = yTop + symH
	}
	elems := make([]SceneElement, 0, len(base.Elems)+1)
	elems = append(elems, shiftOMMLElems(base.Elems, (w-base.W)*0.5, 0)...)
	asc, desc := base.Asc, base.Desc
	if hBox, ok := buildOMMLMathVariantHorizontal(ctx, n.Chr, w); ok {
		if hBox.W > w {
			elems = shiftOMMLElems(elems, (hBox.W-w)*0.5, 0)
			w = hBox.W
		}
		hx := (w - hBox.W) * 0.5
		if isTop {
			yBot = -(base.Asc + gap)
			yTop = yBot - hBox.Asc
			elems = append(elems, shiftOMMLElems(hBox.Elems, hx, yBot)...)
			asc = -yTop
		} else {
			yTop = base.Desc + gap
			yBot = yTop + hBox.Asc
			elems = append(elems, shiftOMMLElems(hBox.Elems, hx, yBot)...)
			desc = yBot
		}
	} else if p, ok := buildOMMLGroupChrPath(n.Chr, isTop, w, yTop, yBot); ok {
		elems = append(elems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    p,
				Stroke:  &SceneStroke{Paint: SolidScenePaint(ctx.color), Width: thick, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound, MiterLimit: 8},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
		if isTop {
			asc = -yTop + thick*0.5
		} else {
			desc = yBot + thick*0.5
		}
	} else {
		st := buildSceneText(ctx.fonts, 0, 0, ctx.fontSize*0.85, ommlEffectiveMathFont(ctx), false, false, ctx.color, n.Chr)
		stAsc := st.Baseline - st.Y
		stDesc := st.Height - stAsc
		if st.Width > w {
			dxBase := (st.Width - w) * 0.5
			elems = shiftOMMLElems(elems, dxBase, 0)
			w = st.Width
		}
		st.X = (w - st.Width) * 0.5
		if isTop {
			st.Baseline = -(base.Asc + gap + stDesc)
			st.Y = st.Baseline - stAsc
			yTop = st.Y
			yBot = st.Baseline + stDesc
			asc = -yTop
		} else {
			st.Baseline = base.Desc + gap + stAsc
			st.Y = st.Baseline - stAsc
			yTop = st.Y
			yBot = st.Baseline + stDesc
			desc = yBot
		}
		elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
	}
	vertJc := n.VertJc
	if !n.HasVertJc {
		if isTop {
			vertJc = "bot"
		} else {
			vertJc = "top"
		}
	}
	symOnBaseline := (isTop && vertJc == "top") || (!isTop && vertJc == "bot")
	if symOnBaseline {
		axis := ommlAxisHeight(ctx)
		symMid := 0.5 * (yTop + yBot)
		shiftY := -axis - symMid
		elems = shiftOMMLElems(elems, 0, shiftY)
		asc = math.Max(asc-shiftY, 0)
		desc = math.Max(desc+shiftY, 0)
	}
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
	if ctx.measureOnly {
		return ommlBoxLayout{W: x1, Asc: -y0 + thick*0.5, Desc: y1 + thick*0.5}
	}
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
	show := n.Show || !n.HasShow
	if !show {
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

// ommlHasCommandPrefix 判断字符串是否以独立LaTeX控制命令开头且后继非字母字符
// 入参: s 待检查源字符串, cmd 包含反斜杠的完整控制命令
// 返回: bool 是否严格匹配独立控制命令边界
func ommlHasCommandPrefix(s, cmd string) bool {
	if !strings.HasPrefix(s, cmd) {
		return false
	}
	if len(s) == len(cmd) {
		return true
	}
	r, _ := utf8.DecodeRuneInString(s[len(cmd):])
	return !unicode.IsLetter(r)
}

// resolvedNode 无副作用解析并返回当前MathFormula对应的语法树根节点
// 返回: *ommlNode 解析后的公式根节点
func (m *MathFormula) resolvedNode() *ommlNode {
	if m == nil {
		return nil
	}
	if len(m.RawXML) > 0 {
		if m.node != nil && (bytes.Equal(m.RawXML, m.parsedRaw) || bytes.Equal(m.RawXML, m.origRawXML)) {
			return m.node
		}
		n, err := parseOMMLBytesStrict(m.RawXML)
		if err != nil {
			return nil
		}
		return n
	}
	if m.node != nil && len(m.parsedRaw) == 0 && len(m.origRawXML) == 0 {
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
	var n *ommlNode
	if len(m.RawXML) > 0 && !(m.node != nil && (bytes.Equal(m.RawXML, m.parsedRaw) || bytes.Equal(m.RawXML, m.origRawXML))) {
		parsed, err := ParseOMML(m.RawXML)
		if err != nil {
			return nil, err
		}
		n = parsed.node
	} else {
		n = m.resolvedNode()
	}
	if n == nil {
		return nil, fmt.Errorf("%w: empty math formula", ErrUnsupportedFormat)
	}
	if m.Display {
		align := strings.TrimSpace(m.Align)
		if n.Kind != ommlKindMathPara {
			return marshalOMMLNode(&ommlNode{
				Kind:     ommlKindMathPara,
				JC:       align,
				HasJC:    align != "",
				Children: []*ommlNode{n},
			}), nil
		}
		if align != "" && (!n.HasJC || n.JC != align) {
			cp := *n
			cp.JC = align
			cp.HasJC = true
			return marshalOMMLNode(&cp), nil
		}
		return marshalOMMLNode(n), nil
	}
	if n.Kind == ommlKindMathPara {
		out := marshalOMMLNodeInline(n)
		if len(out) == 0 {
			return nil, fmt.Errorf("%w: empty math formula", ErrUnsupportedFormat)
		}
		return out, nil
	}
	return marshalOMMLNode(n), nil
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
	if lim := ommlEffectiveMaxDepth(p.maxDepth); lim > 0 && p.depth >= lim {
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
		if stop == 0 && ommlHasCommandPrefix(p.s[p.pos:], `\right`) {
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
	if lim := ommlEffectiveMaxDepth(p.maxDepth); lim > 0 && p.depth >= lim {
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
				p.pos++
				dr, dsz := p.peekRune()
				beg = string(dr)
				p.pos += dsz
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
		if ommlHasCommandPrefix(p.s[p.pos:], `\right`) {
			p.pos += len(`\right`)
			p.skipSpaces()
			if p.pos < len(p.s) {
				if p.s[p.pos] == '\\' && p.pos+1 < len(p.s) {
					p.pos++
					dr, dsz := p.peekRune()
					end = string(dr)
					p.pos += dsz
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
		return &ommlNode{Kind: ommlKindRun, Text: ommlExtractPlainText(arg), RunProps: ommlRunProps{Nor: true}}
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
	if lim := ommlEffectiveMaxDepth(p.maxDepth); lim > 0 && p.depth >= lim {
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
