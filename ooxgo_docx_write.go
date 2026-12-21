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
	"context"
	"crypto/sha256"
	"encoding/base64"
	"encoding/hex"
	"fmt"
	"io"
	"math"
	"path"
	"strconv"
	"strings"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// DOCX标准写出部件内容类型、命名空间与内置关系常量
const (
	docxCTStyles               = "application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"
	docxCTSettings             = "application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"
	docxCTNumbering            = "application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"
	docxCTHeader               = "application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"
	docxCTFooter               = "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"
	docxCTFootnotes            = "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"
	docxCTEndnotes             = "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml"
	docxCTComments             = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
	docxCTCommentsExtended     = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"
	docxCTCommentsExtensible   = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"
	docxCTPeople               = "application/vnd.openxmlformats-officedocument.wordprocessingml.people+xml"
	docxCTFontTable            = "application/vnd.openxmlformats-officedocument.wordprocessingml.fontTable+xml"
	docxCTObfuscatedFont       = "application/vnd.openxmlformats-officedocument.obfuscatedFont"
	docxCTTrueTypeFont         = "application/x-font-truetype"
	docxCTChartStyle           = "application/vnd.ms-office.chartstyle+xml"
	docxCTChartColorStyle      = "application/vnd.ms-office.chartcolorstyle+xml"
	docxRelTypeChartStyle      = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
	docxRelTypeChartColorStyle = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
	docxNSWord                 = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
	docxNSRel                  = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	docxNSWP                   = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
	docxNSDrawing              = "http://schemas.openxmlformats.org/drawingml/2006/main"
	docxNSPic                  = "http://schemas.openxmlformats.org/drawingml/2006/picture"
	docxNSWPS                  = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
	docxNSWPG                  = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
	docxNSChart                = "http://schemas.openxmlformats.org/drawingml/2006/chart"
	docxNSCX                   = "http://schemas.microsoft.com/office/drawing/2014/chartex"
	docxNSDiagram              = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
	docxNSMath                 = "http://schemas.openxmlformats.org/officeDocument/2006/math"
	docxNSMC                   = "http://schemas.openxmlformats.org/markup-compatibility/2006"
	docxNSVML                  = "urn:schemas-microsoft-com:vml"
	docxNSOffice               = "urn:schemas-microsoft-com:office:office"
	docxNSW10                  = "urn:schemas-microsoft-com:office:word"
	docxNSW14                  = "http://schemas.microsoft.com/office/word/2010/wordml"
	docxNSW15                  = "http://schemas.microsoft.com/office/word/2012/wordml"
	docxNSW16CEX               = "http://schemas.microsoft.com/office/word/2018/wordml/cex"
	docxRootXMLNS              = ` xmlns:w="` + docxNSWord + `" xmlns:r="` + docxNSRel + `" xmlns:wp="` + docxNSWP + `" xmlns:a="` + docxNSDrawing + `" xmlns:pic="` + docxNSPic + `" xmlns:wps="` + docxNSWPS + `" xmlns:wpg="` + docxNSWPG + `" xmlns:c="` + docxNSChart + `" xmlns:cx="` + docxNSCX + `" xmlns:dgm="` + docxNSDiagram + `" xmlns:m="` + docxNSMath + `" xmlns:mc="` + docxNSMC + `" xmlns:v="` + docxNSVML + `" xmlns:o="` + docxNSOffice + `" xmlns:w10="` + docxNSW10 + `" xmlns:w14="` + docxNSW14 + `" xmlns:w15="` + docxNSW15 + `" xmlns:w16cex="` + docxNSW16CEX + `"`
	docxXMLHeader              = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`
	docxWriteHeading1          = 22.0
	docxWriteHeading2          = 16.0
	docxWriteHeading3          = 14.0
	docxWriteHeading4          = 12.0
	docxWriteHeading5          = 11.0
	docxWriteHeading6          = 10.5
)

// docxWriteHeadingSizes 映射1至6级标题默认字号与段前段后距
var docxWriteHeadingSizes = [7][3]float64{
	{10.5, 0, 0},
	{docxWriteHeading1, 16, 8},
	{docxWriteHeading2, 13, 6},
	{docxWriteHeading3, 10, 4},
	{docxWriteHeading4, 8, 4},
	{docxWriteHeading5, 6, 2},
	{docxWriteHeading6, 4, 2},
}

// docxWriteFieldPart 表示拆分后的纯文本片段或动态域指令片段
type docxWriteFieldPart struct {
	text  string
	instr string
}

// docxWriteNumDef 记录写出word/numbering.xml时的单级或多级自动编号列表定义
type docxWriteNumDef struct {
	id         int
	multiLevel bool
	levels     []WordListLevel
}

// docxTOCHeadingEntry 保存目录缓存生成期间收集的标题文本、级别、书签名与估算页码
type docxTOCHeadingEntry struct {
	title    string
	level    int
	bookmark string
	page     int
}

// docxWriterState 维护单次DOCX整包序列化期间的部件关系、源包增量保真、图片去重、图表、修订、页眉页脚、书签、字体与列表编号状态
type docxWriterState struct {
	ow             *opcWriter
	srcPkg         *opcPackage
	doc            *WordDocument
	nextDocPrID    int
	nextMediaID    int
	nextChartID    int
	nextHeaderID   int
	nextFooterID   int
	nextBookmarkID int
	nextRevID      int
	nextFontID     int
	nextParaID     uint32
	partRelSeq     map[string]int
	partRelCache   map[string]string
	mediaCache     map[string]string
	copiedSrcParts map[string]string
	numDefs        []docxWriteNumDef
	numByKey       map[string]int
	numByListID    map[int]int
	commentReplies map[int][]int
}

// NewWordDocument 创建包含单个标准A4节（595.28x841.89pt与Word默认边距）的空白WordDocument
// 返回: *WordDocument 新建文档实例
func NewWordDocument() *WordDocument {
	sec := docxDefaultSection()
	return &WordDocument{
		Properties: DocProperties{Application: "ooxgo"},
		Sections:   []*WordSection{&sec},
	}
}

// docxNormalizeSection 为零值页面尺寸与边距补全标准A4默认参数
// 入参: sec 原始节配置
// 返回: WordSection 补全默认几何参数后的节配置
func docxNormalizeSection(sec WordSection) WordSection {
	if sec.PageWidth <= 0 {
		sec.PageWidth = docxDefaultPageWidth
	}
	if sec.PageHeight <= 0 {
		sec.PageHeight = docxDefaultPageHeight
	}
	if sec.MarginTop <= 0 && sec.MarginBottom <= 0 {
		sec.MarginTop = docxDefaultMarginTop
		sec.MarginBottom = docxDefaultMarginBot
	}
	if sec.MarginLeft <= 0 && sec.MarginRight <= 0 {
		sec.MarginLeft = docxDefaultMarginLeft
		sec.MarginRight = docxDefaultMarginRight
	}
	if sec.HeaderDist <= 0 {
		sec.HeaderDist = docxDefaultHeaderDist
	}
	if sec.FooterDist <= 0 {
		sec.FooterDist = docxDefaultFooterDist
	}
	return sec
}

// docxPtToTwips 将磅值四舍五入转换为Word整数Twips单位
// 入参: pt 磅值
// 返回: int64 Twips整数值
func docxPtToTwips(pt float64) int64 {
	return int64(math.Round(pt * twipsPerPt))
}

// docxPtToHalfPt 将磅值四舍五入转换为Word半磅单位
// 入参: pt 磅值
// 返回: int64 半磅整数值
func docxPtToHalfPt(pt float64) int64 {
	return int64(math.Round(pt * halfPtPerPt))
}

// docxWriteInt 将十进制整数零堆分配写入字节缓冲区
// 入参: b 目标字节缓冲区, v 待写入整数
func docxWriteInt(b *bytes.Buffer, v int64) {
	var tmp [24]byte
	b.Write(strconv.AppendInt(tmp[:0], v, 10))
}

// docxColorToHighlight 将高亮背景色匹配至最接近的Word标准16色高亮名称
// 入参: c 目标颜色
// 返回: string 最接近的Word标准高亮色名
func docxColorToHighlight(c gfxgo.Color) string {
	r := int(math.Round(clamp01(float64(c.R)) * 255.0))
	g := int(math.Round(clamp01(float64(c.G)) * 255.0))
	b := int(math.Round(clamp01(float64(c.B)) * 255.0))
	bestName := "yellow"
	bestDist := 1 << 30
	for name, rgb := range docxHighlightColors {
		dr := r - int(rgb[0])
		dg := g - int(rgb[1])
		db := b - int(rgb[2])
		d := dr*dr + dg*dg + db*db
		if d < bestDist {
			bestDist = d
			bestName = name
		}
	}
	return bestName
}

// docxIsHeaderFooterPart 判断指定部件路径是否为页眉或页脚部件
// 入参: part OPC部件路径
// 返回: bool 是否为页眉或页脚部件
func docxIsHeaderFooterPart(part string) bool {
	base := strings.ToLower(path.Base(cleanOPCPartPath(part)))
	return strings.HasPrefix(base, "header") || strings.HasPrefix(base, "footer")
}

// docxBuildTOCCacheBlocks 根据文档标题条目生成带书签超链接、点状前导符与PAGEREF页码缓存的TOC块列表
// 入参: entries 目录标题条目切片, title 目录标题文本, maxLevel 最大收录标题级别, availW 正文可用宽度，单位pt
// 返回: []WordBlock 目录缓存段落块切片
func docxBuildTOCCacheBlocks(entries []docxTOCHeadingEntry, title string, maxLevel int, availW float64) []WordBlock {
	if maxLevel <= 0 {
		maxLevel = 3
	}
	if maxLevel > 9 {
		maxLevel = 9
	}
	if availW <= 72.0 {
		availW = docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	}
	instr := `TOC \o "1-` + strconv.Itoa(maxLevel) + `" \h \z \u`
	var blocks []WordBlock
	if title != "" {
		spec := docxWriteHeadingSizes[1]
		blocks = append(blocks, WordBlock{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				StyleID:     "TOCHeading",
				Align:       "left",
				SpaceBefore: spec[1],
				SpaceAfter:  spec[2],
				KeepNext:    true,
				Runs: []WordRun{
					{
						Text:       title,
						FontFamily: "Calibri Light",
						FontSize:   16.0,
						Bold:       true,
						Color:      rgb8Color(0x2F, 0x54, 0x96),
					},
				},
			},
		})
	}
	if len(entries) == 0 {
		blocks = append(blocks, WordBlock{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				StyleID: "TOC1",
				Runs: []WordRun{
					{Text: "目录", FieldInstr: instr},
				},
			},
		})
		return blocks
	}
	for i, ent := range entries {
		indent := float64(max(ent.level-1, 0)) * 12.0
		pageStr := strconv.Itoa(max(ent.page, 1))
		runs := []WordRun{
			{
				Text:       ent.title,
				LinkURI:    "#" + ent.bookmark,
				FontFamily: "等线",
				FontSize:   10.5,
				Color:      gfxgo.Black,
			},
			{
				Tab:     true,
				LinkURI: "#" + ent.bookmark,
			},
			{
				Text:       pageStr,
				LinkURI:    "#" + ent.bookmark,
				FieldInstr: "PAGEREF " + ent.bookmark + ` \h`,
				FontFamily: "Calibri",
				FontSize:   10.5,
				Color:      gfxgo.Black,
			},
		}
		if i == 0 {
			runs[0].FieldInstr = instr
		}
		blocks = append(blocks, WordBlock{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				StyleID:    "TOC" + strconv.Itoa(min(max(ent.level, 1), 9)),
				Align:      "left",
				SpaceAfter: 3.0,
				IndentLeft: indent,
				TabStops:   []WordTabStop{{Pos: availW, Align: "right", Leader: "dot"}},
				Runs:       runs,
			},
		})
	}
	return blocks
}

// docxParagraphHeadingLevel 提取段落对应的1至9级标题大纲级别（非标题返回0）
// 入参: p 段落指针
// 返回: int 1至9级标题级别，非标题返回0
func docxParagraphHeadingLevel(p *WordParagraph) int {
	if p == nil {
		return 0
	}
	if p.OutlineLevel >= 1 && p.OutlineLevel <= 9 {
		return p.OutlineLevel
	}
	sid := strings.ToLower(strings.TrimSpace(p.StyleID))
	if strings.HasPrefix(sid, "heading") {
		if n, err := strconv.Atoi(strings.TrimSpace(strings.TrimPrefix(sid, "heading"))); err == nil && n >= 1 && n <= 9 {
			return n
		}
	}
	return 0
}

// docxFormatParaID 将无符号32位整数格式化为8位大写十六进制w14:paraId字符串
// 入参: v 无符号32位标识值
// 返回: string 8位大写十六进制paraId
func docxFormatParaID(v uint32) string {
	if v == 0 {
		v = 1
	}
	return fmt.Sprintf("%08X", v)
}

// docxEnsureHexParaID 校验并返回8位大写十六进制w14:paraId，无效时调用next分配新值
// 入参: s 候选paraId字符串, next 分配新paraId的回调函数
// 返回: string 合法的8位大写十六进制paraId
func docxEnsureHexParaID(s string, next func() string) string {
	s = strings.TrimSpace(s)
	if len(s) == 8 {
		valid := true
		for i := 0; i < 8; i++ {
			c := s[i]
			if !((c >= '0' && c <= '9') || (c >= 'A' && c <= 'F') || (c >= 'a' && c <= 'f')) {
				valid = false
				break
			}
		}
		if valid {
			return strings.ToUpper(s)
		}
	}
	return next()
}

// docxSplitFieldParts 将包含{PAGE}/{NUMPAGES}/{SECTIONPAGES}/{SECTION}的文本切分为普通文本与标准Word域指令片段
// 入参: text 待拆分文本
// 返回: []docxWriteFieldPart 文本与域指令片段切片
func docxSplitFieldParts(text string) []docxWriteFieldPart {
	tokens := [4]struct{ tok, instr string }{
		{docxFieldPageToken, " PAGE "},
		{docxFieldNumPagesToken, " NUMPAGES "},
		{docxFieldSectionPagesToken, " SECTIONPAGES "},
		{docxFieldSectionToken, " SECTION "},
	}
	hasAny := false
	for _, tk := range tokens {
		if strings.Contains(text, tk.tok) {
			hasAny = true
			break
		}
	}
	if !hasAny {
		return []docxWriteFieldPart{{text: text}}
	}
	var parts []docxWriteFieldPart
	rem := text
	for len(rem) > 0 {
		bestPos := -1
		bestIdx := -1
		for i, tk := range tokens {
			if idx := strings.Index(rem, tk.tok); idx >= 0 && (bestPos < 0 || idx < bestPos) {
				bestPos = idx
				bestIdx = i
			}
		}
		if bestPos < 0 {
			parts = append(parts, docxWriteFieldPart{text: rem})
			break
		}
		if bestPos > 0 {
			parts = append(parts, docxWriteFieldPart{text: rem[:bestPos]})
		}
		parts = append(parts, docxWriteFieldPart{instr: tokens[bestIdx].instr})
		rem = rem[bestPos+len(tokens[bestIdx].tok):]
	}
	return parts
}

// docxInferAutoListSpec 从静态列表标签推断真实自动编号格式（数字或项目符号）
// 入参: label 静态列表标签文本
// 返回: string 编号格式, string 级别文本模板, string 编号后缀类型
func docxInferAutoListSpec(label string) (numFmt, lvlText, suff string) {
	trimmed := strings.TrimRight(label, " \t")
	if trimmed == "" {
		return "", "", ""
	}
	suff = "nothing"
	if strings.HasSuffix(label, "\t") {
		suff = "tab"
	} else if len(trimmed) < len(label) {
		suff = "space"
	}
	if len(trimmed) >= 2 && trimmed[0] >= '1' && trimmed[0] <= '9' {
		sepIdx := -1
		for i := 0; i < len(trimmed); i++ {
			if trimmed[i] >= '0' && trimmed[i] <= '9' {
				continue
			}
			sepIdx = i
			break
		}
		if sepIdx > 0 {
			return "decimal", "%1" + trimmed[sepIdx:], suff
		}
	}
	if strings.HasPrefix(trimmed, "(") && strings.HasSuffix(trimmed, ")") && len(trimmed) > 2 {
		inner := trimmed[1 : len(trimmed)-1]
		isDig := true
		for _, r := range inner {
			if r < '0' || r > '9' {
				isDig = false
				break
			}
		}
		if isDig {
			return "decimal", "(%1)", suff
		}
	}
	return "bullet", trimmed, suff
}

// docxAlgSidFromName 将标准摘要算法名映射为ECMA-376的cryptAlgorithmSid整数值
// 入参: alg 摘要算法名称
// 返回: int ECMA-376算法编号
func docxAlgSidFromName(alg string) int {
	switch strings.ToUpper(strings.TrimSpace(alg)) {
	case "MD5":
		return 3
	case "SHA-1", "SHA1":
		return 4
	case "SHA-256", "SHA256":
		return 12
	case "SHA-384", "SHA384":
		return 13
	default:
		return 14
	}
}

// docxWriteProtectionAttrs 序列化保护哈希的ECMA-376加密算法、迭代次数、摘要与盐值XML属性
// 入参: b 目标字节缓冲区, ph 保护口令哈希结构
func docxWriteProtectionAttrs(b *bytes.Buffer, ph ProtectionHash) {
	if len(ph.Hash) == 0 {
		return
	}
	sid := docxAlgSidFromName(ph.Algorithm)
	spin := ph.SpinCount
	if spin <= 0 {
		spin = 100000
	}
	b.WriteString(` w:cryptProviderType="rsaAES" w:cryptAlgorithmClass="hash" w:cryptAlgorithmType="typeAny" w:cryptAlgorithmSid="`)
	docxWriteInt(b, int64(sid))
	b.WriteString(`" w:cryptSpinCount="`)
	docxWriteInt(b, int64(spin))
	b.WriteByte('"')
	b.WriteString(` w:hash="`)
	b.WriteString(base64.StdEncoding.EncodeToString(ph.Hash))
	b.WriteByte('"')
	if len(ph.Salt) > 0 {
		b.WriteString(` w:salt="`)
		b.WriteString(base64.StdEncoding.EncodeToString(ph.Salt))
		b.WriteByte('"')
	}
}

// docxWriteStylePPr 序列化样式定义中的<w:pPr>段落样式属性
// 入参: b 目标字节缓冲区, p 段落样式模板指针
func docxWriteStylePPr(b *bytes.Buffer, p *WordParagraph) {
	if p == nil {
		return
	}
	var ppr bytes.Buffer
	if p.KeepNext {
		ppr.WriteString(`<w:keepNext/>`)
	}
	if p.KeepLines {
		ppr.WriteString(`<w:keepLines/>`)
	}
	if p.PageBreakBefore {
		ppr.WriteString(`<w:pageBreakBefore/>`)
	}
	if p.WidowControl != nil {
		if *p.WidowControl {
			ppr.WriteString(`<w:widowControl/>`)
		} else {
			ppr.WriteString(`<w:widowControl w:val="0"/>`)
		}
	}
	hasAnyBdr := false
	for i := 0; i < 4; i++ {
		if p.Borders[i] != nil || p.ExplicitBorders[i] {
			hasAnyBdr = true
			break
		}
	}
	if hasAnyBdr {
		ppr.WriteString(`<w:pBdr>`)
		docxWriteBorderTagEx(&ppr, "top", p.Borders[0], p.BorderStyles[0], p.ExplicitBorders[0], 0)
		docxWriteBorderTagEx(&ppr, "left", p.Borders[3], p.BorderStyles[3], p.ExplicitBorders[3], 0)
		docxWriteBorderTagEx(&ppr, "bottom", p.Borders[2], p.BorderStyles[2], p.ExplicitBorders[2], 0)
		docxWriteBorderTagEx(&ppr, "right", p.Borders[1], p.BorderStyles[1], p.ExplicitBorders[1], 0)
		ppr.WriteString(`</w:pBdr>`)
	}
	if p.Shading != nil {
		ppr.WriteString(`<w:shd w:val="clear" w:color="auto" w:fill="`)
		ppr.WriteString(formatHexRGB(*p.Shading))
		ppr.WriteString(`"/>`)
	}
	if p.RTL {
		ppr.WriteString(`<w:bidi/>`)
	}
	if p.SpaceBefore > 0 || p.ExplicitSpaceBefore || p.SpaceAfter > 0 || p.ExplicitSpaceAfter || p.LineSpacing > 0 || p.LineRule != "" {
		ppr.WriteString(`<w:spacing`)
		if p.SpaceBefore > 0 || p.ExplicitSpaceBefore {
			ppr.WriteString(` w:before="`)
			docxWriteInt(&ppr, docxPtToTwips(p.SpaceBefore))
			ppr.WriteByte('"')
		}
		if p.SpaceAfter > 0 || p.ExplicitSpaceAfter {
			ppr.WriteString(` w:after="`)
			docxWriteInt(&ppr, docxPtToTwips(p.SpaceAfter))
			ppr.WriteByte('"')
		}
		if p.LineSpacing > 0 {
			switch p.LineRule {
			case "exact":
				ppr.WriteString(` w:line="`)
				docxWriteInt(&ppr, docxPtToTwips(p.LineSpacing))
				ppr.WriteString(`" w:lineRule="exact"`)
			case "atLeast":
				ppr.WriteString(` w:line="`)
				docxWriteInt(&ppr, docxPtToTwips(p.LineSpacing))
				ppr.WriteString(`" w:lineRule="atLeast"`)
			default:
				ppr.WriteString(` w:line="`)
				docxWriteInt(&ppr, int64(math.Round(p.LineSpacing*240.0)))
				ppr.WriteString(`" w:lineRule="auto"`)
			}
		}
		ppr.WriteString(`/>`)
	}
	if p.IndentLeft != 0 || p.IndentRight != 0 || p.FirstLine != 0 {
		ppr.WriteString(`<w:ind`)
		if p.IndentLeft != 0 {
			ppr.WriteString(` w:left="`)
			docxWriteInt(&ppr, docxPtToTwips(p.IndentLeft))
			ppr.WriteByte('"')
		}
		if p.IndentRight != 0 {
			ppr.WriteString(` w:right="`)
			docxWriteInt(&ppr, docxPtToTwips(p.IndentRight))
			ppr.WriteByte('"')
		}
		if p.FirstLine > 0 {
			ppr.WriteString(` w:firstLine="`)
			docxWriteInt(&ppr, docxPtToTwips(p.FirstLine))
			ppr.WriteByte('"')
		} else if p.FirstLine < 0 {
			ppr.WriteString(` w:hanging="`)
			docxWriteInt(&ppr, docxPtToTwips(-p.FirstLine))
			ppr.WriteByte('"')
		}
		ppr.WriteString(`/>`)
	}
	if p.ContextualSpacing {
		ppr.WriteString(`<w:contextualSpacing/>`)
	}
	if p.Align != "" && (p.Align != "left" || p.ExplicitAlign) {
		jc := p.Align
		if jc == "justify" {
			jc = "both"
		}
		ppr.WriteString(`<w:jc w:val="`)
		ppr.WriteString(jc)
		ppr.WriteString(`"/>`)
	}
	if p.OutlineLevel >= 1 && p.OutlineLevel <= 9 {
		ppr.WriteString(`<w:outlineLvl w:val="`)
		docxWriteInt(&ppr, int64(p.OutlineLevel-1))
		ppr.WriteString(`"/>`)
	}
	if ppr.Len() > 0 {
		b.WriteString(`<w:pPr>`)
		b.Write(ppr.Bytes())
		b.WriteString(`</w:pPr>`)
	}
}

// docxWriteStyleTblPr 序列化样式定义中的<w:tblPr>表格样式属性
// 入参: b 目标字节缓冲区, tbl 表格样式模板指针
func docxWriteStyleTblPr(b *bytes.Buffer, tbl *WordTable) {
	if tbl == nil {
		return
	}
	var tpr bytes.Buffer
	if tbl.Align != "" {
		tpr.WriteString(`<w:jc w:val="`)
		tpr.WriteString(tbl.Align)
		tpr.WriteString(`"/>`)
	}
	if tbl.CellSpacing > 0 {
		tpr.WriteString(`<w:tblCellSpacing w:w="`)
		docxWriteInt(&tpr, docxPtToTwips(tbl.CellSpacing))
		tpr.WriteString(`" w:type="dxa"/>`)
	}
	if tbl.Indent != 0 {
		tpr.WriteString(`<w:tblInd w:w="`)
		docxWriteInt(&tpr, docxPtToTwips(tbl.Indent))
		tpr.WriteString(`" w:type="dxa"/>`)
	}
	hasBdr := false
	for i := 0; i < 6; i++ {
		if tbl.Borders[i] != nil || tbl.ExplicitBorders[i] {
			hasBdr = true
			break
		}
	}
	if hasBdr {
		tpr.WriteString(`<w:tblBorders>`)
		docxWriteBorderTagEx(&tpr, "top", tbl.Borders[0], tbl.BorderStyles[0], tbl.ExplicitBorders[0], 0)
		docxWriteBorderTagEx(&tpr, "left", tbl.Borders[3], tbl.BorderStyles[3], tbl.ExplicitBorders[3], 0)
		docxWriteBorderTagEx(&tpr, "bottom", tbl.Borders[2], tbl.BorderStyles[2], tbl.ExplicitBorders[2], 0)
		docxWriteBorderTagEx(&tpr, "right", tbl.Borders[1], tbl.BorderStyles[1], tbl.ExplicitBorders[1], 0)
		docxWriteBorderTagEx(&tpr, "insideH", tbl.Borders[4], tbl.BorderStyles[4], tbl.ExplicitBorders[4], 0)
		docxWriteBorderTagEx(&tpr, "insideV", tbl.Borders[5], tbl.BorderStyles[5], tbl.ExplicitBorders[5], 0)
		tpr.WriteString(`</w:tblBorders>`)
	}
	if tbl.Shading != nil {
		tpr.WriteString(`<w:shd w:val="clear" w:color="auto" w:fill="`)
		tpr.WriteString(formatHexRGB(*tbl.Shading))
		tpr.WriteString(`"/>`)
	}
	if tbl.HasDefaultPadding[0] || tbl.HasDefaultPadding[1] || tbl.HasDefaultPadding[2] || tbl.HasDefaultPadding[3] {
		tpr.WriteString(`<w:tblCellMar>`)
		if tbl.HasDefaultPadding[0] {
			tpr.WriteString(`<w:top w:w="`)
			docxWriteInt(&tpr, docxPtToTwips(tbl.DefaultPadding[0]))
			tpr.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[3] {
			tpr.WriteString(`<w:left w:w="`)
			docxWriteInt(&tpr, docxPtToTwips(tbl.DefaultPadding[3]))
			tpr.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[2] {
			tpr.WriteString(`<w:bottom w:w="`)
			docxWriteInt(&tpr, docxPtToTwips(tbl.DefaultPadding[2]))
			tpr.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[1] {
			tpr.WriteString(`<w:right w:w="`)
			docxWriteInt(&tpr, docxPtToTwips(tbl.DefaultPadding[1]))
			tpr.WriteString(`" w:type="dxa"/>`)
		}
		tpr.WriteString(`</w:tblCellMar>`)
	}
	if tpr.Len() > 0 {
		b.WriteString(`<w:tblPr>`)
		b.Write(tpr.Bytes())
		b.WriteString(`</w:tblPr>`)
	}
}

// docxBuildStylesXMLWithCustom 生成含内置样式与全部自定义WordStyleDef的word/styles.xml消除StyleID悬空引用
// 入参: custom 自定义样式定义切片
// 返回: []byte 样式表XML字节切片
func docxBuildStylesXMLWithCustom(custom []WordStyleDef) []byte {
	customByID := make(map[string]WordStyleDef, len(custom))
	for _, c := range custom {
		if c.ID != "" {
			customByID[c.ID] = c
		}
	}
	emitted := make(map[string]bool)
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:styles xmlns:w="`)
	b.WriteString(docxNSWord)
	b.WriteString(`">`)
	b.WriteString(`<w:docDefaults><w:rPrDefault><w:rPr>`)
	b.WriteString(`<w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="等线" w:cs="Calibri"/>`)
	b.WriteString(`<w:sz w:val="21"/><w:szCs w:val="21"/>`)
	b.WriteString(`</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>`)
	if _, ov := customByID["Normal"]; !ov {
		b.WriteString(`<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>`)
		emitted["Normal"] = true
	}
	for lvl := 1; lvl <= 6; lvl++ {
		id := "Heading" + strconv.Itoa(lvl)
		if _, ov := customByID[id]; ov {
			continue
		}
		spec := docxWriteHeadingSizes[lvl]
		name := "heading " + strconv.Itoa(lvl)
		b.WriteString(`<w:style w:type="paragraph" w:styleId="`)
		b.WriteString(id)
		b.WriteString(`">`)
		b.WriteString(`<w:name w:val="`)
		b.WriteString(name)
		b.WriteString(`"/><w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>`)
		b.WriteString(`<w:pPr><w:keepNext/><w:keepLines/>`)
		b.WriteString(`<w:spacing w:before="`)
		docxWriteInt(&b, docxPtToTwips(spec[1]))
		b.WriteString(`" w:after="`)
		docxWriteInt(&b, docxPtToTwips(spec[2]))
		b.WriteString(`"/>`)
		b.WriteString(`<w:outlineLvl w:val="`)
		docxWriteInt(&b, int64(lvl-1))
		b.WriteString(`"/></w:pPr>`)
		b.WriteString(`<w:rPr><w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light" w:eastAsia="等线 Light"/><w:b/>`)
		if lvl <= 2 {
			b.WriteString(`<w:color w:val="2F5496"/>`)
		} else {
			b.WriteString(`<w:color w:val="1F3763"/>`)
		}
		hp := strconv.FormatInt(docxPtToHalfPt(spec[0]), 10)
		b.WriteString(`<w:sz w:val="`)
		b.WriteString(hp)
		b.WriteString(`"/><w:szCs w:val="`)
		b.WriteString(hp)
		b.WriteString(`"/></w:rPr></w:style>`)
		emitted[id] = true
	}
	if _, ov := customByID["DefaultParagraphFont"]; !ov {
		b.WriteString(`<w:style w:type="character" w:default="1" w:styleId="DefaultParagraphFont"><w:name w:val="Default Paragraph Font"/></w:style>`)
		emitted["DefaultParagraphFont"] = true
	}
	if _, ov := customByID["Hyperlink"]; !ov {
		b.WriteString(`<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:basedOn w:val="DefaultParagraphFont"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>`)
		emitted["Hyperlink"] = true
	}
	if _, ov := customByID["TableNormal"]; !ov {
		b.WriteString(`<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:tblPr><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>`)
		emitted["TableNormal"] = true
	}
	if _, ov := customByID["TableGrid"]; !ov {
		b.WriteString(`<w:style w:type="table" w:styleId="TableGrid"><w:name w:val="Table Grid"/><w:basedOn w:val="TableNormal"/><w:tblPr><w:tblBorders>`)
		b.WriteString(`<w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
		b.WriteString(`</w:tblBorders></w:tblPr></w:style>`)
		emitted["TableGrid"] = true
	}
	for _, st := range custom {
		if st.ID == "" || emitted[st.ID] {
			continue
		}
		emitted[st.ID] = true
		typ := strings.ToLower(strings.TrimSpace(st.Type))
		if typ == "" {
			typ = "paragraph"
		}
		b.WriteString(`<w:style w:type="`)
		b.WriteString(typ)
		b.WriteByte('"')
		if st.IsDefault {
			b.WriteString(` w:default="1"`)
		}
		b.WriteString(` w:styleId="`)
		b.Write(appendXMLEscaped(nil, st.ID))
		b.WriteString(`">`)
		name := st.Name
		if name == "" {
			name = st.ID
		}
		b.WriteString(`<w:name w:val="`)
		b.Write(appendXMLEscaped(nil, name))
		b.WriteString(`"/>`)
		if st.BasedOn != "" {
			b.WriteString(`<w:basedOn w:val="`)
			b.Write(appendXMLEscaped(nil, st.BasedOn))
			b.WriteString(`"/>`)
		}
		if st.Next != "" {
			b.WriteString(`<w:next w:val="`)
			b.Write(appendXMLEscaped(nil, st.Next))
			b.WriteString(`"/>`)
		}
		b.WriteString(`<w:qFormat/>`)
		if st.Paragraph != nil {
			docxWriteStylePPr(&b, st.Paragraph)
		}
		if st.Run != nil {
			docxWriteRPr(&b, *st.Run)
		}
		if st.Table != nil {
			docxWriteStyleTblPr(&b, st.Table)
		}
		if st.Cell != nil && st.Cell.Shading != nil {
			b.WriteString(`<w:tcPr><w:shd w:val="clear" w:color="auto" w:fill="`)
			b.WriteString(formatHexRGB(*st.Cell.Shading))
			b.WriteString(`"/></w:tcPr>`)
		}
		b.WriteString(`</w:style>`)
	}
	b.WriteString(`</w:styles>`)
	return b.Bytes()
}

// docxBuildSettingsXMLDoc 按完整WordDocument生成word/settings.xml（含修订开关、域更新与文档/写保护）
// 入参: d 文档对象, evenOdd 是否启用奇偶页不同页眉页脚, gutterTop 装订线是否置于页顶
// 返回: []byte 文档设置XML字节切片
func docxBuildSettingsXMLDoc(d *WordDocument, evenOdd, gutterTop bool) []byte {
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:settings xmlns:w="`)
	b.WriteString(docxNSWord)
	b.WriteString(`">`)
	b.WriteString(`<w:zoom w:percent="100"/>`)
	if d != nil && d.Protection != nil {
		pr := d.Protection
		if pr.WriteProtect || pr.WriteProtectRecommended || len(pr.WriteHash.Hash) > 0 {
			b.WriteString(`<w:writeProtection`)
			if pr.WriteProtectRecommended {
				b.WriteString(` w:recommended="1"`)
			}
			docxWriteProtectionAttrs(&b, pr.WriteHash)
			b.WriteString(`/>`)
		}
		if pr.Edit != "" || pr.Enforcement || len(pr.Hash.Hash) > 0 || len(pr.Password) > 0 {
			edit := pr.Edit
			if edit == "" {
				edit = "readOnly"
			}
			ph := pr.Hash
			if len(ph.Hash) == 0 && len(pr.Password) > 0 {
				if gen, err := hashProtectionPassword(pr.Password, "SHA-512", 100000); err == nil {
					ph = gen
				}
			}
			b.WriteString(`<w:documentProtection w:edit="`)
			b.WriteString(edit)
			b.WriteByte('"')
			if pr.Enforcement || len(ph.Hash) > 0 {
				b.WriteString(` w:enforcement="1"`)
			}
			docxWriteProtectionAttrs(&b, ph)
			b.WriteString(`/>`)
		}
	}
	if d != nil && d.MirrorMargins {
		b.WriteString(`<w:mirrorMargins/>`)
	}
	if gutterTop {
		b.WriteString(`<w:gutterAtTop/>`)
	}
	if evenOdd {
		b.WriteString(`<w:evenAndOddHeaders/>`)
	}
	if d != nil && d.TrackRevisions {
		b.WriteString(`<w:trackRevisions/>`)
	}
	if d != nil && d.UpdateFields {
		b.WriteString(`<w:updateFields w:val="true"/>`)
	}
	ts := docxDefaultTabStop
	if d != nil && d.DefaultTabStop > 0 {
		ts = d.DefaultTabStop
	}
	b.WriteString(`<w:defaultTabStop w:val="`)
	docxWriteInt(&b, docxPtToTwips(ts))
	b.WriteString(`"/>`)
	b.WriteString(`<w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat>`)
	b.WriteString(`</w:settings>`)
	return b.Bytes()
}

// docxWriteBorderTagEx 将单个SceneStroke或显式无边框序列化为Word边框XML元素（支持20+线型与space）
// 入参: b 目标字节缓冲区, tag 边框元素本地名, st 描边样式指针, style 边框线型名, explicitNone 是否显式写出无边框, spacePt 边框间距，单位pt
func docxWriteBorderTagEx(b *bytes.Buffer, tag string, st *SceneStroke, style string, explicitNone bool, spacePt float64) {
	if st == nil {
		if explicitNone {
			b.WriteString(`<w:`)
			b.WriteString(tag)
			b.WriteString(` w:val="none" w:sz="0" w:space="0" w:color="auto"/>`)
		}
		return
	}
	val := strings.TrimSpace(style)
	if val == "" {
		val = "single"
		switch st.Compound {
		case "dbl":
			val = "double"
		case "tri":
			val = "triple"
		case "thickThin":
			val = "thickThinSmallGap"
		case "thinThick":
			val = "thinThickSmallGap"
		default:
			if len(st.Dash) >= 6 {
				val = "dotDotDash"
			} else if len(st.Dash) >= 4 {
				val = "dotDash"
			} else if len(st.Dash) >= 2 {
				if st.Dash[0] <= st.Width*1.5 {
					val = "dotted"
				} else {
					val = "dashed"
				}
			}
		}
	}
	sz := int64(math.Round(st.Width * 8.0))
	if val == "double" || val == "thickThinSmallGap" || val == "thinThickSmallGap" {
		sz = int64(math.Round(st.Width * 8.0 / 2.2))
	} else if val == "triple" {
		sz = int64(math.Round(st.Width * 8.0 / 3.0))
	}
	if sz < 2 {
		sz = 2
	}
	clr := "000000"
	if st.Paint.Kind == ScenePaintSolid {
		clr = formatHexRGB(st.Paint.Color)
	}
	sp := strconv.FormatInt(int64(math.Round(math.Max(spacePt, 0))), 10)
	b.WriteString(`<w:`)
	b.WriteString(tag)
	b.WriteString(` w:val="`)
	b.WriteString(val)
	b.WriteString(`" w:sz="`)
	docxWriteInt(b, sz)
	b.WriteString(`" w:space="`)
	b.WriteString(sp)
	b.WriteString(`" w:color="`)
	b.WriteString(clr)
	b.WriteString(`"/>`)
}

// docxWriteBorderTag 兼容写出单个SceneStroke边框XML元素
// 入参: b 目标字节缓冲区, tag 边框元素本地名, st 描边样式指针
func docxWriteBorderTag(b *bytes.Buffer, tag string, st *SceneStroke) {
	docxWriteBorderTagEx(b, tag, st, "", false, 0)
}

// docxWriteDMLColor 写出DrawingML的<a:srgbClr>颜色及可选Alpha透明度子元素
// 入参: b 目标字节缓冲区, c 颜色值
func docxWriteDMLColor(b *bytes.Buffer, c gfxgo.Color) {
	b.WriteString(`<a:srgbClr val="`)
	b.WriteString(formatHexRGB(c))
	b.WriteString(`">`)
	if c.A > 0 && c.A < 0.999 {
		alpha := int64(math.Round(clamp01(float64(c.A)) * 100000.0))
		b.WriteString(`<a:alpha val="`)
		docxWriteInt(b, alpha)
		b.WriteString(`"/>`)
	}
	b.WriteString(`</a:srgbClr>`)
}

// docxWriteDMLFill 写出DrawingML纯色、线性/径向/路径渐变或图案填充XML节点
// 入参: b 目标字节缓冲区, paint 填充画刷定义指针
func docxWriteDMLFill(b *bytes.Buffer, paint *ScenePaint) {
	if paint == nil {
		b.WriteString(`<a:noFill/>`)
		return
	}
	switch paint.Kind {
	case ScenePaintSolid:
		b.WriteString(`<a:solidFill>`)
		docxWriteDMLColor(b, paint.Color)
		b.WriteString(`</a:solidFill>`)
	case ScenePaintLinear:
		b.WriteString(`<a:gradFill><a:gsLst>`)
		for _, st := range paint.Stops {
			pos := int64(math.Round(clamp01(st.Offset) * 100000.0))
			b.WriteString(`<a:gs pos="`)
			docxWriteInt(b, pos)
			b.WriteString(`">`)
			docxWriteDMLColor(b, st.Color)
			b.WriteString(`</a:gs>`)
		}
		b.WriteString(`</a:gsLst>`)
		ang := math.Atan2(paint.End.Y-paint.Start.Y, paint.End.X-paint.Start.X) * 180.0 / math.Pi
		if ang < 0 {
			ang += 360.0
		}
		b.WriteString(`<a:lin ang="`)
		docxWriteInt(b, int64(math.Round(ang*60000.0)))
		b.WriteString(`" scaled="1"/></a:gradFill>`)
	case ScenePaintRadial, ScenePaintPathGradient:
		b.WriteString(`<a:gradFill><a:gsLst>`)
		for _, st := range paint.Stops {
			pos := int64(math.Round(clamp01(st.Offset) * 100000.0))
			b.WriteString(`<a:gs pos="`)
			docxWriteInt(b, pos)
			b.WriteString(`">`)
			docxWriteDMLColor(b, st.Color)
			b.WriteString(`</a:gs>`)
		}
		b.WriteString(`</a:gsLst>`)
		pt := paint.PathType
		if pt == "" {
			pt = "circle"
		}
		b.WriteString(`<a:path path="`)
		b.WriteString(pt)
		b.WriteString(`"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/></a:path></a:gradFill>`)
	case ScenePaintPattern:
		pat := paint.Pattern
		if pat == "" {
			pat = "pct50"
		}
		b.WriteString(`<a:pattFill prst="`)
		b.WriteString(pat)
		b.WriteString(`"><a:fgClr>`)
		docxWriteDMLColor(b, paint.Color)
		b.WriteString(`</a:fgClr><a:bgClr>`)
		docxWriteDMLColor(b, paint.BgColor)
		b.WriteString(`</a:bgClr></a:pattFill>`)
	default:
		b.WriteString(`<a:noFill/>`)
	}
}

// docxWriteDMLStroke 写出DrawingML完整<a:ln>描边（含线宽/线帽/复合线/对齐/渐变/虚线/连接/起止箭头）
// 入参: b 目标字节缓冲区, st 描边样式指针
func docxWriteDMLStroke(b *bytes.Buffer, st *SceneStroke) {
	if st == nil || st.Paint.Kind == ScenePaintNone || st.Width <= 0 {
		return
	}
	b.WriteString(`<a:ln w="`)
	docxWriteInt(b, ptToEMU(st.Width))
	b.WriteByte('"')
	switch st.Cap {
	case gfxgo.CapRound:
		b.WriteString(` cap="rnd"`)
	case gfxgo.CapSquare:
		b.WriteString(` cap="sq"`)
	default:
		b.WriteString(` cap="flat"`)
	}
	if st.Compound != "" {
		b.WriteString(` cmpd="`)
		b.WriteString(st.Compound)
		b.WriteByte('"')
	}
	if st.Align != "" {
		b.WriteString(` algn="`)
		b.WriteString(st.Align)
		b.WriteByte('"')
	}
	b.WriteString(`>`)
	docxWriteDMLFill(b, &st.Paint)
	if len(st.Dash) >= 2 {
		if len(st.Dash) == 2 && st.Dash[0] <= st.Width*1.5 {
			b.WriteString(`<a:prstDash val="sysDot"/>`)
		} else if len(st.Dash) == 2 {
			b.WriteString(`<a:prstDash val="dash"/>`)
		} else if len(st.Dash) == 4 {
			b.WriteString(`<a:prstDash val="dashDot"/>`)
		} else {
			b.WriteString(`<a:custDash>`)
			for i := 0; i+1 < len(st.Dash); i += 2 {
				d := int64(math.Round((st.Dash[i] / math.Max(st.Width, 0.25)) * 100000.0))
				sp := int64(math.Round((st.Dash[i+1] / math.Max(st.Width, 0.25)) * 100000.0))
				b.WriteString(`<a:ds d="`)
				docxWriteInt(b, d)
				b.WriteString(`" sp="`)
				docxWriteInt(b, sp)
				b.WriteString(`"/>`)
			}
			b.WriteString(`</a:custDash>`)
		}
	}
	switch st.Join {
	case gfxgo.JoinRound:
		b.WriteString(`<a:round/>`)
	case gfxgo.JoinBevel:
		b.WriteString(`<a:bevel/>`)
	default:
		if st.MiterLimit > 0 {
			b.WriteString(`<a:miter lim="`)
			docxWriteInt(b, int64(math.Round(st.MiterLimit*100000.0)))
			b.WriteString(`"/>`)
		}
	}
	if st.HeadEnd != nil && st.HeadEnd.Type != "" && st.HeadEnd.Type != "none" {
		b.WriteString(`<a:headEnd type="`)
		b.WriteString(st.HeadEnd.Type)
		b.WriteByte('"')
		if st.HeadEnd.Width != "" {
			b.WriteString(` w="`)
			b.WriteString(st.HeadEnd.Width)
			b.WriteByte('"')
		}
		if st.HeadEnd.Length != "" {
			b.WriteString(` len="`)
			b.WriteString(st.HeadEnd.Length)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if st.TailEnd != nil && st.TailEnd.Type != "" && st.TailEnd.Type != "none" {
		b.WriteString(`<a:tailEnd type="`)
		b.WriteString(st.TailEnd.Type)
		b.WriteByte('"')
		if st.TailEnd.Width != "" {
			b.WriteString(` w="`)
			b.WriteString(st.TailEnd.Width)
			b.WriteByte('"')
		}
		if st.TailEnd.Length != "" {
			b.WriteString(` len="`)
			b.WriteString(st.TailEnd.Length)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	b.WriteString(`</a:ln>`)
}

// docxWriteRPr 将WordRun完整格式属性严格按ECMA-376元素顺序写出为<w:rPr>
// 入参: b 目标字节缓冲区, r 文本片段属性来源
func docxWriteRPr(b *bytes.Buffer, r WordRun) {
	var inner bytes.Buffer
	if r.FontAscii != "" || r.FontEastAsia != "" || r.FontCS != "" || r.FontFamily != "" {
		fa := r.FontAscii
		if fa == "" {
			fa = r.FontFamily
		}
		fea := r.FontEastAsia
		if fea == "" {
			fea = r.FontFamily
		}
		fcs := r.FontCS
		if fcs == "" {
			fcs = fa
		}
		inner.WriteString(`<w:rFonts`)
		if fa != "" {
			esc := string(appendXMLEscaped(nil, fa))
			inner.WriteString(` w:ascii="`)
			inner.WriteString(esc)
			inner.WriteString(`" w:hAnsi="`)
			inner.WriteString(esc)
			inner.WriteByte('"')
		}
		if fea != "" {
			esc := string(appendXMLEscaped(nil, fea))
			inner.WriteString(` w:eastAsia="`)
			inner.WriteString(esc)
			inner.WriteByte('"')
		}
		if fcs != "" {
			esc := string(appendXMLEscaped(nil, fcs))
			inner.WriteString(` w:cs="`)
			inner.WriteString(esc)
			inner.WriteByte('"')
		}
		inner.WriteString(`/>`)
	}
	if r.Bold {
		inner.WriteString(`<w:b/><w:bCs/>`)
	}
	if r.Italic {
		inner.WriteString(`<w:i/><w:iCs/>`)
	}
	if r.Caps {
		inner.WriteString(`<w:caps/>`)
	}
	if r.SmallCaps {
		inner.WriteString(`<w:smallCaps/>`)
	}
	if r.Strikeout {
		inner.WriteString(`<w:strike/>`)
	}
	if r.DoubleStrike {
		inner.WriteString(`<w:dstrike/>`)
	}
	if r.Hidden {
		inner.WriteString(`<w:vanish/>`)
	}
	if r.Color.A > 0 {
		inner.WriteString(`<w:color w:val="`)
		inner.WriteString(formatHexRGB(r.Color))
		inner.WriteString(`"/>`)
	}
	if r.CharSpacing != 0 {
		inner.WriteString(`<w:spacing w:val="`)
		docxWriteInt(&inner, docxPtToTwips(r.CharSpacing))
		inner.WriteString(`"/>`)
	}
	if r.CharScaleX > 0 && math.Abs(r.CharScaleX-1.0) > 0.005 {
		inner.WriteString(`<w:w w:val="`)
		docxWriteInt(&inner, int64(math.Round(r.CharScaleX*100.0)))
		inner.WriteString(`"/>`)
	}
	if r.Position != 0 {
		inner.WriteString(`<w:position w:val="`)
		docxWriteInt(&inner, docxPtToHalfPt(r.Position))
		inner.WriteString(`"/>`)
	}
	if r.FontSize > 0 {
		hp := strconv.FormatInt(docxPtToHalfPt(r.FontSize), 10)
		inner.WriteString(`<w:sz w:val="`)
		inner.WriteString(hp)
		inner.WriteString(`"/><w:szCs w:val="`)
		inner.WriteString(hp)
		inner.WriteString(`"/>`)
	}
	if r.Highlight != nil {
		inner.WriteString(`<w:highlight w:val="`)
		inner.WriteString(docxColorToHighlight(*r.Highlight))
		inner.WriteString(`"/>`)
	}
	if r.Underline || (r.UnderlineStyle != "" && r.UnderlineStyle != "none") {
		uVal := r.UnderlineStyle
		if uVal == "" {
			uVal = "single"
		}
		if uVal == "dashed" {
			uVal = "dash"
		}
		inner.WriteString(`<w:u w:val="`)
		inner.WriteString(uVal)
		inner.WriteByte('"')
		if r.UnderlineColor != nil {
			inner.WriteString(` w:color="`)
			inner.WriteString(formatHexRGB(*r.UnderlineColor))
			inner.WriteByte('"')
		}
		inner.WriteString(`/>`)
	}
	if r.Border != nil {
		docxWriteBorderTag(&inner, "bdr", r.Border)
	}
	if r.Shading != nil {
		inner.WriteString(`<w:shd w:val="clear" w:color="auto" w:fill="`)
		inner.WriteString(formatHexRGB(*r.Shading))
		inner.WriteString(`"/>`)
	}
	if r.Superscript {
		inner.WriteString(`<w:vertAlign w:val="superscript"/>`)
	} else if r.Subscript {
		inner.WriteString(`<w:vertAlign w:val="subscript"/>`)
	}
	if r.RTL {
		inner.WriteString(`<w:rtl/>`)
	}
	if r.EmphasisMark != "" && r.EmphasisMark != "none" {
		inner.WriteString(`<w:em w:val="`)
		inner.WriteString(r.EmphasisMark)
		inner.WriteString(`"/>`)
	}
	if inner.Len() > 0 {
		b.WriteString(`<w:rPr>`)
		b.Write(inner.Bytes())
		b.WriteString(`</w:rPr>`)
	}
}

// SetHeader 设置当前节富块页眉，kind合法值为"default"（常规页）/"first"（首页）/"even"（偶数页），缺省或未知值按"default"处理
// 入参: kind 页眉类型标识, hf 页眉内容指针
func (s *WordSection) SetHeader(kind string, hf *WordHeaderFooter) {
	if s == nil {
		return
	}
	switch strings.ToLower(strings.TrimSpace(kind)) {
	case "first":
		s.FirstHeader = hf
		if hf != nil {
			s.DifferentFirst = true
		}
	case "even":
		s.EvenHeader = hf
		if hf != nil {
			s.DifferentOddEven = true
		}
	default:
		s.Header = hf
	}
}

// SetFooter 设置当前节富块页脚，kind合法值为"default"（常规页）/"first"（首页）/"even"（偶数页），缺省或未知值按"default"处理
// 入参: kind 页脚类型标识, hf 页脚内容指针
func (s *WordSection) SetFooter(kind string, hf *WordHeaderFooter) {
	if s == nil {
		return
	}
	switch strings.ToLower(strings.TrimSpace(kind)) {
	case "first":
		s.FirstFooter = hf
		if hf != nil {
			s.DifferentFirst = true
		}
	case "even":
		s.EvenFooter = hf
		if hf != nil {
			s.DifferentOddEven = true
		}
	default:
		s.Footer = hf
	}
}

// docxEnsureLastSection 确保文档至少拥有一个非nil节并返回最后一节指针
// 返回: *WordSection 最后一节指针
func (d *WordDocument) docxEnsureLastSection() *WordSection {
	if len(d.Sections) == 0 || d.Sections[len(d.Sections)-1] == nil {
		sec := docxDefaultSection()
		if len(d.Sections) == 0 {
			d.Sections = append(d.Sections, &sec)
		} else {
			d.Sections[len(d.Sections)-1] = &sec
		}
	}
	return d.Sections[len(d.Sections)-1]
}

// AddSection 向文档追加新节（自动补全零值默认A4几何与页边距）并返回稳定堆指针
// 入参: sec 新节配置
// 返回: *WordSection 追加后的节指针
func (d *WordDocument) AddSection(sec WordSection) *WordSection {
	if d == nil {
		return nil
	}
	norm := docxNormalizeSection(sec)
	d.Sections = append(d.Sections, &norm)
	return &norm
}

// InsertSection 在指定索引处插入新节并返回其稳定堆指针（越界返回ErrOutOfRange）
// 入参: idx 目标插入0基索引, sec 新节配置
// 返回: *WordSection 插入后的节指针, error 参数或越界错误
func (d *WordDocument) InsertSection(idx int, sec WordSection) (*WordSection, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if idx < 0 || idx > len(d.Sections) {
		return nil, fmt.Errorf("ooxgo: section index %d out of range [0,%d]: %w", idx, len(d.Sections), ErrOutOfRange)
	}
	norm := docxNormalizeSection(sec)
	d.Sections = append(d.Sections, nil)
	copy(d.Sections[idx+1:], d.Sections[idx:])
	d.Sections[idx] = &norm
	return &norm, nil
}

// DeleteSection 删除指定索引处的节（越界返回ErrOutOfRange）
// 入参: idx 待删除节的0基索引
// 返回: error 参数或越界错误
func (d *WordDocument) DeleteSection(idx int) error {
	if d == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(d.Sections) {
		return fmt.Errorf("ooxgo: section index %d out of range [0,%d): %w", idx, len(d.Sections), ErrOutOfRange)
	}
	d.Sections = append(d.Sections[:idx], d.Sections[idx+1:]...)
	return nil
}

// Section 按索引获取指定节指针（越界返回ErrOutOfRange）
// 入参: idx 目标节的0基索引
// 返回: *WordSection 目标节指针, error 参数或越界错误
func (d *WordDocument) Section(idx int) (*WordSection, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if idx < 0 || idx >= len(d.Sections) {
		return nil, fmt.Errorf("ooxgo: section index %d out of range [0,%d): %w", idx, len(d.Sections), ErrOutOfRange)
	}
	if d.Sections[idx] == nil {
		sec := docxDefaultSection()
		d.Sections[idx] = &sec
	}
	return d.Sections[idx], nil
}

// SetSectionHeader 为指定节设置富块页眉，kind合法值为"default"（常规页）/"first"（首页）/"even"（偶数页），缺省或未知值按"default"处理
// 入参: secIdx 目标节0基索引, kind 页眉类型标识, hf 页眉内容指针
// 返回: error 节索引越界或空文档错误
func (d *WordDocument) SetSectionHeader(secIdx int, kind string, hf *WordHeaderFooter) error {
	sec, err := d.Section(secIdx)
	if err != nil {
		return err
	}
	sec.SetHeader(kind, hf)
	return nil
}

// SetSectionFooter 为指定节设置富块页脚，kind合法值为"default"（常规页）/"first"（首页）/"even"（偶数页），缺省或未知值按"default"处理
// 入参: secIdx 目标节0基索引, kind 页脚类型标识, hf 页脚内容指针
// 返回: error 节索引越界或空文档错误
func (d *WordDocument) SetSectionFooter(secIdx int, kind string, hf *WordHeaderFooter) error {
	sec, err := d.Section(secIdx)
	if err != nil {
		return err
	}
	sec.SetFooter(kind, hf)
	return nil
}

// AddParagraph 向文档最后一节追加段落并返回其指针
// 入参: p 段落定义
// 返回: *WordParagraph 追加后的段落指针
func (d *WordDocument) AddParagraph(p WordParagraph) *WordParagraph {
	if d == nil {
		return nil
	}
	sec := d.docxEnsureLastSection()
	cp := p
	sec.Blocks = append(sec.Blocks, WordBlock{Kind: "paragraph", Paragraph: &cp})
	return sec.Blocks[len(sec.Blocks)-1].Paragraph
}

// AddHeading 向文档最后一节追加1至6级标准大纲标题段落并返回其指针
// 入参: level 标题级别，超出范围自动钳制在1至6, text 标题文本
// 返回: *WordParagraph 追加后的标题段落指针
func (d *WordDocument) AddHeading(level int, text string) *WordParagraph {
	if level < 1 {
		level = 1
	}
	if level > 6 {
		level = 6
	}
	spec := docxWriteHeadingSizes[level]
	clr := rgb8Color(0x2F, 0x54, 0x96)
	if level >= 3 {
		clr = rgb8Color(0x1F, 0x37, 0x63)
	}
	return d.AddParagraph(WordParagraph{
		StyleID:      "Heading" + strconv.Itoa(level),
		OutlineLevel: level,
		Align:        "left",
		SpaceBefore:  spec[1],
		SpaceAfter:   spec[2],
		KeepNext:     true,
		KeepLines:    true,
		Runs: []WordRun{
			{
				Text:       text,
				FontFamily: "Calibri Light",
				FontSize:   spec[0],
				Bold:       true,
				Color:      clr,
			},
		},
	})
}

// AddTable 向文档最后一节追加表格并返回其指针
// 入参: tbl 表格定义
// 返回: *WordTable 追加后的表格指针
func (d *WordDocument) AddTable(tbl WordTable) *WordTable {
	if d == nil {
		return nil
	}
	sec := d.docxEnsureLastSection()
	cp := tbl
	sec.Blocks = append(sec.Blocks, WordBlock{Kind: "table", Table: &cp})
	return sec.Blocks[len(sec.Blocks)-1].Table
}

// AddImage 向文档最后一节追加内嵌或浮动图像段落（未指定尺寸时自动按图像像素与版心换算）并返回段落指针
// 入参: img 图像对象定义
// 返回: *WordParagraph 包含该图像的段落指针
func (d *WordDocument) AddImage(img WordImage) *WordParagraph {
	if d == nil {
		return nil
	}
	sec := d.docxEnsureLastSection()
	cp := img
	if cp.Format == "" && len(cp.Data) > 0 {
		cp.Format = baseimg.Detect(cp.Data)
	}
	if (cp.Width <= 0 || cp.Height <= 0) && len(cp.Data) > 0 {
		if info, err := baseimg.Probe(cp.Data); err == nil && info.Width > 0 && info.Height > 0 {
			dpiX, dpiY := info.DPIX, info.DPIY
			if dpiX <= 0 {
				dpiX = 96.0
			}
			if dpiY <= 0 {
				dpiY = 96.0
			}
			natW := float64(info.Width) * 72.0 / dpiX
			natH := float64(info.Height) * 72.0 / dpiY
			maxW := sec.PageWidth - sec.MarginLeft - sec.MarginRight
			if maxW <= 0 {
				maxW = docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
			}
			if cp.Width <= 0 && cp.Height <= 0 {
				cp.Width, cp.Height = natW, natH
				if cp.Width > maxW {
					scale := maxW / cp.Width
					cp.Width *= scale
					cp.Height *= scale
				}
			} else if cp.Width <= 0 {
				cp.Width = cp.Height * (natW / natH)
			} else {
				cp.Height = cp.Width * (natH / natW)
			}
		}
	}
	if cp.Width <= 0 {
		cp.Width = 72.0
	}
	if cp.Height <= 0 {
		cp.Height = 72.0
	}
	if !cp.Inline && cp.Wrap == "" {
		cp.Inline = true
	}
	return d.AddParagraph(WordParagraph{
		Runs: []WordRun{
			{Image: &cp},
		},
	})
}

// AddChart 向文档最后一节追加原生可编辑DrawingML图表段落并返回段落指针
// 入参: chart 图表对象, widthPt 图表宽度，单位pt，非正数默认360, heightPt 图表高度，单位pt，非正数默认220
// 返回: *WordParagraph 包含该图表的段落指针
func (d *WordDocument) AddChart(chart *Chart, widthPt, heightPt float64) *WordParagraph {
	if chart == nil {
		return d.AddParagraph(WordParagraph{})
	}
	if widthPt <= 0 {
		widthPt = 360.0
	}
	if heightPt <= 0 {
		heightPt = 220.0
	}
	return d.AddParagraph(WordParagraph{
		Runs: []WordRun{
			{
				Chart: &WordChart{
					Chart:  chart,
					Width:  widthPt,
					Height: heightPt,
					Inline: true,
					Alt:    chart.Title,
				},
			},
		},
	})
}

// AddStyle 注册或覆盖自定义Word样式定义以在word/styles.xml中完整写出
// 入参: def 样式定义
func (d *WordDocument) AddStyle(def WordStyleDef) {
	if d == nil || def.ID == "" {
		return
	}
	for i := range d.Styles {
		if d.Styles[i].ID == def.ID {
			d.Styles[i] = def
			return
		}
	}
	d.Styles = append(d.Styles, def)
}

// AddComment 追加批注条目并与目标段落绑定批注范围，返回新分配的批注ID
// 入参: author 批注作者, text 批注正文文本, targetPara 绑定批注范围的目标段落，可为nil
// 返回: int 新分配的批注ID
func (d *WordDocument) AddComment(author, text string, targetPara *WordParagraph) int {
	if d == nil {
		return 0
	}
	nextID := 1
	for _, c := range d.Comments {
		if c.ID >= nextID {
			nextID = c.ID + 1
		}
	}
	initials := ""
	if author != "" {
		rs := []rune(author)
		initials = string(rs[0])
	}
	paraID := fmt.Sprintf("1000%04X", nextID&0xFFFF)
	d.Comments = append(d.Comments, WordComment{
		ID:       nextID,
		Author:   author,
		Initials: initials,
		ParaID:   paraID,
		Blocks: []WordBlock{
			{
				Kind: "paragraph",
				Paragraph: &WordParagraph{
					Runs: []WordRun{{Text: text}},
				},
			},
		},
	})
	if targetPara != nil {
		targetPara.CommentIDs = docxAppendUniqueInt(targetPara.CommentIDs, nextID)
	}
	return nextID
}

// ReplyComment 在指定父批注下追加Office365现代线程回复批注并返回新批注ID
// 入参: parentID 父批注ID, author 回复作者, text 回复正文文本
// 返回: int 新分配的回复批注ID, error 参数为空或父批注不存在错误
func (d *WordDocument) ReplyComment(parentID int, author, text string) (int, error) {
	if d == nil {
		return 0, ErrNilArgument
	}
	parentIdx := -1
	nextID := 1
	for i := range d.Comments {
		if d.Comments[i].ID == parentID {
			parentIdx = i
		}
		if d.Comments[i].ID >= nextID {
			nextID = d.Comments[i].ID + 1
		}
	}
	if parentIdx < 0 {
		return 0, fmt.Errorf("ooxgo: parent comment %d: %w", parentID, ErrNotFound)
	}
	if d.Comments[parentIdx].ParaID == "" {
		d.Comments[parentIdx].ParaID = fmt.Sprintf("1000%04X", d.Comments[parentIdx].ID&0xFFFF)
	}
	initials := ""
	if author != "" {
		rs := []rune(author)
		initials = string(rs[0])
	}
	reply := WordComment{
		ID:           nextID,
		Author:       author,
		Initials:     initials,
		ParaID:       fmt.Sprintf("1000%04X", nextID&0xFFFF),
		ParentParaID: d.Comments[parentIdx].ParaID,
		Blocks: []WordBlock{
			{
				Kind: "paragraph",
				Paragraph: &WordParagraph{
					Runs: []WordRun{{Text: text}},
				},
			},
		},
	}
	d.Comments = append(d.Comments, reply)
	return nextID, nil
}

// ResolveComment 更新指定ID批注的现代线程解决状态（未找到返回ErrNotFound）
// 入参: id 批注ID, resolved 是否标记为已解决
// 返回: error 参数为空或批注不存在错误
func (d *WordDocument) ResolveComment(id int, resolved bool) error {
	if d == nil {
		return ErrNilArgument
	}
	for i := range d.Comments {
		if d.Comments[i].ID == id {
			if d.Comments[i].ParaID == "" {
				d.Comments[i].ParaID = fmt.Sprintf("1000%04X", d.Comments[i].ID&0xFFFF)
			}
			d.Comments[i].Done = resolved
			return nil
		}
	}
	return fmt.Errorf("ooxgo: comment %d: %w", id, ErrNotFound)
}

// DeleteComment 按ID删除批注并同步清理全文档段落与Run上的批注范围引用
// 入参: id 待删除批注ID
// 返回: bool 是否找到并删除了对应批注
func (d *WordDocument) DeleteComment(id int) bool {
	if d == nil {
		return false
	}
	found := false
	kept := d.Comments[:0]
	for _, c := range d.Comments {
		if c.ID == id {
			found = true
			continue
		}
		kept = append(kept, c)
	}
	d.Comments = kept
	if found {
		for _, sec := range d.Sections {
			if sec == nil {
				continue
			}
			docxStripCommentIDsFromBlocks(sec.Blocks, id)
			for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
				if hf != nil {
					docxStripCommentIDsFromBlocks(hf.Blocks, id)
				}
			}
		}
		for i := range d.Footnotes {
			docxStripCommentIDsFromBlocks(d.Footnotes[i].Blocks, id)
		}
		for i := range d.Endnotes {
			docxStripCommentIDsFromBlocks(d.Endnotes[i].Blocks, id)
		}
	}
	return found
}

// collectTOCHeadings 收集文档内1至maxLevel级标题、自动绑定唯一书签并估算各标题所在页码
// 入参: maxLevel 最大收录标题级别
// 返回: []docxTOCHeadingEntry 目录标题条目切片
func (d *WordDocument) collectTOCHeadings(maxLevel int) []docxTOCHeadingEntry {
	if d == nil {
		return nil
	}
	if maxLevel <= 0 {
		maxLevel = 3
	}
	if maxLevel > 9 {
		maxLevel = 9
	}
	usedBM := make(map[string]bool, len(d.Bookmarks))
	for _, bm := range d.Bookmarks {
		if bm.Name != "" {
			usedBM[bm.Name] = true
		}
	}
	tocSeq := 10001
	allocBM := func() string {
		for {
			name := "_Toc" + strconv.Itoa(tocSeq)
			tocSeq++
			if !usedBM[name] {
				usedBM[name] = true
				return name
			}
		}
	}
	var entries []docxTOCHeadingEntry
	curPage := 1
	curY := 0.0
	for si, sec := range d.Sections {
		if sec == nil {
			continue
		}
		norm := docxNormalizeSection(*sec)
		pageH := math.Max(144.0, norm.PageHeight-norm.MarginTop-norm.MarginBottom)
		if si > 0 && !strings.EqualFold(sec.SectionType, "continuous") {
			curPage++
			curY = 0
		}
		var walk func(blks []WordBlock)
		walk = func(blks []WordBlock) {
			for i := range blks {
				blk := &blks[i]
				if blk.Kind == "sdt" && blk.SDT != nil {
					if blk.SDT.isTOC {
						curY += float64(max(len(blk.SDT.Blocks), 1)) * 18.0
						continue
					}
					walk(blk.SDT.Blocks)
					continue
				}
				if blk.Kind == "table" && blk.Table != nil {
					estH := float64(max(len(blk.Table.Rows), 1)) * 22.0
					if curY > 0 && curY+estH > pageH {
						curPage++
						curY = 0
					}
					curY += estH
					continue
				}
				if blk.Kind == "paragraph" && blk.Paragraph != nil {
					p := blk.Paragraph
					if p.PageBreakBefore && curY > 0 {
						curPage++
						curY = 0
					}
					lvl := docxParagraphHeadingLevel(p)
					if lvl >= 1 && lvl <= maxLevel {
						txt := strings.TrimSpace(docxParagraphPlainText(p))
						if txt != "" {
							bmName := ""
							for _, existing := range p.Bookmarks {
								if strings.HasPrefix(existing, "_Toc") {
									bmName = existing
									break
								}
							}
							if bmName == "" && len(p.Bookmarks) > 0 {
								bmName = p.Bookmarks[0]
							}
							if bmName == "" {
								bmName = allocBM()
								p.Bookmarks = append(p.Bookmarks, bmName)
								d.Bookmarks = append(d.Bookmarks, WordBookmark{Name: bmName, Page: curPage - 1})
							}
							entries = append(entries, docxTOCHeadingEntry{
								title:    txt,
								level:    lvl,
								bookmark: bmName,
								page:     curPage,
							})
						}
					}
					estH := math.Max(16.0, p.SpaceBefore+p.SpaceAfter+15.0)
					if curY+estH > pageH {
						curPage++
						curY = estH
					} else {
						curY += estH
					}
					for _, r := range p.Runs {
						if r.PageBreak {
							curPage++
							curY = 0
						}
					}
				}
			}
		}
		walk(sec.Blocks)
	}
	return entries
}

// AddTOC 向文档最后一节追加带真实缓存条目的TOC目录SDT块并开启打开时域更新
// 入参: title 目录标题文本, maxLevel 最大收录标题级别，非正数默认3
// 返回: *WordParagraph 目录块末段落指针
func (d *WordDocument) AddTOC(title string, maxLevel int) *WordParagraph {
	if d == nil {
		return nil
	}
	if maxLevel <= 0 {
		maxLevel = 3
	}
	if maxLevel > 9 {
		maxLevel = 9
	}
	d.UpdateFields = true
	sec := d.docxEnsureLastSection()
	availW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight-sec.Gutter)
	entries := d.collectTOCHeadings(maxLevel)
	tocBlocks := docxBuildTOCCacheBlocks(entries, title, maxLevel, availW)
	sdt := &WordSDT{
		Tag:       "TOC",
		Alias:     "Table of Contents",
		Type:      "richText",
		Blocks:    tocBlocks,
		isTOC:     true,
		tocTitle:  title,
		tocMaxLvl: maxLevel,
	}
	sec.Blocks = append(sec.Blocks, WordBlock{Kind: "sdt", SDT: sdt})
	d.SDTs = append(d.SDTs, sdt)
	if len(sdt.Blocks) > 0 && sdt.Blocks[len(sdt.Blocks)-1].Paragraph != nil {
		return sdt.Blocks[len(sdt.Blocks)-1].Paragraph
	}
	return nil
}

// UpdateTOC 刷新文档中全部TOC目录内容控件的标题、书签超链接与估算页码缓存
// 入参: maxLevel 最大收录标题级别，非正数沿用各TOC自身配置
func (d *WordDocument) UpdateTOC(maxLevel int) {
	if d == nil {
		return
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		availW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight-sec.Gutter)
		for i := range sec.Blocks {
			if sec.Blocks[i].Kind == "sdt" && sec.Blocks[i].SDT != nil && sec.Blocks[i].SDT.isTOC {
				lvl := maxLevel
				if lvl <= 0 {
					lvl = sec.Blocks[i].SDT.tocMaxLvl
				}
				if lvl <= 0 {
					lvl = 3
				}
				entries := d.collectTOCHeadings(lvl)
				sec.Blocks[i].SDT.Blocks = docxBuildTOCCacheBlocks(entries, sec.Blocks[i].SDT.tocTitle, lvl, availW)
			}
		}
	}
}

// AddField 向文档最后一节追加带标准复杂域指令与缓存显示文本的段落并返回指针
// 入参: instr 域指令文本, display 缓存显示文本
// 返回: *WordParagraph 追加后的段落指针
func (d *WordDocument) AddField(instr, display string) *WordParagraph {
	if d == nil {
		return nil
	}
	return d.AddParagraph(WordParagraph{
		Runs: []WordRun{
			{
				Text:       display,
				FieldInstr: strings.TrimSpace(instr),
			},
		},
	})
}

// SetHeader 设置当前节常规页眉纯文本内容（设置"default"/"first"/"even"富块页眉请使用SetSectionHeader或WordSection.SetHeader）
// 入参: text 页眉纯文本
func (d *WordDocument) SetHeader(text string) {
	if d == nil {
		return
	}
	sec := d.docxEnsureLastSection()
	sec.Header = &WordHeaderFooter{
		Blocks: []WordBlock{
			{
				Kind: "paragraph",
				Paragraph: &WordParagraph{
					Align: "center",
					Runs:  []WordRun{{Text: text, FontSize: 9.0}},
				},
			},
		},
	}
}

// SetFooter 设置当前节常规页脚纯文本内容（设置"default"/"first"/"even"富块页脚请使用SetSectionFooter或WordSection.SetFooter）
// 入参: text 页脚纯文本
func (d *WordDocument) SetFooter(text string) {
	if d == nil {
		return
	}
	sec := d.docxEnsureLastSection()
	sec.Footer = &WordHeaderFooter{
		Blocks: []WordBlock{
			{
				Kind: "paragraph",
				Paragraph: &WordParagraph{
					Align: "center",
					Runs:  []WordRun{{Text: text, FontSize: 9.0}},
				},
			},
		},
	}
}

// SetWatermark 在当前节页眉背景层设置居中斜向半透明文字水印
// 入参: text 水印文字, color 水印颜色，Alpha为0时使用浅灰默认色, fontSize 水印字号，单位pt，非正数默认54
func (d *WordDocument) SetWatermark(text string, color gfxgo.Color, fontSize float64) {
	if d == nil || text == "" {
		return
	}
	sec := d.docxEnsureLastSection()
	if fontSize <= 0 {
		fontSize = 54.0
	}
	if color.A == 0 {
		color = gfxgo.Color{R: 0.72, G: 0.72, B: 0.72, A: 0.35}
	}
	w := math.Max(float64(len([]rune(text)))*fontSize*1.1, 240.0)
	h := fontSize * 1.6
	wmShape := &WordShape{
		PresetGeom: "rect",
		Width:      w,
		Height:     h,
		Inline:     false,
		Rotation:   -45,
		BehindDoc:  true,
		Wrap:       "none",
		TextVAlign: "ctr",
		Anchor: &WordAnchor{
			RelFromH:     "page",
			RelFromV:     "page",
			AlignH:       "center",
			AlignV:       "center",
			BehindDoc:    true,
			LayoutInCell: true,
			AllowOverlap: true,
		},
		Blocks: []WordBlock{
			{
				Kind: "paragraph",
				Paragraph: &WordParagraph{
					Align: "center",
					Runs:  []WordRun{{Text: text, FontSize: fontSize, Color: color}},
				},
			},
		},
	}
	wmBlock := WordBlock{
		Kind:      "paragraph",
		Paragraph: &WordParagraph{Runs: []WordRun{{Shape: wmShape}}},
	}
	if sec.Header == nil {
		sec.Header = &WordHeaderFooter{Blocks: []WordBlock{wmBlock}}
	} else {
		sec.Header.Blocks = append([]WordBlock{wmBlock}, sec.Header.Blocks...)
	}
}

// AddPageBreak 向文档最后一节追加显式分页符段落并返回指针
// 返回: *WordParagraph 分页符段落指针
func (d *WordDocument) AddPageBreak() *WordParagraph {
	return d.AddParagraph(WordParagraph{
		Runs: []WordRun{{PageBreak: true}},
	})
}

// DeleteBlock 按节索引与块索引删除指定正文块
// 入参: sectionIdx 节0基索引, blockIdx 块0基索引
// 返回: error 空文档或索引越界错误
func (d *WordDocument) DeleteBlock(sectionIdx, blockIdx int) error {
	if d == nil {
		return ErrNilArgument
	}
	if sectionIdx < 0 || sectionIdx >= len(d.Sections) || d.Sections[sectionIdx] == nil {
		return fmt.Errorf("ooxgo: section index %d out of range [0,%d): %w", sectionIdx, len(d.Sections), ErrOutOfRange)
	}
	sec := d.Sections[sectionIdx]
	if blockIdx < 0 || blockIdx >= len(sec.Blocks) {
		return fmt.Errorf("ooxgo: block index %d out of range [0,%d): %w", blockIdx, len(sec.Blocks), ErrOutOfRange)
	}
	sec.Blocks = append(sec.Blocks[:blockIdx], sec.Blocks[blockIdx+1:]...)
	return nil
}

// InsertBlock 在指定节的指定块位置插入新块（支持插在末尾）
// 入参: sectionIdx 节0基索引, blockIdx 目标插入0基索引, blk 待插入块
// 返回: error 空文档或索引越界错误
func (d *WordDocument) InsertBlock(sectionIdx, blockIdx int, blk WordBlock) error {
	if d == nil {
		return ErrNilArgument
	}
	if sectionIdx < 0 || sectionIdx >= len(d.Sections) || d.Sections[sectionIdx] == nil {
		return fmt.Errorf("ooxgo: section index %d out of range [0,%d): %w", sectionIdx, len(d.Sections), ErrOutOfRange)
	}
	sec := d.Sections[sectionIdx]
	if blockIdx < 0 || blockIdx > len(sec.Blocks) {
		return fmt.Errorf("ooxgo: block index %d out of range [0,%d]: %w", blockIdx, len(sec.Blocks), ErrOutOfRange)
	}
	sec.Blocks = append(sec.Blocks, WordBlock{})
	copy(sec.Blocks[blockIdx+1:], sec.Blocks[blockIdx:])
	sec.Blocks[blockIdx] = blk
	return nil
}

// SetProtection 设置文档编辑保护模式与可选SHA-512口令哈希，edit合法值为"readOnly"/"comments"/"trackedChanges"/"forms"（空值默认"readOnly"）
// 入参: edit 编辑保护类型, password 明文保护口令，为空表示无口令保护
// 返回: error 空文档或口令哈希错误
func (d *WordDocument) SetProtection(edit string, password []byte) error {
	if d == nil {
		return ErrNilArgument
	}
	if edit == "" {
		edit = "readOnly"
	}
	if d.Protection == nil {
		d.Protection = &WordProtection{}
	}
	d.Protection.Edit = edit
	d.Protection.Enforcement = true
	d.Protection.Password = nil
	if len(password) > 0 {
		ph, err := hashProtectionPassword(password, "SHA-512", 100000)
		if err != nil {
			return err
		}
		d.Protection.Hash = ph
	} else {
		d.Protection.Hash = ProtectionHash{}
	}
	return nil
}

// SetWriteProtection 设置文档修改写保护与可选只读推荐及SHA-512口令哈希
// 入参: password 写保护明文口令，为空表示无口令写保护, recommended 是否启用只读打开推荐提示
// 返回: error 空文档或口令哈希错误
func (d *WordDocument) SetWriteProtection(password []byte, recommended bool) error {
	if d == nil {
		return ErrNilArgument
	}
	if d.Protection == nil {
		d.Protection = &WordProtection{}
	}
	d.Protection.WriteProtect = true
	d.Protection.WriteProtectRecommended = recommended
	if len(password) > 0 {
		ph, err := hashProtectionPassword(password, "SHA-512", 100000)
		if err != nil {
			return err
		}
		d.Protection.WriteHash = ph
	} else {
		d.Protection.WriteHash = ProtectionHash{}
	}
	return nil
}

// VerifyProtectionPassword 校验给定明文口令是否匹配文档编辑保护或写保护口令哈希
// 入参: pw 待校验明文口令字节
// 返回: bool 口令是否匹配
func (d *WordDocument) VerifyProtectionPassword(pw []byte) bool {
	if d == nil {
		return false
	}
	return d.Protection.VerifyPassword(pw)
}

// WriteToContext 携带Context将WordDocument按ECMA-376标准与OPC增量保真写出至目标流（若文档来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消Context，nil采用Background, w 目标输出流, opts 写出选项列表
// 返回: int64 写入字节总数, error 写出、加密或取消错误
func (d *WordDocument) WriteToContext(ctx context.Context, w io.Writer, opts ...WriteOption) (int64, error) {
	return d.writeToContext(ctx, w, opts...)
}

// SaveFileContext 携带Context将WordDocument写出并保存为本地DOCX文件（原地覆写先写临时文件再原子替换；若文档来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消Context，nil采用Background, filePath 目标文件路径, opts 写出选项列表
// 返回: error 保存或取消错误
func (d *WordDocument) SaveFileContext(ctx context.Context, filePath string, opts ...WriteOption) error {
	if d == nil {
		return ErrNilArgument
	}
	return saveOOXMLFileAtomic(ctx, filePath, func(w io.Writer) (int64, error) {
		return d.WriteToContext(ctx, w, opts...)
	})
}

// WriteTo 将WordDocument按ECMA-376标准打包并通过流式加密Sink、OPC增量保真与额外部件透传写出至目标流
// 入参: w 目标输出流, opts 写出选项列表
// 返回: int64 写入字节总数, error 写出或加密错误
func (d *WordDocument) WriteTo(w io.Writer, opts ...WriteOption) (int64, error) {
	return d.writeToContext(context.Background(), w, opts...)
}

// SaveFile 将WordDocument写出并保存为本地DOCX文件（支持加密、增量保真与元数据选项）
// 入参: filePath 目标文件路径, opts 写出选项列表
// 返回: error 保存错误
func (d *WordDocument) SaveFile(filePath string, opts ...WriteOption) error {
	return d.SaveFileContext(context.Background(), filePath, opts...)
}

// writeToContext 执行带Context取消检查与OPC源包增量保真的核心DOCX写出流程
// 入参: ctx 取消Context，nil采用Background, w 目标输出流, opts 写出选项列表
// 返回: int64 写入字节总数, error 写出、加密或取消错误
func (d *WordDocument) writeToContext(ctx context.Context, w io.Writer, opts ...WriteOption) (int64, error) {
	if d == nil || w == nil {
		return 0, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	cfg := applyWriteOptions(opts)
	var props DocProperties
	if cfg.hasProps {
		props = cfg.props
	} else if !d.Properties.isZero() {
		props = d.Properties
	}
	if props.Application == "" {
		props.Application = "ooxgo"
	}
	docPart := "word/document.xml"
	mainCT := ctWordMain
	preserve := d.srcPkg != nil && cfg.shouldPreserveOriginal()
	if preserve {
		if d.srcMainPart != "" {
			docPart = cleanOPCPartPath(d.srcMainPart)
		}
		if origCT := d.srcPkg.contentType(docPart); origCT != "" {
			mainCT = origCT
		}
	}
	st := &docxWriterState{
		ow:             newOPCWriter(),
		srcPkg:         nil,
		doc:            d,
		nextDocPrID:    1,
		nextParaID:     0x10000001,
		partRelSeq:     make(map[string]int),
		partRelCache:   make(map[string]string),
		mediaCache:     make(map[string]string),
		copiedSrcParts: make(map[string]string),
		numByKey:       make(map[string]int),
		numByListID:    make(map[int]int),
		commentReplies: make(map[int][]int),
	}
	if cfg.hasCompressionLevel {
		st.ow.setCompressionLevel(cfg.compressionLevel)
	}
	if len(d.Comments) > 0 {
		idByPara := make(map[string]int, len(d.Comments))
		for _, c := range d.Comments {
			pid := strings.ToUpper(strings.TrimSpace(c.ParaID))
			if pid == "" {
				pid = fmt.Sprintf("1000%04X", c.ID&0xFFFF)
			}
			if c.ID > 0 {
				idByPara[pid] = c.ID
			}
		}
		for _, c := range d.Comments {
			ppid := strings.ToUpper(strings.TrimSpace(c.ParentParaID))
			if ppid == "" || c.ID <= 0 {
				continue
			}
			if parentID, ok := idByPara[ppid]; ok && parentID != c.ID {
				st.commentReplies[parentID] = docxAppendUniqueInt(st.commentReplies[parentID], c.ID)
			}
		}
	}
	if preserve {
		st.srcPkg = d.srcPkg
	}
	st.ow.setProperties(props)
	st.ow.addRootRel("rId1", relTypeOfficeDocument, docPart)
	st.buildPackageWithPart(d, docPart, mainCT, preserve)
	if preserve {
		managedParts := map[string]bool{
			normalizeOPCPartName(docPart): true,
			"word/styles.xml":             true,
			"word/settings.xml":           true,
			"word/footnotes.xml":          true,
			"word/endnotes.xml":           true,
			"word/comments.xml":           true,
			"word/commentsextended.xml":   true,
			"word/commentsextensible.xml": true,
			"word/people.xml":             true,
			"docprops/core.xml":           true,
			"docprops/app.xml":            true,
			"docprops/custom.xml":         true,
		}
		if len(st.numDefs) > 0 {
			managedParts["word/numbering.xml"] = true
		}
		if len(d.EmbeddedFonts) > 0 {
			managedParts["word/fonttable.xml"] = true
			if fRels, ferr := d.srcPkg.partRelsList("word/fontTable.xml"); ferr == nil {
				for _, rel := range fRels {
					if target := d.srcPkg.resolveTarget("word/fontTable.xml", rel.Target); target != "" {
						managedParts[normalizeOPCPartName(target)] = true
					}
				}
			}
		}
		if srcRels, rerr := d.srcPkg.partRelsList(docPart); rerr == nil {
			for _, rel := range srcRels {
				if matchRelType(rel.Type, docxRelTypeHeader) || matchRelType(rel.Type, docxRelTypeFooter) {
					if target := d.srcPkg.resolveTarget(docPart, rel.Target); target != "" {
						managedParts[normalizeOPCPartName(target)] = true
					}
				}
			}
		}
		skipDocRels := map[string]bool{
			docxRelTypeStyles:             true,
			docxRelTypeSettings:           true,
			docxRelTypeHeader:             true,
			docxRelTypeFooter:             true,
			relTypeFootnotes:              true,
			relTypeEndnotes:               true,
			relTypeComments:               true,
			docxRelTypeCommentsExtended:   true,
			docxRelTypeCommentsExtensible: true,
			docxRelTypePeople:             true,
			relTypeHyperlink:              true,
			relTypeImage:                  true,
			relTypeChart:                  true,
			relTypeChartEx:                true,
			relTypeDiagramData:            true,
			relTypeDiagramLayout:          true,
			relTypeDiagramQuickStyle:      true,
			relTypeDiagramColors:          true,
			relTypeDiagramDrawing:         true,
		}
		if len(st.numDefs) > 0 {
			skipDocRels[docxRelTypeNumbering] = true
		}
		if len(d.EmbeddedFonts) > 0 {
			skipDocRels[docxRelTypeFontTable] = true
		}
		if err := st.ow.mergePreservedPartRels(d.srcPkg, docPart, skipDocRels); err != nil {
			return 0, err
		}
		managedRootRels := map[string]bool{
			relTypeOfficeDocument:       true,
			relTypeStrictOfficeDocument: true,
			relTypeCoreProps:            true,
			relTypeExtProps:             true,
			relTypeCustomProps:          true,
		}
		if err := st.ow.copyPreservedParts(d.srcPkg, managedParts, managedRootRels); err != nil {
			return 0, err
		}
	}
	st.ow.applyExtra(cfg)
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	sink, err := newOOXMLStreamSink(w, cfg)
	if err != nil {
		return 0, err
	}
	if err := st.ow.writeTo(sink); err != nil {
		sink.Abort()
		return 0, err
	}
	return sink.Finish()
}

// nextRelID 为指定部件分配顺序递增的关系标识rIdN
// 入参: part 源部件路径
// 返回: string 新分配的关系ID
func (s *docxWriterState) nextRelID(part string) string {
	key := cleanOPCPartPath(part)
	s.partRelSeq[key]++
	return "rId" + strconv.Itoa(s.partRelSeq[key])
}

// addExternalRel 向指定部件追加TargetMode="External"的外部超链接关系并返回rId
// 入参: part 源部件路径, relType 关系类型URI, target 外部目标URI
// 返回: string 分配或复用的关系ID
func (s *docxWriterState) addExternalRel(part, relType, target string) string {
	cleaned := cleanOPCPartPath(part)
	cacheKey := cleaned + "|ext|" + relType + "|" + target
	if rid, ok := s.partRelCache[cacheKey]; ok {
		return rid
	}
	rid := s.nextRelID(cleaned)
	s.ow.partRels[cleaned] = append(s.ow.partRels[cleaned], opcRel{
		ID:         rid,
		Type:       relType,
		Target:     target,
		TargetMode: "External",
	})
	s.partRelCache[cacheKey] = rid
	return rid
}

// addInternalRel 向指定部件追加内部部件关系并按目标路径去重返回rId
// 入参: part 源部件路径, relType 关系类型URI, target 内部相对目标路径
// 返回: string 分配或复用的关系ID
func (s *docxWriterState) addInternalRel(part, relType, target string) string {
	cleaned := cleanOPCPartPath(part)
	cacheKey := cleaned + "|int|" + relType + "|" + target
	if rid, ok := s.partRelCache[cacheKey]; ok {
		return rid
	}
	rid := s.nextRelID(cleaned)
	s.ow.addPartRel(cleaned, rid, relType, target)
	s.partRelCache[cacheKey] = rid
	return rid
}

// registerMediaBytes 对媒体字节按SHA-256哈希去重写入word/media并在指定部件注册图片关系返回rId
// 入参: part 引用媒体资源的源部件路径, format 媒体格式名, data 原始媒体字节
// 返回: string 分配或复用的图片关系ID
func (s *docxWriterState) registerMediaBytes(part, format string, data []byte) string {
	ext, mime := normalizeImageExtAndCT(data, format)
	s.ow.setDefaultContentType(ext, mime)
	sum := sha256.Sum256(data)
	cacheKey := ext + ":" + hex.EncodeToString(sum[:])
	fileName, ok := s.mediaCache[cacheKey]
	if !ok {
		for {
			s.nextMediaID++
			cand := "image" + strconv.Itoa(s.nextMediaID) + "." + ext
			full := "word/media/" + cand
			if !s.ow.hasPart(full) && (s.srcPkg == nil || !s.srcPkg.hasPart(full)) {
				fileName = cand
				break
			}
		}
		s.ow.addPart("word/media/"+fileName, "", data)
		s.mediaCache[cacheKey] = fileName
	}
	return s.addInternalRel(part, relTypeImage, "media/"+fileName)
}

// registerImagePair 注册图像字节并返回主blip关系ID及可选svgBlip关系ID（SVG自动双存PNG回退图与SVG源）
// 入参: part 引用图像的源部件路径, img 图像对象指针
// 返回: string 主图像关系ID, string SVG扩展图像关系ID
func (s *docxWriterState) registerImagePair(part string, img *WordImage) (mainRID, svgRID string) {
	isSVG := len(img.SVGData) > 0 || strings.EqualFold(img.Format, "svg") || baseimg.Detect(img.Data) == "svg"
	if isSVG {
		svgBytes := img.SVGData
		if len(svgBytes) == 0 {
			svgBytes = img.Data
		}
		var pngBytes []byte
		if len(img.Data) > 0 && !strings.EqualFold(img.Format, "svg") && baseimg.Detect(img.Data) != "svg" {
			pngBytes = img.Data
		} else if gen, ok := docxRasterizeSVGToPNG(svgBytes, img.Width, img.Height); ok {
			pngBytes = gen
		}
		if len(pngBytes) > 0 {
			mainRID = s.registerMediaBytes(part, "png", pngBytes)
			svgRID = s.registerMediaBytes(part, "svg", svgBytes)
			return mainRID, svgRID
		}
		return s.registerMediaBytes(part, "svg", svgBytes), ""
	}
	return s.registerMediaBytes(part, img.Format, img.Data), ""
}

// registerWordLists 将WordDocument.Lists中显式声明的多级列表预注册到numbering表
// 入参: lists 多级列表定义切片
func (s *docxWriterState) registerWordLists(lists []WordListDef) {
	for _, ld := range lists {
		if len(ld.Levels) == 0 {
			continue
		}
		id := len(s.numDefs) + 1
		s.numDefs = append(s.numDefs, docxWriteNumDef{
			id:         id,
			multiLevel: ld.MultiLevel || len(ld.Levels) > 1,
			levels:     ld.Levels,
		})
		if ld.ID > 0 {
			s.numByListID[ld.ID] = id
		}
	}
}

// registerListLabel 为段落ListID或ListLabel注册真自动编号或项目符号定义并返回numId与ilvl
// 入参: p 段落指针
// 返回: int 注册后的numId, int 列表层级ilvl
func (s *docxWriterState) registerListLabel(p *WordParagraph) (int, int) {
	if p.ListID > 0 {
		if numID, ok := s.numByListID[p.ListID]; ok {
			return numID, max(0, min(p.ListLevel, 8))
		}
	}
	if p.ListLabel == "" {
		return 0, 0
	}
	numFmt, lvlText, suff := docxInferAutoListSpec(p.ListLabel)
	if p.ListSuffix != "" {
		suff = p.ListSuffix
	}
	if numFmt == "" {
		return 0, 0
	}
	key := numFmt + "|" + lvlText + "|" + suff
	if id, ok := s.numByKey[key]; ok {
		return id, max(0, min(p.ListLevel, 8))
	}
	id := len(s.numDefs) + 1
	s.numDefs = append(s.numDefs, docxWriteNumDef{
		id:         id,
		multiLevel: false,
		levels: []WordListLevel{
			{
				Level:      0,
				Start:      1,
				Format:     numFmt,
				Text:       lvlText,
				Suffix:     suff,
				IndentLeft: p.IndentLeft,
				FirstLine:  p.FirstLine,
			},
		},
	})
	s.numByKey[key] = id
	return id, 0
}

// buildNumberingXML 生成支持单级与多级自动编号的word/numbering.xml部件字节
// 返回: []byte 编号定义XML字节切片
func (s *docxWriterState) buildNumberingXML() []byte {
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:numbering xmlns:w="`)
	b.WriteString(docxNSWord)
	b.WriteString(`">`)
	for _, def := range s.numDefs {
		aid := strconv.Itoa(def.id - 1)
		b.WriteString(`<w:abstractNum w:abstractNumId="`)
		b.WriteString(aid)
		b.WriteString(`">`)
		if def.multiLevel {
			b.WriteString(`<w:multiLevelType w:val="multilevel"/>`)
		} else {
			b.WriteString(`<w:multiLevelType w:val="singleLevel"/>`)
		}
		for _, lv := range def.levels {
			start := lv.Start
			if start <= 0 {
				start = 1
			}
			fmtName := lv.Format
			if fmtName == "" {
				fmtName = "decimal"
			}
			suff := lv.Suffix
			if suff == "" {
				suff = "tab"
			}
			b.WriteString(`<w:lvl w:ilvl="`)
			docxWriteInt(&b, int64(lv.Level))
			b.WriteString(`"><w:start w:val="`)
			docxWriteInt(&b, int64(start))
			b.WriteString(`"/><w:numFmt w:val="`)
			b.WriteString(fmtName)
			b.WriteString(`"/>`)
			if lv.IsLegal {
				b.WriteString(`<w:isLgl/>`)
			}
			b.WriteString(`<w:lvlText w:val="`)
			b.Write(appendXMLEscaped(nil, lv.Text))
			b.WriteString(`"/><w:suff w:val="`)
			b.WriteString(suff)
			b.WriteString(`"/><w:lvlJc w:val="left"/>`)
			if lv.IndentLeft != 0 || lv.FirstLine != 0 {
				b.WriteString(`<w:pPr><w:ind`)
				if lv.IndentLeft != 0 {
					b.WriteString(` w:left="`)
					docxWriteInt(&b, docxPtToTwips(lv.IndentLeft))
					b.WriteByte('"')
				}
				if lv.FirstLine < 0 {
					b.WriteString(` w:hanging="`)
					docxWriteInt(&b, docxPtToTwips(-lv.FirstLine))
					b.WriteByte('"')
				} else if lv.FirstLine > 0 {
					b.WriteString(` w:firstLine="`)
					docxWriteInt(&b, docxPtToTwips(lv.FirstLine))
					b.WriteByte('"')
				}
				b.WriteString(`/></w:pPr>`)
			}
			if lv.FontFamily != "" {
				esc := string(appendXMLEscaped(nil, lv.FontFamily))
				b.WriteString(`<w:rPr><w:rFonts w:ascii="`)
				b.WriteString(esc)
				b.WriteString(`" w:hAnsi="`)
				b.WriteString(esc)
				b.WriteString(`" w:eastAsia="`)
				b.WriteString(esc)
				b.WriteString(`"/></w:rPr>`)
			}
			b.WriteString(`</w:lvl>`)
		}
		b.WriteString(`</w:abstractNum>`)
	}
	for _, def := range s.numDefs {
		nid := strconv.Itoa(def.id)
		aid := strconv.Itoa(def.id - 1)
		b.WriteString(`<w:num w:numId="`)
		b.WriteString(nid)
		b.WriteString(`"><w:abstractNumId w:val="`)
		b.WriteString(aid)
		b.WriteString(`"/></w:num>`)
	}
	b.WriteString(`</w:numbering>`)
	return b.Bytes()
}

// writeNotesPart 写出word/footnotes.xml或word/endnotes.xml部件并在document.xml注册关系
// 入参: docPart 主文档部件路径, isFootnote true写出脚注，false写出尾注, notes 注释条目切片, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeNotesPart(docPart string, isFootnote bool, notes []WordNote, secAvailW float64) {
	if len(notes) == 0 {
		return
	}
	var partPath, fileName, rootTag, itemTag, ct, relType string
	if isFootnote {
		partPath = "word/footnotes.xml"
		fileName = "footnotes.xml"
		rootTag = "footnotes"
		itemTag = "footnote"
		ct = docxCTFootnotes
		relType = relTypeFootnotes
	} else {
		partPath = "word/endnotes.xml"
		fileName = "endnotes.xml"
		rootTag = "endnotes"
		itemTag = "endnote"
		ct = docxCTEndnotes
		relType = relTypeEndnotes
	}
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:`)
	b.WriteString(rootTag)
	b.WriteString(docxRootXMLNS)
	b.WriteByte('>')
	b.WriteString(`<w:`)
	b.WriteString(itemTag)
	b.WriteString(` w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:`)
	b.WriteString(itemTag)
	b.WriteByte('>')
	b.WriteString(`<w:`)
	b.WriteString(itemTag)
	b.WriteString(` w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:`)
	b.WriteString(itemTag)
	b.WriteByte('>')
	for _, n := range notes {
		if n.ID <= 0 {
			continue
		}
		b.WriteString(`<w:`)
		b.WriteString(itemTag)
		b.WriteString(` w:id="`)
		docxWriteInt(&b, int64(n.ID))
		b.WriteString(`">`)
		if len(n.Blocks) == 0 {
			b.WriteString(`<w:p/>`)
		} else {
			s.writeBlocks(&b, partPath, n.Blocks, "", secAvailW)
		}
		b.WriteString(`</w:`)
		b.WriteString(itemTag)
		b.WriteByte('>')
	}
	b.WriteString(`</w:`)
	b.WriteString(rootTag)
	b.WriteByte('>')
	s.ow.addPart(partPath, ct, b.Bytes())
	s.addInternalRel(docPart, relType, fileName)
}

// allocParaID 分配不重复的8位十六进制w14:paraId字符串
// 返回: string 8位大写十六进制paraId
func (s *docxWriterState) allocParaID() string {
	if s.nextParaID == 0 {
		s.nextParaID = 0x10000001
	}
	v := s.nextParaID
	s.nextParaID++
	return docxFormatParaID(v)
}

// writeCommentsPart 写出含完整命名空间的word/comments.xml及Office365现代线程批注辅助部件
// 入参: docPart 主文档部件路径, comments 批注条目切片, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeCommentsPart(docPart string, comments []WordComment, secAvailW float64) {
	if len(comments) == 0 {
		return
	}
	partPath := "word/comments.xml"
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:comments`)
	b.WriteString(docxRootXMLNS)
	b.WriteByte('>')
	type threadedItem struct {
		paraID       string
		parentParaID string
		done         bool
		durableID    string
		dateUTC      string
		author       string
		userID       string
	}
	items := make([]threadedItem, 0, len(comments))
	hasModernMeta := false
	for _, c := range comments {
		if c.ParaID != "" || c.ParentParaID != "" || c.Done || c.DurableID != "" || c.DateUTC != "" || c.UserID != "" {
			hasModernMeta = true
		}
		pid := docxEnsureHexParaID(c.ParaID, s.allocParaID)
		b.WriteString(`<w:comment w:id="`)
		docxWriteInt(&b, int64(c.ID))
		b.WriteByte('"')
		if c.Author != "" {
			b.WriteString(` w:author="`)
			b.Write(appendXMLEscaped(nil, c.Author))
			b.WriteString(`"`)
		}
		if c.Initials != "" {
			b.WriteString(` w:initials="`)
			b.Write(appendXMLEscaped(nil, c.Initials))
			b.WriteString(`"`)
		}
		if c.Date != "" {
			b.WriteString(` w:date="`)
			b.Write(appendXMLEscaped(nil, c.Date))
			b.WriteString(`"`)
		}
		b.WriteString(`>`)
		if len(c.Blocks) == 0 {
			b.WriteString(`<w:p w14:paraId="`)
			b.WriteString(pid)
			b.WriteString(`" w14:textId="77777777"/>`)
		} else {
			lastParaIdx := -1
			for bi := len(c.Blocks) - 1; bi >= 0; bi-- {
				if c.Blocks[bi].Kind == "paragraph" && c.Blocks[bi].Paragraph != nil {
					lastParaIdx = bi
					break
				}
			}
			for bi := range c.Blocks {
				blk := &c.Blocks[bi]
				if bi == lastParaIdx && blk.Paragraph != nil {
					s.writeParagraphWithParaID(&b, partPath, blk.Paragraph, "", secAvailW, pid)
				} else {
					s.writeBlocks(&b, partPath, c.Blocks[bi:bi+1], "", secAvailW)
				}
			}
			if lastParaIdx < 0 {
				b.WriteString(`<w:p w14:paraId="`)
				b.WriteString(pid)
				b.WriteString(`" w14:textId="77777777"/>`)
			}
		}
		b.WriteString(`</w:comment>`)
		items = append(items, threadedItem{
			paraID:       pid,
			parentParaID: strings.ToUpper(strings.TrimSpace(c.ParentParaID)),
			done:         c.Done,
			durableID:    strings.TrimSpace(c.DurableID),
			dateUTC:      strings.TrimSpace(c.DateUTC),
			author:       c.Author,
			userID:       c.UserID,
		})
	}
	b.WriteString(`</w:comments>`)
	s.ow.addPart(partPath, docxCTComments, b.Bytes())
	s.addInternalRel(docPart, relTypeComments, "comments.xml")
	if !hasModernMeta {
		return
	}
	var exBuf bytes.Buffer
	exBuf.WriteString(docxXMLHeader)
	exBuf.WriteString(`<w15:commentsEx xmlns:w15="`)
	exBuf.WriteString(docxNSW15)
	exBuf.WriteString(`" xmlns:mc="`)
	exBuf.WriteString(docxNSMC)
	exBuf.WriteString(`" mc:Ignorable="w15">`)
	for _, it := range items {
		exBuf.WriteString(`<w15:commentEx w15:paraId="`)
		exBuf.WriteString(it.paraID)
		exBuf.WriteByte('"')
		if it.parentParaID != "" {
			exBuf.WriteString(` w15:paraIdParent="`)
			exBuf.WriteString(it.parentParaID)
			exBuf.WriteByte('"')
		}
		if it.done {
			exBuf.WriteString(` w15:done="1"`)
		} else {
			exBuf.WriteString(` w15:done="0"`)
		}
		exBuf.WriteString(`/>`)
	}
	exBuf.WriteString(`</w15:commentsEx>`)
	s.ow.addPart("word/commentsExtended.xml", docxCTCommentsExtended, exBuf.Bytes())
	s.addInternalRel(docPart, docxRelTypeCommentsExtended, "commentsExtended.xml")
	var cexBuf bytes.Buffer
	cexBuf.WriteString(docxXMLHeader)
	cexBuf.WriteString(`<w16cex:commentsExtensible xmlns:w16cex="`)
	cexBuf.WriteString(docxNSW16CEX)
	cexBuf.WriteString(`" xmlns:mc="`)
	cexBuf.WriteString(docxNSMC)
	cexBuf.WriteString(`" mc:Ignorable="w16cex">`)
	for i, it := range items {
		did := it.durableID
		if did == "" {
			did = fmt.Sprintf("2000%04X", (i+1)&0xFFFF)
		}
		cexBuf.WriteString(`<w16cex:commentExtensible w16cex:durableId="`)
		cexBuf.WriteString(did)
		cexBuf.WriteByte('"')
		if it.dateUTC != "" {
			cexBuf.WriteString(` w16cex:dateUtc="`)
			cexBuf.Write(appendXMLEscaped(nil, it.dateUTC))
			cexBuf.WriteString(`"`)
		}
		cexBuf.WriteString(`/>`)
	}
	cexBuf.WriteString(`</w16cex:commentsExtensible>`)
	s.ow.addPart("word/commentsExtensible.xml", docxCTCommentsExtensible, cexBuf.Bytes())
	s.addInternalRel(docPart, docxRelTypeCommentsExtensible, "commentsExtensible.xml")
	seenAuthor := make(map[string]bool)
	var pplBuf bytes.Buffer
	pplBuf.WriteString(docxXMLHeader)
	pplBuf.WriteString(`<w15:people xmlns:w15="`)
	pplBuf.WriteString(docxNSW15)
	pplBuf.WriteString(`">`)
	for _, it := range items {
		if it.author == "" || seenAuthor[it.author] {
			continue
		}
		seenAuthor[it.author] = true
		pplBuf.WriteString(`<w15:person w15:author="`)
		pplBuf.Write(appendXMLEscaped(nil, it.author))
		pplBuf.WriteString(`">`)
		uid := it.userID
		if uid == "" {
			uid = it.author
		}
		pplBuf.WriteString(`<w15:presenceInfo w15:providerId="None" w15:userId="`)
		pplBuf.Write(appendXMLEscaped(nil, uid))
		pplBuf.WriteString(`"/></w15:person>`)
	}
	pplBuf.WriteString(`</w15:people>`)
	s.ow.addPart("word/people.xml", docxCTPeople, pplBuf.Bytes())
	s.addInternalRel(docPart, docxRelTypePeople, "people.xml")
}

// writeFontTablePart 将WordDocument.EmbeddedFonts写出至word/fonts/与word/fontTable.xml
// 入参: docPart 主文档部件路径, fonts 文档内嵌字体切片
func (s *docxWriterState) writeFontTablePart(docPart string, fonts []WordEmbeddedFont) {
	if len(fonts) == 0 {
		return
	}
	fontTablePart := "word/fontTable.xml"
	type fontGroup struct {
		family string
		items  []WordEmbeddedFont
	}
	var groups []fontGroup
	idxByFamily := make(map[string]int)
	for _, ef := range fonts {
		if ef.Family == "" || len(ef.Data) == 0 {
			continue
		}
		if gi, ok := idxByFamily[ef.Family]; ok {
			groups[gi].items = append(groups[gi].items, ef)
		} else {
			idxByFamily[ef.Family] = len(groups)
			groups = append(groups, fontGroup{family: ef.Family, items: []WordEmbeddedFont{ef}})
		}
	}
	if len(groups) == 0 {
		return
	}
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:fonts xmlns:w="`)
	b.WriteString(docxNSWord)
	b.WriteString(`" xmlns:r="`)
	b.WriteString(docxNSRel)
	b.WriteString(`">`)
	for _, grp := range groups {
		b.WriteString(`<w:font w:name="`)
		b.Write(appendXMLEscaped(nil, grp.family))
		b.WriteString(`">`)
		for _, ef := range grp.items {
			s.nextFontID++
			ext := "ttf"
			ct := docxCTTrueTypeFont
			if strings.TrimSpace(ef.GUID) != "" {
				ext = "odttf"
				ct = docxCTObfuscatedFont
			}
			s.ow.setDefaultContentType(ext, ct)
			fileName := "font" + strconv.Itoa(s.nextFontID) + "." + ext
			s.ow.addPart("word/fonts/"+fileName, "", ef.Data)
			rid := s.addInternalRel(fontTablePart, relTypeFont, "fonts/"+fileName)
			tag := "embedRegular"
			st := strings.ToLower(strings.TrimSpace(ef.Style))
			switch {
			case strings.Contains(st, "bold") && strings.Contains(st, "italic"):
				tag = "embedBoldItalic"
			case strings.Contains(st, "bold"):
				tag = "embedBold"
			case strings.Contains(st, "italic"):
				tag = "embedItalic"
			}
			b.WriteString(`<w:`)
			b.WriteString(tag)
			b.WriteString(` r:id="`)
			b.WriteString(rid)
			b.WriteByte('"')
			if strings.TrimSpace(ef.GUID) != "" {
				b.WriteString(` w:fontKey="`)
				b.Write(appendXMLEscaped(nil, strings.TrimSpace(ef.GUID)))
				b.WriteString(`"`)
			}
			b.WriteString(`/>`)
		}
		b.WriteString(`</w:font>`)
	}
	b.WriteString(`</w:fonts>`)
	s.ow.addPart(fontTablePart, docxCTFontTable, b.Bytes())
	s.addInternalRel(docPart, docxRelTypeFontTable, "fontTable.xml")
}

// writePageBackground 写出文档级纯色、渐变或图片页面背景<w:background>节点
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, bg 页面背景画刷指针
func (s *docxWriterState) writePageBackground(b *bytes.Buffer, part string, bg *ScenePaint) {
	if bg == nil || bg.Kind == ScenePaintNone {
		return
	}
	switch bg.Kind {
	case ScenePaintSolid:
		b.WriteString(`<w:background w:color="`)
		b.WriteString(formatHexRGB(bg.Color))
		b.WriteString(`"/>`)
	case ScenePaintLinear, ScenePaintRadial, ScenePaintPathGradient:
		c1, c2 := gfxgo.White, gfxgo.White
		if len(bg.Stops) > 0 {
			c1 = bg.Stops[0].Color
			c2 = bg.Stops[len(bg.Stops)-1].Color
		}
		h1 := formatHexRGB(c1)
		h2 := formatHexRGB(c2)
		ft := "gradient"
		if bg.Kind != ScenePaintLinear {
			ft = "gradientRadial"
		}
		ang := int64(math.Round(math.Atan2(bg.End.X-bg.Start.X, bg.End.Y-bg.Start.Y) * 180.0 / math.Pi))
		b.WriteString(`<w:background w:color="`)
		b.WriteString(h1)
		b.WriteString(`"><v:background id="_x0000_s1025" fillcolor="#`)
		b.WriteString(h1)
		b.WriteString(`"><v:fill color="#`)
		b.WriteString(h1)
		b.WriteString(`" color2="#`)
		b.WriteString(h2)
		b.WriteString(`" angle="`)
		docxWriteInt(b, ang)
		b.WriteString(`" type="`)
		b.WriteString(ft)
		b.WriteString(`"/></v:background></w:background>`)
	case ScenePaintImage:
		if len(bg.ImageData) == 0 {
			return
		}
		rid := s.registerMediaBytes(part, bg.ImageFormat, bg.ImageData)
		ft := "frame"
		if bg.Tile {
			ft = "tile"
		}
		b.WriteString(`<w:background w:color="FFFFFF"><v:background id="_x0000_s1025" fillcolor="#FFFFFF"><v:fill r:id="`)
		b.WriteString(rid)
		b.WriteString(`" type="`)
		b.WriteString(ft)
		b.WriteString(`"/></v:background></w:background>`)
	case ScenePaintPattern:
		b.WriteString(`<w:background w:color="`)
		b.WriteString(formatHexRGB(bg.Color))
		b.WriteString(`"/>`)
	}
}

// buildPackageWithPart 按指定主文档部件与内容类型装配DOCX全部标准、现代批注、TOC与内嵌字体部件
// 入参: d 待写出文档对象, docPart 主文档部件路径, mainCT 主文档内容类型, preserve 是否启用源包增量保真
func (s *docxWriterState) buildPackageWithPart(d *WordDocument, docPart, mainCT string, preserve bool) {
	d.UpdateTOC(0)
	sections := make([]*WordSection, 0, len(d.Sections))
	for _, sec := range d.Sections {
		if sec != nil {
			sections = append(sections, sec)
		}
	}
	if len(sections) == 0 {
		def := docxDefaultSection()
		sections = []*WordSection{&def}
	}
	s.registerWordLists(d.Lists)
	evenOdd := false
	gutterTop := false
	for _, sec := range sections {
		if sec.DifferentOddEven || sec.EvenHeader != nil || sec.EvenFooter != nil {
			evenOdd = true
		}
		if sec.GutterTop {
			gutterTop = true
		}
	}
	if docPart == "" {
		docPart = "word/document.xml"
	}
	if mainCT == "" {
		mainCT = ctWordMain
	}
	s.ow.addPart("word/styles.xml", docxCTStyles, docxBuildStylesXMLWithCustom(d.Styles))
	s.addInternalRel(docPart, docxRelTypeStyles, "styles.xml")
	s.ow.addPart("word/settings.xml", docxCTSettings, docxBuildSettingsXMLDoc(d, evenOdd, gutterTop))
	s.addInternalRel(docPart, docxRelTypeSettings, "settings.xml")
	var docBuf bytes.Buffer
	docBuf.WriteString(docxXMLHeader)
	docBuf.WriteString(`<w:document`)
	docBuf.WriteString(docxRootXMLNS)
	docBuf.WriteByte('>')
	s.writePageBackground(&docBuf, docPart, d.PageBackground)
	docBuf.WriteString(`<w:body>`)
	firstAvailW := docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	for si, rawSec := range sections {
		sec := docxNormalizeSection(*rawSec)
		secAvailW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight-sec.Gutter)
		if si == 0 {
			firstAvailW = secAvailW
		}
		sectXML := s.buildSectPrXML(docPart, sec, secAvailW)
		isLastSec := si == len(sections)-1
		if isLastSec {
			s.writeBlocks(&docBuf, docPart, sec.Blocks, "", secAvailW)
			docBuf.WriteString(sectXML)
		} else {
			if len(sec.Blocks) > 0 && sec.Blocks[len(sec.Blocks)-1].Kind == "paragraph" && sec.Blocks[len(sec.Blocks)-1].Paragraph != nil {
				s.writeBlocks(&docBuf, docPart, sec.Blocks[:len(sec.Blocks)-1], "", secAvailW)
				s.writeParagraph(&docBuf, docPart, sec.Blocks[len(sec.Blocks)-1].Paragraph, sectXML, secAvailW)
			} else {
				s.writeBlocks(&docBuf, docPart, sec.Blocks, "", secAvailW)
				docBuf.WriteString(`<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>`)
				docBuf.WriteString(sectXML)
				docBuf.WriteString(`</w:pPr></w:p>`)
			}
		}
	}
	docBuf.WriteString(`</w:body></w:document>`)
	s.writeNotesPart(docPart, true, d.Footnotes, firstAvailW)
	s.writeNotesPart(docPart, false, d.Endnotes, firstAvailW)
	s.writeCommentsPart(docPart, d.Comments, firstAvailW)
	s.writeFontTablePart(docPart, d.EmbeddedFonts)
	if len(s.numDefs) > 0 {
		s.ow.addPart("word/numbering.xml", docxCTNumbering, s.buildNumberingXML())
		s.addInternalRel(docPart, docxRelTypeNumbering, "numbering.xml")
	}
	s.ow.addPart(docPart, mainCT, docBuf.Bytes())
	_ = preserve
}

// writeHeaderFooterPart 写出单个headerN.xml或footerN.xml部件并在document.xml注册关系返回rId
// 入参: docPart 主文档部件路径, isHeader true写出页眉，false写出页脚, hf 页眉页脚内容指针, secAvailW 正文可用宽度，单位pt
// 返回: string 页眉或页脚关系ID，hf为nil时返回空串
func (s *docxWriterState) writeHeaderFooterPart(docPart string, isHeader bool, hf *WordHeaderFooter, secAvailW float64) string {
	if hf == nil {
		return ""
	}
	var fileName, rootTag, ct, relType string
	if isHeader {
		s.nextHeaderID++
		fileName = "header" + strconv.Itoa(s.nextHeaderID) + ".xml"
		rootTag = "hdr"
		ct = docxCTHeader
		relType = docxRelTypeHeader
	} else {
		s.nextFooterID++
		fileName = "footer" + strconv.Itoa(s.nextFooterID) + ".xml"
		rootTag = "ftr"
		ct = docxCTFooter
		relType = docxRelTypeFooter
	}
	partPath := "word/" + fileName
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:`)
	b.WriteString(rootTag)
	b.WriteString(docxRootXMLNS)
	b.WriteByte('>')
	if len(hf.Blocks) == 0 {
		b.WriteString(`<w:p/>`)
	} else {
		s.writeBlocks(&b, partPath, hf.Blocks, "", secAvailW)
	}
	b.WriteString(`</w:`)
	b.WriteString(rootTag)
	b.WriteByte('>')
	s.ow.addPart(partPath, ct, b.Bytes())
	return s.addInternalRel(docPart, relType, fileName)
}

// buildSectPrXML 按ECMA-376顺序生成单节<w:sectPr>元素（含分节类型、装订线、多栏、页码、页面边框、网格与方向）
// 入参: docPart 主文档部件路径, sec 节配置, secAvailW 节正文可用宽度，单位pt
// 返回: string 序列化后的sectPr节点XML字符串
func (s *docxWriterState) buildSectPrXML(docPart string, sec WordSection, secAvailW float64) string {
	var b bytes.Buffer
	b.WriteString(`<w:sectPr>`)
	if rid := s.writeHeaderFooterPart(docPart, true, sec.Header, secAvailW); rid != "" {
		b.WriteString(`<w:headerReference w:type="default" r:id="`)
		b.WriteString(rid)
		b.WriteString(`"/>`)
	}
	if rid := s.writeHeaderFooterPart(docPart, true, sec.FirstHeader, secAvailW); rid != "" {
		b.WriteString(`<w:headerReference w:type="first" r:id="`)
		b.WriteString(rid)
		b.WriteString(`"/>`)
	}
	if rid := s.writeHeaderFooterPart(docPart, true, sec.EvenHeader, secAvailW); rid != "" {
		b.WriteString(`<w:headerReference w:type="even" r:id="`)
		b.WriteString(rid)
		b.WriteString(`"/>`)
	}
	if rid := s.writeHeaderFooterPart(docPart, false, sec.Footer, secAvailW); rid != "" {
		b.WriteString(`<w:footerReference w:type="default" r:id="`)
		b.WriteString(rid)
		b.WriteString(`"/>`)
	}
	if rid := s.writeHeaderFooterPart(docPart, false, sec.FirstFooter, secAvailW); rid != "" {
		b.WriteString(`<w:footerReference w:type="first" r:id="`)
		b.WriteString(rid)
		b.WriteString(`"/>`)
	}
	if rid := s.writeHeaderFooterPart(docPart, false, sec.EvenFooter, secAvailW); rid != "" {
		b.WriteString(`<w:footerReference w:type="even" r:id="`)
		b.WriteString(rid)
		b.WriteString(`"/>`)
	}
	if sec.SectionType != "" {
		b.WriteString(`<w:type w:val="`)
		b.WriteString(sec.SectionType)
		b.WriteString(`"/>`)
	}
	b.WriteString(`<w:pgSz w:w="`)
	docxWriteInt(&b, docxPtToTwips(sec.PageWidth))
	b.WriteString(`" w:h="`)
	docxWriteInt(&b, docxPtToTwips(sec.PageHeight))
	b.WriteByte('"')
	if sec.Landscape {
		b.WriteString(` w:orient="landscape"`)
	}
	b.WriteString(`/>`)
	b.WriteString(`<w:pgMar w:top="`)
	docxWriteInt(&b, docxPtToTwips(sec.MarginTop))
	b.WriteString(`" w:right="`)
	docxWriteInt(&b, docxPtToTwips(sec.MarginRight))
	b.WriteString(`" w:bottom="`)
	docxWriteInt(&b, docxPtToTwips(sec.MarginBottom))
	b.WriteString(`" w:left="`)
	docxWriteInt(&b, docxPtToTwips(sec.MarginLeft))
	b.WriteString(`" w:header="`)
	docxWriteInt(&b, docxPtToTwips(sec.HeaderDist))
	b.WriteString(`" w:footer="`)
	docxWriteInt(&b, docxPtToTwips(sec.FooterDist))
	b.WriteString(`" w:gutter="`)
	docxWriteInt(&b, docxPtToTwips(sec.Gutter))
	b.WriteString(`"/>`)
	if sec.PageBorders != nil {
		pgb := sec.PageBorders
		b.WriteString(`<w:pgBorders`)
		if pgb.OffsetFrom != "" {
			b.WriteString(` w:offsetFrom="`)
			b.WriteString(pgb.OffsetFrom)
			b.WriteByte('"')
		}
		if pgb.ZOrder != "" {
			b.WriteString(` w:zOrder="`)
			b.WriteString(pgb.ZOrder)
			b.WriteByte('"')
		}
		if pgb.Display != "" {
			b.WriteString(` w:display="`)
			b.WriteString(pgb.Display)
			b.WriteByte('"')
		}
		b.WriteString(`>`)
		docxWriteBorderTagEx(&b, "top", pgb.Borders[0], pgb.Styles[0], false, pgb.Space[0])
		docxWriteBorderTagEx(&b, "left", pgb.Borders[3], pgb.Styles[3], false, pgb.Space[3])
		docxWriteBorderTagEx(&b, "bottom", pgb.Borders[2], pgb.Styles[2], false, pgb.Space[2])
		docxWriteBorderTagEx(&b, "right", pgb.Borders[1], pgb.Styles[1], false, pgb.Space[1])
		b.WriteString(`</w:pgBorders>`)
	}
	if sec.HasPageNumStart || sec.PageNumFormat != "" {
		b.WriteString(`<w:pgNumType`)
		if sec.PageNumFormat != "" {
			b.WriteString(` w:fmt="`)
			b.WriteString(sec.PageNumFormat)
			b.WriteByte('"')
		}
		if sec.HasPageNumStart {
			b.WriteString(` w:start="`)
			docxWriteInt(&b, int64(sec.PageNumStart))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if sec.Columns != nil && (sec.Columns.Count > 1 || len(sec.Columns.Cols) > 1) {
		cols := sec.Columns
		b.WriteString(`<w:cols`)
		if cols.Count > 1 {
			b.WriteString(` w:num="`)
			docxWriteInt(&b, int64(cols.Count))
			b.WriteByte('"')
		}
		if cols.Space > 0 {
			b.WriteString(` w:space="`)
			docxWriteInt(&b, docxPtToTwips(cols.Space))
			b.WriteByte('"')
		}
		if !cols.EqualWidth && len(cols.Cols) > 0 {
			b.WriteString(` w:equalWidth="0"`)
		}
		if cols.Sep {
			b.WriteString(` w:sep="1"`)
		}
		if !cols.EqualWidth && len(cols.Cols) > 0 {
			b.WriteString(`>`)
			for _, col := range cols.Cols {
				b.WriteString(`<w:col w:w="`)
				docxWriteInt(&b, docxPtToTwips(col.Width))
				b.WriteString(`" w:space="`)
				docxWriteInt(&b, docxPtToTwips(col.Space))
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:cols>`)
		} else {
			b.WriteString(`/>`)
		}
	}
	if sec.RTL {
		b.WriteString(`<w:bidi/>`)
	}
	if sec.VerticalAlign != "" {
		b.WriteString(`<w:vAlign w:val="`)
		b.WriteString(sec.VerticalAlign)
		b.WriteString(`"/>`)
	}
	if sec.DifferentFirst || sec.FirstHeader != nil || sec.FirstFooter != nil {
		b.WriteString(`<w:titlePg/>`)
	}
	if sec.TextDirection != "" {
		b.WriteString(`<w:textDirection w:val="`)
		b.WriteString(sec.TextDirection)
		b.WriteString(`"/>`)
	}
	if sec.DocGrid != nil && (sec.DocGrid.LinePitch > 0 || sec.DocGrid.Type != "") {
		b.WriteString(`<w:docGrid`)
		if sec.DocGrid.Type != "" {
			b.WriteString(` w:type="`)
			b.WriteString(sec.DocGrid.Type)
			b.WriteByte('"')
		}
		if sec.DocGrid.LinePitch > 0 {
			b.WriteString(` w:linePitch="`)
			docxWriteInt(&b, docxPtToTwips(sec.DocGrid.LinePitch))
			b.WriteByte('"')
		}
		if sec.DocGrid.CharSpace != 0 {
			b.WriteString(` w:charSpace="`)
			docxWriteInt(&b, int64(math.Round(sec.DocGrid.CharSpace*4096.0)))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	b.WriteString(`</w:sectPr>`)
	return b.String()
}

// writeSDTPr 序列化<w:sdtPr>内容控件属性元素
// 入参: b 目标字节缓冲区, sdt 内容控件对象指针
func (s *docxWriterState) writeSDTPr(b *bytes.Buffer, sdt *WordSDT) {
	b.WriteString(`<w:sdtPr>`)
	if sdt.Alias != "" {
		b.WriteString(`<w:alias w:val="`)
		b.Write(appendXMLEscaped(nil, sdt.Alias))
		b.WriteString(`"/>`)
	}
	if sdt.Tag != "" {
		b.WriteString(`<w:tag w:val="`)
		b.Write(appendXMLEscaped(nil, sdt.Tag))
		b.WriteString(`"/>`)
	}
	if sdt.ID != "" {
		b.WriteString(`<w:id w:val="`)
		b.Write(appendXMLEscaped(nil, sdt.ID))
		b.WriteString(`"/>`)
	}
	if sdt.isTOC {
		b.WriteString(`<w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj>`)
	}
	switch strings.ToLower(strings.TrimSpace(sdt.Type)) {
	case "plaintext":
		b.WriteString(`<w:text/>`)
	case "date":
		b.WriteString(`<w:date>`)
		if sdt.DateFormat != "" {
			b.WriteString(`<w:dateFormat w:val="`)
			b.Write(appendXMLEscaped(nil, sdt.DateFormat))
			b.WriteString(`"/>`)
		}
		b.WriteString(`</w:date>`)
	case "dropdownlist":
		b.WriteString(`<w:dropDownList>`)
		for _, it := range sdt.ListItems {
			b.WriteString(`<w:listItem w:displayText="`)
			b.Write(appendXMLEscaped(nil, it.DisplayText))
			b.WriteString(`" w:value="`)
			b.Write(appendXMLEscaped(nil, it.Value))
			b.WriteString(`"/>`)
		}
		b.WriteString(`</w:dropDownList>`)
	case "combobox":
		b.WriteString(`<w:comboBox>`)
		for _, it := range sdt.ListItems {
			b.WriteString(`<w:listItem w:displayText="`)
			b.Write(appendXMLEscaped(nil, it.DisplayText))
			b.WriteString(`" w:value="`)
			b.Write(appendXMLEscaped(nil, it.Value))
			b.WriteString(`"/>`)
		}
		b.WriteString(`</w:comboBox>`)
	case "checkbox":
		val := "0"
		if sdt.Checked {
			val = "1"
		}
		b.WriteString(`<w14:checkbox><w14:checked w14:val="`)
		b.WriteString(val)
		b.WriteString(`"/></w14:checkbox>`)
	case "picture":
		b.WriteString(`<w:picture/>`)
	default:
		if !sdt.isTOC {
			b.WriteString(`<w:richText/>`)
		}
	}
	b.WriteString(`</w:sdtPr>`)
}

// writeBlockSDT 序列化块级<w:sdt>内容控件及其全部内部块
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, sdt 块级内容控件指针, trailingSectPr 末尾附加的分节属性XML, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeBlockSDT(b *bytes.Buffer, part string, sdt *WordSDT, trailingSectPr string, secAvailW float64) {
	if sdt == nil {
		return
	}
	b.WriteString(`<w:sdt>`)
	s.writeSDTPr(b, sdt)
	b.WriteString(`<w:sdtContent>`)
	if len(sdt.Blocks) == 0 {
		if trailingSectPr != "" {
			b.WriteString(`<w:p><w:pPr>`)
			b.WriteString(trailingSectPr)
			b.WriteString(`</w:pPr></w:p>`)
		} else {
			b.WriteString(`<w:p/>`)
		}
	} else {
		s.writeBlocks(b, part, sdt.Blocks, trailingSectPr, secAvailW)
	}
	b.WriteString(`</w:sdtContent></w:sdt>`)
}

// writeInlineSDT 序列化行内级<w:sdt>内容控件及其全部内部Run
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, sdt 行内内容控件指针, secAvailW 正文可用宽度，单位pt, paraComments 外层段落已覆盖的批注ID集合, paraBookmarks 外层段落已覆盖的书签名集合
func (s *docxWriterState) writeInlineSDT(b *bytes.Buffer, part string, sdt *WordSDT, secAvailW float64, paraComments map[int]bool, paraBookmarks map[string]bool) {
	if sdt == nil {
		return
	}
	b.WriteString(`<w:sdt>`)
	s.writeSDTPr(b, sdt)
	b.WriteString(`<w:sdtContent>`)
	for _, r := range sdt.Runs {
		s.writeRunScopedWithBookmarks(b, part, r, secAvailW, paraComments, paraBookmarks)
	}
	b.WriteString(`</w:sdtContent></w:sdt>`)
}

// writeBlocks 顺序写出块流内的全部段落、表格与块级内容控件
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, blocks 块级内容切片, trailingSectPr 末块附加的分节属性XML, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeBlocks(b *bytes.Buffer, part string, blocks []WordBlock, trailingSectPr string, secAvailW float64) {
	for i := range blocks {
		blk := &blocks[i]
		sectPr := ""
		if i == len(blocks)-1 {
			sectPr = trailingSectPr
		}
		switch blk.Kind {
		case "paragraph":
			if blk.Paragraph != nil {
				s.writeParagraph(b, part, blk.Paragraph, sectPr, secAvailW)
			}
		case "table":
			if blk.Table != nil {
				s.writeTable(b, part, blk.Table, secAvailW)
			}
		case "sdt":
			if blk.SDT != nil {
				s.writeBlockSDT(b, part, blk.SDT, sectPr, secAvailW)
			}
		}
	}
}

// writeParagraph 按ECMA-376顺序序列化单个段落（保留显式0段距、左对齐与无边框，支持制表位、首字下沉、书签、公式、编号与SDT）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, p 段落指针, sectPrXML 内嵌的分节属性XML, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeParagraph(b *bytes.Buffer, part string, p *WordParagraph, sectPrXML string, secAvailW float64) {
	s.writeParagraphWithParaID(b, part, p, sectPrXML, secAvailW, "")
}

// writeParagraphWithParaID 按ECMA-376顺序序列化单个段落并支持可选w14:paraId属性
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, p 段落指针, sectPrXML 内嵌的分节属性XML, secAvailW 正文可用宽度，单位pt, paraID 可选8位十六进制paraId
func (s *docxWriterState) writeParagraphWithParaID(b *bytes.Buffer, part string, p *WordParagraph, sectPrXML string, secAvailW float64, paraID string) {
	if paraID != "" {
		b.WriteString(`<w:p w14:paraId="`)
		b.WriteString(paraID)
		b.WriteString(`" w14:textId="77777777">`)
	} else {
		b.WriteString(`<w:p>`)
	}
	var ppr bytes.Buffer
	if p.StyleID != "" {
		ppr.WriteString(`<w:pStyle w:val="`)
		ppr.Write(appendXMLEscaped(nil, p.StyleID))
		ppr.WriteString(`"/>`)
	}
	if p.KeepNext {
		ppr.WriteString(`<w:keepNext/>`)
	}
	if p.KeepLines {
		ppr.WriteString(`<w:keepLines/>`)
	}
	if p.PageBreakBefore {
		ppr.WriteString(`<w:pageBreakBefore/>`)
	}
	if p.DropCap != nil {
		ppr.WriteString(`<w:framePr w:dropCap="`)
		ppr.WriteString(p.DropCap.Type)
		ppr.WriteString(`" w:lines="`)
		docxWriteInt(&ppr, int64(max(p.DropCap.Lines, 1)))
		ppr.WriteByte('"')
		if p.DropCap.HSpace > 0 {
			ppr.WriteString(` w:hSpace="`)
			docxWriteInt(&ppr, docxPtToTwips(p.DropCap.HSpace))
			ppr.WriteByte('"')
		}
		ppr.WriteString(`/>`)
	}
	if p.WidowControl != nil {
		if *p.WidowControl {
			ppr.WriteString(`<w:widowControl/>`)
		} else {
			ppr.WriteString(`<w:widowControl w:val="0"/>`)
		}
	}
	if p.ListID > 0 || p.ListLabel != "" {
		if numID, ilvl := s.registerListLabel(p); numID > 0 {
			ppr.WriteString(`<w:numPr><w:ilvl w:val="`)
			docxWriteInt(&ppr, int64(ilvl))
			ppr.WriteString(`"/><w:numId w:val="`)
			docxWriteInt(&ppr, int64(numID))
			ppr.WriteString(`"/></w:numPr>`)
		}
	}
	hasAnyBdr := false
	for i := 0; i < 4; i++ {
		if p.Borders[i] != nil || p.ExplicitBorders[i] {
			hasAnyBdr = true
			break
		}
	}
	if hasAnyBdr {
		ppr.WriteString(`<w:pBdr>`)
		docxWriteBorderTagEx(&ppr, "top", p.Borders[0], p.BorderStyles[0], p.ExplicitBorders[0], 0)
		docxWriteBorderTagEx(&ppr, "left", p.Borders[3], p.BorderStyles[3], p.ExplicitBorders[3], 0)
		docxWriteBorderTagEx(&ppr, "bottom", p.Borders[2], p.BorderStyles[2], p.ExplicitBorders[2], 0)
		docxWriteBorderTagEx(&ppr, "right", p.Borders[1], p.BorderStyles[1], p.ExplicitBorders[1], 0)
		ppr.WriteString(`</w:pBdr>`)
	}
	if p.Shading != nil {
		ppr.WriteString(`<w:shd w:val="clear" w:color="auto" w:fill="`)
		ppr.WriteString(formatHexRGB(*p.Shading))
		ppr.WriteString(`"/>`)
	}
	if len(p.TabStops) > 0 {
		ppr.WriteString(`<w:tabs>`)
		for _, ts := range p.TabStops {
			al := ts.Align
			if al == "" {
				al = "left"
			}
			ppr.WriteString(`<w:tab w:val="`)
			ppr.WriteString(al)
			ppr.WriteByte('"')
			if ts.Leader != "" && ts.Leader != "none" {
				ppr.WriteString(` w:leader="`)
				ppr.WriteString(ts.Leader)
				ppr.WriteByte('"')
			}
			ppr.WriteString(` w:pos="`)
			docxWriteInt(&ppr, docxPtToTwips(ts.Pos))
			ppr.WriteString(`"/>`)
		}
		ppr.WriteString(`</w:tabs>`)
	}
	if p.SnapToGrid != nil && !*p.SnapToGrid {
		ppr.WriteString(`<w:snapToGrid w:val="0"/>`)
	}
	if p.Kinsoku != nil {
		if *p.Kinsoku {
			ppr.WriteString(`<w:kinsoku w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:kinsoku w:val="0"/>`)
		}
	}
	if p.HangingPunct != nil {
		if *p.HangingPunct {
			ppr.WriteString(`<w:overflowPunct w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:overflowPunct w:val="0"/>`)
		}
	}
	if p.AutoSpaceDE != nil {
		if *p.AutoSpaceDE {
			ppr.WriteString(`<w:autoSpaceDE w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:autoSpaceDE w:val="0"/>`)
		}
	}
	if p.AutoSpaceDN != nil {
		if *p.AutoSpaceDN {
			ppr.WriteString(`<w:autoSpaceDN w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:autoSpaceDN w:val="0"/>`)
		}
	}
	if p.RTL {
		ppr.WriteString(`<w:bidi/>`)
	}
	if p.SpaceBefore > 0 || p.ExplicitSpaceBefore || p.SpaceAfter > 0 || p.ExplicitSpaceAfter || p.LineSpacing > 0 || p.LineRule != "" {
		ppr.WriteString(`<w:spacing`)
		if p.SpaceBefore > 0 || p.ExplicitSpaceBefore {
			ppr.WriteString(` w:before="`)
			docxWriteInt(&ppr, docxPtToTwips(p.SpaceBefore))
			ppr.WriteByte('"')
		}
		if p.SpaceAfter > 0 || p.ExplicitSpaceAfter {
			ppr.WriteString(` w:after="`)
			docxWriteInt(&ppr, docxPtToTwips(p.SpaceAfter))
			ppr.WriteByte('"')
		}
		if p.LineSpacing > 0 {
			switch p.LineRule {
			case "exact":
				ppr.WriteString(` w:line="`)
				docxWriteInt(&ppr, docxPtToTwips(p.LineSpacing))
				ppr.WriteString(`" w:lineRule="exact"`)
			case "atLeast":
				ppr.WriteString(` w:line="`)
				docxWriteInt(&ppr, docxPtToTwips(p.LineSpacing))
				ppr.WriteString(`" w:lineRule="atLeast"`)
			default:
				ppr.WriteString(` w:line="`)
				docxWriteInt(&ppr, int64(math.Round(p.LineSpacing*240.0)))
				ppr.WriteString(`" w:lineRule="auto"`)
			}
		}
		ppr.WriteString(`/>`)
	}
	if p.IndentLeft != 0 || p.IndentRight != 0 || p.FirstLine != 0 {
		ppr.WriteString(`<w:ind`)
		if p.IndentLeft != 0 {
			ppr.WriteString(` w:left="`)
			docxWriteInt(&ppr, docxPtToTwips(p.IndentLeft))
			ppr.WriteByte('"')
		}
		if p.IndentRight != 0 {
			ppr.WriteString(` w:right="`)
			docxWriteInt(&ppr, docxPtToTwips(p.IndentRight))
			ppr.WriteByte('"')
		}
		if p.FirstLine > 0 {
			ppr.WriteString(` w:firstLine="`)
			docxWriteInt(&ppr, docxPtToTwips(p.FirstLine))
			ppr.WriteByte('"')
		} else if p.FirstLine < 0 {
			ppr.WriteString(` w:hanging="`)
			docxWriteInt(&ppr, docxPtToTwips(-p.FirstLine))
			ppr.WriteByte('"')
		}
		ppr.WriteString(`/>`)
	}
	if p.ContextualSpacing {
		ppr.WriteString(`<w:contextualSpacing/>`)
	}
	if p.Align != "" && (p.Align != "left" || p.ExplicitAlign) {
		jc := p.Align
		if jc == "justify" {
			jc = "both"
		}
		ppr.WriteString(`<w:jc w:val="`)
		ppr.WriteString(jc)
		ppr.WriteString(`"/>`)
	}
	if p.OutlineLevel >= 1 && p.OutlineLevel <= 9 {
		ppr.WriteString(`<w:outlineLvl w:val="`)
		docxWriteInt(&ppr, int64(p.OutlineLevel-1))
		ppr.WriteString(`"/>`)
	}
	if sectPrXML != "" {
		ppr.WriteString(sectPrXML)
	}
	if ppr.Len() > 0 {
		b.WriteString(`<w:pPr>`)
		b.Write(ppr.Bytes())
		b.WriteString(`</w:pPr>`)
	}
	expandedCids := s.expandCommentIDs(p.CommentIDs)
	paraCommentSet := make(map[int]bool, len(expandedCids))
	for _, cid := range expandedCids {
		if cid > 0 && !paraCommentSet[cid] {
			paraCommentSet[cid] = true
			b.WriteString(`<w:commentRangeStart w:id="`)
			docxWriteInt(b, int64(cid))
			b.WriteString(`"/>`)
		}
	}
	paraBookmarkSet := make(map[string]bool, len(p.Bookmarks))
	bmIDs := make([]int, 0, len(p.Bookmarks))
	for _, bm := range p.Bookmarks {
		if bm == "" || paraBookmarkSet[bm] {
			continue
		}
		paraBookmarkSet[bm] = true
		s.nextBookmarkID++
		bmIDs = append(bmIDs, s.nextBookmarkID)
		b.WriteString(`<w:bookmarkStart w:id="`)
		docxWriteInt(b, int64(s.nextBookmarkID))
		b.WriteString(`" w:name="`)
		b.Write(appendXMLEscaped(nil, bm))
		b.WriteString(`"/>`)
	}
	if p.MathPara != nil {
		if len(p.MathPara.RawXML) > 0 {
			b.Write(p.MathPara.RawXML)
		} else if p.MathPara.PlainText != "" {
			b.WriteString(`<m:oMathPara><m:oMath><m:r><m:t>`)
			b.Write(appendXMLEscaped(nil, p.MathPara.PlainText))
			b.WriteString(`</m:t></m:r></m:oMath></m:oMathPara>`)
		}
	}
	for i := 0; i < len(p.Runs); {
		r := p.Runs[i]
		if r.SDT != nil {
			s.writeInlineSDT(b, part, r.SDT, secAvailW, paraCommentSet, paraBookmarkSet)
			i++
			continue
		}
		if r.LinkURI != "" {
			uri := r.LinkURI
			j := i + 1
			for j < len(p.Runs) && p.Runs[j].LinkURI == uri && p.Runs[j].SDT == nil {
				j++
			}
			if strings.HasPrefix(uri, "#") {
				b.WriteString(`<w:hyperlink w:anchor="`)
				b.Write(appendXMLEscaped(nil, strings.TrimPrefix(uri, "#")))
				b.WriteString(`">`)
			} else {
				rid := s.addExternalRel(part, relTypeHyperlink, uri)
				b.WriteString(`<w:hyperlink r:id="`)
				b.WriteString(rid)
				b.WriteString(`">`)
			}
			for k := i; k < j; k++ {
				s.writeRunScopedWithBookmarks(b, part, p.Runs[k], secAvailW, paraCommentSet, paraBookmarkSet)
			}
			b.WriteString(`</w:hyperlink>`)
			i = j
			continue
		}
		s.writeRunScopedWithBookmarks(b, part, r, secAvailW, paraCommentSet, paraBookmarkSet)
		i++
	}
	for _, bid := range bmIDs {
		b.WriteString(`<w:bookmarkEnd w:id="`)
		docxWriteInt(b, int64(bid))
		b.WriteString(`"/>`)
	}
	emittedCommentEnd := make(map[int]bool, len(expandedCids))
	for _, cid := range expandedCids {
		if cid > 0 && !emittedCommentEnd[cid] {
			emittedCommentEnd[cid] = true
			idStr := strconv.Itoa(cid)
			b.WriteString(`<w:commentRangeEnd w:id="`)
			b.WriteString(idStr)
			b.WriteString(`"/><w:r><w:commentReference w:id="`)
			b.WriteString(idStr)
			b.WriteString(`"/></w:r>`)
		}
	}
	b.WriteString(`</w:p>`)
}

// expandCommentIDs 将批注锚点ID列表展开为包含全部现代线程子回复ID的有序去重切片
// 入参: ids 原始批注ID切片
// 返回: []int 展开子回复后的有序去重批注ID切片
func (s *docxWriterState) expandCommentIDs(ids []int) []int {
	if len(ids) == 0 {
		return nil
	}
	out := make([]int, 0, len(ids))
	seen := make(map[int]bool, len(ids))
	var visit func(cid int)
	visit = func(cid int) {
		if cid <= 0 || seen[cid] {
			return
		}
		seen[cid] = true
		out = append(out, cid)
		for _, rid := range s.commentReplies[cid] {
			visit(rid)
		}
	}
	for _, cid := range ids {
		visit(cid)
	}
	return out
}

// writeRunScopedWithBookmarks 序列化单个WordRun并在存在Run级独立书签、批注或修订痕迹时包裹标准范围标签
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, r 待写出文本片段, secAvailW 正文可用宽度，单位pt, paraComments 外层段落已覆盖的批注ID集合, paraBookmarks 外层段落已覆盖的书签名集合
func (s *docxWriterState) writeRunScopedWithBookmarks(b *bytes.Buffer, part string, r WordRun, secAvailW float64, paraComments map[int]bool, paraBookmarks map[string]bool) {
	if r.SDT != nil {
		s.writeInlineSDT(b, part, r.SDT, secAvailW, paraComments, paraBookmarks)
		return
	}
	var localCids []int
	for _, cid := range s.expandCommentIDs(r.CommentIDs) {
		if cid > 0 && !paraComments[cid] {
			localCids = docxAppendUniqueInt(localCids, cid)
		}
	}
	for _, cid := range localCids {
		b.WriteString(`<w:commentRangeStart w:id="`)
		docxWriteInt(b, int64(cid))
		b.WriteString(`"/>`)
	}
	var localBmIDs []int
	for _, bm := range r.BookmarkNames {
		if bm == "" || (paraBookmarks != nil && paraBookmarks[bm]) {
			continue
		}
		s.nextBookmarkID++
		localBmIDs = append(localBmIDs, s.nextBookmarkID)
		b.WriteString(`<w:bookmarkStart w:id="`)
		docxWriteInt(b, int64(s.nextBookmarkID))
		b.WriteString(`" w:name="`)
		b.Write(appendXMLEscaped(nil, bm))
		b.WriteString(`"/>`)
	}
	if r.Revision != nil && (strings.EqualFold(r.Revision.Type, "ins") || strings.EqualFold(r.Revision.Type, "del")) {
		isDel := strings.EqualFold(r.Revision.Type, "del")
		tag := "ins"
		if isDel {
			tag = "del"
		}
		revID := r.Revision.ID
		if revID <= 0 {
			s.nextRevID++
			revID = s.nextRevID
		} else if revID > s.nextRevID {
			s.nextRevID = revID
		}
		b.WriteString(`<w:`)
		b.WriteString(tag)
		b.WriteString(` w:id="`)
		docxWriteInt(b, int64(revID))
		b.WriteByte('"')
		if r.Revision.Author != "" {
			b.WriteString(` w:author="`)
			b.Write(appendXMLEscaped(nil, r.Revision.Author))
			b.WriteString(`"`)
		}
		if r.Revision.Date != "" {
			b.WriteString(` w:date="`)
			b.Write(appendXMLEscaped(nil, r.Revision.Date))
			b.WriteString(`"`)
		}
		b.WriteString(`>`)
		if isDel {
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<w:delText xml:space="preserve">`)
			b.Write(appendXMLEscaped(nil, r.Text))
			b.WriteString(`</w:delText></w:r>`)
		} else {
			s.writeRun(b, part, r, secAvailW)
		}
		b.WriteString(`</w:`)
		b.WriteString(tag)
		b.WriteByte('>')
	} else {
		s.writeRun(b, part, r, secAvailW)
	}
	for _, bid := range localBmIDs {
		b.WriteString(`<w:bookmarkEnd w:id="`)
		docxWriteInt(b, int64(bid))
		b.WriteString(`"/>`)
	}
	for _, cid := range localCids {
		idStr := strconv.Itoa(cid)
		b.WriteString(`<w:commentRangeEnd w:id="`)
		b.WriteString(idStr)
		b.WriteString(`"/><w:r><w:commentReference w:id="`)
		b.WriteString(idStr)
		b.WriteString(`"/></w:r>`)
	}
}

// writeRun 序列化单个WordRun（支持复杂域、页眉页脚动态域、制表符/ptab、分栏/清除换行、脚注/尾注、拼音、公式、图片、形状、图表、SmartArt与VML）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, r 待写出文本片段, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeRun(b *bytes.Buffer, part string, r WordRun, secAvailW float64) {
	if r.Tab {
		b.WriteString(`<w:r>`)
		docxWriteRPr(b, r)
		b.WriteString(`<w:tab/></w:r>`)
	}
	if r.PTab != nil {
		al := r.PTab.Align
		if al == "" {
			al = "right"
		}
		relTo := r.PTab.RelativeTo
		if relTo == "" {
			relTo = "margin"
		}
		ldr := r.PTab.Leader
		if ldr == "" {
			ldr = "none"
		}
		b.WriteString(`<w:r>`)
		docxWriteRPr(b, r)
		b.WriteString(`<w:ptab w:relativeTo="`)
		b.WriteString(relTo)
		b.WriteString(`" w:alignment="`)
		b.WriteString(al)
		b.WriteString(`" w:leader="`)
		b.WriteString(ldr)
		b.WriteString(`"/></w:r>`)
	}
	if r.FootnoteID > 0 {
		b.WriteString(`<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="`)
		docxWriteInt(b, int64(r.FootnoteID))
		b.WriteString(`"/></w:r>`)
	}
	if r.EndnoteID > 0 {
		b.WriteString(`<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:endnoteReference w:id="`)
		docxWriteInt(b, int64(r.EndnoteID))
		b.WriteString(`"/></w:r>`)
	}
	if r.Ruby != nil {
		s.writeRubyRun(b, part, r.Ruby, secAvailW)
	}
	if r.Math != nil {
		if len(r.Math.RawXML) > 0 {
			b.Write(r.Math.RawXML)
		} else if r.Math.PlainText != "" {
			b.WriteString(`<m:oMath><m:r><m:t>`)
			b.Write(appendXMLEscaped(nil, r.Math.PlainText))
			b.WriteString(`</m:t></m:r></m:oMath>`)
		}
	}
	if strings.TrimSpace(r.FieldInstr) != "" {
		b.WriteString(`<w:r><w:fldChar w:fldCharType="begin"/></w:r>`)
		b.WriteString(`<w:r><w:instrText xml:space="preserve"> `)
		b.Write(appendXMLEscaped(nil, strings.TrimSpace(r.FieldInstr)))
		b.WriteString(` </w:instrText></w:r>`)
		b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
		b.WriteString(`<w:r>`)
		docxWriteRPr(b, r)
		b.WriteString(`<w:t xml:space="preserve">`)
		b.Write(appendXMLEscaped(nil, r.Text))
		b.WriteString(`</w:t></w:r>`)
		b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
	} else if r.Text != "" {
		if docxIsHeaderFooterPart(part) {
			for _, fp := range docxSplitFieldParts(r.Text) {
				if fp.instr != "" {
					b.WriteString(`<w:fldSimple w:instr="`)
					b.WriteString(fp.instr)
					b.WriteString(`"><w:r>`)
					docxWriteRPr(b, r)
					b.WriteString(`<w:t>1</w:t></w:r></w:fldSimple>`)
				} else if fp.text != "" {
					b.WriteString(`<w:r>`)
					docxWriteRPr(b, r)
					b.WriteString(`<w:t xml:space="preserve">`)
					b.Write(appendXMLEscaped(nil, fp.text))
					b.WriteString(`</w:t></w:r>`)
				}
			}
		} else {
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<w:t xml:space="preserve">`)
			b.Write(appendXMLEscaped(nil, r.Text))
			b.WriteString(`</w:t></w:r>`)
		}
	}
	if r.Image != nil && (len(r.Image.Data) > 0 || len(r.Image.SVGData) > 0) {
		b.WriteString(`<w:r>`)
		s.writeDrawingImage(b, part, r.Image)
		b.WriteString(`</w:r>`)
	}
	if r.Shape != nil && (r.Shape.Width > 0 && r.Shape.Height > 0 || r.Shape.IsGroup || len(r.Shape.Children) > 0) {
		b.WriteString(`<w:r>`)
		s.writeDrawingShape(b, part, r.Shape, secAvailW)
		b.WriteString(`</w:r>`)
	}
	if r.Chart != nil && (r.Chart.Chart != nil || (r.Chart.pkg != nil && r.Chart.PartPath != "")) {
		b.WriteString(`<w:r>`)
		s.writeDrawingChart(b, part, r.Chart)
		b.WriteString(`</w:r>`)
	}
	if r.SmartArt != nil {
		b.WriteString(`<w:r>`)
		s.writeDrawingSmartArt(b, part, r.SmartArt)
		b.WriteString(`</w:r>`)
	}
	if r.VML != nil {
		s.writeVMLRun(b, part, r.VML)
	}
	if r.Break {
		if r.BreakClear != "" {
			b.WriteString(`<w:r><w:br w:clear="`)
			b.WriteString(r.BreakClear)
			b.WriteString(`"/></w:r>`)
		} else {
			b.WriteString(`<w:r><w:br/></w:r>`)
		}
	}
	if r.ColumnBreak {
		b.WriteString(`<w:r><w:br w:type="column"/></w:r>`)
	}
	if r.PageBreak {
		b.WriteString(`<w:r><w:br w:type="page"/></w:r>`)
	}
}

// copySourcePartTree 将源OPC部件及其所有下级相对关系依赖无损复制到当前opcWriter并返回目标部件路径
// 入参: srcPkg 源OPC容器包, srcPart 源部件路径
// 返回: string 目标部件路径, bool 是否复制成功
func (s *docxWriterState) copySourcePartTree(srcPkg *opcPackage, srcPart string) (string, bool) {
	if srcPkg == nil || srcPart == "" {
		return "", false
	}
	cleaned := cleanOPCPartPath(srcPart)
	if dst, ok := s.copiedSrcParts[cleaned]; ok {
		return dst, true
	}
	data, err := srcPkg.readPart(cleaned)
	if err != nil {
		return "", false
	}
	ct := srcPkg.partOverrideContentType(cleaned)
	if ct == "" {
		ext := strings.TrimPrefix(path.Ext(cleaned), ".")
		if ext != "" {
			if m := srcPkg.contentType(cleaned); m != "" {
				s.ow.setDefaultContentType(ext, m)
			}
		}
	}
	if !s.ow.hasPart(cleaned) {
		s.ow.addPart(cleaned, ct, data)
	}
	s.copiedSrcParts[cleaned] = cleaned
	if rels, rerr := srcPkg.partRelsList(cleaned); rerr == nil && len(rels) > 0 {
		for _, rel := range rels {
			if isOPCSignatureRel(srcPkg, cleaned, rel) {
				continue
			}
			if strings.EqualFold(rel.TargetMode, "External") {
				s.ow.partRels[cleaned] = upsertOPCRel(s.ow.partRels[cleaned], rel)
				continue
			}
			if subTarget := srcPkg.resolveTarget(cleaned, rel.Target); subTarget != "" {
				_, _ = s.copySourcePartTree(srcPkg, subTarget)
			}
			s.ow.partRels[cleaned] = upsertOPCRel(s.ow.partRels[cleaned], rel)
		}
	}
	return cleaned, true
}

// writeDrawingSmartArt 写出SmartArt图示（优先保留原始dgm部件与关系，缺失源包时回落矢量形状）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, sa SmartArt图示对象指针
func (s *docxWriterState) writeDrawingSmartArt(b *bytes.Buffer, part string, sa *WordSmartArt) {
	if sa == nil {
		return
	}
	w, h := sa.Width, sa.Height
	if w <= 0 {
		w = 240.0
	}
	if h <= 0 {
		h = 120.0
	}
	srcPkg := sa.pkg
	if srcPkg == nil {
		srcPkg = s.srcPkg
	}
	srcPart := sa.sourcePart
	if srcPart == "" {
		srcPart = part
	}
	copyRel := func(origRID, relType string) string {
		if srcPkg == nil || origRID == "" {
			return ""
		}
		target, ok := srcPkg.resolveRel(srcPart, origRID)
		if !ok || target == "" {
			return ""
		}
		dst, okCopy := s.copySourcePartTree(srcPkg, target)
		if !okCopy {
			return ""
		}
		relTarget := strings.TrimPrefix(dst, "word/")
		return s.addInternalRel(part, relType, relTarget)
	}
	dmRID := copyRel(sa.dataRID, relTypeDiagramData)
	loRID := copyRel(sa.layoutRID, relTypeDiagramLayout)
	qsRID := copyRel(sa.quickStyleRID, relTypeDiagramQuickStyle)
	csRID := copyRel(sa.colorRID, relTypeDiagramColors)
	if sa.drawingRID != "" {
		_ = copyRel(sa.drawingRID, relTypeDiagramDrawing)
	}
	if dmRID == "" && loRID == "" {
		alt := sa.Alt
		if alt == "" {
			alt = "SmartArt"
		}
		fallbackFill := SolidScenePaint(rgb8Color(0xE8, 0xF0, 0xFE))
		fallback := &WordShape{
			PresetGeom: "roundRect",
			Width:      w,
			Height:     h,
			Inline:     sa.Inline,
			X:          sa.X,
			Y:          sa.Y,
			BehindDoc:  sa.BehindDoc,
			Wrap:       sa.Wrap,
			Anchor:     sa.Anchor,
			Fill:       &fallbackFill,
			Stroke:     &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x44, 0x72, 0xC4)), Width: 1.0},
			Paragraphs: []WordParagraph{{Align: "center", Runs: []WordRun{{Text: alt, FontSize: 10.5, Color: gfxgo.Black}}}},
		}
		s.writeDrawingShape(b, part, fallback, w)
		return
	}
	cx := strconv.FormatInt(ptToEMU(w), 10)
	cy := strconv.FormatInt(ptToEMU(h), 10)
	docPrID := strconv.Itoa(s.nextDocPrID)
	s.nextDocPrID++
	name := "Diagram " + docPrID
	descr := sa.Alt
	if descr == "" {
		descr = name
	}
	isInline := sa.Inline || (sa.Anchor == nil && sa.Wrap == "" && sa.X == 0 && sa.Y == 0 && !sa.BehindDoc)
	b.WriteString(`<w:drawing>`)
	if isInline {
		b.WriteString(`<wp:inline distT="0" distB="0" distL="0" distR="0">`)
		b.WriteString(`<wp:extent cx="`)
		b.WriteString(cx)
		b.WriteString(`" cy="`)
		b.WriteString(cy)
		b.WriteString(`"/>`)
		b.WriteString(`<wp:effectExtent l="0" t="0" r="0" b="0"/>`)
		b.WriteString(`<wp:docPr id="`)
		b.WriteString(docPrID)
		b.WriteString(`" name="`)
		b.WriteString(name)
		b.WriteString(`" descr="`)
		b.Write(appendXMLEscaped(nil, descr))
		b.WriteString(`"/><wp:cNvGraphicFramePr/>`)
	} else {
		s.writeAnchorPrefix(b, cx, cy, docPrID, name, descr, sa.X, sa.Y, sa.Wrap, sa.BehindDoc, sa.Anchor, false)
	}
	b.WriteString(`<a:graphic><a:graphicData uri="`)
	b.WriteString(docxNSDiagram)
	b.WriteString(`"><dgm:relIds xmlns:dgm="`)
	b.WriteString(docxNSDiagram)
	b.WriteString(`" xmlns:r="`)
	b.WriteString(docxNSRel)
	b.WriteByte('"')
	if dmRID != "" {
		b.WriteString(` r:dm="`)
		b.WriteString(dmRID)
		b.WriteByte('"')
	}
	if loRID != "" {
		b.WriteString(` r:lo="`)
		b.WriteString(loRID)
		b.WriteByte('"')
	}
	if qsRID != "" {
		b.WriteString(` r:qs="`)
		b.WriteString(qsRID)
		b.WriteByte('"')
	}
	if csRID != "" {
		b.WriteString(` r:cs="`)
		b.WriteString(csRID)
		b.WriteByte('"')
	}
	b.WriteString(`/></a:graphicData></a:graphic>`)
	if isInline {
		b.WriteString(`</wp:inline>`)
	} else {
		b.WriteString(`</wp:anchor>`)
	}
	b.WriteString(`</w:drawing>`)
}

// writeVMLRun 写出<w:pict>或<w:object>原始VML并安全重映射其源包媒体或OLE关系ID
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, v VML或OLE对象指针
func (s *docxWriterState) writeVMLRun(b *bytes.Buffer, part string, v *WordVML) {
	if v == nil || len(v.RawXML) == 0 {
		return
	}
	rawStr := string(v.RawXML)
	srcPkg := v.pkg
	if srcPkg == nil {
		srcPkg = s.srcPkg
	}
	srcPart := v.PartPath
	if srcPart == "" {
		srcPart = part
	}
	if srcPkg != nil {
		if rels, err := srcPkg.partRelsList(srcPart); err == nil && len(rels) > 0 {
			for _, rel := range rels {
				if rel.ID == "" {
					continue
				}
				needle := `"` + rel.ID + `"`
				if !strings.Contains(rawStr, needle) {
					continue
				}
				var newRID string
				if strings.EqualFold(rel.TargetMode, "External") {
					newRID = s.addExternalRel(part, rel.Type, rel.Target)
				} else if target := srcPkg.resolveTarget(srcPart, rel.Target); target != "" {
					if dst, ok := s.copySourcePartTree(srcPkg, target); ok {
						newRID = s.addInternalRel(part, rel.Type, strings.TrimPrefix(dst, "word/"))
					}
				}
				if newRID != "" && newRID != rel.ID {
					rawStr = strings.ReplaceAll(rawStr, `r:id="`+rel.ID+`"`, `r:id="`+newRID+`"`)
					rawStr = strings.ReplaceAll(rawStr, `o:relid="`+rel.ID+`"`, `o:relid="`+newRID+`"`)
				}
			}
		}
	}
	b.WriteString(`<w:r>`)
	b.WriteString(rawStr)
	b.WriteString(`</w:r>`)
}

// writeDrawingChart 全面采用chartPartMeta与buildChartSpaceXML写出经典c:chart或ChartEx的cx:chart及样式扩展部件
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, ch 图表对象指针
func (s *docxWriterState) writeDrawingChart(b *bytes.Buffer, part string, ch *WordChart) {
	var rawXML []byte
	ct, relType, extPrefix, isEx := chartPartMeta(ch.Chart)
	if ch.Chart != nil {
		rawXML = buildChartSpaceXML(ch.Chart)
	} else if ch.pkg != nil && ch.PartPath != "" {
		if data, err := ch.pkg.readPart(ch.PartPath); err == nil {
			rawXML = data
			if ch.pkg.contentType(ch.PartPath) == chartExContentType || bytes.Contains(rawXML, []byte("chartex")) {
				ct, relType, extPrefix, isEx = chartExContentType, relTypeChartEx, "chartEx", true
			}
		}
	}
	if len(rawXML) == 0 {
		return
	}
	var fileName, chartPart string
	for {
		s.nextChartID++
		cand := extPrefix + strconv.Itoa(s.nextChartID) + ".xml"
		full := "word/charts/" + cand
		if !s.ow.hasPart(full) && (s.srcPkg == nil || !s.srcPkg.hasPart(full)) {
			fileName = cand
			chartPart = full
			break
		}
	}
	s.ow.addPart(chartPart, ct, rawXML)
	rid := s.addInternalRel(part, relType, "charts/"+fileName)
	if stXML, csXML := chartResolveAuxStyleParts(ch.Chart, isEx); len(stXML) > 0 || len(csXML) > 0 {
		if len(stXML) > 0 {
			stName := "style" + strconv.Itoa(s.nextChartID) + ".xml"
			s.ow.addPart("word/charts/"+stName, docxCTChartStyle, stXML)
			s.addInternalRel(chartPart, docxRelTypeChartStyle, stName)
		}
		if len(csXML) > 0 {
			csName := "colors" + strconv.Itoa(s.nextChartID) + ".xml"
			s.ow.addPart("word/charts/"+csName, docxCTChartColorStyle, csXML)
			s.addInternalRel(chartPart, docxRelTypeChartColorStyle, csName)
		}
	}
	w, h := ch.Width, ch.Height
	if w <= 0 {
		w = 360.0
	}
	if h <= 0 {
		h = 220.0
	}
	cx := strconv.FormatInt(ptToEMU(w), 10)
	cy := strconv.FormatInt(ptToEMU(h), 10)
	docPrID := strconv.Itoa(s.nextDocPrID)
	s.nextDocPrID++
	name := "Chart " + docPrID
	descr := ch.Alt
	if descr == "" && ch.Chart != nil {
		descr = ch.Chart.Title
	}
	if descr == "" {
		descr = name
	}
	isInline := ch.Inline || (ch.Anchor == nil && ch.Wrap == "" && ch.X == 0 && ch.Y == 0 && !ch.BehindDoc)
	if isEx {
		b.WriteString(`<mc:AlternateContent><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">`)
	}
	b.WriteString(`<w:drawing>`)
	if isInline {
		b.WriteString(`<wp:inline distT="0" distB="0" distL="0" distR="0">`)
		b.WriteString(`<wp:extent cx="`)
		b.WriteString(cx)
		b.WriteString(`" cy="`)
		b.WriteString(cy)
		b.WriteString(`"/>`)
		b.WriteString(`<wp:effectExtent l="0" t="0" r="0" b="0"/>`)
		b.WriteString(`<wp:docPr id="`)
		b.WriteString(docPrID)
		b.WriteString(`" name="`)
		b.WriteString(name)
		b.WriteString(`" descr="`)
		b.Write(appendXMLEscaped(nil, descr))
		b.WriteString(`"/>`)
		b.WriteString(`<wp:cNvGraphicFramePr/>`)
	} else {
		s.writeAnchorPrefix(b, cx, cy, docPrID, name, descr, ch.X, ch.Y, ch.Wrap, ch.BehindDoc, ch.Anchor, false)
	}
	if isEx {
		b.WriteString(`<a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSCX)
		b.WriteString(`">`)
		b.WriteString(`<cx:chart xmlns:cx="`)
		b.WriteString(docxNSCX)
		b.WriteString(`" xmlns:r="`)
		b.WriteString(docxNSRel)
		b.WriteString(`" r:id="`)
		b.WriteString(rid)
		b.WriteString(`"/>`)
		b.WriteString(`</a:graphicData></a:graphic>`)
	} else {
		b.WriteString(`<a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSChart)
		b.WriteString(`">`)
		b.WriteString(`<c:chart xmlns:c="`)
		b.WriteString(docxNSChart)
		b.WriteString(`" xmlns:r="`)
		b.WriteString(docxNSRel)
		b.WriteString(`" r:id="`)
		b.WriteString(rid)
		b.WriteString(`"/>`)
		b.WriteString(`</a:graphicData></a:graphic>`)
	}
	if isInline {
		b.WriteString(`</wp:inline>`)
	} else {
		b.WriteString(`</wp:anchor>`)
	}
	b.WriteString(`</w:drawing>`)
	if isEx {
		b.WriteString(`</mc:Choice><mc:Fallback><w:t>[ChartEx]</w:t></mc:Fallback></mc:AlternateContent>`)
	}
}

// writeRubyRun 序列化<w:ruby>东亚拼音注音节点
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, rb 拼音注音对象指针, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeRubyRun(b *bytes.Buffer, part string, rb *WordRuby, secAvailW float64) {
	al := rb.Align
	if al == "" {
		al = "distributeSpace"
	}
	hps := int64(10)
	if rb.FontSize > 0 {
		hps = docxPtToHalfPt(rb.FontSize)
	}
	baseHps := int64(21)
	if rb.BaseSize > 0 {
		baseHps = docxPtToHalfPt(rb.BaseSize)
	}
	raise := int64(18)
	if rb.Raise > 0 {
		raise = docxPtToHalfPt(rb.Raise)
	}
	b.WriteString(`<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="`)
	b.WriteString(al)
	b.WriteString(`"/><w:hps w:val="`)
	docxWriteInt(b, hps)
	b.WriteString(`"/><w:hpsRaise w:val="`)
	docxWriteInt(b, raise)
	b.WriteString(`"/><w:hpsBaseText w:val="`)
	docxWriteInt(b, baseHps)
	b.WriteString(`"/></w:rubyPr><w:rt>`)
	for _, rr := range rb.RT {
		s.writeRun(b, part, rr, secAvailW)
	}
	b.WriteString(`</w:rt><w:rubyBase>`)
	for _, br := range rb.Base {
		s.writeRun(b, part, br, secAvailW)
	}
	b.WriteString(`</w:rubyBase></w:ruby></w:r>`)
}

// writeAnchorPrefix 写出<wp:anchor>通用定位、参照系、绕排与docPr前导XML片段
// 入参: b 目标字节缓冲区, cx 宽度EMU文本, cy 高度EMU文本, docPrID 图形对象唯一ID文本, name 图形对象名称, descr 替代描述文本, x 默认水平偏移，单位pt, y 默认垂直偏移，单位pt, wrap 环绕模式, behindDoc 是否置于文字下方, anc 可选锚点定位配置, lockAspect 是否锁定纵横比
func (s *docxWriterState) writeAnchorPrefix(b *bytes.Buffer, cx, cy, docPrID, name, descr string, x, y float64, wrap string, behindDoc bool, anc *WordAnchor, lockAspect bool) {
	behind := "0"
	if behindDoc || (anc != nil && anc.BehindDoc) {
		behind = "1"
	}
	relH := "column"
	relV := "paragraph"
	distT, distB, distL, distR := int64(0), int64(0), int64(114300), int64(114300)
	relHeight := "251658240"
	wrapText := "bothSides"
	alignH, alignV := "", ""
	if anc != nil {
		if anc.RelFromH != "" {
			relH = anc.RelFromH
		}
		if anc.RelFromV != "" {
			relV = anc.RelFromV
		}
		distT = ptToEMU(anc.DistTop)
		distB = ptToEMU(anc.DistBottom)
		distL = ptToEMU(anc.DistLeft)
		distR = ptToEMU(anc.DistRight)
		if anc.RelativeHeight != 0 {
			relHeight = strconv.Itoa(anc.RelativeHeight)
		}
		if anc.WrapText != "" {
			wrapText = anc.WrapText
		}
		alignH = anc.AlignH
		alignV = anc.AlignV
		if anc.HasPosX {
			x = anc.PosX
		}
		if anc.HasPosY {
			y = anc.PosY
		}
	}
	layoutInCell := "1"
	allowOverlap := "1"
	if anc != nil {
		if !anc.LayoutInCell {
			layoutInCell = "0"
		}
		if !anc.AllowOverlap {
			allowOverlap = "0"
		}
	}
	b.WriteString(`<wp:anchor distT="`)
	docxWriteInt(b, distT)
	b.WriteString(`" distB="`)
	docxWriteInt(b, distB)
	b.WriteString(`" distL="`)
	docxWriteInt(b, distL)
	b.WriteString(`" distR="`)
	docxWriteInt(b, distR)
	b.WriteString(`" simplePos="0" relativeHeight="`)
	b.WriteString(relHeight)
	b.WriteString(`" behindDoc="`)
	b.WriteString(behind)
	b.WriteString(`" locked="0" layoutInCell="`)
	b.WriteString(layoutInCell)
	b.WriteString(`" allowOverlap="`)
	b.WriteString(allowOverlap)
	b.WriteString(`">`)
	b.WriteString(`<wp:simplePos x="0" y="0"/>`)
	if alignH != "" {
		b.WriteString(`<wp:positionH relativeFrom="`)
		b.WriteString(relH)
		b.WriteString(`"><wp:align>`)
		b.WriteString(alignH)
		b.WriteString(`</wp:align></wp:positionH>`)
	} else {
		b.WriteString(`<wp:positionH relativeFrom="`)
		b.WriteString(relH)
		b.WriteString(`"><wp:posOffset>`)
		docxWriteInt(b, ptToEMU(x))
		b.WriteString(`</wp:posOffset></wp:positionH>`)
	}
	if alignV != "" {
		b.WriteString(`<wp:positionV relativeFrom="`)
		b.WriteString(relV)
		b.WriteString(`"><wp:align>`)
		b.WriteString(alignV)
		b.WriteString(`</wp:align></wp:positionV>`)
	} else {
		b.WriteString(`<wp:positionV relativeFrom="`)
		b.WriteString(relV)
		b.WriteString(`"><wp:posOffset>`)
		docxWriteInt(b, ptToEMU(y))
		b.WriteString(`</wp:posOffset></wp:positionV>`)
	}
	b.WriteString(`<wp:extent cx="`)
	b.WriteString(cx)
	b.WriteString(`" cy="`)
	b.WriteString(cy)
	b.WriteString(`"/>`)
	b.WriteString(`<wp:effectExtent l="0" t="0" r="0" b="0"/>`)
	writeWrapPoly := func() {
		b.WriteString(`<wp:wrapPolygon edited="0">`)
		if anc != nil && len(anc.WrapPolygon) >= 3 {
			for i, pt := range anc.WrapPolygon {
				xs := strconv.FormatInt(int64(math.Round(pt.X)), 10)
				ys := strconv.FormatInt(int64(math.Round(pt.Y)), 10)
				if i == 0 {
					b.WriteString(`<wp:start x="`)
					b.WriteString(xs)
					b.WriteString(`" y="`)
					b.WriteString(ys)
					b.WriteString(`"/>`)
				} else {
					b.WriteString(`<wp:lineTo x="`)
					b.WriteString(xs)
					b.WriteString(`" y="`)
					b.WriteString(ys)
					b.WriteString(`"/>`)
				}
			}
			p0 := anc.WrapPolygon[0]
			b.WriteString(`<wp:lineTo x="`)
			docxWriteInt(b, int64(math.Round(p0.X)))
			b.WriteString(`" y="`)
			docxWriteInt(b, int64(math.Round(p0.Y)))
			b.WriteString(`"/>`)
		} else {
			b.WriteString(`<wp:start x="0" y="0"/><wp:lineTo x="0" y="21600"/><wp:lineTo x="21600" y="21600"/><wp:lineTo x="21600" y="0"/><wp:lineTo x="0" y="0"/>`)
		}
		b.WriteString(`</wp:wrapPolygon>`)
	}
	switch wrap {
	case "square":
		b.WriteString(`<wp:wrapSquare wrapText="`)
		b.WriteString(wrapText)
		b.WriteString(`"/>`)
	case "tight":
		b.WriteString(`<wp:wrapTight wrapText="`)
		b.WriteString(wrapText)
		b.WriteString(`">`)
		writeWrapPoly()
		b.WriteString(`</wp:wrapTight>`)
	case "through":
		b.WriteString(`<wp:wrapThrough wrapText="`)
		b.WriteString(wrapText)
		b.WriteString(`">`)
		writeWrapPoly()
		b.WriteString(`</wp:wrapThrough>`)
	case "topAndBottom":
		b.WriteString(`<wp:wrapTopAndBottom/>`)
	default:
		b.WriteString(`<wp:wrapNone/>`)
	}
	b.WriteString(`<wp:docPr id="`)
	b.WriteString(docPrID)
	b.WriteString(`" name="`)
	b.WriteString(name)
	b.WriteString(`" descr="`)
	b.Write(appendXMLEscaped(nil, descr))
	b.WriteString(`"/>`)
	if lockAspect {
		b.WriteString(`<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>`)
	} else {
		b.WriteString(`<wp:cNvGraphicFramePr/>`)
	}
}

// writeDrawingImage 按Word16严格Schema顺序写出内嵌或浮动图像（支持哈希去重、SVG双存、旋转翻转、预设裁剪与边框）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, img 图像对象指针
func (s *docxWriterState) writeDrawingImage(b *bytes.Buffer, part string, img *WordImage) {
	mainRID, svgRID := s.registerImagePair(part, img)
	cx := strconv.FormatInt(ptToEMU(math.Max(img.Width, 1)), 10)
	cy := strconv.FormatInt(ptToEMU(math.Max(img.Height, 1)), 10)
	docPrID := strconv.Itoa(s.nextDocPrID)
	s.nextDocPrID++
	picID := strconv.Itoa(s.nextDocPrID)
	s.nextDocPrID++
	name := "Picture " + docPrID
	descr := img.Alt
	if descr == "" {
		descr = name
	}
	isInline := img.Inline || (img.Anchor == nil && img.Wrap == "" && img.X == 0 && img.Y == 0 && !img.BehindDoc)
	b.WriteString(`<w:drawing>`)
	if isInline {
		b.WriteString(`<wp:inline distT="0" distB="0" distL="0" distR="0">`)
		b.WriteString(`<wp:extent cx="`)
		b.WriteString(cx)
		b.WriteString(`" cy="`)
		b.WriteString(cy)
		b.WriteString(`"/>`)
		b.WriteString(`<wp:effectExtent l="0" t="0" r="0" b="0"/>`)
		b.WriteString(`<wp:docPr id="`)
		b.WriteString(docPrID)
		b.WriteString(`" name="`)
		b.WriteString(name)
		b.WriteString(`" descr="`)
		b.Write(appendXMLEscaped(nil, descr))
		b.WriteString(`"/>`)
		b.WriteString(`<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>`)
	} else {
		s.writeAnchorPrefix(b, cx, cy, docPrID, name, descr, img.X, img.Y, img.Wrap, img.BehindDoc, img.Anchor, true)
	}
	b.WriteString(`<a:graphic><a:graphicData uri="`)
	b.WriteString(docxNSPic)
	b.WriteString(`">`)
	b.WriteString(`<pic:pic><pic:nvPicPr><pic:cNvPr id="`)
	b.WriteString(picID)
	b.WriteString(`" name="`)
	b.WriteString(name)
	b.WriteString(`"/><pic:cNvPicPr/></pic:nvPicPr>`)
	b.WriteString(`<pic:blipFill>`)
	if svgRID != "" {
		b.WriteString(`<a:blip r:embed="`)
		b.WriteString(mainRID)
		b.WriteString(`"><a:extLst><a:ext uri="`)
		b.WriteString(docxSVGExtURI)
		b.WriteString(`"><asvg:svgBlip xmlns:asvg="`)
		b.WriteString(docxNSSVGBlip)
		b.WriteString(`" r:embed="`)
		b.WriteString(svgRID)
		b.WriteString(`"/></a:ext></a:extLst></a:blip>`)
	} else {
		b.WriteString(`<a:blip r:embed="`)
		b.WriteString(mainRID)
		b.WriteString(`"/>`)
	}
	if !img.Crop.Empty() && (img.Crop.Min.X > 0 || img.Crop.Min.Y > 0 || img.Crop.Max.X < 1 || img.Crop.Max.Y < 1) {
		l := strconv.FormatInt(int64(math.Round(clamp01(img.Crop.Min.X)*100000)), 10)
		t := strconv.FormatInt(int64(math.Round(clamp01(img.Crop.Min.Y)*100000)), 10)
		r := strconv.FormatInt(int64(math.Round(clamp01(1-img.Crop.Max.X)*100000)), 10)
		bt := strconv.FormatInt(int64(math.Round(clamp01(1-img.Crop.Max.Y)*100000)), 10)
		b.WriteString(`<a:srcRect l="`)
		b.WriteString(l)
		b.WriteString(`" t="`)
		b.WriteString(t)
		b.WriteString(`" r="`)
		b.WriteString(r)
		b.WriteString(`" b="`)
		b.WriteString(bt)
		b.WriteString(`"/>`)
	}
	b.WriteString(`<a:stretch><a:fillRect/></a:stretch></pic:blipFill>`)
	b.WriteString(`<pic:spPr><a:xfrm`)
	if img.Rotation != 0 {
		b.WriteString(` rot="`)
		docxWriteInt(b, int64(math.Round(img.Rotation*60000.0)))
		b.WriteByte('"')
	}
	if img.FlipH {
		b.WriteString(` flipH="1"`)
	}
	if img.FlipV {
		b.WriteString(` flipV="1"`)
	}
	b.WriteString(`><a:off x="0" y="0"/><a:ext cx="`)
	b.WriteString(cx)
	b.WriteString(`" cy="`)
	b.WriteString(cy)
	b.WriteString(`"/></a:xfrm>`)
	preset := img.PresetGeom
	if preset == "" {
		preset = "rect"
	}
	b.WriteString(`<a:prstGeom prst="`)
	b.WriteString(preset)
	b.WriteString(`"><a:avLst/></a:prstGeom>`)
	docxWriteDMLStroke(b, img.Stroke)
	b.WriteString(`</pic:spPr></pic:pic></a:graphicData></a:graphic>`)
	if isInline {
		b.WriteString(`</wp:inline>`)
	} else {
		b.WriteString(`</wp:anchor>`)
	}
	b.WriteString(`</w:drawing>`)
}

// writeWSPShapeBody 序列化单个<wps:wsp>矢量形状元素体（供顶层形状与组合子形状复用）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, sh 矢量形状对象指针, offX 相对左上角X偏移，单位pt, offY 相对左上角Y偏移，单位pt
func (s *docxWriterState) writeWSPShapeBody(b *bytes.Buffer, part string, sh *WordShape, offX, offY float64) {
	w := math.Max(sh.Width, 1)
	h := math.Max(sh.Height, 1)
	ox := strconv.FormatInt(ptToEMU(offX), 10)
	oy := strconv.FormatInt(ptToEMU(offY), 10)
	cx := strconv.FormatInt(ptToEMU(w), 10)
	cy := strconv.FormatInt(ptToEMU(h), 10)
	preset := sh.PresetGeom
	if preset == "" {
		preset = "rect"
	}
	b.WriteString(`<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm`)
	if sh.Rotation != 0 {
		b.WriteString(` rot="`)
		docxWriteInt(b, int64(math.Round(sh.Rotation*60000.0)))
		b.WriteByte('"')
	}
	if sh.FlipH {
		b.WriteString(` flipH="1"`)
	}
	if sh.FlipV {
		b.WriteString(` flipV="1"`)
	}
	b.WriteString(`><a:off x="`)
	b.WriteString(ox)
	b.WriteString(`" y="`)
	b.WriteString(oy)
	b.WriteString(`"/><a:ext cx="`)
	b.WriteString(cx)
	b.WriteString(`" cy="`)
	b.WriteString(cy)
	b.WriteString(`"/></a:xfrm>`)
	b.WriteString(`<a:prstGeom prst="`)
	b.WriteString(preset)
	b.WriteString(`"><a:avLst/></a:prstGeom>`)
	if len(sh.BlipData) > 0 {
		rid := s.registerMediaBytes(part, sh.BlipFormat, sh.BlipData)
		b.WriteString(`<a:blipFill><a:blip r:embed="`)
		b.WriteString(rid)
		b.WriteString(`"/><a:stretch><a:fillRect/></a:stretch></a:blipFill>`)
	} else {
		docxWriteDMLFill(b, sh.Fill)
	}
	docxWriteDMLStroke(b, sh.Stroke)
	b.WriteString(`</wps:spPr>`)
	if len(sh.Blocks) > 0 {
		b.WriteString(`<wps:txbx><w:txbxContent>`)
		s.writeBlocks(b, part, sh.Blocks, "", math.Max(w-14.4, 24.0))
		b.WriteString(`</w:txbxContent></wps:txbx>`)
	} else if len(sh.Paragraphs) > 0 {
		b.WriteString(`<wps:txbx><w:txbxContent>`)
		for i := range sh.Paragraphs {
			s.writeParagraph(b, part, &sh.Paragraphs[i], "", math.Max(w-14.4, 24.0))
		}
		b.WriteString(`</w:txbxContent></wps:txbx>`)
	}
	b.WriteString(`<wps:bodyPr`)
	if sh.HasTextPadding[3] {
		b.WriteString(` lIns="`)
		docxWriteInt(b, ptToEMU(sh.TextPadding[3]))
		b.WriteByte('"')
	}
	if sh.HasTextPadding[0] {
		b.WriteString(` tIns="`)
		docxWriteInt(b, ptToEMU(sh.TextPadding[0]))
		b.WriteByte('"')
	}
	if sh.HasTextPadding[1] {
		b.WriteString(` rIns="`)
		docxWriteInt(b, ptToEMU(sh.TextPadding[1]))
		b.WriteByte('"')
	}
	if sh.HasTextPadding[2] {
		b.WriteString(` bIns="`)
		docxWriteInt(b, ptToEMU(sh.TextPadding[2]))
		b.WriteByte('"')
	}
	if sh.TextVAlign != "" {
		b.WriteString(` anchor="`)
		b.WriteString(sh.TextVAlign)
		b.WriteByte('"')
	}
	if sh.TextVert != "" {
		b.WriteString(` vert="`)
		b.WriteString(sh.TextVert)
		b.WriteByte('"')
	}
	if sh.TextWrap != "" {
		b.WriteString(` wrap="`)
		b.WriteString(sh.TextWrap)
		b.WriteByte('"')
	}
	b.WriteString(`/></wps:wsp>`)
}

// writeWPGGroupBody 递归序列化<wpg:wgp>组合形状及其子形状与子图片
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, grp 组合形状对象指针, offX 相对左上角X偏移，单位pt, offY 相对左上角Y偏移，单位pt
func (s *docxWriterState) writeWPGGroupBody(b *bytes.Buffer, part string, grp *WordShape, offX, offY float64) {
	w := math.Max(grp.Width, 1)
	h := math.Max(grp.Height, 1)
	ox := strconv.FormatInt(ptToEMU(offX), 10)
	oy := strconv.FormatInt(ptToEMU(offY), 10)
	cx := strconv.FormatInt(ptToEMU(w), 10)
	cy := strconv.FormatInt(ptToEMU(h), 10)
	chOffX, chOffY, chExtW, chExtH := int64(0), int64(0), ptToEMU(w), ptToEMU(h)
	if grp.groupXfrm != nil && grp.groupXfrm.ChW > 0 && grp.groupXfrm.ChH > 0 {
		chOffX = ptToEMU(grp.groupXfrm.ChX)
		chOffY = ptToEMU(grp.groupXfrm.ChY)
		chExtW = ptToEMU(grp.groupXfrm.ChW)
		chExtH = ptToEMU(grp.groupXfrm.ChH)
	}
	b.WriteString(`<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm`)
	if grp.Rotation != 0 {
		b.WriteString(` rot="`)
		docxWriteInt(b, int64(math.Round(grp.Rotation*60000.0)))
		b.WriteByte('"')
	}
	if grp.FlipH {
		b.WriteString(` flipH="1"`)
	}
	if grp.FlipV {
		b.WriteString(` flipV="1"`)
	}
	b.WriteString(`><a:off x="`)
	b.WriteString(ox)
	b.WriteString(`" y="`)
	b.WriteString(oy)
	b.WriteString(`"/><a:ext cx="`)
	b.WriteString(cx)
	b.WriteString(`" cy="`)
	b.WriteString(cy)
	b.WriteString(`"/>`)
	b.WriteString(`<a:chOff x="`)
	docxWriteInt(b, chOffX)
	b.WriteString(`" y="`)
	docxWriteInt(b, chOffY)
	b.WriteString(`"/>`)
	b.WriteString(`<a:chExt cx="`)
	docxWriteInt(b, chExtW)
	b.WriteString(`" cy="`)
	docxWriteInt(b, chExtH)
	b.WriteString(`"/></a:xfrm></wpg:grpSpPr>`)
	for _, ch := range grp.Children {
		if ch == nil {
			continue
		}
		if ch.IsGroup || len(ch.Children) > 0 || len(ch.ChildImages) > 0 {
			s.writeWPGGroupBody(b, part, ch, ch.X, ch.Y)
		} else {
			s.writeWSPShapeBody(b, part, ch, ch.X, ch.Y)
		}
	}
	for _, im := range grp.ChildImages {
		if im == nil || (len(im.Data) == 0 && len(im.SVGData) == 0) {
			continue
		}
		mainRID, svgRID := s.registerImagePair(part, im)
		picID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		name := "Picture " + picID
		ix := strconv.FormatInt(ptToEMU(im.X), 10)
		iy := strconv.FormatInt(ptToEMU(im.Y), 10)
		icx := strconv.FormatInt(ptToEMU(math.Max(im.Width, 1)), 10)
		icy := strconv.FormatInt(ptToEMU(math.Max(im.Height, 1)), 10)
		b.WriteString(`<pic:pic><pic:nvPicPr><pic:cNvPr id="`)
		b.WriteString(picID)
		b.WriteString(`" name="`)
		b.WriteString(name)
		b.WriteString(`"/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill>`)
		if svgRID != "" {
			b.WriteString(`<a:blip r:embed="`)
			b.WriteString(mainRID)
			b.WriteString(`"><a:extLst><a:ext uri="`)
			b.WriteString(docxSVGExtURI)
			b.WriteString(`"><asvg:svgBlip xmlns:asvg="`)
			b.WriteString(docxNSSVGBlip)
			b.WriteString(`" r:embed="`)
			b.WriteString(svgRID)
			b.WriteString(`"/></a:ext></a:extLst></a:blip>`)
		} else {
			b.WriteString(`<a:blip r:embed="`)
			b.WriteString(mainRID)
			b.WriteString(`"/>`)
		}
		b.WriteString(`<a:stretch><a:fillRect/></a:stretch></pic:blipFill><pic:spPr><a:xfrm><a:off x="`)
		b.WriteString(ix)
		b.WriteString(`" y="`)
		b.WriteString(iy)
		b.WriteString(`"/><a:ext cx="`)
		b.WriteString(icx)
		b.WriteString(`" cy="`)
		b.WriteString(icy)
		b.WriteString(`"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic>`)
	}
	b.WriteString(`</wpg:wgp>`)
}

// writeDrawingShape 写出DrawingML矢量形状或<wpg:wgp>组合形状（支持渐变/图片填充、完整描边、绕排与behindDoc、bodyPr与块流文本框）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, sh 矢量形状或组合对象指针, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeDrawingShape(b *bytes.Buffer, part string, sh *WordShape, secAvailW float64) {
	w, h := sh.Width, sh.Height
	if (w <= 0 || h <= 0) && (sh.IsGroup || len(sh.Children) > 0) {
		for _, ch := range sh.Children {
			if ch != nil {
				if ch.X+ch.Width > w {
					w = ch.X + ch.Width
				}
				if ch.Y+ch.Height > h {
					h = ch.Y + ch.Height
				}
			}
		}
		sh.Width = w
		sh.Height = h
	}
	cx := strconv.FormatInt(ptToEMU(math.Max(w, 1)), 10)
	cy := strconv.FormatInt(ptToEMU(math.Max(h, 1)), 10)
	docPrID := strconv.Itoa(s.nextDocPrID)
	s.nextDocPrID++
	name := "Shape " + docPrID
	isGroup := sh.IsGroup || len(sh.Children) > 0 || len(sh.ChildImages) > 0
	if isGroup {
		name = "Group " + docPrID
	}
	b.WriteString(`<w:drawing>`)
	if sh.Inline {
		b.WriteString(`<wp:inline distT="0" distB="0" distL="0" distR="0">`)
		b.WriteString(`<wp:extent cx="`)
		b.WriteString(cx)
		b.WriteString(`" cy="`)
		b.WriteString(cy)
		b.WriteString(`"/><wp:effectExtent l="0" t="0" r="0" b="0"/>`)
		b.WriteString(`<wp:docPr id="`)
		b.WriteString(docPrID)
		b.WriteString(`" name="`)
		b.WriteString(name)
		b.WriteString(`"/><wp:cNvGraphicFramePr/>`)
	} else {
		s.writeAnchorPrefix(b, cx, cy, docPrID, name, name, sh.X, sh.Y, sh.Wrap, sh.BehindDoc, sh.Anchor, false)
	}
	if isGroup {
		b.WriteString(`<a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSWPG)
		b.WriteString(`">`)
		s.writeWPGGroupBody(b, part, sh, 0, 0)
		b.WriteString(`</a:graphicData></a:graphic>`)
	} else {
		b.WriteString(`<a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSWPS)
		b.WriteString(`">`)
		s.writeWSPShapeBody(b, part, sh, 0, 0)
		b.WriteString(`</a:graphicData></a:graphic>`)
	}
	if sh.Inline {
		b.WriteString(`</wp:inline>`)
	} else {
		b.WriteString(`</wp:anchor>`)
	}
	b.WriteString(`</w:drawing>`)
	_ = secAvailW
}

// writeTable 按ECMA-376规范写出<w:tbl>（适配当前节宽、支持显式0边距/无边框/斜线/竖排/单元格间距/gridBefore与浮动表格）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, tbl 表格对象指针, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeTable(b *bytes.Buffer, part string, tbl *WordTable, secAvailW float64) {
	numCols := len(tbl.ColWidths)
	for _, row := range tbl.Rows {
		c := row.GridBefore + row.GridAfter
		for _, cell := range row.Cells {
			c += max(cell.ColSpan, 1)
		}
		if c > numCols {
			numCols = c
		}
	}
	if numCols == 0 {
		return
	}
	if secAvailW <= 0 {
		secAvailW = docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	}
	colWidths := make([]float64, numCols)
	totalW := 0.0
	for i := 0; i < numCols; i++ {
		if i < len(tbl.ColWidths) && tbl.ColWidths[i] > 0 {
			colWidths[i] = tbl.ColWidths[i]
		} else {
			colWidths[i] = secAvailW / float64(numCols)
		}
		totalW += colWidths[i]
	}
	b.WriteString(`<w:tbl><w:tblPr>`)
	if tbl.StyleID != "" {
		b.WriteString(`<w:tblStyle w:val="`)
		b.Write(appendXMLEscaped(nil, tbl.StyleID))
		b.WriteString(`"/>`)
	}
	if tbl.Floating != nil {
		tf := tbl.Floating
		b.WriteString(`<w:tblpPr`)
		if tf.HorzAnchor != "" {
			b.WriteString(` w:horzAnchor="`)
			b.WriteString(tf.HorzAnchor)
			b.WriteByte('"')
		}
		if tf.VertAnchor != "" {
			b.WriteString(` w:vertAnchor="`)
			b.WriteString(tf.VertAnchor)
			b.WriteByte('"')
		}
		if tf.HasX {
			b.WriteString(` w:tblpX="`)
			docxWriteInt(b, docxPtToTwips(tf.X))
			b.WriteByte('"')
		}
		if tf.HasY {
			b.WriteString(` w:tblpY="`)
			docxWriteInt(b, docxPtToTwips(tf.Y))
			b.WriteByte('"')
		}
		if tf.AlignH != "" {
			b.WriteString(` w:tblpXSpec="`)
			b.WriteString(tf.AlignH)
			b.WriteByte('"')
		}
		if tf.AlignV != "" {
			b.WriteString(` w:tblpYSpec="`)
			b.WriteString(tf.AlignV)
			b.WriteByte('"')
		}
		if tf.LeftFromText > 0 {
			b.WriteString(` w:leftFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.LeftFromText))
			b.WriteByte('"')
		}
		if tf.RightFromText > 0 {
			b.WriteString(` w:rightFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.RightFromText))
			b.WriteByte('"')
		}
		if tf.TopFromText > 0 {
			b.WriteString(` w:topFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.TopFromText))
			b.WriteByte('"')
		}
		if tf.BottomFromText > 0 {
			b.WriteString(` w:bottomFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.BottomFromText))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
		if tf.Overlap != "" {
			b.WriteString(`<w:tblOverlap w:val="`)
			b.WriteString(tf.Overlap)
			b.WriteString(`"/>`)
		}
	}
	if tbl.WidthType == "pct" && tbl.Width > 0 {
		b.WriteString(`<w:tblW w:w="`)
		docxWriteInt(b, int64(math.Round(tbl.Width*5000.0)))
		b.WriteString(`" w:type="pct"/>`)
	} else {
		b.WriteString(`<w:tblW w:w="`)
		docxWriteInt(b, docxPtToTwips(totalW))
		b.WriteString(`" w:type="dxa"/>`)
	}
	if tbl.Align != "" {
		b.WriteString(`<w:jc w:val="`)
		b.WriteString(tbl.Align)
		b.WriteString(`"/>`)
	}
	if tbl.CellSpacing > 0 {
		b.WriteString(`<w:tblCellSpacing w:w="`)
		docxWriteInt(b, docxPtToTwips(tbl.CellSpacing))
		b.WriteString(`" w:type="dxa"/>`)
	}
	if tbl.Indent != 0 {
		b.WriteString(`<w:tblInd w:w="`)
		docxWriteInt(b, docxPtToTwips(tbl.Indent))
		b.WriteString(`" w:type="dxa"/>`)
	}
	hasTblBdr := false
	for i := 0; i < 6; i++ {
		if tbl.Borders[i] != nil || tbl.ExplicitBorders[i] {
			hasTblBdr = true
			break
		}
	}
	if hasTblBdr {
		b.WriteString(`<w:tblBorders>`)
		docxWriteBorderTagEx(b, "top", tbl.Borders[0], tbl.BorderStyles[0], tbl.ExplicitBorders[0], 0)
		docxWriteBorderTagEx(b, "left", tbl.Borders[3], tbl.BorderStyles[3], tbl.ExplicitBorders[3], 0)
		docxWriteBorderTagEx(b, "bottom", tbl.Borders[2], tbl.BorderStyles[2], tbl.ExplicitBorders[2], 0)
		docxWriteBorderTagEx(b, "right", tbl.Borders[1], tbl.BorderStyles[1], tbl.ExplicitBorders[1], 0)
		docxWriteBorderTagEx(b, "insideH", tbl.Borders[4], tbl.BorderStyles[4], tbl.ExplicitBorders[4], 0)
		docxWriteBorderTagEx(b, "insideV", tbl.Borders[5], tbl.BorderStyles[5], tbl.ExplicitBorders[5], 0)
		b.WriteString(`</w:tblBorders>`)
	}
	if tbl.Shading != nil {
		b.WriteString(`<w:shd w:val="clear" w:color="auto" w:fill="`)
		b.WriteString(formatHexRGB(*tbl.Shading))
		b.WriteString(`"/>`)
	}
	if tbl.HasLayout && !tbl.LayoutFixed {
		b.WriteString(`<w:tblLayout w:type="autofit"/>`)
	} else {
		b.WriteString(`<w:tblLayout w:type="fixed"/>`)
	}
	if tbl.HasDefaultPadding[0] || tbl.HasDefaultPadding[1] || tbl.HasDefaultPadding[2] || tbl.HasDefaultPadding[3] {
		b.WriteString(`<w:tblCellMar>`)
		if tbl.HasDefaultPadding[0] {
			b.WriteString(`<w:top w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[0]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[3] {
			b.WriteString(`<w:left w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[3]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[2] {
			b.WriteString(`<w:bottom w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[2]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		if tbl.HasDefaultPadding[1] {
			b.WriteString(`<w:right w:w="`)
			docxWriteInt(b, docxPtToTwips(tbl.DefaultPadding[1]))
			b.WriteString(`" w:type="dxa"/>`)
		}
		b.WriteString(`</w:tblCellMar>`)
	}
	b.WriteString(`</w:tblPr><w:tblGrid>`)
	for _, cw := range colWidths {
		b.WriteString(`<w:gridCol w:w="`)
		docxWriteInt(b, docxPtToTwips(cw))
		b.WriteString(`"/>`)
	}
	b.WriteString(`</w:tblGrid>`)
	for _, row := range tbl.Rows {
		b.WriteString(`<w:tr>`)
		if row.Height > 0 || row.CantSplit || row.IsHeader || row.GridBefore > 0 || row.GridAfter > 0 {
			b.WriteString(`<w:trPr>`)
			if row.GridBefore > 0 {
				b.WriteString(`<w:gridBefore w:val="`)
				docxWriteInt(b, int64(row.GridBefore))
				b.WriteString(`"/>`)
			}
			if row.GridAfter > 0 {
				b.WriteString(`<w:gridAfter w:val="`)
				docxWriteInt(b, int64(row.GridAfter))
				b.WriteString(`"/>`)
			}
			if row.CantSplit {
				b.WriteString(`<w:cantSplit/>`)
			}
			if row.Height > 0 {
				rule := "atLeast"
				if row.ExactHeight {
					rule = "exact"
				}
				b.WriteString(`<w:trHeight w:val="`)
				docxWriteInt(b, docxPtToTwips(row.Height))
				b.WriteString(`" w:hRule="`)
				b.WriteString(rule)
				b.WriteString(`"/>`)
			}
			if row.IsHeader {
				b.WriteString(`<w:tblHeader/>`)
			}
			b.WriteString(`</w:trPr>`)
		}
		col := row.GridBefore
		for _, cell := range row.Cells {
			span := max(cell.ColSpan, 1)
			cw := cell.Width
			if cw <= 0 {
				for k := 0; k < span && col+k < len(colWidths); k++ {
					cw += colWidths[col+k]
				}
			}
			b.WriteString(`<w:tc><w:tcPr>`)
			if cell.WidthPct > 0 {
				b.WriteString(`<w:tcW w:w="`)
				docxWriteInt(b, int64(math.Round(cell.WidthPct*5000.0)))
				b.WriteString(`" w:type="pct"/>`)
			} else {
				b.WriteString(`<w:tcW w:w="`)
				docxWriteInt(b, docxPtToTwips(cw))
				b.WriteString(`" w:type="dxa"/>`)
			}
			if span > 1 {
				b.WriteString(`<w:gridSpan w:val="`)
				docxWriteInt(b, int64(span))
				b.WriteString(`"/>`)
			}
			if cell.VMergeContinue {
				b.WriteString(`<w:vMerge/>`)
			} else if cell.RowSpan > 1 {
				b.WriteString(`<w:vMerge w:val="restart"/>`)
			}
			hasCBdr := cell.DiagTLBR != nil || cell.DiagBLTR != nil
			for i := 0; i < 4; i++ {
				if cell.Borders[i] != nil || cell.ExplicitBorders[i] {
					hasCBdr = true
					break
				}
			}
			if hasCBdr {
				b.WriteString(`<w:tcBorders>`)
				docxWriteBorderTagEx(b, "top", cell.Borders[0], cell.BorderStyles[0], cell.ExplicitBorders[0], 0)
				docxWriteBorderTagEx(b, "left", cell.Borders[3], cell.BorderStyles[3], cell.ExplicitBorders[3], 0)
				docxWriteBorderTagEx(b, "bottom", cell.Borders[2], cell.BorderStyles[2], cell.ExplicitBorders[2], 0)
				docxWriteBorderTagEx(b, "right", cell.Borders[1], cell.BorderStyles[1], cell.ExplicitBorders[1], 0)
				if cell.DiagTLBR != nil {
					docxWriteBorderTag(b, "tl2br", cell.DiagTLBR)
				}
				if cell.DiagBLTR != nil {
					docxWriteBorderTag(b, "tr2bl", cell.DiagBLTR)
				}
				b.WriteString(`</w:tcBorders>`)
			}
			if cell.Shading != nil {
				b.WriteString(`<w:shd w:val="clear" w:color="auto" w:fill="`)
				b.WriteString(formatHexRGB(*cell.Shading))
				b.WriteString(`"/>`)
			}
			if cell.NoWrap {
				b.WriteString(`<w:noWrap/>`)
			}
			hasMar := cell.HasPadding[0] || cell.HasPadding[1] || cell.HasPadding[2] || cell.HasPadding[3] ||
				cell.Padding[0] > 0 || cell.Padding[1] > 0 || cell.Padding[2] > 0 || cell.Padding[3] > 0
			if hasMar {
				b.WriteString(`<w:tcMar>`)
				if cell.HasPadding[0] || cell.Padding[0] > 0 {
					b.WriteString(`<w:top w:w="`)
					docxWriteInt(b, docxPtToTwips(cell.Padding[0]))
					b.WriteString(`" w:type="dxa"/>`)
				}
				if cell.HasPadding[3] || cell.Padding[3] > 0 {
					b.WriteString(`<w:left w:w="`)
					docxWriteInt(b, docxPtToTwips(cell.Padding[3]))
					b.WriteString(`" w:type="dxa"/>`)
				}
				if cell.HasPadding[2] || cell.Padding[2] > 0 {
					b.WriteString(`<w:bottom w:w="`)
					docxWriteInt(b, docxPtToTwips(cell.Padding[2]))
					b.WriteString(`" w:type="dxa"/>`)
				}
				if cell.HasPadding[1] || cell.Padding[1] > 0 {
					b.WriteString(`<w:right w:w="`)
					docxWriteInt(b, docxPtToTwips(cell.Padding[1]))
					b.WriteString(`" w:type="dxa"/>`)
				}
				b.WriteString(`</w:tcMar>`)
			}
			if cell.TextDirection != "" {
				b.WriteString(`<w:textDirection w:val="`)
				b.WriteString(cell.TextDirection)
				b.WriteString(`"/>`)
			}
			if cell.VAlign != "" && cell.VAlign != "top" {
				b.WriteString(`<w:vAlign w:val="`)
				b.WriteString(cell.VAlign)
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:tcPr>`)
			if len(cell.Blocks) == 0 {
				b.WriteString(`<w:p/>`)
			} else {
				s.writeBlocks(b, part, cell.Blocks, "", math.Max(cw-10.0, 24.0))
				if cell.Blocks[len(cell.Blocks)-1].Kind == "table" {
					b.WriteString(`<w:p/>`)
				}
			}
			b.WriteString(`</w:tc>`)
			col += span
		}
		b.WriteString(`</w:tr>`)
	}
	b.WriteString(`</w:tbl>`)
}
