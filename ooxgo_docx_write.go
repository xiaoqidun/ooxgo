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
	"sort"
	"strconv"
	"strings"

	"github.com/xiaoqidun/gfxgo"
	basefont "github.com/xiaoqidun/ooxgo/internal/base/font"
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
	docxCTTheme                = "application/vnd.openxmlformats-officedocument.theme+xml"
	docxCTComments             = "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"
	docxCTCommentsExtended     = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtended+xml"
	docxCTCommentsExtensible   = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsExtensible+xml"
	docxCTCommentsIds          = "application/vnd.openxmlformats-officedocument.wordprocessingml.commentsIds+xml"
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
	docxNSWP14                 = "http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing"
	docxNSDrawing              = "http://schemas.openxmlformats.org/drawingml/2006/main"
	docxNSPic                  = "http://schemas.openxmlformats.org/drawingml/2006/picture"
	docxNSWPS                  = "http://schemas.microsoft.com/office/word/2010/wordprocessingShape"
	docxNSWPG                  = "http://schemas.microsoft.com/office/word/2010/wordprocessingGroup"
	docxNSWPC                  = "http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas"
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
	docxNSW16CID               = "http://schemas.microsoft.com/office/word/2016/wordml/cid"
	docxRootXMLNS              = ` xmlns:w="` + docxNSWord + `" xmlns:r="` + docxNSRel + `" xmlns:wp="` + docxNSWP + `" xmlns:wp14="` + docxNSWP14 + `" xmlns:a="` + docxNSDrawing + `" xmlns:pic="` + docxNSPic + `" xmlns:wps="` + docxNSWPS + `" xmlns:wpg="` + docxNSWPG + `" xmlns:wpc="` + docxNSWPC + `" xmlns:c="` + docxNSChart + `" xmlns:cx="` + docxNSCX + `" xmlns:dgm="` + docxNSDiagram + `" xmlns:m="` + docxNSMath + `" xmlns:mc="` + docxNSMC + `" xmlns:v="` + docxNSVML + `" xmlns:o="` + docxNSOffice + `" xmlns:w10="` + docxNSW10 + `" xmlns:w14="` + docxNSW14 + `" xmlns:w15="` + docxNSW15 + `" xmlns:w16cex="` + docxNSW16CEX + `"`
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
	id           int
	abstractID   int
	multiLevel   bool
	numStyleLink string
	styleLink    string
	levels       []WordListLevel
	overrides    []WordListLevelOverride
}

// docxPicBulletItem 记录word/numbering.xml中需要写出的图片项目符号条目
type docxPicBulletItem struct {
	id  int
	rid string
	wPt float64
	hPt float64
}

// docxTOCSwitchSpec 保存从TOC域指令解析出的级别范围、样式映射、TC类型、省略页码与图表题注开关
type docxTOCSwitchSpec struct {
	minLevel     int
	maxLevel     int
	customStyles map[string]int
	tcType       string
	useTC        bool
	omitPageMin  int
	omitPageMax  int
	omitAllPages bool
	seqLabel     string
	rawInstr     string
}

// docxTOCHeadingEntry 保存目录缓存生成期间收集的标题文本、级别、书签名、估算或精确页码与页码省略标记
type docxTOCHeadingEntry struct {
	title    string
	level    int
	bookmark string
	page     int
	omitPage bool
}

// docxWriterState 维护单次DOCX整包序列化期间的部件关系、源包增量保真、图片去重、图表、SmartArt、修订、页眉页脚、跨段批注书签、字体与列表编号状态
type docxWriterState struct {
	ow                  *opcWriter
	srcPkg              *opcPackage
	nextDocPrID         int
	nextMediaID         int
	nextChartID         int
	nextEmbedID         int
	nextSmartArtID      int
	nextHeaderID        int
	nextFooterID        int
	nextBookmarkID      int
	nextRevID           int
	nextFontID          int
	nextParaID          uint32
	partRelSeq          map[string]int
	partRelCache        map[string]string
	mediaCache          map[string]string
	copiedSrcParts      map[string]string
	baseNumID           int
	baseAbstractID      int
	numDefs             []docxWriteNumDef
	numByListID         map[int]int
	activeAutoListKey   string
	activeAutoListNumID int
	hfRIDCache          map[*WordHeaderFooter]string
	commentReplies      map[int][]int
	activeComments      map[int]bool
	activeBookmarks     map[string]int
	commentEndPara      map[int]*WordParagraph
	bookmarkEndPara     map[string]*WordParagraph
	preserveNumbering   bool
	wroteThemePart      bool
	wroteCustomXMLParts map[string]bool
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
	if sec.MarginTop == 0 && sec.MarginBottom == 0 {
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

// writeXMLEscaped 将字符串按XML转义规则直接写入目标字节缓冲区并单遍过滤XML 1.0非法控制字符
// 入参: b 目标字节缓冲区, s 待转义字符串
func writeXMLEscaped(b *bytes.Buffer, s string) {
	last := 0
	n := len(s)
	for i := 0; i < n; i++ {
		ch := s[i]
		if ch >= 0x20 && ch != '&' && ch != '<' && ch != '>' && ch != '"' && ch != '\'' && ch != 0xEF {
			continue
		}
		if ch == 0xEF {
			if i+2 < n && s[i+1] == 0xBF && (s[i+2] == 0xBE || s[i+2] == 0xBF) {
				if i > last {
					b.WriteString(s[last:i])
				}
				i += 2
				last = i + 1
			}
			continue
		}
		if ch < 0x20 {
			if ch == '\t' || ch == '\n' || ch == '\r' {
				continue
			}
			if i > last {
				b.WriteString(s[last:i])
			}
			last = i + 1
			continue
		}
		if i > last {
			b.WriteString(s[last:i])
		}
		switch ch {
		case '&':
			b.WriteString("&amp;")
		case '<':
			b.WriteString("&lt;")
		case '>':
			b.WriteString("&gt;")
		case '"':
			b.WriteString("&quot;")
		case '\'':
			b.WriteString("&apos;")
		}
		last = i + 1
	}
	if last < n {
		b.WriteString(s[last:])
	}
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

// docxParseTOCSwitches 解析TOC域指令中的\o、\t、\f、\n与\c开关参数
// 入参: instr 原始TOC域指令字符串, fallbackMax 未指定\o时的默认最大级别
// 返回: docxTOCSwitchSpec 解析后的TOC开关规格
func docxParseTOCSwitches(instr string, fallbackMax int) docxTOCSwitchSpec {
	if fallbackMax <= 0 {
		fallbackMax = 3
	}
	if fallbackMax > 9 {
		fallbackMax = 9
	}
	spec := docxTOCSwitchSpec{
		minLevel: 1,
		maxLevel: fallbackMax,
		rawInstr: strings.TrimSpace(instr),
	}
	if spec.rawInstr == "" {
		spec.rawInstr = `TOC \o "1-` + strconv.Itoa(fallbackMax) + `" \h \z \u`
		return spec
	}
	parseRange := func(val string) (int, int, bool) {
		val = strings.TrimSpace(strings.Trim(val, `"'`))
		if val == "" {
			return 0, 0, false
		}
		if idx := strings.IndexByte(val, '-'); idx >= 0 {
			a, errA := strconv.Atoi(strings.TrimSpace(val[:idx]))
			b, errB := strconv.Atoi(strings.TrimSpace(val[idx+1:]))
			if errA == nil && errB == nil && a >= 1 && b >= a {
				return max(a, 1), min(b, 9), true
			}
			return 0, 0, false
		}
		if n, err := strconv.Atoi(val); err == nil && n >= 1 {
			n = min(n, 9)
			return n, n, true
		}
		return 0, 0, false
	}
	toks := docxTokenizeFieldInstr(spec.rawInstr)
	hasO := false
	for i := 0; i < len(toks); i++ {
		t := toks[i]
		if len(t) < 2 || t[0] != '\\' {
			continue
		}
		sw := strings.ToLower(t[1:2])
		nextVal := ""
		if i+1 < len(toks) && !strings.HasPrefix(toks[i+1], `\`) {
			nextVal = toks[i+1]
		}
		switch sw {
		case "o":
			if lo, hi, ok := parseRange(nextVal); ok {
				spec.minLevel = lo
				spec.maxLevel = hi
				hasO = true
				i++
			}
		case "t":
			if nextVal != "" {
				if spec.customStyles == nil {
					spec.customStyles = make(map[string]int)
				}
				parts := strings.Split(strings.Trim(nextVal, `"'`), ",")
				for k := 0; k+1 < len(parts); k += 2 {
					sn := strings.ToLower(strings.TrimSpace(parts[k]))
					if lv, err := strconv.Atoi(strings.TrimSpace(parts[k+1])); err == nil && sn != "" && lv >= 1 && lv <= 9 {
						spec.customStyles[sn] = lv
					}
				}
				if !hasO {
					spec.minLevel = 0
					spec.maxLevel = 0
				}
				i++
			}
		case "f":
			spec.useTC = true
			if nextVal != "" {
				spec.tcType = strings.TrimSpace(strings.Trim(nextVal, `"'`))
				i++
			}
			if !hasO && len(spec.customStyles) == 0 {
				spec.minLevel = 0
				spec.maxLevel = 0
			}
		case "n":
			if lo, hi, ok := parseRange(nextVal); ok {
				spec.omitPageMin = lo
				spec.omitPageMax = hi
				i++
			} else {
				spec.omitAllPages = true
			}
		case "c":
			if nextVal != "" {
				spec.seqLabel = strings.TrimSpace(strings.Trim(nextVal, `"'`))
				spec.minLevel = 0
				spec.maxLevel = 0
				i++
			}
		}
	}
	return spec
}

// docxBuildTOCCacheBlocksWithSpec 根据TOC开关规格与标题条目生成完整包裹全部条目的TOC缓存块列表
// 入参: entries 目录标题条目切片, title 目录标题文本, spec TOC开关规格, availW 正文可用宽度，单位pt
// 返回: []WordBlock 目录缓存段落块切片
func docxBuildTOCCacheBlocksWithSpec(entries []docxTOCHeadingEntry, title string, spec docxTOCSwitchSpec, availW float64) []WordBlock {
	if availW <= 72.0 {
		availW = docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	}
	instr := strings.TrimSpace(spec.rawInstr)
	if instr == "" {
		maxLvl := spec.maxLevel
		if maxLvl <= 0 {
			maxLvl = 3
		}
		instr = `TOC \o "1-` + strconv.Itoa(min(maxLvl, 9)) + `" \h \z \u`
	}
	var blocks []WordBlock
	if title != "" {
		spec1 := docxWriteHeadingSizes[1]
		blocks = append(blocks, WordBlock{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				StyleID:     "TOCHeading",
				Align:       "left",
				SpaceBefore: spec1[1],
				SpaceAfter:  spec1[2],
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
					{Text: "目录", FieldInstr: instr, tocFieldRole: "single"},
				},
			},
		})
		return blocks
	}
	for i, ent := range entries {
		indent := float64(max(ent.level-1, 0)) * 12.0
		pageStr := strconv.Itoa(max(ent.page, 1))
		var runs []WordRun
		if i == 0 {
			runs = append(runs, WordRun{FieldInstr: instr, tocFieldRole: "begin"})
		}
		runs = append(runs, WordRun{
			Text:       ent.title,
			LinkURI:    "#" + ent.bookmark,
			FontFamily: "等线",
			FontSize:   10.5,
			Color:      gfxgo.Black,
		})
		if !ent.omitPage {
			runs = append(runs,
				WordRun{
					Tab:     true,
					LinkURI: "#" + ent.bookmark,
				},
				WordRun{
					Text:       pageStr,
					LinkURI:    "#" + ent.bookmark,
					FieldInstr: "PAGEREF " + ent.bookmark + ` \h`,
					FontFamily: "Calibri",
					FontSize:   10.5,
					Color:      gfxgo.Black,
				},
			)
		}
		if i == len(entries)-1 {
			runs = append(runs, WordRun{tocFieldRole: "end"})
		}
		var tabs []WordTabStop
		if !ent.omitPage {
			tabs = []WordTabStop{{Pos: availW, Align: "right", Leader: "dot"}}
		}
		blocks = append(blocks, WordBlock{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				StyleID:    "TOC" + strconv.Itoa(min(max(ent.level, 1), 9)),
				Align:      "left",
				SpaceAfter: 3.0,
				IndentLeft: indent,
				TabStops:   tabs,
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

// docxHasTOCSDT 判断文档中是否包含任意需要刷新页码缓存的TOC内容控件或裸TOC域
// 入参: d 文档对象指针
// 返回: bool 是否包含TOC目录
func docxHasTOCSDT(d *WordDocument) bool {
	if d == nil {
		return false
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for _, blk := range sec.Blocks {
			if blk.Kind == "sdt" && blk.SDT != nil && blk.SDT.isTOC {
				return true
			}
			if blk.Kind == "paragraph" && blk.Paragraph != nil {
				for _, r := range blk.Paragraph.Runs {
					if strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "TOC") {
						return true
					}
				}
			}
		}
	}
	return false
}

// docxWriteSectPrBodyNodes 序列化不含页眉页脚引用的节页面与布局子节点（供sectPrChange旧属性快照与sectPr复用）
// 入参: b 目标字节缓冲区, sec 节属性对象
func docxWriteSectPrBodyNodes(b *bytes.Buffer, sec WordSection) {
	if sec.FootnoteProperties != nil {
		docxWriteNotePropsXML(b, "footnotePr", sec.FootnoteProperties)
	}
	if sec.EndnoteProperties != nil {
		docxWriteNotePropsXML(b, "endnotePr", sec.EndnoteProperties)
	}
	if sec.SectionType != "" {
		b.WriteString(`<w:type w:val="`)
		b.WriteString(sec.SectionType)
		b.WriteString(`"/>`)
	}
	if sec.PageWidth > 0 || sec.PageHeight > 0 || sec.Landscape {
		pw := sec.PageWidth
		ph := sec.PageHeight
		if pw <= 0 {
			pw = docxDefaultPageWidth
		}
		if ph <= 0 {
			ph = docxDefaultPageHeight
		}
		b.WriteString(`<w:pgSz w:w="`)
		docxWriteInt(b, docxPtToTwips(pw))
		b.WriteString(`" w:h="`)
		docxWriteInt(b, docxPtToTwips(ph))
		b.WriteByte('"')
		if sec.Landscape {
			b.WriteString(` w:orient="landscape"`)
		}
		b.WriteString(`/>`)
	}
	if sec.MarginTop != 0 || sec.MarginBottom != 0 || sec.MarginLeft != 0 || sec.MarginRight != 0 || sec.HeaderDist != 0 || sec.FooterDist != 0 || sec.Gutter != 0 {
		b.WriteString(`<w:pgMar w:top="`)
		docxWriteInt(b, docxPtToTwips(sec.MarginTop))
		b.WriteString(`" w:right="`)
		docxWriteInt(b, docxPtToTwips(sec.MarginRight))
		b.WriteString(`" w:bottom="`)
		docxWriteInt(b, docxPtToTwips(sec.MarginBottom))
		b.WriteString(`" w:left="`)
		docxWriteInt(b, docxPtToTwips(sec.MarginLeft))
		b.WriteString(`" w:header="`)
		docxWriteInt(b, docxPtToTwips(sec.HeaderDist))
		b.WriteString(`" w:footer="`)
		docxWriteInt(b, docxPtToTwips(sec.FooterDist))
		b.WriteString(`" w:gutter="`)
		docxWriteInt(b, docxPtToTwips(sec.Gutter))
		b.WriteString(`"/>`)
	}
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
		docxWritePageBorderTag(b, "top", pgb.Borders[0], pgb.Styles[0], pgb.Art[0], pgb.ArtSize[0], pgb.Space[0])
		docxWritePageBorderTag(b, "left", pgb.Borders[3], pgb.Styles[3], pgb.Art[3], pgb.ArtSize[3], pgb.Space[3])
		docxWritePageBorderTag(b, "bottom", pgb.Borders[2], pgb.Styles[2], pgb.Art[2], pgb.ArtSize[2], pgb.Space[2])
		docxWritePageBorderTag(b, "right", pgb.Borders[1], pgb.Styles[1], pgb.Art[1], pgb.ArtSize[1], pgb.Space[1])
		b.WriteString(`</w:pgBorders>`)
	}
	if sec.LineNumbers != nil {
		ln := sec.LineNumbers
		b.WriteString(`<w:lnNumType`)
		if ln.CountBy > 0 {
			b.WriteString(` w:countBy="`)
			docxWriteInt(b, int64(ln.CountBy))
			b.WriteByte('"')
		}
		if ln.Start > 0 {
			b.WriteString(` w:start="`)
			docxWriteInt(b, int64(ln.Start))
			b.WriteByte('"')
		}
		if ln.Distance > 0 {
			b.WriteString(` w:distance="`)
			docxWriteInt(b, docxPtToTwips(ln.Distance))
			b.WriteByte('"')
		}
		if ln.Restart != "" {
			b.WriteString(` w:restart="`)
			writeXMLEscaped(b, ln.Restart)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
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
			docxWriteInt(b, int64(sec.PageNumStart))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if sec.Columns != nil && (sec.Columns.Count > 1 || len(sec.Columns.Cols) > 1) {
		cols := sec.Columns
		b.WriteString(`<w:cols`)
		if cols.Count > 1 {
			b.WriteString(` w:num="`)
			docxWriteInt(b, int64(cols.Count))
			b.WriteByte('"')
		}
		if cols.Space > 0 {
			b.WriteString(` w:space="`)
			docxWriteInt(b, docxPtToTwips(cols.Space))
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
				docxWriteInt(b, docxPtToTwips(col.Width))
				b.WriteString(`" w:space="`)
				docxWriteInt(b, docxPtToTwips(col.Space))
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:cols>`)
		} else {
			b.WriteString(`/>`)
		}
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
	if sec.RTL {
		b.WriteString(`<w:bidi/>`)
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
			docxWriteInt(b, docxPtToTwips(sec.DocGrid.LinePitch))
			b.WriteByte('"')
		}
		if sec.DocGrid.CharSpace != 0 {
			b.WriteString(` w:charSpace="`)
			docxWriteInt(b, int64(math.Round(sec.DocGrid.CharSpace*4096.0)))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
}

// docxWriteRevChangeTag 写出ECMA-376格式或结构属性修订变更标签及其变更前旧属性快照（覆盖rPrChange/pPrChange/tblPrChange/trPrChange/tcPrChange/sectPrChange）
// 入参: b 目标字节缓冲区, tag 变更元素本地名, innerTag 内层属性元素本地名, rev 修订元数据指针
func docxWriteRevChangeTag(b *bytes.Buffer, tag, innerTag string, rev *WordRevision) {
	if rev == nil {
		return
	}
	id := rev.ID
	if id <= 0 {
		id = 1
	}
	b.WriteString(`<w:`)
	b.WriteString(tag)
	b.WriteString(` w:id="`)
	docxWriteInt(b, int64(id))
	b.WriteByte('"')
	if rev.Author != "" {
		b.WriteString(` w:author="`)
		writeXMLEscaped(b, rev.Author)
		b.WriteByte('"')
	}
	if rev.Date != "" {
		b.WriteString(` w:date="`)
		writeXMLEscaped(b, rev.Date)
		b.WriteByte('"')
	}
	b.WriteByte('>')
	var inner bytes.Buffer
	switch strings.ToLower(tag) {
	case "rprchange":
		if rev.PrevRun != nil {
			cp := *rev.PrevRun
			cp.FormatRevision = nil
			cp.Revision = nil
			docxWriteRPr(&inner, cp)
		}
	case "pprchange":
		if rev.PrevParagraph != nil {
			cp := *rev.PrevParagraph
			cp.Revision = nil
			if cp.Align != "" {
				cp.ExplicitAlign = true
			}
			var ppr bytes.Buffer
			if cp.StyleID != "" {
				ppr.WriteString(`<w:pStyle w:val="`)
				writeXMLEscaped(&ppr, cp.StyleID)
				ppr.WriteString(`"/>`)
			}
			docxWritePPrBody(&ppr, &cp, false, cp.ListID, cp.ListLevel)
			if ppr.Len() > 0 {
				inner.WriteString(`<w:pPr>`)
				inner.Write(ppr.Bytes())
				inner.WriteString(`</w:pPr>`)
			}
		}
	case "tblprchange":
		if rev.PrevTable != nil {
			cp := *rev.PrevTable
			cp.Revision = nil
			var tpr bytes.Buffer
			if cp.StyleID != "" {
				tpr.WriteString(`<w:tblStyle w:val="`)
				writeXMLEscaped(&tpr, cp.StyleID)
				tpr.WriteString(`"/>`)
			}
			var body bytes.Buffer
			docxWriteStyleTblPr(&body, &cp)
			raw := body.String()
			if strings.HasPrefix(raw, "<w:tblPr>") && strings.HasSuffix(raw, "</w:tblPr>") {
				tpr.WriteString(raw[len("<w:tblPr>") : len(raw)-len("</w:tblPr>")])
			}
			if tpr.Len() > 0 {
				inner.WriteString(`<w:tblPr>`)
				inner.Write(tpr.Bytes())
				inner.WriteString(`</w:tblPr>`)
			}
		}
	case "trprchange":
		if rev.PrevRow != nil {
			pr := rev.PrevRow
			var trp bytes.Buffer
			if pr.GridBefore > 0 {
				trp.WriteString(`<w:gridBefore w:val="`)
				docxWriteInt(&trp, int64(pr.GridBefore))
				trp.WriteString(`"/>`)
			}
			if pr.GridAfter > 0 {
				trp.WriteString(`<w:gridAfter w:val="`)
				docxWriteInt(&trp, int64(pr.GridAfter))
				trp.WriteString(`"/>`)
			}
			if pr.CantSplit {
				trp.WriteString(`<w:cantSplit/>`)
			}
			if pr.Height > 0 {
				rule := "atLeast"
				if pr.ExactHeight {
					rule = "exact"
				}
				trp.WriteString(`<w:trHeight w:val="`)
				docxWriteInt(&trp, docxPtToTwips(pr.Height))
				trp.WriteString(`" w:hRule="`)
				trp.WriteString(rule)
				trp.WriteString(`"/>`)
			}
			if pr.IsHeader {
				trp.WriteString(`<w:tblHeader/>`)
			}
			if trp.Len() > 0 {
				inner.WriteString(`<w:trPr>`)
				inner.Write(trp.Bytes())
				inner.WriteString(`</w:trPr>`)
			}
		}
	case "tcprchange":
		if rev.PrevCell != nil {
			cp := *rev.PrevCell
			cp.Revision = nil
			var tcp bytes.Buffer
			if cp.WidthPct > 0 {
				tcp.WriteString(`<w:tcW w:w="`)
				docxWriteInt(&tcp, int64(math.Round(cp.WidthPct*5000.0)))
				tcp.WriteString(`" w:type="pct"/>`)
			} else if cp.Width > 0 {
				tcp.WriteString(`<w:tcW w:w="`)
				docxWriteInt(&tcp, docxPtToTwips(cp.Width))
				tcp.WriteString(`" w:type="dxa"/>`)
			}
			var body bytes.Buffer
			docxWriteStyleTcPr(&body, &cp)
			raw := body.String()
			if strings.HasPrefix(raw, "<w:tcPr>") && strings.HasSuffix(raw, "</w:tcPr>") {
				tcp.WriteString(raw[len("<w:tcPr>") : len(raw)-len("</w:tcPr>")])
			}
			if tcp.Len() > 0 {
				inner.WriteString(`<w:tcPr>`)
				inner.Write(tcp.Bytes())
				inner.WriteString(`</w:tcPr>`)
			}
		}
	case "sectprchange":
		if rev.PrevSection != nil {
			cp := *rev.PrevSection
			cp.Revision = nil
			var sp bytes.Buffer
			docxWriteSectPrBodyNodes(&sp, cp)
			if sp.Len() > 0 {
				inner.WriteString(`<w:sectPr>`)
				inner.Write(sp.Bytes())
				inner.WriteString(`</w:sectPr>`)
			}
		}
	}
	if inner.Len() > 0 {
		b.Write(inner.Bytes())
	} else {
		b.WriteString(`<w:`)
		b.WriteString(innerTag)
		b.WriteString(`/>`)
	}
	b.WriteString(`</w:`)
	b.WriteString(tag)
	b.WriteByte('>')
}

// docxHasValidEmbeddedFonts 判断文档是否包含至少一条有效的内嵌字体资源
// 入参: d 文档对象指针
// 返回: bool 是否存在有效内嵌字体
func docxHasValidEmbeddedFonts(d *WordDocument) bool {
	if d == nil {
		return false
	}
	for _, ef := range d.EmbeddedFonts {
		if strings.TrimSpace(ef.Family) != "" && len(ef.Data) > 0 {
			return true
		}
	}
	return false
}

// docxIsPlainSFNT 检测字节切片头部是否为明文TrueType/OpenType/SFNT字体签名
// 入参: data 待检测字体字节切片
// 返回: bool 是否为明文SFNT字体
func docxIsPlainSFNT(data []byte) bool {
	if len(data) < 4 {
		return false
	}
	if data[0] == 0x00 && data[1] == 0x01 && data[2] == 0x00 && data[3] == 0x00 {
		return true
	}
	tag := string(data[:4])
	return tag == "OTTO" || tag == "true"
}

// docxNormalizeODTTFGUID 规范化ODTTF字体GUID为标准大写带大括号格式，若未提供则基于种子确定性生成RFC4122 GUID
// 入参: raw 原始GUID文本, seed 确定性派生种子字节
// 返回: string 规范化后的GUID字符串, [16]byte 16字节密钥数组, bool 是否成功
func docxNormalizeODTTFGUID(raw string, seed []byte) (string, [16]byte, bool) {
	var key [16]byte
	clean := strings.TrimSpace(raw)
	if len(clean) >= 2 && clean[0] == '{' && clean[len(clean)-1] == '}' {
		clean = clean[1 : len(clean)-1]
	}
	clean = strings.ReplaceAll(clean, "-", "")
	if len(clean) == 32 {
		if _, err := hex.Decode(key[:], []byte(clean)); err == nil {
			up := strings.ToUpper(clean)
			formatted := "{" + up[0:8] + "-" + up[8:12] + "-" + up[12:16] + "-" + up[16:20] + "-" + up[20:32] + "}"
			return formatted, key, true
		}
	}
	sum := sha256.Sum256(seed)
	copy(key[:], sum[:16])
	key[6] = (key[6] & 0x0F) | 0x40
	key[8] = (key[8] & 0x3F) | 0x80
	up := strings.ToUpper(hex.EncodeToString(key[:]))
	formatted := "{" + up[0:8] + "-" + up[8:12] + "-" + up[12:16] + "-" + up[16:20] + "-" + up[20:32] + "}"
	return formatted, key, true
}

// docxObfuscateODTTF 按ECMA-376 Part 2第14.2.1节将明文SFNT字体前32字节与16字节GUID逆序异或生成标准ODTTF字节
// 入参: data 明文SFNT字体字节切片, guid 可选GUID字符串（为空时确定性生成）
// 返回: []byte 混淆后ODTTF字节切片, string 规范化GUID字符串, bool 是否完成混淆
func docxObfuscateODTTF(data []byte, guid string) ([]byte, string, bool) {
	if len(data) < 32 {
		return data, strings.TrimSpace(guid), false
	}
	formatted, _, ok := docxNormalizeODTTFGUID(guid, data)
	if !ok {
		return data, strings.TrimSpace(guid), false
	}
	out, err := basefont.ObfuscateODTTF(data, formatted)
	if err != nil {
		return data, strings.TrimSpace(guid), false
	}
	return out, formatted, true
}

// ooxmlCollectXMLTextRunes 从指定XML字节中收集全部<t>/<v>文本节点字符加入用字集合
// 入参: raw XML原始字节, used 已用字符集合
func ooxmlCollectXMLTextRunes(raw []byte, used map[rune]bool) {
	if len(raw) == 0 {
		return
	}
	sc := newXMLScanner(raw)
	inText := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart:
			if sc.isLocal("t") || sc.isLocal("v") {
				inText++
			}
		case xmlEnd:
			if (sc.isLocal("t") || sc.isLocal("v")) && inText > 0 {
				inText--
			}
		case xmlText:
			if inText > 0 {
				for _, ch := range sc.textValue() {
					used[ch] = true
				}
			}
		}
	}
}

// ooxmlCollectChartRunes 收集图表标题、坐标轴标题、系列名称、分类标签及透传XML中的全部用字集合
// 入参: ch 图表模型指针, used 已用字符集合
func ooxmlCollectChartRunes(ch *Chart, used map[rune]bool) {
	if ch == nil {
		return
	}
	addStr := func(s string) {
		for _, r := range s {
			used[r] = true
		}
	}
	addStr(ch.Title)
	addStr(ch.CategoryAxis.Title)
	addStr(ch.ValueAxis.Title)
	if ch.SecondaryValueAxis != nil {
		addStr(ch.SecondaryValueAxis.Title)
	}
	for _, ser := range ch.Series {
		addStr(ser.Name)
		for _, cat := range ser.Categories {
			addStr(cat)
		}
		for _, lvl := range ser.CategoryLevels {
			for _, cat := range lvl {
				addStr(cat)
			}
		}
	}
	if len(ch.RawXML) > 0 {
		ooxmlCollectXMLTextRunes(ch.RawXML, used)
	}
}

// ooxmlCollectSmartArtRunes 收集SmartArt资源包中DataXML或DrawingXML的全部文本字符
// 入参: parts SmartArt自包含资源包指针, used 已用字符集合
func ooxmlCollectSmartArtRunes(parts *SmartArtParts, used map[rune]bool) {
	if parts == nil {
		return
	}
	if len(parts.DataXML) > 0 {
		ooxmlCollectXMLTextRunes(parts.DataXML, used)
	} else if len(parts.DrawingXML) > 0 {
		ooxmlCollectXMLTextRunes(parts.DrawingXML, used)
	}
}

// docxCollectRunesFromBlocks 递归收集块切片中全部段落、表格、SDT、Ruby、Math、VML、SmartArt、Chart、形状与列表标签用字集合
// 入参: blocks 文档块切片, used 已用字符集合
func docxCollectRunesFromBlocks(blocks []WordBlock, used map[rune]bool) {
	addStr := func(s string) {
		for _, ch := range s {
			used[ch] = true
		}
	}
	var collectRuns func(runs []WordRun)
	var collectShape func(sh *WordShape)
	collectShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		docxCollectRunesFromBlocks(sh.Blocks, used)
		for i := range sh.Paragraphs {
			addStr(sh.Paragraphs[i].ListLabel)
			if sh.Paragraphs[i].MathPara != nil {
				addStr(sh.Paragraphs[i].MathPara.PlainText)
			}
			collectRuns(sh.Paragraphs[i].Runs)
		}
		for _, ch := range sh.Children {
			collectShape(ch)
		}
	}
	collectRuns = func(runs []WordRun) {
		for i := range runs {
			r := &runs[i]
			addStr(r.Text)
			if r.SDT != nil {
				collectRuns(r.SDT.Runs)
			}
			if r.Ruby != nil {
				collectRuns(r.Ruby.Base)
				collectRuns(r.Ruby.RT)
			}
			if r.Math != nil {
				addStr(r.Math.PlainText)
			}
			if r.Shape != nil {
				collectShape(r.Shape)
			}
			if r.VML != nil {
				for _, tb := range r.VML.textBoxes {
					docxCollectRunesFromBlocks(tb, used)
				}
				if len(r.VML.RawXML) > 0 {
					ooxmlCollectXMLTextRunes(r.VML.RawXML, used)
				}
			}
			if r.SmartArt != nil {
				if r.SmartArt.Parts != nil {
					ooxmlCollectSmartArtRunes(r.SmartArt.Parts, used)
				} else if r.SmartArt.pkg != nil && r.SmartArt.dataRID != "" {
					srcPart := r.SmartArt.sourcePart
					if srcPart == "" {
						srcPart = "word/document.xml"
					}
					if tgt, ok := r.SmartArt.pkg.resolveRel(srcPart, r.SmartArt.dataRID); ok && tgt != "" {
						if raw, err := r.SmartArt.pkg.readPart(tgt); err == nil {
							ooxmlCollectXMLTextRunes(raw, used)
						}
					}
				}
			}
			if r.Chart != nil && r.Chart.Chart != nil {
				ooxmlCollectChartRunes(r.Chart.Chart, used)
			}
			if len(r.IfTrueRuns) > 0 {
				collectRuns(r.IfTrueRuns)
			}
			if len(r.IfFalseRuns) > 0 {
				collectRuns(r.IfFalseRuns)
			}
		}
	}
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			p := blocks[i].Paragraph
			addStr(p.ListLabel)
			if p.MathPara != nil {
				addStr(p.MathPara.PlainText)
			}
			collectRuns(p.Runs)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					docxCollectRunesFromBlocks(blocks[i].Table.Rows[ri].Cells[ci].Blocks, used)
				}
			}
		}
		if blocks[i].SDT != nil {
			docxCollectRunesFromBlocks(blocks[i].SDT.Blocks, used)
		}
	}
}

// docxCollectDocumentRunes 收集整份Word文档正文、页眉页脚、脚注、尾注与批注中的全部用字集合
// 入参: d Word文档对象
// 返回: map[rune]bool 文档用字集合
func docxCollectDocumentRunes(d *WordDocument) map[rune]bool {
	used := make(map[rune]bool, 128)
	if d == nil {
		return used
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		docxCollectRunesFromBlocks(sec.Blocks, used)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil {
				docxCollectRunesFromBlocks(hf.Blocks, used)
			}
		}
	}
	for i := range d.Footnotes {
		docxCollectRunesFromBlocks(d.Footnotes[i].Blocks, used)
	}
	for i := range d.Endnotes {
		docxCollectRunesFromBlocks(d.Endnotes[i].Blocks, used)
	}
	for i := range d.Comments {
		docxCollectRunesFromBlocks(d.Comments[i].Blocks, used)
	}
	return used
}

// docxExtractSFNTFontMeta 从明文SFNT字体解析fontTable所需的panose1、charset、family、pitch与sig元信息（不可解析时提供标准默认值）
// 入参: data 字体原始字节切片
// 返回: string panose1十六进制, string charset十六进制, string family族类, string pitch字距类型, [6]string sig六段十六进制
func docxExtractSFNTFontMeta(data []byte) (string, string, string, string, [6]string) {
	panose := "020B0604020202020204"
	charset := "00"
	family := "swiss"
	pitch := "variable"
	sig := [6]string{"E0002EFF", "C000785B", "00000009", "00000000", "000001FF", "00000000"}
	if !docxIsPlainSFNT(data) || len(data) < 12 {
		return panose, charset, family, pitch, sig
	}
	readU16 := func(off int) uint16 {
		return uint16(data[off])<<8 | uint16(data[off+1])
	}
	readU32 := func(off int) uint32 {
		return uint32(data[off])<<24 | uint32(data[off+1])<<16 | uint32(data[off+2])<<8 | uint32(data[off+3])
	}
	numTables := int(readU16(4))
	if 12+uint64(numTables)*16 > uint64(len(data)) {
		return panose, charset, family, pitch, sig
	}
	var os2Off, os2Len, postOff, postLen int
	for i := 0; i < numTables; i++ {
		rec := 12 + i*16
		tag := string(data[rec : rec+4])
		offU := uint64(readU32(rec + 8))
		lnU := uint64(readU32(rec + 12))
		if offU == 0 || lnU == 0 || offU > uint64(len(data)) || lnU > uint64(len(data))-offU {
			continue
		}
		if tag == "OS/2" {
			os2Off, os2Len = int(offU), int(lnU)
		} else if tag == "post" {
			postOff, postLen = int(offU), int(lnU)
		}
	}
	if os2Off > 0 && os2Len >= 58 {
		panBytes := data[os2Off+32 : os2Off+42]
		panose = strings.ToUpper(hex.EncodeToString(panBytes))
		switch panBytes[0] {
		case 2:
			if panBytes[1] >= 11 && panBytes[1] <= 15 {
				family = "swiss"
			} else {
				family = "roman"
			}
		case 3:
			family = "script"
		case 4:
			family = "decorative"
		case 5:
			family = "modern"
		default:
			family = "auto"
		}
		if panBytes[3] == 9 {
			pitch = "fixed"
		}
		usb0 := readU32(os2Off + 42)
		usb1 := readU32(os2Off + 46)
		usb2 := readU32(os2Off + 50)
		usb3 := readU32(os2Off + 54)
		var csb0, csb1 uint32
		if os2Len >= 86 {
			csb0 = readU32(os2Off + 78)
			csb1 = readU32(os2Off + 82)
		}
		sig = [6]string{
			fmt.Sprintf("%08X", usb0),
			fmt.Sprintf("%08X", usb1),
			fmt.Sprintf("%08X", usb2),
			fmt.Sprintf("%08X", usb3),
			fmt.Sprintf("%08X", csb0),
			fmt.Sprintf("%08X", csb1),
		}
		if csb0&(1<<18) != 0 {
			charset = "86"
		} else if csb0&(1<<17) != 0 {
			charset = "80"
		} else if csb0&(1<<20) != 0 {
			charset = "88"
		} else if csb0&(1<<19) != 0 {
			charset = "81"
		}
	}
	if postOff > 0 && postLen >= 16 {
		if readU32(postOff+12) != 0 {
			pitch = "fixed"
		}
	}
	return panose, charset, family, pitch, sig
}

// docxHasSubsetEmbeddedFonts 判断文档是否包含至少一个显式启用子集裁剪的有效内嵌字体
// 入参: d Word文档对象
// 返回: bool 是否至少存在一个Subset为true的有效内嵌字体
func docxHasSubsetEmbeddedFonts(d *WordDocument) bool {
	if d == nil {
		return false
	}
	for _, ef := range d.EmbeddedFonts {
		if strings.TrimSpace(ef.Family) != "" && len(ef.Data) > 0 && ef.Subset {
			return true
		}
	}
	return false
}

// docxWritePageBorderTag 序列化页面四周边框元素并支持艺术型装饰边框与艺术尺寸属性
// 入参: b 目标字节缓冲区, tag 边框元素本地名, st 描边样式指针, style 常规边框线型名, art 艺术边框名称, artSizePt 艺术边框尺寸pt, spacePt 边框间距pt
func docxWritePageBorderTag(b *bytes.Buffer, tag string, st *SceneStroke, style, art string, artSizePt, spacePt float64) {
	if strings.TrimSpace(art) != "" {
		szPt := artSizePt
		if szPt <= 0 && st != nil && st.Width > 0 {
			szPt = st.Width
		}
		if szPt <= 0 {
			szPt = 12.0
		}
		sz := int64(math.Round(szPt * 8.0))
		if sz < 8 {
			sz = 8
		}
		if sz > 248 {
			sz = 248
		}
		clr := "auto"
		if st != nil && st.Paint.Kind == ScenePaintSolid {
			clr = formatHexRGB(st.Paint.Color)
		}
		sp := int64(math.Round(math.Max(spacePt, 0)))
		b.WriteString(`<w:`)
		b.WriteString(tag)
		b.WriteString(` w:val="`)
		writeXMLEscaped(b, strings.TrimSpace(art))
		b.WriteString(`" w:sz="`)
		docxWriteInt(b, sz)
		b.WriteString(`" w:space="`)
		docxWriteInt(b, sp)
		b.WriteString(`" w:color="`)
		b.WriteString(clr)
		b.WriteString(`"/>`)
		return
	}
	docxWriteBorderTagEx(b, tag, st, style, false, spacePt)
}

// docxScanBlockSpanEnds 预扫描同级块流中每个跨段批注ID与段落书签的最终结束段落指针，确保跨段起止标签全流唯一
// 入参: blocks 同级块流切片, expandComments 展开子回复批注ID的回调函数
// 返回: map[int]*WordParagraph 批注ID至末段指针映射, map[string]*WordParagraph 书签名至末段指针映射
func docxScanBlockSpanEnds(blocks []WordBlock, expandComments func([]int) []int) (map[int]*WordParagraph, map[string]*WordParagraph) {
	cEnd := make(map[int]*WordParagraph)
	bEnd := make(map[string]*WordParagraph)
	var walk func(blks []WordBlock)
	walk = func(blks []WordBlock) {
		for i := range blks {
			blk := &blks[i]
			switch blk.Kind {
			case "paragraph":
				if blk.Paragraph == nil {
					continue
				}
				p := blk.Paragraph
				for _, cid := range expandComments(p.CommentIDs) {
					if cid >= 0 {
						cEnd[cid] = p
					}
				}
				for _, bm := range p.Bookmarks {
					if bm != "" {
						bEnd[bm] = p
					}
				}
			case "sdt":
				if blk.SDT != nil {
					walk(blk.SDT.Blocks)
				}
			}
		}
	}
	walk(blocks)
	return cEnd, bEnd
}

// docxWriteWordShd 按ECMA-376规范写出纯色或图案底纹<w:shd>元素
// 入参: b 目标字节缓冲区, shd 纯色底纹指针, paint 图案或渐变底纹画刷指针
func docxWriteWordShd(b *bytes.Buffer, shd *gfxgo.Color, paint *ScenePaint) {
	if paint != nil && paint.Kind == ScenePaintPattern {
		val := paint.Pattern
		switch strings.ToLower(val) {
		case "lthorz", "horz":
			val = "horzStripe"
		case "ltvert", "vert":
			val = "vertStripe"
		case "ltdnDiag", "ltdndag", "ltdiag", "dndag", "dndiag":
			val = "reverseDiagStripe"
		case "ltupdiag", "updiag":
			val = "diagStripe"
		case "smgrid", "lggrid", "cross":
			val = "horzCross"
		case "diagcross", "trellis":
			val = "diagCross"
		case "":
			val = "pct25"
		}
		b.WriteString(`<w:shd w:val="`)
		b.WriteString(val)
		b.WriteString(`" w:color="`)
		if paint.Color.A > 0 {
			b.WriteString(formatHexRGB(paint.Color))
		} else {
			b.WriteString("auto")
		}
		b.WriteString(`" w:fill="`)
		if paint.BgColor.A > 0 {
			b.WriteString(formatHexRGB(paint.BgColor))
		} else if shd != nil {
			b.WriteString(formatHexRGB(*shd))
		} else {
			b.WriteString("auto")
		}
		b.WriteString(`"/>`)
		return
	}
	if shd != nil {
		b.WriteString(`<w:shd w:val="clear" w:color="auto" w:fill="`)
		b.WriteString(formatHexRGB(*shd))
		b.WriteString(`"/>`)
	}
}

// docxWriteNotePropsXML 写出文档级或节级<w:footnotePr>或<w:endnotePr>注释格式配置元素
// 入参: b 目标字节缓冲区, tag 元素本地名(footnotePr或endnotePr), np 注释属性配置指针
func docxWriteNotePropsXML(b *bytes.Buffer, tag string, np *WordNoteProperties) {
	if np == nil || (np.Position == "" && np.NumberFormat == "" && np.Start <= 0 && np.Restart == "") {
		return
	}
	b.WriteString(`<w:`)
	b.WriteString(tag)
	b.WriteByte('>')
	if np.Position != "" {
		b.WriteString(`<w:pos w:val="`)
		b.WriteString(np.Position)
		b.WriteString(`"/>`)
	}
	if np.NumberFormat != "" {
		b.WriteString(`<w:numFmt w:val="`)
		b.WriteString(np.NumberFormat)
		b.WriteString(`"/>`)
	}
	if np.Start > 0 {
		b.WriteString(`<w:numStart w:val="`)
		docxWriteInt(b, int64(np.Start))
		b.WriteString(`"/>`)
	}
	if np.Restart != "" {
		b.WriteString(`<w:numRestart w:val="`)
		b.WriteString(np.Restart)
		b.WriteString(`"/>`)
	}
	b.WriteString(`</w:`)
	b.WriteString(tag)
	b.WriteByte('>')
}

// docxWriteTableLookXML 写出表格条件格式开关<w:tblLook>元素（同时兼容位掩码与布尔属性）
// 入参: b 目标字节缓冲区, lk 表格条件格式开关指针
func docxWriteTableLookXML(b *bytes.Buffer, lk *WordTableLook) {
	if lk == nil {
		return
	}
	var mask uint16
	b01 := func(v bool) string {
		if v {
			return "1"
		}
		return "0"
	}
	if lk.FirstRow {
		mask |= 0x0020
	}
	if lk.LastRow {
		mask |= 0x0040
	}
	if lk.FirstCol {
		mask |= 0x0080
	}
	if lk.LastCol {
		mask |= 0x0100
	}
	if lk.NoHBand {
		mask |= 0x0200
	}
	if lk.NoVBand {
		mask |= 0x0400
	}
	b.WriteString(`<w:tblLook w:val="`)
	b.WriteString(fmt.Sprintf("%04X", mask))
	b.WriteString(`" w:firstRow="`)
	b.WriteString(b01(lk.FirstRow))
	b.WriteString(`" w:lastRow="`)
	b.WriteString(b01(lk.LastRow))
	b.WriteString(`" w:firstColumn="`)
	b.WriteString(b01(lk.FirstCol))
	b.WriteString(`" w:lastColumn="`)
	b.WriteString(b01(lk.LastCol))
	b.WriteString(`" w:noHBand="`)
	b.WriteString(b01(lk.NoHBand))
	b.WriteString(`" w:noVBand="`)
	b.WriteString(b01(lk.NoVBand))
	b.WriteString(`"/>`)
}

// docxWriteDMLAdjustValues 按确定性键序写出DrawingML预设几何调节值列表<a:avLst>
// 入参: b 目标字节缓冲区, av 调节值名称至数值的映射
func docxWriteDMLAdjustValues(b *bytes.Buffer, av map[string]float64) {
	if len(av) == 0 {
		b.WriteString(`<a:avLst/>`)
		return
	}
	keys := make([]string, 0, len(av))
	for k := range av {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	b.WriteString(`<a:avLst>`)
	for _, k := range keys {
		b.WriteString(`<a:gd name="`)
		writeXMLEscaped(b, k)
		b.WriteString(`" fmla="val `)
		docxWriteInt(b, int64(math.Round(av[k])))
		b.WriteString(`"/>`)
	}
	b.WriteString(`</a:avLst>`)
}

// docxWriteDMLEffects 将SceneEffects序列化为DrawingML<a:effectLst>视觉效果节点
// 入参: b 目标字节缓冲区, eff 视觉效果集合指针
func docxWriteDMLEffects(b *bytes.Buffer, eff *SceneEffects) {
	if eff == nil || (eff.OuterShadow == nil && eff.InnerShadow == nil && eff.Glow == nil && eff.Reflection == nil && eff.SoftEdge == nil && eff.Blur == nil) {
		return
	}
	b.WriteString(`<a:effectLst>`)
	if eff.Blur != nil && eff.Blur.Radius > 0 {
		b.WriteString(`<a:blur rad="`)
		docxWriteInt(b, ptToEMU(eff.Blur.Radius))
		b.WriteString(`"/>`)
	}
	if eff.Glow != nil && eff.Glow.Radius > 0 {
		b.WriteString(`<a:glow rad="`)
		docxWriteInt(b, ptToEMU(eff.Glow.Radius))
		b.WriteString(`">`)
		docxWriteDMLColor(b, eff.Glow.Color)
		b.WriteString(`</a:glow>`)
	}
	if eff.InnerShadow != nil {
		s := eff.InnerShadow
		b.WriteString(`<a:innerShdw blurRad="`)
		docxWriteInt(b, ptToEMU(math.Max(s.Blur, 0)))
		b.WriteString(`" dist="`)
		docxWriteInt(b, ptToEMU(math.Max(s.Dist, 0)))
		b.WriteString(`" dir="`)
		docxWriteInt(b, int64(math.Round(s.Dir*60000.0)))
		b.WriteString(`">`)
		docxWriteDMLColor(b, s.Color)
		b.WriteString(`</a:innerShdw>`)
	}
	if eff.OuterShadow != nil {
		s := eff.OuterShadow
		b.WriteString(`<a:outerShdw blurRad="`)
		docxWriteInt(b, ptToEMU(math.Max(s.Blur, 0)))
		b.WriteString(`" dist="`)
		docxWriteInt(b, ptToEMU(math.Max(s.Dist, 0)))
		b.WriteString(`" dir="`)
		docxWriteInt(b, int64(math.Round(s.Dir*60000.0)))
		b.WriteByte('"')
		if s.ScaleX != 0 && math.Abs(s.ScaleX-1.0) > 0.005 {
			b.WriteString(` sx="`)
			docxWriteInt(b, int64(math.Round(s.ScaleX*100000.0)))
			b.WriteByte('"')
		}
		if s.ScaleY != 0 && math.Abs(s.ScaleY-1.0) > 0.005 {
			b.WriteString(` sy="`)
			docxWriteInt(b, int64(math.Round(s.ScaleY*100000.0)))
			b.WriteByte('"')
		}
		b.WriteByte('>')
		docxWriteDMLColor(b, s.Color)
		b.WriteString(`</a:outerShdw>`)
	}
	if eff.Reflection != nil {
		r := eff.Reflection
		b.WriteString(`<a:reflection blurRad="`)
		docxWriteInt(b, ptToEMU(math.Max(r.Blur, 0)))
		b.WriteString(`" stA="`)
		docxWriteInt(b, int64(math.Round(clamp01(r.StartAlpha)*100000.0)))
		b.WriteString(`" endA="`)
		docxWriteInt(b, int64(math.Round(clamp01(r.EndAlpha)*100000.0)))
		b.WriteString(`" dist="`)
		docxWriteInt(b, ptToEMU(math.Max(r.Dist, 0)))
		b.WriteString(`" dir="`)
		docxWriteInt(b, int64(math.Round(r.Dir*60000.0)))
		b.WriteString(`" fadeDir="`)
		docxWriteInt(b, int64(math.Round(r.FadeDir*60000.0)))
		b.WriteString(`" sy="-100000"/>`)
	}
	if eff.SoftEdge != nil && eff.SoftEdge.Radius > 0 {
		b.WriteString(`<a:softEdge rad="`)
		docxWriteInt(b, ptToEMU(eff.SoftEdge.Radius))
		b.WriteString(`"/>`)
	}
	b.WriteString(`</a:effectLst>`)
}

// docxWriteDMLBlipEffects 在<a:blip>内部写出灰度、亮度对比度、透明、黑白阈值、双色调、颜色替换与单色覆盖效果
// 入参: b 目标字节缓冲区, ie 图片像素效果配置指针
func docxWriteDMLBlipEffects(b *bytes.Buffer, ie *SceneImageEffects) {
	if ie == nil {
		return
	}
	if ie.Grayscale {
		b.WriteString(`<a:grayscl/>`)
	}
	if ie.Luminance != 0 || ie.Contrast != 0 {
		b.WriteString(`<a:lum`)
		if ie.Luminance != 0 {
			b.WriteString(` bright="`)
			docxWriteInt(b, int64(math.Round(ie.Luminance*100000.0)))
			b.WriteByte('"')
		}
		if ie.Contrast != 0 {
			b.WriteString(` contrast="`)
			docxWriteInt(b, int64(math.Round(ie.Contrast*100000.0)))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if ie.HasAlphaMod && ie.AlphaModFix >= 0 && ie.AlphaModFix < 0.999 {
		b.WriteString(`<a:alphaModFix amt="`)
		docxWriteInt(b, int64(math.Round(clamp01(ie.AlphaModFix)*100000.0)))
		b.WriteString(`"/>`)
	}
	if ie.HasBiLevel {
		b.WriteString(`<a:biLevel thresh="`)
		docxWriteInt(b, int64(math.Round(clamp01(ie.BiLevel)*100000.0)))
		b.WriteString(`"/>`)
	}
	if ie.HasDuotone {
		b.WriteString(`<a:duotone>`)
		docxWriteDMLColor(b, ie.Duotone[0])
		docxWriteDMLColor(b, ie.Duotone[1])
		b.WriteString(`</a:duotone>`)
	}
	if ie.ColorFrom != nil && ie.ColorTo != nil {
		b.WriteString(`<a:clrChange><a:clrFrom>`)
		docxWriteDMLColor(b, *ie.ColorFrom)
		b.WriteString(`</a:clrFrom><a:clrTo>`)
		docxWriteDMLColor(b, *ie.ColorTo)
		b.WriteString(`</a:clrTo></a:clrChange>`)
	}
	if ie.ColorReplace != nil {
		b.WriteString(`<a:clrRepl>`)
		docxWriteDMLColor(b, *ie.ColorReplace)
		b.WriteString(`</a:clrRepl>`)
	}
}

// docxWriteDMLCustomGeom 将gfxgo.Path及可选CustomTextRect序列化为DrawingML<a:custGeom>节点
// 入参: b 目标字节缓冲区, path 自定义矢量路径指针, textRect 可选内嵌文本矩形指针, w 形状宽度pt, h 形状高度pt
func docxWriteDMLCustomGeom(b *bytes.Buffer, path *gfxgo.Path, textRect *gfxgo.Rect, w, h float64) {
	pw := max(ptToEMU(w), 1)
	ph := max(ptToEMU(h), 1)
	b.WriteString(`<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/>`)
	if textRect != nil && !textRect.Empty() {
		b.WriteString(`<a:rect l="`)
		docxWriteInt(b, ptToEMU(textRect.Min.X))
		b.WriteString(`" t="`)
		docxWriteInt(b, ptToEMU(textRect.Min.Y))
		b.WriteString(`" r="`)
		docxWriteInt(b, ptToEMU(textRect.Max.X))
		b.WriteString(`" b="`)
		docxWriteInt(b, ptToEMU(textRect.Max.Y))
		b.WriteString(`"/>`)
	} else {
		b.WriteString(`<a:rect l="l" t="t" r="r" b="b"/>`)
	}
	b.WriteString(`<a:pathLst><a:path w="`)
	docxWriteInt(b, pw)
	b.WriteString(`" h="`)
	docxWriteInt(b, ph)
	b.WriteString(`">`)
	curves := path.ToCurves(0.25)
	for seg := range curves.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			b.WriteString(`<a:moveTo><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P0.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P0.Y))
			b.WriteString(`"/></a:moveTo>`)
		case gfxgo.VerbLine:
			b.WriteString(`<a:lnTo><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P0.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P0.Y))
			b.WriteString(`"/></a:lnTo>`)
		case gfxgo.VerbQuad:
			b.WriteString(`<a:quadBezTo><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P0.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P0.Y))
			b.WriteString(`"/><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P1.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P1.Y))
			b.WriteString(`"/></a:quadBezTo>`)
		case gfxgo.VerbCubic:
			b.WriteString(`<a:cubicBezTo><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P0.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P0.Y))
			b.WriteString(`"/><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P1.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P1.Y))
			b.WriteString(`"/><a:pt x="`)
			docxWriteInt(b, ptToEMU(seg.P2.X))
			b.WriteString(`" y="`)
			docxWriteInt(b, ptToEMU(seg.P2.Y))
			b.WriteString(`"/></a:cubicBezTo>`)
		case gfxgo.VerbClose:
			b.WriteString(`<a:close/>`)
		}
	}
	b.WriteString(`</a:path></a:pathLst></a:custGeom>`)
}

// docxWriteW14Color 写出Word 2010+扩展<w14:srgbClr>颜色与可选透明度节点
// 入参: b 目标字节缓冲区, c 颜色值
func docxWriteW14Color(b *bytes.Buffer, c gfxgo.Color) {
	b.WriteString(`<w14:srgbClr val="`)
	b.WriteString(formatHexRGB(c))
	b.WriteString(`">`)
	if c.A > 0 && c.A < 0.999 {
		b.WriteString(`<w14:alpha val="`)
		docxWriteInt(b, int64(math.Round(clamp01(float64(c.A))*100000.0)))
		b.WriteString(`"/>`)
	}
	b.WriteString(`</w14:srgbClr>`)
}

// docxWriteW14TextProps 在<w:rPr>内写出Word 2010+文字轮廓、高级渐变/纯色填充与阴影/发光/倒影特效
// 入参: b 目标字节缓冲区, fill 文字高级填充指针, stroke 文字描边轮廓指针, eff 文字视觉特效指针
func docxWriteW14TextProps(b *bytes.Buffer, fill *ScenePaint, stroke *SceneStroke, eff *SceneEffects) {
	if stroke != nil && stroke.Width > 0 && stroke.Paint.Kind != ScenePaintNone {
		b.WriteString(`<w14:textOutline w14:w="`)
		docxWriteInt(b, ptToEMU(stroke.Width))
		b.WriteString(`">`)
		if stroke.Paint.Kind == ScenePaintSolid {
			b.WriteString(`<w14:solidFill>`)
			docxWriteW14Color(b, stroke.Paint.Color)
			b.WriteString(`</w14:solidFill>`)
		}
		b.WriteString(`</w14:textOutline>`)
	}
	if fill != nil {
		switch fill.Kind {
		case ScenePaintSolid:
			b.WriteString(`<w14:textFill><w14:solidFill>`)
			docxWriteW14Color(b, fill.Color)
			b.WriteString(`</w14:solidFill></w14:textFill>`)
		case ScenePaintLinear:
			b.WriteString(`<w14:textFill><w14:gradFill><w14:gsLst>`)
			for _, st := range fill.Stops {
				b.WriteString(`<w14:gs w14:pos="`)
				docxWriteInt(b, int64(math.Round(clamp01(st.Offset)*100000.0)))
				b.WriteString(`">`)
				docxWriteW14Color(b, st.Color)
				b.WriteString(`</w14:gs>`)
			}
			ang := math.Atan2(fill.End.Y-fill.Start.Y, fill.End.X-fill.Start.X) * 180.0 / math.Pi
			if ang < 0 {
				ang += 360.0
			}
			b.WriteString(`</w14:gsLst><w14:lin w14:ang="`)
			docxWriteInt(b, int64(math.Round(ang*60000.0)))
			b.WriteString(`" w14:scaled="1"/></w14:gradFill></w14:textFill>`)
		case ScenePaintNone:
			b.WriteString(`<w14:textFill><w14:noFill/></w14:textFill>`)
		}
	}
	if eff != nil {
		if eff.OuterShadow != nil {
			s := eff.OuterShadow
			b.WriteString(`<w14:shadow w14:blurRad="`)
			docxWriteInt(b, ptToEMU(math.Max(s.Blur, 0)))
			b.WriteString(`" w14:dist="`)
			docxWriteInt(b, ptToEMU(math.Max(s.Dist, 0)))
			b.WriteString(`" w14:dir="`)
			docxWriteInt(b, int64(math.Round(s.Dir*60000.0)))
			b.WriteString(`">`)
			docxWriteW14Color(b, s.Color)
			b.WriteString(`</w14:shadow>`)
		}
		if eff.Reflection != nil {
			r := eff.Reflection
			b.WriteString(`<w14:reflection w14:blurRad="`)
			docxWriteInt(b, ptToEMU(math.Max(r.Blur, 0)))
			b.WriteString(`" w14:stA="`)
			docxWriteInt(b, int64(math.Round(clamp01(r.StartAlpha)*100000.0)))
			b.WriteString(`" w14:endA="`)
			docxWriteInt(b, int64(math.Round(clamp01(r.EndAlpha)*100000.0)))
			b.WriteString(`" w14:dist="`)
			docxWriteInt(b, ptToEMU(math.Max(r.Dist, 0)))
			b.WriteString(`" w14:dir="`)
			docxWriteInt(b, int64(math.Round(r.Dir*60000.0)))
			b.WriteString(`" w14:fadeDir="`)
			docxWriteInt(b, int64(math.Round(r.FadeDir*60000.0)))
			b.WriteString(`" w14:sy="-100000"/>`)
		}
		if eff.Glow != nil && eff.Glow.Radius > 0 {
			b.WriteString(`<w14:glow w14:rad="`)
			docxWriteInt(b, ptToEMU(eff.Glow.Radius))
			b.WriteString(`">`)
			docxWriteW14Color(b, eff.Glow.Color)
			b.WriteString(`</w14:glow>`)
		}
	}
}

// docxWriteW14OpenType 将OpenType高级排版特性序列化为w14:*命名空间子元素
// 入参: b 目标字节缓冲区, ot OpenType特性配置指针
func docxWriteW14OpenType(b *bytes.Buffer, ot *OpenTypeFeatures) {
	if ot == nil {
		return
	}
	if ot.Ligatures != "" {
		b.WriteString(`<w14:ligatures w14:val="`)
		writeXMLEscaped(b, ot.Ligatures)
		b.WriteString(`"/>`)
	}
	if ot.NumForm != "" {
		b.WriteString(`<w14:numForm w14:val="`)
		writeXMLEscaped(b, ot.NumForm)
		b.WriteString(`"/>`)
	}
	if ot.NumSpacing != "" {
		b.WriteString(`<w14:numSpacing w14:val="`)
		writeXMLEscaped(b, ot.NumSpacing)
		b.WriteString(`"/>`)
	}
	if ot.StylisticSetMask != 0 {
		b.WriteString(`<w14:stylisticSets>`)
		for i := 0; i < 20; i++ {
			if (ot.StylisticSetMask & (1 << uint(i))) != 0 {
				b.WriteString(`<w14:styleSet w14:id="`)
				docxWriteInt(b, int64(i+1))
				b.WriteString(`" w14:val="1"/>`)
			}
		}
		b.WriteString(`</w14:stylisticSets>`)
	}
	if ot.ContextualAlts != nil {
		if *ot.ContextualAlts {
			b.WriteString(`<w14:cntxtAlts w14:val="1"/>`)
		} else {
			b.WriteString(`<w14:cntxtAlts w14:val="0"/>`)
		}
	}
}

// docxWritePPrBody 按ECMA-376 CT_PPr严格XSD顺序序列化段落属性主体子元素（供样式表与正文段落共用）
// 入参: ppr 目标字节缓冲区, p 段落属性指针, includeStyleID 是否写出pStyle, numID 列表编号ID, ilvl 列表层级
func docxWritePPrBody(ppr *bytes.Buffer, p *WordParagraph, includeStyleID bool, numID, ilvl int) {
	if p == nil {
		return
	}
	if includeStyleID && p.StyleID != "" {
		ppr.WriteString(`<w:pStyle w:val="`)
		writeXMLEscaped(ppr, p.StyleID)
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
		docxWriteInt(ppr, int64(max(p.DropCap.Lines, 1)))
		ppr.WriteByte('"')
		if p.DropCap.HSpace > 0 {
			ppr.WriteString(` w:hSpace="`)
			docxWriteInt(ppr, docxPtToTwips(p.DropCap.HSpace))
			ppr.WriteByte('"')
		}
		ppr.WriteString(`/>`)
	} else if p.Frame != nil {
		fr := p.Frame
		ppr.WriteString(`<w:framePr`)
		if fr.Width > 0 {
			ppr.WriteString(` w:w="`)
			docxWriteInt(ppr, docxPtToTwips(fr.Width))
			ppr.WriteByte('"')
		}
		if fr.Height > 0 {
			ppr.WriteString(` w:h="`)
			docxWriteInt(ppr, docxPtToTwips(fr.Height))
			ppr.WriteByte('"')
		}
		if fr.HeightRule != "" {
			ppr.WriteString(` w:hRule="`)
			writeXMLEscaped(ppr, fr.HeightRule)
			ppr.WriteByte('"')
		}
		if fr.HSpace > 0 {
			ppr.WriteString(` w:hSpace="`)
			docxWriteInt(ppr, docxPtToTwips(fr.HSpace))
			ppr.WriteByte('"')
		}
		if fr.VSpace > 0 {
			ppr.WriteString(` w:vSpace="`)
			docxWriteInt(ppr, docxPtToTwips(fr.VSpace))
			ppr.WriteByte('"')
		}
		if fr.Wrap != "" {
			ppr.WriteString(` w:wrap="`)
			writeXMLEscaped(ppr, fr.Wrap)
			ppr.WriteByte('"')
		}
		if fr.HAnchor != "" {
			ppr.WriteString(` w:hAnchor="`)
			writeXMLEscaped(ppr, fr.HAnchor)
			ppr.WriteByte('"')
		}
		if fr.VAnchor != "" {
			ppr.WriteString(` w:vAnchor="`)
			writeXMLEscaped(ppr, fr.VAnchor)
			ppr.WriteByte('"')
		}
		if fr.HasX {
			ppr.WriteString(` w:x="`)
			docxWriteInt(ppr, docxPtToTwips(fr.X))
			ppr.WriteByte('"')
		}
		if fr.AlignX != "" {
			ppr.WriteString(` w:xAlign="`)
			writeXMLEscaped(ppr, fr.AlignX)
			ppr.WriteByte('"')
		}
		if fr.HasY {
			ppr.WriteString(` w:y="`)
			docxWriteInt(ppr, docxPtToTwips(fr.Y))
			ppr.WriteByte('"')
		}
		if fr.AlignY != "" {
			ppr.WriteString(` w:yAlign="`)
			writeXMLEscaped(ppr, fr.AlignY)
			ppr.WriteByte('"')
		}
		if fr.LockAnchor {
			ppr.WriteString(` w:anchorLock="1"`)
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
	if numID > 0 {
		ppr.WriteString(`<w:numPr><w:ilvl w:val="`)
		docxWriteInt(ppr, int64(max(0, min(ilvl, 8))))
		ppr.WriteString(`"/><w:numId w:val="`)
		docxWriteInt(ppr, int64(numID))
		ppr.WriteString(`"/></w:numPr>`)
	}
	if p.SuppressLineNumbers {
		ppr.WriteString(`<w:suppressLineNumbers/>`)
	}
	hasAnyBdr := p.BorderBetween != nil
	for i := 0; i < 4; i++ {
		if p.Borders[i] != nil || p.ExplicitBorders[i] {
			hasAnyBdr = true
			break
		}
	}
	if hasAnyBdr {
		ppr.WriteString(`<w:pBdr>`)
		docxWriteBorderTagEx(ppr, "top", p.Borders[0], p.BorderStyles[0], p.ExplicitBorders[0], p.BorderSpace[0])
		docxWriteBorderTagEx(ppr, "left", p.Borders[3], p.BorderStyles[3], p.ExplicitBorders[3], p.BorderSpace[3])
		docxWriteBorderTagEx(ppr, "bottom", p.Borders[2], p.BorderStyles[2], p.ExplicitBorders[2], p.BorderSpace[2])
		docxWriteBorderTagEx(ppr, "right", p.Borders[1], p.BorderStyles[1], p.ExplicitBorders[1], p.BorderSpace[1])
		if p.BorderBetween != nil {
			docxWriteBorderTagEx(ppr, "between", p.BorderBetween, p.BorderBetweenStyle, false, p.BorderBetweenSpace)
		}
		ppr.WriteString(`</w:pBdr>`)
	}
	docxWriteWordShd(ppr, p.Shading, p.ShadingPaint)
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
			docxWriteInt(ppr, docxPtToTwips(ts.Pos))
			ppr.WriteString(`"/>`)
		}
		ppr.WriteString(`</w:tabs>`)
	}
	if p.SuppressAutoHyphens {
		ppr.WriteString(`<w:suppressAutoHyphens/>`)
	}
	if p.Kinsoku != nil {
		if *p.Kinsoku {
			ppr.WriteString(`<w:kinsoku w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:kinsoku w:val="0"/>`)
		}
	}
	if p.WordWrap != nil {
		if *p.WordWrap {
			ppr.WriteString(`<w:wordWrap w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:wordWrap w:val="0"/>`)
		}
	}
	if p.HangingPunct != nil {
		if *p.HangingPunct {
			ppr.WriteString(`<w:overflowPunct w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:overflowPunct w:val="0"/>`)
		}
	}
	if p.TopLinePunct != nil {
		if *p.TopLinePunct {
			ppr.WriteString(`<w:topLinePunct w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:topLinePunct w:val="0"/>`)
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
	if p.AdjustRightIndent != nil {
		if *p.AdjustRightIndent {
			ppr.WriteString(`<w:adjustRightInd w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:adjustRightInd w:val="0"/>`)
		}
	}
	if p.SnapToGrid != nil {
		if *p.SnapToGrid {
			ppr.WriteString(`<w:snapToGrid w:val="1"/>`)
		} else {
			ppr.WriteString(`<w:snapToGrid w:val="0"/>`)
		}
	}
	if p.SpaceBefore > 0 || p.ExplicitSpaceBefore || p.SpaceAfter > 0 || p.ExplicitSpaceAfter || p.SpaceBeforeLines > 0 || p.SpaceAfterLines > 0 || p.BeforeAutoSpacing != nil || p.AfterAutoSpacing != nil || p.LineSpacing > 0 || p.LineRule != "" {
		ppr.WriteString(`<w:spacing`)
		if p.SpaceBefore > 0 || p.ExplicitSpaceBefore {
			ppr.WriteString(` w:before="`)
			docxWriteInt(ppr, docxPtToTwips(p.SpaceBefore))
			ppr.WriteByte('"')
		}
		if p.SpaceBeforeLines > 0 {
			ppr.WriteString(` w:beforeLines="`)
			docxWriteInt(ppr, int64(math.Round(p.SpaceBeforeLines*100.0)))
			ppr.WriteByte('"')
		}
		if p.BeforeAutoSpacing != nil {
			if *p.BeforeAutoSpacing {
				ppr.WriteString(` w:beforeAutospacing="1"`)
			} else {
				ppr.WriteString(` w:beforeAutospacing="0"`)
			}
		}
		if p.SpaceAfter > 0 || p.ExplicitSpaceAfter {
			ppr.WriteString(` w:after="`)
			docxWriteInt(ppr, docxPtToTwips(p.SpaceAfter))
			ppr.WriteByte('"')
		}
		if p.SpaceAfterLines > 0 {
			ppr.WriteString(` w:afterLines="`)
			docxWriteInt(ppr, int64(math.Round(p.SpaceAfterLines*100.0)))
			ppr.WriteByte('"')
		}
		if p.AfterAutoSpacing != nil {
			if *p.AfterAutoSpacing {
				ppr.WriteString(` w:afterAutospacing="1"`)
			} else {
				ppr.WriteString(` w:afterAutospacing="0"`)
			}
		}
		if p.LineSpacing > 0 {
			switch p.LineRule {
			case "exact":
				ppr.WriteString(` w:line="`)
				docxWriteInt(ppr, docxPtToTwips(p.LineSpacing))
				ppr.WriteString(`" w:lineRule="exact"`)
			case "atLeast":
				ppr.WriteString(` w:line="`)
				docxWriteInt(ppr, docxPtToTwips(p.LineSpacing))
				ppr.WriteString(`" w:lineRule="atLeast"`)
			default:
				ppr.WriteString(` w:line="`)
				docxWriteInt(ppr, int64(math.Round(p.LineSpacing*240.0)))
				ppr.WriteString(`" w:lineRule="auto"`)
			}
		}
		ppr.WriteString(`/>`)
	}
	if p.IndentLeft != 0 || p.ExplicitIndentLeft || p.IndentRight != 0 || p.ExplicitIndentRight || p.FirstLine != 0 || p.ExplicitFirstLine || p.LeftChars != 0 || p.RightChars != 0 || p.FirstLineChars != 0 || p.HangingChars != 0 {
		ppr.WriteString(`<w:ind`)
		if p.IndentLeft != 0 || p.ExplicitIndentLeft {
			ppr.WriteString(` w:left="`)
			docxWriteInt(ppr, docxPtToTwips(p.IndentLeft))
			ppr.WriteByte('"')
		}
		if p.LeftChars != 0 {
			ppr.WriteString(` w:leftChars="`)
			docxWriteInt(ppr, int64(math.Round(p.LeftChars*100.0)))
			ppr.WriteByte('"')
		}
		if p.IndentRight != 0 || p.ExplicitIndentRight {
			ppr.WriteString(` w:right="`)
			docxWriteInt(ppr, docxPtToTwips(p.IndentRight))
			ppr.WriteByte('"')
		}
		if p.RightChars != 0 {
			ppr.WriteString(` w:rightChars="`)
			docxWriteInt(ppr, int64(math.Round(p.RightChars*100.0)))
			ppr.WriteByte('"')
		}
		if p.FirstLine > 0 || (p.ExplicitFirstLine && p.FirstLine == 0 && p.HangingChars == 0) {
			ppr.WriteString(` w:firstLine="`)
			docxWriteInt(ppr, docxPtToTwips(p.FirstLine))
			ppr.WriteByte('"')
		} else if p.FirstLine < 0 {
			ppr.WriteString(` w:hanging="`)
			docxWriteInt(ppr, docxPtToTwips(-p.FirstLine))
			ppr.WriteByte('"')
		}
		if p.HangingChars != 0 {
			ppr.WriteString(` w:hangingChars="`)
			docxWriteInt(ppr, int64(math.Round(p.HangingChars*100.0)))
			ppr.WriteByte('"')
		} else if p.FirstLineChars != 0 {
			ppr.WriteString(` w:firstLineChars="`)
			docxWriteInt(ppr, int64(math.Round(p.FirstLineChars*100.0)))
			ppr.WriteByte('"')
		}
		ppr.WriteString(`/>`)
	}
	if p.ContextualSpacing {
		ppr.WriteString(`<w:contextualSpacing/>`)
	} else if p.ExplicitContextualSpacing {
		ppr.WriteString(`<w:contextualSpacing w:val="0"/>`)
	}
	if p.MirrorIndents {
		ppr.WriteString(`<w:mirrorIndents/>`)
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
	if p.TextAlign != "" {
		ppr.WriteString(`<w:textAlignment w:val="`)
		ppr.WriteString(p.TextAlign)
		ppr.WriteString(`"/>`)
	}
	if p.TextBoxTightWrap != "" {
		ppr.WriteString(`<w:textboxTightWrap w:val="`)
		writeXMLEscaped(ppr, p.TextBoxTightWrap)
		ppr.WriteString(`"/>`)
	}
	if p.OutlineLevel >= 1 && p.OutlineLevel <= 9 {
		ppr.WriteString(`<w:outlineLvl w:val="`)
		docxWriteInt(ppr, int64(p.OutlineLevel-1))
		ppr.WriteString(`"/>`)
	} else if p.ExplicitOutlineLevel {
		ppr.WriteString(`<w:outlineLvl w:val="9"/>`)
	}
	if p.Collapsed {
		ppr.WriteString(`<w14:collapsed/>`)
	}
	if p.Revision != nil && strings.EqualFold(p.Revision.Type, "pPrChange") {
		docxWriteRevChangeTag(ppr, "pPrChange", "pPr", p.Revision)
	}
}

// docxWriteStylePPr 序列化样式定义中的<w:pPr>段落样式属性（严格遵循ECMA-376顺序）
// 入参: b 目标字节缓冲区, p 段落样式模板指针
func docxWriteStylePPr(b *bytes.Buffer, p *WordParagraph) {
	if p == nil {
		return
	}
	var ppr bytes.Buffer
	docxWritePPrBody(&ppr, p, false, p.ListID, p.ListLevel)
	if ppr.Len() > 0 {
		b.WriteString(`<w:pPr>`)
		b.Write(ppr.Bytes())
		b.WriteString(`</w:pPr>`)
	}
}

// docxWriteStyleTblPr 序列化样式定义中的<w:tblPr>表格样式属性（含tblW、tblLayout、tblLook与RTL）
// 入参: b 目标字节缓冲区, tbl 表格样式模板指针
func docxWriteStyleTblPr(b *bytes.Buffer, tbl *WordTable) {
	if tbl == nil {
		return
	}
	var tpr bytes.Buffer
	if tbl.RTL {
		tpr.WriteString(`<w:bidiVisual/>`)
	}
	if tbl.WidthType == "pct" && tbl.Width > 0 {
		tpr.WriteString(`<w:tblW w:w="`)
		docxWriteInt(&tpr, int64(math.Round(tbl.Width*5000.0)))
		tpr.WriteString(`" w:type="pct"/>`)
	} else if tbl.Width > 0 {
		tpr.WriteString(`<w:tblW w:w="`)
		docxWriteInt(&tpr, docxPtToTwips(tbl.Width))
		tpr.WriteString(`" w:type="dxa"/>`)
	}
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
	docxWriteWordShd(&tpr, tbl.Shading, tbl.ShadingPaint)
	if tbl.HasLayout {
		if tbl.LayoutFixed {
			tpr.WriteString(`<w:tblLayout w:type="fixed"/>`)
		} else {
			tpr.WriteString(`<w:tblLayout w:type="autofit"/>`)
		}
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
	if tbl.Look != nil {
		docxWriteTableLookXML(&tpr, tbl.Look)
	}
	if tpr.Len() > 0 {
		b.WriteString(`<w:tblPr>`)
		b.Write(tpr.Bytes())
		b.WriteString(`</w:tblPr>`)
	}
}

// docxWriteStyleTcPr 序列化样式定义中的<w:tcPr>单元格样式属性（含边框、边距、底纹、文本方向与垂直对齐）
// 入参: b 目标字节缓冲区, cell 单元格样式模板指针
func docxWriteStyleTcPr(b *bytes.Buffer, cell *WordTableCell) {
	if cell == nil {
		return
	}
	var tcpr bytes.Buffer
	hasBdr := cell.DiagTLBR != nil || cell.DiagBLTR != nil
	for i := 0; i < 4; i++ {
		if cell.Borders[i] != nil || cell.ExplicitBorders[i] {
			hasBdr = true
			break
		}
	}
	if hasBdr {
		tcpr.WriteString(`<w:tcBorders>`)
		docxWriteBorderTagEx(&tcpr, "top", cell.Borders[0], cell.BorderStyles[0], cell.ExplicitBorders[0], 0)
		docxWriteBorderTagEx(&tcpr, "left", cell.Borders[3], cell.BorderStyles[3], cell.ExplicitBorders[3], 0)
		docxWriteBorderTagEx(&tcpr, "bottom", cell.Borders[2], cell.BorderStyles[2], cell.ExplicitBorders[2], 0)
		docxWriteBorderTagEx(&tcpr, "right", cell.Borders[1], cell.BorderStyles[1], cell.ExplicitBorders[1], 0)
		if cell.DiagTLBR != nil {
			docxWriteBorderTagEx(&tcpr, "tl2br", cell.DiagTLBR, "", false, 0)
		}
		if cell.DiagBLTR != nil {
			docxWriteBorderTagEx(&tcpr, "tr2bl", cell.DiagBLTR, "", false, 0)
		}
		tcpr.WriteString(`</w:tcBorders>`)
	}
	docxWriteWordShd(&tcpr, cell.Shading, cell.ShadingPaint)
	if cell.NoWrap {
		tcpr.WriteString(`<w:noWrap/>`)
	}
	if cell.HasPadding[0] || cell.HasPadding[1] || cell.HasPadding[2] || cell.HasPadding[3] ||
		cell.Padding[0] > 0 || cell.Padding[1] > 0 || cell.Padding[2] > 0 || cell.Padding[3] > 0 {
		tcpr.WriteString(`<w:tcMar>`)
		if cell.HasPadding[0] || cell.Padding[0] > 0 {
			tcpr.WriteString(`<w:top w:w="`)
			docxWriteInt(&tcpr, docxPtToTwips(cell.Padding[0]))
			tcpr.WriteString(`" w:type="dxa"/>`)
		}
		if cell.HasPadding[3] || cell.Padding[3] > 0 {
			tcpr.WriteString(`<w:left w:w="`)
			docxWriteInt(&tcpr, docxPtToTwips(cell.Padding[3]))
			tcpr.WriteString(`" w:type="dxa"/>`)
		}
		if cell.HasPadding[2] || cell.Padding[2] > 0 {
			tcpr.WriteString(`<w:bottom w:w="`)
			docxWriteInt(&tcpr, docxPtToTwips(cell.Padding[2]))
			tcpr.WriteString(`" w:type="dxa"/>`)
		}
		if cell.HasPadding[1] || cell.Padding[1] > 0 {
			tcpr.WriteString(`<w:right w:w="`)
			docxWriteInt(&tcpr, docxPtToTwips(cell.Padding[1]))
			tcpr.WriteString(`" w:type="dxa"/>`)
		}
		tcpr.WriteString(`</w:tcMar>`)
	}
	if cell.TextDirection != "" {
		tcpr.WriteString(`<w:textDirection w:val="`)
		tcpr.WriteString(cell.TextDirection)
		tcpr.WriteString(`"/>`)
	}
	if cell.VAlign != "" {
		tcpr.WriteString(`<w:vAlign w:val="`)
		tcpr.WriteString(cell.VAlign)
		tcpr.WriteString(`"/>`)
	}
	if tcpr.Len() > 0 {
		b.WriteString(`<w:tcPr>`)
		b.Write(tcpr.Bytes())
		b.WriteString(`</w:tcPr>`)
	}
}

// docxWriteStyleTrPr 序列化样式定义中的<w:trPr>表格行样式属性
// 入参: b 目标字节缓冲区, row 表格行样式模板指针
func docxWriteStyleTrPr(b *bytes.Buffer, row *WordTableRow) {
	if row == nil {
		return
	}
	var tr bytes.Buffer
	if row.GridBefore > 0 {
		tr.WriteString(`<w:gridBefore w:val="`)
		docxWriteInt(&tr, int64(row.GridBefore))
		tr.WriteString(`"/>`)
	}
	if row.GridAfter > 0 {
		tr.WriteString(`<w:gridAfter w:val="`)
		docxWriteInt(&tr, int64(row.GridAfter))
		tr.WriteString(`"/>`)
	}
	if row.CantSplit {
		tr.WriteString(`<w:cantSplit/>`)
	}
	if row.Height > 0 {
		rule := "atLeast"
		if row.ExactHeight {
			rule = "exact"
		}
		tr.WriteString(`<w:trHeight w:val="`)
		docxWriteInt(&tr, docxPtToTwips(row.Height))
		tr.WriteString(`" w:hRule="`)
		tr.WriteString(rule)
		tr.WriteString(`"/>`)
	}
	if row.IsHeader {
		tr.WriteString(`<w:tblHeader/>`)
	}
	if tr.Len() > 0 {
		b.WriteString(`<w:trPr>`)
		b.Write(tr.Bytes())
		b.WriteString(`</w:trPr>`)
	}
}

// docxWriteLatentStylesXML 序列化word/styles.xml中的<w:latentStyles>潜在样式全局默认与例外表
// 入参: b 目标字节缓冲区, ls 潜在样式配置指针
func docxWriteLatentStylesXML(b *bytes.Buffer, ls *WordLatentStyles) {
	if ls == nil {
		return
	}
	if len(ls.RawXML) > 0 {
		b.Write(ls.RawXML)
		return
	}
	b01 := func(v bool) string {
		if v {
			return "1"
		}
		return "0"
	}
	b.WriteString(`<w:latentStyles w:defLockedState="`)
	b.WriteString(b01(ls.DefLockedState))
	b.WriteString(`" w:defUIPriority="`)
	docxWriteInt(b, int64(ls.DefUIPriority))
	b.WriteString(`" w:defSemiHidden="`)
	b.WriteString(b01(ls.DefSemiHidden))
	b.WriteString(`" w:defUnhideWhenUsed="`)
	b.WriteString(b01(ls.DefUnhideWhenUsed))
	b.WriteString(`" w:defQFormat="`)
	b.WriteString(b01(ls.DefQFormat))
	b.WriteByte('"')
	if ls.Count > 0 {
		b.WriteString(` w:count="`)
		docxWriteInt(b, int64(ls.Count))
		b.WriteByte('"')
	}
	if len(ls.Exceptions) == 0 {
		b.WriteString(`/>`)
		return
	}
	b.WriteByte('>')
	for _, ex := range ls.Exceptions {
		if ex.Name == "" {
			continue
		}
		b.WriteString(`<w:lsdException w:name="`)
		writeXMLEscaped(b, ex.Name)
		b.WriteByte('"')
		if ex.Locked != nil {
			b.WriteString(` w:locked="`)
			b.WriteString(b01(*ex.Locked))
			b.WriteByte('"')
		}
		if ex.UIPriority != nil {
			b.WriteString(` w:uiPriority="`)
			docxWriteInt(b, int64(*ex.UIPriority))
			b.WriteByte('"')
		}
		if ex.SemiHidden != nil {
			b.WriteString(` w:semiHidden="`)
			b.WriteString(b01(*ex.SemiHidden))
			b.WriteByte('"')
		}
		if ex.UnhideWhenUsed != nil {
			b.WriteString(` w:unhideWhenUsed="`)
			b.WriteString(b01(*ex.UnhideWhenUsed))
			b.WriteByte('"')
		}
		if ex.QFormat != nil {
			b.WriteString(` w:qFormat="`)
			b.WriteString(b01(*ex.QFormat))
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	b.WriteString(`</w:latentStyles>`)
}

// docxBuildStyleElemXML 将单个WordStyleDef序列化为<w:style>完整XML节点（含link/uiPriority/semiHidden/locked/trPr/tblStylePr）
// 入参: st 自定义样式定义
// 返回: []byte 序列化后的style元素XML字节
func docxBuildStyleElemXML(st WordStyleDef) []byte {
	var b bytes.Buffer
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
	writeXMLEscaped(&b, st.ID)
	b.WriteString(`">`)
	name := st.Name
	if name == "" {
		name = st.ID
	}
	b.WriteString(`<w:name w:val="`)
	writeXMLEscaped(&b, name)
	b.WriteString(`"/>`)
	if st.BasedOn != "" {
		b.WriteString(`<w:basedOn w:val="`)
		writeXMLEscaped(&b, st.BasedOn)
		b.WriteString(`"/>`)
	}
	if st.Next != "" {
		b.WriteString(`<w:next w:val="`)
		writeXMLEscaped(&b, st.Next)
		b.WriteString(`"/>`)
	}
	if st.Link != "" {
		b.WriteString(`<w:link w:val="`)
		writeXMLEscaped(&b, st.Link)
		b.WriteString(`"/>`)
	}
	if st.HasUIPriority {
		b.WriteString(`<w:uiPriority w:val="`)
		docxWriteInt(&b, int64(st.UIPriority))
		b.WriteString(`"/>`)
	}
	if st.SemiHidden {
		b.WriteString(`<w:semiHidden/>`)
	}
	if st.UnhideWhenUsed {
		b.WriteString(`<w:unhideWhenUsed/>`)
	}
	if !st.HasQFormat || st.QFormat {
		b.WriteString(`<w:qFormat/>`)
	}
	if st.Locked {
		b.WriteString(`<w:locked/>`)
	}
	if st.Paragraph != nil {
		docxWriteStylePPr(&b, st.Paragraph)
	}
	if st.Run != nil {
		docxWriteRPr(&b, *st.Run)
	}
	if st.Table != nil {
		docxWriteStyleTblPr(&b, st.Table)
	}
	if st.Row != nil {
		docxWriteStyleTrPr(&b, st.Row)
	}
	if st.Cell != nil {
		docxWriteStyleTcPr(&b, st.Cell)
	}
	for _, cond := range st.TableConds {
		if cond.Type == "" {
			continue
		}
		b.WriteString(`<w:tblStylePr w:type="`)
		writeXMLEscaped(&b, cond.Type)
		b.WriteString(`">`)
		if cond.Paragraph != nil {
			docxWriteStylePPr(&b, cond.Paragraph)
		}
		if cond.Run != nil {
			docxWriteRPr(&b, *cond.Run)
		}
		if cond.Table != nil {
			docxWriteStyleTblPr(&b, cond.Table)
		}
		if cond.Row != nil {
			docxWriteStyleTrPr(&b, cond.Row)
		}
		if cond.Cell != nil {
			docxWriteStyleTcPr(&b, cond.Cell)
		}
		b.WriteString(`</w:tblStylePr>`)
	}
	b.WriteString(`</w:style>`)
	return b.Bytes()
}

// docxWriteDocDefaultsXML 序列化word/styles.xml的<w:docDefaults>节点
// 入参: b 目标字节缓冲区, defaults 文档默认段落与字符属性指针
func docxWriteDocDefaultsXML(b *bytes.Buffer, defaults *WordDocDefaults) {
	b.WriteString(`<w:docDefaults><w:rPrDefault>`)
	if defaults != nil && defaults.Run != nil {
		docxWriteRPr(b, *defaults.Run)
	} else {
		b.WriteString(`<w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:eastAsia="等线" w:cs="Calibri"/><w:sz w:val="21"/><w:szCs w:val="21"/></w:rPr>`)
	}
	b.WriteString(`</w:rPrDefault><w:pPrDefault>`)
	if defaults != nil && defaults.Paragraph != nil {
		docxWriteStylePPr(b, defaults.Paragraph)
	} else {
		b.WriteString(`<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr>`)
	}
	b.WriteString(`</w:pPrDefault></w:docDefaults>`)
}

// docxMergeStylesXML 在PreserveOriginal模式下将修改后的样式、docDefaults与latentStyles增量合并回原包styles.xml
// 入参: orig 原包word/styles.xml字节, custom 当前文档样式切片, modified 本次显式新增或覆盖的styleId集合, defaults 文档默认属性指针, replaceDefaults 是否替换docDefaults, latent 潜在样式指针, replaceLatent 是否替换latentStyles
// 返回: []byte 增量合并后的styles.xml字节
func docxMergeStylesXML(orig []byte, custom []WordStyleDef, modified map[string]bool, defaults *WordDocDefaults, replaceDefaults bool, latent *WordLatentStyles, replaceLatent bool) []byte {
	if len(orig) == 0 {
		return docxBuildStylesXMLWithCustom(custom, defaults, latent)
	}
	if len(modified) == 0 && !replaceDefaults && !replaceLatent {
		return orig
	}
	byID := make(map[string]WordStyleDef, len(modified))
	var order []string
	for _, st := range custom {
		if st.ID != "" && modified[st.ID] {
			if _, seen := byID[st.ID]; !seen {
				order = append(order, st.ID)
			}
			byID[st.ID] = st
		}
	}
	type byteSpan struct {
		start   int
		end     int
		replace []byte
	}
	var spans []byteSpan
	hasDocDef := false
	hasLatent := false
	sc := newXMLScanner(orig)
	for sc.next() {
		if sc.kind == xmlStart {
			if sc.isLocal("style") {
				sid := sc.attrValue("styleId")
				if _, hit := byID[sid]; hit {
					spStart := sc.tagStart
					sc.skipElement()
					spans = append(spans, byteSpan{start: spStart, end: sc.pos})
				}
			} else if replaceDefaults && sc.isLocal("docDefaults") {
				hasDocDef = true
				spStart := sc.tagStart
				sc.skipElement()
				var db bytes.Buffer
				docxWriteDocDefaultsXML(&db, defaults)
				spans = append(spans, byteSpan{start: spStart, end: sc.pos, replace: db.Bytes()})
			} else if replaceLatent && sc.isLocal("latentStyles") {
				hasLatent = true
				spStart := sc.tagStart
				sc.skipElement()
				var lb bytes.Buffer
				docxWriteLatentStylesXML(&lb, latent)
				spans = append(spans, byteSpan{start: spStart, end: sc.pos, replace: lb.Bytes()})
			}
		} else if sc.kind == xmlSelfClose {
			if sc.isLocal("style") {
				sid := sc.attrValue("styleId")
				if _, hit := byID[sid]; hit {
					spans = append(spans, byteSpan{start: sc.tagStart, end: sc.pos})
				}
			} else if replaceDefaults && sc.isLocal("docDefaults") {
				hasDocDef = true
				var db bytes.Buffer
				docxWriteDocDefaultsXML(&db, defaults)
				spans = append(spans, byteSpan{start: sc.tagStart, end: sc.pos, replace: db.Bytes()})
			} else if replaceLatent && sc.isLocal("latentStyles") {
				hasLatent = true
				var lb bytes.Buffer
				docxWriteLatentStylesXML(&lb, latent)
				spans = append(spans, byteSpan{start: sc.tagStart, end: sc.pos, replace: lb.Bytes()})
			}
		}
	}
	var cleaned bytes.Buffer
	cleaned.Grow(len(orig) + len(order)*256 + 512)
	cursor := 0
	for _, sp := range spans {
		if sp.start > cursor && sp.start <= len(orig) {
			cleaned.Write(orig[cursor:sp.start])
		}
		if len(sp.replace) > 0 {
			cleaned.Write(sp.replace)
		}
		if sp.end > cursor {
			cursor = sp.end
		}
	}
	if cursor < len(orig) {
		cleaned.Write(orig[cursor:])
	}
	data := cleaned.Bytes()
	if (replaceDefaults && !hasDocDef && defaults != nil) || (replaceLatent && !hasLatent && latent != nil) {
		openEnd := bytes.IndexByte(data, '>')
		if openEnd >= 0 {
			if bytes.HasPrefix(data, []byte("<?xml")) {
				if next := bytes.IndexByte(data[openEnd+1:], '>'); next >= 0 {
					openEnd = openEnd + 1 + next
				}
			}
			var prep bytes.Buffer
			prep.Write(data[:openEnd+1])
			if replaceDefaults && !hasDocDef && defaults != nil {
				docxWriteDocDefaultsXML(&prep, defaults)
			}
			if replaceLatent && !hasLatent && latent != nil {
				docxWriteLatentStylesXML(&prep, latent)
			}
			prep.Write(data[openEnd+1:])
			data = prep.Bytes()
		}
	}
	if len(order) == 0 {
		return data
	}
	closeTag := []byte("</w:styles>")
	idx := bytes.LastIndex(data, closeTag)
	if idx < 0 {
		closeTag = []byte("</styles>")
		idx = bytes.LastIndex(data, closeTag)
	}
	if idx < 0 {
		return data
	}
	var out bytes.Buffer
	out.Grow(len(data) + len(order)*256)
	out.Write(data[:idx])
	for _, id := range order {
		out.Write(docxBuildStyleElemXML(byID[id]))
	}
	out.Write(data[idx:])
	return out.Bytes()
}

// docxDocumentHasPageBackground 判断文档或任意节是否设置了页面背景
// 入参: d 文档对象指针
// 返回: bool 是否存在页面背景
func docxDocumentHasPageBackground(d *WordDocument) bool {
	if d == nil {
		return false
	}
	if d.PageBackground != nil {
		return true
	}
	for _, sec := range d.Sections {
		if sec != nil && sec.Background != nil {
			return true
		}
	}
	return false
}

// docxMergeSettingsXML 在PreserveOriginal模式下将文档保护、修订、域更新、页边距、中文版式、断字、背景显示与主题语言/注释配置增量合并回原包settings.xml
// 入参: orig 原包word/settings.xml字节, d 文档对象, evenOdd 是否启用奇偶页不同页眉页脚, gutterTop 装订线是否置于页顶
// 返回: []byte 增量合并后的settings.xml字节
func docxMergeSettingsXML(orig []byte, d *WordDocument, evenOdd, gutterTop bool) []byte {
	if len(orig) == 0 {
		return docxBuildSettingsXMLDoc(d, evenOdd, gutterTop)
	}
	replaceTags := map[string]bool{
		"writeProtection":    true,
		"documentProtection": true,
		"mirrorMargins":      true,
		"gutterAtTop":        true,
		"evenAndOddHeaders":  true,
		"trackRevisions":     true,
		"updateFields":       true,
		"defaultTabStop":     true,
	}
	if d != nil {
		if d.DisplayBackgroundShape != nil || docxDocumentHasPageBackground(d) {
			replaceTags["displayBackgroundShape"] = true
		}
		if d.AutoHyphenation {
			replaceTags["autoHyphenation"] = true
		}
		if d.HyphenationZone > 0 {
			replaceTags["hyphenationZone"] = true
		}
		if d.ConsecutiveHyphenLimit > 0 {
			replaceTags["consecutiveHyphenLimit"] = true
		}
		if d.DoNotHyphenateCaps {
			replaceTags["doNotHyphenateCaps"] = true
		}
		if d.CharacterSpacingControl != "" {
			replaceTags["characterSpacingControl"] = true
		}
		if d.NoLineBreaksBefore != "" {
			replaceTags["noLineBreaksBefore"] = true
		}
		if d.NoLineBreaksAfter != "" {
			replaceTags["noLineBreaksAfter"] = true
		}
		if d.ThemeFontLang != "" || d.ThemeFontLangEastAsia != "" || d.ThemeFontLangBidi != "" {
			replaceTags["themeFontLang"] = true
		}
		if d.FootnoteProperties != nil {
			replaceTags["footnotePr"] = true
		}
		if d.EndnoteProperties != nil {
			replaceTags["endnotePr"] = true
		}
		if len(d.DocVars) > 0 {
			replaceTags["docVars"] = true
		}
		if d.MailMerge != nil {
			replaceTags["mailMerge"] = true
		}
		if docxHasValidEmbeddedFonts(d) {
			replaceTags["embedTrueTypeFonts"] = true
			replaceTags["saveSubsetFonts"] = true
		}
	}
	type byteSpan struct {
		start int
		end   int
	}
	var removeSpans []byteSpan
	sc := newXMLScanner(orig)
	depth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart:
			if depth == 1 && replaceTags[string(sc.local)] {
				spStart := sc.tagStart
				sc.skipElement()
				removeSpans = append(removeSpans, byteSpan{start: spStart, end: sc.pos})
				continue
			}
			depth++
		case xmlSelfClose:
			if depth == 1 && replaceTags[string(sc.local)] {
				removeSpans = append(removeSpans, byteSpan{start: sc.tagStart, end: sc.pos})
			}
		case xmlEnd:
			depth--
		}
	}
	var cleaned bytes.Buffer
	cleaned.Grow(len(orig) + 512)
	cursor := 0
	for _, sp := range removeSpans {
		if sp.start > cursor && sp.start <= len(orig) {
			cleaned.Write(orig[cursor:sp.start])
		}
		if sp.end > cursor {
			cursor = sp.end
		}
	}
	if cursor < len(orig) {
		cleaned.Write(orig[cursor:])
	}
	data := cleaned.Bytes()
	closeTag := []byte("</w:settings>")
	idx := bytes.LastIndex(data, closeTag)
	if idx < 0 {
		closeTag = []byte("</settings>")
		idx = bytes.LastIndex(data, closeTag)
	}
	if idx < 0 {
		return orig
	}
	var out bytes.Buffer
	out.Grow(len(data) + 512)
	out.Write(data[:idx])
	docxWriteSettingsBodyNodes(&out, d, evenOdd, gutterTop, false)
	out.Write(data[idx:])
	return out.Bytes()
}

// docxWriteSettingsBodyNodes 序列化settings.xml主体内的保护、修订、主题语言、注释配置与默认制表位节点
// 入参: b 目标字节缓冲区, d 文档对象, evenOdd 是否启用奇偶页不同页眉页脚, gutterTop 装订线是否置于页顶, writeCompat 是否附加默认zoom与compat节点
func docxWriteSettingsBodyNodes(b *bytes.Buffer, d *WordDocument, evenOdd, gutterTop, writeCompat bool) {
	if writeCompat {
		b.WriteString(`<w:zoom w:percent="100"/>`)
	}
	if d != nil && d.Protection != nil {
		pr := d.Protection
		if pr.WriteProtect || pr.WriteProtectRecommended || len(pr.WriteHash.Hash) > 0 {
			b.WriteString(`<w:writeProtection`)
			if pr.WriteProtectRecommended {
				b.WriteString(` w:recommended="1"`)
			}
			docxWriteProtectionAttrs(b, pr.WriteHash)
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
			docxWriteProtectionAttrs(b, ph)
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
	if d != nil && d.UpdateFieldsOnOpen {
		b.WriteString(`<w:updateFields w:val="true"/>`)
	}
	if docxHasValidEmbeddedFonts(d) {
		b.WriteString(`<w:embedTrueTypeFonts/>`)
		if docxHasSubsetEmbeddedFonts(d) {
			b.WriteString(`<w:saveSubsetFonts/>`)
		}
	}
	if d != nil && d.DisplayBackgroundShape != nil {
		if *d.DisplayBackgroundShape {
			b.WriteString(`<w:displayBackgroundShape/>`)
		} else {
			b.WriteString(`<w:displayBackgroundShape w:val="0"/>`)
		}
	} else if docxDocumentHasPageBackground(d) {
		b.WriteString(`<w:displayBackgroundShape/>`)
	}
	ts := docxDefaultTabStop
	if d != nil && d.DefaultTabStop > 0 {
		ts = d.DefaultTabStop
	}
	b.WriteString(`<w:defaultTabStop w:val="`)
	docxWriteInt(b, docxPtToTwips(ts))
	b.WriteString(`"/>`)
	if d != nil && d.AutoHyphenation {
		b.WriteString(`<w:autoHyphenation/>`)
	}
	if d != nil && d.ConsecutiveHyphenLimit > 0 {
		b.WriteString(`<w:consecutiveHyphenLimit w:val="`)
		docxWriteInt(b, int64(d.ConsecutiveHyphenLimit))
		b.WriteString(`"/>`)
	}
	if d != nil && d.HyphenationZone > 0 {
		b.WriteString(`<w:hyphenationZone w:val="`)
		docxWriteInt(b, docxPtToTwips(d.HyphenationZone))
		b.WriteString(`"/>`)
	}
	if d != nil && d.DoNotHyphenateCaps {
		b.WriteString(`<w:doNotHyphenateCaps/>`)
	}
	if d != nil && d.CharacterSpacingControl != "" {
		b.WriteString(`<w:characterSpacingControl w:val="`)
		writeXMLEscaped(b, d.CharacterSpacingControl)
		b.WriteString(`"/>`)
	}
	if d != nil && d.NoLineBreaksAfter != "" {
		b.WriteString(`<w:noLineBreaksAfter w:val="`)
		writeXMLEscaped(b, d.NoLineBreaksAfter)
		b.WriteString(`"/>`)
	}
	if d != nil && d.NoLineBreaksBefore != "" {
		b.WriteString(`<w:noLineBreaksBefore w:val="`)
		writeXMLEscaped(b, d.NoLineBreaksBefore)
		b.WriteString(`"/>`)
	}
	if d != nil && d.FootnoteProperties != nil {
		docxWriteNotePropsXML(b, "footnotePr", d.FootnoteProperties)
	}
	if d != nil && d.EndnoteProperties != nil {
		docxWriteNotePropsXML(b, "endnotePr", d.EndnoteProperties)
	}
	if d != nil && d.MailMerge != nil {
		mm := d.MailMerge
		b.WriteString(`<w:mailMerge>`)
		if mm.MainDocumentType != "" {
			b.WriteString(`<w:mainDocumentType w:val="`)
			writeXMLEscaped(b, mm.MainDocumentType)
			b.WriteString(`"/>`)
		}
		if mm.LinkToQuery {
			b.WriteString(`<w:linkToQuery/>`)
		}
		if mm.DataType != "" {
			b.WriteString(`<w:dataType w:val="`)
			writeXMLEscaped(b, mm.DataType)
			b.WriteString(`"/>`)
		}
		if mm.ConnectString != "" {
			b.WriteString(`<w:connectString w:val="`)
			writeXMLEscaped(b, mm.ConnectString)
			b.WriteString(`"/>`)
		}
		if mm.Query != "" {
			b.WriteString(`<w:query w:val="`)
			writeXMLEscaped(b, mm.Query)
			b.WriteString(`"/>`)
		}
		if mm.DataSource != "" {
			b.WriteString(`<w:dataSource w:val="`)
			writeXMLEscaped(b, mm.DataSource)
			b.WriteString(`"/>`)
		}
		if mm.HeaderSource != "" {
			b.WriteString(`<w:headerSource w:val="`)
			writeXMLEscaped(b, mm.HeaderSource)
			b.WriteString(`"/>`)
		}
		if mm.AddressFieldName != "" {
			b.WriteString(`<w:addressFieldName w:val="`)
			writeXMLEscaped(b, mm.AddressFieldName)
			b.WriteString(`"/>`)
		}
		if mm.MailSubject != "" {
			b.WriteString(`<w:mailSubject w:val="`)
			writeXMLEscaped(b, mm.MailSubject)
			b.WriteString(`"/>`)
		}
		if mm.ActiveRecord > 0 {
			b.WriteString(`<w:activeRecord w:val="`)
			docxWriteInt(b, int64(mm.ActiveRecord))
			b.WriteString(`"/>`)
		}
		if mm.ViewMergedData {
			b.WriteString(`<w:viewMergedData/>`)
		}
		b.WriteString(`</w:mailMerge>`)
	}
	if d != nil && len(d.DocVars) > 0 {
		keys := make([]string, 0, len(d.DocVars))
		for k := range d.DocVars {
			if k != "" {
				keys = append(keys, k)
			}
		}
		sort.Strings(keys)
		if len(keys) > 0 {
			b.WriteString(`<w:docVars>`)
			for _, k := range keys {
				b.WriteString(`<w:docVar w:name="`)
				writeXMLEscaped(b, k)
				b.WriteString(`" w:val="`)
				writeXMLEscaped(b, d.DocVars[k])
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:docVars>`)
		}
	}
	if d != nil && (d.ThemeFontLang != "" || d.ThemeFontLangEastAsia != "" || d.ThemeFontLangBidi != "") {
		b.WriteString(`<w:themeFontLang`)
		if d.ThemeFontLang != "" {
			b.WriteString(` w:val="`)
			writeXMLEscaped(b, d.ThemeFontLang)
			b.WriteByte('"')
		}
		if d.ThemeFontLangEastAsia != "" {
			b.WriteString(` w:eastAsia="`)
			writeXMLEscaped(b, d.ThemeFontLangEastAsia)
			b.WriteByte('"')
		}
		if d.ThemeFontLangBidi != "" {
			b.WriteString(` w:bidi="`)
			writeXMLEscaped(b, d.ThemeFontLangBidi)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if writeCompat {
		b.WriteString(`<w:compat>`)
		if d != nil && d.dontUseHTMLAutoSpacing {
			b.WriteString(`<w:dontUseHTMLParagraphAutoSpacing/>`)
		}
		if d != nil && d.doNotExpandShiftReturn {
			b.WriteString(`<w:doNotExpandShiftReturn/>`)
		}
		compatMode := 15
		if d != nil && d.compatibilityMode > 0 {
			compatMode = d.compatibilityMode
		}
		b.WriteString(`<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="`)
		docxWriteInt(b, int64(compatMode))
		b.WriteString(`"/></w:compat>`)
	}
}

// docxBuildStylesXMLWithCustom 生成含docDefaults、latentStyles、内置样式与全部自定义WordStyleDef的word/styles.xml消除StyleID悬空引用
// 入参: custom 自定义样式定义切片, defaults 可选文档默认段落与字符属性指针, latent 可选潜在样式表指针
// 返回: []byte 样式表XML字节切片
func docxBuildStylesXMLWithCustom(custom []WordStyleDef, defaults *WordDocDefaults, latent *WordLatentStyles) []byte {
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
	b.WriteString(`" xmlns:w14="`)
	b.WriteString(docxNSW14)
	b.WriteString(`">`)
	docxWriteDocDefaultsXML(&b, defaults)
	docxWriteLatentStylesXML(&b, latent)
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
		b.Write(docxBuildStyleElemXML(st))
	}
	b.WriteString(`</w:styles>`)
	return b.Bytes()
}

// docxBuildSettingsXMLDoc 按完整WordDocument生成word/settings.xml（含修订开关、域更新、主题语言、注释配置与文档/写保护）
// 入参: d 文档对象, evenOdd 是否启用奇偶页不同页眉页脚, gutterTop 装订线是否置于页顶
// 返回: []byte 文档设置XML字节切片
func docxBuildSettingsXMLDoc(d *WordDocument, evenOdd, gutterTop bool) []byte {
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:settings xmlns:w="`)
	b.WriteString(docxNSWord)
	b.WriteString(`">`)
	docxWriteSettingsBodyNodes(&b, d, evenOdd, gutterTop, true)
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

// docxWriteRPr 将WordRun完整格式属性（含rStyle、主题色/主题字体防展平保真、显式关闭开关、东亚版式ID、图案底纹、w14特效与rPrChange）按ECMA-376顺序写出为<w:rPr>
// 入参: b 目标字节缓冲区, r 文本片段属性来源
func docxWriteRPr(b *bytes.Buffer, r WordRun) {
	var inner bytes.Buffer
	if r.StyleID != "" {
		inner.WriteString(`<w:rStyle w:val="`)
		writeXMLEscaped(&inner, r.StyleID)
		inner.WriteString(`"/>`)
	}
	fontModified := !r.fromParsedStyle || (r.FontFamily != "" && r.FontFamily != r.parsedFontFamily)
	hasThemeFont := r.FontAsciiTheme != "" || r.FontHAnsiTheme != "" || r.FontEastAsiaTheme != "" || r.FontCSTheme != ""
	hasDirectFont := r.directFontAscii || r.directFontHAnsi || r.directFontEA || r.directFontCS
	if fontModified || hasThemeFont || hasDirectFont {
		var fa, fha, fea, fcs string
		if fontModified {
			fa = r.FontAscii
			if fa == "" {
				fa = r.FontFamily
			}
			fha = r.FontHAnsi
			if fha == "" {
				fha = fa
			}
			fea = r.FontEastAsia
			if fea == "" {
				fea = r.FontFamily
			}
			fcs = r.FontCS
			if fcs == "" {
				fcs = fa
			}
		} else {
			if r.directFontAscii {
				fa = r.FontAscii
			}
			if r.directFontHAnsi {
				fha = r.FontHAnsi
			}
			if r.directFontEA {
				fea = r.FontEastAsia
			}
			if r.directFontCS {
				fcs = r.FontCS
			}
		}
		if r.FontAsciiTheme != "" {
			fa = ""
		}
		if r.FontHAnsiTheme != "" {
			fha = ""
		}
		if r.FontEastAsiaTheme != "" {
			fea = ""
		}
		if r.FontCSTheme != "" {
			fcs = ""
		}
		if fa != "" || fha != "" || fea != "" || fcs != "" || hasThemeFont {
			inner.WriteString(`<w:rFonts`)
			if fa != "" {
				inner.WriteString(` w:ascii="`)
				writeXMLEscaped(&inner, fa)
				inner.WriteByte('"')
			}
			if r.FontAsciiTheme != "" {
				inner.WriteString(` w:asciiTheme="`)
				writeXMLEscaped(&inner, r.FontAsciiTheme)
				inner.WriteByte('"')
			}
			if fha != "" {
				inner.WriteString(` w:hAnsi="`)
				writeXMLEscaped(&inner, fha)
				inner.WriteByte('"')
			}
			if r.FontHAnsiTheme != "" {
				inner.WriteString(` w:hAnsiTheme="`)
				writeXMLEscaped(&inner, r.FontHAnsiTheme)
				inner.WriteByte('"')
			}
			if fea != "" {
				inner.WriteString(` w:eastAsia="`)
				writeXMLEscaped(&inner, fea)
				inner.WriteByte('"')
			}
			if r.FontEastAsiaTheme != "" {
				inner.WriteString(` w:eastAsiaTheme="`)
				writeXMLEscaped(&inner, r.FontEastAsiaTheme)
				inner.WriteByte('"')
			}
			if fcs != "" {
				inner.WriteString(` w:cs="`)
				writeXMLEscaped(&inner, fcs)
				inner.WriteByte('"')
			}
			if r.FontCSTheme != "" {
				inner.WriteString(` w:cstheme="`)
				writeXMLEscaped(&inner, r.FontCSTheme)
				inner.WriteByte('"')
			}
			inner.WriteString(`/>`)
		}
	}
	if r.Bold {
		inner.WriteString(`<w:b/><w:bCs/>`)
	} else if r.ExplicitBold {
		inner.WriteString(`<w:b w:val="0"/><w:bCs w:val="0"/>`)
	}
	if r.Italic {
		inner.WriteString(`<w:i/><w:iCs/>`)
	} else if r.ExplicitItalic {
		inner.WriteString(`<w:i w:val="0"/><w:iCs w:val="0"/>`)
	}
	if r.Caps {
		inner.WriteString(`<w:caps/>`)
	} else if r.ExplicitCaps {
		inner.WriteString(`<w:caps w:val="0"/>`)
	}
	if r.SmallCaps {
		inner.WriteString(`<w:smallCaps/>`)
	} else if r.ExplicitSmallCaps {
		inner.WriteString(`<w:smallCaps w:val="0"/>`)
	}
	if r.Strikeout {
		inner.WriteString(`<w:strike/>`)
	} else if r.ExplicitStrikeout {
		inner.WriteString(`<w:strike w:val="0"/>`)
	}
	if r.DoubleStrike {
		inner.WriteString(`<w:dstrike/>`)
	} else if r.ExplicitDoubleStrike {
		inner.WriteString(`<w:dstrike w:val="0"/>`)
	}
	if r.Outline {
		inner.WriteString(`<w:outline/>`)
	}
	if r.Shadow {
		inner.WriteString(`<w:shadow/>`)
	}
	if r.Emboss {
		inner.WriteString(`<w:emboss/>`)
	} else if r.ExplicitEmboss {
		inner.WriteString(`<w:emboss w:val="0"/>`)
	}
	if r.Imprint {
		inner.WriteString(`<w:imprint/>`)
	} else if r.ExplicitImprint {
		inner.WriteString(`<w:imprint w:val="0"/>`)
	}
	if r.SnapToGrid != nil {
		if *r.SnapToGrid {
			inner.WriteString(`<w:snapToGrid w:val="1"/>`)
		} else {
			inner.WriteString(`<w:snapToGrid w:val="0"/>`)
		}
	}
	if r.Hidden {
		inner.WriteString(`<w:vanish/>`)
	} else if r.ExplicitHidden {
		inner.WriteString(`<w:vanish w:val="0"/>`)
	}
	if r.WebHidden {
		inner.WriteString(`<w:webHidden/>`)
	} else if r.ExplicitWebHidden {
		inner.WriteString(`<w:webHidden w:val="0"/>`)
	}
	colorChanged := !r.fromParsedStyle || r.Color != r.parsedColor
	if r.ColorAuto {
		inner.WriteString(`<w:color w:val="auto"/>`)
	} else if r.ThemeColor != "" && (!r.fromParsedStyle || !colorChanged) {
		val := "auto"
		if r.Color.A > 0 {
			val = formatHexRGB(r.Color)
		}
		inner.WriteString(`<w:color w:val="`)
		inner.WriteString(val)
		inner.WriteString(`" w:themeColor="`)
		writeXMLEscaped(&inner, r.ThemeColor)
		inner.WriteByte('"')
		if r.ThemeTint != "" {
			inner.WriteString(` w:themeTint="`)
			writeXMLEscaped(&inner, r.ThemeTint)
			inner.WriteByte('"')
		}
		if r.ThemeShade != "" {
			inner.WriteString(` w:themeShade="`)
			writeXMLEscaped(&inner, r.ThemeShade)
			inner.WriteByte('"')
		}
		inner.WriteString(`/>`)
	} else if (colorChanged || r.directColor) && r.Color.A > 0 {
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
	if r.Kern > 0 {
		inner.WriteString(`<w:kern w:val="`)
		docxWriteInt(&inner, docxPtToHalfPt(r.Kern))
		inner.WriteString(`"/>`)
	}
	if r.Position != 0 {
		inner.WriteString(`<w:position w:val="`)
		docxWriteInt(&inner, docxPtToHalfPt(r.Position))
		inner.WriteString(`"/>`)
	}
	if r.FontSize > 0 && (!r.fromParsedStyle || r.directFontSize || math.Abs(r.FontSize-r.parsedFontSize) > 0.01) {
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
		uVal, _ := docxNormalizeUnderlineStyle(r.UnderlineStyle)
		if uVal == "" {
			uVal = "single"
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
	} else if r.ExplicitUnderline || r.UnderlineStyle == "none" {
		inner.WriteString(`<w:u w:val="none"/>`)
	}
	if r.Border != nil {
		docxWriteBorderTagEx(&inner, "bdr", r.Border, "", false, 0)
	}
	docxWriteWordShd(&inner, r.Shading, r.ShadingPaint)
	if r.FitText > 0 {
		inner.WriteString(`<w:fitText w:val="`)
		docxWriteInt(&inner, docxPtToTwips(r.FitText))
		inner.WriteByte('"')
		if r.FitTextID != 0 {
			inner.WriteString(` w:id="`)
			docxWriteInt(&inner, int64(r.FitTextID))
			inner.WriteByte('"')
		}
		inner.WriteString(`/>`)
	}
	if r.Superscript {
		inner.WriteString(`<w:vertAlign w:val="superscript"/>`)
	} else if r.Subscript {
		inner.WriteString(`<w:vertAlign w:val="subscript"/>`)
	}
	if r.RTL {
		inner.WriteString(`<w:rtl/>`)
	}
	if emVal := docxNormalizeEmphasisMark(r.EmphasisMark); emVal != "" {
		inner.WriteString(`<w:em w:val="`)
		inner.WriteString(emVal)
		inner.WriteString(`"/>`)
	}
	if r.Lang != "" {
		low := strings.ToLower(r.Lang)
		inner.WriteString(`<w:lang`)
		if strings.HasPrefix(low, "zh") || strings.HasPrefix(low, "ja") || strings.HasPrefix(low, "ko") {
			inner.WriteString(` w:eastAsia="`)
			writeXMLEscaped(&inner, r.Lang)
			inner.WriteByte('"')
		} else if strings.HasPrefix(low, "ar") || strings.HasPrefix(low, "he") || strings.HasPrefix(low, "fa") || strings.HasPrefix(low, "ur") {
			inner.WriteString(` w:bidi="`)
			writeXMLEscaped(&inner, r.Lang)
			inner.WriteByte('"')
		} else {
			inner.WriteString(` w:val="`)
			writeXMLEscaped(&inner, r.Lang)
			inner.WriteByte('"')
		}
		inner.WriteString(`/>`)
	}
	if r.EastAsianVert || r.EastAsianCombine {
		inner.WriteString(`<w:eastAsianLayout`)
		if r.EastAsianLayoutID != 0 {
			inner.WriteString(` w:id="`)
			docxWriteInt(&inner, int64(r.EastAsianLayoutID))
			inner.WriteByte('"')
		}
		if r.EastAsianVert {
			inner.WriteString(` w:vert="1"`)
			if r.EastAsianVertCompress {
				inner.WriteString(` w:vertCompress="1"`)
			}
		}
		if r.EastAsianCombine {
			inner.WriteString(` w:combine="1"`)
			if r.EastAsianCombineBrackets != "" {
				inner.WriteString(` w:combineBrackets="`)
				inner.WriteString(r.EastAsianCombineBrackets)
				inner.WriteByte('"')
			}
		}
		inner.WriteString(`/>`)
	}
	docxWriteW14TextProps(&inner, r.Fill, r.Stroke, r.Effects)
	docxWriteW14OpenType(&inner, r.OpenType)
	if r.FormatRevision != nil {
		docxWriteRevChangeTag(&inner, "rPrChange", "rPr", r.FormatRevision)
	}
	if inner.Len() > 0 {
		b.WriteString(`<w:rPr>`)
		b.Write(inner.Bytes())
		b.WriteString(`</w:rPr>`)
	}
}

// docxCollectAllSDTs 递归收集文档各节正文、表格行/单元格与页眉页脚内的全部内容控件指针
// 入参: d 文档对象指针
// 返回: []*WordSDT 去重后的内容控件指针切片
func docxCollectAllSDTs(d *WordDocument) []*WordSDT {
	if d == nil {
		return nil
	}
	seen := make(map[*WordSDT]bool)
	var out []*WordSDT
	addSDT := func(s *WordSDT) {
		if s != nil && !seen[s] {
			seen[s] = true
			out = append(out, s)
		}
	}
	for _, s := range d.SDTs {
		addSDT(s)
	}
	var walkBlocks func(blks []WordBlock)
	walkBlocks = func(blks []WordBlock) {
		for i := range blks {
			blk := &blks[i]
			switch blk.Kind {
			case "paragraph":
				if blk.Paragraph != nil {
					for j := range blk.Paragraph.Runs {
						if blk.Paragraph.Runs[j].SDT != nil {
							addSDT(blk.Paragraph.Runs[j].SDT)
						}
						if blk.Paragraph.Runs[j].Shape != nil {
							walkBlocks(blk.Paragraph.Runs[j].Shape.Blocks)
						}
					}
				}
			case "table":
				if blk.Table != nil {
					for ri := range blk.Table.Rows {
						row := &blk.Table.Rows[ri]
						if row.SDT != nil {
							addSDT(row.SDT)
							if row.SDT.OuterSDT != nil {
								addSDT(row.SDT.OuterSDT)
							}
						}
						for ci := range row.Cells {
							cell := &row.Cells[ci]
							if cell.SDT != nil {
								addSDT(cell.SDT)
							}
							walkBlocks(cell.Blocks)
						}
					}
				}
			case "sdt":
				if blk.SDT != nil {
					addSDT(blk.SDT)
					walkBlocks(blk.SDT.Blocks)
				}
			}
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		walkBlocks(sec.Blocks)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				walkBlocks(hf.Blocks)
			}
		}
	}
	return out
}

// docxParseTCField 解析TC目录项域指令的条目文本、类型开关\f、级别开关\l与省略页码开关\n
// 入参: instr TC域指令文本
// 返回: string 条目文本, string 类型标识, int 级别, bool 是否省略页码, bool 是否为合法TC域
func docxParseTCField(instr string) (string, string, int, bool, bool) {
	toks := docxTokenizeFieldInstr(instr)
	if len(toks) < 2 || !strings.EqualFold(toks[0], "TC") {
		return "", "", 0, false, false
	}
	title := strings.TrimSpace(toks[1])
	tcType := ""
	lvl := 1
	omitPage := false
	for i := 2; i < len(toks); i++ {
		t := toks[i]
		if len(t) < 2 || t[0] != '\\' {
			continue
		}
		switch strings.ToLower(t[1:2]) {
		case "f":
			if i+1 < len(toks) && !strings.HasPrefix(toks[i+1], `\`) {
				tcType = strings.TrimSpace(toks[i+1])
				i++
			}
		case "l":
			if i+1 < len(toks) {
				if n, err := strconv.Atoi(strings.TrimSpace(toks[i+1])); err == nil && n >= 1 && n <= 9 {
					lvl = n
					i++
				}
			}
		case "n":
			omitPage = true
		}
	}
	return title, tcType, lvl, omitPage, title != ""
}

// docxParagraphHasSEQLabel 判断段落是否包含指定标识符的SEQ序列域（用于TOC \c图表目录）
// 入参: p 段落指针, label 目标SEQ标识符
// 返回: bool 是否命中对应SEQ题注段落
func docxParagraphHasSEQLabel(p *WordParagraph, label string) bool {
	if p == nil || label == "" {
		return false
	}
	for _, r := range p.Runs {
		toks := docxTokenizeFieldInstr(r.FieldInstr)
		if len(toks) >= 2 && strings.EqualFold(toks[0], "SEQ") && strings.EqualFold(toks[1], label) {
			return true
		}
	}
	return false
}

// docxApplyMergeFieldInstr 按记录字典求值MERGEFIELD域指令（支持\b前缀、\f后缀与\*大小写转换开关）
// 入参: instr MERGEFIELD域指令, rec 当前记录键值映射
// 返回: string 替换后的文本, bool 是否成功匹配为MERGEFIELD域
func docxApplyMergeFieldInstr(instr string, rec map[string]string) (string, bool) {
	toks := docxTokenizeFieldInstr(instr)
	if len(toks) < 2 || !strings.EqualFold(toks[0], "MERGEFIELD") {
		return "", false
	}
	fieldName := strings.TrimSpace(toks[1])
	if fieldName == "" {
		return "", false
	}
	val, ok := rec[fieldName]
	if !ok {
		for k, v := range rec {
			if strings.EqualFold(k, fieldName) {
				val = v
				ok = true
				break
			}
		}
	}
	var prefix, suffix, fmtMode string
	for i := 2; i < len(toks); i++ {
		t := toks[i]
		if len(t) < 2 || t[0] != '\\' {
			continue
		}
		switch strings.ToLower(t[1:2]) {
		case "b":
			if i+1 < len(toks) && !strings.HasPrefix(toks[i+1], `\`) {
				prefix = toks[i+1]
				i++
			}
		case "f":
			if i+1 < len(toks) && !strings.HasPrefix(toks[i+1], `\`) {
				suffix = toks[i+1]
				i++
			}
		case "*":
			if i+1 < len(toks) {
				fmtMode = strings.ToLower(strings.TrimSpace(toks[i+1]))
				i++
			}
		}
	}
	if !ok || val == "" {
		return "", true
	}
	switch fmtMode {
	case "upper":
		val = strings.ToUpper(val)
	case "lower":
		val = strings.ToLower(val)
	case "firstcap":
		rs := []rune(val)
		if len(rs) > 0 {
			val = strings.ToUpper(string(rs[0])) + string(rs[1:])
		}
	case "caps":
		words := strings.Fields(val)
		for wi, wd := range words {
			rs := []rune(wd)
			if len(rs) > 0 {
				words[wi] = strings.ToUpper(string(rs[0])) + strings.ToLower(string(rs[1:]))
			}
		}
		val = strings.Join(words, " ")
	}
	return prefix + val + suffix, true
}

// docxMergeFieldsInBlocks 递归将块流内全部MERGEFIELD域按记录值替换为定稿文本
// 入参: blocks 块流切片, rec 当前记录键值映射
func docxMergeFieldsInBlocks(blocks []WordBlock, rec map[string]string) {
	var processRuns func(runs []WordRun)
	processRuns = func(runs []WordRun) {
		for i := range runs {
			r := &runs[i]
			if r.FieldInstr != "" {
				if val, matched := docxApplyMergeFieldInstr(r.FieldInstr, rec); matched {
					r.Text = val
					r.FieldInstr = ""
					r.FieldFormat = ""
				}
			}
			if r.SDT != nil {
				processRuns(r.SDT.Runs)
				docxMergeFieldsInBlocks(r.SDT.Blocks, rec)
			}
			if r.Shape != nil {
				docxMergeFieldsInBlocks(r.Shape.Blocks, rec)
				for pi := range r.Shape.Paragraphs {
					processRuns(r.Shape.Paragraphs[pi].Runs)
				}
				for _, ch := range r.Shape.Children {
					if ch != nil {
						docxMergeFieldsInBlocks(ch.Blocks, rec)
						for pi := range ch.Paragraphs {
							processRuns(ch.Paragraphs[pi].Runs)
						}
					}
				}
			}
		}
	}
	for i := range blocks {
		blk := &blocks[i]
		switch blk.Kind {
		case "paragraph":
			if blk.Paragraph != nil {
				processRuns(blk.Paragraph.Runs)
			}
		case "table":
			if blk.Table != nil {
				for ri := range blk.Table.Rows {
					for ci := range blk.Table.Rows[ri].Cells {
						docxMergeFieldsInBlocks(blk.Table.Rows[ri].Cells[ci].Blocks, rec)
					}
				}
			}
		case "sdt":
			if blk.SDT != nil {
				docxMergeFieldsInBlocks(blk.SDT.Blocks, rec)
				processRuns(blk.SDT.Runs)
			}
		}
	}
}

// docxRemapBlocksIDs 递归重映射块流内的列表ID、批注ID、脚注尾注ID与书签名（供AppendDocument无冲突合并使用）
// 入参: blocks 块流切片, listMap 列表ID映射, cmtMap 批注ID映射, fnMap 脚注ID映射, enMap 尾注ID映射, bmMap 书签名映射
func docxRemapBlocksIDs(blocks []WordBlock, listMap, cmtMap, fnMap, enMap map[int]int, bmMap map[string]string) {
	remapInts := func(ids []int, m map[int]int) []int {
		if len(ids) == 0 || len(m) == 0 {
			return ids
		}
		out := make([]int, len(ids))
		for i, id := range ids {
			if nid, ok := m[id]; ok {
				out[i] = nid
			} else {
				out[i] = id
			}
		}
		return out
	}
	remapBMs := func(names []string) []string {
		if len(names) == 0 || len(bmMap) == 0 {
			return names
		}
		out := make([]string, len(names))
		for i, nm := range names {
			if nn, ok := bmMap[nm]; ok {
				out[i] = nn
			} else {
				out[i] = nm
			}
		}
		return out
	}
	var remapRuns func(runs []WordRun)
	remapRuns = func(runs []WordRun) {
		for i := range runs {
			r := &runs[i]
			r.CommentIDs = remapInts(r.CommentIDs, cmtMap)
			r.BookmarkNames = remapBMs(r.BookmarkNames)
			if r.FootnoteID > 0 {
				if nid, ok := fnMap[r.FootnoteID]; ok {
					r.FootnoteID = nid
				}
			}
			if r.EndnoteID > 0 {
				if nid, ok := enMap[r.EndnoteID]; ok {
					r.EndnoteID = nid
				}
			}
			if strings.HasPrefix(r.LinkURI, "#") {
				anc := strings.TrimPrefix(r.LinkURI, "#")
				if nn, ok := bmMap[anc]; ok {
					r.LinkURI = "#" + nn
				}
			}
			if r.FieldInstr != "" && len(bmMap) > 0 {
				toks := docxTokenizeFieldInstr(r.FieldInstr)
				if len(toks) >= 2 && (strings.EqualFold(toks[0], "PAGEREF") || strings.EqualFold(toks[0], "REF") || strings.EqualFold(toks[0], "HYPERLINK")) {
					if nn, ok := bmMap[toks[1]]; ok {
						r.FieldInstr = strings.Replace(r.FieldInstr, toks[1], nn, 1)
					}
				}
			}
			if r.SDT != nil {
				remapRuns(r.SDT.Runs)
				docxRemapBlocksIDs(r.SDT.Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
			}
			if r.Shape != nil {
				var remapShape func(sh *WordShape)
				remapShape = func(sh *WordShape) {
					if sh == nil {
						return
					}
					docxRemapBlocksIDs(sh.Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
					for pi := range sh.Paragraphs {
						sh.Paragraphs[pi].CommentIDs = remapInts(sh.Paragraphs[pi].CommentIDs, cmtMap)
						sh.Paragraphs[pi].Bookmarks = remapBMs(sh.Paragraphs[pi].Bookmarks)
						remapRuns(sh.Paragraphs[pi].Runs)
					}
					for _, ch := range sh.Children {
						remapShape(ch)
					}
				}
				remapShape(r.Shape)
			}
		}
	}
	for i := range blocks {
		blk := &blocks[i]
		switch blk.Kind {
		case "paragraph":
			if blk.Paragraph != nil {
				p := blk.Paragraph
				if p.ListID > 0 {
					if nid, ok := listMap[p.ListID]; ok {
						p.ListID = nid
					}
				}
				p.CommentIDs = remapInts(p.CommentIDs, cmtMap)
				p.Bookmarks = remapBMs(p.Bookmarks)
				remapRuns(p.Runs)
			}
		case "table":
			if blk.Table != nil {
				for ri := range blk.Table.Rows {
					for ci := range blk.Table.Rows[ri].Cells {
						docxRemapBlocksIDs(blk.Table.Rows[ri].Cells[ci].Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
					}
				}
			}
		case "sdt":
			if blk.SDT != nil {
				docxRemapBlocksIDs(blk.SDT.Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
				remapRuns(blk.SDT.Runs)
			}
		}
	}
}

// docxCollectBookmarksInBlocks 收集块流中段落、Run、SDT与形状文本框携带的全部书签名集合
// 入参: blocks 块流切片, out 目标书签名集合
func docxCollectBookmarksInBlocks(blocks []WordBlock, out map[string]bool) {
	var collectRuns func(runs []WordRun)
	var collectShape func(sh *WordShape)
	collectShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		docxCollectBookmarksInBlocks(sh.Blocks, out)
		for pi := range sh.Paragraphs {
			for _, bm := range sh.Paragraphs[pi].Bookmarks {
				if bm != "" {
					out[bm] = true
				}
			}
			collectRuns(sh.Paragraphs[pi].Runs)
		}
		for _, ch := range sh.Children {
			collectShape(ch)
		}
	}
	collectRuns = func(runs []WordRun) {
		for _, r := range runs {
			for _, bm := range r.BookmarkNames {
				if bm != "" {
					out[bm] = true
				}
			}
			if r.SDT != nil {
				collectRuns(r.SDT.Runs)
				docxCollectBookmarksInBlocks(r.SDT.Blocks, out)
			}
			if r.Shape != nil {
				collectShape(r.Shape)
			}
		}
	}
	for i := range blocks {
		blk := &blocks[i]
		switch blk.Kind {
		case "paragraph":
			if blk.Paragraph != nil {
				for _, bm := range blk.Paragraph.Bookmarks {
					if bm != "" {
						out[bm] = true
					}
				}
				collectRuns(blk.Paragraph.Runs)
			}
		case "table":
			if blk.Table != nil {
				for ri := range blk.Table.Rows {
					for ci := range blk.Table.Rows[ri].Cells {
						docxCollectBookmarksInBlocks(blk.Table.Rows[ri].Cells[ci].Blocks, out)
					}
				}
			}
		case "sdt":
			if blk.SDT != nil {
				collectRuns(blk.SDT.Runs)
				docxCollectBookmarksInBlocks(blk.SDT.Blocks, out)
			}
		}
	}
}

// docxCollectDocumentBookmarks 收集整份文档正文、全部页眉页脚及脚注尾注批注中的书签名集合
// 入参: d 目标文档指针, out 书签名集合
func docxCollectDocumentBookmarks(d *WordDocument, out map[string]bool) {
	if d == nil {
		return
	}
	for _, bm := range d.Bookmarks {
		if bm.Name != "" {
			out[bm.Name] = true
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		docxCollectBookmarksInBlocks(sec.Blocks, out)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				docxCollectBookmarksInBlocks(hf.Blocks, out)
			}
		}
	}
	for i := range d.Footnotes {
		docxCollectBookmarksInBlocks(d.Footnotes[i].Blocks, out)
	}
	for i := range d.Endnotes {
		docxCollectBookmarksInBlocks(d.Endnotes[i].Blocks, out)
	}
	for i := range d.Comments {
		docxCollectBookmarksInBlocks(d.Comments[i].Blocks, out)
	}
}

// docxMergeDocContent 将源文档克隆体的节、脚注、尾注、批注与书签重编号合并追加至目标文档（无ID与书签冲突）
// 入参: dst 目标文档指针, cp 待合并的源文档克隆体指针, listMap 列表ID映射表, breakOnContinuous 首节为continuous时是否强制分页
func docxMergeDocContent(dst, cp *WordDocument, listMap map[int]int, breakOnContinuous bool) {
	maxFN := 0
	for _, n := range dst.Footnotes {
		if n.ID > maxFN {
			maxFN = n.ID
		}
	}
	fnMap := make(map[int]int, len(cp.Footnotes))
	for i := range cp.Footnotes {
		oldID := cp.Footnotes[i].ID
		maxFN++
		cp.Footnotes[i].ID = maxFN
		if oldID > 0 {
			fnMap[oldID] = maxFN
		}
	}
	maxEN := 0
	for _, n := range dst.Endnotes {
		if n.ID > maxEN {
			maxEN = n.ID
		}
	}
	enMap := make(map[int]int, len(cp.Endnotes))
	for i := range cp.Endnotes {
		oldID := cp.Endnotes[i].ID
		maxEN++
		cp.Endnotes[i].ID = maxEN
		if oldID > 0 {
			enMap[oldID] = maxEN
		}
	}
	maxCmt := -1
	usedParaIDs := make(map[string]bool, len(dst.Comments))
	for _, c := range dst.Comments {
		if c.ID > maxCmt {
			maxCmt = c.ID
		}
		if c.ParaID != "" {
			usedParaIDs[strings.ToUpper(strings.TrimSpace(c.ParaID))] = true
		}
	}
	if maxCmt < 0 {
		maxCmt = 0
	}
	cmtMap := make(map[int]int, len(cp.Comments))
	paraIDMap := make(map[string]string, len(cp.Comments))
	nextParaSeq := uint32(0x20000001 + len(dst.Comments)*16)
	for i := range cp.Comments {
		oldID := cp.Comments[i].ID
		maxCmt++
		cp.Comments[i].ID = maxCmt
		if oldID >= 0 {
			cmtMap[oldID] = maxCmt
		}
		oldPID := strings.ToUpper(strings.TrimSpace(cp.Comments[i].ParaID))
		if oldPID != "" && usedParaIDs[oldPID] {
			for {
				cand := docxFormatParaID(nextParaSeq)
				nextParaSeq++
				if nextParaSeq == 0 {
					nextParaSeq = 1
				}
				if !usedParaIDs[cand] {
					usedParaIDs[cand] = true
					paraIDMap[oldPID] = cand
					cp.Comments[i].ParaID = cand
					break
				}
			}
		} else if oldPID != "" {
			usedParaIDs[oldPID] = true
		}
	}
	for i := range cp.Comments {
		pp := strings.ToUpper(strings.TrimSpace(cp.Comments[i].ParentParaID))
		if np, ok := paraIDMap[pp]; ok {
			cp.Comments[i].ParentParaID = np
		}
	}
	usedBMs := make(map[string]bool, len(dst.Bookmarks))
	docxCollectDocumentBookmarks(dst, usedBMs)
	otherBMs := make(map[string]bool, len(cp.Bookmarks))
	docxCollectDocumentBookmarks(cp, otherBMs)
	bmMap := make(map[string]string)
	for nm := range otherBMs {
		if usedBMs[nm] {
			for k := 2; ; k++ {
				cand := nm + "_" + strconv.Itoa(k)
				if !usedBMs[cand] && !otherBMs[cand] {
					usedBMs[cand] = true
					bmMap[nm] = cand
					break
				}
			}
		} else {
			usedBMs[nm] = true
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for si, sec := range cp.Sections {
		if sec == nil {
			continue
		}
		docxRemapBlocksIDs(sec.Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				docxRemapBlocksIDs(hf.Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
			}
		}
		if len(dst.Sections) > 0 && si == 0 && (sec.SectionType == "" || (breakOnContinuous && strings.EqualFold(sec.SectionType, "continuous"))) {
			sec.SectionType = "nextPage"
		}
		dst.Sections = append(dst.Sections, sec)
	}
	for i := range cp.Footnotes {
		docxRemapBlocksIDs(cp.Footnotes[i].Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
		dst.Footnotes = append(dst.Footnotes, cp.Footnotes[i])
	}
	for i := range cp.Endnotes {
		docxRemapBlocksIDs(cp.Endnotes[i].Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
		dst.Endnotes = append(dst.Endnotes, cp.Endnotes[i])
	}
	for i := range cp.Comments {
		docxRemapBlocksIDs(cp.Comments[i].Blocks, listMap, cmtMap, fnMap, enMap, bmMap)
		dst.Comments = append(dst.Comments, cp.Comments[i])
	}
	for _, bm := range cp.Bookmarks {
		if nn, ok := bmMap[bm.Name]; ok {
			bm.Name = nn
		}
		dst.Bookmarks = append(dst.Bookmarks, bm)
	}
}

// docxIsWatermarkRun 判断单个Run是否为由SetWatermark或Word标准生成的水印对象
// 入参: r 文本片段对象
// 返回: bool 是否为水印Run
func docxIsWatermarkRun(r WordRun) bool {
	if r.VML != nil && len(r.VML.RawXML) > 0 {
		raw := string(r.VML.RawXML)
		if strings.Contains(raw, "PowerPlusWaterMarkObject") || strings.Contains(raw, "WordPictureWatermark") {
			return true
		}
	}
	if r.Image != nil && r.Image.BehindDoc && strings.HasPrefix(r.Image.Alt, "WordPictureWatermark") {
		return true
	}
	return false
}

// docxStripWatermarkBlocks 从页眉块流中移除所有水印Run及因移除水印而变空的段落
// 入参: blocks 原始块流切片
// 返回: []WordBlock 移除水印后的块流切片
func docxStripWatermarkBlocks(blocks []WordBlock) []WordBlock {
	if len(blocks) == 0 {
		return blocks
	}
	out := make([]WordBlock, 0, len(blocks))
	for _, blk := range blocks {
		if blk.Kind == "paragraph" && blk.Paragraph != nil {
			p := blk.Paragraph
			hasWM := false
			for _, r := range p.Runs {
				if docxIsWatermarkRun(r) {
					hasWM = true
					break
				}
			}
			if !hasWM {
				out = append(out, blk)
				continue
			}
			kept := make([]WordRun, 0, len(p.Runs))
			for _, r := range p.Runs {
				if !docxIsWatermarkRun(r) {
					kept = append(kept, r)
				}
			}
			if len(kept) == 0 && p.MathPara == nil && p.ListLabel == "" {
				continue
			}
			p.Runs = kept
		}
		out = append(out, blk)
	}
	return out
}

// docxSplitParagraphByPlaceholder 按占位符将单个段落切分为前缀段落与后缀段落（保留原始段落与Run样式）
// 入参: p 原始段落指针, placeholder 占位符字符串
// 返回: *WordParagraph 前缀段落（为空则nil）, *WordParagraph 后缀段落（为空则nil）, bool 是否命中占位符
func docxSplitParagraphByPlaceholder(p *WordParagraph, placeholder string) (*WordParagraph, *WordParagraph, bool) {
	if p == nil || placeholder == "" {
		return nil, nil, false
	}
	var sb strings.Builder
	type runSpan struct {
		idx   int
		start int
		end   int
	}
	spans := make([]runSpan, 0, len(p.Runs))
	for i, r := range p.Runs {
		st := sb.Len()
		if r.Text != "" {
			sb.WriteString(r.Text)
		}
		spans = append(spans, runSpan{idx: i, start: st, end: sb.Len()})
	}
	full := sb.String()
	pos := strings.Index(full, placeholder)
	if pos < 0 {
		return nil, nil, false
	}
	endPos := pos + len(placeholder)
	var preRuns, sufRuns []WordRun
	for _, sp := range spans {
		r := p.Runs[sp.idx]
		if sp.start == sp.end {
			if sp.start <= pos {
				preRuns = append(preRuns, docxCloneRun(r))
			} else {
				sufRuns = append(sufRuns, docxCloneRun(r))
			}
			continue
		}
		if sp.end <= pos {
			preRuns = append(preRuns, docxCloneRun(r))
		} else if sp.start >= endPos {
			sufRuns = append(sufRuns, docxCloneRun(r))
		} else {
			if pos > sp.start {
				pr := docxCloneRun(r)
				pr.Text = r.Text[:pos-sp.start]
				preRuns = append(preRuns, pr)
			}
			if endPos < sp.end {
				sr := docxCloneRun(r)
				sr.Text = r.Text[endPos-sp.start:]
				sufRuns = append(sufRuns, sr)
			}
		}
	}
	var preP, sufP *WordParagraph
	if len(preRuns) > 0 {
		hasContent := false
		for _, r := range preRuns {
			if strings.TrimSpace(r.Text) != "" || r.Image != nil || r.Shape != nil || r.Chart != nil || r.Math != nil || r.VML != nil {
				hasContent = true
				break
			}
		}
		if hasContent {
			cp := docxCloneParagraph(p)
			cp.Runs = preRuns
			preP = cp
		}
	}
	if len(sufRuns) > 0 {
		hasContent := false
		for _, r := range sufRuns {
			if strings.TrimSpace(r.Text) != "" || r.Image != nil || r.Shape != nil || r.Chart != nil || r.Math != nil || r.VML != nil {
				hasContent = true
				break
			}
		}
		if hasContent {
			cp := docxCloneParagraph(p)
			cp.Runs = sufRuns
			sufP = cp
		}
	}
	return preP, sufP, true
}

// docxReplacePlaceholderInBlockSlice 递归将块切片中命中占位符的段落替换为指定块序列
// 入参: blocks 原始块切片, placeholder 占位符字符串, replacement 待插入块切片
// 返回: []WordBlock 替换后的块切片, int 命中次数
func docxReplacePlaceholderInBlockSlice(blocks []WordBlock, placeholder string, replacement []WordBlock) ([]WordBlock, int) {
	if len(blocks) == 0 || placeholder == "" {
		return blocks, 0
	}
	total := 0
	out := make([]WordBlock, 0, len(blocks))
	for _, blk := range blocks {
		switch blk.Kind {
		case "paragraph":
			if blk.Paragraph != nil {
				cur := blk.Paragraph
				matchedAny := false
				var acc []WordBlock
				for {
					pre, suf, ok := docxSplitParagraphByPlaceholder(cur, placeholder)
					if !ok {
						if matchedAny && cur != nil {
							acc = append(acc, WordBlock{Kind: "paragraph", Paragraph: cur})
						}
						break
					}
					matchedAny = true
					total++
					if pre != nil {
						acc = append(acc, WordBlock{Kind: "paragraph", Paragraph: pre})
					}
					acc = append(acc, docxCloneBlocks(replacement)...)
					if suf == nil {
						cur = nil
						break
					}
					cur = suf
				}
				if matchedAny {
					out = append(out, acc...)
					continue
				}
			}
			out = append(out, blk)
		case "table":
			if blk.Table != nil {
				for ri := range blk.Table.Rows {
					for ci := range blk.Table.Rows[ri].Cells {
						nb, cnt := docxReplacePlaceholderInBlockSlice(blk.Table.Rows[ri].Cells[ci].Blocks, placeholder, replacement)
						blk.Table.Rows[ri].Cells[ci].Blocks = nb
						total += cnt
					}
				}
			}
			out = append(out, blk)
		case "sdt":
			if blk.SDT != nil {
				nb, cnt := docxReplacePlaceholderInBlockSlice(blk.SDT.Blocks, placeholder, replacement)
				blk.SDT.Blocks = nb
				total += cnt
			}
			out = append(out, blk)
		default:
			out = append(out, blk)
		}
	}
	return out, total
}

// SetHeader 设置当前节富块页眉，kind合法值为"default"（常规页）/"first"（首页）/"even"（偶数页），缺省或未知值按"default"处理；传入nil将显式断开与前一节的页眉链接
// 入参: kind 页眉类型标识, hf 页眉内容指针
func (s *WordSection) SetHeader(kind string, hf *WordHeaderFooter) {
	if s == nil {
		return
	}
	switch strings.ToLower(strings.TrimSpace(kind)) {
	case "first":
		s.FirstHeader = hf
		s.firstHeaderUnlinked = hf == nil
		if hf != nil {
			s.DifferentFirst = true
		}
	case "even":
		s.EvenHeader = hf
		s.evenHeaderUnlinked = hf == nil
		if hf != nil {
			s.DifferentOddEven = true
		}
	default:
		s.Header = hf
		s.headerUnlinked = hf == nil
	}
}

// SetFooter 设置当前节富块页脚，kind合法值为"default"（常规页）/"first"（首页）/"even"（偶数页），缺省或未知值按"default"处理；传入nil将显式断开与前一节的页脚链接
// 入参: kind 页脚类型标识, hf 页脚内容指针
func (s *WordSection) SetFooter(kind string, hf *WordHeaderFooter) {
	if s == nil {
		return
	}
	switch strings.ToLower(strings.TrimSpace(kind)) {
	case "first":
		s.FirstFooter = hf
		s.firstFooterUnlinked = hf == nil
		if hf != nil {
			s.DifferentFirst = true
		}
	case "even":
		s.EvenFooter = hf
		s.evenFooterUnlinked = hf == nil
		if hf != nil {
			s.DifferentOddEven = true
		}
	default:
		s.Footer = hf
		s.footerUnlinked = hf == nil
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
		return nil, fmt.Errorf("%w: section index %d out of range [0,%d]", ErrOutOfRange, idx, len(d.Sections))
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
		return fmt.Errorf("%w: section index %d out of range [0,%d)", ErrOutOfRange, idx, len(d.Sections))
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
		return nil, fmt.Errorf("%w: section index %d out of range [0,%d)", ErrOutOfRange, idx, len(d.Sections))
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
	if d.modifiedStyles == nil {
		d.modifiedStyles = make(map[string]bool)
	}
	d.modifiedStyles[def.ID] = true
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
		return 0, fmt.Errorf("%w: parent comment %d", ErrNotFound, parentID)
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
	return fmt.Errorf("%w: comment %d", ErrNotFound, id)
}

// DeleteComment 按ID删除批注并同步清理全文档段落与Run上的批注范围引用
// 入参: id 待删除批注ID
// 返回: error 空文档或批注不存在错误
func (d *WordDocument) DeleteComment(id int) error {
	if d == nil {
		return ErrNilArgument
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
	if !found {
		return fmt.Errorf("%w: comment %d", ErrNotFound, id)
	}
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
	return nil
}

// collectTOCHeadingsWithSpec 按TOC开关规格收集目录条目、自动绑定唯一书签并调用真实排版引擎计算精确页码
// 入参: spec TOC开关规格（支持\o、\t、\f、\n与\c）
// 返回: []docxTOCHeadingEntry 目录条目切片
func (d *WordDocument) collectTOCHeadingsWithSpec(spec docxTOCSwitchSpec) []docxTOCHeadingEntry {
	return d.collectTOCHeadingsWithPages(spec, nil, true)
}

// collectTOCHeadingsWithPages 按TOC开关规格收集目录条目并使用外部预计算页码映射或内部Layout填充精确页码
// 入参: spec TOC开关规格, precomputedPages 可选预计算书签1基页码表, runLayout 无预计算页码时是否调用Layout算页, opts 可选布局ReaderOption
// 返回: []docxTOCHeadingEntry 目录条目切片
func (d *WordDocument) collectTOCHeadingsWithPages(spec docxTOCSwitchSpec, precomputedPages map[string]int, runLayout bool, opts ...ReaderOption) []docxTOCHeadingEntry {
	if d == nil {
		return nil
	}
	styleNameByID := make(map[string]string, len(d.Styles))
	for _, st := range d.Styles {
		if st.ID != "" && st.Name != "" {
			styleNameByID[strings.ToLower(st.ID)] = strings.ToLower(st.Name)
		}
	}
	usedBM := make(map[string]bool, len(d.Bookmarks))
	for _, bm := range d.Bookmarks {
		if bm.Name != "" {
			usedBM[bm.Name] = true
		}
	}
	for _, sec := range d.Sections {
		if sec != nil {
			docxCollectBookmarksInBlocks(sec.Blocks, usedBM)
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
	ensureParaBM := func(p *WordParagraph, fallbackPage int) string {
		for _, existing := range p.Bookmarks {
			if strings.HasPrefix(existing, "_Toc") {
				return existing
			}
		}
		if len(p.Bookmarks) > 0 && p.Bookmarks[0] != "" {
			return p.Bookmarks[0]
		}
		bmName := allocBM()
		p.Bookmarks = append(p.Bookmarks, bmName)
		d.Bookmarks = append(d.Bookmarks, WordBookmark{Name: bmName, Page: max(fallbackPage-1, 0)})
		return bmName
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
					isBareTOC := false
					for _, r := range p.Runs {
						if strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "TOC") {
							isBareTOC = true
							break
						}
					}
					if !isBareTOC {
						if spec.seqLabel != "" && docxParagraphHasSEQLabel(p, spec.seqLabel) {
							txt := strings.TrimSpace(docxParagraphPlainText(p))
							if txt != "" {
								bmName := ensureParaBM(p, curPage)
								omit := spec.omitAllPages || (spec.omitPageMin > 0 && 1 >= spec.omitPageMin && 1 <= spec.omitPageMax)
								entries = append(entries, docxTOCHeadingEntry{title: txt, level: 1, bookmark: bmName, page: curPage, omitPage: omit})
							}
						}
						if spec.useTC {
							for _, r := range p.Runs {
								if tcTitle, tcType, tcLvl, tcOmit, ok := docxParseTCField(r.FieldInstr); ok {
									if spec.tcType == "" || strings.EqualFold(spec.tcType, tcType) {
										bmName := ensureParaBM(p, curPage)
										omit := tcOmit || spec.omitAllPages || (spec.omitPageMin > 0 && tcLvl >= spec.omitPageMin && tcLvl <= spec.omitPageMax)
										entries = append(entries, docxTOCHeadingEntry{title: tcTitle, level: tcLvl, bookmark: bmName, page: curPage, omitPage: omit})
									}
								}
							}
						}
						lvl := 0
						if spec.maxLevel > 0 {
							hl := docxParagraphHeadingLevel(p)
							if hl >= max(spec.minLevel, 1) && hl <= spec.maxLevel {
								lvl = hl
							}
						}
						if lvl == 0 && len(spec.customStyles) > 0 && p.StyleID != "" {
							sidLow := strings.ToLower(strings.TrimSpace(p.StyleID))
							if cl, ok := spec.customStyles[sidLow]; ok {
								lvl = cl
							} else if sName, ok := styleNameByID[sidLow]; ok {
								if cl, ok2 := spec.customStyles[sName]; ok2 {
									lvl = cl
								}
							}
						}
						if lvl >= 1 && lvl <= 9 {
							txt := strings.TrimSpace(docxParagraphPlainText(p))
							if txt != "" {
								bmName := ensureParaBM(p, curPage)
								omit := spec.omitAllPages || (spec.omitPageMin > 0 && lvl >= spec.omitPageMin && lvl <= spec.omitPageMax)
								entries = append(entries, docxTOCHeadingEntry{
									title:    txt,
									level:    lvl,
									bookmark: bmName,
									page:     curPage,
									omitPage: omit,
								})
							}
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
	if len(entries) > 0 {
		bmPage := precomputedPages
		if bmPage == nil && runLayout {
			layoutDoc := docxCloneDocument(d)
			if _, err := layoutDoc.Layout(context.Background(), opts...); err == nil {
				bmPage = make(map[string]int, len(layoutDoc.Bookmarks))
				for _, bm := range layoutDoc.Bookmarks {
					if bm.Name != "" {
						bmPage[bm.Name] = bm.Page + 1
					}
				}
			}
		}
		if len(bmPage) > 0 {
			for i := range entries {
				if pg, ok := bmPage[entries[i].bookmark]; ok && pg >= 1 {
					entries[i].page = pg
				}
			}
			for i := range d.Bookmarks {
				if pg, ok := bmPage[d.Bookmarks[i].Name]; ok && pg >= 1 {
					d.Bookmarks[i].Page = pg - 1
				}
			}
		}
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
	d.UpdateFieldsOnOpen = true
	sec := d.docxEnsureLastSection()
	availW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight-sec.Gutter)
	instr := `TOC \o "1-` + strconv.Itoa(maxLevel) + `" \h \z \u`
	spec := docxParseTOCSwitches(instr, maxLevel)
	entries := d.collectTOCHeadingsWithSpec(spec)
	tocBlocks := docxBuildTOCCacheBlocksWithSpec(entries, title, spec, availW)
	sdt := &WordSDT{
		Tag:       "TOC",
		Alias:     "Table of Contents",
		Type:      "richText",
		Blocks:    tocBlocks,
		isTOC:     true,
		tocTitle:  title,
		tocMaxLvl: maxLevel,
		tocInstr:  instr,
	}
	sec.Blocks = append(sec.Blocks, WordBlock{Kind: "sdt", SDT: sdt})
	d.SDTs = append(d.SDTs, sdt)
	if len(sdt.Blocks) > 0 && sdt.Blocks[len(sdt.Blocks)-1].Paragraph != nil {
		return sdt.Blocks[len(sdt.Blocks)-1].Paragraph
	}
	return nil
}

// UpdateTOC 刷新文档中全部TOC目录内容控件与裸TOC域的标题、书签超链接与真实排版页码缓存
// 入参: maxLevel 最大收录标题级别，非正数沿用各TOC自身配置与域开关
func (d *WordDocument) UpdateTOC(maxLevel int) {
	d.updateTOCWithPages(maxLevel, nil, true)
}

// updateTOCWithPages 使用预计算页码或实时排版刷新文档中全部TOC内容控件与裸TOC域并返回目录页码签名
// 入参: maxLevel 最大收录标题级别, precomputedPages 可选预计算书签页码表, runLayout 无预计算页码时是否调用Layout, opts 可选布局ReaderOption
// 返回: string 目录页码签名摘要
func (d *WordDocument) updateTOCWithPages(maxLevel int, precomputedPages map[string]int, runLayout bool, opts ...ReaderOption) string {
	if d == nil {
		return ""
	}
	var sig strings.Builder
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		availW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight-sec.Gutter)
		newBlocks := make([]WordBlock, 0, len(sec.Blocks))
		for i := 0; i < len(sec.Blocks); i++ {
			blk := sec.Blocks[i]
			if blk.Kind == "sdt" && blk.SDT != nil && blk.SDT.isTOC {
				lvl := maxLevel
				if lvl <= 0 {
					lvl = blk.SDT.tocMaxLvl
				}
				if lvl <= 0 {
					lvl = 3
				}
				instr := blk.SDT.tocInstr
				if maxLevel > 0 && instr == "" {
					instr = `TOC \o "1-` + strconv.Itoa(lvl) + `" \h \z \u`
				}
				spec := docxParseTOCSwitches(instr, lvl)
				entries := d.collectTOCHeadingsWithPages(spec, precomputedPages, runLayout, opts...)
				for _, ent := range entries {
					sig.WriteString(ent.bookmark)
					sig.WriteByte('=')
					sig.WriteString(strconv.Itoa(ent.page))
					sig.WriteByte(';')
				}
				blk.SDT.Blocks = docxBuildTOCCacheBlocksWithSpec(entries, blk.SDT.tocTitle, spec, availW)
				newBlocks = append(newBlocks, blk)
				continue
			}
			if blk.Kind == "paragraph" && blk.Paragraph != nil {
				bareInstr := ""
				for _, r := range blk.Paragraph.Runs {
					if strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "TOC") {
						bareInstr = strings.TrimSpace(r.FieldInstr)
						break
					}
				}
				if bareInstr != "" {
					endIdx := i
					for j := i + 1; j < len(sec.Blocks); j++ {
						if sec.Blocks[j].Kind != "paragraph" || sec.Blocks[j].Paragraph == nil {
							break
						}
						sid := strings.ToUpper(sec.Blocks[j].Paragraph.StyleID)
						hasEnd := false
						for _, r := range sec.Blocks[j].Paragraph.Runs {
							if r.tocFieldRole == "end" {
								hasEnd = true
								break
							}
						}
						if strings.HasPrefix(sid, "TOC") || hasEnd {
							endIdx = j
							if hasEnd {
								break
							}
							continue
						}
						break
					}
					spec := docxParseTOCSwitches(bareInstr, maxLevel)
					entries := d.collectTOCHeadingsWithPages(spec, precomputedPages, runLayout, opts...)
					for _, ent := range entries {
						sig.WriteString(ent.bookmark)
						sig.WriteByte('=')
						sig.WriteString(strconv.Itoa(ent.page))
						sig.WriteByte(';')
					}
					tocBlks := docxBuildTOCCacheBlocksWithSpec(entries, "", spec, availW)
					newBlocks = append(newBlocks, tocBlks...)
					i = endIdx
					continue
				}
			}
			newBlocks = append(newBlocks, blk)
		}
		sec.Blocks = newBlocks
	}
	return sig.String()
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

// SetHeaderText 设置当前节常规页眉纯文本内容（设置"default"/"first"/"even"富块页眉请使用SetSectionHeader或WordSection.SetHeader）
// 入参: text 页眉纯文本
func (d *WordDocument) SetHeaderText(text string) {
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

// SetFooterText 设置当前节常规页脚纯文本内容（设置"default"/"first"/"even"富块页脚请使用SetSectionFooter或WordSection.SetFooter）
// 入参: text 页脚纯文本
func (d *WordDocument) SetFooterText(text string) {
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

// SetWatermark 在文档所有节及首页/偶数页页眉背景层设置标准Word VML斜向半透明文字水印
// 入参: text 水印文字, color 水印颜色，Alpha为0时使用浅灰默认色, fontSize 水印字号，单位pt，非正数默认54
func (d *WordDocument) SetWatermark(text string, color gfxgo.Color, fontSize float64) {
	if d == nil || text == "" {
		return
	}
	d.SetWatermarkWithOptions(WordWatermarkOptions{
		Text:       text,
		Color:      color,
		FontSize:   fontSize,
		FontFamily: "Calibri",
		Horizontal: false,
	})
}

// SetWatermarkWithOptions 在文档所有节页眉背景层设置文字水印（支持斜向或水平）或图片水印（支持冲蚀与缩放）
// 入参: opts 水印配置项
func (d *WordDocument) SetWatermarkWithOptions(opts WordWatermarkOptions) {
	if d == nil {
		return
	}
	if opts.Image == nil && opts.Text == "" {
		return
	}
	if len(d.Sections) == 0 {
		d.docxEnsureLastSection()
	}
	d.ClearWatermark()
	var makeWMBlock func(sec *WordSection) WordBlock
	if opts.Image != nil && (len(opts.Image.Data) > 0 || len(opts.Image.SVGData) > 0) {
		makeWMBlock = func(sec *WordSection) WordBlock {
			img := docxCloneImage(opts.Image)
			if img.Format == "" && len(img.Data) > 0 {
				img.Format = baseimg.Detect(img.Data)
			}
			if (img.Width <= 0 || img.Height <= 0) && len(img.Data) > 0 {
				if info, err := baseimg.Probe(img.Data); err == nil && info.Width > 0 && info.Height > 0 {
					dpiX, dpiY := info.DPIX, info.DPIY
					if dpiX <= 0 {
						dpiX = 96.0
					}
					if dpiY <= 0 {
						dpiY = 96.0
					}
					img.Width = float64(info.Width) * 72.0 / dpiX
					img.Height = float64(info.Height) * 72.0 / dpiY
				}
			}
			if img.Width <= 0 {
				img.Width = 240.0
			}
			if img.Height <= 0 {
				img.Height = 240.0
			}
			scale := opts.Scale
			if scale <= 0 {
				scale = 1.0
			}
			img.Width *= scale
			img.Height *= scale
			if sec != nil {
				maxW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight)
				if img.Width > maxW {
					s := maxW / img.Width
					img.Width *= s
					img.Height *= s
				}
			}
			img.Inline = false
			img.BehindDoc = true
			img.Wrap = "none"
			img.Alt = "WordPictureWatermark"
			img.Anchor = &WordAnchor{
				RelFromH:       "margin",
				RelFromV:       "margin",
				AlignH:         "center",
				AlignV:         "center",
				BehindDoc:      true,
				AllowOverlap:   true,
				LayoutInCell:   true,
				RelativeHeight: 251657216,
			}
			if opts.Washout {
				if img.ImageEffects == nil {
					img.ImageEffects = &SceneImageEffects{}
				}
				img.ImageEffects.Luminance = 0.70
				img.ImageEffects.Contrast = -0.70
			}
			if opts.Opacity > 0 && opts.Opacity < 0.999 {
				if img.ImageEffects == nil {
					img.ImageEffects = &SceneImageEffects{}
				}
				img.ImageEffects.HasAlphaMod = true
				img.ImageEffects.AlphaModFix = clamp01(opts.Opacity)
			}
			return WordBlock{
				Kind:      "paragraph",
				Paragraph: &WordParagraph{Runs: []WordRun{{Image: img}}},
			}
		}
	} else {
		fontSize := opts.FontSize
		if fontSize <= 0 {
			fontSize = 54.0
		}
		color := opts.Color
		if color.A == 0 {
			color = gfxgo.Color{R: 0.72, G: 0.72, B: 0.72, A: 0.35}
		}
		opVal := clamp01(float64(color.A))
		if opts.Opacity > 0 {
			opVal = clamp01(opts.Opacity)
		}
		fontFam := strings.TrimSpace(opts.FontFamily)
		if fontFam == "" {
			fontFam = "Calibri"
		}
		rotStr := "315"
		if opts.Horizontal {
			rotStr = "0"
		}
		w := math.Max(float64(len([]rune(opts.Text)))*fontSize*1.1, 240.0)
		h := fontSize * 1.6
		hexClr := formatHexRGB(color)
		var vmlBuf bytes.Buffer
		vmlBuf.WriteString(`<w:pict><v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles></v:shapetype><v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s2049" type="#_x0000_t136" style="position:absolute;margin-left:0;margin-top:0;width:`)
		vmlBuf.WriteString(strconv.FormatFloat(w, 'f', 1, 64))
		vmlBuf.WriteString(`pt;height:`)
		vmlBuf.WriteString(strconv.FormatFloat(h, 'f', 1, 64))
		vmlBuf.WriteString(`pt;rotation:`)
		vmlBuf.WriteString(rotStr)
		vmlBuf.WriteString(`;z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin" o:allowincell="f" fillcolor="#`)
		vmlBuf.WriteString(hexClr)
		vmlBuf.WriteString(`" stroked="f"><v:fill opacity="`)
		vmlBuf.WriteString(strconv.FormatFloat(opVal, 'f', 3, 64))
		vmlBuf.WriteString(`"/><v:textpath style="font-family:&quot;`)
		writeXMLEscaped(&vmlBuf, fontFam)
		vmlBuf.WriteString(`&quot;;font-size:`)
		vmlBuf.WriteString(strconv.FormatFloat(fontSize, 'f', 1, 64))
		vmlBuf.WriteString(`pt" string="`)
		writeXMLEscaped(&vmlBuf, opts.Text)
		vmlBuf.WriteString(`"/></v:shape></w:pict>`)
		rawXML := vmlBuf.Bytes()
		sc := newXMLScanner(rawXML)
		var parsedShapes []vmlShape
		for sc.next() {
			if sc.kind == xmlStart && sc.isLocal("pict") {
				parsedShapes = parseVMLSubtree(sc, "pict")
				break
			}
		}
		makeWMBlock = func(sec *WordSection) WordBlock {
			vml := &WordVML{
				RawXML:    bytes.Clone(rawXML),
				Inline:    false,
				Width:     w,
				Height:    h,
				BehindDoc: true,
				shapes:    append([]vmlShape(nil), parsedShapes...),
			}
			return WordBlock{
				Kind:      "paragraph",
				Paragraph: &WordParagraph{Runs: []WordRun{{VML: vml}}},
			}
		}
	}
	seen := make(map[*WordHeaderFooter]bool)
	attach := func(sec *WordSection, slot **WordHeaderFooter) {
		if *slot == nil {
			*slot = &WordHeaderFooter{Blocks: []WordBlock{makeWMBlock(sec)}}
			seen[*slot] = true
			return
		}
		if seen[*slot] {
			return
		}
		seen[*slot] = true
		(*slot).Blocks = append([]WordBlock{makeWMBlock(sec)}, (*slot).Blocks...)
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		attach(sec, &sec.Header)
		if sec.DifferentFirst || sec.FirstHeader != nil {
			attach(sec, &sec.FirstHeader)
		}
		if sec.DifferentOddEven || sec.EvenHeader != nil {
			attach(sec, &sec.EvenHeader)
		}
	}
}

// SetImageWatermark 在文档所有节页眉背景层设置居中图片水印并可选启用冲蚀淡化效果
// 入参: img 水印图像定义, washout 是否启用冲蚀淡化效果
func (d *WordDocument) SetImageWatermark(img WordImage, washout bool) {
	if d == nil {
		return
	}
	cp := img
	d.SetWatermarkWithOptions(WordWatermarkOptions{
		Image:   &cp,
		Washout: washout,
	})
}

// ClearWatermark 清除文档全部节及首页/偶数页页眉中的文字水印与图片水印对象
func (d *WordDocument) ClearWatermark() {
	if d == nil {
		return
	}
	seen := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.FirstHeader, sec.EvenHeader} {
			if hf != nil && !seen[hf] {
				seen[hf] = true
				hf.Blocks = docxStripWatermarkBlocks(hf.Blocks)
			}
		}
	}
}

// ExecuteMailMerge 按记录切片执行标准邮件合并，将全部MERGEFIELD域替换为对应记录值并在记录间插入分节符生成新文档
// 入参: records 待合并的数据记录切片，每条记录为字段名至字段值的映射
// 返回: *WordDocument 合并生成的新文档实例, error 空文档错误
func (d *WordDocument) ExecuteMailMerge(records []map[string]string) (*WordDocument, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if len(records) == 0 {
		return docxCloneDocument(d), nil
	}
	out := docxCloneDocument(d)
	out.Sections = nil
	out.SDTs = nil
	out.Comments = nil
	out.Footnotes = nil
	out.Endnotes = nil
	out.Bookmarks = nil
	for ri, rec := range records {
		partDoc := docxCloneDocument(d)
		seenHF := make(map[*WordHeaderFooter]bool)
		for _, sec := range partDoc.Sections {
			if sec == nil {
				continue
			}
			docxMergeFieldsInBlocks(sec.Blocks, rec)
			for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
				if hf != nil && !seenHF[hf] {
					seenHF[hf] = true
					docxMergeFieldsInBlocks(hf.Blocks, rec)
				}
			}
		}
		for i := range partDoc.Comments {
			docxMergeFieldsInBlocks(partDoc.Comments[i].Blocks, rec)
		}
		for i := range partDoc.Footnotes {
			docxMergeFieldsInBlocks(partDoc.Footnotes[i].Blocks, rec)
		}
		for i := range partDoc.Endnotes {
			docxMergeFieldsInBlocks(partDoc.Endnotes[i].Blocks, rec)
		}
		if ri == 0 {
			for _, sec := range partDoc.Sections {
				if sec != nil {
					out.Sections = append(out.Sections, sec)
				}
			}
			out.Footnotes = append(out.Footnotes, partDoc.Footnotes...)
			out.Endnotes = append(out.Endnotes, partDoc.Endnotes...)
			out.Comments = append(out.Comments, partDoc.Comments...)
			out.Bookmarks = append(out.Bookmarks, partDoc.Bookmarks...)
		} else {
			docxMergeDocContent(out, partDoc, nil, true)
		}
	}
	out.SDTs = docxCollectAllSDTs(out)
	return out, nil
}

// AppendDocument 将另一WordDocument深度克隆并自动重编号合并样式、列表、批注、书签与脚注尾注追加至当前文档末尾
// 入参: other 待追加的源文档指针
// 返回: error 空参数错误
func (d *WordDocument) AppendDocument(other *WordDocument) error {
	if d == nil || other == nil {
		return ErrNilArgument
	}
	cp := docxCloneDocument(other)
	existStyle := make(map[string]bool, len(d.Styles))
	for _, st := range d.Styles {
		if st.ID != "" {
			existStyle[st.ID] = true
		}
	}
	for _, st := range cp.Styles {
		if st.ID != "" && !existStyle[st.ID] {
			existStyle[st.ID] = true
			d.AddStyle(st)
		}
	}
	maxListID, maxAbsID := 0, -1
	for _, ld := range d.Lists {
		if ld.ID > maxListID {
			maxListID = ld.ID
		}
		if ld.HasAbstractID && ld.AbstractID > maxAbsID {
			maxAbsID = ld.AbstractID
		} else if ld.ID > maxAbsID {
			maxAbsID = ld.ID
		}
	}
	listMap := make(map[int]int, len(cp.Lists))
	absMap := make(map[int]int, len(cp.Lists))
	for i := range cp.Lists {
		oldID := cp.Lists[i].ID
		maxListID++
		cp.Lists[i].ID = maxListID
		if oldID > 0 {
			listMap[oldID] = maxListID
		}
		if cp.Lists[i].HasAbstractID {
			oldAbs := cp.Lists[i].AbstractID
			if newAbs, ok := absMap[oldAbs]; ok {
				cp.Lists[i].AbstractID = newAbs
			} else {
				maxAbsID++
				absMap[oldAbs] = maxAbsID
				cp.Lists[i].AbstractID = maxAbsID
			}
		}
		d.Lists = append(d.Lists, cp.Lists[i])
	}
	docxMergeDocContent(d, cp, listMap, false)
	if len(cp.DocVars) > 0 {
		if d.DocVars == nil {
			d.DocVars = make(map[string]string, len(cp.DocVars))
		}
		for k, v := range cp.DocVars {
			if _, exists := d.DocVars[k]; !exists {
				d.DocVars[k] = v
			}
		}
	}
	existFonts := make(map[string]bool, len(d.EmbeddedFonts))
	for _, ef := range d.EmbeddedFonts {
		existFonts[ef.Family+"|"+ef.Style] = true
	}
	for _, ef := range cp.EmbeddedFonts {
		key := ef.Family + "|" + ef.Style
		if !existFonts[key] {
			existFonts[key] = true
			d.EmbeddedFonts = append(d.EmbeddedFonts, ef)
		}
	}
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// UpdateFields 统一重算全文档内容域、拓扑公式域、富文本IF域、SDT与裸TOC目录及页码域（支持透传布局选项并最多3轮收敛）
// 入参: opts 可选布局ReaderOption（如字体目录或嵌入字体配置）
// 返回: error 空文档或布局错误
func (d *WordDocument) UpdateFields(opts ...ReaderOption) error {
	if d == nil {
		return ErrNilArgument
	}
	allSDTs := docxCollectAllSDTs(d)
	if len(d.CustomXML) > 0 {
		docxSyncSDTsFromCustomXML(allSDTs, d.CustomXML)
	}
	styleNameByID := make(map[string]string, len(d.Styles))
	for _, st := range d.Styles {
		if st.ID != "" && st.Name != "" {
			styleNameByID[strings.ToLower(st.ID)] = strings.ToLower(st.Name)
		}
	}
	collectBMTexts := func() map[string]string {
		bmTexts := make(map[string]string, len(d.bookmarkTexts)+len(d.Bookmarks))
		for k, v := range d.bookmarkTexts {
			bmTexts[k] = v
		}
		var walk func(blks []WordBlock)
		walk = func(blks []WordBlock) {
			for i := range blks {
				blk := &blks[i]
				switch blk.Kind {
				case "paragraph":
					if blk.Paragraph != nil {
						pTxt := docxParagraphPlainText(blk.Paragraph)
						for _, bm := range blk.Paragraph.Bookmarks {
							if bm != "" && pTxt != "" {
								bmTexts[bm] = pTxt
							}
						}
						for _, r := range blk.Paragraph.Runs {
							for _, bm := range r.BookmarkNames {
								if bm != "" && r.Text != "" {
									bmTexts[bm] = r.Text
								}
							}
						}
					}
				case "table":
					if blk.Table != nil {
						for ri := range blk.Table.Rows {
							for ci := range blk.Table.Rows[ri].Cells {
								walk(blk.Table.Rows[ri].Cells[ci].Blocks)
							}
						}
					}
				case "sdt":
					if blk.SDT != nil && !blk.SDT.isTOC {
						walk(blk.SDT.Blocks)
					}
				}
			}
		}
		for _, sec := range d.Sections {
			if sec != nil {
				walk(sec.Blocks)
			}
		}
		return bmTexts
	}
	resolveIfToken := func(tok string, bmTexts map[string]string, bmPages map[string]int, curPage, totalPages, secPages, curSecIdx int) string {
		s := strings.TrimSpace(tok)
		if s == "" {
			return s
		}
		if strings.EqualFold(s, docxFieldPageToken) && curPage > 0 {
			return strconv.Itoa(curPage)
		}
		if strings.EqualFold(s, docxFieldNumPagesToken) && totalPages > 0 {
			return strconv.Itoa(totalPages)
		}
		if strings.EqualFold(s, docxFieldSectionPagesToken) && secPages > 0 {
			return strconv.Itoa(secPages)
		}
		if strings.EqualFold(s, docxFieldSectionToken) && curSecIdx >= 0 {
			return strconv.Itoa(curSecIdx + 1)
		}
		if strings.HasPrefix(s, docxFieldPageRefPrefix) && strings.HasSuffix(s, docxFieldTokenSuffix) {
			bm := strings.TrimSpace(s[len(docxFieldPageRefPrefix) : len(s)-1])
			if pg, ok := bmPages[bm]; ok && pg >= 1 {
				return strconv.Itoa(pg)
			}
		}
		if strings.HasPrefix(s, docxFieldRefPrefix) && strings.HasSuffix(s, docxFieldTokenSuffix) {
			bm := strings.TrimSpace(s[len(docxFieldRefPrefix) : len(s)-1])
			if v, ok := bmTexts[bm]; ok {
				return v
			}
		}
		if v, ok := bmTexts[s]; ok {
			return v
		}
		if d.DocVars != nil {
			if v, ok := d.DocVars[s]; ok {
				return v
			}
		}
		return tok
	}
	evalRichIfRuns := func(runs []WordRun, bmTexts map[string]string, bmPages map[string]int, curPage, totalPages, secPages, curSecIdx int) ([]WordRun, bool) {
		hasRich := false
		for i := range runs {
			if (len(runs[i].IfTrueRuns) > 0 || len(runs[i].IfFalseRuns) > 0) && strings.HasPrefix(strings.ToUpper(strings.TrimSpace(runs[i].FieldInstr)), "IF") {
				hasRich = true
				break
			}
		}
		if !hasRich {
			return runs, false
		}
		changed := false
		out := make([]WordRun, 0, len(runs))
		for i := 0; i < len(runs); {
			r := runs[i]
			if (len(r.IfTrueRuns) > 0 || len(r.IfFalseRuns) > 0) && strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "IF") {
				toks := docxTokenizeFieldInstr(strings.TrimSpace(r.FieldInstr))
				span := r.fieldResultLen
				if span <= 0 {
					span = 1
				}
				if i+span > len(runs) {
					span = len(runs) - i
				}
				if len(toks) >= 4 {
					lhs := resolveIfToken(toks[1], bmTexts, bmPages, curPage, totalPages, secPages, curSecIdx)
					rhs := resolveIfToken(toks[3], bmTexts, bmPages, curPage, totalPages, secPages, curSecIdx)
					if cond, ok := docxEvalIfCond(lhs, toks[2], rhs); ok {
						branch := r.IfFalseRuns
						if cond {
							branch = r.IfTrueRuns
						}
						if len(branch) != span {
							changed = true
						}
						if len(branch) > 0 {
							for bi := range branch {
								if bi < span && runs[i+bi].Text != branch[bi].Text {
									changed = true
								}
								cp := docxCloneRun(branch[bi])
								if bi == 0 {
									cp.FieldInstr = r.FieldInstr
									cp.FieldFormat = r.FieldFormat
									cp.IfTrueRuns = make([]WordRun, len(r.IfTrueRuns))
									for k := range r.IfTrueRuns {
										cp.IfTrueRuns[k] = docxCloneRun(r.IfTrueRuns[k])
									}
									cp.IfFalseRuns = make([]WordRun, len(r.IfFalseRuns))
									for k := range r.IfFalseRuns {
										cp.IfFalseRuns[k] = docxCloneRun(r.IfFalseRuns[k])
									}
									cp.fieldResultLen = len(branch)
								}
								out = append(out, cp)
							}
						} else {
							if r.Text != "" || r.Image != nil {
								changed = true
							}
							cp := docxCloneRun(r)
							cp.Text = ""
							cp.Image = nil
							cp.Shape = nil
							cp.fieldResultLen = 1
							out = append(out, cp)
						}
						i += span
						continue
					}
				}
			}
			out = append(out, r)
			i++
		}
		return out, changed
	}
	evalContentPass := func(words, chars int, bmTexts map[string]string, bmPages map[string]int, totalPages int) {
		seqCounters := make(map[string]int)
		seqResetHeading := make(map[string]int)
		styleLastText := make(map[string]string)
		styleLastLabel := make(map[string]string)
		evalRunContent := func(r *WordRun) {
			raw := strings.TrimSpace(r.FieldInstr)
			if raw == "" || strings.HasPrefix(raw, "=") {
				return
			}
			toks := docxTokenizeFieldInstr(raw)
			if len(toks) == 0 {
				return
			}
			cmd := strings.ToUpper(toks[0])
			switch cmd {
			case "TOC", "PAGE", "NUMPAGES", "PAGEREF", "SECTIONPAGES", "SECTION":
				return
			case "NUMWORDS":
				r.Text = strconv.Itoa(words)
			case "NUMCHARS":
				r.Text = strconv.Itoa(chars)
			case "AUTHOR":
				if d.Properties.Creator != "" {
					r.Text = d.Properties.Creator
				}
			case "TITLE":
				if d.Properties.Title != "" {
					r.Text = d.Properties.Title
				}
			case "SUBJECT":
				if d.Properties.Subject != "" {
					r.Text = d.Properties.Subject
				}
			case "KEYWORDS":
				if d.Properties.Keywords != "" {
					r.Text = d.Properties.Keywords
				}
			case "COMMENTS":
				if d.Properties.Description != "" {
					r.Text = d.Properties.Description
				}
			case "DATE", "TIME":
				fmtSw := ""
				for i := 1; i < len(toks); i++ {
					if strings.EqualFold(toks[i], `\@`) && i+1 < len(toks) {
						fmtSw = toks[i+1]
						break
					}
				}
				r.Text = docxFormatDateField("", fmtSw, cmd == "TIME")
			case "DOCPROPERTY":
				if len(toks) >= 2 {
					if v, ok := docxEvalDocProperty(d.Properties, toks[1]); ok {
						r.Text = v
					}
				}
			case "DOCVARIABLE":
				if len(toks) >= 2 && d.DocVars != nil {
					if v, ok := d.DocVars[toks[1]]; ok {
						r.Text = v
					}
				}
			case "SET":
				if len(toks) >= 3 {
					bmTexts[toks[1]] = toks[2]
					r.Text = ""
				}
			case "REF":
				if len(toks) >= 2 {
					if v, ok := bmTexts[toks[1]]; ok {
						r.Text = v
					}
				}
			case "IF":
				if len(r.IfTrueRuns) == 0 && len(r.IfFalseRuns) == 0 && len(toks) >= 5 {
					lhs := resolveIfToken(toks[1], bmTexts, bmPages, 0, totalPages, 0, -1)
					rhs := resolveIfToken(toks[3], bmTexts, bmPages, 0, totalPages, 0, -1)
					args := append([]string(nil), toks[1:]...)
					args[0] = lhs
					args[2] = rhs
					if res, ok := docxEvalIfField(args); ok {
						r.Text = res
					}
				}
			case "SEQ":
				if len(toks) >= 2 {
					id := strings.ToLower(toks[1])
					repeatCur := false
					hide := false
					hasReset := false
					resetVal := 0
					for i := 2; i < len(toks); i++ {
						switch strings.ToLower(toks[i]) {
						case `\c`:
							repeatCur = true
						case `\h`:
							hide = true
						case `\r`:
							if i+1 < len(toks) {
								if n, err := strconv.Atoi(toks[i+1]); err == nil {
									hasReset = true
									resetVal = n
									i++
								}
							}
						case `\s`:
							if i+1 < len(toks) {
								if n, err := strconv.Atoi(toks[i+1]); err == nil && n >= 1 && n <= 9 {
									seqResetHeading[id] = n
									i++
								}
							}
						}
					}
					if hasReset {
						seqCounters[id] = resetVal
					} else if !repeatCur {
						seqCounters[id]++
					} else if seqCounters[id] == 0 {
						seqCounters[id] = 1
					}
					if hide {
						r.Text = ""
					} else {
						r.Text = strconv.Itoa(seqCounters[id])
					}
				}
			case "STYLEREF":
				if len(toks) >= 2 {
					target := strings.ToLower(strings.TrimSpace(toks[1]))
					wantNum := false
					stripNonNum := false
					for i := 2; i < len(toks); i++ {
						switch strings.ToLower(toks[i]) {
						case `\n`, `\r`, `\w`:
							wantNum = true
						case `\t`:
							stripNonNum = true
						}
					}
					val := ""
					if wantNum {
						val = styleLastLabel[target]
					} else {
						val = styleLastText[target]
					}
					if stripNonNum && val != "" {
						var numOnly strings.Builder
						for _, ch := range val {
							if (ch >= '0' && ch <= '9') || ch == '.' || ch == '-' {
								numOnly.WriteRune(ch)
							}
						}
						val = numOnly.String()
					}
					if val != "" {
						r.Text = val
					}
				}
			}
		}
		var walkBlocks func(blks []WordBlock)
		walkBlocks = func(blks []WordBlock) {
			for i := range blks {
				blk := &blks[i]
				switch blk.Kind {
				case "paragraph":
					if blk.Paragraph == nil {
						continue
					}
					p := blk.Paragraph
					hl := docxParagraphHeadingLevel(p)
					if hl >= 1 {
						for seqID, resetLvl := range seqResetHeading {
							if hl <= resetLvl {
								seqCounters[seqID] = 0
							}
						}
					}
					p.Runs, _ = evalRichIfRuns(p.Runs, bmTexts, bmPages, 0, totalPages, 0, -1)
					for ri := range p.Runs {
						evalRunContent(&p.Runs[ri])
						if p.Runs[ri].SDT != nil {
							p.Runs[ri].SDT.Runs, _ = evalRichIfRuns(p.Runs[ri].SDT.Runs, bmTexts, bmPages, 0, totalPages, 0, -1)
							for sri := range p.Runs[ri].SDT.Runs {
								evalRunContent(&p.Runs[ri].SDT.Runs[sri])
							}
						}
					}
					if p.StyleID != "" {
						sidLow := strings.ToLower(strings.TrimSpace(p.StyleID))
						pTxt := strings.TrimSpace(docxParagraphPlainText(p))
						if pTxt != "" {
							styleLastText[sidLow] = pTxt
							if sn, ok := styleNameByID[sidLow]; ok {
								styleLastText[sn] = pTxt
							}
						}
						if p.ListLabel != "" {
							lbl := strings.TrimSpace(p.ListLabel)
							styleLastLabel[sidLow] = lbl
							if sn, ok := styleNameByID[sidLow]; ok {
								styleLastLabel[sn] = lbl
							}
						}
					}
				case "table":
					if blk.Table == nil {
						continue
					}
					for ri := range blk.Table.Rows {
						for ci := range blk.Table.Rows[ri].Cells {
							walkBlocks(blk.Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				case "sdt":
					if blk.SDT != nil && !blk.SDT.isTOC {
						walkBlocks(blk.SDT.Blocks)
					}
				}
			}
		}
		seenHF := make(map[*WordHeaderFooter]bool)
		for _, sec := range d.Sections {
			if sec == nil {
				continue
			}
			walkBlocks(sec.Blocks)
			for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
				if hf != nil && !seenHF[hf] {
					seenHF[hf] = true
					walkBlocks(hf.Blocks)
				}
			}
		}
	}
	totalPages := 1
	bmPages := make(map[string]int, len(d.Bookmarks))
	prevSig := ""
	hasTOC := docxHasTOCSDT(d)
	for round := 0; round < 3; round++ {
		words, chars := docxCountDocWordsAndChars(d)
		d.Properties.Words = words
		d.Properties.Characters = chars
		bmTexts := collectBMTexts()
		evalContentPass(words, chars, bmTexts, bmPages, totalPages)
		docxEvalDocumentFormulas(d, bmTexts)
		evalContentPass(words, chars, bmTexts, bmPages, totalPages)
		if round == 0 && hasTOC {
			d.updateTOCWithPages(0, nil, false, opts...)
		}
		layoutDoc := docxCloneDocument(d)
		knownLayoutBM := make(map[string]bool, len(layoutDoc.Bookmarks))
		for _, bm := range layoutDoc.Bookmarks {
			if bm.Name != "" {
				knownLayoutBM[bm.Name] = true
			}
		}
		allBodyBM := make(map[string]bool)
		for _, sec := range layoutDoc.Sections {
			if sec != nil {
				docxCollectBookmarksInBlocks(sec.Blocks, allBodyBM)
			}
		}
		for name := range allBodyBM {
			if name != "" && !knownLayoutBM[name] {
				knownLayoutBM[name] = true
				layoutDoc.Bookmarks = append(layoutDoc.Bookmarks, WordBookmark{Name: name})
			}
		}
		type paraTrack struct {
			secIdx int
			bmName string
		}
		paraTrackMap := make(map[*WordParagraph]paraTrack)
		trackSeq := 0
		var tagBodyParas func(secIdx int, origBlks, cloneBlks []WordBlock)
		tagBodyParas = func(secIdx int, origBlks, cloneBlks []WordBlock) {
			for i := 0; i < len(origBlks) && i < len(cloneBlks); i++ {
				ob, cb := &origBlks[i], &cloneBlks[i]
				if ob.Kind == "paragraph" && ob.Paragraph != nil && cb.Paragraph != nil {
					needTrack := false
					for _, r := range ob.Paragraph.Runs {
						cmd := docxParseFieldInstruction(strings.TrimSpace(r.FieldInstr)).cmd
						if cmd == "PAGE" || cmd == "SECTIONPAGES" || cmd == "SECTION" || cmd == "NUMPAGES" || cmd == "PAGEREF" || cmd == "IF" {
							needTrack = true
							break
						}
					}
					if needTrack {
						trackSeq++
						bmName := "__ooxgo_ufp_" + strconv.Itoa(trackSeq)
						cb.Paragraph.Bookmarks = append(cb.Paragraph.Bookmarks, bmName)
						layoutDoc.Bookmarks = append(layoutDoc.Bookmarks, WordBookmark{Name: bmName})
						paraTrackMap[ob.Paragraph] = paraTrack{secIdx: secIdx, bmName: bmName}
					}
				} else if ob.Kind == "table" && ob.Table != nil && cb.Table != nil {
					for ri := 0; ri < len(ob.Table.Rows) && ri < len(cb.Table.Rows); ri++ {
						for ci := 0; ci < len(ob.Table.Rows[ri].Cells) && ci < len(cb.Table.Rows[ri].Cells); ci++ {
							tagBodyParas(secIdx, ob.Table.Rows[ri].Cells[ci].Blocks, cb.Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				} else if ob.Kind == "sdt" && ob.SDT != nil && cb.SDT != nil && !ob.SDT.isTOC {
					tagBodyParas(secIdx, ob.SDT.Blocks, cb.SDT.Blocks)
				}
			}
		}
		var firstParaOf func(blks []WordBlock) *WordParagraph
		firstParaOf = func(blks []WordBlock) *WordParagraph {
			for i := range blks {
				if blks[i].Kind == "paragraph" && blks[i].Paragraph != nil {
					return blks[i].Paragraph
				}
				if blks[i].Kind == "table" && blks[i].Table != nil {
					for ri := range blks[i].Table.Rows {
						for ci := range blks[i].Table.Rows[ri].Cells {
							if p := firstParaOf(blks[i].Table.Rows[ri].Cells[ci].Blocks); p != nil {
								return p
							}
						}
					}
				}
				if blks[i].Kind == "sdt" && blks[i].SDT != nil {
					if p := firstParaOf(blks[i].SDT.Blocks); p != nil {
						return p
					}
				}
			}
			return nil
		}
		var lastParaOf func(blks []WordBlock) *WordParagraph
		lastParaOf = func(blks []WordBlock) *WordParagraph {
			for i := len(blks) - 1; i >= 0; i-- {
				if blks[i].Kind == "paragraph" && blks[i].Paragraph != nil {
					return blks[i].Paragraph
				}
				if blks[i].Kind == "table" && blks[i].Table != nil {
					for ri := len(blks[i].Table.Rows) - 1; ri >= 0; ri-- {
						for ci := len(blks[i].Table.Rows[ri].Cells) - 1; ci >= 0; ci-- {
							if p := lastParaOf(blks[i].Table.Rows[ri].Cells[ci].Blocks); p != nil {
								return p
							}
						}
					}
				}
				if blks[i].Kind == "sdt" && blks[i].SDT != nil {
					if p := lastParaOf(blks[i].SDT.Blocks); p != nil {
						return p
					}
				}
			}
			return nil
		}
		for si := 0; si < len(d.Sections) && si < len(layoutDoc.Sections); si++ {
			if d.Sections[si] == nil || layoutDoc.Sections[si] == nil {
				continue
			}
			tagBodyParas(si, d.Sections[si].Blocks, layoutDoc.Sections[si].Blocks)
			if fp := firstParaOf(layoutDoc.Sections[si].Blocks); fp != nil {
				sbm := "__ooxgo_ufs_s_" + strconv.Itoa(si)
				fp.Bookmarks = append(fp.Bookmarks, sbm)
				layoutDoc.Bookmarks = append(layoutDoc.Bookmarks, WordBookmark{Name: sbm})
			}
			if lp := lastParaOf(layoutDoc.Sections[si].Blocks); lp != nil {
				ebm := "__ooxgo_ufs_e_" + strconv.Itoa(si)
				lp.Bookmarks = append(lp.Bookmarks, ebm)
				layoutDoc.Bookmarks = append(layoutDoc.Bookmarks, WordBookmark{Name: ebm})
			}
		}
		pages, err := layoutDoc.Layout(context.Background(), opts...)
		if err != nil {
			return err
		}
		totalPages = max(len(pages), 1)
		bmPages = make(map[string]int, len(layoutDoc.Bookmarks))
		for _, bm := range layoutDoc.Bookmarks {
			if bm.Name != "" {
				bmPages[bm.Name] = bm.Page + 1
			}
		}
		secStartPage := make(map[int]int, len(d.Sections))
		secPageCounts := make(map[int]int, len(d.Sections))
		for si := range d.Sections {
			sp := bmPages["__ooxgo_ufs_s_"+strconv.Itoa(si)]
			ep := bmPages["__ooxgo_ufs_e_"+strconv.Itoa(si)]
			if sp <= 0 {
				sp = 1
			}
			if ep < sp {
				ep = sp
			}
			secStartPage[si] = sp
			secPageCounts[si] = ep - sp + 1
		}
		d.Properties.Pages = totalPages
		for i := range d.Bookmarks {
			if pg, ok := bmPages[d.Bookmarks[i].Name]; ok {
				d.Bookmarks[i].Page = pg - 1
			}
		}
		changedAny := false
		var pageFieldSig strings.Builder
		pageFieldSig.WriteString("P=")
		pageFieldSig.WriteString(strconv.Itoa(totalPages))
		pageFieldSig.WriteByte(';')
		applyPageFieldsInRun := func(r *WordRun, secIdx, curPage, secPages int, isHF bool) {
			raw := strings.TrimSpace(r.FieldInstr)
			if raw == "" {
				return
			}
			toks := docxTokenizeFieldInstr(raw)
			if len(toks) == 0 {
				return
			}
			oldText := r.Text
			cmd := strings.ToUpper(toks[0])
			switch cmd {
			case "PAGE":
				if !isHF && curPage > 0 {
					disp := curPage
					if secIdx >= 0 && secIdx < len(d.Sections) && d.Sections[secIdx] != nil && d.Sections[secIdx].HasPageNumStart {
						disp = d.Sections[secIdx].PageNumStart + (curPage - secStartPage[secIdx])
					}
					r.Text = strconv.Itoa(disp)
				}
			case "NUMPAGES":
				r.Text = strconv.Itoa(totalPages)
			case "SECTIONPAGES":
				if secPages > 0 {
					r.Text = strconv.Itoa(secPages)
				}
			case "SECTION":
				if secIdx >= 0 {
					r.Text = strconv.Itoa(secIdx + 1)
				}
			case "PAGEREF":
				if len(toks) >= 2 {
					if pg, ok := bmPages[toks[1]]; ok && pg >= 1 {
						r.Text = strconv.Itoa(pg)
					}
				}
			case "IF":
				if len(r.IfTrueRuns) == 0 && len(r.IfFalseRuns) == 0 && len(toks) >= 5 {
					lhs := resolveIfToken(toks[1], bmTexts, bmPages, curPage, totalPages, secPages, secIdx)
					rhs := resolveIfToken(toks[3], bmTexts, bmPages, curPage, totalPages, secPages, secIdx)
					args := append([]string(nil), toks[1:]...)
					args[0] = lhs
					args[2] = rhs
					if res, ok := docxEvalIfField(args); ok {
						r.Text = res
					}
				}
			}
			if r.Text != oldText {
				changedAny = true
			}
			if cmd == "PAGE" || cmd == "NUMPAGES" || cmd == "SECTIONPAGES" || cmd == "PAGEREF" {
				pageFieldSig.WriteString(cmd)
				pageFieldSig.WriteByte(':')
				pageFieldSig.WriteString(r.Text)
				pageFieldSig.WriteByte(';')
			}
		}
		var applyPageFieldsInBlocks func(secIdx int, blks []WordBlock, isHF bool)
		applyPageFieldsInBlocks = func(secIdx int, blks []WordBlock, isHF bool) {
			for i := range blks {
				blk := &blks[i]
				switch blk.Kind {
				case "paragraph":
					if blk.Paragraph == nil {
						continue
					}
					p := blk.Paragraph
					curPg := 0
					if tr, ok := paraTrackMap[p]; ok {
						curPg = bmPages[tr.bmName]
					}
					secPgs := secPageCounts[secIdx]
					var richChg bool
					p.Runs, richChg = evalRichIfRuns(p.Runs, bmTexts, bmPages, curPg, totalPages, secPgs, secIdx)
					if richChg {
						changedAny = true
					}
					for ri := range p.Runs {
						applyPageFieldsInRun(&p.Runs[ri], secIdx, curPg, secPgs, isHF)
						if p.Runs[ri].SDT != nil {
							var sdtChg bool
							p.Runs[ri].SDT.Runs, sdtChg = evalRichIfRuns(p.Runs[ri].SDT.Runs, bmTexts, bmPages, curPg, totalPages, secPgs, secIdx)
							if sdtChg {
								changedAny = true
							}
							for sri := range p.Runs[ri].SDT.Runs {
								applyPageFieldsInRun(&p.Runs[ri].SDT.Runs[sri], secIdx, curPg, secPgs, isHF)
							}
						}
					}
				case "table":
					if blk.Table != nil {
						for ri := range blk.Table.Rows {
							for ci := range blk.Table.Rows[ri].Cells {
								applyPageFieldsInBlocks(secIdx, blk.Table.Rows[ri].Cells[ci].Blocks, isHF)
							}
						}
					}
				case "sdt":
					if blk.SDT != nil && !blk.SDT.isTOC {
						applyPageFieldsInBlocks(secIdx, blk.SDT.Blocks, isHF)
					}
				}
			}
		}
		seenHF := make(map[*WordHeaderFooter]bool)
		for si, sec := range d.Sections {
			if sec == nil {
				continue
			}
			applyPageFieldsInBlocks(si, sec.Blocks, false)
			for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
				if hf != nil && !seenHF[hf] {
					seenHF[hf] = true
					applyPageFieldsInBlocks(si, hf.Blocks, true)
				}
			}
		}
		tocSig := ""
		if hasTOC {
			tocSig = d.updateTOCWithPages(0, bmPages, false, opts...)
		}
		bmNames := make([]string, 0, len(d.Bookmarks))
		for _, bm := range d.Bookmarks {
			if bm.Name != "" && !strings.HasPrefix(bm.Name, "__ooxgo_uf") {
				bmNames = append(bmNames, bm.Name)
			}
		}
		sort.Strings(bmNames)
		for _, name := range bmNames {
			pageFieldSig.WriteString(name)
			pageFieldSig.WriteByte('@')
			pageFieldSig.WriteString(strconv.Itoa(bmPages[name]))
			pageFieldSig.WriteByte(';')
		}
		curSig := pageFieldSig.String() + "|TOC:" + tocSig
		if !changedAny && ((round == 0 && !hasTOC) || (round > 0 && curSig == prevSig)) {
			break
		}
		prevSig = curSig
	}
	words, chars := docxCountDocWordsAndChars(d)
	d.Properties.Words = words
	d.Properties.Characters = chars
	return nil
}

// CloneTableRow 深度克隆指定表格的rowIdx行并在其下方连续插入count份副本（保留样式、合并属性与块内容）
// 入参: tbl 目标表格指针, rowIdx 待克隆行的0基索引, count 克隆插入份数
// 返回: error 空参数或行索引越界错误
func (d *WordDocument) CloneTableRow(tbl *WordTable, rowIdx int, count int) error {
	if d == nil || tbl == nil {
		return ErrNilArgument
	}
	if rowIdx < 0 || rowIdx >= len(tbl.Rows) {
		return fmt.Errorf("%w: row index %d out of range [0,%d)", ErrOutOfRange, rowIdx, len(tbl.Rows))
	}
	if count <= 0 {
		return nil
	}
	clones := make([]WordTableRow, count)
	for i := 0; i < count; i++ {
		cr := docxCloneTableRow(&tbl.Rows[rowIdx])
		clones[i] = *cr
	}
	insertAt := rowIdx + 1
	newRows := make([]WordTableRow, 0, len(tbl.Rows)+count)
	newRows = append(newRows, tbl.Rows[:insertAt]...)
	newRows = append(newRows, clones...)
	newRows = append(newRows, tbl.Rows[insertAt:]...)
	tbl.Rows = newRows
	return nil
}

// ReplacePlaceholderWithBlocks 将文档各节正文、表格单元格、SDT与页眉页脚内命中placeholder的段落替换为指定WordBlock切片并返回命中总次数
// 入参: placeholder 目标占位符文本, blocks 待替换插入的块切片
// 返回: int 替换命中总次数
func (d *WordDocument) ReplacePlaceholderWithBlocks(placeholder string, blocks []WordBlock) int {
	if d == nil || placeholder == "" {
		return 0
	}
	total := 0
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		nb, cnt := docxReplacePlaceholderInBlockSlice(sec.Blocks, placeholder, blocks)
		sec.Blocks = nb
		total += cnt
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				nhb, hcnt := docxReplacePlaceholderInBlockSlice(hf.Blocks, placeholder, blocks)
				hf.Blocks = nhb
				total += hcnt
			}
		}
	}
	d.SDTs = docxCollectAllSDTs(d)
	return total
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
		return fmt.Errorf("%w: section index %d out of range [0,%d)", ErrOutOfRange, sectionIdx, len(d.Sections))
	}
	sec := d.Sections[sectionIdx]
	if blockIdx < 0 || blockIdx >= len(sec.Blocks) {
		return fmt.Errorf("%w: block index %d out of range [0,%d)", ErrOutOfRange, blockIdx, len(sec.Blocks))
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
		return fmt.Errorf("%w: section index %d out of range [0,%d)", ErrOutOfRange, sectionIdx, len(d.Sections))
	}
	sec := d.Sections[sectionIdx]
	if blockIdx < 0 || blockIdx > len(sec.Blocks) {
		return fmt.Errorf("%w: block index %d out of range [0,%d]", ErrOutOfRange, blockIdx, len(sec.Blocks))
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
// 入参: ctx 取消Context，nil采用Background, path 目标文件路径, opts 写出选项列表
// 返回: error 保存或取消错误
func (d *WordDocument) SaveFileContext(ctx context.Context, path string, opts ...WriteOption) error {
	if d == nil {
		return ErrNilArgument
	}
	return saveOOXMLFileAtomic(ctx, path, func(w io.Writer) (int64, error) {
		return d.WriteToContext(ctx, w, opts...)
	})
}

// WriteTo 将WordDocument按ECMA-376标准明文写出至目标流并满足io.WriterTo Interface
// 入参: w 目标输出流
// 返回: int64 写入字节总数, error 写出错误
func (d *WordDocument) WriteTo(w io.Writer) (int64, error) {
	return d.writeToContext(context.Background(), w)
}

// WriteToWithOptions 携带写出选项将WordDocument按ECMA-376标准打包并通过流式加密Sink、OPC增量保真与额外部件透传写出至目标流
// 入参: w 目标输出流, opts 写出选项列表
// 返回: int64 写入字节总数, error 写出或加密错误
func (d *WordDocument) WriteToWithOptions(w io.Writer, opts ...WriteOption) (int64, error) {
	return d.writeToContext(context.Background(), w, opts...)
}

// SaveFile 将WordDocument写出并保存为本地DOCX文件（支持加密、增量保真与元数据选项）
// 入参: path 目标文件路径, opts 写出选项列表
// 返回: error 保存错误
func (d *WordDocument) SaveFile(path string, opts ...WriteOption) error {
	return d.SaveFileContext(context.Background(), path, opts...)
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
		ow:                  newOPCWriter(),
		srcPkg:              nil,
		nextDocPrID:         1,
		nextParaID:          0x10000001,
		partRelSeq:          make(map[string]int),
		partRelCache:        make(map[string]string),
		mediaCache:          make(map[string]string),
		copiedSrcParts:      make(map[string]string),
		numByListID:         make(map[int]int),
		hfRIDCache:          make(map[*WordHeaderFooter]string),
		commentReplies:      make(map[int][]int),
		activeComments:      make(map[int]bool),
		activeBookmarks:     make(map[string]int),
		wroteCustomXMLParts: make(map[string]bool),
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
			if c.ID >= 0 {
				idByPara[pid] = c.ID
			}
		}
		for _, c := range d.Comments {
			ppid := strings.ToUpper(strings.TrimSpace(c.ParentParaID))
			if ppid == "" || c.ID < 0 {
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
			"word/commentsids.xml":        true,
			"word/people.xml":             true,
			"docprops/core.xml":           true,
			"docprops/app.xml":            true,
			"docprops/custom.xml":         true,
		}
		if !st.preserveNumbering && len(st.numDefs) > 0 {
			managedParts["word/numbering.xml"] = true
		}
		if st.wroteThemePart {
			managedParts["word/theme/theme1.xml"] = true
		}
		for p := range st.wroteCustomXMLParts {
			managedParts[p] = true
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
			docxRelTypeCommentsIds:        true,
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
		if !st.preserveNumbering && len(st.numDefs) > 0 {
			skipDocRels[docxRelTypeNumbering] = true
		}
		if st.wroteThemePart {
			skipDocRels[relTypeTheme] = true
		}
		if len(st.wroteCustomXMLParts) > 0 {
			skipDocRels[relTypeCustomXML] = true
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
	return sink.FinishContext(ctx)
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

// registerWordLists 将WordDocument.Lists中显式声明的多级列表预注册到numbering表（支持共享abstractNumId、样式链接与lvlOverride）
// 入参: lists 多级列表定义切片
func (s *docxWriterState) registerWordLists(lists []WordListDef) {
	usedID := make(map[int]bool, len(lists))
	for _, ld := range lists {
		if ld.ID > 0 {
			usedID[ld.ID] = true
		}
	}
	nextID := s.baseNumID + 1
	allocID := func() int {
		for usedID[nextID] {
			nextID++
		}
		usedID[nextID] = true
		return nextID
	}
	nextAbs := s.baseAbstractID
	for _, ld := range lists {
		if ld.HasAbstractID && ld.AbstractID >= nextAbs {
			nextAbs = ld.AbstractID + 1
		}
	}
	for _, ld := range lists {
		if len(ld.Levels) == 0 && ld.NumStyleLink == "" && len(ld.Overrides) == 0 {
			continue
		}
		id := ld.ID
		if id <= 0 {
			id = allocID()
		}
		absID := nextAbs
		if ld.HasAbstractID {
			absID = ld.AbstractID
		} else {
			nextAbs++
		}
		s.numDefs = append(s.numDefs, docxWriteNumDef{
			id:           id,
			abstractID:   absID,
			multiLevel:   ld.MultiLevel || len(ld.Levels) > 1,
			numStyleLink: ld.NumStyleLink,
			styleLink:    ld.StyleLink,
			levels:       ld.Levels,
			overrides:    ld.Overrides,
		})
		if ld.ID > 0 {
			s.numByListID[ld.ID] = id
		}
	}
}

// registerListLabel 为段落ListID或相邻无ListID的ListLabel注册自动编号定义并返回numId与ilvl
// 入参: p 段落指针
// 返回: int 注册后的numId, int 列表层级ilvl
func (s *docxWriterState) registerListLabel(p *WordParagraph) (int, int) {
	if p.ListID > 0 {
		s.activeAutoListKey = ""
		s.activeAutoListNumID = 0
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
	if s.activeAutoListKey == key && s.activeAutoListNumID > 0 {
		return s.activeAutoListNumID, max(0, min(p.ListLevel, 8))
	}
	if s.preserveNumbering {
		s.preserveNumbering = false
	}
	maxID := s.baseNumID
	maxAbs := s.baseAbstractID - 1
	for _, d := range s.numDefs {
		if d.id > maxID {
			maxID = d.id
		}
		if d.abstractID > maxAbs {
			maxAbs = d.abstractID
		}
	}
	for _, nid := range s.numByListID {
		if nid > maxID {
			maxID = nid
		}
	}
	id := maxID + 1
	absID := maxAbs + 1
	s.numDefs = append(s.numDefs, docxWriteNumDef{
		id:         id,
		abstractID: absID,
		multiLevel: false,
		levels: []WordListLevel{
			{
				Level:      0,
				Start:      1,
				Format:     numFmt,
				Text:       lvlText,
				Suffix:     suff,
				Align:      p.ListAlign,
				IndentLeft: p.IndentLeft,
				FirstLine:  p.FirstLine,
			},
		},
	})
	s.activeAutoListKey = key
	s.activeAutoListNumID = id
	return id, 0
}

// buildNumberingXML 生成完整支持numPicBullet、lvlRestart、pStyle、样式链接、共享abstractNumId、lvlOverride、完整rPr与级别制表位的word/numbering.xml部件字节
// 返回: []byte 编号定义XML字节切片
func (s *docxWriterState) buildNumberingXML() []byte {
	numPart := "word/numbering.xml"
	var picBullets []docxPicBulletItem
	picBulletIDByLvl := make(map[*WordListLevel]int)
	nextPBID := 0
	registerPicBullet := func(lv *WordListLevel) {
		if lv == nil || lv.PicBullet == nil || (len(lv.PicBullet.Data) == 0 && len(lv.PicBullet.SVGData) == 0) {
			return
		}
		rid, _ := s.registerImagePair(numPart, lv.PicBullet)
		pbid := lv.PicBulletID
		if pbid < 0 {
			pbid = nextPBID
		}
		for _, ex := range picBullets {
			if ex.id == pbid {
				pbid = nextPBID
				break
			}
		}
		if pbid >= nextPBID {
			nextPBID = pbid + 1
		}
		wPt, hPt := lv.PicBullet.Width, lv.PicBullet.Height
		if wPt <= 0 {
			wPt = 9.0
		}
		if hPt <= 0 {
			hPt = 9.0
		}
		picBullets = append(picBullets, docxPicBulletItem{id: pbid, rid: rid, wPt: wPt, hPt: hPt})
		picBulletIDByLvl[lv] = pbid
	}
	type absGroup struct {
		absID int
		def   *docxWriteNumDef
	}
	var absGroups []absGroup
	seenAbs := make(map[int]bool, len(s.numDefs))
	for i := range s.numDefs {
		def := &s.numDefs[i]
		if !seenAbs[def.abstractID] {
			seenAbs[def.abstractID] = true
			absGroups = append(absGroups, absGroup{absID: def.abstractID, def: def})
			for li := range def.levels {
				registerPicBullet(&def.levels[li])
			}
		}
		for oi := range def.overrides {
			if def.overrides[oi].LevelDef != nil {
				registerPicBullet(def.overrides[oi].LevelDef)
			}
		}
	}
	writeLvl := func(b *bytes.Buffer, lv *WordListLevel) {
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
		docxWriteInt(b, int64(lv.Level))
		b.WriteString(`"><w:start w:val="`)
		docxWriteInt(b, int64(start))
		b.WriteString(`"/><w:numFmt w:val="`)
		b.WriteString(fmtName)
		b.WriteString(`"/>`)
		if lv.RestartLevel != nil {
			b.WriteString(`<w:lvlRestart w:val="`)
			docxWriteInt(b, int64(*lv.RestartLevel))
			b.WriteString(`"/>`)
		}
		if lv.PStyle != "" {
			b.WriteString(`<w:pStyle w:val="`)
			writeXMLEscaped(b, lv.PStyle)
			b.WriteString(`"/>`)
		}
		if lv.IsLegal {
			b.WriteString(`<w:isLgl/>`)
		}
		b.WriteString(`<w:suff w:val="`)
		b.WriteString(suff)
		b.WriteString(`"/><w:lvlText w:val="`)
		writeXMLEscaped(b, lv.Text)
		b.WriteString(`"/>`)
		if pbid, ok := picBulletIDByLvl[lv]; ok {
			b.WriteString(`<w:lvlPicBulletId w:val="`)
			docxWriteInt(b, int64(pbid))
			b.WriteString(`"/>`)
		}
		lvlAlign := lv.Align
		if lvlAlign == "" {
			lvlAlign = "left"
		}
		b.WriteString(`<w:lvlJc w:val="`)
		b.WriteString(lvlAlign)
		b.WriteString(`"/>`)
		if lv.IndentLeft != 0 || lv.FirstLine != 0 || len(lv.TabStops) > 0 {
			b.WriteString(`<w:pPr>`)
			if len(lv.TabStops) > 0 {
				b.WriteString(`<w:tabs>`)
				for _, ts := range lv.TabStops {
					al := ts.Align
					if al == "" {
						al = "num"
					}
					b.WriteString(`<w:tab w:val="`)
					b.WriteString(al)
					b.WriteByte('"')
					if ts.Leader != "" && ts.Leader != "none" {
						b.WriteString(` w:leader="`)
						b.WriteString(ts.Leader)
						b.WriteByte('"')
					}
					b.WriteString(` w:pos="`)
					docxWriteInt(b, docxPtToTwips(ts.Pos))
					b.WriteString(`"/>`)
				}
				b.WriteString(`</w:tabs>`)
			}
			if lv.IndentLeft != 0 || lv.FirstLine != 0 {
				b.WriteString(`<w:ind`)
				if lv.IndentLeft != 0 {
					b.WriteString(` w:left="`)
					docxWriteInt(b, docxPtToTwips(lv.IndentLeft))
					b.WriteByte('"')
				}
				if lv.FirstLine < 0 {
					b.WriteString(` w:hanging="`)
					docxWriteInt(b, docxPtToTwips(-lv.FirstLine))
					b.WriteByte('"')
				} else if lv.FirstLine > 0 {
					b.WriteString(` w:firstLine="`)
					docxWriteInt(b, docxPtToTwips(lv.FirstLine))
					b.WriteByte('"')
				}
				b.WriteString(`/>`)
			}
			b.WriteString(`</w:pPr>`)
		}
		if lv.Run != nil {
			docxWriteRPr(b, *lv.Run)
		} else if lv.FontFamily != "" {
			b.WriteString(`<w:rPr><w:rFonts w:ascii="`)
			writeXMLEscaped(b, lv.FontFamily)
			b.WriteString(`" w:hAnsi="`)
			writeXMLEscaped(b, lv.FontFamily)
			b.WriteString(`" w:eastAsia="`)
			writeXMLEscaped(b, lv.FontFamily)
			b.WriteString(`"/></w:rPr>`)
		}
		b.WriteString(`</w:lvl>`)
	}
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:numbering xmlns:w="`)
	b.WriteString(docxNSWord)
	b.WriteString(`" xmlns:r="`)
	b.WriteString(docxNSRel)
	b.WriteString(`" xmlns:v="`)
	b.WriteString(docxNSVML)
	b.WriteString(`" xmlns:o="`)
	b.WriteString(docxNSOffice)
	b.WriteString(`">`)
	for _, pb := range picBullets {
		b.WriteString(`<w:numPicBullet w:numPicBulletId="`)
		docxWriteInt(&b, int64(pb.id))
		b.WriteString(`"><w:pict><v:shape id="_x0000_i`)
		docxWriteInt(&b, int64(1025+pb.id))
		b.WriteString(`" style="width:`)
		b.WriteString(strconv.FormatFloat(pb.wPt, 'f', 1, 64))
		b.WriteString(`pt;height:`)
		b.WriteString(strconv.FormatFloat(pb.hPt, 'f', 1, 64))
		b.WriteString(`pt"><v:imagedata r:id="`)
		b.WriteString(pb.rid)
		b.WriteString(`" o:title=""/></v:shape></w:pict></w:numPicBullet>`)
	}
	for _, grp := range absGroups {
		def := grp.def
		b.WriteString(`<w:abstractNum w:abstractNumId="`)
		docxWriteInt(&b, int64(grp.absID))
		b.WriteString(`">`)
		if def.multiLevel {
			b.WriteString(`<w:multiLevelType w:val="multilevel"/>`)
		} else {
			b.WriteString(`<w:multiLevelType w:val="singleLevel"/>`)
		}
		if def.styleLink != "" {
			b.WriteString(`<w:styleLink w:val="`)
			writeXMLEscaped(&b, def.styleLink)
			b.WriteString(`"/>`)
		}
		if def.numStyleLink != "" {
			b.WriteString(`<w:numStyleLink w:val="`)
			writeXMLEscaped(&b, def.numStyleLink)
			b.WriteString(`"/>`)
		}
		for li := range def.levels {
			writeLvl(&b, &def.levels[li])
		}
		b.WriteString(`</w:abstractNum>`)
	}
	for i := range s.numDefs {
		def := &s.numDefs[i]
		b.WriteString(`<w:num w:numId="`)
		docxWriteInt(&b, int64(def.id))
		b.WriteString(`"><w:abstractNumId w:val="`)
		docxWriteInt(&b, int64(def.abstractID))
		b.WriteString(`"/>`)
		for oi := range def.overrides {
			ov := &def.overrides[oi]
			b.WriteString(`<w:lvlOverride w:ilvl="`)
			docxWriteInt(&b, int64(ov.Level))
			b.WriteString(`">`)
			if ov.StartOverride != nil {
				b.WriteString(`<w:startOverride w:val="`)
				docxWriteInt(&b, int64(*ov.StartOverride))
				b.WriteString(`"/>`)
			}
			if ov.LevelDef != nil {
				writeLvl(&b, ov.LevelDef)
			}
			b.WriteString(`</w:lvlOverride>`)
		}
		b.WriteString(`</w:num>`)
	}
	b.WriteString(`</w:numbering>`)
	return b.Bytes()
}

// writeNotesPart 写出word/footnotes.xml或word/endnotes.xml部件（支持自定义分隔线与续注提示）并在document.xml注册关系
// 入参: docPart 主文档部件路径, isFootnote true写出脚注，false写出尾注, notes 注释条目切片, sep 自定义分隔线块, contSep 自定义续页分隔线块, contNotice 自定义续注提示块, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeNotesPart(docPart string, isFootnote bool, notes []WordNote, sep, contSep, contNotice []WordBlock, secAvailW float64) {
	if len(notes) == 0 && len(sep) == 0 && len(contSep) == 0 && len(contNotice) == 0 {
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
	b.WriteString(` w:type="separator" w:id="-1">`)
	if len(sep) > 0 {
		s.writeBlocks(&b, partPath, sep, "", secAvailW)
	} else {
		b.WriteString(`<w:p><w:r><w:separator/></w:r></w:p>`)
	}
	b.WriteString(`</w:`)
	b.WriteString(itemTag)
	b.WriteByte('>')
	b.WriteString(`<w:`)
	b.WriteString(itemTag)
	b.WriteString(` w:type="continuationSeparator" w:id="0">`)
	if len(contSep) > 0 {
		s.writeBlocks(&b, partPath, contSep, "", secAvailW)
	} else {
		b.WriteString(`<w:p><w:r><w:continuationSeparator/></w:r></w:p>`)
	}
	b.WriteString(`</w:`)
	b.WriteString(itemTag)
	b.WriteByte('>')
	if len(contNotice) > 0 {
		b.WriteString(`<w:`)
		b.WriteString(itemTag)
		b.WriteString(` w:type="continuationNotice" w:id="-2">`)
		s.writeBlocks(&b, partPath, contNotice, "", secAvailW)
		b.WriteString(`</w:`)
		b.WriteString(itemTag)
		b.WriteByte('>')
	}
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
	if s.nextParaID == 0 {
		s.nextParaID = 1
	}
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
			writeXMLEscaped(&b, c.Author)
			b.WriteString(`"`)
		}
		if c.Initials != "" {
			b.WriteString(` w:initials="`)
			writeXMLEscaped(&b, c.Initials)
			b.WriteString(`"`)
		}
		if c.Date != "" {
			b.WriteString(` w:date="`)
			writeXMLEscaped(&b, c.Date)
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
	var cidBuf bytes.Buffer
	cidBuf.WriteString(docxXMLHeader)
	cidBuf.WriteString(`<w16cid:commentsIds xmlns:w16cid="`)
	cidBuf.WriteString(docxNSW16CID)
	cidBuf.WriteString(`" xmlns:mc="`)
	cidBuf.WriteString(docxNSMC)
	cidBuf.WriteString(`" mc:Ignorable="w16cid">`)
	var cexBuf bytes.Buffer
	cexBuf.WriteString(docxXMLHeader)
	cexBuf.WriteString(`<w16cex:commentsExtensible xmlns:w16cex="`)
	cexBuf.WriteString(docxNSW16CEX)
	cexBuf.WriteString(`" xmlns:mc="`)
	cexBuf.WriteString(docxNSMC)
	cexBuf.WriteString(`" mc:Ignorable="w16cex">`)
	for i, it := range items {
		did := strings.ToUpper(it.durableID)
		if did == "" {
			did = fmt.Sprintf("2000%04X", (i+1)&0xFFFF)
		}
		cidBuf.WriteString(`<w16cid:commentId w16cid:paraId="`)
		cidBuf.WriteString(it.paraID)
		cidBuf.WriteString(`" w16cid:durableId="`)
		cidBuf.WriteString(did)
		cidBuf.WriteString(`"/>`)
		cexBuf.WriteString(`<w16cex:commentExtensible w16cex:durableId="`)
		cexBuf.WriteString(did)
		cexBuf.WriteByte('"')
		if it.dateUTC != "" {
			cexBuf.WriteString(` w16cex:dateUtc="`)
			writeXMLEscaped(&cexBuf, it.dateUTC)
			cexBuf.WriteString(`"`)
		}
		cexBuf.WriteString(`/>`)
	}
	cidBuf.WriteString(`</w16cid:commentsIds>`)
	s.ow.addPart("word/commentsIds.xml", docxCTCommentsIds, cidBuf.Bytes())
	s.addInternalRel(docPart, docxRelTypeCommentsIds, "commentsIds.xml")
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
		writeXMLEscaped(&pplBuf, it.author)
		pplBuf.WriteString(`">`)
		uid := it.userID
		if uid == "" {
			uid = it.author
		}
		pplBuf.WriteString(`<w15:presenceInfo w15:providerId="None" w15:userId="`)
		writeXMLEscaped(&pplBuf, uid)
		pplBuf.WriteString(`"/></w15:person>`)
	}
	pplBuf.WriteString(`</w15:people>`)
	s.ow.addPart("word/people.xml", docxCTPeople, pplBuf.Bytes())
	s.addInternalRel(docPart, docxRelTypePeople, "people.xml")
}

// writeFontTablePart 将WordDocument.EmbeddedFonts按(family,style)去重、可选子集裁剪、自动ODTTF混淆、SHA-256部件复用与完整元信息写出至word/fonts/与word/fontTable.xml
// 入参: docPart 主文档部件路径, fonts 文档内嵌字体切片, usedRunes 文档实际用字集合
func (s *docxWriterState) writeFontTablePart(docPart string, fonts []WordEmbeddedFont, usedRunes map[rune]bool) {
	if len(fonts) == 0 {
		return
	}
	fontTablePart := "word/fontTable.xml"
	slotForStyle := func(style string) string {
		st := strings.ToLower(strings.TrimSpace(style))
		switch {
		case strings.Contains(st, "bold") && strings.Contains(st, "italic"):
			return "embedBoldItalic"
		case strings.Contains(st, "bold"):
			return "embedBold"
		case strings.Contains(st, "italic"):
			return "embedItalic"
		default:
			return "embedRegular"
		}
	}
	slotOrder := [4]string{"embedRegular", "embedBold", "embedItalic", "embedBoldItalic"}
	type fontGroup struct {
		family string
		slots  map[string]WordEmbeddedFont
	}
	var groups []*fontGroup
	byFamily := make(map[string]*fontGroup)
	for _, ef := range fonts {
		fam := strings.TrimSpace(ef.Family)
		if fam == "" || len(ef.Data) == 0 {
			continue
		}
		grp := byFamily[fam]
		if grp == nil {
			grp = &fontGroup{family: fam, slots: make(map[string]WordEmbeddedFont, 4)}
			byFamily[fam] = grp
			groups = append(groups, grp)
		}
		grp.slots[slotForStyle(ef.Style)] = ef
	}
	if len(groups) == 0 {
		return
	}
	fontPartByHash := make(map[string]string)
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:fonts xmlns:w="`)
	b.WriteString(docxNSWord)
	b.WriteString(`" xmlns:r="`)
	b.WriteString(docxNSRel)
	b.WriteString(`">`)
	for _, grp := range groups {
		var metaSrc []byte
		for _, sl := range slotOrder {
			if ef, ok := grp.slots[sl]; ok && docxIsPlainSFNT(ef.Data) {
				metaSrc = ef.Data
				break
			}
		}
		panose, charset, familyCls, pitch, sig := docxExtractSFNTFontMeta(metaSrc)
		b.WriteString(`<w:font w:name="`)
		writeXMLEscaped(&b, grp.family)
		b.WriteString(`">`)
		b.WriteString(`<w:panose1 w:val="`)
		b.WriteString(panose)
		b.WriteString(`"/><w:charset w:val="`)
		b.WriteString(charset)
		b.WriteString(`"/><w:family w:val="`)
		b.WriteString(familyCls)
		b.WriteString(`"/><w:pitch w:val="`)
		b.WriteString(pitch)
		b.WriteString(`"/><w:sig w:usb0="`)
		b.WriteString(sig[0])
		b.WriteString(`" w:usb1="`)
		b.WriteString(sig[1])
		b.WriteString(`" w:usb2="`)
		b.WriteString(sig[2])
		b.WriteString(`" w:usb3="`)
		b.WriteString(sig[3])
		b.WriteString(`" w:csb0="`)
		b.WriteString(sig[4])
		b.WriteString(`" w:csb1="`)
		b.WriteString(sig[5])
		b.WriteString(`"/>`)
		for _, tag := range slotOrder {
			ef, ok := grp.slots[tag]
			if !ok {
				continue
			}
			outData := ef.Data
			guid := strings.TrimSpace(ef.GUID)
			ext := "ttf"
			ct := docxCTTrueTypeFont
			if docxIsPlainSFNT(outData) {
				if ef.Subset && len(usedRunes) > 0 {
					if sub, err := basefont.SubsetSFNT(outData, usedRunes); err == nil && len(sub) > 0 {
						outData = sub
					}
				}
				if obf, normGUID, done := docxObfuscateODTTF(outData, guid); done {
					outData = obf
					guid = normGUID
					ext = "odttf"
					ct = docxCTObfuscatedFont
				}
			} else if guid != "" {
				if normGUID, _, okNorm := docxNormalizeODTTFGUID(guid, outData); okNorm {
					guid = normGUID
				}
				ext = "odttf"
				ct = docxCTObfuscatedFont
			}
			sum := sha256.Sum256(outData)
			hashKey := ext + ":" + hex.EncodeToString(sum[:])
			fileName, reused := fontPartByHash[hashKey]
			if !reused {
				s.nextFontID++
				s.ow.setDefaultContentType(ext, ct)
				fileName = "font" + strconv.Itoa(s.nextFontID) + "." + ext
				s.ow.addPart("word/fonts/"+fileName, "", outData)
				fontPartByHash[hashKey] = fileName
			}
			rid := s.addInternalRel(fontTablePart, relTypeFont, "fonts/"+fileName)
			b.WriteString(`<w:`)
			b.WriteString(tag)
			b.WriteString(` r:id="`)
			b.WriteString(rid)
			b.WriteByte('"')
			if guid != "" {
				b.WriteString(` w:fontKey="`)
				writeXMLEscaped(&b, guid)
				b.WriteByte('"')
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

// writeThemePart 将WordDocument.Theme序列化为word/theme/theme1.xml并在主文档注册主题关系
// 入参: docPart 主文档部件路径, theme 文档主题指针
func (s *docxWriterState) writeThemePart(docPart string, theme *Theme) {
	if theme == nil {
		return
	}
	data, err := theme.MarshalXMLBytes()
	if err != nil || len(data) == 0 {
		return
	}
	s.ow.addPart("word/theme/theme1.xml", docxCTTheme, data)
	s.addInternalRel(docPart, relTypeTheme, "theme/theme1.xml")
	s.wroteThemePart = true
}

// writeCustomXMLParts 将文档CustomXML部件与itemProps元数据写入OPC包并挂接至主文档关系
// 入参: docPart 主文档部件路径, parts 自定义XML部件切片
func (s *docxWriterState) writeCustomXMLParts(docPart string, parts []CustomXMLPart) {
	if len(parts) == 0 {
		return
	}
	occupied := make(map[string]bool, len(parts)*2)
	exists := func(norm string) bool {
		return occupied[norm] || s.ow.hasPart(norm)
	}
	for _, cp := range parts {
		if len(cp.Data) == 0 {
			continue
		}
		itemPath, propsPath := allocCustomXMLPaths(cp, exists)
		occupied[normalizeOPCPartName(itemPath)] = true
		occupied[normalizeOPCPartName(propsPath)] = true
		s.ow.addPart(itemPath, "", cp.Data)
		propsData := cp.PropsXML
		if len(propsData) == 0 {
			propsData = buildCustomXMLProps(cp.ItemID, cp.SchemaURIs)
		}
		s.ow.addPart(propsPath, ctCustomXMLProps, propsData)
		propsRelTarget := opcRelRelativePath(itemPath, propsPath)
		s.addInternalRel(itemPath, relTypeCustomXMLProps, propsRelTarget)
		itemRelTarget := opcRelRelativePath(docPart, itemPath)
		s.addInternalRel(docPart, relTypeCustomXML, itemRelTarget)
		if s.wroteCustomXMLParts != nil {
			s.wroteCustomXMLParts[normalizeOPCPartName(itemPath)] = true
			s.wroteCustomXMLParts[normalizeOPCPartName(propsPath)] = true
		}
	}
}

// buildPackageWithPart 按指定主文档部件与内容类型装配DOCX全部标准、现代批注、TOC、主题、CustomXML与内嵌字体部件（PreserveOriginal保真合并且零内存副作用）
// 入参: d 待写出文档对象, docPart 主文档部件路径, mainCT 主文档内容类型, preserve 是否启用源包增量保真
func (s *docxWriterState) buildPackageWithPart(d *WordDocument, docPart, mainCT string, preserve bool) {
	srcModified := d.modifiedStyles
	hasOrigSnap := d.hasOrigSnapshot
	origStylesHash := d.origStylesHash
	origDefaultsHash := d.origDocDefaultsHash
	origListsHash := d.origListsHash
	origThemeHash := d.origThemeHash
	origNumXML := d.origNumberingXML
	if docxHasTOCSDT(d) {
		work := docxCloneDocument(d)
		work.UpdateTOC(0)
		d = work
	}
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
	keepOrigNum := preserve && len(origNumXML) > 0 && hasOrigSnap && docxHashListsSnapshot(d.Lists) == origListsHash
	if keepOrigNum {
		s.preserveNumbering = true
		for _, ld := range d.Lists {
			if ld.ID > 0 {
				s.numByListID[ld.ID] = ld.ID
			}
		}
	} else {
		s.registerWordLists(d.Lists)
	}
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
	if d.Theme != nil {
		keepOrigTheme := preserve && hasOrigSnap && docxHashThemeSnapshot(d.Theme) == origThemeHash && s.srcPkg != nil && s.srcPkg.hasPart("word/theme/theme1.xml")
		if !keepOrigTheme {
			s.writeThemePart(docPart, d.Theme)
		}
	}
	var stylesBytes []byte
	if preserve && s.srcPkg != nil && s.srcPkg.hasPart("word/styles.xml") {
		if origStyles, err := s.srcPkg.readPart("word/styles.xml"); err == nil && len(origStyles) > 0 {
			stylesChanged := hasOrigSnap && docxHashStylesSnapshot(d.Styles, d.LatentStyles) != origStylesHash
			defaultsChanged := hasOrigSnap && docxHashDocDefaultsSnapshot(d.DocDefaults) != origDefaultsHash
			mergeIDs := srcModified
			if stylesChanged && len(mergeIDs) == 0 && len(d.Styles) > 0 {
				mergeIDs = make(map[string]bool, len(d.Styles))
				for _, st := range d.Styles {
					if st.ID != "" {
						mergeIDs[st.ID] = true
					}
				}
			}
			replaceLatent := stylesChanged && d.LatentStyles != nil
			if len(mergeIDs) > 0 || defaultsChanged || replaceLatent {
				stylesBytes = docxMergeStylesXML(origStyles, d.Styles, mergeIDs, d.DocDefaults, defaultsChanged, d.LatentStyles, replaceLatent)
			} else {
				stylesBytes = origStyles
			}
		}
	}
	if len(stylesBytes) == 0 {
		stylesBytes = docxBuildStylesXMLWithCustom(d.Styles, d.DocDefaults, d.LatentStyles)
	}
	s.ow.addPart("word/styles.xml", docxCTStyles, stylesBytes)
	s.addInternalRel(docPart, docxRelTypeStyles, "styles.xml")
	var settingsBytes []byte
	if preserve && s.srcPkg != nil && s.srcPkg.hasPart("word/settings.xml") {
		if origSettings, err := s.srcPkg.readPart("word/settings.xml"); err == nil && len(origSettings) > 0 {
			settingsBytes = docxMergeSettingsXML(origSettings, d, evenOdd, gutterTop)
		}
	}
	if len(settingsBytes) == 0 {
		settingsBytes = docxBuildSettingsXMLDoc(d, evenOdd, gutterTop)
	}
	s.ow.addPart("word/settings.xml", docxCTSettings, settingsBytes)
	s.addInternalRel(docPart, docxRelTypeSettings, "settings.xml")
	if len(d.CustomXML) > 0 {
		cxmlCopy := make([]CustomXMLPart, len(d.CustomXML))
		for i, cp := range d.CustomXML {
			cxmlCopy[i] = CustomXMLPart{
				Path:          cp.Path,
				ItemPropsPath: cp.ItemPropsPath,
				ItemID:        cp.ItemID,
				SchemaURIs:    append([]string(nil), cp.SchemaURIs...),
				Data:          bytes.Clone(cp.Data),
				PropsXML:      bytes.Clone(cp.PropsXML),
			}
		}
		docxSyncCustomXMLFromSDTs(docxCollectAllSDTs(d), cxmlCopy)
		s.writeCustomXMLParts(docPart, cxmlCopy)
	}
	var docBuf bytes.Buffer
	docBuf.WriteString(docxXMLHeader)
	docBuf.WriteString(`<w:document`)
	docBuf.WriteString(docxRootXMLNS)
	docBuf.WriteByte('>')
	effBg := d.PageBackground
	if effBg == nil {
		for _, sec := range sections {
			if sec.Background != nil {
				sp := SolidScenePaint(*sec.Background)
				effBg = &sp
				break
			}
		}
	}
	s.writePageBackground(&docBuf, docPart, effBg)
	docBuf.WriteString(`<w:body>`)
	firstAvailW := docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	allBodyBlocks := make([]WordBlock, 0)
	for _, rawSec := range sections {
		allBodyBlocks = append(allBodyBlocks, rawSec.Blocks...)
	}
	savedCEnd, savedBEnd := s.commentEndPara, s.bookmarkEndPara
	s.commentEndPara, s.bookmarkEndPara = docxScanBlockSpanEnds(allBodyBlocks, s.expandCommentIDs)
	var prevSec *WordSection
	for si, rawSec := range sections {
		sec := docxNormalizeSection(*rawSec)
		secAvailW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight-sec.Gutter)
		if si == 0 {
			firstAvailW = secAvailW
		}
		sectXML := s.buildSectPrXMLWithPrev(docPart, sec, prevSec, secAvailW)
		isLastSec := si == len(sections)-1
		if isLastSec {
			s.writeBlocksInScope(&docBuf, docPart, sec.Blocks, "", secAvailW)
			docBuf.WriteString(sectXML)
		} else {
			if len(sec.Blocks) > 0 && sec.Blocks[len(sec.Blocks)-1].Kind == "paragraph" && sec.Blocks[len(sec.Blocks)-1].Paragraph != nil {
				s.writeBlocksInScope(&docBuf, docPart, sec.Blocks[:len(sec.Blocks)-1], "", secAvailW)
				s.writeParagraph(&docBuf, docPart, sec.Blocks[len(sec.Blocks)-1].Paragraph, sectXML, secAvailW)
			} else {
				s.writeBlocksInScope(&docBuf, docPart, sec.Blocks, "", secAvailW)
				docBuf.WriteString(`<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="20" w:lineRule="exact"/><w:rPr><w:sz w:val="2"/><w:szCs w:val="2"/></w:rPr>`)
				docBuf.WriteString(sectXML)
				docBuf.WriteString(`</w:pPr></w:p>`)
			}
		}
		prevSec = rawSec
	}
	s.commentEndPara, s.bookmarkEndPara = savedCEnd, savedBEnd
	docBuf.WriteString(`</w:body></w:document>`)
	s.writeNotesPart(docPart, true, d.Footnotes, d.FootnoteSeparator, d.FootnoteContSeparator, d.FootnoteContNotice, firstAvailW)
	s.writeNotesPart(docPart, false, d.Endnotes, d.EndnoteSeparator, d.EndnoteContSeparator, d.EndnoteContNotice, firstAvailW)
	s.writeCommentsPart(docPart, d.Comments, firstAvailW)
	var usedRunes map[rune]bool
	for _, ef := range d.EmbeddedFonts {
		if ef.Subset {
			usedRunes = docxCollectDocumentRunes(d)
			break
		}
	}
	s.writeFontTablePart(docPart, d.EmbeddedFonts, usedRunes)
	if !s.preserveNumbering && len(s.numDefs) > 0 {
		s.ow.addPart("word/numbering.xml", docxCTNumbering, s.buildNumberingXML())
		s.addInternalRel(docPart, docxRelTypeNumbering, "numbering.xml")
	} else if !s.preserveNumbering && len(origNumXML) > 0 && len(s.numDefs) == 0 && len(d.Lists) > 0 {
		s.registerWordLists(d.Lists)
		if len(s.numDefs) > 0 {
			s.ow.addPart("word/numbering.xml", docxCTNumbering, s.buildNumberingXML())
			s.addInternalRel(docPart, docxRelTypeNumbering, "numbering.xml")
		}
	}
	s.ow.addPart(docPart, mainCT, docBuf.Bytes())
}

// writeHeaderFooterPart 写出单个headerN.xml或footerN.xml部件（按指针去重复用）并在document.xml注册关系返回rId
// 入参: docPart 主文档部件路径, isHeader true写出页眉，false写出页脚, hf 页眉页脚内容指针, secAvailW 正文可用宽度，单位pt
// 返回: string 页眉或页脚关系ID，hf为nil时返回空串
func (s *docxWriterState) writeHeaderFooterPart(docPart string, isHeader bool, hf *WordHeaderFooter, secAvailW float64) string {
	if hf == nil {
		return ""
	}
	if rid, ok := s.hfRIDCache[hf]; ok {
		return rid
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
	savedKey, savedNum := s.activeAutoListKey, s.activeAutoListNumID
	s.activeAutoListKey, s.activeAutoListNumID = "", 0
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
	s.activeAutoListKey, s.activeAutoListNumID = savedKey, savedNum
	s.ow.addPart(partPath, ct, b.Bytes())
	rid := s.addInternalRel(docPart, relType, fileName)
	if s.hfRIDCache != nil {
		s.hfRIDCache[hf] = rid
	}
	return rid
}

// buildSectPrXML 按ECMA-376顺序生成单节<w:sectPr>元素（供流式写出器调用）
// 入参: docPart 主文档部件路径, sec 节配置, secAvailW 节正文可用宽度，单位pt
// 返回: string 序列化后的sectPr节点XML字符串
func (s *docxWriterState) buildSectPrXML(docPart string, sec WordSection, secAvailW float64) string {
	return s.buildSectPrXMLWithPrev(docPart, sec, nil, secAvailW)
}

// buildSectPrXMLWithPrev 按ECMA-376顺序生成单节<w:sectPr>元素，支持显式LinkToPrevious断开链接、艺术页面边框与sectPrChange修订
// 入参: docPart 主文档部件路径, sec 当前节配置, prevSec 上一节原始指针（首节为nil）, secAvailW 节正文可用宽度，单位pt
// 返回: string 序列化后的sectPr节点XML字符串
func (s *docxWriterState) buildSectPrXMLWithPrev(docPart string, sec WordSection, prevSec *WordSection, secAvailW float64) string {
	var b bytes.Buffer
	b.WriteString(`<w:sectPr>`)
	forceUnlinkAll := sec.LinkToPrevious != nil && !*sec.LinkToPrevious
	forceLinkAll := sec.LinkToPrevious != nil && *sec.LinkToPrevious
	emitHF := func(isHeader bool, kind string, cur, prev *WordHeaderFooter, slotUnlinked bool) {
		unlinked := forceUnlinkAll || slotUnlinked
		if cur == nil {
			if unlinked && prevSec != nil && prev != nil {
				emptyHF := &WordHeaderFooter{}
				if rid := s.writeHeaderFooterPart(docPart, isHeader, emptyHF, secAvailW); rid != "" {
					if isHeader {
						b.WriteString(`<w:headerReference w:type="`)
					} else {
						b.WriteString(`<w:footerReference w:type="`)
					}
					b.WriteString(kind)
					b.WriteString(`" r:id="`)
					b.WriteString(rid)
					b.WriteString(`"/>`)
				}
			}
			return
		}
		if prevSec != nil && !unlinked && (cur == prev || forceLinkAll) {
			return
		}
		if rid := s.writeHeaderFooterPart(docPart, isHeader, cur, secAvailW); rid != "" {
			if isHeader {
				b.WriteString(`<w:headerReference w:type="`)
			} else {
				b.WriteString(`<w:footerReference w:type="`)
			}
			b.WriteString(kind)
			b.WriteString(`" r:id="`)
			b.WriteString(rid)
			b.WriteString(`"/>`)
		}
	}
	var pH, pFH, pEH, pF, pFF, pEF *WordHeaderFooter
	if prevSec != nil {
		pH, pFH, pEH = prevSec.Header, prevSec.FirstHeader, prevSec.EvenHeader
		pF, pFF, pEF = prevSec.Footer, prevSec.FirstFooter, prevSec.EvenFooter
	}
	emitHF(true, "default", sec.Header, pH, sec.headerUnlinked)
	emitHF(true, "first", sec.FirstHeader, pFH, sec.firstHeaderUnlinked)
	emitHF(true, "even", sec.EvenHeader, pEH, sec.evenHeaderUnlinked)
	emitHF(false, "default", sec.Footer, pF, sec.footerUnlinked)
	emitHF(false, "first", sec.FirstFooter, pFF, sec.firstFooterUnlinked)
	emitHF(false, "even", sec.EvenFooter, pEF, sec.evenFooterUnlinked)
	if sec.FootnoteProperties != nil {
		docxWriteNotePropsXML(&b, "footnotePr", sec.FootnoteProperties)
	}
	if sec.EndnoteProperties != nil {
		docxWriteNotePropsXML(&b, "endnotePr", sec.EndnoteProperties)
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
		docxWritePageBorderTag(&b, "top", pgb.Borders[0], pgb.Styles[0], pgb.Art[0], pgb.ArtSize[0], pgb.Space[0])
		docxWritePageBorderTag(&b, "left", pgb.Borders[3], pgb.Styles[3], pgb.Art[3], pgb.ArtSize[3], pgb.Space[3])
		docxWritePageBorderTag(&b, "bottom", pgb.Borders[2], pgb.Styles[2], pgb.Art[2], pgb.ArtSize[2], pgb.Space[2])
		docxWritePageBorderTag(&b, "right", pgb.Borders[1], pgb.Styles[1], pgb.Art[1], pgb.ArtSize[1], pgb.Space[1])
		b.WriteString(`</w:pgBorders>`)
	}
	if sec.LineNumbers != nil {
		ln := sec.LineNumbers
		b.WriteString(`<w:lnNumType`)
		if ln.CountBy > 0 {
			b.WriteString(` w:countBy="`)
			docxWriteInt(&b, int64(ln.CountBy))
			b.WriteByte('"')
		}
		if ln.Start > 0 {
			b.WriteString(` w:start="`)
			docxWriteInt(&b, int64(ln.Start))
			b.WriteByte('"')
		}
		if ln.Distance > 0 {
			b.WriteString(` w:distance="`)
			docxWriteInt(&b, docxPtToTwips(ln.Distance))
			b.WriteByte('"')
		}
		if ln.Restart != "" {
			b.WriteString(` w:restart="`)
			writeXMLEscaped(&b, ln.Restart)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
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
	if sec.RTL {
		b.WriteString(`<w:bidi/>`)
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
	if sec.Revision != nil && strings.EqualFold(sec.Revision.Type, "sectPrChange") {
		docxWriteRevChangeTag(&b, "sectPrChange", "sectPr", sec.Revision)
	}
	b.WriteString(`</w:sectPr>`)
	return b.String()
}

// writeSDTPr 序列化<w:sdtPr>内容控件属性元素（含dataBinding、lock、placeholder、appearance、date完整属性、checkbox自定义字形与repeatingSection）
// 入参: b 目标字节缓冲区, sdt 内容控件对象指针
func (s *docxWriterState) writeSDTPr(b *bytes.Buffer, sdt *WordSDT) {
	b.WriteString(`<w:sdtPr>`)
	if sdt.Alias != "" {
		b.WriteString(`<w:alias w:val="`)
		writeXMLEscaped(b, sdt.Alias)
		b.WriteString(`"/>`)
	}
	if sdt.Tag != "" {
		b.WriteString(`<w:tag w:val="`)
		writeXMLEscaped(b, sdt.Tag)
		b.WriteString(`"/>`)
	}
	if sdt.ID != "" {
		b.WriteString(`<w:id w:val="`)
		writeXMLEscaped(b, sdt.ID)
		b.WriteString(`"/>`)
	}
	if sdt.Lock != "" {
		b.WriteString(`<w:lock w:val="`)
		writeXMLEscaped(b, sdt.Lock)
		b.WriteString(`"/>`)
	}
	if sdt.Placeholder != "" {
		b.WriteString(`<w:placeholder><w:docPart w:val="`)
		writeXMLEscaped(b, sdt.Placeholder)
		b.WriteString(`"/></w:placeholder>`)
	}
	if sdt.ShowingPlaceholder {
		b.WriteString(`<w:showingPlcHdr/>`)
	}
	if sdt.DataBinding != nil && (sdt.DataBinding.XPath != "" || sdt.DataBinding.StoreItemID != "" || sdt.DataBinding.PrefixMappings != "") {
		b.WriteString(`<w:dataBinding`)
		if sdt.DataBinding.PrefixMappings != "" {
			b.WriteString(` w:prefixMappings="`)
			writeXMLEscaped(b, sdt.DataBinding.PrefixMappings)
			b.WriteByte('"')
		}
		if sdt.DataBinding.XPath != "" {
			b.WriteString(` w:xpath="`)
			writeXMLEscaped(b, sdt.DataBinding.XPath)
			b.WriteByte('"')
		}
		if sdt.DataBinding.StoreItemID != "" {
			b.WriteString(` w:storeItemID="`)
			writeXMLEscaped(b, sdt.DataBinding.StoreItemID)
			b.WriteByte('"')
		}
		b.WriteString(`/>`)
	}
	if sdt.Appearance != "" {
		b.WriteString(`<w15:appearance w15:val="`)
		writeXMLEscaped(b, sdt.Appearance)
		b.WriteString(`"/>`)
	}
	if sdt.isTOC {
		b.WriteString(`<w:docPartObj><w:docPartGallery w:val="Table of Contents"/><w:docPartUnique/></w:docPartObj>`)
	}
	switch strings.ToLower(strings.TrimSpace(sdt.Type)) {
	case "plaintext":
		b.WriteString(`<w:text/>`)
	case "date":
		b.WriteString(`<w:date`)
		if sdt.FullDate != "" {
			b.WriteString(` w:fullDate="`)
			writeXMLEscaped(b, sdt.FullDate)
			b.WriteByte('"')
		}
		b.WriteByte('>')
		if sdt.DateFormat != "" {
			b.WriteString(`<w:dateFormat w:val="`)
			writeXMLEscaped(b, sdt.DateFormat)
			b.WriteString(`"/>`)
		}
		if sdt.DateLocale != "" {
			b.WriteString(`<w:lid w:val="`)
			writeXMLEscaped(b, sdt.DateLocale)
			b.WriteString(`"/>`)
		}
		if sdt.DateCalendar != "" {
			b.WriteString(`<w:calendar w:val="`)
			writeXMLEscaped(b, sdt.DateCalendar)
			b.WriteString(`"/>`)
		}
		b.WriteString(`</w:date>`)
	case "dropdownlist":
		b.WriteString(`<w:dropDownList>`)
		for _, it := range sdt.ListItems {
			b.WriteString(`<w:listItem w:displayText="`)
			writeXMLEscaped(b, it.DisplayText)
			b.WriteString(`" w:value="`)
			writeXMLEscaped(b, it.Value)
			b.WriteString(`"/>`)
		}
		b.WriteString(`</w:dropDownList>`)
	case "combobox":
		b.WriteString(`<w:comboBox>`)
		for _, it := range sdt.ListItems {
			b.WriteString(`<w:listItem w:displayText="`)
			writeXMLEscaped(b, it.DisplayText)
			b.WriteString(`" w:value="`)
			writeXMLEscaped(b, it.Value)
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
		b.WriteString(`"/>`)
		if sdt.CheckedGlyph != "" || sdt.CheckedFont != "" {
			b.WriteString(`<w14:checkedState`)
			if sdt.CheckedGlyph != "" {
				b.WriteString(` w14:val="`)
				writeXMLEscaped(b, sdt.CheckedGlyph)
				b.WriteByte('"')
			}
			if sdt.CheckedFont != "" {
				b.WriteString(` w14:font="`)
				writeXMLEscaped(b, sdt.CheckedFont)
				b.WriteByte('"')
			}
			b.WriteString(`/>`)
		}
		if sdt.UncheckedGlyph != "" || sdt.UncheckedFont != "" {
			b.WriteString(`<w14:uncheckedState`)
			if sdt.UncheckedGlyph != "" {
				b.WriteString(` w14:val="`)
				writeXMLEscaped(b, sdt.UncheckedGlyph)
				b.WriteByte('"')
			}
			if sdt.UncheckedFont != "" {
				b.WriteString(` w14:font="`)
				writeXMLEscaped(b, sdt.UncheckedFont)
				b.WriteByte('"')
			}
			b.WriteString(`/>`)
		}
		b.WriteString(`</w14:checkbox>`)
	case "picture":
		b.WriteString(`<w:picture/>`)
	case "repeatingsection":
		b.WriteString(`<w15:repeatingSection>`)
		if sdt.RepeatingSectionTitle != "" {
			b.WriteString(`<w15:sectionTitle w15:val="`)
			writeXMLEscaped(b, sdt.RepeatingSectionTitle)
			b.WriteString(`"/>`)
		}
		if sdt.DoNotAllowInsertDelete {
			b.WriteString(`<w15:doNotAllowInsertDeleteSection/>`)
		}
		b.WriteString(`</w15:repeatingSection>`)
	case "repeatingsectionitem":
		b.WriteString(`<w15:repeatingSectionItem/>`)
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
		s.writeBlocksInScope(b, part, sdt.Blocks, trailingSectPr, secAvailW)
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

// writeBlocks 为独立块流建立跨段批注与书签结束位置表并顺序写出全部段落、表格与块级内容控件
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, blocks 块级内容切片, trailingSectPr 末块附加的分节属性XML, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeBlocks(b *bytes.Buffer, part string, blocks []WordBlock, trailingSectPr string, secAvailW float64) {
	savedActiveC, savedActiveB := s.activeComments, s.activeBookmarks
	savedEndC, savedEndB := s.commentEndPara, s.bookmarkEndPara
	s.activeComments = make(map[int]bool)
	s.activeBookmarks = make(map[string]int)
	s.commentEndPara, s.bookmarkEndPara = docxScanBlockSpanEnds(blocks, s.expandCommentIDs)
	s.writeBlocksInScope(b, part, blocks, trailingSectPr, secAvailW)
	s.activeComments, s.activeBookmarks = savedActiveC, savedActiveB
	s.commentEndPara, s.bookmarkEndPara = savedEndC, savedEndB
}

// writeBlocksInScope 在当前跨段批注与书签作用域内顺序写出块流内的全部段落、表格与块级内容控件
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, blocks 块级内容切片, trailingSectPr 末块附加的分节属性XML, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeBlocksInScope(b *bytes.Buffer, part string, blocks []WordBlock, trailingSectPr string, secAvailW float64) {
	for i := range blocks {
		blk := &blocks[i]
		sectPr := ""
		if i == len(blocks)-1 {
			sectPr = trailingSectPr
		}
		switch blk.Kind {
		case "paragraph":
			if blk.Paragraph != nil {
				if blk.Paragraph.ListID <= 0 && blk.Paragraph.ListLabel == "" {
					s.activeAutoListKey = ""
					s.activeAutoListNumID = 0
				}
				s.writeParagraph(b, part, blk.Paragraph, sectPr, secAvailW)
			}
		case "table":
			s.activeAutoListKey = ""
			s.activeAutoListNumID = 0
			if blk.Table != nil {
				s.writeTable(b, part, blk.Table, secAvailW)
			}
		case "sdt":
			s.activeAutoListKey = ""
			s.activeAutoListNumID = 0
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

// writeParagraphWithParaID 按ECMA-376顺序序列化单个段落，确保跨段落批注与书签仅首次出现写Start、末次结束写End并支持可选w14:paraId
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
	numID, ilvl := 0, 0
	if p.ListID > 0 || p.ListLabel != "" {
		numID, ilvl = s.registerListLabel(p)
	}
	docxWritePPrBody(&ppr, p, true, numID, ilvl)
	if p.MarkRun != nil {
		docxWriteRPr(&ppr, *p.MarkRun)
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
		if cid < 0 || paraCommentSet[cid] {
			continue
		}
		paraCommentSet[cid] = true
		if s.activeComments == nil {
			s.activeComments = make(map[int]bool)
		}
		if !s.activeComments[cid] {
			s.activeComments[cid] = true
			b.WriteString(`<w:commentRangeStart w:id="`)
			docxWriteInt(b, int64(cid))
			b.WriteString(`"/>`)
		}
	}
	paraBookmarkSet := make(map[string]bool, len(p.Bookmarks))
	orderedBMs := make([]string, 0, len(p.Bookmarks))
	for _, bm := range p.Bookmarks {
		if bm == "" || paraBookmarkSet[bm] {
			continue
		}
		paraBookmarkSet[bm] = true
		orderedBMs = append(orderedBMs, bm)
		if s.activeBookmarks == nil {
			s.activeBookmarks = make(map[string]int)
		}
		if _, open := s.activeBookmarks[bm]; !open {
			s.nextBookmarkID++
			s.activeBookmarks[bm] = s.nextBookmarkID
			b.WriteString(`<w:bookmarkStart w:id="`)
			docxWriteInt(b, int64(s.nextBookmarkID))
			b.WriteString(`" w:name="`)
			writeXMLEscaped(b, bm)
			b.WriteString(`"/>`)
		}
	}
	if p.MathPara != nil {
		if len(p.MathPara.RawXML) > 0 {
			b.Write(p.MathPara.RawXML)
		} else if p.MathPara.PlainText != "" {
			b.WriteString(`<m:oMathPara><m:oMath><m:r><m:t>`)
			writeXMLEscaped(b, p.MathPara.PlainText)
			b.WriteString(`</m:t></m:r></m:oMath></m:oMathPara>`)
		}
	}
	for i := 0; i < len(p.Runs); {
		r := p.Runs[i]
		if (len(r.IfTrueRuns) > 0 || len(r.IfFalseRuns) > 0) && strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "IF") {
			span := r.fieldResultLen
			if span <= 0 {
				span = 1
			}
			if i+span > len(p.Runs) {
				span = len(p.Runs) - i
			}
			s.writeRichIfFieldRuns(b, part, p.Runs[i:i+span], secAvailW, paraCommentSet, paraBookmarkSet)
			i += span
			continue
		}
		if r.SDT != nil {
			s.writeInlineSDT(b, part, r.SDT, secAvailW, paraCommentSet, paraBookmarkSet)
			i++
			continue
		}
		if r.LinkURI != "" {
			uri := r.LinkURI
			j := i + 1
			for j < len(p.Runs) && p.Runs[j].LinkURI == uri && p.Runs[j].SDT == nil && p.Runs[j].tocFieldRole == "" && len(p.Runs[j].IfTrueRuns) == 0 && len(p.Runs[j].IfFalseRuns) == 0 {
				j++
			}
			if strings.HasPrefix(uri, "#") {
				b.WriteString(`<w:hyperlink w:anchor="`)
				writeXMLEscaped(b, strings.TrimPrefix(uri, "#"))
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
	for _, bm := range orderedBMs {
		if s.bookmarkEndPara == nil || s.bookmarkEndPara[bm] == nil || s.bookmarkEndPara[bm] == p {
			if bid, ok := s.activeBookmarks[bm]; ok {
				b.WriteString(`<w:bookmarkEnd w:id="`)
				docxWriteInt(b, int64(bid))
				b.WriteString(`"/>`)
				delete(s.activeBookmarks, bm)
			}
		}
	}
	emittedCommentEnd := make(map[int]bool, len(expandedCids))
	for _, cid := range expandedCids {
		if cid < 0 || emittedCommentEnd[cid] {
			continue
		}
		emittedCommentEnd[cid] = true
		if s.commentEndPara == nil || s.commentEndPara[cid] == nil || s.commentEndPara[cid] == p {
			if s.activeComments[cid] {
				idStr := strconv.Itoa(cid)
				b.WriteString(`<w:commentRangeEnd w:id="`)
				b.WriteString(idStr)
				b.WriteString(`"/><w:r><w:commentReference w:id="`)
				b.WriteString(idStr)
				b.WriteString(`"/></w:r>`)
				delete(s.activeComments, cid)
			}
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
		if cid < 0 || seen[cid] {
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
		if cid >= 0 && !paraComments[cid] {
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
		if bm == "" || paraBookmarks[bm] {
			continue
		}
		s.nextBookmarkID++
		localBmIDs = append(localBmIDs, s.nextBookmarkID)
		b.WriteString(`<w:bookmarkStart w:id="`)
		docxWriteInt(b, int64(s.nextBookmarkID))
		b.WriteString(`" w:name="`)
		writeXMLEscaped(b, bm)
		b.WriteString(`"/>`)
	}
	revTag := ""
	if r.Revision != nil {
		switch strings.ToLower(strings.TrimSpace(r.Revision.Type)) {
		case "ins":
			revTag = "ins"
		case "del":
			revTag = "del"
		case "movefrom":
			revTag = "moveFrom"
		case "moveto":
			revTag = "moveTo"
		}
	}
	if revTag != "" {
		revID := r.Revision.ID
		if revID <= 0 {
			s.nextRevID++
			revID = s.nextRevID
		} else if revID > s.nextRevID {
			s.nextRevID = revID
		}
		b.WriteString(`<w:`)
		b.WriteString(revTag)
		b.WriteString(` w:id="`)
		docxWriteInt(b, int64(revID))
		b.WriteByte('"')
		if r.Revision.Author != "" {
			b.WriteString(` w:author="`)
			writeXMLEscaped(b, r.Revision.Author)
			b.WriteString(`"`)
		}
		if r.Revision.Date != "" {
			b.WriteString(` w:date="`)
			writeXMLEscaped(b, r.Revision.Date)
			b.WriteString(`"`)
		}
		b.WriteString(`>`)
		if revTag == "del" {
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<w:delText xml:space="preserve">`)
			writeXMLEscaped(b, r.Text)
			b.WriteString(`</w:delText></w:r>`)
		} else {
			s.writeRun(b, part, r, secAvailW)
		}
		b.WriteString(`</w:`)
		b.WriteString(revTag)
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
			writeXMLEscaped(b, r.Math.PlainText)
			b.WriteString(`</m:t></m:r></m:oMath>`)
		}
	}
	if r.FormField != nil {
		ff := r.FormField
		ffType := strings.ToUpper(strings.TrimSpace(ff.Type))
		switch ffType {
		case "CHECKBOX", "FORMCHECKBOX":
			ffType = "FORMCHECKBOX"
		case "DROPDOWN", "FORMDROPDOWN":
			ffType = "FORMDROPDOWN"
		default:
			ffType = "FORMTEXT"
		}
		b.WriteString(`<w:r><w:fldChar w:fldCharType="begin"><w:ffData>`)
		if ff.Name != "" {
			b.WriteString(`<w:name w:val="`)
			writeXMLEscaped(b, ff.Name)
			b.WriteString(`"/>`)
		}
		if ff.Enabled != nil && !*ff.Enabled {
			b.WriteString(`<w:enabled w:val="0"/>`)
		} else {
			b.WriteString(`<w:enabled/>`)
		}
		if ff.CalcOnExit {
			b.WriteString(`<w:calcOnExit w:val="1"/>`)
		}
		if ff.HelpText != "" {
			b.WriteString(`<w:helpText w:type="text" w:val="`)
			writeXMLEscaped(b, ff.HelpText)
			b.WriteString(`"/>`)
		}
		if ff.StatusText != "" {
			b.WriteString(`<w:statusText w:type="text" w:val="`)
			writeXMLEscaped(b, ff.StatusText)
			b.WriteString(`"/>`)
		}
		switch ffType {
		case "FORMCHECKBOX":
			b.WriteString(`<w:checkBox><w:sizeAuto/>`)
			if ff.DefaultChecked {
				b.WriteString(`<w:default w:val="1"/>`)
			} else {
				b.WriteString(`<w:default w:val="0"/>`)
			}
			if ff.Checked {
				b.WriteString(`<w:checked w:val="1"/>`)
			} else {
				b.WriteString(`<w:checked w:val="0"/>`)
			}
			b.WriteString(`</w:checkBox>`)
		case "FORMDROPDOWN":
			b.WriteString(`<w:ddList>`)
			if ff.SelectedIndex >= 0 {
				b.WriteString(`<w:result w:val="`)
				docxWriteInt(b, int64(ff.SelectedIndex))
				b.WriteString(`"/>`)
			}
			for _, ent := range ff.ListEntries {
				b.WriteString(`<w:listEntry w:val="`)
				writeXMLEscaped(b, ent)
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:ddList>`)
		default:
			b.WriteString(`<w:textInput>`)
			if ff.DefaultText != "" {
				b.WriteString(`<w:default w:val="`)
				writeXMLEscaped(b, ff.DefaultText)
				b.WriteString(`"/>`)
			}
			if ff.MaxLength > 0 {
				b.WriteString(`<w:maxLength w:val="`)
				docxWriteInt(b, int64(ff.MaxLength))
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:textInput>`)
		}
		b.WriteString(`</w:ffData></w:fldChar></w:r>`)
		b.WriteString(`<w:r><w:instrText xml:space="preserve"> `)
		b.WriteString(ffType)
		b.WriteString(` </w:instrText></w:r>`)
		if ffType != "FORMCHECKBOX" {
			disp := ff.TextValue
			if ffType == "FORMDROPDOWN" {
				if ff.SelectedIndex >= 0 && ff.SelectedIndex < len(ff.ListEntries) {
					disp = ff.ListEntries[ff.SelectedIndex]
				}
			} else if disp == "" {
				disp = ff.DefaultText
			}
			if disp == "" {
				disp = r.Text
			}
			b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<w:t xml:space="preserve">`)
			writeXMLEscaped(b, disp)
			b.WriteString(`</w:t></w:r>`)
		}
		b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
	} else if r.tocFieldRole == "begin" && strings.TrimSpace(r.FieldInstr) != "" {
		b.WriteString(`<w:r><w:fldChar w:fldCharType="begin"/></w:r>`)
		b.WriteString(`<w:r><w:instrText xml:space="preserve"> `)
		writeXMLEscaped(b, strings.TrimSpace(r.FieldInstr))
		b.WriteString(` </w:instrText></w:r>`)
		b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
		if r.Text != "" {
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<w:t xml:space="preserve">`)
			writeXMLEscaped(b, r.Text)
			b.WriteString(`</w:t></w:r>`)
		}
	} else if r.tocFieldRole == "end" {
		if r.Text != "" {
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<w:t xml:space="preserve">`)
			writeXMLEscaped(b, r.Text)
			b.WriteString(`</w:t></w:r>`)
		}
		b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
	} else if strings.TrimSpace(r.FieldInstr) != "" {
		instr := strings.TrimSpace(r.FieldInstr)
		if fmtSw := strings.TrimSpace(r.FieldFormat); fmtSw != "" && !strings.Contains(instr, `\*`) && !strings.Contains(instr, `\#`) && !strings.Contains(instr, `\@`) {
			instr += ` \* ` + fmtSw
		}
		disp := r.Text
		if docxIsDynamicFieldToken(disp) {
			disp = ""
		}
		b.WriteString(`<w:r><w:fldChar w:fldCharType="begin"/></w:r>`)
		b.WriteString(`<w:r><w:instrText xml:space="preserve"> `)
		writeXMLEscaped(b, instr)
		b.WriteString(` </w:instrText></w:r>`)
		b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
		b.WriteString(`<w:r>`)
		docxWriteRPr(b, r)
		b.WriteString(`<w:t xml:space="preserve">`)
		writeXMLEscaped(b, disp)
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
					writeXMLEscaped(b, fp.text)
					b.WriteString(`</w:t></w:r>`)
				}
			}
		} else {
			b.WriteString(`<w:r>`)
			docxWriteRPr(b, r)
			b.WriteString(`<w:t xml:space="preserve">`)
			writeXMLEscaped(b, r.Text)
			b.WriteString(`</w:t></w:r>`)
		}
	}
	if r.Image != nil && (len(r.Image.Data) > 0 || len(r.Image.SVGData) > 0) {
		b.WriteString(`<w:r>`)
		s.writeDrawingImage(b, part, r.Image)
		b.WriteString(`</w:r>`)
	}
	if r.Shape != nil && (r.Shape.Width > 0 && r.Shape.Height > 0 || r.Shape.IsGroup || len(r.Shape.Children) > 0 || len(r.Shape.ChildImages) > 0 || len(r.Shape.ChildCharts) > 0 || len(r.Shape.ChildSmartArts) > 0) {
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

// emitSmartArtRels 优先使用自包含SmartArtParts或源包部件树写出SmartArt全部子部件并返回四类关系ID，同时同步更新dataModelExt/@relId
// 入参: part 宿主部件路径, sa SmartArt图示对象指针
// 返回: string data关系ID, string layout关系ID, string quickStyle关系ID, string color关系ID
func (s *docxWriterState) emitSmartArtRels(part string, sa *WordSmartArt) (dmRID, loRID, qsRID, csRID string) {
	if sa == nil {
		return "", "", "", ""
	}
	if sa.Parts != nil && (len(sa.Parts.DataXML) > 0 || len(sa.Parts.LayoutXML) > 0 || len(sa.Parts.DrawingXML) > 0) {
		idx := s.nextSmartArtID + 1
		for {
			numStr := strconv.Itoa(idx)
			if !s.ow.hasPart("word/diagrams/data"+numStr+".xml") &&
				!s.ow.hasPart("word/diagrams/layout"+numStr+".xml") &&
				!s.ow.hasPart("word/diagrams/quickStyle"+numStr+".xml") &&
				!s.ow.hasPart("word/diagrams/colors"+numStr+".xml") &&
				!s.ow.hasPart("word/diagrams/drawing"+numStr+".xml") {
				break
			}
			idx++
		}
		s.nextSmartArtID = idx
		partsCopy := *sa.Parts
		drRID := ""
		if len(partsCopy.DrawingXML) > 0 {
			drPath := "word/diagrams/drawing" + strconv.Itoa(idx) + ".xml"
			drRID = s.addInternalRel(part, relTypeDiagramDrawing, opcRelRelativePath(part, drPath))
			if len(partsCopy.DataXML) > 0 {
				partsCopy.DataXML = pptxRewriteDataModelDrawingRelID(partsCopy.DataXML, drRID)
			}
		}
		dTarget, lTarget, sTarget, cTarget, _ := writeSmartArtParts(s.ow, "word", idx, &partsCopy)
		if dTarget != "" {
			dmRID = s.addInternalRel(part, relTypeDiagramData, opcRelRelativePath(part, dTarget))
		}
		if lTarget != "" {
			loRID = s.addInternalRel(part, relTypeDiagramLayout, opcRelRelativePath(part, lTarget))
		}
		if sTarget != "" {
			qsRID = s.addInternalRel(part, relTypeDiagramQuickStyle, opcRelRelativePath(part, sTarget))
		}
		if cTarget != "" {
			csRID = s.addInternalRel(part, relTypeDiagramColors, opcRelRelativePath(part, cTarget))
		}
		return dmRID, loRID, qsRID, csRID
	}
	srcPkg := sa.pkg
	if srcPkg == nil {
		srcPkg = s.srcPkg
	}
	srcPart := sa.sourcePart
	if srcPart == "" {
		srcPart = part
	}
	var dataDstPath string
	copyRel := func(origRID, relType string) (string, string) {
		if srcPkg == nil || origRID == "" {
			return "", ""
		}
		target, ok := srcPkg.resolveRel(srcPart, origRID)
		if !ok || target == "" {
			return "", ""
		}
		dst, okCopy := s.copySourcePartTree(srcPkg, target)
		if !okCopy {
			return "", ""
		}
		return s.addInternalRel(part, relType, opcRelRelativePath(part, dst)), dst
	}
	dmRID, dataDstPath = copyRel(sa.dataRID, relTypeDiagramData)
	loRID, _ = copyRel(sa.layoutRID, relTypeDiagramLayout)
	qsRID, _ = copyRel(sa.quickStyleRID, relTypeDiagramQuickStyle)
	csRID, _ = copyRel(sa.colorRID, relTypeDiagramColors)
	if sa.drawingRID != "" {
		if newDrRID, _ := copyRel(sa.drawingRID, relTypeDiagramDrawing); newDrRID != "" && dataDstPath != "" {
			if pi, ok := s.ow.partIndex[strings.ToLower(cleanOPCPartPath(dataDstPath))]; ok && pi >= 0 && pi < len(s.ow.parts) {
				s.ow.parts[pi].data = pptxRewriteDataModelDrawingRelID(s.ow.parts[pi].data, newDrRID)
			}
		}
	}
	return dmRID, loRID, qsRID, csRID
}

// writeDrawingSmartArt 写出SmartArt图示（优先写出自包含SmartArtParts或原包部件树，完全缺失时回落矢量形状）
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
	dmRID, loRID, qsRID, csRID := s.emitSmartArtRels(part, sa)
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
		writeXMLEscaped(b, descr)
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
		s.writeAnchorSuffix(b, sa.Anchor)
		b.WriteString(`</wp:anchor>`)
	}
	b.WriteString(`</w:drawing>`)
}

// writeVMLRun 写出<w:pict>或<w:object>原始VML，自动回写已编辑的文本框内容并单遍无碰撞重映射关系ID
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, v VML或OLE对象指针
func (s *docxWriterState) writeVMLRun(b *bytes.Buffer, part string, v *WordVML) {
	if v == nil || len(v.RawXML) == 0 {
		return
	}
	rawBytes := v.RawXML
	if len(v.textBoxOrder) > 0 && len(v.textBoxes) > 0 {
		dirty := false
		newTexts := make([]string, len(v.textBoxOrder))
		for i, key := range v.textBoxOrder {
			cur := docxBlocksPlainText(v.textBoxes[key])
			newTexts[i] = cur
			if orig, ok := v.textBoxOrig[key]; ok && cur != orig {
				dirty = true
			}
		}
		if dirty {
			rawBytes = patchVMLTextBoxes(rawBytes, newTexts)
		}
	}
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
			idMap := make(map[string]string)
			for _, rel := range rels {
				if rel.ID == "" {
					continue
				}
				needle := []byte(`"` + rel.ID + `"`)
				if !bytes.Contains(rawBytes, needle) {
					continue
				}
				var newRID string
				if strings.EqualFold(rel.TargetMode, "External") {
					newRID = s.addExternalRel(part, rel.Type, rel.Target)
				} else if target := srcPkg.resolveTarget(srcPart, rel.Target); target != "" {
					if dst, ok := s.copySourcePartTree(srcPkg, target); ok {
						newRID = s.addInternalRel(part, rel.Type, opcRelRelativePath(part, dst))
					}
				}
				if newRID != "" && newRID != rel.ID {
					idMap[rel.ID] = newRID
				}
			}
			if len(idMap) > 0 {
				rawBytes = remapVMLRelIDs(rawBytes, idMap)
			}
		}
	}
	b.WriteString(`<w:r>`)
	b.Write(rawBytes)
	b.WriteString(`</w:r>`)
}

// emitChartPart 写出经典或ChartEx图表部件、内嵌Excel工作簿（按需）及样式配色扩展部件并返回宿主关系ID
// 入参: part 宿主部件路径, ch 图表对象指针
// 返回: string 宿主关系ID, bool 是否为ChartEx扩展图表
func (s *docxWriterState) emitChartPart(part string, ch *WordChart) (string, bool) {
	if ch == nil {
		return "", false
	}
	ct, relType, extPrefix, isEx := chartPartMeta(ch.Chart)
	var chartPart string
	if ch.Chart == nil && (ch.pkg == nil || ch.PartPath == "") {
		return "", false
	}
	var rawXML []byte
	var embBytes []byte
	if ch.Chart != nil {
		if chartShouldEmbedWorkbook(ch.Chart) {
			if wb, err := buildChartEmbeddedWorkbook(ch.Chart); err == nil && len(wb) > 0 {
				embBytes = wb
			}
		}
	} else if ch.pkg != nil && ch.PartPath != "" {
		if data, err := ch.pkg.readPart(ch.PartPath); err == nil {
			rawXML = data
			if ch.pkg.contentType(ch.PartPath) == chartExContentType || bytes.Contains(rawXML, []byte("chartex")) {
				ct, relType, extPrefix, isEx = chartExContentType, relTypeChartEx, "chartEx", true
			}
		}
	}
	for {
		s.nextChartID++
		cand := extPrefix + strconv.Itoa(s.nextChartID) + ".xml"
		full := "word/charts/" + cand
		if !s.ow.hasPart(full) && (s.srcPkg == nil || !s.srcPkg.hasPart(full)) {
			chartPart = full
			break
		}
	}
	if ch.Chart != nil {
		extRelID := ""
		if len(embBytes) > 0 {
			var embName, embPath string
			for {
				s.nextEmbedID++
				cand := "Microsoft_Excel_Worksheet" + strconv.Itoa(s.nextEmbedID) + ".xlsx"
				full := "word/embeddings/" + cand
				if !s.ow.hasPart(full) && (s.srcPkg == nil || !s.srcPkg.hasPart(full)) {
					embName = cand
					embPath = full
					break
				}
			}
			s.ow.setDefaultContentType("xlsx", chartEmbeddedWorkbookCT)
			s.ow.addPart(embPath, chartEmbeddedWorkbookCT, embBytes)
			extRelID = s.addInternalRel(chartPart, chartRelTypePackage, "../embeddings/"+embName)
		}
		rawXML = buildChartSpaceXMLWithExternalRel(ch.Chart, extRelID)
	}
	if len(rawXML) == 0 {
		return "", false
	}
	s.ow.addPart(chartPart, ct, rawXML)
	rid := s.addInternalRel(part, relType, opcRelRelativePath(part, chartPart))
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
	return rid, isEx
}

// writeDrawingChart 写出经典c:chart或ChartEx的cx:chart、内嵌Excel工作簿及样式扩展部件
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, ch 图表对象指针
func (s *docxWriterState) writeDrawingChart(b *bytes.Buffer, part string, ch *WordChart) {
	rid, isEx := s.emitChartPart(part, ch)
	if rid == "" {
		return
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
		writeXMLEscaped(b, descr)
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
		s.writeAnchorSuffix(b, ch.Anchor)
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

// writeAnchorPrefix 写出<wp:anchor>通用定位、simplePos、百分比位置、参照系、绕排与docPr前导XML片段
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
	simplePos := false
	hasPctH, hasPctV := false, false
	pctH, pctV := 0.0, 0.0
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
		simplePos = anc.SimplePos
		hasPctH = anc.HasPctPosH
		hasPctV = anc.HasPctPosV
		pctH = anc.PctPosH
		pctV = anc.PctPosV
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
	if simplePos {
		b.WriteString(`" simplePos="1" relativeHeight="`)
	} else {
		b.WriteString(`" simplePos="0" relativeHeight="`)
	}
	b.WriteString(relHeight)
	b.WriteString(`" behindDoc="`)
	b.WriteString(behind)
	b.WriteString(`" locked="0" layoutInCell="`)
	b.WriteString(layoutInCell)
	b.WriteString(`" allowOverlap="`)
	b.WriteString(allowOverlap)
	b.WriteString(`">`)
	if simplePos {
		b.WriteString(`<wp:simplePos x="`)
		docxWriteInt(b, ptToEMU(x))
		b.WriteString(`" y="`)
		docxWriteInt(b, ptToEMU(y))
		b.WriteString(`"/>`)
	} else {
		b.WriteString(`<wp:simplePos x="0" y="0"/>`)
	}
	if alignH != "" {
		b.WriteString(`<wp:positionH relativeFrom="`)
		b.WriteString(relH)
		b.WriteString(`"><wp:align>`)
		b.WriteString(alignH)
		b.WriteString(`</wp:align></wp:positionH>`)
	} else if hasPctH {
		b.WriteString(`<wp:positionH relativeFrom="`)
		b.WriteString(relH)
		b.WriteString(`"><wp14:pctPosHOffset>`)
		docxWriteInt(b, int64(math.Round(pctH*100000.0)))
		b.WriteString(`</wp14:pctPosHOffset></wp:positionH>`)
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
	} else if hasPctV {
		b.WriteString(`<wp:positionV relativeFrom="`)
		b.WriteString(relV)
		b.WriteString(`"><wp14:pctPosVOffset>`)
		docxWriteInt(b, int64(math.Round(pctV*100000.0)))
		b.WriteString(`</wp14:pctPosVOffset></wp:positionV>`)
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
	writeXMLEscaped(b, descr)
	b.WriteString(`"/>`)
	if lockAspect {
		b.WriteString(`<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>`)
	} else {
		b.WriteString(`<wp:cNvGraphicFramePr/>`)
	}
}

// writeRichIfFieldRuns 序列化含富文本真假分支（样式、超链接、图片）的复杂IF域，还原条件中嵌套域占位符并无损写出结果Run切片
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, resultRuns 当前生效结果Run切片（首项含FieldInstr与分支定义）, secAvailW 节正文可用宽度, paraCommentSet 段落级批注集合, paraBookmarkSet 段落级书签集合
func (s *docxWriterState) writeRichIfFieldRuns(b *bytes.Buffer, part string, resultRuns []WordRun, secAvailW float64, paraCommentSet map[int]bool, paraBookmarkSet map[string]bool) {
	if len(resultRuns) == 0 {
		return
	}
	head := resultRuns[0]
	toks := docxTokenizeFieldInstr(strings.TrimSpace(head.FieldInstr))
	b.WriteString(`<w:r><w:fldChar w:fldCharType="begin"/></w:r>`)
	findNestedToken := func(s string) (start, end int, instr string, found bool) {
		fixed := [6][2]string{
			{docxFieldPageToken, " PAGE "},
			{docxFieldNumPagesToken, " NUMPAGES "},
			{docxFieldSectionPagesToken, " SECTIONPAGES "},
			{docxFieldSectionToken, " SECTION "},
			{docxFieldNumWordsToken, " NUMWORDS "},
			{docxFieldNumCharsToken, " NUMCHARS "},
		}
		bestPos := -1
		for _, pair := range fixed {
			if idx := strings.Index(s, pair[0]); idx >= 0 && (bestPos < 0 || idx < bestPos) {
				bestPos = idx
				start = idx
				end = idx + len(pair[0])
				instr = pair[1]
				found = true
			}
		}
		prefixed := [4][2]string{
			{docxFieldPageRefPrefix, " PAGEREF "},
			{docxFieldRefPrefix, " REF "},
			{docxFieldStyleRefPrefix, " STYLEREF "},
			{docxFieldNoteRefPrefix, " NOTEREF "},
		}
		for _, pair := range prefixed {
			if idx := strings.Index(s, pair[0]); idx >= 0 && (bestPos < 0 || idx < bestPos) {
				if closeOff := strings.Index(s[idx+len(pair[0]):], docxFieldTokenSuffix); closeOff >= 0 {
					arg := strings.TrimSpace(s[idx+len(pair[0]) : idx+len(pair[0])+closeOff])
					bestPos = idx
					start = idx
					end = idx + len(pair[0]) + closeOff + len(docxFieldTokenSuffix)
					instr = pair[1] + arg + " "
					found = true
				}
			}
		}
		return start, end, instr, found
	}
	writeEscInstr := func(txt string) {
		if txt == "" {
			return
		}
		b.WriteString(`<w:r><w:instrText xml:space="preserve">`)
		writeXMLEscaped(b, txt)
		b.WriteString(`</w:instrText></w:r>`)
	}
	writeNestedSubField := func(instr string) {
		b.WriteString(`<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve">`)
		writeXMLEscaped(b, instr)
		b.WriteString(`</w:instrText></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`)
	}
	writeCondArg := func(v string) {
		st, en, instr, ok := findNestedToken(v)
		if !ok {
			writeEscInstr(`"` + strings.ReplaceAll(strings.ReplaceAll(v, `\`, `\\`), `"`, `\"`) + `"`)
			return
		}
		if st == 0 && en == len(v) {
			writeNestedSubField(instr)
			return
		}
		writeEscInstr(`"`)
		rem := v
		for len(rem) > 0 {
			s0, e0, ins, hit := findNestedToken(rem)
			if !hit {
				writeEscInstr(strings.ReplaceAll(strings.ReplaceAll(rem, `\`, `\\`), `"`, `\"`))
				break
			}
			if s0 > 0 {
				lit := rem[:s0]
				writeEscInstr(strings.ReplaceAll(strings.ReplaceAll(lit, `\`, `\\`), `"`, `\"`))
			}
			writeNestedSubField(ins)
			rem = rem[e0:]
		}
		writeEscInstr(`"`)
	}
	writeBranchInstr := func(branch []WordRun) {
		b.WriteString(`<w:r><w:instrText xml:space="preserve"> "</w:instrText></w:r>`)
		for _, br := range branch {
			if br.LinkURI != "" {
				if strings.HasPrefix(br.LinkURI, "#") {
					b.WriteString(`<w:hyperlink w:anchor="`)
					writeXMLEscaped(b, strings.TrimPrefix(br.LinkURI, "#"))
					b.WriteString(`">`)
				} else {
					rid := s.addExternalRel(part, relTypeHyperlink, br.LinkURI)
					b.WriteString(`<w:hyperlink r:id="`)
					b.WriteString(rid)
					b.WriteString(`">`)
				}
			}
			if br.Text != "" {
				esc := strings.ReplaceAll(strings.ReplaceAll(br.Text, `\`, `\\`), `"`, `\"`)
				b.WriteString(`<w:r>`)
				docxWriteRPr(b, br)
				b.WriteString(`<w:instrText xml:space="preserve">`)
				writeXMLEscaped(b, esc)
				b.WriteString(`</w:instrText></w:r>`)
			}
			if br.Image != nil && (len(br.Image.Data) > 0 || len(br.Image.SVGData) > 0) {
				b.WriteString(`<w:r>`)
				s.writeDrawingImage(b, part, br.Image)
				b.WriteString(`</w:r>`)
			}
			if br.LinkURI != "" {
				b.WriteString(`</w:hyperlink>`)
			}
		}
		b.WriteString(`<w:r><w:instrText xml:space="preserve">"</w:instrText></w:r>`)
	}
	if len(toks) >= 4 {
		writeEscInstr(" IF ")
		writeCondArg(toks[1])
		writeEscInstr(" " + toks[2] + " ")
		writeCondArg(toks[3])
	} else {
		rem := strings.TrimSpace(head.FieldInstr)
		writeEscInstr(" ")
		for len(rem) > 0 {
			s0, e0, ins, hit := findNestedToken(rem)
			if !hit {
				writeEscInstr(rem)
				break
			}
			if s0 > 0 {
				writeEscInstr(rem[:s0])
			}
			writeNestedSubField(ins)
			rem = rem[e0:]
		}
	}
	writeBranchInstr(head.IfTrueRuns)
	writeBranchInstr(head.IfFalseRuns)
	b.WriteString(`<w:r><w:instrText xml:space="preserve"> </w:instrText></w:r>`)
	b.WriteString(`<w:r><w:fldChar w:fldCharType="separate"/></w:r>`)
	for i := range resultRuns {
		cp := resultRuns[i]
		cp.FieldInstr = ""
		cp.FieldFormat = ""
		cp.IfTrueRuns = nil
		cp.IfFalseRuns = nil
		if cp.LinkURI != "" {
			if strings.HasPrefix(cp.LinkURI, "#") {
				b.WriteString(`<w:hyperlink w:anchor="`)
				writeXMLEscaped(b, strings.TrimPrefix(cp.LinkURI, "#"))
				b.WriteString(`">`)
			} else {
				rid := s.addExternalRel(part, relTypeHyperlink, cp.LinkURI)
				b.WriteString(`<w:hyperlink r:id="`)
				b.WriteString(rid)
				b.WriteString(`">`)
			}
			s.writeRunScopedWithBookmarks(b, part, cp, secAvailW, paraCommentSet, paraBookmarkSet)
			b.WriteString(`</w:hyperlink>`)
		} else {
			s.writeRunScopedWithBookmarks(b, part, cp, secAvailW, paraCommentSet, paraBookmarkSet)
		}
	}
	b.WriteString(`<w:r><w:fldChar w:fldCharType="end"/></w:r>`)
}

// writeAnchorSuffix 在</wp:anchor>前写出wp14:sizeRelH与wp14:sizeRelV相对百分比尺寸节点（优先使用独立SizeRelFromH/V）
// 入参: b 目标字节缓冲区, anc 可选锚点定位配置
func (s *docxWriterState) writeAnchorSuffix(b *bytes.Buffer, anc *WordAnchor) {
	if anc == nil {
		return
	}
	if anc.PctWidth > 0 {
		relH := strings.TrimSpace(anc.SizeRelFromH)
		if relH == "" {
			relH = strings.TrimSpace(anc.RelFromH)
		}
		if relH == "" || relH == "column" || relH == "character" {
			relH = "margin"
		}
		b.WriteString(`<wp14:sizeRelH relativeFrom="`)
		b.WriteString(relH)
		b.WriteString(`"><wp14:pctWidth>`)
		docxWriteInt(b, int64(math.Round(anc.PctWidth*100000.0)))
		b.WriteString(`</wp14:pctWidth></wp14:sizeRelH>`)
	}
	if anc.PctHeight > 0 {
		relV := strings.TrimSpace(anc.SizeRelFromV)
		if relV == "" {
			relV = strings.TrimSpace(anc.RelFromV)
		}
		if relV == "" || relV == "paragraph" || relV == "line" {
			relV = "margin"
		}
		b.WriteString(`<wp14:sizeRelV relativeFrom="`)
		b.WriteString(relV)
		b.WriteString(`"><wp14:pctHeight>`)
		docxWriteInt(b, int64(math.Round(anc.PctHeight*100000.0)))
		b.WriteString(`</wp14:pctHeight></wp14:sizeRelV>`)
	}
}

// writePicBody 序列化单个<pic:pic>元素（支持SVG双存、像素效果、裁剪、旋转翻转、预设几何调节值、描边与视觉特效）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, img 图像对象指针, picID 图片对象ID文本, name 图片名称, offX 相对左上角X偏移，单位pt, offY 相对左上角Y偏移，单位pt
func (s *docxWriterState) writePicBody(b *bytes.Buffer, part string, img *WordImage, picID, name string, offX, offY float64) {
	mainRID, svgRID := s.registerImagePair(part, img)
	ox := strconv.FormatInt(ptToEMU(offX), 10)
	oy := strconv.FormatInt(ptToEMU(offY), 10)
	cx := strconv.FormatInt(ptToEMU(math.Max(img.Width, 1)), 10)
	cy := strconv.FormatInt(ptToEMU(math.Max(img.Height, 1)), 10)
	b.WriteString(`<pic:pic><pic:nvPicPr><pic:cNvPr id="`)
	b.WriteString(picID)
	b.WriteString(`" name="`)
	b.WriteString(name)
	b.WriteString(`"/><pic:cNvPicPr/></pic:nvPicPr>`)
	b.WriteString(`<pic:blipFill>`)
	var blipInner bytes.Buffer
	docxWriteDMLBlipEffects(&blipInner, img.ImageEffects)
	if svgRID != "" {
		blipInner.WriteString(`<a:extLst><a:ext uri="`)
		blipInner.WriteString(docxSVGExtURI)
		blipInner.WriteString(`"><asvg:svgBlip xmlns:asvg="`)
		blipInner.WriteString(docxNSSVGBlip)
		blipInner.WriteString(`" r:embed="`)
		blipInner.WriteString(svgRID)
		blipInner.WriteString(`"/></a:ext></a:extLst>`)
	}
	b.WriteString(`<a:blip r:embed="`)
	b.WriteString(mainRID)
	if blipInner.Len() > 0 {
		b.WriteString(`">`)
		b.Write(blipInner.Bytes())
		b.WriteString(`</a:blip>`)
	} else {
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
	b.WriteString(`><a:off x="`)
	b.WriteString(ox)
	b.WriteString(`" y="`)
	b.WriteString(oy)
	b.WriteString(`"/><a:ext cx="`)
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
	b.WriteString(`">`)
	docxWriteDMLAdjustValues(b, img.AdjustValues)
	b.WriteString(`</a:prstGeom>`)
	docxWriteDMLStroke(b, img.Stroke)
	docxWriteDMLEffects(b, img.Effects)
	b.WriteString(`</pic:spPr></pic:pic>`)
}

// writeDrawingImage 按Word16严格Schema顺序写出内嵌或浮动图像（支持哈希去重、SVG双存、旋转翻转、像素效果、预设裁剪、边框与视觉特效）
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, img 图像对象指针
func (s *docxWriterState) writeDrawingImage(b *bytes.Buffer, part string, img *WordImage) {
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
		writeXMLEscaped(b, descr)
		b.WriteString(`"/>`)
		b.WriteString(`<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>`)
	} else {
		s.writeAnchorPrefix(b, cx, cy, docPrID, name, descr, img.X, img.Y, img.Wrap, img.BehindDoc, img.Anchor, true)
	}
	b.WriteString(`<a:graphic><a:graphicData uri="`)
	b.WriteString(docxNSPic)
	b.WriteString(`">`)
	s.writePicBody(b, part, img, picID, name, 0, 0)
	b.WriteString(`</a:graphicData></a:graphic>`)
	if isInline {
		b.WriteString(`</wp:inline>`)
	} else {
		s.writeAnchorSuffix(b, img.Anchor)
		b.WriteString(`</wp:anchor>`)
	}
	b.WriteString(`</w:drawing>`)
}

// writeWSPShapeBody 序列化单个<wps:wsp>或<wps:cxnSp>矢量形状元素体（含自定义几何、调节值、效果、裁剪与bodyPr自动缩放）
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
		if sh.IsConnector {
			preset = "line"
		} else {
			preset = "rect"
		}
	}
	rootTag := "wsp"
	if sh.IsConnector {
		rootTag = "cxnSp"
		b.WriteString(`<wps:cxnSp><wps:cNvCnPr/><wps:spPr><a:xfrm`)
	} else {
		b.WriteString(`<wps:wsp><wps:cNvSpPr/><wps:spPr><a:xfrm`)
	}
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
	if sh.CustomPath != nil && !sh.CustomPath.Empty() {
		docxWriteDMLCustomGeom(b, sh.CustomPath, sh.CustomTextRect, w, h)
	} else {
		b.WriteString(`<a:prstGeom prst="`)
		b.WriteString(preset)
		b.WriteString(`">`)
		docxWriteDMLAdjustValues(b, sh.AdjustValues)
		b.WriteString(`</a:prstGeom>`)
	}
	if len(sh.BlipData) > 0 {
		rid := s.registerMediaBytes(part, sh.BlipFormat, sh.BlipData)
		var blipInner bytes.Buffer
		docxWriteDMLBlipEffects(&blipInner, sh.ImageEffects)
		b.WriteString(`<a:blipFill><a:blip r:embed="`)
		b.WriteString(rid)
		if blipInner.Len() > 0 {
			b.WriteString(`">`)
			b.Write(blipInner.Bytes())
			b.WriteString(`</a:blip>`)
		} else {
			b.WriteString(`"/>`)
		}
		if !sh.BlipCrop.Empty() && (sh.BlipCrop.Min.X > 0 || sh.BlipCrop.Min.Y > 0 || sh.BlipCrop.Max.X < 1 || sh.BlipCrop.Max.Y < 1) {
			b.WriteString(`<a:srcRect l="`)
			docxWriteInt(b, int64(math.Round(clamp01(sh.BlipCrop.Min.X)*100000)))
			b.WriteString(`" t="`)
			docxWriteInt(b, int64(math.Round(clamp01(sh.BlipCrop.Min.Y)*100000)))
			b.WriteString(`" r="`)
			docxWriteInt(b, int64(math.Round(clamp01(1-sh.BlipCrop.Max.X)*100000)))
			b.WriteString(`" b="`)
			docxWriteInt(b, int64(math.Round(clamp01(1-sh.BlipCrop.Max.Y)*100000)))
			b.WriteString(`"/>`)
		}
		b.WriteString(`<a:stretch><a:fillRect/></a:stretch></a:blipFill>`)
	} else {
		docxWriteDMLFill(b, sh.Fill)
	}
	docxWriteDMLStroke(b, sh.Stroke)
	docxWriteDMLEffects(b, sh.Effects)
	if sh.Scene3D != nil || sh.Shape3D != nil {
		b.Write(appendDML3DXML(nil, sh.Scene3D, sh.Shape3D))
	}
	b.WriteString(`</wps:spPr>`)
	if !sh.IsConnector {
		if len(sh.Blocks) > 0 {
			savedKey, savedNum := s.activeAutoListKey, s.activeAutoListNumID
			s.activeAutoListKey, s.activeAutoListNumID = "", 0
			b.WriteString(`<wps:txbx><w:txbxContent>`)
			s.writeBlocks(b, part, sh.Blocks, "", math.Max(w-14.4, 24.0))
			b.WriteString(`</w:txbxContent></wps:txbx>`)
			s.activeAutoListKey, s.activeAutoListNumID = savedKey, savedNum
		} else if len(sh.Paragraphs) > 0 {
			savedKey, savedNum := s.activeAutoListKey, s.activeAutoListNumID
			s.activeAutoListKey, s.activeAutoListNumID = "", 0
			b.WriteString(`<wps:txbx><w:txbxContent>`)
			for i := range sh.Paragraphs {
				s.writeParagraph(b, part, &sh.Paragraphs[i], "", math.Max(w-14.4, 24.0))
			}
			b.WriteString(`</w:txbxContent></wps:txbx>`)
			s.activeAutoListKey, s.activeAutoListNumID = savedKey, savedNum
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
		af := strings.ToLower(strings.TrimSpace(sh.TextAutoFit))
		var bodyInner bytes.Buffer
		if sh.TextWarp != "" {
			bodyInner.WriteString(`<a:prstTxWarp prst="`)
			writeXMLEscaped(&bodyInner, sh.TextWarp)
			bodyInner.WriteString(`">`)
			docxWriteDMLAdjustValues(&bodyInner, sh.TextWarpAdjusts)
			bodyInner.WriteString(`</a:prstTxWarp>`)
		}
		if af == "shape" || af == "spautofit" {
			bodyInner.WriteString(`<a:spAutoFit/>`)
		} else if af == "none" || af == "noautofit" {
			bodyInner.WriteString(`<a:noAutofit/>`)
		} else if af == "norm" || af == "normautofit" || (sh.TextFontScale > 0 && sh.TextFontScale < 0.999) || sh.TextLnSpcReduction > 0 {
			bodyInner.WriteString(`<a:normAutofit`)
			if sh.TextFontScale > 0 && sh.TextFontScale < 0.999 {
				bodyInner.WriteString(` fontScale="`)
				docxWriteInt(&bodyInner, int64(math.Round(sh.TextFontScale*100000.0)))
				bodyInner.WriteByte('"')
			}
			if sh.TextLnSpcReduction > 0 {
				bodyInner.WriteString(` lnSpcReduction="`)
				docxWriteInt(&bodyInner, int64(math.Round(sh.TextLnSpcReduction*100000.0)))
				bodyInner.WriteByte('"')
			}
			bodyInner.WriteString(`/>`)
		}
		if bodyInner.Len() > 0 {
			b.WriteByte('>')
			b.Write(bodyInner.Bytes())
			b.WriteString(`</wps:bodyPr>`)
		} else {
			b.WriteString(`/>`)
		}
	}
	b.WriteString(`</wps:`)
	b.WriteString(rootTag)
	b.WriteByte('>')
}

// writeWPGGroupBody 递归序列化<wpg:wgp>组合形状及其子形状、子图片、子图表与子SmartArt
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
	b.WriteString(`"/></a:xfrm>`)
	docxWriteDMLEffects(b, grp.Effects)
	b.WriteString(`</wpg:grpSpPr>`)
	for _, ch := range grp.Children {
		if ch == nil {
			continue
		}
		if ch.IsGroup || len(ch.Children) > 0 || len(ch.ChildImages) > 0 || len(ch.ChildCharts) > 0 || len(ch.ChildSmartArts) > 0 {
			s.writeWPGGroupBody(b, part, ch, ch.X, ch.Y)
		} else {
			s.writeWSPShapeBody(b, part, ch, ch.X, ch.Y)
		}
	}
	for _, im := range grp.ChildImages {
		if im == nil || (len(im.Data) == 0 && len(im.SVGData) == 0) {
			continue
		}
		picID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		s.writePicBody(b, part, im, picID, "Picture "+picID, im.X, im.Y)
	}
	for _, ch := range grp.ChildCharts {
		rid, isEx := s.emitChartPart(part, ch)
		if rid == "" {
			continue
		}
		gfID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		b.WriteString(`<wpg:graphicFrame><wpg:cNvPr id="`)
		b.WriteString(gfID)
		b.WriteString(`" name="Chart `)
		b.WriteString(gfID)
		b.WriteString(`"/><wpg:cNvFrPr/><wpg:xfrm><a:off x="`)
		docxWriteInt(b, ptToEMU(ch.X))
		b.WriteString(`" y="`)
		docxWriteInt(b, ptToEMU(ch.Y))
		b.WriteString(`"/><a:ext cx="`)
		docxWriteInt(b, ptToEMU(math.Max(ch.Width, 1)))
		b.WriteString(`" cy="`)
		docxWriteInt(b, ptToEMU(math.Max(ch.Height, 1)))
		b.WriteString(`"/></wpg:xfrm><a:graphic><a:graphicData uri="`)
		if isEx {
			b.WriteString(docxNSCX)
			b.WriteString(`"><cx:chart xmlns:cx="`)
			b.WriteString(docxNSCX)
			b.WriteString(`" xmlns:r="`)
			b.WriteString(docxNSRel)
			b.WriteString(`" r:id="`)
			b.WriteString(rid)
			b.WriteString(`"/>`)
		} else {
			b.WriteString(docxNSChart)
			b.WriteString(`"><c:chart xmlns:c="`)
			b.WriteString(docxNSChart)
			b.WriteString(`" xmlns:r="`)
			b.WriteString(docxNSRel)
			b.WriteString(`" r:id="`)
			b.WriteString(rid)
			b.WriteString(`"/>`)
		}
		b.WriteString(`</a:graphicData></a:graphic></wpg:graphicFrame>`)
	}
	for _, sa := range grp.ChildSmartArts {
		dmRID, loRID, qsRID, csRID := s.emitSmartArtRels(part, sa)
		if dmRID == "" && loRID == "" {
			continue
		}
		gfID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		b.WriteString(`<wpg:graphicFrame><wpg:cNvPr id="`)
		b.WriteString(gfID)
		b.WriteString(`" name="Diagram `)
		b.WriteString(gfID)
		b.WriteString(`"/><wpg:cNvFrPr/><wpg:xfrm><a:off x="`)
		docxWriteInt(b, ptToEMU(sa.X))
		b.WriteString(`" y="`)
		docxWriteInt(b, ptToEMU(sa.Y))
		b.WriteString(`"/><a:ext cx="`)
		docxWriteInt(b, ptToEMU(math.Max(sa.Width, 1)))
		b.WriteString(`" cy="`)
		docxWriteInt(b, ptToEMU(math.Max(sa.Height, 1)))
		b.WriteString(`"/></wpg:xfrm><a:graphic><a:graphicData uri="`)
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
		b.WriteString(`/></a:graphicData></a:graphic></wpg:graphicFrame>`)
	}
	b.WriteString(`</wpg:wgp>`)
}

// writeWPCCanvasBody 序列化<wpc:wpc>Word绘图画布及其背景、整体边框与内部全部子形状/组合/图片/图表/SmartArt
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, cv 绘图画布对象指针
func (s *docxWriterState) writeWPCCanvasBody(b *bytes.Buffer, part string, cv *WordShape) {
	b.WriteString(`<wpc:wpc>`)
	if cv.Fill != nil {
		b.WriteString(`<wpc:bg>`)
		docxWriteDMLFill(b, cv.Fill)
		b.WriteString(`</wpc:bg>`)
	} else {
		b.WriteString(`<wpc:bg/>`)
	}
	if cv.Stroke != nil || cv.Effects != nil {
		b.WriteString(`<wpc:whole>`)
		docxWriteDMLStroke(b, cv.Stroke)
		docxWriteDMLEffects(b, cv.Effects)
		b.WriteString(`</wpc:whole>`)
	} else {
		b.WriteString(`<wpc:whole/>`)
	}
	for _, ch := range cv.Children {
		if ch == nil {
			continue
		}
		if ch.IsGroup || len(ch.Children) > 0 || len(ch.ChildImages) > 0 || len(ch.ChildCharts) > 0 || len(ch.ChildSmartArts) > 0 {
			s.writeWPGGroupBody(b, part, ch, ch.X, ch.Y)
		} else {
			s.writeWSPShapeBody(b, part, ch, ch.X, ch.Y)
		}
	}
	for _, im := range cv.ChildImages {
		if im == nil || (len(im.Data) == 0 && len(im.SVGData) == 0) {
			continue
		}
		picID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		s.writePicBody(b, part, im, picID, "Picture "+picID, im.X, im.Y)
	}
	for _, ch := range cv.ChildCharts {
		rid, isEx := s.emitChartPart(part, ch)
		if rid == "" {
			continue
		}
		gfID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		b.WriteString(`<wpc:graphicFrame><wpc:cNvPr id="`)
		b.WriteString(gfID)
		b.WriteString(`" name="Chart `)
		b.WriteString(gfID)
		b.WriteString(`"/><wpc:cNvFrPr/><wpc:xfrm><a:off x="`)
		docxWriteInt(b, ptToEMU(ch.X))
		b.WriteString(`" y="`)
		docxWriteInt(b, ptToEMU(ch.Y))
		b.WriteString(`"/><a:ext cx="`)
		docxWriteInt(b, ptToEMU(math.Max(ch.Width, 1)))
		b.WriteString(`" cy="`)
		docxWriteInt(b, ptToEMU(math.Max(ch.Height, 1)))
		b.WriteString(`"/></wpc:xfrm><a:graphic><a:graphicData uri="`)
		if isEx {
			b.WriteString(docxNSCX)
			b.WriteString(`"><cx:chart xmlns:cx="`)
			b.WriteString(docxNSCX)
			b.WriteString(`" xmlns:r="`)
			b.WriteString(docxNSRel)
			b.WriteString(`" r:id="`)
			b.WriteString(rid)
			b.WriteString(`"/>`)
		} else {
			b.WriteString(docxNSChart)
			b.WriteString(`"><c:chart xmlns:c="`)
			b.WriteString(docxNSChart)
			b.WriteString(`" xmlns:r="`)
			b.WriteString(docxNSRel)
			b.WriteString(`" r:id="`)
			b.WriteString(rid)
			b.WriteString(`"/>`)
		}
		b.WriteString(`</a:graphicData></a:graphic></wpc:graphicFrame>`)
	}
	for _, sa := range cv.ChildSmartArts {
		dmRID, loRID, qsRID, csRID := s.emitSmartArtRels(part, sa)
		if dmRID == "" && loRID == "" {
			continue
		}
		gfID := strconv.Itoa(s.nextDocPrID)
		s.nextDocPrID++
		b.WriteString(`<wpc:graphicFrame><wpc:cNvPr id="`)
		b.WriteString(gfID)
		b.WriteString(`" name="Diagram `)
		b.WriteString(gfID)
		b.WriteString(`"/><wpc:cNvFrPr/><wpc:xfrm><a:off x="`)
		docxWriteInt(b, ptToEMU(sa.X))
		b.WriteString(`" y="`)
		docxWriteInt(b, ptToEMU(sa.Y))
		b.WriteString(`"/><a:ext cx="`)
		docxWriteInt(b, ptToEMU(math.Max(sa.Width, 1)))
		b.WriteString(`" cy="`)
		docxWriteInt(b, ptToEMU(math.Max(sa.Height, 1)))
		b.WriteString(`"/></wpc:xfrm><a:graphic><a:graphicData uri="`)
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
		b.WriteString(`/></a:graphicData></a:graphic></wpc:graphicFrame>`)
	}
	b.WriteString(`</wpc:wpc>`)
}

// writeDrawingShape 写出DrawingML矢量形状、<wpg:wgp>组合形状或<wpc:wpc>绘图画布
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, sh 矢量形状、组合或画布对象指针, secAvailW 正文可用宽度，单位pt
func (s *docxWriterState) writeDrawingShape(b *bytes.Buffer, part string, sh *WordShape, secAvailW float64) {
	w, h := sh.Width, sh.Height
	isCanvas := sh.IsCanvas
	isGroup := !isCanvas && (sh.IsGroup || len(sh.Children) > 0 || len(sh.ChildImages) > 0 || len(sh.ChildCharts) > 0 || len(sh.ChildSmartArts) > 0)
	if (w <= 0 || h <= 0) && (isGroup || isCanvas) {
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
		for _, im := range sh.ChildImages {
			if im != nil {
				if im.X+im.Width > w {
					w = im.X + im.Width
				}
				if im.Y+im.Height > h {
					h = im.Y + im.Height
				}
			}
		}
		for _, ch := range sh.ChildCharts {
			if ch != nil {
				if ch.X+ch.Width > w {
					w = ch.X + ch.Width
				}
				if ch.Y+ch.Height > h {
					h = ch.Y + ch.Height
				}
			}
		}
		for _, sa := range sh.ChildSmartArts {
			if sa != nil {
				if sa.X+sa.Width > w {
					w = sa.X + sa.Width
				}
				if sa.Y+sa.Height > h {
					h = sa.Y + sa.Height
				}
			}
		}
	}
	cx := strconv.FormatInt(ptToEMU(math.Max(w, 1)), 10)
	cy := strconv.FormatInt(ptToEMU(math.Max(h, 1)), 10)
	docPrID := strconv.Itoa(s.nextDocPrID)
	s.nextDocPrID++
	name := "Shape " + docPrID
	if isCanvas {
		name = "Canvas " + docPrID
	} else if isGroup {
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
	if isCanvas {
		b.WriteString(`<a:graphic><a:graphicData uri="`)
		b.WriteString(docxNSWPC)
		b.WriteString(`">`)
		s.writeWPCCanvasBody(b, part, sh)
		b.WriteString(`</a:graphicData></a:graphic>`)
	} else if isGroup {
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
		s.writeAnchorSuffix(b, sh.Anchor)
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
		writeXMLEscaped(b, tbl.StyleID)
		b.WriteString(`"/>`)
	}
	if tbl.RTL {
		b.WriteString(`<w:bidiVisual/>`)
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
		if tf.HasLeftFromText || tf.LeftFromText > 0 {
			b.WriteString(` w:leftFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.LeftFromText))
			b.WriteByte('"')
		}
		if tf.HasRightFromText || tf.RightFromText > 0 {
			b.WriteString(` w:rightFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.RightFromText))
			b.WriteByte('"')
		}
		if tf.HasTopFromText || tf.TopFromText > 0 {
			b.WriteString(` w:topFromText="`)
			docxWriteInt(b, docxPtToTwips(tf.TopFromText))
			b.WriteByte('"')
		}
		if tf.HasBottomFromText || tf.BottomFromText > 0 {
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
	docxWriteWordShd(b, tbl.Shading, tbl.ShadingPaint)
	if tbl.HasLayout && tbl.LayoutFixed {
		b.WriteString(`<w:tblLayout w:type="fixed"/>`)
	} else {
		b.WriteString(`<w:tblLayout w:type="autofit"/>`)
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
	if tbl.Look != nil {
		docxWriteTableLookXML(b, tbl.Look)
	}
	if tbl.Revision != nil && strings.EqualFold(tbl.Revision.Type, "tblPrChange") {
		docxWriteRevChangeTag(b, "tblPrChange", "tblPr", tbl.Revision)
	}
	b.WriteString(`</w:tblPr><w:tblGrid>`)
	for _, cw := range colWidths {
		b.WriteString(`<w:gridCol w:w="`)
		docxWriteInt(b, docxPtToTwips(cw))
		b.WriteString(`"/>`)
	}
	b.WriteString(`</w:tblGrid>`)
	var openOuterSDT *WordSDT
	for _, row := range tbl.Rows {
		var wantOuter *WordSDT
		if row.SDT != nil && row.SDT.OuterSDT != nil {
			wantOuter = row.SDT.OuterSDT
		}
		if openOuterSDT != nil && openOuterSDT != wantOuter {
			b.WriteString(`</w:sdtContent></w:sdt>`)
			openOuterSDT = nil
		}
		if wantOuter != nil && openOuterSDT != wantOuter {
			b.WriteString(`<w:sdt>`)
			s.writeSDTPr(b, wantOuter)
			b.WriteString(`<w:sdtContent>`)
			openOuterSDT = wantOuter
		}
		if row.SDT != nil {
			b.WriteString(`<w:sdt>`)
			s.writeSDTPr(b, row.SDT)
			b.WriteString(`<w:sdtContent>`)
		}
		b.WriteString(`<w:tr>`)
		if row.Height > 0 || row.CantSplit || row.IsHeader || row.GridBefore > 0 || row.GridAfter > 0 || row.WidthBefore > 0 || row.WidthAfter > 0 || row.Revision != nil {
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
			if row.WidthBefore > 0 {
				b.WriteString(`<w:wBefore w:w="`)
				docxWriteInt(b, docxPtToTwips(row.WidthBefore))
				b.WriteString(`" w:type="dxa"/>`)
			}
			if row.WidthAfter > 0 {
				b.WriteString(`<w:wAfter w:w="`)
				docxWriteInt(b, docxPtToTwips(row.WidthAfter))
				b.WriteString(`" w:type="dxa"/>`)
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
			if row.Revision != nil {
				rt := strings.ToLower(strings.TrimSpace(row.Revision.Type))
				if rt == "ins" || rt == "del" {
					rid := row.Revision.ID
					if rid <= 0 {
						s.nextRevID++
						rid = s.nextRevID
					}
					b.WriteString(`<w:`)
					b.WriteString(rt)
					b.WriteString(` w:id="`)
					docxWriteInt(b, int64(rid))
					b.WriteByte('"')
					if row.Revision.Author != "" {
						b.WriteString(` w:author="`)
						writeXMLEscaped(b, row.Revision.Author)
						b.WriteByte('"')
					}
					if row.Revision.Date != "" {
						b.WriteString(` w:date="`)
						writeXMLEscaped(b, row.Revision.Date)
						b.WriteByte('"')
					}
					b.WriteString(`/>`)
				} else if rt == "trprchange" {
					docxWriteRevChangeTag(b, "trPrChange", "trPr", row.Revision)
				}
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
			if cell.SDT != nil {
				b.WriteString(`<w:sdt>`)
				s.writeSDTPr(b, cell.SDT)
				b.WriteString(`<w:sdtContent>`)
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
					docxWriteBorderTagEx(b, "tl2br", cell.DiagTLBR, "", false, 0)
				}
				if cell.DiagBLTR != nil {
					docxWriteBorderTagEx(b, "tr2bl", cell.DiagBLTR, "", false, 0)
				}
				b.WriteString(`</w:tcBorders>`)
			}
			docxWriteWordShd(b, cell.Shading, cell.ShadingPaint)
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
			if cell.VAlign != "" {
				b.WriteString(`<w:vAlign w:val="`)
				b.WriteString(cell.VAlign)
				b.WriteString(`"/>`)
			}
			if cell.Revision != nil && strings.EqualFold(cell.Revision.Type, "tcPrChange") {
				docxWriteRevChangeTag(b, "tcPrChange", "tcPr", cell.Revision)
			}
			b.WriteString(`</w:tcPr>`)
			if len(cell.Blocks) == 0 {
				b.WriteString(`<w:p/>`)
			} else {
				savedKey, savedNum := s.activeAutoListKey, s.activeAutoListNumID
				s.activeAutoListKey, s.activeAutoListNumID = "", 0
				s.writeBlocks(b, part, cell.Blocks, "", math.Max(cw-10.0, 24.0))
				s.activeAutoListKey, s.activeAutoListNumID = savedKey, savedNum
				if cell.Blocks[len(cell.Blocks)-1].Kind == "table" {
					b.WriteString(`<w:p/>`)
				}
			}
			b.WriteString(`</w:tc>`)
			if cell.SDT != nil {
				b.WriteString(`</w:sdtContent></w:sdt>`)
			}
			col += span
		}
		b.WriteString(`</w:tr>`)
		if row.SDT != nil {
			b.WriteString(`</w:sdtContent></w:sdt>`)
		}
	}
	if openOuterSDT != nil {
		b.WriteString(`</w:sdtContent></w:sdt>`)
	}
	b.WriteString(`</w:tbl>`)
}
