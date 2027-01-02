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
	"context"
	"fmt"
	"math"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"time"
	"unicode"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// WordStyleConflictUseDestination 等常量定义Word文档合并时的样式冲突策略
const (
	// WordStyleConflictUseDestination 表示发生同名样式冲突时保留目标文档原有样式
	WordStyleConflictUseDestination WordStyleConflictMode = "useDestination"
	// WordStyleConflictKeepSource 表示发生同名样式冲突时重命名并保留源文档样式
	WordStyleConflictKeepSource WordStyleConflictMode = "keepSource"
	// WordStyleConflictKeepDifferent 表示仅在样式定义存在差异时重命名并保留源文档样式
	WordStyleConflictKeepDifferent WordStyleConflictMode = "keepDifferent"
)

// WordSortUnicode 等常量定义表格SortRows文本排序所使用的排序策略
const (
	// WordSortUnicode 表示按Unicode Collation规则执行多语种文本排序
	WordSortUnicode WordSortMode = "unicode"
	// WordSortPinyin 表示按汉语拼音序执行中文文本排序
	WordSortPinyin WordSortMode = "pinyin"
	// WordSortStroke 表示按汉字笔画数序执行中文文本排序
	WordSortStroke WordSortMode = "stroke"
	// WordSortBinary 表示按原始Unicode码点字节序执行二进制排序
	WordSortBinary WordSortMode = "binary"
)

// docxNSBibliography 等常量定义文献与OLE标准命名空间
const (
	docxNSBibliography = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography"
	docxCTOLEObject    = "application/vnd.openxmlformats-officedocument.oleObject"
)

// docxWatermarkStrRe 等正则用于从VML水印原始XML中提取文字与样式属性
var (
	docxWatermarkStrRe   = regexp.MustCompile(`string="([^"]*)"`)
	docxWatermarkColorRe = regexp.MustCompile(`fillcolor="#([0-9A-Fa-f]{6})"`)
	docxWatermarkFontRe  = regexp.MustCompile(`font-family:(?:&quot;|")([^"&;]+)(?:&quot;|")`)
	docxWatermarkSizeRe  = regexp.MustCompile(`font-size:([0-9.]+)pt`)
	docxWatermarkRotRe   = regexp.MustCompile(`rotation:(-?[0-9.]+)`)
	docxWatermarkOpRe    = regexp.MustCompile(`opacity="([0-9.]+)"`)
)

// WordStyleConflictMode 定义AppendDocument合并文档时的同名样式冲突解决策略
type WordStyleConflictMode string

// WordAppendOptions 配置AppendDocument的样式冲突策略、页面设置继承与分节行为
// UseDestinationPageSetup为false（零值默认）时保留源文档页面设置，为true时采用目标文档末节页面设置
type WordAppendOptions struct {
	StyleConflict           WordStyleConflictMode
	UseDestinationPageSetup bool
	Continuous              bool
}

// WordCombineOptions 配置CombineWordDocuments三方文档合并的作者、时间与比对选项
type WordCombineOptions struct {
	OursAuthor     string
	TheirsAuthor   string
	OursDate       string
	TheirsDate     string
	CompareOptions WordCompareOptions
}

// WordFindOptions 配置高级查找替换的大小写敏感、全词、正则、通配符与格式过滤条件
type WordFindOptions struct {
	CaseSensitive bool
	WholeWord     bool
	Regexp        bool
	UseWildcards  bool
	StyleID       string
	Color         *gfxgo.Color
	Bold          *bool
	Italic        *bool
}

// WordRubyOptions 配置段落AddRuby东亚拼音注音的对齐、字号与抬升偏移
type WordRubyOptions struct {
	Align    string
	FontSize float64
	BaseSize float64
	Raise    float64
}

// WordSortMode 定义表格SortRows文本排序所使用的排序策略枚举
type WordSortMode string

// WordTableSortOptions 配置表格SortRows排序的降序、数值比较、跳过表头、大小写敏感及Unicode/中文拼音/笔画/码点排序策略；SortMode为空且未指定Locale时默认按WordSortUnicode排序，指定zh* Locale时自动采用汉语拼音或繁体笔画序
type WordTableSortOptions struct {
	Descending    bool
	Numeric       bool
	HasHeader     bool
	CaseSensitive bool
	SortMode      WordSortMode
	Locale        string
}

// WordTableOfFiguresOptions 配置AddTableOfFigures图表目录标题、标签包含与页码显示选项
type WordTableOfFiguresOptions struct {
	Title          string
	IncludeLabel   bool
	OmitPageNumber bool
}

// WordSanitizeOptions 配置InspectAndSanitize文档检查器的单项清理开关
type WordSanitizeOptions struct {
	RemoveComments       bool
	AcceptAllRevisions   bool
	RemoveHiddenText     bool
	RemoveProperties     bool
	RemovePersonalInfo   bool
	RemoveCustomXML      bool
	RemoveWatermarks     bool
	RemoveHeadersFooters bool
	RemoveDocVars        bool
	RemovePeople         bool
	SanitizeAll          bool
}

// WordSanitizeReport 汇总InspectAndSanitize文档检查器执行的各项清理统计结果
type WordSanitizeReport struct {
	CommentsRemoved       int
	RevisionsAccepted     int
	HiddenRunsRemoved     int
	PropertiesCleared     bool
	PersonalInfoCleared   bool
	CustomXMLRemoved      int
	WatermarksRemoved     int
	HeadersFootersRemoved int
	DocVarsRemoved        int
	PeopleRemoved         int
}

// WordEffectiveStyle 表示按ECMA-376级联规则解析后的最终生效段落与字符属性及继承链
type WordEffectiveStyle struct {
	Paragraph WordParagraph
	Run       WordRun
	Chain     []string
}

// WordPerson 表示word/people.xml中的人员作者与身份元数据
type WordPerson struct {
	Author     string
	UserID     string
	ProviderID string
}

// WordSourcePerson 表示OOXML文献源中的单条作者姓名结构
type WordSourcePerson struct {
	Last   string
	First  string
	Middle string
}

// WordSource 表示OOXML标准Bibliography文献源条目（对应CustomXML中的b:Source）
type WordSource struct {
	Tag            string
	SourceType     string
	GUID           string
	LCID           string
	Title          string
	Author         []WordSourcePerson
	Year           string
	Month          string
	Day            string
	City           string
	Publisher      string
	JournalName    string
	BookTitle      string
	Volume         string
	Issue          string
	Pages          string
	Edition        string
	URL            string
	DOI            string
	StandardNumber string
	Comments       string
	RefOrder       int
	Extra          map[string]string
}

// WordBuildingBlock 表示word/glossary/document.xml中的单个构建基块或自动图文集条目
type WordBuildingBlock struct {
	Name        string
	Gallery     string
	Category    string
	Description string
	GUID        string
	Types       []string
	Behaviors   []string
	Blocks      []WordBlock
}

// WordGlossary 表示word/glossary/document.xml的结构化构建基块集合
type WordGlossary struct {
	Entries []WordBuildingBlock
}

// WordField 表示可查询、更新与固化的Word复杂域或简单域对象句柄
type WordField struct {
	Doc       *WordDocument
	Paragraph *WordParagraph
	RunIndex  int
	Run       *WordRun
	Location  string
	Code      string
	Result    string
	Locked    bool
	Dirty     bool
}

// WordHyperlink 表示聚合后的完整Word超链接对象句柄（含Tooltip/TargetFrame/Anchor）
type WordHyperlink struct {
	Doc         *WordDocument
	Paragraph   *WordParagraph
	RunStart    int
	RunEnd      int
	Location    string
	Text        string
	URI         string
	Anchor      string
	Tooltip     string
	TargetFrame string
	sdt         *WordSDT
}

// WordNode 表示WordDocument.Walk统一AST遍历回调中的单个文档节点
type WordNode struct {
	Kind         string
	Location     string
	SectionIndex int
	BlockIndex   int
	RunIndex     int
	RowIndex     int
	ColIndex     int
	Depth        int
	Section      *WordSection
	HeaderFooter *WordHeaderFooter
	Block        *WordBlock
	Paragraph    *WordParagraph
	Run          *WordRun
	Table        *WordTable
	TableRow     *WordTableRow
	TableCell    *WordTableCell
	SDT          *WordSDT
	Image        *WordImage
	Shape        *WordShape
	Chart        *WordChart
	SmartArt     *WordSmartArt
	VML          *WordVML
	Note         *WordNote
	Comment      *WordComment
	AltChunk     *WordAltChunk
}

// WordRange 表示支持按节、块、段落字符偏移或表格单元格定位的文档选区对象
type WordRange struct {
	Doc          *WordDocument
	Location     string
	SectionIndex int
	StartBlock   int
	EndBlock     int
	StartPara    *WordParagraph
	StartOffset  int
	EndPara      *WordParagraph
	EndOffset    int
	Table        *WordTable
	StartRow     int
	StartCol     int
	EndRow       int
	EndCol       int
	container    *[]WordBlock
}

// WordDocumentStats 描述Word文档的结构与字数统计摘要（Characters为不含空白字符的字符数）
type WordDocumentStats struct {
	Sections   int
	Paragraphs int
	Tables     int
	Runs       int
	Words      int
	Characters int
	Images     int
	Shapes     int
	Charts     int
	Comments   int
	Footnotes  int
	Endnotes   int
	Bookmarks  int
	Hyperlinks int
	Fields     int
}

// WordCommentThread 表示以根批注为起点的完整批注讨论线程
type WordCommentThread struct {
	Root    WordComment
	Replies []WordComment
	Done    bool
}

// WordCrossReference 描述文档内单条交叉引用域的定位、类型、目标书签与缓存文本
type WordCrossReference struct {
	Kind         string
	Target       string
	Instruction  string
	DisplayText  string
	Switches     string
	SectionIndex int
	Location     string
	Paragraph    *WordParagraph
	RunIndex     int
	SDT          *WordSDT
	SDTRunIndex  int
	Resolved     bool
}

// docxNormalizedBlockKind 归一化WordBlock块类型，当Kind为空时按非空负载字段自动推断类型
// 入参: blk 目标文档块
// 返回: string 规范化后的块类型名("paragraph"/"table"/"sdt"/"altChunk"或空串)
func docxNormalizedBlockKind(blk WordBlock) string {
	return docxNormalizeBlockKind(blk)
}

// docxParseBookmarkStart 从<w:bookmarkStart>解析书签基本元数据及表格列跨度colFirst/colLast
// 入参: sc XML扫描器, id 书签ID, name 书签名称
// 返回: WordBookmark 解析后的书签元数据
func docxParseBookmarkStart(sc *xmlScanner, id, name string) WordBookmark {
	bm := WordBookmark{ID: id, Name: name}
	cfRaw := attrOrEmpty(sc, "colFirst")
	clRaw := attrOrEmpty(sc, "colLast")
	if len(cfRaw) > 0 || len(clRaw) > 0 {
		cf, okF := parseIntBytes(cfRaw)
		cl, okL := parseIntBytes(clRaw)
		if okF || okL {
			bm.ColFirst = int(cf)
			bm.ColLast = int(cl)
			if !okL {
				bm.ColLast = bm.ColFirst
			}
			bm.HasColSpan = true
		}
	}
	return bm
}

// docxIsReservedNote 判断脚注或尾注条目是否为系统保留分隔符条目
// 入参: n 脚注或尾注条目
// 返回: bool 是否为系统保留分隔符或续注提示条目
func docxIsReservedNote(n WordNote) bool {
	if n.ID <= 0 {
		return true
	}
	switch strings.ToLower(strings.TrimSpace(n.Type)) {
	case "separator", "continuationseparator", "continuationnotice":
		return true
	}
	return false
}

// docxFindRunInClone 在源文档与深拷贝副本中按同构遍历定位目标WordRun在副本中的对应Run与所属段落信息
// 入参: orig 源文档指针, clone 深拷贝文档指针, target 待定位的源WordRun指针
// 返回: *WordRun 副本对应Run指针, *WordParagraph 副本对应所属段落指针, int 段落内Run索引
func docxFindRunInClone(orig, clone *WordDocument, target *WordRun) (*WordRun, *WordParagraph, int) {
	if orig == nil || clone == nil || target == nil {
		return nil, nil, -1
	}
	var walkBlocks func(ob, cb []WordBlock) (*WordRun, *WordParagraph, int)
	var walkShape func(os, cs *WordShape) (*WordRun, *WordParagraph, int)
	var walkRuns func(op, cp *WordParagraph, oruns, cruns []WordRun) (*WordRun, *WordParagraph, int)
	walkShape = func(os, cs *WordShape) (*WordRun, *WordParagraph, int) {
		if os == nil || cs == nil {
			return nil, nil, -1
		}
		if r, p, idx := walkBlocks(os.Blocks, cs.Blocks); r != nil {
			return r, p, idx
		}
		for i := 0; i < len(os.Children) && i < len(cs.Children); i++ {
			if r, p, idx := walkShape(os.Children[i], cs.Children[i]); r != nil {
				return r, p, idx
			}
		}
		return nil, nil, -1
	}
	walkRuns = func(op, cp *WordParagraph, oruns, cruns []WordRun) (*WordRun, *WordParagraph, int) {
		for i := 0; i < len(oruns) && i < len(cruns); i++ {
			if &oruns[i] == target {
				return &cruns[i], cp, i
			}
			if oruns[i].SDT != nil && cruns[i].SDT != nil {
				if r, p, idx := walkRuns(op, cp, oruns[i].SDT.Runs, cruns[i].SDT.Runs); r != nil {
					return r, p, idx
				}
			}
			if oruns[i].Shape != nil && cruns[i].Shape != nil {
				if r, p, idx := walkShape(oruns[i].Shape, cruns[i].Shape); r != nil {
					return r, p, idx
				}
			}
			if oruns[i].VML != nil && cruns[i].VML != nil && len(oruns[i].VML.textBoxes) > 0 {
				keys := make([]string, 0, len(oruns[i].VML.textBoxes))
				for k := range oruns[i].VML.textBoxes {
					keys = append(keys, k)
				}
				sort.Strings(keys)
				for _, k := range keys {
					if r, p, idx := walkBlocks(oruns[i].VML.textBoxes[k], cruns[i].VML.textBoxes[k]); r != nil {
						return r, p, idx
					}
				}
			}
		}
		return nil, nil, -1
	}
	walkBlocks = func(ob, cb []WordBlock) (*WordRun, *WordParagraph, int) {
		for i := 0; i < len(ob) && i < len(cb); i++ {
			if ob[i].Paragraph != nil && cb[i].Paragraph != nil {
				if r, p, idx := walkRuns(ob[i].Paragraph, cb[i].Paragraph, ob[i].Paragraph.Runs, cb[i].Paragraph.Runs); r != nil {
					return r, p, idx
				}
			}
			if ob[i].Table != nil && cb[i].Table != nil {
				for ri := 0; ri < len(ob[i].Table.Rows) && ri < len(cb[i].Table.Rows); ri++ {
					for ci := 0; ci < len(ob[i].Table.Rows[ri].Cells) && ci < len(cb[i].Table.Rows[ri].Cells); ci++ {
						if r, p, idx := walkBlocks(ob[i].Table.Rows[ri].Cells[ci].Blocks, cb[i].Table.Rows[ri].Cells[ci].Blocks); r != nil {
							return r, p, idx
						}
					}
				}
			}
			if ob[i].SDT != nil && cb[i].SDT != nil {
				if r, p, idx := walkBlocks(ob[i].SDT.Blocks, cb[i].SDT.Blocks); r != nil {
					return r, p, idx
				}
			}
		}
		return nil, nil, -1
	}
	for si := 0; si < len(orig.Sections) && si < len(clone.Sections); si++ {
		os, cs := orig.Sections[si], clone.Sections[si]
		if os == nil || cs == nil {
			continue
		}
		if r, p, idx := walkBlocks(os.Blocks, cs.Blocks); r != nil {
			return r, p, idx
		}
		ohfs := []*WordHeaderFooter{os.Header, os.Footer, os.FirstHeader, os.FirstFooter, os.EvenHeader, os.EvenFooter}
		chfs := []*WordHeaderFooter{cs.Header, cs.Footer, cs.FirstHeader, cs.FirstFooter, cs.EvenHeader, cs.EvenFooter}
		for hi := range ohfs {
			if ohfs[hi] != nil && chfs[hi] != nil {
				if r, p, idx := walkBlocks(ohfs[hi].Blocks, chfs[hi].Blocks); r != nil {
					return r, p, idx
				}
			}
		}
	}
	for i := 0; i < len(orig.Footnotes) && i < len(clone.Footnotes); i++ {
		if r, p, idx := walkBlocks(orig.Footnotes[i].Blocks, clone.Footnotes[i].Blocks); r != nil {
			return r, p, idx
		}
	}
	for i := 0; i < len(orig.Endnotes) && i < len(clone.Endnotes); i++ {
		if r, p, idx := walkBlocks(orig.Endnotes[i].Blocks, clone.Endnotes[i].Blocks); r != nil {
			return r, p, idx
		}
	}
	for i := 0; i < len(orig.Comments) && i < len(clone.Comments); i++ {
		if r, p, idx := walkBlocks(orig.Comments[i].Blocks, clone.Comments[i].Blocks); r != nil {
			return r, p, idx
		}
	}
	return nil, nil, -1
}

// docxCleanOrphanTableVMerge 清理表格行删除或修订接受后遗留的孤儿VMergeContinue续接标志
// 入参: tbl 目标表格指针
func docxCleanOrphanTableVMerge(tbl *WordTable) {
	if tbl == nil || len(tbl.Rows) == 0 {
		return
	}
	prevCols := make(map[int]bool)
	for ri := range tbl.Rows {
		row := &tbl.Rows[ri]
		curCols := make(map[int]bool, len(row.Cells))
		col := row.GridBefore
		for ci := range row.Cells {
			cell := &row.Cells[ci]
			span := max(cell.ColSpan, 1)
			if cell.VMergeContinue {
				if ri == 0 || !prevCols[col] {
					cell.VMergeContinue = false
				}
			}
			curCols[col] = true
			col += span
		}
		prevCols = curCols
	}
}

// docxCloneSources 深拷贝文献源切片
// 入参: srcs 源文献切片
// 返回: []WordSource 深拷贝切片
func docxCloneSources(srcs []WordSource) []WordSource {
	if len(srcs) == 0 {
		return nil
	}
	out := make([]WordSource, len(srcs))
	for i, s := range srcs {
		cp := s
		if len(s.Author) > 0 {
			cp.Author = append([]WordSourcePerson(nil), s.Author...)
		}
		if len(s.Extra) > 0 {
			cp.Extra = make(map[string]string, len(s.Extra))
			for k, v := range s.Extra {
				cp.Extra[k] = v
			}
		}
		out[i] = cp
	}
	return out
}

// docxCloneGlossary 深拷贝构建基块集合
// 入参: g 源构建基块集合指针
// 返回: *WordGlossary 深拷贝指针
func docxCloneGlossary(g *WordGlossary) *WordGlossary {
	if g == nil {
		return nil
	}
	cp := &WordGlossary{Entries: make([]WordBuildingBlock, len(g.Entries))}
	for i, e := range g.Entries {
		ne := e
		if len(e.Types) > 0 {
			ne.Types = append([]string(nil), e.Types...)
		}
		if len(e.Behaviors) > 0 {
			ne.Behaviors = append([]string(nil), e.Behaviors...)
		}
		ne.Blocks = docxCloneBlocks(e.Blocks)
		cp.Entries[i] = ne
	}
	return cp
}

// docxIsBibliographyPart 判断CustomXML部件是否为OOXML标准Bibliography文献源部件
// 入参: cp CustomXML部件
// 返回: bool 是否为文献源部件
func docxIsBibliographyPart(cp CustomXMLPart) bool {
	for _, uri := range cp.SchemaURIs {
		if strings.EqualFold(strings.TrimSpace(uri), docxNSBibliography) {
			return true
		}
	}
	if bytes.Contains(cp.Data, []byte(docxNSBibliography)) {
		return true
	}
	sc := newXMLScanner(cp.Data)
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			return sc.isLocal("Sources")
		}
	}
	return false
}

// docxParseBibliographySources 从CustomXML部件列表中解析全部b:Source文献源条目
// 入参: parts CustomXML部件切片
// 返回: []WordSource 文献源切片
func docxParseBibliographySources(parts []CustomXMLPart) []WordSource {
	var out []WordSource
	for _, cp := range parts {
		if len(cp.Data) == 0 || !docxIsBibliographyPart(cp) {
			continue
		}
		sc := newXMLScanner(cp.Data)
		for sc.next() {
			if sc.kind != xmlStart || !sc.isLocal("Source") {
				continue
			}
			var src WordSource
			depth := 1
			inAuthor := false
			inPerson := false
			var curPerson WordSourcePerson
			for depth > 0 && sc.next() {
				switch sc.kind {
				case xmlStart:
					local := string(sc.local)
					if depth == 1 && local == "Author" {
						inAuthor = true
						depth++
						continue
					}
					if inAuthor && local == "Person" {
						inPerson = true
						curPerson = WordSourcePerson{}
						depth++
						continue
					}
					if inPerson {
						txt := strings.TrimSpace(sc.readElementText())
						switch local {
						case "Last":
							curPerson.Last = txt
						case "First":
							curPerson.First = txt
						case "Middle":
							curPerson.Middle = txt
						}
						continue
					}
					if depth == 1 {
						txt := strings.TrimSpace(sc.readElementText())
						switch local {
						case "Tag":
							src.Tag = txt
						case "SourceType":
							src.SourceType = txt
						case "Guid":
							src.GUID = txt
						case "LCID":
							src.LCID = txt
						case "Title":
							src.Title = txt
						case "Year":
							src.Year = txt
						case "Month":
							src.Month = txt
						case "Day":
							src.Day = txt
						case "City":
							src.City = txt
						case "Publisher":
							src.Publisher = txt
						case "JournalName":
							src.JournalName = txt
						case "BookTitle":
							src.BookTitle = txt
						case "Volume":
							src.Volume = txt
						case "Issue":
							src.Issue = txt
						case "Pages":
							src.Pages = txt
						case "Edition":
							src.Edition = txt
						case "URL":
							src.URL = txt
						case "DOI":
							src.DOI = txt
						case "StandardNumber":
							src.StandardNumber = txt
						case "Comments":
							src.Comments = txt
						case "RefOrder":
							if n, err := strconv.Atoi(txt); err == nil {
								src.RefOrder = n
							}
						default:
							if txt != "" {
								if src.Extra == nil {
									src.Extra = make(map[string]string)
								}
								src.Extra[local] = txt
							}
						}
						continue
					}
					depth++
				case xmlEnd:
					local := string(sc.local)
					if inPerson && local == "Person" {
						if curPerson.Last != "" || curPerson.First != "" || curPerson.Middle != "" {
							src.Author = append(src.Author, curPerson)
						}
						inPerson = false
					} else if inAuthor && local == "Author" {
						inAuthor = false
					}
					depth--
				}
			}
			if src.Tag != "" || src.Title != "" {
				out = append(out, src)
			}
		}
	}
	return out
}

// docxIsValidXMLNCName 校验字符串是否为合法W3C XML Namespaces NCName（不含冒号、尖括号、空白与非法首字符）
// 入参: s 待校验元素本地名
// 返回: bool 是否为合法XML NCName
func docxIsValidXMLNCName(s string) bool {
	if s == "" {
		return false
	}
	isStart := func(r rune) bool {
		return (r >= 'A' && r <= 'Z') || r == '_' || (r >= 'a' && r <= 'z') ||
			(r >= 0xC0 && r <= 0xD6) || (r >= 0xD8 && r <= 0xF6) || (r >= 0xF8 && r <= 0x2FF) ||
			(r >= 0x370 && r <= 0x37D) || (r >= 0x37F && r <= 0x1FFF) ||
			(r >= 0x200C && r <= 0x200D) || (r >= 0x2070 && r <= 0x218F) ||
			(r >= 0x2C00 && r <= 0x2FEF) || (r >= 0x3001 && r <= 0xD7FF) ||
			(r >= 0xF900 && r <= 0xFDCF) || (r >= 0xFDF0 && r <= 0xFFFD) ||
			(r >= 0x10000 && r <= 0xEFFFF)
	}
	isChar := func(r rune) bool {
		return isStart(r) || r == '-' || r == '.' || (r >= '0' && r <= '9') || r == 0xB7 ||
			(r >= 0x0300 && r <= 0x036F) || (r >= 0x203F && r <= 0x2040)
	}
	for i, r := range s {
		if r == unicode.ReplacementChar && !strings.HasPrefix(s[i:], "\uFFFD") {
			return false
		}
		if i == 0 {
			if !isStart(r) {
				return false
			}
		} else if !isChar(r) {
			return false
		}
	}
	return true
}

// docxMarshalBibliographySources 将WordSource切片序列化为OOXML标准b:Sources XML字节
// 入参: sources 文献源切片
// 返回: []byte XML字节
func docxMarshalBibliographySources(sources []WordSource) []byte {
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<b:Sources SelectedStyle="\APA.XSL" StyleName="APA" xmlns:b="`)
	b.WriteString(docxNSBibliography)
	b.WriteString(`" xmlns="`)
	b.WriteString(docxNSBibliography)
	b.WriteString(`">`)
	writeTag := func(tag, val string) {
		if val == "" || !docxIsValidXMLNCName(tag) {
			return
		}
		b.WriteString(`<b:`)
		b.WriteString(tag)
		b.WriteByte('>')
		writeXMLEscaped(&b, val)
		b.WriteString(`</b:`)
		b.WriteString(tag)
		b.WriteByte('>')
	}
	for i, src := range sources {
		b.WriteString(`<b:Source>`)
		writeTag("Tag", src.Tag)
		st := src.SourceType
		if st == "" {
			st = "Book"
		}
		writeTag("SourceType", st)
		guid := src.GUID
		if guid == "" {
			guid = deterministicOPCItemUUID([]byte("src:"+src.Tag+":"+strconv.Itoa(i)), nil)
		}
		writeTag("Guid", guid)
		writeTag("LCID", src.LCID)
		writeTag("Title", src.Title)
		if len(src.Author) > 0 {
			b.WriteString(`<b:Author><b:Author><b:NameList>`)
			for _, ap := range src.Author {
				b.WriteString(`<b:Person>`)
				writeTag("Last", ap.Last)
				writeTag("First", ap.First)
				writeTag("Middle", ap.Middle)
				b.WriteString(`</b:Person>`)
			}
			b.WriteString(`</b:NameList></b:Author></b:Author>`)
		}
		writeTag("Year", src.Year)
		writeTag("Month", src.Month)
		writeTag("Day", src.Day)
		writeTag("City", src.City)
		writeTag("Publisher", src.Publisher)
		writeTag("JournalName", src.JournalName)
		writeTag("BookTitle", src.BookTitle)
		writeTag("Volume", src.Volume)
		writeTag("Issue", src.Issue)
		writeTag("Pages", src.Pages)
		writeTag("Edition", src.Edition)
		writeTag("URL", src.URL)
		writeTag("DOI", src.DOI)
		writeTag("StandardNumber", src.StandardNumber)
		writeTag("Comments", src.Comments)
		if src.RefOrder > 0 {
			writeTag("RefOrder", strconv.Itoa(src.RefOrder))
		}
		if len(src.Extra) > 0 {
			keys := make([]string, 0, len(src.Extra))
			for k := range src.Extra {
				keys = append(keys, k)
			}
			sort.Strings(keys)
			for _, k := range keys {
				writeTag(k, src.Extra[k])
			}
		}
		b.WriteString(`</b:Source>`)
	}
	b.WriteString(`</b:Sources>`)
	return b.Bytes()
}

// docxUpsertBibliographyCustomXML 将文献源序列化并原地更新或追加至CustomXML部件切片
// 入参: parts 原始CustomXML切片, sources 文献源切片
// 返回: []CustomXMLPart 更新后的CustomXML切片
func docxUpsertBibliographyCustomXML(parts []CustomXMLPart, sources []WordSource) []CustomXMLPart {
	if len(sources) == 0 {
		return parts
	}
	data := docxMarshalBibliographySources(sources)
	for i := range parts {
		if docxIsBibliographyPart(parts[i]) {
			parts[i].Data = data
			if len(parts[i].SchemaURIs) == 0 {
				parts[i].SchemaURIs = []string{docxNSBibliography}
			}
			return parts
		}
	}
	itemID := deterministicOPCItemUUID([]byte("bibliography-sources"), nil)
	props := buildCustomXMLProps(itemID, []string{docxNSBibliography})
	return append(parts, CustomXMLPart{
		ItemID:     itemID,
		SchemaURIs: []string{docxNSBibliography},
		Data:       data,
		PropsXML:   props,
	})
}

// docxFormatSourceCitation 按标准APA风格将文献源格式化为正文引用文本
// 入参: src 文献源指针
// 返回: string 引用文本
func docxFormatSourceCitation(src *WordSource) string {
	if src == nil {
		return ""
	}
	who := src.Tag
	if len(src.Author) == 1 {
		if src.Author[0].Last != "" {
			who = src.Author[0].Last
		} else if src.Author[0].First != "" {
			who = src.Author[0].First
		}
	} else if len(src.Author) == 2 {
		a1 := src.Author[0].Last
		if a1 == "" {
			a1 = src.Author[0].First
		}
		a2 := src.Author[1].Last
		if a2 == "" {
			a2 = src.Author[1].First
		}
		who = a1 + " & " + a2
	} else if len(src.Author) > 2 {
		a1 := src.Author[0].Last
		if a1 == "" {
			a1 = src.Author[0].First
		}
		who = a1 + " et al."
	}
	if src.Year != "" {
		return "(" + who + ", " + src.Year + ")"
	}
	return "(" + who + ")"
}

// docxFormatSourceBibEntry 将文献源格式化为标准参考文献条目文本
// 入参: src 文献源定义
// 返回: string 参考文献条目文本
func docxFormatSourceBibEntry(src WordSource) string {
	var parts []string
	if len(src.Author) > 0 {
		var authors []string
		for _, a := range src.Author {
			name := strings.TrimSpace(a.Last)
			if a.First != "" {
				if name != "" {
					name += ", " + a.First
				} else {
					name = a.First
				}
			}
			if name != "" {
				authors = append(authors, name)
			}
		}
		if len(authors) > 0 {
			parts = append(parts, strings.Join(authors, ", "))
		}
	}
	if src.Year != "" {
		parts = append(parts, "("+src.Year+")")
	}
	if src.Title != "" {
		parts = append(parts, src.Title)
	}
	if src.JournalName != "" {
		pub := src.JournalName
		if src.Volume != "" {
			pub += ", " + src.Volume
			if src.Issue != "" {
				pub += "(" + src.Issue + ")"
			}
		}
		if src.Pages != "" {
			pub += ", " + src.Pages
		}
		parts = append(parts, pub)
	} else if src.Publisher != "" {
		if src.City != "" {
			parts = append(parts, src.City+": "+src.Publisher)
		} else {
			parts = append(parts, src.Publisher)
		}
	}
	if src.URL != "" {
		parts = append(parts, src.URL)
	}
	if len(parts) == 0 {
		return src.Tag
	}
	return strings.Join(parts, ". ") + "."
}

// docxSameHyperlinkRun 判断两个Run是否属于完全同一超链接属性组以决定是否合并写出同一<w:hyperlink>
// 入参: a Run A, b Run B
// 返回: bool 超链接属性是否一致
func docxSameHyperlinkRun(a, b WordRun) bool {
	return a.LinkURI == b.LinkURI &&
		a.LinkAnchor == b.LinkAnchor &&
		a.LinkTooltip == b.LinkTooltip &&
		a.LinkTargetFrame == b.LinkTargetFrame
}

// docxClearParagraphListID 递归清理文档全范围中绑定指定listID的段落编号属性
// 入参: d 文档指针, listID 已删除的列表ID
func docxClearParagraphListID(d *WordDocument, listID int) {
	if d == nil || listID <= 0 {
		return
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "paragraph" && node.Paragraph != nil && node.Paragraph.ListID == listID {
			node.Paragraph.ClearList()
		}
		return true
	})
}

// docxDocHasSpecialMailMergeFields 检查文档是否包含需要统一高级邮件合并引擎求值的特殊邮件合并域
// 入参: d 文档指针
// 返回: bool 是否包含特殊合并域
func docxDocHasSpecialMailMergeFields(d *WordDocument) bool {
	if d == nil {
		return false
	}
	found := false
	var checkInstr func(instr string) bool
	checkInstr = func(instr string) bool {
		if strings.TrimSpace(instr) == "" {
			return false
		}
		fp := docxParseFieldInstruction(strings.TrimSpace(instr))
		switch fp.cmd {
		case "ADDRESSBLOCK", "GREETINGLINE", "MERGEREC", "MERGESEQ", "NEXT", "NEXTIF", "SKIPIF":
			return true
		case "IF":
			if strings.ContainsRune(instr, '{') {
				return true
			}
		}
		pos := 0
		for pos < len(instr) {
			rel := strings.IndexByte(instr[pos:], '{')
			if rel < 0 {
				break
			}
			idx := pos + rel
			end := docxFindMatchingBrace(instr, idx)
			if end < 0 {
				break
			}
			if checkInstr(instr[idx+1 : end]) {
				return true
			}
			pos = end + 1
		}
		return false
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "run" && node.Run != nil && strings.TrimSpace(node.Run.FieldInstr) != "" {
			if checkInstr(node.Run.FieldInstr) {
				found = true
				return false
			}
		}
		return true
	})
	return found
}

// docxLookupMergeValue 在邮件合并作用域中按候选键列表大小写不敏感查找首个非空文本值
// 入参: scope 字段作用域映射, keys 候选字段名列表
// 返回: string 命中的字段文本值
func docxLookupMergeValue(scope map[string]any, keys ...string) string {
	for _, want := range keys {
		if v, ok := scope[want]; ok && v != nil {
			if s := strings.TrimSpace(fmt.Sprint(v)); s != "" {
				return s
			}
		}
		for k, v := range scope {
			if strings.EqualFold(k, want) && v != nil {
				if s := strings.TrimSpace(fmt.Sprint(v)); s != "" {
					return s
				}
			}
		}
	}
	return ""
}

// docxExpandChevronTemplate 展开ADDRESSBLOCK/GREETINGLINE的<<前缀_KEY_后缀>>条件模板
// 入参: tpl 模板串, lookup 键查询函数
// 返回: string 展开后的文本
func docxExpandChevronTemplate(tpl string, lookup func(key string) string) string {
	var out strings.Builder
	pos := 0
	for pos < len(tpl) {
		start := strings.Index(tpl[pos:], "<<")
		if start < 0 {
			out.WriteString(tpl[pos:])
			break
		}
		out.WriteString(tpl[pos : pos+start])
		end := strings.Index(tpl[pos+start+2:], ">>")
		if end < 0 {
			out.WriteString(tpl[pos+start:])
			break
		}
		seg := tpl[pos+start+2 : pos+start+2+end]
		pos = pos + start + 2 + end + 2
		u1 := strings.IndexByte(seg, '_')
		u2 := strings.LastIndexByte(seg, '_')
		if u1 >= 0 && u2 > u1 {
			prefix := seg[:u1]
			key := seg[u1+1 : u2]
			suffix := seg[u2+1:]
			if val := lookup(key); val != "" {
				out.WriteString(prefix)
				out.WriteString(val)
				out.WriteString(suffix)
			}
		} else if val := lookup(strings.TrimSpace(seg)); val != "" {
			out.WriteString(val)
		}
	}
	rawLines := strings.Split(strings.ReplaceAll(out.String(), "\r\n", "\n"), "\n")
	var kept []string
	for _, ln := range rawLines {
		if strings.TrimSpace(ln) != "" {
			kept = append(kept, strings.TrimRight(ln, " \t"))
		}
	}
	return strings.Join(kept, "\n")
}

// docxFormatAddressBlock 求值标准Word ADDRESSBLOCK域并按\f模板或默认收件人地址规则生成地址块文本
// 入参: fp 已解析的域指令, scope 当前合并记录映射
// 返回: string 格式化后的地址块文本
func docxFormatAddressBlock(fp docxFieldParsed, scope map[string]any) string {
	lookupKey := func(key string) string {
		switch strings.ToUpper(strings.TrimSpace(key)) {
		case "TITLE0", "COURTESYTITLE":
			return docxLookupMergeValue(scope, "Title", "CourtesyTitle", "Prefix", "Salutation")
		case "FIRST0", "FIRSTNAME":
			return docxLookupMergeValue(scope, "FirstName", "First_Name", "First", "GivenName")
		case "MIDDLE0", "MIDDLENAME":
			return docxLookupMergeValue(scope, "MiddleName", "Middle_Name", "Middle")
		case "LAST0", "LASTNAME":
			return docxLookupMergeValue(scope, "LastName", "Last_Name", "Last", "Surname", "Name")
		case "SUFFIX0", "SUFFIX":
			return docxLookupMergeValue(scope, "Suffix")
		case "COMPANY", "ORGANIZATION":
			return docxLookupMergeValue(scope, "Company", "CompanyName", "Organization")
		case "STREET1", "ADDRESS1":
			return docxLookupMergeValue(scope, "Address1", "Address_1", "Street1", "Street", "Address")
		case "STREET2", "ADDRESS2":
			return docxLookupMergeValue(scope, "Address2", "Address_2", "Street2")
		case "CITY":
			return docxLookupMergeValue(scope, "City")
		case "STATE", "PROVINCE":
			return docxLookupMergeValue(scope, "State", "Province", "Region")
		case "POSTAL", "ZIP", "POSTALCODE":
			return docxLookupMergeValue(scope, "PostalCode", "Postal_Code", "Zip", "ZipCode", "Postal")
		case "COUNTRY":
			return docxLookupMergeValue(scope, "Country", "CountryRegion")
		default:
			return docxLookupMergeValue(scope, key)
		}
	}
	if tpl, ok := fp.switches[`\f`]; ok && strings.TrimSpace(tpl) != "" {
		res := docxExpandChevronTemplate(tpl, lookupKey)
		if txtFmt, ok2 := fp.switches[`\*`]; ok2 && txtFmt != "" {
			res = docxApplyFieldFormat(res, txtFmt)
		}
		return res
	}
	var lines []string
	var nameParts []string
	for _, k := range []string{"TITLE0", "FIRST0", "MIDDLE0", "LAST0", "SUFFIX0"} {
		if v := lookupKey(k); v != "" {
			nameParts = append(nameParts, v)
		}
	}
	if len(nameParts) > 0 {
		lines = append(lines, strings.Join(nameParts, " "))
	}
	for _, k := range []string{"COMPANY", "STREET1", "STREET2"} {
		if v := lookupKey(k); v != "" {
			lines = append(lines, v)
		}
	}
	var cityLine []string
	if city := lookupKey("CITY"); city != "" {
		cityLine = append(cityLine, city)
	}
	if st := lookupKey("STATE"); st != "" {
		if len(cityLine) > 0 {
			cityLine[len(cityLine)-1] += ","
		}
		cityLine = append(cityLine, st)
	}
	if zp := lookupKey("POSTAL"); zp != "" {
		cityLine = append(cityLine, zp)
	}
	if len(cityLine) > 0 {
		lines = append(lines, strings.Join(cityLine, " "))
	}
	if ctry := lookupKey("COUNTRY"); ctry != "" {
		lines = append(lines, ctry)
	}
	res := strings.Join(lines, "\n")
	if txtFmt, ok := fp.switches[`\*`]; ok && txtFmt != "" {
		res = docxApplyFieldFormat(res, txtFmt)
	}
	return res
}

// docxFormatGreetingLine 求值标准Word GREETINGLINE域并按\f模板与\e缺省问候语生成问候行文本
// 入参: fp 已解析的域指令, scope 当前合并记录映射
// 返回: string 格式化后的问候行文本
func docxFormatGreetingLine(fp docxFieldParsed, scope map[string]any) string {
	title := docxLookupMergeValue(scope, "Title", "CourtesyTitle", "Salutation")
	first := docxLookupMergeValue(scope, "FirstName", "First_Name", "First")
	last := docxLookupMergeValue(scope, "LastName", "Last_Name", "Last", "Name")
	hasRecipient := title != "" || first != "" || last != ""
	if !hasRecipient {
		if fallback, ok := fp.switches[`\e`]; ok && strings.TrimSpace(fallback) != "" {
			return fallback
		}
		return "Dear Sir or Madam,"
	}
	if tpl, ok := fp.switches[`\f`]; ok && strings.TrimSpace(tpl) != "" {
		lookupKey := func(key string) string {
			switch strings.ToUpper(strings.TrimSpace(key)) {
			case "BEFORE0":
				return "Dear "
			case "AFTER0":
				return ","
			case "TITLE0", "COURTESYTITLE":
				return title
			case "FIRST0", "FIRSTNAME":
				return first
			case "LAST0", "LASTNAME":
				return last
			default:
				return docxLookupMergeValue(scope, key)
			}
		}
		res := docxExpandChevronTemplate(tpl, lookupKey)
		if txtFmt, ok2 := fp.switches[`\*`]; ok2 && txtFmt != "" {
			res = docxApplyFieldFormat(res, txtFmt)
		}
		return res
	}
	var parts []string
	if title != "" {
		parts = append(parts, title)
	}
	if first != "" && title == "" {
		parts = append(parts, first)
	}
	if last != "" {
		parts = append(parts, last)
	}
	res := "Dear " + strings.Join(parts, " ") + ","
	if txtFmt, ok := fp.switches[`\*`]; ok && txtFmt != "" {
		res = docxApplyFieldFormat(res, txtFmt)
	}
	return res
}

// docxBuildWatermarkBlock 根据配置构建单条或平铺多行列文字水印与图片水印块
// 入参: sec 所属节指针（可为nil采用默认A4尺寸）, opts 水印配置项
// 返回: WordBlock 水印段落块
func docxBuildWatermarkBlock(sec *WordSection, opts WordWatermarkOptions) WordBlock {
	if opts.Image != nil && (len(opts.Image.Data) > 0 || len(opts.Image.SVGData) > 0) {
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
			RelFromH:        "margin",
			RelFromV:        "margin",
			HorizontalAlign: "center",
			VerticalAlign:   "center",
			BehindDoc:       true,
			AllowOverlap:    true,
			LayoutInCell:    true,
			RelativeHeight:  251657216,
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
			img.ImageEffects.HasAlphaModulate = true
			img.ImageEffects.AlphaModulateFixed = clamp01(opts.Opacity)
		}
		return WordBlock{
			Kind:      "paragraph",
			Paragraph: &WordParagraph{Runs: []WordRun{{Image: img}}},
		}
	}
	fontSize := docxFiniteOrZero(opts.FontSize)
	if fontSize <= 0 {
		if opts.Tiled {
			fontSize = 24.0
		} else {
			fontSize = 54.0
		}
	}
	color := opts.Color
	if color.A == 0 {
		color = gfxgo.Color{R: 0.72, G: 0.72, B: 0.72, A: 0.35}
	}
	opVal := clamp01(docxFiniteOrZero(float64(color.A)))
	if opts.Opacity > 0 && !math.IsNaN(opts.Opacity) && !math.IsInf(opts.Opacity, 0) {
		opVal = clamp01(opts.Opacity)
	}
	fontFam := strings.TrimSpace(opts.FontFamily)
	if fontFam == "" {
		fontFam = "Calibri"
	}
	rotVal := opts.Rotation
	if rotVal == 0 && !opts.Horizontal {
		rotVal = 315
	}
	if opts.Horizontal && opts.Rotation == 0 {
		rotVal = 0
	}
	rotStr := docxFormatFloat(rotVal, 1)
	hexClr := formatHexRGB(color)
	vmlTypes := make(map[string]vmlShapeType)
	buildVMLRun := func(idSuffix string, spid int, leftPt, topPt, w, h float64, centered, includeShapeType bool) WordRun {
		var vmlBuf bytes.Buffer
		vmlBuf.WriteString(`<w:pict>`)
		if includeShapeType {
			vmlBuf.WriteString(`<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles></v:shapetype>`)
		}
		vmlBuf.WriteString(`<v:shape id="PowerPlusWaterMarkObject`)
		vmlBuf.WriteString(idSuffix)
		vmlBuf.WriteString(`" o:spid="_x0000_s`)
		vmlBuf.WriteString(strconv.Itoa(spid))
		vmlBuf.WriteString(`" type="#_x0000_t136" style="position:absolute;margin-left:`)
		vmlBuf.WriteString(docxFormatFloat(leftPt, 1))
		vmlBuf.WriteString(`pt;margin-top:`)
		vmlBuf.WriteString(docxFormatFloat(topPt, 1))
		vmlBuf.WriteString(`pt;width:`)
		vmlBuf.WriteString(docxFormatFloat(w, 1))
		vmlBuf.WriteString(`pt;height:`)
		vmlBuf.WriteString(docxFormatFloat(h, 1))
		vmlBuf.WriteString(`pt;rotation:`)
		vmlBuf.WriteString(rotStr)
		vmlBuf.WriteString(`;z-index:-251657216`)
		if centered {
			vmlBuf.WriteString(`;mso-position-horizontal:center;mso-position-horizontal-relative:margin;mso-position-vertical:center;mso-position-vertical-relative:margin`)
		} else {
			vmlBuf.WriteString(`;mso-position-horizontal-relative:page;mso-position-vertical-relative:page`)
		}
		vmlBuf.WriteString(`" o:allowincell="f" fillcolor="#`)
		vmlBuf.WriteString(hexClr)
		vmlBuf.WriteString(`" stroked="f"><v:fill opacity="`)
		vmlBuf.WriteString(docxFormatFloat(opVal, 3))
		vmlBuf.WriteString(`"/><v:textpath style="font-family:&quot;`)
		writeXMLEscaped(&vmlBuf, fontFam)
		vmlBuf.WriteString(`&quot;;font-size:`)
		vmlBuf.WriteString(docxFormatFloat(fontSize, 1))
		vmlBuf.WriteString(`pt" string="`)
		writeXMLEscaped(&vmlBuf, opts.Text)
		vmlBuf.WriteString(`"/></v:shape></w:pict>`)
		rawXML := vmlBuf.Bytes()
		sc := newXMLScanner(rawXML)
		var parsedShapes []vmlShape
		for sc.next() {
			if sc.kind == xmlStart && sc.isLocal("pict") {
				parsedShapes = parseVMLSubtreeWithTypes(sc, "pict", vmlTypes)
				break
			}
		}
		return WordRun{
			VML: &WordVML{
				RawXML:    bytes.Clone(rawXML),
				Inline:    false,
				Width:     w,
				Height:    h,
				BehindDoc: true,
				shapes:    parsedShapes,
			},
		}
	}
	if opts.Tiled {
		rows := opts.TileRows
		cols := opts.TileCols
		if rows <= 0 {
			rows = 3
		}
		if cols <= 0 {
			cols = 3
		}
		pageW, pageH := docxDefaultPageWidth, docxDefaultPageHeight
		if sec != nil {
			norm := docxNormalizeSection(*sec)
			pageW, pageH = norm.PageWidth, norm.PageHeight
		}
		cellW := pageW / float64(cols)
		cellH := pageH / float64(rows)
		itemW := math.Min(math.Max(float64(len([]rune(opts.Text)))*fontSize*0.9, 96.0), cellW*0.9)
		itemH := fontSize * 1.5
		runs := make([]WordRun, 0, rows*cols)
		seq := 0
		for r := 0; r < rows; r++ {
			for c := 0; c < cols; c++ {
				seq++
				leftPt := float64(c)*cellW + (cellW-itemW)/2.0
				topPt := float64(r)*cellH + (cellH-itemH)/2.0
				suffix := fmt.Sprintf("Tile_%dx%d_%d", rows, cols, seq)
				runs = append(runs, buildVMLRun(suffix, 2049+seq, leftPt, topPt, itemW, itemH, false, seq == 1))
			}
		}
		return WordBlock{
			Kind:      "paragraph",
			Paragraph: &WordParagraph{Runs: runs},
		}
	}
	w := math.Max(float64(len([]rune(opts.Text)))*fontSize*1.1, 240.0)
	h := fontSize * 1.6
	return WordBlock{
		Kind:      "paragraph",
		Paragraph: &WordParagraph{Runs: []WordRun{buildVMLRun("1", 2049, 0, 0, w, h, true, true)}},
	}
}

// docxParseWatermarkFromBlocks 从页眉块流解析当前生效的水印配置（未检测到返回nil）
// 入参: blocks 页眉块切片
// 返回: *WordWatermarkOptions 水印配置指针
func docxParseWatermarkFromBlocks(blocks []WordBlock) *WordWatermarkOptions {
	var wmRuns []WordRun
	for _, blk := range blocks {
		if docxNormalizeBlockKind(blk) == "paragraph" && blk.Paragraph != nil {
			for _, r := range blk.Paragraph.Runs {
				if docxIsWatermarkRun(r) {
					wmRuns = append(wmRuns, r)
				}
			}
		}
	}
	if len(wmRuns) == 0 {
		return nil
	}
	first := wmRuns[0]
	if first.Image != nil {
		opt := &WordWatermarkOptions{
			Image: docxCloneImage(first.Image),
		}
		if first.Image.ImageEffects != nil {
			if first.Image.ImageEffects.Luminance > 0.5 && first.Image.ImageEffects.Contrast < -0.5 {
				opt.Washout = true
			}
			if first.Image.ImageEffects.HasAlphaModulate {
				opt.Opacity = first.Image.ImageEffects.AlphaModulateFixed
			}
		}
		return opt
	}
	if first.VML == nil || len(first.VML.RawXML) == 0 {
		return nil
	}
	raw := string(first.VML.RawXML)
	opt := &WordWatermarkOptions{}
	if m := docxWatermarkStrRe.FindStringSubmatch(raw); len(m) == 2 {
		opt.Text = decodeXMLText([]byte(m[1]))
	}
	if m := docxWatermarkFontRe.FindStringSubmatch(raw); len(m) == 2 {
		opt.FontFamily = decodeXMLText([]byte(m[1]))
	}
	if m := docxWatermarkSizeRe.FindStringSubmatch(raw); len(m) == 2 {
		if fs, err := strconv.ParseFloat(m[1], 64); err == nil {
			opt.FontSize = fs
		}
	}
	if m := docxWatermarkColorRe.FindStringSubmatch(raw); len(m) == 2 {
		if v, err := strconv.ParseUint(m[1], 16, 32); err == nil {
			opt.Color = rgb8Color(uint8(v>>16), uint8((v>>8)&0xFF), uint8(v&0xFF))
		}
	}
	if m := docxWatermarkOpRe.FindStringSubmatch(raw); len(m) == 2 {
		if op, err := strconv.ParseFloat(m[1], 64); err == nil {
			opt.Opacity = op
			opt.Color.A = float32(clamp01(op))
		}
	}
	if m := docxWatermarkRotRe.FindStringSubmatch(raw); len(m) == 2 {
		if rot, err := strconv.ParseFloat(m[1], 64); err == nil {
			opt.Rotation = rot
			opt.Horizontal = math.Abs(rot) < 0.01
		}
	}
	if len(wmRuns) > 1 || strings.Contains(raw, "PowerPlusWaterMarkObjectTile_") {
		opt.Tiled = true
		if idx := strings.Index(raw, "PowerPlusWaterMarkObjectTile_"); idx >= 0 {
			rest := raw[idx+len("PowerPlusWaterMarkObjectTile_"):]
			if end := strings.IndexByte(rest, '"'); end > 0 {
				parts := strings.Split(rest[:end], "_")
				if len(parts) >= 1 {
					dims := strings.Split(parts[0], "x")
					if len(dims) == 2 {
						if r, err := strconv.Atoi(dims[0]); err == nil && r > 0 {
							opt.TileRows = r
						}
						if c, err := strconv.Atoi(dims[1]); err == nil && c > 0 {
							opt.TileCols = c
						}
					}
				}
			}
		}
		if opt.TileRows <= 0 {
			opt.TileRows = 1
		}
		if opt.TileCols <= 0 {
			opt.TileCols = len(wmRuns)
		}
	}
	return opt
}

// docxReplaceRunSpanRegexpTracked 在连续非删除文本Run切片上执行留痕正则替换并生成w:del/w:ins修订Run
// 入参: runs 连续文本Run切片, re 正则表达式, repl 替换模板, author 修订作者, date 修订日期, nextID 自增修订ID指针
// 返回: []WordRun 替换后Run切片, int 替换次数
func docxReplaceRunSpanRegexpTracked(runs []WordRun, re *regexp.Regexp, repl, author, date string, nextID *int) ([]WordRun, int) {
	if len(runs) == 0 || re == nil {
		return runs, 0
	}
	cur := append([]WordRun(nil), runs...)
	count := 0
	searchFrom := 0
	for {
		var sb strings.Builder
		starts := make([]int, len(cur))
		ends := make([]int, len(cur))
		for i, r := range cur {
			starts[i] = sb.Len()
			if r.Revision == nil || !strings.EqualFold(strings.TrimSpace(r.Revision.Type), "del") {
				sb.WriteString(r.Text)
			}
			ends[i] = sb.Len()
		}
		joined := sb.String()
		if searchFrom > len(joined) {
			break
		}
		sub := re.FindStringSubmatchIndex(joined[searchFrom:])
		if sub == nil {
			break
		}
		mStart := searchFrom + sub[0]
		mEnd := searchFrom + sub[1]
		if mEnd == mStart {
			if searchFrom >= len(joined) {
				break
			}
			_, w := utf8.DecodeRuneInString(joined[searchFrom:])
			searchFrom += max(w, 1)
			continue
		}
		absSub := make([]int, len(sub))
		for k, v := range sub {
			if v >= 0 {
				absSub[k] = searchFrom + v
			} else {
				absSub[k] = -1
			}
		}
		expanded := string(re.ExpandString(nil, repl, joined, absSub))
		delID := *nextID
		*nextID++
		insID := *nextID
		*nextID++
		var next []WordRun
		inserted := false
		for i, r := range cur {
			rs, rePos := starts[i], ends[i]
			if rePos <= mStart || rs >= mEnd || (r.Revision != nil && strings.EqualFold(strings.TrimSpace(r.Revision.Type), "del")) {
				next = append(next, r)
				continue
			}
			if rs < mStart {
				pre := docxCloneRun(r)
				pre.Text = r.Text[:mStart-rs]
				next = append(next, pre)
			}
			ovStart := max(mStart, rs) - rs
			ovEnd := min(mEnd, rePos) - rs
			if ovEnd > ovStart {
				delRun := docxCloneRun(r)
				delRun.Text = r.Text[ovStart:ovEnd]
				delRun.Revision = &WordRevision{Type: "del", ID: delID, Author: author, Date: date}
				next = append(next, delRun)
			}
			if !inserted && rePos >= mEnd {
				if expanded != "" {
					insRun := docxCloneRun(r)
					insRun.Text = expanded
					insRun.Revision = &WordRevision{Type: "ins", ID: insID, Author: author, Date: date}
					next = append(next, insRun)
				}
				inserted = true
			}
			if rePos > mEnd {
				post := docxCloneRun(r)
				post.Text = r.Text[mEnd-rs:]
				next = append(next, post)
			}
		}
		cur = next
		count++
		searchFrom = mStart + len(expanded)
	}
	return cur, count
}

// docxReplaceBlocksRegexpTracked 递归对块列表执行留痕跨Run正则替换
// 入参: blocks 块列表, re 正则表达式, repl 替换模板, author 修订作者, date 修订日期, nextID 自增修订ID指针
// 返回: int 替换次数
func docxReplaceBlocksRegexpTracked(blocks []WordBlock, re *regexp.Regexp, repl, author, date string, nextID *int) int {
	total := 0
	isTextRun := func(r WordRun) bool {
		return r.Image == nil && r.Shape == nil && r.Math == nil && r.Ruby == nil && r.Chart == nil && r.SmartArt == nil && r.VML == nil && r.Control == nil && r.SignatureLine == nil && r.SDT == nil && r.FormField == nil && !r.Tab && r.PosTab == nil && !r.Break && !r.PageBreak && !r.ColumnBreak && r.FootnoteID == 0 && r.EndnoteID == 0
	}
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			p := blocks[i].Paragraph
			var newRuns []WordRun
			spanStart := -1
			for ri := 0; ri < len(p.Runs); ri++ {
				if isTextRun(p.Runs[ri]) {
					if spanStart < 0 {
						spanStart = ri
					}
					continue
				}
				if spanStart >= 0 {
					rep, cnt := docxReplaceRunSpanRegexpTracked(p.Runs[spanStart:ri], re, repl, author, date, nextID)
					newRuns = append(newRuns, rep...)
					total += cnt
					spanStart = -1
				}
				if p.Runs[ri].SDT != nil {
					total += docxReplaceBlocksRegexpTracked(p.Runs[ri].SDT.Blocks, re, repl, author, date, nextID)
					rep, cnt := docxReplaceRunSpanRegexpTracked(p.Runs[ri].SDT.Runs, re, repl, author, date, nextID)
					p.Runs[ri].SDT.Runs = rep
					total += cnt
				}
				newRuns = append(newRuns, p.Runs[ri])
			}
			if spanStart >= 0 {
				rep, cnt := docxReplaceRunSpanRegexpTracked(p.Runs[spanStart:], re, repl, author, date, nextID)
				newRuns = append(newRuns, rep...)
				total += cnt
			}
			p.Runs = docxSplitRunsNewlines(newRuns)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					total += docxReplaceBlocksRegexpTracked(blocks[i].Table.Rows[ri].Cells[ci].Blocks, re, repl, author, date, nextID)
				}
			}
		}
		if blocks[i].SDT != nil {
			total += docxReplaceBlocksRegexpTracked(blocks[i].SDT.Blocks, re, repl, author, date, nextID)
		}
	}
	return total
}

// docxWildcardToRegexp 将Word风格通配符模式转换为正则表达式字符串
// 入参: pattern Word通配符模式（支持*、?、[...]、[!...]、@与转义\）
// 返回: string 等价正则表达式字符串
func docxWildcardToRegexp(pattern string) string {
	var b strings.Builder
	rs := []rune(pattern)
	for i := 0; i < len(rs); i++ {
		ch := rs[i]
		if ch == '\\' && i+1 < len(rs) {
			i++
			b.WriteString(regexp.QuoteMeta(string(rs[i])))
			continue
		}
		switch ch {
		case '*':
			b.WriteString(".*?")
		case '?':
			b.WriteString(".")
		case '@':
			b.WriteString("+")
		case '[':
			end := -1
			for j := i + 1; j < len(rs); j++ {
				if rs[j] == ']' {
					end = j
					break
				}
			}
			if end > i {
				cls := string(rs[i+1 : end])
				if strings.HasPrefix(cls, "!") {
					cls = "^" + cls[1:]
				}
				b.WriteByte('[')
				b.WriteString(cls)
				b.WriteByte(']')
				i = end
			} else {
				b.WriteString(`\[`)
			}
		default:
			b.WriteString(regexp.QuoteMeta(string(ch)))
		}
	}
	return b.String()
}

// docxCompileFindRegexp 按WordFindOptions编译查询正则表达式
// 入参: query 查询模式字符串, opts 查找选项
// 返回: *regexp.Regexp 编译后正则对象, error 编译失败错误
func docxCompileFindRegexp(query string, opts WordFindOptions) (*regexp.Regexp, error) {
	if query == "" {
		return nil, fmt.Errorf("%w: empty search query", ErrInvalidArgument)
	}
	expr := query
	if opts.UseWildcards {
		expr = docxWildcardToRegexp(query)
	} else if !opts.Regexp {
		expr = regexp.QuoteMeta(query)
	}
	if !opts.CaseSensitive {
		expr = "(?i)" + expr
	}
	return regexp.Compile(expr)
}

// docxIsWordRune 判断字符是否为全词边界认定的词内字符
// 入参: r Unicode字符
// 返回: bool 是否为词内字符
func docxIsWordRune(r rune) bool {
	return unicode.IsLetter(r) || unicode.IsDigit(r) || r == '_'
}

// docxParaVisibleTextAndRunMap 提取段落中非删除修订Run的可见文本及每个rune对应的Run下标
// 入参: p 目标段落指针
// 返回: string 可见纯文本, []int 每个rune归属的Run下标切片
func docxParaVisibleTextAndRunMap(p *WordParagraph) (string, []int) {
	if p == nil {
		return "", nil
	}
	var sb strings.Builder
	var runMap []int
	for ri, r := range p.Runs {
		if r.Revision != nil {
			rt := strings.ToLower(strings.TrimSpace(r.Revision.Type))
			if rt == "del" || rt == "movefrom" {
				continue
			}
		}
		for _, ch := range r.Text {
			sb.WriteRune(ch)
			runMap = append(runMap, ri)
		}
	}
	return sb.String(), runMap
}

// docxMatchFormatFilter 判断段落与命中Run区间是否满足WordFindOptions的样式与字符格式过滤条件
// 入参: p 所属段落指针, runMap rune到Run下标映射, startRune 起始rune偏移, endRune 结束rune偏移, opts 查找选项
// 返回: bool 是否满足格式过滤条件
func docxMatchFormatFilter(p *WordParagraph, runMap []int, startRune, endRune int, opts WordFindOptions) bool {
	if opts.StyleID != "" {
		want := strings.TrimSpace(opts.StyleID)
		matchedStyle := strings.EqualFold(strings.TrimSpace(p.StyleID), want)
		if !matchedStyle && startRune < endRune && endRune <= len(runMap) {
			matchedStyle = true
			for k := startRune; k < endRune; k++ {
				if !strings.EqualFold(strings.TrimSpace(p.Runs[runMap[k]].StyleID), want) {
					matchedStyle = false
					break
				}
			}
		}
		if !matchedStyle {
			return false
		}
	}
	if opts.Color == nil && opts.Bold == nil && opts.Italic == nil {
		return true
	}
	if startRune >= endRune || endRune > len(runMap) {
		return false
	}
	checked := make(map[int]bool)
	for k := startRune; k < endRune; k++ {
		ri := runMap[k]
		if checked[ri] {
			continue
		}
		checked[ri] = true
		r := p.Runs[ri]
		if opts.Bold != nil && r.Bold != *opts.Bold {
			return false
		}
		if opts.Italic != nil && r.Italic != *opts.Italic {
			return false
		}
		if opts.Color != nil && formatHexRGB(r.Color) != formatHexRGB(*opts.Color) {
			return false
		}
	}
	return true
}

// docxFindInParagraphWithOptions 在单个段落（含内联SDT、Ruby注音与OMML数学公式）中按编译正则与WordFindOptions检索全部匹配rune区间
// 入参: p 目标段落, re 已编译正则, opts 查找选项, secIdx 节索引, blkIdx 块索引, loc 位置标识
// 返回: []WordTextMatch 命中切片
func docxFindInParagraphWithOptions(p *WordParagraph, re *regexp.Regexp, opts WordFindOptions, secIdx, blkIdx int, loc string) []WordTextMatch {
	if p == nil || re == nil {
		return nil
	}
	var out []WordTextMatch
	matchRunsSlice := func(runs []WordRun, matchLoc string, nonPara bool) {
		if len(runs) == 0 {
			return
		}
		var sb strings.Builder
		var runMap []int
		for ri, r := range runs {
			if r.Revision != nil {
				rt := strings.ToLower(strings.TrimSpace(r.Revision.Type))
				if rt == "del" || rt == "movefrom" {
					continue
				}
			}
			for _, ch := range r.Text {
				sb.WriteRune(ch)
				runMap = append(runMap, ri)
			}
		}
		txt := sb.String()
		if txt == "" {
			return
		}
		locs := re.FindAllStringIndex(txt, -1)
		if len(locs) == 0 {
			return
		}
		runes := []rune(txt)
		byteToRune := make([]int, len(txt)+1)
		ri := 0
		for bi := range txt {
			byteToRune[bi] = ri
			ri++
		}
		byteToRune[len(txt)] = len(runes)
		tmpPara := p
		if nonPara {
			cp := *p
			cp.Runs = runs
			tmpPara = &cp
		}
		for _, span := range locs {
			if span[1] <= span[0] {
				continue
			}
			rs := byteToRune[span[0]]
			rePos := byteToRune[span[1]]
			if opts.WholeWord {
				if rs > 0 && docxIsWordRune(runes[rs-1]) {
					continue
				}
				if rePos < len(runes) && docxIsWordRune(runes[rePos]) {
					continue
				}
			}
			if !docxMatchFormatFilter(tmpPara, runMap, rs, rePos, opts) {
				continue
			}
			out = append(out, WordTextMatch{
				SectionIndex: secIdx,
				BlockIndex:   blkIdx,
				Location:     matchLoc,
				Text:         txt[span[0]:span[1]],
				Start:        rs,
				End:          rePos,
				Paragraph:    p,
				nonParaText:  nonPara,
			})
		}
	}
	matchPlainText := func(txt string, matchLoc string, ownerRun *WordRun) {
		if txt == "" {
			return
		}
		if opts.StyleID != "" {
			want := strings.TrimSpace(opts.StyleID)
			matchedStyle := strings.EqualFold(strings.TrimSpace(p.StyleID), want)
			if !matchedStyle && ownerRun != nil {
				matchedStyle = strings.EqualFold(strings.TrimSpace(ownerRun.StyleID), want)
			}
			if !matchedStyle {
				return
			}
		}
		if opts.Color != nil || opts.Bold != nil || opts.Italic != nil {
			if ownerRun == nil {
				return
			}
			if opts.Bold != nil && ownerRun.Bold != *opts.Bold {
				return
			}
			if opts.Italic != nil && ownerRun.Italic != *opts.Italic {
				return
			}
			if opts.Color != nil && formatHexRGB(ownerRun.Color) != formatHexRGB(*opts.Color) {
				return
			}
		}
		locs := re.FindAllStringIndex(txt, -1)
		if len(locs) == 0 {
			return
		}
		runes := []rune(txt)
		byteToRune := make([]int, len(txt)+1)
		ri := 0
		for bi := range txt {
			byteToRune[bi] = ri
			ri++
		}
		byteToRune[len(txt)] = len(runes)
		for _, span := range locs {
			if span[1] <= span[0] {
				continue
			}
			rs := byteToRune[span[0]]
			rePos := byteToRune[span[1]]
			if opts.WholeWord {
				if rs > 0 && docxIsWordRune(runes[rs-1]) {
					continue
				}
				if rePos < len(runes) && docxIsWordRune(runes[rePos]) {
					continue
				}
			}
			out = append(out, WordTextMatch{
				SectionIndex: secIdx,
				BlockIndex:   blkIdx,
				Location:     matchLoc,
				Text:         txt[span[0]:span[1]],
				Start:        rs,
				End:          rePos,
				Paragraph:    p,
				nonParaText:  true,
			})
		}
	}
	matchRunsSlice(p.Runs, loc, false)
	if p.MathPara != nil {
		matchPlainText(p.MathPara.PlainText(), loc+":math", nil)
	}
	var scanInlineRuns func(runs []WordRun, baseLoc string)
	scanInlineRuns = func(runs []WordRun, baseLoc string) {
		for ri := range runs {
			r := &runs[ri]
			if r.Revision != nil {
				rt := strings.ToLower(strings.TrimSpace(r.Revision.Type))
				if rt == "del" || rt == "movefrom" {
					continue
				}
			}
			if r.SDT != nil && len(r.SDT.Runs) > 0 {
				matchRunsSlice(r.SDT.Runs, baseLoc+":sdt", true)
				scanInlineRuns(r.SDT.Runs, baseLoc+":sdt")
			}
			if r.Ruby != nil {
				if len(r.Ruby.Base) > 0 {
					matchRunsSlice(r.Ruby.Base, baseLoc+":ruby", true)
					scanInlineRuns(r.Ruby.Base, baseLoc+":ruby")
				}
				if len(r.Ruby.RubyText) > 0 {
					matchRunsSlice(r.Ruby.RubyText, baseLoc+":ruby", true)
					scanInlineRuns(r.Ruby.RubyText, baseLoc+":ruby")
				}
			}
			if r.Math != nil {
				matchPlainText(r.Math.PlainText(), baseLoc+":math", r)
			}
		}
	}
	scanInlineRuns(p.Runs, loc)
	return out
}

// docxFindInSmartArtWithOptions 在SmartArt节点文本中按编译正则与WordFindOptions检索全部匹配rune区间
// 入参: sa 目标SmartArt对象, re 已编译正则, opts 查找选项, secIdx 节索引, blkIdx 块索引, loc 位置标识, p 宿主段落指针
// 返回: []WordTextMatch 命中切片
func docxFindInSmartArtWithOptions(sa *WordSmartArt, re *regexp.Regexp, opts WordFindOptions, secIdx, blkIdx int, loc string, p *WordParagraph) []WordTextMatch {
	if sa == nil || sa.Parts == nil || re == nil {
		return nil
	}
	if opts.StyleID != "" || opts.Color != nil || opts.Bold != nil || opts.Italic != nil {
		return nil
	}
	txt := extractSmartArtText(sa.Parts)
	if txt == "" {
		return nil
	}
	locs := re.FindAllStringIndex(txt, -1)
	if len(locs) == 0 {
		return nil
	}
	runes := []rune(txt)
	byteToRune := make([]int, len(txt)+1)
	ri := 0
	for bi := range txt {
		byteToRune[bi] = ri
		ri++
	}
	byteToRune[len(txt)] = len(runes)
	var out []WordTextMatch
	for _, span := range locs {
		if span[1] <= span[0] {
			continue
		}
		rs := byteToRune[span[0]]
		rePos := byteToRune[span[1]]
		if opts.WholeWord {
			if rs > 0 && docxIsWordRune(runes[rs-1]) {
				continue
			}
			if rePos < len(runes) && docxIsWordRune(runes[rePos]) {
				continue
			}
		}
		out = append(out, WordTextMatch{
			SectionIndex: secIdx,
			BlockIndex:   blkIdx,
			Location:     loc + ":smartart",
			Text:         txt[span[0]:span[1]],
			Start:        rs,
			End:          rePos,
			Paragraph:    p,
			nonParaText:  true,
		})
	}
	return out
}

// docxDistributeSplitRunPayload 将单个被切分为多段的WordRun的非文本对象与MoveRanges/EditableRanges按左右边界无重复分配
// 入参: orig 原Run, parts 拆分后的各段Run指针切片（长度>=2）
func docxDistributeSplitRunPayload(orig WordRun, parts []*WordRun) {
	if len(parts) < 2 {
		return
	}
	last := len(parts) - 1
	for i := 0; i <= last; i++ {
		if i > 0 {
			docxStripRunPrefixObjects(parts[i])
		}
		if i < last {
			docxStripRunSuffixObjects(parts[i])
		}
		parts[i].MoveRanges = nil
		parts[i].EditableRanges = nil
	}
	for _, mr := range orig.MoveRanges {
		if mr.End {
			parts[last].MoveRanges = append(parts[last].MoveRanges, mr)
		} else {
			parts[0].MoveRanges = append(parts[0].MoveRanges, mr)
		}
	}
	for _, pr := range orig.EditableRanges {
		if pr.End {
			parts[last].EditableRanges = append(parts[last].EditableRanges, pr)
		} else {
			parts[0].EditableRanges = append(parts[0].EditableRanges, pr)
		}
	}
}

// docxRunHasNonTextObject 判断WordRun是否包含图片、形状、公式、分隔符、域等非文本对象载荷
// 入参: r 待检测WordRun
// 返回: bool 是否含非文本对象
func docxRunHasNonTextObject(r WordRun) bool {
	return r.Tab || r.PosTab != nil || r.Break || r.PageBreak || r.ColumnBreak ||
		r.Image != nil || r.Shape != nil || r.Math != nil || r.Ruby != nil ||
		r.Chart != nil || r.SmartArt != nil || r.VML != nil || r.SDT != nil ||
		r.FormField != nil || r.Control != nil || r.SignatureLine != nil ||
		r.FootnoteID > 0 || r.EndnoteID > 0 || r.IsFootnoteRef || r.IsEndnoteRef ||
		r.FieldInstr != "" || r.DeletedFieldInstr || r.tocFieldRole != "" ||
		len(r.IfTrueRuns) > 0 || len(r.IfFalseRuns) > 0 ||
		r.contentPartRelID != "" || len(r.contentPartData) > 0 || r.pointBookmark
}

// docxSplitParaRunsAtRuneOffsets 在段落可见Run中按[startOff,endOff)精确切分边界并返回命中Run起止索引（保留非文本对象且不复制范围唯一ID）
// 入参: p 目标段落指针, startOff 起始0基rune偏移, endOff 结束0基rune偏移
// 返回: int 起始Run索引, int 结束Run索引（不含）, error 参数或越界错误
func docxSplitParaRunsAtRuneOffsets(p *WordParagraph, startOff, endOff int) (int, int, error) {
	if p == nil {
		return 0, 0, ErrNilArgument
	}
	total := 0
	for _, r := range p.Runs {
		if r.Revision != nil {
			rt := strings.ToLower(strings.TrimSpace(r.Revision.Type))
			if rt == "del" || rt == "movefrom" {
				continue
			}
		}
		total += len([]rune(r.Text))
	}
	if startOff < 0 || endOff < startOff || endOff > total {
		return 0, 0, fmt.Errorf("%w: offset range [%d,%d] out of [0,%d]", ErrOutOfRange, startOff, endOff, total)
	}
	if startOff == endOff {
		pos := 0
		for i, r := range p.Runs {
			if r.Revision != nil {
				rt := strings.ToLower(strings.TrimSpace(r.Revision.Type))
				if rt == "del" || rt == "movefrom" {
					continue
				}
			}
			rs := []rune(r.Text)
			if startOff <= pos {
				return i, i, nil
			}
			if startOff < pos+len(rs) {
				cut := startOff - pos
				left := docxCloneRun(r)
				left.Text = string(rs[:cut])
				right := docxCloneRun(r)
				right.Text = string(rs[cut:])
				docxDistributeSplitRunPayload(r, []*WordRun{&left, &right})
				next := make([]WordRun, 0, len(p.Runs)+1)
				next = append(next, p.Runs[:i]...)
				next = append(next, left, right)
				next = append(next, p.Runs[i+1:]...)
				p.Runs = next
				return i + 1, i + 1, nil
			}
			pos += len(rs)
		}
		return len(p.Runs), len(p.Runs), nil
	}
	var out []WordRun
	hitStart := -1
	hitEnd := -1
	pos := 0
	for _, r := range p.Runs {
		if r.Revision != nil {
			rt := strings.ToLower(strings.TrimSpace(r.Revision.Type))
			if rt == "del" || rt == "movefrom" {
				out = append(out, r)
				continue
			}
		}
		rs := []rune(r.Text)
		rLen := len(rs)
		rEnd := pos + rLen
		if rLen == 0 {
			if rEnd <= startOff || pos >= endOff {
				out = append(out, r)
			} else if docxRunHasNonTextObject(r) {
				out = append(out, r)
			} else {
				if hitStart < 0 {
					hitStart = len(out)
				}
				out = append(out, r)
				hitEnd = len(out)
			}
			continue
		}
		if rEnd <= startOff || pos >= endOff {
			out = append(out, r)
			pos = rEnd
			continue
		}
		hasPre := pos < startOff
		hasPost := rEnd > endOff
		if !hasPre && !hasPost {
			if hitStart < 0 {
				hitStart = len(out)
			}
			out = append(out, docxCloneRun(r))
			hitEnd = len(out)
			pos = rEnd
			continue
		}
		var pre, mid, post WordRun
		var parts []*WordRun
		if hasPre {
			pre = docxCloneRun(r)
			pre.Text = string(rs[:startOff-pos])
			parts = append(parts, &pre)
		}
		midS := max(startOff, pos) - pos
		midE := min(endOff, rEnd) - pos
		mid = docxCloneRun(r)
		mid.Text = string(rs[midS:midE])
		parts = append(parts, &mid)
		if hasPost {
			post = docxCloneRun(r)
			post.Text = string(rs[endOff-pos:])
			parts = append(parts, &post)
		}
		docxDistributeSplitRunPayload(r, parts)
		if hasPre {
			out = append(out, pre)
		}
		if hitStart < 0 {
			hitStart = len(out)
		}
		out = append(out, mid)
		hitEnd = len(out)
		if hasPost {
			out = append(out, post)
		}
		pos = rEnd
	}
	p.Runs = out
	if hitStart < 0 {
		return len(p.Runs), len(p.Runs), nil
	}
	return hitStart, hitEnd, nil
}

// docxRunsCanMerge 判断两个纯文本WordRun的格式、超链接、锚点与修订属性是否完全一致可安全合并
// 入参: a 前Run, b 后Run
// 返回: bool 是否可合并
func docxRunsCanMerge(a, b WordRun) bool {
	isPlain := func(r WordRun) bool {
		return !r.Tab && r.PosTab == nil && !r.Break && !r.PageBreak && !r.ColumnBreak &&
			r.Image == nil && r.Shape == nil && r.Math == nil && r.Ruby == nil &&
			r.Chart == nil && r.SmartArt == nil && r.VML == nil && r.SDT == nil &&
			r.FormField == nil && r.Control == nil && r.SignatureLine == nil &&
			r.FootnoteID == 0 && r.EndnoteID == 0 && !r.IsFootnoteRef && !r.IsEndnoteRef &&
			r.FieldInstr == "" && !r.DeletedFieldInstr && r.tocFieldRole == "" && !r.pointBookmark &&
			len(r.IfTrueRuns) == 0 && len(r.IfFalseRuns) == 0 &&
			len(r.MoveRanges) == 0 && len(r.EditableRanges) == 0 &&
			r.AdvanceX == 0 && r.AdvanceY == 0
	}
	if !isPlain(a) || !isPlain(b) {
		return false
	}
	if a.StyleID != b.StyleID || a.FontFamily != b.FontFamily || math.Abs(a.FontSize-b.FontSize) > 0.01 ||
		a.Bold != b.Bold || a.Italic != b.Italic || a.Underline != b.Underline || a.UnderlineStyle != b.UnderlineStyle ||
		a.Strikeout != b.Strikeout || a.DoubleStrike != b.DoubleStrike ||
		a.Superscript != b.Superscript || a.Subscript != b.Subscript ||
		a.Color != b.Color || a.ColorAuto != b.ColorAuto ||
		a.ThemeColor != b.ThemeColor || a.ThemeTint != b.ThemeTint || a.ThemeShade != b.ThemeShade ||
		!docxSameHyperlinkRun(a, b) || a.Lang != b.Lang ||
		a.FontASCII != b.FontASCII || a.FontHighANSI != b.FontHighANSI || a.FontEastAsia != b.FontEastAsia || a.FontCS != b.FontCS ||
		a.FontASCIITheme != b.FontASCIITheme || a.FontHighANSITheme != b.FontHighANSITheme || a.FontEastAsiaTheme != b.FontEastAsiaTheme || a.FontCSTheme != b.FontCSTheme ||
		a.EmphasisMark != b.EmphasisMark || math.Abs(a.CharSpacing-b.CharSpacing) > 0.01 || a.CharScaleX != b.CharScaleX ||
		a.Position != b.Position || a.Kern != b.Kern || a.FitText != b.FitText || a.FitTextID != b.FitTextID ||
		a.Caps != b.Caps || a.SmallCaps != b.SmallCaps || a.Hidden != b.Hidden || a.WebHidden != b.WebHidden ||
		a.Shadow != b.Shadow || a.Outline != b.Outline || a.Emboss != b.Emboss || a.Imprint != b.Imprint || a.RTL != b.RTL ||
		a.EastAsianVert != b.EastAsianVert || a.EastAsianVertCompress != b.EastAsianVertCompress ||
		a.EastAsianCombine != b.EastAsianCombine || a.EastAsianCombineBrackets != b.EastAsianCombineBrackets || a.EastAsianLayoutID != b.EastAsianLayoutID ||
		a.ExplicitBold != b.ExplicitBold || a.ExplicitItalic != b.ExplicitItalic || a.ExplicitStrikeout != b.ExplicitStrikeout ||
		a.ExplicitDoubleStrike != b.ExplicitDoubleStrike || a.ExplicitCaps != b.ExplicitCaps || a.ExplicitSmallCaps != b.ExplicitSmallCaps ||
		a.ExplicitHidden != b.ExplicitHidden || a.ExplicitWebHidden != b.ExplicitWebHidden || a.ExplicitEmboss != b.ExplicitEmboss ||
		a.ExplicitImprint != b.ExplicitImprint || a.ExplicitUnderline != b.ExplicitUnderline ||
		a.FieldFormat != b.FieldFormat || a.NoteCustomMark != b.NoteCustomMark || a.NoteCustomMarkFollows != b.NoteCustomMarkFollows {
		return false
	}
	sameColorPtr := func(x, y *gfxgo.Color) bool {
		if x == nil && y == nil {
			return true
		}
		if x == nil || y == nil {
			return false
		}
		return *x == *y
	}
	if !sameColorPtr(a.Highlight, b.Highlight) || !sameColorPtr(a.Shading, b.Shading) || !sameColorPtr(a.UnderlineColor, b.UnderlineColor) {
		return false
	}
	if (a.SnapToGrid == nil) != (b.SnapToGrid == nil) || (a.SnapToGrid != nil && *a.SnapToGrid != *b.SnapToGrid) {
		return false
	}
	if !equalOpenTypeFeatures(a.OpenType, b.OpenType) {
		return false
	}
	if a.ShadingPaint != nil || b.ShadingPaint != nil || a.Border != nil || b.Border != nil || a.Fill != nil || b.Fill != nil || a.Stroke != nil || b.Stroke != nil || a.Effects != nil || b.Effects != nil {
		return false
	}
	if len(a.BookmarkNames) != len(b.BookmarkNames) || len(a.CommentIDs) != len(b.CommentIDs) || len(a.outerRevisions) != len(b.outerRevisions) {
		return false
	}
	for i := range a.BookmarkNames {
		if a.BookmarkNames[i] != b.BookmarkNames[i] {
			return false
		}
	}
	for i := range a.CommentIDs {
		if a.CommentIDs[i] != b.CommentIDs[i] {
			return false
		}
	}
	sameRev := func(x, y *WordRevision) bool {
		if x == nil && y == nil {
			return true
		}
		if x == nil || y == nil {
			return false
		}
		return x.Type == y.Type && x.ID == y.ID && x.Author == y.Author && x.Date == y.Date
	}
	return sameRev(a.Revision, b.Revision) && sameRev(a.FormatRevision, b.FormatRevision)
}

// docxColorPtrEqual 判断两个颜色指针所指向的颜色值是否相等
// 入参: a 颜色指针A, b 颜色指针B
// 返回: bool 是否相等
func docxColorPtrEqual(a, b *gfxgo.Color) bool {
	if a == nil || b == nil {
		return a == b
	}
	return *a == *b
}

// docxPaintPtrEqual 判断两个ScenePaint指针的基础填充属性是否一致
// 入参: a 填充指针A, b 填充指针B
// 返回: bool 是否一致
func docxPaintPtrEqual(a, b *ScenePaint) bool {
	if a == nil || b == nil {
		return a == b
	}
	if a.Kind != b.Kind || a.Color != b.Color {
		return false
	}
	var bgA, bgB gfxgo.Color
	var patA, patB string
	var imgA, imgB []byte
	if a.Extra != nil {
		bgA, patA, imgA = a.Extra.BackgroundColor, a.Extra.Pattern, a.Extra.ImageData
	}
	if b.Extra != nil {
		bgB, patB, imgB = b.Extra.BackgroundColor, b.Extra.Pattern, b.Extra.ImageData
	}
	return bgA == bgB && patA == patB && bytes.Equal(imgA, imgB)
}

// docxStrokePtrEqual 判断两个SceneStroke边框描边指针是否一致
// 入参: a 描边指针A, b 描边指针B
// 返回: bool 是否一致
func docxStrokePtrEqual(a, b *SceneStroke) bool {
	if a == nil || b == nil {
		return a == b
	}
	dashA, dashB := a.dash(), b.dash()
	if math.Abs(a.Width-b.Width) > 0.01 || a.Cap != b.Cap || a.Join != b.Join || a.compound() != b.compound() || a.align() != b.align() || len(dashA) != len(dashB) {
		return false
	}
	if !docxPaintPtrEqual(&a.Paint, &b.Paint) {
		return false
	}
	for i := range dashA {
		if math.Abs(dashA[i]-dashB[i]) > 0.01 {
			return false
		}
	}
	return true
}

// docxFloatSliceEqual 在容差范围内判断两个float64切片是否逐项一致
// 入参: a 切片A, b 切片B
// 返回: bool 是否一致
func docxFloatSliceEqual(a, b []float64) bool {
	if len(a) != len(b) {
		return false
	}
	for i := range a {
		if math.Abs(a[i]-b[i]) > 0.01 {
			return false
		}
	}
	return true
}

// docxRunFormatEqual 判断两个WordRun的可视字符格式是否一致
// 入参: a Run A, b Run B
// 返回: bool 字符格式是否一致
func docxRunFormatEqual(a, b WordRun) bool {
	if a.StyleID != b.StyleID || a.Bold != b.Bold || a.BoldCS != b.BoldCS || a.Italic != b.Italic || a.ItalicCS != b.ItalicCS || a.Underline != b.Underline || a.UnderlineStyle != b.UnderlineStyle || a.Strikeout != b.Strikeout || a.DoubleStrike != b.DoubleStrike || a.Superscript != b.Superscript || a.Subscript != b.Subscript || a.Caps != b.Caps || a.SmallCaps != b.SmallCaps || a.Hidden != b.Hidden || a.WebHidden != b.WebHidden || a.Shadow != b.Shadow || a.Outline != b.Outline || a.Emboss != b.Emboss || a.Imprint != b.Imprint || a.RTL != b.RTL {
		return false
	}
	if a.FontFamily != b.FontFamily || a.FontASCII != b.FontASCII || a.FontHighANSI != b.FontHighANSI || a.FontEastAsia != b.FontEastAsia || a.FontCS != b.FontCS || a.Lang != b.Lang || a.EmphasisMark != b.EmphasisMark || math.Abs(a.FontSize-b.FontSize) > 0.01 || math.Abs(a.FontSizeCS-b.FontSizeCS) > 0.01 || math.Abs(a.CharSpacing-b.CharSpacing) > 0.01 || math.Abs(a.CharScaleX-b.CharScaleX) > 0.01 || math.Abs(a.Position-b.Position) > 0.01 {
		return false
	}
	if formatHexRGB(a.Color) != formatHexRGB(b.Color) || (a.Color.A == 0) != (b.Color.A == 0) || a.ColorAuto != b.ColorAuto {
		return false
	}
	if !docxColorPtrEqual(a.Highlight, b.Highlight) || !docxColorPtrEqual(a.Shading, b.Shading) || !docxColorPtrEqual(a.UnderlineColor, b.UnderlineColor) || !docxPaintPtrEqual(a.ShadingPaint, b.ShadingPaint) || !docxStrokePtrEqual(a.Border, b.Border) {
		return false
	}
	return true
}

// docxParaFormatEqual 判断两个WordParagraph的段落格式属性是否一致
// 入参: a 段落A, b 段落B
// 返回: bool 段落格式是否一致
func docxParaFormatEqual(a, b *WordParagraph) bool {
	if a == nil || b == nil {
		return a == b
	}
	if a.StyleID != b.StyleID || a.Align != b.Align || math.Abs(a.SpaceBefore-b.SpaceBefore) > 0.01 || math.Abs(a.SpaceAfter-b.SpaceAfter) > 0.01 || math.Abs(a.LineSpacing-b.LineSpacing) > 0.01 || a.LineRule != b.LineRule || math.Abs(a.IndentLeft-b.IndentLeft) > 0.01 || math.Abs(a.IndentRight-b.IndentRight) > 0.01 || math.Abs(a.FirstLine-b.FirstLine) > 0.01 || a.KeepNext != b.KeepNext || a.KeepLines != b.KeepLines || a.PageBreakBefore != b.PageBreakBefore || a.ListID != b.ListID || a.ListLevel != b.ListLevel || a.RTL != b.RTL || a.OutlineLevel != b.OutlineLevel || a.ContextualSpacing != b.ContextualSpacing {
		return false
	}
	if !docxColorPtrEqual(a.Shading, b.Shading) || !docxPaintPtrEqual(a.ShadingPaint, b.ShadingPaint) {
		return false
	}
	for i := 0; i < 4; i++ {
		if a.ExplicitBorders[i] != b.ExplicitBorders[i] || a.BorderStyles[i] != b.BorderStyles[i] || !docxStrokePtrEqual(a.Borders[i], b.Borders[i]) {
			return false
		}
	}
	if len(a.TabStops) != len(b.TabStops) {
		return false
	}
	for i := range a.TabStops {
		if math.Abs(a.TabStops[i].Pos-b.TabStops[i].Pos) > 0.01 || a.TabStops[i].Align != b.TabStops[i].Align || a.TabStops[i].Leader != b.TabStops[i].Leader {
			return false
		}
	}
	return true
}

// docxTablePropsEqual 判断两个WordTable的表级格式属性（不含行集合与列宽）是否一致
// 入参: a 表格A, b 表格B
// 返回: bool 表级格式属性是否一致
func docxTablePropsEqual(a, b *WordTable) bool {
	if a == nil || b == nil {
		return a == b
	}
	if a.StyleID != b.StyleID || a.Align != b.Align || math.Abs(a.Indent-b.Indent) > 0.01 || math.Abs(a.Width-b.Width) > 0.01 || a.WidthType != b.WidthType || a.LayoutFixed != b.LayoutFixed || a.HasLayout != b.HasLayout || math.Abs(a.CellSpacing-b.CellSpacing) > 0.01 || a.RTL != b.RTL || a.Caption != b.Caption || a.Description != b.Description {
		return false
	}
	if !docxColorPtrEqual(a.Shading, b.Shading) || !docxPaintPtrEqual(a.ShadingPaint, b.ShadingPaint) {
		return false
	}
	for i := 0; i < 6; i++ {
		if a.ExplicitBorders[i] != b.ExplicitBorders[i] || a.BorderStyles[i] != b.BorderStyles[i] || !docxStrokePtrEqual(a.Borders[i], b.Borders[i]) {
			return false
		}
	}
	for i := 0; i < 4; i++ {
		if a.HasDefaultPadding[i] != b.HasDefaultPadding[i] || math.Abs(a.DefaultPadding[i]-b.DefaultPadding[i]) > 0.01 {
			return false
		}
	}
	if (a.Look == nil) != (b.Look == nil) || (a.Look != nil && *a.Look != *b.Look) {
		return false
	}
	if (a.Floating == nil) != (b.Floating == nil) || (a.Floating != nil && *a.Floating != *b.Floating) {
		return false
	}
	return true
}

// docxTableRowPropsEqual 判断两个WordTableRow的行级格式属性是否一致
// 入参: a 行A, b 行B
// 返回: bool 行级格式属性是否一致
func docxTableRowPropsEqual(a, b WordTableRow) bool {
	return math.Abs(a.Height-b.Height) <= 0.01 && a.ExactHeight == b.ExactHeight && a.CantSplit == b.CantSplit && a.IsHeader == b.IsHeader && a.GridBefore == b.GridBefore && a.GridAfter == b.GridAfter && math.Abs(a.WidthBefore-b.WidthBefore) <= 0.01 && math.Abs(a.WidthAfter-b.WidthAfter) <= 0.01 && a.HasConditionalStyle == b.HasConditionalStyle && a.ConditionalStyle == b.ConditionalStyle
}

// docxTableCellPropsEqual 判断两个WordTableCell的单元格级格式属性是否一致
// 入参: a 单元格A, b 单元格B
// 返回: bool 单元格级格式属性是否一致
func docxTableCellPropsEqual(a, b WordTableCell) bool {
	if math.Abs(a.Width-b.Width) > 0.01 || a.WidthType != b.WidthType || math.Abs(a.WidthPct-b.WidthPct) > 0.01 || a.ColSpan != b.ColSpan || a.RowSpan != b.RowSpan || a.VMergeContinue != b.VMergeContinue || a.VerticalAlign != b.VerticalAlign || a.TextDirection != b.TextDirection || a.NoWrap != b.NoWrap || a.FitText != b.FitText || a.HideMark != b.HideMark || a.HasConditionalStyle != b.HasConditionalStyle || a.ConditionalStyle != b.ConditionalStyle {
		return false
	}
	if !docxColorPtrEqual(a.Shading, b.Shading) || !docxPaintPtrEqual(a.ShadingPaint, b.ShadingPaint) {
		return false
	}
	for i := 0; i < 4; i++ {
		if a.ExplicitBorders[i] != b.ExplicitBorders[i] || a.BorderStyles[i] != b.BorderStyles[i] || !docxStrokePtrEqual(a.Borders[i], b.Borders[i]) {
			return false
		}
		if a.HasPadding[i] != b.HasPadding[i] || math.Abs(a.Padding[i]-b.Padding[i]) > 0.01 {
			return false
		}
	}
	if a.DiagTLBRStyle != b.DiagTLBRStyle || a.DiagBLTRStyle != b.DiagBLTRStyle || !docxStrokePtrEqual(a.DiagTLBR, b.DiagTLBR) || !docxStrokePtrEqual(a.DiagBLTR, b.DiagBLTR) {
		return false
	}
	return true
}

// docxParagraphRunsFormatChanged 比较两个段落Run流（逐字符与嵌套行内SDT）是否存在字符格式差异
// 入参: a 段落A, b 段落B
// 返回: bool Run字符格式是否存在差异
func docxParagraphRunsFormatChanged(a, b *WordParagraph) bool {
	if a == nil || b == nil {
		return a != b
	}
	var compareRuns func(ra, rb []WordRun) bool
	compareRuns = func(ra, rb []WordRun) bool {
		ka, ua := docxTokenizeRunsByGranularity(ra, WordCompareOptions{Granularity: "char"})
		kb, ub := docxTokenizeRunsByGranularity(rb, WordCompareOptions{Granularity: "char"})
		if len(ua) != len(ub) {
			if len(ra) != len(rb) {
				return true
			}
			for i := range ra {
				if !docxRunFormatEqual(ra[i], rb[i]) {
					return true
				}
				if (ra[i].SDT == nil) != (rb[i].SDT == nil) || (ra[i].SDT != nil && !docxSDTFormatEqual(ra[i].SDT, rb[i].SDT)) {
					return true
				}
			}
			return false
		}
		for i := range ua {
			if ka[i] != kb[i] || !docxRunFormatEqual(ua[i], ub[i]) {
				return true
			}
			if (ua[i].SDT == nil) != (ub[i].SDT == nil) || (ua[i].SDT != nil && !docxSDTFormatEqual(ua[i].SDT, ub[i].SDT)) {
				return true
			}
		}
		return false
	}
	return compareRuns(a.Runs, b.Runs)
}

// docxTableFormatEqual 全面比较两个表格的表级属性、列宽、行属性、单元格格式与内部块格式是否完全一致
// 入参: a 表格A, b 表格B
// 返回: bool 表格格式是否完全一致
func docxTableFormatEqual(a, b *WordTable) bool {
	if a == nil || b == nil {
		return a == b
	}
	if !docxTablePropsEqual(a, b) || !docxFloatSliceEqual(a.ColWidths, b.ColWidths) || len(a.Rows) != len(b.Rows) {
		return false
	}
	for ri := range a.Rows {
		ra, rb := a.Rows[ri], b.Rows[ri]
		if !docxTableRowPropsEqual(ra, rb) || len(ra.Cells) != len(rb.Cells) {
			return false
		}
		for ci := range ra.Cells {
			ca, cb := ra.Cells[ci], rb.Cells[ci]
			if !docxTableCellPropsEqual(ca, cb) || len(ca.Blocks) != len(cb.Blocks) {
				return false
			}
			for bi := range ca.Blocks {
				if docxBlockFormatChanged(ca.Blocks[bi], cb.Blocks[bi]) {
					return false
				}
			}
		}
	}
	return true
}

// docxSDTPropsEqual 判断两个WordSDT自身属性及OuterSDT链属性是否一致
// 入参: a 内容控件A, b 内容控件B
// 返回: bool 属性是否一致
func docxSDTPropsEqual(a, b *WordSDT) bool {
	seenA := make(map[*WordSDT]bool)
	seenB := make(map[*WordSDT]bool)
	for curA, curB := a, b; curA != nil || curB != nil; {
		if curA == nil || curB == nil {
			return false
		}
		if seenA[curA] || seenB[curB] {
			return seenA[curA] && seenB[curB]
		}
		seenA[curA] = true
		seenB[curB] = true
		if curA.Tag != curB.Tag || curA.Alias != curB.Alias || curA.Type != curB.Type || curA.Appearance != curB.Appearance || curA.Lock != curB.Lock || curA.Checked != curB.Checked || curA.DateFormat != curB.DateFormat || curA.DateLocale != curB.DateLocale || curA.DateCalendar != curB.DateCalendar || curA.FullDate != curB.FullDate || curA.Placeholder != curB.Placeholder || curA.ShowingPlaceholder != curB.ShowingPlaceholder || curA.RepeatingSectionTitle != curB.RepeatingSectionTitle || curA.DoNotAllowInsertDelete != curB.DoNotAllowInsertDelete || curA.TOCInstr != curB.TOCInstr {
			return false
		}
		curA = curA.OuterSDT
		curB = curB.OuterSDT
	}
	return true
}

// docxSDTFormatEqual 递归比较两个WordSDT的属性、内部块列表与行内Run流是否存在格式差异
// 入参: a 内容控件A, b 内容控件B
// 返回: bool 是否完全一致
func docxSDTFormatEqual(a, b *WordSDT) bool {
	if a == nil || b == nil {
		return a == b
	}
	if !docxSDTPropsEqual(a, b) || len(a.Blocks) != len(b.Blocks) {
		return false
	}
	for i := range a.Blocks {
		if docxBlockFormatChanged(a.Blocks[i], b.Blocks[i]) {
			return false
		}
	}
	if len(a.Runs) > 0 || len(b.Runs) > 0 {
		if docxParagraphRunsFormatChanged(&WordParagraph{Runs: a.Runs}, &WordParagraph{Runs: b.Runs}) {
			return false
		}
	}
	return true
}

// docxNormalizeCompareKey 按Compare选项规范化比较键字符串（忽略大小写与空白压缩）
// 入参: s 原始键字符串, opt 比对选项
// 返回: string 规范化键字符串
func docxNormalizeCompareKey(s string, opt WordCompareOptions) string {
	if opt.IgnoreWhitespace {
		s = strings.Join(strings.Fields(s), " ")
	}
	if opt.IgnoreCase {
		s = strings.ToLower(s)
	}
	return s
}

// docxTokenizeRunsByGranularity 按指定比对粒度（word/char）将Run切片拆分为比较单元
// 入参: runs 源Run切片, opt 比对选项
// 返回: []string 比较键切片, []WordRun 单元Run切片
func docxTokenizeRunsByGranularity(runs []WordRun, opt WordCompareOptions) ([]string, []WordRun) {
	gran := strings.ToLower(strings.TrimSpace(opt.Granularity))
	if gran == "char" {
		var keys []string
		var units []WordRun
		for _, r := range runs {
			if r.Text == "" || r.Image != nil || r.Shape != nil || r.Math != nil || r.Chart != nil || r.SmartArt != nil || r.VML != nil || r.SDT != nil || r.Tab || r.Break || r.PageBreak || r.ColumnBreak || r.FootnoteID > 0 || r.EndnoteID > 0 {
				k, u := docxTokenizeCompareRuns([]WordRun{r})
				for i := range k {
					keys = append(keys, docxNormalizeCompareKey(k[i], opt))
					units = append(units, u[i])
				}
				continue
			}
			for _, ch := range r.Text {
				s := string(ch)
				if opt.IgnoreWhitespace && unicode.IsSpace(ch) {
					s = " "
				}
				cp := docxCloneRun(r)
				cp.Text = string(ch)
				keys = append(keys, docxNormalizeCompareKey(s, opt))
				units = append(units, cp)
			}
		}
		return keys, units
	}
	keys, units := docxTokenizeCompareRuns(runs)
	if opt.IgnoreCase || opt.IgnoreWhitespace {
		for i := range keys {
			keys[i] = docxNormalizeCompareKey(keys[i], opt)
		}
	}
	return keys, units
}

// docxDiffParagraphsWithOptions 按完整WordCompareOptions对两个段落执行Diff并可选生成rPrChange与pPrChange
// 入参: oldP 旧段落, newP 新段落, author 作者, date 时间戳, nextID 自增ID指针, opt 比对选项
// 返回: *WordParagraph 带修订标记的比对段落
func docxDiffParagraphsWithOptions(oldP, newP *WordParagraph, author, date string, nextID *int, opt WordCompareOptions) *WordParagraph {
	if oldP == nil && newP == nil {
		return &WordParagraph{}
	}
	if oldP == nil {
		res := docxCloneParagraph(newP)
		blk := WordBlock{Kind: "paragraph", Paragraph: res}
		docxMarkBlockRevision(&blk, "ins", author, date, nextID)
		return res
	}
	if newP == nil {
		res := docxCloneParagraph(oldP)
		blk := WordBlock{Kind: "paragraph", Paragraph: res}
		docxMarkBlockRevision(&blk, "del", author, date, nextID)
		return res
	}
	res := docxCloneParagraph(newP)
	if opt.CompareFormatting && !docxParaFormatEqual(oldP, newP) {
		id := *nextID
		*nextID++
		prev := docxCloneParagraph(oldP)
		prev.Runs = nil
		prev.Revision = nil
		res.Revision = &WordRevision{Type: "pPrChange", ID: id, Author: author, Date: date, PrevParagraph: prev}
	}
	gran := strings.ToLower(strings.TrimSpace(opt.Granularity))
	if gran == "paragraph" {
		oldKey := docxNormalizeCompareKey(docxParagraphCompareSig(oldP), opt)
		newKey := docxNormalizeCompareKey(docxParagraphCompareSig(newP), opt)
		if oldKey != newKey {
			delID := *nextID
			*nextID++
			insID := *nextID
			*nextID++
			var merged []WordRun
			for _, r := range oldP.Runs {
				cr := docxCloneRun(r)
				cr.Revision = &WordRevision{Type: "del", ID: delID, Author: author, Date: date}
				merged = append(merged, cr)
			}
			for _, r := range newP.Runs {
				cr := docxCloneRun(r)
				cr.Revision = &WordRevision{Type: "ins", ID: insID, Author: author, Date: date}
				merged = append(merged, cr)
			}
			res.Runs = merged
			return res
		}
	}
	var mathRuns []WordRun
	if docxMathCompareSig(oldP.MathPara) != docxMathCompareSig(newP.MathPara) {
		res.MathPara = nil
		if oldP.MathPara != nil {
			id := *nextID
			*nextID++
			for _, dm := range docxDemoteMathParaToInline(oldP.MathPara) {
				mathRuns = append(mathRuns, WordRun{Math: dm, Revision: &WordRevision{Type: "del", ID: id, Author: author, Date: date}})
			}
		}
		if newP.MathPara != nil {
			id := *nextID
			*nextID++
			for _, im := range docxDemoteMathParaToInline(newP.MathPara) {
				mathRuns = append(mathRuns, WordRun{Math: im, Revision: &WordRevision{Type: "ins", ID: id, Author: author, Date: date}})
			}
		}
	}
	aKeys, aUnits := docxTokenizeRunsByGranularity(oldP.Runs, opt)
	bKeys, bUnits := docxTokenizeRunsByGranularity(newP.Runs, opt)
	pairs := docxLCSPairs(aKeys, bKeys)
	var merged []WordRun
	merged = append(merged, mathRuns...)
	ai, bi := 0, 0
	for _, pr := range pairs {
		if ai < pr[0] {
			id := *nextID
			*nextID++
			for k := ai; k < pr[0]; k++ {
				u := aUnits[k]
				u.Revision = &WordRevision{Type: "del", ID: id, Author: author, Date: date}
				merged = append(merged, u)
			}
		}
		if bi < pr[1] {
			id := *nextID
			*nextID++
			for k := bi; k < pr[1]; k++ {
				u := bUnits[k]
				u.Revision = &WordRevision{Type: "ins", ID: id, Author: author, Date: date}
				merged = append(merged, u)
			}
		}
		kept := bUnits[pr[1]]
		if opt.CompareFormatting && !docxRunFormatEqual(aUnits[pr[0]], kept) {
			id := *nextID
			*nextID++
			prevR := docxCloneRun(aUnits[pr[0]])
			prevR.Revision = nil
			prevR.FormatRevision = nil
			kept.FormatRevision = &WordRevision{Type: "rPrChange", ID: id, Author: author, Date: date, PrevRun: &prevR}
		}
		merged = append(merged, kept)
		ai = pr[0] + 1
		bi = pr[1] + 1
	}
	if ai < len(aUnits) {
		id := *nextID
		*nextID++
		for k := ai; k < len(aUnits); k++ {
			u := aUnits[k]
			u.Revision = &WordRevision{Type: "del", ID: id, Author: author, Date: date}
			merged = append(merged, u)
		}
	}
	if bi < len(bUnits) {
		id := *nextID
		*nextID++
		for k := bi; k < len(bUnits); k++ {
			u := bUnits[k]
			u.Revision = &WordRevision{Type: "ins", ID: id, Author: author, Date: date}
			merged = append(merged, u)
		}
	}
	res.Runs = docxMergeConsecutiveDiffRuns(merged)
	for _, cid := range oldP.CommentIDs {
		res.CommentIDs = docxAppendUniqueInt(res.CommentIDs, cid)
	}
	for _, cid := range newP.CommentIDs {
		res.CommentIDs = docxAppendUniqueInt(res.CommentIDs, cid)
	}
	for _, bm := range newP.Bookmarks {
		if !docxStringSliceContains(res.Bookmarks, bm) {
			res.Bookmarks = append(res.Bookmarks, bm)
		}
	}
	return res
}

// docxAttachMoveRangeToBlock 为块内首个与末个Run附加成对的moveFrom或moveTo范围标记
// 入参: blk 目标块指针, moveType "moveFrom"或"moveTo", rangeID 范围ID, moveName 配对移动名, author 作者, date 时间戳
func docxAttachMoveRangeToBlock(blk *WordBlock, moveType string, rangeID int, moveName, author, date string) {
	if blk == nil {
		return
	}
	var targetPara *WordParagraph
	if blk.Paragraph != nil {
		targetPara = blk.Paragraph
	} else if blk.SDT != nil && len(blk.SDT.Blocks) > 0 && blk.SDT.Blocks[0].Paragraph != nil {
		targetPara = blk.SDT.Blocks[0].Paragraph
	}
	if targetPara == nil {
		return
	}
	if len(targetPara.Runs) == 0 {
		targetPara.Runs = []WordRun{{}}
	}
	startMR := WordMoveRange{Type: moveType, ID: rangeID, Name: moveName, Author: author, Date: date, End: false}
	endMR := WordMoveRange{Type: moveType, ID: rangeID, Name: moveName, Author: author, Date: date, End: true}
	targetPara.Runs[0].MoveRanges = append([]WordMoveRange{startMR}, targetPara.Runs[0].MoveRanges...)
	last := len(targetPara.Runs) - 1
	targetPara.Runs[last].MoveRanges = append(targetPara.Runs[last].MoveRanges, endMR)
}

// docxDiffTablesWithOptions 按WordCompareOptions对两个表格执行行、单元格与属性Diff
// 入参: oldTbl 旧表格, newTbl 新表格, author 作者, date 时间戳, nextID 自增ID指针, opt 比对选项
// 返回: *WordTable 带修订标记的比对表格
func docxDiffTablesWithOptions(oldTbl, newTbl *WordTable, author, date string, nextID *int, opt WordCompareOptions) *WordTable {
	res := docxCloneTable(newTbl)
	if oldTbl == nil {
		blk := WordBlock{Kind: "table", Table: res}
		docxMarkBlockRevision(&blk, "ins", author, date, nextID)
		return res
	}
	if newTbl == nil {
		res = docxCloneTable(oldTbl)
		blk := WordBlock{Kind: "table", Table: res}
		docxMarkBlockRevision(&blk, "del", author, date, nextID)
		return res
	}
	if opt.CompareFormatting && !docxTablePropsEqual(oldTbl, newTbl) {
		id := *nextID
		*nextID++
		prevT := docxCloneTable(oldTbl)
		prevT.Rows = nil
		prevT.Revision = nil
		res.Revision = &WordRevision{Type: "tblPrChange", ID: id, Author: author, Date: date, PrevTable: prevT}
	}
	if opt.CompareFormatting && !docxFloatSliceEqual(oldTbl.ColWidths, newTbl.ColWidths) && len(oldTbl.ColWidths) > 0 {
		id := *nextID
		*nextID++
		res.GridRevision = &WordRevision{Type: "tblGridChange", ID: id, Author: author, Date: date, PrevGridCols: append([]float64(nil), oldTbl.ColWidths...)}
	}
	rowSig := func(row WordTableRow) string {
		var sb strings.Builder
		for _, c := range row.Cells {
			sb.WriteString(docxNormalizeCompareKey(docxBlocksCompareSig(c.Blocks), opt))
			sb.WriteByte('|')
		}
		return sb.String()
	}
	aSigs := make([]string, len(oldTbl.Rows))
	for i, r := range oldTbl.Rows {
		aSigs[i] = rowSig(r)
	}
	bSigs := make([]string, len(newTbl.Rows))
	for i, r := range newTbl.Rows {
		bSigs[i] = rowSig(r)
	}
	pairs := docxLCSPairs(aSigs, bSigs)
	var outRows []WordTableRow
	diffRowPair := func(rA, rB WordTableRow) WordTableRow {
		row := *docxCloneTableRow(&rB)
		if opt.CompareFormatting && !docxTableRowPropsEqual(rA, rB) {
			id := *nextID
			*nextID++
			prevR := *docxCloneTableRow(&rA)
			prevR.Cells = nil
			prevR.Revision = nil
			row.Revision = &WordRevision{Type: "trPrChange", ID: id, Author: author, Date: date, PrevRow: &prevR}
		}
		maxC := max(len(rA.Cells), len(rB.Cells))
		cells := make([]WordTableCell, 0, maxC)
		for ci := 0; ci < maxC; ci++ {
			if ci < len(rA.Cells) && ci < len(rB.Cells) {
				c := docxCloneTableCell(rB.Cells[ci])
				if opt.CompareFormatting && !docxTableCellPropsEqual(rA.Cells[ci], rB.Cells[ci]) {
					id := *nextID
					*nextID++
					prevC := docxCloneTableCell(rA.Cells[ci])
					prevC.Blocks = nil
					prevC.Revision = nil
					c.Revision = &WordRevision{Type: "tcPrChange", ID: id, Author: author, Date: date, PrevCell: &prevC}
				}
				c.Blocks = docxDiffBlocksWithOptions(rA.Cells[ci].Blocks, rB.Cells[ci].Blocks, author, date, nextID, opt)
				cells = append(cells, c)
			} else if ci < len(rA.Cells) {
				c := docxCloneTableCell(rA.Cells[ci])
				id := *nextID
				*nextID++
				c.CellRevision = &WordRevision{Type: "cellDel", ID: id, Author: author, Date: date}
				for bi := range c.Blocks {
					docxMarkBlockRevision(&c.Blocks[bi], "del", author, date, nextID)
				}
				cells = append(cells, c)
			} else {
				c := docxCloneTableCell(rB.Cells[ci])
				id := *nextID
				*nextID++
				c.CellRevision = &WordRevision{Type: "cellIns", ID: id, Author: author, Date: date}
				for bi := range c.Blocks {
					docxMarkBlockRevision(&c.Blocks[bi], "ins", author, date, nextID)
				}
				cells = append(cells, c)
			}
		}
		row.Cells = cells
		return row
	}
	ai, bi := 0, 0
	for _, pr := range pairs {
		for ai < pr[0] && bi < pr[1] {
			outRows = append(outRows, diffRowPair(oldTbl.Rows[ai], newTbl.Rows[bi]))
			ai++
			bi++
		}
		for ; ai < pr[0]; ai++ {
			r := *docxCloneTableRow(&oldTbl.Rows[ai])
			id := *nextID
			*nextID++
			r.Revision = &WordRevision{Type: "del", ID: id, Author: author, Date: date}
			for ci := range r.Cells {
				for blkI := range r.Cells[ci].Blocks {
					docxMarkBlockRevision(&r.Cells[ci].Blocks[blkI], "del", author, date, nextID)
				}
			}
			outRows = append(outRows, r)
		}
		for ; bi < pr[1]; bi++ {
			r := *docxCloneTableRow(&newTbl.Rows[bi])
			id := *nextID
			*nextID++
			r.Revision = &WordRevision{Type: "ins", ID: id, Author: author, Date: date}
			for ci := range r.Cells {
				for blkI := range r.Cells[ci].Blocks {
					docxMarkBlockRevision(&r.Cells[ci].Blocks[blkI], "ins", author, date, nextID)
				}
			}
			outRows = append(outRows, r)
		}
		if opt.CompareFormatting {
			outRows = append(outRows, diffRowPair(oldTbl.Rows[pr[0]], newTbl.Rows[pr[1]]))
		} else {
			outRows = append(outRows, *docxCloneTableRow(&newTbl.Rows[pr[1]]))
		}
		ai = pr[0] + 1
		bi = pr[1] + 1
	}
	for ai < len(oldTbl.Rows) && bi < len(newTbl.Rows) {
		outRows = append(outRows, diffRowPair(oldTbl.Rows[ai], newTbl.Rows[bi]))
		ai++
		bi++
	}
	for ; ai < len(oldTbl.Rows); ai++ {
		r := *docxCloneTableRow(&oldTbl.Rows[ai])
		id := *nextID
		*nextID++
		r.Revision = &WordRevision{Type: "del", ID: id, Author: author, Date: date}
		for ci := range r.Cells {
			for blkI := range r.Cells[ci].Blocks {
				docxMarkBlockRevision(&r.Cells[ci].Blocks[blkI], "del", author, date, nextID)
			}
		}
		outRows = append(outRows, r)
	}
	for ; bi < len(newTbl.Rows); bi++ {
		r := *docxCloneTableRow(&newTbl.Rows[bi])
		id := *nextID
		*nextID++
		r.Revision = &WordRevision{Type: "ins", ID: id, Author: author, Date: date}
		for ci := range r.Cells {
			for blkI := range r.Cells[ci].Blocks {
				docxMarkBlockRevision(&r.Cells[ci].Blocks[blkI], "ins", author, date, nextID)
			}
		}
		outRows = append(outRows, r)
	}
	res.Rows = outRows
	docxComputeTableRowSpans(res)
	return res
}

// docxDiffBlocksWithOptions 按WordCompareOptions对两个块切片执行结构化LCS比对（支持格式修订、SDT递归Diff与块移动检测）
// 入参: oldBlks 旧块切片, newBlks 新块切片, author 作者, date 时间戳, nextID 自增ID指针, opt 比对选项
// 返回: []WordBlock 带修订标记的结果块切片
func docxDiffBlocksWithOptions(oldBlks, newBlks []WordBlock, author, date string, nextID *int, opt WordCompareOptions) []WordBlock {
	aSigs := make([]string, len(oldBlks))
	for i, b := range oldBlks {
		aSigs[i] = docxNormalizeCompareKey(docxBlockCompareSig(b), opt)
	}
	bSigs := make([]string, len(newBlks))
	for i, b := range newBlks {
		bSigs[i] = docxNormalizeCompareKey(docxBlockCompareSig(b), opt)
	}
	pairs := docxLCSPairs(aSigs, bSigs)
	moveFromIdx := make(map[int]string)
	moveToIdx := make(map[int]string)
	if opt.CompareMoves {
		matchedA := make(map[int]bool, len(pairs))
		matchedB := make(map[int]bool, len(pairs))
		for _, pr := range pairs {
			matchedA[pr[0]] = true
			matchedB[pr[1]] = true
		}
		unmatchedBBySig := make(map[string][]int)
		for bi := range newBlks {
			if matchedB[bi] {
				continue
			}
			sig := strings.TrimSpace(bSigs[bi])
			if sig != "" && sig != "P:" {
				unmatchedBBySig[sig] = append(unmatchedBBySig[sig], bi)
			}
		}
		moveSeq := 0
		for ai := range oldBlks {
			if matchedA[ai] {
				continue
			}
			sig := strings.TrimSpace(aSigs[ai])
			if cands := unmatchedBBySig[sig]; len(cands) > 0 {
				moveSeq++
				mName := "move" + strconv.Itoa(moveSeq)
				targetB := cands[0]
				unmatchedBBySig[sig] = cands[1:]
				moveFromIdx[ai] = mName
				moveToIdx[targetB] = mName
			}
		}
	}
	var out []WordBlock
	emitDel := func(ai int) {
		blk := oldBlks[ai].Clone()
		if mName, isMove := moveFromIdx[ai]; isMove {
			docxMarkBlockRevision(&blk, "moveFrom", author, date, nextID)
			rid := *nextID
			*nextID++
			docxAttachMoveRangeToBlock(&blk, "moveFrom", rid, mName, author, date)
		} else {
			docxMarkBlockRevision(&blk, "del", author, date, nextID)
		}
		out = append(out, blk)
	}
	emitIns := func(bi int) {
		blk := newBlks[bi].Clone()
		if mName, isMove := moveToIdx[bi]; isMove {
			docxMarkBlockRevision(&blk, "moveTo", author, date, nextID)
			rid := *nextID
			*nextID++
			docxAttachMoveRangeToBlock(&blk, "moveTo", rid, mName, author, date)
		} else {
			docxMarkBlockRevision(&blk, "ins", author, date, nextID)
		}
		out = append(out, blk)
	}
	emitGap := func(aStart, aEnd, bStart, bEnd int) {
		ai, bi := aStart, bStart
		for ai < aEnd && bi < bEnd {
			if _, isMove := moveFromIdx[ai]; isMove {
				emitDel(ai)
				ai++
				continue
			}
			if _, isMove := moveToIdx[bi]; isMove {
				emitIns(bi)
				bi++
				continue
			}
			ba, bb := oldBlks[ai], newBlks[bi]
			ka, kb := docxNormalizeBlockKind(ba), docxNormalizeBlockKind(bb)
			if ka == "paragraph" && kb == "paragraph" && ba.Paragraph != nil && bb.Paragraph != nil {
				out = append(out, WordBlock{Kind: "paragraph", Paragraph: docxDiffParagraphsWithOptions(ba.Paragraph, bb.Paragraph, author, date, nextID, opt)})
				ai++
				bi++
				continue
			}
			if ka == "table" && kb == "table" && ba.Table != nil && bb.Table != nil {
				out = append(out, WordBlock{Kind: "table", Table: docxDiffTablesWithOptions(ba.Table, bb.Table, author, date, nextID, opt)})
				ai++
				bi++
				continue
			}
			if ka == "sdt" && kb == "sdt" && ba.SDT != nil && bb.SDT != nil && strings.EqualFold(ba.SDT.Tag, bb.SDT.Tag) {
				ns := docxCloneSDT(bb.SDT)
				ns.Blocks = docxDiffBlocksWithOptions(ba.SDT.Blocks, bb.SDT.Blocks, author, date, nextID, opt)
				if len(ba.SDT.Runs) > 0 || len(bb.SDT.Runs) > 0 {
					dp := docxDiffParagraphsWithOptions(&WordParagraph{Runs: ba.SDT.Runs}, &WordParagraph{Runs: bb.SDT.Runs}, author, date, nextID, opt)
					ns.Runs = dp.Runs
				}
				out = append(out, WordBlock{Kind: "sdt", SDT: ns})
				ai++
				bi++
				continue
			}
			emitDel(ai)
			emitIns(bi)
			ai++
			bi++
		}
		for ; ai < aEnd; ai++ {
			emitDel(ai)
		}
		for ; bi < bEnd; bi++ {
			emitIns(bi)
		}
	}
	ai, bi := 0, 0
	for _, pr := range pairs {
		emitGap(ai, pr[0], bi, pr[1])
		ba, bb := oldBlks[pr[0]], newBlks[pr[1]]
		ka, kb := docxNormalizeBlockKind(ba), docxNormalizeBlockKind(bb)
		if opt.CompareFormatting && ka == "paragraph" && kb == "paragraph" && ba.Paragraph != nil && bb.Paragraph != nil {
			out = append(out, WordBlock{Kind: "paragraph", Paragraph: docxDiffParagraphsWithOptions(ba.Paragraph, bb.Paragraph, author, date, nextID, opt)})
		} else if opt.CompareFormatting && ka == "table" && kb == "table" && ba.Table != nil && bb.Table != nil {
			out = append(out, WordBlock{Kind: "table", Table: docxDiffTablesWithOptions(ba.Table, bb.Table, author, date, nextID, opt)})
		} else if opt.CompareFormatting && ka == "sdt" && kb == "sdt" && ba.SDT != nil && bb.SDT != nil {
			ns := docxCloneSDT(bb.SDT)
			ns.Blocks = docxDiffBlocksWithOptions(ba.SDT.Blocks, bb.SDT.Blocks, author, date, nextID, opt)
			if len(ba.SDT.Runs) > 0 || len(bb.SDT.Runs) > 0 {
				dp := docxDiffParagraphsWithOptions(&WordParagraph{Runs: ba.SDT.Runs}, &WordParagraph{Runs: bb.SDT.Runs}, author, date, nextID, opt)
				ns.Runs = dp.Runs
			}
			out = append(out, WordBlock{Kind: "sdt", SDT: ns})
		} else {
			out = append(out, bb.Clone())
		}
		ai = pr[0] + 1
		bi = pr[1] + 1
	}
	emitGap(ai, len(oldBlks), bi, len(newBlks))
	return out
}

// docxDiffHeaderFooterWithOptions 按WordCompareOptions比对两个页眉或页脚块流
// 入参: a 旧页眉页脚, b 新页眉页脚, author 作者, date 时间戳, nextID 自增ID指针, opt 比对选项
// 返回: *WordHeaderFooter 比对后页眉页脚指针
func docxDiffHeaderFooterWithOptions(a, b *WordHeaderFooter, author, date string, nextID *int, opt WordCompareOptions) *WordHeaderFooter {
	if a == nil && b == nil {
		return nil
	}
	if a == nil {
		cp := docxCloneHeaderFooter(b)
		docxMarkHeaderFooterRevision(cp, "ins", author, date, nextID)
		return cp
	}
	if b == nil {
		cp := docxCloneHeaderFooter(a)
		docxMarkHeaderFooterRevision(cp, "del", author, date, nextID)
		return cp
	}
	return &WordHeaderFooter{Blocks: docxDiffBlocksWithOptions(a.Blocks, b.Blocks, author, date, nextID, opt)}
}

// docxCompareDocumentsContext 执行支持全套WordCompareOptions的高级文档结构化比对
// 入参: ctx 取消上下文, d 基准文档, other 目标文档, opts 可选比对配置
// 返回: *WordDocument 含标准修订标记的比对文档, error 参数或取消错误
func docxCompareDocumentsContext(ctx context.Context, d, other *WordDocument, opts ...WordCompareOptions) (*WordDocument, error) {
	if d == nil || other == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	var opt WordCompareOptions
	if len(opts) > 0 {
		opt = opts[0]
	}
	author, date := docxDefaultRevisionAuthor(other)
	if strings.TrimSpace(opt.Author) != "" {
		author = strings.TrimSpace(opt.Author)
	}
	if strings.TrimSpace(opt.Date) != "" {
		date = strings.TrimSpace(opt.Date)
	}
	out := docxCloneDocument(d)
	out.TrackRevisions = true
	out.srcPkg = nil
	out.srcMainPart = ""
	out.hasOrigSnapshot = false
	otherWork := docxCloneDocument(other)
	docxPrepareCompareOther(out, otherWork)
	nextID := docxNextRevisionID(out)
	if n2 := docxNextRevisionID(otherWork); n2 > nextID {
		nextID = n2
	}
	maxSec := max(len(d.Sections), len(otherWork.Sections))
	out.Sections = make([]*WordSection, 0, maxSec)
	for si := 0; si < maxSec; si++ {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		var sa, sb *WordSection
		if si < len(d.Sections) {
			sa = d.Sections[si]
		}
		if si < len(otherWork.Sections) {
			sb = otherWork.Sections[si]
		}
		if sa != nil && sb != nil {
			sec := docxCloneSection(sb)
			if opt.CompareFormatting && (math.Abs(sa.PageWidth-sb.PageWidth) > 0.1 || math.Abs(sa.PageHeight-sb.PageHeight) > 0.1 || sa.Landscape != sb.Landscape || math.Abs(sa.MarginTop-sb.MarginTop) > 0.1 || math.Abs(sa.MarginLeft-sb.MarginLeft) > 0.1) {
				id := nextID
				nextID++
				prevSec := docxCloneSection(sa)
				prevSec.Blocks = nil
				prevSec.Revision = nil
				sec.Revision = &WordRevision{Type: "sectPrChange", ID: id, Author: author, Date: date, PrevSection: prevSec}
			}
			sec.Blocks = docxDiffBlocksWithOptions(sa.Blocks, sb.Blocks, author, date, &nextID, opt)
			sec.Header = docxDiffHeaderFooterWithOptions(sa.Header, sb.Header, author, date, &nextID, opt)
			sec.Footer = docxDiffHeaderFooterWithOptions(sa.Footer, sb.Footer, author, date, &nextID, opt)
			sec.FirstHeader = docxDiffHeaderFooterWithOptions(sa.FirstHeader, sb.FirstHeader, author, date, &nextID, opt)
			sec.FirstFooter = docxDiffHeaderFooterWithOptions(sa.FirstFooter, sb.FirstFooter, author, date, &nextID, opt)
			sec.EvenHeader = docxDiffHeaderFooterWithOptions(sa.EvenHeader, sb.EvenHeader, author, date, &nextID, opt)
			sec.EvenFooter = docxDiffHeaderFooterWithOptions(sa.EvenFooter, sb.EvenFooter, author, date, &nextID, opt)
			if sec.FirstHeader != nil || sec.FirstFooter != nil {
				sec.DifferentFirst = true
			}
			if sec.EvenHeader != nil || sec.EvenFooter != nil {
				sec.DifferentOddEven = true
			}
			out.Sections = append(out.Sections, sec)
		} else if sa != nil {
			sec := docxCloneSection(sa)
			for bi := range sec.Blocks {
				docxMarkBlockRevision(&sec.Blocks[bi], "del", author, date, &nextID)
			}
			for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
				docxMarkHeaderFooterRevision(hf, "del", author, date, &nextID)
			}
			out.Sections = append(out.Sections, sec)
		} else if sb != nil {
			sec := docxCloneSection(sb)
			for bi := range sec.Blocks {
				docxMarkBlockRevision(&sec.Blocks[bi], "ins", author, date, &nextID)
			}
			for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
				docxMarkHeaderFooterRevision(hf, "ins", author, date, &nextID)
			}
			out.Sections = append(out.Sections, sec)
		}
	}
	if opt.CompareFootnotes {
		diffNotes := func(oldNotes, newNotes []WordNote) []WordNote {
			byOld := make(map[int]WordNote, len(oldNotes))
			for _, n := range oldNotes {
				byOld[n.ID] = n
			}
			byNew := make(map[int]WordNote, len(newNotes))
			for _, n := range newNotes {
				byNew[n.ID] = n
			}
			var ids []int
			seen := make(map[int]bool)
			for _, n := range oldNotes {
				if !seen[n.ID] {
					seen[n.ID] = true
					ids = append(ids, n.ID)
				}
			}
			for _, n := range newNotes {
				if !seen[n.ID] {
					seen[n.ID] = true
					ids = append(ids, n.ID)
				}
			}
			outNotes := make([]WordNote, 0, len(ids))
			for _, id := range ids {
				na, okA := byOld[id]
				nb, okB := byNew[id]
				if okA && okB {
					outNotes = append(outNotes, WordNote{ID: id, Type: nb.Type, Blocks: docxDiffBlocksWithOptions(na.Blocks, nb.Blocks, author, date, &nextID, opt)})
				} else if okA {
					blks := docxCloneBlocks(na.Blocks)
					for bi := range blks {
						docxMarkBlockRevision(&blks[bi], "del", author, date, &nextID)
					}
					outNotes = append(outNotes, WordNote{ID: id, Type: na.Type, Blocks: blks})
				} else {
					blks := docxCloneBlocks(nb.Blocks)
					for bi := range blks {
						docxMarkBlockRevision(&blks[bi], "ins", author, date, &nextID)
					}
					outNotes = append(outNotes, WordNote{ID: id, Type: nb.Type, Blocks: blks})
				}
			}
			return outNotes
		}
		out.Footnotes = diffNotes(d.Footnotes, other.Footnotes)
		out.Endnotes = diffNotes(d.Endnotes, other.Endnotes)
	}
	if opt.CompareComments {
		byOld := make(map[int]WordComment, len(d.Comments))
		for _, c := range d.Comments {
			byOld[c.ID] = c
		}
		byNew := make(map[int]WordComment, len(other.Comments))
		for _, c := range other.Comments {
			byNew[c.ID] = c
		}
		var ids []int
		seen := make(map[int]bool)
		for _, c := range d.Comments {
			if !seen[c.ID] {
				seen[c.ID] = true
				ids = append(ids, c.ID)
			}
		}
		for _, c := range other.Comments {
			if !seen[c.ID] {
				seen[c.ID] = true
				ids = append(ids, c.ID)
			}
		}
		outCmts := make([]WordComment, 0, len(ids))
		for _, id := range ids {
			ca, okA := byOld[id]
			cb, okB := byNew[id]
			if okA && okB {
				cp := docxCloneComment(cb)
				cp.Blocks = docxDiffBlocksWithOptions(ca.Blocks, cb.Blocks, author, date, &nextID, opt)
				outCmts = append(outCmts, cp)
			} else if okA {
				cp := docxCloneComment(ca)
				for bi := range cp.Blocks {
					docxMarkBlockRevision(&cp.Blocks[bi], "del", author, date, &nextID)
				}
				outCmts = append(outCmts, cp)
			} else {
				cp := docxCloneComment(cb)
				for bi := range cp.Blocks {
					docxMarkBlockRevision(&cp.Blocks[bi], "ins", author, date, &nextID)
				}
				outCmts = append(outCmts, cp)
			}
		}
		out.Comments = outCmts
	}
	docxMergeReferencedAuxForCompare(out, otherWork)
	out.SDTs = docxCollectAllSDTs(out)
	return out, nil
}

// docxEqualStyleDef 判断两个WordStyleDef的核心视觉与结构定义是否等价
// 入参: a 样式定义A, b 样式定义B
// 返回: bool 样式定义是否等价
func docxEqualStyleDef(a, b WordStyleDef) bool {
	if !strings.EqualFold(a.Type, b.Type) || a.BasedOn != b.BasedOn || a.Next != b.Next || a.Link != b.Link {
		return false
	}
	if (a.Paragraph == nil) != (b.Paragraph == nil) {
		return false
	}
	if a.Paragraph != nil && !docxParaFormatEqual(a.Paragraph, b.Paragraph) {
		return false
	}
	if (a.Run == nil) != (b.Run == nil) {
		return false
	}
	if a.Run != nil && !docxRunFormatEqual(*a.Run, *b.Run) {
		return false
	}
	if (a.Table == nil) != (b.Table == nil) {
		return false
	}
	if a.Table != nil && (a.Table.StyleID != b.Table.StyleID || a.Table.Align != b.Table.Align) {
		return false
	}
	return true
}

// docxRewriteDocStyleRefs 递归将文档全部样式、段落、Run、表格与列表级对旧样式ID的引用重映射为新样式ID
// 入参: d 目标文档指针, remap 旧样式ID（小写）到新样式ID的映射表
// 返回: int 被改写的引用总数
func docxRewriteDocStyleRefs(d *WordDocument, remap map[string]string) int {
	if d == nil || len(remap) == 0 {
		return 0
	}
	lookup := func(id string) (string, bool) {
		if id == "" {
			return "", false
		}
		v, ok := remap[strings.ToLower(strings.TrimSpace(id))]
		return v, ok
	}
	count := 0
	for i := range d.Styles {
		changed := false
		if nv, ok := lookup(d.Styles[i].BasedOn); ok {
			d.Styles[i].BasedOn = nv
			changed = true
			count++
		}
		if nv, ok := lookup(d.Styles[i].Next); ok {
			d.Styles[i].Next = nv
			changed = true
			count++
		}
		if nv, ok := lookup(d.Styles[i].Link); ok {
			d.Styles[i].Link = nv
			changed = true
			count++
		}
		if changed && d.Styles[i].ID != "" {
			if d.modifiedStyles == nil {
				d.modifiedStyles = make(map[string]bool)
			}
			d.modifiedStyles[d.Styles[i].ID] = true
		}
	}
	for i := range d.Lists {
		if nv, ok := lookup(d.Lists[i].NumStyleLink); ok {
			d.Lists[i].NumStyleLink = nv
			count++
		}
		if nv, ok := lookup(d.Lists[i].StyleLink); ok {
			d.Lists[i].StyleLink = nv
			count++
		}
		for li := range d.Lists[i].Levels {
			if nv, ok := lookup(d.Lists[i].Levels[li].ParagraphStyleID); ok {
				d.Lists[i].Levels[li].ParagraphStyleID = nv
				count++
			}
		}
		for oi := range d.Lists[i].Overrides {
			if d.Lists[i].Overrides[oi].LevelDef != nil {
				if nv, ok := lookup(d.Lists[i].Overrides[oi].LevelDef.ParagraphStyleID); ok {
					d.Lists[i].Overrides[oi].LevelDef.ParagraphStyleID = nv
					count++
				}
			}
		}
	}
	d.Walk(func(node WordNode) bool {
		switch node.Kind {
		case "paragraph":
			if node.Paragraph != nil {
				if nv, ok := lookup(node.Paragraph.StyleID); ok {
					node.Paragraph.StyleID = nv
					count++
				}
			}
		case "run":
			if node.Run != nil {
				if nv, ok := lookup(node.Run.StyleID); ok {
					node.Run.StyleID = nv
					count++
				}
			}
		case "table":
			if node.Table != nil {
				if nv, ok := lookup(node.Table.StyleID); ok {
					node.Table.StyleID = nv
					count++
				}
			}
		}
		return true
	})
	return count
}

// CombineWordDocuments 以base为共同祖先将ours与theirs执行基于LCS对齐的三方结构化合并，保留双方不同作者的修订标记并同步合并页眉页脚、脚注与批注
// 入参: ctx 取消上下文，nil采用Background, base 基准文档, ours 我方修订文档, theirs 对方修订文档, opts 可选合并配置
// 返回: *WordDocument 含多作者修订标记的三方合并文档, error 参数或取消错误
func CombineWordDocuments(ctx context.Context, base, ours, theirs *WordDocument, opts ...WordCombineOptions) (*WordDocument, error) {
	if base == nil || ours == nil || theirs == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	var opt WordCombineOptions
	if len(opts) > 0 {
		opt = opts[0]
	}
	oursAuthor, oursDate := docxDefaultRevisionAuthor(ours)
	theirsAuthor, theirsDate := docxDefaultRevisionAuthor(theirs)
	if strings.TrimSpace(opt.OursAuthor) != "" {
		oursAuthor = strings.TrimSpace(opt.OursAuthor)
	}
	if strings.TrimSpace(opt.TheirsAuthor) != "" {
		theirsAuthor = strings.TrimSpace(opt.TheirsAuthor)
	}
	if strings.TrimSpace(opt.OursDate) != "" {
		oursDate = strings.TrimSpace(opt.OursDate)
	}
	if strings.TrimSpace(opt.TheirsDate) != "" {
		theirsDate = strings.TrimSpace(opt.TheirsDate)
	}
	cmpOpt := opt.CompareOptions
	out := docxCloneDocument(base)
	out.TrackRevisions = true
	out.srcPkg = nil
	out.srcMainPart = ""
	out.hasOrigSnapshot = false
	oursWork := docxCloneDocument(ours)
	theirsWork := docxCloneDocument(theirs)
	docxPrepareCompareOther(out, oursWork)
	docxPrepareCompareOther(out, theirsWork)
	nextID := max(docxNextRevisionID(out), max(docxNextRevisionID(oursWork), docxNextRevisionID(theirsWork)))
	sameSigs := func(a, b []string) bool {
		if len(a) != len(b) {
			return false
		}
		for i := range a {
			if a[i] != b[i] {
				return false
			}
		}
		return true
	}
	combineBlockSlices := func(baseBlks, oursBlks, theirsBlks []WordBlock) []WordBlock {
		bSigs := make([]string, len(baseBlks))
		for i, b := range baseBlks {
			bSigs[i] = docxNormalizeCompareKey(docxBlockCompareSig(b), cmpOpt)
		}
		oSigs := make([]string, len(oursBlks))
		for i, b := range oursBlks {
			oSigs[i] = docxNormalizeCompareKey(docxBlockCompareSig(b), cmpOpt)
		}
		tSigs := make([]string, len(theirsBlks))
		for i, b := range theirsBlks {
			tSigs[i] = docxNormalizeCompareKey(docxBlockCompareSig(b), cmpOpt)
		}
		boPairs := docxLCSPairs(bSigs, oSigs)
		btPairs := docxLCSPairs(bSigs, tSigs)
		bToO := make(map[int]int, len(boPairs))
		for _, pr := range boPairs {
			bToO[pr[0]] = pr[1]
		}
		bToT := make(map[int]int, len(btPairs))
		for _, pr := range btPairs {
			bToT[pr[0]] = pr[1]
		}
		type syncPt struct {
			bIdx int
			oIdx int
			tIdx int
		}
		var anchors []syncPt
		for bi := 0; bi < len(baseBlks); bi++ {
			oi, okO := bToO[bi]
			ti, okT := bToT[bi]
			if okO && okT {
				anchors = append(anchors, syncPt{bIdx: bi, oIdx: oi, tIdx: ti})
			}
		}
		var res []WordBlock
		emitHunk := func(b0, b1, o0, o1, t0, t1 int) {
			if b0 == b1 && o0 == o1 && t0 == t1 {
				return
			}
			bs := baseBlks[b0:b1]
			os := oursBlks[o0:o1]
			ts := theirsBlks[t0:t1]
			oSame := sameSigs(bSigs[b0:b1], oSigs[o0:o1])
			tSame := sameSigs(bSigs[b0:b1], tSigs[t0:t1])
			if oSame && tSame {
				for _, blk := range bs {
					res = append(res, blk.Clone())
				}
				return
			}
			if !oSame && tSame {
				res = append(res, docxDiffBlocksWithOptions(bs, os, oursAuthor, oursDate, &nextID, cmpOpt)...)
				return
			}
			if oSame && !tSame {
				res = append(res, docxDiffBlocksWithOptions(bs, ts, theirsAuthor, theirsDate, &nextID, cmpOpt)...)
				return
			}
			if sameSigs(oSigs[o0:o1], tSigs[t0:t1]) {
				res = append(res, docxDiffBlocksWithOptions(bs, os, oursAuthor, oursDate, &nextID, cmpOpt)...)
				return
			}
			for _, blk := range bs {
				db := blk.Clone()
				docxMarkBlockRevision(&db, "del", oursAuthor, oursDate, &nextID)
				res = append(res, db)
			}
			for _, blk := range os {
				ob := blk.Clone()
				docxMarkBlockRevision(&ob, "ins", oursAuthor, oursDate, &nextID)
				res = append(res, ob)
			}
			for _, blk := range ts {
				tb := blk.Clone()
				docxMarkBlockRevision(&tb, "ins", theirsAuthor, theirsDate, &nextID)
				res = append(res, tb)
			}
		}
		bCur, oCur, tCur := 0, 0, 0
		for _, an := range anchors {
			emitHunk(bCur, an.bIdx, oCur, an.oIdx, tCur, an.tIdx)
			if cmpOpt.CompareFormatting {
				bSingle := baseBlks[an.bIdx : an.bIdx+1]
				oSingle := oursBlks[an.oIdx : an.oIdx+1]
				tSingle := theirsBlks[an.tIdx : an.tIdx+1]
				oFmtDiff := docxBlockFormatChanged(bSingle[0], oSingle[0])
				tFmtDiff := docxBlockFormatChanged(bSingle[0], tSingle[0])
				if oFmtDiff && !tFmtDiff {
					res = append(res, docxDiffBlocksWithOptions(bSingle, oSingle, oursAuthor, oursDate, &nextID, cmpOpt)...)
				} else if !oFmtDiff && tFmtDiff {
					res = append(res, docxDiffBlocksWithOptions(bSingle, tSingle, theirsAuthor, theirsDate, &nextID, cmpOpt)...)
				} else if oFmtDiff && tFmtDiff {
					if !docxBlockFormatChanged(oSingle[0], tSingle[0]) {
						res = append(res, docxDiffBlocksWithOptions(bSingle, oSingle, oursAuthor, oursDate, &nextID, cmpOpt)...)
					} else {
						res = append(res, docxCombineFormattedBlock(bSingle[0], oSingle[0], tSingle[0], oursAuthor, oursDate, theirsAuthor, theirsDate, &nextID, cmpOpt))
					}
				} else {
					res = append(res, baseBlks[an.bIdx].Clone())
				}
			} else {
				res = append(res, baseBlks[an.bIdx].Clone())
			}
			bCur = an.bIdx + 1
			oCur = an.oIdx + 1
			tCur = an.tIdx + 1
		}
		emitHunk(bCur, len(baseBlks), oCur, len(oursBlks), tCur, len(theirsBlks))
		return res
	}
	combineHeaderFooter := func(hb, ho, ht *WordHeaderFooter) *WordHeaderFooter {
		if hb == nil && ho == nil && ht == nil {
			return nil
		}
		var bBlks, oBlks, tBlks []WordBlock
		if hb != nil {
			bBlks = hb.Blocks
		}
		if ho != nil {
			oBlks = ho.Blocks
		}
		if ht != nil {
			tBlks = ht.Blocks
		}
		blks := combineBlockSlices(bBlks, oBlks, tBlks)
		if len(blks) == 0 && hb == nil && ho == nil && ht == nil {
			return nil
		}
		return &WordHeaderFooter{Blocks: blks}
	}
	maxSec := max(len(base.Sections), max(len(oursWork.Sections), len(theirsWork.Sections)))
	out.Sections = make([]*WordSection, 0, maxSec)
	for si := 0; si < maxSec; si++ {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		var sb, so, st *WordSection
		if si < len(base.Sections) {
			sb = base.Sections[si]
		}
		if si < len(oursWork.Sections) {
			so = oursWork.Sections[si]
		}
		if si < len(theirsWork.Sections) {
			st = theirsWork.Sections[si]
		}
		tpl := sb
		if tpl == nil {
			tpl = so
		}
		if tpl == nil {
			tpl = st
		}
		if tpl == nil {
			continue
		}
		sec := docxCloneSection(tpl)
		var bBlks, oBlks, tBlks []WordBlock
		var bHdr, oHdr, tHdr *WordHeaderFooter
		var bFtr, oFtr, tFtr *WordHeaderFooter
		var bFHdr, oFHdr, tFHdr *WordHeaderFooter
		var bFFtr, oFFtr, tFFtr *WordHeaderFooter
		var bEHdr, oEHdr, tEHdr *WordHeaderFooter
		var bEFtr, oEFtr, tEFtr *WordHeaderFooter
		if sb != nil {
			bBlks = sb.Blocks
			bHdr, bFtr, bFHdr, bFFtr, bEHdr, bEFtr = sb.Header, sb.Footer, sb.FirstHeader, sb.FirstFooter, sb.EvenHeader, sb.EvenFooter
		}
		if so != nil {
			oBlks = so.Blocks
			oHdr, oFtr, oFHdr, oFFtr, oEHdr, oEFtr = so.Header, so.Footer, so.FirstHeader, so.FirstFooter, so.EvenHeader, so.EvenFooter
		}
		if st != nil {
			tBlks = st.Blocks
			tHdr, tFtr, tFHdr, tFFtr, tEHdr, tEFtr = st.Header, st.Footer, st.FirstHeader, st.FirstFooter, st.EvenHeader, st.EvenFooter
		}
		sec.Blocks = combineBlockSlices(bBlks, oBlks, tBlks)
		sec.Header = combineHeaderFooter(bHdr, oHdr, tHdr)
		sec.Footer = combineHeaderFooter(bFtr, oFtr, tFtr)
		sec.FirstHeader = combineHeaderFooter(bFHdr, oFHdr, tFHdr)
		sec.FirstFooter = combineHeaderFooter(bFFtr, oFFtr, tFFtr)
		sec.EvenHeader = combineHeaderFooter(bEHdr, oEHdr, tEHdr)
		sec.EvenFooter = combineHeaderFooter(bEFtr, oEFtr, tEFtr)
		if sec.FirstHeader != nil || sec.FirstFooter != nil {
			sec.DifferentFirst = true
		}
		if sec.EvenHeader != nil || sec.EvenFooter != nil {
			sec.DifferentOddEven = true
		}
		out.Sections = append(out.Sections, sec)
	}
	combineNotes := func(bNotes, oNotes, tNotes []WordNote) []WordNote {
		byB := make(map[int]WordNote, len(bNotes))
		byO := make(map[int]WordNote, len(oNotes))
		byT := make(map[int]WordNote, len(tNotes))
		var ids []int
		seen := make(map[int]bool)
		addID := func(id int) {
			if !seen[id] {
				seen[id] = true
				ids = append(ids, id)
			}
		}
		for _, n := range bNotes {
			byB[n.ID] = n
			addID(n.ID)
		}
		for _, n := range oNotes {
			byO[n.ID] = n
			addID(n.ID)
		}
		for _, n := range tNotes {
			byT[n.ID] = n
			addID(n.ID)
		}
		outNotes := make([]WordNote, 0, len(ids))
		for _, id := range ids {
			nb, okB := byB[id]
			no, okO := byO[id]
			nt, okT := byT[id]
			typ := nb.Type
			if typ == "" && okO {
				typ = no.Type
			}
			if typ == "" && okT {
				typ = nt.Type
			}
			var bBlks, oBlks, tBlks []WordBlock
			if okB {
				bBlks = nb.Blocks
			}
			if okO {
				oBlks = no.Blocks
			}
			if okT {
				tBlks = nt.Blocks
			}
			outNotes = append(outNotes, WordNote{ID: id, Type: typ, Blocks: combineBlockSlices(bBlks, oBlks, tBlks)})
		}
		return outNotes
	}
	if len(base.Footnotes) > 0 || len(ours.Footnotes) > 0 || len(theirs.Footnotes) > 0 {
		out.Footnotes = combineNotes(base.Footnotes, ours.Footnotes, theirs.Footnotes)
	}
	if len(base.Endnotes) > 0 || len(ours.Endnotes) > 0 || len(theirs.Endnotes) > 0 {
		out.Endnotes = combineNotes(base.Endnotes, ours.Endnotes, theirs.Endnotes)
	}
	if len(base.Comments) > 0 || len(ours.Comments) > 0 || len(theirs.Comments) > 0 {
		byB := make(map[int]WordComment, len(base.Comments))
		byO := make(map[int]WordComment, len(ours.Comments))
		byT := make(map[int]WordComment, len(theirs.Comments))
		var ids []int
		seen := make(map[int]bool)
		addID := func(id int) {
			if !seen[id] {
				seen[id] = true
				ids = append(ids, id)
			}
		}
		for _, c := range base.Comments {
			byB[c.ID] = c
			addID(c.ID)
		}
		for _, c := range ours.Comments {
			byO[c.ID] = c
			addID(c.ID)
		}
		for _, c := range theirs.Comments {
			byT[c.ID] = c
			addID(c.ID)
		}
		outCmts := make([]WordComment, 0, len(ids))
		for _, id := range ids {
			cb, okB := byB[id]
			co, okO := byO[id]
			ct, okT := byT[id]
			var tpl WordComment
			switch {
			case okB:
				tpl = docxCloneComment(cb)
			case okO:
				tpl = docxCloneComment(co)
			default:
				tpl = docxCloneComment(ct)
			}
			var bBlks, oBlks, tBlks []WordBlock
			if okB {
				bBlks = cb.Blocks
			}
			if okO {
				oBlks = co.Blocks
			}
			if okT {
				tBlks = ct.Blocks
			}
			tpl.Blocks = combineBlockSlices(bBlks, oBlks, tBlks)
			outCmts = append(outCmts, tpl)
		}
		out.Comments = outCmts
	}
	docxMergeReferencedAuxForCompare(out, oursWork)
	docxMergeReferencedAuxForCompare(out, theirsWork)
	out.SDTs = docxCollectAllSDTs(out)
	return out, nil
}

// docxMergeParaNonConflictProps 将theirs相对base修改但ours未修改的段落级格式属性融合到dst中
// 入参: dst 目标段落指针, baseP 基准段落, oursP 我方段落, theirsP 对方段落
func docxMergeParaNonConflictProps(dst, baseP, oursP, theirsP *WordParagraph) {
	if dst == nil || baseP == nil || oursP == nil || theirsP == nil {
		return
	}
	if oursP.StyleID == baseP.StyleID && theirsP.StyleID != baseP.StyleID {
		dst.StyleID = theirsP.StyleID
	}
	if oursP.Align == baseP.Align && theirsP.Align != baseP.Align {
		dst.Align = theirsP.Align
		dst.ExplicitAlign = theirsP.ExplicitAlign || theirsP.Align != ""
	}
	if math.Abs(oursP.SpaceBefore-baseP.SpaceBefore) <= 0.01 && math.Abs(theirsP.SpaceBefore-baseP.SpaceBefore) > 0.01 {
		dst.SpaceBefore = theirsP.SpaceBefore
		dst.ExplicitSpaceBefore = theirsP.ExplicitSpaceBefore
	}
	if math.Abs(oursP.SpaceAfter-baseP.SpaceAfter) <= 0.01 && math.Abs(theirsP.SpaceAfter-baseP.SpaceAfter) > 0.01 {
		dst.SpaceAfter = theirsP.SpaceAfter
		dst.ExplicitSpaceAfter = theirsP.ExplicitSpaceAfter
	}
	if (math.Abs(oursP.LineSpacing-baseP.LineSpacing) <= 0.01 && oursP.LineRule == baseP.LineRule) && (math.Abs(theirsP.LineSpacing-baseP.LineSpacing) > 0.01 || theirsP.LineRule != baseP.LineRule) {
		dst.LineSpacing = theirsP.LineSpacing
		dst.LineRule = theirsP.LineRule
	}
	if math.Abs(oursP.IndentLeft-baseP.IndentLeft) <= 0.01 && math.Abs(theirsP.IndentLeft-baseP.IndentLeft) > 0.01 {
		dst.IndentLeft = theirsP.IndentLeft
		dst.ExplicitIndentLeft = theirsP.ExplicitIndentLeft
	}
	if math.Abs(oursP.IndentRight-baseP.IndentRight) <= 0.01 && math.Abs(theirsP.IndentRight-baseP.IndentRight) > 0.01 {
		dst.IndentRight = theirsP.IndentRight
		dst.ExplicitIndentRight = theirsP.ExplicitIndentRight
	}
	if math.Abs(oursP.FirstLine-baseP.FirstLine) <= 0.01 && math.Abs(theirsP.FirstLine-baseP.FirstLine) > 0.01 {
		dst.FirstLine = theirsP.FirstLine
		dst.ExplicitFirstLine = theirsP.ExplicitFirstLine
	}
	if oursP.KeepNext == baseP.KeepNext && theirsP.KeepNext != baseP.KeepNext {
		dst.KeepNext = theirsP.KeepNext
	}
	if oursP.KeepLines == baseP.KeepLines && theirsP.KeepLines != baseP.KeepLines {
		dst.KeepLines = theirsP.KeepLines
	}
	if oursP.PageBreakBefore == baseP.PageBreakBefore && theirsP.PageBreakBefore != baseP.PageBreakBefore {
		dst.PageBreakBefore = theirsP.PageBreakBefore
	}
	if oursP.ListID == baseP.ListID && theirsP.ListID != baseP.ListID {
		dst.ListID = theirsP.ListID
	}
	if oursP.ListLevel == baseP.ListLevel && theirsP.ListLevel != baseP.ListLevel {
		dst.ListLevel = theirsP.ListLevel
	}
	if oursP.RTL == baseP.RTL && theirsP.RTL != baseP.RTL {
		dst.RTL = theirsP.RTL
	}
	if oursP.OutlineLevel == baseP.OutlineLevel && theirsP.OutlineLevel != baseP.OutlineLevel {
		dst.OutlineLevel = theirsP.OutlineLevel
		dst.ExplicitOutlineLevel = theirsP.ExplicitOutlineLevel
	}
	if oursP.ContextualSpacing == baseP.ContextualSpacing && theirsP.ContextualSpacing != baseP.ContextualSpacing {
		dst.ContextualSpacing = theirsP.ContextualSpacing
		dst.ExplicitContextualSpacing = theirsP.ExplicitContextualSpacing || theirsP.ContextualSpacing
	}
	if docxColorPtrEqual(oursP.Shading, baseP.Shading) && !docxColorPtrEqual(theirsP.Shading, baseP.Shading) {
		dst.Shading = cloneColorPtr(theirsP.Shading)
	}
	if docxPaintPtrEqual(oursP.ShadingPaint, baseP.ShadingPaint) && !docxPaintPtrEqual(theirsP.ShadingPaint, baseP.ShadingPaint) {
		dst.ShadingPaint = cloneScenePaintPtr(theirsP.ShadingPaint)
	}
	for i := 0; i < 4; i++ {
		if oursP.ExplicitBorders[i] == baseP.ExplicitBorders[i] && oursP.BorderStyles[i] == baseP.BorderStyles[i] && docxStrokePtrEqual(oursP.Borders[i], baseP.Borders[i]) {
			if theirsP.ExplicitBorders[i] != baseP.ExplicitBorders[i] || theirsP.BorderStyles[i] != baseP.BorderStyles[i] || !docxStrokePtrEqual(theirsP.Borders[i], baseP.Borders[i]) {
				dst.Borders[i] = cloneSceneStrokePtr(theirsP.Borders[i])
				dst.BorderStyles[i] = theirsP.BorderStyles[i]
				dst.ExplicitBorders[i] = theirsP.ExplicitBorders[i]
			}
		}
	}
	tabStopsEq := func(a, b []WordTabStop) bool {
		if len(a) != len(b) {
			return false
		}
		for i := range a {
			if math.Abs(a[i].Pos-b[i].Pos) > 0.01 || a[i].Align != b[i].Align || a[i].Leader != b[i].Leader {
				return false
			}
		}
		return true
	}
	if tabStopsEq(oursP.TabStops, baseP.TabStops) && !tabStopsEq(theirsP.TabStops, baseP.TabStops) {
		if len(theirsP.TabStops) == 0 {
			dst.TabStops = nil
		} else {
			dst.TabStops = append([]WordTabStop(nil), theirsP.TabStops...)
		}
	}
}

// docxMergeRunNonConflictProps 将theirs相对base修改但ours未修改的字符级格式属性融合到dst中
// 入参: dst 目标Run指针, baseR 基准Run, oursR 我方Run, theirsR 对方Run
func docxMergeRunNonConflictProps(dst *WordRun, baseR, oursR, theirsR WordRun) {
	if dst == nil {
		return
	}
	if oursR.StyleID == baseR.StyleID && theirsR.StyleID != baseR.StyleID {
		dst.StyleID = theirsR.StyleID
	}
	if oursR.FontFamily == baseR.FontFamily && theirsR.FontFamily != baseR.FontFamily {
		dst.FontFamily = theirsR.FontFamily
	}
	if oursR.FontASCII == baseR.FontASCII && theirsR.FontASCII != baseR.FontASCII {
		dst.FontASCII = theirsR.FontASCII
	}
	if oursR.FontHighANSI == baseR.FontHighANSI && theirsR.FontHighANSI != baseR.FontHighANSI {
		dst.FontHighANSI = theirsR.FontHighANSI
	}
	if oursR.FontEastAsia == baseR.FontEastAsia && theirsR.FontEastAsia != baseR.FontEastAsia {
		dst.FontEastAsia = theirsR.FontEastAsia
	}
	if oursR.FontCS == baseR.FontCS && theirsR.FontCS != baseR.FontCS {
		dst.FontCS = theirsR.FontCS
	}
	if oursR.Lang == baseR.Lang && theirsR.Lang != baseR.Lang {
		dst.Lang = theirsR.Lang
	}
	if oursR.EmphasisMark == baseR.EmphasisMark && theirsR.EmphasisMark != baseR.EmphasisMark {
		dst.EmphasisMark = theirsR.EmphasisMark
	}
	if math.Abs(oursR.FontSize-baseR.FontSize) <= 0.01 && math.Abs(theirsR.FontSize-baseR.FontSize) > 0.01 {
		dst.FontSize = theirsR.FontSize
	}
	if math.Abs(oursR.FontSizeCS-baseR.FontSizeCS) <= 0.01 && math.Abs(theirsR.FontSizeCS-baseR.FontSizeCS) > 0.01 {
		dst.FontSizeCS = theirsR.FontSizeCS
	}
	if math.Abs(oursR.CharSpacing-baseR.CharSpacing) <= 0.01 && math.Abs(theirsR.CharSpacing-baseR.CharSpacing) > 0.01 {
		dst.CharSpacing = theirsR.CharSpacing
	}
	if math.Abs(oursR.CharScaleX-baseR.CharScaleX) <= 0.01 && math.Abs(theirsR.CharScaleX-baseR.CharScaleX) > 0.01 {
		dst.CharScaleX = theirsR.CharScaleX
	}
	if math.Abs(oursR.Position-baseR.Position) <= 0.01 && math.Abs(theirsR.Position-baseR.Position) > 0.01 {
		dst.Position = theirsR.Position
	}
	if oursR.Bold == baseR.Bold && theirsR.Bold != baseR.Bold {
		dst.Bold = theirsR.Bold
		dst.ExplicitBold = theirsR.ExplicitBold || theirsR.Bold
	}
	if oursR.BoldCS == baseR.BoldCS && theirsR.BoldCS != baseR.BoldCS {
		dst.BoldCS = theirsR.BoldCS
		dst.ExplicitBoldCS = theirsR.ExplicitBoldCS || theirsR.BoldCS
	}
	if oursR.Italic == baseR.Italic && theirsR.Italic != baseR.Italic {
		dst.Italic = theirsR.Italic
		dst.ExplicitItalic = theirsR.ExplicitItalic || theirsR.Italic
	}
	if oursR.ItalicCS == baseR.ItalicCS && theirsR.ItalicCS != baseR.ItalicCS {
		dst.ItalicCS = theirsR.ItalicCS
		dst.ExplicitItalicCS = theirsR.ExplicitItalicCS || theirsR.ItalicCS
	}
	if oursR.Underline == baseR.Underline && oursR.UnderlineStyle == baseR.UnderlineStyle && (theirsR.Underline != baseR.Underline || theirsR.UnderlineStyle != baseR.UnderlineStyle) {
		dst.Underline = theirsR.Underline
		dst.UnderlineStyle = theirsR.UnderlineStyle
		dst.ExplicitUnderline = theirsR.ExplicitUnderline || theirsR.Underline
	}
	if oursR.Strikeout == baseR.Strikeout && theirsR.Strikeout != baseR.Strikeout {
		dst.Strikeout = theirsR.Strikeout
		dst.ExplicitStrikeout = theirsR.ExplicitStrikeout || theirsR.Strikeout
	}
	if oursR.DoubleStrike == baseR.DoubleStrike && theirsR.DoubleStrike != baseR.DoubleStrike {
		dst.DoubleStrike = theirsR.DoubleStrike
		dst.ExplicitDoubleStrike = theirsR.ExplicitDoubleStrike || theirsR.DoubleStrike
	}
	if oursR.Caps == baseR.Caps && theirsR.Caps != baseR.Caps {
		dst.Caps = theirsR.Caps
		dst.ExplicitCaps = theirsR.ExplicitCaps || theirsR.Caps
	}
	if oursR.SmallCaps == baseR.SmallCaps && theirsR.SmallCaps != baseR.SmallCaps {
		dst.SmallCaps = theirsR.SmallCaps
		dst.ExplicitSmallCaps = theirsR.ExplicitSmallCaps || theirsR.SmallCaps
	}
	if oursR.Hidden == baseR.Hidden && theirsR.Hidden != baseR.Hidden {
		dst.Hidden = theirsR.Hidden
		dst.ExplicitHidden = theirsR.ExplicitHidden || theirsR.Hidden
	}
	if oursR.WebHidden == baseR.WebHidden && theirsR.WebHidden != baseR.WebHidden {
		dst.WebHidden = theirsR.WebHidden
		dst.ExplicitWebHidden = theirsR.ExplicitWebHidden || theirsR.WebHidden
	}
	if oursR.Shadow == baseR.Shadow && theirsR.Shadow != baseR.Shadow {
		dst.Shadow = theirsR.Shadow
	}
	if oursR.Outline == baseR.Outline && theirsR.Outline != baseR.Outline {
		dst.Outline = theirsR.Outline
	}
	if oursR.Emboss == baseR.Emboss && theirsR.Emboss != baseR.Emboss {
		dst.Emboss = theirsR.Emboss
		dst.ExplicitEmboss = theirsR.ExplicitEmboss || theirsR.Emboss
	}
	if oursR.Imprint == baseR.Imprint && theirsR.Imprint != baseR.Imprint {
		dst.Imprint = theirsR.Imprint
		dst.ExplicitImprint = theirsR.ExplicitImprint || theirsR.Imprint
	}
	if oursR.RTL == baseR.RTL && theirsR.RTL != baseR.RTL {
		dst.RTL = theirsR.RTL
	}
	if oursR.Superscript == baseR.Superscript && theirsR.Superscript != baseR.Superscript {
		dst.Superscript = theirsR.Superscript
	}
	if oursR.Subscript == baseR.Subscript && theirsR.Subscript != baseR.Subscript {
		dst.Subscript = theirsR.Subscript
	}
	if oursR.Color == baseR.Color && oursR.ColorAuto == baseR.ColorAuto && (theirsR.Color != baseR.Color || theirsR.ColorAuto != baseR.ColorAuto) {
		dst.Color = theirsR.Color
		dst.ColorAuto = theirsR.ColorAuto
	}
	if docxColorPtrEqual(oursR.Highlight, baseR.Highlight) && !docxColorPtrEqual(theirsR.Highlight, baseR.Highlight) {
		dst.Highlight = cloneColorPtr(theirsR.Highlight)
	}
	if docxColorPtrEqual(oursR.Shading, baseR.Shading) && !docxColorPtrEqual(theirsR.Shading, baseR.Shading) {
		dst.Shading = cloneColorPtr(theirsR.Shading)
	}
	if docxColorPtrEqual(oursR.UnderlineColor, baseR.UnderlineColor) && !docxColorPtrEqual(theirsR.UnderlineColor, baseR.UnderlineColor) {
		dst.UnderlineColor = cloneColorPtr(theirsR.UnderlineColor)
	}
	if docxPaintPtrEqual(oursR.ShadingPaint, baseR.ShadingPaint) && !docxPaintPtrEqual(theirsR.ShadingPaint, baseR.ShadingPaint) {
		dst.ShadingPaint = cloneScenePaintPtr(theirsR.ShadingPaint)
	}
	if docxStrokePtrEqual(oursR.Border, baseR.Border) && !docxStrokePtrEqual(theirsR.Border, baseR.Border) {
		dst.Border = cloneSceneStrokePtr(theirsR.Border)
	}
}

// docxCombineFormattedParagraph 对同签名但双侧修改格式的段落执行三方格式融合并保留双侧修订差异
// 入参: bP 基准段落, oP 我方段落, tP 对方段落, oursAuthor 我方作者, oursDate 我方日期, theirsAuthor 对方作者, theirsDate 对方日期, nextID 自增修订ID指针, opt 比对选项
// 返回: *WordParagraph 保留双侧格式修订的合并段落
func docxCombineFormattedParagraph(bP, oP, tP *WordParagraph, oursAuthor, oursDate, theirsAuthor, theirsDate string, nextID *int, opt WordCompareOptions) *WordParagraph {
	res := docxCloneParagraph(oP)
	oParaDiff := !docxParaFormatEqual(bP, oP)
	tParaDiff := !docxParaFormatEqual(bP, tP)
	if oParaDiff && !tParaDiff {
		id := *nextID
		*nextID++
		prev := docxCloneParagraph(bP)
		prev.Runs = nil
		prev.Revision = nil
		res.Revision = &WordRevision{Type: "pPrChange", ID: id, Author: oursAuthor, Date: oursDate, PrevParagraph: prev}
	} else if !oParaDiff && tParaDiff {
		docxMergeParaNonConflictProps(res, bP, oP, tP)
		id := *nextID
		*nextID++
		prev := docxCloneParagraph(bP)
		prev.Runs = nil
		prev.Revision = nil
		res.Revision = &WordRevision{Type: "pPrChange", ID: id, Author: theirsAuthor, Date: theirsDate, PrevParagraph: prev}
	} else if oParaDiff && tParaDiff {
		docxMergeParaNonConflictProps(res, bP, oP, tP)
		id := *nextID
		*nextID++
		prev := docxCloneParagraph(tP)
		if docxParaFormatEqual(oP, tP) {
			prev = docxCloneParagraph(bP)
			prev.Runs = nil
			prev.Revision = nil
			res.Revision = &WordRevision{Type: "pPrChange", ID: id, Author: oursAuthor, Date: oursDate, PrevParagraph: prev}
		} else {
			prev.Runs = nil
			prev.Revision = nil
			res.Revision = &WordRevision{Type: "pPrChange", ID: id, Author: theirsAuthor, Date: theirsDate, PrevParagraph: prev}
		}
	}
	charOpt := opt
	charOpt.Granularity = "char"
	bKeys, bUnits := docxTokenizeRunsByGranularity(bP.Runs, charOpt)
	oKeys, oUnits := docxTokenizeRunsByGranularity(oP.Runs, charOpt)
	tKeys, tUnits := docxTokenizeRunsByGranularity(tP.Runs, charOpt)
	boPairs := docxLCSPairs(bKeys, oKeys)
	btPairs := docxLCSPairs(bKeys, tKeys)
	bToT := make(map[int]int, len(btPairs))
	for _, pr := range btPairs {
		bToT[pr[0]] = pr[1]
	}
	oToB := make(map[int]int, len(boPairs))
	for _, pr := range boPairs {
		oToB[pr[1]] = pr[0]
	}
	mergedRuns := make([]WordRun, 0, len(oUnits))
	var lastRev *WordRevision
	var lastPrev *WordRun
	allocFmtRev := func(author, date string, prev WordRun) *WordRevision {
		prev.Revision = nil
		prev.FormatRevision = nil
		if lastRev != nil && lastRev.Author == author && lastRev.Date == date && lastPrev != nil && docxRunFormatEqual(*lastPrev, prev) {
			return &WordRevision{Type: "rPrChange", ID: lastRev.ID, Author: author, Date: date, PrevRun: &prev}
		}
		id := *nextID
		*nextID++
		rv := &WordRevision{Type: "rPrChange", ID: id, Author: author, Date: date, PrevRun: &prev}
		lastRev = rv
		cpPrev := prev
		lastPrev = &cpPrev
		return rv
	}
	for oi, oU := range oUnits {
		cur := docxCloneRun(oU)
		bi, okB := oToB[oi]
		if !okB {
			mergedRuns = append(mergedRuns, cur)
			lastRev = nil
			lastPrev = nil
			continue
		}
		bU := bUnits[bi]
		ti, okT := bToT[bi]
		if !okT {
			if bU.SDT != nil && oU.SDT != nil && !docxSDTFormatEqual(bU.SDT, oU.SDT) {
				cur.SDT = docxCombineFormattedSDT(bU.SDT, oU.SDT, bU.SDT, oursAuthor, oursDate, theirsAuthor, theirsDate, nextID, opt)
			}
			if !docxRunFormatEqual(bU, oU) {
				cur.FormatRevision = allocFmtRev(oursAuthor, oursDate, docxCloneRun(bU))
			} else {
				lastRev = nil
				lastPrev = nil
			}
			mergedRuns = append(mergedRuns, cur)
			continue
		}
		tU := tUnits[ti]
		if bU.SDT != nil && oU.SDT != nil && tU.SDT != nil {
			cur.SDT = docxCombineFormattedSDT(bU.SDT, oU.SDT, tU.SDT, oursAuthor, oursDate, theirsAuthor, theirsDate, nextID, opt)
		}
		oDiff := !docxRunFormatEqual(bU, oU)
		tDiff := !docxRunFormatEqual(bU, tU)
		if oDiff && !tDiff {
			cur.FormatRevision = allocFmtRev(oursAuthor, oursDate, docxCloneRun(bU))
		} else if !oDiff && tDiff {
			docxMergeRunNonConflictProps(&cur, bU, oU, tU)
			cur.FormatRevision = allocFmtRev(theirsAuthor, theirsDate, docxCloneRun(bU))
		} else if oDiff && tDiff {
			if docxRunFormatEqual(oU, tU) {
				cur.FormatRevision = allocFmtRev(oursAuthor, oursDate, docxCloneRun(bU))
			} else {
				docxMergeRunNonConflictProps(&cur, bU, oU, tU)
				cur.FormatRevision = allocFmtRev(theirsAuthor, theirsDate, docxCloneRun(tU))
			}
		} else {
			lastRev = nil
			lastPrev = nil
		}
		mergedRuns = append(mergedRuns, cur)
	}
	res.Runs = docxMergeConsecutiveDiffRuns(mergedRuns)
	for _, cid := range bP.CommentIDs {
		res.CommentIDs = docxAppendUniqueInt(res.CommentIDs, cid)
	}
	for _, cid := range oP.CommentIDs {
		res.CommentIDs = docxAppendUniqueInt(res.CommentIDs, cid)
	}
	for _, cid := range tP.CommentIDs {
		res.CommentIDs = docxAppendUniqueInt(res.CommentIDs, cid)
	}
	for _, bm := range tP.Bookmarks {
		if !docxStringSliceContains(res.Bookmarks, bm) {
			res.Bookmarks = append(res.Bookmarks, bm)
		}
	}
	return res
}

// docxCombineFormattedTable 对同签名但双侧修改格式的表格执行表级、列宽、行级与单元格级三方格式合并并保留双侧修订差异
// 入参: bT 基准表格, oT 我方表格, tT 对方表格, oursAuthor 我方作者, oursDate 我方日期, theirsAuthor 对方作者, theirsDate 对方日期, nextID 自增修订ID指针, opt 比对选项
// 返回: *WordTable 保留双侧格式修订的合并表格
func docxCombineFormattedTable(bT, oT, tT *WordTable, oursAuthor, oursDate, theirsAuthor, theirsDate string, nextID *int, opt WordCompareOptions) *WordTable {
	res := docxCloneTable(oT)
	oTblDiff := !docxTablePropsEqual(bT, oT)
	tTblDiff := !docxTablePropsEqual(bT, tT)
	if oTblDiff && !tTblDiff {
		id := *nextID
		*nextID++
		prev := docxCloneTable(bT)
		prev.Rows = nil
		prev.Revision = nil
		res.Revision = &WordRevision{Type: "tblPrChange", ID: id, Author: oursAuthor, Date: oursDate, PrevTable: prev}
	} else if !oTblDiff && tTblDiff {
		res = docxCloneTable(tT)
		res.Rows = docxCloneTable(oT).Rows
		res.ColWidths = append([]float64(nil), oT.ColWidths...)
		id := *nextID
		*nextID++
		prev := docxCloneTable(bT)
		prev.Rows = nil
		prev.Revision = nil
		res.Revision = &WordRevision{Type: "tblPrChange", ID: id, Author: theirsAuthor, Date: theirsDate, PrevTable: prev}
	} else if oTblDiff && tTblDiff {
		if oT.StyleID == bT.StyleID && tT.StyleID != bT.StyleID {
			res.StyleID = tT.StyleID
		}
		if oT.Align == bT.Align && tT.Align != bT.Align {
			res.Align = tT.Align
		}
		if docxColorPtrEqual(oT.Shading, bT.Shading) && !docxColorPtrEqual(tT.Shading, bT.Shading) {
			res.Shading = cloneColorPtr(tT.Shading)
		}
		if docxPaintPtrEqual(oT.ShadingPaint, bT.ShadingPaint) && !docxPaintPtrEqual(tT.ShadingPaint, bT.ShadingPaint) {
			res.ShadingPaint = cloneScenePaintPtr(tT.ShadingPaint)
		}
		for i := 0; i < 6; i++ {
			if oT.ExplicitBorders[i] == bT.ExplicitBorders[i] && oT.BorderStyles[i] == bT.BorderStyles[i] && docxStrokePtrEqual(oT.Borders[i], bT.Borders[i]) {
				if tT.ExplicitBorders[i] != bT.ExplicitBorders[i] || tT.BorderStyles[i] != bT.BorderStyles[i] || !docxStrokePtrEqual(tT.Borders[i], bT.Borders[i]) {
					res.Borders[i] = cloneSceneStrokePtr(tT.Borders[i])
					res.BorderStyles[i] = tT.BorderStyles[i]
					res.ExplicitBorders[i] = tT.ExplicitBorders[i]
				}
			}
		}
		id := *nextID
		*nextID++
		if docxTablePropsEqual(oT, tT) {
			prev := docxCloneTable(bT)
			prev.Rows = nil
			prev.Revision = nil
			res.Revision = &WordRevision{Type: "tblPrChange", ID: id, Author: oursAuthor, Date: oursDate, PrevTable: prev}
		} else {
			prev := docxCloneTable(tT)
			prev.Rows = nil
			prev.Revision = nil
			res.Revision = &WordRevision{Type: "tblPrChange", ID: id, Author: theirsAuthor, Date: theirsDate, PrevTable: prev}
		}
	}
	oGridDiff := !docxFloatSliceEqual(bT.ColWidths, oT.ColWidths)
	tGridDiff := !docxFloatSliceEqual(bT.ColWidths, tT.ColWidths)
	if oGridDiff && !tGridDiff && len(bT.ColWidths) > 0 {
		id := *nextID
		*nextID++
		res.GridRevision = &WordRevision{Type: "tblGridChange", ID: id, Author: oursAuthor, Date: oursDate, PrevGridCols: append([]float64(nil), bT.ColWidths...)}
	} else if !oGridDiff && tGridDiff && len(bT.ColWidths) > 0 {
		res.ColWidths = append([]float64(nil), tT.ColWidths...)
		id := *nextID
		*nextID++
		res.GridRevision = &WordRevision{Type: "tblGridChange", ID: id, Author: theirsAuthor, Date: theirsDate, PrevGridCols: append([]float64(nil), bT.ColWidths...)}
	} else if oGridDiff && tGridDiff {
		id := *nextID
		*nextID++
		if docxFloatSliceEqual(oT.ColWidths, tT.ColWidths) {
			res.GridRevision = &WordRevision{Type: "tblGridChange", ID: id, Author: oursAuthor, Date: oursDate, PrevGridCols: append([]float64(nil), bT.ColWidths...)}
		} else {
			res.GridRevision = &WordRevision{Type: "tblGridChange", ID: id, Author: theirsAuthor, Date: theirsDate, PrevGridCols: append([]float64(nil), tT.ColWidths...)}
		}
	}
	minRows := min(len(bT.Rows), min(len(oT.Rows), len(tT.Rows)))
	for ri := 0; ri < minRows; ri++ {
		bR, oR, tR := bT.Rows[ri], oT.Rows[ri], tT.Rows[ri]
		row := &res.Rows[ri]
		oRowDiff := !docxTableRowPropsEqual(bR, oR)
		tRowDiff := !docxTableRowPropsEqual(bR, tR)
		if oRowDiff && !tRowDiff {
			id := *nextID
			*nextID++
			prev := *docxCloneTableRow(&bR)
			prev.Cells = nil
			prev.Revision = nil
			row.Revision = &WordRevision{Type: "trPrChange", ID: id, Author: oursAuthor, Date: oursDate, PrevRow: &prev}
		} else if !oRowDiff && tRowDiff {
			row.Height = tR.Height
			row.ExactHeight = tR.ExactHeight
			row.CantSplit = tR.CantSplit
			row.IsHeader = tR.IsHeader
			row.GridBefore = tR.GridBefore
			row.GridAfter = tR.GridAfter
			row.WidthBefore = tR.WidthBefore
			row.WidthAfter = tR.WidthAfter
			row.HasConditionalStyle = tR.HasConditionalStyle
			row.ConditionalStyle = tR.ConditionalStyle
			id := *nextID
			*nextID++
			prev := *docxCloneTableRow(&bR)
			prev.Cells = nil
			prev.Revision = nil
			row.Revision = &WordRevision{Type: "trPrChange", ID: id, Author: theirsAuthor, Date: theirsDate, PrevRow: &prev}
		} else if oRowDiff && tRowDiff {
			if math.Abs(oR.Height-bR.Height) <= 0.01 && math.Abs(tR.Height-bR.Height) > 0.01 {
				row.Height = tR.Height
			}
			if oR.ExactHeight == bR.ExactHeight && tR.ExactHeight != bR.ExactHeight {
				row.ExactHeight = tR.ExactHeight
			}
			if oR.CantSplit == bR.CantSplit && tR.CantSplit != bR.CantSplit {
				row.CantSplit = tR.CantSplit
			}
			if oR.IsHeader == bR.IsHeader && tR.IsHeader != bR.IsHeader {
				row.IsHeader = tR.IsHeader
			}
			if oR.GridBefore == bR.GridBefore && tR.GridBefore != bR.GridBefore {
				row.GridBefore = tR.GridBefore
			}
			if oR.GridAfter == bR.GridAfter && tR.GridAfter != bR.GridAfter {
				row.GridAfter = tR.GridAfter
			}
			if math.Abs(oR.WidthBefore-bR.WidthBefore) <= 0.01 && math.Abs(tR.WidthBefore-bR.WidthBefore) > 0.01 {
				row.WidthBefore = tR.WidthBefore
			}
			if math.Abs(oR.WidthAfter-bR.WidthAfter) <= 0.01 && math.Abs(tR.WidthAfter-bR.WidthAfter) > 0.01 {
				row.WidthAfter = tR.WidthAfter
			}
			if oR.HasConditionalStyle == bR.HasConditionalStyle && oR.ConditionalStyle == bR.ConditionalStyle && (tR.HasConditionalStyle != bR.HasConditionalStyle || tR.ConditionalStyle != bR.ConditionalStyle) {
				row.HasConditionalStyle = tR.HasConditionalStyle
				row.ConditionalStyle = tR.ConditionalStyle
			}
			id := *nextID
			*nextID++
			if docxTableRowPropsEqual(oR, tR) {
				prev := *docxCloneTableRow(&bR)
				prev.Cells = nil
				prev.Revision = nil
				row.Revision = &WordRevision{Type: "trPrChange", ID: id, Author: oursAuthor, Date: oursDate, PrevRow: &prev}
			} else {
				prev := *docxCloneTableRow(&tR)
				prev.Cells = nil
				prev.Revision = nil
				row.Revision = &WordRevision{Type: "trPrChange", ID: id, Author: theirsAuthor, Date: theirsDate, PrevRow: &prev}
			}
		}
		minCells := min(len(bR.Cells), min(len(oR.Cells), len(tR.Cells)))
		for ci := 0; ci < minCells; ci++ {
			bC, oC, tC := bR.Cells[ci], oR.Cells[ci], tR.Cells[ci]
			cell := &row.Cells[ci]
			oCellDiff := !docxTableCellPropsEqual(bC, oC)
			tCellDiff := !docxTableCellPropsEqual(bC, tC)
			if oCellDiff && !tCellDiff {
				id := *nextID
				*nextID++
				prev := docxCloneTableCell(bC)
				prev.Blocks = nil
				prev.Revision = nil
				cell.Revision = &WordRevision{Type: "tcPrChange", ID: id, Author: oursAuthor, Date: oursDate, PrevCell: &prev}
			} else if !oCellDiff && tCellDiff {
				origBlocks := cell.Blocks
				*cell = docxCloneTableCell(tC)
				cell.Blocks = origBlocks
				id := *nextID
				*nextID++
				prev := docxCloneTableCell(bC)
				prev.Blocks = nil
				prev.Revision = nil
				cell.Revision = &WordRevision{Type: "tcPrChange", ID: id, Author: theirsAuthor, Date: theirsDate, PrevCell: &prev}
			} else if oCellDiff && tCellDiff {
				if oC.VerticalAlign == bC.VerticalAlign && tC.VerticalAlign != bC.VerticalAlign {
					cell.VerticalAlign = tC.VerticalAlign
				}
				if docxColorPtrEqual(oC.Shading, bC.Shading) && !docxColorPtrEqual(tC.Shading, bC.Shading) {
					cell.Shading = cloneColorPtr(tC.Shading)
				}
				if docxPaintPtrEqual(oC.ShadingPaint, bC.ShadingPaint) && !docxPaintPtrEqual(tC.ShadingPaint, bC.ShadingPaint) {
					cell.ShadingPaint = cloneScenePaintPtr(tC.ShadingPaint)
				}
				for i := 0; i < 4; i++ {
					if oC.ExplicitBorders[i] == bC.ExplicitBorders[i] && oC.BorderStyles[i] == bC.BorderStyles[i] && docxStrokePtrEqual(oC.Borders[i], bC.Borders[i]) {
						if tC.ExplicitBorders[i] != bC.ExplicitBorders[i] || tC.BorderStyles[i] != bC.BorderStyles[i] || !docxStrokePtrEqual(tC.Borders[i], bC.Borders[i]) {
							cell.Borders[i] = cloneSceneStrokePtr(tC.Borders[i])
							cell.BorderStyles[i] = tC.BorderStyles[i]
							cell.ExplicitBorders[i] = tC.ExplicitBorders[i]
						}
					}
					if oC.HasPadding[i] == bC.HasPadding[i] && math.Abs(oC.Padding[i]-bC.Padding[i]) <= 0.01 {
						if tC.HasPadding[i] != bC.HasPadding[i] || math.Abs(tC.Padding[i]-bC.Padding[i]) > 0.01 {
							cell.Padding[i] = tC.Padding[i]
							cell.HasPadding[i] = tC.HasPadding[i]
						}
					}
				}
				id := *nextID
				*nextID++
				if docxTableCellPropsEqual(oC, tC) {
					prev := docxCloneTableCell(bC)
					prev.Blocks = nil
					prev.Revision = nil
					cell.Revision = &WordRevision{Type: "tcPrChange", ID: id, Author: oursAuthor, Date: oursDate, PrevCell: &prev}
				} else {
					prev := docxCloneTableCell(tC)
					prev.Blocks = nil
					prev.Revision = nil
					cell.Revision = &WordRevision{Type: "tcPrChange", ID: id, Author: theirsAuthor, Date: theirsDate, PrevCell: &prev}
				}
			}
			if len(bC.Blocks) == len(oC.Blocks) && len(bC.Blocks) == len(tC.Blocks) {
				mergedCellBlks := make([]WordBlock, 0, len(bC.Blocks))
				for bi := range bC.Blocks {
					obDiff := docxBlockFormatChanged(bC.Blocks[bi], oC.Blocks[bi])
					tbDiff := docxBlockFormatChanged(bC.Blocks[bi], tC.Blocks[bi])
					if obDiff && !tbDiff {
						mergedCellBlks = append(mergedCellBlks, docxDiffBlocksWithOptions(bC.Blocks[bi:bi+1], oC.Blocks[bi:bi+1], oursAuthor, oursDate, nextID, opt)...)
					} else if !obDiff && tbDiff {
						mergedCellBlks = append(mergedCellBlks, docxDiffBlocksWithOptions(bC.Blocks[bi:bi+1], tC.Blocks[bi:bi+1], theirsAuthor, theirsDate, nextID, opt)...)
					} else if obDiff && tbDiff {
						mergedCellBlks = append(mergedCellBlks, docxCombineFormattedBlock(bC.Blocks[bi], oC.Blocks[bi], tC.Blocks[bi], oursAuthor, oursDate, theirsAuthor, theirsDate, nextID, opt))
					} else {
						mergedCellBlks = append(mergedCellBlks, bC.Blocks[bi].Clone())
					}
				}
				cell.Blocks = mergedCellBlks
			}
		}
	}
	docxComputeTableRowSpans(res)
	return res
}

// docxCombineFormattedSDT 对同签名内容控件递归执行属性（含OuterSDT链）及内部Blocks与Runs的三方格式合并
// 入参: bS 基准内容控件, oS 我方内容控件, tS 对方内容控件, oursAuthor 我方作者, oursDate 我方日期, theirsAuthor 对方作者, theirsDate 对方日期, nextID 自增修订ID指针, opt 比对选项
// 返回: *WordSDT 合并后的内容控件指针
func docxCombineFormattedSDT(bS, oS, tS *WordSDT, oursAuthor, oursDate, theirsAuthor, theirsDate string, nextID *int, opt WordCompareOptions) *WordSDT {
	ns := docxCloneSDT(oS)
	seen := make(map[*WordSDT]bool)
	for curD, curB, curO, curT := ns, bS, oS, tS; curD != nil && curB != nil && curO != nil && curT != nil; {
		if seen[curD] {
			break
		}
		seen[curD] = true
		if curO.Tag == curB.Tag && curT.Tag != curB.Tag {
			curD.Tag = curT.Tag
		}
		if curO.Alias == curB.Alias && curT.Alias != curB.Alias {
			curD.Alias = curT.Alias
		}
		if curO.Type == curB.Type && curT.Type != curB.Type {
			curD.Type = curT.Type
		}
		if curO.Appearance == curB.Appearance && curT.Appearance != curB.Appearance {
			curD.Appearance = curT.Appearance
		}
		if curO.Lock == curB.Lock && curT.Lock != curB.Lock {
			curD.Lock = curT.Lock
		}
		if curO.Checked == curB.Checked && curT.Checked != curB.Checked {
			curD.Checked = curT.Checked
		}
		if curO.DateFormat == curB.DateFormat && curT.DateFormat != curB.DateFormat {
			curD.DateFormat = curT.DateFormat
		}
		if curO.DateLocale == curB.DateLocale && curT.DateLocale != curB.DateLocale {
			curD.DateLocale = curT.DateLocale
		}
		if curO.DateCalendar == curB.DateCalendar && curT.DateCalendar != curB.DateCalendar {
			curD.DateCalendar = curT.DateCalendar
		}
		if curO.FullDate == curB.FullDate && curT.FullDate != curB.FullDate {
			curD.FullDate = curT.FullDate
		}
		if curO.Placeholder == curB.Placeholder && curT.Placeholder != curB.Placeholder {
			curD.Placeholder = curT.Placeholder
		}
		if curO.ShowingPlaceholder == curB.ShowingPlaceholder && curT.ShowingPlaceholder != curB.ShowingPlaceholder {
			curD.ShowingPlaceholder = curT.ShowingPlaceholder
		}
		if curO.RepeatingSectionTitle == curB.RepeatingSectionTitle && curT.RepeatingSectionTitle != curB.RepeatingSectionTitle {
			curD.RepeatingSectionTitle = curT.RepeatingSectionTitle
		}
		if curO.DoNotAllowInsertDelete == curB.DoNotAllowInsertDelete && curT.DoNotAllowInsertDelete != curB.DoNotAllowInsertDelete {
			curD.DoNotAllowInsertDelete = curT.DoNotAllowInsertDelete
		}
		if curO.TOCInstr == curB.TOCInstr && curT.TOCInstr != curB.TOCInstr {
			curD.TOCInstr = curT.TOCInstr
		}
		curD = curD.OuterSDT
		curB = curB.OuterSDT
		curO = curO.OuterSDT
		curT = curT.OuterSDT
	}
	if len(bS.Blocks) == len(oS.Blocks) && len(bS.Blocks) == len(tS.Blocks) {
		blks := make([]WordBlock, 0, len(bS.Blocks))
		for i := range bS.Blocks {
			oDiff := docxBlockFormatChanged(bS.Blocks[i], oS.Blocks[i])
			tDiff := docxBlockFormatChanged(bS.Blocks[i], tS.Blocks[i])
			if oDiff && !tDiff {
				blks = append(blks, docxDiffBlocksWithOptions(bS.Blocks[i:i+1], oS.Blocks[i:i+1], oursAuthor, oursDate, nextID, opt)...)
			} else if !oDiff && tDiff {
				blks = append(blks, docxDiffBlocksWithOptions(bS.Blocks[i:i+1], tS.Blocks[i:i+1], theirsAuthor, theirsDate, nextID, opt)...)
			} else if oDiff && tDiff {
				if !docxBlockFormatChanged(oS.Blocks[i], tS.Blocks[i]) {
					blks = append(blks, docxDiffBlocksWithOptions(bS.Blocks[i:i+1], oS.Blocks[i:i+1], oursAuthor, oursDate, nextID, opt)...)
				} else {
					blks = append(blks, docxCombineFormattedBlock(bS.Blocks[i], oS.Blocks[i], tS.Blocks[i], oursAuthor, oursDate, theirsAuthor, theirsDate, nextID, opt))
				}
			} else {
				blks = append(blks, bS.Blocks[i].Clone())
			}
		}
		ns.Blocks = blks
	}
	if len(bS.Runs) > 0 || len(oS.Runs) > 0 || len(tS.Runs) > 0 {
		dp := docxCombineFormattedParagraph(&WordParagraph{Runs: bS.Runs}, &WordParagraph{Runs: oS.Runs}, &WordParagraph{Runs: tS.Runs}, oursAuthor, oursDate, theirsAuthor, theirsDate, nextID, opt)
		ns.Runs = dp.Runs
	}
	return ns
}

// docxCombineFormattedBlock 对同签名但双侧修改格式的锚点块执行三方格式融合与双侧修订保留
// 入参: baseBlk 基准块, oursBlk 我方块, theirsBlk 对方块, oursAuthor 我方作者, oursDate 我方日期, theirsAuthor 对方作者, theirsDate 对方日期, nextID 自增修订ID指针, opt 比对选项
// 返回: WordBlock 保留双侧格式修订的合并块
func docxCombineFormattedBlock(baseBlk, oursBlk, theirsBlk WordBlock, oursAuthor, oursDate, theirsAuthor, theirsDate string, nextID *int, opt WordCompareOptions) WordBlock {
	kb := docxNormalizeBlockKind(baseBlk)
	if kb == "paragraph" && baseBlk.Paragraph != nil && oursBlk.Paragraph != nil && theirsBlk.Paragraph != nil {
		return WordBlock{Kind: "paragraph", Paragraph: docxCombineFormattedParagraph(baseBlk.Paragraph, oursBlk.Paragraph, theirsBlk.Paragraph, oursAuthor, oursDate, theirsAuthor, theirsDate, nextID, opt)}
	}
	if kb == "table" && baseBlk.Table != nil && oursBlk.Table != nil && theirsBlk.Table != nil {
		return WordBlock{Kind: "table", Table: docxCombineFormattedTable(baseBlk.Table, oursBlk.Table, theirsBlk.Table, oursAuthor, oursDate, theirsAuthor, theirsDate, nextID, opt)}
	}
	if kb == "sdt" && baseBlk.SDT != nil && oursBlk.SDT != nil && theirsBlk.SDT != nil {
		return WordBlock{Kind: "sdt", SDT: docxCombineFormattedSDT(baseBlk.SDT, oursBlk.SDT, theirsBlk.SDT, oursAuthor, oursDate, theirsAuthor, theirsDate, nextID, opt)}
	}
	diffed := docxDiffBlocksWithOptions([]WordBlock{baseBlk}, []WordBlock{oursBlk}, oursAuthor, oursDate, nextID, opt)
	if len(diffed) > 0 {
		return diffed[0]
	}
	return oursBlk.Clone()
}

// docxBlockFormatChanged 判断两个同签名WordBlock的段落、表格或内容控件格式是否存在差异
// 入参: a 块A, b 块B
// 返回: bool 格式是否有差异
func docxBlockFormatChanged(a, b WordBlock) bool {
	if docxNormalizeBlockKind(a) != docxNormalizeBlockKind(b) {
		return true
	}
	if a.Paragraph != nil && b.Paragraph != nil {
		return !docxParaFormatEqual(a.Paragraph, b.Paragraph) || docxParagraphRunsFormatChanged(a.Paragraph, b.Paragraph)
	}
	if a.Table != nil && b.Table != nil {
		return !docxTableFormatEqual(a.Table, b.Table)
	}
	if a.SDT != nil && b.SDT != nil {
		return !docxSDTFormatEqual(a.SDT, b.SDT)
	}
	return false
}

// docxMarkBlockInsertedIfUntracked 为尚未携带任何显式修订标记的块自动补充w:ins修订，避免覆盖调用方已手工指定的修订属性
// 入参: blk 目标块指针, author 修订作者, date 修订日期, nextID 自增修订ID指针
func docxMarkBlockInsertedIfUntracked(blk *WordBlock, author, date string, nextID *int) {
	if blk == nil {
		return
	}
	if blk.Paragraph != nil {
		p := blk.Paragraph
		hasExplicitRev := p.Revision != nil || (p.MarkRun != nil && (p.MarkRun.Revision != nil || p.MarkRun.FormatRevision != nil))
		for _, r := range p.Runs {
			if r.Revision != nil || r.FormatRevision != nil || len(r.outerRevisions) > 0 {
				hasExplicitRev = true
				break
			}
		}
		if hasExplicitRev {
			return
		}
		docxMarkBlockRevision(blk, "ins", author, date, nextID)
		return
	}
	if blk.Table != nil {
		if blk.Table.Revision != nil || blk.Table.GridRevision != nil {
			return
		}
		for _, row := range blk.Table.Rows {
			if row.Revision != nil {
				return
			}
		}
		docxMarkBlockRevision(blk, "ins", author, date, nextID)
		return
	}
	if blk.SDT != nil {
		for bi := range blk.SDT.Blocks {
			docxMarkBlockInsertedIfUntracked(&blk.SDT.Blocks[bi], author, date, nextID)
		}
		id := *nextID
		used := false
		for ri := range blk.SDT.Runs {
			if blk.SDT.Runs[ri].Revision == nil && len(blk.SDT.Runs[ri].outerRevisions) == 0 {
				if !used {
					*nextID++
					used = true
				}
				blk.SDT.Runs[ri].Revision = &WordRevision{Type: "ins", ID: id, Author: author, Date: date}
			}
		}
	}
}

// docxAppendBlockParagraph 向块容器末尾追加含指定文本的新段落并返回其指针
// 入参: blocks 目标块切片指针, text 段落初始文本
// 返回: *WordParagraph 新追加的段落指针
func docxAppendBlockParagraph(blocks *[]WordBlock, text string) *WordParagraph {
	p := &WordParagraph{}
	if text != "" {
		p.Runs = []WordRun{{Text: text}}
	}
	*blocks = append(*blocks, WordBlock{Kind: "paragraph", Paragraph: p})
	return p
}

// docxAppendBlockTable 向块容器末尾追加rows×cols表格并返回其指针
// 入参: blocks 目标块切片指针, rows 行数, cols 列数
// 返回: *WordTable 新追加的表格指针
func docxAppendBlockTable(blocks *[]WordBlock, rows, cols int) *WordTable {
	if rows <= 0 {
		rows = 1
	}
	if cols <= 0 {
		cols = 1
	}
	tbl := &WordTable{Rows: make([]WordTableRow, rows)}
	for r := 0; r < rows; r++ {
		tbl.Rows[r].Cells = make([]WordTableCell, cols)
		for col := 0; col < cols; col++ {
			tbl.Rows[r].Cells[col] = WordTableCell{ColSpan: 1, RowSpan: 1}
		}
	}
	*blocks = append(*blocks, WordBlock{Kind: "table", Table: tbl})
	return tbl
}

// docxAppendBlockImage 向块容器末尾追加包含指定图像的段落并返回段落指针
// 入参: blocks 目标块切片指针, img 图像定义
// 返回: *WordParagraph 包含该图像的段落指针
func docxAppendBlockImage(blocks *[]WordBlock, img WordImage) *WordParagraph {
	p := docxAppendBlockParagraph(blocks, "")
	p.AddImage(img)
	return p
}

// docxWalkAllDocBlockSlices 遍历文档中正文、页眉页脚、脚注、尾注与批注的全部顶层块切片并在回调返回true时提前终止
// 入参: d 目标文档指针, fn 块切片回调
// 返回: bool 是否由回调提前终止命中
func docxWalkAllDocBlockSlices(d *WordDocument, fn func(blks *[]WordBlock) bool) bool {
	if d == nil || fn == nil {
		return false
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		if fn(&sec.Blocks) {
			return true
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && fn(&hf.Blocks) {
				return true
			}
		}
	}
	for i := range d.Footnotes {
		if fn(&d.Footnotes[i].Blocks) {
			return true
		}
	}
	for i := range d.Endnotes {
		if fn(&d.Endnotes[i].Blocks) {
			return true
		}
	}
	for i := range d.Comments {
		if fn(&d.Comments[i].Blocks) {
			return true
		}
	}
	for _, extra := range []*[]WordBlock{&d.FootnoteSeparator, &d.FootnoteContinuationSeparator, &d.FootnoteContinuationNotice, &d.EndnoteSeparator, &d.EndnoteContinuationSeparator, &d.EndnoteContinuationNotice} {
		if len(*extra) > 0 && fn(extra) {
			return true
		}
	}
	return false
}

// docxDeleteParaFromBlocks 递归查找并从块切片或嵌套单元格、内容控件与文本框中删除指定段落指针
// 入参: blks 目标块切片指针, target 待删除段落指针
// 返回: bool 是否成功删除
func docxDeleteParaFromBlocks(blks *[]WordBlock, target *WordParagraph) bool {
	if blks == nil || target == nil {
		return false
	}
	var walkShape func(sh *WordShape) bool
	walkShape = func(sh *WordShape) bool {
		if sh == nil {
			return false
		}
		if len(sh.Blocks) > 0 && docxDeleteParaFromBlocks(&sh.Blocks, target) {
			return true
		}
		for i := range sh.Children {
			if walkShape(sh.Children[i]) {
				return true
			}
		}
		return false
	}
	var walkRuns func(runs []WordRun) bool
	walkRuns = func(runs []WordRun) bool {
		for ri := range runs {
			if runs[ri].Shape != nil && walkShape(runs[ri].Shape) {
				return true
			}
			if runs[ri].VML != nil && len(runs[ri].VML.textBoxes) > 0 {
				seen := make(map[string]bool, len(runs[ri].VML.textBoxes))
				for _, k := range runs[ri].VML.textBoxOrder {
					if tb, ok := runs[ri].VML.textBoxes[k]; ok && !seen[k] {
						seen[k] = true
						if docxDeleteParaFromBlocks(&tb, target) {
							runs[ri].VML.textBoxes[k] = tb
							return true
						}
					}
				}
				if len(seen) < len(runs[ri].VML.textBoxes) {
					keys := make([]string, 0, len(runs[ri].VML.textBoxes)-len(seen))
					for k := range runs[ri].VML.textBoxes {
						if !seen[k] {
							keys = append(keys, k)
						}
					}
					sort.Strings(keys)
					for _, k := range keys {
						tb := runs[ri].VML.textBoxes[k]
						if docxDeleteParaFromBlocks(&tb, target) {
							runs[ri].VML.textBoxes[k] = tb
							return true
						}
					}
				}
			}
			if runs[ri].SDT != nil {
				if len(runs[ri].SDT.Runs) > 0 && walkRuns(runs[ri].SDT.Runs) {
					return true
				}
				if len(runs[ri].SDT.Blocks) > 0 && docxDeleteParaFromBlocks(&runs[ri].SDT.Blocks, target) {
					return true
				}
			}
		}
		return false
	}
	s := *blks
	for i := range s {
		switch docxNormalizeBlockKind(s[i]) {
		case "paragraph":
			if s[i].Paragraph == target {
				*blks = append(s[:i], s[i+1:]...)
				return true
			}
			if s[i].Paragraph != nil && walkRuns(s[i].Paragraph.Runs) {
				return true
			}
		case "table":
			if s[i].Table != nil {
				for ri := range s[i].Table.Rows {
					for ci := range s[i].Table.Rows[ri].Cells {
						if docxDeleteParaFromBlocks(&s[i].Table.Rows[ri].Cells[ci].Blocks, target) {
							return true
						}
					}
				}
			}
		case "sdt":
			if s[i].SDT != nil {
				if docxDeleteParaFromBlocks(&s[i].SDT.Blocks, target) {
					return true
				}
				if len(s[i].SDT.Runs) > 0 && walkRuns(s[i].SDT.Runs) {
					return true
				}
			}
		case "altChunk":
			if s[i].AltChunk != nil && docxDeleteParaFromBlocks(&s[i].AltChunk.Blocks, target) {
				return true
			}
		}
	}
	return false
}

// docxDeleteTableFromBlocks 递归查找并从块切片或嵌套单元格、内容控件与文本框中删除指定表格指针
// 入参: blks 目标块切片指针, target 待删除表格指针
// 返回: bool 是否成功删除
func docxDeleteTableFromBlocks(blks *[]WordBlock, target *WordTable) bool {
	if blks == nil || target == nil {
		return false
	}
	var walkShape func(sh *WordShape) bool
	walkShape = func(sh *WordShape) bool {
		if sh == nil {
			return false
		}
		if len(sh.Blocks) > 0 && docxDeleteTableFromBlocks(&sh.Blocks, target) {
			return true
		}
		for i := range sh.Children {
			if walkShape(sh.Children[i]) {
				return true
			}
		}
		return false
	}
	var walkRuns func(runs []WordRun) bool
	walkRuns = func(runs []WordRun) bool {
		for ri := range runs {
			if runs[ri].Shape != nil && walkShape(runs[ri].Shape) {
				return true
			}
			if runs[ri].VML != nil && len(runs[ri].VML.textBoxes) > 0 {
				seen := make(map[string]bool, len(runs[ri].VML.textBoxes))
				for _, k := range runs[ri].VML.textBoxOrder {
					if tb, ok := runs[ri].VML.textBoxes[k]; ok && !seen[k] {
						seen[k] = true
						if docxDeleteTableFromBlocks(&tb, target) {
							runs[ri].VML.textBoxes[k] = tb
							return true
						}
					}
				}
				if len(seen) < len(runs[ri].VML.textBoxes) {
					keys := make([]string, 0, len(runs[ri].VML.textBoxes)-len(seen))
					for k := range runs[ri].VML.textBoxes {
						if !seen[k] {
							keys = append(keys, k)
						}
					}
					sort.Strings(keys)
					for _, k := range keys {
						tb := runs[ri].VML.textBoxes[k]
						if docxDeleteTableFromBlocks(&tb, target) {
							runs[ri].VML.textBoxes[k] = tb
							return true
						}
					}
				}
			}
			if runs[ri].SDT != nil {
				if len(runs[ri].SDT.Runs) > 0 && walkRuns(runs[ri].SDT.Runs) {
					return true
				}
				if len(runs[ri].SDT.Blocks) > 0 && docxDeleteTableFromBlocks(&runs[ri].SDT.Blocks, target) {
					return true
				}
			}
		}
		return false
	}
	s := *blks
	for i := range s {
		switch docxNormalizeBlockKind(s[i]) {
		case "table":
			if s[i].Table == target {
				*blks = append(s[:i], s[i+1:]...)
				return true
			}
			if s[i].Table != nil {
				for ri := range s[i].Table.Rows {
					for ci := range s[i].Table.Rows[ri].Cells {
						if docxDeleteTableFromBlocks(&s[i].Table.Rows[ri].Cells[ci].Blocks, target) {
							return true
						}
					}
				}
			}
		case "paragraph":
			if s[i].Paragraph != nil && walkRuns(s[i].Paragraph.Runs) {
				return true
			}
		case "sdt":
			if s[i].SDT != nil {
				if docxDeleteTableFromBlocks(&s[i].SDT.Blocks, target) {
					return true
				}
				if len(s[i].SDT.Runs) > 0 && walkRuns(s[i].SDT.Runs) {
					return true
				}
			}
		case "altChunk":
			if s[i].AltChunk != nil && docxDeleteTableFromBlocks(&s[i].AltChunk.Blocks, target) {
				return true
			}
		}
	}
	return false
}

// docxInsertTableRelative 递归定位目标表格指针并在其前或后插入新表格块
// 入参: blks 目标块切片指针, target 锚点表格指针, inserted 新表格指针, after true插在之后，false插在之前
// 返回: bool 是否成功插入
func docxInsertTableRelative(blks *[]WordBlock, target *WordTable, inserted *WordTable, after bool) bool {
	if blks == nil || target == nil || inserted == nil {
		return false
	}
	var walkShape func(sh *WordShape) bool
	walkShape = func(sh *WordShape) bool {
		if sh == nil {
			return false
		}
		if len(sh.Blocks) > 0 && docxInsertTableRelative(&sh.Blocks, target, inserted, after) {
			return true
		}
		for i := range sh.Children {
			if walkShape(sh.Children[i]) {
				return true
			}
		}
		return false
	}
	var walkRuns func(runs []WordRun) bool
	walkRuns = func(runs []WordRun) bool {
		for ri := range runs {
			if runs[ri].Shape != nil && walkShape(runs[ri].Shape) {
				return true
			}
			if runs[ri].VML != nil && len(runs[ri].VML.textBoxes) > 0 {
				seen := make(map[string]bool, len(runs[ri].VML.textBoxes))
				for _, k := range runs[ri].VML.textBoxOrder {
					if tb, ok := runs[ri].VML.textBoxes[k]; ok && !seen[k] {
						seen[k] = true
						if docxInsertTableRelative(&tb, target, inserted, after) {
							runs[ri].VML.textBoxes[k] = tb
							return true
						}
					}
				}
				if len(seen) < len(runs[ri].VML.textBoxes) {
					keys := make([]string, 0, len(runs[ri].VML.textBoxes)-len(seen))
					for k := range runs[ri].VML.textBoxes {
						if !seen[k] {
							keys = append(keys, k)
						}
					}
					sort.Strings(keys)
					for _, k := range keys {
						tb := runs[ri].VML.textBoxes[k]
						if docxInsertTableRelative(&tb, target, inserted, after) {
							runs[ri].VML.textBoxes[k] = tb
							return true
						}
					}
				}
			}
			if runs[ri].SDT != nil {
				if len(runs[ri].SDT.Runs) > 0 && walkRuns(runs[ri].SDT.Runs) {
					return true
				}
				if len(runs[ri].SDT.Blocks) > 0 && docxInsertTableRelative(&runs[ri].SDT.Blocks, target, inserted, after) {
					return true
				}
			}
		}
		return false
	}
	s := *blks
	for i := range s {
		switch docxNormalizeBlockKind(s[i]) {
		case "table":
			if s[i].Table == target {
				pos := i
				if after {
					pos = i + 1
				}
				nb := WordBlock{Kind: "table", Table: inserted}
				out := make([]WordBlock, 0, len(s)+1)
				out = append(out, s[:pos]...)
				out = append(out, nb)
				out = append(out, s[pos:]...)
				*blks = out
				return true
			}
			if s[i].Table != nil {
				for ri := range s[i].Table.Rows {
					for ci := range s[i].Table.Rows[ri].Cells {
						if docxInsertTableRelative(&s[i].Table.Rows[ri].Cells[ci].Blocks, target, inserted, after) {
							return true
						}
					}
				}
			}
		case "paragraph":
			if s[i].Paragraph != nil && walkRuns(s[i].Paragraph.Runs) {
				return true
			}
		case "sdt":
			if s[i].SDT != nil {
				if docxInsertTableRelative(&s[i].SDT.Blocks, target, inserted, after) {
					return true
				}
				if len(s[i].SDT.Runs) > 0 && walkRuns(s[i].SDT.Runs) {
					return true
				}
			}
		case "altChunk":
			if s[i].AltChunk != nil && docxInsertTableRelative(&s[i].AltChunk.Blocks, target, inserted, after) {
				return true
			}
		}
	}
	return false
}

// docxCountWordsAndChars 统计中英文混合文本的词数与非空白字符数
// 入参: s 待统计文本
// 返回: int 词数, int 非空白字符数
func docxCountWordsAndChars(s string) (int, int) {
	words := 0
	chars := 0
	inWord := false
	for _, r := range s {
		if unicode.IsSpace(r) {
			inWord = false
			continue
		}
		chars++
		if unicode.In(r, unicode.Han, unicode.Hiragana, unicode.Katakana, unicode.Hangul) {
			words++
			inWord = false
			continue
		}
		if unicode.IsLetter(r) || unicode.IsNumber(r) || r == '_' || r == '\'' || r == '-' {
			if !inWord {
				words++
				inWord = true
			}
			continue
		}
		inWord = false
	}
	return words, chars
}

// docxParseCrossRefField 解析REF、PAGEREF与NOTEREF交叉引用域指令并提取类型、目标书签与开关参数
// 入参: instr 原始域指令字符串
// 返回: string 引用类型, string 目标书签名, string 附加开关字符串, bool 是否为交叉引用域
func docxParseCrossRefField(instr string) (string, string, string, bool) {
	trimmed := strings.TrimSpace(instr)
	if trimmed == "" {
		return "", "", "", false
	}
	idx := 0
	for idx < len(trimmed) && !unicode.IsSpace(rune(trimmed[idx])) {
		idx++
	}
	kind := strings.ToUpper(trimmed[:idx])
	if kind != "REF" && kind != "PAGEREF" && kind != "NOTEREF" {
		return "", "", "", false
	}
	rest := strings.TrimSpace(trimmed[idx:])
	if rest == "" {
		return kind, "", "", false
	}
	var target, switches string
	if rest[0] == '"' {
		end := strings.IndexByte(rest[1:], '"')
		if end >= 0 {
			target = rest[1 : 1+end]
			switches = strings.TrimSpace(rest[2+end:])
		} else {
			target = strings.Trim(rest, `"`)
		}
	} else {
		sp := 0
		for sp < len(rest) && !unicode.IsSpace(rune(rest[sp])) {
			sp++
		}
		target = rest[:sp]
		switches = strings.TrimSpace(rest[sp:])
	}
	target = strings.TrimSpace(target)
	if target == "" || strings.HasPrefix(target, `\`) {
		return kind, "", switches, false
	}
	return kind, target, switches, true
}

// docxResolveEffectiveListLevel 从列表定义与层级覆盖配置中求解指定层级的有效定义与起始编号
// 入参: ld 列表定义指针, ilvl 0基层级索引
// 返回: *WordListLevel 有效层级定义指针, int 起始编号值, bool 是否存在层级覆盖
func docxResolveEffectiveListLevel(ld *WordListDef, ilvl int) (*WordListLevel, int, bool) {
	if ld == nil || ilvl < 0 || ilvl >= 9 {
		return nil, 1, false
	}
	var base *WordListLevel
	for i := range ld.Levels {
		if ld.Levels[i].Level == ilvl {
			base = &ld.Levels[i]
			break
		}
	}
	start := 1
	if base != nil {
		start = base.Start
	}
	hasOv := false
	for i := range ld.Overrides {
		if ld.Overrides[i].Level != ilvl {
			continue
		}
		if ld.Overrides[i].LevelDef != nil {
			base = ld.Overrides[i].LevelDef
			start = base.Start
			hasOv = true
		}
		if ld.Overrides[i].StartOverride != nil {
			start = *ld.Overrides[i].StartOverride
			hasOv = true
		}
		break
	}
	if base == nil {
		return nil, start, hasOv
	}
	return base, start, hasOv
}

// docxRefreshBlocksListLabels 递归刷新块切片内全部列表段落的ListLabel、FullListLabel、后缀与对齐方式
// 入参: blks 待刷新块切片, listByID 列表定义映射表, counters 多级计数器表, started 层级启动标记表, updated 刷新段落计数指针
func docxRefreshBlocksListLabels(blks []WordBlock, listByID map[int]*WordListDef, counters map[int][9]int, started map[int][9]bool, updated *int) {
	abstractByID := make(map[int]*WordListDef)
	maxOvLevelByAbs := make(map[int]int)
	for _, ld := range listByID {
		if ld == nil || !ld.HasAbstractID {
			continue
		}
		if len(ld.Levels) > 0 {
			if cur, exists := abstractByID[ld.AbstractID]; !exists || ld.ID < cur.ID {
				abstractByID[ld.AbstractID] = ld
			}
		}
		if ld.AbstractID >= 0 {
			if _, exists := maxOvLevelByAbs[ld.AbstractID]; !exists {
				maxOvLevelByAbs[ld.AbstractID] = -1
			}
			for j := range ld.Overrides {
				ov := &ld.Overrides[j]
				if (ov.StartOverride != nil || ov.LevelDef != nil) && ov.Level > maxOvLevelByAbs[ld.AbstractID] {
					maxOvLevelByAbs[ld.AbstractID] = ov.Level
				}
			}
		}
	}
	resolveLvl := func(ld *WordListDef, ilvl int) (*WordListLevel, int, bool) {
		if ld == nil || ilvl < 0 || ilvl >= 9 {
			return nil, 1, false
		}
		lvl, start, hasOv := docxResolveEffectiveListLevel(ld, ilvl)
		if lvl == nil && ld.HasAbstractID {
			if abs := abstractByID[ld.AbstractID]; abs != nil {
				baseLvl, baseStart, _ := docxResolveEffectiveListLevel(abs, ilvl)
				if baseLvl != nil {
					lvl = baseLvl
					if !hasOv {
						start = baseStart
					}
				}
			}
		}
		return lvl, start, hasOv
	}
	absSharesLevel := func(absID int, hasAbs bool, lv int) bool {
		if !hasAbs || absID < 0 {
			return false
		}
		maxLv, ok := maxOvLevelByAbs[absID]
		return ok && maxLv > lv
	}
	counterKey := func(ld *WordListDef, ilvl int) int {
		_, _, hasOv := resolveLvl(ld, ilvl)
		return docxNumCounterKey(ld.ID, ld.AbstractID, ld.HasAbstractID && absSharesLevel(ld.AbstractID, ld.HasAbstractID, ilvl), hasOv)
	}
	var walk func(curBlks []WordBlock)
	walk = func(curBlks []WordBlock) {
		for bi := range curBlks {
			switch docxNormalizeBlockKind(curBlks[bi]) {
			case "paragraph":
				p := curBlks[bi].Paragraph
				if p == nil {
					continue
				}
				for ri := range p.Runs {
					if sh := p.Runs[ri].Shape; sh != nil && len(sh.Blocks) > 0 {
						walk(sh.Blocks)
					}
				}
				if p.ListID <= 0 {
					continue
				}
				ld := listByID[p.ListID]
				if ld == nil {
					continue
				}
				ilvl := max(0, min(p.ListLevel, 8))
				lvl, start, _ := resolveLvl(ld, ilvl)
				if lvl == nil {
					continue
				}
				ck := counterKey(ld, ilvl)
				cnts := counters[ck]
				st := started[ck]
				if !st[ilvl] {
					cnts[ilvl] = start
					st[ilvl] = true
				} else {
					cnts[ilvl]++
				}
				counters[ck] = cnts
				started[ck] = st
				resetSub := func(targetLD *WordListDef) {
					for d := ilvl + 1; d < 9; d++ {
						dLvl, _, _ := resolveLvl(targetLD, d)
						shouldRestart := true
						if dLvl != nil && dLvl.RestartLevel != nil {
							if *dLvl.RestartLevel == 0 || ilvl >= *dLvl.RestartLevel {
								shouldRestart = false
							}
						}
						if shouldRestart {
							dk := counterKey(targetLD, d)
							dc := counters[dk]
							ds := started[dk]
							ds[d] = false
							dc[d] = 0
							counters[dk] = dc
							started[dk] = ds
						}
					}
				}
				resetSub(ld)
				if ck < 0 && ld.HasAbstractID {
					for _, other := range listByID {
						if other != nil && other.ID != ld.ID && other.HasAbstractID && other.AbstractID == ld.AbstractID {
							resetSub(other)
						}
					}
				}
				var label, fullLabel string
				if lvl.PictureBullet != nil && (lvl.Format == "" || lvl.Format == "bullet") {
					label = ""
				} else if lvl.Format == "bullet" {
					label = docxNormalizeBullet(lvl.Text, lvl.FontFamily)
				} else {
					tmpl := lvl.Text
					if tmpl == "" && lvl.Format != "none" {
						tmpl = "%" + strconv.Itoa(ilvl+1) + "."
					}
					hasParentRef := false
					for k := 0; k < 9; k++ {
						tok := "%" + strconv.Itoa(k+1)
						if !strings.Contains(tmpl, tok) {
							continue
						}
						if k < ilvl {
							hasParentRef = true
						}
						kLvl, kStart, _ := resolveLvl(ld, k)
						kk := counterKey(ld, k)
						kCnts := counters[kk]
						kSt := started[kk]
						val := kCnts[k]
						if !kSt[k] {
							val = kStart
						}
						fmtName := "decimal"
						if lvl.IsLegal && k < ilvl {
							fmtName = "decimal"
						} else if kLvl != nil && kLvl.Format != "" {
							fmtName = kLvl.Format
						}
						tmpl = strings.ReplaceAll(tmpl, tok, docxFormatNumberExt(fmtName, val))
					}
					label = tmpl
					fullLabel = label
					if ilvl > 0 && !hasParentRef && lvl.Format != "none" {
						var fb strings.Builder
						for k := 0; k < ilvl; k++ {
							kLvl, kStart, _ := resolveLvl(ld, k)
							kk := counterKey(ld, k)
							kCnts := counters[kk]
							kSt := started[kk]
							if !kSt[k] {
								continue
							}
							val := kCnts[k]
							if val == 0 {
								val = kStart
							}
							fmtName := "decimal"
							if lvl.IsLegal {
								fmtName = "decimal"
							} else if kLvl != nil && kLvl.Format != "" {
								fmtName = kLvl.Format
							}
							fb.WriteString(docxFormatNumberExt(fmtName, val))
							fb.WriteByte('.')
						}
						if fb.Len() > 0 {
							fb.WriteString(label)
							fullLabel = fb.String()
						}
					}
				}
				p.ListLabel = label
				if fullLabel != "" {
					p.FullListLabel = fullLabel
				} else {
					p.FullListLabel = label
				}
				if lvl.Suffix != "" {
					p.ListSuffix = lvl.Suffix
				}
				if lvl.Align != "" {
					p.ListAlign = lvl.Align
				}
				*updated++
			case "table":
				if curBlks[bi].Table != nil {
					for ri := range curBlks[bi].Table.Rows {
						for ci := range curBlks[bi].Table.Rows[ri].Cells {
							walk(curBlks[bi].Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				}
			case "sdt":
				if curBlks[bi].SDT != nil {
					walk(curBlks[bi].SDT.Blocks)
				}
			}
		}
	}
	walk(blks)
}

// docxEnsureDocDefaultSection 确保WordDocument至少包含一个非空分节并返回其指针
// 入参: d 目标Word文档指针
// 返回: *WordSection 末尾有效分节指针
func docxEnsureDocDefaultSection(d *WordDocument) *WordSection {
	if len(d.Sections) == 0 {
		sec := docxDefaultSection()
		d.Sections = []*WordSection{&sec}
		return d.Sections[0]
	}
	if d.Sections[len(d.Sections)-1] == nil {
		sec := docxDefaultSection()
		d.Sections[len(d.Sections)-1] = &sec
	}
	return d.Sections[len(d.Sections)-1]
}

// docxBuildSVGImageFromBytes 将原始SVG字节光栅化回退PNG并构建行内WordImage对象
// 入参: svgData SVG矢量原始字节, widthPt 目标宽度pt（<=0按SVG默认尺寸推算）, heightPt 目标高度pt（<=0按SVG默认尺寸推算）
// 返回: *WordImage 含SVG源与PNG回退图的图像对象, error SVG解析或光栅化错误
func docxBuildSVGImageFromBytes(svgData []byte, widthPt, heightPt float64) (*WordImage, error) {
	if len(svgData) == 0 {
		return nil, fmt.Errorf("%w: empty svg data", ErrInvalidArgument)
	}
	pngData, pxW, pxH, err := buildSVGBlipFallbackPNG(svgData, widthPt, heightPt)
	if err != nil {
		return nil, err
	}
	wPt, hPt := widthPt, heightPt
	if wPt <= 0 && hPt <= 0 {
		wPt = float64(pxW) * 72.0 / 192.0
		hPt = float64(pxH) * 72.0 / 192.0
	} else if wPt <= 0 && pxH > 0 {
		wPt = hPt * float64(pxW) / float64(pxH)
	} else if hPt <= 0 && pxW > 0 {
		hPt = wPt * float64(pxH) / float64(pxW)
	}
	if wPt <= 0 {
		wPt = 72.0
	}
	if hPt <= 0 {
		hPt = 72.0
	}
	return &WordImage{
		Data:    pngData,
		Format:  "png",
		SVGData: bytes.Clone(svgData),
		Width:   wPt,
		Height:  hPt,
		Inline:  true,
	}, nil
}

// parseGlossaryDocument 从word/glossary/document.xml解析全部结构化构建基块条目
// 入参: data glossary部件XML字节, part 部件路径
// 返回: *WordGlossary 结构化构建基块集合
func (p *docxParser) parseGlossaryDocument(data []byte, part string) *WordGlossary {
	if p == nil || len(data) == 0 {
		return nil
	}
	sc := newXMLScanner(data)
	g := &WordGlossary{}
	for sc.next() {
		if sc.kind != xmlStart || !sc.isLocal("docPart") {
			continue
		}
		var entry WordBuildingBlock
		depth := 1
		inPr := false
		for depth > 0 && sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				local := string(sc.local)
				if depth == 1 && local == "docPartPr" && sc.kind == xmlStart {
					inPr = true
					depth++
					continue
				}
				if depth == 1 && local == "docPartBody" && sc.kind == xmlStart {
					rawBody := sc.captureElementXML()
					p.withIsolatedNumState(func() {
						entry.Blocks = p.parseBlockStream(rawBody, part)
					})
					continue
				}
				if inPr {
					switch local {
					case "name":
						if v := sc.attrValue("val"); v != "" {
							entry.Name = v
						}
					case "gallery":
						if v := sc.attrValue("val"); v != "" {
							entry.Gallery = v
						}
					case "category":
						if sc.kind == xmlStart {
							cDepth := 1
							for cDepth > 0 && sc.next() {
								switch sc.kind {
								case xmlStart, xmlSelfClose:
									if sc.isLocal("name") {
										if v := sc.attrValue("val"); v != "" {
											entry.Category = v
										}
									} else if sc.isLocal("gallery") {
										if v := sc.attrValue("val"); v != "" {
											entry.Gallery = v
										}
									}
									if sc.kind == xmlStart {
										cDepth++
									}
								case xmlEnd:
									cDepth--
								}
							}
							continue
						}
					case "description":
						if v := sc.attrValue("val"); v != "" {
							entry.Description = v
						}
					case "guid":
						if v := sc.attrValue("val"); v != "" {
							entry.GUID = v
						}
					case "type":
						if v := sc.attrValue("val"); v != "" {
							entry.Types = append(entry.Types, v)
						}
					case "behavior":
						if v := sc.attrValue("val"); v != "" {
							entry.Behaviors = append(entry.Behaviors, v)
						}
					}
				}
				if sc.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				if inPr && sc.isLocal("docPartPr") {
					inPr = false
				}
				depth--
			}
		}
		if entry.Name != "" || len(entry.Blocks) > 0 {
			g.Entries = append(g.Entries, entry)
		}
	}
	if len(g.Entries) == 0 {
		return nil
	}
	return g
}

// writeBookmarkStartTag 写出<w:bookmarkStart>并在存在表格列跨度元数据时附带w:colFirst与w:colLast属性
// 入参: b 目标字节缓冲区, bid 书签整数ID, name 书签名称
func (s *docxWriterState) writeBookmarkStartTag(b *bytes.Buffer, bid int, name string) {
	b.WriteString(`<w:bookmarkStart w:id="`)
	docxWriteInt(b, int64(bid))
	b.WriteString(`" w:name="`)
	writeXMLEscaped(b, name)
	b.WriteByte('"')
	if s.bookmarkMeta != nil {
		if meta, ok := s.bookmarkMeta[name]; ok && meta.HasColSpan {
			b.WriteString(` w:colFirst="`)
			docxWriteInt(b, int64(meta.ColFirst))
			b.WriteString(`" w:colLast="`)
			docxWriteInt(b, int64(meta.ColLast))
			b.WriteByte('"')
		}
	}
	b.WriteString(`/>`)
}

// writeHyperlinkOpenTag 按WordRun超链接属性写出包含r:id/w:anchor/w:tooltip/w:tgtFrame的<w:hyperlink>开标签
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, r 携带超链接属性的Run
func (s *docxWriterState) writeHyperlinkOpenTag(b *bytes.Buffer, part string, r WordRun) {
	b.WriteString(`<w:hyperlink`)
	uri := r.LinkURI
	anchor := r.LinkAnchor
	if strings.HasPrefix(uri, "#") {
		if anchor == "" {
			anchor = strings.TrimPrefix(uri, "#")
		}
		uri = ""
	}
	if uri != "" {
		rid := s.addExternalRel(part, relTypeHyperlink, uri)
		b.WriteString(` r:id="`)
		b.WriteString(rid)
		b.WriteByte('"')
	}
	if anchor != "" {
		b.WriteString(` w:anchor="`)
		writeXMLEscaped(b, anchor)
		b.WriteByte('"')
	}
	if r.LinkTooltip != "" {
		b.WriteString(` w:tooltip="`)
		writeXMLEscaped(b, r.LinkTooltip)
		b.WriteByte('"')
	}
	if r.LinkTargetFrame != "" {
		b.WriteString(` w:tgtFrame="`)
		writeXMLEscaped(b, r.LinkTargetFrame)
		b.WriteByte('"')
	}
	b.WriteByte('>')
}

// writePeoplePart 独立写出word/people.xml部件并在主文档注册people关系
// 入参: docPart 主文档部件路径, people 人员列表切片
func (s *docxWriterState) writePeoplePart(docPart string, people []WordPerson) {
	if len(people) == 0 {
		return
	}
	seen := make(map[string]bool, len(people))
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w15:people xmlns:w15="`)
	b.WriteString(docxNSW15)
	b.WriteString(`">`)
	for _, person := range people {
		if person.Author == "" || seen[person.Author] {
			continue
		}
		seen[person.Author] = true
		b.WriteString(`<w15:person w15:author="`)
		writeXMLEscaped(&b, person.Author)
		b.WriteString(`">`)
		uid := person.UserID
		if uid == "" {
			uid = person.Author
		}
		pid := person.ProviderID
		if pid == "" {
			pid = "None"
		}
		b.WriteString(`<w15:presenceInfo w15:providerId="`)
		writeXMLEscaped(&b, pid)
		b.WriteString(`" w15:userId="`)
		writeXMLEscaped(&b, uid)
		b.WriteString(`"/></w15:person>`)
	}
	b.WriteString(`</w15:people>`)
	peoplePart := s.resolveAuxPartPath(docPart, docxRelTypePeople, "word/people.xml")
	s.ow.addPart(peoplePart, docxCTPeople, b.Bytes())
	s.addInternalRel(docPart, docxRelTypePeople, docxRelTargetPath(docPart, peoplePart))
}

// buildGlossaryXML 将结构化WordGlossary序列化为标准ECMA-376 word/glossary/document.xml字节
// 入参: g 构建基块集合指针, secAvailW 正文可用宽度，单位pt
// 返回: []byte 序列化后的XML字节
func (s *docxWriterState) buildGlossaryXML(g *WordGlossary, secAvailW float64) []byte {
	var b bytes.Buffer
	b.WriteString(docxXMLHeader)
	b.WriteString(`<w:glossaryDocument`)
	b.WriteString(docxRootXMLNS)
	b.WriteString(`><w:docParts>`)
	partPath := s.glossaryPart
	if partPath == "" {
		partPath = "word/glossary/document.xml"
	}
	for i, entry := range g.Entries {
		b.WriteString(`<w:docPart><w:docPartPr>`)
		name := entry.Name
		if name == "" {
			name = "BuildingBlock" + strconv.Itoa(i+1)
		}
		b.WriteString(`<w:name w:val="`)
		writeXMLEscaped(&b, name)
		b.WriteString(`"/>`)
		if entry.Gallery != "" || entry.Category != "" {
			cat := entry.Category
			if cat == "" {
				cat = "General"
			}
			gal := entry.Gallery
			if gal == "" {
				gal = "autoTxt"
			}
			b.WriteString(`<w:category><w:name w:val="`)
			writeXMLEscaped(&b, cat)
			b.WriteString(`"/><w:gallery w:val="`)
			writeXMLEscaped(&b, gal)
			b.WriteString(`"/></w:category>`)
		}
		if len(entry.Types) > 0 {
			b.WriteString(`<w:types>`)
			for _, tp := range entry.Types {
				b.WriteString(`<w:type w:val="`)
				writeXMLEscaped(&b, tp)
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:types>`)
		}
		if len(entry.Behaviors) > 0 {
			b.WriteString(`<w:behaviors>`)
			for _, bh := range entry.Behaviors {
				b.WriteString(`<w:behavior w:val="`)
				writeXMLEscaped(&b, bh)
				b.WriteString(`"/>`)
			}
			b.WriteString(`</w:behaviors>`)
		}
		if entry.Description != "" {
			b.WriteString(`<w:description w:val="`)
			writeXMLEscaped(&b, entry.Description)
			b.WriteString(`"/>`)
		}
		guid := entry.GUID
		if guid == "" {
			guid = deterministicOPCItemUUID([]byte("glossary:"+name+":"+strconv.Itoa(i)), nil)
		}
		b.WriteString(`<w:guid w:val="`)
		writeXMLEscaped(&b, guid)
		b.WriteString(`"/></w:docPartPr><w:docPartBody>`)
		if len(entry.Blocks) == 0 {
			b.WriteString(`<w:p/>`)
		} else {
			s.writeBlocks(&b, partPath, entry.Blocks, "", secAvailW)
		}
		b.WriteString(`</w:docPartBody></w:docPart>`)
	}
	b.WriteString(`</w:docParts></w:glossaryDocument>`)
	return b.Bytes()
}

// writeSyntheticOLEObjectRun 将程序构造的WordVML嵌入OLE对象与可选预览图写入OPC容器并输出标准<w:object>节点
// 入参: b 目标字节缓冲区, part 当前所属OPC部件路径, v 携带OLEData的WordVML指针
func (s *docxWriterState) writeSyntheticOLEObjectRun(b *bytes.Buffer, part string, v *WordVML) {
	s.nextEmbedID++
	embedName := cleanOPCPartPath(v.OLEPartName)
	if embedName == "" {
		embedName = fmt.Sprintf("word/embeddings/oleObject%d.bin", s.nextEmbedID)
	}
	for s.ow.hasPart(embedName) || (s.srcPkg != nil && s.srcPkg.hasPart(embedName)) {
		s.nextEmbedID++
		embedName = fmt.Sprintf("word/embeddings/oleObject%d.bin", s.nextEmbedID)
	}
	ct := v.OLEContentType
	if ct == "" {
		ct = docxCTOLEObject
	}
	s.ow.addPart(embedName, ct, v.OLEData)
	oleRID := s.addInternalRel(part, relTypeOLEObject, docxRelTargetPath(part, embedName))
	w := v.Width
	if w <= 0 {
		w = 96.0
	}
	h := v.Height
	if h <= 0 {
		h = 48.0
	}
	shapeID := fmt.Sprintf("_x0000_i%d", 1025+s.nextEmbedID)
	progID := v.OLEProgID
	if progID == "" {
		progID = "Package"
	}
	imgRID := ""
	if v.PreviewImage != nil && len(v.PreviewImage.Data) > 0 {
		imgRID = s.registerMediaBytes(part, v.PreviewImage.Format, v.PreviewImage.Data)
	}
	b.WriteString(`<w:r><w:object w:dxaOrig="`)
	docxWriteInt(b, docxPtToTwips(w))
	b.WriteString(`" w:dyaOrig="`)
	docxWriteInt(b, docxPtToTwips(h))
	b.WriteString(`"><v:shape id="`)
	b.WriteString(shapeID)
	b.WriteString(`" style="width:`)
	b.WriteString(docxFormatFloat(w, 1))
	b.WriteString(`pt;height:`)
	b.WriteString(docxFormatFloat(h, 1))
	b.WriteString(`pt">`)
	if imgRID != "" {
		b.WriteString(`<v:imagedata r:id="`)
		b.WriteString(imgRID)
		b.WriteString(`" o:title=""/>`)
	}
	b.WriteString(`</v:shape><o:OLEObject Type="Embed" ProgID="`)
	writeXMLEscaped(b, progID)
	b.WriteString(`" ShapeID="`)
	b.WriteString(shapeID)
	b.WriteString(`" DrawAspect="Content" ObjectID="_`)
	docxWriteInt(b, int64(1000000+s.nextEmbedID))
	b.WriteString(`" r:id="`)
	b.WriteString(oleRID)
	b.WriteString(`"/></w:object></w:r>`)
}

// SetBold 设置Run加粗状态并自动标记ExplicitBold脏标志
// 入参: v 是否加粗
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetBold(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.Bold = v
	r.ExplicitBold = true
	return r
}

// SetItalic 设置Run斜体状态并自动标记ExplicitItalic脏标志
// 入参: v 是否斜体
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetItalic(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.Italic = v
	r.ExplicitItalic = true
	return r
}

// SetColor 设置Run前景色并同步清除主题色继承与维护直接颜色脏标志
// 入参: c 目标前景色
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetColor(c gfxgo.Color) *WordRun {
	if r == nil {
		return nil
	}
	if c.A == 0 {
		c.A = 1
	}
	r.Color = c
	r.ColorAuto = false
	r.ThemeColor = ""
	r.ThemeTint = ""
	r.ThemeShade = ""
	r.directColor = true
	r.hasExplicitColor = true
	return r
}

// SetFontSize 设置Run字号（单位pt）并自动维护directFontSize脏标志
// 入参: pt 字号大小，单位pt
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetFontSize(pt float64) *WordRun {
	if r == nil {
		return nil
	}
	r.FontSize = pt
	r.directFontSize = true
	return r
}

// SetFontFamily 设置Run全四槽字体族名并清除主题字体绑定
// 入参: family 字体族名
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetFontFamily(family string) *WordRun {
	if r == nil {
		return nil
	}
	r.FontFamily = family
	r.FontASCII = family
	r.FontHighANSI = family
	r.FontEastAsia = family
	r.FontCS = family
	r.FontASCIITheme = ""
	r.FontHighANSITheme = ""
	r.FontEastAsiaTheme = ""
	r.FontCSTheme = ""
	r.directFontASCII = true
	r.directFontHighANSI = true
	r.directFontEA = true
	r.directFontCS = true
	return r
}

// SetUnderline 设置Run下划线开关并自动维护ExplicitUnderline脏标志
// 入参: v 是否启用下划线
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetUnderline(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.Underline = v
	r.ExplicitUnderline = true
	if v {
		if r.UnderlineStyle == "" || r.UnderlineStyle == "none" {
			r.UnderlineStyle = "single"
		}
	} else {
		r.UnderlineStyle = "none"
	}
	return r
}

// SetUnderlineStyle 设置Run下划线线型及可选颜色并自动维护ExplicitUnderline脏标志
// 入参: style 下划线线型（如"single"/"double"/"wave"/"dotted"/"none"）, color 可选下划线颜色
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetUnderlineStyle(style string, color ...gfxgo.Color) *WordRun {
	if r == nil {
		return nil
	}
	r.UnderlineStyle = style
	r.ExplicitUnderline = true
	r.Underline = style != "" && !strings.EqualFold(style, "none")
	if len(color) > 0 {
		c := color[0]
		r.UnderlineColor = &c
	}
	return r
}

// SetStrikeout 设置Run单删除线状态并自动维护ExplicitStrikeout脏标志
// 入参: v 是否启用删除线
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetStrikeout(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.Strikeout = v
	r.ExplicitStrikeout = true
	return r
}

// SetDoubleStrike 设置Run双删除线状态并自动维护ExplicitDoubleStrike脏标志
// 入参: v 是否启用双删除线
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetDoubleStrike(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.DoubleStrike = v
	r.ExplicitDoubleStrike = true
	return r
}

// SetCaps 设置Run全部大写状态并维护ExplicitCaps脏标志
// 入参: v 是否全部大写
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetCaps(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.Caps = v
	r.ExplicitCaps = true
	return r
}

// SetSmallCaps 设置Run小型大写字母状态并维护ExplicitSmallCaps脏标志
// 入参: v 是否小型大写
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetSmallCaps(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.SmallCaps = v
	r.ExplicitSmallCaps = true
	return r
}

// SetHidden 设置Run隐藏文字状态并维护ExplicitHidden脏标志
// 入参: v 是否隐藏
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetHidden(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.Hidden = v
	r.ExplicitHidden = true
	return r
}

// SetSuperscript 设置Run上标状态并自动互斥清除下标
// 入参: v 是否启用上标
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetSuperscript(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.Superscript = v
	if v {
		r.Subscript = false
	}
	return r
}

// SetSubscript 设置Run下标状态并自动互斥清除上标
// 入参: v 是否启用下标
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetSubscript(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.Subscript = v
	if v {
		r.Superscript = false
	}
	return r
}

// SetHighlight 设置Run荧光笔高亮颜色（传nil清除高亮）
// 入参: c 高亮颜色指针
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetHighlight(c *gfxgo.Color) *WordRun {
	if r == nil {
		return nil
	}
	r.Highlight = cloneColorPtr(c)
	return r
}

// SetShading 设置Run字符底纹颜色（传nil清除底纹）
// 入参: c 底纹颜色指针
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetShading(c *gfxgo.Color) *WordRun {
	if r == nil {
		return nil
	}
	r.Shading = cloneColorPtr(c)
	r.ShadingPaint = nil
	return r
}

// SetCharSpacing 设置Run字符间距偏移量（单位pt）
// 入参: pt 字符间距，单位pt
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetCharSpacing(pt float64) *WordRun {
	if r == nil {
		return nil
	}
	r.CharSpacing = pt
	return r
}

// SetStyle 设置Run引用的字符样式ID
// 入参: styleID 字符样式ID
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetStyle(styleID string) *WordRun {
	if r == nil {
		return nil
	}
	r.StyleID = styleID
	return r
}

// ClearFormatting 清除Run全部直接字符格式、样式ID与脏标志并保留文本与非格式对象
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) ClearFormatting() *WordRun {
	if r == nil {
		return nil
	}
	r.StyleID = ""
	r.FontFamily = ""
	r.FontSize = 0
	r.FontSizeCS = 0
	r.Bold = false
	r.BoldCS = false
	r.Italic = false
	r.ItalicCS = false
	r.Underline = false
	r.Strikeout = false
	r.DoubleStrike = false
	r.Superscript = false
	r.Subscript = false
	r.Color = gfxgo.Color{}
	r.ColorAuto = false
	r.ThemeColor = ""
	r.ThemeTint = ""
	r.ThemeShade = ""
	r.Highlight = nil
	r.Shading = nil
	r.ShadingPaint = nil
	r.UnderlineStyle = ""
	r.UnderlineColor = nil
	r.FontASCII = ""
	r.FontHighANSI = ""
	r.FontEastAsia = ""
	r.FontCS = ""
	r.FontASCIITheme = ""
	r.FontHighANSITheme = ""
	r.FontEastAsiaTheme = ""
	r.FontCSTheme = ""
	r.EmphasisMark = ""
	r.CharSpacing = 0
	r.CharScaleX = 0
	r.Position = 0
	r.Kern = 0
	r.Caps = false
	r.SmallCaps = false
	r.Hidden = false
	r.WebHidden = false
	r.Shadow = false
	r.Outline = false
	r.Emboss = false
	r.Imprint = false
	r.Border = nil
	r.Fill = nil
	r.Stroke = nil
	r.Effects = nil
	r.ExplicitBold = false
	r.ExplicitBoldCS = false
	r.ExplicitItalic = false
	r.ExplicitItalicCS = false
	r.ExplicitStrikeout = false
	r.ExplicitDoubleStrike = false
	r.ExplicitCaps = false
	r.ExplicitSmallCaps = false
	r.ExplicitHidden = false
	r.ExplicitWebHidden = false
	r.ExplicitEmboss = false
	r.ExplicitImprint = false
	r.ExplicitUnderline = false
	r.fromParsedStyle = false
	r.directFontSize = false
	r.directFontSizeCS = false
	r.parsedFontSizeCS = 0
	r.directColor = false
	r.directFontASCII = false
	r.directFontHighANSI = false
	r.directFontEA = false
	r.directFontCS = false
	r.hasExplicitColor = false
	r.parsedDirect = nil
	return r
}

// Text 返回段落可见纯文本内容
// 返回: string 段落纯文本
func (p *WordParagraph) Text() string {
	return docxParagraphPlainText(p)
}

// AddRun 向段落末尾追加纯文本Run并返回其指针
// 入参: text 文本内容
// 返回: *WordRun 新追加的Run指针
func (p *WordParagraph) AddRun(text string) *WordRun {
	if p == nil {
		return nil
	}
	p.Runs = append(p.Runs, WordRun{Text: text})
	return &p.Runs[len(p.Runs)-1]
}

// InsertRun 在段落指定索引处插入WordRun并返回其指针（越界返回ErrOutOfRange）
// 入参: idx 插入位置0基索引, run 待插入的WordRun
// 返回: *WordRun 插入后的Run指针, error 参数或越界错误
func (p *WordParagraph) InsertRun(idx int, run WordRun) (*WordRun, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if idx < 0 || idx > len(p.Runs) {
		return nil, fmt.Errorf("%w: run index %d out of range [0,%d]", ErrOutOfRange, idx, len(p.Runs))
	}
	p.Runs = append(p.Runs, WordRun{})
	copy(p.Runs[idx+1:], p.Runs[idx:])
	p.Runs[idx] = docxCloneRun(run)
	return &p.Runs[idx], nil
}

// DeleteRun 删除段落指定索引处的Run（越界返回ErrOutOfRange）
// 入参: idx 待删除Run的0基索引
// 返回: error 参数或越界错误
func (p *WordParagraph) DeleteRun(idx int) error {
	if p == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(p.Runs) {
		return fmt.Errorf("%w: run index %d out of range [0,%d)", ErrOutOfRange, idx, len(p.Runs))
	}
	p.Runs = append(p.Runs[:idx], p.Runs[idx+1:]...)
	return nil
}

// SetText 设置段落文本内容并尽可能保留首Run字符格式
// 入参: text 目标文本内容
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetText(text string) *WordParagraph {
	if p == nil {
		return nil
	}
	var base WordRun
	if len(p.Runs) > 0 {
		base = docxCloneRun(p.Runs[0])
		base.Image = nil
		base.Shape = nil
		base.Math = nil
		base.Ruby = nil
		base.Chart = nil
		base.SmartArt = nil
		base.VML = nil
		base.Control = nil
		base.SignatureLine = nil
		base.SDT = nil
		base.FormField = nil
		base.Tab = false
		base.PosTab = nil
		base.Break = false
		base.PageBreak = false
		base.ColumnBreak = false
		base.FieldInstr = ""
		base.FieldFormat = ""
		base.IfTrueRuns = nil
		base.IfFalseRuns = nil
		base.FootnoteID = 0
		base.EndnoteID = 0
		base.Revision = nil
	}
	base.Text = text
	p.Runs = []WordRun{base}
	return p
}

// AddTab 向段落末尾追加制表符Run并返回其指针
// 返回: *WordRun 新追加的制表符Run指针
func (p *WordParagraph) AddTab() *WordRun {
	if p == nil {
		return nil
	}
	p.Runs = append(p.Runs, WordRun{Tab: true})
	return &p.Runs[len(p.Runs)-1]
}

// AddPosTab 向段落末尾追加绝对定位制表符<w:ptab> Run并返回其指针
// 入参: align 对齐方式（"left"/"center"/"right"，默认"right"）, relativeTo 相对基准（"margin"/"indent"，默认"margin"）, leader 前导符（"none"/"dot"/"hyphen"/"underscore"）
// 返回: *WordRun 新追加的PosTab Run指针
func (p *WordParagraph) AddPosTab(align, relativeTo, leader string) *WordRun {
	if p == nil {
		return nil
	}
	if strings.TrimSpace(align) == "" {
		align = "right"
	}
	if strings.TrimSpace(relativeTo) == "" {
		relativeTo = "margin"
	}
	if strings.TrimSpace(leader) == "" {
		leader = "none"
	}
	p.Runs = append(p.Runs, WordRun{PosTab: &WordPosTab{Align: align, RelativeTo: relativeTo, Leader: leader}})
	return &p.Runs[len(p.Runs)-1]
}

// AddBreak 向段落末尾追加换行符、分页符、分栏符或文本环绕清除符Run并返回其指针
// 入参: kind 断行类型（""/"line"/"page"/"column"/"left"/"right"/"all"/"textWrapping"）
// 返回: *WordRun 新追加的断行Run指针
func (p *WordParagraph) AddBreak(kind string) *WordRun {
	if p == nil {
		return nil
	}
	var r WordRun
	switch strings.ToLower(strings.TrimSpace(kind)) {
	case "page":
		r.PageBreak = true
	case "column":
		r.ColumnBreak = true
	case "left", "right", "all":
		r.Break = true
		r.BreakClear = strings.ToLower(strings.TrimSpace(kind))
	case "textwrapping":
		r.Break = true
		r.BreakClear = "all"
	default:
		r.Break = true
	}
	p.Runs = append(p.Runs, r)
	return &p.Runs[len(p.Runs)-1]
}

// AddField 向段落末尾追加复杂域Run并返回其指针
// 入参: instr 域指令字符串, cached 缓存显示文本
// 返回: *WordRun 新追加的域Run指针
func (p *WordParagraph) AddField(instr, cached string) *WordRun {
	if p == nil {
		return nil
	}
	p.Runs = append(p.Runs, WordRun{FieldInstr: strings.TrimSpace(instr), Text: cached})
	return &p.Runs[len(p.Runs)-1]
}

// AddImage 向段落末尾追加行内或浮动图像Run（自动检测格式与自然尺寸）并返回其指针
// 入参: img 图像对象定义
// 返回: *WordRun 新追加的图像Run指针
func (p *WordParagraph) AddImage(img WordImage) *WordRun {
	if p == nil {
		return nil
	}
	cp := *docxCloneImage(&img)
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
			if cp.Width <= 0 && cp.Height <= 0 {
				cp.Width, cp.Height = natW, natH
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
	p.Runs = append(p.Runs, WordRun{Image: &cp})
	return &p.Runs[len(p.Runs)-1]
}

// AddShape 向段落末尾追加DrawingML矢量形状Run并返回其指针
// 入参: shape 形状定义
// 返回: *WordRun 新追加的形状Run指针
func (p *WordParagraph) AddShape(shape WordShape) *WordRun {
	if p == nil {
		return nil
	}
	cp := docxCloneShape(&shape)
	p.Runs = append(p.Runs, WordRun{Shape: cp})
	return &p.Runs[len(p.Runs)-1]
}

// AddMath 将数学表达式编译为行内OMML公式Run并追加至段落末尾
// 入参: formula 线性或LaTeX风格公式文本
// 返回: *WordRun 新追加的公式Run指针
func (p *WordParagraph) AddMath(formula string) *WordRun {
	if p == nil {
		return nil
	}
	mf := NewMathFormulaFromText(formula)
	var raw []byte
	var nd *ommlNode
	if mf != nil {
		nd = mf.resolvedNode()
		if bs, err := mf.MarshalXMLBytes(); err == nil {
			raw = bs
		}
	}
	wm := &MathFormula{
		RawXML:     raw,
		Display:    false,
		node:       nd,
		parsedRaw:  bytes.Clone(raw),
		origRawXML: bytes.Clone(raw),
	}
	p.Runs = append(p.Runs, WordRun{Math: wm})
	return &p.Runs[len(p.Runs)-1]
}

// AddRuby 向段落末尾追加东亚拼音注音<w:ruby> Run并返回其指针
// 入参: base 基准汉字文本, ruby 上方拼音注音文本, opts 可选注音排版参数
// 返回: *WordRun 新追加的拼音Run指针
func (p *WordParagraph) AddRuby(base, ruby string, opts ...WordRubyOptions) *WordRun {
	if p == nil {
		return nil
	}
	var opt WordRubyOptions
	if len(opts) > 0 {
		opt = opts[0]
	}
	align := strings.TrimSpace(opt.Align)
	if align == "" {
		align = "distributeSpace"
	}
	baseSize := opt.BaseSize
	if baseSize <= 0 {
		baseSize = docxDefaultFontSize
	}
	rubySize := opt.FontSize
	if rubySize <= 0 {
		rubySize = math.Max(5.0, baseSize*0.5)
	}
	raise := opt.Raise
	if raise <= 0 {
		raise = baseSize
	}
	rb := &WordRuby{
		Base:     []WordRun{{Text: base, FontSize: baseSize}},
		RubyText: []WordRun{{Text: ruby, FontSize: rubySize}},
		Align:    align,
		FontSize: rubySize,
		BaseSize: baseSize,
		Raise:    raise,
	}
	p.Runs = append(p.Runs, WordRun{Ruby: rb})
	return &p.Runs[len(p.Runs)-1]
}

// SetList 为段落绑定自动编号列表ID与0基层级（钳制在0..8）
// 入参: listID 列表编号ID, level 0基层级
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetList(listID, level int) *WordParagraph {
	if p == nil {
		return nil
	}
	if level < 0 {
		level = 0
	}
	if level > 8 {
		level = 8
	}
	p.ListID = listID
	p.ListLevel = level
	p.ListLabel = ""
	return p
}

// ClearList 清除段落的列表编号绑定与缓存标签属性
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) ClearList() *WordParagraph {
	if p == nil {
		return nil
	}
	p.ListID = 0
	p.ListLevel = 0
	p.ListLabel = ""
	p.ListSuffix = ""
	p.ListAlign = ""
	p.ListLabelRun = nil
	p.ListBulletImage = nil
	return p
}

// SetStyle 设置段落引用的段落样式ID
// 入参: styleID 段落样式ID
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetStyle(styleID string) *WordParagraph {
	if p == nil {
		return nil
	}
	p.StyleID = styleID
	return p
}

// SetAlign 设置段落水平对齐方式并自动标记ExplicitAlign脏标志
// 入参: align 对齐方式（"left"/"center"/"right"/"both"/"distribute"）
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetAlign(align string) *WordParagraph {
	if p == nil {
		return nil
	}
	p.Align = align
	p.ExplicitAlign = true
	return p
}

// SetSpacing 设置段落段前距、段后距与行距并自动维护ExplicitSpaceBefore/ExplicitSpaceAfter脏标志
// 入参: before 段前距pt, after 段后距pt, lineSpacing 行距值, lineRule 行距规则（"auto"/"exact"/"atLeast"）
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetSpacing(before, after, lineSpacing float64, lineRule string) *WordParagraph {
	if p == nil {
		return nil
	}
	p.SpaceBefore = before
	p.ExplicitSpaceBefore = true
	p.SpaceAfter = after
	p.ExplicitSpaceAfter = true
	if lineSpacing > 0 {
		p.LineSpacing = lineSpacing
	}
	if lineRule != "" {
		p.LineRule = lineRule
	}
	return p
}

// SetIndent 设置段落左缩进、右缩进与首行缩进（单位pt）并自动维护Explicit*脏标志
// 入参: left 左缩进pt, right 右缩进pt, firstLine 首行缩进pt（负值表示悬挂缩进）
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetIndent(left, right, firstLine float64) *WordParagraph {
	if p == nil {
		return nil
	}
	p.IndentLeft = left
	p.ExplicitIndentLeft = true
	p.IndentRight = right
	p.ExplicitIndentRight = true
	p.FirstLine = firstLine
	p.ExplicitFirstLine = true
	return p
}

// ClearFormatting 清除段落全部直接段落格式与脏标志并保留Runs、书签、批注与修订
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) ClearFormatting() *WordParagraph {
	if p == nil {
		return nil
	}
	p.StyleID = ""
	p.OutlineLevel = 0
	p.ExplicitOutlineLevel = false
	p.Align = ""
	p.ExplicitAlign = false
	p.TextVerticalAlign = ""
	p.SpaceBefore = 0
	p.SpaceAfter = 0
	p.SpaceBeforeLines = 0
	p.SpaceAfterLines = 0
	p.ExplicitSpaceBefore = false
	p.ExplicitSpaceAfter = false
	p.BeforeAutoSpacing = nil
	p.AfterAutoSpacing = nil
	p.LineSpacing = 0
	p.LineRule = ""
	p.IndentLeft = 0
	p.IndentRight = 0
	p.FirstLine = 0
	p.LeftChars = 0
	p.RightChars = 0
	p.FirstLineChars = 0
	p.HangingChars = 0
	p.ExplicitIndentLeft = false
	p.ExplicitIndentRight = false
	p.ExplicitFirstLine = false
	p.MirrorIndents = false
	p.KeepNext = false
	p.KeepLines = false
	p.PageBreakBefore = false
	p.ContextualSpacing = false
	p.ExplicitContextualSpacing = false
	p.Shading = nil
	p.ShadingPaint = nil
	p.Borders = [4]*SceneStroke{}
	p.ExplicitBorders = [4]bool{}
	p.BorderStyles = [4]string{}
	p.BorderSpace = [4]float64{}
	p.BorderShadow = [4]bool{}
	p.BorderBetween = nil
	p.BorderBar = nil
	p.TabStops = nil
	p.DropCap = nil
	p.Frame = nil
	p.RTL = false
	p.parsedDirect = nil
	return p
}

// NormalizeRuns 合并段落中相邻且字符格式、链接、修订、书签与批注完全等价的纯文本Run
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) NormalizeRuns() *WordParagraph {
	if p == nil || len(p.Runs) <= 1 {
		return p
	}
	out := make([]WordRun, 0, len(p.Runs))
	for _, r := range p.Runs {
		if len(out) > 0 && docxRunsCanMerge(out[len(out)-1], r) {
			out[len(out)-1].Text += r.Text
			continue
		}
		out = append(out, r)
	}
	p.Runs = out
	return p
}

// AddTabStop 添加或更新同位置自定义制表位并按Pos升序排列
// 入参: stop 制表位配置
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) AddTabStop(stop WordTabStop) *WordParagraph {
	if p == nil {
		return nil
	}
	if stop.Align == "" {
		stop.Align = "left"
	}
	for i := range p.TabStops {
		if math.Abs(p.TabStops[i].Pos-stop.Pos) < 0.01 {
			p.TabStops[i] = stop
			return p
		}
	}
	p.TabStops = append(p.TabStops, stop)
	sort.Slice(p.TabStops, func(i, j int) bool {
		return p.TabStops[i].Pos < p.TabStops[j].Pos
	})
	return p
}

// ClearTabStops 清空段落全部自定义制表位定义
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) ClearTabStops() *WordParagraph {
	if p == nil {
		return nil
	}
	p.TabStops = nil
	return p
}

// Text 返回单元格内全部块级内容的纯文本
// 返回: string 单元格纯文本
func (c *WordTableCell) Text() string {
	if c == nil {
		return ""
	}
	return docxBlocksPlainText(c.Blocks)
}

// AddParagraph 向表格单元格末尾追加含指定文本的段落并返回段落指针
// 入参: text 段落初始文本（可为空）
// 返回: *WordParagraph 新追加的段落指针
func (c *WordTableCell) AddParagraph(text string) *WordParagraph {
	if c == nil {
		return nil
	}
	return docxAppendBlockParagraph(&c.Blocks, text)
}

// AddTable 向表格单元格末尾追加rows×cols嵌套子表并返回其指针
// 入参: rows 行数, cols 列数
// 返回: *WordTable 新追加的嵌套表格指针
func (c *WordTableCell) AddTable(rows, cols int) *WordTable {
	if c == nil {
		return nil
	}
	return docxAppendBlockTable(&c.Blocks, rows, cols)
}

// AddImage 向表格单元格末尾追加包含指定图像的段落并返回段落指针
// 入参: img 图像定义
// 返回: *WordParagraph 包含该图像的段落指针
func (c *WordTableCell) AddImage(img WordImage) *WordParagraph {
	if c == nil {
		return nil
	}
	return docxAppendBlockImage(&c.Blocks, img)
}

// Clear 清空表格单元格内的全部块级内容
// 返回: *WordTableCell 当前单元格指针用于链式调用
func (c *WordTableCell) Clear() *WordTableCell {
	if c == nil {
		return nil
	}
	c.Blocks = nil
	return c
}

// Text 返回页眉或页脚内全部块级内容的纯文本
// 返回: string 页眉或页脚纯文本
func (hf *WordHeaderFooter) Text() string {
	if hf == nil {
		return ""
	}
	return docxBlocksPlainText(hf.Blocks)
}

// AddParagraph 向页眉或页脚末尾追加含指定文本的段落并返回段落指针
// 入参: text 段落初始文本
// 返回: *WordParagraph 新追加的段落指针
func (hf *WordHeaderFooter) AddParagraph(text string) *WordParagraph {
	if hf == nil {
		return nil
	}
	return docxAppendBlockParagraph(&hf.Blocks, text)
}

// AddTable 向页眉或页脚末尾追加rows×cols表格并返回其指针
// 入参: rows 行数, cols 列数
// 返回: *WordTable 新追加的表格指针
func (hf *WordHeaderFooter) AddTable(rows, cols int) *WordTable {
	if hf == nil {
		return nil
	}
	return docxAppendBlockTable(&hf.Blocks, rows, cols)
}

// AddImage 向页眉或页脚末尾追加包含指定图像的段落并返回段落指针
// 入参: img 图像定义
// 返回: *WordParagraph 包含该图像的段落指针
func (hf *WordHeaderFooter) AddImage(img WordImage) *WordParagraph {
	if hf == nil {
		return nil
	}
	return docxAppendBlockImage(&hf.Blocks, img)
}

// Clear 清空页眉或页脚内的全部块级内容
// 返回: *WordHeaderFooter 当前页眉或页脚指针用于链式调用
func (hf *WordHeaderFooter) Clear() *WordHeaderFooter {
	if hf == nil {
		return nil
	}
	hf.Blocks = nil
	return hf
}

// SetPageSize 设置当前节的页面宽高（单位pt）与横向标志，宽高须为正有限值否则保持原值
// 入参: w 页面宽度pt, h 页面高度pt, landscape 是否横向页面
// 返回: *WordSection 当前节指针用于链式调用
func (s *WordSection) SetPageSize(w, h float64, landscape bool) *WordSection {
	if s == nil {
		return nil
	}
	if !docxStreamIsFinite(w) || !docxStreamIsFinite(h) || w <= 0 || h <= 0 {
		return s
	}
	s.PageWidth = w
	s.PageHeight = h
	s.Landscape = landscape
	return s
}

// SetMargins 设置当前节的上、右、下、左边距（单位pt）并同步置位HasMargins，边距须为非负有限值否则保持原值
// 入参: top 上边距pt, right 右边距pt, bottom 下边距pt, left 左边距pt
// 返回: *WordSection 当前节指针用于链式调用
func (s *WordSection) SetMargins(top, right, bottom, left float64) *WordSection {
	if s == nil {
		return nil
	}
	if !docxStreamIsFinite(top) || !docxStreamIsFinite(right) || !docxStreamIsFinite(bottom) || !docxStreamIsFinite(left) || top < 0 || right < 0 || bottom < 0 || left < 0 {
		return s
	}
	s.MarginTop = top
	s.MarginRight = right
	s.MarginBottom = bottom
	s.MarginLeft = left
	s.HasMargins = true
	return s
}

// SetColumns 设置当前节等宽多栏数量与栏间距（单位pt）
// 入参: count 分栏数（<=1恢复单栏）, space 栏间距pt
// 返回: *WordSection 当前节指针用于链式调用
func (s *WordSection) SetColumns(count int, space float64) *WordSection {
	if s == nil {
		return nil
	}
	if count <= 1 {
		s.Columns = nil
		return s
	}
	if space <= 0 {
		space = 36.0
	}
	s.Columns = &WordColumns{Count: count, Space: space, EqualWidth: true}
	return s
}

// SetPageNumber 设置当前节页码编号格式并在指定页眉或页脚位置插入PAGE页码域
// 入参: pos 放置位置（"footerCenter"/"footerLeft"/"footerRight"/"headerCenter"/"headerLeft"/"headerRight"，空串默认"footerCenter"）, format 编号格式（如"decimal"/"upperRoman"/"lowerRoman"，空串默认"decimal"）
// 返回: *WordSection 当前节指针用于链式调用
func (s *WordSection) SetPageNumber(pos, format string) *WordSection {
	if s == nil {
		return nil
	}
	if strings.TrimSpace(format) != "" {
		s.PageNumFormat = strings.TrimSpace(format)
	}
	low := strings.ToLower(strings.TrimSpace(pos))
	isHeader := strings.HasPrefix(low, "header") || strings.HasPrefix(low, "top")
	align := "center"
	if strings.Contains(low, "left") {
		align = "left"
	} else if strings.Contains(low, "right") {
		align = "right"
	}
	var slot **WordHeaderFooter
	if isHeader {
		slot = &s.Header
		s.headerUnlinked = false
	} else {
		slot = &s.Footer
		s.footerUnlinked = false
	}
	if *slot == nil {
		*slot = &WordHeaderFooter{}
	}
	p := (*slot).AddParagraph("")
	p.SetAlign(align)
	p.AddField("PAGE", docxFieldPageToken)
	return s
}

// RestoreHeaderLinkToPrevious 恢复当前节指定页眉槽与前一节的同前节链接（slot支持"default"/"first"/"even"/"all"）
// 入参: slot 页眉槽名称，空串按"default"处理
// 返回: *WordSection 当前节指针用于链式调用
func (s *WordSection) RestoreHeaderLinkToPrevious(slot string) *WordSection {
	if s == nil {
		return nil
	}
	if s.LinkToPrevious != nil && !*s.LinkToPrevious {
		s.headerUnlinked = true
		s.firstHeaderUnlinked = true
		s.evenHeaderUnlinked = true
		s.footerUnlinked = true
		s.firstFooterUnlinked = true
		s.evenFooterUnlinked = true
		s.LinkToPrevious = nil
	}
	switch strings.ToLower(strings.TrimSpace(slot)) {
	case "first":
		s.FirstHeader = nil
		s.firstHeaderUnlinked = false
	case "even":
		s.EvenHeader = nil
		s.evenHeaderUnlinked = false
	case "all":
		s.Header = nil
		s.FirstHeader = nil
		s.EvenHeader = nil
		s.headerUnlinked = false
		s.firstHeaderUnlinked = false
		s.evenHeaderUnlinked = false
	default:
		s.Header = nil
		s.headerUnlinked = false
	}
	return s
}

// RestoreFooterLinkToPrevious 恢复当前节指定页脚槽与前一节的同前节链接（slot支持"default"/"first"/"even"/"all"）
// 入参: slot 页脚槽名称，空串按"default"处理
// 返回: *WordSection 当前节指针用于链式调用
func (s *WordSection) RestoreFooterLinkToPrevious(slot string) *WordSection {
	if s == nil {
		return nil
	}
	if s.LinkToPrevious != nil && !*s.LinkToPrevious {
		s.headerUnlinked = true
		s.firstHeaderUnlinked = true
		s.evenHeaderUnlinked = true
		s.footerUnlinked = true
		s.firstFooterUnlinked = true
		s.evenFooterUnlinked = true
		s.LinkToPrevious = nil
	}
	switch strings.ToLower(strings.TrimSpace(slot)) {
	case "first":
		s.FirstFooter = nil
		s.firstFooterUnlinked = false
	case "even":
		s.EvenFooter = nil
		s.evenFooterUnlinked = false
	case "all":
		s.Footer = nil
		s.FirstFooter = nil
		s.EvenFooter = nil
		s.footerUnlinked = false
		s.firstFooterUnlinked = false
		s.evenFooterUnlinked = false
	default:
		s.Footer = nil
		s.footerUnlinked = false
	}
	return s
}

// SetWatermark 仅为当前节设置文字、平铺或图片水印（写时克隆独立页眉副本，不破坏其他节LinkToPrevious继承）
// 入参: opts 水印配置项
// 返回: *WordSection 当前节指针用于链式调用
func (s *WordSection) SetWatermark(opts WordWatermarkOptions) *WordSection {
	if s == nil || (opts.Image == nil && opts.Text == "") {
		return s
	}
	applySlot := func(slot **WordHeaderFooter) {
		var target *WordHeaderFooter
		if *slot != nil {
			target = docxCloneHeaderFooter(*slot)
			target.Blocks = docxStripWatermarkBlocks(target.Blocks)
		} else {
			target = &WordHeaderFooter{}
		}
		wmBlk := docxBuildWatermarkBlock(s, opts)
		target.Blocks = append([]WordBlock{wmBlk}, target.Blocks...)
		*slot = target
	}
	applySlot(&s.Header)
	if s.DifferentFirst || s.FirstHeader != nil {
		applySlot(&s.FirstHeader)
	}
	if s.DifferentOddEven || s.EvenHeader != nil {
		applySlot(&s.EvenHeader)
	}
	return s
}

// ClearWatermark 仅清除当前节页眉中的全部水印（写时隔离，不破坏其他节LinkToPrevious继承）
// 返回: *WordSection 当前节指针用于链式调用
func (s *WordSection) ClearWatermark() *WordSection {
	if s == nil {
		return nil
	}
	cleanSlot := func(slot **WordHeaderFooter) {
		if *slot == nil {
			return
		}
		cp := docxCloneHeaderFooter(*slot)
		cp.Blocks = docxStripWatermarkBlocks(cp.Blocks)
		*slot = cp
	}
	cleanSlot(&s.Header)
	cleanSlot(&s.FirstHeader)
	cleanSlot(&s.EvenHeader)
	return s
}

// Watermark 查询当前节页眉中生效的水印配置（未检测到返回nil）
// 返回: *WordWatermarkOptions 水印配置指针
func (s *WordSection) Watermark() *WordWatermarkOptions {
	if s == nil {
		return nil
	}
	for _, hf := range []*WordHeaderFooter{s.Header, s.FirstHeader, s.EvenHeader} {
		if hf != nil {
			if wm := docxParseWatermarkFromBlocks(hf.Blocks); wm != nil {
				return wm
			}
		}
	}
	return nil
}

// ConvertToText 将表格各行按指定分隔符转换为WordParagraph切片（自动跳过纵向续接合并格）
// 入参: sep 列分隔符（空串默认制表符"\t"）
// 返回: []WordParagraph 转换后的段落切片
func (t *WordTable) ConvertToText(sep string) []WordParagraph {
	if t == nil {
		return nil
	}
	if sep == "" {
		sep = "\t"
	}
	out := make([]WordParagraph, 0, len(t.Rows))
	for _, row := range t.Rows {
		parts := make([]string, 0, len(row.Cells))
		for _, cell := range row.Cells {
			if cell.VMergeContinue {
				continue
			}
			txt := strings.ReplaceAll(docxBlocksPlainText(cell.Blocks), "\n", " ")
			parts = append(parts, txt)
		}
		out = append(out, WordParagraph{Runs: []WordRun{{Text: strings.Join(parts, sep)}}})
	}
	return out
}

// SortRows 按指定逻辑列内容对表格数据行排序（自动跳过表头行，默认按Unicode Collation排序，支持升序/降序、数值、大小写、汉语拼音、中文笔画与码点选项）
// 入参: colIdx 0基排序列索引, opts 可选排序配置
// 返回: error 空表格或列索引越界错误
func (t *WordTable) SortRows(colIdx int, opts ...WordTableSortOptions) error {
	if t == nil {
		return ErrNilArgument
	}
	if colIdx < 0 {
		return fmt.Errorf("%w: col index %d", ErrOutOfRange, colIdx)
	}
	if len(t.Rows) <= 1 {
		return nil
	}
	var opt WordTableSortOptions
	if len(opts) > 0 {
		opt = opts[0]
	}
	startRow := 0
	for startRow < len(t.Rows) && t.Rows[startRow].IsHeader {
		startRow++
	}
	if opt.HasHeader && startRow == 0 {
		startRow = 1
	}
	if startRow >= len(t.Rows)-1 {
		return nil
	}
	cellTextAt := func(row WordTableRow, targetCol int) string {
		col := row.GridBefore
		for _, c := range row.Cells {
			sp := max(c.ColSpan, 1)
			if targetCol >= col && targetCol < col+sp {
				return strings.TrimSpace(docxBlocksPlainText(c.Blocks))
			}
			col += sp
		}
		return ""
	}
	dataRows := t.Rows[startRow:]
	rowHasVMergeCont := func(row WordTableRow) bool {
		for _, c := range row.Cells {
			if c.VMergeContinue {
				return true
			}
		}
		return false
	}
	if rowHasVMergeCont(dataRows[0]) {
		return fmt.Errorf("%w: cannot sort rows across vertical merge boundary", ErrInvalidArgument)
	}
	groups := make([][]WordTableRow, 0, len(dataRows))
	for _, r := range dataRows {
		if rowHasVMergeCont(r) && len(groups) > 0 {
			groups[len(groups)-1] = append(groups[len(groups)-1], r)
		} else {
			groups = append(groups, []WordTableRow{r})
		}
	}
	cmpText := func(a, b string) int {
		if opt.SortMode != "" || opt.Locale != "" {
			return docxCompareCollation(a, b, string(opt.SortMode), opt.Locale, opt.CaseSensitive)
		}
		return docxCompareCollation(a, b, string(WordSortUnicode), "", opt.CaseSensitive)
	}
	cmpCell := func(a, b string) int {
		if opt.Numeric {
			fa, okA := docxExtractCellNumeric(a)
			fb, okB := docxExtractCellNumeric(b)
			if okA && okB {
				if fa < fb {
					return -1
				}
				if fa > fb {
					return 1
				}
				return 0
			}
			if okA != okB {
				if okA {
					return -1
				}
				return 1
			}
		}
		return cmpText(a, b)
	}
	sort.SliceStable(groups, func(i, j int) bool {
		a := cellTextAt(groups[i][0], colIdx)
		b := cellTextAt(groups[j][0], colIdx)
		c := cmpCell(a, b)
		if opt.Descending {
			return c > 0
		}
		return c < 0
	})
	idx := 0
	for _, grp := range groups {
		for _, r := range grp {
			dataRows[idx] = r
			idx++
		}
	}
	t.sharedHBorders = nil
	t.sharedVBorders = nil
	docxComputeTableRowSpans(t)
	return nil
}

// SplitCell 将表格逻辑坐标(row,col)处的单元格拆分为rows×cols个子单元格（扣除原合并跨度、平衡GridBefore/GridAfter并清理旧修订）
// 入参: row 逻辑行索引, col 逻辑列索引, rows 目标拆分行数（>=1）, cols 目标拆分列数（>=1）
// 返回: error 参数空、越界或非法拆分数错误
func (t *WordTable) SplitCell(row, col, rows, cols int) error {
	if t == nil {
		return ErrNilArgument
	}
	if rows <= 0 || cols <= 0 {
		return fmt.Errorf("%w: split target (%d,%d) must be positive", ErrInvalidArgument, rows, cols)
	}
	if row < 0 || row >= len(t.Rows) || col < 0 {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	locate := func(rIdx, targetCol int) (int, int, bool) {
		c := t.Rows[rIdx].GridBefore
		for ci := range t.Rows[rIdx].Cells {
			sp := max(t.Rows[rIdx].Cells[ci].ColSpan, 1)
			if targetCol >= c && targetCol < c+sp {
				return ci, c, true
			}
			c += sp
		}
		return -1, 0, false
	}
	ci, startCol, ok := locate(row, col)
	if !ok {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	originRow := row
	for originRow > 0 && t.Rows[originRow].Cells[ci].VMergeContinue {
		prevCI, prevStart, pok := locate(originRow-1, startCol)
		if !pok {
			break
		}
		originRow--
		ci = prevCI
		startCol = prevStart
	}
	origCellSnap := docxCloneTableCell(t.Rows[originRow].Cells[ci])
	origColSpan := max(origCellSnap.ColSpan, 1)
	origRowSpan := max(origCellSnap.RowSpan, 1)
	actualSpanR := 1
	for rIdx := originRow + 1; rIdx < len(t.Rows); rIdx++ {
		nci, _, nok := locate(rIdx, startCol)
		if !nok || !t.Rows[rIdx].Cells[nci].VMergeContinue {
			break
		}
		actualSpanR++
	}
	if actualSpanR > origRowSpan {
		origRowSpan = actualSpanR
	}
	if originRow+origRowSpan > len(t.Rows) {
		origRowSpan = len(t.Rows) - originRow
	}
	if err := t.UnmergeCells(originRow, startCol); err != nil {
		return err
	}
	ci, startCol, ok = locate(originRow, startCol)
	if !ok {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	origCell := t.Rows[originRow].Cells[ci]
	origCell.Revision = nil
	origCell.CellRevision = nil
	origCell.Blocks = origCellSnap.Blocks
	totalSpanW := origCellSnap.Width
	if totalSpanW <= 0 && startCol+origColSpan <= len(t.ColWidths) {
		for k := 0; k < origColSpan; k++ {
			totalSpanW += t.ColWidths[startCol+k]
		}
	}
	finalColSpan := max(origColSpan, cols)
	if cols > origColSpan {
		extra := cols - origColSpan
		if len(t.ColWidths) > startCol {
			endIdx := min(startCol+origColSpan, len(t.ColWidths))
			origW := 0.0
			for k := startCol; k < endIdx; k++ {
				if t.ColWidths[k] > 0 {
					origW += t.ColWidths[k]
				} else {
					origW += 72.0
				}
			}
			if origW <= 0 {
				origW = 72.0 * float64(origColSpan)
			}
			partW := origW / float64(cols)
			newWidths := make([]float64, 0, len(t.ColWidths)+extra)
			newWidths = append(newWidths, t.ColWidths[:startCol]...)
			for k := 0; k < cols; k++ {
				newWidths = append(newWidths, partW)
			}
			newWidths = append(newWidths, t.ColWidths[endIdx:]...)
			t.ColWidths = newWidths
		}
		for ri := range t.Rows {
			if ri >= originRow && ri < originRow+origRowSpan {
				continue
			}
			if startCol < t.Rows[ri].GridBefore {
				t.Rows[ri].GridBefore += extra
				continue
			}
			rci, _, found := locate(ri, startCol)
			if found {
				t.Rows[ri].Cells[rci].ColSpan = max(t.Rows[ri].Cells[rci].ColSpan, 1) + extra
			} else {
				t.Rows[ri].GridAfter += extra
			}
		}
		subW := totalSpanW
		if subW > 0 {
			subW /= float64(cols)
		}
		for ri := originRow; ri < originRow+origRowSpan; ri++ {
			rci, _, found := locate(ri, startCol)
			if !found {
				continue
			}
			endCI := rci
			covered := 0
			for endCI < len(t.Rows[ri].Cells) && covered < origColSpan {
				covered += max(t.Rows[ri].Cells[endCI].ColSpan, 1)
				endCI++
			}
			subCells := make([]WordTableCell, cols)
			for k := 0; k < cols; k++ {
				nc := docxCloneTableCell(origCell)
				nc.ColSpan = 1
				nc.RowSpan = 1
				nc.VMergeContinue = false
				nc.Revision = nil
				nc.CellRevision = nil
				nc.Width = subW
				if ri != originRow || k > 0 {
					nc.Blocks = nil
				}
				subCells[k] = nc
			}
			rc := t.Rows[ri].Cells
			updated := make([]WordTableCell, 0, len(rc)-(endCI-rci)+cols)
			updated = append(updated, rc[:rci]...)
			updated = append(updated, subCells...)
			updated = append(updated, rc[endCI:]...)
			t.Rows[ri].Cells = updated
		}
	} else if cols < origColSpan {
		baseSpan := origColSpan / cols
		remSpan := origColSpan % cols
		for ri := originRow; ri < originRow+origRowSpan; ri++ {
			rci, _, found := locate(ri, startCol)
			if !found {
				continue
			}
			endCI := rci
			covered := 0
			for endCI < len(t.Rows[ri].Cells) && covered < origColSpan {
				covered += max(t.Rows[ri].Cells[endCI].ColSpan, 1)
				endCI++
			}
			subCells := make([]WordTableCell, cols)
			for k := 0; k < cols; k++ {
				sp := baseSpan
				if k < remSpan {
					sp++
				}
				nc := docxCloneTableCell(origCell)
				nc.ColSpan = sp
				nc.RowSpan = 1
				nc.VMergeContinue = false
				nc.Revision = nil
				nc.CellRevision = nil
				if totalSpanW > 0 {
					nc.Width = totalSpanW * float64(sp) / float64(origColSpan)
				}
				if ri != originRow || k > 0 {
					nc.Blocks = nil
				}
				subCells[k] = nc
			}
			rc := t.Rows[ri].Cells
			updated := make([]WordTableCell, 0, len(rc)-(endCI-rci)+cols)
			updated = append(updated, rc[:rci]...)
			updated = append(updated, subCells...)
			updated = append(updated, rc[endCI:]...)
			t.Rows[ri].Cells = updated
		}
	} else {
		for ri := originRow; ri < originRow+origRowSpan; ri++ {
			cPos := t.Rows[ri].GridBefore
			for idx := range t.Rows[ri].Cells {
				sp := max(t.Rows[ri].Cells[idx].ColSpan, 1)
				if cPos >= startCol && cPos < startCol+origColSpan {
					t.Rows[ri].Cells[idx].VMergeContinue = false
					t.Rows[ri].Cells[idx].Revision = nil
					t.Rows[ri].Cells[idx].CellRevision = nil
					if ri == originRow && cPos == startCol {
						t.Rows[ri].Cells[idx].Blocks = origCell.Blocks
					}
				}
				cPos += sp
			}
		}
	}
	if rows > origRowSpan {
		extraRows := rows - origRowSpan
		tmplRowIdx := originRow + origRowSpan - 1
		for k := 0; k < extraRows; k++ {
			newRow := WordTableRow{
				GridBefore: t.Rows[tmplRowIdx].GridBefore,
				GridAfter:  t.Rows[tmplRowIdx].GridAfter,
				Cells:      make([]WordTableCell, len(t.Rows[tmplRowIdx].Cells)),
			}
			cPos := t.Rows[tmplRowIdx].GridBefore
			for idx, srcC := range t.Rows[tmplRowIdx].Cells {
				sp := max(srcC.ColSpan, 1)
				nc := docxCloneTableCell(srcC)
				nc.Blocks = nil
				nc.RowSpan = 1
				nc.Revision = nil
				nc.CellRevision = nil
				if cPos >= startCol && cPos < startCol+finalColSpan {
					nc.VMergeContinue = false
				} else {
					nc.VMergeContinue = true
				}
				newRow.Cells[idx] = nc
				cPos += sp
			}
			insPos := originRow + origRowSpan + k
			t.Rows = append(t.Rows, WordTableRow{})
			copy(t.Rows[insPos+1:], t.Rows[insPos:])
			t.Rows[insPos] = newRow
		}
	} else if rows < origRowSpan {
		baseR := origRowSpan / rows
		remR := origRowSpan % rows
		cur := originRow
		for seg := 0; seg < rows; seg++ {
			segH := baseR
			if seg < remR {
				segH++
			}
			for off := 0; off < segH && cur+off < len(t.Rows); off++ {
				ri := cur + off
				cPos := t.Rows[ri].GridBefore
				for idx := range t.Rows[ri].Cells {
					sp := max(t.Rows[ri].Cells[idx].ColSpan, 1)
					if cPos >= startCol && cPos < startCol+finalColSpan {
						t.Rows[ri].Cells[idx].VMergeContinue = off > 0
						if off > 0 {
							t.Rows[ri].Cells[idx].Blocks = nil
						}
					}
					cPos += sp
				}
			}
			cur += segH
		}
	}
	t.sharedHBorders = nil
	t.sharedVBorders = nil
	docxComputeTableRowSpans(t)
	return nil
}

// SetBorders 统一设置表格上/右/下/左/内横/内竖六条边框并同步标记ExplicitBorders
// 入参: b 6元素边框描边数组（索引顺序: 0上、1右、2下、3左、4内横、5内竖）
// 返回: *WordTable 当前表格指针用于链式调用
func (t *WordTable) SetBorders(b [6]*SceneStroke) *WordTable {
	if t == nil {
		return nil
	}
	for i := 0; i < 6; i++ {
		t.Borders[i] = cloneSceneStrokePtr(b[i])
		t.ExplicitBorders[i] = true
		if b[i] == nil {
			t.BorderStyles[i] = "none"
		} else if t.BorderStyles[i] == "" || t.BorderStyles[i] == "none" {
			t.BorderStyles[i] = "single"
		}
	}
	t.sharedHBorders = nil
	t.sharedVBorders = nil
	return t
}

// SetStyle 设置表格应用的表格样式ID
// 入参: styleID 表格样式ID
// 返回: *WordTable 当前表格指针用于链式调用
func (t *WordTable) SetStyle(styleID string) *WordTable {
	if t == nil {
		return nil
	}
	t.StyleID = styleID
	return t
}

// SetColWidths 设置表格列宽（单位pt）并同步更新各行单元格宽度
// 入参: widths 各列宽度切片，单位pt
// 返回: *WordTable 当前表格指针用于链式调用
func (t *WordTable) SetColWidths(widths []float64) *WordTable {
	if t == nil {
		return nil
	}
	t.ColWidths = append([]float64(nil), widths...)
	for ri := range t.Rows {
		col := t.Rows[ri].GridBefore
		for ci := range t.Rows[ri].Cells {
			sp := max(t.Rows[ri].Cells[ci].ColSpan, 1)
			w := 0.0
			for k := 0; k < sp && col+k < len(widths); k++ {
				w += widths[col+k]
			}
			if w > 0 {
				t.Rows[ri].Cells[ci].Width = w
				t.Rows[ri].Cells[ci].WidthType = "dxa"
			}
			col += sp
		}
	}
	t.sharedHBorders = nil
	t.sharedVBorders = nil
	return t
}

// SetCode 更新域指令代码并同步写回底层Run
// 入参: code 新域指令代码
func (f *WordField) SetCode(code string) {
	if f == nil {
		return
	}
	f.Code = strings.TrimSpace(code)
	if f.Run != nil {
		f.Run.FieldInstr = f.Code
	}
}

// SetResult 更新域缓存显示结果并同步写回底层Run
// 入参: result 新显示文本
func (f *WordField) SetResult(result string) {
	if f == nil {
		return
	}
	f.Result = result
	if f.Run != nil {
		f.Run.Text = result
	}
}

// SetLocked 设置域锁定状态并同步写回底层Run
// 入参: locked 是否锁定
func (f *WordField) SetLocked(locked bool) {
	if f == nil {
		return
	}
	f.Locked = locked
	if f.Run != nil {
		f.Run.FieldLocked = locked
	}
}

// SetDirty 设置域脏标记状态并同步写回底层Run
// 入参: dirty 是否待更新
func (f *WordField) SetDirty(dirty bool) {
	if f == nil {
		return
	}
	f.Dirty = dirty
	if f.Run != nil {
		f.Run.FieldDirty = dirty
	}
}

// Update 求值并刷新当前单个WordField结果（锁定域直接跳过，刷新后清除Dirty标志）
// 入参: opts 可选布局ReaderOption
// 返回: error 空指针或刷新错误
func (f *WordField) Update(opts ...ReaderOption) error {
	return f.UpdateContext(context.Background(), opts...)
}

// UpdateContext 携带上下文求值并刷新当前单个WordField结果（锁定域直接跳过，刷新后清除Dirty标志）
// 入参: ctx 控制取消或超时的上下文, opts 可选布局ReaderOption
// 返回: error 空指针、取消或刷新错误
func (f *WordField) UpdateContext(ctx context.Context, opts ...ReaderOption) error {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if f == nil || f.Run == nil {
		return ErrNilArgument
	}
	if f.Locked || f.Run.FieldLocked {
		return nil
	}
	instr := strings.TrimSpace(f.Run.FieldInstr)
	if instr == "" {
		return nil
	}
	fp := docxParseFieldInstruction(instr)
	now := time.Now()
	if f.Doc != nil && f.Doc.FieldClock != nil {
		now = f.Doc.FieldClock()
	}
	fmtSw := f.Run.FieldFormat
	if fmtSw == "" {
		fmtSw = fp.switches[`\*`]
	}
	updated := false
	res := f.Run.Text
	switch fp.cmd {
	case "DATE":
		res = docxFormatFieldText(docxFormatDateFieldAt(now, "", fp.switches[`\@`], false), fmtSw)
		updated = true
	case "TIME":
		res = docxFormatFieldText(docxFormatDateFieldAt(now, "", fp.switches[`\@`], true), fmtSw)
		updated = true
	case "AUTHOR":
		if f.Doc != nil {
			res = docxFormatFieldText(f.Doc.Properties.Creator, fmtSw)
			updated = true
		}
	case "TITLE":
		if f.Doc != nil {
			res = docxFormatFieldText(f.Doc.Properties.Title, fmtSw)
			updated = true
		}
	case "SUBJECT":
		if f.Doc != nil {
			res = docxFormatFieldText(f.Doc.Properties.Subject, fmtSw)
			updated = true
		}
	case "KEYWORDS":
		if f.Doc != nil {
			res = docxFormatFieldText(f.Doc.Properties.Keywords, fmtSw)
			updated = true
		}
	case "COMMENTS":
		if f.Doc != nil {
			res = docxFormatFieldText(f.Doc.Properties.Description, fmtSw)
			updated = true
		}
	case "LASTSAVEDBY":
		if f.Doc != nil {
			res = docxFormatFieldText(f.Doc.Properties.LastModifiedBy, fmtSw)
			updated = true
		}
	case "DOCVARIABLE":
		if f.Doc != nil && len(fp.args) > 0 {
			vname := strings.TrimSpace(strings.Join(fp.args, " "))
			if f.Doc.DocVars != nil {
				if v, ok := f.Doc.DocVars[vname]; ok {
					res = docxFormatFieldText(v, fmtSw)
					updated = true
				} else {
					for k, v2 := range f.Doc.DocVars {
						if strings.EqualFold(strings.TrimSpace(k), vname) {
							res = docxFormatFieldText(v2, fmtSw)
							updated = true
							break
						}
					}
				}
			}
			if !updated {
				res = ""
				updated = true
			}
		}
	case "DOCPROPERTY":
		if f.Doc != nil && len(fp.args) > 0 {
			if v, ok := docxEvalDocProperty(f.Doc.Properties, strings.Join(fp.args, " ")); ok {
				res = docxFormatFieldText(v, fmtSw)
				updated = true
			}
		}
	case "REF":
		if f.Doc != nil && len(fp.args) > 0 {
			_, wantN := fp.switches[`\n`]
			_, wantR := fp.switches[`\r`]
			_, wantW := fp.switches[`\w`]
			_, wantP := fp.switches[`\p`]
			_, wantF := fp.switches[`\f`]
			_, wantT := fp.switches[`\t`]
			if !wantN && !wantR && !wantW && !wantP && !wantF && !wantT {
				if txt, err := f.Doc.BookmarkText(fp.args[0]); err == nil {
					res = docxFormatFieldText(txt, fmtSw)
					updated = true
				}
			}
		}
	case "CITATION":
		if f.Doc != nil && len(fp.args) > 0 {
			if src := f.Doc.FindSource(fp.args[0]); src != nil {
				res = docxFormatFieldText(docxFormatSourceCitation(src), fmtSw)
				updated = true
			}
		}
	case "NUMWORDS":
		if f.Doc != nil {
			words, _ := docxCountDocWordsAndChars(f.Doc)
			res = docxFormatFieldNumberWithPic(words, fp.switches[`\#`], fmtSw, "")
			updated = true
		}
	case "NUMCHARS":
		if f.Doc != nil {
			_, chars := docxCountDocWordsAndChars(f.Doc)
			res = docxFormatFieldNumberWithPic(chars, fp.switches[`\#`], fmtSw, "")
			updated = true
		}
	}
	if updated {
		f.Run.Text = res
		f.Run.FieldDirty = false
		f.Result = res
		f.Dirty = false
		return nil
	}
	if f.Doc != nil {
		tmpDoc := docxCloneDocument(f.Doc)
		cloneRun, clonePara, runIdx := docxFindRunInClone(f.Doc, tmpDoc, f.Run)
		if err := tmpDoc.UpdateFieldsContext(ctx, opts...); err != nil {
			return err
		}
		if clonePara != nil && runIdx >= 0 && runIdx < len(clonePara.Runs) {
			if len(f.Run.IfTrueRuns) > 0 || len(f.Run.IfFalseRuns) > 0 {
				span := clonePara.Runs[runIdx].fieldResultLen
				if span <= 0 {
					span = 1
				}
				var sb strings.Builder
				for k := runIdx; k < runIdx+span && k < len(clonePara.Runs); k++ {
					sb.WriteString(clonePara.Runs[k].Text)
				}
				f.Run.Text = sb.String()
			} else {
				f.Run.Text = clonePara.Runs[runIdx].Text
			}
			f.Run.FieldDirty = false
		} else if cloneRun != nil {
			f.Run.Text = cloneRun.Text
			f.Run.FieldDirty = false
		}
		f.Result = f.Run.Text
		f.Dirty = f.Run.FieldDirty
	}
	return nil
}

// Unlink 将当前域固化为静态纯文本并清除全部域指令与分支元数据
// 返回: error 空指针错误
func (f *WordField) Unlink() error {
	if f == nil || f.Run == nil {
		return ErrNilArgument
	}
	f.Run.FieldInstr = ""
	f.Run.FieldFormat = ""
	f.Run.FieldLocked = false
	f.Run.FieldDirty = false
	f.Run.IfTrueRuns = nil
	f.Run.IfFalseRuns = nil
	f.Run.fieldResultLen = 0
	f.Run.tocFieldRole = ""
	f.Code = ""
	f.Locked = false
	f.Dirty = false
	return nil
}

// Update 原地更新当前WordHyperlink所覆盖Run切片的目标URI、锚点、提示文本、目标框架与显示文本
// 入参: update 更新后的超链接属性（非空字段生效）
// 返回: error 空指针错误
func (h *WordHyperlink) Update(update WordHyperlink) error {
	if h == nil || (h.Paragraph == nil && h.sdt == nil) {
		return ErrNilArgument
	}
	var runs []WordRun
	if h.sdt != nil {
		runs = h.sdt.Runs
	} else {
		runs = h.Paragraph.Runs
	}
	if h.RunStart < 0 || h.RunEnd < h.RunStart || h.RunEnd >= len(runs) {
		return ErrOutOfRange
	}
	for i := h.RunStart; i <= h.RunEnd; i++ {
		if update.URI != "" && update.Anchor != "" {
			runs[i].LinkURI = update.URI
			runs[i].LinkAnchor = update.Anchor
		} else if update.URI != "" {
			if strings.HasPrefix(update.URI, "#") {
				anc := strings.TrimPrefix(update.URI, "#")
				runs[i].LinkURI = update.URI
				runs[i].LinkAnchor = anc
			} else {
				runs[i].LinkURI = update.URI
				runs[i].LinkAnchor = ""
			}
		} else if update.Anchor != "" {
			runs[i].LinkAnchor = update.Anchor
			runs[i].LinkURI = "#" + update.Anchor
		}
		if update.Tooltip != "" {
			runs[i].LinkTooltip = update.Tooltip
		}
		if update.TargetFrame != "" {
			runs[i].LinkTargetFrame = update.TargetFrame
		}
	}
	if update.Text != "" {
		runs[h.RunStart].Text = update.Text
		for i := h.RunStart + 1; i <= h.RunEnd; i++ {
			runs[i].Text = ""
		}
		h.Text = update.Text
	}
	if update.URI != "" && update.Anchor != "" {
		h.URI = update.URI
		h.Anchor = update.Anchor
	} else if update.URI != "" {
		if strings.HasPrefix(update.URI, "#") {
			h.URI = update.URI
			h.Anchor = strings.TrimPrefix(update.URI, "#")
		} else {
			h.URI = update.URI
			h.Anchor = ""
		}
	} else if update.Anchor != "" {
		h.Anchor = update.Anchor
		h.URI = "#" + update.Anchor
	}
	if update.Tooltip != "" {
		h.Tooltip = update.Tooltip
	}
	if update.TargetFrame != "" {
		h.TargetFrame = update.TargetFrame
	}
	return nil
}

// resolveBlockContainer 解析当前WordRange对应的底层块切片指针与合法起止闭区间索引
// 返回: *[]WordBlock 块切片指针, int 起始索引, int 结束索引（含）, bool 是否为块级选区
func (rg *WordRange) resolveBlockContainer() (*[]WordBlock, int, int, bool) {
	if rg == nil {
		return nil, -1, -1, false
	}
	if rg.container != nil {
		s := rg.StartBlock
		e := rg.EndBlock
		n := len(*rg.container)
		if n == 0 {
			return rg.container, 0, -1, true
		}
		if s < 0 {
			s = 0
		}
		if e < 0 || e >= n {
			e = n - 1
		}
		if s > e {
			return rg.container, s, e, true
		}
		return rg.container, s, e, true
	}
	if rg.Doc != nil && rg.SectionIndex >= 0 && rg.SectionIndex < len(rg.Doc.Sections) && rg.Doc.Sections[rg.SectionIndex] != nil {
		blks := &rg.Doc.Sections[rg.SectionIndex].Blocks
		n := len(*blks)
		if n == 0 {
			return blks, 0, -1, true
		}
		s := rg.StartBlock
		e := rg.EndBlock
		if s < 0 {
			s = 0
		}
		if e < 0 || e >= n {
			e = n - 1
		}
		return blks, s, e, true
	}
	return nil, -1, -1, false
}

// resolveParagraphs 收集当前WordRange覆盖的全部有序段落指针切片
// 返回: []*WordParagraph 选区覆盖的段落切片
func (rg *WordRange) resolveParagraphs() []*WordParagraph {
	if rg == nil {
		return nil
	}
	if rg.Table != nil && rg.StartRow >= 0 {
		var out []*WordParagraph
		r1 := rg.EndRow
		if r1 < rg.StartRow {
			r1 = rg.StartRow
		}
		c1 := rg.EndCol
		if c1 < rg.StartCol {
			c1 = rg.StartCol
		}
		seen := make(map[*WordTableCell]bool)
		for r := rg.StartRow; r <= r1; r++ {
			for c := rg.StartCol; c <= c1; c++ {
				cell := rg.Table.Cell(r, c)
				if cell == nil || seen[cell] {
					continue
				}
				seen[cell] = true
				for bi := range cell.Blocks {
					if cell.Blocks[bi].Paragraph != nil {
						out = append(out, cell.Blocks[bi].Paragraph)
					}
				}
			}
		}
		return out
	}
	if rg.StartPara != nil {
		endP := rg.EndPara
		if endP == nil || endP == rg.StartPara {
			return []*WordParagraph{rg.StartPara}
		}
		if rg.Doc != nil {
			all := docxCollectOrderedBodyParas(rg.Doc)
			si, ei := -1, -1
			for i, p := range all {
				if p == rg.StartPara && si < 0 {
					si = i
				}
				if p == endP {
					ei = i
				}
			}
			if si >= 0 && ei >= si {
				return all[si : ei+1]
			}
		}
		return []*WordParagraph{rg.StartPara, endP}
	}
	if blks, s, e, ok := rg.resolveBlockContainer(); ok && s >= 0 && e >= s && e < len(*blks) {
		var out []*WordParagraph
		var walk func(list []WordBlock)
		walk = func(list []WordBlock) {
			for i := range list {
				if list[i].Paragraph != nil {
					out = append(out, list[i].Paragraph)
				}
				if list[i].Table != nil {
					for ri := range list[i].Table.Rows {
						for ci := range list[i].Table.Rows[ri].Cells {
							walk(list[i].Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				}
				if list[i].SDT != nil {
					walk(list[i].SDT.Blocks)
				}
			}
		}
		walk((*blks)[s : e+1])
		return out
	}
	if rg.Doc != nil && rg.SectionIndex < 0 {
		return docxCollectOrderedBodyParas(rg.Doc)
	}
	return nil
}

// Text 返回选区覆盖范围内的纯文本内容（自动忽略已删除修订文本）
// 返回: string 选区纯文本
func (rg *WordRange) Text() string {
	if rg == nil {
		return ""
	}
	if rg.Table != nil && rg.StartRow >= 0 {
		r1 := max(rg.EndRow, rg.StartRow)
		c1 := max(rg.EndCol, rg.StartCol)
		var rows []string
		for r := rg.StartRow; r <= r1; r++ {
			var cols []string
			for c := rg.StartCol; c <= c1; c++ {
				if cell := rg.Table.Cell(r, c); cell != nil {
					cols = append(cols, docxBlocksPlainText(cell.Blocks))
				}
			}
			rows = append(rows, strings.Join(cols, "\t"))
		}
		return strings.Join(rows, "\n")
	}
	if rg.StartPara != nil {
		endP := rg.EndPara
		if endP == nil || endP == rg.StartPara {
			txt, _ := docxParaVisibleTextAndRunMap(rg.StartPara)
			rs := []rune(txt)
			s := max(0, min(rg.StartOffset, len(rs)))
			e := rg.EndOffset
			if e < 0 || e > len(rs) {
				e = len(rs)
			}
			if e < s {
				e = s
			}
			return string(rs[s:e])
		}
		paras := rg.resolveParagraphs()
		var parts []string
		for idx, p := range paras {
			txt, _ := docxParaVisibleTextAndRunMap(p)
			rs := []rune(txt)
			if idx == 0 {
				s := max(0, min(rg.StartOffset, len(rs)))
				parts = append(parts, string(rs[s:]))
			} else if idx == len(paras)-1 {
				e := rg.EndOffset
				if e < 0 || e > len(rs) {
					e = len(rs)
				}
				parts = append(parts, string(rs[:e]))
			} else {
				parts = append(parts, txt)
			}
		}
		return strings.Join(parts, "\n")
	}
	if blks, s, e, ok := rg.resolveBlockContainer(); ok && s >= 0 && e >= s && e < len(*blks) {
		return docxBlocksPlainText((*blks)[s : e+1])
	}
	if rg.Doc != nil && rg.SectionIndex < 0 {
		return rg.Doc.PlainText()
	}
	return ""
}

// SetText 将当前选区内容替换为指定文本（开启TrackRevisions时自动生成w:del/w:ins修订痕迹）
// 入参: text 目标替换文本
// 返回: error 参数或定位错误
func (rg *WordRange) SetText(text string) error {
	if rg == nil {
		return ErrNilArgument
	}
	tracked := rg.Doc != nil && rg.Doc.TrackRevisions
	author, date := "", ""
	nextID := 1
	if tracked {
		author, date = docxDefaultRevisionAuthor(rg.Doc)
		nextID = docxNextRevisionID(rg.Doc)
	}
	if rg.Table != nil && rg.StartRow >= 0 {
		cell := rg.Table.Cell(rg.StartRow, rg.StartCol)
		if cell == nil {
			return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, rg.StartRow, rg.StartCol)
		}
		if tracked {
			var firstPara *WordParagraph
			for bi := range cell.Blocks {
				if cell.Blocks[bi].Paragraph != nil {
					firstPara = cell.Blocks[bi].Paragraph
					break
				}
			}
			if firstPara == nil {
				for bi := range cell.Blocks {
					if cell.Blocks[bi].SDT != nil {
						for sbi := range cell.Blocks[bi].SDT.Blocks {
							if cell.Blocks[bi].SDT.Blocks[sbi].Paragraph != nil {
								firstPara = cell.Blocks[bi].SDT.Blocks[sbi].Paragraph
								break
							}
						}
					}
					if firstPara != nil {
						break
					}
				}
			}
			var baseRun WordRun
			if firstPara != nil {
				picked := false
				for _, r := range firstPara.Runs {
					if r.Revision != nil && strings.EqualFold(strings.TrimSpace(r.Revision.Type), "del") {
						continue
					}
					baseRun = docxCloneRunTextStyleTemplate(r)
					picked = true
					break
				}
				if !picked && len(firstPara.Runs) > 0 {
					baseRun = docxCloneRunTextStyleTemplate(firstPara.Runs[0])
					picked = true
				}
				if !picked && firstPara.MarkRun != nil {
					baseRun = docxCloneRunTextStyleTemplate(*firstPara.MarkRun)
				}
			}
			canInPlace := len(cell.Blocks) == 1 && cell.Blocks[0].Paragraph != nil && cell.Blocks[0].Paragraph.MathPara == nil
			if canInPlace {
				for _, r := range cell.Blocks[0].Paragraph.Runs {
					if r.SDT != nil {
						canInPlace = false
						break
					}
				}
			}
			if canInPlace {
				p := cell.Blocks[0].Paragraph
				delID := nextID
				nextID++
				for i := range p.Runs {
					if p.Runs[i].Revision != nil {
						rt := strings.ToLower(strings.TrimSpace(p.Runs[i].Revision.Type))
						if rt == "del" || rt == "movefrom" {
							continue
						}
						p.Runs[i].outerRevisions = append(p.Runs[i].outerRevisions, p.Runs[i].Revision)
					}
					p.Runs[i].Revision = &WordRevision{Type: "del", ID: delID, Author: author, Date: date}
				}
				if text != "" {
					insID := nextID
					nextID++
					insRun := baseRun
					insRun.Text = text
					insRun.Revision = &WordRevision{Type: "ins", ID: insID, Author: author, Date: date}
					p.Runs = append(p.Runs, insRun)
				}
				return nil
			}
			var np *WordParagraph
			if firstPara != nil {
				np = docxCloneParagraph(firstPara)
				np.Runs = nil
				np.MathPara = nil
				np.Bookmarks = nil
				np.CommentIDs = nil
				np.EditableRanges = nil
				np.Revision = nil
				np.MarkRun = nil
			} else {
				np = &WordParagraph{}
			}
			hadBlocks := len(cell.Blocks) > 0
			for bi := range cell.Blocks {
				docxMarkBlockRevision(&cell.Blocks[bi], "del", author, date, &nextID)
			}
			if text != "" {
				insID := nextID
				nextID++
				insRun := baseRun
				insRun.Text = text
				insRun.Revision = &WordRevision{Type: "ins", ID: insID, Author: author, Date: date}
				np.Runs = []WordRun{insRun}
			}
			if hadBlocks {
				markID := nextID
				nextID++
				np.MarkRun = &WordRun{Revision: &WordRevision{Type: "ins", ID: markID, Author: author, Date: date}}
			}
			cell.Blocks = append(cell.Blocks, WordBlock{Kind: "paragraph", Paragraph: np})
			return nil
		}
		return rg.Table.SetCellText(rg.StartRow, rg.StartCol, text)
	}
	if rg.StartPara != nil {
		endP := rg.EndPara
		if endP == nil || endP == rg.StartPara {
			txt, _ := docxParaVisibleTextAndRunMap(rg.StartPara)
			total := len([]rune(txt))
			s := max(0, min(rg.StartOffset, total))
			e := rg.EndOffset
			if e < 0 || e > total {
				e = total
			}
			if e < s {
				e = s
			}
			rsIdx, reIdx, err := docxSplitParaRunsAtRuneOffsets(rg.StartPara, s, e)
			if err != nil {
				return err
			}
			var tmpl WordRun
			if rsIdx < len(rg.StartPara.Runs) {
				tmpl = docxCloneRunTextStyleTemplate(rg.StartPara.Runs[rsIdx])
			} else if rsIdx > 0 {
				tmpl = docxCloneRunTextStyleTemplate(rg.StartPara.Runs[rsIdx-1])
			}
			tmpl.Text = text
			if tracked {
				delID := nextID
				nextID++
				for i := rsIdx; i < reIdx; i++ {
					rg.StartPara.Runs[i].Revision = &WordRevision{Type: "del", ID: delID, Author: author, Date: date}
				}
				if text != "" {
					insID := nextID
					nextID++
					tmpl.Revision = &WordRevision{Type: "ins", ID: insID, Author: author, Date: date}
					next := make([]WordRun, 0, len(rg.StartPara.Runs)+1)
					next = append(next, rg.StartPara.Runs[:reIdx]...)
					next = append(next, tmpl)
					next = append(next, rg.StartPara.Runs[reIdx:]...)
					rg.StartPara.Runs = next
				}
			} else {
				var rep []WordRun
				if text != "" {
					rep = []WordRun{tmpl}
				}
				next := make([]WordRun, 0, len(rg.StartPara.Runs)-(reIdx-rsIdx)+len(rep))
				next = append(next, rg.StartPara.Runs[:rsIdx]...)
				next = append(next, rep...)
				next = append(next, rg.StartPara.Runs[reIdx:]...)
				rg.StartPara.Runs = next
			}
			rg.StartOffset = s
			rg.EndOffset = s + len([]rune(text))
			return nil
		}
		if err := rg.Delete(); err != nil {
			return err
		}
		rg.EndPara = rg.StartPara
		rg.EndOffset = rg.StartOffset
		return rg.SetText(text)
	}
	blks, s, e, ok := rg.resolveBlockContainer()
	if !ok {
		return fmt.Errorf("%w: range has no target", ErrInvalidArgument)
	}
	if s < 0 || e < s || e >= len(*blks) {
		np := WordBlock{Kind: "paragraph", Paragraph: &WordParagraph{Runs: []WordRun{{Text: text}}}}
		if tracked {
			docxMarkBlockRevision(&np, "ins", author, date, &nextID)
		}
		*blks = append(*blks, np)
		rg.StartBlock = len(*blks) - 1
		rg.EndBlock = rg.StartBlock
		return nil
	}
	np := WordBlock{Kind: "paragraph", Paragraph: &WordParagraph{Runs: []WordRun{{Text: text}}}}
	if tracked {
		for i := s; i <= e; i++ {
			docxMarkBlockRevision(&(*blks)[i], "del", author, date, &nextID)
		}
		docxMarkBlockRevision(&np, "ins", author, date, &nextID)
		next := make([]WordBlock, 0, len(*blks)+1)
		next = append(next, (*blks)[:e+1]...)
		next = append(next, np)
		next = append(next, (*blks)[e+1:]...)
		*blks = next
		rg.StartBlock = e + 1
		rg.EndBlock = e + 1
		return nil
	}
	next := make([]WordBlock, 0, len(*blks)-(e-s))
	next = append(next, (*blks)[:s]...)
	next = append(next, np)
	next = append(next, (*blks)[e+1:]...)
	*blks = next
	rg.StartBlock = s
	rg.EndBlock = s
	return nil
}

// Delete 删除当前选区覆盖的内容（开启TrackRevisions时自动转为w:del留痕而不物理销毁）
// 返回: error 参数或定位错误
func (rg *WordRange) Delete() error {
	if rg == nil {
		return ErrNilArgument
	}
	tracked := rg.Doc != nil && rg.Doc.TrackRevisions
	author, date := "", ""
	nextID := 1
	if tracked {
		author, date = docxDefaultRevisionAuthor(rg.Doc)
		nextID = docxNextRevisionID(rg.Doc)
	}
	if rg.Table != nil && rg.StartRow >= 0 {
		r1 := max(rg.EndRow, rg.StartRow)
		c1 := max(rg.EndCol, rg.StartCol)
		seen := make(map[*WordTableCell]bool)
		for r := rg.StartRow; r <= r1; r++ {
			for c := rg.StartCol; c <= c1; c++ {
				cell := rg.Table.Cell(r, c)
				if cell == nil || seen[cell] {
					continue
				}
				seen[cell] = true
				if tracked {
					for bi := range cell.Blocks {
						docxMarkBlockRevision(&cell.Blocks[bi], "del", author, date, &nextID)
					}
				} else {
					cell.Blocks = nil
				}
			}
		}
		if !tracked && rg.Doc != nil {
			rg.Doc.SDTs = docxCollectAllSDTs(rg.Doc)
		}
		return nil
	}
	if rg.StartPara != nil {
		endP := rg.EndPara
		if endP == nil || endP == rg.StartPara {
			return rg.SetText("")
		}
		paras := rg.resolveParagraphs()
		if len(paras) == 0 {
			return nil
		}
		first := paras[0]
		last := paras[len(paras)-1]
		firstTxt, _ := docxParaVisibleTextAndRunMap(first)
		firstLen := len([]rune(firstTxt))
		s := max(0, min(rg.StartOffset, firstLen))
		lastTxt, _ := docxParaVisibleTextAndRunMap(last)
		lastLen := len([]rune(lastTxt))
		e := rg.EndOffset
		if e < 0 || e > lastLen {
			e = lastLen
		}
		fs, fe, err := docxSplitParaRunsAtRuneOffsets(first, s, firstLen)
		if err != nil {
			return err
		}
		ls, le, err := docxSplitParaRunsAtRuneOffsets(last, 0, e)
		if err != nil {
			return err
		}
		if tracked {
			delID := nextID
			nextID++
			for i := fs; i < fe; i++ {
				first.Runs[i].Revision = &WordRevision{Type: "del", ID: delID, Author: author, Date: date}
			}
			if first.MarkRun == nil {
				first.MarkRun = &WordRun{}
			}
			first.MarkRun.Revision = &WordRevision{Type: "del", ID: delID, Author: author, Date: date}
			for k := 1; k < len(paras)-1; k++ {
				blk := WordBlock{Kind: "paragraph", Paragraph: paras[k]}
				docxMarkBlockRevision(&blk, "del", author, date, &nextID)
			}
			for i := ls; i < le; i++ {
				last.Runs[i].Revision = &WordRevision{Type: "del", ID: delID, Author: author, Date: date}
			}
			return nil
		}
		first.Runs = append(first.Runs[:fs], first.Runs[fe:]...)
		last.Runs = append(last.Runs[:ls], last.Runs[le:]...)
		if rg.Doc != nil {
			for k := 1; k < len(paras)-1; k++ {
				for _, sec := range rg.Doc.Sections {
					if sec != nil && docxRemoveParaFromBlocks(&sec.Blocks, paras[k]) {
						break
					}
				}
			}
			_ = rg.Doc.MergeParagraphs(first, last)
			rg.Doc.SDTs = docxCollectAllSDTs(rg.Doc)
		}
		rg.EndPara = first
		rg.EndOffset = s
		return nil
	}
	blks, s, e, ok := rg.resolveBlockContainer()
	if !ok || s < 0 || e < s || e >= len(*blks) {
		return nil
	}
	if tracked {
		for i := s; i <= e; i++ {
			docxMarkBlockRevision(&(*blks)[i], "del", author, date, &nextID)
		}
		return nil
	}
	*blks = append((*blks)[:s], (*blks)[e+1:]...)
	rg.EndBlock = rg.StartBlock - 1
	if rg.Doc != nil {
		rg.Doc.SDTs = docxCollectAllSDTs(rg.Doc)
	}
	return nil
}

// InsertBefore 在当前选区起始之前插入指定文本（开启TrackRevisions时自动标记为w:ins修订）
// 入参: text 待插入文本
// 返回: error 参数或定位错误
func (rg *WordRange) InsertBefore(text string) error {
	if rg == nil {
		return ErrNilArgument
	}
	if text == "" {
		return nil
	}
	tracked := rg.Doc != nil && rg.Doc.TrackRevisions
	author, date := "", ""
	nextID := 1
	if tracked {
		author, date = docxDefaultRevisionAuthor(rg.Doc)
		nextID = docxNextRevisionID(rg.Doc)
	}
	if rg.StartPara != nil {
		idx, _, err := docxSplitParaRunsAtRuneOffsets(rg.StartPara, rg.StartOffset, rg.StartOffset)
		if err != nil {
			return err
		}
		var nr WordRun
		if idx < len(rg.StartPara.Runs) {
			nr = docxCloneRunTextStyleTemplate(rg.StartPara.Runs[idx])
		} else if idx > 0 {
			nr = docxCloneRunTextStyleTemplate(rg.StartPara.Runs[idx-1])
		}
		nr.Text = text
		if tracked {
			nr.Revision = &WordRevision{Type: "ins", ID: nextID, Author: author, Date: date}
		}
		_, err = rg.StartPara.InsertRun(idx, nr)
		if err == nil {
			delta := len([]rune(text))
			rg.StartOffset += delta
			if rg.EndPara == nil || rg.EndPara == rg.StartPara {
				rg.EndOffset += delta
			}
		}
		return err
	}
	if rg.Table != nil && rg.StartRow >= 0 {
		cell := rg.Table.Cell(rg.StartRow, rg.StartCol)
		if cell == nil {
			return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, rg.StartRow, rg.StartCol)
		}
		np := &WordParagraph{Runs: []WordRun{{Text: text}}}
		blk := WordBlock{Kind: "paragraph", Paragraph: np}
		if tracked {
			docxMarkBlockRevision(&blk, "ins", author, date, &nextID)
		}
		cell.Blocks = append([]WordBlock{blk}, cell.Blocks...)
		return nil
	}
	blks, s, _, ok := rg.resolveBlockContainer()
	if !ok {
		return fmt.Errorf("%w: range has no target", ErrInvalidArgument)
	}
	if s < 0 {
		s = 0
	}
	if s > len(*blks) {
		s = len(*blks)
	}
	blk := WordBlock{Kind: "paragraph", Paragraph: &WordParagraph{Runs: []WordRun{{Text: text}}}}
	if tracked {
		docxMarkBlockRevision(&blk, "ins", author, date, &nextID)
	}
	*blks = append(*blks, WordBlock{})
	copy((*blks)[s+1:], (*blks)[s:])
	(*blks)[s] = blk
	rg.StartBlock = s + 1
	rg.EndBlock++
	return nil
}

// InsertAfter 在当前选区结束之后插入指定文本（开启TrackRevisions时自动标记为w:ins修订）
// 入参: text 待插入文本
// 返回: error 参数或定位错误
func (rg *WordRange) InsertAfter(text string) error {
	if rg == nil {
		return ErrNilArgument
	}
	if text == "" {
		return nil
	}
	tracked := rg.Doc != nil && rg.Doc.TrackRevisions
	author, date := "", ""
	nextID := 1
	if tracked {
		author, date = docxDefaultRevisionAuthor(rg.Doc)
		nextID = docxNextRevisionID(rg.Doc)
	}
	if rg.StartPara != nil {
		targetP := rg.EndPara
		if targetP == nil {
			targetP = rg.StartPara
		}
		txt, _ := docxParaVisibleTextAndRunMap(targetP)
		off := rg.EndOffset
		if off < 0 || off > len([]rune(txt)) {
			off = len([]rune(txt))
		}
		idx, _, err := docxSplitParaRunsAtRuneOffsets(targetP, off, off)
		if err != nil {
			return err
		}
		var nr WordRun
		if idx > 0 {
			nr = docxCloneRunTextStyleTemplate(targetP.Runs[idx-1])
		} else if idx < len(targetP.Runs) {
			nr = docxCloneRunTextStyleTemplate(targetP.Runs[idx])
		}
		nr.Text = text
		if tracked {
			nr.Revision = &WordRevision{Type: "ins", ID: nextID, Author: author, Date: date}
		}
		_, err = targetP.InsertRun(idx, nr)
		return err
	}
	if rg.Table != nil && rg.StartRow >= 0 {
		r1 := max(rg.EndRow, rg.StartRow)
		c1 := max(rg.EndCol, rg.StartCol)
		cell := rg.Table.Cell(r1, c1)
		if cell == nil {
			return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, r1, c1)
		}
		np := &WordParagraph{Runs: []WordRun{{Text: text}}}
		blk := WordBlock{Kind: "paragraph", Paragraph: np}
		if tracked {
			docxMarkBlockRevision(&blk, "ins", author, date, &nextID)
		}
		cell.Blocks = append(cell.Blocks, blk)
		return nil
	}
	blks, _, e, ok := rg.resolveBlockContainer()
	if !ok {
		return fmt.Errorf("%w: range has no target", ErrInvalidArgument)
	}
	insAt := e + 1
	if insAt < 0 {
		insAt = 0
	}
	if insAt > len(*blks) {
		insAt = len(*blks)
	}
	blk := WordBlock{Kind: "paragraph", Paragraph: &WordParagraph{Runs: []WordRun{{Text: text}}}}
	if tracked {
		docxMarkBlockRevision(&blk, "ins", author, date, &nextID)
	}
	*blks = append(*blks, WordBlock{})
	copy((*blks)[insAt+1:], (*blks)[insAt:])
	(*blks)[insAt] = blk
	return nil
}

// ApplyStyle 向当前选区应用指定样式ID（字符样式应用到Run并记录rPrChange，段落样式应用到段落并记录pPrChange）
// 入参: styleID 目标样式ID
// 返回: error 参数错误
func (rg *WordRange) ApplyStyle(styleID string) error {
	if rg == nil {
		return ErrNilArgument
	}
	isChar := false
	if rg.Doc != nil {
		if st := rg.Doc.FindStyle(styleID); st != nil && strings.EqualFold(st.Type, "character") {
			isChar = true
		}
	}
	if isChar {
		return rg.SetRunFormat(func(r *WordRun) {
			r.StyleID = styleID
		})
	}
	return rg.SetParagraphFormat(func(p *WordParagraph) {
		p.StyleID = styleID
	})
}

// SetRunFormat 对当前选区覆盖的精准Run集合执行自定义格式修改回调（开启TrackRevisions时自动生成rPrChange快照）
// 入参: fn Run格式修改回调函数
// 返回: error 参数或定位错误
func (rg *WordRange) SetRunFormat(fn func(*WordRun)) error {
	if rg == nil || fn == nil {
		return ErrNilArgument
	}
	tracked := rg.Doc != nil && rg.Doc.TrackRevisions
	author, date := "", ""
	nextID := 1
	if tracked {
		author, date = docxDefaultRevisionAuthor(rg.Doc)
		nextID = docxNextRevisionID(rg.Doc)
	}
	applyRun := func(r *WordRun) {
		if tracked {
			prev := docxCloneRun(*r)
			prev.Revision = nil
			prev.FormatRevision = nil
			fn(r)
			if !docxRunFormatEqual(prev, *r) {
				id := nextID
				nextID++
				r.FormatRevision = &WordRevision{Type: "rPrChange", ID: id, Author: author, Date: date, PrevRun: &prev}
			}
			return
		}
		fn(r)
	}
	if rg.StartPara != nil {
		endP := rg.EndPara
		if endP == nil || endP == rg.StartPara {
			txt, _ := docxParaVisibleTextAndRunMap(rg.StartPara)
			total := len([]rune(txt))
			s := max(0, min(rg.StartOffset, total))
			e := rg.EndOffset
			if e < 0 || e > total {
				e = total
			}
			rsIdx, reIdx, err := docxSplitParaRunsAtRuneOffsets(rg.StartPara, s, e)
			if err != nil {
				return err
			}
			for i := rsIdx; i < reIdx; i++ {
				applyRun(&rg.StartPara.Runs[i])
			}
			return nil
		}
		paras := rg.resolveParagraphs()
		for idx, p := range paras {
			txt, _ := docxParaVisibleTextAndRunMap(p)
			pLen := len([]rune(txt))
			s, e := 0, pLen
			if idx == 0 {
				s = max(0, min(rg.StartOffset, pLen))
			} else if idx == len(paras)-1 {
				if rg.EndOffset >= 0 && rg.EndOffset <= pLen {
					e = rg.EndOffset
				}
			}
			rsIdx, reIdx, err := docxSplitParaRunsAtRuneOffsets(p, s, e)
			if err != nil {
				return err
			}
			for i := rsIdx; i < reIdx; i++ {
				applyRun(&p.Runs[i])
			}
		}
		return nil
	}
	for _, p := range rg.resolveParagraphs() {
		for i := range p.Runs {
			applyRun(&p.Runs[i])
		}
	}
	return nil
}

// SetParagraphFormat 对当前选区覆盖的全部段落执行自定义格式修改回调（开启TrackRevisions时自动生成pPrChange快照）
// 入参: fn 段落格式修改回调函数
// 返回: error 参数错误
func (rg *WordRange) SetParagraphFormat(fn func(*WordParagraph)) error {
	if rg == nil || fn == nil {
		return ErrNilArgument
	}
	tracked := rg.Doc != nil && rg.Doc.TrackRevisions
	author, date := "", ""
	nextID := 1
	if tracked {
		author, date = docxDefaultRevisionAuthor(rg.Doc)
		nextID = docxNextRevisionID(rg.Doc)
	}
	for _, p := range rg.resolveParagraphs() {
		if tracked {
			prev := docxCloneParagraph(p)
			prev.Runs = nil
			prev.Revision = nil
			fn(p)
			if !docxParaFormatEqual(prev, p) {
				id := nextID
				nextID++
				p.Revision = &WordRevision{Type: "pPrChange", ID: id, Author: author, Date: date, PrevParagraph: prev}
			}
			continue
		}
		fn(p)
	}
	return nil
}

// Find 在当前选区范围内按WordFindOptions检索所有匹配子串并返回精准字符偏移WordRange切片
// 入参: query 目标查询串, opts 可选高级查找选项
// 返回: []*WordRange 匹配选区切片
func (rg *WordRange) Find(query string, opts ...WordFindOptions) []*WordRange {
	if rg == nil || query == "" {
		return nil
	}
	var opt WordFindOptions
	if len(opts) > 0 {
		opt = opts[0]
	}
	re, err := docxCompileFindRegexp(query, opt)
	if err != nil {
		return nil
	}
	paras := rg.resolveParagraphs()
	var out []*WordRange
	for pi, p := range paras {
		matches := docxFindInParagraphWithOptions(p, re, opt, rg.SectionIndex, -1, rg.Location)
		for _, m := range matches {
			if m.nonParaText {
				continue
			}
			if rg.StartPara != nil && pi == 0 && m.Start < rg.StartOffset {
				continue
			}
			if rg.StartPara != nil && pi == len(paras)-1 && rg.EndOffset >= 0 && m.End > rg.EndOffset {
				continue
			}
			out = append(out, &WordRange{
				Doc:          rg.Doc,
				Location:     rg.Location,
				SectionIndex: rg.SectionIndex,
				StartBlock:   -1,
				EndBlock:     -1,
				StartPara:    p,
				StartOffset:  m.Start,
				EndPara:      p,
				EndOffset:    m.End,
				StartRow:     -1,
			})
		}
	}
	return out
}

// CloneBlocks 返回当前选区内容的独立深拷贝WordBlock切片（字符偏移选区自动裁剪为精确文本片段）
// 返回: []WordBlock 深拷贝块切片
func (rg *WordRange) CloneBlocks() []WordBlock {
	if rg == nil {
		return nil
	}
	if rg.Table != nil && rg.StartRow >= 0 {
		r1 := max(rg.EndRow, rg.StartRow)
		c1 := max(rg.EndCol, rg.StartCol)
		var out []WordBlock
		seen := make(map[*WordTableCell]bool)
		for r := rg.StartRow; r <= r1; r++ {
			for c := rg.StartCol; c <= c1; c++ {
				cell := rg.Table.Cell(r, c)
				if cell == nil || seen[cell] {
					continue
				}
				seen[cell] = true
				out = append(out, docxCloneBlocks(cell.Blocks)...)
			}
		}
		return out
	}
	if rg.StartPara != nil {
		paras := rg.resolveParagraphs()
		var out []WordBlock
		for idx, p := range paras {
			cp := docxCloneParagraph(p)
			txt, _ := docxParaVisibleTextAndRunMap(cp)
			total := len([]rune(txt))
			s, e := 0, total
			if idx == 0 {
				s = max(0, min(rg.StartOffset, total))
			}
			if idx == len(paras)-1 && rg.EndOffset >= 0 && rg.EndOffset <= total {
				e = rg.EndOffset
			}
			if rsIdx, reIdx, err := docxSplitParaRunsAtRuneOffsets(cp, s, e); err == nil {
				cp.Runs = append([]WordRun(nil), cp.Runs[rsIdx:reIdx]...)
			}
			out = append(out, WordBlock{Kind: "paragraph", Paragraph: cp})
		}
		return out
	}
	if blks, s, e, ok := rg.resolveBlockContainer(); ok && s >= 0 && e >= s && e < len(*blks) {
		return docxCloneBlocks((*blks)[s : e+1])
	}
	return nil
}

// MoveTo 将当前选区内容移动至目标选区dst位置（开启TrackRevisions时自动生成配对moveFrom/moveTo修订与WordMoveRange）
// 入参: dst 目标插入位置选区指针
// 返回: error 参数或定位错误
func (rg *WordRange) MoveTo(dst *WordRange) error {
	if rg == nil || dst == nil {
		return ErrNilArgument
	}
	doc := rg.Doc
	if doc == nil {
		doc = dst.Doc
	}
	tracked := doc != nil && doc.TrackRevisions
	author, date := "", ""
	nextID := 1
	if tracked {
		author, date = docxDefaultRevisionAuthor(doc)
		nextID = docxNextRevisionID(doc)
	}
	moveName := "move" + strconv.Itoa(nextID)
	if rg.StartPara != nil && (rg.EndPara == nil || rg.EndPara == rg.StartPara) && dst.StartPara != nil {
		rsIdx, reIdx, err := docxSplitParaRunsAtRuneOffsets(rg.StartPara, rg.StartOffset, rg.EndOffset)
		if err != nil {
			return err
		}
		movedRuns := make([]WordRun, 0, reIdx-rsIdx)
		for i := rsIdx; i < reIdx; i++ {
			movedRuns = append(movedRuns, docxCloneRun(rg.StartPara.Runs[i]))
		}
		if tracked {
			fromID := nextID
			nextID++
			toID := nextID
			nextID++
			fromRangeID := nextID
			nextID++
			toRangeID := nextID
			nextID++
			for i := rsIdx; i < reIdx; i++ {
				rg.StartPara.Runs[i].Revision = &WordRevision{Type: "moveFrom", ID: fromID, Author: author, Date: date}
			}
			if reIdx > rsIdx {
				rg.StartPara.Runs[rsIdx].MoveRanges = append(rg.StartPara.Runs[rsIdx].MoveRanges, WordMoveRange{Type: "moveFrom", ID: fromRangeID, Name: moveName, Author: author, Date: date, End: false})
				rg.StartPara.Runs[reIdx-1].MoveRanges = append(rg.StartPara.Runs[reIdx-1].MoveRanges, WordMoveRange{Type: "moveFrom", ID: fromRangeID, Name: moveName, Author: author, Date: date, End: true})
			}
			for i := range movedRuns {
				movedRuns[i].Revision = &WordRevision{Type: "moveTo", ID: toID, Author: author, Date: date}
			}
			if len(movedRuns) > 0 {
				movedRuns[0].MoveRanges = append(movedRuns[0].MoveRanges, WordMoveRange{Type: "moveTo", ID: toRangeID, Name: moveName, Author: author, Date: date, End: false})
				movedRuns[len(movedRuns)-1].MoveRanges = append(movedRuns[len(movedRuns)-1].MoveRanges, WordMoveRange{Type: "moveTo", ID: toRangeID, Name: moveName, Author: author, Date: date, End: true})
			}
		} else {
			rg.StartPara.Runs = append(rg.StartPara.Runs[:rsIdx], rg.StartPara.Runs[reIdx:]...)
		}
		dstOff := dst.StartOffset
		if dst.StartPara == rg.StartPara && !tracked && dstOff > rg.StartOffset {
			dstOff = max(rg.StartOffset, dstOff-(rg.EndOffset-rg.StartOffset))
		}
		insIdx, _, err := docxSplitParaRunsAtRuneOffsets(dst.StartPara, dstOff, dstOff)
		if err != nil {
			return err
		}
		next := make([]WordRun, 0, len(dst.StartPara.Runs)+len(movedRuns))
		next = append(next, dst.StartPara.Runs[:insIdx]...)
		next = append(next, movedRuns...)
		next = append(next, dst.StartPara.Runs[insIdx:]...)
		dst.StartPara.Runs = next
		return nil
	}
	cloned := rg.CloneBlocks()
	if len(cloned) == 0 {
		return nil
	}
	dstBlks, ds, _, dstOK := dst.resolveBlockContainer()
	var dstAnchorPara *WordParagraph
	var dstAnchorTable *WordTable
	var dstAnchorSDT *WordSDT
	if !dstOK {
		if dst.StartPara != nil && doc != nil {
			for _, sec := range doc.Sections {
				if sec == nil {
					continue
				}
				for bi := range sec.Blocks {
					if sec.Blocks[bi].Paragraph == dst.StartPara {
						dstBlks = &sec.Blocks
						ds = bi
						dstOK = true
						dstAnchorPara = dst.StartPara
						break
					}
				}
				if dstOK {
					break
				}
			}
		}
		if !dstOK {
			return fmt.Errorf("%w: destination range has no block container", ErrInvalidArgument)
		}
	} else if ds >= 0 && ds < len(*dstBlks) {
		dstAnchorPara = (*dstBlks)[ds].Paragraph
		dstAnchorTable = (*dstBlks)[ds].Table
		dstAnchorSDT = (*dstBlks)[ds].SDT
	}
	srcBlks, ss, se, srcOK := rg.resolveBlockContainer()
	if ds < 0 {
		ds = 0
	}
	if ds > len(*dstBlks) {
		ds = len(*dstBlks)
	}
	if tracked {
		insPos := ds
		if srcOK && srcBlks == dstBlks && ds > se {
			insPos = max(ds, dst.EndBlock) + 1
			if insPos > len(*dstBlks) {
				insPos = len(*dstBlks)
			}
		}
		if srcOK && ss >= 0 && se >= ss && se < len(*srcBlks) {
			for i := ss; i <= se; i++ {
				docxMarkBlockRevision(&(*srcBlks)[i], "moveFrom", author, date, &nextID)
				rid := nextID
				nextID++
				docxAttachMoveRangeToBlock(&(*srcBlks)[i], "moveFrom", rid, moveName, author, date)
			}
		} else if rg.Table != nil && rg.StartRow >= 0 {
			r1 := max(rg.EndRow, rg.StartRow)
			c1 := max(rg.EndCol, rg.StartCol)
			seen := make(map[*WordTableCell]bool)
			for r := rg.StartRow; r <= r1; r++ {
				for c := rg.StartCol; c <= c1; c++ {
					cell := rg.Table.Cell(r, c)
					if cell == nil || seen[cell] {
						continue
					}
					seen[cell] = true
					for bi := range cell.Blocks {
						docxMarkBlockRevision(&cell.Blocks[bi], "moveFrom", author, date, &nextID)
						rid := nextID
						nextID++
						docxAttachMoveRangeToBlock(&cell.Blocks[bi], "moveFrom", rid, moveName, author, date)
					}
				}
			}
		} else if rg.StartPara != nil {
			paras := rg.resolveParagraphs()
			if len(paras) == 1 {
				p := paras[0]
				txt, _ := docxParaVisibleTextAndRunMap(p)
				total := len([]rune(txt))
				s := max(0, min(rg.StartOffset, total))
				e := rg.EndOffset
				if e < 0 || e > total {
					e = total
				}
				if e < s {
					e = s
				}
				rsIdx, reIdx, err := docxSplitParaRunsAtRuneOffsets(p, s, e)
				if err != nil {
					return err
				}
				fromID := nextID
				nextID++
				for i := rsIdx; i < reIdx; i++ {
					p.Runs[i].Revision = &WordRevision{Type: "moveFrom", ID: fromID, Author: author, Date: date}
				}
				if reIdx > rsIdx {
					rid := nextID
					nextID++
					p.Runs[rsIdx].MoveRanges = append(p.Runs[rsIdx].MoveRanges, WordMoveRange{Type: "moveFrom", ID: rid, Name: moveName, Author: author, Date: date, End: false})
					p.Runs[reIdx-1].MoveRanges = append(p.Runs[reIdx-1].MoveRanges, WordMoveRange{Type: "moveFrom", ID: rid, Name: moveName, Author: author, Date: date, End: true})
				}
				if s == 0 && e == total && rsIdx == 0 && reIdx == len(p.Runs) && p.MathPara == nil {
					if p.MarkRun == nil {
						p.MarkRun = &WordRun{}
					}
					p.MarkRun.Revision = &WordRevision{Type: "moveFrom", ID: fromID, Author: author, Date: date}
				}
			} else if len(paras) >= 2 {
				first := paras[0]
				last := paras[len(paras)-1]
				firstTxt, _ := docxParaVisibleTextAndRunMap(first)
				firstLen := len([]rune(firstTxt))
				s := max(0, min(rg.StartOffset, firstLen))
				lastTxt, _ := docxParaVisibleTextAndRunMap(last)
				lastLen := len([]rune(lastTxt))
				e := rg.EndOffset
				if e < 0 || e > lastLen {
					e = lastLen
				}
				fs, fe, err := docxSplitParaRunsAtRuneOffsets(first, s, firstLen)
				if err != nil {
					return err
				}
				ls, le, err := docxSplitParaRunsAtRuneOffsets(last, 0, e)
				if err != nil {
					return err
				}
				fromID := nextID
				nextID++
				for i := fs; i < fe; i++ {
					first.Runs[i].Revision = &WordRevision{Type: "moveFrom", ID: fromID, Author: author, Date: date}
				}
				if fe > fs {
					rid := nextID
					nextID++
					first.Runs[fs].MoveRanges = append(first.Runs[fs].MoveRanges, WordMoveRange{Type: "moveFrom", ID: rid, Name: moveName, Author: author, Date: date, End: false})
					first.Runs[fe-1].MoveRanges = append(first.Runs[fe-1].MoveRanges, WordMoveRange{Type: "moveFrom", ID: rid, Name: moveName, Author: author, Date: date, End: true})
				}
				if first.MarkRun == nil {
					first.MarkRun = &WordRun{}
				}
				first.MarkRun.Revision = &WordRevision{Type: "moveFrom", ID: fromID, Author: author, Date: date}
				for k := 1; k < len(paras)-1; k++ {
					blk := WordBlock{Kind: "paragraph", Paragraph: paras[k]}
					docxMarkBlockRevision(&blk, "moveFrom", author, date, &nextID)
					rid := nextID
					nextID++
					docxAttachMoveRangeToBlock(&blk, "moveFrom", rid, moveName, author, date)
				}
				for i := ls; i < le; i++ {
					last.Runs[i].Revision = &WordRevision{Type: "moveFrom", ID: fromID, Author: author, Date: date}
				}
				if le > ls {
					rid := nextID
					nextID++
					last.Runs[ls].MoveRanges = append(last.Runs[ls].MoveRanges, WordMoveRange{Type: "moveFrom", ID: rid, Name: moveName, Author: author, Date: date, End: false})
					last.Runs[le-1].MoveRanges = append(last.Runs[le-1].MoveRanges, WordMoveRange{Type: "moveFrom", ID: rid, Name: moveName, Author: author, Date: date, End: true})
				}
				fullFirstMoved := s == 0 && fs == 0 && fe == len(first.Runs) && first.MathPara == nil
				fullLastMoved := e == lastLen && ls == 0 && le == len(last.Runs) && last.MathPara == nil
				if fullFirstMoved && fullLastMoved {
					if last.MarkRun == nil {
						last.MarkRun = &WordRun{}
					}
					last.MarkRun.Revision = &WordRevision{Type: "moveFrom", ID: fromID, Author: author, Date: date}
				}
			}
		}
		for bi := range cloned {
			docxMarkBlockRevision(&cloned[bi], "moveTo", author, date, &nextID)
			rid := nextID
			nextID++
			docxAttachMoveRangeToBlock(&cloned[bi], "moveTo", rid, moveName, author, date)
		}
		ds = insPos
	} else if srcOK && ss >= 0 && se >= ss && se < len(*srcBlks) {
		sameContainer := srcBlks == dstBlks
		count := se - ss + 1
		targetEnd := max(ds, dst.EndBlock)
		*srcBlks = append((*srcBlks)[:ss], (*srcBlks)[se+1:]...)
		if sameContainer && ds > se {
			ds = targetEnd - count + 1
		}
		if ds > len(*dstBlks) {
			ds = len(*dstBlks)
		}
	} else if rg.Table != nil && rg.StartRow >= 0 {
		r1 := max(rg.EndRow, rg.StartRow)
		c1 := max(rg.EndCol, rg.StartCol)
		seen := make(map[*WordTableCell]bool)
		for r := rg.StartRow; r <= r1; r++ {
			for c := rg.StartCol; c <= c1; c++ {
				cell := rg.Table.Cell(r, c)
				if cell == nil || seen[cell] {
					continue
				}
				seen[cell] = true
				cell.Blocks = nil
			}
		}
	} else if rg.StartPara != nil {
		paras := rg.resolveParagraphs()
		removedSet := make(map[*WordParagraph]bool, len(paras))
		dstTargetPara := dst.StartPara
		dstTargetOff := max(dst.StartOffset, 0)
		var fallbackNextPara *WordParagraph
		var fallbackNextTable *WordTable
		var fallbackNextSDT *WordSDT
		if len(paras) == 1 {
			p := paras[0]
			txt, _ := docxParaVisibleTextAndRunMap(p)
			total := len([]rune(txt))
			s := max(0, min(rg.StartOffset, total))
			e := rg.EndOffset
			if e < 0 || e > total {
				e = total
			}
			if e < s {
				e = s
			}
			rsIdx, reIdx, err := docxSplitParaRunsAtRuneOffsets(p, s, e)
			if err != nil {
				return err
			}
			p.Runs = append(p.Runs[:rsIdx], p.Runs[reIdx:]...)
			if dstTargetPara == p && dstTargetOff > s {
				dstTargetOff = max(s, dstTargetOff-(e-s))
			}
			if s == 0 && e == total && len(p.Runs) == 0 && p != dstAnchorPara && doc != nil {
				for _, sec := range doc.Sections {
					if sec != nil && docxRemoveParaFromBlocks(&sec.Blocks, p) {
						break
					}
				}
			}
		} else if len(paras) >= 2 {
			first := paras[0]
			last := paras[len(paras)-1]
			firstTxt, _ := docxParaVisibleTextAndRunMap(first)
			firstLen := len([]rune(firstTxt))
			s := max(0, min(rg.StartOffset, firstLen))
			lastTxt, _ := docxParaVisibleTextAndRunMap(last)
			lastLen := len([]rune(lastTxt))
			e := rg.EndOffset
			if e < 0 || e > lastLen {
				e = lastLen
			}
			for k := 1; k < len(paras); k++ {
				removedSet[paras[k]] = true
			}
			for bi := ds + 1; bi < len(*dstBlks); bi++ {
				b := (*dstBlks)[bi]
				if b.Paragraph != nil && !removedSet[b.Paragraph] {
					fallbackNextPara = b.Paragraph
					break
				}
				if b.Table != nil {
					fallbackNextTable = b.Table
					break
				}
				if b.SDT != nil {
					fallbackNextSDT = b.SDT
					break
				}
			}
			if dstTargetPara == last {
				dstTargetPara = first
				if dstTargetOff > e {
					dstTargetOff = s + (dstTargetOff - e)
				} else {
					dstTargetOff = s
				}
			} else if removedSet[dstTargetPara] {
				dstTargetPara = first
				dstTargetOff = s
			} else if dstTargetPara == first && dstTargetOff > s {
				dstTargetOff = s
			}
			if dstAnchorPara != nil && removedSet[dstAnchorPara] {
				dstAnchorPara = first
			}
			fs, fe, err := docxSplitParaRunsAtRuneOffsets(first, s, firstLen)
			if err != nil {
				return err
			}
			ls, le, err := docxSplitParaRunsAtRuneOffsets(last, 0, e)
			if err != nil {
				return err
			}
			first.Runs = append(first.Runs[:fs], first.Runs[fe:]...)
			last.Runs = append(last.Runs[:ls], last.Runs[le:]...)
			if doc != nil {
				for k := 1; k < len(paras)-1; k++ {
					for _, sec := range doc.Sections {
						if sec != nil && docxRemoveParaFromBlocks(&sec.Blocks, paras[k]) {
							break
						}
					}
				}
				_ = doc.MergeParagraphs(first, last)
				if s == 0 && e == lastLen && len(first.Runs) == 0 && first != dstAnchorPara && first != dstTargetPara {
					for _, sec := range doc.Sections {
						if sec != nil && docxRemoveParaFromBlocks(&sec.Blocks, first) {
							break
						}
					}
				}
			}
		}
		locatedAnchor := false
		if dstAnchorPara != nil || dstAnchorTable != nil || dstAnchorSDT != nil {
			for bi := range *dstBlks {
				b := (*dstBlks)[bi]
				if (dstAnchorPara != nil && b.Paragraph == dstAnchorPara) || (dstAnchorTable != nil && b.Table == dstAnchorTable) || (dstAnchorSDT != nil && b.SDT == dstAnchorSDT) {
					ds = bi
					locatedAnchor = true
					break
				}
			}
		}
		if !locatedAnchor && (fallbackNextPara != nil || fallbackNextTable != nil || fallbackNextSDT != nil) {
			for bi := range *dstBlks {
				b := (*dstBlks)[bi]
				if (fallbackNextPara != nil && b.Paragraph == fallbackNextPara) || (fallbackNextTable != nil && b.Table == fallbackNextTable) || (fallbackNextSDT != nil && b.SDT == fallbackNextSDT) {
					ds = bi
					locatedAnchor = true
					break
				}
			}
		}
		if !locatedAnchor && ds > len(*dstBlks) {
			ds = len(*dstBlks)
		}
		if dstTargetPara != nil && dstTargetOff > 0 {
			tTxt, _ := docxParaVisibleTextAndRunMap(dstTargetPara)
			tLen := len([]rune(tTxt))
			off := min(dstTargetOff, tLen)
			if off > 0 {
				splitIdx, _, serr := docxSplitParaRunsAtRuneOffsets(dstTargetPara, off, off)
				if serr == nil {
					tailRuns := make([]WordRun, len(dstTargetPara.Runs)-splitIdx)
					for ri := range tailRuns {
						tailRuns[ri] = docxCloneRun(dstTargetPara.Runs[splitIdx+ri])
					}
					dstTargetPara.Runs = dstTargetPara.Runs[:splitIdx]
					var insertAfter []WordBlock
					startIdx := 0
					if len(cloned) > 0 && docxNormalizeBlockKind(cloned[0]) == "paragraph" && cloned[0].Paragraph != nil {
						dstTargetPara.Runs = append(dstTargetPara.Runs, cloned[0].Paragraph.Runs...)
						startIdx = 1
					}
					if startIdx < len(cloned) {
						insertAfter = append(insertAfter, cloned[startIdx:]...)
					}
					if len(tailRuns) > 0 {
						if len(insertAfter) > 0 && docxNormalizeBlockKind(insertAfter[len(insertAfter)-1]) == "paragraph" && insertAfter[len(insertAfter)-1].Paragraph != nil {
							insertAfter[len(insertAfter)-1].Paragraph.Runs = append(insertAfter[len(insertAfter)-1].Paragraph.Runs, tailRuns...)
						} else if startIdx == 1 && len(insertAfter) == 0 {
							dstTargetPara.Runs = append(dstTargetPara.Runs, tailRuns...)
						} else {
							tailP := docxCloneParagraph(dstTargetPara)
							tailP.Runs = tailRuns
							tailP.Bookmarks = nil
							tailP.CommentIDs = nil
							insertAfter = append(insertAfter, WordBlock{Kind: "paragraph", Paragraph: tailP})
						}
					}
					if len(insertAfter) > 0 {
						insIdx := ds + 1
						for bi := range *dstBlks {
							if (*dstBlks)[bi].Paragraph == dstTargetPara {
								insIdx = bi + 1
								break
							}
						}
						if insIdx > len(*dstBlks) {
							insIdx = len(*dstBlks)
						}
						next := make([]WordBlock, 0, len(*dstBlks)+len(insertAfter))
						next = append(next, (*dstBlks)[:insIdx]...)
						next = append(next, insertAfter...)
						next = append(next, (*dstBlks)[insIdx:]...)
						*dstBlks = next
					}
					if doc != nil {
						doc.SDTs = docxCollectAllSDTs(doc)
					}
					return nil
				}
			}
		}
	}
	next := make([]WordBlock, 0, len(*dstBlks)+len(cloned))
	next = append(next, (*dstBlks)[:ds]...)
	next = append(next, cloned...)
	next = append(next, (*dstBlks)[ds:]...)
	*dstBlks = next
	if doc != nil {
		doc.SDTs = docxCollectAllSDTs(doc)
	}
	return nil
}

// WrapWithSDT 用WordSDT内容控件包裹当前选区（段内字符偏移选区生成行内SDT，块级选区生成块级SDT）
// 入参: sdt 内容控件配置模板
// 返回: *WordSDT 新包裹的内容控件指针, error 参数或定位错误
func (rg *WordRange) WrapWithSDT(sdt WordSDT) (*WordSDT, error) {
	if rg == nil {
		return nil, ErrNilArgument
	}
	cp := docxCloneSDT(&sdt)
	if cp.ID == "" && rg.Doc != nil {
		cp.ID = docxNextSDTID(rg.Doc)
	}
	if rg.StartPara != nil && (rg.EndPara == nil || rg.EndPara == rg.StartPara) {
		rsIdx, reIdx, err := docxSplitParaRunsAtRuneOffsets(rg.StartPara, rg.StartOffset, rg.EndOffset)
		if err != nil {
			return nil, err
		}
		cp.Runs = make([]WordRun, 0, reIdx-rsIdx)
		for i := rsIdx; i < reIdx; i++ {
			cp.Runs = append(cp.Runs, docxCloneRun(rg.StartPara.Runs[i]))
		}
		cp.Blocks = nil
		next := make([]WordRun, 0, len(rg.StartPara.Runs)-(reIdx-rsIdx)+1)
		next = append(next, rg.StartPara.Runs[:rsIdx]...)
		next = append(next, WordRun{SDT: cp})
		next = append(next, rg.StartPara.Runs[reIdx:]...)
		rg.StartPara.Runs = next
		if rg.Doc != nil {
			rg.Doc.SDTs = docxCollectAllSDTs(rg.Doc)
		}
		return cp, nil
	}
	blks, s, e, ok := rg.resolveBlockContainer()
	if !ok || s < 0 || e < s || e >= len(*blks) {
		return nil, fmt.Errorf("%w: range cannot be wrapped with SDT", ErrInvalidArgument)
	}
	cp.Blocks = docxCloneBlocks((*blks)[s : e+1])
	cp.Runs = nil
	next := make([]WordBlock, 0, len(*blks)-(e-s))
	next = append(next, (*blks)[:s]...)
	next = append(next, WordBlock{Kind: "sdt", SDT: cp})
	next = append(next, (*blks)[e+1:]...)
	*blks = next
	rg.StartBlock = s
	rg.EndBlock = s
	if rg.Doc != nil {
		rg.Doc.SDTs = docxCollectAllSDTs(rg.Doc)
	}
	return cp, nil
}

// ConvertToTable 按指定列分隔符将选区段落转换为规则WordTable并原地替换选区内容
// 入参: sep 列分隔符（空串默认制表符"\t"）
// 返回: *WordTable 新建表格指针, error 参数或空选区错误
func (rg *WordRange) ConvertToTable(sep string) (*WordTable, error) {
	if rg == nil {
		return nil, ErrNilArgument
	}
	if sep == "" {
		sep = "\t"
	}
	blks, s, e, ok := rg.resolveBlockContainer()
	if !ok || s < 0 || e < s || e >= len(*blks) {
		return nil, fmt.Errorf("%w: range has no blocks to convert", ErrInvalidArgument)
	}
	var lines [][]string
	maxCols := 1
	for i := s; i <= e; i++ {
		if (*blks)[i].Paragraph == nil {
			continue
		}
		txt := docxParagraphPlainText((*blks)[i].Paragraph)
		cols := strings.Split(txt, sep)
		if len(cols) > maxCols {
			maxCols = len(cols)
		}
		lines = append(lines, cols)
	}
	if len(lines) == 0 {
		return nil, fmt.Errorf("%w: no paragraph blocks in range", ErrInvalidArgument)
	}
	availW := docxDefaultPageWidth - docxDefaultMarginLeft - docxDefaultMarginRight
	if rg.Doc != nil && rg.SectionIndex >= 0 && rg.SectionIndex < len(rg.Doc.Sections) && rg.Doc.Sections[rg.SectionIndex] != nil {
		ns := docxNormalizeSection(*rg.Doc.Sections[rg.SectionIndex])
		availW = math.Max(72.0, ns.PageWidth-ns.MarginLeft-ns.MarginRight-ns.Gutter)
	}
	colW := availW / float64(maxCols)
	colWidths := make([]float64, maxCols)
	for c := 0; c < maxCols; c++ {
		colWidths[c] = colW
	}
	rows := make([]WordTableRow, len(lines))
	for r, cols := range lines {
		cells := make([]WordTableCell, maxCols)
		for c := 0; c < maxCols; c++ {
			val := ""
			if c < len(cols) {
				val = cols[c]
			}
			cells[c] = WordTableCell{
				Width:   colW,
				ColSpan: 1,
				RowSpan: 1,
				Blocks:  []WordBlock{{Kind: "paragraph", Paragraph: &WordParagraph{Runs: []WordRun{{Text: val}}}}},
			}
		}
		rows[r] = WordTableRow{Cells: cells}
	}
	tbl := &WordTable{ColWidths: colWidths, Rows: rows}
	next := make([]WordBlock, 0, len(*blks)-(e-s))
	next = append(next, (*blks)[:s]...)
	next = append(next, WordBlock{Kind: "table", Table: tbl})
	next = append(next, (*blks)[e+1:]...)
	*blks = next
	rg.StartBlock = s
	rg.EndBlock = s
	return tbl, nil
}

// Bookmarks 收集并返回当前选区覆盖的书签列表
// 返回: []WordBookmark 选区书签切片
func (rg *WordRange) Bookmarks() []WordBookmark {
	if rg == nil {
		return nil
	}
	seen := make(map[string]bool)
	var out []WordBookmark
	metaByName := make(map[string]WordBookmark)
	if rg.Doc != nil {
		for _, bm := range rg.Doc.Bookmarks {
			metaByName[bm.Name] = bm
		}
	}
	addName := func(name string) {
		if name == "" || seen[name] {
			return
		}
		seen[name] = true
		if m, ok := metaByName[name]; ok {
			out = append(out, m)
		} else {
			out = append(out, WordBookmark{Name: name})
		}
	}
	for _, p := range rg.resolveParagraphs() {
		for _, bm := range p.Bookmarks {
			addName(bm)
		}
		for _, r := range p.Runs {
			for _, bm := range r.BookmarkNames {
				addName(bm)
			}
		}
	}
	return out
}

// Range 创建指定节内闭区间[startBlock..endBlock]的块级WordRange选区
// 入参: secIdx 节0基索引, startBlock 起始块索引, endBlock 结束块索引（含）
// 返回: *WordRange 选区指针, error 越界或空文档错误
func (d *WordDocument) Range(secIdx, startBlock, endBlock int) (*WordRange, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if secIdx < 0 || secIdx >= len(d.Sections) || d.Sections[secIdx] == nil {
		return nil, fmt.Errorf("%w: section index %d out of range [0,%d)", ErrOutOfRange, secIdx, len(d.Sections))
	}
	sec := d.Sections[secIdx]
	if startBlock < 0 || endBlock < startBlock || endBlock >= len(sec.Blocks) {
		return nil, fmt.Errorf("%w: block range [%d,%d] out of [0,%d)", ErrOutOfRange, startBlock, endBlock, len(sec.Blocks))
	}
	return &WordRange{
		Doc:          d,
		Location:     "body",
		SectionIndex: secIdx,
		StartBlock:   startBlock,
		EndBlock:     endBlock,
		StartRow:     -1,
		container:    &sec.Blocks,
	}, nil
}

// FullRange 返回覆盖整份文档正文的WordRange选区
// 返回: *WordRange 全文档正文选区指针
func (d *WordDocument) FullRange() *WordRange {
	if d == nil {
		return nil
	}
	if len(d.Sections) == 1 && d.Sections[0] != nil {
		return &WordRange{
			Doc:          d,
			Location:     "body",
			SectionIndex: 0,
			StartBlock:   0,
			EndBlock:     len(d.Sections[0].Blocks) - 1,
			StartRow:     -1,
			container:    &d.Sections[0].Blocks,
		}
	}
	return &WordRange{
		Doc:          d,
		Location:     "body",
		SectionIndex: -1,
		StartBlock:   -1,
		EndBlock:     -1,
		StartRow:     -1,
	}
}

// ParagraphRange 创建指向指定段落内[startOffset,endOffset) rune偏移区间的WordRange选区
// 入参: p 目标段落指针, startOffset 起始0基rune偏移, endOffset 结束0基rune偏移（<0表示到段尾）
// 返回: *WordRange 段落选区指针, error 参数或越界错误
func (d *WordDocument) ParagraphRange(p *WordParagraph, startOffset, endOffset int) (*WordRange, error) {
	if d == nil || p == nil {
		return nil, ErrNilArgument
	}
	txt, _ := docxParaVisibleTextAndRunMap(p)
	total := len([]rune(txt))
	if endOffset < 0 {
		endOffset = total
	}
	if startOffset < 0 || endOffset < startOffset || endOffset > total {
		return nil, fmt.Errorf("%w: offset range [%d,%d] out of [0,%d]", ErrOutOfRange, startOffset, endOffset, total)
	}
	return &WordRange{
		Doc:          d,
		Location:     "body",
		SectionIndex: -1,
		StartBlock:   -1,
		EndBlock:     -1,
		StartPara:    p,
		StartOffset:  startOffset,
		EndPara:      p,
		EndOffset:    endOffset,
		StartRow:     -1,
	}, nil
}

// SpanRange 创建跨越起止段落及精确rune偏移的WordRange选区
// 入参: startPara 起始段落指针, startOffset 起始段rune偏移, endPara 结束段落指针, endOffset 结束段rune偏移
// 返回: *WordRange 跨段选区指针, error 参数或越界错误
func (d *WordDocument) SpanRange(startPara *WordParagraph, startOffset int, endPara *WordParagraph, endOffset int) (*WordRange, error) {
	if d == nil || startPara == nil || endPara == nil {
		return nil, ErrNilArgument
	}
	if startPara == endPara {
		return d.ParagraphRange(startPara, startOffset, endOffset)
	}
	sTxt, _ := docxParaVisibleTextAndRunMap(startPara)
	eTxt, _ := docxParaVisibleTextAndRunMap(endPara)
	sLen := len([]rune(sTxt))
	eLen := len([]rune(eTxt))
	if endOffset < 0 {
		endOffset = eLen
	}
	if startOffset < 0 || startOffset > sLen || endOffset < 0 || endOffset > eLen {
		return nil, ErrOutOfRange
	}
	return &WordRange{
		Doc:          d,
		Location:     "body",
		SectionIndex: -1,
		StartBlock:   -1,
		EndBlock:     -1,
		StartPara:    startPara,
		StartOffset:  startOffset,
		EndPara:      endPara,
		EndOffset:    endOffset,
		StartRow:     -1,
	}, nil
}

// TableCellRange 创建覆盖表格[r0..r1,c0..c1]单元格区域的WordRange选区
// 入参: tbl 目标表格指针, r0 起始行, c0 起始列, r1 结束行, c1 结束列
// 返回: *WordRange 表格单元格选区指针, error 参数或越界错误
func (d *WordDocument) TableCellRange(tbl *WordTable, r0, c0, r1, c1 int) (*WordRange, error) {
	if d == nil || tbl == nil {
		return nil, ErrNilArgument
	}
	if r0 > r1 {
		r0, r1 = r1, r0
	}
	if c0 > c1 {
		c0, c1 = c1, c0
	}
	if r0 < 0 || r1 >= len(tbl.Rows) || c0 < 0 || tbl.Cell(r0, c0) == nil {
		return nil, fmt.Errorf("%w: table cell range (%d,%d)-(%d,%d)", ErrOutOfRange, r0, c0, r1, c1)
	}
	return &WordRange{
		Doc:          d,
		Location:     "tableCell",
		SectionIndex: -1,
		StartBlock:   -1,
		EndBlock:     -1,
		Table:        tbl,
		StartRow:     r0,
		StartCol:     c0,
		EndRow:       r1,
		EndCol:       c1,
	}, nil
}

// BookmarkRange 定位指定书签名称覆盖的选区并返回WordRange（未找到返回ErrNotFound）
// 入参: name 书签名称
// 返回: *WordRange 书签选区指针, error 未找到错误
func (d *WordDocument) BookmarkRange(name string) (*WordRange, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	name = strings.TrimSpace(name)
	if name == "" {
		return nil, fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
	}
	var startP, endP *WordParagraph
	startOff, endOff := 0, -1
	for _, p := range docxCollectOrderedBodyParas(d) {
		pos := 0
		for _, r := range p.Runs {
			if r.Revision != nil && strings.EqualFold(r.Revision.Type, "del") {
				continue
			}
			rLen := len([]rune(r.Text))
			if docxStringSliceContains(r.BookmarkNames, name) {
				if startP == nil {
					startP = p
					startOff = pos
				}
				endP = p
				endOff = pos + rLen
			}
			pos += rLen
		}
	}
	if startP != nil {
		return d.SpanRange(startP, startOff, endP, endOff)
	}
	for si, sec := range d.Sections {
		if sec == nil {
			continue
		}
		sb, eb := -1, -1
		for bi := range sec.Blocks {
			if sec.Blocks[bi].Paragraph != nil && docxStringSliceContains(sec.Blocks[bi].Paragraph.Bookmarks, name) {
				if sb < 0 {
					sb = bi
				}
				eb = bi
			}
		}
		if sb >= 0 {
			return d.Range(si, sb, eb)
		}
	}
	return nil, fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
}

// Walk 统一递归遍历文档全部节、正文、表格、SDT、文本框、页眉页脚、脚注、尾注与批注节点（回调返回false立即终止）
// 入参: fn 节点访问回调函数
func (d *WordDocument) Walk(fn func(WordNode) bool) {
	if d == nil || fn == nil {
		return
	}
	stopped := false
	emit := func(node WordNode) bool {
		if stopped {
			return false
		}
		if !fn(node) {
			stopped = true
			return false
		}
		return true
	}
	var walkBlocks func(blks []WordBlock, loc string, secIdx, depth int)
	var walkRuns func(p *WordParagraph, runs []WordRun, loc string, secIdx, blkIdx, depth int)
	var walkShape func(sh *WordShape, loc string, secIdx, blkIdx, runIdx, depth int)
	walkShape = func(sh *WordShape, loc string, secIdx, blkIdx, runIdx, depth int) {
		if sh == nil || stopped {
			return
		}
		if !emit(WordNode{Kind: "shape", Location: loc, SectionIndex: secIdx, BlockIndex: blkIdx, RunIndex: runIdx, Depth: depth, Shape: sh}) {
			return
		}
		if len(sh.Blocks) > 0 {
			walkBlocks(sh.Blocks, "textbox", secIdx, depth+1)
		}
		for _, img := range sh.ChildImages {
			if img != nil && !emit(WordNode{Kind: "image", Location: "textbox", SectionIndex: secIdx, Depth: depth + 1, Image: img}) {
				return
			}
		}
		for _, ch := range sh.ChildCharts {
			if ch != nil && !emit(WordNode{Kind: "chart", Location: "textbox", SectionIndex: secIdx, Depth: depth + 1, Chart: ch}) {
				return
			}
		}
		for _, sa := range sh.ChildSmartArts {
			if sa != nil && !emit(WordNode{Kind: "smartArt", Location: "textbox", SectionIndex: secIdx, Depth: depth + 1, SmartArt: sa}) {
				return
			}
		}
		for _, child := range sh.Children {
			walkShape(child, "textbox", secIdx, blkIdx, runIdx, depth+1)
		}
	}
	walkRuns = func(p *WordParagraph, runs []WordRun, loc string, secIdx, blkIdx, depth int) {
		for ri := range runs {
			if stopped {
				return
			}
			r := &runs[ri]
			if !emit(WordNode{Kind: "run", Location: loc, SectionIndex: secIdx, BlockIndex: blkIdx, RunIndex: ri, Depth: depth, Paragraph: p, Run: r}) {
				return
			}
			if r.Image != nil {
				if !emit(WordNode{Kind: "image", Location: loc, SectionIndex: secIdx, BlockIndex: blkIdx, RunIndex: ri, Depth: depth + 1, Paragraph: p, Run: r, Image: r.Image}) {
					return
				}
			}
			if r.Shape != nil {
				walkShape(r.Shape, loc, secIdx, blkIdx, ri, depth+1)
			}
			if r.Chart != nil {
				if !emit(WordNode{Kind: "chart", Location: loc, SectionIndex: secIdx, BlockIndex: blkIdx, RunIndex: ri, Depth: depth + 1, Paragraph: p, Run: r, Chart: r.Chart}) {
					return
				}
			}
			if r.SmartArt != nil {
				if !emit(WordNode{Kind: "smartArt", Location: loc, SectionIndex: secIdx, BlockIndex: blkIdx, RunIndex: ri, Depth: depth + 1, Paragraph: p, Run: r, SmartArt: r.SmartArt}) {
					return
				}
			}
			if r.VML != nil {
				if !emit(WordNode{Kind: "vml", Location: loc, SectionIndex: secIdx, BlockIndex: blkIdx, RunIndex: ri, Depth: depth + 1, Paragraph: p, Run: r, VML: r.VML}) {
					return
				}
				if len(r.VML.textBoxes) > 0 {
					keys := r.VML.textBoxOrder
					if len(keys) == 0 {
						keys = make([]string, 0, len(r.VML.textBoxes))
						for k := range r.VML.textBoxes {
							keys = append(keys, k)
						}
						sort.Strings(keys)
					}
					for _, k := range keys {
						walkBlocks(r.VML.textBoxes[k], "textbox", secIdx, depth+2)
					}
				}
			}
			if r.SDT != nil {
				if !emit(WordNode{Kind: "sdt", Location: loc, SectionIndex: secIdx, BlockIndex: blkIdx, RunIndex: ri, Depth: depth + 1, Paragraph: p, Run: r, SDT: r.SDT}) {
					return
				}
				walkRuns(p, r.SDT.Runs, loc, secIdx, blkIdx, depth+2)
				walkBlocks(r.SDT.Blocks, loc, secIdx, depth+2)
			}
			if r.Ruby != nil {
				walkRuns(p, r.Ruby.Base, loc, secIdx, blkIdx, depth+1)
				walkRuns(p, r.Ruby.RubyText, loc, secIdx, blkIdx, depth+1)
			}
		}
	}
	emittedTableSDT := make(map[*WordSDT]bool)
	emitTableSDTChain := func(head *WordSDT, loc string, secIdx, blkIdx, rowIdx, colIdx, depth int, tbl *WordTable, row *WordTableRow, cell *WordTableCell) bool {
		if head == nil {
			return true
		}
		var chain []*WordSDT
		seen := make(map[*WordSDT]bool)
		for cur := head; cur != nil && !seen[cur]; cur = cur.OuterSDT {
			seen[cur] = true
			chain = append(chain, cur)
		}
		for i := len(chain) - 1; i >= 0; i-- {
			s := chain[i]
			if emittedTableSDT[s] {
				continue
			}
			emittedTableSDT[s] = true
			if !emit(WordNode{Kind: "sdt", Location: loc, SectionIndex: secIdx, BlockIndex: blkIdx, RowIndex: rowIdx, ColIndex: colIdx, Depth: depth, Table: tbl, TableRow: row, TableCell: cell, SDT: s}) {
				return false
			}
		}
		return true
	}
	walkBlocks = func(blks []WordBlock, loc string, secIdx, depth int) {
		for bi := range blks {
			if stopped {
				return
			}
			blk := &blks[bi]
			if !emit(WordNode{Kind: "block", Location: loc, SectionIndex: secIdx, BlockIndex: bi, Depth: depth, Block: blk}) {
				return
			}
			if blk.Paragraph != nil {
				if !emit(WordNode{Kind: "paragraph", Location: loc, SectionIndex: secIdx, BlockIndex: bi, Depth: depth + 1, Block: blk, Paragraph: blk.Paragraph}) {
					return
				}
				walkRuns(blk.Paragraph, blk.Paragraph.Runs, loc, secIdx, bi, depth+2)
			}
			if blk.Table != nil {
				tbl := blk.Table
				if !emit(WordNode{Kind: "table", Location: loc, SectionIndex: secIdx, BlockIndex: bi, Depth: depth + 1, Block: blk, Table: tbl}) {
					return
				}
				for ri := range tbl.Rows {
					if stopped {
						return
					}
					row := &tbl.Rows[ri]
					if !emit(WordNode{Kind: "tableRow", Location: loc, SectionIndex: secIdx, BlockIndex: bi, RowIndex: ri, Depth: depth + 2, Table: tbl, TableRow: row}) {
						return
					}
					if !emitTableSDTChain(row.SDT, loc, secIdx, bi, ri, 0, depth+3, tbl, row, nil) {
						return
					}
					for ci := range row.Cells {
						if stopped {
							return
						}
						cell := &row.Cells[ci]
						if !emit(WordNode{Kind: "tableCell", Location: loc, SectionIndex: secIdx, BlockIndex: bi, RowIndex: ri, ColIndex: ci, Depth: depth + 3, Table: tbl, TableRow: row, TableCell: cell}) {
							return
						}
						if !emitTableSDTChain(cell.SDT, loc, secIdx, bi, ri, ci, depth+4, tbl, row, cell) {
							return
						}
						walkBlocks(cell.Blocks, loc, secIdx, depth+4)
					}
				}
			}
			if blk.SDT != nil {
				if !emit(WordNode{Kind: "sdt", Location: loc, SectionIndex: secIdx, BlockIndex: bi, Depth: depth + 1, Block: blk, SDT: blk.SDT}) {
					return
				}
				walkBlocks(blk.SDT.Blocks, loc, secIdx, depth+2)
				walkRuns(nil, blk.SDT.Runs, loc, secIdx, bi, depth+2)
			}
			if blk.AltChunk != nil {
				if !emit(WordNode{Kind: "altChunk", Location: loc, SectionIndex: secIdx, BlockIndex: bi, Depth: depth + 1, Block: blk, AltChunk: blk.AltChunk}) {
					return
				}
				walkBlocks(blk.AltChunk.Blocks, loc, secIdx, depth+2)
			}
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for si, sec := range d.Sections {
		if sec == nil || stopped {
			continue
		}
		if !emit(WordNode{Kind: "section", Location: "body", SectionIndex: si, Depth: 0, Section: sec}) {
			return
		}
		for _, pair := range []struct {
			name string
			hf   *WordHeaderFooter
		}{
			{"header", sec.Header},
			{"footer", sec.Footer},
			{"firstHeader", sec.FirstHeader},
			{"firstFooter", sec.FirstFooter},
			{"evenHeader", sec.EvenHeader},
			{"evenFooter", sec.EvenFooter},
		} {
			if pair.hf != nil && !seenHF[pair.hf] {
				seenHF[pair.hf] = true
				if !emit(WordNode{Kind: "headerFooter", Location: pair.name, SectionIndex: si, Depth: 1, Section: sec, HeaderFooter: pair.hf}) {
					return
				}
				walkBlocks(pair.hf.Blocks, pair.name, si, 2)
			}
		}
		walkBlocks(sec.Blocks, "body", si, 1)
	}
	for i := range d.Footnotes {
		if stopped {
			return
		}
		if !emit(WordNode{Kind: "footnote", Location: "footnote", SectionIndex: -1, BlockIndex: i, Depth: 0, Note: &d.Footnotes[i]}) {
			return
		}
		walkBlocks(d.Footnotes[i].Blocks, "footnote", -1, 1)
	}
	for i := range d.Endnotes {
		if stopped {
			return
		}
		if !emit(WordNode{Kind: "endnote", Location: "endnote", SectionIndex: -1, BlockIndex: i, Depth: 0, Note: &d.Endnotes[i]}) {
			return
		}
		walkBlocks(d.Endnotes[i].Blocks, "endnote", -1, 1)
	}
	for i := range d.Comments {
		if stopped {
			return
		}
		if !emit(WordNode{Kind: "comment", Location: "comment", SectionIndex: -1, BlockIndex: i, Depth: 0, Comment: &d.Comments[i]}) {
			return
		}
		walkBlocks(d.Comments[i].Blocks, "comment", -1, 1)
	}
}

// Paragraphs 返回整份文档中所有段落指针的快捷索引切片
// 返回: []*WordParagraph 段落指针切片
func (d *WordDocument) Paragraphs() []*WordParagraph {
	var out []*WordParagraph
	d.Walk(func(node WordNode) bool {
		if node.Kind == "paragraph" && node.Paragraph != nil {
			out = append(out, node.Paragraph)
		}
		return true
	})
	return out
}

// Tables 返回整份文档中所有表格指针的快捷索引切片
// 返回: []*WordTable 表格指针切片
func (d *WordDocument) Tables() []*WordTable {
	var out []*WordTable
	d.Walk(func(node WordNode) bool {
		if node.Kind == "table" && node.Table != nil {
			out = append(out, node.Table)
		}
		return true
	})
	return out
}

// Images 返回整份文档中所有图像指针的快捷索引切片
// 返回: []*WordImage 图像指针切片
func (d *WordDocument) Images() []*WordImage {
	var out []*WordImage
	d.Walk(func(node WordNode) bool {
		if node.Kind == "image" && node.Image != nil {
			out = append(out, node.Image)
		}
		return true
	})
	return out
}

// Shapes 返回整份文档中所有矢量形状与文本框指针的快捷索引切片
// 返回: []*WordShape 形状指针切片
func (d *WordDocument) Shapes() []*WordShape {
	var out []*WordShape
	d.Walk(func(node WordNode) bool {
		if node.Kind == "shape" && node.Shape != nil {
			out = append(out, node.Shape)
		}
		return true
	})
	return out
}

// Charts 返回整份文档中所有内嵌图表指针的快捷索引切片
// 返回: []*WordChart 图表指针切片
func (d *WordDocument) Charts() []*WordChart {
	var out []*WordChart
	d.Walk(func(node WordNode) bool {
		if node.Kind == "chart" && node.Chart != nil {
			out = append(out, node.Chart)
		}
		return true
	})
	return out
}

// Fields 返回整份文档中所有WordField域对象句柄切片
// 返回: []*WordField 域对象切片
func (d *WordDocument) Fields() []*WordField {
	var out []*WordField
	d.Walk(func(node WordNode) bool {
		if node.Kind == "run" && node.Run != nil && strings.TrimSpace(node.Run.FieldInstr) != "" {
			out = append(out, &WordField{
				Doc:       d,
				Paragraph: node.Paragraph,
				RunIndex:  node.RunIndex,
				Run:       node.Run,
				Location:  node.Location,
				Code:      strings.TrimSpace(node.Run.FieldInstr),
				Result:    node.Run.Text,
				Locked:    node.Run.FieldLocked,
				Dirty:     node.Run.FieldDirty,
			})
		}
		return true
	})
	return out
}

// Hyperlinks 聚合并返回整份文档中所有完整WordHyperlink超链接对象句柄切片
// 返回: []*WordHyperlink 超链接对象切片
func (d *WordDocument) Hyperlinks() []*WordHyperlink {
	var out []*WordHyperlink
	var scanRuns func(p *WordParagraph, runs []WordRun, loc string, ownerSDT *WordSDT)
	scanRuns = func(p *WordParagraph, runs []WordRun, loc string, ownerSDT *WordSDT) {
		for i := 0; i < len(runs); {
			r := runs[i]
			if r.SDT != nil {
				if len(r.SDT.Runs) > 0 {
					scanRuns(p, r.SDT.Runs, loc, r.SDT)
				}
				i++
				continue
			}
			if r.LinkURI == "" && r.LinkAnchor == "" {
				i++
				continue
			}
			j := i + 1
			var sb strings.Builder
			sb.WriteString(r.Text)
			for j < len(runs) && runs[j].SDT == nil && docxSameHyperlinkRun(r, runs[j]) {
				sb.WriteString(runs[j].Text)
				j++
			}
			anchor := r.LinkAnchor
			if anchor == "" && strings.HasPrefix(r.LinkURI, "#") {
				anchor = strings.TrimPrefix(r.LinkURI, "#")
			}
			out = append(out, &WordHyperlink{
				Doc:         d,
				Paragraph:   p,
				RunStart:    i,
				RunEnd:      j - 1,
				Location:    loc,
				Text:        sb.String(),
				URI:         r.LinkURI,
				Anchor:      anchor,
				Tooltip:     r.LinkTooltip,
				TargetFrame: r.LinkTargetFrame,
				sdt:         ownerSDT,
			})
			i = j
		}
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "paragraph" && node.Paragraph != nil {
			scanRuns(node.Paragraph, node.Paragraph.Runs, node.Location, nil)
		}
		return true
	})
	return out
}

// AllBookmarks 汇总文档书签表与全文档段落和Run上绑定的全部书签元数据切片
// 返回: []WordBookmark 去重保序的书签切片
func (d *WordDocument) AllBookmarks() []WordBookmark {
	if d == nil {
		return nil
	}
	seen := make(map[string]bool)
	var out []WordBookmark
	for _, bm := range d.Bookmarks {
		if bm.Name != "" && !seen[bm.Name] {
			seen[bm.Name] = true
			out = append(out, bm)
		}
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "paragraph" && node.Paragraph != nil {
			for _, bm := range node.Paragraph.Bookmarks {
				if bm != "" && !seen[bm] {
					seen[bm] = true
					out = append(out, WordBookmark{Name: bm})
				}
			}
		} else if node.Kind == "run" && node.Run != nil {
			for _, bm := range node.Run.BookmarkNames {
				if bm != "" && !seen[bm] {
					seen[bm] = true
					out = append(out, WordBookmark{Name: bm})
				}
			}
		}
		return true
	})
	return out
}

// EditableRanges 返回文档中全部<w:permStart>可编辑权限区域列表
// 返回: []WordEditableRange 可编辑权限范围切片
func (d *WordDocument) EditableRanges() []WordEditableRange {
	if d == nil {
		return nil
	}
	seen := make(map[int]bool)
	var out []WordEditableRange
	add := func(pr WordEditableRange) {
		if pr.End || seen[pr.ID] {
			return
		}
		seen[pr.ID] = true
		out = append(out, pr)
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "paragraph" && node.Paragraph != nil {
			for _, pr := range node.Paragraph.EditableRanges {
				add(pr)
			}
		} else if node.Kind == "run" && node.Run != nil {
			for _, pr := range node.Run.EditableRanges {
				add(pr)
			}
		}
		return true
	})
	return out
}

// SetTableFormat 修改表格属性（开启TrackRevisions时自动生成tblPrChange及变更前旧属性快照）
// 入参: tbl 目标表格指针, fn 属性修改回调
// 返回: error 参数错误
func (d *WordDocument) SetTableFormat(tbl *WordTable, fn func(*WordTable)) error {
	if d == nil || tbl == nil || fn == nil {
		return ErrNilArgument
	}
	if !d.TrackRevisions {
		fn(tbl)
		return nil
	}
	prev := docxCloneTable(tbl)
	prev.Rows = nil
	prev.Revision = nil
	fn(tbl)
	author, date := docxDefaultRevisionAuthor(d)
	tbl.Revision = &WordRevision{Type: "tblPrChange", ID: docxNextRevisionID(d), Author: author, Date: date, PrevTable: prev}
	return nil
}

// SetTableRowFormat 修改表格单行属性（开启TrackRevisions时自动生成trPrChange及旧行属性快照，与行增删修订严格区分）
// 入参: tbl 目标表格指针, rowIdx 行索引, fn 行属性修改回调
// 返回: error 参数或越界错误
func (d *WordDocument) SetTableRowFormat(tbl *WordTable, rowIdx int, fn func(*WordTableRow)) error {
	if d == nil || tbl == nil || fn == nil {
		return ErrNilArgument
	}
	if rowIdx < 0 || rowIdx >= len(tbl.Rows) {
		return fmt.Errorf("%w: row index %d out of range [0,%d)", ErrOutOfRange, rowIdx, len(tbl.Rows))
	}
	if !d.TrackRevisions {
		fn(&tbl.Rows[rowIdx])
		return nil
	}
	prev := *docxCloneTableRow(&tbl.Rows[rowIdx])
	prev.Cells = nil
	prev.Revision = nil
	fn(&tbl.Rows[rowIdx])
	author, date := docxDefaultRevisionAuthor(d)
	tbl.Rows[rowIdx].Revision = &WordRevision{Type: "trPrChange", ID: docxNextRevisionID(d), Author: author, Date: date, PrevRow: &prev}
	return nil
}

// SetTableCellFormat 修改表格单元格属性（开启TrackRevisions时自动生成tcPrChange及旧单元格属性快照）
// 入参: tbl 目标表格指针, row 行索引, col 列索引, fn 单元格属性修改回调
// 返回: error 参数或越界错误
func (d *WordDocument) SetTableCellFormat(tbl *WordTable, row, col int, fn func(*WordTableCell)) error {
	if d == nil || tbl == nil || fn == nil {
		return ErrNilArgument
	}
	cell := tbl.Cell(row, col)
	if cell == nil {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	if !d.TrackRevisions {
		fn(cell)
		return nil
	}
	prev := docxCloneTableCell(*cell)
	prev.Blocks = nil
	prev.Revision = nil
	fn(cell)
	author, date := docxDefaultRevisionAuthor(d)
	cell.Revision = &WordRevision{Type: "tcPrChange", ID: docxNextRevisionID(d), Author: author, Date: date, PrevCell: &prev}
	return nil
}

// InsertTableRow 在表格指定索引处插入一行（开启TrackRevisions时自动标记w:ins行及单元格修订）
// 入参: tbl 目标表格指针, idx 插入位置行索引, row 待插入表格行
// 返回: error 参数或越界错误
func (d *WordDocument) InsertTableRow(tbl *WordTable, idx int, row WordTableRow) error {
	if d == nil || tbl == nil {
		return ErrNilArgument
	}
	if err := tbl.InsertRow(idx, row); err != nil {
		return err
	}
	if d.TrackRevisions && idx >= 0 && idx < len(tbl.Rows) {
		author, date := docxDefaultRevisionAuthor(d)
		nextID := docxNextRevisionID(d)
		insID := nextID
		nextID++
		tbl.Rows[idx].Revision = &WordRevision{Type: "ins", ID: insID, Author: author, Date: date}
		for ci := range tbl.Rows[idx].Cells {
			for bi := range tbl.Rows[idx].Cells[ci].Blocks {
				docxMarkBlockRevision(&tbl.Rows[idx].Cells[ci].Blocks[bi], "ins", author, date, &nextID)
			}
		}
	}
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// DeleteTableRow 删除表格指定索引的行（开启TrackRevisions时保留行并标记w:del修订，物理删除后刷新SDT索引）
// 入参: tbl 目标表格指针, idx 待删除行索引
// 返回: error 参数或越界错误
func (d *WordDocument) DeleteTableRow(tbl *WordTable, idx int) error {
	if d == nil || tbl == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(tbl.Rows) {
		return fmt.Errorf("%w: row index %d out of range [0,%d)", ErrOutOfRange, idx, len(tbl.Rows))
	}
	if d.TrackRevisions {
		author, date := docxDefaultRevisionAuthor(d)
		nextID := docxNextRevisionID(d)
		delID := nextID
		nextID++
		tbl.Rows[idx].Revision = &WordRevision{Type: "del", ID: delID, Author: author, Date: date}
		for ci := range tbl.Rows[idx].Cells {
			for bi := range tbl.Rows[idx].Cells[ci].Blocks {
				docxMarkBlockRevision(&tbl.Rows[idx].Cells[ci].Blocks[bi], "del", author, date, &nextID)
			}
		}
		return nil
	}
	if err := tbl.DeleteRow(idx); err != nil {
		return err
	}
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// InsertTableCol 在表格指定网格列位置插入新列（开启TrackRevisions时记录tblGridChange、cellIns、合并格tcPrChange与行网格trPrChange修订）
// 入参: tbl 目标表格指针, idx 插入位置列索引, widthPt 新列宽度（单位pt）
// 返回: error 参数或越界错误
func (d *WordDocument) InsertTableCol(tbl *WordTable, idx int, widthPt float64) error {
	if d == nil || tbl == nil {
		return ErrNilArgument
	}
	if !d.TrackRevisions {
		if err := tbl.InsertCol(idx, widthPt); err != nil {
			return err
		}
		d.SDTs = docxCollectAllSDTs(d)
		return nil
	}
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
	if idx < 0 || idx > numCols {
		return fmt.Errorf("%w: col index %d out of range [0,%d]", ErrOutOfRange, idx, numCols)
	}
	if widthPt <= 0 {
		widthPt = 72.0
	}
	prevCols := append([]float64(nil), tbl.ColWidths...)
	if len(prevCols) < numCols {
		for len(prevCols) < numCols {
			prevCols = append(prevCols, widthPt)
		}
	}
	author, date := docxDefaultRevisionAuthor(d)
	nextID := docxNextRevisionID(d)
	if tbl.GridRevision == nil || len(tbl.GridRevision.PrevGridCols) == 0 {
		gridID := nextID
		nextID++
		tbl.GridRevision = &WordRevision{Type: "tblGridChange", ID: gridID, Author: author, Date: date, PrevGridCols: prevCols}
	}
	tbl.ColWidths = append([]float64(nil), prevCols...)
	tbl.ColWidths = append(tbl.ColWidths, 0)
	copy(tbl.ColWidths[idx+1:], tbl.ColWidths[idx:])
	tbl.ColWidths[idx] = widthPt
	markRowGridChange := func(row *WordTableRow, mutate func()) {
		var prevRow WordTableRow
		preservePrev := row.Revision != nil && strings.EqualFold(strings.TrimSpace(row.Revision.Type), "trprchange") && row.Revision.PrevRow != nil
		keepWholeRowRev := false
		if row.Revision != nil {
			rt := strings.ToLower(strings.TrimSpace(row.Revision.Type))
			if rt == "ins" || rt == "del" || rt == "movefrom" || rt == "moveto" || rt == "tblrowins" || rt == "tblrowdel" {
				keepWholeRowRev = true
			}
		}
		if preservePrev {
			prevRow = *docxCloneTableRow(row.Revision.PrevRow)
			prevRow.Cells = nil
			prevRow.Revision = nil
		} else {
			prevRow = *docxCloneTableRow(row)
			prevRow.Cells = nil
			prevRow.Revision = nil
		}
		mutate()
		if !keepWholeRowRev {
			rowID := nextID
			nextID++
			row.Revision = &WordRevision{Type: "trPrChange", ID: rowID, Author: author, Date: date, PrevRow: &prevRow}
		}
	}
	for ri := range tbl.Rows {
		row := &tbl.Rows[ri]
		if idx < row.GridBefore {
			markRowGridChange(row, func() { row.GridBefore++ })
			continue
		}
		col := row.GridBefore
		inserted := false
		for ci := range row.Cells {
			span := max(row.Cells[ci].ColSpan, 1)
			if col == idx {
				cellID := nextID
				nextID++
				nc := WordTableCell{Width: widthPt, ColSpan: 1, RowSpan: 1, CellRevision: &WordRevision{Type: "cellIns", ID: cellID, Author: author, Date: date}}
				row.Cells = append(row.Cells, WordTableCell{})
				copy(row.Cells[ci+1:], row.Cells[ci:])
				row.Cells[ci] = nc
				inserted = true
				break
			}
			if col < idx && idx < col+span {
				var prevCell WordTableCell
				if row.Cells[ci].Revision != nil && strings.EqualFold(strings.TrimSpace(row.Cells[ci].Revision.Type), "tcprchange") && row.Cells[ci].Revision.PrevCell != nil {
					prevCell = docxCloneTableCell(*row.Cells[ci].Revision.PrevCell)
					if prevCell.ColSpan <= 0 {
						prevCell.ColSpan = span
					}
				} else {
					prevCell = docxCloneTableCell(row.Cells[ci])
					prevCell.Blocks = nil
					prevCell.Revision = nil
					prevCell.CellRevision = nil
					prevCell.ColSpan = span
				}
				row.Cells[ci].ColSpan = span + 1
				if row.Cells[ci].Width > 0 {
					row.Cells[ci].Width += widthPt
				}
				cellID := nextID
				nextID++
				row.Cells[ci].Revision = &WordRevision{Type: "tcPrChange", ID: cellID, Author: author, Date: date, PrevCell: &prevCell}
				inserted = true
				break
			}
			col += span
		}
		if !inserted {
			if idx > col && row.GridAfter > 0 {
				markRowGridChange(row, func() { row.GridAfter++ })
			} else {
				cellID := nextID
				nextID++
				row.Cells = append(row.Cells, WordTableCell{Width: widthPt, ColSpan: 1, RowSpan: 1, CellRevision: &WordRevision{Type: "cellIns", ID: cellID, Author: author, Date: date}})
			}
		}
	}
	tbl.sharedHBorders = nil
	tbl.sharedVBorders = nil
	docxComputeTableRowSpans(tbl)
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// DeleteTableCol 删除表格指定网格列（开启TrackRevisions时按未删可见列索引定位、记录tblGridChange并保持现行物理网格与保留cellDel单元格列数一致，仅剩单列返回ErrInvalidArgument）
// 入参: tbl 目标表格指针, idx 待删除逻辑列索引
// 返回: error 参数、越界或非法单列删除错误
func (d *WordDocument) DeleteTableCol(tbl *WordTable, idx int) error {
	if d == nil || tbl == nil {
		return ErrNilArgument
	}
	if !d.TrackRevisions {
		if err := tbl.DeleteCol(idx); err != nil {
			return err
		}
		d.SDTs = docxCollectAllSDTs(d)
		return nil
	}
	isCellDel := func(c *WordTableCell) bool {
		return c != nil && c.CellRevision != nil && strings.EqualFold(strings.TrimSpace(c.CellRevision.Type), "celldel")
	}
	visCols := 0
	physCols := len(tbl.ColWidths)
	if len(tbl.Rows) == 0 {
		visCols = len(tbl.ColWidths)
	}
	for _, row := range tbl.Rows {
		pc := row.GridBefore + row.GridAfter
		vc := row.GridBefore + row.GridAfter
		for ci := range row.Cells {
			sp := max(row.Cells[ci].ColSpan, 1)
			pc += sp
			if !isCellDel(&row.Cells[ci]) {
				vc += sp
			}
		}
		if pc > physCols {
			physCols = pc
		}
		if vc > visCols {
			visCols = vc
		}
	}
	if idx < 0 || idx >= visCols {
		return fmt.Errorf("%w: col index %d out of range [0,%d)", ErrOutOfRange, idx, visCols)
	}
	if visCols <= 1 {
		return fmt.Errorf("%w: cannot delete the only column", ErrInvalidArgument)
	}
	author, date := docxDefaultRevisionAuthor(d)
	nextID := docxNextRevisionID(d)
	if len(tbl.ColWidths) < physCols {
		fillW := 72.0
		for _, cw := range tbl.ColWidths {
			if cw > 0 {
				fillW = cw
				break
			}
		}
		for len(tbl.ColWidths) < physCols {
			tbl.ColWidths = append(tbl.ColWidths, fillW)
		}
	}
	if tbl.GridRevision == nil || len(tbl.GridRevision.PrevGridCols) == 0 {
		gridID := nextID
		nextID++
		tbl.GridRevision = &WordRevision{Type: "tblGridChange", ID: gridID, Author: author, Date: date, PrevGridCols: append([]float64(nil), tbl.ColWidths...)}
	}
	markRowGridChange := func(row *WordTableRow, mutate func()) {
		var prevRow WordTableRow
		preservePrev := row.Revision != nil && strings.EqualFold(strings.TrimSpace(row.Revision.Type), "trprchange") && row.Revision.PrevRow != nil
		keepWholeRowRev := false
		if row.Revision != nil {
			rt := strings.ToLower(strings.TrimSpace(row.Revision.Type))
			if rt == "ins" || rt == "del" || rt == "movefrom" || rt == "moveto" || rt == "tblrowins" || rt == "tblrowdel" {
				keepWholeRowRev = true
			}
		}
		if preservePrev {
			prevRow = *docxCloneTableRow(row.Revision.PrevRow)
			prevRow.Cells = nil
			prevRow.Revision = nil
		} else {
			prevRow = *docxCloneTableRow(row)
			prevRow.Cells = nil
			prevRow.Revision = nil
		}
		mutate()
		if !keepWholeRowRev {
			rowID := nextID
			nextID++
			row.Revision = &WordRevision{Type: "trPrChange", ID: rowID, Author: author, Date: date, PrevRow: &prevRow}
		}
	}
	delPhysIdx := -1
	for ri := range tbl.Rows {
		row := &tbl.Rows[ri]
		if idx < row.GridBefore {
			if delPhysIdx < 0 {
				delPhysIdx = idx
			}
			markRowGridChange(row, func() { row.GridBefore-- })
			continue
		}
		visCol := row.GridBefore
		physCol := row.GridBefore
		matched := false
		for ci := range row.Cells {
			sp := max(row.Cells[ci].ColSpan, 1)
			if isCellDel(&row.Cells[ci]) {
				physCol += sp
				continue
			}
			if idx >= visCol && idx < visCol+sp {
				matched = true
				targetPhys := physCol + (idx - visCol)
				if delPhysIdx < 0 {
					delPhysIdx = targetPhys
				}
				cellID := nextID
				nextID++
				if sp > 1 {
					var prevCell WordTableCell
					if row.Cells[ci].Revision != nil && strings.EqualFold(strings.TrimSpace(row.Cells[ci].Revision.Type), "tcprchange") && row.Cells[ci].Revision.PrevCell != nil {
						prevCell = docxCloneTableCell(*row.Cells[ci].Revision.PrevCell)
						if prevCell.ColSpan <= 0 {
							prevCell.ColSpan = sp
						}
					} else {
						prevCell = docxCloneTableCell(row.Cells[ci])
						prevCell.Blocks = nil
						prevCell.Revision = nil
						prevCell.CellRevision = nil
						prevCell.ColSpan = sp
					}
					row.Cells[ci].ColSpan = sp - 1
					if row.Cells[ci].Width > 0 && targetPhys >= 0 && targetPhys < len(tbl.ColWidths) && row.Cells[ci].Width > tbl.ColWidths[targetPhys] {
						row.Cells[ci].Width -= tbl.ColWidths[targetPhys]
					} else {
						row.Cells[ci].Width = 0
					}
					row.Cells[ci].Revision = &WordRevision{Type: "tcPrChange", ID: cellID, Author: author, Date: date, PrevCell: &prevCell}
				} else {
					row.Cells[ci].CellRevision = &WordRevision{Type: "cellDel", ID: cellID, Author: author, Date: date}
					for bi := range row.Cells[ci].Blocks {
						docxMarkBlockRevision(&row.Cells[ci].Blocks[bi], "del", author, date, &nextID)
					}
				}
				break
			}
			visCol += sp
			physCol += sp
		}
		if !matched && row.GridAfter > 0 {
			if delPhysIdx < 0 {
				delPhysIdx = physCol + (idx - visCol)
			}
			markRowGridChange(row, func() { row.GridAfter-- })
		}
	}
	hasAnyCellDel := false
	maxRowPhys := 0
	for ri := range tbl.Rows {
		pc := tbl.Rows[ri].GridBefore + tbl.Rows[ri].GridAfter
		for ci := range tbl.Rows[ri].Cells {
			pc += max(tbl.Rows[ri].Cells[ci].ColSpan, 1)
			if isCellDel(&tbl.Rows[ri].Cells[ci]) {
				hasAnyCellDel = true
			}
		}
		if pc > maxRowPhys {
			maxRowPhys = pc
		}
	}
	if !hasAnyCellDel && maxRowPhys < len(tbl.ColWidths) && delPhysIdx >= 0 && delPhysIdx < len(tbl.ColWidths) {
		tbl.ColWidths = append(tbl.ColWidths[:delPhysIdx], tbl.ColWidths[delPhysIdx+1:]...)
	}
	tbl.sharedHBorders = nil
	tbl.sharedVBorders = nil
	docxComputeTableRowSpans(tbl)
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// SetTableCellText 设置表格逻辑坐标(row,col)单元格文本（开启TrackRevisions时自动生成w:del/w:ins修订并刷新SDT索引）
// 入参: tbl 目标表格指针, row 逻辑行索引, col 逻辑列索引, text 目标文本内容
// 返回: error 参数或越界错误
func (d *WordDocument) SetTableCellText(tbl *WordTable, row, col int, text string) error {
	if d == nil || tbl == nil {
		return ErrNilArgument
	}
	if d.TrackRevisions {
		rg, err := d.TableCellRange(tbl, row, col, row, col)
		if err != nil {
			return err
		}
		if err := rg.SetText(text); err != nil {
			return err
		}
		d.SDTs = docxCollectAllSDTs(d)
		return nil
	}
	if err := tbl.SetCellText(row, col, text); err != nil {
		return err
	}
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// SetSectionFormat 修改指定节页面属性（开启TrackRevisions时自动生成sectPrChange及旧节属性快照）
// 入参: secIdx 节0基索引, fn 节属性修改回调
// 返回: error 参数或越界错误
func (d *WordDocument) SetSectionFormat(secIdx int, fn func(*WordSection)) error {
	sec, err := d.Section(secIdx)
	if err != nil {
		return err
	}
	if fn == nil {
		return ErrNilArgument
	}
	if !d.TrackRevisions {
		fn(sec)
		return nil
	}
	prev := docxCloneSection(sec)
	prev.Blocks = nil
	prev.Revision = nil
	fn(sec)
	author, date := docxDefaultRevisionAuthor(d)
	sec.Revision = &WordRevision{Type: "sectPrChange", ID: docxNextRevisionID(d), Author: author, Date: date, PrevSection: prev}
	return nil
}

// UnlinkFields 将整份文档或指定WordRange选区内的全部域固化为静态文本并返回固化总数
// 入参: target 可选局部选区，省略时固化全文档全部域（含TOC内容控件域标记）
// 返回: int 固化的域总数
func (d *WordDocument) UnlinkFields(target ...*WordRange) int {
	if d == nil {
		return 0
	}
	count := 0
	if len(target) > 0 && target[0] != nil {
		for _, p := range target[0].resolveParagraphs() {
			for i := range p.Runs {
				if strings.TrimSpace(p.Runs[i].FieldInstr) != "" {
					p.Runs[i].FieldInstr = ""
					p.Runs[i].FieldFormat = ""
					p.Runs[i].FieldLocked = false
					p.Runs[i].FieldDirty = false
					p.Runs[i].IfTrueRuns = nil
					p.Runs[i].IfFalseRuns = nil
					p.Runs[i].fieldResultLen = 0
					p.Runs[i].tocFieldRole = ""
					count++
				}
			}
		}
		return count
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "run" && node.Run != nil && strings.TrimSpace(node.Run.FieldInstr) != "" {
			node.Run.FieldInstr = ""
			node.Run.FieldFormat = ""
			node.Run.FieldLocked = false
			node.Run.FieldDirty = false
			node.Run.IfTrueRuns = nil
			node.Run.IfFalseRuns = nil
			node.Run.fieldResultLen = 0
			node.Run.tocFieldRole = ""
			count++
		} else if node.Kind == "sdt" && node.SDT != nil && (node.SDT.isTOC || strings.TrimSpace(node.SDT.TOCInstr) != "") {
			node.SDT.TOCInstr = ""
			node.SDT.isTOC = false
			count++
		}
		return true
	})
	return count
}

// AddSource 向文档注册或按Tag更新OOXML Bibliography文献源条目
// 入参: src 文献源定义
// 返回: error 空文档或空Tag错误
func (d *WordDocument) AddSource(src WordSource) error {
	if d == nil {
		return ErrNilArgument
	}
	src.Tag = strings.TrimSpace(src.Tag)
	if src.Tag == "" {
		return fmt.Errorf("%w: empty bibliography source tag", ErrInvalidArgument)
	}
	if src.SourceType == "" {
		src.SourceType = "Book"
	}
	cp := docxCloneSources([]WordSource{src})[0]
	for i := range d.Sources {
		if strings.EqualFold(d.Sources[i].Tag, cp.Tag) {
			d.Sources[i] = cp
			return nil
		}
	}
	d.Sources = append(d.Sources, cp)
	return nil
}

// FindSource 按Tag（大小写不敏感）查找文档中的文献源定义指针
// 入参: tag 文献源标签名
// 返回: *WordSource 匹配的文献源指针
func (d *WordDocument) FindSource(tag string) *WordSource {
	if d == nil || strings.TrimSpace(tag) == "" {
		return nil
	}
	want := strings.TrimSpace(tag)
	for i := range d.Sources {
		if strings.EqualFold(strings.TrimSpace(d.Sources[i].Tag), want) {
			return &d.Sources[i]
		}
	}
	return nil
}

// DeleteSource 按Tag从文档中删除文献源条目并同步更新或清除CustomXML中的文献源部件（未找到返回ErrNotFound）
// 入参: tag 待删除文献源标签名
// 返回: error 空文档或未找到错误
func (d *WordDocument) DeleteSource(tag string) error {
	if d == nil {
		return ErrNilArgument
	}
	want := strings.TrimSpace(tag)
	for i := range d.Sources {
		if strings.EqualFold(strings.TrimSpace(d.Sources[i].Tag), want) {
			d.Sources = append(d.Sources[:i], d.Sources[i+1:]...)
			d.sourcesModified = true
			if len(d.Sources) == 0 {
				kept := d.CustomXML[:0]
				for _, cx := range d.CustomXML {
					if docxIsBibliographyPart(cx) {
						continue
					}
					kept = append(kept, cx)
				}
				d.CustomXML = kept
			} else if len(d.CustomXML) > 0 {
				d.CustomXML = docxUpsertBibliographyCustomXML(d.CustomXML, d.Sources)
			}
			return nil
		}
	}
	return fmt.Errorf("%w: bibliography source %q", ErrNotFound, tag)
}

// AddCitation 在目标段落（nil时新建段落）末尾追加指向指定Tag文献源的标准CITATION引用域
// 入参: tag 文献源Tag, targetPara 可选目标段落指针, switches 可选域开关（如`\l 2052`或`\p 12`）
// 返回: *WordRun 新追加的引用域Run指针, error 参数错误
func (d *WordDocument) AddCitation(tag string, targetPara *WordParagraph, switches ...string) (*WordRun, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	tag = strings.TrimSpace(tag)
	if tag == "" {
		return nil, fmt.Errorf("%w: empty citation tag", ErrInvalidArgument)
	}
	if targetPara == nil {
		targetPara = d.AddParagraph(WordParagraph{})
	}
	var instr strings.Builder
	instr.WriteString("CITATION ")
	instr.WriteString(tag)
	for _, sw := range switches {
		if s := strings.TrimSpace(sw); s != "" {
			instr.WriteByte(' ')
			instr.WriteString(s)
		}
	}
	disp := "(" + tag + ")"
	if src := d.FindSource(tag); src != nil {
		disp = docxFormatSourceCitation(src)
	}
	return targetPara.AddField(instr.String(), disp), nil
}

// AddBibliography 在文档末尾追加包含标准BIBLIOGRAPHY域与已格式化参考文献条目的Bibliography内容控件
// 入参: title 参考文献标题（空串默认"Bibliography"）, style 可选引文风格标识
// 返回: *WordSDT 新创建的参考文献内容控件指针
func (d *WordDocument) AddBibliography(title string, style ...string) *WordSDT {
	if d == nil {
		return nil
	}
	if strings.TrimSpace(title) == "" {
		title = "Bibliography"
	}
	instr := "BIBLIOGRAPHY"
	if len(style) > 0 && strings.TrimSpace(style[0]) != "" {
		instr += " \\l " + strings.TrimSpace(style[0])
	}
	blocks := []WordBlock{
		{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				StyleID:    "Bibliography",
				SpaceAfter: 6.0,
				Runs: []WordRun{
					{Text: title, Bold: true, ExplicitBold: true, FontSize: 13.0, FieldInstr: instr},
				},
			},
		},
	}
	for _, src := range d.Sources {
		blocks = append(blocks, WordBlock{
			Kind: "paragraph",
			Paragraph: &WordParagraph{
				StyleID:    "Bibliography",
				IndentLeft: 24.0,
				FirstLine:  -24.0,
				SpaceAfter: 4.0,
				Runs:       []WordRun{{Text: docxFormatSourceBibEntry(src)}},
			},
		})
	}
	return d.AddSDT(WordSDT{
		Tag:    "Bibliography",
		Alias:  title,
		Type:   "bibliography",
		Blocks: blocks,
	})
}

// AddTableOfFigures 生成基于指定题注标签的图表目录（TOC \h \z \c "<captionLabel>"）内容控件并返回末段指针
// 入参: captionLabel 题注标签名（如"图"/"表"/"Figure"，空串默认"Figure"）, opts 可选图表目录标题与选项
// 返回: *WordParagraph 图表目录块末段指针
func (d *WordDocument) AddTableOfFigures(captionLabel string, opts ...WordTableOfFiguresOptions) *WordParagraph {
	if d == nil {
		return nil
	}
	label := strings.TrimSpace(captionLabel)
	if label == "" {
		label = "Figure"
	}
	var opt WordTableOfFiguresOptions
	if len(opts) > 0 {
		opt = opts[0]
	} else {
		opt.IncludeLabel = true
	}
	var instr strings.Builder
	instr.WriteString(`TOC \h \z `)
	if opt.IncludeLabel {
		instr.WriteString(`\c "`)
	} else {
		instr.WriteString(`\a "`)
	}
	instr.WriteString(label)
	instr.WriteByte('"')
	if opt.OmitPageNumber {
		instr.WriteString(` \n`)
	}
	d.UpdateFieldsOnOpen = true
	sec := d.docxEnsureLastSection()
	availW := math.Max(72.0, sec.PageWidth-sec.MarginLeft-sec.MarginRight-sec.Gutter)
	spec := docxParseTOCSwitches(instr.String(), 1)
	entries := d.collectTOCHeadingsWithSpec(spec)
	blocks := docxBuildTOCCacheBlocksWithStyles(entries, opt.Title, spec, availW, d.Styles)
	sdt := &WordSDT{
		Tag:       "TableOfFigures:" + label,
		Alias:     "Table of Figures",
		Type:      "docPartObj",
		Blocks:    blocks,
		TOCInstr:  instr.String(),
		isTOC:     true,
		tocTitle:  opt.Title,
		tocMaxLvl: 1,
	}
	sec.Blocks = append(sec.Blocks, WordBlock{Kind: "sdt", SDT: sdt})
	d.SDTs = docxCollectAllSDTs(d)
	if len(sdt.Blocks) > 0 && sdt.Blocks[len(sdt.Blocks)-1].Paragraph != nil {
		return sdt.Blocks[len(sdt.Blocks)-1].Paragraph
	}
	return nil
}

// ConvertTableToText 将文档中指定表格按列分隔符原地替换为段落序列并返回新建段落指针切片
// 入参: tbl 目标表格指针, sep 列分隔符（空串默认"\t"）
// 返回: []*WordParagraph 替换后的段落指针切片, error 未找到或空参数错误
func (d *WordDocument) ConvertTableToText(tbl *WordTable, sep string) ([]*WordParagraph, error) {
	if d == nil || tbl == nil {
		return nil, ErrNilArgument
	}
	paras := tbl.ConvertToText(sep)
	newBlocks := make([]WordBlock, len(paras))
	outPtrs := make([]*WordParagraph, len(paras))
	for i := range paras {
		p := paras[i]
		outPtrs[i] = &p
		newBlocks[i] = WordBlock{Kind: "paragraph", Paragraph: outPtrs[i]}
	}
	var replaceIn func(blks *[]WordBlock) bool
	replaceIn = func(blks *[]WordBlock) bool {
		for i := range *blks {
			if (*blks)[i].Table == tbl {
				next := make([]WordBlock, 0, len(*blks)-1+len(newBlocks))
				next = append(next, (*blks)[:i]...)
				next = append(next, newBlocks...)
				next = append(next, (*blks)[i+1:]...)
				*blks = next
				return true
			}
			if (*blks)[i].Table != nil {
				for ri := range (*blks)[i].Table.Rows {
					for ci := range (*blks)[i].Table.Rows[ri].Cells {
						if replaceIn(&(*blks)[i].Table.Rows[ri].Cells[ci].Blocks) {
							return true
						}
					}
				}
			}
			if (*blks)[i].SDT != nil && replaceIn(&(*blks)[i].SDT.Blocks) {
				return true
			}
		}
		return false
	}
	for _, sec := range d.Sections {
		if sec != nil && replaceIn(&sec.Blocks) {
			return outPtrs, nil
		}
	}
	return nil, fmt.Errorf("%w: target table", ErrNotFound)
}

// PromoteParagraph 将列表段落的大纲编号层级提升一级（最小至0级）
// 入参: p 目标列表段落指针
// 返回: error 参数无效错误
func (d *WordDocument) PromoteParagraph(p *WordParagraph) error {
	if d == nil || p == nil {
		return ErrNilArgument
	}
	if p.ListID <= 0 {
		return fmt.Errorf("%w: paragraph is not in a list", ErrInvalidArgument)
	}
	if p.ListLevel > 0 {
		p.ListLevel--
	}
	p.ListLabel = ""
	return nil
}

// DemoteParagraph 将列表段落的大纲编号层级降低一级（最大至8级）
// 入参: p 目标列表段落指针
// 返回: error 参数无效错误
func (d *WordDocument) DemoteParagraph(p *WordParagraph) error {
	if d == nil || p == nil {
		return ErrNilArgument
	}
	if p.ListID <= 0 {
		return fmt.Errorf("%w: paragraph is not in a list", ErrInvalidArgument)
	}
	if p.ListLevel < 8 {
		p.ListLevel++
	}
	p.ListLabel = ""
	return nil
}

// ContinuePreviousList 将目标段落的编号列表绑定续接至文档中前一个相邻列表段落的ListID
// 入参: p 目标段落指针
// 返回: error 参数空或未找到前置列表段落错误
func (d *WordDocument) ContinuePreviousList(p *WordParagraph) error {
	if d == nil || p == nil {
		return ErrNilArgument
	}
	paras := docxCollectOrderedBodyParas(d)
	idx := -1
	for i, cur := range paras {
		if cur == p {
			idx = i
			break
		}
	}
	if idx < 0 {
		return fmt.Errorf("%w: target paragraph", ErrNotFound)
	}
	for i := idx - 1; i >= 0; i-- {
		if paras[i].ListID > 0 {
			p.ListID = paras[i].ListID
			if p.ListLevel < 0 || p.ListLevel > 8 {
				p.ListLevel = paras[i].ListLevel
			}
			p.ListLabel = ""
			return nil
		}
	}
	return fmt.Errorf("%w: previous list paragraph", ErrNotFound)
}

// ConvertNumbersToText 将指定列表ID（省略或<=0时处理全部列表）的自动编号固化为段落首部静态文本Run并解除列表绑定
// 入参: listID 可选目标列表ID
// 返回: int 转换的段落总数
func (d *WordDocument) ConvertNumbersToText(listID ...int) int {
	if d == nil {
		return 0
	}
	targetID := 0
	if len(listID) > 0 {
		targetID = listID[0]
	}
	listByID := make(map[int]WordListDef, len(d.Lists))
	for _, ld := range d.Lists {
		listByID[ld.ID] = ld
	}
	counters := make(map[int][9]int)
	started := make(map[int][9]bool)
	converted := 0
	resolveLevel := func(ld WordListDef, lvl int) (WordListLevel, int) {
		var lv WordListLevel
		found := false
		for _, item := range ld.Levels {
			if item.Level == lvl {
				lv = item
				found = true
				break
			}
		}
		if !found {
			lv = WordListLevel{Level: lvl, Start: 1, Format: "decimal", Text: "%" + strconv.Itoa(lvl+1) + ".", Suffix: "tab"}
		}
		start := lv.Start
		if start == 0 && !strings.EqualFold(lv.Format, "bullet") {
			start = 1
		}
		for _, ov := range ld.Overrides {
			if ov.Level == lvl {
				if ov.LevelDef != nil {
					lv = *ov.LevelDef
				}
				if ov.StartOverride != nil {
					start = *ov.StartOverride
				}
			}
		}
		return lv, start
	}
	formatLabel := func(ld WordListDef, lvl int, c [9]int) (string, string) {
		lv, _ := resolveLevel(ld, lvl)
		if strings.EqualFold(lv.Format, "bullet") {
			txt := lv.Text
			if txt == "" {
				txt = "•"
			}
			return txt, lv.Suffix
		}
		tmpl := lv.Text
		if tmpl == "" {
			tmpl = "%" + strconv.Itoa(lvl+1) + "."
		}
		res := tmpl
		for k := 0; k < 9; k++ {
			ph := "%" + strconv.Itoa(k+1)
			if !strings.Contains(res, ph) {
				continue
			}
			klv, _ := resolveLevel(ld, k)
			fmtName := klv.Format
			if lv.IsLegal {
				fmtName = "decimal"
			}
			val := c[k]
			if val == 0 {
				val = 1
			}
			res = strings.ReplaceAll(res, ph, docxFormatNumberExt(fmtName, val))
		}
		return res, lv.Suffix
	}
	for _, p := range docxCollectOrderedBodyParas(d) {
		if p.ListID <= 0 {
			continue
		}
		if targetID > 0 && p.ListID != targetID {
			continue
		}
		lvl := max(0, min(p.ListLevel, 8))
		ld, ok := listByID[p.ListID]
		label := p.ListLabel
		suff := p.ListSuffix
		if ok {
			_, start := resolveLevel(ld, lvl)
			c := counters[p.ListID]
			st := started[p.ListID]
			if !st[lvl] {
				c[lvl] = start
				st[lvl] = true
			} else {
				c[lvl]++
			}
			for sub := lvl + 1; sub < 9; sub++ {
				c[sub] = 0
				st[sub] = false
			}
			counters[p.ListID] = c
			started[p.ListID] = st
			label, suff = formatLabel(ld, lvl, c)
		}
		if label == "" {
			label = strconv.Itoa(converted+1) + "."
		}
		var tmpl WordRun
		if len(p.Runs) > 0 {
			tmpl = docxCloneRunTextStyleTemplate(p.Runs[0])
		}
		var prefixRuns []WordRun
		switch strings.ToLower(strings.TrimSpace(suff)) {
		case "nothing":
			rLabel := docxCloneRun(tmpl)
			rLabel.Text = label
			prefixRuns = []WordRun{rLabel}
		case "space":
			rLabel := docxCloneRun(tmpl)
			rLabel.Text = label + " "
			prefixRuns = []WordRun{rLabel}
		default:
			rLabel := docxCloneRun(tmpl)
			rLabel.Text = label
			rTab := docxCloneRun(tmpl)
			rTab.Text = ""
			rTab.Tab = true
			prefixRuns = []WordRun{rLabel, rTab}
		}
		p.Runs = append(prefixRuns, p.Runs...)
		p.ClearList()
		converted++
	}
	return converted
}

// AddStandardList 注册开箱即用的标准多级列表模板（含"bullet"/"decimal"/"outline"/"chineseOfficial"/"chineseLegal"/"roman"/"alpha"）并返回numId
// 入参: preset 预设名称（支持"chineseOfficial"/"gov"/"公文"等GB/T 9704中文公文四级编号模板）
// 返回: int 新分配的列表numId
func (d *WordDocument) AddStandardList(preset string) int {
	if d == nil {
		return 0
	}
	var def WordListDef
	def.MultiLevel = true
	switch strings.ToLower(strings.TrimSpace(preset)) {
	case "bullet", "bullets":
		def.Levels = []WordListLevel{
			{Level: 0, Start: 1, Format: "bullet", Text: "•", Suffix: "tab", IndentLeft: 36, FirstLine: -18},
			{Level: 1, Start: 1, Format: "bullet", Text: "◦", Suffix: "tab", IndentLeft: 72, FirstLine: -18},
			{Level: 2, Start: 1, Format: "bullet", Text: "▪", Suffix: "tab", IndentLeft: 108, FirstLine: -18},
		}
	case "outline":
		def.Levels = []WordListLevel{
			{Level: 0, Start: 1, Format: "decimal", Text: "%1.", Suffix: "tab", IndentLeft: 24, FirstLine: -24},
			{Level: 1, Start: 1, Format: "decimal", Text: "%1.%2.", Suffix: "tab", IndentLeft: 48, FirstLine: -30},
			{Level: 2, Start: 1, Format: "decimal", Text: "%1.%2.%3.", Suffix: "tab", IndentLeft: 72, FirstLine: -36},
			{Level: 3, Start: 1, Format: "decimal", Text: "%1.%2.%3.%4.", Suffix: "tab", IndentLeft: 96, FirstLine: -42},
		}
	case "chineseofficial", "gov", "公文", "gbt9704":
		def.Levels = []WordListLevel{
			{Level: 0, Start: 1, Format: "chineseCounting", Text: "%1、", Suffix: "nothing", IndentLeft: 0, FirstLine: 32, FontFamily: "SimHei"},
			{Level: 1, Start: 1, Format: "chineseCounting", Text: "（%2）", Suffix: "nothing", IndentLeft: 0, FirstLine: 32, FontFamily: "KaiTi"},
			{Level: 2, Start: 1, Format: "decimal", Text: "%3.", Suffix: "nothing", IndentLeft: 0, FirstLine: 32, FontFamily: "FangSong"},
			{Level: 3, Start: 1, Format: "decimal", Text: "（%4）", Suffix: "nothing", IndentLeft: 0, FirstLine: 32, FontFamily: "FangSong"},
		}
	case "chineselegal":
		def.Levels = []WordListLevel{
			{Level: 0, Start: 1, Format: "chineseLegalSimplified", Text: "%1、", Suffix: "nothing", IndentLeft: 24, FirstLine: -24},
			{Level: 1, Start: 1, Format: "chineseCounting", Text: "（%2）", Suffix: "nothing", IndentLeft: 48, FirstLine: -24},
			{Level: 2, Start: 1, Format: "decimal", Text: "%3.", Suffix: "tab", IndentLeft: 72, FirstLine: -24},
		}
	case "roman":
		def.Levels = []WordListLevel{
			{Level: 0, Start: 1, Format: "upperRoman", Text: "%1.", Suffix: "tab", IndentLeft: 36, FirstLine: -18},
			{Level: 1, Start: 1, Format: "upperLetter", Text: "%2.", Suffix: "tab", IndentLeft: 72, FirstLine: -18},
			{Level: 2, Start: 1, Format: "decimal", Text: "%3.", Suffix: "tab", IndentLeft: 108, FirstLine: -18},
		}
	case "alpha":
		def.Levels = []WordListLevel{
			{Level: 0, Start: 1, Format: "lowerLetter", Text: "%1.", Suffix: "tab", IndentLeft: 36, FirstLine: -18},
			{Level: 1, Start: 1, Format: "lowerRoman", Text: "%2.", Suffix: "tab", IndentLeft: 72, FirstLine: -18},
			{Level: 2, Start: 1, Format: "decimal", Text: "%3.", Suffix: "tab", IndentLeft: 108, FirstLine: -18},
		}
	default:
		def.Levels = []WordListLevel{
			{Level: 0, Start: 1, Format: "decimal", Text: "%1.", Suffix: "tab", IndentLeft: 36, FirstLine: -18},
			{Level: 1, Start: 1, Format: "lowerLetter", Text: "%2.", Suffix: "tab", IndentLeft: 72, FirstLine: -18},
			{Level: 2, Start: 1, Format: "lowerRoman", Text: "%3.", Suffix: "tab", IndentLeft: 108, FirstLine: -18},
		}
	}
	return d.AddList(def)
}

// ResolveEffectiveStyle 按ECMA-376级联规则（DocDefaults→默认样式→BasedOn继承链→直接格式）计算段落与Run的最终生效样式
// 入参: para 可选段落指针, run 可选Run指针
// 返回: WordEffectiveStyle 生效段落属性、生效字符属性与继承链ID列表
func (d *WordDocument) ResolveEffectiveStyle(para *WordParagraph, run *WordRun) WordEffectiveStyle {
	var res WordEffectiveStyle
	res.Run.FontSize = docxDefaultFontSize
	mergeP := func(dst, src *WordParagraph) {
		if src == nil {
			return
		}
		if src.Align != "" || src.ExplicitAlign {
			dst.Align = src.Align
		}
		if src.SpaceBefore != 0 || src.ExplicitSpaceBefore {
			dst.SpaceBefore = src.SpaceBefore
		}
		if src.SpaceAfter != 0 || src.ExplicitSpaceAfter {
			dst.SpaceAfter = src.SpaceAfter
		}
		if src.LineSpacing > 0 {
			dst.LineSpacing = src.LineSpacing
			if src.LineRule != "" {
				dst.LineRule = src.LineRule
			}
		}
		if src.IndentLeft != 0 || src.ExplicitIndentLeft {
			dst.IndentLeft = src.IndentLeft
		}
		if src.IndentRight != 0 || src.ExplicitIndentRight {
			dst.IndentRight = src.IndentRight
		}
		if src.FirstLine != 0 || src.ExplicitFirstLine {
			dst.FirstLine = src.FirstLine
		}
		if src.OutlineLevel > 0 || src.ExplicitOutlineLevel {
			dst.OutlineLevel = src.OutlineLevel
		}
		if src.KeepNext {
			dst.KeepNext = true
		}
		if src.KeepLines {
			dst.KeepLines = true
		}
		if src.Shading != nil {
			dst.Shading = cloneColorPtr(src.Shading)
		}
	}
	mergeR := func(dst, src *WordRun, toggle bool) {
		if src == nil {
			return
		}
		if src.FontFamily != "" {
			dst.FontFamily = src.FontFamily
		}
		if src.FontASCII != "" {
			dst.FontASCII = src.FontASCII
		}
		if src.FontHighANSI != "" {
			dst.FontHighANSI = src.FontHighANSI
		}
		if src.FontEastAsia != "" {
			dst.FontEastAsia = src.FontEastAsia
		}
		if src.FontCS != "" {
			dst.FontCS = src.FontCS
		}
		if src.FontSize > 0 {
			dst.FontSize = src.FontSize
		}
		if src.FontSizeCS > 0 {
			dst.FontSizeCS = src.FontSizeCS
		}
		applyToggle := func(cur bool, srcVal, srcExplicit bool, dstExp *bool) bool {
			if !srcVal && !srcExplicit {
				return cur
			}
			if dstExp != nil {
				*dstExp = true
			}
			if toggle && srcVal {
				return !cur
			}
			return srcVal
		}
		dst.Bold = applyToggle(dst.Bold, src.Bold, src.ExplicitBold, &dst.ExplicitBold)
		dst.BoldCS = applyToggle(dst.BoldCS, src.BoldCS, src.ExplicitBoldCS, &dst.ExplicitBoldCS)
		dst.Italic = applyToggle(dst.Italic, src.Italic, src.ExplicitItalic, &dst.ExplicitItalic)
		dst.ItalicCS = applyToggle(dst.ItalicCS, src.ItalicCS, src.ExplicitItalicCS, &dst.ExplicitItalicCS)
		dst.Strikeout = applyToggle(dst.Strikeout, src.Strikeout, src.ExplicitStrikeout, &dst.ExplicitStrikeout)
		dst.DoubleStrike = applyToggle(dst.DoubleStrike, src.DoubleStrike, src.ExplicitDoubleStrike, &dst.ExplicitDoubleStrike)
		dst.Caps = applyToggle(dst.Caps, src.Caps, src.ExplicitCaps, &dst.ExplicitCaps)
		dst.SmallCaps = applyToggle(dst.SmallCaps, src.SmallCaps, src.ExplicitSmallCaps, &dst.ExplicitSmallCaps)
		dst.Hidden = applyToggle(dst.Hidden, src.Hidden, src.ExplicitHidden, &dst.ExplicitHidden)
		dst.WebHidden = applyToggle(dst.WebHidden, src.WebHidden, src.ExplicitWebHidden, &dst.ExplicitWebHidden)
		dst.Shadow = applyToggle(dst.Shadow, src.Shadow, false, nil)
		dst.Outline = applyToggle(dst.Outline, src.Outline, false, nil)
		dst.Emboss = applyToggle(dst.Emboss, src.Emboss, src.ExplicitEmboss, &dst.ExplicitEmboss)
		dst.Imprint = applyToggle(dst.Imprint, src.Imprint, src.ExplicitImprint, &dst.ExplicitImprint)
		if src.Underline || src.ExplicitUnderline || src.UnderlineStyle != "" {
			dst.Underline = src.Underline
			dst.UnderlineStyle = src.UnderlineStyle
			dst.ExplicitUnderline = true
		}
		if src.Color.A > 0 || src.ColorAuto {
			dst.Color = src.Color
			dst.ColorAuto = src.ColorAuto
		}
		if src.Highlight != nil {
			dst.Highlight = cloneColorPtr(src.Highlight)
		}
		if src.Shading != nil {
			dst.Shading = cloneColorPtr(src.Shading)
		}
		if src.Superscript {
			dst.Superscript = true
			dst.Subscript = false
		}
		if src.Subscript {
			dst.Subscript = true
			dst.Superscript = false
		}
	}
	if d != nil && d.DocDefaults != nil {
		mergeP(&res.Paragraph, d.DocDefaults.Paragraph)
		mergeR(&res.Run, d.DocDefaults.Run, false)
	}
	collectChain := func(startID string) []*WordStyleDef {
		if d == nil || strings.TrimSpace(startID) == "" {
			return nil
		}
		var rev []*WordStyleDef
		seen := make(map[string]bool)
		curID := strings.TrimSpace(startID)
		for curID != "" && !seen[strings.ToLower(curID)] {
			seen[strings.ToLower(curID)] = true
			st := d.FindStyle(curID)
			if st == nil {
				break
			}
			rev = append(rev, st)
			curID = strings.TrimSpace(st.BasedOn)
		}
		for i, j := 0, len(rev)-1; i < j; i, j = i+1, j-1 {
			rev[i], rev[j] = rev[j], rev[i]
		}
		return rev
	}
	pStyleID := ""
	if para != nil && strings.TrimSpace(para.StyleID) != "" {
		pStyleID = para.StyleID
	} else if d != nil {
		if defP := d.DefaultStyle("paragraph"); defP != nil {
			pStyleID = defP.ID
		}
	}
	var psR WordRun
	hasPsR := false
	for _, st := range collectChain(pStyleID) {
		res.Chain = append(res.Chain, st.ID)
		mergeP(&res.Paragraph, st.Paragraph)
		if st.Run != nil {
			hasPsR = true
			mergeR(&psR, st.Run, false)
		}
	}
	if hasPsR {
		mergeR(&res.Run, &psR, true)
	}
	if para != nil {
		mergeP(&res.Paragraph, para)
		res.Paragraph.StyleID = para.StyleID
	}
	if run != nil && strings.TrimSpace(run.StyleID) != "" {
		var csR WordRun
		hasCsR := false
		for _, st := range collectChain(run.StyleID) {
			res.Chain = append(res.Chain, st.ID)
			if st.Run != nil {
				hasCsR = true
				mergeR(&csR, st.Run, false)
			}
		}
		if hasCsR {
			mergeR(&res.Run, &csR, true)
		}
	}
	if run != nil {
		mergeR(&res.Run, run, false)
		res.Run.StyleID = run.StyleID
	}
	return res
}

// RenameStyle 重命名样式ID（及可选显示名）并级联改写全文档所有段落、Run、表格、列表与样式继承引用
// 入参: oldID 原样式ID, newID 新样式ID, newName 可选新样式显示名称
// 返回: error 参数空、冲突或原样式不存在错误
func (d *WordDocument) RenameStyle(oldID, newID string, newName ...string) error {
	if d == nil {
		return ErrNilArgument
	}
	oldID = strings.TrimSpace(oldID)
	newID = strings.TrimSpace(newID)
	if oldID == "" || newID == "" {
		return fmt.Errorf("%w: empty style id", ErrInvalidArgument)
	}
	idx := -1
	for i := range d.Styles {
		if strings.EqualFold(strings.TrimSpace(d.Styles[i].ID), oldID) {
			idx = i
		} else if strings.EqualFold(strings.TrimSpace(d.Styles[i].ID), newID) {
			return fmt.Errorf("%w: style %q already exists", ErrInvalidArgument, newID)
		}
	}
	if idx < 0 {
		return fmt.Errorf("%w: style %q", ErrNotFound, oldID)
	}
	origID := d.Styles[idx].ID
	d.Styles[idx].ID = newID
	if len(newName) > 0 && strings.TrimSpace(newName[0]) != "" {
		d.Styles[idx].Name = strings.TrimSpace(newName[0])
	}
	if d.deletedStyles == nil {
		d.deletedStyles = make(map[string]bool)
	}
	for k := range d.deletedStyles {
		if strings.EqualFold(strings.TrimSpace(k), newID) {
			delete(d.deletedStyles, k)
		}
	}
	if !strings.EqualFold(origID, newID) {
		d.deletedStyles[origID] = true
	}
	if d.modifiedStyles == nil {
		d.modifiedStyles = make(map[string]bool)
	}
	if origID != newID {
		for k := range d.modifiedStyles {
			if strings.EqualFold(strings.TrimSpace(k), origID) {
				delete(d.modifiedStyles, k)
			}
		}
	}
	d.modifiedStyles[newID] = true
	docxRewriteDocStyleRefs(d, map[string]string{strings.ToLower(origID): newID})
	return nil
}

// ReplaceStyle 将整份文档中所有对fromID样式的段落、Run、表格与列表引用批量替换为toID并返回替换总数
// 入参: fromID 原样式ID, toID 目标样式ID
// 返回: int 替换引用总数
func (d *WordDocument) ReplaceStyle(fromID, toID string) int {
	if d == nil || strings.TrimSpace(fromID) == "" {
		return 0
	}
	return docxRewriteDocStyleRefs(d, map[string]string{strings.ToLower(strings.TrimSpace(fromID)): strings.TrimSpace(toID)})
}

// InsertInlineSDT 在目标段落的指定Run索引位置插入行内内容控件并更新文档SDT索引
// 入参: para 目标段落指针, runIdx 插入位置0基索引, sdt 内容控件定义
// 返回: *WordSDT 插入后的内容控件指针, error 参数或越界错误
func (d *WordDocument) InsertInlineSDT(para *WordParagraph, runIdx int, sdt WordSDT) (*WordSDT, error) {
	if d == nil || para == nil {
		return nil, ErrNilArgument
	}
	if runIdx < 0 || runIdx > len(para.Runs) {
		return nil, fmt.Errorf("%w: run index %d out of range [0,%d]", ErrOutOfRange, runIdx, len(para.Runs))
	}
	cp := docxCloneSDT(&sdt)
	if cp.ID == "" {
		cp.ID = docxNextSDTID(d)
	}
	if _, err := para.InsertRun(runIdx, WordRun{SDT: cp}); err != nil {
		return nil, err
	}
	d.SDTs = docxCollectAllSDTs(d)
	return para.Runs[runIdx].SDT, nil
}

// DeleteSDT 按Tag递归删除文档正文、表格（含行与单元格SDT及其OuterSDT链）、页眉页脚、文本框、脚注、尾注与批注中的全部块级与行内内容控件，keepContent为true时原地解包保留内部内容
// 入参: tag 目标SDT标签名（大小写不敏感）, keepContent 是否保留内部块或Run内容
// 返回: int 删除的SDT总数
func (d *WordDocument) DeleteSDT(tag string, keepContent bool) int {
	if d == nil || strings.TrimSpace(tag) == "" {
		return 0
	}
	want := strings.TrimSpace(tag)
	removed := 0
	countedChain := make(map[*WordSDT]bool)
	stripChain := func(head *WordSDT) (*WordSDT, bool) {
		if head == nil {
			return nil, false
		}
		var chain []*WordSDT
		seen := make(map[*WordSDT]bool)
		for cur := head; cur != nil && !seen[cur]; cur = cur.OuterSDT {
			seen[cur] = true
			chain = append(chain, cur)
		}
		if !keepContent {
			outerHit := -1
			for i, cur := range chain {
				if strings.EqualFold(strings.TrimSpace(cur.Tag), want) {
					if !countedChain[cur] {
						countedChain[cur] = true
						removed++
					}
					outerHit = i
				}
			}
			if outerHit < 0 {
				return head, false
			}
			if outerHit+1 < len(chain) {
				return chain[outerHit+1], true
			}
			return nil, true
		}
		var kept []*WordSDT
		hit := false
		for _, cur := range chain {
			if strings.EqualFold(strings.TrimSpace(cur.Tag), want) {
				hit = true
				if !countedChain[cur] {
					countedChain[cur] = true
					removed++
				}
				continue
			}
			kept = append(kept, cur)
		}
		if !hit {
			return head, false
		}
		for i := 0; i < len(kept); i++ {
			if i+1 < len(kept) {
				kept[i].OuterSDT = kept[i+1]
			} else {
				kept[i].OuterSDT = nil
			}
		}
		if len(kept) == 0 {
			return nil, true
		}
		return kept[0], true
	}
	var processRuns func(runs []WordRun) []WordRun
	var processBlocks func(blks []WordBlock) []WordBlock
	var processShape func(sh *WordShape)
	var flattenBlocksToRuns func(blks []WordBlock) []WordRun
	keptEmptyOuter := make(map[*WordSDT]bool)
	flattenBlocksToRuns = func(blks []WordBlock) []WordRun {
		var flat []WordRun
		for _, b := range blks {
			switch docxNormalizeBlockKind(b) {
			case "paragraph":
				if b.Paragraph != nil {
					if b.Paragraph.MathPara != nil {
						for _, im := range docxDemoteMathParaToInline(b.Paragraph.MathPara) {
							flat = append(flat, WordRun{Math: im})
						}
					}
					flat = append(flat, b.Paragraph.Runs...)
				}
			case "sdt":
				if b.SDT != nil {
					flat = append(flat, WordRun{SDT: b.SDT})
				}
			case "table":
				if b.Table != nil {
					for ri := range b.Table.Rows {
						for ci := range b.Table.Rows[ri].Cells {
							flat = append(flat, flattenBlocksToRuns(b.Table.Rows[ri].Cells[ci].Blocks)...)
						}
					}
				}
			case "altChunk":
				if b.AltChunk != nil {
					flat = append(flat, flattenBlocksToRuns(b.AltChunk.Blocks)...)
				}
			}
		}
		return flat
	}
	var markMatchingSDTsInBlocks func(blks []WordBlock)
	var markMatchingSDTsInRuns func(runs []WordRun)
	var markMatchingSDTChain func(s *WordSDT)
	markMatchingSDTChain = func(s *WordSDT) {
		seen := make(map[*WordSDT]bool)
		for cur := s; cur != nil && !seen[cur]; cur = cur.OuterSDT {
			seen[cur] = true
			if strings.EqualFold(strings.TrimSpace(cur.Tag), want) {
				countedChain[cur] = true
			}
		}
	}
	markMatchingSDTsInRuns = func(runs []WordRun) {
		for i := range runs {
			if runs[i].SDT != nil {
				markMatchingSDTChain(runs[i].SDT)
				markMatchingSDTsInRuns(runs[i].SDT.Runs)
				markMatchingSDTsInBlocks(runs[i].SDT.Blocks)
			}
			if runs[i].Shape != nil {
				var walkSh func(sh *WordShape)
				walkSh = func(sh *WordShape) {
					if sh == nil {
						return
					}
					markMatchingSDTsInBlocks(sh.Blocks)
					for _, ch := range sh.Children {
						walkSh(ch)
					}
				}
				walkSh(runs[i].Shape)
			}
			if runs[i].VML != nil {
				for _, vblks := range runs[i].VML.textBoxes {
					markMatchingSDTsInBlocks(vblks)
				}
			}
			if runs[i].Ruby != nil {
				markMatchingSDTsInRuns(runs[i].Ruby.Base)
				markMatchingSDTsInRuns(runs[i].Ruby.RubyText)
			}
			if len(runs[i].IfTrueRuns) > 0 {
				markMatchingSDTsInRuns(runs[i].IfTrueRuns)
			}
			if len(runs[i].IfFalseRuns) > 0 {
				markMatchingSDTsInRuns(runs[i].IfFalseRuns)
			}
		}
	}
	markMatchingSDTsInBlocks = func(blks []WordBlock) {
		for i := range blks {
			switch docxNormalizeBlockKind(blks[i]) {
			case "sdt":
				if blks[i].SDT != nil {
					markMatchingSDTChain(blks[i].SDT)
					markMatchingSDTsInBlocks(blks[i].SDT.Blocks)
					markMatchingSDTsInRuns(blks[i].SDT.Runs)
				}
			case "paragraph":
				if blks[i].Paragraph != nil {
					markMatchingSDTsInRuns(blks[i].Paragraph.Runs)
				}
			case "table":
				if blks[i].Table != nil {
					for ri := range blks[i].Table.Rows {
						markMatchingSDTChain(blks[i].Table.Rows[ri].SDT)
						for ci := range blks[i].Table.Rows[ri].Cells {
							markMatchingSDTChain(blks[i].Table.Rows[ri].Cells[ci].SDT)
							markMatchingSDTsInBlocks(blks[i].Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				}
			case "altChunk":
				if blks[i].AltChunk != nil {
					markMatchingSDTsInBlocks(blks[i].AltChunk.Blocks)
				}
			}
		}
	}
	processShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		if len(sh.Blocks) > 0 {
			sh.Blocks = processBlocks(sh.Blocks)
		}
		for _, ch := range sh.Children {
			processShape(ch)
		}
	}
	processRuns = func(runs []WordRun) []WordRun {
		out := make([]WordRun, 0, len(runs))
		for _, r := range runs {
			if r.SDT != nil {
				head := r.SDT
				newSDT, hit := stripChain(head)
				if hit {
					if !keepContent {
						if newSDT == nil {
							continue
						}
						if keptEmptyOuter[newSDT] {
							continue
						}
						keptEmptyOuter[newSDT] = true
						oldRuns := newSDT.Runs
						oldBlocks := newSDT.Blocks
						newSDT.Runs = nil
						newSDT.Blocks = nil
						if len(oldRuns) > 0 {
							_ = processRuns(oldRuns)
						}
						if len(oldBlocks) > 0 {
							_ = processBlocks(oldBlocks)
						}
						r.SDT = newSDT
						out = append(out, r)
						continue
					}
					subRuns := processRuns(head.Runs)
					subBlocks := processBlocks(head.Blocks)
					if newSDT == nil {
						out = append(out, subRuns...)
						if len(subBlocks) > 0 {
							out = append(out, flattenBlocksToRuns(subBlocks)...)
						}
						continue
					}
					if newSDT == head {
						newSDT.Runs = subRuns
						newSDT.Blocks = subBlocks
					} else {
						newSDT.Runs = append(newSDT.Runs, subRuns...)
						newSDT.Blocks = append(newSDT.Blocks, subBlocks...)
					}
					r.SDT = newSDT
				} else {
					r.SDT.Runs = processRuns(r.SDT.Runs)
					r.SDT.Blocks = processBlocks(r.SDT.Blocks)
				}
			}
			if r.Shape != nil {
				processShape(r.Shape)
			}
			if r.VML != nil {
				for k, vblks := range r.VML.textBoxes {
					r.VML.textBoxes[k] = processBlocks(vblks)
				}
			}
			if r.Ruby != nil {
				r.Ruby.Base = processRuns(r.Ruby.Base)
				r.Ruby.RubyText = processRuns(r.Ruby.RubyText)
			}
			if len(r.IfTrueRuns) > 0 {
				r.IfTrueRuns = processRuns(r.IfTrueRuns)
			}
			if len(r.IfFalseRuns) > 0 {
				r.IfFalseRuns = processRuns(r.IfFalseRuns)
			}
			out = append(out, r)
		}
		return out
	}
	processBlocks = func(blks []WordBlock) []WordBlock {
		out := make([]WordBlock, 0, len(blks))
		for _, blk := range blks {
			switch docxNormalizeBlockKind(blk) {
			case "sdt":
				if blk.SDT != nil {
					head := blk.SDT
					newSDT, hit := stripChain(head)
					if hit {
						if !keepContent {
							if newSDT == nil {
								continue
							}
							if keptEmptyOuter[newSDT] {
								continue
							}
							keptEmptyOuter[newSDT] = true
							oldBlocks := newSDT.Blocks
							oldRuns := newSDT.Runs
							newSDT.Blocks = nil
							newSDT.Runs = nil
							if len(oldBlocks) > 0 {
								_ = processBlocks(oldBlocks)
							}
							if len(oldRuns) > 0 {
								_ = processRuns(oldRuns)
							}
							blk.SDT = newSDT
							out = append(out, blk)
							continue
						}
						subBlocks := processBlocks(head.Blocks)
						subRuns := processRuns(head.Runs)
						if newSDT == nil {
							out = append(out, subBlocks...)
							if len(subRuns) > 0 {
								out = append(out, WordBlock{Kind: "paragraph", Paragraph: &WordParagraph{Runs: subRuns}})
							}
							continue
						}
						if newSDT == head {
							newSDT.Blocks = subBlocks
							newSDT.Runs = subRuns
						} else {
							newSDT.Blocks = append(newSDT.Blocks, subBlocks...)
							newSDT.Runs = append(newSDT.Runs, subRuns...)
						}
						blk.SDT = newSDT
						out = append(out, blk)
						continue
					}
					blk.SDT.Blocks = processBlocks(blk.SDT.Blocks)
					blk.SDT.Runs = processRuns(blk.SDT.Runs)
					out = append(out, blk)
					continue
				}
			case "paragraph":
				if blk.Paragraph != nil {
					blk.Paragraph.Runs = processRuns(blk.Paragraph.Runs)
				}
			case "table":
				if blk.Table != nil {
					tbl := blk.Table
					dropRows := make([]bool, len(tbl.Rows))
					rowDropped := false
					for ri := range tbl.Rows {
						if tbl.Rows[ri].SDT != nil {
							newSDT, hit := stripChain(tbl.Rows[ri].SDT)
							if hit && !keepContent {
								dropRows[ri] = true
								rowDropped = true
								continue
							}
							tbl.Rows[ri].SDT = newSDT
						}
					}
					if rowDropped {
						findCellAtCol := func(r *WordTableRow, targetCol int) *WordTableCell {
							col := r.GridBefore
							for ci := range r.Cells {
								sp := max(r.Cells[ci].ColSpan, 1)
								if col == targetCol {
									return &r.Cells[ci]
								}
								col += sp
							}
							return nil
						}
						for ri := range tbl.Rows {
							if !dropRows[ri] {
								continue
							}
							nextKept := -1
							for nr := ri + 1; nr < len(tbl.Rows); nr++ {
								if !dropRows[nr] {
									nextKept = nr
									break
								}
							}
							if nextKept < 0 {
								continue
							}
							col := tbl.Rows[ri].GridBefore
							for ci := range tbl.Rows[ri].Cells {
								c := &tbl.Rows[ri].Cells[ci]
								span := max(c.ColSpan, 1)
								if !c.VMergeContinue {
									contChain := true
									for mr := ri + 1; mr <= nextKept; mr++ {
										mc := findCellAtCol(&tbl.Rows[mr], col)
										if mc == nil || !mc.VMergeContinue {
											contChain = false
											break
										}
									}
									if contChain {
										nc := findCellAtCol(&tbl.Rows[nextKept], col)
										if nc != nil {
											nc.VMergeContinue = false
											if !docxBlocksHasEffectiveContent(nc.Blocks) && docxBlocksHasEffectiveContent(c.Blocks) {
												nc.Blocks = docxCloneBlocks(c.Blocks)
												markMatchingSDTsInBlocks(nc.Blocks)
											}
											if nc.Shading == nil && c.Shading != nil {
												nc.Shading = cloneColorPtr(c.Shading)
											}
											if nc.ShadingPaint == nil && c.ShadingPaint != nil {
												nc.ShadingPaint = cloneScenePaintPtr(c.ShadingPaint)
											}
											if nc.VerticalAlign == "" {
												nc.VerticalAlign = c.VerticalAlign
											}
											if nc.TextDirection == "" {
												nc.TextDirection = c.TextDirection
											}
											if nc.Width == 0 && c.Width > 0 {
												nc.Width = c.Width
												nc.WidthType = c.WidthType
											}
											if nc.WidthPct == 0 && c.WidthPct > 0 {
												nc.WidthPct = c.WidthPct
											}
											if nc.ColSpan <= 0 && c.ColSpan > 1 {
												nc.ColSpan = c.ColSpan
											}
										}
									}
								}
								col += span
							}
						}
					}
					keptRows := make([]WordTableRow, 0, len(tbl.Rows))
					for ri := range tbl.Rows {
						if dropRows[ri] {
							continue
						}
						row := tbl.Rows[ri]
						for ci := range row.Cells {
							cell := &row.Cells[ci]
							if cell.SDT != nil {
								newSDT, hit := stripChain(cell.SDT)
								cell.SDT = newSDT
								if hit && !keepContent {
									cell.Blocks = nil
									continue
								}
							}
							cell.Blocks = processBlocks(cell.Blocks)
						}
						keptRows = append(keptRows, row)
					}
					tbl.Rows = keptRows
					if rowDropped && len(tbl.Rows) == 0 {
						continue
					}
					if rowDropped {
						tbl.sharedHBorders = nil
						tbl.sharedVBorders = nil
						docxCleanOrphanTableVMerge(tbl)
						docxComputeTableRowSpans(tbl)
					}
				}
			case "altChunk":
				if blk.AltChunk != nil {
					blk.AltChunk.Blocks = processBlocks(blk.AltChunk.Blocks)
				}
			}
			out = append(out, blk)
		}
		return out
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		sec.Blocks = processBlocks(sec.Blocks)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				hf.Blocks = processBlocks(hf.Blocks)
			}
		}
	}
	for i := range d.Footnotes {
		d.Footnotes[i].Blocks = processBlocks(d.Footnotes[i].Blocks)
	}
	for i := range d.Endnotes {
		d.Endnotes[i].Blocks = processBlocks(d.Endnotes[i].Blocks)
	}
	for i := range d.Comments {
		d.Comments[i].Blocks = processBlocks(d.Comments[i].Blocks)
	}
	d.FootnoteSeparator = processBlocks(d.FootnoteSeparator)
	d.FootnoteContinuationSeparator = processBlocks(d.FootnoteContinuationSeparator)
	d.FootnoteContinuationNotice = processBlocks(d.FootnoteContinuationNotice)
	d.EndnoteSeparator = processBlocks(d.EndnoteSeparator)
	d.EndnoteContinuationSeparator = processBlocks(d.EndnoteContinuationSeparator)
	d.EndnoteContinuationNotice = processBlocks(d.EndnoteContinuationNotice)
	d.SDTs = docxCollectAllSDTs(d)
	return removed
}

// SetAllSDTsTextByTag 批量更新文档中所有匹配Tag的块级与行内内容控件文本并返回更新数量
// 入参: tag 目标SDT标签名, text 目标文本
// 返回: int 更新的SDT数量
func (d *WordDocument) SetAllSDTsTextByTag(tag, text string) int {
	if d == nil || strings.TrimSpace(tag) == "" {
		return 0
	}
	sdts := d.FindSDTsByTag(tag)
	for _, s := range sdts {
		docxSetSDTText(s, text)
		s.ShowingPlaceholder = false
	}
	return len(sdts)
}

// DeleteRepeatingSectionItem 按0基索引从匹配Tag的重复节内容控件（支持块级与表格行级）删除指定重复条目
// 入参: tag 重复节SDT标签名, index 待删除条目的0基索引
// 返回: error 未找到或越界错误
func (d *WordDocument) DeleteRepeatingSectionItem(tag string, index int) error {
	if d == nil {
		return ErrNilArgument
	}
	if index < 0 {
		return fmt.Errorf("%w: repeating section item index %d", ErrOutOfRange, index)
	}
	want := strings.TrimSpace(tag)
	if sdt := d.FindSDTByTag(want); sdt != nil {
		itemIdx := 0
		for bi := range sdt.Blocks {
			if docxNormalizeBlockKind(sdt.Blocks[bi]) == "sdt" && sdt.Blocks[bi].SDT != nil && strings.EqualFold(strings.TrimSpace(sdt.Blocks[bi].SDT.Type), "repeatingSectionItem") {
				if itemIdx == index {
					sdt.Blocks = append(sdt.Blocks[:bi], sdt.Blocks[bi+1:]...)
					d.SDTs = docxCollectAllSDTs(d)
					return nil
				}
				itemIdx++
			}
		}
		if itemIdx > 0 {
			return fmt.Errorf("%w: repeating section item index %d out of [0,%d)", ErrOutOfRange, index, itemIdx)
		}
	}
	for _, tbl := range d.Tables() {
		itemIdx := 0
		for ri := range tbl.Rows {
			rs := tbl.Rows[ri].SDT
			if rs == nil {
				continue
			}
			matchedRep := false
			for cur := rs; cur != nil; cur = cur.OuterSDT {
				if strings.EqualFold(strings.TrimSpace(cur.Tag), want) {
					matchedRep = true
					break
				}
			}
			if matchedRep {
				if itemIdx == index {
					if err := tbl.DeleteRow(ri); err != nil {
						return err
					}
					d.SDTs = docxCollectAllSDTs(d)
					return nil
				}
				itemIdx++
			}
		}
		if itemIdx > 0 {
			return fmt.Errorf("%w: repeating section item index %d out of [0,%d)", ErrOutOfRange, index, itemIdx)
		}
	}
	return fmt.Errorf("%w: repeating section %q", ErrNotFound, tag)
}

// AddFormField 向目标段落（nil时新建段落）末尾追加传统表单域（FORMTEXT/FORMCHECKBOX/FORMDROPDOWN）Run
// 入参: para 可选目标段落指针, field 表单域定义
// 返回: *WordRun 新追加的表单域Run指针, error 参数错误
func (d *WordDocument) AddFormField(para *WordParagraph, field WordFormField) (*WordRun, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if para == nil {
		para = d.AddParagraph(WordParagraph{})
	}
	ff := field
	if len(field.ListEntries) > 0 {
		ff.ListEntries = append([]string(nil), field.ListEntries...)
	}
	if field.Enabled != nil {
		v := *field.Enabled
		ff.Enabled = &v
	}
	instr := "FORMTEXT"
	switch strings.ToLower(strings.TrimSpace(ff.Type)) {
	case "checkbox", "formcheckbox":
		ff.Type = "checkbox"
		instr = "FORMCHECKBOX"
	case "dropdown", "formdropdown":
		ff.Type = "dropdown"
		instr = "FORMDROPDOWN"
	default:
		ff.Type = "text"
		instr = "FORMTEXT"
	}
	disp := docxFormFieldDisplayText(&ff)
	para.Runs = append(para.Runs, WordRun{
		Text:       disp,
		FieldInstr: instr,
		FormField:  &ff,
	})
	return &para.Runs[len(para.Runs)-1], nil
}

// DeleteFormField 按表单域名称（大小写不敏感）递归从文档正文、页眉页脚、脚注、尾注、批注、文本框与行内SDT中移除对应表单域Run（未找到返回ErrNotFound）
// 入参: name 目标表单域名称
// 返回: error 空文档或未找到错误
func (d *WordDocument) DeleteFormField(name string) error {
	if d == nil {
		return ErrNilArgument
	}
	want := strings.TrimSpace(name)
	if want == "" {
		return fmt.Errorf("%w: empty form field name", ErrInvalidArgument)
	}
	found := false
	var stripRuns func(runs []WordRun) []WordRun
	stripRuns = func(runs []WordRun) []WordRun {
		kept := runs[:0]
		for _, r := range runs {
			if r.FormField != nil && strings.EqualFold(strings.TrimSpace(r.FormField.Name), want) {
				found = true
				continue
			}
			if r.SDT != nil && len(r.SDT.Runs) > 0 {
				r.SDT.Runs = stripRuns(r.SDT.Runs)
			}
			kept = append(kept, r)
		}
		return kept
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "paragraph" && node.Paragraph != nil {
			node.Paragraph.Runs = stripRuns(node.Paragraph.Runs)
		} else if node.Kind == "sdt" && node.SDT != nil && len(node.SDT.Runs) > 0 {
			node.SDT.Runs = stripRuns(node.SDT.Runs)
		}
		return true
	})
	if !found {
		return fmt.Errorf("%w: form field %q", ErrNotFound, name)
	}
	return nil
}

// AddTableBookmark 在表格指定行列范围绑定带colFirst/colLast列跨度属性的书签并登记至文档书签表
// 入参: name 书签名称, tbl 目标表格指针, startRow 起始行, endRow 结束行, colFirst 起始列, colLast 结束列
// 返回: error 参数或越界错误
func (d *WordDocument) AddTableBookmark(name string, tbl *WordTable, startRow, endRow, colFirst, colLast int) error {
	if d == nil || tbl == nil {
		return ErrNilArgument
	}
	name = strings.TrimSpace(name)
	if name == "" {
		return fmt.Errorf("%w: empty bookmark name", ErrInvalidArgument)
	}
	if startRow > endRow {
		startRow, endRow = endRow, startRow
	}
	if colFirst > colLast {
		colFirst, colLast = colLast, colFirst
	}
	if startRow < 0 || endRow >= len(tbl.Rows) || colFirst < 0 {
		return ErrOutOfRange
	}
	for r := startRow; r <= endRow; r++ {
		for c := colFirst; c <= colLast; c++ {
			cell := tbl.Cell(r, c)
			if cell == nil {
				continue
			}
			if len(cell.Blocks) == 0 {
				cell.AddParagraph("")
			}
			for bi := range cell.Blocks {
				if cell.Blocks[bi].Paragraph != nil && !docxStringSliceContains(cell.Blocks[bi].Paragraph.Bookmarks, name) {
					cell.Blocks[bi].Paragraph.Bookmarks = append(cell.Blocks[bi].Paragraph.Bookmarks, name)
				}
			}
		}
	}
	maxID := 0
	updated := false
	for i := range d.Bookmarks {
		if id, err := strconv.Atoi(strings.TrimSpace(d.Bookmarks[i].ID)); err == nil && id > maxID {
			maxID = id
		}
		if d.Bookmarks[i].Name == name {
			d.Bookmarks[i].ColFirst = colFirst
			d.Bookmarks[i].ColLast = colLast
			d.Bookmarks[i].HasColSpan = true
			updated = true
		}
	}
	if !updated {
		d.Bookmarks = append(d.Bookmarks, WordBookmark{
			ID:         strconv.Itoa(maxID + 1),
			Name:       name,
			ColFirst:   colFirst,
			ColLast:    colLast,
			HasColSpan: true,
		})
	}
	return nil
}

// SetBookmarkBlocks 将指定书签起止之间的片段精准替换为新WordBlock切片，保留同段书签外文本并确保纯表格/SDT块正确锚定书签（未找到返回ErrNotFound）
// 入参: name 书签名称, blocks 待替换块切片
// 返回: error 空参数或书签未找到错误
func (d *WordDocument) SetBookmarkBlocks(name string, blocks []WordBlock) error {
	if d == nil {
		return ErrNilArgument
	}
	name = strings.TrimSpace(name)
	if name == "" {
		return fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
	}
	cloned := docxCloneBlocks(blocks)
	var tagBlocksBookmark func(blks []WordBlock) bool
	tagBlocksBookmark = func(blks []WordBlock) bool {
		tagged := false
		for bi := range blks {
			if blks[bi].Paragraph != nil {
				if !docxStringSliceContains(blks[bi].Paragraph.Bookmarks, name) {
					blks[bi].Paragraph.Bookmarks = append(blks[bi].Paragraph.Bookmarks, name)
				}
				tagged = true
			} else if blks[bi].Table != nil {
				for ri := range blks[bi].Table.Rows {
					for ci := range blks[bi].Table.Rows[ri].Cells {
						cell := &blks[bi].Table.Rows[ri].Cells[ci]
						if len(cell.Blocks) == 0 {
							cell.Blocks = []WordBlock{{Kind: "paragraph", Paragraph: &WordParagraph{}}}
						}
						if tagBlocksBookmark(cell.Blocks) {
							tagged = true
						}
					}
				}
			} else if blks[bi].SDT != nil {
				if tagBlocksBookmark(blks[bi].SDT.Blocks) {
					tagged = true
				}
			}
		}
		return tagged
	}
	if len(cloned) > 0 {
		tagBlocksBookmark(cloned)
	}
	stripName := func(list []string) []string {
		if len(list) == 0 {
			return list
		}
		out := make([]string, 0, len(list))
		for _, item := range list {
			if item != name {
				out = append(out, item)
			}
		}
		return out
	}
	cloneRuns := func(src []WordRun) []WordRun {
		if len(src) == 0 {
			return nil
		}
		out := make([]WordRun, len(src))
		for i := range src {
			out[i] = docxCloneRun(src[i])
		}
		return out
	}
	tableCellsWithBM := func(tbl *WordTable) (matched int, total int) {
		if tbl == nil {
			return 0, 0
		}
		for ri := range tbl.Rows {
			for ci := range tbl.Rows[ri].Cells {
				total++
				cell := &tbl.Rows[ri].Cells[ci]
				has := false
				for _, cb := range cell.Blocks {
					if cb.Paragraph != nil {
						if docxStringSliceContains(cb.Paragraph.Bookmarks, name) {
							has = true
							break
						}
						for _, r := range cb.Paragraph.Runs {
							if docxStringSliceContains(r.BookmarkNames, name) {
								has = true
								break
							}
						}
						if has {
							break
						}
					}
				}
				if has {
					matched++
				}
			}
		}
		return matched, total
	}
	var replaceIn func(list *[]WordBlock) bool
	replaceIn = func(list *[]WordBlock) bool {
		first, last := -1, -1
		for i := range *list {
			has := false
			if (*list)[i].Paragraph != nil {
				p := (*list)[i].Paragraph
				has = docxStringSliceContains(p.Bookmarks, name)
				if !has {
					for _, r := range p.Runs {
						if docxStringSliceContains(r.BookmarkNames, name) {
							has = true
							break
						}
					}
				}
			} else if (*list)[i].Table != nil {
				matched, total := tableCellsWithBM((*list)[i].Table)
				if total > 0 && matched == total && (total > 1 || first >= 0) {
					has = true
				}
			}
			if has {
				if first < 0 {
					first = i
				}
				last = i
			}
		}
		if first >= 0 {
			var prefixRuns, suffixRuns []WordRun
			var firstPara, lastPara *WordParagraph
			if (*list)[first].Paragraph != nil {
				p := (*list)[first].Paragraph
				firstPara = p
				if !docxStringSliceContains(p.Bookmarks, name) {
					for ri, r := range p.Runs {
						if docxStringSliceContains(r.BookmarkNames, name) {
							prefixRuns = cloneRuns(p.Runs[:ri])
							break
						}
					}
				}
			}
			if (*list)[last].Paragraph != nil {
				p := (*list)[last].Paragraph
				lastPara = p
				if !docxStringSliceContains(p.Bookmarks, name) {
					lastHit := -1
					for ri, r := range p.Runs {
						if docxStringSliceContains(r.BookmarkNames, name) {
							lastHit = ri
						}
					}
					if lastHit >= 0 && lastHit+1 < len(p.Runs) {
						suffixRuns = cloneRuns(p.Runs[lastHit+1:])
					}
				}
			}
			if first == last && firstPara != nil && (len(prefixRuns) > 0 || len(suffixRuns) > 0) {
				if len(cloned) == 1 && docxNormalizeBlockKind(cloned[0]) == "paragraph" && cloned[0].Paragraph != nil {
					midRuns := cloneRuns(cloned[0].Paragraph.Runs)
					if len(midRuns) == 0 {
						midRuns = []WordRun{{pointBookmark: true, BookmarkNames: []string{name}}}
					} else {
						for ri := range midRuns {
							if !docxStringSliceContains(midRuns[ri].BookmarkNames, name) {
								midRuns[ri].BookmarkNames = append(midRuns[ri].BookmarkNames, name)
							}
						}
					}
					merged := make([]WordRun, 0, len(prefixRuns)+len(midRuns)+len(suffixRuns))
					merged = append(merged, prefixRuns...)
					merged = append(merged, midRuns...)
					merged = append(merged, suffixRuns...)
					firstPara.Runs = merged
					firstPara.Bookmarks = stripName(firstPara.Bookmarks)
					return true
				}
				if len(cloned) == 0 {
					merged := make([]WordRun, 0, len(prefixRuns)+1+len(suffixRuns))
					merged = append(merged, prefixRuns...)
					merged = append(merged, WordRun{pointBookmark: true, BookmarkNames: []string{name}})
					merged = append(merged, suffixRuns...)
					firstPara.Runs = merged
					firstPara.Bookmarks = stripName(firstPara.Bookmarks)
					return true
				}
			}
			var rep []WordBlock
			if len(prefixRuns) > 0 && firstPara != nil {
				preP := docxCloneParagraph(firstPara)
				preP.Runs = prefixRuns
				preP.Bookmarks = stripName(preP.Bookmarks)
				rep = append(rep, WordBlock{Kind: "paragraph", Paragraph: preP})
			}
			if len(cloned) > 0 {
				rep = append(rep, cloned...)
			} else if len(prefixRuns) == 0 && len(suffixRuns) == 0 {
				rep = append(rep, WordBlock{Kind: "paragraph", Paragraph: &WordParagraph{Bookmarks: []string{name}}})
			}
			if len(suffixRuns) > 0 && lastPara != nil {
				postP := docxCloneParagraph(lastPara)
				postP.Runs = suffixRuns
				postP.Bookmarks = stripName(postP.Bookmarks)
				rep = append(rep, WordBlock{Kind: "paragraph", Paragraph: postP})
			}
			next := make([]WordBlock, 0, len(*list)-(last-first+1)+len(rep))
			next = append(next, (*list)[:first]...)
			next = append(next, rep...)
			next = append(next, (*list)[last+1:]...)
			*list = next
			return true
		}
		for i := range *list {
			if (*list)[i].Table != nil {
				for ri := range (*list)[i].Table.Rows {
					for ci := range (*list)[i].Table.Rows[ri].Cells {
						if replaceIn(&(*list)[i].Table.Rows[ri].Cells[ci].Blocks) {
							return true
						}
					}
				}
			}
			if (*list)[i].SDT != nil && replaceIn(&(*list)[i].SDT.Blocks) {
				return true
			}
		}
		return false
	}
	for _, sec := range d.Sections {
		if sec != nil && replaceIn(&sec.Blocks) {
			d.SDTs = docxCollectAllSDTs(d)
			return nil
		}
	}
	return fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
}

// SetBookmarkRuns 将指定书签覆盖范围替换为富文本WordRun切片并保留书签绑定（未找到返回ErrNotFound）
// 入参: name 书签名称, runs 待替换的富文本Run切片
// 返回: error 空参数或书签未找到错误
func (d *WordDocument) SetBookmarkRuns(name string, runs []WordRun) error {
	if d == nil {
		return ErrNilArgument
	}
	name = strings.TrimSpace(name)
	if name == "" {
		return fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
	}
	tagged := make([]WordRun, len(runs))
	for i := range runs {
		tagged[i] = docxCloneRun(runs[i])
		if !docxStringSliceContains(tagged[i].BookmarkNames, name) {
			tagged[i].BookmarkNames = append(tagged[i].BookmarkNames, name)
		}
	}
	replaced := false
	for _, p := range d.Paragraphs() {
		first, last := -1, -1
		for i, r := range p.Runs {
			if docxStringSliceContains(r.BookmarkNames, name) {
				if first < 0 {
					first = i
				}
				last = i
			}
		}
		if first >= 0 {
			if !replaced {
				next := make([]WordRun, 0, len(p.Runs)-(last-first+1)+len(tagged))
				next = append(next, p.Runs[:first]...)
				next = append(next, tagged...)
				next = append(next, p.Runs[last+1:]...)
				p.Runs = next
				replaced = true
			} else {
				p.Runs = append(p.Runs[:first], p.Runs[last+1:]...)
			}
		}
	}
	if replaced {
		return nil
	}
	for _, p := range d.Paragraphs() {
		if docxStringSliceContains(p.Bookmarks, name) {
			if !replaced {
				p.Runs = tagged
				replaced = true
			} else {
				p.Runs = nil
			}
		}
	}
	if !replaced {
		return fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
	}
	return nil
}

// UpdateHyperlink 按原URI匹配并更新文档中所有对应超链接的目标URI、锚点、Tooltip、TargetFrame或显示文本
// 入参: oldURI 待匹配的原超链接URI（空串匹配全部超链接）, update 更新后的超链接属性
// 返回: int 命中并更新的超链接总数
func (d *WordDocument) UpdateHyperlink(oldURI string, update WordHyperlink) int {
	if d == nil {
		return 0
	}
	count := 0
	for _, hl := range d.Hyperlinks() {
		if oldURI == "" || hl.URI == oldURI || (strings.HasPrefix(oldURI, "#") && hl.Anchor == strings.TrimPrefix(oldURI, "#")) {
			if err := hl.Update(update); err == nil {
				count++
			}
		}
	}
	return count
}

// AddPerson 向WordDocument.People注册或按Author更新人员身份元数据（自动同步至word/people.xml）
// 入参: person 人员元数据定义
// 返回: error 参数空或空作者名错误
func (d *WordDocument) AddPerson(person WordPerson) error {
	if d == nil {
		return ErrNilArgument
	}
	person.Author = strings.TrimSpace(person.Author)
	if person.Author == "" {
		return fmt.Errorf("%w: empty person author", ErrInvalidArgument)
	}
	if person.UserID == "" {
		person.UserID = person.Author
	}
	if person.ProviderID == "" {
		person.ProviderID = "None"
	}
	for i := range d.People {
		if strings.EqualFold(d.People[i].Author, person.Author) {
			d.People[i] = person
			return nil
		}
	}
	d.People = append(d.People, person)
	return nil
}

// DeletePerson 按作者名从WordDocument.People删除人员条目（未找到返回ErrNotFound）
// 入参: author 目标作者名称
// 返回: error 空文档或未找到错误
func (d *WordDocument) DeletePerson(author string) error {
	if d == nil {
		return ErrNilArgument
	}
	want := strings.TrimSpace(author)
	for i := range d.People {
		if strings.EqualFold(strings.TrimSpace(d.People[i].Author), want) {
			d.People = append(d.People[:i], d.People[i+1:]...)
			return nil
		}
	}
	return fmt.Errorf("%w: person %q", ErrNotFound, author)
}

// FindComment 按批注ID查找文档中的WordComment条目指针
// 入参: id 目标批注ID
// 返回: *WordComment 批注条目指针，未找到返回nil
func (d *WordDocument) FindComment(id int) *WordComment {
	if d == nil {
		return nil
	}
	for i := range d.Comments {
		if d.Comments[i].ID == id {
			return &d.Comments[i]
		}
	}
	return nil
}

// UpdateComment 按批注ID更新批注正文文本或富文本块内容并重新提取@提及元数据（未找到返回ErrNotFound）
// 入参: id 目标批注ID, text 新批注文本（当未提供blocks时生效）, blocks 可选富文本块切片
// 返回: error 空文档或未找到错误
func (d *WordDocument) UpdateComment(id int, text string, blocks ...WordBlock) error {
	if d == nil {
		return ErrNilArgument
	}
	cm := d.FindComment(id)
	if cm == nil {
		return fmt.Errorf("%w: comment %d", ErrNotFound, id)
	}
	if len(blocks) > 0 {
		cm.Blocks = docxCloneBlocks(blocks)
	} else {
		cm.Blocks = []WordBlock{{Kind: "paragraph", Paragraph: &WordParagraph{Runs: []WordRun{{Text: text}}}}}
	}
	cm.Mentions = docxExtractCommentMentions(cm.Blocks, cm.RawExtXML)
	return nil
}

// insertNoteAt 在目标段落的精确rune偏移处插入脚注或尾注引用并返回新分配的注记ID
// 入参: isEndnote true表示尾注，false表示脚注, para 目标段落指针, runeOffset 0基rune插入偏移, customMark 可选自定义符号, blocks 注记内容块切片
// 返回: int 新分配的注记ID, error 参数或越界错误
func (d *WordDocument) insertNoteAt(isEndnote bool, para *WordParagraph, runeOffset int, customMark string, blocks []WordBlock) (int, error) {
	if d == nil || para == nil {
		return 0, ErrNilArgument
	}
	idx, _, err := docxSplitParaRunsAtRuneOffsets(para, runeOffset, runeOffset)
	if err != nil {
		return 0, err
	}
	target := &d.Footnotes
	if isEndnote {
		target = &d.Endnotes
	}
	nextID := 1
	for _, n := range *target {
		if n.ID >= nextID {
			nextID = n.ID + 1
		}
	}
	*target = append(*target, WordNote{ID: nextID, Blocks: docxCloneBlocks(blocks)})
	refRun := WordRun{
		NoteCustomMark:        customMark,
		NoteCustomMarkFollows: customMark != "",
	}
	if isEndnote {
		refRun.EndnoteID = nextID
	} else {
		refRun.FootnoteID = nextID
	}
	if _, err := para.InsertRun(idx, refRun); err != nil {
		return 0, err
	}
	return nextID, nil
}

// convertNotes 批量将文档全部脚注转为尾注或全部尾注转为脚注并同步重写引用ID
// 入参: toEndnote true表示脚注转尾注，false表示尾注转脚注
// 返回: int 转换的注记总数
func (d *WordDocument) convertNotes(toEndnote bool) int {
	if d == nil {
		return 0
	}
	src, dst := &d.Footnotes, &d.Endnotes
	if !toEndnote {
		src, dst = &d.Endnotes, &d.Footnotes
	}
	if len(*src) == 0 {
		return 0
	}
	maxDst := 0
	for _, n := range *dst {
		if n.ID > maxDst {
			maxDst = n.ID
		}
	}
	remap := make(map[int]int, len(*src))
	var keptSrc []WordNote
	count := 0
	for _, n := range *src {
		if docxIsReservedNote(n) {
			keptSrc = append(keptSrc, n)
			continue
		}
		maxDst++
		remap[n.ID] = maxDst
		*dst = append(*dst, WordNote{ID: maxDst, Type: n.Type, Blocks: docxCloneBlocks(n.Blocks)})
		count++
	}
	*src = keptSrc
	if count == 0 {
		return 0
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "run" && node.Run != nil {
			if toEndnote && node.Run.FootnoteID > 0 {
				if newID, ok := remap[node.Run.FootnoteID]; ok {
					node.Run.FootnoteID = 0
					node.Run.EndnoteID = newID
				}
			} else if !toEndnote && node.Run.EndnoteID > 0 {
				if newID, ok := remap[node.Run.EndnoteID]; ok {
					node.Run.EndnoteID = 0
					node.Run.FootnoteID = newID
				}
			}
		}
		return true
	})
	return count
}

// InsertFootnoteAt 在目标段落的精确rune偏移处插入脚注引用（支持自定义符号标记与富文本块）并返回新脚注ID
// 入参: para 目标段落指针, runeOffset 0基rune插入偏移, customMark 可选自定义脚注符号（空串使用自动编号）, blocks 脚注内容块切片
// 返回: int 新分配的脚注ID, error 参数或越界错误
func (d *WordDocument) InsertFootnoteAt(para *WordParagraph, runeOffset int, customMark string, blocks []WordBlock) (int, error) {
	return d.insertNoteAt(false, para, runeOffset, customMark, blocks)
}

// InsertEndnoteAt 在目标段落的精确rune偏移处插入尾注引用（支持自定义符号标记与富文本块）并返回新尾注ID
// 入参: para 目标段落指针, runeOffset 0基rune插入偏移, customMark 可选自定义尾注符号, blocks 尾注内容块切片
// 返回: int 新分配的尾注ID, error 参数或越界错误
func (d *WordDocument) InsertEndnoteAt(para *WordParagraph, runeOffset int, customMark string, blocks []WordBlock) (int, error) {
	return d.insertNoteAt(true, para, runeOffset, customMark, blocks)
}

// ConvertFootnotesToEndnotes 将文档全部脚注转换为尾注并同步改写全文档正文与表格中的引用ID，返回转换总数
// 返回: int 转换的脚注数量
func (d *WordDocument) ConvertFootnotesToEndnotes() int {
	return d.convertNotes(true)
}

// ConvertEndnotesToFootnotes 将文档全部尾注转换为脚注并同步改写全文档中的引用ID，返回转换总数
// 返回: int 转换的尾注数量
func (d *WordDocument) ConvertEndnotesToFootnotes() int {
	return d.convertNotes(false)
}

// SwapFootnotesAndEndnotes 原子互换文档全部脚注与尾注内容及全文档引用指向
func (d *WordDocument) SwapFootnotesAndEndnotes() {
	if d == nil {
		return
	}
	d.Footnotes, d.Endnotes = d.Endnotes, d.Footnotes
	d.Walk(func(node WordNode) bool {
		if node.Kind == "run" && node.Run != nil {
			if node.Run.FootnoteID > 0 || node.Run.EndnoteID > 0 {
				node.Run.FootnoteID, node.Run.EndnoteID = node.Run.EndnoteID, node.Run.FootnoteID
			}
		}
		return true
	})
}

// AddSmartArt 向文档最后一节追加SmartArt图示段落并返回段落指针
// 入参: sa SmartArt对象定义
// 返回: *WordParagraph 新建段落指针
func (d *WordDocument) AddSmartArt(sa WordSmartArt) *WordParagraph {
	if d == nil {
		return nil
	}
	cp := docxCloneSmartArt(&sa)
	if cp.Width <= 0 {
		cp.Width = 360.0
	}
	if cp.Height <= 0 {
		cp.Height = 200.0
	}
	if !cp.Inline && cp.Wrap == "" {
		cp.Inline = true
	}
	return d.AddParagraph(WordParagraph{Runs: []WordRun{{SmartArt: cp}}})
}

// AddOLEObject 向文档最后一节追加内嵌OLE对象段落（支持任意二进制负载、ProgID与可选预览图）
// 入参: progID OLE程序标识（如"Excel.Sheet.12"/"Package"）, objData 嵌入OLE对象二进制字节, previewImg 可选预览图像指针, widthPt 显示宽度pt, heightPt 显示高度pt
// 返回: *WordParagraph 新建段落指针
func (d *WordDocument) AddOLEObject(progID string, objData []byte, previewImg *WordImage, widthPt, heightPt float64) *WordParagraph {
	if d == nil {
		return nil
	}
	if strings.TrimSpace(progID) == "" {
		progID = "Package"
	}
	if widthPt <= 0 {
		widthPt = 96.0
	}
	if heightPt <= 0 {
		heightPt = 48.0
	}
	vml := &WordVML{
		Inline:         true,
		Width:          widthPt,
		Height:         heightPt,
		IsOLE:          true,
		OLEProgID:      progID,
		OLEData:        bytes.Clone(objData),
		OLEContentType: docxCTOLEObject,
		PreviewImage:   docxCloneImage(previewImg),
	}
	return d.AddParagraph(WordParagraph{Runs: []WordRun{{VML: vml}}})
}

// FindShapeByName 按形状Name（其次按Alt替代文本，大小写不敏感）在全文档中查找首个匹配的WordShape指针
// 入参: name 目标形状名称或替代文本
// 返回: *WordShape 匹配的形状指针，未找到返回nil
func (d *WordDocument) FindShapeByName(name string) *WordShape {
	if d == nil || strings.TrimSpace(name) == "" {
		return nil
	}
	want := strings.TrimSpace(name)
	var fallback *WordShape
	for _, sh := range d.Shapes() {
		if strings.EqualFold(strings.TrimSpace(sh.Name), want) {
			return sh
		}
		if fallback == nil && strings.EqualFold(strings.TrimSpace(sh.Alt), want) {
			fallback = sh
		}
	}
	return fallback
}

// DeleteShape 按指针递归从文档正文、页眉页脚、脚注、尾注、批注、文本框与行内SDT中移除指定矢量形状并返回是否命中删除
// 入参: target 待删除形状指针
// 返回: bool 是否成功移除
func (d *WordDocument) DeleteShape(target *WordShape) bool {
	if d == nil || target == nil {
		return false
	}
	removed := false
	var stripInShape func(sh *WordShape)
	var stripInRuns func(runs []WordRun) []WordRun
	stripInShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		kept := sh.Children[:0]
		for _, ch := range sh.Children {
			if ch == target {
				removed = true
				continue
			}
			stripInShape(ch)
			kept = append(kept, ch)
		}
		sh.Children = kept
	}
	stripInRuns = func(runs []WordRun) []WordRun {
		kept := runs[:0]
		for _, r := range runs {
			if r.Shape == target {
				removed = true
				continue
			}
			if r.Shape != nil {
				stripInShape(r.Shape)
			}
			if r.SDT != nil && len(r.SDT.Runs) > 0 {
				r.SDT.Runs = stripInRuns(r.SDT.Runs)
			}
			kept = append(kept, r)
		}
		return kept
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "paragraph" && node.Paragraph != nil {
			node.Paragraph.Runs = stripInRuns(node.Paragraph.Runs)
		} else if node.Kind == "sdt" && node.SDT != nil && len(node.SDT.Runs) > 0 {
			node.SDT.Runs = stripInRuns(node.SDT.Runs)
		}
		return true
	})
	return removed
}

// DeleteShapeByName 按名称或Alt文本批量移除全文档匹配的矢量形状（含行内SDT与文本框）并返回移除总数
// 入参: name 目标形状名称
// 返回: int 移除的形状总数
func (d *WordDocument) DeleteShapeByName(name string) int {
	if d == nil || strings.TrimSpace(name) == "" {
		return 0
	}
	want := strings.TrimSpace(name)
	var targets []*WordShape
	seen := make(map[*WordShape]bool)
	for _, sh := range d.Shapes() {
		if sh == nil || seen[sh] {
			continue
		}
		if strings.EqualFold(strings.TrimSpace(sh.Name), want) || strings.EqualFold(strings.TrimSpace(sh.Alt), want) {
			seen[sh] = true
			targets = append(targets, sh)
		}
	}
	count := 0
	for _, sh := range targets {
		if d.DeleteShape(sh) {
			count++
		}
	}
	return count
}

// DeleteImage 按指针递归从文档正文、页眉页脚、脚注、尾注、批注、文本框与行内SDT中移除指定图像并返回是否命中删除
// 入参: target 待删除图像指针
// 返回: bool 是否成功移除
func (d *WordDocument) DeleteImage(target *WordImage) bool {
	if d == nil || target == nil {
		return false
	}
	removed := false
	var stripInRuns func(runs []WordRun) []WordRun
	stripInRuns = func(runs []WordRun) []WordRun {
		kept := runs[:0]
		for _, r := range runs {
			if r.Image == target {
				removed = true
				continue
			}
			if r.SDT != nil && len(r.SDT.Runs) > 0 {
				r.SDT.Runs = stripInRuns(r.SDT.Runs)
			}
			kept = append(kept, r)
		}
		return kept
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "paragraph" && node.Paragraph != nil {
			node.Paragraph.Runs = stripInRuns(node.Paragraph.Runs)
		} else if node.Kind == "sdt" && node.SDT != nil && len(node.SDT.Runs) > 0 {
			node.SDT.Runs = stripInRuns(node.SDT.Runs)
		} else if node.Kind == "shape" && node.Shape != nil {
			kept := node.Shape.ChildImages[:0]
			for _, im := range node.Shape.ChildImages {
				if im == target {
					removed = true
					continue
				}
				kept = append(kept, im)
			}
			node.Shape.ChildImages = kept
		}
		return true
	})
	return removed
}

// DeleteImageByAlt 按Alt替代文本或Name批量移除匹配图像并返回移除数量
// 入参: altText 目标图片替代文本或名称
// 返回: int 移除的图片总数
func (d *WordDocument) DeleteImageByAlt(altText string) int {
	if d == nil || strings.TrimSpace(altText) == "" {
		return 0
	}
	want := strings.TrimSpace(altText)
	var targets []*WordImage
	for _, img := range d.Images() {
		if strings.EqualFold(strings.TrimSpace(img.Alt), want) || strings.EqualFold(strings.TrimSpace(img.Name), want) {
			targets = append(targets, img)
		}
	}
	count := 0
	for _, img := range targets {
		if d.DeleteImage(img) {
			count++
		}
	}
	return count
}

// Watermark 查询文档首个带水印节的水印配置（无水印返回nil）
// 返回: *WordWatermarkOptions 当前水印配置指针
func (d *WordDocument) Watermark() *WordWatermarkOptions {
	if d == nil {
		return nil
	}
	for _, sec := range d.Sections {
		if sec != nil {
			if wm := sec.Watermark(); wm != nil {
				return wm
			}
		}
	}
	return nil
}

// ClearProtection 清除文档的全部编辑保护与写保护配置
func (d *WordDocument) ClearProtection() {
	if d == nil {
		return
	}
	d.Protection = nil
}

// ClearWriteProtection 仅清除文档的修改写保护与只读推荐配置（若无编辑保护则同步置空Protection）
func (d *WordDocument) ClearWriteProtection() {
	if d == nil || d.Protection == nil {
		return
	}
	d.Protection.WriteProtect = false
	d.Protection.WriteProtectRecommended = false
	d.Protection.WritePassword = nil
	d.Protection.WriteHash = ProtectionHash{}
	if !d.Protection.Enforcement && d.Protection.Edit == "" && len(d.Protection.Password) == 0 && len(d.Protection.Hash.Hash) == 0 && d.Protection.Hash.LegacyXOR == 0 {
		d.Protection = nil
	}
}

// AddEditableRange 在起止段落指定rune偏移范围插入配对<w:permStart>/<w:permEnd>可编辑权限区并返回分配的权限ID
// 入参: editorGroup 权限组（如"everyone"/"editors"/"owners"）, editor 特定用户邮箱或用户名, startPara 起始段落, startOffset 起始偏移, endPara 结束段落, endOffset 结束偏移, colSpan 可选表格列跨度(colFirst,colLast)
// 返回: int 分配的权限ID, error 参数或越界错误
func (d *WordDocument) AddEditableRange(editorGroup, editor string, startPara *WordParagraph, startOffset int, endPara *WordParagraph, endOffset int, colSpan ...int) (int, error) {
	if d == nil || startPara == nil || endPara == nil {
		return 0, ErrNilArgument
	}
	maxID := 0
	for _, pr := range d.EditableRanges() {
		if pr.ID > maxID {
			maxID = pr.ID
		}
	}
	permID := maxID + 1
	startPR := WordEditableRange{ID: permID, EditorGroup: strings.TrimSpace(editorGroup), Editor: strings.TrimSpace(editor), End: false}
	if len(colSpan) >= 1 {
		startPR.ColFirst = colSpan[0]
	}
	if len(colSpan) >= 2 {
		startPR.ColLast = colSpan[1]
	}
	endPR := WordEditableRange{ID: permID, End: true}
	if startPara == endPara {
		rsIdx, reIdx, err := docxSplitParaRunsAtRuneOffsets(startPara, startOffset, endOffset)
		if err != nil {
			return 0, err
		}
		if len(startPara.Runs) == 0 {
			startPara.EditableRanges = append(startPara.EditableRanges, startPR, endPR)
			return permID, nil
		}
		if reIdx > rsIdx {
			startPara.Runs[rsIdx].EditableRanges = append([]WordEditableRange{startPR}, startPara.Runs[rsIdx].EditableRanges...)
			if reIdx < len(startPara.Runs) {
				startPara.Runs[reIdx].EditableRanges = append([]WordEditableRange{endPR}, startPara.Runs[reIdx].EditableRanges...)
			} else {
				startPara.Runs = append(startPara.Runs, WordRun{EditableRanges: []WordEditableRange{endPR}})
			}
		} else {
			startPara.EditableRanges = append(startPara.EditableRanges, startPR, endPR)
		}
		return permID, nil
	}
	sIdx, _, err := docxSplitParaRunsAtRuneOffsets(startPara, startOffset, startOffset)
	if err != nil {
		return 0, err
	}
	eIdx, _, err := docxSplitParaRunsAtRuneOffsets(endPara, endOffset, endOffset)
	if err != nil {
		return 0, err
	}
	if sIdx < len(startPara.Runs) {
		startPara.Runs[sIdx].EditableRanges = append([]WordEditableRange{startPR}, startPara.Runs[sIdx].EditableRanges...)
	} else {
		startPara.Runs = append(startPara.Runs, WordRun{EditableRanges: []WordEditableRange{startPR}})
	}
	if eIdx < len(endPara.Runs) {
		endPara.Runs[eIdx].EditableRanges = append([]WordEditableRange{endPR}, endPara.Runs[eIdx].EditableRanges...)
	} else {
		endPara.Runs = append(endPara.Runs, WordRun{EditableRanges: []WordEditableRange{endPR}})
	}
	return permID, nil
}

// DeleteEditableRange 按权限ID从整份文档移除对应的<w:permStart>与<w:permEnd>权限标记（未找到返回ErrNotFound）
// 入参: id 权限范围ID
// 返回: error 空文档或未找到错误
func (d *WordDocument) DeleteEditableRange(id int) error {
	if d == nil {
		return ErrNilArgument
	}
	found := false
	strip := func(list []WordEditableRange) []WordEditableRange {
		if len(list) == 0 {
			return list
		}
		out := list[:0]
		for _, pr := range list {
			if pr.ID == id {
				found = true
				continue
			}
			out = append(out, pr)
		}
		return out
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "paragraph" && node.Paragraph != nil {
			node.Paragraph.EditableRanges = strip(node.Paragraph.EditableRanges)
		} else if node.Kind == "run" && node.Run != nil {
			node.Run.EditableRanges = strip(node.Run.EditableRanges)
		}
		return true
	})
	if !found {
		return fmt.Errorf("%w: editable range %d", ErrNotFound, id)
	}
	return nil
}

// AddSignatureLine 向目标段落（nil时新建段落）追加数字签名行<o:signatureline>对象并返回Run指针
// 入参: line 签名行元数据定义, targetPara 可选目标段落指针
// 返回: *WordRun 新追加的签名行Run指针, error 空文档错误
func (d *WordDocument) AddSignatureLine(line WordSignatureLine, targetPara *WordParagraph) (*WordRun, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if targetPara == nil {
		targetPara = d.AddParagraph(WordParagraph{})
	}
	cp := line
	if strings.TrimSpace(cp.ID) == "" {
		cp.ID = deterministicOPCItemUUID([]byte("sigline:"+cp.SuggestedSigner+":"+cp.SuggestedSignerEmail+":"+strconv.Itoa(len(targetPara.Runs))), nil)
	}
	targetPara.Runs = append(targetPara.Runs, WordRun{SignatureLine: &cp})
	return &targetPara.Runs[len(targetPara.Runs)-1], nil
}

// InspectAndSanitize 按WordSanitizeOptions清理文档敏感数据、文档属性、批注、修订、隐藏文字、CustomXML、水印与页眉页脚
// 入参: opts 文档检查器清理配置
// 返回: WordSanitizeReport 清理执行统计报告
func (d *WordDocument) InspectAndSanitize(opts WordSanitizeOptions) WordSanitizeReport {
	var rep WordSanitizeReport
	if d == nil {
		return rep
	}
	if opts.SanitizeAll {
		opts.RemoveComments = true
		opts.AcceptAllRevisions = true
		opts.RemoveHiddenText = true
		opts.RemoveProperties = true
		opts.RemovePersonalInfo = true
		opts.RemoveCustomXML = true
		opts.RemoveWatermarks = true
		opts.RemoveHeadersFooters = true
		opts.RemoveDocVars = true
		opts.RemovePeople = true
	}
	if opts.RemoveComments && len(d.Comments) > 0 {
		ids := make([]int, len(d.Comments))
		for i, c := range d.Comments {
			ids[i] = c.ID
		}
		for _, id := range ids {
			if d.FindComment(id) != nil {
				if err := d.DeleteComment(id); err == nil {
					rep.CommentsRemoved++
				}
			}
		}
	}
	if opts.AcceptAllRevisions {
		rep.RevisionsAccepted = len(d.Revisions())
		d.AcceptAllRevisions()
		d.TrackRevisions = false
	}
	if opts.RemoveHiddenText {
		var stripHiddenRuns func(runs []WordRun) []WordRun
		stripHiddenRuns = func(runs []WordRun) []WordRun {
			kept := runs[:0]
			for _, r := range runs {
				if r.Hidden {
					rep.HiddenRunsRemoved++
					continue
				}
				if r.SDT != nil && len(r.SDT.Runs) > 0 {
					r.SDT.Runs = stripHiddenRuns(r.SDT.Runs)
				}
				kept = append(kept, r)
			}
			return kept
		}
		d.Walk(func(node WordNode) bool {
			if node.Kind == "paragraph" && node.Paragraph != nil {
				node.Paragraph.Runs = stripHiddenRuns(node.Paragraph.Runs)
			} else if node.Kind == "sdt" && node.SDT != nil && len(node.SDT.Runs) > 0 {
				node.SDT.Runs = stripHiddenRuns(node.SDT.Runs)
			}
			return true
		})
	}
	hadAnyProps := !d.Properties.isZero()
	hadPersonalProps := d.Properties.Creator != "" ||
		d.Properties.LastModifiedBy != "" ||
		d.Properties.Company != "" ||
		d.Properties.Manager != "" ||
		len(d.Properties.Custom) > 0 ||
		d.LastPrinted != ""
	if opts.RemoveProperties {
		d.Properties = DocumentProperties{}
		if hadAnyProps {
			rep.PropertiesCleared = true
		}
	}
	if opts.RemovePersonalInfo {
		hadPersonal := hadPersonalProps || len(d.People) > 0
		d.Properties.Creator = ""
		d.Properties.LastModifiedBy = ""
		d.Properties.Company = ""
		d.Properties.Manager = ""
		d.Properties.Custom = nil
		d.LastPrinted = ""
		if len(d.People) > 0 {
			rep.PeopleRemoved += len(d.People)
			d.People = nil
		}
		if hadPersonal {
			rep.PersonalInfoCleared = true
		}
	}
	if opts.RemovePeople && len(d.People) > 0 {
		rep.PeopleRemoved += len(d.People)
		d.People = nil
	}
	if opts.RemoveCustomXML {
		rep.CustomXMLRemoved = len(d.CustomXML) + len(d.Sources)
		d.CustomXML = nil
		d.Sources = nil
		d.customXMLCleared = true
		d.sourcesModified = true
	}
	if opts.RemoveWatermarks {
		for _, sec := range d.Sections {
			if sec != nil && sec.Watermark() != nil {
				rep.WatermarksRemoved++
			}
		}
		d.ClearWatermark()
	}
	if opts.RemoveHeadersFooters {
		for _, sec := range d.Sections {
			if sec == nil {
				continue
			}
			for _, slot := range []**WordHeaderFooter{&sec.Header, &sec.Footer, &sec.FirstHeader, &sec.FirstFooter, &sec.EvenHeader, &sec.EvenFooter} {
				if *slot != nil {
					*slot = nil
					rep.HeadersFootersRemoved++
				}
			}
		}
	}
	if opts.RemoveDocVars && len(d.DocVars) > 0 {
		rep.DocVarsRemoved = len(d.DocVars)
		d.DocVars = nil
	}
	return rep
}

// AddBuildingBlock 向文档GlossaryDocument注册或更新命名构建基块条目（AutoText/BuildingBlock）
// 入参: entry 构建基块定义
// 返回: error 空文档或空名称错误
func (d *WordDocument) AddBuildingBlock(entry WordBuildingBlock) error {
	if d == nil {
		return ErrNilArgument
	}
	entry.Name = strings.TrimSpace(entry.Name)
	if entry.Name == "" {
		return fmt.Errorf("%w: empty building block name", ErrInvalidArgument)
	}
	if entry.Gallery == "" {
		entry.Gallery = "autoTxt"
	}
	if entry.Category == "" {
		entry.Category = "General"
	}
	if d.Glossary == nil {
		d.Glossary = &WordGlossary{}
	}
	cp := WordBuildingBlock{
		Name:        entry.Name,
		Gallery:     entry.Gallery,
		Category:    entry.Category,
		Description: entry.Description,
		GUID:        entry.GUID,
		Types:       append([]string(nil), entry.Types...),
		Behaviors:   append([]string(nil), entry.Behaviors...),
		Blocks:      docxCloneBlocks(entry.Blocks),
	}
	for i := range d.Glossary.Entries {
		if strings.EqualFold(d.Glossary.Entries[i].Name, cp.Name) && strings.EqualFold(d.Glossary.Entries[i].Gallery, cp.Gallery) {
			d.Glossary.Entries[i] = cp
			d.rawGlossaryXML = nil
			d.glossaryModified = true
			return nil
		}
	}
	d.Glossary.Entries = append(d.Glossary.Entries, cp)
	d.rawGlossaryXML = nil
	d.glossaryModified = true
	return nil
}

// FindBuildingBlock 按名称与可选Gallery类别查找构建基块条目指针
// 入参: name 构建基块名称, gallery 可选构建基块库类别（空串忽略类别）
// 返回: *WordBuildingBlock 匹配的构建基块指针，未找到返回nil
func (d *WordDocument) FindBuildingBlock(name string, gallery ...string) *WordBuildingBlock {
	if d == nil || d.Glossary == nil || strings.TrimSpace(name) == "" {
		return nil
	}
	wantName := strings.TrimSpace(name)
	wantGal := ""
	if len(gallery) > 0 {
		wantGal = strings.TrimSpace(gallery[0])
	}
	for i := range d.Glossary.Entries {
		e := &d.Glossary.Entries[i]
		if strings.EqualFold(e.Name, wantName) && (wantGal == "" || strings.EqualFold(e.Gallery, wantGal)) {
			return e
		}
	}
	return nil
}

// DeleteBuildingBlock 按名称与可选Gallery从GlossaryDocument删除构建基块（未找到返回ErrNotFound）
// 入参: name 构建基块名称, gallery 可选构建基块库类别
// 返回: error 空文档或未找到错误
func (d *WordDocument) DeleteBuildingBlock(name string, gallery ...string) error {
	if d == nil {
		return ErrNilArgument
	}
	if d.Glossary == nil {
		return fmt.Errorf("%w: building block %q", ErrNotFound, name)
	}
	wantName := strings.TrimSpace(name)
	wantGal := ""
	if len(gallery) > 0 {
		wantGal = strings.TrimSpace(gallery[0])
	}
	for i, e := range d.Glossary.Entries {
		if strings.EqualFold(e.Name, wantName) && (wantGal == "" || strings.EqualFold(e.Gallery, wantGal)) {
			d.Glossary.Entries = append(d.Glossary.Entries[:i], d.Glossary.Entries[i+1:]...)
			d.rawGlossaryXML = nil
			d.glossaryModified = true
			return nil
		}
	}
	return fmt.Errorf("%w: building block %q", ErrNotFound, name)
}

// InsertBuildingBlock 将指定名称的构建基块内容克隆插入至目标选区（dst为nil时追加至文档末尾）
// 入参: name 构建基块名称, dst 可选目标插入选区, gallery 可选构建基块库类别
// 返回: error 空文档或构建基块不存在错误
func (d *WordDocument) InsertBuildingBlock(name string, dst *WordRange, gallery ...string) error {
	if d == nil {
		return ErrNilArgument
	}
	bb := d.FindBuildingBlock(name, gallery...)
	if bb == nil {
		return fmt.Errorf("%w: building block %q", ErrNotFound, name)
	}
	cloned := docxCloneBlocks(bb.Blocks)
	if dst != nil {
		if blks, s, _, ok := dst.resolveBlockContainer(); ok {
			if s < 0 {
				s = 0
			}
			if s > len(*blks) {
				s = len(*blks)
			}
			next := make([]WordBlock, 0, len(*blks)+len(cloned))
			next = append(next, (*blks)[:s]...)
			next = append(next, cloned...)
			next = append(next, (*blks)[s:]...)
			*blks = next
			d.SDTs = docxCollectAllSDTs(d)
			return nil
		}
	}
	sec := d.docxEnsureLastSection()
	sec.Blocks = append(sec.Blocks, cloned...)
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// AddAltChunk 向文档最后一节追加外部嵌入<w:altChunk>块（支持HTML/DOCX/纯文本等任意格式无损嵌入写出）
// 入参: contentType 部件MIME内容类型（空串按魔数自动推导）, data 外部块原始字节数据
// 返回: *WordAltChunk 新创建的AltChunk指针, error 参数空错误
func (d *WordDocument) AddAltChunk(contentType string, data []byte) (*WordAltChunk, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if len(data) == 0 {
		return nil, fmt.Errorf("%w: empty altChunk data", ErrInvalidArgument)
	}
	ct := strings.TrimSpace(contentType)
	ext := ".html"
	if ct == "" {
		if len(data) >= 4 && data[0] == 'P' && data[1] == 'K' && data[2] == 0x03 && data[3] == 0x04 {
			ct = ctWordMain
			ext = ".docx"
		} else {
			ct = "text/html"
		}
	} else {
		low := strings.ToLower(ct)
		switch {
		case strings.Contains(low, "wordprocessingml") || strings.Contains(low, "docx"):
			ext = ".docx"
		case strings.Contains(low, "text/plain"):
			ext = ".txt"
		case strings.Contains(low, "rtf"):
			ext = ".rtf"
		case strings.Contains(low, "mht") || strings.Contains(low, "rfc822"):
			ext = ".mht"
		}
	}
	usedPaths := make(map[string]bool)
	maxSeq := 0
	recordAltPath := func(rawPath string) {
		norm := normalizeOPCPartName(rawPath)
		if norm == "" {
			return
		}
		usedPaths[norm] = true
		base := norm
		if slash := strings.LastIndexByte(base, '/'); slash >= 0 {
			base = base[slash+1:]
		}
		if dot := strings.LastIndexByte(base, '.'); dot >= 0 {
			base = base[:dot]
		}
		if strings.HasPrefix(base, "afchunk") {
			if n, err := strconv.Atoi(base[len("afchunk"):]); err == nil && n > maxSeq {
				maxSeq = n
			}
		}
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "altChunk" && node.AltChunk != nil {
			recordAltPath(node.AltChunk.PartPath)
		}
		return true
	})
	if d.srcPkg != nil {
		for _, sp := range d.srcPkg.listParts() {
			recordAltPath(sp)
		}
	}
	seq := maxSeq + 1
	partPath := fmt.Sprintf("word/afchunk%d%s", seq, ext)
	for usedPaths[normalizeOPCPartName(partPath)] {
		seq++
		partPath = fmt.Sprintf("word/afchunk%d%s", seq, ext)
	}
	ac := &WordAltChunk{
		PartPath:    partPath,
		ContentType: ct,
		Data:        bytes.Clone(data),
	}
	sec := d.docxEnsureLastSection()
	sec.Blocks = append(sec.Blocks, WordBlock{Kind: "altChunk", AltChunk: ac})
	return ac, nil
}

// FindTextRegexp 使用已编译正则表达式在整份文档中检索所有匹配位置
// 入参: re 正则表达式对象
// 返回: []WordTextMatch 文本匹配切片
func (d *WordDocument) FindTextRegexp(re *regexp.Regexp) []WordTextMatch {
	if d == nil || re == nil {
		return nil
	}
	var out []WordTextMatch
	d.Walk(func(node WordNode) bool {
		if node.Kind == "paragraph" && node.Paragraph != nil {
			out = append(out, docxFindInParagraphWithOptions(node.Paragraph, re, WordFindOptions{Regexp: true}, node.SectionIndex, node.BlockIndex, node.Location)...)
		} else if node.Kind == "smartArt" && node.SmartArt != nil {
			out = append(out, docxFindInSmartArtWithOptions(node.SmartArt, re, WordFindOptions{Regexp: true}, node.SectionIndex, node.BlockIndex, node.Location, node.Paragraph)...)
		}
		return true
	})
	return out
}

// ReplaceFormat 查找整份文档中满足WordFindOptions的全部匹配片段并对命中Run精准应用格式修改回调（支持TrackRevisions留痕）
// 入参: query 查找模式, opts 高级查找选项, fn 字符格式修改回调
// 返回: int 命中并修改的匹配总数
func (d *WordDocument) ReplaceFormat(query string, opts WordFindOptions, fn func(*WordRun)) int {
	if d == nil || query == "" || fn == nil {
		return 0
	}
	matches := d.FindText(query, opts)
	if len(matches) == 0 {
		return 0
	}
	byPara := make(map[*WordParagraph][]WordTextMatch)
	var paraOrder []*WordParagraph
	for _, m := range matches {
		if m.Paragraph == nil || m.nonParaText || strings.HasSuffix(m.Location, ":smartart") {
			continue
		}
		if _, seen := byPara[m.Paragraph]; !seen {
			paraOrder = append(paraOrder, m.Paragraph)
		}
		byPara[m.Paragraph] = append(byPara[m.Paragraph], m)
	}
	count := 0
	for _, p := range paraOrder {
		ms := byPara[p]
		for i := len(ms) - 1; i >= 0; i-- {
			rg, err := d.ParagraphRange(p, ms[i].Start, ms[i].End)
			if err != nil {
				continue
			}
			if err := rg.SetRunFormat(fn); err == nil {
				count++
			}
		}
	}
	return count
}

// ReplaceTextFunc 查找整份文档中满足WordFindOptions的全部匹配片段并通过回调函数动态计算替换文本（支持TrackRevisions留痕）
// 入参: query 查找模式, opts 高级查找选项, repl 接收WordTextMatch并返回替换文本的回调函数
// 返回: int 实际替换的匹配总数
func (d *WordDocument) ReplaceTextFunc(query string, opts WordFindOptions, repl func(match WordTextMatch) string) int {
	if d == nil || query == "" || repl == nil {
		return 0
	}
	matches := d.FindText(query, opts)
	if len(matches) == 0 {
		return 0
	}
	byPara := make(map[*WordParagraph][]WordTextMatch)
	var paraOrder []*WordParagraph
	for _, m := range matches {
		if m.Paragraph == nil || m.nonParaText || strings.HasSuffix(m.Location, ":smartart") {
			continue
		}
		if _, seen := byPara[m.Paragraph]; !seen {
			paraOrder = append(paraOrder, m.Paragraph)
		}
		byPara[m.Paragraph] = append(byPara[m.Paragraph], m)
	}
	count := 0
	for _, p := range paraOrder {
		ms := byPara[p]
		for i := len(ms) - 1; i >= 0; i-- {
			rg, err := d.ParagraphRange(p, ms[i].Start, ms[i].End)
			if err != nil {
				continue
			}
			if err := rg.SetText(repl(ms[i])); err == nil {
				count++
			}
		}
	}
	return count
}

// MailMergeFieldNames 自检并提取文档中全部邮件合并字段名（去重保序，排除TableStart/TableEnd标记，识别Image:字段与嵌套域）
// 返回: []string 邮件合并字段名切片
func (d *WordDocument) MailMergeFieldNames() []string {
	if d == nil {
		return nil
	}
	seen := make(map[string]bool)
	var out []string
	add := func(name string) {
		n := strings.TrimSpace(name)
		if n == "" {
			return
		}
		key := strings.ToLower(n)
		if !seen[key] {
			seen[key] = true
			out = append(out, n)
		}
	}
	var inspectInstr func(instr string)
	inspectInstr = func(instr string) {
		if strings.TrimSpace(instr) == "" {
			return
		}
		fp := docxParseFieldInstruction(strings.TrimSpace(instr))
		switch fp.cmd {
		case "MERGEFIELD":
			if len(fp.args) > 0 {
				arg := strings.TrimSpace(fp.args[0])
				low := strings.ToLower(arg)
				if strings.HasPrefix(low, "tablestart:") || strings.HasPrefix(low, "tableend:") {
					return
				}
				if strings.HasPrefix(low, "image:") {
					arg = strings.TrimSpace(arg[len("Image:"):])
				}
				add(arg)
			}
		case "ADDRESSBLOCK":
			add("ADDRESSBLOCK")
		case "GREETINGLINE":
			add("GREETINGLINE")
		}
		pos := 0
		for pos < len(instr) {
			rel := strings.IndexByte(instr[pos:], '{')
			if rel < 0 {
				break
			}
			idx := pos + rel
			end := docxFindMatchingBrace(instr, idx)
			if end < 0 {
				break
			}
			inspectInstr(instr[idx+1 : end])
			pos = end + 1
		}
	}
	d.Walk(func(node WordNode) bool {
		if node.Kind == "run" && node.Run != nil && strings.TrimSpace(node.Run.FieldInstr) != "" {
			inspectInstr(node.Run.FieldInstr)
			for _, tr := range node.Run.IfTrueRuns {
				inspectInstr(tr.FieldInstr)
			}
			for _, fr := range node.Run.IfFalseRuns {
				inspectInstr(fr.FieldInstr)
			}
		}
		return true
	})
	return out
}

// MailMergeRegions 自检并提取文档中全部TableStart:<Region>邮件合并循环区域名称（去重保序）
// 返回: []string 区域名切片
func (d *WordDocument) MailMergeRegions() []string {
	if d == nil {
		return nil
	}
	seen := make(map[string]bool)
	var out []string
	d.Walk(func(node WordNode) bool {
		if node.Kind == "run" && node.Run != nil && strings.TrimSpace(node.Run.FieldInstr) != "" {
			fp := docxParseFieldInstruction(strings.TrimSpace(node.Run.FieldInstr))
			if fp.cmd == "MERGEFIELD" && len(fp.args) > 0 {
				arg := strings.TrimSpace(fp.args[0])
				if strings.HasPrefix(strings.ToLower(arg), "tablestart:") {
					reg := strings.TrimSpace(arg[len("TableStart:"):])
					if reg != "" && !seen[strings.ToLower(reg)] {
						seen[strings.ToLower(reg)] = true
						out = append(out, reg)
					}
				}
			}
		}
		return true
	})
	return out
}

// AppendDocument 将另一WordDocument深度克隆并自动重编号合并样式、列表、批注、书签与脚注尾注追加至当前文档末尾（省略opts时默认UseDestination样式策略并保留源文档页面设置，多次传入取末项）
// 入参: other 待追加源文档指针, opts 可选追加选项（支持WordStyleConflictUseDestination/WordStyleConflictKeepSource/WordStyleConflictKeepDifferent）
// 返回: error 空参数错误
func (d *WordDocument) AppendDocument(other *WordDocument, opts ...WordAppendOptions) error {
	if d == nil || other == nil {
		return ErrNilArgument
	}
	opt := WordAppendOptions{StyleConflict: WordStyleConflictUseDestination}
	if len(opts) > 0 {
		opt = opts[len(opts)-1]
	}
	cp := docxCloneDocument(other)
	mode := opt.StyleConflict
	if mode == "" {
		mode = WordStyleConflictUseDestination
	}
	existStyle := make(map[string]WordStyleDef, len(d.Styles))
	for _, st := range d.Styles {
		if st.ID != "" {
			existStyle[strings.ToLower(strings.TrimSpace(st.ID))] = st
		}
	}
	styleRemap := make(map[string]string)
	allocStyleID := func(baseID string) string {
		for n := 1; ; n++ {
			cand := baseID + "_" + strconv.Itoa(n)
			if _, used := existStyle[strings.ToLower(cand)]; !used {
				return cand
			}
		}
	}
	addIndices := make([]int, 0, len(cp.Styles))
	for i := range cp.Styles {
		st := cp.Styles[i]
		if st.ID == "" {
			continue
		}
		lowID := strings.ToLower(strings.TrimSpace(st.ID))
		existing, conflict := existStyle[lowID]
		if !conflict {
			existStyle[lowID] = st
			addIndices = append(addIndices, i)
			continue
		}
		switch mode {
		case WordStyleConflictKeepSource:
			newID := allocStyleID(st.ID)
			styleRemap[lowID] = newID
			st.ID = newID
			existStyle[strings.ToLower(newID)] = st
			cp.Styles[i] = st
			addIndices = append(addIndices, i)
		case WordStyleConflictKeepDifferent:
			if !docxEqualStyleDef(existing, st) {
				newID := allocStyleID(st.ID)
				styleRemap[lowID] = newID
				st.ID = newID
				existStyle[strings.ToLower(newID)] = st
				cp.Styles[i] = st
				addIndices = append(addIndices, i)
			}
		}
	}
	if len(styleRemap) > 0 {
		docxRewriteDocStyleRefs(cp, styleRemap)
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
	for _, idx := range addIndices {
		if len(listMap) > 0 {
			if cp.Styles[idx].Paragraph != nil && cp.Styles[idx].Paragraph.ListID > 0 {
				if nid, ok := listMap[cp.Styles[idx].Paragraph.ListID]; ok {
					cp.Styles[idx].Paragraph.ListID = nid
				}
			}
			for ci := range cp.Styles[idx].TableConds {
				if cp.Styles[idx].TableConds[ci].Paragraph != nil && cp.Styles[idx].TableConds[ci].Paragraph.ListID > 0 {
					if nid, ok := listMap[cp.Styles[idx].TableConds[ci].Paragraph.ListID]; ok {
						cp.Styles[idx].TableConds[ci].Paragraph.ListID = nid
					}
				}
			}
		}
		d.AddStyle(cp.Styles[idx])
	}
	if opt.UseDestinationPageSetup && len(d.Sections) > 0 {
		var baseSec *WordSection
		for i := len(d.Sections) - 1; i >= 0; i-- {
			if d.Sections[i] != nil {
				baseSec = d.Sections[i]
				break
			}
		}
		if baseSec != nil {
			for _, sec := range cp.Sections {
				if sec == nil {
					continue
				}
				tpl := docxCloneSection(baseSec)
				sec.PageWidth = tpl.PageWidth
				sec.PageHeight = tpl.PageHeight
				sec.Landscape = tpl.Landscape
				sec.PaperCode = tpl.PaperCode
				sec.MarginTop = tpl.MarginTop
				sec.MarginBottom = tpl.MarginBottom
				sec.MarginLeft = tpl.MarginLeft
				sec.MarginRight = tpl.MarginRight
				sec.HasMargins = tpl.HasMargins
				sec.HeaderDist = tpl.HeaderDist
				sec.FooterDist = tpl.FooterDist
				sec.HasHeaderDist = tpl.HasHeaderDist
				sec.HasFooterDist = tpl.HasFooterDist
				sec.Gutter = tpl.Gutter
				sec.GutterTop = tpl.GutterTop
				sec.RTLGutter = tpl.RTLGutter
				sec.Columns = tpl.Columns
				sec.PageBorders = tpl.PageBorders
				sec.DocGrid = tpl.DocGrid
				sec.TextDirection = tpl.TextDirection
				sec.VerticalAlign = tpl.VerticalAlign
				sec.RTL = tpl.RTL
				sec.Background = tpl.Background
				sec.LineNumbers = tpl.LineNumbers
			}
		}
	}
	if len(d.Sections) > 0 && len(cp.Sections) > 0 && cp.Sections[0] != nil {
		first := cp.Sections[0]
		if opt.Continuous {
			first.SectionType = "continuous"
		}
		if first.LinkToPrevious == nil {
			unlink := false
			first.LinkToPrevious = &unlink
			if first.Header == nil {
				first.headerUnlinked = true
			}
			if first.Footer == nil {
				first.footerUnlinked = true
			}
			if first.FirstHeader == nil {
				first.firstHeaderUnlinked = true
			}
			if first.FirstFooter == nil {
				first.firstFooterUnlinked = true
			}
			if first.EvenHeader == nil {
				first.evenHeaderUnlinked = true
			}
			if first.EvenFooter == nil {
				first.evenFooterUnlinked = true
			}
		}
	}
	docxMergeDocContent(d, cp, listMap, false)
	var extraBibSources []WordSource
	if len(cp.CustomXML) > 0 {
		existItemIDs := make(map[string]bool, len(d.CustomXML))
		existPaths := make(map[string]bool, len(d.CustomXML))
		for _, cx := range d.CustomXML {
			if id := strings.ToUpper(strings.TrimSpace(cx.ItemID)); id != "" {
				existItemIDs[id] = true
			}
			if np := normalizeOPCPartName(cx.Path); np != "" {
				existPaths[np] = true
			}
		}
		nextItemIdx := len(d.CustomXML) + 1
		for _, cx := range cp.CustomXML {
			if docxIsBibliographyPart(cx) {
				extraBibSources = append(extraBibSources, docxParseBibliographySources([]CustomXMLPart{cx})...)
				continue
			}
			if id := strings.ToUpper(strings.TrimSpace(cx.ItemID)); id != "" && existItemIDs[id] {
				continue
			}
			nc := CustomXMLPart{
				Path:          cx.Path,
				ItemPropsPath: cx.ItemPropsPath,
				ItemID:        cx.ItemID,
				SchemaURIs:    append([]string(nil), cx.SchemaURIs...),
				Data:          bytes.Clone(cx.Data),
				PropsXML:      bytes.Clone(cx.PropsXML),
			}
			if np := normalizeOPCPartName(nc.Path); np == "" || existPaths[np] {
				for {
					cand := fmt.Sprintf("customXml/item%d.xml", nextItemIdx)
					propsCand := fmt.Sprintf("customXml/itemProps%d.xml", nextItemIdx)
					nextItemIdx++
					if !existPaths[normalizeOPCPartName(cand)] {
						nc.Path = cand
						if nc.ItemPropsPath != "" || len(nc.PropsXML) > 0 || nc.ItemID != "" {
							nc.ItemPropsPath = propsCand
						}
						break
					}
				}
			}
			existPaths[normalizeOPCPartName(nc.Path)] = true
			if id := strings.ToUpper(strings.TrimSpace(nc.ItemID)); id != "" {
				existItemIDs[id] = true
			}
			d.CustomXML = append(d.CustomXML, nc)
		}
	}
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
	for _, src := range cp.Sources {
		if d.FindSource(src.Tag) == nil {
			d.Sources = append(d.Sources, src)
		}
	}
	for _, src := range extraBibSources {
		if d.FindSource(src.Tag) == nil {
			d.Sources = append(d.Sources, src)
		}
	}
	if len(d.Sources) > 0 {
		dedup := make([]CustomXMLPart, 0, len(d.CustomXML))
		seenBib := false
		for _, cx := range d.CustomXML {
			if docxIsBibliographyPart(cx) {
				if seenBib {
					continue
				}
				seenBib = true
			}
			dedup = append(dedup, cx)
		}
		d.CustomXML = docxUpsertBibliographyCustomXML(dedup, d.Sources)
		d.sourcesModified = true
	}
	for _, person := range cp.People {
		_ = d.AddPerson(person)
	}
	d.SDTs = docxCollectAllSDTs(d)
	return nil
}

// SplitByPages 基于真实排版引擎页码映射按1基闭区间列表[startPage,endPage]拆分文档，ranges为空时按1..N逐页拆分
// 入参: ranges 1基页码闭区间切片（空时按1..N逐页拆分）, opts 可选布局ReaderOption
// 返回: []*WordDocument 拆分生成的独立文档切片, error 空文档、越界或布局错误
func (d *WordDocument) SplitByPages(ranges [][2]int, opts ...ReaderOption) ([]*WordDocument, error) {
	return d.SplitByPagesContext(context.Background(), ranges, opts...)
}

// SplitByPagesContext 携带上下文按1基闭区间列表[startPage,endPage]拆分文档，ranges为空时按1..N逐页拆分并保留LinkToPrevious页眉页脚继承
// 入参: ctx 取消上下文（nil采用Background）, ranges 1基页码闭区间切片（空时按1..N逐页拆分）, opts 可选布局ReaderOption
// 返回: []*WordDocument 拆分生成的独立文档切片, error 空文档、取消、越界或布局错误
func (d *WordDocument) SplitByPagesContext(ctx context.Context, ranges [][2]int, opts ...ReaderOption) ([]*WordDocument, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	probe := docxCloneDocument(d)
	type blockLoc struct {
		secIdx int
		blkIdx int
		marker string
	}
	var locs []blockLoc
	var attachMarker func(blk *WordBlock, name string) bool
	attachMarker = func(blk *WordBlock, name string) bool {
		if blk.Paragraph != nil {
			blk.Paragraph.Bookmarks = append(blk.Paragraph.Bookmarks, name)
			return true
		}
		if blk.Table != nil {
			for ri := range blk.Table.Rows {
				for ci := range blk.Table.Rows[ri].Cells {
					for bi := range blk.Table.Rows[ri].Cells[ci].Blocks {
						if attachMarker(&blk.Table.Rows[ri].Cells[ci].Blocks[bi], name) {
							return true
						}
					}
				}
			}
		}
		if blk.SDT != nil {
			for bi := range blk.SDT.Blocks {
				if attachMarker(&blk.SDT.Blocks[bi], name) {
					return true
				}
			}
		}
		return false
	}
	for si, sec := range probe.Sections {
		if sec == nil {
			continue
		}
		for bi := range sec.Blocks {
			mk := fmt.Sprintf("_SplitPg_%d_%d", si, bi)
			if attachMarker(&sec.Blocks[bi], mk) {
				probe.Bookmarks = append(probe.Bookmarks, WordBookmark{Name: mk})
				locs = append(locs, blockLoc{secIdx: si, blkIdx: bi, marker: mk})
			}
		}
	}
	layoutOpts := make([]ReaderOption, 0, len(opts)+1)
	layoutOpts = append(layoutOpts, opts...)
	layoutOpts = append(layoutOpts, WithSceneOutlineMode(SceneOutlineSkip))
	scenes, bms, err := probe.layoutScenesAndBookmarks(ctx, layoutOpts...)
	if err != nil {
		return nil, err
	}
	totalPages := max(len(scenes), 1)
	pageByMarker := make(map[string]int, len(bms))
	for _, bm := range bms {
		if strings.HasPrefix(bm.Name, "_SplitPg_") {
			pageByMarker[bm.Name] = bm.Page + 1
		}
	}
	knownPages := make(map[[2]int]int, len(locs))
	for _, loc := range locs {
		if pg := pageByMarker[loc.marker]; pg > 0 {
			knownPages[[2]int{loc.secIdx, loc.blkIdx}] = pg
		}
	}
	type blockRef struct {
		secIdx int
		blkIdx int
	}
	var ordered []blockRef
	for si, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for bi := range sec.Blocks {
			ordered = append(ordered, blockRef{secIdx: si, blkIdx: bi})
		}
	}
	blockPages := make(map[[2]int]int, len(ordered))
	lastPage := 0
	prevSecIdx := -1
	for _, ref := range ordered {
		if ref.secIdx != prevSecIdx {
			if prevSecIdx >= 0 {
				sType := strings.ToLower(strings.TrimSpace(d.Sections[ref.secIdx].SectionType))
				if sType != "continuous" && sType != "nextcolumn" {
					lastPage = 0
				}
			}
			prevSecIdx = ref.secIdx
		}
		key := [2]int{ref.secIdx, ref.blkIdx}
		if pg := knownPages[key]; pg > 0 {
			blockPages[key] = pg
			lastPage = pg
		} else if lastPage > 0 {
			blockPages[key] = lastPage
		}
	}
	nextPage := 0
	nextSecIdx := -1
	for i := len(ordered) - 1; i >= 0; i-- {
		ref := ordered[i]
		if nextSecIdx >= 0 && ref.secIdx != nextSecIdx {
			sType := strings.ToLower(strings.TrimSpace(d.Sections[nextSecIdx].SectionType))
			if sType != "continuous" && sType != "nextcolumn" {
				nextPage = 0
			}
		}
		nextSecIdx = ref.secIdx
		key := [2]int{ref.secIdx, ref.blkIdx}
		if pg := blockPages[key]; pg > 0 {
			nextPage = pg
		} else if nextPage > 0 {
			blockPages[key] = nextPage
		}
	}
	for i, ref := range ordered {
		key := [2]int{ref.secIdx, ref.blkIdx}
		if blockPages[key] > 0 {
			continue
		}
		pg := 0
		for j := i - 1; j >= 0; j-- {
			if p := blockPages[[2]int{ordered[j].secIdx, ordered[j].blkIdx}]; p > 0 {
				pg = p
				break
			}
		}
		if pg == 0 {
			for j := i + 1; j < len(ordered); j++ {
				if p := blockPages[[2]int{ordered[j].secIdx, ordered[j].blkIdx}]; p > 0 {
					pg = p
					break
				}
			}
		}
		if pg == 0 {
			pg = 1
		}
		blockPages[key] = pg
	}
	resolveInheritedHF := func(secIdx int) (hdr, ftr, fHdr, fFtr, eHdr, eFtr *WordHeaderFooter) {
		slotUnlinked := func(s *WordSection, kind int) bool {
			if s.LinkToPrevious != nil && !*s.LinkToPrevious {
				return true
			}
			switch kind {
			case 0:
				return s.headerUnlinked
			case 1:
				return s.footerUnlinked
			case 2:
				return s.firstHeaderUnlinked
			case 3:
				return s.firstFooterUnlinked
			case 4:
				return s.evenHeaderUnlinked
			case 5:
				return s.evenFooterUnlinked
			}
			return false
		}
		getSlot := func(s *WordSection, kind int) *WordHeaderFooter {
			switch kind {
			case 0:
				return s.Header
			case 1:
				return s.Footer
			case 2:
				return s.FirstHeader
			case 3:
				return s.FirstFooter
			case 4:
				return s.EvenHeader
			case 5:
				return s.EvenFooter
			}
			return nil
		}
		resolveOne := func(kind int) *WordHeaderFooter {
			for k := secIdx; k >= 0; k-- {
				s := d.Sections[k]
				if s == nil {
					continue
				}
				if hf := getSlot(s, kind); hf != nil {
					return docxCloneHeaderFooter(hf)
				}
				if slotUnlinked(s, kind) {
					return nil
				}
			}
			return nil
		}
		return resolveOne(0), resolveOne(1), resolveOne(2), resolveOne(3), resolveOne(4), resolveOne(5)
	}
	targetRanges := ranges
	if len(targetRanges) == 0 {
		targetRanges = make([][2]int, totalPages)
		for p := 1; p <= totalPages; p++ {
			targetRanges[p-1] = [2]int{p, p}
		}
	}
	var out []*WordDocument
	for _, rg := range targetRanges {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		pStart, pEnd := rg[0], rg[1]
		if pStart <= 0 {
			pStart = 1
		}
		if pEnd <= 0 || pEnd > totalPages {
			pEnd = totalPages
		}
		if pStart > pEnd {
			return nil, fmt.Errorf("%w: invalid page range [%d,%d]", ErrOutOfRange, rg[0], rg[1])
		}
		sub := docxCloneDocShell(d)
		prevIncludedSec := -1
		for si, sec := range d.Sections {
			if sec == nil {
				continue
			}
			var picked []WordBlock
			for bi := range sec.Blocks {
				pg := blockPages[[2]int{si, bi}]
				if pg == 0 {
					pg = 1
				}
				if pg >= pStart && pg <= pEnd {
					picked = append(picked, sec.Blocks[bi].Clone())
				}
			}
			if len(picked) > 0 {
				sc := docxCloneSection(sec)
				sc.Blocks = picked
				if prevIncludedSec != si-1 {
					hdr, ftr, fHdr, fFtr, eHdr, eFtr := resolveInheritedHF(si)
					if sc.Header == nil && hdr != nil {
						sc.Header = hdr
					}
					if sc.Footer == nil && ftr != nil {
						sc.Footer = ftr
					}
					if sc.FirstHeader == nil && fHdr != nil {
						sc.FirstHeader = fHdr
					}
					if sc.FirstFooter == nil && fFtr != nil {
						sc.FirstFooter = fFtr
					}
					if sc.EvenHeader == nil && eHdr != nil {
						sc.EvenHeader = eHdr
					}
					if sc.EvenFooter == nil && eFtr != nil {
						sc.EvenFooter = eFtr
					}
					if len(sub.Sections) == 0 {
						sc.LinkToPrevious = nil
					}
				}
				sub.Sections = append(sub.Sections, sc)
				prevIncludedSec = si
			}
		}
		if len(sub.Sections) == 0 && len(d.Sections) > 0 && d.Sections[0] != nil {
			sc := docxCloneSection(d.Sections[0])
			sc.Blocks = nil
			sub.Sections = append(sub.Sections, sc)
		}
		docxAttachUsedAuxToDoc(d, sub)
		out = append(out, sub)
	}
	return out, nil
}

// DeleteParagraph 按指针在全文档正文、表格单元格、内容控件、文本框、页眉页脚、批注与注释中删除目标段落
// 入参: target 待删除段落指针
// 返回: bool 是否成功找到并删除
func (d *WordDocument) DeleteParagraph(target *WordParagraph) bool {
	if d == nil || target == nil {
		return false
	}
	if docxWalkAllDocBlockSlices(d, func(blks *[]WordBlock) bool {
		return docxDeleteParaFromBlocks(blks, target)
	}) {
		d.SDTs = docxCollectAllSDTs(d)
		return true
	}
	return false
}

// DeleteTable 按指针在全文档正文、嵌套单元格、内容控件、文本框、页眉页脚、批注与注释中删除目标表格
// 入参: target 待删除表格指针
// 返回: bool 是否成功找到并删除
func (d *WordDocument) DeleteTable(target *WordTable) bool {
	if d == nil || target == nil {
		return false
	}
	if docxWalkAllDocBlockSlices(d, func(blks *[]WordBlock) bool {
		return docxDeleteTableFromBlocks(blks, target)
	}) {
		d.SDTs = docxCollectAllSDTs(d)
		return true
	}
	return false
}

// InsertTableBefore 在指定目标表格之前插入新表格副本并返回新表格指针
// 入参: target 目标锚点表格指针, tbl 待插入表格定义
// 返回: *WordTable 新插入表格指针, error 参数为空或目标表格未找到错误
func (d *WordDocument) InsertTableBefore(target *WordTable, tbl WordTable) (*WordTable, error) {
	if d == nil || target == nil {
		return nil, ErrNilArgument
	}
	cp := docxCloneTable(&tbl)
	if docxWalkAllDocBlockSlices(d, func(blks *[]WordBlock) bool {
		return docxInsertTableRelative(blks, target, cp, false)
	}) {
		return cp, nil
	}
	return nil, fmt.Errorf("%w: target table", ErrNotFound)
}

// InsertTableAfter 在指定目标表格之后插入新表格副本并返回新表格指针
// 入参: target 目标锚点表格指针, tbl 待插入表格定义
// 返回: *WordTable 新插入表格指针, error 参数为空或目标表格未找到错误
func (d *WordDocument) InsertTableAfter(target *WordTable, tbl WordTable) (*WordTable, error) {
	if d == nil || target == nil {
		return nil, ErrNilArgument
	}
	cp := docxCloneTable(&tbl)
	if docxWalkAllDocBlockSlices(d, func(blks *[]WordBlock) bool {
		return docxInsertTableRelative(blks, target, cp, true)
	}) {
		return cp, nil
	}
	return nil, fmt.Errorf("%w: target table", ErrNotFound)
}

// SetLook 设置表格条件样式应用位掩码<w:tblLook>
// 入参: look 表格条件样式外观标志
// 返回: *WordTable 当前表格指针用于链式调用
func (t *WordTable) SetLook(look WordTableLook) *WordTable {
	if t == nil {
		return nil
	}
	cp := look
	t.Look = &cp
	return t
}

// SetShading 设置表格默认底纹填充色，传入nil清除底纹
// 入参: c 目标底纹色指针
// 返回: *WordTable 当前表格指针用于链式调用
func (t *WordTable) SetShading(c *gfxgo.Color) *WordTable {
	if t == nil {
		return nil
	}
	if c == nil {
		t.Shading = nil
		t.ShadingPaint = nil
		return t
	}
	col := *c
	if col.A == 0 {
		col.A = 1
	}
	t.Shading = &col
	t.ShadingPaint = nil
	return t
}

// SetAlign 设置表格水平对齐方式（left/center/right）
// 入参: align 对齐方式字符串
// 返回: *WordTable 当前表格指针用于链式调用
func (t *WordTable) SetAlign(align string) *WordTable {
	if t == nil {
		return nil
	}
	t.Align = strings.TrimSpace(align)
	return t
}

// SetDefaultPadding 设置表格默认单元格上右下左内边距（单位pt）
// 入参: top 上边距, right 右边距, bottom 下边距, left 左边距
// 返回: *WordTable 当前表格指针用于链式调用
func (t *WordTable) SetDefaultPadding(top, right, bottom, left float64) *WordTable {
	if t == nil {
		return nil
	}
	t.DefaultPadding = [4]float64{top, right, bottom, left}
	t.HasDefaultPadding = [4]bool{true, true, true, true}
	return t
}

// AddRowTexts 向表格末尾追加一行并按顺序将文本填入各单元格并返回新行指针
// 入参: texts 各列单元格纯文本切片
// 返回: *WordTableRow 新追加的表格行指针
func (t *WordTable) AddRowTexts(texts ...string) *WordTableRow {
	if t == nil {
		return nil
	}
	n := len(texts)
	if n == 0 {
		n = len(t.ColWidths)
	}
	if n == 0 && len(t.Rows) > 0 {
		n = len(t.Rows[len(t.Rows)-1].Cells)
	}
	if n == 0 {
		n = 1
	}
	row := WordTableRow{Cells: make([]WordTableCell, n)}
	for i := 0; i < n; i++ {
		p := &WordParagraph{}
		if i < len(texts) && texts[i] != "" {
			p.Runs = []WordRun{{Text: texts[i]}}
		}
		row.Cells[i] = WordTableCell{
			ColSpan: 1,
			RowSpan: 1,
			Blocks:  []WordBlock{{Kind: "paragraph", Paragraph: p}},
		}
	}
	t.Rows = append(t.Rows, row)
	return &t.Rows[len(t.Rows)-1]
}

// FillRow 按行索引批量填充目标行各单元格纯文本，列数不足时自动补齐单元格
// 入参: rowIdx 0基行索引, texts 各列单元格纯文本切片
// 返回: error 空对象或行索引越界错误
func (t *WordTable) FillRow(rowIdx int, texts ...string) error {
	if t == nil {
		return ErrNilArgument
	}
	if rowIdx < 0 || rowIdx >= len(t.Rows) {
		return fmt.Errorf("%w: table row %d", ErrOutOfRange, rowIdx)
	}
	row := &t.Rows[rowIdx]
	for len(row.Cells) < len(texts) {
		row.Cells = append(row.Cells, WordTableCell{ColSpan: 1, RowSpan: 1})
	}
	for i, txt := range texts {
		p := &WordParagraph{}
		if txt != "" {
			p.Runs = []WordRun{{Text: txt}}
		}
		row.Cells[i].Blocks = []WordBlock{{Kind: "paragraph", Paragraph: p}}
	}
	return nil
}

// SetHeader 设置表格行是否作为跨页重复表头行<w:tblHeader/>
// 入参: v 是否为表头行
// 返回: *WordTableRow 当前行指针用于链式调用
func (row *WordTableRow) SetHeader(v bool) *WordTableRow {
	if row == nil {
		return nil
	}
	row.IsHeader = v
	return row
}

// SetCantSplit 设置表格行是否禁止跨页拆分<w:cantSplit/>
// 入参: v 是否禁止跨页拆分
// 返回: *WordTableRow 当前行指针用于链式调用
func (row *WordTableRow) SetCantSplit(v bool) *WordTableRow {
	if row == nil {
		return nil
	}
	row.CantSplit = v
	return row
}

// SetHeight 设置表格行高（单位pt）及是否固定行高规则
// 入参: pt 行高pt值, exact true为固定值exact，false为最小值atLeast
// 返回: *WordTableRow 当前行指针用于链式调用
func (row *WordTableRow) SetHeight(pt float64, exact bool) *WordTableRow {
	if row == nil {
		return nil
	}
	row.Height = pt
	row.ExactHeight = exact
	return row
}

// SetShading 设置单元格背景底纹色，传入nil清除底纹
// 入参: col 目标底纹色指针
// 返回: *WordTableCell 当前单元格指针用于链式调用
func (c *WordTableCell) SetShading(col *gfxgo.Color) *WordTableCell {
	if c == nil {
		return nil
	}
	if col == nil {
		c.Shading = nil
		c.ShadingPaint = nil
		return c
	}
	v := *col
	if v.A == 0 {
		v.A = 1
	}
	c.Shading = &v
	c.ShadingPaint = nil
	return c
}

// SetVerticalAlign 设置单元格内容垂直对齐方式（top/center/bottom）
// 入参: verticalAlign 垂直对齐方式字符串
// 返回: *WordTableCell 当前单元格指针用于链式调用
func (c *WordTableCell) SetVerticalAlign(verticalAlign string) *WordTableCell {
	if c == nil {
		return nil
	}
	c.VerticalAlign = strings.TrimSpace(verticalAlign)
	return c
}

// SetPadding 设置单元格上右下左内边距（单位pt）
// 入参: top 上边距, right 右边距, bottom 下边距, left 左边距
// 返回: *WordTableCell 当前单元格指针用于链式调用
func (c *WordTableCell) SetPadding(top, right, bottom, left float64) *WordTableCell {
	if c == nil {
		return nil
	}
	c.Padding = [4]float64{top, right, bottom, left}
	c.HasPadding = [4]bool{true, true, true, true}
	return c
}

// SetBorders 设置单元格四边边框（上右下左），传入nil边将显式清除对应边框
// 入参: b 四边边框描边指针数组
// 返回: *WordTableCell 当前单元格指针用于链式调用
func (c *WordTableCell) SetBorders(b [4]*SceneStroke) *WordTableCell {
	if c == nil {
		return nil
	}
	for i := 0; i < 4; i++ {
		if b[i] != nil {
			cp := *b[i]
			c.Borders[i] = &cp
		} else {
			c.Borders[i] = nil
		}
		c.ExplicitBorders[i] = true
	}
	return c
}

// SetKeepNext 设置段落是否与下段同页<w:keepNext/>
// 入参: v 是否与下段同页
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetKeepNext(v bool) *WordParagraph {
	if p == nil {
		return nil
	}
	p.KeepNext = v
	if p.parsedDirect != nil {
		cp := *p.parsedDirect
		cp.hasKeepNext = true
		p.parsedDirect = &cp
	}
	return p
}

// SetKeepLines 设置段落内所有行是否保持同页<w:keepLines/>
// 入参: v 是否段中不分页
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetKeepLines(v bool) *WordParagraph {
	if p == nil {
		return nil
	}
	p.KeepLines = v
	if p.parsedDirect != nil {
		cp := *p.parsedDirect
		cp.hasKeepLines = true
		p.parsedDirect = &cp
	}
	return p
}

// SetPageBreakBefore 设置段落前是否强制分页<w:pageBreakBefore/>
// 入参: v 是否段前分页
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetPageBreakBefore(v bool) *WordParagraph {
	if p == nil {
		return nil
	}
	p.PageBreakBefore = v
	if p.parsedDirect != nil {
		cp := *p.parsedDirect
		cp.hasPageBreakBefore = true
		p.parsedDirect = &cp
	}
	return p
}

// SetShading 设置段落底纹色，传入nil清除底纹
// 入参: c 目标底纹色指针
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetShading(c *gfxgo.Color) *WordParagraph {
	if p == nil {
		return nil
	}
	if c == nil {
		p.Shading = nil
		p.ShadingPaint = nil
	} else {
		v := *c
		if v.A == 0 {
			v.A = 1
		}
		p.Shading = &v
		p.ShadingPaint = nil
	}
	if p.parsedDirect != nil {
		cp := *p.parsedDirect
		cp.hasShading = true
		p.parsedDirect = &cp
	}
	return p
}

// SetBorders 设置段落四边边框（上右下左），传入nil边将显式清除对应边框
// 入参: b 四边边框描边指针数组
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetBorders(b [4]*SceneStroke) *WordParagraph {
	if p == nil {
		return nil
	}
	for i := 0; i < 4; i++ {
		if b[i] != nil {
			cp := *b[i]
			p.Borders[i] = &cp
		} else {
			p.Borders[i] = nil
		}
		p.ExplicitBorders[i] = true
	}
	if p.parsedDirect != nil {
		cp := *p.parsedDirect
		cp.hasBorders = [4]bool{true, true, true, true}
		p.parsedDirect = &cp
	}
	return p
}

// SetRTL 设置段落是否为从右到左双向排版<w:bidi/>
// 入参: v 是否启用RTL排版
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetRTL(v bool) *WordParagraph {
	if p == nil {
		return nil
	}
	p.RTL = v
	if p.parsedDirect != nil {
		cp := *p.parsedDirect
		cp.hasRTL = true
		p.parsedDirect = &cp
	}
	return p
}

// SetOutlineLevel 设置段落大纲级别（1~9为标题级别，0为正文文本）
// 入参: level 大纲级别（0~9）
// 返回: *WordParagraph 当前段落指针用于链式调用
func (p *WordParagraph) SetOutlineLevel(level int) *WordParagraph {
	if p == nil {
		return nil
	}
	if level < 0 {
		level = 0
	}
	if level > 9 {
		level = 9
	}
	p.OutlineLevel = level
	p.ExplicitOutlineLevel = true
	if p.parsedDirect != nil {
		cp := *p.parsedDirect
		cp.hasOutlineLevel = true
		p.parsedDirect = &cp
	}
	return p
}

// SetBoldCS 设置Run复杂脚本粗体状态并维护ExplicitBoldCS标志
// 入参: v 是否开启复杂脚本粗体
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetBoldCS(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.BoldCS = v
	r.ExplicitBoldCS = true
	if r.parsedDirect != nil {
		cp := *r.parsedDirect
		cp.hasBoldCS = true
		r.parsedDirect = &cp
	}
	return r
}

// SetItalicCS 设置Run复杂脚本斜体状态并维护ExplicitItalicCS标志
// 入参: v 是否开启复杂脚本斜体
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetItalicCS(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.ItalicCS = v
	r.ExplicitItalicCS = true
	if r.parsedDirect != nil {
		cp := *r.parsedDirect
		cp.hasItalicCS = true
		r.parsedDirect = &cp
	}
	return r
}

// SetFontSizeCS 设置Run复杂脚本字号（单位pt）并维护directFontSizeCS标志
// 入参: pt 复杂脚本字号pt值
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetFontSizeCS(pt float64) *WordRun {
	if r == nil {
		return nil
	}
	r.FontSizeCS = pt
	r.directFontSizeCS = true
	if r.parsedDirect != nil {
		cp := *r.parsedDirect
		cp.hasSizeCS = true
		r.parsedDirect = &cp
	}
	return r
}

// SetRTL 设置Run是否为从右到左复杂脚本文字方向<w:rtl/>
// 入参: v 是否开启RTL
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetRTL(v bool) *WordRun {
	if r == nil {
		return nil
	}
	r.RTL = v
	if r.parsedDirect != nil {
		cp := *r.parsedDirect
		cp.hasRTL = true
		r.parsedDirect = &cp
	}
	return r
}

// SetLang 设置Run语言区域标签（如en-US、zh-CN、ar-SA）
// 入参: lang BCP-47语言标签
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetLang(lang string) *WordRun {
	if r == nil {
		return nil
	}
	r.Lang = strings.TrimSpace(lang)
	if r.parsedDirect != nil {
		cp := *r.parsedDirect
		cp.hasLang = true
		r.parsedDirect = &cp
	}
	return r
}

// SetPosition 设置Run字符基线垂直升降偏移（单位pt，正数抬升负数下沉）
// 入参: pt 基线偏移pt值
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetPosition(pt float64) *WordRun {
	if r == nil {
		return nil
	}
	r.Position = pt
	if r.parsedDirect != nil {
		cp := *r.parsedDirect
		cp.hasPosition = true
		r.parsedDirect = &cp
	}
	return r
}

// SetCharScaleX 设置Run字符水平缩放倍率（如1.0为100%，1.5为150%）
// 入参: scale 水平缩放倍率
// 返回: *WordRun 当前Run指针用于链式调用
func (r *WordRun) SetCharScaleX(scale float64) *WordRun {
	if r == nil {
		return nil
	}
	r.CharScaleX = scale
	if r.parsedDirect != nil {
		cp := *r.parsedDirect
		cp.hasCharScaleX = true
		r.parsedDirect = &cp
	}
	return r
}

// Stats 统计并返回文档的节、段落、表格、词数、字符数、图形媒体、批注、注释、书签、超链接与域摘要
// 返回: WordDocumentStats 文档统计摘要
func (d *WordDocument) Stats() WordDocumentStats {
	var st WordDocumentStats
	if d == nil {
		return st
	}
	st.Sections = len(d.Sections)
	st.Comments = len(d.Comments)
	st.Footnotes = len(d.Footnotes)
	st.Endnotes = len(d.Endnotes)
	st.Bookmarks = len(d.AllBookmarks())
	st.Hyperlinks = len(d.Hyperlinks())
	st.Fields = len(d.Fields())
	var walkRuns func(runs []WordRun)
	var walkBlocks func(blks []WordBlock)
	var walkShape func(sh *WordShape)
	walkShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		if len(sh.Blocks) > 0 {
			walkBlocks(sh.Blocks)
		}
		for i := range sh.ChildImages {
			if sh.ChildImages[i] != nil {
				st.Images++
			}
		}
		for i := range sh.ChildCharts {
			if sh.ChildCharts[i] != nil {
				st.Charts++
			}
		}
		for i := range sh.Children {
			if sh.Children[i] != nil {
				st.Shapes++
				walkShape(sh.Children[i])
			}
		}
	}
	walkRuns = func(runs []WordRun) {
		for i := range runs {
			r := &runs[i]
			st.Runs++
			if r.Text != "" {
				w, c := docxCountWordsAndChars(r.Text)
				st.Words += w
				st.Characters += c
			}
			if r.Image != nil {
				st.Images++
			}
			if r.Shape != nil {
				st.Shapes++
				walkShape(r.Shape)
			}
			if r.VML != nil && len(r.VML.textBoxes) > 0 {
				keys := make([]string, 0, len(r.VML.textBoxes))
				for k := range r.VML.textBoxes {
					keys = append(keys, k)
				}
				sort.Strings(keys)
				for _, k := range keys {
					walkBlocks(r.VML.textBoxes[k])
				}
			}
			if r.Chart != nil {
				st.Charts++
			}
			if r.SDT != nil {
				if len(r.SDT.Runs) > 0 {
					walkRuns(r.SDT.Runs)
				}
				if len(r.SDT.Blocks) > 0 {
					walkBlocks(r.SDT.Blocks)
				}
			}
		}
	}
	walkBlocks = func(blks []WordBlock) {
		for i := range blks {
			switch docxNormalizeBlockKind(blks[i]) {
			case "paragraph":
				if p := blks[i].Paragraph; p != nil {
					st.Paragraphs++
					walkRuns(p.Runs)
				}
			case "table":
				if t := blks[i].Table; t != nil {
					st.Tables++
					for ri := range t.Rows {
						for ci := range t.Rows[ri].Cells {
							walkBlocks(t.Rows[ri].Cells[ci].Blocks)
						}
					}
				}
			case "sdt":
				if blks[i].SDT != nil {
					walkBlocks(blks[i].SDT.Blocks)
				}
			case "altChunk":
				if blks[i].AltChunk != nil {
					walkBlocks(blks[i].AltChunk.Blocks)
				}
			}
		}
	}
	for _, sec := range d.Sections {
		if sec != nil {
			walkBlocks(sec.Blocks)
		}
	}
	return st
}

// EffectiveHeader 按节索引与页眉类型（"default"/"first"/"even"）结合首页/奇偶页开关与LinkToPrevious继承规则求解实际生效页眉
// 入参: secIdx 0基节索引, kind 页眉类型标识
// 返回: *WordHeaderFooter 实际生效的页眉指针，无生效页眉返回nil
func (d *WordDocument) EffectiveHeader(secIdx int, kind string) *WordHeaderFooter {
	if d == nil || secIdx < 0 || secIdx >= len(d.Sections) || d.Sections[secIdx] == nil {
		return nil
	}
	k := strings.ToLower(strings.TrimSpace(kind))
	if k != "first" && k != "even" {
		k = "default"
	}
	if k == "first" && !docxSectionTitlePg(*d.Sections[secIdx]) {
		k = "default"
	}
	if k == "even" {
		evenEnabled := false
		for _, sec := range d.Sections {
			if sec != nil && docxSectionEvenOdd(*sec) {
				evenEnabled = true
				break
			}
		}
		if !evenEnabled {
			k = "default"
		}
	}
	for i := secIdx; i >= 0; i-- {
		s := d.Sections[i]
		if s == nil {
			continue
		}
		var hf *WordHeaderFooter
		var slotUnlinked bool
		switch k {
		case "first":
			hf = s.FirstHeader
			slotUnlinked = s.firstHeaderUnlinked
		case "even":
			hf = s.EvenHeader
			slotUnlinked = s.evenHeaderUnlinked
		default:
			hf = s.Header
			slotUnlinked = s.headerUnlinked
		}
		if hf != nil {
			return hf
		}
		if slotUnlinked || (s.LinkToPrevious != nil && !*s.LinkToPrevious) {
			return nil
		}
	}
	return nil
}

// EffectiveFooter 按节索引与页脚类型（"default"/"first"/"even"）结合首页/奇偶页开关与LinkToPrevious继承规则求解实际生效页脚
// 入参: secIdx 0基节索引, kind 页脚类型标识
// 返回: *WordHeaderFooter 实际生效的页脚指针，无生效页脚返回nil
func (d *WordDocument) EffectiveFooter(secIdx int, kind string) *WordHeaderFooter {
	if d == nil || secIdx < 0 || secIdx >= len(d.Sections) || d.Sections[secIdx] == nil {
		return nil
	}
	k := strings.ToLower(strings.TrimSpace(kind))
	if k != "first" && k != "even" {
		k = "default"
	}
	if k == "first" && !docxSectionTitlePg(*d.Sections[secIdx]) {
		k = "default"
	}
	if k == "even" {
		evenEnabled := false
		for _, sec := range d.Sections {
			if sec != nil && docxSectionEvenOdd(*sec) {
				evenEnabled = true
				break
			}
		}
		if !evenEnabled {
			k = "default"
		}
	}
	for i := secIdx; i >= 0; i-- {
		s := d.Sections[i]
		if s == nil {
			continue
		}
		var hf *WordHeaderFooter
		var slotUnlinked bool
		switch k {
		case "first":
			hf = s.FirstFooter
			slotUnlinked = s.firstFooterUnlinked
		case "even":
			hf = s.EvenFooter
			slotUnlinked = s.evenFooterUnlinked
		default:
			hf = s.Footer
			slotUnlinked = s.footerUnlinked
		}
		if hf != nil {
			return hf
		}
		if slotUnlinked || (s.LinkToPrevious != nil && !*s.LinkToPrevious) {
			return nil
		}
	}
	return nil
}

// CommentThreads 按ParentParaID将文档全部批注聚合为根批注与回复列表组成的讨论线程切片
// 返回: []WordCommentThread 批注讨论线程切片
func (d *WordDocument) CommentThreads() []WordCommentThread {
	if d == nil || len(d.Comments) == 0 {
		return nil
	}
	byParaID := make(map[string]int, len(d.Comments))
	for i, c := range d.Comments {
		pid := strings.ToUpper(strings.TrimSpace(c.ParaID))
		if pid != "" {
			byParaID[pid] = i
		}
	}
	rootIdxOf := make([]int, len(d.Comments))
	for i := range d.Comments {
		cur := i
		visited := make(map[int]bool)
		for !visited[cur] {
			visited[cur] = true
			pp := strings.ToUpper(strings.TrimSpace(d.Comments[cur].ParentParaID))
			if pp == "" {
				break
			}
			pIdx, ok := byParaID[pp]
			if !ok || visited[pIdx] {
				break
			}
			cur = pIdx
		}
		rootIdxOf[i] = cur
	}
	threadIdx := make(map[int]int)
	var out []WordCommentThread
	for i, c := range d.Comments {
		if rootIdxOf[i] == i {
			threadIdx[i] = len(out)
			out = append(out, WordCommentThread{
				Root: c,
				Done: c.Done,
			})
		}
	}
	for i, c := range d.Comments {
		rIdx := rootIdxOf[i]
		if rIdx == i {
			continue
		}
		if ti, ok := threadIdx[rIdx]; ok {
			out[ti].Replies = append(out[ti].Replies, c)
		}
	}
	return out
}

// CrossReferences 扫描文档全范围提取全部REF、PAGEREF与NOTEREF交叉引用域并核验目标书签有效性
// 返回: []WordCrossReference 交叉引用条目切片
func (d *WordDocument) CrossReferences() []WordCrossReference {
	if d == nil {
		return nil
	}
	bmSet := make(map[string]bool)
	for _, bm := range d.AllBookmarks() {
		if name := strings.ToLower(strings.TrimSpace(bm.Name)); name != "" {
			bmSet[name] = true
		}
	}
	var out []WordCrossReference
	var scanRuns func(p *WordParagraph, runs []WordRun, secIdx int, loc string, outerRunIdx int, curSDT *WordSDT)
	var scanBlocks func(blks []WordBlock, secIdx int, loc string)
	var scanShape func(sh *WordShape, secIdx int, loc string)
	scanShape = func(sh *WordShape, secIdx int, loc string) {
		if sh == nil {
			return
		}
		if len(sh.Blocks) > 0 {
			scanBlocks(sh.Blocks, secIdx, loc)
		}
		for i := range sh.Children {
			scanShape(sh.Children[i], secIdx, loc)
		}
	}
	scanRuns = func(p *WordParagraph, runs []WordRun, secIdx int, loc string, outerRunIdx int, curSDT *WordSDT) {
		for ri := range runs {
			r := &runs[ri]
			if kind, target, sw, ok := docxParseCrossRefField(r.FieldInstr); ok {
				runIdx := ri
				sdtRunIdx := -1
				if curSDT != nil {
					runIdx = outerRunIdx
					sdtRunIdx = ri
				}
				out = append(out, WordCrossReference{
					Kind:         kind,
					Target:       target,
					Instruction:  strings.TrimSpace(r.FieldInstr),
					DisplayText:  r.Text,
					Switches:     sw,
					SectionIndex: secIdx,
					Location:     loc,
					Paragraph:    p,
					RunIndex:     runIdx,
					SDT:          curSDT,
					SDTRunIndex:  sdtRunIdx,
					Resolved:     bmSet[strings.ToLower(target)],
				})
			}
			if r.SDT != nil {
				nextOuter := outerRunIdx
				if nextOuter < 0 {
					nextOuter = ri
				}
				if len(r.SDT.Runs) > 0 {
					scanRuns(p, r.SDT.Runs, secIdx, loc, nextOuter, r.SDT)
				}
				if len(r.SDT.Blocks) > 0 {
					scanBlocks(r.SDT.Blocks, secIdx, loc)
				}
			}
			if r.Shape != nil {
				scanShape(r.Shape, secIdx, loc)
			}
			if r.VML != nil && len(r.VML.textBoxes) > 0 {
				keys := make([]string, 0, len(r.VML.textBoxes))
				for k := range r.VML.textBoxes {
					keys = append(keys, k)
				}
				sort.Strings(keys)
				for _, k := range keys {
					scanBlocks(r.VML.textBoxes[k], secIdx, loc)
				}
			}
		}
	}
	scanBlocks = func(blks []WordBlock, secIdx int, loc string) {
		for i := range blks {
			switch docxNormalizeBlockKind(blks[i]) {
			case "paragraph":
				if p := blks[i].Paragraph; p != nil {
					scanRuns(p, p.Runs, secIdx, loc, -1, nil)
				}
			case "table":
				if t := blks[i].Table; t != nil {
					for ri := range t.Rows {
						for ci := range t.Rows[ri].Cells {
							scanBlocks(t.Rows[ri].Cells[ci].Blocks, secIdx, loc)
						}
					}
				}
			case "sdt":
				if blks[i].SDT != nil {
					scanBlocks(blks[i].SDT.Blocks, secIdx, loc)
				}
			case "altChunk":
				if blks[i].AltChunk != nil {
					scanBlocks(blks[i].AltChunk.Blocks, secIdx, loc)
				}
			}
		}
	}
	for si, sec := range d.Sections {
		if sec == nil {
			continue
		}
		scanBlocks(sec.Blocks, si, "body")
		if sec.Header != nil {
			scanBlocks(sec.Header.Blocks, si, "header")
		}
		if sec.Footer != nil {
			scanBlocks(sec.Footer.Blocks, si, "footer")
		}
		if sec.FirstHeader != nil {
			scanBlocks(sec.FirstHeader.Blocks, si, "firstHeader")
		}
		if sec.FirstFooter != nil {
			scanBlocks(sec.FirstFooter.Blocks, si, "firstFooter")
		}
		if sec.EvenHeader != nil {
			scanBlocks(sec.EvenHeader.Blocks, si, "evenHeader")
		}
		if sec.EvenFooter != nil {
			scanBlocks(sec.EvenFooter.Blocks, si, "evenFooter")
		}
	}
	for i := range d.Footnotes {
		scanBlocks(d.Footnotes[i].Blocks, -1, "footnote")
	}
	for i := range d.Endnotes {
		scanBlocks(d.Endnotes[i].Blocks, -1, "endnote")
	}
	for i := range d.Comments {
		scanBlocks(d.Comments[i].Blocks, -1, "comment")
	}
	return out
}

// EvaluateTableFormulas 按依赖拓扑序重新计算文档内全部表格公式域并回填显示文本，返回参与重算的表格公式数量
// 返回: int 重算的表格公式域数量
func (d *WordDocument) EvaluateTableFormulas() int {
	if d == nil {
		return 0
	}
	bmTexts := make(map[string]string, len(d.bookmarkTexts))
	for k, v := range d.bookmarkTexts {
		bmTexts[k] = v
	}
	var collectBM func(blks []WordBlock)
	var collectBMRuns func(runs []WordRun)
	var collectBMShape func(sh *WordShape)
	collectBMShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		if len(sh.Blocks) > 0 {
			collectBM(sh.Blocks)
		}
		for i := range sh.Children {
			collectBMShape(sh.Children[i])
		}
	}
	collectBMRuns = func(runs []WordRun) {
		for i := range runs {
			r := &runs[i]
			for _, bm := range r.BookmarkNames {
				if bm != "" && r.Text != "" {
					bmTexts[bm] = r.Text
				}
			}
			if r.Shape != nil {
				collectBMShape(r.Shape)
			}
			if r.VML != nil && len(r.VML.textBoxes) > 0 {
				keys := make([]string, 0, len(r.VML.textBoxes))
				for k := range r.VML.textBoxes {
					keys = append(keys, k)
				}
				sort.Strings(keys)
				for _, k := range keys {
					collectBM(r.VML.textBoxes[k])
				}
			}
			if r.SDT != nil {
				if len(r.SDT.Runs) > 0 {
					collectBMRuns(r.SDT.Runs)
				}
				if len(r.SDT.Blocks) > 0 {
					collectBM(r.SDT.Blocks)
				}
			}
		}
	}
	collectBM = func(blks []WordBlock) {
		for i := range blks {
			switch docxNormalizeBlockKind(blks[i]) {
			case "paragraph":
				p := blks[i].Paragraph
				if p == nil {
					continue
				}
				txt := docxParagraphPlainText(p)
				for _, bm := range p.Bookmarks {
					if bm != "" && txt != "" {
						bmTexts[bm] = txt
					}
				}
				collectBMRuns(p.Runs)
			case "table":
				if blks[i].Table != nil {
					for ri := range blks[i].Table.Rows {
						for ci := range blks[i].Table.Rows[ri].Cells {
							collectBM(blks[i].Table.Rows[ri].Cells[ci].Blocks)
						}
					}
				}
			case "sdt":
				if blks[i].SDT != nil && !blks[i].SDT.isTOC {
					collectBM(blks[i].SDT.Blocks)
				}
			case "altChunk":
				if blks[i].AltChunk != nil {
					collectBM(blks[i].AltChunk.Blocks)
				}
			}
		}
	}
	docxWalkAllDocBlockSlices(d, func(blks *[]WordBlock) bool {
		collectBM(*blks)
		return false
	})
	count := 0
	var walkCount func(blks []WordBlock, inTable bool)
	var walkCountRuns func(runs []WordRun, inTable bool)
	var walkCountShape func(sh *WordShape)
	walkCountShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		if len(sh.Blocks) > 0 {
			walkCount(sh.Blocks, false)
		}
		for i := range sh.Children {
			walkCountShape(sh.Children[i])
		}
	}
	walkCountRuns = func(runs []WordRun, inTable bool) {
		for i := range runs {
			r := &runs[i]
			if inTable && strings.HasPrefix(strings.TrimSpace(r.FieldInstr), "=") {
				count++
			}
			if r.Shape != nil {
				walkCountShape(r.Shape)
			}
			if r.VML != nil && len(r.VML.textBoxes) > 0 {
				keys := make([]string, 0, len(r.VML.textBoxes))
				for k := range r.VML.textBoxes {
					keys = append(keys, k)
				}
				sort.Strings(keys)
				for _, k := range keys {
					walkCount(r.VML.textBoxes[k], false)
				}
			}
			if r.SDT != nil && len(r.SDT.Runs) > 0 {
				walkCountRuns(r.SDT.Runs, inTable)
			}
		}
	}
	walkCount = func(blks []WordBlock, inTable bool) {
		for i := range blks {
			switch docxNormalizedBlockKind(blks[i]) {
			case "table":
				if blks[i].Table != nil {
					for ri := range blks[i].Table.Rows {
						for ci := range blks[i].Table.Rows[ri].Cells {
							walkCount(blks[i].Table.Rows[ri].Cells[ci].Blocks, true)
						}
					}
				}
			case "sdt":
				if blks[i].SDT != nil && !blks[i].SDT.isTOC {
					walkCount(blks[i].SDT.Blocks, inTable)
				}
			case "paragraph":
				if blks[i].Paragraph != nil {
					walkCountRuns(blks[i].Paragraph.Runs, inTable)
				}
			}
		}
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		walkCount(sec.Blocks, false)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				walkCount(hf.Blocks, false)
			}
		}
	}
	for i := range d.Footnotes {
		walkCount(d.Footnotes[i].Blocks, false)
	}
	for i := range d.Endnotes {
		walkCount(d.Endnotes[i].Blocks, false)
	}
	for i := range d.Comments {
		walkCount(d.Comments[i].Blocks, false)
	}
	for _, extra := range []*[]WordBlock{&d.FootnoteSeparator, &d.FootnoteContinuationSeparator, &d.FootnoteContinuationNotice, &d.EndnoteSeparator, &d.EndnoteContinuationSeparator, &d.EndnoteContinuationNotice} {
		if len(*extra) > 0 {
			walkCount(*extra, false)
		}
	}
	if count == 0 {
		return 0
	}
	docxEvalDocumentFormulas(d, bmTexts)
	return count
}

// RefreshListLabels 依据文档Lists编号定义重新计算全部列表段落的ListLabel与FullListLabel并返回更新段落数
// 返回: int 刷新的列表段落数量
func (d *WordDocument) RefreshListLabels() int {
	if d == nil || len(d.Lists) == 0 {
		return 0
	}
	listByID := make(map[int]*WordListDef, len(d.Lists))
	for i := range d.Lists {
		if d.Lists[i].ID > 0 {
			listByID[d.Lists[i].ID] = &d.Lists[i]
		}
	}
	counters := make(map[int][9]int)
	started := make(map[int][9]bool)
	updated := 0
	for _, sec := range d.Sections {
		if sec != nil {
			docxRefreshBlocksListLabels(sec.Blocks, listByID, counters, started, &updated)
		}
	}
	return updated
}

// CompatibilityMode 返回文档Word兼容模式版本（如11/12/14/15），未显式配置时默认返回15
// 返回: int 兼容模式版本号
func (d *WordDocument) CompatibilityMode() int {
	if d == nil {
		return 0
	}
	if d.compatibilityMode > 0 {
		return d.compatibilityMode
	}
	return 15
}

// SetCompatibilityMode 设置文档Word兼容模式版本（如11/12/14/15）并标记兼容节待写出
// 入参: mode 目标兼容模式版本号
func (d *WordDocument) SetCompatibilityMode(mode int) {
	if d == nil || mode <= 0 {
		return
	}
	d.compatibilityMode = mode
	d.compatModified = true
	val := strconv.Itoa(mode)
	for i := range d.compatSettings {
		if strings.EqualFold(d.compatSettings[i].name, "compatibilityMode") {
			d.compatSettings[i].val = val
			return
		}
	}
}

// ImportStyles 从源文档深拷贝导入全部样式定义，按overwrite决定同名样式覆盖或跳过并返回实际导入样式数
// 入参: src 源WordDocument指针, overwrite true覆盖同名样式，false跳过保留当前文档样式
// 返回: int 实际导入或覆盖的样式数量
func (d *WordDocument) ImportStyles(src *WordDocument, overwrite bool) int {
	if d == nil || src == nil || len(src.Styles) == 0 {
		return 0
	}
	idxByID := make(map[string]int, len(d.Styles))
	for i, st := range d.Styles {
		if id := strings.ToLower(strings.TrimSpace(st.ID)); id != "" {
			idxByID[id] = i
		}
	}
	if d.modifiedStyles == nil {
		d.modifiedStyles = make(map[string]bool)
	}
	imported := 0
	for _, st := range src.Styles {
		key := strings.ToLower(strings.TrimSpace(st.ID))
		if key == "" {
			continue
		}
		cp := docxCloneStyleDef(st)
		if idx, exists := idxByID[key]; exists {
			if !overwrite {
				continue
			}
			d.Styles[idx] = cp
		} else {
			idxByID[key] = len(d.Styles)
			d.Styles = append(d.Styles, cp)
		}
		for k := range d.modifiedStyles {
			if strings.EqualFold(strings.TrimSpace(k), cp.ID) {
				delete(d.modifiedStyles, k)
			}
		}
		d.modifiedStyles[cp.ID] = true
		for k := range d.deletedStyles {
			if strings.EqualFold(strings.TrimSpace(k), cp.ID) {
				delete(d.deletedStyles, k)
			}
		}
		imported++
	}
	return imported
}

// ImportTheme 从源文档深拷贝导入主题定义至当前文档
// 入参: src 源WordDocument指针
// 返回: bool 源文档存在有效主题并成功导入返回true
func (d *WordDocument) ImportTheme(src *WordDocument) bool {
	if d == nil || src == nil || src.Theme == nil {
		return false
	}
	d.Theme = docxCloneTheme(src.Theme)
	return true
}

// ImportLists 从源文档深拷贝导入全部多级列表定义并自动避让ID冲突，返回源列表ID至目标列表ID的映射表
// 入参: src 源WordDocument指针
// 返回: map[int]int 源列表ID至新列表ID的映射关系
func (d *WordDocument) ImportLists(src *WordDocument) map[int]int {
	if d == nil || src == nil || len(src.Lists) == 0 {
		return nil
	}
	usedID := make(map[int]bool, len(d.Lists))
	usedAbs := make(map[int]bool, len(d.Lists))
	maxID := 0
	maxAbs := -1
	for _, ld := range d.Lists {
		if ld.ID > 0 {
			usedID[ld.ID] = true
			if ld.ID > maxID {
				maxID = ld.ID
			}
		}
		if ld.HasAbstractID && ld.AbstractID >= 0 {
			usedAbs[ld.AbstractID] = true
			if ld.AbstractID > maxAbs {
				maxAbs = ld.AbstractID
			}
		}
	}
	remap := make(map[int]int, len(src.Lists))
	absRemap := make(map[int]int)
	for _, ld := range src.Lists {
		cp := docxCloneListDef(ld)
		oldID := cp.ID
		if cp.ID <= 0 || usedID[cp.ID] {
			maxID++
			cp.ID = maxID
		}
		usedID[cp.ID] = true
		if cp.HasAbstractID {
			if newAbs, ok := absRemap[cp.AbstractID]; ok {
				cp.AbstractID = newAbs
			} else {
				if cp.AbstractID < 0 || usedAbs[cp.AbstractID] {
					maxAbs++
					absRemap[cp.AbstractID] = maxAbs
					cp.AbstractID = maxAbs
				} else {
					absRemap[cp.AbstractID] = cp.AbstractID
				}
				usedAbs[cp.AbstractID] = true
			}
		}
		d.Lists = append(d.Lists, cp)
		remap[oldID] = cp.ID
	}
	return remap
}

// ApplyStyleSet 按样式ID将源文档样式合并覆写至当前文档并保留当前文档独有样式，同时在源文档非空时深拷贝替换DocDefaults、LatentStyles与Theme
// 入参: src 提供样式集的源WordDocument
// 返回: error 参数为空错误
func (d *WordDocument) ApplyStyleSet(src *WordDocument) error {
	if d == nil || src == nil {
		return ErrNilArgument
	}
	if d == src {
		return nil
	}
	if d.modifiedStyles == nil {
		d.modifiedStyles = make(map[string]bool, len(src.Styles))
	}
	existingIdx := make(map[string]int, len(d.Styles))
	for i := range d.Styles {
		if key := strings.ToLower(strings.TrimSpace(d.Styles[i].ID)); key != "" {
			existingIdx[key] = i
		}
	}
	for _, st := range src.Styles {
		cloned := docxCloneStyleDef(st)
		key := strings.ToLower(strings.TrimSpace(cloned.ID))
		if key == "" {
			continue
		}
		if idx, ok := existingIdx[key]; ok {
			d.Styles[idx] = cloned
		} else {
			existingIdx[key] = len(d.Styles)
			d.Styles = append(d.Styles, cloned)
		}
		for k := range d.modifiedStyles {
			if strings.EqualFold(strings.TrimSpace(k), cloned.ID) {
				delete(d.modifiedStyles, k)
			}
		}
		d.modifiedStyles[cloned.ID] = true
		for k := range d.deletedStyles {
			if strings.EqualFold(strings.TrimSpace(k), cloned.ID) {
				delete(d.deletedStyles, k)
			}
		}
	}
	if src.DocDefaults != nil {
		dd := &WordDocDefaults{}
		if src.DocDefaults.Paragraph != nil {
			dd.Paragraph = docxCloneParagraph(src.DocDefaults.Paragraph)
		}
		if src.DocDefaults.Run != nil {
			r := docxCloneRun(*src.DocDefaults.Run)
			dd.Run = &r
		}
		d.DocDefaults = dd
	}
	if src.LatentStyles != nil {
		ls := *src.LatentStyles
		ls.RawXML = bytes.Clone(src.LatentStyles.RawXML)
		if len(src.LatentStyles.Exceptions) > 0 {
			ls.Exceptions = make([]WordLatentStyleException, len(src.LatentStyles.Exceptions))
			for i, ex := range src.LatentStyles.Exceptions {
				ec := ex
				ec.Locked = docxCloneBoolPtr(ex.Locked)
				ec.SemiHidden = docxCloneBoolPtr(ex.SemiHidden)
				ec.UnhideWhenUsed = docxCloneBoolPtr(ex.UnhideWhenUsed)
				ec.QuickFormat = docxCloneBoolPtr(ex.QuickFormat)
				if ex.UIPriority != nil {
					v := *ex.UIPriority
					ec.UIPriority = &v
				}
				ls.Exceptions[i] = ec
			}
		}
		d.LatentStyles = &ls
	}
	if src.Theme != nil {
		d.Theme = docxCloneTheme(src.Theme)
		d.origThemeHash = [32]byte{}
	}
	d.origStylesHash = [32]byte{}
	d.origDocDefaultsHash = [32]byte{}
	d.origLatentHash = [32]byte{}
	return nil
}

// AddSVG 向文档末尾追加包含原生SVG与PNG回退图的段落（按MS-ODRAWXML asvg:svgBlip规范同时嵌入）
// 入参: svgData SVG矢量字节切片, widthPt 显示宽度pt（<=0按SVG默认尺寸）, heightPt 显示高度pt（<=0按SVG默认尺寸）
// 返回: *WordParagraph 新追加的图像段落指针, error 参数或SVG解析错误
func (d *WordDocument) AddSVG(svgData []byte, widthPt, heightPt float64) (*WordParagraph, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	im, err := docxBuildSVGImageFromBytes(svgData, widthPt, heightPt)
	if err != nil {
		return nil, err
	}
	sec := docxEnsureDocDefaultSection(d)
	p := &WordParagraph{
		Runs: []WordRun{{Image: im}},
	}
	sec.Blocks = append(sec.Blocks, WordBlock{Kind: "paragraph", Paragraph: p})
	return p, nil
}
