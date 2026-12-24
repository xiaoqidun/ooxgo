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
	"crypto/subtle"
	"encoding/base64"
	"errors"
	"fmt"
	"math"
	"os"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"sync"
	"unicode"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// DOCX默认页面几何、关系类型与域占位标识常量
const (
	docxDefaultPageWidth          = 595.28
	docxDefaultPageHeight         = 841.89
	docxDefaultMarginTop          = 72.0
	docxDefaultMarginBot          = 72.0
	docxDefaultMarginLeft         = 90.0
	docxDefaultMarginRight        = 90.0
	docxDefaultHeaderDist         = 36.0
	docxDefaultFooterDist         = 36.0
	docxDefaultFontSize           = 10.5
	docxMaxParseDepth             = 128
	docxMaxTableGridCols          = 4096
	docxDefaultTabStop            = 36.0
	docxMinCellHeight             = 14.0
	docxDefaultCellPadTB          = 2.0
	docxDefaultCellPadLR          = 5.4
	docxFloatWrapMargin           = 4.0
	docxFieldPageToken            = "{PAGE}"
	docxFieldNumPagesToken        = "{NUMPAGES}"
	docxFieldNumWordsToken        = "{NUMWORDS}"
	docxFieldNumCharsToken        = "{NUMCHARS}"
	docxRelTypeStyles             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
	docxRelTypeNumbering          = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering"
	docxRelTypeSettings           = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings"
	docxRelTypeFontTable          = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable"
	docxRelTypeHeader             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/header"
	docxRelTypeFooter             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer"
	docxRelTypeCommentsExtended   = "http://schemas.microsoft.com/office/2011/relationships/commentsExtended"
	docxRelTypeCommentsExtensible = "http://schemas.microsoft.com/office/2018/08/relationships/commentsExtensible"
	docxRelTypeCommentsIds        = "http://schemas.microsoft.com/office/2016/09/relationships/commentsIds"
	docxRelTypePeople             = "http://schemas.microsoft.com/office/2011/relationships/people"
	docxRelTypeControl            = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/control"
	docxRelTypeGlossary           = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/glossaryDocument"
	docxRelTypeWebSettings        = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/webSettings"
	docxRelTypeAltChunk           = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/aFChunk"
)

// docxInlineText 等常量定义段落折行阶段的内联原子类型枚举
const (
	docxInlineText docxInlineKind = iota
	docxInlineTab
	docxInlinePTab
	docxInlineBreak
	docxInlinePageBreak
	docxInlineColBreak
	docxInlineImage
	docxInlineShape
	docxInlineMath
	docxInlineRuby
	docxInlineChart
	docxInlineSmartArt
	docxInlineVML
	docxInlineEQ
)

// WordprocessingML标准高亮色表、主题色名映射、符号项目符号映射、共享只读空Run与英文断字词缀表
var (
	docxEmptyRun        WordRun
	docxHighlightColors = map[string][3]uint8{
		"yellow":      {255, 255, 0},
		"green":       {0, 255, 0},
		"cyan":        {0, 255, 255},
		"magenta":     {255, 0, 255},
		"blue":        {0, 0, 255},
		"red":         {255, 0, 0},
		"darkblue":    {0, 0, 128},
		"darkcyan":    {0, 128, 128},
		"darkgreen":   {0, 128, 0},
		"darkmagenta": {128, 0, 128},
		"darkred":     {128, 0, 0},
		"darkyellow":  {128, 128, 0},
		"darkgray":    {128, 128, 128},
		"lightgray":   {192, 192, 192},
		"black":       {0, 0, 0},
		"white":       {255, 255, 255},
	}
	docxThemeColorMap = map[string]string{
		"dark1":             "dk1",
		"light1":            "lt1",
		"dark2":             "dk2",
		"light2":            "lt2",
		"text1":             "dk1",
		"background1":       "lt1",
		"text2":             "dk2",
		"background2":       "lt2",
		"accent1":           "accent1",
		"accent2":           "accent2",
		"accent3":           "accent3",
		"accent4":           "accent4",
		"accent5":           "accent5",
		"accent6":           "accent6",
		"hyperlink":         "hlink",
		"followedhyperlink": "folHlink",
	}
	docxSymbolBullets = map[rune]string{
		'\uF0B7': "•",
		'\uF0A7': "▪",
		'\uF0D8': "❖",
		'\uF0FC': "✓",
		'\uF076': "❖",
		'\uF0A8': "▪",
		'\uF075': "◆",
		'\uF0B0': "◦",
	}
	docxHyphenPrefixes = [...]string{"inter", "trans", "under", "super", "over", "auto", "anti", "pre", "pro", "con", "com", "dis", "mis", "sub", "un", "re", "in", "im", "en", "ex"}
	docxHyphenSuffixes = [...]string{"tion", "sion", "ment", "ness", "able", "ible", "less", "ing", "ful", "ize", "ise", "ity", "ous", "ive", "ist", "ism", "ary", "ory"}
)

// WordNoteProperties 表示脚注或尾注的放置位置、编号格式、起始编号与重启策略
type WordNoteProperties struct {
	Position     string
	NumberFormat string
	Start        int
	Restart      string
}

// WordTableLook 表示表格条件样式生效掩码开关配置
type WordTableLook struct {
	FirstRow bool
	LastRow  bool
	FirstCol bool
	LastCol  bool
	NoHBand  bool
	NoVBand  bool
}

// WordDocDefaults 表示word/styles.xml中的全局默认段落与字符属性定义
type WordDocDefaults struct {
	Paragraph *WordParagraph
	Run       *WordRun
}

// WordLineNumbering 表示节级<w:lnNumType>行号间隔、起始号、距正文距离与重启策略配置
type WordLineNumbering struct {
	CountBy  int
	Start    int
	Distance float64
	Restart  string
}

// WordFrame 表示段落<w:framePr>常规图文框的尺寸、定位、参考锚点与文字环绕配置
type WordFrame struct {
	Width      float64
	Height     float64
	HeightRule string
	X          float64
	Y          float64
	HasX       bool
	HasY       bool
	AlignX     string
	AlignY     string
	HAnchor    string
	VAnchor    string
	HSpace     float64
	VSpace     float64
	Wrap       string
	LockAnchor bool
}

// WordDocument 表示WordprocessingML结构化文档模型
type WordDocument struct {
	Properties              DocProperties
	Theme                   *Theme
	DocVars                 map[string]string
	MailMerge               *WordMailMerge
	MathProperties          *WordMathProperties
	LatentStyles            *WordLatentStyles
	CustomXML               []CustomXMLPart
	GlossaryXML             []byte
	WebSettingsXML          []byte
	Sections                []*WordSection
	DefaultTabStop          float64
	MirrorMargins           bool
	PageBackground          *ScenePaint
	DisplayBackgroundShape  *bool
	Footnotes               []WordNote
	Endnotes                []WordNote
	FootnoteSeparator       []WordBlock
	FootnoteContSeparator   []WordBlock
	FootnoteContNotice      []WordBlock
	EndnoteSeparator        []WordBlock
	EndnoteContSeparator    []WordBlock
	EndnoteContNotice       []WordBlock
	FootnoteProperties      *WordNoteProperties
	EndnoteProperties       *WordNoteProperties
	Comments                []WordComment
	Bookmarks               []WordBookmark
	Lists                   []WordListDef
	Styles                  []WordStyleDef
	DocDefaults             *WordDocDefaults
	SDTs                    []*WordSDT
	EmbeddedFonts           []WordEmbeddedFont
	Protection              *WordProtection
	TrackRevisions          bool
	UpdateFieldsOnOpen      bool
	RevisionMode            string
	ShowComments            bool
	EditTime                int
	LastPrinted             string
	ThemeFontLang           string
	ThemeFontLangEastAsia   string
	ThemeFontLangBidi       string
	AutoHyphenation         bool
	HyphenationZone         float64
	ConsecutiveHyphenLimit  int
	DoNotHyphenateCaps      bool
	CharacterSpacingControl string
	NoLineBreaksBefore      string
	NoLineBreaksAfter       string
	compatibilityMode       int
	dontUseHTMLAutoSpacing  bool
	doNotExpandShiftReturn  bool
	tocAutoResolved         bool
	bookmarkTexts           map[string]string
	modifiedStyles          map[string]bool
	origStylesHash          [32]byte
	origDocDefaultsHash     [32]byte
	origListsHash           [32]byte
	origThemeHash           [32]byte
	hasOrigSnapshot         bool
	origNumberingXML        []byte
	srcPkg                  *opcPackage
	srcMainPart             string
}

// WordSDTDataBinding 表示内容控件<w:dataBinding>与customXml部件的XPath数据绑定定义
type WordSDTDataBinding struct {
	XPath          string
	PrefixMappings string
	StoreItemID    string
}

// WordFormField 表示传统表单域<w:ffData>模型（支持FORMTEXT/FORMCHECKBOX/FORMDROPDOWN）
type WordFormField struct {
	Name           string
	Type           string
	DefaultText    string
	TextValue      string
	Checked        bool
	DefaultChecked bool
	SelectedIndex  int
	ListEntries    []string
	Enabled        *bool
	CalcOnExit     bool
	StatusText     string
	HelpText       string
	MaxLength      int
}

// WordMailMerge 表示word/settings.xml中<w:mailMerge>标准邮件合并配置
type WordMailMerge struct {
	MainDocumentType string
	LinkToQuery      bool
	DataType         string
	ConnectString    string
	Query            string
	DataSource       string
	HeaderSource     string
	AddressFieldName string
	MailSubject      string
	ActiveRecord     int
	ViewMergedData   bool
}

// WordLatentStyleException 表示word/styles.xml中<w:lsdException>潜在样式例外条目
type WordLatentStyleException struct {
	Name           string
	Locked         *bool
	UIPriority     *int
	SemiHidden     *bool
	UnhideWhenUsed *bool
	QFormat        *bool
}

// WordLatentStyles 表示word/styles.xml中<w:latentStyles>潜在样式全局默认与例外表
type WordLatentStyles struct {
	DefLockedState    bool
	DefUIPriority     int
	DefSemiHidden     bool
	DefUnhideWhenUsed bool
	DefQFormat        bool
	Count             int
	Exceptions        []WordLatentStyleException
	RawXML            []byte
}

// WordTableStyleCond 表示表格样式内<w:tblStylePr>单条条件格式覆盖定义
type WordTableStyleCond struct {
	Type      string
	Paragraph *WordParagraph
	Run       *WordRun
	Table     *WordTable
	Row       *WordTableRow
	Cell      *WordTableCell
}

// WordListLevelOverride 表示编号实例<w:lvlOverride>对单级起始值或级定义的覆盖项
type WordListLevelOverride struct {
	Level         int
	StartOverride *int
	LevelDef      *WordListLevel
}

// WordWatermarkOptions 表示文字水印（含水平或斜向）与图片水印的统一配置项
type WordWatermarkOptions struct {
	Text       string
	Color      gfxgo.Color
	FontSize   float64
	FontFamily string
	Horizontal bool
	Opacity    float64
	Image      *WordImage
	Washout    bool
	Scale      float64
}

// WordEmbeddedFont 表示DOCX内嵌TTF/OTF或ODTTF混淆字体资源
type WordEmbeddedFont struct {
	Family string
	Style  string
	Data   []byte
	GUID   string
	Subset bool
}

// WordSDTListItem 表示下拉列表或组合框内容控件的候选项条目
type WordSDTListItem struct {
	DisplayText string
	Value       string
}

// WordSDT 表示Word结构化文档标签内容控件DOM模型
type WordSDT struct {
	ID                     string
	Tag                    string
	Alias                  string
	Type                   string
	Checked                bool
	CheckedGlyph           string
	CheckedFont            string
	UncheckedGlyph         string
	UncheckedFont          string
	DateFormat             string
	DateLocale             string
	DateCalendar           string
	FullDate               string
	Lock                   string
	Placeholder            string
	ShowingPlaceholder     bool
	Appearance             string
	DataBinding            *WordSDTDataBinding
	RepeatingSectionTitle  string
	DoNotAllowInsertDelete bool
	OuterSDT               *WordSDT
	ListItems              []WordSDTListItem
	Blocks                 []WordBlock
	Runs                   []WordRun
	isTOC                  bool
	tocTitle               string
	tocMaxLvl              int
	tocInstr               string
}

// WordTextMatch 表示文档跨Run文本搜索命中的位置与段落引用，SectionIndex与BlockIndex为0基索引（脚注/尾注/批注场景下SectionIndex为-1），Start与End为段落纯文本0基字节偏移区间
type WordTextMatch struct {
	SectionIndex int            `json:"sectionIndex"`
	BlockIndex   int            `json:"blockIndex"`
	Location     string         `json:"location"`
	Text         string         `json:"text"`
	Start        int            `json:"start"`
	End          int            `json:"end"`
	Paragraph    *WordParagraph `json:"-"`
}

// WordProtection 表示word/settings.xml文档编辑保护与写保护配置，Edit合法值为"readOnly"/"comments"/"trackedChanges"/"forms"
type WordProtection struct {
	Edit                    string
	Enforcement             bool
	Password                []byte
	Hash                    ProtectionHash
	WriteProtect            bool
	WriteProtectRecommended bool
	WritePassword           []byte
	WriteHash               ProtectionHash
}

// WordStyleDef 表示可读写与定制的Word样式定义
type WordStyleDef struct {
	ID             string
	Type           string
	Name           string
	BasedOn        string
	Next           string
	Link           string
	IsDefault      bool
	UIPriority     int
	HasUIPriority  bool
	SemiHidden     bool
	UnhideWhenUsed bool
	QFormat        bool
	HasQFormat     bool
	Locked         bool
	Paragraph      *WordParagraph
	Run            *WordRun
	Table          *WordTable
	Row            *WordTableRow
	Cell           *WordTableCell
	TableConds     []WordTableStyleCond
}

// WordRevision 表示Word修订痕迹（插入、删除、移动、单元格修订、网格变更或格式结构修订）元数据与变更前旧属性快照
type WordRevision struct {
	Type          string
	ID            int
	Author        string
	Date          string
	VMerge        string
	VMergeOrig    string
	PrevGridCols  []float64
	PrevRun       *WordRun
	PrevParagraph *WordParagraph
	PrevSection   *WordSection
	PrevTable     *WordTable
	PrevRow       *WordTableRow
	PrevCell      *WordTableCell
}

// WordMoveRange 表示修订移动范围标记<w:moveFromRangeStart/End>与<w:moveToRangeStart/End>
type WordMoveRange struct {
	Type   string
	ID     int
	Name   string
	Author string
	Date   string
	End    bool
}

// WordPermRange 表示区域编辑权限标记<w:permStart>与<w:permEnd>
type WordPermRange struct {
	ID       int
	EdGrp    string
	Ed       string
	ColFirst int
	ColLast  int
	End      bool
}

// WordSignatureLine 表示数字签名行<o:signatureline>或<w:signatureLine>元数据模型
type WordSignatureLine struct {
	ID                   string
	SuggestedSigner      string
	SuggestedSigner2     string
	SuggestedSignerEmail string
	SigningInstructions  string
	ShowSignDate         bool
	AllowComments        bool
	ProvID               string
}

// WordAltChunk 表示<w:altChunk>外部嵌入块（支持OPC无损透传及内嵌DOCX/HTML/纯文本自动展开读取）
type WordAltChunk struct {
	RelID       string
	PartPath    string
	ContentType string
	Data        []byte
	Blocks      []WordBlock
}

// WordSection 表示DOCX单个节的页面几何、分栏、页码、边框、页眉页脚与正文块流
type WordSection struct {
	PageWidth           float64
	PageHeight          float64
	Landscape           bool
	PaperCode           int
	MarginTop           float64
	MarginBottom        float64
	MarginLeft          float64
	MarginRight         float64
	HeaderDist          float64
	FooterDist          float64
	DifferentFirst      bool
	DifferentOddEven    bool
	LinkToPrevious      *bool
	Header              *WordHeaderFooter
	Footer              *WordHeaderFooter
	FirstHeader         *WordHeaderFooter
	FirstFooter         *WordHeaderFooter
	EvenHeader          *WordHeaderFooter
	EvenFooter          *WordHeaderFooter
	Blocks              []WordBlock
	SectionType         string
	Gutter              float64
	GutterTop           bool
	RTLGutter           bool
	FormProt            bool
	Columns             *WordColumns
	PageNumStart        int
	HasPageNumStart     bool
	PageNumFormat       string
	PageNumChapStyle    int
	PageNumChapSep      string
	PageBorders         *WordPageBorders
	DocGrid             *WordDocGrid
	TextDirection       string
	VerticalAlign       string
	RTL                 bool
	Background          *gfxgo.Color
	FootnoteProperties  *WordNoteProperties
	EndnoteProperties   *WordNoteProperties
	NoEndnote           bool
	LineNumbers         *WordLineNumbering
	Revision            *WordRevision
	headerUnlinked      bool
	footerUnlinked      bool
	firstHeaderUnlinked bool
	firstFooterUnlinked bool
	evenHeaderUnlinked  bool
	evenFooterUnlinked  bool
}

// WordHeaderFooter 表示页眉或页脚内的块级内容列表
type WordHeaderFooter struct {
	Blocks []WordBlock
}

// WordBlock 表示正文或单元格内的段落、表格、内容控件或altChunk嵌入块
type WordBlock struct {
	Kind      string
	Paragraph *WordParagraph
	Table     *WordTable
	SDT       *WordSDT
	AltChunk  *WordAltChunk
}

// WordTabStop 表示段落自定义制表位的位置、对齐方式与前导符
type WordTabStop struct {
	Pos    float64
	Align  string
	Leader string
}

// WordPosTab 表示<w:ptab>绝对定位制表符的对齐目标与前导符
type WordPosTab struct {
	Align      string
	RelativeTo string
	Leader     string
}

// WordColumn 表示不等宽分栏中的单栏宽度与栏间距
type WordColumn struct {
	Width float64
	Space float64
}

// WordColumns 表示节级多栏排版配置
type WordColumns struct {
	Count      int
	Space      float64
	EqualWidth bool
	Sep        bool
	Cols       []WordColumn
}

// WordDropCap 表示段落首字下沉配置
type WordDropCap struct {
	Type   string
	Lines  int
	HSpace float64
}

// WordPageBorders 表示节级页面四周边框配置（含艺术型装饰边框）
type WordPageBorders struct {
	OffsetFrom string
	ZOrder     string
	Display    string
	Borders    [4]*SceneStroke
	Space      [4]float64
	Styles     [4]string
	Art        [4]string
	ArtSize    [4]float64
	Shadow     [4]bool
}

// WordDocGrid 表示文档网格行距与字距参数
type WordDocGrid struct {
	Type      string
	LinePitch float64
	CharSpace float64
}

// WordRuby 表示东亚拼音注音结构（正文基准与上方注音）
type WordRuby struct {
	Base     []WordRun
	RT       []WordRun
	Align    string
	FontSize float64
	BaseSize float64
	Raise    float64
	baseRaw  []docxRawChild
	rtRaw    []docxRawChild
}

// WordMath 表示OMML行内或块级数学公式对象
type WordMath struct {
	// RawXML 保存原始OMML数学公式XML字节以供原样透传与高级原始XML扩展
	RawXML    []byte
	PlainText string
	Display   bool
	Align     string
	node      *ommlNode
}

// WordAnchor 表示DrawingML的wp:anchor完整参照定位、独立相对尺寸基准、百分比偏移、环绕与Z-order属性
type WordAnchor struct {
	RelFromH       string
	RelFromV       string
	SizeRelFromH   string
	SizeRelFromV   string
	AlignH         string
	AlignV         string
	PosX           float64
	PosY           float64
	HasPosX        bool
	HasPosY        bool
	PctPosH        float64
	HasPctPosH     bool
	PctPosV        float64
	HasPctPosV     bool
	PctWidth       float64
	PctHeight      float64
	DistTop        float64
	DistBottom     float64
	DistLeft       float64
	DistRight      float64
	WrapText       string
	WrapPolygon    []gfxgo.Point
	RelativeHeight int
	BehindDoc      bool
	LayoutInCell   bool
	AllowOverlap   bool
	SimplePos      bool
	EffectExtent   [4]float64
	Hidden         bool
	Locked         bool
	LinkURI        string
}

// WordChart 表示DOCX内嵌DrawingML图表或ChartEx扩展图表引用
type WordChart struct {
	PartPath  string
	Chart     *Chart
	Width     float64
	Height    float64
	Inline    bool
	X         float64
	Y         float64
	BehindDoc bool
	Wrap      string
	Alt       string
	Anchor    *WordAnchor
	pkg       *opcPackage
	theme     *themeData
}

// WordSmartArt 表示DOCX内嵌SmartArt图示引用与自包含部件包
type WordSmartArt struct {
	Width         float64
	Height        float64
	Inline        bool
	X             float64
	Y             float64
	BehindDoc     bool
	Wrap          string
	Alt           string
	Anchor        *WordAnchor
	Parts         *SmartArtParts
	sourcePart    string
	dataRID       string
	layoutRID     string
	quickStyleRID string
	colorRID      string
	drawingRID    string
	pkg           *opcPackage
	theme         *themeData
}

// WordVML 表示<w:pict>VML矢量/图片/水印/文本框或<w:object>OLE嵌入对象
type WordVML struct {
	PartPath string
	// RawXML 保存原始VML或OLE对象XML字节以供原样透传与高级原始XML扩展
	RawXML        []byte
	Inline        bool
	Width         float64
	Height        float64
	BehindDoc     bool
	IsOLE         bool
	OLEProgID     string
	SignatureLine *WordSignatureLine
	shapes        []vmlShape
	pkg           *opcPackage
	textBoxes     map[string][]WordBlock
	textBoxOrder  []string
	textBoxOrig   map[string]string
}

// WordControl 表示WordprocessingML内嵌ActiveX控件<w:control>及其关联OPC部件透传模型
type WordControl struct {
	Name        string
	ShapeID     string
	RelID       string
	RelType     string
	PartPath    string
	ContentType string
	RawXML      []byte
	Data        []byte
	BinPath     string
	BinData     []byte
	Rels        []OPCRelationship
	ExtraParts  []OPCPart
}

// WordNote 表示脚注或尾注条目内容
type WordNote struct {
	ID     int
	Type   string
	Blocks []WordBlock
}

// WordComment 表示word/comments.xml批注条目及Office365现代线程批注元数据
type WordComment struct {
	ID           int
	Author       string
	Initials     string
	Date         string
	ParaID       string
	ParentParaID string
	Done         bool
	DurableID    string
	DateUTC      string
	AuthorID     string
	UserID       string
	Blocks       []WordBlock
}

// WordBookmark 表示文档书签名称与排版后解析出的页面位置
type WordBookmark struct {
	ID   string
	Name string
	Page int
	Top  float64
}

// WordTableFloat 表示<w:tblpPr>浮动表格定位、环绕边距与防重叠配置
type WordTableFloat struct {
	HorzAnchor        string
	VertAnchor        string
	X                 float64
	Y                 float64
	HasX              bool
	HasY              bool
	AlignH            string
	AlignV            string
	LeftFromText      float64
	RightFromText     float64
	TopFromText       float64
	BottomFromText    float64
	HasLeftFromText   bool
	HasRightFromText  bool
	HasTopFromText    bool
	HasBottomFromText bool
	Overlap           string
}

// WordListLevel 表示可写出的多级自动编号单级定义
type WordListLevel struct {
	Level        int
	Start        int
	Format       string
	Text         string
	Suffix       string
	IndentLeft   float64
	FirstLine    float64
	FontFamily   string
	IsLegal      bool
	Align        string
	RestartLevel *int
	PStyle       string
	PicBullet    *WordImage
	PicBulletID  int
	Run          *WordRun
	TabStops     []WordTabStop
}

// WordListDef 表示可写出的多级自动编号列表定义
type WordListDef struct {
	ID            int
	AbstractID    int
	HasAbstractID bool
	MultiLevel    bool
	NumStyleLink  string
	StyleLink     string
	Levels        []WordListLevel
	Overrides     []WordListLevelOverride
}

// WordParagraph 表示解析与继承完成后的段落结构及样式属性
type WordParagraph struct {
	StyleID                   string
	OutlineLevel              int
	ExplicitOutlineLevel      bool
	Align                     string
	TextAlign                 string
	SpaceBefore               float64
	SpaceAfter                float64
	SpaceBeforeLines          float64
	SpaceAfterLines           float64
	BeforeAutoSpacing         *bool
	AfterAutoSpacing          *bool
	LineSpacing               float64
	LineRule                  string
	IndentLeft                float64
	IndentRight               float64
	FirstLine                 float64
	LeftChars                 float64
	RightChars                float64
	FirstLineChars            float64
	HangingChars              float64
	MirrorIndents             bool
	AdjustRightIndent         *bool
	Collapsed                 bool
	KeepNext                  bool
	KeepLines                 bool
	PageBreakBefore           bool
	SuppressLineNumbers       bool
	SuppressAutoHyphens       bool
	TextBoxTightWrap          string
	ListLabel                 string
	Shading                   *gfxgo.Color
	ShadingPaint              *ScenePaint
	Borders                   [4]*SceneStroke
	Runs                      []WordRun
	ExplicitSpaceBefore       bool
	ExplicitSpaceAfter        bool
	ExplicitAlign             bool
	ExplicitIndentLeft        bool
	ExplicitIndentRight       bool
	ExplicitFirstLine         bool
	ExplicitContextualSpacing bool
	ExplicitBorders           [4]bool
	BorderStyles              [4]string
	BorderSpace               [4]float64
	BorderShadow              [4]bool
	BorderBetween             *SceneStroke
	BorderBetweenStyle        string
	BorderBetweenSpace        float64
	BorderBar                 *SceneStroke
	BorderBarStyle            string
	BorderBarSpace            float64
	ContextualSpacing         bool
	WidowControl              *bool
	SnapToGrid                *bool
	RTL                       bool
	TabStops                  []WordTabStop
	DropCap                   *WordDropCap
	Frame                     *WordFrame
	ListID                    int
	ListLevel                 int
	ListSuffix                string
	ListAlign                 string
	ListLabelRun              *WordRun
	ListBulletImage           *WordImage
	MarkRun                   *WordRun
	Bookmarks                 []string
	CommentIDs                []int
	PermRanges                []WordPermRange
	DivID                     int
	Kinsoku                   *bool
	WordWrap                  *bool
	AutoSpaceDE               *bool
	AutoSpaceDN               *bool
	HangingPunct              *bool
	TopLinePunct              *bool
	MathPara                  *WordMath
	Revision                  *WordRevision
	sectCarrierEmpty          bool
}

// WordRun 表示段落内的单个文本片段、控制符、内嵌图片、形状、公式、拼音、图表、SmartArt、表单域或VML（其中Kern单位为pt，表示启用字偶距的最小字号阈值）
type WordRun struct {
	StyleID                  string
	Text                     string
	FontFamily               string
	FontSize                 float64
	Bold                     bool
	Italic                   bool
	Underline                bool
	Strikeout                bool
	Superscript              bool
	Subscript                bool
	Color                    gfxgo.Color
	ColorAuto                bool
	ThemeColor               string
	ThemeTint                string
	ThemeShade               string
	Highlight                *gfxgo.Color
	LinkURI                  string
	Tab                      bool
	Break                    bool
	PageBreak                bool
	Image                    *WordImage
	Shape                    *WordShape
	FontAscii                string
	FontHAnsi                string
	FontEastAsia             string
	FontCS                   string
	FontAsciiTheme           string
	FontHAnsiTheme           string
	FontEastAsiaTheme        string
	FontCSTheme              string
	Lang                     string
	Shading                  *gfxgo.Color
	ShadingPaint             *ScenePaint
	UnderlineStyle           string
	UnderlineColor           *gfxgo.Color
	DoubleStrike             bool
	EmphasisMark             string
	CharSpacing              float64
	CharScaleX               float64
	Position                 float64
	Kern                     float64
	SnapToGrid               *bool
	OpenType                 *OpenTypeFeatures
	FitText                  float64
	FitTextID                int
	Caps                     bool
	SmallCaps                bool
	Hidden                   bool
	WebHidden                bool
	Shadow                   bool
	Outline                  bool
	Emboss                   bool
	Imprint                  bool
	EastAsianVert            bool
	EastAsianVertCompress    bool
	EastAsianCombine         bool
	EastAsianCombineBrackets string
	EastAsianLayoutID        int
	ExplicitBold             bool
	ExplicitItalic           bool
	ExplicitStrikeout        bool
	ExplicitDoubleStrike     bool
	ExplicitCaps             bool
	ExplicitSmallCaps        bool
	ExplicitHidden           bool
	ExplicitWebHidden        bool
	ExplicitEmboss           bool
	ExplicitImprint          bool
	ExplicitUnderline        bool
	Border                   *SceneStroke
	Fill                     *ScenePaint
	Stroke                   *SceneStroke
	Effects                  *SceneEffects
	RTL                      bool
	ColumnBreak              bool
	BreakClear               string
	PTab                     *WordPosTab
	Ruby                     *WordRuby
	Math                     *WordMath
	Chart                    *WordChart
	SmartArt                 *WordSmartArt
	VML                      *WordVML
	Control                  *WordControl
	SignatureLine            *WordSignatureLine
	SDT                      *WordSDT
	FormField                *WordFormField
	FootnoteID               int
	EndnoteID                int
	NoteCustomMark           string
	NoteCustomMarkFollows    bool
	IsFootnoteRef            bool
	IsEndnoteRef             bool
	FieldInstr               string
	FieldFormat              string
	DeletedFieldInstr        bool
	AdvanceX                 float64
	AdvanceY                 float64
	MoveRanges               []WordMoveRange
	PermRanges               []WordPermRange
	IfTrueRuns               []WordRun
	IfFalseRuns              []WordRun
	BookmarkNames            []string
	CommentIDs               []int
	Revision                 *WordRevision
	FormatRevision           *WordRevision
	hasExplicitColor         bool
	fromParsedStyle          bool
	directFontSize           bool
	directColor              bool
	directFontAscii          bool
	directFontHAnsi          bool
	directFontEA             bool
	directFontCS             bool
	parsedFontSize           float64
	parsedColor              gfxgo.Color
	parsedFontFamily         string
	tocFieldRole             string
	fieldResultLen           int
}

// WordImage 表示行内或浮动环绕图像对象
type WordImage struct {
	Data         []byte
	Format       string
	Width        float64
	Height       float64
	Inline       bool
	X            float64
	Y            float64
	Wrap         string
	BehindDoc    bool
	Alt          string
	Crop         gfxgo.Rect
	SVGData      []byte
	Rotation     float64
	FlipH        bool
	FlipV        bool
	PresetGeom   string
	AdjustValues map[string]float64
	Stroke       *SceneStroke
	ImageEffects *SceneImageEffects
	Effects      *SceneEffects
	Anchor       *WordAnchor
}

// WordShape 表示行内或浮动DrawingML矢量形状、连接线、组合、画布与文本框
type WordShape struct {
	PresetGeom         string
	Width              float64
	Height             float64
	Inline             bool
	X                  float64
	Y                  float64
	Rotation           float64
	Fill               *ScenePaint
	Stroke             *SceneStroke
	Paragraphs         []WordParagraph
	FlipH              bool
	FlipV              bool
	BehindDoc          bool
	Wrap               string
	Anchor             *WordAnchor
	AdjustValues       map[string]float64
	Effects            *SceneEffects
	Blocks             []WordBlock
	TextPadding        [4]float64
	HasTextPadding     [4]bool
	TextVAlign         string
	TextVert           string
	TextWrap           string
	TextAutoFit        string
	TextFontScale      float64
	TextLnSpcReduction float64
	Children           []*WordShape
	ChildImages        []*WordImage
	ChildCharts        []*WordChart
	ChildSmartArts     []*WordSmartArt
	IsGroup            bool
	IsCanvas           bool
	IsConnector        bool
	BlipData           []byte
	BlipFormat         string
	ImageEffects       *SceneImageEffects
	BlipCrop           gfxgo.Rect
	CustomPath         *gfxgo.Path
	CustomTextRect     *gfxgo.Rect
	Scene3D            *Drawing3DScene
	Shape3D            *Drawing3DShape
	TextWarp           string
	TextWarpAdjusts    map[string]float64
	TxbxID             int
	TxbxSeq            int
	IsLinkedTxbx       bool
	rawProps           *dmlShapeProps
	groupXfrm          *dmlTransform
	pkg                *opcPackage
	theme              *themeData
	part               string
}

// WordTable 表示WordprocessingML表格网格、布局、边距、边框与浮动定位定义
type WordTable struct {
	ColWidths         []float64
	Align             string
	Indent            float64
	Rows              []WordTableRow
	Borders           [6]*SceneStroke
	Width             float64
	WidthType         string
	LayoutFixed       bool
	HasLayout         bool
	CellSpacing       float64
	DefaultPadding    [4]float64
	HasDefaultPadding [4]bool
	Floating          *WordTableFloat
	ExplicitBorders   [6]bool
	BorderStyles      [6]string
	Shading           *gfxgo.Color
	ShadingPaint      *ScenePaint
	StyleID           string
	Caption           string
	Description       string
	RTL               bool
	Look              *WordTableLook
	Revision          *WordRevision
	GridRevision      *WordRevision
}

// WordTableRow 表示表格单行高度约束、跨页行为、条件样式掩码、行级内容控件与单元格序列
type WordTableRow struct {
	Height      float64
	ExactHeight bool
	CantSplit   bool
	IsHeader    bool
	Cells       []WordTableCell
	GridBefore  int
	GridAfter   int
	WidthBefore float64
	WidthAfter  float64
	CnfStyle    uint16
	HasCnfStyle bool
	SDT         *WordSDT
	Revision    *WordRevision
}

// WordTableCell 表示表格单元格的合并跨度、对齐、底色、边框、斜线（DiagTLBR对应左上至右下，DiagBLTR对应左下至右上）、竖排、内边距、内容控件与块内容
type WordTableCell struct {
	Width           float64
	WidthType       string
	ColSpan         int
	RowSpan         int
	VMergeContinue  bool
	VAlign          string
	Shading         *gfxgo.Color
	ShadingPaint    *ScenePaint
	Borders         [4]*SceneStroke
	Padding         [4]float64
	Blocks          []WordBlock
	WidthPct        float64
	HasPadding      [4]bool
	ExplicitBorders [4]bool
	BorderStyles    [4]string
	DiagTLBR        *SceneStroke
	DiagBLTR        *SceneStroke
	DiagTLBRStyle   string
	DiagBLTRStyle   string
	TextDirection   string
	NoWrap          bool
	FitText         bool
	HideMark        bool
	CnfStyle        uint16
	HasCnfStyle     bool
	SDT             *WordSDT
	Revision        *WordRevision
	CellRevision    *WordRevision
	borderSpecs     [4]docxBorderSpec
}

// docxEmbeddedFont 保存fontTable中解析出的文档内嵌字体及其ODTTF混淆密钥
type docxEmbeddedFont struct {
	family string
	style  string
	data   []byte
	guid   string
}

// docxBorderSpec 表示XML边框解析后的显式可见或隐藏规格与冲突仲裁参数
type docxBorderSpec struct {
	set         bool
	none        bool
	isNil       bool
	fromCell    bool
	fromInsideH bool
	shadow      bool
	style       string
	art         string
	artSize     float64
	space       float64
	rawSz       float64
	stroke      *SceneStroke
}

// docxRPr 表示带显式标记的Word字符样式属性集合
type docxRPr struct {
	styleID           string
	hasFontAscii      bool
	fontAscii         string
	hasFontHAnsi      bool
	fontHAnsi         string
	hasFontEA         bool
	fontEA            string
	hasFontCS         bool
	fontCS            string
	hasAsciiTheme     bool
	asciiTheme        string
	hasHAnsiTheme     bool
	hAnsiTheme        string
	hasEATheme        bool
	eaTheme           string
	hasCSTheme        bool
	csTheme           string
	hint              string
	langVal           string
	langEA            string
	langBidi          string
	hasSize           bool
	sizePt            float64
	hasBold           bool
	bold              bool
	hasItalic         bool
	italic            bool
	hasUnderline      bool
	underline         bool
	underlineStyle    string
	hasUnderColor     bool
	underlineColor    *gfxgo.Color
	hasStrike         bool
	strike            bool
	hasDoubleStrike   bool
	doubleStrike      bool
	hasEm             bool
	emphasisMark      string
	hasCharSpacing    bool
	charSpacing       float64
	hasCharScaleX     bool
	charScaleX        float64
	hasPosition       bool
	position          float64
	hasCaps           bool
	caps              bool
	hasSmallCaps      bool
	smallCaps         bool
	hasHidden         bool
	hidden            bool
	hasWebHidden      bool
	webHidden         bool
	hasShadow         bool
	shadow            bool
	hasOutline        bool
	outline           bool
	hasEmboss         bool
	emboss            bool
	hasImprint        bool
	imprint           bool
	hasKern           bool
	kern              float64
	hasSnapToGrid     bool
	snapToGrid        bool
	hasFitText        bool
	fitText           float64
	fitTextID         int
	hasLigatures      bool
	ligatures         string
	hasNumForm        bool
	numForm           string
	hasNumSpacing     bool
	numSpacing        string
	hasStylisticSets  bool
	stylisticSetMask  uint32
	hasContextualAlts bool
	contextualAlts    bool
	hasEALayout       bool
	eaVert            bool
	eaVertCompress    bool
	eaCombine         bool
	eaCombineBrackets string
	eaLayoutID        int
	hasBorder         bool
	border            docxBorderSpec
	hasVertAlign      bool
	vertAlign         string
	hasColor          bool
	colorAuto         bool
	color             gfxgo.Color
	themeColor        string
	themeTint         string
	themeShade        string
	hasHighlight      bool
	highlight         *gfxgo.Color
	hasShading        bool
	shading           *gfxgo.Color
	shadingPaint      *ScenePaint
	hasRTL            bool
	rtl               bool
	hasTextFill       bool
	textFill          *ScenePaint
	hasTextStroke     bool
	textStroke        *SceneStroke
	hasTextEffects    bool
	textEffects       *SceneEffects
	rPrChange         *WordRevision
	markRev           *WordRevision
}

// docxPPr 表示带显式标记的Word段落样式属性集合
type docxPPr struct {
	styleID              string
	hasOutlineLvl        bool
	outlineLvl           int
	hasAlign             bool
	align                string
	hasTextAlign         bool
	textAlign            string
	hasSpaceBefore       bool
	spaceBefore          float64
	hasSpaceBeforeLines  bool
	spaceBeforeLines     float64
	hasSpaceAfter        bool
	spaceAfter           float64
	hasSpaceAfterLines   bool
	spaceAfterLines      float64
	hasBeforeAutoSpacing bool
	beforeAutoSpacing    bool
	hasAfterAutoSpacing  bool
	afterAutoSpacing     bool
	hasLine              bool
	lineSpacing          float64
	lineRule             string
	hasIndentLeft        bool
	indentLeft           float64
	hasIndentLeftChars   bool
	indentLeftChars      float64
	hasIndentStart       bool
	indentStart          float64
	hasIndentStartChars  bool
	indentStartChars     float64
	hasIndentRight       bool
	indentRight          float64
	hasIndentRightChars  bool
	indentRightChars     float64
	hasIndentEnd         bool
	indentEnd            float64
	hasIndentEndChars    bool
	indentEndChars       float64
	hasFirstLine         bool
	firstLine            float64
	hasFirstLineChars    bool
	firstLineChars       float64
	hasHangingChars      bool
	hangingChars         float64
	hasMirrorIndents     bool
	mirrorIndents        bool
	hasAdjustRightIndent bool
	adjustRightIndent    bool
	hasCollapsed         bool
	collapsed            bool
	hasKeepNext          bool
	keepNext             bool
	hasKeepLines         bool
	keepLines            bool
	hasPageBreakBefore   bool
	pageBreakBefore      bool
	hasSuppressLineNums  bool
	suppressLineNums     bool
	hasSuppressAutoHyph  bool
	suppressAutoHyph     bool
	hasTextBoxTightWrap  bool
	textBoxTightWrap     string
	hasDivID             bool
	divID                int
	hasContextualSpacing bool
	contextualSpacing    bool
	hasWidowControl      bool
	widowControl         bool
	hasSnapToGrid        bool
	snapToGrid           bool
	hasBidi              bool
	bidi                 bool
	hasKinsoku           bool
	kinsoku              bool
	hasWordWrap          bool
	wordWrap             bool
	hasAutoSpaceDE       bool
	autoSpaceDE          bool
	hasAutoSpaceDN       bool
	autoSpaceDN          bool
	hasOverflowPunct     bool
	overflowPunct        bool
	hasTopLinePunct      bool
	topLinePunct         bool
	tabs                 []WordTabStop
	dropCap              *WordDropCap
	frame                *WordFrame
	hasNum               bool
	numID                int
	hasIlvl              bool
	ilvl                 int
	hasShading           bool
	shading              *gfxgo.Color
	shadingPaint         *ScenePaint
	borders              [4]docxBorderSpec
	borderBetween        docxBorderSpec
	borderBar            docxBorderSpec
	hasRPr               bool
	rPr                  docxRPr
	pPrChange            *WordRevision
}

// docxTblLook 表示表格条件样式生效掩码标志
type docxTblLook struct {
	firstRow    bool
	lastRow     bool
	firstColumn bool
	lastColumn  bool
	noHBand     bool
	noVBand     bool
}

// docxTblPr 表示带显式标记的Word表格属性集合
type docxTblPr struct {
	styleID        string
	hasAlign       bool
	align          string
	hasIndent      bool
	indent         float64
	hasWidth       bool
	width          float64
	widthType      string
	borders        [6]docxBorderSpec
	hasCellMar     [4]bool
	cellMar        [4]float64
	hasLook        bool
	look           docxTblLook
	hasLayoutFixed bool
	layoutFixed    bool
	hasShading     bool
	shading        *gfxgo.Color
	shadingPaint   *ScenePaint
	hasBidiVisual  bool
	bidiVisual     bool
	caption        string
	description    string
	hasCellSpacing bool
	cellSpacing    float64
	rowBandSize    int
	colBandSize    int
	floating       *WordTableFloat
	overlap        string
	tblPrChange    *WordRevision
}

// docxTrPrStyle 表示样式中定义的表格行级属性
type docxTrPrStyle struct {
	has         bool
	height      float64
	exactHeight bool
	cantSplit   bool
	isHeader    bool
}

// docxTcPr 表示带显式标记的Word单元格属性集合
type docxTcPr struct {
	hasWidth      bool
	width         float64
	widthType     string
	hasSpan       bool
	gridSpan      int
	hasVMerge     bool
	vMerge        string
	hasVAlign     bool
	vAlign        string
	hasShading    bool
	shading       *gfxgo.Color
	shadingPaint  *ScenePaint
	borders       [4]docxBorderSpec
	insideH       docxBorderSpec
	insideV       docxBorderSpec
	diagTL2BR     docxBorderSpec
	diagTR2BL     docxBorderSpec
	hasMar        [4]bool
	mar           [4]float64
	hasTextDir    bool
	textDirection string
	hasNoWrap     bool
	noWrap        bool
	hasFitText    bool
	fitText       bool
	hasHideMark   bool
	hideMark      bool
	hasCnf        bool
	cnf           uint16
	tcPrChange    *WordRevision
	cellRev       *WordRevision
}

// docxTblStyleCond 表示表格样式中的单个条件样式覆盖项
type docxTblStyleCond struct {
	pPr   docxPPr
	rPr   docxRPr
	tblPr docxTblPr
	trPr  docxTrPrStyle
	tcPr  docxTcPr
}

// docxStyle 表示styles.xml中的单个样式定义
type docxStyle struct {
	id             string
	typ            string
	name           string
	basedOn        string
	next           string
	link           string
	isDefault      bool
	uiPriority     int
	hasUIPriority  bool
	semiHidden     bool
	unhideWhenUsed bool
	qFormat        bool
	hasQFormat     bool
	locked         bool
	pPr            docxPPr
	rPr            docxRPr
	tblPr          docxTblPr
	trPr           docxTrPrStyle
	tcPr           docxTcPr
	tblConds       map[string]*docxTblStyleCond
	tblCondOrder   []string
}

// docxNumLvl 表示numbering.xml中的单级列表格式、重启策略、合法十进制标志、图片符号与缩进定义
type docxNumLvl struct {
	ilvl        int
	start       int
	hasStart    bool
	numFmt      string
	lvlText     string
	suff        string
	lvlRestart  int
	hasRestart  bool
	isLgl       bool
	picBulletID int
	hasPic      bool
	pStyle      string
	lvlJc       string
	pPr         docxPPr
	rPr         docxRPr
}

// docxAbstractNum 表示numbering.xml中的抽象多级列表定义
type docxAbstractNum struct {
	numStyleLink string
	styleLink    string
	multiLevel   string
	lvls         map[int]*docxNumLvl
}

// docxNumOverride 表示具体列表对某级起始值或格式的覆盖项
type docxNumOverride struct {
	ilvl             int
	hasStartOverride bool
	startOverride    int
	lvl              *docxNumLvl
}

// docxNumDef 表示numbering.xml中的具体列表实例定义
type docxNumDef struct {
	abstractNumID int
	overrides     map[int]*docxNumOverride
}

// docxNumState 维护文档解析期间各多级列表的实时递增计数器
type docxNumState struct {
	counters map[int][9]int
	started  map[int][9]bool
}

// docxSectSpec 保存从XML解析出的单节属性、分栏、页码、边框与页眉页脚关系ID
type docxSectSpec struct {
	pageWidth        float64
	pageHeight       float64
	landscape        bool
	paperCode        int
	marginTop        float64
	marginBottom     float64
	marginLeft       float64
	marginRight      float64
	headerDist       float64
	footerDist       float64
	gutter           float64
	gutterTop        bool
	rtlGutter        bool
	formProt         bool
	differentFirst   bool
	sectionType      string
	columns          *WordColumns
	pageNumStart     int
	hasPageNumStart  bool
	pageNumFormat    string
	pageNumChapStyle int
	pageNumChapSep   string
	pageBorders      *WordPageBorders
	docGrid          *WordDocGrid
	textDirection    string
	verticalAlign    string
	bidi             bool
	headerRID        string
	footerRID        string
	firstHeaderRID   string
	firstFooterRID   string
	evenHeaderRID    string
	evenFooterRID    string
	footnoteProps    *WordNoteProperties
	endnoteProps     *WordNoteProperties
	noEndnote        bool
	lineNumbers      *WordLineNumbering
	sectPrChange     *WordRevision
}

// docxTableCtx 描述单元格在表格中的行列位置及命中的表格样式继承环境
type docxTableCtx struct {
	tblStyle    *docxStyle
	tblConds    map[string]*docxTblStyleCond
	tblPr       docxTblPr
	rowIdx      int
	rowCount    int
	colIdx      int
	colCount    int
	colSpan     int
	rowSpan     int
	rowBandSize int
	colBandSize int
	hasCnf      bool
	cnf         uint16
	rowOnly     bool
}

// docxFieldFrame 表示复杂域嵌套栈中的单层域状态
type docxFieldFrame struct {
	phase          int
	instr          strings.Builder
	instrRuns      []docxRawChild
	rPr            docxRPr
	activeLink     string
	suppress       bool
	hasResultText  bool
	pendingFormula string
	pendingFmt     string
	pendingInstr   string
	rawInstr       string
	resultStartIdx int
	resultParaSeq  uint64
	resultPara     *WordParagraph
	resultOutStart int
	isDeletedInstr bool
	formField      *WordFormField
}

// docxRawChild 表示段落解析期间尚未完成最终字符样式继承的原始内联原子
type docxRawChild struct {
	rPr                   docxRPr
	text                  string
	linkURI               string
	tab                   bool
	ptab                  *WordPosTab
	br                    bool
	breakClear            string
	pageBreak             bool
	colBreak              bool
	img                   *WordImage
	shape                 *WordShape
	math                  *WordMath
	ruby                  *WordRuby
	chart                 *WordChart
	smartArt              *WordSmartArt
	vml                   *WordVML
	control               *WordControl
	signatureLine         *WordSignatureLine
	sdt                   *WordSDT
	sdtRaw                []docxRawChild
	formField             *WordFormField
	footnoteID            int
	endnoteID             int
	noteCustomMark        string
	noteCustomMarkFollows bool
	isFootnoteRef         bool
	isEndnoteRef          bool
	fieldInstr            string
	fieldFormat           string
	deletedFieldInstr     bool
	ifTrueRaw             []docxRawChild
	ifFalseRaw            []docxRawChild
	fieldResultLen        int
	bookmarks             []string
	commentIDs            []int
	revision              *WordRevision
	moveRanges            []WordMoveRange
	permRanges            []WordPermRange
	tocFieldRole          string
}

// docxParser 封装DOCX整包解析状态与样式、编号、域栈、书签、SDT与主题缓存
type docxParser struct {
	pkg                     *opcPackage
	strict                  bool
	strictErr               error
	mainPart                string
	props                   DocProperties
	theme                   *themeData
	themeRawXML             []byte
	numberingRawXML         []byte
	docVars                 map[string]string
	mailMerge               *WordMailMerge
	mathProps               *WordMathProperties
	latentStyles            *WordLatentStyles
	docDefaultPPr           docxPPr
	docDefaultRPr           docxRPr
	styles                  map[string]*docxStyle
	styleOrder              []string
	defaultParaID           string
	defaultCharID           string
	defaultTableID          string
	defaultNumID            string
	abstractNums            map[int]*docxAbstractNum
	nums                    map[int]*docxNumDef
	picBullets              map[int]*WordImage
	numState                docxNumState
	evenOddHeaders          bool
	mirrorMargins           bool
	gutterAtTop             bool
	defaultTabStop          float64
	trackRevisions          bool
	updateFields            bool
	protection              *WordProtection
	embeddedFonts           []docxEmbeddedFont
	hfCache                 map[string]*WordHeaderFooter
	styleChainCache         map[string][]*docxStyle
	fieldStack              []*docxFieldFrame
	paraSeq                 uint64
	seqCounters             map[string]int
	seqHeadingSnap          map[string][9]int
	headingCounters         [9]int
	autoNumCounters         [9]int
	listNumCounters         map[string][9]int
	editTime                int
	lastPrinted             string
	activeBookmarks         map[string]string
	boundBookmarks          map[string]bool
	bookmarkTexts           map[string]*strings.Builder
	bookmarks               []WordBookmark
	sdts                    []*WordSDT
	activeComments          []int
	pageBg                  *gfxgo.Color
	pageBgFill              *ScenePaint
	themeFontLangVal        string
	themeFontLangEA         string
	themeFontLangBidi       string
	dontUseHTMLAutoSpacing  bool
	doNotExpandShiftReturn  bool
	compatibilityMode       int
	displayBgShape          *bool
	autoHyphenation         bool
	hyphenationZone         float64
	consecutiveHyphenLimit  int
	doNotHyphenateCaps      bool
	characterSpacingControl string
	noLineBreaksBefore      string
	noLineBreaksAfter       string
	footnoteProps           *WordNoteProperties
	endnoteProps            *WordNoteProperties
	footnoteSep             []WordBlock
	footnoteContSep         []WordBlock
	footnoteContNotice      []WordBlock
	endnoteSep              []WordBlock
	endnoteContSep          []WordBlock
	endnoteContNotice       []WordBlock
	styleNumMap             map[string][2]int
	tableDepth              int
	parseDepth              int
}

// docxLayoutFlight 协调多Goroutine并发触发同一字体目录DOCX排版时的singleFlight去重状态
type docxLayoutFlight struct {
	done      chan struct{}
	pages     []*PageScene
	outlines  []OutlineItem
	bookmarks []WordBookmark
	err       error
}

// docxProvider 实现面向Reader的DOCX文档引擎documentProvider
type docxProvider struct {
	pkg             *opcPackage
	strict          bool
	defaultFonts    *fontCatalog
	mu              sync.Mutex
	parsed          bool
	doc             *WordDocument
	embeddedFonts   []docxEmbeddedFont
	registeredFonts map[*fontCatalog]bool
	fontRegFlights  map[*fontCatalog]chan struct{}
	cachedFonts     *fontCatalog
	pages           []*PageScene
	outlinesCache   []OutlineItem
	bookmarksCache  []WordBookmark
	layoutFlights   map[*fontCatalog]*docxLayoutFlight
	closed          bool
}

// docxInlineKind 标识段落折行阶段的内联原子类型
type docxInlineKind uint8

// docxInlineItem 表示段落分词断行阶段的最小排版原子
type docxInlineItem struct {
	run           *WordRun
	glyphs        []positionedGlyph
	text          string
	tabAlign      string
	tabLeader     string
	fontSize      float64
	ascent        float64
	descent       float64
	lineGap       float64
	width         float64
	height        float64
	yShift        float64
	runIdx        int
	bidiLevel     int
	fitGroup      int
	kind          docxInlineKind
	isSpace       bool
	isCJK         bool
	isRTL         bool
	noStart       bool
	noEnd         bool
	noBreakBefore bool
	softHyphen    bool
}

// docxHorizSpan 表示绕排排除后单行可用的水平区间[L,R]
type docxHorizSpan struct {
	L float64
	R float64
}

// docxLineItemPos 表示单个内联原子在已完成折行内的水平定位
type docxLineItemPos struct {
	item   docxInlineItem
	x      float64
	width  float64
	glyphX []float64
}

// docxLineBox 表示段落完成折行与对齐后的单行盒子
type docxLineBox struct {
	items        []docxLineItemPos
	xOffset      float64
	availW       float64
	contentW     float64
	height       float64
	ascent       float64
	descent      float64
	baselineOff  float64
	pageBreakEnd bool
	colBreakEnd  bool
	clearFloat   string
	barTabs      []float64
	startItem    int
	maxRunIdx    int
	firstRunIdx  int
}

// docxFloatObj 表示待放置或已放置的浮动图片、矢量形状、图表、SmartArt或VML对象
type docxFloatObj struct {
	runIdx   int
	anchorX  float64
	lineH    float64
	image    *WordImage
	shape    *WordShape
	chart    *WordChart
	smartArt *WordSmartArt
	vml      *WordVML
}

// docxFloatExclude 表示页面上浮动对象形成的正文绕排排除区域
type docxFloatExclude struct {
	rect     gfxgo.Rect
	wrap     string
	wrapText string
	poly     []gfxgo.Point
	polyBox  gfxgo.Rect
	distL    float64
	distR    float64
}

// docxZElement 保存带Z-order层叠顺序的场景元素组
type docxZElement struct {
	z     int
	elems []SceneElement
}

// docxColSepSeg 记录多栏区域待绘制的栏间垂直分隔线段
type docxColSepSeg struct {
	x  float64
	y0 float64
	y1 float64
}

// docxPageFootnote 保存已分配至单页底部待绘制的脚注片段
type docxPageFootnote struct {
	num       int
	height    float64
	elems     []SceneElement
	links     []SceneLink
	continued bool
}

// docxBookmarkLoc 记录书签在最终分页后的页索引与纵坐标
type docxBookmarkLoc struct {
	page int
	top  float64
}

// docxStyleRefRec 记录用于STYLEREF域查询的段落样式、编号标签与文本记录
type docxStyleRefRec struct {
	page         int
	top          float64
	styleKey     string
	text         string
	listLabel    string
	fullLabel    string
	outlineLevel int
	isCharStyle  bool
}

// docxPageBlockSpan 记录单页正文内每个逻辑块在切片中的元素区间以支持VerticalAlign垂直分布
type docxPageBlockSpan struct {
	bgStart    int
	bgEnd      int
	bodyStart  int
	bodyEnd    int
	linkStart  int
	linkEnd    int
	tableStart int
	tableEnd   int
}

// docxDynamicTextRec 记录页面上真实动态域SceneText对应的域指令、格式开关、行边界上下文与制表位对齐锚点
type docxDynamicTextRec struct {
	fieldInstr     string
	fieldFmt       string
	lineAvailL     float64
	lineAvailR     float64
	lineAlign      string
	refY           float64
	hasTabAnchor   bool
	tabTargetX     float64
	tabStartX      float64
	tabAlign       string
	tabLeader      string
	leaderElemIdx  int
	leaderText     *SceneText
	leaderPath     *ScenePath
	leaderFontSize float64
	leaderColor    gfxgo.Color
}

// docxColRegionSnap 保存多栏区域起始快照以支持Continuous分节前与跨页末页等高二分平衡重排
type docxColRegionSnap struct {
	active         bool
	partial        bool
	pagesLen       int
	pendingFnLen   int
	bgLen          int
	bgZLen         int
	bodyLen        int
	fgLen          int
	fgZLen         int
	linkLen        int
	tableLen       int
	exclLen        int
	placedLen      int
	fnLen          int
	colSepsLen     int
	blockSpanLen   int
	outlineLen     int
	styleRefLen    int
	footnoteSeq    int
	endnoteSeq     int
	usedEndLen     int
	nextTableID    int
	lineNumCounter int
	colTopY        float64
	maxY           float64
	colBottoms     []float64
	hasContent     bool
	prevAfter      float64
	prevStyleID    string
	prevBarTabs    []float64
	prevBarY       float64
	bookmarkLocs   map[string]docxBookmarkLoc
	lineAlignByY   map[int]string
	dynamicTexts   map[*SceneText]docxDynamicTextRec
	carryPara      *WordParagraph
	carryItems     []docxInlineItem
	carryBarTabs   []float64
	blocks         []WordBlock
}

// docxCellSplitState 维护单个跨页拆行单元格的块级流式分页进度
type docxCellSplitState struct {
	cl              docxCellLayout
	origin          *docxCellLayout
	blocks          []WordBlock
	blockIdx        int
	curPara         *WordParagraph
	curLines        []docxLineBox
	curLineIdx      int
	curParaFirst    bool
	curTbl          *WordTable
	curTblCols      []float64
	curTblRowH      []float64
	curTblCells     [][]docxCellLayout
	curTblHeaders   []int
	curTblHeaderH   float64
	curTblRowIdx    int
	curSubRowStates []*docxCellSplitState
	curSubRowFirst  bool
	curVertDone     bool
	curVertOffset   float64
	prevAfter       float64
	prevStyle       string
	done            bool
}

// docxPageBuilder 保存单页流式分页期间的分层显示元素、多栏状态、脚注、审阅竖线与批注锚点
type docxPageBuilder struct {
	index               int
	secIdx              int
	pageInSec           int
	dispPageNum         int
	isBlankPad          bool
	sec                 *WordSection
	hfSec               *WordSection
	hfSecIdx            int
	borderSec           *WordSection
	width               float64
	height              float64
	curY                float64
	minY                float64
	maxY                float64
	origMaxY            float64
	hasContent          bool
	prevAfter           float64
	prevStyleID         string
	prevBarTabs         []float64
	prevBarY            float64
	prevParaBdrKey      string
	prevParaShdKey      string
	prevParaBotBdrStart int
	prevParaBotBdrEnd   int
	prevParaEndY        float64
	prevParaColIdx      int
	colIdx              int
	colCount            int
	colBounds           [][2]float64
	colBottoms          []float64
	colTopY             float64
	colMaxBottom        float64
	colSep              bool
	colSeps             []docxColSepSeg
	colSnap             docxColRegionSnap
	bgElements          []SceneElement
	bgZFloats           []docxZElement
	bodyElements        []SceneElement
	fgElements          []SceneElement
	fgZFloats           []docxZElement
	hfElements          []SceneElement
	links               []SceneLink
	tables              []SceneTable
	excludes            []docxFloatExclude
	placedFloats        []gfxgo.Rect
	footnotes           []docxPageFootnote
	lineAlignByY        map[int]string
	dynamicTexts        map[*SceneText]docxDynamicTextRec
	blockSpans          []docxPageBlockSpan
	revBars             [][2]float64
	commentAnchors      map[int]gfxgo.Point
	commentOrder        []int
}

// docxOutlineMark 记录排版阶段捕获的标题大纲锚点
type docxOutlineMark struct {
	title string
	level int
	page  int
	top   float64
}

// docxSmallCapsKey 表示字体族与粗斜体组合的原生smcp小型大写能力缓存键
type docxSmallCapsKey struct {
	family string
	bold   bool
	italic bool
}

// docxHFHeightKey 标识页眉页脚高度缓存键（页眉页脚指针、可用宽度刻度与页码位数桶）
type docxHFHeightKey struct {
	hf         *WordHeaderFooter
	availW     int64
	pageBucket int
}

// docxTableWidthKey 标识表格列宽测算缓存键（表格指针与可用宽度刻度）
type docxTableWidthKey struct {
	tbl    *WordTable
	availW int64
}

// docxLinkedTxbxSlot 保存待跨页续流填充的单个链接文本框槽位坐标、几何与图层归属
type docxLinkedTxbxSlot struct {
	storyID   int
	seq       int
	order     int
	page      *docxPageBuilder
	isFloat   bool
	behind    bool
	relHeight int
	x         float64
	y         float64
	w         float64
	h         float64
	innerX    float64
	innerY    float64
	innerW    float64
	innerH    float64
	rotation  float64
	vAlign    string
	textVert  string
	textWrap  string
	textWarp  string
	warpAdj   map[string]float64
	localMat  gfxgo.Matrix
	hasLocalM bool
	isVML     bool
}

// docxLayoutEngine 管理整份WordDocument的流式分页、脚注尾注、书签与场景生成状态
type docxLayoutEngine struct {
	doc                   *WordDocument
	fonts                 *fontCatalog
	tabStop               float64
	sections              []*WordSection
	pages                 []*docxPageBuilder
	curPage               *docxPageBuilder
	outlineMarks          []docxOutlineMark
	bookmarkLocs          map[string]docxBookmarkLoc
	styleRefs             []docxStyleRefRec
	styleAliases          map[string][]string
	footnoteByID          map[int]*WordNote
	endnoteByID           map[int]*WordNote
	footnoteSeq           int
	endnoteSeq            int
	usedEndnotes          []int
	usedEndnoteSet        map[int]int
	pendingFootnotes      []docxPageFootnote
	nextTableID           int
	balancingMode         bool
	balanceOverflow       bool
	balancePageMaxY       float64
	inConstrained         bool
	bookmarkNoteSeq       map[string]int
	bookmarkNoteIsFoot    map[string]bool
	bookmarkListLabel     map[string]string
	bookmarkFullLabel     map[string]string
	secEndnotes           []int
	lineNumCounter        int
	smallCapsCache        map[docxSmallCapsKey]bool
	hfHeightCache         map[docxHFHeightKey]float64
	cellAutoFitCache      map[*WordTableCell][2]float64
	tableColWidthCache    map[docxTableWidthKey][]float64
	tokScratch            []string
	linkedTxbxCounts      map[int]int
	linkedTxbxStories     map[int][]WordBlock
	linkedTxbxSlots       map[int][]*docxLinkedTxbxSlot
	linkedTxbxAll         []*docxLinkedTxbxSlot
	vmlTxbxChain          map[string][2]int
	curFloatTarget        *docxPageBuilder
	curFloatBehind        bool
	curFloatRelH          int
	curFloatActive        bool
	allDynamicTexts       map[*SceneText]docxDynamicTextRec
	endnoteContReserveTop float64
	endnoteContReserveBot float64
}

// docxDeferredCellFloat 保存单元格预测量阶段暂缓至最终落页时放置的非LayoutInCell浮动对象
type docxDeferredCellFloat struct {
	fo   docxFloatObj
	relX float64
	relY float64
}

// docxCellLayout 保存单个表格单元格预排版后的内容高度与相对定位场景片段
type docxCellLayout struct {
	row                int
	col                int
	colSpan            int
	rowSpan            int
	cell               WordTableCell
	contentW           float64
	contentH           float64
	elements           []SceneElement
	links              []SceneLink
	plainText          string
	firstAlign         string
	deferredPageFloats []docxDeferredCellFloat
}

// docxRawTableCellTemp 保存两趟表格解析期间的单元格原始XML、跨度、内容控件与修订元数据
type docxRawTableCellTemp struct {
	tcPr     docxTcPr
	blocks   []WordBlock
	rawXML   []byte
	gridSpan int
	vMerge   string
	hasCnf   bool
	cnf      uint16
	sdt      *WordSDT
}

// docxRawTableRowTemp 保存表格单行解析期间的临时行属性、行级内容控件、修订与单元格列表
type docxRawTableRowTemp struct {
	height      float64
	exactHeight bool
	cantSplit   bool
	isHeader    bool
	gridBefore  int
	gridAfter   int
	widthBefore float64
	widthAfter  float64
	hasCnf      bool
	cnf         uint16
	sdt         *WordSDT
	revision    *WordRevision
	hasTblPrEx  bool
	tblPrEx     docxTblPr
	cells       []docxRawTableCellTemp
}

// docxSlotSegment 表示按ECMA-376四槽字体规则拆分后的连续同字族文本片段
type docxSlotSegment struct {
	Text   string
	Family string
}

// newDOCXProvider 构建基于已打开OPC容器的DOCX文档引擎提供者
// 入参: pkg 已打开的OPC容器包, cfg 阅读器配置
// 返回: documentProvider 文档提供者, error 错误信息
func newDOCXProvider(pkg *opcPackage, cfg *readerConfig) (documentProvider, error) {
	var defFonts *fontCatalog
	strict := false
	if cfg != nil {
		if cfg.sharedFonts != nil {
			defFonts = cfg.sharedFonts
		} else {
			defFonts = newFontCatalogWithOptions(cfg.fontOpts, cfg.warning)
		}
		strict = cfg.strict
	} else {
		defFonts = newFontCatalogWithOptions(FontOptions{}, nil)
	}
	return &docxProvider{
		pkg:             pkg,
		strict:          strict,
		defaultFonts:    defFonts,
		registeredFonts: make(map[*fontCatalog]bool),
	}, nil
}

// docxParseOnOff 解析OOXML开关属性（缺省为true，0/false/off/none为false）
// 入参: sc XML扫描器
// 返回: bool 开关布尔值
func docxParseOnOff(sc *xmlScanner) bool {
	val, ok := sc.attrString("val")
	if !ok || val == "" {
		return true
	}
	low := strings.ToLower(strings.TrimSpace(val))
	return low != "0" && low != "false" && low != "off" && low != "none"
}

// docxDefaultSection 返回符合Word标准的默认A4节几何配置
// 返回: WordSection 默认节配置
func docxDefaultSection() WordSection {
	return WordSection{
		PageWidth:    docxDefaultPageWidth,
		PageHeight:   docxDefaultPageHeight,
		MarginTop:    docxDefaultMarginTop,
		MarginBottom: docxDefaultMarginBot,
		MarginLeft:   docxDefaultMarginLeft,
		MarginRight:  docxDefaultMarginRight,
		HeaderDist:   docxDefaultHeaderDist,
		FooterDist:   docxDefaultFooterDist,
	}
}

// docxDefaultSectSpec 返回带默认A4页面与标准边距的节规格
// 返回: docxSectSpec 默认节规格
func docxDefaultSectSpec() docxSectSpec {
	return docxSectSpec{
		pageWidth:    docxDefaultPageWidth,
		pageHeight:   docxDefaultPageHeight,
		marginTop:    docxDefaultMarginTop,
		marginBottom: docxDefaultMarginBot,
		marginLeft:   docxDefaultMarginLeft,
		marginRight:  docxDefaultMarginRight,
		headerDist:   docxDefaultHeaderDist,
		footerDist:   docxDefaultFooterDist,
	}
}

// docxApplyTintShade 对主题基色按Word两位十六进制themeTint或themeShade调整明暗
// 入参: base 基础颜色, tintHex 提亮十六进制值, shadeHex 变暗十六进制值
// 返回: gfxgo.Color 调整后颜色
func docxApplyTintShade(base gfxgo.Color, tintHex, shadeHex string) gfxgo.Color {
	r, g, b := float64(base.R), float64(base.G), float64(base.B)
	if tintHex != "" {
		if v, err := strconv.ParseUint(strings.TrimSpace(tintHex), 16, 16); err == nil {
			t := clamp01(float64(v) / 255.0)
			r = r*t + (1.0 - t)
			g = g*t + (1.0 - t)
			b = b*t + (1.0 - t)
		}
	}
	if shadeHex != "" {
		if v, err := strconv.ParseUint(strings.TrimSpace(shadeHex), 16, 16); err == nil {
			s := clamp01(float64(v) / 255.0)
			r *= s
			g *= s
			b *= s
		}
	}
	return gfxgo.Color{R: float32(clamp01(r)), G: float32(clamp01(g)), B: float32(clamp01(b)), A: base.A}
}

// docxResolveWordColor 解析Word颜色属性（val/themeColor/themeTint/themeShade）
// 入参: val 颜色十六进制值, themeClr 主题色槽名, themeTint 主题提亮值, themeShade 主题变暗值, theme 主题数据
// 返回: gfxgo.Color 解析后颜色, bool 是否存在有效颜色
func docxResolveWordColor(val, themeClr, themeTint, themeShade string, theme *themeData) (gfxgo.Color, bool) {
	if themeClr != "" {
		slot := docxThemeColorMap[strings.ToLower(strings.TrimSpace(themeClr))]
		if slot == "" {
			slot = themeClr
		}
		th := theme
		if th == nil {
			th = builtinDefaultTheme
		}
		if c, ok := th.Colors[slot]; ok {
			return docxApplyTintShade(c, themeTint, themeShade), true
		}
	}
	v := strings.TrimSpace(val)
	if v == "" || strings.EqualFold(v, "auto") || strings.EqualFold(v, "nil") || strings.EqualFold(v, "none") {
		return gfxgo.Color{}, false
	}
	return parseHexRGB(v)
}

// docxMergeBorderSpec 按后覆盖前原则合并两个边框规格
// 入参: dst 目标边框规格指针, src 源边框规格
func docxMergeBorderSpec(dst *docxBorderSpec, src docxBorderSpec) {
	if src.set {
		*dst = src
	}
}

// docxMergeTabs 按ECMA-376规则合并两级制表位列表（支持clear清除继承位置并按Pos升序）
// 入参: dst 父级制表位列表, src 子级制表位列表
// 返回: []WordTabStop 合并并排序后的制表位列表
func docxMergeTabs(dst []WordTabStop, src []WordTabStop) []WordTabStop {
	if len(src) == 0 {
		return dst
	}
	out := append([]WordTabStop(nil), dst...)
	for _, st := range src {
		if strings.EqualFold(st.Align, "clear") {
			kept := out[:0]
			for _, ex := range out {
				if math.Abs(ex.Pos-st.Pos) > 0.5 {
					kept = append(kept, ex)
				}
			}
			out = kept
			continue
		}
		replaced := false
		for i := range out {
			if math.Abs(out[i].Pos-st.Pos) <= 0.5 {
				out[i] = st
				replaced = true
				break
			}
		}
		if !replaced {
			out = append(out, st)
		}
	}
	sort.Slice(out, func(i, j int) bool {
		return out[i].Pos < out[j].Pos
	})
	return out
}

// docxMergeRPr 将子级字符属性叠加合并至目标字符属性（直接覆盖，同步清理互相排斥的字体与主题槽）
// 入参: dst 目标字符属性指针, src 源字符属性
func docxMergeRPr(dst *docxRPr, src docxRPr) {
	if src.styleID != "" {
		dst.styleID = src.styleID
	}
	if src.hasFontAscii || src.hasAsciiTheme {
		dst.hasFontAscii = src.hasFontAscii
		dst.fontAscii = src.fontAscii
		dst.hasAsciiTheme = src.hasAsciiTheme
		dst.asciiTheme = src.asciiTheme
	}
	if src.hasFontHAnsi || src.hasHAnsiTheme {
		dst.hasFontHAnsi = src.hasFontHAnsi
		dst.fontHAnsi = src.fontHAnsi
		dst.hasHAnsiTheme = src.hasHAnsiTheme
		dst.hAnsiTheme = src.hAnsiTheme
	}
	if src.hasFontEA || src.hasEATheme {
		dst.hasFontEA = src.hasFontEA
		dst.fontEA = src.fontEA
		dst.hasEATheme = src.hasEATheme
		dst.eaTheme = src.eaTheme
	}
	if src.hasFontCS || src.hasCSTheme {
		dst.hasFontCS = src.hasFontCS
		dst.fontCS = src.fontCS
		dst.hasCSTheme = src.hasCSTheme
		dst.csTheme = src.csTheme
	}
	if src.hint != "" {
		dst.hint = src.hint
	}
	if src.langVal != "" {
		dst.langVal = src.langVal
	}
	if src.langEA != "" {
		dst.langEA = src.langEA
	}
	if src.langBidi != "" {
		dst.langBidi = src.langBidi
	}
	if src.hasSize {
		dst.hasSize = true
		dst.sizePt = src.sizePt
	}
	if src.hasBold {
		dst.hasBold = true
		dst.bold = src.bold
	}
	if src.hasItalic {
		dst.hasItalic = true
		dst.italic = src.italic
	}
	if src.hasUnderline {
		dst.hasUnderline = true
		dst.underline = src.underline
		dst.underlineStyle = src.underlineStyle
	}
	if src.hasUnderColor {
		dst.hasUnderColor = true
		dst.underlineColor = src.underlineColor
	}
	if src.hasStrike {
		dst.hasStrike = true
		dst.strike = src.strike
	}
	if src.hasDoubleStrike {
		dst.hasDoubleStrike = true
		dst.doubleStrike = src.doubleStrike
	}
	if src.hasEm {
		dst.hasEm = true
		dst.emphasisMark = src.emphasisMark
	}
	if src.hasCharSpacing {
		dst.hasCharSpacing = true
		dst.charSpacing = src.charSpacing
	}
	if src.hasCharScaleX {
		dst.hasCharScaleX = true
		dst.charScaleX = src.charScaleX
	}
	if src.hasPosition {
		dst.hasPosition = true
		dst.position = src.position
	}
	if src.hasCaps {
		dst.hasCaps = true
		dst.caps = src.caps
	}
	if src.hasSmallCaps {
		dst.hasSmallCaps = true
		dst.smallCaps = src.smallCaps
	}
	if src.hasHidden {
		dst.hasHidden = true
		dst.hidden = src.hidden
	}
	if src.hasWebHidden {
		dst.hasWebHidden = true
		dst.webHidden = src.webHidden
	}
	if src.hasShadow {
		dst.hasShadow = true
		dst.shadow = src.shadow
	}
	if src.hasOutline {
		dst.hasOutline = true
		dst.outline = src.outline
	}
	if src.hasEmboss {
		dst.hasEmboss = true
		dst.emboss = src.emboss
	}
	if src.hasImprint {
		dst.hasImprint = true
		dst.imprint = src.imprint
	}
	if src.hasKern {
		dst.hasKern = true
		dst.kern = src.kern
	}
	if src.hasSnapToGrid {
		dst.hasSnapToGrid = true
		dst.snapToGrid = src.snapToGrid
	}
	if src.hasFitText {
		dst.hasFitText = true
		dst.fitText = src.fitText
		dst.fitTextID = src.fitTextID
	}
	if src.hasLigatures {
		dst.hasLigatures = true
		dst.ligatures = src.ligatures
	}
	if src.hasNumForm {
		dst.hasNumForm = true
		dst.numForm = src.numForm
	}
	if src.hasNumSpacing {
		dst.hasNumSpacing = true
		dst.numSpacing = src.numSpacing
	}
	if src.hasStylisticSets {
		dst.hasStylisticSets = true
		dst.stylisticSetMask = src.stylisticSetMask
	}
	if src.hasContextualAlts {
		dst.hasContextualAlts = true
		dst.contextualAlts = src.contextualAlts
	}
	if src.hasEALayout {
		dst.hasEALayout = true
		dst.eaVert = src.eaVert
		dst.eaVertCompress = src.eaVertCompress
		dst.eaCombine = src.eaCombine
		dst.eaCombineBrackets = src.eaCombineBrackets
		dst.eaLayoutID = src.eaLayoutID
	}
	if src.hasBorder {
		dst.hasBorder = true
		dst.border = src.border
	}
	if src.hasVertAlign {
		dst.hasVertAlign = true
		dst.vertAlign = src.vertAlign
	}
	if src.hasColor {
		dst.hasColor = true
		dst.colorAuto = src.colorAuto
		dst.color = src.color
		dst.themeColor = src.themeColor
		dst.themeTint = src.themeTint
		dst.themeShade = src.themeShade
	}
	if src.hasHighlight {
		dst.hasHighlight = true
		dst.highlight = src.highlight
	}
	if src.hasShading {
		dst.hasShading = true
		dst.shading = src.shading
		dst.shadingPaint = src.shadingPaint
	}
	if src.hasRTL {
		dst.hasRTL = true
		dst.rtl = src.rtl
	}
	if src.hasTextFill {
		dst.hasTextFill = true
		dst.textFill = src.textFill
	}
	if src.hasTextStroke {
		dst.hasTextStroke = true
		dst.textStroke = src.textStroke
	}
	if src.hasTextEffects {
		dst.hasTextEffects = true
		dst.textEffects = src.textEffects
	}
	if src.rPrChange != nil {
		dst.rPrChange = docxCloneRevision(src.rPrChange)
	}
	if src.markRev != nil {
		dst.markRev = docxCloneRevision(src.markRev)
	}
}

// docxMergeRPrToggle 按ECMA-376规范17.7.3跨样式层合并字符属性（对Toggle开关属性执行XOR语义）
// 入参: dst 目标字符属性指针, src 源样式层聚合后的字符属性
func docxMergeRPrToggle(dst *docxRPr, src docxRPr) {
	prevBold, prevItalic, prevStrike := dst.bold, dst.italic, dst.strike
	prevDoubleStrike := dst.doubleStrike
	prevCaps, prevSmallCaps, prevHidden := dst.caps, dst.smallCaps, dst.hidden
	prevShadow, prevOutline := dst.shadow, dst.outline
	prevEmboss, prevImprint := dst.emboss, dst.imprint
	docxMergeRPr(dst, src)
	if src.hasBold && src.bold {
		dst.bold = !prevBold
	}
	if src.hasItalic && src.italic {
		dst.italic = !prevItalic
	}
	if src.hasStrike && src.strike {
		dst.strike = !prevStrike
	}
	if src.hasDoubleStrike && src.doubleStrike {
		dst.doubleStrike = !prevDoubleStrike
	}
	if src.hasCaps && src.caps {
		dst.caps = !prevCaps
	}
	if src.hasSmallCaps && src.smallCaps {
		dst.smallCaps = !prevSmallCaps
	}
	if src.hasHidden && src.hidden {
		dst.hidden = !prevHidden
	}
	if src.hasShadow && src.shadow {
		dst.shadow = !prevShadow
	}
	if src.hasOutline && src.outline {
		dst.outline = !prevOutline
	}
	if src.hasEmboss && src.emboss {
		dst.emboss = !prevEmboss
	}
	if src.hasImprint && src.imprint {
		dst.imprint = !prevImprint
	}
}

// docxMergePPr 将子级段落属性叠加合并至目标段落属性（子级显式twips清除父级Chars/Lines/AutoSpacing）
// 入参: dst 目标段落属性指针, src 源段落属性
func docxMergePPr(dst *docxPPr, src docxPPr) {
	if src.styleID != "" {
		dst.styleID = src.styleID
	}
	if src.hasOutlineLvl {
		dst.hasOutlineLvl = true
		dst.outlineLvl = src.outlineLvl
	}
	if src.hasAlign {
		dst.hasAlign = true
		dst.align = src.align
	}
	if src.hasTextAlign {
		dst.hasTextAlign = true
		dst.textAlign = src.textAlign
	}
	if src.hasSpaceBefore || src.hasSpaceBeforeLines || src.hasBeforeAutoSpacing {
		if src.hasSpaceBefore {
			dst.hasSpaceBefore = true
			dst.spaceBefore = src.spaceBefore
			if !src.hasSpaceBeforeLines {
				dst.hasSpaceBeforeLines = false
				dst.spaceBeforeLines = 0
			}
			if !src.hasBeforeAutoSpacing {
				dst.hasBeforeAutoSpacing = false
				dst.beforeAutoSpacing = false
			}
		}
		if src.hasSpaceBeforeLines {
			dst.hasSpaceBeforeLines = true
			dst.spaceBeforeLines = src.spaceBeforeLines
			if !src.hasBeforeAutoSpacing {
				dst.hasBeforeAutoSpacing = false
				dst.beforeAutoSpacing = false
			}
		}
		if src.hasBeforeAutoSpacing {
			dst.hasBeforeAutoSpacing = true
			dst.beforeAutoSpacing = src.beforeAutoSpacing
		}
	}
	if src.hasSpaceAfter || src.hasSpaceAfterLines || src.hasAfterAutoSpacing {
		if src.hasSpaceAfter {
			dst.hasSpaceAfter = true
			dst.spaceAfter = src.spaceAfter
			if !src.hasSpaceAfterLines {
				dst.hasSpaceAfterLines = false
				dst.spaceAfterLines = 0
			}
			if !src.hasAfterAutoSpacing {
				dst.hasAfterAutoSpacing = false
				dst.afterAutoSpacing = false
			}
		}
		if src.hasSpaceAfterLines {
			dst.hasSpaceAfterLines = true
			dst.spaceAfterLines = src.spaceAfterLines
			if !src.hasAfterAutoSpacing {
				dst.hasAfterAutoSpacing = false
				dst.afterAutoSpacing = false
			}
		}
		if src.hasAfterAutoSpacing {
			dst.hasAfterAutoSpacing = true
			dst.afterAutoSpacing = src.afterAutoSpacing
		}
	}
	if src.hasLine {
		dst.hasLine = true
		dst.lineSpacing = src.lineSpacing
		dst.lineRule = src.lineRule
	}
	if src.hasIndentStart || src.hasIndentStartChars {
		if src.hasIndentStart {
			dst.hasIndentStart = true
			dst.indentStart = src.indentStart
			if !src.hasIndentStartChars {
				dst.hasIndentStartChars = false
				dst.indentStartChars = 0
			}
		}
		if src.hasIndentStartChars {
			dst.hasIndentStartChars = true
			dst.indentStartChars = src.indentStartChars
		}
		if !src.hasIndentLeft && !src.hasIndentLeftChars {
			dst.hasIndentLeft = false
			dst.indentLeft = 0
			dst.hasIndentLeftChars = false
			dst.indentLeftChars = 0
		}
	}
	if src.hasIndentLeft || src.hasIndentLeftChars {
		if src.hasIndentLeft {
			dst.hasIndentLeft = true
			dst.indentLeft = src.indentLeft
			if !src.hasIndentLeftChars {
				dst.hasIndentLeftChars = false
				dst.indentLeftChars = 0
			}
		}
		if src.hasIndentLeftChars {
			dst.hasIndentLeftChars = true
			dst.indentLeftChars = src.indentLeftChars
		}
		if !src.hasIndentStart && !src.hasIndentStartChars {
			dst.hasIndentStart = false
			dst.indentStart = 0
			dst.hasIndentStartChars = false
			dst.indentStartChars = 0
		}
	}
	if src.hasIndentEnd || src.hasIndentEndChars {
		if src.hasIndentEnd {
			dst.hasIndentEnd = true
			dst.indentEnd = src.indentEnd
			if !src.hasIndentEndChars {
				dst.hasIndentEndChars = false
				dst.indentEndChars = 0
			}
		}
		if src.hasIndentEndChars {
			dst.hasIndentEndChars = true
			dst.indentEndChars = src.indentEndChars
		}
		if !src.hasIndentRight && !src.hasIndentRightChars {
			dst.hasIndentRight = false
			dst.indentRight = 0
			dst.hasIndentRightChars = false
			dst.indentRightChars = 0
		}
	}
	if src.hasIndentRight || src.hasIndentRightChars {
		if src.hasIndentRight {
			dst.hasIndentRight = true
			dst.indentRight = src.indentRight
			if !src.hasIndentRightChars {
				dst.hasIndentRightChars = false
				dst.indentRightChars = 0
			}
		}
		if src.hasIndentRightChars {
			dst.hasIndentRightChars = true
			dst.indentRightChars = src.indentRightChars
		}
		if !src.hasIndentEnd && !src.hasIndentEndChars {
			dst.hasIndentEnd = false
			dst.indentEnd = 0
			dst.hasIndentEndChars = false
			dst.indentEndChars = 0
		}
	}
	if src.hasFirstLine || src.hasFirstLineChars || src.hasHangingChars {
		if src.hasFirstLine {
			dst.hasFirstLine = true
			dst.firstLine = src.firstLine
			if !src.hasFirstLineChars {
				dst.hasFirstLineChars = false
				dst.firstLineChars = 0
			}
			if !src.hasHangingChars {
				dst.hasHangingChars = false
				dst.hangingChars = 0
			}
		}
		if src.hasFirstLineChars {
			dst.hasFirstLineChars = true
			dst.firstLineChars = src.firstLineChars
			if !src.hasHangingChars {
				dst.hasHangingChars = false
				dst.hangingChars = 0
			}
		}
		if src.hasHangingChars {
			dst.hasHangingChars = true
			dst.hangingChars = src.hangingChars
			if !src.hasFirstLineChars {
				dst.hasFirstLineChars = false
				dst.firstLineChars = 0
			}
		}
	}
	if src.hasMirrorIndents {
		dst.hasMirrorIndents = true
		dst.mirrorIndents = src.mirrorIndents
	}
	if src.hasAdjustRightIndent {
		dst.hasAdjustRightIndent = true
		dst.adjustRightIndent = src.adjustRightIndent
	}
	if src.hasCollapsed {
		dst.hasCollapsed = true
		dst.collapsed = src.collapsed
	}
	if src.hasKeepNext {
		dst.hasKeepNext = true
		dst.keepNext = src.keepNext
	}
	if src.hasKeepLines {
		dst.hasKeepLines = true
		dst.keepLines = src.keepLines
	}
	if src.hasPageBreakBefore {
		dst.hasPageBreakBefore = true
		dst.pageBreakBefore = src.pageBreakBefore
	}
	if src.hasSuppressLineNums {
		dst.hasSuppressLineNums = true
		dst.suppressLineNums = src.suppressLineNums
	}
	if src.hasSuppressAutoHyph {
		dst.hasSuppressAutoHyph = true
		dst.suppressAutoHyph = src.suppressAutoHyph
	}
	if src.hasTextBoxTightWrap {
		dst.hasTextBoxTightWrap = true
		dst.textBoxTightWrap = src.textBoxTightWrap
	}
	if src.hasDivID {
		dst.hasDivID = true
		dst.divID = src.divID
	}
	if src.hasContextualSpacing {
		dst.hasContextualSpacing = true
		dst.contextualSpacing = src.contextualSpacing
	}
	if src.hasWidowControl {
		dst.hasWidowControl = true
		dst.widowControl = src.widowControl
	}
	if src.hasSnapToGrid {
		dst.hasSnapToGrid = true
		dst.snapToGrid = src.snapToGrid
	}
	if src.hasBidi {
		dst.hasBidi = true
		dst.bidi = src.bidi
	}
	if src.hasKinsoku {
		dst.hasKinsoku = true
		dst.kinsoku = src.kinsoku
	}
	if src.hasWordWrap {
		dst.hasWordWrap = true
		dst.wordWrap = src.wordWrap
	}
	if src.hasAutoSpaceDE {
		dst.hasAutoSpaceDE = true
		dst.autoSpaceDE = src.autoSpaceDE
	}
	if src.hasAutoSpaceDN {
		dst.hasAutoSpaceDN = true
		dst.autoSpaceDN = src.autoSpaceDN
	}
	if src.hasOverflowPunct {
		dst.hasOverflowPunct = true
		dst.overflowPunct = src.overflowPunct
	}
	if src.hasTopLinePunct {
		dst.hasTopLinePunct = true
		dst.topLinePunct = src.topLinePunct
	}
	if len(src.tabs) > 0 {
		dst.tabs = docxMergeTabs(dst.tabs, src.tabs)
	}
	if src.dropCap != nil {
		cp := *src.dropCap
		dst.dropCap = &cp
	}
	if src.frame != nil {
		cp := *src.frame
		dst.frame = &cp
	}
	if src.hasNum {
		dst.hasNum = true
		dst.numID = src.numID
	}
	if src.hasIlvl {
		dst.hasIlvl = true
		dst.ilvl = src.ilvl
	}
	if src.hasShading {
		dst.hasShading = true
		dst.shading = src.shading
		dst.shadingPaint = src.shadingPaint
	}
	for i := 0; i < 4; i++ {
		docxMergeBorderSpec(&dst.borders[i], src.borders[i])
	}
	docxMergeBorderSpec(&dst.borderBetween, src.borderBetween)
	docxMergeBorderSpec(&dst.borderBar, src.borderBar)
	if src.hasRPr {
		dst.hasRPr = true
		docxMergeRPr(&dst.rPr, src.rPr)
	}
	if src.pPrChange != nil {
		dst.pPrChange = docxCloneRevision(src.pPrChange)
	}
}

// docxMergeTblPr 将子级表格属性叠加合并至目标表格属性
// 入参: dst 目标表格属性指针, src 源表格属性
func docxMergeTblPr(dst *docxTblPr, src docxTblPr) {
	if src.styleID != "" {
		dst.styleID = src.styleID
	}
	if src.hasAlign {
		dst.hasAlign = true
		dst.align = src.align
	}
	if src.hasIndent {
		dst.hasIndent = true
		dst.indent = src.indent
	}
	if src.hasWidth {
		dst.hasWidth = true
		dst.width = src.width
		dst.widthType = src.widthType
	}
	for i := 0; i < 6; i++ {
		docxMergeBorderSpec(&dst.borders[i], src.borders[i])
	}
	for i := 0; i < 4; i++ {
		if src.hasCellMar[i] {
			dst.hasCellMar[i] = true
			dst.cellMar[i] = src.cellMar[i]
		}
	}
	if src.hasLook {
		dst.hasLook = true
		dst.look = src.look
	}
	if src.hasLayoutFixed {
		dst.hasLayoutFixed = true
		dst.layoutFixed = src.layoutFixed
	}
	if src.hasShading {
		dst.hasShading = true
		dst.shading = src.shading
		dst.shadingPaint = src.shadingPaint
	}
	if src.caption != "" {
		dst.caption = src.caption
	}
	if src.description != "" {
		dst.description = src.description
	}
	if src.hasBidiVisual {
		dst.hasBidiVisual = true
		dst.bidiVisual = src.bidiVisual
	}
	if src.hasCellSpacing {
		dst.hasCellSpacing = true
		dst.cellSpacing = src.cellSpacing
	}
	if src.rowBandSize > 0 {
		dst.rowBandSize = src.rowBandSize
	}
	if src.colBandSize > 0 {
		dst.colBandSize = src.colBandSize
	}
	if src.floating != nil {
		cp := *src.floating
		dst.floating = &cp
	}
	if src.overlap != "" {
		dst.overlap = src.overlap
		if dst.floating != nil && dst.floating.Overlap == "" {
			dst.floating.Overlap = src.overlap
		}
	}
	if src.tblPrChange != nil {
		dst.tblPrChange = docxCloneRevision(src.tblPrChange)
	}
}

// docxMergeTcPr 将子级单元格属性叠加合并至目标单元格属性
// 入参: dst 目标单元格属性指针, src 源单元格属性
func docxMergeTcPr(dst *docxTcPr, src docxTcPr) {
	if src.hasWidth {
		dst.hasWidth = true
		dst.width = src.width
		dst.widthType = src.widthType
	}
	if src.hasSpan {
		dst.hasSpan = true
		dst.gridSpan = src.gridSpan
	}
	if src.hasVMerge {
		dst.hasVMerge = true
		dst.vMerge = src.vMerge
	}
	if src.hasVAlign {
		dst.hasVAlign = true
		dst.vAlign = src.vAlign
	}
	if src.hasShading {
		dst.hasShading = true
		dst.shading = src.shading
		dst.shadingPaint = src.shadingPaint
	}
	for i := 0; i < 4; i++ {
		docxMergeBorderSpec(&dst.borders[i], src.borders[i])
		if src.hasMar[i] {
			dst.hasMar[i] = true
			dst.mar[i] = src.mar[i]
		}
	}
	docxMergeBorderSpec(&dst.insideH, src.insideH)
	docxMergeBorderSpec(&dst.insideV, src.insideV)
	docxMergeBorderSpec(&dst.diagTL2BR, src.diagTL2BR)
	docxMergeBorderSpec(&dst.diagTR2BL, src.diagTR2BL)
	if src.hasTextDir {
		dst.hasTextDir = true
		dst.textDirection = src.textDirection
	}
	if src.hasNoWrap {
		dst.hasNoWrap = true
		dst.noWrap = src.noWrap
	}
	if src.hasFitText {
		dst.hasFitText = true
		dst.fitText = src.fitText
	}
	if src.hasHideMark {
		dst.hasHideMark = true
		dst.hideMark = src.hideMark
	}
	if src.hasCnf {
		dst.hasCnf = true
		dst.cnf = src.cnf
	}
	if src.tcPrChange != nil {
		dst.tcPrChange = docxCloneRevision(src.tcPrChange)
	}
	if src.cellRev != nil {
		dst.cellRev = docxCloneRevision(src.cellRev)
	}
}

// docxParseTblW 解析表格或单元格宽度值并按单位换算为pt或百分比比例
// 入参: sc XML扫描器
// 返回: float64 换算后宽度值或比例, string 宽度单位类型, bool 是否解析成功
func docxParseTblW(sc *xmlScanner) (float64, string, bool) {
	typ := strings.ToLower(strings.TrimSpace(sc.attrValue("type")))
	v, ok := parseFloatBytes(attrOrEmpty(sc, "w"))
	if !ok {
		return 0, typ, false
	}
	switch typ {
	case "", "dxa":
		return twipsToPt(v), "dxa", true
	case "pct":
		return v / 5000.0, "pct", true
	case "auto", "nil":
		return 0, typ, true
	}
	return twipsToPt(v), typ, true
}

// docxMapShadingPattern 将WordprocessingML的ST_Shd图案名映射为统一DML图案名与前景色占比
// 入参: val XML底纹val属性小写值
// 返回: string 映射后的DML图案名, float64 前景色近似混合占比
func docxMapShadingPattern(val string) (string, float64) {
	switch val {
	case "pct5":
		return "pct5", 0.05
	case "pct10":
		return "pct10", 0.10
	case "pct12":
		return "pct10", 0.125
	case "pct15":
		return "pct20", 0.15
	case "pct20":
		return "pct20", 0.20
	case "pct25":
		return "pct25", 0.25
	case "pct30":
		return "pct30", 0.30
	case "pct35", "pct37":
		return "pct40", 0.375
	case "pct40":
		return "pct40", 0.40
	case "pct45":
		return "pct50", 0.45
	case "pct50":
		return "pct50", 0.50
	case "pct55":
		return "pct60", 0.55
	case "pct60", "pct62":
		return "pct60", 0.625
	case "pct65":
		return "pct70", 0.65
	case "pct70":
		return "pct70", 0.70
	case "pct75":
		return "pct75", 0.75
	case "pct80":
		return "pct80", 0.80
	case "pct85", "pct87":
		return "pct90", 0.875
	case "pct90":
		return "pct90", 0.90
	case "pct95":
		return "pct90", 0.95
	case "horzstripe":
		return "dkHorz", 0.50
	case "thinhorzstripe":
		return "ltHorz", 0.25
	case "vertstripe":
		return "dkVert", 0.50
	case "thinvertstripe":
		return "ltVert", 0.25
	case "reversediagstripe":
		return "dkDnDiag", 0.50
	case "thinreversediagstripe":
		return "ltDnDiag", 0.25
	case "diagstripe":
		return "dkUpDiag", 0.50
	case "thindiagstripe":
		return "ltUpDiag", 0.25
	case "horzcross":
		return "cross", 0.35
	case "thinhorzcross":
		return "smGrid", 0.30
	case "diagcross", "thindiagcross":
		return "diagCross", 0.35
	}
	if _, ok := dmlPatternBits[val]; ok {
		return val, 0.35
	}
	return "", 0
}

// docxParseShading 解析w:shd纯色与图案底纹填充（支持val="clear"且fill="auto"显式清除父样式底纹）
// 入参: sc XML扫描器, theme 主题数据
// 返回: *gfxgo.Color 纯色或近似底纹色指针, *ScenePaint 图案底纹画刷指针, bool 是否存在显式底纹属性
func docxParseShading(sc *xmlScanner, theme *themeData) (*gfxgo.Color, *ScenePaint, bool) {
	val := strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
	if val == "nil" || val == "none" {
		return nil, nil, true
	}
	fillAttr := strings.TrimSpace(sc.attrValue("fill"))
	themeFill := strings.TrimSpace(sc.attrValue("themeFill"))
	bg, hasBg := docxResolveWordColor(fillAttr, themeFill, sc.attrValue("themeFillTint"), sc.attrValue("themeFillShade"), theme)
	fg, hasFg := docxResolveWordColor(sc.attrValue("color"), sc.attrValue("themeColor"), sc.attrValue("themeTint"), sc.attrValue("themeShade"), theme)
	if val == "" || val == "clear" {
		if hasBg {
			return &bg, nil, true
		}
		if strings.EqualFold(fillAttr, "auto") || (val == "clear" && fillAttr == "" && themeFill == "") {
			return nil, nil, true
		}
		return nil, nil, false
	}
	if val == "solid" {
		if hasFg {
			return &fg, nil, true
		}
		if hasBg {
			return &bg, nil, true
		}
		return nil, nil, false
	}
	if pat, ratio := docxMapShadingPattern(val); pat != "" {
		if !hasBg {
			bg = gfxgo.White
		}
		if !hasFg {
			fg = gfxgo.Black
		}
		paint := &ScenePaint{Kind: ScenePaintPattern, Pattern: pat, Color: fg, BgColor: bg}
		blended := gfxgo.Color{
			R: float32(float64(fg.R)*ratio + float64(bg.R)*(1.0-ratio)),
			G: float32(float64(fg.G)*ratio + float64(bg.G)*(1.0-ratio)),
			B: float32(float64(fg.B)*ratio + float64(bg.B)*(1.0-ratio)),
			A: 1,
		}
		return &blended, paint, true
	}
	if hasBg {
		return &bg, nil, true
	}
	return nil, nil, false
}

// docxParseCnfStyle 解析<w:cnfStyle>行或单元格条件样式位掩码（兼容12位二进制val与显式命名布尔属性）
// 入参: sc XML扫描器
// 返回: uint16 条件样式位掩码, bool 是否解析出有效掩码
func docxParseCnfStyle(sc *xmlScanner) (uint16, bool) {
	var bits uint16
	has := false
	if v, ok := sc.attrString("val"); ok && len(v) >= 12 {
		has = true
		for i := 0; i < 12; i++ {
			if v[i] == '1' {
				bits |= 1 << uint(i)
			}
		}
	}
	setAttr := func(name string, bit uint) {
		if v, ok := sc.attrString(name); ok {
			has = true
			if parseXMLBoolAttr(v) {
				bits |= 1 << bit
			} else {
				bits &^= 1 << bit
			}
		}
	}
	setAttr("firstRow", 0)
	setAttr("lastRow", 1)
	setAttr("firstColumn", 2)
	setAttr("lastColumn", 3)
	setAttr("oddVBand", 4)
	setAttr("evenVBand", 5)
	setAttr("oddHBand", 6)
	setAttr("evenHBand", 7)
	setAttr("firstRowLastColumn", 8)
	setAttr("firstRowFirstColumn", 9)
	setAttr("lastRowFirstColumn", 10)
	setAttr("lastRowLastColumn", 11)
	return bits, has
}

// docxParseNoteProps 解析<w:footnotePr>或<w:endnotePr>的放置位置、编号格式、起始值与重启策略
// 入参: sc XML扫描器
// 返回: *WordNoteProperties 脚注或尾注属性指针
func docxParseNoteProps(sc *xmlScanner) *WordNoteProperties {
	if sc.kind != xmlStart {
		return nil
	}
	np := &WordNoteProperties{}
	has := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "pos":
					if v := strings.TrimSpace(sc.attrValue("val")); v != "" {
						np.Position = v
						has = true
					}
				case "numFmt":
					if v := strings.TrimSpace(sc.attrValue("val")); v != "" {
						np.NumberFormat = v
						has = true
					}
				case "numStart":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						np.Start = int(v)
						has = true
					}
				case "numRestart":
					if v := strings.TrimSpace(sc.attrValue("val")); v != "" {
						np.Restart = v
						has = true
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	if !has {
		return nil
	}
	return np
}

// docxIsEastAsiaFontName 判断字体族名是否属于东亚CJK字体
// 入参: name 字体族名
// 返回: bool 是否属于东亚字体
func docxIsEastAsiaFontName(name string) bool {
	if name == "" {
		return false
	}
	if cjkFamilyForLatinFont(name) != "" {
		return false
	}
	if containsCJKRune(name) {
		return true
	}
	for _, cand := range officeAliasCandidates(name) {
		if containsCJKRune(cand) {
			return true
		}
	}
	return false
}

// docxNormalizeEmphasisMark 规范化Word着重号枚举值并严格保留underDot驼峰拼写
// 入参: raw 原始XML属性值
// 返回: string 规范化着重号枚举名
func docxNormalizeEmphasisMark(raw string) string {
	switch strings.ToLower(strings.TrimSpace(raw)) {
	case "dot":
		return "dot"
	case "comma":
		return "comma"
	case "circle":
		return "circle"
	case "underdot":
		return "underDot"
	default:
		return ""
	}
}

// docxResolveParagraphIndents 依据段落方向与字符单位缩进计算有效物理左右缩进、首行缩进与字符缩进值
// 入参: effP 合成段落属性, baseFontSize 基准字号
// 返回: float64 左缩进, float64 右缩进, float64 首行或悬挂缩进, float64 左字符缩进, float64 右字符缩进, float64 首行字符缩进, float64 悬挂字符缩进
func docxResolveParagraphIndents(effP docxPPr, baseFontSize float64) (float64, float64, float64, float64, float64, float64, float64) {
	leftPt, hasLeftPt := effP.indentLeft, effP.hasIndentLeft
	leftCh, hasLeftCh := effP.indentLeftChars, effP.hasIndentLeftChars
	rightPt, hasRightPt := effP.indentRight, effP.hasIndentRight
	rightCh, hasRightCh := effP.indentRightChars, effP.hasIndentRightChars
	if effP.hasIndentStart || effP.hasIndentStartChars {
		if effP.bidi {
			if effP.hasIndentStart {
				rightPt, hasRightPt = effP.indentStart, true
			}
			if effP.hasIndentStartChars {
				rightCh, hasRightCh = effP.indentStartChars, true
			} else {
				rightCh, hasRightCh = 0, false
			}
		} else {
			if effP.hasIndentStart {
				leftPt, hasLeftPt = effP.indentStart, true
			}
			if effP.hasIndentStartChars {
				leftCh, hasLeftCh = effP.indentStartChars, true
			} else {
				leftCh, hasLeftCh = 0, false
			}
		}
	}
	if effP.hasIndentEnd || effP.hasIndentEndChars {
		if effP.bidi {
			if effP.hasIndentEnd {
				leftPt, hasLeftPt = effP.indentEnd, true
			}
			if effP.hasIndentEndChars {
				leftCh, hasLeftCh = effP.indentEndChars, true
			} else {
				leftCh, hasLeftCh = 0, false
			}
		} else {
			if effP.hasIndentEnd {
				rightPt, hasRightPt = effP.indentEnd, true
			}
			if effP.hasIndentEndChars {
				rightCh, hasRightCh = effP.indentEndChars, true
			} else {
				rightCh, hasRightCh = 0, false
			}
		}
	}
	indentLeft := leftPt
	if hasLeftCh && (leftCh != 0 || !hasLeftPt) {
		indentLeft = leftCh * baseFontSize
	}
	indentRight := rightPt
	if hasRightCh && (rightCh != 0 || !hasRightPt) {
		indentRight = rightCh * baseFontSize
	}
	firstLine := effP.firstLine
	firstLineChars := 0.0
	hangingChars := 0.0
	if effP.hasHangingChars {
		hangingChars = effP.hangingChars
		if hangingChars != 0 || !effP.hasFirstLine {
			firstLine = -hangingChars * baseFontSize
		}
	} else if effP.hasFirstLineChars {
		firstLineChars = effP.firstLineChars
		if firstLineChars != 0 || !effP.hasFirstLine {
			firstLine = firstLineChars * baseFontSize
		}
	}
	return indentLeft, indentRight, firstLine, leftCh, rightCh, firstLineChars, hangingChars
}

// docxResolveFontSlots 从docxRPr、主题方案与文档多语种设置解析ascii/hAnsi/eastAsia/cs四槽有效字体族名
// 入参: rPr 字符属性, theme 主题数据, defLangVal 文档拉丁默认语言, defLangEA 文档东亚默认语言, defLangBidi 文档复杂脚本默认语言
// 返回: string ASCII槽字体, string HAnsi槽字体, string 东亚槽字体, string 复杂脚本槽字体
func docxResolveFontSlots(rPr docxRPr, theme *themeData, defLangVal, defLangEA, defLangBidi string) (ascii, hAnsi, ea, cs string) {
	langVal := rPr.langVal
	if langVal == "" {
		langVal = defLangVal
	}
	langEA := rPr.langEA
	if langEA == "" {
		langEA = defLangEA
	}
	langBidi := rPr.langBidi
	if langBidi == "" {
		langBidi = defLangBidi
	}
	if rPr.hasAsciiTheme && rPr.asciiTheme != "" {
		ascii = theme.resolveThemeFontForLang(rPr.asciiTheme, langVal)
	}
	if ascii == "" && rPr.hasFontAscii && rPr.fontAscii != "" {
		ascii = theme.resolveThemeFontForLang(rPr.fontAscii, langVal)
	}
	if rPr.hasHAnsiTheme && rPr.hAnsiTheme != "" {
		hAnsi = theme.resolveThemeFontForLang(rPr.hAnsiTheme, langVal)
	}
	if hAnsi == "" && rPr.hasFontHAnsi && rPr.fontHAnsi != "" {
		hAnsi = theme.resolveThemeFontForLang(rPr.fontHAnsi, langVal)
	}
	if rPr.hasEATheme && rPr.eaTheme != "" {
		ea = theme.resolveThemeFontForLang(rPr.eaTheme, langEA)
	}
	if ea == "" && rPr.hasFontEA && rPr.fontEA != "" {
		ea = theme.resolveThemeFontForLang(rPr.fontEA, langEA)
	}
	if rPr.hasCSTheme && rPr.csTheme != "" {
		cs = theme.resolveThemeFontForLang(rPr.csTheme, langBidi)
	}
	if cs == "" && rPr.hasFontCS && rPr.fontCS != "" {
		cs = theme.resolveThemeFontForLang(rPr.fontCS, langBidi)
	}
	if ascii == "" {
		if hAnsi != "" {
			ascii = hAnsi
		} else if ea != "" {
			ascii = ea
		} else {
			ascii = theme.resolveThemeFontForLang("+mn-lt", langVal)
		}
	}
	if hAnsi == "" {
		hAnsi = ascii
	}
	if ea == "" {
		if (rPr.hasFontAscii || rPr.hasFontHAnsi) && docxIsEastAsiaFontName(hAnsi) {
			ea = hAnsi
		} else {
			ea = theme.resolveThemeFontForLang("+mn-ea", langEA)
			if ea == "" {
				ea = hAnsi
			}
		}
	}
	if cs == "" {
		if rPr.hasFontAscii || rPr.hasFontHAnsi {
			cs = ascii
		} else {
			cs = theme.resolveThemeFontForLang("+mn-cs", langBidi)
			if cs == "" {
				cs = ascii
			}
		}
	}
	return ascii, hAnsi, ea, cs
}

// docxRuneFontSlot 按ECMA-376规范17.3.2.26为单个码点判定应使用的字体槽名（ASCII字母数字恒走ascii槽，hint仅裁决歧义标点）
// 入参: r Unicode码点, ascii ASCII槽字体, hAnsi HAnsi槽字体, ea 东亚槽字体, cs 复杂脚本槽字体, hint 字体提示属性
// 返回: string 该码点生效的字体族名
func docxRuneFontSlot(r rune, ascii, hAnsi, ea, cs, hint string) string {
	if r <= 0x007F {
		return ascii
	}
	if (r >= 0x0590 && r <= 0x08FF) || (r >= 0x0900 && r <= 0x0E7F) || (r >= 0xFB50 && r <= 0xFDFF) || (r >= 0xFE70 && r <= 0xFEFF) {
		return cs
	}
	if isCJKRune(r) || (r >= 0x2E80 && r <= 0x33FF) || (r >= 0xAC00 && r <= 0xD7AF) || (r >= 0xFE10 && r <= 0xFE6F) || (r >= 0xFF00 && r <= 0xFFEF) {
		return ea
	}
	if unicode.IsLetter(r) && ((r >= 0x00C0 && r <= 0x024F) || (r >= 0x0370 && r <= 0x052F) || (r >= 0x1E00 && r <= 0x1EFF)) {
		return hAnsi
	}
	if hint == "eastAsia" && ea != "" {
		return ea
	}
	if hint == "cs" && cs != "" {
		return cs
	}
	return hAnsi
}

// docxSplitTextBySlots 按ECMA-376四槽字体规则拆分混合脚本文本为连续同字体片段
// 入参: text 原始文本, ascii ASCII槽字体, hAnsi HAnsi槽字体, ea 东亚槽字体, cs 复杂脚本槽字体, hint 字体提示属性
// 返回: []docxSlotSegment 按字体拆分后的文本片段切片
func docxSplitTextBySlots(text, ascii, hAnsi, ea, cs, hint string) []docxSlotSegment {
	if text == "" {
		return nil
	}
	if ascii == hAnsi && ascii == ea && ascii == cs {
		return []docxSlotSegment{{Text: text, Family: ascii}}
	}
	var segs []docxSlotSegment
	curFam := ""
	segStart := 0
	for idx, r := range text {
		fam := docxRuneFontSlot(r, ascii, hAnsi, ea, cs, hint)
		if curFam == "" {
			curFam = fam
			segStart = idx
			continue
		}
		if fam != curFam {
			segs = append(segs, docxSlotSegment{Text: text[segStart:idx], Family: curFam})
			curFam = fam
			segStart = idx
		}
	}
	if segStart < len(text) {
		segs = append(segs, docxSlotSegment{Text: text[segStart:], Family: curFam})
	}
	return segs
}

// docxResolveRunFont 按ECMA-376四槽规则从docxRPr为代表性文本解析首选字体族名
// 入参: rPr 字符属性, text 文本内容, theme 主题数据, defLangVal 文档拉丁默认语言, defLangEA 文档东亚默认语言, defLangBidi 文档复杂脚本默认语言
// 返回: string 生效字体族名
func docxResolveRunFont(rPr docxRPr, text string, theme *themeData, defLangVal, defLangEA, defLangBidi string) string {
	ascii, hAnsi, ea, cs := docxResolveFontSlots(rPr, theme, defLangVal, defLangEA, defLangBidi)
	if text != "" {
		for _, r := range text {
			return docxRuneFontSlot(r, ascii, hAnsi, ea, cs, rPr.hint)
		}
	}
	if rPr.hint == "eastAsia" && ea != "" {
		return ea
	}
	if rPr.hint == "cs" && cs != "" {
		return cs
	}
	return ascii
}

// docxInferHeadingLevel 根据样式标识或样式名识别1至9级标准标题级别
// 入参: styleID 样式标识, styleName 样式名称
// 返回: int 标题级别（非标题返回0）
func docxInferHeadingLevel(styleID, styleName string) int {
	for _, raw := range []string{styleID, styleName} {
		s := strings.ToLower(strings.TrimSpace(raw))
		if s == "" {
			continue
		}
		for _, pref := range []string{"heading ", "heading", "标题 ", "标题"} {
			if strings.HasPrefix(s, pref) {
				rest := strings.TrimSpace(strings.TrimPrefix(s, pref))
				if lvl, err := strconv.Atoi(rest); err == nil && lvl >= 1 && lvl <= 9 {
					return lvl
				}
			}
		}
	}
	return 0
}

// docxFormatLetters 将1起始序号格式化为Excel/Word字母序列（a..z,aa..）
// 入参: n 正整数序号, upper 是否输出大写字母
// 返回: string 字母序号文本
func docxFormatLetters(n int, upper bool) string {
	if n <= 0 {
		return ""
	}
	base := byte('a')
	if upper {
		base = 'A'
	}
	var rev []byte
	for n > 0 {
		n--
		rev = append(rev, base+byte(n%26))
		n /= 26
	}
	for i, j := 0, len(rev)-1; i < j; i, j = i+1, j-1 {
		rev[i], rev[j] = rev[j], rev[i]
	}
	return string(rev)
}

// docxFormatRoman 将正整数格式化为大写罗马数字
// 入参: n 正整数值
// 返回: string 罗马数字文本
func docxFormatRoman(n int) string {
	if n <= 0 || n > 3999 {
		return strconv.Itoa(n)
	}
	vals := [13]int{1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1}
	syms := [13]string{"M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I"}
	var sb strings.Builder
	for i := 0; i < 13; i++ {
		for n >= vals[i] {
			sb.WriteString(syms[i])
			n -= vals[i]
		}
	}
	return sb.String()
}

// docxFormatChineseNumber 将整数格式化为中文计数序列（一至九千九百九十九）
// 入参: n 整数值
// 返回: string 中文数字文本
func docxFormatChineseNumber(n int) string {
	digits := [10]string{"零", "一", "二", "三", "四", "五", "六", "七", "八", "九"}
	if n <= 0 {
		return digits[0]
	}
	if n < 10 {
		return digits[n]
	}
	if n < 20 {
		if n == 10 {
			return "十"
		}
		return "十" + digits[n%10]
	}
	if n >= 10000 {
		return strconv.Itoa(n)
	}
	units := [4]string{"", "十", "百", "千"}
	var d [4]int
	d[3] = n / 1000
	d[2] = (n / 100) % 10
	d[1] = (n / 10) % 10
	d[0] = n % 10
	var sb strings.Builder
	needZero := false
	started := false
	for i := 3; i >= 0; i-- {
		v := d[i]
		if v == 0 {
			if started {
				needZero = true
			}
			continue
		}
		if needZero {
			sb.WriteString("零")
			needZero = false
		}
		sb.WriteString(digits[v])
		sb.WriteString(units[i])
		started = true
	}
	return sb.String()
}

// docxNormalizeBullet 将Word项目符号私有区码点规范化为通用Unicode符号
// 入参: s 原始项目符号文本, fontFamily 符号字体名
// 返回: string 规范化后的符号文本
func docxNormalizeBullet(s string, fontFamily string) string {
	if s == "" {
		return "•"
	}
	if s == "o" || s == "O" {
		return "◦"
	}
	isSym := isSymbolFontFamily(fontFamily)
	var sb strings.Builder
	for _, r := range s {
		if isSym {
			mapped := mapSymbolFontRune(fontFamily, r)
			if mapped != r {
				sb.WriteRune(mapped)
				continue
			}
		}
		if mapped, ok := docxSymbolBullets[r]; ok {
			sb.WriteString(mapped)
		} else {
			sb.WriteRune(r)
		}
	}
	return sb.String()
}

// docxReplaceFieldTokens 将文本中的页码与总页数占位符替换为当前实际页码与总页数
// 入参: text 含占位符文本, pageNum 当前页码, totalPages 总页数
// 返回: string 替换后文本
func docxReplaceFieldTokens(text string, pageNum, totalPages int) string {
	if !strings.ContainsRune(text, '{') {
		return text
	}
	if strings.Contains(text, docxFieldPageToken) {
		text = strings.ReplaceAll(text, docxFieldPageToken, strconv.Itoa(pageNum))
	}
	if strings.Contains(text, docxFieldNumPagesToken) {
		text = strings.ReplaceAll(text, docxFieldNumPagesToken, strconv.Itoa(totalPages))
	}
	return text
}

// docxEffectiveColor 将未设置Alpha的零值颜色回退为不透明黑色
// 入参: c 原始颜色
// 返回: gfxgo.Color 有效渲染颜色
func docxEffectiveColor(c gfxgo.Color) gfxgo.Color {
	if c.A == 0 {
		return gfxgo.Black
	}
	return c
}

// docxHFPageFieldMode 检测页眉页脚内含动态域的页相关级别（0无页相关域可永久缓存、1仅含页码域按位数分桶缓存、2含STYLEREF不缓存）
// 入参: hf 页眉或页脚块容器指针
// 返回: int 页相关缓存级别
func docxHFPageFieldMode(hf *WordHeaderFooter) int {
	if hf == nil {
		return 0
	}
	mode := 0
	var scanBlocks func(blocks []WordBlock)
	var scanRuns func(runs []WordRun)
	scanRuns = func(runs []WordRun) {
		for i := range runs {
			r := &runs[i]
			if r.SDT != nil {
				scanRuns(r.SDT.Runs)
			}
			if r.FieldInstr != "" {
				up := strings.ToUpper(strings.TrimSpace(r.FieldInstr))
				if strings.HasPrefix(up, "STYLEREF") {
					mode = 2
					return
				}
				if strings.HasPrefix(up, "PAGE") || strings.HasPrefix(up, "SECTION") {
					if mode < 1 {
						mode = 1
					}
				}
			}
			if r.Shape != nil {
				for pi := range r.Shape.Paragraphs {
					scanRuns(r.Shape.Paragraphs[pi].Runs)
				}
				if len(r.Shape.Blocks) > 0 {
					scanBlocks(r.Shape.Blocks)
				}
				for _, ch := range r.Shape.Children {
					if ch != nil {
						for pi := range ch.Paragraphs {
							scanRuns(ch.Paragraphs[pi].Runs)
						}
						if len(ch.Blocks) > 0 {
							scanBlocks(ch.Blocks)
						}
					}
				}
			}
			if r.VML != nil && len(r.VML.textBoxes) > 0 {
				for _, tb := range r.VML.textBoxes {
					scanBlocks(tb)
				}
			}
		}
	}
	scanBlocks = func(blocks []WordBlock) {
		for i := range blocks {
			if mode == 2 {
				return
			}
			b := &blocks[i]
			if b.Paragraph != nil {
				scanRuns(b.Paragraph.Runs)
			} else if b.Table != nil {
				for ri := range b.Table.Rows {
					for ci := range b.Table.Rows[ri].Cells {
						scanBlocks(b.Table.Rows[ri].Cells[ci].Blocks)
						if mode == 2 {
							return
						}
					}
				}
			} else if b.SDT != nil {
				scanBlocks(b.SDT.Blocks)
			}
		}
	}
	scanBlocks(hf.Blocks)
	return mode
}

// docxRunVisible 按修订显示模式判断单个WordRun是否可见
// docxRevisionVisible 按指定修订视图模式判断带修订痕迹的对象（Run/表格行等）是否可见
// 入参: rev 修订元数据指针, mode 修订显示模式("none"/"accept"/"simple"/"all"/"original"/"reject")
// 返回: bool 是否可见
func docxRevisionVisible(rev *WordRevision, mode string) bool {
	if rev == nil {
		return true
	}
	typ := strings.ToLower(strings.TrimSpace(rev.Type))
	switch strings.ToLower(strings.TrimSpace(mode)) {
	case "all":
		return true
	case "reject", "original":
		return typ != "ins" && typ != "moveto"
	default:
		return typ != "del" && typ != "movefrom"
	}
}

// docxRunVisible 按指定修订模式判断单个Run是否应在排版与纯文本提取中可见
// 入参: r 文本Run, mode 修订显示模式
// 返回: bool 是否可见
func docxRunVisible(r WordRun, mode string) bool {
	if r.Hidden {
		return false
	}
	return docxRevisionVisible(r.Revision, mode)
}

// docxParagraphPlainText 汇总单个段落的列表标签、所有文本Run、公式、拼音与文本框的纯文本
// 入参: p 段落指针
// 返回: string 段落纯文本
func docxParagraphPlainText(p *WordParagraph) string {
	return docxParagraphPlainTextWithMode(p, "")
}

// docxParagraphPlainTextWithMode 按指定修订模式汇总单个段落纯文本
// 入参: p 段落指针, revMode 修订显示模式
// 返回: string 段落纯文本
func docxParagraphPlainTextWithMode(p *WordParagraph, revMode string) string {
	if p == nil {
		return ""
	}
	var sb strings.Builder
	if p.ListLabel != "" {
		sb.WriteString(p.ListLabel)
		if p.ListSuffix == "tab" && !strings.HasSuffix(p.ListLabel, "\t") && !strings.HasSuffix(p.ListLabel, " ") {
			sb.WriteByte(' ')
		}
	}
	if p.MathPara != nil {
		docxEnsureMathNode(p.MathPara)
		mt := p.MathPara.PlainText
		if mt == "" && p.MathPara.node != nil {
			mt = ommlExtractPlainText(p.MathPara.node)
		}
		if mt != "" {
			sb.WriteString(mt)
		}
	}
	var visitRuns func(runs []WordRun)
	visitRuns = func(runs []WordRun) {
		for _, r := range runs {
			if !docxRunVisible(r, revMode) {
				continue
			}
			if r.SDT != nil {
				visitRuns(r.SDT.Runs)
				continue
			}
			if r.Tab || r.PTab != nil {
				sb.WriteByte('\t')
			}
			if r.Text != "" {
				sb.WriteString(r.Text)
			}
			if r.Math != nil {
				docxEnsureMathNode(r.Math)
				mt := r.Math.PlainText
				if mt == "" && r.Math.node != nil {
					mt = ommlExtractPlainText(r.Math.node)
				}
				sb.WriteString(mt)
			}
			if r.Ruby != nil {
				for _, br := range r.Ruby.Base {
					sb.WriteString(br.Text)
				}
			}
			if r.Break || r.PageBreak || r.ColumnBreak {
				sb.WriteByte('\n')
			}
			if r.Shape != nil {
				shapeTxt := docxShapePlainTextWithMode(r.Shape, revMode)
				if shapeTxt != "" {
					if sb.Len() > 0 {
						sb.WriteByte(' ')
					}
					sb.WriteString(shapeTxt)
				}
			}
			if r.VML != nil {
				for _, blks := range r.VML.textBoxes {
					if vt := docxBlocksPlainTextWithMode(blks, revMode); vt != "" {
						if sb.Len() > 0 {
							sb.WriteByte(' ')
						}
						sb.WriteString(vt)
					}
				}
			}
		}
	}
	visitRuns(p.Runs)
	return sb.String()
}

// docxShapePlainTextWithMode 递归汇总形状、组合与画布内全部文本框纯文本
// 入参: sh 形状指针, revMode 修订显示模式
// 返回: string 形状内纯文本
func docxShapePlainTextWithMode(sh *WordShape, revMode string) string {
	if sh == nil {
		return ""
	}
	var sb strings.Builder
	if len(sh.Blocks) > 0 {
		sb.WriteString(docxBlocksPlainTextWithMode(sh.Blocks, revMode))
	} else {
		for i := range sh.Paragraphs {
			if t := docxParagraphPlainTextWithMode(&sh.Paragraphs[i], revMode); t != "" {
				if sb.Len() > 0 {
					sb.WriteByte(' ')
				}
				sb.WriteString(t)
			}
		}
	}
	for _, ch := range sh.Children {
		if ct := docxShapePlainTextWithMode(ch, revMode); ct != "" {
			if sb.Len() > 0 {
				sb.WriteByte(' ')
			}
			sb.WriteString(ct)
		}
	}
	return sb.String()
}

// docxBlocksPlainText 汇总块列表（含嵌套表格）的全部纯文本内容
// 入参: blocks 块列表
// 返回: string 汇总纯文本
func docxBlocksPlainText(blocks []WordBlock) string {
	return docxBlocksPlainTextWithMode(blocks, "")
}

// docxBlocksPlainTextWithMode 按指定修订模式汇总块列表纯文本内容
// 入参: blocks 块列表, revMode 修订显示模式
// 返回: string 汇总纯文本
func docxBlocksPlainTextWithMode(blocks []WordBlock, revMode string) string {
	var sb strings.Builder
	for _, blk := range blocks {
		switch blk.Kind {
		case "paragraph":
			if blk.Paragraph != nil {
				if sb.Len() > 0 {
					sb.WriteByte('\n')
				}
				sb.WriteString(docxParagraphPlainTextWithMode(blk.Paragraph, revMode))
			}
		case "table":
			if blk.Table != nil {
				for _, row := range blk.Table.Rows {
					if sb.Len() > 0 {
						sb.WriteByte('\n')
					}
					firstCell := true
					for _, cell := range row.Cells {
						if cell.VMergeContinue {
							continue
						}
						if !firstCell {
							sb.WriteByte('\t')
						}
						firstCell = false
						sb.WriteString(strings.ReplaceAll(docxBlocksPlainTextWithMode(cell.Blocks, revMode), "\n", " "))
					}
				}
			}
		case "sdt":
			if blk.SDT != nil && len(blk.SDT.Blocks) > 0 {
				if st := docxBlocksPlainTextWithMode(blk.SDT.Blocks, revMode); st != "" {
					if sb.Len() > 0 {
						sb.WriteByte('\n')
					}
					sb.WriteString(st)
				}
			}
		case "altChunk":
			if blk.AltChunk != nil && len(blk.AltChunk.Blocks) > 0 {
				if st := docxBlocksPlainTextWithMode(blk.AltChunk.Blocks, revMode); st != "" {
					if sb.Len() > 0 {
						sb.WriteByte('\n')
					}
					sb.WriteString(st)
				}
			}
		}
	}
	return sb.String()
}

// docxBuildOutlineTree 将扁平大纲锚点序列构建为层级嵌套的OutlineItem目录树
// 入参: marks 大纲锚点切片
// 返回: []OutlineItem 顶层目录节点列表
func docxBuildOutlineTree(marks []docxOutlineMark) []OutlineItem {
	if len(marks) == 0 {
		return nil
	}
	type buildNode struct {
		item     OutlineItem
		children []*buildNode
	}
	var rootNodes []*buildNode
	var stack []*buildNode
	for _, m := range marks {
		title := strings.TrimSpace(m.title)
		if title == "" {
			continue
		}
		bn := &buildNode{
			item: OutlineItem{
				Title: title,
				Level: m.level,
				Page:  m.page,
				Top:   m.top,
			},
		}
		for len(stack) > 0 && stack[len(stack)-1].item.Level >= m.level {
			stack = stack[:len(stack)-1]
		}
		if len(stack) == 0 {
			rootNodes = append(rootNodes, bn)
		} else {
			parent := stack[len(stack)-1]
			parent.children = append(parent.children, bn)
		}
		stack = append(stack, bn)
	}
	var materialize func(nodes []*buildNode) []OutlineItem
	materialize = func(nodes []*buildNode) []OutlineItem {
		if len(nodes) == 0 {
			return nil
		}
		out := make([]OutlineItem, len(nodes))
		for i, n := range nodes {
			out[i] = n.item
			if len(n.children) > 0 {
				out[i].Children = materialize(n.children)
			}
		}
		return out
	}
	return materialize(rootNodes)
}

// docxRectPath 构造单矩形闭合矢量路径
// 入参: r 目标矩形
// 返回: gfxgo.Path 矩形路径
func docxRectPath(r gfxgo.Rect) gfxgo.Path {
	var pb gfxgo.PathBuilder
	pb.AddRect(r)
	return pb.Build()
}

// docxLinePath 构造单线段矢量路径
// 入参: x0 起点横坐标, y0 起点纵坐标, x1 终点横坐标, y1 终点纵坐标
// 返回: gfxgo.Path 线段路径
func docxLinePath(x0, y0, x1, y1 float64) gfxgo.Path {
	var pb gfxgo.PathBuilder
	pb.MoveTo(gfxgo.Pt(x0, y0))
	pb.LineTo(gfxgo.Pt(x1, y1))
	return pb.Build()
}

// docxTranslateElementsWithHook 对场景元素列表施加统一二维平移并通知Text与Path拷贝映射（嵌套Group内部仅平移最外层矩阵避免双重平移）
// 入参: elems 场景元素列表, dx 水平偏移量, dy 垂直偏移量, onText Text拷贝回调, onPath Path拷贝回调
// 返回: []SceneElement 平移后场景元素列表
func docxTranslateElementsWithHook(elems []SceneElement, dx, dy float64, onText func(oldT, newT *SceneText, tdx, tdy float64), onPath func(oldP, newP *ScenePath)) []SceneElement {
	if len(elems) == 0 {
		return nil
	}
	out := make([]SceneElement, len(elems))
	tm := gfxgo.Translate(dx, dy)
	groupDepth := 0
	for i, el := range elems {
		switch el.Kind {
		case SceneElementText:
			if el.Text != nil {
				cp := *el.Text
				tdx, tdy := 0.0, 0.0
				if groupDepth == 0 {
					if cp.Matrix.IsZero() || cp.Matrix.IsIdentity() {
						cp.X += dx
						cp.Y += dy
						cp.Baseline += dy
					} else {
						cp.Matrix = tm.Mul(cp.Matrix)
					}
					tdx, tdy = dx, dy
				}
				newT := &cp
				if onText != nil {
					onText(el.Text, newT, tdx, tdy)
				}
				out[i] = SceneElement{Kind: SceneElementText, Text: newT}
			}
		case SceneElementImage:
			if el.Image != nil {
				cp := *el.Image
				if groupDepth == 0 {
					if cp.Matrix.IsZero() || cp.Matrix.IsIdentity() {
						cp.Bounds = gfxgo.RectXYWH(cp.Bounds.Min.X+dx, cp.Bounds.Min.Y+dy, cp.Bounds.Width(), cp.Bounds.Height())
					} else {
						cp.Matrix = tm.Mul(cp.Matrix)
					}
				}
				out[i] = SceneElement{Kind: SceneElementImage, Image: &cp}
			}
		case SceneElementPath:
			if el.Path != nil {
				cp := *el.Path
				if groupDepth == 0 {
					if cp.Matrix.IsZero() || cp.Matrix.IsIdentity() {
						cp.Matrix = tm
					} else {
						cp.Matrix = tm.Mul(cp.Matrix)
					}
				}
				newP := &cp
				if onPath != nil {
					onPath(el.Path, newP)
				}
				out[i] = SceneElement{Kind: SceneElementPath, Path: newP}
			}
		case SceneElementClipPush:
			if el.Clip != nil {
				cp := *el.Clip
				if groupDepth == 0 {
					if cp.Matrix.IsZero() || cp.Matrix.IsIdentity() {
						cp.Matrix = tm
					} else {
						cp.Matrix = tm.Mul(cp.Matrix)
					}
				}
				out[i] = SceneElement{Kind: SceneElementClipPush, Clip: &cp}
			}
		case SceneElementGroupPush:
			if el.Group != nil {
				cp := *el.Group
				if groupDepth == 0 {
					if cp.Matrix.IsZero() || cp.Matrix.IsIdentity() {
						cp.Matrix = tm
					} else {
						cp.Matrix = tm.Mul(cp.Matrix)
					}
				}
				out[i] = SceneElement{Kind: SceneElementGroupPush, Group: &cp}
			} else {
				out[i] = el
			}
			groupDepth++
		case SceneElementGroupPop:
			if groupDepth > 0 {
				groupDepth--
			}
			out[i] = el
		default:
			out[i] = el
		}
	}
	return out
}

// docxSplitRunsNewlines 将包含换行符的文本Run拆分为多段保留原样式的Run并插入软换行Break标记
// 入参: runs 待展开换行符的Run切片
// 返回: []WordRun 展开后的Run切片
func docxSplitRunsNewlines(runs []WordRun) []WordRun {
	need := false
	for _, r := range runs {
		if strings.ContainsAny(r.Text, "\r\n") {
			need = true
			break
		}
	}
	if !need {
		return runs
	}
	out := make([]WordRun, 0, len(runs)+4)
	for _, r := range runs {
		if !strings.ContainsAny(r.Text, "\r\n") {
			out = append(out, r)
			continue
		}
		norm := strings.ReplaceAll(strings.ReplaceAll(r.Text, "\r\n", "\n"), "\r", "\n")
		parts := strings.Split(norm, "\n")
		for pi, part := range parts {
			seg := r
			seg.Text = part
			if pi > 0 {
				seg.Tab = false
				seg.PTab = nil
				seg.Image = nil
				seg.Shape = nil
				seg.Math = nil
				seg.Ruby = nil
				seg.Chart = nil
				seg.SmartArt = nil
				seg.VML = nil
				seg.SDT = nil
				seg.FormField = nil
				seg.FootnoteID = 0
				seg.EndnoteID = 0
				seg.BookmarkNames = nil
			}
			if pi < len(parts)-1 {
				seg.Break = true
			}
			out = append(out, seg)
		}
	}
	return out
}

// docxReplaceShapeText 递归替换形状、文本框、子SmartArt及其所有嵌套子形状内的占位符
// 入参: sh 形状指针, keys 排序后的占位符键列表, replacements 占位符替换映射表
// 返回: int 实际替换次数
func docxReplaceShapeText(sh *WordShape, keys []string, replacements map[string]string) int {
	if sh == nil {
		return 0
	}
	total := 0
	if len(sh.Blocks) > 0 {
		total += docxReplaceBlocksText(sh.Blocks, keys, replacements)
		if len(sh.Paragraphs) > 0 {
			var synced []WordParagraph
			for _, blk := range sh.Blocks {
				if blk.Kind == "paragraph" && blk.Paragraph != nil {
					synced = append(synced, *blk.Paragraph)
				}
			}
			sh.Paragraphs = synced
		}
	} else {
		for j := range sh.Paragraphs {
			total += docxReplaceParagraphText(&sh.Paragraphs[j], keys, replacements)
		}
	}
	for _, sa := range sh.ChildSmartArts {
		if sa != nil && sa.Parts != nil {
			total += replaceSmartArtText(sa.Parts, replacements)
		}
	}
	for _, ch := range sh.Children {
		total += docxReplaceShapeText(ch, keys, replacements)
	}
	return total
}

// docxIsFunctionalEmptyRun 判断空文本Run是否携带功能性元数据而不可被清理删除
// 入参: r 待检查Run
// 返回: bool true表示具备功能性语义不可删除
func docxIsFunctionalEmptyRun(r WordRun) bool {
	return r.FootnoteID != 0 || r.EndnoteID != 0 || r.IsFootnoteRef || r.IsEndnoteRef || len(r.BookmarkNames) > 0 || r.Control != nil || r.SignatureLine != nil || r.FieldInstr != "" || r.tocFieldRole != "" || len(r.CommentIDs) > 0 || len(r.MoveRanges) > 0 || len(r.PermRanges) > 0 || r.DeletedFieldInstr || len(r.IfTrueRuns) > 0 || len(r.IfFalseRuns) > 0
}

// docxReplaceParagraphText 在单个段落内执行跨Run安全占位符替换（支持\n转软换行、SmartArt与VML文本框）并返回替换次数
// 入参: p 段落指针, keys 排序后的占位符键列表, replacements 占位符替换映射表
// 返回: int 实际替换次数
func docxReplaceParagraphText(p *WordParagraph, keys []string, replacements map[string]string) int {
	if p == nil || len(p.Runs) == 0 || len(keys) == 0 {
		return 0
	}
	total := 0
	isTextRun := func(r WordRun) bool {
		return !r.Tab && r.PTab == nil && !r.Break && !r.PageBreak && !r.ColumnBreak && r.Image == nil && r.Shape == nil && r.Math == nil && r.Ruby == nil && r.Chart == nil && r.SmartArt == nil && r.VML == nil && r.SDT == nil && r.FormField == nil && r.Control == nil && r.SignatureLine == nil && !r.IsFootnoteRef && !r.IsEndnoteRef && r.tocFieldRole == ""
	}
	for i := range p.Runs {
		if p.Runs[i].SDT != nil {
			tmp := &WordParagraph{Runs: p.Runs[i].SDT.Runs}
			total += docxReplaceParagraphText(tmp, keys, replacements)
			p.Runs[i].SDT.Runs = tmp.Runs
		}
		if p.Runs[i].Shape != nil {
			total += docxReplaceShapeText(p.Runs[i].Shape, keys, replacements)
		}
		if p.Runs[i].SmartArt != nil && p.Runs[i].SmartArt.Parts != nil {
			total += replaceSmartArtText(p.Runs[i].SmartArt.Parts, replacements)
		}
		if p.Runs[i].VML != nil {
			for k, blks := range p.Runs[i].VML.textBoxes {
				total += docxReplaceBlocksText(blks, keys, replacements)
				p.Runs[i].VML.textBoxes[k] = blks
			}
		}
	}
	idx := 0
	spanReplaced := 0
	for idx < len(p.Runs) {
		if !isTextRun(p.Runs[idx]) {
			idx++
			continue
		}
		segStart := idx
		for idx < len(p.Runs) && isTextRun(p.Runs[idx]) {
			idx++
		}
		segEnd := idx
		spanReplaced += docxReplaceRunSpan(p.Runs[segStart:segEnd], keys, replacements)
	}
	total += spanReplaced
	if spanReplaced > 0 {
		p.Runs = docxSplitRunsNewlines(p.Runs)
		cleaned := p.Runs[:0]
		for _, r := range p.Runs {
			if isTextRun(r) && r.Text == "" && !docxIsFunctionalEmptyRun(r) {
				continue
			}
			cleaned = append(cleaned, r)
		}
		p.Runs = cleaned
	}
	return total
}

// docxReplaceRunSpan 在连续纯文本Run切片上执行跨Run占位符替换并保留首个命中Run样式
// 入参: runs 连续文本Run切片, keys 排序后的占位符键列表, replacements 占位符替换映射表
// 返回: int 实际替换次数
func docxReplaceRunSpan(runs []WordRun, keys []string, replacements map[string]string) int {
	if len(runs) == 0 {
		return 0
	}
	count := 0
	searchFrom := 0
	for {
		var sb strings.Builder
		starts := make([]int, len(runs))
		ends := make([]int, len(runs))
		for i, r := range runs {
			starts[i] = sb.Len()
			sb.WriteString(r.Text)
			ends[i] = sb.Len()
		}
		joined := sb.String()
		if searchFrom >= len(joined) {
			break
		}
		bestPos := -1
		bestKey := ""
		for _, k := range keys {
			pos := strings.Index(joined[searchFrom:], k)
			if pos < 0 {
				continue
			}
			absPos := searchFrom + pos
			if bestPos < 0 || absPos < bestPos || (absPos == bestPos && len(k) > len(bestKey)) {
				bestPos = absPos
				bestKey = k
			}
		}
		if bestPos < 0 {
			break
		}
		val := replacements[bestKey]
		matchEnd := bestPos + len(bestKey)
		firstRun := -1
		for i := range runs {
			if ends[i] <= bestPos {
				continue
			}
			if starts[i] >= matchEnd {
				break
			}
			if firstRun < 0 {
				firstRun = i
				prefix := runs[i].Text[:bestPos-starts[i]]
				suffix := ""
				if ends[i] > matchEnd {
					suffix = runs[i].Text[matchEnd-starts[i]:]
				}
				runs[i].Text = prefix + val + suffix
			} else if ends[i] <= matchEnd {
				runs[i].Text = ""
			} else {
				runs[i].Text = runs[i].Text[matchEnd-starts[i]:]
			}
		}
		count++
		searchFrom = bestPos + len(val)
	}
	return count
}

// docxReplaceBlocksText 递归替换块列表及其嵌套表格单元格与SDT内的全部模板占位符
// 入参: blocks 块列表, keys 排序后的占位符键列表, replacements 占位符替换映射表
// 返回: int 实际替换次数
func docxReplaceBlocksText(blocks []WordBlock, keys []string, replacements map[string]string) int {
	total := 0
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			total += docxReplaceParagraphText(blocks[i].Paragraph, keys, replacements)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					total += docxReplaceBlocksText(blocks[i].Table.Rows[ri].Cells[ci].Blocks, keys, replacements)
				}
			}
		}
		if blocks[i].SDT != nil {
			total += docxReplaceBlocksText(blocks[i].SDT.Blocks, keys, replacements)
		}
	}
	return total
}

// docxComputeTableRowSpans 根据vMerge续接标记精确计算表格所有起始单元格的RowSpan并同步合并底边框
// 入参: tbl 表格指针
func docxComputeTableRowSpans(tbl *WordTable) {
	if tbl == nil || len(tbl.Rows) == 0 {
		return
	}
	type cellRef struct {
		rowIdx  int
		cellIdx int
	}
	active := make(map[int]cellRef)
	for ri := range tbl.Rows {
		col := tbl.Rows[ri].GridBefore
		seenOrigin := make(map[cellRef]bool)
		for ci := range tbl.Rows[ri].Cells {
			cell := &tbl.Rows[ri].Cells[ci]
			span := cell.ColSpan
			if span < 1 {
				span = 1
				cell.ColSpan = 1
			}
			if cell.VMergeContinue {
				if ref, ok := active[col]; ok {
					origin := &tbl.Rows[ref.rowIdx].Cells[ref.cellIdx]
					if !seenOrigin[ref] {
						seenOrigin[ref] = true
						origin.RowSpan++
					}
					if cell.borderSpecs[2].set {
						origin.Borders[2] = cell.Borders[2]
						origin.BorderStyles[2] = cell.BorderStyles[2]
						origin.borderSpecs[2] = cell.borderSpecs[2]
					}
				}
			} else {
				cell.RowSpan = 1
				for c := col; c < col+span; c++ {
					active[c] = cellRef{rowIdx: ri, cellIdx: ci}
				}
			}
			col += span
		}
	}
}

// docxClampGridCount 对gridSpan/gridBefore/gridAfter计数施加合理物理上限以防畸形XML触发OOM
// 入参: v 原始解析整数, limit 上限
// 返回: int 钳制后的合法非负整数
func docxClampGridCount(v, limit int) int {
	if v <= 0 {
		return 0
	}
	if limit <= 0 || limit > docxMaxTableGridCols {
		limit = docxMaxTableGridCols
	}
	if v > limit {
		return limit
	}
	return v
}

// docxResolveTableSharedBorders 按ECMA-376规范17.4.40对共享单元格边框执行优先级冲突仲裁（兼容跨行合并单元格）
// 入参: tbl 表格指针
func docxResolveTableSharedBorders(tbl *WordTable) {
	if tbl == nil || len(tbl.Rows) == 0 || tbl.CellSpacing > 0 {
		return
	}
	numRows := len(tbl.Rows)
	type gridSlot struct {
		cell   *WordTableCell
		origin *WordTableCell
	}
	maxCols := min(len(tbl.ColWidths), docxMaxTableGridCols)
	for _, row := range tbl.Rows {
		c := docxClampGridCount(row.GridBefore, docxMaxTableGridCols)
		for _, cell := range row.Cells {
			c += max(docxClampGridCount(cell.ColSpan, docxMaxTableGridCols), 1)
			if c >= docxMaxTableGridCols {
				c = docxMaxTableGridCols
				break
			}
		}
		c += docxClampGridCount(row.GridAfter, docxMaxTableGridCols)
		if c > docxMaxTableGridCols {
			c = docxMaxTableGridCols
		}
		if c > maxCols {
			maxCols = c
		}
	}
	if maxCols == 0 || int64(numRows)*int64(maxCols) > 4000000 {
		return
	}
	grid := make([][]gridSlot, numRows)
	activeOrigin := make([]*WordTableCell, maxCols)
	for ri := range tbl.Rows {
		grid[ri] = make([]gridSlot, maxCols)
		col := tbl.Rows[ri].GridBefore
		for ci := range tbl.Rows[ri].Cells {
			cell := &tbl.Rows[ri].Cells[ci]
			span := max(cell.ColSpan, 1)
			var orig *WordTableCell
			if cell.VMergeContinue && col < maxCols && activeOrigin[col] != nil {
				orig = activeOrigin[col]
			} else {
				orig = cell
				for k := 0; k < span && col+k < maxCols; k++ {
					activeOrigin[col+k] = cell
				}
			}
			for k := 0; k < span && col+k < maxCols; k++ {
				grid[ri][col+k] = gridSlot{cell: cell, origin: orig}
			}
			col += span
		}
	}
	applySide := func(target *WordTableCell, side int, win docxBorderSpec) {
		target.borderSpecs[side] = win
		if win.set && !win.none {
			target.Borders[side] = win.stroke
			target.BorderStyles[side] = win.style
		} else {
			target.Borders[side] = nil
			target.BorderStyles[side] = ""
		}
	}
	for ri := 0; ri < numRows; ri++ {
		for c := 0; c < maxCols-1; c++ {
			sa, sb := grid[ri][c], grid[ri][c+1]
			if sa.origin == nil || sb.origin == nil || sa.origin == sb.origin {
				continue
			}
			specA := sa.cell.borderSpecs[1]
			if !specA.set {
				specA = sa.origin.borderSpecs[1]
			}
			specB := sb.cell.borderSpecs[3]
			if !specB.set {
				specB = sb.origin.borderSpecs[3]
			}
			win := docxResolveBorderConflict(specA, specB)
			applySide(sa.cell, 1, win)
			applySide(sb.cell, 3, win)
			if sa.origin != sa.cell && sa.origin.borderSpecs[1].rawSz < win.rawSz {
				applySide(sa.origin, 1, win)
			}
			if sb.origin != sb.cell && sb.origin.borderSpecs[3].rawSz < win.rawSz {
				applySide(sb.origin, 3, win)
			}
		}
	}
	for ri := 0; ri < numRows-1; ri++ {
		for c := 0; c < maxCols; c++ {
			sa, sb := grid[ri][c], grid[ri+1][c]
			if sa.origin == nil || sb.origin == nil || sa.origin == sb.origin || sb.cell.VMergeContinue {
				continue
			}
			specA := sa.cell.borderSpecs[2]
			if !specA.set {
				specA = sa.origin.borderSpecs[2]
			}
			win := docxResolveBorderConflict(specA, sb.cell.borderSpecs[0])
			applySide(sa.cell, 2, win)
			applySide(sa.origin, 2, win)
			applySide(sb.cell, 0, win)
		}
	}
}

// docxCloneBlocksWithFields 浅克隆块结构并将所有文本Run中的页码域替换为当前页实值
// 入参: blocks 块列表, pageNum 当前页码, totalPages 总页数
// 返回: []WordBlock 替换后块列表副本
func docxCloneBlocksWithFields(blocks []WordBlock, pageNum, totalPages int) []WordBlock {
	out := make([]WordBlock, len(blocks))
	for i, blk := range blocks {
		out[i].Kind = blk.Kind
		if blk.Paragraph != nil {
			cp := *blk.Paragraph
			cp.Runs = make([]WordRun, len(blk.Paragraph.Runs))
			for j, r := range blk.Paragraph.Runs {
				r.Text = docxReplaceFieldTokens(r.Text, pageNum, totalPages)
				cp.Runs[j] = r
			}
			out[i].Paragraph = &cp
		}
		if blk.Table != nil {
			ct := *blk.Table
			ct.Rows = make([]WordTableRow, len(blk.Table.Rows))
			for ri, row := range blk.Table.Rows {
				row.Cells = make([]WordTableCell, len(blk.Table.Rows[ri].Cells))
				for ci, cell := range blk.Table.Rows[ri].Cells {
					cell.Blocks = docxCloneBlocksWithFields(cell.Blocks, pageNum, totalPages)
					row.Cells[ci] = cell
				}
				ct.Rows[ri] = row
			}
			out[i].Table = &ct
		}
	}
	return out
}

// docxCollectParagraphFloats 提取段落中所有非行内的浮动图片、形状、图表、SmartArt与VML对象及所属Run索引
// 入参: p 段落指针
// 返回: []docxFloatObj 浮动对象列表
func docxCollectParagraphFloats(p *WordParagraph) []docxFloatObj {
	if p == nil {
		return nil
	}
	var floats []docxFloatObj
	var visit func(runs []WordRun, baseIdx int)
	visit = func(runs []WordRun, baseIdx int) {
		for ri, r := range runs {
			if r.Hidden {
				continue
			}
			useIdx := ri
			if baseIdx >= 0 {
				useIdx = baseIdx
			}
			if r.SDT != nil {
				visit(r.SDT.Runs, useIdx)
				continue
			}
			if r.Image != nil && !r.Image.Inline {
				floats = append(floats, docxFloatObj{runIdx: useIdx, image: r.Image})
			}
			if r.Shape != nil && !r.Shape.Inline {
				floats = append(floats, docxFloatObj{runIdx: useIdx, shape: r.Shape})
			}
			if r.Chart != nil && !r.Chart.Inline {
				floats = append(floats, docxFloatObj{runIdx: useIdx, chart: r.Chart})
			}
			if r.SmartArt != nil && !r.SmartArt.Inline {
				floats = append(floats, docxFloatObj{runIdx: useIdx, smartArt: r.SmartArt})
			}
			if r.VML != nil && !r.VML.Inline {
				floats = append(floats, docxFloatObj{runIdx: useIdx, vml: r.VML})
			}
		}
	}
	visit(p.Runs, -1)
	return floats
}

// docxAlgNameFromSid 将WordprocessingML的cryptAlgorithmSid数值映射为标准摘要算法名
// 入参: sid 加密算法编号
// 返回: string 摘要算法名称
func docxAlgNameFromSid(sid int) string {
	switch sid {
	case 3:
		return "MD5"
	case 4:
		return "SHA-1"
	case 12:
		return "SHA-256"
	case 13:
		return "SHA-384"
	case 14:
		return "SHA-512"
	default:
		return ""
	}
}

// docxParseProtectionHash 解析documentProtection或writeProtection上的哈希与盐值属性
// 入参: sc XML扫描器
// 返回: ProtectionHash 保护哈希配置
func docxParseProtectionHash(sc *xmlScanner) ProtectionHash {
	var ph ProtectionHash
	if alg := strings.TrimSpace(sc.attrValue("algorithmName")); alg != "" {
		ph.Algorithm = alg
	} else if sid, ok := parseIntBytes(attrOrEmpty(sc, "cryptAlgorithmSid")); ok {
		ph.Algorithm = docxAlgNameFromSid(int(sid))
	}
	if spin, ok := parseIntBytes(attrOrEmpty(sc, "cryptSpinCount")); ok && spin > 0 {
		ph.SpinCount = int(spin)
	} else if spin, ok := parseIntBytes(attrOrEmpty(sc, "spinCount")); ok && spin > 0 {
		ph.SpinCount = int(spin)
	}
	hStr := sc.attrValue("hash")
	if hStr == "" {
		hStr = sc.attrValue("hashValue")
	}
	if hStr != "" {
		if b, err := base64.StdEncoding.DecodeString(strings.TrimSpace(hStr)); err == nil {
			ph.Hash = b
		}
	}
	sStr := sc.attrValue("salt")
	if sStr == "" {
		sStr = sc.attrValue("saltValue")
	}
	if sStr != "" {
		if b, err := base64.StdEncoding.DecodeString(strings.TrimSpace(sStr)); err == nil {
			ph.Salt = b
		}
	}
	return ph
}

// docxAppendUniqueInt 向整数切片追加唯一元素
// 入参: list 整数切片, v 待追加元素
// 返回: []int 追加去重后切片
func docxAppendUniqueInt(list []int, v int) []int {
	for _, x := range list {
		if x == v {
			return list
		}
	}
	return append(list, v)
}

// docxRemoveInt 从整数切片中删除指定值
// 入参: list 整数切片, v 待移除元素
// 返回: []int 移除后切片
func docxRemoveInt(list []int, v int) []int {
	out := list[:0]
	for _, x := range list {
		if x != v {
			out = append(out, x)
		}
	}
	return out
}

// docxStripCommentIDsFromShape 递归移除形状及其子形状文本框内的指定批注ID
// 入参: sh 形状指针, id 待移除批注编号
func docxStripCommentIDsFromShape(sh *WordShape, id int) {
	if sh == nil {
		return
	}
	docxStripCommentIDsFromBlocks(sh.Blocks, id)
	for i := range sh.Paragraphs {
		sh.Paragraphs[i].CommentIDs = docxRemoveInt(sh.Paragraphs[i].CommentIDs, id)
		for j := range sh.Paragraphs[i].Runs {
			sh.Paragraphs[i].Runs[j].CommentIDs = docxRemoveInt(sh.Paragraphs[i].Runs[j].CommentIDs, id)
		}
	}
	for _, ch := range sh.Children {
		docxStripCommentIDsFromShape(ch, id)
	}
}

// docxStripCommentIDsFromBlocks 递归移除块列表及其表格单元格与SDT中对指定批注ID的引用
// 入参: blocks 块列表, id 待移除批注编号
func docxStripCommentIDsFromBlocks(blocks []WordBlock, id int) {
	var stripRuns func(runs []WordRun)
	stripRuns = func(runs []WordRun) {
		for j := range runs {
			runs[j].CommentIDs = docxRemoveInt(runs[j].CommentIDs, id)
			if runs[j].Shape != nil {
				docxStripCommentIDsFromShape(runs[j].Shape, id)
			}
			if runs[j].SDT != nil {
				stripRuns(runs[j].SDT.Runs)
			}
		}
	}
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			p := blocks[i].Paragraph
			p.CommentIDs = docxRemoveInt(p.CommentIDs, id)
			stripRuns(p.Runs)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					docxStripCommentIDsFromBlocks(blocks[i].Table.Rows[ri].Cells[ci].Blocks, id)
				}
			}
		}
		if blocks[i].SDT != nil {
			docxStripCommentIDsFromBlocks(blocks[i].SDT.Blocks, id)
		}
	}
}

// docxReplaceShapeImage 递归将形状、文本框及其子形状中的文本占位符原地替换为内嵌图片
// 入参: sh 形状指针, placeholder 占位符文本, img 目标内嵌图片
// 返回: int 实际替换次数
func docxReplaceShapeImage(sh *WordShape, placeholder string, img WordImage) int {
	if sh == nil {
		return 0
	}
	total := 0
	if len(sh.Blocks) > 0 {
		total += docxReplaceBlocksImage(sh.Blocks, placeholder, img)
	}
	for i := range sh.Paragraphs {
		total += docxReplaceParagraphImage(&sh.Paragraphs[i], placeholder, img)
	}
	for _, ch := range sh.Children {
		total += docxReplaceShapeImage(ch, placeholder, img)
	}
	return total
}

// docxReplaceParagraphImage 在单个段落内跨Run查找文本占位符并原地替换为内嵌图片Run
// 入参: p 段落指针, placeholder 占位符文本, img 目标内嵌图片
// 返回: int 实际替换次数
func docxReplaceParagraphImage(p *WordParagraph, placeholder string, img WordImage) int {
	if p == nil || placeholder == "" || len(p.Runs) == 0 {
		return 0
	}
	total := 0
	isTextRun := func(r WordRun) bool {
		return !r.Tab && r.PTab == nil && !r.Break && !r.PageBreak && !r.ColumnBreak && r.Image == nil && r.Shape == nil && r.Math == nil && r.Ruby == nil && r.Chart == nil && r.SmartArt == nil && r.VML == nil && r.SDT == nil
	}
	for i := range p.Runs {
		if p.Runs[i].SDT != nil {
			tmp := &WordParagraph{Runs: p.Runs[i].SDT.Runs}
			total += docxReplaceParagraphImage(tmp, placeholder, img)
			p.Runs[i].SDT.Runs = tmp.Runs
		}
		if p.Runs[i].Shape != nil {
			total += docxReplaceShapeImage(p.Runs[i].Shape, placeholder, img)
		}
		if p.Runs[i].VML != nil {
			for k, blks := range p.Runs[i].VML.textBoxes {
				total += docxReplaceBlocksImage(blks, placeholder, img)
				p.Runs[i].VML.textBoxes[k] = blks
			}
		}
	}
	out := make([]WordRun, 0, len(p.Runs))
	for idx := 0; idx < len(p.Runs); {
		if !isTextRun(p.Runs[idx]) {
			out = append(out, p.Runs[idx])
			idx++
			continue
		}
		segStart := idx
		for idx < len(p.Runs) && isTextRun(p.Runs[idx]) {
			idx++
		}
		seg := p.Runs[segStart:idx]
		var sb strings.Builder
		starts := make([]int, len(seg))
		ends := make([]int, len(seg))
		for i, r := range seg {
			starts[i] = sb.Len()
			sb.WriteString(r.Text)
			ends[i] = sb.Len()
		}
		joined := sb.String()
		if !strings.Contains(joined, placeholder) {
			out = append(out, seg...)
			continue
		}
		emitSlice := func(from, to int) {
			if to <= from {
				return
			}
			for i, r := range seg {
				if ends[i] <= from {
					continue
				}
				if starts[i] >= to {
					break
				}
				lo := max(from, starts[i]) - starts[i]
				hi := min(to, ends[i]) - starts[i]
				if hi > lo {
					cp := r
					cp.Text = r.Text[lo:hi]
					out = append(out, cp)
				}
			}
		}
		cursor := 0
		for cursor < len(joined) {
			pos := strings.Index(joined[cursor:], placeholder)
			if pos < 0 {
				emitSlice(cursor, len(joined))
				break
			}
			absPos := cursor + pos
			emitSlice(cursor, absPos)
			icp := img
			icp.Inline = true
			out = append(out, WordRun{Image: &icp})
			total++
			cursor = absPos + len(placeholder)
		}
	}
	p.Runs = out
	return total
}

// docxReplaceBlocksImage 递归替换块列表及嵌套表格单元格与SDT中的文本占位符为内嵌图片
// 入参: blocks 块列表, placeholder 占位符文本, img 目标内嵌图片
// 返回: int 实际替换次数
func docxReplaceBlocksImage(blocks []WordBlock, placeholder string, img WordImage) int {
	total := 0
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			total += docxReplaceParagraphImage(blocks[i].Paragraph, placeholder, img)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					total += docxReplaceBlocksImage(blocks[i].Table.Rows[ri].Cells[ci].Blocks, placeholder, img)
				}
			}
		}
		if blocks[i].SDT != nil {
			total += docxReplaceBlocksImage(blocks[i].SDT.Blocks, placeholder, img)
		}
	}
	return total
}

// docxRectsOverlap 判断两个轴对齐矩形是否发生实质性重叠
// 入参: a 首个矩形, b 第二个矩形
// 返回: bool 是否重叠
func docxRectsOverlap(a, b gfxgo.Rect) bool {
	return a.Min.X < b.Max.X-0.5 && a.Max.X > b.Min.X+0.5 && a.Min.Y < b.Max.Y-0.5 && a.Max.Y > b.Min.Y+0.5
}

// docxSubtractSpan 从可用水平区间集合中剔除单个阻塞区间并保留不小于minW的子区间
// 入参: spans 原始可用区间切片, block 待剔除阻塞区间, minW 最小保留宽度
// 返回: []docxHorizSpan 剔除后剩余可用区间切片
func docxSubtractSpan(spans []docxHorizSpan, block docxHorizSpan, minW float64) []docxHorizSpan {
	if block.R <= block.L {
		return spans
	}
	out := make([]docxHorizSpan, 0, len(spans)+1)
	for _, s := range spans {
		if block.R <= s.L+0.25 || block.L >= s.R-0.25 {
			if s.R-s.L >= minW {
				out = append(out, s)
			}
			continue
		}
		if block.L > s.L+minW {
			out = append(out, docxHorizSpan{L: s.L, R: block.L})
		}
		if s.R > block.R+minW {
			out = append(out, docxHorizSpan{L: block.R, R: s.R})
		}
	}
	return out
}

// docxMergeHorizSpans 按左边界排序并合并重叠或相邻的水平区间
// 入参: spans 水平区间切片
// 返回: []docxHorizSpan 合并排序后的区间切片
func docxMergeHorizSpans(spans []docxHorizSpan) []docxHorizSpan {
	if len(spans) <= 1 {
		return spans
	}
	sort.Slice(spans, func(i, j int) bool {
		return spans[i].L < spans[j].L
	})
	out := []docxHorizSpan{spans[0]}
	for i := 1; i < len(spans); i++ {
		last := &out[len(out)-1]
		if spans[i].L <= last.R+0.25 {
			if spans[i].R > last.R {
				last.R = spans[i].R
			}
		} else {
			out = append(out, spans[i])
		}
	}
	return out
}

// docxIsHangingPunctRune 判断码点是否允许作为行尾悬挂标点轻度溢出右边界
// 入参: r Unicode码点
// 返回: bool 是否允许行尾悬挂
func docxIsHangingPunctRune(r rune) bool {
	switch r {
	case '，', '。', '、', '；', '：', '！', '？', '）', '」', '』', '”', '’', '》', '】', '〕', '〉', '｝', '］', '．', '〗', '〙', '〛', '〞', ',', '.', ';', ':', '!', '?':
		return true
	}
	return false
}

// docxFirstLastRune 返回非空字符串的首个与最后一个Unicode码点
// 入参: s 目标字符串
// 返回: rune 首码点, rune 末码点
func docxFirstLastRune(s string) (rune, rune) {
	if s == "" {
		return 0, 0
	}
	first, _ := utf8.DecodeRuneInString(s)
	last, _ := utf8.DecodeLastRuneInString(s)
	return first, last
}

// docxPairKern 计算相邻两个文本原子间的字符扩展间距、中西文自动字距与连续全角标点压缩增量
// 入参: prev 前一内联原子, cur 当前内联原子, autoDE 是否启用中西文自动间距, autoDN 是否启用中文与数字自动间距, charSpaceCtrl 字符间距压缩控制模式
// 返回: float64 字距调整增量（单位pt）
func docxPairKern(prev, cur docxInlineItem, autoDE, autoDN bool, charSpaceCtrl string) float64 {
	if prev.kind != docxInlineText || cur.kind != docxInlineText || prev.text == "" || cur.text == "" || prev.softHyphen || cur.softHyphen {
		return 0
	}
	if prev.fitGroup > 0 && prev.fitGroup == cur.fitGroup {
		return 0
	}
	extra := 0.0
	if prev.run.CharSpacing != 0 && len(prev.glyphs) > 0 && len(cur.glyphs) > 0 {
		extra += prev.run.CharSpacing
	}
	if prev.isSpace || cur.isSpace {
		return extra
	}
	_, prevLast := docxFirstLastRune(prev.text)
	curFirst, _ := docxFirstLastRune(cur.text)
	sz := cur.fontSize
	if sz <= 0 {
		sz = prev.fontSize
	}
	return extra + cjkLatinAutoSpace(prevLast, curFirst, sz, autoDE, autoDN) - cjkPunctCompressionWithMode(prevLast, curFirst, sz, charSpaceCtrl)
}

// docxSameFrame 判断两个常规图文框定位与环绕配置是否一致以决定是否合框排版
// 入参: a 首个图文框指针, b 第二个图文框指针
// 返回: bool 两者是否可合并为同一图文框
func docxSameFrame(a, b *WordFrame) bool {
	if a == nil || b == nil {
		return false
	}
	return *a == *b
}

// docxIsCombiningMarkRune 判断Unicode码点是否属于不可与基字符拆开的组合附标或泰文附着音符
// 入参: r Unicode码点
// 返回: bool 是否为组合附标
func docxIsCombiningMarkRune(r rune) bool {
	if unicode.Is(unicode.Mn, r) || unicode.Is(unicode.Me, r) {
		return true
	}
	return r == 0x0E31 || (r >= 0x0E34 && r <= 0x0E3A) || (r >= 0x0E47 && r <= 0x0E4E)
}

// docxEnglishHyphenSplitPoints 基于英文音节与词缀规则返回单词可自动断字的升序rune切分位置切片
// 入参: word 待断字西文单词, doNotHyphenateCaps 是否禁止对全大写单词断字
// 返回: []int 可断字前缀rune长度切片
func docxEnglishHyphenSplitPoints(word string, doNotHyphenateCaps bool) []int {
	n := len(word)
	if n < 5 {
		return nil
	}
	allUpper := true
	for i := 0; i < n; i++ {
		b := word[i]
		if b < 'A' || (b > 'Z' && b < 'a') || b > 'z' {
			return nil
		}
		if b >= 'a' && b <= 'z' {
			allUpper = false
		}
	}
	if doNotHyphenateCaps && allUpper {
		return nil
	}
	low := strings.ToLower(word)
	isVowel := func(b byte) bool {
		return b == 'a' || b == 'e' || b == 'i' || b == 'o' || b == 'u' || b == 'y'
	}
	marks := make([]bool, n)
	for _, pref := range docxHyphenPrefixes {
		if n-len(pref) >= 3 && strings.HasPrefix(low, pref) {
			marks[len(pref)] = true
		}
	}
	for _, suff := range docxHyphenSuffixes {
		if n-len(suff) >= 2 && strings.HasSuffix(low, suff) {
			marks[n-len(suff)] = true
		}
	}
	for i := 2; i <= n-2; i++ {
		if !isVowel(low[i-1]) && !isVowel(low[i]) && isVowel(low[i-2]) {
			if !(low[i-1] == 't' && low[i] == 'h') && !(low[i-1] == 'c' && low[i] == 'h') && !(low[i-1] == 's' && low[i] == 'h') && !(low[i-1] == 'p' && low[i] == 'h') && !(low[i-1] == 'w' && low[i] == 'h') {
				marks[i] = true
			}
		} else if isVowel(low[i-1]) && !isVowel(low[i]) && i+1 < n && isVowel(low[i+1]) {
			marks[i] = true
		}
	}
	var pts []int
	for i := 2; i <= n-2; i++ {
		if marks[i] {
			pts = append(pts, i)
		}
	}
	return pts
}

// docxComputeExcludesSpans 根据排除区集合计算单行可用多段水平区间（支持动态最小通道宽、双图夹持汇总推进、bothSides双侧绕排与through凹多边形）
// 入参: excludes 浮动排除区切片, baseL 基础左边界, baseR 基础右边界, y 当前行纵坐标, h 当前行高度, minSpanW 最小有效绕排通道宽度
// 返回: []docxHorizSpan 可用水平区间切片, float64 推进后纵坐标
func docxComputeExcludesSpans(excludes []docxFloatExclude, baseL, baseR, y, h, minSpanW float64) ([]docxHorizSpan, float64) {
	if minSpanW < 8.0 {
		minSpanW = 8.0
	}
	if len(excludes) == 0 || baseR-baseL < minSpanW {
		return []docxHorizSpan{{L: baseL, R: baseR}}, y
	}
	for iter := 0; iter < 32; iter++ {
		spans := []docxHorizSpan{{L: baseL, R: baseR}}
		pushed := false
		for _, ex := range excludes {
			if y+h <= ex.rect.Min.Y+0.5 || y >= ex.rect.Max.Y-0.5 {
				continue
			}
			if ex.wrap == "topAndBottom" {
				ny := ex.rect.Max.Y + 0.5
				if ny <= y {
					ny = y + 0.5
				}
				y = ny
				pushed = true
				break
			}
			if ex.wrap != "square" && ex.wrap != "tight" && ex.wrap != "through" {
				continue
			}
			var blocks []docxHorizSpan
			if len(ex.poly) >= 3 && (ex.wrap == "tight" || ex.wrap == "through") {
				ivs, ok := docxWrapPolygonIntervals(ex.poly, ex.polyBox, y, y+h, ex.wrap == "through")
				if !ok || len(ivs) == 0 {
					continue
				}
				dL, dR := ex.distL, ex.distR
				for _, iv := range ivs {
					blocks = append(blocks, docxHorizSpan{
						L: math.Max(baseL, iv.L-dL),
						R: math.Min(baseR, iv.R+dR),
					})
				}
				blocks = docxMergeHorizSpans(blocks)
			} else {
				blocks = []docxHorizSpan{{L: ex.rect.Min.X, R: ex.rect.Max.X}}
			}
			if len(blocks) == 0 {
				continue
			}
			exMinX := blocks[0].L
			exMaxX := blocks[len(blocks)-1].R
			wt := strings.ToLower(ex.wrapText)
			switch wt {
			case "left":
				var next []docxHorizSpan
				for _, s := range spans {
					if exMinX >= s.L+minSpanW {
						next = append(next, docxHorizSpan{L: s.L, R: math.Min(s.R, exMinX)})
					}
				}
				spans = next
			case "right":
				var next []docxHorizSpan
				for _, s := range spans {
					if s.R >= exMaxX+minSpanW {
						next = append(next, docxHorizSpan{L: math.Max(s.L, exMaxX), R: s.R})
					}
				}
				spans = next
			case "largest":
				cand := spans
				for _, blk := range blocks {
					cand = docxSubtractSpan(cand, blk, minSpanW)
				}
				if len(cand) > 1 {
					best := cand[0]
					for _, s := range cand[1:] {
						if s.R-s.L > best.R-best.L {
							best = s
						}
					}
					spans = []docxHorizSpan{best}
				} else {
					spans = cand
				}
			default:
				for _, blk := range blocks {
					spans = docxSubtractSpan(spans, blk, minSpanW)
				}
			}
			if len(spans) == 0 {
				minPushY := math.Inf(1)
				for _, ex2 := range excludes {
					if ex2.wrap != "topAndBottom" && ex2.wrap != "square" && ex2.wrap != "tight" && ex2.wrap != "through" {
						continue
					}
					if y+h <= ex2.rect.Min.Y+0.5 || y >= ex2.rect.Max.Y-0.5 {
						continue
					}
					if ex2.rect.Max.Y+0.5 > y && ex2.rect.Max.Y+0.5 < minPushY {
						minPushY = ex2.rect.Max.Y + 0.5
					}
				}
				if math.IsInf(minPushY, 1) || minPushY <= y {
					minPushY = math.Max(ex.rect.Max.Y+0.5, y+0.5)
				}
				y = minPushY
				pushed = true
				break
			}
		}
		if !pushed {
			if len(spans) == 0 {
				return []docxHorizSpan{{L: baseL, R: baseR}}, y
			}
			return spans, y
		}
	}
	return []docxHorizSpan{{L: baseL, R: baseR}}, y
}

// docxExtractDropCap 从段落中提取首字、整词或独立整段下沉文本并返回剩余段落
// 入参: p 段落指针, revMode 修订显示模式
// 返回: string 下沉文本, WordRun 样式基准Run, *WordParagraph 剩余正文段落, bool 是否成功提取
func docxExtractDropCap(p *WordParagraph, revMode string) (string, WordRun, *WordParagraph, bool) {
	if p == nil || p.DropCap == nil || p.DropCap.Lines <= 0 {
		return "", WordRun{}, p, false
	}
	var allText strings.Builder
	firstRunIdx := -1
	for ri, r := range p.Runs {
		if !docxRunVisible(r, revMode) || r.Text == "" {
			continue
		}
		if firstRunIdx < 0 {
			firstRunIdx = ri
		}
		allText.WriteString(r.Text)
	}
	if firstRunIdx < 0 {
		return "", WordRun{}, p, false
	}
	full := strings.TrimSpace(allText.String())
	fullRunes := []rune(full)
	hasSpace := strings.ContainsAny(full, " \t\n\r")
	if len(fullRunes) > 0 && len(fullRunes) <= 16 && !hasSpace {
		cp := *p
		cp.Runs = nil
		return full, p.Runs[firstRunIdx], &cp, true
	}
	rs := []rune(p.Runs[firstRunIdx].Text)
	if len(rs) == 0 {
		return "", WordRun{}, p, false
	}
	take := 1
	if !isCJKRune(rs[0]) && (unicode.IsLetter(rs[0]) || unicode.IsDigit(rs[0])) {
		j := 1
		for j < len(rs) && j < 12 && !unicode.IsSpace(rs[j]) && !isCJKRune(rs[j]) {
			j++
		}
		if j < len(rs) && unicode.IsSpace(rs[j]) {
			take = j
		}
	}
	dropText := string(rs[:take])
	restStart := take
	if take > 1 && restStart < len(rs) && rs[restStart] == ' ' {
		restStart++
	}
	cp := *p
	cp.Runs = append([]WordRun(nil), p.Runs...)
	cp.Runs[firstRunIdx].Text = string(rs[restStart:])
	return dropText, p.Runs[firstRunIdx], &cp, false
}

// docxCellEffectivePadding 返回单元格真实有效内边距（绝不覆写显式设置的零边距）
// 入参: cell 表格单元格
// 返回: float64 上内边距, float64 右内边距, float64 下内边距, float64 左内边距
func docxCellEffectivePadding(cell WordTableCell) (top, right, bottom, left float64) {
	top, right, bottom, left = cell.Padding[0], cell.Padding[1], cell.Padding[2], cell.Padding[3]
	if !cell.HasPadding[0] && !cell.HasPadding[1] && !cell.HasPadding[2] && !cell.HasPadding[3] && top == 0 && right == 0 && bottom == 0 && left == 0 {
		return docxDefaultCellPadTB, docxDefaultCellPadLR, docxDefaultCellPadTB, docxDefaultCellPadLR
	}
	return top, right, bottom, left
}

// docxParseWordMath 从已位于<m:oMath>或<m:oMathPara>的xmlScanner捕获RawXML并解析完整WordMath对象
// 入参: sc XML扫描器
// 返回: *WordMath 数学公式对象指针
func docxParseWordMath(sc *xmlScanner) *WordMath {
	if sc == nil || (sc.kind != xmlStart && sc.kind != xmlSelfClose) {
		return nil
	}
	raw := sc.captureElementXML()
	if len(raw) == 0 {
		return nil
	}
	node := parseOMMLBytes(raw)
	if node == nil {
		return nil
	}
	return &WordMath{
		RawXML:    raw,
		PlainText: ommlExtractPlainText(node),
		Display:   node.Kind == ommlKindMathPara,
		Align:     node.JC,
		node:      node,
	}
}

// docxEnsureMathNode 按需从WordMath.RawXML惰性解析内部OMML语法树节点
// 入参: m 数学公式对象指针
func docxEnsureMathNode(m *WordMath) {
	if m != nil && m.node == nil && len(m.RawXML) > 0 {
		m.node = parseOMMLBytes(m.RawXML)
		if m.node != nil && m.PlainText == "" {
			m.PlainText = ommlExtractPlainText(m.node)
		}
	}
}

// docxCloneBoolPtr 深拷贝可选布尔指针
// 入参: v 源布尔指针
// 返回: *bool 深拷贝布尔指针
func docxCloneBoolPtr(v *bool) *bool {
	if v == nil {
		return nil
	}
	cp := *v
	return &cp
}

// docxCloneRevision 深拷贝WordRevision及其变更前旧属性快照
// 入参: rev 源修订指针
// 返回: *WordRevision 深拷贝修订指针
func docxCloneRevision(rev *WordRevision) *WordRevision {
	if rev == nil {
		return nil
	}
	cp := *rev
	if len(rev.PrevGridCols) > 0 {
		cp.PrevGridCols = append([]float64(nil), rev.PrevGridCols...)
	}
	if rev.PrevRun != nil {
		r := docxCloneRun(*rev.PrevRun)
		r.Revision = nil
		r.FormatRevision = nil
		cp.PrevRun = &r
	}
	if rev.PrevParagraph != nil {
		p := docxCloneParagraph(rev.PrevParagraph)
		p.Revision = nil
		cp.PrevParagraph = p
	}
	if rev.PrevSection != nil {
		s := docxCloneSection(rev.PrevSection)
		s.Revision = nil
		cp.PrevSection = s
	}
	if rev.PrevTable != nil {
		t := docxCloneTable(rev.PrevTable)
		t.Revision = nil
		cp.PrevTable = t
	}
	if rev.PrevRow != nil {
		row := docxCloneTableRow(rev.PrevRow)
		row.Revision = nil
		cp.PrevRow = row
	}
	if rev.PrevCell != nil {
		c := docxCloneTableCell(*rev.PrevCell)
		c.Revision = nil
		cp.PrevCell = &c
	}
	return &cp
}

// docxCloneAnchor 深拷贝浮动定位锚点
// 入参: anc 源定位锚点指针
// 返回: *WordAnchor 深拷贝定位锚点指针
func docxCloneAnchor(anc *WordAnchor) *WordAnchor {
	if anc == nil {
		return nil
	}
	cp := *anc
	if len(anc.WrapPolygon) > 0 {
		cp.WrapPolygon = append([]gfxgo.Point(nil), anc.WrapPolygon...)
	}
	return &cp
}

// docxCloneImageEffects 深拷贝图片像素效果结构及其全部颜色/矩阵/布尔指针字段
// 入参: src 源图像效果指针
// 返回: *SceneImageEffects 深拷贝图像效果指针
func docxCloneImageEffects(src *SceneImageEffects) *SceneImageEffects {
	if src == nil {
		return nil
	}
	ce := *src
	ce.ColorFrom = cloneColorPtr(src.ColorFrom)
	ce.ColorTo = cloneColorPtr(src.ColorTo)
	ce.ColorKeyHigh = cloneColorPtr(src.ColorKeyHigh)
	ce.ColorReplace = cloneColorPtr(src.ColorReplace)
	ce.FillOverlayColor = cloneColorPtr(src.FillOverlayColor)
	ce.BlurGrow = docxCloneBoolPtr(src.BlurGrow)
	if src.ColorMatrix != nil {
		cm := *src.ColorMatrix
		ce.ColorMatrix = &cm
	}
	return &ce
}

// docxCloneImage 深拷贝WordImage对象
// 入参: im 源图片指针
// 返回: *WordImage 深拷贝图片指针
func docxCloneImage(im *WordImage) *WordImage {
	if im == nil {
		return nil
	}
	cp := *im
	if len(im.Data) > 0 {
		cp.Data = bytes.Clone(im.Data)
	}
	if len(im.SVGData) > 0 {
		cp.SVGData = bytes.Clone(im.SVGData)
	}
	if len(im.AdjustValues) > 0 {
		cp.AdjustValues = make(map[string]float64, len(im.AdjustValues))
		for k, v := range im.AdjustValues {
			cp.AdjustValues[k] = v
		}
	}
	cp.Stroke = cloneSceneStrokePtr(im.Stroke)
	cp.ImageEffects = docxCloneImageEffects(im.ImageEffects)
	cp.Effects = cloneSceneEffectsPtr(im.Effects)
	cp.Anchor = docxCloneAnchor(im.Anchor)
	return &cp
}

// docxCloneChart 深拷贝WordChart对象及内部Chart模型
// 入参: ch 源图表指针
// 返回: *WordChart 深拷贝图表指针
func docxCloneChart(ch *WordChart) *WordChart {
	if ch == nil {
		return nil
	}
	cp := *ch
	cp.Anchor = docxCloneAnchor(ch.Anchor)
	if ch.Chart != nil {
		c := *ch.Chart
		if len(ch.Chart.RawXML) > 0 {
			c.RawXML = bytes.Clone(ch.Chart.RawXML)
		}
		if len(ch.Chart.StyleXML) > 0 {
			c.StyleXML = bytes.Clone(ch.Chart.StyleXML)
		}
		if len(ch.Chart.ColorStyleXML) > 0 {
			c.ColorStyleXML = bytes.Clone(ch.Chart.ColorStyleXML)
		}
		if len(ch.Chart.Series) > 0 {
			c.Series = make([]ChartSeries, len(ch.Chart.Series))
			for i, s := range ch.Chart.Series {
				sc := s
				if len(s.Categories) > 0 {
					sc.Categories = append([]string(nil), s.Categories...)
				}
				if len(s.Values) > 0 {
					sc.Values = append([]float64(nil), s.Values...)
				}
				if len(s.XValues) > 0 {
					sc.XValues = append([]float64(nil), s.XValues...)
				}
				if len(s.BubbleSizes) > 0 {
					sc.BubbleSizes = append([]float64(nil), s.BubbleSizes...)
				}
				if len(s.Subtotals) > 0 {
					sc.Subtotals = append([]int(nil), s.Subtotals...)
				}
				if len(s.CategoryLevels) > 0 {
					sc.CategoryLevels = make([][]string, len(s.CategoryLevels))
					for li, lv := range s.CategoryLevels {
						sc.CategoryLevels[li] = append([]string(nil), lv...)
					}
				}
				if len(s.DataPoints) > 0 {
					sc.DataPoints = make([]ChartDataPoint, len(s.DataPoints))
					for di, dp := range s.DataPoints {
						dpc := dp
						dpc.Fill = cloneScenePaintPtr(dp.Fill)
						dpc.Stroke = cloneSceneStrokePtr(dp.Stroke)
						sc.DataPoints[di] = dpc
					}
				}
				sc.Fill = cloneScenePaintPtr(s.Fill)
				sc.Stroke = cloneSceneStrokePtr(s.Stroke)
				c.Series[i] = sc
			}
		}
		cp.Chart = &c
	}
	return &cp
}

// docxCloneSmartArtParts 深拷贝自包含SmartArtParts部件包
// 入参: parts 源SmartArtParts指针
// 返回: *SmartArtParts 深拷贝SmartArtParts指针
func docxCloneSmartArtParts(parts *SmartArtParts) *SmartArtParts {
	if parts == nil {
		return nil
	}
	cp := &SmartArtParts{
		DataXML:       bytes.Clone(parts.DataXML),
		LayoutXML:     bytes.Clone(parts.LayoutXML),
		QuickStyleXML: bytes.Clone(parts.QuickStyleXML),
		ColorXML:      bytes.Clone(parts.ColorXML),
		DrawingXML:    bytes.Clone(parts.DrawingXML),
	}
	if len(parts.Images) > 0 {
		cp.Images = make(map[string][]byte, len(parts.Images))
		for k, v := range parts.Images {
			cp.Images[k] = bytes.Clone(v)
		}
	}
	if len(parts.ImageRels) > 0 {
		cp.ImageRels = make(map[string]string, len(parts.ImageRels))
		for k, v := range parts.ImageRels {
			cp.ImageRels[k] = v
		}
	}
	return cp
}

// docxCloneSmartArt 深拷贝WordSmartArt对象
// 入参: sa 源SmartArt指针
// 返回: *WordSmartArt 深拷贝SmartArt指针
func docxCloneSmartArt(sa *WordSmartArt) *WordSmartArt {
	if sa == nil {
		return nil
	}
	cp := *sa
	cp.Anchor = docxCloneAnchor(sa.Anchor)
	cp.Parts = docxCloneSmartArtParts(sa.Parts)
	return &cp
}

// docxCloneVML 深拷贝WordVML对象及其文本框块树
// 入参: v 源VML对象指针
// 返回: *WordVML 深拷贝VML对象指针
func docxCloneVML(v *WordVML) *WordVML {
	if v == nil {
		return nil
	}
	cp := *v
	if v.SignatureLine != nil {
		sl := *v.SignatureLine
		cp.SignatureLine = &sl
	}
	if len(v.RawXML) > 0 {
		cp.RawXML = bytes.Clone(v.RawXML)
	}
	if len(v.shapes) > 0 {
		cp.shapes = append([]vmlShape(nil), v.shapes...)
	}
	if len(v.textBoxes) > 0 {
		cp.textBoxes = make(map[string][]WordBlock, len(v.textBoxes))
		for k, blks := range v.textBoxes {
			cp.textBoxes[k] = docxCloneBlocks(blks)
		}
	}
	if len(v.textBoxOrder) > 0 {
		cp.textBoxOrder = append([]string(nil), v.textBoxOrder...)
	}
	if len(v.textBoxOrig) > 0 {
		cp.textBoxOrig = make(map[string]string, len(v.textBoxOrig))
		for k, val := range v.textBoxOrig {
			cp.textBoxOrig[k] = val
		}
	}
	return &cp
}

// docxCloneMath 深拷贝WordMath数学公式对象
// 入参: m 源数学公式指针
// 返回: *WordMath 深拷贝数学公式指针
func docxCloneMath(m *WordMath) *WordMath {
	if m == nil {
		return nil
	}
	cp := *m
	if len(m.RawXML) > 0 {
		cp.RawXML = bytes.Clone(m.RawXML)
	}
	return &cp
}

// docxCloneRuby 深拷贝WordRuby东亚拼音注音对象
// 入参: rb 源拼音对象指针
// 返回: *WordRuby 深拷贝拼音对象指针
func docxCloneRuby(rb *WordRuby) *WordRuby {
	if rb == nil {
		return nil
	}
	cp := *rb
	if len(rb.Base) > 0 {
		cp.Base = make([]WordRun, len(rb.Base))
		for i := range rb.Base {
			cp.Base[i] = docxCloneRun(rb.Base[i])
		}
	}
	if len(rb.RT) > 0 {
		cp.RT = make([]WordRun, len(rb.RT))
		for i := range rb.RT {
			cp.RT[i] = docxCloneRun(rb.RT[i])
		}
	}
	return &cp
}

// docxCloneShape 深拷贝WordShape矢量形状、组合与文本框
// 入参: sh 源形状指针
// 返回: *WordShape 深拷贝形状指针
func docxCloneShape(sh *WordShape) *WordShape {
	if sh == nil {
		return nil
	}
	cp := *sh
	cp.Fill = cloneScenePaintPtr(sh.Fill)
	cp.Stroke = cloneSceneStrokePtr(sh.Stroke)
	cp.Anchor = docxCloneAnchor(sh.Anchor)
	cp.Effects = cloneSceneEffectsPtr(sh.Effects)
	if len(sh.AdjustValues) > 0 {
		cp.AdjustValues = make(map[string]float64, len(sh.AdjustValues))
		for k, v := range sh.AdjustValues {
			cp.AdjustValues[k] = v
		}
	}
	if len(sh.Paragraphs) > 0 {
		cp.Paragraphs = make([]WordParagraph, len(sh.Paragraphs))
		for i := range sh.Paragraphs {
			cp.Paragraphs[i] = *docxCloneParagraph(&sh.Paragraphs[i])
		}
	}
	if len(sh.Blocks) > 0 {
		cp.Blocks = docxCloneBlocks(sh.Blocks)
	}
	if len(sh.Children) > 0 {
		cp.Children = make([]*WordShape, len(sh.Children))
		for i, ch := range sh.Children {
			cp.Children[i] = docxCloneShape(ch)
		}
	}
	if len(sh.ChildImages) > 0 {
		cp.ChildImages = make([]*WordImage, len(sh.ChildImages))
		for i, im := range sh.ChildImages {
			cp.ChildImages[i] = docxCloneImage(im)
		}
	}
	if len(sh.ChildCharts) > 0 {
		cp.ChildCharts = make([]*WordChart, len(sh.ChildCharts))
		for i, ch := range sh.ChildCharts {
			cp.ChildCharts[i] = docxCloneChart(ch)
		}
	}
	if len(sh.ChildSmartArts) > 0 {
		cp.ChildSmartArts = make([]*WordSmartArt, len(sh.ChildSmartArts))
		for i, sa := range sh.ChildSmartArts {
			cp.ChildSmartArts[i] = docxCloneSmartArt(sa)
		}
	}
	if len(sh.BlipData) > 0 {
		cp.BlipData = bytes.Clone(sh.BlipData)
	}
	if sh.ImageEffects != nil {
		cp.ImageEffects = docxCloneImageEffects(sh.ImageEffects)
	}
	if sh.CustomPath != nil {
		pcp := *sh.CustomPath
		cp.CustomPath = &pcp
	}
	if sh.CustomTextRect != nil {
		rc := *sh.CustomTextRect
		cp.CustomTextRect = &rc
	}
	if sh.Scene3D != nil {
		s3 := *sh.Scene3D
		if sh.Scene3D.Backdrop != nil {
			bd := *sh.Scene3D.Backdrop
			s3.Backdrop = &bd
		}
		cp.Scene3D = &s3
	}
	if sh.Shape3D != nil {
		sp3 := *sh.Shape3D
		sp3.ExtrusionColor = cloneColorPtr(sh.Shape3D.ExtrusionColor)
		sp3.ContourColor = cloneColorPtr(sh.Shape3D.ContourColor)
		cp.Shape3D = &sp3
	}
	if len(sh.TextWarpAdjusts) > 0 {
		cp.TextWarpAdjusts = make(map[string]float64, len(sh.TextWarpAdjusts))
		for k, v := range sh.TextWarpAdjusts {
			cp.TextWarpAdjusts[k] = v
		}
	}
	if sh.groupXfrm != nil {
		gx := *sh.groupXfrm
		cp.groupXfrm = &gx
	}
	return &cp
}

// docxCloneSDT 深拷贝WordSDT内容控件DOM
// 入参: s 源内容控件指针
// 返回: *WordSDT 深拷贝内容控件指针
func docxCloneSDT(s *WordSDT) *WordSDT {
	return docxCloneSDTWithMemo(s, nil)
}

// docxCloneSDTWithMemo 带共享记忆表深拷贝WordSDT以保持连续多行或多单元格对同一外层SDT的共享指针标识
// 入参: s 源内容控件指针, memo 原指针到克隆指针的映射表
// 返回: *WordSDT 深拷贝内容控件指针
func docxCloneSDTWithMemo(s *WordSDT, memo map[*WordSDT]*WordSDT) *WordSDT {
	if s == nil {
		return nil
	}
	if memo != nil {
		if cached, ok := memo[s]; ok {
			return cached
		}
	}
	cp := *s
	ptr := &cp
	if memo != nil {
		memo[s] = ptr
	}
	if s.DataBinding != nil {
		db := *s.DataBinding
		ptr.DataBinding = &db
	}
	ptr.OuterSDT = docxCloneSDTWithMemo(s.OuterSDT, memo)
	if len(s.ListItems) > 0 {
		ptr.ListItems = append([]WordSDTListItem(nil), s.ListItems...)
	}
	if len(s.Blocks) > 0 {
		ptr.Blocks = docxCloneBlocks(s.Blocks)
	}
	if len(s.Runs) > 0 {
		ptr.Runs = make([]WordRun, len(s.Runs))
		for i := range s.Runs {
			ptr.Runs[i] = docxCloneRun(s.Runs[i])
		}
	}
	return ptr
}

// docxCloneFormField 深拷贝传统表单域WordFormField
// 入参: ff 源表单域指针
// 返回: *WordFormField 深拷贝表单域指针
func docxCloneFormField(ff *WordFormField) *WordFormField {
	if ff == nil {
		return nil
	}
	cp := *ff
	cp.Enabled = docxCloneBoolPtr(ff.Enabled)
	if len(ff.ListEntries) > 0 {
		cp.ListEntries = append([]string(nil), ff.ListEntries...)
	}
	return &cp
}

// docxCloneControl 深拷贝ActiveX控件及其关联部件切片
// 入参: c 源ActiveX控件指针
// 返回: *WordControl 深拷贝ActiveX控件指针
func docxCloneControl(c *WordControl) *WordControl {
	if c == nil {
		return nil
	}
	cp := *c
	cp.RawXML = bytes.Clone(c.RawXML)
	cp.Data = bytes.Clone(c.Data)
	cp.BinData = bytes.Clone(c.BinData)
	if len(c.Rels) > 0 {
		cp.Rels = append([]OPCRelationship(nil), c.Rels...)
	}
	if len(c.ExtraParts) > 0 {
		cp.ExtraParts = make([]OPCPart, len(c.ExtraParts))
		for i, ep := range c.ExtraParts {
			cp.ExtraParts[i] = OPCPart{
				Path:        ep.Path,
				ContentType: ep.ContentType,
				Data:        bytes.Clone(ep.Data),
			}
		}
	}
	return &cp
}

// docxCloneRun 深拷贝单个WordRun
// 入参: r 源文本Run
// 返回: WordRun 深拷贝文本Run
func docxCloneRun(r WordRun) WordRun {
	cp := r
	cp.Highlight = cloneColorPtr(r.Highlight)
	cp.Shading = cloneColorPtr(r.Shading)
	cp.ShadingPaint = cloneScenePaintPtr(r.ShadingPaint)
	cp.UnderlineColor = cloneColorPtr(r.UnderlineColor)
	cp.Border = cloneSceneStrokePtr(r.Border)
	cp.Fill = cloneScenePaintPtr(r.Fill)
	cp.Stroke = cloneSceneStrokePtr(r.Stroke)
	cp.Effects = cloneSceneEffectsPtr(r.Effects)
	cp.SnapToGrid = docxCloneBoolPtr(r.SnapToGrid)
	cp.OpenType = cloneOpenTypeFeaturesPtr(r.OpenType)
	cp.Image = docxCloneImage(r.Image)
	cp.Shape = docxCloneShape(r.Shape)
	cp.Math = docxCloneMath(r.Math)
	cp.Ruby = docxCloneRuby(r.Ruby)
	cp.Chart = docxCloneChart(r.Chart)
	cp.SmartArt = docxCloneSmartArt(r.SmartArt)
	cp.VML = docxCloneVML(r.VML)
	cp.Control = docxCloneControl(r.Control)
	if r.SignatureLine != nil {
		sl := *r.SignatureLine
		cp.SignatureLine = &sl
	}
	cp.SDT = docxCloneSDT(r.SDT)
	cp.FormField = docxCloneFormField(r.FormField)
	if r.PTab != nil {
		pt := *r.PTab
		cp.PTab = &pt
	}
	if len(r.BookmarkNames) > 0 {
		cp.BookmarkNames = append([]string(nil), r.BookmarkNames...)
	}
	if len(r.CommentIDs) > 0 {
		cp.CommentIDs = append([]int(nil), r.CommentIDs...)
	}
	if len(r.MoveRanges) > 0 {
		cp.MoveRanges = append([]WordMoveRange(nil), r.MoveRanges...)
	}
	if len(r.PermRanges) > 0 {
		cp.PermRanges = append([]WordPermRange(nil), r.PermRanges...)
	}
	if len(r.IfTrueRuns) > 0 {
		cp.IfTrueRuns = make([]WordRun, len(r.IfTrueRuns))
		for i := range r.IfTrueRuns {
			cp.IfTrueRuns[i] = docxCloneRun(r.IfTrueRuns[i])
		}
	}
	if len(r.IfFalseRuns) > 0 {
		cp.IfFalseRuns = make([]WordRun, len(r.IfFalseRuns))
		for i := range r.IfFalseRuns {
			cp.IfFalseRuns[i] = docxCloneRun(r.IfFalseRuns[i])
		}
	}
	cp.Revision = docxCloneRevision(r.Revision)
	cp.FormatRevision = docxCloneRevision(r.FormatRevision)
	return cp
}

// docxCloneParagraph 深拷贝WordParagraph
// 入参: p 源段落指针
// 返回: *WordParagraph 深拷贝段落指针
func docxCloneParagraph(p *WordParagraph) *WordParagraph {
	if p == nil {
		return nil
	}
	cp := *p
	cp.Shading = cloneColorPtr(p.Shading)
	cp.ShadingPaint = cloneScenePaintPtr(p.ShadingPaint)
	for i := 0; i < 4; i++ {
		cp.Borders[i] = cloneSceneStrokePtr(p.Borders[i])
	}
	cp.BorderBetween = cloneSceneStrokePtr(p.BorderBetween)
	cp.BorderBar = cloneSceneStrokePtr(p.BorderBar)
	cp.WidowControl = docxCloneBoolPtr(p.WidowControl)
	cp.SnapToGrid = docxCloneBoolPtr(p.SnapToGrid)
	cp.BeforeAutoSpacing = docxCloneBoolPtr(p.BeforeAutoSpacing)
	cp.AfterAutoSpacing = docxCloneBoolPtr(p.AfterAutoSpacing)
	cp.AdjustRightIndent = docxCloneBoolPtr(p.AdjustRightIndent)
	cp.Kinsoku = docxCloneBoolPtr(p.Kinsoku)
	cp.WordWrap = docxCloneBoolPtr(p.WordWrap)
	cp.AutoSpaceDE = docxCloneBoolPtr(p.AutoSpaceDE)
	cp.AutoSpaceDN = docxCloneBoolPtr(p.AutoSpaceDN)
	cp.HangingPunct = docxCloneBoolPtr(p.HangingPunct)
	cp.TopLinePunct = docxCloneBoolPtr(p.TopLinePunct)
	if len(p.TabStops) > 0 {
		cp.TabStops = append([]WordTabStop(nil), p.TabStops...)
	}
	if p.DropCap != nil {
		dc := *p.DropCap
		cp.DropCap = &dc
	}
	if p.Frame != nil {
		fr := *p.Frame
		cp.Frame = &fr
	}
	if p.ListLabelRun != nil {
		lr := docxCloneRun(*p.ListLabelRun)
		cp.ListLabelRun = &lr
	}
	if p.MarkRun != nil {
		mr := docxCloneRun(*p.MarkRun)
		cp.MarkRun = &mr
	}
	cp.ListBulletImage = docxCloneImage(p.ListBulletImage)
	if len(p.Bookmarks) > 0 {
		cp.Bookmarks = append([]string(nil), p.Bookmarks...)
	}
	if len(p.CommentIDs) > 0 {
		cp.CommentIDs = append([]int(nil), p.CommentIDs...)
	}
	if len(p.PermRanges) > 0 {
		cp.PermRanges = append([]WordPermRange(nil), p.PermRanges...)
	}
	cp.MathPara = docxCloneMath(p.MathPara)
	cp.Revision = docxCloneRevision(p.Revision)
	if len(p.Runs) > 0 {
		cp.Runs = make([]WordRun, len(p.Runs))
		for i := range p.Runs {
			cp.Runs[i] = docxCloneRun(p.Runs[i])
		}
	}
	return &cp
}

// docxCloneTableCell 深拷贝WordTableCell
// 入参: c 源表格单元格
// 返回: WordTableCell 深拷贝表格单元格
func docxCloneTableCell(c WordTableCell) WordTableCell {
	cp := c
	cp.Shading = cloneColorPtr(c.Shading)
	cp.ShadingPaint = cloneScenePaintPtr(c.ShadingPaint)
	for i := 0; i < 4; i++ {
		cp.Borders[i] = cloneSceneStrokePtr(c.Borders[i])
		cp.borderSpecs[i].stroke = cloneSceneStrokePtr(c.borderSpecs[i].stroke)
	}
	cp.DiagTLBR = cloneSceneStrokePtr(c.DiagTLBR)
	cp.DiagBLTR = cloneSceneStrokePtr(c.DiagBLTR)
	cp.SDT = docxCloneSDT(c.SDT)
	cp.Revision = docxCloneRevision(c.Revision)
	cp.CellRevision = docxCloneRevision(c.CellRevision)
	if len(c.Blocks) > 0 {
		cp.Blocks = docxCloneBlocks(c.Blocks)
	}
	return cp
}

// docxCloneTableRow 深拷贝WordTableRow
// 入参: r 源表格行指针
// 返回: *WordTableRow 深拷贝表格行指针
func docxCloneTableRow(r *WordTableRow) *WordTableRow {
	return docxCloneTableRowWithMemo(r, nil)
}

// docxCloneTableRowWithMemo 带共享SDT记忆表深拷贝WordTableRow以保留多行与单元格共享SDT分组关系
// 入参: r 源表格行指针, sdtMemo SDT共享记忆表
// 返回: *WordTableRow 深拷贝表格行指针
func docxCloneTableRowWithMemo(r *WordTableRow, sdtMemo map[*WordSDT]*WordSDT) *WordTableRow {
	if r == nil {
		return nil
	}
	cp := *r
	cp.SDT = docxCloneSDTWithMemo(r.SDT, sdtMemo)
	cp.Revision = docxCloneRevision(r.Revision)
	if len(r.Cells) > 0 {
		cp.Cells = make([]WordTableCell, len(r.Cells))
		for i := range r.Cells {
			c := docxCloneTableCell(r.Cells[i])
			if sdtMemo != nil && r.Cells[i].SDT != nil {
				c.SDT = docxCloneSDTWithMemo(r.Cells[i].SDT, sdtMemo)
			}
			cp.Cells[i] = c
		}
	}
	return &cp
}

// docxCloneTable 深拷贝WordTable
// 入参: t 源表格指针
// 返回: *WordTable 深拷贝表格指针
func docxCloneTable(t *WordTable) *WordTable {
	if t == nil {
		return nil
	}
	cp := *t
	if len(t.ColWidths) > 0 {
		cp.ColWidths = append([]float64(nil), t.ColWidths...)
	}
	for i := 0; i < 6; i++ {
		cp.Borders[i] = cloneSceneStrokePtr(t.Borders[i])
	}
	cp.Shading = cloneColorPtr(t.Shading)
	cp.ShadingPaint = cloneScenePaintPtr(t.ShadingPaint)
	if t.Look != nil {
		lk := *t.Look
		cp.Look = &lk
	}
	if t.Floating != nil {
		fl := *t.Floating
		cp.Floating = &fl
	}
	cp.Revision = docxCloneRevision(t.Revision)
	cp.GridRevision = docxCloneRevision(t.GridRevision)
	if len(t.Rows) > 0 {
		sdtMemo := make(map[*WordSDT]*WordSDT)
		cp.Rows = make([]WordTableRow, len(t.Rows))
		for i := range t.Rows {
			cp.Rows[i] = *docxCloneTableRowWithMemo(&t.Rows[i], sdtMemo)
		}
	}
	return &cp
}

// docxCloneBlocks 深拷贝WordBlock切片
// 入参: blocks 源块列表
// 返回: []WordBlock 深拷贝块列表
func docxCloneBlocks(blocks []WordBlock) []WordBlock {
	if len(blocks) == 0 {
		return nil
	}
	out := make([]WordBlock, len(blocks))
	for i, blk := range blocks {
		out[i] = blk.Clone()
	}
	return out
}

// docxCloneHeaderFooter 深拷贝WordHeaderFooter
// 入参: hf 源页眉页脚指针
// 返回: *WordHeaderFooter 深拷贝页眉页脚指针
func docxCloneHeaderFooter(hf *WordHeaderFooter) *WordHeaderFooter {
	if hf == nil {
		return nil
	}
	return &WordHeaderFooter{Blocks: docxCloneBlocks(hf.Blocks)}
}

// docxCloneSection 深拷贝WordSection
// 入参: sec 源文档节指针
// 返回: *WordSection 深拷贝文档节指针
func docxCloneSection(sec *WordSection) *WordSection {
	if sec == nil {
		return nil
	}
	cp := *sec
	cp.LinkToPrevious = docxCloneBoolPtr(sec.LinkToPrevious)
	cp.Header = docxCloneHeaderFooter(sec.Header)
	cp.Footer = docxCloneHeaderFooter(sec.Footer)
	cp.FirstHeader = docxCloneHeaderFooter(sec.FirstHeader)
	cp.FirstFooter = docxCloneHeaderFooter(sec.FirstFooter)
	cp.EvenHeader = docxCloneHeaderFooter(sec.EvenHeader)
	cp.EvenFooter = docxCloneHeaderFooter(sec.EvenFooter)
	cp.Blocks = docxCloneBlocks(sec.Blocks)
	cp.Revision = docxCloneRevision(sec.Revision)
	if sec.Columns != nil {
		cc := *sec.Columns
		if len(sec.Columns.Cols) > 0 {
			cc.Cols = append([]WordColumn(nil), sec.Columns.Cols...)
		}
		cp.Columns = &cc
	}
	if sec.PageBorders != nil {
		pb := *sec.PageBorders
		for i := 0; i < 4; i++ {
			pb.Borders[i] = cloneSceneStrokePtr(sec.PageBorders.Borders[i])
		}
		cp.PageBorders = &pb
	}
	if sec.DocGrid != nil {
		dg := *sec.DocGrid
		cp.DocGrid = &dg
	}
	cp.Background = cloneColorPtr(sec.Background)
	if sec.FootnoteProperties != nil {
		fp := *sec.FootnoteProperties
		cp.FootnoteProperties = &fp
	}
	if sec.EndnoteProperties != nil {
		ep := *sec.EndnoteProperties
		cp.EndnoteProperties = &ep
	}
	if sec.LineNumbers != nil {
		ln := *sec.LineNumbers
		cp.LineNumbers = &ln
	}
	return &cp
}

// docxCloneDocProperties 深拷贝DocProperties及其Custom自定义属性切片
// 入参: props 源文档属性
// 返回: DocProperties 深拷贝文档属性
func docxCloneDocProperties(props DocProperties) DocProperties {
	cp := props
	if len(props.Custom) > 0 {
		cp.Custom = append([]DocCustomProperty(nil), props.Custom...)
	}
	return cp
}

// docxCollectSDTsFromBlocks 递归收集块树与行内Run中的全部WordSDT指针
// 入参: blocks 块列表, out 结果切片指针
func docxCollectSDTsFromBlocks(blocks []WordBlock, out *[]*WordSDT) {
	var collectRuns func(runs []WordRun)
	collectRuns = func(runs []WordRun) {
		for i := range runs {
			if runs[i].SDT != nil {
				*out = append(*out, runs[i].SDT)
				collectRuns(runs[i].SDT.Runs)
			}
		}
	}
	for i := range blocks {
		if blocks[i].SDT != nil {
			*out = append(*out, blocks[i].SDT)
			docxCollectSDTsFromBlocks(blocks[i].SDT.Blocks, out)
		}
		if blocks[i].Paragraph != nil {
			collectRuns(blocks[i].Paragraph.Runs)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					docxCollectSDTsFromBlocks(blocks[i].Table.Rows[ri].Cells[ci].Blocks, out)
				}
			}
		}
	}
}

// docxCloneTheme 深拷贝公开Theme模型
// 入参: t 源Theme指针
// 返回: *Theme 深拷贝Theme指针
func docxCloneTheme(t *Theme) *Theme {
	if t == nil {
		return nil
	}
	cp := *t
	cp.RawXML = bytes.Clone(t.RawXML)
	if len(t.Fonts.Major.Scripts) > 0 {
		cp.Fonts.Major.Scripts = make(map[string]string, len(t.Fonts.Major.Scripts))
		for k, v := range t.Fonts.Major.Scripts {
			cp.Fonts.Major.Scripts[k] = v
		}
	}
	if len(t.Fonts.Minor.Scripts) > 0 {
		cp.Fonts.Minor.Scripts = make(map[string]string, len(t.Fonts.Minor.Scripts))
		for k, v := range t.Fonts.Minor.Scripts {
			cp.Fonts.Minor.Scripts[k] = v
		}
	}
	return &cp
}

// docxCloneListLevel 深拷贝WordListLevel
// 入参: lv 源编号级别定义
// 返回: WordListLevel 深拷贝编号级别定义
func docxCloneListLevel(lv WordListLevel) WordListLevel {
	cp := lv
	if lv.RestartLevel != nil {
		v := *lv.RestartLevel
		cp.RestartLevel = &v
	}
	cp.PicBullet = docxCloneImage(lv.PicBullet)
	if lv.Run != nil {
		r := docxCloneRun(*lv.Run)
		cp.Run = &r
	}
	if len(lv.TabStops) > 0 {
		cp.TabStops = append([]WordTabStop(nil), lv.TabStops...)
	}
	return cp
}

// docxCloneListDef 深拷贝WordListDef及其层级与覆盖定义
// 入参: ld 源列表定义
// 返回: WordListDef 深拷贝列表定义
func docxCloneListDef(ld WordListDef) WordListDef {
	cp := ld
	if len(ld.Levels) > 0 {
		cp.Levels = make([]WordListLevel, len(ld.Levels))
		for i, lv := range ld.Levels {
			cp.Levels[i] = docxCloneListLevel(lv)
		}
	}
	if len(ld.Overrides) > 0 {
		cp.Overrides = make([]WordListLevelOverride, len(ld.Overrides))
		for i, ov := range ld.Overrides {
			oc := ov
			if ov.StartOverride != nil {
				v := *ov.StartOverride
				oc.StartOverride = &v
			}
			if ov.LevelDef != nil {
				lv := docxCloneListLevel(*ov.LevelDef)
				oc.LevelDef = &lv
			}
			cp.Overrides[i] = oc
		}
	}
	return cp
}

// docxCloneDocument 深拷贝WordDocument并保留只读srcPkg引用用于OPC增量保真
// 入参: d 源文档指针
// 返回: *WordDocument 深拷贝文档指针
func docxCloneDocument(d *WordDocument) *WordDocument {
	if d == nil {
		return nil
	}
	cp := &WordDocument{
		Properties:              docxCloneDocProperties(d.Properties),
		Theme:                   docxCloneTheme(d.Theme),
		GlossaryXML:             bytes.Clone(d.GlossaryXML),
		WebSettingsXML:          bytes.Clone(d.WebSettingsXML),
		DefaultTabStop:          d.DefaultTabStop,
		MirrorMargins:           d.MirrorMargins,
		PageBackground:          cloneScenePaintPtr(d.PageBackground),
		DisplayBackgroundShape:  docxCloneBoolPtr(d.DisplayBackgroundShape),
		FootnoteSeparator:       docxCloneBlocks(d.FootnoteSeparator),
		FootnoteContSeparator:   docxCloneBlocks(d.FootnoteContSeparator),
		FootnoteContNotice:      docxCloneBlocks(d.FootnoteContNotice),
		EndnoteSeparator:        docxCloneBlocks(d.EndnoteSeparator),
		EndnoteContSeparator:    docxCloneBlocks(d.EndnoteContSeparator),
		EndnoteContNotice:       docxCloneBlocks(d.EndnoteContNotice),
		TrackRevisions:          d.TrackRevisions,
		UpdateFieldsOnOpen:      d.UpdateFieldsOnOpen,
		RevisionMode:            d.RevisionMode,
		ShowComments:            d.ShowComments,
		EditTime:                d.EditTime,
		LastPrinted:             d.LastPrinted,
		ThemeFontLang:           d.ThemeFontLang,
		ThemeFontLangEastAsia:   d.ThemeFontLangEastAsia,
		ThemeFontLangBidi:       d.ThemeFontLangBidi,
		AutoHyphenation:         d.AutoHyphenation,
		HyphenationZone:         d.HyphenationZone,
		ConsecutiveHyphenLimit:  d.ConsecutiveHyphenLimit,
		DoNotHyphenateCaps:      d.DoNotHyphenateCaps,
		CharacterSpacingControl: d.CharacterSpacingControl,
		NoLineBreaksBefore:      d.NoLineBreaksBefore,
		NoLineBreaksAfter:       d.NoLineBreaksAfter,
		compatibilityMode:       d.compatibilityMode,
		dontUseHTMLAutoSpacing:  d.dontUseHTMLAutoSpacing,
		doNotExpandShiftReturn:  d.doNotExpandShiftReturn,
		tocAutoResolved:         d.tocAutoResolved,
		origStylesHash:          d.origStylesHash,
		origDocDefaultsHash:     d.origDocDefaultsHash,
		origListsHash:           d.origListsHash,
		origThemeHash:           d.origThemeHash,
		hasOrigSnapshot:         d.hasOrigSnapshot,
		origNumberingXML:        bytes.Clone(d.origNumberingXML),
		srcPkg:                  d.srcPkg,
		srcMainPart:             d.srcMainPart,
	}
	if len(d.DocVars) > 0 {
		cp.DocVars = make(map[string]string, len(d.DocVars))
		for k, v := range d.DocVars {
			cp.DocVars[k] = v
		}
	}
	if d.MailMerge != nil {
		mm := *d.MailMerge
		cp.MailMerge = &mm
	}
	if d.MathProperties != nil {
		mp := *d.MathProperties
		cp.MathProperties = &mp
	}
	if d.LatentStyles != nil {
		ls := *d.LatentStyles
		ls.RawXML = bytes.Clone(d.LatentStyles.RawXML)
		if len(d.LatentStyles.Exceptions) > 0 {
			ls.Exceptions = make([]WordLatentStyleException, len(d.LatentStyles.Exceptions))
			for i, ex := range d.LatentStyles.Exceptions {
				ec := ex
				ec.Locked = docxCloneBoolPtr(ex.Locked)
				ec.SemiHidden = docxCloneBoolPtr(ex.SemiHidden)
				ec.UnhideWhenUsed = docxCloneBoolPtr(ex.UnhideWhenUsed)
				ec.QFormat = docxCloneBoolPtr(ex.QFormat)
				if ex.UIPriority != nil {
					v := *ex.UIPriority
					ec.UIPriority = &v
				}
				ls.Exceptions[i] = ec
			}
		}
		cp.LatentStyles = &ls
	}
	if len(d.CustomXML) > 0 {
		cp.CustomXML = make([]CustomXMLPart, len(d.CustomXML))
		for i, cx := range d.CustomXML {
			cp.CustomXML[i] = CustomXMLPart{
				Path:          cx.Path,
				ItemPropsPath: cx.ItemPropsPath,
				ItemID:        cx.ItemID,
				SchemaURIs:    append([]string(nil), cx.SchemaURIs...),
				Data:          bytes.Clone(cx.Data),
				PropsXML:      bytes.Clone(cx.PropsXML),
			}
		}
	}
	if d.DocDefaults != nil {
		dd := &WordDocDefaults{Paragraph: docxCloneParagraph(d.DocDefaults.Paragraph)}
		if d.DocDefaults.Run != nil {
			r := docxCloneRun(*d.DocDefaults.Run)
			dd.Run = &r
		}
		cp.DocDefaults = dd
	}
	if d.FootnoteProperties != nil {
		fp := *d.FootnoteProperties
		cp.FootnoteProperties = &fp
	}
	if d.EndnoteProperties != nil {
		ep := *d.EndnoteProperties
		cp.EndnoteProperties = &ep
	}
	if len(d.bookmarkTexts) > 0 {
		cp.bookmarkTexts = make(map[string]string, len(d.bookmarkTexts))
		for k, v := range d.bookmarkTexts {
			cp.bookmarkTexts[k] = v
		}
	}
	if len(d.modifiedStyles) > 0 {
		cp.modifiedStyles = make(map[string]bool, len(d.modifiedStyles))
		for k, v := range d.modifiedStyles {
			cp.modifiedStyles[k] = v
		}
	}
	if len(d.Sections) > 0 {
		hfMap := make(map[*WordHeaderFooter]*WordHeaderFooter)
		cloneHF := func(orig *WordHeaderFooter) *WordHeaderFooter {
			if orig == nil {
				return nil
			}
			if cached, ok := hfMap[orig]; ok {
				return cached
			}
			nc := docxCloneHeaderFooter(orig)
			hfMap[orig] = nc
			return nc
		}
		cp.Sections = make([]*WordSection, len(d.Sections))
		for i, sec := range d.Sections {
			if sec == nil {
				continue
			}
			sc := docxCloneSection(sec)
			sc.Header = cloneHF(sec.Header)
			sc.Footer = cloneHF(sec.Footer)
			sc.FirstHeader = cloneHF(sec.FirstHeader)
			sc.FirstFooter = cloneHF(sec.FirstFooter)
			sc.EvenHeader = cloneHF(sec.EvenHeader)
			sc.EvenFooter = cloneHF(sec.EvenFooter)
			cp.Sections[i] = sc
		}
	}
	if len(d.Footnotes) > 0 {
		cp.Footnotes = make([]WordNote, len(d.Footnotes))
		for i, n := range d.Footnotes {
			cp.Footnotes[i] = WordNote{ID: n.ID, Type: n.Type, Blocks: docxCloneBlocks(n.Blocks)}
		}
	}
	if len(d.Endnotes) > 0 {
		cp.Endnotes = make([]WordNote, len(d.Endnotes))
		for i, n := range d.Endnotes {
			cp.Endnotes[i] = WordNote{ID: n.ID, Type: n.Type, Blocks: docxCloneBlocks(n.Blocks)}
		}
	}
	if len(d.Comments) > 0 {
		cp.Comments = make([]WordComment, len(d.Comments))
		for i, c := range d.Comments {
			cc := c
			cc.Blocks = docxCloneBlocks(c.Blocks)
			cp.Comments[i] = cc
		}
	}
	if len(d.Bookmarks) > 0 {
		cp.Bookmarks = append([]WordBookmark(nil), d.Bookmarks...)
	}
	if len(d.Lists) > 0 {
		cp.Lists = make([]WordListDef, len(d.Lists))
		for i, ld := range d.Lists {
			nl := WordListDef{
				ID:            ld.ID,
				AbstractID:    ld.AbstractID,
				HasAbstractID: ld.HasAbstractID,
				MultiLevel:    ld.MultiLevel,
				NumStyleLink:  ld.NumStyleLink,
				StyleLink:     ld.StyleLink,
			}
			if len(ld.Levels) > 0 {
				nl.Levels = make([]WordListLevel, len(ld.Levels))
				for li, lv := range ld.Levels {
					nl.Levels[li] = docxCloneListLevel(lv)
				}
			}
			if len(ld.Overrides) > 0 {
				nl.Overrides = make([]WordListLevelOverride, len(ld.Overrides))
				for oi, ov := range ld.Overrides {
					oc := WordListLevelOverride{Level: ov.Level}
					if ov.StartOverride != nil {
						v := *ov.StartOverride
						oc.StartOverride = &v
					}
					if ov.LevelDef != nil {
						lv := docxCloneListLevel(*ov.LevelDef)
						oc.LevelDef = &lv
					}
					nl.Overrides[oi] = oc
				}
			}
			cp.Lists[i] = nl
		}
	}
	if len(d.Styles) > 0 {
		cp.Styles = make([]WordStyleDef, len(d.Styles))
		for i, st := range d.Styles {
			sc := st
			sc.Paragraph = docxCloneParagraph(st.Paragraph)
			if st.Run != nil {
				r := docxCloneRun(*st.Run)
				sc.Run = &r
			}
			sc.Table = docxCloneTable(st.Table)
			sc.Row = docxCloneTableRow(st.Row)
			if st.Cell != nil {
				cl := docxCloneTableCell(*st.Cell)
				sc.Cell = &cl
			}
			if len(st.TableConds) > 0 {
				sc.TableConds = make([]WordTableStyleCond, len(st.TableConds))
				for ci, tc := range st.TableConds {
					tcc := WordTableStyleCond{
						Type:      tc.Type,
						Paragraph: docxCloneParagraph(tc.Paragraph),
						Table:     docxCloneTable(tc.Table),
						Row:       docxCloneTableRow(tc.Row),
					}
					if tc.Run != nil {
						r := docxCloneRun(*tc.Run)
						tcc.Run = &r
					}
					if tc.Cell != nil {
						cl := docxCloneTableCell(*tc.Cell)
						tcc.Cell = &cl
					}
					sc.TableConds[ci] = tcc
				}
			}
			cp.Styles[i] = sc
		}
	}
	if len(d.EmbeddedFonts) > 0 {
		cp.EmbeddedFonts = make([]WordEmbeddedFont, len(d.EmbeddedFonts))
		for i, ef := range d.EmbeddedFonts {
			cp.EmbeddedFonts[i] = WordEmbeddedFont{
				Family: ef.Family,
				Style:  ef.Style,
				Data:   bytes.Clone(ef.Data),
				GUID:   ef.GUID,
				Subset: ef.Subset,
			}
		}
	}
	if d.Protection != nil {
		pr := *d.Protection
		pr.Password = bytes.Clone(d.Protection.Password)
		pr.WritePassword = bytes.Clone(d.Protection.WritePassword)
		pr.Hash.Hash = bytes.Clone(d.Protection.Hash.Hash)
		pr.Hash.Salt = bytes.Clone(d.Protection.Hash.Salt)
		pr.WriteHash.Hash = bytes.Clone(d.Protection.WriteHash.Hash)
		pr.WriteHash.Salt = bytes.Clone(d.Protection.WriteHash.Salt)
		cp.Protection = &pr
	}
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range cp.Sections {
		if sec == nil {
			continue
		}
		docxCollectSDTsFromBlocks(sec.Blocks, &cp.SDTs)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				docxCollectSDTsFromBlocks(hf.Blocks, &cp.SDTs)
			}
		}
	}
	return cp
}

// docxFindParagraphText 在单个段落（含嵌套形状与VML文本框）内查找所有匹配子串
// 入参: p 段落指针, query 查询子串, secIdx 所属节索引, blkIdx 所属块索引, loc 位置标识, out 匹配结果切片指针
func docxFindParagraphText(p *WordParagraph, query string, secIdx, blkIdx int, loc string, out *[]WordTextMatch) {
	if p == nil || query == "" {
		return
	}
	plain := docxParagraphPlainText(p)
	searchFrom := 0
	for searchFrom < len(plain) {
		pos := strings.Index(plain[searchFrom:], query)
		if pos < 0 {
			break
		}
		absPos := searchFrom + pos
		*out = append(*out, WordTextMatch{
			SectionIndex: secIdx,
			BlockIndex:   blkIdx,
			Location:     loc,
			Text:         plain[absPos : absPos+len(query)],
			Start:        absPos,
			End:          absPos + len(query),
			Paragraph:    p,
		})
		searchFrom = absPos + len(query)
	}
	for i := range p.Runs {
		if p.Runs[i].Shape != nil {
			docxFindShapeText(p.Runs[i].Shape, query, secIdx, blkIdx, loc+":shape", out)
		}
		if p.Runs[i].SmartArt != nil && p.Runs[i].SmartArt.Parts != nil {
			saTxt := extractSmartArtText(p.Runs[i].SmartArt.Parts)
			sf := 0
			for sf < len(saTxt) {
				pos := strings.Index(saTxt[sf:], query)
				if pos < 0 {
					break
				}
				absPos := sf + pos
				*out = append(*out, WordTextMatch{
					SectionIndex: secIdx,
					BlockIndex:   blkIdx,
					Location:     loc + ":smartart",
					Text:         saTxt[absPos : absPos+len(query)],
					Start:        absPos,
					End:          absPos + len(query),
					Paragraph:    p,
				})
				sf = absPos + len(query)
			}
		}
		if p.Runs[i].VML != nil {
			for _, blks := range p.Runs[i].VML.textBoxes {
				docxFindBlocksText(blks, query, secIdx, loc+":vml", out)
			}
		}
	}
}

// docxFindShapeText 递归在形状与组合子形状文本框中查找目标子串
// 入参: sh 形状指针, query 查询子串, secIdx 所属节索引, blkIdx 所属块索引, loc 位置标识, out 匹配结果切片指针
func docxFindShapeText(sh *WordShape, query string, secIdx, blkIdx int, loc string, out *[]WordTextMatch) {
	if sh == nil {
		return
	}
	docxFindBlocksText(sh.Blocks, query, secIdx, loc, out)
	for i := range sh.Paragraphs {
		docxFindParagraphText(&sh.Paragraphs[i], query, secIdx, blkIdx, loc, out)
	}
	for _, ch := range sh.Children {
		docxFindShapeText(ch, query, secIdx, blkIdx, loc, out)
	}
}

// docxFindBlocksText 递归在块切片（正文、表格、SDT）中查找全部文本匹配
// 入参: blocks 块列表, query 查询子串, secIdx 所属节索引, loc 位置标识, out 匹配结果切片指针
func docxFindBlocksText(blocks []WordBlock, query string, secIdx int, loc string, out *[]WordTextMatch) {
	for bi := range blocks {
		if blocks[bi].Paragraph != nil {
			docxFindParagraphText(blocks[bi].Paragraph, query, secIdx, bi, loc, out)
		}
		if blocks[bi].Table != nil {
			for ri := range blocks[bi].Table.Rows {
				for ci := range blocks[bi].Table.Rows[ri].Cells {
					docxFindBlocksText(blocks[bi].Table.Rows[ri].Cells[ci].Blocks, query, secIdx, loc+":table", out)
				}
			}
		}
		if blocks[bi].SDT != nil {
			docxFindBlocksText(blocks[bi].SDT.Blocks, query, secIdx, loc+":sdt", out)
		}
	}
}

// docxReplaceRunSpanRegexp 在连续纯文本Run切片上执行跨Run正则替换并保留首个命中Run样式
// 入参: runs 连续文本Run切片, re 正则表达式对象, repl 替换模板字符串
// 返回: int 实际替换次数
func docxReplaceRunSpanRegexp(runs []WordRun, re *regexp.Regexp, repl string) int {
	if len(runs) == 0 || re == nil {
		return 0
	}
	count := 0
	searchFrom := 0
	for {
		var sb strings.Builder
		starts := make([]int, len(runs))
		ends := make([]int, len(runs))
		for i, r := range runs {
			starts[i] = sb.Len()
			sb.WriteString(r.Text)
			ends[i] = sb.Len()
		}
		joined := sb.String()
		if searchFrom > len(joined) {
			break
		}
		sub := re.FindStringSubmatchIndex(joined[searchFrom:])
		if len(sub) < 2 {
			break
		}
		shifted := make([]int, len(sub))
		for i, v := range sub {
			if v >= 0 {
				shifted[i] = v + searchFrom
			} else {
				shifted[i] = -1
			}
		}
		matchStart := shifted[0]
		matchEnd := shifted[1]
		if matchEnd == matchStart {
			if searchFrom >= len(joined) {
				break
			}
			_, sz := utf8.DecodeRuneInString(joined[searchFrom:])
			searchFrom += max(sz, 1)
			continue
		}
		val := string(re.ExpandString(nil, repl, joined, shifted))
		firstRun := -1
		for i := range runs {
			if ends[i] <= matchStart {
				continue
			}
			if starts[i] >= matchEnd {
				break
			}
			if firstRun < 0 {
				firstRun = i
				prefix := runs[i].Text[:matchStart-starts[i]]
				suffix := ""
				if ends[i] > matchEnd {
					suffix = runs[i].Text[matchEnd-starts[i]:]
				}
				runs[i].Text = prefix + val + suffix
			} else if ends[i] <= matchEnd {
				runs[i].Text = ""
			} else {
				runs[i].Text = runs[i].Text[matchEnd-starts[i]:]
			}
		}
		count++
		searchFrom = matchStart + len(val)
	}
	return count
}

// docxReplaceShapeRegexp 递归对形状文本框及其子形状执行跨Run正则替换
// 入参: sh 形状指针, re 正则表达式对象, repl 替换模板字符串
// 返回: int 实际替换次数
func docxReplaceShapeRegexp(sh *WordShape, re *regexp.Regexp, repl string) int {
	if sh == nil {
		return 0
	}
	total := docxReplaceBlocksRegexp(sh.Blocks, re, repl)
	for i := range sh.Paragraphs {
		total += docxReplaceParagraphRegexp(&sh.Paragraphs[i], re, repl)
	}
	for _, ch := range sh.Children {
		total += docxReplaceShapeRegexp(ch, re, repl)
	}
	return total
}

// docxReplaceParagraphRegexp 在单个段落内执行跨Run正则表达式替换并返回替换次数
// 入参: p 段落指针, re 正则表达式对象, repl 替换模板字符串
// 返回: int 实际替换次数
func docxReplaceParagraphRegexp(p *WordParagraph, re *regexp.Regexp, repl string) int {
	if p == nil || re == nil || len(p.Runs) == 0 {
		return 0
	}
	total := 0
	isTextRun := func(r WordRun) bool {
		return !r.Tab && r.PTab == nil && !r.Break && !r.PageBreak && !r.ColumnBreak && r.Image == nil && r.Shape == nil && r.Math == nil && r.Ruby == nil && r.Chart == nil && r.SmartArt == nil && r.VML == nil && r.SDT == nil && r.FormField == nil && r.Control == nil && r.SignatureLine == nil && !r.IsFootnoteRef && !r.IsEndnoteRef && r.tocFieldRole == ""
	}
	for i := range p.Runs {
		if p.Runs[i].SDT != nil {
			tmp := &WordParagraph{Runs: p.Runs[i].SDT.Runs}
			total += docxReplaceParagraphRegexp(tmp, re, repl)
			p.Runs[i].SDT.Runs = tmp.Runs
		}
		if p.Runs[i].Shape != nil {
			total += docxReplaceShapeRegexp(p.Runs[i].Shape, re, repl)
		}
		if p.Runs[i].SmartArt != nil && p.Runs[i].SmartArt.Parts != nil {
			saTxt := extractSmartArtText(p.Runs[i].SmartArt.Parts)
			if saTxt != "" {
				found := re.FindAllString(saTxt, -1)
				if len(found) > 0 {
					rm := make(map[string]string, len(found))
					for _, m := range found {
						rm[m] = re.ReplaceAllString(m, repl)
					}
					total += replaceSmartArtText(p.Runs[i].SmartArt.Parts, rm)
				}
			}
		}
		if p.Runs[i].VML != nil {
			for k, blks := range p.Runs[i].VML.textBoxes {
				total += docxReplaceBlocksRegexp(blks, re, repl)
				p.Runs[i].VML.textBoxes[k] = blks
			}
		}
	}
	idx := 0
	spanReplaced := 0
	for idx < len(p.Runs) {
		if !isTextRun(p.Runs[idx]) {
			idx++
			continue
		}
		segStart := idx
		for idx < len(p.Runs) && isTextRun(p.Runs[idx]) {
			idx++
		}
		spanReplaced += docxReplaceRunSpanRegexp(p.Runs[segStart:idx], re, repl)
	}
	total += spanReplaced
	if spanReplaced > 0 {
		p.Runs = docxSplitRunsNewlines(p.Runs)
		cleaned := p.Runs[:0]
		for _, r := range p.Runs {
			if isTextRun(r) && r.Text == "" && !docxIsFunctionalEmptyRun(r) {
				continue
			}
			cleaned = append(cleaned, r)
		}
		p.Runs = cleaned
	}
	return total
}

// docxReplaceBlocksRegexp 递归对块列表（含表格与SDT）执行跨Run正则替换
// 入参: blocks 块列表, re 正则表达式对象, repl 替换模板字符串
// 返回: int 实际替换次数
func docxReplaceBlocksRegexp(blocks []WordBlock, re *regexp.Regexp, repl string) int {
	total := 0
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			total += docxReplaceParagraphRegexp(blocks[i].Paragraph, re, repl)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					total += docxReplaceBlocksRegexp(blocks[i].Table.Rows[ri].Cells[ci].Blocks, re, repl)
				}
			}
		}
		if blocks[i].SDT != nil {
			total += docxReplaceBlocksRegexp(blocks[i].SDT.Blocks, re, repl)
		}
	}
	return total
}

// docxApplyImageDataUpdate 将新图像字节及规范化格式应用到目标WordImage指针
// 入参: im 目标图片指针, imgData 新图像字节数据, ext 目标扩展名
func docxApplyImageDataUpdate(im *WordImage, imgData []byte, ext string) {
	if im == nil {
		return
	}
	detExt, _ := detectMediaExtAndMIME(imgData, ext)
	if detExt == "" {
		detExt = strings.ToLower(strings.TrimPrefix(strings.TrimSpace(ext), "."))
	}
	if detExt == "" {
		detExt = "png"
	}
	im.Format = detExt
	if detExt == "svg" {
		im.SVGData = bytes.Clone(imgData)
		im.Data = bytes.Clone(imgData)
	} else {
		im.SVGData = nil
		im.Data = bytes.Clone(imgData)
	}
	if (im.Width <= 0 || im.Height <= 0) && len(imgData) > 0 {
		if info, err := baseimg.Probe(imgData); err == nil && info.Width > 0 && info.Height > 0 {
			dpiX, dpiY := info.DPIX, info.DPIY
			if dpiX <= 0 {
				dpiX = 96.0
			}
			if dpiY <= 0 {
				dpiY = 96.0
			}
			if im.Width <= 0 {
				im.Width = float64(info.Width) * 72.0 / dpiX
			}
			if im.Height <= 0 {
				im.Height = float64(info.Height) * 72.0 / dpiY
			}
		}
	}
}

// docxReplaceShapeImageByAlt 递归按Alt文本替换形状及子形状组合中的图片字节
// 入参: sh 形状指针, altText 目标替代文本, imgData 新图像字节数据, ext 目标扩展名
// 返回: int 实际替换次数
func docxReplaceShapeImageByAlt(sh *WordShape, altText string, imgData []byte, ext string) int {
	if sh == nil {
		return 0
	}
	total := docxReplaceBlocksImageByAlt(sh.Blocks, altText, imgData, ext)
	for i := range sh.Paragraphs {
		total += docxReplaceRunsImageByAlt(sh.Paragraphs[i].Runs, altText, imgData, ext)
	}
	for _, im := range sh.ChildImages {
		if im != nil && im.Alt == altText {
			docxApplyImageDataUpdate(im, imgData, ext)
			total++
		}
	}
	for _, ch := range sh.Children {
		total += docxReplaceShapeImageByAlt(ch, altText, imgData, ext)
	}
	return total
}

// docxReplaceRunsImageByAlt 遍历Run切片按Alt文本替换匹配图片数据
// 入参: runs 文本Run切片, altText 目标替代文本, imgData 新图像字节数据, ext 目标扩展名
// 返回: int 实际替换次数
func docxReplaceRunsImageByAlt(runs []WordRun, altText string, imgData []byte, ext string) int {
	total := 0
	for i := range runs {
		if runs[i].Image != nil && runs[i].Image.Alt == altText {
			docxApplyImageDataUpdate(runs[i].Image, imgData, ext)
			total++
		}
		if runs[i].Shape != nil {
			total += docxReplaceShapeImageByAlt(runs[i].Shape, altText, imgData, ext)
		}
		if runs[i].SDT != nil {
			total += docxReplaceRunsImageByAlt(runs[i].SDT.Runs, altText, imgData, ext)
		}
		if runs[i].VML != nil {
			for _, blks := range runs[i].VML.textBoxes {
				total += docxReplaceBlocksImageByAlt(blks, altText, imgData, ext)
			}
		}
	}
	return total
}

// docxReplaceBlocksImageByAlt 递归在块切片（正文、表格、SDT）内按Alt文本替换占位图片
// 入参: blocks 块列表, altText 目标替代文本, imgData 新图像字节数据, ext 目标扩展名
// 返回: int 实际替换次数
func docxReplaceBlocksImageByAlt(blocks []WordBlock, altText string, imgData []byte, ext string) int {
	total := 0
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			total += docxReplaceRunsImageByAlt(blocks[i].Paragraph.Runs, altText, imgData, ext)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					total += docxReplaceBlocksImageByAlt(blocks[i].Table.Rows[ri].Cells[ci].Blocks, altText, imgData, ext)
				}
			}
		}
		if blocks[i].SDT != nil {
			total += docxReplaceBlocksImageByAlt(blocks[i].SDT.Blocks, altText, imgData, ext)
		}
	}
	return total
}

// docxRestoreRunFromPrev 将Run格式属性恢复为变更前旧属性快照同时保留文本、媒体与继承默认值
// 入参: dst 待恢复Run指针, prev 变更前旧属性快照指针
func docxRestoreRunFromPrev(dst, prev *WordRun) {
	if dst == nil || prev == nil {
		return
	}
	dst.StyleID = prev.StyleID
	if prev.FontFamily != "" {
		dst.FontFamily = prev.FontFamily
	}
	if prev.FontSize > 0 {
		dst.FontSize = prev.FontSize
		dst.directFontSize = prev.directFontSize
		dst.parsedFontSize = prev.parsedFontSize
	} else {
		dst.directFontSize = false
	}
	dst.Bold = prev.Bold
	dst.Italic = prev.Italic
	dst.Underline = prev.Underline
	dst.Strikeout = prev.Strikeout
	dst.Superscript = prev.Superscript
	dst.Subscript = prev.Subscript
	if prev.Color.A > 0 {
		dst.Color = prev.Color
		dst.ColorAuto = prev.ColorAuto
		dst.hasExplicitColor = prev.hasExplicitColor
		dst.directColor = prev.directColor
		dst.parsedColor = prev.parsedColor
	} else if prev.ColorAuto {
		dst.Color = gfxgo.Color{A: 1}
		dst.ColorAuto = true
		dst.hasExplicitColor = false
		dst.directColor = false
	} else {
		if dst.Color.A == 0 || dst.directColor {
			dst.Color = gfxgo.Color{A: 1}
		}
		dst.ColorAuto = false
		dst.hasExplicitColor = false
		dst.directColor = false
	}
	dst.ThemeColor = prev.ThemeColor
	dst.ThemeTint = prev.ThemeTint
	dst.ThemeShade = prev.ThemeShade
	dst.Highlight = cloneColorPtr(prev.Highlight)
	dst.FontAscii = prev.FontAscii
	dst.FontHAnsi = prev.FontHAnsi
	dst.FontEastAsia = prev.FontEastAsia
	dst.FontCS = prev.FontCS
	dst.FontAsciiTheme = prev.FontAsciiTheme
	dst.FontHAnsiTheme = prev.FontHAnsiTheme
	dst.FontEastAsiaTheme = prev.FontEastAsiaTheme
	dst.FontCSTheme = prev.FontCSTheme
	dst.Lang = prev.Lang
	dst.Shading = cloneColorPtr(prev.Shading)
	dst.ShadingPaint = cloneScenePaintPtr(prev.ShadingPaint)
	dst.UnderlineStyle = prev.UnderlineStyle
	dst.UnderlineColor = cloneColorPtr(prev.UnderlineColor)
	dst.DoubleStrike = prev.DoubleStrike
	dst.EmphasisMark = prev.EmphasisMark
	dst.CharSpacing = prev.CharSpacing
	dst.CharScaleX = prev.CharScaleX
	dst.Position = prev.Position
	dst.Kern = prev.Kern
	dst.SnapToGrid = docxCloneBoolPtr(prev.SnapToGrid)
	dst.OpenType = cloneOpenTypeFeaturesPtr(prev.OpenType)
	dst.FitText = prev.FitText
	dst.FitTextID = prev.FitTextID
	dst.Caps = prev.Caps
	dst.SmallCaps = prev.SmallCaps
	dst.Hidden = prev.Hidden
	dst.WebHidden = prev.WebHidden
	dst.Shadow = prev.Shadow
	dst.Outline = prev.Outline
	dst.Emboss = prev.Emboss
	dst.Imprint = prev.Imprint
	dst.EastAsianVert = prev.EastAsianVert
	dst.EastAsianVertCompress = prev.EastAsianVertCompress
	dst.EastAsianCombine = prev.EastAsianCombine
	dst.EastAsianCombineBrackets = prev.EastAsianCombineBrackets
	dst.EastAsianLayoutID = prev.EastAsianLayoutID
	dst.ExplicitBold = prev.ExplicitBold
	dst.ExplicitItalic = prev.ExplicitItalic
	dst.ExplicitStrikeout = prev.ExplicitStrikeout
	dst.ExplicitDoubleStrike = prev.ExplicitDoubleStrike
	dst.ExplicitCaps = prev.ExplicitCaps
	dst.ExplicitSmallCaps = prev.ExplicitSmallCaps
	dst.ExplicitHidden = prev.ExplicitHidden
	dst.ExplicitWebHidden = prev.ExplicitWebHidden
	dst.ExplicitEmboss = prev.ExplicitEmboss
	dst.ExplicitImprint = prev.ExplicitImprint
	dst.ExplicitUnderline = prev.ExplicitUnderline
	dst.Border = cloneSceneStrokePtr(prev.Border)
	dst.Fill = cloneScenePaintPtr(prev.Fill)
	dst.Stroke = cloneSceneStrokePtr(prev.Stroke)
	dst.Effects = cloneSceneEffectsPtr(prev.Effects)
	dst.RTL = prev.RTL
	dst.directFontAscii = prev.directFontAscii
	dst.directFontHAnsi = prev.directFontHAnsi
	dst.directFontEA = prev.directFontEA
	dst.directFontCS = prev.directFontCS
	if prev.parsedFontFamily != "" {
		dst.parsedFontFamily = prev.parsedFontFamily
	}
}

// docxRestoreParagraphFromPrev 将段落格式属性恢复为变更前旧属性快照同时保留Runs、书签批注与继承默认属性
// 入参: dst 待恢复段落指针, prev 变更前旧属性快照指针
func docxRestoreParagraphFromPrev(dst, prev *WordParagraph) {
	if dst == nil || prev == nil {
		return
	}
	dst.StyleID = prev.StyleID
	dst.OutlineLevel = prev.OutlineLevel
	dst.ExplicitOutlineLevel = prev.ExplicitOutlineLevel
	if prev.Align != "" || prev.ExplicitAlign {
		dst.Align = prev.Align
		dst.ExplicitAlign = prev.ExplicitAlign
	} else {
		dst.ExplicitAlign = false
	}
	if prev.TextAlign != "" {
		dst.TextAlign = prev.TextAlign
	}
	if prev.SpaceBefore != 0 || prev.ExplicitSpaceBefore {
		dst.SpaceBefore = prev.SpaceBefore
		dst.ExplicitSpaceBefore = prev.ExplicitSpaceBefore
	} else if dst.ExplicitSpaceBefore {
		dst.SpaceBefore = 0
		dst.ExplicitSpaceBefore = false
	}
	if prev.SpaceAfter != 0 || prev.ExplicitSpaceAfter {
		dst.SpaceAfter = prev.SpaceAfter
		dst.ExplicitSpaceAfter = prev.ExplicitSpaceAfter
	} else if dst.ExplicitSpaceAfter {
		dst.SpaceAfter = 0
		dst.ExplicitSpaceAfter = false
	}
	dst.SpaceBeforeLines = prev.SpaceBeforeLines
	dst.SpaceAfterLines = prev.SpaceAfterLines
	dst.BeforeAutoSpacing = docxCloneBoolPtr(prev.BeforeAutoSpacing)
	dst.AfterAutoSpacing = docxCloneBoolPtr(prev.AfterAutoSpacing)
	if prev.LineSpacing > 0 {
		dst.LineSpacing = prev.LineSpacing
		dst.LineRule = prev.LineRule
	} else if prev.LineRule != "" {
		dst.LineRule = prev.LineRule
	}
	if prev.IndentLeft != 0 || prev.ExplicitIndentLeft {
		dst.IndentLeft = prev.IndentLeft
		dst.ExplicitIndentLeft = prev.ExplicitIndentLeft
	} else if dst.ExplicitIndentLeft {
		dst.IndentLeft = 0
		dst.ExplicitIndentLeft = false
	}
	if prev.IndentRight != 0 || prev.ExplicitIndentRight {
		dst.IndentRight = prev.IndentRight
		dst.ExplicitIndentRight = prev.ExplicitIndentRight
	} else if dst.ExplicitIndentRight {
		dst.IndentRight = 0
		dst.ExplicitIndentRight = false
	}
	if prev.FirstLine != 0 || prev.ExplicitFirstLine {
		dst.FirstLine = prev.FirstLine
		dst.ExplicitFirstLine = prev.ExplicitFirstLine
	} else if dst.ExplicitFirstLine {
		dst.FirstLine = 0
		dst.ExplicitFirstLine = false
	}
	dst.LeftChars = prev.LeftChars
	dst.RightChars = prev.RightChars
	dst.FirstLineChars = prev.FirstLineChars
	dst.HangingChars = prev.HangingChars
	dst.MirrorIndents = prev.MirrorIndents
	dst.AdjustRightIndent = docxCloneBoolPtr(prev.AdjustRightIndent)
	dst.Collapsed = prev.Collapsed
	dst.KeepNext = prev.KeepNext
	dst.KeepLines = prev.KeepLines
	dst.PageBreakBefore = prev.PageBreakBefore
	dst.SuppressLineNumbers = prev.SuppressLineNumbers
	dst.SuppressAutoHyphens = prev.SuppressAutoHyphens
	dst.TextBoxTightWrap = prev.TextBoxTightWrap
	dst.Shading = cloneColorPtr(prev.Shading)
	dst.ShadingPaint = cloneScenePaintPtr(prev.ShadingPaint)
	for i := 0; i < 4; i++ {
		dst.Borders[i] = cloneSceneStrokePtr(prev.Borders[i])
		dst.ExplicitBorders[i] = prev.ExplicitBorders[i]
		dst.BorderStyles[i] = prev.BorderStyles[i]
		dst.BorderSpace[i] = prev.BorderSpace[i]
	}
	dst.BorderBetween = cloneSceneStrokePtr(prev.BorderBetween)
	dst.BorderBetweenStyle = prev.BorderBetweenStyle
	dst.BorderBetweenSpace = prev.BorderBetweenSpace
	dst.ExplicitContextualSpacing = prev.ExplicitContextualSpacing
	dst.ContextualSpacing = prev.ContextualSpacing
	dst.WidowControl = docxCloneBoolPtr(prev.WidowControl)
	dst.SnapToGrid = docxCloneBoolPtr(prev.SnapToGrid)
	dst.RTL = prev.RTL
	dst.TabStops = append([]WordTabStop(nil), prev.TabStops...)
	if prev.DropCap != nil {
		dc := *prev.DropCap
		dst.DropCap = &dc
	} else {
		dst.DropCap = nil
	}
	if prev.Frame != nil {
		fr := *prev.Frame
		dst.Frame = &fr
	} else {
		dst.Frame = nil
	}
	dst.ListID = prev.ListID
	dst.ListLevel = prev.ListLevel
	dst.Kinsoku = docxCloneBoolPtr(prev.Kinsoku)
	dst.WordWrap = docxCloneBoolPtr(prev.WordWrap)
	dst.AutoSpaceDE = docxCloneBoolPtr(prev.AutoSpaceDE)
	dst.AutoSpaceDN = docxCloneBoolPtr(prev.AutoSpaceDN)
	dst.HangingPunct = docxCloneBoolPtr(prev.HangingPunct)
	dst.TopLinePunct = docxCloneBoolPtr(prev.TopLinePunct)
}

// docxSnapshotSplitStates 递归采集表格行拆页各单元格的blockIdx/curLineIdx/curTblRowIdx进度指纹以精确检测零推进
// 入参: states 单元格拆页状态切片
// 返回: []int 扁平化进度指纹切片
func docxSnapshotSplitStates(states []*docxCellSplitState) []int {
	var snap []int
	var walk func(list []*docxCellSplitState)
	walk = func(list []*docxCellSplitState) {
		snap = append(snap, len(list))
		for _, st := range list {
			if st == nil {
				snap = append(snap, -1)
				continue
			}
			doneFlag := 0
			if st.done {
				doneFlag = 1
			}
			vertFlag := 0
			if st.curVertDone {
				vertFlag = 1
			}
			snap = append(snap, doneFlag, st.blockIdx, st.curLineIdx, st.curTblRowIdx, vertFlag)
			walk(st.curSubRowStates)
		}
	}
	walk(states)
	return snap
}

// docxSplitProgressEqual 判断两次表格拆页进度指纹是否完全一致（用于zeroProgress护栏）
// 入参: a 拆页前进度指纹, b 拆页后进度指纹
// 返回: bool 是否完全无推进
func docxSplitProgressEqual(a, b []int) bool {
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

// docxRestoreSectionFromPrev 将分节页面与布局属性恢复为变更前旧属性快照同时保留节内块流与页眉页脚
// 入参: dst 待恢复节指针, prev 变更前旧属性快照指针
func docxRestoreSectionFromPrev(dst, prev *WordSection) {
	if dst == nil || prev == nil {
		return
	}
	if prev.PageWidth > 0 {
		dst.PageWidth = prev.PageWidth
	}
	if prev.PageHeight > 0 {
		dst.PageHeight = prev.PageHeight
	}
	dst.Landscape = prev.Landscape
	dst.MarginTop = prev.MarginTop
	dst.MarginBottom = prev.MarginBottom
	dst.MarginLeft = prev.MarginLeft
	dst.MarginRight = prev.MarginRight
	dst.HeaderDist = prev.HeaderDist
	dst.FooterDist = prev.FooterDist
	dst.DifferentFirst = prev.DifferentFirst
	dst.DifferentOddEven = prev.DifferentOddEven
	dst.SectionType = prev.SectionType
	dst.Gutter = prev.Gutter
	dst.GutterTop = prev.GutterTop
	if prev.Columns != nil {
		cc := *prev.Columns
		if len(prev.Columns.Cols) > 0 {
			cc.Cols = append([]WordColumn(nil), prev.Columns.Cols...)
		}
		dst.Columns = &cc
	} else {
		dst.Columns = nil
	}
	dst.PageNumStart = prev.PageNumStart
	dst.HasPageNumStart = prev.HasPageNumStart
	dst.PageNumFormat = prev.PageNumFormat
	if prev.PageBorders != nil {
		pb := *prev.PageBorders
		for i := 0; i < 4; i++ {
			pb.Borders[i] = cloneSceneStrokePtr(prev.PageBorders.Borders[i])
		}
		dst.PageBorders = &pb
	} else {
		dst.PageBorders = nil
	}
	if prev.DocGrid != nil {
		dg := *prev.DocGrid
		dst.DocGrid = &dg
	} else {
		dst.DocGrid = nil
	}
	dst.TextDirection = prev.TextDirection
	dst.VerticalAlign = prev.VerticalAlign
	dst.RTL = prev.RTL
	dst.Background = cloneColorPtr(prev.Background)
	if prev.FootnoteProperties != nil {
		fp := *prev.FootnoteProperties
		dst.FootnoteProperties = &fp
	} else {
		dst.FootnoteProperties = nil
	}
	if prev.EndnoteProperties != nil {
		ep := *prev.EndnoteProperties
		dst.EndnoteProperties = &ep
	} else {
		dst.EndnoteProperties = nil
	}
	if prev.LineNumbers != nil {
		ln := *prev.LineNumbers
		dst.LineNumbers = &ln
	} else {
		dst.LineNumbers = nil
	}
}

// docxRestoreTableFromPrev 将表格属性恢复为变更前旧属性快照同时保留表格行与列网格
// 入参: dst 待恢复表格指针, prev 变更前旧属性快照指针
func docxRestoreTableFromPrev(dst, prev *WordTable) {
	if dst == nil || prev == nil {
		return
	}
	dst.Align = prev.Align
	dst.Indent = prev.Indent
	dst.Width = prev.Width
	dst.WidthType = prev.WidthType
	dst.LayoutFixed = prev.LayoutFixed
	dst.HasLayout = prev.HasLayout
	dst.CellSpacing = prev.CellSpacing
	dst.DefaultPadding = prev.DefaultPadding
	dst.HasDefaultPadding = prev.HasDefaultPadding
	dst.Shading = cloneColorPtr(prev.Shading)
	dst.ShadingPaint = cloneScenePaintPtr(prev.ShadingPaint)
	dst.StyleID = prev.StyleID
	dst.RTL = prev.RTL
	for i := 0; i < 6; i++ {
		dst.Borders[i] = cloneSceneStrokePtr(prev.Borders[i])
		dst.ExplicitBorders[i] = prev.ExplicitBorders[i]
		dst.BorderStyles[i] = prev.BorderStyles[i]
	}
	if prev.Look != nil {
		lk := *prev.Look
		dst.Look = &lk
	} else {
		dst.Look = nil
	}
	if prev.Floating != nil {
		fl := *prev.Floating
		dst.Floating = &fl
	} else {
		dst.Floating = nil
	}
}

// docxRestoreRowFromPrev 将表格行属性恢复为变更前旧属性快照同时保留行内单元格内容
// 入参: dst 待恢复行指针, prev 变更前旧属性快照指针
func docxRestoreRowFromPrev(dst, prev *WordTableRow) {
	if dst == nil || prev == nil {
		return
	}
	dst.Height = prev.Height
	dst.ExactHeight = prev.ExactHeight
	dst.CantSplit = prev.CantSplit
	dst.IsHeader = prev.IsHeader
	dst.GridBefore = prev.GridBefore
	dst.GridAfter = prev.GridAfter
	dst.WidthBefore = prev.WidthBefore
	dst.WidthAfter = prev.WidthAfter
}

// docxRestoreCellFromPrev 将单元格属性恢复为变更前旧属性快照同时保留单元格块内容
// 入参: dst 待恢复单元格指针, prev 变更前旧属性快照指针
func docxRestoreCellFromPrev(dst, prev *WordTableCell) {
	if dst == nil || prev == nil {
		return
	}
	dst.Width = prev.Width
	dst.WidthPct = prev.WidthPct
	dst.VAlign = prev.VAlign
	dst.Shading = cloneColorPtr(prev.Shading)
	dst.ShadingPaint = cloneScenePaintPtr(prev.ShadingPaint)
	dst.Padding = prev.Padding
	dst.HasPadding = prev.HasPadding
	dst.TextDirection = prev.TextDirection
	dst.NoWrap = prev.NoWrap
	for i := 0; i < 4; i++ {
		dst.Borders[i] = cloneSceneStrokePtr(prev.Borders[i])
		dst.ExplicitBorders[i] = prev.ExplicitBorders[i]
		dst.BorderStyles[i] = prev.BorderStyles[i]
	}
	dst.DiagTLBR = cloneSceneStrokePtr(prev.DiagTLBR)
	dst.DiagBLTR = cloneSceneStrokePtr(prev.DiagBLTR)
}

// docxRecordRevHit 记录命中处理的修订条目并返回是否为新计数条目（对同ID同类型跨Run修订去重计数）
// 入参: rev 命中的修订指针, seen 已统计键集合
// 返回: int 新增计数（0或1）
func docxRecordRevHit(rev *WordRevision, seen map[string]bool) int {
	if rev == nil {
		return 0
	}
	if rev.ID > 0 {
		key := strings.ToLower(strings.TrimSpace(rev.Type)) + ":" + strconv.Itoa(rev.ID)
		if seen[key] {
			return 0
		}
		seen[key] = true
	}
	return 1
}

// docxCollectRunsRevisions 递归收集Run切片及其嵌套SDT、形状与VML文本框中的全部修订记录
// 入参: runs 文本Run切片, out 输出收集切片指针
func docxCollectRunsRevisions(runs []WordRun, out *[]WordRevision) {
	for i := range runs {
		r := &runs[i]
		if r.Revision != nil {
			*out = append(*out, *docxCloneRevision(r.Revision))
		}
		if r.FormatRevision != nil {
			*out = append(*out, *docxCloneRevision(r.FormatRevision))
		}
		if r.SDT != nil {
			docxCollectRunsRevisions(r.SDT.Runs, out)
		}
		if r.Shape != nil {
			docxCollectShapeRevisions(r.Shape, out)
		}
		if r.VML != nil {
			for _, blks := range r.VML.textBoxes {
				docxCollectBlocksRevisions(blks, out)
			}
		}
	}
}

// docxCollectShapeRevisions 递归收集形状及其子形状文本框内的全部修订记录
// 入参: sh 形状指针, out 输出收集切片指针
func docxCollectShapeRevisions(sh *WordShape, out *[]WordRevision) {
	if sh == nil {
		return
	}
	docxCollectBlocksRevisions(sh.Blocks, out)
	for i := range sh.Paragraphs {
		if sh.Paragraphs[i].Revision != nil {
			*out = append(*out, *docxCloneRevision(sh.Paragraphs[i].Revision))
		}
		if sh.Paragraphs[i].MarkRun != nil {
			if sh.Paragraphs[i].MarkRun.Revision != nil {
				*out = append(*out, *docxCloneRevision(sh.Paragraphs[i].MarkRun.Revision))
			}
			if sh.Paragraphs[i].MarkRun.FormatRevision != nil {
				*out = append(*out, *docxCloneRevision(sh.Paragraphs[i].MarkRun.FormatRevision))
			}
		}
		docxCollectRunsRevisions(sh.Paragraphs[i].Runs, out)
	}
	for _, ch := range sh.Children {
		docxCollectShapeRevisions(ch, out)
	}
}

// docxCollectBlocksRevisions 递归收集块树（正文、表格、SDT与结构格式修订）中的全部修订记录
// 入参: blocks 块列表, out 输出收集切片指针
func docxCollectBlocksRevisions(blocks []WordBlock, out *[]WordRevision) {
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			if blocks[i].Paragraph.Revision != nil {
				*out = append(*out, *docxCloneRevision(blocks[i].Paragraph.Revision))
			}
			if blocks[i].Paragraph.MarkRun != nil {
				if blocks[i].Paragraph.MarkRun.Revision != nil {
					*out = append(*out, *docxCloneRevision(blocks[i].Paragraph.MarkRun.Revision))
				}
				if blocks[i].Paragraph.MarkRun.FormatRevision != nil {
					*out = append(*out, *docxCloneRevision(blocks[i].Paragraph.MarkRun.FormatRevision))
				}
			}
			docxCollectRunsRevisions(blocks[i].Paragraph.Runs, out)
		}
		if blocks[i].Table != nil {
			if blocks[i].Table.Revision != nil {
				*out = append(*out, *docxCloneRevision(blocks[i].Table.Revision))
			}
			if blocks[i].Table.GridRevision != nil {
				*out = append(*out, *docxCloneRevision(blocks[i].Table.GridRevision))
			}
			for ri := range blocks[i].Table.Rows {
				row := &blocks[i].Table.Rows[ri]
				if row.Revision != nil {
					*out = append(*out, *docxCloneRevision(row.Revision))
				}
				for ci := range row.Cells {
					if row.Cells[ci].Revision != nil {
						*out = append(*out, *docxCloneRevision(row.Cells[ci].Revision))
					}
					if row.Cells[ci].CellRevision != nil {
						*out = append(*out, *docxCloneRevision(row.Cells[ci].CellRevision))
					}
					docxCollectBlocksRevisions(row.Cells[ci].Blocks, out)
				}
			}
		}
		if blocks[i].SDT != nil {
			docxCollectBlocksRevisions(blocks[i].SDT.Blocks, out)
		}
	}
}

// docxProcessRunsRevisionsMatch 按匹配条件接受或拒绝Run切片中的内容与格式修订（拒绝rPrChange时恢复旧属性快照）
// 入参: runs 文本Run切片, accept 是否接受修订（false表示拒绝）, match 修订筛选谓词（nil表示匹配全部）, seen 已统计修订键集合
// 返回: []WordRun 处理后Run切片, int 命中处理条数
func docxProcessRunsRevisionsMatch(runs []WordRun, accept bool, match func(*WordRevision) bool, seen map[string]bool) ([]WordRun, int) {
	if len(runs) == 0 {
		return runs, 0
	}
	count := 0
	out := make([]WordRun, 0, len(runs))
	for _, r := range runs {
		if r.SDT != nil {
			var n int
			r.SDT.Runs, n = docxProcessRunsRevisionsMatch(r.SDT.Runs, accept, match, seen)
			count += n
		}
		if r.Shape != nil {
			count += docxProcessShapeRevisionsMatch(r.Shape, accept, match, seen)
		}
		if r.VML != nil {
			for k, blks := range r.VML.textBoxes {
				count += docxProcessBlocksRevisionsMatch(blks, accept, match, seen)
				r.VML.textBoxes[k] = blks
			}
		}
		if r.Revision != nil && (match == nil || match(r.Revision)) {
			count += docxRecordRevHit(r.Revision, seen)
			typ := strings.ToLower(strings.TrimSpace(r.Revision.Type))
			if accept {
				if typ == "del" || typ == "movefrom" {
					continue
				}
				r.Revision = nil
			} else {
				if typ == "ins" || typ == "moveto" {
					continue
				}
				r.Revision = nil
			}
		}
		if r.FormatRevision != nil && (match == nil || match(r.FormatRevision)) {
			count += docxRecordRevHit(r.FormatRevision, seen)
			if !accept && r.FormatRevision.PrevRun != nil {
				docxRestoreRunFromPrev(&r, r.FormatRevision.PrevRun)
			}
			r.FormatRevision = nil
		}
		out = append(out, r)
	}
	return out, count
}

// docxProcessShapeRevisionsMatch 按匹配条件递归处理形状及其子形状文本框内的修订
// 入参: sh 形状指针, accept 是否接受修订（false表示拒绝）, match 修订筛选谓词, seen 已统计修订键集合
// 返回: int 命中处理条数
func docxProcessShapeRevisionsMatch(sh *WordShape, accept bool, match func(*WordRevision) bool, seen map[string]bool) int {
	if sh == nil {
		return 0
	}
	count := docxProcessBlocksRevisionsMatch(sh.Blocks, accept, match, seen)
	for i := range sh.Paragraphs {
		p := &sh.Paragraphs[i]
		if p.Revision != nil && (match == nil || match(p.Revision)) {
			count += docxRecordRevHit(p.Revision, seen)
			if !accept && p.Revision.PrevParagraph != nil {
				docxRestoreParagraphFromPrev(p, p.Revision.PrevParagraph)
			}
			p.Revision = nil
		}
		if p.MarkRun != nil {
			if p.MarkRun.Revision != nil && (match == nil || match(p.MarkRun.Revision)) {
				count += docxRecordRevHit(p.MarkRun.Revision, seen)
				if !accept && p.MarkRun.Revision.PrevRun != nil {
					docxRestoreRunFromPrev(p.MarkRun, p.MarkRun.Revision.PrevRun)
				}
				p.MarkRun.Revision = nil
			}
			if p.MarkRun.FormatRevision != nil && (match == nil || match(p.MarkRun.FormatRevision)) {
				count += docxRecordRevHit(p.MarkRun.FormatRevision, seen)
				if !accept && p.MarkRun.FormatRevision.PrevRun != nil {
					docxRestoreRunFromPrev(p.MarkRun, p.MarkRun.FormatRevision.PrevRun)
				}
				p.MarkRun.FormatRevision = nil
			}
		}
		var n int
		p.Runs, n = docxProcessRunsRevisionsMatch(p.Runs, accept, match, seen)
		count += n
	}
	for _, ch := range sh.Children {
		count += docxProcessShapeRevisionsMatch(ch, accept, match, seen)
	}
	return count
}

// docxProcessBlocksRevisionsMatch 按匹配条件递归处理块树（正文、表格、SDT与结构格式修订）中的修订并支持属性快照回滚
// 入参: blocks 块列表, accept 是否接受修订（false表示拒绝）, match 修订筛选谓词, seen 已统计修订键集合
// 返回: int 命中处理条数
func docxProcessBlocksRevisionsMatch(blocks []WordBlock, accept bool, match func(*WordRevision) bool, seen map[string]bool) int {
	count := 0
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			p := blocks[i].Paragraph
			if p.Revision != nil && (match == nil || match(p.Revision)) {
				count += docxRecordRevHit(p.Revision, seen)
				if !accept && p.Revision.PrevParagraph != nil {
					docxRestoreParagraphFromPrev(p, p.Revision.PrevParagraph)
				}
				p.Revision = nil
			}
			if p.MarkRun != nil {
				if p.MarkRun.Revision != nil && (match == nil || match(p.MarkRun.Revision)) {
					count += docxRecordRevHit(p.MarkRun.Revision, seen)
					if !accept && p.MarkRun.Revision.PrevRun != nil {
						docxRestoreRunFromPrev(p.MarkRun, p.MarkRun.Revision.PrevRun)
					}
					p.MarkRun.Revision = nil
				}
				if p.MarkRun.FormatRevision != nil && (match == nil || match(p.MarkRun.FormatRevision)) {
					count += docxRecordRevHit(p.MarkRun.FormatRevision, seen)
					if !accept && p.MarkRun.FormatRevision.PrevRun != nil {
						docxRestoreRunFromPrev(p.MarkRun, p.MarkRun.FormatRevision.PrevRun)
					}
					p.MarkRun.FormatRevision = nil
				}
			}
			var n int
			p.Runs, n = docxProcessRunsRevisionsMatch(p.Runs, accept, match, seen)
			count += n
		}
		if blocks[i].Table != nil {
			tbl := blocks[i].Table
			if tbl.Revision != nil && (match == nil || match(tbl.Revision)) {
				count += docxRecordRevHit(tbl.Revision, seen)
				if !accept && tbl.Revision.PrevTable != nil {
					docxRestoreTableFromPrev(tbl, tbl.Revision.PrevTable)
				}
				tbl.Revision = nil
			}
			if tbl.GridRevision != nil && (match == nil || match(tbl.GridRevision)) {
				count += docxRecordRevHit(tbl.GridRevision, seen)
				if !accept && len(tbl.GridRevision.PrevGridCols) > 0 {
					tbl.ColWidths = append([]float64(nil), tbl.GridRevision.PrevGridCols...)
				}
				tbl.GridRevision = nil
			}
			keptRows := tbl.Rows[:0]
			for ri := range tbl.Rows {
				row := tbl.Rows[ri]
				if row.Revision != nil && (match == nil || match(row.Revision)) {
					count += docxRecordRevHit(row.Revision, seen)
					rt := strings.ToLower(strings.TrimSpace(row.Revision.Type))
					if accept && rt == "del" {
						continue
					}
					if !accept && rt == "ins" {
						continue
					}
					if !accept && row.Revision.PrevRow != nil {
						docxRestoreRowFromPrev(&row, row.Revision.PrevRow)
					}
					row.Revision = nil
				}
				keptCells := row.Cells[:0]
				for ci := range row.Cells {
					cell := row.Cells[ci]
					if cell.CellRevision != nil && (match == nil || match(cell.CellRevision)) {
						count += docxRecordRevHit(cell.CellRevision, seen)
						crt := strings.ToLower(strings.TrimSpace(cell.CellRevision.Type))
						if accept && crt == "celldel" {
							continue
						}
						if !accept && crt == "cellins" {
							continue
						}
						if !accept && crt == "cellmerge" {
							cell.VMergeContinue = strings.EqualFold(strings.TrimSpace(cell.CellRevision.VMergeOrig), "cont")
						}
						cell.CellRevision = nil
					}
					if cell.Revision != nil && (match == nil || match(cell.Revision)) {
						count += docxRecordRevHit(cell.Revision, seen)
						if !accept && cell.Revision.PrevCell != nil {
							docxRestoreCellFromPrev(&cell, cell.Revision.PrevCell)
						}
						cell.Revision = nil
					}
					count += docxProcessBlocksRevisionsMatch(cell.Blocks, accept, match, seen)
					keptCells = append(keptCells, cell)
				}
				row.Cells = keptCells
				keptRows = append(keptRows, row)
			}
			tbl.Rows = keptRows
			docxComputeTableRowSpans(tbl)
		}
		if blocks[i].SDT != nil {
			count += docxProcessBlocksRevisionsMatch(blocks[i].SDT.Blocks, accept, match, seen)
		}
	}
	return count
}

// docxProcessDocumentRevisions 按匹配谓词统一接受或拒绝整份文档中的修订并返回命中处理的修订条数
// 入参: d 文档对象指针, accept 是否接受修订（false表示拒绝）, match 修订筛选谓词（nil表示全部）
// 返回: int 命中处理的修订条数
func docxProcessDocumentRevisions(d *WordDocument, accept bool, match func(*WordRevision) bool) int {
	if d == nil {
		return 0
	}
	seen := make(map[string]bool)
	count := 0
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		if sec.Revision != nil && (match == nil || match(sec.Revision)) {
			count += docxRecordRevHit(sec.Revision, seen)
			if !accept && sec.Revision.PrevSection != nil {
				docxRestoreSectionFromPrev(sec, sec.Revision.PrevSection)
			}
			sec.Revision = nil
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				count += docxProcessBlocksRevisionsMatch(hf.Blocks, accept, match, seen)
			}
		}
		count += docxProcessBlocksRevisionsMatch(sec.Blocks, accept, match, seen)
	}
	for i := range d.Footnotes {
		count += docxProcessBlocksRevisionsMatch(d.Footnotes[i].Blocks, accept, match, seen)
	}
	for i := range d.Endnotes {
		count += docxProcessBlocksRevisionsMatch(d.Endnotes[i].Blocks, accept, match, seen)
	}
	for i := range d.Comments {
		count += docxProcessBlocksRevisionsMatch(d.Comments[i].Blocks, accept, match, seen)
	}
	return count
}

// docxFindSDTInBlocks 递归按匹配条件在块树与行内Run中查找首个满足条件的WordSDT
// 入参: blocks 块列表, match 内容控件匹配谓词函数
// 返回: *WordSDT 首个匹配的内容控件指针
func docxFindSDTInBlocks(blocks []WordBlock, match func(*WordSDT) bool) *WordSDT {
	var findInRuns func(runs []WordRun) *WordSDT
	findInRuns = func(runs []WordRun) *WordSDT {
		for i := range runs {
			if runs[i].SDT != nil {
				if match(runs[i].SDT) {
					return runs[i].SDT
				}
				if hit := findInRuns(runs[i].SDT.Runs); hit != nil {
					return hit
				}
			}
			if runs[i].Shape != nil {
				if hit := docxFindSDTInBlocks(runs[i].Shape.Blocks, match); hit != nil {
					return hit
				}
			}
		}
		return nil
	}
	for i := range blocks {
		if blocks[i].SDT != nil {
			if match(blocks[i].SDT) {
				return blocks[i].SDT
			}
			if hit := docxFindSDTInBlocks(blocks[i].SDT.Blocks, match); hit != nil {
				return hit
			}
		}
		if blocks[i].Paragraph != nil {
			if hit := findInRuns(blocks[i].Paragraph.Runs); hit != nil {
				return hit
			}
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					if hit := docxFindSDTInBlocks(blocks[i].Table.Rows[ri].Cells[ci].Blocks, match); hit != nil {
						return hit
					}
				}
			}
		}
	}
	return nil
}

// docxSetSDTText 更新内容控件的纯文本值或复选框状态并保留原有首段/首Run格式
// 入参: sdt 内容控件指针, text 目标文本或复选框状态文本
func docxSetSDTText(sdt *WordSDT, text string) {
	if sdt == nil {
		return
	}
	if strings.EqualFold(sdt.Type, "checkbox") {
		low := strings.ToLower(strings.TrimSpace(text))
		sdt.Checked = low == "1" || low == "true" || low == "yes" || low == "☑" || low == "x"
		sym := "☐"
		if sdt.Checked {
			sym = "☑"
		}
		text = sym
	}
	if len(sdt.Blocks) > 0 {
		var basePara *WordParagraph
		for i := range sdt.Blocks {
			if sdt.Blocks[i].Paragraph != nil {
				basePara = sdt.Blocks[i].Paragraph
				break
			}
		}
		if basePara == nil {
			basePara = &WordParagraph{}
		}
		var baseRun WordRun
		if len(basePara.Runs) > 0 {
			baseRun = basePara.Runs[0]
			baseRun.Image = nil
			baseRun.Shape = nil
			baseRun.Math = nil
			baseRun.SDT = nil
			baseRun.FieldInstr = ""
		}
		baseRun.Text = text
		basePara.Runs = []WordRun{baseRun}
		sdt.Blocks = []WordBlock{{Kind: "paragraph", Paragraph: basePara}}
		return
	}
	var baseRun WordRun
	if len(sdt.Runs) > 0 {
		baseRun = sdt.Runs[0]
		baseRun.Image = nil
		baseRun.Shape = nil
		baseRun.Math = nil
		baseRun.SDT = nil
		baseRun.FieldInstr = ""
	}
	baseRun.Text = text
	sdt.Runs = []WordRun{baseRun}
}

// docxStringSliceContains 判断字符串切片是否包含目标元素
// 入参: list 字符串切片, target 目标字符串
// 返回: bool 是否包含
func docxStringSliceContains(list []string, target string) bool {
	for _, s := range list {
		if s == target {
			return true
		}
	}
	return false
}

// docxRemoveStringFromSlice 从字符串切片移除所有匹配目标值的元素并返回是否存在匹配
// 入参: list 字符串切片, target 目标字符串
// 返回: []string 过滤后切片, bool 是否存在匹配项
func docxRemoveStringFromSlice(list []string, target string) ([]string, bool) {
	found := false
	out := list[:0]
	for _, s := range list {
		if s == target {
			found = true
			continue
		}
		out = append(out, s)
	}
	return out, found
}

// docxCollectBookmarkTextInBlocks 递归收集指定书签名称在块树内覆盖的Run级或段落级文本
// 入参: blocks 块列表, name 书签名称, runBuf Run级文本缓冲, paraBuf 段落级文本缓冲, foundRun 是否命中Run级标记指针, foundPara 是否命中段落级标记指针
func docxCollectBookmarkTextInBlocks(blocks []WordBlock, name string, runBuf, paraBuf *strings.Builder, foundRun, foundPara *bool) {
	var visitRuns func(runs []WordRun)
	visitRuns = func(runs []WordRun) {
		for _, r := range runs {
			if r.SDT != nil {
				visitRuns(r.SDT.Runs)
				continue
			}
			if docxStringSliceContains(r.BookmarkNames, name) {
				*foundRun = true
				runBuf.WriteString(r.Text)
			}
		}
	}
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			p := blocks[i].Paragraph
			visitRuns(p.Runs)
			if docxStringSliceContains(p.Bookmarks, name) {
				if *foundPara && paraBuf.Len() > 0 {
					paraBuf.WriteByte('\n')
				}
				*foundPara = true
				paraBuf.WriteString(docxParagraphPlainText(p))
			}
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					docxCollectBookmarkTextInBlocks(blocks[i].Table.Rows[ri].Cells[ci].Blocks, name, runBuf, paraBuf, foundRun, foundPara)
				}
			}
		}
		if blocks[i].SDT != nil {
			docxCollectBookmarkTextInBlocks(blocks[i].SDT.Blocks, name, runBuf, paraBuf, foundRun, foundPara)
		}
	}
}

// docxSetBookmarkTextInBlocks 在块树内替换指定书签范围（优先Run级其次段落级）的文本并返回是否命中
// 入参: blocks 块列表, name 书签名称, text 新文本内容
// 返回: bool 是否命中并完成替换
func docxSetBookmarkTextInBlocks(blocks []WordBlock, name, text string) bool {
	replacedRun := false
	var replaceInRuns func(runs []WordRun)
	replaceInRuns = func(runs []WordRun) {
		for i := range runs {
			if runs[i].SDT != nil {
				replaceInRuns(runs[i].SDT.Runs)
				continue
			}
			if docxStringSliceContains(runs[i].BookmarkNames, name) {
				if !replacedRun {
					runs[i].Text = text
					replacedRun = true
				} else {
					runs[i].Text = ""
				}
			}
		}
	}
	var walkRunLevel func(blks []WordBlock)
	walkRunLevel = func(blks []WordBlock) {
		for i := range blks {
			if blks[i].Paragraph != nil {
				replaceInRuns(blks[i].Paragraph.Runs)
			}
			if blks[i].Table != nil {
				for ri := range blks[i].Table.Rows {
					for ci := range blks[i].Table.Rows[ri].Cells {
						walkRunLevel(blks[i].Table.Rows[ri].Cells[ci].Blocks)
					}
				}
			}
			if blks[i].SDT != nil {
				walkRunLevel(blks[i].SDT.Blocks)
			}
		}
	}
	walkRunLevel(blocks)
	if replacedRun {
		return true
	}
	replacedPara := false
	var walkParaLevel func(blks []WordBlock)
	walkParaLevel = func(blks []WordBlock) {
		for i := range blks {
			if blks[i].Paragraph != nil && docxStringSliceContains(blks[i].Paragraph.Bookmarks, name) {
				p := blks[i].Paragraph
				if !replacedPara {
					var base WordRun
					if len(p.Runs) > 0 {
						base = p.Runs[0]
						base.Image = nil
						base.Shape = nil
						base.Math = nil
						base.SDT = nil
						base.FieldInstr = ""
					}
					base.Text = text
					p.Runs = []WordRun{base}
					replacedPara = true
				} else {
					p.Runs = nil
				}
			}
			if blks[i].Table != nil {
				for ri := range blks[i].Table.Rows {
					for ci := range blks[i].Table.Rows[ri].Cells {
						walkParaLevel(blks[i].Table.Rows[ri].Cells[ci].Blocks)
					}
				}
			}
			if blks[i].SDT != nil {
				walkParaLevel(blks[i].SDT.Blocks)
			}
		}
	}
	walkParaLevel(blocks)
	return replacedPara
}

// docxDeleteBookmarkInBlocks 递归从块树中移除指定书签名称的所有段落级与Run级引用
// 入参: blocks 块列表, name 书签名称
// 返回: bool 是否存在被移除的书签
func docxDeleteBookmarkInBlocks(blocks []WordBlock, name string) bool {
	found := false
	var stripRuns func(runs []WordRun)
	stripRuns = func(runs []WordRun) {
		for i := range runs {
			if runs[i].SDT != nil {
				stripRuns(runs[i].SDT.Runs)
			}
			var hit bool
			runs[i].BookmarkNames, hit = docxRemoveStringFromSlice(runs[i].BookmarkNames, name)
			if hit {
				found = true
			}
		}
	}
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			var hit bool
			blocks[i].Paragraph.Bookmarks, hit = docxRemoveStringFromSlice(blocks[i].Paragraph.Bookmarks, name)
			if hit {
				found = true
			}
			stripRuns(blocks[i].Paragraph.Runs)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					if docxDeleteBookmarkInBlocks(blocks[i].Table.Rows[ri].Cells[ci].Blocks, name) {
						found = true
					}
				}
			}
		}
		if blocks[i].SDT != nil {
			if docxDeleteBookmarkInBlocks(blocks[i].SDT.Blocks, name) {
				found = true
			}
		}
	}
	return found
}

// docxDeleteHyperlinkInBlocks 递归清除块树中匹配目标URI的超链接属性并返回清除条数
// 入参: blocks 块列表, uri 目标超链接URI（空串匹配全部）
// 返回: int 清除的超链接数量
func docxDeleteHyperlinkInBlocks(blocks []WordBlock, uri string) int {
	total := 0
	var stripRuns func(runs []WordRun)
	stripRuns = func(runs []WordRun) {
		for i := range runs {
			if runs[i].LinkURI != "" && (uri == "" || runs[i].LinkURI == uri) {
				runs[i].LinkURI = ""
				total++
			}
			if runs[i].SDT != nil {
				stripRuns(runs[i].SDT.Runs)
			}
			if runs[i].Shape != nil {
				total += docxDeleteHyperlinkInBlocks(runs[i].Shape.Blocks, uri)
				for j := range runs[i].Shape.Paragraphs {
					stripRuns(runs[i].Shape.Paragraphs[j].Runs)
				}
			}
		}
	}
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			stripRuns(blocks[i].Paragraph.Runs)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					total += docxDeleteHyperlinkInBlocks(blocks[i].Table.Rows[ri].Cells[ci].Blocks, uri)
				}
			}
		}
		if blocks[i].SDT != nil {
			total += docxDeleteHyperlinkInBlocks(blocks[i].SDT.Blocks, uri)
		}
	}
	return total
}

// docxStripNoteIDsFromBlocks 递归清除块树中对指定脚注或尾注ID的引用
// 入参: blocks 块列表, isFootnote 是否为脚注（false表示尾注）, id 注释编号
func docxStripNoteIDsFromBlocks(blocks []WordBlock, isFootnote bool, id int) {
	var stripRuns func(runs []WordRun) []WordRun
	stripRuns = func(runs []WordRun) []WordRun {
		out := runs[:0]
		for _, r := range runs {
			if r.SDT != nil {
				r.SDT.Runs = stripRuns(r.SDT.Runs)
			}
			if isFootnote && r.FootnoteID == id {
				r.FootnoteID = 0
				if r.Text == "" && !r.Tab && r.PTab == nil && !r.Break && !r.PageBreak && !r.ColumnBreak && r.Image == nil && r.Shape == nil && r.Math == nil && r.Ruby == nil && r.Chart == nil && r.SmartArt == nil && r.VML == nil && r.SDT == nil && r.EndnoteID == 0 {
					continue
				}
			}
			if !isFootnote && r.EndnoteID == id {
				r.EndnoteID = 0
				if r.Text == "" && !r.Tab && r.PTab == nil && !r.Break && !r.PageBreak && !r.ColumnBreak && r.Image == nil && r.Shape == nil && r.Math == nil && r.Ruby == nil && r.Chart == nil && r.SmartArt == nil && r.VML == nil && r.SDT == nil && r.FootnoteID == 0 {
					continue
				}
			}
			out = append(out, r)
		}
		return out
	}
	for i := range blocks {
		if blocks[i].Paragraph != nil {
			blocks[i].Paragraph.Runs = stripRuns(blocks[i].Paragraph.Runs)
		}
		if blocks[i].Table != nil {
			for ri := range blocks[i].Table.Rows {
				for ci := range blocks[i].Table.Rows[ri].Cells {
					docxStripNoteIDsFromBlocks(blocks[i].Table.Rows[ri].Cells[ci].Blocks, isFootnote, id)
				}
			}
		}
		if blocks[i].SDT != nil {
			docxStripNoteIDsFromBlocks(blocks[i].SDT.Blocks, isFootnote, id)
		}
	}
}

// docxParseRevisionAttr 从修订变更元素属性提取WordRevision元数据
// 入参: sc XML扫描器, typ 修订变更类型标识
// 返回: *WordRevision 修订元数据指针
func docxParseRevisionAttr(sc *xmlScanner, typ string) *WordRevision {
	id, _ := parseIntBytes(attrOrEmpty(sc, "id"))
	return &WordRevision{
		Type:   typ,
		ID:     int(id),
		Author: sc.attrValue("author"),
		Date:   sc.attrValue("date"),
	}
}

// docxParseFormFieldData 解析<w:ffData>传统表单域配置（FORMTEXT/FORMCHECKBOX/FORMDROPDOWN）
// 入参: sc 指向ffData元素的XML扫描器
// 返回: *WordFormField 解析出的传统表单域指针
func docxParseFormFieldData(sc *xmlScanner) *WordFormField {
	ff := &WordFormField{Type: "text"}
	if sc.kind != xmlStart {
		return ff
	}
	depth := 1
	inTextInput := false
	inCheckBox := false
	inDDList := false
	hasChecked := false
	hasResult := false
	defaultIdx := -1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if depth == 1 {
				switch loc {
				case "name":
					ff.Name = sc.attrValue("val")
				case "enabled":
					v := docxParseOnOff(sc)
					ff.Enabled = &v
				case "calcOnExit":
					ff.CalcOnExit = docxParseOnOff(sc)
				case "statusText":
					ff.StatusText = sc.attrValue("val")
				case "helpText":
					ff.HelpText = sc.attrValue("val")
				case "textInput":
					ff.Type = "text"
					if sc.kind == xmlStart {
						inTextInput = true
					}
				case "checkBox":
					ff.Type = "checkbox"
					if sc.kind == xmlStart {
						inCheckBox = true
					}
				case "ddList":
					ff.Type = "dropdown"
					if sc.kind == xmlStart {
						inDDList = true
					}
				}
			} else if depth == 2 {
				if inTextInput {
					switch loc {
					case "default":
						ff.DefaultText = sc.attrValue("val")
					case "maxLength":
						if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
							ff.MaxLength = int(v)
						}
					}
				} else if inCheckBox {
					switch loc {
					case "default":
						ff.DefaultChecked = docxParseOnOff(sc)
					case "checked":
						hasChecked = true
						ff.Checked = docxParseOnOff(sc)
					}
				} else if inDDList {
					switch loc {
					case "result":
						if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
							hasResult = true
							ff.SelectedIndex = int(v)
						}
					case "default":
						if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
							defaultIdx = int(v)
						}
					case "listEntry":
						ff.ListEntries = append(ff.ListEntries, sc.attrValue("val"))
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 1 {
				inTextInput = false
				inCheckBox = false
				inDDList = false
			}
		}
	}
	if ff.Type == "checkbox" && !hasChecked && ff.DefaultChecked {
		ff.Checked = true
	}
	if ff.Type == "dropdown" && !hasResult && defaultIdx >= 0 {
		ff.SelectedIndex = defaultIdx
	}
	return ff
}

// docxFormFieldDisplayText 根据传统表单域当前值生成标准显示文本
// 入参: ff 传统表单域指针
// 返回: string 显示文本
func docxFormFieldDisplayText(ff *WordFormField) string {
	if ff == nil {
		return ""
	}
	switch strings.ToLower(ff.Type) {
	case "checkbox":
		if ff.Checked {
			return "☑"
		}
		return "☐"
	case "dropdown":
		if ff.SelectedIndex >= 0 && ff.SelectedIndex < len(ff.ListEntries) {
			return ff.ListEntries[ff.SelectedIndex]
		}
		if len(ff.ListEntries) > 0 {
			return ff.ListEntries[0]
		}
		return ""
	default:
		if ff.TextValue != "" {
			return ff.TextValue
		}
		return ff.DefaultText
	}
}

// docxApplyWordRunDirectFlags 为解析生成的WordRun写入直接属性覆盖标志与样式/主题快照值
// 入参: wr 目标WordRun指针, direct 当前Run自身直接声明的docxRPr
func docxApplyWordRunDirectFlags(wr *WordRun, direct docxRPr) {
	if wr == nil {
		return
	}
	wr.fromParsedStyle = true
	wr.StyleID = direct.styleID
	wr.directFontSize = direct.hasSize
	wr.directColor = direct.hasColor
	wr.directFontAscii = direct.hasFontAscii
	wr.directFontHAnsi = direct.hasFontHAnsi
	wr.directFontEA = direct.hasFontEA
	wr.directFontCS = direct.hasFontCS
	wr.parsedFontSize = wr.FontSize
	wr.parsedColor = wr.Color
	wr.parsedFontFamily = wr.FontFamily
	if direct.hasColor {
		wr.ThemeColor = direct.themeColor
		wr.ThemeTint = direct.themeTint
		wr.ThemeShade = direct.themeShade
	} else {
		wr.ThemeColor = ""
		wr.ThemeTint = ""
		wr.ThemeShade = ""
	}
	if direct.hasAsciiTheme {
		wr.FontAsciiTheme = direct.asciiTheme
	}
	if direct.hasHAnsiTheme {
		wr.FontHAnsiTheme = direct.hAnsiTheme
	}
	if direct.hasEATheme {
		wr.FontEastAsiaTheme = direct.eaTheme
	}
	if direct.hasCSTheme {
		wr.FontCSTheme = direct.csTheme
	}
}

// docxHashStylesSnapshot 计算样式列表与潜在样式的结构化SHA-256摘要以感知原地修改
// 入参: styles 样式定义切片, latent 潜在样式定义指针
// 返回: [32]byte SHA-256摘要
func docxHashStylesSnapshot(styles []WordStyleDef, latent *WordLatentStyles) [32]byte {
	var b bytes.Buffer
	fmt.Fprintf(&b, "%d|", len(styles))
	for _, st := range styles {
		fmt.Fprintf(&b, "%s;%s;%s;%s;%s;%s;%v;%d;%v;%v;%v;%v;%v;%v|", st.ID, st.Type, st.Name, st.BasedOn, st.Next, st.Link, st.IsDefault, st.UIPriority, st.HasUIPriority, st.SemiHidden, st.UnhideWhenUsed, st.QFormat, st.HasQFormat, st.Locked)
		if st.Paragraph != nil {
			fmt.Fprintf(&b, "P:%s:%.2f:%.2f:%.2f:%s:%.2f:%.2f:%.2f:%v:%v:%v|", st.Paragraph.Align, st.Paragraph.SpaceBefore, st.Paragraph.SpaceAfter, st.Paragraph.LineSpacing, st.Paragraph.LineRule, st.Paragraph.IndentLeft, st.Paragraph.IndentRight, st.Paragraph.FirstLine, st.Paragraph.KeepNext, st.Paragraph.KeepLines, st.Paragraph.OutlineLevel)
		}
		if st.Run != nil {
			fmt.Fprintf(&b, "R:%s:%.2f:%v:%v:%v:%v:%0.3f,%0.3f,%0.3f,%0.3f:%s:%s:%s:%s|", st.Run.FontFamily, st.Run.FontSize, st.Run.Bold, st.Run.Italic, st.Run.Underline, st.Run.Strikeout, st.Run.Color.R, st.Run.Color.G, st.Run.Color.B, st.Run.Color.A, st.Run.ThemeColor, st.Run.FontAsciiTheme, st.Run.FontEastAsiaTheme, st.Run.StyleID)
		}
		if st.Table != nil {
			fmt.Fprintf(&b, "T:%s:%.2f:%.2f:%s:%v|", st.Table.Align, st.Table.Indent, st.Table.Width, st.Table.WidthType, st.Table.CellSpacing)
		}
		if st.Row != nil {
			fmt.Fprintf(&b, "TR:%.2f:%v:%v:%v|", st.Row.Height, st.Row.ExactHeight, st.Row.CantSplit, st.Row.IsHeader)
		}
		if st.Cell != nil {
			fmt.Fprintf(&b, "TC:%s:%v|", st.Cell.VAlign, st.Cell.Shading)
		}
		for _, tc := range st.TableConds {
			fmt.Fprintf(&b, "C:%s:%v:%v:%v:%v|", tc.Type, tc.Paragraph != nil, tc.Run != nil, tc.Row != nil, tc.Cell != nil)
		}
	}
	if latent != nil {
		fmt.Fprintf(&b, "L:%v:%d:%v:%v:%v:%d:%d", latent.DefLockedState, latent.DefUIPriority, latent.DefSemiHidden, latent.DefUnhideWhenUsed, latent.DefQFormat, latent.Count, len(latent.Exceptions))
	}
	return sha256.Sum256(b.Bytes())
}

// docxHashDocDefaultsSnapshot 计算DocDefaults全局默认样式摘要
// 入参: dd 全局默认样式指针
// 返回: [32]byte SHA-256摘要
func docxHashDocDefaultsSnapshot(dd *WordDocDefaults) [32]byte {
	var b bytes.Buffer
	if dd != nil {
		if dd.Paragraph != nil {
			fmt.Fprintf(&b, "P:%s:%.2f:%.2f:%.2f:%s:%.2f:%.2f:%.2f|", dd.Paragraph.Align, dd.Paragraph.SpaceBefore, dd.Paragraph.SpaceAfter, dd.Paragraph.LineSpacing, dd.Paragraph.LineRule, dd.Paragraph.IndentLeft, dd.Paragraph.IndentRight, dd.Paragraph.FirstLine)
		}
		if dd.Run != nil {
			fmt.Fprintf(&b, "R:%s:%s:%s:%.2f:%v:%v:%0.3f,%0.3f,%0.3f,%0.3f:%s|", dd.Run.FontFamily, dd.Run.FontAscii, dd.Run.FontEastAsia, dd.Run.FontSize, dd.Run.Bold, dd.Run.Italic, dd.Run.Color.R, dd.Run.Color.G, dd.Run.Color.B, dd.Run.Color.A, dd.Run.ThemeColor)
		}
	}
	return sha256.Sum256(b.Bytes())
}

// docxHashListsSnapshot 计算编号列表定义的摘要以判断是否可保真保留原numbering.xml
// 入参: lists 编号列表切片
// 返回: [32]byte SHA-256摘要
func docxHashListsSnapshot(lists []WordListDef) [32]byte {
	var b bytes.Buffer
	fmt.Fprintf(&b, "%d|", len(lists))
	for _, ld := range lists {
		fmt.Fprintf(&b, "%d:%d:%v:%v:%s:%s:%d:%d|", ld.ID, ld.AbstractID, ld.HasAbstractID, ld.MultiLevel, ld.NumStyleLink, ld.StyleLink, len(ld.Levels), len(ld.Overrides))
		for _, lv := range ld.Levels {
			rst := -1
			if lv.RestartLevel != nil {
				rst = *lv.RestartLevel
			}
			fmt.Fprintf(&b, "L%d:%d:%s:%s:%s:%.2f:%.2f:%s:%v:%s:%d:%s:%d:%d|", lv.Level, lv.Start, lv.Format, lv.Text, lv.Suffix, lv.IndentLeft, lv.FirstLine, lv.FontFamily, lv.IsLegal, lv.Align, rst, lv.PStyle, lv.PicBulletID, len(lv.TabStops))
		}
		for _, ov := range ld.Overrides {
			sv := -1
			if ov.StartOverride != nil {
				sv = *ov.StartOverride
			}
			fmt.Fprintf(&b, "O%d:%d:%v|", ov.Level, sv, ov.LevelDef != nil)
		}
	}
	return sha256.Sum256(b.Bytes())
}

// docxHashThemeSnapshot 计算公开Theme的摘要以判断是否发生了颜色或字体修改
// 入参: t 文档主题指针
// 返回: [32]byte SHA-256摘要
func docxHashThemeSnapshot(t *Theme) [32]byte {
	var b bytes.Buffer
	if t != nil {
		fmt.Fprintf(&b, "%s|%s|%v|%v|%v|%v|%v|%v|%v|%v|%v|%v|%v|%v|%s|%s|%s|%s|%s|%s|%s",
			t.Name, t.Colors.Name,
			t.Colors.Dark1, t.Colors.Light1, t.Colors.Dark2, t.Colors.Light2,
			t.Colors.Accent1, t.Colors.Accent2, t.Colors.Accent3, t.Colors.Accent4, t.Colors.Accent5, t.Colors.Accent6,
			t.Colors.Hyperlink, t.Colors.FollowedHyperlink,
			t.Fonts.Name, t.Fonts.Major.Latin, t.Fonts.Major.EastAsia, t.Fonts.Major.ComplexScript,
			t.Fonts.Minor.Latin, t.Fonts.Minor.EastAsia, t.Fonts.Minor.ComplexScript)
	}
	return sha256.Sum256(b.Bytes())
}

// docxParseXPathSteps 将XPath路径拆解为去除前缀与索引的本地名步骤切片
// 入参: xpath XPath路径表达式
// 返回: []struct{local string; index int; attr bool} 步骤切片
func docxParseXPathSteps(xpath string) []struct {
	local string
	index int
	attr  bool
} {
	type step = struct {
		local string
		index int
		attr  bool
	}
	s := strings.TrimSpace(xpath)
	if s == "" {
		return nil
	}
	parts := strings.Split(s, "/")
	var steps []step
	for _, raw := range parts {
		p := strings.TrimSpace(raw)
		if p == "" {
			continue
		}
		idx := 1
		if lb := strings.IndexByte(p, '['); lb > 0 && strings.HasSuffix(p, "]") {
			if n, err := strconv.Atoi(strings.TrimSpace(p[lb+1 : len(p)-1])); err == nil && n > 0 {
				idx = n
			}
			p = p[:lb]
		}
		isAttr := false
		if strings.HasPrefix(p, "@") {
			isAttr = true
			p = p[1:]
		}
		if colon := strings.LastIndexByte(p, ':'); colon >= 0 {
			p = p[colon+1:]
		}
		if p != "" {
			steps = append(steps, step{local: p, index: idx, attr: isAttr})
		}
	}
	return steps
}

// docxQueryCustomXMLXPath 按XPath路径从customXml原始字节查询目标节点文本值
// 入参: xmlData customXml原始XML字节, xpath XPath表达式
// 返回: string 命中的节点或属性文本值, bool 是否匹配成功
func docxQueryCustomXMLXPath(xmlData []byte, xpath string) (string, bool) {
	steps := docxParseXPathSteps(xpath)
	if len(xmlData) == 0 || len(steps) == 0 {
		return "", false
	}
	sc := newXMLScanner(xmlData)
	elemSteps := steps
	attrName := ""
	if steps[len(steps)-1].attr {
		attrName = steps[len(steps)-1].local
		elemSteps = steps[:len(steps)-1]
	}
	if len(elemSteps) == 0 {
		return "", false
	}
	var stack []string
	var stackIdx []int
	countsByDepth := make([]map[string]int, len(elemSteps)+2)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			depth := len(stack)
			loc := string(sc.local)
			curIdx := 0
			if depth < len(countsByDepth) {
				if countsByDepth[depth] == nil {
					countsByDepth[depth] = make(map[string]int)
				}
				countsByDepth[depth][loc]++
				curIdx = countsByDepth[depth][loc]
			}
			matched := false
			if depth == len(elemSteps)-1 {
				matched = true
				for i := 0; i < depth; i++ {
					if stack[i] != elemSteps[i].local || stackIdx[i] != elemSteps[i].index {
						matched = false
						break
					}
				}
				if matched && (loc != elemSteps[depth].local || curIdx != elemSteps[depth].index) {
					matched = false
				}
			}
			if matched {
				if attrName != "" {
					if v, ok := sc.attrString(attrName); ok {
						return v, true
					}
					return "", false
				}
				if sc.kind == xmlSelfClose {
					return "", true
				}
				return sc.readElementText(), true
			}
			if sc.kind == xmlStart {
				stack = append(stack, loc)
				stackIdx = append(stackIdx, curIdx)
				if len(stack) < len(countsByDepth) {
					countsByDepth[len(stack)] = nil
				}
			}
		case xmlEnd:
			if len(stack) > 0 {
				stack = stack[:len(stack)-1]
				stackIdx = stackIdx[:len(stackIdx)-1]
			}
		}
	}
	return "", false
}

// docxUpdateCustomXMLXPath 按XPath路径就地更新customXml原始字节中的目标元素文本值
// 入参: xmlData customXml原始XML字节, xpath XPath表达式, val 目标新文本值
// 返回: []byte 更新后的XML字节, bool 是否更新成功
func docxUpdateCustomXMLXPath(xmlData []byte, xpath, val string) ([]byte, bool) {
	steps := docxParseXPathSteps(xpath)
	if len(xmlData) == 0 || len(steps) == 0 || steps[len(steps)-1].attr {
		return xmlData, false
	}
	sc := newXMLScanner(xmlData)
	var stack []string
	var stackIdx []int
	countsByDepth := make([]map[string]int, len(steps)+2)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			depth := len(stack)
			loc := string(sc.local)
			curIdx := 0
			if depth < len(countsByDepth) {
				if countsByDepth[depth] == nil {
					countsByDepth[depth] = make(map[string]int)
				}
				countsByDepth[depth][loc]++
				curIdx = countsByDepth[depth][loc]
			}
			matched := false
			if depth == len(steps)-1 {
				matched = true
				for i := 0; i < depth; i++ {
					if stack[i] != steps[i].local || stackIdx[i] != steps[i].index {
						matched = false
						break
					}
				}
				if matched && (loc != steps[depth].local || curIdx != steps[depth].index) {
					matched = false
				}
			}
			if matched {
				if sc.kind == xmlSelfClose {
					if sc.tagStart >= 0 && sc.pos >= sc.tagStart+2 && xmlData[sc.pos-2] == '/' {
						tag := string(sc.rawName)
						out := make([]byte, 0, len(xmlData)+len(val)+len(tag)+8)
						out = append(out, xmlData[:sc.pos-2]...)
						out = append(out, '>')
						out = appendXMLEscaped(out, val)
						out = append(out, "</"...)
						out = append(out, tag...)
						out = append(out, '>')
						out = append(out, xmlData[sc.pos:]...)
						return out, true
					}
					return xmlData, false
				}
				innerStart := sc.pos
				sc.skipElement()
				innerEnd := sc.tagStart
				if innerStart >= 0 && innerEnd >= innerStart && innerEnd <= len(xmlData) {
					out := make([]byte, 0, len(xmlData)-(innerEnd-innerStart)+len(val)+16)
					out = append(out, xmlData[:innerStart]...)
					out = appendXMLEscaped(out, val)
					out = append(out, xmlData[innerEnd:]...)
					return out, true
				}
				return xmlData, false
			}
			if sc.kind == xmlStart {
				stack = append(stack, loc)
				stackIdx = append(stackIdx, curIdx)
				if len(stack) < len(countsByDepth) {
					countsByDepth[len(stack)] = nil
				}
			}
		case xmlEnd:
			if len(stack) > 0 {
				stack = stack[:len(stack)-1]
				stackIdx = stackIdx[:len(stackIdx)-1]
			}
		}
	}
	return xmlData, false
}

// docxSyncSDTsFromCustomXML 将带有DataBinding的SDT按StoreItemID与XPath从CustomXML回填文本内容
// 入参: sdts 内容控件指针切片, parts 自定义XML部件切片
func docxSyncSDTsFromCustomXML(sdts []*WordSDT, parts []CustomXMLPart) {
	if len(sdts) == 0 || len(parts) == 0 {
		return
	}
	byItem := make(map[string][]byte, len(parts))
	for _, pt := range parts {
		if pt.ItemID != "" && len(pt.Data) > 0 {
			byItem[strings.ToUpper(strings.TrimSpace(pt.ItemID))] = pt.Data
		}
	}
	for _, sdt := range sdts {
		if sdt == nil || sdt.DataBinding == nil || sdt.DataBinding.XPath == "" {
			continue
		}
		var data []byte
		if sdt.DataBinding.StoreItemID != "" {
			data = byItem[strings.ToUpper(strings.TrimSpace(sdt.DataBinding.StoreItemID))]
		} else if len(parts) > 0 {
			data = parts[0].Data
		}
		if len(data) == 0 {
			continue
		}
		val, ok := docxQueryCustomXMLXPath(data, sdt.DataBinding.XPath)
		if !ok {
			continue
		}
		curTxt := strings.TrimSpace(docxSDTPlainText(sdt))
		if curTxt == "" || sdt.ShowingPlaceholder {
			docxSetSDTText(sdt, val)
			sdt.ShowingPlaceholder = false
		}
	}
}

// docxSyncCustomXMLFromSDTs 将已更新的绑定SDT文本值同步写回对应的CustomXML部件数据
// 入参: sdts 内容控件指针切片, parts 自定义XML部件切片
func docxSyncCustomXMLFromSDTs(sdts []*WordSDT, parts []CustomXMLPart) {
	if len(sdts) == 0 || len(parts) == 0 {
		return
	}
	for _, sdt := range sdts {
		if sdt == nil || sdt.DataBinding == nil || sdt.DataBinding.XPath == "" || sdt.ShowingPlaceholder {
			continue
		}
		val := docxSDTPlainText(sdt)
		targetIdx := -1
		if sdt.DataBinding.StoreItemID != "" {
			want := strings.ToUpper(strings.TrimSpace(sdt.DataBinding.StoreItemID))
			for i := range parts {
				if strings.ToUpper(strings.TrimSpace(parts[i].ItemID)) == want {
					targetIdx = i
					break
				}
			}
		} else if len(parts) > 0 {
			targetIdx = 0
		}
		if targetIdx >= 0 && len(parts[targetIdx].Data) > 0 {
			if updated, ok := docxUpdateCustomXMLXPath(parts[targetIdx].Data, sdt.DataBinding.XPath, val); ok {
				parts[targetIdx].Data = updated
			}
		}
	}
}

// docxSDTPlainText 提取内容控件内部块或Run拼接而成的纯文本
// 入参: sdt 内容控件指针
// 返回: string 纯文本内容
func docxSDTPlainText(sdt *WordSDT) string {
	if sdt == nil {
		return ""
	}
	if len(sdt.Blocks) > 0 {
		return docxBlocksPlainText(sdt.Blocks)
	}
	var sb strings.Builder
	for _, r := range sdt.Runs {
		sb.WriteString(r.Text)
	}
	return sb.String()
}

// docxReviewAuthorColor 按作者名稳定映射审阅视图中的醒目作者区分色
// 入参: author 审阅作者名称
// 返回: gfxgo.Color 对应审阅色
func docxReviewAuthorColor(author string) gfxgo.Color {
	palette := [8]gfxgo.Color{
		rgb8Color(0xB5, 0x08, 0x2E),
		rgb8Color(0x0B, 0x53, 0x94),
		rgb8Color(0x2E, 0x7D, 0x32),
		rgb8Color(0x7B, 0x1F, 0xA2),
		rgb8Color(0xC6, 0x59, 0x11),
		rgb8Color(0x00, 0x69, 0x78),
		rgb8Color(0x8D, 0x4E, 0x00),
		rgb8Color(0x4A, 0x14, 0x8C),
	}
	a := strings.TrimSpace(author)
	if a == "" {
		return palette[0]
	}
	var h uint32 = 2166136261
	for i := 0; i < len(a); i++ {
		h ^= uint32(a[i])
		h *= 16777619
	}
	return palette[h%uint32(len(palette))]
}

// docxFlattenBlocks 递归透明展开块切片中的块级WordSDT内容控件供分页与受限容器排版使用
// 入参: blocks 块列表
// 返回: []WordBlock 展开后的扁平块列表
func docxFlattenBlocks(blocks []WordBlock) []WordBlock {
	hasNested := false
	for i := range blocks {
		if (blocks[i].Kind == "sdt" && blocks[i].SDT != nil) || (blocks[i].Kind == "altChunk" && blocks[i].AltChunk != nil) {
			hasNested = true
			break
		}
	}
	if !hasNested {
		return blocks
	}
	out := make([]WordBlock, 0, len(blocks))
	for _, blk := range blocks {
		if blk.Kind == "sdt" && blk.SDT != nil {
			out = append(out, docxFlattenBlocks(blk.SDT.Blocks)...)
			continue
		}
		if blk.Kind == "altChunk" && blk.AltChunk != nil {
			out = append(out, docxFlattenBlocks(blk.AltChunk.Blocks)...)
			continue
		}
		out = append(out, blk)
	}
	return out
}

// docxNormalizeWordProtection 校验并归一化Word文档保护配置，自动派生明文编辑保护与写保护SHA-512哈希
// 入参: prot 原始文档保护配置
// 返回: *WordProtection 归一化后的文档保护指针, error 非法保护模式或哈希错误
func docxNormalizeWordProtection(prot WordProtection) (*WordProtection, error) {
	cp := prot
	cp.Password = bytes.Clone(prot.Password)
	cp.WritePassword = bytes.Clone(prot.WritePassword)
	cp.Hash.Hash = bytes.Clone(prot.Hash.Hash)
	cp.Hash.Salt = bytes.Clone(prot.Hash.Salt)
	cp.WriteHash.Hash = bytes.Clone(prot.WriteHash.Hash)
	cp.WriteHash.Salt = bytes.Clone(prot.WriteHash.Salt)
	edit := strings.TrimSpace(cp.Edit)
	if edit == "" {
		edit = "readOnly"
	}
	switch edit {
	case "readOnly", "comments", "trackedChanges", "forms":
	default:
		return nil, fmt.Errorf("%w: invalid word protection edit %q", ErrInvalidArgument, edit)
	}
	cp.Edit = edit
	if len(cp.Password) > 0 {
		ph, err := hashProtectionPassword(cp.Password, "SHA-512", 100000)
		if err != nil {
			return nil, err
		}
		cp.Hash = ph
		cp.Password = nil
		cp.Enforcement = true
	}
	if len(cp.WritePassword) > 0 {
		wh, err := hashProtectionPassword(cp.WritePassword, "SHA-512", 100000)
		if err != nil {
			return nil, err
		}
		cp.WriteHash = wh
		cp.WritePassword = nil
		cp.WriteProtect = true
	}
	onlyWrite := (cp.WriteProtect || cp.WriteProtectRecommended || len(cp.WriteHash.Hash) > 0 || cp.WriteHash.LegacyXOR != 0) &&
		strings.TrimSpace(prot.Edit) == "" && !prot.Enforcement && len(cp.Hash.Hash) == 0 && cp.Hash.LegacyXOR == 0
	if !onlyWrite && !cp.Enforcement {
		cp.Enforcement = true
	}
	return &cp, nil
}

// docxCloneAltChunk 深拷贝WordAltChunk外部嵌入块及其已展开块内容
// 入参: ac 源altChunk指针
// 返回: *WordAltChunk 深拷贝指针
func docxCloneAltChunk(ac *WordAltChunk) *WordAltChunk {
	if ac == nil {
		return nil
	}
	cp := *ac
	cp.Data = bytes.Clone(ac.Data)
	cp.Blocks = docxCloneBlocks(ac.Blocks)
	return &cp
}

// docxNumCounterKey 返回指定编号实例与层级的计数槽键（共享abstractNum未覆盖层级使用负抽象ID键共享计数）
// 入参: numID 编号实例标识, abstractID 抽象编号标识, hasAbstract 是否关联抽象编号, hasOverride 当前层级是否存在覆盖
// 返回: int 计数器槽位键
func docxNumCounterKey(numID, abstractID int, hasAbstract, hasOverride bool) int {
	if hasAbstract && !hasOverride {
		return -(abstractID + 1)
	}
	return numID
}

// resolveDocumentForLayout 对内存构建或编辑的WordDocument执行只读预编译，物化DocDefaults、样式继承链、多级列表编号与表格样式条件格式且绝不污染原文档
// 入参: d 源文档指针
// 返回: *WordDocument 预编译后的独立排版副本
func resolveDocumentForLayout(d *WordDocument) *WordDocument {
	if d == nil {
		return nil
	}
	out := docxCloneDocument(d)
	revModeLow := strings.ToLower(strings.TrimSpace(out.RevisionMode))
	if revModeLow == "original" || revModeLow == "reject" {
		docxProcessDocumentRevisions(out, false, nil)
	}
	styleByKey := make(map[string]*WordStyleDef, len(out.Styles))
	var defParaStyle, defCharStyle, defTableStyle *WordStyleDef
	for i := range out.Styles {
		st := &out.Styles[i]
		if st.ID == "" {
			continue
		}
		k := strings.ToLower(strings.TrimSpace(st.ID))
		styleByKey[k] = st
		typ := strings.ToLower(strings.TrimSpace(st.Type))
		if st.IsDefault {
			switch typ {
			case "paragraph", "":
				defParaStyle = st
			case "character":
				defCharStyle = st
			case "table":
				defTableStyle = st
			}
		}
	}
	if defParaStyle == nil {
		defParaStyle = styleByKey["normal"]
	}
	if defCharStyle == nil {
		defCharStyle = styleByKey["defaultparagraphfont"]
	}
	if defTableStyle == nil {
		defTableStyle = styleByKey["tablenormal"]
	}
	collectChain := func(styleID, wantType string, defSt *WordStyleDef) []*WordStyleDef {
		var start *WordStyleDef
		if sid := strings.ToLower(strings.TrimSpace(styleID)); sid != "" {
			if st, ok := styleByKey[sid]; ok {
				start = st
			}
		}
		if start == nil {
			start = defSt
		}
		if start == nil {
			return nil
		}
		var rev []*WordStyleDef
		visited := make(map[string]bool)
		for cur := start; cur != nil; {
			ck := strings.ToLower(strings.TrimSpace(cur.ID))
			if visited[ck] {
				break
			}
			visited[ck] = true
			ct := strings.ToLower(strings.TrimSpace(cur.Type))
			if wantType == "" || ct == "" || ct == wantType {
				rev = append(rev, cur)
			}
			bk := strings.ToLower(strings.TrimSpace(cur.BasedOn))
			if bk == "" {
				break
			}
			cur = styleByKey[bk]
		}
		for i, j := 0, len(rev)-1; i < j; i, j = i+1, j-1 {
			rev[i], rev[j] = rev[j], rev[i]
		}
		return rev
	}
	applyRunDefaults := func(dst *WordRun, src *WordRun) {
		if dst == nil || src == nil {
			return
		}
		if dst.FontFamily == "" && src.FontFamily != "" {
			dst.FontFamily = src.FontFamily
		}
		if dst.FontAscii == "" && src.FontAscii != "" {
			dst.FontAscii = src.FontAscii
		}
		if dst.FontHAnsi == "" && src.FontHAnsi != "" {
			dst.FontHAnsi = src.FontHAnsi
		}
		if dst.FontEastAsia == "" && src.FontEastAsia != "" {
			dst.FontEastAsia = src.FontEastAsia
		}
		if dst.FontCS == "" && src.FontCS != "" {
			dst.FontCS = src.FontCS
		}
		if dst.FontSize <= 0 && src.FontSize > 0 {
			dst.FontSize = src.FontSize
		}
		if !dst.ExplicitBold && !dst.Bold && src.Bold {
			dst.Bold = true
		}
		if !dst.ExplicitItalic && !dst.Italic && src.Italic {
			dst.Italic = true
		}
		if !dst.ExplicitUnderline && !dst.Underline && src.Underline {
			dst.Underline = true
			if dst.UnderlineStyle == "" {
				dst.UnderlineStyle = src.UnderlineStyle
			}
			if dst.UnderlineColor == nil && src.UnderlineColor != nil {
				dst.UnderlineColor = cloneColorPtr(src.UnderlineColor)
			}
		}
		if !dst.ExplicitStrikeout && !dst.Strikeout && src.Strikeout {
			dst.Strikeout = true
		}
		if !dst.ExplicitDoubleStrike && !dst.DoubleStrike && src.DoubleStrike {
			dst.DoubleStrike = true
		}
		if !dst.ExplicitCaps && !dst.Caps && src.Caps {
			dst.Caps = true
		}
		if !dst.ExplicitSmallCaps && !dst.SmallCaps && src.SmallCaps {
			dst.SmallCaps = true
		}
		if !dst.hasExplicitColor && dst.Color == (gfxgo.Color{}) && src.Color != (gfxgo.Color{}) {
			dst.Color = src.Color
		}
		if dst.Highlight == nil && src.Highlight != nil {
			dst.Highlight = cloneColorPtr(src.Highlight)
		}
		if dst.Shading == nil && src.Shading != nil {
			dst.Shading = cloneColorPtr(src.Shading)
		}
		if dst.ShadingPaint == nil && src.ShadingPaint != nil {
			dst.ShadingPaint = cloneScenePaintPtr(src.ShadingPaint)
		}
		if dst.CharSpacing == 0 && src.CharSpacing != 0 {
			dst.CharSpacing = src.CharSpacing
		}
		if dst.CharScaleX == 0 && src.CharScaleX != 0 {
			dst.CharScaleX = src.CharScaleX
		}
		if dst.Position == 0 && src.Position != 0 {
			dst.Position = src.Position
		}
		if dst.Kern == 0 && src.Kern != 0 {
			dst.Kern = src.Kern
		}
		if dst.Lang == "" && src.Lang != "" {
			dst.Lang = src.Lang
		}
		if dst.EmphasisMark == "" && src.EmphasisMark != "" {
			dst.EmphasisMark = src.EmphasisMark
		}
		if dst.SnapToGrid == nil && src.SnapToGrid != nil {
			dst.SnapToGrid = docxCloneBoolPtr(src.SnapToGrid)
		}
		if dst.OpenType == nil && src.OpenType != nil {
			dst.OpenType = cloneOpenTypeFeaturesPtr(src.OpenType)
		}
		if dst.FontFamily == "" {
			if dst.FontAscii != "" {
				dst.FontFamily = dst.FontAscii
			} else if dst.FontEastAsia != "" {
				dst.FontFamily = dst.FontEastAsia
			} else if dst.FontHAnsi != "" {
				dst.FontFamily = dst.FontHAnsi
			}
		}
	}
	applyParaDefaults := func(dst *WordParagraph, src *WordParagraph) {
		if dst == nil || src == nil {
			return
		}
		if !dst.ExplicitAlign && dst.Align == "" && src.Align != "" {
			dst.Align = src.Align
		}
		if dst.TextAlign == "" && src.TextAlign != "" {
			dst.TextAlign = src.TextAlign
		}
		if !dst.ExplicitSpaceBefore && dst.SpaceBefore == 0 && src.SpaceBefore != 0 {
			dst.SpaceBefore = src.SpaceBefore
		}
		if !dst.ExplicitSpaceAfter && dst.SpaceAfter == 0 && src.SpaceAfter != 0 {
			dst.SpaceAfter = src.SpaceAfter
		}
		if dst.LineSpacing == 0 && dst.LineRule == "" && (src.LineSpacing != 0 || src.LineRule != "") {
			dst.LineSpacing = src.LineSpacing
			dst.LineRule = src.LineRule
		}
		if !dst.ExplicitIndentLeft && dst.IndentLeft == 0 && src.IndentLeft != 0 {
			dst.IndentLeft = src.IndentLeft
		}
		if !dst.ExplicitIndentRight && dst.IndentRight == 0 && src.IndentRight != 0 {
			dst.IndentRight = src.IndentRight
		}
		if !dst.ExplicitFirstLine && dst.FirstLine == 0 && src.FirstLine != 0 {
			dst.FirstLine = src.FirstLine
		}
		if !dst.ExplicitOutlineLevel && dst.OutlineLevel == 0 && src.OutlineLevel > 0 {
			dst.OutlineLevel = src.OutlineLevel
		}
		if !dst.ExplicitContextualSpacing && !dst.ContextualSpacing && src.ContextualSpacing {
			dst.ContextualSpacing = true
		}
		if !dst.KeepNext && src.KeepNext {
			dst.KeepNext = true
		}
		if !dst.KeepLines && src.KeepLines {
			dst.KeepLines = true
		}
		if !dst.PageBreakBefore && src.PageBreakBefore {
			dst.PageBreakBefore = true
		}
		if !dst.RTL && src.RTL {
			dst.RTL = true
		}
		if dst.WidowControl == nil && src.WidowControl != nil {
			dst.WidowControl = docxCloneBoolPtr(src.WidowControl)
		}
		if dst.SnapToGrid == nil && src.SnapToGrid != nil {
			dst.SnapToGrid = docxCloneBoolPtr(src.SnapToGrid)
		}
		if dst.Kinsoku == nil && src.Kinsoku != nil {
			dst.Kinsoku = docxCloneBoolPtr(src.Kinsoku)
		}
		if dst.WordWrap == nil && src.WordWrap != nil {
			dst.WordWrap = docxCloneBoolPtr(src.WordWrap)
		}
		if dst.AutoSpaceDE == nil && src.AutoSpaceDE != nil {
			dst.AutoSpaceDE = docxCloneBoolPtr(src.AutoSpaceDE)
		}
		if dst.AutoSpaceDN == nil && src.AutoSpaceDN != nil {
			dst.AutoSpaceDN = docxCloneBoolPtr(src.AutoSpaceDN)
		}
		if dst.HangingPunct == nil && src.HangingPunct != nil {
			dst.HangingPunct = docxCloneBoolPtr(src.HangingPunct)
		}
		if dst.TopLinePunct == nil && src.TopLinePunct != nil {
			dst.TopLinePunct = docxCloneBoolPtr(src.TopLinePunct)
		}
		if dst.Shading == nil && src.Shading != nil {
			dst.Shading = cloneColorPtr(src.Shading)
		}
		if dst.ShadingPaint == nil && src.ShadingPaint != nil {
			dst.ShadingPaint = cloneScenePaintPtr(src.ShadingPaint)
		}
		for i := 0; i < 4; i++ {
			if !dst.ExplicitBorders[i] && dst.Borders[i] == nil && src.Borders[i] != nil {
				dst.Borders[i] = cloneSceneStrokePtr(src.Borders[i])
				dst.BorderStyles[i] = src.BorderStyles[i]
				dst.BorderSpace[i] = src.BorderSpace[i]
			}
		}
		if len(dst.TabStops) == 0 && len(src.TabStops) > 0 {
			dst.TabStops = append([]WordTabStop(nil), src.TabStops...)
		}
		if dst.ListID == 0 && src.ListID > 0 {
			dst.ListID = src.ListID
			dst.ListLevel = src.ListLevel
		}
	}
	listByID := make(map[int]*WordListDef, len(out.Lists))
	abstractByID := make(map[int]*WordListDef, len(out.Lists))
	for i := range out.Lists {
		ld := &out.Lists[i]
		if ld.ID > 0 {
			listByID[ld.ID] = ld
		}
		if ld.HasAbstractID && len(ld.Levels) > 0 {
			if _, exists := abstractByID[ld.AbstractID]; !exists {
				abstractByID[ld.AbstractID] = ld
			}
		}
	}
	resolveListLevel := func(numID, ilvl int) (*WordListLevel, int, int, bool, bool) {
		ld, ok := listByID[numID]
		if !ok || ilvl < 0 || ilvl >= 9 {
			return nil, 1, 0, false, false
		}
		findLvl := func(levels []WordListLevel) *WordListLevel {
			for i := range levels {
				if levels[i].Level == ilvl {
					return &levels[i]
				}
			}
			if ilvl < len(levels) {
				return &levels[ilvl]
			}
			return nil
		}
		base := findLvl(ld.Levels)
		if base == nil && ld.HasAbstractID {
			if abs := abstractByID[ld.AbstractID]; abs != nil {
				base = findLvl(abs.Levels)
			}
		}
		start := 1
		if base != nil && base.Start > 0 {
			start = base.Start
		}
		hasOverride := false
		for i := range ld.Overrides {
			ov := &ld.Overrides[i]
			if ov.Level != ilvl {
				continue
			}
			if ov.LevelDef != nil {
				base = ov.LevelDef
				if base.Start > 0 {
					start = base.Start
				}
				hasOverride = true
			}
			if ov.StartOverride != nil {
				start = *ov.StartOverride
				hasOverride = true
			}
		}
		return base, start, ld.AbstractID, ld.HasAbstractID, hasOverride
	}
	type memListState struct {
		counters map[int][9]int
		started  map[int][9]bool
	}
	newMemListState := func() *memListState {
		return &memListState{
			counters: make(map[int][9]int),
			started:  make(map[int][9]bool),
		}
	}
	advanceMemList := func(st *memListState, numID, ilvl int) (string, string, string, *WordListLevel, *WordImage) {
		lvl, start, absID, hasAbs, hasOv := resolveListLevel(numID, ilvl)
		if lvl == nil {
			return "", "", "", nil, nil
		}
		ck := docxNumCounterKey(numID, absID, hasAbs, hasOv)
		cnts := st.counters[ck]
		started := st.started[ck]
		if !started[ilvl] {
			cnts[ilvl] = start
			started[ilvl] = true
		} else {
			cnts[ilvl]++
		}
		st.counters[ck] = cnts
		st.started[ck] = started
		for d := ilvl + 1; d < 9; d++ {
			dLvl, _, dAbsID, dHasAbs, dHasOv := resolveListLevel(numID, d)
			shouldRestart := true
			if dLvl != nil && dLvl.RestartLevel != nil {
				rv := *dLvl.RestartLevel
				if rv == 0 || ilvl >= rv {
					shouldRestart = false
				}
			}
			if shouldRestart {
				dk := docxNumCounterKey(numID, dAbsID, dHasAbs, dHasOv)
				dc := st.counters[dk]
				ds := st.started[dk]
				ds[d] = false
				dc[d] = 0
				st.counters[dk] = dc
				st.started[dk] = ds
				if dk != numID {
					nc := st.counters[numID]
					ns := st.started[numID]
					ns[d] = false
					nc[d] = 0
					st.counters[numID] = nc
					st.started[numID] = ns
				}
			}
		}
		var picBullet *WordImage
		if lvl.PicBullet != nil {
			picBullet = docxCloneImage(lvl.PicBullet)
		}
		var label string
		fmtLower := strings.ToLower(strings.TrimSpace(lvl.Format))
		if picBullet != nil && (fmtLower == "" || fmtLower == "bullet") {
			label = ""
		} else if fmtLower == "bullet" {
			label = docxNormalizeBullet(lvl.Text, lvl.FontFamily)
		} else if fmtLower == "none" {
			label = ""
		} else {
			tmpl := lvl.Text
			if tmpl == "" {
				tmpl = "%" + strconv.Itoa(ilvl+1) + "."
			}
			for k := 0; k < 9; k++ {
				tok := "%" + strconv.Itoa(k+1)
				if !strings.Contains(tmpl, tok) {
					continue
				}
				kLvl, kStart, kAbsID, kHasAbs, kHasOv := resolveListLevel(numID, k)
				kk := docxNumCounterKey(numID, kAbsID, kHasAbs, kHasOv)
				kCnts := st.counters[kk]
				kStarted := st.started[kk]
				val := kCnts[k]
				if !kStarted[k] {
					val = kStart
				}
				fmtName := "decimal"
				if lvl.IsLegal && k <= ilvl {
					fmtName = "decimal"
				} else if kLvl != nil && kLvl.Format != "" {
					fmtName = kLvl.Format
				}
				tmpl = strings.ReplaceAll(tmpl, tok, docxFormatNumberExt(fmtName, val))
			}
			label = tmpl
		}
		suff := lvl.Suffix
		if suff == "" {
			suff = "tab"
		}
		if label != "" && suff == "space" {
			label += " "
		}
		return label, suff, lvl.Align, lvl, picBullet
	}
	resolvePara := func(p *WordParagraph, ls *memListState, tblCondP *WordParagraph, tblCondR *WordRun) {
		if p == nil {
			return
		}
		chain := collectChain(p.StyleID, "paragraph", defParaStyle)
		var effStyleP WordParagraph
		var effStyleR WordRun
		if out.DocDefaults != nil {
			if out.DocDefaults.Paragraph != nil {
				effStyleP = *docxCloneParagraph(out.DocDefaults.Paragraph)
			}
			if out.DocDefaults.Run != nil {
				effStyleR = docxCloneRun(*out.DocDefaults.Run)
			}
		}
		for _, st := range chain {
			if st.Paragraph != nil {
				sp := st.Paragraph
				if sp.Align != "" || sp.ExplicitAlign {
					effStyleP.Align = sp.Align
				}
				if sp.TextAlign != "" {
					effStyleP.TextAlign = sp.TextAlign
				}
				if sp.SpaceBefore != 0 || sp.ExplicitSpaceBefore {
					effStyleP.SpaceBefore = sp.SpaceBefore
				}
				if sp.SpaceAfter != 0 || sp.ExplicitSpaceAfter {
					effStyleP.SpaceAfter = sp.SpaceAfter
				}
				if sp.LineSpacing != 0 || sp.LineRule != "" {
					effStyleP.LineSpacing = sp.LineSpacing
					effStyleP.LineRule = sp.LineRule
				}
				if sp.IndentLeft != 0 || sp.ExplicitIndentLeft {
					effStyleP.IndentLeft = sp.IndentLeft
				}
				if sp.IndentRight != 0 || sp.ExplicitIndentRight {
					effStyleP.IndentRight = sp.IndentRight
				}
				if sp.FirstLine != 0 || sp.ExplicitFirstLine {
					effStyleP.FirstLine = sp.FirstLine
				}
				if sp.OutlineLevel > 0 || sp.ExplicitOutlineLevel {
					effStyleP.OutlineLevel = sp.OutlineLevel
				}
				if sp.ContextualSpacing || sp.ExplicitContextualSpacing {
					effStyleP.ContextualSpacing = sp.ContextualSpacing
				}
				if sp.KeepNext {
					effStyleP.KeepNext = true
				}
				if sp.KeepLines {
					effStyleP.KeepLines = true
				}
				if sp.PageBreakBefore {
					effStyleP.PageBreakBefore = true
				}
				if sp.RTL {
					effStyleP.RTL = true
				}
				if sp.WidowControl != nil {
					effStyleP.WidowControl = docxCloneBoolPtr(sp.WidowControl)
				}
				if sp.SnapToGrid != nil {
					effStyleP.SnapToGrid = docxCloneBoolPtr(sp.SnapToGrid)
				}
				if sp.Kinsoku != nil {
					effStyleP.Kinsoku = docxCloneBoolPtr(sp.Kinsoku)
				}
				if sp.WordWrap != nil {
					effStyleP.WordWrap = docxCloneBoolPtr(sp.WordWrap)
				}
				if sp.AutoSpaceDE != nil {
					effStyleP.AutoSpaceDE = docxCloneBoolPtr(sp.AutoSpaceDE)
				}
				if sp.AutoSpaceDN != nil {
					effStyleP.AutoSpaceDN = docxCloneBoolPtr(sp.AutoSpaceDN)
				}
				if sp.HangingPunct != nil {
					effStyleP.HangingPunct = docxCloneBoolPtr(sp.HangingPunct)
				}
				if sp.TopLinePunct != nil {
					effStyleP.TopLinePunct = docxCloneBoolPtr(sp.TopLinePunct)
				}
				if sp.Shading != nil {
					effStyleP.Shading = cloneColorPtr(sp.Shading)
				}
				if sp.ShadingPaint != nil {
					effStyleP.ShadingPaint = cloneScenePaintPtr(sp.ShadingPaint)
				}
				for bi := 0; bi < 4; bi++ {
					if sp.Borders[bi] != nil || sp.ExplicitBorders[bi] {
						effStyleP.Borders[bi] = cloneSceneStrokePtr(sp.Borders[bi])
						effStyleP.BorderStyles[bi] = sp.BorderStyles[bi]
						effStyleP.BorderSpace[bi] = sp.BorderSpace[bi]
					}
				}
				if len(sp.TabStops) > 0 {
					effStyleP.TabStops = append([]WordTabStop(nil), sp.TabStops...)
				}
				if sp.ListID > 0 {
					effStyleP.ListID = sp.ListID
					effStyleP.ListLevel = sp.ListLevel
				}
			}
			if st.Run != nil {
				sr := st.Run
				if sr.FontFamily != "" {
					effStyleR.FontFamily = sr.FontFamily
				}
				if sr.FontAscii != "" {
					effStyleR.FontAscii = sr.FontAscii
				}
				if sr.FontHAnsi != "" {
					effStyleR.FontHAnsi = sr.FontHAnsi
				}
				if sr.FontEastAsia != "" {
					effStyleR.FontEastAsia = sr.FontEastAsia
				}
				if sr.FontCS != "" {
					effStyleR.FontCS = sr.FontCS
				}
				if sr.FontSize > 0 {
					effStyleR.FontSize = sr.FontSize
				}
				if sr.Bold || sr.ExplicitBold {
					effStyleR.Bold = sr.Bold
				}
				if sr.Italic || sr.ExplicitItalic {
					effStyleR.Italic = sr.Italic
				}
				if sr.Underline || sr.ExplicitUnderline {
					effStyleR.Underline = sr.Underline
					if sr.UnderlineStyle != "" {
						effStyleR.UnderlineStyle = sr.UnderlineStyle
					}
					if sr.UnderlineColor != nil {
						effStyleR.UnderlineColor = cloneColorPtr(sr.UnderlineColor)
					}
				}
				if sr.Strikeout || sr.ExplicitStrikeout {
					effStyleR.Strikeout = sr.Strikeout
				}
				if sr.DoubleStrike || sr.ExplicitDoubleStrike {
					effStyleR.DoubleStrike = sr.DoubleStrike
				}
				if sr.Caps || sr.ExplicitCaps {
					effStyleR.Caps = sr.Caps
				}
				if sr.SmallCaps || sr.ExplicitSmallCaps {
					effStyleR.SmallCaps = sr.SmallCaps
				}
				if sr.Color != (gfxgo.Color{}) || sr.hasExplicitColor {
					effStyleR.Color = sr.Color
				}
				if sr.Highlight != nil {
					effStyleR.Highlight = cloneColorPtr(sr.Highlight)
				}
				if sr.Shading != nil {
					effStyleR.Shading = cloneColorPtr(sr.Shading)
				}
				if sr.ShadingPaint != nil {
					effStyleR.ShadingPaint = cloneScenePaintPtr(sr.ShadingPaint)
				}
				if sr.CharSpacing != 0 {
					effStyleR.CharSpacing = sr.CharSpacing
				}
				if sr.CharScaleX != 0 {
					effStyleR.CharScaleX = sr.CharScaleX
				}
				if sr.Position != 0 {
					effStyleR.Position = sr.Position
				}
				if sr.Kern != 0 {
					effStyleR.Kern = sr.Kern
				}
				if sr.Lang != "" {
					effStyleR.Lang = sr.Lang
				}
				if sr.EmphasisMark != "" {
					effStyleR.EmphasisMark = sr.EmphasisMark
				}
				if sr.SnapToGrid != nil {
					effStyleR.SnapToGrid = docxCloneBoolPtr(sr.SnapToGrid)
				}
				if sr.OpenType != nil {
					effStyleR.OpenType = cloneOpenTypeFeaturesPtr(sr.OpenType)
				}
			}
		}
		if tblCondP != nil {
			applyParaDefaults(p, tblCondP)
		}
		applyParaDefaults(p, &effStyleP)
		if !p.ExplicitOutlineLevel && p.OutlineLevel == 0 {
			sidLow := strings.ToLower(strings.TrimSpace(p.StyleID))
			if strings.HasPrefix(sidLow, "heading") {
				if n, err := strconv.Atoi(strings.TrimSpace(strings.TrimPrefix(sidLow, "heading"))); err == nil && n >= 1 && n <= 9 {
					p.OutlineLevel = n
				}
			}
		}
		if ls != nil && p.ListID > 0 {
			if p.ListLabel == "" && p.ListBulletImage == nil {
				lbl, suff, jc, lvl, pic := advanceMemList(ls, p.ListID, p.ListLevel)
				if lbl != "" || pic != nil {
					p.ListLabel = lbl
					if p.ListSuffix == "" {
						p.ListSuffix = suff
					}
					if p.ListAlign == "" {
						p.ListAlign = jc
					}
					if pic != nil {
						p.ListBulletImage = pic
					}
					if lvl != nil {
						if !p.ExplicitIndentLeft && p.IndentLeft == 0 && lvl.IndentLeft != 0 {
							p.IndentLeft = lvl.IndentLeft
						}
						if !p.ExplicitFirstLine && p.FirstLine == 0 && lvl.FirstLine != 0 {
							p.FirstLine = lvl.FirstLine
						}
						if p.ListLabelRun == nil && (lvl.Run != nil || lvl.FontFamily != "") {
							lr := effStyleR
							if lvl.Run != nil {
								lr = docxCloneRun(*lvl.Run)
								applyRunDefaults(&lr, &effStyleR)
							}
							if lvl.FontFamily != "" && lr.FontFamily == "" {
								lr.FontFamily = lvl.FontFamily
							}
							p.ListLabelRun = &lr
						}
					}
				}
			} else if _, ok := listByID[p.ListID]; ok {
				_, _, _, _, _ = advanceMemList(ls, p.ListID, p.ListLevel)
			}
		}
		var resolveRuns func(runs []WordRun)
		resolveRuns = func(runs []WordRun) {
			for ri := range runs {
				r := &runs[ri]
				if r.SDT != nil {
					resolveRuns(r.SDT.Runs)
				}
				if !r.fromParsedStyle {
					if r.StyleID != "" {
						cChain := collectChain(r.StyleID, "character", defCharStyle)
						for ci := len(cChain) - 1; ci >= 0; ci-- {
							if cChain[ci].Run != nil {
								applyRunDefaults(r, cChain[ci].Run)
							}
						}
					}
					if tblCondR != nil {
						applyRunDefaults(r, tblCondR)
					}
					applyRunDefaults(r, &effStyleR)
				}
				if r.Ruby != nil {
					resolveRuns(r.Ruby.Base)
					resolveRuns(r.Ruby.RT)
				}
			}
		}
		resolveRuns(p.Runs)
	}
	var resolveBlocks func(blocks []WordBlock, ls *memListState, tblCondP *WordParagraph, tblCondR *WordRun)
	resolveTable := func(tbl *WordTable, ls *memListState) {
		if tbl == nil {
			return
		}
		tChain := collectChain(tbl.StyleID, "table", defTableStyle)
		var baseTbl WordTable
		var baseRow WordTableRow
		var baseCell WordTableCell
		var baseP *WordParagraph
		var baseR *WordRun
		condMap := make(map[string]WordTableStyleCond)
		for _, st := range tChain {
			if st.Table != nil {
				stT := st.Table
				for bi := 0; bi < 6; bi++ {
					if stT.Borders[bi] != nil || stT.ExplicitBorders[bi] {
						baseTbl.Borders[bi] = cloneSceneStrokePtr(stT.Borders[bi])
						baseTbl.BorderStyles[bi] = stT.BorderStyles[bi]
					}
				}
				for pi := 0; pi < 4; pi++ {
					if stT.HasDefaultPadding[pi] {
						baseTbl.DefaultPadding[pi] = stT.DefaultPadding[pi]
						baseTbl.HasDefaultPadding[pi] = true
					}
				}
				if stT.Shading != nil {
					baseTbl.Shading = cloneColorPtr(stT.Shading)
				}
				if stT.ShadingPaint != nil {
					baseTbl.ShadingPaint = cloneScenePaintPtr(stT.ShadingPaint)
				}
				if stT.Align != "" {
					baseTbl.Align = stT.Align
				}
				if stT.CellSpacing > 0 {
					baseTbl.CellSpacing = stT.CellSpacing
				}
			}
			if st.Row != nil {
				if st.Row.IsHeader {
					baseRow.IsHeader = true
				}
				if st.Row.CantSplit {
					baseRow.CantSplit = true
				}
				if st.Row.Height > 0 {
					baseRow.Height = st.Row.Height
					baseRow.ExactHeight = st.Row.ExactHeight
				}
			}
			if st.Cell != nil {
				if st.Cell.Shading != nil {
					baseCell.Shading = cloneColorPtr(st.Cell.Shading)
				}
				if st.Cell.ShadingPaint != nil {
					baseCell.ShadingPaint = cloneScenePaintPtr(st.Cell.ShadingPaint)
				}
				if st.Cell.VAlign != "" {
					baseCell.VAlign = st.Cell.VAlign
				}
				for bi := 0; bi < 4; bi++ {
					if st.Cell.Borders[bi] != nil || st.Cell.ExplicitBorders[bi] {
						baseCell.Borders[bi] = cloneSceneStrokePtr(st.Cell.Borders[bi])
						baseCell.BorderStyles[bi] = st.Cell.BorderStyles[bi]
					}
					if st.Cell.HasPadding[bi] {
						baseCell.Padding[bi] = st.Cell.Padding[bi]
						baseCell.HasPadding[bi] = true
					}
				}
			}
			if st.Paragraph != nil {
				if baseP == nil {
					baseP = docxCloneParagraph(st.Paragraph)
				} else {
					cp := docxCloneParagraph(st.Paragraph)
					applyParaDefaults(cp, baseP)
					baseP = cp
				}
			}
			if st.Run != nil {
				r := docxCloneRun(*st.Run)
				if baseR != nil {
					applyRunDefaults(&r, baseR)
				}
				baseR = &r
			}
			for _, tc := range st.TableConds {
				if tc.Type == "" {
					continue
				}
				ck := strings.ToLower(strings.TrimSpace(tc.Type))
				prev, exists := condMap[ck]
				if !exists {
					nc := WordTableStyleCond{
						Type:      tc.Type,
						Paragraph: docxCloneParagraph(tc.Paragraph),
						Table:     docxCloneTable(tc.Table),
						Row:       docxCloneTableRow(tc.Row),
					}
					if tc.Run != nil {
						rr := docxCloneRun(*tc.Run)
						nc.Run = &rr
					}
					if tc.Cell != nil {
						cc := docxCloneTableCell(*tc.Cell)
						nc.Cell = &cc
					}
					condMap[ck] = nc
					continue
				}
				if tc.Table != nil {
					if prev.Table == nil {
						prev.Table = docxCloneTable(tc.Table)
					} else {
						for bi := 0; bi < 6; bi++ {
							if tc.Table.Borders[bi] != nil || tc.Table.ExplicitBorders[bi] {
								prev.Table.Borders[bi] = cloneSceneStrokePtr(tc.Table.Borders[bi])
								prev.Table.BorderStyles[bi] = tc.Table.BorderStyles[bi]
								prev.Table.ExplicitBorders[bi] = tc.Table.ExplicitBorders[bi]
							}
						}
						for pi := 0; pi < 4; pi++ {
							if tc.Table.HasDefaultPadding[pi] {
								prev.Table.DefaultPadding[pi] = tc.Table.DefaultPadding[pi]
								prev.Table.HasDefaultPadding[pi] = true
							}
						}
						if tc.Table.Shading != nil {
							prev.Table.Shading = cloneColorPtr(tc.Table.Shading)
						}
						if tc.Table.ShadingPaint != nil {
							prev.Table.ShadingPaint = cloneScenePaintPtr(tc.Table.ShadingPaint)
						}
						if tc.Table.Align != "" {
							prev.Table.Align = tc.Table.Align
						}
						if tc.Table.CellSpacing > 0 {
							prev.Table.CellSpacing = tc.Table.CellSpacing
						}
					}
				}
				if tc.Row != nil {
					if prev.Row == nil {
						prev.Row = docxCloneTableRow(tc.Row)
					} else {
						if tc.Row.IsHeader {
							prev.Row.IsHeader = true
						}
						if tc.Row.CantSplit {
							prev.Row.CantSplit = true
						}
						if tc.Row.Height > 0 {
							prev.Row.Height = tc.Row.Height
							prev.Row.ExactHeight = tc.Row.ExactHeight
						}
					}
				}
				if tc.Cell != nil {
					if prev.Cell == nil {
						cc := docxCloneTableCell(*tc.Cell)
						prev.Cell = &cc
					} else {
						if tc.Cell.Shading != nil {
							prev.Cell.Shading = cloneColorPtr(tc.Cell.Shading)
						}
						if tc.Cell.ShadingPaint != nil {
							prev.Cell.ShadingPaint = cloneScenePaintPtr(tc.Cell.ShadingPaint)
						}
						if tc.Cell.VAlign != "" {
							prev.Cell.VAlign = tc.Cell.VAlign
						}
						for bi := 0; bi < 4; bi++ {
							if tc.Cell.Borders[bi] != nil || tc.Cell.ExplicitBorders[bi] {
								prev.Cell.Borders[bi] = cloneSceneStrokePtr(tc.Cell.Borders[bi])
								prev.Cell.BorderStyles[bi] = tc.Cell.BorderStyles[bi]
								prev.Cell.ExplicitBorders[bi] = tc.Cell.ExplicitBorders[bi]
							}
							if tc.Cell.HasPadding[bi] {
								prev.Cell.Padding[bi] = tc.Cell.Padding[bi]
								prev.Cell.HasPadding[bi] = true
							}
						}
					}
				}
				if tc.Paragraph != nil {
					if prev.Paragraph == nil {
						prev.Paragraph = docxCloneParagraph(tc.Paragraph)
					} else {
						cp := docxCloneParagraph(tc.Paragraph)
						applyParaDefaults(cp, prev.Paragraph)
						prev.Paragraph = cp
					}
				}
				if tc.Run != nil {
					rr := docxCloneRun(*tc.Run)
					if prev.Run != nil {
						applyRunDefaults(&rr, prev.Run)
					}
					prev.Run = &rr
				}
				condMap[ck] = prev
			}
		}
		for bi := 0; bi < 6; bi++ {
			if !tbl.ExplicitBorders[bi] && tbl.Borders[bi] == nil && baseTbl.Borders[bi] != nil {
				tbl.Borders[bi] = cloneSceneStrokePtr(baseTbl.Borders[bi])
				tbl.BorderStyles[bi] = baseTbl.BorderStyles[bi]
			}
		}
		for pi := 0; pi < 4; pi++ {
			if !tbl.HasDefaultPadding[pi] && baseTbl.HasDefaultPadding[pi] {
				tbl.DefaultPadding[pi] = baseTbl.DefaultPadding[pi]
				tbl.HasDefaultPadding[pi] = true
			}
		}
		if tbl.Shading == nil && baseTbl.Shading != nil {
			tbl.Shading = cloneColorPtr(baseTbl.Shading)
		}
		if tbl.ShadingPaint == nil && baseTbl.ShadingPaint != nil {
			tbl.ShadingPaint = cloneScenePaintPtr(baseTbl.ShadingPaint)
		}
		if tbl.Align == "" && baseTbl.Align != "" {
			tbl.Align = baseTbl.Align
		}
		if tbl.CellSpacing == 0 && baseTbl.CellSpacing > 0 {
			tbl.CellSpacing = baseTbl.CellSpacing
		}
		look := WordTableLook{FirstRow: true, FirstCol: true}
		if tbl.Look != nil {
			look = *tbl.Look
		}
		numRows := len(tbl.Rows)
		totalCols := len(tbl.ColWidths)
		for ri := range tbl.Rows {
			rc := tbl.Rows[ri].GridBefore + tbl.Rows[ri].GridAfter
			for ci := range tbl.Rows[ri].Cells {
				rc += max(tbl.Rows[ri].Cells[ci].ColSpan, 1)
			}
			if rc > totalCols {
				totalCols = rc
			}
		}
		for ri := range tbl.Rows {
			row := &tbl.Rows[ri]
			if !row.IsHeader && baseRow.IsHeader {
				row.IsHeader = true
			}
			if !row.CantSplit && baseRow.CantSplit {
				row.CantSplit = true
			}
			if row.Height == 0 && baseRow.Height > 0 {
				row.Height = baseRow.Height
				row.ExactHeight = baseRow.ExactHeight
			}
			isFirstRow := look.FirstRow && ri == 0
			isLastRow := look.LastRow && ri == numRows-1 && numRows > 1
			var rowConds []WordTableStyleCond
			if row.HasCnfStyle {
				if (row.CnfStyle & (1 << 6)) != 0 {
					if c, ok := condMap["band1horz"]; ok {
						rowConds = append(rowConds, c)
					}
				}
				if (row.CnfStyle & (1 << 7)) != 0 {
					if c, ok := condMap["band2horz"]; ok {
						rowConds = append(rowConds, c)
					}
				}
				if (row.CnfStyle & (1 << 0)) != 0 {
					if c, ok := condMap["firstrow"]; ok {
						rowConds = append(rowConds, c)
					}
				}
				if (row.CnfStyle & (1 << 1)) != 0 {
					if c, ok := condMap["lastrow"]; ok {
						rowConds = append(rowConds, c)
					}
				}
			} else {
				if !look.NoHBand {
					bandIdx := ri
					if look.FirstRow {
						bandIdx--
					}
					if bandIdx >= 0 && !isLastRow {
						if bandIdx%2 == 0 {
							if c, ok := condMap["band1horz"]; ok {
								rowConds = append(rowConds, c)
							}
						} else {
							if c, ok := condMap["band2horz"]; ok {
								rowConds = append(rowConds, c)
							}
						}
					}
				}
				if isFirstRow {
					if c, ok := condMap["firstrow"]; ok {
						rowConds = append(rowConds, c)
					}
				}
				if isLastRow {
					if c, ok := condMap["lastrow"]; ok {
						rowConds = append(rowConds, c)
					}
				}
			}
			for _, rc := range rowConds {
				if rc.Row != nil {
					if !row.IsHeader && rc.Row.IsHeader {
						row.IsHeader = true
					}
					if !row.CantSplit && rc.Row.CantSplit {
						row.CantSplit = true
					}
					if row.Height == 0 && rc.Row.Height > 0 {
						row.Height = rc.Row.Height
						row.ExactHeight = rc.Row.ExactHeight
					}
				}
			}
			colCursor := row.GridBefore
			for ci := range row.Cells {
				cell := &row.Cells[ci]
				colSpan := max(cell.ColSpan, 1)
				rowSpan := max(cell.RowSpan, 1)
				cellStartCol := colCursor
				colCursor += colSpan
				var cellConds []WordTableStyleCond
				if c, ok := condMap["wholetable"]; ok {
					cellConds = append(cellConds, c)
				}
				hasCnf := cell.HasCnfStyle || row.HasCnfStyle
				cnf := row.CnfStyle
				if cell.HasCnfStyle {
					cnf = cell.CnfStyle
				}
				if hasCnf {
					cnfKeys := []struct {
						bit uint
						key string
					}{
						{4, "band1vert"},
						{5, "band2vert"},
						{6, "band1horz"},
						{7, "band2horz"},
						{2, "firstcol"},
						{3, "lastcol"},
						{0, "firstrow"},
						{1, "lastrow"},
						{9, "nwcell"},
						{8, "necell"},
						{10, "swcell"},
						{11, "secell"},
					}
					for _, ck := range cnfKeys {
						if (cnf & (1 << ck.bit)) != 0 {
							if c, ok := condMap[ck.key]; ok {
								cellConds = append(cellConds, c)
							}
						}
					}
				} else {
					isFirstCol := look.FirstCol && cellStartCol == 0
					isLastCol := look.LastCol && totalCols > 1 && cellStartCol+colSpan-1 >= totalCols-1
					cellIsLastRow := look.LastRow && numRows > 1 && ri+rowSpan-1 >= numRows-1
					if !look.NoVBand {
						vIdx := cellStartCol
						if look.FirstCol {
							vIdx--
						}
						if vIdx >= 0 && !isLastCol {
							if vIdx%2 == 0 {
								if c, ok := condMap["band1vert"]; ok {
									cellConds = append(cellConds, c)
								}
							} else {
								if c, ok := condMap["band2vert"]; ok {
									cellConds = append(cellConds, c)
								}
							}
						}
					}
					cellConds = append(cellConds, rowConds...)
					if isFirstCol {
						if c, ok := condMap["firstcol"]; ok {
							cellConds = append(cellConds, c)
						}
					}
					if isLastCol {
						if c, ok := condMap["lastcol"]; ok {
							cellConds = append(cellConds, c)
						}
					}
					if isFirstRow && isFirstCol {
						if c, ok := condMap["nwcell"]; ok {
							cellConds = append(cellConds, c)
						}
					}
					if isFirstRow && isLastCol {
						if c, ok := condMap["necell"]; ok {
							cellConds = append(cellConds, c)
						}
					}
					if cellIsLastRow && isFirstCol {
						if c, ok := condMap["swcell"]; ok {
							cellConds = append(cellConds, c)
						}
					}
					if cellIsLastRow && isLastCol {
						if c, ok := condMap["secell"]; ok {
							cellConds = append(cellConds, c)
						}
					}
				}
				var effCondP *WordParagraph
				var effCondR *WordRun
				if baseP != nil {
					effCondP = docxCloneParagraph(baseP)
				}
				if baseR != nil {
					r := docxCloneRun(*baseR)
					effCondR = &r
				}
				condCell := docxCloneTableCell(baseCell)
				var condTblBorders [6]*SceneStroke
				var condTblBdrStyles [6]string
				for _, cc := range cellConds {
					if cc.Table != nil {
						for bi := 0; bi < 6; bi++ {
							if cc.Table.Borders[bi] != nil {
								condTblBorders[bi] = cloneSceneStrokePtr(cc.Table.Borders[bi])
								condTblBdrStyles[bi] = cc.Table.BorderStyles[bi]
							}
						}
					}
					if cc.Cell != nil {
						if cc.Cell.Shading != nil {
							condCell.Shading = cloneColorPtr(cc.Cell.Shading)
						}
						if cc.Cell.ShadingPaint != nil {
							condCell.ShadingPaint = cloneScenePaintPtr(cc.Cell.ShadingPaint)
						}
						if cc.Cell.VAlign != "" {
							condCell.VAlign = cc.Cell.VAlign
						}
						for bi := 0; bi < 4; bi++ {
							if cc.Cell.Borders[bi] != nil || cc.Cell.ExplicitBorders[bi] {
								condCell.Borders[bi] = cloneSceneStrokePtr(cc.Cell.Borders[bi])
								condCell.BorderStyles[bi] = cc.Cell.BorderStyles[bi]
							}
							if cc.Cell.HasPadding[bi] {
								condCell.Padding[bi] = cc.Cell.Padding[bi]
								condCell.HasPadding[bi] = true
							}
						}
					}
					if cc.Paragraph != nil {
						if effCondP == nil {
							effCondP = docxCloneParagraph(cc.Paragraph)
						} else {
							cp := docxCloneParagraph(cc.Paragraph)
							applyParaDefaults(cp, effCondP)
							effCondP = cp
						}
					}
					if cc.Run != nil {
						if effCondR == nil {
							r := docxCloneRun(*cc.Run)
							effCondR = &r
						} else {
							r := docxCloneRun(*cc.Run)
							applyRunDefaults(&r, effCondR)
							effCondR = &r
						}
					}
				}
				if cell.Shading == nil && cell.ShadingPaint == nil {
					if condCell.ShadingPaint != nil {
						cell.ShadingPaint = cloneScenePaintPtr(condCell.ShadingPaint)
					} else if condCell.Shading != nil {
						cell.Shading = cloneColorPtr(condCell.Shading)
					} else if tbl.ShadingPaint != nil {
						cell.ShadingPaint = cloneScenePaintPtr(tbl.ShadingPaint)
					} else if tbl.Shading != nil {
						cell.Shading = cloneColorPtr(tbl.Shading)
					}
				}
				if cell.VAlign == "" && condCell.VAlign != "" {
					cell.VAlign = condCell.VAlign
				}
				for pi := 0; pi < 4; pi++ {
					if !cell.HasPadding[pi] {
						if condCell.HasPadding[pi] {
							cell.Padding[pi] = condCell.Padding[pi]
							cell.HasPadding[pi] = true
						} else if tbl.HasDefaultPadding[pi] {
							cell.Padding[pi] = tbl.DefaultPadding[pi]
							cell.HasPadding[pi] = true
						}
					}
				}
				tblEdgeIdx := [4]int{0, 1, 2, 3}
				if ri > 0 {
					tblEdgeIdx[0] = 4
				}
				if ri+rowSpan-1 < numRows-1 {
					tblEdgeIdx[2] = 4
				}
				if cellStartCol > 0 {
					tblEdgeIdx[3] = 5
				}
				if cellStartCol+colSpan-1 < totalCols-1 {
					tblEdgeIdx[1] = 5
				}
				for bi := 0; bi < 4; bi++ {
					if cell.ExplicitBorders[bi] || cell.Borders[bi] != nil {
						continue
					}
					if condCell.Borders[bi] != nil {
						cell.Borders[bi] = cloneSceneStrokePtr(condCell.Borders[bi])
						cell.BorderStyles[bi] = condCell.BorderStyles[bi]
					} else if condTblBorders[tblEdgeIdx[bi]] != nil {
						cell.Borders[bi] = cloneSceneStrokePtr(condTblBorders[tblEdgeIdx[bi]])
						cell.BorderStyles[bi] = condTblBdrStyles[tblEdgeIdx[bi]]
					} else if tbl.Borders[tblEdgeIdx[bi]] != nil {
						cell.Borders[bi] = cloneSceneStrokePtr(tbl.Borders[tblEdgeIdx[bi]])
						cell.BorderStyles[bi] = tbl.BorderStyles[tblEdgeIdx[bi]]
						if tblEdgeIdx[bi] == 4 {
							cell.borderSpecs[bi].fromInsideH = true
						}
					}
				}
				resolveBlocks(cell.Blocks, ls, effCondP, effCondR)
			}
		}
	}
	resolveBlocks = func(blocks []WordBlock, ls *memListState, tblCondP *WordParagraph, tblCondR *WordRun) {
		for i := range blocks {
			blk := &blocks[i]
			switch blk.Kind {
			case "paragraph":
				if blk.Paragraph != nil {
					resolvePara(blk.Paragraph, ls, tblCondP, tblCondR)
					for ri := range blk.Paragraph.Runs {
						if sh := blk.Paragraph.Runs[ri].Shape; sh != nil {
							var walkShape func(s *WordShape)
							walkShape = func(s *WordShape) {
								if s == nil {
									return
								}
								if len(s.Blocks) > 0 {
									resolveBlocks(s.Blocks, newMemListState(), nil, nil)
								}
								for pi := range s.Paragraphs {
									resolvePara(&s.Paragraphs[pi], newMemListState(), nil, nil)
								}
								for _, ch := range s.Children {
									walkShape(ch)
								}
							}
							walkShape(sh)
						}
					}
				}
			case "table":
				resolveTable(blk.Table, ls)
			case "sdt":
				if blk.SDT != nil {
					resolveBlocks(blk.SDT.Blocks, ls, tblCondP, tblCondR)
				}
			}
		}
	}
	bodyLS := newMemListState()
	for _, sec := range out.Sections {
		if sec == nil {
			continue
		}
		resolveBlocks(sec.Blocks, bodyLS, nil, nil)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil {
				resolveBlocks(hf.Blocks, newMemListState(), nil, nil)
			}
		}
	}
	for i := range out.Footnotes {
		resolveBlocks(out.Footnotes[i].Blocks, newMemListState(), nil, nil)
	}
	for i := range out.Endnotes {
		resolveBlocks(out.Endnotes[i].Blocks, newMemListState(), nil, nil)
	}
	for i := range out.Comments {
		resolveBlocks(out.Comments[i].Blocks, newMemListState(), nil, nil)
	}
	return out
}

// docxApplyBlockRevision 将块级修订元数据递归挂载到尚未携带修订标记的段落Run、空段落、表格行与SDT块上
// 入参: blks 目标块切片, rev 块级修订记录指针
func docxApplyBlockRevision(blks []WordBlock, rev *WordRevision) {
	if rev == nil {
		return
	}
	for bi := range blks {
		switch blks[bi].Kind {
		case "paragraph":
			if blks[bi].Paragraph != nil {
				p := blks[bi].Paragraph
				for ri := range p.Runs {
					if p.Runs[ri].Revision == nil {
						p.Runs[ri].Revision = docxCloneRevision(rev)
					}
				}
				if p.Revision == nil && len(p.Runs) == 0 {
					p.Revision = docxCloneRevision(rev)
				}
			}
		case "table":
			if blks[bi].Table != nil {
				for ri := range blks[bi].Table.Rows {
					if blks[bi].Table.Rows[ri].Revision == nil {
						blks[bi].Table.Rows[ri].Revision = docxCloneRevision(rev)
					}
				}
			}
		case "sdt":
			if blks[bi].SDT != nil {
				docxApplyBlockRevision(blks[bi].SDT.Blocks, rev)
			}
		}
	}
}

// Word 解析并返回DOCX格式文档的独立深拷贝WordDocument副本（关闭后返回os.ErrClosed）
// 返回: *WordDocument 文档副本指针, error 错误信息
func (r *Reader) Word() (*WordDocument, error) {
	return r.WordContext(context.Background())
}

// registerDynamicText 将动态域SceneText及其排版上下文登记到目标页面与引擎全局池
// 入参: pb 目标页面构建器, st 动态域文本元素指针, rec 动态域上下文记录
func (e *docxLayoutEngine) registerDynamicText(pb *docxPageBuilder, st *SceneText, rec docxDynamicTextRec) {
	if st == nil {
		return
	}
	if e != nil {
		if e.allDynamicTexts == nil {
			e.allDynamicTexts = make(map[*SceneText]docxDynamicTextRec)
		}
		e.allDynamicTexts[st] = rec
	}
	if pb != nil {
		if pb.dynamicTexts == nil {
			pb.dynamicTexts = make(map[*SceneText]docxDynamicTextRec)
		}
		pb.dynamicTexts[st] = rec
	}
}

// translateElementsForPage 平移场景元素列表并同步迁移pb与全局池中的动态域SceneText映射及制表位前导元素引用
// 入参: pb 目标页面构建器, elems 场景元素列表, dx 水平偏移量, dy 垂直偏移量, removeOld 是否从目标页面移除旧Text键
// 返回: []SceneElement 平移后的场景元素列表
func (e *docxLayoutEngine) translateElementsForPage(pb *docxPageBuilder, elems []SceneElement, dx, dy float64, removeOld bool) []SceneElement {
	if len(elems) == 0 {
		return nil
	}
	var textMap map[*SceneText]*SceneText
	var pathMap map[*ScenePath]*ScenePath
	var migrated []*SceneText
	out := docxTranslateElementsWithHook(elems, dx, dy, func(oldT, newT *SceneText, tdx, tdy float64) {
		if textMap == nil {
			textMap = make(map[*SceneText]*SceneText)
		}
		textMap[oldT] = newT
		var rec docxDynamicTextRec
		var ok bool
		if pb != nil && pb.dynamicTexts != nil {
			rec, ok = pb.dynamicTexts[oldT]
		}
		if !ok && e != nil && e.allDynamicTexts != nil {
			rec, ok = e.allDynamicTexts[oldT]
		}
		if !ok {
			return
		}
		if removeOld && pb != nil && pb.dynamicTexts != nil {
			delete(pb.dynamicTexts, oldT)
		}
		rec.lineAvailL += tdx
		rec.lineAvailR += tdx
		rec.tabStartX += tdx
		rec.tabTargetX += tdx
		rec.refY += tdy
		e.registerDynamicText(pb, newT, rec)
		migrated = append(migrated, newT)
	}, func(oldP, newP *ScenePath) {
		if pathMap == nil {
			pathMap = make(map[*ScenePath]*ScenePath)
		}
		pathMap[oldP] = newP
	})
	for _, nt := range migrated {
		var rec docxDynamicTextRec
		var ok bool
		if pb != nil && pb.dynamicTexts != nil {
			rec, ok = pb.dynamicTexts[nt]
		} else if e != nil && e.allDynamicTexts != nil {
			rec, ok = e.allDynamicTexts[nt]
		}
		if !ok {
			continue
		}
		updated := false
		if rec.leaderText != nil {
			if mapped, hit := textMap[rec.leaderText]; hit {
				rec.leaderText = mapped
				updated = true
			}
		}
		if rec.leaderPath != nil {
			if mapped, hit := pathMap[rec.leaderPath]; hit {
				rec.leaderPath = mapped
				updated = true
			}
		}
		if updated {
			e.registerDynamicText(pb, nt, rec)
		}
	}
	return out
}

// clipElementsVerticalForPage 按纵坐标区间[y0,y1]裁剪元素并同步迁移动态域SceneText映射至目标页面与全局池
// 入参: pb 目标页面构建器, elems 待裁剪场景元素列表, y0 区间顶边Y, y1 区间底边Y
// 返回: []SceneElement 裁剪并归零平移后的场景元素列表
func (e *docxLayoutEngine) clipElementsVerticalForPage(pb *docxPageBuilder, elems []SceneElement, y0, y1 float64) []SceneElement {
	if len(elems) == 0 || y1 <= y0 {
		return nil
	}
	var textMap map[*SceneText]*SceneText
	var migrated []*SceneText
	out := docxClipElementsVerticalWithHook(elems, y0, y1, func(oldT, newT *SceneText, tdy float64) {
		if textMap == nil {
			textMap = make(map[*SceneText]*SceneText)
		}
		textMap[oldT] = newT
		var rec docxDynamicTextRec
		var ok bool
		if pb != nil && pb.dynamicTexts != nil {
			rec, ok = pb.dynamicTexts[oldT]
		}
		if !ok && e != nil && e.allDynamicTexts != nil {
			rec, ok = e.allDynamicTexts[oldT]
		}
		if !ok {
			return
		}
		rec.refY += tdy
		e.registerDynamicText(pb, newT, rec)
		migrated = append(migrated, newT)
	})
	for _, nt := range migrated {
		var rec docxDynamicTextRec
		var ok bool
		if pb != nil && pb.dynamicTexts != nil {
			rec, ok = pb.dynamicTexts[nt]
		} else if e != nil && e.allDynamicTexts != nil {
			rec, ok = e.allDynamicTexts[nt]
		}
		if !ok || rec.leaderText == nil {
			continue
		}
		if mapped, hit := textMap[rec.leaderText]; hit {
			rec.leaderText = mapped
			e.registerDynamicText(pb, nt, rec)
		}
	}
	return out
}

// WordContext 携带Context解析并返回DOCX格式文档的独立深拷贝WordDocument副本（关闭后返回os.ErrClosed）
// 入参: ctx 取消Context，nil采用Background
// 返回: *WordDocument 文档副本指针, error 解析或取消错误
func (r *Reader) WordContext(ctx context.Context) (*WordDocument, error) {
	if r == nil || r.isClosed() {
		return nil, os.ErrClosed
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if r.format != FormatDOCX {
		return nil, ErrUnsupportedFormat
	}
	prov, ok := r.provider.(*docxProvider)
	if !ok {
		return nil, ErrUnsupportedFormat
	}
	doc, err := prov.ensureParsed()
	if err != nil {
		return nil, err
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	prov.ensureFontsRegistered(r.fonts)
	cloned := docxCloneDocument(doc)
	prov.mu.Lock()
	cachedBMs := prov.bookmarksCache
	prov.mu.Unlock()
	if len(cachedBMs) > 0 && len(cloned.Bookmarks) == len(cachedBMs) {
		for i := range cloned.Bookmarks {
			cloned.Bookmarks[i].Page = cachedBMs[i].Page
			cloned.Bookmarks[i].Top = cachedBMs[i].Top
		}
	}
	return cloned, nil
}

// VerifyPassword 校验给定明文口令是否匹配文档编辑保护或写保护口令哈希及明文配置
// 入参: password 明文口令字节切片
// 返回: bool 口令是否匹配
func (p *WordProtection) VerifyPassword(password []byte) bool {
	if p == nil {
		return false
	}
	if (len(p.Hash.Hash) > 0 || p.Hash.LegacyXOR != 0) && verifyProtectionPassword(password, p.Hash) {
		return true
	}
	if (len(p.WriteHash.Hash) > 0 || p.WriteHash.LegacyXOR != 0) && verifyProtectionPassword(password, p.WriteHash) {
		return true
	}
	if len(p.Hash.Hash) == 0 && p.Hash.LegacyXOR == 0 && len(p.Password) > 0 && subtle.ConstantTimeCompare(password, p.Password) == 1 {
		return true
	}
	if len(p.WriteHash.Hash) == 0 && p.WriteHash.LegacyXOR == 0 && len(p.WritePassword) > 0 && subtle.ConstantTimeCompare(password, p.WritePassword) == 1 {
		return true
	}
	return false
}

// Clone 深拷贝当前WordBlock（段落、表格、内容控件或altChunk嵌入块）
// 返回: WordBlock 深拷贝块对象
func (b WordBlock) Clone() WordBlock {
	cp := WordBlock{Kind: b.Kind}
	if b.Paragraph != nil {
		cp.Paragraph = docxCloneParagraph(b.Paragraph)
	}
	if b.Table != nil {
		cp.Table = docxCloneTable(b.Table)
	}
	if b.SDT != nil {
		cp.SDT = docxCloneSDT(b.SDT)
	}
	if b.AltChunk != nil {
		cp.AltChunk = docxCloneAltChunk(b.AltChunk)
	}
	return cp
}

// Clone 深拷贝当前段落及其全部Run、样式与内嵌对象
// 返回: *WordParagraph 深拷贝段落指针
func (p *WordParagraph) Clone() *WordParagraph {
	return docxCloneParagraph(p)
}

// AddHyperlink 向段落末尾追加带默认蓝色下划线样式的超链接Run并返回其指针
// 入参: text 显示文本, uri 目标链接URI
// 返回: *WordRun 新追加的超链接Run指针
func (p *WordParagraph) AddHyperlink(text, uri string) *WordRun {
	if p == nil || uri == "" {
		return nil
	}
	if text == "" {
		text = uri
	}
	p.Runs = append(p.Runs, WordRun{
		Text:           text,
		LinkURI:        uri,
		Color:          rgb8Color(0x05, 0x63, 0xC1),
		Underline:      true,
		UnderlineStyle: "single",
	})
	return &p.Runs[len(p.Runs)-1]
}

// DeleteHyperlink 清除段落中匹配目标URI的超链接属性（空串清除全部）并返回清除数量
// 入参: uri 目标超链接URI（空串清除全部）
// 返回: int 清除的超链接数量
func (p *WordParagraph) DeleteHyperlink(uri string) int {
	if p == nil {
		return 0
	}
	return docxDeleteHyperlinkInBlocks([]WordBlock{{Kind: "paragraph", Paragraph: p}}, uri)
}

// Clone 深拷贝当前表格行及其全部单元格与块树
// 返回: *WordTableRow 深拷贝表格行指针
func (r *WordTableRow) Clone() *WordTableRow {
	return docxCloneTableRow(r)
}

// ReplaceText 跨Run安全替换整份文档（含页眉页脚、正文、表格、SDT、文本框、脚注与尾注）中的占位符并返回替换总次数
// 入参: replacements 占位符到替换文本的映射表
// 返回: int 替换总次数
func (d *WordDocument) ReplaceText(replacements map[string]string) int {
	if d == nil || len(replacements) == 0 {
		return 0
	}
	keys := make([]string, 0, len(replacements))
	for k := range replacements {
		if k != "" {
			keys = append(keys, k)
		}
	}
	if len(keys) == 0 {
		return 0
	}
	sort.Slice(keys, func(i, j int) bool {
		if len(keys[i]) != len(keys[j]) {
			return len(keys[i]) > len(keys[j])
		}
		return keys[i] < keys[j]
	})
	total := 0
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				total += docxReplaceBlocksText(hf.Blocks, keys, replacements)
			}
		}
		total += docxReplaceBlocksText(sec.Blocks, keys, replacements)
	}
	for i := range d.Footnotes {
		total += docxReplaceBlocksText(d.Footnotes[i].Blocks, keys, replacements)
	}
	for i := range d.Endnotes {
		total += docxReplaceBlocksText(d.Endnotes[i].Blocks, keys, replacements)
	}
	for i := range d.Comments {
		total += docxReplaceBlocksText(d.Comments[i].Blocks, keys, replacements)
	}
	return total
}

// FindText 跨Run在整份文档中查找所有匹配文本片段的位置与段落引用
// 入参: query 目标查询子串
// 返回: []WordTextMatch 文本匹配结果切片
func (d *WordDocument) FindText(query string) []WordTextMatch {
	if d == nil || query == "" {
		return nil
	}
	var matches []WordTextMatch
	seenHF := make(map[*WordHeaderFooter]bool)
	for si, sec := range d.Sections {
		if sec == nil {
			continue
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
				docxFindBlocksText(pair.hf.Blocks, query, si, pair.name, &matches)
			}
		}
		docxFindBlocksText(sec.Blocks, query, si, "body", &matches)
	}
	for i := range d.Footnotes {
		docxFindBlocksText(d.Footnotes[i].Blocks, query, -1, "footnote", &matches)
	}
	for i := range d.Endnotes {
		docxFindBlocksText(d.Endnotes[i].Blocks, query, -1, "endnote", &matches)
	}
	for i := range d.Comments {
		docxFindBlocksText(d.Comments[i].Blocks, query, -1, "comment", &matches)
	}
	return matches
}

// ReplaceTextRegexp 跨Run使用正则表达式替换整份文档中的匹配文本并返回替换总次数
// 入参: re 正则表达式对象, repl 替换模板字符串
// 返回: int 替换总次数
func (d *WordDocument) ReplaceTextRegexp(re *regexp.Regexp, repl string) int {
	if d == nil || re == nil {
		return 0
	}
	total := 0
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				total += docxReplaceBlocksRegexp(hf.Blocks, re, repl)
			}
		}
		total += docxReplaceBlocksRegexp(sec.Blocks, re, repl)
	}
	for i := range d.Footnotes {
		total += docxReplaceBlocksRegexp(d.Footnotes[i].Blocks, re, repl)
	}
	for i := range d.Endnotes {
		total += docxReplaceBlocksRegexp(d.Endnotes[i].Blocks, re, repl)
	}
	for i := range d.Comments {
		total += docxReplaceBlocksRegexp(d.Comments[i].Blocks, re, repl)
	}
	return total
}

// ReplaceImage 在整份文档（含页眉页脚、正文、表格、SDT、文本框、组合形状、脚注、尾注与批注）中将文本占位符原地替换为内嵌图片并返回替换次数
// 入参: placeholder 文本占位符, img 目标内嵌图片
// 返回: int 替换总次数
func (d *WordDocument) ReplaceImage(placeholder string, img WordImage) int {
	if d == nil || placeholder == "" || (len(img.Data) == 0 && len(img.SVGData) == 0) {
		return 0
	}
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
	cp.Inline = true
	total := 0
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				total += docxReplaceBlocksImage(hf.Blocks, placeholder, cp)
			}
		}
		total += docxReplaceBlocksImage(sec.Blocks, placeholder, cp)
	}
	for i := range d.Footnotes {
		total += docxReplaceBlocksImage(d.Footnotes[i].Blocks, placeholder, cp)
	}
	for i := range d.Endnotes {
		total += docxReplaceBlocksImage(d.Endnotes[i].Blocks, placeholder, cp)
	}
	for i := range d.Comments {
		total += docxReplaceBlocksImage(d.Comments[i].Blocks, placeholder, cp)
	}
	return total
}

// ReplaceImageByAltText 按Alt替代文本在整份文档（含正文、表格与页眉页脚）中原地替换占位图片字节并返回替换总数
// 入参: altText 目标替代文本, imgData 新图像字节数据, format 目标图像格式
// 返回: int 替换总次数
func (d *WordDocument) ReplaceImageByAltText(altText string, imgData []byte, format string) int {
	if d == nil || altText == "" || len(imgData) == 0 {
		return 0
	}
	total := 0
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				total += docxReplaceBlocksImageByAlt(hf.Blocks, altText, imgData, format)
			}
		}
		total += docxReplaceBlocksImageByAlt(sec.Blocks, altText, imgData, format)
	}
	for i := range d.Footnotes {
		total += docxReplaceBlocksImageByAlt(d.Footnotes[i].Blocks, altText, imgData, format)
	}
	for i := range d.Endnotes {
		total += docxReplaceBlocksImageByAlt(d.Endnotes[i].Blocks, altText, imgData, format)
	}
	for i := range d.Comments {
		total += docxReplaceBlocksImageByAlt(d.Comments[i].Blocks, altText, imgData, format)
	}
	return total
}

// AcceptAllRevisions 接受整份文档的全部修订（保留插入内容并清除标记、彻底删除修订删除内容）
func (d *WordDocument) AcceptAllRevisions() {
	docxProcessDocumentRevisions(d, true, nil)
}

// RejectAllRevisions 拒绝整份文档的全部修订（删除修订插入内容、恢复删除内容并还原全部属性修订快照）
func (d *WordDocument) RejectAllRevisions() {
	docxProcessDocumentRevisions(d, false, nil)
}

// Revisions 收集并返回整份文档中的全部修订记录切片（包含节、页眉页脚、正文、表格、SDT、脚注、尾注与批注）
// 返回: []WordRevision 文档全部修订记录副本切片
func (d *WordDocument) Revisions() []WordRevision {
	if d == nil {
		return nil
	}
	var out []WordRevision
	seenHF := make(map[*WordHeaderFooter]bool)
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		if sec.Revision != nil {
			out = append(out, *docxCloneRevision(sec.Revision))
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && !seenHF[hf] {
				seenHF[hf] = true
				docxCollectBlocksRevisions(hf.Blocks, &out)
			}
		}
		docxCollectBlocksRevisions(sec.Blocks, &out)
	}
	for i := range d.Footnotes {
		docxCollectBlocksRevisions(d.Footnotes[i].Blocks, &out)
	}
	for i := range d.Endnotes {
		docxCollectBlocksRevisions(d.Endnotes[i].Blocks, &out)
	}
	for i := range d.Comments {
		docxCollectBlocksRevisions(d.Comments[i].Blocks, &out)
	}
	return out
}

// AcceptRevision 按修订ID接受文档中匹配的修订条目
// 入参: id 目标修订ID
// 返回: bool 是否命中并处理了至少一条修订
func (d *WordDocument) AcceptRevision(id int) bool {
	return docxProcessDocumentRevisions(d, true, func(rev *WordRevision) bool { return rev != nil && rev.ID == id }) > 0
}

// RejectRevision 按修订ID拒绝文档中匹配的修订条目并恢复属性修订的旧属性快照
// 入参: id 目标修订ID
// 返回: bool 是否命中并处理了至少一条修订
func (d *WordDocument) RejectRevision(id int) bool {
	return docxProcessDocumentRevisions(d, false, func(rev *WordRevision) bool { return rev != nil && rev.ID == id }) > 0
}

// AcceptRevisionsByAuthor 按作者名接受文档中该作者的全部修订并返回处理条数
// 入参: author 目标修订作者名
// 返回: int 已接受处理的修订条数
func (d *WordDocument) AcceptRevisionsByAuthor(author string) int {
	return docxProcessDocumentRevisions(d, true, func(rev *WordRevision) bool { return rev != nil && rev.Author == author })
}

// RejectRevisionsByAuthor 按作者名拒绝文档中该作者的全部修订（含属性快照恢复）并返回处理条数
// 入参: author 目标修订作者名
// 返回: int 已拒绝处理的修订条数
func (d *WordDocument) RejectRevisionsByAuthor(author string) int {
	return docxProcessDocumentRevisions(d, false, func(rev *WordRevision) bool { return rev != nil && rev.Author == author })
}

// FindSDTByTag 按Tag属性查找文档内首个匹配的WordSDT内容控件
// 入参: tag 内容控件标签名
// 返回: *WordSDT 匹配的内容控件指针
func (d *WordDocument) FindSDTByTag(tag string) *WordSDT {
	if d == nil || tag == "" {
		return nil
	}
	return d.findSDT(func(s *WordSDT) bool { return s.Tag == tag })
}

// FindSDTByAlias 按Alias别名属性查找文档内首个匹配的WordSDT内容控件
// 入参: alias 内容控件别名
// 返回: *WordSDT 匹配的内容控件指针
func (d *WordDocument) FindSDTByAlias(alias string) *WordSDT {
	if d == nil || alias == "" {
		return nil
	}
	return d.findSDT(func(s *WordSDT) bool { return s.Alias == alias })
}

// FindSDTByID 按ID属性查找文档内首个匹配的WordSDT内容控件
// 入参: id 内容控件标识
// 返回: *WordSDT 匹配的内容控件指针
func (d *WordDocument) FindSDTByID(id string) *WordSDT {
	if d == nil || id == "" {
		return nil
	}
	return d.findSDT(func(s *WordSDT) bool { return s.ID == id })
}

// SetSDTTextByTag 按Tag定位内容控件并更新其显示文本或复选框状态
// 入参: tag 内容控件标签名, text 目标文本或复选框状态文本
// 返回: error 错误信息
func (d *WordDocument) SetSDTTextByTag(tag, text string) error {
	if d == nil {
		return ErrNilArgument
	}
	sdt := d.FindSDTByTag(tag)
	if sdt == nil {
		return fmt.Errorf("%w: sdt tag %q", ErrNotFound, tag)
	}
	docxSetSDTText(sdt, text)
	return nil
}

// findSDT 遍历文档各节、页眉页脚与SDT表查找首个满足条件的WordSDT
// 入参: match 内容控件匹配谓词函数
// 返回: *WordSDT 首个匹配的内容控件指针
func (d *WordDocument) findSDT(match func(*WordSDT) bool) *WordSDT {
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		if hit := docxFindSDTInBlocks(sec.Blocks, match); hit != nil {
			return hit
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil {
				if hit := docxFindSDTInBlocks(hf.Blocks, match); hit != nil {
					return hit
				}
			}
		}
	}
	for _, s := range d.SDTs {
		if s != nil && match(s) {
			return s
		}
	}
	return nil
}

// BookmarkText 返回指定书签覆盖范围内的纯文本内容（不存在返回ErrNotFound）
// 入参: name 书签名称
// 返回: string 书签覆盖纯文本, error 错误信息
func (d *WordDocument) BookmarkText(name string) (string, error) {
	if d == nil {
		return "", ErrNilArgument
	}
	if name == "" {
		return "", fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
	}
	var runBuf, paraBuf strings.Builder
	foundRun, foundPara := false, false
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		docxCollectBookmarkTextInBlocks(sec.Blocks, name, &runBuf, &paraBuf, &foundRun, &foundPara)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil {
				docxCollectBookmarkTextInBlocks(hf.Blocks, name, &runBuf, &paraBuf, &foundRun, &foundPara)
			}
		}
	}
	if foundRun {
		return runBuf.String(), nil
	}
	if foundPara {
		return paraBuf.String(), nil
	}
	for _, bm := range d.Bookmarks {
		if bm.Name == name {
			return "", nil
		}
	}
	return "", fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
}

// SetBookmarkText 替换指定书签范围内的文本内容并保留原有格式（不存在返回ErrNotFound）
// 入参: name 书签名称, text 目标替换文本
// 返回: error 错误信息
func (d *WordDocument) SetBookmarkText(name, text string) error {
	if d == nil {
		return ErrNilArgument
	}
	if name == "" {
		return fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		if docxSetBookmarkTextInBlocks(sec.Blocks, name, text) {
			return nil
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && docxSetBookmarkTextInBlocks(hf.Blocks, name, text) {
				return nil
			}
		}
	}
	return fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
}

// DeleteBookmark 删除指定名称书签及其在全文档段落与Run上的标记（不存在返回ErrNotFound）
// 入参: name 书签名称
// 返回: error 错误信息
func (d *WordDocument) DeleteBookmark(name string) error {
	if d == nil {
		return ErrNilArgument
	}
	if name == "" {
		return fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
	}
	found := false
	kept := d.Bookmarks[:0]
	for _, bm := range d.Bookmarks {
		if bm.Name == name {
			found = true
			continue
		}
		kept = append(kept, bm)
	}
	d.Bookmarks = kept
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		if docxDeleteBookmarkInBlocks(sec.Blocks, name) {
			found = true
		}
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil && docxDeleteBookmarkInBlocks(hf.Blocks, name) {
				found = true
			}
		}
	}
	if !found {
		return fmt.Errorf("%w: bookmark %q", ErrNotFound, name)
	}
	return nil
}

// AddHyperlink 向文档最后一节追加包含超链接的段落并返回段落指针
// 入参: text 显示文本, uri 目标链接URI
// 返回: *WordParagraph 新追加的段落指针
func (d *WordDocument) AddHyperlink(text, uri string) *WordParagraph {
	if d == nil || uri == "" {
		return nil
	}
	p := d.AddParagraph(WordParagraph{})
	p.AddHyperlink(text, uri)
	return p
}

// DeleteHyperlink 清除整份文档中匹配目标URI的超链接（空串清除全部）并返回清除数量
// 入参: uri 目标超链接URI（空串清除全部）
// 返回: int 清除的超链接数量
func (d *WordDocument) DeleteHyperlink(uri string) int {
	if d == nil {
		return 0
	}
	total := 0
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		total += docxDeleteHyperlinkInBlocks(sec.Blocks, uri)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.Footer, sec.FirstHeader, sec.FirstFooter, sec.EvenHeader, sec.EvenFooter} {
			if hf != nil {
				total += docxDeleteHyperlinkInBlocks(hf.Blocks, uri)
			}
		}
	}
	for i := range d.Footnotes {
		total += docxDeleteHyperlinkInBlocks(d.Footnotes[i].Blocks, uri)
	}
	for i := range d.Endnotes {
		total += docxDeleteHyperlinkInBlocks(d.Endnotes[i].Blocks, uri)
	}
	return total
}

// AddFootnote 追加脚注并在可选目标段落末尾插入脚注引用，返回新分配的脚注ID
// 入参: text 脚注文本内容, targetPara 可选目标段落指针
// 返回: int 新分配的脚注编号, error 错误信息
func (d *WordDocument) AddFootnote(text string, targetPara *WordParagraph) (int, error) {
	if d == nil {
		return 0, ErrNilArgument
	}
	nextID := 1
	for _, n := range d.Footnotes {
		if n.ID >= nextID {
			nextID = n.ID + 1
		}
	}
	d.Footnotes = append(d.Footnotes, WordNote{
		ID: nextID,
		Blocks: []WordBlock{
			{
				Kind:      "paragraph",
				Paragraph: &WordParagraph{Runs: []WordRun{{Text: text, FontSize: docxFootnoteFontSize}}},
			},
		},
	})
	if targetPara != nil {
		targetPara.Runs = append(targetPara.Runs, WordRun{FootnoteID: nextID})
	}
	return nextID, nil
}

// DeleteFootnote 按ID删除脚注并清理全文档引用（不存在返回ErrNotFound）
// 入参: id 脚注编号
// 返回: error 错误信息
func (d *WordDocument) DeleteFootnote(id int) error {
	if d == nil {
		return ErrNilArgument
	}
	found := false
	kept := d.Footnotes[:0]
	for _, n := range d.Footnotes {
		if n.ID == id {
			found = true
			continue
		}
		kept = append(kept, n)
	}
	d.Footnotes = kept
	if !found {
		return fmt.Errorf("%w: footnote %d", ErrNotFound, id)
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		docxStripNoteIDsFromBlocks(sec.Blocks, true, id)
	}
	return nil
}

// AddEndnote 追加尾注并在可选目标段落末尾插入尾注引用，返回新分配的尾注ID
// 入参: text 尾注文本内容, targetPara 可选目标段落指针
// 返回: int 新分配的尾注编号, error 错误信息
func (d *WordDocument) AddEndnote(text string, targetPara *WordParagraph) (int, error) {
	if d == nil {
		return 0, ErrNilArgument
	}
	nextID := 1
	for _, n := range d.Endnotes {
		if n.ID >= nextID {
			nextID = n.ID + 1
		}
	}
	d.Endnotes = append(d.Endnotes, WordNote{
		ID: nextID,
		Blocks: []WordBlock{
			{
				Kind:      "paragraph",
				Paragraph: &WordParagraph{Runs: []WordRun{{Text: text, FontSize: docxFootnoteFontSize}}},
			},
		},
	})
	if targetPara != nil {
		targetPara.Runs = append(targetPara.Runs, WordRun{EndnoteID: nextID})
	}
	return nextID, nil
}

// DeleteEndnote 按ID删除尾注并清理全文档引用（不存在返回ErrNotFound）
// 入参: id 尾注编号
// 返回: error 错误信息
func (d *WordDocument) DeleteEndnote(id int) error {
	if d == nil {
		return ErrNilArgument
	}
	found := false
	kept := d.Endnotes[:0]
	for _, n := range d.Endnotes {
		if n.ID == id {
			found = true
			continue
		}
		kept = append(kept, n)
	}
	d.Endnotes = kept
	if !found {
		return fmt.Errorf("%w: endnote %d", ErrNotFound, id)
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		docxStripNoteIDsFromBlocks(sec.Blocks, false, id)
	}
	return nil
}

// Layout 对内存中的WordDocument执行完整流式分页排版并返回所有页面场景（支持WithFonts/WithWarning）
// 入参: ctx 取消Context, opts 可选阅读器配置项
// 返回: []*PageScene 分页场景切片, error 错误信息
func (d *WordDocument) Layout(ctx context.Context, opts ...ReaderOption) ([]*PageScene, error) {
	if d == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	cfg := applyReaderOptions(opts)
	fonts := newFontCatalogWithOptions(cfg.fontOpts, cfg.warning)
	for _, ef := range d.EmbeddedFonts {
		if len(ef.Data) > 0 && ef.Family != "" {
			_ = fonts.registerEmbedded(ef.Family, ef.Style, ef.Data, ef.GUID)
		}
	}
	scenes, _, _, err := d.layoutWithResult(ctx, fonts, true)
	if err != nil {
		return nil, err
	}
	for _, sc := range scenes {
		materializePageSceneOutlines(sc, false)
	}
	return scenes, nil
}

// layout 对内存中的WordDocument执行内部流式分页排版并输出所有页面场景与大纲树
// 入参: ctx 取消Context, fonts 字体目录
// 返回: []*PageScene 分页场景切片, []OutlineItem 大纲目录树, error 错误信息
func (d *WordDocument) layout(ctx context.Context, fonts *fontCatalog) ([]*PageScene, []OutlineItem, error) {
	scenes, outlines, _, err := d.layoutWithResult(ctx, fonts, true)
	return scenes, outlines, err
}

// layoutWithResult 对WordDocument执行流式分页排版并返回独立书签位置快照（并发只读共享文档时禁原地写回防Data Race）
// 入参: ctx 取消Context, fonts 字体目录, writeBackBookmarks 是否将计算后的书签页码坐标回填至源文档
// 返回: []*PageScene 分页场景切片, []OutlineItem 大纲目录树, []WordBookmark 书签坐标快照, error 错误信息
func (d *WordDocument) layoutWithResult(ctx context.Context, fonts *fontCatalog, writeBackBookmarks bool) ([]*PageScene, []OutlineItem, []WordBookmark, error) {
	if d == nil {
		return nil, nil, nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if fonts == nil {
		fonts = newFontCatalogWithOptions(FontOptions{}, nil)
	}
	work := resolveDocumentForLayout(d)
	if !work.tocAutoResolved && (docxNeedsColdTOC(work) || docxHasIndexOrTOAField(work)) {
		work.tocAutoResolved = true
		preDoc := docxCloneDocument(work)
		preDoc.tocAutoResolved = true
		if _, _, preBMs, perr := preDoc.layoutWithResult(ctx, fonts, false); perr == nil {
			bmPages := make(map[string]int, len(preBMs))
			for _, bm := range preBMs {
				if bm.Name != "" {
					bmPages[bm.Name] = bm.Page + 1
				}
			}
			if docxNeedsColdTOC(work) {
				work.updateTOCWithPages(0, bmPages, false)
			}
			if docxHasIndexOrTOAField(work) {
				work.updateIndexAndTOAWithPages(bmPages)
			}
			work = resolveDocumentForLayout(work)
			work.tocAutoResolved = true
		}
	}
	tabStop := work.DefaultTabStop
	if tabStop <= 0 {
		tabStop = docxDefaultTabStop
	}
	aliases := make(map[string][]string, len(work.Styles))
	for _, st := range work.Styles {
		if st.ID == "" {
			continue
		}
		idKey := strings.ToLower(strings.ReplaceAll(strings.TrimSpace(st.ID), " ", ""))
		keys := []string{idKey}
		if st.Name != "" {
			nameKey := strings.ToLower(strings.ReplaceAll(strings.TrimSpace(st.Name), " ", ""))
			if nameKey != "" && nameKey != idKey {
				keys = append(keys, nameKey)
			}
		}
		aliases[idKey] = keys
	}
	eng := &docxLayoutEngine{
		doc:                work,
		fonts:              fonts,
		tabStop:            tabStop,
		bookmarkLocs:       make(map[string]docxBookmarkLoc),
		styleAliases:       aliases,
		footnoteByID:       make(map[int]*WordNote),
		endnoteByID:        make(map[int]*WordNote),
		usedEndnoteSet:     make(map[int]int),
		bookmarkNoteSeq:    make(map[string]int),
		bookmarkNoteIsFoot: make(map[string]bool),
		bookmarkListLabel:  make(map[string]string),
		bookmarkFullLabel:  make(map[string]string),
		allDynamicTexts:    make(map[*SceneText]docxDynamicTextRec),
	}
	scenes, outlines, err := eng.run(ctx)
	var bmSnap []WordBookmark
	if err == nil && len(work.Bookmarks) > 0 {
		bmSnap = append([]WordBookmark(nil), work.Bookmarks...)
	}
	if writeBackBookmarks && err == nil && len(d.Bookmarks) > 0 && len(work.Bookmarks) == len(d.Bookmarks) {
		for i := range d.Bookmarks {
			d.Bookmarks[i].Page = work.Bookmarks[i].Page
			d.Bookmarks[i].Top = work.Bookmarks[i].Top
		}
	}
	return scenes, outlines, bmSnap, err
}

// Clone 深拷贝当前表格及其全部行、单元格、样式与块树
// 返回: *WordTable 深拷贝表格指针
func (t *WordTable) Clone() *WordTable {
	return docxCloneTable(t)
}

// AppendRow 向表格末尾追加新行（若未提供单元格则自动按列数补齐）并返回该行指针
// 入参: row 待追加的表格行
// 返回: *WordTableRow 新追加的表格行指针
func (t *WordTable) AppendRow(row WordTableRow) *WordTableRow {
	if t == nil {
		return nil
	}
	_ = t.InsertRow(len(t.Rows), row)
	return &t.Rows[len(t.Rows)-1]
}

// InsertRow 在表格指定索引处插入一行并安全维护跨行合并链（越界返回ErrOutOfRange）
// 入参: idx 插入位置行索引, row 待插入的表格行
// 返回: error 错误信息
func (t *WordTable) InsertRow(idx int, row WordTableRow) error {
	if t == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx > len(t.Rows) {
		return fmt.Errorf("%w: row index %d out of range [0,%d]", ErrOutOfRange, idx, len(t.Rows))
	}
	if len(row.Cells) == 0 {
		numCols := len(t.ColWidths)
		if numCols == 0 && len(t.Rows) > 0 {
			for _, c := range t.Rows[0].Cells {
				numCols += max(c.ColSpan, 1)
			}
		}
		for i := 0; i < numCols; i++ {
			row.Cells = append(row.Cells, WordTableCell{ColSpan: 1, RowSpan: 1})
		}
	}
	if idx > 0 && idx < len(t.Rows) {
		vContSpanByCol := make(map[int]int)
		nc := t.Rows[idx].GridBefore
		for _, cell := range t.Rows[idx].Cells {
			sp := max(cell.ColSpan, 1)
			if cell.VMergeContinue {
				vContSpanByCol[nc] = sp
			}
			nc += sp
		}
		if len(vContSpanByCol) > 0 {
			var adjusted []WordTableCell
			col := row.GridBefore
			ci := 0
			for ci < len(row.Cells) {
				if reqSpan, needCont := vContSpanByCol[col]; needCont {
					consumed := 0
					base := row.Cells[ci]
					for ci < len(row.Cells) && consumed < reqSpan {
						consumed += max(row.Cells[ci].ColSpan, 1)
						ci++
					}
					base.ColSpan = max(reqSpan, consumed)
					base.RowSpan = 1
					base.VMergeContinue = true
					base.Blocks = nil
					adjusted = append(adjusted, base)
					col += base.ColSpan
					continue
				}
				cell := row.Cells[ci]
				sp := max(cell.ColSpan, 1)
				cell.ColSpan = sp
				adjusted = append(adjusted, cell)
				col += sp
				ci++
			}
			row.Cells = adjusted
		}
	}
	t.Rows = append(t.Rows, WordTableRow{})
	copy(t.Rows[idx+1:], t.Rows[idx:])
	t.Rows[idx] = row
	docxComputeTableRowSpans(t)
	return nil
}

// DeleteRow 删除表格指定索引的行并自动维护跨行合并起始单元格（越界返回ErrOutOfRange）
// 入参: idx 待删除行索引
// 返回: error 错误信息
func (t *WordTable) DeleteRow(idx int) error {
	if t == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(t.Rows) {
		return fmt.Errorf("%w: row index %d out of range [0,%d)", ErrOutOfRange, idx, len(t.Rows))
	}
	if idx+1 < len(t.Rows) {
		col := t.Rows[idx].GridBefore
		for _, c := range t.Rows[idx].Cells {
			span := max(c.ColSpan, 1)
			if !c.VMergeContinue && c.RowSpan > 1 {
				nextCol := t.Rows[idx+1].GridBefore
				for ni := range t.Rows[idx+1].Cells {
					nc := &t.Rows[idx+1].Cells[ni]
					if nextCol == col && nc.VMergeContinue {
						nc.VMergeContinue = false
						if len(nc.Blocks) == 0 {
							nc.Blocks = c.Blocks
						}
						if nc.Shading == nil {
							nc.Shading = c.Shading
						}
						break
					}
					nextCol += max(nc.ColSpan, 1)
				}
			}
			col += span
		}
	}
	t.Rows = append(t.Rows[:idx], t.Rows[idx+1:]...)
	docxComputeTableRowSpans(t)
	return nil
}

// CloneRow 深拷贝指定索引行并紧随其后插入，返回新插入行指针
// 入参: idx 源行索引
// 返回: *WordTableRow 新插入的表格行指针, error 错误信息
func (t *WordTable) CloneRow(idx int) (*WordTableRow, error) {
	if t == nil {
		return nil, ErrNilArgument
	}
	if idx < 0 || idx >= len(t.Rows) {
		return nil, fmt.Errorf("%w: row index %d out of range [0,%d)", ErrOutOfRange, idx, len(t.Rows))
	}
	cloned := docxCloneTableRow(&t.Rows[idx])
	for ci := range cloned.Cells {
		cloned.Cells[ci].VMergeContinue = false
		cloned.Cells[ci].RowSpan = 1
	}
	if err := t.InsertRow(idx+1, *cloned); err != nil {
		return nil, err
	}
	return &t.Rows[idx+1], nil
}

// UnmergeCells 拆分位于逻辑坐标(row,col)处的合并单元格（支持跨行与跨列合并还原）
// 入参: row 逻辑行索引, col 逻辑列索引
// 返回: error 错误信息
func (t *WordTable) UnmergeCells(row, col int) error {
	if t == nil {
		return ErrNilArgument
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
	originCell := t.Rows[originRow].Cells[ci]
	colSpan := max(originCell.ColSpan, 1)
	rowSpan := max(originCell.RowSpan, 1)
	if colSpan == 1 && rowSpan == 1 && !originCell.VMergeContinue {
		return nil
	}
	splitRowCell := func(rIdx, targetCol int, clearVMerge bool) {
		idx, _, found := locate(rIdx, targetCol)
		if !found {
			return
		}
		cell := t.Rows[rIdx].Cells[idx]
		sp := max(cell.ColSpan, 1)
		if clearVMerge {
			cell.VMergeContinue = false
		}
		cell.RowSpan = 1
		if sp <= 1 {
			t.Rows[rIdx].Cells[idx] = cell
			return
		}
		cell.ColSpan = 1
		eachW := 0.0
		if cell.Width > 0 {
			eachW = cell.Width / float64(sp)
			cell.Width = eachW
		}
		expanded := make([]WordTableCell, 0, sp)
		expanded = append(expanded, cell)
		for k := 1; k < sp; k++ {
			nc := WordTableCell{
				Width:           eachW,
				ColSpan:         1,
				RowSpan:         1,
				VAlign:          cell.VAlign,
				Shading:         cloneColorPtr(cell.Shading),
				Padding:         cell.Padding,
				HasPadding:      cell.HasPadding,
				ExplicitBorders: cell.ExplicitBorders,
				BorderStyles:    cell.BorderStyles,
				TextDirection:   cell.TextDirection,
			}
			for b := 0; b < 4; b++ {
				nc.Borders[b] = cloneSceneStrokePtr(cell.Borders[b])
			}
			expanded = append(expanded, nc)
		}
		rowCells := t.Rows[rIdx].Cells
		newCells := make([]WordTableCell, 0, len(rowCells)+sp-1)
		newCells = append(newCells, rowCells[:idx]...)
		newCells = append(newCells, expanded...)
		newCells = append(newCells, rowCells[idx+1:]...)
		t.Rows[rIdx].Cells = newCells
	}
	endRow := min(originRow+rowSpan, len(t.Rows))
	for rIdx := originRow; rIdx < endRow; rIdx++ {
		splitRowCell(rIdx, startCol, true)
	}
	docxComputeTableRowSpans(t)
	return nil
}

// SetCellText 设置表格逻辑坐标(row,col)单元格的文本内容并保留首段首Run格式
// 入参: row 逻辑行索引, col 逻辑列索引, text 目标文本内容
// 返回: error 错误信息
func (t *WordTable) SetCellText(row, col int, text string) error {
	if t == nil {
		return ErrNilArgument
	}
	cell := t.Cell(row, col)
	if cell == nil {
		return fmt.Errorf("%w: cell (%d,%d)", ErrOutOfRange, row, col)
	}
	var para *WordParagraph
	for i := range cell.Blocks {
		if cell.Blocks[i].Paragraph != nil {
			para = cell.Blocks[i].Paragraph
			break
		}
	}
	if para == nil {
		para = &WordParagraph{}
	}
	var baseRun WordRun
	if len(para.Runs) > 0 {
		baseRun = para.Runs[0]
		baseRun.Image = nil
		baseRun.Shape = nil
		baseRun.Math = nil
		baseRun.SDT = nil
		baseRun.FieldInstr = ""
	}
	baseRun.Text = text
	para.Runs = []WordRun{baseRun}
	cell.Blocks = []WordBlock{{Kind: "paragraph", Paragraph: para}}
	return nil
}

// InsertCol 在表格指定网格列位置插入新列并同步更新列宽与各行单元格（越界返回ErrOutOfRange）
// 入参: idx 插入位置列索引, widthPt 新列宽度（单位pt）
// 返回: error 错误信息
func (t *WordTable) InsertCol(idx int, widthPt float64) error {
	if t == nil {
		return ErrNilArgument
	}
	numCols := len(t.ColWidths)
	for _, row := range t.Rows {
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
	if len(t.ColWidths) < numCols {
		for len(t.ColWidths) < numCols {
			t.ColWidths = append(t.ColWidths, widthPt)
		}
	}
	t.ColWidths = append(t.ColWidths, 0)
	copy(t.ColWidths[idx+1:], t.ColWidths[idx:])
	t.ColWidths[idx] = widthPt
	for ri := range t.Rows {
		row := &t.Rows[ri]
		if idx < row.GridBefore {
			row.GridBefore++
			continue
		}
		col := row.GridBefore
		inserted := false
		for ci := range row.Cells {
			span := max(row.Cells[ci].ColSpan, 1)
			if col == idx {
				nc := WordTableCell{Width: widthPt, ColSpan: 1, RowSpan: 1}
				row.Cells = append(row.Cells, WordTableCell{})
				copy(row.Cells[ci+1:], row.Cells[ci:])
				row.Cells[ci] = nc
				inserted = true
				break
			}
			if col < idx && idx < col+span {
				row.Cells[ci].ColSpan = span + 1
				if row.Cells[ci].Width > 0 {
					row.Cells[ci].Width += widthPt
				}
				inserted = true
				break
			}
			col += span
		}
		if !inserted {
			if idx > col && row.GridAfter > 0 {
				row.GridAfter++
			} else {
				row.Cells = append(row.Cells, WordTableCell{Width: widthPt, ColSpan: 1, RowSpan: 1})
			}
		}
	}
	docxComputeTableRowSpans(t)
	return nil
}

// DeleteCol 删除表格指定网格列并安全收缩列宽、gridBefore与合并单元格（越界返回ErrOutOfRange）
// 入参: idx 待删除列索引
// 返回: error 错误信息
func (t *WordTable) DeleteCol(idx int) error {
	if t == nil {
		return ErrNilArgument
	}
	numCols := len(t.ColWidths)
	for _, row := range t.Rows {
		c := row.GridBefore + row.GridAfter
		for _, cell := range row.Cells {
			c += max(cell.ColSpan, 1)
		}
		if c > numCols {
			numCols = c
		}
	}
	if idx < 0 || idx >= numCols {
		return fmt.Errorf("%w: col index %d out of range [0,%d)", ErrOutOfRange, idx, numCols)
	}
	if idx < len(t.ColWidths) {
		t.ColWidths = append(t.ColWidths[:idx], t.ColWidths[idx+1:]...)
	}
	for ri := range t.Rows {
		row := &t.Rows[ri]
		if idx < row.GridBefore {
			row.GridBefore--
			continue
		}
		col := row.GridBefore
		deleted := false
		for ci := range row.Cells {
			span := max(row.Cells[ci].ColSpan, 1)
			if idx >= col && idx < col+span {
				if span > 1 {
					row.Cells[ci].ColSpan = span - 1
					row.Cells[ci].Width = 0
				} else {
					row.Cells = append(row.Cells[:ci], row.Cells[ci+1:]...)
				}
				deleted = true
				break
			}
			col += span
		}
		if !deleted && row.GridAfter > 0 {
			row.GridAfter--
		}
	}
	docxComputeTableRowSpans(t)
	return nil
}

// MergeCells 合并表格中[r0..r1,c0..c1]矩形区域单元格（自动拆解边界交叉的已有合并格并保留主格与被合并格块内容）
// 入参: r0 起始行索引, c0 起始列索引, r1 结束行索引, c1 结束列索引
// 返回: error 错误信息
func (t *WordTable) MergeCells(r0, c0, r1, c1 int) error {
	if t == nil {
		return ErrNilArgument
	}
	if r0 > r1 {
		r0, r1 = r1, r0
	}
	if c0 > c1 {
		c0, c1 = c1, c0
	}
	if len(t.Rows) == 0 || r0 < 0 || r1 >= len(t.Rows) || c0 < 0 {
		return fmt.Errorf("%w: merge range (%d,%d)-(%d,%d)", ErrOutOfRange, r0, c0, r1, c1)
	}
	for r := r0; r <= r1; r++ {
		rowStart := t.Rows[r].GridBefore
		rowEnd := rowStart
		for _, cell := range t.Rows[r].Cells {
			rowEnd += max(cell.ColSpan, 1)
		}
		if c0 < rowStart || c1 >= rowEnd {
			return fmt.Errorf("%w: merge col range [%d,%d] out of [%d,%d)", ErrOutOfRange, c0, c1, rowStart, rowEnd)
		}
	}
	if r0 == r1 && c0 == c1 {
		return nil
	}
	docxComputeTableRowSpans(t)
	for {
		unmerged := false
		for r := r0; r <= r1 && !unmerged; r++ {
			col := t.Rows[r].GridBefore
			for ci := range t.Rows[r].Cells {
				cell := t.Rows[r].Cells[ci]
				sp := max(cell.ColSpan, 1)
				cEnd := col + sp - 1
				if cEnd >= c0 && col <= c1 {
					crossesH := col < c0 || cEnd > c1
					crossesV := false
					if cell.VMergeContinue && r == r0 {
						crossesV = true
					}
					if !cell.VMergeContinue && cell.RowSpan > 1 && r+cell.RowSpan-1 > r1 {
						crossesV = true
					}
					if crossesH || crossesV {
						_ = t.UnmergeCells(r, col)
						unmerged = true
						break
					}
				}
				col += sp
			}
		}
		if !unmerged {
			break
		}
	}
	var mergedBlocks []WordBlock
	spanCols := c1 - c0 + 1
	for r := r0; r <= r1; r++ {
		row := &t.Rows[r]
		col := row.GridBefore
		startIdx := -1
		endIdx := -1
		for ci := range row.Cells {
			sp := max(row.Cells[ci].ColSpan, 1)
			cellEnd := col + sp - 1
			if cellEnd >= c0 && col <= c1 {
				if startIdx < 0 {
					startIdx = ci
				}
				endIdx = ci
				if !(r == r0 && ci == startIdx) {
					for _, blk := range row.Cells[ci].Blocks {
						if blk.Paragraph != nil && docxParagraphPlainText(blk.Paragraph) == "" && len(blk.Paragraph.Runs) == 0 {
							continue
						}
						mergedBlocks = append(mergedBlocks, blk)
					}
				}
			}
			col += sp
		}
		if startIdx < 0 || endIdx < startIdx {
			continue
		}
		if r == r0 {
			row.Cells[startIdx].ColSpan = spanCols
			row.Cells[startIdx].RowSpan = r1 - r0 + 1
			row.Cells[startIdx].VMergeContinue = false
			row.Cells[startIdx].Width = 0
		} else {
			row.Cells[startIdx].ColSpan = spanCols
			row.Cells[startIdx].RowSpan = 1
			row.Cells[startIdx].VMergeContinue = true
			row.Cells[startIdx].Blocks = nil
			row.Cells[startIdx].Width = 0
		}
		if endIdx > startIdx {
			row.Cells = append(row.Cells[:startIdx+1], row.Cells[endIdx+1:]...)
		}
	}
	if len(mergedBlocks) > 0 {
		if anchor := t.Cell(r0, c0); anchor != nil {
			anchor.Blocks = append(anchor.Blocks, mergedBlocks...)
		}
	}
	docxComputeTableRowSpans(t)
	return nil
}

// Cell 按逻辑网格行列(r,c)返回表格单元格指针（命中纵向续接合并格时自动定位主格，越界返回nil）
// 入参: r 逻辑行索引, c 逻辑列索引
// 返回: *WordTableCell 单元格指针
func (t *WordTable) Cell(r, c int) *WordTableCell {
	if t == nil || r < 0 || r >= len(t.Rows) || c < 0 {
		return nil
	}
	findAt := func(rowIdx, colIdx int) *WordTableCell {
		row := &t.Rows[rowIdx]
		col := row.GridBefore
		for ci := range row.Cells {
			span := max(row.Cells[ci].ColSpan, 1)
			if colIdx >= col && colIdx < col+span {
				return &row.Cells[ci]
			}
			col += span
		}
		return nil
	}
	cell := findAt(r, c)
	if cell == nil || !cell.VMergeContinue {
		return cell
	}
	for rr := r - 1; rr >= 0; rr-- {
		if up := findAt(rr, c); up != nil && !up.VMergeContinue {
			return up
		}
	}
	return cell
}

// ensureParsed 延迟解析DOCX容器并缓存结构化模型与嵌入字体清单
// 返回: *WordDocument 文档模型指针, error 错误信息
func (p *docxProvider) ensureParsed() (*WordDocument, error) {
	p.mu.Lock()
	defer p.mu.Unlock()
	if p.closed {
		return nil, os.ErrClosed
	}
	if p.parsed {
		return p.doc, nil
	}
	parser := &docxParser{
		pkg:             p.pkg,
		strict:          p.strict,
		theme:           builtinDefaultTheme,
		docVars:         make(map[string]string),
		styles:          make(map[string]*docxStyle),
		abstractNums:    make(map[int]*docxAbstractNum),
		nums:            make(map[int]*docxNumDef),
		picBullets:      make(map[int]*WordImage),
		numState:        docxNumState{counters: make(map[int][9]int), started: make(map[int][9]bool)},
		defaultTabStop:  docxDefaultTabStop,
		hfCache:         make(map[string]*WordHeaderFooter),
		styleChainCache: make(map[string][]*docxStyle),
		seqCounters:     make(map[string]int),
		activeBookmarks: make(map[string]string),
		boundBookmarks:  make(map[string]bool),
		bookmarkTexts:   make(map[string]*strings.Builder),
		styleNumMap:     make(map[string][2]int),
	}
	doc, err := parser.parse()
	if err != nil {
		return nil, err
	}
	p.doc = doc
	p.embeddedFonts = parser.embeddedFonts
	p.parsed = true
	return p.doc, nil
}

// ensureFontsRegistered 将DOCX内嵌ODTTF与EOT字体一次性去混淆并注册到指定fontCatalog，并发调用经singleFlight屏障等待全部注册完成
// 入参: fonts 目标字体目录
func (p *docxProvider) ensureFontsRegistered(fonts *fontCatalog) {
	if fonts == nil {
		return
	}
	for {
		p.mu.Lock()
		if p.registeredFonts[fonts] {
			p.mu.Unlock()
			return
		}
		if done, waiting := p.fontRegFlights[fonts]; waiting {
			p.mu.Unlock()
			<-done
			continue
		}
		if p.fontRegFlights == nil {
			p.fontRegFlights = make(map[*fontCatalog]chan struct{}, 2)
		}
		done := make(chan struct{})
		p.fontRegFlights[fonts] = done
		emb := p.embeddedFonts
		p.mu.Unlock()
		completed := false
		func() {
			defer func() {
				p.mu.Lock()
				if completed && !p.closed {
					if p.registeredFonts == nil {
						p.registeredFonts = make(map[*fontCatalog]bool, 2)
					}
					p.registeredFonts[fonts] = true
				}
				delete(p.fontRegFlights, fonts)
				close(done)
				p.mu.Unlock()
			}()
			for _, ef := range emb {
				_ = fonts.registerEmbedded(ef.family, ef.style, ef.data, ef.guid)
			}
			completed = true
		}()
		return
	}
}

// ensureLayout 按需惰性执行流式分页并按fontCatalog缓存所有页面场景与大纲树
// 入参: ctx 取消Context, fonts 字体目录
// 返回: []*PageScene 分页场景切片, []OutlineItem 大纲目录树, error 错误信息
func (p *docxProvider) ensureLayout(ctx context.Context, fonts *fontCatalog) ([]*PageScene, []OutlineItem, error) {
	doc, err := p.ensureParsed()
	if err != nil {
		return nil, nil, err
	}
	if fonts == nil {
		fonts = p.defaultFonts
	}
	p.ensureFontsRegistered(fonts)
	for {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return nil, nil, err
			}
		}
		p.mu.Lock()
		if p.pages != nil && p.cachedFonts == fonts {
			pages, outlines := p.pages, p.outlinesCache
			p.mu.Unlock()
			return pages, outlines, nil
		}
		if call, waiting := p.layoutFlights[fonts]; waiting {
			p.mu.Unlock()
			if ctx != nil {
				select {
				case <-call.done:
				case <-ctx.Done():
					return nil, nil, ctx.Err()
				}
			} else {
				<-call.done
			}
			if call.err == nil && call.pages != nil {
				return call.pages, call.outlines, nil
			}
			if call.err != nil && !errors.Is(call.err, context.Canceled) && !errors.Is(call.err, context.DeadlineExceeded) {
				return nil, nil, call.err
			}
			continue
		}
		if p.layoutFlights == nil {
			p.layoutFlights = make(map[*fontCatalog]*docxLayoutFlight, 2)
		}
		call := &docxLayoutFlight{done: make(chan struct{})}
		p.layoutFlights[fonts] = call
		p.mu.Unlock()
		var pages []*PageScene
		var outlines []OutlineItem
		var bookmarks []WordBookmark
		var lerr error
		completed := false
		func() {
			defer func() {
				p.mu.Lock()
				if completed && lerr == nil {
					if !p.closed {
						p.cachedFonts = fonts
						p.pages = pages
						p.outlinesCache = outlines
						p.bookmarksCache = bookmarks
					}
					call.pages = pages
					call.outlines = outlines
					call.bookmarks = bookmarks
				} else if completed {
					call.err = lerr
				} else {
					call.err = errRenderCacheFlightPanicked
				}
				delete(p.layoutFlights, fonts)
				close(call.done)
				p.mu.Unlock()
			}()
			pages, outlines, bookmarks, lerr = doc.layoutWithResult(ctx, fonts, false)
			completed = true
		}()
		if lerr != nil {
			return nil, nil, lerr
		}
		return pages, outlines, nil
	}
}

// pageCount 返回DOCX流式分页后的逻辑总页数
// 入参: ctx 取消Context, fonts 字体目录
// 返回: int 逻辑总页数, error 错误信息
func (p *docxProvider) pageCount(ctx context.Context, fonts *fontCatalog) (int, error) {
	if fonts == nil {
		fonts = p.defaultFonts
	}
	pages, _, err := p.ensureLayout(ctx, fonts)
	if err != nil {
		return 0, err
	}
	return len(pages), nil
}

// pageSize 返回指定0基页码的逻辑页面宽高（单位pt）
// 入参: ctx 取消Context, index 页码索引（0起始）, fonts 字体目录
// 返回: float64 页面宽度, float64 页面高度, error 错误信息
func (p *docxProvider) pageSize(ctx context.Context, index int, fonts *fontCatalog) (float64, float64, error) {
	if fonts == nil {
		fonts = p.defaultFonts
	}
	pages, _, err := p.ensureLayout(ctx, fonts)
	if err != nil {
		return 0, 0, err
	}
	if index < 0 || index >= len(pages) {
		return 0, 0, fmt.Errorf("%w: page index %d out of range [0,%d)", ErrOutOfRange, index, len(pages))
	}
	return pages[index].Width, pages[index].Height, nil
}

// pageScene 返回指定0基页码的完整矢量语义场景
// 入参: ctx 取消Context, index 页码索引（0起始）, fonts 字体目录
// 返回: *PageScene 页面场景指针, error 错误信息
func (p *docxProvider) pageScene(ctx context.Context, index int, fonts *fontCatalog) (*PageScene, error) {
	pages, _, err := p.ensureLayout(ctx, fonts)
	if err != nil {
		return nil, err
	}
	if index < 0 || index >= len(pages) {
		return nil, fmt.Errorf("%w: page index %d out of range [0,%d)", ErrOutOfRange, index, len(pages))
	}
	return pages[index], nil
}

// extractText 提取DOCX文档全部正文、表格、公式、脚注与尾注纯文本内容
// 入参: ctx 取消Context
// 返回: string 文档纯文本, error 错误信息
func (p *docxProvider) extractText(ctx context.Context) (string, error) {
	if err := ctx.Err(); err != nil {
		return "", err
	}
	doc, err := p.ensureParsed()
	if err != nil {
		return "", err
	}
	var sb strings.Builder
	for _, sec := range doc.Sections {
		if sec == nil {
			continue
		}
		t := docxBlocksPlainTextWithMode(sec.Blocks, doc.RevisionMode)
		if t == "" {
			continue
		}
		if sb.Len() > 0 {
			sb.WriteByte('\n')
		}
		sb.WriteString(t)
	}
	return sb.String(), nil
}

// extractTables 提取DOCX文档正文全部结构化表格（展开网格列跨度、跳过纵向续格、递归提取嵌套子表与altChunk表并限深防栈溢出）
// 入参: ctx 取消Context
// 返回: []ExtractedTable 提取的结构化表格列表, error 提取或取消错误
func (p *docxProvider) extractTables(ctx context.Context) ([]ExtractedTable, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	doc, err := p.ensureParsed()
	if err != nil {
		return nil, err
	}
	const maxExtractDepth = 64
	var out []ExtractedTable
	tblSeq := 0
	var walkBlocks func(secIdx int, blocks []WordBlock, depth int) error
	walkBlocks = func(secIdx int, blocks []WordBlock, depth int) error {
		if depth > maxExtractDepth {
			return nil
		}
		for i := range blocks {
			if err := ctx.Err(); err != nil {
				return err
			}
			blk := &blocks[i]
			switch blk.Kind {
			case "table":
				if blk.Table == nil {
					continue
				}
				tbl := blk.Table
				tblSeq++
				numCols := min(len(tbl.ColWidths), docxMaxTableGridCols)
				for ri := range tbl.Rows {
					row := &tbl.Rows[ri]
					if !docxRevisionVisible(row.Revision, doc.RevisionMode) {
						continue
					}
					c := docxClampGridCount(row.GridBefore, docxMaxTableGridCols)
					for ci := range row.Cells {
						c += max(docxClampGridCount(row.Cells[ci].ColSpan, docxMaxTableGridCols), 1)
						if c >= docxMaxTableGridCols {
							c = docxMaxTableGridCols
							break
						}
					}
					c += docxClampGridCount(row.GridAfter, docxMaxTableGridCols)
					if c > docxMaxTableGridCols {
						c = docxMaxTableGridCols
					}
					if c > numCols {
						numCols = c
					}
				}
				var headers []string
				var rows [][]string
				var nestedBlocks []WordBlock
				for ri := range tbl.Rows {
					row := &tbl.Rows[ri]
					if !docxRevisionVisible(row.Revision, doc.RevisionMode) {
						continue
					}
					rowCells := make([]string, numCols)
					col := docxClampGridCount(row.GridBefore, docxMaxTableGridCols)
					for ci := range row.Cells {
						cell := &row.Cells[ci]
						span := max(docxClampGridCount(cell.ColSpan, docxMaxTableGridCols), 1)
						if !cell.VMergeContinue {
							if col < numCols {
								rowCells[col] = docxBlocksPlainTextWithMode(cell.Blocks, doc.RevisionMode)
							}
							if len(cell.Blocks) > 0 {
								nestedBlocks = append(nestedBlocks, cell.Blocks...)
							}
						}
						col += span
						if col >= docxMaxTableGridCols {
							break
						}
					}
					if len(headers) == 0 && len(rows) == 0 && row.IsHeader {
						headers = rowCells
					} else {
						rows = append(rows, rowCells)
					}
				}
				out = append(out, ExtractedTable{
					Location:    fmt.Sprintf("section:%d/table:%d", secIdx+1, tblSeq),
					SheetOrPage: fmt.Sprintf("Section %d", secIdx+1),
					Headers:     headers,
					Rows:        rows,
				})
				if len(nestedBlocks) > 0 {
					if err := walkBlocks(secIdx, nestedBlocks, depth+1); err != nil {
						return err
					}
				}
			case "sdt":
				if blk.SDT != nil {
					if err := walkBlocks(secIdx, blk.SDT.Blocks, depth+1); err != nil {
						return err
					}
				}
			case "altChunk":
				if blk.AltChunk != nil && len(blk.AltChunk.Data) > 0 {
					expanded := docxExpandAltChunkData(blk.AltChunk.Data, blk.AltChunk.ContentType, blk.AltChunk.PartPath)
					if len(expanded) > 0 {
						if err := walkBlocks(secIdx, expanded, depth+1); err != nil {
							return err
						}
					}
				}
			}
		}
		return nil
	}
	for si, sec := range doc.Sections {
		if sec == nil {
			continue
		}
		if err := walkBlocks(si, sec.Blocks, 0); err != nil {
			return nil, err
		}
	}
	return out, nil
}

// outlines 返回根据outlineLvl或Heading样式构建的多级大纲目录树
// 入参: ctx 取消Context
// 返回: []OutlineItem 大纲目录树, error 错误信息
func (p *docxProvider) outlines(ctx context.Context) ([]OutlineItem, error) {
	_, outlines, err := p.ensureLayout(ctx, p.defaultFonts)
	if err != nil {
		return nil, err
	}
	return outlines, nil
}

// close 释放DOCX提供者缓存资源
// 返回: error 错误信息
func (p *docxProvider) close() error {
	p.mu.Lock()
	p.closed = true
	p.cachedFonts = nil
	p.pages = nil
	p.outlinesCache = nil
	p.bookmarksCache = nil
	p.mu.Unlock()
	return nil
}

// recordStrictErr 在严格解析模式下记录首个缺失部件或结构错误
// 入参: err 错误对象
func (p *docxParser) recordStrictErr(err error) {
	if p.strict && p.strictErr == nil && err != nil {
		p.strictErr = err
	}
}

// parse 执行DOCX包所有辅助部件与主文档的完整解析
// 返回: *WordDocument 解析后的文档模型指针, error 错误信息
func (p *docxParser) parse() (*WordDocument, error) {
	p.mainPart = "word/document.xml"
	if rel, ok := p.pkg.firstRelByType("", relTypeOfficeDocument); ok {
		if target := p.pkg.resolveTarget("", rel.Target); target != "" {
			p.mainPart = target
		}
	} else if p.strict && !p.pkg.hasPart(p.mainPart) {
		return nil, fmt.Errorf("strict missing officeDocument relationship and main part %q", p.mainPart)
	}
	p.props = p.pkg.properties()
	p.loadExtendedDocProps()
	p.loadTheme()
	p.loadSettings()
	p.loadFontTable()
	p.loadStyles()
	p.loadNumbering()
	docData, err := p.pkg.readPart(p.mainPart)
	if err != nil {
		return nil, fmt.Errorf("missing main word document part %q: %w", p.mainPart, err)
	}
	if p.strict {
		hasBody := false
		chk := newXMLScanner(docData)
		for chk.next() {
			if (chk.kind == xmlStart || chk.kind == xmlSelfClose) && chk.isLocal("body") {
				hasBody = true
				break
			}
		}
		if !hasBody {
			return nil, fmt.Errorf("strict missing body element in %q", p.mainPart)
		}
	}
	var pubTheme *Theme
	if len(p.themeRawXML) > 0 {
		if parsed, terr := ParseThemeXML(p.themeRawXML); terr == nil {
			pubTheme = parsed
		} else {
			pubTheme = publicThemeFromData(p.theme)
		}
	}
	doc := &WordDocument{
		Properties:              p.props,
		Theme:                   pubTheme,
		MailMerge:               p.mailMerge,
		MathProperties:          p.mathProps,
		LatentStyles:            p.latentStyles,
		DefaultTabStop:          p.defaultTabStop,
		MirrorMargins:           p.mirrorMargins,
		DisplayBackgroundShape:  docxCloneBoolPtr(p.displayBgShape),
		Protection:              p.protection,
		TrackRevisions:          p.trackRevisions,
		UpdateFieldsOnOpen:      p.updateFields,
		EditTime:                p.editTime,
		LastPrinted:             p.lastPrinted,
		ThemeFontLang:           p.themeFontLangVal,
		ThemeFontLangEastAsia:   p.themeFontLangEA,
		ThemeFontLangBidi:       p.themeFontLangBidi,
		AutoHyphenation:         p.autoHyphenation,
		HyphenationZone:         p.hyphenationZone,
		ConsecutiveHyphenLimit:  p.consecutiveHyphenLimit,
		DoNotHyphenateCaps:      p.doNotHyphenateCaps,
		CharacterSpacingControl: p.characterSpacingControl,
		NoLineBreaksBefore:      p.noLineBreaksBefore,
		NoLineBreaksAfter:       p.noLineBreaksAfter,
		compatibilityMode:       p.compatibilityMode,
		FootnoteProperties:      p.footnoteProps,
		EndnoteProperties:       p.endnoteProps,
		dontUseHTMLAutoSpacing:  p.dontUseHTMLAutoSpacing,
		doNotExpandShiftReturn:  p.doNotExpandShiftReturn,
		origNumberingXML:        bytes.Clone(p.numberingRawXML),
		srcPkg:                  p.pkg,
		srcMainPart:             p.mainPart,
	}
	if len(p.docVars) > 0 {
		doc.DocVars = make(map[string]string, len(p.docVars))
		for k, v := range p.docVars {
			doc.DocVars[k] = v
		}
	}
	doc.Sections = p.parseBody(docData, p.mainPart)
	if len(doc.Sections) == 0 {
		def := docxDefaultSection()
		doc.Sections = []*WordSection{&def}
	}
	if p.pageBgFill != nil {
		doc.PageBackground = p.pageBgFill
	} else if p.pageBg != nil {
		bg := SolidScenePaint(*p.pageBg)
		doc.PageBackground = &bg
	}
	doc.Footnotes = p.loadFootnotes()
	doc.Endnotes = p.loadEndnotes()
	doc.FootnoteSeparator = p.footnoteSep
	doc.FootnoteContSeparator = p.footnoteContSep
	doc.FootnoteContNotice = p.footnoteContNotice
	doc.EndnoteSeparator = p.endnoteSep
	doc.EndnoteContSeparator = p.endnoteContSep
	doc.EndnoteContNotice = p.endnoteContNotice
	doc.Comments = p.loadComments()
	doc.Bookmarks = p.bookmarks
	if len(p.bookmarkTexts) > 0 {
		doc.bookmarkTexts = make(map[string]string, len(p.bookmarkTexts))
		for k, sb := range p.bookmarkTexts {
			if sb != nil {
				doc.bookmarkTexts[k] = sb.String()
			}
		}
	}
	docxEvalDocumentFormulas(doc, doc.bookmarkTexts)
	doc.Lists = p.exportListDefs()
	doc.Styles = p.exportStyleDefs()
	doc.DocDefaults = p.exportDocDefaults()
	doc.SDTs = p.sdts
	if cxParts, cerr := p.pkg.customXMLParts(); cerr == nil && len(cxParts) > 0 {
		doc.CustomXML = cxParts
		docxSyncSDTsFromCustomXML(doc.SDTs, doc.CustomXML)
	}
	glossaryPart := "word/glossary/document.xml"
	if rel, ok := p.pkg.firstRelByType(p.mainPart, docxRelTypeGlossary); ok {
		if target := p.pkg.resolveTarget(p.mainPart, rel.Target); target != "" {
			glossaryPart = target
		}
	}
	if gData, gerr := p.pkg.readPart(glossaryPart); gerr == nil && len(gData) > 0 {
		doc.GlossaryXML = bytes.Clone(gData)
	}
	webPart := "word/webSettings.xml"
	if rel, ok := p.pkg.firstRelByType(p.mainPart, docxRelTypeWebSettings); ok {
		if target := p.pkg.resolveTarget(p.mainPart, rel.Target); target != "" {
			webPart = target
		}
	}
	if wData, werr := p.pkg.readPart(webPart); werr == nil && len(wData) > 0 {
		doc.WebSettingsXML = bytes.Clone(wData)
	}
	if len(p.embeddedFonts) > 0 {
		doc.EmbeddedFonts = make([]WordEmbeddedFont, len(p.embeddedFonts))
		for i, ef := range p.embeddedFonts {
			doc.EmbeddedFonts[i] = WordEmbeddedFont{
				Family: ef.family,
				Style:  ef.style,
				Data:   bytes.Clone(ef.data),
				GUID:   ef.guid,
			}
		}
	}
	doc.origStylesHash = docxHashStylesSnapshot(doc.Styles, doc.LatentStyles)
	doc.origDocDefaultsHash = docxHashDocDefaultsSnapshot(doc.DocDefaults)
	doc.origListsHash = docxHashListsSnapshot(doc.Lists)
	doc.origThemeHash = docxHashThemeSnapshot(doc.Theme)
	doc.hasOrigSnapshot = true
	if p.strict && p.strictErr != nil {
		return nil, p.strictErr
	}
	return doc, nil
}

// exportNumLevel 将docxNumLvl转换为完整公开WordListLevel模型（含图片符号、重启级、pStyle、完整字符样式与制表位）
// 入参: lvl 内部列表级别定义指针, start 生效起始序号
// 返回: WordListLevel 公开列表级别定义
func (p *docxParser) exportNumLevel(lvl *docxNumLvl, start int) WordListLevel {
	fam := lvl.rPr.fontEA
	if fam == "" {
		fam = lvl.rPr.fontAscii
	}
	if fam == "" {
		fam = lvl.rPr.fontHAnsi
	}
	wl := WordListLevel{
		Level:      lvl.ilvl,
		Start:      start,
		Format:     lvl.numFmt,
		Text:       lvl.lvlText,
		Suffix:     lvl.suff,
		IndentLeft: lvl.pPr.indentLeft,
		FirstLine:  lvl.pPr.firstLine,
		FontFamily: fam,
		IsLegal:    lvl.isLgl,
		Align:      lvl.lvlJc,
		PStyle:     lvl.pStyle,
	}
	if lvl.hasRestart {
		v := lvl.lvlRestart
		wl.RestartLevel = &v
	}
	if lvl.hasPic {
		wl.PicBulletID = lvl.picBulletID
		if pb, ok := p.picBullets[lvl.picBulletID]; ok && pb != nil {
			wl.PicBullet = docxCloneImage(pb)
		}
	}
	if p.hasStyleRPr(lvl.rPr) {
		wl.Run = p.exportStyleRPr(lvl.rPr)
	}
	if len(lvl.pPr.tabs) > 0 {
		wl.TabStops = append([]WordTabStop(nil), lvl.pPr.tabs...)
	}
	return wl
}

// exportListDefs 将numbering.xml解析出的全部有效列表定义（含共享abstractNumId、样式链接与lvlOverride）回填导出为WordListDef切片
// 返回: []WordListDef 列表定义切片
func (p *docxParser) exportListDefs() []WordListDef {
	if len(p.nums) == 0 {
		return nil
	}
	ids := make([]int, 0, len(p.nums))
	for nid := range p.nums {
		ids = append(ids, nid)
	}
	sort.Ints(ids)
	out := make([]WordListDef, 0, len(ids))
	for _, nid := range ids {
		nd := p.nums[nid]
		if nd == nil {
			continue
		}
		rawAN := p.abstractNums[nd.abstractNumID]
		resAN := p.resolveAbstractNum(nd.abstractNumID)
		var levels []WordListLevel
		for ilvl := 0; ilvl < 9; ilvl++ {
			var base *docxNumLvl
			if resAN != nil {
				base = resAN.lvls[ilvl]
			}
			if base == nil {
				lvl, start := p.resolveNumLevel(nid, ilvl)
				if lvl != nil {
					levels = append(levels, p.exportNumLevel(lvl, start))
				}
				continue
			}
			st := 1
			if base.hasStart {
				st = base.start
			}
			levels = append(levels, p.exportNumLevel(base, st))
		}
		var overrides []WordListLevelOverride
		if len(nd.overrides) > 0 {
			ovKeys := make([]int, 0, len(nd.overrides))
			for k := range nd.overrides {
				ovKeys = append(ovKeys, k)
			}
			sort.Ints(ovKeys)
			for _, k := range ovKeys {
				ov := nd.overrides[k]
				if ov == nil {
					continue
				}
				wov := WordListLevelOverride{Level: ov.ilvl}
				if ov.hasStartOverride {
					v := ov.startOverride
					wov.StartOverride = &v
				}
				if ov.lvl != nil {
					st := 1
					if ov.lvl.hasStart {
						st = ov.lvl.start
					}
					lv := p.exportNumLevel(ov.lvl, st)
					wov.LevelDef = &lv
				}
				overrides = append(overrides, wov)
			}
		}
		numStyleLink := ""
		styleLink := ""
		multi := len(levels) > 1
		if rawAN != nil {
			numStyleLink = rawAN.numStyleLink
			styleLink = rawAN.styleLink
			if strings.EqualFold(rawAN.multiLevel, "singleLevel") {
				multi = false
			} else if strings.EqualFold(rawAN.multiLevel, "multilevel") || strings.EqualFold(rawAN.multiLevel, "hybridMultilevel") {
				multi = true
			}
		}
		if len(levels) > 0 || numStyleLink != "" || styleLink != "" {
			out = append(out, WordListDef{
				ID:            nid,
				AbstractID:    nd.abstractNumID,
				HasAbstractID: true,
				MultiLevel:    multi,
				NumStyleLink:  numStyleLink,
				StyleLink:     styleLink,
				Levels:        levels,
				Overrides:     overrides,
			})
		}
	}
	return out
}

// hasStylePPr 判断段落属性结构体是否包含任意显式属性
// 入参: pp 段落样式属性
// 返回: bool 是否包含任意显式属性
func (p *docxParser) hasStylePPr(pp docxPPr) bool {
	if pp.hasAlign || pp.hasTextAlign || pp.hasSpaceBefore || pp.hasSpaceBeforeLines || pp.hasBeforeAutoSpacing || pp.hasSpaceAfter || pp.hasSpaceAfterLines || pp.hasAfterAutoSpacing || pp.hasLine || pp.hasIndentLeft || pp.hasIndentLeftChars || pp.hasIndentStart || pp.hasIndentStartChars || pp.hasIndentRight || pp.hasIndentRightChars || pp.hasIndentEnd || pp.hasIndentEndChars || pp.hasFirstLine || pp.hasFirstLineChars || pp.hasHangingChars || pp.hasMirrorIndents || pp.hasAdjustRightIndent || pp.hasCollapsed || pp.hasOutlineLvl || pp.hasKeepNext || pp.hasKeepLines || pp.hasPageBreakBefore || pp.hasSuppressLineNums || pp.hasSuppressAutoHyph || pp.hasTextBoxTightWrap || pp.hasContextualSpacing || pp.hasWidowControl || pp.hasSnapToGrid || pp.hasBidi || pp.hasKinsoku || pp.hasWordWrap || pp.hasAutoSpaceDE || pp.hasAutoSpaceDN || pp.hasOverflowPunct || pp.hasTopLinePunct || pp.hasShading || pp.hasNum || len(pp.tabs) > 0 || pp.dropCap != nil || pp.frame != nil || pp.borderBetween.set {
		return true
	}
	for i := 0; i < 4; i++ {
		if pp.borders[i].set {
			return true
		}
	}
	return false
}

// hasStyleRPr 判断字符属性结构体是否包含任意显式属性或主题字体槽
// 入参: rp 字符样式属性
// 返回: bool 是否包含任意显式属性
func (p *docxParser) hasStyleRPr(rp docxRPr) bool {
	return rp.hasSize || rp.hasBold || rp.hasItalic || rp.hasUnderline || rp.hasUnderColor || rp.hasStrike || rp.hasDoubleStrike || rp.hasEm || rp.hasColor || rp.hasFontAscii || rp.hasFontHAnsi || rp.hasFontEA || rp.hasFontCS || rp.hasAsciiTheme || rp.hasHAnsiTheme || rp.hasEATheme || rp.hasCSTheme || rp.hasShading || rp.hasHighlight || rp.hasCharSpacing || rp.hasCharScaleX || rp.hasPosition || rp.hasCaps || rp.hasSmallCaps || rp.hasHidden || rp.hasWebHidden || rp.hasShadow || rp.hasOutline || rp.hasEmboss || rp.hasImprint || rp.hasKern || rp.hasSnapToGrid || rp.hasFitText || rp.hasLigatures || rp.hasNumForm || rp.hasNumSpacing || rp.hasStylisticSets || rp.hasContextualAlts || rp.hasVertAlign || rp.hasBorder || rp.hasRTL || rp.hasEALayout || rp.hasTextFill || rp.hasTextStroke || rp.hasTextEffects
}

// exportStylePPr 将docxPPr完整导出为可序列化的WordParagraph结构
// 入参: pp 段落样式属性
// 返回: *WordParagraph 导出后的段落样式结构指针
func (p *docxParser) exportStylePPr(pp docxPPr) *WordParagraph {
	baseSz := docxDefaultFontSize
	if p.docDefaultRPr.hasSize && p.docDefaultRPr.sizePt > 0 {
		baseSz = p.docDefaultRPr.sizePt
	}
	indentLeft, indentRight, firstLine, leftCh, rightCh, firstLineCh, hangingCh := docxResolveParagraphIndents(pp, baseSz)
	para := &WordParagraph{
		Align:                     pp.align,
		TextAlign:                 pp.textAlign,
		SpaceBefore:               pp.spaceBefore,
		SpaceAfter:                pp.spaceAfter,
		SpaceBeforeLines:          pp.spaceBeforeLines,
		SpaceAfterLines:           pp.spaceAfterLines,
		LineSpacing:               pp.lineSpacing,
		LineRule:                  pp.lineRule,
		IndentLeft:                indentLeft,
		IndentRight:               indentRight,
		FirstLine:                 firstLine,
		LeftChars:                 leftCh,
		RightChars:                rightCh,
		FirstLineChars:            firstLineCh,
		HangingChars:              hangingCh,
		MirrorIndents:             pp.mirrorIndents,
		Collapsed:                 pp.collapsed,
		KeepNext:                  pp.keepNext,
		KeepLines:                 pp.keepLines,
		PageBreakBefore:           pp.pageBreakBefore,
		SuppressLineNumbers:       pp.suppressLineNums,
		SuppressAutoHyphens:       pp.suppressAutoHyph,
		TextBoxTightWrap:          pp.textBoxTightWrap,
		ContextualSpacing:         pp.contextualSpacing,
		ExplicitContextualSpacing: pp.hasContextualSpacing,
		ExplicitOutlineLevel:      pp.hasOutlineLvl,
		RTL:                       pp.bidi,
		Shading:                   pp.shading,
		ShadingPaint:              pp.shadingPaint,
		TabStops:                  pp.tabs,
		ListID:                    pp.numID,
		ListLevel:                 pp.ilvl,
		ExplicitSpaceBefore:       pp.hasSpaceBefore,
		ExplicitSpaceAfter:        pp.hasSpaceAfter,
		ExplicitAlign:             pp.hasAlign,
		ExplicitIndentLeft:        pp.hasIndentLeft || pp.hasIndentLeftChars || pp.hasIndentStart || pp.hasIndentStartChars,
		ExplicitIndentRight:       pp.hasIndentRight || pp.hasIndentRightChars || pp.hasIndentEnd || pp.hasIndentEndChars,
		ExplicitFirstLine:         pp.hasFirstLine || pp.hasFirstLineChars || pp.hasHangingChars,
	}
	if pp.hasBeforeAutoSpacing {
		v := pp.beforeAutoSpacing
		para.BeforeAutoSpacing = &v
	}
	if pp.hasAfterAutoSpacing {
		v := pp.afterAutoSpacing
		para.AfterAutoSpacing = &v
	}
	if pp.hasAdjustRightIndent {
		v := pp.adjustRightIndent
		para.AdjustRightIndent = &v
	}
	if pp.hasWidowControl {
		v := pp.widowControl
		para.WidowControl = &v
	}
	if pp.hasSnapToGrid {
		v := pp.snapToGrid
		para.SnapToGrid = &v
	}
	if pp.hasKinsoku {
		v := pp.kinsoku
		para.Kinsoku = &v
	}
	if pp.hasWordWrap {
		v := pp.wordWrap
		para.WordWrap = &v
	}
	if pp.hasAutoSpaceDE {
		v := pp.autoSpaceDE
		para.AutoSpaceDE = &v
	}
	if pp.hasAutoSpaceDN {
		v := pp.autoSpaceDN
		para.AutoSpaceDN = &v
	}
	if pp.hasOverflowPunct {
		v := pp.overflowPunct
		para.HangingPunct = &v
	}
	if pp.hasTopLinePunct {
		v := pp.topLinePunct
		para.TopLinePunct = &v
	}
	if pp.dropCap != nil {
		dc := *pp.dropCap
		para.DropCap = &dc
	}
	if pp.frame != nil {
		fr := *pp.frame
		para.Frame = &fr
	}
	if pp.hasOutlineLvl && pp.outlineLvl >= 0 && pp.outlineLvl < 9 {
		para.OutlineLevel = pp.outlineLvl + 1
	}
	for i := 0; i < 4; i++ {
		if pp.borders[i].set {
			para.ExplicitBorders[i] = true
			para.BorderSpace[i] = pp.borders[i].space
			if !pp.borders[i].none {
				para.Borders[i] = pp.borders[i].stroke
				para.BorderStyles[i] = pp.borders[i].style
			}
		}
	}
	if pp.borderBetween.set && !pp.borderBetween.none {
		para.BorderBetween = pp.borderBetween.stroke
		para.BorderBetweenStyle = pp.borderBetween.style
		para.BorderBetweenSpace = pp.borderBetween.space
	}
	if pp.borderBar.set && !pp.borderBar.none {
		para.BorderBar = pp.borderBar.stroke
		para.BorderBarStyle = pp.borderBar.style
		para.BorderBarSpace = pp.borderBar.space
	}
	return para
}

// exportStyleRPr 将docxRPr完整导出为可序列化的WordRun结构（保留显式主题色、主题字体槽与全部开关标志）
// 入参: rp 字符样式属性
// 返回: *WordRun 导出后的字符样式结构指针
func (p *docxParser) exportStyleRPr(rp docxRPr) *WordRun {
	wr := p.buildWordRun(rp, "", "")
	docxApplyWordRunDirectFlags(&wr, rp)
	wr.fromParsedStyle = false
	if !rp.hasColor {
		wr.Color = gfxgo.Color{}
		wr.hasExplicitColor = false
	}
	if !rp.hasSize {
		wr.FontSize = 0
	}
	if !rp.hasFontAscii && !rp.hasFontHAnsi && !rp.hasFontEA && !rp.hasFontCS && !rp.hasAsciiTheme && !rp.hasHAnsiTheme && !rp.hasEATheme && !rp.hasCSTheme {
		wr.FontFamily = ""
		wr.FontAscii = ""
		wr.FontHAnsi = ""
		wr.FontEastAsia = ""
		wr.FontCS = ""
	} else {
		if !rp.hasFontAscii && !rp.hasAsciiTheme {
			wr.FontAscii = ""
		}
		if !rp.hasFontHAnsi && !rp.hasHAnsiTheme {
			wr.FontHAnsi = ""
		}
		if !rp.hasFontEA && !rp.hasEATheme {
			wr.FontEastAsia = ""
		}
		if !rp.hasFontCS && !rp.hasCSTheme {
			wr.FontCS = ""
		}
	}
	return &wr
}

// exportStyleTblPr 将docxTblPr转换为可序列化的WordTable样式结构
// 入参: tp 表格样式属性
// 返回: *WordTable 导出后的表格样式结构指针
func (p *docxParser) exportStyleTblPr(tp docxTblPr) *WordTable {
	hasAny := tp.hasAlign || tp.hasIndent || tp.hasWidth || tp.hasLayoutFixed || tp.hasCellSpacing || tp.hasShading || tp.hasBidiVisual || tp.hasLook || tp.hasCellMar[0] || tp.hasCellMar[1] || tp.hasCellMar[2] || tp.hasCellMar[3]
	if !hasAny {
		for i := 0; i < 6; i++ {
			if tp.borders[i].set {
				hasAny = true
				break
			}
		}
	}
	if !hasAny {
		return nil
	}
	tbl := &WordTable{
		Align:             tp.align,
		Indent:            tp.indent,
		Width:             tp.width,
		WidthType:         tp.widthType,
		LayoutFixed:       tp.layoutFixed,
		HasLayout:         tp.hasLayoutFixed,
		CellSpacing:       tp.cellSpacing,
		DefaultPadding:    tp.cellMar,
		HasDefaultPadding: tp.hasCellMar,
		Shading:           tp.shading,
		ShadingPaint:      tp.shadingPaint,
		RTL:               tp.bidiVisual,
	}
	if tp.hasLook {
		tbl.Look = &WordTableLook{
			FirstRow: tp.look.firstRow,
			LastRow:  tp.look.lastRow,
			FirstCol: tp.look.firstColumn,
			LastCol:  tp.look.lastColumn,
			NoHBand:  tp.look.noHBand,
			NoVBand:  tp.look.noVBand,
		}
	}
	for i := 0; i < 6; i++ {
		if tp.borders[i].set {
			tbl.ExplicitBorders[i] = true
			if !tp.borders[i].none {
				tbl.Borders[i] = tp.borders[i].stroke
				tbl.BorderStyles[i] = tp.borders[i].style
			}
		}
	}
	return tbl
}

// exportStyleTrPr 将docxTrPrStyle转换为可序列化的WordTableRow行样式结构
// 入参: tr 行样式属性
// 返回: *WordTableRow 导出后的行样式结构指针
func (p *docxParser) exportStyleTrPr(tr docxTrPrStyle) *WordTableRow {
	if !tr.has {
		return nil
	}
	return &WordTableRow{
		Height:      tr.height,
		ExactHeight: tr.exactHeight,
		CantSplit:   tr.cantSplit,
		IsHeader:    tr.isHeader,
	}
}

// exportStyleTcPr 将docxTcPr转换为可序列化的WordTableCell单元格样式结构
// 入参: tc 单元格样式属性
// 返回: *WordTableCell 导出后的单元格样式结构指针
func (p *docxParser) exportStyleTcPr(tc docxTcPr) *WordTableCell {
	if !tc.hasVAlign && !tc.hasShading && !tc.hasMar[0] && !tc.hasMar[1] && !tc.hasMar[2] && !tc.hasMar[3] && !tc.borders[0].set && !tc.borders[1].set && !tc.borders[2].set && !tc.borders[3].set {
		return nil
	}
	cl := &WordTableCell{
		VAlign:       tc.vAlign,
		Shading:      tc.shading,
		ShadingPaint: tc.shadingPaint,
		Padding:      tc.mar,
		HasPadding:   tc.hasMar,
	}
	for i := 0; i < 4; i++ {
		if tc.borders[i].set {
			cl.ExplicitBorders[i] = true
			if !tc.borders[i].none {
				cl.Borders[i] = tc.borders[i].stroke
				cl.BorderStyles[i] = tc.borders[i].style
			}
		}
	}
	return cl
}

// exportDocDefaults 将styles.xml解析出的docDefaults导出为WordDocDefaults结构
// 返回: *WordDocDefaults 全局默认属性指针
func (p *docxParser) exportDocDefaults() *WordDocDefaults {
	hasP := p.hasStylePPr(p.docDefaultPPr)
	hasR := p.hasStyleRPr(p.docDefaultRPr)
	if !hasP && !hasR {
		return nil
	}
	dd := &WordDocDefaults{}
	if hasP {
		dd.Paragraph = p.exportStylePPr(p.docDefaultPPr)
	}
	if hasR {
		dd.Run = p.exportStyleRPr(p.docDefaultRPr)
	}
	return dd
}

// exportStyleDefs 将styles.xml解析出的样式表（含link/uiPriority/semiHidden/locked/trPr/tblStylePr）导出为可序列化WordStyleDef切片
// 返回: []WordStyleDef 样式定义切片
func (p *docxParser) exportStyleDefs() []WordStyleDef {
	if len(p.styleOrder) == 0 {
		return nil
	}
	out := make([]WordStyleDef, 0, len(p.styleOrder))
	for _, id := range p.styleOrder {
		st := p.styles[id]
		if st == nil {
			continue
		}
		def := WordStyleDef{
			ID:             st.id,
			Type:           st.typ,
			Name:           st.name,
			BasedOn:        st.basedOn,
			Next:           st.next,
			Link:           st.link,
			IsDefault:      st.isDefault,
			UIPriority:     st.uiPriority,
			HasUIPriority:  st.hasUIPriority,
			SemiHidden:     st.semiHidden,
			UnhideWhenUsed: st.unhideWhenUsed,
			QFormat:        st.qFormat,
			HasQFormat:     st.hasQFormat,
			Locked:         st.locked,
		}
		if st.typ == "paragraph" || p.hasStylePPr(st.pPr) {
			def.Paragraph = p.exportStylePPr(st.pPr)
		}
		if p.hasStyleRPr(st.rPr) {
			def.Run = p.exportStyleRPr(st.rPr)
		}
		if st.typ == "table" {
			tbl := p.exportStyleTblPr(st.tblPr)
			if tbl == nil {
				tbl = &WordTable{}
			}
			def.Table = tbl
			def.Row = p.exportStyleTrPr(st.trPr)
			def.Cell = p.exportStyleTcPr(st.tcPr)
			if len(st.tblConds) > 0 {
				condOrder := st.tblCondOrder
				if len(condOrder) == 0 {
					for k := range st.tblConds {
						condOrder = append(condOrder, k)
					}
					sort.Strings(condOrder)
				}
				for _, ct := range condOrder {
					cond := st.tblConds[ct]
					if cond == nil {
						continue
					}
					wc := WordTableStyleCond{Type: ct}
					if p.hasStylePPr(cond.pPr) {
						wc.Paragraph = p.exportStylePPr(cond.pPr)
					}
					if p.hasStyleRPr(cond.rPr) {
						wc.Run = p.exportStyleRPr(cond.rPr)
					}
					wc.Table = p.exportStyleTblPr(cond.tblPr)
					wc.Row = p.exportStyleTrPr(cond.trPr)
					wc.Cell = p.exportStyleTcPr(cond.tcPr)
					def.TableConds = append(def.TableConds, wc)
				}
			}
		}
		out = append(out, def)
	}
	return out
}

// loadTheme 加载并解析word/theme/theme*.xml主题定义
func (p *docxParser) loadTheme() {
	part := "word/theme/theme1.xml"
	explicitRel := false
	if rel, ok := p.pkg.firstRelByType(p.mainPart, relTypeTheme); ok {
		explicitRel = true
		if target := p.pkg.resolveTarget(p.mainPart, rel.Target); target != "" {
			part = target
		}
	}
	data, err := p.pkg.readPart(part)
	if err != nil {
		if explicitRel {
			p.recordStrictErr(fmt.Errorf("strict missing referenced theme part %q: %w", part, err))
		}
		return
	}
	p.themeRawXML = bytes.Clone(data)
	p.theme = parseTheme(data)
}

// loadExtendedDocProps 从docProps/app.xml与docProps/core.xml提取TotalTime编辑分钟数与lastPrinted打印时间戳
func (p *docxParser) loadExtendedDocProps() {
	if p == nil || p.pkg == nil {
		return
	}
	if appData, err := p.pkg.readPart("docProps/app.xml"); err == nil && len(appData) > 0 {
		sc := newXMLScanner(appData)
		for sc.next() {
			if sc.kind == xmlStart && sc.isLocal("TotalTime") {
				if v, err2 := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err2 == nil && v >= 0 {
					p.editTime = v
				}
			}
		}
	}
	if coreData, err := p.pkg.readPart("docProps/core.xml"); err == nil && len(coreData) > 0 {
		sc := newXMLScanner(coreData)
		for sc.next() {
			if sc.kind == xmlStart && sc.isLocal("lastPrinted") {
				if v := strings.TrimSpace(sc.readElementText()); v != "" {
					p.lastPrinted = v
				}
			}
		}
	}
}

// loadSettings 加载并解析word/settings.xml文档级排版设置（含docVars与mailMerge）
func (p *docxParser) loadSettings() {
	part := "word/settings.xml"
	explicitRel := false
	if rel, ok := p.pkg.firstRelByType(p.mainPart, docxRelTypeSettings); ok {
		explicitRel = true
		if target := p.pkg.resolveTarget(p.mainPart, rel.Target); target != "" {
			part = target
		}
	}
	data, err := p.pkg.readPart(part)
	if err != nil {
		if explicitRel {
			p.recordStrictErr(fmt.Errorf("strict missing referenced settings part %q: %w", part, err))
		}
		return
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "evenAndOddHeaders":
			p.evenOddHeaders = docxParseOnOff(sc)
		case "mirrorMargins":
			p.mirrorMargins = docxParseOnOff(sc)
		case "gutterAtTop":
			p.gutterAtTop = docxParseOnOff(sc)
		case "trackRevisions":
			p.trackRevisions = docxParseOnOff(sc)
		case "updateFields":
			p.updateFields = docxParseOnOff(sc)
		case "documentProtection":
			if p.protection == nil {
				p.protection = &WordProtection{}
			}
			p.protection.Edit = strings.TrimSpace(sc.attrValue("edit"))
			p.protection.Enforcement = parseXMLBoolAttr(sc.attrValue("enforcement"))
			p.protection.Hash = docxParseProtectionHash(sc)
		case "writeProtection":
			if p.protection == nil {
				p.protection = &WordProtection{}
			}
			p.protection.WriteProtect = true
			p.protection.WriteProtectRecommended = parseXMLBoolAttr(sc.attrValue("recommended"))
			p.protection.WriteHash = docxParseProtectionHash(sc)
		case "defaultTabStop":
			if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
				p.defaultTabStop = twipsToPt(v)
			}
		case "themeFontLang":
			if v := strings.TrimSpace(sc.attrValue("val")); v != "" {
				p.themeFontLangVal = v
			}
			if v := strings.TrimSpace(sc.attrValue("eastAsia")); v != "" {
				p.themeFontLangEA = v
			}
			if v := strings.TrimSpace(sc.attrValue("bidi")); v != "" {
				p.themeFontLangBidi = v
			}
		case "dontUseHTMLParagraphAutoSpacing":
			p.dontUseHTMLAutoSpacing = docxParseOnOff(sc)
		case "doNotExpandShiftReturn":
			p.doNotExpandShiftReturn = docxParseOnOff(sc)
		case "displayBackgroundShape":
			v := docxParseOnOff(sc)
			p.displayBgShape = &v
		case "autoHyphenation":
			p.autoHyphenation = docxParseOnOff(sc)
		case "hyphenationZone":
			if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
				p.hyphenationZone = twipsToPt(v)
			}
		case "consecutiveHyphenLimit":
			if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
				p.consecutiveHyphenLimit = int(v)
			}
		case "doNotHyphenateCaps":
			p.doNotHyphenateCaps = docxParseOnOff(sc)
		case "characterSpacingControl":
			if v := strings.TrimSpace(sc.attrValue("val")); v != "" {
				p.characterSpacingControl = v
			}
		case "noLineBreaksBefore":
			if v := sc.attrValue("val"); v != "" {
				p.noLineBreaksBefore = v
			}
		case "noLineBreaksAfter":
			if v := sc.attrValue("val"); v != "" {
				p.noLineBreaksAfter = v
			}
		case "compatSetting":
			if strings.EqualFold(sc.attrValue("name"), "compatibilityMode") {
				if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
					p.compatibilityMode = int(v)
				}
			}
		case "docVars":
			if sc.kind == xmlStart {
				dDepth := 1
				for dDepth > 0 && sc.next() {
					switch sc.kind {
					case xmlStart, xmlSelfClose:
						if dDepth == 1 && sc.isLocal("docVar") {
							name := sc.attrValue("name")
							if name != "" {
								if p.docVars == nil {
									p.docVars = make(map[string]string)
								}
								p.docVars[name] = sc.attrValue("val")
							}
						}
						if sc.kind == xmlStart {
							dDepth++
						}
					case xmlEnd:
						dDepth--
					}
				}
			}
		case "mailMerge":
			if sc.kind == xmlStart {
				p.mailMerge = p.parseMailMerge(sc, part)
			}
		case "mathPr":
			raw := sc.captureElementXML()
			if mp, merr := ParseOMMLPropertiesXML(raw); merr == nil && mp != nil {
				p.mathProps = mp
			}
		case "footnotePr":
			if sc.kind == xmlStart {
				if np := docxParseNoteProps(sc); np != nil {
					p.footnoteProps = np
				}
			}
		case "endnotePr":
			if sc.kind == xmlStart {
				if np := docxParseNoteProps(sc); np != nil {
					p.endnoteProps = np
				}
			}
		}
	}
}

// parseMailMerge 解析word/settings.xml中的<w:mailMerge>完整邮件合并配置
// 入参: sc XML扫描器, settingsPart settings部件路径
// 返回: *WordMailMerge 邮件合并配置指针
func (p *docxParser) parseMailMerge(sc *xmlScanner, settingsPart string) *WordMailMerge {
	mm := &WordMailMerge{}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "mainDocumentType":
					mm.MainDocumentType = sc.attrValue("val")
				case "linkToQuery":
					mm.LinkToQuery = docxParseOnOff(sc)
				case "dataType":
					mm.DataType = sc.attrValue("val")
				case "connectString":
					mm.ConnectString = sc.attrValue("val")
				case "query":
					mm.Query = sc.attrValue("val")
				case "dataSource":
					rid := sc.attrValue("r:id")
					if rid == "" {
						rid = sc.attrValue("id")
					}
					if rid != "" {
						if target, ok := p.pkg.resolveRel(settingsPart, rid); ok {
							mm.DataSource = target
						} else {
							mm.DataSource = rid
						}
					} else {
						mm.DataSource = sc.attrValue("val")
					}
				case "headerSource":
					rid := sc.attrValue("r:id")
					if rid == "" {
						rid = sc.attrValue("id")
					}
					if rid != "" {
						if target, ok := p.pkg.resolveRel(settingsPart, rid); ok {
							mm.HeaderSource = target
						} else {
							mm.HeaderSource = rid
						}
					} else {
						mm.HeaderSource = sc.attrValue("val")
					}
				case "addressFieldName":
					mm.AddressFieldName = sc.attrValue("val")
				case "mailSubject":
					mm.MailSubject = sc.attrValue("val")
				case "activeRecord":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						mm.ActiveRecord = int(v)
					}
				case "viewMergedData":
					mm.ViewMergedData = docxParseOnOff(sc)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return mm
}

// loadFontTable 加载并解析word/fontTable.xml中的内嵌ODTTF与普通字体资源
func (p *docxParser) loadFontTable() {
	part := "word/fontTable.xml"
	if rel, ok := p.pkg.firstRelByType(p.mainPart, docxRelTypeFontTable); ok {
		if target := p.pkg.resolveTarget(p.mainPart, rel.Target); target != "" {
			part = target
		}
	}
	data, err := p.pkg.readPart(part)
	if err != nil {
		return
	}
	sc := newXMLScanner(data)
	curFamily := ""
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			if sc.kind == xmlEnd && sc.isLocal("font") {
				curFamily = ""
			}
			continue
		}
		switch string(sc.local) {
		case "font":
			curFamily = sc.attrValue("name")
		case "embedRegular", "embedBold", "embedItalic", "embedBoldItalic":
			rid := sc.attrValue("r:id")
			if rid == "" {
				rid = sc.attrValue("id")
			}
			if rid == "" {
				continue
			}
			target, ok := p.pkg.resolveRel(part, rid)
			if !ok {
				continue
			}
			fontBytes, rerr := p.pkg.readPart(target)
			if rerr != nil || len(fontBytes) == 0 {
				continue
			}
			style := ""
			switch string(sc.local) {
			case "embedBold":
				style = "bold"
			case "embedItalic":
				style = "italic"
			case "embedBoldItalic":
				style = "bold italic"
			}
			guid := sc.attrValue("fontKey")
			p.embeddedFonts = append(p.embeddedFonts, docxEmbeddedFont{
				family: curFamily,
				style:  style,
				data:   fontBytes,
				guid:   guid,
			})
		}
	}
}

// loadStyles 加载并解析word/styles.xml中的docDefaults、latentStyles与全部样式及条件表格样式
func (p *docxParser) loadStyles() {
	part := "word/styles.xml"
	explicitRel := false
	if rel, ok := p.pkg.firstRelByType(p.mainPart, docxRelTypeStyles); ok {
		explicitRel = true
		if target := p.pkg.resolveTarget(p.mainPart, rel.Target); target != "" {
			part = target
		}
	}
	data, err := p.pkg.readPart(part)
	if err != nil {
		if explicitRel {
			p.recordStrictErr(fmt.Errorf("strict missing referenced styles part %q: %w", part, err))
		}
		return
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "docDefaults":
			if sc.kind == xmlStart {
				p.parseDocDefaults(sc)
			}
		case "latentStyles":
			p.latentStyles = p.parseLatentStyles(sc)
		case "style":
			if sc.kind == xmlStart {
				st := p.parseStyleElement(sc)
				if st.id != "" {
					if _, exists := p.styles[st.id]; !exists {
						p.styleOrder = append(p.styleOrder, st.id)
					}
					p.styles[st.id] = st
					if st.isDefault && st.typ == "paragraph" && p.defaultParaID == "" {
						p.defaultParaID = st.id
					}
					if st.isDefault && st.typ == "character" && p.defaultCharID == "" {
						p.defaultCharID = st.id
					}
					if st.isDefault && st.typ == "table" && p.defaultTableID == "" {
						p.defaultTableID = st.id
					}
					if st.isDefault && st.typ == "numbering" && p.defaultNumID == "" {
						p.defaultNumID = st.id
					}
				}
			}
		}
	}
	if p.defaultParaID == "" {
		if _, ok := p.styles["Normal"]; ok {
			p.defaultParaID = "Normal"
		}
	}
}

// parseLatentStyles 解析<w:latentStyles>全局默认开关、例外列表并保留原始XML用于无损回写
// 入参: sc 指向latentStyles元素的XML扫描器
// 返回: *WordLatentStyles 潜在样式对象指针
func (p *docxParser) parseLatentStyles(sc *xmlScanner) *WordLatentStyles {
	raw := sc.captureElementXML()
	ls := &WordLatentStyles{RawXML: bytes.Clone(raw)}
	sub := newXMLScanner(raw)
	for sub.next() {
		if sub.kind != xmlStart && sub.kind != xmlSelfClose {
			continue
		}
		if sub.isLocal("latentStyles") {
			ls.DefLockedState = parseXMLBoolAttr(sub.attrValue("defLockedState"))
			if v, ok := parseIntBytes(attrOrEmpty(sub, "defUIPriority")); ok {
				ls.DefUIPriority = int(v)
			}
			ls.DefSemiHidden = parseXMLBoolAttr(sub.attrValue("defSemiHidden"))
			ls.DefUnhideWhenUsed = parseXMLBoolAttr(sub.attrValue("defUnhideWhenUsed"))
			ls.DefQFormat = parseXMLBoolAttr(sub.attrValue("defQFormat"))
			if v, ok := parseIntBytes(attrOrEmpty(sub, "count")); ok {
				ls.Count = int(v)
			}
		} else if sub.isLocal("lsdException") {
			ex := WordLatentStyleException{Name: sub.attrValue("name")}
			if v, ok := sub.attrString("locked"); ok {
				b := parseXMLBoolAttr(v)
				ex.Locked = &b
			}
			if v, ok := parseIntBytes(attrOrEmpty(sub, "uiPriority")); ok {
				iv := int(v)
				ex.UIPriority = &iv
			}
			if v, ok := sub.attrString("semiHidden"); ok {
				b := parseXMLBoolAttr(v)
				ex.SemiHidden = &b
			}
			if v, ok := sub.attrString("unhideWhenUsed"); ok {
				b := parseXMLBoolAttr(v)
				ex.UnhideWhenUsed = &b
			}
			if v, ok := sub.attrString("qFormat"); ok {
				b := parseXMLBoolAttr(v)
				ex.QFormat = &b
			}
			ls.Exceptions = append(ls.Exceptions, ex)
		}
	}
	return ls
}

// parseStyleTrPr 解析样式与条件样式中的<w:trPr>行级属性
// 入参: sc XML扫描器
// 返回: docxTrPrStyle 行样式属性
func (p *docxParser) parseStyleTrPr(sc *xmlScanner) docxTrPrStyle {
	var tr docxTrPrStyle
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "trHeight":
					tr.has = true
					hRule := strings.ToLower(strings.TrimSpace(sc.attrValue("hRule")))
					if hRule != "auto" {
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
							tr.height = twipsToPt(v)
						}
						if hRule == "exact" {
							tr.exactHeight = true
						}
					}
				case "cantSplit":
					tr.has = true
					tr.cantSplit = docxParseOnOff(sc)
				case "tblHeader":
					tr.has = true
					tr.isHeader = docxParseOnOff(sc)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return tr
}

// parseDocDefaults 解析<w:docDefaults>中的全局默认段落与字符属性
// 入参: sc XML扫描器
func (p *docxParser) parseDocDefaults(sc *xmlScanner) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("rPr") && sc.kind == xmlStart {
				docxMergeRPr(&p.docDefaultRPr, p.parseRPr(sc))
				continue
			}
			if sc.isLocal("pPr") && sc.kind == xmlStart {
				docxMergePPr(&p.docDefaultPPr, p.parsePPr(sc, nil))
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// parseStyleElement 解析单个<w:style>及其元数据、行样式与条件表格样式定义
// 入参: sc XML扫描器
// 返回: *docxStyle 样式定义指针
func (p *docxParser) parseStyleElement(sc *xmlScanner) *docxStyle {
	st := &docxStyle{
		id:        sc.attrValue("styleId"),
		typ:       strings.ToLower(sc.attrValue("type")),
		isDefault: parseXMLBoolAttr(sc.attrValue("default")),
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "name":
					st.name = sc.attrValue("val")
				case "basedOn":
					st.basedOn = sc.attrValue("val")
				case "next":
					st.next = sc.attrValue("val")
				case "link":
					st.link = sc.attrValue("val")
				case "uiPriority":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						st.uiPriority = int(v)
						st.hasUIPriority = true
					}
				case "semiHidden":
					st.semiHidden = docxParseOnOff(sc)
				case "unhideWhenUsed":
					st.unhideWhenUsed = docxParseOnOff(sc)
				case "qFormat":
					st.hasQFormat = true
					st.qFormat = docxParseOnOff(sc)
				case "locked":
					st.locked = docxParseOnOff(sc)
				case "pPr":
					if sc.kind == xmlStart {
						docxMergePPr(&st.pPr, p.parsePPr(sc, nil))
						continue
					}
				case "rPr":
					if sc.kind == xmlStart {
						docxMergeRPr(&st.rPr, p.parseRPr(sc))
						continue
					}
				case "tblPr":
					if sc.kind == xmlStart {
						docxMergeTblPr(&st.tblPr, p.parseTblPr(sc))
						continue
					}
				case "trPr":
					if sc.kind == xmlStart {
						st.trPr = p.parseStyleTrPr(sc)
						continue
					}
				case "tcPr":
					if sc.kind == xmlStart {
						docxMergeTcPr(&st.tcPr, p.parseTcPr(sc))
						continue
					}
				case "tblStylePr":
					condType := sc.attrValue("type")
					if sc.kind == xmlStart {
						cond := p.parseTblStylePr(sc)
						if condType != "" {
							if st.tblConds == nil {
								st.tblConds = make(map[string]*docxTblStyleCond)
							}
							if _, exists := st.tblConds[condType]; !exists {
								st.tblCondOrder = append(st.tblCondOrder, condType)
							}
							st.tblConds[condType] = cond
						}
						continue
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return st
}

// parseTblStylePr 解析<w:tblStylePr>条件表格样式节点（含行样式trPr）
// 入参: sc XML扫描器
// 返回: *docxTblStyleCond 条件表格样式指针
func (p *docxParser) parseTblStylePr(sc *xmlScanner) *docxTblStyleCond {
	cond := &docxTblStyleCond{}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.kind == xmlStart {
				switch string(sc.local) {
				case "pPr":
					docxMergePPr(&cond.pPr, p.parsePPr(sc, nil))
					continue
				case "rPr":
					docxMergeRPr(&cond.rPr, p.parseRPr(sc))
					continue
				case "tblPr":
					docxMergeTblPr(&cond.tblPr, p.parseTblPr(sc))
					continue
				case "trPr":
					cond.trPr = p.parseStyleTrPr(sc)
					continue
				case "tcPr":
					docxMergeTcPr(&cond.tcPr, p.parseTcPr(sc))
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return cond
}

// resolveStyleChain 递归展开basedOn样式继承链并防环（返回由根到叶顺序）
// 入参: id 样式标识
// 返回: []*docxStyle 样式继承链切片
func (p *docxParser) resolveStyleChain(id string) []*docxStyle {
	if id == "" {
		return nil
	}
	if cached, ok := p.styleChainCache[id]; ok {
		return cached
	}
	var rev []*docxStyle
	visited := make(map[string]bool)
	cur := id
	for cur != "" && !visited[cur] {
		visited[cur] = true
		st, ok := p.styles[cur]
		if !ok {
			if builtin := docxBuiltinTableStyle(cur, p.theme); builtin != nil {
				st = builtin
				p.styles[cur] = builtin
			} else {
				break
			}
		}
		rev = append(rev, st)
		cur = st.basedOn
	}
	for i, j := 0, len(rev)-1; i < j; i, j = i+1, j-1 {
		rev[i], rev[j] = rev[j], rev[i]
	}
	p.styleChainCache[id] = rev
	return rev
}

// collectTableStyleConds 沿表格样式basedOn继承链向上合并所有tblStylePr条件样式集合
// 入参: styleID 表格样式标识
// 返回: map[string]*docxTblStyleCond 条件类型到条件样式的映射表
func (p *docxParser) collectTableStyleConds(styleID string) map[string]*docxTblStyleCond {
	chain := p.resolveStyleChain(styleID)
	if len(chain) == 0 {
		return nil
	}
	merged := make(map[string]*docxTblStyleCond)
	for _, st := range chain {
		for k, cond := range st.tblConds {
			if cond == nil {
				continue
			}
			dst, ok := merged[k]
			if !ok {
				cp := *cond
				merged[k] = &cp
				continue
			}
			docxMergePPr(&dst.pPr, cond.pPr)
			docxMergeRPr(&dst.rPr, cond.rPr)
			docxMergeTblPr(&dst.tblPr, cond.tblPr)
			if cond.trPr.has {
				dst.trPr.has = true
				if cond.trPr.height > 0 {
					dst.trPr.height = cond.trPr.height
					dst.trPr.exactHeight = cond.trPr.exactHeight
				}
				if cond.trPr.cantSplit {
					dst.trPr.cantSplit = true
				}
				if cond.trPr.isHeader {
					dst.trPr.isHeader = true
				}
			}
			docxMergeTcPr(&dst.tcPr, cond.tcPr)
		}
	}
	return merged
}

// loadNumbering 加载并解析word/numbering.xml中的abstractNum、num与numPicBullet定义
func (p *docxParser) loadNumbering() {
	part := "word/numbering.xml"
	explicitRel := false
	if rel, ok := p.pkg.firstRelByType(p.mainPart, docxRelTypeNumbering); ok {
		explicitRel = true
		if target := p.pkg.resolveTarget(p.mainPart, rel.Target); target != "" {
			part = target
		}
	}
	data, err := p.pkg.readPart(part)
	if err != nil {
		if explicitRel {
			p.recordStrictErr(fmt.Errorf("strict missing referenced numbering part %q: %w", part, err))
		}
		return
	}
	p.numberingRawXML = bytes.Clone(data)
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart {
			continue
		}
		switch string(sc.local) {
		case "numPicBullet":
			if pid, ok := parseIntBytes(attrOrEmpty(sc, "numPicBulletId")); ok {
				if img := p.parseNumPicBullet(sc, part); img != nil {
					p.picBullets[int(pid)] = img
				}
			} else {
				sc.skipElement()
			}
		case "abstractNum":
			if aid, ok := parseIntBytes(attrOrEmpty(sc, "abstractNumId")); ok {
				p.abstractNums[int(aid)] = p.parseAbstractNum(sc)
			} else {
				sc.skipElement()
			}
		case "num":
			if nid, ok := parseIntBytes(attrOrEmpty(sc, "numId")); ok {
				p.nums[int(nid)] = p.parseNumDef(sc)
			} else {
				sc.skipElement()
			}
		}
	}
	if len(p.nums) > 0 {
		ids := make([]int, 0, len(p.nums))
		for nid := range p.nums {
			ids = append(ids, nid)
		}
		sort.Ints(ids)
		for _, nid := range ids {
			for ilvl := 0; ilvl < 9; ilvl++ {
				lvl, _ := p.resolveNumLevel(nid, ilvl)
				if lvl != nil && lvl.pStyle != "" {
					if _, exists := p.styleNumMap[lvl.pStyle]; !exists {
						p.styleNumMap[lvl.pStyle] = [2]int{nid, ilvl}
					}
				}
			}
		}
	}
}

// withIsolatedNumState 在独立列表计数器上下文中执行解析回调并在退出后还原正文计数器
// 入参: fn 需隔离列表计数的解析回调
func (p *docxParser) withIsolatedNumState(fn func()) {
	saved := p.numState
	p.numState = docxNumState{counters: make(map[int][9]int), started: make(map[int][9]bool)}
	defer func() {
		p.numState = saved
	}()
	fn()
}

// parseAbstractNum 解析numbering.xml中的抽象编号定义及各级别列表格式
// 入参: sc XML扫描器
// 返回: *docxAbstractNum 抽象编号定义指针
func (p *docxParser) parseAbstractNum(sc *xmlScanner) *docxAbstractNum {
	an := &docxAbstractNum{lvls: make(map[int]*docxNumLvl)}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "numStyleLink":
					an.numStyleLink = sc.attrValue("val")
				case "styleLink":
					an.styleLink = sc.attrValue("val")
				case "multiLevelType":
					an.multiLevel = sc.attrValue("val")
				case "lvl":
					if sc.kind == xmlStart {
						lvl := p.parseNumLvl(sc)
						an.lvls[lvl.ilvl] = lvl
						continue
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return an
}

// parseNumLvl 解析单个<w:lvl>的编号格式、模板、起始值、重启级别、图片符号、缩进与字符样式
// 入参: sc XML扫描器
// 返回: *docxNumLvl 列表级别定义指针
func (p *docxParser) parseNumLvl(sc *xmlScanner) *docxNumLvl {
	ilvl := 0
	if v, ok := parseIntBytes(attrOrEmpty(sc, "ilvl")); ok {
		ilvl = int(v)
	}
	lvl := &docxNumLvl{ilvl: ilvl, start: 1, suff: "tab"}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "start":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						lvl.start = int(v)
						lvl.hasStart = true
					}
				case "numFmt":
					lvl.numFmt = sc.attrValue("val")
				case "lvlText":
					lvl.lvlText = sc.attrValue("val")
				case "suff":
					lvl.suff = sc.attrValue("val")
				case "lvlRestart":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						lvl.lvlRestart = int(v)
						lvl.hasRestart = true
					}
				case "isLgl":
					lvl.isLgl = docxParseOnOff(sc)
				case "pStyle":
					lvl.pStyle = strings.TrimSpace(sc.attrValue("val"))
				case "lvlJc":
					lvl.lvlJc = strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
				case "lvlPicBulletId":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						lvl.picBulletID = int(v)
						lvl.hasPic = true
					}
				case "pPr":
					if sc.kind == xmlStart {
						docxMergePPr(&lvl.pPr, p.parsePPr(sc, nil))
						continue
					}
				case "rPr":
					if sc.kind == xmlStart {
						docxMergeRPr(&lvl.rPr, p.parseRPr(sc))
						continue
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return lvl
}

// parseNumDef 解析单个<w:num>及其<w:lvlOverride>覆盖项
// 入参: sc XML扫描器
// 返回: *docxNumDef 编号实例定义指针
func (p *docxParser) parseNumDef(sc *xmlScanner) *docxNumDef {
	nd := &docxNumDef{overrides: make(map[int]*docxNumOverride)}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "abstractNumId":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						nd.abstractNumID = int(v)
					}
				case "lvlOverride":
					if sc.kind == xmlStart {
						ov := p.parseLvlOverride(sc)
						nd.overrides[ov.ilvl] = ov
						continue
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return nd
}

// parseLvlOverride 解析<w:lvlOverride>中的起始值与级定义覆盖
// 入参: sc XML扫描器
// 返回: *docxNumOverride 列表级别覆盖配置指针
func (p *docxParser) parseLvlOverride(sc *xmlScanner) *docxNumOverride {
	ilvl := 0
	if v, ok := parseIntBytes(attrOrEmpty(sc, "ilvl")); ok {
		ilvl = int(v)
	}
	ov := &docxNumOverride{ilvl: ilvl}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "startOverride":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						ov.hasStartOverride = true
						ov.startOverride = int(v)
					}
				case "lvl":
					if sc.kind == xmlStart {
						ov.lvl = p.parseNumLvl(sc)
						continue
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return ov
}

// resolveNumLevel 查询指定numId与ilvl对应的最终生效列表级别定义（支持numStyleLink间接引用）
// 入参: numID 编号实例标识, ilvl 列表层级索引
// 返回: *docxNumLvl 生效级别定义指针, int 生效起始序号
func (p *docxParser) resolveNumLevel(numID, ilvl int) (*docxNumLvl, int) {
	nd, ok := p.nums[numID]
	if !ok {
		return nil, 1
	}
	var base *docxNumLvl
	if an := p.resolveAbstractNum(nd.abstractNumID); an != nil {
		base = an.lvls[ilvl]
	}
	start := 1
	if base != nil && base.hasStart {
		start = base.start
	}
	if ov, ok3 := nd.overrides[ilvl]; ok3 {
		if ov.lvl != nil {
			base = ov.lvl
			if base.hasStart {
				start = base.start
			}
		}
		if ov.hasStartOverride {
			start = ov.startOverride
		}
	}
	return base, start
}

// nextListLabel 推进多级列表状态机并返回编号文本、后缀、对齐方式、缩进属性、独立字符样式与可选图片符号
// 入参: numID 编号实例标识, ilvl 列表层级索引
// 返回: string 编号标签文本, string 标签后缀类型, string 编号对齐方式, docxPPr 级别段落缩进属性, docxRPr 级别字符样式属性, *WordImage 可选图片项目符号指针
func (p *docxParser) nextListLabel(numID, ilvl int) (string, string, string, docxPPr, docxRPr, *WordImage) {
	if numID <= 0 || ilvl < 0 || ilvl >= 9 {
		return "", "", "", docxPPr{}, docxRPr{}, nil
	}
	lvl, start := p.resolveNumLevel(numID, ilvl)
	if lvl == nil {
		return "", "", "", docxPPr{}, docxRPr{}, nil
	}
	counterKeyFor := func(nID, lv int) int {
		nd, ok := p.nums[nID]
		if !ok {
			return nID
		}
		hasOv := false
		if ov, ok2 := nd.overrides[lv]; ok2 && (ov.hasStartOverride || ov.lvl != nil) {
			hasOv = true
		}
		return docxNumCounterKey(nID, nd.abstractNumID, nd.abstractNumID >= 0, hasOv)
	}
	ck := counterKeyFor(numID, ilvl)
	cnts := p.numState.counters[ck]
	started := p.numState.started[ck]
	if !started[ilvl] {
		cnts[ilvl] = start
		started[ilvl] = true
	} else {
		cnts[ilvl]++
	}
	p.numState.counters[ck] = cnts
	p.numState.started[ck] = started
	for d := ilvl + 1; d < 9; d++ {
		dLvl, _ := p.resolveNumLevel(numID, d)
		shouldRestart := true
		if dLvl != nil && dLvl.hasRestart {
			if dLvl.lvlRestart == 0 {
				shouldRestart = false
			} else if ilvl >= dLvl.lvlRestart {
				shouldRestart = false
			}
		}
		if shouldRestart {
			dk := counterKeyFor(numID, d)
			dc := p.numState.counters[dk]
			ds := p.numState.started[dk]
			ds[d] = false
			dc[d] = 0
			p.numState.counters[dk] = dc
			p.numState.started[dk] = ds
			if dk != numID {
				nc := p.numState.counters[numID]
				ns := p.numState.started[numID]
				ns[d] = false
				nc[d] = 0
				p.numState.counters[numID] = nc
				p.numState.started[numID] = ns
			}
		}
	}
	var picBullet *WordImage
	if lvl.hasPic {
		if pb, ok := p.picBullets[lvl.picBulletID]; ok && pb != nil {
			cp := *pb
			picBullet = &cp
		}
	}
	var label string
	if picBullet != nil && (lvl.numFmt == "" || lvl.numFmt == "bullet") {
		label = ""
	} else if lvl.numFmt == "bullet" {
		symFont := lvl.rPr.fontAscii
		if symFont == "" {
			symFont = lvl.rPr.fontHAnsi
		}
		label = docxNormalizeBullet(lvl.lvlText, symFont)
	} else if lvl.numFmt == "none" {
		label = ""
	} else {
		tmpl := lvl.lvlText
		if tmpl == "" {
			tmpl = "%" + strconv.Itoa(ilvl+1) + "."
		}
		for k := 0; k < 9; k++ {
			tok := "%" + strconv.Itoa(k+1)
			if !strings.Contains(tmpl, tok) {
				continue
			}
			kLvl, kStart := p.resolveNumLevel(numID, k)
			kk := counterKeyFor(numID, k)
			kCnts := p.numState.counters[kk]
			kStarted := p.numState.started[kk]
			val := kCnts[k]
			if !kStarted[k] {
				val = kStart
			}
			fmtName := "decimal"
			if lvl.isLgl && k <= ilvl {
				fmtName = "decimal"
			} else if kLvl != nil && kLvl.numFmt != "" {
				fmtName = kLvl.numFmt
			}
			tmpl = strings.ReplaceAll(tmpl, tok, docxFormatNumberExt(fmtName, val))
		}
		label = tmpl
	}
	suff := lvl.suff
	if suff == "" {
		suff = "tab"
	}
	if label != "" && suff == "space" {
		label += " "
	}
	return label, suff, lvl.lvlJc, lvl.pPr, lvl.rPr, picBullet
}

// parseRPr 解析<w:rPr>完整字符样式属性节点（含mc:AlternateContent协商与w14文字艺术效果）
// 入参: sc XML扫描器
// 返回: docxRPr 字符样式属性
func (p *docxParser) parseRPr(sc *xmlScanner) docxRPr {
	var r docxRPr
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if p.parseRPrChild(sc, &r) {
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return r
}

// parseRPrChild 解析<w:rPr>的单个直接子元素并决定是否已消耗完整子树
// 入参: sc XML扫描器, r 目标字符属性指针
// 返回: bool 是否已消耗当前子元素子树
func (p *docxParser) parseRPrChild(sc *xmlScanner, r *docxRPr) bool {
	switch string(sc.local) {
	case "AlternateContent":
		if sc.kind == xmlStart {
			docxScanAlternateContent(sc, func(bSc *xmlScanner) bool {
				got := false
				bDepth := 1
				for bDepth > 0 && bSc.next() {
					switch bSc.kind {
					case xmlStart, xmlSelfClose:
						if bDepth == 1 {
							if p.parseRPrChild(bSc, r) {
								got = true
								continue
							}
							got = true
						}
						if bSc.kind == xmlStart {
							bDepth++
						}
					case xmlEnd:
						bDepth--
					}
				}
				return got
			})
			return true
		}
	case "rStyle":
		r.styleID = sc.attrValue("val")
	case "rFonts":
		if v, ok := sc.attrString("ascii"); ok && v != "" {
			r.hasFontAscii = true
			r.fontAscii = v
		}
		if v, ok := sc.attrString("hAnsi"); ok && v != "" {
			r.hasFontHAnsi = true
			r.fontHAnsi = v
		}
		if v, ok := sc.attrString("eastAsia"); ok && v != "" {
			r.hasFontEA = true
			r.fontEA = v
		}
		if v, ok := sc.attrString("cs"); ok && v != "" {
			r.hasFontCS = true
			r.fontCS = v
		}
		if v, ok := sc.attrString("asciiTheme"); ok && v != "" {
			r.hasAsciiTheme = true
			r.asciiTheme = v
		}
		if v, ok := sc.attrString("hAnsiTheme"); ok && v != "" {
			r.hasHAnsiTheme = true
			r.hAnsiTheme = v
		}
		if v, ok := sc.attrString("eastAsiaTheme"); ok && v != "" {
			r.hasEATheme = true
			r.eaTheme = v
		}
		if v, ok := sc.attrString("cstheme"); ok && v != "" {
			r.hasCSTheme = true
			r.csTheme = v
		}
		if v, ok := sc.attrString("hint"); ok && v != "" {
			r.hint = v
		}
	case "lang":
		if v, ok := sc.attrString("val"); ok && v != "" {
			r.langVal = v
		}
		if v, ok := sc.attrString("eastAsia"); ok && v != "" {
			r.langEA = v
		}
		if v, ok := sc.attrString("bidi"); ok && v != "" {
			r.langBidi = v
		}
	case "sz":
		if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
			r.hasSize = true
			r.sizePt = halfPtToPt(v)
		}
	case "b":
		r.hasBold = true
		r.bold = docxParseOnOff(sc)
	case "i":
		r.hasItalic = true
		r.italic = docxParseOnOff(sc)
	case "u":
		style, on := docxNormalizeUnderlineStyle(sc.attrValue("val"))
		r.hasUnderline = true
		r.underline = on
		r.underlineStyle = style
		if c, ok := docxResolveWordColor(sc.attrValue("color"), sc.attrValue("themeColor"), sc.attrValue("themeTint"), sc.attrValue("themeShade"), p.theme); ok {
			r.hasUnderColor = true
			r.underlineColor = &c
		}
	case "strike":
		r.hasStrike = true
		r.strike = docxParseOnOff(sc)
	case "dstrike":
		r.hasDoubleStrike = true
		r.doubleStrike = docxParseOnOff(sc)
	case "em":
		r.hasEm = true
		r.emphasisMark = docxNormalizeEmphasisMark(sc.attrValue("val"))
	case "spacing":
		if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
			r.hasCharSpacing = true
			r.charSpacing = twipsToPt(v)
		}
	case "w":
		if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
			r.hasCharScaleX = true
			r.charScaleX = v / 100.0
		}
	case "kern":
		if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
			r.hasKern = true
			r.kern = halfPtToPt(v)
		}
	case "snapToGrid":
		r.hasSnapToGrid = true
		r.snapToGrid = docxParseOnOff(sc)
	case "fitText":
		if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v >= 0 {
			r.hasFitText = true
			r.fitText = twipsToPt(v)
			if id, ok2 := parseIntBytes(attrOrEmpty(sc, "id")); ok2 {
				r.fitTextID = int(id)
			}
		}
	case "position":
		if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
			r.hasPosition = true
			r.position = halfPtToPt(v)
		}
	case "caps":
		r.hasCaps = true
		r.caps = docxParseOnOff(sc)
	case "smallCaps":
		r.hasSmallCaps = true
		r.smallCaps = docxParseOnOff(sc)
	case "vanish":
		r.hasHidden = true
		r.hidden = docxParseOnOff(sc)
	case "webHidden":
		r.hasWebHidden = true
		r.webHidden = docxParseOnOff(sc)
	case "emboss":
		r.hasEmboss = true
		r.emboss = docxParseOnOff(sc)
	case "imprint":
		r.hasImprint = true
		r.imprint = docxParseOnOff(sc)
	case "ligatures":
		if v := strings.TrimSpace(sc.attrValue("val")); v != "" {
			r.hasLigatures = true
			r.ligatures = v
		}
	case "numForm":
		if v := strings.TrimSpace(sc.attrValue("val")); v != "" {
			r.hasNumForm = true
			r.numForm = v
		}
	case "numSpacing":
		if v := strings.TrimSpace(sc.attrValue("val")); v != "" {
			r.hasNumSpacing = true
			r.numSpacing = v
		}
	case "cntxtAlts":
		r.hasContextualAlts = true
		r.contextualAlts = docxParseOnOff(sc)
	case "stylisticSets":
		r.hasStylisticSets = true
		var mask uint32
		if sc.kind == xmlStart {
			sDepth := 1
			for sDepth > 0 && sc.next() {
				switch sc.kind {
				case xmlStart, xmlSelfClose:
					if sDepth == 1 && sc.isLocal("styleSet") {
						if id, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && id >= 1 && id <= 20 {
							if docxParseOnOff(sc) {
								mask |= 1 << uint(id-1)
							}
						}
					}
					if sc.kind == xmlStart {
						sDepth++
					}
				case xmlEnd:
					sDepth--
				}
			}
			r.stylisticSetMask = mask
			return true
		}
		r.stylisticSetMask = mask
	case "bdr":
		r.hasBorder = true
		r.border = docxParseBorderExt(sc, p.theme)
	case "vertAlign":
		r.hasVertAlign = true
		r.vertAlign = strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
	case "color":
		valAttr := strings.TrimSpace(sc.attrValue("val"))
		themeClr := strings.TrimSpace(sc.attrValue("themeColor"))
		themeTint := strings.TrimSpace(sc.attrValue("themeTint"))
		themeShade := strings.TrimSpace(sc.attrValue("themeShade"))
		if c, ok := docxResolveWordColor(valAttr, themeClr, themeTint, themeShade, p.theme); ok {
			r.hasColor = true
			r.colorAuto = false
			r.color = c
			r.themeColor = themeClr
			r.themeTint = themeTint
			r.themeShade = themeShade
		} else if strings.EqualFold(valAttr, "auto") && themeClr == "" {
			r.hasColor = true
			r.colorAuto = true
			r.color = gfxgo.Color{}
			r.themeColor = ""
			r.themeTint = ""
			r.themeShade = ""
		}
	case "highlight":
		name := strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
		if name == "none" {
			r.hasHighlight = true
			r.highlight = nil
		} else if rgb, ok := docxHighlightColors[name]; ok {
			c := rgb8Color(rgb[0], rgb[1], rgb[2])
			r.hasHighlight = true
			r.highlight = &c
		}
	case "shd":
		if c, pt, ok := docxParseShading(sc, p.theme); ok {
			r.hasShading = true
			r.shading = c
			r.shadingPaint = pt
		}
	case "rtl":
		r.hasRTL = true
		r.rtl = docxParseOnOff(sc)
	case "outline":
		r.hasOutline = true
		r.outline = docxParseOnOff(sc)
	case "eastAsianLayout":
		r.hasEALayout = true
		if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
			r.eaLayoutID = int(v)
		}
		if v, ok := sc.attrString("vert"); ok {
			r.eaVert = parseXMLBoolAttr(v)
		}
		if v, ok := sc.attrString("vertCompress"); ok {
			r.eaVertCompress = parseXMLBoolAttr(v)
		}
		if v, ok := sc.attrString("combine"); ok {
			r.eaCombine = parseXMLBoolAttr(v)
		}
		if v, ok := sc.attrString("combineBrackets"); ok {
			r.eaCombineBrackets = strings.ToLower(strings.TrimSpace(v))
		}
	case "ins", "del", "moveFrom", "moveTo":
		r.markRev = docxParseRevisionAttr(sc, string(sc.local))
	case "rPrChange":
		rev := docxParseRevisionAttr(sc, "rPrChange")
		if sc.kind == xmlStart {
			cDepth := 1
			for cDepth > 0 && sc.next() {
				switch sc.kind {
				case xmlStart, xmlSelfClose:
					if cDepth == 1 && sc.isLocal("rPr") {
						var prevR docxRPr
						if sc.kind == xmlStart {
							prevR = p.parseRPr(sc)
							prevR.rPrChange = nil
						}
						wr := p.exportStyleRPr(prevR)
						if wr == nil {
							wr = &WordRun{}
						}
						wr.StyleID = prevR.styleID
						rev.PrevRun = wr
						if sc.kind == xmlStart {
							continue
						}
					}
					if sc.kind == xmlStart {
						cDepth++
					}
				case xmlEnd:
					cDepth--
				}
			}
			r.rPrChange = rev
			return true
		}
		r.rPrChange = rev
	case "shadow":
		_, hasBlur := sc.attr("blurRad")
		_, hasDist := sc.attr("dist")
		_, hasDir := sc.attr("dir")
		_, hasAlgn := sc.attr("algn")
		if hasBlur || hasDist || hasDir || hasAlgn || sc.kind == xmlStart {
			se := &SceneEffect{Color: gfxgo.Color{R: 0, G: 0, B: 0, A: 0.4}, ScaleX: 1, ScaleY: 1, Align: sc.attrValue("algn")}
			if v, ok := parseFloatBytes(attrOrEmpty(sc, "blurRad")); ok && v > 0 {
				se.Blur = emuToPt(v)
			}
			if v, ok := parseFloatBytes(attrOrEmpty(sc, "dist")); ok && v >= 0 {
				se.Dist = emuToPt(v)
			}
			if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "dir")); ok {
				se.Dir = v
			}
			if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sx")); ok && v != 0 {
				se.ScaleX = v
			}
			if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sy")); ok && v != 0 {
				se.ScaleY = v
			}
			if sc.kind == xmlStart {
				cs := scanChildDMLColor(sc)
				if c, ok := p.theme.resolveColor(cs, nil, nil); ok {
					se.Color = c
				}
			}
			if r.textEffects == nil {
				r.textEffects = &SceneEffects{}
			}
			r.textEffects.OuterShadow = se
			r.hasTextEffects = true
			return sc.kind == xmlStart
		}
		r.hasShadow = true
		r.shadow = docxParseOnOff(sc)
	case "glow":
		ge := &SceneEffect{Color: gfxgo.Color{R: 1, G: 0.85, B: 0, A: 0.5}}
		if v, ok := parseFloatBytes(attrOrEmpty(sc, "rad")); ok && v > 0 {
			ge.Radius = emuToPt(v)
		}
		if sc.kind == xmlStart {
			cs := scanChildDMLColor(sc)
			if c, ok := p.theme.resolveColor(cs, nil, nil); ok {
				ge.Color = c
			}
		}
		if r.textEffects == nil {
			r.textEffects = &SceneEffects{}
		}
		r.textEffects.Glow = ge
		r.hasTextEffects = true
		return sc.kind == xmlStart
	case "reflection":
		re := &SceneEffect{StartAlpha: 0.5, EndAlpha: 0, FadeDir: 90, ScaleY: -1}
		if v, ok := parseFloatBytes(attrOrEmpty(sc, "blurRad")); ok && v > 0 {
			re.Blur = emuToPt(v)
		}
		if v, ok := parseFloatBytes(attrOrEmpty(sc, "dist")); ok && v >= 0 {
			re.Dist = emuToPt(v)
		}
		if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "dir")); ok {
			re.Dir = v
		}
		if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "stA")); ok {
			re.StartAlpha = clamp01(v)
		}
		if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "endA")); ok {
			re.EndAlpha = clamp01(v)
		}
		if v, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "fadeDir")); ok {
			re.FadeDir = v
		}
		if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "sy")); ok && v != 0 {
			re.ScaleY = v
		}
		if sc.kind == xmlStart {
			sc.skipElement()
		}
		if r.textEffects == nil {
			r.textEffects = &SceneEffects{}
		}
		r.textEffects.Reflection = re
		r.hasTextEffects = true
		return sc.kind == xmlStart
	case "textFill":
		if sc.kind == xmlStart {
			fDepth := 1
			for fDepth > 0 && sc.next() {
				switch sc.kind {
				case xmlStart, xmlSelfClose:
					if fDepth == 1 && isDMLFillTag(sc.local) {
						f := scanDMLFill(sc)
						sp := dmlFillToScenePaint(f, gfxgo.RectXYWH(0, 0, 100, 20), p.theme, nil, nil)
						if sp.Kind != ScenePaintNone {
							r.hasTextFill = true
							r.textFill = &sp
						}
						continue
					}
					if sc.kind == xmlStart {
						fDepth++
					}
				case xmlEnd:
					fDepth--
				}
			}
			return true
		}
	case "textOutline":
		if sc.kind == xmlStart {
			st := scanDMLStroke(sc)
			if ss := dmlStrokeToSceneStroke(st, gfxgo.RectXYWH(0, 0, 100, 20), p.theme, nil, nil); ss != nil {
				r.hasTextStroke = true
				r.textStroke = ss
			}
			return true
		}
	}
	return false
}

// parsePPr 解析<w:pPr>段落完整属性并在遇到<w:sectPr>时输出节定义
// 入参: sc XML扫描器, sectOut 输出分节规格二级指针
// 返回: docxPPr 段落属性
func (p *docxParser) parsePPr(sc *xmlScanner, sectOut **docxSectSpec) docxPPr {
	var pp docxPPr
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "pStyle":
					pp.styleID = sc.attrValue("val")
				case "outlineLvl":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						pp.hasOutlineLvl = true
						pp.outlineLvl = int(v)
					}
				case "jc":
					val := strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
					switch val {
					case "start":
						val = "left"
					case "end":
						val = "right"
					}
					if val != "" {
						pp.hasAlign = true
						pp.align = val
					}
				case "textAlignment":
					if val := strings.ToLower(strings.TrimSpace(sc.attrValue("val"))); val != "" {
						pp.hasTextAlign = true
						pp.textAlign = val
					}
				case "spacing":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "before")); ok {
						pp.hasSpaceBefore = true
						pp.spaceBefore = twipsToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "beforeLines")); ok {
						pp.hasSpaceBeforeLines = true
						pp.spaceBeforeLines = v / 100.0
					}
					if v, ok := sc.attrString("beforeAutospacing"); ok {
						pp.hasBeforeAutoSpacing = true
						pp.beforeAutoSpacing = parseXMLBoolAttr(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "after")); ok {
						pp.hasSpaceAfter = true
						pp.spaceAfter = twipsToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "afterLines")); ok {
						pp.hasSpaceAfterLines = true
						pp.spaceAfterLines = v / 100.0
					}
					if v, ok := sc.attrString("afterAutospacing"); ok {
						pp.hasAfterAutoSpacing = true
						pp.afterAutoSpacing = parseXMLBoolAttr(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "line")); ok && v > 0 {
						rule := strings.TrimSpace(sc.attrValue("lineRule"))
						pp.hasLine = true
						if strings.EqualFold(rule, "exact") {
							pp.lineRule = "exact"
							pp.lineSpacing = twipsToPt(v)
						} else if strings.EqualFold(rule, "atLeast") {
							pp.lineRule = "atLeast"
							pp.lineSpacing = twipsToPt(v)
						} else {
							pp.lineRule = "auto"
							pp.lineSpacing = v / 240.0
						}
					}
				case "ind":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "left")); ok {
						pp.hasIndentLeft = true
						pp.indentLeft = twipsToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "start")); ok {
						pp.hasIndentStart = true
						pp.indentStart = twipsToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "leftChars")); ok {
						pp.hasIndentLeftChars = true
						pp.indentLeftChars = v / 100.0
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "startChars")); ok {
						pp.hasIndentStartChars = true
						pp.indentStartChars = v / 100.0
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "right")); ok {
						pp.hasIndentRight = true
						pp.indentRight = twipsToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "end")); ok {
						pp.hasIndentEnd = true
						pp.indentEnd = twipsToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "rightChars")); ok {
						pp.hasIndentRightChars = true
						pp.indentRightChars = v / 100.0
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "endChars")); ok {
						pp.hasIndentEndChars = true
						pp.indentEndChars = v / 100.0
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "firstLine")); ok {
						pp.hasFirstLine = true
						pp.firstLine = twipsToPt(v)
					} else if v, ok := parseFloatBytes(attrOrEmpty(sc, "hanging")); ok {
						pp.hasFirstLine = true
						pp.firstLine = -twipsToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "firstLineChars")); ok {
						pp.hasFirstLineChars = true
						pp.firstLineChars = v / 100.0
					} else if v, ok := parseFloatBytes(attrOrEmpty(sc, "hangingChars")); ok {
						pp.hasHangingChars = true
						pp.hangingChars = v / 100.0
					}
				case "mirrorIndents":
					pp.hasMirrorIndents = true
					pp.mirrorIndents = docxParseOnOff(sc)
				case "adjustRightInd":
					pp.hasAdjustRightIndent = true
					pp.adjustRightIndent = docxParseOnOff(sc)
				case "collapsed":
					pp.hasCollapsed = true
					pp.collapsed = docxParseOnOff(sc)
				case "keepNext":
					pp.hasKeepNext = true
					pp.keepNext = docxParseOnOff(sc)
				case "keepLines":
					pp.hasKeepLines = true
					pp.keepLines = docxParseOnOff(sc)
				case "pageBreakBefore":
					pp.hasPageBreakBefore = true
					pp.pageBreakBefore = docxParseOnOff(sc)
				case "suppressLineNumbers":
					pp.hasSuppressLineNums = true
					pp.suppressLineNums = docxParseOnOff(sc)
				case "suppressAutoHyphens":
					pp.hasSuppressAutoHyph = true
					pp.suppressAutoHyph = docxParseOnOff(sc)
				case "textboxTightWrap":
					if v := strings.TrimSpace(sc.attrValue("val")); v != "" {
						pp.hasTextBoxTightWrap = true
						pp.textBoxTightWrap = v
					}
				case "contextualSpacing":
					pp.hasContextualSpacing = true
					pp.contextualSpacing = docxParseOnOff(sc)
				case "widowControl":
					pp.hasWidowControl = true
					pp.widowControl = docxParseOnOff(sc)
				case "snapToGrid":
					pp.hasSnapToGrid = true
					pp.snapToGrid = docxParseOnOff(sc)
				case "bidi":
					pp.hasBidi = true
					pp.bidi = docxParseOnOff(sc)
				case "kinsoku":
					pp.hasKinsoku = true
					pp.kinsoku = docxParseOnOff(sc)
				case "wordWrap":
					pp.hasWordWrap = true
					pp.wordWrap = docxParseOnOff(sc)
				case "autoSpaceDE":
					pp.hasAutoSpaceDE = true
					pp.autoSpaceDE = docxParseOnOff(sc)
				case "autoSpaceDN":
					pp.hasAutoSpaceDN = true
					pp.autoSpaceDN = docxParseOnOff(sc)
				case "overflowPunct":
					pp.hasOverflowPunct = true
					pp.overflowPunct = docxParseOnOff(sc)
				case "topLinePunct":
					pp.hasTopLinePunct = true
					pp.topLinePunct = docxParseOnOff(sc)
				case "divId":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						pp.hasDivID = true
						pp.divID = int(v)
					}
				case "tabs":
					if sc.kind == xmlStart {
						pp.tabs = docxMergeTabs(pp.tabs, p.parseTabs(sc))
						continue
					}
				case "framePr":
					if dc := strings.ToLower(strings.TrimSpace(sc.attrValue("dropCap"))); dc == "drop" || dc == "margin" {
						lines := 3
						if v, ok := parseIntBytes(attrOrEmpty(sc, "lines")); ok && v > 0 {
							lines = int(v)
						}
						hsp := 0.0
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "hSpace")); ok && v > 0 {
							hsp = twipsToPt(v)
						}
						pp.dropCap = &WordDropCap{Type: dc, Lines: lines, HSpace: hsp}
					} else {
						fr := &WordFrame{
							HeightRule: strings.TrimSpace(sc.attrValue("hRule")),
							AlignX:     strings.TrimSpace(sc.attrValue("xAlign")),
							AlignY:     strings.TrimSpace(sc.attrValue("yAlign")),
							HAnchor:    strings.TrimSpace(sc.attrValue("hAnchor")),
							VAnchor:    strings.TrimSpace(sc.attrValue("vAnchor")),
							Wrap:       strings.TrimSpace(sc.attrValue("wrap")),
						}
						hasFrame := fr.HeightRule != "" || fr.AlignX != "" || fr.AlignY != "" || fr.HAnchor != "" || fr.VAnchor != "" || fr.Wrap != ""
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "w")); ok && v >= 0 {
							fr.Width = twipsToPt(v)
							hasFrame = true
						}
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "h")); ok && v >= 0 {
							fr.Height = twipsToPt(v)
							hasFrame = true
						}
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "x")); ok {
							fr.X = twipsToPt(v)
							fr.HasX = true
							hasFrame = true
						}
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "y")); ok {
							fr.Y = twipsToPt(v)
							fr.HasY = true
							hasFrame = true
						}
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "hSpace")); ok && v >= 0 {
							fr.HSpace = twipsToPt(v)
							hasFrame = true
						}
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "vSpace")); ok && v >= 0 {
							fr.VSpace = twipsToPt(v)
							hasFrame = true
						}
						if v, ok := sc.attrString("anchorLock"); ok {
							fr.LockAnchor = parseXMLBoolAttr(v)
							hasFrame = true
						}
						if hasFrame {
							pp.frame = fr
						}
					}
				case "shd":
					if c, pt, ok := docxParseShading(sc, p.theme); ok {
						pp.hasShading = true
						pp.shading = c
						pp.shadingPaint = pt
					}
				case "pBdr":
					if sc.kind == xmlStart {
						p.parsePBdr(sc, &pp)
						continue
					}
				case "numPr":
					if sc.kind == xmlStart {
						p.parseNumPr(sc, &pp)
						continue
					}
				case "rPr":
					if sc.kind == xmlStart {
						pp.hasRPr = true
						docxMergeRPr(&pp.rPr, p.parseRPr(sc))
						continue
					}
				case "pPrChange":
					rev := docxParseRevisionAttr(sc, "pPrChange")
					if sc.kind == xmlStart {
						cDepth := 1
						for cDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if cDepth == 1 && sc.isLocal("pPr") {
									var prevP docxPPr
									if sc.kind == xmlStart {
										prevP = p.parsePPr(sc, nil)
										prevP.pPrChange = nil
									}
									wp := p.exportStylePPr(prevP)
									if wp == nil {
										wp = &WordParagraph{}
									}
									wp.StyleID = prevP.styleID
									rev.PrevParagraph = wp
									if sc.kind == xmlStart {
										continue
									}
								}
								if sc.kind == xmlStart {
									cDepth++
								}
							case xmlEnd:
								cDepth--
							}
						}
						pp.pPrChange = rev
						continue
					}
					pp.pPrChange = rev
				case "sectPr":
					if sc.kind == xmlStart {
						sp := p.parseSectPr(sc)
						if sectOut != nil {
							*sectOut = &sp
						}
						continue
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return pp
}

// parseTabs 解析<w:tabs>中的所有自定义制表位定义
// 入参: sc XML扫描器
// 返回: []WordTabStop 制表位切片
func (p *docxParser) parseTabs(sc *xmlScanner) []WordTabStop {
	var tabs []WordTabStop
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("tab") {
				val := strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
				if pos, ok := parseFloatBytes(attrOrEmpty(sc, "pos")); ok {
					if val == "" {
						val = "left"
					}
					if val == "start" {
						val = "left"
					} else if val == "end" {
						val = "right"
					}
					tabs = append(tabs, WordTabStop{
						Pos:    twipsToPt(pos),
						Align:  val,
						Leader: strings.TrimSpace(sc.attrValue("leader")),
					})
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return tabs
}

// parseNumPr 解析<w:numPr>中的numId与ilvl
// 入参: sc XML扫描器, pp 目标段落属性指针
func (p *docxParser) parseNumPr(sc *xmlScanner, pp *docxPPr) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "numId":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						pp.hasNum = true
						pp.numID = int(v)
					}
				case "ilvl":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
						pp.hasIlvl = true
						pp.ilvl = int(v)
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// parsePBdr 解析段落边框容器<w:pBdr>（包含四边及段间between边框）
// 入参: sc XML扫描器, pp 目标段落属性指针
func (p *docxParser) parsePBdr(sc *xmlScanner, pp *docxPPr) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "top":
					pp.borders[0] = docxParseBorderExt(sc, p.theme)
				case "right", "end":
					pp.borders[1] = docxParseBorderExt(sc, p.theme)
				case "bottom":
					pp.borders[2] = docxParseBorderExt(sc, p.theme)
				case "left", "start":
					pp.borders[3] = docxParseBorderExt(sc, p.theme)
				case "between":
					pp.borderBetween = docxParseBorderExt(sc, p.theme)
				case "bar":
					pp.borderBar = docxParseBorderExt(sc, p.theme)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// parseBorders4 解析四边边框容器（pgBorders，顺时针TRBL）
// 入参: sc XML扫描器, out 四边边框规格数组指针
func (p *docxParser) parseBorders4(sc *xmlScanner, out *[4]docxBorderSpec) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "top":
					out[0] = docxParseBorderExt(sc, p.theme)
				case "right", "end":
					out[1] = docxParseBorderExt(sc, p.theme)
				case "bottom":
					out[2] = docxParseBorderExt(sc, p.theme)
				case "left", "start":
					out[3] = docxParseBorderExt(sc, p.theme)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// parseTcBorders 解析单元格边框容器（含tl2br与tr2bl两条斜线）
// 入参: sc XML扫描器, tc 目标单元格属性指针
func (p *docxParser) parseTcBorders(sc *xmlScanner, tc *docxTcPr) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "top":
					tc.borders[0] = docxParseBorderExt(sc, p.theme)
				case "right", "end":
					tc.borders[1] = docxParseBorderExt(sc, p.theme)
				case "bottom":
					tc.borders[2] = docxParseBorderExt(sc, p.theme)
				case "left", "start":
					tc.borders[3] = docxParseBorderExt(sc, p.theme)
				case "insideH":
					tc.insideH = docxParseBorderExt(sc, p.theme)
				case "insideV":
					tc.insideV = docxParseBorderExt(sc, p.theme)
				case "tl2br":
					tc.diagTL2BR = docxParseBorderExt(sc, p.theme)
				case "tr2bl":
					tc.diagTR2BL = docxParseBorderExt(sc, p.theme)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// parseBorders6 解析六边表格边框容器（tblBorders：上右下左内横内竖）
// 入参: sc XML扫描器, out 六边边框规格数组指针
func (p *docxParser) parseBorders6(sc *xmlScanner, out *[6]docxBorderSpec) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "top":
					out[0] = docxParseBorderExt(sc, p.theme)
				case "right", "end":
					out[1] = docxParseBorderExt(sc, p.theme)
				case "bottom":
					out[2] = docxParseBorderExt(sc, p.theme)
				case "left", "start":
					out[3] = docxParseBorderExt(sc, p.theme)
				case "insideH":
					out[4] = docxParseBorderExt(sc, p.theme)
				case "insideV":
					out[5] = docxParseBorderExt(sc, p.theme)
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// parseCellMargins 解析单元格或表格默认四边内边距（顺时针TRBL）
// 入参: sc XML扫描器, has 四边存在标志数组指针, val 四边内边距数组指针
func (p *docxParser) parseCellMargins(sc *xmlScanner, has *[4]bool, val *[4]float64) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				w, typ, ok := docxParseTblW(sc)
				if ok && (typ == "dxa" || typ == "") {
					switch string(sc.local) {
					case "top":
						has[0], val[0] = true, w
					case "right", "end":
						has[1], val[1] = true, w
					case "bottom":
						has[2], val[2] = true, w
					case "left", "start":
						has[3], val[3] = true, w
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// parseTblPr 解析<w:tblPr>表格级样式、网格、间距、带大小与浮动表格定位属性
// 入参: sc XML扫描器
// 返回: docxTblPr 表格属性
func (p *docxParser) parseTblPr(sc *xmlScanner) docxTblPr {
	var tp docxTblPr
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "tblStyle":
					tp.styleID = sc.attrValue("val")
				case "tblCaption":
					tp.caption = sc.attrValue("val")
				case "tblDescription":
					tp.description = sc.attrValue("val")
				case "tblStyleRowBandSize":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						tp.rowBandSize = int(v)
					}
				case "tblStyleColBandSize":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						tp.colBandSize = int(v)
					}
				case "jc":
					val := strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
					if val == "start" {
						val = "left"
					} else if val == "end" {
						val = "right"
					}
					if val != "" {
						tp.hasAlign = true
						tp.align = val
					}
				case "tblInd":
					if w, typ, ok := docxParseTblW(sc); ok && typ == "dxa" {
						tp.hasIndent = true
						tp.indent = w
					}
				case "tblW":
					if w, typ, ok := docxParseTblW(sc); ok {
						tp.hasWidth = true
						tp.width = w
						tp.widthType = typ
					}
				case "tblCellSpacing":
					if w, typ, ok := docxParseTblW(sc); ok && typ == "dxa" {
						tp.hasCellSpacing = true
						tp.cellSpacing = w
					}
				case "tblpPr":
					tf := &WordTableFloat{
						HorzAnchor: sc.attrValue("horzAnchor"),
						VertAnchor: sc.attrValue("vertAnchor"),
						AlignH:     sc.attrValue("tblpXSpec"),
						AlignV:     sc.attrValue("tblpYSpec"),
						Overlap:    tp.overlap,
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "tblpX")); ok {
						tf.X = twipsToPt(v)
						tf.HasX = true
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "tblpY")); ok {
						tf.Y = twipsToPt(v)
						tf.HasY = true
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "leftFromText")); ok {
						tf.LeftFromText = twipsToPt(v)
						tf.HasLeftFromText = true
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "rightFromText")); ok {
						tf.RightFromText = twipsToPt(v)
						tf.HasRightFromText = true
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "topFromText")); ok {
						tf.TopFromText = twipsToPt(v)
						tf.HasTopFromText = true
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "bottomFromText")); ok {
						tf.BottomFromText = twipsToPt(v)
						tf.HasBottomFromText = true
					}
					tp.floating = tf
				case "tblOverlap":
					tp.overlap = strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
					if tp.floating != nil {
						tp.floating.Overlap = tp.overlap
					}
				case "tblBorders":
					if sc.kind == xmlStart {
						p.parseBorders6(sc, &tp.borders)
						continue
					}
				case "tblCellMar":
					if sc.kind == xmlStart {
						p.parseCellMargins(sc, &tp.hasCellMar, &tp.cellMar)
						continue
					}
				case "tblLook":
					tp.hasLook = true
					if hexVal, ok := sc.attrString("val"); ok && hexVal != "" {
						if bits, err := strconv.ParseUint(hexVal, 16, 16); err == nil {
							tp.look.firstRow = (bits & 0x0020) != 0
							tp.look.lastRow = (bits & 0x0040) != 0
							tp.look.firstColumn = (bits & 0x0080) != 0
							tp.look.lastColumn = (bits & 0x0100) != 0
							tp.look.noHBand = (bits & 0x0200) != 0
							tp.look.noVBand = (bits & 0x0400) != 0
						}
					}
					if v, ok := sc.attrString("firstRow"); ok {
						tp.look.firstRow = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("lastRow"); ok {
						tp.look.lastRow = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("firstColumn"); ok {
						tp.look.firstColumn = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("lastColumn"); ok {
						tp.look.lastColumn = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("noHBand"); ok {
						tp.look.noHBand = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("noVBand"); ok {
						tp.look.noVBand = parseXMLBoolAttr(v)
					}
				case "tblLayout":
					tp.hasLayoutFixed = true
					tp.layoutFixed = strings.EqualFold(sc.attrValue("type"), "fixed")
				case "bidiVisual":
					tp.hasBidiVisual = true
					tp.bidiVisual = docxParseOnOff(sc)
				case "shd":
					if c, pt, ok := docxParseShading(sc, p.theme); ok {
						tp.hasShading = true
						tp.shading = c
						tp.shadingPaint = pt
					}
				case "tblPrChange":
					rev := docxParseRevisionAttr(sc, "tblPrChange")
					if sc.kind == xmlStart {
						cDepth := 1
						for cDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if cDepth == 1 && sc.isLocal("tblPr") {
									var prevT docxTblPr
									if sc.kind == xmlStart {
										prevT = p.parseTblPr(sc)
										prevT.tblPrChange = nil
									}
									wt := p.exportStyleTblPr(prevT)
									if wt == nil {
										wt = &WordTable{}
									}
									wt.StyleID = prevT.styleID
									wt.Floating = prevT.floating
									rev.PrevTable = wt
									if sc.kind == xmlStart {
										continue
									}
								}
								if sc.kind == xmlStart {
									cDepth++
								}
							case xmlEnd:
								cDepth--
							}
						}
						tp.tblPrChange = rev
						continue
					}
					tp.tblPrChange = rev
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return tp
}

// parseTcPr 解析<w:tcPr>单元格属性（含斜线、竖排、不折行与精确零边距）
// 入参: sc XML扫描器
// 返回: docxTcPr 单元格属性
func (p *docxParser) parseTcPr(sc *xmlScanner) docxTcPr {
	var tc docxTcPr
	if p.parseDepth >= docxMaxParseDepth {
		sc.skipElement()
		return tc
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "tcW":
					if w, typ, ok := docxParseTblW(sc); ok {
						tc.hasWidth = true
						tc.width = w
						tc.widthType = typ
					}
				case "gridSpan":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						tc.hasSpan = true
						tc.gridSpan = docxClampGridCount(int(v), docxMaxTableGridCols)
					}
				case "vMerge":
					tc.hasVMerge = true
					val := strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
					if val == "restart" {
						tc.vMerge = "restart"
					} else {
						tc.vMerge = "continue"
					}
				case "vAlign":
					tc.hasVAlign = true
					tc.vAlign = strings.ToLower(strings.TrimSpace(sc.attrValue("val")))
				case "shd":
					if c, pt, ok := docxParseShading(sc, p.theme); ok {
						tc.hasShading = true
						tc.shading = c
						tc.shadingPaint = pt
					}
				case "cnfStyle":
					if bits, ok := docxParseCnfStyle(sc); ok {
						tc.hasCnf = true
						tc.cnf = bits
					}
				case "tcBorders":
					if sc.kind == xmlStart {
						p.parseTcBorders(sc, &tc)
						continue
					}
				case "tcMar":
					if sc.kind == xmlStart {
						p.parseCellMargins(sc, &tc.hasMar, &tc.mar)
						continue
					}
				case "textDirection":
					if v := strings.TrimSpace(sc.attrValue("val")); v != "" {
						tc.hasTextDir = true
						tc.textDirection = v
					}
				case "noWrap":
					tc.hasNoWrap = true
					tc.noWrap = docxParseOnOff(sc)
				case "tcFitText":
					tc.hasFitText = true
					tc.fitText = docxParseOnOff(sc)
				case "hideMark":
					tc.hasHideMark = true
					tc.hideMark = docxParseOnOff(sc)
				case "cellIns", "cellDel", "cellMerge":
					rev := docxParseRevisionAttr(sc, string(sc.local))
					if strings.EqualFold(string(sc.local), "cellMerge") {
						rev.VMerge = strings.TrimSpace(sc.attrValue("vMerge"))
						rev.VMergeOrig = strings.TrimSpace(sc.attrValue("vMergeOrig"))
					}
					tc.cellRev = rev
				case "tcPrChange":
					rev := docxParseRevisionAttr(sc, "tcPrChange")
					if sc.kind == xmlStart {
						cDepth := 1
						for cDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if cDepth == 1 && sc.isLocal("tcPr") {
									var prevC docxTcPr
									if sc.kind == xmlStart {
										prevC = p.parseTcPr(sc)
										prevC.tcPrChange = nil
									}
									wc := p.exportStyleTcPr(prevC)
									if wc == nil {
										wc = &WordTableCell{}
									}
									if prevC.hasWidth {
										if prevC.widthType == "pct" {
											wc.WidthPct = prevC.width
										} else if prevC.widthType == "dxa" {
											wc.Width = prevC.width
										}
									}
									wc.TextDirection = prevC.textDirection
									wc.NoWrap = prevC.noWrap
									if prevC.diagTL2BR.set && !prevC.diagTL2BR.none {
										wc.DiagTLBR = prevC.diagTL2BR.stroke
										wc.DiagTLBRStyle = prevC.diagTL2BR.style
									}
									if prevC.diagTR2BL.set && !prevC.diagTR2BL.none {
										wc.DiagBLTR = prevC.diagTR2BL.stroke
										wc.DiagBLTRStyle = prevC.diagTR2BL.style
									}
									rev.PrevCell = wc
									if sc.kind == xmlStart {
										continue
									}
								}
								if sc.kind == xmlStart {
									cDepth++
								}
							case xmlEnd:
								cDepth--
							}
						}
						tc.tcPrChange = rev
						continue
					}
					tc.tcPrChange = rev
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return tc
}

// parseSectPr 解析<w:sectPr>节页面几何、装订线、分栏、分节类型、页码、页面边框、网格与页眉页脚引用
// 入参: sc XML扫描器
// 返回: docxSectSpec 文档节规格
func (p *docxParser) parseSectPr(sc *xmlScanner) docxSectSpec {
	sp := docxDefaultSectSpec()
	sp.gutterTop = p.gutterAtTop
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "type":
					sp.sectionType = strings.TrimSpace(sc.attrValue("val"))
				case "pgSz":
					if w, ok := parseFloatBytes(attrOrEmpty(sc, "w")); ok && w > 0 {
						sp.pageWidth = twipsToPt(w)
					}
					if h, ok := parseFloatBytes(attrOrEmpty(sc, "h")); ok && h > 0 {
						sp.pageHeight = twipsToPt(h)
					}
					if strings.EqualFold(sc.attrValue("orient"), "landscape") {
						sp.landscape = true
					}
					if c, ok := parseIntBytes(attrOrEmpty(sc, "code")); ok && c > 0 {
						sp.paperCode = int(c)
					}
				case "rtlGutter":
					sp.rtlGutter = docxParseOnOff(sc)
				case "formProt":
					sp.formProt = docxParseOnOff(sc)
				case "pgMar":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "top")); ok {
						sp.marginTop = twipsToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "bottom")); ok {
						sp.marginBottom = twipsToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "left")); ok {
						sp.marginLeft = math.Abs(twipsToPt(v))
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "right")); ok {
						sp.marginRight = math.Abs(twipsToPt(v))
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "header")); ok {
						sp.headerDist = math.Abs(twipsToPt(v))
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "footer")); ok {
						sp.footerDist = math.Abs(twipsToPt(v))
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "gutter")); ok && v > 0 {
						sp.gutter = twipsToPt(v)
					}
				case "lnNumType":
					ln := &WordLineNumbering{CountBy: 1, Start: 1, Restart: "newPage"}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "countBy")); ok && v > 0 {
						ln.CountBy = int(v)
					}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "start")); ok && v >= 0 {
						ln.Start = int(v) + 1
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "distance")); ok && v >= 0 {
						ln.Distance = twipsToPt(v)
					}
					if v := strings.TrimSpace(sc.attrValue("restart")); v != "" {
						ln.Restart = v
					}
					sp.lineNumbers = ln
				case "pgNumType":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "start")); ok {
						sp.pageNumStart = int(v)
						sp.hasPageNumStart = true
					}
					if f := strings.TrimSpace(sc.attrValue("fmt")); f != "" {
						sp.pageNumFormat = f
					}
					if cs, ok := parseIntBytes(attrOrEmpty(sc, "chapStyle")); ok && cs >= 1 && cs <= 9 {
						sp.pageNumChapStyle = int(cs)
					}
					if sep := strings.TrimSpace(sc.attrValue("chapSep")); sep != "" {
						sp.pageNumChapSep = sep
					}
				case "cols":
					cols := &WordColumns{
						Count:      1,
						Space:      36.0,
						EqualWidth: true,
					}
					if v, ok := parseIntBytes(attrOrEmpty(sc, "num")); ok && v > 0 {
						cols.Count = int(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "space")); ok && v >= 0 {
						cols.Space = twipsToPt(v)
					}
					if v, ok := sc.attrString("equalWidth"); ok {
						cols.EqualWidth = parseXMLBoolAttr(v)
					}
					if v, ok := sc.attrString("sep"); ok {
						cols.Sep = parseXMLBoolAttr(v)
					}
					if sc.kind == xmlStart {
						cDepth := 1
						for cDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if cDepth == 1 && sc.isLocal("col") {
									wc := WordColumn{}
									if wv, ok := parseFloatBytes(attrOrEmpty(sc, "w")); ok && wv > 0 {
										wc.Width = twipsToPt(wv)
									}
									if sv, ok := parseFloatBytes(attrOrEmpty(sc, "space")); ok && sv >= 0 {
										wc.Space = twipsToPt(sv)
									}
									cols.Cols = append(cols.Cols, wc)
								}
								if sc.kind == xmlStart {
									cDepth++
								}
							case xmlEnd:
								cDepth--
							}
						}
						if len(cols.Cols) > cols.Count {
							cols.Count = len(cols.Cols)
						}
						sp.columns = cols
						continue
					}
					sp.columns = cols
				case "pgBorders":
					pgb := &WordPageBorders{
						OffsetFrom: sc.attrValue("offsetFrom"),
						ZOrder:     sc.attrValue("zOrder"),
						Display:    sc.attrValue("display"),
					}
					if sc.kind == xmlStart {
						var specs [4]docxBorderSpec
						p.parseBorders4(sc, &specs)
						for i := 0; i < 4; i++ {
							if specs[i].set && !specs[i].none {
								pgb.Borders[i] = specs[i].stroke
								pgb.Space[i] = specs[i].space
								pgb.Styles[i] = specs[i].style
								pgb.Art[i] = specs[i].art
								pgb.ArtSize[i] = specs[i].artSize
								pgb.Shadow[i] = specs[i].shadow
							}
						}
						sp.pageBorders = pgb
						continue
					}
				case "docGrid":
					dg := &WordDocGrid{Type: sc.attrValue("type")}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "linePitch")); ok && v > 0 {
						dg.LinePitch = twipsToPt(v)
					}
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "charSpace")); ok {
						dg.CharSpace = v / 4096.0
					}
					sp.docGrid = dg
				case "textDirection":
					sp.textDirection = strings.TrimSpace(sc.attrValue("val"))
				case "vAlign":
					sp.verticalAlign = strings.TrimSpace(sc.attrValue("val"))
				case "bidi":
					sp.bidi = docxParseOnOff(sc)
				case "titlePg":
					sp.differentFirst = docxParseOnOff(sc)
				case "footnotePr":
					if sc.kind == xmlStart {
						sp.footnoteProps = docxParseNoteProps(sc)
						continue
					}
				case "endnotePr":
					if sc.kind == xmlStart {
						sp.endnoteProps = docxParseNoteProps(sc)
						continue
					}
				case "noEndnote":
					sp.noEndnote = docxParseOnOff(sc)
				case "headerReference":
					rid := sc.attrValue("r:id")
					if rid == "" {
						rid = sc.attrValue("id")
					}
					switch strings.ToLower(sc.attrValue("type")) {
					case "first":
						sp.firstHeaderRID = rid
					case "even":
						sp.evenHeaderRID = rid
					default:
						sp.headerRID = rid
					}
				case "sectPrChange":
					rev := docxParseRevisionAttr(sc, "sectPrChange")
					if sc.kind == xmlStart {
						cDepth := 1
						for cDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if cDepth == 1 && sc.isLocal("sectPr") {
									var prevSp docxSectSpec
									if sc.kind == xmlStart {
										prevSp = p.parseSectPr(sc)
										prevSp.sectPrChange = nil
									} else {
										prevSp = p.parseSectPr(newXMLScanner([]byte("<w:sectPr/>")))
									}
									prevSec := p.buildSection(prevSp, nil, nil)
									prevSec.Revision = nil
									rev.PrevSection = prevSec
									if sc.kind == xmlStart {
										continue
									}
								}
								if sc.kind == xmlStart {
									cDepth++
								}
							case xmlEnd:
								cDepth--
							}
						}
						sp.sectPrChange = rev
						continue
					}
					sp.sectPrChange = rev
				case "footerReference":
					rid := sc.attrValue("r:id")
					if rid == "" {
						rid = sc.attrValue("id")
					}
					switch strings.ToLower(sc.attrValue("type")) {
					case "first":
						sp.firstFooterRID = rid
					case "even":
						sp.evenFooterRID = rid
					default:
						sp.footerRID = rid
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return sp
}

// buildSection 将节规格、块流与前节页眉页脚继承组装为WordSection指针
// 入参: sp 文档节规格, blocks 节内块列表, prev 前一节指针
// 返回: *WordSection 组装后的文档节指针
func (p *docxParser) buildSection(sp docxSectSpec, blocks []WordBlock, prev *WordSection) *WordSection {
	sec := &WordSection{
		PageWidth:          sp.pageWidth,
		PageHeight:         sp.pageHeight,
		Landscape:          sp.landscape,
		PaperCode:          sp.paperCode,
		MarginTop:          sp.marginTop,
		MarginBottom:       sp.marginBottom,
		MarginLeft:         sp.marginLeft,
		MarginRight:        sp.marginRight,
		HeaderDist:         sp.headerDist,
		FooterDist:         sp.footerDist,
		DifferentFirst:     sp.differentFirst,
		DifferentOddEven:   p.evenOddHeaders,
		Blocks:             blocks,
		SectionType:        sp.sectionType,
		Gutter:             sp.gutter,
		GutterTop:          sp.gutterTop,
		RTLGutter:          sp.rtlGutter,
		FormProt:           sp.formProt,
		Columns:            sp.columns,
		PageNumStart:       sp.pageNumStart,
		HasPageNumStart:    sp.hasPageNumStart,
		PageNumFormat:      sp.pageNumFormat,
		PageNumChapStyle:   sp.pageNumChapStyle,
		PageNumChapSep:     sp.pageNumChapSep,
		PageBorders:        sp.pageBorders,
		DocGrid:            sp.docGrid,
		TextDirection:      sp.textDirection,
		VerticalAlign:      sp.verticalAlign,
		RTL:                sp.bidi,
		FootnoteProperties: sp.footnoteProps,
		EndnoteProperties:  sp.endnoteProps,
		NoEndnote:          sp.noEndnote,
		LineNumbers:        sp.lineNumbers,
		Revision:           sp.sectPrChange,
	}
	if sec.DocGrid != nil && sec.DocGrid.LinePitch > 0 {
		var applyGridPara func(para *WordParagraph)
		var applyGridBlocks func(blks []WordBlock)
		var applyGridShape func(sh *WordShape)
		applyGridShape = func(sh *WordShape) {
			if sh == nil {
				return
			}
			applyGridBlocks(sh.Blocks)
			for i := range sh.Paragraphs {
				applyGridPara(&sh.Paragraphs[i])
			}
			for _, ch := range sh.Children {
				applyGridShape(ch)
			}
		}
		applyGridPara = func(para *WordParagraph) {
			if para == nil {
				return
			}
			if para.SnapToGrid == nil || *para.SnapToGrid {
				if para.SpaceBeforeLines > 0 {
					para.SpaceBefore = para.SpaceBeforeLines * sec.DocGrid.LinePitch
				}
				if para.SpaceAfterLines > 0 {
					para.SpaceAfter = para.SpaceAfterLines * sec.DocGrid.LinePitch
				}
			}
			var visitRuns func(runs []WordRun)
			visitRuns = func(runs []WordRun) {
				for i := range runs {
					if runs[i].SDT != nil {
						visitRuns(runs[i].SDT.Runs)
					}
					if runs[i].Shape != nil {
						applyGridShape(runs[i].Shape)
					}
					if runs[i].VML != nil {
						for _, tb := range runs[i].VML.textBoxes {
							applyGridBlocks(tb)
						}
					}
				}
			}
			visitRuns(para.Runs)
		}
		applyGridBlocks = func(blks []WordBlock) {
			for i := range blks {
				if blks[i].Kind == "sdt" && blks[i].SDT != nil {
					applyGridBlocks(blks[i].SDT.Blocks)
					continue
				}
				if blks[i].Kind == "table" && blks[i].Table != nil {
					for ri := range blks[i].Table.Rows {
						for ci := range blks[i].Table.Rows[ri].Cells {
							applyGridBlocks(blks[i].Table.Rows[ri].Cells[ci].Blocks)
						}
					}
					continue
				}
				if blks[i].Kind == "paragraph" && blks[i].Paragraph != nil {
					applyGridPara(blks[i].Paragraph)
				}
			}
		}
		applyGridBlocks(sec.Blocks)
	}
	sec.Header = p.loadHeaderFooter(sp.headerRID)
	sec.Footer = p.loadHeaderFooter(sp.footerRID)
	sec.FirstHeader = p.loadHeaderFooter(sp.firstHeaderRID)
	sec.FirstFooter = p.loadHeaderFooter(sp.firstFooterRID)
	sec.EvenHeader = p.loadHeaderFooter(sp.evenHeaderRID)
	sec.EvenFooter = p.loadHeaderFooter(sp.evenFooterRID)
	if prev != nil {
		allLinked := true
		if sec.Header == nil {
			sec.Header = prev.Header
		} else {
			allLinked = false
		}
		if sec.Footer == nil {
			sec.Footer = prev.Footer
		} else {
			allLinked = false
		}
		if sec.FirstHeader == nil {
			sec.FirstHeader = prev.FirstHeader
		} else {
			allLinked = false
		}
		if sec.FirstFooter == nil {
			sec.FirstFooter = prev.FirstFooter
		} else {
			allLinked = false
		}
		if sec.EvenHeader == nil {
			sec.EvenHeader = prev.EvenHeader
		} else {
			allLinked = false
		}
		if sec.EvenFooter == nil {
			sec.EvenFooter = prev.EvenFooter
		} else {
			allLinked = false
		}
		if !allLinked {
			v := false
			sec.LinkToPrevious = &v
		}
	}
	return sec
}

// loadHeaderFooter 按主文档关系ID加载并缓存header*.xml或footer*.xml块级内容
// 入参: rid 关系标识
// 返回: *WordHeaderFooter 页眉或页脚对象指针
func (p *docxParser) loadHeaderFooter(rid string) *WordHeaderFooter {
	if rid == "" {
		return nil
	}
	target, ok := p.pkg.resolveRel(p.mainPart, rid)
	if !ok || target == "" {
		p.recordStrictErr(fmt.Errorf("strict missing header/footer relationship %q", rid))
		return nil
	}
	if cached, exists := p.hfCache[target]; exists {
		return cached
	}
	data, err := p.pkg.readPart(target)
	if err != nil {
		p.recordStrictErr(fmt.Errorf("strict missing header/footer part %q: %w", target, err))
		return nil
	}
	savedStack := p.fieldStack
	p.fieldStack = nil
	var blks []WordBlock
	p.withIsolatedNumState(func() {
		blks = p.parseBlockStream(data, target)
	})
	hf := &WordHeaderFooter{
		Blocks: blks,
	}
	p.fieldStack = savedStack
	p.hfCache[target] = hf
	return hf
}

// parseBody 解析word/document.xml主文档<w:background>与<w:body>中的所有节与块级内容
// 入参: data 主文档XML字节数据, part 主文档部件路径
// 返回: []*WordSection 文档节指针切片
func (p *docxParser) parseBody(data []byte, part string) []*WordSection {
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			if sc.isLocal("background") {
				var baseBg *gfxgo.Color
				if c, ok := docxResolveWordColor(sc.attrValue("color"), sc.attrValue("themeColor"), sc.attrValue("themeTint"), sc.attrValue("themeShade"), p.theme); ok {
					p.pageBg = &c
					baseBg = &c
				}
				if sc.kind == xmlStart {
					bgDepth := 1
					for bgDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if sc.isLocal("fill") {
								ft := strings.ToLower(strings.TrimSpace(sc.attrValue("type")))
								if ft == "gradient" || ft == "gradientradial" {
									c1 := gfxgo.White
									if baseBg != nil {
										c1 = *baseBg
									}
									if fc, ok := parseVMLColor(sc.attrValue("color"), 1); ok {
										c1 = fc
									}
									c2 := gfxgo.White
									if fc2, ok := parseVMLColor(sc.attrValue("color2"), 1); ok {
										c2 = fc2
									}
									ang := 0.0
									if av, err := strconv.ParseFloat(strings.TrimSpace(sc.attrValue("angle")), 64); err == nil {
										ang = av
									}
									rad := ang * math.Pi / 180.0
									dx, dy := math.Sin(rad), math.Cos(rad)
									paint := ScenePaint{
										Kind:  ScenePaintLinear,
										Start: gfxgo.Pt(0.5-dx*0.5, 0.5-dy*0.5),
										End:   gfxgo.Pt(0.5+dx*0.5, 0.5+dy*0.5),
										Stops: []SceneGradientStop{{Offset: 0, Color: c1}, {Offset: 1, Color: c2}},
									}
									p.pageBgFill = &paint
								} else if ft == "frame" || ft == "tile" || ft == "pattern" {
									rid := sc.attrValue("id")
									if rid == "" {
										rid = sc.attrValue("relid")
									}
									if rid != "" {
										if target, ok := p.pkg.resolveRel(part, rid); ok {
											if raw, err := p.pkg.readPart(target); err == nil && len(raw) > 0 {
												paint := ScenePaint{
													Kind:        ScenePaintImage,
													ImageData:   raw,
													ImageFormat: baseimg.Detect(raw),
													Tile:        ft == "tile" || ft == "pattern",
												}
												p.pageBgFill = &paint
											}
										}
									}
								}
							}
							if sc.kind == xmlStart {
								bgDepth++
							}
						case xmlEnd:
							bgDepth--
						}
					}
				}
				continue
			}
			if sc.kind == xmlStart && sc.isLocal("body") {
				break
			}
		}
	}
	if sc.kind != xmlStart {
		return nil
	}
	var sections []*WordSection
	var curBlocks []WordBlock
	var finalSect *docxSectSpec
	commitSect := func(sp docxSectSpec) {
		var prev *WordSection
		if len(sections) > 0 {
			prev = sections[len(sections)-1]
		}
		sections = append(sections, p.buildSection(sp, curBlocks, prev))
		curBlocks = nil
	}
	var handleBodyNode func(s *xmlScanner) bool
	handleBodyNode = func(s *xmlScanner) bool {
		switch string(s.local) {
		case "p":
			var para *WordParagraph
			var sectBreak *docxSectSpec
			if s.kind == xmlStart {
				para, sectBreak = p.parseParagraph(s, part, nil)
			} else {
				para = p.emptyParagraph(nil)
			}
			if sectBreak != nil && len(para.Runs) == 0 && para.ListLabel == "" && para.MathPara == nil && para.LineRule == "exact" && para.LineSpacing <= 1.5 && len(curBlocks) > 0 && curBlocks[len(curBlocks)-1].Kind == "table" {
				para.sectCarrierEmpty = true
			}
			if !para.sectCarrierEmpty {
				curBlocks = append(curBlocks, WordBlock{Kind: "paragraph", Paragraph: para})
			}
			if sectBreak != nil {
				commitSect(*sectBreak)
			}
			return true
		case "tbl":
			if s.kind == xmlStart {
				if tbl := p.parseTable(s, part); tbl != nil {
					curBlocks = append(curBlocks, WordBlock{Kind: "table", Table: tbl})
				}
				return true
			}
		case "oMathPara", "oMath":
			if mp := docxParseWordMath(s); mp != nil {
				para := p.emptyParagraph(nil)
				para.MathPara = mp
				curBlocks = append(curBlocks, WordBlock{Kind: "paragraph", Paragraph: para})
				return true
			}
		case "sectPr":
			if s.kind == xmlStart {
				sp := p.parseSectPr(s)
				finalSect = &sp
				return true
			}
		case "sdt":
			if s.kind == xmlStart {
				p.parseSDTBody(s, part, handleBodyNode, &curBlocks, &sections)
				return true
			}
		case "altChunk":
			if ac := p.parseAltChunkElement(s, part); ac != nil {
				curBlocks = append(curBlocks, WordBlock{Kind: "altChunk", AltChunk: ac})
			}
			if s.kind == xmlStart {
				s.skipElement()
				return true
			}
			return false
		case "smartTag", "customXml":
			if s.kind == xmlStart {
				cDepth := 1
				for cDepth > 0 && s.next() {
					switch s.kind {
					case xmlStart, xmlSelfClose:
						if cDepth == 1 && handleBodyNode(s) {
							continue
						}
						if s.kind == xmlStart {
							cDepth++
						}
					case xmlEnd:
						cDepth--
					}
				}
				return true
			}
		case "ins", "del", "moveTo", "moveFrom":
			if s.kind == xmlStart {
				rev := docxParseRevisionAttr(s, string(s.local))
				blkStart := len(curBlocks)
				secStart := len(sections)
				cDepth := 1
				for cDepth > 0 && s.next() {
					switch s.kind {
					case xmlStart, xmlSelfClose:
						if cDepth == 1 && handleBodyNode(s) {
							continue
						}
						if s.kind == xmlStart {
							cDepth++
						}
					case xmlEnd:
						cDepth--
					}
				}
				if len(sections) == secStart {
					docxApplyBlockRevision(curBlocks[blkStart:], rev)
				} else {
					for si := secStart; si < len(sections); si++ {
						if si == secStart {
							docxApplyBlockRevision(sections[si].Blocks[min(blkStart, len(sections[si].Blocks)):], rev)
						} else {
							docxApplyBlockRevision(sections[si].Blocks, rev)
						}
					}
					docxApplyBlockRevision(curBlocks, rev)
				}
				return true
			}
		case "AlternateContent":
			if s.kind == xmlStart {
				return docxScanAlternateContent(s, func(bSc *xmlScanner) bool {
					got := false
					bDepth := 1
					for bDepth > 0 && bSc.next() {
						switch bSc.kind {
						case xmlStart, xmlSelfClose:
							if bDepth == 1 && handleBodyNode(bSc) {
								got = true
								continue
							}
							if bSc.kind == xmlStart {
								bDepth++
							}
						case xmlEnd:
							bDepth--
						}
					}
					return got
				})
			}
		case "bookmarkStart":
			id := s.attrValue("id")
			name := s.attrValue("name")
			if name != "" && name != "_GoBack" {
				p.activeBookmarks[id] = name
				p.bookmarks = append(p.bookmarks, WordBookmark{ID: id, Name: name})
			}
		case "bookmarkEnd":
			delete(p.activeBookmarks, s.attrValue("id"))
		case "commentRangeStart":
			if v, ok := parseIntBytes(attrOrEmpty(s, "id")); ok {
				p.activeComments = docxAppendUniqueInt(p.activeComments, int(v))
			}
		case "commentRangeEnd":
			if v, ok := parseIntBytes(attrOrEmpty(s, "id")); ok {
				p.activeComments = docxRemoveInt(p.activeComments, int(v))
			}
		}
		return false
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && handleBodyNode(sc) {
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	if len(curBlocks) > 0 || len(sections) == 0 || finalSect != nil {
		sp := docxDefaultSectSpec()
		if finalSect != nil {
			sp = *finalSect
		}
		commitSect(sp)
	}
	return sections
}

// parseSDTPr 解析<w:sdtPr>完整内容控件属性（含id/tag/alias/type/dataBinding/lock/placeholder/appearance/date/listItems/checkbox/repeatingSection）
// 入参: sc XML扫描器
// 返回: *WordSDT 内容控件指针
func (p *docxParser) parseSDTPr(sc *xmlScanner) *WordSDT {
	sdt := &WordSDT{Type: "richText"}
	depth := 1
	inPlaceholder := false
	inDate := false
	inCheckbox := false
	inRepeatSec := false
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			switch loc {
			case "id":
				if depth == 1 {
					sdt.ID = sc.attrValue("val")
				}
			case "tag":
				if depth == 1 {
					sdt.Tag = sc.attrValue("val")
				}
			case "alias":
				if depth == 1 {
					sdt.Alias = sc.attrValue("val")
				}
			case "lock":
				if depth == 1 {
					sdt.Lock = sc.attrValue("val")
				}
			case "showingPlcHdr":
				if depth == 1 {
					sdt.ShowingPlaceholder = docxParseOnOff(sc)
				}
			case "appearance":
				if depth == 1 {
					sdt.Appearance = sc.attrValue("val")
				}
			case "placeholder":
				if depth == 1 && sc.kind == xmlStart {
					inPlaceholder = true
				}
			case "docPart":
				if inPlaceholder {
					sdt.Placeholder = sc.attrValue("val")
				}
			case "dataBinding":
				if depth == 1 {
					sdt.DataBinding = &WordSDTDataBinding{
						XPath:          sc.attrValue("xpath"),
						PrefixMappings: sc.attrValue("prefixMappings"),
						StoreItemID:    sc.attrValue("storeItemID"),
					}
				}
			case "text":
				if depth == 1 {
					sdt.Type = "plainText"
				}
			case "richText":
				if depth == 1 {
					sdt.Type = "richText"
				}
			case "picture":
				if depth == 1 {
					sdt.Type = "picture"
				}
			case "date":
				if depth == 1 {
					sdt.Type = "date"
					sdt.FullDate = sc.attrValue("fullDate")
					if sc.kind == xmlStart {
						inDate = true
					}
				}
			case "dateFormat":
				if v := sc.attrValue("val"); v != "" {
					sdt.DateFormat = v
				}
			case "lid":
				if inDate {
					sdt.DateLocale = sc.attrValue("val")
				}
			case "calendar":
				if inDate {
					sdt.DateCalendar = sc.attrValue("val")
				}
			case "dropDownList":
				if depth == 1 {
					sdt.Type = "dropDownList"
				}
			case "comboBox":
				if depth == 1 {
					sdt.Type = "comboBox"
				}
			case "listItem":
				sdt.ListItems = append(sdt.ListItems, WordSDTListItem{
					DisplayText: sc.attrValue("displayText"),
					Value:       sc.attrValue("value"),
				})
			case "checkbox":
				sdt.Type = "checkbox"
				if sc.kind == xmlStart {
					inCheckbox = true
				}
			case "checked":
				sdt.Type = "checkbox"
				sdt.Checked = docxParseOnOff(sc)
			case "checkedState":
				if inCheckbox {
					sdt.CheckedGlyph = sc.attrValue("val")
					sdt.CheckedFont = sc.attrValue("font")
				}
			case "uncheckedState":
				if inCheckbox {
					sdt.UncheckedGlyph = sc.attrValue("val")
					sdt.UncheckedFont = sc.attrValue("font")
				}
			case "repeatingSection":
				if depth == 1 {
					sdt.Type = "repeatingSection"
					if sc.kind == xmlStart {
						inRepeatSec = true
					}
				}
			case "sectionTitle":
				if inRepeatSec {
					sdt.RepeatingSectionTitle = sc.attrValue("val")
				}
			case "doNotAllowInsertDeleteSection":
				if inRepeatSec {
					sdt.DoNotAllowInsertDelete = docxParseOnOff(sc)
				}
			case "repeatingSectionItem":
				if depth == 1 {
					sdt.Type = "repeatingSectionItem"
				}
			case "docPartGallery":
				if strings.EqualFold(sc.attrValue("val"), "Table of Contents") {
					sdt.isTOC = true
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 1 {
				inPlaceholder = false
				inDate = false
				inCheckbox = false
				inRepeatSec = false
			}
		}
	}
	return sdt
}

// parseSDTBody 解析<w:body>内的<w:sdt>并优先封装为块级WordSDT（若含分节符则透传分节）
// 入参: sc XML扫描器, part 当前部件路径, onNode 子节点分派回调, curBlocks 当前节块列表指针, sections 已完成文档节切片指针
func (p *docxParser) parseSDTBody(sc *xmlScanner, part string, onNode func(*xmlScanner) bool, curBlocks *[]WordBlock, sections *[]*WordSection) {
	if p.parseDepth >= docxMaxParseDepth {
		sc.skipElement()
		return
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	var sdt *WordSDT
	secBefore := len(*sections)
	blkBefore := len(*curBlocks)
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.kind == xmlStart {
				if sc.isLocal("sdtPr") {
					sdt = p.parseSDTPr(sc)
					continue
				}
				if sc.isLocal("sdtEndPr") {
					sc.skipElement()
					continue
				}
				if sc.isLocal("sdtContent") {
					cDepth := 1
					for cDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if cDepth == 1 && onNode(sc) {
								continue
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
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	if sdt != nil && len(*sections) == secBefore && len(*curBlocks) > blkBefore && (sdt.Tag != "" || sdt.Alias != "" || sdt.ID != "" || sdt.Type != "richText" || sdt.isTOC) {
		inner := append([]WordBlock(nil), (*curBlocks)[blkBefore:]...)
		*curBlocks = (*curBlocks)[:blkBefore]
		sdt.Blocks = inner
		*curBlocks = append(*curBlocks, WordBlock{Kind: "sdt", SDT: sdt})
		p.sdts = append(p.sdts, sdt)
	}
	_ = part
}

// parseBlockStream 解析页眉、页脚、脚注、批注或VML文本框XML根容器内的全部块级内容
// 入参: data 容器XML字节数据, part 当前部件路径
// 返回: []WordBlock 块列表
func (p *docxParser) parseBlockStream(data []byte, part string) []WordBlock {
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart {
			return p.parseContainerBlocks(sc, part, nil)
		}
	}
	return nil
}

// parseContainerBlocks 解析当前已进入的块容器（hdr/ftr/txbxContent/tc/sdtContent等）全部段落、表格、公式与SDT
// 入参: sc XML扫描器, part 当前部件路径, tctx 可选表格解析状态指针
// 返回: []WordBlock 块列表
func (p *docxParser) parseContainerBlocks(sc *xmlScanner, part string, tctx *docxTableCtx) []WordBlock {
	if p.parseDepth >= docxMaxParseDepth {
		sc.skipElement()
		return nil
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	var blocks []WordBlock
	var handleNode func(s *xmlScanner) bool
	handleNode = func(s *xmlScanner) bool {
		switch string(s.local) {
		case "p":
			if s.kind == xmlStart {
				para, _ := p.parseParagraph(s, part, tctx)
				blocks = append(blocks, WordBlock{Kind: "paragraph", Paragraph: para})
			} else {
				blocks = append(blocks, WordBlock{Kind: "paragraph", Paragraph: p.emptyParagraph(tctx)})
			}
			return true
		case "tbl":
			if s.kind == xmlStart {
				if tbl := p.parseTable(s, part); tbl != nil {
					blocks = append(blocks, WordBlock{Kind: "table", Table: tbl})
				}
				return true
			}
		case "oMathPara", "oMath":
			if mp := docxParseWordMath(s); mp != nil {
				para := p.emptyParagraph(tctx)
				para.MathPara = mp
				blocks = append(blocks, WordBlock{Kind: "paragraph", Paragraph: para})
				return true
			}
		case "sdt":
			if s.kind == xmlStart {
				blocks = append(blocks, p.parseSDTBlocks(s, part, tctx)...)
				return true
			}
		case "altChunk":
			if ac := p.parseAltChunkElement(s, part); ac != nil {
				blocks = append(blocks, WordBlock{Kind: "altChunk", AltChunk: ac})
			}
			if s.kind == xmlStart {
				s.skipElement()
				return true
			}
			return false
		case "smartTag", "customXml", "txbxContent":
			if s.kind == xmlStart {
				blocks = append(blocks, p.parseContainerBlocks(s, part, tctx)...)
				return true
			}
		case "ins", "del", "moveTo", "moveFrom":
			if s.kind == xmlStart {
				rev := docxParseRevisionAttr(s, string(s.local))
				sub := p.parseContainerBlocks(s, part, tctx)
				docxApplyBlockRevision(sub, rev)
				blocks = append(blocks, sub...)
				return true
			}
		case "AlternateContent":
			if s.kind == xmlStart {
				return docxScanAlternateContent(s, func(bSc *xmlScanner) bool {
					before := len(blocks)
					bDepth := 1
					for bDepth > 0 && bSc.next() {
						switch bSc.kind {
						case xmlStart, xmlSelfClose:
							if bDepth == 1 && handleNode(bSc) {
								continue
							}
							if bSc.kind == xmlStart {
								bDepth++
							}
						case xmlEnd:
							bDepth--
						}
					}
					return len(blocks) > before
				})
			}
		case "bookmarkStart":
			id := s.attrValue("id")
			name := s.attrValue("name")
			if name != "" && name != "_GoBack" {
				p.activeBookmarks[id] = name
				p.bookmarks = append(p.bookmarks, WordBookmark{ID: id, Name: name})
			}
		case "bookmarkEnd":
			delete(p.activeBookmarks, s.attrValue("id"))
		case "commentRangeStart":
			if v, ok := parseIntBytes(attrOrEmpty(s, "id")); ok {
				p.activeComments = docxAppendUniqueInt(p.activeComments, int(v))
			}
		case "commentRangeEnd":
			if v, ok := parseIntBytes(attrOrEmpty(s, "id")); ok {
				p.activeComments = docxRemoveInt(p.activeComments, int(v))
			}
		}
		return false
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && handleNode(sc) {
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return blocks
}

// parseSDTBlocks 解析结构化文档标签<w:sdt>并保留块级WordSDT对象
// 入参: sc XML扫描器, part 当前部件路径, tctx 可选表格解析状态指针
// 返回: []WordBlock 块列表
func (p *docxParser) parseSDTBlocks(sc *xmlScanner, part string, tctx *docxTableCtx) []WordBlock {
	if p.parseDepth >= docxMaxParseDepth {
		sc.skipElement()
		return nil
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	var sdt *WordSDT
	var blocks []WordBlock
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.kind == xmlStart {
				if sc.isLocal("sdtPr") {
					sdt = p.parseSDTPr(sc)
					continue
				}
				if sc.isLocal("sdtEndPr") {
					sc.skipElement()
					continue
				}
				if sc.isLocal("sdtContent") {
					blocks = append(blocks, p.parseContainerBlocks(sc, part, tctx)...)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	if sdt != nil && (sdt.Tag != "" || sdt.Alias != "" || sdt.ID != "" || sdt.Type != "richText" || sdt.isTOC) {
		sdt.Blocks = blocks
		p.sdts = append(p.sdts, sdt)
		return []WordBlock{{Kind: "sdt", SDT: sdt}}
	}
	return blocks
}

// emptyParagraph 构造遵循样式继承链的空段落（对应自闭合<w:p/>）
// 入参: tctx 可选表格解析状态指针
// 返回: *WordParagraph 空段落指针
func (p *docxParser) emptyParagraph(tctx *docxTableCtx) *WordParagraph {
	effP, baseR, markR, _, _, _, _, _, _, _ := p.resolveParagraphHierarchy(docxPPr{}, tctx)
	align := effP.align
	if align == "" {
		if effP.bidi {
			align = "right"
		} else {
			align = "left"
		}
	}
	baseFontSize := docxDefaultFontSize
	if baseR.hasSize && baseR.sizePt > 0 {
		baseFontSize = baseR.sizePt
	}
	indentLeft, indentRight, firstLine, leftCh, rightCh, firstLineCh, hangingCh := docxResolveParagraphIndents(effP, baseFontSize)
	mr := p.buildWordRun(markR, "", "")
	para := &WordParagraph{
		StyleID:          effP.styleID,
		Align:            align,
		TextAlign:        effP.textAlign,
		SpaceBefore:      effP.spaceBefore,
		SpaceAfter:       effP.spaceAfter,
		SpaceBeforeLines: effP.spaceBeforeLines,
		SpaceAfterLines:  effP.spaceAfterLines,
		LineSpacing:      effP.lineSpacing,
		LineRule:         effP.lineRule,
		IndentLeft:       indentLeft,
		IndentRight:      indentRight,
		FirstLine:        firstLine,
		LeftChars:        leftCh,
		RightChars:       rightCh,
		FirstLineChars:   firstLineCh,
		HangingChars:     hangingCh,
		MirrorIndents:    effP.mirrorIndents,
		RTL:              effP.bidi,
		Shading:          effP.shading,
		ShadingPaint:     effP.shadingPaint,
		MarkRun:          &mr,
	}
	for i := 0; i < 4; i++ {
		if effP.borders[i].set {
			para.ExplicitBorders[i] = true
			para.BorderSpace[i] = effP.borders[i].space
			if !effP.borders[i].none {
				para.Borders[i] = effP.borders[i].stroke
				para.BorderStyles[i] = effP.borders[i].style
			}
		}
	}
	if effP.borderBetween.set && !effP.borderBetween.none {
		para.BorderBetween = effP.borderBetween.stroke
		para.BorderBetweenStyle = effP.borderBetween.style
		para.BorderBetweenSpace = effP.borderBetween.space
	}
	if effP.hasSnapToGrid {
		v := effP.snapToGrid
		para.SnapToGrid = &v
	}
	return para
}

// resolveTableConds 按ECMA-376规范17.7.6.6优先级收集表格条件样式（支持cnfStyle、合并跨度边界、bandSize与basedOn继承）
// 入参: tctx 表格解析状态指针
// 返回: []*docxTblStyleCond 按优先级排序的条件样式切片
func (p *docxParser) resolveTableConds(tctx *docxTableCtx) []*docxTblStyleCond {
	if tctx == nil || len(tctx.tblConds) == 0 {
		return nil
	}
	var conds []*docxTblStyleCond
	addCond := func(key string) {
		if c, ok := tctx.tblConds[key]; ok && c != nil {
			conds = append(conds, c)
		}
	}
	addCond("wholeTable")
	if tctx.hasCnf {
		c := tctx.cnf
		if !tctx.rowOnly {
			if (c & (1 << 4)) != 0 {
				addCond("band1Vert")
			}
			if (c & (1 << 5)) != 0 {
				addCond("band2Vert")
			}
		}
		if (c & (1 << 6)) != 0 {
			addCond("band1Horz")
		}
		if (c & (1 << 7)) != 0 {
			addCond("band2Horz")
		}
		if !tctx.rowOnly {
			if (c & (1 << 2)) != 0 {
				addCond("firstCol")
			}
			if (c & (1 << 3)) != 0 {
				addCond("lastCol")
			}
		}
		if (c & (1 << 0)) != 0 {
			addCond("firstRow")
		}
		if (c & (1 << 1)) != 0 {
			addCond("lastRow")
		}
		if !tctx.rowOnly {
			if (c & (1 << 9)) != 0 {
				addCond("nwCell")
			}
			if (c & (1 << 8)) != 0 {
				addCond("neCell")
			}
			if (c & (1 << 10)) != 0 {
				addCond("swCell")
			}
			if (c & (1 << 11)) != 0 {
				addCond("seCell")
			}
		}
		return conds
	}
	look := tctx.tblPr.look
	if !tctx.tblPr.hasLook {
		look = docxTblLook{firstRow: true, firstColumn: true}
	}
	colSpan := max(tctx.colSpan, 1)
	rowSpan := max(tctx.rowSpan, 1)
	isFirstRow := look.firstRow && tctx.rowIdx == 0
	isLastRow := look.lastRow && tctx.rowCount > 1 && tctx.rowIdx+rowSpan-1 >= tctx.rowCount-1
	isFirstCol := !tctx.rowOnly && look.firstColumn && tctx.colIdx == 0
	isLastCol := !tctx.rowOnly && look.lastColumn && tctx.colCount > 1 && tctx.colIdx+colSpan-1 >= tctx.colCount-1
	rBand := tctx.rowBandSize
	if rBand <= 0 {
		rBand = 1
	}
	cBand := tctx.colBandSize
	if cBand <= 0 {
		cBand = 1
	}
	if !tctx.rowOnly && !look.noVBand && !isFirstCol && !isLastCol {
		effCol := tctx.colIdx
		if look.firstColumn {
			effCol--
		}
		if (effCol/cBand)%2 == 0 {
			addCond("band1Vert")
		} else {
			addCond("band2Vert")
		}
	}
	if !look.noHBand && !isFirstRow && !isLastRow {
		effRow := tctx.rowIdx
		if look.firstRow {
			effRow--
		}
		if (effRow/rBand)%2 == 0 {
			addCond("band1Horz")
		} else {
			addCond("band2Horz")
		}
	}
	if isFirstCol {
		addCond("firstCol")
	}
	if isLastCol {
		addCond("lastCol")
	}
	if isFirstRow {
		addCond("firstRow")
	}
	if isLastRow {
		addCond("lastRow")
	}
	if !tctx.rowOnly {
		if isFirstRow && isFirstCol {
			addCond("nwCell")
		}
		if isFirstRow && isLastCol {
			addCond("neCell")
		}
		if isLastRow && isFirstCol {
			addCond("swCell")
		}
		if isLastRow && isLastCol {
			addCond("seCell")
		}
	}
	return conds
}

// resolveParagraphHierarchy 按ECMA-376样式继承链合成段落与默认Run属性（表格样式覆盖Normal，且pPr/rPr与lvl/rPr绝不污染正文Run）
// 入参: directPPr 段落直接属性, tctx 可选表格解析状态指针
// 返回: docxPPr 合成段落属性, docxRPr 正文默认字符属性, docxRPr 段落标记字符属性, string 列表标签文本, string 列表后缀类型, string 列表对齐方式, docxRPr 列表标签独立字符属性, *WordImage 可选图片项目符号指针, int 列表编号标识, int 列表层级索引
func (p *docxParser) resolveParagraphHierarchy(directPPr docxPPr, tctx *docxTableCtx) (docxPPr, docxRPr, docxRPr, string, string, string, docxRPr, *WordImage, int, int) {
	var effP docxPPr
	var effR docxRPr
	docxMergePPr(&effP, p.docDefaultPPr)
	docxMergeRPr(&effR, p.docDefaultRPr)
	styleID := directPPr.styleID
	if styleID == "" {
		styleID = p.defaultParaID
	}
	inferredHeading := 0
	pStyleChain := p.resolveStyleChain(styleID)
	hasExplicitNonDefault := directPPr.styleID != "" && directPPr.styleID != p.defaultParaID
	if tctx != nil && tctx.tblStyle != nil && hasExplicitNonDefault {
		defChain := p.resolveStyleChain(p.defaultParaID)
		defSet := make(map[string]bool, len(defChain))
		if len(defChain) > 0 {
			var defP docxPPr
			var defR docxRPr
			for _, st := range defChain {
				defSet[st.id] = true
				docxMergePPr(&defP, st.pPr)
				docxMergeRPr(&defR, st.rPr)
			}
			docxMergePPr(&effP, defP)
			docxMergeRPrToggle(&effR, defR)
		}
		var tsP docxPPr
		var tsR docxRPr
		for _, st := range p.resolveStyleChain(tctx.tblStyle.id) {
			docxMergePPr(&tsP, st.pPr)
			docxMergeRPr(&tsR, st.rPr)
		}
		docxMergePPr(&effP, tsP)
		docxMergeRPrToggle(&effR, tsR)
		for _, cond := range p.resolveTableConds(tctx) {
			docxMergePPr(&effP, cond.pPr)
			docxMergeRPrToggle(&effR, cond.rPr)
		}
		var expP docxPPr
		var expR docxRPr
		for _, st := range pStyleChain {
			if lvl := docxInferHeadingLevel(st.id, st.name); lvl > 0 {
				inferredHeading = lvl
			}
			if defSet[st.id] {
				continue
			}
			docxMergePPr(&expP, st.pPr)
			docxMergeRPr(&expR, st.rPr)
		}
		docxMergePPr(&effP, expP)
		docxMergeRPrToggle(&effR, expR)
	} else {
		if len(pStyleChain) > 0 {
			var psP docxPPr
			var psR docxRPr
			for _, st := range pStyleChain {
				docxMergePPr(&psP, st.pPr)
				docxMergeRPr(&psR, st.rPr)
				if lvl := docxInferHeadingLevel(st.id, st.name); lvl > 0 {
					inferredHeading = lvl
				}
			}
			docxMergePPr(&effP, psP)
			docxMergeRPrToggle(&effR, psR)
		}
		if tctx != nil && tctx.tblStyle != nil {
			var tsP docxPPr
			var tsR docxRPr
			for _, st := range p.resolveStyleChain(tctx.tblStyle.id) {
				docxMergePPr(&tsP, st.pPr)
				docxMergeRPr(&tsR, st.rPr)
			}
			docxMergePPr(&effP, tsP)
			docxMergeRPrToggle(&effR, tsR)
			for _, cond := range p.resolveTableConds(tctx) {
				docxMergePPr(&effP, cond.pPr)
				docxMergeRPrToggle(&effR, cond.rPr)
			}
		}
	}
	if !effP.hasOutlineLvl && inferredHeading > 0 {
		effP.hasOutlineLvl = true
		effP.outlineLvl = inferredHeading - 1
	}
	numID := effP.numID
	ilvl := effP.ilvl
	hasNum := effP.hasNum
	if !hasNum && len(pStyleChain) > 0 && len(p.styleNumMap) > 0 {
		for i := len(pStyleChain) - 1; i >= 0; i-- {
			if pair, ok := p.styleNumMap[pStyleChain[i].id]; ok {
				hasNum = true
				numID = pair[0]
				ilvl = pair[1]
				break
			}
		}
	}
	if directPPr.hasNum {
		hasNum = true
		numID = directPPr.numID
	}
	if directPPr.hasIlvl {
		ilvl = directPPr.ilvl
	}
	listLabel := ""
	listSuff := ""
	listAlign := ""
	var numRPr docxRPr
	var picBullet *WordImage
	if hasNum && numID > 0 {
		lbl, suff, jc, numPPr, lrPr, pb := p.nextListLabel(numID, ilvl)
		listLabel = lbl
		listSuff = suff
		listAlign = jc
		numRPr = lrPr
		picBullet = pb
		docxMergePPr(&effP, numPPr)
	}
	docxMergePPr(&effP, directPPr)
	markR := effR
	if effP.hasRPr {
		docxMergeRPr(&markR, effP.rPr)
	}
	effP.styleID = directPPr.styleID
	if effP.styleID == "" {
		effP.styleID = styleID
	}
	return effP, effR, markR, listLabel, listSuff, listAlign, numRPr, picBullet, numID, ilvl
}

// resolveRunHierarchy 将字符样式（Toggle XOR）与直接格式（直接覆盖）叠加到段落默认Run属性
// 入参: baseRPr 段落默认字符属性, directRPr 字符直接属性
// 返回: docxRPr 合成后字符属性
func (p *docxParser) resolveRunHierarchy(baseRPr, directRPr docxRPr) docxRPr {
	eff := baseRPr
	if directRPr.styleID != "" {
		chain := p.resolveStyleChain(directRPr.styleID)
		if len(chain) > 0 {
			var csR docxRPr
			for _, st := range chain {
				docxMergeRPr(&csR, st.rPr)
			}
			docxMergeRPrToggle(&eff, csR)
		}
	}
	docxMergeRPr(&eff, directRPr)
	return eff
}

// buildWordRuns 根据合成后的docxRPr与文本按ECMA-376四槽字体规则拆分为精确多脚本混排WordRun列表
// 入参: rPr 合成字符属性, text 文本内容, linkURI 关联超链接URI
// 返回: []WordRun 拆分后的文本Run列表
func (p *docxParser) buildWordRuns(rPr docxRPr, text, linkURI string) []WordRun {
	fontSize := docxDefaultFontSize
	if rPr.hasSize && rPr.sizePt > 0 {
		fontSize = rPr.sizePt
	}
	clr := gfxgo.Black
	hasExpClr := false
	if rPr.hasColor && !rPr.colorAuto {
		clr = rPr.color
		hasExpClr = true
	} else if !rPr.colorAuto && linkURI != "" {
		if hc, ok := p.theme.Colors["hlink"]; ok {
			clr = hc
		} else {
			clr = rgb8Color(0x05, 0x63, 0xC1)
		}
		hasExpClr = true
	}
	ascii, hAnsi, ea, cs := docxResolveFontSlots(rPr, p.theme, p.themeFontLangVal, p.themeFontLangEA, p.themeFontLangBidi)
	lang := rPr.langVal
	if lang == "" {
		lang = p.themeFontLangVal
	}
	langEA := rPr.langEA
	if langEA == "" {
		langEA = p.themeFontLangEA
	}
	langBidi := rPr.langBidi
	if langBidi == "" {
		langBidi = p.themeFontLangBidi
	}
	var bdr *SceneStroke
	if rPr.hasBorder && rPr.border.set && !rPr.border.none {
		bdr = rPr.border.stroke
	}
	var snapGridPtr *bool
	if rPr.hasSnapToGrid {
		v := rPr.snapToGrid
		snapGridPtr = &v
	}
	var otFeat *OpenTypeFeatures
	if rPr.hasLigatures || rPr.hasNumForm || rPr.hasNumSpacing || rPr.hasStylisticSets || rPr.hasContextualAlts {
		otFeat = &OpenTypeFeatures{
			Ligatures:        rPr.ligatures,
			NumForm:          rPr.numForm,
			NumSpacing:       rPr.numSpacing,
			StylisticSetMask: rPr.stylisticSetMask,
		}
		if rPr.hasContextualAlts {
			v := rPr.contextualAlts
			otFeat.ContextualAlts = &v
		}
	}
	makeRun := func(segText, fam string) WordRun {
		segLang := lang
		if fam == ea && langEA != "" {
			segLang = langEA
		} else if fam == cs && langBidi != "" {
			segLang = langBidi
		}
		return WordRun{
			StyleID:                  rPr.styleID,
			Text:                     segText,
			FontFamily:               fam,
			FontAscii:                ascii,
			FontHAnsi:                hAnsi,
			FontEastAsia:             ea,
			FontCS:                   cs,
			FontAsciiTheme:           rPr.asciiTheme,
			FontHAnsiTheme:           rPr.hAnsiTheme,
			FontEastAsiaTheme:        rPr.eaTheme,
			FontCSTheme:              rPr.csTheme,
			ThemeColor:               rPr.themeColor,
			ThemeTint:                rPr.themeTint,
			ThemeShade:               rPr.themeShade,
			Lang:                     segLang,
			FontSize:                 fontSize,
			Bold:                     rPr.bold,
			Italic:                   rPr.italic,
			Underline:                rPr.underline || (linkURI != "" && !rPr.hasUnderline),
			UnderlineStyle:           rPr.underlineStyle,
			UnderlineColor:           rPr.underlineColor,
			Strikeout:                rPr.strike,
			DoubleStrike:             rPr.doubleStrike,
			EmphasisMark:             rPr.emphasisMark,
			CharSpacing:              rPr.charSpacing,
			CharScaleX:               rPr.charScaleX,
			Position:                 rPr.position,
			Kern:                     rPr.kern,
			SnapToGrid:               docxCloneBoolPtr(snapGridPtr),
			OpenType:                 cloneOpenTypeFeaturesPtr(otFeat),
			FitText:                  rPr.fitText,
			FitTextID:                rPr.fitTextID,
			Caps:                     rPr.caps,
			SmallCaps:                rPr.smallCaps,
			Hidden:                   rPr.hidden,
			WebHidden:                rPr.webHidden,
			Shadow:                   rPr.shadow,
			Outline:                  rPr.outline,
			Emboss:                   rPr.emboss,
			Imprint:                  rPr.imprint,
			EastAsianVert:            rPr.eaVert,
			EastAsianVertCompress:    rPr.eaVertCompress,
			EastAsianCombine:         rPr.eaCombine,
			EastAsianCombineBrackets: rPr.eaCombineBrackets,
			EastAsianLayoutID:        rPr.eaLayoutID,
			FormatRevision:           rPr.rPrChange,
			ExplicitBold:             rPr.hasBold,
			ExplicitItalic:           rPr.hasItalic,
			ExplicitStrikeout:        rPr.hasStrike,
			ExplicitDoubleStrike:     rPr.hasDoubleStrike,
			ExplicitCaps:             rPr.hasCaps,
			ExplicitSmallCaps:        rPr.hasSmallCaps,
			ExplicitHidden:           rPr.hasHidden,
			ExplicitWebHidden:        rPr.hasWebHidden,
			ExplicitEmboss:           rPr.hasEmboss,
			ExplicitImprint:          rPr.hasImprint,
			ExplicitUnderline:        rPr.hasUnderline,
			Border:                   bdr,
			Superscript:              rPr.vertAlign == "superscript",
			Subscript:                rPr.vertAlign == "subscript",
			Color:                    clr,
			ColorAuto:                rPr.colorAuto,
			Highlight:                rPr.highlight,
			Shading:                  rPr.shading,
			ShadingPaint:             rPr.shadingPaint,
			LinkURI:                  linkURI,
			RTL:                      rPr.rtl,
			Fill:                     rPr.textFill,
			Stroke:                   rPr.textStroke,
			Effects:                  rPr.textEffects,
			hasExplicitColor:         hasExpClr,
		}
	}
	if text == "" || (ascii == hAnsi && ascii == ea && ascii == cs) {
		return []WordRun{makeRun(text, docxResolveRunFont(rPr, text, p.theme, p.themeFontLangVal, p.themeFontLangEA, p.themeFontLangBidi))}
	}
	segs := docxSplitTextBySlots(text, ascii, hAnsi, ea, cs, rPr.hint)
	if len(segs) <= 1 {
		fam := ascii
		if len(segs) == 1 && segs[0].Family != "" {
			fam = segs[0].Family
		}
		return []WordRun{makeRun(text, fam)}
	}
	out := make([]WordRun, 0, len(segs))
	for _, seg := range segs {
		out = append(out, makeRun(seg.Text, seg.Family))
	}
	return out
}

// buildWordRun 构造单个WordRun供列表标签与非文本Run复用
// 入参: rPr 合成字符属性, text 文本内容, linkURI 关联超链接URI
// 返回: WordRun 构造后的文本Run
func (p *docxParser) buildWordRun(rPr docxRPr, text, linkURI string) WordRun {
	runs := p.buildWordRuns(rPr, text, linkURI)
	if len(runs) > 0 {
		return runs[0]
	}
	return WordRun{Text: text, LinkURI: linkURI}
}

// activeFieldLink 返回当前嵌套域栈中离栈顶最近的活跃HYPERLINK链接地址
// 返回: string 活跃超链接URI
func (p *docxParser) activeFieldLink() string {
	for i := len(p.fieldStack) - 1; i >= 0; i-- {
		if p.fieldStack[i].activeLink != "" {
			return p.fieldStack[i].activeLink
		}
	}
	return ""
}

// isFieldSuppressingText 判断当前嵌套域栈是否处于指令采集阶段或需抑制旧缓存结果
// 返回: bool 是否应抑制文本输出
func (p *docxParser) isFieldSuppressingText() bool {
	for i := len(p.fieldStack) - 1; i >= 0; i-- {
		fr := p.fieldStack[i]
		if fr.phase == 0 || fr.suppress {
			return true
		}
	}
	return false
}

// parseSingleRun 解析单个<w:r>内的样式、域标记、文本、符号、制表符、断行、公式、图元与AlternateContent
// 入参: runSc XML扫描器, part 当前部件路径, linkURI 外层超链接URI, rawRuns 原始子项收集切片指针
func (p *docxParser) parseSingleRun(runSc *xmlScanner, part, linkURI string, rawRuns *[]docxRawChild) {
	var rPr docxRPr
	effLink := func() string {
		if linkURI != "" {
			return linkURI
		}
		return p.activeFieldLink()
	}
	var handleRunChild func(sc *xmlScanner) bool
	handleRunChild = func(sc *xmlScanner) bool {
		switch string(sc.local) {
		case "rPr":
			if sc.kind == xmlStart {
				docxMergeRPr(&rPr, p.parseRPr(sc))
				return true
			}
		case "fldChar":
			ft := strings.ToLower(sc.attrValue("fldCharType"))
			var ff *WordFormField
			if sc.kind == xmlStart {
				fcDepth := 1
				for fcDepth > 0 && sc.next() {
					switch sc.kind {
					case xmlStart, xmlSelfClose:
						if fcDepth == 1 && sc.isLocal("ffData") {
							ff = docxParseFormFieldData(sc)
							continue
						}
						if sc.kind == xmlStart {
							fcDepth++
						}
					case xmlEnd:
						fcDepth--
					}
				}
			}
			switch ft {
			case "begin":
				p.fieldStack = append(p.fieldStack, &docxFieldFrame{
					phase:     0,
					rPr:       rPr,
					formField: ff,
				})
			case "separate":
				if n := len(p.fieldStack); n > 0 {
					fr := p.fieldStack[n-1]
					if fr.phase == 0 {
						fr.phase = 1
						fr.rawInstr = fr.instr.String()
						fr.resultStartIdx = len(*rawRuns)
						fr.resultParaSeq = p.paraSeq
						fr.resultPara = nil
						fr.resultOutStart = -1
						parentInInstr := n >= 2 && p.fieldStack[n-2].phase == 0
						if parentInInstr {
							txt, uri, _, _, _ := p.evalFieldInstruction(fr.rawInstr, "")
							if txt != "" {
								p.fieldStack[n-2].instr.WriteString(txt)
								p.fieldStack[n-2].instrRuns = append(p.fieldStack[n-2].instrRuns, docxRawChild{rPr: fr.rPr, text: txt, linkURI: uri})
							}
							fr.suppress = true
						} else {
							txt, uri, suppress, fInstr, fFmt := p.evalFieldInstruction(fr.rawInstr, "")
							if uri != "" {
								fr.activeLink = uri
							}
							fpCmd := docxParseFieldInstruction(fr.rawInstr).cmd
							if fr.formField != nil || fpCmd == "FORMTEXT" || fpCmd == "FORMCHECKBOX" || fpCmd == "FORMDROPDOWN" {
								if fr.formField == nil {
									fr.formField = &WordFormField{}
								}
								switch fpCmd {
								case "FORMCHECKBOX":
									fr.formField.Type = "checkbox"
								case "FORMDROPDOWN":
									fr.formField.Type = "dropdown"
								default:
									if fr.formField.Type == "" {
										fr.formField.Type = "text"
									}
								}
								fr.pendingInstr = strings.TrimSpace(fr.rawInstr)
								if fr.formField.Type == "checkbox" || fr.formField.Type == "dropdown" {
									fr.suppress = true
									*rawRuns = append(*rawRuns, docxRawChild{
										rPr:        fr.rPr,
										text:       docxFormFieldDisplayText(fr.formField),
										linkURI:    effLink(),
										fieldInstr: fr.pendingInstr,
										formField:  fr.formField,
									})
								}
							} else if fpCmd == "IF" && suppress && !strings.HasPrefix(txt, docxFieldIfPagePrefix) {
								if lhs, op, rhs, trueRaw, falseRaw, ok := docxParseRichIfBranches(fr.instrRuns); ok {
									if cond, cok := docxEvalIfCond(lhs, op, rhs); cok {
										fr.suppress = true
										chosen := falseRaw
										if cond {
											chosen = trueRaw
										}
										if len(chosen) > 0 {
											for ci := range chosen {
												rc := chosen[ci]
												if rc.linkURI == "" {
													rc.linkURI = effLink()
												}
												if ci == 0 {
													rc.fieldInstr = fInstr
													rc.fieldFormat = fFmt
													rc.ifTrueRaw = trueRaw
													rc.ifFalseRaw = falseRaw
													rc.fieldResultLen = len(chosen)
												}
												*rawRuns = append(*rawRuns, rc)
											}
										} else {
											*rawRuns = append(*rawRuns, docxRawChild{
												rPr:            fr.rPr,
												text:           "",
												linkURI:        effLink(),
												fieldInstr:     fInstr,
												fieldFormat:    fFmt,
												ifTrueRaw:      trueRaw,
												ifFalseRaw:     falseRaw,
												fieldResultLen: 1,
											})
										}
									}
								}
								if !fr.suppress {
									fr.suppress = true
									if txt != "" {
										lk := uri
										if lk == "" {
											lk = effLink()
										}
										*rawRuns = append(*rawRuns, docxRawChild{rPr: fr.rPr, text: txt, linkURI: lk, fieldInstr: fInstr, fieldFormat: fFmt})
									}
								}
							} else if suppress {
								fr.suppress = true
								if txt != "" {
									lk := uri
									if lk == "" {
										lk = effLink()
									}
									*rawRuns = append(*rawRuns, docxRawChild{rPr: fr.rPr, text: txt, linkURI: lk, fieldInstr: fInstr, fieldFormat: fFmt})
								}
							} else if strings.HasPrefix(strings.TrimSpace(fInstr), "=") {
								fr.pendingFormula = fInstr
								fr.pendingFmt = fFmt
							} else if fInstr != "" {
								fr.pendingInstr = fInstr
								fr.pendingFmt = fFmt
							}
						}
					}
				}
			case "end":
				if n := len(p.fieldStack); n > 0 {
					fr := p.fieldStack[n-1]
					p.fieldStack = p.fieldStack[:n-1]
					parentInInstr := len(p.fieldStack) > 0 && p.fieldStack[len(p.fieldStack)-1].phase == 0
					if fr.phase == 0 {
						raw := fr.instr.String()
						fpCmd := docxParseFieldInstruction(raw).cmd
						if !parentInInstr && (fr.formField != nil || fpCmd == "FORMTEXT" || fpCmd == "FORMCHECKBOX" || fpCmd == "FORMDROPDOWN") {
							if fr.formField == nil {
								fr.formField = &WordFormField{}
							}
							switch fpCmd {
							case "FORMCHECKBOX":
								fr.formField.Type = "checkbox"
							case "FORMDROPDOWN":
								fr.formField.Type = "dropdown"
							default:
								if fr.formField.Type == "" {
									fr.formField.Type = "text"
								}
							}
							*rawRuns = append(*rawRuns, docxRawChild{
								rPr:        fr.rPr,
								text:       docxFormFieldDisplayText(fr.formField),
								linkURI:    effLink(),
								fieldInstr: strings.TrimSpace(raw),
								formField:  fr.formField,
							})
						} else {
							txt, uri, _, fInstr, fFmt := p.evalFieldInstruction(raw, "")
							if parentInInstr {
								if txt != "" {
									p.fieldStack[len(p.fieldStack)-1].instr.WriteString(txt)
									p.fieldStack[len(p.fieldStack)-1].instrRuns = append(p.fieldStack[len(p.fieldStack)-1].instrRuns, docxRawChild{rPr: fr.rPr, text: txt, linkURI: uri})
								}
							} else if fpCmd == "IF" && !strings.HasPrefix(txt, docxFieldIfPagePrefix) {
								if lhs, op, rhs, trueRaw, falseRaw, ok := docxParseRichIfBranches(fr.instrRuns); ok {
									if cond, cok := docxEvalIfCond(lhs, op, rhs); cok {
										chosen := falseRaw
										if cond {
											chosen = trueRaw
										}
										if len(chosen) > 0 {
											for ci := range chosen {
												rc := chosen[ci]
												if rc.linkURI == "" {
													rc.linkURI = effLink()
												}
												if ci == 0 {
													rc.fieldInstr = fInstr
													rc.fieldFormat = fFmt
													rc.ifTrueRaw = trueRaw
													rc.ifFalseRaw = falseRaw
													rc.fieldResultLen = len(chosen)
												}
												*rawRuns = append(*rawRuns, rc)
											}
										} else {
											*rawRuns = append(*rawRuns, docxRawChild{
												rPr:            fr.rPr,
												text:           "",
												linkURI:        effLink(),
												fieldInstr:     fInstr,
												fieldFormat:    fFmt,
												ifTrueRaw:      trueRaw,
												ifFalseRaw:     falseRaw,
												fieldResultLen: 1,
											})
										}
									}
								} else if txt != "" {
									lk := uri
									if lk == "" {
										lk = effLink()
									}
									*rawRuns = append(*rawRuns, docxRawChild{rPr: fr.rPr, text: txt, linkURI: lk, fieldInstr: fInstr, fieldFormat: fFmt})
								}
							} else if txt != "" || strings.HasPrefix(strings.TrimSpace(fInstr), "=") || strings.EqualFold(fpCmd, "SET") {
								lk := uri
								if lk == "" {
									lk = effLink()
								}
								*rawRuns = append(*rawRuns, docxRawChild{rPr: fr.rPr, text: txt, linkURI: lk, fieldInstr: fInstr, fieldFormat: fFmt})
							}
						}
					} else if !fr.suppress && !parentInInstr {
						samePara := fr.resultParaSeq == p.paraSeq
						if fr.formField != nil {
							if samePara && fr.hasResultText && fr.resultStartIdx >= 0 && fr.resultStartIdx < len(*rawRuns) {
								var valBuf strings.Builder
								for k := fr.resultStartIdx; k < len(*rawRuns); k++ {
									valBuf.WriteString((*rawRuns)[k].text)
								}
								if fr.formField.Type == "text" {
									fr.formField.TextValue = valBuf.String()
								}
								(*rawRuns)[fr.resultStartIdx].formField = fr.formField
								(*rawRuns)[fr.resultStartIdx].fieldInstr = fr.pendingInstr
							} else if !samePara && fr.hasResultText && fr.resultPara != nil && fr.resultOutStart >= 0 && fr.resultOutStart < len(fr.resultPara.Runs) {
								var valBuf strings.Builder
								for k := fr.resultOutStart; k < len(fr.resultPara.Runs); k++ {
									valBuf.WriteString(fr.resultPara.Runs[k].Text)
								}
								for k := 0; k < len(*rawRuns); k++ {
									valBuf.WriteString((*rawRuns)[k].text)
								}
								if fr.formField.Type == "text" {
									fr.formField.TextValue = valBuf.String()
								}
								fr.resultPara.Runs[fr.resultOutStart].FormField = fr.formField
								fr.resultPara.Runs[fr.resultOutStart].FieldInstr = fr.pendingInstr
							} else {
								*rawRuns = append(*rawRuns, docxRawChild{
									rPr:        fr.rPr,
									text:       docxFormFieldDisplayText(fr.formField),
									linkURI:    effLink(),
									fieldInstr: fr.pendingInstr,
									formField:  fr.formField,
								})
							}
						} else if fr.pendingFormula != "" {
							if samePara && fr.hasResultText && fr.resultStartIdx >= 0 && fr.resultStartIdx < len(*rawRuns) {
								(*rawRuns)[fr.resultStartIdx].fieldInstr = fr.pendingFormula
								(*rawRuns)[fr.resultStartIdx].fieldFormat = fr.pendingFmt
							} else if !samePara && fr.hasResultText && fr.resultPara != nil && fr.resultOutStart >= 0 && fr.resultOutStart < len(fr.resultPara.Runs) {
								fr.resultPara.Runs[fr.resultOutStart].FieldInstr = fr.pendingFormula
								fr.resultPara.Runs[fr.resultOutStart].FieldFormat = fr.pendingFmt
							} else {
								*rawRuns = append(*rawRuns, docxRawChild{rPr: fr.rPr, linkURI: effLink(), fieldInstr: fr.pendingFormula, fieldFormat: fr.pendingFmt})
							}
						} else if fr.pendingInstr != "" && fr.hasResultText {
							fpCmd := docxParseFieldInstruction(fr.pendingInstr).cmd
							if samePara && fr.resultStartIdx >= 0 && fr.resultStartIdx < len(*rawRuns) {
								if fpCmd == "TOC" {
									(*rawRuns)[fr.resultStartIdx].fieldInstr = fr.pendingInstr
									(*rawRuns)[fr.resultStartIdx].fieldFormat = fr.pendingFmt
									if fr.resultStartIdx == len(*rawRuns)-1 {
										(*rawRuns)[fr.resultStartIdx].tocFieldRole = "single"
									} else {
										(*rawRuns)[fr.resultStartIdx].tocFieldRole = "begin"
										(*rawRuns)[len(*rawRuns)-1].tocFieldRole = "end"
									}
								} else {
									(*rawRuns)[fr.resultStartIdx].fieldInstr = fr.pendingInstr
									(*rawRuns)[fr.resultStartIdx].fieldFormat = fr.pendingFmt
									(*rawRuns)[fr.resultStartIdx].deletedFieldInstr = fr.isDeletedInstr
								}
							} else if !samePara {
								if fpCmd == "TOC" {
									if fr.resultPara != nil && fr.resultOutStart >= 0 && fr.resultOutStart < len(fr.resultPara.Runs) {
										fr.resultPara.Runs[fr.resultOutStart].FieldInstr = fr.pendingInstr
										fr.resultPara.Runs[fr.resultOutStart].FieldFormat = fr.pendingFmt
										fr.resultPara.Runs[fr.resultOutStart].tocFieldRole = "begin"
									}
									if len(*rawRuns) > 0 {
										(*rawRuns)[len(*rawRuns)-1].tocFieldRole = "end"
									} else {
										*rawRuns = append(*rawRuns, docxRawChild{rPr: fr.rPr, tocFieldRole: "end"})
									}
								} else if fr.resultPara != nil && fr.resultOutStart >= 0 && fr.resultOutStart < len(fr.resultPara.Runs) {
									fr.resultPara.Runs[fr.resultOutStart].FieldInstr = fr.pendingInstr
									fr.resultPara.Runs[fr.resultOutStart].FieldFormat = fr.pendingFmt
									fr.resultPara.Runs[fr.resultOutStart].DeletedFieldInstr = fr.isDeletedInstr
								}
							}
						} else if !fr.hasResultText {
							if txt, uri, _, fInstr, fFmt := p.evalFieldInstruction(fr.rawInstr, ""); txt != "" || fr.isDeletedInstr {
								lk := uri
								if lk == "" {
									lk = effLink()
								}
								if fInstr == "" {
									fInstr = strings.TrimSpace(fr.rawInstr)
								}
								*rawRuns = append(*rawRuns, docxRawChild{rPr: fr.rPr, text: txt, linkURI: lk, fieldInstr: fInstr, fieldFormat: fFmt, deletedFieldInstr: fr.isDeletedInstr})
							}
						}
					}
				}
			}
			return sc.kind == xmlStart
		case "instrText", "delInstrText":
			isDelInstr := sc.isLocal("delInstrText")
			txt := ""
			if sc.kind == xmlStart {
				txt = sc.readElementText()
			}
			if n := len(p.fieldStack); n > 0 && p.fieldStack[n-1].phase == 0 {
				p.fieldStack[n-1].instr.WriteString(txt)
				if isDelInstr {
					p.fieldStack[n-1].isDeletedInstr = true
				}
				p.fieldStack[n-1].instrRuns = append(p.fieldStack[n-1].instrRuns, docxRawChild{rPr: rPr, text: txt, linkURI: effLink(), deletedFieldInstr: isDelInstr})
			} else if isDelInstr && txt != "" {
				*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, fieldInstr: txt, deletedFieldInstr: true, linkURI: effLink()})
			}
			return sc.kind == xmlStart
		case "t", "delText":
			txt := ""
			if sc.kind == xmlStart {
				txt = sc.readElementText()
			}
			if p.isFieldSuppressingText() {
				return sc.kind == xmlStart
			}
			if n := len(p.fieldStack); n > 0 && txt != "" {
				p.fieldStack[n-1].hasResultText = true
			}
			if txt != "" {
				if len(*rawRuns) > 0 {
					last := &(*rawRuns)[len(*rawRuns)-1]
					if last.noteCustomMarkFollows && last.noteCustomMark == "" && (last.footnoteID > 0 || last.endnoteID > 0) {
						last.noteCustomMark = txt
						return sc.kind == xmlStart
					}
				}
				var bmNames []string
				if !sc.isLocal("delText") && len(p.activeBookmarks) > 0 {
					bmNames = make([]string, 0, len(p.activeBookmarks))
					for _, bmName := range p.activeBookmarks {
						sb := p.bookmarkTexts[bmName]
						if sb == nil {
							sb = &strings.Builder{}
							p.bookmarkTexts[bmName] = sb
						}
						sb.WriteString(txt)
						bmNames = append(bmNames, bmName)
					}
					sort.Strings(bmNames)
				}
				var cids []int
				if len(p.activeComments) > 0 {
					cids = append([]int(nil), p.activeComments...)
				}
				*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, text: txt, linkURI: effLink(), bookmarks: bmNames, commentIDs: cids})
			}
			return sc.kind == xmlStart
		case "commentReference":
			if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
				if len(*rawRuns) > 0 {
					last := &(*rawRuns)[len(*rawRuns)-1]
					last.commentIDs = docxAppendUniqueInt(last.commentIDs, int(v))
				}
			}
		case "sym":
			if !p.isFieldSuppressingText() {
				symFont := sc.attrValue("font")
				chHex := strings.TrimSpace(sc.attrValue("char"))
				if code, err := strconv.ParseUint(chHex, 16, 32); err == nil && code > 0 {
					r := rune(code)
					if isSymbolFontFamily(symFont) {
						r = mapSymbolFontRune(symFont, r)
					}
					srPr := rPr
					if symFont != "" && !isSymbolFontFamily(symFont) {
						srPr.hasFontAscii = true
						srPr.fontAscii = symFont
					}
					*rawRuns = append(*rawRuns, docxRawChild{rPr: srPr, text: string(r), linkURI: effLink()})
				}
			}
		case "pgNum":
			if !p.isFieldSuppressingText() {
				*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, text: docxFieldPageToken, linkURI: effLink(), fieldInstr: "PAGE"})
			}
		case "noBreakHyphen":
			if !p.isFieldSuppressingText() {
				*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, text: "\u2011", linkURI: effLink()})
			}
		case "softHyphen":
			if !p.isFieldSuppressingText() {
				*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, text: "\u00AD", linkURI: effLink()})
			}
		case "tab":
			if !p.isFieldSuppressingText() {
				*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, tab: true, linkURI: effLink()})
			}
		case "ptab":
			if !p.isFieldSuppressingText() {
				*rawRuns = append(*rawRuns, docxRawChild{
					rPr:     rPr,
					linkURI: effLink(),
					ptab: &WordPosTab{
						Align:      strings.ToLower(strings.TrimSpace(sc.attrValue("alignment"))),
						RelativeTo: strings.ToLower(strings.TrimSpace(sc.attrValue("relativeTo"))),
						Leader:     strings.TrimSpace(sc.attrValue("leader")),
					},
				})
			}
		case "br":
			if !p.isFieldSuppressingText() {
				typ := strings.ToLower(strings.TrimSpace(sc.attrValue("type")))
				clr := strings.ToLower(strings.TrimSpace(sc.attrValue("clear")))
				switch typ {
				case "page":
					*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, pageBreak: true})
				case "column":
					*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, colBreak: true})
				default:
					*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, br: true, breakClear: clr})
				}
			}
		case "cr":
			if !p.isFieldSuppressingText() {
				*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, br: true})
			}
		case "footnoteReference":
			if !p.isFieldSuppressingText() {
				if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && v > 0 {
					cmf := parseXMLBoolAttr(sc.attrValue("customMarkFollows"))
					*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, footnoteID: int(v), noteCustomMarkFollows: cmf})
				}
			}
		case "endnoteReference":
			if !p.isFieldSuppressingText() {
				if v, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && v > 0 {
					cmf := parseXMLBoolAttr(sc.attrValue("customMarkFollows"))
					*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, endnoteID: int(v), noteCustomMarkFollows: cmf})
				}
			}
		case "footnoteRef":
			if !p.isFieldSuppressingText() {
				*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, isFootnoteRef: true})
			}
		case "endnoteRef":
			if !p.isFieldSuppressingText() {
				*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, isEndnoteRef: true})
			}
		case "ruby":
			if sc.kind == xmlStart {
				if !p.isFieldSuppressingText() {
					if rb := p.parseRubyElement(sc, part, effLink()); rb != nil {
						*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, ruby: rb, linkURI: effLink()})
					}
				} else {
					sc.skipElement()
				}
				return true
			}
		case "drawing":
			if sc.kind == xmlStart {
				items := p.parseDrawingItems(sc, part)
				if n := len(p.fieldStack); n > 0 && p.fieldStack[n-1].phase == 0 {
					for _, it := range items {
						p.fieldStack[n-1].instrRuns = append(p.fieldStack[n-1].instrRuns, docxRawChild{
							rPr:      rPr,
							img:      it.image,
							shape:    it.shape,
							chart:    it.chart,
							smartArt: it.smartArt,
							linkURI:  effLink(),
						})
					}
				} else if !p.isFieldSuppressingText() {
					for _, it := range items {
						*rawRuns = append(*rawRuns, docxRawChild{
							rPr:      rPr,
							img:      it.image,
							shape:    it.shape,
							chart:    it.chart,
							smartArt: it.smartArt,
							linkURI:  effLink(),
						})
					}
				}
				return true
			}
		case "pict":
			if sc.kind == xmlStart {
				vml := p.parsePictElement(sc, part)
				if vml != nil && !p.isFieldSuppressingText() {
					*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, vml: vml, linkURI: effLink()})
				}
				return true
			}
		case "object":
			if sc.kind == xmlStart {
				vml := p.parseObjectElement(sc, part)
				if vml != nil && !p.isFieldSuppressingText() {
					*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, vml: vml, linkURI: effLink()})
				}
				return true
			}
		case "control":
			ctrl := p.parseControlElement(sc, part)
			if ctrl != nil && !p.isFieldSuppressingText() {
				*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, control: ctrl, linkURI: effLink()})
			}
			return true
		case "signatureLine":
			sl := docxParseSignatureLineAttrs(sc)
			if sl != nil && !p.isFieldSuppressingText() {
				*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, signatureLine: sl, linkURI: effLink()})
			}
			if sc.kind == xmlStart {
				sc.skipElement()
				return true
			}
			return false
		case "AlternateContent":
			if sc.kind == xmlStart {
				docxScanAlternateContent(sc, func(bSc *xmlScanner) bool {
					before := len(*rawRuns)
					bDepth := 1
					for bDepth > 0 && bSc.next() {
						switch bSc.kind {
						case xmlStart, xmlSelfClose:
							if bDepth == 1 && handleRunChild(bSc) {
								continue
							}
							if bSc.kind == xmlStart {
								bDepth++
							}
						case xmlEnd:
							bDepth--
						}
					}
					return len(*rawRuns) > before
				})
				return true
			}
		}
		return false
	}
	rDepth := 1
	for rDepth > 0 && runSc.next() {
		switch runSc.kind {
		case xmlStart, xmlSelfClose:
			if rDepth == 1 && handleRunChild(runSc) {
				continue
			}
			if runSc.kind == xmlStart {
				rDepth++
			}
		case xmlEnd:
			rDepth--
		}
	}
}

// parseInlineContainer 递归展开段落级内联容器（p/hyperlink/ins/moveTo/sdt/smartTag/customXml/AlternateContent）
// 入参: sc XML扫描器, part 当前部件路径, linkURI 外层超链接URI, rawRuns 原始子项收集切片指针, paraBookmarks 段落书签切片指针, mathParaOut 独立公式段落输出二级指针, directPPr 段落直接属性指针, sectOut 分节规格输出二级指针
func (p *docxParser) parseInlineContainer(sc *xmlScanner, part, linkURI string, rawRuns *[]docxRawChild, paraBookmarks *[]string, mathParaOut **WordMath, directPPr *docxPPr, sectOut **docxSectSpec) {
	if p.parseDepth >= docxMaxParseDepth {
		sc.skipElement()
		return
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	var handleChild func(s *xmlScanner) bool
	handleChild = func(s *xmlScanner) bool {
		switch string(s.local) {
		case "pPr":
			if directPPr != nil && s.kind == xmlStart {
				docxMergePPr(directPPr, p.parsePPr(s, sectOut))
				return true
			}
		case "r":
			if s.kind == xmlStart {
				p.parseSingleRun(s, part, linkURI, rawRuns)
				return true
			}
		case "hyperlink":
			if s.kind == xmlStart {
				uri := linkURI
				rid := s.attrValue("r:id")
				if rid == "" {
					rid = s.attrValue("id")
				}
				if rid != "" {
					if resolved, ok := p.pkg.resolveRel(part, rid); ok {
						uri = resolved
					}
				} else if anchor := s.attrValue("anchor"); anchor != "" {
					uri = "#" + anchor
				}
				p.parseInlineContainer(s, part, uri, rawRuns, paraBookmarks, mathParaOut, nil, nil)
				return true
			}
		case "fldSimple":
			if s.kind == xmlStart {
				rawInstr := s.attrValue("instr")
				var sub []docxRawChild
				p.parseInlineContainer(s, part, linkURI, &sub, paraBookmarks, mathParaOut, nil, nil)
				var cached strings.Builder
				for _, ch := range sub {
					cached.WriteString(ch.text)
				}
				txt, uri, suppress, fInstr, fFmt := p.evalFieldInstruction(rawInstr, cached.String())
				if suppress {
					var rPr docxRPr
					if len(sub) > 0 {
						rPr = sub[0].rPr
					}
					lk := uri
					if lk == "" {
						lk = linkURI
					}
					if txt != "" {
						*rawRuns = append(*rawRuns, docxRawChild{rPr: rPr, text: txt, linkURI: lk, fieldInstr: fInstr, fieldFormat: fFmt})
					}
				} else {
					if uri != "" {
						for i := range sub {
							if sub[i].linkURI == "" {
								sub[i].linkURI = uri
							}
						}
					}
					if strings.HasPrefix(strings.TrimSpace(fInstr), "=") {
						if len(sub) > 0 {
							sub[0].fieldInstr = fInstr
							sub[0].fieldFormat = fFmt
							*rawRuns = append(*rawRuns, sub[0])
						} else {
							*rawRuns = append(*rawRuns, docxRawChild{linkURI: linkURI, fieldInstr: fInstr, fieldFormat: fFmt})
						}
					} else {
						if fInstr != "" && len(sub) > 0 {
							sub[0].fieldInstr = fInstr
							sub[0].fieldFormat = fFmt
						}
						*rawRuns = append(*rawRuns, sub...)
					}
				}
				return true
			}
		case "ins":
			if s.kind == xmlStart {
				revID, _ := parseIntBytes(attrOrEmpty(s, "id"))
				rev := &WordRevision{
					Type:   "ins",
					ID:     int(revID),
					Author: s.attrValue("author"),
					Date:   s.attrValue("date"),
				}
				before := len(*rawRuns)
				p.parseInlineContainer(s, part, linkURI, rawRuns, paraBookmarks, mathParaOut, nil, nil)
				for i := before; i < len(*rawRuns); i++ {
					if (*rawRuns)[i].revision == nil {
						rcp := *rev
						(*rawRuns)[i].revision = &rcp
					}
				}
				return true
			}
		case "del":
			if s.kind == xmlStart {
				revID, _ := parseIntBytes(attrOrEmpty(s, "id"))
				rev := &WordRevision{
					Type:   "del",
					ID:     int(revID),
					Author: s.attrValue("author"),
					Date:   s.attrValue("date"),
				}
				before := len(*rawRuns)
				p.parseInlineContainer(s, part, linkURI, rawRuns, paraBookmarks, mathParaOut, nil, nil)
				for i := before; i < len(*rawRuns); i++ {
					if (*rawRuns)[i].revision == nil {
						rcp := *rev
						(*rawRuns)[i].revision = &rcp
					}
				}
				return true
			}
		case "moveTo":
			if s.kind == xmlStart {
				rev := docxParseRevisionAttr(s, "moveTo")
				before := len(*rawRuns)
				p.parseInlineContainer(s, part, linkURI, rawRuns, paraBookmarks, mathParaOut, nil, nil)
				for i := before; i < len(*rawRuns); i++ {
					if (*rawRuns)[i].revision == nil {
						rcp := *rev
						(*rawRuns)[i].revision = &rcp
					}
				}
				return true
			}
		case "moveFrom":
			if s.kind == xmlStart {
				rev := docxParseRevisionAttr(s, "moveFrom")
				before := len(*rawRuns)
				p.parseInlineContainer(s, part, linkURI, rawRuns, paraBookmarks, mathParaOut, nil, nil)
				for i := before; i < len(*rawRuns); i++ {
					if (*rawRuns)[i].revision == nil {
						rcp := *rev
						(*rawRuns)[i].revision = &rcp
					}
				}
				return true
			}
		case "permStart", "permEnd":
			idVal, _ := parseIntBytes(attrOrEmpty(s, "id"))
			colF, _ := parseIntBytes(attrOrEmpty(s, "colFirst"))
			colL, _ := parseIntBytes(attrOrEmpty(s, "colLast"))
			pr := WordPermRange{
				ID:       int(idVal),
				EdGrp:    s.attrValue("edGrp"),
				Ed:       s.attrValue("ed"),
				ColFirst: int(colF),
				ColLast:  int(colL),
				End:      s.isLocal("permEnd"),
			}
			*rawRuns = append(*rawRuns, docxRawChild{permRanges: []WordPermRange{pr}})
			if s.kind == xmlStart {
				s.skipElement()
				return true
			}
			return false
		case "moveFromRangeStart", "moveFromRangeEnd", "moveToRangeStart", "moveToRangeEnd":
			local := string(s.local)
			idVal, _ := parseIntBytes(attrOrEmpty(s, "id"))
			isEnd := strings.HasSuffix(local, "End")
			mType := "moveFrom"
			if strings.HasPrefix(local, "moveTo") {
				mType = "moveTo"
			}
			mr := WordMoveRange{
				Type:   mType,
				ID:     int(idVal),
				Name:   s.attrValue("name"),
				Author: s.attrValue("author"),
				Date:   s.attrValue("date"),
				End:    isEnd,
			}
			*rawRuns = append(*rawRuns, docxRawChild{moveRanges: []WordMoveRange{mr}})
			if s.kind == xmlStart {
				s.skipElement()
				return true
			}
			return false
		case "smartTag", "customXml":
			if s.kind == xmlStart {
				p.parseInlineContainer(s, part, linkURI, rawRuns, paraBookmarks, mathParaOut, nil, nil)
				return true
			}
		case "commentRangeStart":
			if v, ok := parseIntBytes(attrOrEmpty(s, "id")); ok {
				p.activeComments = docxAppendUniqueInt(p.activeComments, int(v))
			}
		case "commentRangeEnd":
			if v, ok := parseIntBytes(attrOrEmpty(s, "id")); ok {
				p.activeComments = docxRemoveInt(p.activeComments, int(v))
			}
		case "sdt":
			if s.kind == xmlStart {
				p.parseInlineSDT(s, part, linkURI, rawRuns, paraBookmarks, mathParaOut)
				return true
			}
		case "oMathPara":
			if mp := docxParseWordMath(s); mp != nil {
				mp.Display = true
				if mathParaOut != nil {
					*mathParaOut = mp
				} else {
					*rawRuns = append(*rawRuns, docxRawChild{math: mp, linkURI: linkURI})
				}
				return true
			}
		case "oMath":
			if m := docxParseWordMath(s); m != nil {
				m.Display = false
				*rawRuns = append(*rawRuns, docxRawChild{
					math:    m,
					linkURI: linkURI,
				})
				return true
			}
		case "control":
			ctrl := p.parseControlElement(s, part)
			if ctrl != nil {
				*rawRuns = append(*rawRuns, docxRawChild{control: ctrl, linkURI: linkURI})
			}
			return true
		case "bookmarkStart":
			id := s.attrValue("id")
			name := s.attrValue("name")
			if name != "" && name != "_GoBack" {
				p.activeBookmarks[id] = name
				p.bookmarks = append(p.bookmarks, WordBookmark{ID: id, Name: name})
				if paraBookmarks != nil {
					*paraBookmarks = append(*paraBookmarks, name)
					p.boundBookmarks[name] = true
				}
			}
		case "bookmarkEnd":
			delete(p.activeBookmarks, s.attrValue("id"))
		case "AlternateContent":
			if s.kind == xmlStart {
				return docxScanAlternateContent(s, func(bSc *xmlScanner) bool {
					before := len(*rawRuns)
					hadMP := mathParaOut != nil && *mathParaOut != nil
					bDepth := 1
					for bDepth > 0 && bSc.next() {
						switch bSc.kind {
						case xmlStart, xmlSelfClose:
							if bDepth == 1 && handleChild(bSc) {
								continue
							}
							if bSc.kind == xmlStart {
								bDepth++
							}
						case xmlEnd:
							bDepth--
						}
					}
					return len(*rawRuns) > before || (mathParaOut != nil && !hadMP && *mathParaOut != nil)
				})
			}
		}
		return false
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && handleChild(sc) {
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// parseInlineSDT 解析段落内<w:sdt>内容控件并保留完整WordSDT元数据与勾选状态
// 入参: sc XML扫描器, part 当前部件路径, linkURI 外层超链接URI, rawRuns 原始子项收集切片指针, paraBookmarks 段落书签切片指针, mathParaOut 独立公式段落输出二级指针
func (p *docxParser) parseInlineSDT(sc *xmlScanner, part, linkURI string, rawRuns *[]docxRawChild, paraBookmarks *[]string, mathParaOut **WordMath) {
	var sdt *WordSDT
	var sub []docxRawChild
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.kind == xmlStart {
				if sc.isLocal("sdtPr") {
					sdt = p.parseSDTPr(sc)
					continue
				}
				if sc.isLocal("sdtEndPr") {
					sc.skipElement()
					continue
				}
				if sc.isLocal("sdtContent") {
					p.parseInlineContainer(sc, part, linkURI, &sub, paraBookmarks, mathParaOut, nil, nil)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	if sdt != nil && strings.EqualFold(sdt.Type, "checkbox") {
		sym := "☐"
		if sdt.Checked {
			sym = "☑"
		}
		hasText := false
		replaced := false
		for i := range sub {
			tr := strings.TrimSpace(sub[i].text)
			if tr != "" {
				hasText = true
				if tr == "☐" || tr == "☑" || tr == "☒" || tr == "\uF0A8" || tr == "\uF0FE" {
					sub[i].text = sym
					replaced = true
				}
			}
		}
		if !hasText && !replaced {
			sub = append(sub, docxRawChild{text: sym, linkURI: linkURI})
		}
	}
	if sdt != nil && (sdt.Tag != "" || sdt.Alias != "" || sdt.ID != "" || sdt.Type != "richText") {
		p.sdts = append(p.sdts, sdt)
		*rawRuns = append(*rawRuns, docxRawChild{sdt: sdt, sdtRaw: sub, linkURI: linkURI})
		return
	}
	*rawRuns = append(*rawRuns, sub...)
}

// parseParagraph 解析单个<w:p>段落及其全部文本Run、超链接、域、公式、拼音、书签与图文对象
// 入参: sc XML扫描器, part 当前部件路径, tctx 可选表格解析状态指针
// 返回: *WordParagraph 解析后的段落指针, *docxSectSpec 可选段内分节规格指针
func (p *docxParser) parseParagraph(sc *xmlScanner, part string, tctx *docxTableCtx) (*WordParagraph, *docxSectSpec) {
	p.paraSeq++
	curParaSeq := p.paraSeq
	var directPPr docxPPr
	var sectBreak *docxSectSpec
	var rawRuns []docxRawChild
	var paraBookmarks []string
	for _, bmName := range p.activeBookmarks {
		if !p.boundBookmarks[bmName] {
			paraBookmarks = append(paraBookmarks, bmName)
			p.boundBookmarks[bmName] = true
		}
	}
	var mathPara *WordMath
	p.parseInlineContainer(sc, part, "", &rawRuns, &paraBookmarks, &mathPara, &directPPr, &sectBreak)
	effP, baseR, markR, listLabel, listSuff, listAlign, numRPr, picBullet, numID, ilvl := p.resolveParagraphHierarchy(directPPr, tctx)
	align := effP.align
	if align == "" {
		if effP.bidi {
			align = "right"
		} else {
			align = "left"
		}
	}
	baseFontSize := docxDefaultFontSize
	if baseR.hasSize && baseR.sizePt > 0 {
		baseFontSize = baseR.sizePt
	}
	autoSp := 14.0
	if p.dontUseHTMLAutoSpacing {
		autoSp = 5.0
	}
	spaceBefore := effP.spaceBefore
	spaceBeforeLines := 0.0
	if effP.hasBeforeAutoSpacing && effP.beforeAutoSpacing {
		spaceBefore = autoSp
	} else if effP.hasSpaceBeforeLines {
		spaceBeforeLines = effP.spaceBeforeLines
		spaceBefore = effP.spaceBeforeLines * baseFontSize * 1.3
	}
	spaceAfter := effP.spaceAfter
	spaceAfterLines := 0.0
	if effP.hasAfterAutoSpacing && effP.afterAutoSpacing {
		spaceAfter = autoSp
	} else if effP.hasSpaceAfterLines {
		spaceAfterLines = effP.spaceAfterLines
		spaceAfter = effP.spaceAfterLines * baseFontSize * 1.3
	}
	indentLeft, indentRight, firstLine, leftChars, rightChars, firstLineChars, hangingChars := docxResolveParagraphIndents(effP, baseFontSize)
	outlineLvl := 0
	if effP.hasOutlineLvl && effP.outlineLvl >= 0 && effP.outlineLvl < 9 {
		outlineLvl = effP.outlineLvl + 1
	} else {
		sidLow := strings.ToLower(strings.TrimSpace(effP.styleID))
		if strings.HasPrefix(sidLow, "heading") {
			if n, err := strconv.Atoi(strings.TrimSpace(strings.TrimPrefix(sidLow, "heading"))); err == nil && n >= 1 && n <= 9 {
				outlineLvl = n
			}
		}
	}
	if outlineLvl >= 1 && outlineLvl <= 9 {
		p.headingCounters[outlineLvl-1]++
		for k := outlineLvl; k < 9; k++ {
			p.headingCounters[k] = 0
		}
	}
	var borders [4]*SceneStroke
	var borderStyles [4]string
	var borderSpace [4]float64
	var borderShadow [4]bool
	var expBorders [4]bool
	for i := 0; i < 4; i++ {
		if effP.borders[i].set {
			expBorders[i] = true
			borderSpace[i] = effP.borders[i].space
			borderShadow[i] = effP.borders[i].shadow
			if !effP.borders[i].none {
				borders[i] = effP.borders[i].stroke
				borderStyles[i] = effP.borders[i].style
			}
		}
	}
	var bdrBetween *SceneStroke
	bdrBetweenStyle := ""
	bdrBetweenSpace := 0.0
	if effP.borderBetween.set && !effP.borderBetween.none {
		bdrBetween = effP.borderBetween.stroke
		bdrBetweenStyle = effP.borderBetween.style
		bdrBetweenSpace = effP.borderBetween.space
	}
	var bdrBar *SceneStroke
	bdrBarStyle := ""
	bdrBarSpace := 0.0
	if effP.borderBar.set && !effP.borderBar.none {
		bdrBar = effP.borderBar.stroke
		bdrBarStyle = effP.borderBar.style
		bdrBarSpace = effP.borderBar.space
	}
	var widowPtr, snapPtr, kinsokuPtr, wordWrapPtr, autoDEPtr, autoDNPtr, hangPtr, topLinePtr, beforeAutoPtr, afterAutoPtr, adjustRightPtr *bool
	if effP.hasWidowControl {
		v := effP.widowControl
		widowPtr = &v
	}
	if effP.hasSnapToGrid {
		v := effP.snapToGrid
		snapPtr = &v
	}
	if effP.hasKinsoku {
		v := effP.kinsoku
		kinsokuPtr = &v
	}
	if effP.hasWordWrap {
		v := effP.wordWrap
		wordWrapPtr = &v
	}
	if effP.hasAutoSpaceDE {
		v := effP.autoSpaceDE
		autoDEPtr = &v
	}
	if effP.hasAutoSpaceDN {
		v := effP.autoSpaceDN
		autoDNPtr = &v
	}
	if effP.hasOverflowPunct {
		v := effP.overflowPunct
		hangPtr = &v
	}
	if effP.hasTopLinePunct {
		v := effP.topLinePunct
		topLinePtr = &v
	}
	if effP.hasBeforeAutoSpacing {
		v := effP.beforeAutoSpacing
		beforeAutoPtr = &v
	}
	if effP.hasAfterAutoSpacing {
		v := effP.afterAutoSpacing
		afterAutoPtr = &v
	}
	if effP.hasAdjustRightIndent {
		v := effP.adjustRightIndent
		adjustRightPtr = &v
	}
	var framePtr *WordFrame
	if effP.frame != nil {
		fr := *effP.frame
		framePtr = &fr
	}
	var paraCommentIDs []int
	for _, cid := range p.activeComments {
		paraCommentIDs = docxAppendUniqueInt(paraCommentIDs, cid)
	}
	for _, rc := range rawRuns {
		for _, cid := range rc.commentIDs {
			paraCommentIDs = docxAppendUniqueInt(paraCommentIDs, cid)
		}
	}
	var lblRun *WordRun
	if listLabel != "" {
		effNumR := p.resolveRunHierarchy(markR, numRPr)
		lr := p.buildWordRun(effNumR, listLabel, "")
		lblRun = &lr
	}
	mr := p.buildWordRun(markR, "", "")
	if directPPr.rPr.markRev != nil {
		mr.Revision = docxCloneRevision(directPPr.rPr.markRev)
	}
	para := &WordParagraph{
		StyleID:                   effP.styleID,
		OutlineLevel:              outlineLvl,
		ExplicitOutlineLevel:      directPPr.hasOutlineLvl,
		Align:                     align,
		TextAlign:                 effP.textAlign,
		SpaceBefore:               spaceBefore,
		SpaceAfter:                spaceAfter,
		SpaceBeforeLines:          spaceBeforeLines,
		SpaceAfterLines:           spaceAfterLines,
		BeforeAutoSpacing:         beforeAutoPtr,
		AfterAutoSpacing:          afterAutoPtr,
		LineSpacing:               effP.lineSpacing,
		LineRule:                  effP.lineRule,
		IndentLeft:                indentLeft,
		IndentRight:               indentRight,
		FirstLine:                 firstLine,
		LeftChars:                 leftChars,
		RightChars:                rightChars,
		FirstLineChars:            firstLineChars,
		HangingChars:              hangingChars,
		MirrorIndents:             effP.mirrorIndents,
		AdjustRightIndent:         adjustRightPtr,
		Collapsed:                 effP.collapsed,
		KeepNext:                  effP.keepNext,
		KeepLines:                 effP.keepLines,
		PageBreakBefore:           effP.pageBreakBefore,
		SuppressLineNumbers:       effP.suppressLineNums,
		SuppressAutoHyphens:       effP.suppressAutoHyph,
		TextBoxTightWrap:          effP.textBoxTightWrap,
		ListLabel:                 listLabel,
		ListSuffix:                listSuff,
		ListAlign:                 listAlign,
		ListLabelRun:              lblRun,
		ListBulletImage:           picBullet,
		MarkRun:                   &mr,
		ListID:                    numID,
		ListLevel:                 ilvl,
		Shading:                   effP.shading,
		ShadingPaint:              effP.shadingPaint,
		Borders:                   borders,
		BorderStyles:              borderStyles,
		BorderSpace:               borderSpace,
		BorderShadow:              borderShadow,
		BorderBetween:             bdrBetween,
		BorderBetweenStyle:        bdrBetweenStyle,
		BorderBetweenSpace:        bdrBetweenSpace,
		BorderBar:                 bdrBar,
		BorderBarStyle:            bdrBarStyle,
		BorderBarSpace:            bdrBarSpace,
		ExplicitBorders:           expBorders,
		ExplicitSpaceBefore:       directPPr.hasSpaceBefore || directPPr.hasSpaceBeforeLines || directPPr.hasBeforeAutoSpacing,
		ExplicitSpaceAfter:        directPPr.hasSpaceAfter || directPPr.hasSpaceAfterLines || directPPr.hasAfterAutoSpacing,
		ExplicitAlign:             directPPr.hasAlign,
		ExplicitIndentLeft:        directPPr.hasIndentLeft || directPPr.hasIndentLeftChars || directPPr.hasIndentStart || directPPr.hasIndentStartChars,
		ExplicitIndentRight:       directPPr.hasIndentRight || directPPr.hasIndentRightChars || directPPr.hasIndentEnd || directPPr.hasIndentEndChars,
		ExplicitFirstLine:         directPPr.hasFirstLine || directPPr.hasFirstLineChars || directPPr.hasHangingChars,
		ExplicitContextualSpacing: directPPr.hasContextualSpacing,
		ContextualSpacing:         effP.contextualSpacing,
		WidowControl:              widowPtr,
		SnapToGrid:                snapPtr,
		RTL:                       effP.bidi,
		Kinsoku:                   kinsokuPtr,
		WordWrap:                  wordWrapPtr,
		AutoSpaceDE:               autoDEPtr,
		AutoSpaceDN:               autoDNPtr,
		HangingPunct:              hangPtr,
		TopLinePunct:              topLinePtr,
		TabStops:                  effP.tabs,
		DropCap:                   effP.dropCap,
		Frame:                     framePtr,
		Bookmarks:                 paraBookmarks,
		CommentIDs:                paraCommentIDs,
		DivID:                     effP.divID,
		MathPara:                  mathPara,
		Revision:                  effP.pPrChange,
		Runs:                      make([]WordRun, 0, len(rawRuns)),
	}
	var topOutStart []int
	var convertRawRunsWithStarts func(list []docxRawChild) ([]WordRun, []int)
	convertRawRuns := func(list []docxRawChild) []WordRun {
		out, _ := convertRawRunsWithStarts(list)
		return out
	}
	convertRawRunsWithStarts = func(list []docxRawChild) ([]WordRun, []int) {
		out := make([]WordRun, 0, len(list))
		outStart := make([]int, len(list))
		outEnd := make([]int, len(list))
		var baseWR *WordRun
		fillPrevRunBase := func(rev *WordRevision) {
			if rev == nil || rev.PrevRun == nil {
				return
			}
			if baseWR == nil {
				tmp := p.buildWordRun(baseR, "", "")
				baseWR = &tmp
			}
			pr := rev.PrevRun
			if pr.FontSize <= 0 && baseWR.FontSize > 0 {
				pr.FontSize = baseWR.FontSize
			}
			if pr.FontFamily == "" && baseWR.FontFamily != "" {
				pr.FontFamily = baseWR.FontFamily
			}
			if pr.Color.A == 0 && !pr.ColorAuto {
				if baseWR.Color.A > 0 {
					pr.Color = baseWR.Color
				} else {
					pr.Color = gfxgo.Color{A: 1}
				}
			}
		}
		for idx, rc := range list {
			outStart[idx] = len(out)
			effR := p.resolveRunHierarchy(baseR, rc.rPr)
			fillPrevRunBase(effR.rPrChange)
			if rc.sdt != nil {
				rc.sdt.Runs = convertRawRuns(rc.sdtRaw)
				out = append(out, WordRun{SDT: rc.sdt})
				outEnd[idx] = len(out)
				continue
			}
			if rc.ruby != nil {
				rb := rc.ruby
				for _, br := range rb.baseRaw {
					brs := p.buildWordRuns(p.resolveRunHierarchy(baseR, br.rPr), br.text, br.linkURI)
					for bi := range brs {
						docxApplyWordRunDirectFlags(&brs[bi], br.rPr)
					}
					rb.Base = append(rb.Base, brs...)
				}
				for _, rr := range rb.rtRaw {
					rtRuns := p.buildWordRuns(p.resolveRunHierarchy(baseR, rr.rPr), rr.text, rr.linkURI)
					for i := range rtRuns {
						if rb.FontSize > 0 {
							rtRuns[i].FontSize = rb.FontSize
						}
						docxApplyWordRunDirectFlags(&rtRuns[i], rr.rPr)
					}
					rb.RT = append(rb.RT, rtRuns...)
				}
				wr := p.buildWordRun(effR, "", rc.linkURI)
				docxApplyWordRunDirectFlags(&wr, rc.rPr)
				wr.Ruby = rb
				wr.CommentIDs = rc.commentIDs
				wr.Revision = rc.revision
				out = append(out, wr)
				outEnd[idx] = len(out)
				continue
			}
			if rc.text != "" && !rc.tab && rc.ptab == nil && !rc.br && !rc.pageBreak && !rc.colBreak && rc.img == nil && rc.shape == nil && rc.math == nil && rc.chart == nil && rc.smartArt == nil && rc.vml == nil && rc.control == nil && rc.signatureLine == nil && rc.formField == nil && rc.footnoteID == 0 && rc.endnoteID == 0 && !rc.isFootnoteRef && !rc.isEndnoteRef && len(rc.moveRanges) == 0 && len(rc.permRanges) == 0 && !rc.deletedFieldInstr {
				splitRuns := p.buildWordRuns(effR, rc.text, rc.linkURI)
				var ifTrue, ifFalse []WordRun
				if len(rc.ifTrueRaw) > 0 {
					ifTrue = convertRawRuns(rc.ifTrueRaw)
				}
				if len(rc.ifFalseRaw) > 0 {
					ifFalse = convertRawRuns(rc.ifFalseRaw)
				}
				for i := range splitRuns {
					docxApplyWordRunDirectFlags(&splitRuns[i], rc.rPr)
					if i == 0 {
						splitRuns[i].FieldInstr = rc.fieldInstr
						splitRuns[i].FieldFormat = rc.fieldFormat
						splitRuns[i].DeletedFieldInstr = rc.deletedFieldInstr
					}
					switch rc.tocFieldRole {
					case "single":
						if len(splitRuns) == 1 {
							splitRuns[i].tocFieldRole = "single"
						} else if i == 0 {
							splitRuns[i].tocFieldRole = "begin"
						} else if i == len(splitRuns)-1 {
							splitRuns[i].tocFieldRole = "end"
						}
					case "begin":
						if i == 0 {
							splitRuns[i].tocFieldRole = "begin"
						}
					case "end":
						if i == len(splitRuns)-1 {
							splitRuns[i].tocFieldRole = "end"
						}
					}
					splitRuns[i].CommentIDs = rc.commentIDs
					splitRuns[i].BookmarkNames = append([]string(nil), rc.bookmarks...)
					if i == 0 && (len(ifTrue) > 0 || len(ifFalse) > 0) {
						splitRuns[i].IfTrueRuns = ifTrue
						splitRuns[i].IfFalseRuns = ifFalse
					}
					if rc.revision != nil {
						splitRuns[i].Revision = docxCloneRevision(rc.revision)
					}
				}
				out = append(out, splitRuns...)
				outEnd[idx] = len(out)
				continue
			}
			wr := p.buildWordRun(effR, rc.text, rc.linkURI)
			docxApplyWordRunDirectFlags(&wr, rc.rPr)
			wr.Tab = rc.tab
			wr.PTab = rc.ptab
			wr.Break = rc.br
			wr.BreakClear = rc.breakClear
			wr.PageBreak = rc.pageBreak
			wr.ColumnBreak = rc.colBreak
			wr.Image = rc.img
			wr.Shape = rc.shape
			wr.Math = rc.math
			wr.Chart = rc.chart
			wr.SmartArt = rc.smartArt
			wr.VML = rc.vml
			wr.Control = rc.control
			wr.SignatureLine = rc.signatureLine
			wr.FormField = rc.formField
			wr.FootnoteID = rc.footnoteID
			wr.EndnoteID = rc.endnoteID
			wr.NoteCustomMark = rc.noteCustomMark
			wr.NoteCustomMarkFollows = rc.noteCustomMarkFollows
			wr.IsFootnoteRef = rc.isFootnoteRef
			wr.IsEndnoteRef = rc.isEndnoteRef
			wr.FieldInstr = rc.fieldInstr
			wr.FieldFormat = rc.fieldFormat
			wr.DeletedFieldInstr = rc.deletedFieldInstr
			wr.MoveRanges = append([]WordMoveRange(nil), rc.moveRanges...)
			wr.PermRanges = append([]WordPermRange(nil), rc.permRanges...)
			wr.tocFieldRole = rc.tocFieldRole
			wr.BookmarkNames = rc.bookmarks
			wr.CommentIDs = rc.commentIDs
			if len(rc.ifTrueRaw) > 0 {
				wr.IfTrueRuns = convertRawRuns(rc.ifTrueRaw)
			}
			if len(rc.ifFalseRaw) > 0 {
				wr.IfFalseRuns = convertRawRuns(rc.ifFalseRaw)
			}
			if rc.revision != nil {
				wr.Revision = docxCloneRevision(rc.revision)
			}
			out = append(out, wr)
			outEnd[idx] = len(out)
		}
		for idx, rc := range list {
			if rc.fieldResultLen > 0 && outStart[idx] < outEnd[idx] {
				endRawIdx := idx + rc.fieldResultLen
				if endRawIdx > len(list) {
					endRawIdx = len(list)
				}
				if endRawIdx > idx {
					totalSpan := outEnd[endRawIdx-1] - outStart[idx]
					if totalSpan > 0 {
						out[outStart[idx]].fieldResultLen = totalSpan
					}
				}
			}
		}
		return out, outStart
	}
	para.Runs, topOutStart = convertRawRunsWithStarts(rawRuns)
	if len(p.fieldStack) > 0 && len(rawRuns) > 0 {
		for _, fr := range p.fieldStack {
			if fr.phase == 1 && fr.resultParaSeq == curParaSeq && fr.resultPara == nil && fr.resultStartIdx >= 0 && fr.resultStartIdx < len(topOutStart) {
				fr.resultPara = para
				fr.resultOutStart = topOutStart[fr.resultStartIdx]
			}
		}
	}
	return para, sectBreak
}

// parseTable 两趟解析<w:tbl>网格、条件样式、共享边框冲突仲裁、垂直合并跨度与表格公式
// 入参: sc XML扫描器, part 当前部件路径
// 返回: *WordTable 解析后的表格指针
func (p *docxParser) parseTable(sc *xmlScanner, part string) *WordTable {
	if p.parseDepth >= docxMaxParseDepth {
		sc.skipElement()
		return nil
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	nested := p.tableDepth > 0
	p.tableDepth++
	defer func() {
		p.tableDepth--
	}()
	var directTblPr docxTblPr
	var gridCols []float64
	var gridRev *WordRevision
	var rawRows []docxRawTableRowTemp
	var scanTblRows func(s *xmlScanner, wrapSDT *WordSDT, sdtDepth int)
	scanTblRows = func(s *xmlScanner, wrapSDT *WordSDT, sdtDepth int) {
		if sdtDepth >= docxMaxParseDepth {
			s.skipElement()
			return
		}
		depth := 1
		for depth > 0 && s.next() {
			switch s.kind {
			case xmlStart, xmlSelfClose:
				if depth == 1 && s.kind == xmlStart {
					switch string(s.local) {
					case "tblPr":
						directTblPr = p.parseTblPr(s)
						continue
					case "tblGrid":
						gDepth := 1
						for gDepth > 0 && s.next() {
							switch s.kind {
							case xmlStart, xmlSelfClose:
								if gDepth == 1 && s.isLocal("gridCol") {
									if v, ok := parseFloatBytes(attrOrEmpty(s, "w")); ok && v > 0 {
										gridCols = append(gridCols, twipsToPt(v))
									}
								} else if gDepth == 1 && s.isLocal("tblGridChange") {
									rev := docxParseRevisionAttr(s, "tblGridChange")
									if s.kind == xmlStart {
										gcDepth := 1
										for gcDepth > 0 && s.next() {
											switch s.kind {
											case xmlStart, xmlSelfClose:
												if s.isLocal("gridCol") {
													if v, ok := parseFloatBytes(attrOrEmpty(s, "w")); ok && v > 0 {
														rev.PrevGridCols = append(rev.PrevGridCols, twipsToPt(v))
													}
												}
												if s.kind == xmlStart {
													gcDepth++
												}
											case xmlEnd:
												gcDepth--
											}
										}
										gridRev = rev
										continue
									}
									gridRev = rev
								}
								if s.kind == xmlStart {
									gDepth++
								}
							case xmlEnd:
								gDepth--
							}
						}
						continue
					case "tr":
						rr := p.captureTableRowRaw(s)
						if wrapSDT != nil {
							rr.sdt = wrapSDT
						}
						rawRows = append(rawRows, rr)
						continue
					case "sdt":
						var curSDT *WordSDT
						sDepth := 1
						for sDepth > 0 && s.next() {
							switch s.kind {
							case xmlStart, xmlSelfClose:
								if sDepth == 1 && s.kind == xmlStart {
									if s.isLocal("sdtPr") {
										curSDT = p.parseSDTPr(s)
										if curSDT != nil && wrapSDT != nil {
											curSDT.OuterSDT = wrapSDT
										}
										if curSDT != nil {
											p.sdts = append(p.sdts, curSDT)
										}
										continue
									}
									if s.isLocal("sdtEndPr") {
										s.skipElement()
										continue
									}
									if s.isLocal("sdtContent") {
										effSDT := curSDT
										if effSDT == nil {
											effSDT = wrapSDT
										}
										scanTblRows(s, effSDT, sdtDepth+1)
										continue
									}
								}
								if s.kind == xmlStart {
									sDepth++
								}
							case xmlEnd:
								sDepth--
							}
						}
						continue
					}
				}
				if s.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				depth--
			}
		}
	}
	scanTblRows(sc, nil, 0)
	var effTblPr docxTblPr
	var tblStyle *docxStyle
	var tblConds map[string]*docxTblStyleCond
	sid := directTblPr.styleID
	if sid == "" {
		sid = p.defaultTableID
	}
	if sid != "" {
		tblStyle = p.styles[sid]
		if tblStyle == nil {
			if builtin := docxBuiltinTableStyle(sid, p.theme); builtin != nil {
				tblStyle = builtin
				p.styles[sid] = builtin
			}
		}
		for _, st := range p.resolveStyleChain(sid) {
			docxMergeTblPr(&effTblPr, st.tblPr)
		}
		tblConds = p.collectTableStyleConds(sid)
		if whole, ok := tblConds["wholeTable"]; ok && whole != nil {
			docxMergeTblPr(&effTblPr, whole.tblPr)
		}
	}
	docxMergeTblPr(&effTblPr, directTblPr)
	maxRowCells := 0
	for _, rr := range rawRows {
		if len(rr.cells) > maxRowCells {
			maxRowCells = len(rr.cells)
		}
	}
	gridLimit := max(len(gridCols), maxRowCells)
	if gridLimit < 64 {
		gridLimit = 64
	}
	if gridLimit > docxMaxTableGridCols {
		gridLimit = docxMaxTableGridCols
	}
	numCols := min(len(gridCols), docxMaxTableGridCols)
	for ri := range rawRows {
		rawRows[ri].gridBefore = docxClampGridCount(rawRows[ri].gridBefore, gridLimit)
		rawRows[ri].gridAfter = docxClampGridCount(rawRows[ri].gridAfter, gridLimit)
		rowCols := rawRows[ri].gridBefore + rawRows[ri].gridAfter
		for ci := range rawRows[ri].cells {
			span := max(docxClampGridCount(rawRows[ri].cells[ci].gridSpan, gridLimit), 1)
			rawRows[ri].cells[ci].gridSpan = span
			rowCols += span
			if rowCols > docxMaxTableGridCols {
				rowCols = docxMaxTableGridCols
				break
			}
		}
		if rowCols > numCols {
			numCols = rowCols
		}
	}
	rowCount := len(rawRows)
	preRowSpans := make([][]int, rowCount)
	type rawCellRef struct {
		ri int
		ci int
	}
	activePre := make(map[int]rawCellRef)
	for ri, rr := range rawRows {
		preRowSpans[ri] = make([]int, len(rr.cells))
		col := rr.gridBefore
		seen := make(map[rawCellRef]bool)
		for ci, rc := range rr.cells {
			span := max(rc.gridSpan, 1)
			if rc.vMerge == "continue" {
				preRowSpans[ri][ci] = 1
				if ref, ok := activePre[col]; ok && !seen[ref] {
					seen[ref] = true
					preRowSpans[ref.ri][ref.ci]++
				}
			} else {
				preRowSpans[ri][ci] = 1
				for c := col; c < col+span && c < docxMaxTableGridCols; c++ {
					activePre[c] = rawCellRef{ri: ri, ci: ci}
				}
			}
			col += span
		}
	}
	var tblBorders [6]*SceneStroke
	var tblBorderStyles [6]string
	var tblExpBorders [6]bool
	for i := 0; i < 6; i++ {
		if effTblPr.borders[i].set {
			tblExpBorders[i] = true
			if !effTblPr.borders[i].none {
				tblBorders[i] = effTblPr.borders[i].stroke
				tblBorderStyles[i] = effTblPr.borders[i].style
			}
		}
	}
	defPad := [4]float64{docxDefaultCellPadTB, docxDefaultCellPadLR, docxDefaultCellPadTB, docxDefaultCellPadLR}
	var hasDefPad [4]bool
	for i := 0; i < 4; i++ {
		if effTblPr.hasCellMar[i] {
			defPad[i] = effTblPr.cellMar[i]
			hasDefPad[i] = true
		}
	}
	align := effTblPr.align
	if align == "" {
		align = "left"
	}
	rowBandSize := effTblPr.rowBandSize
	if rowBandSize <= 0 {
		rowBandSize = 1
	}
	colBandSize := effTblPr.colBandSize
	if colBandSize <= 0 {
		colBandSize = 1
	}
	var tblLook *WordTableLook
	if effTblPr.hasLook {
		tblLook = &WordTableLook{
			FirstRow: effTblPr.look.firstRow,
			LastRow:  effTblPr.look.lastRow,
			FirstCol: effTblPr.look.firstColumn,
			LastCol:  effTblPr.look.lastColumn,
			NoHBand:  effTblPr.look.noHBand,
			NoVBand:  effTblPr.look.noVBand,
		}
	}
	tbl := &WordTable{
		ColWidths:         gridCols,
		Align:             align,
		Indent:            effTblPr.indent,
		Rows:              make([]WordTableRow, len(rawRows)),
		Borders:           tblBorders,
		ExplicitBorders:   tblExpBorders,
		BorderStyles:      tblBorderStyles,
		Width:             effTblPr.width,
		WidthType:         effTblPr.widthType,
		LayoutFixed:       effTblPr.layoutFixed,
		HasLayout:         effTblPr.hasLayoutFixed,
		CellSpacing:       effTblPr.cellSpacing,
		DefaultPadding:    defPad,
		HasDefaultPadding: hasDefPad,
		Floating:          effTblPr.floating,
		Shading:           effTblPr.shading,
		ShadingPaint:      effTblPr.shadingPaint,
		StyleID:           sid,
		Caption:           effTblPr.caption,
		Description:       effTblPr.description,
		RTL:               effTblPr.bidiVisual,
		Look:              tblLook,
		Revision:          effTblPr.tblPrChange,
		GridRevision:      gridRev,
	}
	parseRows := func() {
		for ri, rr := range rawRows {
			wRow := WordTableRow{
				Height:      rr.height,
				ExactHeight: rr.exactHeight,
				CantSplit:   rr.cantSplit,
				IsHeader:    rr.isHeader,
				GridBefore:  rr.gridBefore,
				GridAfter:   rr.gridAfter,
				WidthBefore: rr.widthBefore,
				WidthAfter:  rr.widthAfter,
				CnfStyle:    rr.cnf,
				HasCnfStyle: rr.hasCnf,
				SDT:         rr.sdt,
				Revision:    rr.revision,
				Cells:       make([]WordTableCell, 0, len(rr.cells)),
			}
			rowTblPr := effTblPr
			if tblStyle != nil {
				rowCtx := &docxTableCtx{
					tblStyle:    tblStyle,
					tblConds:    tblConds,
					tblPr:       effTblPr,
					rowIdx:      ri,
					rowCount:    rowCount,
					colIdx:      0,
					colCount:    numCols,
					colSpan:     1,
					rowSpan:     1,
					rowBandSize: rowBandSize,
					colBandSize: colBandSize,
					hasCnf:      rr.hasCnf,
					cnf:         rr.cnf,
					rowOnly:     true,
				}
				for _, cond := range p.resolveTableConds(rowCtx) {
					docxMergeTblPr(&rowTblPr, cond.tblPr)
					if cond.trPr.has {
						if cond.trPr.isHeader && !wRow.IsHeader {
							wRow.IsHeader = true
						}
						if cond.trPr.cantSplit && !wRow.CantSplit {
							wRow.CantSplit = true
						}
						if wRow.Height == 0 && cond.trPr.height > 0 {
							wRow.Height = cond.trPr.height
							wRow.ExactHeight = cond.trPr.exactHeight
						}
					}
				}
			}
			if rr.hasTblPrEx {
				docxMergeTblPr(&rowTblPr, rr.tblPrEx)
			}
			colCursor := rr.gridBefore
			for ci, rc := range rr.cells {
				hasCnf := rr.hasCnf
				cnf := rr.cnf
				if rc.hasCnf {
					hasCnf = true
					cnf = rc.cnf
				}
				preSpan := max(rc.gridSpan, 1)
				preRSpan := max(preRowSpans[ri][ci], 1)
				tctx := &docxTableCtx{
					tblStyle:    tblStyle,
					tblConds:    tblConds,
					tblPr:       rowTblPr,
					rowIdx:      ri,
					rowCount:    rowCount,
					colIdx:      colCursor,
					colCount:    numCols,
					colSpan:     preSpan,
					rowSpan:     preRSpan,
					rowBandSize: rowBandSize,
					colBandSize: colBandSize,
					hasCnf:      hasCnf,
					cnf:         cnf,
				}
				parsedCell := p.parseCapturedTableCell(rc.rawXML, part, tctx)
				span := 1
				if parsedCell.tcPr.hasSpan && parsedCell.tcPr.gridSpan > 1 {
					span = parsedCell.tcPr.gridSpan
				}
				if parsedCell.tcPr.hasCnf {
					tctx.hasCnf = true
					tctx.cnf = parsedCell.tcPr.cnf
				}
				tctx.colSpan = span
				cellTblPr := rowTblPr
				var effTc docxTcPr
				if tblStyle != nil {
					for _, st := range p.resolveStyleChain(tblStyle.id) {
						docxMergeTcPr(&effTc, st.tcPr)
					}
					for _, cond := range p.resolveTableConds(tctx) {
						docxMergeTblPr(&cellTblPr, cond.tblPr)
						docxMergeTcPr(&effTc, cond.tcPr)
					}
				}
				if rr.hasTblPrEx {
					docxMergeTblPr(&cellTblPr, rr.tblPrEx)
				}
				docxMergeTcPr(&effTc, parsedCell.tcPr)
				pad := defPad
				var hasPad [4]bool
				for i := 0; i < 4; i++ {
					if cellTblPr.hasCellMar[i] {
						pad[i] = cellTblPr.cellMar[i]
					}
				}
				for i := 0; i < 4; i++ {
					if effTc.hasMar[i] {
						pad[i] = effTc.mar[i]
						hasPad[i] = true
					}
				}
				var cBorders [4]*SceneStroke
				var cStyles [4]string
				var cExpBorders [4]bool
				var cSpecs [4]docxBorderSpec
				for side := 0; side < 4; side++ {
					if effTc.borders[side].set {
						cExpBorders[side] = true
						spec := effTc.borders[side]
						spec.fromCell = true
						cSpecs[side] = spec
						if !spec.none {
							cBorders[side] = spec.stroke
							cStyles[side] = spec.style
						}
						continue
					}
					var inherited docxBorderSpec
					fromInH := false
					switch side {
					case 0:
						if ri == 0 {
							inherited = cellTblPr.borders[0]
						} else if effTc.insideH.set {
							inherited = effTc.insideH
							fromInH = true
						} else {
							inherited = cellTblPr.borders[4]
							fromInH = true
						}
					case 1:
						if ci == len(rr.cells)-1 || colCursor+span >= numCols-rr.gridAfter {
							inherited = cellTblPr.borders[1]
						} else if effTc.insideV.set {
							inherited = effTc.insideV
						} else {
							inherited = cellTblPr.borders[5]
						}
					case 2:
						if ri == rowCount-1 {
							inherited = cellTblPr.borders[2]
						} else if effTc.insideH.set {
							inherited = effTc.insideH
							fromInH = true
						} else {
							inherited = cellTblPr.borders[4]
							fromInH = true
						}
					case 3:
						if ci == 0 || colCursor == rr.gridBefore {
							inherited = cellTblPr.borders[3]
						} else if effTc.insideV.set {
							inherited = effTc.insideV
						} else {
							inherited = cellTblPr.borders[5]
						}
					}
					inherited.fromInsideH = fromInH
					cSpecs[side] = inherited
					if inherited.set && !inherited.none {
						cBorders[side] = inherited.stroke
						cStyles[side] = inherited.style
					}
				}
				var diagTL, diagTR *SceneStroke
				diagTLStyle, diagTRStyle := "", ""
				if effTc.diagTL2BR.set && !effTc.diagTL2BR.none {
					diagTL = effTc.diagTL2BR.stroke
					diagTLStyle = effTc.diagTL2BR.style
				}
				if effTc.diagTR2BL.set && !effTc.diagTR2BL.none {
					diagTR = effTc.diagTR2BL.stroke
					diagTRStyle = effTc.diagTR2BL.style
				}
				shd := effTc.shading
				shdPaint := effTc.shadingPaint
				if !effTc.hasShading && cellTblPr.hasShading {
					shd = cellTblPr.shading
					shdPaint = cellTblPr.shadingPaint
				}
				vAlign := effTc.vAlign
				if vAlign == "" {
					vAlign = "top"
				}
				w := 0.0
				wPct := 0.0
				wType := ""
				if effTc.hasWidth {
					wType = effTc.widthType
					if effTc.widthType == "pct" {
						wPct = effTc.width
					} else if effTc.widthType == "dxa" {
						w = effTc.width
					}
				}
				vCont := effTc.hasVMerge && effTc.vMerge == "continue"
				wRow.Cells = append(wRow.Cells, WordTableCell{
					Width:           w,
					WidthType:       wType,
					WidthPct:        wPct,
					ColSpan:         span,
					RowSpan:         1,
					VMergeContinue:  vCont,
					VAlign:          vAlign,
					Shading:         shd,
					ShadingPaint:    shdPaint,
					Borders:         cBorders,
					BorderStyles:    cStyles,
					ExplicitBorders: cExpBorders,
					Padding:         pad,
					HasPadding:      hasPad,
					DiagTLBR:        diagTL,
					DiagBLTR:        diagTR,
					DiagTLBRStyle:   diagTLStyle,
					DiagBLTRStyle:   diagTRStyle,
					TextDirection:   effTc.textDirection,
					NoWrap:          effTc.noWrap,
					FitText:         effTc.fitText,
					HideMark:        effTc.hideMark,
					CnfStyle:        effTc.cnf,
					HasCnfStyle:     effTc.hasCnf,
					SDT:             rc.sdt,
					Revision:        effTc.tcPrChange,
					CellRevision:    effTc.cellRev,
					Blocks:          parsedCell.blocks,
					borderSpecs:     cSpecs,
				})
				colCursor += span
			}
			tbl.Rows[ri] = wRow
		}
	}
	if nested {
		p.withIsolatedNumState(parseRows)
	} else {
		parseRows()
	}
	docxComputeTableRowSpans(tbl)
	docxResolveTableSharedBorders(tbl)
	p.resolveTableFormulas(tbl)
	return tbl
}

// captureTableRowRaw 在表格第一趟扫描中捕获单行trPr与全部单元格原始XML（按XML深度严格隔离嵌套子表属性并保留单元格级SDT）
// 入参: sc XML扫描器
// 返回: docxRawTableRowTemp 捕获的原始表格行临时结构
func (p *docxParser) captureTableRowRaw(sc *xmlScanner) docxRawTableRowTemp {
	var row docxRawTableRowTemp
	var scanCells func(s *xmlScanner, wrapSDT *WordSDT, sdtDepth int)
	scanCells = func(s *xmlScanner, wrapSDT *WordSDT, sdtDepth int) {
		if sdtDepth >= docxMaxParseDepth {
			s.skipElement()
			return
		}
		depth := 1
		for depth > 0 && s.next() {
			switch s.kind {
			case xmlStart, xmlSelfClose:
				if depth == 1 && s.kind == xmlStart {
					switch string(s.local) {
					case "trPr":
						p.parseTrPr(s, &row)
						continue
					case "tblPrEx":
						row.tblPrEx = p.parseTblPr(s)
						row.hasTblPrEx = true
						continue
					case "tc":
						raw := s.captureElementXML()
						span := 1
						vMerge := ""
						hasCnf := false
						var cnf uint16
						probe := newXMLScanner(raw)
						pDepth := 0
						inTcPr := false
						for probe.next() {
							switch probe.kind {
							case xmlStart:
								pDepth++
								if pDepth == 2 && probe.isLocal("tcPr") {
									inTcPr = true
								} else if inTcPr && pDepth == 3 {
									switch string(probe.local) {
									case "gridSpan":
										if v, ok := parseIntBytes(attrOrEmpty(probe, "val")); ok && v > 0 {
											span = max(docxClampGridCount(int(v), docxMaxTableGridCols), 1)
										}
									case "vMerge":
										val := strings.ToLower(strings.TrimSpace(probe.attrValue("val")))
										if val == "restart" {
											vMerge = "restart"
										} else {
											vMerge = "continue"
										}
									case "cnfStyle":
										if bits, ok := docxParseCnfStyle(probe); ok {
											hasCnf = true
											cnf = bits
										}
									}
								}
							case xmlSelfClose:
								if inTcPr && pDepth == 2 {
									switch string(probe.local) {
									case "gridSpan":
										if v, ok := parseIntBytes(attrOrEmpty(probe, "val")); ok && v > 0 {
											span = max(docxClampGridCount(int(v), docxMaxTableGridCols), 1)
										}
									case "vMerge":
										val := strings.ToLower(strings.TrimSpace(probe.attrValue("val")))
										if val == "restart" {
											vMerge = "restart"
										} else {
											vMerge = "continue"
										}
									case "cnfStyle":
										if bits, ok := docxParseCnfStyle(probe); ok {
											hasCnf = true
											cnf = bits
										}
									}
								}
							case xmlEnd:
								if inTcPr && pDepth == 2 && probe.isLocal("tcPr") {
									inTcPr = false
									pDepth = 0
									break
								}
								pDepth--
							}
							if pDepth == 0 && !inTcPr && probe.kind == xmlEnd {
								break
							}
						}
						row.cells = append(row.cells, docxRawTableCellTemp{rawXML: raw, gridSpan: span, vMerge: vMerge, hasCnf: hasCnf, cnf: cnf, sdt: wrapSDT})
						continue
					case "sdt":
						var curSDT *WordSDT
						sDepth := 1
						for sDepth > 0 && s.next() {
							switch s.kind {
							case xmlStart, xmlSelfClose:
								if sDepth == 1 && s.kind == xmlStart {
									if s.isLocal("sdtPr") {
										curSDT = p.parseSDTPr(s)
										if curSDT != nil && wrapSDT != nil {
											curSDT.OuterSDT = wrapSDT
										}
										if curSDT != nil {
											p.sdts = append(p.sdts, curSDT)
										}
										continue
									}
									if s.isLocal("sdtEndPr") {
										s.skipElement()
										continue
									}
									if s.isLocal("sdtContent") {
										effSDT := curSDT
										if effSDT == nil {
											effSDT = wrapSDT
										}
										scanCells(s, effSDT, sdtDepth+1)
										continue
									}
								}
								if s.kind == xmlStart {
									sDepth++
								}
							case xmlEnd:
								sDepth--
							}
						}
						continue
					}
				}
				if s.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				depth--
			}
		}
	}
	scanCells(sc, nil, 0)
	return row
}

// parseTrPr 解析<w:trPr>行高、禁止跨页拆分、重复表头、条件样式、行修订与gridBefore/gridAfter属性
// 入参: sc XML扫描器, row 目标原始表格行指针
func (p *docxParser) parseTrPr(sc *xmlScanner, row *docxRawTableRowTemp) {
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "trHeight":
					hRule := strings.ToLower(strings.TrimSpace(sc.attrValue("hRule")))
					if hRule != "auto" {
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
							row.height = twipsToPt(v)
						}
						if hRule == "exact" {
							row.exactHeight = true
						}
					}
				case "cnfStyle":
					if bits, ok := docxParseCnfStyle(sc); ok {
						row.hasCnf = true
						row.cnf = bits
					}
				case "cantSplit":
					row.cantSplit = docxParseOnOff(sc)
				case "tblHeader":
					row.isHeader = docxParseOnOff(sc)
				case "gridBefore":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						row.gridBefore = docxClampGridCount(int(v), docxMaxTableGridCols)
					}
				case "gridAfter":
					if v, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
						row.gridAfter = docxClampGridCount(int(v), docxMaxTableGridCols)
					}
				case "wBefore":
					if w, typ, ok := docxParseTblW(sc); ok && typ == "dxa" {
						row.widthBefore = w
					}
				case "wAfter":
					if w, typ, ok := docxParseTblW(sc); ok && typ == "dxa" {
						row.widthAfter = w
					}
				case "ins":
					row.revision = docxParseRevisionAttr(sc, "ins")
					if sc.kind == xmlStart {
						sc.skipElement()
						continue
					}
				case "del":
					row.revision = docxParseRevisionAttr(sc, "del")
					if sc.kind == xmlStart {
						sc.skipElement()
						continue
					}
				case "trPrChange":
					rev := docxParseRevisionAttr(sc, "trPrChange")
					if sc.kind == xmlStart {
						cDepth := 1
						for cDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if cDepth == 1 && sc.isLocal("trPr") {
									var prevRow docxRawTableRowTemp
									if sc.kind == xmlStart {
										p.parseTrPr(sc, &prevRow)
									}
									rev.PrevRow = &WordTableRow{
										Height:      prevRow.height,
										ExactHeight: prevRow.exactHeight,
										CantSplit:   prevRow.cantSplit,
										IsHeader:    prevRow.isHeader,
										GridBefore:  prevRow.gridBefore,
										GridAfter:   prevRow.gridAfter,
										WidthBefore: prevRow.widthBefore,
										WidthAfter:  prevRow.widthAfter,
									}
									if sc.kind == xmlStart {
										continue
									}
								}
								if sc.kind == xmlStart {
									cDepth++
								}
							case xmlEnd:
								cDepth--
							}
						}
						row.revision = rev
						continue
					}
					row.revision = rev
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// parseCapturedTableCell 在表格第二趟中按完整行列环境解析单个<w:tc>原始XML
// 入参: rawXML 单元格原始XML字节, part 当前部件路径, tctx 表格解析状态指针
// 返回: docxRawTableCellTemp 解析后的单元格临时结构
func (p *docxParser) parseCapturedTableCell(rawXML []byte, part string, tctx *docxTableCtx) docxRawTableCellTemp {
	var res docxRawTableCellTemp
	if len(rawXML) == 0 || p.parseDepth >= docxMaxParseDepth {
		return res
	}
	p.parseDepth++
	defer func() {
		p.parseDepth--
	}()
	sc := newXMLScanner(rawXML)
	for sc.next() {
		if sc.kind == xmlStart && sc.isLocal("tc") {
			break
		}
	}
	if sc.kind != xmlStart {
		return res
	}
	var handleCellNode func(s *xmlScanner) bool
	handleCellNode = func(s *xmlScanner) bool {
		switch string(s.local) {
		case "tcPr":
			if s.kind == xmlStart {
				res.tcPr = p.parseTcPr(s)
				return true
			}
		case "p":
			if s.kind == xmlStart {
				para, _ := p.parseParagraph(s, part, tctx)
				res.blocks = append(res.blocks, WordBlock{Kind: "paragraph", Paragraph: para})
			} else {
				res.blocks = append(res.blocks, WordBlock{Kind: "paragraph", Paragraph: p.emptyParagraph(tctx)})
			}
			return true
		case "tbl":
			if s.kind == xmlStart {
				subTbl := p.parseTable(s, part)
				if subTbl != nil {
					res.blocks = append(res.blocks, WordBlock{Kind: "table", Table: subTbl})
				}
				return true
			}
		case "oMathPara", "oMath":
			if node := parseOMMLMath(s); node != nil {
				para := p.emptyParagraph(tctx)
				para.MathPara = &WordMath{PlainText: ommlExtractPlainText(node), Display: node.Kind == ommlKindMathPara, Align: node.JC, node: node}
				res.blocks = append(res.blocks, WordBlock{Kind: "paragraph", Paragraph: para})
				return true
			}
		case "sdt":
			if s.kind == xmlStart {
				res.blocks = append(res.blocks, p.parseSDTBlocks(s, part, tctx)...)
				return true
			}
		case "altChunk":
			if ac := p.parseAltChunkElement(s, part); ac != nil {
				res.blocks = append(res.blocks, WordBlock{Kind: "altChunk", AltChunk: ac})
			}
			if s.kind == xmlStart {
				s.skipElement()
				return true
			}
			return false
		case "smartTag", "customXml":
			if s.kind == xmlStart {
				res.blocks = append(res.blocks, p.parseContainerBlocks(s, part, tctx)...)
				return true
			}
		case "ins", "del", "moveTo", "moveFrom":
			if s.kind == xmlStart {
				rev := docxParseRevisionAttr(s, string(s.local))
				sub := p.parseContainerBlocks(s, part, tctx)
				docxApplyBlockRevision(sub, rev)
				res.blocks = append(res.blocks, sub...)
				return true
			}
		case "AlternateContent":
			if s.kind == xmlStart {
				return docxScanAlternateContent(s, func(bSc *xmlScanner) bool {
					before := len(res.blocks)
					bDepth := 1
					for bDepth > 0 && bSc.next() {
						switch bSc.kind {
						case xmlStart, xmlSelfClose:
							if bDepth == 1 && handleCellNode(bSc) {
								continue
							}
							if bSc.kind == xmlStart {
								bDepth++
							}
						case xmlEnd:
							bDepth--
						}
					}
					return len(res.blocks) > before
				})
			}
		case "bookmarkStart":
			id := s.attrValue("id")
			name := s.attrValue("name")
			if name != "" && name != "_GoBack" {
				p.activeBookmarks[id] = name
				p.bookmarks = append(p.bookmarks, WordBookmark{ID: id, Name: name})
			}
		case "bookmarkEnd":
			delete(p.activeBookmarks, s.attrValue("id"))
		case "commentRangeStart":
			if v, ok := parseIntBytes(attrOrEmpty(s, "id")); ok {
				p.activeComments = docxAppendUniqueInt(p.activeComments, int(v))
			}
		case "commentRangeEnd":
			if v, ok := parseIntBytes(attrOrEmpty(s, "id")); ok {
				p.activeComments = docxRemoveInt(p.activeComments, int(v))
			}
		}
		return false
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && handleCellNode(sc) {
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return res
}

// run 执行整份WordDocument的多栏分节流式分页、脚注尾注、页眉页脚、垂直对齐、书签回填与场景组装
// 入参: ctx 取消Context
// 返回: []*PageScene 分页场景切片, []OutlineItem 大纲目录树, error 错误信息
func (e *docxLayoutEngine) run(ctx context.Context) ([]*PageScene, []OutlineItem, error) {
	e.prescanLinkedTextBoxes()
	for i := range e.doc.Footnotes {
		fn := &e.doc.Footnotes[i]
		if fn.ID > 0 {
			e.footnoteByID[fn.ID] = fn
		}
	}
	for i := range e.doc.Endnotes {
		en := &e.doc.Endnotes[i]
		if en.ID > 0 {
			e.endnoteByID[en.ID] = en
		}
	}
	sections := make([]*WordSection, 0, len(e.doc.Sections))
	for _, sec := range e.doc.Sections {
		if sec != nil {
			sections = append(sections, sec)
		}
	}
	if len(sections) == 0 {
		def := docxDefaultSection()
		sections = []*WordSection{&def}
	}
	e.sections = sections
	for si, sec := range sections {
		if err := ctx.Err(); err != nil {
			return nil, nil, err
		}
		fnProps := e.effectiveNoteProps(sec, true)
		if si == 0 || (fnProps != nil && strings.EqualFold(fnProps.Restart, "eachSect")) {
			start := 1
			if fnProps != nil && fnProps.Start > 0 {
				start = fnProps.Start
			}
			e.footnoteSeq = start - 1
		}
		enProps := e.effectiveNoteProps(sec, false)
		if si == 0 || (enProps != nil && strings.EqualFold(enProps.Restart, "eachSect")) {
			start := 1
			if enProps != nil && enProps.Start > 0 {
				start = enProps.Start
			}
			e.endnoteSeq = start - 1
		}
		e.secEndnotes = nil
		if sec.LineNumbers != nil {
			rst := strings.ToLower(strings.TrimSpace(sec.LineNumbers.Restart))
			if si == 0 || rst == "" || rst == "newpage" || rst == "newsection" {
				start := sec.LineNumbers.Start
				if start <= 0 {
					start = 1
				}
				e.lineNumCounter = start - 1
			}
		}
		sType := strings.ToLower(strings.TrimSpace(sec.SectionType))
		if si == 0 || e.curPage == nil {
			e.startPage(si, sec)
		} else if sType == "continuous" {
			e.startContinuousSection(ctx, si, sec)
		} else {
			e.finishColumnRegion(e.curPage)
			prev := e.curPage
			nextDisp := prev.dispPageNum + 1
			if sType == "oddpage" && nextDisp%2 == 0 {
				e.startBlankPadPage(prev.secIdx, prev.sec)
			} else if sType == "evenpage" && nextDisp%2 == 1 {
				e.startBlankPadPage(prev.secIdx, prev.sec)
			}
			e.startPage(si, sec)
		}
		e.layoutSectionBlocks(ctx, sec)
		for guard := 0; len(e.pendingFootnotes) > 0 && guard < 128; guard++ {
			beforeLen := len(e.pendingFootnotes)
			beforeH := e.pendingFootnotes[0].height
			e.startPage(si, sec)
			if len(e.pendingFootnotes) == beforeLen && len(e.pendingFootnotes) > 0 && e.pendingFootnotes[0].height >= beforeH-0.1 {
				break
			}
		}
		if enProps != nil && strings.EqualFold(enProps.Position, "sectEnd") && !sec.NoEndnote && len(e.secEndnotes) > 0 {
			e.renderSectionEndnotes(ctx, sec)
		}
	}
	e.renderEndnotesSection(ctx)
	e.flushLinkedTextBoxes()
	if len(e.pages) == 0 {
		def := docxDefaultSection()
		e.startPage(0, &def)
	}
	for _, pb := range e.pages {
		e.finishColumnRegion(pb)
		e.applySectionVerticalAlign(pb)
	}
	for i := range e.doc.Bookmarks {
		if loc, ok := e.lookupBookmark(e.doc.Bookmarks[i].Name); ok {
			e.doc.Bookmarks[i].Page = loc.page
			e.doc.Bookmarks[i].Top = loc.top
		}
	}
	secPageCounts := make(map[int]int)
	for _, pb := range e.pages {
		if !pb.isBlankPad {
			secPageCounts[pb.secIdx]++
		}
	}
	totalPages := len(e.pages)
	scenes := make([]*PageScene, totalPages)
	for i, pb := range e.pages {
		if err := ctx.Err(); err != nil {
			return nil, nil, err
		}
		secPages := secPageCounts[pb.secIdx]
		bgClr := e.renderPageBackgroundAndBorders(pb, i+1)
		e.renderColumnSeparators(pb)
		e.renderFootnotesForPage(pb)
		e.renderHeaderFooter(pb, i+1, totalPages, secPages)
		e.resolvePageFieldsAndLinks(pb, i+1, totalPages, secPages)
		e.renderRevisionBarsForPage(pb)
		extraBalloonW := e.renderCommentBalloonsForPage(pb)
		bgFloats := sortZElements(pb.bgZFloats)
		fgFloats := sortZElements(pb.fgZFloats)
		elems := make([]SceneElement, 0, len(pb.bgElements)+len(bgFloats)+len(pb.hfElements)+len(pb.bodyElements)+len(pb.fgElements)+len(fgFloats))
		elems = append(elems, pb.bgElements...)
		elems = append(elems, bgFloats...)
		elems = append(elems, pb.hfElements...)
		elems = append(elems, pb.bodyElements...)
		elems = append(elems, pb.fgElements...)
		elems = append(elems, fgFloats...)
		scenes[i] = &PageScene{
			Index:      i,
			Width:      pb.width + extraBalloonW,
			Height:     pb.height,
			Background: bgClr,
			Elements:   elems,
			Links:      pb.links,
			Tables:     pb.tables,
		}
	}
	return scenes, docxBuildOutlineTree(e.outlineMarks), nil
}

// resolveEffectiveHF 按首页不同、奇偶页不同与显式LinkToPrevious/slotUnlinked规则解析单页生效页眉与页脚
// 入参: secIdx 当前节索引, sec 当前文档节指针, pageInSec 节内页索引, dispPage 显示页码
// 返回: *WordHeaderFooter 生效页眉指针, *WordHeaderFooter 生效页脚指针
func (e *docxLayoutEngine) resolveEffectiveHF(secIdx int, sec *WordSection, pageInSec, dispPage int) (*WordHeaderFooter, *WordHeaderFooter) {
	if sec == nil {
		return nil, nil
	}
	pick := func(getter func(*WordSection) *WordHeaderFooter, isUnlinked func(*WordSection) bool) *WordHeaderFooter {
		if v := getter(sec); v != nil {
			return v
		}
		if (sec.LinkToPrevious != nil && !*sec.LinkToPrevious) || isUnlinked(sec) {
			return nil
		}
		for i := secIdx - 1; i >= 0 && i < len(e.sections); i-- {
			prev := e.sections[i]
			if prev == nil {
				continue
			}
			if v := getter(prev); v != nil {
				return v
			}
			if (prev.LinkToPrevious != nil && !*prev.LinkToPrevious) || isUnlinked(prev) {
				return nil
			}
		}
		return nil
	}
	if sec.DifferentFirst && pageInSec == 0 {
		hdr := pick(func(s *WordSection) *WordHeaderFooter { return s.FirstHeader }, func(s *WordSection) bool { return s.firstHeaderUnlinked })
		ftr := pick(func(s *WordSection) *WordHeaderFooter { return s.FirstFooter }, func(s *WordSection) bool { return s.firstFooterUnlinked })
		return hdr, ftr
	}
	if sec.DifferentOddEven && dispPage%2 == 0 {
		hdr := pick(func(s *WordSection) *WordHeaderFooter { return s.EvenHeader }, func(s *WordSection) bool { return s.evenHeaderUnlinked })
		ftr := pick(func(s *WordSection) *WordHeaderFooter { return s.EvenFooter }, func(s *WordSection) bool { return s.evenFooterUnlinked })
		return hdr, ftr
	}
	hdr := pick(func(s *WordSection) *WordHeaderFooter { return s.Header }, func(s *WordSection) bool { return s.headerUnlinked })
	ftr := pick(func(s *WordSection) *WordHeaderFooter { return s.Footer }, func(s *WordSection) bool { return s.footerUnlinked })
	return hdr, ftr
}

// measureHeaderFooterHeights 在正文进入单页前前置测量页眉与页脚实际高度并动态挤压正文区上下边界
// 入参: pb 页面构建器指针
func (e *docxLayoutEngine) measureHeaderFooterHeights(pb *docxPageBuilder) {
	if pb == nil || pb.isBlankPad {
		return
	}
	sec := pb.hfSec
	if sec == nil {
		sec = pb.sec
	}
	if sec == nil {
		return
	}
	dispPage := e.displayPageNumber(pb, pb.index+1)
	hdr, ftr := e.resolveEffectiveHF(pb.hfSecIdx, sec, pb.pageInSec, dispPage)
	if (hdr == nil || len(hdr.Blocks) == 0) && (ftr == nil || len(ftr.Blocks) == 0) {
		return
	}
	contentL, contentR := e.pageContentX(pb)
	availW := math.Max(24.0, contentR-contentL)
	stripFloats := func(blocks []WordBlock) []WordBlock {
		res := e.cloneBlocksWithFieldsExt(blocks, pb, dispPage, 999, 999)
		for i := range res {
			if res[i].Paragraph != nil {
				cp := *res[i].Paragraph
				cp.Runs = make([]WordRun, 0, len(res[i].Paragraph.Runs))
				for _, r := range res[i].Paragraph.Runs {
					if (r.Image != nil && !r.Image.Inline) || (r.Shape != nil && !r.Shape.Inline) || (r.Chart != nil && !r.Chart.Inline) || (r.SmartArt != nil && !r.SmartArt.Inline) || (r.VML != nil && !r.VML.Inline) {
						continue
					}
					cp.Runs = append(cp.Runs, r)
				}
				res[i].Paragraph = &cp
			}
		}
		return res
	}
	measureHF := func(hf *WordHeaderFooter) float64 {
		mode := docxHFPageFieldMode(hf)
		if mode < 2 {
			bucket := 0
			if mode == 1 {
				for v := dispPage; v > 0; v /= 10 {
					bucket++
				}
			}
			key := docxHFHeightKey{hf: hf, availW: int64(math.Round(availW * 100)), pageBucket: bucket}
			if h, ok := e.hfHeightCache[key]; ok {
				return h
			}
			h, _, _, _ := e.layoutConstrainedBlocks(stripFloats(hf.Blocks), availW, "", 0, 0)
			if e.hfHeightCache == nil {
				e.hfHeightCache = make(map[docxHFHeightKey]float64, 8)
			}
			e.hfHeightCache[key] = h
			return h
		}
		h, _, _, _ := e.layoutConstrainedBlocks(stripFloats(hf.Blocks), availW, "", 0, 0)
		return h
	}
	if hdr != nil && len(hdr.Blocks) > 0 && sec.MarginTop >= 0 {
		hDist := sec.HeaderDist
		if hDist <= 0 {
			hDist = docxDefaultHeaderDist
		}
		hdrH := measureHF(hdr)
		if hdrH > 0 && hDist+hdrH > pb.minY {
			newMinY := math.Min(hDist+hdrH, pb.maxY-36.0)
			if newMinY > pb.minY {
				pb.minY = newMinY
				pb.curY = newMinY
				pb.colTopY = newMinY
				pb.colMaxBottom = newMinY
			}
		}
	}
	if ftr != nil && len(ftr.Blocks) > 0 && sec.MarginBottom >= 0 {
		fDist := sec.FooterDist
		if fDist <= 0 {
			fDist = docxDefaultFooterDist
		}
		ftrH := measureHF(ftr)
		if ftrH > 0 {
			ftrTop := pb.height - fDist - ftrH
			if ftrTop < pb.maxY {
				newMaxY := math.Max(pb.minY+36.0, ftrTop)
				if newMaxY < pb.maxY {
					pb.maxY = newMaxY
					pb.origMaxY = newMaxY
				}
			}
		}
	}
}

// applySectionVerticalAlign 按节级WordSection.VerticalAlign(center/bottom/both)调整单页正文垂直位置
// 入参: pb 页面构建器指针
func (e *docxLayoutEngine) applySectionVerticalAlign(pb *docxPageBuilder) {
	if pb == nil || pb.isBlankPad || !pb.hasContent || pb.sec == nil || len(pb.bodyElements) == 0 {
		return
	}
	va := strings.ToLower(strings.TrimSpace(pb.sec.VerticalAlign))
	if va == "" || va == "top" {
		return
	}
	td := strings.ToLower(strings.TrimSpace(pb.sec.TextDirection))
	if td == "tbrl" || td == "tbrlv" || td == "eavert" {
		return
	}
	usedBottom := pb.curY
	if pb.colMaxBottom > usedBottom {
		usedBottom = pb.colMaxBottom
	}
	if usedBottom <= pb.minY || usedBottom >= pb.maxY-0.5 {
		return
	}
	shiftRange := func(bgS, bgE, bodyS, bodyE, lkS, lkE, tblS, tblE int, dy float64) {
		if math.Abs(dy) <= 0.25 {
			return
		}
		if bgS < bgE && bgE <= len(pb.bgElements) {
			shifted := e.translateElementsForPage(pb, pb.bgElements[bgS:bgE], 0, dy, true)
			copy(pb.bgElements[bgS:bgE], shifted)
		}
		if bodyS < bodyE && bodyE <= len(pb.bodyElements) {
			shifted := e.translateElementsForPage(pb, pb.bodyElements[bodyS:bodyE], 0, dy, true)
			copy(pb.bodyElements[bodyS:bodyE], shifted)
		}
		for i := lkS; i < lkE && i < len(pb.links); i++ {
			b := pb.links[i].Bounds
			pb.links[i].Bounds = gfxgo.RectXYWH(b.Min.X, b.Min.Y+dy, b.Width(), b.Height())
		}
		for i := tblS; i < tblE && i < len(pb.tables); i++ {
			b := pb.tables[i].Bounds
			pb.tables[i].Bounds = gfxgo.RectXYWH(b.Min.X, b.Min.Y+dy, b.Width(), b.Height())
			for ci := range pb.tables[i].Cells {
				cb := pb.tables[i].Cells[ci].Bounds
				pb.tables[i].Cells[ci].Bounds = gfxgo.RectXYWH(cb.Min.X, cb.Min.Y+dy, cb.Width(), cb.Height())
			}
		}
	}
	extra := pb.maxY - usedBottom
	switch va {
	case "center":
		shiftRange(0, len(pb.bgElements), 0, len(pb.bodyElements), 0, len(pb.links), 0, len(pb.tables), extra*0.5)
		for i := range pb.colSeps {
			pb.colSeps[i].y0 += extra * 0.5
			pb.colSeps[i].y1 += extra * 0.5
		}
	case "bottom":
		shiftRange(0, len(pb.bgElements), 0, len(pb.bodyElements), 0, len(pb.links), 0, len(pb.tables), extra)
		for i := range pb.colSeps {
			pb.colSeps[i].y0 += extra
			pb.colSeps[i].y1 += extra
		}
	case "both":
		n := len(pb.blockSpans)
		if n >= 2 && pb.colCount <= 1 {
			step := extra / float64(n-1)
			for i := 1; i < n; i++ {
				sp := pb.blockSpans[i]
				shiftRange(sp.bgStart, sp.bgEnd, sp.bodyStart, sp.bodyEnd, sp.linkStart, sp.linkEnd, sp.tableStart, sp.tableEnd, float64(i)*step)
			}
		} else {
			shiftRange(0, len(pb.bgElements), 0, len(pb.bodyElements), 0, len(pb.links), 0, len(pb.tables), extra*0.5)
		}
	}
}

// buildSectionColumns 根据当前页内容区、节多栏配置与RTL分节方向计算每栏左右边界切片
// 入参: pb 页面构建器指针, sec 当前文档节指针
// 返回: [][2]float64 每栏左右边界切片, bool 是否绘制栏间分隔线
func (e *docxLayoutEngine) buildSectionColumns(pb *docxPageBuilder, sec *WordSection) ([][2]float64, bool) {
	contentL, contentR := e.pageContentX(pb)
	availW := contentR - contentL
	if sec == nil || sec.Columns == nil || sec.Columns.Count <= 1 {
		return [][2]float64{{contentL, contentR}}, false
	}
	cols := sec.Columns
	var bounds [][2]float64
	if !cols.EqualWidth && len(cols.Cols) > 1 {
		bounds = make([][2]float64, 0, len(cols.Cols))
		totalSpec := 0.0
		for i, c := range cols.Cols {
			totalSpec += math.Max(c.Width, 24.0)
			if i < len(cols.Cols)-1 {
				totalSpec += c.Space
			}
		}
		scale := 1.0
		if totalSpec > availW && totalSpec > 0 {
			scale = availW / totalSpec
		}
		if sec.RTL {
			x := contentR
			for _, c := range cols.Cols {
				cw := math.Max(c.Width, 24.0) * scale
				bounds = append(bounds, [2]float64{x - cw, x})
				x -= cw + c.Space*scale
			}
			return bounds, cols.Sep
		}
		x := contentL
		for _, c := range cols.Cols {
			cw := math.Max(c.Width, 24.0) * scale
			bounds = append(bounds, [2]float64{x, x + cw})
			x += cw + c.Space*scale
		}
		return bounds, cols.Sep
	}
	n := cols.Count
	gap := cols.Space
	if gap <= 0 {
		gap = 18.0
	}
	cw := (availW - gap*float64(n-1)) / float64(n)
	if cw < 24.0 {
		return [][2]float64{{contentL, contentR}}, false
	}
	bounds = make([][2]float64, n)
	x := contentL
	for i := 0; i < n; i++ {
		bounds[i] = [2]float64{x, x + cw}
		x += cw + gap
	}
	if sec.RTL {
		for l, r := 0, len(bounds)-1; l < r; l, r = l+1, r-1 {
			bounds[l], bounds[r] = bounds[r], bounds[l]
		}
	}
	return bounds, cols.Sep
}

// initColRegionSnap 记录当前页活跃多栏区域完整状态快照以支持连续分节前多栏等高平衡
// 入参: pb 页面构建器指针
func (e *docxLayoutEngine) initColRegionSnap(pb *docxPageBuilder) {
	if pb == nil || pb.colCount <= 1 {
		if pb != nil {
			pb.colSnap = docxColRegionSnap{}
		}
		return
	}
	bmCopy := make(map[string]docxBookmarkLoc, len(e.bookmarkLocs))
	for k, v := range e.bookmarkLocs {
		bmCopy[k] = v
	}
	alignCopy := make(map[int]string, len(pb.lineAlignByY))
	for k, v := range pb.lineAlignByY {
		alignCopy[k] = v
	}
	dynCopy := make(map[*SceneText]docxDynamicTextRec, len(pb.dynamicTexts))
	for k, v := range pb.dynamicTexts {
		dynCopy[k] = v
	}
	pb.colSnap = docxColRegionSnap{
		active:         true,
		pagesLen:       len(e.pages),
		pendingFnLen:   len(e.pendingFootnotes),
		bgLen:          len(pb.bgElements),
		bgZLen:         len(pb.bgZFloats),
		bodyLen:        len(pb.bodyElements),
		fgLen:          len(pb.fgElements),
		fgZLen:         len(pb.fgZFloats),
		linkLen:        len(pb.links),
		tableLen:       len(pb.tables),
		exclLen:        len(pb.excludes),
		placedLen:      len(pb.placedFloats),
		fnLen:          len(pb.footnotes),
		colSepsLen:     len(pb.colSeps),
		blockSpanLen:   len(pb.blockSpans),
		outlineLen:     len(e.outlineMarks),
		styleRefLen:    len(e.styleRefs),
		footnoteSeq:    e.footnoteSeq,
		endnoteSeq:     e.endnoteSeq,
		usedEndLen:     len(e.usedEndnotes),
		nextTableID:    e.nextTableID,
		lineNumCounter: e.lineNumCounter,
		colTopY:        pb.colTopY,
		maxY:           pb.maxY,
		colBottoms:     append([]float64(nil), pb.colBottoms...),
		hasContent:     pb.hasContent,
		prevAfter:      pb.prevAfter,
		prevStyleID:    pb.prevStyleID,
		prevBarTabs:    append([]float64(nil), pb.prevBarTabs...),
		prevBarY:       pb.prevBarY,
		bookmarkLocs:   bmCopy,
		lineAlignByY:   alignCopy,
		dynamicTexts:   dynCopy,
	}
}

// restoreColRegionSnap 将页面与引擎全部状态无损回滚至活跃多栏区域快照以便二分等高重排
// 入参: pb 页面构建器指针, snap 多栏区域状态快照
func (e *docxLayoutEngine) restoreColRegionSnap(pb *docxPageBuilder, snap docxColRegionSnap) {
	if snap.pagesLen > 0 && len(e.pages) > snap.pagesLen {
		e.pages = e.pages[:snap.pagesLen]
	}
	e.curPage = pb
	if len(e.pendingFootnotes) > snap.pendingFnLen {
		e.pendingFootnotes = e.pendingFootnotes[:snap.pendingFnLen]
	}
	pb.bgElements = pb.bgElements[:snap.bgLen]
	pb.bgZFloats = pb.bgZFloats[:snap.bgZLen]
	pb.bodyElements = pb.bodyElements[:snap.bodyLen]
	pb.fgElements = pb.fgElements[:snap.fgLen]
	pb.fgZFloats = pb.fgZFloats[:snap.fgZLen]
	pb.links = pb.links[:snap.linkLen]
	pb.tables = pb.tables[:snap.tableLen]
	pb.excludes = pb.excludes[:snap.exclLen]
	pb.placedFloats = pb.placedFloats[:snap.placedLen]
	pb.footnotes = pb.footnotes[:snap.fnLen]
	pb.colSeps = pb.colSeps[:snap.colSepsLen]
	pb.blockSpans = pb.blockSpans[:snap.blockSpanLen]
	e.outlineMarks = e.outlineMarks[:snap.outlineLen]
	e.styleRefs = e.styleRefs[:snap.styleRefLen]
	e.footnoteSeq = snap.footnoteSeq
	e.endnoteSeq = snap.endnoteSeq
	e.nextTableID = snap.nextTableID
	e.lineNumCounter = snap.lineNumCounter
	if len(e.usedEndnotes) > snap.usedEndLen {
		for _, id := range e.usedEndnotes[snap.usedEndLen:] {
			delete(e.usedEndnoteSet, id)
		}
		e.usedEndnotes = e.usedEndnotes[:snap.usedEndLen]
	}
	e.bookmarkLocs = make(map[string]docxBookmarkLoc, len(snap.bookmarkLocs))
	for k, v := range snap.bookmarkLocs {
		e.bookmarkLocs[k] = v
	}
	pb.lineAlignByY = make(map[int]string, len(snap.lineAlignByY))
	for k, v := range snap.lineAlignByY {
		pb.lineAlignByY[k] = v
	}
	pb.dynamicTexts = make(map[*SceneText]docxDynamicTextRec, len(snap.dynamicTexts))
	for k, v := range snap.dynamicTexts {
		pb.dynamicTexts[k] = v
	}
	pb.colIdx = 0
	pb.curY = snap.colTopY
	pb.colTopY = snap.colTopY
	pb.colMaxBottom = snap.colTopY
	pb.colBottoms = make([]float64, pb.colCount)
	for i := range pb.colBottoms {
		pb.colBottoms[i] = snap.colTopY
	}
	pb.maxY = snap.maxY
	pb.hasContent = snap.hasContent
	pb.prevAfter = snap.prevAfter
	pb.prevStyleID = snap.prevStyleID
	pb.prevBarTabs = append([]float64(nil), snap.prevBarTabs...)
	pb.prevBarY = snap.prevBarY
}

// replayCarryParagraph 在多栏二分平衡重排中重放跨页续接段落的剩余内联项切片
// 入参: pb 页面构建器指针, p 续接段落指针, items 剩余内联项切片, barTabs 竖线制表位切片
func (e *docxLayoutEngine) replayCarryParagraph(pb *docxPageBuilder, p *WordParagraph, items []docxInlineItem, barTabs []float64) {
	if pb == nil || p == nil || len(items) == 0 {
		return
	}
	contentL, availW := e.currentColSpan(pb)
	lines, _ := e.breakParagraphItems(p, items, contentL, availW, pb.curY, true, nil, true, barTabs)
	for li := 0; li < len(lines); {
		if e.balancingMode && e.balanceOverflow {
			return
		}
		ln := lines[li]
		if pb.hasContent && pb.curY+ln.height > pb.maxY+0.5 {
			prevAvailW := availW
			pb = e.advanceColumnOrPage()
			if e.balancingMode && e.balanceOverflow {
				return
			}
			contentL, availW = e.currentColSpan(pb)
			if math.Abs(availW-prevAvailW) > 0.5 && ln.startItem < len(items) {
				remLines, _ := e.breakParagraphItems(p, items[ln.startItem:], contentL, availW, pb.curY, true, nil, true, barTabs)
				if len(remLines) > 0 {
					for k := range remLines {
						remLines[k].startItem += ln.startItem
					}
					lines = append(lines[:li], remLines...)
					continue
				}
			}
			ln = lines[li]
		}
		elems, links := e.emitLineElements(p, ln, contentL, pb.curY, "", 0, 0)
		pb.bodyElements = append(pb.bodyElements, elems...)
		pb.links = append(pb.links, links...)
		pb.curY += ln.height
		if pb.curY > pb.colMaxBottom {
			pb.colMaxBottom = pb.curY
		}
		if pb.colIdx >= 0 && pb.colIdx < len(pb.colBottoms) && pb.curY > pb.colBottoms[pb.colIdx] {
			pb.colBottoms[pb.colIdx] = pb.curY
		}
		pb.hasContent = true
		li++
	}
	pb.prevAfter = p.SpaceAfter
	pb.prevStyleID = p.StyleID
}

// balanceColumnRegion 在Continuous连续分节切入前对前节多栏流式区域（含跨页末页剩余块与续接段）执行等高二分平衡重排并完整保留脚注预留高度
// 入参: ctx 取消Context, pb 页面构建器指针
func (e *docxLayoutEngine) balanceColumnRegion(ctx context.Context, pb *docxPageBuilder) {
	if pb == nil || pb.colCount <= 1 || !pb.colSnap.active || (len(pb.colSnap.blocks) == 0 && len(pb.colSnap.carryItems) == 0) {
		return
	}
	if pb.curY > pb.colMaxBottom {
		pb.colMaxBottom = pb.curY
	}
	if pb.colIdx >= 0 && pb.colIdx < len(pb.colBottoms) && pb.curY > pb.colBottoms[pb.colIdx] {
		pb.colBottoms[pb.colIdx] = pb.curY
	}
	origH := pb.colMaxBottom - pb.colSnap.colTopY
	if origH <= 24.0 {
		return
	}
	snap := pb.colSnap
	baseMaxY := snap.maxY
	if baseMaxY <= 0 {
		baseMaxY = pb.maxY
	}
	replayBlocks := func(limitH float64) bool {
		e.restoreColRegionSnap(pb, snap)
		pb.maxY = math.Min(baseMaxY, snap.colTopY+limitH)
		e.balancingMode = true
		e.balanceOverflow = false
		e.balancePageMaxY = baseMaxY
		if snap.carryPara != nil && len(snap.carryItems) > 0 {
			e.replayCarryParagraph(pb, snap.carryPara, snap.carryItems, snap.carryBarTabs)
		}
		for bi := range snap.blocks {
			if e.balanceOverflow || ctx.Err() != nil {
				break
			}
			blk := &snap.blocks[bi]
			cL, aW := e.currentColSpan(pb)
			var nextMinH float64
			if bi+1 < len(snap.blocks) {
				nextMinH = e.estimateKeepNextChainHeight(snap.blocks, blk, bi+1, aW)
			}
			if blk.Kind == "paragraph" && blk.Paragraph != nil {
				e.layoutFlowParagraph(blk.Paragraph, cL, aW, nextMinH)
			} else if blk.Kind == "table" && blk.Table != nil {
				e.layoutFlowTable(blk.Table, cL, aW)
			}
		}
		overflow := e.balanceOverflow
		e.balancingMode = false
		e.balanceOverflow = false
		e.balancePageMaxY = 0
		return !overflow
	}
	lo := 12.0
	hi := origH
	bestH := origH
	for iter := 0; iter < 11 && hi-lo > 1.0; iter++ {
		mid := 0.5 * (lo + hi)
		if replayBlocks(mid) {
			bestH = mid
			hi = mid
		} else {
			lo = mid
		}
	}
	replayBlocks(bestH + 0.5)
	fnDeduct := 0.0
	if len(pb.footnotes) > snap.fnLen {
		if snap.fnLen == 0 {
			fnDeduct += 10.0
		}
		for _, fn := range pb.footnotes[snap.fnLen:] {
			fnDeduct += fn.height
		}
	}
	pb.maxY = math.Max(pb.minY+24.0, baseMaxY-fnDeduct)
	if pb.curY > pb.colMaxBottom {
		pb.colMaxBottom = pb.curY
	}
	if pb.colIdx >= 0 && pb.colIdx < len(pb.colBottoms) && pb.curY > pb.colBottoms[pb.colIdx] {
		pb.colBottoms[pb.colIdx] = pb.curY
	}
	pb.colSnap = docxColRegionSnap{}
}

// finishColumnRegion 结算当前页活跃多栏区域并在相邻两栏均有内容时登记栏间垂直分隔线（高度取相邻两栏实际底边最大值）
// 入参: pb 页面构建器指针
func (e *docxLayoutEngine) finishColumnRegion(pb *docxPageBuilder) {
	if pb == nil || pb.colCount <= 1 {
		return
	}
	if pb.curY > pb.colMaxBottom {
		pb.colMaxBottom = pb.curY
	}
	if pb.colIdx >= 0 && pb.colIdx < len(pb.colBottoms) && pb.curY > pb.colBottoms[pb.colIdx] {
		pb.colBottoms[pb.colIdx] = pb.curY
	}
	if pb.colSep && len(pb.colBottoms) >= len(pb.colBounds) {
		for i := 0; i < len(pb.colBounds)-1; i++ {
			b0 := pb.colBottoms[i]
			b1 := pb.colBottoms[i+1]
			if b0 <= pb.colTopY+0.5 || b1 <= pb.colTopY+0.5 {
				continue
			}
			y1 := math.Max(b0, b1)
			if y1 <= pb.colTopY+2.0 {
				continue
			}
			a, b := pb.colBounds[i], pb.colBounds[i+1]
			midX := 0.5 * (a[1] + b[0])
			if a[0] > b[0] {
				midX = 0.5 * (b[1] + a[0])
			}
			pb.colSeps = append(pb.colSeps, docxColSepSeg{x: midX, y0: pb.colTopY, y1: y1})
		}
	}
	pb.colSep = false
}

// startContinuousSection 在当前页内平衡前节多栏并切换至连续分节新栏区而不污染页眉页脚与页面边框
// 入参: ctx 取消Context, secIdx 目标节索引, sec 目标文档节指针
func (e *docxLayoutEngine) startContinuousSection(ctx context.Context, secIdx int, sec *WordSection) {
	pb := e.curPage
	if pb == nil {
		e.startPage(secIdx, sec)
		return
	}
	e.balanceColumnRegion(ctx, pb)
	e.finishColumnRegion(pb)
	newPW, newPH := sec.PageWidth, sec.PageHeight
	if newPW <= 0 {
		newPW = docxDefaultPageWidth
	}
	if newPH <= 0 {
		newPH = docxDefaultPageHeight
	}
	if math.Abs(newPW-pb.width) > 1.0 || math.Abs(newPH-pb.height) > 1.0 || (pb.sec != nil && sec.Landscape != pb.sec.Landscape) {
		e.startPage(secIdx, sec)
		return
	}
	if pb.colCount > 1 && pb.colMaxBottom > pb.curY {
		pb.curY = pb.colMaxBottom
	}
	pb.secIdx = secIdx
	pb.sec = sec
	bounds, sep := e.buildSectionColumns(pb, sec)
	pb.colIdx = 0
	pb.colCount = len(bounds)
	pb.colBounds = bounds
	pb.colBottoms = make([]float64, len(bounds))
	for i := range pb.colBottoms {
		pb.colBottoms[i] = pb.curY
	}
	pb.colTopY = pb.curY
	pb.colMaxBottom = pb.curY
	pb.colSep = sep
	e.initColRegionSnap(pb)
}

// advanceColumnOrPage 在多栏内切至下一栏，若已到末栏则开启新页（二分平衡模式检测溢出不建新页）
// 返回: *docxPageBuilder 当前活跃页面构建器指针
func (e *docxLayoutEngine) advanceColumnOrPage() *docxPageBuilder {
	pb := e.curPage
	if pb != nil && pb.colCount > 1 && pb.colIdx+1 < pb.colCount {
		if pb.curY > pb.colMaxBottom {
			pb.colMaxBottom = pb.curY
		}
		if pb.colIdx >= 0 && pb.colIdx < len(pb.colBottoms) && pb.curY > pb.colBottoms[pb.colIdx] {
			pb.colBottoms[pb.colIdx] = pb.curY
		}
		pb.colIdx++
		pb.curY = pb.colTopY
		pb.prevAfter = 0
		pb.prevParaBdrKey = ""
		return pb
	}
	if e.balancingMode {
		e.balanceOverflow = true
		return pb
	}
	e.finishColumnRegion(pb)
	return e.startPage(pb.secIdx, pb.sec)
}

// currentColSpan 返回当前页当前活跃栏的左边界与可用宽度
// 入参: pb 页面构建器指针
// 返回: float64 活跃栏左边界, float64 活跃栏可用宽度
func (e *docxLayoutEngine) currentColSpan(pb *docxPageBuilder) (float64, float64) {
	if pb != nil && pb.colIdx >= 0 && pb.colIdx < len(pb.colBounds) {
		b := pb.colBounds[pb.colIdx]
		return b[0], math.Max(24.0, b[1]-b[0])
	}
	l, r := e.pageContentX(pb)
	return l, math.Max(24.0, r-l)
}

// startBlankPadPage 为oddPage/evenPage分节插入不绘页眉页脚/边框且不占用下一节pageInSec==0的空白垫页
// 入参: secIdx 所属节索引, sec 所属文档节指针
// 返回: *docxPageBuilder 新建空白垫页构建器指针
func (e *docxLayoutEngine) startBlankPadPage(secIdx int, sec *WordSection) *docxPageBuilder {
	pw, ph := sec.PageWidth, sec.PageHeight
	if pw <= 0 {
		pw = docxDefaultPageWidth
	}
	if ph <= 0 {
		ph = docxDefaultPageHeight
	}
	disp := len(e.pages) + 1
	if e.curPage != nil && e.curPage.dispPageNum > 0 {
		disp = e.curPage.dispPageNum + 1
	}
	pb := &docxPageBuilder{
		index:        len(e.pages),
		secIdx:       secIdx,
		pageInSec:    -1,
		dispPageNum:  disp,
		isBlankPad:   true,
		sec:          sec,
		hfSec:        sec,
		hfSecIdx:     secIdx,
		borderSec:    sec,
		width:        pw,
		height:       ph,
		lineAlignByY: make(map[int]string),
		dynamicTexts: make(map[*SceneText]docxDynamicTextRec),
	}
	e.pages = append(e.pages, pb)
	e.curPage = pb
	return pb
}

// createPageBuilder 分配并初始化单页构建器（不修改引擎curPage指针）
// 入参: secIdx 所属节索引, sec 所属文档节指针, prevRef 前一页参照指针
// 返回: *docxPageBuilder 新建页面构建器指针
func (e *docxLayoutEngine) createPageBuilder(secIdx int, sec *WordSection, prevRef *docxPageBuilder) *docxPageBuilder {
	pw, ph := sec.PageWidth, sec.PageHeight
	if pw <= 0 {
		pw = docxDefaultPageWidth
	}
	if ph <= 0 {
		ph = docxDefaultPageHeight
	}
	mt, mb := math.Abs(sec.MarginTop), math.Abs(sec.MarginBottom)
	if mt == 0 && mb == 0 {
		mt = docxDefaultMarginTop
		mb = docxDefaultMarginBot
	}
	if sec.GutterTop && sec.Gutter > 0 {
		mt += sec.Gutter
	}
	pageInSec := 0
	if prevRef != nil && prevRef.secIdx == secIdx && !prevRef.isBlankPad {
		pageInSec = prevRef.pageInSec + 1
	}
	var dispPage int
	if pageInSec == 0 && sec.HasPageNumStart {
		dispPage = sec.PageNumStart
	} else if prevRef != nil && prevRef.dispPageNum > 0 {
		dispPage = prevRef.dispPageNum + 1
	} else {
		dispPage = len(e.pages) + 1
	}
	maxY := math.Max(mt+36.0, ph-mb)
	pb := &docxPageBuilder{
		index:        len(e.pages),
		secIdx:       secIdx,
		pageInSec:    pageInSec,
		dispPageNum:  dispPage,
		sec:          sec,
		hfSec:        sec,
		hfSecIdx:     secIdx,
		borderSec:    sec,
		width:        pw,
		height:       ph,
		curY:         mt,
		minY:         mt,
		maxY:         maxY,
		origMaxY:     maxY,
		lineAlignByY: make(map[int]string),
		dynamicTexts: make(map[*SceneText]docxDynamicTextRec),
	}
	e.measureHeaderFooterHeights(pb)
	bounds, sep := e.buildSectionColumns(pb, sec)
	pb.colIdx = 0
	pb.colCount = len(bounds)
	pb.colBounds = bounds
	pb.colBottoms = make([]float64, len(bounds))
	for i := range pb.colBottoms {
		pb.colBottoms[i] = pb.minY
	}
	pb.colTopY = pb.minY
	pb.colMaxBottom = pb.minY
	pb.colSep = sep
	e.pages = append(e.pages, pb)
	return pb
}

// nextOrCreatePageAfter 返回指定页面之后的下一页（若尚未创建则预建），绝不篡改e.curPage防止主循环页面撕裂
// 入参: pb 基准页面构建器指针
// 返回: *docxPageBuilder 下一页构建器指针
func (e *docxLayoutEngine) nextOrCreatePageAfter(pb *docxPageBuilder) *docxPageBuilder {
	if pb == nil {
		return e.curPage
	}
	if pb.index+1 < len(e.pages) {
		return e.pages[pb.index+1]
	}
	return e.createPageBuilder(pb.secIdx, pb.sec, pb)
}

// startPage 在指定节下开启或复用已预建的下一页、承接跨页延续脚注并初始化多栏快照
// 入参: secIdx 所属节索引, sec 所属文档节指针
// 返回: *docxPageBuilder 当前活跃页面构建器指针
func (e *docxLayoutEngine) startPage(secIdx int, sec *WordSection) *docxPageBuilder {
	if e.balancingMode && e.curPage != nil {
		e.balanceOverflow = true
		return e.curPage
	}
	var pb *docxPageBuilder
	if e.curPage != nil && e.curPage.index+1 < len(e.pages) && e.pages[e.curPage.index+1].secIdx == secIdx && !e.pages[e.curPage.index+1].isBlankPad {
		pb = e.pages[e.curPage.index+1]
	} else {
		var prevRef *docxPageBuilder
		if len(e.pages) > 0 {
			prevRef = e.pages[len(e.pages)-1]
		}
		pb = e.createPageBuilder(secIdx, sec, prevRef)
	}
	e.curPage = pb
	if e.endnoteContReserveTop > 0 {
		pb.curY += e.endnoteContReserveTop
		pb.colTopY = pb.curY
		pb.colMaxBottom = pb.curY
		for ci := range pb.colBottoms {
			pb.colBottoms[ci] = pb.curY
		}
	}
	if e.endnoteContReserveBot > 0 {
		pb.maxY = math.Max(pb.curY+24.0, pb.origMaxY-e.endnoteContReserveBot)
	}
	if fnProps := e.effectiveNoteProps(sec, true); fnProps != nil && strings.EqualFold(fnProps.Restart, "eachPage") {
		start := 1
		if fnProps.Start > 0 {
			start = fnProps.Start
		}
		e.footnoteSeq = start - 1
	}
	if sec != nil && sec.LineNumbers != nil {
		rst := strings.ToLower(strings.TrimSpace(sec.LineNumbers.Restart))
		if rst == "" || rst == "newpage" {
			start := sec.LineNumbers.Start
			if start <= 0 {
				start = 1
			}
			e.lineNumCounter = start - 1
		}
	}
	if len(e.pendingFootnotes) > 0 {
		pend := e.pendingFootnotes
		e.pendingFootnotes = nil
		cL, cR := e.pageContentX(pb)
		fnNoticeH := e.measureNoteNoticeHeight(e.doc.FootnoteContNotice, cR-cL)
		for _, fn := range pend {
			sepExtra := 0.0
			if len(pb.footnotes) == 0 {
				sepExtra = 10.0
			}
			avail := pb.maxY - pb.minY - sepExtra - 24.0
			if avail >= fn.height {
				pb.maxY -= fn.height + sepExtra
				pb.footnotes = append(pb.footnotes, fn)
			} else if avail-fnNoticeH >= 18.0 && len(fn.elems) > 0 {
				usable := avail - fnNoticeH
				partH := docxElementMaxBreakY(fn.elems, 0, usable)
				if partH < 12.0 {
					partH = usable
				}
				partElems := e.clipElementsVerticalForPage(pb, fn.elems, 0, partH)
				remElems := e.clipElementsVerticalForPage(pb, fn.elems, partH, fn.height+2.0)
				var partLinks, remLinks []SceneLink
				for _, lk := range fn.links {
					if lk.Bounds.Min.Y < partH {
						partLinks = append(partLinks, lk)
					} else {
						lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X, lk.Bounds.Min.Y-partH, lk.Bounds.Width(), lk.Bounds.Height())
						remLinks = append(remLinks, lk)
					}
				}
				pb.maxY -= partH + sepExtra + fnNoticeH
				pb.footnotes = append(pb.footnotes, docxPageFootnote{num: fn.num, height: partH, elems: partElems, links: partLinks, continued: fn.continued})
				if len(remElems) > 0 && fn.height-partH > 1.0 {
					e.pendingFootnotes = append(e.pendingFootnotes, docxPageFootnote{num: fn.num, height: fn.height - partH, elems: remElems, links: remLinks, continued: true})
				}
			} else {
				e.pendingFootnotes = append(e.pendingFootnotes, fn)
			}
		}
	}
	e.initColRegionSnap(pb)
	return pb
}

// pageContentX 按当前页奇偶、镜像页边距、RTL分节方向与装订线规则计算页面正文区左右边界
// 入参: pb 页面构建器指针
// 返回: float64 正文区左边界, float64 正文区右边界
func (e *docxLayoutEngine) pageContentX(pb *docxPageBuilder) (float64, float64) {
	sec := pb.sec
	if sec == nil {
		return docxDefaultMarginLeft, docxDefaultPageWidth - docxDefaultMarginRight
	}
	pw := sec.PageWidth
	if pw <= 0 {
		pw = docxDefaultPageWidth
	}
	ml, mr := sec.MarginLeft, sec.MarginRight
	if ml <= 0 && mr <= 0 {
		ml = docxDefaultMarginLeft
		mr = docxDefaultMarginRight
	}
	isEven := (pb.index+1)%2 == 0
	mirror := e.doc != nil && e.doc.MirrorMargins
	if mirror && isEven {
		ml, mr = mr, ml
	}
	if !sec.GutterTop && sec.Gutter > 0 {
		gutterRight := (mirror && isEven) != (sec.RTL || sec.RTLGutter)
		if gutterRight {
			mr += sec.Gutter
		} else {
			ml += sec.Gutter
		}
	}
	right := math.Max(ml+72.0, pw-mr)
	return ml, right
}

// layoutVerticalSectionBlocks 对整页竖排节(tbRl/tbRlV/eaVert/lrTbV/btLr)执行完整竖排分页列流排版（含对齐、Kinsoku、标点压缩、制表位、多栏、浮排、脚注尾注、边框底纹与跨页表格拆分）
// 入参: ctx 取消Context, sec 当前文档节指针
func (e *docxLayoutEngine) layoutVerticalSectionBlocks(ctx context.Context, sec *WordSection) {
	pb := e.curPage
	if pb == nil {
		return
	}
	td := strings.ToLower(strings.TrimSpace(sec.TextDirection))
	leftToRight := td == "lrtbv" || td == "btlr"
	bottomToTop := td == "btlr"
	vMode := "eaVert"
	revMode := ""
	charSpaceCtrl := ""
	if e.doc != nil {
		revMode = e.doc.RevisionMode
		charSpaceCtrl = e.doc.CharacterSpacingControl
	}
	contentL, contentR := e.pageContentX(pb)
	availW := math.Max(24.0, contentR-contentL)
	bandCount := 1
	bandGap := 18.0
	if sec.Columns != nil && sec.Columns.Count > 1 {
		bandCount = sec.Columns.Count
		if sec.Columns.Space > 0 {
			bandGap = sec.Columns.Space
		}
	}
	bandIdx := 0
	bandSpanY := func() (float64, float64) {
		totalH := math.Max(36.0, pb.maxY-pb.minY)
		if bandCount <= 1 {
			return pb.minY, pb.maxY
		}
		each := math.Max(24.0, (totalH-bandGap*float64(bandCount-1))/float64(bandCount))
		y0 := pb.minY + float64(bandIdx)*(each+bandGap)
		return y0, math.Min(pb.maxY, y0+each)
	}
	bandTop, bandBot := bandSpanY()
	availH := math.Max(24.0, bandBot-bandTop)
	colX := contentR
	if leftToRight {
		colX = contentL
	}
	prevAfter := 0.0
	nextBandOrPage := func() {
		if bandIdx+1 < bandCount {
			bandIdx++
			bandTop, bandBot = bandSpanY()
			availH = math.Max(24.0, bandBot-bandTop)
			if leftToRight {
				colX = contentL
			} else {
				colX = contentR
			}
			prevAfter = 0
			return
		}
		pb = e.startPage(pb.secIdx, sec)
		contentL, contentR = e.pageContentX(pb)
		availW = math.Max(24.0, contentR-contentL)
		bandIdx = 0
		bandTop, bandBot = bandSpanY()
		availH = math.Max(24.0, bandBot-bandTop)
		if leftToRight {
			colX = contentL
		} else {
			colX = contentR
		}
		prevAfter = 0
	}
	ensureCol := func(needW float64) {
		overflow := (!leftToRight && colX-needW < contentL-0.5) || (leftToRight && colX+needW > contentR+0.5)
		if overflow && pb.hasContent {
			nextBandOrPage()
		}
	}
	allocCol := func(w float64) float64 {
		ensureCol(w)
		if leftToRight {
			x := colX
			colX += w
			return x
		}
		colX -= w
		return colX
	}
	advanceGap := func(g float64) {
		if g <= 0 {
			return
		}
		if leftToRight {
			colX += g
		} else {
			colX -= g
		}
	}
	skipExcludesY := func(x0, w, y, needH float64) float64 {
		if len(pb.excludes) == 0 {
			return y
		}
		for iter := 0; iter < 8; iter++ {
			moved := false
			for _, ex := range pb.excludes {
				if x0+w > ex.rect.Min.X+0.5 && x0 < ex.rect.Max.X-0.5 && y+needH > ex.rect.Min.Y+0.5 && y < ex.rect.Max.Y-0.5 {
					y = ex.rect.Max.Y + 1.0
					moved = true
					break
				}
			}
			if !moved {
				break
			}
		}
		return y
	}
	flatBlocks := docxFlattenBlocks(sec.Blocks)
	for bi := range flatBlocks {
		if err := ctx.Err(); err != nil {
			return
		}
		blk := &flatBlocks[bi]
		if blk.Kind == "table" && blk.Table != nil {
			tbl := blk.Table
			e.nextTableID++
			tableID := "tbl_" + strconv.Itoa(e.nextTableID)
			colWidths, rowHeights, cellsByRow := e.measureTable(tbl, availH, tableID)
			if len(colWidths) == 0 || len(rowHeights) == 0 {
				continue
			}
			if pb.hasContent && prevAfter > 0 {
				advanceGap(prevAfter)
			}
			headerCount := 0
			headerH := 0.0
			for hi := 0; hi < len(tbl.Rows) && tbl.Rows[hi].IsHeader; hi++ {
				headerCount++
				headerH += rowHeights[hi]
			}
			tblSpanH := 0.0
			for _, cw := range colWidths {
				tblSpanH += cw
			}
			ri := 0
			firstSlice := true
			for ri < len(tbl.Rows) {
				remW := contentR - colX
				if !leftToRight {
					remW = colX - contentL
				}
				if remW < rowHeights[ri] && pb.hasContent {
					nextBandOrPage()
					remW = availW
				}
				var slice []int
				sliceW := 0.0
				if !firstSlice && headerCount > 0 && ri >= headerCount && headerH < remW-12.0 {
					for hi := 0; hi < headerCount; hi++ {
						slice = append(slice, hi)
					}
					sliceW += headerH
				}
				for ri < len(tbl.Rows) {
					if len(slice) > 0 && sliceW+rowHeights[ri] > remW+0.5 {
						break
					}
					slice = append(slice, ri)
					sliceW += rowHeights[ri]
					ri++
				}
				if len(slice) == 0 {
					slice = append(slice, ri)
					sliceW = rowHeights[ri]
					ri++
				}
				te, tl, _ := e.emitTableSlice(tbl, tableID, colWidths, rowHeights, cellsByRow, slice, 0, 0)
				tblW := math.Max(sliceW, 24.0)
				tx := allocCol(tblW)
				mat := gfxgo.Translate(tx+tblW, bandTop).Mul(gfxgo.Rotate(math.Pi * 0.5))
				if bottomToTop {
					mat = gfxgo.Translate(tx, bandBot).Mul(gfxgo.Rotate(-math.Pi * 0.5))
				}
				pb.bodyElements = append(pb.bodyElements, docxTransformElementsMatrix(te, mat)...)
				for _, lk := range tl {
					lk.Bounds = lk.Bounds.Transform(mat)
					pb.links = append(pb.links, lk)
				}
				pb.tables = append(pb.tables, SceneTable{
					ID:     tableID,
					Bounds: gfxgo.RectXYWH(tx, bandTop, tblW, math.Min(tblSpanH, availH)),
					Rows:   len(slice),
					Cols:   len(colWidths),
				})
				pb.hasContent = true
				firstSlice = false
			}
			prevAfter = 4.0
			continue
		}
		if blk.Kind != "paragraph" || blk.Paragraph == nil {
			continue
		}
		p := blk.Paragraph
		if p.PageBreakBefore && pb.hasContent {
			pb = e.startPage(pb.secIdx, sec)
			contentL, contentR = e.pageContentX(pb)
			availW = math.Max(24.0, contentR-contentL)
			bandIdx = 0
			bandTop, bandBot = bandSpanY()
			availH = math.Max(24.0, bandBot-bandTop)
			if leftToRight {
				colX = contentL
			} else {
				colX = contentR
			}
			prevAfter = 0
		}
		for _, fo := range docxCollectParagraphFloats(p) {
			e.placeFloatObj(pb, fo, contentL, contentR, bandTop, true)
		}
		var flatRuns []WordRun
		var collectRuns func(runs []WordRun)
		collectRuns = func(runs []WordRun) {
			for _, r := range runs {
				if !docxRunVisible(r, revMode) {
					continue
				}
				if r.SDT != nil {
					collectRuns(r.SDT.Runs)
					continue
				}
				flatRuns = append(flatRuns, r)
			}
		}
		collectRuns(p.Runs)
		maxSz := docxDefaultFontSize
		for _, r := range flatRuns {
			if r.FontSize > maxSz {
				maxSz = r.FontSize
			}
		}
		colStep := maxSz * 1.35
		if p.LineRule == "exact" && p.LineSpacing > 0 {
			colStep = p.LineSpacing
		} else if p.LineRule == "atLeast" && p.LineSpacing > colStep {
			colStep = p.LineSpacing
		} else if p.LineSpacing > 0 {
			colStep = maxSz * 1.25 * p.LineSpacing
		}
		if pb.hasContent {
			advanceGap(math.Max(prevAfter, p.SpaceBefore))
		}
		for _, bm := range p.Bookmarks {
			e.bookmarkLocs[bm] = docxBookmarkLoc{page: pb.index, top: bandTop}
		}
		if p.OutlineLevel > 0 {
			e.outlineMarks = append(e.outlineMarks, docxOutlineMark{title: docxParagraphPlainTextWithMode(p, revMode), level: p.OutlineLevel, page: pb.index, top: bandTop})
		}
		topLimit := bandTop + p.IndentLeft + p.FirstLine
		if topLimit < bandTop {
			topLimit = bandTop
		}
		contTop := bandTop + p.IndentLeft
		if contTop < bandTop {
			contTop = bandTop
		}
		botLimit := math.Max(topLimit+24.0, bandBot-p.IndentRight)
		paraMinX, paraMaxX := math.Inf(1), math.Inf(-1)
		paraPage := pb
		recordColX := func(x float64) {
			if pb == paraPage {
				if x < paraMinX {
					paraMinX = x
				}
				if x+colStep > paraMaxX {
					paraMaxX = x + colStep
				}
			}
		}
		drawX := allocCol(colStep)
		recordColX(drawX)
		curY := skipExcludesY(drawX, colStep, topLimit, maxSz)
		colStartY := curY
		colElemStart := len(pb.bodyElements)
		alignCol := func(isLastCol bool) {
			endElem := len(pb.bodyElements)
			if endElem <= colElemStart {
				return
			}
			al := strings.ToLower(strings.TrimSpace(p.Align))
			usedH := curY - colStartY
			slotH := botLimit - colStartY
			if slotH <= usedH+0.5 {
				return
			}
			switch al {
			case "center":
				dy := (slotH - usedH) * 0.5
				for ei := colElemStart; ei < endElem; ei++ {
					tr := e.translateElementsForPage(pb, []SceneElement{pb.bodyElements[ei]}, 0, dy, true)
					pb.bodyElements[ei] = tr[0]
				}
			case "right":
				dy := slotH - usedH
				for ei := colElemStart; ei < endElem; ei++ {
					tr := e.translateElementsForPage(pb, []SceneElement{pb.bodyElements[ei]}, 0, dy, true)
					pb.bodyElements[ei] = tr[0]
				}
			case "both", "justify", "distribute":
				if !isLastCol || al == "distribute" {
					cnt := endElem - colElemStart
					if cnt > 1 {
						extra := (slotH - usedH) / float64(cnt-1)
						for k := 1; k < cnt; k++ {
							tr := e.translateElementsForPage(pb, []SceneElement{pb.bodyElements[colElemStart+k]}, 0, extra*float64(k), true)
							pb.bodyElements[colElemStart+k] = tr[0]
						}
					}
				}
			}
		}
		flushParaDecoration := func() {
			if paraPage == nil || math.IsInf(paraMinX, 1) || math.IsInf(paraMaxX, -1) || paraMaxX <= paraMinX {
				return
			}
			rect := gfxgo.Rect{Min: gfxgo.Pt(paraMinX, bandTop+p.IndentLeft), Max: gfxgo.Pt(paraMaxX, botLimit)}
			if p.ShadingPaint != nil {
				paraPage.bgElements = append(paraPage.bgElements, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: docxRectPath(rect), Fill: *p.ShadingPaint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
				})
			} else if p.Shading != nil {
				bg := *p.Shading
				if bg.A == 0 {
					bg.A = 1
				}
				paraPage.bgElements = append(paraPage.bgElements, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{Path: docxRectPath(rect), Fill: SolidScenePaint(bg), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
				})
			}
			if p.Borders[0] != nil {
				paraPage.bodyElements = append(paraPage.bodyElements, docxEmitBorderElementsWithShadow(rect.Min.X, rect.Min.Y, rect.Max.X, rect.Min.Y, p.Borders[0], p.BorderStyles[0], p.BorderShadow[0], false)...)
			}
			if p.Borders[1] != nil {
				paraPage.bodyElements = append(paraPage.bodyElements, docxEmitBorderElementsWithShadow(rect.Max.X, rect.Min.Y, rect.Max.X, rect.Max.Y, p.Borders[1], p.BorderStyles[1], p.BorderShadow[1], true)...)
			}
			if p.Borders[2] != nil {
				paraPage.bodyElements = append(paraPage.bodyElements, docxEmitBorderElementsWithShadow(rect.Min.X, rect.Max.Y, rect.Max.X, rect.Max.Y, p.Borders[2], p.BorderStyles[2], p.BorderShadow[2], true)...)
			}
			if p.Borders[3] != nil {
				paraPage.bodyElements = append(paraPage.bodyElements, docxEmitBorderElementsWithShadow(rect.Min.X, rect.Min.Y, rect.Min.X, rect.Max.Y, p.Borders[3], p.BorderStyles[3], p.BorderShadow[3], false)...)
			}
		}
		nextCol := func(hard bool) {
			alignCol(hard)
			prevPB := pb
			drawX = allocCol(colStep)
			if pb != prevPB {
				flushParaDecoration()
				paraPage = pb
				paraMinX, paraMaxX = math.Inf(1), math.Inf(-1)
			}
			recordColX(drawX)
			curY = skipExcludesY(drawX, colStep, contTop, maxSz)
			colStartY = curY
			colElemStart = len(pb.bodyElements)
		}
		var allRuns []WordRun
		if p.ListLabel != "" {
			lr := WordRun{Text: p.ListLabel, FontFamily: "Calibri", FontSize: maxSz, Color: gfxgo.Black}
			if p.ListLabelRun != nil {
				lr = *p.ListLabelRun
				lr.Text = p.ListLabel
			}
			allRuns = append(allRuns, lr)
		}
		allRuns = append(allRuns, flatRuns...)
		if p.MathPara != nil {
			docxEnsureMathNode(p.MathPara)
			if p.MathPara.node != nil {
				mw, mAsc, mDesc := measureOMMLWithProps(p.MathPara.node, e.fonts, maxSz, gfxgo.Black, e.doc.MathProperties)
				mh := math.Max(mAsc+mDesc+4.0, maxSz)
				if curY+mh > botLimit+0.5 && curY > topLimit+0.5 {
					nextCol(false)
				}
				me, _, _, _ := renderOMMLToSceneWithProps(p.MathPara.node, e.fonts, drawX+math.Max(0, (colStep-mw)*0.5), curY+mAsc, maxSz, gfxgo.Black, colStep, e.doc.MathProperties)
				pb.bodyElements = append(pb.bodyElements, me...)
				curY += mh + 2.0
				pb.hasContent = true
			}
		}
		mergedRuns := make([]WordRun, 0, len(allRuns))
		for ri := 0; ri < len(allRuns); {
			cur := allRuns[ri]
			if cur.EastAsianLayoutID != 0 && (cur.EastAsianVert || cur.EastAsianCombine) {
				var sb strings.Builder
				sb.WriteString(cur.Text)
				j := ri + 1
				for j < len(allRuns) && allRuns[j].EastAsianLayoutID == cur.EastAsianLayoutID && allRuns[j].EastAsianVert == cur.EastAsianVert && allRuns[j].EastAsianCombine == cur.EastAsianCombine {
					sb.WriteString(allRuns[j].Text)
					j++
				}
				cur.Text = sb.String()
				mergedRuns = append(mergedRuns, cur)
				ri = j
				continue
			}
			mergedRuns = append(mergedRuns, cur)
			ri++
		}
		kinsokuOn := p.Kinsoku == nil || *p.Kinsoku
		for _, r := range mergedRuns {
			if r.PageBreak {
				alignCol(true)
				flushParaDecoration()
				pb = e.startPage(pb.secIdx, sec)
				contentL, contentR = e.pageContentX(pb)
				availW = math.Max(24.0, contentR-contentL)
				bandIdx = 0
				bandTop, bandBot = bandSpanY()
				availH = math.Max(24.0, bandBot-bandTop)
				if leftToRight {
					colX = contentL
				} else {
					colX = contentR
				}
				paraPage = pb
				paraMinX, paraMaxX = math.Inf(1), math.Inf(-1)
				drawX = allocCol(colStep)
				recordColX(drawX)
				curY = skipExcludesY(drawX, colStep, bandTop+p.IndentLeft, maxSz)
				colStartY = curY
				colElemStart = len(pb.bodyElements)
				continue
			}
			if r.ColumnBreak {
				alignCol(true)
				nextBandOrPage()
				drawX = allocCol(colStep)
				recordColX(drawX)
				curY = skipExcludesY(drawX, colStep, bandTop+p.IndentLeft, maxSz)
				colStartY = curY
				colElemStart = len(pb.bodyElements)
				continue
			}
			if r.Break {
				nextCol(true)
				continue
			}
			if r.Tab {
				relY := curY - bandTop
				nextTab := math.Floor(relY/e.tabStop+1.0) * e.tabStop
				for _, ts := range p.TabStops {
					if ts.Pos > relY+0.5 && (nextTab <= relY+0.5 || ts.Pos < nextTab) {
						nextTab = ts.Pos
					}
				}
				curY = math.Min(botLimit, bandTop+nextTab)
				continue
			}
			if r.PTab != nil {
				switch strings.ToLower(strings.TrimSpace(r.PTab.Align)) {
				case "center":
					target := bandTop + availH*0.5
					if target > curY {
						curY = target
					}
				case "right":
					curY = math.Max(curY, botLimit-maxSz)
				}
				continue
			}
			sz := r.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			if r.FootnoteID > 0 {
				num := e.enqueueFootnote(pb, r.FootnoteID)
				lbl := e.formatNoteNumber(sec, num, true)
				noteSz := math.Max(sz*0.65, 5.5)
				st := buildSceneText(e.fonts, drawX+colStep*0.35, curY, noteSz, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), lbl)
				st.Vertical = true
				st.VerticalMode = vMode
				pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: st})
				curY += noteSz * 0.9
				pb.hasContent = true
				continue
			}
			if r.EndnoteID > 0 {
				seq, seen := e.usedEndnoteSet[r.EndnoteID]
				if !seen {
					e.endnoteSeq++
					seq = e.endnoteSeq
					e.usedEndnoteSet[r.EndnoteID] = seq
					e.usedEndnotes = append(e.usedEndnotes, r.EndnoteID)
					e.secEndnotes = append(e.secEndnotes, r.EndnoteID)
				}
				lbl := e.formatNoteNumber(sec, seq, false)
				noteSz := math.Max(sz*0.65, 5.5)
				st := buildSceneText(e.fonts, drawX+colStep*0.35, curY, noteSz, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), lbl)
				st.Vertical = true
				st.VerticalMode = vMode
				pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: st})
				curY += noteSz * 0.9
				pb.hasContent = true
				continue
			}
			if r.Image != nil && r.Image.Inline {
				iw, ih := r.Image.Width, r.Image.Height
				if iw <= 0 {
					iw = colStep
				}
				if ih <= 0 {
					ih = colStep
				}
				if curY+ih > botLimit+0.5 && curY > topLimit+0.5 {
					nextCol(false)
				}
				pb.bodyElements = append(pb.bodyElements, e.buildImageElementsEx(r.Image, drawX, curY, iw, ih)...)
				curY += ih
				pb.hasContent = true
				continue
			}
			if r.Math != nil {
				docxEnsureMathNode(r.Math)
				if r.Math.node != nil {
					mw, mAsc, mDesc := measureOMMLWithProps(r.Math.node, e.fonts, sz, docxEffectiveColor(r.Color), e.doc.MathProperties)
					mh := math.Max(mAsc+mDesc+2.0, sz)
					if curY+mh > botLimit+0.5 && curY > topLimit+0.5 {
						nextCol(false)
					}
					me, _, _, _ := renderOMMLToSceneWithProps(r.Math.node, e.fonts, drawX+math.Max(0, (colStep-mw)*0.5), curY+mAsc, sz, docxEffectiveColor(r.Color), colStep, e.doc.MathProperties)
					pb.bodyElements = append(pb.bodyElements, me...)
					curY += mh + 1.0
					pb.hasContent = true
					continue
				}
			}
			if r.Ruby != nil {
				rb := r.Ruby
				var baseTxt, rtTxt strings.Builder
				for _, br := range rb.Base {
					baseTxt.WriteString(br.Text)
				}
				for _, rr := range rb.RT {
					rtTxt.WriteString(rr.Text)
				}
				bStr := baseTxt.String()
				rtStr := rtTxt.String()
				bSz := sz
				if rb.BaseSize > 0 {
					bSz = rb.BaseSize
				}
				rtSz := rb.FontSize
				if rtSz <= 0 {
					rtSz = math.Max(bSz*0.48, 4.5)
				}
				bH := 0.0
				for _, ch := range bStr {
					bH += docxVerticalRuneStep(e.fonts, r, bSz, ch, vMode)
				}
				if bH <= 0 {
					bH = bSz
				}
				if curY+bH > botLimit+0.5 && curY > topLimit+0.5 {
					nextCol(false)
				}
				if bStr != "" {
					bst := buildSceneText(e.fonts, drawX, curY, bSz, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), bStr)
					bst.Vertical = true
					bst.VerticalMode = vMode
					bst.Underline = r.Underline
					bst.UnderlineStyle = r.UnderlineStyle
					bst.UnderlineColor = r.UnderlineColor
					bst.EmphasisMark = r.EmphasisMark
					pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: bst})
				}
				if rtStr != "" {
					rtH := 0.0
					for _, ch := range rtStr {
						rtH += docxVerticalRuneStep(e.fonts, r, rtSz, ch, vMode)
					}
					rtY := curY + math.Max(0, (bH-rtH)*0.5)
					rst := buildSceneText(e.fonts, drawX+bSz*0.95, rtY, rtSz, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), rtStr)
					rst.Vertical = true
					rst.VerticalMode = vMode
					pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: rst})
				}
				curY += bH
				pb.hasContent = true
				continue
			}
			if r.Text == "" {
				continue
			}
			if r.EastAsianVert {
				asc, desc, _ := e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, sz)
				tcyH := math.Max(sz*1.12, asc+desc)
				if curY+tcyH > botLimit+0.5 && curY > topLimit+0.5 {
					nextCol(false)
				}
				tw := e.fonts.measureText(r.FontFamily, r.Bold, r.Italic, sz, r.Text)
				scX := r.CharScaleX
				if scX <= 0 {
					scX = 1.0
				}
				if r.EastAsianVertCompress && tw*scX > colStep && tw > 0 {
					scX = colStep / tw
				}
				tx := drawX + math.Max(0, (colStep-tw*scX)*0.5)
				st := buildSceneText(e.fonts, tx, curY, sz, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), r.Text)
				st.CharScaleX = scX
				st.Underline = r.Underline
				st.UnderlineStyle = r.UnderlineStyle
				st.UnderlineColor = r.UnderlineColor
				st.Strikeout = r.Strikeout
				st.DoubleStrike = r.DoubleStrike
				st.EmphasisMark = r.EmphasisMark
				st.LinkURI = r.LinkURI
				pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: st})
				curY += tcyH
				pb.hasContent = true
				continue
			}
			if r.EastAsianCombine {
				rs := []rune(r.Text)
				half := (len(rs) + 1) / 2
				subSz := math.Max(sz*0.52, 4.0)
				col1 := string(rs[:half])
				col2 := string(rs[half:])
				h1, h2 := 0.0, 0.0
				for _, ch := range col1 {
					h1 += docxVerticalRuneStep(e.fonts, r, subSz, ch, vMode)
				}
				for _, ch := range col2 {
					h2 += docxVerticalRuneStep(e.fonts, r, subSz, ch, vMode)
				}
				bOpen, bClose := "", ""
				switch strings.ToLower(strings.TrimSpace(r.EastAsianCombineBrackets)) {
				case "round":
					bOpen, bClose = "（", "）"
				case "square":
					bOpen, bClose = "［", "］"
				case "angle":
					bOpen, bClose = "〈", "〉"
				case "curly":
					bOpen, bClose = "｛", "｝"
				}
				brkH := 0.0
				if bOpen != "" {
					brkH = sz * 0.85
				}
				combH := math.Max(math.Max(h1, h2), subSz) + brkH*2.0
				if curY+combH > botLimit+0.5 && curY > topLimit+0.5 {
					nextCol(false)
				}
				yBody := curY
				if bOpen != "" {
					ost := buildSceneText(e.fonts, drawX, yBody, sz, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), bOpen)
					ost.Vertical = true
					ost.VerticalMode = vMode
					pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: ost})
					yBody += brkH
				}
				if col1 != "" {
					st1 := buildSceneText(e.fonts, drawX+colStep*0.5, yBody, subSz, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), col1)
					st1.Vertical = true
					st1.VerticalMode = vMode
					pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: st1})
				}
				if col2 != "" {
					st2 := buildSceneText(e.fonts, drawX, yBody, subSz, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), col2)
					st2.Vertical = true
					st2.VerticalMode = vMode
					pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: st2})
				}
				if bClose != "" {
					cst := buildSceneText(e.fonts, drawX, yBody+math.Max(math.Max(h1, h2), subSz), sz, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), bClose)
					cst.Vertical = true
					cst.VerticalMode = vMode
					pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: cst})
				}
				curY += combH
				pb.hasContent = true
				continue
			}
			var segBuf strings.Builder
			segStartY := curY
			flushSeg := func() {
				if segBuf.Len() == 0 {
					return
				}
				st := buildSceneText(e.fonts, drawX, segStartY, sz, r.FontFamily, r.Bold, r.Italic, docxEffectiveColor(r.Color), segBuf.String())
				st.Vertical = true
				st.VerticalMode = vMode
				st.CharSpacing = r.CharSpacing
				st.CharScaleX = r.CharScaleX
				st.Underline = r.Underline
				st.UnderlineStyle = r.UnderlineStyle
				st.UnderlineColor = r.UnderlineColor
				st.Strikeout = r.Strikeout
				st.DoubleStrike = r.DoubleStrike
				st.EmphasisMark = r.EmphasisMark
				st.LinkURI = r.LinkURI
				if r.FieldInstr != "" {
					e.registerDynamicText(pb, st, docxDynamicTextRec{fieldInstr: r.FieldInstr, fieldFmt: r.FieldFormat, leaderElemIdx: -1})
				}
				pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: st})
				pb.hasContent = true
				segBuf.Reset()
				segStartY = curY
			}
			runes := []rune(r.Text)
			var prevRune rune
			for idxR, ch := range runes {
				if ch == '\r' {
					continue
				}
				if ch == '\n' {
					flushSeg()
					nextCol(true)
					segStartY = curY
					prevRune = 0
					continue
				}
				stH := docxVerticalRuneStep(e.fonts, r, sz, ch, vMode)
				if prevRune != 0 {
					if comp := cjkPunctCompressionWithMode(prevRune, ch, sz, charSpaceCtrl); comp > 0 {
						flushSeg()
						curY = math.Max(colStartY, curY-comp)
						segStartY = curY
					}
				}
				yAdj := skipExcludesY(drawX, colStep, curY, stH)
				if yAdj > curY+0.5 {
					flushSeg()
					curY = yAdj
					segStartY = curY
				}
				wouldOverflow := curY+stH > botLimit+0.5 && (segBuf.Len() > 0 || curY > colStartY+0.5)
				if !wouldOverflow && kinsokuOn && idxR+1 < len(runes) {
					nextCh := runes[idxR+1]
					nextH := docxVerticalRuneStep(e.fonts, r, sz, nextCh, vMode)
					if curY+stH+nextH > botLimit+0.5 && (isKinsokuLineEndForbidden(ch) || isKinsokuLineStartForbidden(nextCh)) && segBuf.Len() > 0 {
						wouldOverflow = true
					}
				}
				if wouldOverflow {
					flushSeg()
					nextCol(false)
					segStartY = curY
					prevRune = 0
				}
				segBuf.WriteRune(ch)
				curY += stH
				prevRune = ch
			}
			flushSeg()
		}
		alignCol(true)
		flushParaDecoration()
		pb.hasContent = true
		prevAfter = p.SpaceAfter
	}
}

// layoutFrameGroup 将连续相同WordFrame配置的段落合并排版至受限区域并按锚点与环绕规则落页
// 入参: blocks 合框段落块切片, fr 图文框配置指针, contentL 当前栏左边界, availW 当前栏可用宽度
func (e *docxLayoutEngine) layoutFrameGroup(blocks []WordBlock, fr *WordFrame, contentL, availW float64) {
	pb := e.curPage
	if pb == nil || fr == nil || len(blocks) == 0 {
		return
	}
	frameW := fr.Width
	if frameW <= 0 {
		maxNatural := 0.0
		for _, blk := range blocks {
			if blk.Paragraph != nil {
				lines, _ := e.breakParagraph(blk.Paragraph, 0, availW, 0, false)
				for _, ln := range lines {
					if ln.contentW > maxNatural {
						maxNatural = ln.contentW
					}
				}
			}
		}
		if maxNatural > 0 {
			frameW = math.Min(availW, math.Max(36.0, maxNatural+4.0))
		} else {
			frameW = math.Min(availW, 180.0)
		}
	}
	frameW = math.Max(16.0, frameW)
	contentH, elems, links, _ := e.layoutConstrainedBlocks(blocks, frameW, "", 0, 0)
	frameH := math.Max(contentH, 12.0)
	hRule := strings.ToLower(strings.TrimSpace(fr.HeightRule))
	if hRule == "exact" && fr.Height > 0 {
		frameH = fr.Height
		elems = e.clipElementsVerticalForPage(pb, elems, 0, frameH)
	} else if (hRule == "atleast" || hRule == "") && fr.Height > frameH {
		frameH = fr.Height
	}
	pL, pR := e.pageContentX(pb)
	refL, refR := contentL, contentL+availW
	switch strings.ToLower(strings.TrimSpace(fr.HAnchor)) {
	case "page":
		refL, refR = 0, pb.width
	case "margin":
		refL, refR = pL, pR
	}
	fx := refL + fr.X
	isEven := (pb.index+1)%2 == 0
	ax := strings.ToLower(strings.TrimSpace(fr.AlignX))
	if ax == "inside" {
		if isEven {
			ax = "right"
		} else {
			ax = "left"
		}
	} else if ax == "outside" {
		if isEven {
			ax = "left"
		} else {
			ax = "right"
		}
	}
	switch ax {
	case "left":
		fx = refL
	case "center":
		fx = refL + (refR-refL-frameW)*0.5
	case "right":
		fx = refR - frameW
	}
	refT, refB := pb.curY, pb.maxY
	vAnchor := strings.ToLower(strings.TrimSpace(fr.VAnchor))
	switch vAnchor {
	case "page":
		refT, refB = 0, pb.height
	case "margin":
		refT, refB = pb.minY, pb.maxY
	}
	fy := refT + fr.Y
	alignY := strings.ToLower(strings.TrimSpace(fr.AlignY))
	switch alignY {
	case "top":
		fy = refT
	case "center":
		fy = refT + (refB-refT-frameH)*0.5
	case "bottom":
		fy = refB - frameH
	}
	if fy+frameH > pb.maxY+0.5 && vAnchor != "page" && pb.hasContent && frameH <= pb.maxY-pb.minY {
		pb = e.advanceColumnOrPage()
		if e.balancingMode && e.balanceOverflow {
			return
		}
		fy = pb.curY + fr.Y
		if alignY == "top" {
			fy = pb.minY
		}
	}
	moved := e.translateElementsForPage(pb, elems, fx, fy, false)
	pb.fgZFloats = append(pb.fgZFloats, docxZElement{z: 900, elems: moved})
	for _, lk := range links {
		lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+fx, lk.Bounds.Min.Y+fy, lk.Bounds.Width(), lk.Bounds.Height())
		pb.links = append(pb.links, lk)
	}
	pb.hasContent = true
	bounds := gfxgo.RectXYWH(fx, fy, frameW, frameH)
	pb.placedFloats = append(pb.placedFloats, bounds)
	wrap := strings.ToLower(strings.TrimSpace(fr.Wrap))
	if wrap != "none" {
		exWrap := "square"
		if wrap == "notbeside" {
			exWrap = "topAndBottom"
		}
		exRect := gfxgo.Rect{
			Min: gfxgo.Pt(fx-fr.HSpace, fy-fr.VSpace),
			Max: gfxgo.Pt(fx+frameW+fr.HSpace, fy+frameH+fr.VSpace),
		}
		pb.excludes = append(pb.excludes, docxFloatExclude{
			rect:  exRect,
			wrap:  exWrap,
			distL: fr.HSpace,
			distR: fr.HSpace,
		})
	}
}

// layoutSectionBlocks 顺序排版单节内的全部段落、常规图文框、表格与块级SDT（支持整页竖排、链式keepNext与多栏平衡收集）
// 入参: ctx 取消Context, sec 当前文档节指针
func (e *docxLayoutEngine) layoutSectionBlocks(ctx context.Context, sec *WordSection) {
	td := strings.ToLower(strings.TrimSpace(sec.TextDirection))
	if td == "tbrl" || td == "tbrlv" || td == "eavert" || td == "lrtbv" || td == "btlr" {
		e.layoutVerticalSectionBlocks(ctx, sec)
		return
	}
	flatBlocks := docxFlattenBlocks(sec.Blocks)
	for bi := 0; bi < len(flatBlocks); {
		if err := ctx.Err(); err != nil {
			return
		}
		blk := &flatBlocks[bi]
		startPage := e.curPage
		contentL, availW := e.currentColSpan(startPage)
		if blk.Kind == "paragraph" && blk.Paragraph != nil && blk.Paragraph.Frame != nil {
			fr := blk.Paragraph.Frame
			var frameBlks []WordBlock
			endBi := bi
			for endBi < len(flatBlocks) && flatBlocks[endBi].Kind == "paragraph" && flatBlocks[endBi].Paragraph != nil && docxSameFrame(flatBlocks[endBi].Paragraph.Frame, fr) {
				cp := *flatBlocks[endBi].Paragraph
				cp.Frame = nil
				frameBlks = append(frameBlks, WordBlock{Kind: "paragraph", Paragraph: &cp})
				endBi++
			}
			e.layoutFrameGroup(frameBlks, fr, contentL, availW)
			bi = endBi
			continue
		}
		var nextMinH, immNextH float64
		if bi+1 < len(flatBlocks) {
			nextMinH = e.estimateKeepNextChainHeight(flatBlocks, blk, bi+1, availW)
			immNextH = e.estimateImmediateNextHeight(blk, &flatBlocks[bi+1], availW)
		}
		bgS, bodyS, lkS, tblS := len(startPage.bgElements), len(startPage.bodyElements), len(startPage.links), len(startPage.tables)
		switch blk.Kind {
		case "paragraph":
			if blk.Paragraph != nil {
				e.layoutFlowParagraphWithImm(blk.Paragraph, contentL, availW, nextMinH, immNextH)
			}
		case "table":
			if blk.Table != nil {
				e.layoutFlowTable(blk.Table, contentL, availW)
			}
		}
		endPage := e.curPage
		if endPage == startPage && len(endPage.bodyElements) > bodyS {
			endPage.blockSpans = append(endPage.blockSpans, docxPageBlockSpan{
				bgStart: bgS, bgEnd: len(endPage.bgElements),
				bodyStart: bodyS, bodyEnd: len(endPage.bodyElements),
				linkStart: lkS, linkEnd: len(endPage.links),
				tableStart: tblS, tableEnd: len(endPage.tables),
			})
		}
		if !e.balancingMode && endPage != nil && endPage.colSnap.active {
			if endPage == startPage {
				endPage.colSnap.blocks = append(endPage.colSnap.blocks, *blk)
			} else if len(startPage.bodyElements) == bodyS && len(startPage.tables) == tblS {
				endPage.colSnap.blocks = append(endPage.colSnap.blocks, *blk)
			} else if endPage.colSnap.carryPara == nil && endPage.colIdx == 0 {
				endPage.colTopY = endPage.curY
				endPage.colMaxBottom = endPage.curY
				for i := range endPage.colBottoms {
					endPage.colBottoms[i] = endPage.curY
				}
				e.initColRegionSnap(endPage)
			}
		}
		bi++
	}
}

// estimateImmediateNextHeight 计算紧邻下一块用于超页高keepNext链退化兜底的最小绑定高度
// 入参: prevBlk 当前块指针, nextBlk 紧邻下一块指针, availW 可用排版宽度
// 返回: float64 紧邻下一块最小绑定高度
func (e *docxLayoutEngine) estimateImmediateNextHeight(prevBlk, nextBlk *WordBlock, availW float64) float64 {
	if nextBlk == nil {
		return 0
	}
	gap := 0.0
	prevAfter := 0.0
	prevStyle := ""
	if prevBlk != nil && prevBlk.Kind == "paragraph" && prevBlk.Paragraph != nil {
		prevAfter = prevBlk.Paragraph.SpaceAfter
		prevStyle = prevBlk.Paragraph.StyleID
	}
	if nextBlk.Kind == "paragraph" && nextBlk.Paragraph != nil {
		p := nextBlk.Paragraph
		if !(p.ContextualSpacing && p.StyleID != "" && p.StyleID == prevStyle) {
			gap = math.Max(prevAfter, p.SpaceBefore)
		}
	} else {
		gap = prevAfter
	}
	return gap + e.estimateBlockMinHeight(nextBlk, availW)
}

// estimateKeepNextChainHeight 沿连续keepNext段落链累加最小不可分高度（含链间折叠段距与表格首行真实预估）
// 入参: blocks 块列表, prevBlk 前一块指针, startIdx 起始块索引, availW 可用排版宽度
// 返回: float64 链式最小不可分高度
func (e *docxLayoutEngine) estimateKeepNextChainHeight(blocks []WordBlock, prevBlk *WordBlock, startIdx int, availW float64) float64 {
	if startIdx < 0 || startIdx >= len(blocks) {
		return 0
	}
	total := 0.0
	prevAfter := 0.0
	prevStyle := ""
	if prevBlk != nil && prevBlk.Kind == "paragraph" && prevBlk.Paragraph != nil {
		prevAfter = prevBlk.Paragraph.SpaceAfter
		prevStyle = prevBlk.Paragraph.StyleID
	}
	for i := startIdx; i < len(blocks); i++ {
		blk := &blocks[i]
		if blk.Kind == "paragraph" && blk.Paragraph != nil {
			p := blk.Paragraph
			if !(p.ContextualSpacing && p.StyleID != "" && p.StyleID == prevStyle) {
				total += math.Max(prevAfter, p.SpaceBefore)
			}
			if p.KeepNext && i+1 < len(blocks) {
				lines, paraH := e.breakParagraph(p, 0, availW, 0, false)
				if len(lines) == 0 {
					eb := e.buildEmptyLineBox(p, availW)
					lines = []docxLineBox{eb}
					paraH = eb.height
				}
				if p.KeepLines || len(lines) <= 2 {
					total += paraH
				} else {
					total += lines[0].height + lines[1].height
				}
				prevAfter = p.SpaceAfter
				prevStyle = p.StyleID
				continue
			}
			total += e.estimateBlockMinHeight(blk, availW)
			break
		}
		total += prevAfter + e.estimateBlockMinHeight(blk, availW)
		break
	}
	return total
}

// estimateBlockMinHeight 估算下一块用于keepNext判定的最小不可分高度（支持表格首行真实内容高度测量）
// 入参: blk 目标块指针, availW 可用排版宽度
// 返回: float64 估算最小高度
func (e *docxLayoutEngine) estimateBlockMinHeight(blk *WordBlock, availW float64) float64 {
	if blk == nil {
		return 0
	}
	if blk.Kind == "paragraph" && blk.Paragraph != nil {
		if blk.Paragraph.MathPara != nil {
			docxEnsureMathNode(blk.Paragraph.MathPara)
		}
		if blk.Paragraph.MathPara != nil && blk.Paragraph.MathPara.node != nil {
			_, asc, desc := measureOMMLWithProps(blk.Paragraph.MathPara.node, e.fonts, docxDefaultFontSize, gfxgo.Black, e.doc.MathProperties)
			return math.Max(asc+desc+6.0, 16.0)
		}
		lines, _ := e.breakParagraph(blk.Paragraph, 0, availW, 0, false)
		if len(lines) == 0 {
			return e.buildEmptyLineBox(blk.Paragraph, availW).height
		}
		if blk.Paragraph.KeepLines {
			total := 0.0
			for _, ln := range lines {
				total += ln.height
			}
			return total
		}
		widowOn := blk.Paragraph.WidowControl == nil || *blk.Paragraph.WidowControl
		if widowOn && len(lines) >= 2 {
			return lines[0].height + lines[1].height
		}
		return lines[0].height
	}
	if blk.Kind == "table" && blk.Table != nil && len(blk.Table.Rows) > 0 {
		return e.estimateTableFirstRowHeight(blk.Table, availW)
	}
	return 0
}

// estimateTableFirstRowHeight 真实测量表格首行（含表头+首数据行）单元格内容最小高度
// 入参: tbl 表格指针, availW 可用排版宽度
// 返回: float64 首行最小高度
func (e *docxLayoutEngine) estimateTableFirstRowHeight(tbl *WordTable, availW float64) float64 {
	if tbl == nil || len(tbl.Rows) == 0 {
		return 0
	}
	colWidths := e.resolveTableColWidths(tbl, availW)
	if len(colWidths) == 0 {
		return math.Max(tbl.Rows[0].Height, docxMinCellHeight)
	}
	measureRow := func(row WordTableRow) float64 {
		rowH := math.Max(row.Height, docxMinCellHeight)
		if row.ExactHeight && row.Height > 0 {
			return row.Height
		}
		col := row.GridBefore
		for _, cell := range row.Cells {
			span := max(cell.ColSpan, 1)
			cw := 0.0
			for k := 0; k < span && col+k < len(colWidths); k++ {
				cw += colWidths[col+k]
			}
			if !cell.VMergeContinue {
				padT, padR, padB, padL := docxCellEffectivePadding(cell)
				innerW := math.Max(8.0, cw-padL-padR-tbl.CellSpacing*2.0)
				ch, _, _, _ := e.layoutConstrainedBlocks(cell.Blocks, innerW, "", 0, col)
				need := ch + padT + padB + tbl.CellSpacing*2.0
				if need > rowH {
					rowH = need
				}
			}
			col += span
		}
		return rowH
	}
	h := measureRow(tbl.Rows[0])
	if tbl.Rows[0].IsHeader && len(tbl.Rows) > 1 {
		h += measureRow(tbl.Rows[1])
	}
	return h
}

// placeFloatObj 将浮动图片、形状、图表、SmartArt或VML按wp:anchor、allowOverlap迭代避让与跨页顺移规则加入页面并登记排除区
// 入参: pb 页面构建器指针, fo 浮动对象包装, baseL 当前栏左边界, baseR 当前栏右边界, anchorY 锚点纵坐标, registerExclude 是否登记文字绕排排除区
// 返回: *docxPageBuilder 实际落页构建器指针, bool 是否触发顺移换页
func (e *docxLayoutEngine) placeFloatObj(pb *docxPageBuilder, fo docxFloatObj, baseL, baseR, anchorY float64, registerExclude bool) (*docxPageBuilder, bool) {
	var checkAnc *WordAnchor
	if fo.image != nil {
		checkAnc = fo.image.Anchor
	} else if fo.shape != nil {
		checkAnc = fo.shape.Anchor
	} else if fo.chart != nil {
		checkAnc = fo.chart.Anchor
	} else if fo.smartArt != nil {
		checkAnc = fo.smartArt.Anchor
	}
	if checkAnc != nil && checkAnc.Hidden {
		return pb, false
	}
	mirror := e.doc != nil && e.doc.MirrorMargins
	lineH := fo.lineH
	if lineH <= 0 {
		lineH = docxDefaultFontSize * 1.2
	}
	resolveTargetPageAndBounds := func(anc *WordAnchor, w, h, fallbackX, fallbackY float64, behind bool) (*docxPageBuilder, gfxgo.Rect, bool) {
		target := pb
		tBaseL, tBaseR := baseL, baseR
		pL, pR := e.pageContentX(target)
		tAnchorY := anchorY
		tAnchorX := fo.anchorX
		if tAnchorX <= 0 {
			tAnchorX = tBaseL
		}
		isEven := (target.index+1)%2 == 0
		bounds := docxResolveAnchorRect(anc, w, h, target.width, target.height, target.minY, target.maxY, pL, pR, tBaseL, tBaseR, tAnchorX, tAnchorY, lineH, fallbackX, fallbackY, isEven, mirror)
		relV := ""
		if anc != nil {
			relV = strings.ToLower(strings.TrimSpace(anc.RelFromV))
		}
		isFlowAnchor := relV == "" || relV == "paragraph" || relV == "line"
		movedPage := false
		if registerExclude && isFlowAnchor && !behind && target.hasContent && bounds.Max.Y > target.maxY+0.5 && bounds.Height() <= target.maxY-target.minY+0.5 && !e.balancingMode {
			nextPage := e.nextOrCreatePageAfter(target)
			tBaseL, tAvailW := e.currentColSpan(nextPage)
			tBaseR = tBaseL + tAvailW
			pL, pR = e.pageContentX(nextPage)
			tAnchorY = nextPage.minY
			tAnchorX = tBaseL
			target = nextPage
			isEven = (target.index+1)%2 == 0
			bounds = docxResolveAnchorRect(anc, w, h, target.width, target.height, target.minY, target.maxY, pL, pR, tBaseL, tBaseR, tAnchorX, tAnchorY, lineH, fallbackX, fallbackY, isEven, mirror)
			movedPage = true
		}
		allowOverlap := true
		if anc != nil {
			allowOverlap = anc.AllowOverlap
		}
		if !allowOverlap && !behind {
			dT := 2.0
			if anc != nil && anc.DistTop > dT {
				dT = anc.DistTop
			}
			for pageHop := 0; pageHop < 4; pageHop++ {
				for iter := 0; iter < 16; iter++ {
					shifted := false
					for _, prev := range target.placedFloats {
						if docxRectsOverlap(bounds, prev) {
							bounds = gfxgo.RectXYWH(bounds.Min.X, prev.Max.Y+dT, bounds.Width(), bounds.Height())
							shifted = true
							break
						}
					}
					if !shifted {
						break
					}
				}
				if registerExclude && isFlowAnchor && (target.hasContent || len(target.placedFloats) > 0) && bounds.Max.Y > target.maxY+0.5 && bounds.Height() <= target.maxY-target.minY+0.5 && !e.balancingMode {
					nextPage := e.nextOrCreatePageAfter(target)
					target = nextPage
					tBaseL, tAvailW := e.currentColSpan(target)
					tBaseR = tBaseL + tAvailW
					pL, pR = e.pageContentX(target)
					isEven = (target.index+1)%2 == 0
					nb := docxResolveAnchorRect(anc, w, h, target.width, target.height, target.minY, target.maxY, pL, pR, tBaseL, tBaseR, tBaseL, target.minY, lineH, fallbackX, fallbackY, isEven, mirror)
					bounds = gfxgo.RectXYWH(nb.Min.X, math.Max(target.minY, nb.Min.Y), nb.Width(), nb.Height())
					movedPage = true
					continue
				}
				break
			}
		}
		if !behind {
			target.placedFloats = append(target.placedFloats, bounds)
		}
		return target, bounds, movedPage
	}
	addLayered := func(target *docxPageBuilder, elems []SceneElement, links []SceneLink, behind bool, z int, bounds gfxgo.Rect, anc *WordAnchor) {
		if len(elems) > 0 {
			if behind {
				target.bgZFloats = append(target.bgZFloats, docxZElement{z: z, elems: elems})
			} else {
				target.fgZFloats = append(target.fgZFloats, docxZElement{z: z, elems: elems})
			}
		}
		target.links = append(target.links, links...)
		if anc != nil && anc.LinkURI != "" && !bounds.Empty() {
			target.links = append(target.links, SceneLink{Bounds: bounds, URI: anc.LinkURI})
		}
		target.hasContent = true
	}
	addExclude := func(target *docxPageBuilder, bounds gfxgo.Rect, wrap string, anc *WordAnchor, rotDeg float64, sh *WordShape, im *WordImage) {
		if !registerExclude || wrap == "" || wrap == "none" {
			return
		}
		dL, dR, dT, dB := docxFloatWrapMargin, docxFloatWrapMargin, docxFloatWrapMargin, docxFloatWrapMargin
		effL, effT, effR, effB := 0.0, 0.0, 0.0, 0.0
		wt := ""
		var poly []gfxgo.Point
		if anc != nil {
			dL, dR, dT, dB = anc.DistLeft, anc.DistRight, anc.DistTop, anc.DistBottom
			effL, effT, effR, effB = anc.EffectExtent[0], anc.EffectExtent[1], anc.EffectExtent[2], anc.EffectExtent[3]
			wt = anc.WrapText
			poly = anc.WrapPolygon
		}
		wrapBox := bounds
		wrapLow := strings.ToLower(strings.TrimSpace(wrap))
		if len(poly) >= 3 && rotDeg != 0 {
			wrapBox, poly = docxRotateBoundsAndWrapPolygon(bounds, poly, rotDeg)
		} else if rotDeg != 0 {
			wrapBox = docxRotatedAABB(bounds, rotDeg)
		}
		if (wrapLow == "tight" || wrapLow == "through") && len(poly) < 3 {
			if sh != nil {
				if autoPoly := docxBuildShapeWrapPolygon(sh, bounds, rotDeg, wrapBox); len(autoPoly) >= 3 {
					poly = autoPoly
				}
			} else if im != nil {
				if autoPoly := docxBuildImageAlphaWrapPolygon(im, bounds, rotDeg, wrapBox); len(autoPoly) >= 3 {
					poly = autoPoly
				}
			}
		}
		pL, pR := e.pageContentX(target)
		exRect := gfxgo.Rect{
			Min: gfxgo.Pt(math.Max(pL, wrapBox.Min.X-dL-effL), wrapBox.Min.Y-dT-effT),
			Max: gfxgo.Pt(math.Min(pR, wrapBox.Max.X+dR+effR), wrapBox.Max.Y+dB+effB),
		}
		target.excludes = append(target.excludes, docxFloatExclude{
			rect:     exRect,
			wrap:     wrap,
			wrapText: wt,
			poly:     poly,
			polyBox:  gfxgo.Rect{Min: gfxgo.Pt(wrapBox.Min.X-effL, wrapBox.Min.Y-effT), Max: gfxgo.Pt(wrapBox.Max.X+effR, wrapBox.Max.Y+effB)},
			distL:    dL,
			distR:    dR,
		})
	}
	if fo.image != nil {
		im := fo.image
		w, h := im.Width, im.Height
		if w <= 0 || h <= 0 {
			w, h = 72, 72
		}
		target, bounds, moved := resolveTargetPageAndBounds(im.Anchor, w, h, im.X, im.Y, im.BehindDoc)
		elems := e.buildImageElementsEx(im, bounds.Min.X, bounds.Min.Y, bounds.Width(), bounds.Height())
		z := 0
		if im.Anchor != nil {
			z = im.Anchor.RelativeHeight
		}
		addLayered(target, elems, nil, im.BehindDoc, z, bounds, im.Anchor)
		addExclude(target, bounds, im.Wrap, im.Anchor, im.Rotation, nil, im)
		return target, moved
	}
	if fo.shape != nil {
		sh := fo.shape
		w, h := sh.Width, sh.Height
		if w <= 0 && h <= 0 && !sh.IsGroup && !sh.IsCanvas {
			return pb, false
		}
		target, bounds, moved := resolveTargetPageAndBounds(sh.Anchor, w, h, sh.X, sh.Y, sh.BehindDoc)
		renderSh := sh
		if sh.Anchor != nil && (sh.Anchor.PctWidth > 0 || sh.Anchor.PctHeight > 0) && (math.Abs(bounds.Width()-sh.Width) > 0.5 || math.Abs(bounds.Height()-sh.Height) > 0.5) {
			cp := *sh
			cp.Width = bounds.Width()
			cp.Height = bounds.Height()
			renderSh = &cp
		}
		z := 0
		if sh.Anchor != nil {
			z = sh.Anchor.RelativeHeight
		}
		prevAct, prevT, prevB, prevZ := e.curFloatActive, e.curFloatTarget, e.curFloatBehind, e.curFloatRelH
		e.curFloatActive, e.curFloatTarget, e.curFloatBehind, e.curFloatRelH = true, target, sh.BehindDoc, z
		elems, links := e.buildShapeElementsEx(renderSh, bounds.Min.X, bounds.Min.Y)
		e.curFloatActive, e.curFloatTarget, e.curFloatBehind, e.curFloatRelH = prevAct, prevT, prevB, prevZ
		addLayered(target, elems, links, sh.BehindDoc, z, bounds, sh.Anchor)
		addExclude(target, bounds, sh.Wrap, sh.Anchor, renderSh.Rotation, renderSh, nil)
		return target, moved
	}
	if fo.chart != nil {
		ch := fo.chart
		target, bounds, moved := resolveTargetPageAndBounds(ch.Anchor, ch.Width, ch.Height, ch.X, ch.Y, ch.BehindDoc)
		elems := e.buildChartElements(ch, bounds.Min.X, bounds.Min.Y, bounds.Width(), bounds.Height())
		z := 0
		if ch.Anchor != nil {
			z = ch.Anchor.RelativeHeight
		}
		addLayered(target, elems, nil, ch.BehindDoc, z, bounds, ch.Anchor)
		addExclude(target, bounds, ch.Wrap, ch.Anchor, 0, nil, nil)
		return target, moved
	}
	if fo.smartArt != nil {
		sa := fo.smartArt
		target, bounds, moved := resolveTargetPageAndBounds(sa.Anchor, sa.Width, sa.Height, sa.X, sa.Y, sa.BehindDoc)
		elems := e.buildSmartArtElements(sa, bounds.Min.X, bounds.Min.Y, bounds.Width(), bounds.Height())
		z := 0
		if sa.Anchor != nil {
			z = sa.Anchor.RelativeHeight
		}
		addLayered(target, elems, nil, sa.BehindDoc, z, bounds, sa.Anchor)
		addExclude(target, bounds, sa.Wrap, sa.Anchor, 0, nil, nil)
		return target, moved
	}
	if fo.vml != nil {
		v := fo.vml
		slotStart := len(e.linkedTxbxAll)
		elems, hints := e.buildVMLElements(v, pb.width, pb.height)
		behind := v.BehindDoc
		z := 0
		origMinX, origMinY := 0.0, 0.0
		bw, bh := v.Width, v.Height
		wrapType := ""
		vmlAnc := &WordAnchor{
			RelFromH:     "column",
			RelFromV:     "paragraph",
			AllowOverlap: true,
			DistLeft:     docxFloatWrapMargin,
			DistRight:    docxFloatWrapMargin,
			DistTop:      docxFloatWrapMargin,
			DistBottom:   docxFloatWrapMargin,
		}
		if len(hints) > 0 {
			h0 := hints[0]
			z = h0.ZIndex
			if h0.BehindDoc || h0.IsWatermark {
				behind = true
			}
			origMinX, origMinY = h0.Bounds.Min.X, h0.Bounds.Min.Y
			if h0.Bounds.Width() > 0 {
				bw = h0.Bounds.Width()
			}
			if h0.Bounds.Height() > 0 {
				bh = h0.Bounds.Height()
			}
			wrapType = h0.WrapType
			vmlAnc.BehindDoc = behind
			vmlAnc.RelativeHeight = z
			vmlAnc.WrapText = h0.WrapSide
			vmlAnc.DistLeft = math.Max(h0.MarginLeft, docxFloatWrapMargin)
			vmlAnc.DistRight = math.Max(h0.MarginRight, docxFloatWrapMargin)
			vmlAnc.DistTop = math.Max(h0.MarginTop, docxFloatWrapMargin)
			vmlAnc.DistBottom = math.Max(h0.MarginBottom, docxFloatWrapMargin)
			switch strings.ToLower(strings.TrimSpace(h0.HorizRel)) {
			case "page":
				vmlAnc.RelFromH = "page"
			case "margin", "text":
				vmlAnc.RelFromH = "margin"
			case "column":
				vmlAnc.RelFromH = "column"
			case "char", "character":
				vmlAnc.RelFromH = "character"
			case "left-margin-area":
				vmlAnc.RelFromH = "leftMargin"
			case "right-margin-area":
				vmlAnc.RelFromH = "rightMargin"
			case "inner-margin-area":
				vmlAnc.RelFromH = "insideMargin"
			case "outer-margin-area":
				vmlAnc.RelFromH = "outsideMargin"
			default:
				if h0.IsWatermark {
					vmlAnc.RelFromH = "margin"
				} else if h0.HorizAlign != "" && h0.HorizAlign != "absolute" {
					vmlAnc.RelFromH = "page"
				}
			}
			switch strings.ToLower(strings.TrimSpace(h0.VertRel)) {
			case "page":
				vmlAnc.RelFromV = "page"
			case "margin":
				vmlAnc.RelFromV = "margin"
			case "line":
				vmlAnc.RelFromV = "line"
			case "paragraph", "text":
				vmlAnc.RelFromV = "paragraph"
			case "top-margin-area":
				vmlAnc.RelFromV = "topMargin"
			case "bottom-margin-area":
				vmlAnc.RelFromV = "bottomMargin"
			case "inner-margin-area":
				vmlAnc.RelFromV = "insideMargin"
			case "outer-margin-area":
				vmlAnc.RelFromV = "outsideMargin"
			default:
				if h0.IsWatermark {
					vmlAnc.RelFromV = "margin"
				} else if h0.VertAlign != "" && h0.VertAlign != "absolute" {
					vmlAnc.RelFromV = "page"
				}
			}
			if h0.HorizAlign != "" && h0.HorizAlign != "absolute" {
				vmlAnc.AlignH = h0.HorizAlign
			} else if h0.IsWatermark {
				vmlAnc.AlignH = "center"
			} else {
				vmlAnc.PosX = h0.Bounds.Min.X
				vmlAnc.HasPosX = true
			}
			if h0.VertAlign != "" && h0.VertAlign != "absolute" {
				vmlAnc.AlignV = h0.VertAlign
			} else if h0.IsWatermark {
				vmlAnc.AlignV = "center"
			} else {
				vmlAnc.PosY = h0.Bounds.Min.Y
				vmlAnc.HasPosY = true
			}
			if len(v.shapes) > 0 && strings.EqualFold(v.shapes[0].Style.Position, "absolute") && wrapType != "" && wrapType != "none" && !behind {
				vmlAnc.AllowOverlap = false
			}
		}
		target, bounds, moved := resolveTargetPageAndBounds(vmlAnc, bw, bh, 0, 0, behind)
		dx := bounds.Min.X - origMinX
		dy := bounds.Min.Y - origMinY
		if dx != 0 || dy != 0 {
			elems = e.translateElementsForPage(target, elems, dx, dy, false)
		}
		for si := slotStart; si < len(e.linkedTxbxAll); si++ {
			sl := e.linkedTxbxAll[si]
			sl.page = target
			sl.isFloat = true
			sl.behind = behind
			sl.relHeight = z
			sl.x += dx
			sl.y += dy
		}
		addLayered(target, elems, nil, behind, z, bounds, vmlAnc)
		if wrapType != "" && wrapType != "none" {
			addExclude(target, bounds, wrapType, vmlAnc, 0, nil, nil)
		}
		return target, moved
	}
	return pb, false
}

// paragraphBaseFontSize 返回段落用于字符单位缩进与字符网格换算的基准字号
// 入参: p 段落指针
// 返回: float64 基准字号（单位pt）
func (e *docxLayoutEngine) paragraphBaseFontSize(p *WordParagraph) float64 {
	if p != nil && p.MarkRun != nil && p.MarkRun.FontSize > 0 {
		return p.MarkRun.FontSize
	}
	if p != nil && len(p.Runs) > 0 && p.Runs[0].FontSize > 0 {
		return p.Runs[0].FontSize
	}
	if e.doc != nil && e.doc.DocDefaults != nil && e.doc.DocDefaults.Run != nil && e.doc.DocDefaults.Run.FontSize > 0 {
		return e.doc.DocDefaults.Run.FontSize
	}
	return docxDefaultFontSize
}

// charGridPitch 计算段落在当前节启用字符网格(linesAndChars/snapToChars)时的单格宽度，未启用返回0
// docNormalFontSize 返回文档Normal样式或DocDefaults的全局基准字号用于字符网格计算
// 返回: float64 基准字号（单位pt）
func (e *docxLayoutEngine) docNormalFontSize() float64 {
	if e.doc != nil {
		for i := range e.doc.Styles {
			st := &e.doc.Styles[i]
			if (st.IsDefault && (st.Type == "" || strings.EqualFold(st.Type, "paragraph"))) || strings.EqualFold(st.ID, "Normal") {
				if st.Run != nil && st.Run.FontSize > 0 {
					return st.Run.FontSize
				}
			}
		}
		if e.doc.DocDefaults != nil && e.doc.DocDefaults.Run != nil && e.doc.DocDefaults.Run.FontSize > 0 {
			return e.doc.DocDefaults.Run.FontSize
		}
	}
	return docxDefaultFontSize
}

// charGridPitch 计算当前节字符网格步进宽度（基于文档Normal基准字号与docGrid.CharSpace）
// 入参: p 段落指针
// 返回: float64 字符网格步进宽度（单位pt）
func (e *docxLayoutEngine) charGridPitch(p *WordParagraph) float64 {
	if p == nil || e.inConstrained || e.curPage == nil || e.curPage.sec == nil || e.curPage.sec.DocGrid == nil {
		return 0
	}
	dg := e.curPage.sec.DocGrid
	if !strings.EqualFold(dg.Type, "linesAndChars") && !strings.EqualFold(dg.Type, "snapToChars") {
		return 0
	}
	if p.SnapToGrid != nil && !*p.SnapToGrid {
		return 0
	}
	baseSz := e.docNormalFontSize()
	pitch := baseSz + dg.CharSpace
	if pitch <= 1.0 {
		return 0
	}
	return pitch
}

// effectiveParagraphIndents 计算段落当前页生效的左缩进、右缩进与首行缩进（含字符单位回退与偶数页镜像缩进）
// 入参: p 段落指针, isEvenPage 当前是否为偶数页
// 返回: float64 左缩进, float64 右缩进, float64 首行缩进
func (e *docxLayoutEngine) effectiveParagraphIndents(p *WordParagraph, isEvenPage bool) (float64, float64, float64) {
	if p == nil {
		return 0, 0, 0
	}
	charStep := e.charGridPitch(p)
	if charStep <= 0 {
		charStep = e.paragraphBaseFontSize(p)
	}
	indentL := p.IndentLeft
	if indentL == 0 && p.LeftChars != 0 {
		indentL = p.LeftChars * charStep
	}
	indentR := p.IndentRight
	if indentR == 0 && p.RightChars != 0 {
		indentR = p.RightChars * charStep
	}
	firstLine := p.FirstLine
	if firstLine == 0 {
		if p.HangingChars != 0 {
			firstLine = -p.HangingChars * charStep
		} else if p.FirstLineChars != 0 {
			firstLine = p.FirstLineChars * charStep
		}
	}
	if p.MirrorIndents && isEvenPage {
		indentL, indentR = indentR, indentL
	}
	return indentL, indentR, firstLine
}

// applyLineGridSnap 按Word文档行网格规则计算最终行高与基线偏移（支持atLeast吸附与多倍行距按基准格倍乘）
// 入参: p 段落指针, singleH 单倍内容自然行高, lineH 初始行高, baselineOff 初始基线偏移
// 返回: float64 吸附后行高, float64 吸附后基线偏移
func (e *docxLayoutEngine) applyLineGridSnap(p *WordParagraph, singleH, lineH, baselineOff float64) (float64, float64) {
	if p == nil || p.LineRule == "exact" {
		return lineH, baselineOff
	}
	if e.inConstrained || e.curPage == nil || e.curPage.sec == nil || e.curPage.sec.DocGrid == nil || e.curPage.sec.DocGrid.LinePitch <= 0 {
		return lineH, baselineOff
	}
	dgType := strings.ToLower(strings.TrimSpace(e.curPage.sec.DocGrid.Type))
	if dgType == "" || dgType == "default" {
		return lineH, baselineOff
	}
	if p.SnapToGrid != nil && !*p.SnapToGrid {
		return lineH, baselineOff
	}
	pitch := e.curPage.sec.DocGrid.LinePitch
	tol := math.Min(pitch*0.18, 3.0)
	if p.LineRule == "atLeast" {
		snapped := math.Ceil((lineH-tol)/pitch) * pitch
		if snapped < pitch {
			snapped = pitch
		}
		if snapped > lineH {
			baselineOff += (snapped - lineH) * 0.5
			lineH = snapped
		}
		return lineH, baselineOff
	}
	mult := p.LineSpacing
	if mult <= 0 {
		mult = 1.0
	}
	baseGrid := math.Ceil((singleH-tol)/pitch) * pitch
	if baseGrid < pitch {
		baseGrid = pitch
	}
	gridLineH := baseGrid * mult
	if gridLineH > lineH {
		baselineOff += (gridLineH - lineH) * 0.5
		lineH = gridLineH
	}
	return lineH, baselineOff
}

// buildEmptyLineBox 按段落标记字符样式、行距规则与文档网格构造真实高度的空行盒子
// 入参: p 段落指针, availW 行可用宽度
// 返回: docxLineBox 空行盒子
func (e *docxLayoutEngine) buildEmptyLineBox(p *WordParagraph, availW float64) docxLineBox {
	fam := "Calibri"
	sz := docxDefaultFontSize
	bold, italic := false, false
	if p != nil && p.MarkRun != nil {
		if p.MarkRun.FontFamily != "" {
			fam = p.MarkRun.FontFamily
		}
		if p.MarkRun.FontSize > 0 {
			sz = p.MarkRun.FontSize
		}
		bold = p.MarkRun.Bold
		italic = p.MarkRun.Italic
	} else if p != nil && len(p.Runs) > 0 {
		if p.Runs[0].FontFamily != "" {
			fam = p.Runs[0].FontFamily
		}
		if p.Runs[0].FontSize > 0 {
			sz = p.Runs[0].FontSize
		}
		bold = p.Runs[0].Bold
		italic = p.Runs[0].Italic
	}
	asc, desc, lg := e.fonts.lineMetrics(fam, bold, italic, sz)
	singleH := math.Max(asc+desc+lg, sz*1.15)
	lineH := singleH
	baselineOff := asc
	if p != nil {
		switch p.LineRule {
		case "exact":
			if p.LineSpacing > 0 {
				lineH = p.LineSpacing
				baselineOff = math.Max(lineH-desc, lineH*0.80)
			}
		case "atLeast":
			if p.LineSpacing > lineH {
				extra := p.LineSpacing - lineH
				lineH = p.LineSpacing
				baselineOff = asc + extra
			}
			lineH, baselineOff = e.applyLineGridSnap(p, singleH, lineH, baselineOff)
		default:
			mult := p.LineSpacing
			if mult <= 0 {
				mult = 1.0
			}
			lineH = singleH * mult
			lineH, baselineOff = e.applyLineGridSnap(p, singleH, lineH, baselineOff)
		}
	}
	return docxLineBox{height: lineH, ascent: asc, descent: desc, baselineOff: baselineOff, availW: availW}
}

// estimateDynamicFieldText 为尚未完成分页回填的动态域返回折行阶段使用的合理估算占位文本
// 入参: text 当前Run文本, instr 域指令字符串
// 返回: string 用于折行测宽的估算文本
func (e *docxLayoutEngine) estimateDynamicFieldText(text, instr string) string {
	if text == "" {
		return ""
	}
	if !docxIsDynamicFieldToken(text) {
		return text
	}
	norm := strings.ToUpper(strings.TrimSpace(docxNormalizeDynamicFieldExpr(instr)))
	if strings.HasPrefix(norm, "PAGE") || strings.HasPrefix(norm, "NUMPAGES") || strings.HasPrefix(norm, "SECTIONPAGES") || strings.HasPrefix(norm, "PAGEREF") || strings.HasPrefix(norm, "NOTEREF") || strings.HasPrefix(norm, "SECTION") {
		return "88"
	}
	if strings.HasPrefix(norm, "REF ") {
		bm := strings.TrimSpace(strings.TrimPrefix(norm, "REF "))
		if f := strings.Fields(bm); len(f) > 0 && e.doc != nil && len(e.doc.bookmarkTexts) > 0 {
			for k, v := range e.doc.bookmarkTexts {
				if strings.EqualFold(k, f[0]) && v != "" {
					return v
				}
			}
		}
		return "0000"
	}
	if strings.HasPrefix(norm, "STYLEREF") {
		return "Section"
	}
	return "88"
}

// layoutFlowParagraph 执行正文段落的分页、按Run延迟浮动锚点定位、首字下沉、孤行控制、跨栏重折行、同框合并与多栏脚注防覆盖
// 入参: p 段落指针, contentL 当前栏左边界, availW 可用排版宽度, nextMinH 后续跟随块最小高度
func (e *docxLayoutEngine) layoutFlowParagraph(p *WordParagraph, contentL, availW, nextMinH float64) {
	e.layoutFlowParagraphWithImm(p, contentL, availW, nextMinH, nextMinH)
}

// layoutFlowParagraphWithImm 执行正文段落流式分页并在超页高keepNext链时降级绑定紧邻下一块、同时按节设置绘制行号
// 入参: p 段落指针, contentL 当前栏左边界, availW 可用排版宽度, nextMinH 连续keepNext链最小高度, immNextH 紧邻下一块最小高度
func (e *docxLayoutEngine) layoutFlowParagraphWithImm(p *WordParagraph, contentL, availW, nextMinH, immNextH float64) {
	pb := e.curPage
	revMode := ""
	if e.doc != nil {
		revMode = e.doc.RevisionMode
	}
	if p.PageBreakBefore && pb.hasContent {
		if e.balancingMode {
			e.balanceOverflow = true
			return
		}
		e.finishColumnRegion(pb)
		pb = e.startPage(pb.secIdx, pb.sec)
		contentL, availW = e.currentColSpan(pb)
	}
	gap := 0.0
	if pb.hasContent {
		if p.ContextualSpacing && p.StyleID != "" && p.StyleID == pb.prevStyleID {
			gap = 0
		} else {
			gap = math.Max(pb.prevAfter, p.SpaceBefore)
		}
	} else if pb.index == 0 && pb.colIdx == 0 && p.SpaceBefore > 0 {
		gap = p.SpaceBefore
	}
	if p.MathPara != nil {
		docxEnsureMathNode(p.MathPara)
	}
	if p.MathPara != nil && p.MathPara.node != nil && len(p.Runs) == 0 {
		_, asc, desc := measureOMMLWithProps(p.MathPara.node, e.fonts, docxDefaultFontSize, gfxgo.Black, e.doc.MathProperties)
		mh := math.Max(asc+desc+6.0, 16.0)
		if pb.hasContent && pb.curY+gap+mh > pb.maxY+0.5 {
			pb = e.advanceColumnOrPage()
			if e.balancingMode && e.balanceOverflow {
				return
			}
			contentL, availW = e.currentColSpan(pb)
			gap = 0
		}
		pb.curY += gap
		for _, bm := range p.Bookmarks {
			e.bookmarkLocs[bm] = docxBookmarkLoc{page: pb.index, top: pb.curY}
		}
		pIndL, pIndR, _ := e.effectiveParagraphIndents(p, (pb.index+1)%2 == 0)
		elems, _, rAsc, rDesc := renderOMMLToSceneWithProps(p.MathPara.node, e.fonts, contentL+pIndL, pb.curY+asc+2.0, docxDefaultFontSize, gfxgo.Black, math.Max(24.0, availW-pIndL-pIndR), e.doc.MathProperties)
		pb.bodyElements = append(pb.bodyElements, elems...)
		pb.curY += math.Max(rAsc+rDesc+6.0, mh)
		pb.hasContent = true
		pb.prevAfter = p.SpaceAfter
		pb.prevStyleID = p.StyleID
		pb.prevBarTabs = nil
		pb.prevParaBdrKey = ""
		return
	}
	floats := docxCollectParagraphFloats(p)
	firstTextRunIdx := -1
	for ri, r := range p.Runs {
		if docxRunVisible(r, revMode) && (r.Text != "" || r.Tab || r.PTab != nil || r.Math != nil || r.Ruby != nil || (r.Image != nil && r.Image.Inline) || (r.Shape != nil && r.Shape.Inline)) {
			firstTextRunIdx = ri
			break
		}
	}
	var headFloats []docxFloatObj
	var deferredFloats []docxFloatObj
	for _, fo := range floats {
		var anc *WordAnchor
		if fo.image != nil {
			anc = fo.image.Anchor
		} else if fo.shape != nil {
			anc = fo.shape.Anchor
		} else if fo.chart != nil {
			anc = fo.chart.Anchor
		} else if fo.smartArt != nil {
			anc = fo.smartArt.Anchor
		}
		relH, relV := "", ""
		if anc != nil {
			relH = strings.ToLower(strings.TrimSpace(anc.RelFromH))
			relV = strings.ToLower(strings.TrimSpace(anc.RelFromV))
		} else if fo.vml != nil && len(fo.vml.shapes) > 0 {
			relH = strings.ToLower(strings.TrimSpace(fo.vml.shapes[0].Style.HorizRel))
			relV = strings.ToLower(strings.TrimSpace(fo.vml.shapes[0].Style.VertRel))
		}
		isPageFixed := relV == "page" || relV == "margin" || relV == "topmargin" || relV == "bottommargin" || relV == "insidemargin" || relV == "outsidemargin"
		isParaAnchored := relV == "paragraph" || (relV == "" && relH != "character" && relH != "char")
		if isPageFixed || isParaAnchored || firstTextRunIdx < 0 || fo.runIdx <= firstTextRunIdx {
			headFloats = append(headFloats, fo)
		} else {
			deferredFloats = append(deferredFloats, fo)
		}
	}
	origAvailW := availW
	dropCharText, dropCharRun, dropPara, dropWholePara := docxExtractDropCap(p, revMode)
	allItems := e.tokenizeParagraph(dropPara)
	var barTabs []float64
	for _, ts := range p.TabStops {
		if ts.Align == "bar" {
			barTabs = append(barTabs, ts.Pos)
		}
	}
	lines, _ := e.breakParagraphItems(dropPara, allItems, contentL, availW, pb.curY+gap, true, nil, false, barTabs)
	if len(lines) == 0 && !dropWholePara {
		lines = []docxLineBox{e.buildEmptyLineBox(p, availW)}
	}
	calcLinesH := func(ls []docxLineBox) float64 {
		h := 0.0
		for _, ln := range ls {
			h += ln.height
		}
		return h
	}
	totalH := calcLinesH(lines)
	pageAvailH := pb.maxY - pb.minY
	widowOn := p.WidowControl == nil || *p.WidowControl
	effKeepBind := nextMinH
	if p.KeepNext && totalH+effKeepBind > pageAvailH && immNextH > 0 {
		effKeepBind = immNextH
	}
	checkPreBreak := func(ls []docxLineBox, tH float64, curGap float64) bool {
		if !pb.hasContent || len(ls) == 0 {
			return false
		}
		availH := pb.maxY - pb.minY
		if p.KeepLines && tH <= availH && pb.curY+curGap+tH > pb.maxY+0.5 {
			return true
		}
		if p.KeepNext && effKeepBind > 0 && tH+effKeepBind <= availH && pb.curY+curGap+tH+effKeepBind > pb.maxY+0.5 {
			return true
		}
		if p.KeepNext && effKeepBind > 0 && tH+effKeepBind > availH && len(ls) > 0 && ls[0].height+effKeepBind <= availH && pb.curY+curGap+ls[0].height+effKeepBind > pb.maxY+0.5 {
			return true
		}
		if widowOn && len(ls) == 3 && tH <= availH && pb.curY+curGap+tH > pb.maxY+0.5 {
			return true
		}
		if widowOn && len(ls) >= 2 && pb.curY+curGap+ls[0].height+ls[1].height > pb.maxY+0.5 && ls[0].height+ls[1].height <= availH {
			return true
		}
		if pb.curY+curGap+ls[0].height > pb.maxY+0.5 {
			return true
		}
		return false
	}
	if checkPreBreak(lines, totalH, gap) {
		pb = e.advanceColumnOrPage()
		contentL, availW = e.currentColSpan(pb)
		gap = 0
		if e.balancingMode && e.balanceOverflow {
			return
		}
	}
	if dropCharText != "" {
		dcLines := p.DropCap.Lines
		if dcLines < 1 {
			dcLines = 3
		}
		baseLineH := docxDefaultFontSize * 1.2
		baseAsc := docxDefaultFontSize * 0.9
		if len(lines) > 0 {
			baseLineH = lines[0].height
			baseAsc = lines[0].ascent
		}
		dcHeight := baseLineH*float64(dcLines-1) + baseAsc
		if pb.hasContent && pb.curY+gap+dcHeight > pb.maxY+0.5 && dcHeight <= pageAvailH {
			pb = e.advanceColumnOrPage()
			contentL, availW = e.currentColSpan(pb)
			gap = 0
		}
	}
	if len(barTabs) > 0 && len(pb.prevBarTabs) > 0 && gap > 0.25 && pb.curY == pb.prevBarY {
		for _, bx := range barTabs {
			for _, pbx := range pb.prevBarTabs {
				if math.Abs(bx-pbx) <= 0.5 {
					pb.bodyElements = append(pb.bodyElements, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{
							Path:    docxLinePath(contentL+bx, pb.curY, contentL+bx, pb.curY+gap),
							Stroke:  &SceneStroke{Paint: SolidScenePaint(gfxgo.Black), Width: 0.5, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter},
							Matrix:  gfxgo.Identity(),
							Opacity: 1,
						},
					})
					break
				}
			}
		}
	}
	pb.curY += gap
	curIndL, _, curFirst := e.effectiveParagraphIndents(p, (pb.index+1)%2 == 0)
	if len(headFloats) > 0 {
		oldPB := pb
		oldBGZ := len(oldPB.bgZFloats)
		oldFGZ := len(oldPB.fgZFloats)
		oldLinks := len(oldPB.links)
		oldExcl := len(oldPB.excludes)
		oldPlaced := len(oldPB.placedFloats)
		oldHasContent := oldPB.hasContent
		var placedOnOld []docxFloatObj
		var movedTarget *docxPageBuilder
		for _, fo := range headFloats {
			fo.anchorX = contentL + curIndL + curFirst
			tPB, moved := e.placeFloatObj(pb, fo, contentL, contentL+availW, pb.curY, true)
			if moved && tPB != nil && tPB != oldPB && !e.balancingMode {
				movedTarget = tPB
			} else if tPB == oldPB {
				placedOnOld = append(placedOnOld, fo)
			}
		}
		if movedTarget != nil && movedTarget != oldPB {
			oldPB.bgZFloats = oldPB.bgZFloats[:oldBGZ]
			oldPB.fgZFloats = oldPB.fgZFloats[:oldFGZ]
			oldPB.links = oldPB.links[:oldLinks]
			oldPB.excludes = oldPB.excludes[:oldExcl]
			oldPB.placedFloats = oldPB.placedFloats[:oldPlaced]
			oldPB.hasContent = oldHasContent
			e.finishColumnRegion(oldPB)
			e.curPage = movedTarget
			pb = movedTarget
			if pb.colCount > 1 && !pb.colSnap.active {
				e.initColRegionSnap(pb)
			}
			contentL, availW = e.currentColSpan(pb)
			curIndL, _, curFirst = e.effectiveParagraphIndents(p, (pb.index+1)%2 == 0)
			for _, fo := range placedOnOld {
				fo.anchorX = contentL + curIndL + curFirst
				e.placeFloatObj(pb, fo, contentL, contentL+availW, pb.curY, true)
			}
		}
	}
	if dropCharText != "" {
		dcLines := p.DropCap.Lines
		if dcLines < 1 {
			dcLines = 3
		}
		baseLineH := docxDefaultFontSize * 1.2
		baseAsc := docxDefaultFontSize * 0.9
		if len(lines) > 0 {
			baseLineH = lines[0].height
			baseAsc = lines[0].ascent
		}
		dcTargetH := baseLineH*float64(dcLines-1) + baseAsc
		capRatio := 0.72
		if face, gid := e.fonts.resolveGlyph(dropCharRun.FontFamily, dropCharRun.Bold, dropCharRun.Italic, 'H'); face != nil && gid != 0 {
			if gp, ok := e.fonts.glyphOutline(face, gid); ok && !gp.Empty() {
				if r := gp.Bounds().Height(); r >= 0.50 && r <= 0.95 {
					capRatio = r
				}
			} else if ascVal := face.Ascent(); ascVal > 0 {
				if r := (ascVal / 1000.0) * 0.85; r >= 0.50 && r <= 0.95 {
					capRatio = r
				}
			}
		}
		dcSize := dcTargetH / capRatio
		dcAsc, _, _ := e.fonts.lineMetrics(dropCharRun.FontFamily, dropCharRun.Bold, dropCharRun.Italic, dcSize)
		dcCapH := dcSize * capRatio
		dcBaseline := pb.curY + dcTargetH
		dcTopY := dcBaseline - dcAsc
		dcW := e.fonts.measureText(dropCharRun.FontFamily, dropCharRun.Bold, dropCharRun.Italic, dcSize, dropCharText)
		dcX := contentL + curIndL
		if p.DropCap.Type == "margin" {
			dcX = math.Max(4.0, contentL-dcW-p.DropCap.HSpace-4.0)
		}
		st := buildSceneText(e.fonts, dcX, dcTopY, dcSize, dropCharRun.FontFamily, dropCharRun.Bold, dropCharRun.Italic, docxEffectiveColor(dropCharRun.Color), dropCharText)
		st.Baseline = dcBaseline
		pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: st})
		pb.hasContent = true
		if p.DropCap.Type != "margin" {
			exH := math.Max(dcCapH, baseLineH*float64(dcLines))
			exR := gfxgo.RectXYWH(dcX, pb.curY, dcW+p.DropCap.HSpace+4.0, exH)
			pb.excludes = append(pb.excludes, docxFloatExclude{rect: exR, wrap: "square", wrapText: "right"})
		}
		if dropWholePara {
			for _, bm := range p.Bookmarks {
				e.bookmarkLocs[bm] = docxBookmarkLoc{page: pb.index, top: pb.curY}
			}
			pb.prevAfter = 0
			pb.prevStyleID = p.StyleID
			pb.prevBarTabs = nil
			pb.prevParaBdrKey = ""
			return
		}
	}
	if len(pb.excludes) > 0 || len(headFloats) > 0 || dropCharText != "" || math.Abs(availW-origAvailW) > 0.5 || p.MirrorIndents {
		lines, _ = e.breakParagraphItems(dropPara, allItems, contentL, availW, pb.curY, true, nil, false, barTabs)
		if len(lines) == 0 {
			lines = []docxLineBox{e.buildEmptyLineBox(p, availW)}
		}
		totalH = calcLinesH(lines)
		if len(headFloats) == 0 && dropCharText == "" && checkPreBreak(lines, totalH, 0) {
			pb = e.advanceColumnOrPage()
			if e.balancingMode && e.balanceOverflow {
				return
			}
			contentL, availW = e.currentColSpan(pb)
			lines, _ = e.breakParagraphItems(dropPara, allItems, contentL, availW, pb.curY, true, nil, false, barTabs)
			if len(lines) == 0 {
				lines = []docxLineBox{e.buildEmptyLineBox(p, availW)}
			}
		}
	}
	for _, bm := range p.Bookmarks {
		e.bookmarkLocs[bm] = docxBookmarkLoc{page: pb.index, top: pb.curY}
		if lbl := strings.TrimSpace(p.ListLabel); lbl != "" {
			e.bookmarkListLabel[bm] = lbl
			e.bookmarkFullLabel[bm] = lbl
		}
	}
	if p.StyleID != "" {
		if plain := strings.TrimSpace(docxParagraphPlainTextWithMode(p, revMode)); plain != "" {
			key := strings.ToLower(strings.ReplaceAll(strings.TrimSpace(p.StyleID), " ", ""))
			lbl := strings.TrimSpace(p.ListLabel)
			rec := docxStyleRefRec{page: pb.index, top: pb.curY, styleKey: key, text: plain, listLabel: lbl, fullLabel: lbl, outlineLevel: p.OutlineLevel}
			e.styleRefs = append(e.styleRefs, rec)
			for _, alias := range e.styleAliases[key] {
				if alias != key {
					ar := rec
					ar.styleKey = alias
					e.styleRefs = append(e.styleRefs, ar)
				}
			}
		}
	}
	if len(p.Runs) > 0 {
		curCharSid := ""
		var curCharBuf strings.Builder
		flushCharStyle := func() {
			if curCharSid == "" {
				return
			}
			txt := strings.TrimSpace(curCharBuf.String())
			if txt != "" {
				key := strings.ToLower(strings.ReplaceAll(strings.TrimSpace(curCharSid), " ", ""))
				rec := docxStyleRefRec{page: pb.index, top: pb.curY, styleKey: key, text: txt, isCharStyle: true}
				e.styleRefs = append(e.styleRefs, rec)
				for _, alias := range e.styleAliases[key] {
					if alias != key {
						ar := rec
						ar.styleKey = alias
						e.styleRefs = append(e.styleRefs, ar)
					}
				}
			}
			curCharSid = ""
			curCharBuf.Reset()
		}
		for ri := range p.Runs {
			rr := &p.Runs[ri]
			if !docxRunVisible(*rr, revMode) {
				continue
			}
			if rr.StyleID != "" && rr.Text != "" {
				if curCharSid != "" && !strings.EqualFold(curCharSid, rr.StyleID) {
					flushCharStyle()
				}
				curCharSid = rr.StyleID
				curCharBuf.WriteString(rr.Text)
			} else if curCharSid != "" {
				flushCharStyle()
			}
		}
		flushCharStyle()
	}
	bdrKey := ""
	if p.Borders[0] != nil || p.Borders[1] != nil || p.Borders[2] != nil || p.Borders[3] != nil {
		var kb strings.Builder
		fmt.Fprintf(&kb, "%.1f|%.1f|", p.IndentLeft, p.IndentRight)
		for side := 0; side < 4; side++ {
			if p.Borders[side] != nil {
				c := p.Borders[side].Paint.Color
				fmt.Fprintf(&kb, "%d:%s:%.2f:%.2f:%.2f:%.2f;", side, p.BorderStyles[side], p.Borders[side].Width, c.R, c.G, c.B)
			}
		}
		bdrKey = kb.String()
	}
	shdKey := ""
	if p.ShadingPaint != nil && p.ShadingPaint.Kind == ScenePaintSolid {
		c := p.ShadingPaint.Color
		shdKey = fmt.Sprintf("solid:%.3f:%.3f:%.3f:%.3f", c.R, c.G, c.B, c.A)
	} else if p.Shading != nil {
		c := *p.Shading
		shdKey = fmt.Sprintf("solid:%.3f:%.3f:%.3f:%.3f", c.R, c.G, c.B, c.A)
	}
	mergeWithPrevBox := pb.hasContent && bdrKey != "" && pb.prevParaBdrKey == bdrKey && pb.prevParaColIdx == pb.colIdx && pb.prevParaEndY > 0 && pb.curY-pb.prevParaEndY <= gap+1.5
	mergeWithPrevShd := pb.hasContent && shdKey != "" && pb.prevParaShdKey == shdKey && pb.prevParaColIdx == pb.colIdx && pb.prevParaEndY > 0 && pb.curY-pb.prevParaEndY <= gap+1.5
	if mergeWithPrevBox && pb.prevParaBotBdrStart >= 0 && pb.prevParaBotBdrEnd <= len(pb.bodyElements) && pb.prevParaBotBdrStart < pb.prevParaBotBdrEnd {
		for bi := pb.prevParaBotBdrStart; bi < pb.prevParaBotBdrEnd; bi++ {
			pb.bodyElements[bi] = SceneElement{Kind: SceneElementPath, Path: &ScenePath{Matrix: gfxgo.Identity()}}
		}
	}
	outlineRecorded := false
	segStartY := pb.curY
	segPage := pb
	segColL := contentL
	segAvailW := availW
	lastBotStart, lastBotEnd := -1, -1
	flushParaBox := func(target *docxPageBuilder, cL, aW, y0, y1 float64, isFirstSeg, isLastSeg bool) {
		if y1 <= y0 {
			return
		}
		bIndL, bIndR, bFirst := e.effectiveParagraphIndents(p, (target.index+1)%2 == 0)
		boxL := cL + bIndL
		if bFirst < 0 {
			boxL = math.Max(cL, boxL+bFirst)
		}
		boxR := math.Max(boxL+12.0, cL+aW-bIndR)
		topY := y0
		if isFirstSeg && (mergeWithPrevBox || mergeWithPrevShd) && target == pb && target.prevParaEndY > 0 && target.prevParaEndY < y0 {
			topY = target.prevParaEndY
		}
		rect := gfxgo.Rect{Min: gfxgo.Pt(boxL, topY), Max: gfxgo.Pt(boxR, y1)}
		if p.ShadingPaint != nil {
			target.bgElements = append(target.bgElements, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     docxRectPath(rect),
					Fill:     *p.ShadingPaint,
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
		} else if p.Shading != nil {
			bg := *p.Shading
			if bg.A == 0 {
				bg.A = 1
			}
			target.bgElements = append(target.bgElements, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     docxRectPath(rect),
					Fill:     SolidScenePaint(bg),
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
				},
			})
		}
		bL := rect.Min.X - p.BorderSpace[3]
		bR := rect.Max.X + p.BorderSpace[1]
		bT := rect.Min.Y - p.BorderSpace[0]
		if isFirstSeg && mergeWithPrevBox && target == pb {
			bT = rect.Min.Y
		}
		bB := rect.Max.Y + p.BorderSpace[2]
		if isFirstSeg && mergeWithPrevBox && target == pb && p.BorderBetween != nil {
			midY := 0.5 * (rect.Min.Y + y0)
			target.bodyElements = append(target.bodyElements, docxEmitBorderElements(bL, midY, bR, midY, p.BorderBetween, p.BorderBetweenStyle)...)
		} else if isFirstSeg && p.Borders[0] != nil {
			target.bodyElements = append(target.bodyElements, docxEmitBorderElementsWithShadow(bL, bT, bR, bT, p.Borders[0], p.BorderStyles[0], p.BorderShadow[0], false)...)
		}
		if p.Borders[1] != nil {
			target.bodyElements = append(target.bodyElements, docxEmitBorderElementsWithShadow(bR, bT, bR, bB, p.Borders[1], p.BorderStyles[1], p.BorderShadow[1], true)...)
		}
		if isLastSeg && p.Borders[2] != nil {
			lastBotStart = len(target.bodyElements)
			target.bodyElements = append(target.bodyElements, docxEmitBorderElementsWithShadow(bL, bB, bR, bB, p.Borders[2], p.BorderStyles[2], p.BorderShadow[2], true)...)
			lastBotEnd = len(target.bodyElements)
		}
		if p.Borders[3] != nil {
			target.bodyElements = append(target.bodyElements, docxEmitBorderElementsWithShadow(bL, bT, bL, bB, p.Borders[3], p.BorderStyles[3], p.BorderShadow[3], false)...)
		}
		if p.BorderBar != nil {
			barX := rect.Min.X - p.BorderBarSpace
			if e.doc != nil && e.doc.MirrorMargins && (target.index+1)%2 == 0 {
				barX = rect.Max.X + p.BorderBarSpace
			}
			target.bodyElements = append(target.bodyElements, docxEmitBorderElements(barX, rect.Min.Y, barX, rect.Max.Y, p.BorderBar, p.BorderBarStyle)...)
		}
	}
	isFirstSeg := true
	deferredPlaced := make([]bool, len(deferredFloats))
	deferredPage := make([]*docxPageBuilder, len(deferredFloats))
	linesOnCurPage := 0
	rebreakCount := 0
	floatRollbackDone := false
	type paraPageSnap struct {
		pb                 *docxPageBuilder
		bgLen              int
		bodyLen            int
		fgLen              int
		bgZLen             int
		fgZLen             int
		linkLen            int
		exclLen            int
		placedLen          int
		revBarsLen         int
		commentOrderLen    int
		fnLen              int
		pendingFnLen       int
		footnoteSeq        int
		endnoteSeq         int
		usedEndLen         int
		secEndLen          int
		outlineLen         int
		styleRefLen        int
		lineNumCounter     int
		curY               float64
		maxY               float64
		colMaxBottom       float64
		colBottom          float64
		hasContent         bool
		dynTexts           map[*SceneText]docxDynamicTextRec
		bookmarkLocs       map[string]docxBookmarkLoc
		bookmarkListLabel  map[string]string
		bookmarkFullLabel  map[string]string
		bookmarkNoteSeq    map[string]int
		bookmarkNoteIsFoot map[string]bool
	}
	var pSnap paraPageSnap
	if len(deferredFloats) > 0 && !e.balancingMode {
		cb := pb.colTopY
		if pb.colIdx >= 0 && pb.colIdx < len(pb.colBottoms) {
			cb = pb.colBottoms[pb.colIdx]
		}
		var dynSnap map[*SceneText]docxDynamicTextRec
		if len(pb.dynamicTexts) > 0 {
			dynSnap = make(map[*SceneText]docxDynamicTextRec, len(pb.dynamicTexts))
			for k, v := range pb.dynamicTexts {
				dynSnap[k] = v
			}
		}
		bmLocSnap := make(map[string]docxBookmarkLoc, len(e.bookmarkLocs))
		for k, v := range e.bookmarkLocs {
			bmLocSnap[k] = v
		}
		bmListSnap := make(map[string]string, len(e.bookmarkListLabel))
		for k, v := range e.bookmarkListLabel {
			bmListSnap[k] = v
		}
		bmFullSnap := make(map[string]string, len(e.bookmarkFullLabel))
		for k, v := range e.bookmarkFullLabel {
			bmFullSnap[k] = v
		}
		bmNoteSeqSnap := make(map[string]int, len(e.bookmarkNoteSeq))
		for k, v := range e.bookmarkNoteSeq {
			bmNoteSeqSnap[k] = v
		}
		bmNoteFootSnap := make(map[string]bool, len(e.bookmarkNoteIsFoot))
		for k, v := range e.bookmarkNoteIsFoot {
			bmNoteFootSnap[k] = v
		}
		pSnap = paraPageSnap{
			pb:                 pb,
			bgLen:              len(pb.bgElements),
			bodyLen:            len(pb.bodyElements),
			fgLen:              len(pb.fgElements),
			bgZLen:             len(pb.bgZFloats),
			fgZLen:             len(pb.fgZFloats),
			linkLen:            len(pb.links),
			exclLen:            len(pb.excludes),
			placedLen:          len(pb.placedFloats),
			revBarsLen:         len(pb.revBars),
			commentOrderLen:    len(pb.commentOrder),
			fnLen:              len(pb.footnotes),
			pendingFnLen:       len(e.pendingFootnotes),
			footnoteSeq:        e.footnoteSeq,
			endnoteSeq:         e.endnoteSeq,
			usedEndLen:         len(e.usedEndnotes),
			secEndLen:          len(e.secEndnotes),
			outlineLen:         len(e.outlineMarks),
			styleRefLen:        len(e.styleRefs),
			lineNumCounter:     e.lineNumCounter,
			curY:               pb.curY,
			maxY:               pb.maxY,
			colMaxBottom:       pb.colMaxBottom,
			colBottom:          cb,
			hasContent:         pb.hasContent,
			dynTexts:           dynSnap,
			bookmarkLocs:       bmLocSnap,
			bookmarkListLabel:  bmListSnap,
			bookmarkFullLabel:  bmFullSnap,
			bookmarkNoteSeq:    bmNoteSeqSnap,
			bookmarkNoteIsFoot: bmNoteFootSnap,
		}
	}
	paraMinSpanW := math.Max(e.paragraphBaseFontSize(dropPara), 8.0)
	for li := 0; li < len(lines); {
		if e.balancingMode && e.balanceOverflow {
			return
		}
		ln := lines[li]
		needBreak := pb.hasContent && pb.curY+ln.height > pb.maxY+0.5
		if !needBreak && widowOn && li == len(lines)-2 && linesOnCurPage >= 2 && pb.hasContent {
			if pb.curY+ln.height+lines[li+1].height > pb.maxY+0.5 && pb.curY+ln.height <= pb.maxY+0.5 {
				needBreak = true
			}
		}
		if !needBreak && p.KeepNext && li == len(lines)-1 && effKeepBind > 0 && pb.hasContent && linesOnCurPage > 0 {
			if pb.curY+ln.height+effKeepBind > pb.maxY+0.5 && ln.height+effKeepBind <= pb.maxY-pb.minY {
				needBreak = true
			}
		}
		fnNeedH := 0.0
		fnCount := 0
		for _, ip := range ln.items {
			if ip.item.run.FootnoteID > 0 {
				fnCount++
				fnNeedH += e.measureFootnoteHeightAt(pb, ip.item.run.FootnoteID, e.footnoteSeq+fnCount, len(pb.footnotes)+fnCount-1)
			}
		}
		if fnNeedH > 0 {
			sepExtra := 0.0
			if len(pb.footnotes) == 0 {
				sepExtra = 10.0
			}
			fnMaxY := pb.maxY
			if e.balancingMode && e.balancePageMaxY > 0 {
				fnMaxY = e.balancePageMaxY
			}
			afterBottom := math.Max(pb.curY+ln.height, pb.colMaxBottom)
			if !needBreak && pb.hasContent && afterBottom+fnNeedH+sepExtra+6.0 > fnMaxY+0.5 && ln.height+fnNeedH+sepExtra+6.0 <= fnMaxY-pb.minY {
				needBreak = true
			}
		}
		if needBreak {
			flushParaBox(segPage, segColL, segAvailW, segStartY, pb.curY, isFirstSeg, false)
			prevAvailW := availW
			prevExclCount := len(pb.excludes)
			prevEven := (pb.index+1)%2 == 0
			fnCheckMaxY := pb.maxY
			if e.balancingMode && e.balancePageMaxY > 0 {
				fnCheckMaxY = e.balancePageMaxY
			}
			prevPage := pb
			if fnNeedH > 0 && pb.colCount > 1 && pb.colMaxBottom+fnNeedH+16.0 > fnCheckMaxY+0.5 {
				if e.balancingMode {
					e.balanceOverflow = true
					return
				}
				e.finishColumnRegion(pb)
				pb = e.startPage(pb.secIdx, pb.sec)
			} else {
				pb = e.advanceColumnOrPage()
				if e.balancingMode && e.balanceOverflow {
					return
				}
			}
			contentL, availW = e.currentColSpan(pb)
			if !e.balancingMode && pb != prevPage && pb.colSnap.active && pb.colSnap.carryPara == nil && ln.startItem < len(allItems) {
				pb.colSnap.carryPara = dropPara
				pb.colSnap.carryItems = append([]docxInlineItem(nil), allItems[ln.startItem:]...)
				pb.colSnap.carryBarTabs = append([]float64(nil), barTabs...)
			}
			segPage = pb
			segColL = contentL
			segAvailW = availW
			segStartY = pb.curY
			isFirstSeg = false
			linesOnCurPage = 0
			curEven := (pb.index+1)%2 == 0
			if (math.Abs(availW-prevAvailW) > 0.5 || len(pb.excludes) != prevExclCount || (p.MirrorIndents && curEven != prevEven)) && ln.startItem < len(allItems) {
				remLines, _ := e.breakParagraphItems(dropPara, allItems[ln.startItem:], contentL, availW, pb.curY, true, nil, true, barTabs)
				if len(remLines) > 0 {
					for k := range remLines {
						remLines[k].startItem += ln.startItem
					}
					lines = append(lines[:li], remLines...)
					continue
				}
			}
			ln = lines[li]
		}
		if len(pb.excludes) > 0 {
			lIndL, lIndR, lFirst := e.effectiveParagraphIndents(dropPara, (pb.index+1)%2 == 0)
			lineL := contentL + lIndL
			if li == 0 {
				lineL += lFirst
			}
			lineR := math.Max(lineL+paraMinSpanW, contentL+availW-lIndR)
			lineFontMinW := paraMinSpanW
			for _, ip := range ln.items {
				if ip.item.fontSize > lineFontMinW {
					lineFontMinW = ip.item.fontSize
				}
			}
			spans, pushedY := pb.computeEffectiveLineSpans(lineL, lineR, pb.curY, ln.height, lineFontMinW)
			if pushedY > pb.curY {
				if pb.hasContent && pushedY+ln.height > pb.maxY+0.5 {
					flushParaBox(segPage, segColL, segAvailW, segStartY, pb.curY, isFirstSeg, false)
					pb = e.advanceColumnOrPage()
					if e.balancingMode && e.balanceOverflow {
						return
					}
					contentL, availW = e.currentColSpan(pb)
					segPage = pb
					segColL = contentL
					segAvailW = availW
					segStartY = pb.curY
					isFirstSeg = false
					linesOnCurPage = 0
				} else {
					pb.curY = pushedY
				}
				if rebreakCount < 8 && ln.startItem < len(allItems) {
					rebreakCount++
					remLines, _ := e.breakParagraphItems(dropPara, allItems[ln.startItem:], contentL, availW, pb.curY, true, nil, li > 0, barTabs)
					if len(remLines) > 0 {
						for k := range remLines {
							remLines[k].startItem += ln.startItem
						}
						lines = append(lines[:li], remLines...)
						continue
					}
				}
			} else if rebreakCount < 8 && ln.startItem < len(allItems) && len(spans) > 0 {
				hitExclude := false
				for _, ip := range ln.items {
					if ip.width <= 0 {
						continue
					}
					ix0 := contentL + ln.xOffset + ip.x
					ix1 := ix0 + ip.width
					inSpan := false
					for _, sp := range spans {
						if ix0 >= sp.L-1.0 && ix1 <= sp.R+1.0 {
							inSpan = true
							break
						}
					}
					if !inSpan {
						hitExclude = true
						break
					}
				}
				if hitExclude {
					rebreakCount++
					remLines, _ := e.breakParagraphItems(dropPara, allItems[ln.startItem:], contentL, availW, pb.curY, true, nil, li > 0, barTabs)
					if len(remLines) > 0 {
						for k := range remLines {
							remLines[k].startItem += ln.startItem
						}
						lines = append(lines[:li], remLines...)
						continue
					}
				}
			}
		}
		placedNewFloat := false
		var deferredMovedTo *docxPageBuilder
		for fi, fo := range deferredFloats {
			if deferredPlaced[fi] {
				continue
			}
			if (ln.maxRunIdx >= fo.runIdx) || li == len(lines)-1 {
				deferredPlaced[fi] = true
				ax := contentL + ln.xOffset
				for _, ip := range ln.items {
					if ip.item.runIdx >= 0 && ip.item.runIdx <= fo.runIdx {
						ax = contentL + ln.xOffset + ip.x + ip.width
					}
				}
				fo.anchorX = ax
				fo.lineH = ln.height
				tPB, moved := e.placeFloatObj(pb, fo, contentL, contentL+availW, pb.curY, true)
				actualPB := tPB
				if actualPB == nil {
					actualPB = pb
				}
				deferredPage[fi] = actualPB
				if moved && tPB != nil && tPB != pb && !e.balancingMode {
					deferredMovedTo = tPB
				}
				placedNewFloat = true
			}
		}
		if deferredMovedTo != nil && !floatRollbackDone && pSnap.pb == pb {
			floatRollbackDone = true
			oldPB := pSnap.pb
			oldPB.bgElements = oldPB.bgElements[:pSnap.bgLen]
			oldPB.bodyElements = oldPB.bodyElements[:pSnap.bodyLen]
			oldPB.fgElements = oldPB.fgElements[:pSnap.fgLen]
			oldPB.bgZFloats = oldPB.bgZFloats[:pSnap.bgZLen]
			oldPB.fgZFloats = oldPB.fgZFloats[:pSnap.fgZLen]
			oldPB.links = oldPB.links[:pSnap.linkLen]
			oldPB.excludes = oldPB.excludes[:pSnap.exclLen]
			oldPB.placedFloats = oldPB.placedFloats[:pSnap.placedLen]
			oldPB.revBars = oldPB.revBars[:pSnap.revBarsLen]
			for ci := pSnap.commentOrderLen; ci < len(oldPB.commentOrder); ci++ {
				delete(oldPB.commentAnchors, oldPB.commentOrder[ci])
			}
			oldPB.commentOrder = oldPB.commentOrder[:pSnap.commentOrderLen]
			oldPB.footnotes = oldPB.footnotes[:pSnap.fnLen]
			oldPB.maxY = pSnap.maxY
			e.pendingFootnotes = e.pendingFootnotes[:pSnap.pendingFnLen]
			e.footnoteSeq = pSnap.footnoteSeq
			for ei := pSnap.usedEndLen; ei < len(e.usedEndnotes); ei++ {
				delete(e.usedEndnoteSet, e.usedEndnotes[ei])
			}
			e.usedEndnotes = e.usedEndnotes[:pSnap.usedEndLen]
			e.secEndnotes = e.secEndnotes[:pSnap.secEndLen]
			e.endnoteSeq = pSnap.endnoteSeq
			e.bookmarkLocs = pSnap.bookmarkLocs
			e.bookmarkListLabel = pSnap.bookmarkListLabel
			e.bookmarkFullLabel = pSnap.bookmarkFullLabel
			e.bookmarkNoteSeq = pSnap.bookmarkNoteSeq
			e.bookmarkNoteIsFoot = pSnap.bookmarkNoteIsFoot
			if len(pSnap.dynTexts) == 0 {
				clear(oldPB.dynamicTexts)
			} else {
				oldPB.dynamicTexts = make(map[*SceneText]docxDynamicTextRec, len(pSnap.dynTexts))
				for k, v := range pSnap.dynTexts {
					oldPB.dynamicTexts[k] = v
				}
			}
			for fi := range deferredPlaced {
				if deferredPlaced[fi] && deferredPage[fi] == oldPB {
					deferredPlaced[fi] = false
					deferredPage[fi] = nil
				}
			}
			e.outlineMarks = e.outlineMarks[:pSnap.outlineLen]
			e.styleRefs = e.styleRefs[:pSnap.styleRefLen]
			e.lineNumCounter = pSnap.lineNumCounter
			oldPB.curY = pSnap.curY
			oldPB.colMaxBottom = pSnap.colMaxBottom
			if oldPB.colIdx >= 0 && oldPB.colIdx < len(oldPB.colBottoms) {
				oldPB.colBottoms[oldPB.colIdx] = pSnap.colBottom
			}
			oldPB.hasContent = pSnap.hasContent
			e.finishColumnRegion(oldPB)
			e.curPage = deferredMovedTo
			pb = deferredMovedTo
			if pb.colCount > 1 && !pb.colSnap.active {
				e.initColRegionSnap(pb)
			}
			contentL, availW = e.currentColSpan(pb)
			segPage = pb
			segColL = contentL
			segAvailW = availW
			segStartY = pb.curY
			isFirstSeg = true
			outlineRecorded = false
			linesOnCurPage = 0
			rebreakCount = 0
			lines, _ = e.breakParagraphItems(dropPara, allItems, contentL, availW, pb.curY, true, nil, false, barTabs)
			if len(lines) == 0 {
				lines = []docxLineBox{e.buildEmptyLineBox(p, availW)}
			}
			li = 0
			continue
		}
		if placedNewFloat && li+1 < len(lines) && lines[li+1].startItem < len(allItems) {
			nextStart := lines[li+1].startItem
			remLines, _ := e.breakParagraphItems(dropPara, allItems[nextStart:], contentL, availW, pb.curY+ln.height, true, nil, true, barTabs)
			if len(remLines) > 0 {
				for k := range remLines {
					remLines[k].startItem += nextStart
				}
				lines = append(lines[:li+1], remLines...)
			}
		}
		if !outlineRecorded && p.OutlineLevel > 0 {
			outlineRecorded = true
			e.outlineMarks = append(e.outlineMarks, docxOutlineMark{
				title: docxParagraphPlainTextWithMode(p, revMode),
				level: p.OutlineLevel,
				page:  pb.index,
				top:   pb.curY,
			})
		}
		for _, ip := range ln.items {
			if ip.item.run.FootnoteID > 0 {
				fnNum := e.enqueueFootnote(pb, ip.item.run.FootnoteID)
				for _, bm := range ip.item.run.BookmarkNames {
					e.bookmarkNoteSeq[bm] = fnNum
					e.bookmarkNoteIsFoot[bm] = true
				}
				for _, bm := range p.Bookmarks {
					if _, exists := e.bookmarkNoteSeq[bm]; !exists {
						e.bookmarkNoteSeq[bm] = fnNum
						e.bookmarkNoteIsFoot[bm] = true
					}
				}
			}
			if ip.item.run.EndnoteID > 0 {
				seq, exists := e.usedEndnoteSet[ip.item.run.EndnoteID]
				if !exists {
					e.endnoteSeq++
					seq = e.endnoteSeq
					e.usedEndnoteSet[ip.item.run.EndnoteID] = seq
					e.usedEndnotes = append(e.usedEndnotes, ip.item.run.EndnoteID)
					e.secEndnotes = append(e.secEndnotes, ip.item.run.EndnoteID)
				}
				for _, bm := range ip.item.run.BookmarkNames {
					e.bookmarkNoteSeq[bm] = seq
					e.bookmarkNoteIsFoot[bm] = false
				}
				for _, bm := range p.Bookmarks {
					if _, exists := e.bookmarkNoteSeq[bm]; !exists {
						e.bookmarkNoteSeq[bm] = seq
						e.bookmarkNoteIsFoot[bm] = false
					}
				}
			}
			for _, bm := range ip.item.run.BookmarkNames {
				e.bookmarkLocs[bm] = docxBookmarkLoc{page: pb.index, top: pb.curY}
				if lbl := strings.TrimSpace(p.ListLabel); lbl != "" {
					e.bookmarkListLabel[bm] = lbl
					e.bookmarkFullLabel[bm] = lbl
				}
			}
		}
		if !e.inConstrained && !e.balancingMode && pb.sec != nil && pb.sec.LineNumbers != nil && !p.SuppressLineNumbers {
			e.lineNumCounter++
			countBy := pb.sec.LineNumbers.CountBy
			if countBy <= 0 {
				countBy = 1
			}
			if e.lineNumCounter > 0 && e.lineNumCounter%countBy == 0 {
				numTxt := strconv.Itoa(e.lineNumCounter)
				lnFam := "Calibri"
				lnSz := 9.0
				lnBold, lnItalic := false, false
				lnClr := gfxgo.Black
				if e.doc != nil {
					for si := range e.doc.Styles {
						st := &e.doc.Styles[si]
						if strings.EqualFold(st.ID, "LineNumber") || strings.EqualFold(st.Name, "line number") {
							if st.Run != nil {
								if st.Run.FontFamily != "" {
									lnFam = st.Run.FontFamily
								}
								if st.Run.FontSize > 0 {
									lnSz = st.Run.FontSize
								}
								lnBold = st.Run.Bold
								lnItalic = st.Run.Italic
								if st.Run.Color != (gfxgo.Color{}) {
									lnClr = st.Run.Color
								}
							}
							break
						}
					}
				}
				dist := pb.sec.LineNumbers.Distance
				if dist <= 0 {
					dist = 24.0
				}
				nw := e.fonts.measureText(lnFam, lnBold, lnItalic, lnSz, numTxt)
				lnAsc, _, _ := e.fonts.lineMetrics(lnFam, lnBold, lnItalic, lnSz)
				nx := math.Max(4.0, contentL-dist-nw)
				if pb.sec.RTL {
					nx = math.Min(pb.width-nw-4.0, contentL+availW+dist)
				}
				baseY := pb.curY + ln.baselineOff
				st := buildSceneText(e.fonts, nx, baseY-lnAsc, lnSz, lnFam, lnBold, lnItalic, lnClr, numTxt)
				st.Baseline = baseY
				pb.bodyElements = append(pb.bodyElements, SceneElement{Kind: SceneElementText, Text: st})
			}
		}
		elems, links := e.emitLineElements(p, ln, contentL, pb.curY, "", 0, 0)
		pb.lineAlignByY[int(math.Round((pb.curY+ln.baselineOff)*2.0))] = strings.ToLower(p.Align)
		pb.bodyElements = append(pb.bodyElements, elems...)
		pb.links = append(pb.links, links...)
		pb.curY += ln.height
		if pb.curY > pb.colMaxBottom {
			pb.colMaxBottom = pb.curY
		}
		if pb.colIdx >= 0 && pb.colIdx < len(pb.colBottoms) && pb.curY > pb.colBottoms[pb.colIdx] {
			pb.colBottoms[pb.colIdx] = pb.curY
		}
		pb.hasContent = true
		linesOnCurPage++
		if ln.clearFloat != "" {
			pb.curY = pb.clearFloatsY(contentL, contentL+availW, pb.curY, ln.clearFloat)
		}
		if ln.pageBreakEnd && li < len(lines) {
			flushParaBox(segPage, segColL, segAvailW, segStartY, pb.curY, isFirstSeg, li == len(lines)-1)
			if e.balancingMode {
				e.balanceOverflow = true
				return
			}
			e.finishColumnRegion(pb)
			prevAvailW := availW
			pb = e.startPage(pb.secIdx, pb.sec)
			contentL, availW = e.currentColSpan(pb)
			segPage = pb
			segColL = contentL
			segAvailW = availW
			segStartY = pb.curY
			isFirstSeg = false
			linesOnCurPage = 0
			if math.Abs(availW-prevAvailW) > 0.5 && li+1 < len(lines) && lines[li+1].startItem < len(allItems) {
				nextStart := lines[li+1].startItem
				remLines, _ := e.breakParagraphItems(dropPara, allItems[nextStart:], contentL, availW, pb.curY, true, nil, true, barTabs)
				if len(remLines) > 0 {
					for k := range remLines {
						remLines[k].startItem += nextStart
					}
					lines = append(lines[:li+1], remLines...)
				}
			}
		} else if ln.colBreakEnd && li < len(lines) {
			flushParaBox(segPage, segColL, segAvailW, segStartY, pb.curY, isFirstSeg, li == len(lines)-1)
			prevAvailW := availW
			pb = e.advanceColumnOrPage()
			if e.balancingMode && e.balanceOverflow {
				return
			}
			contentL, availW = e.currentColSpan(pb)
			segPage = pb
			segColL = contentL
			segAvailW = availW
			segStartY = pb.curY
			isFirstSeg = false
			linesOnCurPage = 0
			if math.Abs(availW-prevAvailW) > 0.5 && li+1 < len(lines) && lines[li+1].startItem < len(allItems) {
				nextStart := lines[li+1].startItem
				remLines, _ := e.breakParagraphItems(dropPara, allItems[nextStart:], contentL, availW, pb.curY, true, nil, true, barTabs)
				if len(remLines) > 0 {
					for k := range remLines {
						remLines[k].startItem += nextStart
					}
					lines = append(lines[:li+1], remLines...)
				}
			}
		}
		li++
	}
	flushParaBox(segPage, segColL, segAvailW, segStartY, pb.curY, isFirstSeg, true)
	pb.prevAfter = p.SpaceAfter
	pb.prevStyleID = p.StyleID
	pb.prevParaBdrKey = bdrKey
	pb.prevParaShdKey = shdKey
	pb.prevParaBotBdrStart = lastBotStart
	pb.prevParaBotBdrEnd = lastBotEnd
	pb.prevParaEndY = pb.curY
	pb.prevParaColIdx = pb.colIdx
	if len(barTabs) > 0 {
		pb.prevBarTabs = barTabs
		pb.prevBarY = pb.curY
	} else {
		pb.prevBarTabs = nil
	}
}

// measureRunToken 按字符间距与横向缩放精准测量单段文本字形与总宽（末尾不附加尾随CharSpacing，与渲染器完全一致）
// 入参: r 文本Run指针, effSize 生效字号, tok 文本片段
// 返回: []positionedGlyph 定位字形切片, float64 文本总宽度
func (e *docxLayoutEngine) measureRunToken(r *WordRun, effSize float64, tok string) ([]positionedGlyph, float64) {
	return e.measureRunTokenRTL(r, effSize, tok, false)
}

// effectiveRunLang 解析Run用于OpenType locl本地化字形替换的语言标签
// 入参: r 文本Run指针, text 待测文本
// 返回: string BCP47或OpenType语言标签
func (e *docxLayoutEngine) effectiveRunLang(r *WordRun, text string) string {
	if r != nil && strings.TrimSpace(r.Lang) != "" {
		return r.Lang
	}
	if e.doc != nil {
		if e.doc.ThemeFontLangEastAsia != "" {
			for _, ch := range text {
				if isCJKRune(ch) {
					return e.doc.ThemeFontLangEastAsia
				}
			}
		}
		if e.doc.ThemeFontLang != "" {
			return e.doc.ThemeFontLang
		}
	}
	return ""
}

// measureRunTokenWidth 按字符间距与横向缩放纯测算单段文本宽度而不分配字形切片
// 入参: r 文本Run指针, effSize 生效字号, tok 文本片段
// 返回: float64 文本总宽度
func (e *docxLayoutEngine) measureRunTokenWidth(r *WordRun, effSize float64, tok string) float64 {
	if tok == "" || effSize <= 0 {
		return 0
	}
	scaleX := r.CharScaleX
	if scaleX <= 0 {
		scaleX = 1.0
	}
	if r.CharSpacing == 0 {
		ot := e.effectiveRunOpenType(r, r.SmallCaps && e.runSupportsNativeSmallCaps(r))
		w := e.fonts.measureTextWidthWithOpenTypeOpts(r.FontFamily, 0, r.Bold, r.Italic, effSize, tok, ot, e.effectiveRunLang(r, tok), true) * scaleX
		if w < 0 {
			return 0
		}
		return w
	}
	_, w := e.measureRunTokenRTL(r, effSize, tok, false)
	return w
}

// effectiveRunOpenType 合成WordRun生效的OpenType特性与字偶距阈值配置
// 入参: r 文本Run指针, useNativeSmcp 是否启用字体原生smcp特性
// 返回: *OpenTypeFeatures 有效OpenType特性配置指针
func (e *docxLayoutEngine) effectiveRunOpenType(r *WordRun, useNativeSmcp bool) *OpenTypeFeatures {
	if r.OpenType == nil && r.Kern <= 0 && !useNativeSmcp {
		return nil
	}
	var ot OpenTypeFeatures
	if r.OpenType != nil {
		ot = *r.OpenType
		ot.ContextualAlts = docxCloneBoolPtr(r.OpenType.ContextualAlts)
	}
	if r.Kern > 0 {
		ot.KernThreshold = r.Kern
	}
	if useNativeSmcp {
		ot.SmallCaps = true
	}
	return &ot
}

// runSupportsNativeSmallCaps 检测当前Run字体是否提供OpenType原生smcp小型大写字形替换
// 入参: r 文本Run指针
// 返回: bool 是否支持原生smcp小型大写
func (e *docxLayoutEngine) runSupportsNativeSmallCaps(r *WordRun) bool {
	key := docxSmallCapsKey{family: r.FontFamily, bold: r.Bold, italic: r.Italic}
	if supported, ok := e.smallCapsCache[key]; ok {
		return supported
	}
	face, gid := e.fonts.resolveGlyph(r.FontFamily, r.Bold, r.Italic, 'a')
	supported := false
	if face != nil && gid != 0 {
		out := face.ApplyGSUBFeatures("latn", []uint16{gid}, "smcp")
		supported = len(out) == 1 && out[0] != 0 && out[0] != gid
	}
	if e.smallCapsCache == nil {
		e.smallCapsCache = make(map[docxSmallCapsKey]bool)
	}
	e.smallCapsCache[key] = supported
	return supported
}

// applyFitTextGroup 对同一w:fitText组的相邻内联原子施加均匀分散或横向压缩以精确匹配目标宽度
// 入参: group 组内内联原子切片, targetW 目标宽度, groupID 组编号
func (e *docxLayoutEngine) applyFitTextGroup(group []docxInlineItem, targetW float64, groupID int) {
	if len(group) == 0 || targetW <= 0 {
		return
	}
	natW := 0.0
	totalChars := 0
	lastCharItem := -1
	for i := range group {
		group[i].fitGroup = groupID
		if i > 0 {
			group[i].noBreakBefore = true
		}
		if group[i].kind != docxInlineText {
			continue
		}
		natW += group[i].width
		cnt := 0
		for _, g := range group[i].glyphs {
			if g.Advance == 0 && docxIsCombiningMarkRune(g.Rune) {
				continue
			}
			cnt++
		}
		if cnt == 0 && group[i].text != "" {
			cnt = len([]rune(group[i].text))
		}
		if cnt > 0 {
			totalChars += cnt
			lastCharItem = i
		}
	}
	if natW <= 0 || totalChars == 0 {
		return
	}
	if natW > targetW+0.25 {
		ratio := targetW / natW
		for i := range group {
			if group[i].kind != docxInlineText {
				continue
			}
			cp := *group[i].run
			oldScale := cp.CharScaleX
			if oldScale <= 0 {
				oldScale = 1.0
			}
			cp.CharScaleX = oldScale * ratio
			cp.CharSpacing *= ratio
			group[i].run = &cp
			group[i].width *= ratio
		}
		return
	}
	if natW < targetW-0.25 {
		if totalChars == 1 {
			it := &group[lastCharItem]
			scaleX := it.run.CharScaleX
			if scaleX <= 0 {
				scaleX = 1.0
			}
			pad := (targetW - natW) * 0.5 / scaleX
			gl := append([]positionedGlyph(nil), it.glyphs...)
			for gi := range gl {
				gl[gi].X += pad
			}
			it.glyphs = gl
			it.width = targetW
			return
		}
		extra := (targetW - natW) / float64(totalChars-1)
		for i := range group {
			if group[i].kind != docxInlineText {
				continue
			}
			it := &group[i]
			scaleX := it.run.CharScaleX
			if scaleX <= 0 {
				scaleX = 1.0
			}
			gl := append([]positionedGlyph(nil), it.glyphs...)
			baseIdx := -1
			for gi := range gl {
				isMark := gl[gi].Advance == 0 && docxIsCombiningMarkRune(gl[gi].Rune)
				if !isMark {
					baseIdx++
				}
				if baseIdx > 0 {
					gl[gi].X += float64(baseIdx) * extra / scaleX
				}
			}
			it.glyphs = gl
			if baseIdx > 0 {
				it.width += float64(baseIdx) * extra
			}
			if i < lastCharItem && (baseIdx >= 0 || it.text != "") {
				it.width += extra
			}
		}
	}
}

// measureRunTokenRTL 按指定RTL方向、OpenType特性、字偶距阈值、字符间距与横向缩放测量单段文本字形与总宽
// 入参: r 文本Run指针, effSize 生效字号, tok 文本片段, rtl 是否按OpenType RTL塑形
// 返回: []positionedGlyph 定位字形切片, float64 文本总宽度
func (e *docxLayoutEngine) measureRunTokenRTL(r *WordRun, effSize float64, tok string, rtl bool) ([]positionedGlyph, float64) {
	ot := e.effectiveRunOpenType(r, r.SmallCaps && e.runSupportsNativeSmallCaps(r))
	gl, w := e.fonts.measureRunesWithOpenTypeOpts(r.FontFamily, 0, r.Bold, r.Italic, effSize, tok, rtl, ot, e.effectiveRunLang(r, tok), true)
	scaleX := r.CharScaleX
	if scaleX <= 0 {
		scaleX = 1.0
	}
	w *= scaleX
	if r.CharSpacing != 0 && len(gl) > 1 {
		baseCnt := 0
		for _, g := range gl {
			if g.Advance == 0 && docxIsCombiningMarkRune(g.Rune) {
				continue
			}
			baseCnt++
		}
		if baseCnt > 1 {
			w += float64(baseCnt-1) * r.CharSpacing
		}
	}
	return gl, math.Max(0, w)
}

// tokenizeParagraph 将段落拆分为支持UAX#14断词、自定义避头尾、原生SmallCaps、整Run批量塑形、字符网格吸附、FitText合组与修订模式的最小原子列表
// 入参: p 段落指针
// 返回: []docxInlineItem 内联原子切片
func (e *docxLayoutEngine) tokenizeParagraph(p *WordParagraph) []docxInlineItem {
	estCap := len(p.Runs)
	for ri := range p.Runs {
		estCap += len(p.Runs[ri].Text) / 3
	}
	if estCap < 8 {
		estCap = 8
	}
	items := make([]docxInlineItem, 0, estCap)
	tokBuf := e.tokScratch[:0]
	defer func() {
		clear(tokBuf[:cap(tokBuf)])
		e.tokScratch = tokBuf[:0]
	}()
	kinsokuOn := p.Kinsoku == nil || *p.Kinsoku
	revMode := ""
	customNoStart := ""
	customNoEnd := ""
	if e.doc != nil {
		revMode = e.doc.RevisionMode
		customNoStart = e.doc.NoLineBreaksBefore
		customNoEnd = e.doc.NoLineBreaksAfter
	}
	isNoStart := func(r rune) bool {
		if !kinsokuOn {
			return false
		}
		if customNoStart != "" {
			return strings.ContainsRune(customNoStart, r)
		}
		return isKinsokuLineStartForbidden(r)
	}
	isNoEnd := func(r rune) bool {
		if !kinsokuOn {
			return false
		}
		if customNoEnd != "" {
			return strings.ContainsRune(customNoEnd, r)
		}
		return isKinsokuLineEndForbidden(r)
	}
	gridPitch := e.charGridPitch(p)
	appendTextRun := func(r *WordRun, text string, runIdx int) {
		if text == "" || !docxRunVisible(*r, revMode) {
			return
		}
		if strings.EqualFold(revMode, "all") && r.Revision != nil {
			cp := *r
			ac := docxReviewAuthorColor(r.Revision.Author)
			cp.Color = ac
			switch strings.ToLower(strings.TrimSpace(r.Revision.Type)) {
			case "ins":
				cp.Underline = true
				cp.UnderlineColor = &ac
			case "del":
				cp.Strikeout = true
			case "movefrom":
				cp.DoubleStrike = true
			case "moveto":
				cp.Underline = true
				cp.UnderlineStyle = "double"
				cp.UnderlineColor = &ac
			}
			r = &cp
		}
		if e.doc != nil && e.doc.ShowComments && len(r.CommentIDs) > 0 && r.Highlight == nil {
			cp := *r
			hl := gfxgo.Color{R: 1.0, G: 0.95, B: 0.72, A: 0.75}
			cp.Highlight = &hl
			r = &cp
		}
		if r.FormField != nil && strings.EqualFold(r.FormField.Type, "text") && r.Shading == nil && r.Highlight == nil {
			cp := *r
			sh := rgb8Color(0xE8, 0xEC, 0xF2)
			cp.Shading = &sh
			r = &cp
		}
		if r.FieldInstr != "" && strings.EqualFold(docxParseFieldInstruction(r.FieldInstr).cmd, "EQ") {
			origSz := r.FontSize
			if origSz <= 0 {
				origSz = docxDefaultFontSize
			}
			eqW, eqAsc, eqDesc := docxMeasureEQField(r.FieldInstr, e.fonts, r.FontFamily, origSz, r.Bold, r.Italic)
			if eqW > 0 {
				items = append(items, docxInlineItem{
					kind: docxInlineEQ, text: text, run: r, runIdx: runIdx, fontSize: origSz,
					ascent: eqAsc, descent: eqDesc, width: eqW, height: eqAsc + eqDesc,
					yShift: -r.Position, isCJK: true,
				})
				return
			}
		}
		if r.Caps {
			text = strings.ToUpper(text)
		}
		origSize := r.FontSize
		if origSize <= 0 {
			origSize = docxDefaultFontSize
		}
		effSize := origSize
		yShift := -r.Position
		if r.Superscript {
			effSize = origSize * 0.65
			yShift -= origSize * 0.35
		} else if r.Subscript {
			effSize = origSize * 0.65
			yShift += origSize * 0.15
		}
		runSnap := gridPitch > 0 && (r.SnapToGrid == nil || *r.SnapToGrid)
		asc, desc, lg := e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, effSize)
		if r.FieldInstr != "" && docxIsDynamicFieldToken(text) {
			est := e.estimateDynamicFieldText(text, r.FieldInstr)
			gl, w := e.measureRunToken(r, effSize, est)
			items = append(items, docxInlineItem{
				kind: docxInlineText, text: text, run: r, runIdx: runIdx, fontSize: effSize,
				ascent: asc, descent: desc, lineGap: lg, width: w, height: asc + desc,
				yShift: yShift, isRTL: r.RTL, glyphs: gl,
			})
			return
		}
		if r.EastAsianCombine {
			rs := []rune(text)
			subSz := math.Max(effSize*0.52, 4.0)
			half := (len(rs) + 1) / 2
			topW := e.fonts.measureText(r.FontFamily, r.Bold, r.Italic, subSz, string(rs[:half]))
			botW := e.fonts.measureText(r.FontFamily, r.Bold, r.Italic, subSz, string(rs[half:]))
			combW := math.Max(topW, botW)
			if r.EastAsianCombineBrackets != "" && r.EastAsianCombineBrackets != "none" {
				combW += effSize * 0.8
			}
			items = append(items, docxInlineItem{
				kind: docxInlineText, text: text, run: r, runIdx: runIdx, fontSize: effSize,
				ascent: asc, descent: desc, lineGap: lg, width: combW, height: asc + desc,
				yShift: yShift, isCJK: true,
			})
			return
		}
		nativeSmcp := r.SmallCaps && e.runSupportsNativeSmallCaps(r)
		emitWordTokenWithGlyphs := func(tok string, isRTL bool, gl []positionedGlyph, w float64, hasPre bool) {
			if tok == "" {
				return
			}
			if r.SmallCaps && !nativeSmcp {
				rs := []rune(tok)
				firstSeg := true
				for i := 0; i < len(rs); {
					isLow := unicode.IsLower(rs[i])
					j := i + 1
					for j < len(rs) && unicode.IsLower(rs[j]) == isLow {
						j++
					}
					segTxt := string(rs[i:j])
					segRun := r
					segSize, segAsc, segDesc, segLg := effSize, asc, desc, lg
					if isLow {
						cp := *r
						cp.SmallCaps = false
						segRun = &cp
						segSize = effSize * 0.80
						segAsc, segDesc, segLg = e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, segSize)
						segTxt = strings.ToUpper(segTxt)
					}
					sgl, sw := e.measureRunToken(segRun, segSize, segTxt)
					items = append(items, docxInlineItem{
						kind: docxInlineText, text: segTxt, run: segRun, runIdx: runIdx, fontSize: segSize,
						ascent: segAsc, descent: segDesc, lineGap: segLg, width: sw, height: segAsc + segDesc,
						yShift: yShift, isRTL: isRTL, noBreakBefore: !firstSeg, glyphs: sgl,
					})
					firstSeg = false
					i = j
				}
				return
			}
			cleanTok := tok
			if strings.ContainsRune(tok, '\u2011') {
				cleanTok = strings.ReplaceAll(tok, "\u2011", "-")
				hasPre = false
			}
			if !hasPre {
				gl, w = e.measureRunToken(r, effSize, cleanTok)
			}
			strictSnap := runSnap && e.curPage != nil && e.curPage.sec != nil && e.curPage.sec.DocGrid != nil && strings.EqualFold(e.curPage.sec.DocGrid.Type, "snapToChars")
			if strictSnap && w > 0 {
				slots := math.Max(1.0, math.Ceil((w-0.25)/gridPitch))
				w = slots * gridPitch
			}
			fR, lR := docxFirstLastRune(cleanTok)
			items = append(items, docxInlineItem{
				kind: docxInlineText, text: cleanTok, run: r, runIdx: runIdx, fontSize: effSize,
				ascent: asc, descent: desc, lineGap: lg, width: w, height: asc + desc,
				yShift: yShift, isRTL: isRTL, noStart: isNoStart(fR), noEnd: isNoEnd(lR), glyphs: gl,
			})
		}
		tokens := appendLineBreakTokens(tokBuf[:0], text)
		tokBuf = tokens[:0]
		var batchGlyphs []positionedGlyph
		batchOK := false
		scaleX := r.CharScaleX
		if scaleX <= 0 {
			scaleX = 1.0
		}
		_, _, effItalic := resolveEffectiveStyle(r.FontFamily, 0, r.Bold, r.Italic)
		if len(tokens) > 1 && !r.RTL && !(r.SmallCaps && !nativeSmcp) && !containsRTLRune(text) && !strings.ContainsAny(text, "\r\n\t\u00AD\u2011") {
			ot := e.effectiveRunOpenType(r, nativeSmcp)
			if ot == nil || (ot.KernThreshold <= 0 && !hasExtraOpenTypeGSUBFeatures(ot)) {
				batchGlyphs, _ = e.fonts.measureRunesWithOpenTypeOpts(r.FontFamily, 0, r.Bold, r.Italic, effSize, text, false, ot, e.effectiveRunLang(r, text), true)
				batchOK = len(batchGlyphs) > 0
			}
		}
		gPos := 0
		sliceBatchToken := func(tok string) ([]positionedGlyph, float64, bool) {
			if !batchOK {
				return nil, 0, false
			}
			need := len(tok)
			gStart := gPos
			acc := 0
			for gPos < len(batchGlyphs) && acc < need {
				acc += len(batchGlyphs[gPos].Cluster)
				gPos++
			}
			for gPos < len(batchGlyphs) && len(batchGlyphs[gPos].Cluster) == 0 {
				gPos++
			}
			if acc != need || gPos <= gStart {
				batchOK = false
				return nil, 0, false
			}
			subGl := batchGlyphs[gStart:gPos:gPos]
			if baseX := subGl[0].X; baseX != 0 {
				for gi := range subGl {
					subGl[gi].X -= baseX
				}
			}
			w := 0.0
			for _, g := range subGl {
				w += g.Advance
			}
			if effItalic {
				overhang := effSize * fontSyntheticItalicOverhangRatio
				for gi := len(subGl) - 1; gi >= 0; gi-- {
					g := subGl[gi]
					if g.Rune == 0 || g.Rune == ' ' || g.Rune == '\t' || g.Rune == '\r' || g.Rune == '\n' {
						continue
					}
					isMk := (g.Face != nil && g.GID != 0 && g.Face.IsMarkGlyph(g.GID)) || isCombiningMarkRune(g.Rune)
					if isMk {
						continue
					}
					if g.Face == nil || !g.Face.Info.Italic {
						if rightEdge := g.X + g.XOffset + g.Advance + overhang; rightEdge > w {
							w = rightEdge
						}
					}
					break
				}
			}
			w *= scaleX
			if r.CharSpacing != 0 && len(subGl) > 1 {
				baseCnt := 0
				for _, g := range subGl {
					if g.Advance == 0 && docxIsCombiningMarkRune(g.Rune) {
						continue
					}
					baseCnt++
				}
				if baseCnt > 1 {
					w += float64(baseCnt-1) * r.CharSpacing
				}
			}
			return subGl, math.Max(0, w), true
		}
		for _, tok := range tokens {
			if tok == "" || tok == "\r" {
				continue
			}
			if tok == "\r\n" || tok == "\n" {
				items = append(items, docxInlineItem{kind: docxInlineBreak, run: r, runIdx: runIdx, fontSize: effSize, ascent: asc, descent: desc, lineGap: lg})
				continue
			}
			if tok == "\t" {
				items = append(items, docxInlineItem{kind: docxInlineTab, run: r, runIdx: runIdx, fontSize: effSize, ascent: asc, descent: desc, lineGap: lg})
				continue
			}
			if tok == "\u00AD" {
				items = append(items, docxInlineItem{kind: docxInlineText, text: "", run: r, runIdx: runIdx, fontSize: effSize, ascent: asc, descent: desc, lineGap: lg, softHyphen: true})
				continue
			}
			if tok == " " {
				gl, w, ok := sliceBatchToken(tok)
				if !ok {
					gl, w = e.measureRunToken(r, effSize, " ")
				}
				items = append(items, docxInlineItem{
					kind: docxInlineText, text: " ", run: r, runIdx: runIdx, fontSize: effSize,
					ascent: asc, descent: desc, lineGap: lg, width: w, height: asc + desc,
					yShift: yShift, isSpace: true, isRTL: r.RTL, glyphs: gl,
				})
				continue
			}
			if strings.ContainsRune(tok, '\u00AD') {
				subParts := strings.Split(tok, "\u00AD")
				for si, sp := range subParts {
					if sp != "" {
						emitWordTokenWithGlyphs(sp, r.RTL || containsRTLRune(sp), nil, 0, false)
					}
					if si < len(subParts)-1 {
						items = append(items, docxInlineItem{kind: docxInlineText, text: "", run: r, runIdx: runIdx, fontSize: effSize, ascent: asc, descent: desc, lineGap: lg, softHyphen: true})
					}
				}
				continue
			}
			firstR, firstSz := utf8.DecodeRuneInString(tok)
			if firstSz == len(tok) && !isBreakableWordRune(firstR) {
				gl, w, ok := sliceBatchToken(tok)
				if !ok {
					gl, w = e.measureRunToken(r, effSize, tok)
				}
				cjk := isCJKRune(firstR)
				if cjk && runSnap && w > 0 {
					slots := math.Max(1.0, math.Ceil((w-0.25)/gridPitch))
					slotW := slots * gridPitch
					if slotW > w {
						pad := (slotW - w) * 0.5 / scaleX
						glCopy := append([]positionedGlyph(nil), gl...)
						for gi := range glCopy {
							glCopy[gi].X += pad
						}
						gl = glCopy
						w = slotW
					}
				}
				items = append(items, docxInlineItem{
					kind: docxInlineText, text: tok, run: r, runIdx: runIdx, fontSize: effSize,
					ascent: asc, descent: desc, lineGap: lg, width: w, height: asc + desc,
					yShift: yShift, isCJK: cjk, isRTL: r.RTL || containsRTLRune(tok),
					noStart: isNoStart(firstR), noEnd: isNoEnd(firstR), glyphs: gl,
				})
				continue
			}
			gl, w, ok := sliceBatchToken(tok)
			emitWordTokenWithGlyphs(tok, r.RTL || containsRTLRune(tok), gl, w, ok)
		}
	}
	if p.ListBulletImage != nil && len(p.ListBulletImage.Data) > 0 {
		im := p.ListBulletImage
		w, h := im.Width, im.Height
		if w <= 0 {
			w = 9.0
		}
		if h <= 0 {
			h = 9.0
		}
		imgRun := &WordRun{Image: im}
		items = append(items, docxInlineItem{kind: docxInlineImage, run: imgRun, runIdx: -1, width: w, height: h, ascent: h})
		if p.ListSuffix == "tab" {
			items = append(items, docxInlineItem{kind: docxInlineTab, run: &docxEmptyRun, runIdx: -1, fontSize: docxDefaultFontSize, ascent: h})
		}
	} else if p.ListLabel != "" {
		lblRun := WordRun{FontFamily: "Calibri", FontSize: docxDefaultFontSize, Color: gfxgo.Black}
		if p.ListLabelRun != nil {
			lblRun = *p.ListLabelRun
			lblRun.Text = ""
			lblRun.LinkURI = ""
		} else if len(p.Runs) > 0 {
			lblRun = p.Runs[0]
			lblRun.Text = ""
			lblRun.LinkURI = ""
			lblRun.Underline = false
			lblRun.Strikeout = false
			lblRun.Image = nil
			lblRun.Shape = nil
		}
		lblPtr := &lblRun
		appendTextRun(lblPtr, p.ListLabel, -1)
		if p.ListSuffix == "tab" {
			sz := lblPtr.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			asc, desc, lg := e.fonts.lineMetrics(lblPtr.FontFamily, lblPtr.Bold, lblPtr.Italic, sz)
			items = append(items, docxInlineItem{kind: docxInlineTab, run: lblPtr, runIdx: -1, fontSize: sz, ascent: asc, descent: desc, lineGap: lg})
		}
	}
	needFlatten := false
	hasEALayout := false
	for ri := range p.Runs {
		r := &p.Runs[ri]
		if r.SDT != nil {
			needFlatten = true
			break
		}
		if r.EastAsianLayoutID != 0 && (r.EastAsianCombine || r.EastAsianVert) && r.Text != "" {
			hasEALayout = true
		}
	}
	var flatRuns []*WordRun
	var flatRunIndices []int
	if needFlatten || (hasEALayout && len(p.Runs) > 1) {
		flatRuns = make([]*WordRun, 0, len(p.Runs))
		flatRunIndices = make([]int, 0, len(p.Runs))
		var expandRuns func(runs []WordRun, origIdx int)
		expandRuns = func(runs []WordRun, origIdx int) {
			for ri := range runs {
				r := &runs[ri]
				useIdx := ri
				if origIdx >= 0 {
					useIdx = origIdx
				}
				if !docxRunVisible(*r, revMode) {
					continue
				}
				if r.SDT != nil {
					expandRuns(r.SDT.Runs, useIdx)
					continue
				}
				flatRuns = append(flatRuns, r)
				flatRunIndices = append(flatRunIndices, useIdx)
			}
		}
		expandRuns(p.Runs, -1)
		if len(flatRuns) > 1 {
			mergedRuns := make([]*WordRun, 0, len(flatRuns))
			mergedIdx := make([]int, 0, len(flatRunIndices))
			for fi := 0; fi < len(flatRuns); {
				cur := flatRuns[fi]
				if cur.EastAsianLayoutID != 0 && (cur.EastAsianCombine || cur.EastAsianVert) && cur.Text != "" {
					j := fi + 1
					var sb strings.Builder
					sb.WriteString(cur.Text)
					for j < len(flatRuns) && flatRuns[j].EastAsianLayoutID == cur.EastAsianLayoutID && flatRuns[j].EastAsianCombine == cur.EastAsianCombine && flatRuns[j].EastAsianVert == cur.EastAsianVert && flatRuns[j].Text != "" {
						sb.WriteString(flatRuns[j].Text)
						j++
					}
					if j > fi+1 {
						cp := *cur
						cp.Text = sb.String()
						mergedRuns = append(mergedRuns, &cp)
						mergedIdx = append(mergedIdx, flatRunIndices[fi])
						fi = j
						continue
					}
				}
				mergedRuns = append(mergedRuns, cur)
				mergedIdx = append(mergedIdx, flatRunIndices[fi])
				fi++
			}
			flatRuns = mergedRuns
			flatRunIndices = mergedIdx
		}
	}
	localFnOffset := 0
	localEnOffset := 0
	var localEnSeen map[int]int
	var curSec *WordSection
	if e.curPage != nil {
		curSec = e.curPage.sec
	}
	isFitTextRun := func(r *WordRun) bool {
		return r.FitText > 0 && r.Text != "" && r.FootnoteID == 0 && r.EndnoteID == 0 && !r.Tab && r.PTab == nil && r.Math == nil && r.Ruby == nil && r.Image == nil && r.Shape == nil && r.Chart == nil && r.SmartArt == nil && r.VML == nil && !r.Break && !r.PageBreak && !r.ColumnBreak
	}
	fitGroupSeq := 0
	runCount := len(p.Runs)
	useFlat := flatRuns != nil
	if useFlat {
		runCount = len(flatRuns)
	}
	runAt := func(idx int) (*WordRun, int) {
		if useFlat {
			return flatRuns[idx], flatRunIndices[idx]
		}
		return &p.Runs[idx], idx
	}
	for fi := 0; fi < runCount; {
		r, ri := runAt(fi)
		if !useFlat && !docxRunVisible(*r, revMode) {
			fi++
			continue
		}
		if isFitTextRun(r) {
			endFi := fi + 1
			if r.FitTextID != 0 {
				for endFi < runCount {
					nr, _ := runAt(endFi)
					if !useFlat && !docxRunVisible(*nr, revMode) {
						endFi++
						continue
					}
					if !isFitTextRun(nr) || nr.FitTextID != r.FitTextID {
						break
					}
					endFi++
				}
			}
			fitGroupSeq++
			gStart := len(items)
			for k := fi; k < endFi; k++ {
				kr, kri := runAt(k)
				if !useFlat && !docxRunVisible(*kr, revMode) {
					continue
				}
				appendTextRun(kr, kr.Text, kri)
			}
			e.applyFitTextGroup(items[gStart:], r.FitText, fitGroupSeq)
			fi = endFi
			continue
		}
		noteLabelEmitted := false
		if r.FootnoteID > 0 {
			fnRun := *r
			fnRun.Superscript = true
			localFnOffset++
			num := e.footnoteSeq + localFnOffset
			lbl := e.formatNoteNumber(curSec, num, true)
			if r.NoteCustomMark != "" {
				lbl = r.NoteCustomMark
			}
			appendTextRun(&fnRun, lbl, ri)
			noteLabelEmitted = true
		}
		if r.EndnoteID > 0 {
			enRun := *r
			enRun.Superscript = true
			seq, ok := e.usedEndnoteSet[r.EndnoteID]
			if !ok {
				if ls, lok := localEnSeen[r.EndnoteID]; lok {
					seq = ls
				} else {
					localEnOffset++
					seq = e.endnoteSeq + localEnOffset
					if localEnSeen == nil {
						localEnSeen = make(map[int]int, 4)
					}
					localEnSeen[r.EndnoteID] = seq
				}
			}
			lbl := e.formatNoteNumber(curSec, seq, false)
			if r.NoteCustomMark != "" {
				lbl = r.NoteCustomMark
			}
			appendTextRun(&enRun, lbl, ri)
			noteLabelEmitted = true
		}
		if r.Tab {
			sz := r.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			asc, desc, lg := e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, sz)
			items = append(items, docxInlineItem{kind: docxInlineTab, run: r, runIdx: ri, fontSize: sz, ascent: asc, descent: desc, lineGap: lg})
		}
		if r.PTab != nil {
			sz := r.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			asc, desc, lg := e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, sz)
			items = append(items, docxInlineItem{kind: docxInlinePTab, run: r, runIdx: ri, fontSize: sz, ascent: asc, descent: desc, lineGap: lg, tabAlign: r.PTab.Align, tabLeader: r.PTab.Leader})
		}
		if r.AdvanceX != 0 || r.AdvanceY != 0 || strings.HasPrefix(strings.ToUpper(strings.TrimSpace(r.FieldInstr)), "ADVANCE") {
			advX, advY := r.AdvanceX, r.AdvanceY
			if advX == 0 && advY == 0 && r.FieldInstr != "" {
				advX, advY = docxParseAdvanceField(r.FieldInstr)
			}
			if advX > 0 {
				sz := r.FontSize
				if sz <= 0 {
					sz = docxDefaultFontSize
				}
				asc, desc, lg := e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, sz)
				items = append(items, docxInlineItem{kind: docxInlineText, text: "", run: r, runIdx: ri, fontSize: sz, ascent: asc, descent: desc, lineGap: lg, width: advX, height: asc + desc, yShift: advY})
			}
		}
		if r.Text != "" && !noteLabelEmitted {
			appendTextRun(r, r.Text, ri)
		}
		if r.Math != nil {
			docxEnsureMathNode(r.Math)
		}
		if r.Math != nil && r.Math.node != nil {
			sz := r.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			mw, mAsc, mDesc := measureOMMLWithProps(r.Math.node, e.fonts, sz, docxEffectiveColor(r.Color), e.doc.MathProperties)
			items = append(items, docxInlineItem{kind: docxInlineMath, run: r, runIdx: ri, fontSize: sz, width: mw, height: mAsc + mDesc, ascent: mAsc, descent: mDesc})
		}
		if r.Ruby != nil {
			sz := r.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			if r.Ruby.BaseSize > 0 {
				sz = r.Ruby.BaseSize
			}
			rtSz := r.Ruby.FontSize
			if rtSz <= 0 {
				rtSz = math.Max(sz*0.5, 5.0)
			}
			baseW, rtW := 0.0, 0.0
			for _, br := range r.Ruby.Base {
				bs := br.FontSize
				if bs <= 0 {
					bs = sz
				}
				baseW += e.fonts.measureText(br.FontFamily, br.Bold, br.Italic, bs, br.Text)
			}
			for _, rr := range r.Ruby.RT {
				rs := rr.FontSize
				if rs <= 0 {
					rs = rtSz
				}
				rtW += e.fonts.measureText(rr.FontFamily, rr.Bold, rr.Italic, rs, rr.Text)
			}
			bAsc, bDesc, bLg := e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, sz)
			rAsc, rDesc, _ := e.fonts.lineMetrics(r.FontFamily, false, false, rtSz)
			raise := r.Ruby.Raise
			if raise <= 0 {
				raise = bAsc + 1.0
			}
			totAsc := math.Max(bAsc, raise+rAsc)
			items = append(items, docxInlineItem{
				kind: docxInlineRuby, run: r, runIdx: ri, fontSize: sz,
				width: math.Max(baseW, rtW), height: totAsc + bDesc + rDesc*0.2,
				ascent: totAsc, descent: bDesc, lineGap: bLg,
			})
		}
		if r.Image != nil && r.Image.Inline && (r.Image.Anchor == nil || !r.Image.Anchor.Hidden) {
			w, h := r.Image.Width, r.Image.Height
			if w <= 0 {
				w = 72
			}
			if h <= 0 {
				h = 72
			}
			items = append(items, docxInlineItem{kind: docxInlineImage, run: r, runIdx: ri, width: w, height: h, ascent: h})
		}
		if r.Shape != nil && r.Shape.Inline && (r.Shape.Anchor == nil || !r.Shape.Anchor.Hidden) {
			w, h := r.Shape.Width, r.Shape.Height
			if w <= 0 {
				w = 72
			}
			if h <= 0 {
				h = 36
			}
			items = append(items, docxInlineItem{kind: docxInlineShape, run: r, runIdx: ri, width: w, height: h, ascent: h})
		}
		if r.Chart != nil && r.Chart.Inline && (r.Chart.Anchor == nil || !r.Chart.Anchor.Hidden) {
			w, h := r.Chart.Width, r.Chart.Height
			if w <= 0 {
				w = 240
			}
			if h <= 0 {
				h = 150
			}
			items = append(items, docxInlineItem{kind: docxInlineChart, run: r, runIdx: ri, width: w, height: h, ascent: h})
		}
		if r.SmartArt != nil && r.SmartArt.Inline && (r.SmartArt.Anchor == nil || !r.SmartArt.Anchor.Hidden) {
			w, h := r.SmartArt.Width, r.SmartArt.Height
			if w <= 0 {
				w = 240
			}
			if h <= 0 {
				h = 120
			}
			items = append(items, docxInlineItem{kind: docxInlineSmartArt, run: r, runIdx: ri, width: w, height: h, ascent: h})
		}
		if r.VML != nil && r.VML.Inline {
			w, h := r.VML.Width, r.VML.Height
			if w <= 0 {
				w = 72
			}
			if h <= 0 {
				h = 48
			}
			items = append(items, docxInlineItem{kind: docxInlineVML, run: r, runIdx: ri, width: w, height: h, ascent: h})
		}
		if r.Break {
			sz := r.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			asc, desc, lg := e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, sz)
			items = append(items, docxInlineItem{kind: docxInlineBreak, run: r, runIdx: ri, fontSize: sz, ascent: asc, descent: desc, lineGap: lg})
		}
		if r.PageBreak {
			sz := r.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			asc, desc, lg := e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, sz)
			items = append(items, docxInlineItem{kind: docxInlinePageBreak, run: r, runIdx: ri, fontSize: sz, ascent: asc, descent: desc, lineGap: lg})
		}
		if r.ColumnBreak {
			sz := r.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			asc, desc, lg := e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, sz)
			items = append(items, docxInlineItem{kind: docxInlineColBreak, run: r, runIdx: ri, fontSize: sz, ascent: asc, descent: desc, lineGap: lg})
		}
		fi++
	}
	return items
}

// splitOverwideWord 将超过整行可用宽度的超长西文单词按字符安全切分
// 入参: item 超宽内联原子, maxW 最大可用行宽
// 返回: docxInlineItem 切分前半部分原子, docxInlineItem 剩余后半部分原子, bool 是否成功切分
func (e *docxLayoutEngine) splitOverwideWord(item docxInlineItem, maxW float64) (docxInlineItem, docxInlineItem, bool) {
	runes := []rune(item.text)
	if len(runes) <= 1 {
		return item, docxInlineItem{}, false
	}
	scaleX := item.run.CharScaleX
	if scaleX <= 0 {
		scaleX = 1.0
	}
	acc := 0.0
	splitAt := 0
	for i := range runes {
		adv := 0.0
		if i < len(item.glyphs) {
			adv = item.glyphs[i].Advance * scaleX
		} else {
			adv = e.fonts.measureText(item.run.FontFamily, item.run.Bold, item.run.Italic, item.fontSize, string(runes[i])) * scaleX
		}
		sp := 0.0
		if splitAt > 0 {
			sp = item.run.CharSpacing
		}
		if splitAt > 0 && acc+sp+adv > maxW {
			break
		}
		acc += sp + adv
		splitAt = i + 1
	}
	if splitAt <= 0 || splitAt >= len(runes) {
		return item, docxInlineItem{}, false
	}
	headTxt := string(runes[:splitAt])
	tailTxt := string(runes[splitAt:])
	gl1, w1 := e.measureRunToken(item.run, item.fontSize, headTxt)
	gl2, w2 := e.measureRunToken(item.run, item.fontSize, tailTxt)
	head := item
	head.text = headTxt
	head.width = w1
	head.glyphs = gl1
	tail := item
	tail.text = tailTxt
	tail.width = w2
	tail.glyphs = gl2
	return head, tail, true
}

// findNextTabStop 按段落自定义制表位、悬挂缩进隐式制表位与默认制表位间隔解析下一制表目标
// 入参: p 段落指针, absX 当前行内绝对横坐标, isFirstLine 是否为段落首行
// 返回: float64 下一制表位坐标, string 对齐方式, string 前导符样式
func (e *docxLayoutEngine) findNextTabStop(p *WordParagraph, absX float64, isFirstLine bool) (float64, string, string) {
	isEven := e.curPage != nil && (e.curPage.index+1)%2 == 0
	indL, _, firstLine := e.effectiveParagraphIndents(p, isEven)
	if isFirstLine && firstLine < 0 && absX < indL-0.5 {
		hasEarlier := false
		for _, ts := range p.TabStops {
			if ts.Align != "bar" && ts.Align != "clear" && ts.Pos > absX+0.5 && ts.Pos < indL-0.5 {
				hasEarlier = true
				break
			}
		}
		if !hasEarlier {
			return indL, "left", ""
		}
	}
	for _, ts := range p.TabStops {
		if ts.Align == "bar" || ts.Align == "clear" {
			continue
		}
		if ts.Pos > absX+0.5 {
			return ts.Pos, ts.Align, ts.Leader
		}
	}
	step := e.tabStop
	if step <= 0 {
		step = docxDefaultTabStop
	}
	nextPos := (math.Floor((absX+0.01)/step) + 1.0) * step
	return nextPos, "left", ""
}

// breakParagraph 对段落执行中英文混排折行并返回行盒切片与总高度
// 入参: p 段落指针, baseL 排版左边界, availW 可用排版宽度, startY 起始纵坐标, useFloats 是否参与页面浮动绕排
// 返回: []docxLineBox 折行结果切片, float64 段落总高度
func (e *docxLayoutEngine) breakParagraph(p *WordParagraph, baseL, availW, startY float64, useFloats bool) ([]docxLineBox, float64) {
	items := e.tokenizeParagraph(p)
	if len(items) == 0 {
		return nil, 0
	}
	var barTabs []float64
	for _, ts := range p.TabStops {
		if ts.Align == "bar" {
			barTabs = append(barTabs, ts.Pos)
		}
	}
	return e.breakParagraphItems(p, items, baseL, availW, startY, useFloats, nil, false, barTabs)
}

// breakParagraphItems 对给定原子切片执行多段同行绕排(bothSides/through)、CJK字距压缩、行尾标点悬挂与精确制表位折行
// 入参: p 段落指针, origItems 原始内联原子切片, baseL 排版左边界, availW 可用排版宽度, startY 起始纵坐标, useFloats 是否启用页面浮动绕排, localExcludes 容器局部排除区切片, isContinuation 是否为跨栏续排段, barTabs 竖线制表位坐标切片
// 返回: []docxLineBox 折行结果切片, float64 段落总高度
func (e *docxLayoutEngine) breakParagraphItems(p *WordParagraph, origItems []docxInlineItem, baseL, availW, startY float64, useFloats bool, localExcludes []docxFloatExclude, isContinuation bool, barTabs []float64) ([]docxLineBox, float64) {
	if len(origItems) == 0 {
		return nil, 0
	}
	items := origItems
	itemsCloned := false
	setItem := func(idx int, v docxInlineItem) {
		if !itemsCloned {
			items = append([]docxInlineItem(nil), origItems...)
			itemsCloned = true
		}
		items[idx] = v
	}
	autoDE := p.AutoSpaceDE == nil || *p.AutoSpaceDE
	autoDN := p.AutoSpaceDN == nil || *p.AutoSpaceDN
	hangPunct := p.HangingPunct == nil || *p.HangingPunct
	topLinePunct := p.TopLinePunct != nil && *p.TopLinePunct
	wordWrapOff := p.WordWrap != nil && !*p.WordWrap
	charSpaceCtrl := ""
	autoHyphen := false
	hyphenZone := 18.0
	consecHyphenLimit := 0
	doNotHyphenCaps := false
	if e.doc != nil {
		charSpaceCtrl = e.doc.CharacterSpacingControl
		autoHyphen = e.doc.AutoHyphenation && !p.SuppressAutoHyphens
		if e.doc.HyphenationZone > 0 {
			hyphenZone = e.doc.HyphenationZone
		}
		consecHyphenLimit = e.doc.ConsecutiveHyphenLimit
		doNotHyphenCaps = e.doc.DoNotHyphenateCaps
	}
	isEvenPage := e.curPage != nil && (e.curPage.index+1)%2 == 0
	indL, indR, firstLine := e.effectiveParagraphIndents(p, isEvenPage)
	gridPitch := e.charGridPitch(p)
	adjustRight := gridPitch > 0 && (p.AdjustRightIndent == nil || *p.AdjustRightIndent)
	var lines []docxLineBox
	curY := startY
	lineIdx := 0
	consecutiveHyphens := 0
	estLineHeightAt := func(fromIdx int) float64 {
		best := 14.0
		if p.LineRule == "exact" && p.LineSpacing > 0 {
			return p.LineSpacing
		}
		for k := fromIdx; k < len(items) && k < fromIdx+8; k++ {
			h := items[k].height
			if items[k].ascent+items[k].descent+items[k].lineGap > h {
				h = items[k].ascent + items[k].descent + items[k].lineGap
			}
			if h > best {
				best = h
			}
		}
		if p.LineRule == "atLeast" && p.LineSpacing > best {
			best = p.LineSpacing
		}
		return best
	}
	estLineFontSizeAt := func(fromIdx int) float64 {
		best := e.paragraphBaseFontSize(p)
		for k := fromIdx; k < len(items) && k < fromIdx+8; k++ {
			if items[k].fontSize > best {
				best = items[k].fontSize
			}
		}
		return math.Max(best, 8.0)
	}
	curMinSpanW := estLineFontSizeAt(0)
	var singleSpanBuf [1]docxHorizSpan
	lineSpans := func(li int, estH, minSpanW float64) []docxHorizSpan {
		if minSpanW < 8.0 {
			minSpanW = 8.0
		}
		lOff := indL
		if li == 0 && !isContinuation {
			lOff += firstLine
		}
		rOff := indR
		l := baseL + lOff
		r := baseL + availW - rOff
		if adjustRight && r-l > gridPitch {
			snappedW := math.Floor((r-l+0.5)/gridPitch) * gridPitch
			if snappedW >= minSpanW && snappedW < r-l {
				r = l + snappedW
			}
		}
		if r-l < minSpanW {
			r = l + minSpanW
		}
		if len(localExcludes) > 0 {
			sp, ny := docxComputeExcludesSpans(localExcludes, l, r, curY, estH, minSpanW)
			curY = ny
			return sp
		}
		if useFloats && e.curPage != nil && len(e.curPage.excludes) > 0 {
			sp, ny := e.curPage.computeEffectiveLineSpans(l, r, curY, estH, minSpanW)
			curY = ny
			return sp
		}
		singleSpanBuf[0] = docxHorizSpan{L: l, R: r}
		return singleSpanBuf[:]
	}
	type segChunk struct {
		span  docxHorizSpan
		items []docxInlineItem
	}
	curSpans := lineSpans(0, estLineHeightAt(0), curMinSpanW)
	spanIdx := 0
	var rowChunks []segChunk
	var curStack [64]docxInlineItem
	var curOrigStack [64]int
	cur := curStack[:0]
	curOrig := curOrigStack[:0]
	curX := 0.0
	curLineStartItem := 0
	curSpan := func() docxHorizSpan {
		if spanIdx < len(curSpans) {
			return curSpans[spanIdx]
		}
		return docxHorizSpan{L: baseL + indL, R: baseL + availW - indR}
	}
	curSpanAvail := func() float64 {
		sp := curSpan()
		return math.Max(curMinSpanW, sp.R-sp.L)
	}
	curSpanOff := func() float64 {
		return curSpan().L - baseL
	}
	trimTrailingSpaces := func(list []docxInlineItem, hardBreak bool) []docxInlineItem {
		filtered := list[:0]
		for _, ci := range list {
			if ci.softHyphen && ci.text == "" {
				continue
			}
			filtered = append(filtered, ci)
		}
		list = filtered
		for len(list) > 0 && list[len(list)-1].isSpace && !hardBreak {
			list = list[:len(list)-1]
		}
		return list
	}
	flushVisualLine := func(endIdx int, hardBreak, pageBreakEnd, colBreakEnd, isLast bool, clearFloat string) {
		cur = trimTrailingSpaces(cur, hardBreak)
		if len(rowChunks) == 0 {
			sp := curSpan()
			box := e.finalizeLineBox(p, cur, sp.L-baseL, math.Max(curMinSpanW, sp.R-sp.L), hardBreak, pageBreakEnd, colBreakEnd, isLast, clearFloat, barTabs)
			box.startItem = curLineStartItem
			box.firstRunIdx, box.maxRunIdx = -1, -1
			for _, ip := range box.items {
				if ip.item.runIdx >= 0 {
					if box.firstRunIdx < 0 || ip.item.runIdx < box.firstRunIdx {
						box.firstRunIdx = ip.item.runIdx
					}
					if ip.item.runIdx > box.maxRunIdx {
						box.maxRunIdx = ip.item.runIdx
					}
				}
			}
			lines = append(lines, box)
			curY += box.height
		} else {
			if len(cur) > 0 {
				rowChunks = append(rowChunks, segChunk{span: curSpan(), items: append([]docxInlineItem(nil), cur...)})
			}
			originL := rowChunks[0].span.L
			var mergedPos []docxLineItemPos
			maxH, maxAsc, maxDesc, maxBase := 0.0, 0.0, 0.0, 0.0
			totalCW := 0.0
			for ci, ch := range rowChunks {
				spW := math.Max(curMinSpanW, ch.span.R-ch.span.L)
				subLast := isLast && ci == len(rowChunks)-1
				subBox := e.finalizeLineBox(p, ch.items, ch.span.L-baseL, spW, hardBreak, pageBreakEnd, colBreakEnd, subLast, clearFloat, nil)
				if subBox.height > maxH {
					maxH = subBox.height
				}
				if subBox.ascent > maxAsc {
					maxAsc = subBox.ascent
				}
				if subBox.descent > maxDesc {
					maxDesc = subBox.descent
				}
				if subBox.baselineOff > maxBase {
					maxBase = subBox.baselineOff
				}
				relShift := ch.span.L - originL
				for _, ip := range subBox.items {
					ip.x += relShift
					mergedPos = append(mergedPos, ip)
				}
				totalCW += subBox.contentW
			}
			box := docxLineBox{
				items:        mergedPos,
				xOffset:      originL - baseL,
				availW:       rowChunks[len(rowChunks)-1].span.R - originL,
				contentW:     totalCW,
				height:       maxH,
				ascent:       maxAsc,
				descent:      maxDesc,
				baselineOff:  maxBase,
				pageBreakEnd: pageBreakEnd,
				colBreakEnd:  colBreakEnd,
				clearFloat:   clearFloat,
				barTabs:      barTabs,
				startItem:    curLineStartItem,
				firstRunIdx:  -1,
				maxRunIdx:    -1,
			}
			for _, ip := range box.items {
				if ip.item.runIdx >= 0 {
					if box.firstRunIdx < 0 || ip.item.runIdx < box.firstRunIdx {
						box.firstRunIdx = ip.item.runIdx
					}
					if ip.item.runIdx > box.maxRunIdx {
						box.maxRunIdx = ip.item.runIdx
					}
				}
			}
			lines = append(lines, box)
			curY += box.height
		}
		lineIdx++
		clear(cur)
		cur = cur[:0]
		curOrig = curOrig[:0]
		rowChunks = rowChunks[:0]
		curX = 0
		curLineStartItem = endIdx
		curMinSpanW = estLineFontSizeAt(endIdx)
		curSpans = lineSpans(lineIdx, estLineHeightAt(endIdx), curMinSpanW)
		spanIdx = 0
	}
	advanceSpanOrFlush := func(endIdx int) {
		if spanIdx+1 < len(curSpans) {
			trimmed := trimTrailingSpaces(cur, false)
			rowChunks = append(rowChunks, segChunk{span: curSpan(), items: append([]docxInlineItem(nil), trimmed...)})
			clear(cur)
			cur = cur[:0]
			curOrig = curOrig[:0]
			curX = 0
			spanIdx++
			return
		}
		flushVisualLine(endIdx, false, false, false, false, "")
	}
	measureTabSegWidth := func(startIdx int, stopAtDecimal bool) float64 {
		sw := 0.0
		if stopAtDecimal {
			var segBuf strings.Builder
			for k := startIdx; k < len(items); k++ {
				nk := items[k]
				if nk.kind == docxInlineTab || nk.kind == docxInlinePTab || nk.kind == docxInlineBreak || nk.kind == docxInlinePageBreak || nk.kind == docxInlineColBreak {
					break
				}
				if nk.kind == docxInlineText {
					segBuf.WriteString(nk.text)
				}
			}
			segStr := segBuf.String()
			decSep := byte(0)
			if strings.IndexByte(segStr, '.') >= 0 {
				decSep = '.'
			} else if strings.Count(segStr, ",") == 1 {
				ci := strings.IndexByte(segStr, ',')
				after := strings.TrimSpace(segStr[ci+1:])
				isThousand := len(after) == 3 && after[0] >= '0' && after[0] <= '9' && after[1] >= '0' && after[1] <= '9' && after[2] >= '0' && after[2] <= '9'
				if !isThousand {
					decSep = ','
				}
			}
			for k := startIdx; k < len(items); k++ {
				nk := items[k]
				if nk.kind == docxInlineTab || nk.kind == docxInlinePTab || nk.kind == docxInlineBreak || nk.kind == docxInlinePageBreak || nk.kind == docxInlineColBreak {
					break
				}
				if k > startIdx {
					sw += docxPairKern(items[k-1], nk, autoDE, autoDN, charSpaceCtrl)
				}
				if decSep != 0 && nk.kind == docxInlineText {
					if dot := strings.IndexByte(nk.text, decSep); dot >= 0 {
						_, pw := e.measureRunToken(nk.run, nk.fontSize, nk.text[:dot])
						return sw + pw
					}
				}
				sw += nk.width
			}
			return sw
		}
		for k := startIdx; k < len(items); k++ {
			nk := items[k]
			if nk.kind == docxInlineTab || nk.kind == docxInlinePTab || nk.kind == docxInlineBreak || nk.kind == docxInlinePageBreak || nk.kind == docxInlineColBreak {
				break
			}
			if k > startIdx {
				sw += docxPairKern(items[k-1], nk, autoDE, autoDN, charSpaceCtrl)
			}
			sw += nk.width
		}
		return sw
	}
	reappendMoved := func(moved []docxInlineItem, movedOrig []int) {
		for mi, m := range moved {
			k2 := 0.0
			if len(cur) > 0 {
				k2 = docxPairKern(cur[len(cur)-1], m, autoDE, autoDN, charSpaceCtrl)
			}
			cur = append(cur, m)
			curOrig = append(curOrig, movedOrig[mi])
			curX += k2 + m.width
		}
	}
	for idx := 0; idx < len(items); {
		it := items[idx]
		curAvail := curSpanAvail()
		curOff := curSpanOff()
		if it.softHyphen {
			cur = append(cur, it)
			curOrig = append(curOrig, idx)
			idx++
			continue
		}
		if it.kind == docxInlineBreak {
			consecutiveHyphens = 0
			flushVisualLine(idx+1, true, false, false, idx == len(items)-1, it.run.BreakClear)
			idx++
			continue
		}
		if it.kind == docxInlinePageBreak {
			consecutiveHyphens = 0
			flushVisualLine(idx+1, true, true, false, idx == len(items)-1, "")
			idx++
			continue
		}
		if it.kind == docxInlineColBreak {
			consecutiveHyphens = 0
			flushVisualLine(idx+1, true, false, true, idx == len(items)-1, "")
			idx++
			continue
		}
		if it.kind == docxInlinePTab {
			relToMargin := it.run.PTab != nil && it.run.PTab.RelativeTo == "margin"
			segW := measureTabSegWidth(idx+1, false)
			var destX float64
			switch it.tabAlign {
			case "center":
				if relToMargin {
					destX = availW*0.5 - curOff - segW*0.5
				} else {
					destX = curAvail*0.5 - segW*0.5
				}
			case "right":
				if relToMargin {
					destX = availW - curOff - segW
				} else {
					destX = curAvail - segW
				}
			default:
				if relToMargin {
					destX = -curOff
				} else {
					destX = 0
				}
			}
			it.width = math.Max(destX-curX, 2.0)
			cur = append(cur, it)
			curOrig = append(curOrig, idx)
			curX += it.width
			idx++
			continue
		}
		if it.kind == docxInlineTab {
			absX := curOff + curX
			targetPos, tabAlign, leader := e.findNextTabStop(p, absX, lineIdx == 0 && !isContinuation)
			it.tabAlign = tabAlign
			it.tabLeader = leader
			relTarget := targetPos - curOff
			segW := measureTabSegWidth(idx+1, false)
			switch tabAlign {
			case "center":
				it.width = math.Max(relTarget-curX-segW*0.5, 2.0)
			case "right":
				it.width = math.Max(relTarget-curX-segW, 2.0)
			case "decimal":
				decW := measureTabSegWidth(idx+1, true)
				it.width = math.Max(relTarget-curX-decW, 2.0)
			default:
				it.width = math.Max(relTarget-curX, 4.0)
			}
			needTabBreak := false
			if len(cur) > 0 {
				if tabAlign == "left" && curX+it.width > curAvail+0.5 {
					needTabBreak = true
				} else if (tabAlign == "center" || tabAlign == "right" || tabAlign == "decimal") && curX+it.width+segW > curAvail+0.5 && segW <= curAvail {
					needTabBreak = true
				}
			}
			if needTabBreak {
				consecutiveHyphens = 0
				advanceSpanOrFlush(idx)
				continue
			}
			cur = append(cur, it)
			curOrig = append(curOrig, idx)
			curX += it.width
			idx++
			continue
		}
		if len(cur) == 0 && it.isSpace && (lineIdx > 0 || spanIdx > 0) {
			idx++
			continue
		}
		kern := 0.0
		if len(cur) > 0 {
			kern = docxPairKern(cur[len(cur)-1], it, autoDE, autoDN, charSpaceCtrl)
		}
		if len(cur) > 0 && curX+kern+it.width > curAvail+0.5 {
			if it.isSpace {
				consecutiveHyphens = 0
				advanceSpanOrFlush(idx + 1)
				idx++
				continue
			}
			if hangPunct && it.kind == docxInlineText && len([]rune(it.text)) == 1 && curX <= curAvail+0.5 {
				r0, _ := utf8.DecodeRuneInString(it.text)
				if docxIsHangingPunctRune(r0) {
					cur = append(cur, it)
					curOrig = append(curOrig, idx)
					curX += kern + it.width
					idx++
					consecutiveHyphens = 0
					advanceSpanOrFlush(idx)
					continue
				}
			}
			if wordWrapOff && it.kind == docxInlineText && !it.isSpace && !it.isCJK && len([]rune(it.text)) > 1 {
				remW := curAvail - curX - kern
				if remW > 0 {
					if head, tail, ok := e.splitOverwideWord(it, remW); ok && head.width <= remW+0.5 {
						cur = append(cur, head)
						curOrig = append(curOrig, idx)
						curX += kern + head.width
						setItem(idx, tail)
						consecutiveHyphens = 0
						advanceSpanOrFlush(idx)
						continue
					}
				}
			}
			if autoHyphen && it.kind == docxInlineText && !it.isSpace && !it.isCJK && (consecHyphenLimit <= 0 || consecutiveHyphens < consecHyphenLimit) {
				remW := curAvail - curX - kern
				if remW >= hyphenZone {
					pts := docxEnglishHyphenSplitPoints(it.text, doNotHyphenCaps)
					if len(pts) > 0 {
						rs := []rune(it.text)
						bestPt := -1
						var bestGl []positionedGlyph
						var bestW float64
						for pi := len(pts) - 1; pi >= 0; pi-- {
							pt := pts[pi]
							cand := string(rs[:pt]) + "-"
							gl, cw := e.measureRunToken(it.run, it.fontSize, cand)
							if cw <= remW+0.5 {
								bestPt = pt
								bestGl = gl
								bestW = cw
								break
							}
						}
						if bestPt > 0 {
							head := it
							head.text = string(rs[:bestPt]) + "-"
							head.width = bestW
							head.glyphs = bestGl
							tailTxt := string(rs[bestPt:])
							tGl, tW := e.measureRunToken(it.run, it.fontSize, tailTxt)
							tail := it
							tail.text = tailTxt
							tail.width = tW
							tail.glyphs = tGl
							cur = append(cur, head)
							curOrig = append(curOrig, idx)
							curX += kern + head.width
							setItem(idx, tail)
							consecutiveHyphens++
							advanceSpanOrFlush(idx)
							continue
						}
					}
				}
			}
			if it.noBreakBefore && len(cur) > 0 {
				pull := len(cur) - 1
				for pull > 0 && (cur[pull].noBreakBefore || cur[pull-1].noEnd) {
					pull--
				}
				if pull > 0 {
					moved := append([]docxInlineItem(nil), cur[pull:]...)
					movedOrig := append([]int(nil), curOrig[pull:]...)
					flushIdx := curOrig[pull]
					cur = cur[:pull]
					curOrig = curOrig[:pull]
					consecutiveHyphens = 0
					advanceSpanOrFlush(flushIdx)
					reappendMoved(moved, movedOrig)
					continue
				}
			}
			if it.noStart && len(cur) > 1 {
				pull := len(cur) - 1
				for pull > 0 && (cur[pull].noStart || cur[pull].noBreakBefore || cur[pull-1].noEnd) {
					pull--
				}
				if pull > 0 {
					moved := append([]docxInlineItem(nil), cur[pull:]...)
					movedOrig := append([]int(nil), curOrig[pull:]...)
					flushIdx := curOrig[pull]
					cur = cur[:pull]
					curOrig = curOrig[:pull]
					consecutiveHyphens = 0
					advanceSpanOrFlush(flushIdx)
					reappendMoved(moved, movedOrig)
					continue
				}
			}
			if len(cur) > 1 && cur[len(cur)-1].noEnd {
				pull := len(cur) - 1
				for pull > 0 && cur[pull-1].noEnd {
					pull--
				}
				if pull > 0 {
					moved := append([]docxInlineItem(nil), cur[pull:]...)
					movedOrig := append([]int(nil), curOrig[pull:]...)
					flushIdx := curOrig[pull]
					cur = cur[:pull]
					curOrig = curOrig[:pull]
					consecutiveHyphens = 0
					advanceSpanOrFlush(flushIdx)
					reappendMoved(moved, movedOrig)
					continue
				}
			}
			shPos := -1
			for k := len(cur) - 1; k >= 0; k-- {
				if cur[k].isSpace {
					break
				}
				if cur[k].softHyphen && cur[k].text == "" {
					shPos = k
					break
				}
			}
			if shPos > 0 {
				hyph := cur[shPos]
				hyph.softHyphen = false
				hyph.kind = docxInlineText
				hyph.text = "-"
				hyph.glyphs, hyph.width = e.measureRunToken(hyph.run, hyph.fontSize, "-")
				tailItems := append([]docxInlineItem(nil), cur[shPos+1:]...)
				tailOrig := append([]int(nil), curOrig[shPos+1:]...)
				flushIdx := idx
				if len(tailOrig) > 0 {
					flushIdx = tailOrig[0]
				}
				cur = append(cur[:shPos], hyph)
				curOrig = curOrig[:shPos+1]
				consecutiveHyphens++
				advanceSpanOrFlush(flushIdx)
				reappendMoved(tailItems, tailOrig)
				continue
			}
			consecutiveHyphens = 0
			advanceSpanOrFlush(idx)
			continue
		}
		if len(cur) == 0 && it.kind == docxInlineText && it.width > curAvail+0.5 {
			if head, tail, ok := e.splitOverwideWord(it, curAvail); ok {
				cur = append(cur, head)
				curOrig = append(curOrig, idx)
				curX = head.width
				setItem(idx, tail)
				consecutiveHyphens = 0
				advanceSpanOrFlush(idx)
				continue
			}
		}
		effAddW := it.width
		if len(cur) == 0 && topLinePunct && it.kind == docxInlineText && len([]rune(it.text)) == 1 {
			r0, _ := utf8.DecodeRuneInString(it.text)
			if isFullWidthOpenPunct(r0) {
				comp := math.Min(it.fontSize*0.5, it.width*0.5)
				effAddW = math.Max(0, it.width-comp)
			}
		}
		cur = append(cur, it)
		curOrig = append(curOrig, idx)
		curX += kern + effAddW
		idx++
	}
	if len(cur) > 0 || len(rowChunks) > 0 || len(lines) == 0 {
		flushVisualLine(len(items), false, false, false, true, "")
	}
	totalH := 0.0
	for _, ln := range lines {
		totalH += ln.height
	}
	return lines, totalH
}

// shapeLineBiDiItems 接入reorderBidiRuns与底座OpenType RTL塑形对含RTL或p.RTL段落的单行跨Run执行UAX#9视觉重排（保留中西文自动间距边界）
// 入参: p 段落指针, items 单行内联原子切片
// 返回: []docxInlineItem 视觉重排后的内联原子切片
func (e *docxLayoutEngine) shapeLineBiDiItems(p *WordParagraph, items []docxInlineItem) []docxInlineItem {
	if len(items) == 0 {
		return items
	}
	hasRTL := p.RTL
	if !hasRTL {
		for _, it := range items {
			if it.kind == docxInlineText && (it.isRTL || it.run.RTL || containsRTLRune(it.text)) {
				hasRTL = true
				break
			}
		}
	}
	if !hasRTL {
		return items
	}
	autoDE := p.AutoSpaceDE == nil || *p.AutoSpaceDE
	autoDN := p.AutoSpaceDN == nil || *p.AutoSpaceDN
	charSpaceCtrl := ""
	if e.doc != nil {
		charSpaceCtrl = e.doc.CharacterSpacingControl
	}
	hasCJKBoundaryGap := func(a, b docxInlineItem) bool {
		if a.kind != docxInlineText || b.kind != docxInlineText || a.isSpace || b.isSpace || a.text == "" || b.text == "" {
			return false
		}
		_, aLast := docxFirstLastRune(a.text)
		bFirst, _ := docxFirstLastRune(b.text)
		sz := b.fontSize
		if sz <= 0 {
			sz = a.fontSize
		}
		return cjkLatinAutoSpace(aLast, bFirst, sz, autoDE, autoDN) != 0 || cjkPunctCompressionWithMode(aLast, bFirst, sz, charSpaceCtrl) != 0
	}
	sameTextStyle := func(a, b docxInlineItem) bool {
		if a.kind != docxInlineText || b.kind != docxInlineText || a.fitGroup != b.fitGroup || a.fitGroup > 0 {
			return false
		}
		if hasCJKBoundaryGap(a, b) {
			return false
		}
		ra, rb := a.run, b.run
		return ra.FontFamily == rb.FontFamily && a.fontSize == b.fontSize && a.yShift == b.yShift &&
			ra.Bold == rb.Bold && ra.Italic == rb.Italic && ra.Underline == rb.Underline &&
			ra.Strikeout == rb.Strikeout && ra.Color == rb.Color && ra.LinkURI == rb.LinkURI &&
			ra.CharSpacing == rb.CharSpacing && ra.CharScaleX == rb.CharScaleX &&
			ra.Kern == rb.Kern && ra.Emboss == rb.Emboss && ra.Imprint == rb.Imprint &&
			equalOpenTypeFeatures(ra.OpenType, rb.OpenType) &&
			ra.RTL == rb.RTL && ra.FieldInstr == "" && rb.FieldInstr == "" &&
			ra.FootnoteID == 0 && rb.FootnoteID == 0 && ra.EndnoteID == 0 && rb.EndnoteID == 0
	}
	shapeSpan := func(span []docxInlineItem) []docxInlineItem {
		if len(span) == 0 {
			return nil
		}
		type bidiSeg struct {
			base    docxInlineItem
			text    string
			runRTL  bool
			nonText bool
		}
		segs := make([]bidiSeg, 0, len(span))
		for i := 0; i < len(span); {
			if span[i].kind != docxInlineText {
				segs = append(segs, bidiSeg{base: span[i], text: "\uFFFC", runRTL: p.RTL, nonText: true})
				i++
				continue
			}
			j := i + 1
			for j < len(span) && sameTextStyle(span[j-1], span[j]) {
				j++
			}
			var sb strings.Builder
			for k := i; k < j; k++ {
				sb.WriteString(span[k].text)
			}
			rawTxt := sb.String()
			rRTL := span[i].run.RTL
			if !rRTL && p.RTL && (containsRTLRune(rawTxt) || strings.TrimSpace(rawTxt) == "") {
				rRTL = true
			}
			segs = append(segs, bidiSeg{base: span[i], text: rawTxt, runRTL: rRTL})
			i = j
		}
		texts := make([]string, len(segs))
		runRTLs := make([]bool, len(segs))
		for i, sg := range segs {
			texts[i] = sg.text
			runRTLs[i] = sg.runRTL
		}
		vSpans := reorderBidiRuns(texts, runRTLs, p.RTL)
		if len(vSpans) == 0 {
			return span
		}
		out := make([]docxInlineItem, 0, len(vSpans))
		for _, vs := range vSpans {
			if vs.runIdx < 0 || vs.runIdx >= len(segs) {
				continue
			}
			sg := segs[vs.runIdx]
			if sg.nonText {
				out = append(out, sg.base)
				continue
			}
			if vs.start < 0 || vs.end > len(sg.text) || vs.start >= vs.end {
				continue
			}
			subTxt := sg.text[vs.start:vs.end]
			gl, w := e.measureRunTokenRTL(sg.base.run, sg.base.fontSize, subTxt, vs.rtl)
			it := sg.base
			it.text = subTxt
			it.width = w
			it.glyphs = gl
			it.isRTL = vs.rtl
			it.bidiLevel = int(vs.level)
			it.isSpace = strings.TrimSpace(subTxt) == ""
			out = append(out, it)
		}
		return out
	}
	var res []docxInlineItem
	segStart := 0
	for i := 0; i <= len(items); i++ {
		if i == len(items) || items[i].kind == docxInlineTab || items[i].kind == docxInlinePTab {
			if i > segStart {
				res = append(res, shapeSpan(items[segStart:i])...)
			}
			if i < len(items) {
				res = append(res, items[i])
			}
			segStart = i + 1
		}
	}
	return res
}

// finalizeLineBox 计算单行Word行距（带yShift与网格对齐）、行首标点压缩、悬挂标点对齐保护、RTL/both/distribute/thaiDistribute对齐
// 入参: p 段落指针, items 单行内联原子切片, xOffset 行起始水平偏移, availW 当前行可用宽度, hardBreak 是否以硬换行结束, pageBreakEnd 是否以分页符结束, colBreakEnd 是否以分栏符结束, isLast 是否为段落末行, clearFloat 清除绕排侧向标识, barTabs 竖线制表位坐标切片
// 返回: docxLineBox 完整定位的单行盒子
func (e *docxLayoutEngine) finalizeLineBox(p *WordParagraph, items []docxInlineItem, xOffset, availW float64, hardBreak, pageBreakEnd, colBreakEnd, isLast bool, clearFloat string, barTabs []float64) docxLineBox {
	items = e.shapeLineBiDiItems(p, items)
	if p.TopLinePunct != nil && *p.TopLinePunct && len(items) > 0 && items[0].kind == docxInlineText && items[0].text != "" {
		r0, rsz := utf8.DecodeRuneInString(items[0].text)
		if rsz == len(items[0].text) && isFullWidthOpenPunct(r0) {
			comp := math.Min(items[0].fontSize*0.5, items[0].width*0.5)
			if comp > 0 {
				items = append([]docxInlineItem(nil), items...)
				scaleX := items[0].run.CharScaleX
				if scaleX <= 0 {
					scaleX = 1.0
				}
				gl := append([]positionedGlyph(nil), items[0].glyphs...)
				for gi := range gl {
					gl[gi].X -= comp / scaleX
				}
				items[0].glyphs = gl
				items[0].width = math.Max(0, items[0].width-comp)
			}
		}
	}
	autoDE := p.AutoSpaceDE == nil || *p.AutoSpaceDE
	autoDN := p.AutoSpaceDN == nil || *p.AutoSpaceDN
	charSpaceCtrl := ""
	if e.doc != nil {
		charSpaceCtrl = e.doc.CharacterSpacingControl
	}
	var kernsStack [64]float64
	var kerns []float64
	if len(items) <= len(kernsStack) {
		kerns = kernsStack[:len(items)]
	} else {
		kerns = make([]float64, len(items))
	}
	maxAsc := 0.0
	maxDesc := 0.0
	maxGap := 0.0
	maxFont := 0.0
	maxObjH := 0.0
	contentW := 0.0
	for i, it := range items {
		if i > 0 {
			kerns[i] = docxPairKern(items[i-1], it, autoDE, autoDN, charSpaceCtrl)
			contentW += kerns[i]
		}
		contentW += it.width
		if it.kind == docxInlineImage || it.kind == docxInlineShape || it.kind == docxInlineChart || it.kind == docxInlineSmartArt || it.kind == docxInlineVML {
			if it.height > maxObjH {
				maxObjH = it.height
			}
		} else {
			effAsc := it.ascent - it.yShift
			effDesc := it.descent + it.yShift
			if effAsc > maxAsc {
				maxAsc = effAsc
			}
			if effDesc > maxDesc {
				maxDesc = effDesc
			}
			if it.lineGap > maxGap {
				maxGap = it.lineGap
			}
			if it.fontSize > maxFont {
				maxFont = it.fontSize
			}
		}
	}
	if maxAsc <= 0 && maxObjH <= 0 {
		eb := e.buildEmptyLineBox(p, availW)
		eb.xOffset = xOffset
		eb.pageBreakEnd = pageBreakEnd
		eb.colBreakEnd = colBreakEnd
		eb.clearFloat = clearFloat
		eb.barTabs = barTabs
		return eb
	}
	textAsc := maxAsc
	if maxObjH > maxAsc {
		maxAsc = maxObjH
	}
	textSingle := math.Max(textAsc+maxDesc+maxGap, maxFont*1.15)
	singleH := math.Max(textSingle, maxAsc+maxDesc)
	lineH := singleH
	baselineOff := maxAsc
	switch p.LineRule {
	case "exact":
		if p.LineSpacing > 0 {
			lineH = p.LineSpacing
			baselineOff = math.Max(lineH-maxDesc, lineH*0.80)
		}
	case "atLeast":
		if p.LineSpacing > lineH {
			extra := p.LineSpacing - lineH
			lineH = p.LineSpacing
			baselineOff = maxAsc + extra
		}
		lineH, baselineOff = e.applyLineGridSnap(p, singleH, lineH, baselineOff)
	default:
		mult := p.LineSpacing
		if mult <= 0 {
			mult = 1.0
		}
		if maxObjH > textSingle {
			lineH = math.Max(maxObjH+maxDesc, textSingle*mult)
		} else {
			lineH = singleH * mult
		}
		lineH, baselineOff = e.applyLineGridSnap(p, singleH, lineH, baselineOff)
	}
	align := strings.ToLower(p.Align)
	alignW := contentW
	hangOn := p.HangingPunct == nil || *p.HangingPunct
	if hangOn && contentW > availW && len(items) > 1 {
		lastIt := items[len(items)-1]
		if lastIt.kind == docxInlineText && len([]rune(lastIt.text)) == 1 {
			r0, _ := utf8.DecodeRuneInString(lastIt.text)
			if docxIsHangingPunctRune(r0) {
				bodyW := contentW - lastIt.width - kerns[len(items)-1]
				if bodyW <= availW+0.5 {
					alignW = bodyW
				}
			}
		}
	}
	startX := 0.0
	switch align {
	case "center":
		if availW > alignW {
			startX = (availW - alignW) * 0.5
		}
	case "right":
		if availW > alignW {
			startX = availW - alignW
		}
	case "both", "justify":
		if p.RTL && availW > alignW {
			startX = availW - alignW
		}
	}
	posList := make([]docxLineItemPos, len(items))
	if (align == "distribute" || align == "thaidistribute") && availW > contentW+0.5 && len(items) > 0 {
		lastTab := -1
		for i, it := range items {
			if it.kind == docxInlineTab || it.kind == docxInlinePTab {
				lastTab = i
			}
		}
		distStart := lastTab + 1
		totalChars := 0
		for i := distStart; i < len(items); i++ {
			it := items[i]
			if it.kind == docxInlineText && len(it.glyphs) > 0 {
				for _, g := range it.glyphs {
					if g.Advance == 0 && docxIsCombiningMarkRune(g.Rune) {
						continue
					}
					totalChars++
				}
			} else {
				totalChars++
			}
		}
		if totalChars == 1 {
			remW := availW - contentW
			cx := 0.0
			for i, it := range items {
				cx += kerns[i]
				if i == distStart {
					cx += math.Max(0, remW*0.5)
				}
				posList[i] = docxLineItemPos{item: it, x: cx, width: it.width}
				cx += it.width
			}
			return docxLineBox{
				items: posList, xOffset: xOffset, availW: availW, contentW: availW,
				height: lineH, ascent: maxAsc, descent: maxDesc, baselineOff: baselineOff,
				pageBreakEnd: pageBreakEnd, colBreakEnd: colBreakEnd, clearFloat: clearFloat, barTabs: barTabs,
			}
		}
		if totalChars > 1 {
			extraPerGap := (availW - contentW) / float64(totalChars-1)
			cx := 0.0
			for i, it := range items {
				cx += kerns[i]
				if i < distStart {
					posList[i] = docxLineItemPos{item: it, x: cx, width: it.width}
					cx += it.width
					continue
				}
				if it.kind == docxInlineText && len(it.glyphs) > 1 {
					scaleX := it.run.CharScaleX
					if scaleX <= 0 {
						scaleX = 1.0
					}
					gx := make([]float64, len(it.glyphs))
					ix := 0.0
					for gi, g := range it.glyphs {
						gx[gi] = ix
						ix += g.Advance * scaleX
						if gi < len(it.glyphs)-1 {
							if !(it.glyphs[gi+1].Advance == 0 && docxIsCombiningMarkRune(it.glyphs[gi+1].Rune)) {
								ix += it.run.CharSpacing + extraPerGap
							}
						}
					}
					posList[i] = docxLineItemPos{item: it, x: cx, width: ix, glyphX: gx}
					cx += ix + extraPerGap
				} else {
					posList[i] = docxLineItemPos{item: it, x: cx, width: it.width}
					cx += it.width + extraPerGap
				}
			}
			return docxLineBox{
				items:        posList,
				xOffset:      xOffset,
				availW:       availW,
				contentW:     availW,
				height:       lineH,
				ascent:       maxAsc,
				descent:      maxDesc,
				baselineOff:  baselineOff,
				pageBreakEnd: pageBreakEnd,
				colBreakEnd:  colBreakEnd,
				clearFloat:   clearFloat,
				barTabs:      barTabs,
			}
		}
	}
	allowShiftJustify := hardBreak && !pageBreakEnd && !colBreakEnd && !isLast && (e.doc == nil || (!e.doc.doNotExpandShiftReturn && e.doc.compatibilityMode < 15))
	if (align == "both" || align == "justify") && ((!isLast && !hardBreak && !pageBreakEnd && !colBreakEnd) || allowShiftJustify) && availW > contentW+0.5 && len(items) > 1 {
		lastTab := -1
		for i, it := range items {
			if it.kind == docxInlineTab || it.kind == docxInlinePTab {
				lastTab = i
			}
		}
		justStart := lastTab + 1
		weights := make([]float64, len(items))
		totalWeight := 0.0
		for i := justStart; i < len(items)-1; i++ {
			curIt := items[i]
			nextIt := items[i+1]
			if curIt.kind == docxInlineTab || curIt.kind == docxInlinePTab {
				continue
			}
			if curIt.noEnd || nextIt.noStart {
				continue
			}
			if curIt.isSpace && i > justStart {
				weights[i] = 2.0
				totalWeight += 2.0
			} else if curIt.isCJK || nextIt.isCJK {
				weights[i] = 1.0
				totalWeight += 1.0
			}
		}
		if totalWeight > 0 {
			rem := availW - contentW
			cx := 0.0
			for i, it := range items {
				cx += kerns[i]
				w := it.width
				addAfter := 0.0
				if weights[i] > 0 {
					delta := rem * (weights[i] / totalWeight)
					if it.isSpace {
						w += delta
					} else {
						addAfter = delta
					}
				}
				posList[i] = docxLineItemPos{item: it, x: cx, width: w}
				cx += w + addAfter
			}
			return docxLineBox{
				items:        posList,
				xOffset:      xOffset,
				availW:       availW,
				contentW:     availW,
				height:       lineH,
				ascent:       maxAsc,
				descent:      maxDesc,
				baselineOff:  baselineOff,
				pageBreakEnd: pageBreakEnd,
				colBreakEnd:  colBreakEnd,
				clearFloat:   clearFloat,
				barTabs:      barTabs,
			}
		}
	}
	cx := startX
	for i, it := range items {
		cx += kerns[i]
		posList[i] = docxLineItemPos{item: it, x: cx, width: it.width}
		cx += it.width
	}
	if p != nil && p.ListAlign != "" && len(posList) > 0 && posList[0].item.runIdx == -1 {
		la := strings.ToLower(strings.TrimSpace(p.ListAlign))
		if la == "center" || la == "right" {
			lblEnd := 0
			for lblEnd < len(posList) && posList[lblEnd].item.runIdx == -1 && posList[lblEnd].item.kind != docxInlineTab {
				lblEnd++
			}
			if lblEnd > 0 && lblEnd < len(posList) && posList[lblEnd].item.kind == docxInlineTab {
				lblStart := posList[0].x
				lblW := (posList[lblEnd-1].x + posList[lblEnd-1].width) - lblStart
				slotW := posList[lblEnd].x + posList[lblEnd].width - lblStart
				if slotW > lblW+0.5 {
					shift := 0.0
					if la == "center" {
						shift = (slotW - lblW) * 0.5
					} else {
						shift = math.Max(0, slotW-lblW-2.0)
					}
					for k := 0; k < lblEnd; k++ {
						posList[k].x += shift
					}
				}
			}
		}
	}
	return docxLineBox{
		items:        posList,
		xOffset:      xOffset,
		availW:       availW,
		contentW:     contentW,
		height:       lineH,
		ascent:       maxAsc,
		descent:      maxDesc,
		baselineOff:  baselineOff,
		pageBreakEnd: pageBreakEnd,
		colBreakEnd:  colBreakEnd,
		clearFloat:   clearFloat,
		barTabs:      barTabs,
	}
}

// emitLineElements 将单行盒子内的连续同样式文本、制表符前导符、栏线、拼音、公式、图表、SmartArt、VML、图片与形状发射为SceneElement
// 入参: p 段落指针, ln 单行盒子, baseX 行基准横坐标, y 行顶纵坐标, tableID 所属语义表格标识, tableRow 所属表格行索引, tableCol 所属表格列索引
// 返回: []SceneElement 场景元素切片, []SceneLink 场景超链接切片
func (e *docxLayoutEngine) emitLineElements(p *WordParagraph, ln docxLineBox, baseX, y float64, tableID string, tableRow, tableCol int) ([]SceneElement, []SceneLink) {
	var elems []SceneElement
	var links []SceneLink
	lineX0 := baseX + ln.xOffset
	baseY := y + ln.baselineOff
	textVAlign := strings.ToLower(strings.TrimSpace(p.TextAlign))
	for _, bx := range ln.barTabs {
		elems = append(elems, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path:    docxLinePath(baseX+bx, y, baseX+bx, y+ln.height),
				Stroke:  &SceneStroke{Paint: SolidScenePaint(gfxgo.Black), Width: 0.5, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter},
				Matrix:  gfxgo.Identity(),
				Opacity: 1,
			},
		})
	}
	effBg := func(r *WordRun) *gfxgo.Color {
		if r.Highlight != nil {
			return r.Highlight
		}
		if r.ShadingPaint != nil {
			return nil
		}
		return r.Shading
	}
	canMerge := func(a, b docxLineItemPos) bool {
		if a.item.kind != docxInlineText || b.item.kind != docxInlineText {
			return false
		}
		if len(a.glyphX) > 0 || len(b.glyphX) > 0 {
			return false
		}
		if a.item.isRTL != b.item.isRTL || a.item.bidiLevel != b.item.bidiLevel {
			return false
		}
		gap := b.x - (a.x + a.width)
		sz := math.Max(a.item.fontSize, 8.0)
		if gap < -sz*0.6 || gap > sz*0.45 {
			return false
		}
		ra, rb := a.item.run, b.item.run
		if (ra.FieldInstr != "") != (rb.FieldInstr != "") || ra.FieldInstr != rb.FieldInstr || ra.FieldFormat != rb.FieldFormat {
			return false
		}
		if ra.FontFamily != rb.FontFamily || ra.Lang != rb.Lang || a.item.fontSize != b.item.fontSize || a.item.yShift != b.item.yShift {
			return false
		}
		if ra.Bold != rb.Bold || ra.Italic != rb.Italic || ra.Underline != rb.Underline || ra.UnderlineStyle != rb.UnderlineStyle || ra.Strikeout != rb.Strikeout || ra.DoubleStrike != rb.DoubleStrike || ra.EmphasisMark != rb.EmphasisMark {
			return false
		}
		if ra.Shadow != rb.Shadow || ra.Outline != rb.Outline || ra.Emboss != rb.Emboss || ra.Imprint != rb.Imprint || ra.EastAsianVert != rb.EastAsianVert || ra.EastAsianCombine || rb.EastAsianCombine {
			return false
		}
		if ra.CharSpacing != rb.CharSpacing || ra.CharScaleX != rb.CharScaleX || ra.Kern != rb.Kern || ra.FitText != rb.FitText || ra.FitTextID != rb.FitTextID || !equalOpenTypeFeatures(ra.OpenType, rb.OpenType) {
			return false
		}
		if docxEffectiveColor(ra.Color) != docxEffectiveColor(rb.Color) || ra.LinkURI != rb.LinkURI {
			return false
		}
		if (ra.Border == nil) != (rb.Border == nil) || (ra.Fill == nil) != (rb.Fill == nil) || (ra.Stroke == nil) != (rb.Stroke == nil) || (ra.ShadingPaint == nil) != (rb.ShadingPaint == nil) {
			return false
		}
		bga, bgb := effBg(ra), effBg(rb)
		if (bga == nil) != (bgb == nil) {
			return false
		}
		if bga != nil && bgb != nil && *bga != *bgb {
			return false
		}
		if (ra.UnderlineColor == nil) != (rb.UnderlineColor == nil) {
			return false
		}
		if ra.UnderlineColor != nil && rb.UnderlineColor != nil && *ra.UnderlineColor != *rb.UnderlineColor {
			return false
		}
		return true
	}
	lastTabActive := false
	lastTabStartX := 0.0
	lastTabAlign := ""
	lastTabLeader := ""
	lastLeaderIdx := -1
	lastLeaderFontSize := docxDefaultFontSize
	lastLeaderColor := gfxgo.Black
	i := 0
	for i < len(ln.items) {
		cur := ln.items[i]
		switch cur.item.kind {
		case docxInlineTab, docxInlinePTab:
			lx0 := lineX0 + cur.x
			lx1 := lx0 + cur.width
			lastTabActive = true
			lastTabStartX = lx0
			lastTabAlign = cur.item.tabAlign
			lastTabLeader = cur.item.tabLeader
			lastLeaderFontSize = cur.item.fontSize
			lastLeaderColor = docxEffectiveColor(cur.item.run.Color)
			lastLeaderIdx = -1
			if cur.item.tabLeader != "" && cur.item.tabLeader != "none" && cur.width > 2.0 {
				leaderElems := docxBuildTabLeaderElements(e.fonts, cur.item.tabLeader, lx0, lx1, baseY, lastLeaderFontSize, lastLeaderColor)
				if len(leaderElems) > 0 {
					lastLeaderIdx = len(elems)
					elems = append(elems, leaderElems...)
				}
			}
			i++
		case docxInlineText:
			r := cur.item.run
			if r.EastAsianCombine {
				tBaseY := baseY + cur.item.yShift
				rs := []rune(cur.item.text)
				half := (len(rs) + 1) / 2
				topTxt := string(rs[:half])
				botTxt := string(rs[half:])
				subSz := math.Max(cur.item.fontSize*0.52, 4.0)
				cx := lineX0 + cur.x
				clr := docxEffectiveColor(r.Color)
				openBr, closeBr := "", ""
				switch r.EastAsianCombineBrackets {
				case "round":
					openBr, closeBr = "(", ")"
				case "square":
					openBr, closeBr = "[", "]"
				case "angle":
					openBr, closeBr = "<", ">"
				case "curly":
					openBr, closeBr = "{", "}"
				}
				if openBr != "" {
					bst := buildSceneText(e.fonts, cx, tBaseY-cur.item.ascent, cur.item.fontSize, r.FontFamily, r.Bold, r.Italic, clr, openBr)
					bst.Baseline = tBaseY
					elems = append(elems, SceneElement{Kind: SceneElementText, Text: bst})
					cx += bst.Width
				}
				sAsc, sDesc, _ := e.fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, subSz)
				topBase := tBaseY - cur.item.ascent*0.42
				botBase := tBaseY + sDesc*0.2
				topW := 0.0
				if topTxt != "" {
					tst := buildSceneText(e.fonts, cx, topBase-sAsc, subSz, r.FontFamily, r.Bold, r.Italic, clr, topTxt)
					tst.Baseline = topBase
					tst.Lang = r.Lang
					topW = tst.Width
					elems = append(elems, SceneElement{Kind: SceneElementText, Text: tst})
				}
				botW := 0.0
				if botTxt != "" {
					bst := buildSceneText(e.fonts, cx, botBase-sAsc, subSz, r.FontFamily, r.Bold, r.Italic, clr, botTxt)
					bst.Baseline = botBase
					bst.Lang = r.Lang
					botW = bst.Width
					elems = append(elems, SceneElement{Kind: SceneElementText, Text: bst})
				}
				cx += math.Max(topW, botW)
				if closeBr != "" {
					cst := buildSceneText(e.fonts, cx, tBaseY-cur.item.ascent, cur.item.fontSize, r.FontFamily, r.Bold, r.Italic, clr, closeBr)
					cst.Baseline = tBaseY
					elems = append(elems, SceneElement{Kind: SceneElementText, Text: cst})
				}
				lastTabActive = false
				i++
				continue
			}
			j := i + 1
			for j < len(ln.items) && canMerge(ln.items[j-1], ln.items[j]) {
				j++
			}
			scaleX := r.CharScaleX
			if scaleX <= 0 {
				scaleX = 1.0
			}
			totalBytes := 0
			totalGlyphs := 0
			for k := i; k < j; k++ {
				totalBytes += len(ln.items[k].item.text)
				totalGlyphs += len(ln.items[k].item.glyphs)
			}
			var sb strings.Builder
			sb.Grow(totalBytes)
			glyphs := make([]SceneGlyph, 0, totalGlyphs)
			startX := cur.x
			endX := ln.items[j-1].x + ln.items[j-1].width
			stSpacingAcc := 0.0
			stSeenBase := false
			for k := i; k < j; k++ {
				itPos := ln.items[k]
				sb.WriteString(itPos.item.text)
				relOff := itPos.x - startX
				tokSpacingAcc := 0.0
				tokSeenBase := false
				for gi, pg := range itPos.item.glyphs {
					isMark := pg.Advance == 0 && isCombiningMarkRune(pg.Rune)
					if !isMark {
						if tokSeenBase {
							tokSpacingAcc += r.CharSpacing
						}
						tokSeenBase = true
						if stSeenBase {
							stSpacingAcc += r.CharSpacing
						}
						stSeenBase = true
					}
					sg := buildSceneGlyph(e.fonts, pg, 0, itPos.item.run.FontFamily, itPos.item.run.Bold, itPos.item.run.Italic)
					visX := relOff + pg.X*scaleX + tokSpacingAcc
					if gi < len(itPos.glyphX) {
						visX = relOff + itPos.glyphX[gi]
					}
					sg.X = (visX - stSpacingAcc) / scaleX
					glyphs = append(glyphs, sg)
				}
			}
			tBaseY := baseY + cur.item.yShift
			contentTop := y + ln.baselineOff - ln.ascent
			contentH := ln.ascent + ln.descent
			contentBot := y + ln.baselineOff + ln.descent
			switch textVAlign {
			case "top":
				tBaseY = contentTop + cur.item.ascent + cur.item.yShift
			case "center":
				tBaseY = contentTop + (contentH-(cur.item.ascent+cur.item.descent))*0.5 + cur.item.ascent + cur.item.yShift
			case "bottom":
				tBaseY = contentBot - cur.item.descent + cur.item.yShift
			}
			tY := tBaseY - cur.item.ascent
			tH := cur.item.ascent + cur.item.descent
			tW := math.Max(endX-startX, 0)
			if r.Highlight == nil && r.ShadingPaint != nil && tW > 0 && tH > 0 {
				elems = append(elems, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path:     docxRectPath(gfxgo.RectXYWH(lineX0+startX, tY, tW, tH)),
						Fill:     *r.ShadingPaint,
						FillRule: gfxgo.FillNonZero,
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					},
				})
			}
			stFill := r.Fill
			stStroke := r.Stroke
			stEffects := r.Effects
			effClr := docxEffectiveColor(r.Color)
			if r.Outline && stFill == nil && stStroke == nil {
				stFill = &ScenePaint{Kind: ScenePaintSolid, Color: gfxgo.Color{R: 1, G: 1, B: 1, A: 0}}
				stStroke = &SceneStroke{Paint: SolidScenePaint(effClr), Width: math.Max(0.4, cur.item.fontSize*0.04), Cap: gfxgo.CapRound, Join: gfxgo.JoinRound}
			}
			if r.Shadow && stEffects == nil {
				stEffects = &SceneEffects{OuterShadow: &SceneEffect{Blur: 1.0, Dist: math.Max(0.8, cur.item.fontSize*0.06), Dir: 45, Color: gfxgo.Color{R: 0, G: 0, B: 0, A: 0.35}, ScaleX: 1, ScaleY: 1}}
			}
			st := &SceneText{
				X:              lineX0 + startX,
				Y:              tY,
				Width:          tW,
				Height:         tH,
				FontSize:       cur.item.fontSize,
				Baseline:       tBaseY,
				FontFamily:     r.FontFamily,
				Lang:           r.Lang,
				Bold:           r.Bold,
				Italic:         r.Italic,
				Underline:      r.Underline,
				UnderlineStyle: r.UnderlineStyle,
				UnderlineColor: r.UnderlineColor,
				Strikeout:      r.Strikeout,
				DoubleStrike:   r.DoubleStrike,
				EmphasisMark:   r.EmphasisMark,
				CharSpacing:    r.CharSpacing,
				CharScaleX:     r.CharScaleX,
				Emboss:         r.Emboss,
				Imprint:        r.Imprint,
				OpenType:       cloneOpenTypeFeaturesPtr(e.effectiveRunOpenType(r, r.SmallCaps && e.runSupportsNativeSmallCaps(r))),
				Color:          effClr,
				Background:     effBg(r),
				Fill:           stFill,
				Stroke:         stStroke,
				Effects:        stEffects,
				Text:           sb.String(),
				Glyphs:         glyphs,
				Matrix:         gfxgo.Identity(),
				LinkURI:        r.LinkURI,
				TableID:        tableID,
				TableRow:       tableRow,
				TableCol:       tableCol,
			}
			elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
			if r.FieldInstr != "" && e.curPage != nil {
				rec := docxDynamicTextRec{
					fieldInstr:    r.FieldInstr,
					fieldFmt:      r.FieldFormat,
					lineAvailL:    lineX0,
					lineAvailR:    lineX0 + ln.availW,
					lineAlign:     strings.ToLower(p.Align),
					refY:          y,
					leaderElemIdx: -1,
				}
				if lastTabActive && (lastTabAlign == "right" || lastTabAlign == "center") {
					rec.hasTabAnchor = true
					rec.tabStartX = lastTabStartX
					if lastTabAlign == "right" {
						rec.tabTargetX = lineX0 + endX
					} else {
						rec.tabTargetX = lineX0 + startX + tW*0.5
					}
					rec.tabAlign = lastTabAlign
					rec.tabLeader = lastTabLeader
					rec.leaderFontSize = lastLeaderFontSize
					rec.leaderColor = lastLeaderColor
					if lastLeaderIdx >= 0 && lastLeaderIdx < len(elems) {
						if elems[lastLeaderIdx].Kind == SceneElementText {
							rec.leaderText = elems[lastLeaderIdx].Text
						} else if elems[lastLeaderIdx].Kind == SceneElementPath {
							rec.leaderPath = elems[lastLeaderIdx].Path
						}
						if !e.inConstrained && tableID == "" {
							rec.leaderElemIdx = len(e.curPage.bodyElements) + lastLeaderIdx
						}
					}
				}
				e.registerDynamicText(e.curPage, st, rec)
			}
			lastTabActive = false
			if e.curPage != nil && !e.inConstrained {
				rm := strings.ToLower(strings.TrimSpace(e.doc.RevisionMode))
				if rm == "all" || rm == "simple" {
					hasRev := r.Revision != nil || r.FormatRevision != nil || p.Revision != nil
					if !hasRev && rm == "simple" {
						for ri := range p.Runs {
							if p.Runs[ri].Revision != nil || p.Runs[ri].FormatRevision != nil {
								hasRev = true
								break
							}
						}
					}
					if hasRev {
						e.curPage.revBars = append(e.curPage.revBars, [2]float64{y, y + ln.height})
					}
				}
				if e.doc.ShowComments {
					var cids []int
					if len(r.CommentIDs) > 0 {
						cids = r.CommentIDs
					} else if len(p.CommentIDs) > 0 {
						cids = p.CommentIDs
					}
					for _, cid := range cids {
						if cid < 0 {
							continue
						}
						if e.curPage.commentAnchors == nil {
							e.curPage.commentAnchors = make(map[int]gfxgo.Point)
						}
						if _, exists := e.curPage.commentAnchors[cid]; !exists {
							e.curPage.commentAnchors[cid] = gfxgo.Pt(st.X+st.Width, y+ln.height*0.5)
							e.curPage.commentOrder = append(e.curPage.commentOrder, cid)
						}
					}
				}
			}
			if r.Border != nil && tW > 0 && tH > 0 {
				elems = append(elems, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path:    docxRectPath(gfxgo.RectXYWH(st.X, st.Y, tW, tH)),
						Stroke:  r.Border,
						Matrix:  gfxgo.Identity(),
						Opacity: 1,
					},
				})
			}
			if r.LinkURI != "" && tW > 0 && tH > 0 {
				links = append(links, SceneLink{
					Bounds: gfxgo.RectXYWH(st.X, st.Y, tW, tH),
					URI:    r.LinkURI,
				})
			}
			i = j
		case docxInlineMath:
			m := cur.item.run.Math
			if m != nil && m.node != nil {
				mx := lineX0 + cur.x
				me, _, _, _ := renderOMMLToSceneWithProps(m.node, e.fonts, mx, baseY, cur.item.fontSize, docxEffectiveColor(cur.item.run.Color), ln.availW, e.doc.MathProperties)
				elems = append(elems, me...)
			}
			i++
		case docxInlineRuby:
			rb := cur.item.run.Ruby
			if rb != nil {
				rx := lineX0 + cur.x
				baseSz := cur.item.fontSize
				rtSz := rb.FontSize
				if rtSz <= 0 {
					rtSz = math.Max(baseSz*0.5, 5.0)
				}
				baseW, rtW := 0.0, 0.0
				for _, br := range rb.Base {
					bs := br.FontSize
					if bs <= 0 {
						bs = baseSz
					}
					baseW += e.fonts.measureText(br.FontFamily, br.Bold, br.Italic, bs, br.Text)
				}
				for _, rr := range rb.RT {
					rs := rr.FontSize
					if rs <= 0 {
						rs = rtSz
					}
					rtW += e.fonts.measureText(rr.FontFamily, rr.Bold, rr.Italic, rs, rr.Text)
				}
				emitRubyRuns := func(runs []WordRun, defSz, targetBaseY, totalW, boxW float64, align string) {
					al := strings.ToLower(strings.TrimSpace(align))
					if (al == "distributeletter" || al == "distributespace") && boxW > totalW+0.5 {
						totalRunes := 0
						for _, rr := range runs {
							totalRunes += len([]rune(rr.Text))
						}
						if totalRunes > 0 {
							var xCur, step float64
							if al == "distributeletter" {
								if totalRunes == 1 {
									xCur = rx + (boxW-totalW)*0.5
								} else {
									xCur = rx
									step = (boxW - totalW) / float64(totalRunes-1)
								}
							} else {
								g := (boxW - totalW) / float64(2*totalRunes)
								xCur = rx + g
								step = 2.0 * g
							}
							for _, rr := range runs {
								if rr.Text == "" {
									continue
								}
								rs := rr.FontSize
								if rs <= 0 {
									rs = defSz
								}
								asc, desc, _ := e.fonts.lineMetrics(rr.FontFamily, rr.Bold, rr.Italic, rs)
								st := buildSceneText(e.fonts, xCur, targetBaseY-asc, rs, rr.FontFamily, rr.Bold, rr.Italic, docxEffectiveColor(rr.Color), rr.Text)
								st.Baseline = targetBaseY
								st.Underline = rr.Underline
								st.UnderlineStyle = rr.UnderlineStyle
								st.UnderlineColor = rr.UnderlineColor
								st.Strikeout = rr.Strikeout
								st.DoubleStrike = rr.DoubleStrike
								st.EmphasisMark = rr.EmphasisMark
								st.TableID, st.TableRow, st.TableCol = tableID, tableRow, tableCol
								if len(st.Glyphs) > 0 && step > 0 {
									relX := 0.0
									for gi := range st.Glyphs {
										st.Glyphs[gi].X = relX
										relX += st.Glyphs[gi].Advance + step
									}
									st.Width = math.Max(0, relX-step)
								}
								if bg := effBg(&rr); bg != nil && st.Width > 0 {
									c := *bg
									if c.A == 0 {
										c.A = 1
									}
									elems = append(elems, SceneElement{
										Kind: SceneElementPath,
										Path: &ScenePath{Path: docxRectPath(gfxgo.RectXYWH(xCur, targetBaseY-asc, st.Width, asc+desc)), Fill: SolidScenePaint(c), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
									})
								}
								elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
								xCur += st.Width + step
							}
							return
						}
					}
					xCur := rx + math.Max(0, (boxW-totalW)*0.5)
					if al == "left" {
						xCur = rx
					} else if al == "right" {
						xCur = rx + math.Max(0, boxW-totalW)
					}
					for _, rr := range runs {
						rs := rr.FontSize
						if rs <= 0 {
							rs = defSz
						}
						rAsc, rDesc, _ := e.fonts.lineMetrics(rr.FontFamily, rr.Bold, rr.Italic, rs)
						st := buildSceneText(e.fonts, xCur, targetBaseY-rAsc, rs, rr.FontFamily, rr.Bold, rr.Italic, docxEffectiveColor(rr.Color), rr.Text)
						st.Baseline = targetBaseY
						st.Underline = rr.Underline
						st.UnderlineStyle = rr.UnderlineStyle
						st.UnderlineColor = rr.UnderlineColor
						st.Strikeout = rr.Strikeout
						st.DoubleStrike = rr.DoubleStrike
						st.EmphasisMark = rr.EmphasisMark
						st.TableID, st.TableRow, st.TableCol = tableID, tableRow, tableCol
						if bg := effBg(&rr); bg != nil && st.Width > 0 {
							c := *bg
							if c.A == 0 {
								c.A = 1
							}
							elems = append(elems, SceneElement{
								Kind: SceneElementPath,
								Path: &ScenePath{Path: docxRectPath(gfxgo.RectXYWH(xCur, targetBaseY-rAsc, st.Width, rAsc+rDesc)), Fill: SolidScenePaint(c), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
							})
						}
						elems = append(elems, SceneElement{Kind: SceneElementText, Text: st})
						if rr.FieldInstr != "" && e.curPage != nil {
							e.registerDynamicText(e.curPage, st, docxDynamicTextRec{fieldInstr: rr.FieldInstr, fieldFmt: rr.FieldFormat, leaderElemIdx: -1})
						}
						xCur += st.Width
					}
				}
				baseAlign := "center"
				if rtW > baseW+0.5 && (strings.EqualFold(rb.Align, "distributeLetter") || strings.EqualFold(rb.Align, "distributeSpace")) {
					baseAlign = rb.Align
				}
				emitRubyRuns(rb.Base, baseSz, baseY, baseW, cur.width, baseAlign)
				bAsc, _, _ := e.fonts.lineMetrics(cur.item.run.FontFamily, cur.item.run.Bold, cur.item.run.Italic, baseSz)
				raise := rb.Raise
				if raise <= 0 {
					raise = bAsc + 1.0
				}
				rtBaseY := baseY - raise
				emitRubyRuns(rb.RT, rtSz, rtBaseY, rtW, cur.width, rb.Align)
			}
			i++
		case docxInlineImage:
			im := cur.item.run.Image
			ix := lineX0 + cur.x
			iy := baseY - cur.item.height
			elems = append(elems, e.buildImageElementsEx(im, ix, iy, cur.item.width, cur.item.height)...)
			imgLink := cur.item.run.LinkURI
			if imgLink == "" && im != nil && im.Anchor != nil {
				imgLink = im.Anchor.LinkURI
			}
			if imgLink != "" {
				links = append(links, SceneLink{Bounds: gfxgo.RectXYWH(ix, iy, cur.item.width, cur.item.height), URI: imgLink})
			}
			i++
		case docxInlineShape:
			sh := cur.item.run.Shape
			sx := lineX0 + cur.x
			sy := baseY - cur.item.height
			se, sl := e.buildShapeElementsEx(sh, sx, sy)
			elems = append(elems, se...)
			links = append(links, sl...)
			shLink := cur.item.run.LinkURI
			if shLink == "" && sh != nil && sh.Anchor != nil {
				shLink = sh.Anchor.LinkURI
			}
			if shLink != "" {
				links = append(links, SceneLink{Bounds: gfxgo.RectXYWH(sx, sy, cur.item.width, cur.item.height), URI: shLink})
			}
			i++
		case docxInlineChart:
			ch := cur.item.run.Chart
			cx := lineX0 + cur.x
			cy := baseY - cur.item.height
			elems = append(elems, e.buildChartElements(ch, cx, cy, cur.item.width, cur.item.height)...)
			chLink := cur.item.run.LinkURI
			if chLink == "" && ch != nil && ch.Anchor != nil {
				chLink = ch.Anchor.LinkURI
			}
			if chLink != "" {
				links = append(links, SceneLink{Bounds: gfxgo.RectXYWH(cx, cy, cur.item.width, cur.item.height), URI: chLink})
			}
			i++
		case docxInlineSmartArt:
			sa := cur.item.run.SmartArt
			sx := lineX0 + cur.x
			sy := baseY - cur.item.height
			elems = append(elems, e.buildSmartArtElements(sa, sx, sy, cur.item.width, cur.item.height)...)
			saLink := cur.item.run.LinkURI
			if saLink == "" && sa != nil && sa.Anchor != nil {
				saLink = sa.Anchor.LinkURI
			}
			if saLink != "" {
				links = append(links, SceneLink{Bounds: gfxgo.RectXYWH(sx, sy, cur.item.width, cur.item.height), URI: saLink})
			}
			i++
		case docxInlineVML:
			v := cur.item.run.VML
			vx := lineX0 + cur.x
			vy := baseY - cur.item.height
			ve, hints := e.buildVMLElements(v, cur.item.width, cur.item.height)
			minX, minY := 0.0, 0.0
			if len(hints) > 0 {
				minX, minY = hints[0].Bounds.Min.X, hints[0].Bounds.Min.Y
			}
			elems = append(elems, e.translateElementsForPage(e.curPage, ve, vx-minX, vy-minY, false)...)
			i++
		case docxInlineEQ:
			r := cur.item.run
			eqX := lineX0 + cur.x
			eqElems := docxRenderEQFieldElements(r.FieldInstr, e.fonts, r.FontFamily, cur.item.fontSize, r.Bold, r.Italic, docxEffectiveColor(r.Color), eqX, baseY+cur.item.yShift)
			elems = append(elems, eqElems...)
			i++
		default:
			i++
		}
	}
	return elems, links
}

// measureCellAutoFitWidths 使用真实字体、字号、粗斜体、内联对象与嵌套表估算单个单元格的AutoFit最小与最大偏好宽度（中文按单字可折行）
// 入参: cell 表格单元格指针
// 返回: float64 最小偏好宽度, float64 最大自然宽度
func (e *docxLayoutEngine) measureCellAutoFitWidths(cell *WordTableCell) (float64, float64) {
	if cell == nil {
		return 0, 0
	}
	if cached, ok := e.cellAutoFitCache[cell]; ok {
		return cached[0], cached[1]
	}
	_, padR, _, padL := docxCellEffectivePadding(*cell)
	minW, maxW := 0.0, 0.0
	revMode := ""
	if e.doc != nil {
		revMode = e.doc.RevisionMode
	}
	var measureRuns func(runs []WordRun, noWrap bool, curLine *float64, bestMax, bestMin *float64)
	measureRuns = func(runs []WordRun, noWrap bool, curLine *float64, bestMax, bestMin *float64) {
		for ri := range runs {
			r := &runs[ri]
			if !docxRunVisible(*r, revMode) {
				continue
			}
			if r.SDT != nil {
				measureRuns(r.SDT.Runs, noWrap, curLine, bestMax, bestMin)
				continue
			}
			if r.Break || r.PageBreak || r.ColumnBreak {
				if *curLine > *bestMax {
					*bestMax = *curLine
				}
				if noWrap && *curLine > *bestMin {
					*bestMin = *curLine
				}
				*curLine = 0
				continue
			}
			if r.Image != nil && r.Image.Inline && (r.Image.Anchor == nil || !r.Image.Anchor.Hidden) {
				w := r.Image.Width
				if w <= 0 {
					w = 72
				}
				*curLine += w
				if w > *bestMin {
					*bestMin = w
				}
				continue
			}
			if r.Shape != nil && r.Shape.Inline && (r.Shape.Anchor == nil || !r.Shape.Anchor.Hidden) {
				w := r.Shape.Width
				if w <= 0 {
					w = 72
				}
				*curLine += w
				if w > *bestMin {
					*bestMin = w
				}
				continue
			}
			if r.Chart != nil && r.Chart.Inline && (r.Chart.Anchor == nil || !r.Chart.Anchor.Hidden) {
				w := r.Chart.Width
				if w <= 0 {
					w = 180
				}
				*curLine += w
				if w > *bestMin {
					*bestMin = w
				}
				continue
			}
			if r.SmartArt != nil && r.SmartArt.Inline && (r.SmartArt.Anchor == nil || !r.SmartArt.Anchor.Hidden) {
				w := r.SmartArt.Width
				if w <= 0 {
					w = 180
				}
				*curLine += w
				if w > *bestMin {
					*bestMin = w
				}
				continue
			}
			if r.Math != nil {
				docxEnsureMathNode(r.Math)
				if r.Math.node != nil {
					sz := r.FontSize
					if sz <= 0 {
						sz = docxDefaultFontSize
					}
					mw, _, _ := measureOMMLWithProps(r.Math.node, e.fonts, sz, docxEffectiveColor(r.Color), e.doc.MathProperties)
					*curLine += mw
					if mw > *bestMin {
						*bestMin = mw
					}
				}
				continue
			}
			if r.Text == "" {
				continue
			}
			sz := r.FontSize
			if sz <= 0 {
				sz = docxDefaultFontSize
			}
			txt := r.Text
			if r.FieldInstr != "" {
				txt = e.estimateDynamicFieldText(txt, r.FieldInstr)
			}
			if r.Caps {
				txt = strings.ToUpper(txt)
			}
			toks := splitLineBreakTokens(txt)
			for _, tok := range toks {
				if tok == "\r" {
					continue
				}
				if tok == "\n" || tok == "\r\n" {
					if *curLine > *bestMax {
						*bestMax = *curLine
					}
					if noWrap && *curLine > *bestMin {
						*bestMin = *curLine
					}
					*curLine = 0
					continue
				}
				tw := e.measureRunTokenWidth(r, sz, tok)
				*curLine += tw
				if !noWrap && strings.TrimSpace(tok) != "" {
					r0, rsz := utf8.DecodeRuneInString(tok)
					if rsz == len(tok) && isCJKRune(r0) {
						if tw > *bestMin {
							*bestMin = tw
						}
					} else if rsz < len(tok) && containsCJKRune(tok) {
						for off := 0; off < len(tok); {
							_, csz := utf8.DecodeRuneInString(tok[off:])
							cw := e.measureRunTokenWidth(r, sz, tok[off:off+csz])
							if cw > *bestMin {
								*bestMin = cw
							}
							off += csz
						}
					} else if tw > *bestMin {
						*bestMin = tw
					}
				}
			}
		}
	}
	for _, blk := range docxFlattenBlocks(cell.Blocks) {
		if blk.Kind == "paragraph" && blk.Paragraph != nil {
			p := blk.Paragraph
			curLine := 0.0
			if p.ListLabel != "" {
				lr := WordRun{FontFamily: "Calibri", FontSize: docxDefaultFontSize}
				if p.ListLabelRun != nil {
					lr = *p.ListLabelRun
				}
				sz := lr.FontSize
				if sz <= 0 {
					sz = docxDefaultFontSize
				}
				curLine += e.measureRunTokenWidth(&lr, sz, p.ListLabel+" ")
			}
			pMax, pMin := 0.0, 0.0
			measureRuns(p.Runs, cell.NoWrap, &curLine, &pMax, &pMin)
			if curLine > pMax {
				pMax = curLine
			}
			if cell.NoWrap && curLine > pMin {
				pMin = curLine
			}
			ind := math.Max(0, p.IndentLeft) + math.Max(0, p.IndentRight)
			if pMax+ind > maxW {
				maxW = pMax + ind
			}
			if pMin+ind > minW {
				minW = pMin + ind
			}
		} else if blk.Kind == "table" && blk.Table != nil {
			subCols := e.resolveTableColWidths(blk.Table, 400.0)
			subSum := 0.0
			for _, w := range subCols {
				subSum += w
			}
			if subSum > maxW {
				maxW = subSum
			}
			if subSum*0.5 > minW {
				minW = subSum * 0.5
			}
		}
	}
	resMin := minW + padL + padR + 2.0
	resMax := maxW + padL + padR + 4.0
	if e.cellAutoFitCache == nil {
		e.cellAutoFitCache = make(map[*WordTableCell][2]float64, 32)
	}
	e.cellAutoFitCache[cell] = [2]float64{resMin, resMax}
	return resMin, resMax
}

// resolveTableColWidths 计算表格固定、百分比或真实AutoFit内容自适应列宽（支持gridSpan合并分配、中文单字折行与tblW拉伸）
// 入参: tbl 表格指针, availW 容器可用宽度
// 返回: []float64 最终列宽切片（单位pt）
func (e *docxLayoutEngine) resolveTableColWidths(tbl *WordTable, availW float64) []float64 {
	cacheKey := docxTableWidthKey{tbl: tbl, availW: int64(math.Round(availW * 100))}
	if cached, ok := e.tableColWidthCache[cacheKey]; ok {
		return cached
	}
	widths := e.computeTableColWidths(tbl, availW)
	if e.tableColWidthCache == nil {
		e.tableColWidthCache = make(map[docxTableWidthKey][]float64, 8)
	}
	e.tableColWidthCache[cacheKey] = widths
	return widths
}

// computeTableColWidths 执行三阶段表格列宽求解（固定dxa列先占 -> 百分比pct列按表总宽分配 -> AutoFit列瓜分余量）并保留显式超宽表格真实宽度
// 入参: tbl 表格指针, availW 容器可用宽度
// 返回: []float64 最终列宽切片（单位pt）
func (e *docxLayoutEngine) computeTableColWidths(tbl *WordTable, availW float64) []float64 {
	numCols := len(tbl.ColWidths)
	for _, row := range tbl.Rows {
		c := row.GridBefore
		for _, cell := range row.Cells {
			c += max(cell.ColSpan, 1)
		}
		c += row.GridAfter
		if c > numCols {
			numCols = c
		}
	}
	if numCols == 0 {
		return nil
	}
	hasTargetW := false
	explicitOverwide := false
	targetTotalW := availW
	if tbl.WidthType == "pct" && tbl.Width > 0 {
		targetTotalW = availW * tbl.Width
		hasTargetW = true
		if tbl.Width > 1.0 {
			explicitOverwide = true
		}
	} else if tbl.WidthType == "dxa" && tbl.Width > 0 {
		targetTotalW = tbl.Width
		hasTargetW = true
		if tbl.Width > availW {
			explicitOverwide = true
		}
	}
	pctWidths := make([]float64, numCols)
	for _, row := range tbl.Rows {
		col := row.GridBefore
		for _, cell := range row.Cells {
			span := max(cell.ColSpan, 1)
			if span == 1 && col < numCols && cell.WidthPct > pctWidths[col] {
				pctWidths[col] = cell.WidthPct
			}
			col += span
		}
	}
	for _, row := range tbl.Rows {
		col := row.GridBefore
		for _, cell := range row.Cells {
			span := max(cell.ColSpan, 1)
			if span > 1 && cell.WidthPct > 0 && col < numCols {
				endC := min(col+span, numCols)
				knownSum := 0.0
				missCnt := 0
				for k := col; k < endC; k++ {
					if pctWidths[k] > 0 {
						knownSum += pctWidths[k]
					} else {
						missCnt++
					}
				}
				if missCnt > 0 && cell.WidthPct > knownSum {
					each := (cell.WidthPct - knownSum) / float64(missCnt)
					for k := col; k < endC; k++ {
						if pctWidths[k] <= 0 {
							pctWidths[k] = each
						}
					}
				}
			}
			col += span
		}
	}
	dxaWidths := make([]float64, numCols)
	hasCellDxa := false
	for _, row := range tbl.Rows {
		col := row.GridBefore
		for _, cell := range row.Cells {
			span := max(cell.ColSpan, 1)
			if span == 1 && col < numCols && pctWidths[col] <= 0 && cell.Width > dxaWidths[col] {
				dxaWidths[col] = cell.Width
				hasCellDxa = true
			}
			col += span
		}
	}
	for _, row := range tbl.Rows {
		col := row.GridBefore
		for _, cell := range row.Cells {
			span := max(cell.ColSpan, 1)
			if span > 1 && cell.Width > 0 && cell.WidthPct <= 0 && col < numCols {
				endC := min(col+span, numCols)
				sumSpan := 0.0
				missCnt := 0
				for k := col; k < endC; k++ {
					if dxaWidths[k] > 0 {
						sumSpan += dxaWidths[k]
					} else if pctWidths[k] <= 0 {
						missCnt++
					}
				}
				if cell.Width > sumSpan && missCnt > 0 {
					each := (cell.Width - sumSpan) / float64(missCnt)
					for k := col; k < endC; k++ {
						if dxaWidths[k] <= 0 && pctWidths[k] <= 0 {
							dxaWidths[k] = each
							hasCellDxa = true
						}
					}
				}
			}
			col += span
		}
	}
	hasPct := false
	for i := 0; i < numCols; i++ {
		if pctWidths[i] > 0 {
			hasPct = true
			break
		}
	}
	if !hasCellDxa && !hasPct {
		for i := 0; i < len(tbl.ColWidths) && i < numCols; i++ {
			if tbl.ColWidths[i] > 0 {
				dxaWidths[i] = tbl.ColWidths[i]
			}
		}
	}
	colKind := make([]uint8, numCols)
	widths := make([]float64, numCols)
	fixedCount, pctCount, autoCount := 0, 0, 0
	fixedSum := 0.0
	for i := 0; i < numCols; i++ {
		if dxaWidths[i] > 0 && pctWidths[i] <= 0 {
			colKind[i] = 1
			widths[i] = dxaWidths[i]
			fixedSum += dxaWidths[i]
			fixedCount++
		} else if pctWidths[i] > 0 {
			colKind[i] = 2
			pctCount++
		} else {
			colKind[i] = 3
			autoCount++
		}
	}
	if fixedCount == numCols && tbl.LayoutFixed && fixedSum > availW {
		explicitOverwide = true
	}
	pctBaseW := targetTotalW
	if pctCount > 0 {
		sumPct := 0.0
		for i := 0; i < numCols; i++ {
			if colKind[i] == 2 {
				sumPct += pctWidths[i]
			}
		}
		denom := 1.0
		if fixedCount == 0 && autoCount == 0 {
			if hasTargetW || sumPct > 1.0 {
				if sumPct > 0 {
					denom = sumPct
				}
			}
		}
		for i := 0; i < numCols; i++ {
			if colKind[i] == 2 {
				widths[i] = pctBaseW * (pctWidths[i] / denom)
			}
		}
	}
	pctSum := 0.0
	for i := 0; i < numCols; i++ {
		if colKind[i] == 2 {
			pctSum += widths[i]
		}
	}
	if autoCount > 0 || (fixedCount == numCols && !tbl.LayoutFixed) {
		minPref := make([]float64, numCols)
		maxPref := make([]float64, numCols)
		for ri := range tbl.Rows {
			row := &tbl.Rows[ri]
			col := row.GridBefore
			for ci := range row.Cells {
				cell := &row.Cells[ci]
				span := max(cell.ColSpan, 1)
				if span == 1 && col < numCols && !cell.VMergeContinue {
					cMin, cMax := e.measureCellAutoFitWidths(cell)
					if cMax > maxPref[col] {
						maxPref[col] = cMax
					}
					if cMin > minPref[col] {
						minPref[col] = cMin
					}
				}
				col += span
			}
		}
		for ri := range tbl.Rows {
			row := &tbl.Rows[ri]
			col := row.GridBefore
			for ci := range row.Cells {
				cell := &row.Cells[ci]
				span := max(cell.ColSpan, 1)
				if span > 1 && col < numCols && !cell.VMergeContinue {
					endC := min(col+span, numCols)
					cMin, cMax := e.measureCellAutoFitWidths(cell)
					sumMin, sumMax := 0.0, 0.0
					for k := col; k < endC; k++ {
						sumMin += minPref[k]
						sumMax += maxPref[k]
					}
					if cMin > sumMin && endC > col {
						add := (cMin - sumMin) / float64(endC-col)
						for k := col; k < endC; k++ {
							minPref[k] += add
						}
					}
					if cMax > sumMax && endC > col {
						add := (cMax - sumMax) / float64(endC-col)
						for k := col; k < endC; k++ {
							maxPref[k] += add
						}
					}
				}
				col += span
			}
		}
		for i := 0; i < numCols; i++ {
			if minPref[i] < 18.0 {
				minPref[i] = 18.0
			}
			if maxPref[i] < 24.0 {
				maxPref[i] = 24.0
			}
			if maxPref[i] < minPref[i] {
				maxPref[i] = minPref[i]
			}
		}
		if autoCount > 0 {
			sumAutoMin, sumAutoMax := 0.0, 0.0
			for i := 0; i < numCols; i++ {
				if colKind[i] == 3 {
					sumAutoMin += minPref[i]
					sumAutoMax += maxPref[i]
				}
			}
			remW := targetTotalW - fixedSum - pctSum
			if remW <= 0 {
				for i := 0; i < numCols; i++ {
					if colKind[i] == 3 {
						widths[i] = minPref[i]
					}
				}
			} else if sumAutoMax <= remW {
				if (hasTargetW || fixedCount > 0 || pctCount > 0) && sumAutoMax > 0 {
					scale := remW / sumAutoMax
					for i := 0; i < numCols; i++ {
						if colKind[i] == 3 {
							widths[i] = maxPref[i] * scale
						}
					}
				} else {
					for i := 0; i < numCols; i++ {
						if colKind[i] == 3 {
							widths[i] = maxPref[i]
						}
					}
				}
			} else if sumAutoMin >= remW && sumAutoMin > 0 {
				scale := remW / sumAutoMin
				for i := 0; i < numCols; i++ {
					if colKind[i] == 3 {
						widths[i] = minPref[i] * scale
					}
				}
			} else {
				extra := remW - sumAutoMin
				flex := sumAutoMax - sumAutoMin
				for i := 0; i < numCols; i++ {
					if colKind[i] == 3 {
						if flex > 0 {
							widths[i] = minPref[i] + extra*((maxPref[i]-minPref[i])/flex)
						} else {
							widths[i] = remW / float64(autoCount)
						}
					}
				}
			}
		} else if fixedCount == numCols && !tbl.LayoutFixed {
			sumW := 0.0
			for i := range widths {
				if widths[i] < minPref[i] {
					widths[i] = minPref[i]
				}
				sumW += widths[i]
			}
			if hasTargetW && sumW > 0 && math.Abs(sumW-targetTotalW) > 1.0 {
				scale := targetTotalW / sumW
				for i := range widths {
					widths[i] *= scale
				}
			} else if !explicitOverwide && sumW > targetTotalW && sumW > 0 {
				scale := targetTotalW / sumW
				for i := range widths {
					widths[i] *= scale
				}
			}
			return widths
		}
	}
	total := 0.0
	for _, w := range widths {
		total += w
	}
	if hasTargetW && fixedCount == numCols && !tbl.LayoutFixed && total > 0 && math.Abs(total-targetTotalW) > 1.0 {
		scale := targetTotalW / total
		for i := range widths {
			widths[i] *= scale
		}
		total = targetTotalW
	}
	if !explicitOverwide && !hasTargetW && !tbl.LayoutFixed && total > availW && total > 0 {
		scale := availW / total
		for i := range widths {
			widths[i] *= scale
		}
	}
	return widths
}

// layoutConstrainedBlocks 在受限宽度（单元格、文本框或页眉页脚）内完整排版块列表
// 入参: blocks 块列表, width 容器可用宽度, tableID 所属语义表格标识, tableRow 所属表格行索引, tableCol 所属表格列索引
// 返回: float64 排版后总高度, []SceneElement 场景元素切片, []SceneLink 场景超链接切片, string 首段水平对齐方式
func (e *docxLayoutEngine) layoutConstrainedBlocks(blocks []WordBlock, width float64, tableID string, tableRow, tableCol int) (float64, []SceneElement, []SceneLink, string) {
	return e.layoutConstrainedBlocksEx(blocks, width, tableID, tableRow, tableCol, nil)
}

// layoutConstrainedBlocksEx 在受限宽度容器内完整排版块列表，隔离正文DocGrid并延迟收集非LayoutInCell的表格浮动对象以消除重复绘制副作用
// 入参: blocks 块列表, width 容器可用宽度, tableID 所属语义表格标识, tableRow 所属表格行索引, tableCol 所属表格列索引, deferredOut 延迟页面浮动对象收集切片指针
// 返回: float64 排版后总高度, []SceneElement 场景元素切片, []SceneLink 场景超链接切片, string 首段水平对齐方式
func (e *docxLayoutEngine) layoutConstrainedBlocksEx(blocks []WordBlock, width float64, tableID string, tableRow, tableCol int, deferredOut *[]docxDeferredCellFloat) (float64, []SceneElement, []SceneLink, string) {
	prevConstrained := e.inConstrained
	e.inConstrained = true
	defer func() {
		e.inConstrained = prevConstrained
	}()
	y := 0.0
	prevAfter := 0.0
	prevStyle := ""
	var bgElems []SceneElement
	var bodyElems []SceneElement
	var fgElems []SceneElement
	var links []SceneLink
	var localExcludes []docxFloatExclude
	firstAlign := "left"
	gotAlign := false
	hasBlock := false
	for _, blk := range docxFlattenBlocks(blocks) {
		if blk.Kind == "paragraph" && blk.Paragraph != nil {
			p := blk.Paragraph
			if !gotAlign {
				firstAlign = p.Align
				gotAlign = true
			}
			if !hasBlock {
				y += p.SpaceBefore
			} else if !p.ContextualSpacing || p.StyleID == "" || p.StyleID != prevStyle {
				y += math.Max(prevAfter, p.SpaceBefore)
			}
			hasBlock = true
			if p.MathPara != nil {
				docxEnsureMathNode(p.MathPara)
			}
			if p.MathPara != nil && p.MathPara.node != nil && len(p.Runs) == 0 {
				_, asc, desc := measureOMMLWithProps(p.MathPara.node, e.fonts, docxDefaultFontSize, gfxgo.Black, e.doc.MathProperties)
				me, _, rAsc, rDesc := renderOMMLToSceneWithProps(p.MathPara.node, e.fonts, p.IndentLeft, y+asc+2.0, docxDefaultFontSize, gfxgo.Black, math.Max(12.0, width-p.IndentLeft-p.IndentRight), e.doc.MathProperties)
				bodyElems = append(bodyElems, me...)
				y += math.Max(rAsc+rDesc+4.0, asc+desc+4.0)
				prevAfter = p.SpaceAfter
				prevStyle = p.StyleID
				continue
			}
			floats := docxCollectParagraphFloats(p)
			for _, fo := range floats {
				var anc *WordAnchor
				if fo.image != nil {
					anc = fo.image.Anchor
				} else if fo.shape != nil {
					anc = fo.shape.Anchor
				} else if fo.chart != nil {
					anc = fo.chart.Anchor
				} else if fo.smartArt != nil {
					anc = fo.smartArt.Anchor
				}
				if tableID != "" && anc != nil && !anc.LayoutInCell {
					if deferredOut != nil {
						*deferredOut = append(*deferredOut, docxDeferredCellFloat{fo: fo, relX: 0, relY: y})
					}
					continue
				}
				fe, fl, behind, fBounds, fWrap := e.renderConstrainedFloatEx(fo, width, y, tableID != "")
				if behind {
					bgElems = append(bgElems, fe...)
				} else {
					fgElems = append(fgElems, fe...)
				}
				links = append(links, fl...)
				if fWrap != "" && fWrap != "none" && !fBounds.Empty() {
					dL, dR, dT, dB := docxFloatWrapMargin, docxFloatWrapMargin, docxFloatWrapMargin, docxFloatWrapMargin
					wt := ""
					var poly []gfxgo.Point
					if anc != nil {
						dL, dR, dT, dB = anc.DistLeft, anc.DistRight, anc.DistTop, anc.DistBottom
						wt = anc.WrapText
						poly = anc.WrapPolygon
					}
					localExcludes = append(localExcludes, docxFloatExclude{
						rect: gfxgo.Rect{
							Min: gfxgo.Pt(math.Max(0, fBounds.Min.X-dL), fBounds.Min.Y-dT),
							Max: gfxgo.Pt(math.Min(width, fBounds.Max.X+dR), fBounds.Max.Y+dB),
						},
						wrap:     fWrap,
						wrapText: wt,
						poly:     poly,
						polyBox:  fBounds,
						distL:    dL,
						distR:    dR,
					})
				}
			}
			paraY0 := y
			var barTabs []float64
			for _, ts := range p.TabStops {
				if ts.Align == "bar" {
					barTabs = append(barTabs, ts.Pos)
				}
			}
			pItems := e.tokenizeParagraph(p)
			lines, _ := e.breakParagraphItems(p, pItems, 0, width, y, false, localExcludes, false, barTabs)
			if len(lines) == 0 {
				lines = []docxLineBox{e.buildEmptyLineBox(p, width)}
			}
			for _, ln := range lines {
				if len(localExcludes) > 0 {
					lineMinW := math.Max(e.paragraphBaseFontSize(p), 8.0)
					for _, ip := range ln.items {
						if ip.item.fontSize > lineMinW {
							lineMinW = ip.item.fontSize
						}
					}
					_, pushedY := docxComputeExcludesSpans(localExcludes, 0, width, y, ln.height, lineMinW)
					if pushedY > y {
						y = pushedY
					}
				}
				le, ll := e.emitLineElements(p, ln, 0, y, tableID, tableRow, tableCol)
				bodyElems = append(bodyElems, le...)
				links = append(links, ll...)
				y += ln.height
			}
			if y > paraY0 {
				boxL := p.IndentLeft
				if p.FirstLine < 0 {
					boxL = math.Max(0, boxL+p.FirstLine)
				}
				boxR := math.Max(boxL+8.0, width-p.IndentRight)
				rect := gfxgo.Rect{Min: gfxgo.Pt(boxL, paraY0), Max: gfxgo.Pt(boxR, y)}
				if p.ShadingPaint != nil {
					bgElems = append(bgElems, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: docxRectPath(rect), Fill: *p.ShadingPaint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
					})
				} else if p.Shading != nil {
					bg := *p.Shading
					if bg.A == 0 {
						bg.A = 1
					}
					bgElems = append(bgElems, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: docxRectPath(rect), Fill: SolidScenePaint(bg), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
					})
				}
				bL := rect.Min.X - p.BorderSpace[3]
				bR := rect.Max.X + p.BorderSpace[1]
				bT := rect.Min.Y - p.BorderSpace[0]
				bB := rect.Max.Y + p.BorderSpace[2]
				if p.Borders[0] != nil {
					bodyElems = append(bodyElems, docxEmitBorderElements(bL, bT, bR, bT, p.Borders[0], p.BorderStyles[0])...)
				}
				if p.Borders[1] != nil {
					bodyElems = append(bodyElems, docxEmitBorderElements(bR, bT, bR, bB, p.Borders[1], p.BorderStyles[1])...)
				}
				if p.Borders[2] != nil {
					bodyElems = append(bodyElems, docxEmitBorderElements(bL, bB, bR, bB, p.Borders[2], p.BorderStyles[2])...)
				}
				if p.Borders[3] != nil {
					bodyElems = append(bodyElems, docxEmitBorderElements(bL, bT, bL, bB, p.Borders[3], p.BorderStyles[3])...)
				}
			}
			prevAfter = p.SpaceAfter
			prevStyle = p.StyleID
		} else if blk.Kind == "table" && blk.Table != nil {
			th, te, tl := e.layoutNestedTable(blk.Table, width)
			if hasBlock {
				y += prevAfter
			}
			hasBlock = true
			bodyElems = append(bodyElems, e.translateElementsForPage(e.curPage, te, 0, y, false)...)
			for _, lk := range tl {
				lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X, lk.Bounds.Min.Y+y, lk.Bounds.Width(), lk.Bounds.Height())
				links = append(links, lk)
			}
			y += th
			prevAfter = 0
			prevStyle = ""
		}
	}
	if prevAfter > 0 {
		y += prevAfter
	}
	for _, ex := range localExcludes {
		if ex.rect.Max.Y > y {
			y = ex.rect.Max.Y
		}
	}
	elems := make([]SceneElement, 0, len(bgElems)+len(bodyElems)+len(fgElems))
	elems = append(elems, bgElems...)
	elems = append(elems, bodyElems...)
	elems = append(elems, fgElems...)
	return y, elems, links, firstAlign
}

// renderConstrainedFloatEx 渲染单元格或文本框内部锚定的浮动图文对象（仅在LayoutInCell生效时按单元格约束）并返回包围盒与绕排类型
// 入参: fo 浮动对象包装, width 容器宽度, curY 当前纵坐标, inCell 是否处于表格单元格内
// 返回: []SceneElement 场景元素切片, []SceneLink 场景超链接切片, bool 是否置于文字下方, gfxgo.Rect 对象包围盒, string 绕排类型
func (e *docxLayoutEngine) renderConstrainedFloatEx(fo docxFloatObj, width, curY float64, inCell bool) ([]SceneElement, []SceneLink, bool, gfxgo.Rect, string) {
	clampInCell := func(anc *WordAnchor, x, y, w float64) (float64, float64) {
		if inCell && anc != nil && anc.LayoutInCell {
			if x < 0 {
				x = 0
			}
			if width > 0 && w <= width && x+w > width {
				x = width - w
			}
			if y < 0 {
				y = 0
			}
		}
		return x, y
	}
	if fo.image != nil {
		im := fo.image
		w, h := im.Width, im.Height
		if w <= 0 || h <= 0 {
			w, h = 72, 72
		}
		x := im.X
		y := curY + im.Y
		if im.Anchor != nil {
			if im.Anchor.AlignH == "center" {
				x = (width - w) * 0.5
			} else if im.Anchor.AlignH == "right" {
				x = width - w
			} else if im.Anchor.HasPosX {
				x = im.Anchor.PosX
			}
			if im.Anchor.HasPosY {
				y = curY + im.Anchor.PosY
			}
		}
		x, y = clampInCell(im.Anchor, x, y, w)
		return e.buildImageElementsEx(im, x, y, w, h), nil, im.BehindDoc, gfxgo.RectXYWH(x, y, w, h), im.Wrap
	}
	if fo.shape != nil {
		sh := fo.shape
		x := sh.X
		y := curY + sh.Y
		if sh.Anchor != nil {
			if sh.Anchor.AlignH == "center" {
				x = (width - sh.Width) * 0.5
			} else if sh.Anchor.AlignH == "right" {
				x = width - sh.Width
			} else if sh.Anchor.HasPosX {
				x = sh.Anchor.PosX
			}
			if sh.Anchor.HasPosY {
				y = curY + sh.Anchor.PosY
			}
		}
		x, y = clampInCell(sh.Anchor, x, y, sh.Width)
		se, sl := e.buildShapeElementsEx(sh, x, y)
		return se, sl, sh.BehindDoc, gfxgo.RectXYWH(x, y, sh.Width, sh.Height), sh.Wrap
	}
	if fo.chart != nil {
		ch := fo.chart
		x, y := clampInCell(ch.Anchor, ch.X, curY+ch.Y, ch.Width)
		return e.buildChartElements(ch, x, y, ch.Width, ch.Height), nil, ch.BehindDoc, gfxgo.RectXYWH(x, y, ch.Width, ch.Height), ch.Wrap
	}
	if fo.smartArt != nil {
		sa := fo.smartArt
		x, y := clampInCell(sa.Anchor, sa.X, curY+sa.Y, sa.Width)
		return e.buildSmartArtElements(sa, x, y, sa.Width, sa.Height), nil, sa.BehindDoc, gfxgo.RectXYWH(x, y, sa.Width, sa.Height), sa.Wrap
	}
	if fo.vml != nil {
		ve, _ := e.buildVMLElements(fo.vml, width, math.Max(curY+fo.vml.Height, 100))
		return e.translateElementsForPage(e.curPage, ve, 0, curY, false), nil, fo.vml.BehindDoc, gfxgo.RectXYWH(0, curY, fo.vml.Width, fo.vml.Height), ""
	}
	return nil, nil, false, gfxgo.Rect{}, ""
}

// renderConstrainedFloat 渲染单元格或文本框内部锚定的浮动图文对象
// 入参: fo 浮动对象包装, width 容器宽度, curY 当前纵坐标
// 返回: []SceneElement 场景元素切片, []SceneLink 场景超链接切片, bool 是否置于文字下方
func (e *docxLayoutEngine) renderConstrainedFloat(fo docxFloatObj, width, curY float64) ([]SceneElement, []SceneLink, bool) {
	el, lk, behind, _, _ := e.renderConstrainedFloatEx(fo, width, curY, true)
	return el, lk, behind
}

// computeTableRowGroupSpan 计算表格从ri行起始的不可分合并行组范围（遵守RowSpan纵向合并与行内KeepNext）
// 入参: tbl 表格指针, cellsByRow 按行组织的单元格排版矩阵, rowHeights 行高切片, headerCount 表头行数, headerH 表头总高, availH 当前可用页高, ri 起始行索引
// 返回: int 行组结束行索引（开区间）, float64 行组总高度, bool 是否存在跨页超长纵向合并
func (e *docxLayoutEngine) computeTableRowGroupSpan(tbl *WordTable, cellsByRow [][]docxCellLayout, rowHeights []float64, headerCount int, headerH, availH float64, ri int) (int, float64, bool) {
	groupEnd := ri + 1
	hasOverlongVMerge := false
	rowHasKeepNext := func(rowIdx int) bool {
		if rowIdx < 0 || rowIdx >= len(tbl.Rows) {
			return false
		}
		for _, cell := range tbl.Rows[rowIdx].Cells {
			blks := docxFlattenBlocks(cell.Blocks)
			if len(blks) > 0 && blks[len(blks)-1].Kind == "paragraph" && blks[len(blks)-1].Paragraph != nil && blks[len(blks)-1].Paragraph.KeepNext {
				return true
			}
		}
		return false
	}
	if ri >= headerCount {
		maxSpanEnd := ri + 1
		for _, cl := range cellsByRow[ri] {
			if !cl.cell.VMergeContinue && cl.rowSpan > 1 {
				if end := ri + cl.rowSpan; end > maxSpanEnd {
					maxSpanEnd = end
				}
			}
		}
		if maxSpanEnd > groupEnd {
			spanH := 0.0
			for k := ri; k < min(maxSpanEnd, len(tbl.Rows)); k++ {
				spanH += rowHeights[k]
			}
			if spanH+headerH <= availH {
				groupEnd = min(maxSpanEnd, len(tbl.Rows))
			} else {
				hasOverlongVMerge = true
			}
		}
		for groupEnd < len(tbl.Rows) && rowHasKeepNext(groupEnd-1) {
			nextH := 0.0
			for k := ri; k <= groupEnd; k++ {
				nextH += rowHeights[k]
			}
			if nextH+headerH > availH {
				break
			}
			groupEnd++
		}
	}
	groupH := 0.0
	for k := ri; k < groupEnd; k++ {
		groupH += rowHeights[k]
	}
	return groupEnd, groupH, hasOverlongVMerge
}

// layoutNestedTableSlice 使用与外层表一致的行切片分页器从当前状态消耗单页容量的嵌套表格切片（遵守CantSplit、RowSpan与Header重复标题行）
// 入参: st 单元格跨页拆行状态指针, availW 容器宽度, maxContentH 当前片可用最大高度, curY 当前纵坐标, emittedAny 当前片是否已产出内容
// 返回: float64 消耗高度, []SceneElement 场景元素切片, []SceneLink 场景超链接切片, bool 是否已完全耗尽嵌套表, bool 当前片是否实际产出内容
func (e *docxLayoutEngine) layoutNestedTableSlice(st *docxCellSplitState, availW, maxContentH, curY float64, emittedAny bool) (float64, []SceneElement, []SceneLink, bool, bool) {
	if st == nil || st.curTbl == nil {
		return 0, nil, nil, true, false
	}
	tbl := st.curTbl
	totalW := 0.0
	for _, w := range st.curTblCols {
		totalW += w
	}
	startX := tbl.Indent
	if tbl.RTL {
		startX = (availW - totalW) - tbl.Indent
	}
	switch strings.ToLower(tbl.Align) {
	case "center":
		if availW > totalW {
			startX = (availW - totalW) * 0.5
		}
	case "right":
		if availW > totalW {
			startX = availW - totalW
		}
	}
	var bodyElems []SceneElement
	var links []SceneLink
	y := curY
	produced := false
	clearTbl := func() {
		st.curTbl = nil
		st.curTblCols = nil
		st.curTblRowH = nil
		st.curTblCells = nil
		st.curTblHeaders = nil
		st.curTblHeaderH = 0
		st.curTblRowIdx = 0
		st.curSubRowStates = nil
		st.curSubRowFirst = false
		st.prevAfter = 0
		st.prevStyle = ""
	}
	if len(st.curSubRowStates) > 0 {
		remH := maxContentH - y
		if emittedAny && remH < 18.0 {
			return 0, nil, nil, false, false
		}
		if !st.curSubRowFirst && len(st.curTblHeaders) > 0 && st.curTblHeaderH < remH-18.0 {
			he, hl, _ := e.emitTableSlice(tbl, "", st.curTblCols, st.curTblRowH, st.curTblCells, st.curTblHeaders, startX, y)
			bodyElems = append(bodyElems, he...)
			links = append(links, hl...)
			y += st.curTblHeaderH
			remH -= st.curTblHeaderH
			produced = true
		}
		se, sl, _, segH, hasMore := e.emitSplitTableRowBlocks(tbl, "", st.curTblCols, st.curSubRowStates, math.Max(remH, 18.0), startX, y, st.curSubRowFirst)
		bodyElems = append(bodyElems, se...)
		links = append(links, sl...)
		y += segH
		produced = true
		st.curSubRowFirst = false
		if !hasMore {
			st.curSubRowStates = nil
			st.curTblRowIdx++
			if st.curTblRowIdx >= len(st.curTblRowH) {
				clearTbl()
				return y - curY, bodyElems, links, true, produced
			}
			return y - curY, bodyElems, links, false, produced
		}
		return y - curY, bodyElems, links, false, produced
	}
	var sliceRows []int
	sliceH := 0.0
	headerCount := len(st.curTblHeaders)
	addedRepeatHeader := false
	if st.curTblRowIdx > 0 && headerCount > 0 && st.curTblRowIdx >= headerCount && y+st.curTblHeaderH < maxContentH-16.0 {
		sliceRows = append(sliceRows, st.curTblHeaders...)
		sliceH += st.curTblHeaderH
		addedRepeatHeader = true
	}
	for st.curTblRowIdx < len(st.curTblRowH) {
		ri := st.curTblRowIdx
		groupEnd, groupH, _ := e.computeTableRowGroupSpan(tbl, st.curTblCells, st.curTblRowH, headerCount, st.curTblHeaderH, maxContentH, ri)
		hasDataRows := len(sliceRows) > 0 && (!addedRepeatHeader || len(sliceRows) > headerCount)
		if ri == 0 && headerCount > 0 && headerCount < len(st.curTblRowH) {
			firstGroupH := st.curTblHeaderH + st.curTblRowH[headerCount]
			if emittedAny && firstGroupH <= maxContentH && y+firstGroupH > maxContentH+0.5 {
				return 0, nil, nil, false, false
			}
		}
		if y+sliceH+groupH > maxContentH+0.5 {
			if hasDataRows || emittedAny {
				if addedRepeatHeader && !hasDataRows {
					sliceRows = nil
					sliceH = 0
				}
				break
			}
			if groupEnd == ri+1 && !tbl.Rows[ri].CantSplit {
				subStates := make([]*docxCellSplitState, len(st.curTblCells[ri]))
				for sci, scl := range st.curTblCells[ri] {
					subStates[sci] = &docxCellSplitState{cl: scl, blocks: docxFlattenBlocks(scl.cell.Blocks)}
				}
				st.curSubRowStates = subStates
				st.curSubRowFirst = true
				if addedRepeatHeader && len(sliceRows) > 0 {
					he, hl, _ := e.emitTableSlice(tbl, "", st.curTblCols, st.curTblRowH, st.curTblCells, sliceRows, startX, y)
					bodyElems = append(bodyElems, he...)
					links = append(links, hl...)
					y += sliceH
					produced = true
					sliceRows = nil
					sliceH = 0
				}
				remH := math.Max(18.0, maxContentH-y)
				se, sl, _, segH, hasMore := e.emitSplitTableRowBlocks(tbl, "", st.curTblCols, st.curSubRowStates, remH, startX, y, true)
				bodyElems = append(bodyElems, se...)
				links = append(links, sl...)
				y += segH
				produced = true
				st.curSubRowFirst = false
				if !hasMore {
					st.curSubRowStates = nil
					st.curTblRowIdx++
					if st.curTblRowIdx >= len(st.curTblRowH) {
						clearTbl()
						return y - curY, bodyElems, links, true, produced
					}
					continue
				}
				return y - curY, bodyElems, links, false, produced
			}
		}
		for k := ri; k < groupEnd; k++ {
			sliceRows = append(sliceRows, k)
		}
		sliceH += groupH
		st.curTblRowIdx = groupEnd
		if y+sliceH >= maxContentH-0.5 {
			break
		}
	}
	if len(sliceRows) > 0 {
		te, tl, _ := e.emitTableSlice(tbl, "", st.curTblCols, st.curTblRowH, st.curTblCells, sliceRows, startX, y)
		bodyElems = append(bodyElems, te...)
		links = append(links, tl...)
		y += sliceH
		produced = true
	}
	if st.curTblRowIdx >= len(st.curTblRowH) && len(st.curSubRowStates) == 0 {
		clearTbl()
		return y - curY, bodyElems, links, true, produced
	}
	return y - curY, bodyElems, links, false, produced
}

// layoutNestedTable 将嵌套子表格按统一行切片分页器预排版为相对坐标场景元素并返回总高度
// 入参: tbl 嵌套表格指针, availW 容器可用宽度
// 返回: float64 表格总高度, []SceneElement 场景元素切片, []SceneLink 场景超链接切片
func (e *docxLayoutEngine) layoutNestedTable(tbl *WordTable, availW float64) (float64, []SceneElement, []SceneLink) {
	colWidths, rowHeights, cellsByRow := e.measureTable(tbl, availW, "")
	if len(colWidths) == 0 || len(rowHeights) == 0 {
		return 0, nil, nil
	}
	totalH := 0.0
	for _, h := range rowHeights {
		totalH += h
	}
	var headers []int
	headerH := 0.0
	for hi := 0; hi < len(tbl.Rows) && tbl.Rows[hi].IsHeader; hi++ {
		headers = append(headers, hi)
		headerH += rowHeights[hi]
	}
	st := &docxCellSplitState{
		curTbl:        tbl,
		curTblCols:    colWidths,
		curTblRowH:    rowHeights,
		curTblCells:   cellsByRow,
		curTblHeaders: headers,
		curTblHeaderH: headerH,
		curTblRowIdx:  0,
	}
	h, elems, links, _, _ := e.layoutNestedTableSlice(st, availW, totalH+16.0, 0, false)
	if h <= 0 {
		h = totalH
	}
	return h, elems, links
}

// measureTable 测量表格全部列宽、行高（含gridBefore/gridAfter、单元格竖排与精确零边距）与单元格预排版结果
// 入参: tbl 表格指针, availW 可用宽度, tableID 语义表格标识
// 返回: []float64 列宽切片, []float64 行高切片, [][]docxCellLayout 按行组织的单元格排版矩阵
func (e *docxLayoutEngine) measureTable(tbl *WordTable, availW float64, tableID string) ([]float64, []float64, [][]docxCellLayout) {
	colWidths := e.resolveTableColWidths(tbl, availW)
	if len(colWidths) == 0 || len(tbl.Rows) == 0 {
		return nil, nil, nil
	}
	numRows := len(tbl.Rows)
	rowHeights := make([]float64, numRows)
	cellsByRow := make([][]docxCellLayout, numRows)
	spacing := tbl.CellSpacing
	for ri := range tbl.Rows {
		row := &tbl.Rows[ri]
		revMode := ""
		if e.doc != nil {
			revMode = e.doc.RevisionMode
		}
		if row.Revision != nil && !docxRevisionVisible(row.Revision, revMode) {
			rowHeights[ri] = 0
			continue
		}
		rowH := math.Max(row.Height, docxMinCellHeight)
		col := row.GridBefore
		for ci := range row.Cells {
			cell := row.Cells[ci]
			if strings.EqualFold(revMode, "all") && row.Revision != nil {
				rt := strings.ToLower(strings.TrimSpace(row.Revision.Type))
				if rt == "ins" || rt == "del" {
					cell = docxCloneTableCell(cell)
					docxApplyRowRevToBlocks(cell.Blocks, row.Revision)
				}
			}
			span := max(cell.ColSpan, 1)
			rSpan := max(cell.RowSpan, 1)
			cw := 0.0
			for k := 0; k < span && col+k < len(colWidths); k++ {
				cw += colWidths[col+k]
			}
			cl := docxCellLayout{
				row:     ri,
				col:     col,
				colSpan: span,
				rowSpan: rSpan,
				cell:    cell,
			}
			if !cell.VMergeContinue {
				padT, padR, padB, padL := docxCellEffectivePadding(cell)
				innerW := math.Max(8.0, cw-padL-padR-spacing*2.0)
				if cell.NoWrap {
					_, natW := e.measureCellAutoFitWidths(&row.Cells[ci])
					if natW-padL-padR > innerW {
						innerW = natW - padL - padR + 2.0
					}
				}
				effBlocks := cell.Blocks
				if cell.HideMark && len(effBlocks) > 0 {
					effBlocks = docxTrimTrailingEmptyHideMarkBlock(effBlocks)
				}
				var ch float64
				var ce []SceneElement
				var clks []SceneLink
				var defFloats []docxDeferredCellFloat
				fa := "left"
				td := strings.ToLower(strings.TrimSpace(cell.TextDirection))
				if td == "tbrl" || td == "tbrlv" || td == "btlr" || td == "lrtbv" {
					targetH := 0.0
					if row.Height > 0 {
						targetH = math.Max(row.Height-padT-padB-spacing*2.0, 14.0)
					} else if rSpan > 1 {
						spanSum := 0.0
						for k := ri; k < min(ri+rSpan, numRows); k++ {
							spanSum += tbl.Rows[k].Height
						}
						if spanSum > 0 {
							targetH = math.Max(spanSum-padT-padB-spacing*2.0, 14.0)
						}
					}
					if targetH <= 0 {
						targetH = e.measureVerticalBlocksHeight(effBlocks, innerW, td)
					}
					ch, ce, clks = e.layoutVerticalBlocks(effBlocks, innerW, targetH, td)
				} else {
					ch, ce, clks, fa = e.layoutConstrainedBlocksEx(effBlocks, innerW, tableID, ri, col, &defFloats)
					if cell.FitText && len(ce) > 0 && innerW > 4.0 {
						ce = docxApplyCellFitText(ce, innerW)
					}
				}
				if cell.HideMark && len(effBlocks) == 0 {
					ch = 0
				}
				cl.contentW = innerW
				cl.contentH = ch
				cl.elements = ce
				cl.links = clks
				cl.deferredPageFloats = defFloats
				cl.plainText = docxBlocksPlainText(effBlocks)
				cl.firstAlign = fa
				if rSpan == 1 && !row.ExactHeight {
					need := ch + padT + padB + spacing*2.0
					if cell.HideMark && len(effBlocks) == 0 && row.Height <= 0 {
						need = padT + padB + spacing*2.0
						if need < rowH && ci == 0 {
							rowH = need
						}
					}
					if need > rowH {
						rowH = need
					}
				}
			}
			cellsByRow[ri] = append(cellsByRow[ri], cl)
			col += span
		}
		if row.ExactHeight && row.Height > 0 {
			rowH = row.Height
		}
		rowHeights[ri] = rowH
	}
	for ri := range cellsByRow {
		for _, cl := range cellsByRow[ri] {
			if cl.cell.VMergeContinue || cl.rowSpan <= 1 {
				continue
			}
			endRow := min(ri+cl.rowSpan, numRows)
			padT, _, padB, _ := docxCellEffectivePadding(cl.cell)
			need := cl.contentH + padT + padB + spacing*2.0
			sumH := 0.0
			for k := ri; k < endRow; k++ {
				sumH += rowHeights[k]
			}
			if need > sumH && endRow > ri {
				rowHeights[endRow-1] += need - sumH
			}
		}
	}
	return colWidths, rowHeights, cellsByRow
}

// emitTableSlice 将选定行索引序列绘制为当前页矢量元素与SceneTable（含跨页RowSpan续接补全与斜线）
// 入参: tbl 表格指针, tableID 语义表格标识, colWidths 列宽切片, rowHeights 行高切片, cellsByRow 单元格排版矩阵, rowIndices 本页行索引列表, startX 表格左上角横坐标, startY 表格左上角纵坐标
// 返回: []SceneElement 场景元素切片, []SceneLink 场景超链接切片, SceneTable 语义表格结构
func (e *docxLayoutEngine) emitTableSlice(tbl *WordTable, tableID string, colWidths, rowHeights []float64, cellsByRow [][]docxCellLayout, rowIndices []int, startX, startY float64) ([]SceneElement, []SceneLink, SceneTable) {
	totalW := 0.0
	for _, w := range colWidths {
		totalW += w
	}
	colX := make([]float64, len(colWidths)+1)
	colX[0] = startX
	for i, w := range colWidths {
		colX[i+1] = colX[i] + w
	}
	spanBoundsX := func(c0, c1 int) (float64, float64) {
		if tbl.RTL {
			x0 := startX + totalW - (colX[c1] - startX)
			x1 := startX + totalW - (colX[c0] - startX)
			return x0, x1
		}
		return colX[c0], colX[c1]
	}
	sliceRows := len(rowIndices)
	sliceRowY := make([]float64, sliceRows+1)
	sliceRowH := make([]float64, sliceRows)
	sliceRowY[0] = startY
	origToSlice := make(map[int]int, sliceRows)
	for si, origR := range rowIndices {
		sliceRowH[si] = rowHeights[origR]
		sliceRowY[si+1] = sliceRowY[si] + rowHeights[origR]
		origToSlice[origR] = si
	}
	findMergeOrigin := func(origR, col int) *docxCellLayout {
		for r := origR - 1; r >= 0; r-- {
			for idx := range cellsByRow[r] {
				c := &cellsByRow[r][idx]
				if c.col == col && !c.cell.VMergeContinue {
					return c
				}
			}
		}
		return nil
	}
	var bgElems []SceneElement
	var contentElems []SceneElement
	var borderElems []SceneElement
	var links []SceneLink
	var sceneCells []SceneTableCell
	totalH := sliceRowY[sliceRows] - startY
	spacing := tbl.CellSpacing
	drawCellBorders := func(cellRect gfxgo.Rect, bdrs [4]*SceneStroke, styles [4]string, exp [4]bool, specs [4]docxBorderSpec, diagTL, diagTR *SceneStroke, diagTLS, diagTRS string, isTopEdge, isBotEdge bool, origStartRow, origEndRow int) {
		if tbl.RTL {
			bdrs[1], bdrs[3] = bdrs[3], bdrs[1]
			styles[1], styles[3] = styles[3], styles[1]
			exp[1], exp[3] = exp[3], exp[1]
			specs[1], specs[3] = specs[3], specs[1]
		}
		if isTopEdge && tbl.Borders[0] != nil {
			if bdrs[0] == nil || (origStartRow > 0 && !exp[0] && specs[0].fromInsideH) {
				bdrs[0] = tbl.Borders[0]
				styles[0] = tbl.BorderStyles[0]
			}
		}
		if isBotEdge && tbl.Borders[2] != nil {
			if bdrs[2] == nil || (origEndRow < len(tbl.Rows) && !exp[2] && specs[2].fromInsideH) {
				bdrs[2] = tbl.Borders[2]
				styles[2] = tbl.BorderStyles[2]
			}
		}
		if bdrs[0] != nil {
			borderElems = append(borderElems, docxEmitBorderElements(cellRect.Min.X, cellRect.Min.Y, cellRect.Max.X, cellRect.Min.Y, bdrs[0], styles[0])...)
		}
		if bdrs[1] != nil {
			borderElems = append(borderElems, docxEmitBorderElements(cellRect.Max.X, cellRect.Min.Y, cellRect.Max.X, cellRect.Max.Y, bdrs[1], styles[1])...)
		}
		if bdrs[2] != nil {
			borderElems = append(borderElems, docxEmitBorderElements(cellRect.Min.X, cellRect.Max.Y, cellRect.Max.X, cellRect.Max.Y, bdrs[2], styles[2])...)
		}
		if bdrs[3] != nil {
			borderElems = append(borderElems, docxEmitBorderElements(cellRect.Min.X, cellRect.Min.Y, cellRect.Min.X, cellRect.Max.Y, bdrs[3], styles[3])...)
		}
		if diagTL != nil {
			borderElems = append(borderElems, docxEmitBorderElements(cellRect.Min.X, cellRect.Min.Y, cellRect.Max.X, cellRect.Max.Y, diagTL, diagTLS)...)
		}
		if diagTR != nil {
			borderElems = append(borderElems, docxEmitBorderElements(cellRect.Max.X, cellRect.Min.Y, cellRect.Min.X, cellRect.Max.Y, diagTR, diagTRS)...)
		}
	}
	revModeLow := ""
	if e.doc != nil {
		revModeLow = strings.ToLower(strings.TrimSpace(e.doc.RevisionMode))
	}
	for si, origR := range rowIndices {
		if origR >= 0 && origR < len(tbl.Rows) {
			row := &tbl.Rows[origR]
			if e.curPage != nil && !e.inConstrained && (revModeLow == "all" || revModeLow == "simple") && row.Revision != nil {
				ry0, ry1 := sliceRowY[si], sliceRowY[si+1]
				if ry1 <= ry0 {
					ry1 = ry0 + docxMinCellHeight
				}
				e.curPage.revBars = append(e.curPage.revBars, [2]float64{ry0, ry1})
			}
			if row.Revision != nil && !docxRevisionVisible(row.Revision, revModeLow) {
				continue
			}
		}
		rowOffX := 0.0
		rowScaleX := 1.0
		if origR >= 0 && origR < len(tbl.Rows) {
			rObj := &tbl.Rows[origR]
			if rObj.GridBefore == 0 && rObj.WidthBefore > 0 {
				rowOffX = rObj.WidthBefore
			}
			if rObj.GridAfter == 0 && rObj.WidthAfter > 0 && totalW > rObj.WidthBefore+rObj.WidthAfter+16.0 {
				rowScaleX = (totalW - rowOffX - rObj.WidthAfter) / totalW
			} else if rowOffX > 0 && totalW > rowOffX+16.0 {
				rowScaleX = (totalW - rowOffX) / totalW
			}
		}
		for _, cl := range cellsByRow[origR] {
			c0 := cl.col
			c1 := min(cl.col+cl.colSpan, len(colWidths))
			if c0 >= len(colWidths) || c1 <= c0 {
				continue
			}
			cx0, cx1 := spanBoundsX(c0, c1)
			if rowOffX > 0 || rowScaleX < 0.999 {
				if tbl.RTL {
					cx0 = startX + (cx0-startX)*rowScaleX
					cx1 = startX + (cx1-startX)*rowScaleX
				} else {
					cx0 = startX + rowOffX + (cx0-startX)*rowScaleX
					cx1 = startX + rowOffX + (cx1-startX)*rowScaleX
				}
			}
			if cl.cell.VMergeContinue {
				origin := findMergeOrigin(origR, cl.col)
				if origin != nil {
					if _, inSlice := origToSlice[origin.row]; inSlice {
						continue
					}
					if si > 0 && rowIndices[si-1] == origR-1 {
						continue
					}
					endSlice := si + 1
					for k := si + 1; k < sliceRows; k++ {
						if rowIndices[k] != origR+(k-si) {
							break
						}
						isCont := false
						for _, nextCL := range cellsByRow[rowIndices[k]] {
							if nextCL.col == cl.col && nextCL.cell.VMergeContinue {
								isCont = true
								break
							}
						}
						if !isCont {
							break
						}
						endSlice = k + 1
					}
					cellRect := gfxgo.Rect{
						Min: gfxgo.Pt(cx0+spacing, sliceRowY[si]+spacing),
						Max: gfxgo.Pt(cx1-spacing, sliceRowY[endSlice]-spacing),
					}
					shd := cl.cell.Shading
					shdPaint := cl.cell.ShadingPaint
					if shd == nil && shdPaint == nil {
						shd = origin.cell.Shading
						shdPaint = origin.cell.ShadingPaint
					}
					if shdPaint != nil {
						bgElems = append(bgElems, SceneElement{
							Kind: SceneElementPath,
							Path: &ScenePath{Path: docxRectPath(cellRect), Fill: *shdPaint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
						})
					} else if shd != nil {
						bg := *shd
						if bg.A == 0 {
							bg.A = 1
						}
						bgElems = append(bgElems, SceneElement{
							Kind: SceneElementPath,
							Path: &ScenePath{Path: docxRectPath(cellRect), Fill: SolidScenePaint(bg), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
						})
					}
					bdrs := origin.cell.Borders
					styles := origin.cell.BorderStyles
					if bdrs[0] == nil {
						if tbl.Borders[0] != nil {
							bdrs[0] = tbl.Borders[0]
							styles[0] = tbl.BorderStyles[0]
						} else if tbl.Borders[4] != nil {
							bdrs[0] = tbl.Borders[4]
							styles[0] = tbl.BorderStyles[4]
						}
					}
					if cl.cell.Borders[2] != nil {
						bdrs[2] = cl.cell.Borders[2]
						styles[2] = cl.cell.BorderStyles[2]
					}
					drawCellBorders(cellRect, bdrs, styles, origin.cell.ExplicitBorders, origin.cell.borderSpecs, nil, nil, "", "", true, endSlice == sliceRows, origR, rowIndices[endSlice-1]+1)
					sceneCells = append(sceneCells, SceneTableCell{
						Row:        si,
						Col:        c0,
						RowSpan:    endSlice - si,
						ColSpan:    c1 - c0,
						Bounds:     cellRect,
						Text:       "",
						Align:      origin.firstAlign,
						VAlign:     origin.cell.VAlign,
						Background: shd,
					})
				}
				continue
			}
			endSlice := si + 1
			if cl.rowSpan > 1 {
				for k := 1; k < cl.rowSpan; k++ {
					if nextS, ok := origToSlice[origR+k]; ok && nextS == si+k {
						endSlice = nextS + 1
					} else {
						break
					}
				}
			}
			cellRect := gfxgo.Rect{
				Min: gfxgo.Pt(cx0+spacing, sliceRowY[si]+spacing),
				Max: gfxgo.Pt(cx1-spacing, sliceRowY[endSlice]-spacing),
			}
			if cl.cell.ShadingPaint != nil {
				bgElems = append(bgElems, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path:     docxRectPath(cellRect),
						Fill:     *cl.cell.ShadingPaint,
						FillRule: gfxgo.FillNonZero,
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					},
				})
			} else if cl.cell.Shading != nil {
				bg := *cl.cell.Shading
				if bg.A == 0 {
					bg.A = 1
				}
				bgElems = append(bgElems, SceneElement{
					Kind: SceneElementPath,
					Path: &ScenePath{
						Path:     docxRectPath(cellRect),
						Fill:     SolidScenePaint(bg),
						FillRule: gfxgo.FillNonZero,
						Matrix:   gfxgo.Identity(),
						Opacity:  1,
					},
				})
			}
			padT, padR, padB, padL := docxCellEffectivePadding(cl.cell)
			availCellH := cellRect.Height() - padT - padB
			vOff := padT
			switch cl.cell.VAlign {
			case "center":
				if availCellH > cl.contentH {
					vOff = padT + (availCellH-cl.contentH)*0.5
				}
			case "bottom":
				if availCellH > cl.contentH {
					vOff = padT + (availCellH - cl.contentH)
				}
			}
			dx := cellRect.Min.X + padL
			dy := cellRect.Min.Y + vOff
			translated := e.translateElementsForPage(e.curPage, cl.elements, dx, dy, false)
			for ti := range translated {
				if translated[ti].Kind == SceneElementText && translated[ti].Text != nil {
					translated[ti].Text.TableRow = si
				}
			}
			needClip := (tbl.Rows[origR].ExactHeight && tbl.Rows[origR].Height > 0 && cl.contentH > availCellH+0.5) || (cl.cell.NoWrap && cl.contentW > cellRect.Width()-padL-padR+0.5)
			if needClip && len(translated) > 0 {
				contentElems = append(contentElems, SceneElement{Kind: SceneElementClipPush, Clip: &SceneClip{Path: docxRectPath(cellRect), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()}})
				contentElems = append(contentElems, translated...)
				contentElems = append(contentElems, SceneElement{Kind: SceneElementClipPop})
			} else {
				contentElems = append(contentElems, translated...)
			}
			if tableID != "" && e.curPage != nil && len(cl.deferredPageFloats) > 0 {
				pL, pR := e.pageContentX(e.curPage)
				for _, df := range cl.deferredPageFloats {
					fo := df.fo
					fo.anchorX = dx + df.relX
					e.placeFloatObj(e.curPage, fo, pL, pR, dy+df.relY, true)
				}
			}
			for _, lk := range cl.links {
				lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+dx, lk.Bounds.Min.Y+dy, lk.Bounds.Width(), lk.Bounds.Height())
				links = append(links, lk)
			}
			drawCellBorders(cellRect, cl.cell.Borders, cl.cell.BorderStyles, cl.cell.ExplicitBorders, cl.cell.borderSpecs, cl.cell.DiagTLBR, cl.cell.DiagBLTR, cl.cell.DiagTLBRStyle, cl.cell.DiagBLTRStyle, si == 0, endSlice == sliceRows, origR, rowIndices[endSlice-1]+1)
			sceneCells = append(sceneCells, SceneTableCell{
				Row:        si,
				Col:        c0,
				RowSpan:    endSlice - si,
				ColSpan:    c1 - c0,
				Bounds:     cellRect,
				Text:       cl.plainText,
				Align:      cl.firstAlign,
				VAlign:     cl.cell.VAlign,
				Background: cl.cell.Shading,
			})
		}
	}
	if spacing > 0 && totalW > 0 && totalH > 0 {
		outer := gfxgo.RectXYWH(startX, startY, totalW, totalH)
		if tbl.Borders[0] != nil {
			borderElems = append(borderElems, docxEmitBorderElements(outer.Min.X, outer.Min.Y, outer.Max.X, outer.Min.Y, tbl.Borders[0], tbl.BorderStyles[0])...)
		}
		if tbl.Borders[1] != nil {
			borderElems = append(borderElems, docxEmitBorderElements(outer.Max.X, outer.Min.Y, outer.Max.X, outer.Max.Y, tbl.Borders[1], tbl.BorderStyles[1])...)
		}
		if tbl.Borders[2] != nil {
			borderElems = append(borderElems, docxEmitBorderElements(outer.Min.X, outer.Max.Y, outer.Max.X, outer.Max.Y, tbl.Borders[2], tbl.BorderStyles[2])...)
		}
		if tbl.Borders[3] != nil {
			borderElems = append(borderElems, docxEmitBorderElements(outer.Min.X, outer.Min.Y, outer.Min.X, outer.Max.Y, tbl.Borders[3], tbl.BorderStyles[3])...)
		}
	}
	elems := make([]SceneElement, 0, len(bgElems)+len(contentElems)+len(borderElems))
	elems = append(elems, bgElems...)
	elems = append(elems, contentElems...)
	elems = append(elems, borderElems...)
	st := SceneTable{
		ID:         tableID,
		Bounds:     gfxgo.RectXYWH(startX, startY, totalW, totalH),
		Rows:       sliceRows,
		Cols:       len(colWidths),
		ColWidths:  append([]float64(nil), colWidths...),
		RowHeights: sliceRowH,
		Cells:      sceneCells,
	}
	return elems, links, st
}

// consumeCellSplitSlice 从单元格块级分页状态中按当前页可用高度逐行/逐块切出本页片段并保留超链接与分组裁剪
// 入参: st 单元格块级分页状态指针, maxContentH 当前页最大可用内容高度, tableID 语义表格标识
// 返回: float64 消耗的内容高度, []SceneElement 场景元素切片, []SceneLink 场景超链接切片, string 片段纯文本
func (e *docxLayoutEngine) consumeCellSplitSlice(st *docxCellSplitState, maxContentH float64, tableID string) (float64, []SceneElement, []SceneLink, string) {
	return e.consumeCellSplitSliceEx(st, maxContentH, tableID, nil)
}

// consumeCellSplitSliceEx 从单元格块级分页状态切出本页片段，分离非LayoutInCell浮动对象供落页放置
// 入参: st 单元格块级分页状态指针, maxContentH 当前页最大可用内容高度, tableID 语义表格标识, deferredOut 非LayoutInCell浮动对象输出切片指针
// 返回: float64 消耗的内容高度, []SceneElement 场景元素切片, []SceneLink 场景超链接切片, string 片段纯文本
func (e *docxLayoutEngine) consumeCellSplitSliceEx(st *docxCellSplitState, maxContentH float64, tableID string, deferredOut *[]docxDeferredCellFloat) (float64, []SceneElement, []SceneLink, string) {
	prevConstrained := e.inConstrained
	e.inConstrained = true
	defer func() {
		e.inConstrained = prevConstrained
	}()
	if st == nil || st.done || st.cl.cell.VMergeContinue {
		if st != nil {
			st.done = true
		}
		return 0, nil, nil, ""
	}
	width := math.Max(8.0, st.cl.contentW)
	td := strings.ToLower(strings.TrimSpace(st.cl.cell.TextDirection))
	if td == "tbrl" || td == "tbrlv" || td == "btlr" || td == "lrtbv" {
		totalH := st.cl.contentH
		if st.curVertOffset >= totalH-0.5 || totalH <= 0 {
			st.curVertDone = true
			st.done = true
			return 0, nil, nil, ""
		}
		rem := totalH - st.curVertOffset
		if rem <= maxContentH+0.5 {
			y0, y1 := st.curVertOffset, totalH
			elems := e.clipElementsVerticalForPage(e.curPage, st.cl.elements, y0, y1)
			var links []SceneLink
			for _, lk := range st.cl.links {
				if lk.Bounds.Max.Y > y0 && lk.Bounds.Min.Y < y1 {
					links = append(links, SceneLink{
						Bounds: gfxgo.RectXYWH(lk.Bounds.Min.X, lk.Bounds.Min.Y-y0, lk.Bounds.Width(), lk.Bounds.Height()),
						URI:    lk.URI,
					})
				}
			}
			st.curVertOffset = totalH
			st.curVertDone = true
			st.done = true
			txt := ""
			if y0 == 0 {
				txt = st.cl.plainText
			}
			return rem, elems, links, txt
		}
		sliceH := math.Max(14.0, maxContentH)
		y0 := st.curVertOffset
		y1 := y0 + sliceH
		elems := e.clipElementsVerticalForPage(e.curPage, st.cl.elements, y0, y1)
		var links []SceneLink
		for _, lk := range st.cl.links {
			if lk.Bounds.Max.Y > y0 && lk.Bounds.Min.Y < y1 {
				links = append(links, SceneLink{
					Bounds: gfxgo.RectXYWH(lk.Bounds.Min.X, lk.Bounds.Min.Y-y0, lk.Bounds.Width(), lk.Bounds.Height()),
					URI:    lk.URI,
				})
			}
		}
		st.curVertOffset = y1
		txt := ""
		if y0 == 0 {
			txt = st.cl.plainText
		}
		return sliceH, elems, links, txt
	}
	y := 0.0
	var bgElems, bodyElems, fgElems []SceneElement
	var links []SceneLink
	var txtBuf strings.Builder
	emittedAny := false
	for {
		if st.curPara != nil {
			p := st.curPara
			paraY0 := y
			isFirstSeg := st.curParaFirst
			consumedLines := 0
			widowOn := p.WidowControl == nil || *p.WidowControl
			nextCellH := 0.0
			if p.KeepNext && st.blockIdx < len(st.blocks) {
				nextCellH = e.estimateImmediateNextHeight(&WordBlock{Kind: "paragraph", Paragraph: p}, &st.blocks[st.blockIdx], width)
			}
			for st.curLineIdx < len(st.curLines) {
				ln := st.curLines[st.curLineIdx]
				if (emittedAny || consumedLines > 0) && y+ln.height > maxContentH+0.5 {
					break
				}
				if widowOn && st.curLineIdx == len(st.curLines)-2 && consumedLines >= 2 && (emittedAny || consumedLines > 0) && y+ln.height+st.curLines[st.curLineIdx+1].height > maxContentH+0.5 && ln.height+st.curLines[st.curLineIdx+1].height <= maxContentH {
					break
				}
				if p.KeepNext && st.curLineIdx == len(st.curLines)-1 && nextCellH > 0 && (emittedAny || consumedLines > 0) && y+ln.height+nextCellH > maxContentH+0.5 && ln.height+nextCellH <= maxContentH {
					break
				}
				le, ll := e.emitLineElements(p, ln, 0, y, tableID, 0, st.cl.col)
				bodyElems = append(bodyElems, le...)
				links = append(links, ll...)
				for _, ip := range ln.items {
					if ip.item.text != "" {
						txtBuf.WriteString(ip.item.text)
					}
				}
				y += ln.height
				st.curLineIdx++
				consumedLines++
				emittedAny = true
			}
			isLastSeg := st.curLineIdx >= len(st.curLines)
			if y > paraY0 {
				boxL := p.IndentLeft
				if p.FirstLine < 0 {
					boxL = math.Max(0, boxL+p.FirstLine)
				}
				boxR := math.Max(boxL+8.0, width-p.IndentRight)
				rect := gfxgo.Rect{Min: gfxgo.Pt(boxL, paraY0), Max: gfxgo.Pt(boxR, y)}
				if p.ShadingPaint != nil {
					bgElems = append(bgElems, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: docxRectPath(rect), Fill: *p.ShadingPaint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
					})
				} else if p.Shading != nil {
					bg := *p.Shading
					if bg.A == 0 {
						bg.A = 1
					}
					bgElems = append(bgElems, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{Path: docxRectPath(rect), Fill: SolidScenePaint(bg), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
					})
				}
				if isFirstSeg && p.Borders[0] != nil {
					bodyElems = append(bodyElems, docxEmitBorderElements(rect.Min.X, rect.Min.Y, rect.Max.X, rect.Min.Y, p.Borders[0], p.BorderStyles[0])...)
				}
				if p.Borders[1] != nil {
					bodyElems = append(bodyElems, docxEmitBorderElements(rect.Max.X, rect.Min.Y, rect.Max.X, rect.Max.Y, p.Borders[1], p.BorderStyles[1])...)
				}
				if isLastSeg && p.Borders[2] != nil {
					bodyElems = append(bodyElems, docxEmitBorderElements(rect.Min.X, rect.Max.Y, rect.Max.X, rect.Max.Y, p.Borders[2], p.BorderStyles[2])...)
				}
				if p.Borders[3] != nil {
					bodyElems = append(bodyElems, docxEmitBorderElements(rect.Min.X, rect.Min.Y, rect.Min.X, rect.Max.Y, p.Borders[3], p.BorderStyles[3])...)
				}
			}
			if isLastSeg {
				st.prevAfter = p.SpaceAfter
				st.prevStyle = p.StyleID
				st.curPara = nil
				st.curLines = nil
				st.curLineIdx = 0
				st.curParaFirst = false
				if txtBuf.Len() > 0 {
					txtBuf.WriteByte('\n')
				}
			} else {
				st.curParaFirst = false
				break
			}
			continue
		}
		if st.curTbl != nil {
			th, te, tl, doneTbl, prod := e.layoutNestedTableSlice(st, width, maxContentH, y, emittedAny)
			bodyElems = append(bodyElems, te...)
			links = append(links, tl...)
			y += th
			if prod {
				emittedAny = true
			}
			if doneTbl {
				continue
			}
			break
		}
		if st.blockIdx >= len(st.blocks) {
			st.done = true
			break
		}
		blk := st.blocks[st.blockIdx]
		if blk.Kind == "paragraph" && blk.Paragraph != nil {
			p := blk.Paragraph
			if p.PageBreakBefore && emittedAny {
				break
			}
			gap := 0.0
			if emittedAny {
				if p.ContextualSpacing && p.StyleID != "" && p.StyleID == st.prevStyle {
					gap = 0
				} else {
					gap = math.Max(st.prevAfter, p.SpaceBefore)
				}
			}
			if p.MathPara != nil {
				docxEnsureMathNode(p.MathPara)
			}
			if p.MathPara != nil && p.MathPara.node != nil && len(p.Runs) == 0 {
				_, asc, desc := measureOMMLWithProps(p.MathPara.node, e.fonts, docxDefaultFontSize, gfxgo.Black, e.doc.MathProperties)
				mh := math.Max(asc+desc+4.0, 14.0)
				if emittedAny && y+gap+mh > maxContentH+0.5 {
					break
				}
				y += gap
				me, _, rAsc, rDesc := renderOMMLToSceneWithProps(p.MathPara.node, e.fonts, p.IndentLeft, y+asc+2.0, docxDefaultFontSize, gfxgo.Black, math.Max(12.0, width-p.IndentLeft-p.IndentRight), e.doc.MathProperties)
				bodyElems = append(bodyElems, me...)
				y += math.Max(rAsc+rDesc+4.0, mh)
				st.prevAfter = p.SpaceAfter
				st.prevStyle = p.StyleID
				st.blockIdx++
				emittedAny = true
				continue
			}
			lines, paraH := e.breakParagraph(p, 0, width, y+gap, false)
			if len(lines) == 0 {
				eb := e.buildEmptyLineBox(p, width)
				lines = []docxLineBox{eb}
				paraH = eb.height
			}
			if emittedAny {
				widowOn := p.WidowControl == nil || *p.WidowControl
				nextH := 0.0
				if p.KeepNext && st.blockIdx+1 < len(st.blocks) {
					nextH = e.estimateImmediateNextHeight(&blk, &st.blocks[st.blockIdx+1], width)
				}
				if p.KeepLines && paraH <= maxContentH && y+gap+paraH > maxContentH+0.5 {
					break
				}
				if p.KeepNext && nextH > 0 && paraH+nextH <= maxContentH && y+gap+paraH+nextH > maxContentH+0.5 {
					break
				}
				if widowOn && len(lines) == 3 && paraH <= maxContentH && y+gap+paraH > maxContentH+0.5 {
					break
				}
				if widowOn && len(lines) >= 2 && lines[0].height+lines[1].height <= maxContentH && y+gap+lines[0].height+lines[1].height > maxContentH+0.5 {
					break
				}
				if y+gap+lines[0].height > maxContentH+0.5 {
					break
				}
			}
			y += gap
			for _, fo := range docxCollectParagraphFloats(p) {
				var anc *WordAnchor
				if fo.image != nil {
					anc = fo.image.Anchor
				} else if fo.shape != nil {
					anc = fo.shape.Anchor
				} else if fo.chart != nil {
					anc = fo.chart.Anchor
				} else if fo.smartArt != nil {
					anc = fo.smartArt.Anchor
				}
				if tableID != "" && anc != nil && !anc.LayoutInCell {
					if deferredOut != nil {
						*deferredOut = append(*deferredOut, docxDeferredCellFloat{fo: fo, relX: 0, relY: y})
					}
					continue
				}
				fe, fl, behind, _, _ := e.renderConstrainedFloatEx(fo, width, y, tableID != "")
				if behind {
					bgElems = append(bgElems, fe...)
				} else {
					fgElems = append(fgElems, fe...)
				}
				links = append(links, fl...)
			}
			st.curPara = p
			st.curLines = lines
			st.curLineIdx = 0
			st.curParaFirst = true
			st.blockIdx++
			continue
		}
		if blk.Kind == "table" && blk.Table != nil {
			tCols, tRowH, tCells := e.measureTable(blk.Table, width, "")
			if len(tCols) == 0 || len(tRowH) == 0 {
				st.blockIdx++
				continue
			}
			gap := 0.0
			if emittedAny {
				gap = st.prevAfter
			}
			var tHeaders []int
			tHeaderH := 0.0
			for hi := 0; hi < len(blk.Table.Rows) && blk.Table.Rows[hi].IsHeader; hi++ {
				tHeaders = append(tHeaders, hi)
				tHeaderH += tRowH[hi]
			}
			firstNeed := tRowH[0]
			if len(tHeaders) > 0 && len(tHeaders) < len(tRowH) && tHeaderH+tRowH[len(tHeaders)] <= maxContentH {
				firstNeed = tHeaderH + tRowH[len(tHeaders)]
			}
			if emittedAny && y+gap+firstNeed > maxContentH+0.5 {
				break
			}
			y += gap
			st.curTbl = blk.Table
			st.curTblCols = tCols
			st.curTblRowH = tRowH
			st.curTblCells = tCells
			st.curTblHeaders = tHeaders
			st.curTblHeaderH = tHeaderH
			st.curTblRowIdx = 0
			st.blockIdx++
			continue
		}
		st.blockIdx++
	}
	elems := make([]SceneElement, 0, len(bgElems)+len(bodyElems)+len(fgElems))
	elems = append(elems, bgElems...)
	elems = append(elems, bodyElems...)
	elems = append(elems, fgElems...)
	return y, elems, links, strings.TrimSpace(txtBuf.String())
}

// emitSplitTableRowBlocks 对允许跨页拆分的单行执行真正块级重分页并补绘封口横线、保留超链接/CellSpacing/VMergeContinue
// 入参: tbl 表格指针, tableID 语义表格标识, colWidths 列宽切片, states 各单元格分页状态指针切片, availH 当前页可用高度, startX 表格左上角横坐标, startY 表格左上角纵坐标, isFirst 是否为拆行首片
// 返回: []SceneElement 场景元素切片, []SceneLink 场景超链接切片, SceneTable 语义表格片段, float64 本片段消耗高度, bool 是否仍有剩余内容待续页
func (e *docxLayoutEngine) emitSplitTableRowBlocks(tbl *WordTable, tableID string, colWidths []float64, states []*docxCellSplitState, availH, startX, startY float64, isFirst bool) ([]SceneElement, []SceneLink, SceneTable, float64, bool) {
	totalW := 0.0
	for _, w := range colWidths {
		totalW += w
	}
	colX := make([]float64, len(colWidths)+1)
	colX[0] = startX
	for i, w := range colWidths {
		colX[i+1] = colX[i] + w
	}
	spacing := tbl.CellSpacing
	type cellPiece struct {
		st             *docxCellSplitState
		padT           float64
		padL           float64
		elems          []SceneElement
		links          []SceneLink
		deferredFloats []docxDeferredCellFloat
		text           string
	}
	pieces := make([]cellPiece, len(states))
	segH := docxMinCellHeight
	hasMore := false
	for i, st := range states {
		padT, _, padB, padL := docxCellEffectivePadding(st.cl.cell)
		effPadT := padT
		if !isFirst {
			effPadT = math.Min(padT, 2.0)
		}
		maxInnerH := math.Max(14.0, availH-effPadT-padB-spacing*2.0)
		var defFloats []docxDeferredCellFloat
		uh, ce, clks, txt := e.consumeCellSplitSliceEx(st, maxInnerH, tableID, &defFloats)
		if !st.done {
			hasMore = true
		}
		effPadB := padB
		if !st.done {
			effPadB = math.Min(padB, 2.0)
		}
		needH := uh + effPadT + effPadB + spacing*2.0
		if needH > segH {
			segH = needH
		}
		pieces[i] = cellPiece{st: st, padT: effPadT, padL: padL, elems: ce, links: clks, deferredFloats: defFloats, text: txt}
	}
	isLast := !hasMore
	var bgElems, contentElems, borderElems []SceneElement
	var links []SceneLink
	var sceneCells []SceneTableCell
	pickSealBorder := func(primary, tblEdge, tblInside *SceneStroke, pStyle, eStyle, iStyle string) (*SceneStroke, string) {
		if primary != nil {
			return primary, pStyle
		}
		if tblEdge != nil {
			return tblEdge, eStyle
		}
		if tblInside != nil {
			return tblInside, iStyle
		}
		return nil, ""
	}
	for _, pc := range pieces {
		cl := pc.st.cl
		c0 := cl.col
		c1 := min(cl.col+cl.colSpan, len(colWidths))
		if c0 >= len(colWidths) || c1 <= c0 {
			continue
		}
		cx0, cx1 := colX[c0], colX[c1]
		if tbl.RTL {
			cx0 = startX + totalW - (colX[c1] - startX)
			cx1 = startX + totalW - (colX[c0] - startX)
		}
		cellRect := gfxgo.Rect{
			Min: gfxgo.Pt(cx0+spacing, startY+spacing),
			Max: gfxgo.Pt(cx1-spacing, startY+segH-spacing),
		}
		shd := cl.cell.Shading
		shdPaint := cl.cell.ShadingPaint
		if shd == nil && shdPaint == nil && pc.st.origin != nil {
			shd = pc.st.origin.cell.Shading
			shdPaint = pc.st.origin.cell.ShadingPaint
		}
		if shdPaint != nil {
			bgElems = append(bgElems, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: docxRectPath(cellRect), Fill: *shdPaint, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
			})
		} else if shd != nil {
			bg := *shd
			if bg.A == 0 {
				bg.A = 1
			}
			bgElems = append(bgElems, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{Path: docxRectPath(cellRect), Fill: SolidScenePaint(bg), FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1},
			})
		}
		dx := cellRect.Min.X + pc.padL
		dy := cellRect.Min.Y + pc.padT
		if len(pc.elems) > 0 {
			contentElems = append(contentElems, e.translateElementsForPage(e.curPage, pc.elems, dx, dy, false)...)
		}
		if tableID != "" && e.curPage != nil && len(pc.deferredFloats) > 0 {
			pL, pR := e.pageContentX(e.curPage)
			for _, df := range pc.deferredFloats {
				fo := df.fo
				fo.anchorX = dx + df.relX
				e.placeFloatObj(e.curPage, fo, pL, pR, dy+df.relY, true)
			}
		}
		for _, lk := range pc.links {
			lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+dx, lk.Bounds.Min.Y+dy, lk.Bounds.Width(), lk.Bounds.Height())
			links = append(links, lk)
		}
		bdrs := cl.cell.Borders
		styles := cl.cell.BorderStyles
		if cl.cell.VMergeContinue && pc.st.origin != nil {
			bdrs = pc.st.origin.cell.Borders
			styles = pc.st.origin.cell.BorderStyles
			if cl.cell.Borders[2] != nil {
				bdrs[2] = cl.cell.Borders[2]
				styles[2] = cl.cell.BorderStyles[2]
			}
		}
		if tbl.RTL {
			bdrs[1], bdrs[3] = bdrs[3], bdrs[1]
			styles[1], styles[3] = styles[3], styles[1]
		}
		topBdr, topStyle := pickSealBorder(bdrs[0], tbl.Borders[0], tbl.Borders[4], styles[0], tbl.BorderStyles[0], tbl.BorderStyles[4])
		botBdr, botStyle := pickSealBorder(bdrs[2], tbl.Borders[2], tbl.Borders[4], styles[2], tbl.BorderStyles[2], tbl.BorderStyles[4])
		if !isFirst && tbl.Borders[0] != nil && !cl.cell.ExplicitBorders[0] && (bdrs[0] == nil || cl.cell.borderSpecs[0].fromInsideH) {
			topBdr, topStyle = tbl.Borders[0], tbl.BorderStyles[0]
		}
		if !isLast && tbl.Borders[2] != nil && !cl.cell.ExplicitBorders[2] && (bdrs[2] == nil || cl.cell.borderSpecs[2].fromInsideH) {
			botBdr, botStyle = tbl.Borders[2], tbl.BorderStyles[2]
		}
		if topBdr != nil {
			borderElems = append(borderElems, docxEmitBorderElements(cellRect.Min.X, cellRect.Min.Y, cellRect.Max.X, cellRect.Min.Y, topBdr, topStyle)...)
		}
		if bdrs[1] != nil {
			borderElems = append(borderElems, docxEmitBorderElements(cellRect.Max.X, cellRect.Min.Y, cellRect.Max.X, cellRect.Max.Y, bdrs[1], styles[1])...)
		}
		if botBdr != nil {
			borderElems = append(borderElems, docxEmitBorderElements(cellRect.Min.X, cellRect.Max.Y, cellRect.Max.X, cellRect.Max.Y, botBdr, botStyle)...)
		}
		if bdrs[3] != nil {
			borderElems = append(borderElems, docxEmitBorderElements(cellRect.Min.X, cellRect.Min.Y, cellRect.Min.X, cellRect.Max.Y, bdrs[3], styles[3])...)
		}
		if isFirst && isLast {
			if cl.cell.DiagTLBR != nil {
				borderElems = append(borderElems, docxEmitBorderElements(cellRect.Min.X, cellRect.Min.Y, cellRect.Max.X, cellRect.Max.Y, cl.cell.DiagTLBR, cl.cell.DiagTLBRStyle)...)
			}
			if cl.cell.DiagBLTR != nil {
				borderElems = append(borderElems, docxEmitBorderElements(cellRect.Max.X, cellRect.Min.Y, cellRect.Min.X, cellRect.Max.Y, cl.cell.DiagBLTR, cl.cell.DiagBLTRStyle)...)
			}
		}
		sceneCells = append(sceneCells, SceneTableCell{
			Row: 0, Col: c0, RowSpan: 1, ColSpan: c1 - c0,
			Bounds: cellRect, Text: pc.text, Align: cl.firstAlign, VAlign: cl.cell.VAlign, Background: shd,
		})
	}
	elems := make([]SceneElement, 0, len(bgElems)+len(contentElems)+len(borderElems))
	elems = append(elems, bgElems...)
	elems = append(elems, contentElems...)
	elems = append(elems, borderElems...)
	st := SceneTable{
		ID: tableID, Bounds: gfxgo.RectXYWH(startX, startY, totalW, segH),
		Rows: 1, Cols: len(colWidths), ColWidths: append([]float64(nil), colWidths...), RowHeights: []float64{segH}, Cells: sceneCells,
	}
	return elems, links, st, segH, hasMore
}

// layoutFloatingTable 处理tblpPr浮动表格的精准参照定位、tblOverlap="never"防重叠、Z-order与跨页拆分
// 入参: tbl 表格指针, tableID 语义表格标识, colWidths 列宽切片, rowHeights 行高切片, cellsByRow 单元格排版矩阵, totalW 表格总宽度, contentL 当前栏左边界, availW 当前栏可用宽度
func (e *docxLayoutEngine) layoutFloatingTable(tbl *WordTable, tableID string, colWidths, rowHeights []float64, cellsByRow [][]docxCellLayout, totalW, contentL, availW float64) {
	pb := e.curPage
	tf := tbl.Floating
	pL, pR := e.pageContentX(pb)
	refL, refR := contentL, contentL+availW
	switch strings.ToLower(strings.TrimSpace(tf.HorzAnchor)) {
	case "page":
		refL, refR = 0, pb.width
	case "margin", "text":
		refL, refR = pL, pR
	}
	fx := refL + tf.X
	isEven := (pb.index+1)%2 == 0
	ah := strings.ToLower(strings.TrimSpace(tf.AlignH))
	if ah == "inside" {
		if isEven {
			ah = "right"
		} else {
			ah = "left"
		}
	} else if ah == "outside" {
		if isEven {
			ah = "left"
		} else {
			ah = "right"
		}
	}
	switch ah {
	case "left":
		fx = refL
	case "center":
		fx = refL + (refR-refL-totalW)*0.5
	case "right":
		fx = refR - totalW
	}
	totalH := 0.0
	for _, h := range rowHeights {
		totalH += h
	}
	refT, refB := pb.curY, pb.maxY
	switch strings.ToLower(strings.TrimSpace(tf.VertAnchor)) {
	case "page":
		refT, refB = 0, pb.height
	case "margin":
		refT, refB = pb.minY, pb.maxY
	}
	fy := refT + tf.Y
	av := strings.ToLower(strings.TrimSpace(tf.AlignV))
	if av == "inside" {
		if isEven {
			av = "bottom"
		} else {
			av = "top"
		}
	} else if av == "outside" {
		if isEven {
			av = "top"
		} else {
			av = "bottom"
		}
	}
	switch av {
	case "top":
		fy = refT
	case "center":
		fy = refT + (refB-refT-totalH)*0.5
	case "bottom":
		fy = refB - totalH
	}
	dL := tf.LeftFromText
	if !tf.HasLeftFromText && dL == 0 {
		dL = docxFloatWrapMargin
	}
	dR := tf.RightFromText
	if !tf.HasRightFromText && dR == 0 {
		dR = docxFloatWrapMargin
	}
	dT := tf.TopFromText
	if !tf.HasTopFromText && dT == 0 {
		dT = docxFloatWrapMargin
	}
	dB := tf.BottomFromText
	if !tf.HasBottomFromText && dB == 0 {
		dB = docxFloatWrapMargin
	}
	if strings.EqualFold(tf.Overlap, "never") {
		cand := gfxgo.RectXYWH(fx, fy, totalW, math.Min(totalH, math.Max(24.0, pb.maxY-pb.minY)))
		for iter := 0; iter < 16; iter++ {
			shifted := false
			for _, prev := range pb.placedFloats {
				if docxRectsOverlap(cand, prev) {
					fy = prev.Max.Y + math.Max(dT, 2.0)
					cand = gfxgo.RectXYWH(fx, fy, totalW, cand.Height())
					shifted = true
					break
				}
			}
			if !shifted {
				for _, ex := range pb.excludes {
					if docxRectsOverlap(cand, ex.rect) {
						fy = ex.rect.Max.Y + math.Max(dT, 2.0)
						cand = gfxgo.RectXYWH(fx, fy, totalW, cand.Height())
						shifted = true
						break
					}
				}
			}
			if !shifted {
				break
			}
		}
	}
	headerCount := 0
	headerH := 0.0
	for i := 0; i < len(tbl.Rows) && tbl.Rows[i].IsHeader; i++ {
		headerCount++
		headerH += rowHeights[i]
	}
	headerRows := make([]int, headerCount)
	for i := 0; i < headerCount; i++ {
		headerRows[i] = i
	}
	target := pb
	curY := fy
	ri := 0
	firstPage := true
	for ri < len(tbl.Rows) {
		if !firstPage {
			if e.balancingMode {
				e.balanceOverflow = true
				return
			}
			target = e.nextOrCreatePageAfter(target)
			curY = target.minY
		} else if curY+rowHeights[ri] > target.maxY+0.5 && curY > target.minY+0.5 && rowHeights[ri] <= target.maxY-target.minY {
			if e.balancingMode {
				e.balanceOverflow = true
				return
			}
			target = e.nextOrCreatePageAfter(target)
			curY = target.minY
			firstPage = false
		}
		if curY+rowHeights[ri] > target.maxY+0.5 && !tbl.Rows[ri].CantSplit {
			states := make([]*docxCellSplitState, len(cellsByRow[ri]))
			for ci, cl := range cellsByRow[ri] {
				states[ci] = &docxCellSplitState{cl: cl, blocks: docxFlattenBlocks(cl.cell.Blocks)}
			}
			firstPart := true
			zeroProgress := 0
			splitIter := 0
			for {
				splitIter++
				if splitIter > 10000 {
					break
				}
				if !firstPart {
					if e.balancingMode {
						e.balanceOverflow = true
						return
					}
					target = e.nextOrCreatePageAfter(target)
					curY = target.minY
					if headerCount > 0 && ri >= headerCount && curY+headerH < target.maxY-24.0 {
						he, hl, hs := e.emitTableSlice(tbl, tableID, colWidths, rowHeights, cellsByRow, headerRows, fx, curY)
						target.fgZFloats = append(target.fgZFloats, docxZElement{z: 1000, elems: he})
						target.links = append(target.links, hl...)
						target.tables = append(target.tables, hs)
						target.hasContent = true
						curY += headerH
					}
				}
				remH := math.Max(24.0, target.maxY-curY)
				prevProg := docxSnapshotSplitStates(states)
				se, sl, st, segH, hasMore := e.emitSplitTableRowBlocks(tbl, tableID, colWidths, states, remH, fx, curY, firstPart)
				curProg := docxSnapshotSplitStates(states)
				target.fgZFloats = append(target.fgZFloats, docxZElement{z: 1000, elems: se})
				target.links = append(target.links, sl...)
				target.tables = append(target.tables, st)
				target.hasContent = true
				bounds := gfxgo.RectXYWH(fx, curY, totalW, segH)
				target.placedFloats = append(target.placedFloats, bounds)
				pLT, pRT := e.pageContentX(target)
				exRect := gfxgo.Rect{
					Min: gfxgo.Pt(math.Max(pLT, fx-dL), curY-dT),
					Max: gfxgo.Pt(math.Min(pRT, fx+totalW+dR), curY+segH+dB),
				}
				target.excludes = append(target.excludes, docxFloatExclude{rect: exRect, wrap: "square", distL: dL, distR: dR})
				curY += segH
				firstPart = false
				if !hasMore {
					break
				}
				if docxSplitProgressEqual(prevProg, curProg) {
					zeroProgress++
					if zeroProgress >= 2 {
						break
					}
				} else {
					zeroProgress = 0
				}
			}
			ri++
			firstPage = false
			continue
		}
		var slice []int
		sliceH := 0.0
		if !firstPage && headerCount > 0 && ri >= headerCount && curY+headerH < target.maxY {
			slice = append(slice, headerRows...)
			sliceH += headerH
		}
		for ri < len(tbl.Rows) {
			groupEnd, groupH, _ := e.computeTableRowGroupSpan(tbl, cellsByRow, rowHeights, headerCount, headerH, target.maxY-target.minY, ri)
			if len(slice) > 0 && curY+sliceH+groupH > target.maxY+0.5 {
				break
			}
			for k := ri; k < groupEnd; k++ {
				slice = append(slice, k)
			}
			sliceH += groupH
			ri = groupEnd
		}
		if len(slice) == 0 {
			groupEnd, groupH, _ := e.computeTableRowGroupSpan(tbl, cellsByRow, rowHeights, headerCount, headerH, target.maxY-target.minY, ri)
			for k := ri; k < groupEnd; k++ {
				slice = append(slice, k)
			}
			sliceH = groupH
			ri = groupEnd
		}
		elems, links, st := e.emitTableSlice(tbl, tableID, colWidths, rowHeights, cellsByRow, slice, fx, curY)
		target.fgZFloats = append(target.fgZFloats, docxZElement{z: 1000, elems: elems})
		target.links = append(target.links, links...)
		target.tables = append(target.tables, st)
		target.hasContent = true
		bounds := gfxgo.RectXYWH(fx, curY, totalW, sliceH)
		target.placedFloats = append(target.placedFloats, bounds)
		pLT, pRT := e.pageContentX(target)
		exRect := gfxgo.Rect{
			Min: gfxgo.Pt(math.Max(pLT, fx-dL), curY-dT),
			Max: gfxgo.Pt(math.Min(pRT, fx+totalW+dR), curY+sliceH+dB),
		}
		target.excludes = append(target.excludes, docxFloatExclude{
			rect: exRect, wrap: "square", distL: dL, distR: dR,
		})
		firstPage = false
	}
}

// layoutFlowTable 执行正文表格的浮动定位、换栏重算列宽与对齐、块级跨页拆行、表头重复与语义表格输出
// 入参: tbl 表格指针, contentL 当前栏左边界, availW 当前栏可用宽度
func (e *docxLayoutEngine) layoutFlowTable(tbl *WordTable, contentL, availW float64) {
	if tbl == nil || len(tbl.Rows) == 0 {
		return
	}
	e.nextTableID++
	tableID := "tbl-" + strconv.Itoa(e.nextTableID)
	measuredW := availW
	colWidths, rowHeights, cellsByRow := e.measureTable(tbl, availW, tableID)
	if len(colWidths) == 0 {
		return
	}
	calcTotalW := func(cw []float64) float64 {
		s := 0.0
		for _, w := range cw {
			s += w
		}
		return s
	}
	totalW := calcTotalW(colWidths)
	pb := e.curPage
	if tbl.Floating != nil {
		e.layoutFloatingTable(tbl, tableID, colWidths, rowHeights, cellsByRow, totalW, contentL, availW)
		return
	}
	calcStartX := func(cL, aW, tW float64) float64 {
		sx := cL + tbl.Indent
		if tbl.RTL {
			sx = cL + (aW - tW) - tbl.Indent
		}
		switch strings.ToLower(tbl.Align) {
		case "center":
			if aW > tW {
				sx = cL + (aW-tW)*0.5
			}
		case "right":
			if aW > tW {
				sx = cL + (aW - tW)
				if tbl.RTL {
					sx -= tbl.Indent
				}
			}
		case "left":
			if tbl.RTL {
				sx = cL + tbl.Indent
			}
		}
		return sx
	}
	headerCount := 0
	headerH := 0.0
	recomputeHeaders := func() []int {
		headerCount = 0
		headerH = 0
		for i := 0; i < len(tbl.Rows) && tbl.Rows[i].IsHeader; i++ {
			headerCount++
			headerH += rowHeights[i]
		}
		hr := make([]int, headerCount)
		for i := 0; i < headerCount; i++ {
			hr[i] = i
		}
		return hr
	}
	headerRows := recomputeHeaders()
	startX := calcStartX(contentL, availW, totalW)
	remeasureForNewSpan := func() {
		contentL, availW = e.currentColSpan(pb)
		if math.Abs(availW-measuredW) > 0.5 {
			measuredW = availW
			colWidths, rowHeights, cellsByRow = e.measureTable(tbl, availW, tableID)
			totalW = calcTotalW(colWidths)
			headerRows = recomputeHeaders()
		}
		startX = calcStartX(contentL, availW, totalW)
	}
	if pb.hasContent {
		pb.curY += pb.prevAfter
	}
	avoidExcludesForRow := func(rowH float64) {
		if len(pb.excludes) == 0 {
			return
		}
		for iter := 0; iter < 8; iter++ {
			spans, pushedY := pb.computeEffectiveLineSpans(contentL, contentL+availW, pb.curY, rowH, 8.0)
			if pushedY > pb.curY {
				pb.curY = pushedY
				continue
			}
			best := docxHorizSpan{L: contentL, R: contentL + availW}
			if len(spans) > 0 {
				best = spans[0]
				for _, sp := range spans[1:] {
					if sp.R-sp.L > best.R-best.L {
						best = sp
					}
				}
			}
			spW := best.R - best.L
			if totalW <= spW+0.5 {
				startX = calcStartX(best.L, spW, totalW)
				return
			}
			nextY := pb.curY
			for _, ex := range pb.excludes {
				if pb.curY+rowH > ex.rect.Min.Y+0.5 && pb.curY < ex.rect.Max.Y-0.5 && ex.rect.Max.Y+1.0 > nextY {
					nextY = ex.rect.Max.Y + 1.0
				}
			}
			if nextY <= pb.curY+0.5 {
				return
			}
			pb.curY = nextY
		}
	}
	avoidExcludesForRow(rowHeights[0])
	pageAvail := pb.maxY - pb.minY
	if headerCount > 0 && headerCount < len(tbl.Rows) && pb.hasContent {
		firstGroupH := headerH + rowHeights[headerCount]
		if firstGroupH <= pageAvail && pb.curY+firstGroupH > pb.maxY+0.5 {
			pb = e.advanceColumnOrPage()
			if e.balancingMode && e.balanceOverflow {
				return
			}
			remeasureForNewSpan()
			avoidExcludesForRow(rowHeights[0])
			pageAvail = pb.maxY - pb.minY
		}
	}
	var curSlice []int
	curSliceH := 0.0
	flushSlice := func() {
		if len(curSlice) == 0 {
			return
		}
		elems, links, st := e.emitTableSlice(tbl, tableID, colWidths, rowHeights, cellsByRow, curSlice, startX, pb.curY)
		pb.bodyElements = append(pb.bodyElements, elems...)
		pb.links = append(pb.links, links...)
		pb.tables = append(pb.tables, st)
		pb.curY += curSliceH
		if pb.curY > pb.colMaxBottom {
			pb.colMaxBottom = pb.curY
		}
		if pb.colIdx >= 0 && pb.colIdx < len(pb.colBottoms) && pb.curY > pb.colBottoms[pb.colIdx] {
			pb.colBottoms[pb.colIdx] = pb.curY
		}
		pb.hasContent = true
		curSlice = nil
		curSliceH = 0
	}
	findMergeOrigin := func(origR, col int) *docxCellLayout {
		for r := origR - 1; r >= 0; r-- {
			for idx := range cellsByRow[r] {
				c := &cellsByRow[r][idx]
				if c.col == col && !c.cell.VMergeContinue {
					return c
				}
			}
		}
		return nil
	}
	rowHasPageBreakBefore := func(rowIdx int) bool {
		if rowIdx < 0 || rowIdx >= len(tbl.Rows) {
			return false
		}
		for _, cell := range tbl.Rows[rowIdx].Cells {
			blks := docxFlattenBlocks(cell.Blocks)
			if len(blks) > 0 && blks[0].Kind == "paragraph" && blks[0].Paragraph != nil && blks[0].Paragraph.PageBreakBefore {
				return true
			}
		}
		return false
	}
	rowHasKeepNext := func(rowIdx int) bool {
		if rowIdx < 0 || rowIdx >= len(tbl.Rows) {
			return false
		}
		for _, cell := range tbl.Rows[rowIdx].Cells {
			blks := docxFlattenBlocks(cell.Blocks)
			if len(blks) > 0 && blks[len(blks)-1].Kind == "paragraph" && blks[len(blks)-1].Paragraph != nil && blks[len(blks)-1].Paragraph.KeepNext {
				return true
			}
		}
		return false
	}
	activeVMerge := make(map[int]*docxCellSplitState)
	ri := 0
	for ri < len(tbl.Rows) {
		if rowHasPageBreakBefore(ri) && (pb.hasContent || len(curSlice) > 0) {
			flushSlice()
			if e.balancingMode {
				e.balanceOverflow = true
				return
			}
			e.finishColumnRegion(pb)
			pb = e.startPage(pb.secIdx, pb.sec)
			remeasureForNewSpan()
			pageAvail = pb.maxY - pb.minY
			if headerCount > 0 && ri >= headerCount && headerH < pageAvail-24.0 {
				curSlice = append(curSlice, headerRows...)
				curSliceH += headerH
			}
		}
		groupEnd := ri + 1
		hasOverlongVMerge := false
		if ri >= headerCount {
			maxSpanEnd := ri + 1
			for _, cl := range cellsByRow[ri] {
				if !cl.cell.VMergeContinue && cl.rowSpan > 1 {
					if end := ri + cl.rowSpan; end > maxSpanEnd {
						maxSpanEnd = end
					}
				}
			}
			if maxSpanEnd > groupEnd {
				spanH := 0.0
				for k := ri; k < min(maxSpanEnd, len(tbl.Rows)); k++ {
					spanH += rowHeights[k]
				}
				if spanH+headerH <= pageAvail {
					groupEnd = min(maxSpanEnd, len(tbl.Rows))
				} else {
					hasOverlongVMerge = true
				}
			}
			for groupEnd < len(tbl.Rows) && rowHasKeepNext(groupEnd-1) {
				nextH := 0.0
				for k := ri; k <= groupEnd; k++ {
					nextH += rowHeights[k]
				}
				if nextH+headerH > pageAvail {
					break
				}
				groupEnd++
			}
		}
		hasContinuingVMerge := false
		for _, cl := range cellsByRow[ri] {
			if cl.cell.VMergeContinue {
				if st, ok := activeVMerge[cl.col]; ok && st != nil && !st.done {
					hasContinuingVMerge = true
					break
				}
			}
		}
		groupH := 0.0
		for k := ri; k < groupEnd; k++ {
			groupH += rowHeights[k]
		}
		if hasContinuingVMerge {
			groupEnd = ri + 1
			groupH = rowHeights[ri]
		}
		canSplitRow := hasContinuingVMerge || (groupEnd == ri+1 && !tbl.Rows[ri].CantSplit && (hasOverlongVMerge || rowHeights[ri] > pageAvail+0.5 || ((pb.hasContent || len(curSlice) > 0) && pb.curY+curSliceH+rowHeights[ri] > pb.maxY+0.5 && pb.maxY-(pb.curY+curSliceH) >= 36.0)))
		if canSplitRow {
			flushSlice()
			if hasContinuingVMerge && tbl.Rows[ri].CantSplit && pb.hasContent && pb.curY+rowHeights[ri] > pb.maxY+0.5 && rowHeights[ri] <= pageAvail+0.5 {
				pb = e.advanceColumnOrPage()
				if e.balancingMode && e.balanceOverflow {
					return
				}
				remeasureForNewSpan()
				pageAvail = pb.maxY - pb.minY
				if headerCount > 0 && ri >= headerCount && headerH < pageAvail-24.0 {
					he, hl, hs := e.emitTableSlice(tbl, tableID, colWidths, rowHeights, cellsByRow, headerRows, startX, pb.curY)
					pb.bodyElements = append(pb.bodyElements, he...)
					pb.links = append(pb.links, hl...)
					pb.tables = append(pb.tables, hs)
					pb.curY += headerH
					pb.hasContent = true
				}
			}
			states := make([]*docxCellSplitState, len(cellsByRow[ri]))
			isLastRowOfVMerge := make([]bool, len(cellsByRow[ri]))
			for ci, cl := range cellsByRow[ri] {
				if cl.cell.VMergeContinue {
					orig := findMergeOrigin(ri, cl.col)
					if prevSt, ok := activeVMerge[cl.col]; ok && prevSt != nil && !prevSt.done {
						prevSt.cl.row = ri
						prevSt.cl.cell.VMergeContinue = false
						states[ci] = prevSt
					} else {
						states[ci] = &docxCellSplitState{
							cl:     cl,
							origin: orig,
							blocks: docxFlattenBlocks(cl.cell.Blocks),
						}
					}
					if orig == nil || ri+1 >= orig.row+orig.rowSpan {
						isLastRowOfVMerge[ci] = true
					}
					continue
				}
				st := &docxCellSplitState{
					cl:     cl,
					blocks: docxFlattenBlocks(cl.cell.Blocks),
				}
				states[ci] = st
				if cl.rowSpan > 1 {
					activeVMerge[cl.col] = st
				} else {
					delete(activeVMerge, cl.col)
					isLastRowOfVMerge[ci] = true
				}
			}
			syncSplitStatesWidth := func() {
				if ri >= len(cellsByRow) {
					return
				}
				for ci, st := range states {
					if ci < len(cellsByRow[ri]) {
						newW := cellsByRow[ri][ci].contentW
						if math.Abs(newW-st.cl.contentW) > 0.5 {
							st.cl.contentW = newW
							if st.curPara != nil && st.curLineIdx < len(st.curLines) {
								startItem := st.curLines[st.curLineIdx].startItem
								allItems := e.tokenizeParagraph(st.curPara)
								if startItem < len(allItems) {
									var barTabs []float64
									for _, ts := range st.curPara.TabStops {
										if ts.Align == "bar" {
											barTabs = append(barTabs, ts.Pos)
										}
									}
									remLines, _ := e.breakParagraphItems(st.curPara, allItems[startItem:], 0, math.Max(8.0, newW), 0, false, nil, true, barTabs)
									if len(remLines) > 0 {
										for k := range remLines {
											remLines[k].startItem += startItem
										}
										st.curLines = remLines
										st.curLineIdx = 0
									}
								}
							}
						}
					}
				}
			}
			firstPart := true
			zeroProgress := 0
			splitIter := 0
			for {
				splitIter++
				if splitIter > 10000 {
					break
				}
				if e.balancingMode && e.balanceOverflow {
					return
				}
				remH := pb.maxY - pb.curY
				if remH < 24.0 && pb.hasContent {
					pb = e.advanceColumnOrPage()
					if e.balancingMode && e.balanceOverflow {
						return
					}
					remeasureForNewSpan()
					syncSplitStatesWidth()
					pageAvail = pb.maxY - pb.minY
					if headerCount > 0 && ri >= headerCount && headerH < pageAvail-24.0 {
						he, hl, hs := e.emitTableSlice(tbl, tableID, colWidths, rowHeights, cellsByRow, headerRows, startX, pb.curY)
						pb.bodyElements = append(pb.bodyElements, he...)
						pb.links = append(pb.links, hl...)
						pb.tables = append(pb.tables, hs)
						pb.curY += headerH
						pb.hasContent = true
					}
					remH = pb.maxY - pb.curY
				}
				prevProg := docxSnapshotSplitStates(states)
				se, sl, st, segH, hasMore := e.emitSplitTableRowBlocks(tbl, tableID, colWidths, states, math.Max(remH, 24.0), startX, pb.curY, firstPart)
				curProg := docxSnapshotSplitStates(states)
				pb.bodyElements = append(pb.bodyElements, se...)
				pb.links = append(pb.links, sl...)
				pb.tables = append(pb.tables, st)
				pb.curY += segH
				if pb.curY > pb.colMaxBottom {
					pb.colMaxBottom = pb.curY
				}
				if pb.colIdx >= 0 && pb.colIdx < len(pb.colBottoms) && pb.curY > pb.colBottoms[pb.colIdx] {
					pb.colBottoms[pb.colIdx] = pb.curY
				}
				pb.hasContent = true
				firstPart = false
				needContinueThisRow := false
				for ci, cst := range states {
					if !cst.done {
						if isLastRowOfVMerge[ci] || ri+1 >= len(tbl.Rows) {
							needContinueThisRow = true
							break
						}
					}
				}
				if !hasMore || !needContinueThisRow {
					for ci, cst := range states {
						if isLastRowOfVMerge[ci] && cst.done {
							delete(activeVMerge, cst.cl.col)
						}
					}
					break
				}
				if docxSplitProgressEqual(prevProg, curProg) {
					zeroProgress++
					if zeroProgress >= 2 {
						break
					}
				} else {
					zeroProgress = 0
				}
				pb = e.advanceColumnOrPage()
				if e.balancingMode && e.balanceOverflow {
					return
				}
				remeasureForNewSpan()
				syncSplitStatesWidth()
				pageAvail = pb.maxY - pb.minY
				if headerCount > 0 && ri >= headerCount && headerH < pageAvail-24.0 {
					he, hl, hs := e.emitTableSlice(tbl, tableID, colWidths, rowHeights, cellsByRow, headerRows, startX, pb.curY)
					pb.bodyElements = append(pb.bodyElements, he...)
					pb.links = append(pb.links, hl...)
					pb.tables = append(pb.tables, hs)
					pb.curY += headerH
					pb.hasContent = true
				}
			}
			ri++
			continue
		}
		if (pb.hasContent || len(curSlice) > 0) && pb.curY+curSliceH+groupH > pb.maxY+0.5 {
			flushSlice()
			pb = e.advanceColumnOrPage()
			if e.balancingMode && e.balanceOverflow {
				return
			}
			remeasureForNewSpan()
			pageAvail = pb.maxY - pb.minY
			if headerCount > 0 && ri >= headerCount && headerH+groupH <= pageAvail {
				curSlice = append(curSlice, headerRows...)
				curSliceH += headerH
			}
		}
		for k := ri; k < groupEnd; k++ {
			curSlice = append(curSlice, k)
			curSliceH += rowHeights[k]
		}
		ri = groupEnd
	}
	flushSlice()
	pb.prevAfter = 0
	pb.prevStyleID = ""
	pb.prevBarTabs = nil
	pb.prevParaBdrKey = ""
}

// renderHeaderFooter 按首页不同、奇偶页不同、linkToPrevious继承与镜像页边距规则渲染页眉页脚
// 入参: pb 页面构建器指针, pageNum 当前显示页码, totalPages 文档总页数, secPages 当前节总页数
func (e *docxLayoutEngine) renderHeaderFooter(pb *docxPageBuilder, pageNum, totalPages, secPages int) {
	if pb == nil || pb.isBlankPad {
		return
	}
	sec := pb.hfSec
	if sec == nil {
		sec = pb.sec
	}
	if sec == nil {
		return
	}
	dispPage := e.displayPageNumber(pb, pageNum)
	hdr, ftr := e.resolveEffectiveHF(pb.hfSecIdx, sec, pb.pageInSec, dispPage)
	contentL, contentR := e.pageContentX(pb)
	availW := contentR - contentL
	var emitHFFloats func(blocks []WordBlock, anchorY float64) []WordBlock
	emitHFFloats = func(blocks []WordBlock, anchorY float64) []WordBlock {
		cleaned := make([]WordBlock, len(blocks))
		for i, blk := range blocks {
			cleaned[i].Kind = blk.Kind
			if blk.Paragraph != nil {
				cp := *blk.Paragraph
				cp.Runs = make([]WordRun, 0, len(blk.Paragraph.Runs))
				for _, r := range blk.Paragraph.Runs {
					if r.Image != nil && !r.Image.Inline {
						e.placeFloatObj(pb, docxFloatObj{image: r.Image}, contentL, contentR, anchorY, false)
						continue
					}
					if r.Shape != nil && !r.Shape.Inline {
						e.placeFloatObj(pb, docxFloatObj{shape: r.Shape}, contentL, contentR, anchorY, false)
						continue
					}
					if r.Chart != nil && !r.Chart.Inline {
						e.placeFloatObj(pb, docxFloatObj{chart: r.Chart}, contentL, contentR, anchorY, false)
						continue
					}
					if r.SmartArt != nil && !r.SmartArt.Inline {
						e.placeFloatObj(pb, docxFloatObj{smartArt: r.SmartArt}, contentL, contentR, anchorY, false)
						continue
					}
					if r.VML != nil && !r.VML.Inline {
						e.placeFloatObj(pb, docxFloatObj{vml: r.VML}, contentL, contentR, anchorY, false)
						continue
					}
					cp.Runs = append(cp.Runs, r)
				}
				cleaned[i].Paragraph = &cp
			} else if blk.SDT != nil {
				sc := *blk.SDT
				if len(blk.SDT.Blocks) > 0 {
					sc.Blocks = emitHFFloats(blk.SDT.Blocks, anchorY)
				}
				cleaned[i].SDT = &sc
			} else {
				cleaned[i].Table = blk.Table
				cleaned[i].AltChunk = blk.AltChunk
			}
		}
		return cleaned
	}
	if hdr != nil && len(hdr.Blocks) > 0 {
		hy := sec.HeaderDist
		if hy <= 0 {
			hy = docxDefaultHeaderDist
		}
		resolved := e.cloneBlocksWithFieldsExt(hdr.Blocks, pb, pageNum, totalPages, secPages)
		resolved = emitHFFloats(resolved, hy)
		_, elems, links, _ := e.layoutConstrainedBlocks(resolved, availW, "", 0, 0)
		pb.hfElements = append(pb.hfElements, e.translateElementsForPage(pb, elems, contentL, hy, false)...)
		for _, lk := range links {
			lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+contentL, lk.Bounds.Min.Y+hy, lk.Bounds.Width(), lk.Bounds.Height())
			pb.links = append(pb.links, lk)
		}
	}
	if ftr != nil && len(ftr.Blocks) > 0 {
		fDist := sec.FooterDist
		if fDist <= 0 {
			fDist = docxDefaultFooterDist
		}
		resolved := e.cloneBlocksWithFieldsExt(ftr.Blocks, pb, pageNum, totalPages, secPages)
		resolved = emitHFFloats(resolved, pb.height-fDist)
		fh, elems, links, _ := e.layoutConstrainedBlocks(resolved, availW, "", 0, 0)
		fy := pb.height - fDist - fh
		if fy < pb.minY {
			fy = pb.minY
		}
		pb.hfElements = append(pb.hfElements, e.translateElementsForPage(pb, elems, contentL, fy, false)...)
		for _, lk := range links {
			lk.Bounds = gfxgo.RectXYWH(lk.Bounds.Min.X+contentL, lk.Bounds.Min.Y+fy, lk.Bounds.Width(), lk.Bounds.Height())
			pb.links = append(pb.links, lk)
		}
	}
}

// computeEffectiveLineSpans 返回当前页浮动排除后单行可用的多段水平区间与推进后的Y坐标
// 入参: baseL 基础左边界, baseR 基础右边界, y 当前行纵坐标, h 当前行高度, minSpanW 最小有效绕排通道宽度
// 返回: []docxHorizSpan 可用水平区间切片, float64 推进后纵坐标
func (pb *docxPageBuilder) computeEffectiveLineSpans(baseL, baseR, y, h, minSpanW float64) ([]docxHorizSpan, float64) {
	return docxComputeExcludesSpans(pb.excludes, baseL, baseR, y, h, minSpanW)
}

// clearFloatsY 按w:br的clear属性(left/right/all)计算越过对应侧浮动对象底部的目标纵坐标
// 入参: baseL 基础左边界, baseR 基础右边界, curY 当前纵坐标, side 清除绕排侧向标识
// 返回: float64 越过浮动区后的纵坐标
func (pb *docxPageBuilder) clearFloatsY(baseL, baseR, curY float64, side string) float64 {
	if len(pb.excludes) == 0 || side == "" || side == "none" {
		return curY
	}
	mid := 0.5 * (baseL + baseR)
	best := curY
	for _, ex := range pb.excludes {
		if ex.rect.Max.Y <= curY {
			continue
		}
		match := true
		switch side {
		case "left":
			match = ex.rect.Min.X < mid
		case "right":
			match = ex.rect.Max.X > mid
		}
		if match && ex.rect.Max.Y+1.0 > best {
			best = ex.rect.Max.Y + 1.0
		}
	}
	return best
}
