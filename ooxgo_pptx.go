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
	"encoding/binary"
	"errors"
	"fmt"
	"image"
	"image/color"
	"image/png"
	"math"
	"os"
	"path"
	"sort"
	"strconv"
	"strings"
	"sync"
	"time"
	"unicode"
	"unicode/utf8"
	"weak"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// PPTX默认幻灯片尺寸、文本框边距及ECMA-376关系与内容类型常量
const (
	pptxDefaultWidthPt             = 960.0
	pptxDefaultHeightPt            = 540.0
	pptxDefaultNotesWidthPt        = 540.0
	pptxDefaultNotesHeightPt       = 720.0
	pptxDefaultInsetLR             = 7.2
	pptxDefaultInsetTB             = 3.6
	pptxDefaultFontSizePt          = 18.0
	pptxDefaultLineSpacing         = 1.0
	pptxDefaultTabSizePt           = 72.0
	pptxMaxGroupDepth              = 64
	pptxMaxTimingDepth             = 64
	pptxMaxTimingNodes             = 16384
	pptxRelTypeSlide               = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
	pptxRelTypeSlideLayout         = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideLayout"
	pptxRelTypeSlideMaster         = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slideMaster"
	pptxRelTypeNotesMaster         = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesMaster"
	pptxRelTypeHandoutMaster       = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/handoutMaster"
	pptxRelTypePresProps           = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/presProps"
	pptxRelTypeViewProps           = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/viewProps"
	pptxRelTypeTableStyles         = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles"
	pptxRelTypeFont                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"
	pptxRelTypeAudio               = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/audio"
	pptxRelTypeVideo               = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/video"
	pptxRelTypeMedia               = "http://schemas.microsoft.com/office/2007/relationships/media"
	pptxRelTypePackage             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
	pptxRelTypeOLEObject           = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"
	pptxNSRStrict                  = "http://purl.oclc.org/ooxml/officeDocument/relationships"
	pptxNSA14                      = "http://schemas.microsoft.com/office/drawing/2010/main"
	pptxNSP14                      = "http://schemas.microsoft.com/office/powerpoint/2010/main"
	pptxNSP159                     = "http://schemas.microsoft.com/office/powerpoint/2015/09/main"
	pptxNSP188                     = "http://schemas.microsoft.com/office/powerpoint/2018/8/main"
	pptxNSMC                       = "http://schemas.openxmlformats.org/markup-compatibility/2006"
	pptxNSASVG                     = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
	pptxSVGBlipExtURI              = "{96DAC541-7B7A-43D3-8B79-37D633B846F1}"
	pptxSectionLstExtURI           = "{521415D9-36F7-43E2-AB2F-B90AF26B5E84}"
	pptxRelTypeComments            = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
	pptxRelTypeCommentAuthors      = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/commentAuthors"
	pptxRelTypeModernComments      = "http://schemas.microsoft.com/office/2018/10/relationships/comments"
	pptxRelTypeModernAuthors       = "http://schemas.microsoft.com/office/2018/10/relationships/authors"
	pptxRelTypeChartStyle          = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
	pptxRelTypeChartColorStyle     = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
	pptxCTSlide                    = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
	pptxCTSlideLayout              = "application/vnd.openxmlformats-officedocument.presentationml.slideLayout+xml"
	pptxCTSlideMaster              = "application/vnd.openxmlformats-officedocument.presentationml.slideMaster+xml"
	pptxCTNotesMaster              = "application/vnd.openxmlformats-officedocument.presentationml.notesMaster+xml"
	pptxCTHandoutMaster            = "application/vnd.openxmlformats-officedocument.presentationml.handoutMaster+xml"
	pptxCTNotesSlide               = "application/vnd.openxmlformats-officedocument.presentationml.notesSlide+xml"
	pptxCTTheme                    = "application/vnd.openxmlformats-officedocument.theme+xml"
	pptxCTThemeOverride            = "application/vnd.openxmlformats-officedocument.themeOverride+xml"
	pptxCTPresProps                = "application/vnd.openxmlformats-officedocument.presentationml.presProps+xml"
	pptxCTViewProps                = "application/vnd.openxmlformats-officedocument.presentationml.viewProps+xml"
	pptxCTTableStyles              = "application/vnd.openxmlformats-officedocument.presentationml.tableStyles+xml"
	pptxCTComments                 = "application/vnd.openxmlformats-officedocument.presentationml.comments+xml"
	pptxCTCommentAuthors           = "application/vnd.openxmlformats-officedocument.presentationml.commentAuthors+xml"
	pptxCTModernComments           = "application/vnd.ms-powerpoint.comments+xml"
	pptxCTModernAuthors            = "application/vnd.ms-powerpoint.authors+xml"
	pptxCTChartStyle               = "application/vnd.ms-office.chartstyle+xml"
	pptxCTChartColorStyle          = "application/vnd.ms-office.chartcolorstyle+xml"
	pptxCTFontData                 = "application/x-fontdata"
	pptxCTExcelPackage             = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
	pptxCTTableURI                 = "http://schemas.openxmlformats.org/drawingml/2006/table"
	pptxNSP15                      = "http://schemas.microsoft.com/office/powerpoint/2012/main"
	pptxNSP16                      = "http://schemas.microsoft.com/office/powerpoint/2015/main"
	pptxNSAM3D                     = "http://schemas.microsoft.com/office/drawing/2017/model3d"
	pptxGuideExtURI                = "{27BBF7A9-308A-43DC-89C8-2F10F3537804}"
	pptxCreationIDExtURI           = "{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"
	pptxRelTypeMediaCaption        = "http://schemas.microsoft.com/office/2018/10/relationships/mediaCaption"
	pptxMediaCaptionExtURI         = "{C809E6BB-EFED-4CB3-B8DF-B2B1F0674C0E}"
	pptxRelTypeThemeVariantManager = "http://schemas.microsoft.com/office/2012/relationships/themeVariantManager"
	pptxRelTypeThemeVariant        = "http://schemas.microsoft.com/office/2012/relationships/themeVariant"
	pptxCTThemeVariantManager      = "application/vnd.ms-powerpoint.themeVariantManager+xml"
	pptxNSTV                       = "http://schemas.microsoft.com/office/thememl/2012/main"
	pptxCTWebVTT                   = "text/vtt"
	pptxCTTTML                     = "application/ttml+xml"
	pptxMinSlideID                 = 256
	pptxMaxSlideID                 = 2147483647
)

// PPTX默认颜色映射表、直连字体初始化锁及自动编号本地化字符表
var (
	pptxDirectFontInitMu sync.Mutex
	pptxDefaultClrMap    = map[string]string{
		"bg1":      "lt1",
		"tx1":      "dk1",
		"bg2":      "lt2",
		"tx2":      "dk2",
		"accent1":  "accent1",
		"accent2":  "accent2",
		"accent3":  "accent3",
		"accent4":  "accent4",
		"accent5":  "accent5",
		"accent6":  "accent6",
		"hlink":    "hlink",
		"folHlink": "folHlink",
	}
	pptxChsDigits                     = []string{"零", "一", "二", "三", "四", "五", "六", "七", "八", "九"}
	pptxChtDigits                     = []string{"零", "壹", "貳", "參", "肆", "伍", "陸", "柒", "捌", "玖"}
	pptxArabicAlpha                   = []rune("أبتثجحخدذرزسشصضطظعغفقكلمنهوي")
	pptxArabicAbjad                   = []rune("أبجدهوزحطيكلمنسعفصقرشتثخذضظغ")
	pptxHebrewAlpha                   = []rune("אבגדהוזחטיכלמנסעפצקרשת")
	pptxHindiAlpha                    = []rune("अआइईउऊऋएऐओऔकखगघङचछजझञटठडढणतथदधनपफबभमयरलवशषसह")
	pptxHindiAlpha1                   = []rune("कखगघङचछजझञटठडढणतथदधनपफबभमयरलवशषसह")
	pptxThaiAlpha                     = []rune("กขคฆงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ")
	pptxHindiNum                      = []rune("०१२३४५६७८९")
	pptxThaiNum                       = []rune("๐๑๒๓๔๕๖๗๘๙")
	_               tableExtractor    = (*pptxProvider)(nil)
	_               pagesInfoProvider = (*pptxProvider)(nil)
)

// PresentationProtection 表示PPTX演示文稿的只读修改保护口令与哈希校验配置
type PresentationProtection struct {
	Password []byte
	Hash     ProtectionHash
}

// SlideAction 表示DrawingML<a:hlinkClick>或<a:hlinkMouseOver>完整动作、超链接与音效配置
type SlideAction struct {
	URI         string
	Action      string
	Tooltip     string
	TargetFrame string
	SoundName   string
	SoundData   []byte
	SoundFormat string
	Highlight   *bool
	EndSound    bool
	History     *bool
}

// SlideBackgroundRef 表示引用主题背景填充样式列表槽位的<p:bgRef>背景配置
type SlideBackgroundRef struct {
	Index       int
	Color       *gfxgo.Color
	SchemeColor string
}

// SlideHeaderFooter 表示母版、版式或幻灯片<p:hf>页眉页脚占位符显隐控制配置
type SlideHeaderFooter struct {
	SlideNumber *bool
	Footer      *bool
	DateTime    *bool
	Header      *bool
}

// SlideHeaderFooterConfig 表示幻灯片或演示文稿页眉、页脚、日期与幻灯片编号的统一配置
type SlideHeaderFooterConfig struct {
	ShowDateTime     *bool
	DateTimeText     string
	ShowFooter       *bool
	FooterText       string
	ShowSlideNumber  *bool
	ShowHeader       *bool
	HeaderText       string
	HideOnTitleSlide *bool
}

// SlideTextLevelStyle 表示母版或文本框文本样式链中单个大纲层级(0-8)的完整段落与字符默认样式
type SlideTextLevelStyle struct {
	Align             string
	FontAlign         string
	IndentLeft        float64
	IndentRight       float64
	FirstLine         float64
	SpaceBefore       float64
	SpaceBeforePct    float64
	SpaceAfter        float64
	SpaceAfterPct     float64
	LineSpacing       float64
	LineSpacingPt     float64
	Bullet            string
	BulletAutoType    string
	BulletStartAt     int
	BulletFont        string
	BulletColor       *gfxgo.Color
	BulletSizePct     float64
	BulletSizePt      float64
	BulletImage       []byte
	BulletImageFormat string
	BulletNone        bool
	TabStops          []SlideTabStop
	RTL               *bool
	FontFamily        string
	FontEastAsia      string
	FontCS            string
	FontSize          float64
	Bold              *bool
	Italic            *bool
	Underline         *bool
	UnderlineStyle    string
	UnderlineColor    *gfxgo.Color
	Strikeout         *bool
	DoubleStrike      *bool
	Cap               string
	CharSpacing       float64
	Color             *gfxgo.Color
	SchemeColor       string
	Stroke            *SceneStroke
	Effects           *SceneEffects
}

// SlideTextStyle 表示母版TitleStyle/BodyStyle/OtherStyle/DefaultTextStyle或占位符lstStyle的默认与9级大纲文本样式链
type SlideTextStyle struct {
	Default *SlideTextLevelStyle
	Levels  [9]*SlideTextLevelStyle
}

// SlideAnimKeyframe 表示<p:anim>关键帧列表<p:tavLst>中的单个时间值点
type SlideAnimKeyframe struct {
	Time        string
	Formula     string
	Value       string
	ValueType   string
	SchemeColor string
}

// SlideAnimTrack 表示单个<p:anim>属性动画轨道及其关键帧列表
type SlideAnimTrack struct {
	AttrName  string
	CalcMode  string
	ValueType string
	Keyframes []SlideAnimKeyframe
}

// SlideTimeCond 表示<p:timing>中单个时间触发或终止条件（支持evt/delay/spTgt/tn/sldTgt与onMediaBookmark）
type SlideTimeCond struct {
	Event            string
	DelayMs          int
	DelayIndefinite  bool
	TargetShapeID    uint32
	TargetTimeNodeID int
	TargetSlide      bool
	MediaBookmark    string
}

// SlideTimeNode 表示<p:timing>中完整的嵌套时间轴容器节点树（支持par/seq/excl/audio/video及stCondLst/endCondLst）
type SlideTimeNode struct {
	ID                 int
	Kind               string
	NodeType           string
	PresetClass        string
	PresetID           int
	PresetSubtype      int
	DurationMs         int
	DurationIndefinite bool
	Fill               string
	Restart            string
	RepeatCount        string
	Accel              float64
	Decel              float64
	AutoReverse        bool
	TargetShapeID      uint32
	StartConds         []SlideTimeCond
	EndConds           []SlideTimeCond
	Children           []*SlideTimeNode
}

// SlideBuildEntry 表示<p:timing><p:bldLst>中的单条构建配置（覆盖bldP/bldDgm/bldOleChart/bldGraphic全部属性）
type SlideBuildEntry struct {
	Kind              string
	ShapeID           uint32
	GroupID           uint32
	Build             string
	BuildLevel        int
	AnimateBackground *bool
	Reverse           bool
	AutoAdvanceMs     int
	HasAutoAdvance    bool
	SubBuild          string
}

// SlideStyleRefItem 表示<p:style>中的单个主题样式引用条目（fillRef/lnRef/effectRef/fontRef）
type SlideStyleRefItem struct {
	Index       int
	FontIndex   string
	Color       *gfxgo.Color
	SchemeColor string
}

// SlideShapeStyleRef 表示形状<p:style>中的四项主题样式引用（用于切换主题后重新求值）
type SlideShapeStyleRef struct {
	FillRef   *SlideStyleRefItem
	LineRef   *SlideStyleRefItem
	EffectRef *SlideStyleRefItem
	FontRef   *SlideStyleRefItem
}

// SlideAnimation 表示幻灯片中单个对象的结构化动画效果配置
type SlideAnimation struct {
	TargetShapeID          uint32
	EffectClass            string
	PresetID               int
	PresetSubtype          int
	Direction              string
	Trigger                string
	TriggerEvent           string
	TriggerShapeID         uint32
	TriggerBookmark        string
	BuildLevel             string
	BuildGroupID           uint32
	BuildParagraphLevel    int
	AnimateBackground      *bool
	ReverseOrder           bool
	AutoAdvanceMs          int
	HasAutoAdvance         bool
	Exclusive              bool
	EndConds               []SlideTimeCond
	DurationMs             int
	DelayMs                int
	PathData               string
	MotionOrigin           string
	MotionPathEditMode     string
	MotionRelAngle         float64
	RepeatCount            string
	SoundData              []byte
	SoundName              string
	Accel                  float64
	Decel                  float64
	AutoReverse            bool
	AfterEffect            string
	DimColor               *gfxgo.Color
	DimSchemeColor         string
	ByX                    float64
	ByY                    float64
	Angle                  float64
	ColorSpace             string
	ColorDirection         string
	FromColor              *gfxgo.Color
	FromSchemeColor        string
	ByColor                *[3]float64
	TargetColor            *gfxgo.Color
	TargetSchemeColor      string
	AttrName               string
	CalcMode               string
	ValueType              string
	Keyframes              []SlideAnimKeyframe
	Tracks                 []SlideAnimTrack
	Transition             string
	Filter                 string
	CmdType                string
	Command                string
	SubTargetType          string
	SubTargetBuild         string
	SubTargetLevel         int
	SubTargetSeriesIndex   *int
	SubTargetCategoryIndex *int
	SubTargetID            string
	ParagraphStart         uint32
	ParagraphEnd           uint32
	HasParagraphRange      bool
	IterateDelayPct        float64
	soundRID               string
	rawParXML              []byte
	origSnap               string
	origDirKey             string
	origTopTrackSig        string
	origTracksSig          string
	dimColorSpec           dmlColorSpec
	fromColorSpec          dmlColorSpec
	targetColorSpec        dmlColorSpec
}

// SlideSection 表示演示文稿中的幻灯片分节定义（对应p14:sectionLst）
type SlideSection struct {
	ID           string
	Name         string
	SlideIndices []int
}

// PresentationCustomShow 表示演示文稿中的自定义放映方案（对应p:custShowLst）
type PresentationCustomShow struct {
	ID           uint32
	Name         string
	SlideIndices []int
}

// PresentationProperties 表示ppt/presProps.xml放映类型、循环、旁白、动画、笔色与打印控制配置
type PresentationProperties struct {
	ShowType          string
	Loop              bool
	ShowNarration     *bool
	ShowAnimation     *bool
	UseTimings        *bool
	PenColor          *gfxgo.Color
	ShowSlides        string
	StartSlide        int
	EndSlide          int
	CustomShowID      *uint32
	PrintWhat         string
	PrintColorMode    string
	FrameSlides       *bool
	PrintHiddenSlides *bool
	ScaleToFitPaper   *bool
}

// PresentationPrintOptions 控制自定义放映筛选、打印色彩模式、外框与多页讲义自动分页渲染参数
type PresentationPrintOptions struct {
	CustomShowName  string
	CustomShowID    *uint32
	SlideRangeStart int
	SlideRangeEnd   int
	IncludeHidden   *bool
	SlidesPerPage   int
	HandoutOrder    string
	FrameSlides     *bool
	ColorMode       string
}

// SlideGuide 表示幻灯片、版式、母版或视图中的辅助参考线（支持Office 2013+彩色参考线）
type SlideGuide struct {
	ID          uint32
	Orientation string
	Position    float64
	Color       *gfxgo.Color
}

// PresentationViewProperties 表示ppt/viewProps.xml视图模式、批注可见性、缩放比例、参考线与网格间距配置
type PresentationViewProperties struct {
	LastView       string
	ShowComments   *bool
	SlideViewScale int
	NotesViewScale int
	GridSpacingX   float64
	GridSpacingY   float64
	Guides         []SlideGuide
	extLstXML      []byte
}

// SlideNotesMaster 表示演示文稿备注母版（ppt/notesMasters/notesMaster1.xml）
type SlideNotesMaster struct {
	Theme         *Theme
	ColorMap      map[string]string
	Background    *ScenePaint
	BackgroundRef *SlideBackgroundRef
	HeaderFooter  *SlideHeaderFooter
	NotesStyle    *SlideTextStyle
	Placeholders  []*SlideElement
	Elements      []SlideElement
	partPath      string
	themePath     string
	rawXML        []byte
	extLstXML     []byte
	cSldExtLstXML []byte
	extRels       []opcRel
	extParts      map[string]OPCPart
	owner         *Presentation
}

// SlideHandoutMaster 表示演示文稿讲义母版（ppt/handoutMasters/handoutMaster1.xml）
type SlideHandoutMaster struct {
	Theme         *Theme
	ColorMap      map[string]string
	Background    *ScenePaint
	BackgroundRef *SlideBackgroundRef
	HeaderFooter  *SlideHeaderFooter
	Order         string
	Placeholders  []*SlideElement
	Elements      []SlideElement
	partPath      string
	themePath     string
	rawXML        []byte
	extLstXML     []byte
	cSldExtLstXML []byte
	extRels       []opcRel
	extParts      map[string]OPCPart
	owner         *Presentation
}

// SlideGeometryGuide 表示DrawingML自定义几何<a:avLst>或<a:gdLst>中的单个命名导引公式
type SlideGeometryGuide struct {
	Name    string
	Formula string
}

// SlideGeometryTextRect 表示DrawingML自定义几何<a:rect>文本框边界公式表达式
type SlideGeometryTextRect struct {
	Left   string
	Top    string
	Right  string
	Bottom string
}

// SlideCustomGeometryCmd 表示DrawingML自定义几何子路径中的单条矢量绘图指令
type SlideCustomGeometryCmd struct {
	Kind       string
	Points     [][2]string
	WR         string
	HR         string
	StartAngle string
	SwingAngle string
}

// SlideCustomGeometryPath 表示DrawingML自定义几何<a:pathLst>中的单条子路径定义
type SlideCustomGeometryPath struct {
	Width       float64
	Height      float64
	Fill        string
	Stroke      bool
	ExtrusionOK bool
	Commands    []SlideCustomGeometryCmd
}

// SlideGeometryAdjustHandle 表示DrawingML自定义几何<a:ahLst>中的二维直角或极坐标调整手柄定义
type SlideGeometryAdjustHandle struct {
	Kind          string
	PosX          string
	PosY          string
	GuideRefX     string
	MinX          string
	MaxX          string
	GuideRefY     string
	MinY          string
	MaxY          string
	GuideRefR     string
	MinR          string
	MaxR          string
	GuideRefAngle string
	MinAngle      string
	MaxAngle      string
}

// SlideGeometryConnectionSite 表示DrawingML自定义几何<a:cxnLst>中的单个连接点角度与坐标表达式
type SlideGeometryConnectionSite struct {
	Angle string
	PosX  string
	PosY  string
}

// SlideCustomGeometry 表示ECMA-376<a:custGeom>完整自定义几何导引公式、调整手柄、连接点与路径定义
type SlideCustomGeometry struct {
	AdjustValues    []SlideGeometryGuide
	Guides          []SlideGeometryGuide
	AdjustHandles   []SlideGeometryAdjustHandle
	ConnectionSites []SlideGeometryConnectionSite
	TextRect        *SlideGeometryTextRect
	Paths           []SlideCustomGeometryPath
}

// SlideMediaBookmark 表示音视频媒体中的命名时间书签（对应<p14:bmkLst>）
type SlideMediaBookmark struct {
	Name   string
	TimeMs int
}

// SlideMediaCaption 表示音视频媒体关联的WebVTT或TTML字幕轨部件
type SlideMediaCaption struct {
	Label  string
	Lang   string
	Format string
	Data   []byte
}

// SlideMedia 表示幻灯片中嵌入或外链的音频或视频媒体资源及封面、音量、裁剪、淡入淡出、书签、字幕、全屏与播放控制属性
type SlideMedia struct {
	Kind             string
	Data             []byte
	Format           string
	ExternalURI      string
	PosterData       []byte
	PosterFormat     string
	AutoPlay         bool
	Loop             bool
	Volume           float64
	TrimStartMs      int
	TrimEndMs        int
	FadeInMs         int
	FadeOutMs        int
	PlayAcrossSlides bool
	HideDuringShow   bool
	FullScreen       bool
	Bookmarks        []SlideMediaBookmark
	Captions         []SlideMediaCaption
	EndConds         []SlideTimeCond
}

// PresentationEmbeddedFont 表示演示文稿内嵌字体资源及其家族名、字形样式与原始字体字节
type PresentationEmbeddedFont struct {
	Family string
	Style  string
	Data   []byte
	Subset bool
}

// SlideLayout 表示母版下的单个幻灯片版式定义、背景画刷、颜色与主题覆盖、页眉页脚、参考线、非占位符装饰元素与占位符模板
type SlideLayout struct {
	Name                            string
	MatchingName                    string
	Type                            string
	Background                      *ScenePaint
	BackgroundRef                   *SlideBackgroundRef
	ColorMapOverride                map[string]string
	ResetColorMap                   bool
	ThemeOverride                   *Theme
	ShowMasterShapes                *bool
	ShowMasterPlaceholderAnimations *bool
	UserDrawn                       *bool
	HeaderFooter                    *SlideHeaderFooter
	Guides                          []SlideGuide
	Placeholders                    []*SlideElement
	Elements                        []SlideElement
	Transition                      *SlideTransition
	Animations                      []SlideAnimation
	TimingRoot                      *SlideTimeNode
	BuildList                       []SlideBuildEntry
	partPath                        string
	themeOvrPath                    string
	rawXML                          []byte
	extLstXML                       []byte
	cSldExtLstXML                   []byte
	extRels                         []opcRel
	extParts                        map[string]OPCPart
}

// SlideMaster 表示演示文稿中的单个幻灯片母版、独立主题、颜色映射、文本样式链、背景画刷、参考线、装饰元素与关联版式列表
type SlideMaster struct {
	Name          string
	Theme         *Theme
	ColorMap      map[string]string
	Background    *ScenePaint
	BackgroundRef *SlideBackgroundRef
	TitleStyle    *SlideTextStyle
	BodyStyle     *SlideTextStyle
	OtherStyle    *SlideTextStyle
	HeaderFooter  *SlideHeaderFooter
	Guides        []SlideGuide
	Layouts       []*SlideLayout
	Placeholders  []*SlideElement
	Elements      []SlideElement
	Transition    *SlideTransition
	Animations    []SlideAnimation
	TimingRoot    *SlideTimeNode
	BuildList     []SlideBuildEntry
	partPath      string
	themePath     string
	rawXML        []byte
	extLstXML     []byte
	cSldExtLstXML []byte
	extRels       []opcRel
	extParts      map[string]OPCPart
	owner         *Presentation
}

// SlideCommentMention 表示现代线程批注中的@mention用户提及信息
type SlideCommentMention struct {
	Name   string
	UserID string
}

// SlideComment 表示幻灯片中的传统批注或Office 365现代线程批注（含形状/文本/表格单元格锚点、富文本段落、@mention、嵌套回复与解决状态）
type SlideComment struct {
	ID              string
	Author          string
	Initials        string
	AuthorID        string
	UserID          string
	ProviderID      string
	CreationID      string
	Date            string
	Position        gfxgo.Point
	AnchorShapeID   uint32
	AnchorTextStart int
	AnchorTextLen   int
	HasTextAnchor   bool
	AnchorTableRow  int
	AnchorTableCol  int
	HasTableAnchor  bool
	Text            string
	Paragraphs      []SlideParagraph
	Mentions        []SlideCommentMention
	Status          string
	Threaded        bool
	ParentID        string
	Replies         []SlideComment
	rawAnchorXML    []byte
	origAnchorSnap  string
	origTextSnap    string
	origParasSnap   string
}

// SlideTransition 表示幻灯片切换效果（支持标准ECMA-376切换、p14/p15/p159平滑Morph与预设切换、全量方向/辐条/黑场/分割/缩放/碎纸/棱镜参数与切换音效）
type SlideTransition struct {
	Type            string
	Preset          string
	Speed           string
	DurationMs      int
	AdvanceClick    *bool
	AdvanceAfterMs  int
	HasAdvanceAfter bool
	Direction       string
	MorphOption     string
	WheelSpokes     int
	ThroughBlack    *bool
	SplitDir        string
	ZoomDir         string
	ShredPattern    string
	PrismIsContent  *bool
	SoundName       string
	SoundData       []byte
	SoundFormat     string
	LoopSound       bool
	EndSound        bool
	// RawXML 保存原始幻灯片切换XML字节以供未修改时原样透传与高级原始XML扩展
	RawXML   []byte
	rawSnap  string
	soundRID string
}

// pptxDirectFontState 保存内存直连渲染复用的并发安全字体目录缓存状态
type pptxDirectFontState struct {
	mu   sync.Mutex
	cat  *fontCatalog
	fp   [32]byte
	init bool
}

// Presentation 表示PPTX演示文稿结构化文档模型
type Presentation struct {
	Width                               float64
	Height                              float64
	SlideSizeType                       string
	NotesWidth                          float64
	NotesHeight                         float64
	FirstSlideNum                       int
	HasFirstSlideNum                    bool
	ShowSpecialPlaceholdersOnTitleSlide *bool
	RTL                                 bool
	StrictFirstAndLastChars             *bool
	Properties                          DocumentProperties
	Theme                               *Theme
	ThemeVariants                       []ThemeVariant
	DefaultTextStyle                    *SlideTextStyle
	Protection                          *PresentationProtection
	Masters                             []*SlideMaster
	NotesMaster                         *SlideNotesMaster
	HandoutMaster                       *SlideHandoutMaster
	PresentationProperties              *PresentationProperties
	ViewProperties                      *PresentationViewProperties
	TableStyles                         []SlideTableStyleDef
	DefaultTableStyleID                 string
	Sections                            []SlideSection
	CustomShows                         []PresentationCustomShow
	EmbeddedFonts                       []PresentationEmbeddedFont
	Slides                              []*Slide
	srcPkg                              *opcPackage
	srcPresPath                         string
	origThemeSnap                       [32]byte
	origThemeVarsSnap                   [32]byte
	origMastersSnap                     [32]byte
	origTableStylesSnap                 [32]byte
	origPresPropsSnap                   [32]byte
	origViewPropsSnap                   [32]byte
	origSectionsSnap                    [32]byte
	origCustShowsSnap                   [32]byte
	origNotesMasterSnap                 [32]byte
	origHandoutMasterSnap               [32]byte
	origDefTxStyleSnap                  [32]byte
	hasOrigMetaSnap                     bool
	directFont                          *pptxDirectFontState
	extLstXML                           []byte
	extRels                             []opcRel
	extParts                            map[string]OPCPart
}

// Slide 表示演示文稿中的单张幻灯片
type Slide struct {
	Name                            string
	LayoutName                      string
	Hidden                          bool
	ShowMasterShapes                *bool
	ShowMasterPlaceholderAnimations *bool
	HeaderFooter                    *SlideHeaderFooter
	ColorMapOverride                map[string]string
	ResetColorMap                   bool
	ThemeOverride                   *Theme
	Guides                          []SlideGuide
	Notes                           string
	NotesParagraphs                 []SlideParagraph
	NotesElements                   []*SlideElement
	NotesBackground                 *ScenePaint
	NotesShowMasterShapes           *bool
	NotesColorMapOverride           map[string]string
	Comments                        []SlideComment
	Transition                      *SlideTransition
	Animations                      []SlideAnimation
	TimingRoot                      *SlideTimeNode
	BuildList                       []SlideBuildEntry
	// TimingRawXML 保存原始<p:timing>动画与计时XML字节以供原样透传与高级原始XML扩展
	TimingRawXML []byte
	// ControlsXML 保存原始<p:cSld>/<p:controls>ActiveX控件XML字节以供无损透传
	ControlsXML           []byte
	Background            *ScenePaint
	BackgroundRef         *SlideBackgroundRef
	BackgroundImage       []byte
	BackgroundImageFormat string
	BackgroundCrop        gfxgo.Rect
	BackgroundTile        bool
	BackgroundEffects     *SceneEffects
	Elements              []*SlideElement
	layoutRef             *SlideLayout
	layoutPath            string
	srcPartPath           string
	jumpPartPath          string
	notesPartPath         string
	notesRawXML           []byte
	notesRawRels          []opcRel
	notesRawParts         map[string]OPCPart
	notesSnap             string
	notesElemsSnap        [32]byte
	notesBgSnap           [32]byte
	hasNotesCustomSnap    bool
	timingRels            []opcRel
	timingParts           map[string]OPCPart
	controlsRels          []opcRel
	controlsParts         map[string]OPCPart
	controlsSubRels       map[string][]opcRel
	extLstXML             []byte
	cSldExtLstXML         []byte
	extRels               []opcRel
	extParts              map[string]OPCPart
	creationID            string
	rootNS                map[string]string
	origAnimSnap          string
	origSnap              [32]byte
	hasOrigSnap           bool
	origSlideIdx          int
	hasOrigSlideIdx       bool
	owner                 *Presentation
}

// SlideElement 表示幻灯片中的矢量形状、文本框、图像、表格、图表、SmartArt、OLE、未知图形框架或组合元素
type SlideElement struct {
	ShapeID                     uint32
	Kind                        string
	Name                        string
	Alt                         string
	Hidden                      bool
	Placeholder                 string
	PlaceholderIndex            string
	IsConnector                 bool
	StartConnectionID           uint32
	StartConnectionIndex        int
	EndConnectionID             uint32
	EndConnectionIndex          int
	Bounds                      gfxgo.Rect
	GroupChildBounds            *gfxgo.Rect
	Rotation                    float64
	HasExplicitRotation         bool
	FlipH                       bool
	HasExplicitFlipH            bool
	FlipV                       bool
	HasExplicitFlipV            bool
	Fill                        *ScenePaint
	UseGroupFill                bool
	Stroke                      *SceneStroke
	Effects                     *SceneEffects
	Scene3D                     *Drawing3DScene
	Shape3D                     *Drawing3DShape
	StyleRef                    *SlideShapeStyleRef
	PresetGeometry              string
	AdjustValues                map[string]float64
	CustomPath                  *gfxgo.Path
	CustomGeometry              *SlideCustomGeometry
	ListStyle                   *SlideTextStyle
	Paragraphs                  []SlideParagraph
	TextPadding                 [4]float64
	HasExplicitTextPadding      bool
	TextVerticalAlign           string
	TextWrap                    *bool
	TextDirection               string
	TextRotation                float64
	TextAnchorCenter            bool
	TextColumnCount             int
	TextColumnSpacing           float64
	TextAutoFit                 string
	TextFontScale               float64
	TextLineSpacingReduction    float64
	TextUpright                 bool
	TextWarp                    string
	TextWarpAdjusts             map[string]float64
	TextVerticalOverflow        string
	TextHorizontalOverflow      string
	TextSpaceFirstLastParagraph *bool
	TextRTLColumns              bool
	TextFromWordArt             bool
	TextCompatibleLineSpacing   bool
	TextFlatZ                   *float64
	TextForceAntiAlias          bool
	TextScene3D                 *Drawing3DScene
	TextShape3D                 *Drawing3DShape
	LinkURI                     string
	Action                      *SlideAction
	HoverAction                 *SlideAction
	ImageData                   []byte
	ImageFormat                 string
	SVGData                     []byte
	FallbackImageData           []byte
	FallbackImageFormat         string
	ImageEffects                *SceneImageEffects
	ImageTile                   bool
	ImageTileScaleX             float64
	ImageTileScaleY             float64
	ImageTileOffsetX            float64
	ImageTileOffsetY            float64
	ImageTileFlip               string
	ImageTileAlign              string
	ImageFillRect               gfxgo.Rect
	Crop                        gfxgo.Rect
	Table                       *SlideTable
	Chart                       *Chart
	SmartArt                    *SmartArtParts
	Media                       *SlideMedia
	// RawGraphicXML 保存原始<p:graphicFrame>、<p:contentPart>或现代扩展图形XML字节以供无损往返
	RawGraphicXML       []byte
	Children            []SlideElement
	rawRels             []opcRel
	rawParts            map[string]OPCPart
	extLstXML           []byte
	srcPartPath         string
	oleFallbackElems    []SceneElement
	gradFlip            string
	hasXMLAutofitScale  bool
	hasExplicitLnSpcRed bool
	xmlParasTextSnap    string
	spTreeOrder         int
	hasSpTreeOrder      bool
}

// SlideTextMatch 表示幻灯片跨Run文本搜索命中的位置与片段，SlideIndex、ElementIndex与ParagraphIndex均为0基索引（单张Slide.FindText调用时SlideIndex为0，演讲者备注场景下ElementIndex为-1）
type SlideTextMatch struct {
	SlideIndex     int    `json:"slideIndex"`
	ElementIndex   int    `json:"elementIndex"`
	ParagraphIndex int    `json:"paragraphIndex"`
	Text           string `json:"text"`
}

// SlideTabStop 表示段落中的单个制表位位置与对齐方式
type SlideTabStop struct {
	Pos   float64
	Align string
}

// SlideParagraph 表示文本框或表格单元格中的单个排版段落
type SlideParagraph struct {
	Align                string
	FontAlign            string
	Level                int
	SpaceBefore          float64
	SpaceBeforePct       float64
	SpaceAfter           float64
	SpaceAfterPct        float64
	LineSpacing          float64
	LineSpacingPt        float64
	IndentLeft           float64
	IndentRight          float64
	FirstLine            float64
	DefaultTabSize       float64
	TabStops             []SlideTabStop
	Bullet               string
	BulletAutoType       string
	BulletStartAt        int
	BulletFont           string
	BulletColor          *gfxgo.Color
	BulletBold           *bool
	BulletItalic         *bool
	BulletSizePct        float64
	BulletSizePt         float64
	BulletImage          []byte
	BulletImageFormat    string
	BulletNone           bool
	RTL                  bool
	EastAsianLineBreak   *bool
	LatinLineBreak       bool
	HangingPunct         bool
	EndParaFontSize      float64
	EndParaFontFamily    string
	Runs                 []SlideRun
	spaceBeforeSnap      float64
	spaceAfterSnap       float64
	hasExplicitRTL       bool
	inheritedBulletStart bool
}

// SlideRun 表示段落中具有统一字体与颜色样式的文本片段（其中Kern单位为pt，表示启用字偶距的最小字号阈值）
type SlideRun struct {
	Text                    string
	Lang                    string
	FontFamily              string
	FontEastAsia            string
	FontCS                  string
	FontSymbol              string
	FontSize                float64
	Bold                    bool
	ExplicitBold            bool
	Italic                  bool
	ExplicitItalic          bool
	Underline               bool
	UnderlineStyle          string
	UnderlineColor          *gfxgo.Color
	UnderlineStroke         *SceneStroke
	UnderlineFill           *ScenePaint
	RTL                     *bool
	Strikeout               bool
	DoubleStrike            bool
	Baseline                float64
	CharSpacing             float64
	Kern                    float64
	NormalizeH              bool
	Kumimoji                bool
	NoProof                 bool
	Bookmark                string
	OpenType                *OpenTypeFeatures
	Cap                     string
	Color                   gfxgo.Color
	Fill                    *ScenePaint
	UseGroupFill            bool
	NoFill                  bool
	Stroke                  *SceneStroke
	Highlight               *gfxgo.Color
	Effects                 *SceneEffects
	FieldType               string
	FieldID                 string
	LinkURI                 string
	Action                  *SlideAction
	HoverAction             *SlideAction
	Math                    *MathFormula
	hasExplicitKrn          bool
	hasExplicitUnderline    bool
	hasExplicitStrike       bool
	hasExplicitDoubleStrike bool
}

// SlideTable 表示幻灯片中的原生结构化表格
type SlideTable struct {
	StyleID     string
	InlineStyle *SlideTableStyleDef
	FirstRow    bool
	LastRow     bool
	FirstCol    bool
	LastCol     bool
	BandRow     bool
	BandCol     bool
	BandRowSize int
	BandColSize int
	RTL         bool
	Background  *ScenePaint
	Effects     *SceneEffects
	ColWidths   []float64
	RowHeights  []float64
	Rows        [][]SlideTableCell
}

// SlideTableCell 表示表格中的单个单元格内容、合并跨度与样式（Borders与Padding按上右下左顺序）
type SlideTableCell struct {
	Text                        string
	Paragraphs                  []SlideParagraph
	RowSpan                     int
	ColSpan                     int
	Merged                      bool
	NoFill                      bool
	Fill                        *gfxgo.Color
	FillPaint                   *ScenePaint
	Borders                     [4]*SceneStroke
	DiagTLBR                    *SceneStroke
	DiagBLTR                    *SceneStroke
	Cell3D                      *SlideTableCell3DDef
	TextVerticalAlign           string
	TextAnchorCenter            bool
	TextDirection               string
	Padding                     [4]float64
	TextRotation                float64
	TextAutoFit                 string
	TextFontScale               float64
	TextLineSpacingReduction    float64
	TextColumnCount             int
	TextColumnSpacing           float64
	TextWrap                    *bool
	TextUpright                 bool
	TextVerticalOverflow        string
	TextHorizontalOverflow      string
	TextSpaceFirstLastParagraph *bool
	TextRTLColumns              bool
	TextWarp                    string
	TextWarpAdjusts             map[string]float64
	borderFromStyle             [4]bool
	borderStylePrio             [4]uint8
	borderFromStyleSnap         [4]*SceneStroke
	fillFromStyle               bool
	fillFromStyleSnap           *ScenePaint
	fillSnap                    *gfxgo.Color
	fillPaintSnap               *ScenePaint
}

// pptxEmbeddedFont 保存演示文稿中声明的内嵌字体路径、延迟加载字节与ODTTF去混淆GUID
type pptxEmbeddedFont struct {
	family    string
	style     string
	partPath  string
	data      []byte
	odttfGUID string
}

// pptxModernAuthorInfo 保存ppt/authors.xml中单条现代批注作者完整元数据
type pptxModernAuthorInfo struct {
	name       string
	initials   string
	userID     string
	providerID string
}

// pptxPageSlot 描述统一分页模式下逻辑页码对应的幻灯片索引及是否为演讲者备注页
type pptxPageSlot struct {
	slideIdx int
	isNotes  bool
}

// pptxObjDefault 保存主题objectDefaults中单个对象默认样式
type pptxObjDefault struct {
	present    bool
	shapeProps dmlShapeProps
	xfrm       pptxTransformSpec
	hasEffLst  bool
	bodyProps  pptxBodyProps
	lstStyle   pptxListStyle
	styleRef   pptxStyleRef
}

// pptxEffectStyle 保存主题<a:effectStyle>内的效果列表、三维场景与三维形状属性
type pptxEffectStyle struct {
	effects dmlEffects
	scene3D dmlScene3D
	shape3D dmlShape3D
}

// pptxThemeStyle 封装主题配色字体方案、fmtScheme样式表与objectDefaults默认样式
type pptxThemeStyle struct {
	partPath            string
	objDefPartPath      string
	fillStylePartPath   string
	bgFillStylePartPath string
	cacheKey            string
	theme               *themeData
	fillStyles          []dmlFill
	lineStyles          []dmlStroke
	effectStyles        []pptxEffectStyle
	bgFillStyle         []dmlFill
	spDef               pptxObjDefault
	lnDef               pptxObjDefault
	txDef               pptxObjDefault
}

// pptxHFVisibility 保存母版/版式/幻灯片<p:hf>页眉页脚显隐控制标志
type pptxHFVisibility struct {
	hasSldNum bool
	sldNum    bool
	hasFtr    bool
	ftr       bool
	hasDt     bool
	dt        bool
	hasHdr    bool
	hdr       bool
}

// pptxBackground 保存解析后的幻灯片/版式/母版背景定义
type pptxBackground struct {
	present    bool
	partPath   string
	hasFill    bool
	fill       dmlFill
	gradFlip   string
	hasEffects bool
	effects    dmlEffects
	hasRef     bool
	refIdx     int
	refColor   dmlColorSpec
	hasRefClr  bool
}

// pptxTransformSpec 保存带字段存在标志的DrawingML变换规格以支持占位符字段级合并
type pptxTransformSpec struct {
	xf       dmlTransform
	hasOff   bool
	hasExt   bool
	hasRot   bool
	hasFlipH bool
	hasFlipV bool
}

// pptxRawAction 保存原始<a:hlinkClick>或<a:hlinkMouseOver>扫描属性与音效关系
type pptxRawAction struct {
	present     bool
	rid         string
	action      string
	tooltip     string
	targetFrame string
	soundRID    string
	soundName   string
	highlight   *bool
	endSound    bool
	history     *bool
}

// pptxRunStyleSpec 保存字符级可继承样式规格
type pptxRunStyleSpec struct {
	hasSize        bool
	fontSize       float64
	hasBold        bool
	bold           bool
	hasItalic      bool
	italic         bool
	hasUnderline   bool
	underline      bool
	underlineStyle string
	hasULColor     bool
	ulColor        dmlColorSpec
	hasULn         bool
	uLnFollowTx    bool
	uLn            *dmlStroke
	hasUFill       bool
	uFillFollowTx  bool
	uFill          *dmlFill
	hasRTL         bool
	rtl            bool
	hasStrike      bool
	strikeout      bool
	doubleStrike   bool
	hasBaseline    bool
	baseline       float64
	hasSpacing     bool
	charSpacing    float64
	hasKern        bool
	kern           float64
	hasNormalizeH  bool
	normalizeH     bool
	hasKumimoji    bool
	kumimoji       bool
	hasNoProof     bool
	noProof        bool
	hasBookmark    bool
	bookmark       string
	openType       *OpenTypeFeatures
	hasCap         bool
	cap            string
	hasFill        bool
	fill           dmlFill
	fillPartPath   string
	gradFlip       string
	hasStroke      bool
	stroke         dmlStroke
	hasHighlight   bool
	highlight      dmlColorSpec
	hasEffects     bool
	effects        dmlEffects
	latinFont      string
	eaFont         string
	csFont         string
	symFont        string
	lang           string
	altLang        string
	linkRID        string
	clickAction    pptxRawAction
	hoverAction    pptxRawAction
}

// pptxBulletSpec 保存项目符号的字体、颜色、字号与图片样式规格
type pptxBulletSpec struct {
	hasFont      bool
	fontFollowTx bool
	font         string
	hasColor     bool
	clrFollowTx  bool
	color        dmlColorSpec
	hasSizePct   bool
	sizePct      float64
	hasSizePts   bool
	sizePts      float64
	sizeFollowTx bool
	hasBlip      bool
	blipRID      string
	blipPartPath string
}

// pptxLevelStyle 保存单个大纲层级(0-8)可继承段落与字符默认样式
type pptxLevelStyle struct {
	align           string
	fontAlign       string
	hasSpaceBefore  bool
	spaceBefore     float64
	spaceBeforePct  bool
	hasSpaceAfter   bool
	spaceAfter      float64
	spaceAfterPct   bool
	hasLineSpacing  bool
	lineSpacing     float64
	lineSpacingPts  bool
	hasIndentLeft   bool
	indentLeft      float64
	hasIndentRight  bool
	indentRight     float64
	hasFirstLine    bool
	firstLine       float64
	hasDefTabSize   bool
	defTabSize      float64
	hasTabStops     bool
	tabStops        []SlideTabStop
	bulletNone      bool
	bulletChar      string
	bulletAutoType  string
	bulletStartAt   int
	bulletHasStart  bool
	bulletStyle     pptxBulletSpec
	hasRTL          bool
	rtl             bool
	hasEALnBrk      bool
	eaLnBrk         bool
	hasLatinLnBrk   bool
	latinLnBrk      bool
	hasHangingPunct bool
	hangingPunct    bool
	defRun          pptxRunStyleSpec
}

// pptxListStyle 保存默认与9级大纲文本样式表
type pptxListStyle struct {
	def    *pptxLevelStyle
	levels [9]*pptxLevelStyle
}

// pptxBodyProps 保存文本框体边距、垂直对齐、自动折行、缩放、竖排、旋转与分栏属性
type pptxBodyProps struct {
	hasLeft         bool
	padLeft         float64
	hasTop          bool
	padTop          float64
	hasRight        bool
	padRight        float64
	hasBottom       bool
	padBottom       float64
	vAlign          string
	hasWrap         bool
	wrap            bool
	hasVert         bool
	vert            string
	hasRot          bool
	rot             float64
	hasAnchorCtr    bool
	anchorCtr       bool
	hasNumCol       bool
	numCol          int
	hasSpcCol       bool
	spcCol          float64
	hasAutoFit      bool
	autoFit         string
	hasFontScale    bool
	fontScale       float64
	hasLnSpcRed     bool
	lnSpcRed        float64
	hasUpright      bool
	upright         bool
	textWarp        string
	textWarpAdj     map[string]float64
	vertOverflow    string
	horzOverflow    string
	hasSpcFirstLast bool
	spcFirstLast    bool
	hasRTLCol       bool
	rtlCol          bool
	hasFromWordArt  bool
	fromWordArt     bool
	hasCompatLnSpc  bool
	compatLnSpc     bool
	hasFlatTx       bool
	flatTxZ         float64
	hasForceAA      bool
	forceAA         bool
	scene3D         dmlScene3D
	shape3D         dmlShape3D
}

// pptxStyleRef 保存p:style中的填充、描边、特效与字体引用信息
type pptxStyleRef struct {
	hasFill     bool
	fillIdx     int
	fillColor   dmlColorSpec
	hasLine     bool
	lineIdx     int
	lineColor   dmlColorSpec
	hasEffect   bool
	effectIdx   int
	effectColor dmlColorSpec
	hasFont     bool
	fontIdx     string
	fontColor   dmlColorSpec
}

// pptxRawRun 保存未完全解析的段落内文本片段、制表符、换行、动态域或OMML数学公式
type pptxRawRun struct {
	text    string
	isBreak bool
	isTab   bool
	isField bool
	fldType string
	fldID   string
	isMath  bool
	omml    *ommlNode
	props   pptxRunStyleSpec
}

// pptxRawPara 保存未完全解析的段落结构
type pptxRawPara struct {
	level  int
	props  pptxLevelStyle
	runs   []pptxRawRun
	endRun pptxRunStyleSpec
}

// pptxRawTableCell 保存未完全解析的原生表格单元格
type pptxRawTableCell struct {
	rowSpan     int
	colSpan     int
	hMerge      bool
	vMerge      bool
	hasFill     bool
	fill        dmlFill
	gradFlip    string
	borders     [4]dmlStroke
	hasBorder   [4]bool
	hasDiagTLBR bool
	diagTLBR    dmlStroke
	hasDiagBLTR bool
	diagBLTR    dmlStroke
	cell3D      *SlideTableCell3DDef
	vAlign      string
	anchorCtr   bool
	vert        string
	hasPadding  [4]bool
	padding     [4]float64
	body        pptxBodyProps
	lstStyle    pptxListStyle
	paras       []pptxRawPara
}

// pptxRawTable 保存未完全解析的原生表格网格与样式属性
type pptxRawTable struct {
	styleID     string
	inlineSty   *pptTableStyle
	firstRow    bool
	lastRow     bool
	firstCol    bool
	lastCol     bool
	bandRow     bool
	bandCol     bool
	bandRowSize int
	bandColSize int
	hasRTL      bool
	rtl         bool
	hasBgFill   bool
	bgFill      dmlFill
	hasEffects  bool
	effects     dmlEffects
	colWidths   []float64
	rowHeights  []float64
	rows        [][]pptxRawTableCell
}

// pptxRawOLE 保存<p:oleObj>嵌入式对象元信息与预览图像
type pptxRawOLE struct {
	spid string
	name string
	pic  *pptxRawElement
}

// pptxRawMediaCaption 保存从XML解析出的单个媒体字幕轨关系元数据
type pptxRawMediaCaption struct {
	rid    string
	label  string
	lang   string
	format string
}

// pptxRawElement 保存幻灯片/版式/母版树中的原始元素节点
type pptxRawElement struct {
	kind           string
	partPath       string
	shapeID        string
	name           string
	hidden         bool
	isTextBox      bool
	isCxn          bool
	startConnID    uint32
	startConnIdx   int
	endConnID      uint32
	endConnIdx     int
	phType         string
	phIdx          string
	hasPH          bool
	linkRID        string
	clickAction    pptxRawAction
	hoverAction    pptxRawAction
	shapeProps     dmlShapeProps
	gradFlip       string
	xfrm           pptxTransformSpec
	hasEffectLst   bool
	styleRef       pptxStyleRef
	hasTxBody      bool
	bodyProps      pptxBodyProps
	lstStyle       pptxListStyle
	paras          []pptxRawPara
	blipFill       dmlFill
	blipRID        string
	svgBlipRID     string
	srcRect        dmlSrcRect
	altText        string
	table          *pptxRawTable
	chartRID       string
	diagramRelIDs  dmlDiagramRelIDs
	hasDiagram     bool
	oleObj         *pptxRawOLE
	mediaKind      string
	mediaRID       string
	mediaP14RID    string
	mediaTrimSt    int
	mediaTrimEnd   int
	mediaFadeIn    int
	mediaFadeOut   int
	mediaBookmarks []SlideMediaBookmark
	mediaCaptions  []pptxRawMediaCaption
	rawGraphicXML  []byte
	extLstXML      []byte
	children       []*pptxRawElement
}

// pptxMaster 保存已解析的母版信息、配色映射、文本样式、参考线、扩展与占位符模板
type pptxMaster struct {
	partPath      string
	name          string
	themePath     string
	layoutPaths   []string
	clrMap        map[string]string
	hf            pptxHFVisibility
	bg            pptxBackground
	titleStyle    pptxListStyle
	bodyStyle     pptxListStyle
	otherStyle    pptxListStyle
	guides        []SlideGuide
	elements      []*pptxRawElement
	placeholders  []*pptxRawElement
	transition    *SlideTransition
	animations    []SlideAnimation
	timingRoot    *SlideTimeNode
	buildList     []SlideBuildEntry
	rawXML        []byte
	extLstXML     []byte
	cSldExtLstXML []byte
}

// pptxLayout 保存已解析的版式信息、关联母版、颜色覆盖、主题覆盖、参考线、扩展与占位符模板
type pptxLayout struct {
	partPath         string
	name             string
	matchingName     string
	layoutType       string
	masterPath       string
	themeOvrPath     string
	showMasterSp     bool
	hasShowMasterSp  bool
	showMasterPhAnim *bool
	userDrawn        *bool
	hasClrOvr        bool
	resetClrMap      bool
	clrOvr           map[string]string
	hf               pptxHFVisibility
	bg               pptxBackground
	guides           []SlideGuide
	elements         []*pptxRawElement
	placeholders     []*pptxRawElement
	transition       *SlideTransition
	animations       []SlideAnimation
	timingRoot       *SlideTimeNode
	buildList        []SlideBuildEntry
	rawXML           []byte
	extLstXML        []byte
	cSldExtLstXML    []byte
}

// pptxNotesMaster 保存已解析的备注母版主题、颜色映射、备注文本样式与占位符模板
type pptxNotesMaster struct {
	partPath     string
	theme        *pptxThemeStyle
	clrMap       map[string]string
	notesStyle   pptxListStyle
	placeholders []*pptxRawElement
}

// pptxResolvedElement 保存完成三层继承与主题求值后的可渲染元素
type pptxResolvedElement struct {
	model         SlideElement
	shapeProps    dmlShapeProps
	gradFlip      string
	bodyScene3D   dmlScene3D
	bodyShape3D   dmlShape3D
	hasShape      bool
	groupXfrm     dmlTransform
	partPath      string
	fillPartPath  string
	theme         *pptxThemeStyle
	clrMap        map[string]string
	chartPart     string
	diagramRelIDs dmlDiagramRelIDs
	vmlShapes     []vmlShape
	vmlPartPath   string
	children      []*pptxResolvedElement
}

// pptxParsedSlide 保存单张幻灯片完成三层继承解析后的缓存结果及按需构建模型的元数据
type pptxParsedSlide struct {
	slideIdx         int
	bgPaint          *ScenePaint
	bgRef            *SlideBackgroundRef
	bgImage          []byte
	bgImgFmt         string
	bgImgCrop        gfxgo.Rect
	bgImgTile        bool
	bgEffects        *SceneEffects
	decorElems       []*pptxResolvedElement
	slideElems       []*pptxResolvedElement
	slidePath        string
	layoutPath       string
	layoutName       string
	slideName        string
	slideHidden      bool
	showMasterPtr    *bool
	showMasterPhAnim *bool
	slideHF          pptxHFVisibility
	slideClrOvr      map[string]string
	slideResetClr    bool
	slideThemeOvr    *Theme
	slideTransition  *SlideTransition
	animations       []SlideAnimation
	timingRoot       *SlideTimeNode
	buildList        []SlideBuildEntry
	timingRawXML     []byte
	timingRels       []opcRel
	timingParts      map[string]OPCPart
	controlsXML      []byte
	controlsRels     []opcRel
	controlsParts    map[string]OPCPart
	controlsSubRels  map[string][]opcRel
	guides           []SlideGuide
	extLstXML        []byte
	cSldExtLstXML    []byte
	extRels          []opcRel
	extParts         map[string]OPCPart
	creationID       string
	rootNS           map[string]string
	theme            *pptxThemeStyle
	clrMap           map[string]string
	modelMu          sync.Mutex
	slideModel       *Slide
}

// pptxProvider 实现documentProvider内部接口并提供PPTX懒加载缓存与渲染场景构建
type pptxProvider struct {
	pkg                      *opcPackage
	strict                   bool
	skipHiddenSlides         bool
	includeNotesPages        bool
	showComments             *bool
	presPath                 string
	width                    float64
	height                   float64
	slideSizeType            string
	notesWidth               float64
	notesHeight              float64
	firstSlideNum            int
	hasFirstSlideNum         bool
	showSpecialPlsOnTitleSld *bool
	presRTL                  bool
	strictFirstAndLastChars  *bool
	slidePaths               []string
	slideOrigIndices         []int
	slideIDs                 []int64
	slideRIDs                []string
	masterPaths              []string
	defaultMaster            string
	notesMasterPath          string
	handoutMasterPath        string
	presPropsPath            string
	viewPropsPath            string
	tableStylesPath          string
	sections                 []SlideSection
	customShows              []PresentationCustomShow
	presProps                *PresentationProperties
	viewProps                *PresentationViewProperties
	publicTableStyles        []SlideTableStyleDef
	defaultTxStyle           pptxListStyle
	tableStyles              map[string]*pptTableStyle
	defaultTblStyleID        string
	embeddedFonts            []pptxEmbeddedFont
	embFontLoadOnce          sync.Once
	protection               *PresentationProtection
	presExtLstXML            []byte
	presExtRels              []opcRel
	presExtParts             map[string]OPCPart
	mu                       sync.RWMutex
	closed                   bool
	themes                   map[string]*pptxThemeStyle
	themeOverrides           map[string]*pptxThemeStyle
	masters                  map[string]*pptxMaster
	layouts                  map[string]*pptxLayout
	slides                   []*pptxParsedSlide
	notesMasterCached        *SlideNotesMaster
	notesMasterLoaded        bool
	notesMasterInt           *pptxNotesMaster
	notesMasterIntLoaded     bool
	legacyAuthors            map[string][2]string
	legacyAuthorsLoaded      bool
	modernAuthors            map[string]pptxModernAuthorInfo
	modernAuthorsLoaded      bool
	pageMapMu                sync.Mutex
	pageMapReady             bool
	pageMap                  []pptxPageSlot
	fontInitMu               sync.Mutex
	fontInitCatalog          map[weak.Pointer[fontCatalog]]*pptxFontInitState
}

// pptxFontInitState 协调演示文稿内嵌字体向同一fontCatalog并发注册的完成状态与等待Channel
type pptxFontInitState struct {
	done  chan struct{}
	ready bool
}

// pptxTextToken 表示自动折行分词后的最小排版单元
type pptxTextToken struct {
	text         string
	run          SlideRun
	width        float64
	ascent       float64
	descent      float64
	space        bool
	isTab        bool
	isMath       bool
	isSoftHyphen bool
}

// pptxVisualRun 表示视觉行中合并同一样式的连续文本、制表符或公式片段
type pptxVisualRun struct {
	text         string
	textBuf      []byte
	run          SlideRun
	width        float64
	leadingShift float64
	ascent       float64
	descent      float64
	isTab        bool
	isMath       bool
}

// pptxVisualLine 表示折行后的单行视觉排版结果
type pptxVisualLine struct {
	runs           []pptxVisualRun
	paraIdx        int
	maxFontSize    float64
	width          float64
	ascent         float64
	descent        float64
	lineGap        float64
	height         float64
	spaceBefore    float64
	spaceAfter     float64
	indent         float64
	indentRight    float64
	bulletX        float64
	bullet         string
	bulletRun      SlideRun
	bulletImg      []byte
	bulletImgFmt   string
	bulletSize     float64
	bulletAspect   float64
	align          string
	fontAlign      string
	rtl            bool
	lastInPara     bool
	softBreak      bool
	lineSpacingPts float64
	hangingPunctW  float64
}

// pptxTextBoxOptions 描述文本框或单元格排版所需的竖排、旋转、分栏、自动缩放、艺术字变形与水平居中选项
type pptxTextBoxOptions struct {
	padding             [4]float64
	vAlign              string
	wrap                bool
	vert                string
	rot                 float64
	anchorCtr           bool
	numCol              int
	spcCol              float64
	autoFit             string
	fontScale           float64
	lnSpcRed            float64
	hasExplicitLnSpcRed bool
	preferCachedScale   bool
	upright             bool
	cumRot              float64
	textWarp            string
	textWarpAdj         map[string]float64
	vertOverflow        string
	horzOverflow        string
	spcFirstLastPara    bool
	rtlCol              bool
	fromWordArt         bool
	compatLnSpc         bool
	hasFlatTx           bool
	flatTxZ             float64
	forceAA             bool
	nonStrictKinsoku    bool
	bodyScene3D         dmlScene3D
	bodyShape3D         dmlShape3D
	theme               *themeData
	clrMap              map[string]string
	grpFillPaint        *ScenePaint
	grpFillBounds       gfxgo.Rect
	textToGroupMat      gfxgo.Matrix
}

// pptxMediaTiming 保存幻灯片<p:timing>中单个媒体形状的播放、音量、跨页、隐藏、全屏与结束条件配置
type pptxMediaTiming struct {
	autoPlay         bool
	loop             bool
	hasVolume        bool
	volume           float64
	playAcrossSlides bool
	hideDuringShow   bool
	fullScreen       bool
	endConds         []SlideTimeCond
}

// pptxVertItem 表示东亚竖排单列中的单个文本、制表符、纵中横块或OMML公式片段
type pptxVertItem struct {
	text       string
	textBuf    []byte
	run        SlideRun
	height     float64
	isTab      bool
	isMath     bool
	isKumimoji bool
	mathAsc    float64
}

// pptxVertCol 表示东亚竖排折列后的单列排版结果
type pptxVertCol struct {
	paraIdx     int
	lastInPara  bool
	softBreak   bool
	colW        float64
	maxFontSize float64
	contentH    float64
	indentTop   float64
	indentBot   float64
	spaceBefore float64
	spaceAfter  float64
	align       string
	fontAlign   string
	bulletY     float64
	bullet      string
	bulletRun   SlideRun
	bulletImg   []byte
	bulletFmt   string
	bulletSize  float64
	bulletAsp   float64
	items       []pptxVertItem
}

// pptxGridBorder 表示表格共享网格边冲突裁决中的候选边框记录
type pptxGridBorder struct {
	stroke    *SceneStroke
	explicit  bool
	stylePrio uint8
	set       bool
}

// pptxGroupScaleMap 保存父组合非等比缩放、组填充、正交变换与组坐标空间映射信息
type pptxGroupScaleMap struct {
	active           bool
	chX              float64
	chY              float64
	sx               float64
	sy               float64
	hasGrpFill       bool
	grpFill          dmlFill
	grpFillFlip      string
	grpFillPartPath  string
	grpPaint         *ScenePaint
	grpBounds        gfxgo.Rect
	toGroupMat       gfxgo.Matrix
	hasOrtho         bool
	orthoMat         gfxgo.Matrix
	orthoRot         float64
	orthoDet         float64
	zoomDepth        int
	renderZoomTarget func(targetSlidePath string, targetSlideID int64) *PageScene
}

// pptxBaseToken 缓存横排normAutofit迭代所需的预分词词元与1pt基准字体度量
type pptxBaseToken struct {
	text             string
	baseRun          SlideRun
	origFontSize     float64
	smallCap         bool
	widthPerPt       float64
	runeCount        int
	asc1             float64
	desc1            float64
	gap1             float64
	space            bool
	isTab            bool
	isMath           bool
	isSoftHyphen     bool
	hasKernThreshold bool
}

// pptxShapeConnAnchor 记录经spAutoFit展开后的形状变换与几何供连接符动态重连端点使用
type pptxShapeConnAnchor struct {
	xf       dmlTransform
	sp       dmlShapeProps
	expanded bool
}

// pptxBasePara 缓存单段横排normAutofit预分词结果与1pt项目符号度量
type pptxBasePara struct {
	tokens       []pptxBaseToken
	bulletWPerPt float64
	bulletAspect float64
	defAsc1      float64
	defDesc1     float64
	defGap1      float64
	defaultFam   string
}

// pptxBaseVertToken 缓存竖排normAutofit迭代所需的预分词词元与1pt基准高度
type pptxBaseVertToken struct {
	text         string
	baseRun      SlideRun
	origFontSize float64
	smallCap     bool
	heightPerPt  float64
	baseCount    int
	isTab        bool
	isMath       bool
	isKumimoji   bool
	linear       bool
}

// pptxBaseVertPara 缓存单段竖排normAutofit预分词结果与1pt项目符号度量
type pptxBaseVertPara struct {
	tokens          []pptxBaseVertToken
	bulletHPerPt    float64
	bulletBaseCount int
	bulletAspect    float64
	bulletLinear    bool
}

// pptxCellPreLayout 保存表格测高阶段已完成折行的结果以供单元格渲染直接复用
type pptxCellPreLayout struct {
	valid        bool
	colW         float64
	spcFirstLast bool
	lines        []pptxVisualLine
	totalH       float64
}

// pptxParseLimits 管理PPTX解析、提取与渲染期间的组嵌套深度与时间轴深度/节点上限及触限诊断告警
type pptxParseLimits struct {
	maxGroupDepth  int
	maxTimingDepth int
	maxTimingNodes int
	warn           WarningFunc
	part           string
	warnedGroup    bool
	warnedTimDepth bool
	warnedTimNodes bool
}

// pptxEmitWarning 向OPC包或字体目录注册的诊断回调发射非致命PPTX告警
// 入参: pkg OPC文档包（可为nil）, fonts 字体目录（可为nil）, stage 阶段名, code 诊断码, part 部件路径, msg 告警详情
func pptxEmitWarning(pkg *opcPackage, fonts *fontCatalog, stage, code, part, msg string) {
	if pkg != nil && pkg.warning != nil {
		pkg.warning(Diagnostic{Stage: stage, Code: code, Part: part, Message: msg})
		return
	}
	if fonts != nil && fonts.warning != nil {
		fonts.warning(Diagnostic{Stage: stage, Code: code, Part: part, Message: msg})
	}
}

// resolvePPTXLimits 根据OPC包ContainerLimits与诊断回调构造PPTX限额控制对象（MaxDepth<0或MaxPartBytes<0时放开对应保护）
// 入参: pkg OPC文档包（可为nil）, fonts 字体目录（可为nil）, part 关联部件路径
// 返回: *pptxParseLimits PPTX限额控制对象
func resolvePPTXLimits(pkg *opcPackage, fonts *fontCatalog, part string) *pptxParseLimits {
	lim := &pptxParseLimits{
		maxGroupDepth:  resolveOPCDepthLimit(pkg, pptxMaxGroupDepth),
		maxTimingDepth: resolveOPCDepthLimit(pkg, pptxMaxTimingDepth),
		maxTimingNodes: pptxMaxTimingNodes,
		part:           part,
	}
	if pkg != nil && (pkg.maxDepth < 0 || pkg.rawMaxPartBytes < 0) {
		lim.maxTimingNodes = 0
	}
	if pkg != nil && pkg.warning != nil {
		lim.warn = pkg.warning
	} else if fonts != nil && fonts.warning != nil {
		lim.warn = fonts.warning
	}
	return lim
}

// pptxLimitsGroupDepthExceeded 检查PPTX组合嵌套深度是否触及上限并在触限时发出单次去重诊断告警
// 入参: lim PPTX限额控制对象, depth 当前递归深度, stage 处理阶段名
// 返回: bool 是否已触及组深度上限
func pptxLimitsGroupDepthExceeded(lim *pptxParseLimits, depth int, stage string) bool {
	maxD := pptxMaxGroupDepth
	if lim != nil {
		maxD = lim.maxGroupDepth
	}
	if maxD <= 0 || depth < maxD {
		return false
	}
	if lim != nil && lim.warn != nil && !lim.warnedGroup {
		lim.warnedGroup = true
		lim.warn(Diagnostic{Stage: stage, Code: "pptxGroupDepthLimit", Part: lim.part, Message: fmt.Sprintf("pptx group nesting depth %d reached limit %d", depth, maxD)})
	}
	return true
}

// pptxLimitsTimingDepthExceeded 检查PPTX时间轴嵌套深度是否触及上限并在触限时发出单次去重诊断告警
// 入参: lim PPTX限额控制对象, depth 当前时间轴嵌套深度
// 返回: bool 是否已触及时间轴深度上限
func pptxLimitsTimingDepthExceeded(lim *pptxParseLimits, depth int) bool {
	maxD := pptxMaxTimingDepth
	if lim != nil {
		maxD = lim.maxTimingDepth
	}
	if maxD <= 0 || depth < maxD {
		return false
	}
	if lim != nil && lim.warn != nil && !lim.warnedTimDepth {
		lim.warnedTimDepth = true
		lim.warn(Diagnostic{Stage: "parse", Code: "pptxTimingDepthLimit", Part: lim.part, Message: fmt.Sprintf("pptx timing nesting depth %d reached limit %d", depth, maxD)})
	}
	return true
}

// pptxLimitsTimingNodesExceeded 检查PPTX时间轴节点总数是否触及上限并在触限时发出单次去重诊断告警
// 入参: lim PPTX限额控制对象, count 当前累计时间轴节点或动画数
// 返回: bool 是否已触及时间轴节点上限
func pptxLimitsTimingNodesExceeded(lim *pptxParseLimits, count int) bool {
	maxN := pptxMaxTimingNodes
	if lim != nil {
		maxN = lim.maxTimingNodes
	}
	if maxN <= 0 || count < maxN {
		return false
	}
	if lim != nil && lim.warn != nil && !lim.warnedTimNodes {
		lim.warnedTimNodes = true
		lim.warn(Diagnostic{Stage: "parse", Code: "pptxTimingNodeLimit", Part: lim.part, Message: fmt.Sprintf("pptx timing node count %d reached limit %d", count, maxN)})
	}
	return true
}

// newPPTXProvider 基于已打开OPC包创建PPTX文档提供者并解析演示文稿主目录
// 入参: pkg 已打开的OPC容器包, cfg 阅读器内部配置
// 返回: documentProvider PPTX文档提供者实例, error 格式不支持或解析错误
func newPPTXProvider(pkg *opcPackage, cfg *readerConfig) (documentProvider, error) {
	if pkg == nil {
		return nil, ErrUnsupportedFormat
	}
	presPath := pptxFindPresentationPart(pkg)
	if presPath == "" || !pkg.hasPart(presPath) {
		return nil, ErrUnsupportedFormat
	}
	strict := cfg != nil && cfg.strict
	skipHidden := cfg != nil && cfg.skipHiddenSlides
	includeNotes := cfg != nil && cfg.includeNotesPages
	var showComments *bool
	if cfg != nil && cfg.showComments != nil {
		v := *cfg.showComments
		showComments = &v
	}
	prov := &pptxProvider{
		pkg:               pkg,
		strict:            strict,
		skipHiddenSlides:  skipHidden,
		includeNotesPages: includeNotes,
		showComments:      showComments,
		presPath:          presPath,
		width:             pptxDefaultWidthPt,
		height:            pptxDefaultHeightPt,
		notesWidth:        pptxDefaultNotesWidthPt,
		notesHeight:       pptxDefaultNotesHeightPt,
		firstSlideNum:     1,
		themes:            make(map[string]*pptxThemeStyle),
		themeOverrides:    make(map[string]*pptxThemeStyle),
		masters:           make(map[string]*pptxMaster),
		layouts:           make(map[string]*pptxLayout),
		fontInitCatalog:   make(map[weak.Pointer[fontCatalog]]*pptxFontInitState),
	}
	if err := prov.pptxParsePresentationXML(); err != nil {
		return nil, err
	}
	if err := prov.pptxLoadTableStyles(); err != nil {
		return nil, err
	}
	if err := prov.pptxLoadPresAndViewProps(); err != nil {
		return nil, err
	}
	prov.slides = make([]*pptxParsedSlide, len(prov.slidePaths))
	return prov, nil
}

// pptxIsFatalPartErr 判断部件读取错误是否必须上报（严格模式下全部报错，非严格模式下除ErrNotFound外的I/O、CRC与限额错误均上报）
// 入参: err 原始读取错误, strict 是否启用严格解析模式
// 返回: bool 是否必须中断并上报错误
func pptxIsFatalPartErr(err error, strict bool) bool {
	if err == nil {
		return false
	}
	if strict {
		return true
	}
	return !errors.Is(err, ErrNotFound)
}

// pptxValidateXMLWellFormed 使用单遍严格XML扫描器校验部件XML字节的良构性
// 入参: data XML原始字节, partPath 部件路径（用于错误定位）
// 返回: error 良构性校验错误
func pptxValidateXMLWellFormed(data []byte, partPath string) error {
	if len(data) == 0 {
		return nil
	}
	sc := newStrictXMLScanner(data)
	for sc.next() {
	}
	if sc.strictErr != nil {
		return fmt.Errorf("malformed xml in %q: %w", partPath, sc.strictErr)
	}
	return nil
}

// pptxScanRootNS 提取当前XML起始标签上的非标准额外xmlns前缀声明映射
// 入参: sc 指向起始标签的XML扫描器
// 返回: map[string]string 前缀到命名空间URI的映射表
func pptxScanRootNS(sc *xmlScanner) map[string]string {
	var out map[string]string
	for _, a := range sc.attrs {
		name := string(a.name)
		if !strings.HasPrefix(name, "xmlns:") {
			continue
		}
		pfx := name[6:]
		if pfx == "" || pfx == "a" || pfx == "r" || pfx == "p" || pfx == "xml" || pfx == "xmlns" {
			continue
		}
		uri := decodeXMLText(a.value)
		if uri == "" {
			continue
		}
		if out == nil {
			out = make(map[string]string, 4)
		}
		out[pfx] = uri
	}
	return out
}

// pptxInjectMissingRootNS 向抓取的XML片段根节点补齐外层已声明但片段内未局部声明的命名空间前缀
// 入参: raw 原始XML片段, rootNS 外层命名空间映射, builtinSkip 目标文档根节点必定已声明的前缀集合
// 返回: []byte 补齐命名空间声明后的XML字节切片
func pptxInjectMissingRootNS(raw []byte, rootNS map[string]string, builtinSkip map[string]bool) []byte {
	if len(raw) == 0 || len(rootNS) == 0 {
		return raw
	}
	var stack []map[string]bool
	needed := make(map[string]bool)
	isDeclared := func(pfx string) bool {
		if pfx == "" || pfx == "xml" || pfx == "xmlns" || builtinSkip[pfx] {
			return true
		}
		for i := len(stack) - 1; i >= 0; i-- {
			if stack[i][pfx] {
				return true
			}
		}
		return false
	}
	sc := newXMLScanner(raw)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			var localNS map[string]bool
			for _, a := range sc.attrs {
				name := string(a.name)
				if strings.HasPrefix(name, "xmlns:") {
					if localNS == nil {
						localNS = make(map[string]bool, 2)
					}
					localNS[name[6:]] = true
				}
			}
			stack = append(stack, localNS)
			rawName := string(sc.rawName)
			if ci := strings.IndexByte(rawName, ':'); ci > 0 {
				if pfx := rawName[:ci]; !isDeclared(pfx) && rootNS[pfx] != "" {
					needed[pfx] = true
				}
			}
			for _, a := range sc.attrs {
				name := string(a.name)
				if ci := strings.IndexByte(name, ':'); ci > 0 {
					if pfx := name[:ci]; !isDeclared(pfx) && rootNS[pfx] != "" {
						needed[pfx] = true
					}
				}
			}
			if sc.kind == xmlSelfClose && len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
		case xmlEnd:
			if len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
		}
	}
	if len(needed) == 0 {
		return raw
	}
	gt := bytes.IndexByte(raw, '>')
	if gt <= 0 {
		return raw
	}
	insertAt := gt
	if raw[gt-1] == '/' {
		insertAt = gt - 1
	}
	keys := make([]string, 0, len(needed))
	for k := range needed {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	out := make([]byte, 0, len(raw)+len(keys)*48)
	out = append(out, raw[:insertAt]...)
	for _, k := range keys {
		out = append(out, ` xmlns:`...)
		out = append(out, k...)
		out = append(out, `="`...)
		out = appendXMLEscaped(out, rootNS[k])
		out = append(out, '"')
	}
	out = append(out, raw[insertAt:]...)
	return out
}

// pptxScanExtLstPreservingWithCreationID 扫描<p:extLst>保留未知扩展并提取彩色参考线与p14:creationId值
// 入参: sc 指向extLst起始标签的XML扫描器, managedURIs 已结构化管理的扩展URI集合
// 返回: []byte 合并保留的未知<p:ext>原始片段, []SlideGuide 彩色参考线列表, string 提取到的合法p14:creationId值
func pptxScanExtLstPreservingWithCreationID(sc *xmlScanner, managedURIs map[string]bool) ([]byte, []SlideGuide, string) {
	if sc.kind != xmlStart {
		return nil, nil, ""
	}
	var rawBuf []byte
	var guides []SlideGuide
	creationID := ""
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("ext") {
				uri := strings.TrimSpace(sc.attrValue("uri"))
				if strings.EqualFold(uri, pptxGuideExtURI) {
					if sc.kind == xmlStart {
						eDepth := 1
						for eDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("sldGuideLst") && sc.kind == xmlStart {
									guides = append(guides, pptxScanGuideLst(sc)...)
									continue
								}
								if sc.kind == xmlStart {
									eDepth++
								}
							case xmlEnd:
								eDepth--
							}
						}
					}
					continue
				}
				if strings.EqualFold(uri, pptxCreationIDExtURI) {
					if sc.kind == xmlStart {
						eDepth := 1
						for eDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("creationId") {
									if v := strings.TrimSpace(sc.attrValue("val")); v != "" && creationID == "" {
										if _, perr := strconv.ParseUint(v, 10, 32); perr == nil {
											creationID = v
										}
									}
								}
								if sc.kind == xmlStart {
									eDepth++
								}
							case xmlEnd:
								eDepth--
							}
						}
					}
					continue
				}
				if managedURIs != nil && managedURIs[strings.ToUpper(uri)] {
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
				extXML := sc.captureElementXML()
				if len(extXML) > 0 {
					rawBuf = append(rawBuf, extXML...)
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return rawBuf, guides, creationID
}

// pptxFindPresentationPart 查找演示文稿主部件presentation.xml路径
// 入参: pkg 已打开的OPC容器包
// 返回: string 主部件路径，未找到返回空串
func pptxFindPresentationPart(pkg *opcPackage) string {
	if rel, ok := pkg.firstRelByType("", relTypeOfficeDocument); ok {
		target := pkg.resolveTarget("", rel.Target)
		if target != "" && pkg.hasPart(target) {
			return target
		}
	}
	if pkg.hasPart("ppt/presentation.xml") {
		return "ppt/presentation.xml"
	}
	return ""
}

// pptxRelMatches 判断关系类型是否匹配指定标准或Strict后缀
// 入参: relType 待判断的关系类型URI, exact 精确匹配的关系类型URI, suffix 备选关系类型后缀
// 返回: bool 是否匹配目标关系类型
func pptxRelMatches(relType, exact, suffix string) bool {
	return matchRelType(relType, exact) || (suffix != "" && strings.HasSuffix(relType, suffix))
}

// pptxFindRelBySuffix 按标准类型或后缀查找部件的首条目标路径
// 入参: pkg 已打开的OPC容器包, part 源部件路径, exact 精确匹配的关系类型URI, suffix 备选关系类型后缀
// 返回: string 解析后的目标路径或外部URI，未找到返回空串
func pptxFindRelBySuffix(pkg *opcPackage, part, exact, suffix string) string {
	if rel, ok := pkg.firstRelByType(part, exact); ok {
		if strings.EqualFold(rel.TargetMode, "External") {
			return rel.Target
		}
		return pkg.resolveTarget(part, rel.Target)
	}
	if suffix != "" {
		rels, err := pkg.relsFor(part)
		if err != nil {
			return ""
		}
		for _, r := range rels {
			if strings.HasSuffix(r.Type, suffix) {
				if strings.EqualFold(r.TargetMode, "External") {
					return r.Target
				}
				return pkg.resolveTarget(part, r.Target)
			}
		}
	}
	return ""
}

// pptxScanAlternateContent 按mc:Choice/Fallback单次协商解析AlternateContent（受支持Choice选定后绝不回退重扫Fallback，并限制嵌套深度防DoS与栈溢出）
// 入参: sc 指向AlternateContent起始标签的XML扫描器, parseBranch 解析选定分支内容的回调
func pptxScanAlternateContent(sc *xmlScanner, parseBranch func(branchSc *xmlScanner) bool) {
	pptxScanAlternateContentDepth(sc, 0, parseBranch)
}

// pptxScanAlternateContentDepth 带嵌套深度保护地单次协商解析<mc:AlternateContent>
// 入参: sc 指向AlternateContent起始标签的XML扫描器, depth 当前嵌套深度, parseBranch 解析选定分支内容的回调
func pptxScanAlternateContentDepth(sc *xmlScanner, depth int, parseBranch func(branchSc *xmlScanner) bool) {
	pptxScanAlternateContentDepthWithLimits(sc, depth, parseBranch, nil)
}

// pptxScanAlternateContentDepthWithLimits 在给定PPTX限额下带嵌套深度保护地单次协商解析<mc:AlternateContent>
// 入参: sc 指向AlternateContent起始标签的XML扫描器, depth 当前嵌套深度, parseBranch 解析选定分支内容的回调, lim PPTX限额控制对象
func pptxScanAlternateContentDepthWithLimits(sc *xmlScanner, depth int, parseBranch func(branchSc *xmlScanner) bool, lim *pptxParseLimits) {
	if sc.kind != xmlStart {
		return
	}
	maxD := pptxMaxGroupDepth
	if lim != nil {
		maxD = lim.maxGroupDepth
	}
	if parseBranch == nil || pptxLimitsGroupDepthExceeded(lim, depth, "parse") || (maxD > 0 && sc.depth > maxD*2) {
		sc.skipElement()
		return
	}
	sc.scanAlternateContent(mcKnownNamespaceSupported, func(bSc *xmlScanner) {
		parseBranch(bSc)
	})
}

// pptxParseObjDefault 从theme.xml objectDefaults中的spDef/lnDef/txDef原始XML片段解析对象默认样式
// 入参: raw 对象默认样式原始XML字节
// 返回: pptxObjDefault 解析后的对象默认样式
func pptxParseObjDefault(raw []byte) pptxObjDefault {
	var od pptxObjDefault
	if len(raw) == 0 {
		return od
	}
	od.present = true
	sc := newXMLScanner(raw)
	if !sc.next() || sc.kind != xmlStart {
		return od
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "spPr":
					od.shapeProps, od.xfrm, od.hasEffLst, _ = pptxScanShapeProps(sc)
					continue
				case "bodyPr":
					od.bodyProps = pptxScanBodyProps(sc)
					continue
				case "lstStyle":
					od.lstStyle = pptxScanListStyle(sc)
					continue
				case "style":
					od.styleRef = pptxScanStyleRef(sc)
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
	return od
}

// pptxParseThemeStyle 解析theme.xml为配色字体方案、fmtScheme样式列表与objectDefaults默认样式
// 入参: data theme.xml原始字节, partPath 主题部件路径
// 返回: *pptxThemeStyle 主题样式集合指针
func pptxParseThemeStyle(data []byte, partPath string) *pptxThemeStyle {
	th := parseTheme(data)
	ts := &pptxThemeStyle{
		partPath:            partPath,
		objDefPartPath:      partPath,
		fillStylePartPath:   partPath,
		bgFillStylePartPath: partPath,
		cacheKey:            normalizeOPCPartName(partPath),
		theme:               th,
		spDef:               pptxParseObjDefault(th.ObjectDefaults.SpDef.RawXML),
		lnDef:               pptxParseObjDefault(th.ObjectDefaults.LnDef.RawXML),
		txDef:               pptxParseObjDefault(th.ObjectDefaults.TxDef.RawXML),
	}
	if partPath != "" {
		pptxTagListStylePartPath(&ts.spDef.lstStyle, partPath)
		pptxTagListStylePartPath(&ts.lnDef.lstStyle, partPath)
		pptxTagListStylePartPath(&ts.txDef.lstStyle, partPath)
	}
	if len(data) == 0 {
		return ts
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart && sc.isLocal("fmtScheme") {
			pptxScanFmtScheme(sc, ts)
			break
		}
	}
	return ts
}

// pptxScanFmtScheme 解析<a:fmtScheme>中的fillStyleLst、lnStyleLst、effectStyleLst与bgFillStyleLst
// 入参: sc 指向fmtScheme起始标签的XML扫描器, ts 目标主题样式集合指针
func pptxScanFmtScheme(sc *xmlScanner, ts *pptxThemeStyle) {
	depth := 1
	section := ""
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "fillStyleLst", "lnStyleLst", "effectStyleLst", "bgFillStyleLst":
					section = string(sc.local)
				default:
					section = ""
				}
			} else if depth == 2 {
				if section == "fillStyleLst" && isDMLFillTag(sc.local) {
					ts.fillStyles = append(ts.fillStyles, scanDMLFill(sc))
					continue
				}
				if section == "bgFillStyleLst" && isDMLFillTag(sc.local) {
					ts.bgFillStyle = append(ts.bgFillStyle, scanDMLFill(sc))
					continue
				}
				if section == "lnStyleLst" && sc.isLocal("ln") {
					ts.lineStyles = append(ts.lineStyles, scanDMLStroke(sc))
					continue
				}
				if section == "effectStyleLst" && sc.isLocal("effectStyle") {
					var es pptxEffectStyle
					if sc.kind == xmlStart {
						esDepth := 1
						for esDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if esDepth == 1 {
									switch string(sc.local) {
									case "effectLst", "effectDag":
										es.effects = dmlScanEffects(sc)
										continue
									case "scene3d":
										es.scene3D = scanDMLScene3D(sc)
										continue
									case "sp3d":
										es.shape3D = scanDMLShape3D(sc)
										continue
									}
								}
								if sc.kind == xmlStart {
									esDepth++
								}
							case xmlEnd:
								esDepth--
							}
						}
					}
					ts.effectStyles = append(ts.effectStyles, es)
					continue
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 1 {
				section = ""
			}
		}
	}
}

// pptxCloneThemeStyle 深拷贝pptxThemeStyle以便安全叠加Layout或Slide级themeOverride
// 入参: src 源主题样式集合指针
// 返回: *pptxThemeStyle 深拷贝后的主题样式集合指针
func pptxCloneThemeStyle(src *pptxThemeStyle) *pptxThemeStyle {
	if src == nil {
		return pptxParseThemeStyle(nil, "")
	}
	dst := &pptxThemeStyle{
		partPath:            src.partPath,
		objDefPartPath:      src.objDefPartPath,
		fillStylePartPath:   src.fillStylePartPath,
		bgFillStylePartPath: src.bgFillStylePartPath,
		cacheKey:            src.cacheKey,
		spDef:               src.spDef,
		lnDef:               src.lnDef,
		txDef:               src.txDef,
	}
	if src.theme != nil {
		th := *src.theme
		th.Colors = make(map[string]gfxgo.Color, len(src.theme.Colors))
		for k, v := range src.theme.Colors {
			th.Colors[k] = v
		}
		if len(src.theme.MajorFont.Scripts) > 0 {
			th.MajorFont.Scripts = make(map[string]string, len(src.theme.MajorFont.Scripts))
			for k, v := range src.theme.MajorFont.Scripts {
				th.MajorFont.Scripts[k] = v
			}
		}
		if len(src.theme.MinorFont.Scripts) > 0 {
			th.MinorFont.Scripts = make(map[string]string, len(src.theme.MinorFont.Scripts))
			for k, v := range src.theme.MinorFont.Scripts {
				th.MinorFont.Scripts[k] = v
			}
		}
		dst.theme = &th
	} else {
		dst.theme = defaultTheme()
	}
	if len(src.fillStyles) > 0 {
		dst.fillStyles = append([]dmlFill(nil), src.fillStyles...)
	}
	if len(src.lineStyles) > 0 {
		dst.lineStyles = append([]dmlStroke(nil), src.lineStyles...)
	}
	if len(src.effectStyles) > 0 {
		dst.effectStyles = append([]pptxEffectStyle(nil), src.effectStyles...)
	}
	if len(src.bgFillStyle) > 0 {
		dst.bgFillStyle = append([]dmlFill(nil), src.bgFillStyle...)
	}
	return dst
}

// pptxApplyThemeOverride 将themeOverride*.xml中的clrScheme、fontScheme与fmtScheme叠加覆盖至主题副本
// 入参: base 基础主题样式集合指针, data themeOverride原始XML字节, ovrPath 主题覆盖部件路径
// 返回: *pptxThemeStyle 叠加覆盖后的主题样式集合指针
func pptxApplyThemeOverride(base *pptxThemeStyle, data []byte, ovrPath string) *pptxThemeStyle {
	if len(data) == 0 {
		return base
	}
	dst := pptxCloneThemeStyle(base)
	baseKey := dst.cacheKey
	if baseKey == "" {
		baseKey = normalizeOPCPartName(dst.partPath)
	}
	if ovrKey := normalizeOPCPartName(ovrPath); ovrKey != "" {
		dst.cacheKey = baseKey + "\x00" + ovrKey
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart {
			continue
		}
		switch string(sc.local) {
		case "clrScheme":
			parseThemeColorSchemeInto(sc, dst.theme, dst.theme.Colors)
		case "fontScheme":
			parseThemeFontScheme(sc, dst.theme)
		case "fmtScheme":
			var ovrFmt pptxThemeStyle
			pptxScanFmtScheme(sc, &ovrFmt)
			if len(ovrFmt.fillStyles) > 0 {
				dst.fillStyles = ovrFmt.fillStyles
				dst.theme.FmtScheme.FillStyles = append([]dmlFill(nil), ovrFmt.fillStyles...)
				if ovrPath != "" {
					dst.partPath = ovrPath
					dst.fillStylePartPath = ovrPath
				}
			}
			if len(ovrFmt.lineStyles) > 0 {
				dst.lineStyles = ovrFmt.lineStyles
				dst.theme.FmtScheme.LineStyles = append([]dmlStroke(nil), ovrFmt.lineStyles...)
			}
			if len(ovrFmt.effectStyles) > 0 {
				dst.effectStyles = ovrFmt.effectStyles
			}
			if len(ovrFmt.bgFillStyle) > 0 {
				dst.bgFillStyle = ovrFmt.bgFillStyle
				dst.theme.FmtScheme.BgFillStyles = append([]dmlFill(nil), ovrFmt.bgFillStyle...)
				if ovrPath != "" {
					dst.partPath = ovrPath
					dst.bgFillStylePartPath = ovrPath
				}
			}
		}
	}
	return dst
}

// pptxScanClrMap 从clrMap或overrideClrMapping当前标签提取颜色映射表
// 入参: sc 指向颜色映射标签的XML扫描器
// 返回: map[string]string 槽位名到主题色名映射表
func pptxScanClrMap(sc *xmlScanner) map[string]string {
	m := make(map[string]string, 12)
	for k, v := range pptxDefaultClrMap {
		m[k] = v
	}
	for _, slot := range []string{"bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"} {
		if val, ok := sc.attrString(slot); ok && val != "" {
			m[slot] = val
		}
	}
	return m
}

// pptxScanClrMapOvr 扫描<p:clrMapOvr>判断是否覆盖颜色映射或显式重置为母版颜色映射
// 入参: sc 指向clrMapOvr起始标签的XML扫描器
// 返回: map[string]string 覆盖后的颜色映射表, bool 是否存在显式覆盖映射, bool 是否显式重置为masterClrMapping
func pptxScanClrMapOvr(sc *xmlScanner) (map[string]string, bool, bool) {
	if sc.kind != xmlStart {
		return nil, false, false
	}
	var ovr map[string]string
	hasOvr := false
	resetMaster := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("overrideClrMapping") {
					ovr = pptxScanClrMap(sc)
					hasOvr = true
					resetMaster = false
				} else if sc.isLocal("masterClrMapping") {
					ovr = nil
					hasOvr = false
					resetMaster = true
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return ovr, hasOvr, resetMaster
}

// pptxScanHFVisibility 扫描<p:hf>页眉页脚占位符显隐控制标志
// 入参: sc 指向hf标签的XML扫描器
// 返回: pptxHFVisibility 页眉页脚显隐配置
func pptxScanHFVisibility(sc *xmlScanner) pptxHFVisibility {
	var hf pptxHFVisibility
	if v, ok := sc.attrString("sldNum"); ok {
		hf.hasSldNum = true
		hf.sldNum = parseXMLBoolAttr(v)
	}
	if v, ok := sc.attrString("ftr"); ok {
		hf.hasFtr = true
		hf.ftr = parseXMLBoolAttr(v)
	}
	if v, ok := sc.attrString("dt"); ok {
		hf.hasDt = true
		hf.dt = parseXMLBoolAttr(v)
	}
	if v, ok := sc.attrString("hdr"); ok {
		hf.hasHdr = true
		hf.hdr = parseXMLBoolAttr(v)
	}
	if sc.kind == xmlStart {
		sc.skipElement()
	}
	return hf
}

// pptxMergeHFVisibility 合并母版/版式/幻灯片三层<p:hf>显隐控制标志
// 入参: base 上级显隐配置, ovr 下级覆盖显隐配置
// 返回: pptxHFVisibility 合并后的显隐配置
func pptxMergeHFVisibility(base, ovr pptxHFVisibility) pptxHFVisibility {
	out := base
	if ovr.hasSldNum {
		out.hasSldNum = true
		out.sldNum = ovr.sldNum
	}
	if ovr.hasFtr {
		out.hasFtr = true
		out.ftr = ovr.ftr
	}
	if ovr.hasDt {
		out.hasDt = true
		out.dt = ovr.dt
	}
	if ovr.hasHdr {
		out.hasHdr = true
		out.hdr = ovr.hdr
	}
	return out
}

// pptxIsHFPlaceholder 判断占位符类型是否属于页码/页脚/日期/页眉自动继承占位符
// 入参: phType 占位符类型名
// 返回: bool 是否属于页眉页脚占位符
func pptxIsHFPlaceholder(phType string) bool {
	switch phType {
	case "sldNum", "ftr", "dt", "hdr":
		return true
	}
	return false
}

// pptxEffectiveFirstSlideNum 统一计算演示文稿生效起始页码并区分未设置(默认1)与显式0
// 入参: firstSlideNum 起始页码字段值, hasFirstSlideNum 是否显式指定起始页码
// 返回: int 生效的起始页码
func pptxEffectiveFirstSlideNum(firstSlideNum int, hasFirstSlideNum bool) int {
	if hasFirstSlideNum && firstSlideNum >= 0 {
		return firstSlideNum
	}
	if firstSlideNum > 0 {
		return firstSlideNum
	}
	return 1
}

// pptxHFAllowed 按ECMA-376规范判断指定页眉页脚占位符在生效<p:hf>配置下是否允许显示（省略属性缺省为true）
// 入参: hf 生效的页眉页脚显隐配置, phType 占位符类型名
// 返回: bool 是否允许显示该占位符
func pptxHFAllowed(hf pptxHFVisibility, phType string) bool {
	switch phType {
	case "sldNum":
		return !hf.hasSldNum || hf.sldNum
	case "ftr":
		return !hf.hasFtr || hf.ftr
	case "dt":
		return !hf.hasDt || hf.dt
	case "hdr":
		return !hf.hasHdr || hf.hdr
	}
	return false
}

// pptxScanBgPr 扫描<p:bgPr>内的填充样式与视觉效果列表
// 入参: sc 指向bgPr起始标签的XML扫描器, bg 待填充的背景定义指针
func pptxScanBgPr(sc *xmlScanner, bg *pptxBackground) {
	if sc.kind != xmlStart {
		return
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("AlternateContent") && sc.kind == xmlStart {
					pptxScanAlternateContent(sc, func(bSc *xmlScanner) bool {
						before := bg.hasFill || bg.hasEffects
						pptxScanBgPr(bSc, bg)
						return (bg.hasFill || bg.hasEffects) != before || bg.hasFill
					})
					continue
				}
				if isDMLFillTag(sc.local) {
					if sc.isLocal("gradFill") {
						bg.gradFlip = sc.attrValue("flip")
					}
					if sc.isLocal("blipFill") {
						bg.fill = pptxScanBlipFill(sc)
					} else {
						bg.fill = scanDMLFill(sc)
					}
					bg.hasFill = true
					continue
				}
				if sc.isLocal("effectLst") || sc.isLocal("effectDag") {
					bg.effects = dmlScanEffects(sc)
					bg.hasEffects = pptxHasDMLEffects(bg.effects)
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
}

// pptxScanBackground 扫描<p:bg>中的<p:bgPr>、<p:bgRef>及<mc:AlternateContent>定义
// 入参: sc 指向bg起始标签的XML扫描器, partPath 所属源部件路径
// 返回: pptxBackground 解析后的背景定义
func pptxScanBackground(sc *xmlScanner, partPath string) pptxBackground {
	bg := pptxBackground{present: true, partPath: partPath}
	if sc.kind != xmlStart {
		return bg
	}
	var scanContent func(s *xmlScanner) bool
	scanContent = func(s *xmlScanner) bool {
		found := false
		depth := 1
		for depth > 0 && s.next() {
			switch s.kind {
			case xmlStart, xmlSelfClose:
				if depth == 1 {
					if s.isLocal("AlternateContent") && s.kind == xmlStart {
						pptxScanAlternateContent(s, func(bSc *xmlScanner) bool {
							if scanContent(bSc) {
								found = true
								return true
							}
							return false
						})
						continue
					}
					if s.isLocal("bgPr") && s.kind == xmlStart {
						pptxScanBgPr(s, &bg)
						found = found || bg.hasFill || bg.hasEffects
						continue
					}
					if s.isLocal("bgRef") {
						bg.hasRef = true
						found = true
						if idx, ok := parseIntBytes(attrOrEmpty(s, "idx")); ok {
							bg.refIdx = int(idx)
						}
						if s.kind == xmlStart {
							bg.refColor = scanChildDMLColor(s)
							bg.hasRefClr = bg.refColor.Kind != dmlColorNone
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
		return found
	}
	scanContent(sc)
	return bg
}

// pptxScanListStyle 扫描<a:lstStyle>或<p:titleStyle>/<p:bodyStyle>/<p:otherStyle>/<p:defaultTextStyle>
// 入参: sc 指向列表样式起始标签的XML扫描器
// 返回: pptxListStyle 解析后的多级大纲样式表
func pptxScanListStyle(sc *xmlScanner) pptxListStyle {
	var ls pptxListStyle
	if sc.kind != xmlStart {
		return ls
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				name := string(sc.local)
				if name == "defPPr" {
					v := pptxScanParaProps(sc)
					ls.def = &v
					continue
				}
				if len(name) == 7 && strings.HasPrefix(name, "lvl") && strings.HasSuffix(name, "pPr") && name[3] >= '1' && name[3] <= '9' {
					idx := int(name[3] - '1')
					v := pptxScanParaProps(sc)
					ls.levels[idx] = &v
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
	return ls
}

// pptxScanTabList 扫描<a:tabLst>内的全部制表位定义并按水平位置升序排序
// 入参: sc 指向tabLst起始标签的XML扫描器
// 返回: []SlideTabStop 按位置升序排列的制表位切片
func pptxScanTabList(sc *xmlScanner) []SlideTabStop {
	if sc.kind != xmlStart {
		return nil
	}
	var tabs []SlideTabStop
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("tab") {
				if pos, ok := parseFloatBytes(attrOrEmpty(sc, "pos")); ok {
					al := sc.attrValue("algn")
					if al == "" {
						al = "l"
					}
					tabs = append(tabs, SlideTabStop{Pos: emuToPt(pos), Align: al})
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	if len(tabs) > 1 {
		sort.SliceStable(tabs, func(i, j int) bool { return tabs[i].Pos < tabs[j].Pos })
	}
	return tabs
}

// pptxScanParaProps 扫描<a:pPr>或<a:lvlNpPr>段落属性、项目符号样式、制表位与默认字符属性
// 入参: sc 指向段落属性标签的XML扫描器
// 返回: pptxLevelStyle 解析后的段落层级样式
func pptxScanParaProps(sc *xmlScanner) pptxLevelStyle {
	var ps pptxLevelStyle
	if al := sc.attrValue("algn"); al != "" {
		ps.align = pptxMapAlign(al)
	}
	if fa := sc.attrValue("fontAlgn"); fa != "" {
		ps.fontAlign = fa
	}
	if ml, ok := parseFloatBytes(attrOrEmpty(sc, "marL")); ok {
		ps.hasIndentLeft = true
		ps.indentLeft = emuToPt(ml)
	}
	if mr, ok := parseFloatBytes(attrOrEmpty(sc, "marR")); ok {
		ps.hasIndentRight = true
		ps.indentRight = emuToPt(mr)
	}
	if ind, ok := parseFloatBytes(attrOrEmpty(sc, "indent")); ok {
		ps.hasFirstLine = true
		ps.firstLine = emuToPt(ind)
	}
	if dts, ok := parseFloatBytes(attrOrEmpty(sc, "defTabSz")); ok && dts > 0 {
		ps.hasDefTabSize = true
		ps.defTabSize = emuToPt(dts)
	}
	if rv, ok := sc.attrString("rtl"); ok {
		ps.hasRTL = true
		ps.rtl = parseXMLBoolAttr(rv)
	}
	if ev, ok := sc.attrString("eaLnBrk"); ok {
		ps.hasEALnBrk = true
		ps.eaLnBrk = parseXMLBoolAttr(ev)
	}
	if lv, ok := sc.attrString("latinLnBrk"); ok {
		ps.hasLatinLnBrk = true
		ps.latinLnBrk = parseXMLBoolAttr(lv)
	}
	if hv, ok := sc.attrString("hangingPunct"); ok {
		ps.hasHangingPunct = true
		ps.hangingPunct = parseXMLBoolAttr(hv)
	}
	if sc.kind != xmlStart {
		return ps
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "spcBef":
					if v, isPct, ok := pptxScanSpacingElement(sc); ok {
						ps.hasSpaceBefore = true
						ps.spaceBefore = v
						ps.spaceBeforePct = isPct
					}
					continue
				case "spcAft":
					if v, isPct, ok := pptxScanSpacingElement(sc); ok {
						ps.hasSpaceAfter = true
						ps.spaceAfter = v
						ps.spaceAfterPct = isPct
					}
					continue
				case "lnSpc":
					if v, isPct, ok := pptxScanSpacingElement(sc); ok {
						ps.hasLineSpacing = true
						ps.lineSpacing = v
						ps.lineSpacingPts = !isPct
					}
					continue
				case "tabLst":
					ps.hasTabStops = true
					ps.tabStops = pptxScanTabList(sc)
					continue
				case "buClrTx":
					ps.bulletStyle.hasColor = true
					ps.bulletStyle.clrFollowTx = true
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "buClr":
					if sc.kind == xmlStart {
						spec := scanChildDMLColor(sc)
						if spec.Kind != dmlColorNone {
							ps.bulletStyle.hasColor = true
							ps.bulletStyle.clrFollowTx = false
							ps.bulletStyle.color = spec
						}
						continue
					}
				case "buSzTx":
					ps.bulletStyle.sizeFollowTx = true
					ps.bulletStyle.hasSizePct = false
					ps.bulletStyle.hasSizePts = false
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "buSzPct":
					if pct, ok := parseDMLPercentBytes(attrOrEmpty(sc, "val")); ok && pct > 0 {
						ps.bulletStyle.hasSizePct = true
						ps.bulletStyle.sizePct = pct
						ps.bulletStyle.hasSizePts = false
						ps.bulletStyle.sizeFollowTx = false
					}
				case "buSzPts":
					if pts, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && pts > 0 {
						ps.bulletStyle.hasSizePts = true
						ps.bulletStyle.sizePts = pts / 100.0
						ps.bulletStyle.hasSizePct = false
						ps.bulletStyle.sizeFollowTx = false
					}
				case "buFontTx":
					ps.bulletStyle.hasFont = true
					ps.bulletStyle.fontFollowTx = true
					ps.bulletStyle.font = ""
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "buFont":
					if tf := sc.attrValue("typeface"); tf != "" {
						ps.bulletStyle.hasFont = true
						ps.bulletStyle.fontFollowTx = false
						ps.bulletStyle.font = tf
					}
				case "buNone":
					ps.bulletNone = true
					ps.bulletChar = ""
					ps.bulletAutoType = ""
					ps.bulletStyle.hasBlip = false
					ps.bulletStyle.blipRID = ""
				case "buChar":
					ps.bulletNone = false
					ps.bulletChar = sc.attrValue("char")
					ps.bulletAutoType = ""
					ps.bulletStyle.hasBlip = false
				case "buAutoNum":
					ps.bulletNone = false
					ps.bulletAutoType = sc.attrValue("type")
					ps.bulletChar = ""
					ps.bulletStyle.hasBlip = false
					if st, ok := parseIntBytes(attrOrEmpty(sc, "startAt")); ok && st > 0 {
						if st > 32767 {
							st = 32767
						}
						ps.bulletStartAt = int(st)
						ps.bulletHasStart = true
					} else {
						ps.bulletStartAt = 1
						ps.bulletHasStart = false
					}
				case "buBlip":
					ps.bulletNone = false
					ps.bulletChar = ""
					ps.bulletAutoType = ""
					if sc.kind == xmlStart {
						bDepth := 1
						for bDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("blip") {
									var tmp dmlFill
									scanDMLBlipElement(sc, &tmp)
									if tmp.BlipSVGRID != "" {
										ps.bulletStyle.hasBlip = true
										ps.bulletStyle.blipRID = tmp.BlipSVGRID
									} else if tmp.BlipRID != "" {
										ps.bulletStyle.hasBlip = true
										ps.bulletStyle.blipRID = tmp.BlipRID
									}
									continue
								}
								if sc.kind == xmlStart {
									bDepth++
								}
							case xmlEnd:
								bDepth--
							}
						}
						continue
					}
				case "defRPr":
					ps.defRun = pptxScanRunProps(sc)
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
	return ps
}

// pptxScanSpacingElement 扫描<a:spcBef>/<a:spcAft>/<a:lnSpc>中的spcPts或spcPct值
// 入参: sc 指向间距起始标签的XML扫描器
// 返回: float64 间距数值(pt或倍数), bool 是否为百分比倍数, bool 是否成功解析
func pptxScanSpacingElement(sc *xmlScanner) (float64, bool, bool) {
	if sc.kind != xmlStart {
		return 0, false, false
	}
	val := 0.0
	isPct := false
	found := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("spcPts") {
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok {
						val = v / 100.0
						isPct = false
						found = true
					}
				} else if sc.isLocal("spcPct") {
					if v, ok := parseDMLPercentBytes(attrOrEmpty(sc, "val")); ok {
						val = v
						isPct = true
						found = true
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
	return val, isPct, found
}

// pptxMapUnderlineStyle 将DrawingML全部17种ST_TextUnderlineType映射为SceneText下划线样式名
// 入参: u DrawingML下划线类型属性值
// 返回: bool 是否启用下划线, string 标准下划线样式名
func pptxMapUnderlineStyle(u string) (bool, string) {
	switch u {
	case "", "none":
		return false, ""
	case "sng":
		return true, "single"
	case "dbl":
		return true, "double"
	case "heavy":
		return true, "thick"
	case "words":
		return true, "words"
	case "dotted":
		return true, "dotted"
	case "dottedHeavy":
		return true, "dottedHeavy"
	case "dash":
		return true, "dashed"
	case "dashHeavy":
		return true, "dashedHeavy"
	case "dashLong":
		return true, "dashLong"
	case "dashLongHeavy":
		return true, "dashLongHeavy"
	case "dotDash":
		return true, "dotDash"
	case "dotDashHeavy":
		return true, "dashDotHeavy"
	case "dotDotDash":
		return true, "dotDotDash"
	case "dotDotDashHeavy":
		return true, "dashDotDotHeavy"
	case "wavy":
		return true, "wave"
	case "wavyHeavy":
		return true, "wavyHeavy"
	case "wavyDbl":
		return true, "wavyDouble"
	default:
		return true, "single"
	}
}

// pptxScanRunProps 扫描<a:rPr>/<a:defRPr>/<a:endParaRPr>全量字符样式属性
// 入参: sc 指向字符属性标签的XML扫描器
// 返回: pptxRunStyleSpec 解析后的字符样式规格
func pptxScanRunProps(sc *xmlScanner) pptxRunStyleSpec {
	var rs pptxRunStyleSpec
	if sz, ok := parseFloatBytes(attrOrEmpty(sc, "sz")); ok && sz > 0 {
		rs.hasSize = true
		rs.fontSize = sz / 100.0
	}
	if b, ok := sc.attrString("b"); ok {
		rs.hasBold = true
		rs.bold = parseXMLBoolAttr(b)
	}
	if it, ok := sc.attrString("i"); ok {
		rs.hasItalic = true
		rs.italic = parseXMLBoolAttr(it)
	}
	if u, ok := sc.attrString("u"); ok {
		rs.hasUnderline = true
		rs.underline, rs.underlineStyle = pptxMapUnderlineStyle(u)
	}
	if st, ok := sc.attrString("strike"); ok {
		rs.hasStrike = true
		rs.strikeout = st != "" && st != "noStrike"
		rs.doubleStrike = st == "dblStrike"
	}
	if bl, ok := parseDMLPercentBytes(attrOrEmpty(sc, "baseline")); ok {
		rs.hasBaseline = true
		rs.baseline = bl
	}
	if spc, ok := parseFloatBytes(attrOrEmpty(sc, "spc")); ok {
		rs.hasSpacing = true
		rs.charSpacing = spc / 100.0
	}
	if krn, ok := parseFloatBytes(attrOrEmpty(sc, "kern")); ok && krn >= 0 {
		rs.hasKern = true
		rs.kern = krn / 100.0
	}
	if nh, ok := sc.attrString("normalizeH"); ok {
		rs.hasNormalizeH = true
		rs.normalizeH = parseXMLBoolAttr(nh)
	}
	if km, ok := sc.attrString("kumimoji"); ok {
		rs.hasKumimoji = true
		rs.kumimoji = parseXMLBoolAttr(km)
	}
	if np, ok := sc.attrString("noProof"); ok {
		rs.hasNoProof = true
		rs.noProof = parseXMLBoolAttr(np)
	}
	if bmk, ok := sc.attrString("bmk"); ok {
		rs.hasBookmark = true
		rs.bookmark = bmk
	}
	if capVal, ok := sc.attrString("cap"); ok {
		rs.hasCap = true
		rs.cap = capVal
	}
	if lv, ok := sc.attrString("lang"); ok && lv != "" {
		rs.lang = lv
	}
	if alv, ok := sc.attrString("altLang"); ok && alv != "" {
		rs.altLang = alv
	}
	if rv, ok := sc.attrString("rtl"); ok {
		rs.hasRTL = true
		rs.rtl = parseXMLBoolAttr(rv)
	}
	if sc.kind != xmlStart {
		return rs
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "noFill", "solidFill", "gradFill", "pattFill", "grpFill":
					rs.hasFill = true
					if sc.isLocal("gradFill") {
						rs.gradFlip = sc.attrValue("flip")
					}
					rs.fill = scanDMLFill(sc)
					continue
				case "blipFill":
					rs.hasFill = true
					rs.fill = pptxScanBlipFill(sc)
					continue
				case "ln":
					rs.hasStroke = true
					rs.stroke = scanDMLStroke(sc)
					continue
				case "effectLst", "effectDag":
					rs.effects = dmlScanEffects(sc)
					rs.hasEffects = true
					continue
				case "highlight":
					if sc.kind == xmlStart {
						spec := scanChildDMLColor(sc)
						if spec.Kind != dmlColorNone {
							rs.hasHighlight = true
							rs.highlight = spec
						}
						continue
					}
				case "uLnTx":
					rs.hasULn = true
					rs.uLnFollowTx = true
					rs.uLn = nil
				case "uLn":
					ulSt := scanDMLStroke(sc)
					rs.hasULn = true
					rs.uLnFollowTx = false
					rs.uLn = &ulSt
					if ulSt.Fill.Kind == dmlFillSolid && ulSt.Fill.Color.Kind != dmlColorNone {
						rs.hasULColor = true
						rs.ulColor = ulSt.Fill.Color
					}
					continue
				case "uFillTx":
					rs.hasUFill = true
					rs.uFillFollowTx = true
					rs.uFill = nil
				case "uFill":
					if sc.kind == xmlStart {
						ufDepth := 1
						for ufDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if ufDepth == 1 && isDMLFillTag(sc.local) {
									uf := scanDMLFill(sc)
									rs.hasUFill = true
									rs.uFillFollowTx = false
									rs.uFill = &uf
									if uf.Kind == dmlFillSolid && uf.Color.Kind != dmlColorNone {
										rs.hasULColor = true
										rs.ulColor = uf.Color
									} else if len(uf.GradStops) > 0 && uf.GradStops[0].Color.Kind != dmlColorNone {
										rs.hasULColor = true
										rs.ulColor = uf.GradStops[0].Color
									}
									continue
								}
								if sc.kind == xmlStart {
									ufDepth++
								}
							case xmlEnd:
								ufDepth--
							}
						}
						continue
					}
				case "rtl":
					rs.hasRTL = true
					if rv, ok := sc.attrString("val"); ok {
						rs.rtl = parseXMLBoolAttr(rv)
					} else {
						rs.rtl = true
					}
				case "latin":
					if tf := sc.attrValue("typeface"); tf != "" {
						rs.latinFont = tf
					}
				case "ea":
					if tf := sc.attrValue("typeface"); tf != "" {
						rs.eaFont = tf
					}
				case "cs":
					if tf := sc.attrValue("typeface"); tf != "" {
						rs.csFont = tf
					}
				case "sym":
					if tf := sc.attrValue("typeface"); tf != "" {
						rs.symFont = tf
					}
				case "hlinkClick":
					act := pptxScanRawAction(sc)
					if act.present {
						rs.clickAction = act
						if act.rid != "" {
							rs.linkRID = act.rid
						}
					}
					continue
				case "hlinkMouseOver":
					act := pptxScanRawAction(sc)
					if act.present {
						rs.hoverAction = act
					}
					continue
				case "ligatures", "numForm", "numSpacing", "stylisticSets", "cntxtAlts", "extLst":
					pptxScanRunOpenType(sc, &rs)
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
	return rs
}

// pptxScanRunOpenType 扫描<a:rPr>直接子节点或<a:extLst>内的a14 OpenType高级排版特性
// 入参: sc 指向目标特性或extLst标签的XML扫描器, rs 目标字符样式规格指针
func pptxScanRunOpenType(sc *xmlScanner, rs *pptxRunStyleSpec) {
	ensureOT := func() *OpenTypeFeatures {
		if rs.openType == nil {
			rs.openType = &OpenTypeFeatures{}
		}
		return rs.openType
	}
	applyTag := func(s *xmlScanner) {
		switch string(s.local) {
		case "ligatures":
			if v := s.attrValue("val"); v != "" {
				ensureOT().Ligatures = v
			}
		case "numForm":
			if v := s.attrValue("val"); v != "" {
				ensureOT().NumForm = v
			}
		case "numSpacing":
			if v := s.attrValue("val"); v != "" {
				ensureOT().NumSpacing = v
			}
		case "cntxtAlts":
			v := true
			if raw, ok := s.attrString("val"); ok {
				v = parseXMLBoolAttr(raw)
			}
			ensureOT().ContextualAlts = &v
		case "styleSet", "stylisticSet":
			if id, ok := parseIntBytes(attrOrEmpty(s, "id")); ok && id >= 1 && id <= 20 {
				ensureOT().StylisticSetMask |= 1 << uint(id-1)
			}
		}
	}
	applyTag(sc)
	if sc.kind != xmlStart {
		return
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			applyTag(sc)
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// pptxAttrRID 读取r:id或id关系标识符属性
// 入参: sc 当前标签位置的XML扫描器
// 返回: string 关系ID，不存在返回空串
func pptxAttrRID(sc *xmlScanner) string {
	if rid, ok := sc.attrString("r:id"); ok && rid != "" {
		return rid
	}
	if rid, ok := sc.attrString("id"); ok && rid != "" {
		return rid
	}
	if v, ok := sc.attrByLocal("id"); ok && len(v) > 0 {
		return decodeXMLText(v)
	}
	return ""
}

// pptxAttrLinkOrEmbed 读取r:embed、r:link或r:id音视频媒体关系标识符属性
// 入参: sc 当前标签位置的XML扫描器
// 返回: string 媒体关系ID，不存在返回空串
func pptxAttrLinkOrEmbed(sc *xmlScanner) string {
	for _, k := range []string{"r:embed", "r:link", "embed", "link", "r:id", "id"} {
		if v, ok := sc.attrString(k); ok && v != "" {
			return v
		}
	}
	if v, ok := sc.attrByLocal("embed"); ok && len(v) > 0 {
		return decodeXMLText(v)
	}
	if v, ok := sc.attrByLocal("link"); ok && len(v) > 0 {
		return decodeXMLText(v)
	}
	return ""
}

// pptxScanRawAction 扫描<a:hlinkClick>或<a:hlinkMouseOver>完整属性及内嵌<a:snd>音效
// 入参: sc 指向hlinkClick或hlinkMouseOver标签的XML扫描器
// 返回: pptxRawAction 解析后的原始动作配置
func pptxScanRawAction(sc *xmlScanner) pptxRawAction {
	act := pptxRawAction{
		present:     true,
		rid:         pptxAttrRID(sc),
		action:      sc.attrValue("action"),
		tooltip:     sc.attrValue("tooltip"),
		targetFrame: sc.attrValue("tgtFrame"),
	}
	if v, ok := sc.attrString("highlightClick"); ok {
		b := parseXMLBoolAttr(v)
		act.highlight = &b
	}
	if v, ok := sc.attrString("endSnd"); ok {
		act.endSound = parseXMLBoolAttr(v)
	}
	if v, ok := sc.attrString("history"); ok {
		b := parseXMLBoolAttr(v)
		act.history = &b
	}
	if sc.kind != xmlStart {
		return act
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("snd") {
				act.soundRID = pptxAttrLinkOrEmbed(sc)
				act.soundName = sc.attrValue("name")
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return act
}

// pptxResolveRawAction 将原始动作解析为公开SlideAction（包含内部幻灯片、外部超链接、放映导航与音效字节）
// 入参: pkg OPC容器包, partPath 源部件路径, raw 原始动作配置
// 返回: *SlideAction 解析后的公开动作对象, string 对应的LinkURI字符串
func pptxResolveRawAction(pkg *opcPackage, partPath string, raw pptxRawAction) (*SlideAction, string) {
	if !raw.present {
		return nil, ""
	}
	uri := ""
	if raw.rid != "" && pkg != nil && partPath != "" {
		if target, ok := pkg.resolveRel(partPath, raw.rid); ok {
			uri = target
		}
	}
	var sndData []byte
	sndFmt := ""
	if raw.soundRID != "" && pkg != nil && partPath != "" {
		if target, ok := pkg.resolveRel(partPath, raw.soundRID); ok && target != "" {
			if data, err := pkg.readPart(target); err == nil && len(data) > 0 {
				sndData = bytes.Clone(data)
				sndFmt = strings.ToLower(strings.TrimPrefix(path.Ext(target), "."))
			}
		}
	}
	act := &SlideAction{
		URI:         uri,
		Action:      raw.action,
		Tooltip:     raw.tooltip,
		TargetFrame: raw.targetFrame,
		SoundName:   raw.soundName,
		SoundData:   sndData,
		SoundFormat: sndFmt,
		Highlight:   pptxCloneBoolPtr(raw.highlight),
		EndSound:    raw.endSound,
		History:     pptxCloneBoolPtr(raw.history),
	}
	linkURI := uri
	if linkURI == "" && raw.action != "" {
		linkURI = raw.action
	}
	return act, linkURI
}

// pptxParseShapeID 将十进制形状ID字符串解析为无符号32位整数
// 入参: s 形状ID字符串
// 返回: uint32 解析后的形状编号，非法返回0
func pptxParseShapeID(s string) uint32 {
	if s == "" {
		return 0
	}
	v, err := strconv.ParseUint(strings.TrimSpace(s), 10, 32)
	if err != nil {
		return 0
	}
	return uint32(v)
}

// pptxIsSlideXMLHidden 快速检查单张幻灯片XML根节点<p:sld>是否带有show="0"隐藏属性
// 入参: data 幻灯片原始XML字节
// 返回: bool 是否为隐藏幻灯片
func pptxIsSlideXMLHidden(data []byte) bool {
	if len(data) == 0 {
		return false
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			if sc.isLocal("sld") {
				if v, ok := sc.attrString("show"); ok {
					return !parseXMLBoolAttr(v)
				}
				return false
			}
		}
	}
	return false
}

// pptxParseThemeOverridePublic 解析themeOverride*.xml为公开*Theme模型并保留RawXML（仅填充显式声明的颜色与字体，不引入默认色）
// 入参: data themeOverride XML字节
// 返回: *Theme 公开主题覆盖模型，空或无效返回nil
func pptxParseThemeOverridePublic(data []byte) *Theme {
	if len(bytes.TrimSpace(data)) == 0 {
		return nil
	}
	td := &themeData{
		Colors: make(map[string]gfxgo.Color, 12),
	}
	sc := newXMLScanner(data)
	hasAny := false
	hasColors := false
	hasFonts := false
	for sc.next() {
		if sc.kind != xmlStart {
			continue
		}
		switch string(sc.local) {
		case "clrScheme":
			hasAny = true
			hasColors = true
			if nm := sc.attrValue("name"); nm != "" {
				td.ColorSchemeName = nm
			}
			parseThemeColorSchemeInto(sc, td, td.Colors)
		case "fontScheme":
			hasAny = true
			hasFonts = true
			if nm := sc.attrValue("name"); nm != "" {
				td.FontSchemeName = nm
			}
			parseThemeFontScheme(sc, td)
		case "fmtScheme":
			hasAny = true
			sc.skipElement()
		}
	}
	if !hasAny {
		return nil
	}
	ovr := &Theme{
		RawXML: bytes.Clone(data),
	}
	if hasColors {
		ovr.Colors.Name = td.ColorSchemeName
		if c, ok := td.Colors["dk1"]; ok {
			ovr.Colors.Dark1 = c
		}
		if c, ok := td.Colors["lt1"]; ok {
			ovr.Colors.Light1 = c
		}
		if c, ok := td.Colors["dk2"]; ok {
			ovr.Colors.Dark2 = c
		}
		if c, ok := td.Colors["lt2"]; ok {
			ovr.Colors.Light2 = c
		}
		if c, ok := td.Colors["accent1"]; ok {
			ovr.Colors.Accent1 = c
		}
		if c, ok := td.Colors["accent2"]; ok {
			ovr.Colors.Accent2 = c
		}
		if c, ok := td.Colors["accent3"]; ok {
			ovr.Colors.Accent3 = c
		}
		if c, ok := td.Colors["accent4"]; ok {
			ovr.Colors.Accent4 = c
		}
		if c, ok := td.Colors["accent5"]; ok {
			ovr.Colors.Accent5 = c
		}
		if c, ok := td.Colors["accent6"]; ok {
			ovr.Colors.Accent6 = c
		}
		if c, ok := td.Colors["hlink"]; ok {
			ovr.Colors.Hyperlink = c
		}
		if c, ok := td.Colors["folHlink"]; ok {
			ovr.Colors.FollowedHyperlink = c
		}
	}
	if hasFonts {
		ovr.Fonts.Name = td.FontSchemeName
		ovr.Fonts.Major = themeFontSpecFromCollection(td.MajorFont)
		ovr.Fonts.Minor = themeFontSpecFromCollection(td.MinorFont)
	}
	return ovr
}

// pptxParsePresPropsXML 解析ppt/presProps.xml放映属性配置
// 入参: data presProps.xml原始字节
// 返回: *PresentationProperties 放映属性配置，无效或空返回nil
func pptxParsePresPropsXML(data []byte) *PresentationProperties {
	if len(data) == 0 {
		return nil
	}
	var pp *PresentationProperties
	ensure := func() *PresentationProperties {
		if pp == nil {
			pp = &PresentationProperties{}
		}
		return pp
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "showPr":
			p := ensure()
			if v, ok := sc.attrString("loop"); ok {
				p.Loop = parseXMLBoolAttr(v)
			}
			if v, ok := sc.attrString("showNarration"); ok {
				b := parseXMLBoolAttr(v)
				p.ShowNarration = &b
			}
			if v, ok := sc.attrString("showAnimation"); ok {
				b := parseXMLBoolAttr(v)
				p.ShowAnimation = &b
			}
			if v, ok := sc.attrString("useTimings"); ok {
				b := parseXMLBoolAttr(v)
				p.UseTimings = &b
			}
		case "present":
			ensure().ShowType = "present"
		case "browse":
			ensure().ShowType = "browse"
		case "kiosk":
			ensure().ShowType = "kiosk"
		case "sldAll":
			ensure().ShowSlides = "all"
		case "sldRg":
			p := ensure()
			p.ShowSlides = "range"
			if st, ok := parseIntBytes(attrOrEmpty(sc, "st")); ok {
				p.StartSlide = int(st)
			}
			if ed, ok := parseIntBytes(attrOrEmpty(sc, "end")); ok {
				p.EndSlide = int(ed)
			}
		case "custShow":
			p := ensure()
			p.ShowSlides = "customShow"
			if id, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && id >= 0 {
				uid := uint32(id)
				p.CustomShowID = &uid
			}
		case "penClr":
			if sc.kind == xmlStart {
				spec := scanChildDMLColor(sc)
				if c, ok := builtinDefaultTheme.resolveColor(spec, nil, nil); ok {
					ensure().PenColor = &c
				}
			}
		case "prnPr":
			p := ensure()
			if v := sc.attrValue("prnWhat"); v != "" {
				p.PrintWhat = v
			}
			if v := sc.attrValue("clrMode"); v != "" {
				p.PrintColorMode = v
			}
			if v, ok := sc.attrString("frameSlides"); ok {
				b := parseXMLBoolAttr(v)
				p.FrameSlides = &b
			}
			if v, ok := sc.attrString("hiddenSlides"); ok {
				b := parseXMLBoolAttr(v)
				p.PrintHiddenSlides = &b
			}
			if v, ok := sc.attrString("scaleToFitPaper"); ok {
				b := parseXMLBoolAttr(v)
				p.ScaleToFitPaper = &b
			}
		}
	}
	return pp
}

// pptxClampNumCol 规范化文本框分栏数量（确保不少于1栏，不再人为硬截断正常分栏数）
// 入参: n 原始栏数
// 返回: int 规范化后的有效栏数
func pptxClampNumCol(n int) int {
	if n < 1 {
		return 1
	}
	return n
}

// pptxEffectiveVisualColCount 计算文本框在可用宽度与实际占用栏数下的有效视觉栏数上限（防止rtlCol超大numCol将文字推至画布外）
// 入参: numCol 模型声明栏数, usedCols 实际非空栏数, innerW 文本框内容区可用宽度(pt), spcCol 栏间距(pt)
// 返回: int 约束后的有效视觉栏数
func pptxEffectiveVisualColCount(numCol, usedCols int, innerW, spcCol float64) int {
	numCol = pptxClampNumCol(numCol)
	fitCols := 1
	if step := 8.0 + spcCol; isFiniteFloat(step) && step > 0 && isFiniteFloat(innerW) && innerW > 0 {
		if fcF := math.Floor((innerW + spcCol) / step); isFiniteFloat(fcF) {
			if fcF >= float64(numCol) {
				fitCols = numCol
			} else if fcF > 1 {
				fitCols = int(fcF)
			}
		}
	}
	return min(numCol, max(fitCols, max(usedCols, 1)))
}

// pptxElemTextWrap 返回元素有效自动换行开关（nil默认开启自动换行）
// 入参: el 幻灯片元素模型
// 返回: bool 是否启用自动换行
func pptxElemTextWrap(el SlideElement) bool {
	if el.TextWrap != nil {
		return *el.TextWrap
	}
	return true
}

// pptxEffectiveLinkURI 返回元素或Run的有效超链接或动作目标URI
// 入参: linkURI 显式超链接字符串, act 可选动作配置指针
// 返回: string 有效目标URI
func pptxEffectiveLinkURI(linkURI string, act *SlideAction) string {
	if linkURI != "" {
		return linkURI
	}
	if act != nil {
		if act.URI != "" {
			return act.URI
		}
		if act.Action != "" {
			return act.Action
		}
	}
	return ""
}

// pptxScanGuideLst 扫描<p:guideLst>或<p15:sldGuideLst>中的辅助参考线（含彩色参考线颜色）
// 入参: sc 指向guideLst或sldGuideLst起始标签的XML扫描器
// 返回: []SlideGuide 解析后的参考线列表
func pptxScanGuideLst(sc *xmlScanner) []SlideGuide {
	if sc.kind != xmlStart {
		return nil
	}
	var out []SlideGuide
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("guide") {
				g := SlideGuide{
					ID:          pptxParseShapeID(sc.attrValue("id")),
					Orientation: sc.attrValue("orient"),
				}
				if g.Orientation == "" {
					g.Orientation = "vert"
				}
				if pos, ok := parseFloatBytes(attrOrEmpty(sc, "pos")); ok {
					g.Position = pos / 8.0
				}
				if sc.kind == xmlStart {
					gDepth := 1
					for gDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if sc.isLocal("clr") && sc.kind == xmlStart {
								cs := scanChildDMLColor(sc)
								if c, ok := (*themeData)(nil).resolveColor(cs, nil, nil); ok {
									g.Color = &c
								}
								continue
							}
							if sc.kind == xmlStart {
								gDepth++
							}
						case xmlEnd:
							gDepth--
						}
					}
				}
				out = append(out, g)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return out
}

// pptxScanExtLstPreserving 扫描<p:extLst>提取p15:sldGuideLst彩色参考线并原样保留非受管未知<p:ext>扩展片段
// 入参: sc 指向extLst起始标签的XML扫描器, managedURIs 已由结构化路径生成的受管扩展URI集合
// 返回: []byte 合并保留的未知<p:ext>原始片段切片, []SlideGuide 提取到的彩色参考线列表
func pptxScanExtLstPreserving(sc *xmlScanner, managedURIs map[string]bool) ([]byte, []SlideGuide) {
	if sc.kind != xmlStart {
		return nil, nil
	}
	var rawBuf []byte
	var guides []SlideGuide
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("ext") {
				uri := strings.TrimSpace(sc.attrValue("uri"))
				if strings.EqualFold(uri, pptxGuideExtURI) {
					if sc.kind == xmlStart {
						eDepth := 1
						for eDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("sldGuideLst") && sc.kind == xmlStart {
									guides = append(guides, pptxScanGuideLst(sc)...)
									continue
								}
								if sc.kind == xmlStart {
									eDepth++
								}
							case xmlEnd:
								eDepth--
							}
						}
					}
					continue
				}
				if managedURIs != nil && managedURIs[strings.ToUpper(uri)] {
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
				extXML := sc.captureElementXML()
				if len(extXML) > 0 {
					rawBuf = append(rawBuf, extXML...)
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return rawBuf, guides
}

// pptxParseViewPropsXML 解析ppt/viewProps.xml视图、网格、参考线与未知扩展配置
// 入参: data viewProps.xml原始字节
// 返回: *PresentationViewProperties 视图属性配置，无效或空返回nil
func pptxParseViewPropsXML(data []byte) *PresentationViewProperties {
	if len(data) == 0 {
		return nil
	}
	var vp *PresentationViewProperties
	ensure := func() *PresentationViewProperties {
		if vp == nil {
			vp = &PresentationViewProperties{}
		}
		return vp
	}
	inSlideView := false
	inNotesView := false
	sc := newXMLScanner(data)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "viewPr":
				if lv := sc.attrValue("lastView"); lv != "" {
					ensure().LastView = lv
				}
				if v, ok := sc.attrString("showComments"); ok {
					b := parseXMLBoolAttr(v)
					ensure().ShowComments = &b
				}
			case "slideViewPr":
				if sc.kind == xmlStart {
					inSlideView = true
				}
			case "notesTextViewPr", "notesViewPr":
				if sc.kind == xmlStart {
					inNotesView = true
				}
			case "guideLst":
				if sc.kind == xmlStart {
					if gs := pptxScanGuideLst(sc); len(gs) > 0 {
						ensure().Guides = append(ensure().Guides, gs...)
					}
				}
			case "extLst":
				if sc.kind == xmlStart {
					rawExt, gs := pptxScanExtLstPreserving(sc, nil)
					if len(gs) > 0 {
						ensure().Guides = append(ensure().Guides, gs...)
					}
					if len(rawExt) > 0 {
						ensure().extLstXML = append(ensure().extLstXML, rawExt...)
					}
				}
			case "sx":
				n, okN := parseFloatBytes(attrOrEmpty(sc, "n"))
				d, okD := parseFloatBytes(attrOrEmpty(sc, "d"))
				if okN && okD && d > 0 {
					pct := int(math.Round(n * 100.0 / d))
					if inSlideView && pct > 0 {
						ensure().SlideViewScale = pct
					} else if inNotesView && pct > 0 {
						ensure().NotesViewScale = pct
					}
				}
			case "gridSpacing":
				if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok && cx > 0 {
					ensure().GridSpacingX = emuToPt(cx)
				}
				if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok && cy > 0 {
					ensure().GridSpacingY = emuToPt(cy)
				}
			}
		case xmlEnd:
			switch string(sc.local) {
			case "slideViewPr":
				inSlideView = false
			case "notesTextViewPr", "notesViewPr":
				inNotesView = false
			}
		}
	}
	return vp
}

// pptxHFToPublic 将内部pptxHFVisibility转换为公开*SlideHeaderFooter
// 入参: hf 内部页眉页脚显隐标志
// 返回: *SlideHeaderFooter 公开页眉页脚显隐配置，全部未设置返回nil
func pptxHFToPublic(hf pptxHFVisibility) *SlideHeaderFooter {
	if !hf.hasSldNum && !hf.hasFtr && !hf.hasDt && !hf.hasHdr {
		return nil
	}
	out := &SlideHeaderFooter{}
	if hf.hasSldNum {
		v := hf.sldNum
		out.SlideNumber = &v
	}
	if hf.hasFtr {
		v := hf.ftr
		out.Footer = &v
	}
	if hf.hasDt {
		v := hf.dt
		out.DateTime = &v
	}
	if hf.hasHdr {
		v := hf.hdr
		out.Header = &v
	}
	return out
}

// pptxBgRefToPublic 将内部pptxBackground的<p:bgRef>部分转换为公开*SlideBackgroundRef
// 入参: bg 内部背景定义, th 主题数据, clrMap 颜色映射表
// 返回: *SlideBackgroundRef 公开背景引用指针，无bgRef返回nil
func pptxBgRefToPublic(bg pptxBackground, th *themeData, clrMap map[string]string) *SlideBackgroundRef {
	if !bg.present || !bg.hasRef {
		return nil
	}
	ref := &SlideBackgroundRef{Index: bg.refIdx}
	if bg.hasRefClr {
		if bg.refColor.Kind == dmlColorScheme && bg.refColor.Scheme != "" {
			ref.SchemeColor = bg.refColor.Scheme
		}
		if c, ok := th.resolveColor(bg.refColor, clrMap, nil); ok {
			ref.Color = &c
		}
	}
	return ref
}

// pptxLevelStyleToPublicWithPkg 将内部pptxLevelStyle转换为公开*SlideTextLevelStyle并可选加载图片项目符号字节
// 入参: ls 内部大纲层级样式, th 主题数据, clrMap 颜色映射表, pkg 可选OPC容器包, partPath 源部件路径
// 返回: *SlideTextLevelStyle 公开层级样式指针
func pptxLevelStyleToPublicWithPkg(ls pptxLevelStyle, th *themeData, clrMap map[string]string, pkg *opcPackage, partPath string) *SlideTextLevelStyle {
	out := &SlideTextLevelStyle{
		Align:          ls.align,
		FontAlign:      ls.fontAlign,
		IndentLeft:     ls.indentLeft,
		IndentRight:    ls.indentRight,
		FirstLine:      ls.firstLine,
		Bullet:         ls.bulletChar,
		BulletAutoType: ls.bulletAutoType,
		BulletFont:     ls.bulletStyle.font,
		BulletNone:     ls.bulletNone,
		FontFamily:     ls.defRun.latinFont,
		FontEastAsia:   ls.defRun.eaFont,
		FontCS:         ls.defRun.csFont,
		FontSize:       ls.defRun.fontSize,
	}
	if ls.hasSpaceBefore {
		if ls.spaceBeforePct {
			out.SpaceBeforePct = ls.spaceBefore
		} else {
			out.SpaceBefore = ls.spaceBefore
		}
	}
	if ls.hasSpaceAfter {
		if ls.spaceAfterPct {
			out.SpaceAfterPct = ls.spaceAfter
		} else {
			out.SpaceAfter = ls.spaceAfter
		}
	}
	if ls.hasLineSpacing {
		if ls.lineSpacingPts {
			out.LineSpacingPt = ls.lineSpacing
		} else {
			out.LineSpacing = ls.lineSpacing
		}
	}
	if ls.bulletHasStart {
		out.BulletStartAt = ls.bulletStartAt
	}
	if ls.bulletStyle.hasSizePct {
		out.BulletSizePct = ls.bulletStyle.sizePct
	}
	if ls.bulletStyle.hasSizePts {
		out.BulletSizePt = ls.bulletStyle.sizePts
	}
	if ls.bulletStyle.hasBlip && ls.bulletStyle.blipRID != "" && pkg != nil {
		bp := ls.bulletStyle.blipPartPath
		if bp == "" {
			bp = partPath
		}
		if bp != "" {
			if rel, ok := pkg.relByID(bp, ls.bulletStyle.blipRID); ok && !strings.EqualFold(rel.TargetMode, "External") {
				if tgt := pkg.resolveTarget(bp, rel.Target); tgt != "" {
					if data, err := pkg.readPart(tgt); err == nil && len(data) > 0 {
						out.BulletImage = data
						out.BulletImageFormat = strings.ToLower(strings.TrimPrefix(path.Ext(tgt), "."))
					}
				}
			}
		}
	}
	if ls.hasTabStops && len(ls.tabStops) > 0 {
		out.TabStops = append([]SlideTabStop(nil), ls.tabStops...)
	}
	if ls.hasRTL {
		v := ls.rtl
		out.RTL = &v
	}
	if ls.bulletStyle.hasColor && !ls.bulletStyle.clrFollowTx && ls.bulletStyle.color.Kind != dmlColorNone {
		if c, ok := th.resolveColor(ls.bulletStyle.color, clrMap, nil); ok {
			out.BulletColor = &c
		}
	}
	if ls.defRun.hasBold {
		v := ls.defRun.bold
		out.Bold = &v
	}
	if ls.defRun.hasItalic {
		v := ls.defRun.italic
		out.Italic = &v
	}
	if ls.defRun.hasUnderline {
		v := ls.defRun.underline
		out.Underline = &v
		out.UnderlineStyle = ls.defRun.underlineStyle
	}
	if ls.defRun.hasULColor && ls.defRun.ulColor.Kind != dmlColorNone {
		if c, ok := th.resolveColor(ls.defRun.ulColor, clrMap, nil); ok {
			out.UnderlineColor = &c
		}
	}
	if ls.defRun.hasStrike {
		v := ls.defRun.strikeout
		out.Strikeout = &v
		if ls.defRun.doubleStrike {
			dv := true
			out.DoubleStrike = &dv
		}
	}
	if ls.defRun.hasCap {
		out.Cap = ls.defRun.cap
	}
	if ls.defRun.hasSpacing {
		out.CharSpacing = ls.defRun.charSpacing
	}
	if ls.defRun.hasFill && ls.defRun.fill.Kind == dmlFillSolid {
		if ls.defRun.fill.Color.Kind == dmlColorScheme && ls.defRun.fill.Color.Scheme != "" {
			out.SchemeColor = ls.defRun.fill.Color.Scheme
		}
		if c, ok := th.resolveColor(ls.defRun.fill.Color, clrMap, nil); ok {
			out.Color = &c
		}
	}
	if ls.defRun.hasStroke {
		out.Stroke = dmlStrokeToSceneStroke(ls.defRun.stroke, gfxgo.RectXYWH(0, 0, 100, 20), th, clrMap, nil)
	}
	if ls.defRun.hasEffects {
		out.Effects = dmlEffectsToSceneEffects(ls.defRun.effects, th, clrMap, nil)
	}
	return out
}

// pptxListStyleToPublicWithPkg 将内部pptxListStyle转换为公开*SlideTextStyle并可选加载图片项目符号
// 入参: ls 内部列表样式表, th 主题数据, clrMap 颜色映射表, pkg 可选OPC容器包, partPath 源部件路径
// 返回: *SlideTextStyle 公开文本样式链，全部未设置返回nil
func pptxListStyleToPublicWithPkg(ls pptxListStyle, th *themeData, clrMap map[string]string, pkg *opcPackage, partPath string) *SlideTextStyle {
	hasAny := ls.def != nil
	for i := 0; i < 9 && !hasAny; i++ {
		if ls.levels[i] != nil {
			hasAny = true
		}
	}
	if !hasAny {
		return nil
	}
	out := &SlideTextStyle{}
	if ls.def != nil {
		out.Default = pptxLevelStyleToPublicWithPkg(*ls.def, th, clrMap, pkg, partPath)
	}
	for i := 0; i < 9; i++ {
		if ls.levels[i] != nil {
			out.Levels[i] = pptxLevelStyleToPublicWithPkg(*ls.levels[i], th, clrMap, pkg, partPath)
		}
	}
	return out
}

// pptxScanTiming 扫描幻灯片/版式/母版<p:timing>完整时间轴（嵌套par/seq/excl树、stCondLst/endCondLst、onMediaBookmark、bldP全量属性及bldDgm/bldOleChart/bldGraphic）
// 入参: sc 指向timing起始标签的XML扫描器
// 返回: map[string]pptxMediaTiming 媒体播放配置, []SlideAnimation 对象动画列表, *SlideTimeNode 完整嵌套时间树根节点, []SlideBuildEntry 构建配置列表, []byte 原始timing XML
func pptxScanTiming(sc *xmlScanner) (map[string]pptxMediaTiming, []SlideAnimation, *SlideTimeNode, []SlideBuildEntry, []byte) {
	return pptxScanTimingWithLimits(sc, nil)
}

// pptxScanTimingWithLimits 在给定PPTX限额下扫描幻灯片/版式/母版<p:timing>完整时间轴并在触限时发出诊断告警
// 入参: sc 指向timing起始标签的XML扫描器, lim PPTX限额控制对象
// 返回: map[string]pptxMediaTiming 媒体播放配置, []SlideAnimation 对象动画列表, *SlideTimeNode 完整嵌套时间树根节点, []SlideBuildEntry 构建配置列表, []byte 原始timing XML
func pptxScanTimingWithLimits(sc *xmlScanner, lim *pptxParseLimits) (map[string]pptxMediaTiming, []SlideAnimation, *SlideTimeNode, []SlideBuildEntry, []byte) {
	if sc.kind != xmlStart {
		return nil, nil, nil, nil, nil
	}
	startPos := sc.tagStart
	out := make(map[string]pptxMediaTiming)
	var anims []SlideAnimation
	var buildList []SlideBuildEntry
	var rootNode *SlideTimeNode
	type parFrame struct {
		depth    int
		tagStart int
		animIdx  int
	}
	type mediaFrame struct {
		depth            int
		spid             string
		autoPlay         bool
		loop             bool
		hasVolume        bool
		volume           float64
		playAcrossSlides bool
		hideDuringShow   bool
		fullScreen       bool
		stCondDepth      int
		endCondDepth     int
		curEndCond       SlideTimeCond
		hasEndCond       bool
		endConds         []SlideTimeCond
	}
	type animFrame struct {
		depth        int
		parDepth     int
		parStart     int
		anim         SlideAnimation
		inStCond     bool
		stCondDepth  int
		inEndCond    bool
		endCondDepth int
		curEndCond   SlideTimeCond
		hasEndCond   bool
		inChild      bool
		inAnimScale  bool
		inAnimClr    bool
		clrSlot      string
		inSet        bool
		setAttr      string
		setTo        bool
		inAnim       bool
		curTrack     SlideAnimTrack
		inTavLst     bool
		curTav       SlideAnimKeyframe
		inTav        bool
		inClrVal     bool
		inSpTgt      bool
		inGraphicEl  bool
	}
	type interSeqFrame struct {
		depth        int
		triggerID    uint32
		triggerEvent string
		triggerBmk   string
		inStCond     bool
		stCondDepth  int
	}
	type treeFrame struct {
		depth     int
		node      *SlideTimeNode
		condMode  int
		condDepth int
		curCond   SlideTimeCond
		hasCond   bool
	}
	var parStack []parFrame
	var stack []mediaFrame
	var aStack []animFrame
	var interStack []interSeqFrame
	var treeStack []treeFrame
	exclDepth := 0
	nodeCount := 0
	inBldGraphic := false
	bldGraphicIdx := -1
	buildBySpid := make(map[uint32]SlideBuildEntry)
	mapPresetClass := func(pc string) string {
		switch strings.ToLower(pc) {
		case "entr", "entrance":
			return "entrance"
		case "emph", "emphasis":
			return "emphasis"
		case "exit":
			return "exit"
		case "path":
			return "path"
		default:
			return ""
		}
	}
	mapTrigger := func(nt string) string {
		switch nt {
		case "withEffect":
			return "withPrev"
		case "afterEffect":
			return "afterPrev"
		default:
			return "onClick"
		}
	}
	parseCondStart := func(sc *xmlScanner) SlideTimeCond {
		c := SlideTimeCond{Event: sc.attrValue("evt")}
		if dlRaw := sc.attrValue("delay"); strings.EqualFold(dlRaw, "indefinite") {
			c.DelayIndefinite = true
		} else if dl, ok := parseIntBytes([]byte(dlRaw)); ok && dl > 0 {
			c.DelayMs = int(dl)
		}
		return c
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if loc == "par" || loc == "seq" || loc == "excl" || loc == "audio" || loc == "video" {
				if pptxLimitsTimingDepthExceeded(lim, len(treeStack)) || pptxLimitsTimingNodesExceeded(lim, nodeCount) {
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
				nodeCount++
				tn := &SlideTimeNode{Kind: loc}
				if len(treeStack) > 0 {
					parent := treeStack[len(treeStack)-1].node
					parent.Children = append(parent.Children, tn)
				} else if rootNode == nil {
					rootNode = tn
				}
				if sc.kind == xmlStart {
					treeStack = append(treeStack, treeFrame{depth: depth, node: tn})
				}
				if loc == "excl" && sc.kind == xmlStart {
					exclDepth++
				}
			} else if len(treeStack) > 0 {
				tf := &treeStack[len(treeStack)-1]
				switch loc {
				case "cTn":
					if depth == tf.depth+1 || (tf.node.ID == 0 && (tf.node.Kind == "audio" || tf.node.Kind == "video")) {
						if id, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok {
							tf.node.ID = int(id)
						}
						if nt := sc.attrValue("nodeType"); nt != "" {
							tf.node.NodeType = nt
						}
						if pc := mapPresetClass(sc.attrValue("presetClass")); pc != "" {
							tf.node.PresetClass = pc
						}
						if pid, ok := parseIntBytes(attrOrEmpty(sc, "presetID")); ok {
							tf.node.PresetID = int(pid)
						}
						if psub, ok := parseIntBytes(attrOrEmpty(sc, "presetSubtype")); ok {
							tf.node.PresetSubtype = int(psub)
						}
						if durRaw := sc.attrValue("dur"); strings.EqualFold(durRaw, "indefinite") {
							tf.node.DurationIndefinite = true
						} else if dur, ok := parseIntBytes([]byte(durRaw)); ok && dur > 0 {
							tf.node.DurationMs = int(dur)
						}
						if fl := sc.attrValue("fill"); fl != "" {
							tf.node.Fill = fl
						}
						if rs := sc.attrValue("restart"); rs != "" {
							tf.node.Restart = rs
						}
						if rc := sc.attrValue("repeatCount"); rc != "" {
							tf.node.RepeatCount = rc
						}
						if acc, ok := parseFloatBytes(attrOrEmpty(sc, "accel")); ok && acc > 0 {
							tf.node.Accel = acc / 100000.0
						}
						if dec, ok := parseFloatBytes(attrOrEmpty(sc, "decel")); ok && dec > 0 {
							tf.node.Decel = dec / 100000.0
						}
						if parseXMLBoolAttr(sc.attrValue("autoRev")) {
							tf.node.AutoReverse = true
						}
					}
				case "stCondLst":
					if sc.kind == xmlStart && tf.condMode == 0 && depth <= tf.depth+3 {
						tf.condMode = 1
						tf.condDepth = depth
					}
				case "endCondLst":
					if sc.kind == xmlStart && tf.condMode == 0 && depth <= tf.depth+3 {
						tf.condMode = 2
						tf.condDepth = depth
					}
				case "cond":
					if tf.condMode != 0 {
						c := parseCondStart(sc)
						if sc.kind == xmlStart {
							tf.curCond = c
							tf.hasCond = true
						} else if tf.condMode == 1 {
							tf.node.StartConds = append(tf.node.StartConds, c)
						} else if tf.condMode == 2 {
							tf.node.EndConds = append(tf.node.EndConds, c)
						}
					}
				case "spTgt":
					if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 {
						if tf.hasCond {
							tf.curCond.TargetShapeID = spid
						} else if tf.node.TargetShapeID == 0 {
							tf.node.TargetShapeID = spid
						}
					}
				case "tn":
					if tf.hasCond {
						if id, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
							tf.curCond.TargetTimeNodeID = int(id)
						}
					}
				case "sldTgt":
					if tf.hasCond {
						tf.curCond.TargetSlide = true
					}
				case "bmkTgt":
					if tf.hasCond {
						if nm := sc.attrValue("name"); nm != "" {
							tf.curCond.MediaBookmark = nm
						}
					}
				}
			}
			if loc == "par" && sc.kind == xmlStart {
				parStack = append(parStack, parFrame{depth: depth, tagStart: sc.tagStart, animIdx: -1})
			}
			if loc == "audio" || loc == "video" {
				if sc.kind == xmlStart {
					mf := mediaFrame{depth: depth}
					if loc == "video" && parseXMLBoolAttr(sc.attrValue("fullScrn")) {
						mf.fullScreen = true
					}
					stack = append(stack, mf)
				}
			} else if len(stack) > 0 {
				top := &stack[len(stack)-1]
				switch loc {
				case "cMediaNode":
					if v, ok := parseFloatBytes(attrOrEmpty(sc, "vol")); ok {
						top.hasVolume = true
						top.volume = clamp01(v / 100000.0)
					}
					if sws, ok := sc.attrString("showWhenStopped"); ok && !parseXMLBoolAttr(sws) {
						top.hideDuringShow = true
					}
					if ns, ok := parseIntBytes(attrOrEmpty(sc, "numSld")); ok && ns > 1 {
						top.playAcrossSlides = true
					}
				case "stCondLst":
					if sc.kind == xmlStart && top.stCondDepth == 0 {
						top.stCondDepth = depth
					}
				case "endCondLst":
					if sc.kind == xmlStart && top.endCondDepth == 0 {
						top.endCondDepth = depth
					}
				case "cTn":
					if rc := sc.attrValue("repeatCount"); strings.EqualFold(rc, "indefinite") {
						top.loop = true
					}
					if nt := sc.attrValue("nodeType"); nt == "withEffect" || nt == "afterEffect" {
						top.autoPlay = true
					}
				case "cond":
					if top.stCondDepth > 0 && sc.attrValue("evt") == "" && sc.attrValue("delay") == "0" {
						top.autoPlay = true
					} else if top.endCondDepth > 0 {
						ec := parseCondStart(sc)
						if sc.kind == xmlStart {
							top.curEndCond = ec
							top.hasEndCond = true
						} else {
							top.endConds = append(top.endConds, ec)
						}
					}
				case "tn":
					if top.endCondDepth > 0 && top.hasEndCond {
						if id, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
							top.curEndCond.TargetTimeNodeID = int(id)
						}
					}
				case "sldTgt":
					if top.endCondDepth > 0 && top.hasEndCond {
						top.curEndCond.TargetSlide = true
					}
				case "bmkTgt":
					if top.endCondDepth > 0 && top.hasEndCond {
						if nm := sc.attrValue("name"); nm != "" {
							top.curEndCond.MediaBookmark = nm
						}
					}
				case "spTgt":
					if top.endCondDepth > 0 && top.hasEndCond {
						if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 {
							top.curEndCond.TargetShapeID = spid
						}
					} else if spid := sc.attrValue("spid"); spid != "" {
						top.spid = spid
					}
				case "sndTgt":
					if len(aStack) > 0 {
						at := &aStack[len(aStack)-1]
						if n := sc.attrValue("name"); n != "" && at.anim.SoundName == "" {
							at.anim.SoundName = n
						}
						rid := sc.attrValue("embed")
						if rid == "" {
							rid = pptxAttrRID(sc)
						}
						if rid != "" && at.anim.soundRID == "" {
							at.anim.soundRID = rid
						}
					}
				}
			} else {
				if loc == "seq" && sc.kind == xmlStart {
					interStack = append(interStack, interSeqFrame{depth: depth})
				} else if loc == "bldP" {
					if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 {
						be := SlideBuildEntry{
							Kind:    "bldP",
							ShapeID: spid,
							Build:   sc.attrValue("build"),
						}
						if gid, ok := parseIntBytes(attrOrEmpty(sc, "grpId")); ok && gid >= 0 {
							be.GroupID = uint32(gid)
						}
						if lvl, ok := parseIntBytes(attrOrEmpty(sc, "bldLvl")); ok && lvl > 0 {
							be.BuildLevel = int(lvl)
						}
						if ab, ok := sc.attrString("animBg"); ok {
							v := parseXMLBoolAttr(ab)
							be.AnimateBackground = &v
						}
						if rv, ok := sc.attrString("rev"); ok {
							be.Reverse = parseXMLBoolAttr(rv)
						}
						if aa, ok := parseIntBytes(attrOrEmpty(sc, "advAuto")); ok && aa >= 0 {
							be.AutoAdvanceMs = int(aa)
							be.HasAutoAdvance = true
						}
						buildList = append(buildList, be)
						buildBySpid[spid] = be
					}
				} else if loc == "bldDgm" {
					if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 {
						be := SlideBuildEntry{
							Kind:    "bldDgm",
							ShapeID: spid,
							Build:   sc.attrValue("bld"),
						}
						if gid, ok := parseIntBytes(attrOrEmpty(sc, "grpId")); ok && gid >= 0 {
							be.GroupID = uint32(gid)
						}
						buildList = append(buildList, be)
						buildBySpid[spid] = be
					}
				} else if loc == "bldOleChart" {
					if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 {
						be := SlideBuildEntry{
							Kind:    "bldOleChart",
							ShapeID: spid,
							Build:   sc.attrValue("bld"),
						}
						if gid, ok := parseIntBytes(attrOrEmpty(sc, "grpId")); ok && gid >= 0 {
							be.GroupID = uint32(gid)
						}
						if ab, ok := sc.attrString("animBg"); ok {
							v := parseXMLBoolAttr(ab)
							be.AnimateBackground = &v
						}
						buildList = append(buildList, be)
						buildBySpid[spid] = be
					}
				} else if loc == "bldGraphic" {
					if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 {
						be := SlideBuildEntry{
							Kind:    "bldGraphic",
							ShapeID: spid,
						}
						if gid, ok := parseIntBytes(attrOrEmpty(sc, "grpId")); ok && gid >= 0 {
							be.GroupID = uint32(gid)
						}
						bldGraphicIdx = len(buildList)
						buildList = append(buildList, be)
						if sc.kind == xmlStart {
							inBldGraphic = true
						}
					}
				} else if inBldGraphic && bldGraphicIdx >= 0 && bldGraphicIdx < len(buildList) {
					if loc == "bldAsOne" {
						buildList[bldGraphicIdx].Build = "asOne"
					} else if loc == "bldSub" {
						buildList[bldGraphicIdx].Build = "sub"
					} else if loc == "bldChart" || loc == "bldDgm" {
						if sb := sc.attrValue("bld"); sb != "" {
							buildList[bldGraphicIdx].SubBuild = sb
						}
					}
				} else if loc == "cTn" {
					if len(interStack) > 0 && sc.attrValue("nodeType") == "interactiveSeq" {
						interStack[len(interStack)-1].inStCond = true
						interStack[len(interStack)-1].stCondDepth = depth
					}
					if cls := mapPresetClass(sc.attrValue("presetClass")); cls != "" && sc.kind == xmlStart {
						if pptxLimitsTimingDepthExceeded(lim, len(aStack)) || pptxLimitsTimingNodesExceeded(lim, len(anims)) {
							sc.skipElement()
							continue
						}
						pid, _ := parseIntBytes(attrOrEmpty(sc, "presetID"))
						psub, _ := parseIntBytes(attrOrEmpty(sc, "presetSubtype"))
						dur, _ := parseIntBytes(attrOrEmpty(sc, "dur"))
						var trigID uint32
						var trigEvt, trigBmk string
						if len(interStack) > 0 {
							it := interStack[len(interStack)-1]
							trigID = it.triggerID
							trigEvt = it.triggerEvent
							trigBmk = it.triggerBmk
						}
						pDepth, pStart := -1, -1
						if len(parStack) > 0 && parStack[len(parStack)-1].depth == depth-1 {
							pDepth = parStack[len(parStack)-1].depth
							pStart = parStack[len(parStack)-1].tagStart
						}
						af := animFrame{
							depth:    depth,
							parDepth: pDepth,
							parStart: pStart,
							anim: SlideAnimation{
								EffectClass:     cls,
								PresetID:        int(pid),
								PresetSubtype:   int(psub),
								Trigger:         mapTrigger(sc.attrValue("nodeType")),
								TriggerEvent:    trigEvt,
								TriggerShapeID:  trigID,
								TriggerBookmark: trigBmk,
								Exclusive:       exclDepth > 0,
								DurationMs:      int(dur),
								RepeatCount:     sc.attrValue("repeatCount"),
								AutoReverse:     parseXMLBoolAttr(sc.attrValue("autoRev")),
							},
						}
						if acc, ok := parseFloatBytes(attrOrEmpty(sc, "accel")); ok && acc > 0 {
							af.anim.Accel = acc / 100000.0
						}
						if dec, ok := parseFloatBytes(attrOrEmpty(sc, "decel")); ok && dec > 0 {
							af.anim.Decel = dec / 100000.0
						}
						aStack = append(aStack, af)
					} else if len(aStack) > 0 {
						top := &aStack[len(aStack)-1]
						if top.anim.DurationMs == 0 {
							if dur, ok := parseIntBytes(attrOrEmpty(sc, "dur")); ok && dur > 1 {
								top.anim.DurationMs = int(dur)
							}
						}
						if top.anim.Accel == 0 {
							if acc, ok := parseFloatBytes(attrOrEmpty(sc, "accel")); ok && acc > 0 {
								top.anim.Accel = acc / 100000.0
							}
						}
						if top.anim.Decel == 0 {
							if dec, ok := parseFloatBytes(attrOrEmpty(sc, "decel")); ok && dec > 0 {
								top.anim.Decel = dec / 100000.0
							}
						}
						if !top.anim.AutoReverse && parseXMLBoolAttr(sc.attrValue("autoRev")) {
							top.anim.AutoReverse = true
						}
					}
				} else if len(aStack) == 0 && len(interStack) > 0 && interStack[len(interStack)-1].inStCond {
					switch loc {
					case "cond":
						if evt := sc.attrValue("evt"); evt != "" && interStack[len(interStack)-1].triggerEvent == "" {
							interStack[len(interStack)-1].triggerEvent = evt
						}
					case "spTgt":
						if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 && interStack[len(interStack)-1].triggerID == 0 {
							interStack[len(interStack)-1].triggerID = spid
						}
					case "bmkTgt":
						if nm := sc.attrValue("name"); nm != "" && interStack[len(interStack)-1].triggerBmk == "" {
							interStack[len(interStack)-1].triggerBmk = nm
						}
					}
				} else if len(aStack) > 0 {
					top := &aStack[len(aStack)-1]
					switch loc {
					case "stCondLst":
						if sc.kind == xmlStart && !top.inChild && !top.inStCond {
							top.inStCond = true
							top.stCondDepth = depth
						}
					case "endCondLst":
						if sc.kind == xmlStart && !top.inChild && !top.inEndCond {
							top.inEndCond = true
							top.endCondDepth = depth
						}
					case "childTnLst":
						if sc.kind == xmlStart {
							top.inChild = true
						}
					case "cond":
						if top.inStCond {
							if evt := sc.attrValue("evt"); evt != "" && top.anim.TriggerEvent == "" {
								top.anim.TriggerEvent = evt
							}
							if top.anim.DelayMs == 0 {
								if dl, ok := parseIntBytes(attrOrEmpty(sc, "delay")); ok && dl > 0 {
									top.anim.DelayMs = int(dl)
								}
							}
						} else if top.inEndCond {
							ec := parseCondStart(sc)
							if sc.kind == xmlStart {
								top.curEndCond = ec
								top.hasEndCond = true
							} else {
								top.anim.EndConds = append(top.anim.EndConds, ec)
							}
						}
					case "bmkTgt":
						if nm := sc.attrValue("name"); nm != "" {
							if top.inEndCond && top.hasEndCond {
								top.curEndCond.MediaBookmark = nm
							} else if top.inStCond && top.anim.TriggerBookmark == "" {
								top.anim.TriggerBookmark = nm
							}
						}
					case "tn":
						if top.inEndCond && top.hasEndCond {
							if id, ok := parseIntBytes(attrOrEmpty(sc, "val")); ok {
								top.curEndCond.TargetTimeNodeID = int(id)
							}
						}
					case "sldTgt":
						if top.inEndCond && top.hasEndCond {
							top.curEndCond.TargetSlide = true
						}
					case "spTgt":
						if top.inEndCond && top.hasEndCond {
							if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 {
								top.curEndCond.TargetShapeID = spid
							}
						} else {
							if sc.kind == xmlStart {
								top.inSpTgt = true
							}
							if top.anim.TargetShapeID == 0 {
								if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 {
									top.anim.TargetShapeID = spid
								}
							}
						}
					case "bg":
						if top.inSpTgt {
							top.anim.SubTargetType = "bg"
						}
					case "oleChartEl":
						top.anim.SubTargetType = "oleChartEl"
						if tp := sc.attrValue("type"); tp != "" {
							top.anim.SubTargetBuild = tp
						}
						if lv, ok := parseIntBytes(attrOrEmpty(sc, "lvl")); ok {
							top.anim.SubTargetLevel = int(lv)
						}
					case "graphicEl":
						if sc.kind == xmlStart {
							top.inGraphicEl = true
						}
						if top.anim.SubTargetType == "" {
							top.anim.SubTargetType = "graphicEl"
						}
					case "dgm":
						top.anim.SubTargetType = "dgm"
						if id := sc.attrValue("id"); id != "" {
							top.anim.SubTargetID = id
						}
						if tp := sc.attrValue("type"); tp != "" {
							top.anim.SubTargetBuild = tp
						}
					case "chart":
						if top.inGraphicEl {
							top.anim.SubTargetType = "graphicEl"
						}
						if tp := sc.attrValue("bldStep"); tp != "" {
							top.anim.SubTargetBuild = tp
						}
						if lv, ok := parseIntBytes(attrOrEmpty(sc, "seriesIdx")); ok {
							v := int(lv)
							top.anim.SubTargetSeriesIndex = &v
							if top.anim.SubTargetCategoryIndex == nil {
								top.anim.SubTargetLevel = v
							}
						}
						if lv, ok := parseIntBytes(attrOrEmpty(sc, "categoryIdx")); ok {
							v := int(lv)
							top.anim.SubTargetCategoryIndex = &v
							top.anim.SubTargetLevel = v
						}
					case "pRg":
						if st, ok := parseIntBytes(attrOrEmpty(sc, "st")); ok && st >= 0 && st <= math.MaxUint32 {
							top.anim.ParagraphStart = uint32(st)
							top.anim.HasParagraphRange = true
						}
						if ed, ok := parseIntBytes(attrOrEmpty(sc, "end")); ok && ed >= 0 && ed <= math.MaxUint32 {
							top.anim.ParagraphEnd = uint32(ed)
							top.anim.HasParagraphRange = true
						}
					case "iterate":
						itType := strings.ToLower(sc.attrValue("type"))
						if itType == "wd" {
							top.anim.BuildLevel = "byWord"
						} else if itType == "lt" {
							top.anim.BuildLevel = "byLetter"
						}
					case "tmPct":
						if v, ok := parseFloatBytes(attrOrEmpty(sc, "val")); ok && v > 0 {
							top.anim.IterateDelayPct = v / 1000.0
						}
					case "anim":
						if sc.kind == xmlStart {
							top.inAnim = true
							top.inTavLst = false
							top.inTav = false
							top.inClrVal = false
							top.curTrack = SlideAnimTrack{
								CalcMode:  sc.attrValue("calcmode"),
								ValueType: sc.attrValue("valueType"),
							}
						}
					case "tavLst":
						if top.inAnim && sc.kind == xmlStart {
							top.inTavLst = true
						}
					case "tav":
						if top.inTavLst {
							top.curTav = SlideAnimKeyframe{
								Time:    sc.attrValue("tm"),
								Formula: sc.attrValue("fmla"),
							}
							if sc.kind == xmlStart {
								top.inTav = true
								top.inClrVal = false
							} else {
								top.curTrack.Keyframes = append(top.curTrack.Keyframes, top.curTav)
							}
						}
					case "strVal":
						val := sc.attrValue("val")
						if top.inTav {
							top.curTav.Value = val
							top.curTav.ValueType = "str"
						} else if top.inSet && top.setTo && top.setAttr == "style.visibility" && strings.EqualFold(val, "hidden") && top.anim.EffectClass != "exit" {
							top.anim.AfterEffect = "hide"
						}
					case "fltVal":
						if top.inTav {
							top.curTav.Value = sc.attrValue("val")
							top.curTav.ValueType = "flt"
						}
					case "intVal":
						if top.inTav {
							top.curTav.Value = sc.attrValue("val")
							top.curTav.ValueType = "int"
						}
					case "boolVal":
						if top.inTav {
							top.curTav.Value = sc.attrValue("val")
							top.curTav.ValueType = "bool"
						}
					case "clrVal":
						if top.inTav {
							top.curTav.ValueType = "clr"
							if sc.kind == xmlStart {
								top.inClrVal = true
							}
						}
					case "animEffect":
						if tr := sc.attrValue("transition"); tr != "" && top.anim.Transition == "" {
							top.anim.Transition = tr
						}
						if fl := sc.attrValue("filter"); fl != "" && top.anim.Filter == "" {
							top.anim.Filter = fl
						}
					case "cmd":
						if tp := sc.attrValue("type"); tp != "" && top.anim.CmdType == "" {
							top.anim.CmdType = tp
						}
						if cm := sc.attrValue("cmd"); cm != "" && top.anim.Command == "" {
							top.anim.Command = cm
						}
					case "animMotion":
						if p := sc.attrValue("path"); p != "" {
							top.anim.PathData = p
						}
						if orig := sc.attrValue("origin"); orig != "" {
							top.anim.MotionOrigin = orig
						}
						if pem := sc.attrValue("pathEditMode"); pem != "" {
							top.anim.MotionPathEditMode = pem
						}
						if rang, ok := parseFloatBytes(attrOrEmpty(sc, "rAng")); ok && rang != 0 {
							top.anim.MotionRelAngle = rang / 60000.0
						}
					case "animScale":
						if sc.kind == xmlStart {
							top.inAnimScale = true
						}
					case "animClr":
						if sc.kind == xmlStart {
							top.inAnimClr = true
						}
						if spc := sc.attrValue("clrSpc"); spc != "" && top.anim.ColorSpace == "" {
							top.anim.ColorSpace = spc
						}
						if dir := sc.attrValue("dir"); dir != "" && top.anim.ColorDirection == "" {
							top.anim.ColorDirection = dir
						}
					case "set":
						if sc.kind == xmlStart {
							top.inSet = true
							top.setAttr = ""
							top.setTo = false
						}
					case "attrName":
						if sc.kind == xmlStart {
							txt := strings.TrimSpace(sc.readElementText())
							if top.inSet {
								top.setAttr = txt
							} else if top.inAnim {
								if txt != "" && top.curTrack.AttrName == "" {
									top.curTrack.AttrName = txt
								}
							} else if txt != "" && top.anim.AttrName == "" {
								top.anim.AttrName = txt
							}
							continue
						}
					case "by":
						if top.inAnimScale {
							if bx, ok := parseFloatBytes(attrOrEmpty(sc, "x")); ok && bx != 0 {
								top.anim.ByX = bx / 100000.0
							}
							if by, ok := parseFloatBytes(attrOrEmpty(sc, "y")); ok && by != 0 {
								top.anim.ByY = by / 100000.0
							}
						} else if sc.kind == xmlStart && top.inAnimClr {
							top.clrSlot = "by"
						}
					case "rgb":
						if top.inAnimClr && top.clrSlot == "by" {
							r, _ := parseFloatBytes(attrOrEmpty(sc, "r"))
							g, _ := parseFloatBytes(attrOrEmpty(sc, "g"))
							b, _ := parseFloatBytes(attrOrEmpty(sc, "b"))
							bc := [3]float64{r / 100000.0, g / 100000.0, b / 100000.0}
							top.anim.ByColor = &bc
						}
					case "hsl":
						if top.inAnimClr && top.clrSlot == "by" {
							h, _ := parseFloatBytes(attrOrEmpty(sc, "h"))
							s, _ := parseFloatBytes(attrOrEmpty(sc, "s"))
							l, _ := parseFloatBytes(attrOrEmpty(sc, "l"))
							bc := [3]float64{h / 60000.0, s / 100000.0, l / 100000.0}
							top.anim.ByColor = &bc
						}
					case "animRot":
						if by, ok := parseFloatBytes(attrOrEmpty(sc, "by")); ok && by != 0 {
							top.anim.Angle = by / 60000.0
						}
					case "from":
						if sc.kind == xmlStart && top.inAnimClr {
							top.clrSlot = "from"
						}
					case "to":
						if sc.kind == xmlStart {
							if top.inAnimClr {
								top.clrSlot = "to"
							} else if top.inSet {
								top.setTo = true
							}
						}
					case "srgbClr", "schemeClr", "prstClr", "sysClr":
						if top.inClrVal || top.inAnimClr || (top.inSet && top.setTo) {
							spec := scanDMLColorElement(sc)
							isScheme := spec.Kind == dmlColorScheme && spec.Scheme != ""
							var resolved gfxgo.Color
							hasResolved := false
							if !isScheme {
								resolved, hasResolved = builtinDefaultTheme.resolveColor(spec, pptxDefaultClrMap, nil)
							}
							if top.inClrVal {
								top.curTav.ValueType = "clr"
								if isScheme {
									top.curTav.SchemeColor = spec.Scheme
								} else if hasResolved {
									top.curTav.Value = formatHexRGB(resolved)
								}
							} else if top.inAnimClr {
								switch top.clrSlot {
								case "from":
									if isScheme {
										top.anim.FromSchemeColor = spec.Scheme
										top.anim.fromColorSpec = spec
									} else if hasResolved && top.anim.FromColor == nil {
										cc := resolved
										top.anim.FromColor = &cc
									}
								case "to":
									if isScheme {
										top.anim.TargetSchemeColor = spec.Scheme
										top.anim.targetColorSpec = spec
									} else if hasResolved && top.anim.TargetColor == nil {
										cc := resolved
										top.anim.TargetColor = &cc
									}
								}
							} else if top.inSet && top.setTo && (top.setAttr == "fillcolor" || top.setAttr == "style.color" || top.setAttr == "") {
								top.anim.AfterEffect = "dim"
								if isScheme {
									top.anim.DimSchemeColor = spec.Scheme
									top.anim.dimColorSpec = spec
								} else if hasResolved {
									cc := resolved
									top.anim.DimColor = &cc
								}
							}
							continue
						}
					case "snd", "sndTgt":
						if n := sc.attrValue("name"); n != "" && top.anim.SoundName == "" {
							top.anim.SoundName = n
						}
						rid := sc.attrValue("embed")
						if rid == "" {
							rid = pptxAttrRID(sc)
						}
						if rid != "" && top.anim.soundRID == "" {
							top.anim.soundRID = rid
						}
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if sc.isLocal("bldGraphic") {
				inBldGraphic = false
				bldGraphicIdx = -1
			}
			if len(treeStack) > 0 {
				tf := &treeStack[len(treeStack)-1]
				if tf.hasCond && sc.isLocal("cond") {
					if tf.condMode == 1 {
						tf.node.StartConds = append(tf.node.StartConds, tf.curCond)
					} else if tf.condMode == 2 {
						tf.node.EndConds = append(tf.node.EndConds, tf.curCond)
					}
					tf.hasCond = false
				}
				if tf.condMode != 0 && depth == tf.condDepth {
					tf.condMode = 0
					tf.condDepth = 0
					tf.hasCond = false
				}
				if tf.depth == depth {
					if tf.node.Kind == "excl" && exclDepth > 0 {
						exclDepth--
					}
					treeStack = treeStack[:len(treeStack)-1]
				}
			}
			if len(stack) > 0 {
				top := &stack[len(stack)-1]
				if top.hasEndCond && sc.isLocal("cond") {
					top.endConds = append(top.endConds, top.curEndCond)
					top.hasEndCond = false
				}
				if top.endCondDepth > 0 && depth == top.endCondDepth {
					top.endCondDepth = 0
					top.hasEndCond = false
				}
				if top.stCondDepth > 0 && depth == top.stCondDepth {
					top.stCondDepth = 0
				}
				if top.depth == depth {
					f := *top
					stack = stack[:len(stack)-1]
					if f.spid != "" {
						cur := out[f.spid]
						cur.autoPlay = cur.autoPlay || f.autoPlay
						cur.loop = cur.loop || f.loop
						if f.hasVolume {
							cur.hasVolume = true
							cur.volume = f.volume
						}
						cur.playAcrossSlides = cur.playAcrossSlides || f.playAcrossSlides
						cur.hideDuringShow = cur.hideDuringShow || f.hideDuringShow
						cur.fullScreen = cur.fullScreen || f.fullScreen
						if len(f.endConds) > 0 {
							cur.endConds = append(cur.endConds, f.endConds...)
						}
						out[f.spid] = cur
					}
				}
			}
			if len(aStack) > 0 {
				top := &aStack[len(aStack)-1]
				switch string(sc.local) {
				case "animScale":
					top.inAnimScale = false
				case "animClr":
					top.inAnimClr = false
					top.clrSlot = ""
				case "from", "to", "by":
					top.clrSlot = ""
					if sc.isLocal("to") {
						top.setTo = false
					}
				case "set":
					top.inSet = false
					top.setTo = false
					top.setAttr = ""
				case "clrVal":
					top.inClrVal = false
				case "tav":
					if top.inTav {
						top.curTrack.Keyframes = append(top.curTrack.Keyframes, top.curTav)
						top.inTav = false
						top.inClrVal = false
					}
				case "tavLst":
					top.inTavLst = false
				case "anim":
					if top.inAnim {
						tr := top.curTrack
						if tr.AttrName != "" || len(tr.Keyframes) > 0 || tr.CalcMode != "" || tr.ValueType != "" {
							top.anim.Tracks = append(top.anim.Tracks, tr)
							if len(top.anim.Tracks) == 1 {
								if top.anim.AttrName == "" {
									top.anim.AttrName = tr.AttrName
								}
								if top.anim.CalcMode == "" {
									top.anim.CalcMode = tr.CalcMode
								}
								if top.anim.ValueType == "" {
									top.anim.ValueType = tr.ValueType
								}
								if len(tr.Keyframes) > 0 {
									top.anim.Keyframes = append([]SlideAnimKeyframe(nil), tr.Keyframes...)
								}
							}
						}
						top.curTrack = SlideAnimTrack{}
						top.inAnim = false
						top.inTavLst = false
						top.inTav = false
						top.inClrVal = false
					}
				case "spTgt":
					top.inSpTgt = false
				case "graphicEl":
					top.inGraphicEl = false
				case "cond":
					if top.inEndCond && top.hasEndCond {
						top.anim.EndConds = append(top.anim.EndConds, top.curEndCond)
						top.hasEndCond = false
					}
				}
				if top.inStCond && depth == top.stCondDepth {
					top.inStCond = false
				}
				if top.inEndCond && depth == top.endCondDepth {
					top.inEndCond = false
					top.hasEndCond = false
				}
				if top.depth == depth {
					af := *top
					aStack = aStack[:len(aStack)-1]
					if af.anim.TargetShapeID > 0 {
						animIdx := len(anims)
						anims = append(anims, af.anim)
						if af.parDepth >= 0 && af.parStart >= startPos && len(parStack) > 0 {
							pf := &parStack[len(parStack)-1]
							if pf.depth == af.parDepth && pf.tagStart == af.parStart && pf.animIdx < 0 {
								pf.animIdx = animIdx
							}
						}
					}
				}
			}
			if len(parStack) > 0 && parStack[len(parStack)-1].depth == depth {
				pf := parStack[len(parStack)-1]
				parStack = parStack[:len(parStack)-1]
				if pf.animIdx >= 0 && pf.animIdx < len(anims) && pf.tagStart >= startPos && sc.pos > pf.tagStart && sc.pos <= len(sc.data) {
					if len(anims[pf.animIdx].rawParXML) == 0 {
						anims[pf.animIdx].rawParXML = bytes.Clone(sc.data[pf.tagStart:sc.pos])
					}
				}
			}
			if len(interStack) > 0 {
				itop := &interStack[len(interStack)-1]
				if itop.inStCond && depth == itop.stCondDepth {
					itop.inStCond = false
				}
				if itop.depth == depth {
					interStack = interStack[:len(interStack)-1]
				}
			}
		}
	}
	for i := range anims {
		if be, ok := buildBySpid[anims[i].TargetShapeID]; ok {
			if anims[i].BuildLevel == "" && be.Build != "" {
				anims[i].BuildLevel = be.Build
			}
			if anims[i].BuildGroupID == 0 {
				anims[i].BuildGroupID = be.GroupID
			}
			if anims[i].BuildParagraphLevel == 0 {
				anims[i].BuildParagraphLevel = be.BuildLevel
			}
			if anims[i].AnimateBackground == nil && be.AnimateBackground != nil {
				v := *be.AnimateBackground
				anims[i].AnimateBackground = &v
			}
			if !anims[i].ReverseOrder && be.Reverse {
				anims[i].ReverseOrder = true
			}
			if !anims[i].HasAutoAdvance && be.HasAutoAdvance {
				anims[i].AutoAdvanceMs = be.AutoAdvanceMs
				anims[i].HasAutoAdvance = true
			}
		}
		anims[i].origDirKey = pptxAnimDirectionKey(anims[i])
		anims[i].origTopTrackSig = pptxAnimTrackSignature(SlideAnimTrack{
			AttrName:  anims[i].AttrName,
			CalcMode:  anims[i].CalcMode,
			ValueType: anims[i].ValueType,
			Keyframes: anims[i].Keyframes,
		})
		anims[i].origTracksSig = pptxAnimTracksSignature(anims[i].Tracks)
		anims[i].origSnap = pptxSingleAnimationSignature(anims[i])
	}
	var rawXML []byte
	if startPos >= 0 && sc.pos > startPos && sc.pos <= len(sc.data) {
		rawXML = bytes.Clone(sc.data[startPos:sc.pos])
	}
	return out, anims, rootNode, buildList, rawXML
}

// pptxAnimDirectionKey 计算动画方向与子类型语义键用于判定预设方向是否被显式修改
// 入参: a 单条结构化动画对象
// 返回: string 方向与子类型组合键
func pptxAnimDirectionKey(a SlideAnimation) string {
	return strings.ToLower(strings.TrimSpace(a.Direction)) + "|" + strconv.Itoa(a.PresetSubtype)
}

// pptxAnimTrackSignature 计算单条属性动画轨道的语义签名
// 入参: tr 单条属性动画轨道
// 返回: string 轨道语义签名
func pptxAnimTrackSignature(tr SlideAnimTrack) string {
	var sb strings.Builder
	sb.WriteString(tr.AttrName)
	sb.WriteByte('|')
	sb.WriteString(tr.CalcMode)
	sb.WriteByte('|')
	sb.WriteString(tr.ValueType)
	sb.WriteByte('|')
	for _, kf := range tr.Keyframes {
		sb.WriteString(kf.Time)
		sb.WriteByte(':')
		sb.WriteString(kf.Formula)
		sb.WriteByte(':')
		sb.WriteString(kf.Value)
		sb.WriteByte(':')
		sb.WriteString(kf.ValueType)
		sb.WriteByte(':')
		sb.WriteString(kf.SchemeColor)
		sb.WriteByte(',')
	}
	return sb.String()
}

// pptxAnimTracksSignature 计算多条属性动画轨道切片的语义签名
// 入参: tracks 属性动画轨道列表
// 返回: string 多轨语义签名
func pptxAnimTracksSignature(tracks []SlideAnimTrack) string {
	if len(tracks) == 0 {
		return ""
	}
	var sb strings.Builder
	for i, tr := range tracks {
		if i > 0 {
			sb.WriteByte(';')
		}
		sb.WriteString(pptxAnimTrackSignature(tr))
	}
	return sb.String()
}

// pptxSingleAnimationSignature 计算单条结构化动画语义签名用于读写无损判定
// 入参: a 单条结构化动画对象
// 返回: string 语义签名字符串
func pptxSingleAnimationSignature(a SlideAnimation) string {
	var sb strings.Builder
	writeClr := func(c *gfxgo.Color) {
		if c == nil {
			sb.WriteByte('-')
			return
		}
		sb.WriteString(formatHexRGB(*c))
	}
	sb.WriteString(strconv.FormatUint(uint64(a.TargetShapeID), 10))
	sb.WriteByte('|')
	sb.WriteString(a.EffectClass)
	sb.WriteByte('|')
	sb.WriteString(strconv.Itoa(a.PresetID))
	sb.WriteByte('|')
	sb.WriteString(strconv.Itoa(a.PresetSubtype))
	sb.WriteByte('|')
	sb.WriteString(a.Direction)
	sb.WriteByte('|')
	sb.WriteString(a.Trigger)
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatUint(uint64(a.TriggerShapeID), 10))
	sb.WriteByte('|')
	sb.WriteString(a.BuildLevel)
	sb.WriteByte('|')
	sb.WriteString(strconv.Itoa(a.DurationMs))
	sb.WriteByte('|')
	sb.WriteString(strconv.Itoa(a.DelayMs))
	sb.WriteByte('|')
	sb.WriteString(a.PathData)
	sb.WriteByte('|')
	sb.WriteString(a.MotionOrigin)
	sb.WriteByte('|')
	sb.WriteString(a.MotionPathEditMode)
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatFloat(a.MotionRelAngle, 'f', 3, 64))
	sb.WriteByte('|')
	sb.WriteString(a.RepeatCount)
	sb.WriteByte('|')
	sb.WriteString(a.SoundName)
	sb.WriteByte('|')
	if len(a.SoundData) > 0 {
		sum := sha256.Sum256(a.SoundData)
		sb.WriteString(fmt.Sprintf("%x", sum[:8]))
	}
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatFloat(a.Accel, 'f', 4, 64))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatFloat(a.Decel, 'f', 4, 64))
	sb.WriteByte('|')
	if a.AutoReverse {
		sb.WriteByte('1')
	} else {
		sb.WriteByte('0')
	}
	sb.WriteByte('|')
	sb.WriteString(a.AfterEffect)
	sb.WriteByte('|')
	writeClr(a.DimColor)
	sb.WriteByte('|')
	sb.WriteString(a.DimSchemeColor)
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatFloat(a.ByX, 'f', 4, 64))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatFloat(a.ByY, 'f', 4, 64))
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatFloat(a.Angle, 'f', 4, 64))
	sb.WriteByte('|')
	sb.WriteString(a.ColorSpace)
	sb.WriteByte('|')
	sb.WriteString(a.ColorDirection)
	sb.WriteByte('|')
	writeClr(a.FromColor)
	sb.WriteByte('|')
	sb.WriteString(a.FromSchemeColor)
	sb.WriteByte('|')
	if a.ByColor != nil {
		sb.WriteString(fmt.Sprintf("%.3f,%.3f,%.3f", a.ByColor[0], a.ByColor[1], a.ByColor[2]))
	}
	sb.WriteByte('|')
	writeClr(a.TargetColor)
	sb.WriteByte('|')
	sb.WriteString(a.TargetSchemeColor)
	sb.WriteByte('|')
	sb.WriteString(a.AttrName)
	sb.WriteByte('|')
	sb.WriteString(a.CalcMode)
	sb.WriteByte('|')
	sb.WriteString(a.ValueType)
	sb.WriteByte('|')
	for _, kf := range a.Keyframes {
		sb.WriteString(kf.Time)
		sb.WriteByte(':')
		sb.WriteString(kf.Formula)
		sb.WriteByte(':')
		sb.WriteString(kf.Value)
		sb.WriteByte(':')
		sb.WriteString(kf.ValueType)
		sb.WriteByte(':')
		sb.WriteString(kf.SchemeColor)
		sb.WriteByte(',')
	}
	sb.WriteByte('|')
	sb.WriteString(pptxAnimTracksSignature(a.Tracks))
	sb.WriteByte('|')
	sb.WriteString(a.Transition)
	sb.WriteByte('|')
	sb.WriteString(a.Filter)
	sb.WriteByte('|')
	sb.WriteString(a.CmdType)
	sb.WriteByte('|')
	sb.WriteString(a.Command)
	sb.WriteByte('|')
	sb.WriteString(a.SubTargetType)
	sb.WriteByte('|')
	sb.WriteString(a.SubTargetBuild)
	sb.WriteByte('|')
	sb.WriteString(strconv.Itoa(a.SubTargetLevel))
	sb.WriteByte('|')
	if a.SubTargetSeriesIndex != nil {
		sb.WriteString(strconv.Itoa(*a.SubTargetSeriesIndex))
	} else {
		sb.WriteByte('-')
	}
	sb.WriteByte('|')
	if a.SubTargetCategoryIndex != nil {
		sb.WriteString(strconv.Itoa(*a.SubTargetCategoryIndex))
	} else {
		sb.WriteByte('-')
	}
	sb.WriteByte('|')
	sb.WriteString(a.SubTargetID)
	sb.WriteByte('|')
	if a.HasParagraphRange {
		sb.WriteString(strconv.FormatUint(uint64(a.ParagraphStart), 10))
		sb.WriteByte(':')
		sb.WriteString(strconv.FormatUint(uint64(a.ParagraphEnd), 10))
	}
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatFloat(a.IterateDelayPct, 'f', 2, 64))
	sb.WriteByte('|')
	sb.WriteString(a.TriggerEvent)
	sb.WriteByte('|')
	sb.WriteString(a.TriggerBookmark)
	sb.WriteByte('|')
	sb.WriteString(strconv.FormatUint(uint64(a.BuildGroupID), 10))
	sb.WriteByte('|')
	sb.WriteString(strconv.Itoa(a.BuildParagraphLevel))
	sb.WriteByte('|')
	if a.AnimateBackground != nil {
		if *a.AnimateBackground {
			sb.WriteByte('1')
		} else {
			sb.WriteByte('0')
		}
	} else {
		sb.WriteByte('-')
	}
	sb.WriteByte('|')
	if a.ReverseOrder {
		sb.WriteByte('1')
	} else {
		sb.WriteByte('0')
	}
	sb.WriteByte('|')
	if a.HasAutoAdvance {
		sb.WriteString(strconv.Itoa(a.AutoAdvanceMs))
	} else {
		sb.WriteByte('-')
	}
	sb.WriteByte('|')
	if a.Exclusive {
		sb.WriteByte('1')
	} else {
		sb.WriteByte('0')
	}
	sb.WriteByte('|')
	for _, ec := range a.EndConds {
		sb.WriteString(ec.Event)
		sb.WriteByte(':')
		sb.WriteString(strconv.Itoa(ec.DelayMs))
		sb.WriteByte(':')
		if ec.DelayIndefinite {
			sb.WriteByte('i')
		}
		sb.WriteString(strconv.FormatUint(uint64(ec.TargetShapeID), 10))
		sb.WriteByte(':')
		sb.WriteString(strconv.Itoa(ec.TargetTimeNodeID))
		sb.WriteByte(':')
		sb.WriteString(ec.MediaBookmark)
		sb.WriteByte(',')
	}
	return sb.String()
}

// pptxAnimationsSignature 计算结构化动画切片签名以判断读写往返是否被用户修改
// 入参: anims 结构化对象动画列表
// 返回: string 语义签名字符串
func pptxAnimationsSignature(anims []SlideAnimation) string {
	if len(anims) == 0 {
		return ""
	}
	var sb strings.Builder
	for _, a := range anims {
		sb.WriteString(pptxSingleAnimationSignature(a))
		sb.WriteByte(';')
	}
	return sb.String()
}

// pptxTransitionSignature 计算SlideTransition语义字段快照字符串以判断读写往返是否被用户修改
// 入参: tr 幻灯片切换配置指针
// 返回: string 语义字段签名字符串
func pptxTransitionSignature(tr *SlideTransition) string {
	if tr == nil {
		return ""
	}
	ac := ""
	if tr.AdvanceClick != nil {
		if *tr.AdvanceClick {
			ac = "1"
		} else {
			ac = "0"
		}
	}
	lp := "0"
	if tr.LoopSound {
		lp = "1"
	}
	es := "0"
	if tr.EndSound {
		es = "1"
	}
	tb := ""
	if tr.ThroughBlack != nil {
		if *tr.ThroughBlack {
			tb = "1"
		} else {
			tb = "0"
		}
	}
	pc := ""
	if tr.PrismIsContent != nil {
		if *tr.PrismIsContent {
			pc = "1"
		} else {
			pc = "0"
		}
	}
	ha := "0"
	if tr.HasAdvanceAfter {
		ha = "1"
	}
	return tr.Type + "|" + tr.Preset + "|" + tr.Speed + "|" + strconv.Itoa(tr.DurationMs) + "|" + ac + "|" + strconv.Itoa(tr.AdvanceAfterMs) + "|" + ha + "|" + tr.Direction + "|" + tr.MorphOption + "|" + strconv.Itoa(tr.WheelSpokes) + "|" + tb + "|" + tr.SplitDir + "|" + tr.ZoomDir + "|" + tr.ShredPattern + "|" + pc + "|" + tr.SoundName + "|" + tr.SoundFormat + "|" + lp + "|" + es + "|" + strconv.Itoa(len(tr.SoundData))
}

// pptxScanTransitionElement 解析单个<p:transition>元素及其切换音效并填充SlideTransition结构体
// 入参: sc 指向transition标签的XML扫描器
// 返回: *SlideTransition 解析后的幻灯片切换配置
func pptxScanTransitionElement(sc *xmlScanner) *SlideTransition {
	tr := &SlideTransition{
		Speed: sc.attrValue("spd"),
	}
	if dur, ok := parseIntBytes(attrOrEmpty(sc, "dur")); ok && dur > 0 {
		tr.DurationMs = int(dur)
	}
	if v, ok := sc.attrString("advClick"); ok {
		b := parseXMLBoolAttr(v)
		tr.AdvanceClick = &b
	}
	if advTm, ok := parseIntBytes(attrOrEmpty(sc, "advTm")); ok && advTm >= 0 {
		tr.AdvanceAfterMs = int(advTm)
		tr.HasAdvanceAfter = true
	}
	if sc.kind != xmlStart {
		return tr
	}
	inSndAc := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if depth == 1 {
				if loc == "sndAc" {
					if sc.kind == xmlStart {
						inSndAc = true
					}
				} else if loc != "extLst" {
					tr.Type = loc
					dirAttr := sc.attrValue("dir")
					orientAttr := sc.attrValue("orient")
					if dirAttr != "" {
						tr.Direction = dirAttr
					} else if orientAttr != "" {
						tr.Direction = orientAttr
					}
					if loc == "split" {
						if orientAttr != "" {
							tr.Direction = orientAttr
						}
						if dirAttr != "" {
							tr.SplitDir = dirAttr
						}
					} else if loc == "zoom" && dirAttr != "" {
						tr.ZoomDir = dirAttr
					}
					if spk, ok := parseIntBytes(attrOrEmpty(sc, "spokes")); ok && spk > 0 {
						tr.WheelSpokes = int(spk)
					}
					if v, ok := sc.attrString("thruBlk"); ok {
						b := parseXMLBoolAttr(v)
						tr.ThroughBlack = &b
					}
					if pat := sc.attrValue("pattern"); pat != "" {
						tr.ShredPattern = pat
					}
					if v, ok := sc.attrString("isContent"); ok {
						b := parseXMLBoolAttr(v)
						tr.PrismIsContent = &b
					}
					if opt := sc.attrValue("option"); opt != "" {
						tr.MorphOption = opt
					}
					if loc == "prstTrans" {
						if prst := sc.attrValue("prst"); prst != "" {
							tr.Preset = prst
						}
					}
				}
			} else if inSndAc {
				if loc == "stSnd" {
					if v, ok := sc.attrString("loop"); ok {
						tr.LoopSound = parseXMLBoolAttr(v)
					}
				} else if loc == "endSnd" {
					tr.EndSound = true
				} else if loc == "snd" {
					if rid := pptxAttrLinkOrEmbed(sc); rid != "" {
						tr.soundRID = rid
					}
					if nm := sc.attrValue("name"); nm != "" {
						tr.SoundName = nm
					}
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
			if depth == 1 {
				inSndAc = false
			}
		}
	}
	return tr
}

// pptxScanTransition 扫描<p:transition>或包裹切换的<mc:AlternateContent>并保留原始XML
// 入参: sc 指向transition或AlternateContent标签的XML扫描器
// 返回: *SlideTransition 解析并附带原始XML的幻灯片切换配置
func pptxScanTransition(sc *xmlScanner) *SlideTransition {
	startPos := sc.tagStart
	var tr *SlideTransition
	if sc.isLocal("transition") {
		tr = pptxScanTransitionElement(sc)
	} else if sc.isLocal("AlternateContent") && sc.kind == xmlStart {
		depth := 1
		inChoice := false
		for depth > 0 && sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				loc := string(sc.local)
				if depth == 1 && loc == "Choice" {
					inChoice = true
				} else if depth == 1 && loc == "Fallback" {
					inChoice = false
				} else if loc == "transition" {
					cand := pptxScanTransitionElement(sc)
					if cand != nil && (tr == nil || (inChoice && cand.Type != "")) {
						tr = cand
					}
					continue
				}
				if sc.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				depth--
				if depth == 1 {
					inChoice = false
				}
			}
		}
	}
	if tr != nil && startPos >= 0 && sc.pos > startPos && sc.pos <= len(sc.data) {
		tr.RawXML = bytes.Clone(sc.data[startPos:sc.pos])
		tr.rawSnap = pptxTransitionSignature(tr)
	}
	return tr
}

// pptxExtractRelIDsFromXML 从原始XML片段中提取全部关系属性ID列表（支持任意命名空间前缀及单双引号属性并保持出现顺序去重）
// 入参: raw 原始XML字节片段
// 返回: []string 去重后的关系ID列表
func pptxExtractRelIDsFromXML(raw []byte) []string {
	if len(raw) == 0 {
		return nil
	}
	seen := make(map[string]bool)
	var out []string
	var nsStack []map[string]string
	lookupNS := func(pfx string) (string, bool) {
		for i := len(nsStack) - 1; i >= 0; i-- {
			if uri, ok := nsStack[i][pfx]; ok {
				return uri, true
			}
		}
		return "", false
	}
	isRelLocal := func(local string) bool {
		switch local {
		case "id", "embed", "link", "dm", "lo", "qs", "cs", "pict", "blip", "href":
			return true
		default:
			return false
		}
	}
	sc := newXMLScanner(raw)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			var scope map[string]string
			for _, a := range sc.attrs {
				name := string(a.name)
				if strings.HasPrefix(name, "xmlns:") {
					pfx := name[6:]
					if pfx != "" {
						if scope == nil {
							scope = make(map[string]string)
						}
						scope[pfx] = decodeXMLText(a.value)
					}
				}
			}
			nsStack = append(nsStack, scope)
			for _, a := range sc.attrs {
				name := string(a.name)
				ci := strings.IndexByte(name, ':')
				if ci <= 0 {
					continue
				}
				pfx := name[:ci]
				local := name[ci+1:]
				if pfx == "xmlns" || pfx == "xml" {
					continue
				}
				isRel := false
				if uri, bound := lookupNS(pfx); bound {
					isRel = uri == pptxNSR || uri == pptxNSRStrict
				} else if pfx == "r" || isRelLocal(local) {
					isRel = true
				}
				if !isRel {
					continue
				}
				val := decodeXMLText(a.value)
				if val != "" && !seen[val] {
					seen[val] = true
					out = append(out, val)
				}
			}
			if sc.kind == xmlSelfClose && len(nsStack) > 0 {
				nsStack = nsStack[:len(nsStack)-1]
			}
		case xmlEnd:
			if len(nsStack) > 0 {
				nsStack = nsStack[:len(nsStack)-1]
			}
		}
	}
	return out
}

// pptxTagLevelStylePartPath 为段落层级样式中的图片项目符号与图片填充绑定其所属源部件路径
// 入参: ls 段落层级样式指针, partPath 源部件路径
func pptxTagLevelStylePartPath(ls *pptxLevelStyle, partPath string) {
	if ls == nil || partPath == "" {
		return
	}
	if ls.bulletStyle.hasBlip && ls.bulletStyle.blipPartPath == "" {
		ls.bulletStyle.blipPartPath = partPath
	}
	if ls.defRun.hasFill && ls.defRun.fill.Kind == dmlFillBlip && ls.defRun.fillPartPath == "" {
		ls.defRun.fillPartPath = partPath
	}
}

// pptxTagListStylePartPath 为列表样式表中所有层级的图片项目符号绑定所属源部件路径
// 入参: ls 列表样式表指针, partPath 源部件路径
func pptxTagListStylePartPath(ls *pptxListStyle, partPath string) {
	if ls == nil || partPath == "" {
		return
	}
	if ls.def != nil {
		pptxTagLevelStylePartPath(ls.def, partPath)
	}
	for i := 0; i < 9; i++ {
		if ls.levels[i] != nil {
			pptxTagLevelStylePartPath(ls.levels[i], partPath)
		}
	}
}

// pptxTagElementsPartPath 递归为元素树内所有列表样式与段落属性绑定图片项目符号源部件路径
// 入参: elems 原始元素指针切片, partPath 源部件路径
func pptxTagElementsPartPath(elems []*pptxRawElement, partPath string) {
	for _, el := range elems {
		if el == nil {
			continue
		}
		pptxTagListStylePartPath(&el.lstStyle, partPath)
		for i := range el.paras {
			pptxTagLevelStylePartPath(&el.paras[i].props, partPath)
			for j := range el.paras[i].runs {
				if el.paras[i].runs[j].props.hasFill && el.paras[i].runs[j].props.fill.Kind == dmlFillBlip && el.paras[i].runs[j].props.fillPartPath == "" {
					el.paras[i].runs[j].props.fillPartPath = partPath
				}
			}
		}
		if len(el.children) > 0 {
			pptxTagElementsPartPath(el.children, partPath)
		}
	}
}

// pptxParseModifyVerifier 解析ppt/presentation.xml中的<p:modifyVerifier>修改保护哈希配置
// 入参: sc 指向modifyVerifier标签的XML扫描器
// 返回: *PresentationProtection 解析后的修改保护配置，无效返回nil
func pptxParseModifyVerifier(sc *xmlScanner) *PresentationProtection {
	alg := sc.attrValue("algorithmName")
	if alg == "" {
		switch sc.attrValue("cryptAlgorithmSid") {
		case "14":
			alg = "SHA-512"
		case "13":
			alg = "SHA-384"
		case "12":
			alg = "SHA-256"
		case "4":
			alg = "SHA-1"
		case "3":
			alg = "MD5"
		default:
			alg = "SHA-512"
		}
	}
	spin := offCryptoDefaultSpinCount
	if sv, ok := parseIntBytes(attrOrEmpty(sc, "spinCount")); ok && sv >= 0 {
		spin = int(sv)
	}
	saltB64 := sc.attrValue("saltData")
	if saltB64 == "" {
		saltB64 = sc.attrValue("saltValue")
	}
	hashB64 := sc.attrValue("hashData")
	if hashB64 == "" {
		hashB64 = sc.attrValue("hashValue")
	}
	salt, serr := base64.StdEncoding.DecodeString(strings.TrimSpace(saltB64))
	hashBytes, herr := base64.StdEncoding.DecodeString(strings.TrimSpace(hashB64))
	if sc.kind == xmlStart {
		sc.skipElement()
	}
	if serr != nil || herr != nil || len(hashBytes) == 0 {
		return nil
	}
	return &PresentationProtection{
		Hash: ProtectionHash{
			Algorithm: alg,
			Salt:      salt,
			Hash:      hashBytes,
			SpinCount: spin,
		},
	}
}

// pptxMapAlign 将DrawingML段落对齐属性映射为标准对齐名称
// 入参: algn DrawingML对齐属性值
// 返回: string 标准对齐名称
func pptxMapAlign(algn string) string {
	switch algn {
	case "ctr":
		return "center"
	case "r":
		return "right"
	case "just":
		return "justify"
	case "justLow":
		return "justLow"
	case "dist":
		return "dist"
	case "thaiDist":
		return "thaiDist"
	case "l":
		return "left"
	}
	return ""
}

// pptxMapVAlign 将DrawingML垂直锚定属性映射为标准垂直对齐名称
// 入参: anchor DrawingML垂直锚定属性值
// 返回: string 标准垂直对齐名称
func pptxMapVAlign(anchor string) string {
	switch anchor {
	case "ctr":
		return "middle"
	case "b":
		return "bottom"
	case "t":
		return "top"
	case "just":
		return "just"
	case "dist":
		return "dist"
	}
	return ""
}

// pptxScanShapeTree 扫描<p:spTree>或<p:grpSp>中的全部有序子元素节点（含AlternateContent协商）
// 入参: sc 指向spTree或grpSp起始标签的XML扫描器, partPath 所属源部件路径
// 返回: []*pptxRawElement 解析后的原始元素列表
func pptxScanShapeTree(sc *xmlScanner, partPath string) []*pptxRawElement {
	return pptxScanShapeTreeWithLimits(sc, partPath, nil)
}

// pptxScanShapeTreeWithLimits 在给定PPTX限额下扫描<p:spTree>或<p:grpSp>中的全部有序子元素节点
// 入参: sc 指向spTree或grpSp起始标签的XML扫描器, partPath 所属源部件路径, lim PPTX限额控制对象
// 返回: []*pptxRawElement 解析后的原始元素列表
func pptxScanShapeTreeWithLimits(sc *xmlScanner, partPath string, lim *pptxParseLimits) []*pptxRawElement {
	if sc.kind != xmlStart {
		return nil
	}
	var elems []*pptxRawElement
	pptxScanShapeTreeContentDepthWithLimits(sc, partPath, &elems, 0, lim)
	if partPath != "" {
		pptxTagElementsPartPath(elems, partPath)
	}
	return elems
}

// pptxScanACPreserve 基于xmlScanner按真实元素标签、命名空间与graphicData的uri属性判定是否需无损保留现代图形、切换或控件
// 入参: raw 原始XML字节片段, includeTransitionControl 是否同时匹配幻灯片切换、控件与p173缩放扩展
// 返回: bool 是否命中需无损保留的目标结构
func pptxScanACPreserve(raw []byte, includeTransitionControl bool) bool {
	if len(raw) == 0 {
		return false
	}
	sc := newXMLScanner(raw)
	isACRoot := false
	seenRoot := false
	branchDepth := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			loc := string(sc.local)
			if !seenRoot {
				seenRoot = true
				if loc == "AlternateContent" {
					isACRoot = true
					continue
				}
			}
			if isACRoot {
				if (loc == "Choice" || loc == "Fallback") && sc.depth <= 2 {
					if sc.kind == xmlStart {
						branchDepth++
					}
					continue
				}
				if branchDepth == 0 {
					continue
				}
			}
			switch loc {
			case "model3d", "sectionZoom", "slideZoom", "summaryZoom", "cameo", "contentPart", "ink":
				return true
			case "transition", "control":
				if includeTransitionControl {
					return true
				}
			}
			pfx := string(sc.prefix())
			switch pfx {
			case "am3d", "a3danim", "p216", "p223", "p228", "inkml", "msink", "aink", "cx":
				return true
			case "p173":
				if includeTransitionControl {
					return true
				}
			}
			if ns := strings.ToLower(sc.namespaceURI()); ns != "" {
				if strings.Contains(ns, "/drawing/2017/model3d") ||
					strings.Contains(ns, "/drawing/2014/chartex") ||
					strings.Contains(ns, "/powerpoint/2021/6/main") ||
					strings.Contains(ns, "/powerpoint/2022/3/main") ||
					strings.Contains(ns, "/powerpoint/2022/8/main") ||
					strings.Contains(ns, "inkml") ||
					strings.Contains(ns, "/drawing/2010/ink") ||
					strings.Contains(ns, "/ink/2010/main") {
					return true
				}
				if includeTransitionControl && strings.Contains(ns, "/powerpoint/2017/3/main") {
					return true
				}
			}
			if loc == "graphicData" {
				if uri := strings.ToLower(strings.TrimSpace(sc.attrValue("uri"))); uri != "" {
					if strings.Contains(uri, "model3d") ||
						strings.Contains(uri, "chartex") ||
						strings.Contains(uri, "/powerpoint/2021/6") ||
						strings.Contains(uri, "/powerpoint/2022/3") ||
						strings.Contains(uri, "/powerpoint/2022/8") ||
						strings.Contains(uri, "inkml") ||
						strings.Contains(uri, "/ink") {
						return true
					}
					if includeTransitionControl && strings.Contains(uri, "/powerpoint/2017/3") {
						return true
					}
				}
			}
		case xmlEnd:
			if isACRoot && branchDepth > 0 && (sc.isLocal("Choice") || sc.isLocal("Fallback")) && sc.depth <= 2 {
				branchDepth--
			}
		}
	}
	return false
}

// pptxIsModernACGraphic 判断mc:AlternateContent原始片段是否包含3D模型、缩放定位(Zoom)、Cameo、Ink、ChartEx或contentPart等现代扩展图形
// 入参: raw AlternateContent完整原始XML字节
// 返回: bool 是否需要原样保留整段AlternateContent以保障无损往返
func pptxIsModernACGraphic(raw []byte) bool {
	return pptxScanACPreserve(raw, false)
}

// pptxShouldPreserveAC 判断AlternateContent原始片段是否属于需无损往返保留的现代图形、幻灯片切换或控件包装壳
// 入参: raw AlternateContent完整原始XML字节
// 返回: bool 是否原样保留整段AlternateContent以保障无损往返
func pptxShouldPreserveAC(raw []byte) bool {
	return pptxScanACPreserve(raw, true)
}

// pptxScanShapeTreeContentDepthWithLimits 在给定PPTX限额下扫描容器内所有图形树子元素并追加至elems
// 入参: sc 指向容器起始标签的XML扫描器, partPath 所属源部件路径, elems 接收原始元素的切片指针, nestDepth 当前组合与MC嵌套深度, lim PPTX限额控制对象
// 返回: bool 本次扫描是否新增有效元素
func pptxScanShapeTreeContentDepthWithLimits(sc *xmlScanner, partPath string, elems *[]*pptxRawElement, nestDepth int, lim *pptxParseLimits) bool {
	if sc.kind != xmlStart {
		return false
	}
	if pptxLimitsGroupDepthExceeded(lim, nestDepth, "parse") {
		sc.skipElement()
		return false
	}
	before := len(*elems)
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "AlternateContent":
					if sc.kind == xmlStart {
						acStart := sc.tagStart
						prevN := len(*elems)
						pptxScanAlternateContentDepthWithLimits(sc, nestDepth+1, func(bSc *xmlScanner) bool {
							return pptxScanShapeTreeContentDepthWithLimits(bSc, partPath, elems, nestDepth+1, lim)
						}, lim)
						if acStart >= 0 && acStart < sc.pos && sc.pos <= len(sc.data) {
							rawSlice := sc.data[acStart:sc.pos]
							if pptxIsModernACGraphic(rawSlice) {
								rawAC := bytes.Clone(rawSlice)
								if len(*elems) > prevN {
									(*elems)[prevN].rawGraphicXML = rawAC
								} else {
									mel := &pptxRawElement{
										kind:          "graphicFrame",
										partPath:      partPath,
										rawGraphicXML: rawAC,
									}
									pptxScanModernGraphicMeta(rawAC, mel)
									*elems = append(*elems, mel)
								}
							}
						}
						continue
					}
				case "contentPart":
					rawCP := bytes.Clone(sc.captureElementXML())
					if len(rawCP) > 0 {
						mel := &pptxRawElement{
							kind:          "graphicFrame",
							partPath:      partPath,
							rawGraphicXML: rawCP,
						}
						pptxScanModernGraphicMeta(rawCP, mel)
						*elems = append(*elems, mel)
					}
					continue
				case "sp":
					if el := pptxScanShapeElement(sc, partPath, false); el != nil {
						*elems = append(*elems, el)
					}
					continue
				case "cxnSp":
					if el := pptxScanShapeElement(sc, partPath, true); el != nil {
						*elems = append(*elems, el)
					}
					continue
				case "pic":
					if el := pptxScanPicElement(sc, partPath); el != nil {
						*elems = append(*elems, el)
					}
					continue
				case "graphicFrame":
					if el := pptxScanGraphicFrame(sc, partPath); el != nil {
						*elems = append(*elems, el)
					}
					continue
				case "grpSp":
					if el := pptxScanGroupElementDepthWithLimits(sc, partPath, nestDepth+1, lim); el != nil {
						*elems = append(*elems, el)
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
	return len(*elems) > before
}

// pptxScanTransform 从<a:xfrm>或<p:xfrm>扫描带字段存在标志的二维变换属性
// 入参: sc 指向xfrm标签的XML扫描器
// 返回: pptxTransformSpec 解析后的二维变换规格
func pptxScanTransform(sc *xmlScanner) pptxTransformSpec {
	var spec pptxTransformSpec
	if v, ok := sc.attr("rot"); ok {
		if rot, rok := parseDMLAngleDegBytes(v); rok {
			spec.hasRot = true
			spec.xf.Rot = rot
		}
	}
	if v, ok := sc.attrString("flipH"); ok {
		spec.hasFlipH = true
		spec.xf.FlipH = parseXMLBoolAttr(v)
	}
	if v, ok := sc.attrString("flipV"); ok {
		spec.hasFlipV = true
		spec.xf.FlipV = parseXMLBoolAttr(v)
	}
	if sc.kind != xmlStart {
		return spec
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "off":
					spec.hasOff = true
					if x, ok := parseFloatBytes(attrOrEmpty(sc, "x")); ok {
						spec.xf.X = emuToPt(x)
					}
					if y, ok := parseFloatBytes(attrOrEmpty(sc, "y")); ok {
						spec.xf.Y = emuToPt(y)
					}
				case "ext":
					spec.hasExt = true
					if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok {
						spec.xf.W = emuToPt(cx)
					}
					if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok {
						spec.xf.H = emuToPt(cy)
					}
				case "chOff":
					spec.xf.HasChOff = true
					if x, ok := parseFloatBytes(attrOrEmpty(sc, "x")); ok {
						spec.xf.ChX = emuToPt(x)
					}
					if y, ok := parseFloatBytes(attrOrEmpty(sc, "y")); ok {
						spec.xf.ChY = emuToPt(y)
					}
				case "chExt":
					spec.xf.HasChOff = true
					if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok {
						spec.xf.ChW = emuToPt(cx)
					}
					if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok {
						spec.xf.ChH = emuToPt(cy)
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
	return spec
}

// pptxScanShapeProps 从<*:spPr>或<*:grpSpPr>扫描完整图形属性、字段级变换标志与渐变翻转属性
// 入参: sc 指向spPr或grpSpPr起始标签的XML扫描器
// 返回: dmlShapeProps 图形几何与画刷属性, pptxTransformSpec 字段级变换规格, bool 是否显式声明effectLst, string 渐变flip属性
func pptxScanShapeProps(sc *xmlScanner) (dmlShapeProps, pptxTransformSpec, bool, string) {
	var sp dmlShapeProps
	var xf pptxTransformSpec
	hasEffLst := false
	gradFlip := ""
	if sc.kind != xmlStart {
		return sp, xf, false, ""
	}
	var scanBody func(s *xmlScanner) bool
	scanBody = func(s *xmlScanner) bool {
		found := false
		depth := 1
		for depth > 0 && s.next() {
			switch s.kind {
			case xmlStart, xmlSelfClose:
				if depth == 1 {
					switch string(s.local) {
					case "AlternateContent":
						if s.kind == xmlStart {
							pptxScanAlternateContent(s, func(bSc *xmlScanner) bool {
								if scanBody(bSc) {
									found = true
									return true
								}
								return false
							})
							continue
						}
					case "xfrm":
						xf = pptxScanTransform(s)
						sp.HasTransform = true
						sp.Transform = xf.xf
						found = true
						continue
					case "prstGeom":
						sp.PresetGeom = s.attrValue("prst")
						if s.kind == xmlStart {
							sp.AdjustValues = scanPresetAdjustValues(s)
						}
						found = true
						continue
					case "custGeom":
						sp.CustomGeom = scanDMLCustomGeom(s)
						found = true
						continue
					case "noFill", "solidFill", "gradFill", "pattFill", "grpFill":
						if s.isLocal("gradFill") {
							gradFlip = s.attrValue("flip")
						}
						sp.Fill = scanDMLFill(s)
						found = true
						continue
					case "blipFill":
						sp.Fill = pptxScanBlipFill(s)
						if sp.Fill.BlipSVGRID != "" {
							sp.BlipSVGRID = sp.Fill.BlipSVGRID
						}
						found = true
						continue
					case "ln":
						sp.Stroke = scanDMLStroke(s)
						found = true
						continue
					case "effectLst", "effectDag":
						sp.Effects = dmlScanEffects(s)
						hasEffLst = true
						found = true
						continue
					case "scene3d":
						sp.Scene3D = scanDMLScene3D(s)
						found = true
						continue
					case "sp3d":
						sp.Shape3D = scanDMLShape3D(s)
						found = true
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
		return found
	}
	scanBody(sc)
	return sp, xf, hasEffLst, gradFlip
}

// pptxScanShapeElement 扫描<p:sp>或<p:cxnSp>节点
// 入参: sc 指向sp或cxnSp起始标签的XML扫描器, partPath 所属源部件路径, isCxn 是否为连接线形状
// 返回: *pptxRawElement 解析后的原始形状元素
func pptxScanShapeElement(sc *xmlScanner, partPath string, isCxn bool) *pptxRawElement {
	el := &pptxRawElement{kind: "shape", partPath: partPath, isCxn: isCxn}
	if sc.kind != xmlStart {
		return el
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "nvSpPr", "nvCxnSpPr":
					pptxScanNVProps(sc, el)
					continue
				case "spPr":
					el.shapeProps, el.xfrm, el.hasEffectLst, el.gradFlip = pptxScanShapeProps(sc)
					continue
				case "style":
					el.styleRef = pptxScanStyleRef(sc)
					continue
				case "txBody":
					el.hasTxBody = true
					el.bodyProps, el.lstStyle, el.paras = pptxScanTextBody(sc)
					continue
				case "extLst":
					if sc.kind == xmlStart {
						rawExt, _ := pptxScanExtLstPreserving(sc, nil)
						if len(rawExt) > 0 {
							el.extLstXML = append(el.extLstXML, rawExt...)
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
	if isCxn && el.shapeProps.PresetGeom == "" && el.shapeProps.CustomGeom == nil {
		el.shapeProps.PresetGeom = "straightConnector1"
	}
	return el
}

// pptxScanNVProps 扫描非可视属性容器(nvSpPr/nvCxnSpPr/nvPicPr/nvGraphicFramePr/nvGrpSpPr)
// 入参: sc 指向非可视属性容器起始标签的XML扫描器, el 待写入属性的原始元素指针
func pptxScanNVProps(sc *xmlScanner, el *pptxRawElement) {
	if sc.kind != xmlStart {
		return
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "cNvPr":
				el.shapeID = sc.attrValue("id")
				el.name = sc.attrValue("name")
				el.altText = sc.attrValue("descr")
				if h := sc.attrValue("hidden"); h != "" {
					el.hidden = parseXMLBoolAttr(h)
				}
			case "audioFile":
				el.mediaKind = "audio"
				if rid := pptxAttrLinkOrEmbed(sc); rid != "" {
					el.mediaRID = rid
				}
			case "videoFile":
				el.mediaKind = "video"
				if rid := pptxAttrLinkOrEmbed(sc); rid != "" {
					el.mediaRID = rid
				}
			case "media":
				if rid := pptxAttrLinkOrEmbed(sc); rid != "" {
					el.mediaP14RID = rid
					if el.mediaKind == "" {
						el.mediaKind = "video"
					}
				}
			case "trim":
				if st, ok := parseIntBytes(attrOrEmpty(sc, "st")); ok && st > 0 {
					el.mediaTrimSt = int(st)
				}
				if ed, ok := parseIntBytes(attrOrEmpty(sc, "end")); ok && ed > 0 {
					el.mediaTrimEnd = int(ed)
				}
			case "fade":
				if inMs, ok := parseIntBytes(attrOrEmpty(sc, "in")); ok && inMs > 0 {
					el.mediaFadeIn = int(inMs)
				}
				if outMs, ok := parseIntBytes(attrOrEmpty(sc, "out")); ok && outMs > 0 {
					el.mediaFadeOut = int(outMs)
				}
			case "bmk":
				bmkName := sc.attrValue("name")
				bmkTime, okTime := parseIntBytes(attrOrEmpty(sc, "time"))
				if bmkName != "" || (okTime && bmkTime >= 0) {
					if bmkTime < 0 {
						bmkTime = 0
					}
					el.mediaBookmarks = append(el.mediaBookmarks, SlideMediaBookmark{
						Name:   bmkName,
						TimeMs: int(bmkTime),
					})
				}
			case "caption":
				capRID := pptxAttrLinkOrEmbed(sc)
				if capRID != "" {
					el.mediaCaptions = append(el.mediaCaptions, pptxRawMediaCaption{
						rid:    capRID,
						label:  sc.attrValue("label"),
						lang:   sc.attrValue("lang"),
						format: sc.attrValue("format"),
					})
				}
			case "hlinkClick":
				act := pptxScanRawAction(sc)
				if act.present {
					el.clickAction = act
					if act.rid != "" {
						el.linkRID = act.rid
					}
				}
				continue
			case "hlinkMouseOver":
				act := pptxScanRawAction(sc)
				if act.present {
					el.hoverAction = act
				}
				continue
			case "cNvSpPr":
				if tb := sc.attrValue("txBox"); tb != "" && parseXMLBoolAttr(tb) {
					el.isTextBox = true
				}
			case "stCxn":
				el.startConnID = pptxParseShapeID(sc.attrValue("id"))
				if idx, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
					el.startConnIdx = int(idx)
				}
			case "endCxn":
				el.endConnID = pptxParseShapeID(sc.attrValue("id"))
				if idx, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
					el.endConnIdx = int(idx)
				}
			case "ph":
				el.hasPH = true
				el.phType = sc.attrValue("type")
				el.phIdx = sc.attrValue("idx")
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
}

// pptxScanStyleRef 扫描<p:style>中的lnRef/fillRef/effectRef/fontRef主题样式引用
// 入参: sc 指向style起始标签的XML扫描器
// 返回: pptxStyleRef 解析后的主题样式引用
func pptxScanStyleRef(sc *xmlScanner) pptxStyleRef {
	var ref pptxStyleRef
	if sc.kind != xmlStart {
		return ref
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "lnRef":
					ref.hasLine = true
					if idx, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
						ref.lineIdx = int(idx)
					}
					if sc.kind == xmlStart {
						ref.lineColor = scanChildDMLColor(sc)
					}
					continue
				case "fillRef":
					ref.hasFill = true
					if idx, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
						ref.fillIdx = int(idx)
					}
					if sc.kind == xmlStart {
						ref.fillColor = scanChildDMLColor(sc)
					}
					continue
				case "effectRef":
					ref.hasEffect = true
					if idx, ok := parseIntBytes(attrOrEmpty(sc, "idx")); ok {
						ref.effectIdx = int(idx)
					}
					if sc.kind == xmlStart {
						ref.effectColor = scanChildDMLColor(sc)
					}
					continue
				case "fontRef":
					ref.hasFont = true
					ref.fontIdx = sc.attrValue("idx")
					if sc.kind == xmlStart {
						ref.fontColor = scanChildDMLColor(sc)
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
	return ref
}

// pptxScanTextBody 扫描<p:txBody>或<a:txBody>中的bodyPr、lstStyle与段落序列
// 入参: sc 指向txBody起始标签的XML扫描器
// 返回: pptxBodyProps 文本框排版属性, pptxListStyle 局部列表样式表, []pptxRawPara 原始段落切片
func pptxScanTextBody(sc *xmlScanner) (pptxBodyProps, pptxListStyle, []pptxRawPara) {
	var bp pptxBodyProps
	var ls pptxListStyle
	var paras []pptxRawPara
	if sc.kind != xmlStart {
		return bp, ls, paras
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "bodyPr":
					bp = pptxScanBodyProps(sc)
					continue
				case "lstStyle":
					ls = pptxScanListStyle(sc)
					continue
				case "p":
					paras = append(paras, pptxScanParagraph(sc))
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
	return bp, ls, paras
}

// pptxScanBodyProps 扫描<a:bodyPr>边距、对齐、折行、竖排、旋转、分栏与自动缩放属性
// 入参: sc 指向bodyPr标签的XML扫描器
// 返回: pptxBodyProps 解析后的文本框属性
func pptxScanBodyProps(sc *xmlScanner) pptxBodyProps {
	bp := pptxBodyProps{fontScale: 1.0}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "lIns")); ok {
		bp.hasLeft = true
		bp.padLeft = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "tIns")); ok {
		bp.hasTop = true
		bp.padTop = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "rIns")); ok {
		bp.hasRight = true
		bp.padRight = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "bIns")); ok {
		bp.hasBottom = true
		bp.padBottom = emuToPt(v)
	}
	if anc := sc.attrValue("anchor"); anc != "" {
		bp.vAlign = pptxMapVAlign(anc)
	}
	if w, ok := sc.attrString("wrap"); ok {
		bp.hasWrap = true
		bp.wrap = w != "none"
	}
	if vert, ok := sc.attrString("vert"); ok && vert != "" {
		bp.hasVert = true
		bp.vert = vert
	}
	if rot, ok := parseDMLAngleDegBytes(attrOrEmpty(sc, "rot")); ok {
		bp.hasRot = true
		bp.rot = rot
	}
	if ac, ok := sc.attrString("anchorCtr"); ok {
		bp.hasAnchorCtr = true
		bp.anchorCtr = parseXMLBoolAttr(ac)
	}
	if nc, ok := parseIntBytes(attrOrEmpty(sc, "numCol")); ok && nc >= 1 {
		bp.hasNumCol = true
		if nc > int64(math.MaxInt) {
			nc = int64(math.MaxInt)
		}
		bp.numCol = int(nc)
	}
	if scVal, ok := parseFloatBytes(attrOrEmpty(sc, "spcCol")); ok && scVal >= 0 {
		bp.hasSpcCol = true
		bp.spcCol = emuToPt(scVal)
	}
	if up, ok := sc.attrString("upright"); ok {
		bp.hasUpright = true
		bp.upright = parseXMLBoolAttr(up)
	}
	if vo, ok := sc.attrString("vertOverflow"); ok && vo != "" {
		bp.vertOverflow = vo
	}
	if ho, ok := sc.attrString("horzOverflow"); ok && ho != "" {
		bp.horzOverflow = ho
	}
	if sfl, ok := sc.attrString("spcFirstLastPara"); ok {
		bp.hasSpcFirstLast = true
		bp.spcFirstLast = parseXMLBoolAttr(sfl)
	}
	if rc, ok := sc.attrString("rtlCol"); ok {
		bp.hasRTLCol = true
		bp.rtlCol = parseXMLBoolAttr(rc)
	}
	if fw, ok := sc.attrString("fromWordArt"); ok {
		bp.hasFromWordArt = true
		bp.fromWordArt = parseXMLBoolAttr(fw)
	}
	if cl, ok := sc.attrString("compatLnSpc"); ok {
		bp.hasCompatLnSpc = true
		bp.compatLnSpc = parseXMLBoolAttr(cl)
	}
	if fa, ok := sc.attrString("forceAA"); ok {
		bp.hasForceAA = true
		bp.forceAA = parseXMLBoolAttr(fa)
	}
	if sc.kind != xmlStart {
		return bp
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "prstTxWarp":
					bp.textWarp = sc.attrValue("prst")
					if sc.kind == xmlStart {
						bp.textWarpAdj = scanPresetAdjustValues(sc)
					}
					continue
				case "scene3d":
					bp.scene3D = scanDMLScene3D(sc)
					continue
				case "sp3d":
					bp.shape3D = scanDMLShape3D(sc)
					continue
				case "flatTx":
					bp.hasFlatTx = true
					bp.flatTxZ = 0
					if zv, ok := parseFloatBytes(attrOrEmpty(sc, "z")); ok {
						bp.flatTxZ = emuToPt(zv)
					}
				case "noAutofit":
					bp.hasAutoFit = true
					bp.autoFit = "none"
				case "normAutofit":
					bp.hasAutoFit = true
					bp.autoFit = "norm"
					if fs, ok := parseDMLPercentBytes(attrOrEmpty(sc, "fontScale")); ok && fs > 0 {
						bp.hasFontScale = true
						bp.fontScale = fs
					}
					if lr, ok := parseDMLPercentBytes(attrOrEmpty(sc, "lnSpcReduction")); ok && lr >= 0 {
						bp.hasLnSpcRed = true
						bp.lnSpcRed = lr
					}
				case "spAutoFit":
					bp.hasAutoFit = true
					bp.autoFit = "shape"
				}
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return bp
}

// pptxScanOMMLContainer 扫描<a14:m>内的<m:oMathPara>或<m:oMath>数学公式节点
// 入参: sc 指向数学公式容器起始标签的XML扫描器
// 返回: *ommlNode 解析后的OMML数学公式根节点，无效返回nil
func pptxScanOMMLContainer(sc *xmlScanner) *ommlNode {
	if sc.kind != xmlStart {
		return nil
	}
	var node *ommlNode
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("oMathPara") || sc.isLocal("oMath") {
				if parsed := parseOMMLMath(sc); parsed != nil {
					node = parsed
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return node
}

// pptxScanParagraph 扫描单个<a:p>段落内的pPr、文本片段、换行、动态域、OMML公式与AlternateContent
// 入参: sc 指向p起始标签的XML扫描器
// 返回: pptxRawPara 解析后的原始段落
func pptxScanParagraph(sc *xmlScanner) pptxRawPara {
	var para pptxRawPara
	if sc.kind != xmlStart {
		return para
	}
	pptxScanParaContent(sc, &para)
	return para
}

// pptxScanParaContent 扫描段落或AlternateContent分支中的段落子元素并返回是否产出有效内容
// 入参: sc 指向段落或分支起始标签的XML扫描器, para 待填充的原始段落指针
// 返回: bool 本次扫描是否新增文本或公式片段
func pptxScanParaContent(sc *xmlScanner, para *pptxRawPara) bool {
	if sc.kind != xmlStart {
		return false
	}
	beforeRuns := len(para.runs)
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "AlternateContent":
					if sc.kind == xmlStart {
						pptxScanAlternateContent(sc, func(bSc *xmlScanner) bool {
							return pptxScanParaContent(bSc, para)
						})
						continue
					}
				case "pPr":
					if lvl, ok := parseIntBytes(attrOrEmpty(sc, "lvl")); ok && lvl >= 0 && lvl <= 8 {
						para.level = int(lvl)
					}
					para.props = pptxScanParaProps(sc)
					continue
				case "r":
					para.runs = append(para.runs, pptxScanTextRun(sc))
					continue
				case "br":
					br := pptxRawRun{text: "\n", isBreak: true}
					if sc.kind == xmlStart {
						brDepth := 1
						for brDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if brDepth == 1 && sc.isLocal("rPr") {
									br.props = pptxScanRunProps(sc)
									continue
								}
								if sc.kind == xmlStart {
									brDepth++
								}
							case xmlEnd:
								brDepth--
							}
						}
					}
					para.runs = append(para.runs, br)
					continue
				case "tab":
					para.runs = append(para.runs, pptxRawRun{text: "\t", isTab: true})
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				case "fld":
					para.runs = append(para.runs, pptxScanFieldRun(sc))
					continue
				case "m":
					if sc.kind == xmlStart {
						if node := pptxScanOMMLContainer(sc); node != nil {
							para.runs = append(para.runs, pptxRawRun{text: ommlExtractPlainText(node), isMath: true, omml: node})
						}
						continue
					}
				case "oMathPara", "oMath":
					if node := parseOMMLMath(sc); node != nil {
						para.runs = append(para.runs, pptxRawRun{text: ommlExtractPlainText(node), isMath: true, omml: node})
					}
					continue
				case "endParaRPr":
					para.endRun = pptxScanRunProps(sc)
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
	return len(para.runs) > beforeRuns
}

// pptxScanTextRun 扫描<a:r>内的rPr、文本节点<a:t>、<a:tab>与AlternateContent
// 入参: sc 指向r起始标签的XML扫描器
// 返回: pptxRawRun 解析后的原始文本片段
func pptxScanTextRun(sc *xmlScanner) pptxRawRun {
	var run pptxRawRun
	if sc.kind != xmlStart {
		return run
	}
	var scanBody func(s *xmlScanner) bool
	scanBody = func(s *xmlScanner) bool {
		found := false
		depth := 1
		for depth > 0 && s.next() {
			switch s.kind {
			case xmlStart, xmlSelfClose:
				if depth == 1 {
					switch string(s.local) {
					case "AlternateContent":
						if s.kind == xmlStart {
							pptxScanAlternateContent(s, func(bSc *xmlScanner) bool {
								if scanBody(bSc) {
									found = true
									return true
								}
								return false
							})
							continue
						}
					case "rPr":
						run.props = pptxScanRunProps(s)
						found = true
						continue
					case "t":
						if s.kind == xmlStart {
							run.text += s.readElementText()
							found = true
							continue
						}
					case "tab":
						run.text += "\t"
						found = true
						if s.kind == xmlStart {
							s.skipElement()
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
		return found
	}
	scanBody(sc)
	return run
}

// pptxScanFieldRun 扫描<a:fld>动态域（页码、日期时间、页脚、页眉）
// 入参: sc 指向fld起始标签的XML扫描器
// 返回: pptxRawRun 解析后的动态域片段
func pptxScanFieldRun(sc *xmlScanner) pptxRawRun {
	run := pptxRawRun{isField: true, fldType: sc.attrValue("type"), fldID: sc.attrValue("id")}
	if sc.kind != xmlStart {
		return run
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				if sc.isLocal("rPr") {
					run.props = pptxScanRunProps(sc)
					continue
				}
				if sc.isLocal("t") && sc.kind == xmlStart {
					run.text += sc.readElementText()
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
	return run
}

// pptxScanBlipFill 扫描<p:blipFill>或<a:blipFill>提取位图、svgBlip、色彩特效、平铺与裁剪（含AlternateContent）
// 入参: sc 指向blipFill起始标签的XML扫描器
// 返回: dmlFill 解析后的图片填充属性
func pptxScanBlipFill(sc *xmlScanner) dmlFill {
	fill := dmlFill{Kind: dmlFillBlip}
	if rv, ok := sc.attrString("rotWithShape"); ok {
		fill.HasRotWithShape = true
		fill.RotWithShape = parseXMLBoolAttr(rv)
	}
	if sc.kind != xmlStart {
		return fill
	}
	var scanBody func(s *xmlScanner) bool
	scanBody = func(s *xmlScanner) bool {
		found := false
		depth := 1
		for depth > 0 && s.next() {
			switch s.kind {
			case xmlStart, xmlSelfClose:
				if depth == 1 {
					switch string(s.local) {
					case "AlternateContent":
						if s.kind == xmlStart {
							pptxScanAlternateContent(s, func(bSc *xmlScanner) bool {
								if scanBody(bSc) {
									found = true
									return true
								}
								return false
							})
							continue
						}
					case "blip":
						scanDMLBlipElement(s, &fill)
						found = found || fill.BlipRID != "" || fill.BlipSVGRID != ""
						continue
					case "srcRect":
						fill.SrcRect = scanDMLSrcRectAttrs(s)
					case "stretch":
						fill.Stretch = true
					case "tile":
						fill.Tile = true
						fill.TileSpec = dmlTileSpec{SX: 1, SY: 1, Flip: s.attrValue("flip"), Align: s.attrValue("algn")}
						if tx, ok := parseFloatBytes(attrOrEmpty(s, "tx")); ok {
							fill.TileSpec.TX = emuToPt(tx)
						}
						if ty, ok := parseFloatBytes(attrOrEmpty(s, "ty")); ok {
							fill.TileSpec.TY = emuToPt(ty)
						}
						if sx, ok := parseDMLPercentBytes(attrOrEmpty(s, "sx")); ok && sx > 0 {
							fill.TileSpec.SX = sx
						}
						if sy, ok := parseDMLPercentBytes(attrOrEmpty(s, "sy")); ok && sy > 0 {
							fill.TileSpec.SY = sy
						}
					}
				} else if s.isLocal("fillRect") {
					fill.FillRect = scanDMLSrcRectAttrs(s)
				} else if s.isLocal("brightnessContrast") {
					if br, ok := parseDMLPercentBytes(attrOrEmpty(s, "bright")); ok {
						fill.BlipEffects.LumBright = br
					}
					if ct, ok := parseDMLPercentBytes(attrOrEmpty(s, "contrast")); ok {
						fill.BlipEffects.LumContrast = ct
					}
				} else if s.isLocal("saturation") {
					if sat, ok := parseDMLPercentBytes(attrOrEmpty(s, "sat")); ok && sat <= 0.01 {
						fill.BlipEffects.Grayscale = true
					}
				}
				if s.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				depth--
			}
		}
		return found
	}
	scanBody(sc)
	return fill
}

// pptxScanPicElement 扫描<p:pic>图像节点并保留占位符、矢量扩展、色彩特效与外框样式
// 入参: sc 指向pic起始标签的XML扫描器, partPath 所属源部件路径
// 返回: *pptxRawElement 解析后的原始图像元素
func pptxScanPicElement(sc *xmlScanner, partPath string) *pptxRawElement {
	el := &pptxRawElement{kind: "image", partPath: partPath}
	if sc.kind != xmlStart {
		return el
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "nvPicPr":
					pptxScanNVProps(sc, el)
					continue
				case "blipFill":
					bf := pptxScanBlipFill(sc)
					el.blipFill = bf
					el.blipRID = bf.BlipRID
					el.svgBlipRID = bf.BlipSVGRID
					el.srcRect = bf.SrcRect
					continue
				case "spPr":
					el.shapeProps, el.xfrm, el.hasEffectLst, el.gradFlip = pptxScanShapeProps(sc)
					continue
				case "style":
					el.styleRef = pptxScanStyleRef(sc)
					continue
				case "extLst":
					if sc.kind == xmlStart {
						rawExt, _ := pptxScanExtLstPreserving(sc, nil)
						if len(rawExt) > 0 {
							el.extLstXML = append(el.extLstXML, rawExt...)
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
	return el
}

// pptxScanOLEObject 扫描<p:oleObj>嵌入式对象属性及内嵌<p:pic>预览图
// 入参: sc 指向oleObj起始标签的XML扫描器, partPath 所属源部件路径
// 返回: *pptxRawOLE 解析后的原始OLE对象
func pptxScanOLEObject(sc *xmlScanner, partPath string) *pptxRawOLE {
	ole := &pptxRawOLE{
		spid: sc.attrValue("spid"),
		name: sc.attrValue("name"),
	}
	if sc.kind != xmlStart {
		return ole
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("pic") && sc.kind == xmlStart {
				ole.pic = pptxScanPicElement(sc, partPath)
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return ole
}

// pptxScanGraphicData 扫描<a:graphicData>或其AlternateContent分支路由表格、图表、SmartArt与OLE对象
// 入参: sc 指向graphicData或分支起始标签的XML扫描器, el 待填充的原始元素指针, partPath 所属源部件路径
// 返回: bool 是否识别并解析出有效图形数据
func pptxScanGraphicData(sc *xmlScanner, el *pptxRawElement, partPath string) bool {
	if sc.kind != xmlStart {
		return false
	}
	found := false
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("AlternateContent") && sc.kind == xmlStart {
				pptxScanAlternateContent(sc, func(bSc *xmlScanner) bool {
					if pptxScanGraphicData(bSc, el, partPath) {
						found = true
						return true
					}
					return false
				})
				continue
			}
			switch string(sc.local) {
			case "tbl":
				if sc.kind == xmlStart {
					el.kind = "table"
					el.table = pptxScanTable(sc)
					found = el.table != nil
					continue
				}
			case "chart":
				if rid := pptxAttrRID(sc); rid != "" {
					el.kind = "chart"
					el.chartRID = rid
					found = true
				}
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				continue
			case "relIds":
				var rids dmlDiagramRelIDs
				if v, ok := sc.attrByLocal("dm"); ok {
					rids.DataRID = decodeXMLText(v)
				}
				if v, ok := sc.attrByLocal("lo"); ok {
					rids.LayoutRID = decodeXMLText(v)
				}
				if v, ok := sc.attrByLocal("qs"); ok {
					rids.QuickStyleRID = decodeXMLText(v)
				}
				if v, ok := sc.attrByLocal("cs"); ok {
					rids.ColorRID = decodeXMLText(v)
				}
				if rids.DataRID != "" || rids.LayoutRID != "" || rids.ColorRID != "" || rids.QuickStyleRID != "" {
					el.kind = "smartart"
					el.diagramRelIDs = rids
					el.hasDiagram = true
					found = true
				}
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				continue
			case "oleObj":
				ole := pptxScanOLEObject(sc, partPath)
				if ole != nil {
					el.kind = "ole"
					el.oleObj = ole
					found = true
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			depth--
		}
	}
	return found
}

// pptxScanGraphicFrame 扫描<p:graphicFrame>并完整路由原生表格、图表、SmartArt与OLE嵌入式对象
// 入参: sc 指向graphicFrame起始标签的XML扫描器, partPath 所属源部件路径
// 返回: *pptxRawElement 解析后的原始图形框架元素，无有效内容返回nil
func pptxScanGraphicFrame(sc *xmlScanner, partPath string) *pptxRawElement {
	el := &pptxRawElement{kind: "graphicFrame", partPath: partPath}
	if sc.kind != xmlStart {
		return nil
	}
	startPos := sc.tagStart
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "nvGraphicFramePr":
					pptxScanNVProps(sc, el)
					continue
				case "xfrm":
					el.xfrm = pptxScanTransform(sc)
					el.shapeProps.HasTransform = true
					el.shapeProps.Transform = el.xfrm.xf
					continue
				case "effectLst", "effectDag":
					el.shapeProps.Effects = dmlScanEffects(sc)
					el.hasEffectLst = true
					continue
				case "spPr":
					spProps, _, hasEff, _ := pptxScanShapeProps(sc)
					if hasEff || pptxHasDMLEffects(spProps.Effects) {
						el.shapeProps.Effects = spProps.Effects
						el.hasEffectLst = true
					}
					continue
				case "graphic":
					if sc.kind == xmlStart {
						pptxScanGraphicData(sc, el, partPath)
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
	if startPos >= 0 && sc.pos > startPos && sc.pos <= len(sc.data) {
		el.rawGraphicXML = bytes.Clone(sc.data[startPos:sc.pos])
	}
	if el.table == nil && el.chartRID == "" && !el.hasDiagram && el.oleObj == nil && len(el.rawGraphicXML) == 0 && !el.hasPH {
		return nil
	}
	return el
}

// pptxScanTableProps 扫描<a:tblPr>标志、tableStyleId、内联tblStyle与表格整体背景填充
// 入参: sc 指向tblPr标签的XML扫描器, tbl 待填充的原始表格指针
func pptxScanTableProps(sc *xmlScanner, tbl *pptxRawTable) {
	tbl.firstRow = parseXMLBoolAttr(sc.attrValue("firstRow"))
	tbl.lastRow = parseXMLBoolAttr(sc.attrValue("lastRow"))
	tbl.firstCol = parseXMLBoolAttr(sc.attrValue("firstCol"))
	tbl.lastCol = parseXMLBoolAttr(sc.attrValue("lastCol"))
	tbl.bandRow = parseXMLBoolAttr(sc.attrValue("bandRow"))
	tbl.bandCol = parseXMLBoolAttr(sc.attrValue("bandCol"))
	if rs, ok := parseIntBytes(attrOrEmpty(sc, "bandRowSize")); ok && rs > 0 {
		tbl.bandRowSize = int(rs)
	} else if rs, ok := parseIntBytes(attrOrEmpty(sc, "rowBandSize")); ok && rs > 0 {
		tbl.bandRowSize = int(rs)
	}
	if cs, ok := parseIntBytes(attrOrEmpty(sc, "bandColSize")); ok && cs > 0 {
		tbl.bandColSize = int(cs)
	} else if cs, ok := parseIntBytes(attrOrEmpty(sc, "colBandSize")); ok && cs > 0 {
		tbl.bandColSize = int(cs)
	}
	if v, ok := sc.attrString("rtl"); ok {
		tbl.hasRTL = true
		tbl.rtl = parseXMLBoolAttr(v)
	}
	if sc.kind != xmlStart {
		return
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "tableStyleId":
					if sc.kind == xmlStart {
						tbl.styleID = strings.TrimSpace(sc.readElementText())
						continue
					}
				case "tableStyle", "tblStyle":
					tbl.inlineSty = scanPPTTableStyle(sc)
					if tbl.inlineSty != nil && tbl.styleID == "" {
						tbl.styleID = tbl.inlineSty.ID
					}
					continue
				case "noFill", "solidFill", "gradFill", "pattFill", "blipFill":
					tbl.bgFill = scanDMLFill(sc)
					tbl.hasBgFill = true
					continue
				case "effectLst":
					tbl.effects = dmlScanEffects(sc)
					tbl.hasEffects = pptxHasDMLEffects(tbl.effects)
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
}

// pptxScanTable 扫描<a:tbl>原生表格属性、列宽、行高与单元格矩阵
// 入参: sc 指向tbl起始标签的XML扫描器
// 返回: *pptxRawTable 解析后的原始表格指针
func pptxScanTable(sc *xmlScanner) *pptxRawTable {
	tbl := &pptxRawTable{}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "tblPr":
					pptxScanTableProps(sc, tbl)
					continue
				case "tblGrid":
					if sc.kind == xmlStart {
						gDepth := 1
						for gDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if gDepth == 1 && sc.isLocal("gridCol") {
									w, _ := parseFloatBytes(attrOrEmpty(sc, "w"))
									tbl.colWidths = append(tbl.colWidths, emuToPt(w))
								}
								if sc.kind == xmlStart {
									gDepth++
								}
							case xmlEnd:
								gDepth--
							}
						}
						continue
					}
				case "tr":
					rh, _ := parseFloatBytes(attrOrEmpty(sc, "h"))
					tbl.rowHeights = append(tbl.rowHeights, emuToPt(rh))
					var row []pptxRawTableCell
					if sc.kind == xmlStart {
						rDepth := 1
						for rDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if rDepth == 1 && sc.isLocal("tc") {
									row = append(row, pptxScanTableCell(sc))
									continue
								}
								if sc.kind == xmlStart {
									rDepth++
								}
							case xmlEnd:
								rDepth--
							}
						}
					}
					tbl.rows = append(tbl.rows, row)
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
	return tbl
}

// pptxScanTableCell 扫描单个<a:tc>表格单元格的合并跨度、txBody列表样式与tcPr边框填充属性
// 入参: sc 指向tc标签的XML扫描器
// 返回: pptxRawTableCell 解析后的原始表格单元格
func pptxScanTableCell(sc *xmlScanner) pptxRawTableCell {
	tc := pptxRawTableCell{rowSpan: 1, colSpan: 1}
	if gs, ok := parseIntBytes(attrOrEmpty(sc, "gridSpan")); ok && gs > 1 {
		tc.colSpan = int(gs)
	}
	if rs, ok := parseIntBytes(attrOrEmpty(sc, "rowSpan")); ok && rs > 1 {
		tc.rowSpan = int(rs)
	}
	tc.hMerge = parseXMLBoolAttr(sc.attrValue("hMerge"))
	tc.vMerge = parseXMLBoolAttr(sc.attrValue("vMerge"))
	if sc.kind != xmlStart {
		return tc
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "txBody":
					tc.body, tc.lstStyle, tc.paras = pptxScanTextBody(sc)
					continue
				case "tcPr":
					pptxScanTableCellProps(sc, &tc)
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
	return tc
}

// pptxScanTableCellProps 扫描<a:tcPr>单元格边距、竖排、对齐、四边框、对角斜线与完整填充
// 入参: sc 指向tcPr标签的XML扫描器, tc 待填充的原始表格单元格指针
func pptxScanTableCellProps(sc *xmlScanner, tc *pptxRawTableCell) {
	if anc := sc.attrValue("anchor"); anc != "" {
		tc.vAlign = pptxMapVAlign(anc)
	}
	if ac, ok := sc.attrString("anchorCtr"); ok {
		tc.anchorCtr = parseXMLBoolAttr(ac)
	}
	if v := sc.attrValue("vert"); v != "" {
		tc.vert = v
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "marT")); ok {
		tc.hasPadding[0] = true
		tc.padding[0] = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "marR")); ok {
		tc.hasPadding[1] = true
		tc.padding[1] = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "marB")); ok {
		tc.hasPadding[2] = true
		tc.padding[2] = emuToPt(v)
	}
	if v, ok := parseFloatBytes(attrOrEmpty(sc, "marL")); ok {
		tc.hasPadding[3] = true
		tc.padding[3] = emuToPt(v)
	}
	if sc.kind != xmlStart {
		return
	}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "lnT":
					tc.borders[0] = scanDMLStroke(sc)
					tc.hasBorder[0] = true
					continue
				case "lnR":
					tc.borders[1] = scanDMLStroke(sc)
					tc.hasBorder[1] = true
					continue
				case "lnB":
					tc.borders[2] = scanDMLStroke(sc)
					tc.hasBorder[2] = true
					continue
				case "lnL":
					tc.borders[3] = scanDMLStroke(sc)
					tc.hasBorder[3] = true
					continue
				case "lnTlToBr":
					tc.diagTLBR = scanDMLStroke(sc)
					tc.hasDiagTLBR = true
					continue
				case "lnBlToTr":
					tc.diagBLTR = scanDMLStroke(sc)
					tc.hasDiagBLTR = true
					continue
				case "noFill", "solidFill", "gradFill", "pattFill":
					if sc.isLocal("gradFill") {
						tc.gradFlip = sc.attrValue("flip")
					}
					tc.fill = scanDMLFill(sc)
					tc.hasFill = true
					continue
				case "blipFill":
					tc.fill = pptxScanBlipFill(sc)
					tc.hasFill = true
					continue
				case "cell3D":
					tc.cell3D = scanPPTTableCell3D(sc)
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
}

// pptxScanGroupElementDepthWithLimits 在给定PPTX限额下递归扫描<p:grpSp>组合节点及子元素树
// 入参: sc 指向grpSp起始标签的XML扫描器, partPath 所属源部件路径, nestDepth 当前组合嵌套深度, lim PPTX限额控制对象
// 返回: *pptxRawElement 解析后的原始组合元素，超深时返回nil
func pptxScanGroupElementDepthWithLimits(sc *xmlScanner, partPath string, nestDepth int, lim *pptxParseLimits) *pptxRawElement {
	if sc.kind != xmlStart {
		return &pptxRawElement{kind: "group", partPath: partPath}
	}
	if pptxLimitsGroupDepthExceeded(lim, nestDepth, "parse") {
		sc.skipElement()
		return nil
	}
	el := &pptxRawElement{kind: "group", partPath: partPath}
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "nvGrpSpPr":
					pptxScanNVProps(sc, el)
					continue
				case "grpSpPr":
					el.shapeProps, el.xfrm, el.hasEffectLst, el.gradFlip = pptxScanShapeProps(sc)
					continue
				case "AlternateContent":
					if sc.kind == xmlStart {
						acStart := sc.tagStart
						prevN := len(el.children)
						pptxScanAlternateContentDepthWithLimits(sc, nestDepth+1, func(bSc *xmlScanner) bool {
							return pptxScanShapeTreeContentDepthWithLimits(bSc, partPath, &el.children, nestDepth+1, lim)
						}, lim)
						if acStart >= 0 && acStart < sc.pos && sc.pos <= len(sc.data) {
							rawSlice := sc.data[acStart:sc.pos]
							if pptxIsModernACGraphic(rawSlice) {
								rawAC := bytes.Clone(rawSlice)
								if len(el.children) > prevN {
									el.children[prevN].rawGraphicXML = rawAC
								} else {
									el.children = append(el.children, &pptxRawElement{
										kind:          "graphicFrame",
										partPath:      partPath,
										rawGraphicXML: rawAC,
									})
								}
							}
						}
						continue
					}
				case "contentPart":
					rawCP := bytes.Clone(sc.captureElementXML())
					if len(rawCP) > 0 {
						el.children = append(el.children, &pptxRawElement{
							kind:          "graphicFrame",
							partPath:      partPath,
							rawGraphicXML: rawCP,
						})
					}
					continue
				case "extLst":
					if sc.kind == xmlStart {
						rawExt, _ := pptxScanExtLstPreserving(sc, nil)
						if len(rawExt) > 0 {
							el.extLstXML = append(el.extLstXML, rawExt...)
						}
						continue
					}
				case "sp":
					if child := pptxScanShapeElement(sc, partPath, false); child != nil {
						el.children = append(el.children, child)
					}
					continue
				case "cxnSp":
					if child := pptxScanShapeElement(sc, partPath, true); child != nil {
						el.children = append(el.children, child)
					}
					continue
				case "pic":
					if child := pptxScanPicElement(sc, partPath); child != nil {
						el.children = append(el.children, child)
					}
					continue
				case "graphicFrame":
					if child := pptxScanGraphicFrame(sc, partPath); child != nil {
						el.children = append(el.children, child)
					}
					continue
				case "grpSp":
					if child := pptxScanGroupElementDepthWithLimits(sc, partPath, nestDepth+1, lim); child != nil {
						el.children = append(el.children, child)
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
	return el
}

// pptxCollectPlaceholders 递归检索图形树及组合节点内的全部占位符模板并映射到页面坐标系
// 入参: elems 原始元素指针切片, out 接收占位符模板的切片指针
func pptxCollectPlaceholders(elems []*pptxRawElement, out *[]*pptxRawElement) {
	pptxCollectPlaceholdersInGroupWithLimits(elems, nil, out, 0, nil)
}

// pptxCollectPlaceholdersWithLimits 在给定PPTX限额下递归检索图形树及组合节点内的全部占位符模板
// 入参: elems 原始元素指针切片, out 接收占位符模板的切片指针, lim PPTX限额控制对象
func pptxCollectPlaceholdersWithLimits(elems []*pptxRawElement, out *[]*pptxRawElement, lim *pptxParseLimits) {
	pptxCollectPlaceholdersInGroupWithLimits(elems, nil, out, 0, lim)
}

// pptxCollectPlaceholdersInGroupWithLimits 在给定PPTX限额与父组合坐标系下递归收集占位符模板
// 入参: elems 原始元素指针切片, parentGrp 父组合变换信息，顶级调用传nil, out 接收占位符模板的切片指针, depth 当前递归深度, lim PPTX限额控制对象
func pptxCollectPlaceholdersInGroupWithLimits(elems []*pptxRawElement, parentGrp *dmlTransform, out *[]*pptxRawElement, depth int, lim *pptxParseLimits) {
	if pptxLimitsGroupDepthExceeded(lim, depth, "parse") {
		return
	}
	mapTransform := func(xf dmlTransform, parent *dmlTransform) dmlTransform {
		if parent == nil || parent.W <= 0 || parent.H <= 0 || parent.ChW <= 0 || parent.ChH <= 0 {
			return xf
		}
		sx := parent.W / parent.ChW
		sy := parent.H / parent.ChH
		outXF := xf
		outXF.X = parent.X + (xf.X-parent.ChX)*sx
		outXF.Y = parent.Y + (xf.Y-parent.ChY)*sy
		outXF.W = xf.W * sx
		outXF.H = xf.H * sy
		return outXF
	}
	for _, el := range elems {
		if el == nil {
			continue
		}
		if el.hasPH {
			if parentGrp != nil && parentGrp.W > 0 && parentGrp.H > 0 && parentGrp.ChW > 0 && parentGrp.ChH > 0 && (el.xfrm.hasOff || el.xfrm.hasExt) {
				cp := *el
				mapped := mapTransform(cp.xfrm.xf, parentGrp)
				if cp.xfrm.hasOff {
					cp.xfrm.xf.X = mapped.X
					cp.xfrm.xf.Y = mapped.Y
				}
				if cp.xfrm.hasExt {
					cp.xfrm.xf.W = mapped.W
					cp.xfrm.xf.H = mapped.H
				}
				cp.shapeProps.Transform = cp.xfrm.xf
				*out = append(*out, &cp)
			} else {
				*out = append(*out, el)
			}
		}
		if len(el.children) > 0 {
			grpXF := parentGrp
			if el.kind == "group" && el.shapeProps.HasTransform {
				xf := mapTransform(el.shapeProps.Transform, parentGrp)
				grpXF = &xf
			}
			pptxCollectPlaceholdersInGroupWithLimits(el.children, grpXF, out, depth+1, lim)
		}
	}
}

// pptxParseMasterXMLWithLimits 在给定PPTX限额下解析slideMaster*.xml母版配色映射、背景、文本样式、占位符与时间轴
// 入参: data slideMaster XML字节, partPath 母版部件路径, lim PPTX限额控制对象
// 返回: *pptxMaster 解析后的母版数据指针
func pptxParseMasterXMLWithLimits(data []byte, partPath string, lim *pptxParseLimits) *pptxMaster {
	m := &pptxMaster{
		partPath: partPath,
		clrMap:   make(map[string]string, len(pptxDefaultClrMap)),
		rawXML:   bytes.Clone(data),
	}
	for k, v := range pptxDefaultClrMap {
		m.clrMap[k] = v
	}
	if len(data) == 0 {
		return m
	}
	inCSld := false
	cSldDepth := 0
	sc := newXMLScanner(data)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if inCSld && sc.kind == xmlStart {
				cSldDepth++
			}
			switch string(sc.local) {
			case "cSld":
				if nm := sc.attrValue("name"); nm != "" {
					m.name = nm
				}
				if sc.kind == xmlStart {
					inCSld = true
					cSldDepth = 1
				}
			case "clrMap":
				m.clrMap = pptxScanClrMap(sc)
			case "hf":
				m.hf = pptxMergeHFVisibility(m.hf, pptxScanHFVisibility(sc))
			case "bg":
				if sc.kind == xmlStart {
					m.bg = pptxScanBackground(sc, partPath)
					if inCSld {
						cSldDepth--
					}
				}
			case "spTree":
				if sc.kind == xmlStart {
					m.elements = pptxScanShapeTreeWithLimits(sc, partPath, lim)
					if inCSld {
						cSldDepth--
					}
				}
			case "extLst":
				if sc.kind == xmlStart {
					rawExt, gs := pptxScanExtLstPreserving(sc, nil)
					if len(gs) > 0 {
						m.guides = append(m.guides, gs...)
					}
					if inCSld {
						if len(rawExt) > 0 {
							m.cSldExtLstXML = append(m.cSldExtLstXML, rawExt...)
						}
						cSldDepth--
					} else if len(rawExt) > 0 {
						m.extLstXML = append(m.extLstXML, rawExt...)
					}
				}
			case "titleStyle":
				if sc.kind == xmlStart {
					m.titleStyle = pptxScanListStyle(sc)
				}
			case "bodyStyle":
				if sc.kind == xmlStart {
					m.bodyStyle = pptxScanListStyle(sc)
				}
			case "otherStyle":
				if sc.kind == xmlStart {
					m.otherStyle = pptxScanListStyle(sc)
				}
			case "transition":
				m.transition = pptxScanTransition(sc)
			case "AlternateContent":
				if sc.kind == xmlStart && m.transition == nil {
					if tr := pptxScanTransition(sc); tr != nil {
						m.transition = tr
					}
				}
			case "timing":
				if sc.kind == xmlStart {
					_, m.animations, m.timingRoot, m.buildList, _ = pptxScanTimingWithLimits(sc, lim)
				}
			}
		case xmlEnd:
			if inCSld {
				cSldDepth--
				if cSldDepth <= 0 {
					inCSld = false
					cSldDepth = 0
				}
			}
		}
	}
	pptxTagListStylePartPath(&m.titleStyle, partPath)
	pptxTagListStylePartPath(&m.bodyStyle, partPath)
	pptxTagListStylePartPath(&m.otherStyle, partPath)
	pptxTagElementsPartPath(m.elements, partPath)
	pptxCollectPlaceholdersWithLimits(m.elements, &m.placeholders, lim)
	return m
}

// pptxParseLayoutXMLWithLimits 在给定PPTX限额下解析slideLayout*.xml版式背景、占位符与时间轴
// 入参: data slideLayout XML字节, partPath 版式部件路径, lim PPTX限额控制对象
// 返回: *pptxLayout 解析后的版式数据指针
func pptxParseLayoutXMLWithLimits(data []byte, partPath string, lim *pptxParseLimits) *pptxLayout {
	l := &pptxLayout{
		partPath:     partPath,
		showMasterSp: true,
		rawXML:       bytes.Clone(data),
	}
	if len(data) == 0 {
		return l
	}
	inCSld := false
	cSldDepth := 0
	sc := newXMLScanner(data)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if inCSld && sc.kind == xmlStart {
				cSldDepth++
			}
			switch string(sc.local) {
			case "sldLayout":
				if v, ok := sc.attrString("showMasterSp"); ok {
					l.showMasterSp = parseXMLBoolAttr(v)
					l.hasShowMasterSp = true
				}
				if v, ok := sc.attrString("showMasterPhAnim"); ok {
					b := parseXMLBoolAttr(v)
					l.showMasterPhAnim = &b
				}
				if v, ok := sc.attrString("userDrawn"); ok {
					b := parseXMLBoolAttr(v)
					l.userDrawn = &b
				}
				if mn := sc.attrValue("matchingName"); mn != "" {
					l.matchingName = mn
				}
				if tp := sc.attrValue("type"); tp != "" {
					l.layoutType = tp
				}
			case "cSld":
				if nm := sc.attrValue("name"); nm != "" {
					l.name = nm
				}
				if sc.kind == xmlStart {
					inCSld = true
					cSldDepth = 1
				}
			case "hf":
				l.hf = pptxMergeHFVisibility(l.hf, pptxScanHFVisibility(sc))
			case "clrMapOvr":
				if sc.kind == xmlStart {
					l.clrOvr, l.hasClrOvr, l.resetClrMap = pptxScanClrMapOvr(sc)
				}
			case "bg":
				if sc.kind == xmlStart {
					l.bg = pptxScanBackground(sc, partPath)
					if inCSld {
						cSldDepth--
					}
				}
			case "spTree":
				if sc.kind == xmlStart {
					l.elements = pptxScanShapeTreeWithLimits(sc, partPath, lim)
					if inCSld {
						cSldDepth--
					}
				}
			case "extLst":
				if sc.kind == xmlStart {
					rawExt, gs := pptxScanExtLstPreserving(sc, nil)
					if len(gs) > 0 {
						l.guides = append(l.guides, gs...)
					}
					if inCSld {
						if len(rawExt) > 0 {
							l.cSldExtLstXML = append(l.cSldExtLstXML, rawExt...)
						}
						cSldDepth--
					} else if len(rawExt) > 0 {
						l.extLstXML = append(l.extLstXML, rawExt...)
					}
				}
			case "transition":
				l.transition = pptxScanTransition(sc)
			case "AlternateContent":
				if sc.kind == xmlStart && l.transition == nil {
					if tr := pptxScanTransition(sc); tr != nil {
						l.transition = tr
					}
				}
			case "timing":
				if sc.kind == xmlStart {
					_, l.animations, l.timingRoot, l.buildList, _ = pptxScanTimingWithLimits(sc, lim)
				}
			}
		case xmlEnd:
			if inCSld {
				cSldDepth--
				if cSldDepth <= 0 {
					inCSld = false
					cSldDepth = 0
				}
			}
		}
	}
	pptxTagElementsPartPath(l.elements, partPath)
	pptxCollectPlaceholdersWithLimits(l.elements, &l.placeholders, lim)
	return l
}

// pptxParseNotesContent 从notesSlide*.xml解析演讲者备注纯文本与富文本段落列表
// 入参: pkg 已打开的OPC容器包, data notesSlide XML字节, partPath 备注部件路径, slideNum 真实幻灯片页码(允许0), ts 生效主题样式集合, clrMap 颜色映射表
// 返回: string 备注纯文本, []SlideParagraph 备注富文本段落列表
func pptxParseNotesContent(pkg *opcPackage, data []byte, partPath string, slideNum int, ts *pptxThemeStyle, clrMap map[string]string) (string, []SlideParagraph) {
	return pptxParseNotesContentWithChain(pkg, data, partPath, slideNum, ts, clrMap, nil)
}

// pptxParseNotesContentWithChain 按备注母版notesStyle与占位符列表样式链从notesSlide*.xml解析备注纯文本与富文本段落
// 入参: pkg 已打开的OPC容器包, data notesSlide XML字节, partPath 备注部件路径, slideNum 真实幻灯片页码(允许0), ts 生效主题样式集合, clrMap 颜色映射表, baseChain 备注母版前置列表样式继承链
// 返回: string 备注纯文本, []SlideParagraph 备注富文本段落列表
func pptxParseNotesContentWithChain(pkg *opcPackage, data []byte, partPath string, slideNum int, ts *pptxThemeStyle, clrMap map[string]string, baseChain []pptxListStyle) (string, []SlideParagraph) {
	if len(data) == 0 {
		return "", nil
	}
	if slideNum < 0 {
		slideNum = 1
	}
	var elems []*pptxRawElement
	notesLim := resolvePPTXLimits(pkg, nil, partPath)
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart && sc.isLocal("spTree") {
			elems = pptxScanShapeTreeWithLimits(sc, partPath, notesLim)
			break
		}
	}
	var bodyElems []*pptxRawElement
	var fallbackElems []*pptxRawElement
	for _, el := range elems {
		if el == nil || el.hidden || len(el.paras) == 0 {
			continue
		}
		if el.phType == "sldImg" || el.phType == "sldNum" || el.phType == "hdr" || el.phType == "ftr" || el.phType == "dt" {
			continue
		}
		if el.phType == "body" {
			bodyElems = append(bodyElems, el)
		} else {
			fallbackElems = append(fallbackElems, el)
		}
	}
	chosen := bodyElems
	if len(chosen) == 0 {
		chosen = fallbackElems
	}
	var allParas []SlideParagraph
	var plainParts []string
	for _, el := range chosen {
		chain := make([]pptxListStyle, 0, len(baseChain)+1)
		chain = append(chain, baseChain...)
		chain = append(chain, el.lstStyle)
		resolved := pptxResolveParagraphs(pkg, partPath, slideNum, el.paras, chain, el.styleRef, "body", ts, clrMap, nil, nil)
		txt := strings.TrimSpace(pptxParagraphsPlainText(resolved))
		if txt == "" {
			continue
		}
		plainParts = append(plainParts, txt)
		allParas = append(allParas, resolved...)
	}
	return strings.Join(plainParts, "\n"), allParas
}

// pptxParseLegacyCommentAuthors 解析ppt/commentAuthors.xml传统批注作者表
// 入参: data commentAuthors.xml字节
// 返回: map[string][2]string 作者ID到姓名与缩写的映射表
func pptxParseLegacyCommentAuthors(data []byte) map[string][2]string {
	authors := make(map[string][2]string)
	if len(data) == 0 {
		return authors
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("cmAuthor") {
			id := sc.attrValue("id")
			if id != "" {
				authors[id] = [2]string{sc.attrValue("name"), sc.attrValue("initials")}
			}
		}
	}
	return authors
}

// pptxParseLegacyComments 解析ppt/comments/comment*.xml传统幻灯片批注列表
// 入参: data 传统批注XML字节, authors 作者ID到姓名与缩写的映射表
// 返回: []SlideComment 解析后的传统批注列表
func pptxParseLegacyComments(data []byte, authors map[string][2]string) []SlideComment {
	if len(data) == 0 {
		return nil
	}
	var out []SlideComment
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart && sc.isLocal("cm") {
			aid := sc.attrValue("authorId")
			c := SlideComment{
				ID:       sc.attrValue("idx"),
				AuthorID: aid,
				Date:     sc.attrValue("dt"),
			}
			if info, ok := authors[aid]; ok {
				c.Author = info[0]
				c.Initials = info[1]
			}
			depth := 1
			for depth > 0 && sc.next() {
				switch sc.kind {
				case xmlStart, xmlSelfClose:
					if depth == 1 {
						switch string(sc.local) {
						case "pos":
							if x, ok := parseFloatBytes(attrOrEmpty(sc, "x")); ok {
								c.Position.X = x / 8.0
							}
							if y, ok := parseFloatBytes(attrOrEmpty(sc, "y")); ok {
								c.Position.Y = y / 8.0
							}
						case "text":
							if sc.kind == xmlStart {
								c.Text = sc.readElementText()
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
			out = append(out, c)
		}
	}
	return out
}

// pptxParseModernAuthors 解析ppt/authors.xml Office 365现代批注作者完整元数据表
// 入参: data authors.xml字节
// 返回: map[string]pptxModernAuthorInfo 作者GUID到姓名、缩写、UserID与ProviderID的映射表
func pptxParseModernAuthors(data []byte) map[string]pptxModernAuthorInfo {
	authors := make(map[string]pptxModernAuthorInfo)
	if len(data) == 0 {
		return authors
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("author") {
			id := sc.attrValue("id")
			if id != "" {
				authors[id] = pptxModernAuthorInfo{
					name:       sc.attrValue("name"),
					initials:   sc.attrValue("initials"),
					userID:     sc.attrValue("userId"),
					providerID: sc.attrValue("providerId"),
				}
			}
		}
	}
	return authors
}

// pptxCommentAnchorSignature 计算现代批注结构化锚点签名以判定外部是否修改锚点
// 入参: c 批注模型
// 返回: string 锚点签名字符串
func pptxCommentAnchorSignature(c SlideComment) string {
	var sb strings.Builder
	sb.WriteString(strconv.FormatUint(uint64(c.AnchorShapeID), 10))
	sb.WriteByte('|')
	if c.HasTextAnchor {
		sb.WriteByte('T')
		sb.WriteString(strconv.Itoa(c.AnchorTextStart))
		sb.WriteByte(':')
		sb.WriteString(strconv.Itoa(c.AnchorTextLen))
	}
	sb.WriteByte('|')
	if c.HasTableAnchor {
		sb.WriteByte('C')
		sb.WriteString(strconv.Itoa(c.AnchorTableRow))
		sb.WriteByte(':')
		sb.WriteString(strconv.Itoa(c.AnchorTableCol))
	}
	sb.WriteByte('|')
	sb.WriteString(c.CreationID)
	return sb.String()
}

// pptxCommentParasSignature 计算批注富文本段落的紧凑签名用于识别外部是否修改了Text或Paragraphs
// 入参: paras 批注段落列表
// 返回: string 段落签名字符串
func pptxCommentParasSignature(paras []SlideParagraph) string {
	if len(paras) == 0 {
		return ""
	}
	var sb strings.Builder
	for pi, p := range paras {
		if pi > 0 {
			sb.WriteByte('\n')
		}
		for _, r := range p.Runs {
			sb.WriteString(r.Text)
			sb.WriteByte('\x1f')
			sb.WriteString(r.FieldType)
			sb.WriteByte('\x1f')
			sb.WriteString(r.FieldID)
			sb.WriteByte('\x1f')
			sb.WriteString(r.FontFamily)
			sb.WriteByte('\x1f')
			sb.WriteString(strconv.FormatFloat(r.FontSize, 'f', 2, 64))
			sb.WriteByte('\x1f')
			if r.Bold {
				sb.WriteByte('1')
			} else {
				sb.WriteByte('0')
			}
			if r.Italic {
				sb.WriteByte('1')
			} else {
				sb.WriteByte('0')
			}
			if r.Underline {
				sb.WriteByte('1')
			} else {
				sb.WriteByte('0')
			}
			if r.Strikeout {
				sb.WriteByte('1')
			} else {
				sb.WriteByte('0')
			}
			sb.WriteString(formatHexRGB(r.Color))
			sb.WriteByte('\x1e')
		}
	}
	return sb.String()
}

// pptxParseModernComments 解析Office 365现代线程批注(p188:cmLst)及其嵌套回复、作者元数据、CreationID与文本/表格锚点
// 入参: data 现代批注XML字节, authors 作者GUID到完整元数据的映射表
// 返回: []SlideComment 解析后的现代线程批注列表
func pptxParseModernComments(data []byte, authors map[string]pptxModernAuthorInfo) []SlideComment {
	if len(data) == 0 {
		return nil
	}
	var out []SlideComment
	var rootNS map[string]string
	modernRootSkip := map[string]bool{"a": true, "r": true, "p188": true}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart && sc.isLocal("cmLst") && rootNS == nil {
			rootNS = pptxScanRootNS(sc)
			continue
		}
		if sc.kind == xmlStart && sc.isLocal("cm") {
			aid := sc.attrValue("authorId")
			c := SlideComment{
				ID:       sc.attrValue("id"),
				AuthorID: aid,
				Date:     sc.attrValue("created"),
				Status:   sc.attrValue("status"),
				ParentID: sc.attrValue("parentCmId"),
				Threaded: true,
			}
			if info, ok := authors[aid]; ok {
				c.Author = info.name
				c.Initials = info.initials
				c.UserID = info.userID
				c.ProviderID = info.providerID
			}
			depth := 1
			for depth > 0 && sc.next() {
				switch sc.kind {
				case xmlStart, xmlSelfClose:
					loc := string(sc.local)
					if depth == 1 && (loc == "txMkLst" || loc == "tcMkLst" || loc == "spMkLst" || loc == "sldMkLst") {
						rawAnc := pptxInjectMissingRootNS(bytes.Clone(sc.captureElementXML()), rootNS, modernRootSkip)
						c.rawAnchorXML = rawAnc
						aSc := newXMLScanner(rawAnc)
						for aSc.next() {
							if aSc.kind != xmlStart && aSc.kind != xmlSelfClose {
								continue
							}
							switch string(aSc.local) {
							case "sldMk":
								if cid := aSc.attrValue("cId"); cid != "" {
									c.CreationID = cid
								}
							case "spMk":
								if sid := pptxParseShapeID(aSc.attrValue("id")); sid > 0 {
									c.AnchorShapeID = sid
								}
							case "txMk":
								c.HasTextAnchor = true
								if cp, ok := parseIntBytes(attrOrEmpty(aSc, "cp")); ok && cp >= 0 {
									c.AnchorTextStart = int(cp)
								}
								if ln, ok := parseIntBytes(attrOrEmpty(aSc, "len")); ok && ln >= 0 {
									c.AnchorTextLen = int(ln)
								}
							case "tcMk":
								c.HasTableAnchor = true
								if rv, ok := parseIntBytes(attrOrEmpty(aSc, "row")); ok && rv >= 0 {
									c.AnchorTableRow = int(rv)
								}
								if cv, ok := parseIntBytes(attrOrEmpty(aSc, "col")); ok && cv >= 0 {
									c.AnchorTableCol = int(cv)
								}
							}
						}
						continue
					} else if depth == 1 && loc == "pos" {
						if x, ok := parseFloatBytes(attrOrEmpty(sc, "x")); ok {
							c.Position.X = emuToPt(x)
						}
						if y, ok := parseFloatBytes(attrOrEmpty(sc, "y")); ok {
							c.Position.Y = emuToPt(y)
						}
					} else if loc == "spMk" {
						if sid := pptxParseShapeID(sc.attrValue("id")); sid > 0 {
							c.AnchorShapeID = sid
						}
					} else if depth == 1 && loc == "txBody" && sc.kind == xmlStart {
						c.Text, c.Paragraphs, c.Mentions = pptxScanModernCommentRich(sc)
						c.origTextSnap = c.Text
						c.origParasSnap = pptxCommentParasSignature(c.Paragraphs)
						continue
					} else if loc == "reply" && sc.kind == xmlStart {
						raid := sc.attrValue("authorId")
						rep := SlideComment{
							ID:       sc.attrValue("id"),
							AuthorID: raid,
							Date:     sc.attrValue("created"),
							Status:   sc.attrValue("status"),
							ParentID: c.ID,
							Threaded: true,
						}
						if info, ok := authors[raid]; ok {
							rep.Author = info.name
							rep.Initials = info.initials
							rep.UserID = info.userID
							rep.ProviderID = info.providerID
						}
						rDepth := 1
						for rDepth > 0 && sc.next() {
							switch sc.kind {
							case xmlStart, xmlSelfClose:
								if sc.isLocal("txBody") && sc.kind == xmlStart {
									rep.Text, rep.Paragraphs, rep.Mentions = pptxScanModernCommentRich(sc)
									rep.origTextSnap = rep.Text
									rep.origParasSnap = pptxCommentParasSignature(rep.Paragraphs)
									continue
								}
								if sc.kind == xmlStart {
									rDepth++
								}
							case xmlEnd:
								rDepth--
							}
						}
						c.Replies = append(c.Replies, rep)
						continue
					}
					if sc.kind == xmlStart {
						depth++
					}
				case xmlEnd:
					depth--
				}
			}
			c.origAnchorSnap = pptxCommentAnchorSignature(c)
			out = append(out, c)
		}
	}
	return out
}

// pptxScanModernCommentRich 解析p188:txBody中的纯文本、富文本段落与@mention提及列表
// 入参: sc 指向txBody起始标签的XML扫描器
// 返回: string 纯文本内容, []SlideParagraph 富文本段落列表, []SlideCommentMention 提及列表
func pptxScanModernCommentRich(sc *xmlScanner) (string, []SlideParagraph, []SlideCommentMention) {
	_, _, rawParas := pptxScanTextBody(sc)
	if len(rawParas) == 0 {
		return "", nil, nil
	}
	paras := pptxResolveParagraphs(nil, "", 1, rawParas, nil, pptxStyleRef{}, "", nil, nil, nil, nil)
	var mentions []SlideCommentMention
	for _, p := range paras {
		for _, r := range p.Runs {
			if strings.EqualFold(r.FieldType, "mention") || strings.HasPrefix(r.Text, "@") {
				name := strings.TrimPrefix(strings.TrimSpace(r.Text), "@")
				if name != "" {
					mentions = append(mentions, SlideCommentMention{Name: name, UserID: r.FieldID})
				}
			}
		}
	}
	return pptxParagraphsPlainText(paras), paras, mentions
}

// pptxEffectivePHType 返回占位符有效类型（ECMA-376中省略type默认为obj）
// 入参: raw 原始占位符type属性值
// 返回: string 归一化后的占位符类型
func pptxEffectivePHType(raw string) string {
	if raw == "" {
		return "obj"
	}
	return raw
}

// pptxEffectivePHIdx 返回占位符有效索引（ECMA-376中省略idx默认为0）
// 入参: raw 原始占位符idx属性值
// 返回: string 归一化后的占位符索引
func pptxEffectivePHIdx(raw string) string {
	if raw == "" {
		return "0"
	}
	return raw
}

// pptxPlaceholderGroup 将占位符类型归类为页眉页脚、标题或正文内容族用于兼容性校验
// 入参: phType 占位符类型名
// 返回: string 占位符类别标识
func pptxPlaceholderGroup(phType string) string {
	switch phType {
	case "dt", "ftr", "sldNum", "hdr":
		return phType
	case "title", "ctrTitle":
		return "title"
	case "", "body", "obj", "subTitle", "tbl", "chart", "dgm", "media", "clipArt", "pic":
		return "content"
	default:
		return phType
	}
}

// pptxInferHFTypeFromFields 根据无类型占位符内包含的动态域类型推断页眉页脚/日期/页码占位符类型
// 入参: el 待检查原始元素指针
// 返回: string 推断出的HF占位符类型(sldNum/dt/ftr/hdr)，非HF返回空字符串
func pptxInferHFTypeFromFields(el *pptxRawElement) string {
	if el == nil {
		return ""
	}
	for _, p := range el.paras {
		for _, r := range p.runs {
			if !r.isField {
				continue
			}
			ft := strings.ToLower(strings.TrimSpace(r.fldType))
			switch {
			case ft == "slidenum":
				return "sldNum"
			case strings.HasPrefix(ft, "datetime"):
				return "dt"
			case ft == "footer":
				return "ftr"
			case ft == "header":
				return "hdr"
			}
		}
	}
	return ""
}

// pptxInferDirectHFTypeFromFields 根据内存无类型占位符元素内包含的动态域推断HF占位符类型
// 入参: el 待检查幻灯片元素
// 返回: string 推断出的HF占位符类型(sldNum/dt/ftr/hdr)，非HF返回空字符串
func pptxInferDirectHFTypeFromFields(el SlideElement) string {
	for _, p := range el.Paragraphs {
		for _, r := range p.Runs {
			ft := strings.ToLower(strings.TrimSpace(r.FieldType))
			switch {
			case ft == "slidenum":
				return "sldNum"
			case strings.HasPrefix(ft, "datetime"):
				return "dt"
			case ft == "footer":
				return "ftr"
			case ft == "header":
				return "hdr"
			}
		}
	}
	return ""
}

// pptxPlaceholderTypeCompatible 判断请求占位符类型与候选占位符类型是否兼容（严禁正文内容类与页眉页脚日期页码类错配）
// 入参: reqRaw 请求占位符原始type属性, candRaw 候选占位符原始type属性, allowEmptyReqInherit 省略type且显式指定idx时是否允许继承候选type
// 返回: bool 两者类型是否兼容
func pptxPlaceholderTypeCompatible(reqRaw, candRaw string, allowEmptyReqInherit bool) bool {
	if reqRaw == "" {
		if pptxIsHFPlaceholder(candRaw) {
			return false
		}
		if allowEmptyReqInherit {
			return true
		}
		return pptxPlaceholderGroup(candRaw) == "content"
	}
	if pptxIsHFPlaceholder(reqRaw) || pptxIsHFPlaceholder(candRaw) {
		return reqRaw == candRaw
	}
	return pptxPlaceholderGroup(reqRaw) == pptxPlaceholderGroup(candRaw)
}

// pptxMatchPlaceholderTier 按ECMA-376优先级与类型兼容规则在模板占位符池中匹配占位符并返回匹配层级(1最精确)
// 入参: pool 候选占位符模板切片, phType 请求占位符类型, phIdx 请求占位符索引
// 返回: *pptxRawElement 匹配的占位符元素，未命中返回nil, int 匹配精确度层级(越小越精确)
func pptxMatchPlaceholderTier(pool []*pptxRawElement, phType, phIdx string) (*pptxRawElement, int) {
	if len(pool) == 0 {
		return nil, 99
	}
	targetType := pptxEffectivePHType(phType)
	if phIdx != "" {
		if phType != "" {
			for _, cand := range pool {
				if cand.phIdx == phIdx && pptxEffectivePHType(cand.phType) == targetType {
					return cand, 1
				}
			}
		}
		for _, cand := range pool {
			if cand.phIdx == phIdx && pptxPlaceholderTypeCompatible(phType, cand.phType, true) {
				return cand, 1
			}
		}
		if phIdx == "0" {
			for _, cand := range pool {
				if pptxEffectivePHIdx(cand.phIdx) == "0" && pptxPlaceholderTypeCompatible(phType, cand.phType, false) {
					return cand, 1
				}
			}
		}
	} else {
		for _, cand := range pool {
			if pptxEffectivePHIdx(cand.phIdx) == "0" && pptxEffectivePHType(cand.phType) == targetType {
				return cand, 1
			}
		}
	}
	for _, cand := range pool {
		if pptxEffectivePHType(cand.phType) == targetType {
			return cand, 2
		}
	}
	if targetType == "ctrTitle" {
		for _, cand := range pool {
			if cand.phType == "title" {
				return cand, 2
			}
		}
	}
	switch targetType {
	case "pic", "tbl", "chart", "dgm", "clipArt", "media", "body", "subTitle":
		for _, cand := range pool {
			if cand.phType == "obj" || cand.phType == "" {
				return cand, 3
			}
		}
	}
	switch targetType {
	case "pic", "tbl", "chart", "dgm", "clipArt", "media", "subTitle", "obj":
		for _, cand := range pool {
			if cand.phType == "body" {
				return cand, 4
			}
		}
	}
	return nil, 99
}

// pptxMergeTransform 字段级合并DrawingML变换（子层仅含rot/flip时保留父层off/ext）
// 入参: base 父层基础变换规格, ovr 子层覆盖变换规格
// 返回: pptxTransformSpec 合并后的变换规格
func pptxMergeTransform(base, ovr pptxTransformSpec) pptxTransformSpec {
	out := base
	if ovr.hasOff {
		out.hasOff = true
		out.xf.X = ovr.xf.X
		out.xf.Y = ovr.xf.Y
	}
	if ovr.hasExt {
		out.hasExt = true
		out.xf.W = ovr.xf.W
		out.xf.H = ovr.xf.H
	}
	if ovr.hasRot {
		out.hasRot = true
		out.xf.Rot = ovr.xf.Rot
	}
	if ovr.hasFlipH {
		out.hasFlipH = true
		out.xf.FlipH = ovr.xf.FlipH
	}
	if ovr.hasFlipV {
		out.hasFlipV = true
		out.xf.FlipV = ovr.xf.FlipV
	}
	if ovr.xf.HasChOff {
		out.xf.HasChOff = true
		out.xf.ChX = ovr.xf.ChX
		out.xf.ChY = ovr.xf.ChY
		out.xf.ChW = ovr.xf.ChW
		out.xf.ChH = ovr.xf.ChH
	}
	return out
}

// pptxMergeShapeProps 将子元素spPr与继承链基准spPr按字段级规则合并
// 入参: base 基准图形属性, baseXF 基准变换规格, ovr 覆盖图形属性, ovrXF 覆盖变换规格, ovrHasEffLst 覆盖层是否显式声明effectLst
// 返回: dmlShapeProps 合并后的图形属性, pptxTransformSpec 合并后的变换规格
func pptxMergeShapeProps(base dmlShapeProps, baseXF pptxTransformSpec, ovr dmlShapeProps, ovrXF pptxTransformSpec, ovrHasEffLst bool) (dmlShapeProps, pptxTransformSpec) {
	out := base
	outXF := pptxMergeTransform(baseXF, ovrXF)
	if outXF.hasOff || outXF.hasExt || outXF.hasRot || outXF.hasFlipH || outXF.hasFlipV || outXF.xf.HasChOff {
		out.HasTransform = true
		out.Transform = outXF.xf
	}
	if ovr.CustomGeom != nil {
		out.CustomGeom = ovr.CustomGeom
		out.PresetGeom = ""
	} else if ovr.PresetGeom != "" {
		out.PresetGeom = ovr.PresetGeom
		out.AdjustValues = ovr.AdjustValues
		out.CustomGeom = nil
	}
	if ovr.Fill.Kind != dmlFillInherit {
		out.Fill = ovr.Fill
	}
	if ovr.BlipSVGRID != "" {
		out.BlipSVGRID = ovr.BlipSVGRID
	}
	if ovr.Stroke.HasLine {
		out.Stroke = ovr.Stroke
	}
	if ovrHasEffLst || pptxHasDMLEffects(ovr.Effects) {
		out.Effects = ovr.Effects
	}
	if ovr.Scene3D.Has {
		out.Scene3D = ovr.Scene3D
	}
	if ovr.Shape3D.Has {
		out.Shape3D = ovr.Shape3D
	}
	return out, outXF
}

// pptxMergeStyleRef 按fillRef/lnRef/effectRef/fontRef四字段独立合并p:style引用
// 入参: base 基准主题样式引用, ovr 覆盖主题样式引用
// 返回: pptxStyleRef 合并后的主题样式引用
func pptxMergeStyleRef(base, ovr pptxStyleRef) pptxStyleRef {
	out := base
	if ovr.hasFill {
		out.hasFill = true
		out.fillIdx = ovr.fillIdx
		out.fillColor = ovr.fillColor
	}
	if ovr.hasLine {
		out.hasLine = true
		out.lineIdx = ovr.lineIdx
		out.lineColor = ovr.lineColor
	}
	if ovr.hasEffect {
		out.hasEffect = true
		out.effectIdx = ovr.effectIdx
		out.effectColor = ovr.effectColor
	}
	if ovr.hasFont {
		out.hasFont = true
		out.fontIdx = ovr.fontIdx
		out.fontColor = ovr.fontColor
	}
	return out
}

// pptxMergeBodyProps 合并文本框体边距、对齐、折行、竖排、旋转、分栏与自动缩放属性
// 入参: base 基准文本框属性, ovr 覆盖文本框属性
// 返回: pptxBodyProps 合并后的文本框属性
func pptxMergeBodyProps(base, ovr pptxBodyProps) pptxBodyProps {
	out := base
	if ovr.hasLeft {
		out.hasLeft = true
		out.padLeft = ovr.padLeft
	}
	if ovr.hasTop {
		out.hasTop = true
		out.padTop = ovr.padTop
	}
	if ovr.hasRight {
		out.hasRight = true
		out.padRight = ovr.padRight
	}
	if ovr.hasBottom {
		out.hasBottom = true
		out.padBottom = ovr.padBottom
	}
	if ovr.vAlign != "" {
		out.vAlign = ovr.vAlign
	}
	if ovr.hasWrap {
		out.hasWrap = true
		out.wrap = ovr.wrap
	}
	if ovr.hasVert {
		out.hasVert = true
		out.vert = ovr.vert
	}
	if ovr.hasRot {
		out.hasRot = true
		out.rot = ovr.rot
	}
	if ovr.hasAnchorCtr {
		out.hasAnchorCtr = true
		out.anchorCtr = ovr.anchorCtr
	}
	if ovr.hasNumCol {
		out.hasNumCol = true
		out.numCol = ovr.numCol
	}
	if ovr.hasSpcCol {
		out.hasSpcCol = true
		out.spcCol = ovr.spcCol
	}
	if ovr.hasAutoFit {
		out.hasAutoFit = true
		out.autoFit = ovr.autoFit
		out.hasFontScale = false
		out.fontScale = 1.0
		out.hasLnSpcRed = false
		out.lnSpcRed = 0
	}
	if ovr.hasFontScale && ovr.fontScale > 0 {
		out.hasFontScale = true
		out.fontScale = ovr.fontScale
	}
	if ovr.hasLnSpcRed {
		out.hasLnSpcRed = true
		out.lnSpcRed = ovr.lnSpcRed
	}
	if ovr.hasUpright {
		out.hasUpright = true
		out.upright = ovr.upright
	}
	if ovr.textWarp != "" {
		out.textWarp = ovr.textWarp
		out.textWarpAdj = ovr.textWarpAdj
	}
	if ovr.vertOverflow != "" {
		out.vertOverflow = ovr.vertOverflow
	}
	if ovr.horzOverflow != "" {
		out.horzOverflow = ovr.horzOverflow
	}
	if ovr.hasSpcFirstLast {
		out.hasSpcFirstLast = true
		out.spcFirstLast = ovr.spcFirstLast
	}
	if ovr.hasRTLCol {
		out.hasRTLCol = true
		out.rtlCol = ovr.rtlCol
	}
	if ovr.hasFromWordArt {
		out.hasFromWordArt = true
		out.fromWordArt = ovr.fromWordArt
	}
	if ovr.hasCompatLnSpc {
		out.hasCompatLnSpc = true
		out.compatLnSpc = ovr.compatLnSpc
	}
	if ovr.hasFlatTx {
		out.hasFlatTx = true
		out.flatTxZ = ovr.flatTxZ
	}
	if ovr.hasForceAA {
		out.hasForceAA = true
		out.forceAA = ovr.forceAA
	}
	if ovr.scene3D.Has {
		out.scene3D = ovr.scene3D
	}
	if ovr.shape3D.Has {
		out.shape3D = ovr.shape3D
	}
	return out
}

// pptxMergeRunStyle 合并字符级继承属性（ovr优先覆盖base）
// 入参: base 基准字符样式规格, ovr 覆盖字符样式规格
// 返回: pptxRunStyleSpec 合并后的字符样式规格
func pptxMergeRunStyle(base, ovr pptxRunStyleSpec) pptxRunStyleSpec {
	out := base
	if ovr.hasSize {
		out.hasSize = true
		out.fontSize = ovr.fontSize
	}
	if ovr.hasBold {
		out.hasBold = true
		out.bold = ovr.bold
	}
	if ovr.hasItalic {
		out.hasItalic = true
		out.italic = ovr.italic
	}
	if ovr.hasUnderline {
		out.hasUnderline = true
		out.underline = ovr.underline
		out.underlineStyle = ovr.underlineStyle
	}
	if ovr.hasULn {
		if ovr.uLnFollowTx {
			out.hasULn = true
			out.uLnFollowTx = true
			out.uLn = nil
		} else {
			out.hasULn = true
			out.uLnFollowTx = false
			out.uLn = ovr.uLn
		}
	}
	if ovr.hasUFill {
		if ovr.uFillFollowTx {
			out.hasUFill = true
			out.uFillFollowTx = true
			out.uFill = nil
		} else {
			out.hasUFill = true
			out.uFillFollowTx = false
			out.uFill = ovr.uFill
		}
	}
	if ovr.hasULColor {
		out.hasULColor = true
		out.ulColor = ovr.ulColor
	} else if (ovr.hasULn && ovr.uLnFollowTx) || (ovr.hasUFill && ovr.uFillFollowTx) {
		hasActiveUFill := out.hasUFill && !out.uFillFollowTx && out.uFill != nil && out.uFill.Kind != dmlFillInherit && out.uFill.Kind != dmlFillNone
		hasActiveULn := out.hasULn && !out.uLnFollowTx && out.uLn != nil && !out.uLn.NoFill && out.uLn.Fill.Kind != dmlFillInherit && out.uLn.Fill.Kind != dmlFillNone
		if !hasActiveUFill && !hasActiveULn {
			out.hasULColor = false
			out.ulColor = dmlColorSpec{}
		} else if hasActiveUFill && out.uFill.Kind == dmlFillSolid && out.uFill.Color.Kind != dmlColorNone {
			out.hasULColor = true
			out.ulColor = out.uFill.Color
		} else if hasActiveUFill && len(out.uFill.GradStops) > 0 && out.uFill.GradStops[0].Color.Kind != dmlColorNone {
			out.hasULColor = true
			out.ulColor = out.uFill.GradStops[0].Color
		} else if hasActiveULn && out.uLn.Fill.Kind == dmlFillSolid && out.uLn.Fill.Color.Kind != dmlColorNone {
			out.hasULColor = true
			out.ulColor = out.uLn.Fill.Color
		}
	}
	if ovr.hasRTL {
		out.hasRTL = true
		out.rtl = ovr.rtl
	}
	if ovr.hasStrike {
		out.hasStrike = true
		out.strikeout = ovr.strikeout
		out.doubleStrike = ovr.doubleStrike
	}
	if ovr.hasBaseline {
		out.hasBaseline = true
		out.baseline = ovr.baseline
	}
	if ovr.hasSpacing {
		out.hasSpacing = true
		out.charSpacing = ovr.charSpacing
	}
	if ovr.hasKern {
		out.hasKern = true
		out.kern = ovr.kern
	}
	if ovr.hasNormalizeH {
		out.hasNormalizeH = true
		out.normalizeH = ovr.normalizeH
	}
	if ovr.hasKumimoji {
		out.hasKumimoji = true
		out.kumimoji = ovr.kumimoji
	}
	if ovr.hasNoProof {
		out.hasNoProof = true
		out.noProof = ovr.noProof
	}
	if ovr.hasBookmark {
		out.hasBookmark = true
		out.bookmark = ovr.bookmark
	}
	if ovr.openType != nil {
		out.openType = pptxMergeOpenTypeFeatures(out.openType, ovr.openType)
	}
	if ovr.hasCap {
		out.hasCap = true
		out.cap = ovr.cap
	}
	if ovr.hasFill {
		out.hasFill = true
		out.fill = ovr.fill
		out.fillPartPath = ovr.fillPartPath
	}
	if ovr.hasStroke {
		out.hasStroke = true
		out.stroke = ovr.stroke
	}
	if ovr.hasHighlight {
		out.hasHighlight = true
		out.highlight = ovr.highlight
	}
	if ovr.hasEffects {
		out.hasEffects = true
		out.effects = ovr.effects
	}
	if ovr.latinFont != "" {
		out.latinFont = ovr.latinFont
	}
	if ovr.eaFont != "" {
		out.eaFont = ovr.eaFont
	}
	if ovr.csFont != "" {
		out.csFont = ovr.csFont
	}
	if ovr.symFont != "" {
		out.symFont = ovr.symFont
	}
	if ovr.lang != "" {
		out.lang = ovr.lang
	}
	if ovr.altLang != "" {
		out.altLang = ovr.altLang
	}
	if ovr.linkRID != "" {
		out.linkRID = ovr.linkRID
	}
	if ovr.clickAction.present {
		out.clickAction = ovr.clickAction
	}
	if ovr.hoverAction.present {
		out.hoverAction = ovr.hoverAction
	}
	return out
}

// pptxMergeOpenTypeFeatures 合并两个Run级OpenType高级排版特性配置（ovr优先覆盖base）
// 入参: base 基准特性指针, ovr 覆盖特性指针
// 返回: *OpenTypeFeatures 合并后的独立特性副本指针
func pptxMergeOpenTypeFeatures(base, ovr *OpenTypeFeatures) *OpenTypeFeatures {
	if base == nil && ovr == nil {
		return nil
	}
	var out OpenTypeFeatures
	if base != nil {
		out = *base
		if base.ContextualAlts != nil {
			v := *base.ContextualAlts
			out.ContextualAlts = &v
		}
	}
	if ovr != nil {
		if ovr.KernThreshold > 0 {
			out.KernThreshold = ovr.KernThreshold
		}
		if ovr.Ligatures != "" {
			out.Ligatures = ovr.Ligatures
		}
		if ovr.NumForm != "" {
			out.NumForm = ovr.NumForm
		}
		if ovr.NumSpacing != "" {
			out.NumSpacing = ovr.NumSpacing
		}
		if ovr.StylisticSetMask != 0 {
			out.StylisticSetMask |= ovr.StylisticSetMask
		}
		if ovr.ContextualAlts != nil {
			v := *ovr.ContextualAlts
			out.ContextualAlts = &v
		}
		if ovr.SmallCaps {
			out.SmallCaps = true
		}
	}
	return &out
}

// pptxResolveRunOpenType 结合SlideRun的Kern阈值与OpenType特性构造用于塑形与渲染的有效OpenTypeFeatures
// 入参: r 文本片段模型
// 返回: *OpenTypeFeatures 有效OpenType特性配置，全默认禁用时返回nil
func pptxResolveRunOpenType(r SlideRun) *OpenTypeFeatures {
	if r.OpenType == nil && r.Kern <= 0 {
		return nil
	}
	var out OpenTypeFeatures
	if r.OpenType != nil {
		out = *r.OpenType
		if r.OpenType.ContextualAlts != nil {
			v := *r.OpenType.ContextualAlts
			out.ContextualAlts = &v
		}
	}
	if r.Kern > 0 {
		out.KernThreshold = r.Kern
	} else if r.hasExplicitKrn {
		out.KernThreshold = 0
	}
	return &out
}

// pptxMergeBulletSpec 合并项目符号字体、颜色、字号与图片样式
// 入参: base 基准项目符号规格, ovr 覆盖项目符号规格
// 返回: pptxBulletSpec 合并后的项目符号规格
func pptxMergeBulletSpec(base, ovr pptxBulletSpec) pptxBulletSpec {
	out := base
	if ovr.hasFont {
		out.hasFont = true
		out.fontFollowTx = ovr.fontFollowTx
		out.font = ovr.font
	}
	if ovr.hasColor {
		out.hasColor = true
		out.clrFollowTx = ovr.clrFollowTx
		out.color = ovr.color
	}
	if ovr.sizeFollowTx {
		out.sizeFollowTx = true
		out.hasSizePct = false
		out.hasSizePts = false
	} else if ovr.hasSizePct {
		out.hasSizePct = true
		out.sizePct = ovr.sizePct
		out.hasSizePts = false
		out.sizeFollowTx = false
	} else if ovr.hasSizePts {
		out.hasSizePts = true
		out.sizePts = ovr.sizePts
		out.hasSizePct = false
		out.sizeFollowTx = false
	}
	if ovr.hasBlip {
		out.hasBlip = true
		out.blipRID = ovr.blipRID
		out.blipPartPath = ovr.blipPartPath
	}
	return out
}

// pptxMergeLevelStyle 合并段落级继承属性（ovr优先覆盖base）
// 入参: base 基准段落层级样式, ovr 覆盖段落层级样式
// 返回: pptxLevelStyle 合并后的段落层级样式
func pptxMergeLevelStyle(base, ovr pptxLevelStyle) pptxLevelStyle {
	out := base
	if ovr.align != "" {
		out.align = ovr.align
	}
	if ovr.fontAlign != "" {
		out.fontAlign = ovr.fontAlign
	}
	if ovr.hasSpaceBefore {
		out.hasSpaceBefore = true
		out.spaceBefore = ovr.spaceBefore
		out.spaceBeforePct = ovr.spaceBeforePct
	}
	if ovr.hasSpaceAfter {
		out.hasSpaceAfter = true
		out.spaceAfter = ovr.spaceAfter
		out.spaceAfterPct = ovr.spaceAfterPct
	}
	if ovr.hasLineSpacing {
		out.hasLineSpacing = true
		out.lineSpacing = ovr.lineSpacing
		out.lineSpacingPts = ovr.lineSpacingPts
	}
	if ovr.hasIndentLeft {
		out.hasIndentLeft = true
		out.indentLeft = ovr.indentLeft
	}
	if ovr.hasIndentRight {
		out.hasIndentRight = true
		out.indentRight = ovr.indentRight
	}
	if ovr.hasFirstLine {
		out.hasFirstLine = true
		out.firstLine = ovr.firstLine
	}
	if ovr.hasDefTabSize {
		out.hasDefTabSize = true
		out.defTabSize = ovr.defTabSize
	}
	if ovr.hasTabStops {
		out.hasTabStops = true
		out.tabStops = ovr.tabStops
	}
	if ovr.hasRTL {
		out.hasRTL = true
		out.rtl = ovr.rtl
	}
	if ovr.hasEALnBrk {
		out.hasEALnBrk = true
		out.eaLnBrk = ovr.eaLnBrk
	}
	if ovr.hasLatinLnBrk {
		out.hasLatinLnBrk = true
		out.latinLnBrk = ovr.latinLnBrk
	}
	if ovr.hasHangingPunct {
		out.hasHangingPunct = true
		out.hangingPunct = ovr.hangingPunct
	}
	out.bulletStyle = pptxMergeBulletSpec(out.bulletStyle, ovr.bulletStyle)
	if ovr.bulletNone {
		out.bulletNone = true
		out.bulletChar = ""
		out.bulletAutoType = ""
		out.bulletStyle.hasBlip = false
		out.bulletStyle.blipRID = ""
	} else if ovr.bulletStyle.hasBlip {
		out.bulletNone = false
		out.bulletChar = ""
		out.bulletAutoType = ""
	} else if ovr.bulletChar != "" {
		out.bulletNone = false
		out.bulletChar = ovr.bulletChar
		out.bulletAutoType = ""
		out.bulletStyle.hasBlip = false
	} else if ovr.bulletAutoType != "" {
		out.bulletNone = false
		out.bulletAutoType = ovr.bulletAutoType
		out.bulletStartAt = ovr.bulletStartAt
		out.bulletHasStart = ovr.bulletHasStart
		out.bulletChar = ""
		out.bulletStyle.hasBlip = false
	}
	out.defRun = pptxMergeRunStyle(out.defRun, ovr.defRun)
	return out
}

// pptxLookupLevelStyle 从pptxListStyle提取指定层级的有效样式（含defPPr回退）
// 入参: ls 多级大纲列表样式表, level 0基大纲层级(0-8)
// 返回: pptxLevelStyle 合并defPPr后的层级有效样式
func pptxLookupLevelStyle(ls pptxListStyle, level int) pptxLevelStyle {
	var out pptxLevelStyle
	if ls.def != nil {
		out = *ls.def
	}
	if level >= 0 && level < 9 && ls.levels[level] != nil {
		out = pptxMergeLevelStyle(out, *ls.levels[level])
	}
	return out
}

// pptxHasDMLEffects 判断dmlEffects是否包含任意有效视觉效果
// 入参: eff DrawingML视觉特效结构体
// 返回: bool 是否包含至少一种视觉特效
func pptxHasDMLEffects(eff dmlEffects) bool {
	return eff.OuterShadow.Has || eff.InnerShadow.Has || eff.Glow.Has || eff.SoftEdge.Has || eff.Reflection.Has || eff.Blur.Has || eff.PrstShadow.Has
}

// pptxBindPHColorSpec 将dmlColorSpec中的phClr占位引用独立绑定为指定实体颜色并保留全部修饰链
// 入参: spec 原始颜色规格, phClr 实体占位颜色指针
// 返回: dmlColorSpec 绑定后的颜色规格
func pptxBindPHColorSpec(spec dmlColorSpec, phClr *gfxgo.Color) dmlColorSpec {
	if phClr == nil || spec.Kind != dmlColorScheme || spec.Scheme != "phClr" {
		return spec
	}
	out := dmlColorSpec{Kind: dmlColorSRGB, RGB: *phClr}
	if len(spec.Mods) > 0 {
		out.Mods = make([]dmlColorMod, len(spec.Mods))
		copy(out.Mods, spec.Mods)
	}
	return out
}

// pptxBindPHColorFill 将dmlFill中的所有phClr独立绑定为fillPhColor以消除填充与描边串色
// 入参: fill 原始填充属性, phClr 填充占位颜色指针
// 返回: dmlFill 绑定后的填充属性
func pptxBindPHColorFill(fill dmlFill, phClr *gfxgo.Color) dmlFill {
	if phClr == nil {
		return fill
	}
	out := fill
	out.Color = pptxBindPHColorSpec(fill.Color, phClr)
	out.BgColor = pptxBindPHColorSpec(fill.BgColor, phClr)
	if len(fill.GradStops) > 0 {
		out.GradStops = make([]dmlGradStop, len(fill.GradStops))
		for i, s := range fill.GradStops {
			out.GradStops[i] = dmlGradStop{Pos: s.Pos, Color: pptxBindPHColorSpec(s.Color, phClr)}
		}
	}
	out.BlipEffects.ClrFrom = pptxBindPHColorSpec(fill.BlipEffects.ClrFrom, phClr)
	out.BlipEffects.ClrTo = pptxBindPHColorSpec(fill.BlipEffects.ClrTo, phClr)
	out.BlipEffects.Duotone[0] = pptxBindPHColorSpec(fill.BlipEffects.Duotone[0], phClr)
	out.BlipEffects.Duotone[1] = pptxBindPHColorSpec(fill.BlipEffects.Duotone[1], phClr)
	out.BlipEffects.ClrRepl = pptxBindPHColorSpec(fill.BlipEffects.ClrRepl, phClr)
	if len(fill.BlipEffects.Ops) > 0 {
		ops := make([]dmlBlipEffectOp, len(fill.BlipEffects.Ops))
		for i, op := range fill.BlipEffects.Ops {
			op.ColorFrom = pptxBindPHColorSpec(op.ColorFrom, phClr)
			op.ColorTo = pptxBindPHColorSpec(op.ColorTo, phClr)
			op.Duotone[0] = pptxBindPHColorSpec(op.Duotone[0], phClr)
			op.Duotone[1] = pptxBindPHColorSpec(op.Duotone[1], phClr)
			op.Color = pptxBindPHColorSpec(op.Color, phClr)
			ops[i] = op
		}
		out.BlipEffects.Ops = ops
	}
	return out
}

// pptxBindPHColorStroke 将dmlStroke中的phClr独立绑定为linePhColor
// 入参: st 原始描边属性, phClr 描边占位颜色指针
// 返回: dmlStroke 绑定后的描边属性
func pptxBindPHColorStroke(st dmlStroke, phClr *gfxgo.Color) dmlStroke {
	if phClr == nil {
		return st
	}
	out := st
	out.Fill = pptxBindPHColorFill(st.Fill, phClr)
	if out.Fill.Kind == dmlFillInherit && !out.NoFill {
		out.Fill = dmlFill{Kind: dmlFillSolid, Color: dmlColorSpec{Kind: dmlColorSRGB, RGB: *phClr}}
	}
	return out
}

// pptxBindPHColorEffects 将dmlEffects中的phClr独立绑定为effectPhColor
// 入参: eff 原始视觉特效属性, phClr 特效占位颜色指针
// 返回: dmlEffects 绑定后的视觉特效属性
func pptxBindPHColorEffects(eff dmlEffects, phClr *gfxgo.Color) dmlEffects {
	if phClr == nil {
		return eff
	}
	out := eff
	out.OuterShadow.Color = pptxBindPHColorSpec(eff.OuterShadow.Color, phClr)
	out.InnerShadow.Color = pptxBindPHColorSpec(eff.InnerShadow.Color, phClr)
	out.Glow.Color = pptxBindPHColorSpec(eff.Glow.Color, phClr)
	out.PrstShadow.Color = pptxBindPHColorSpec(eff.PrstShadow.Color, phClr)
	return out
}

// pptxBindPHColorShape3D 将dmlShape3D中的phClr独立绑定为effectPhColor
// 入参: sp3 原始三维形状属性, phClr 特效占位颜色指针
// 返回: dmlShape3D 绑定后的三维形状属性
func pptxBindPHColorShape3D(sp3 dmlShape3D, phClr *gfxgo.Color) dmlShape3D {
	if phClr == nil || !sp3.Has {
		return sp3
	}
	out := sp3
	out.ExtrusionClr = pptxBindPHColorSpec(sp3.ExtrusionClr, phClr)
	out.ContourClr = pptxBindPHColorSpec(sp3.ContourClr, phClr)
	return out
}

// pptxMergeStrokeWithBase 将spPr显式<a:ln>与主题lnRef对应基准描边执行字段级补全合并
// 入参: base 主题lnRef基准描边, ovr 图形显式描边
// 返回: dmlStroke 字段级合并后的描边样式
func pptxMergeStrokeWithBase(base, ovr dmlStroke) dmlStroke {
	out := base
	out.HasLine = true
	if ovr.NoFill {
		out.NoFill = true
		out.Fill = dmlFill{Kind: dmlFillNone}
		return out
	}
	out.NoFill = false
	if ovr.HasWidth {
		out.HasWidth = true
		out.Width = ovr.Width
	}
	if ovr.Fill.Kind != dmlFillInherit {
		out.Fill = ovr.Fill
	}
	if ovr.HasCap {
		out.HasCap = true
		out.Cap = ovr.Cap
	}
	if ovr.HasJoin {
		out.HasJoin = true
		out.Join = ovr.Join
		if ovr.MiterLim > 0 {
			out.MiterLim = ovr.MiterLim
		}
	}
	if ovr.Compound != "" {
		out.Compound = ovr.Compound
	}
	if ovr.Align != "" {
		out.Align = ovr.Align
	}
	if ovr.PrstDash != "" {
		out.PrstDash = ovr.PrstDash
		out.CustomDash = nil
	} else if len(ovr.CustomDash) > 0 {
		out.CustomDash = ovr.CustomDash
		out.PrstDash = ""
	}
	if ovr.HasHeadEnd {
		out.HasHeadEnd = true
		out.HeadEnd = ovr.HeadEnd
	}
	if ovr.HasTailEnd {
		out.HasTailEnd = true
		out.TailEnd = ovr.TailEnd
	}
	return out
}

// pptxApplyStyleRef 将<p:style>中的fillRef/lnRef/effectRef分别绑定独立phClr后补充到spPr
// 入参: sp 当前图形属性, ref 主题样式引用, hasExplicitEffLst 图形是否显式声明effectLst, ts 生效主题样式集合, clrMap 颜色映射表
// 返回: dmlShapeProps 补充样式引用后的图形属性
func pptxApplyStyleRef(sp dmlShapeProps, ref pptxStyleRef, hasExplicitEffLst bool, ts *pptxThemeStyle, clrMap map[string]string) dmlShapeProps {
	out, _ := pptxApplyStyleRefWithFillPart(sp, ref, hasExplicitEffLst, ts, clrMap, "")
	return out
}

// pptxApplyStyleRefWithFillPart 将<p:style>中的fillRef/lnRef/effectRef分别绑定独立phClr后补充到spPr并追踪dmlFillBlip真实来源部件路径
// 入参: sp 当前图形属性, ref 主题样式引用, hasExplicitEffLst 图形是否显式声明effectLst, ts 生效主题样式集合, clrMap 颜色映射表, fillPartPath 当前填充来源部件路径
// 返回: dmlShapeProps 补充样式引用后的图形属性, string 更新后的填充来源部件路径
func pptxApplyStyleRefWithFillPart(sp dmlShapeProps, ref pptxStyleRef, hasExplicitEffLst bool, ts *pptxThemeStyle, clrMap map[string]string, fillPartPath string) (dmlShapeProps, string) {
	var th *themeData
	if ts != nil {
		th = ts.theme
	}
	var fillPhColor, linePhColor, effPhColor *gfxgo.Color
	if ref.hasFill && ref.fillColor.Kind != dmlColorNone {
		if c, ok := th.resolveColor(ref.fillColor, clrMap, nil); ok {
			fillPhColor = &c
		}
	}
	if ref.hasLine && ref.lineColor.Kind != dmlColorNone {
		if c, ok := th.resolveColor(ref.lineColor, clrMap, nil); ok {
			linePhColor = &c
		}
	}
	if ref.hasEffect && ref.effectColor.Kind != dmlColorNone {
		if c, ok := th.resolveColor(ref.effectColor, clrMap, nil); ok {
			effPhColor = &c
		}
	}
	if ref.hasFill && sp.Fill.Kind == dmlFillInherit {
		if ref.fillIdx == 0 {
			sp.Fill = dmlFill{Kind: dmlFillNone}
			fillPartPath = ""
		} else if ref.fillIdx > 0 {
			if ts != nil && ref.fillIdx >= 1001 && ref.fillIdx-1001 < len(ts.bgFillStyle) {
				sp.Fill = pptxBindPHColorFill(ts.bgFillStyle[ref.fillIdx-1001], fillPhColor)
				if ts.bgFillStylePartPath != "" {
					fillPartPath = ts.bgFillStylePartPath
				} else {
					fillPartPath = ts.partPath
				}
			} else if ts != nil && ref.fillIdx >= 1 && ref.fillIdx-1 < len(ts.fillStyles) {
				sp.Fill = pptxBindPHColorFill(ts.fillStyles[ref.fillIdx-1], fillPhColor)
				if ts.fillStylePartPath != "" {
					fillPartPath = ts.fillStylePartPath
				} else {
					fillPartPath = ts.partPath
				}
			} else if ref.fillColor.Kind != dmlColorNone {
				sp.Fill = dmlFill{Kind: dmlFillSolid, Color: ref.fillColor}
				fillPartPath = ""
			}
		}
	} else if fillPhColor != nil && sp.Fill.Kind != dmlFillInherit && sp.Fill.Kind != dmlFillNone {
		sp.Fill = pptxBindPHColorFill(sp.Fill, fillPhColor)
	}
	if ref.hasLine && !sp.Stroke.HasLine {
		if ref.lineIdx == 0 {
			sp.Stroke = dmlStroke{HasLine: true, NoFill: true}
		} else if ref.lineIdx > 0 {
			if ts != nil && ref.lineIdx >= 1 && ref.lineIdx-1 < len(ts.lineStyles) {
				sp.Stroke = pptxBindPHColorStroke(ts.lineStyles[ref.lineIdx-1], linePhColor)
			} else if ref.lineColor.Kind != dmlColorNone {
				sp.Stroke = dmlStroke{
					HasLine:  true,
					Width:    1.0,
					Fill:     dmlFill{Kind: dmlFillSolid, Color: ref.lineColor},
					Cap:      gfxgo.CapButt,
					Join:     gfxgo.JoinMiter,
					MiterLim: 8.0,
				}
			}
		}
	} else if ref.hasLine && sp.Stroke.HasLine && !sp.Stroke.NoFill {
		if ref.lineIdx > 0 && ts != nil && ref.lineIdx-1 < len(ts.lineStyles) {
			baseLn := pptxBindPHColorStroke(ts.lineStyles[ref.lineIdx-1], linePhColor)
			sp.Stroke = pptxMergeStrokeWithBase(baseLn, sp.Stroke)
		} else if linePhColor != nil && sp.Stroke.Fill.Kind == dmlFillInherit {
			sp.Stroke.Fill = dmlFill{Kind: dmlFillSolid, Color: dmlColorSpec{Kind: dmlColorSRGB, RGB: *linePhColor}}
		}
		if linePhColor != nil {
			sp.Stroke = pptxBindPHColorStroke(sp.Stroke, linePhColor)
		}
	} else if linePhColor != nil && sp.Stroke.HasLine && !sp.Stroke.NoFill {
		sp.Stroke = pptxBindPHColorStroke(sp.Stroke, linePhColor)
	}
	if ref.hasEffect && !hasExplicitEffLst {
		if ref.effectIdx == 0 {
			sp.Effects = dmlEffects{}
		} else if ref.effectIdx > 0 {
			if ts != nil && ref.effectIdx >= 1 && ref.effectIdx-1 < len(ts.effectStyles) {
				es := ts.effectStyles[ref.effectIdx-1]
				if !pptxHasDMLEffects(sp.Effects) {
					sp.Effects = pptxBindPHColorEffects(es.effects, effPhColor)
				}
				if !sp.Scene3D.Has && es.scene3D.Has {
					sp.Scene3D = es.scene3D
				}
				if !sp.Shape3D.Has && es.shape3D.Has {
					sp.Shape3D = pptxBindPHColorShape3D(es.shape3D, effPhColor)
				}
			}
		}
	} else if effPhColor != nil && pptxHasDMLEffects(sp.Effects) {
		sp.Effects = pptxBindPHColorEffects(sp.Effects, effPhColor)
	}
	return sp, fillPartPath
}

// pptxIsKnownCJKFontFamily 判断字族名是否属于中日韩字体（涵盖中文字符及常见ASCII拼写东亚字体名）
// 入参: name 字体族名
// 返回: bool 是否为东亚字体族名
func pptxIsKnownCJKFontFamily(name string) bool {
	s := strings.TrimSpace(name)
	if s == "" || strings.HasPrefix(s, "+") {
		return false
	}
	if containsCJKRune(s) {
		return true
	}
	low := strings.ToLower(s)
	low = strings.ReplaceAll(low, "_", " ")
	low = strings.ReplaceAll(low, "-", " ")
	for _, pfx := range []string{
		"microsoft yahei", "microsoft jhenghei", "simsun", "nsimsun", "simhei", "kaiti", "fangsong",
		"dengxian", "youyuan", "lishu", "lisu", "simkai", "simfang", "pingfang", "heiti ", "songti ",
		"yuanti", "hiragino sans gb", "hiragino kaku", "hiragino mincho", "hiragino maru",
		"stsong", "stzhongsong", "stfangsong", "stkaiti", "stheiti", "stxihei", "stxinwei", "stxingkai", "stliti", "sthupo", "stcaiyun",
		"fzsong", "fzhei", "fzkai", "fzfangsong", "fzyaoti", "fzshuti",
		"source han sans", "source han serif", "noto sans cjk", "noto serif cjk",
		"noto sans sc", "noto sans tc", "noto sans hk", "noto sans jp", "noto sans kr",
		"noto serif sc", "noto serif tc", "noto serif jp", "noto serif kr",
		"wenquanyi", "sarasa", "harmonyos sans sc", "harmonyos sans tc", "alibaba puhuiti",
		"mingliu", "pmingliu", "dfkai", "biaukai",
		"ms gothic", "ms pgothic", "ms ui gothic", "ms mincho", "ms pmincho", "meiryo", "yu gothic", "yu mincho", "yugothic", "yumincho",
		"ipaexgothic", "ipaexmincho", "biz udgothic", "biz udmincho",
		"malgun gothic", "gulim", "dotum", "batang", "gungsuh", "apple sd gothic", "nanumgothic", "nanummyeongjo",
	} {
		if low == pfx || strings.HasPrefix(low, pfx) {
			return true
		}
	}
	return false
}

// pptxSelectLangForScript 按目标脚本槽位从lang与altLang中选择最匹配的BCP-47语言标签
// 入参: lang 主语言标签, altLang 备选语言标签, script 目标脚本槽位(latin/ea/cs)
// 返回: string 用于主题字体解析的语言或脚本标识
func pptxSelectLangForScript(lang, altLang, script string) string {
	switch script {
	case "ea":
		for _, cand := range []string{lang, altLang} {
			sc := langToThemeScript(cand)
			if sc == "Hans" || sc == "Hant" || sc == "Jpan" || sc == "Hang" {
				return cand
			}
		}
		return "ea"
	case "cs":
		for _, cand := range []string{lang, altLang} {
			sc := langToThemeScript(cand)
			if sc != "" && sc != "Hans" && sc != "Hant" && sc != "Jpan" && sc != "Hang" {
				return cand
			}
		}
		return "cs"
	default:
		return "latin"
	}
}

// pptxResolveThemeFontSlot 解析指定脚本槽位(latin/ea/cs)并结合lang/altLang精准求值多语种主题字体族名
// 入参: rs 字符样式规格, styleRef 主题样式引用, phType 占位符类型, script 脚本槽位名(latin/ea/cs), th 主题配色字体数据
// 返回: string 解析后的字体族名称
func pptxResolveThemeFontSlot(rs pptxRunStyleSpec, styleRef pptxStyleRef, phType, script string, th *themeData) string {
	isMajor := styleRef.fontIdx == "major" || phType == "title" || phType == "ctrTitle"
	raw := ""
	switch script {
	case "ea":
		raw = rs.eaFont
		if raw == "" {
			if isMajor {
				raw = "+mj-ea"
			} else {
				raw = "+mn-ea"
			}
		}
	case "cs":
		raw = rs.csFont
		if raw == "" {
			if isMajor {
				raw = "+mj-cs"
			} else {
				raw = "+mn-cs"
			}
		}
	default:
		raw = rs.latinFont
		if raw == "" {
			if isMajor {
				raw = "+mj-lt"
			} else {
				raw = "+mn-lt"
			}
		}
	}
	langTag := pptxSelectLangForScript(rs.lang, rs.altLang, script)
	resolved := th.resolveThemeFontForLang(raw, langTag)
	if resolved == "" || strings.HasPrefix(resolved, "+") {
		if script == "ea" {
			return "Microsoft YaHei"
		}
		return "Calibri"
	}
	return resolved
}

// pptxDefaultFontSizeForPH 按占位符角色返回ECMA-376回退默认字号（单位pt）
// 入参: phType 占位符类型名
// 返回: float64 默认字号(pt)
func pptxDefaultFontSizeForPH(phType string) float64 {
	switch phType {
	case "title", "ctrTitle":
		return 44.0
	case "subTitle":
		return 24.0
	case "ftr", "sldNum", "dt", "hdr":
		return 12.0
	}
	return pptxDefaultFontSizePt
}

// pptxToAlpha 将正整数序号按PowerPoint规则转换为重复字母序号(a..z,aa,bb..zz,aaa...)
// 入参: n 1基正整数序号, upper 是否输出大写字母
// 返回: string 字母编号字符串
func pptxToAlpha(n int, upper bool) string {
	if n <= 0 {
		return ""
	}
	base := byte('a')
	if upper {
		base = 'A'
	}
	ch := base + byte((n-1)%26)
	rep := (n-1)/26 + 1
	if rep > 32 {
		rep = 32
	}
	out := make([]byte, rep)
	for i := range out {
		out[i] = ch
	}
	return string(out)
}

// pptxToRoman 将正整数转换为大写罗马数字（超范围时回退为十进制以防DoS）
// 入参: n 1基正整数
// 返回: string 大写罗马数字或回退十进制字符串
func pptxToRoman(n int) string {
	if n <= 0 || n > 3999 {
		return strconv.Itoa(n)
	}
	vals := [13]int{1000, 900, 500, 400, 100, 90, 50, 40, 10, 9, 5, 4, 1}
	syms := [13]string{"M", "CM", "D", "CD", "C", "XC", "L", "XL", "X", "IX", "V", "IV", "I"}
	var sb strings.Builder
	for i := 0; i < len(vals) && n > 0; i++ {
		for n >= vals[i] {
			sb.WriteString(syms[i])
			n -= vals[i]
		}
	}
	return sb.String()
}

// pptxToChineseNum 将正整数转换为简体或繁体中文序号
// 入参: n 1基正整数, trad 是否使用繁体大写数字
// 返回: string 中文数字字符串
func pptxToChineseNum(n int, trad bool) string {
	if n <= 0 || n >= 10000 {
		return strconv.Itoa(n)
	}
	digits := pptxChsDigits
	ten, hundred, thousand := "十", "百", "千"
	if trad {
		digits = pptxChtDigits
		ten, hundred, thousand = "拾", "佰", "仟"
	}
	units := [4]string{"", ten, hundred, thousand}
	var parts [4]int
	parts[3] = n / 1000
	parts[2] = (n / 100) % 10
	parts[1] = (n / 10) % 10
	parts[0] = n % 10
	var sb strings.Builder
	zeroPending := false
	for i := 3; i >= 0; i-- {
		d := parts[i]
		if d == 0 {
			if sb.Len() > 0 {
				zeroPending = true
			}
			continue
		}
		if zeroPending {
			sb.WriteString(digits[0])
			zeroPending = false
		}
		if !(i == 1 && d == 1 && sb.Len() == 0 && !trad) {
			sb.WriteString(digits[d])
		}
		sb.WriteString(units[i])
	}
	return sb.String()
}

// pptxToFullWidthNum 将非负整数转换为全角阿拉伯数字字符串
// 入参: n 非负整数
// 返回: string 全角数字字符串
func pptxToFullWidthNum(n int) string {
	s := strconv.Itoa(n)
	var sb strings.Builder
	for _, r := range s {
		if r >= '0' && r <= '9' {
			sb.WriteRune('\uFF10' + (r - '0'))
		} else {
			sb.WriteRune(r)
		}
	}
	return sb.String()
}

// pptxToLocalDigits 将非负整数转换为指定本地十进制数字字符集（如泰语/印地语数字）
// 入参: n 非负整数, table 0至9本地数字字符表
// 返回: string 本地数字字符串
func pptxToLocalDigits(n int, table []rune) string {
	s := strconv.Itoa(n)
	var sb strings.Builder
	for _, r := range s {
		if r >= '0' && r <= '9' && int(r-'0') < len(table) {
			sb.WriteRune(table[r-'0'])
		} else {
			sb.WriteRune(r)
		}
	}
	return sb.String()
}

// pptxFormatAutoNum 将全部ECMA-376 ST_TextAutonumberScheme自动编号类型与序号格式化为项目符号文本
// 入参: numType 自动编号方案名, n 1基编号序号
// 返回: string 格式化后的编号项目符号文本
func pptxFormatAutoNum(numType string, n int) string {
	if n < 1 {
		n = 1
	}
	switch numType {
	case "alphaLcParenBoth":
		return "(" + pptxToAlpha(n, false) + ")"
	case "alphaUcParenBoth":
		return "(" + pptxToAlpha(n, true) + ")"
	case "alphaLcParenR":
		return pptxToAlpha(n, false) + ")"
	case "alphaUcParenR":
		return pptxToAlpha(n, true) + ")"
	case "alphaLcPeriod":
		return pptxToAlpha(n, false) + "."
	case "alphaUcPeriod":
		return pptxToAlpha(n, true) + "."
	case "arabicParenBoth":
		return "(" + strconv.Itoa(n) + ")"
	case "arabicParenR":
		return strconv.Itoa(n) + ")"
	case "arabicPeriod":
		return strconv.Itoa(n) + "."
	case "arabicPlain":
		return strconv.Itoa(n)
	case "arabic1Minus", "arabicAlpha":
		return string(pptxArabicAlpha[(n-1)%len(pptxArabicAlpha)]) + "-"
	case "arabic2Minus", "arabicAbjad":
		return string(pptxArabicAbjad[(n-1)%len(pptxArabicAbjad)]) + "-"
	case "hebrew2Minus":
		return string(pptxHebrewAlpha[(n-1)%len(pptxHebrewAlpha)]) + "-"
	case "arabicDbPeriod":
		return pptxToFullWidthNum(n) + "．"
	case "arabicDbPlain":
		return pptxToFullWidthNum(n)
	case "romanLcParenBoth":
		return "(" + strings.ToLower(pptxToRoman(n)) + ")"
	case "romanUcParenBoth":
		return "(" + pptxToRoman(n) + ")"
	case "romanLcParenR":
		return strings.ToLower(pptxToRoman(n)) + ")"
	case "romanUcParenR":
		return pptxToRoman(n) + ")"
	case "romanLcPeriod":
		return strings.ToLower(pptxToRoman(n)) + "."
	case "romanUcPeriod":
		return pptxToRoman(n) + "."
	case "circleNumDbPlain", "circleNumWdWhitePlain":
		if n <= 20 {
			return string(rune(0x2460 + n - 1))
		}
		if n <= 35 {
			return string(rune(0x3251 + n - 21))
		}
		if n <= 50 {
			return string(rune(0x32B1 + n - 36))
		}
		return "(" + strconv.Itoa(n) + ")"
	case "circleNumWdBlackPlain":
		if n <= 10 {
			return string(rune(0x2776 + n - 1))
		}
		if n <= 20 {
			return string(rune(0x24EB + n - 11))
		}
		return "(" + strconv.Itoa(n) + ")"
	case "ea1ChsPeriod":
		return pptxToChineseNum(n, false) + "、"
	case "ea1ChsPlain":
		return pptxToChineseNum(n, false)
	case "ea1ChtPeriod":
		return pptxToChineseNum(n, true) + "、"
	case "ea1ChtPlain":
		return pptxToChineseNum(n, true)
	case "ea1JpnChsDbPeriod":
		return pptxToChineseNum(n, false) + "．"
	case "ea1JpnKorPlain":
		return pptxToChineseNum(n, false)
	case "ea1JpnKorPeriod":
		return pptxToChineseNum(n, false) + "."
	case "thaiAlphaPeriod":
		return string(pptxThaiAlpha[(n-1)%len(pptxThaiAlpha)]) + "."
	case "thaiAlphaParenR":
		return string(pptxThaiAlpha[(n-1)%len(pptxThaiAlpha)]) + ")"
	case "thaiAlphaParenBoth":
		return "(" + string(pptxThaiAlpha[(n-1)%len(pptxThaiAlpha)]) + ")"
	case "thaiNumPeriod":
		return pptxToLocalDigits(n, pptxThaiNum) + "."
	case "thaiNumParenR":
		return pptxToLocalDigits(n, pptxThaiNum) + ")"
	case "thaiNumParenBoth":
		return "(" + pptxToLocalDigits(n, pptxThaiNum) + ")"
	case "hindiNumPeriod":
		return pptxToLocalDigits(n, pptxHindiNum) + "."
	case "hindiNumParenR":
		return pptxToLocalDigits(n, pptxHindiNum) + ")"
	case "hindiAlphaPeriod":
		return string(pptxHindiAlpha[(n-1)%len(pptxHindiAlpha)]) + "."
	case "hindiAlpha1Period":
		return string(pptxHindiAlpha1[(n-1)%len(pptxHindiAlpha1)]) + "."
	default:
		return strconv.Itoa(n) + "."
	}
}

// pptxFormatDateTimeField 按Office datetime1~datetime13字段类型实时格式化日期时间
// 入参: fldType 日期时间字段类型名, now 当前时间
// 返回: string 格式化后的日期时间文本
func pptxFormatDateTimeField(fldType string, now time.Time) string {
	switch strings.ToLower(fldType) {
	case "datetime2":
		return now.Format("2006年1月2日")
	case "datetime3":
		return now.Format("2006-01-02")
	case "datetime4":
		return now.Format("January 2, 2006")
	case "datetime5":
		return now.Format("02-Jan-06")
	case "datetime6":
		return now.Format("January 06")
	case "datetime7":
		return now.Format("Jan-06")
	case "datetime8":
		return now.Format("2006/1/2 15:04")
	case "datetime9":
		return now.Format("2006/1/2 15:04:05")
	case "datetime10":
		return now.Format("15:04")
	case "datetime11":
		return now.Format("15:04:05")
	case "datetime12":
		return now.Format("3:04 PM")
	case "datetime13":
		return now.Format("3:04:05 PM")
	default:
		return now.Format("2006/1/2")
	}
}

// pptxMapSymbolString 将Symbol/Wingdings/Webdings符号字体字符串映射为标准Unicode字符
// 入参: family 符号字体族名, s 原始符号文本
// 返回: string 映射后的Unicode字符串
func pptxMapSymbolString(family, s string) string {
	if s == "" || !isSymbolFontFamily(family) {
		return s
	}
	var sb strings.Builder
	sb.Grow(len(s))
	for _, r := range s {
		sb.WriteRune(mapSymbolFontRune(family, r))
	}
	return sb.String()
}

// pptxExtractHFTextMap 从母版与版式页眉页脚占位符提取默认footer/header/datetime文本供动态域回退求值
// 入参: master 幻灯片母版数据, layout 幻灯片版式数据
// 返回: map[string]string 角色名到默认页眉页脚文本的映射表
func pptxExtractHFTextMap(master *pptxMaster, layout *pptxLayout) map[string]string {
	m := make(map[string]string, 3)
	collect := func(pool []*pptxRawElement) {
		for _, el := range pool {
			if el == nil || !el.hasPH {
				continue
			}
			key := ""
			switch el.phType {
			case "ftr":
				key = "footer"
			case "hdr":
				key = "header"
			case "dt":
				key = "datetime"
			default:
				continue
			}
			var sb strings.Builder
			for _, p := range el.paras {
				for _, r := range p.runs {
					if !r.isField || strings.TrimSpace(r.text) != "" {
						sb.WriteString(r.text)
					}
				}
			}
			if txt := strings.TrimSpace(sb.String()); txt != "" {
				m[key] = txt
			}
		}
	}
	if master != nil {
		collect(master.placeholders)
	}
	if layout != nil {
		collect(layout.placeholders)
	}
	return m
}

// pptxResolveParagraphs 将原始段落集合结合多层样式继承链求值为SlideParagraph切片
// 入参: pkg 已打开的OPC容器包, partPath 所属源部件路径, slideNum 1基幻灯片页码, rawParas 原始段落切片, listChain 多级列表样式继承链, styleRef 形状主题样式引用, phType 有效占位符类型, ts 生效主题样式集合, clrMap 颜色映射表, cellStyle 可选表格单元格解析样式, hfTexts 页眉页脚默认文本映射
// 返回: []SlideParagraph 求值后的富文本段落列表
func pptxResolveParagraphs(pkg *opcPackage, partPath string, slideNum int, rawParas []pptxRawPara, listChain []pptxListStyle, styleRef pptxStyleRef, phType string, ts *pptxThemeStyle, clrMap map[string]string, cellStyle *pptTableCellResolvedStyle, hfTexts map[string]string) []SlideParagraph {
	if len(rawParas) == 0 {
		return nil
	}
	var th *themeData
	if ts != nil {
		th = ts.theme
	}
	defaultColor := gfxgo.Black
	if cellStyle != nil && cellStyle.HasTextColor {
		defaultColor = cellStyle.TextColor
	} else if cellStyle != nil && cellStyle.HasFontRefColor {
		defaultColor = cellStyle.FontRefColor
	} else if styleRef.hasFont && styleRef.fontColor.Kind != dmlColorNone {
		if c, ok := th.resolveColor(styleRef.fontColor, clrMap, nil); ok {
			defaultColor = c
		}
	} else if c, ok := th.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: "tx1"}, clrMap, nil); ok {
		defaultColor = c
	}
	defaultSize := pptxDefaultFontSizeForPH(phType)
	var autoCounters [9]int
	var autoTypes [9]string
	prevLvl := -1
	out := make([]SlideParagraph, 0, len(rawParas))
	now := time.Now()
	for _, rp := range rawParas {
		lvl := rp.level
		if lvl < 0 {
			lvl = 0
		}
		if lvl > 8 {
			lvl = 8
		}
		resetCountersFrom := func(fromLvl int) {
			for k := fromLvl; k < 9; k++ {
				autoCounters[k] = 0
				autoTypes[k] = ""
			}
		}
		if prevLvl >= 0 && lvl < prevLvl {
			resetCountersFrom(lvl + 1)
		}
		var eff pptxLevelStyle
		for _, ls := range listChain {
			eff = pptxMergeLevelStyle(eff, pptxLookupLevelStyle(ls, lvl))
		}
		eff = pptxMergeLevelStyle(eff, rp.props)
		if cellStyle != nil {
			if cellStyle.HasBold && !eff.defRun.hasBold {
				eff.defRun.hasBold = true
				eff.defRun.bold = cellStyle.Bold
			}
			if cellStyle.HasItalic && !eff.defRun.hasItalic {
				eff.defRun.hasItalic = true
				eff.defRun.italic = cellStyle.Italic
			}
		}
		baseSize := defaultSize
		if eff.defRun.hasSize && eff.defRun.fontSize > 0 {
			baseSize = eff.defRun.fontSize
		} else if rp.endRun.hasSize && rp.endRun.fontSize > 0 {
			baseSize = rp.endRun.fontSize
		}
		firstLineMaxSz := baseSize
		lastLineMaxSz := baseSize
		inFirstSeg := true
		hasFirstRun := false
		hasLastRun := false
		hasParaContent := false
		for _, rr := range rp.runs {
			if rr.isBreak {
				inFirstSeg = false
				lastLineMaxSz = baseSize
				hasLastRun = false
				continue
			}
			if rr.isMath || rr.isField || rr.isTab || rr.text != "" {
				hasParaContent = true
			}
			rsz := baseSize
			if rr.props.hasSize && rr.props.fontSize > 0 {
				rsz = rr.props.fontSize
			}
			if inFirstSeg {
				if !hasFirstRun || rsz > firstLineMaxSz {
					firstLineMaxSz = rsz
					hasFirstRun = true
				}
			}
			if !hasLastRun || rsz > lastLineMaxSz {
				lastLineMaxSz = rsz
				hasLastRun = true
			}
		}
		endEff := pptxMergeRunStyle(eff.defRun, rp.endRun)
		endSz := baseSize
		if endEff.hasSize && endEff.fontSize > 0 {
			endSz = endEff.fontSize
		}
		endScript := "latin"
		if sc := langToThemeScript(endEff.lang); sc == "Hans" || sc == "Hant" || sc == "Jpan" || sc == "Hang" {
			endScript = "ea"
		}
		endFam := pptxResolveThemeFontSlot(endEff, styleRef, phType, endScript, th)
		sp := SlideParagraph{
			Align:             eff.align,
			FontAlign:         eff.fontAlign,
			Level:             lvl,
			IndentLeft:        eff.indentLeft,
			IndentRight:       eff.indentRight,
			FirstLine:         eff.firstLine,
			DefaultTabSize:    eff.defTabSize,
			RTL:               eff.rtl,
			hasExplicitRTL:    eff.hasRTL,
			LatinLineBreak:    eff.hasLatinLnBrk && eff.latinLnBrk,
			HangingPunct:      eff.hasHangingPunct && eff.hangingPunct,
			EndParaFontSize:   endSz,
			EndParaFontFamily: endFam,
		}
		if eff.hasEALnBrk {
			v := eff.eaLnBrk
			sp.EastAsianLineBreak = &v
		}
		if sp.Align == "" {
			if sp.RTL {
				sp.Align = "right"
			} else {
				sp.Align = "left"
			}
		}
		if eff.hasTabStops && len(eff.tabStops) > 0 {
			sp.TabStops = append([]SlideTabStop(nil), eff.tabStops...)
		}
		if eff.hasSpaceBefore {
			if eff.spaceBeforePct {
				sp.SpaceBefore = eff.spaceBefore * firstLineMaxSz * 1.2
				sp.SpaceBeforePct = eff.spaceBefore
				sp.spaceBeforeSnap = sp.SpaceBefore
			} else {
				sp.SpaceBefore = eff.spaceBefore
			}
		}
		if eff.hasSpaceAfter {
			if eff.spaceAfterPct {
				sp.SpaceAfter = eff.spaceAfter * lastLineMaxSz * 1.2
				sp.SpaceAfterPct = eff.spaceAfter
				sp.spaceAfterSnap = sp.SpaceAfter
			} else {
				sp.SpaceAfter = eff.spaceAfter
			}
		}
		if eff.hasLineSpacing && eff.lineSpacing > 0 {
			if eff.lineSpacingPts {
				sp.LineSpacingPt = eff.lineSpacing
				sp.LineSpacing = math.Max(eff.lineSpacing/math.Max(baseSize, 1.0), 0.5)
			} else {
				sp.LineSpacing = eff.lineSpacing
			}
		}
		if !eff.bulletNone {
			if hasParaContent {
				bs := eff.bulletStyle
				if bs.hasFont && !bs.fontFollowTx && bs.font != "" {
					sp.BulletFont = th.resolveThemeFontForLang(bs.font, "latin")
					if sp.BulletFont == "" {
						sp.BulletFont = bs.font
					}
				}
				if bs.hasColor && !bs.clrFollowTx && bs.color.Kind != dmlColorNone {
					if c, ok := th.resolveColor(bs.color, clrMap, nil); ok {
						sp.BulletColor = &c
					}
				}
				if bs.hasSizePct && bs.sizePct > 0 {
					sp.BulletSizePct = bs.sizePct
				} else if bs.hasSizePts && bs.sizePts > 0 {
					sp.BulletSizePt = bs.sizePts
				}
				if bs.hasBlip && bs.blipRID != "" && pkg != nil {
					blipSrc := bs.blipPartPath
					if blipSrc == "" {
						blipSrc = partPath
					}
					if target, ok := pkg.resolveRel(blipSrc, bs.blipRID); ok && target != "" {
						if data, err := pkg.readPart(target); err == nil && len(data) > 0 {
							sp.BulletImage = data
							sp.BulletImageFormat = pptxDetectBulletImageFormat(target, data)
						}
					}
				} else if eff.bulletAutoType != "" {
					isNewSeq := autoCounters[lvl] == 0 || autoTypes[lvl] != eff.bulletAutoType || rp.props.bulletHasStart
					if isNewSeq {
						autoCounters[lvl] = max(eff.bulletStartAt, 1)
						autoTypes[lvl] = eff.bulletAutoType
					} else {
						autoCounters[lvl]++
					}
					sp.BulletAutoType = eff.bulletAutoType
					if rp.props.bulletHasStart || (isNewSeq && eff.bulletStartAt > 1) {
						sp.BulletStartAt = max(eff.bulletStartAt, 1)
					}
					sp.Bullet = pptxFormatAutoNum(eff.bulletAutoType, autoCounters[lvl])
				} else if eff.bulletChar != "" {
					resetCountersFrom(lvl)
					if sp.BulletFont != "" && isSymbolFontFamily(sp.BulletFont) {
						sp.Bullet = pptxMapSymbolString(sp.BulletFont, eff.bulletChar)
					} else {
						sp.Bullet = eff.bulletChar
					}
				} else {
					resetCountersFrom(lvl)
				}
			}
		} else {
			sp.BulletNone = rp.props.bulletNone || eff.bulletNone
			resetCountersFrom(lvl)
		}
		prevLvl = lvl
		for _, rr := range rp.runs {
			if rr.isMath && rr.omml != nil {
				effRun := pptxMergeRunStyle(eff.defRun, rr.props)
				sz := baseSize
				if effRun.hasSize && effRun.fontSize > 0 {
					sz = effRun.fontSize
				}
				col := defaultColor
				if effRun.hasFill && effRun.fill.Kind == dmlFillSolid {
					if c, ok := th.resolveColor(effRun.fill.Color, clrMap, nil); ok {
						col = c
					}
				}
				resolvedNode := ommlCloneNode(rr.omml)
				ommlResolveNodeTheme(resolvedNode, th, clrMap)
				sp.Runs = append(sp.Runs, SlideRun{
					Text:       rr.text,
					Lang:       effRun.lang,
					FontFamily: ommlDefaultFont,
					FontSize:   sz,
					Color:      col,
					Math:       &MathFormula{RawXML: marshalOMMLNode(resolvedNode), node: resolvedNode},
				})
				continue
			}
			txt := rr.text
			if rr.isField {
				lowFld := strings.ToLower(rr.fldType)
				switch {
				case lowFld == "slidenum":
					txt = strconv.Itoa(slideNum)
				case strings.HasPrefix(lowFld, "datetime"):
					if strings.TrimSpace(txt) == "" {
						if hfTexts["datetime"] != "" {
							txt = hfTexts["datetime"]
						} else {
							txt = pptxFormatDateTimeField(lowFld, now)
						}
					}
				case lowFld == "footer":
					if strings.TrimSpace(txt) == "" {
						if v := hfTexts["footer"]; v != "" {
							txt = v
						}
					}
				case lowFld == "header":
					if strings.TrimSpace(txt) == "" {
						if v := hfTexts["header"]; v != "" {
							txt = v
						}
					}
				}
			}
			if txt == "" && !rr.isBreak && !rr.isTab {
				continue
			}
			effRun := pptxMergeRunStyle(eff.defRun, rr.props)
			sz := baseSize
			if effRun.hasSize && effRun.fontSize > 0 {
				sz = effRun.fontSize
			}
			col := defaultColor
			var textFill *ScenePaint
			noFill := false
			useRunGrpFill := false
			if effRun.hasFill {
				switch effRun.fill.Kind {
				case dmlFillNone:
					noFill = true
					col = gfxgo.Transparent
				case dmlFillGroup:
					useRunGrpFill = true
				case dmlFillSolid:
					if c, ok := th.resolveColor(effRun.fill.Color, clrMap, nil); ok {
						col = c
					}
				case dmlFillLinearGrad, dmlFillPathGrad, dmlFillPattern:
					fp := pptxFillToScenePaint(effRun.fill, effRun.gradFlip, gfxgo.RectXYWH(0, 0, 100, 100), th, clrMap, nil)
					if fp.Kind != ScenePaintNone {
						textFill = &fp
						if len(fp.Stops) > 0 {
							col = fp.Stops[0].Color
						} else if fp.Kind == ScenePaintPattern {
							col = fp.Color
						}
					}
				case dmlFillBlip:
					if pkg != nil {
						blipPart := effRun.fillPartPath
						if blipPart == "" {
							blipPart = partPath
						}
						var imgData []byte
						var imgFmt string
						ok := false
						if effRun.fill.BlipSVGRID != "" {
							if target, rok := pkg.resolveRel(blipPart, effRun.fill.BlipSVGRID); rok && target != "" {
								if raw, rerr := pkg.readPart(target); rerr == nil && len(raw) > 0 {
									imgData, imgFmt, ok = raw, "svg", true
								}
							}
						}
						if !ok && effRun.fill.BlipRID != "" {
							if target, rok := pkg.resolveRel(blipPart, effRun.fill.BlipRID); rok && target != "" {
								if raw, rerr := pkg.readPart(target); rerr == nil && len(raw) > 0 {
									imgData = raw
									imgFmt = baseimg.Detect(raw)
									if imgFmt == "" {
										imgFmt = strings.ToLower(strings.TrimPrefix(path.Ext(target), "."))
									}
									ok = true
								}
							}
						}
						if ok && len(imgData) > 0 {
							fp := ImageScenePaint(imgData, imgFmt, gfxgo.RectXYWH(0, 0, 100, 100))
							fp.Crop = dmlSrcRectToCrop(effRun.fill.SrcRect)
							fp.Tile = effRun.fill.Tile
							fp.TileScaleX = effRun.fill.TileSpec.SX
							fp.TileScaleY = effRun.fill.TileSpec.SY
							fp.TileOffsetX = effRun.fill.TileSpec.TX
							fp.TileOffsetY = effRun.fill.TileSpec.TY
							fp.TileFlip = effRun.fill.TileSpec.Flip
							fp.TileAlign = effRun.fill.TileSpec.Align
							fp.ImageEffects = dmlBlipEffectsToSceneImageEffects(effRun.fill, th, clrMap, nil)
							textFill = &fp
						}
					}
				}
			}
			var textStroke *SceneStroke
			if effRun.hasStroke {
				textStroke = dmlStrokeToSceneStroke(effRun.stroke, gfxgo.RectXYWH(0, 0, 100, 100), th, clrMap, nil)
			}
			var hlPtr *gfxgo.Color
			if effRun.hasHighlight {
				if c, ok := th.resolveColor(effRun.highlight, clrMap, nil); ok {
					hlPtr = &c
				}
			}
			var ulClrPtr *gfxgo.Color
			if effRun.hasULColor {
				if c, ok := th.resolveColor(effRun.ulColor, clrMap, nil); ok {
					ulClrPtr = &c
				}
			}
			var ulStrokePtr *SceneStroke
			if effRun.hasULn && !effRun.uLnFollowTx && effRun.uLn != nil && effRun.uLn.HasLine && !effRun.uLn.NoFill {
				ulStrokePtr = dmlStrokeToSceneStroke(*effRun.uLn, gfxgo.RectXYWH(0, 0, 100, 100), th, clrMap, nil)
			}
			var ulFillPtr *ScenePaint
			if effRun.hasUFill && !effRun.uFillFollowTx && effRun.uFill != nil && effRun.uFill.Kind != dmlFillInherit && effRun.uFill.Kind != dmlFillNone {
				uf := dmlFillToScenePaint(*effRun.uFill, gfxgo.RectXYWH(0, 0, 100, 100), th, clrMap, nil)
				if uf.Kind != ScenePaintNone {
					ulFillPtr = &uf
				}
			}
			var runRTLPtr *bool
			if effRun.hasRTL {
				v := effRun.rtl
				runRTLPtr = &v
			}
			var textEff *SceneEffects
			if effRun.hasEffects {
				textEff = dmlEffectsToSceneEffects(effRun.effects, th, clrMap, nil)
			}
			var clickAct *SlideAction
			uri := ""
			if effRun.clickAction.present {
				clickAct, uri = pptxResolveRawAction(pkg, partPath, effRun.clickAction)
			} else if effRun.linkRID != "" && pkg != nil {
				if target, ok := pkg.resolveRel(partPath, effRun.linkRID); ok {
					uri = target
				}
			}
			var hoverAct *SlideAction
			if effRun.hoverAction.present {
				hoverAct, _ = pptxResolveRawAction(pkg, partPath, effRun.hoverAction)
			}
			hasHyperlink := uri != "" || (clickAct != nil && (clickAct.Action != "" || clickAct.URI != ""))
			runUnderline := effRun.underline
			runUnderlineStyle := effRun.underlineStyle
			if hasHyperlink {
				if !rr.props.hasFill {
					if hc, ok := th.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: "hlink"}, clrMap, nil); ok {
						col = hc
						textFill = nil
						noFill = false
						useRunGrpFill = false
					}
				}
				if !rr.props.hasUnderline && !runUnderline {
					runUnderline = true
					if runUnderlineStyle == "" || runUnderlineStyle == "none" {
						runUnderlineStyle = "single"
					}
				}
			}
			kernVal := 12.0
			if effRun.hasKern {
				kernVal = effRun.kern
			}
			var otPtr *OpenTypeFeatures
			if effRun.openType != nil {
				otPtr = cloneOpenTypeFeaturesPtr(effRun.openType)
			}
			baseRun := SlideRun{
				Lang:                    effRun.lang,
				FontSize:                sz,
				Bold:                    effRun.bold,
				ExplicitBold:            effRun.hasBold,
				Italic:                  effRun.italic,
				ExplicitItalic:          effRun.hasItalic,
				Underline:               runUnderline,
				UnderlineStyle:          runUnderlineStyle,
				UnderlineColor:          ulClrPtr,
				UnderlineStroke:         ulStrokePtr,
				UnderlineFill:           ulFillPtr,
				RTL:                     runRTLPtr,
				Strikeout:               effRun.strikeout,
				DoubleStrike:            effRun.doubleStrike,
				Baseline:                effRun.baseline,
				CharSpacing:             effRun.charSpacing,
				Kern:                    kernVal,
				NormalizeH:              effRun.normalizeH,
				Kumimoji:                effRun.kumimoji,
				NoProof:                 effRun.noProof,
				Bookmark:                effRun.bookmark,
				OpenType:                otPtr,
				Cap:                     effRun.cap,
				Color:                   col,
				Fill:                    textFill,
				UseGroupFill:            useRunGrpFill,
				NoFill:                  noFill,
				Stroke:                  textStroke,
				Highlight:               hlPtr,
				Effects:                 textEff,
				FontSymbol:              effRun.symFont,
				FieldType:               rr.fldType,
				FieldID:                 rr.fldID,
				LinkURI:                 uri,
				Action:                  clickAct,
				HoverAction:             hoverAct,
				hasExplicitKrn:          effRun.hasKern,
				hasExplicitUnderline:    effRun.hasUnderline,
				hasExplicitStrike:       effRun.hasStrike,
				hasExplicitDoubleStrike: effRun.hasStrike,
			}
			if effRun.symFont != "" {
				sr := baseRun
				sr.Text = pptxMapSymbolString(effRun.symFont, txt)
				sr.FontFamily = effRun.symFont
				sp.Runs = append(sp.Runs, sr)
				continue
			}
			latinFam := pptxResolveThemeFontSlot(effRun, styleRef, phType, "latin", th)
			eaFam := pptxResolveThemeFontSlot(effRun, styleRef, phType, "ea", th)
			csFam := pptxResolveThemeFontSlot(effRun, styleRef, phType, "cs", th)
			if cellStyle != nil {
				cLang := pptxSelectLangForScript(effRun.lang, effRun.altLang, "ea")
				cLt, cEA, cCS := cellStyle.resolveFonts(th, cLang)
				if rr.props.latinFont == "" && !strings.HasPrefix(cLt, "+") && cLt != "" && (effRun.latinFont == "" || strings.HasPrefix(effRun.latinFont, "+")) {
					latinFam = cLt
				}
				if rr.props.eaFont == "" && !strings.HasPrefix(cEA, "+") && cEA != "" && (effRun.eaFont == "" || strings.HasPrefix(effRun.eaFont, "+")) {
					eaFam = cEA
				}
				if rr.props.csFont == "" && !strings.HasPrefix(cCS, "+") && cCS != "" && (effRun.csFont == "" || strings.HasPrefix(effRun.csFont, "+")) {
					csFam = cCS
				}
			}
			if effRun.latinFont != "" && rr.props.eaFont == "" && (effRun.eaFont == "" || strings.HasPrefix(effRun.eaFont, "+")) && pptxIsKnownCJKFontFamily(effRun.latinFont) {
				eaFam = effRun.latinFont
			}
			if rr.isBreak || rr.isTab || (latinFam == eaFam && eaFam == csFam) {
				sr := baseRun
				sr.Text = txt
				sr.FontFamily = latinFam
				sr.FontEastAsia = eaFam
				sr.FontCS = csFam
				sp.Runs = append(sp.Runs, sr)
				continue
			}
			scriptSegs := splitTextByScript(txt, latinFam, eaFam, csFam)
			for _, seg := range scriptSegs {
				if seg.Text == "" {
					continue
				}
				sr := baseRun
				sr.Text = seg.Text
				sr.FontFamily = seg.Family
				sr.FontEastAsia = eaFam
				sr.FontCS = csFam
				if sr.Fill != nil {
					sr.Fill = cloneScenePaintPtr(sr.Fill)
				}
				if sr.Stroke != nil {
					sr.Stroke = cloneSceneStrokePtr(sr.Stroke)
				}
				if sr.OpenType != nil {
					sr.OpenType = cloneOpenTypeFeaturesPtr(sr.OpenType)
				}
				sp.Runs = append(sp.Runs, sr)
			}
		}
		if sp.Bullet != "" && len(sp.Runs) > 0 && (eff.bulletStyle.fontFollowTx || !eff.bulletStyle.hasFont || sp.BulletFont == "") {
			b := sp.Runs[0].Bold
			it := sp.Runs[0].Italic
			if b {
				sp.BulletBold = &b
			}
			if it {
				sp.BulletItalic = &it
			}
		}
		out = append(out, sp)
	}
	return out
}

// pptxBuildListStyleChain 按演示文稿->主题objectDefaults->占位符fontRef兜底->母版角色->非占位符fontRef->母版占位符->版式占位符->形状顺序构建样式链
// 入参: presDefault 演示文稿默认文本样式, ts 生效主题样式集合, master 所属母版数据, masterPH 母版匹配占位符, layoutPH 版式匹配占位符, el 当前原始元素, styleRef 合并后的形状主题样式引用
// 返回: []pptxListStyle 由低到高优先级排列的列表样式继承链
func pptxBuildListStyleChain(presDefault pptxListStyle, ts *pptxThemeStyle, master *pptxMaster, masterPH, layoutPH, el *pptxRawElement, styleRef pptxStyleRef) []pptxListStyle {
	chain := make([]pptxListStyle, 0, 7)
	chain = append(chain, presDefault)
	if ts != nil && !el.hasPH {
		if el.isTextBox && ts.txDef.present {
			chain = append(chain, ts.txDef.lstStyle)
		} else if el.isCxn && ts.lnDef.present {
			chain = append(chain, ts.lnDef.lstStyle)
		} else if ts.spDef.present {
			chain = append(chain, ts.spDef.lstStyle)
		}
	}
	var frLS pptxListStyle
	hasFR := false
	if styleRef.hasFont {
		var frDef pptxLevelStyle
		if styleRef.fontColor.Kind != dmlColorNone {
			frDef.defRun.hasFill = true
			frDef.defRun.fill = dmlFill{Kind: dmlFillSolid, Color: styleRef.fontColor}
			hasFR = true
		}
		if strings.EqualFold(styleRef.fontIdx, "major") {
			frDef.defRun.latinFont = "+mj-lt"
			frDef.defRun.eaFont = "+mj-ea"
			frDef.defRun.csFont = "+mj-cs"
			hasFR = true
		} else if strings.EqualFold(styleRef.fontIdx, "minor") {
			frDef.defRun.latinFont = "+mn-lt"
			frDef.defRun.eaFont = "+mn-ea"
			frDef.defRun.csFont = "+mn-cs"
			hasFR = true
		}
		if hasFR {
			frLS.def = &frDef
		}
	}
	isPH := el.hasPH || masterPH != nil || layoutPH != nil
	hasOwnStyledFR := el != nil && el.styleRef.hasFont && el.styleRef.hasFill && el.styleRef.fillIdx > 0
	if hasFR && isPH && !hasOwnStyledFR {
		chain = append(chain, frLS)
	}
	if master != nil {
		phType := el.phType
		if phType == "" && layoutPH != nil {
			phType = layoutPH.phType
		}
		if phType == "" && masterPH != nil {
			phType = masterPH.phType
		}
		switch phType {
		case "title", "ctrTitle":
			chain = append(chain, master.titleStyle)
		case "dt", "ftr", "sldNum", "hdr":
			chain = append(chain, master.otherStyle)
		case "body", "subTitle", "obj", "tbl", "chart", "clipArt", "dgm", "media", "pic":
			chain = append(chain, master.bodyStyle)
		default:
			if el.hasPH {
				chain = append(chain, master.bodyStyle)
			} else {
				chain = append(chain, master.otherStyle)
			}
		}
	}
	if hasFR && (!isPH || hasOwnStyledFR) {
		chain = append(chain, frLS)
	}
	if masterPH != nil {
		chain = append(chain, masterPH.lstStyle)
	}
	if layoutPH != nil {
		chain = append(chain, layoutPH.lstStyle)
	}
	chain = append(chain, el.lstStyle)
	return chain
}

// pptxHasVisibleRawContent 判断原始占位符元素是否包含可渲染的非空文本、动态域或图形内容
// 入参: el 待检查原始元素指针
// 返回: bool 是否包含可见内容
func pptxHasVisibleRawContent(el *pptxRawElement) bool {
	if el == nil || el.hidden {
		return false
	}
	for _, p := range el.paras {
		for _, r := range p.runs {
			if r.isField || r.isMath || strings.TrimSpace(r.text) != "" {
				return true
			}
		}
	}
	return false
}

// pptxParagraphsPlainText 将多段富文本合并为纯文本字符串
// 入参: paras 富文本段落列表
// 返回: string 按换行拼接的纯文本
func pptxParagraphsPlainText(paras []SlideParagraph) string {
	var sb strings.Builder
	for i, p := range paras {
		if i > 0 {
			sb.WriteByte('\n')
		}
		for _, r := range p.Runs {
			sb.WriteString(r.Text)
		}
	}
	return sb.String()
}

// pptxCollectElementText 递归提取单个元素及子元素的全部纯文本
// 入参: el 幻灯片元素模型, out 追加纯文本片段的切片指针
func pptxCollectElementText(el SlideElement, out *[]string) {
	pptxCollectElementTextDepth(el, out, 0)
}

// pptxCollectChartPlainText 提取图表标题、坐标轴标题、系列名与分类标签纯文本
// 入参: ch 图表模型指针, out 追加纯文本片段的切片指针
func pptxCollectChartPlainText(ch *Chart, out *[]string) {
	if ch == nil {
		return
	}
	if t := strings.TrimSpace(ch.Title); t != "" {
		*out = append(*out, t)
	}
	if t := strings.TrimSpace(ch.CategoryAxis.Title); t != "" {
		*out = append(*out, t)
	}
	if t := strings.TrimSpace(ch.ValueAxis.Title); t != "" {
		*out = append(*out, t)
	}
	if ch.SecondaryValueAxis != nil {
		if t := strings.TrimSpace(ch.SecondaryValueAxis.Title); t != "" {
			*out = append(*out, t)
		}
	}
	for _, s := range ch.Series {
		if nm := strings.TrimSpace(s.Name); nm != "" {
			*out = append(*out, nm)
		}
		for _, cat := range s.Categories {
			if cs := strings.TrimSpace(cat); cs != "" {
				*out = append(*out, cs)
			}
		}
	}
}

// pptxCollectElementTextDepth 带深度保护递归提取单个元素及子元素的全部可见纯文本（过滤隐藏元素并补齐图表文本）
// 入参: el 幻灯片元素模型, out 追加纯文本片段的切片指针, depth 当前组合递归深度
func pptxCollectElementTextDepth(el SlideElement, out *[]string, depth int) {
	pptxCollectElementTextDepthWithLimits(el, out, depth, nil)
}

// pptxCollectElementTextDepthWithLimits 在给定PPTX限额下递归提取单个元素及子元素的全部可见纯文本
// 入参: el 幻灯片元素模型, out 追加纯文本片段的切片指针, depth 当前组合递归深度, lim PPTX限额控制对象
func pptxCollectElementTextDepthWithLimits(el SlideElement, out *[]string, depth int, lim *pptxParseLimits) {
	if el.Hidden || pptxLimitsGroupDepthExceeded(lim, depth, "extract") {
		return
	}
	switch el.Kind {
	case "table":
		if el.Table != nil {
			for _, row := range el.Table.Rows {
				var rowParts []string
				for _, c := range row {
					if !c.Merged && strings.TrimSpace(c.Text) != "" {
						rowParts = append(rowParts, strings.TrimSpace(c.Text))
					}
				}
				if len(rowParts) > 0 {
					*out = append(*out, strings.Join(rowParts, "\t"))
				}
			}
		}
	case "chart":
		pptxCollectChartPlainText(el.Chart, out)
	case "group":
		for _, ch := range el.Children {
			pptxCollectElementTextDepthWithLimits(ch, out, depth+1, lim)
		}
	default:
		txt := strings.TrimSpace(pptxParagraphsPlainText(el.Paragraphs))
		if txt != "" {
			*out = append(*out, txt)
		}
	}
}

// pptxExtractSmartArtPlainText 从SmartArt数据部件提取节点纯文本供全文检索使用
// 入参: pkg 已打开的OPC容器包, sourcePart 引用SmartArt的源部件路径, relIDs SmartArt关系ID集合
// 返回: string 提取拼接后的节点纯文本
func pptxExtractSmartArtPlainText(pkg *opcPackage, sourcePart string, relIDs dmlDiagramRelIDs) string {
	if pkg == nil || relIDs.DataRID == "" {
		return ""
	}
	target, ok := pkg.resolveRel(sourcePart, relIDs.DataRID)
	if !ok || target == "" {
		return ""
	}
	data, err := pkg.readXMLPartMCE(target)
	if err != nil {
		if !errors.Is(err, ErrPartNotFound) {
			pkg.warn("parse", "smartArtMCEFailed", target, err.Error())
		}
		return ""
	}
	if len(data) == 0 {
		return ""
	}
	var parts []string
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind == xmlStart && sc.isLocal("t") {
			if s := strings.TrimSpace(sc.readElementText()); s != "" {
				parts = append(parts, s)
			}
		}
	}
	return strings.Join(parts, "\n")
}

// pptxExtractSlideTitleFromElems 直接从已解析只读幻灯片元素列表提取标题文本与纵坐标而无需深拷贝Slide模型
// 入参: elems 已解析幻灯片元素切片, index 幻灯片0基索引
// 返回: string 幻灯片标题文本, float64 标题所在纵向坐标(pt)
func pptxExtractSlideTitleFromElems(elems []*pptxResolvedElement, index int) (string, float64) {
	for _, res := range elems {
		if res == nil {
			continue
		}
		el := &res.model
		if el.Placeholder == "title" || el.Placeholder == "ctrTitle" {
			if txt := pptxFirstNonEmptyLine(pptxParagraphsPlainText(el.Paragraphs)); txt != "" {
				return txt, el.Bounds.Min.Y
			}
		}
	}
	for _, res := range elems {
		if res == nil {
			continue
		}
		el := &res.model
		low := strings.ToLower(el.Name)
		if strings.Contains(low, "title") && !strings.Contains(low, "subtitle") {
			if txt := pptxFirstNonEmptyLine(pptxParagraphsPlainText(el.Paragraphs)); txt != "" {
				return txt, el.Bounds.Min.Y
			}
		}
	}
	bestText := ""
	bestSize := -1.0
	bestY := 0.0
	for _, res := range elems {
		if res == nil || len(res.model.Paragraphs) == 0 {
			continue
		}
		el := &res.model
		txt := pptxFirstNonEmptyLine(pptxParagraphsPlainText(el.Paragraphs))
		if txt == "" {
			continue
		}
		maxSz := 0.0
		for _, p := range el.Paragraphs {
			for _, r := range p.Runs {
				if r.FontSize > maxSz {
					maxSz = r.FontSize
				}
			}
		}
		if maxSz > bestSize || (maxSz == bestSize && el.Bounds.Min.Y < bestY) {
			bestSize = maxSz
			bestText = txt
			bestY = el.Bounds.Min.Y
		}
	}
	if bestText != "" {
		return bestText, bestY
	}
	return fmt.Sprintf("Slide %d", index+1), 0
}

// pptxFirstNonEmptyLine 提取字符串中首个非空行并裁剪首尾空白
// 入参: s 原始多行字符串
// 返回: string 首个非空行文本，无非空行返回空串
func pptxFirstNonEmptyLine(s string) string {
	for _, line := range strings.Split(s, "\n") {
		if t := strings.TrimSpace(line); t != "" {
			return t
		}
	}
	return ""
}

// pptxEffectiveRunSize 计算考虑上下标缩放后的有效渲染字号与基线偏移量
// 入参: r 文本片段模型
// 返回: float64 有效渲染字号(pt), float64 基线纵向偏移(pt)
func pptxEffectiveRunSize(r SlideRun) (effSz, baseShift float64) {
	sz := r.FontSize
	if sz <= 0 {
		sz = pptxDefaultFontSizePt
	}
	if r.Baseline != 0 {
		return math.Max(sz*0.66, 4.0), -r.Baseline * sz
	}
	return sz, 0
}

// pptxMeasureTextSegment 计算含字距与上下标的文本片段排版宽度
// 入参: r 文本片段样式模型, txt 待测量的文本内容, fonts 字体目录
// 返回: float64 文本排版宽度(pt)
func pptxMeasureTextSegment(r SlideRun, txt string, fonts *fontCatalog) float64 {
	if txt == "" {
		return 0
	}
	effSz, _ := pptxEffectiveRunSize(r)
	w := 0.0
	if fonts != nil {
		if ot := pptxResolveRunOpenType(r); ot != nil {
			w = fonts.measureTextWidthWithOpenType(r.FontFamily, 0, r.Bold, r.Italic, effSz, txt, ot)
		} else {
			w = fonts.measureText(r.FontFamily, r.Bold, r.Italic, effSz, txt)
		}
	} else {
		for _, ch := range txt {
			w += estimateRuneAdvance(ch, effSz)
		}
	}
	if r.CharSpacing != 0 {
		rc := len([]rune(txt))
		if rc > 0 {
			w += float64(rc) * r.CharSpacing
		}
	}
	return math.Max(w, 0)
}

// pptxExpandRunCaps 按all/small大写变换规则将SlideRun拆分为可直接排版渲染的Run切片
// 入参: r 原始文本片段
// 返回: []SlideRun 展开大小写样式后的文本片段切片
func pptxExpandRunCaps(r SlideRun) []SlideRun {
	if r.Math != nil || r.Text == "" || r.Cap == "" || r.Cap == "none" {
		return []SlideRun{r}
	}
	if r.Cap == "all" {
		cp := r
		cp.Text = strings.ToUpper(r.Text)
		return []SlideRun{cp}
	}
	if r.Cap != "small" {
		return []SlideRun{r}
	}
	sz := r.FontSize
	if sz <= 0 {
		sz = pptxDefaultFontSizePt
	}
	var out []SlideRun
	var cur strings.Builder
	curSmall := false
	hasCur := false
	flush := func() {
		if cur.Len() == 0 {
			return
		}
		cp := r
		cp.Text = cur.String()
		if curSmall {
			cp.FontSize = math.Max(sz*0.78, 1.0)
		}
		out = append(out, cp)
		cur.Reset()
	}
	for _, ch := range r.Text {
		isLow := unicode.IsLower(ch)
		if hasCur && isLow != curSmall {
			flush()
		}
		hasCur = true
		curSmall = isLow
		if isLow {
			cur.WriteRune(unicode.ToUpper(ch))
		} else {
			cur.WriteRune(ch)
		}
	}
	flush()
	return out
}

// pptxSplitTextRunWithSpecialBreaks 在通用词元拆分基础上额外切分全角空格(U+3000)与软连字符(U+00AD)
// 入参: text 原始文本内容
// 返回: []string 切分后的词元字符串切片
func pptxSplitTextRunWithSpecialBreaks(text string) []string {
	rawSegs := splitLineBreakTokens(text)
	if !strings.ContainsRune(text, '\u3000') && !strings.ContainsRune(text, '\u00AD') {
		return rawSegs
	}
	out := make([]string, 0, len(rawSegs)+4)
	for _, seg := range rawSegs {
		if seg == "" || seg == "\r\n" || seg == "\n" || seg == "\r" || seg == "\t" || seg == " " {
			out = append(out, seg)
			continue
		}
		if !strings.ContainsRune(seg, '\u3000') && !strings.ContainsRune(seg, '\u00AD') {
			out = append(out, seg)
			continue
		}
		start := 0
		for i, ch := range seg {
			if ch == '\u3000' || ch == '\u00AD' {
				if i > start {
					out = append(out, seg[start:i])
				}
				out = append(out, string(ch))
				start = i + utf8.RuneLen(ch)
			}
		}
		if start < len(seg) {
			out = append(out, seg[start:])
		}
	}
	return out
}

// pptxSplitTokens 按给定行宽上限拆分段落词元并同步按maxW约束OMML块级公式尺寸
// 入参: runs 段落文本片段切片, fonts 字体目录, maxW 当前行最大可用宽度(pt，小于等于0表示不限宽)
// 返回: []pptxTextToken 折行最小排版单元列表
func pptxSplitTokens(runs []SlideRun, fonts *fontCatalog, maxW float64) []pptxTextToken {
	var tokens []pptxTextToken
	for _, rawRun := range runs {
		if rawRun.Math != nil {
			sz := rawRun.FontSize
			if sz <= 0 {
				sz = pptxDefaultFontSizePt
			}
			var w, asc, desc float64
			if maxW > 0 {
				w, asc, desc = measureOMMLWithPropsMaxWidth(rawRun.Math.resolvedNode(), fonts, sz, rawRun.Color, maxW, nil)
			} else {
				w, asc, desc = measureOMML(rawRun.Math.resolvedNode(), fonts, sz, rawRun.Color)
			}
			tokens = append(tokens, pptxTextToken{
				text:    rawRun.Text,
				run:     rawRun,
				width:   w,
				ascent:  asc,
				descent: desc,
				isMath:  true,
			})
			continue
		}
		expanded := pptxExpandRunCaps(rawRun)
		for _, run := range expanded {
			if run.Text == "" {
				continue
			}
			segs := pptxSplitTextRunWithSpecialBreaks(run.Text)
			for i := 0; i < len(segs); i++ {
				seg := segs[i]
				if seg == "" {
					continue
				}
				if seg == "\r\n" || seg == "\n" || seg == "\r" {
					tokens = append(tokens, pptxTextToken{text: "\n", run: run})
					continue
				}
				if seg == "\t" {
					tokens = append(tokens, pptxTextToken{text: "\t", run: run, isTab: true, space: true})
					continue
				}
				if seg == "\u00AD" {
					tokens = append(tokens, pptxTextToken{text: "\u00AD", run: run, isSoftHyphen: true})
					continue
				}
				if seg == "\u3000" {
					tokens = append(tokens, pptxTextToken{text: seg, run: run, width: pptxMeasureTextSegment(run, seg, fonts), space: true})
					continue
				}
				if seg == " " {
					var sb strings.Builder
					sb.WriteString(seg)
					for i+1 < len(segs) && segs[i+1] == " " {
						i++
						sb.WriteString(segs[i])
					}
					sp := sb.String()
					tokens = append(tokens, pptxTextToken{text: sp, run: run, width: pptxMeasureTextSegment(run, sp, fonts), space: true})
					continue
				}
				tokens = append(tokens, pptxTextToken{text: seg, run: run, width: pptxMeasureTextSegment(run, seg, fonts)})
			}
		}
	}
	return tokens
}

// pptxDetectBulletImageFormat 识别图片项目符号格式（优先支持SVG矢量与扩展名/魔数探测）
// 入参: target OPC目标部件路径, data 图像原始字节
// 返回: string 小写图像格式名
func pptxDetectBulletImageFormat(target string, data []byte) string {
	if strings.EqualFold(path.Ext(target), ".svg") || pptxIsSVGBytes(data) {
		return "svg"
	}
	if fmtName := baseimg.Detect(data); fmtName != "" {
		return fmtName
	}
	ext := strings.ToLower(strings.TrimPrefix(path.Ext(target), "."))
	if ext == "jpg" {
		return "jpeg"
	}
	return ext
}

// pptxIsSVGBytes 判断字节片段是否为SVG矢量文档
// 入参: data 待检测原始字节
// 返回: bool 是否为SVG文档
func pptxIsSVGBytes(data []byte) bool {
	if len(data) == 0 {
		return false
	}
	n := min(len(data), 512)
	head := bytes.ToLower(bytes.TrimSpace(data[:n]))
	return bytes.Contains(head, []byte("<svg"))
}

// pptxParseSVGLength 解析SVG长度属性值并剥离常见CSS单位
// 入参: raw SVG长度属性字符串
// 返回: float64 数值, bool 是否有效正值
func pptxParseSVGLength(raw string) (float64, bool) {
	s := strings.TrimSpace(raw)
	if s == "" || strings.HasSuffix(s, "%") {
		return 0, false
	}
	for _, suf := range []string{"px", "pt", "mm", "cm", "in", "pc", "em", "ex"} {
		if strings.HasSuffix(strings.ToLower(s), suf) {
			s = strings.TrimSpace(s[:len(s)-len(suf)])
			break
		}
	}
	v, err := strconv.ParseFloat(s, 64)
	if err != nil || math.IsNaN(v) || math.IsInf(v, 0) || v <= 0 {
		return 0, false
	}
	return v, true
}

// pptxMeasureSVGAspect 从SVG根节点的viewBox或width/height属性解析精确宽高比
// 入参: data SVG原始字节
// 返回: float64 宽高比, bool 是否解析成功
func pptxMeasureSVGAspect(data []byte) (float64, bool) {
	if !pptxIsSVGBytes(data) {
		return 0, false
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("svg") {
			if vb := strings.TrimSpace(sc.attrValue("viewBox")); vb != "" {
				norm := strings.ReplaceAll(vb, ",", " ")
				fields := strings.Fields(norm)
				if len(fields) == 4 {
					vw, errW := strconv.ParseFloat(fields[2], 64)
					vh, errH := strconv.ParseFloat(fields[3], 64)
					if errW == nil && errH == nil && vw > 0 && vh > 0 && isFiniteFloat(vw) && isFiniteFloat(vh) {
						return vw / vh, true
					}
				}
			}
			w, okW := pptxParseSVGLength(sc.attrValue("width"))
			h, okH := pptxParseSVGLength(sc.attrValue("height"))
			if okW && okH {
				return w / h, true
			}
			break
		}
	}
	return 0, false
}

// pptxMeasureBulletImageAspect 读取图片项目符号原始宽高比（支持SVG viewBox与光栅图探测）并在解析失败时返回1.0
// 入参: data 项目符号图像字节
// 返回: float64 图像宽高比
func pptxMeasureBulletImageAspect(data []byte) float64 {
	if len(data) == 0 {
		return 1.0
	}
	if asp, ok := pptxMeasureSVGAspect(data); ok && asp > 0 {
		return asp
	}
	if info, err := baseimg.Probe(data); err == nil && info.Width > 0 && info.Height > 0 {
		return float64(info.Width) / float64(info.Height)
	}
	if cfg, _, err := baseimg.DecodeConfig(data); err == nil && cfg.Width > 0 && cfg.Height > 0 {
		return float64(cfg.Width) / float64(cfg.Height)
	}
	return 1.0
}

// pptxShapeVisualRTLSegment 对单个RTL逻辑文本切片执行阿拉伯语连写塑形、括号镜像与单次视觉反转
// 入参: seg 逻辑顺序RTL文本切片
// 返回: string 视觉顺序重排后的文本
func pptxShapeVisualRTLSegment(seg string) string {
	if seg == "" {
		return ""
	}
	shaped := shapeArabicPresentationForms(seg)
	clusters := splitGraphemeClusters(shaped)
	n := len(clusters)
	if n == 0 {
		return ""
	}
	for i := 0; i < n; i++ {
		clusters[i] = mirrorBiDiBrackets(clusters[i])
	}
	for l, r := 0, n-1; l < r; l, r = l+1, r-1 {
		clusters[l], clusters[r] = clusters[r], clusters[l]
	}
	var sb strings.Builder
	sb.Grow(len(shaped))
	for _, cl := range clusters {
		sb.WriteString(cl)
	}
	return sb.String()
}

// pptxApplyLineBiDi 对含RTL文本或RTL属性的视觉行按UAX #9跨Run统一重排并避免二次反转
// 入参: vl 待重排的视觉行指针, fonts 字体目录
func pptxApplyLineBiDi(vl *pptxVisualLine, fonts *fontCatalog) {
	if vl == nil || len(vl.runs) == 0 {
		return
	}
	need := vl.rtl
	for _, vr := range vl.runs {
		if !need && !vr.isTab && !vr.isMath && ((vr.run.RTL != nil && *vr.run.RTL) || containsRTLRune(vr.text)) {
			need = true
			break
		}
	}
	if !need {
		return
	}
	texts := make([]string, len(vl.runs))
	runRTL := make([]bool, len(vl.runs))
	for i, vr := range vl.runs {
		if vr.run.RTL != nil {
			runRTL[i] = *vr.run.RTL
		} else {
			runRTL[i] = vl.rtl
		}
		if vr.isTab || vr.isMath {
			texts[i] = "\uFFFC"
		} else {
			texts[i] = vr.text
		}
	}
	spans := reorderBidiRuns(texts, runRTL, vl.rtl)
	if len(spans) == 0 {
		return
	}
	out := make([]pptxVisualRun, 0, len(spans))
	totalW := 0.0
	for _, sp := range spans {
		if sp.runIdx < 0 || sp.runIdx >= len(vl.runs) {
			continue
		}
		orig := vl.runs[sp.runIdx]
		if orig.isTab || orig.isMath {
			out = append(out, orig)
			totalW += orig.width + orig.leadingShift
			continue
		}
		src := texts[sp.runIdx]
		if sp.start < 0 || sp.end > len(src) || sp.start >= sp.end {
			continue
		}
		seg := src[sp.start:sp.end]
		visText := seg
		if sp.rtl {
			visText = pptxShapeVisualRTLSegment(seg)
		}
		if visText == "" {
			continue
		}
		w := pptxMeasureTextSegment(orig.run, visText, fonts)
		out = append(out, pptxVisualRun{
			text:    visText,
			run:     orig.run,
			width:   w,
			ascent:  orig.ascent,
			descent: orig.descent,
		})
		totalW += w
	}
	if len(out) > 0 {
		vl.runs = out
		vl.width = totalW
	}
}

// pptxResolveTabWidth 按悬挂缩进隐式制表位、段落自定义tabLst或defTabSz计算当前制表符的精确水平跳距并完整测量制表段宽度
// 入参: curX 当前行内水平坐标(pt), maxW 当前栏最大宽度(pt), para 所属段落模型, tokens 当前段落分词序列, tabIdx 制表符在分词序列中的索引, fonts 字体目录
// 返回: float64 制表符水平跳距(pt)
func pptxResolveTabWidth(curX, maxW float64, para SlideParagraph, tokens []pptxTextToken, tabIdx int, fonts *fontCatalog) float64 {
	_ = maxW
	defTab := para.DefaultTabSize
	if defTab <= 0 {
		defTab = pptxDefaultTabSizePt
	}
	var targetPos float64
	align := "l"
	found := false
	for _, ts := range para.TabStops {
		if ts.Pos > curX+0.5 {
			targetPos = ts.Pos
			align = ts.Align
			found = true
			break
		}
	}
	if para.IndentLeft > curX+0.5 && (!found || para.IndentLeft < targetPos-0.5) {
		targetPos = para.IndentLeft
		align = "l"
		found = true
	}
	if !found {
		targetPos = (math.Floor(curX/defTab+1e-4) + 1.0) * defTab
	}
	if align == "l" || align == "" {
		return math.Max(targetPos-curX, 0)
	}
	segW := 0.0
	preDecW := 0.0
	seenDec := false
	for k := tabIdx + 1; k < len(tokens); k++ {
		tk := tokens[k]
		if tk.isTab || tk.text == "\n" {
			break
		}
		segW += tk.width
		if align == "dec" && !seenDec {
			if dot := strings.IndexByte(tk.text, '.'); dot >= 0 {
				preDecW += pptxMeasureTextSegment(tk.run, tk.text[:dot], fonts)
				seenDec = true
			} else {
				preDecW += tk.width
			}
		}
	}
	switch align {
	case "r":
		return math.Max(targetPos-segW-curX, 0)
	case "ctr":
		return math.Max(targetPos-segW*0.5-curX, 0)
	case "dec":
		if !seenDec {
			preDecW = segW
		}
		return math.Max(targetPos-preDecW-curX, 0)
	}
	return math.Max(targetPos-curX, 0)
}

// pptxScaleParagraphs 按给定字号缩放比与安全行距缩减比例派生用于normAutofit迭代排版的新段落切片
// 入参: paras 原始富文本段落列表, fontScale 字号缩放比例, lnSpcRed 行距缩减比例
// 返回: []SlideParagraph 缩放派生后的新段落切片
func pptxScaleParagraphs(paras []SlideParagraph, fontScale, lnSpcRed float64) []SlideParagraph {
	if fontScale == 1.0 && lnSpcRed == 0 {
		return paras
	}
	out := make([]SlideParagraph, len(paras))
	for i, p := range paras {
		cp := p
		if fontScale != 1.0 {
			if cp.SpaceBeforePct <= 0 || math.Abs(cp.SpaceBefore-cp.spaceBeforeSnap) >= 1e-4 {
				cp.SpaceBefore *= fontScale
			}
			if cp.SpaceAfterPct <= 0 || math.Abs(cp.SpaceAfter-cp.spaceAfterSnap) >= 1e-4 {
				cp.SpaceAfter *= fontScale
			}
			if cp.LineSpacingPt > 0 {
				cp.LineSpacingPt *= fontScale
			}
			if cp.BulletSizePt > 0 {
				cp.BulletSizePt *= fontScale
			}
			if cp.EndParaFontSize > 0 {
				cp.EndParaFontSize = math.Max(cp.EndParaFontSize*fontScale, 1.0)
			}
		}
		if lnSpcRed > 0 && cp.LineSpacingPt <= 0 {
			ls := cp.LineSpacing
			if ls <= 0 {
				ls = pptxDefaultLineSpacing
			}
			if ls > 1.0 {
				red := math.Min(math.Max(lnSpcRed, 0), 1.0)
				cp.LineSpacing = 1.0 + (ls-1.0)*(1.0-red)
			}
		}
		if len(p.Runs) > 0 {
			cp.Runs = make([]SlideRun, len(p.Runs))
			for j, r := range p.Runs {
				cr := r
				if cr.FontSize <= 0 {
					cr.FontSize = pptxDefaultFontSizePt
				}
				cr.FontSize = math.Max(cr.FontSize*fontScale, 1.0)
				cr.CharSpacing *= fontScale
				cp.Runs[j] = cr
			}
		}
		out[i] = cp
	}
	return out
}

// pptxRunLineMetrics 计算单个文本片段含上下标偏移的行度量五元组
// 入参: r 文本片段模型, fonts 字体目录
// 返回: [5]float64 依次为原始上升部、原始下降部、行间隙、含上下标盒上升部、含上下标盒下降部
func pptxRunLineMetrics(r SlideRun, fonts *fontCatalog) [5]float64 {
	effSz, shift := pptxEffectiveRunSize(r)
	var rawAsc, rawDesc, gap float64
	if fonts != nil {
		rawAsc, rawDesc, gap = fonts.lineMetrics(r.FontFamily, r.Bold, r.Italic, effSz)
	} else {
		rawAsc, rawDesc, gap = effSz*0.85, effSz*0.20, effSz*0.15
	}
	boxAsc, boxDesc := rawAsc, rawDesc
	if shift < 0 {
		boxAsc = math.Max(rawAsc, rawAsc-shift)
	} else if shift > 0 {
		boxDesc = math.Max(rawDesc, rawDesc+shift)
	}
	return [5]float64{rawAsc, rawDesc, gap, boxAsc, boxDesc}
}

// pptxTokenLineMetrics 计算单个横排词元的行度量五元组
// 入参: tok 待测量词元, fonts 字体目录
// 返回: [5]float64 依次为原始上升部、原始下降部、行间隙、含上下标盒上升部、含上下标盒下降部
func pptxTokenLineMetrics(tok pptxTextToken, fonts *fontCatalog) [5]float64 {
	if tok.isMath {
		return [5]float64{tok.ascent, tok.descent, 0, tok.ascent, tok.descent}
	}
	return pptxRunLineMetrics(tok.run, fonts)
}

// pptxSameRunStyle 判断两个横排文本片段是否具备可合并的完全相同样式
// 入参: a/b 待比较的两个文本片段
// 返回: bool 样式完全一致时返回true
func pptxSameRunStyle(a, b SlideRun) bool {
	if a.Math != nil || b.Math != nil {
		return false
	}
	if a.Fill != nil || b.Fill != nil || a.Stroke != nil || b.Stroke != nil || a.Effects != nil || b.Effects != nil {
		return false
	}
	if (a.Highlight == nil) != (b.Highlight == nil) || (a.Highlight != nil && *a.Highlight != *b.Highlight) {
		return false
	}
	if (a.UnderlineColor == nil) != (b.UnderlineColor == nil) || (a.UnderlineColor != nil && *a.UnderlineColor != *b.UnderlineColor) {
		return false
	}
	if !equalOpenTypeFeatures(a.OpenType, b.OpenType) {
		return false
	}
	return a.FontFamily == b.FontFamily && a.FontSize == b.FontSize && a.Lang == b.Lang && a.Bold == b.Bold && a.Italic == b.Italic && a.Underline == b.Underline && a.UnderlineStyle == b.UnderlineStyle && a.Strikeout == b.Strikeout && a.DoubleStrike == b.DoubleStrike && a.Baseline == b.Baseline && a.CharSpacing == b.CharSpacing && a.Kern == b.Kern && a.NormalizeH == b.NormalizeH && a.Kumimoji == b.Kumimoji && a.Color == b.Color && a.NoFill == b.NoFill && a.LinkURI == b.LinkURI
}

// pptxComputePairShift 计算相邻东亚标点对之间的挤压偏移量
// 入参: vl 当前视觉行, tok 即将追加的词元
// 返回: float64 挤压负偏移量(pt)
func pptxComputePairShift(vl *pptxVisualLine, tok pptxTextToken) float64 {
	if tok.isTab || tok.isMath || tok.space || tok.text == "" || len(vl.runs) == 0 {
		return 0
	}
	prev := vl.runs[len(vl.runs)-1]
	if prev.isTab || prev.isMath || (prev.text == "" && len(prev.textBuf) == 0) {
		return 0
	}
	var prevR rune
	if len(prev.textBuf) > 0 {
		prevR, _ = utf8.DecodeLastRune(prev.textBuf)
	} else {
		prevR, _ = utf8.DecodeLastRuneInString(prev.text)
	}
	curR, _ := utf8.DecodeRuneInString(tok.text)
	if prevR == utf8.RuneError || curR == utf8.RuneError || prevR == ' ' || curR == ' ' {
		return 0
	}
	effSz, _ := pptxEffectiveRunSize(tok.run)
	prevSz, _ := pptxEffectiveRunSize(prev.run)
	refSz := math.Min(effSz, prevSz)
	if comp := cjkPunctCompressionWithMode(prevR, curR, refSz, "compressPunctuation"); comp > 0 {
		return -math.Min(comp, tok.width*0.48)
	}
	return 0
}

// pptxAppendVisualRun 将词元按给定行度量合并或追加至当前视觉行
// 入参: vl 目标视觉行, tok 待追加词元, m 行度量五元组
func pptxAppendVisualRun(vl *pptxVisualLine, tok pptxTextToken, m [5]float64) {
	rawAsc, rawDesc, gap, boxAsc, boxDesc := m[0], m[1], m[2], m[3], m[4]
	if boxAsc > vl.ascent {
		vl.ascent = boxAsc
	}
	if boxDesc > vl.descent {
		vl.descent = boxDesc
	}
	if gap > vl.lineGap {
		vl.lineGap = gap
	}
	shift := pptxComputePairShift(vl, tok)
	if shift == 0 && !tok.isTab && !tok.isMath && len(vl.runs) > 0 && !vl.runs[len(vl.runs)-1].isTab && !vl.runs[len(vl.runs)-1].isMath && pptxSameRunStyle(vl.runs[len(vl.runs)-1].run, tok.run) {
		last := &vl.runs[len(vl.runs)-1]
		if len(last.textBuf) == 0 && last.text != "" {
			last.textBuf = make([]byte, 0, len(last.text)+len(tok.text)+16)
			last.textBuf = append(last.textBuf, last.text...)
			last.text = ""
		}
		last.textBuf = append(last.textBuf, tok.text...)
		last.width += tok.width
		if rawAsc > last.ascent {
			last.ascent = rawAsc
		}
		if rawDesc > last.descent {
			last.descent = rawDesc
		}
	} else {
		vl.runs = append(vl.runs, pptxVisualRun{text: tok.text, run: tok.run, width: tok.width, leadingShift: shift, ascent: rawAsc, descent: rawDesc, isTab: tok.isTab, isMath: tok.isMath})
	}
	vl.width += tok.width + shift
}

// pptxPopLineTailToken 从当前视觉行末尾弹出单个禁则携行词元
// 入参: vl 目标视觉行, allowWordSplit 是否允许按字素簇切分西文词, fonts 字体目录
// 返回: pptxTextToken 弹出的尾部词元, bool 是否弹出成功
func pptxPopLineTailToken(vl *pptxVisualLine, allowWordSplit bool, fonts *fontCatalog) (pptxTextToken, bool) {
	if len(vl.runs) == 0 {
		return pptxTextToken{}, false
	}
	last := &vl.runs[len(vl.runs)-1]
	if len(last.textBuf) > 0 {
		last.text = string(last.textBuf)
		last.textBuf = nil
	}
	if last.isTab || last.isMath || last.text == "" {
		return pptxTextToken{}, false
	}
	var parts []string
	if allowWordSplit {
		parts = splitGraphemeClusters(last.text)
	} else {
		parts = splitLineBreakTokens(last.text)
	}
	if len(parts) == 0 || (len(parts) == 1 && len(vl.runs) == 1) {
		return pptxTextToken{}, false
	}
	tail := parts[len(parts)-1]
	tw := pptxMeasureTextSegment(last.run, tail, fonts)
	if len(parts) == 1 {
		vl.width -= last.width + last.leadingShift
		if vl.width < 0 {
			vl.width = 0
		}
		runCopy := last.run
		vl.runs = vl.runs[:len(vl.runs)-1]
		return pptxTextToken{text: tail, run: runCopy, width: tw}, true
	}
	head := strings.Join(parts[:len(parts)-1], "")
	hw := pptxMeasureTextSegment(last.run, head, fonts)
	delta := last.width - hw
	last.text = head
	last.width = hw
	vl.width -= delta
	if vl.width < 0 {
		vl.width = 0
	}
	return pptxTextToken{text: tail, run: last.run, width: tw}, true
}

// pptxLineLastRune 获取当前视觉行末尾有效字符
// 入参: vl 目标视觉行
// 返回: rune 末尾字符, bool 是否存在有效字符
func pptxLineLastRune(vl *pptxVisualLine) (rune, bool) {
	if len(vl.runs) == 0 {
		return 0, false
	}
	last := vl.runs[len(vl.runs)-1]
	if last.isTab || last.isMath || (last.text == "" && len(last.textBuf) == 0) {
		return 0, false
	}
	var r rune
	if len(last.textBuf) > 0 {
		r, _ = utf8.DecodeLastRune(last.textBuf)
	} else {
		r, _ = utf8.DecodeLastRuneInString(last.text)
	}
	if r == utf8.RuneError {
		return 0, false
	}
	return r, true
}

// pptxScaleParagraphForAutofit 按normAutofit缩放比与行距缩减比生成调整后的段落参数副本
// 入参: origPara 原始段落模型, fontScale 字号缩放比, lnSpcRed 行距缩减比
// 返回: SlideParagraph 缩放后的段落参数副本
func pptxScaleParagraphForAutofit(origPara SlideParagraph, fontScale, lnSpcRed float64) SlideParagraph {
	para := origPara
	if fontScale != 1.0 {
		if para.SpaceBeforePct <= 0 || math.Abs(para.SpaceBefore-para.spaceBeforeSnap) >= 1e-4 {
			para.SpaceBefore *= fontScale
		}
		if para.SpaceAfterPct <= 0 || math.Abs(para.SpaceAfter-para.spaceAfterSnap) >= 1e-4 {
			para.SpaceAfter *= fontScale
		}
		if para.LineSpacingPt > 0 {
			para.LineSpacingPt *= fontScale
		}
		if para.BulletSizePt > 0 {
			para.BulletSizePt *= fontScale
		}
		if para.EndParaFontSize > 0 {
			para.EndParaFontSize = math.Max(para.EndParaFontSize*fontScale, 1.0)
		}
	}
	if lnSpcRed > 0 && para.LineSpacingPt <= 0 {
		ls := para.LineSpacing
		if ls <= 0 {
			ls = pptxDefaultLineSpacing
		}
		red := math.Min(math.Max(lnSpcRed, 0), 0.9)
		para.LineSpacing = math.Max(ls-red, 0.5)
	}
	return para
}

// pptxScaleBaseRun 按normAutofit字号缩放比计算预分词基准片段的有效样式副本
// 入参: baseRun 基准文本片段, origFontSize 原始字号(pt), smallCap 是否为小型大写缩小段, fontScale 字号缩放比
// 返回: SlideRun 缩放后的文本片段样式
func pptxScaleBaseRun(baseRun SlideRun, origFontSize float64, smallCap bool, fontScale float64) SlideRun {
	r := baseRun
	baseSz := math.Max(origFontSize*fontScale, 1.0)
	if smallCap {
		r.FontSize = math.Max(baseSz*0.78, 1.0)
	} else {
		r.FontSize = baseSz
	}
	r.CharSpacing *= fontScale
	return r
}

// pptxIsKinsokuLineStart 按演示文稿strictFirstAndLastChars级别判断字符是否禁止出现在行首
// 入参: r 目标码点, nonStrict 是否禁用严格行首尾禁则
// 返回: bool 是否禁止出现在行首
func pptxIsKinsokuLineStart(r rune, nonStrict bool) bool {
	if !isKinsokuLineStartForbidden(r) {
		return false
	}
	if nonStrict {
		switch r {
		case '・', 'ー', '々', 'ヾ', 'ヽ', 'ゞ', 'ゝ', 'ぁ', 'ぃ', 'ぅ', 'ぇ', 'ぉ', 'っ', 'ゃ', 'ゅ', 'ょ', 'ァ', 'ィ', 'ゥ', 'ェ', 'ォ', 'ッ', 'ャ', 'ュ', 'ョ':
			return false
		}
	}
	return true
}

// pptxLayoutParagraphsCore 执行带兼容行距与严格禁则开关的横排富文本折行核心实现
// 入参: origParas 待排版富文本段落列表, base 可选1pt基准缓存切片, fontScale 字号缩放比, lnSpcRed 行距缩减比, maxW 单栏最大可用宽度(pt), wrap 是否启用自动折行, spcFirstLast 首末段是否生效段前段后距, compatLnSpc 是否启用compatLnSpc兼容行距, nonStrictKinsoku 是否关闭严格行首尾禁则, fonts 字体目录
// 返回: []pptxVisualLine 折行后的视觉行列表, float64 排版总高度(pt)
func pptxLayoutParagraphsCore(origParas []SlideParagraph, base []pptxBasePara, fontScale, lnSpcRed, maxW float64, wrap, spcFirstLast, compatLnSpc, nonStrictKinsoku bool, fonts *fontCatalog) ([]pptxVisualLine, float64) {
	var lines []pptxVisualLine
	totalH := 0.0
	useCache := base != nil
	for pi, origPara := range origParas {
		var bp pptxBasePara
		para := origPara
		if useCache {
			bp = base[pi]
			para = pptxScaleParagraphForAutofit(origPara, fontScale, lnSpcRed)
		}
		defaultSz := pptxDefaultFontSizePt
		defaultFam := para.EndParaFontFamily
		if useCache {
			defaultFam = bp.defaultFam
		}
		if para.EndParaFontSize > 0 {
			defaultSz = para.EndParaFontSize
		}
		var bulletRun SlideRun
		if len(para.Runs) > 0 {
			firstR := para.Runs[0]
			if useCache {
				firstSz := firstR.FontSize
				if firstSz <= 0 {
					firstSz = pptxDefaultFontSizePt
				}
				defaultSz = math.Max(firstSz*fontScale, 1.0)
			} else {
				if firstR.FontSize > 0 {
					defaultSz = firstR.FontSize
				}
				if defaultFam == "" {
					defaultFam = firstR.FontFamily
				}
			}
			bulletRun = SlideRun{Lang: firstR.Lang, FontFamily: firstR.FontFamily, Color: firstR.Color}
			if para.BulletColor == nil {
				bulletRun.NoFill = firstR.NoFill
				bulletRun.UseGroupFill = firstR.UseGroupFill
				bulletRun.Fill = cloneScenePaintPtr(firstR.Fill)
				bulletRun.Stroke = cloneSceneStrokePtr(firstR.Stroke)
				bulletRun.Effects = cloneSceneEffectsPtr(firstR.Effects)
			}
			if para.BulletBold != nil {
				bulletRun.Bold = *para.BulletBold
			} else if para.BulletAutoType != "" {
				bulletRun.Bold = firstR.Bold
			}
			if para.BulletItalic != nil {
				bulletRun.Italic = *para.BulletItalic
			} else if para.BulletAutoType != "" {
				bulletRun.Italic = firstR.Italic
			}
		} else {
			bulletRun = SlideRun{FontFamily: defaultFam, Color: gfxgo.Black}
			if para.BulletBold != nil {
				bulletRun.Bold = *para.BulletBold
			}
			if para.BulletItalic != nil {
				bulletRun.Italic = *para.BulletItalic
			}
		}
		if para.BulletFont != "" {
			bulletRun.FontFamily = para.BulletFont
		}
		if para.BulletColor != nil {
			bulletRun.Color = *para.BulletColor
		}
		bSz := defaultSz
		if para.BulletSizePt > 0 {
			bSz = para.BulletSizePt
		} else if para.BulletSizePct > 0 {
			bSz = defaultSz * para.BulletSizePct
		}
		bulletRun.FontSize = bSz
		hasBullet := para.Bullet != "" || len(para.BulletImage) > 0
		bulletAspect := 1.0
		if useCache {
			bulletAspect = bp.bulletAspect
		} else if len(para.BulletImage) > 0 {
			bulletAspect = pptxMeasureBulletImageAspect(para.BulletImage)
		}
		eaLnBrk := para.EastAsianLineBreak == nil || *para.EastAsianLineBreak
		paraStartIdx := len(lines)
		finalizeLine := func(vl *pptxVisualLine) {
			for i := range vl.runs {
				if len(vl.runs[i].textBuf) > 0 {
					vl.runs[i].text = string(vl.runs[i].textBuf)
					vl.runs[i].textBuf = nil
				}
			}
			for len(vl.runs) > 0 {
				last := &vl.runs[len(vl.runs)-1]
				if last.isTab || last.isMath {
					break
				}
				trimmed := strings.TrimRight(last.text, " ")
				if len(trimmed) == len(last.text) {
					break
				}
				if trimmed == "" {
					vl.width -= last.width + last.leadingShift
					vl.runs = vl.runs[:len(vl.runs)-1]
					continue
				}
				nw := pptxMeasureTextSegment(last.run, trimmed, fonts)
				vl.width -= last.width - nw
				last.text = trimmed
				last.width = nw
				break
			}
			if vl.width < 0 {
				vl.width = 0
			}
			lineMaxSz := 0.0
			for _, vr := range vl.runs {
				if vr.isTab {
					continue
				}
				effSz, _ := pptxEffectiveRunSize(vr.run)
				if effSz > lineMaxSz {
					lineMaxSz = effSz
				}
			}
			if lineMaxSz <= 0 {
				lineMaxSz = defaultSz
			}
			vl.maxFontSize = lineMaxSz
			if vl.ascent <= 0 && vl.descent <= 0 {
				if useCache {
					vl.ascent = bp.defAsc1 * defaultSz
					vl.descent = bp.defDesc1 * defaultSz
					vl.lineGap = bp.defGap1 * defaultSz
				} else if fonts != nil && defaultFam != "" {
					vl.ascent, vl.descent, vl.lineGap = fonts.lineMetrics(defaultFam, false, false, defaultSz)
				} else {
					vl.ascent = defaultSz * 0.85
					vl.descent = defaultSz * 0.20
					vl.lineGap = defaultSz * 0.15
				}
			}
			if para.LineSpacingPt > 0 {
				vl.height = para.LineSpacingPt
			} else {
				naturalH := math.Max(vl.ascent+vl.descent+vl.lineGap, lineMaxSz*1.1)
				if compatLnSpc {
					naturalH = math.Max(vl.ascent+vl.descent+vl.lineGap, lineMaxSz*1.2)
				}
				lineSpc := para.LineSpacing
				if lineSpc <= 0 {
					lineSpc = pptxDefaultLineSpacing
				}
				if vl.lastInPara && lineSpc > 1.0 && !compatLnSpc {
					vl.height = naturalH
				} else {
					vl.height = naturalH * lineSpc
				}
			}
			pptxApplyLineBiDi(vl, fonts)
		}
		var tokens []pptxTextToken
		var tokMetrics [][5]float64
		mathMaxW := math.Max(maxW-math.Max(para.IndentLeft+para.FirstLine, 0)-math.Max(para.IndentRight, 0), 1)
		if useCache {
			if len(bp.tokens) > 0 {
				tokens = make([]pptxTextToken, len(bp.tokens))
				tokMetrics = make([][5]float64, len(bp.tokens))
				for ti, bt := range bp.tokens {
					sr := pptxScaleBaseRun(bt.baseRun, bt.origFontSize, bt.smallCap, fontScale)
					if bt.isMath {
						w, asc, desc := measureOMMLWithPropsMaxWidth(sr.Math.resolvedNode(), fonts, sr.FontSize, sr.Color, mathMaxW, nil)
						tokens[ti] = pptxTextToken{text: bt.text, run: sr, width: w, ascent: asc, descent: desc, isMath: true}
						tokMetrics[ti] = [5]float64{asc, desc, 0, asc, desc}
						continue
					}
					effSz, shift := pptxEffectiveRunSize(sr)
					rawAsc := bt.asc1 * effSz
					rawDesc := bt.desc1 * effSz
					gap := bt.gap1 * effSz
					boxAsc, boxDesc := rawAsc, rawDesc
					if shift < 0 {
						boxAsc = math.Max(rawAsc, rawAsc-shift)
					} else if shift > 0 {
						boxDesc = math.Max(rawDesc, rawDesc+shift)
					}
					tokMetrics[ti] = [5]float64{rawAsc, rawDesc, gap, boxAsc, boxDesc}
					if bt.text == "\n" {
						tokens[ti] = pptxTextToken{text: "\n", run: sr}
						continue
					}
					if bt.isTab {
						tokens[ti] = pptxTextToken{text: "\t", run: sr, isTab: true, space: true}
						continue
					}
					if bt.isSoftHyphen {
						tokens[ti] = pptxTextToken{text: "\u00AD", run: sr, isSoftHyphen: true}
						continue
					}
					var w float64
					if bt.hasKernThreshold {
						w = pptxMeasureTextSegment(sr, bt.text, fonts)
					} else {
						w = math.Max(bt.widthPerPt*effSz+float64(bt.runeCount)*sr.CharSpacing, 0)
					}
					tokens[ti] = pptxTextToken{text: bt.text, run: sr, width: w, space: bt.space}
				}
			}
		} else {
			tokens = pptxSplitTokens(para.Runs, fonts, mathMaxW)
		}
		if len(tokens) == 0 {
			vl := pptxVisualLine{
				paraIdx:        pi,
				align:          para.Align,
				fontAlign:      para.FontAlign,
				rtl:            para.RTL,
				indent:         math.Max(para.IndentLeft+para.FirstLine, 0),
				indentRight:    math.Max(para.IndentRight, 0),
				lastInPara:     true,
				lineSpacingPts: para.LineSpacingPt,
			}
			finalizeLine(&vl)
			lines = append(lines, vl)
			totalH += vl.height
		} else {
			firstLine := true
			bulletX := math.Max(para.IndentLeft+para.FirstLine, 0)
			textIndent := bulletX
			if hasBullet {
				glyphW := bSz * 0.7
				if len(para.BulletImage) > 0 {
					glyphW = bSz * 0.85 * bulletAspect
				} else if useCache {
					glyphW = bp.bulletWPerPt * bSz
				} else if fonts != nil {
					glyphW = fonts.measureText(bulletRun.FontFamily, bulletRun.Bold, bulletRun.Italic, bSz, para.Bullet)
				} else {
					glyphW = pptxMeasureTextSegment(bulletRun, para.Bullet, nil)
				}
				bulletEnd := bulletX + glyphW + bSz*0.25
				if para.FirstLine < 0 {
					if para.IndentLeft >= bulletX+glyphW-0.5 {
						textIndent = para.IndentLeft
					} else {
						snapped := 0.0
						for _, ts := range para.TabStops {
							if ts.Pos > bulletEnd-0.5 {
								snapped = ts.Pos
								break
							}
						}
						if snapped == 0 {
							defTab := para.DefaultTabSize
							if defTab <= 0 {
								defTab = pptxDefaultTabSizePt
							}
							snapped = math.Ceil((bulletEnd-0.5)/defTab) * defTab
						}
						if snapped > 0 && (maxW <= 32 || snapped <= maxW-16) {
							textIndent = math.Max(snapped, bulletEnd)
						} else {
							textIndent = math.Max(para.IndentLeft, bulletEnd)
						}
					}
				} else {
					textIndent = bulletEnd
				}
			}
			vl := pptxVisualLine{
				paraIdx:        pi,
				align:          para.Align,
				fontAlign:      para.FontAlign,
				rtl:            para.RTL,
				indent:         textIndent,
				indentRight:    math.Max(para.IndentRight, 0),
				lineSpacingPts: para.LineSpacingPt,
			}
			if hasBullet {
				vl.bulletX = bulletX
				vl.bullet = para.Bullet
				vl.bulletRun = bulletRun
				vl.bulletImg = para.BulletImage
				vl.bulletImgFmt = para.BulletImageFormat
				vl.bulletSize = bSz
				vl.bulletAspect = bulletAspect
			}
			flushLine := func(isLast, isSoftBreak bool) {
				vl.lastInPara = isLast
				vl.softBreak = isSoftBreak
				finalizeLine(&vl)
				lines = append(lines, vl)
				totalH += vl.height
				firstLine = false
				nextIndent := math.Max(para.IndentLeft, 0)
				vl = pptxVisualLine{
					paraIdx:        pi,
					align:          para.Align,
					fontAlign:      para.FontAlign,
					rtl:            para.RTL,
					indent:         nextIndent,
					indentRight:    math.Max(para.IndentRight, 0),
					lineSpacingPts: para.LineSpacingPt,
				}
			}
			breakLineWithKinsoku := func(nextTok pptxTextToken, m [5]float64, curAvail, curPairShift float64) bool {
				firstR, _ := utf8.DecodeRuneInString(nextTok.text)
				var carried []pptxTextToken
				if eaLnBrk {
					if firstR != utf8.RuneError && pptxIsKinsokuLineStart(firstR, nonStrictKinsoku) {
						if para.HangingPunct && vl.width+curPairShift <= curAvail+0.5 && vl.width+curPairShift+nextTok.width <= curAvail+math.Max(nextTok.width, defaultSz)+0.5 {
							prevW := vl.width
							pptxAppendVisualRun(&vl, nextTok, m)
							vl.hangingPunctW = math.Max(vl.width-prevW, 0)
							flushLine(false, false)
							return true
						}
						if prevTok, ok := pptxPopLineTailToken(&vl, para.LatinLineBreak, fonts); ok {
							carried = append(carried, prevTok)
							for {
								pr, _ := utf8.DecodeRuneInString(prevTok.text)
								if pr == utf8.RuneError || !pptxIsKinsokuLineStart(pr, nonStrictKinsoku) {
									break
								}
								moreTok, ok2 := pptxPopLineTailToken(&vl, para.LatinLineBreak, fonts)
								if !ok2 {
									break
								}
								carried = append([]pptxTextToken{moreTok}, carried...)
								prevTok = moreTok
							}
						}
					}
					for {
						lastR, ok := pptxLineLastRune(&vl)
						if !ok || !isKinsokuLineEndForbidden(lastR) {
							break
						}
						prevTok, popped := pptxPopLineTailToken(&vl, para.LatinLineBreak, fonts)
						if !popped {
							break
						}
						carried = append([]pptxTextToken{prevTok}, carried...)
					}
				}
				flushLine(false, false)
				for _, ct := range carried {
					pptxAppendVisualRun(&vl, ct, pptxRunLineMetrics(ct.run, fonts))
				}
				return false
			}
			for ti, tok := range tokens {
				if tok.text == "\n" {
					flushLine(false, true)
					continue
				}
				if tok.isSoftHyphen {
					if wrap && maxW > 0 && len(vl.runs) > 0 && ti+1 < len(tokens) {
						nextT := tokens[ti+1]
						if !nextT.space && !nextT.isTab && !nextT.isSoftHyphen && nextT.text != "\n" {
							availSH := maxW - vl.indent - vl.indentRight
							if availSH < 1 {
								availSH = 1
							}
							if vl.width+nextT.width > availSH+0.5 {
								hw := pptxMeasureTextSegment(tok.run, "-", fonts)
								hm := pptxRunLineMetrics(tok.run, fonts)
								pptxAppendVisualRun(&vl, pptxTextToken{text: "-", run: tok.run, width: hw}, hm)
								flushLine(false, false)
							}
						}
					}
					continue
				}
				if tok.isTab {
					tok.width = pptxResolveTabWidth(vl.indent+vl.width, maxW, para, tokens, ti, fonts)
					var m [5]float64
					if useCache {
						m = tokMetrics[ti]
					} else {
						m = pptxTokenLineMetrics(tok, fonts)
					}
					pptxAppendVisualRun(&vl, tok, m)
					continue
				}
				if len(vl.runs) == 0 && tok.space && !firstLine {
					continue
				}
				var m [5]float64
				if useCache {
					m = tokMetrics[ti]
				} else {
					m = pptxTokenLineMetrics(tok, fonts)
				}
				avail := maxW - vl.indent - vl.indentRight
				if avail < 1 {
					avail = 1
				}
				pairShift := pptxComputePairShift(&vl, tok)
				if wrap && maxW > 0 && len(vl.runs) > 0 && !tok.space && vl.width+pairShift+tok.width > avail+0.5 {
					if para.LatinLineBreak && !tok.isMath {
						clusters := splitGraphemeClusters(tok.text)
						if len(clusters) > 1 {
							for _, cs := range clusters {
								cw := pptxMeasureTextSegment(tok.run, cs, fonts)
								csTok := pptxTextToken{text: cs, run: tok.run, width: cw}
								curAvail := maxW - vl.indent - vl.indentRight
								if curAvail < 1 {
									curAvail = 1
								}
								ps := pptxComputePairShift(&vl, csTok)
								if len(vl.runs) > 0 && vl.width+ps+cw > curAvail+0.5 {
									if breakLineWithKinsoku(csTok, m, curAvail, ps) {
										continue
									}
								}
								pptxAppendVisualRun(&vl, csTok, m)
							}
							continue
						}
					}
					if breakLineWithKinsoku(tok, m, avail, pairShift) {
						continue
					}
					avail = maxW - vl.indent - vl.indentRight
					if avail < 1 {
						avail = 1
					}
				}
				if wrap && maxW > 0 && len(vl.runs) == 0 && !tok.space && !tok.isMath && tok.width > avail+0.5 {
					clusters := splitGraphemeClusters(tok.text)
					if len(clusters) > 1 {
						for _, cs := range clusters {
							cw := pptxMeasureTextSegment(tok.run, cs, fonts)
							csTok := pptxTextToken{text: cs, run: tok.run, width: cw}
							if len(vl.runs) > 0 && vl.width+cw > avail+0.5 {
								if breakLineWithKinsoku(csTok, m, avail, 0) {
									avail = maxW - vl.indent - vl.indentRight
									if avail < 1 {
										avail = 1
									}
									continue
								}
								avail = maxW - vl.indent - vl.indentRight
								if avail < 1 {
									avail = 1
								}
							}
							pptxAppendVisualRun(&vl, csTok, m)
						}
						continue
					}
				}
				pptxAppendVisualRun(&vl, tok, m)
			}
			flushLine(true, false)
		}
		if len(lines) > paraStartIdx {
			if pi > 0 || spcFirstLast {
				spcBef := 0.0
				if para.SpaceBeforePct > 0 && math.Abs(para.SpaceBefore-para.spaceBeforeSnap) < 1e-4 {
					fl := lines[paraStartIdx]
					firstNat := math.Max(fl.ascent+fl.descent+fl.lineGap, defaultSz*1.1)
					spcBef = para.SpaceBeforePct * firstNat
				} else if para.SpaceBefore > 0 {
					spcBef = para.SpaceBefore
				}
				lines[paraStartIdx].spaceBefore = spcBef
				totalH += spcBef
			}
			if pi < len(origParas)-1 || spcFirstLast {
				spcAft := 0.0
				lastIdx := len(lines) - 1
				if para.SpaceAfterPct > 0 && math.Abs(para.SpaceAfter-para.spaceAfterSnap) < 1e-4 {
					ll := lines[lastIdx]
					lastNat := math.Max(ll.ascent+ll.descent+ll.lineGap, defaultSz*1.1)
					spcAft = para.SpaceAfterPct * lastNat
				} else if para.SpaceAfter > 0 {
					spcAft = para.SpaceAfter
				}
				lines[lastIdx].spaceAfter = spcAft
				totalH += spcAft
			}
		}
	}
	return lines, totalH
}

// pptxSameTextGradient 判断两个字符画刷是否属于同一连续渐变定义以便跨脚本Run共享统一渐变坐标空间
// 入参: a 前一Run画刷指针, b 后一Run画刷指针
// 返回: bool 两者是否为同类型同色标的连续渐变
func pptxSameTextGradient(a, b *ScenePaint) bool {
	if a == nil || b == nil {
		return false
	}
	if a.Kind != b.Kind || (a.Kind != ScenePaintLinear && a.Kind != ScenePaintRadial && a.Kind != ScenePaintPathGradient) {
		return false
	}
	if len(a.Stops) != len(b.Stops) || math.Abs(a.Start.X-b.Start.X) > 1e-4 || math.Abs(a.Start.Y-b.Start.Y) > 1e-4 || math.Abs(a.End.X-b.End.X) > 1e-4 || math.Abs(a.End.Y-b.End.Y) > 1e-4 || math.Abs(a.Bounds.Width()-b.Bounds.Width()) > 1e-4 || math.Abs(a.Bounds.Height()-b.Bounds.Height()) > 1e-4 {
		return false
	}
	for i := range a.Stops {
		if math.Abs(a.Stops[i].Offset-b.Stops[i].Offset) > 1e-4 || a.Stops[i].Color != b.Stops[i].Color {
			return false
		}
	}
	return true
}

// pptxRemapStrokePaint 将字符渐变或图像描边画刷坐标映射至指定文本包围盒
// 入参: st 目标SceneStroke指针, rect 字符或整行文本目标包围盒
func pptxRemapStrokePaint(st *SceneStroke, rect gfxgo.Rect) {
	if st == nil {
		return
	}
	if st.Paint.Kind == ScenePaintLinear || st.Paint.Kind == ScenePaintRadial || st.Paint.Kind == ScenePaintPathGradient || st.Paint.Kind == ScenePaintImage {
		if remapped := pptxRemapTextPaint(&st.Paint, rect); remapped != nil {
			st.Paint = *remapped
		}
	}
}

// pptxApplyBulletRunStyle 将项目符号继承的高级填充、组填充、描边与特效应用到已构建的SceneText
// 入参: bt 项目符号SceneText指针, br 项目符号SlideRun样式, rect 项目符号局部包围盒, opts 文本框选项
func pptxApplyBulletRunStyle(bt *SceneText, br SlideRun, rect gfxgo.Rect, opts pptxTextBoxOptions) {
	if bt == nil {
		return
	}
	if br.NoFill {
		bt.Color = gfxgo.Transparent
		bt.Fill = nil
	} else if br.UseGroupFill && opts.grpFillPaint != nil {
		gp := *opts.grpFillPaint
		if !opts.grpFillBounds.Empty() && (gp.Kind == ScenePaintLinear || gp.Kind == ScenePaintRadial || gp.Kind == ScenePaintPathGradient || gp.Kind == ScenePaintImage) {
			if inv, ok := opts.textToGroupMat.Invert(); ok {
				switch gp.Kind {
				case ScenePaintLinear:
					gp.Start = inv.TransformPoint(gp.Start)
					gp.End = inv.TransformPoint(gp.End)
				case ScenePaintRadial:
					gp.Start = inv.TransformPoint(gp.Start)
					gp.End = inv.TransformPoint(gp.End)
					a := inv.AffineParams()
					sc := 0.5 * (math.Hypot(a[0], a[1]) + math.Hypot(a[2], a[3]))
					if sc > 1e-6 {
						gp.Radius *= sc
						gp.StartRadius *= sc
					}
					gp.Bounds = opts.grpFillBounds.Transform(inv)
				case ScenePaintPathGradient, ScenePaintImage:
					gp.Bounds = opts.grpFillBounds.Transform(inv)
				}
			}
		}
		bt.Fill = &gp
		if gp.Kind == ScenePaintSolid {
			bt.Color = gp.Color
		}
	} else if br.Fill != nil {
		bt.Fill = pptxRemapTextPaint(br.Fill, rect)
	}
	if br.Stroke != nil {
		bt.Stroke = cloneSceneStrokePtr(br.Stroke)
		pptxRemapStrokePaint(bt.Stroke, rect)
	}
	if br.Effects != nil {
		bt.Effects = cloneSceneEffectsPtr(br.Effects)
	}
}

// pptxLayoutParagraphs 将多段富文本按首末段间距开关在指定宽度内折行并应用禁则、悬挂标点、BiDi与制表对齐
// 入参: paras 待排版富文本段落列表, maxW 单栏最大可用宽度(pt), wrap 是否启用自动折行, spcFirstLast 首末段是否生效段前段后距, fonts 字体目录
// 返回: []pptxVisualLine 折行后的视觉行列表, float64 排版总高度(pt)
func pptxLayoutParagraphs(paras []SlideParagraph, maxW float64, wrap, spcFirstLast bool, fonts *fontCatalog) ([]pptxVisualLine, float64) {
	return pptxLayoutParagraphsCore(paras, nil, 1.0, 0, maxW, wrap, spcFirstLast, false, false, fonts)
}

// pptxMeasureTextPerPt 计算单段文本在1pt基准字号下不含字距的线性字形宽度
// 入参: r 文本片段样式模型, txt 待测量文本, fonts 字体目录
// 返回: float64 1pt基准纯字形宽度
func pptxMeasureTextPerPt(r SlideRun, txt string, fonts *fontCatalog) float64 {
	if txt == "" {
		return 0
	}
	if fonts != nil {
		if ot := pptxResolveRunOpenType(r); ot != nil {
			return fonts.measureTextWidthWithOpenType(r.FontFamily, 0, r.Bold, r.Italic, 1.0, txt, ot)
		}
		return fonts.measureText(r.FontFamily, r.Bold, r.Italic, 1.0, txt)
	}
	w := 0.0
	for _, ch := range txt {
		w += estimateRuneAdvance(ch, 1.0)
	}
	return w
}

// pptxBuildBaseParas 为横排normAutofit预构建各段分词序列与1pt基准字体度量缓存
// 入参: paras 原始富文本段落列表, fonts 字体目录
// 返回: []pptxBasePara 预分词与1pt基准度量缓存切片
func pptxBuildBaseParas(paras []SlideParagraph, fonts *fontCatalog) []pptxBasePara {
	out := make([]pptxBasePara, len(paras))
	for pi, para := range paras {
		defaultFam := para.EndParaFontFamily
		var bulletRun SlideRun
		if len(para.Runs) > 0 {
			firstR := para.Runs[0]
			if defaultFam == "" {
				defaultFam = firstR.FontFamily
			}
			bulletRun = SlideRun{Lang: firstR.Lang, FontFamily: firstR.FontFamily, Color: firstR.Color}
			if para.BulletColor == nil {
				bulletRun.NoFill = firstR.NoFill
				bulletRun.UseGroupFill = firstR.UseGroupFill
				bulletRun.Fill = cloneScenePaintPtr(firstR.Fill)
				bulletRun.Stroke = cloneSceneStrokePtr(firstR.Stroke)
				bulletRun.Effects = cloneSceneEffectsPtr(firstR.Effects)
			}
			if para.BulletBold != nil {
				bulletRun.Bold = *para.BulletBold
			} else if para.BulletAutoType != "" {
				bulletRun.Bold = firstR.Bold
			}
			if para.BulletItalic != nil {
				bulletRun.Italic = *para.BulletItalic
			} else if para.BulletAutoType != "" {
				bulletRun.Italic = firstR.Italic
			}
		} else {
			bulletRun = SlideRun{FontFamily: defaultFam, Color: gfxgo.Black}
			if para.BulletBold != nil {
				bulletRun.Bold = *para.BulletBold
			}
			if para.BulletItalic != nil {
				bulletRun.Italic = *para.BulletItalic
			}
		}
		if para.BulletFont != "" {
			bulletRun.FontFamily = para.BulletFont
		}
		if para.BulletColor != nil {
			bulletRun.Color = *para.BulletColor
		}
		bp := pptxBasePara{defaultFam: defaultFam, bulletAspect: 1.0}
		if len(para.BulletImage) > 0 {
			bp.bulletAspect = pptxMeasureBulletImageAspect(para.BulletImage)
		} else if para.Bullet != "" {
			if fonts != nil {
				bp.bulletWPerPt = fonts.measureText(bulletRun.FontFamily, bulletRun.Bold, bulletRun.Italic, 1.0, para.Bullet)
			} else {
				bp.bulletWPerPt = pptxMeasureTextPerPt(bulletRun, para.Bullet, nil)
			}
		}
		if fonts != nil && defaultFam != "" {
			bp.defAsc1, bp.defDesc1, bp.defGap1 = fonts.lineMetrics(defaultFam, false, false, 1.0)
		} else {
			bp.defAsc1, bp.defDesc1, bp.defGap1 = 0.85, 0.20, 0.15
		}
		for _, rawRun := range para.Runs {
			if rawRun.Math != nil {
				origSz := rawRun.FontSize
				if origSz <= 0 {
					origSz = pptxDefaultFontSizePt
				}
				bp.tokens = append(bp.tokens, pptxBaseToken{text: rawRun.Text, baseRun: rawRun, origFontSize: origSz, isMath: true})
				continue
			}
			origSz := rawRun.FontSize
			if origSz <= 0 {
				origSz = pptxDefaultFontSizePt
			}
			isSmall := rawRun.Cap == "small"
			expanded := pptxExpandRunCaps(rawRun)
			for _, run := range expanded {
				if run.Text == "" {
					continue
				}
				runSmallCap := isSmall && run.FontSize < origSz-1e-6
				var asc1, desc1, gap1 float64
				if fonts != nil {
					asc1, desc1, gap1 = fonts.lineMetrics(run.FontFamily, run.Bold, run.Italic, 1.0)
				} else {
					asc1, desc1, gap1 = 0.85, 0.20, 0.15
				}
				hasKern := run.Kern > 0 || (run.OpenType != nil && run.OpenType.KernThreshold > 0)
				segs := pptxSplitTextRunWithSpecialBreaks(run.Text)
				for i := 0; i < len(segs); i++ {
					seg := segs[i]
					if seg == "" {
						continue
					}
					if seg == "\r\n" || seg == "\n" || seg == "\r" {
						bp.tokens = append(bp.tokens, pptxBaseToken{text: "\n", baseRun: run, origFontSize: origSz, smallCap: runSmallCap, asc1: asc1, desc1: desc1, gap1: gap1})
						continue
					}
					if seg == "\t" {
						bp.tokens = append(bp.tokens, pptxBaseToken{text: "\t", baseRun: run, origFontSize: origSz, smallCap: runSmallCap, asc1: asc1, desc1: desc1, gap1: gap1, isTab: true, space: true})
						continue
					}
					if seg == "\u00AD" {
						bp.tokens = append(bp.tokens, pptxBaseToken{text: "\u00AD", baseRun: run, origFontSize: origSz, smallCap: runSmallCap, asc1: asc1, desc1: desc1, gap1: gap1, isSoftHyphen: true})
						continue
					}
					if seg == "\u3000" {
						w1 := 0.0
						if !hasKern {
							w1 = pptxMeasureTextPerPt(run, seg, fonts)
						}
						bp.tokens = append(bp.tokens, pptxBaseToken{text: seg, baseRun: run, origFontSize: origSz, smallCap: runSmallCap, widthPerPt: w1, runeCount: 1, asc1: asc1, desc1: desc1, gap1: gap1, space: true, hasKernThreshold: hasKern})
						continue
					}
					if seg == " " {
						var sb strings.Builder
						sb.WriteString(seg)
						for i+1 < len(segs) && segs[i+1] == " " {
							i++
							sb.WriteString(segs[i])
						}
						sp := sb.String()
						w1 := 0.0
						if !hasKern {
							w1 = pptxMeasureTextPerPt(run, sp, fonts)
						}
						bp.tokens = append(bp.tokens, pptxBaseToken{text: sp, baseRun: run, origFontSize: origSz, smallCap: runSmallCap, widthPerPt: w1, runeCount: len(sp), asc1: asc1, desc1: desc1, gap1: gap1, space: true, hasKernThreshold: hasKern})
						continue
					}
					w1 := 0.0
					if !hasKern {
						w1 = pptxMeasureTextPerPt(run, seg, fonts)
					}
					bp.tokens = append(bp.tokens, pptxBaseToken{text: seg, baseRun: run, origFontSize: origSz, smallCap: runSmallCap, widthPerPt: w1, runeCount: utf8.RuneCountInString(seg), asc1: asc1, desc1: desc1, gap1: gap1, hasKernThreshold: hasKern})
				}
			}
		}
		out[pi] = bp
	}
	return out
}

// pptxLayoutParagraphsFromCache 基于1pt基准缓存以指定缩放比与行距缩减快速执行横排折行（消除normAutofit重复分词与测宽）
// 入参: origParas 原始富文本段落列表, base 预构建1pt基准缓存, fontScale 字号缩放比, lnSpcRed 行距缩减比, maxW 单栏最大宽度(pt), wrap 是否自动折行, spcFirstLast 首末段是否生效段距, fonts 字体目录
// 返回: []pptxVisualLine 折行后的视觉行列表, float64 排版总高度(pt)
func pptxLayoutParagraphsFromCache(origParas []SlideParagraph, base []pptxBasePara, fontScale, lnSpcRed, maxW float64, wrap, spcFirstLast bool, fonts *fontCatalog) ([]pptxVisualLine, float64) {
	return pptxLayoutParagraphsCore(origParas, base, fontScale, lnSpcRed, maxW, wrap, spcFirstLast, false, false, fonts)
}

// pptxRemapTextPaint 将文本渐变的局部坐标映射到实际文本片段矩形区域
// 入参: p 原始文本填充画刷指针, rect 文本片段目标包围盒(pt)
// 返回: *ScenePaint 重映射坐标后的画刷副本指针
func pptxRemapTextPaint(p *ScenePaint, rect gfxgo.Rect) *ScenePaint {
	if p == nil {
		return nil
	}
	cp := cloneScenePaintPtr(p)
	switch cp.Kind {
	case ScenePaintLinear:
		cp.Start = gfxgo.Pt(rect.Min.X+(cp.Start.X/100.0)*rect.Width(), rect.Min.Y+(cp.Start.Y/100.0)*rect.Height())
		cp.End = gfxgo.Pt(rect.Min.X+(cp.End.X/100.0)*rect.Width(), rect.Min.Y+(cp.End.Y/100.0)*rect.Height())
	case ScenePaintRadial:
		cp.Start = gfxgo.Pt(rect.Min.X+(cp.Start.X/100.0)*rect.Width(), rect.Min.Y+(cp.Start.Y/100.0)*rect.Height())
		cp.End = cp.Start
		cp.Radius = math.Max(rect.Width(), rect.Height()) * 0.5
		cp.Bounds = rect
	case ScenePaintPathGradient, ScenePaintImage:
		cp.Bounds = rect
	}
	if !cp.TileRect.Empty() {
		cp.TileRect = gfxgo.Rect{
			Min: gfxgo.Pt(rect.Min.X+(cp.TileRect.Min.X/100.0)*rect.Width(), rect.Min.Y+(cp.TileRect.Min.Y/100.0)*rect.Height()),
			Max: gfxgo.Pt(rect.Min.X+(cp.TileRect.Max.X/100.0)*rect.Width(), rect.Min.Y+(cp.TileRect.Max.Y/100.0)*rect.Height()),
		}
	}
	return cp
}

// pptxIsArabicKashidaLetter 判断字符是否为阿拉伯语字母（含基础区与呈现形式区）
// 入参: r 目标码点
// 返回: bool 是否为阿拉伯语字母
func pptxIsArabicKashidaLetter(r rune) bool {
	return (r >= 0x0621 && r <= 0x064A) || (r >= 0xFE80 && r <= 0xFEFC)
}

// pptxIsArabicNonLeftJoin 判断阿拉伯字母是否为不可向左连接的右连字符
// 入参: r 目标码点
// 返回: bool 是否不可向左连接
func pptxIsArabicNonLeftJoin(r rune) bool {
	switch r {
	case 0x0621, 0x0622, 0x0623, 0x0624, 0x0625, 0x0627, 0x0629, 0x062F, 0x0630, 0x0631, 0x0632, 0x0648, 0x0649,
		0xFE81, 0xFE82, 0xFE83, 0xFE84, 0xFE85, 0xFE86, 0xFE87, 0xFE88, 0xFE8D, 0xFE8E,
		0xFE93, 0xFE94, 0xFEA9, 0xFEAA, 0xFEAB, 0xFEAC, 0xFEAD, 0xFEAE, 0xFEAF, 0xFEB0,
		0xFEED, 0xFEEE, 0xFEEF, 0xFEF0:
		return true
	}
	return false
}

// pptxInsertArabicKashida 为阿拉伯语justLow对齐在可连接字母之间插入Tatweel/Kashida(U+0640)以实现伸展对齐
// 入参: runs 视觉行片段切片, availW 可用行宽(pt), bodyW 当前内容宽(pt), fonts 字体目录
// 返回: []pptxVisualRun 插入Kashida后的新片段切片, float64 新增宽度(pt), bool 是否成功执行Kashida拉伸
func pptxInsertArabicKashida(runs []pptxVisualRun, availW, bodyW float64, fonts *fontCatalog) ([]pptxVisualRun, float64, bool) {
	extra := availW - bodyW
	if extra <= 0.5 || len(runs) == 0 {
		return runs, 0, false
	}
	type slot struct {
		ri  int
		pos int
		kW  float64
	}
	var slots []slot
	for ri, vr := range runs {
		if vr.isTab || vr.isMath || vr.text == "" {
			continue
		}
		rs := []rune(vr.text)
		if len(rs) < 2 {
			continue
		}
		kw := pptxMeasureTextSegment(vr.run, "\u0640", fonts)
		if kw <= 0.2 {
			kw = math.Max(vr.run.FontSize*0.25, 1.5)
		}
		for i := 0; i+1 < len(rs); i++ {
			if pptxIsArabicKashidaLetter(rs[i]) && pptxIsArabicKashidaLetter(rs[i+1]) && !pptxIsArabicNonLeftJoin(rs[i+1]) {
				slots = append(slots, slot{ri: ri, pos: i + 1, kW: kw})
			}
		}
	}
	if len(slots) == 0 {
		return runs, 0, false
	}
	counts := make([]int, len(slots))
	rem := extra
	added := 0.0
	for round := 0; round < 24 && rem > 0.5; round++ {
		progressed := false
		for si, sl := range slots {
			if sl.kW <= rem+0.25 {
				counts[si]++
				rem -= sl.kW
				added += sl.kW
				progressed = true
			}
		}
		if !progressed {
			break
		}
	}
	if added <= 0 {
		return runs, 0, false
	}
	out := make([]pptxVisualRun, len(runs))
	copy(out, runs)
	byRun := make(map[int][]int)
	for si, sl := range slots {
		if counts[si] > 0 {
			byRun[sl.ri] = append(byRun[sl.ri], si)
		}
	}
	for ri, sis := range byRun {
		rs := []rune(out[ri].text)
		insMap := make(map[int]int, len(sis))
		for _, si := range sis {
			insMap[slots[si].pos] += counts[si]
		}
		var sb strings.Builder
		for idx, ch := range rs {
			if cnt := insMap[idx]; cnt > 0 {
				for k := 0; k < cnt; k++ {
					sb.WriteRune('\u0640')
				}
			}
			sb.WriteRune(ch)
		}
		out[ri].text = sb.String()
		out[ri].width = pptxMeasureTextSegment(out[ri].run, out[ri].text, fonts)
	}
	newW := 0.0
	for _, vr := range out {
		newW += vr.width + vr.leadingShift
	}
	return out, math.Max(newW-bodyW, 0), true
}

// pptxHasCustomUnderline 判断SlideRun是否声明了需要矢量直绘的自定义uLn线型或非纯色uFill画刷
// 入参: r 文本片段样式模型
// 返回: bool 是否应由矢量ScenePath绘制自定义下划线
func pptxHasCustomUnderline(r SlideRun) bool {
	if !r.Underline && (r.UnderlineStyle == "" || r.UnderlineStyle == "none") {
		return false
	}
	if r.UnderlineStroke != nil {
		return true
	}
	if r.UnderlineFill != nil && r.UnderlineFill.Kind != ScenePaintNone && r.UnderlineFill.Kind != ScenePaintSolid {
		return true
	}
	return false
}

// pptxEmitCustomUnderline 按<a:uLn>自定义线宽虚线与<a:uFill>渐变/纯色画刷在基线下方绘制矢量下划线
// 入参: scene 目标页面场景, x 起始横坐标(pt), baseline 基线纵坐标(pt), w 下划线长度(pt), effSz 有效字号(pt), r 文本片段样式模型, shapeMat 变换矩阵, tableID 表格标识, tableRow 行号, tableCol 列号
func pptxEmitCustomUnderline(scene *PageScene, x, baseline, w, effSz float64, r SlideRun, shapeMat gfxgo.Matrix, tableID string, tableRow, tableCol int) {
	if w <= 0.1 {
		return
	}
	ulY := baseline + math.Max(effSz*0.14, 1.0)
	ulW := math.Max(effSz*0.065, 0.6)
	var st SceneStroke
	if r.UnderlineStroke != nil {
		st = *cloneSceneStrokePtr(r.UnderlineStroke)
		if st.Width > 0 {
			ulW = st.Width
		}
	} else {
		st = SceneStroke{
			Paint:      SolidScenePaint(r.Color),
			Width:      ulW,
			Cap:        gfxgo.CapButt,
			Join:       gfxgo.JoinMiter,
			MiterLimit: 8.0,
		}
	}
	ulRect := gfxgo.RectXYWH(x, ulY-ulW*0.5, w, math.Max(ulW, 1.0))
	if r.UnderlineFill != nil && r.UnderlineFill.Kind != ScenePaintNone {
		if rp := pptxRemapTextPaint(r.UnderlineFill, ulRect); rp != nil {
			st.Paint = *rp
		}
	} else if st.Paint.Kind == ScenePaintNone {
		if r.UnderlineColor != nil {
			st.Paint = SolidScenePaint(*r.UnderlineColor)
		} else {
			st.Paint = SolidScenePaint(r.Color)
		}
	} else {
		pptxRemapStrokePaint(&st, ulRect)
	}
	st.Width = ulW
	var pb gfxgo.PathBuilder
	pb.MoveTo(gfxgo.Pt(x, ulY))
	pb.LineTo(gfxgo.Pt(x+w, ulY))
	if r.UnderlineStyle == "double" {
		gap := math.Max(ulW*1.6, 1.4)
		pb.MoveTo(gfxgo.Pt(x, ulY+gap))
		pb.LineTo(gfxgo.Pt(x+w, ulY+gap))
	}
	sp := &ScenePath{
		Path:    pb.Build(),
		Stroke:  &st,
		Matrix:  shapeMat,
		Opacity: 1,
	}
	_ = tableID
	_ = tableRow
	_ = tableCol
	scene.AddPath(sp)
}

// pptxRenderLineRuns 将单行视觉文本片段列表渲染至PageScene（含RTL右侧项目符号、贴底固定行距基线、中英混排两端对齐、泰语分散对齐、上下标单次偏移与语言透传）
// 入参: scene 目标页面场景, fonts 字体目录, vl 单行视觉排版结果, colX 所在栏左边界坐标(pt), colW 所在栏宽度(pt), curY 当前行顶部坐标(pt), shapeMat 形状局部到场景的变换矩阵, fullMat 用于计算超链接热区的完整变换矩阵, elemLinkURI 元素级回退超链接URI, tableID 所属表格标识, tableRow 所属表格行号, tableCol 所属表格列号
func pptxRenderLineRuns(scene *PageScene, fonts *fontCatalog, vl pptxVisualLine, colX, colW, curY float64, shapeMat, fullMat gfxgo.Matrix, elemLinkURI, tableID string, tableRow, tableCol int) {
	pptxRenderLineRunsWithOpts(scene, fonts, vl, colX, colW, curY, shapeMat, fullMat, elemLinkURI, tableID, tableRow, tableCol, pptxTextBoxOptions{})
}

// pptxRenderLineRunsWithOpts 结合文本框组填充与高级样式上下文将单行视觉文本片段渲染至PageScene
// 入参: scene 目标页面场景, fonts 字体目录, vl 单行视觉排版结果, colX 所在栏左边界坐标(pt), colW 所在栏宽度(pt), curY 当前行顶部坐标(pt), shapeMat 形状局部到场景的变换矩阵, fullMat 用于计算超链接热区的完整变换矩阵, elemLinkURI 元素级回退超链接URI, tableID 所属表格标识, tableRow 所属表格行号, tableCol 所属表格列号, opts 文本框排版选项
func pptxRenderLineRunsWithOpts(scene *PageScene, fonts *fontCatalog, vl pptxVisualLine, colX, colW, curY float64, shapeMat, fullMat gfxgo.Matrix, elemLinkURI, tableID string, tableRow, tableCol int, opts pptxTextBoxOptions) {
	hasBullet := len(vl.bulletImg) > 0 || vl.bullet != ""
	bulletGap := math.Max(vl.indent-vl.bulletX, 0)
	availW := math.Max(colW-vl.indent-vl.indentRight, 0)
	bulletW := 0.0
	if len(vl.bulletImg) > 0 {
		bsz := vl.bulletSize
		if bsz <= 0 {
			bsz = pptxDefaultFontSizePt
		}
		aspect := vl.bulletAspect
		if aspect <= 0 {
			aspect = pptxMeasureBulletImageAspect(vl.bulletImg)
		}
		bulletW = bsz * 0.85 * aspect
	} else if vl.bullet != "" {
		bsz := vl.bulletRun.FontSize
		if bsz <= 0 {
			bsz = pptxDefaultFontSizePt
		}
		if fonts != nil {
			bulletW = fonts.measureText(vl.bulletRun.FontFamily, vl.bulletRun.Bold, vl.bulletRun.Italic, bsz, vl.bullet)
		} else {
			bulletW = pptxMeasureTextSegment(vl.bulletRun, vl.bullet, nil)
		}
	}
	lineX := colX + vl.indent
	bulletDrawX := colX + vl.bulletX
	if vl.rtl {
		bulletDrawX = colX + colW - vl.bulletX - bulletW
		lineX = colX + colW - vl.indent - vl.width
	}
	extraPerSpace := 0.0
	extraPerCJKGap := 0.0
	extraPerGap := 0.0
	extraPerCluster := 0.0
	distTotalRunes := 0
	distTotalClusters := 0
	switch vl.align {
	case "left":
		if vl.rtl {
			lineX = colX + vl.indentRight
			if hasBullet {
				bulletDrawX = lineX + vl.width + math.Max(bulletGap-bulletW, 0)
			}
		}
	case "center":
		if vl.rtl {
			if hasBullet {
				spanW := bulletGap + vl.width
				spanAvail := colW - vl.bulletX - vl.indentRight
				rightEdge := colX + colW - vl.bulletX - (spanAvail-spanW)*0.5
				bulletDrawX = rightEdge - bulletW
				lineX = rightEdge - bulletGap - vl.width
			} else {
				lineX = colX + vl.indentRight + (availW-vl.width)*0.5
			}
		} else if hasBullet {
			spanW := bulletGap + vl.width
			spanAvail := colW - vl.bulletX - vl.indentRight
			bulletDrawX = colX + vl.bulletX + (spanAvail-spanW)*0.5
			lineX = bulletDrawX + bulletGap
		} else {
			lineX += (availW - vl.width) * 0.5
		}
	case "right":
		if vl.rtl {
			lineX = colX + colW - vl.indent - vl.width
			bulletDrawX = colX + colW - vl.bulletX - bulletW
		} else if hasBullet {
			spanW := bulletGap + vl.width
			bulletDrawX = colX + colW - vl.indentRight - spanW
			lineX = bulletDrawX + bulletGap
		} else {
			lineX += availW - vl.width
		}
	case "justify", "justLow":
		bodyW := math.Max(vl.width-vl.hangingPunctW, 0)
		if !vl.lastInPara && !vl.softBreak && availW > bodyW+0.5 && len(vl.runs) > 0 {
			if vl.align == "justLow" {
				if kRuns, addedW, ok := pptxInsertArabicKashida(vl.runs, availW, bodyW, fonts); ok {
					vl.runs = kRuns
					vl.width += addedW
					bodyW = math.Max(vl.width-vl.hangingPunctW, 0)
					if vl.rtl {
						lineX = colX + colW - vl.indent - vl.width
					}
				}
			}
			if availW > bodyW+0.5 {
				spaceCount := 0
				cjkGapCount := 0
				totalRunes := 0
				var prevCh rune
				hasPrev := false
				bodyEndIdx := len(vl.runs)
				hangTrimLastRune := false
				if vl.hangingPunctW > 0 {
					hangTrimLastRune = true
				}
				for ri := 0; ri < bodyEndIdx; ri++ {
					vr := vl.runs[ri]
					if vr.isTab || vr.isMath {
						hasPrev = false
						continue
					}
					txt := vr.text
					if hangTrimLastRune && ri == bodyEndIdx-1 {
						if _, sz := utf8.DecodeLastRuneInString(txt); sz > 0 && sz <= len(txt) {
							txt = txt[:len(txt)-sz]
						}
					}
					for _, ch := range txt {
						totalRunes++
						if ch == ' ' {
							spaceCount++
							hasPrev = false
							continue
						}
						if hasPrev && (isCJKRune(prevCh) || isCJKRune(ch)) {
							cjkGapCount++
						}
						prevCh = ch
						hasPrev = true
					}
				}
				totalExpand := spaceCount + cjkGapCount
				if totalExpand > 0 {
					step := (availW - bodyW) / float64(totalExpand)
					extraPerSpace = step
					extraPerCJKGap = step
					if vl.rtl {
						lineX = colX + vl.indentRight
					}
				} else if totalRunes > 1 {
					distTotalRunes = totalRunes
					extraPerGap = (availW - bodyW) / float64(totalRunes-1)
					if vl.rtl {
						lineX = colX + vl.indentRight
					}
				}
			}
		}
	case "dist":
		if vl.rtl {
			lineX = colX + vl.indentRight
		}
		if availW > vl.width+0.5 && len(vl.runs) > 0 {
			totalRunes := 0
			for _, vr := range vl.runs {
				if vr.isTab || vr.isMath {
					continue
				}
				totalRunes += len([]rune(vr.text))
			}
			distTotalRunes = totalRunes
			if totalRunes > 1 {
				extraPerGap = (availW - vl.width) / float64(totalRunes-1)
			} else if totalRunes == 1 {
				lineX += (availW - vl.width) * 0.5
			}
		}
	case "thaiDist":
		if vl.rtl {
			lineX = colX + vl.indentRight
		}
		if availW > vl.width+0.5 && len(vl.runs) > 0 {
			totalClusters := 0
			for _, vr := range vl.runs {
				if vr.isTab || vr.isMath {
					continue
				}
				totalClusters += len(splitGraphemeClusters(vr.text))
			}
			distTotalClusters = totalClusters
			if totalClusters > 1 {
				extraPerCluster = (availW - vl.width) / float64(totalClusters-1)
			} else if totalClusters == 1 {
				lineX += (availW - vl.width) * 0.5
			}
		}
	}
	lineContentH := vl.ascent + vl.descent
	lineContentTop := curY
	lineBaseline := curY + vl.ascent
	if vl.lineSpacingPts > 0 {
		drop := vl.descent
		if vl.height > lineContentH+vl.lineGap {
			drop += vl.lineGap
		}
		lineBaseline = curY + vl.height - drop
		lineContentTop = lineBaseline - vl.ascent
	}
	paraStartElemIdx := len(scene.Elements)
	paraBuildTarget := "p:" + strconv.Itoa(vl.paraIdx)
	defer func() {
		for i := paraStartElemIdx; i < len(scene.Elements); i++ {
			if scene.Elements[i].BuildTarget == "" {
				scene.Elements[i].ParagraphIndex = vl.paraIdx
				scene.Elements[i].BuildTarget = paraBuildTarget
			}
		}
	}()
	lineHasCJK := false
	for _, vr := range vl.runs {
		if !vr.isTab && !vr.isMath && containsCJKRune(vr.text) {
			lineHasCJK = true
			break
		}
	}
	if len(vl.bulletImg) > 0 {
		bsz := vl.bulletSize
		if bsz <= 0 {
			bsz = pptxDefaultFontSizePt
		}
		imgH := bsz * 0.85
		aspect := vl.bulletAspect
		if aspect <= 0 {
			aspect = pptxMeasureBulletImageAspect(vl.bulletImg)
		}
		imgW := imgH * aspect
		by := lineBaseline - imgH*0.9
		scene.AddImage(&SceneImage{
			Data:    vl.bulletImg,
			Format:  vl.bulletImgFmt,
			Bounds:  gfxgo.RectXYWH(bulletDrawX, by, imgW, imgH),
			Matrix:  shapeMat,
			Opacity: 1,
		})
	} else if vl.bullet != "" {
		bsz := vl.bulletRun.FontSize
		if bsz <= 0 {
			bsz = pptxDefaultFontSizePt
		}
		bt := buildSceneText(fonts, bulletDrawX, curY, bsz, vl.bulletRun.FontFamily, vl.bulletRun.Bold, vl.bulletRun.Italic, vl.bulletRun.Color, vl.bullet)
		bt.Lang = vl.bulletRun.Lang
		bt.Baseline = lineBaseline
		pptxApplyBulletRunStyle(bt, vl.bulletRun, gfxgo.RectXYWH(bulletDrawX, lineContentTop, math.Max(bt.Width, bsz), math.Max(bt.Height, bsz)), opts)
		bt.Matrix = shapeMat
		bt.TableID = tableID
		bt.TableRow = tableRow
		bt.TableCol = tableCol
		scene.AddText(bt)
	}
	runGradSpan := make([]gfxgo.Rect, len(vl.runs))
	if len(vl.runs) > 0 {
		runX0 := make([]float64, len(vl.runs))
		runX1 := make([]float64, len(vl.runs))
		scanX := lineX
		var scanPrev rune
		scanHasPrev := false
		scanClusters := 0
		scanRunes := 0
		for ri, vr := range vl.runs {
			if vr.leadingShift != 0 {
				scanX += vr.leadingShift
			}
			runX0[ri] = scanX
			if vr.isTab || vr.isMath {
				scanX += vr.width
				runX1[ri] = scanX
				scanHasPrev = false
				continue
			}
			if extraPerCluster > 0 {
				clusters := splitGraphemeClusters(vr.text)
				for _, cl := range clusters {
					scanX += pptxMeasureTextSegment(vr.run, cl, fonts)
					scanClusters++
					if scanClusters < distTotalClusters {
						scanX += extraPerCluster
					}
				}
				scanHasPrev = false
			} else if extraPerSpace > 0 || extraPerCJKGap > 0 {
				bodyText := vr.text
				hangW := 0.0
				if vl.hangingPunctW > 0 && ri == len(vl.runs)-1 {
					if _, sz := utf8.DecodeLastRuneInString(bodyText); sz > 0 && sz <= len(bodyText) {
						hangW = pptxMeasureTextSegment(vr.run, bodyText[len(bodyText)-sz:], fonts)
						bodyText = bodyText[:len(bodyText)-sz]
					}
				}
				spCnt, cjkCnt := 0, 0
				for _, ch := range bodyText {
					if ch == ' ' {
						spCnt++
						scanHasPrev = false
						continue
					}
					if scanHasPrev && extraPerCJKGap > 0 && (isCJKRune(scanPrev) || isCJKRune(ch)) {
						cjkCnt++
					}
					scanPrev = ch
					scanHasPrev = true
				}
				scanX += vr.width + float64(spCnt)*extraPerSpace + float64(cjkCnt)*extraPerCJKGap
				if hangW > 0 && bodyText == "" {
					scanHasPrev = false
				}
			} else if extraPerGap > 0 {
				rc := len([]rune(vr.text))
				scanX += vr.width + float64(max(rc-1, 0))*extraPerGap
				scanRunes += rc
				if scanRunes < distTotalRunes {
					scanX += extraPerGap
				}
				scanHasPrev = false
			} else {
				scanX += vr.width
				if lastR, _ := utf8.DecodeLastRuneInString(vr.text); lastR != utf8.RuneError && lastR != ' ' {
					scanPrev = lastR
					scanHasPrev = true
				} else {
					scanHasPrev = false
				}
			}
			runX1[ri] = scanX
		}
		for ri := 0; ri < len(vl.runs); {
			vr := vl.runs[ri]
			if vr.isTab || vr.isMath || vr.run.Fill == nil || (vr.run.Fill.Kind != ScenePaintLinear && vr.run.Fill.Kind != ScenePaintRadial && vr.run.Fill.Kind != ScenePaintPathGradient) {
				ri++
				continue
			}
			end := ri + 1
			for end < len(vl.runs) && !vl.runs[end].isTab && !vl.runs[end].isMath && pptxSameTextGradient(vr.run.Fill, vl.runs[end].run.Fill) {
				end++
			}
			spanW := math.Max(runX1[end-1]-runX0[ri], 1)
			spanH := math.Max(lineContentH, 1)
			sr := gfxgo.RectXYWH(runX0[ri], lineContentTop, spanW, spanH)
			for k := ri; k < end; k++ {
				runGradSpan[k] = sr
			}
			ri = end
		}
	}
	curX := lineX
	var emitRunText func(ri int, vr pptxVisualRun, segText string, segW float64, addCharSpc float64)
	emitRunText = func(ri int, vr pptxVisualRun, segText string, segW float64, addCharSpc float64) {
		if segText == "" {
			return
		}
		if vr.run.UnderlineStyle == "words" && strings.ContainsAny(segText, " \t\u3000") {
			savedX := curX
			i := 0
			for i < len(segText) {
				r0, sz0 := utf8.DecodeRuneInString(segText[i:])
				isSp := r0 == ' ' || r0 == '\t' || r0 == '\u3000'
				j := i + sz0
				for j < len(segText) {
					rj, szj := utf8.DecodeRuneInString(segText[j:])
					spj := rj == ' ' || rj == '\t' || rj == '\u3000'
					if spj != isSp {
						break
					}
					j += szj
				}
				sub := segText[i:j]
				subW := pptxMeasureTextSegment(vr.run, sub, fonts)
				subVR := vr
				if isSp {
					subVR.run.Underline = false
					subVR.run.UnderlineStyle = ""
				} else {
					subVR.run.Underline = true
					subVR.run.UnderlineStyle = "single"
				}
				emitRunText(ri, subVR, sub, subW, addCharSpc)
				curX += subW
				i = j
			}
			curX = savedX
			return
		}
		effSz, baseShift := pptxEffectiveRunSize(vr.run)
		runBase := lineBaseline
		switch vl.fontAlign {
		case "t":
			runBase = lineContentTop + vr.ascent
		case "ctr":
			runBase = lineContentTop + (lineContentH-(vr.ascent+vr.descent))*0.5 + vr.ascent
		case "b":
			runBase = lineContentTop + lineContentH - vr.descent
		case "base":
			runBase = lineBaseline
		default:
			if (vl.fontAlign == "auto" || vl.fontAlign == "") && lineHasCJK && (containsCJKRune(segText) || pptxIsEALang(vr.run.Lang)) {
				runBase = lineContentTop + lineContentH - vr.descent
			}
		}
		runBase += baseShift
		runTopY := runBase - vr.ascent
		st := buildSceneTextWithOpenType(fonts, curX, runTopY, effSz, vr.run.FontFamily, 0, vr.run.Bold, vr.run.Italic, vr.run.Color, segText, pptxResolveRunOpenType(vr.run))
		st.Lang = vr.run.Lang
		st.Kumimoji = vr.run.Kumimoji
		st.Baseline = runBase
		useCustomUL := pptxHasCustomUnderline(vr.run)
		if !useCustomUL {
			st.Underline = vr.run.Underline
			st.UnderlineStyle = vr.run.UnderlineStyle
			st.UnderlineColor = cloneColorPtr(vr.run.UnderlineColor)
		}
		st.Strikeout = vr.run.Strikeout
		st.DoubleStrike = vr.run.DoubleStrike
		st.CharSpacing = vr.run.CharSpacing + addCharSpc
		if st.CharSpacing != 0 {
			rc := len([]rune(segText))
			if rc > 1 {
				st.Width = math.Max(st.Width+float64(rc-1)*st.CharSpacing, 0)
			}
		}
		segBox := gfxgo.RectXYWH(curX, runTopY, math.Max(st.Width, segW), math.Max(st.Height, effSz))
		fillBox := segBox
		if ri >= 0 && ri < len(runGradSpan) && !runGradSpan[ri].Empty() {
			fillBox = runGradSpan[ri]
		}
		if vr.run.NoFill {
			st.Color = gfxgo.Transparent
			st.Fill = nil
		} else if vr.run.UseGroupFill && opts.grpFillPaint != nil {
			gp := *opts.grpFillPaint
			if !opts.grpFillBounds.Empty() && (gp.Kind == ScenePaintLinear || gp.Kind == ScenePaintRadial || gp.Kind == ScenePaintPathGradient || gp.Kind == ScenePaintImage) {
				if inv, ok := opts.textToGroupMat.Invert(); ok {
					switch gp.Kind {
					case ScenePaintLinear:
						gp.Start = inv.TransformPoint(gp.Start)
						gp.End = inv.TransformPoint(gp.End)
					case ScenePaintRadial:
						gp.Start = inv.TransformPoint(gp.Start)
						gp.End = inv.TransformPoint(gp.End)
						a := inv.AffineParams()
						sc := 0.5 * (math.Hypot(a[0], a[1]) + math.Hypot(a[2], a[3]))
						if sc > 1e-6 {
							gp.Radius *= sc
							gp.StartRadius *= sc
						}
						gp.Bounds = opts.grpFillBounds.Transform(inv)
					case ScenePaintPathGradient, ScenePaintImage:
						gp.Bounds = opts.grpFillBounds.Transform(inv)
					}
				}
			}
			st.Fill = &gp
			if gp.Kind == ScenePaintSolid {
				st.Color = gp.Color
			}
		} else if vr.run.Fill != nil {
			st.Fill = pptxRemapTextPaint(vr.run.Fill, fillBox)
		}
		st.Stroke = cloneSceneStrokePtr(vr.run.Stroke)
		pptxRemapStrokePaint(st.Stroke, fillBox)
		st.Background = cloneColorPtr(vr.run.Highlight)
		st.Effects = cloneSceneEffectsPtr(vr.run.Effects)
		st.Matrix = shapeMat
		st.TableID = tableID
		st.TableRow = tableRow
		st.TableCol = tableCol
		linkURI := pptxEffectiveLinkURI(vr.run.LinkURI, vr.run.Action)
		if linkURI == "" {
			linkURI = elemLinkURI
		}
		st.LinkURI = linkURI
		scene.AddText(st)
		if useCustomUL {
			pptxEmitCustomUnderline(scene, curX, runBase, math.Max(st.Width, segW), effSz, vr.run, shapeMat, tableID, tableRow, tableCol)
		}
		if linkURI != "" {
			lb := gfxgo.RectXYWH(curX, curY, math.Max(st.Width, segW), math.Max(st.Height, vl.height))
			if !fullMat.IsZero() && !fullMat.IsIdentity() {
				lb = lb.Transform(fullMat)
			}
			scene.Links = append(scene.Links, SceneLink{Bounds: lb, URI: linkURI, TargetPage: -1})
		}
	}
	emitGapDecor := func(vr pptxVisualRun, gapX, gapW float64) {
		if gapW <= 1e-4 {
			return
		}
		hasUL := (vr.run.Underline || (vr.run.UnderlineStyle != "" && vr.run.UnderlineStyle != "none")) && vr.run.UnderlineStyle != "words"
		hasHL := vr.run.Highlight != nil && vr.run.Highlight.A > 0
		if !hasUL && !vr.run.Strikeout && !vr.run.DoubleStrike && !hasHL {
			return
		}
		effSz, baseShift := pptxEffectiveRunSize(vr.run)
		runBase := lineBaseline
		switch vl.fontAlign {
		case "t":
			runBase = lineContentTop + vr.ascent
		case "ctr":
			runBase = lineContentTop + (lineContentH-(vr.ascent+vr.descent))*0.5 + vr.ascent
		case "b":
			runBase = lineContentTop + lineContentH - vr.descent
		case "base":
			runBase = lineBaseline
		}
		runBase += baseShift
		runTopY := runBase - vr.ascent
		st := &SceneText{
			X:              gapX,
			Y:              runTopY,
			Width:          gapW,
			Height:         math.Max(vr.ascent+vr.descent, effSz),
			Baseline:       runBase,
			FontSize:       effSz,
			FontFamily:     vr.run.FontFamily,
			Bold:           vr.run.Bold,
			Italic:         vr.run.Italic,
			Color:          vr.run.Color,
			Underline:      vr.run.Underline,
			UnderlineStyle: vr.run.UnderlineStyle,
			UnderlineColor: cloneColorPtr(vr.run.UnderlineColor),
			Strikeout:      vr.run.Strikeout,
			DoubleStrike:   vr.run.DoubleStrike,
			Background:     cloneColorPtr(vr.run.Highlight),
			Matrix:         shapeMat,
			TableID:        tableID,
			TableRow:       tableRow,
			TableCol:       tableCol,
		}
		scene.AddText(st)
	}
	var prevEmittedRune rune
	hasPrevEmitted := false
	emittedClusters := 0
	emittedRunes := 0
	for ri, vr := range vl.runs {
		if vr.leadingShift != 0 {
			curX += vr.leadingShift
		}
		if vr.isTab {
			curX += vr.width
			hasPrevEmitted = false
			continue
		}
		if vr.isMath && vr.run.Math != nil {
			sz := vr.run.FontSize
			if sz <= 0 {
				sz = pptxDefaultFontSizePt
			}
			maxMW := math.Max(colW-vl.indent-vl.indentRight, 1)
			if rn := vr.run.Math.resolvedNode(); rn != nil && rn.Kind != ommlKindMathPara {
				maxMW = math.Max(colX+colW-vl.indentRight-curX, 1)
			}
			elems, mw, _, _ := renderMathFormulaToScene(vr.run.Math, fonts, curX, lineBaseline, sz, vr.run.Color, maxMW)
			if len(elems) > 0 {
				needGrp := !shapeMat.IsZero() && !shapeMat.IsIdentity()
				if needGrp {
					scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: shapeMat})
				}
				scene.Elements = append(scene.Elements, elems...)
				if needGrp {
					scene.PopGroup()
				}
			}
			if mw > 0 {
				curX += mw
			} else {
				curX += vr.width
			}
			hasPrevEmitted = false
			continue
		}
		if vr.text == "" {
			continue
		}
		if extraPerCluster > 0 {
			clusters := splitGraphemeClusters(vr.text)
			for _, cl := range clusters {
				cw := pptxMeasureTextSegment(vr.run, cl, fonts)
				emitRunText(ri, vr, cl, cw, 0)
				curX += cw
				emittedClusters++
				if emittedClusters < distTotalClusters {
					emitGapDecor(vr, curX, extraPerCluster)
					curX += extraPerCluster
				}
			}
			hasPrevEmitted = false
			continue
		}
		if extraPerSpace > 0 || extraPerCJKGap > 0 {
			hangTail := ""
			bodyText := vr.text
			if vl.hangingPunctW > 0 && ri == len(vl.runs)-1 {
				if _, sz := utf8.DecodeLastRuneInString(bodyText); sz > 0 && sz <= len(bodyText) {
					hangTail = bodyText[len(bodyText)-sz:]
					bodyText = bodyText[:len(bodyText)-sz]
				}
			}
			var segBuf strings.Builder
			flushSeg := func() {
				if segBuf.Len() == 0 {
					return
				}
				seg := segBuf.String()
				segBuf.Reset()
				pw := pptxMeasureTextSegment(vr.run, seg, fonts)
				emitRunText(ri, vr, seg, pw, 0)
				curX += pw
			}
			for _, ch := range bodyText {
				if ch == ' ' {
					flushSeg()
					spW := pptxMeasureTextSegment(vr.run, " ", fonts)
					emitGapDecor(vr, curX, spW+extraPerSpace)
					curX += spW + extraPerSpace
					hasPrevEmitted = false
					continue
				}
				if hasPrevEmitted && extraPerCJKGap > 0 && (isCJKRune(prevEmittedRune) || isCJKRune(ch)) {
					flushSeg()
					emitGapDecor(vr, curX, extraPerCJKGap)
					curX += extraPerCJKGap
				}
				segBuf.WriteRune(ch)
				prevEmittedRune = ch
				hasPrevEmitted = true
			}
			flushSeg()
			if hangTail != "" {
				hw := pptxMeasureTextSegment(vr.run, hangTail, fonts)
				emitRunText(ri, vr, hangTail, hw, 0)
				curX += hw
			}
			continue
		}
		if extraPerGap > 0 {
			rc := len([]rune(vr.text))
			runW := vr.width + float64(max(rc-1, 0))*extraPerGap
			emitRunText(ri, vr, vr.text, runW, extraPerGap)
			curX += runW
			emittedRunes += rc
			if emittedRunes < distTotalRunes {
				emitGapDecor(vr, curX, extraPerGap)
				curX += extraPerGap
			}
			hasPrevEmitted = false
			continue
		}
		emitRunText(ri, vr, vr.text, vr.width, 0)
		curX += vr.width
		lastR, _ := utf8.DecodeLastRuneInString(vr.text)
		if lastR != utf8.RuneError && lastR != ' ' {
			prevEmittedRune = lastR
			hasPrevEmitted = true
		} else {
			hasPrevEmitted = false
		}
	}
}

// pptxVerticalRuneStep 调用底层measureVerticalRune计算与渲染器完全同步的单字符竖直步进量
// 入参: fonts 字体目录, r 文本片段样式模型, ch 目标字符, renderMode 竖排渲染模式(eaVert或wordArtVert)
// 返回: float64 单字符竖直步进距离(pt)
func pptxVerticalRuneStep(fonts *fontCatalog, r SlideRun, ch rune, renderMode string) float64 {
	effSz, _ := pptxEffectiveRunSize(r)
	if fonts != nil {
		vm := fonts.measureVerticalRune(r.FontFamily, 0, r.Bold, r.Italic, effSz, ch, renderMode, r.Lang)
		return math.Max(vm.Step+r.CharSpacing, 0.5)
	}
	step := effSz * 1.12
	adv := estimateRuneAdvance(ch, effSz)
	vpStyle := verticalPunctStyle(ch)
	if vpStyle == vertPunctNormal && renderMode == "eaVert" && !isCJKRune(ch) {
		step = math.Max(adv, effSz*0.6)
	}
	return math.Max(step+r.CharSpacing, 0.5)
}

// pptxMeasureVerticalSegment 调用measureVerticalText计算整段竖排文本的精确列高度（与渲染器完全同步）
// 入参: fonts 字体目录, r 文本片段样式模型, text 待测量文本, renderMode 竖排渲染模式(eaVert或wordArtVert)
// 返回: float64 竖排片段精确高度(pt)
func pptxMeasureVerticalSegment(fonts *fontCatalog, r SlideRun, text, renderMode string) float64 {
	if text == "" {
		return 0
	}
	effSz, _ := pptxEffectiveRunSize(r)
	if fonts != nil {
		_, totalH := fonts.measureVerticalText(r.FontFamily, 0, r.Bold, r.Italic, effSz, r.CharSpacing, 1.0, text, renderMode, r.Lang)
		return math.Max(totalH, 0)
	}
	totalH := 0.0
	for _, ch := range text {
		totalH += pptxVerticalRuneStep(nil, r, ch, renderMode)
	}
	return totalH
}

// pptxIsEALang 判断BCP-47语言标签是否属于中日韩东亚语言体系
// 入参: lang 语言标签字符串
// 返回: bool 是否为东亚语言
func pptxIsEALang(lang string) bool {
	sc := langToThemeScript(lang)
	return sc == "Hans" || sc == "Hant" || sc == "Jpan" || sc == "Hang"
}

// pptxIsKumimojiChar 判断码点是否为可参与纵中横排版的ASCII数字或拉丁字母
// 入参: r 目标码点
// 返回: bool 是否为ASCII数字或拉丁字母
func pptxIsKumimojiChar(r rune) bool {
	return (r >= '0' && r <= '9') || (r >= 'a' && r <= 'z') || (r >= 'A' && r <= 'Z')
}

// pptxSplitVertTokens 将段落Run拆分为竖排排版单元（支持纵中横2位数字/拉丁原子块、换行、制表符与OMML公式）
// 入参: runs 段落文本片段切片, renderMode 竖排渲染模式, fonts 字体目录
// 返回: []pptxVertItem 竖排分词序列
func pptxSplitVertTokens(runs []SlideRun, renderMode string, fonts *fontCatalog) []pptxVertItem {
	var out []pptxVertItem
	splitNormal := func(r SlideRun, chunk string) {
		if chunk == "" {
			return
		}
		var segs []string
		if renderMode == "eaVert" {
			segs = splitLineBreakTokens(chunk)
		} else {
			segs = splitGraphemeClusters(chunk)
		}
		for _, seg := range segs {
			if seg == "" {
				continue
			}
			if seg == "\r\n" || seg == "\n" || seg == "\r" {
				out = append(out, pptxVertItem{text: "\n", run: r})
				continue
			}
			if seg == "\t" {
				out = append(out, pptxVertItem{text: "\t", run: r, isTab: true})
				continue
			}
			out = append(out, pptxVertItem{text: seg, run: r, height: pptxMeasureVerticalSegment(fonts, r, seg, renderMode)})
		}
	}
	for _, rawRun := range runs {
		if rawRun.Math != nil {
			sz := rawRun.FontSize
			if sz <= 0 {
				sz = pptxDefaultFontSizePt
			}
			_, masc, mdsc := measureOMML(rawRun.Math.resolvedNode(), fonts, sz, rawRun.Color)
			mh := masc + mdsc
			if mh <= 0 {
				mh = sz * 1.2
			}
			out = append(out, pptxVertItem{run: rawRun, height: mh, isMath: true, mathAsc: masc})
			continue
		}
		expanded := pptxExpandRunCaps(rawRun)
		for _, r := range expanded {
			if r.Text == "" {
				continue
			}
			if !r.Kumimoji {
				splitNormal(r, r.Text)
				continue
			}
			rs := []rune(r.Text)
			n := len(rs)
			segStart := 0
			for i := 0; i < n; {
				if pptxIsKumimojiChar(rs[i]) {
					j := i
					for j < n && pptxIsKumimojiChar(rs[j]) {
						j++
					}
					if j-i == 2 {
						if i > segStart {
							splitNormal(r, string(rs[segStart:i]))
						}
						effSz, _ := pptxEffectiveRunSize(r)
						out = append(out, pptxVertItem{
							text:       string(rs[i:j]),
							run:        r,
							height:     math.Max(effSz*1.05, 1.0),
							isKumimoji: true,
						})
						segStart = j
					}
					i = j
					continue
				}
				i++
			}
			if segStart < n {
				splitNormal(r, string(rs[segStart:]))
			}
		}
	}
	return out
}

// pptxResolveVertTabHeight 计算竖排模式下的制表符垂直跳距（完整支持l/r/ctr/dec四类制表位对齐）
// 入参: curY 当前列内纵坐标(pt), para 所属段落模型, tokens 竖排分词序列, tabIdx 制表符索引, renderMode 竖排渲染模式, fonts 字体目录
// 返回: float64 制表符垂直跳距(pt)
func pptxResolveVertTabHeight(curY float64, para SlideParagraph, tokens []pptxVertItem, tabIdx int, renderMode string, fonts *fontCatalog) float64 {
	defTab := para.DefaultTabSize
	if defTab <= 0 {
		defTab = pptxDefaultTabSizePt
	}
	target := 0.0
	align := "l"
	found := false
	for _, ts := range para.TabStops {
		if ts.Pos > curY+0.5 {
			target = ts.Pos
			align = ts.Align
			found = true
			break
		}
	}
	if para.IndentLeft > curY+0.5 && (!found || para.IndentLeft < target-0.5) {
		target = para.IndentLeft
		align = "l"
		found = true
	}
	if !found {
		target = (math.Floor(curY/defTab+1e-4) + 1.0) * defTab
	}
	if align == "l" || align == "" {
		return math.Max(target-curY, 0)
	}
	segH := 0.0
	preDecH := 0.0
	seenDec := false
	for k := tabIdx + 1; k < len(tokens); k++ {
		tk := tokens[k]
		if tk.isTab || tk.text == "\n" {
			break
		}
		segH += tk.height
		if align == "dec" && !seenDec {
			if dot := strings.IndexByte(tk.text, '.'); dot >= 0 {
				if tk.isKumimoji {
					preDecH += tk.height * 0.5
				} else {
					preDecH += pptxMeasureVerticalSegment(fonts, tk.run, tk.text[:dot], renderMode)
				}
				seenDec = true
			} else {
				preDecH += tk.height
			}
		}
	}
	switch align {
	case "r":
		return math.Max(target-segH-curY, 0)
	case "ctr":
		return math.Max(target-segH*0.5-curY, 0)
	case "dec":
		if !seenDec {
			preDecH = segH
		}
		return math.Max(target-preDecH-curY, 0)
	}
	return math.Max(target-curY, 0)
}

// pptxSameVertRunStyle 判断两个竖排文本片段是否具备可合并的完全相同样式
// 入参: a/b 待比较的两个文本片段
// 返回: bool 样式完全一致时返回true
func pptxSameVertRunStyle(a, b SlideRun) bool {
	return a.FontFamily == b.FontFamily && a.FontSize == b.FontSize && a.Lang == b.Lang && a.Bold == b.Bold && a.Italic == b.Italic && a.Underline == b.Underline && a.UnderlineStyle == b.UnderlineStyle && a.Strikeout == b.Strikeout && a.DoubleStrike == b.DoubleStrike && a.Baseline == b.Baseline && a.CharSpacing == b.CharSpacing && a.Kern == b.Kern && a.NormalizeH == b.NormalizeH && a.Kumimoji == b.Kumimoji && a.Color == b.Color && a.NoFill == b.NoFill && a.LinkURI == b.LinkURI && a.Fill == b.Fill && a.Stroke == b.Stroke && a.Highlight == b.Highlight && a.UnderlineColor == b.UnderlineColor && a.Effects == b.Effects && equalOpenTypeFeatures(a.OpenType, b.OpenType)
}

// pptxLastVertRune 获取当前竖排列末尾有效字符
// 入参: cur 当前竖排列指针
// 返回: rune 末尾字符, bool 是否存在有效字符
func pptxLastVertRune(cur *pptxVertCol) (rune, bool) {
	if len(cur.items) == 0 {
		return 0, false
	}
	last := cur.items[len(cur.items)-1]
	if last.isTab || last.isMath || last.isKumimoji || (len(last.textBuf) == 0 && last.text == "") {
		return 0, false
	}
	var r rune
	if len(last.textBuf) > 0 {
		r, _ = utf8.DecodeLastRune(last.textBuf)
	} else {
		r, _ = utf8.DecodeLastRuneInString(last.text)
	}
	if r == utf8.RuneError {
		return 0, false
	}
	return r, true
}

// pptxLayoutVerticalColsCore 执行竖排富文本折列核心实现，按可选1pt基准缓存加速normAutofit二分迭代
// 入参: origParas 待排版富文本段落列表, base 可选竖排1pt基准缓存切片, fontScale 字号缩放比, lnSpcRed 行距缩减比, maxH 单栏最大可用高度(pt), wrap 是否启用自动折列, spcFirstLast 首末段是否生效段前段后距, renderMode 竖排渲染模式, fonts 字体目录
// 返回: []pptxVertCol 折列后的竖排列切片, float64 竖排总宽度(pt)
func pptxLayoutVerticalColsCore(origParas []SlideParagraph, base []pptxBaseVertPara, fontScale, lnSpcRed, maxH float64, wrap, spcFirstLast bool, renderMode string, fonts *fontCatalog) ([]pptxVertCol, float64) {
	var cols []pptxVertCol
	totalW := 0.0
	useCache := base != nil
	for pi, origPara := range origParas {
		var bp pptxBaseVertPara
		para := origPara
		if useCache {
			bp = base[pi]
			para = pptxScaleParagraphForAutofit(origPara, fontScale, lnSpcRed)
		}
		defaultSz := pptxDefaultFontSizePt
		if para.EndParaFontSize > 0 {
			defaultSz = para.EndParaFontSize
		} else if useCache {
			defaultSz = math.Max(pptxDefaultFontSizePt*fontScale, 1.0)
		}
		var bulletRun SlideRun
		if len(para.Runs) > 0 {
			firstR := para.Runs[0]
			if useCache {
				firstSz := firstR.FontSize
				if firstSz <= 0 {
					firstSz = pptxDefaultFontSizePt
				}
				defaultSz = math.Max(firstSz*fontScale, 1.0)
			} else if firstR.FontSize > 0 {
				defaultSz = firstR.FontSize
			}
			bulletRun = SlideRun{Lang: firstR.Lang, FontFamily: firstR.FontFamily, Color: firstR.Color}
			if para.BulletColor == nil {
				bulletRun.NoFill = firstR.NoFill
				bulletRun.UseGroupFill = firstR.UseGroupFill
				bulletRun.Fill = cloneScenePaintPtr(firstR.Fill)
				bulletRun.Stroke = cloneSceneStrokePtr(firstR.Stroke)
				bulletRun.Effects = cloneSceneEffectsPtr(firstR.Effects)
			}
			if para.BulletBold != nil {
				bulletRun.Bold = *para.BulletBold
			} else if para.BulletAutoType != "" || firstR.Bold {
				bulletRun.Bold = firstR.Bold
			}
			if para.BulletItalic != nil {
				bulletRun.Italic = *para.BulletItalic
			} else if para.BulletAutoType != "" || firstR.Italic {
				bulletRun.Italic = firstR.Italic
			}
		} else {
			bulletRun = SlideRun{FontFamily: para.EndParaFontFamily, Color: gfxgo.Black}
			if para.BulletBold != nil {
				bulletRun.Bold = *para.BulletBold
			}
			if para.BulletItalic != nil {
				bulletRun.Italic = *para.BulletItalic
			}
		}
		if para.BulletFont != "" {
			bulletRun.FontFamily = para.BulletFont
		}
		if para.BulletColor != nil {
			bulletRun.Color = *para.BulletColor
		}
		bSz := defaultSz
		if para.BulletSizePt > 0 {
			bSz = para.BulletSizePt
		} else if para.BulletSizePct > 0 {
			bSz = defaultSz * para.BulletSizePct
		}
		bulletRun.FontSize = bSz
		hasBullet := para.Bullet != "" || len(para.BulletImage) > 0
		bulletAsp := 1.0
		if useCache {
			bulletAsp = bp.bulletAspect
		} else if len(para.BulletImage) > 0 {
			bulletAsp = pptxMeasureBulletImageAspect(para.BulletImage)
		}
		eaLnBrk := para.EastAsianLineBreak == nil || *para.EastAsianLineBreak
		calcColW := func(maxSz float64, isLast bool) float64 {
			if para.LineSpacingPt > 0 {
				return para.LineSpacingPt
			}
			natW := math.Max(maxSz*1.05, defaultSz*1.05)
			ls := para.LineSpacing
			if ls <= 0 {
				ls = pptxDefaultLineSpacing
			}
			if isLast && ls > 1.0 {
				return natW
			}
			return natW * ls
		}
		bulletY := math.Max(para.IndentLeft+para.FirstLine, 0)
		textIndent := bulletY
		if hasBullet {
			bh := bSz * 1.15
			if len(para.BulletImage) > 0 {
				bh = bSz * 1.05
			} else if para.Bullet != "" {
				if useCache && bp.bulletLinear {
					bh = math.Max(bp.bulletHPerPt*bSz, 0) + bSz*0.25
				} else {
					bh = pptxMeasureVerticalSegment(fonts, bulletRun, para.Bullet, renderMode) + bSz*0.25
				}
			}
			if para.FirstLine < 0 && para.IndentLeft >= bulletY+bh-0.5 {
				textIndent = para.IndentLeft
			} else {
				textIndent = bulletY + bh
			}
		}
		cur := pptxVertCol{
			paraIdx:   pi,
			indentTop: textIndent,
			indentBot: math.Max(para.IndentRight, 0),
			align:     para.Align,
			fontAlign: para.FontAlign,
		}
		if hasBullet {
			cur.bulletY = bulletY
			cur.bullet = para.Bullet
			cur.bulletRun = bulletRun
			cur.bulletImg = para.BulletImage
			cur.bulletFmt = para.BulletImageFormat
			cur.bulletSize = bSz
			cur.bulletAsp = bulletAsp
		}
		curMaxSz := defaultSz
		paraStartIdx := len(cols)
		var itemStep1 []float64
		var itemBaseCnt []int
		var itemLinear []bool
		flushCol := func(isLast, isSoftBreak bool) {
			for i := range cur.items {
				if len(cur.items[i].textBuf) > 0 {
					cur.items[i].text = string(cur.items[i].textBuf)
					cur.items[i].textBuf = nil
				}
			}
			cur.paraIdx = pi
			cur.lastInPara = isLast
			cur.softBreak = isSoftBreak
			cur.maxFontSize = curMaxSz
			cur.colW = calcColW(curMaxSz, isLast)
			cols = append(cols, cur)
			totalW += cur.colW
			nextIndent := math.Max(para.IndentLeft, 0)
			if hasBullet && nextIndent < textIndent && para.FirstLine < 0 {
				nextIndent = textIndent
			}
			cur = pptxVertCol{
				paraIdx:   pi,
				indentTop: nextIndent,
				indentBot: math.Max(para.IndentRight, 0),
				align:     para.Align,
				fontAlign: para.FontAlign,
			}
			if useCache {
				itemStep1 = itemStep1[:0]
				itemBaseCnt = itemBaseCnt[:0]
				itemLinear = itemLinear[:0]
			}
			curMaxSz = defaultSz
		}
		appendTextSeg := func(run SlideRun, seg string, segH, segStep1 float64, segBC int, segLin bool) {
			if seg == "" {
				return
			}
			effSz, _ := pptxEffectiveRunSize(run)
			if effSz > curMaxSz {
				curMaxSz = effSz
			}
			if len(cur.items) > 0 {
				lastIdx := len(cur.items) - 1
				last := &cur.items[lastIdx]
				if !last.isTab && !last.isMath && !last.isKumimoji && pptxSameVertRunStyle(last.run, run) {
					if len(last.textBuf) == 0 && last.text != "" {
						last.textBuf = make([]byte, 0, len(last.text)+len(seg)+16)
						last.textBuf = append(last.textBuf, last.text...)
						last.text = ""
					}
					oldH := last.height
					last.textBuf = append(last.textBuf, seg...)
					var newH float64
					if useCache && itemLinear[lastIdx] && segLin {
						itemStep1[lastIdx] += segStep1
						itemBaseCnt[lastIdx] += segBC
						totalHVal := itemStep1[lastIdx] * effSz
						if itemBaseCnt[lastIdx] > 1 {
							totalHVal += float64(itemBaseCnt[lastIdx]-1) * run.CharSpacing
						}
						newH = math.Max(totalHVal, 0)
					} else {
						if useCache {
							itemLinear[lastIdx] = false
						}
						newH = pptxMeasureVerticalSegment(fonts, last.run, string(last.textBuf), renderMode)
					}
					last.height = newH
					cur.contentH += newH - oldH
					return
				}
			}
			cur.items = append(cur.items, pptxVertItem{textBuf: append(make([]byte, 0, len(seg)+16), seg...), run: run, height: segH})
			if useCache {
				itemStep1 = append(itemStep1, segStep1)
				itemBaseCnt = append(itemBaseCnt, segBC)
				itemLinear = append(itemLinear, segLin)
			}
			cur.contentH += segH
		}
		popLastVertRune := func() (string, SlideRun, bool) {
			if len(cur.items) == 0 {
				return "", SlideRun{}, false
			}
			lastIdx := len(cur.items) - 1
			last := &cur.items[lastIdx]
			if last.isTab || last.isMath || last.isKumimoji || (len(last.textBuf) == 0 && last.text == "") {
				return "", SlideRun{}, false
			}
			if len(last.textBuf) == 0 {
				last.textBuf = append(last.textBuf, last.text...)
				last.text = ""
			}
			ch, sz := utf8.DecodeLastRune(last.textBuf)
			if sz == 0 || (sz == len(last.textBuf) && len(cur.items) == 1) {
				return "", SlideRun{}, false
			}
			tail := string(ch)
			runCopy := last.run
			oldH := last.height
			if sz == len(last.textBuf) {
				cur.items = cur.items[:lastIdx]
				if useCache {
					itemStep1 = itemStep1[:lastIdx]
					itemBaseCnt = itemBaseCnt[:lastIdx]
					itemLinear = itemLinear[:lastIdx]
				}
				cur.contentH = math.Max(cur.contentH-oldH, 0)
			} else {
				last.textBuf = last.textBuf[:len(last.textBuf)-sz]
				if useCache {
					itemLinear[lastIdx] = false
				}
				newH := pptxMeasureVerticalSegment(fonts, last.run, string(last.textBuf), renderMode)
				last.height = newH
				cur.contentH = math.Max(cur.contentH-(oldH-newH), 0)
			}
			return tail, runCopy, true
		}
		var vTokens []pptxVertItem
		if useCache {
			if len(bp.tokens) > 0 {
				vTokens = make([]pptxVertItem, len(bp.tokens))
				for ti, bt := range bp.tokens {
					sr := pptxScaleBaseRun(bt.baseRun, bt.origFontSize, bt.smallCap, fontScale)
					if bt.isMath {
						_, masc, mdsc := measureOMML(sr.Math.resolvedNode(), fonts, sr.FontSize, sr.Color)
						mh := masc + mdsc
						if mh <= 0 {
							mh = sr.FontSize * 1.2
						}
						vTokens[ti] = pptxVertItem{run: sr, height: mh, isMath: true, mathAsc: masc}
						continue
					}
					if bt.text == "\n" {
						vTokens[ti] = pptxVertItem{text: "\n", run: sr}
						continue
					}
					if bt.isTab {
						vTokens[ti] = pptxVertItem{text: "\t", run: sr, isTab: true}
						continue
					}
					effSz, _ := pptxEffectiveRunSize(sr)
					if bt.isKumimoji {
						vTokens[ti] = pptxVertItem{text: bt.text, run: sr, height: math.Max(effSz*1.05, 1.0), isKumimoji: true}
						continue
					}
					var segH float64
					if bt.linear {
						hVal := bt.heightPerPt * effSz
						if bt.baseCount > 1 {
							hVal += float64(bt.baseCount-1) * sr.CharSpacing
						}
						segH = math.Max(hVal, 0)
					} else {
						segH = pptxMeasureVerticalSegment(fonts, sr, bt.text, renderMode)
					}
					vTokens[ti] = pptxVertItem{text: bt.text, run: sr, height: segH}
				}
			}
		} else {
			vTokens = pptxSplitVertTokens(para.Runs, renderMode, fonts)
		}
		if len(vTokens) == 0 {
			flushCol(true, false)
		} else {
			for ti, tk := range vTokens {
				var btHeightPerPt float64
				var btBaseCount int
				var btLinear bool
				if useCache {
					bt := bp.tokens[ti]
					btHeightPerPt, btBaseCount, btLinear = bt.heightPerPt, bt.baseCount, bt.linear
				}
				if tk.text == "\n" {
					flushCol(false, true)
					continue
				}
				if tk.isTab {
					th := pptxResolveVertTabHeight(cur.indentTop+cur.contentH, para, vTokens, ti, renderMode, fonts)
					cur.items = append(cur.items, pptxVertItem{text: "\t", run: tk.run, height: th, isTab: true})
					if useCache {
						itemStep1 = append(itemStep1, 0)
						itemBaseCnt = append(itemBaseCnt, 0)
						itemLinear = append(itemLinear, false)
					}
					cur.contentH += th
					continue
				}
				if tk.isMath {
					sz := tk.run.FontSize
					if sz <= 0 {
						sz = pptxDefaultFontSizePt
					}
					if sz > curMaxSz {
						curMaxSz = sz
					}
					availH := math.Max(maxH-cur.indentTop-cur.indentBot, 1)
					if wrap && maxH > 0 && len(cur.items) > 0 && cur.contentH+tk.height > availH+0.5 {
						flushCol(false, false)
					}
					cur.items = append(cur.items, tk)
					if useCache {
						itemStep1 = append(itemStep1, 0)
						itemBaseCnt = append(itemBaseCnt, 0)
						itemLinear = append(itemLinear, false)
					}
					cur.contentH += tk.height
					continue
				}
				if tk.isKumimoji {
					effSz, _ := pptxEffectiveRunSize(tk.run)
					if effSz > curMaxSz {
						curMaxSz = effSz
					}
					availH := math.Max(maxH-cur.indentTop-cur.indentBot, 1)
					if wrap && maxH > 0 && len(cur.items) > 0 && cur.contentH+tk.height > availH+0.5 {
						flushCol(false, false)
					}
					cur.items = append(cur.items, tk)
					if useCache {
						itemStep1 = append(itemStep1, 0)
						itemBaseCnt = append(itemBaseCnt, 0)
						itemLinear = append(itemLinear, false)
					}
					cur.contentH += tk.height
					continue
				}
				seg := tk.text
				r := tk.run
				segH := tk.height
				availH := math.Max(maxH-cur.indentTop-cur.indentBot, 1)
				if wrap && maxH > 0 && len(cur.items) > 0 && cur.contentH+segH > availH+0.5 {
					firstR, _ := utf8.DecodeRuneInString(seg)
					type carriedSeg struct {
						seg string
						run SlideRun
					}
					var carried []carriedSeg
					if eaLnBrk {
						if firstR != utf8.RuneError && isKinsokuLineStartForbidden(firstR) {
							if para.HangingPunct && cur.contentH <= availH+0.5 && cur.contentH+segH <= availH+math.Max(segH, defaultSz)+0.5 {
								appendTextSeg(r, seg, segH, btHeightPerPt, btBaseCount, btLinear)
								flushCol(false, false)
								continue
							}
							if ps, pr, ok := popLastVertRune(); ok {
								carried = append(carried, carriedSeg{seg: ps, run: pr})
							}
						}
						for {
							lr, ok := pptxLastVertRune(&cur)
							if !ok || !isKinsokuLineEndForbidden(lr) {
								break
							}
							ps, pr, popped := popLastVertRune()
							if !popped {
								break
							}
							carried = append([]carriedSeg{{seg: ps, run: pr}}, carried...)
						}
					}
					flushCol(false, false)
					availH = math.Max(maxH-cur.indentTop-cur.indentBot, 1)
					for _, cItem := range carried {
						ch := pptxMeasureVerticalSegment(fonts, cItem.run, cItem.seg, renderMode)
						appendTextSeg(cItem.run, cItem.seg, ch, 0, 0, false)
					}
				}
				if wrap && maxH > 0 && len(cur.items) == 0 && segH > availH+0.5 {
					clusters := splitGraphemeClusters(seg)
					if len(clusters) > 1 {
						for _, cl := range clusters {
							clH := pptxMeasureVerticalSegment(fonts, r, cl, renderMode)
							if len(cur.items) > 0 && cur.contentH+clH > availH+0.5 {
								flushCol(false, false)
								availH = math.Max(maxH-cur.indentTop-cur.indentBot, 1)
							}
							appendTextSeg(r, cl, clH, 0, 0, false)
						}
						continue
					}
				}
				appendTextSeg(r, seg, segH, btHeightPerPt, btBaseCount, btLinear)
			}
			flushCol(true, false)
		}
		if len(cols) > paraStartIdx {
			if pi > 0 || spcFirstLast {
				spcBef := 0.0
				if para.SpaceBeforePct > 0 && math.Abs(para.SpaceBefore-para.spaceBeforeSnap) < 1e-4 {
					spcBef = para.SpaceBeforePct * cols[paraStartIdx].colW
				} else if para.SpaceBefore > 0 {
					spcBef = para.SpaceBefore
				}
				cols[paraStartIdx].spaceBefore = spcBef
				totalW += spcBef
			}
			if pi < len(origParas)-1 || spcFirstLast {
				spcAft := 0.0
				lastIdx := len(cols) - 1
				if para.SpaceAfterPct > 0 && math.Abs(para.SpaceAfter-para.spaceAfterSnap) < 1e-4 {
					spcAft = para.SpaceAfterPct * cols[lastIdx].colW
				} else if para.SpaceAfter > 0 {
					spcAft = para.SpaceAfter
				}
				cols[lastIdx].spaceAfter = spcAft
				totalW += spcAft
			}
		}
	}
	return cols, totalW
}

// pptxLayoutVerticalColsWithOpts 按东亚直排规则与首末段间距开关折列并支持纵中横、禁则与四类制表位
// 入参: paras 待排版富文本段落列表, maxH 单栏最大可用高度(pt), wrap 是否启用自动折列, spcFirstLast 首末段是否生效段前段后距, renderMode 竖排渲染模式, fonts 字体目录
// 返回: []pptxVertCol 折列后的竖排列切片, float64 竖排总宽度(pt)
func pptxLayoutVerticalColsWithOpts(paras []SlideParagraph, maxH float64, wrap, spcFirstLast bool, renderMode string, fonts *fontCatalog) ([]pptxVertCol, float64) {
	return pptxLayoutVerticalColsCore(paras, nil, 1.0, 0, maxH, wrap, spcFirstLast, renderMode, fonts)
}

// pptxMeasureVertPerPt 计算竖排文本在1pt基准字号下的线性步进总和与非Mark基础字形数
// 入参: fonts 字体目录, r 文本片段样式模型, text 待测量文本, renderMode 竖排渲染模式
// 返回: float64 1pt基准竖直步进总和, int 非Mark基础字形数, bool 是否可严格线性缩放
func pptxMeasureVertPerPt(fonts *fontCatalog, r SlideRun, text, renderMode string) (float64, int, bool) {
	if text == "" {
		return 0, 0, true
	}
	if fonts == nil {
		return 0, 0, false
	}
	vms, totalH := fonts.measureVerticalText(r.FontFamily, 0, r.Bold, r.Italic, 1.0, 0, 1.0, text, renderMode, r.Lang)
	baseCount := 0
	for _, vm := range vms {
		if vm.Step > 0 {
			baseCount++
		}
	}
	return totalH, baseCount, true
}

// pptxBuildBaseVertParas 为竖排normAutofit预构建各段分词与1pt基准步进缓存
// 入参: paras 原始富文本段落列表, renderMode 竖排渲染模式, fonts 字体目录
// 返回: []pptxBaseVertPara 竖排预分词缓存切片
func pptxBuildBaseVertParas(paras []SlideParagraph, renderMode string, fonts *fontCatalog) []pptxBaseVertPara {
	out := make([]pptxBaseVertPara, len(paras))
	for pi, para := range paras {
		var bulletRun SlideRun
		if len(para.Runs) > 0 {
			firstR := para.Runs[0]
			bulletRun = SlideRun{Lang: firstR.Lang, FontFamily: firstR.FontFamily, Color: firstR.Color}
			if para.BulletColor == nil {
				bulletRun.NoFill = firstR.NoFill
				bulletRun.UseGroupFill = firstR.UseGroupFill
				bulletRun.Fill = cloneScenePaintPtr(firstR.Fill)
				bulletRun.Stroke = cloneSceneStrokePtr(firstR.Stroke)
				bulletRun.Effects = cloneSceneEffectsPtr(firstR.Effects)
			}
			if para.BulletBold != nil {
				bulletRun.Bold = *para.BulletBold
			} else if para.BulletAutoType != "" || firstR.Bold {
				bulletRun.Bold = firstR.Bold
			}
			if para.BulletItalic != nil {
				bulletRun.Italic = *para.BulletItalic
			} else if para.BulletAutoType != "" || firstR.Italic {
				bulletRun.Italic = firstR.Italic
			}
		} else {
			bulletRun = SlideRun{FontFamily: para.EndParaFontFamily, Color: gfxgo.Black}
			if para.BulletBold != nil {
				bulletRun.Bold = *para.BulletBold
			}
			if para.BulletItalic != nil {
				bulletRun.Italic = *para.BulletItalic
			}
		}
		if para.BulletFont != "" {
			bulletRun.FontFamily = para.BulletFont
		}
		if para.BulletColor != nil {
			bulletRun.Color = *para.BulletColor
		}
		bp := pptxBaseVertPara{bulletAspect: 1.0}
		if len(para.BulletImage) > 0 {
			bp.bulletAspect = pptxMeasureBulletImageAspect(para.BulletImage)
		} else if para.Bullet != "" {
			bp.bulletHPerPt, bp.bulletBaseCount, bp.bulletLinear = pptxMeasureVertPerPt(fonts, bulletRun, para.Bullet, renderMode)
		}
		addNormal := func(r SlideRun, origSz float64, smallCap bool, chunk string) {
			if chunk == "" {
				return
			}
			var segs []string
			if renderMode == "eaVert" {
				segs = splitLineBreakTokens(chunk)
			} else {
				segs = splitGraphemeClusters(chunk)
			}
			for _, seg := range segs {
				if seg == "" {
					continue
				}
				if seg == "\r\n" || seg == "\n" || seg == "\r" {
					bp.tokens = append(bp.tokens, pptxBaseVertToken{text: "\n", baseRun: r, origFontSize: origSz, smallCap: smallCap})
					continue
				}
				if seg == "\t" {
					bp.tokens = append(bp.tokens, pptxBaseVertToken{text: "\t", baseRun: r, origFontSize: origSz, smallCap: smallCap, isTab: true})
					continue
				}
				h1, bc, lin := pptxMeasureVertPerPt(fonts, r, seg, renderMode)
				bp.tokens = append(bp.tokens, pptxBaseVertToken{text: seg, baseRun: r, origFontSize: origSz, smallCap: smallCap, heightPerPt: h1, baseCount: bc, linear: lin})
			}
		}
		for _, rawRun := range para.Runs {
			origSz := rawRun.FontSize
			if origSz <= 0 {
				origSz = pptxDefaultFontSizePt
			}
			if rawRun.Math != nil {
				bp.tokens = append(bp.tokens, pptxBaseVertToken{baseRun: rawRun, origFontSize: origSz, isMath: true})
				continue
			}
			isSmall := rawRun.Cap == "small"
			expanded := pptxExpandRunCaps(rawRun)
			for _, r := range expanded {
				if r.Text == "" {
					continue
				}
				runSmallCap := isSmall && r.FontSize < origSz-1e-6
				if !r.Kumimoji {
					addNormal(r, origSz, runSmallCap, r.Text)
					continue
				}
				rs := []rune(r.Text)
				n := len(rs)
				segStart := 0
				for i := 0; i < n; {
					if pptxIsKumimojiChar(rs[i]) {
						j := i
						for j < n && pptxIsKumimojiChar(rs[j]) {
							j++
						}
						if j-i == 2 {
							if i > segStart {
								addNormal(r, origSz, runSmallCap, string(rs[segStart:i]))
							}
							bp.tokens = append(bp.tokens, pptxBaseVertToken{text: string(rs[i:j]), baseRun: r, origFontSize: origSz, smallCap: runSmallCap, isKumimoji: true})
							segStart = j
						}
						i = j
						continue
					}
					i++
				}
				if segStart < n {
					addNormal(r, origSz, runSmallCap, string(rs[segStart:]))
				}
			}
		}
		out[pi] = bp
	}
	return out
}

// pptxLayoutVerticalColsFromCache 基于1pt基准缓存以指定缩放比与行距缩减快速执行竖排折列
// 入参: origParas 原始富文本段落列表, base 竖排1pt基准缓存, fontScale 字号缩放比, lnSpcRed 行距缩减比, maxH 单栏最大高度(pt), wrap 是否自动折列, spcFirstLast 首末段是否生效段距, renderMode 竖排渲染模式, fonts 字体目录
// 返回: []pptxVertCol 折列后的竖排列切片, float64 竖排总宽度(pt)
func pptxLayoutVerticalColsFromCache(origParas []SlideParagraph, base []pptxBaseVertPara, fontScale, lnSpcRed, maxH float64, wrap, spcFirstLast bool, renderMode string, fonts *fontCatalog) ([]pptxVertCol, float64) {
	return pptxLayoutVerticalColsCore(origParas, base, fontScale, lnSpcRed, maxH, wrap, spcFirstLast, renderMode, fonts)
}

// pptxFitsVertBands 判断竖排折列结果能否在指定多栏宽高内无溢出容纳
// 入参: cols 竖排列切片, totalW 竖排总宽(pt), innerW 可用宽度(pt), bandH 单栏最大高度(pt，<=0时跳过列高校验), numCol 栏数, spcFirstLast 首末段是否生效段距
// 返回: bool 是否无溢出容纳
func pptxFitsVertBands(cols []pptxVertCol, totalW, innerW, bandH float64, numCol int, spcFirstLast bool) bool {
	if len(cols) == 0 {
		return true
	}
	if numCol <= 1 {
		if totalW > innerW+0.5 {
			return false
		}
	} else {
		bi := 0
		curW := 0.0
		pendingAft := 0.0
		for ci, c := range cols {
			addBef := 0.0
			if curW > 0 {
				addBef = pendingAft + c.spaceBefore
			} else if ci == 0 && spcFirstLast {
				addBef = c.spaceBefore
			}
			if curW > 0 && curW+addBef+c.colW > innerW+0.5 {
				bi++
				if bi >= numCol {
					return false
				}
				curW = 0
				addBef = 0
			}
			if curW+addBef+c.colW > innerW+0.5 {
				return false
			}
			curW += addBef + c.colW
			pendingAft = c.spaceAfter
		}
	}
	if bandH > 0 {
		for _, c := range cols {
			if c.indentTop+c.contentH+c.indentBot > bandH+0.5 {
				return false
			}
		}
	}
	return true
}

// pptxFitsVertBandsWidthExact 严格按零宽容差判断竖排折列结果能否装入指定栏数与栏宽
// 入参: cols 竖排列切片, innerW 候选栏宽(pt), numCol 栏数, spcFirstLast 首末段是否生效段距
// 返回: bool 能否全部装入
func pptxFitsVertBandsWidthExact(cols []pptxVertCol, innerW float64, numCol int, spcFirstLast bool) bool {
	if len(cols) == 0 {
		return true
	}
	bi := 0
	curW := 0.0
	pendingAft := 0.0
	for ci, c := range cols {
		addBef := 0.0
		if curW > 0 {
			addBef = pendingAft + c.spaceBefore
		} else if ci == 0 && spcFirstLast {
			addBef = c.spaceBefore
		}
		if curW > 0 && curW+addBef+c.colW > innerW+1e-6 {
			bi++
			if bi >= numCol {
				return false
			}
			curW = 0
			addBef = 0
		}
		if curW+addBef+c.colW > innerW+1e-6 {
			return false
		}
		curW += addBef + c.colW
		pendingAft = c.spaceAfter
	}
	return true
}

// pptxBalancedVertBandsWidth 计算竖排多栏文本全部无溢出容纳所需的最小单栏宽度
// 入参: cols 竖排列切片, totalW 单栏排布总宽(pt), numCol 栏数, spcFirstLast 首末段是否生效段距
// 返回: float64 平衡后的最小单栏宽度(pt)
func pptxBalancedVertBandsWidth(cols []pptxVertCol, totalW float64, numCol int, spcFirstLast bool) float64 {
	if len(cols) == 0 {
		return 0
	}
	if numCol <= 1 {
		return totalW
	}
	singleBandW := 0.0
	pendingAft := 0.0
	maxColW := 0.0
	for ci, c := range cols {
		needSelf := c.colW
		if ci == 0 && spcFirstLast {
			needSelf += c.spaceBefore
		}
		if needSelf > maxColW {
			maxColW = needSelf
		}
		addBef := 0.0
		if singleBandW > 0 {
			addBef = pendingAft + c.spaceBefore
		} else if ci == 0 && spcFirstLast {
			addBef = c.spaceBefore
		}
		singleBandW += addBef + c.colW
		pendingAft = c.spaceAfter
	}
	if len(cols) <= numCol {
		return maxColW
	}
	lo := math.Max(maxColW, singleBandW/float64(numCol))
	hi := math.Max(singleBandW, maxColW)
	best := hi
	for iter := 0; iter < 18; iter++ {
		if hi-lo < 1e-4 {
			break
		}
		mid := 0.5 * (lo + hi)
		if pptxFitsVertBandsWidthExact(cols, mid, numCol, spcFirstLast) {
			best = mid
			hi = mid
		} else {
			lo = mid
		}
	}
	return best
}

// pptxRenderTextBoxVerticalEA 渲染东亚直排、蒙古文直排与艺术字竖排(eaVert/mongolianVert/wordArtVert/wordArtVertRtl)文本（含anchorCtr、无超框守卫对齐、项目符号、缩进、段距、装饰线、禁则、多栏与自动缩放）
// 入参: scene 目标页面场景, fonts 字体目录, innerX 内容区左边界(pt), innerY 内容区顶边界(pt), innerW 内容区宽度(pt), innerH 内容区高度(pt), opts 文本框排版选项, paras 富文本段落列表, shapeMat 形状局部变换矩阵, fullMat 完整全局变换矩阵, elemLinkURI 元素级回退超链接URI, tableID 所属表格标识, tableRow 所属表格行号, tableCol 所属表格列号
func pptxRenderTextBoxVerticalEA(scene *PageScene, fonts *fontCatalog, innerX, innerY, innerW, innerH float64, opts pptxTextBoxOptions, paras []SlideParagraph, shapeMat, fullMat gfxgo.Matrix, elemLinkURI, tableID string, tableRow, tableCol int) {
	rtlCols := opts.vert == "eaVert" || opts.vert == "wordArtVertRtl"
	renderMode := "eaVert"
	if opts.vert == "wordArtVert" || opts.vert == "wordArtVertRtl" {
		renderMode = "wordArtVert"
	}
	numCol := pptxClampNumCol(opts.numCol)
	spcCol := math.Max(opts.spcCol, 0)
	bandH := innerH
	if numCol > 1 {
		bandH = math.Max((innerH-spcCol*float64(numCol-1))/float64(numCol), 12.0)
	}
	fitsVert := func(cs []pptxVertCol, tw float64) bool {
		return pptxFitsVertBands(cs, tw, innerW, bandH, numCol, opts.spcFirstLastPara)
	}
	var cols []pptxVertCol
	var totalW float64
	usedCachedVert := false
	if opts.autoFit == "norm" && opts.preferCachedScale && ((opts.fontScale > 0 && opts.fontScale < 0.9999) || opts.lnSpcRed > 0) {
		effScale := opts.fontScale
		if effScale <= 0 || effScale > 1.0 {
			effScale = 1.0
		}
		baseVert := pptxBuildBaseVertParas(paras, renderMode, fonts)
		cols, totalW = pptxLayoutVerticalColsFromCache(paras, baseVert, effScale, opts.lnSpcRed, bandH, opts.wrap, opts.spcFirstLastPara, renderMode, fonts)
		usedCachedVert = true
		if !fitsVert(cols, totalW) && (innerW > 4.0 || bandH > 0) {
			hi := effScale
			lo := 0.02
			if lo > hi {
				lo = hi * 0.5
			}
			red := opts.lnSpcRed
			if !opts.hasExplicitLnSpcRed && red < 0.20 {
				red = 0.20
			}
			bestCols, bestW := pptxLayoutVerticalColsFromCache(paras, baseVert, lo, red, bandH, opts.wrap, opts.spcFirstLastPara, renderMode, fonts)
			for iter := 0; iter < 18; iter++ {
				if hi-lo < 1e-4 {
					break
				}
				mid := 0.5 * (lo + hi)
				cc, cw := pptxLayoutVerticalColsFromCache(paras, baseVert, mid, red, bandH, opts.wrap, opts.spcFirstLastPara, renderMode, fonts)
				if fitsVert(cc, cw) {
					bestCols, bestW = cc, cw
					lo = mid
				} else {
					hi = mid
				}
			}
			cols, totalW = bestCols, bestW
		}
	}
	if !usedCachedVert {
		workParas := paras
		if opts.autoFit != "norm" && opts.lnSpcRed > 0 {
			workParas = pptxScaleParagraphs(workParas, 1.0, opts.lnSpcRed)
		}
		cols, totalW = pptxLayoutVerticalColsWithOpts(workParas, bandH, opts.wrap, opts.spcFirstLastPara, renderMode, fonts)
		if opts.autoFit == "norm" && !fitsVert(cols, totalW) && (innerW > 4.0 || bandH > 0) {
			baseVert := pptxBuildBaseVertParas(paras, renderMode, fonts)
			stage1Fitted := false
			stage2Red := opts.lnSpcRed
			if !opts.hasExplicitLnSpcRed {
				stage2Red = 0.20
				cMax, wMax := pptxLayoutVerticalColsFromCache(paras, baseVert, 1.0, 0.20, bandH, opts.wrap, opts.spcFirstLastPara, renderMode, fonts)
				if fitsVert(cMax, wMax) {
					loR, hiR := 0.0, 0.20
					bestCols, bestW := cMax, wMax
					for iter := 0; iter < 12; iter++ {
						midR := 0.5 * (loR + hiR)
						cc, cw := pptxLayoutVerticalColsFromCache(paras, baseVert, 1.0, midR, bandH, opts.wrap, opts.spcFirstLastPara, renderMode, fonts)
						if fitsVert(cc, cw) {
							bestCols, bestW = cc, cw
							hiR = midR
						} else {
							loR = midR
						}
					}
					cols, totalW = bestCols, bestW
					stage1Fitted = true
				}
			}
			if !stage1Fitted {
				lo, hi := 0.02, 1.0
				bestCols, bestW := pptxLayoutVerticalColsFromCache(paras, baseVert, lo, stage2Red, bandH, opts.wrap, opts.spcFirstLastPara, renderMode, fonts)
				for iter := 0; iter < 18; iter++ {
					if hi-lo < 1e-4 {
						break
					}
					mid := 0.5 * (lo + hi)
					cc, cw := pptxLayoutVerticalColsFromCache(paras, baseVert, mid, stage2Red, bandH, opts.wrap, opts.spcFirstLastPara, renderMode, fonts)
					if fitsVert(cc, cw) {
						bestCols, bestW = cc, cw
						lo = mid
					} else {
						hi = mid
					}
				}
				cols, totalW = bestCols, bestW
			}
		}
	}
	if len(cols) == 0 {
		return
	}
	hasVertWarp := opts.textWarp != "" && opts.textWarp != "textNoShape" && opts.textWarp != "textPlain"
	hasVert3D := dmlHas3DSceneOrShape(opts.bodyScene3D, opts.bodyShape3D)
	targetScene := scene
	emitShapeMat := shapeMat
	emitFullMat := fullMat
	if hasVertWarp || hasVert3D {
		targetScene = &PageScene{Width: innerX*2 + innerW, Height: innerY*2 + innerH}
		emitShapeMat = gfxgo.Identity()
		emitFullMat = gfxgo.Identity()
	}
	clipV := opts.vertOverflow == "clip" || opts.vertOverflow == "ellipsis"
	clipH := opts.horzOverflow == "clip"
	if !hasVertWarp && (clipV || clipH) {
		clipRect := gfxgo.RectXYWH(innerX, innerY, innerW, innerH)
		if clipV && !clipH {
			clipRect = gfxgo.RectXYWH(-1e5, innerY, innerW+2e5, innerH)
		} else if clipH && !clipV {
			clipRect = gfxgo.RectXYWH(innerX, -1e5, innerW, innerH+2e5)
		}
		var pb gfxgo.PathBuilder
		pb.AddRect(clipRect)
		scene.PushClip(&SceneClip{Path: pb.Build(), Rule: gfxgo.FillNonZero, Matrix: shapeMat})
		defer scene.PopClip()
	}
	allocBands := min(numCol, max(len(cols), 1))
	bandCols := make([][]pptxVertCol, allocBands)
	bandWidths := make([]float64, allocBands)
	if numCol == 1 {
		bandCols[0] = cols
		bandWidths[0] = totalW
	} else {
		bi := 0
		curW := 0.0
		pendingAft := 0.0
		for ci, c := range cols {
			addBef := 0.0
			if curW > 0 {
				addBef = pendingAft + c.spaceBefore
			} else if ci == 0 && opts.spcFirstLastPara {
				addBef = c.spaceBefore
			}
			if curW > 0 && curW+addBef+c.colW > innerW+0.5 && bi+1 < allocBands {
				bi++
				curW = 0
				addBef = 0
			}
			bandCols[bi] = append(bandCols[bi], c)
			curW += addBef + c.colW
			bandWidths[bi] = curW
			pendingAft = c.spaceAfter
		}
	}
	for bi := 0; bi < len(bandCols); bi++ {
		bCols := bandCols[bi]
		if len(bCols) == 0 {
			continue
		}
		bW := bandWidths[bi]
		bandTop := innerY + float64(bi)*(bandH+spcCol)
		effBandTop := bandTop
		effBandH := bandH
		if opts.anchorCtr {
			maxColH := 0.0
			for _, c := range bCols {
				if ch := c.indentTop + c.contentH + c.indentBot; ch > maxColH {
					maxColH = ch
				}
			}
			if maxColH > 0 && (!opts.wrap || maxColH < bandH) {
				effBandTop = bandTop + (bandH-maxColH)*0.5
				effBandH = maxColH
			}
		}
		var curX float64
		extraColGap := 0.0
		if rtlCols {
			curX = innerX + innerW
			switch opts.vAlign {
			case "middle":
				curX = innerX + innerW - (innerW-bW)*0.5
			case "bottom":
				curX = innerX + bW
			case "just":
				if innerW > bW+0.5 && len(bCols) > 1 {
					extraColGap = (innerW - bW) / float64(len(bCols)-1)
				}
			case "dist":
				if innerW > bW+0.5 && len(bCols) > 0 {
					step := (innerW - bW) / float64(len(bCols))
					curX = innerX + innerW - step*0.5
					extraColGap = step
				}
			}
		} else {
			curX = innerX
			switch opts.vAlign {
			case "middle":
				curX = innerX + (innerW-bW)*0.5
			case "bottom":
				curX = innerX + (innerW - bW)
			case "just":
				if innerW > bW+0.5 && len(bCols) > 1 {
					extraColGap = (innerW - bW) / float64(len(bCols)-1)
				}
			case "dist":
				if innerW > bW+0.5 && len(bCols) > 0 {
					step := (innerW - bW) / float64(len(bCols))
					curX = innerX + step*0.5
					extraColGap = step
				}
			}
		}
		for ci, c := range bCols {
			colElemStart := len(targetScene.Elements)
			if ci > 0 || (bi == 0 && opts.spcFirstLastPara) {
				if rtlCols {
					curX -= c.spaceBefore
				} else {
					curX += c.spaceBefore
				}
			}
			if rtlCols {
				curX -= c.colW
			}
			hasBullet := len(c.bulletImg) > 0 || c.bullet != ""
			bulletGap := math.Max(c.indentTop-c.bulletY, 0)
			availH := math.Max(effBandH-c.indentTop-c.indentBot, 0)
			startY := effBandTop + c.indentTop
			bulletDrawY := effBandTop + c.bulletY
			extraPerRune := 0.0
			switch c.align {
			case "center":
				if hasBullet {
					spanH := bulletGap + c.contentH
					spanAvail := effBandH - c.bulletY - c.indentBot
					bulletDrawY = effBandTop + c.bulletY + (spanAvail-spanH)*0.5
					startY = bulletDrawY + bulletGap
				} else {
					startY += (availH - c.contentH) * 0.5
				}
			case "right":
				if hasBullet {
					spanH := bulletGap + c.contentH
					bulletDrawY = effBandTop + effBandH - c.indentBot - spanH
					startY = bulletDrawY + bulletGap
				} else {
					startY += availH - c.contentH
				}
			case "justify", "justLow":
				if !c.lastInPara && !c.softBreak && availH > c.contentH+0.5 {
					rc := 0
					for _, it := range c.items {
						if !it.isTab && !it.isMath {
							rc += len([]rune(it.text))
						}
					}
					if rc > 1 {
						extraPerRune = (availH - c.contentH) / float64(rc-1)
					}
				}
			case "dist", "thaiDist":
				if availH > c.contentH+0.5 {
					rc := 0
					for _, it := range c.items {
						if !it.isTab && !it.isMath {
							rc += len([]rune(it.text))
						}
					}
					if rc > 1 {
						extraPerRune = (availH - c.contentH) / float64(rc-1)
					} else if rc == 1 {
						startY += (availH - c.contentH) * 0.5
					}
				}
			}
			if len(c.bulletImg) > 0 {
				bsz := c.bulletSize
				if bsz <= 0 {
					bsz = pptxDefaultFontSizePt
				}
				imgH := bsz * 0.85
				asp := c.bulletAsp
				if asp <= 0 {
					asp = 1.0
				}
				imgW := imgH * asp
				bx := curX + math.Max((c.colW-imgW)*0.5, 0)
				targetScene.AddImage(&SceneImage{
					Data:    c.bulletImg,
					Format:  c.bulletFmt,
					Bounds:  gfxgo.RectXYWH(bx, bulletDrawY, imgW, imgH),
					Matrix:  emitShapeMat,
					Opacity: 1,
				})
			} else if c.bullet != "" {
				bsz := c.bulletRun.FontSize
				if bsz <= 0 {
					bsz = pptxDefaultFontSizePt
				}
				bt := buildSceneText(fonts, curX, bulletDrawY, bsz, c.bulletRun.FontFamily, c.bulletRun.Bold, c.bulletRun.Italic, c.bulletRun.Color, c.bullet)
				bt.Lang = c.bulletRun.Lang
				bt.Vertical = true
				bt.VerticalMode = renderMode
				pptxApplyBulletRunStyle(bt, c.bulletRun, gfxgo.RectXYWH(curX, bulletDrawY, bsz, math.Max(bt.Height, bsz)), opts)
				bt.Matrix = emitShapeMat
				bt.TableID = tableID
				bt.TableRow = tableRow
				bt.TableCol = tableCol
				targetScene.AddText(bt)
			}
			curY := startY
			for _, it := range c.items {
				if it.isTab {
					curY += it.height
					continue
				}
				if it.isMath && it.run.Math != nil {
					sz := it.run.FontSize
					if sz <= 0 {
						sz = pptxDefaultFontSizePt
					}
					elems, _, _, _ := renderMathFormulaToScene(it.run.Math, fonts, curX, curY+it.mathAsc, sz, it.run.Color, c.colW)
					if len(elems) > 0 {
						needGrp := !emitShapeMat.IsZero() && !emitShapeMat.IsIdentity()
						if needGrp {
							targetScene.PushGroup(&SceneGroup{Opacity: 1, Matrix: emitShapeMat})
						}
						targetScene.Elements = append(targetScene.Elements, elems...)
						if needGrp {
							targetScene.PopGroup()
						}
					}
					curY += it.height
					continue
				}
				if it.text == "" {
					continue
				}
				effSz, baseShift := pptxEffectiveRunSize(it.run)
				if it.isKumimoji {
					natW := pptxMeasureTextSegment(it.run, it.text, fonts)
					targetW := math.Max(effSz*0.96, 1.0)
					scaleX := 1.0
					if natW > targetW && natW > 1e-6 {
						scaleX = math.Max(targetW/natW, 0.45)
					}
					drawW := natW * scaleX
					kx := curX + (c.colW-drawW)*0.5 - baseShift*0.5
					asc, desc := effSz*0.85, effSz*0.20
					if fonts != nil {
						asc, desc, _ = fonts.lineMetrics(it.run.FontFamily, it.run.Bold, it.run.Italic, effSz)
					}
					ky := curY + (it.height-(asc+desc))*0.5
					if it.run.Highlight != nil && it.run.Highlight.A > 0 {
						var hpb gfxgo.PathBuilder
						hpb.AddRect(gfxgo.RectXYWH(kx, curY, math.Max(drawW, effSz*0.6), math.Max(it.height, effSz)))
						targetScene.AddPath(&ScenePath{
							Path:     hpb.Build(),
							Fill:     SolidScenePaint(*it.run.Highlight),
							FillRule: gfxgo.FillNonZero,
							Matrix:   emitShapeMat,
							Opacity:  1,
						})
					}
					st := buildSceneTextWithOpenType(fonts, kx, ky, effSz, it.run.FontFamily, 0, it.run.Bold, it.run.Italic, it.run.Color, it.text, pptxResolveRunOpenType(it.run))
					st.Lang = it.run.Lang
					st.Vertical = false
					st.Kumimoji = true
					st.CharScaleX = scaleX
					st.Underline = it.run.Underline
					st.UnderlineStyle = it.run.UnderlineStyle
					st.UnderlineColor = cloneColorPtr(it.run.UnderlineColor)
					st.Strikeout = it.run.Strikeout
					st.DoubleStrike = it.run.DoubleStrike
					kBox := gfxgo.RectXYWH(kx, ky, math.Max(drawW, effSz), math.Max(it.height, effSz))
					if it.run.NoFill {
						st.Color = gfxgo.Transparent
						st.Fill = nil
					} else if it.run.Fill != nil {
						st.Fill = pptxRemapTextPaint(it.run.Fill, kBox)
					}
					st.Stroke = cloneSceneStrokePtr(it.run.Stroke)
					pptxRemapStrokePaint(st.Stroke, kBox)
					st.Effects = cloneSceneEffectsPtr(it.run.Effects)
					st.Matrix = emitShapeMat
					st.TableID = tableID
					st.TableRow = tableRow
					st.TableCol = tableCol
					linkURI := pptxEffectiveLinkURI(it.run.LinkURI, it.run.Action)
					if linkURI == "" {
						linkURI = elemLinkURI
					}
					st.LinkURI = linkURI
					targetScene.AddText(st)
					if linkURI != "" {
						lb := gfxgo.RectXYWH(kx, curY, math.Max(drawW, effSz), math.Max(it.height, effSz))
						if !emitFullMat.IsZero() && !emitFullMat.IsIdentity() {
							lb = lb.Transform(emitFullMat)
						}
						targetScene.Links = append(targetScene.Links, SceneLink{Bounds: lb, URI: linkURI, TargetPage: -1})
					}
					curY += it.height + extraPerRune
					continue
				}
				colSlotW := c.colW
				if c.maxFontSize > 0 && c.maxFontSize < colSlotW {
					colSlotW = math.Max(c.maxFontSize, effSz)
				}
				slotOffset := (c.colW - colSlotW) * 0.5
				drawX := curX + slotOffset + (colSlotW-effSz)*0.5
				switch c.fontAlign {
				case "t":
					if rtlCols {
						drawX = curX + slotOffset + colSlotW - effSz
					} else {
						drawX = curX + slotOffset
					}
				case "b":
					if rtlCols {
						drawX = curX + slotOffset
					} else {
						drawX = curX + slotOffset + colSlotW - effSz
					}
				case "base":
					if rtlCols {
						drawX = curX + slotOffset + (colSlotW-effSz)*0.65
					} else {
						drawX = curX + slotOffset + (colSlotW-effSz)*0.35
					}
				}
				drawX -= baseShift * 0.5
				segH := it.height + float64(len([]rune(it.text)))*extraPerRune
				if it.run.Highlight != nil && it.run.Highlight.A > 0 {
					var hpb gfxgo.PathBuilder
					hpb.AddRect(gfxgo.RectXYWH(drawX, curY, effSz, math.Max(segH, effSz)))
					targetScene.AddPath(&ScenePath{
						Path:     hpb.Build(),
						Fill:     SolidScenePaint(*it.run.Highlight),
						FillRule: gfxgo.FillNonZero,
						Matrix:   emitShapeMat,
						Opacity:  1,
					})
				}
				emitVertSeg := func(segText string, segTopY, segBoxH float64, topRightPunct bool) {
					if segText == "" {
						return
					}
					px, py := drawX, segTopY
					isVert := true
					if topRightPunct {
						isVert = false
						asc := effSz * 0.85
						if fonts != nil {
							asc, _, _ = fonts.lineMetrics(it.run.FontFamily, it.run.Bold, it.run.Italic, effSz)
						}
						ocx, ocy := 0.24, 0.18
						if fonts != nil {
							r0, _ := utf8.DecodeRuneInString(segText)
							if face := fonts.resolveFace(it.run.FontFamily, it.run.Bold, it.run.Italic); face != nil {
								if gid, ok := face.GlyphID(r0); ok && gid != 0 {
									if ol, ok, err := face.Outline(gid); err == nil && ok && !ol.Empty() {
										oc := ol.Bounds().Center()
										ocx, ocy = oc.X, oc.Y
									}
								}
							}
						}
						px = drawX + effSz*0.74 - ocx*effSz
						py = segTopY + segBoxH*0.26 - asc + ocy*effSz
					}
					st := buildSceneTextWithOpenType(fonts, px, py, effSz, it.run.FontFamily, 0, it.run.Bold, it.run.Italic, it.run.Color, segText, pptxResolveRunOpenType(it.run))
					st.Lang = it.run.Lang
					st.Vertical = isVert
					if isVert {
						st.VerticalMode = renderMode
					}
					st.Kumimoji = it.run.Kumimoji
					if isVert {
						st.CharSpacing = it.run.CharSpacing + extraPerRune
					}
					st.Underline = it.run.Underline
					st.UnderlineStyle = it.run.UnderlineStyle
					st.UnderlineColor = cloneColorPtr(it.run.UnderlineColor)
					st.Strikeout = it.run.Strikeout
					st.DoubleStrike = it.run.DoubleStrike
					vBox := gfxgo.RectXYWH(drawX, segTopY, effSz, math.Max(segBoxH, effSz))
					if it.run.NoFill {
						st.Color = gfxgo.Transparent
						st.Fill = nil
					} else if it.run.Fill != nil {
						st.Fill = pptxRemapTextPaint(it.run.Fill, vBox)
					}
					st.Stroke = cloneSceneStrokePtr(it.run.Stroke)
					pptxRemapStrokePaint(st.Stroke, vBox)
					st.Effects = cloneSceneEffectsPtr(it.run.Effects)
					st.Matrix = emitShapeMat
					st.TableID = tableID
					st.TableRow = tableRow
					st.TableCol = tableCol
					linkURI := pptxEffectiveLinkURI(it.run.LinkURI, it.run.Action)
					if linkURI == "" {
						linkURI = elemLinkURI
					}
					st.LinkURI = linkURI
					targetScene.AddText(st)
					if linkURI != "" {
						lb := gfxgo.RectXYWH(drawX, segTopY, effSz, math.Max(segBoxH, effSz))
						if !emitFullMat.IsZero() && !emitFullMat.IsIdentity() {
							lb = lb.Transform(emitFullMat)
						}
						targetScene.Links = append(targetScene.Links, SceneLink{Bounds: lb, URI: linkURI, TargetPage: -1})
					}
				}
				hasTopRightPunct := false
				if renderMode == "eaVert" {
					for _, ch := range it.text {
						if verticalPunctStyle(ch) == vertPunctTopRight {
							hasTopRightPunct = true
							break
						}
					}
				}
				if hasTopRightPunct {
					var normBuf strings.Builder
					subY := curY
					flushNorm := func() {
						if normBuf.Len() == 0 {
							return
						}
						seg := normBuf.String()
						normBuf.Reset()
						nh := pptxMeasureVerticalSegment(fonts, it.run, seg, renderMode) + float64(len([]rune(seg)))*extraPerRune
						emitVertSeg(seg, subY, nh, false)
						subY += nh
					}
					for _, ch := range it.text {
						if verticalPunctStyle(ch) == vertPunctTopRight {
							flushNorm()
							pStep := pptxVerticalRuneStep(fonts, it.run, ch, renderMode)
							emitVertSeg(string(ch), subY, pStep, true)
							subY += pStep + extraPerRune
							continue
						}
						normBuf.WriteRune(ch)
					}
					flushNorm()
				} else {
					emitVertSeg(it.text, curY, segH, false)
				}
				curY += segH
			}
			colBuildTarget := "p:" + strconv.Itoa(c.paraIdx)
			for ei := colElemStart; ei < len(targetScene.Elements); ei++ {
				if targetScene.Elements[ei].BuildTarget == "" {
					targetScene.Elements[ei].ParagraphIndex = c.paraIdx
					targetScene.Elements[ei].BuildTarget = colBuildTarget
				}
			}
			if rtlCols {
				curX -= c.spaceAfter
				if ci+1 < len(bCols) {
					curX -= extraColGap
				}
			} else {
				curX += c.colW + c.spaceAfter
				if ci+1 < len(bCols) {
					curX += extraColGap
				}
			}
		}
	}
	if hasVertWarp || hasVert3D {
		outElems := targetScene.Elements
		var vertSrcBox gfxgo.Rect
		dstBox := gfxgo.RectXYWH(innerX, innerY, innerW, innerH)
		if hasVertWarp {
			for _, se := range outElems {
				if se.Kind == SceneElementText && se.Text != nil {
					b := gfxgo.RectXYWH(se.Text.X, se.Text.Y, math.Max(se.Text.Width, 1), math.Max(se.Text.Height, 1))
					if !se.Text.Matrix.IsZero() && !se.Text.Matrix.IsIdentity() {
						b = b.Transform(se.Text.Matrix)
					}
					if vertSrcBox.Empty() {
						vertSrcBox = b
					} else {
						vertSrcBox = vertSrcBox.Union(b)
					}
				}
			}
			outElems = dmlWarpTextElements(outElems, dstBox, opts.textWarp, opts.textWarpAdj, fonts)
		}
		for _, el := range outElems {
			if hasVert3D {
				if el.Kind == SceneElementPath && el.Path != nil && !el.Path.Path.Empty() {
					back3D, front3D := dmlBuild3DExtrusionElements(el.Path.Path, el.Path.Fill, opts.bodyShape3D, opts.bodyScene3D, shapeMat, opts.theme, opts.clrMap, nil)
					el.Path.Path = dmlProject3DFrontPath(el.Path.Path, opts.bodyScene3D, el.Path.Path.Bounds())
					scene.Elements = append(scene.Elements, back3D...)
					prefixSceneElementMatrix(&el, shapeMat)
					scene.Elements = append(scene.Elements, el)
					scene.Elements = append(scene.Elements, front3D...)
					continue
				}
				if el.Kind == SceneElementText && el.Text != nil {
					if el.Text.Color.A <= 0 && el.Text.Fill == nil && el.Text.Stroke == nil {
						if dmlScene3DHasProj(opts.bodyScene3D) {
							var rpb gfxgo.PathBuilder
							rpb.AddRect(gfxgo.RectXYWH(el.Text.X, el.Text.Y, math.Max(el.Text.Width, 1), math.Max(el.Text.Height, 1)))
							rp := rpb.Build()
							if pb := dmlProject3DFrontPath(rp, opts.bodyScene3D, rp.Bounds()).Bounds(); !pb.Empty() {
								el.Text.X = pb.Min.X
								el.Text.Y = pb.Min.Y
								el.Text.Width = math.Max(pb.Width(), 1)
								el.Text.Height = math.Max(pb.Height(), 1)
								el.Text.Baseline = pb.Min.Y + el.Text.Height*0.82
							}
						}
						prefixSceneElementMatrix(&el, shapeMat)
						scene.Elements = append(scene.Elements, el)
						continue
					}
					tr := buildTextRenderData(el.Text, fonts)
					if !tr.glyphPath.Empty() {
						fill := SolidScenePaint(el.Text.Color)
						if el.Text.Fill != nil && el.Text.Fill.Kind != ScenePaintNone {
							fill = *el.Text.Fill
						}
						refBounds := tr.glyphPath.Bounds()
						if !tr.fillDecor.Empty() {
							refBounds = refBounds.Union(tr.fillDecor.Bounds())
						}
						for _, sd := range tr.strokeDecors {
							if !sd.path.Empty() {
								refBounds = refBounds.Union(sd.path.Bounds())
							}
						}
						back3D, front3D := dmlBuild3DExtrusionElements(tr.glyphPath, fill, opts.bodyShape3D, opts.bodyScene3D, shapeMat, opts.theme, opts.clrMap, nil)
						scene.Elements = append(scene.Elements, back3D...)
						if dmlScene3DHasProj(opts.bodyScene3D) {
							projPath := dmlProject3DFrontPath(tr.glyphPath, opts.bodyScene3D, refBounds)
							scene.AddPath(&ScenePath{
								Path:     projPath,
								Fill:     fill,
								FillRule: gfxgo.FillNonZero,
								Stroke:   cloneSceneStrokePtr(el.Text.Stroke),
								Matrix:   shapeMat,
								Opacity:  1,
								Effects:  cloneSceneEffectsPtr(el.Text.Effects),
							})
							if !tr.synBoldPath.Empty() {
								projBold := dmlProject3DFrontPath(tr.synBoldPath, opts.bodyScene3D, refBounds)
								bw := math.Max(el.Text.FontSize*0.032, 0.35)
								scene.AddPath(&ScenePath{
									Path:    projBold,
									Stroke:  &SceneStroke{Paint: fill, Width: bw, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
									Matrix:  shapeMat,
									Opacity: 1,
								})
							}
							if !tr.fillDecor.Empty() {
								projDecor := dmlProject3DFrontPath(tr.fillDecor, opts.bodyScene3D, refBounds)
								decorFill := fill
								if el.Text.UnderlineColor != nil && el.Text.Underline {
									decorFill = SolidScenePaint(*el.Text.UnderlineColor)
								}
								scene.AddPath(&ScenePath{
									Path:     projDecor,
									Fill:     decorFill,
									FillRule: gfxgo.FillNonZero,
									Matrix:   shapeMat,
									Opacity:  1,
								})
							}
							for _, sd := range tr.strokeDecors {
								if sd.path.Empty() {
									continue
								}
								projSD := dmlProject3DFrontPath(sd.path, opts.bodyScene3D, refBounds)
								w := sd.width
								if w <= 0 {
									w = math.Max(el.Text.FontSize*0.065, 0.5)
								}
								scene.AddPath(&ScenePath{
									Path: projSD,
									Stroke: &SceneStroke{
										Paint: SolidScenePaint(sd.color),
										Width: w,
										Dash:  append([]float64(nil), sd.dash...),
										Cap:   gfxgo.CapRound,
										Join:  gfxgo.JoinRound,
									},
									Matrix:  shapeMat,
									Opacity: 1,
								})
							}
							for _, cl := range tr.colorLayers {
								if cl.path.Empty() {
									continue
								}
								projCL := dmlProject3DFrontPath(cl.path, opts.bodyScene3D, refBounds)
								lf := SolidScenePaint(cl.color)
								if cl.paint != nil && cl.paint.Kind != ScenePaintNone {
									lf = *cl.paint
								} else if cl.useForeground {
									lf = fill
								}
								op := cl.alpha
								if op <= 0 {
									op = 1
								}
								scene.AddPath(&ScenePath{
									Path:     projCL,
									Fill:     lf,
									FillRule: gfxgo.FillNonZero,
									Matrix:   shapeMat,
									Opacity:  op,
								})
							}
							selElems := dmlBuildSelectableWarpTextElems(el.Text, projPath.Bounds(), shapeMat, el, len(tr.colorLayers) > 0 || len(tr.bitmapGlyphs) > 0)
							scene.Elements = append(scene.Elements, selElems...)
						} else {
							prefixSceneElementMatrix(&el, shapeMat)
							scene.Elements = append(scene.Elements, el)
						}
						scene.Elements = append(scene.Elements, front3D...)
						continue
					}
				}
			}
			prefixSceneElementMatrix(&el, shapeMat)
			scene.Elements = append(scene.Elements, el)
		}
		for _, lk := range targetScene.Links {
			lb := lk.Bounds
			if hasVertWarp && !vertSrcBox.Empty() {
				lb = dmlWarpRectBounds(lb, vertSrcBox, dstBox, opts.textWarp, opts.textWarpAdj)
			}
			if hasVert3D && dmlScene3DHasProj(opts.bodyScene3D) && !lb.Empty() {
				var lpb gfxgo.PathBuilder
				lpb.AddRect(lb)
				lp := lpb.Build()
				if pb := dmlProject3DFrontPath(lp, opts.bodyScene3D, lb).Bounds(); !pb.Empty() {
					lb = pb
				}
			}
			if !fullMat.IsZero() && !fullMat.IsIdentity() {
				lb = lb.Transform(fullMat)
			}
			lk.Bounds = lb
			scene.Links = append(scene.Links, lk)
		}
	}
}

// pptxIsFollowPathWarp 判断艺术字变形预设是否属于沿圆弧或圆形路径排布的Follow Path类型
// 入参: warp 艺术字变形预设名
// 返回: bool 是否为Follow Path类艺术字
func pptxIsFollowPathWarp(warp string) bool {
	switch warp {
	case "textArchUp", "textArchDown", "textCircle", "textArchUpPour", "textArchDownPour", "textCirclePour":
		return true
	}
	return false
}

// pptxTransformPaintToLocal 将dstBox空间中的渐变或贴图画刷按字符锚点与旋转角映射至字符局部坐标系
// 入参: p dstBox空间中的场景画刷, pt 字符锚点坐标, ang 字符切线旋转角(弧度), offX 局部路径附加X偏移, offY 局部路径附加Y偏移
// 返回: ScenePaint 映射至字符局部坐标系后的场景画刷
func pptxTransformPaintToLocal(p ScenePaint, pt gfxgo.Point, ang, offX, offY float64) ScenePaint {
	if p.Kind == ScenePaintNone || p.Kind == ScenePaintSolid || p.Kind == ScenePaintPattern {
		return p
	}
	cp := *cloneScenePaintPtr(&p)
	inv := gfxgo.Translate(offX, offY).Mul(gfxgo.Rotate(-ang)).Mul(gfxgo.Translate(-pt.X, -pt.Y))
	switch cp.Kind {
	case ScenePaintLinear:
		cp.Start = inv.TransformPoint(p.Start)
		cp.End = inv.TransformPoint(p.End)
		if !p.Bounds.Empty() {
			cp.Bounds = p.Bounds.Transform(inv)
		}
	case ScenePaintRadial:
		cp.Start = inv.TransformPoint(p.Start)
		cp.End = inv.TransformPoint(p.End)
		if !p.Bounds.Empty() {
			dx, dy := offX-pt.X, offY-pt.Y
			cp.Bounds = gfxgo.Rect{
				Min: gfxgo.Pt(p.Bounds.Min.X+dx, p.Bounds.Min.Y+dy),
				Max: gfxgo.Pt(p.Bounds.Max.X+dx, p.Bounds.Max.Y+dy),
			}
		}
	case ScenePaintPathGradient, ScenePaintImage:
		if !p.Bounds.Empty() {
			dx, dy := offX-pt.X, offY-pt.Y
			cp.Bounds = gfxgo.Rect{
				Min: gfxgo.Pt(p.Bounds.Min.X+dx, p.Bounds.Min.Y+dy),
				Max: gfxgo.Pt(p.Bounds.Max.X+dx, p.Bounds.Max.Y+dy),
			}
		}
	}
	return cp
}

// pptxRenderFollowPathWordArt 按整串OpenType塑形后的字形簇弧长与切线角度精准排布拱形与圆形Follow Path艺术字（消费adj/adj2手柄，*Pour变体采用真实径向扇形字形轮廓点映射变形）
// 入参: scene 目标页面场景, fonts 字体目录, temp 预排版临时页面场景, srcBox 源文本包围盒, dstBox 目标变形包围盒, opts 文本框排版选项, warpMat 形状局部变换矩阵, effFullMat 完整全局变换矩阵, elemLinkURI 元素超链接URI, tableID 所属表格标识, tableRow 所属表格行号, tableCol 所属表格列号
func pptxRenderFollowPathWordArt(scene *PageScene, fonts *fontCatalog, temp *PageScene, srcBox, dstBox gfxgo.Rect, opts pptxTextBoxOptions, warpMat, effFullMat gfxgo.Matrix, elemLinkURI, tableID string, tableRow, tableCol int) {
	isPour := strings.HasSuffix(opts.textWarp, "Pour")
	isDown := opts.textWarp == "textArchDown" || opts.textWarp == "textArchDownPour"
	isCircle := opts.textWarp == "textCircle" || opts.textWarp == "textCirclePour"
	sw := math.Max(srcBox.Width(), 1.0)
	sh := math.Max(srcBox.Height(), 1.0)
	has3D := dmlHas3DSceneOrShape(opts.bodyScene3D, opts.bodyShape3D)
	if isPour {
		mapPourPt := func(uu, vv float64) gfxgo.Point {
			nx, ny := dmlWarpPoint(opts.textWarp, uu, vv, opts.textWarpAdj)
			return gfxgo.Pt(dstBox.Min.X+nx*dstBox.Width(), dstBox.Min.Y+ny*dstBox.Height())
		}
		for _, se := range temp.Elements {
			switch se.Kind {
			case SceneElementText:
				if se.Text == nil {
					continue
				}
				st := se.Text
				fill := SolidScenePaint(st.Color)
				if st.Fill != nil && st.Fill.Kind != ScenePaintNone {
					fill = *pptxRemapTextPaint(st.Fill, dstBox)
				}
				tr := buildTextRenderData(st, fonts)
				var runLinkBox gfxgo.Rect
				addRunBox := func(b gfxgo.Rect) {
					if b.Empty() {
						return
					}
					if runLinkBox.Empty() {
						runLinkBox = b
					} else {
						runLinkBox = runLinkBox.Union(b)
					}
				}
				hasRenderable := !tr.glyphPath.Empty() || len(tr.colorLayers) > 0 || len(tr.bitmapGlyphs) > 0
				if !tr.glyphPath.Empty() {
					wp := dmlWarpPathWithBoxes(tr.glyphPath, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
					if !wp.Empty() {
						drawWP := wp
						var back3D, front3D []SceneElement
						if has3D {
							back3D, front3D = dmlBuild3DExtrusionElements(wp, fill, opts.bodyShape3D, opts.bodyScene3D, warpMat, opts.theme, opts.clrMap, nil)
							if dmlScene3DHasProj(opts.bodyScene3D) {
								drawWP = dmlProject3DFrontPath(wp, opts.bodyScene3D, wp.Bounds())
							}
						}
						scene.Elements = append(scene.Elements, back3D...)
						scene.AddPath(&ScenePath{
							Path:     drawWP,
							Fill:     fill,
							FillRule: gfxgo.FillNonZero,
							Stroke:   cloneSceneStrokePtr(st.Stroke),
							Matrix:   warpMat,
							Opacity:  1,
							Effects:  cloneSceneEffectsPtr(st.Effects),
						})
						scene.Elements = append(scene.Elements, front3D...)
						addRunBox(drawWP.Bounds())
					}
				}
				if !tr.synBoldPath.Empty() {
					wb := dmlWarpPathWithBoxes(tr.synBoldPath, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
					if !wb.Empty() {
						bw := math.Max(st.FontSize*0.032, 0.35)
						scene.AddPath(&ScenePath{
							Path:    wb,
							Stroke:  &SceneStroke{Paint: fill, Width: bw, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
							Matrix:  warpMat,
							Opacity: 1,
						})
					}
				}
				if !tr.fillDecor.Empty() {
					wd := dmlWarpPathWithBoxes(tr.fillDecor, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
					if !wd.Empty() {
						decorFill := fill
						if st.UnderlineColor != nil && st.Underline {
							decorFill = SolidScenePaint(*st.UnderlineColor)
						}
						scene.AddPath(&ScenePath{Path: wd, Fill: decorFill, FillRule: gfxgo.FillNonZero, Matrix: warpMat, Opacity: 1})
					}
				}
				for _, sd := range tr.strokeDecors {
					if sd.path.Empty() {
						continue
					}
					ws := dmlWarpPathWithBoxes(sd.path, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
					if ws.Empty() {
						continue
					}
					w := sd.width
					if w <= 0 {
						w = math.Max(st.FontSize*0.065, 0.5)
					}
					scene.AddPath(&ScenePath{
						Path:    ws,
						Stroke:  &SceneStroke{Paint: SolidScenePaint(sd.color), Width: w, Dash: append([]float64(nil), sd.dash...), Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
						Matrix:  warpMat,
						Opacity: 1,
					})
				}
				for _, cl := range tr.colorLayers {
					if cl.path.Empty() {
						continue
					}
					wc := dmlWarpPathWithBoxes(cl.path, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
					if wc.Empty() {
						continue
					}
					lf := SolidScenePaint(cl.color)
					if cl.paint != nil && cl.paint.Kind != ScenePaintNone {
						lf = *pptxRemapTextPaint(cl.paint, dstBox)
					} else if cl.useForeground {
						lf = fill
					}
					op := cl.alpha
					if op <= 0 {
						op = 1
					}
					scene.AddPath(&ScenePath{Path: wc, Fill: lf, FillRule: gfxgo.FillNonZero, Matrix: warpMat, Opacity: op})
					addRunBox(wc.Bounds())
				}
				for _, bg := range tr.bitmapGlyphs {
					if len(bg.data) == 0 || bg.bounds.Empty() {
						continue
					}
					bc := bg.bounds.Center()
					u := clamp01((bc.X - srcBox.Min.X) / sw)
					v := clamp01((bc.Y - srcBox.Min.Y) / sh)
					du := 0.008
					uL, uR := math.Max(u-du, 0), math.Min(u+du, 1)
					if uR-uL < 1e-5 {
						uL, uR = 0, 0.01
					}
					pMid := mapPourPt(u, v)
					pL := mapPourPt(uL, v)
					pR := mapPourPt(uR, v)
					ang := math.Atan2(pR.Y-pL.Y, pR.X-pL.X)
					bw := math.Max(bg.bounds.Width()*dstBox.Width()/sw, 1.0)
					bh := math.Max(bg.bounds.Height()*dstBox.Height()/sh, 1.0)
					localMat := gfxgo.Translate(pMid.X, pMid.Y).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-bw*0.5, -bh*0.5))
					bRect := gfxgo.RectXYWH(0, 0, bw, bh)
					scene.AddImage(&SceneImage{
						Data:    bg.data,
						Format:  bg.format,
						Bounds:  bRect,
						Matrix:  warpMat.Mul(localMat),
						Opacity: 1,
					})
					addRunBox(bRect.Transform(localMat))
				}
				if !hasRenderable && st.Text != "" {
					gx := st.X
					for _, ch := range st.Text {
						cs := string(ch)
						cw := estimateRuneAdvance(ch, st.FontSize)
						if fonts != nil {
							cw = fonts.measureText(st.FontFamily, st.Bold, st.Italic, st.FontSize, cs)
						}
						u := clamp01((gx + cw*0.5 - srcBox.Min.X) / sw)
						v := clamp01((st.Baseline - srcBox.Min.Y) / sh)
						du := 0.008
						uL, uR := math.Max(u-du, 0), math.Min(u+du, 1)
						if uR-uL < 1e-5 {
							uL, uR = 0, 0.01
						}
						pMid := mapPourPt(u, v)
						pL := mapPourPt(uL, v)
						pR := mapPourPt(uR, v)
						ang := math.Atan2(pR.Y-pL.Y, pR.X-pL.X)
						ct := buildSceneTextWithOpenType(fonts, 0, 0, st.FontSize, st.FontFamily, st.Weight, st.Bold, st.Italic, st.Color, cs, st.OpenType)
						ct.Lang = st.Lang
						ct.Kumimoji = st.Kumimoji
						ct.Underline = st.Underline
						ct.UnderlineStyle = st.UnderlineStyle
						ct.UnderlineColor = cloneColorPtr(st.UnderlineColor)
						ct.Strikeout = st.Strikeout
						ct.DoubleStrike = st.DoubleStrike
						ct.Fill = cloneScenePaintPtr(st.Fill)
						ct.Stroke = cloneSceneStrokePtr(st.Stroke)
						ct.Effects = cloneSceneEffectsPtr(st.Effects)
						localMat := gfxgo.Translate(pMid.X, pMid.Y).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-cw*0.5, -ct.Baseline+ct.Y))
						ct.Matrix = warpMat.Mul(localMat)
						ct.TableID = tableID
						ct.TableRow = tableRow
						ct.TableCol = tableCol
						ct.LinkURI = st.LinkURI
						scene.AddText(ct)
						addRunBox(gfxgo.RectXYWH(0, 0, math.Max(cw, 1), math.Max(ct.Height, st.FontSize)).Transform(localMat))
						gx += cw + st.CharSpacing
					}
				}
				if hasRenderable && strings.TrimSpace(st.Text) != "" {
					selBox := runLinkBox
					if selBox.Empty() {
						selBox = dmlWarpRectBounds(gfxgo.RectXYWH(st.X, st.Y, math.Max(st.Width, 1), math.Max(st.Height, 1)), srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
					}
					selElems := dmlBuildSelectableWarpTextElems(st, selBox, warpMat, se, len(tr.colorLayers) > 0 || len(tr.bitmapGlyphs) > 0)
					scene.Elements = append(scene.Elements, selElems...)
				}
				if st.LinkURI != "" && st.LinkURI != elemLinkURI {
					lb := runLinkBox
					if lb.Empty() {
						lb = dstBox
					}
					if !effFullMat.IsZero() && !effFullMat.IsIdentity() {
						lb = lb.Transform(effFullMat)
					}
					scene.Links = append(scene.Links, SceneLink{Bounds: lb, URI: st.LinkURI, TargetPage: -1})
				}
			case SceneElementPath:
				if se.Path == nil || se.Path.Path.Empty() {
					continue
				}
				srcP := se.Path.Path
				if !se.Path.Matrix.IsZero() && !se.Path.Matrix.IsIdentity() {
					srcP = srcP.Transform(se.Path.Matrix)
				}
				wp := dmlWarpPathWithBoxes(srcP, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
				if !wp.Empty() {
					cp := *se.Path
					cp.Path = wp
					cp.Matrix = warpMat
					scene.AddPath(&cp)
				}
			default:
				cp := se
				prefixSceneElementMatrix(&cp, warpMat)
				scene.Elements = append(scene.Elements, cp)
			}
		}
		if elemLinkURI != "" {
			lb := dstBox
			if !effFullMat.IsZero() && !effFullMat.IsIdentity() {
				lb = lb.Transform(effFullMat)
			}
			scene.Links = append(scene.Links, SceneLink{Bounds: lb, URI: elemLinkURI, TargetPage: -1})
		}
		return
	}
	var startAng, endAng float64
	if isCircle {
		stDeg := dmlWarpAngleDeg(opts.textWarpAdj, "adj", -90.0)
		startAng = stDeg * math.Pi / 180.0
		endAng = (stDeg + 360.0) * math.Pi / 180.0
	} else if isDown {
		stDeg := dmlWarpAngleDeg(opts.textWarpAdj, "adj", 0.0)
		normDeg := math.Mod(stDeg, 360.0)
		if normDeg > 270.0 {
			normDeg -= 360.0
		}
		if normDeg < -90.0 {
			normDeg += 360.0
		}
		var span float64
		if normDeg <= 90.0 {
			span = 180.0 - 2.0*normDeg
		} else {
			span = 2.0*normDeg - 180.0
		}
		if span < 20.0 {
			span = 20.0
		}
		if span > 340.0 {
			span = 340.0
		}
		startAng = (90.0 + span*0.5) * math.Pi / 180.0
		endAng = (90.0 - span*0.5) * math.Pi / 180.0
	} else {
		stDeg := mod360(dmlWarpAngleDeg(opts.textWarpAdj, "adj", 180.0))
		var span float64
		if stDeg >= 90.0 && stDeg < 270.0 {
			span = 2.0 * (270.0 - stDeg)
		} else if stDeg >= 270.0 {
			span = 2.0 * (stDeg - 270.0)
		} else {
			span = 180.0 + 2.0*stDeg
		}
		if span < 20.0 {
			span = 20.0
		}
		if span > 340.0 {
			span = 340.0
		}
		startAng = (270.0 - span*0.5) * math.Pi / 180.0
		endAng = (270.0 + span*0.5) * math.Pi / 180.0
	}
	cx, cy := dstBox.Center().X, dstBox.Center().Y
	thickAdj := dmlWarpAdj(opts.textWarpAdj, "adj2", 0.5, 0.1, 0.9)
	insetR := math.Min(sh*0.45, math.Min(dstBox.Width(), dstBox.Height())*0.35*thickAdj)
	rx := math.Max(dstBox.Width()*0.5-insetR, 4.0)
	ry := math.Max(dstBox.Height()*0.5-insetR, 4.0)
	if !isCircle {
		spanDeg := math.Abs(endAng-startAng) * 180.0 / math.Pi
		if spanDeg <= 180.0 {
			ry = math.Max(dstBox.Height()-insetR*1.6, 4.0)
			if isDown {
				cy = dstBox.Min.Y + insetR*0.6
			} else {
				cy = dstBox.Max.Y - insetR*0.6
			}
		}
	}
	const samples = 256
	var arcLens [samples + 1]float64
	var angs [samples + 1]float64
	var prevX, prevY float64
	for i := 0; i <= samples; i++ {
		t := float64(i) / float64(samples)
		th := startAng + (endAng-startAng)*t
		angs[i] = th
		px := cx + rx*math.Cos(th)
		py := cy + ry*math.Sin(th)
		if i > 0 {
			arcLens[i] = arcLens[i-1] + math.Hypot(px-prevX, py-prevY)
		}
		prevX, prevY = px, py
	}
	totalArc := math.Max(arcLens[samples], 1.0)
	sampleAtArc := func(s, radialOff float64) (gfxgo.Point, float64) {
		if s < 0 {
			s = 0
		} else if s > totalArc {
			s = totalArc
		}
		lo, hi := 0, samples
		for lo < hi {
			mid := (lo + hi) >> 1
			if arcLens[mid] < s {
				lo = mid + 1
			} else {
				hi = mid
			}
		}
		idx := lo
		if idx <= 0 {
			idx = 1
		}
		segLen := math.Max(arcLens[idx]-arcLens[idx-1], 1e-9)
		frac := clamp01((s - arcLens[idx-1]) / segLen)
		th := angs[idx-1] + (angs[idx]-angs[idx-1])*frac
		dirSign := 1.0
		if endAng < startAng {
			dirSign = -1.0
		}
		tx := -rx * math.Sin(th) * dirSign
		ty := ry * math.Cos(th) * dirSign
		tLen := math.Max(math.Hypot(tx, ty), 1e-9)
		tx /= tLen
		ty /= tLen
		nx, ny := -ty, tx
		if isDown {
			nx, ny = ty, -tx
		}
		px := cx + rx*math.Cos(th) + nx*radialOff
		py := cy + ry*math.Sin(th) + ny*radialOff
		return gfxgo.Pt(px, py), math.Atan2(ty, tx)
	}
	arcScale := 1.0
	arcStart := (totalArc - sw) * 0.5
	if sw > totalArc {
		arcScale = totalArc / sw
		arcStart = 0
	}
	if arcStart < 0 {
		arcStart = 0
	}
	midY := srcBox.Center().Y
	placeAt := func(srcX, srcY float64) (gfxgo.Point, float64) {
		s := arcStart + (srcX-srcBox.Min.X)*arcScale
		radOff := srcY - midY
		if isDown {
			radOff = -radOff
		}
		return sampleAtArc(s, radOff)
	}
	for _, se := range temp.Elements {
		switch se.Kind {
		case SceneElementText:
			if se.Text == nil {
				continue
			}
			st := se.Text
			fill := SolidScenePaint(st.Color)
			if st.Fill != nil && st.Fill.Kind != ScenePaintNone {
				fill = *pptxRemapTextPaint(st.Fill, dstBox)
			}
			shaped := st
			if len(shaped.Glyphs) == 0 && st.Text != "" {
				shaped = buildSceneTextWithOpenType(fonts, st.X, st.Y, st.FontSize, st.FontFamily, st.Weight, st.Bold, st.Italic, st.Color, st.Text, st.OpenType)
			}
			scaleX := shaped.CharScaleX
			if scaleX <= 0 {
				scaleX = 1.0
			}
			var runLinkBox gfxgo.Rect
			addRunBox := func(b gfxgo.Rect) {
				if b.Empty() {
					return
				}
				if runLinkBox.Empty() {
					runLinkBox = b
				} else {
					runLinkBox = runLinkBox.Union(b)
				}
			}
			hasVectorEmitted := false
			hasColorEmitted := false
			spacingAcc := 0.0
			seenBase := false
			for gi := 0; gi < len(shaped.Glyphs); {
				gj := gi + 1
				for gj < len(shaped.Glyphs) && (isCombiningMarkRune(shaped.Glyphs[gj].Rune) || shaped.Glyphs[gj].Advance <= 0) {
					gj++
				}
				if seenBase {
					spacingAcc += st.CharSpacing
				}
				seenBase = true
				baseX := shaped.Glyphs[gi].X
				cGlyphs := make([]SceneGlyph, gj-gi)
				var csBuf strings.Builder
				cw := 0.0
				for k := gi; k < gj; k++ {
					g := shaped.Glyphs[k]
					g.X -= baseX
					cGlyphs[k-gi] = g
					if g.Rune != 0 {
						csBuf.WriteRune(g.Rune)
					}
					if g.Advance > 0 {
						cw += g.Advance * scaleX
					}
				}
				if cw <= 0 {
					cw = st.FontSize * 0.5 * scaleX
				}
				gx := st.X + baseX*scaleX + spacingAcc
				pt, ang := placeAt(gx+cw*0.5, st.Baseline)
				ct := &SceneText{
					X:              0,
					Y:              0,
					Width:          cw,
					Height:         st.Height,
					FontSize:       st.FontSize,
					Baseline:       st.Baseline - st.Y,
					FontFamily:     st.FontFamily,
					Weight:         st.Weight,
					Bold:           st.Bold,
					Italic:         st.Italic,
					Color:          st.Color,
					Text:           csBuf.String(),
					Lang:           st.Lang,
					Glyphs:         cGlyphs,
					CharScaleX:     scaleX,
					Kumimoji:       st.Kumimoji,
					Underline:      st.Underline,
					UnderlineStyle: st.UnderlineStyle,
					UnderlineColor: cloneColorPtr(st.UnderlineColor),
					Strikeout:      st.Strikeout,
					DoubleStrike:   st.DoubleStrike,
					Fill:           cloneScenePaintPtr(st.Fill),
					Stroke:         cloneSceneStrokePtr(st.Stroke),
					Effects:        cloneSceneEffectsPtr(st.Effects),
					OpenType:       cloneOpenTypeFeaturesPtr(st.OpenType),
				}
				tr := buildTextRenderData(ct, fonts)
				localGMat := gfxgo.Translate(pt.X, pt.Y).Mul(gfxgo.Rotate(ang))
				localCharMat := localGMat.Mul(gfxgo.Translate(-cw*0.5, -ct.Baseline))
				charMat := warpMat.Mul(localCharMat)
				localFill := pptxTransformPaintToLocal(fill, pt, ang, 0, 0)
				charFill := pptxTransformPaintToLocal(fill, pt, ang, cw*0.5, ct.Baseline)
				localStroke := cloneSceneStrokePtr(st.Stroke)
				if localStroke != nil && localStroke.Paint.Kind != ScenePaintNone && localStroke.Paint.Kind != ScenePaintSolid {
					localStroke.Paint = pptxTransformPaintToLocal(*pptxRemapTextPaint(&localStroke.Paint, dstBox), pt, ang, 0, 0)
				}
				if !tr.glyphPath.Empty() || len(tr.colorLayers) > 0 || len(tr.bitmapGlyphs) > 0 {
					hasVectorEmitted = true
					if len(tr.colorLayers) > 0 || len(tr.bitmapGlyphs) > 0 {
						hasColorEmitted = true
					}
					if !tr.glyphPath.Empty() {
						localPath := tr.glyphPath.Transform(gfxgo.Translate(-cw*0.5, -ct.Baseline))
						gMat := warpMat.Mul(localGMat)
						if has3D {
							back3D, front3D := dmlBuild3DExtrusionElements(localPath, localFill, opts.bodyShape3D, opts.bodyScene3D, gMat, opts.theme, opts.clrMap, nil)
							drawP := localPath
							if dmlScene3DHasProj(opts.bodyScene3D) {
								drawP = dmlProject3DFrontPath(localPath, opts.bodyScene3D, localPath.Bounds())
							}
							scene.Elements = append(scene.Elements, back3D...)
							scene.AddPath(&ScenePath{
								Path:     drawP,
								Fill:     localFill,
								FillRule: gfxgo.FillNonZero,
								Stroke:   localStroke,
								Matrix:   gMat,
								Opacity:  1,
								Effects:  cloneSceneEffectsPtr(st.Effects),
							})
							scene.Elements = append(scene.Elements, front3D...)
							addRunBox(drawP.Bounds().Transform(localGMat))
						} else {
							scene.AddPath(&ScenePath{
								Path:     localPath,
								Fill:     localFill,
								FillRule: gfxgo.FillNonZero,
								Stroke:   localStroke,
								Matrix:   gMat,
								Opacity:  1,
								Effects:  cloneSceneEffectsPtr(st.Effects),
							})
							addRunBox(localPath.Bounds().Transform(localGMat))
						}
					}
					if !tr.synBoldPath.Empty() {
						bw := math.Max(st.FontSize*0.032, 0.35)
						scene.AddPath(&ScenePath{
							Path:    tr.synBoldPath,
							Stroke:  &SceneStroke{Paint: charFill, Width: bw, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
							Matrix:  charMat,
							Opacity: 1,
						})
					}
					if !tr.fillDecor.Empty() {
						decorFill := charFill
						if st.UnderlineColor != nil && st.Underline {
							decorFill = SolidScenePaint(*st.UnderlineColor)
						}
						scene.AddPath(&ScenePath{
							Path:     tr.fillDecor,
							Fill:     decorFill,
							FillRule: gfxgo.FillNonZero,
							Matrix:   charMat,
							Opacity:  1,
						})
					}
					for _, sd := range tr.strokeDecors {
						if sd.path.Empty() {
							continue
						}
						w := sd.width
						if w <= 0 {
							w = math.Max(st.FontSize*0.065, 0.5)
						}
						scene.AddPath(&ScenePath{
							Path:    sd.path,
							Stroke:  &SceneStroke{Paint: SolidScenePaint(sd.color), Width: w, Dash: append([]float64(nil), sd.dash...), Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
							Matrix:  charMat,
							Opacity: 1,
						})
					}
					for _, cl := range tr.colorLayers {
						if cl.path.Empty() {
							continue
						}
						lf := SolidScenePaint(cl.color)
						if cl.paint != nil && cl.paint.Kind != ScenePaintNone {
							lf = pptxTransformPaintToLocal(*pptxRemapTextPaint(cl.paint, dstBox), pt, ang, cw*0.5, ct.Baseline)
						} else if cl.useForeground {
							lf = charFill
						}
						op := cl.alpha
						if op <= 0 {
							op = 1
						}
						scene.AddPath(&ScenePath{Path: cl.path, Fill: lf, FillRule: gfxgo.FillNonZero, Matrix: charMat, Opacity: op})
						addRunBox(cl.path.Bounds().Transform(localCharMat))
					}
					for _, bg := range tr.bitmapGlyphs {
						if len(bg.data) == 0 || bg.bounds.Empty() {
							continue
						}
						scene.AddImage(&SceneImage{Data: bg.data, Format: bg.format, Bounds: bg.bounds, Matrix: charMat, Opacity: 1})
						addRunBox(bg.bounds.Transform(localCharMat))
					}
				} else {
					if strings.TrimSpace(ct.Text) != "" || !hasVectorEmitted {
						ct.Matrix = charMat
						ct.TableID = tableID
						ct.TableRow = tableRow
						ct.TableCol = tableCol
						ct.LinkURI = st.LinkURI
						scene.AddText(ct)
					}
					addRunBox(gfxgo.RectXYWH(0, 0, math.Max(cw, 1), math.Max(ct.Height, st.FontSize)).Transform(localCharMat))
				}
				gi = gj
			}
			if hasVectorEmitted && strings.TrimSpace(st.Text) != "" {
				selBox := runLinkBox
				if selBox.Empty() {
					selBox = dstBox
				}
				selElems := dmlBuildSelectableWarpTextElems(st, selBox, warpMat, se, hasColorEmitted)
				scene.Elements = append(scene.Elements, selElems...)
			}
			if st.LinkURI != "" && st.LinkURI != elemLinkURI {
				lb := runLinkBox
				if lb.Empty() {
					lb = dstBox
				}
				if !effFullMat.IsZero() && !effFullMat.IsIdentity() {
					lb = lb.Transform(effFullMat)
				}
				scene.Links = append(scene.Links, SceneLink{Bounds: lb, URI: st.LinkURI, TargetPage: -1})
			}
		case SceneElementImage:
			if se.Image == nil {
				continue
			}
			img := *se.Image
			b := img.Bounds
			if !img.Matrix.IsZero() && !img.Matrix.IsIdentity() {
				b = b.Transform(img.Matrix)
			}
			pt, ang := placeAt(b.Center().X, b.Center().Y)
			bw, bh := math.Max(b.Width(), 1.0), math.Max(b.Height(), 1.0)
			img.Bounds = gfxgo.RectXYWH(0, 0, bw, bh)
			img.Matrix = warpMat.Mul(gfxgo.Translate(pt.X, pt.Y)).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-bw*0.5, -bh*0.5))
			scene.AddImage(&img)
		case SceneElementPath:
			if se.Path == nil || se.Path.Path.Empty() {
				continue
			}
			sp := *se.Path
			pb := sp.Path.Bounds()
			if !sp.Matrix.IsZero() && !sp.Matrix.IsIdentity() {
				sp.Path = sp.Path.Transform(sp.Matrix)
				pb = sp.Path.Bounds()
			}
			pc := pb.Center()
			pt, ang := placeAt(pc.X, pc.Y)
			sp.Matrix = warpMat.Mul(gfxgo.Translate(pt.X, pt.Y)).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-pc.X, -pc.Y))
			scene.AddPath(&sp)
		default:
			cp := se
			prefixSceneElementMatrix(&cp, warpMat)
			scene.Elements = append(scene.Elements, cp)
		}
	}
	if elemLinkURI != "" {
		lb := dstBox
		if !effFullMat.IsZero() && !effFullMat.IsIdentity() {
			lb = lb.Transform(effFullMat)
		}
		scene.Links = append(scene.Links, SceneLink{Bounds: lb, URI: elemLinkURI, TargetPage: -1})
	}
}

// pptxRenderWarpedTextBox 将启用a:prstTxWarp的文本框渲染为高保真变形矢量轮廓路径（Follow Path按逐字弧长与切线定位，保留多栏、图片项目符号、OMML公式、3D挤出与彩色Emoji）
// 入参: scene 目标页面场景, fonts 字体目录, lines 折行后的视觉行列表, totalH 视觉行总高度(pt), innerX 内容区左边界(pt), innerY 内容区顶边界(pt), innerW 内容区宽度(pt), innerH 内容区高度(pt), opts 文本框排版选项, effShapeMat 生效形状局部变换矩阵, effFullMat 生效完整全局变换矩阵, elemLinkURI 元素级回退超链接URI, tableID 所属表格标识, tableRow 所属表格行号, tableCol 所属表格列号
func pptxRenderWarpedTextBox(scene *PageScene, fonts *fontCatalog, lines []pptxVisualLine, totalH, innerX, innerY, innerW, innerH float64, opts pptxTextBoxOptions, effShapeMat, effFullMat gfxgo.Matrix, elemLinkURI, tableID string, tableRow, tableCol int) {
	if len(lines) == 0 {
		return
	}
	if (opts.textWarp == "textButton" || opts.textWarp == "textButtonPour") && len(lines) >= 2 {
		isPour := opts.textWarp == "textButtonPour"
		thick := 0.45
		if isPour {
			thick = dmlWarpAdj(opts.textWarpAdj, "adj2", 0.5, 0.15, 0.85)
		}
		topWarp := "textArchUp"
		botWarp := "textArchDown"
		if isPour {
			topWarp = "textArchUpPour"
			botWarp = "textArchDownPour"
		}
		topOpts := opts
		topOpts.textWarp = topWarp
		pptxRenderWarpedTextBox(scene, fonts, lines[:1], lines[0].height, innerX, innerY, innerW, innerH*0.5, topOpts, effShapeMat, effFullMat, elemLinkURI, tableID, tableRow, tableCol)
		if len(lines) >= 3 {
			midLines := lines[1 : len(lines)-1]
			midH := 0.0
			for _, ml := range midLines {
				midH += ml.spaceBefore + ml.height + ml.spaceAfter
			}
			midBandH := math.Max(innerH*(1.0-thick), midH)
			midTop := innerY + (innerH-midBandH)*0.5
			midStartY := midTop + (midBandH-midH)*0.5
			curY := midStartY
			for _, ml := range midLines {
				curY += ml.spaceBefore
				pptxRenderLineRuns(scene, fonts, ml, innerX, innerW, curY, effShapeMat, effFullMat, elemLinkURI, tableID, tableRow, tableCol)
				curY += ml.height + ml.spaceAfter
			}
		}
		botLine := lines[len(lines)-1:]
		botOpts := opts
		botOpts.textWarp = botWarp
		pptxRenderWarpedTextBox(scene, fonts, botLine, botLine[0].height, innerX, innerY+innerH*0.5, innerW, innerH*0.5, botOpts, effShapeMat, effFullMat, "", tableID, tableRow, tableCol)
		return
	}
	temp := &PageScene{Width: innerW + innerX*2, Height: innerH + innerY*2}
	numCol := pptxClampNumCol(opts.numCol)
	spcCol := math.Max(opts.spcCol, 0)
	if numCol > 1 {
		colW := math.Max((innerW-spcCol*float64(numCol-1))/float64(numCol), 8.0)
		buckets, _, _ := pptxDistributeLinesToColumns(lines, innerH, numCol)
		usedCols := 0
		for ci := 0; ci < len(buckets); ci++ {
			if len(buckets[ci]) > 0 {
				usedCols = ci + 1
			}
		}
		effNumCol := pptxEffectiveVisualColCount(numCol, usedCols, innerW, spcCol)
		for ci := 0; ci < len(buckets); ci++ {
			if len(buckets[ci]) == 0 {
				continue
			}
			colIdx := ci
			if opts.rtlCol {
				colIdx = effNumCol - 1 - ci
			}
			colX := innerX + float64(colIdx)*(colW+spcCol)
			curY := innerY
			for _, vl := range buckets[ci] {
				curY += vl.spaceBefore
				pptxRenderLineRuns(temp, fonts, vl, colX, colW, curY, gfxgo.Identity(), gfxgo.Identity(), elemLinkURI, tableID, tableRow, tableCol)
				curY += vl.height + vl.spaceAfter
			}
		}
	} else {
		curY := innerY
		for _, vl := range lines {
			curY += vl.spaceBefore
			pptxRenderLineRuns(temp, fonts, vl, innerX, innerW, curY, gfxgo.Identity(), gfxgo.Identity(), elemLinkURI, tableID, tableRow, tableCol)
			curY += vl.height + vl.spaceAfter
		}
	}
	type warpedItem struct {
		st   *SceneText
		tr   textBuildResult
		meta SceneElement
	}
	items := make([]warpedItem, 0, len(temp.Elements))
	var extraElems []SceneElement
	var srcBox gfxgo.Rect
	hasVectorOrColor := false
	for _, se := range temp.Elements {
		if se.Kind != SceneElementText || se.Text == nil {
			extraElems = append(extraElems, se)
			if se.Kind == SceneElementImage && se.Image != nil && !se.Image.Bounds.Empty() {
				b := se.Image.Bounds
				if !se.Image.Matrix.IsZero() && !se.Image.Matrix.IsIdentity() {
					b = b.Transform(se.Image.Matrix)
				}
				if srcBox.Empty() {
					srcBox = b
				} else {
					srcBox = srcBox.Union(b)
				}
			} else if se.Kind == SceneElementPath && se.Path != nil && !se.Path.Path.Empty() {
				b := se.Path.Path.Bounds()
				if !se.Path.Matrix.IsZero() && !se.Path.Matrix.IsIdentity() {
					b = b.Transform(se.Path.Matrix)
				}
				if srcBox.Empty() {
					srcBox = b
				} else {
					srcBox = srcBox.Union(b)
				}
			}
			continue
		}
		tr := buildTextRenderData(se.Text, fonts)
		items = append(items, warpedItem{st: se.Text, tr: tr, meta: se})
		b := gfxgo.RectXYWH(se.Text.X, se.Text.Y, math.Max(se.Text.Width, 1), math.Max(se.Text.Height, 1))
		if !tr.glyphPath.Empty() {
			hasVectorOrColor = true
			b = b.Union(tr.glyphPath.Bounds())
		}
		if !tr.fillDecor.Empty() {
			hasVectorOrColor = true
			b = b.Union(tr.fillDecor.Bounds())
		}
		for _, sd := range tr.strokeDecors {
			if !sd.path.Empty() {
				hasVectorOrColor = true
				b = b.Union(sd.path.Bounds())
			}
		}
		for _, cl := range tr.colorLayers {
			if !cl.path.Empty() {
				hasVectorOrColor = true
				b = b.Union(cl.path.Bounds())
			}
		}
		for _, bg := range tr.bitmapGlyphs {
			if !bg.bounds.Empty() {
				hasVectorOrColor = true
				b = b.Union(bg.bounds)
			}
		}
		if srcBox.Empty() {
			srcBox = b
		} else {
			srcBox = srcBox.Union(b)
		}
	}
	if len(items) == 0 && len(extraElems) == 0 || srcBox.Empty() {
		return
	}
	dstBox := gfxgo.RectXYWH(innerX, innerY, innerW, innerH)
	if pptxIsFollowPathWarp(opts.textWarp) {
		pptxRenderFollowPathWordArt(scene, fonts, temp, srcBox, dstBox, opts, effShapeMat, effFullMat, elemLinkURI, tableID, tableRow, tableCol)
		return
	}
	isPour := strings.HasSuffix(opts.textWarp, "Pour")
	if !isPour && srcBox.Width() > 1e-3 && srcBox.Height() > 1e-3 {
		dstW := innerW
		dstH := innerH
		maxW := srcBox.Width() * 1.45
		maxH := srcBox.Height() * 1.55
		if dstW > maxW {
			dstW = maxW
		}
		if dstH > maxH {
			dstH = maxH
		}
		dx := 0.0
		switch lines[0].align {
		case "center":
			dx = (innerW - dstW) * 0.5
		case "right":
			dx = innerW - dstW
		}
		dy := 0.0
		switch opts.vAlign {
		case "middle":
			dy = (innerH - dstH) * 0.5
		case "bottom":
			dy = innerH - dstH
		}
		dstBox = gfxgo.RectXYWH(innerX+dx, innerY+dy, dstW, dstH)
	}
	warpMat := effShapeMat
	sw := math.Max(srcBox.Width(), 1e-6)
	sh := math.Max(srcBox.Height(), 1e-6)
	mapWarpPt := func(uu, vv float64) gfxgo.Point {
		nx, ny := dmlWarpPoint(opts.textWarp, uu, vv, opts.textWarpAdj)
		return gfxgo.Pt(dstBox.Min.X+nx*dstBox.Width(), dstBox.Min.Y+ny*dstBox.Height())
	}
	for _, ee := range extraElems {
		switch ee.Kind {
		case SceneElementImage:
			if ee.Image == nil {
				continue
			}
			b := ee.Image.Bounds
			if !ee.Image.Matrix.IsZero() && !ee.Image.Matrix.IsIdentity() {
				b = b.Transform(ee.Image.Matrix)
			}
			bc := b.Center()
			u := clamp01((bc.X - srcBox.Min.X) / sw)
			v := clamp01((bc.Y - srcBox.Min.Y) / sh)
			du := 0.008
			uL, uR := math.Max(u-du, 0), math.Min(u+du, 1)
			if uR-uL < 1e-5 {
				uL, uR = 0, 0.01
			}
			pMid := mapWarpPt(u, v)
			pL := mapWarpPt(uL, v)
			pR := mapWarpPt(uR, v)
			ang := math.Atan2(pR.Y-pL.Y, pR.X-pL.X)
			bw := math.Max(b.Width()*dstBox.Width()/sw, 1.0)
			bh := math.Max(b.Height()*dstBox.Height()/sh, 1.0)
			cp := *ee.Image
			cp.Bounds = gfxgo.RectXYWH(0, 0, bw, bh)
			cp.Matrix = warpMat.Mul(gfxgo.Translate(pMid.X, pMid.Y)).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-bw*0.5, -bh*0.5))
			scene.AddImage(&cp)
		case SceneElementPath:
			if ee.Path == nil || ee.Path.Path.Empty() {
				continue
			}
			srcP := ee.Path.Path
			if !ee.Path.Matrix.IsZero() && !ee.Path.Matrix.IsIdentity() {
				srcP = srcP.Transform(ee.Path.Matrix)
			}
			wp := dmlWarpPathWithBoxes(srcP, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
			if !wp.Empty() {
				cp := *ee.Path
				cp.Path = wp
				cp.Matrix = warpMat
				scene.AddPath(&cp)
			}
		default:
			cp := ee
			prefixSceneElementMatrix(&cp, warpMat)
			scene.Elements = append(scene.Elements, cp)
		}
	}
	if hasVectorOrColor {
		if opts.textWarp == "textRingInside" || opts.textWarp == "textRingOutside" {
			type ringItem struct {
				z    float64
				elem SceneElement
			}
			var ringItems []ringItem
			has3D := dmlHas3DSceneOrShape(opts.bodyScene3D, opts.bodyShape3D)
			for _, it := range items {
				st := it.st
				fill := SolidScenePaint(st.Color)
				if st.Fill != nil && st.Fill.Kind != ScenePaintNone {
					fill = *pptxRemapTextPaint(st.Fill, dstBox)
				}
				shaped := st
				if len(shaped.Glyphs) == 0 && st.Text != "" {
					shaped = buildSceneTextWithOpenType(fonts, st.X, st.Y, st.FontSize, st.FontFamily, st.Weight, st.Bold, st.Italic, st.Color, st.Text, st.OpenType)
				}
				var runLinkBox gfxgo.Rect
				addRunBox := func(b gfxgo.Rect) {
					if b.Empty() {
						return
					}
					if runLinkBox.Empty() {
						runLinkBox = b
					} else {
						runLinkBox = runLinkBox.Union(b)
					}
				}
				if len(shaped.Glyphs) == 0 {
					if st.Text != "" {
						gx := st.X
						for _, ch := range st.Text {
							cs := string(ch)
							cw := estimateRuneAdvance(ch, st.FontSize)
							if fonts != nil {
								cw = fonts.measureText(st.FontFamily, st.Bold, st.Italic, st.FontSize, cs)
							}
							u := clamp01((gx + cw*0.5 - srcBox.Min.X) / sw)
							v := clamp01((st.Baseline - srcBox.Min.Y) / sh)
							z := dmlWarpRingDepth(opts.textWarp, u)
							du := 0.008
							uL, uR := math.Max(u-du, 0), math.Min(u+du, 1)
							if uR-uL < 1e-5 {
								uL, uR = 0, 0.01
							}
							pMid := mapWarpPt(u, v)
							pL := mapWarpPt(uL, v)
							pR := mapWarpPt(uR, v)
							ang := math.Atan2(pR.Y-pL.Y, pR.X-pL.X)
							ct := buildSceneTextWithOpenType(fonts, 0, 0, st.FontSize, st.FontFamily, st.Weight, st.Bold, st.Italic, st.Color, cs, st.OpenType)
							ct.Lang = st.Lang
							ct.Kumimoji = st.Kumimoji
							ct.Underline = st.Underline
							ct.UnderlineStyle = st.UnderlineStyle
							ct.UnderlineColor = cloneColorPtr(st.UnderlineColor)
							ct.Strikeout = st.Strikeout
							ct.DoubleStrike = st.DoubleStrike
							ct.Fill = cloneScenePaintPtr(st.Fill)
							ct.Stroke = cloneSceneStrokePtr(st.Stroke)
							ct.Effects = cloneSceneEffectsPtr(st.Effects)
							localMat := gfxgo.Translate(pMid.X, pMid.Y).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-cw*0.5, -ct.Baseline+ct.Y))
							ct.Matrix = warpMat.Mul(localMat)
							ct.TableID = tableID
							ct.TableRow = tableRow
							ct.TableCol = tableCol
							ct.LinkURI = st.LinkURI
							ringItems = append(ringItems, ringItem{z: z, elem: SceneElement{Kind: SceneElementText, Text: ct}})
							addRunBox(gfxgo.RectXYWH(0, 0, math.Max(cw, 1), math.Max(ct.Height, st.FontSize)).Transform(localMat))
							gx += cw + st.CharSpacing
						}
					}
					if st.LinkURI != "" && st.LinkURI != elemLinkURI {
						lb := runLinkBox
						if lb.Empty() {
							lb = dstBox
						}
						if !effFullMat.IsZero() && !effFullMat.IsIdentity() {
							lb = lb.Transform(effFullMat)
						}
						scene.Links = append(scene.Links, SceneLink{Bounds: lb, URI: st.LinkURI, TargetPage: -1})
					}
					continue
				}
				scaleX := shaped.CharScaleX
				if scaleX <= 0 {
					scaleX = 1.0
				}
				spacingAcc := 0.0
				seenBase := false
				for gi := 0; gi < len(shaped.Glyphs); {
					gj := gi + 1
					for gj < len(shaped.Glyphs) && (isCombiningMarkRune(shaped.Glyphs[gj].Rune) || shaped.Glyphs[gj].Advance <= 0) {
						gj++
					}
					if seenBase {
						spacingAcc += st.CharSpacing
					}
					seenBase = true
					cGlyphs := make([]SceneGlyph, gj-gi)
					copy(cGlyphs, shaped.Glyphs[gi:gj])
					cAdv := 0.0
					var csBuf strings.Builder
					for k := range cGlyphs {
						if cGlyphs[k].Rune != 0 {
							csBuf.WriteRune(cGlyphs[k].Rune)
						}
						if cGlyphs[k].Advance > 0 {
							cAdv += cGlyphs[k].Advance * scaleX
						}
					}
					if cAdv <= 0 {
						cAdv = st.FontSize * 0.5 * scaleX
					}
					cx := st.X + cGlyphs[0].X*scaleX + spacingAcc
					u := clamp01((cx + cAdv*0.5 - srcBox.Min.X) / sw)
					z := dmlWarpRingDepth(opts.textWarp, u)
					cText := *st
					cText.Glyphs = make([]SceneGlyph, len(cGlyphs))
					for k := range cGlyphs {
						cText.Glyphs[k] = cGlyphs[k]
						cText.Glyphs[k].X = cGlyphs[k].X + spacingAcc/scaleX
					}
					cText.CharSpacing = 0
					cText.CharScaleX = scaleX
					cText.Text = csBuf.String()
					ctr := buildTextRenderData(&cText, fonts)
					lf := fill
					if z < 0 {
						lf = applyGeomPartFillMode(fill, "darkenLess")
					}
					hasClusterVector := !ctr.glyphPath.Empty() || len(ctr.colorLayers) > 0 || len(ctr.bitmapGlyphs) > 0
					if hasClusterVector {
						if !ctr.glyphPath.Empty() {
							wp := dmlWarpPathWithBoxes(ctr.glyphPath, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
							if !wp.Empty() {
								drawWP := wp
								if has3D {
									back3D, front3D := dmlBuild3DExtrusionElements(wp, lf, opts.bodyShape3D, opts.bodyScene3D, warpMat, opts.theme, opts.clrMap, nil)
									if dmlScene3DHasProj(opts.bodyScene3D) {
										drawWP = dmlProject3DFrontPath(wp, opts.bodyScene3D, wp.Bounds())
									}
									for _, b3 := range back3D {
										ringItems = append(ringItems, ringItem{z: z, elem: b3})
									}
									ringItems = append(ringItems, ringItem{
										z: z,
										elem: SceneElement{
											Kind: SceneElementPath,
											Path: &ScenePath{
												Path:     drawWP,
												Fill:     lf,
												FillRule: gfxgo.FillNonZero,
												Stroke:   cloneSceneStrokePtr(st.Stroke),
												Matrix:   warpMat,
												Opacity:  1,
												Effects:  cloneSceneEffectsPtr(st.Effects),
											},
										},
									})
									for _, f3 := range front3D {
										ringItems = append(ringItems, ringItem{z: z, elem: f3})
									}
								} else {
									ringItems = append(ringItems, ringItem{
										z: z,
										elem: SceneElement{
											Kind: SceneElementPath,
											Path: &ScenePath{
												Path:     drawWP,
												Fill:     lf,
												FillRule: gfxgo.FillNonZero,
												Stroke:   cloneSceneStrokePtr(st.Stroke),
												Matrix:   warpMat,
												Opacity:  1,
												Effects:  cloneSceneEffectsPtr(st.Effects),
											},
										},
									})
								}
								addRunBox(drawWP.Bounds())
							}
						}
						if !ctr.synBoldPath.Empty() {
							wb := dmlWarpPathWithBoxes(ctr.synBoldPath, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
							if !wb.Empty() {
								bw := math.Max(st.FontSize*0.032, 0.35)
								ringItems = append(ringItems, ringItem{
									z: z,
									elem: SceneElement{
										Kind: SceneElementPath,
										Path: &ScenePath{
											Path:    wb,
											Stroke:  &SceneStroke{Paint: lf, Width: bw, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
											Matrix:  warpMat,
											Opacity: 1,
										},
									},
								})
							}
						}
						if !ctr.fillDecor.Empty() {
							wd := dmlWarpPathWithBoxes(ctr.fillDecor, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
							if !wd.Empty() {
								decorFill := lf
								if st.UnderlineColor != nil && st.Underline {
									decorFill = SolidScenePaint(*st.UnderlineColor)
									if z < 0 {
										decorFill = applyGeomPartFillMode(decorFill, "darkenLess")
									}
								}
								ringItems = append(ringItems, ringItem{
									z: z,
									elem: SceneElement{
										Kind: SceneElementPath,
										Path: &ScenePath{
											Path:     wd,
											Fill:     decorFill,
											FillRule: gfxgo.FillNonZero,
											Matrix:   warpMat,
											Opacity:  1,
										},
									},
								})
							}
						}
						for _, sd := range ctr.strokeDecors {
							if sd.path.Empty() {
								continue
							}
							ws := dmlWarpPathWithBoxes(sd.path, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
							if ws.Empty() {
								continue
							}
							w := sd.width
							if w <= 0 {
								w = math.Max(st.FontSize*0.065, 0.5)
							}
							spPaint := SolidScenePaint(sd.color)
							if z < 0 {
								spPaint = applyGeomPartFillMode(spPaint, "darkenLess")
							}
							ringItems = append(ringItems, ringItem{
								z: z,
								elem: SceneElement{
									Kind: SceneElementPath,
									Path: &ScenePath{
										Path: ws,
										Stroke: &SceneStroke{
											Paint: spPaint,
											Width: w,
											Dash:  append([]float64(nil), sd.dash...),
											Cap:   gfxgo.CapRound,
											Join:  gfxgo.JoinRound,
										},
										Matrix:  warpMat,
										Opacity: 1,
									},
								},
							})
						}
						for _, cl := range ctr.colorLayers {
							if cl.path.Empty() {
								continue
							}
							wc := dmlWarpPathWithBoxes(cl.path, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
							if wc.Empty() {
								continue
							}
							clf := SolidScenePaint(cl.color)
							if cl.paint != nil && cl.paint.Kind != ScenePaintNone {
								clf = *pptxRemapTextPaint(cl.paint, dstBox)
							} else if cl.useForeground {
								clf = fill
							}
							if z < 0 {
								clf = applyGeomPartFillMode(clf, "darkenLess")
							}
							op := cl.alpha
							if op <= 0 {
								op = 1
							}
							ringItems = append(ringItems, ringItem{
								z: z,
								elem: SceneElement{
									Kind: SceneElementPath,
									Path: &ScenePath{
										Path:     wc,
										Fill:     clf,
										FillRule: gfxgo.FillNonZero,
										Matrix:   warpMat,
										Opacity:  op,
									},
								},
							})
							addRunBox(wc.Bounds())
						}
						for _, bg := range ctr.bitmapGlyphs {
							if len(bg.data) == 0 || bg.bounds.Empty() {
								continue
							}
							bc := bg.bounds.Center()
							bu := clamp01((bc.X - srcBox.Min.X) / sw)
							bv := clamp01((bc.Y - srcBox.Min.Y) / sh)
							du := 0.008
							uL, uR := math.Max(bu-du, 0), math.Min(bu+du, 1)
							if uR-uL < 1e-5 {
								uL, uR = 0, 0.01
							}
							pMid := mapWarpPt(bu, bv)
							pL := mapWarpPt(uL, bv)
							pR := mapWarpPt(uR, bv)
							ang := math.Atan2(pR.Y-pL.Y, pR.X-pL.X)
							bw := math.Max(bg.bounds.Width()*dstBox.Width()/sw, 1.0)
							bh := math.Max(bg.bounds.Height()*dstBox.Height()/sh, 1.0)
							localMat := gfxgo.Translate(pMid.X, pMid.Y).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-bw*0.5, -bh*0.5))
							bRect := gfxgo.RectXYWH(0, 0, bw, bh)
							ringItems = append(ringItems, ringItem{
								z: z,
								elem: SceneElement{
									Kind: SceneElementImage,
									Image: &SceneImage{
										Data:    bg.data,
										Format:  bg.format,
										Bounds:  bRect,
										Matrix:  warpMat.Mul(localMat),
										Opacity: 1,
									},
								},
							})
							addRunBox(bRect.Transform(localMat))
						}
					} else {
						v := clamp01((st.Baseline - srcBox.Min.Y) / sh)
						du := 0.008
						uL, uR := math.Max(u-du, 0), math.Min(u+du, 1)
						if uR-uL < 1e-5 {
							uL, uR = 0, 0.01
						}
						pMid := mapWarpPt(u, v)
						pL := mapWarpPt(uL, v)
						pR := mapWarpPt(uR, v)
						ang := math.Atan2(pR.Y-pL.Y, pR.X-pL.X)
						baseX := cGlyphs[0].X
						locGlyphs := make([]SceneGlyph, len(cGlyphs))
						for k := range cGlyphs {
							locGlyphs[k] = cGlyphs[k]
							locGlyphs[k].X -= baseX
						}
						ct := &SceneText{
							X:              0,
							Y:              0,
							Width:          cAdv,
							Height:         st.Height,
							FontSize:       st.FontSize,
							Baseline:       st.Baseline - st.Y,
							FontFamily:     st.FontFamily,
							Weight:         st.Weight,
							Bold:           st.Bold,
							Italic:         st.Italic,
							Color:          st.Color,
							Text:           csBuf.String(),
							Lang:           st.Lang,
							Glyphs:         locGlyphs,
							CharScaleX:     scaleX,
							Kumimoji:       st.Kumimoji,
							Underline:      st.Underline,
							UnderlineStyle: st.UnderlineStyle,
							UnderlineColor: cloneColorPtr(st.UnderlineColor),
							Strikeout:      st.Strikeout,
							DoubleStrike:   st.DoubleStrike,
							Fill:           cloneScenePaintPtr(st.Fill),
							Stroke:         cloneSceneStrokePtr(st.Stroke),
							Effects:        cloneSceneEffectsPtr(st.Effects),
							OpenType:       cloneOpenTypeFeaturesPtr(st.OpenType),
							TableID:        tableID,
							TableRow:       tableRow,
							TableCol:       tableCol,
							LinkURI:        st.LinkURI,
						}
						localMat := gfxgo.Translate(pMid.X, pMid.Y).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-cAdv*0.5, -ct.Baseline))
						ct.Matrix = warpMat.Mul(localMat)
						ringItems = append(ringItems, ringItem{z: z, elem: SceneElement{Kind: SceneElementText, Text: ct}})
						addRunBox(gfxgo.RectXYWH(0, 0, math.Max(cAdv, 1), math.Max(ct.Height, st.FontSize)).Transform(localMat))
					}
					gi = gj
				}
				if strings.TrimSpace(st.Text) != "" {
					selBox := runLinkBox
					if selBox.Empty() {
						selBox = dstBox
					}
					selElems := dmlBuildSelectableWarpTextElems(st, selBox, warpMat, it.meta, len(it.tr.colorLayers) > 0 || len(it.tr.bitmapGlyphs) > 0)
					for _, se := range selElems {
						ringItems = append(ringItems, ringItem{z: 1.0, elem: se})
					}
				}
				if st.LinkURI != "" && st.LinkURI != elemLinkURI {
					lb := runLinkBox
					if lb.Empty() {
						lb = dstBox
					}
					if !effFullMat.IsZero() && !effFullMat.IsIdentity() {
						lb = lb.Transform(effFullMat)
					}
					scene.Links = append(scene.Links, SceneLink{Bounds: lb, URI: st.LinkURI, TargetPage: -1})
				}
			}
			sort.SliceStable(ringItems, func(a, b int) bool {
				return ringItems[a].z < ringItems[b].z
			})
			for _, ri := range ringItems {
				scene.Elements = append(scene.Elements, ri.elem)
			}
			if elemLinkURI != "" {
				lb := dstBox
				if !effFullMat.IsZero() && !effFullMat.IsIdentity() {
					lb = lb.Transform(effFullMat)
				}
				scene.Links = append(scene.Links, SceneLink{Bounds: lb, URI: elemLinkURI, TargetPage: -1})
			}
			return
		}
		for _, it := range items {
			st := it.st
			fill := SolidScenePaint(st.Color)
			if st.Fill != nil && st.Fill.Kind != ScenePaintNone {
				fill = *pptxRemapTextPaint(st.Fill, dstBox)
			}
			var runWarpBox gfxgo.Rect
			addRunWarpBox := func(b gfxgo.Rect) {
				if b.Empty() {
					return
				}
				if runWarpBox.Empty() {
					runWarpBox = b
				} else {
					runWarpBox = runWarpBox.Union(b)
				}
			}
			if !it.tr.glyphPath.Empty() {
				wp := dmlWarpPathWithBoxes(it.tr.glyphPath, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
				if !wp.Empty() {
					var back3D, front3D []SceneElement
					drawWP := wp
					if dmlHas3DSceneOrShape(opts.bodyScene3D, opts.bodyShape3D) {
						back3D, front3D = dmlBuild3DExtrusionElements(wp, fill, opts.bodyShape3D, opts.bodyScene3D, warpMat, opts.theme, opts.clrMap, nil)
						if dmlScene3DHasProj(opts.bodyScene3D) {
							drawWP = dmlProject3DFrontPath(wp, opts.bodyScene3D, wp.Bounds())
						}
					}
					scene.Elements = append(scene.Elements, back3D...)
					scene.AddPath(&ScenePath{
						Path:     drawWP,
						Fill:     fill,
						FillRule: gfxgo.FillNonZero,
						Stroke:   cloneSceneStrokePtr(st.Stroke),
						Matrix:   warpMat,
						Opacity:  1,
						Effects:  cloneSceneEffectsPtr(st.Effects),
					})
					scene.Elements = append(scene.Elements, front3D...)
					addRunWarpBox(drawWP.Bounds())
				}
			}
			if !it.tr.synBoldPath.Empty() {
				wb := dmlWarpPathWithBoxes(it.tr.synBoldPath, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
				if !wb.Empty() {
					bw := math.Max(st.FontSize*0.032, 0.35)
					scene.AddPath(&ScenePath{
						Path:    wb,
						Stroke:  &SceneStroke{Paint: fill, Width: bw, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
						Matrix:  warpMat,
						Opacity: 1,
					})
				}
			}
			if !it.tr.fillDecor.Empty() {
				wd := dmlWarpPathWithBoxes(it.tr.fillDecor, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
				if !wd.Empty() {
					decorFill := fill
					if st.UnderlineColor != nil && st.Underline {
						decorFill = SolidScenePaint(*st.UnderlineColor)
					}
					scene.AddPath(&ScenePath{
						Path:     wd,
						Fill:     decorFill,
						FillRule: gfxgo.FillNonZero,
						Matrix:   warpMat,
						Opacity:  1,
					})
				}
			}
			for _, sd := range it.tr.strokeDecors {
				if sd.path.Empty() {
					continue
				}
				ws := dmlWarpPathWithBoxes(sd.path, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
				if ws.Empty() {
					continue
				}
				w := sd.width
				if w <= 0 {
					w = math.Max(st.FontSize*0.065, 0.5)
				}
				scene.AddPath(&ScenePath{
					Path: ws,
					Stroke: &SceneStroke{
						Paint: SolidScenePaint(sd.color),
						Width: w,
						Dash:  append([]float64(nil), sd.dash...),
						Cap:   gfxgo.CapRound,
						Join:  gfxgo.JoinRound,
					},
					Matrix:  warpMat,
					Opacity: 1,
				})
			}
			for _, cl := range it.tr.colorLayers {
				if cl.path.Empty() {
					continue
				}
				wc := dmlWarpPathWithBoxes(cl.path, srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
				if wc.Empty() {
					continue
				}
				lf := SolidScenePaint(cl.color)
				if cl.paint != nil && cl.paint.Kind != ScenePaintNone {
					lf = *pptxRemapTextPaint(cl.paint, dstBox)
				} else if cl.useForeground {
					lf = fill
				}
				op := cl.alpha
				if op <= 0 {
					op = 1
				}
				scene.AddPath(&ScenePath{
					Path:     wc,
					Fill:     lf,
					FillRule: gfxgo.FillNonZero,
					Matrix:   warpMat,
					Opacity:  op,
				})
			}
			for _, bg := range it.tr.bitmapGlyphs {
				if len(bg.data) == 0 || bg.bounds.Empty() {
					continue
				}
				bc := bg.bounds.Center()
				u := clamp01((bc.X - srcBox.Min.X) / sw)
				v := clamp01((bc.Y - srcBox.Min.Y) / sh)
				du := 0.008
				uL := math.Max(u-du, 0)
				uR := math.Min(u+du, 1)
				if uR-uL < 1e-5 {
					uL, uR = 0, 0.01
				}
				pMid := mapWarpPt(u, v)
				pL := mapWarpPt(uL, v)
				pR := mapWarpPt(uR, v)
				ang := math.Atan2(pR.Y-pL.Y, pR.X-pL.X)
				bw := math.Max(bg.bounds.Width()*dstBox.Width()/sw, 1.0)
				bh := math.Max(bg.bounds.Height()*dstBox.Height()/sh, 1.0)
				bMat := warpMat.Mul(gfxgo.Translate(pMid.X, pMid.Y)).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-bw*0.5, -bh*0.5))
				scene.AddImage(&SceneImage{
					Data:    bg.data,
					Format:  bg.format,
					Bounds:  gfxgo.RectXYWH(0, 0, bw, bh),
					Matrix:  bMat,
					Opacity: 1,
				})
				addRunWarpBox(gfxgo.RectXYWH(pMid.X-bw*0.5, pMid.Y-bh*0.5, bw, bh))
			}
			if strings.TrimSpace(st.Text) != "" {
				selBox := runWarpBox
				if selBox.Empty() {
					selBox = dmlWarpRectBounds(gfxgo.RectXYWH(st.X, st.Y, math.Max(st.Width, 1), math.Max(st.Height, 1)), srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
				}
				selElems := dmlBuildSelectableWarpTextElems(st, selBox, warpMat, it.meta, len(it.tr.colorLayers) > 0 || len(it.tr.bitmapGlyphs) > 0)
				scene.Elements = append(scene.Elements, selElems...)
			}
			if st.LinkURI != "" && st.LinkURI != elemLinkURI {
				lb := runWarpBox
				if lb.Empty() {
					lb = dmlWarpRectBounds(gfxgo.RectXYWH(st.X, st.Y, math.Max(st.Width, 1), math.Max(st.Height, 1)), srcBox, dstBox, opts.textWarp, opts.textWarpAdj)
				}
				if !effFullMat.IsZero() && !effFullMat.IsIdentity() {
					lb = lb.Transform(effFullMat)
				}
				scene.Links = append(scene.Links, SceneLink{Bounds: lb, URI: st.LinkURI, TargetPage: -1})
			}
		}
	} else {
		for _, it := range items {
			st := it.st
			gx := st.X
			for _, ch := range st.Text {
				cs := string(ch)
				cw := estimateRuneAdvance(ch, st.FontSize)
				if fonts != nil {
					cw = fonts.measureText(st.FontFamily, st.Bold, st.Italic, st.FontSize, cs)
				}
				u := clamp01((gx + cw*0.5 - srcBox.Min.X) / sw)
				v := clamp01((st.Baseline - srcBox.Min.Y) / sh)
				du := 0.008
				uL := math.Max(u-du, 0)
				uR := math.Min(u+du, 1)
				if uR-uL < 1e-5 {
					uL, uR = 0, 0.01
				}
				pMid := mapWarpPt(u, v)
				pL := mapWarpPt(uL, v)
				pR := mapWarpPt(uR, v)
				ang := math.Atan2(pR.Y-pL.Y, pR.X-pL.X)
				ct := buildSceneTextWithOpenType(fonts, 0, 0, st.FontSize, st.FontFamily, 0, st.Bold, st.Italic, st.Color, cs, st.OpenType)
				ct.Lang = st.Lang
				ct.Kumimoji = st.Kumimoji
				ct.Underline = st.Underline
				ct.UnderlineStyle = st.UnderlineStyle
				ct.UnderlineColor = cloneColorPtr(st.UnderlineColor)
				ct.Strikeout = st.Strikeout
				ct.DoubleStrike = st.DoubleStrike
				ct.Fill = cloneScenePaintPtr(st.Fill)
				ct.Stroke = cloneSceneStrokePtr(st.Stroke)
				ct.Effects = cloneSceneEffectsPtr(st.Effects)
				ct.Matrix = warpMat.Mul(gfxgo.Translate(pMid.X, pMid.Y)).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-cw*0.5, -ct.Baseline+ct.Y))
				ct.TableID = tableID
				ct.TableRow = tableRow
				ct.TableCol = tableCol
				ct.LinkURI = st.LinkURI
				scene.AddText(ct)
				gx += cw + st.CharSpacing
			}
		}
	}
	if elemLinkURI != "" {
		lb := dstBox
		if !effFullMat.IsZero() && !effFullMat.IsIdentity() {
			lb = lb.Transform(effFullMat)
		}
		scene.Links = append(scene.Links, SceneLink{Bounds: lb, URI: elemLinkURI, TargetPage: -1})
	}
}

// pptxDistributeLinesToColumns 将视觉行按栏高顺序分配至多栏（忽略栏尾spaceAfter并区分首行spcFirstLastPara）
// 入参: lines 待分配视觉行列表, colH 单栏最大高度(pt), numCol 栏数
// 返回: [][]pptxVisualLine 各栏视觉行切片, []float64 各栏实际可见高度(pt), bool 是否发生末栏溢出
func pptxDistributeLinesToColumns(lines []pptxVisualLine, colH float64, numCol int) ([][]pptxVisualLine, []float64, bool) {
	return pptxDistributeLinesToColumnsWithOpts(lines, colH, numCol, false)
}

// pptxDistributeLinesToColumnsWithOpts 将视觉行按栏高与首末段间距开关分配至多栏（栏尾spaceAfter不触发误换栏）
// 入参: lines 待分配视觉行列表, colH 单栏最大高度(pt), numCol 栏数, spcFirstLast 首末段是否生效段前段后距
// 返回: [][]pptxVisualLine 各栏视觉行切片, []float64 各栏实际可见高度(pt), bool 是否发生末栏溢出
func pptxDistributeLinesToColumnsWithOpts(lines []pptxVisualLine, colH float64, numCol int, spcFirstLast bool) ([][]pptxVisualLine, []float64, bool) {
	numCol = pptxClampNumCol(numCol)
	allocCols := min(numCol, max(len(lines), 1))
	buckets := make([][]pptxVisualLine, allocCols)
	heights := make([]float64, allocCols)
	colIdx := 0
	overflow := false
	pendingAfter := 0.0
	for li, vl := range lines {
		addBefore := 0.0
		if len(buckets[colIdx]) > 0 {
			addBefore = pendingAfter + vl.spaceBefore
		} else if li == 0 && colIdx == 0 && spcFirstLast {
			addBefore = vl.spaceBefore
		}
		if len(buckets[colIdx]) > 0 && heights[colIdx]+addBefore+vl.height > colH+0.5 {
			if colIdx+1 < allocCols {
				colIdx++
				addBefore = 0
				pendingAfter = 0
			} else {
				overflow = true
			}
		}
		if heights[colIdx]+addBefore+vl.height > colH+0.5 && colIdx == numCol-1 {
			overflow = true
		}
		buckets[colIdx] = append(buckets[colIdx], vl)
		heights[colIdx] += addBefore + vl.height
		pendingAfter = vl.spaceAfter
	}
	if spcFirstLast && len(buckets[colIdx]) > 0 && pendingAfter > 0 {
		heights[colIdx] += pendingAfter
		if heights[colIdx] > colH+0.5 && colIdx == numCol-1 {
			overflow = true
		}
	}
	return buckets, heights, overflow
}

// pptxFitsColumns 精确判断视觉行集合能否无溢出容纳在指定栏数与栏高的多栏容器中
// 入参: lines 视觉行列表, colH 单栏最大高度(pt), numCol 栏数
// 返回: bool 是否无溢出完全容纳
func pptxFitsColumns(lines []pptxVisualLine, colH float64, numCol int) bool {
	return pptxFitsColumnsWithOpts(lines, colH, numCol, false)
}

// pptxFitsColumnsWithOpts 结合首末段间距开关精确判断视觉行集合能否无溢出容纳在指定多栏容器中
// 入参: lines 视觉行列表, colH 单栏最大高度(pt), numCol 栏数, spcFirstLast 首末段是否生效段前段后距
// 返回: bool 是否无溢出完全容纳
func pptxFitsColumnsWithOpts(lines []pptxVisualLine, colH float64, numCol int, spcFirstLast bool) bool {
	if len(lines) == 0 {
		return true
	}
	_, heights, overflow := pptxDistributeLinesToColumnsWithOpts(lines, colH, numCol, spcFirstLast)
	if overflow {
		return false
	}
	for _, h := range heights {
		if h > colH+0.5 {
			return false
		}
	}
	return true
}

// pptxBalancedColumnsHeight 计算多栏文本全部容纳所需的最小栏高
// 入参: lines 视觉行列表, numCol 栏数
// 返回: float64 平衡后的最小栏高(pt)
func pptxBalancedColumnsHeight(lines []pptxVisualLine, numCol int) float64 {
	if len(lines) == 0 {
		return 0
	}
	totalH := 0.0
	maxLineH := 0.0
	for _, vl := range lines {
		h := vl.spaceBefore + vl.height + vl.spaceAfter
		totalH += h
		if vl.height+vl.spaceAfter > maxLineH {
			maxLineH = vl.height + vl.spaceAfter
		}
	}
	if numCol <= 1 {
		return totalH
	}
	lo := math.Max(maxLineH, totalH/float64(numCol))
	hi := totalH
	best := hi
	for iter := 0; iter < 12; iter++ {
		mid := 0.5 * (lo + hi)
		if pptxFitsColumns(lines, mid, numCol) {
			best = mid
			hi = mid
		} else {
			lo = mid
		}
	}
	return best
}

// pptxClipLinesEllipsis 按vertOverflow="ellipsis"规则截断超出栏高的视觉行并在末行尾追加省略号
// 入参: lines 视觉行列表, maxH 最大可用高度(pt), colW 单栏宽度(pt), fonts 字体目录
// 返回: []pptxVisualLine 截断并追加省略号后的视觉行列表
func pptxClipLinesEllipsis(lines []pptxVisualLine, maxH, colW float64, fonts *fontCatalog) []pptxVisualLine {
	if len(lines) == 0 || maxH <= 0 {
		return lines
	}
	curH := 0.0
	keep := 0
	for i, vl := range lines {
		add := vl.height + vl.spaceAfter
		if i > 0 {
			add += vl.spaceBefore
		}
		if i > 0 && curH+add > maxH+0.5 {
			break
		}
		curH += add
		keep = i + 1
	}
	if keep >= len(lines) || keep == 0 {
		return lines
	}
	out := make([]pptxVisualLine, keep)
	copy(out, lines[:keep])
	last := &out[keep-1]
	if len(last.runs) == 0 {
		return out
	}
	tailRun := last.runs[len(last.runs)-1].run
	ellW := pptxMeasureTextSegment(tailRun, "...", fonts)
	avail := math.Max(colW-last.indent-last.indentRight, ellW)
	for len(last.runs) > 0 && last.width+ellW > avail+0.5 {
		lr := &last.runs[len(last.runs)-1]
		if lr.isTab || lr.isMath || lr.text == "" {
			last.width -= lr.width + lr.leadingShift
			last.runs = last.runs[:len(last.runs)-1]
			continue
		}
		clusters := splitGraphemeClusters(lr.text)
		if len(clusters) <= 1 {
			last.width -= lr.width + lr.leadingShift
			last.runs = last.runs[:len(last.runs)-1]
			continue
		}
		trimmed := strings.Join(clusters[:len(clusters)-1], "")
		nw := pptxMeasureTextSegment(lr.run, trimmed, fonts)
		last.width -= lr.width - nw
		lr.text = trimmed
		lr.width = nw
	}
	last.runs = append(last.runs, pptxVisualRun{
		text:    "...",
		run:     tailRun,
		width:   ellW,
		ascent:  last.ascent,
		descent: last.descent,
	})
	last.width += ellW
	return out
}

// pptxRenderTextBox 将文本框或单元格段落精确排版渲染至PageScene（含upright、艺术字变形、分栏、竖排、旋转、自动缩放、裁剪省略与超链接）
// 入参: scene 目标页面场景, fonts 字体目录, boxW 文本框宽度(pt), boxH 文本框高度(pt), opts 文本框排版选项, paras 富文本段落列表, shapeMat 形状局部变换矩阵, fullMat 完整全局变换矩阵, elemLinkURI 元素级回退超链接URI, tableID 所属表格标识, tableRow 所属表格行号, tableCol 所属表格列号
func pptxRenderTextBox(scene *PageScene, fonts *fontCatalog, boxW, boxH float64, opts pptxTextBoxOptions, paras []SlideParagraph, shapeMat, fullMat gfxgo.Matrix, elemLinkURI, tableID string, tableRow, tableCol int) {
	pptxRenderTextBoxWithPreLayout(scene, fonts, boxW, boxH, opts, paras, shapeMat, fullMat, elemLinkURI, tableID, tableRow, tableCol, pptxCellPreLayout{})
}

// pptxRenderTextBoxWithPreLayout 支持复用表格测高阶段预折行结果的文本框精确排版渲染入口
// 入参: scene 目标页面场景, fonts 字体目录, boxW 文本框宽度(pt), boxH 文本框高度(pt), opts 文本框排版选项, paras 富文本段落列表, shapeMat 形状局部变换矩阵, fullMat 完整全局变换矩阵, elemLinkURI 元素级回退超链接URI, tableID 所属表格标识, tableRow 所属表格行号, tableCol 所属表格列号, pre 可选预折行结果缓存
func pptxRenderTextBoxWithPreLayout(scene *PageScene, fonts *fontCatalog, boxW, boxH float64, opts pptxTextBoxOptions, paras []SlideParagraph, shapeMat, fullMat gfxgo.Matrix, elemLinkURI, tableID string, tableRow, tableCol int, pre pptxCellPreLayout) {
	if len(paras) == 0 || boxW <= 0 || boxH <= 0 {
		return
	}
	effShapeMat := shapeMat
	effFullMat := fullMat
	effRot := opts.rot
	if opts.upright {
		effRot -= opts.cumRot
	}
	if math.Abs(effRot) > 1e-6 {
		cx, cy := boxW*0.5, boxH*0.5
		rm := gfxgo.Translate(cx, cy).Mul(gfxgo.Rotate(effRot * math.Pi / 180.0)).Mul(gfxgo.Translate(-cx, -cy))
		effShapeMat = effShapeMat.Mul(rm)
		effFullMat = effFullMat.Mul(rm)
	}
	if opts.vert == "vert" || opts.vert == "vert270" {
		cx, cy := boxW*0.5, boxH*0.5
		ang := math.Pi * 0.5
		if opts.vert == "vert270" {
			ang = -math.Pi * 0.5
		}
		rm := gfxgo.Translate(cx, cy).Mul(gfxgo.Rotate(ang)).Mul(gfxgo.Translate(-boxH*0.5, -boxW*0.5))
		effShapeMat = effShapeMat.Mul(rm)
		effFullMat = effFullMat.Mul(rm)
		boxW, boxH = boxH, boxW
		if opts.vert == "vert" {
			opts.padding = [4]float64{opts.padding[1], opts.padding[2], opts.padding[3], opts.padding[0]}
		} else {
			opts.padding = [4]float64{opts.padding[3], opts.padding[0], opts.padding[1], opts.padding[2]}
		}
	}
	innerX := opts.padding[3]
	innerY := opts.padding[0]
	innerW := boxW - opts.padding[1] - opts.padding[3]
	innerH := boxH - opts.padding[0] - opts.padding[2]
	if innerW < 1 {
		innerW = boxW
		innerX = 0
	}
	if innerH < 1 {
		innerH = boxH
		innerY = 0
	}
	if opts.vert == "eaVert" || opts.vert == "mongolianVert" || opts.vert == "wordArtVert" || opts.vert == "wordArtVertRtl" {
		pptxRenderTextBoxVerticalEA(scene, fonts, innerX, innerY, innerW, innerH, opts, paras, effShapeMat, effFullMat, elemLinkURI, tableID, tableRow, tableCol)
		return
	}
	numCol := pptxClampNumCol(opts.numCol)
	spcCol := math.Max(opts.spcCol, 0)
	colW := innerW
	if numCol > 1 {
		colW = math.Max((innerW-spcCol*float64(numCol-1))/float64(numCol), 8.0)
	}
	var lines []pptxVisualLine
	var totalH float64
	fits := func(ls []pptxVisualLine, th float64) bool {
		if !opts.wrap && colW > 4.0 {
			for _, vl := range ls {
				if vl.indent+vl.width+vl.indentRight > colW+0.5 {
					return false
				}
			}
		}
		if numCol > 1 {
			return pptxFitsColumnsWithOpts(ls, innerH, numCol, opts.spcFirstLastPara)
		}
		return th <= innerH+0.5
	}
	usedCachedAutofit := false
	if opts.autoFit == "norm" && opts.preferCachedScale && ((opts.fontScale > 0 && opts.fontScale < 0.9999) || opts.lnSpcRed > 0) {
		effScale := opts.fontScale
		if effScale <= 0 || effScale > 1.0 {
			effScale = 1.0
		}
		baseParas := pptxBuildBaseParas(paras, fonts)
		cl, ch := pptxLayoutParagraphsCore(paras, baseParas, effScale, opts.lnSpcRed, colW, opts.wrap, opts.spcFirstLastPara, opts.compatLnSpc, opts.nonStrictKinsoku, fonts)
		lines, totalH = cl, ch
		usedCachedAutofit = true
		if !fits(lines, totalH) && (innerH > 4.0 || (!opts.wrap && colW > 4.0)) {
			hi := effScale
			lo := 0.02
			if lo > hi {
				lo = hi * 0.5
			}
			red := opts.lnSpcRed
			if !opts.hasExplicitLnSpcRed && red < 0.20 {
				red = 0.20
			}
			bestLines, bestH := pptxLayoutParagraphsCore(paras, baseParas, lo, red, colW, opts.wrap, opts.spcFirstLastPara, opts.compatLnSpc, opts.nonStrictKinsoku, fonts)
			for iter := 0; iter < 20; iter++ {
				if hi-lo < 1e-4 {
					break
				}
				mid := 0.5 * (lo + hi)
				tl, th := pptxLayoutParagraphsCore(paras, baseParas, mid, red, colW, opts.wrap, opts.spcFirstLastPara, opts.compatLnSpc, opts.nonStrictKinsoku, fonts)
				if fits(tl, th) {
					bestLines, bestH = tl, th
					lo = mid
				} else {
					hi = mid
				}
			}
			lines, totalH = bestLines, bestH
		}
	}
	if !usedCachedAutofit {
		if pre.valid && pre.spcFirstLast == opts.spcFirstLastPara && !opts.compatLnSpc && !opts.nonStrictKinsoku && math.Abs(pre.colW-colW) < 1e-6 && opts.autoFit != "norm" {
			lines, totalH = pre.lines, pre.totalH
		} else {
			workParas := paras
			if opts.autoFit != "norm" && opts.lnSpcRed > 0 {
				workParas = pptxScaleParagraphs(workParas, 1.0, opts.lnSpcRed)
			}
			lines, totalH = pptxLayoutParagraphsCore(workParas, nil, 1.0, 0, colW, opts.wrap, opts.spcFirstLastPara, opts.compatLnSpc, opts.nonStrictKinsoku, fonts)
		}
	}
	if !usedCachedAutofit && opts.autoFit == "norm" && !fits(lines, totalH) && (innerH > 4.0 || (!opts.wrap && colW > 4.0)) {
		baseParas := pptxBuildBaseParas(paras, fonts)
		stage1Fitted := false
		stage2Red := opts.lnSpcRed
		if !opts.hasExplicitLnSpcRed {
			stage2Red = 0.20
			lMax, hMax := pptxLayoutParagraphsCore(paras, baseParas, 1.0, 0.20, colW, opts.wrap, opts.spcFirstLastPara, opts.compatLnSpc, opts.nonStrictKinsoku, fonts)
			if fits(lMax, hMax) {
				loR, hiR := 0.0, 0.20
				bestLines, bestH := lMax, hMax
				for iter := 0; iter < 12; iter++ {
					midR := 0.5 * (loR + hiR)
					cl, ch := pptxLayoutParagraphsCore(paras, baseParas, 1.0, midR, colW, opts.wrap, opts.spcFirstLastPara, opts.compatLnSpc, opts.nonStrictKinsoku, fonts)
					if fits(cl, ch) {
						bestLines, bestH = cl, ch
						hiR = midR
					} else {
						loR = midR
					}
				}
				lines, totalH = bestLines, bestH
				stage1Fitted = true
			}
		}
		if !stage1Fitted {
			lo, hi := 0.02, 1.0
			bestLines, bestH := pptxLayoutParagraphsCore(paras, baseParas, lo, stage2Red, colW, opts.wrap, opts.spcFirstLastPara, opts.compatLnSpc, opts.nonStrictKinsoku, fonts)
			for iter := 0; iter < 20; iter++ {
				if hi-lo < 1e-4 {
					break
				}
				mid := 0.5 * (lo + hi)
				cl, ch := pptxLayoutParagraphsCore(paras, baseParas, mid, stage2Red, colW, opts.wrap, opts.spcFirstLastPara, opts.compatLnSpc, opts.nonStrictKinsoku, fonts)
				if fits(cl, ch) {
					bestLines, bestH = cl, ch
					lo = mid
				} else {
					hi = mid
				}
			}
			lines, totalH = bestLines, bestH
		}
	}
	if len(lines) == 0 {
		return
	}
	if opts.textWarp != "" && opts.textWarp != "textNoShape" && opts.textWarp != "textPlain" {
		pptxRenderWarpedTextBox(scene, fonts, lines, totalH, innerX, innerY, innerW, innerH, opts, effShapeMat, effFullMat, elemLinkURI, tableID, tableRow, tableCol)
		return
	}
	clipV := opts.vertOverflow == "clip" || opts.vertOverflow == "ellipsis"
	clipH := opts.horzOverflow == "clip"
	if clipV || clipH {
		clipRect := gfxgo.RectXYWH(0, 0, boxW, boxH)
		if clipV && !clipH {
			clipRect = gfxgo.RectXYWH(-1e5, 0, boxW+2e5, boxH)
		} else if clipH && !clipV {
			clipRect = gfxgo.RectXYWH(0, -1e5, boxW, boxH+2e5)
		}
		var pb gfxgo.PathBuilder
		pb.AddRect(clipRect)
		scene.PushClip(&SceneClip{Path: pb.Build(), Rule: gfxgo.FillNonZero, Matrix: effShapeMat})
		defer scene.PopClip()
	}
	emit3DTextLine := func(vl pptxVisualLine, cx, cw, cy float64) {
		if opts.hasFlatTx || !dmlHas3DSceneOrShape(opts.bodyScene3D, opts.bodyShape3D) {
			pptxRenderLineRunsWithOpts(scene, fonts, vl, cx, cw, cy, effShapeMat, effFullMat, elemLinkURI, tableID, tableRow, tableCol, opts)
			return
		}
		var tmp PageScene
		pptxRenderLineRunsWithOpts(&tmp, fonts, vl, cx, cw, cy, gfxgo.Identity(), gfxgo.Identity(), elemLinkURI, tableID, tableRow, tableCol, opts)
		for _, el := range tmp.Elements {
			if el.Kind == SceneElementText && el.Text != nil && len(el.Text.Glyphs) > 0 {
				var gpb gfxgo.PathBuilder
				for _, g := range el.Text.Glyphs {
					ol := g.Outline
					if ol.Empty() && g.face != nil && g.GID != 0 {
						if p, ok, err := g.face.Outline(g.GID); err == nil && ok {
							ol = p
						}
					}
					if !ol.Empty() {
						gm := gfxgo.Translate(el.Text.X+g.X+g.XOffset, el.Text.Baseline+g.YOffset).Mul(gfxgo.Scale(el.Text.FontSize, el.Text.FontSize))
						gpb.AddPath(ol, gm)
					}
				}
				if gp := gpb.Build(); !gp.Empty() {
					fill := SolidScenePaint(el.Text.Color)
					if el.Text.Fill != nil && el.Text.Fill.Kind != ScenePaintNone {
						fill = *el.Text.Fill
					}
					back3D, front3D := dmlBuild3DExtrusionElements(gp, fill, opts.bodyShape3D, opts.bodyScene3D, effShapeMat, opts.theme, opts.clrMap, nil)
					scene.Elements = append(scene.Elements, back3D...)
					if dmlScene3DHasProj(opts.bodyScene3D) {
						projPath := dmlProject3DFrontPath(gp, opts.bodyScene3D, gp.Bounds())
						scene.AddPath(&ScenePath{
							Path:     projPath,
							Fill:     fill,
							FillRule: gfxgo.FillNonZero,
							Stroke:   cloneSceneStrokePtr(el.Text.Stroke),
							Matrix:   effShapeMat,
							Opacity:  1,
							Effects:  cloneSceneEffectsPtr(el.Text.Effects),
						})
					} else {
						el.Text.Matrix = effShapeMat
						scene.Elements = append(scene.Elements, el)
					}
					scene.Elements = append(scene.Elements, front3D...)
					continue
				}
			}
			prefixSceneElementMatrix(&el, effShapeMat)
			scene.Elements = append(scene.Elements, el)
		}
		for _, lk := range tmp.Links {
			if !effFullMat.IsZero() && !effFullMat.IsIdentity() {
				lk.Bounds = lk.Bounds.Transform(effFullMat)
			}
			scene.Links = append(scene.Links, lk)
		}
	}
	if numCol > 1 {
		buckets, heights, _ := pptxDistributeLinesToColumnsWithOpts(lines, innerH, numCol, opts.spcFirstLastPara)
		if opts.vertOverflow == "ellipsis" && numCol <= len(buckets) && len(buckets[numCol-1]) > 0 && heights[numCol-1] > innerH+0.5 {
			buckets[numCol-1] = pptxClipLinesEllipsis(buckets[numCol-1], innerH, colW, fonts)
			nh := 0.0
			for i, vl := range buckets[numCol-1] {
				if i > 0 {
					nh += vl.spaceBefore
				}
				nh += vl.height + vl.spaceAfter
			}
			heights[numCol-1] = nh
		}
		usedCols := 0
		maxColH := 0.0
		for ci := 0; ci < len(buckets); ci++ {
			if len(buckets[ci]) > 0 {
				usedCols = ci + 1
				if heights[ci] > maxColH {
					maxColH = heights[ci]
				}
			}
		}
		anchorShiftX := 0.0
		if opts.anchorCtr && usedCols > 0 {
			usedW := float64(usedCols)*colW + float64(max(usedCols-1, 0))*spcCol
			if innerW > usedW {
				anchorShiftX = (innerW - usedW) * 0.5
			}
		}
		blockStartY := innerY
		switch opts.vAlign {
		case "middle":
			blockStartY = innerY + (innerH-maxColH)*0.5
		case "bottom":
			blockStartY = innerY + (innerH - maxColH)
		}
		effNumCol := pptxEffectiveVisualColCount(numCol, usedCols, innerW, spcCol)
		for ci := 0; ci < len(buckets); ci++ {
			colLines := buckets[ci]
			if len(colLines) == 0 {
				continue
			}
			visColIdx := ci
			if opts.rtlCol {
				if opts.anchorCtr && usedCols > 0 {
					visColIdx = usedCols - 1 - ci
				} else {
					visColIdx = effNumCol - 1 - ci
				}
			}
			cx := innerX + anchorShiftX + float64(visColIdx)*(colW+spcCol)
			curY := blockStartY
			colExtraGap := 0.0
			if opts.vAlign == "just" {
				curY = innerY
				if innerH > heights[ci]+0.5 && len(colLines) > 1 {
					colExtraGap = (innerH - heights[ci]) / float64(len(colLines)-1)
				}
			} else if opts.vAlign == "dist" {
				curY = innerY
				if innerH > heights[ci]+0.5 && len(colLines) > 0 {
					step := (innerH - heights[ci]) / float64(len(colLines))
					curY = innerY + step*0.5
					colExtraGap = step
				}
			}
			for li, vl := range colLines {
				if li > 0 || (ci == 0 && opts.spcFirstLastPara) {
					curY += vl.spaceBefore
				}
				emit3DTextLine(vl, cx, colW, curY)
				curY += vl.height + vl.spaceAfter
				if li+1 < len(colLines) {
					curY += colExtraGap
				}
			}
		}
		return
	}
	if opts.vertOverflow == "ellipsis" && totalH > innerH+0.5 {
		lines = pptxClipLinesEllipsis(lines, innerH, colW, fonts)
		totalH = 0
		for _, vl := range lines {
			totalH += vl.spaceBefore + vl.height + vl.spaceAfter
		}
	}
	drawColX := innerX
	drawColW := colW
	if opts.anchorCtr {
		maxLineW := 0.0
		for _, vl := range lines {
			if w := vl.indent + vl.width + vl.indentRight; w > maxLineW {
				maxLineW = w
			}
		}
		if maxLineW > 0 && (!opts.wrap || maxLineW < innerW) {
			drawColX = innerX + (innerW-maxLineW)*0.5
			drawColW = maxLineW
		}
	}
	startY := innerY
	extraLineGap := 0.0
	switch opts.vAlign {
	case "middle":
		startY = innerY + (innerH-totalH)*0.5
	case "bottom":
		startY = innerY + (innerH - totalH)
	case "just":
		if innerH > totalH+0.5 && len(lines) > 1 {
			extraLineGap = (innerH - totalH) / float64(len(lines)-1)
		}
	case "dist":
		if innerH > totalH+0.5 && len(lines) > 0 {
			step := (innerH - totalH) / float64(len(lines))
			startY = innerY + step*0.5
			extraLineGap = step
		}
	}
	curY := startY
	for li, vl := range lines {
		curY += vl.spaceBefore
		emit3DTextLine(vl, drawColX, drawColW, curY)
		curY += vl.height + vl.spaceAfter
		if li+1 < len(lines) {
			curY += extraLineGap
		}
	}
}

// pptxApplyShapeAutoFit 按PowerPoint spAutoFit规则双向调整形状宽高（支持非矩形内切文本框比例反推）并沿旋转后局部轴固定锚点
// 入参: xf 原始形状变换参数, sp 形状几何与样式属性, m 幻灯片元素模型, fonts 字体目录
// 返回: dmlTransform 调整宽高与锚点后的变换参数
func pptxApplyShapeAutoFit(xf dmlTransform, sp dmlShapeProps, m SlideElement, fonts *fontCatalog) dmlTransform {
	if m.TextAutoFit != "shape" || len(m.Paragraphs) == 0 {
		return xf
	}
	tr := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
	isNonRect := false
	isCustomRect := false
	if sp.CustomGeom != nil {
		if pr, ok := sp.CustomGeom.textRect(xf.W, xf.H); ok && !pr.Empty() {
			tr = pr
			isNonRect = true
			isCustomRect = true
		}
	} else if sp.PresetGeom != "" && sp.PresetGeom != "rect" {
		if pr := presetTextRect(sp.PresetGeom, xf.W, xf.H, sp.AdjustValues); !pr.Empty() {
			tr = pr
			isNonRect = true
		}
	}
	ratioW := 1.0
	ratioH := 1.0
	if isNonRect {
		if xf.W > 1e-6 && tr.Width() > 1e-6 {
			ratioW = math.Max(math.Min(tr.Width()/xf.W, 1.0), 0.1)
		}
		if xf.H > 1e-6 && tr.Height() > 1e-6 {
			ratioH = math.Max(math.Min(tr.Height()/xf.H, 1.0), 0.1)
		}
	}
	solveOuterSize := func(needInnerW, needInnerH float64, fitW, fitH bool) (float64, float64) {
		w := xf.W
		h := xf.H
		if fitW {
			w = math.Max(needInnerW/ratioW, 8.0)
		}
		if fitH {
			h = math.Max(needInnerH/ratioH, 8.0)
		}
		if !isNonRect {
			return w, h
		}
		for iter := 0; iter < 3; iter++ {
			var pr gfxgo.Rect
			if isCustomRect {
				if cr, ok := sp.CustomGeom.textRect(w, h); ok {
					pr = cr
				}
			} else {
				pr = presetTextRect(sp.PresetGeom, w, h, sp.AdjustValues)
			}
			if pr.Empty() {
				break
			}
			changed := false
			if fitW && pr.Width() > 1e-6 && math.Abs(pr.Width()-needInnerW) > 0.5 {
				w = math.Max(w*(needInnerW/pr.Width()), 8.0)
				changed = true
			}
			if fitH && pr.Height() > 1e-6 && math.Abs(pr.Height()-needInnerH) > 0.5 {
				h = math.Max(h*(needInnerH/pr.Height()), 8.0)
				changed = true
			}
			if !changed {
				break
			}
		}
		return w, h
	}
	padT, padR, padB, padL := m.TextPadding[0], m.TextPadding[1], m.TextPadding[2], m.TextPadding[3]
	numCol := pptxClampNumCol(m.TextColumnCount)
	spcCol := math.Max(m.TextColumnSpacing, 0)
	spcFirstLast := m.TextSpaceFirstLastParagraph != nil && *m.TextSpaceFirstLastParagraph
	evalTextRect := func(w, h float64) gfxgo.Rect {
		if !isNonRect {
			return gfxgo.RectXYWH(0, 0, w, h)
		}
		if isCustomRect {
			if cr, ok := sp.CustomGeom.textRect(w, h); ok && !cr.Empty() {
				return cr
			}
		} else if pr := presetTextRect(sp.PresetGeom, w, h, sp.AdjustValues); !pr.Empty() {
			return pr
		}
		return gfxgo.RectXYWH(0, 0, w, h)
	}
	newW, newH := xf.W, xf.H
	switch m.TextDirection {
	case "eaVert", "mongolianVert", "wordArtVert", "wordArtVertRtl":
		renderMode := "eaVert"
		if m.TextDirection == "wordArtVert" || m.TextDirection == "wordArtVertRtl" {
			renderMode = "wordArtVert"
		}
		if !pptxElemTextWrap(m) {
			cols, totalW := pptxLayoutVerticalColsWithOpts(m.Paragraphs, 0, false, spcFirstLast, renderMode, fonts)
			maxColH := 0.0
			for _, c := range cols {
				if ch := c.indentTop + c.contentH + c.indentBot; ch > maxColH {
					maxColH = ch
				}
			}
			needW := math.Max(totalW+padL+padR, 8.0)
			needH := tr.Height()
			fitH := false
			if maxColH > 0 {
				needH = math.Max(maxColH+padT+padB, 8.0)
				fitH = true
			}
			newW, newH = solveOuterSize(needW, needH, true, fitH)
		} else {
			curTR := tr
			for iter := 0; iter < 4; iter++ {
				inH := math.Max(curTR.Height()-padT-padB, 8.0)
				bandH := inH
				if numCol > 1 {
					bandH = math.Max((inH-spcCol*float64(numCol-1))/float64(numCol), 12.0)
				}
				cols, totalW := pptxLayoutVerticalColsWithOpts(m.Paragraphs, bandH, true, spcFirstLast, renderMode, fonts)
				if numCol > 1 {
					totalW = pptxBalancedVertBandsWidth(cols, totalW, numCol, spcFirstLast)
				}
				candW, _ := solveOuterSize(math.Max(totalW+padL+padR, 8.0), curTR.Height(), true, false)
				newW = candW
				if !isNonRect {
					break
				}
				nextTR := evalTextRect(newW, newH)
				if math.Abs(nextTR.Height()-curTR.Height()) <= 0.5 {
					break
				}
				curTR = nextTR
			}
		}
	case "vert", "vert270":
		var rPad [4]float64
		if m.TextDirection == "vert" {
			rPad = [4]float64{padR, padB, padL, padT}
		} else {
			rPad = [4]float64{padL, padT, padR, padB}
		}
		if !pptxElemTextWrap(m) {
			lines, totalH := pptxLayoutParagraphs(m.Paragraphs, 0, false, spcFirstLast, fonts)
			maxLW := 0.0
			for _, vl := range lines {
				if lw := vl.indent + vl.width + vl.indentRight; lw > maxLW {
					maxLW = lw
				}
			}
			newW, newH = solveOuterSize(math.Max(totalH+rPad[0]+rPad[2], 8.0), math.Max(maxLW+rPad[3]+rPad[1], 8.0), true, true)
		} else {
			curTR := tr
			for iter := 0; iter < 4; iter++ {
				inW := math.Max(curTR.Height()-rPad[3]-rPad[1], 8.0)
				colW := inW
				if numCol > 1 {
					colW = math.Max((inW-spcCol*float64(numCol-1))/float64(numCol), 8.0)
				}
				lines, totalH := pptxLayoutParagraphs(m.Paragraphs, colW, true, spcFirstLast, fonts)
				if numCol > 1 {
					totalH = pptxBalancedColumnsHeight(lines, numCol)
				}
				candW, _ := solveOuterSize(math.Max(totalH+rPad[0]+rPad[2], 8.0), curTR.Height(), true, false)
				newW = candW
				if !isNonRect {
					break
				}
				nextTR := evalTextRect(newW, newH)
				if math.Abs(nextTR.Height()-curTR.Height()) <= 0.5 {
					break
				}
				curTR = nextTR
			}
		}
	default:
		if !pptxElemTextWrap(m) {
			lines, totalH := pptxLayoutParagraphs(m.Paragraphs, 0, false, spcFirstLast, fonts)
			maxLW := 0.0
			for _, vl := range lines {
				if lw := vl.indent + vl.width + vl.indentRight; lw > maxLW {
					maxLW = lw
				}
			}
			newW, newH = solveOuterSize(math.Max(maxLW+padL+padR, 8.0), math.Max(totalH+padT+padB, 8.0), true, true)
		} else {
			curTR := tr
			for iter := 0; iter < 4; iter++ {
				inW := math.Max(curTR.Width()-padL-padR, 8.0)
				colW := inW
				if numCol > 1 {
					colW = math.Max((inW-spcCol*float64(numCol-1))/float64(numCol), 8.0)
				}
				lines, totalH := pptxLayoutParagraphs(m.Paragraphs, colW, true, spcFirstLast, fonts)
				if numCol > 1 {
					totalH = pptxBalancedColumnsHeight(lines, numCol)
				}
				_, candH := solveOuterSize(curTR.Width(), math.Max(totalH+padT+padB, 8.0), false, true)
				newH = candH
				if !isNonRect {
					break
				}
				nextTR := evalTextRect(newW, newH)
				if math.Abs(nextTR.Width()-curTR.Width()) <= 0.5 {
					break
				}
				curTR = nextTR
			}
		}
	}
	dW := newW - xf.W
	dH := newH - xf.H
	if math.Abs(dW) < 1e-4 && math.Abs(dH) < 1e-4 {
		return xf
	}
	isVertFlow := m.TextDirection == "eaVert" || m.TextDirection == "mongolianVert" || m.TextDirection == "wordArtVert" || m.TextDirection == "wordArtVertRtl" || m.TextDirection == "vert" || m.TextDirection == "vert270"
	rtlVertFlow := m.TextDirection == "eaVert" || m.TextDirection == "wordArtVertRtl" || m.TextDirection == "vert"
	localDX := 0.0
	if math.Abs(dW) >= 1e-4 {
		if isVertFlow {
			switch m.TextVerticalAlign {
			case "middle":
				localDX = 0
			case "bottom":
				if rtlVertFlow {
					localDX = dW * 0.5
				} else {
					localDX = -dW * 0.5
				}
			default:
				if rtlVertFlow {
					localDX = -dW * 0.5
				} else {
					localDX = dW * 0.5
				}
			}
		} else if m.TextAnchorCenter {
			localDX = 0
		} else {
			localDX = dW * 0.5
		}
	}
	localDY := 0.0
	if math.Abs(dH) >= 1e-4 {
		if isVertFlow {
			if m.TextAnchorCenter {
				localDY = 0
			} else {
				localDY = dH * 0.5
			}
		} else {
			switch m.TextVerticalAlign {
			case "middle":
				localDY = 0
			case "bottom":
				localDY = -dH * 0.5
			default:
				localDY = dH * 0.5
			}
		}
	}
	rad := xf.Rot * math.Pi / 180.0
	cosR, sinR := math.Cos(rad), math.Sin(rad)
	worldDX := localDX*cosR - localDY*sinR
	worldDY := localDX*sinR + localDY*cosR
	newCX := xf.X + xf.W*0.5 + worldDX
	newCY := xf.Y + xf.H*0.5 + worldDY
	xf.X = newCX - newW*0.5
	xf.Y = newCY - newH*0.5
	xf.W = newW
	xf.H = newH
	return xf
}

// pptxCellTextBoxOptions 将表格单元格全部bodyPr与tcPr排版属性构造为统一pptxTextBoxOptions
// 入参: cell 表格单元格模型
// 返回: pptxTextBoxOptions 统一文本框排版选项
func pptxCellTextBoxOptions(cell SlideTableCell) pptxTextBoxOptions {
	wrap := true
	if cell.TextWrap != nil {
		wrap = *cell.TextWrap
	}
	fs := cell.TextFontScale
	if fs <= 0 {
		fs = 1.0
	}
	return pptxTextBoxOptions{
		padding:          cell.Padding,
		vAlign:           cell.TextVerticalAlign,
		wrap:             wrap,
		vert:             cell.TextDirection,
		rot:              cell.TextRotation,
		anchorCtr:        cell.TextAnchorCenter,
		numCol:           cell.TextColumnCount,
		spcCol:           cell.TextColumnSpacing,
		autoFit:          cell.TextAutoFit,
		fontScale:        fs,
		lnSpcRed:         cell.TextLineSpacingReduction,
		upright:          cell.TextUpright,
		vertOverflow:     cell.TextVerticalOverflow,
		horzOverflow:     cell.TextHorizontalOverflow,
		spcFirstLastPara: cell.TextSpaceFirstLastParagraph != nil && *cell.TextSpaceFirstLastParagraph,
		rtlCol:           cell.TextRTLColumns,
		textWarp:         cell.TextWarp,
		textWarpAdj:      cell.TextWarpAdjusts,
	}
}

// pptxMeasureCellContentHeight 按单元格真实宽度与完整bodyPr属性测量所需最小视觉内容高度并输出可复用的横排预折行结果
// 入参: cell 表格单元格模型, cw 单元格总宽度(pt), fonts 字体目录
// 返回: float64 单元格内容最小高度(pt), pptxCellPreLayout 可复用的预折行缓存
func pptxMeasureCellContentHeight(cell SlideTableCell, cw float64, fonts *fontCatalog) (float64, pptxCellPreLayout) {
	if len(cell.Paragraphs) == 0 || cw <= 0 {
		return 0, pptxCellPreLayout{}
	}
	opts := pptxCellTextBoxOptions(cell)
	padT, padR, padB, padL := opts.padding[0], opts.padding[1], opts.padding[2], opts.padding[3]
	workParas := cell.Paragraphs
	scale := 1.0
	if opts.autoFit == "norm" && opts.fontScale > 0 && opts.fontScale < 0.9999 {
		scale = opts.fontScale
	}
	if scale < 0.9999 || opts.lnSpcRed > 0 {
		workParas = pptxScaleParagraphs(workParas, scale, opts.lnSpcRed)
	}
	switch opts.vert {
	case "eaVert", "mongolianVert", "wordArtVert", "wordArtVertRtl":
		renderMode := "eaVert"
		if opts.vert == "wordArtVert" || opts.vert == "wordArtVertRtl" {
			renderMode = "wordArtVert"
		}
		inW := math.Max(cw-padL-padR, 8.0)
		cols, totalW := pptxLayoutVerticalColsWithOpts(workParas, 0, false, opts.spcFirstLastPara, renderMode, fonts)
		maxColH := 0.0
		for _, col := range cols {
			if ch := col.indentTop + col.contentH + col.indentBot; ch > maxColH {
				maxColH = ch
			}
		}
		if opts.wrap && maxColH > 12.0 && totalW > inW+0.5 {
			lo, hi := 12.0, maxColH
			bestH := maxColH
			for iter := 0; iter < 12; iter++ {
				mid := 0.5 * (lo + hi)
				_, tw := pptxLayoutVerticalColsWithOpts(workParas, mid, true, opts.spcFirstLastPara, renderMode, fonts)
				if tw <= inW+0.5 {
					bestH = mid
					hi = mid
				} else {
					lo = mid
				}
			}
			maxColH = bestH
		}
		return maxColH + padT + padB, pptxCellPreLayout{}
	case "vert", "vert270":
		var rPad [4]float64
		if opts.vert == "vert" {
			rPad = [4]float64{padR, padB, padL, padT}
		} else {
			rPad = [4]float64{padL, padT, padR, padB}
		}
		inW := math.Max(cw-rPad[0]-rPad[2], 8.0)
		lines, totalH := pptxLayoutParagraphs(workParas, 0, false, opts.spcFirstLastPara, fonts)
		maxLW := 0.0
		for _, vl := range lines {
			if lw := vl.indent + vl.width + vl.indentRight; lw > maxLW {
				maxLW = lw
			}
		}
		if opts.wrap && maxLW > 12.0 && totalH > inW+0.5 {
			lo, hi := 12.0, maxLW
			bestH := maxLW
			for iter := 0; iter < 12; iter++ {
				mid := 0.5 * (lo + hi)
				_, th := pptxLayoutParagraphs(workParas, mid, true, opts.spcFirstLastPara, fonts)
				if th <= inW+0.5 {
					bestH = mid
					hi = mid
				} else {
					lo = mid
				}
			}
			maxLW = bestH
		}
		return maxLW + rPad[1] + rPad[3], pptxCellPreLayout{}
	default:
		inW := math.Max(cw-padL-padR, 8.0)
		numCol := pptxClampNumCol(opts.numCol)
		spcCol := math.Max(opts.spcCol, 0)
		colW := inW
		if numCol > 1 {
			colW = math.Max((inW-spcCol*float64(numCol-1))/float64(numCol), 8.0)
		}
		lines, rawTotalH := pptxLayoutParagraphs(workParas, colW, opts.wrap, opts.spcFirstLastPara, fonts)
		totalH := rawTotalH
		if numCol > 1 {
			totalH = pptxBalancedColumnsHeight(lines, numCol)
		}
		return totalH + padT + padB, pptxCellPreLayout{valid: true, colW: colW, spcFirstLast: opts.spcFirstLastPara, lines: lines, totalH: rawTotalH}
	}
}

// pptxComputeAutoRowHeights 按PowerPoint真实行为逐单元格测高、缓存横排折行结果并按剩余跨度线性分配多行跨距高度
// 入参: tbl 表格模型指针, colW 各列实际宽度切片(pt), initRowH 初始行高切片(pt), fonts 字体目录
// 返回: []float64 自动撑高后的各行高度切片(pt), [][]pptxCellPreLayout 各单元格预折行结果矩阵
func pptxComputeAutoRowHeights(tbl *SlideTable, colW, initRowH []float64, fonts *fontCatalog) ([]float64, [][]pptxCellPreLayout) {
	nRows := len(tbl.Rows)
	nCols := len(colW)
	out := make([]float64, nRows)
	copy(out, initRowH)
	preLayouts := make([][]pptxCellPreLayout, nRows)
	type spanReq struct {
		row  int
		rs   int
		need float64
	}
	var spanReqs []spanReq
	for r := 0; r < nRows; r++ {
		if len(tbl.Rows[r]) > 0 {
			preLayouts[r] = make([]pptxCellPreLayout, min(len(tbl.Rows[r]), nCols))
		}
		for c := 0; c < len(tbl.Rows[r]) && c < nCols; c++ {
			cell := tbl.Rows[r][c]
			if cell.Merged || len(cell.Paragraphs) == 0 {
				continue
			}
			rs := max(cell.RowSpan, 1)
			if r+rs > nRows {
				rs = nRows - r
			}
			cs := max(cell.ColSpan, 1)
			if c+cs > nCols {
				cs = nCols - c
			}
			cw := 0.0
			for dc := 0; dc < cs; dc++ {
				cw += colW[c+dc]
			}
			need, pre := pptxMeasureCellContentHeight(cell, cw, fonts)
			preLayouts[r][c] = pre
			if rs == 1 {
				if need > out[r] {
					out[r] = need
				}
				continue
			}
			spanReqs = append(spanReqs, spanReq{row: r, rs: rs, need: need})
		}
	}
	sort.Slice(spanReqs, func(i, j int) bool {
		if spanReqs[i].rs != spanReqs[j].rs {
			return spanReqs[i].rs < spanReqs[j].rs
		}
		if spanReqs[i].row != spanReqs[j].row {
			return spanReqs[i].row < spanReqs[j].row
		}
		return spanReqs[i].need > spanReqs[j].need
	})
	for _, req := range spanReqs {
		curSpan := 0.0
		for dr := 0; dr < req.rs; dr++ {
			curSpan += out[req.row+dr]
		}
		if req.need > curSpan {
			addPerRow := (req.need - curSpan) / float64(req.rs)
			for dr := 0; dr < req.rs; dr++ {
				out[req.row+dr] += addPerRow
			}
		}
	}
	return out, preLayouts
}

// pptxStrokeIsVisible 判断描边是否具有可见颜色与正线宽
// 入参: st 描边样式指针
// 返回: bool 描边是否可见
func pptxStrokeIsVisible(st *SceneStroke) bool {
	return st != nil && st.Paint.Kind != ScenePaintNone && st.Width > 0
}

// pptxNormCompound 将PPTX单线复合线型别名sng归一化为空串
// 入参: c 原始复合线型标识
// 返回: string 归一化后的复合线型标识
func pptxNormCompound(c string) string {
	if strings.EqualFold(c, "sng") {
		return ""
	}
	return c
}

// pptxSameBorderStroke 判断两条PPTX表格边框描边样式是否完全一致以便合并为连续网格线
// 入参: a 前一边框描边指针, b 后一边框描边指针
// 返回: bool 两者是否可合并为同一连续描边路径
func pptxSameBorderStroke(a, b *SceneStroke) bool {
	if a == nil || b == nil {
		return false
	}
	if a.Paint.Kind != ScenePaintSolid || a.Paint.Kind != b.Paint.Kind || a.Paint.Color != b.Paint.Color || a.Width != b.Width || pptxNormCompound(a.Compound) != pptxNormCompound(b.Compound) || a.Cap != b.Cap || a.Join != b.Join || a.MiterLimit != b.MiterLimit || a.DashOffset != b.DashOffset || len(a.Dash) != len(b.Dash) {
		return false
	}
	for i := range a.Dash {
		if a.Dash[i] != b.Dash[i] {
			return false
		}
	}
	return true
}

// pptxBorderScore 计算共享网格边框优先级分数（显式>样式、粗线>细线、复合>实线>虚线、深色>浅色）
// 入参: b 候选网格边框记录
// 返回: float64 边框裁决优先级分值
func pptxBorderScore(b pptxGridBorder) float64 {
	if !b.set || !pptxStrokeIsVisible(b.stroke) {
		return -1.0
	}
	score := 0.0
	if b.explicit {
		score += 10000.0
	}
	score += b.stroke.Width * 100.0
	switch b.stroke.Compound {
	case "tri":
		score += 30.0
	case "dbl", "thickThin", "thinThick":
		score += 20.0
	default:
		if len(b.stroke.Dash) == 0 {
			score += 10.0
		}
	}
	if b.stroke.Paint.Kind == ScenePaintSolid {
		score += (1.0 - colorLuminance(b.stroke.Paint.Color)) * 5.0
	}
	return score
}

// pptxPickGridBorder 对相邻单元格共享边执行优先级裁决并更新获胜边框
// 入参: cur 当前获胜边框指针, cand 新候选边框记录
func pptxPickGridBorder(cur *pptxGridBorder, cand pptxGridBorder) {
	if !cand.set {
		return
	}
	if !cur.set {
		*cur = cand
		return
	}
	if cand.explicit && !cur.explicit {
		*cur = cand
		return
	}
	if !cand.explicit && cur.explicit {
		return
	}
	if !cand.explicit && !cur.explicit {
		if cand.stylePrio > cur.stylePrio {
			*cur = cand
			return
		}
		if cand.stylePrio < cur.stylePrio {
			return
		}
	}
	if pptxBorderScore(cand) >= pptxBorderScore(*cur) {
		*cur = cand
	}
}

// pptxColorPtrEqual 比较两个可选颜色指针是否相等
// 入参: a/b 待比较的颜色指针
// 返回: bool 两者颜色值是否相等
func pptxColorPtrEqual(a, b *gfxgo.Color) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return *a == *b
}

// pptxEffectiveCellFillPaint 综合cell.NoFill、cell.Fill与cell.FillPaint计算单元格最终有效填充画刷（用户修改cell.Fill时优先于解析缓存FillPaint生效）
// 入参: cell 表格单元格模型
// 返回: *ScenePaint 最终生效画刷指针, bool 是否存在可见填充
func pptxEffectiveCellFillPaint(cell SlideTableCell) (*ScenePaint, bool) {
	fillModified := cell.Fill != nil && cell.Fill.A > 0 && !pptxColorPtrEqual(cell.Fill, cell.fillSnap)
	paintUnchanged := cell.fillPaintSnap != nil && pptxScenePaintSame(cell.FillPaint, cell.fillPaintSnap)
	hasConcreteFill := (cell.FillPaint != nil && cell.FillPaint.Kind != ScenePaintNone) || (cell.Fill != nil && cell.Fill.A > 0)
	explicitNoFill := (cell.NoFill && !fillModified && (!hasConcreteFill || (cell.fillFromStyle && pptxScenePaintSame(cell.FillPaint, cell.fillFromStyleSnap)))) || (!hasConcreteFill && cell.FillPaint != nil && cell.FillPaint.Kind == ScenePaintNone)
	if explicitNoFill {
		return nil, false
	}
	if cell.Fill != nil && cell.Fill.A > 0 {
		if cell.FillPaint == nil || cell.FillPaint.Kind == ScenePaintNone || (fillModified && paintUnchanged) || (cell.fillPaintSnap == nil && cell.FillPaint.Kind == ScenePaintSolid && cell.FillPaint.Color != *cell.Fill) {
			p := SolidScenePaint(*cell.Fill)
			return &p, true
		}
	}
	if cell.FillPaint != nil && cell.FillPaint.Kind != ScenePaintNone {
		return cell.FillPaint, true
	}
	if cell.Fill != nil && cell.Fill.A > 0 {
		p := SolidScenePaint(*cell.Fill)
		return &p, true
	}
	return nil, false
}

// pptxRenderTableToSceneWithMatrices 按局部变换localMat与全局变换worldMat渲染原生PPTX表格（防双重变换并保证填充边框文本同矩阵）
// 入参: scene 目标页面场景, fonts 字体目录, tbl 表格模型指针, bounds 表格局部包围盒(pt), localMat 表格局部变换矩阵, worldMat 用于语义坐标的全局变换矩阵, tableIdx 1基表格序号
func pptxRenderTableToSceneWithMatrices(scene *PageScene, fonts *fontCatalog, tbl *SlideTable, bounds gfxgo.Rect, localMat, worldMat gfxgo.Matrix, tableIdx int) {
	if tbl == nil || len(tbl.Rows) == 0 || len(tbl.ColWidths) == 0 {
		return
	}
	hasLocal := !localMat.IsZero() && !localMat.IsIdentity()
	effLocal := gfxgo.Identity()
	if hasLocal {
		effLocal = localMat
	}
	hasWorld := !worldMat.IsZero() && !worldMat.IsIdentity()
	nRows := len(tbl.Rows)
	nCols := len(tbl.ColWidths)
	colW := make([]float64, nCols)
	totalW := 0.0
	for c := 0; c < nCols; c++ {
		w := tbl.ColWidths[c]
		if w <= 0 {
			w = bounds.Width() / float64(nCols)
		}
		colW[c] = w
		totalW += w
	}
	colX := make([]float64, nCols+1)
	colX[0] = bounds.Min.X
	for c := 0; c < nCols; c++ {
		colX[c+1] = colX[c] + colW[c]
	}
	colLeft := make([]float64, nCols)
	if tbl.RTL {
		x := bounds.Min.X + totalW
		for c := 0; c < nCols; c++ {
			x -= colW[c]
			colLeft[c] = x
		}
	} else {
		for c := 0; c < nCols; c++ {
			colLeft[c] = colX[c]
		}
	}
	rowHCopy := make([]float64, nRows)
	for r := 0; r < nRows; r++ {
		h := 0.0
		if r < len(tbl.RowHeights) {
			h = tbl.RowHeights[r]
		}
		if h <= 0 {
			h = bounds.Height() / float64(nRows)
		}
		rowHCopy[r] = h
	}
	rowHCopy, preLayouts := pptxComputeAutoRowHeights(tbl, colW, rowHCopy, fonts)
	rowY := make([]float64, nRows+1)
	rowY[0] = bounds.Min.Y
	for r := 0; r < nRows; r++ {
		rowY[r+1] = rowY[r] + rowHCopy[r]
	}
	localTableRect := gfxgo.Rect{Min: gfxgo.Pt(colX[0], rowY[0]), Max: gfxgo.Pt(colX[nCols], rowY[nRows])}
	hasTblEffects := tbl.Effects != nil
	if hasTblEffects {
		scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: gfxgo.Identity(), Effects: cloneSceneEffectsPtr(tbl.Effects)})
		defer scene.PopGroup()
	}
	if tbl.Background != nil && tbl.Background.Kind != ScenePaintNone {
		bgPaint := pptxRemapPaintBounds(*tbl.Background, localTableRect)
		var bpb gfxgo.PathBuilder
		bpb.AddRect(localTableRect)
		scene.AddPath(&ScenePath{
			Path:     bpb.Build(),
			Fill:     bgPaint,
			FillRule: gfxgo.FillNonZero,
			Matrix:   effLocal,
			Opacity:  1,
		})
	}
	totalBounds := localTableRect
	if hasWorld {
		totalBounds = totalBounds.Transform(worldMat)
	}
	tableID := fmt.Sprintf("ppt_tbl_%d", tableIdx)
	semTable := SceneTable{
		ID:         tableID,
		Bounds:     totalBounds,
		Rows:       nRows,
		Cols:       nCols,
		ColWidths:  colW,
		RowHeights: rowHCopy,
	}
	defaultBorder := &SceneStroke{
		Paint:      SolidScenePaint(rgb8Color(0xBF, 0xBF, 0xBF)),
		Width:      0.5,
		Cap:        gfxgo.CapButt,
		Join:       gfxgo.JoinMiter,
		MiterLimit: 8.0,
	}
	hEdges := make([][]pptxGridBorder, nRows+1)
	for r := 0; r <= nRows; r++ {
		hEdges[r] = make([]pptxGridBorder, nCols)
	}
	vEdges := make([][]pptxGridBorder, nRows)
	for r := 0; r < nRows; r++ {
		vEdges[r] = make([]pptxGridBorder, nCols+1)
	}
	type diagItem struct {
		p0, p1 gfxgo.Point
		stroke *SceneStroke
	}
	var diags []diagItem
	type cellTextTask struct {
		rect       gfxgo.Rect
		cellMat    gfxgo.Matrix
		globalMat  gfxgo.Matrix
		opts       pptxTextBoxOptions
		paragraphs []SlideParagraph
		pre        pptxCellPreLayout
		row, col   int
	}
	var textTasks []cellTextTask
	for r := 0; r < nRows; r++ {
		for c := 0; c < len(tbl.Rows[r]) && c < nCols; c++ {
			cell := tbl.Rows[r][c]
			if cell.Merged {
				continue
			}
			rs := max(cell.RowSpan, 1)
			cs := max(cell.ColSpan, 1)
			if r+rs > nRows {
				rs = nRows - r
			}
			if c+cs > nCols {
				cs = nCols - c
			}
			var cx, cw float64
			if tbl.RTL {
				cx = colLeft[c+cs-1]
				cw = (colLeft[c] + colW[c]) - cx
			} else {
				cx = colLeft[c]
				cw = colX[c+cs] - cx
			}
			cy := rowY[r]
			ch := rowY[r+rs] - cy
			cellRect := gfxgo.RectXYWH(cx, cy, cw, ch)
			baseCellMat := gfxgo.Translate(cx, cy)
			cellMat := baseCellMat
			if hasLocal {
				cellMat = effLocal.Mul(baseCellMat)
			}
			cellLocalRect := gfxgo.RectXYWH(0, 0, cw, ch)
			effFill, hasEffFill := pptxEffectiveCellFillPaint(cell)
			if hasEffFill && effFill != nil {
				cellPaint := pptxRemapPaintBounds(*effFill, cellLocalRect)
				var pb gfxgo.PathBuilder
				pb.AddRect(cellLocalRect)
				cellPath := pb.Build()
				cellPaint = pptxResolveShapePaintForRender(cellPaint, cellLocalRect, &cellPath)
				scene.AddPath(&ScenePath{
					Path:     cellPath,
					Fill:     cellPaint,
					FillRule: gfxgo.FillNonZero,
					Matrix:   cellMat,
					Opacity:  1,
				})
			}
			if cell.Cell3D != nil {
				pptxRenderTableCell3DBevel(scene, cellLocalRect, cell.Cell3D, cell.Fill, cellMat)
			}
			getCellBorder := func(rr, cc, side int, fallback pptxGridBorder) pptxGridBorder {
				if rr >= 0 && rr < len(tbl.Rows) && cc >= 0 && cc < len(tbl.Rows[rr]) {
					sub := tbl.Rows[rr][cc]
					if sub.Borders[side] != nil {
						if sub.borderFromStyle[side] && fallback.explicit {
							return fallback
						}
						return pptxGridBorder{stroke: sub.Borders[side], explicit: !sub.borderFromStyle[side], stylePrio: sub.borderStylePrio[side], set: true}
					}
				}
				return fallback
			}
			getBorder := func(side int) pptxGridBorder {
				st := cell.Borders[side]
				if st == nil {
					if tbl.StyleID == "" && tbl.InlineStyle == nil {
						return pptxGridBorder{stroke: defaultBorder, explicit: false, set: true}
					}
					return pptxGridBorder{}
				}
				return pptxGridBorder{stroke: st, explicit: !cell.borderFromStyle[side], stylePrio: cell.borderStylePrio[side], set: true}
			}
			topB := getBorder(0)
			rightB := getBorder(1)
			botB := getBorder(2)
			leftB := getBorder(3)
			for dc := 0; dc < cs; dc++ {
				gc := c + dc
				if tbl.RTL {
					gc = nCols - 1 - (c + dc)
				}
				segTop := topB
				if dc > 0 {
					segTop = getCellBorder(r, c+dc, 0, topB)
				}
				segBot := botB
				if rs > 1 || dc > 0 {
					segBot = getCellBorder(r+rs-1, c+dc, 2, botB)
				}
				pptxPickGridBorder(&hEdges[r][gc], segTop)
				pptxPickGridBorder(&hEdges[r+rs][gc], segBot)
			}
			for dr := 0; dr < rs; dr++ {
				segLeft := leftB
				if dr > 0 {
					segLeft = getCellBorder(r+dr, c, 3, leftB)
				}
				segRight := rightB
				if cs > 1 || dr > 0 {
					segRight = getCellBorder(r+dr, c+cs-1, 1, rightB)
				}
				if tbl.RTL {
					pptxPickGridBorder(&vEdges[r+dr][nCols-c], segLeft)
					pptxPickGridBorder(&vEdges[r+dr][nCols-(c+cs)], segRight)
				} else {
					pptxPickGridBorder(&vEdges[r+dr][c], segLeft)
					pptxPickGridBorder(&vEdges[r+dr][c+cs], segRight)
				}
			}
			if pptxStrokeIsVisible(cell.DiagTLBR) {
				diags = append(diags, diagItem{p0: gfxgo.Pt(cx, cy), p1: gfxgo.Pt(cx+cw, cy+ch), stroke: cell.DiagTLBR})
			}
			if pptxStrokeIsVisible(cell.DiagBLTR) {
				diags = append(diags, diagItem{p0: gfxgo.Pt(cx, cy+ch), p1: gfxgo.Pt(cx+cw, cy), stroke: cell.DiagBLTR})
			}
			globalCellMat := baseCellMat
			if hasWorld {
				globalCellMat = worldMat.Mul(baseCellMat)
			}
			if len(cell.Paragraphs) > 0 {
				var pre pptxCellPreLayout
				if r < len(preLayouts) && c < len(preLayouts[r]) {
					pre = preLayouts[r][c]
				}
				textTasks = append(textTasks, cellTextTask{
					rect:       cellRect,
					cellMat:    cellMat,
					globalMat:  globalCellMat,
					opts:       pptxCellTextBoxOptions(cell),
					paragraphs: cell.Paragraphs,
					pre:        pre,
					row:        r,
					col:        c,
				})
			}
			align := "left"
			if len(cell.Paragraphs) > 0 && cell.Paragraphs[0].Align != "" {
				align = cell.Paragraphs[0].Align
			}
			globalCellRect := cellRect
			if hasWorld {
				globalCellRect = globalCellRect.Transform(worldMat)
			}
			var bgCopy *gfxgo.Color
			if cell.Fill != nil {
				cc := *cell.Fill
				bgCopy = &cc
			}
			var cellBorders [4]*SceneStroke
			if topB.set && pptxStrokeIsVisible(topB.stroke) {
				cellBorders[0] = cloneSceneStrokePtr(topB.stroke)
			} else if cs > 1 {
				for dc := 0; dc < cs; dc++ {
					gc := c + dc
					if tbl.RTL {
						gc = nCols - 1 - (c + dc)
					}
					if hEdges[r][gc].set && pptxStrokeIsVisible(hEdges[r][gc].stroke) {
						cellBorders[0] = cloneSceneStrokePtr(hEdges[r][gc].stroke)
						break
					}
				}
			}
			if rightB.set && pptxStrokeIsVisible(rightB.stroke) {
				cellBorders[1] = cloneSceneStrokePtr(rightB.stroke)
			} else if rs > 1 || cs > 1 {
				ec := c + cs
				if tbl.RTL {
					ec = nCols - (c + cs)
				}
				for dr := 0; dr < rs; dr++ {
					if vEdges[r+dr][ec].set && pptxStrokeIsVisible(vEdges[r+dr][ec].stroke) {
						cellBorders[1] = cloneSceneStrokePtr(vEdges[r+dr][ec].stroke)
						break
					}
				}
			}
			if botB.set && pptxStrokeIsVisible(botB.stroke) {
				cellBorders[2] = cloneSceneStrokePtr(botB.stroke)
			} else if rs > 1 || cs > 1 {
				for dc := 0; dc < cs; dc++ {
					gc := c + dc
					if tbl.RTL {
						gc = nCols - 1 - (c + dc)
					}
					if hEdges[r+rs][gc].set && pptxStrokeIsVisible(hEdges[r+rs][gc].stroke) {
						cellBorders[2] = cloneSceneStrokePtr(hEdges[r+rs][gc].stroke)
						break
					}
				}
			}
			if leftB.set && pptxStrokeIsVisible(leftB.stroke) {
				cellBorders[3] = cloneSceneStrokePtr(leftB.stroke)
			} else if rs > 1 {
				ec := c
				if tbl.RTL {
					ec = nCols - c
				}
				for dr := 0; dr < rs; dr++ {
					if vEdges[r+dr][ec].set && pptxStrokeIsVisible(vEdges[r+dr][ec].stroke) {
						cellBorders[3] = cloneSceneStrokePtr(vEdges[r+dr][ec].stroke)
						break
					}
				}
			}
			semTable.Cells = append(semTable.Cells, SceneTableCell{
				Row:           r,
				Col:           c,
				RowSpan:       rs,
				ColSpan:       cs,
				Bounds:        globalCellRect,
				Text:          cell.Text,
				Align:         align,
				VerticalAlign: cell.TextVerticalAlign,
				Background:    bgCopy,
				Borders:       cellBorders,
				IsHeader:      tbl.FirstRow && r == 0,
			})
		}
	}
	physColX := make([]float64, nCols+1)
	if tbl.RTL {
		physColX[0] = bounds.Min.X
		for c := 0; c < nCols; c++ {
			physColX[c+1] = physColX[c] + colW[nCols-1-c]
		}
	} else {
		copy(physColX, colX)
	}
	cornerVertHalfW := func(r, c int) float64 {
		hw := 0.0
		if r > 0 && vEdges[r-1][c].set && pptxStrokeIsVisible(vEdges[r-1][c].stroke) {
			if w := vEdges[r-1][c].stroke.Width * 0.5; w > hw {
				hw = w
			}
		}
		if r < nRows && vEdges[r][c].set && pptxStrokeIsVisible(vEdges[r][c].stroke) {
			if w := vEdges[r][c].stroke.Width * 0.5; w > hw {
				hw = w
			}
		}
		return hw
	}
	for r := 0; r <= nRows; r++ {
		for c := 0; c < nCols; {
			b := hEdges[r][c]
			if !b.set || !pptxStrokeIsVisible(b.stroke) {
				c++
				continue
			}
			cEnd := c + 1
			for cEnd < nCols && hEdges[r][cEnd].set && pptxStrokeIsVisible(hEdges[r][cEnd].stroke) && pptxSameBorderStroke(b.stroke, hEdges[r][cEnd].stroke) {
				cEnd++
			}
			x0 := physColX[c]
			x1 := physColX[cEnd]
			if len(b.stroke.Dash) == 0 && pptxNormCompound(b.stroke.Compound) == "" {
				if extL := cornerVertHalfW(r, c); extL > 0 {
					x0 -= extL
				}
				if extR := cornerVertHalfW(r, cEnd); extR > 0 {
					x1 += extR
				}
			}
			var pb gfxgo.PathBuilder
			pb.MoveTo(gfxgo.Pt(x0, rowY[r]))
			pb.LineTo(gfxgo.Pt(x1, rowY[r]))
			scene.AddPath(&ScenePath{Path: pb.Build(), Stroke: b.stroke, Matrix: effLocal, Opacity: 1})
			c = cEnd
		}
	}
	for c := 0; c <= nCols; c++ {
		for r := 0; r < nRows; {
			b := vEdges[r][c]
			if !b.set || !pptxStrokeIsVisible(b.stroke) {
				r++
				continue
			}
			rEnd := r + 1
			for rEnd < nRows && vEdges[rEnd][c].set && pptxStrokeIsVisible(vEdges[rEnd][c].stroke) && pptxSameBorderStroke(b.stroke, vEdges[rEnd][c].stroke) {
				rEnd++
			}
			var pb gfxgo.PathBuilder
			pb.MoveTo(gfxgo.Pt(physColX[c], rowY[r]))
			pb.LineTo(gfxgo.Pt(physColX[c], rowY[rEnd]))
			scene.AddPath(&ScenePath{Path: pb.Build(), Stroke: b.stroke, Matrix: effLocal, Opacity: 1})
			r = rEnd
		}
	}
	for _, d := range diags {
		var pb gfxgo.PathBuilder
		pb.MoveTo(d.p0)
		pb.LineTo(d.p1)
		scene.AddPath(&ScenePath{Path: pb.Build(), Stroke: d.stroke, Matrix: effLocal, Opacity: 1})
	}
	for _, tk := range textTasks {
		clipV := strings.EqualFold(tk.opts.vertOverflow, "clip") || strings.EqualFold(tk.opts.vertOverflow, "ellipsis")
		clipH := strings.EqualFold(tk.opts.horzOverflow, "clip")
		if clipV && clipH {
			var clipPB gfxgo.PathBuilder
			clipPB.AddRect(tk.rect)
			scene.PushClip(&SceneClip{Path: clipPB.Build(), Rule: gfxgo.FillNonZero, Matrix: effLocal})
		}
		pptxRenderTextBoxWithPreLayout(scene, fonts, tk.rect.Width(), tk.rect.Height(), tk.opts, tk.paragraphs, tk.cellMat, tk.globalMat, "", tableID, tk.row, tk.col, tk.pre)
		if clipV && clipH {
			scene.PopClip()
		}
	}
	scene.Tables = append(scene.Tables, semTable)
}

// pptxClonePathPtr 深拷贝可选矢量路径指针
// 入参: p 源矢量路径指针
// 返回: *gfxgo.Path 拷贝后的矢量路径指针
func pptxClonePathPtr(p *gfxgo.Path) *gfxgo.Path {
	if p == nil || p.Empty() {
		return nil
	}
	cp := *p
	return &cp
}

// pptxCloneBoolPtr 深拷贝可选布尔指针
// 入参: b 源布尔指针
// 返回: *bool 拷贝后的布尔指针
func pptxCloneBoolPtr(b *bool) *bool {
	if b == nil {
		return nil
	}
	v := *b
	return &v
}

// pptxCloneGuides 深拷贝辅助参考线切片
// 入参: src 源参考线切片
// 返回: []SlideGuide 拷贝后的参考线切片
func pptxCloneGuides(src []SlideGuide) []SlideGuide {
	if len(src) == 0 {
		return nil
	}
	dst := make([]SlideGuide, len(src))
	for i, g := range src {
		g.Color = cloneColorPtr(g.Color)
		dst[i] = g
	}
	return dst
}

// pptxCloneMediaPtr 深拷贝幻灯片音视频媒体资源指针
// 入参: m 源媒体资源指针
// 返回: *SlideMedia 拷贝后的媒体资源指针
func pptxCloneMediaPtr(m *SlideMedia) *SlideMedia {
	if m == nil {
		return nil
	}
	cp := &SlideMedia{
		Kind:             m.Kind,
		Data:             bytes.Clone(m.Data),
		Format:           m.Format,
		ExternalURI:      m.ExternalURI,
		PosterData:       bytes.Clone(m.PosterData),
		PosterFormat:     m.PosterFormat,
		AutoPlay:         m.AutoPlay,
		Loop:             m.Loop,
		Volume:           m.Volume,
		TrimStartMs:      m.TrimStartMs,
		TrimEndMs:        m.TrimEndMs,
		FadeInMs:         m.FadeInMs,
		FadeOutMs:        m.FadeOutMs,
		PlayAcrossSlides: m.PlayAcrossSlides,
		HideDuringShow:   m.HideDuringShow,
		FullScreen:       m.FullScreen,
	}
	if len(m.Bookmarks) > 0 {
		cp.Bookmarks = make([]SlideMediaBookmark, len(m.Bookmarks))
		copy(cp.Bookmarks, m.Bookmarks)
	}
	if len(m.Captions) > 0 {
		cp.Captions = make([]SlideMediaCaption, len(m.Captions))
		for i, c := range m.Captions {
			c.Data = bytes.Clone(c.Data)
			cp.Captions[i] = c
		}
	}
	if len(m.EndConds) > 0 {
		cp.EndConds = make([]SlideTimeCond, len(m.EndConds))
		copy(cp.EndConds, m.EndConds)
	}
	return cp
}

// pptxCloneActionPtr 深拷贝DrawingML超链接与动作配置指针
// 入参: a 源动作配置指针
// 返回: *SlideAction 拷贝后的动作配置指针
func pptxCloneActionPtr(a *SlideAction) *SlideAction {
	if a == nil {
		return nil
	}
	return &SlideAction{
		URI:         a.URI,
		Action:      a.Action,
		Tooltip:     a.Tooltip,
		TargetFrame: a.TargetFrame,
		SoundName:   a.SoundName,
		SoundData:   bytes.Clone(a.SoundData),
		SoundFormat: a.SoundFormat,
		Highlight:   pptxCloneBoolPtr(a.Highlight),
		EndSound:    a.EndSound,
		History:     pptxCloneBoolPtr(a.History),
	}
}

// pptxCloneMathFormulaPtr 深拷贝公开MathFormula数学公式模型指针
// 入参: m 源数学公式指针
// 返回: *MathFormula 拷贝后的数学公式指针
func pptxCloneMathFormulaPtr(m *MathFormula) *MathFormula {
	if m == nil {
		return nil
	}
	raw := bytes.Clone(m.RawXML)
	if len(raw) == 0 && m.node != nil {
		raw = marshalOMMLNode(m.node)
	}
	cp := &MathFormula{RawXML: raw}
	if len(raw) > 0 {
		cp.node = parseOMMLBytes(raw)
	}
	return cp
}

// pptxCloneDrawing3DScenePtr 深拷贝Drawing3DScene三维场景配置指针（含Backdrop基准面）
// 入参: s 源三维场景配置指针
// 返回: *Drawing3DScene 拷贝后的三维场景配置指针
func pptxCloneDrawing3DScenePtr(s *Drawing3DScene) *Drawing3DScene {
	if s == nil {
		return nil
	}
	cp := *s
	if s.Backdrop != nil {
		bd := *s.Backdrop
		cp.Backdrop = &bd
	}
	return &cp
}

// pptxCloneDrawing3DShapePtr 深拷贝Drawing3DShape三维形状配置指针
// 入参: s 源三维形状配置指针
// 返回: *Drawing3DShape 拷贝后的三维形状配置指针
func pptxCloneDrawing3DShapePtr(s *Drawing3DShape) *Drawing3DShape {
	if s == nil {
		return nil
	}
	cp := *s
	cp.ExtrusionColor = cloneColorPtr(s.ExtrusionColor)
	cp.ContourColor = cloneColorPtr(s.ContourColor)
	return &cp
}

// pptxCloneThemePublicPtr 深拷贝公开DrawingML共享Theme模型指针
// 入参: t 源公开Theme指针
// 返回: *Theme 拷贝后的公开Theme指针
func pptxCloneThemePublicPtr(t *Theme) *Theme {
	if t == nil {
		return nil
	}
	cp := *t
	cp.Fonts.Major.Scripts = pptxCloneStringMap(t.Fonts.Major.Scripts)
	cp.Fonts.Minor.Scripts = pptxCloneStringMap(t.Fonts.Minor.Scripts)
	if t.FormatScheme != nil {
		fs := &ThemeFormatScheme{Name: t.FormatScheme.Name}
		cloneFills := func(src []ThemeFillStyle) []ThemeFillStyle {
			if len(src) == 0 {
				return nil
			}
			out := make([]ThemeFillStyle, len(src))
			for i, f := range src {
				cf := f
				cf.Color = cloneColorPtr(f.Color)
				cf.BackgroundColor = cloneColorPtr(f.BackgroundColor)
				cf.GradScaled = pptxCloneBoolPtr(f.GradScaled)
				cf.RotateWithShape = pptxCloneBoolPtr(f.RotateWithShape)
				if len(f.GradStops) > 0 {
					cf.GradStops = append([]ThemeGradientStop(nil), f.GradStops...)
				}
				cf.RawXML = bytes.Clone(f.RawXML)
				out[i] = cf
			}
			return out
		}
		fs.FillStyles = cloneFills(t.FormatScheme.FillStyles)
		fs.BackgroundFillStyles = cloneFills(t.FormatScheme.BackgroundFillStyles)
		if len(t.FormatScheme.LineStyles) > 0 {
			fs.LineStyles = make([]ThemeLineStyle, len(t.FormatScheme.LineStyles))
			for i, ln := range t.FormatScheme.LineStyles {
				cl := ln
				if ln.Fill != nil {
					fl := cloneFills([]ThemeFillStyle{*ln.Fill})[0]
					cl.Fill = &fl
				}
				cl.RawXML = bytes.Clone(ln.RawXML)
				fs.LineStyles[i] = cl
			}
		}
		if len(t.FormatScheme.EffectStyles) > 0 {
			fs.EffectStyles = make([]ThemeEffectStyle, len(t.FormatScheme.EffectStyles))
			for i, es := range t.FormatScheme.EffectStyles {
				fs.EffectStyles[i] = ThemeEffectStyle{
					Effects: cloneSceneEffectsPtr(es.Effects),
					Scene3D: pptxCloneDrawing3DScenePtr(es.Scene3D),
					Shape3D: pptxCloneDrawing3DShapePtr(es.Shape3D),
					RawXML:  bytes.Clone(es.RawXML),
				}
			}
		}
		cp.FormatScheme = fs
	}
	if t.ObjectDefaults != nil {
		cloneOD := func(src *ThemeObjectDefault) *ThemeObjectDefault {
			if src == nil {
				return nil
			}
			return &ThemeObjectDefault{
				ShapePropsXML: bytes.Clone(src.ShapePropsXML),
				BodyPropsXML:  bytes.Clone(src.BodyPropsXML),
				ListStyleXML:  bytes.Clone(src.ListStyleXML),
				StyleRefXML:   bytes.Clone(src.StyleRefXML),
				RawXML:        bytes.Clone(src.RawXML),
			}
		}
		cp.ObjectDefaults = &ThemeObjectDefaults{
			Shape: cloneOD(t.ObjectDefaults.Shape),
			Line:  cloneOD(t.ObjectDefaults.Line),
			Text:  cloneOD(t.ObjectDefaults.Text),
		}
	}
	if len(t.ExtraColorSchemes) > 0 {
		cp.ExtraColorSchemes = make([]ThemeExtraColorScheme, len(t.ExtraColorSchemes))
		for i, es := range t.ExtraColorSchemes {
			cp.ExtraColorSchemes[i] = ThemeExtraColorScheme{
				Name:     es.Name,
				Colors:   es.Colors,
				ColorMap: pptxCloneStringMap(es.ColorMap),
			}
		}
	}
	cp.RawXML = bytes.Clone(t.RawXML)
	return &cp
}

// pptxCloneThemeVariants 深拷贝公开ThemeVariant切片
// 入参: src 源主题变体切片
// 返回: []ThemeVariant 拷贝后的主题变体切片
func pptxCloneThemeVariants(src []ThemeVariant) []ThemeVariant {
	if len(src) == 0 {
		return nil
	}
	out := make([]ThemeVariant, len(src))
	for i, v := range src {
		out[i] = ThemeVariant{
			Name:   v.Name,
			ID:     v.ID,
			Width:  v.Width,
			Height: v.Height,
			Theme:  pptxCloneThemePublicPtr(v.Theme),
			RawXML: bytes.Clone(v.RawXML),
		}
	}
	return out
}

// pptxCloneBgRefPtr 深拷贝<p:bgRef>背景引用配置指针
// 入参: ref 源背景引用指针
// 返回: *SlideBackgroundRef 拷贝后的背景引用指针
func pptxCloneBgRefPtr(ref *SlideBackgroundRef) *SlideBackgroundRef {
	if ref == nil {
		return nil
	}
	return &SlideBackgroundRef{
		Index:       ref.Index,
		Color:       cloneColorPtr(ref.Color),
		SchemeColor: ref.SchemeColor,
	}
}

// pptxCloneHFPtr 深拷贝页眉页脚显隐配置指针
// 入参: hf 源页眉页脚显隐配置指针
// 返回: *SlideHeaderFooter 拷贝后的页眉页脚显隐配置指针
func pptxCloneHFPtr(hf *SlideHeaderFooter) *SlideHeaderFooter {
	if hf == nil {
		return nil
	}
	return &SlideHeaderFooter{
		SlideNumber: pptxCloneBoolPtr(hf.SlideNumber),
		Footer:      pptxCloneBoolPtr(hf.Footer),
		DateTime:    pptxCloneBoolPtr(hf.DateTime),
		Header:      pptxCloneBoolPtr(hf.Header),
	}
}

// pptxCloneTextLevelStylePtr 深拷贝单个大纲层级文本样式指针
// 入参: ls 源大纲层级样式指针
// 返回: *SlideTextLevelStyle 拷贝后的大纲层级样式指针
func pptxCloneTextLevelStylePtr(ls *SlideTextLevelStyle) *SlideTextLevelStyle {
	if ls == nil {
		return nil
	}
	cp := *ls
	cp.BulletColor = cloneColorPtr(ls.BulletColor)
	cp.BulletImage = bytes.Clone(ls.BulletImage)
	if len(ls.TabStops) > 0 {
		cp.TabStops = append([]SlideTabStop(nil), ls.TabStops...)
	}
	cp.RTL = pptxCloneBoolPtr(ls.RTL)
	cp.Bold = pptxCloneBoolPtr(ls.Bold)
	cp.Italic = pptxCloneBoolPtr(ls.Italic)
	cp.Underline = pptxCloneBoolPtr(ls.Underline)
	cp.UnderlineColor = cloneColorPtr(ls.UnderlineColor)
	cp.Strikeout = pptxCloneBoolPtr(ls.Strikeout)
	cp.DoubleStrike = pptxCloneBoolPtr(ls.DoubleStrike)
	cp.Color = cloneColorPtr(ls.Color)
	cp.Stroke = cloneSceneStrokePtr(ls.Stroke)
	cp.Effects = cloneSceneEffectsPtr(ls.Effects)
	return &cp
}

// pptxCloneTextStylePtr 深拷贝母版文本样式链指针
// 入参: ts 源文本样式链指针
// 返回: *SlideTextStyle 拷贝后的文本样式链指针
func pptxCloneTextStylePtr(ts *SlideTextStyle) *SlideTextStyle {
	if ts == nil {
		return nil
	}
	cp := &SlideTextStyle{Default: pptxCloneTextLevelStylePtr(ts.Default)}
	for i := 0; i < 9; i++ {
		cp.Levels[i] = pptxCloneTextLevelStylePtr(ts.Levels[i])
	}
	return cp
}

// pptxCloneSlideLayoutPtr 深拷贝幻灯片版式模型指针
// 入参: ly 源版式指针
// 返回: *SlideLayout 拷贝后的版式指针
func pptxCloneSlideLayoutPtr(ly *SlideLayout) *SlideLayout {
	if ly == nil {
		return nil
	}
	cp := &SlideLayout{
		Name:                            ly.Name,
		MatchingName:                    ly.MatchingName,
		Type:                            ly.Type,
		Background:                      cloneScenePaintPtr(ly.Background),
		BackgroundRef:                   pptxCloneBgRefPtr(ly.BackgroundRef),
		ColorMapOverride:                pptxCloneStringMap(ly.ColorMapOverride),
		ResetColorMap:                   ly.ResetColorMap,
		ThemeOverride:                   pptxCloneThemePublicPtr(ly.ThemeOverride),
		ShowMasterShapes:                pptxCloneBoolPtr(ly.ShowMasterShapes),
		ShowMasterPlaceholderAnimations: pptxCloneBoolPtr(ly.ShowMasterPlaceholderAnimations),
		UserDrawn:                       pptxCloneBoolPtr(ly.UserDrawn),
		HeaderFooter:                    pptxCloneHFPtr(ly.HeaderFooter),
		Guides:                          pptxCloneGuides(ly.Guides),
		partPath:                        ly.partPath,
		themeOvrPath:                    ly.themeOvrPath,
		rawXML:                          bytes.Clone(ly.rawXML),
		extLstXML:                       bytes.Clone(ly.extLstXML),
		cSldExtLstXML:                   bytes.Clone(ly.cSldExtLstXML),
		extRels:                         append([]opcRel(nil), ly.extRels...),
		extParts:                        pptxCloneRawParts(ly.extParts),
		Transition:                      pptxCloneTransition(ly.Transition),
		Animations:                      pptxCloneAnimations(ly.Animations),
		TimingRoot:                      pptxCloneTimeNodePtr(ly.TimingRoot),
		BuildList:                       pptxCloneBuildList(ly.BuildList),
	}
	if len(ly.Placeholders) > 0 {
		cp.Placeholders = make([]*SlideElement, len(ly.Placeholders))
		for i, ph := range ly.Placeholders {
			cp.Placeholders[i] = pptxCloneElementPtr(ph)
		}
	}
	if len(ly.Elements) > 0 {
		cp.Elements = make([]SlideElement, len(ly.Elements))
		for i, el := range ly.Elements {
			cp.Elements[i] = pptxCloneElement(el)
		}
	}
	return cp
}

// pptxCloneSlideMasterPtr 深拷贝幻灯片母版模型指针
// 入参: m 源母版指针
// 返回: *SlideMaster 拷贝后的母版指针
func pptxCloneSlideMasterPtr(m *SlideMaster) *SlideMaster {
	if m == nil {
		return nil
	}
	cp := &SlideMaster{
		Name:          m.Name,
		Theme:         pptxCloneThemePublicPtr(m.Theme),
		ColorMap:      pptxCloneStringMap(m.ColorMap),
		Background:    cloneScenePaintPtr(m.Background),
		BackgroundRef: pptxCloneBgRefPtr(m.BackgroundRef),
		TitleStyle:    pptxCloneTextStylePtr(m.TitleStyle),
		BodyStyle:     pptxCloneTextStylePtr(m.BodyStyle),
		OtherStyle:    pptxCloneTextStylePtr(m.OtherStyle),
		HeaderFooter:  pptxCloneHFPtr(m.HeaderFooter),
		Guides:        pptxCloneGuides(m.Guides),
		partPath:      m.partPath,
		themePath:     m.themePath,
		rawXML:        bytes.Clone(m.rawXML),
		extLstXML:     bytes.Clone(m.extLstXML),
		cSldExtLstXML: bytes.Clone(m.cSldExtLstXML),
		extRels:       append([]opcRel(nil), m.extRels...),
		extParts:      pptxCloneRawParts(m.extParts),
		Transition:    pptxCloneTransition(m.Transition),
		Animations:    pptxCloneAnimations(m.Animations),
		TimingRoot:    pptxCloneTimeNodePtr(m.TimingRoot),
		BuildList:     pptxCloneBuildList(m.BuildList),
	}
	if len(m.Layouts) > 0 {
		cp.Layouts = make([]*SlideLayout, len(m.Layouts))
		for i, ly := range m.Layouts {
			cp.Layouts[i] = pptxCloneSlideLayoutPtr(ly)
		}
	}
	if len(m.Placeholders) > 0 {
		cp.Placeholders = make([]*SlideElement, len(m.Placeholders))
		for i, ph := range m.Placeholders {
			cp.Placeholders[i] = pptxCloneElementPtr(ph)
		}
	}
	if len(m.Elements) > 0 {
		cp.Elements = make([]SlideElement, len(m.Elements))
		for i, el := range m.Elements {
			cp.Elements[i] = pptxCloneElement(el)
		}
	}
	return cp
}

// pptxCloneNotesMasterPtr 深拷贝备注母版模型指针
// 入参: nm 源备注母版指针
// 返回: *SlideNotesMaster 拷贝后的备注母版指针
func pptxCloneNotesMasterPtr(nm *SlideNotesMaster) *SlideNotesMaster {
	if nm == nil {
		return nil
	}
	cp := &SlideNotesMaster{
		Theme:         pptxCloneThemePublicPtr(nm.Theme),
		ColorMap:      pptxCloneStringMap(nm.ColorMap),
		Background:    cloneScenePaintPtr(nm.Background),
		BackgroundRef: pptxCloneBgRefPtr(nm.BackgroundRef),
		HeaderFooter:  pptxCloneHFPtr(nm.HeaderFooter),
		NotesStyle:    pptxCloneTextStylePtr(nm.NotesStyle),
		partPath:      nm.partPath,
		themePath:     nm.themePath,
		rawXML:        bytes.Clone(nm.rawXML),
		extLstXML:     bytes.Clone(nm.extLstXML),
		cSldExtLstXML: bytes.Clone(nm.cSldExtLstXML),
		extRels:       append([]opcRel(nil), nm.extRels...),
		extParts:      pptxCloneRawParts(nm.extParts),
	}
	if len(nm.Placeholders) > 0 {
		cp.Placeholders = make([]*SlideElement, len(nm.Placeholders))
		for i, ph := range nm.Placeholders {
			cp.Placeholders[i] = pptxCloneElementPtr(ph)
		}
	}
	if len(nm.Elements) > 0 {
		cp.Elements = make([]SlideElement, len(nm.Elements))
		for i, el := range nm.Elements {
			cp.Elements[i] = pptxCloneElement(el)
		}
	}
	return cp
}

// pptxCloneHandoutMasterPtr 深拷贝讲义母版模型指针
// 入参: hm 源讲义母版指针
// 返回: *SlideHandoutMaster 拷贝后的讲义母版指针
func pptxCloneHandoutMasterPtr(hm *SlideHandoutMaster) *SlideHandoutMaster {
	if hm == nil {
		return nil
	}
	cp := &SlideHandoutMaster{
		Theme:         pptxCloneThemePublicPtr(hm.Theme),
		ColorMap:      pptxCloneStringMap(hm.ColorMap),
		Background:    cloneScenePaintPtr(hm.Background),
		BackgroundRef: pptxCloneBgRefPtr(hm.BackgroundRef),
		HeaderFooter:  pptxCloneHFPtr(hm.HeaderFooter),
		Order:         hm.Order,
		partPath:      hm.partPath,
		themePath:     hm.themePath,
		rawXML:        bytes.Clone(hm.rawXML),
		extLstXML:     bytes.Clone(hm.extLstXML),
		cSldExtLstXML: bytes.Clone(hm.cSldExtLstXML),
		extRels:       append([]opcRel(nil), hm.extRels...),
		extParts:      pptxCloneRawParts(hm.extParts),
	}
	if len(hm.Placeholders) > 0 {
		cp.Placeholders = make([]*SlideElement, len(hm.Placeholders))
		for i, ph := range hm.Placeholders {
			cp.Placeholders[i] = pptxCloneElementPtr(ph)
		}
	}
	if len(hm.Elements) > 0 {
		cp.Elements = make([]SlideElement, len(hm.Elements))
		for i, el := range hm.Elements {
			cp.Elements[i] = pptxCloneElement(el)
		}
	}
	return cp
}

// pptxClonePresPropsPtr 深拷贝放映属性配置指针
// 入参: pp 源放映属性指针
// 返回: *PresentationProperties 拷贝后的放映属性指针
func pptxClonePresPropsPtr(pp *PresentationProperties) *PresentationProperties {
	if pp == nil {
		return nil
	}
	cp := *pp
	cp.ShowNarration = pptxCloneBoolPtr(pp.ShowNarration)
	cp.ShowAnimation = pptxCloneBoolPtr(pp.ShowAnimation)
	cp.UseTimings = pptxCloneBoolPtr(pp.UseTimings)
	cp.PenColor = cloneColorPtr(pp.PenColor)
	if pp.CustomShowID != nil {
		v := *pp.CustomShowID
		cp.CustomShowID = &v
	}
	cp.FrameSlides = pptxCloneBoolPtr(pp.FrameSlides)
	cp.PrintHiddenSlides = pptxCloneBoolPtr(pp.PrintHiddenSlides)
	cp.ScaleToFitPaper = pptxCloneBoolPtr(pp.ScaleToFitPaper)
	return &cp
}

// pptxCloneViewPropsPtr 深拷贝视图属性配置指针
// 入参: vp 源视图属性指针
// 返回: *PresentationViewProperties 拷贝后的视图属性指针
func pptxCloneViewPropsPtr(vp *PresentationViewProperties) *PresentationViewProperties {
	if vp == nil {
		return nil
	}
	cp := *vp
	cp.ShowComments = pptxCloneBoolPtr(vp.ShowComments)
	cp.Guides = pptxCloneGuides(vp.Guides)
	cp.extLstXML = bytes.Clone(vp.extLstXML)
	return &cp
}

// pptxCloneTableStyleRefPtr 深拷贝表格样式主题fillRef或lnRef引用指针
// 入参: r 源引用指针
// 返回: *SlideTableStyleRefDef 拷贝后的引用指针
func pptxCloneTableStyleRefPtr(r *SlideTableStyleRefDef) *SlideTableStyleRefDef {
	if r == nil {
		return nil
	}
	return &SlideTableStyleRefDef{
		Index:       r.Index,
		Color:       cloneColorPtr(r.Color),
		SchemeColor: r.SchemeColor,
	}
}

// pptxCloneTableStyleBorderPtr 深拷贝自定义表样式边框定义指针
// 入参: b 源边框定义指针
// 返回: *SlideTableStyleBorderDef 拷贝后的边框定义指针
func pptxCloneTableStyleBorderPtr(b *SlideTableStyleBorderDef) *SlideTableStyleBorderDef {
	if b == nil {
		return nil
	}
	var cd []float64
	if len(b.CustomDash) > 0 {
		cd = append([]float64(nil), b.CustomDash...)
	}
	return &SlideTableStyleBorderDef{
		Color:      cloneColorPtr(b.Color),
		Paint:      cloneScenePaintPtr(b.Paint),
		Width:      b.Width,
		NoLine:     b.NoLine,
		Dash:       b.Dash,
		CustomDash: cd,
		Compound:   b.Compound,
		Cap:        b.Cap,
		Join:       b.Join,
		LineRef:    pptxCloneTableStyleRefPtr(b.LineRef),
	}
}

// pptxCloneTableStylePartPtr 深拷贝自定义表样式分区定义指针
// 入参: p 源分区定义指针
// 返回: *SlideTableStylePartDef 拷贝后的分区定义指针
func pptxCloneTableStylePartPtr(p *SlideTableStylePartDef) *SlideTableStylePartDef {
	if p == nil {
		return nil
	}
	return &SlideTableStylePartDef{
		Fill:         cloneColorPtr(p.Fill),
		FillPaint:    cloneScenePaintPtr(p.FillPaint),
		FillRef:      pptxCloneTableStyleRefPtr(p.FillRef),
		NoFill:       p.NoFill,
		Left:         pptxCloneTableStyleBorderPtr(p.Left),
		Right:        pptxCloneTableStyleBorderPtr(p.Right),
		Top:          pptxCloneTableStyleBorderPtr(p.Top),
		Bottom:       pptxCloneTableStyleBorderPtr(p.Bottom),
		InsideH:      pptxCloneTableStyleBorderPtr(p.InsideH),
		InsideV:      pptxCloneTableStyleBorderPtr(p.InsideV),
		DiagTLBR:     pptxCloneTableStyleBorderPtr(p.DiagTLBR),
		DiagBLTR:     pptxCloneTableStyleBorderPtr(p.DiagBLTR),
		Cell3D:       cloneTableCell3D(p.Cell3D),
		TextColor:    cloneColorPtr(p.TextColor),
		Bold:         pptxCloneBoolPtr(p.Bold),
		Italic:       pptxCloneBoolPtr(p.Italic),
		FontRef:      p.FontRef,
		FontLatin:    p.FontLatin,
		FontEastAsia: p.FontEastAsia,
		FontCS:       p.FontCS,
	}
}

// pptxCloneTableStyles 深拷贝自定义表格样式定义切片
// 入参: src 源自定义表格样式切片
// 返回: []SlideTableStyleDef 拷贝后的自定义表格样式切片
func pptxCloneTableStyles(src []SlideTableStyleDef) []SlideTableStyleDef {
	if len(src) == 0 {
		return nil
	}
	dst := make([]SlideTableStyleDef, len(src))
	for i, st := range src {
		dst[i] = SlideTableStyleDef{
			ID:              st.ID,
			Name:            st.Name,
			Background:      cloneColorPtr(st.Background),
			BackgroundPaint: cloneScenePaintPtr(st.BackgroundPaint),
			BackgroundRef:   pptxCloneTableStyleRefPtr(st.BackgroundRef),
			WholeTable:      pptxCloneTableStylePartPtr(st.WholeTable),
			FirstRow:        pptxCloneTableStylePartPtr(st.FirstRow),
			LastRow:         pptxCloneTableStylePartPtr(st.LastRow),
			FirstCol:        pptxCloneTableStylePartPtr(st.FirstCol),
			LastCol:         pptxCloneTableStylePartPtr(st.LastCol),
			Band1H:          pptxCloneTableStylePartPtr(st.Band1H),
			Band2H:          pptxCloneTableStylePartPtr(st.Band2H),
			Band1V:          pptxCloneTableStylePartPtr(st.Band1V),
			Band2V:          pptxCloneTableStylePartPtr(st.Band2V),
			NWCell:          pptxCloneTableStylePartPtr(st.NWCell),
			NECell:          pptxCloneTableStylePartPtr(st.NECell),
			SWCell:          pptxCloneTableStylePartPtr(st.SWCell),
			SECell:          pptxCloneTableStylePartPtr(st.SECell),
		}
	}
	return dst
}

// pptxCloneSections 深拷贝演示文稿分节定义切片
// 入参: src 源分节切片
// 返回: []SlideSection 拷贝后的分节切片
func pptxCloneSections(src []SlideSection) []SlideSection {
	if len(src) == 0 {
		return nil
	}
	dst := make([]SlideSection, len(src))
	for i, s := range src {
		dst[i] = SlideSection{
			ID:           s.ID,
			Name:         s.Name,
			SlideIndices: append([]int(nil), s.SlideIndices...),
		}
	}
	return dst
}

// pptxCloneCustomShows 深拷贝演示文稿自定义放映方案切片
// 入参: src 源自定义放映切片
// 返回: []PresentationCustomShow 拷贝后的自定义放映切片
func pptxCloneCustomShows(src []PresentationCustomShow) []PresentationCustomShow {
	if len(src) == 0 {
		return nil
	}
	dst := make([]PresentationCustomShow, len(src))
	for i, cs := range src {
		dst[i] = PresentationCustomShow{
			ID:           cs.ID,
			Name:         cs.Name,
			SlideIndices: append([]int(nil), cs.SlideIndices...),
		}
	}
	return dst
}

// pptxCloneTimeNodePtr 递归深拷贝完整嵌套时间节点树指针（带深度、总节点数上限与环路保护）
// 入参: n 源时间节点指针
// 返回: *SlideTimeNode 拷贝后的时间节点指针
func pptxCloneTimeNodePtr(n *SlideTimeNode) *SlideTimeNode {
	return pptxCloneTimeNodePtrWithLimits(n, pptxMaxTimingDepth, pptxMaxTimingNodes)
}

// pptxCloneTimeNodePtrWithLimits 按指定深度与节点上限递归深拷贝时间节点树（上限<=0表示不限，始终防环路）
// 入参: n 源时间节点指针, maxDepth 最大递归深度（<=0不限）, maxNodes 最大节点数（<=0不限）
// 返回: *SlideTimeNode 拷贝后的时间节点指针
func pptxCloneTimeNodePtrWithLimits(n *SlideTimeNode, maxDepth, maxNodes int) *SlideTimeNode {
	if n == nil {
		return nil
	}
	count := 0
	return pptxCloneTimeNodePtrLimited(n, 0, make(map[*SlideTimeNode]bool), &count, maxDepth, maxNodes)
}

// pptxCloneTimeNodePtrLimited 带深度上限、总节点预算与已访问祖先环路检测地深拷贝时间节点树
// 入参: n 源时间节点指针, depth 当前递归深度, visited 当前路径已访问节点集合, count 累计已克隆节点数指针, maxDepth 最大递归深度（<=0不限）, maxNodes 最大节点数（<=0不限）
// 返回: *SlideTimeNode 拷贝后的时间节点指针（超限或遇环时返回nil安全截断）
func pptxCloneTimeNodePtrLimited(n *SlideTimeNode, depth int, visited map[*SlideTimeNode]bool, count *int, maxDepth, maxNodes int) *SlideTimeNode {
	if n == nil || visited[n] || (maxDepth > 0 && depth >= maxDepth) || (maxNodes > 0 && *count >= maxNodes) {
		return nil
	}
	visited[n] = true
	*count++
	cp := *n
	cp.StartConds = nil
	cp.EndConds = nil
	cp.Children = nil
	if len(n.StartConds) > 0 {
		cp.StartConds = append([]SlideTimeCond(nil), n.StartConds...)
	}
	if len(n.EndConds) > 0 {
		cp.EndConds = append([]SlideTimeCond(nil), n.EndConds...)
	}
	if len(n.Children) > 0 {
		children := make([]*SlideTimeNode, 0, len(n.Children))
		for _, ch := range n.Children {
			if cloned := pptxCloneTimeNodePtrLimited(ch, depth+1, visited, count, maxDepth, maxNodes); cloned != nil {
				children = append(children, cloned)
			}
		}
		if len(children) > 0 {
			cp.Children = children
		}
	}
	delete(visited, n)
	return &cp
}

// pptxCloneBuildList 深拷贝<p:bldLst>构建条目切片
// 入参: src 源构建条目切片
// 返回: []SlideBuildEntry 拷贝后的构建条目切片
func pptxCloneBuildList(src []SlideBuildEntry) []SlideBuildEntry {
	if len(src) == 0 {
		return nil
	}
	dst := make([]SlideBuildEntry, len(src))
	for i, b := range src {
		cp := b
		cp.AnimateBackground = pptxCloneBoolPtr(b.AnimateBackground)
		dst[i] = cp
	}
	return dst
}

// pptxCloneStyleRefItemPtr 深拷贝单个<p:style>主题样式引用条目
// 入参: it 源样式引用条目指针
// 返回: *SlideStyleRefItem 拷贝后的条目指针
func pptxCloneStyleRefItemPtr(it *SlideStyleRefItem) *SlideStyleRefItem {
	if it == nil {
		return nil
	}
	cp := *it
	cp.Color = cloneColorPtr(it.Color)
	return &cp
}

// pptxCloneShapeStyleRefPtr 深拷贝形状<p:style>主题样式引用结构指针
// 入参: ref 源形状主题样式引用指针
// 返回: *SlideShapeStyleRef 拷贝后的引用指针
func pptxCloneShapeStyleRefPtr(ref *SlideShapeStyleRef) *SlideShapeStyleRef {
	if ref == nil {
		return nil
	}
	return &SlideShapeStyleRef{
		FillRef:   pptxCloneStyleRefItemPtr(ref.FillRef),
		LineRef:   pptxCloneStyleRefItemPtr(ref.LineRef),
		EffectRef: pptxCloneStyleRefItemPtr(ref.EffectRef),
		FontRef:   pptxCloneStyleRefItemPtr(ref.FontRef),
	}
}

// pptxCloneAnimations 深拷贝结构化对象动画切片
// 入参: src 源对象动画切片
// 返回: []SlideAnimation 拷贝后的对象动画切片
func pptxCloneAnimations(src []SlideAnimation) []SlideAnimation {
	if len(src) == 0 {
		return nil
	}
	dst := make([]SlideAnimation, len(src))
	for i, a := range src {
		cp := a
		cp.AnimateBackground = pptxCloneBoolPtr(a.AnimateBackground)
		if len(a.EndConds) > 0 {
			cp.EndConds = append([]SlideTimeCond(nil), a.EndConds...)
		}
		cp.SoundData = bytes.Clone(a.SoundData)
		cp.DimColor = cloneColorPtr(a.DimColor)
		cp.FromColor = cloneColorPtr(a.FromColor)
		cp.TargetColor = cloneColorPtr(a.TargetColor)
		if a.ByColor != nil {
			bc := *a.ByColor
			cp.ByColor = &bc
		}
		if a.SubTargetSeriesIndex != nil {
			v := *a.SubTargetSeriesIndex
			cp.SubTargetSeriesIndex = &v
		}
		if a.SubTargetCategoryIndex != nil {
			v := *a.SubTargetCategoryIndex
			cp.SubTargetCategoryIndex = &v
		}
		if len(a.Keyframes) > 0 {
			cp.Keyframes = append([]SlideAnimKeyframe(nil), a.Keyframes...)
		}
		if len(a.Tracks) > 0 {
			cp.Tracks = make([]SlideAnimTrack, len(a.Tracks))
			for ti, tr := range a.Tracks {
				cp.Tracks[ti] = SlideAnimTrack{
					AttrName:  tr.AttrName,
					CalcMode:  tr.CalcMode,
					ValueType: tr.ValueType,
				}
				if len(tr.Keyframes) > 0 {
					cp.Tracks[ti].Keyframes = append([]SlideAnimKeyframe(nil), tr.Keyframes...)
				}
			}
		}
		cp.rawParXML = bytes.Clone(a.rawParXML)
		dst[i] = cp
	}
	return dst
}

// pptxCloneRawParts 深拷贝元素附带的自包含OPC部件映射表
// 入参: src 源部件映射表
// 返回: map[string]OPCPart 拷贝后的部件映射表
func pptxCloneRawParts(src map[string]OPCPart) map[string]OPCPart {
	if len(src) == 0 {
		return nil
	}
	dst := make(map[string]OPCPart, len(src))
	for k, v := range src {
		dst[k] = OPCPart{
			Path:        v.Path,
			ContentType: v.ContentType,
			Data:        bytes.Clone(v.Data),
		}
	}
	return dst
}

// pptxCloneProtectionPtr 深拷贝修改保护口令哈希配置指针
// 入参: p 源修改保护配置指针
// 返回: *PresentationProtection 拷贝后的修改保护配置指针
func pptxCloneProtectionPtr(p *PresentationProtection) *PresentationProtection {
	if p == nil {
		return nil
	}
	return &PresentationProtection{
		Password: bytes.Clone(p.Password),
		Hash: ProtectionHash{
			Algorithm: p.Hash.Algorithm,
			Salt:      bytes.Clone(p.Hash.Salt),
			Hash:      bytes.Clone(p.Hash.Hash),
			SpinCount: p.Hash.SpinCount,
			LegacyXOR: p.Hash.LegacyXOR,
		},
	}
}

// pptxCloneParagraphs 深拷贝段落切片
// 入参: src 源富文本段落切片
// 返回: []SlideParagraph 拷贝后的段落切片
func pptxCloneParagraphs(src []SlideParagraph) []SlideParagraph {
	if len(src) == 0 {
		return nil
	}
	dst := make([]SlideParagraph, len(src))
	for i, p := range src {
		dst[i] = p
		dst[i].BulletColor = cloneColorPtr(p.BulletColor)
		dst[i].BulletBold = pptxCloneBoolPtr(p.BulletBold)
		dst[i].BulletItalic = pptxCloneBoolPtr(p.BulletItalic)
		dst[i].EastAsianLineBreak = pptxCloneBoolPtr(p.EastAsianLineBreak)
		if len(p.BulletImage) > 0 {
			dst[i].BulletImage = make([]byte, len(p.BulletImage))
			copy(dst[i].BulletImage, p.BulletImage)
		}
		if len(p.TabStops) > 0 {
			dst[i].TabStops = make([]SlideTabStop, len(p.TabStops))
			copy(dst[i].TabStops, p.TabStops)
		}
		if len(p.Runs) > 0 {
			dst[i].Runs = make([]SlideRun, len(p.Runs))
			for j, r := range p.Runs {
				cr := r
				cr.UnderlineColor = cloneColorPtr(r.UnderlineColor)
				cr.UnderlineStroke = cloneSceneStrokePtr(r.UnderlineStroke)
				cr.UnderlineFill = cloneScenePaintPtr(r.UnderlineFill)
				cr.RTL = pptxCloneBoolPtr(r.RTL)
				cr.Fill = cloneScenePaintPtr(r.Fill)
				cr.Stroke = cloneSceneStrokePtr(r.Stroke)
				cr.Highlight = cloneColorPtr(r.Highlight)
				cr.Effects = cloneSceneEffectsPtr(r.Effects)
				cr.OpenType = cloneOpenTypeFeaturesPtr(r.OpenType)
				cr.Action = pptxCloneActionPtr(r.Action)
				cr.HoverAction = pptxCloneActionPtr(r.HoverAction)
				cr.Math = pptxCloneMathFormulaPtr(r.Math)
				dst[i].Runs[j] = cr
			}
		}
	}
	return dst
}

// pptxCloneTable 深拷贝幻灯片原生表格结构
// 入参: src 源表格模型指针
// 返回: *SlideTable 拷贝后的表格模型指针
func pptxCloneTable(src *SlideTable) *SlideTable {
	if src == nil {
		return nil
	}
	dst := &SlideTable{
		StyleID:     src.StyleID,
		FirstRow:    src.FirstRow,
		LastRow:     src.LastRow,
		FirstCol:    src.FirstCol,
		LastCol:     src.LastCol,
		BandRow:     src.BandRow,
		BandCol:     src.BandCol,
		BandRowSize: src.BandRowSize,
		BandColSize: src.BandColSize,
		RTL:         src.RTL,
		Background:  cloneScenePaintPtr(src.Background),
		Effects:     cloneSceneEffectsPtr(src.Effects),
	}
	if src.InlineStyle != nil {
		cl := pptxCloneTableStyles([]SlideTableStyleDef{*src.InlineStyle})
		if len(cl) == 1 {
			dst.InlineStyle = &cl[0]
		}
	}
	if len(src.ColWidths) > 0 {
		dst.ColWidths = make([]float64, len(src.ColWidths))
		copy(dst.ColWidths, src.ColWidths)
	}
	if len(src.RowHeights) > 0 {
		dst.RowHeights = make([]float64, len(src.RowHeights))
		copy(dst.RowHeights, src.RowHeights)
	}
	if len(src.Rows) > 0 {
		dst.Rows = make([][]SlideTableCell, len(src.Rows))
		for r, row := range src.Rows {
			dst.Rows[r] = make([]SlideTableCell, len(row))
			for c, cell := range row {
				cp := cell
				cp.Paragraphs = pptxCloneParagraphs(cell.Paragraphs)
				cp.Fill = cloneColorPtr(cell.Fill)
				cp.FillPaint = cloneScenePaintPtr(cell.FillPaint)
				cp.fillFromStyleSnap = cloneScenePaintPtr(cell.fillFromStyleSnap)
				cp.fillSnap = cloneColorPtr(cell.fillSnap)
				cp.fillPaintSnap = cloneScenePaintPtr(cell.fillPaintSnap)
				for b := 0; b < 4; b++ {
					cp.Borders[b] = cloneSceneStrokePtr(cell.Borders[b])
					cp.borderFromStyleSnap[b] = cloneSceneStrokePtr(cell.borderFromStyleSnap[b])
				}
				cp.DiagTLBR = cloneSceneStrokePtr(cell.DiagTLBR)
				cp.DiagBLTR = cloneSceneStrokePtr(cell.DiagBLTR)
				cp.Cell3D = cloneTableCell3D(cell.Cell3D)
				cp.TextWrap = pptxCloneBoolPtr(cell.TextWrap)
				dst.Rows[r][c] = cp
			}
		}
	}
	return dst
}

// pptxCloneComment 深拷贝单条幻灯片批注及其嵌套回复切片
// 入参: src 源批注模型
// 返回: SlideComment 拷贝后的批注模型
func pptxCloneComment(src SlideComment) SlideComment {
	dst := src
	dst.Paragraphs = pptxCloneParagraphs(src.Paragraphs)
	dst.rawAnchorXML = bytes.Clone(src.rawAnchorXML)
	if len(src.Mentions) > 0 {
		dst.Mentions = append([]SlideCommentMention(nil), src.Mentions...)
	}
	if len(src.Replies) > 0 {
		dst.Replies = make([]SlideComment, len(src.Replies))
		for i, rep := range src.Replies {
			dst.Replies[i] = pptxCloneComment(rep)
		}
	}
	return dst
}

// pptxCloneComments 深拷贝幻灯片批注切片
// 入参: src 源批注切片
// 返回: []SlideComment 拷贝后的批注切片
func pptxCloneComments(src []SlideComment) []SlideComment {
	if len(src) == 0 {
		return nil
	}
	dst := make([]SlideComment, len(src))
	for i, c := range src {
		dst[i] = pptxCloneComment(c)
	}
	return dst
}

// pptxCloneTransition 深拷贝幻灯片切换效果配置指针
// 入参: src 源切换效果配置指针
// 返回: *SlideTransition 拷贝后的切换效果配置指针
func pptxCloneTransition(src *SlideTransition) *SlideTransition {
	if src == nil {
		return nil
	}
	cp := *src
	cp.AdvanceClick = pptxCloneBoolPtr(src.AdvanceClick)
	cp.ThroughBlack = pptxCloneBoolPtr(src.ThroughBlack)
	cp.PrismIsContent = pptxCloneBoolPtr(src.PrismIsContent)
	cp.SoundData = bytes.Clone(src.SoundData)
	cp.RawXML = bytes.Clone(src.RawXML)
	return &cp
}

// pptxCloneElement 递归深拷贝幻灯片元素结构
// 入参: src 源幻灯片元素模型
// 返回: SlideElement 拷贝后的幻灯片元素模型
func pptxCloneElement(src SlideElement) SlideElement {
	dst := src
	dst.GroupChildBounds = pptxCloneRectPtr(src.GroupChildBounds)
	dst.TextWrap = pptxCloneBoolPtr(src.TextWrap)
	dst.TextSpaceFirstLastParagraph = pptxCloneBoolPtr(src.TextSpaceFirstLastParagraph)
	if src.TextFlatZ != nil {
		z := *src.TextFlatZ
		dst.TextFlatZ = &z
	}
	dst.extLstXML = bytes.Clone(src.extLstXML)
	dst.Fill = cloneScenePaintPtr(src.Fill)
	dst.Stroke = cloneSceneStrokePtr(src.Stroke)
	dst.Effects = cloneSceneEffectsPtr(src.Effects)
	dst.Scene3D = pptxCloneDrawing3DScenePtr(src.Scene3D)
	dst.Shape3D = pptxCloneDrawing3DShapePtr(src.Shape3D)
	dst.StyleRef = pptxCloneShapeStyleRefPtr(src.StyleRef)
	dst.TextScene3D = pptxCloneDrawing3DScenePtr(src.TextScene3D)
	dst.TextShape3D = pptxCloneDrawing3DShapePtr(src.TextShape3D)
	dst.Action = pptxCloneActionPtr(src.Action)
	dst.HoverAction = pptxCloneActionPtr(src.HoverAction)
	dst.CustomPath = pptxClonePathPtr(src.CustomPath)
	dst.CustomGeometry = pptxCloneCustomGeometry(src.CustomGeometry)
	dst.ListStyle = pptxCloneTextStylePtr(src.ListStyle)
	dst.ImageEffects = cloneSceneImageEffectsPtr(src.ImageEffects)
	if len(src.AdjustValues) > 0 {
		dst.AdjustValues = make(map[string]float64, len(src.AdjustValues))
		for k, v := range src.AdjustValues {
			dst.AdjustValues[k] = v
		}
	}
	if len(src.TextWarpAdjusts) > 0 {
		dst.TextWarpAdjusts = make(map[string]float64, len(src.TextWarpAdjusts))
		for k, v := range src.TextWarpAdjusts {
			dst.TextWarpAdjusts[k] = v
		}
	}
	dst.Paragraphs = pptxCloneParagraphs(src.Paragraphs)
	dst.ImageData = bytes.Clone(src.ImageData)
	dst.SVGData = bytes.Clone(src.SVGData)
	dst.FallbackImageData = bytes.Clone(src.FallbackImageData)
	dst.RawGraphicXML = bytes.Clone(src.RawGraphicXML)
	if len(src.rawRels) > 0 {
		dst.rawRels = append([]opcRel(nil), src.rawRels...)
	}
	dst.rawParts = pptxCloneRawParts(src.rawParts)
	if len(src.oleFallbackElems) > 0 {
		dst.oleFallbackElems = append([]SceneElement(nil), src.oleFallbackElems...)
	}
	dst.Table = pptxCloneTable(src.Table)
	dst.Chart = cloneChartPtr(src.Chart)
	dst.SmartArt = cloneSmartArtParts(src.SmartArt)
	dst.Media = pptxCloneMediaPtr(src.Media)
	if len(src.Children) > 0 {
		dst.Children = make([]SlideElement, len(src.Children))
		for i, ch := range src.Children {
			dst.Children[i] = pptxCloneElement(ch)
		}
	}
	return dst
}

// pptxCloneElementPtr 递归深拷贝幻灯片元素指针
// 入参: src 源幻灯片元素指针
// 返回: *SlideElement 拷贝后的幻灯片元素指针
func pptxCloneElementPtr(src *SlideElement) *SlideElement {
	if src == nil {
		return nil
	}
	cp := pptxCloneElement(*src)
	return &cp
}

// pptxCloneSlide 深拷贝单张幻灯片结构
// 入参: src 源幻灯片模型
// 返回: Slide 拷贝后的幻灯片模型
func pptxCloneSlide(src Slide) Slide {
	dst := src
	dst.ShowMasterShapes = pptxCloneBoolPtr(src.ShowMasterShapes)
	dst.ShowMasterPlaceholderAnimations = pptxCloneBoolPtr(src.ShowMasterPlaceholderAnimations)
	dst.HeaderFooter = pptxCloneHFPtr(src.HeaderFooter)
	dst.ColorMapOverride = pptxCloneStringMap(src.ColorMapOverride)
	dst.ThemeOverride = pptxCloneThemePublicPtr(src.ThemeOverride)
	dst.Guides = pptxCloneGuides(src.Guides)
	dst.extLstXML = bytes.Clone(src.extLstXML)
	dst.cSldExtLstXML = bytes.Clone(src.cSldExtLstXML)
	if len(src.extRels) > 0 {
		dst.extRels = append([]opcRel(nil), src.extRels...)
	}
	dst.extParts = pptxCloneRawParts(src.extParts)
	dst.NotesParagraphs = pptxCloneParagraphs(src.NotesParagraphs)
	if len(src.NotesElements) > 0 {
		dst.NotesElements = make([]*SlideElement, len(src.NotesElements))
		for i, nel := range src.NotesElements {
			dst.NotesElements[i] = pptxCloneElementPtr(nel)
		}
	}
	dst.NotesBackground = cloneScenePaintPtr(src.NotesBackground)
	dst.NotesShowMasterShapes = pptxCloneBoolPtr(src.NotesShowMasterShapes)
	dst.NotesColorMapOverride = pptxCloneStringMap(src.NotesColorMapOverride)
	dst.Comments = pptxCloneComments(src.Comments)
	dst.Transition = pptxCloneTransition(src.Transition)
	dst.Animations = pptxCloneAnimations(src.Animations)
	dst.TimingRoot = pptxCloneTimeNodePtr(src.TimingRoot)
	dst.BuildList = pptxCloneBuildList(src.BuildList)
	dst.TimingRawXML = bytes.Clone(src.TimingRawXML)
	dst.ControlsXML = bytes.Clone(src.ControlsXML)
	if len(src.timingRels) > 0 {
		dst.timingRels = append([]opcRel(nil), src.timingRels...)
	}
	dst.timingParts = pptxCloneRawParts(src.timingParts)
	if len(src.controlsRels) > 0 {
		dst.controlsRels = append([]opcRel(nil), src.controlsRels...)
	}
	dst.controlsParts = pptxCloneRawParts(src.controlsParts)
	if len(src.controlsSubRels) > 0 {
		dst.controlsSubRels = make(map[string][]opcRel, len(src.controlsSubRels))
		for k, v := range src.controlsSubRels {
			dst.controlsSubRels[normalizeOPCPartName(k)] = append([]opcRel(nil), v...)
		}
	}
	dst.rootNS = pptxCloneStringMap(src.rootNS)
	dst.notesRawXML = bytes.Clone(src.notesRawXML)
	if len(src.notesRawRels) > 0 {
		dst.notesRawRels = append([]opcRel(nil), src.notesRawRels...)
	}
	dst.notesRawParts = pptxCloneRawParts(src.notesRawParts)
	dst.Background = cloneScenePaintPtr(src.Background)
	dst.BackgroundRef = pptxCloneBgRefPtr(src.BackgroundRef)
	dst.BackgroundEffects = cloneSceneEffectsPtr(src.BackgroundEffects)
	dst.BackgroundImage = bytes.Clone(src.BackgroundImage)
	if len(src.Elements) > 0 {
		dst.Elements = make([]*SlideElement, len(src.Elements))
		for i, el := range src.Elements {
			dst.Elements[i] = pptxCloneElementPtr(el)
		}
	}
	return dst
}

// pptxCloneSlidePtr 深拷贝单张幻灯片指针
// 入参: src 源幻灯片指针
// 返回: *Slide 拷贝后的幻灯片指针
func pptxCloneSlidePtr(src *Slide) *Slide {
	if src == nil {
		return nil
	}
	cp := pptxCloneSlide(*src)
	return &cp
}

// pptxCloneSlidePtrWithTimingLimits 按指定时间轴限额深拷贝单张幻灯片指针（用于保留放开ContainerLimits后的巨型时间轴）
// 入参: src 源幻灯片指针, maxDepth 时间轴最大深度（<=0不限）, maxNodes 时间轴最大节点数（<=0不限）
// 返回: *Slide 拷贝后的幻灯片指针
func pptxCloneSlidePtrWithTimingLimits(src *Slide, maxDepth, maxNodes int) *Slide {
	if src == nil {
		return nil
	}
	cp := pptxCloneSlide(*src)
	if maxDepth <= 0 || maxNodes <= 0 {
		cp.TimingRoot = pptxCloneTimeNodePtrWithLimits(src.TimingRoot, maxDepth, maxNodes)
	}
	return &cp
}

// pptxCustomGeometryToPublic 将内部dmlCustomGeom转换为公开*SlideCustomGeometry结构以支持导引公式完整往返
// 入参: cg 内部自定义几何指针
// 返回: *SlideCustomGeometry 公开自定义几何指针，输入为nil返回nil
func pptxCustomGeometryToPublic(cg *dmlCustomGeom) *SlideCustomGeometry {
	if cg == nil {
		return nil
	}
	out := &SlideCustomGeometry{}
	if len(cg.AvLst) > 0 {
		out.AdjustValues = make([]SlideGeometryGuide, len(cg.AvLst))
		for i, g := range cg.AvLst {
			out.AdjustValues[i] = SlideGeometryGuide{Name: g.Name, Formula: g.Formula}
		}
	}
	if len(cg.GdLst) > 0 {
		out.Guides = make([]SlideGeometryGuide, len(cg.GdLst))
		for i, g := range cg.GdLst {
			out.Guides[i] = SlideGeometryGuide{Name: g.Name, Formula: g.Formula}
		}
	}
	if len(cg.AhLst) > 0 {
		out.AdjustHandles = make([]SlideGeometryAdjustHandle, len(cg.AhLst))
		for i, h := range cg.AhLst {
			out.AdjustHandles[i] = SlideGeometryAdjustHandle{
				Kind:          h.Kind,
				PosX:          h.PosX,
				PosY:          h.PosY,
				GuideRefX:     h.GdRefX,
				MinX:          h.MinX,
				MaxX:          h.MaxX,
				GuideRefY:     h.GdRefY,
				MinY:          h.MinY,
				MaxY:          h.MaxY,
				GuideRefR:     h.GdRefR,
				MinR:          h.MinR,
				MaxR:          h.MaxR,
				GuideRefAngle: h.GdRefAng,
				MinAngle:      h.MinAng,
				MaxAngle:      h.MaxAng,
			}
		}
	}
	if len(cg.CxnLst) > 0 {
		out.ConnectionSites = make([]SlideGeometryConnectionSite, len(cg.CxnLst))
		for i, c := range cg.CxnLst {
			out.ConnectionSites[i] = SlideGeometryConnectionSite{Angle: c.Ang, PosX: c.PosX, PosY: c.PosY}
		}
	}
	if cg.TextRect.Has {
		out.TextRect = &SlideGeometryTextRect{Left: cg.TextRect.L, Top: cg.TextRect.T, Right: cg.TextRect.R, Bottom: cg.TextRect.B}
	}
	if len(cg.Paths) > 0 {
		out.Paths = make([]SlideCustomGeometryPath, len(cg.Paths))
		for i, p := range cg.Paths {
			cp := SlideCustomGeometryPath{Width: p.W, Height: p.H, Fill: p.Fill, Stroke: p.Stroke, ExtrusionOK: p.ExtrusionOK}
			if len(p.Cmds) > 0 {
				cp.Commands = make([]SlideCustomGeometryCmd, 0, len(p.Cmds))
				for _, cmd := range p.Cmds {
					switch cmd.Kind {
					case dmlCmdMoveTo:
						cp.Commands = append(cp.Commands, SlideCustomGeometryCmd{Kind: "moveTo", Points: [][2]string{cmd.Pts[0]}})
					case dmlCmdLnTo:
						cp.Commands = append(cp.Commands, SlideCustomGeometryCmd{Kind: "lnTo", Points: [][2]string{cmd.Pts[0]}})
					case dmlCmdCubicBezTo:
						cp.Commands = append(cp.Commands, SlideCustomGeometryCmd{Kind: "cubicBezTo", Points: [][2]string{cmd.Pts[0], cmd.Pts[1], cmd.Pts[2]}})
					case dmlCmdQuadBezTo:
						cp.Commands = append(cp.Commands, SlideCustomGeometryCmd{Kind: "quadBezTo", Points: [][2]string{cmd.Pts[0], cmd.Pts[1]}})
					case dmlCmdArcTo:
						cp.Commands = append(cp.Commands, SlideCustomGeometryCmd{Kind: "arcTo", WR: cmd.WR, HR: cmd.HR, StartAngle: cmd.StAng, SwingAngle: cmd.SwAng})
					case dmlCmdClose:
						cp.Commands = append(cp.Commands, SlideCustomGeometryCmd{Kind: "close"})
					}
				}
			}
			out.Paths[i] = cp
		}
	}
	return out
}

// pptxCustomGeometryFromPublic 将公开*SlideCustomGeometry结构转换为内部*dmlCustomGeom供导引公式求值渲染
// 入参: cg 公开自定义几何指针
// 返回: *dmlCustomGeom 内部自定义几何指针，输入为nil返回nil
func pptxCustomGeometryFromPublic(cg *SlideCustomGeometry) *dmlCustomGeom {
	if cg == nil {
		return nil
	}
	out := &dmlCustomGeom{}
	if len(cg.AdjustValues) > 0 {
		out.AvLst = make([]dmlGeomGuide, len(cg.AdjustValues))
		for i, g := range cg.AdjustValues {
			out.AvLst[i] = dmlGeomGuide{Name: g.Name, Formula: g.Formula}
		}
	}
	if len(cg.Guides) > 0 {
		out.GdLst = make([]dmlGeomGuide, len(cg.Guides))
		for i, g := range cg.Guides {
			out.GdLst[i] = dmlGeomGuide{Name: g.Name, Formula: g.Formula}
		}
	}
	if len(cg.AdjustHandles) > 0 {
		out.AhLst = make([]dmlGeomAdjustHandle, len(cg.AdjustHandles))
		for i, h := range cg.AdjustHandles {
			out.AhLst[i] = dmlGeomAdjustHandle{
				Kind:     h.Kind,
				PosX:     h.PosX,
				PosY:     h.PosY,
				GdRefX:   h.GuideRefX,
				MinX:     h.MinX,
				MaxX:     h.MaxX,
				GdRefY:   h.GuideRefY,
				MinY:     h.MinY,
				MaxY:     h.MaxY,
				GdRefR:   h.GuideRefR,
				MinR:     h.MinR,
				MaxR:     h.MaxR,
				GdRefAng: h.GuideRefAngle,
				MinAng:   h.MinAngle,
				MaxAng:   h.MaxAngle,
			}
		}
	}
	if len(cg.ConnectionSites) > 0 {
		out.CxnLst = make([]dmlGeomConnectionSite, len(cg.ConnectionSites))
		for i, c := range cg.ConnectionSites {
			out.CxnLst[i] = dmlGeomConnectionSite{Ang: c.Angle, PosX: c.PosX, PosY: c.PosY}
		}
	}
	if cg.TextRect != nil {
		out.TextRect = dmlGeomRect{Has: true, L: cg.TextRect.Left, T: cg.TextRect.Top, R: cg.TextRect.Right, B: cg.TextRect.Bottom}
	}
	if len(cg.Paths) > 0 {
		out.Paths = make([]dmlGeomPath, len(cg.Paths))
		for i, p := range cg.Paths {
			dp := dmlGeomPath{W: p.Width, H: p.Height, Fill: p.Fill, Stroke: p.Stroke, ExtrusionOK: p.ExtrusionOK}
			if len(p.Commands) > 0 {
				dp.Cmds = make([]dmlGeomCmd, 0, len(p.Commands))
				for _, cmd := range p.Commands {
					var dc dmlGeomCmd
					switch strings.ToLower(strings.TrimSpace(cmd.Kind)) {
					case "moveto":
						dc.Kind = dmlCmdMoveTo
						if len(cmd.Points) > 0 {
							dc.Pts[0] = cmd.Points[0]
						}
					case "lnto", "lineto":
						dc.Kind = dmlCmdLnTo
						if len(cmd.Points) > 0 {
							dc.Pts[0] = cmd.Points[0]
						}
					case "cubicbezto":
						dc.Kind = dmlCmdCubicBezTo
						for k := 0; k < 3 && k < len(cmd.Points); k++ {
							dc.Pts[k] = cmd.Points[k]
						}
					case "quadbezto":
						dc.Kind = dmlCmdQuadBezTo
						for k := 0; k < 2 && k < len(cmd.Points); k++ {
							dc.Pts[k] = cmd.Points[k]
						}
					case "arcto":
						dc.Kind = dmlCmdArcTo
						dc.WR, dc.HR, dc.StAng, dc.SwAng = cmd.WR, cmd.HR, cmd.StartAngle, cmd.SwingAngle
					case "close":
						dc.Kind = dmlCmdClose
					default:
						continue
					}
					dp.Cmds = append(dp.Cmds, dc)
				}
			}
			out.Paths[i] = dp
		}
	}
	return out
}

// pptxCloneCustomGeometry 深拷贝公开*SlideCustomGeometry自定义几何结构指针
// 入参: src 源自定义几何指针
// 返回: *SlideCustomGeometry 深拷贝后的自定义几何指针
func pptxCloneCustomGeometry(src *SlideCustomGeometry) *SlideCustomGeometry {
	if src == nil {
		return nil
	}
	dst := &SlideCustomGeometry{}
	if len(src.AdjustValues) > 0 {
		dst.AdjustValues = append([]SlideGeometryGuide(nil), src.AdjustValues...)
	}
	if len(src.Guides) > 0 {
		dst.Guides = append([]SlideGeometryGuide(nil), src.Guides...)
	}
	if len(src.AdjustHandles) > 0 {
		dst.AdjustHandles = append([]SlideGeometryAdjustHandle(nil), src.AdjustHandles...)
	}
	if len(src.ConnectionSites) > 0 {
		dst.ConnectionSites = append([]SlideGeometryConnectionSite(nil), src.ConnectionSites...)
	}
	if src.TextRect != nil {
		tr := *src.TextRect
		dst.TextRect = &tr
	}
	if len(src.Paths) > 0 {
		dst.Paths = make([]SlideCustomGeometryPath, len(src.Paths))
		for i, p := range src.Paths {
			cp := p
			if len(p.Commands) > 0 {
				cp.Commands = make([]SlideCustomGeometryCmd, len(p.Commands))
				for j, c := range p.Commands {
					cc := c
					if len(c.Points) > 0 {
						cc.Points = append([][2]string(nil), c.Points...)
					}
					cp.Commands[j] = cc
				}
			}
			dst.Paths[i] = cp
		}
	}
	return dst
}

// pptxRemapPaintBounds 将渐变或图片画刷从其记录的参考包围盒精确重映射到目标矩形
// 入参: p 原场景画刷, dst 目标包围盒(pt)
// 返回: ScenePaint 重映射后的场景画刷
func pptxRemapPaintBounds(p ScenePaint, dst gfxgo.Rect) ScenePaint {
	if dst.Empty() {
		return p
	}
	switch p.Kind {
	case ScenePaintLinear, ScenePaintRadial:
		if p.Bounds.Width() > 1e-6 && p.Bounds.Height() > 1e-6 {
			sx := dst.Width() / p.Bounds.Width()
			sy := dst.Height() / p.Bounds.Height()
			p.Start = gfxgo.Pt(dst.Min.X+(p.Start.X-p.Bounds.Min.X)*sx, dst.Min.Y+(p.Start.Y-p.Bounds.Min.Y)*sy)
			p.End = gfxgo.Pt(dst.Min.X+(p.End.X-p.Bounds.Min.X)*sx, dst.Min.Y+(p.End.Y-p.Bounds.Min.Y)*sy)
			if p.Kind == ScenePaintRadial {
				p.Radius *= math.Max(sx, sy)
				p.StartRadius *= math.Max(sx, sy)
			}
		}
		p.Bounds = dst
	case ScenePaintPathGradient, ScenePaintImage:
		p.Bounds = dst
	}
	return p
}

// pptxRenderTableCell3DBevel 绘制表格单元格<a:cell3D>立体倒角高光与暗面斜面内边框
// 入参: scene 目标页面场景, rect 单元格局部矩形(pt), c3 单元格三维倒角配置, baseFill 单元格基础填充色指针, mat 单元格变换矩阵
func pptxRenderTableCell3DBevel(scene *PageScene, rect gfxgo.Rect, c3 *SlideTableCell3DDef, baseFill *gfxgo.Color, mat gfxgo.Matrix) {
	if scene == nil || c3 == nil || rect.Width() < 3 || rect.Height() < 3 {
		return
	}
	bw := c3.BevelWidth
	if bw <= 0 {
		bw = 2.5
	}
	bh := c3.BevelHeight
	if bh <= 0 {
		bh = bw
	}
	maxSide := math.Min(rect.Width(), rect.Height()) * 0.25
	dx := math.Min(bw, maxSide)
	dy := math.Min(bh, maxSide)
	if dx < 0.5 {
		dx = 0.5
	}
	if dy < 0.5 {
		dy = 0.5
	}
	light := gfxgo.Color{R: 1, G: 1, B: 1, A: 0.42}
	dark := gfxgo.Color{R: 0, G: 0, B: 0, A: 0.34}
	if baseFill != nil && colorLuminance(*baseFill) > 0.85 {
		light = gfxgo.Color{R: 1, G: 1, B: 1, A: 0.65}
		dark = gfxgo.Color{R: 0.15, G: 0.18, B: 0.24, A: 0.32}
	}
	dir := strings.ToLower(strings.TrimSpace(c3.LightDir))
	topClr, leftClr, botClr, rightClr := light, light, dark, dark
	switch dir {
	case "b", "bl":
		topClr, leftClr, botClr, rightClr = dark, light, light, dark
	case "br":
		topClr, leftClr, botClr, rightClr = dark, dark, light, light
	case "tr", "r":
		topClr, leftClr, botClr, rightClr = light, dark, dark, light
	}
	x0, y0, x1, y1 := rect.Min.X, rect.Min.Y, rect.Max.X, rect.Max.Y
	addQuad := func(p0, p1, p2, p3 gfxgo.Point, clr gfxgo.Color) {
		var pb gfxgo.PathBuilder
		pb.MoveTo(p0)
		pb.LineTo(p1)
		pb.LineTo(p2)
		pb.LineTo(p3)
		pb.Close()
		scene.AddPath(&ScenePath{Path: pb.Build(), Fill: SolidScenePaint(clr), FillRule: gfxgo.FillNonZero, Matrix: mat, Opacity: 1})
	}
	addQuad(gfxgo.Pt(x0, y0), gfxgo.Pt(x1, y0), gfxgo.Pt(x1-dx, y0+dy), gfxgo.Pt(x0+dx, y0+dy), topClr)
	addQuad(gfxgo.Pt(x0, y0), gfxgo.Pt(x0+dx, y0+dy), gfxgo.Pt(x0+dx, y1-dy), gfxgo.Pt(x0, y1), leftClr)
	addQuad(gfxgo.Pt(x0+dx, y1-dy), gfxgo.Pt(x1-dx, y1-dy), gfxgo.Pt(x1, y1), gfxgo.Pt(x0, y1), botClr)
	addQuad(gfxgo.Pt(x1-dx, y0+dy), gfxgo.Pt(x1, y0), gfxgo.Pt(x1, y1), gfxgo.Pt(x1-dx, y1-dy), rightClr)
}

// pptxFillToScenePaint 按完整ECMA-376规范将DrawingML填充求值为ScenePaint（含scaled="1"角度仿射、gradFill/@flip、tileRect扩散与路径渐变参数）
// 入参: fill DrawingML填充样式, gradFlip 渐变flip属性(none/x/y/xy), bounds 局部包围盒(pt), theme 文档主题数据, clrMap 颜色映射表, phColor 占位符基准色
// 返回: ScenePaint 求值后的场景画刷
func pptxFillToScenePaint(fill dmlFill, gradFlip string, bounds gfxgo.Rect, theme *themeData, clrMap map[string]string, phColor *gfxgo.Color) ScenePaint {
	if fill.Kind != dmlFillLinearGrad && fill.Kind != dmlFillPathGrad {
		return dmlFillToScenePaint(fill, bounds, theme, clrMap, phColor)
	}
	applyRotFlag := func(p ScenePaint) ScenePaint {
		if fill.HasRotWithShape && p.Kind != ScenePaintNone && p.Kind != ScenePaintSolid {
			rw := fill.RotWithShape
			p.RotateWithShape = &rw
		}
		return p
	}
	stops := resolveDMLGradStops(fill.GradStops, theme, clrMap, phColor)
	if len(stops) == 0 {
		return ScenePaint{Kind: ScenePaintNone}
	}
	if len(stops) == 1 {
		return SolidScenePaint(stops[0].Color)
	}
	hasTileRect := fill.TileRect.L != 0 || fill.TileRect.T != 0 || fill.TileRect.R != 0 || fill.TileRect.B != 0
	flipMode := strings.ToLower(strings.TrimSpace(gradFlip))
	if flipMode == "" {
		flipMode = strings.ToLower(strings.TrimSpace(fill.GradFlip))
	}
	gb := bounds
	if hasTileRect {
		bw, bh := bounds.Width(), bounds.Height()
		x0 := bounds.Min.X + bw*fill.TileRect.L
		y0 := bounds.Min.Y + bh*fill.TileRect.T
		x1 := bounds.Max.X - bw*fill.TileRect.R
		y1 := bounds.Max.Y - bh*fill.TileRect.B
		if x1 > x0 && y1 > y0 {
			gb = gfxgo.Rect{Min: gfxgo.Pt(x0, y0), Max: gfxgo.Pt(x1, y1)}
		}
	}
	if fill.Kind == dmlFillLinearGrad {
		w, h := gb.Width(), gb.Height()
		if w <= 0 {
			w = 1
		}
		if h <= 0 {
			h = 1
		}
		cx, cy := gb.Center().X, gb.Center().Y
		rad := fill.GradAngle * math.Pi / 180.0
		dx, dy := math.Cos(rad), math.Sin(rad)
		if !fill.HasGradScaled || fill.GradScaled {
			sx, sy := dx/w, dy/h
			norm := math.Hypot(sx, sy)
			if norm > 1e-9 {
				dx, dy = sx/norm, sy/norm
			}
		}
		halfLen := 0.5 * (math.Abs(w*dx) + math.Abs(h*dy))
		if halfLen <= 1e-6 {
			halfLen = 0.5
		}
		p0 := gfxgo.Pt(cx-dx*halfLen, cy-dy*halfLen)
		p1 := gfxgo.Pt(cx+dx*halfLen, cy+dy*halfLen)
		p := LinearScenePaint(p0, p1, stops)
		p.Bounds = bounds
		if hasTileRect {
			p.TileRect = gb
		}
		switch flipMode {
		case "x", "y", "xy":
			p.GradFlip = flipMode
			p.Spread = gfxgo.SpreadReflect
			if !hasTileRect {
				p.End = gfxgo.Pt(cx, cy)
			}
		default:
			if hasTileRect {
				p.Spread = gfxgo.SpreadRepeat
			}
		}
		return applyRotFlag(p)
	}
	ft := fill.FillToRect
	if fill.PathType == "rect" || fill.PathType == "shape" {
		p := PathGradientScenePaint(bounds, [4]float64{ft.L, ft.T, ft.R, ft.B}, fill.PathType, stops)
		if hasTileRect {
			p.TileRect = gb
			p.Spread = gfxgo.SpreadRepeat
		}
		if flipMode == "x" || flipMode == "y" || flipMode == "xy" {
			p.GradFlip = flipMode
			p.Spread = gfxgo.SpreadReflect
		}
		return applyRotFlag(p)
	}
	w, h := gb.Width(), gb.Height()
	cx, cy := gb.Center().X, gb.Center().Y
	if ft.L != 0 || ft.T != 0 || ft.R != 0 || ft.B != 0 {
		fx := clamp01(0.5 * (ft.L + (1.0 - ft.R)))
		fy := clamp01(0.5 * (ft.T + (1.0 - ft.B)))
		cx = gb.Min.X + w*fx
		cy = gb.Min.Y + h*fy
	}
	center := gfxgo.Pt(cx, cy)
	r := math.Max(
		math.Max(center.Dist(gb.Min), center.Dist(gb.Max)),
		math.Max(center.Dist(gfxgo.Pt(gb.Max.X, gb.Min.Y)), center.Dist(gfxgo.Pt(gb.Min.X, gb.Max.Y))),
	)
	if r <= 1e-6 {
		r = 1
	}
	p := RadialScenePaint(center, r, stops)
	p.Bounds = bounds
	p.FillToRect = [4]float64{ft.L, ft.T, ft.R, ft.B}
	p.PathType = fill.PathType
	if p.PathType == "" {
		p.PathType = "circle"
	}
	if hasTileRect {
		p.TileRect = gb
		p.Spread = gfxgo.SpreadRepeat
	}
	if flipMode == "x" || flipMode == "y" || flipMode == "xy" {
		p.GradFlip = flipMode
		p.Spread = gfxgo.SpreadReflect
	}
	return applyRotFlag(p)
}

// pptxSamplePathSegments 将gfxgo.Path采样为用于轮廓距离场计算的折线段列表
// 入参: p 目标矢量路径
// 返回: [][4]float64 折线段切片（每项为x0,y0,x1,y1）
func pptxSamplePathSegments(p gfxgo.Path) [][4]float64 {
	var segs [][4]float64
	var cur, start gfxgo.Point
	hasCur := false
	addSeg := func(a, b gfxgo.Point) {
		if math.Hypot(b.X-a.X, b.Y-a.Y) > 1e-5 {
			segs = append(segs, [4]float64{a.X, a.Y, b.X, b.Y})
		}
	}
	for seg := range p.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			cur = seg.P0
			start = seg.P0
			hasCur = true
		case gfxgo.VerbLine:
			if hasCur {
				addSeg(cur, seg.P0)
			}
			cur = seg.P0
			hasCur = true
		case gfxgo.VerbQuad:
			p0, p1, p2 := cur, seg.P0, seg.P1
			prev := p0
			for i := 1; i <= 8; i++ {
				t := float64(i) / 8.0
				u := 1.0 - t
				q := gfxgo.Pt(u*u*p0.X+2*u*t*p1.X+t*t*p2.X, u*u*p0.Y+2*u*t*p1.Y+t*t*p2.Y)
				addSeg(prev, q)
				prev = q
			}
			cur = p2
		case gfxgo.VerbCubic:
			p0, p1, p2, p3 := cur, seg.P0, seg.P1, seg.P2
			prev := p0
			for i := 1; i <= 12; i++ {
				t := float64(i) / 12.0
				u := 1.0 - t
				q := gfxgo.Pt(
					u*u*u*p0.X+3*u*u*t*p1.X+3*u*t*t*p2.X+t*t*t*p3.X,
					u*u*u*p0.Y+3*u*u*t*p1.Y+3*u*t*t*p2.Y+t*t*t*p3.Y,
				)
				addSeg(prev, q)
				prev = q
			}
			cur = p3
		case gfxgo.VerbConic:
			p0, p1, p2 := cur, seg.P0, seg.P1
			w := seg.Weight
			if !isFiniteFloat(w) || w <= 0 {
				addSeg(p0, p2)
			} else {
				prev := p0
				for i := 1; i <= 12; i++ {
					t := float64(i) / 12.0
					u := 1.0 - t
					b0 := u * u
					b1 := 2.0 * u * t * w
					b2 := t * t
					den := b0 + b1 + b2
					q := gfxgo.Pt((b0*p0.X+b1*p1.X+b2*p2.X)/den, (b0*p0.Y+b1*p1.Y+b2*p2.Y)/den)
					addSeg(prev, q)
					prev = q
				}
			}
			cur = p2
			hasCur = true
		case gfxgo.VerbClose:
			if hasCur {
				addSeg(cur, start)
				cur = start
			}
		}
	}
	return segs
}

// pptxPointSegDistSq 计算二维点到线段的最短欧氏距离平方
// 入参: px/py 点坐标, x0/y0/x1/y1 线段端点坐标
// 返回: float64 距离平方值
func pptxPointSegDistSq(px, py, x0, y0, x1, y1 float64) float64 {
	dx, dy := x1-x0, y1-y0
	l2 := dx*dx + dy*dy
	if l2 <= 1e-12 {
		ex, ey := px-x0, py-y0
		return ex*ex + ey*ey
	}
	t := ((px-x0)*dx + (py-y0)*dy) / l2
	if t < 0 {
		t = 0
	} else if t > 1 {
		t = 1
	}
	cx := x0 + t*dx
	cy := y0 + t*dy
	ex, ey := px-cx, py-cy
	return ex*ex + ey*ey
}

// pptxResolveShapePaintForRender 将需要非正圆椭圆拉伸、中心纯色区或轮廓距离场的渐变转换为高精度ScenePaintImage
// 入参: p 原始场景画刷, bounds 形状局部包围盒(pt), shapePath 形状矢量轮廓路径指针（可为nil）
// 返回: ScenePaint 供光栅与SVG渲染引擎直接消费的最终场景画刷
func pptxResolveShapePaintForRender(p ScenePaint, bounds gfxgo.Rect, shapePath *gfxgo.Path) ScenePaint {
	if len(p.Stops) < 2 || bounds.Width() <= 1e-3 || bounds.Height() <= 1e-3 {
		return p
	}
	isCircleEllipse := p.Kind == ScenePaintRadial && (p.PathType == "circle" || p.PathType == "")
	isShapePathGrad := p.Kind == ScenePaintPathGradient && p.PathType == "shape" && shapePath != nil && !shapePath.Empty()
	ft := p.FillToRect
	hasFillBox := ft != [4]float64{} && ((1.0-ft[0]-ft[2]) > 0.01 || (1.0-ft[1]-ft[3]) > 0.01)
	isNonSquare := math.Abs(bounds.Width()-bounds.Height()) > math.Max(bounds.Width(), bounds.Height())*0.02
	if isCircleEllipse && !isNonSquare && !hasFillBox {
		return p
	}
	if !isCircleEllipse && !isShapePathGrad {
		return p
	}
	stops := make([]SceneGradientStop, len(p.Stops))
	copy(stops, p.Stops)
	sort.SliceStable(stops, func(i, j int) bool {
		return stops[i].Offset < stops[j].Offset
	})
	const maxDim = 96
	w, h := bounds.Width(), bounds.Height()
	imgW, imgH := maxDim, maxDim
	if w > h {
		imgH = max(int(math.Round(float64(maxDim)*h/w)), 16)
	} else if h > w {
		imgW = max(int(math.Round(float64(maxDim)*w/h)), 16)
	}
	l, t, r, b := ft[0], ft[1], ft[2], ft[3]
	if l == 0 && t == 0 && r == 0 && b == 0 {
		l, t, r, b = 0.5, 0.5, 0.5, 0.5
	}
	fx0 := bounds.Min.X + w*l
	fy0 := bounds.Min.Y + h*t
	fx1 := bounds.Max.X - w*r
	fy1 := bounds.Max.Y - h*b
	if fx0 > fx1 {
		fx0, fx1 = fx1, fx0
	}
	if fy0 > fy1 {
		fy0, fy1 = fy1, fy0
	}
	var segs [][4]float64
	if isShapePathGrad {
		segs = pptxSamplePathSegments(*shapePath)
		if len(segs) == 0 {
			return p
		}
	}
	rxLeft := math.Max(fx0-bounds.Min.X, 1e-6)
	rxRight := math.Max(bounds.Max.X-fx1, 1e-6)
	ryTop := math.Max(fy0-bounds.Min.Y, 1e-6)
	ryBot := math.Max(bounds.Max.Y-fy1, 1e-6)
	img := image.NewNRGBA(image.Rect(0, 0, imgW, imgH))
	for py := 0; py < imgH; py++ {
		wy := bounds.Min.Y + (float64(py)+0.5)/float64(imgH)*h
		for px := 0; px < imgW; px++ {
			wx := bounds.Min.X + (float64(px)+0.5)/float64(imgW)*w
			var dist float64
			if isShapePathGrad {
				cdx := 0.0
				if wx < fx0 {
					cdx = fx0 - wx
				} else if wx > fx1 {
					cdx = wx - fx1
				}
				cdy := 0.0
				if wy < fy0 {
					cdy = fy0 - wy
				} else if wy > fy1 {
					cdy = wy - fy1
				}
				dCenter := math.Hypot(cdx, cdy)
				if dCenter <= 1e-6 {
					dist = 0
				} else {
					minD2 := math.MaxFloat64
					for _, sg := range segs {
						if d2 := pptxPointSegDistSq(wx, wy, sg[0], sg[1], sg[2], sg[3]); d2 < minD2 {
							minD2 = d2
						}
					}
					dEdge := math.Sqrt(minD2)
					dist = clamp01(dCenter / (dCenter + dEdge))
				}
			} else {
				nx := 0.0
				if wx < fx0 {
					nx = (fx0 - wx) / rxLeft
				} else if wx > fx1 {
					nx = (wx - fx1) / rxRight
				}
				ny := 0.0
				if wy < fy0 {
					ny = (fy0 - wy) / ryTop
				} else if wy > fy1 {
					ny = (wy - fy1) / ryBot
				}
				dist = math.Hypot(nx, ny) / math.Sqrt2
				if p.Spread == gfxgo.SpreadReflect && dist > 1 {
					m := math.Mod(dist, 2.0)
					if m > 1 {
						dist = 2.0 - m
					} else {
						dist = m
					}
				} else {
					dist = clamp01(dist)
				}
			}
			c := sampleSceneStops(stops, dist)
			img.SetNRGBA(px, py, color.NRGBA{
				R: uint8(math.Round(clamp01(float64(c.R)) * 255.0)),
				G: uint8(math.Round(clamp01(float64(c.G)) * 255.0)),
				B: uint8(math.Round(clamp01(float64(c.B)) * 255.0)),
				A: uint8(math.Round(clamp01(float64(c.A)) * 255.0)),
			})
		}
	}
	var buf bytes.Buffer
	if err := png.Encode(&buf, img); err != nil || buf.Len() == 0 {
		return p
	}
	out := ImageScenePaint(buf.Bytes(), "png", bounds)
	out.RotateWithShape = p.RotateWithShape
	return out
}

// pptxRenderMediaPlaceholder 为缺少封面预览图的音频或视频媒体元素绘制标准矢量占位卡片与图标
// 入参: scene 目标页面场景, localBounds 媒体元素局部包围盒(pt), mat 局部变换矩阵, media 媒体配置指针, eff 视觉效果指针
func pptxRenderMediaPlaceholder(scene *PageScene, localBounds gfxgo.Rect, mat gfxgo.Matrix, media *SlideMedia, eff *SceneEffects) {
	if scene == nil || localBounds.Width() <= 0 || localBounds.Height() <= 0 {
		return
	}
	w, h := localBounds.Width(), localBounds.Height()
	isAudio := media != nil && strings.EqualFold(media.Kind, "audio")
	bgClr := rgb8Color(0x1E, 0x29, 0x3B)
	borderClr := rgb8Color(0x47, 0x55, 0x69)
	fgClr := rgb8Color(0xF8, 0xFA, 0xFC)
	if isAudio {
		bgClr = rgb8Color(0xF1, 0xF5, 0xF9)
		borderClr = rgb8Color(0x94, 0xA3, 0xB8)
		fgClr = rgb8Color(0x1E, 0x29, 0x3B)
	}
	rad := math.Min(math.Min(w, h)*0.12, 8.0)
	var bgPB gfxgo.PathBuilder
	bgPB.AddRoundRect(localBounds, rad, rad)
	scene.AddPath(&ScenePath{
		Path:     bgPB.Build(),
		Fill:     SolidScenePaint(bgClr),
		FillRule: gfxgo.FillNonZero,
		Stroke:   &SceneStroke{Paint: SolidScenePaint(borderClr), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound},
		Matrix:   mat,
		Opacity:  1,
		Effects:  eff,
	})
	cx, cy := w*0.5, h*0.5
	sz := math.Min(w, h) * 0.42
	if sz < 6 {
		sz = math.Min(w, h) * 0.6
	}
	if isAudio {
		var spkPB gfxgo.PathBuilder
		spkPB.MoveTo(gfxgo.Pt(cx-sz*0.45, cy-sz*0.18))
		spkPB.LineTo(gfxgo.Pt(cx-sz*0.18, cy-sz*0.18))
		spkPB.LineTo(gfxgo.Pt(cx+sz*0.12, cy-sz*0.42))
		spkPB.LineTo(gfxgo.Pt(cx+sz*0.12, cy+sz*0.42))
		spkPB.LineTo(gfxgo.Pt(cx-sz*0.18, cy+sz*0.18))
		spkPB.LineTo(gfxgo.Pt(cx-sz*0.45, cy+sz*0.18))
		spkPB.Close()
		scene.AddPath(&ScenePath{Path: spkPB.Build(), Fill: SolidScenePaint(fgClr), FillRule: gfxgo.FillNonZero, Matrix: mat, Opacity: 1})
		waveStroke := &SceneStroke{Paint: SolidScenePaint(fgClr), Width: math.Max(sz*0.09, 1.0), Cap: gfxgo.CapRound, Join: gfxgo.JoinRound}
		for _, scale := range []float64{0.26, 0.44} {
			r := sz * scale
			var wPB gfxgo.PathBuilder
			for step := 0; step <= 10; step++ {
				ang := -math.Pi/3.0 + (2.0*math.Pi/3.0)*float64(step)/10.0
				pt := gfxgo.Pt(cx+sz*0.14+r*math.Cos(ang), cy+r*math.Sin(ang))
				if step == 0 {
					wPB.MoveTo(pt)
				} else {
					wPB.LineTo(pt)
				}
			}
			scene.AddPath(&ScenePath{Path: wPB.Build(), Stroke: waveStroke, Matrix: mat, Opacity: 1})
		}
		return
	}
	var ringPB gfxgo.PathBuilder
	ringPB.AddCircle(gfxgo.Pt(cx, cy), sz*0.5)
	scene.AddPath(&ScenePath{
		Path:     ringPB.Build(),
		Fill:     SolidScenePaint(gfxgo.Color{R: 1, G: 1, B: 1, A: 0.16}),
		FillRule: gfxgo.FillNonZero,
		Stroke:   &SceneStroke{Paint: SolidScenePaint(fgClr), Width: math.Max(sz*0.07, 1.0)},
		Matrix:   mat,
		Opacity:  1,
	})
	var triPB gfxgo.PathBuilder
	triPB.MoveTo(gfxgo.Pt(cx-sz*0.15, cy-sz*0.24))
	triPB.LineTo(gfxgo.Pt(cx+sz*0.26, cy))
	triPB.LineTo(gfxgo.Pt(cx-sz*0.15, cy+sz*0.24))
	triPB.Close()
	scene.AddPath(&ScenePath{Path: triPB.Build(), Fill: SolidScenePaint(fgClr), FillRule: gfxgo.FillNonZero, Matrix: mat, Opacity: 1})
}

// pptxExactPartPath 返回OPC源包中保留原始大小写的规范部件路径
// 入参: pkg 源OPC容器包, partPath 目标部件路径
// 返回: string 保留源包大小写的规范路径
func pptxExactPartPath(pkg *opcPackage, partPath string) string {
	cleaned := cleanOPCPartPath(partPath)
	if pkg == nil || cleaned == "" {
		return cleaned
	}
	if f, ok := pkg.files[normalizeOPCPartName(cleaned)]; ok {
		if orig := cleanOPCPartPath(f.Name); orig != "" {
			return orig
		}
	}
	return cleaned
}

// pptxCloneRectPtr 深拷贝可选矩形指针
// 入参: r 源矩形指针
// 返回: *gfxgo.Rect 拷贝后的矩形指针
func pptxCloneRectPtr(r *gfxgo.Rect) *gfxgo.Rect {
	if r == nil {
		return nil
	}
	cp := *r
	return &cp
}

// pptxCloneStringMap 深拷贝字符串映射表
// 入参: src 源字符串映射表
// 返回: map[string]string 拷贝后的映射表
func pptxCloneStringMap(src map[string]string) map[string]string {
	if len(src) == 0 {
		return nil
	}
	dst := make(map[string]string, len(src))
	for k, v := range src {
		dst[k] = v
	}
	return dst
}

// pptxThemeWithClrMap 按当前幻灯片颜色映射表重映射主题色槽位副本以供公共Chart模型解析消费
// 入参: th 原始主题数据指针, clrMap 当前幻灯片有效颜色映射表
// 返回: *themeData 应用颜色映射后的主题数据副本
func pptxThemeWithClrMap(th *themeData, clrMap map[string]string) *themeData {
	if len(clrMap) == 0 {
		return th
	}
	base := th
	if base == nil {
		base = builtinDefaultTheme
	}
	cp := *base
	colors := make(map[string]gfxgo.Color, len(base.Colors)+4)
	for k, v := range base.Colors {
		colors[k] = v
	}
	for srcSlot, dstSlot := range clrMap {
		if dstSlot == "" {
			continue
		}
		c, ok := base.Colors[dstSlot]
		if !ok {
			if alias, aok := dmlDefaultSchemeAlias[dstSlot]; aok {
				c, ok = base.Colors[alias]
			}
		}
		if !ok {
			continue
		}
		colors[srcSlot] = c
		if alias, aok := dmlDefaultSchemeAlias[srcSlot]; aok {
			colors[alias] = c
		}
	}
	cp.Colors = colors
	return &cp
}

// pptxResolveRawPHType 解析原始元素的有效占位符类型（涵盖省略type但通过phIdx继承到的类型）
// 入参: el 待解析的原始元素指针, master 所属母版数据, layout 所属版式数据
// 返回: string 解析后的有效占位符类型，非占位符返回空串
func pptxResolveRawPHType(el *pptxRawElement, master *pptxMaster, layout *pptxLayout) string {
	if el == nil || !el.hasPH {
		return ""
	}
	if el.phType != "" {
		return el.phType
	}
	var layoutPH *pptxRawElement
	if layout != nil {
		layoutPH, _ = pptxMatchPlaceholderTier(layout.placeholders, el.phType, el.phIdx)
		if layoutPH != nil && layoutPH.phType != "" {
			return layoutPH.phType
		}
	}
	if master != nil {
		matchIdx := el.phIdx
		if matchIdx == "" && layoutPH != nil {
			matchIdx = layoutPH.phIdx
		}
		if masterPH, _ := pptxMatchPlaceholderTier(master.placeholders, "", matchIdx); masterPH != nil && masterPH.phType != "" {
			return masterPH.phType
		}
	}
	return "obj"
}

// pptxCollectHFPlaceholders 递归收集元素树中出现的页眉页脚日期页码占位符类型（含靠phIdx继承类型的占位符）
// 入参: elems 原始元素切片, master 所属母版数据, layout 所属版式数据, requireVisible 是否要求具备可见内容, out 输出类型集合
func pptxCollectHFPlaceholders(elems []*pptxRawElement, master *pptxMaster, layout *pptxLayout, requireVisible bool, out map[string]bool) {
	pptxCollectHFPlaceholdersDepth(elems, master, layout, requireVisible, out, 0)
}

// pptxCollectHFPlaceholdersDepth 带深度保护递归收集元素树中出现的页眉页脚日期页码占位符类型
// 入参: elems 原始元素切片, master 所属母版数据, layout 所属版式数据, requireVisible 是否要求具备可见内容, out 输出类型集合, depth 当前递归深度
func pptxCollectHFPlaceholdersDepth(elems []*pptxRawElement, master *pptxMaster, layout *pptxLayout, requireVisible bool, out map[string]bool, depth int) {
	if depth >= pptxMaxGroupDepth {
		return
	}
	for _, el := range elems {
		if el == nil || el.hidden {
			continue
		}
		if el.hasPH {
			pt := pptxResolveRawPHType(el, master, layout)
			if pptxIsHFPlaceholder(pt) && (!requireVisible || pptxHasVisibleRawContent(el)) {
				out[pt] = true
			}
		}
		if len(el.children) > 0 {
			pptxCollectHFPlaceholdersDepth(el.children, master, layout, requireVisible, out, depth+1)
		}
	}
}

// pptxFilterDecorElement 递归过滤母版或版式中的占位符（含组合内嵌套占位符）并按HF显隐与覆写规则筛选装饰元素
// 入参: el 待筛选的母版或版式元素, master 所属母版数据, layout 所属版式数据, effHF 合并后的页眉页脚可见性, slideOverriddenHF 幻灯片已覆写HF集合, layoutHasHF 版式已提供HF集合, isMaster 是否来自母版
// 返回: *pptxRawElement 保留的装饰元素（组合经裁剪时返回浅拷贝），应过滤时返回nil
func pptxFilterDecorElement(el *pptxRawElement, master *pptxMaster, layout *pptxLayout, effHF pptxHFVisibility, slideOverriddenHF, layoutHasHF map[string]bool, isMaster bool) *pptxRawElement {
	if el == nil || el.hidden {
		return nil
	}
	if el.hasPH {
		lyRef := layout
		if isMaster {
			lyRef = nil
		}
		pt := pptxResolveRawPHType(el, master, lyRef)
		if !pptxIsHFPlaceholder(pt) || !pptxHFAllowed(effHF, pt) || slideOverriddenHF[pt] || (isMaster && layoutHasHF[pt]) || !pptxHasVisibleRawContent(el) {
			return nil
		}
		return el
	}
	if el.kind == "group" && len(el.children) > 0 {
		kept := make([]*pptxRawElement, 0, len(el.children))
		changed := false
		for _, ch := range el.children {
			fch := pptxFilterDecorElement(ch, master, layout, effHF, slideOverriddenHF, layoutHasHF, isMaster)
			if fch == nil {
				changed = true
				continue
			}
			if fch != ch {
				changed = true
			}
			kept = append(kept, fch)
		}
		if len(kept) == 0 {
			return nil
		}
		if !changed {
			return el
		}
		cp := *el
		cp.children = kept
		return &cp
	}
	return el
}

// pptxMapTransformByGroupScale 将父组合子坐标系非等比缩放传播至子元素等效目标锚框并保持文字与描边不被拉伸
// 入参: xf 子元素原始变换属性, gm 父组合缩放映射参数
// 返回: dmlTransform 映射至父组合等比局部空间的等效变换, float64 沿子元素局部X轴缩放倍率, float64 沿子元素局部Y轴缩放倍率
func pptxMapTransformByGroupScale(xf dmlTransform, gm pptxGroupScaleMap) (dmlTransform, float64, float64) {
	if !gm.active {
		return xf, 1.0, 1.0
	}
	out := xf
	cx := (xf.X + xf.W*0.5 - gm.chX) * gm.sx
	cy := (xf.Y + xf.H*0.5 - gm.chY) * gm.sy
	kx := gm.sx
	ky := gm.sy
	if math.Abs(xf.Rot) > 1e-6 && math.Abs(gm.sx-gm.sy) > 1e-6 {
		rad := xf.Rot * math.Pi / 180.0
		cosR := math.Cos(rad)
		sinR := math.Sin(rad)
		kx = math.Hypot(gm.sx*cosR, gm.sy*sinR)
		ky = math.Hypot(gm.sx*sinR, gm.sy*cosR)
		out.Rot = mod360(math.Atan2(gm.sy*sinR, gm.sx*cosR) * 180.0 / math.Pi)
	}
	out.W = xf.W * kx
	out.H = xf.H * ky
	out.X = cx - out.W*0.5
	out.Y = cy - out.H*0.5
	return out, kx, ky
}

// pptxGroupScaledMatrix 计算组合缩放下子元素或子组合的精确变换矩阵（斜角旋转遇非等比缩放时保留完整切变仿射矩阵防几何畸变）
// 入参: xf 子元素原始变换属性, gm 父组合缩放映射参数
// 返回: dmlTransform 用于几何构造的变换, gfxgo.Matrix 局部到父组空间的精确仿射矩阵, float64 X缩放倍率, float64 Y缩放倍率, bool 是否含非正交切变
func pptxGroupScaledMatrix(xf dmlTransform, gm pptxGroupScaleMap) (dmlTransform, gfxgo.Matrix, float64, float64, bool) {
	if gm.active && math.Abs(gm.sx-gm.sy) > 1e-6 && math.Abs(math.Sin(2.0*xf.Rot*math.Pi/180.0)) > 1e-5 {
		cx := (xf.X + xf.W*0.5 - gm.chX) * gm.sx
		cy := (xf.Y + xf.H*0.5 - gm.chY) * gm.sy
		mat := gfxgo.Translate(cx, cy).Mul(gfxgo.Scale(gm.sx, gm.sy))
		if xf.Rot != 0 {
			mat = mat.Mul(gfxgo.Rotate(xf.Rot * math.Pi / 180.0))
		}
		fsx, fsy := 1.0, 1.0
		if xf.FlipH {
			fsx = -1.0
		}
		if xf.FlipV {
			fsy = -1.0
		}
		if fsx != 1.0 || fsy != 1.0 {
			mat = mat.Mul(gfxgo.Scale(fsx, fsy))
		}
		mat = mat.Mul(gfxgo.Translate(-xf.W*0.5, -xf.H*0.5))
		return xf, mat, gm.sx, gm.sy, true
	}
	effXF, kx, ky := pptxMapTransformByGroupScale(xf, gm)
	return effXF, dmlTransformMatrix(effXF), kx, ky, false
}

// pptxScaleTableDimensions 按组合传播的水平与垂直倍率派生表格列宽与行高缩放后的浅副本
// 入参: tbl 源表格模型指针, sx 水平缩放倍率, sy 垂直缩放倍率
// 返回: *SlideTable 缩放后的表格模型指针，无需缩放时返回原指针
func pptxScaleTableDimensions(tbl *SlideTable, sx, sy float64) *SlideTable {
	if tbl == nil || (math.Abs(sx-1.0) <= 1e-6 && math.Abs(sy-1.0) <= 1e-6) {
		return tbl
	}
	cp := *tbl
	if len(tbl.ColWidths) > 0 {
		cp.ColWidths = make([]float64, len(tbl.ColWidths))
		for i, w := range tbl.ColWidths {
			cp.ColWidths[i] = w * sx
		}
	}
	if len(tbl.RowHeights) > 0 {
		cp.RowHeights = make([]float64, len(tbl.RowHeights))
		for i, h := range tbl.RowHeights {
			cp.RowHeights[i] = h * sy
		}
	}
	return &cp
}

// pptxNextGroupOrtho 按真实2D正交线性变换矩阵递推多层嵌套组合的累计反射轴、行列式符号与世界旋转角
// 入参: parent 父组合映射状态, grpXF 当前组合等效变换属性
// 返回: gfxgo.Matrix 累计2D正交线性矩阵, float64 世界无镜像旋转角(度), float64 累计行列式符号(+1或-1)
func pptxNextGroupOrtho(parent pptxGroupScaleMap, grpXF dmlTransform) (gfxgo.Matrix, float64, float64) {
	curMat := gfxgo.Identity()
	curRot := 0.0
	curDet := 1.0
	if parent.hasOrtho {
		curMat = parent.orthoMat
		curRot = parent.orthoRot
		curDet = parent.orthoDet
	}
	nextRot := curRot + curDet*grpXF.Rot
	step := gfxgo.Identity()
	if grpXF.Rot != 0 {
		step = step.Mul(gfxgo.Rotate(grpXF.Rot * math.Pi / 180.0))
	}
	fsx, fsy := 1.0, 1.0
	if grpXF.FlipH {
		fsx = -1.0
	}
	if grpXF.FlipV {
		fsy = -1.0
	}
	if fsx != 1.0 || fsy != 1.0 {
		step = step.Mul(gfxgo.Scale(fsx, fsy))
	}
	return curMat.Mul(step), nextRot, curDet * fsx * fsy
}

// pptxLeafOrthoCancel 计算叶子元素在任意多层嵌套组合下消除父级镜像且与图形视觉旋转角严格一致的局部去镜像矩阵与真实世界旋转角
// 入参: xfRot 叶子元素自身旋转角(度), grpScale 父组合正交映射状态, parentFlipH 父级水平翻转回退标志, parentFlipV 父级垂直翻转回退标志
// 返回: gfxgo.Matrix 乘在Rotate(xfRot)之后的局部去镜像矩阵, float64 叶子元素在页面坐标系下的真实旋转角(度)
func pptxLeafOrthoCancel(xfRot float64, grpScale pptxGroupScaleMap, parentFlipH, parentFlipV bool) (gfxgo.Matrix, float64) {
	if grpScale.hasOrtho {
		worldRot := grpScale.orthoRot + grpScale.orthoDet*xfRot
		qInv, ok := grpScale.orthoMat.Invert()
		if !ok {
			return gfxgo.Identity(), worldRot
		}
		u := gfxgo.Identity()
		if xfRot != 0 {
			u = u.Mul(gfxgo.Rotate(-xfRot * math.Pi / 180.0))
		}
		u = u.Mul(qInv)
		if worldRot != 0 {
			u = u.Mul(gfxgo.Rotate(worldRot * math.Pi / 180.0))
		}
		return u, worldRot
	}
	det := 1.0
	usx, usy := 1.0, 1.0
	if parentFlipH {
		usx = -1.0
		det = -det
	}
	if parentFlipV {
		usy = -1.0
		det = -det
	}
	worldRot := det * xfRot
	if usx == 1.0 && usy == 1.0 {
		return gfxgo.Identity(), worldRot
	}
	return gfxgo.Scale(usx, usy), worldRot
}

// pptxUnflippedTransformMatrix 结合多层嵌套2D正交矩阵构造表格图表与SmartArt的无镜像局部变换矩阵
// 入参: xf 元素等效变换属性, grpScale 父组合正交映射状态, parentFlipH 父级水平翻转标志, parentFlipV 父级垂直翻转标志
// 返回: gfxgo.Matrix 局部去镜像变换矩阵
func pptxUnflippedTransformMatrix(xf dmlTransform, grpScale pptxGroupScaleMap, parentFlipH, parentFlipV bool) gfxgo.Matrix {
	cx, cy := xf.W*0.5, xf.H*0.5
	uMat, _ := pptxLeafOrthoCancel(xf.Rot, grpScale, parentFlipH, parentFlipV)
	m := gfxgo.Translate(xf.X+cx, xf.Y+cy)
	if xf.Rot != 0 {
		m = m.Mul(gfxgo.Rotate(xf.Rot * math.Pi / 180.0))
	}
	if !uMat.IsZero() && !uMat.IsIdentity() {
		m = m.Mul(uMat)
	}
	return m.Mul(gfxgo.Translate(-cx, -cy))
}

// pptxTextBoxTransformMatrix 结合形状自身翻转、非对称几何内切textRect与父级多层组合正交矩阵构造精准正向文本局部矩阵及真实世界旋转角
// 入参: xf 形状等效变换属性, textRect 形状未翻转局部内切文本矩形, grpScale 父组合正交映射状态, parentFlipH 父级水平翻转标志, parentFlipV 父级垂直翻转标志
// 返回: gfxgo.Matrix 文本局部变换矩阵, float64 文本在页面坐标系下的真实旋转角(度)
func pptxTextBoxTransformMatrix(xf dmlTransform, textRect gfxgo.Rect, grpScale pptxGroupScaleMap, parentFlipH, parentFlipV bool) (gfxgo.Matrix, float64) {
	cx, cy := xf.W*0.5, xf.H*0.5
	tx := (textRect.Min.X + textRect.Max.X) * 0.5
	ty := (textRect.Min.Y + textRect.Max.Y) * 0.5
	dx, dy := tx-cx, ty-cy
	if xf.FlipH {
		dx = -dx
	}
	if xf.FlipV {
		dy = -dy
	}
	uMat, worldRot := pptxLeafOrthoCancel(xf.Rot, grpScale, parentFlipH, parentFlipV)
	m := gfxgo.Translate(xf.X+cx, xf.Y+cy)
	if xf.Rot != 0 {
		m = m.Mul(gfxgo.Rotate(xf.Rot * math.Pi / 180.0))
	}
	if dx != 0 || dy != 0 {
		m = m.Mul(gfxgo.Translate(dx, dy))
	}
	if !uMat.IsZero() && !uMat.IsIdentity() {
		m = m.Mul(uMat)
	}
	m = m.Mul(gfxgo.Translate(-textRect.Width()*0.5, -textRect.Height()*0.5))
	return m, worldRot
}

// pptxSlideFingerprint 计算Slide全部公开字段的确定性SHA-256摘要以支持PreserveOriginal无损增量判定
// 入参: s 目标幻灯片模型指针
// 返回: [32]byte 幻灯片内容指纹摘要
func pptxSlideFingerprint(s *Slide) [32]byte {
	h := sha256.New()
	var scratch [8]byte
	wByte := func(b byte) {
		scratch[0] = b
		h.Write(scratch[:1])
	}
	wBool := func(v bool) {
		if v {
			wByte(1)
		} else {
			wByte(0)
		}
	}
	wBoolPtr := func(p *bool) {
		if p == nil {
			wByte(0)
			return
		}
		wByte(1)
		wBool(*p)
	}
	wUint64 := func(v uint64) {
		binary.LittleEndian.PutUint64(scratch[:], v)
		h.Write(scratch[:])
	}
	wInt := func(v int) {
		wUint64(uint64(int64(v)))
	}
	wFloat := func(v float64) {
		if v == 0 {
			v = 0
		}
		wUint64(math.Float64bits(v))
	}
	wFloatPtr := func(p *float64) {
		if p == nil {
			wByte(0)
			return
		}
		wByte(1)
		wFloat(*p)
	}
	wBytes := func(b []byte) {
		wInt(len(b))
		if len(b) > 0 {
			h.Write(b)
		}
	}
	wStr := func(v string) {
		wInt(len(v))
		if len(v) > 0 {
			h.Write([]byte(v))
		}
	}
	wColor := func(c gfxgo.Color) {
		wFloat(float64(c.R))
		wFloat(float64(c.G))
		wFloat(float64(c.B))
		wFloat(float64(c.A))
	}
	wColorPtr := func(c *gfxgo.Color) {
		if c == nil {
			wByte(0)
			return
		}
		wByte(1)
		wColor(*c)
	}
	wPoint := func(pt gfxgo.Point) {
		wFloat(pt.X)
		wFloat(pt.Y)
	}
	wRect := func(r gfxgo.Rect) {
		wPoint(r.Min)
		wPoint(r.Max)
	}
	wRectPtr := func(r *gfxgo.Rect) {
		if r == nil {
			wByte(0)
			return
		}
		wByte(1)
		wRect(*r)
	}
	wStrMap := func(m map[string]string) {
		wInt(len(m))
		if len(m) == 0 {
			return
		}
		keys := make([]string, 0, len(m))
		for k := range m {
			keys = append(keys, k)
		}
		sort.Strings(keys)
		for _, k := range keys {
			wStr(k)
			wStr(m[k])
		}
	}
	wFloatMap := func(m map[string]float64) {
		wInt(len(m))
		if len(m) == 0 {
			return
		}
		keys := make([]string, 0, len(m))
		for k := range m {
			keys = append(keys, k)
		}
		sort.Strings(keys)
		for _, k := range keys {
			wStr(k)
			wFloat(m[k])
		}
	}
	wImgEff := func(ie *SceneImageEffects) {
		if ie == nil {
			wByte(0)
			return
		}
		wByte(1)
		wFloat(ie.AlphaModulateFixed)
		wBool(ie.HasAlphaModulate)
		wFloat(ie.Luminance)
		wFloat(ie.LuminanceContrast)
		wBool(ie.Grayscale)
		wFloat(ie.BiLevel)
		wBool(ie.HasBiLevel)
		wColorPtr(ie.ColorFrom)
		wColorPtr(ie.ColorTo)
		wColorPtr(ie.ColorKeyHigh)
		wColor(ie.Duotone[0])
		wColor(ie.Duotone[1])
		wBool(ie.HasDuotone)
		wColorPtr(ie.ColorReplace)
		if ie.ColorMatrix == nil {
			wByte(0)
		} else {
			wByte(1)
			for i := 0; i < 20; i++ {
				wFloat(ie.ColorMatrix[i])
			}
		}
		wBool(ie.HasTint)
		wFloat(ie.TintHue)
		wFloat(ie.TintAmount)
		wBool(ie.HasHSL)
		wFloat(ie.HSLHue)
		wFloat(ie.HSLSaturation)
		wFloat(ie.HSLLuminance)
		wFloat(ie.BlurRadius)
		wBoolPtr(ie.BlurGrow)
		wStr(ie.FillOverlayBlend)
		wColorPtr(ie.FillOverlayColor)
		wBool(ie.HasAlphaBiLevel)
		wFloat(ie.AlphaBiLevel)
		wBool(ie.AlphaInvert)
		wBool(ie.HasAlphaReplace)
		wFloat(ie.AlphaReplace)
		wBool(ie.AlphaCeiling)
		wBool(ie.AlphaFloor)
		wFloat(ie.Brightness)
		wFloat(ie.BrightnessContrast)
		wBool(ie.HasBrightnessContrast)
		wBool(ie.HasSaturation)
		wFloat(ie.Saturation)
		wBool(ie.HasColorTemperature)
		wFloat(ie.ColorTemperature)
		wBool(ie.HasSharpenSoften)
		wFloat(ie.SharpenSoften)
		wBool(ie.HasBackgroundRemoval)
		wRect(ie.BackgroundRemovalRect)
		wStr(ie.ArtisticEffect)
		wFloat(ie.ArtisticTransparency)
		wFloat(ie.ArtisticRadius)
		wFloat(ie.ArtisticAmount)
		wFloat(ie.ArtisticScale)
		wFloat(ie.ArtisticCrackSpace)
		wBool(ie.Tile)
		wFloat(ie.TileScaleX)
		wFloat(ie.TileScaleY)
		wFloat(ie.TileOffsetX)
		wFloat(ie.TileOffsetY)
		wStr(ie.TileFlip)
		wStr(ie.TileAlign)
		wInt(len(ie.Ops))
		for _, op := range ie.Ops {
			wStr(op.Kind)
			wFloat(op.Alpha)
			wFloat(op.Luminance)
			wFloat(op.Contrast)
			wFloat(op.Threshold)
			wColorPtr(op.ColorFrom)
			wColorPtr(op.ColorTo)
			wColorPtr(op.ColorKeyHigh)
			wColor(op.Duotone[0])
			wColor(op.Duotone[1])
			wColorPtr(op.Color)
			if op.ColorMatrix == nil {
				wByte(0)
			} else {
				wByte(1)
				for i := 0; i < 20; i++ {
					wFloat(op.ColorMatrix[i])
				}
			}
			wFloat(op.HSLHue)
			wFloat(op.HSLSaturation)
			wFloat(op.HSLLuminance)
			wFloat(op.Amount)
			wFloat(op.Radius)
			wBoolPtr(op.Grow)
			wStr(op.Blend)
			wRect(op.Rect)
			wStr(op.ArtisticEffect)
		}
	}
	wEffect := func(e *SceneEffect) {
		if e == nil {
			wByte(0)
			return
		}
		wByte(1)
		wFloat(e.Blur)
		wFloat(e.Distance)
		wFloat(e.Direction)
		wFloat(e.Radius)
		wColor(e.Color)
		wFloat(e.ScaleX)
		wFloat(e.ScaleY)
		wFloat(e.SkewX)
		wFloat(e.SkewY)
		wStr(e.Align)
		wStr(e.Preset)
		wFloat(e.StartAlpha)
		wFloat(e.EndAlpha)
		wFloat(e.StartPosition)
		wFloat(e.EndPosition)
		wBool(e.HasEndPosition)
		wFloat(e.FadeDirection)
		wBoolPtr(e.RotateWithShape)
		wBoolPtr(e.Grow)
	}
	wEffects := func(es *SceneEffects) {
		if es == nil {
			wByte(0)
			return
		}
		wByte(1)
		wEffect(es.OuterShadow)
		wEffect(es.InnerShadow)
		wEffect(es.Glow)
		wEffect(es.SoftEdge)
		wEffect(es.Reflection)
		wEffect(es.Blur)
	}
	wPaint := func(p *ScenePaint) {
		if p == nil {
			wByte(0)
			return
		}
		wByte(1)
		wByte(byte(p.Kind))
		wColor(p.Color)
		wColor(p.BackgroundColor)
		wPoint(p.Start)
		wPoint(p.End)
		wFloat(p.StartRadius)
		wFloat(p.Radius)
		wFloat(p.StartAngle)
		wFloat(p.EndAngle)
		wByte(uint8(p.Spread))
		wInt(len(p.Stops))
		for _, st := range p.Stops {
			wFloat(st.Offset)
			wColor(st.Color)
		}
		wRect(p.Bounds)
		for i := 0; i < 4; i++ {
			wFloat(p.FillToRect[i])
		}
		wRect(p.TileRect)
		wStr(p.GradFlip)
		wStr(p.PathType)
		wStr(p.Pattern)
		wBytes(p.ImageData)
		wStr(p.ImageFormat)
		wBool(p.Tile)
		wFloat(p.TileScaleX)
		wFloat(p.TileScaleY)
		wFloat(p.TileOffsetX)
		wFloat(p.TileOffsetY)
		wStr(p.TileFlip)
		wStr(p.TileAlign)
		wRect(p.Crop)
		wImgEff(p.ImageEffects)
		wBoolPtr(p.RotateWithShape)
	}
	wLineEnd := func(le *SceneLineEnd) {
		if le == nil {
			wByte(0)
			return
		}
		wByte(1)
		wStr(le.Type)
		wStr(le.Width)
		wStr(le.Length)
	}
	wStroke := func(st *SceneStroke) {
		if st == nil {
			wByte(0)
			return
		}
		wByte(1)
		wPaint(&st.Paint)
		wFloat(st.Width)
		wInt(int(st.Cap))
		wInt(int(st.Join))
		wFloat(st.MiterLimit)
		wInt(len(st.Dash))
		for _, d := range st.Dash {
			wFloat(d)
		}
		wFloat(st.DashOffset)
		wLineEnd(st.HeadEnd)
		wLineEnd(st.TailEnd)
		wStr(st.Compound)
		wStr(st.Align)
	}
	wPath := func(p *gfxgo.Path) {
		if p == nil || p.Empty() {
			wByte(0)
			return
		}
		wByte(1)
		for seg := range p.Segments() {
			wInt(int(seg.Verb))
			wPoint(seg.P0)
			wPoint(seg.P1)
			wPoint(seg.P2)
		}
		wByte(0xFF)
	}
	wParas := func(paras []SlideParagraph) {
		wInt(len(paras))
		for _, p := range paras {
			wStr(p.Align)
			wStr(p.FontAlign)
			wInt(p.Level)
			wFloat(p.SpaceBefore)
			wFloat(p.SpaceBeforePct)
			wFloat(p.SpaceAfter)
			wFloat(p.SpaceAfterPct)
			wFloat(p.LineSpacing)
			wFloat(p.LineSpacingPt)
			wFloat(p.IndentLeft)
			wFloat(p.IndentRight)
			wFloat(p.FirstLine)
			wFloat(p.DefaultTabSize)
			wInt(len(p.TabStops))
			for _, ts := range p.TabStops {
				wFloat(ts.Pos)
				wStr(ts.Align)
			}
			wStr(p.Bullet)
			wStr(p.BulletAutoType)
			wInt(p.BulletStartAt)
			wStr(p.BulletFont)
			wColorPtr(p.BulletColor)
			wBoolPtr(p.BulletBold)
			wBoolPtr(p.BulletItalic)
			wFloat(p.BulletSizePct)
			wFloat(p.BulletSizePt)
			wBytes(p.BulletImage)
			wStr(p.BulletImageFormat)
			wBool(p.BulletNone)
			wBool(p.RTL)
			wBoolPtr(p.EastAsianLineBreak)
			wBool(p.LatinLineBreak)
			wBool(p.HangingPunct)
			wFloat(p.EndParaFontSize)
			wStr(p.EndParaFontFamily)
			wInt(len(p.Runs))
			for _, r := range p.Runs {
				wStr(r.Text)
				wStr(r.Lang)
				wStr(r.FontFamily)
				wStr(r.FontEastAsia)
				wStr(r.FontCS)
				wStr(r.FontSymbol)
				wFloat(r.FontSize)
				wBool(r.Bold)
				wBool(r.ExplicitBold)
				wBool(r.Italic)
				wBool(r.ExplicitItalic)
				wBool(r.Underline)
				wStr(r.UnderlineStyle)
				wColorPtr(r.UnderlineColor)
				wStroke(r.UnderlineStroke)
				wPaint(r.UnderlineFill)
				wBoolPtr(r.RTL)
				wBool(r.Strikeout)
				wBool(r.DoubleStrike)
				wFloat(r.Baseline)
				wFloat(r.CharSpacing)
				wFloat(r.Kern)
				wBool(r.NormalizeH)
				wBool(r.Kumimoji)
				wBool(r.NoProof)
				wStr(r.Bookmark)
				if r.OpenType == nil {
					wByte(0)
				} else {
					wByte(1)
					wFloat(r.OpenType.KernThreshold)
					wStr(r.OpenType.Ligatures)
					wStr(r.OpenType.NumForm)
					wStr(r.OpenType.NumSpacing)
					wInt(int(r.OpenType.StylisticSetMask))
					wBoolPtr(r.OpenType.ContextualAlts)
					wBool(r.OpenType.SmallCaps)
				}
				wStr(r.Cap)
				wColor(r.Color)
				wPaint(r.Fill)
				wBool(r.UseGroupFill)
				wBool(r.NoFill)
				wStroke(r.Stroke)
				wColorPtr(r.Highlight)
				wEffects(r.Effects)
				wStr(r.FieldType)
				wStr(r.FieldID)
				wStr(r.LinkURI)
				if r.Action == nil {
					wByte(0)
				} else {
					wByte(1)
					wStr(r.Action.URI)
					wStr(r.Action.Action)
					wStr(r.Action.Tooltip)
					wStr(r.Action.TargetFrame)
					wStr(r.Action.SoundName)
					wBytes(r.Action.SoundData)
					wStr(r.Action.SoundFormat)
					wBoolPtr(r.Action.Highlight)
					wBool(r.Action.EndSound)
					wBoolPtr(r.Action.History)
				}
				if r.HoverAction == nil {
					wByte(0)
				} else {
					wByte(1)
					wStr(r.HoverAction.URI)
					wStr(r.HoverAction.Action)
					wStr(r.HoverAction.Tooltip)
					wStr(r.HoverAction.TargetFrame)
					wStr(r.HoverAction.SoundName)
					wBytes(r.HoverAction.SoundData)
					wStr(r.HoverAction.SoundFormat)
					wBoolPtr(r.HoverAction.Highlight)
					wBool(r.HoverAction.EndSound)
					wBoolPtr(r.HoverAction.History)
				}
				if r.Math == nil {
					wByte(0)
				} else {
					wByte(1)
					wBytes(r.Math.RawXML)
				}
			}
		}
	}
	wChartTS := func(ts *ChartTextStyle) {
		if ts == nil {
			wByte(0)
			return
		}
		wByte(1)
		wStr(ts.FontFamily)
		wFloat(ts.FontSize)
		wBool(ts.Bold)
		wBool(ts.Italic)
		wColorPtr(ts.Color)
	}
	wChartSurface := func(sf *ChartSurfaceStyle) {
		if sf == nil {
			wByte(0)
			return
		}
		wByte(1)
		wInt(sf.Thickness)
		wPaint(sf.Fill)
		wStroke(sf.Stroke)
	}
	wChartDataTable := func(dt *ChartDataTable) {
		if dt == nil {
			wByte(0)
			return
		}
		wByte(1)
		wBoolPtr(dt.ShowHorizontalBorder)
		wBoolPtr(dt.ShowVerticalBorder)
		wBoolPtr(dt.ShowOutline)
		wBoolPtr(dt.ShowKeys)
		wPaint(dt.Fill)
		wStroke(dt.Stroke)
		wChartTS(dt.TextStyle)
	}
	wChartRegionMap := func(rm *ChartRegionMapConfig) {
		if rm == nil {
			wByte(0)
			return
		}
		wByte(1)
		wStr(rm.ProjectionType)
		wStr(rm.ViewedRegionType)
		wStr(rm.CultureLanguage)
		wStr(rm.CultureRegion)
		wStr(rm.ColorMode)
		wColorPtr(rm.MinColor)
		wColorPtr(rm.MidColor)
		wColorPtr(rm.MaxColor)
		wInt(len(rm.CategoryColors))
		for _, cc := range rm.CategoryColors {
			wColor(cc)
		}
		wStr(rm.GeoCacheXML)
	}
	wChartML := func(ml *ChartManualLayout) {
		if ml == nil {
			wByte(0)
			return
		}
		wByte(1)
		wFloat(ml.X)
		wFloat(ml.Y)
		wFloat(ml.Width)
		wFloat(ml.Height)
	}
	wChartAxis := func(ax ChartAxis) {
		wStr(ax.Title)
		wBool(ax.Hidden)
		wFloatPtr(ax.Min)
		wFloatPtr(ax.Max)
		wFloatPtr(ax.MajorUnit)
		wFloatPtr(ax.MinorUnit)
		wStr(ax.NumberFormat)
		wFloat(ax.LogBase)
		wBool(ax.Reverse)
		wBoolPtr(ax.ShowMajorGridLines)
		wBool(ax.ShowMinorGridLines)
		wStr(ax.Crosses)
		wFloatPtr(ax.CrossesAt)
		wStr(ax.MajorTickMark)
		wStr(ax.MinorTickMark)
		wStr(ax.TickLabelPosition)
		wStr(ax.DisplayUnits)
		wFloat(ax.CustomDisplayUnit)
		wBoolPtr(ax.ShowDisplayUnitsLabel)
		wBool(ax.IsDateAxis)
		wStr(ax.BaseTimeUnit)
		wStr(ax.MajorTimeUnit)
		wStr(ax.MinorTimeUnit)
		wStroke(ax.Stroke)
		wChartTS(ax.TextStyle)
		wChartTS(ax.TitleStyle)
	}
	wChartDL := func(dl *ChartDataLabels) {
		if dl == nil {
			wByte(0)
			return
		}
		wByte(1)
		wBool(dl.ShowValue)
		wBool(dl.ShowCategory)
		wBool(dl.ShowSeries)
		wBool(dl.ShowPercent)
		wBool(dl.ShowBubbleSize)
		wBool(dl.ShowLeaderLines)
		wStr(dl.Position)
		wStr(dl.NumberFormat)
		wStr(dl.Separator)
		wPaint(dl.Fill)
		wStroke(dl.Stroke)
		wStroke(dl.LeaderLineStroke)
		wChartTS(dl.TextStyle)
	}
	wChartTrendLabel := func(tl *ChartTrendlineLabel) {
		if tl == nil {
			wByte(0)
			return
		}
		wByte(1)
		wStr(tl.NumberFormat)
		wStr(tl.FontFamily)
		wFloat(tl.FontSize)
		wBool(tl.Bold)
		wBool(tl.Italic)
		wColorPtr(tl.Color)
		wPaint(tl.Fill)
		wStroke(tl.Stroke)
		wChartML(tl.ManualLayout)
	}
	wChartTrendline := func(tr ChartTrendline) {
		wStr(tr.Type)
		wInt(tr.Order)
		wInt(tr.Period)
		wFloat(tr.Forward)
		wFloat(tr.Backward)
		wFloatPtr(tr.Intercept)
		wBool(tr.DisplayEquation)
		wBool(tr.DisplayRSquared)
		wStroke(tr.Stroke)
		wChartTrendLabel(tr.Label)
	}
	wChart := func(c *Chart) {
		if c == nil {
			wByte(0)
			return
		}
		wByte(1)
		wStr(string(c.Type))
		wBool(c.IsChartEx)
		wBool(c.Date1904)
		wStr(c.DisplayBlanksAs)
		wBoolPtr(c.PlotVisibleOnly)
		wBoolPtr(c.RoundedCorners)
		wStr(c.Title)
		wChartTS(c.TitleStyle)
		wStr(c.Grouping)
		wInt(c.StyleID)
		wStr(c.Legend.Position)
		wBool(c.Legend.Overlay)
		wChartML(c.Legend.ManualLayout)
		wPaint(c.Legend.Fill)
		wStroke(c.Legend.Stroke)
		wChartTS(c.Legend.TextStyle)
		wChartAxis(c.CategoryAxis)
		wChartAxis(c.ValueAxis)
		if c.SecondaryCategoryAxis == nil {
			wByte(0)
		} else {
			wByte(1)
			wChartAxis(*c.SecondaryCategoryAxis)
		}
		if c.SecondaryValueAxis == nil {
			wByte(0)
		} else {
			wByte(1)
			wChartAxis(*c.SecondaryValueAxis)
		}
		if c.DepthAxis == nil {
			wByte(0)
		} else {
			wByte(1)
			wChartAxis(*c.DepthAxis)
		}
		wChartDL(c.DataLabels)
		wChartDataTable(c.DataTable)
		wBoolPtr(c.VaryColors)
		if c.GapWidth == nil {
			wByte(0)
		} else {
			wByte(1)
			wInt(*c.GapWidth)
		}
		if c.Overlap == nil {
			wByte(0)
		} else {
			wByte(1)
			wInt(*c.Overlap)
		}
		wStr(c.Bar3DShape)
		wInt(c.HoleSize)
		wInt(c.FirstSliceAngle)
		wStr(c.OfPieType)
		wStr(c.SplitType)
		wFloat(c.SplitPosition)
		wInt(len(c.SecondPiePoints))
		for _, sp := range c.SecondPiePoints {
			wInt(sp)
		}
		wInt(c.SecondPieSize)
		wBool(c.Wireframe)
		wPaint(c.Background)
		wStroke(c.Border)
		wPaint(c.PlotBackground)
		wStroke(c.PlotBorder)
		if c.View3D == nil {
			wByte(0)
		} else {
			wByte(1)
			wInt(c.View3D.RotationX)
			wInt(c.View3D.RotationY)
			wInt(c.View3D.Perspective)
			wInt(c.View3D.DepthPercent)
			wInt(c.View3D.HeightPercent)
			wBoolPtr(c.View3D.RightAngleAxes)
		}
		wChartSurface(c.Floor)
		wChartSurface(c.SideWall)
		wChartSurface(c.BackWall)
		if c.UpDownBars == nil {
			wByte(0)
		} else {
			wByte(1)
			wInt(c.UpDownBars.GapWidth)
			wPaint(c.UpDownBars.UpFill)
			wStroke(c.UpDownBars.UpStroke)
			wPaint(c.UpDownBars.DownFill)
			wStroke(c.UpDownBars.DownStroke)
		}
		wChartML(c.ManualLayout)
		wChartML(c.TitleLayout)
		wChartRegionMap(c.RegionMap)
		wBytes(c.StyleXML)
		wBytes(c.ColorStyleXML)
		wBytes(c.RawXML)
		wBytes(c.ExternalWorkbook)
		wBoolPtr(c.EmbedWorkbook)
		wInt(len(c.Series))
		for _, ser := range c.Series {
			wStr(ser.Name)
			wStr(ser.NameFormula)
			wStr(string(ser.Type))
			wStr(ser.Grouping)
			wBoolPtr(ser.VaryColors)
			wBool(ser.SecondaryAxis)
			wInt(len(ser.Categories))
			for _, cat := range ser.Categories {
				wStr(cat)
			}
			wInt(len(ser.CategoryLevels))
			for _, lv := range ser.CategoryLevels {
				wInt(len(lv))
				for _, cat := range lv {
					wStr(cat)
				}
			}
			wStr(ser.CategoryFormula)
			wInt(len(ser.Values))
			for _, v := range ser.Values {
				wFloat(v)
			}
			wStr(ser.ValueFormula)
			wInt(len(ser.XValues))
			for _, v := range ser.XValues {
				wFloat(v)
			}
			wStr(ser.XFormula)
			wInt(len(ser.BubbleSizes))
			for _, v := range ser.BubbleSizes {
				wFloat(v)
			}
			wStr(ser.BubbleFormula)
			wBool(ser.Smooth)
			wBool(ser.InvertIfNegative)
			wPaint(ser.InvertFill)
			wStr(ser.Marker)
			wFloat(ser.MarkerSize)
			wPaint(ser.MarkerFill)
			wStroke(ser.MarkerStroke)
			wInt(ser.Explosion)
			wPaint(ser.Fill)
			wStroke(ser.Stroke)
			wChartDL(ser.DataLabels)
			wStr(ser.DataLabelsRange)
			wInt(len(ser.CustomDataLabels))
			for _, cdl := range ser.CustomDataLabels {
				wStr(cdl)
			}
			wInt(len(ser.Trendlines))
			for _, tr := range ser.Trendlines {
				wChartTrendline(tr)
			}
			wInt(len(ser.ErrorBars))
			for _, eb := range ser.ErrorBars {
				wStr(eb.Direction)
				wStr(eb.BarType)
				wStr(eb.ValueType)
				wFloat(eb.Value)
				wBool(eb.NoEndCap)
				wInt(len(eb.Plus))
				for _, v := range eb.Plus {
					wFloat(v)
				}
				wInt(len(eb.Minus))
				for _, v := range eb.Minus {
					wFloat(v)
				}
				wStr(eb.PlusFormula)
				wStr(eb.MinusFormula)
				wStroke(eb.Stroke)
			}
			wInt(len(ser.DataPoints))
			for _, dp := range ser.DataPoints {
				wInt(dp.Index)
				wInt(dp.Explosion)
				wBool(dp.InvertIfNegative)
				wPaint(dp.InvertFill)
				wStr(dp.Marker)
				wFloat(dp.MarkerSize)
				wPaint(dp.MarkerFill)
				wStroke(dp.MarkerStroke)
				wPaint(dp.Fill)
				wStroke(dp.Stroke)
			}
			wInt(len(ser.Subtotals))
			for _, st := range ser.Subtotals {
				wInt(st)
			}
			wBoolPtr(ser.ShowConnectorLines)
			wStroke(ser.ConnectorStroke)
			wInt(ser.BinCount)
			wFloat(ser.BinWidth)
			wFloatPtr(ser.OverflowBin)
			wFloatPtr(ser.UnderflowBin)
			wBool(ser.BinByCategory)
			wStr(ser.QuartileMethod)
			wBoolPtr(ser.ShowMeanLine)
			wBoolPtr(ser.ShowMeanMarker)
			wBoolPtr(ser.ShowInnerPoints)
			wBoolPtr(ser.ShowOutliers)
			wStr(ser.ParentLabelLayout)
		}
	}
	wTable := func(t *SlideTable) {
		if t == nil {
			wByte(0)
			return
		}
		wByte(1)
		wStr(t.StyleID)
		if t.InlineStyle == nil {
			wByte(0)
		} else {
			wByte(1)
			wBytes(appendTableStyleFingerprintXML(nil, *t.InlineStyle))
		}
		wBool(t.FirstRow)
		wBool(t.LastRow)
		wBool(t.FirstCol)
		wBool(t.LastCol)
		wBool(t.BandRow)
		wBool(t.BandCol)
		wInt(t.BandRowSize)
		wInt(t.BandColSize)
		wBool(t.RTL)
		wPaint(t.Background)
		wEffects(t.Effects)
		wInt(len(t.ColWidths))
		for _, cw := range t.ColWidths {
			wFloat(cw)
		}
		wInt(len(t.RowHeights))
		for _, rh := range t.RowHeights {
			wFloat(rh)
		}
		wInt(len(t.Rows))
		for _, row := range t.Rows {
			wInt(len(row))
			for _, cell := range row {
				wStr(cell.Text)
				wParas(cell.Paragraphs)
				wInt(cell.RowSpan)
				wInt(cell.ColSpan)
				wBool(cell.Merged)
				wBool(cell.NoFill)
				wColorPtr(cell.Fill)
				wPaint(cell.FillPaint)
				for i := 0; i < 4; i++ {
					wStroke(cell.Borders[i])
				}
				wStroke(cell.DiagTLBR)
				wStroke(cell.DiagBLTR)
				if cell.Cell3D == nil {
					wByte(0)
				} else {
					wByte(1)
					wStr(cell.Cell3D.Material)
					wStr(cell.Cell3D.BevelPreset)
					wFloat(cell.Cell3D.BevelWidth)
					wFloat(cell.Cell3D.BevelHeight)
					wStr(cell.Cell3D.LightRig)
					wStr(cell.Cell3D.LightDir)
				}
				wStr(cell.TextVerticalAlign)
				wBool(cell.TextAnchorCenter)
				wStr(cell.TextDirection)
				for i := 0; i < 4; i++ {
					wFloat(cell.Padding[i])
				}
				wFloat(cell.TextRotation)
				wStr(cell.TextAutoFit)
				wFloat(cell.TextFontScale)
				wFloat(cell.TextLineSpacingReduction)
				wInt(cell.TextColumnCount)
				wFloat(cell.TextColumnSpacing)
				wBoolPtr(cell.TextWrap)
				wBool(cell.TextUpright)
				wStr(cell.TextVerticalOverflow)
				wStr(cell.TextHorizontalOverflow)
				wBoolPtr(cell.TextSpaceFirstLastParagraph)
				wBool(cell.TextRTLColumns)
				wStr(cell.TextWarp)
				wFloatMap(cell.TextWarpAdjusts)
			}
		}
	}
	var wComment func(c SlideComment)
	wComment = func(c SlideComment) {
		wStr(c.ID)
		wStr(c.Author)
		wStr(c.Initials)
		wStr(c.AuthorID)
		wStr(c.UserID)
		wStr(c.ProviderID)
		wStr(c.CreationID)
		wStr(c.Date)
		wPoint(c.Position)
		wInt(int(c.AnchorShapeID))
		wInt(c.AnchorTextStart)
		wInt(c.AnchorTextLen)
		wBool(c.HasTextAnchor)
		wInt(c.AnchorTableRow)
		wInt(c.AnchorTableCol)
		wBool(c.HasTableAnchor)
		wStr(c.Text)
		wParas(c.Paragraphs)
		wInt(len(c.Mentions))
		for _, mn := range c.Mentions {
			wStr(mn.Name)
			wStr(mn.UserID)
		}
		wStr(c.Status)
		wBool(c.Threaded)
		wStr(c.ParentID)
		wInt(len(c.Replies))
		for _, rep := range c.Replies {
			wComment(rep)
		}
	}
	wScene3D := func(s3 *Drawing3DScene) {
		if s3 == nil {
			wByte(0)
			return
		}
		wByte(1)
		wStr(s3.Camera)
		wStr(s3.LightRig)
		wStr(s3.LightDir)
		wFloat(s3.LightLat)
		wFloat(s3.LightLon)
		wFloat(s3.LightRev)
		wFloat(s3.Lon)
		wFloat(s3.Lat)
		wFloat(s3.Rev)
		wFloat(s3.FOV)
		wFloat(s3.Zoom)
		if s3.Backdrop == nil {
			wByte(0)
		} else {
			wByte(1)
			for i := 0; i < 3; i++ {
				wFloat(s3.Backdrop.Anchor[i])
				wFloat(s3.Backdrop.Normal[i])
				wFloat(s3.Backdrop.Up[i])
			}
		}
	}
	wShape3D := func(sp3 *Drawing3DShape) {
		if sp3 == nil {
			wByte(0)
			return
		}
		wByte(1)
		wFloat(sp3.Z)
		wStr(sp3.Material)
		wFloat(sp3.ExtrusionH)
		wColorPtr(sp3.ExtrusionColor)
		wFloat(sp3.ContourW)
		wColorPtr(sp3.ContourColor)
		wStr(sp3.BevelTopPreset)
		wFloat(sp3.BevelTopW)
		wFloat(sp3.BevelTopH)
		wStr(sp3.BevelBottomPreset)
		wFloat(sp3.BevelBottomW)
		wFloat(sp3.BevelBottomH)
	}
	wAction := func(a *SlideAction) {
		if a == nil {
			wByte(0)
			return
		}
		wByte(1)
		wStr(a.URI)
		wStr(a.Action)
		wStr(a.Tooltip)
		wStr(a.TargetFrame)
		wStr(a.SoundName)
		wBytes(a.SoundData)
		wStr(a.SoundFormat)
		wBoolPtr(a.Highlight)
		wBool(a.EndSound)
		wBoolPtr(a.History)
	}
	var wElem func(el SlideElement)
	wStyleRefItem := func(it *SlideStyleRefItem) {
		if it == nil {
			wByte(0)
			return
		}
		wByte(1)
		wInt(it.Index)
		wStr(it.FontIndex)
		wColorPtr(it.Color)
		wStr(it.SchemeColor)
	}
	wStyleRef := func(sr *SlideShapeStyleRef) {
		if sr == nil {
			wByte(0)
			return
		}
		wByte(1)
		wStyleRefItem(sr.FillRef)
		wStyleRefItem(sr.LineRef)
		wStyleRefItem(sr.EffectRef)
		wStyleRefItem(sr.FontRef)
	}
	wTimeConds := func(conds []SlideTimeCond) {
		wInt(len(conds))
		for _, tc := range conds {
			wStr(tc.Event)
			wInt(tc.DelayMs)
			wBool(tc.DelayIndefinite)
			wInt(int(tc.TargetShapeID))
			wInt(tc.TargetTimeNodeID)
			wBool(tc.TargetSlide)
			wStr(tc.MediaBookmark)
		}
	}
	seenTime := make(map[*SlideTimeNode]bool)
	var wTimeNode func(n *SlideTimeNode, depth int)
	wTimeNode = func(n *SlideTimeNode, depth int) {
		if n == nil || seenTime[n] {
			wByte(0)
			return
		}
		seenTime[n] = true
		wByte(1)
		wInt(n.ID)
		wStr(n.Kind)
		wStr(n.NodeType)
		wStr(n.PresetClass)
		wInt(n.PresetID)
		wInt(n.PresetSubtype)
		wInt(n.DurationMs)
		wBool(n.DurationIndefinite)
		wStr(n.Fill)
		wStr(n.Restart)
		wStr(n.RepeatCount)
		wFloat(n.Accel)
		wFloat(n.Decel)
		wBool(n.AutoReverse)
		wInt(int(n.TargetShapeID))
		wTimeConds(n.StartConds)
		wTimeConds(n.EndConds)
		wInt(len(n.Children))
		for _, ch := range n.Children {
			wTimeNode(ch, depth+1)
		}
		delete(seenTime, n)
	}
	wElem = func(el SlideElement) {
		wInt(int(el.ShapeID))
		wStr(el.Kind)
		wStr(el.Name)
		wStr(el.Alt)
		wBool(el.Hidden)
		wStr(el.Placeholder)
		wStr(el.PlaceholderIndex)
		wBool(el.IsConnector)
		wInt(int(el.StartConnectionID))
		wInt(el.StartConnectionIndex)
		wInt(int(el.EndConnectionID))
		wInt(el.EndConnectionIndex)
		wRect(el.Bounds)
		wRectPtr(el.GroupChildBounds)
		wFloat(el.Rotation)
		wBool(el.HasExplicitRotation)
		wBool(el.FlipH)
		wBool(el.HasExplicitFlipH)
		wBool(el.FlipV)
		wBool(el.HasExplicitFlipV)
		wPaint(el.Fill)
		wBool(el.UseGroupFill)
		wStroke(el.Stroke)
		wEffects(el.Effects)
		wScene3D(el.Scene3D)
		wShape3D(el.Shape3D)
		wStyleRef(el.StyleRef)
		wStr(el.PresetGeometry)
		wFloatMap(el.AdjustValues)
		wPath(el.CustomPath)
		if el.CustomGeometry == nil {
			wByte(0)
		} else {
			wByte(1)
			wInt(len(el.CustomGeometry.AdjustValues))
			for _, g := range el.CustomGeometry.AdjustValues {
				wStr(g.Name)
				wStr(g.Formula)
			}
			wInt(len(el.CustomGeometry.Guides))
			for _, g := range el.CustomGeometry.Guides {
				wStr(g.Name)
				wStr(g.Formula)
			}
			if el.CustomGeometry.TextRect == nil {
				wByte(0)
			} else {
				wByte(1)
				wStr(el.CustomGeometry.TextRect.Left)
				wStr(el.CustomGeometry.TextRect.Top)
				wStr(el.CustomGeometry.TextRect.Right)
				wStr(el.CustomGeometry.TextRect.Bottom)
			}
			wInt(len(el.CustomGeometry.Paths))
			for _, gp := range el.CustomGeometry.Paths {
				wFloat(gp.Width)
				wFloat(gp.Height)
				wStr(gp.Fill)
				wBool(gp.Stroke)
				wBool(gp.ExtrusionOK)
				wInt(len(gp.Commands))
				for _, cmd := range gp.Commands {
					wStr(cmd.Kind)
					wInt(len(cmd.Points))
					for _, pt := range cmd.Points {
						wStr(pt[0])
						wStr(pt[1])
					}
					wStr(cmd.WR)
					wStr(cmd.HR)
					wStr(cmd.StartAngle)
					wStr(cmd.SwingAngle)
				}
			}
			wInt(len(el.CustomGeometry.AdjustHandles))
			for _, ah := range el.CustomGeometry.AdjustHandles {
				wStr(ah.Kind)
				wStr(ah.PosX)
				wStr(ah.PosY)
				wStr(ah.GuideRefX)
				wStr(ah.MinX)
				wStr(ah.MaxX)
				wStr(ah.GuideRefY)
				wStr(ah.MinY)
				wStr(ah.MaxY)
				wStr(ah.GuideRefR)
				wStr(ah.MinR)
				wStr(ah.MaxR)
				wStr(ah.GuideRefAngle)
				wStr(ah.MinAngle)
				wStr(ah.MaxAngle)
			}
			wInt(len(el.CustomGeometry.ConnectionSites))
			for _, cxn := range el.CustomGeometry.ConnectionSites {
				wStr(cxn.Angle)
				wStr(cxn.PosX)
				wStr(cxn.PosY)
			}
		}
		pptxTextStyleFingerprint(h, el.ListStyle)
		wParas(el.Paragraphs)
		for i := 0; i < 4; i++ {
			wFloat(el.TextPadding[i])
		}
		wBool(el.HasExplicitTextPadding)
		wStr(el.TextVerticalAlign)
		wBoolPtr(el.TextWrap)
		wStr(el.TextDirection)
		wFloat(el.TextRotation)
		wBool(el.TextAnchorCenter)
		wInt(el.TextColumnCount)
		wFloat(el.TextColumnSpacing)
		wStr(el.TextAutoFit)
		wFloat(el.TextFontScale)
		wFloat(el.TextLineSpacingReduction)
		wBool(el.TextUpright)
		wStr(el.TextWarp)
		wFloatMap(el.TextWarpAdjusts)
		wStr(el.TextVerticalOverflow)
		wStr(el.TextHorizontalOverflow)
		wBoolPtr(el.TextSpaceFirstLastParagraph)
		wBool(el.TextRTLColumns)
		wBool(el.TextFromWordArt)
		wBool(el.TextCompatibleLineSpacing)
		wFloatPtr(el.TextFlatZ)
		wBool(el.TextForceAntiAlias)
		wScene3D(el.TextScene3D)
		wShape3D(el.TextShape3D)
		wStr(el.LinkURI)
		wAction(el.Action)
		wAction(el.HoverAction)
		wBytes(el.ImageData)
		wStr(el.ImageFormat)
		wBytes(el.SVGData)
		wBytes(el.FallbackImageData)
		wStr(el.FallbackImageFormat)
		wImgEff(el.ImageEffects)
		wBool(el.ImageTile)
		wFloat(el.ImageTileScaleX)
		wFloat(el.ImageTileScaleY)
		wFloat(el.ImageTileOffsetX)
		wFloat(el.ImageTileOffsetY)
		wStr(el.ImageTileFlip)
		wStr(el.ImageTileAlign)
		wRect(el.ImageFillRect)
		wRect(el.Crop)
		wTable(el.Table)
		wChart(el.Chart)
		if el.SmartArt == nil {
			wByte(0)
		} else {
			wByte(1)
			wBytes(el.SmartArt.DataXML)
			wBytes(el.SmartArt.LayoutXML)
			wBytes(el.SmartArt.QuickStyleXML)
			wBytes(el.SmartArt.ColorXML)
			wBytes(el.SmartArt.DrawingXML)
			wInt(len(el.SmartArt.Images))
			if len(el.SmartArt.Images) > 0 {
				imgKeys := make([]string, 0, len(el.SmartArt.Images))
				for k := range el.SmartArt.Images {
					imgKeys = append(imgKeys, k)
				}
				sort.Strings(imgKeys)
				for _, k := range imgKeys {
					wStr(k)
					wBytes(el.SmartArt.Images[k])
				}
			}
			wStrMap(el.SmartArt.ImageRels)
		}
		if el.Media == nil {
			wByte(0)
		} else {
			wByte(1)
			wStr(el.Media.Kind)
			wBytes(el.Media.Data)
			wStr(el.Media.Format)
			wStr(el.Media.ExternalURI)
			wBytes(el.Media.PosterData)
			wStr(el.Media.PosterFormat)
			wBool(el.Media.AutoPlay)
			wBool(el.Media.Loop)
			wFloat(el.Media.Volume)
			wInt(el.Media.TrimStartMs)
			wInt(el.Media.TrimEndMs)
			wInt(el.Media.FadeInMs)
			wInt(el.Media.FadeOutMs)
			wBool(el.Media.PlayAcrossSlides)
			wBool(el.Media.HideDuringShow)
			wBool(el.Media.FullScreen)
			wInt(len(el.Media.Bookmarks))
			for _, bm := range el.Media.Bookmarks {
				wStr(bm.Name)
				wInt(bm.TimeMs)
			}
			wInt(len(el.Media.Captions))
			for _, cap := range el.Media.Captions {
				wStr(cap.Label)
				wStr(cap.Lang)
				wStr(cap.Format)
				wBytes(cap.Data)
			}
			wTimeConds(el.Media.EndConds)
		}
		wBytes(el.RawGraphicXML)
		wInt(len(el.Children))
		for _, ch := range el.Children {
			wElem(ch)
		}
	}
	if s != nil {
		wStr(s.Name)
		wStr(s.LayoutName)
		wBool(s.Hidden)
		wBoolPtr(s.ShowMasterShapes)
		wBoolPtr(s.ShowMasterPlaceholderAnimations)
		if s.HeaderFooter == nil {
			wByte(0)
		} else {
			wByte(1)
			wBoolPtr(s.HeaderFooter.SlideNumber)
			wBoolPtr(s.HeaderFooter.Footer)
			wBoolPtr(s.HeaderFooter.DateTime)
			wBoolPtr(s.HeaderFooter.Header)
		}
		wStrMap(s.ColorMapOverride)
		wBool(s.ResetColorMap)
		if s.ThemeOverride == nil {
			wByte(0)
		} else {
			wByte(1)
			ts := pptxThemeFingerprint(s.ThemeOverride)
			wBytes(ts[:])
		}
		wInt(len(s.Guides))
		for _, g := range s.Guides {
			wInt(int(g.ID))
			wStr(g.Orientation)
			wFloat(g.Position)
			wColorPtr(g.Color)
		}
		wStr(s.Notes)
		wParas(s.NotesParagraphs)
		wInt(len(s.NotesElements))
		for _, nel := range s.NotesElements {
			if nel == nil {
				wByte(0)
			} else {
				wByte(1)
				wElem(*nel)
			}
		}
		wPaint(s.NotesBackground)
		wBoolPtr(s.NotesShowMasterShapes)
		wStrMap(s.NotesColorMapOverride)
		wInt(len(s.Comments))
		for _, cm := range s.Comments {
			wComment(cm)
		}
		if s.Transition == nil {
			wByte(0)
		} else {
			wByte(1)
			wStr(s.Transition.Type)
			wStr(s.Transition.Preset)
			wStr(s.Transition.Speed)
			wInt(s.Transition.DurationMs)
			wBoolPtr(s.Transition.AdvanceClick)
			wInt(s.Transition.AdvanceAfterMs)
			wBool(s.Transition.HasAdvanceAfter)
			wStr(s.Transition.Direction)
			wStr(s.Transition.MorphOption)
			wInt(s.Transition.WheelSpokes)
			wBoolPtr(s.Transition.ThroughBlack)
			wStr(s.Transition.SplitDir)
			wStr(s.Transition.ZoomDir)
			wStr(s.Transition.ShredPattern)
			wBoolPtr(s.Transition.PrismIsContent)
			wStr(s.Transition.SoundName)
			wBytes(s.Transition.SoundData)
			wStr(s.Transition.SoundFormat)
			wBool(s.Transition.LoopSound)
			wBool(s.Transition.EndSound)
			wBytes(s.Transition.RawXML)
		}
		wStr(pptxAnimationsSignature(s.Animations))
		wTimeNode(s.TimingRoot, 0)
		wInt(len(s.BuildList))
		for _, be := range s.BuildList {
			wStr(be.Kind)
			wInt(int(be.ShapeID))
			wInt(int(be.GroupID))
			wStr(be.Build)
			wInt(be.BuildLevel)
			wBoolPtr(be.AnimateBackground)
			wBool(be.Reverse)
			wInt(be.AutoAdvanceMs)
			wBool(be.HasAutoAdvance)
			wStr(be.SubBuild)
		}
		wBytes(s.TimingRawXML)
		wBytes(s.ControlsXML)
		wPaint(s.Background)
		if s.BackgroundRef == nil {
			wByte(0)
		} else {
			wByte(1)
			wInt(s.BackgroundRef.Index)
			wColorPtr(s.BackgroundRef.Color)
			wStr(s.BackgroundRef.SchemeColor)
		}
		wBytes(s.BackgroundImage)
		wStr(s.BackgroundImageFormat)
		wRect(s.BackgroundCrop)
		wBool(s.BackgroundTile)
		wEffects(s.BackgroundEffects)
		wInt(len(s.Elements))
		for _, el := range s.Elements {
			if el == nil {
				wByte(0)
			} else {
				wByte(1)
				wElem(*el)
			}
		}
	}
	var sum [32]byte
	copy(sum[:], h.Sum(nil))
	return sum
}

// pptxThemeFingerprint 计算公开Theme模型的确定性SHA-256摘要以判定Preserve模式是否变更
// 入参: t 公开Theme模型指针
// 返回: [32]byte 主题内容指纹摘要
func pptxThemeFingerprint(t *Theme) [32]byte {
	if t == nil {
		return [32]byte{}
	}
	data, err := t.MarshalXMLBytes()
	if err != nil {
		return sha256.Sum256([]byte(t.Name))
	}
	return sha256.Sum256(data)
}

// pptxThemeVariantsFingerprint 计算主题变体列表的确定性SHA-256摘要
// 入参: vars 主题变体切片
// 返回: [32]byte 主题变体内容指纹摘要
func pptxThemeVariantsFingerprint(vars []ThemeVariant) [32]byte {
	if len(vars) == 0 {
		return [32]byte{}
	}
	h := sha256.New()
	var buf [8]byte
	wInt := func(v int) {
		binary.LittleEndian.PutUint64(buf[:], uint64(int64(v)))
		h.Write(buf[:])
	}
	wStr := func(s string) {
		wInt(len(s))
		if len(s) > 0 {
			h.Write([]byte(s))
		}
	}
	wFloat := func(v float64) {
		if v == 0 {
			v = 0
		}
		binary.LittleEndian.PutUint64(buf[:], math.Float64bits(v))
		h.Write(buf[:])
	}
	wInt(len(vars))
	for _, v := range vars {
		wStr(v.Name)
		wStr(v.ID)
		wFloat(v.Width)
		wFloat(v.Height)
		tf := pptxThemeFingerprint(v.Theme)
		h.Write(tf[:])
		wInt(len(v.RawXML))
		if len(v.RawXML) > 0 {
			h.Write(v.RawXML)
		}
	}
	var sum [32]byte
	copy(sum[:], h.Sum(nil))
	return sum
}

// pptxTextStyleFingerprint 将SlideTextStyle内容写入哈希计算器
// 入参: h 哈希写入器, ts 文本样式链指针
func pptxTextStyleFingerprint(h interface{ Write([]byte) (int, error) }, ts *SlideTextStyle) {
	if ts == nil {
		_, _ = h.Write([]byte{0})
		return
	}
	_, _ = h.Write([]byte{1})
	triBool := func(b *bool) int {
		if b == nil {
			return 0
		}
		if *b {
			return 2
		}
		return 1
	}
	wColorPtr := func(c *gfxgo.Color) {
		if c == nil {
			_, _ = h.Write([]byte("-|"))
			return
		}
		_, _ = h.Write([]byte(fmt.Sprintf("%s:%.4f|", formatHexRGB(*c), float64(c.A))))
	}
	wLvl := func(l *SlideTextLevelStyle) {
		if l == nil {
			_, _ = h.Write([]byte{0})
			return
		}
		_, _ = h.Write([]byte{1})
		_, _ = h.Write([]byte(fmt.Sprintf("%s|%s|%.3f|%.3f|%.3f|%.3f|%.3f|%.3f|%.3f|%.3f|%.3f|%s|%s|%d|%s|%.3f|%.3f|%s|%v|%s|%s|%s|%.3f|%d|%d|%d|%s|%d|%d|%s|%.3f|%v|%v|%v|%s|%d|%d;",
			l.Align, l.FontAlign, l.IndentLeft, l.IndentRight, l.FirstLine, l.SpaceBefore, l.SpaceBeforePct, l.SpaceAfter, l.SpaceAfterPct, l.LineSpacing, l.LineSpacingPt,
			l.Bullet, l.BulletAutoType, l.BulletStartAt, l.BulletFont, l.BulletSizePct, l.BulletSizePt, l.BulletImageFormat, l.BulletNone, l.FontFamily, l.FontEastAsia, l.FontCS, l.FontSize,
			triBool(l.Bold), triBool(l.Italic), triBool(l.Underline), l.UnderlineStyle, triBool(l.Strikeout), triBool(l.DoubleStrike), l.Cap, l.CharSpacing,
			l.Color != nil, l.BulletColor != nil, l.UnderlineColor != nil, l.SchemeColor, triBool(l.RTL), len(l.TabStops))))
		wColorPtr(l.Color)
		wColorPtr(l.BulletColor)
		wColorPtr(l.UnderlineColor)
		for _, tb := range l.TabStops {
			_, _ = h.Write([]byte(fmt.Sprintf("%.3f:%s,", tb.Pos, tb.Align)))
		}
		if len(l.BulletImage) > 0 {
			sum := sha256.Sum256(l.BulletImage)
			_, _ = h.Write(sum[:8])
		}
		if l.Stroke != nil || l.Effects != nil {
			_, _ = h.Write([]byte{1})
			sf := pptxSlideFingerprint(&Slide{Elements: []*SlideElement{{Stroke: l.Stroke, Effects: l.Effects}}})
			_, _ = h.Write(sf[:])
		} else {
			_, _ = h.Write([]byte{0})
		}
	}
	wLvl(ts.Default)
	for i := 0; i < 9; i++ {
		wLvl(ts.Levels[i])
	}
}

// pptxDefaultTextStyleFingerprint 计算Presentation.DefaultTextStyle的确定性SHA-256摘要
// 入参: ts 默认文本样式链指针
// 返回: [32]byte 摘要值
func pptxDefaultTextStyleFingerprint(ts *SlideTextStyle) [32]byte {
	h := sha256.New()
	pptxTextStyleFingerprint(h, ts)
	var sum [32]byte
	copy(sum[:], h.Sum(nil))
	return sum
}

// pptxElementsFingerprint 计算SlideElement切片的确定性摘要
// 入参: elems 元素切片
// 返回: [32]byte 元素切片指纹摘要
func pptxElementsFingerprint(elems []SlideElement) [32]byte {
	ptrs := make([]*SlideElement, len(elems))
	for i := range elems {
		ptrs[i] = &elems[i]
	}
	return pptxSlideFingerprint(&Slide{Elements: ptrs})
}

// pptxElementPtrsFingerprint 计算SlideElement指针切片的确定性摘要
// 入参: elems 元素指针切片
// 返回: [32]byte 元素切片指纹摘要
func pptxElementPtrsFingerprint(elems []*SlideElement) [32]byte {
	return pptxSlideFingerprint(&Slide{Elements: elems})
}

// pptxMastersFingerprint 计算多母版及所属全部版式的确定性SHA-256摘要以判定Preserve模式是否变更
// 入参: masters 母版模型列表
// 返回: [32]byte 多母版内容指纹摘要
func pptxMastersFingerprint(masters []*SlideMaster) [32]byte {
	h := sha256.New()
	wMap := func(m map[string]string) {
		if len(m) == 0 {
			h.Write([]byte{0})
			return
		}
		keys := make([]string, 0, len(m))
		for k := range m {
			keys = append(keys, k)
		}
		sort.Strings(keys)
		for _, k := range keys {
			h.Write([]byte(k + "=" + m[k] + ";"))
		}
	}
	wBg := func(bg *ScenePaint, ref *SlideBackgroundRef) {
		if bg != nil {
			s := pptxSlideFingerprint(&Slide{Background: bg})
			h.Write(s[:])
		} else {
			h.Write([]byte{0})
		}
		if ref != nil {
			h.Write([]byte(fmt.Sprintf("%d|%s", ref.Index, ref.SchemeColor)))
			if ref.Color != nil {
				h.Write([]byte(formatHexRGB(*ref.Color)))
			}
		} else {
			h.Write([]byte{0})
		}
	}
	wHF := func(hf *SlideHeaderFooter) {
		if hf == nil {
			h.Write([]byte{0})
			return
		}
		h.Write([]byte{1})
		for _, p := range []*bool{hf.SlideNumber, hf.Footer, hf.DateTime, hf.Header} {
			if p == nil {
				h.Write([]byte{2})
			} else if *p {
				h.Write([]byte{1})
			} else {
				h.Write([]byte{0})
			}
		}
	}
	h.Write([]byte(strconv.Itoa(len(masters))))
	for _, m := range masters {
		if m == nil {
			h.Write([]byte{0})
			continue
		}
		h.Write([]byte{1})
		h.Write([]byte(m.Name + "|"))
		tf := pptxThemeFingerprint(m.Theme)
		h.Write(tf[:])
		wMap(m.ColorMap)
		wBg(m.Background, m.BackgroundRef)
		pptxTextStyleFingerprint(h, m.TitleStyle)
		pptxTextStyleFingerprint(h, m.BodyStyle)
		pptxTextStyleFingerprint(h, m.OtherStyle)
		wHF(m.HeaderFooter)
		pf := pptxElementPtrsFingerprint(m.Placeholders)
		h.Write(pf[:])
		ef := pptxElementsFingerprint(m.Elements)
		h.Write(ef[:])
		h.Write([]byte(strconv.Itoa(len(m.Layouts))))
		for _, ly := range m.Layouts {
			if ly == nil {
				h.Write([]byte{0})
				continue
			}
			h.Write([]byte{1})
			h.Write([]byte(ly.Name + "|" + ly.Type + "|" + ly.MatchingName + "|"))
			wBg(ly.Background, ly.BackgroundRef)
			wMap(ly.ColorMapOverride)
			if ly.ResetColorMap {
				h.Write([]byte{1})
			} else {
				h.Write([]byte{0})
			}
			if ly.ShowMasterPlaceholderAnimations == nil {
				h.Write([]byte{2})
			} else if *ly.ShowMasterPlaceholderAnimations {
				h.Write([]byte{1})
			} else {
				h.Write([]byte{0})
			}
			if ly.UserDrawn == nil {
				h.Write([]byte{2})
			} else if *ly.UserDrawn {
				h.Write([]byte{1})
			} else {
				h.Write([]byte{0})
			}
			ltf := pptxThemeFingerprint(ly.ThemeOverride)
			h.Write(ltf[:])
			if ly.ShowMasterShapes == nil {
				h.Write([]byte{2})
			} else if *ly.ShowMasterShapes {
				h.Write([]byte{1})
			} else {
				h.Write([]byte{0})
			}
			wHF(ly.HeaderFooter)
			lpf := pptxElementPtrsFingerprint(ly.Placeholders)
			h.Write(lpf[:])
			lef := pptxElementsFingerprint(ly.Elements)
			h.Write(lef[:])
		}
	}
	var sum [32]byte
	copy(sum[:], h.Sum(nil))
	return sum
}

// pptxTableStylesFingerprint 计算自定义表格样式列表与默认样式ID的确定性摘要
// 入参: styles 自定义表样式切片, defID 默认表样式GUID
// 返回: [32]byte 表样式内容指纹摘要
func pptxTableStylesFingerprint(styles []SlideTableStyleDef, defID string) [32]byte {
	if len(styles) == 0 && defID == "" {
		return [32]byte{}
	}
	return sha256.Sum256(marshalTableStylesFingerprintBytes(styles, defID))
}

// pptxPresPropsFingerprint 计算演示放映属性配置的确定性摘要
// 入参: pp 放映属性配置指针
// 返回: [32]byte 放映属性指纹摘要
func pptxPresPropsFingerprint(pp *PresentationProperties) [32]byte {
	if pp == nil {
		return [32]byte{}
	}
	h := sha256.New()
	h.Write([]byte(fmt.Sprintf("%s|%v|%s|%d|%d|%s|%s", pp.ShowType, pp.Loop, pp.ShowSlides, pp.StartSlide, pp.EndSlide, pp.PrintWhat, pp.PrintColorMode)))
	for _, b := range []*bool{pp.ShowNarration, pp.ShowAnimation, pp.UseTimings, pp.FrameSlides, pp.PrintHiddenSlides, pp.ScaleToFitPaper} {
		if b == nil {
			h.Write([]byte{2})
		} else if *b {
			h.Write([]byte{1})
		} else {
			h.Write([]byte{0})
		}
	}
	if pp.PenColor != nil {
		h.Write([]byte(formatHexRGB(*pp.PenColor)))
	}
	if pp.CustomShowID != nil {
		h.Write([]byte(strconv.FormatUint(uint64(*pp.CustomShowID), 10)))
	}
	var sum [32]byte
	copy(sum[:], h.Sum(nil))
	return sum
}

// pptxViewPropsFingerprint 计算视图属性配置的确定性摘要
// 入参: vp 视图属性配置指针
// 返回: [32]byte 视图属性指纹摘要
func pptxViewPropsFingerprint(vp *PresentationViewProperties) [32]byte {
	if vp == nil {
		return [32]byte{}
	}
	sc := 2
	if vp.ShowComments != nil {
		if *vp.ShowComments {
			sc = 1
		} else {
			sc = 0
		}
	}
	var sb strings.Builder
	fmt.Fprintf(&sb, "%s|%d|%d|%d|%.3f|%.3f|%d|", vp.LastView, sc, vp.SlideViewScale, vp.NotesViewScale, vp.GridSpacingX, vp.GridSpacingY, len(vp.Guides))
	for _, g := range vp.Guides {
		clr := ""
		if g.Color != nil {
			clr = formatHexRGB(*g.Color)
		}
		fmt.Fprintf(&sb, "%d:%s:%.3f:%s;", g.ID, g.Orientation, g.Position, clr)
	}
	return sha256.Sum256([]byte(sb.String()))
}

// pptxSectionsFingerprint 计算分节列表的确定性摘要
// 入参: secs 分节列表
// 返回: [32]byte 分节列表指纹摘要
func pptxSectionsFingerprint(secs []SlideSection) [32]byte {
	if len(secs) == 0 {
		return [32]byte{}
	}
	h := sha256.New()
	for _, s := range secs {
		h.Write([]byte(s.ID + "|" + s.Name + ":"))
		for _, idx := range s.SlideIndices {
			h.Write([]byte(strconv.Itoa(idx) + ","))
		}
		h.Write([]byte(";"))
	}
	var sum [32]byte
	copy(sum[:], h.Sum(nil))
	return sum
}

// pptxCustomShowsFingerprint 计算自定义放映方案列表的确定性摘要
// 入参: shows 自定义放映方案列表
// 返回: [32]byte 自定义放映指纹摘要
func pptxCustomShowsFingerprint(shows []PresentationCustomShow) [32]byte {
	if len(shows) == 0 {
		return [32]byte{}
	}
	h := sha256.New()
	for _, cs := range shows {
		h.Write([]byte(strconv.FormatUint(uint64(cs.ID), 10) + "|" + cs.Name + ":"))
		for _, idx := range cs.SlideIndices {
			h.Write([]byte(strconv.Itoa(idx) + ","))
		}
		h.Write([]byte(";"))
	}
	var sum [32]byte
	copy(sum[:], h.Sum(nil))
	return sum
}

// pptxNotesMasterFingerprint 计算备注母版的确定性摘要
// 入参: nm 备注母版指针
// 返回: [32]byte 备注母版指纹摘要
func pptxNotesMasterFingerprint(nm *SlideNotesMaster) [32]byte {
	if nm == nil {
		return [32]byte{}
	}
	h := sha256.New()
	tf := pptxThemeFingerprint(nm.Theme)
	h.Write(tf[:])
	if len(nm.ColorMap) > 0 {
		keys := make([]string, 0, len(nm.ColorMap))
		for k := range nm.ColorMap {
			keys = append(keys, k)
		}
		sort.Strings(keys)
		for _, k := range keys {
			h.Write([]byte(k + "=" + nm.ColorMap[k] + ";"))
		}
	} else {
		h.Write([]byte{0})
	}
	if nm.Background != nil {
		bf := pptxSlideFingerprint(&Slide{Background: nm.Background})
		h.Write(bf[:])
	} else {
		h.Write([]byte{0})
	}
	if nm.BackgroundRef != nil {
		h.Write([]byte(fmt.Sprintf("%d|%s", nm.BackgroundRef.Index, nm.BackgroundRef.SchemeColor)))
		if nm.BackgroundRef.Color != nil {
			h.Write([]byte(formatHexRGB(*nm.BackgroundRef.Color)))
		}
	} else {
		h.Write([]byte{0})
	}
	if nm.HeaderFooter == nil {
		h.Write([]byte{0})
	} else {
		h.Write([]byte{1})
		for _, p := range []*bool{nm.HeaderFooter.SlideNumber, nm.HeaderFooter.Footer, nm.HeaderFooter.DateTime, nm.HeaderFooter.Header} {
			if p == nil {
				h.Write([]byte{2})
			} else if *p {
				h.Write([]byte{1})
			} else {
				h.Write([]byte{0})
			}
		}
	}
	pptxTextStyleFingerprint(h, nm.NotesStyle)
	pf := pptxElementPtrsFingerprint(nm.Placeholders)
	h.Write(pf[:])
	ef := pptxElementsFingerprint(nm.Elements)
	h.Write(ef[:])
	var sum [32]byte
	copy(sum[:], h.Sum(nil))
	return sum
}

// pptxHandoutMasterFingerprint 计算讲义母版的确定性摘要
// 入参: hm 讲义母版指针
// 返回: [32]byte 讲义母版指纹摘要
func pptxHandoutMasterFingerprint(hm *SlideHandoutMaster) [32]byte {
	if hm == nil {
		return [32]byte{}
	}
	h := sha256.New()
	tf := pptxThemeFingerprint(hm.Theme)
	h.Write(tf[:])
	if len(hm.ColorMap) > 0 {
		keys := make([]string, 0, len(hm.ColorMap))
		for k := range hm.ColorMap {
			keys = append(keys, k)
		}
		sort.Strings(keys)
		for _, k := range keys {
			h.Write([]byte(k + "=" + hm.ColorMap[k] + ";"))
		}
	} else {
		h.Write([]byte{0})
	}
	if hm.Background != nil {
		bf := pptxSlideFingerprint(&Slide{Background: hm.Background})
		h.Write(bf[:])
	} else {
		h.Write([]byte{0})
	}
	if hm.BackgroundRef != nil {
		h.Write([]byte(fmt.Sprintf("%d|%s", hm.BackgroundRef.Index, hm.BackgroundRef.SchemeColor)))
		if hm.BackgroundRef.Color != nil {
			h.Write([]byte(formatHexRGB(*hm.BackgroundRef.Color)))
		}
	} else {
		h.Write([]byte{0})
	}
	if hm.HeaderFooter == nil {
		h.Write([]byte{0})
	} else {
		h.Write([]byte{1})
		for _, p := range []*bool{hm.HeaderFooter.SlideNumber, hm.HeaderFooter.Footer, hm.HeaderFooter.DateTime, hm.HeaderFooter.Header} {
			if p == nil {
				h.Write([]byte{2})
			} else if *p {
				h.Write([]byte{1})
			} else {
				h.Write([]byte{0})
			}
		}
	}
	h.Write([]byte(hm.Order + "|"))
	pf := pptxElementPtrsFingerprint(hm.Placeholders)
	h.Write(pf[:])
	ef := pptxElementsFingerprint(hm.Elements)
	h.Write(ef[:])
	var sum [32]byte
	copy(sum[:], h.Sum(nil))
	return sum
}

// pptxResolveDirectSlideMasterLayout 在内存模型中定位幻灯片绑定的母版与版式指针
// 入参: p 演示文稿模型, sl 目标幻灯片
// 返回: *SlideMaster 命中的母版指针, *SlideLayout 命中的版式指针
func pptxResolveDirectSlideMasterLayout(p *Presentation, sl *Slide) (*SlideMaster, *SlideLayout) {
	if p == nil || sl == nil {
		return nil, nil
	}
	if sl.layoutRef != nil {
		for _, m := range p.Masters {
			if m == nil {
				continue
			}
			for _, ly := range m.Layouts {
				if ly == sl.layoutRef {
					return m, ly
				}
			}
		}
		if len(p.Masters) == 0 {
			return nil, sl.layoutRef
		}
	}
	if sl.layoutPath != "" {
		norm := normalizeOPCPartName(sl.layoutPath)
		for _, m := range p.Masters {
			if m == nil {
				continue
			}
			for _, ly := range m.Layouts {
				if ly != nil && normalizeOPCPartName(ly.partPath) == norm {
					return m, ly
				}
			}
		}
	}
	if sl.LayoutName != "" {
		for _, m := range p.Masters {
			if m == nil {
				continue
			}
			for _, ly := range m.Layouts {
				if ly != nil && ly.Name == sl.LayoutName {
					return m, ly
				}
			}
		}
		for _, m := range p.Masters {
			if m == nil {
				continue
			}
			for _, ly := range m.Layouts {
				if ly != nil && (strings.EqualFold(ly.Name, sl.LayoutName) || strings.EqualFold(ly.Type, sl.LayoutName)) {
					return m, ly
				}
			}
		}
	}
	for _, m := range p.Masters {
		if m != nil {
			var ly *SlideLayout
			if len(m.Layouts) > 0 {
				ly = m.Layouts[0]
			}
			return m, ly
		}
	}
	return nil, nil
}

// pptxOverlayPublicThemeChecked 将覆盖主题叠加至基础themeData副本并对RawXML执行MCE预处理与错误传播
// 入参: base 基础主题数据, ovr 覆盖主题公开模型
// 返回: *themeData 叠加后的主题数据副本, error MCE校验或深度超限错误
func pptxOverlayPublicThemeChecked(base *themeData, ovr *Theme) (*themeData, error) {
	if ovr == nil {
		return base, nil
	}
	if base == nil {
		return themeDataFromPublicChecked(ovr)
	}
	cp := *base
	cp.Colors = make(map[string]gfxgo.Color, len(base.Colors))
	for k, v := range base.Colors {
		cp.Colors[k] = v
	}
	cp.FmtScheme.FillStyles = append([]dmlFill(nil), base.FmtScheme.FillStyles...)
	cp.FmtScheme.LineStyles = append([]dmlStroke(nil), base.FmtScheme.LineStyles...)
	cp.FmtScheme.BgFillStyles = append([]dmlFill(nil), base.FmtScheme.BgFillStyles...)
	if len(ovr.RawXML) > 0 {
		processed, err := preprocessMCEXML(ovr.RawXML)
		if err != nil {
			return nil, err
		}
		sc := newXMLScanner(processed)
		for sc.next() {
			if sc.kind != xmlStart {
				continue
			}
			switch string(sc.local) {
			case "clrScheme":
				parseThemeColorSchemeInto(sc, &cp, cp.Colors)
			case "fontScheme":
				parseThemeFontScheme(sc, &cp)
			case "fmtScheme":
				var ovrFmt pptxThemeStyle
				pptxScanFmtScheme(sc, &ovrFmt)
				if len(ovrFmt.fillStyles) > 0 {
					cp.FmtScheme.FillStyles = append([]dmlFill(nil), ovrFmt.fillStyles...)
				}
				if len(ovrFmt.lineStyles) > 0 {
					cp.FmtScheme.LineStyles = append([]dmlStroke(nil), ovrFmt.lineStyles...)
				}
				if len(ovrFmt.bgFillStyle) > 0 {
					cp.FmtScheme.BgFillStyles = append([]dmlFill(nil), ovrFmt.bgFillStyle...)
				}
			}
		}
	}
	setSlot := func(slot string, c gfxgo.Color) {
		if !isZeroThemeColor(c) {
			cp.Colors[slot] = c
		}
	}
	setSlot("dk1", ovr.Colors.Dark1)
	setSlot("lt1", ovr.Colors.Light1)
	setSlot("dk2", ovr.Colors.Dark2)
	setSlot("lt2", ovr.Colors.Light2)
	setSlot("accent1", ovr.Colors.Accent1)
	setSlot("accent2", ovr.Colors.Accent2)
	setSlot("accent3", ovr.Colors.Accent3)
	setSlot("accent4", ovr.Colors.Accent4)
	setSlot("accent5", ovr.Colors.Accent5)
	setSlot("accent6", ovr.Colors.Accent6)
	setSlot("hlink", ovr.Colors.Hyperlink)
	setSlot("folHlink", ovr.Colors.FollowedHyperlink)
	if ovr.Fonts.Major.Latin != "" || ovr.Fonts.Major.EastAsia != "" || ovr.Fonts.Major.ComplexScript != "" || len(ovr.Fonts.Major.Scripts) > 0 {
		cp.MajorFont = themeFontCollectionFromSpec(ovr.Fonts.Major)
	}
	if ovr.Fonts.Minor.Latin != "" || ovr.Fonts.Minor.EastAsia != "" || ovr.Fonts.Minor.ComplexScript != "" || len(ovr.Fonts.Minor.Scripts) > 0 {
		cp.MinorFont = themeFontCollectionFromSpec(ovr.Fonts.Minor)
	}
	return &cp, nil
}

// pptxOverlayPublicTheme 将覆盖主题显式声明的颜色、字体与格式方案叠加至基础themeData副本而不覆盖未指定的母版槽位
// 入参: base 基础主题数据, ovr 覆盖主题公开模型
// 返回: *themeData 叠加后的主题数据副本
func pptxOverlayPublicTheme(base *themeData, ovr *Theme) *themeData {
	res, err := pptxOverlayPublicThemeChecked(base, ovr)
	if err == nil {
		return res
	}
	if ovr == nil {
		return base
	}
	cpOvr := *ovr
	cpOvr.RawXML = nil
	fallback, _ := pptxOverlayPublicThemeChecked(base, &cpOvr)
	return fallback
}

// pptxResolveDirectThemeAndClrMapChecked 按Master->Layout->Slide继承链求值有效主题并向上传播Theme/ThemeOverride的MCE错误
// 入参: p 演示文稿模型, master 关联母版, layout 关联版式, sl 目标幻灯片
// 返回: *themeData 有效主题数据, map[string]string 有效颜色映射表, error MCE校验或深度超限错误
func pptxResolveDirectThemeAndClrMapChecked(p *Presentation, master *SlideMaster, layout *SlideLayout, sl *Slide) (*themeData, map[string]string, error) {
	var baseTheme *Theme
	if master != nil && master.Theme != nil {
		baseTheme = master.Theme
	} else if p != nil && p.Theme != nil {
		baseTheme = p.Theme
	}
	th, err := themeDataFromPublicChecked(baseTheme)
	if err != nil {
		return nil, nil, err
	}
	if layout != nil && layout.ThemeOverride != nil {
		th, err = pptxOverlayPublicThemeChecked(th, layout.ThemeOverride)
		if err != nil {
			return nil, nil, err
		}
	}
	if sl != nil && sl.ThemeOverride != nil {
		th, err = pptxOverlayPublicThemeChecked(th, sl.ThemeOverride)
		if err != nil {
			return nil, nil, err
		}
	}
	clrMap := make(map[string]string, len(pptxDefaultClrMap))
	for k, v := range pptxDefaultClrMap {
		clrMap[k] = v
	}
	if master != nil {
		for k, v := range master.ColorMap {
			if v != "" {
				clrMap[k] = v
			}
		}
	}
	if layout != nil && !layout.ResetColorMap {
		for k, v := range layout.ColorMapOverride {
			if v != "" {
				clrMap[k] = v
			}
		}
	}
	if sl != nil {
		for k, v := range sl.ColorMapOverride {
			if v != "" {
				clrMap[k] = v
			}
		}
	}
	return th, clrMap, nil
}

// pptxResolveDirectThemeAndClrMap 按Master->Layout->Slide继承链求值内存直连渲染的有效主题数据与颜色映射表
// 入参: p 演示文稿模型, master 关联母版, layout 关联版式, sl 目标幻灯片
// 返回: *themeData 有效主题数据, map[string]string 有效颜色映射表
func pptxResolveDirectThemeAndClrMap(p *Presentation, master *SlideMaster, layout *SlideLayout, sl *Slide) (*themeData, map[string]string) {
	var baseTheme *Theme
	if master != nil && master.Theme != nil {
		baseTheme = master.Theme
	} else if p != nil && p.Theme != nil {
		baseTheme = p.Theme
	}
	th := themeDataFromPublic(baseTheme)
	if layout != nil && layout.ThemeOverride != nil {
		th = pptxOverlayPublicTheme(th, layout.ThemeOverride)
	}
	if sl != nil && sl.ThemeOverride != nil {
		th = pptxOverlayPublicTheme(th, sl.ThemeOverride)
	}
	clrMap := make(map[string]string, len(pptxDefaultClrMap))
	for k, v := range pptxDefaultClrMap {
		clrMap[k] = v
	}
	if master != nil {
		for k, v := range master.ColorMap {
			if v != "" {
				clrMap[k] = v
			}
		}
	}
	if layout != nil && !layout.ResetColorMap {
		for k, v := range layout.ColorMapOverride {
			if v != "" {
				clrMap[k] = v
			}
		}
	}
	if sl != nil {
		for k, v := range sl.ColorMapOverride {
			if v != "" {
				clrMap[k] = v
			}
		}
	}
	return th, clrMap
}

// pptxResolveDirectBgRef 将公开SlideBackgroundRef按生效主题与颜色映射表求值为ScenePaint
// 入参: ref 背景样式引用, bounds 页面包围盒, th 生效主题数据, clrMap 颜色映射表
// 返回: *ScenePaint 求值后的背景画刷，无效返回nil
func pptxResolveDirectBgRef(ref *SlideBackgroundRef, bounds gfxgo.Rect, th *themeData, clrMap map[string]string) *ScenePaint {
	if ref == nil {
		return nil
	}
	var phClr *gfxgo.Color
	if ref.SchemeColor != "" {
		if c, ok := th.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: ref.SchemeColor}, clrMap, nil); ok {
			phClr = &c
		}
	} else if ref.Color != nil {
		c := *ref.Color
		phClr = &c
	}
	if th != nil && ref.Index > 0 {
		if df, ok := th.lookupFmtFill(ref.Index); ok {
			paint := dmlFillToScenePaint(df, bounds, th, clrMap, phClr)
			if paint.Kind != ScenePaintNone {
				return &paint
			}
		}
	}
	if phClr != nil {
		p := SolidScenePaint(*phClr)
		return &p
	}
	return nil
}

// pptxRenderDirectBackground 将内存模型幻灯片/版式/母版三级继承背景直接渲染至PageScene
// 入参: scene 目标页面场景, pageRect 页面矩形, master 关联母版, layout 关联版式, sl 目标幻灯片, th 生效主题数据, clrMap 颜色映射表
func pptxRenderDirectBackground(scene *PageScene, pageRect gfxgo.Rect, master *SlideMaster, layout *SlideLayout, sl *Slide, th *themeData, clrMap map[string]string) {
	if sl != nil && len(sl.BackgroundImage) > 0 && !sl.BackgroundTile && (sl.Background == nil || sl.Background.Kind != ScenePaintImage || !sl.Background.Tile) {
		var imgEff *SceneImageEffects
		if sl.Background != nil {
			imgEff = sl.Background.ImageEffects
		}
		scene.AddImage(&SceneImage{
			Data:         sl.BackgroundImage,
			Format:       sl.BackgroundImageFormat,
			Bounds:       pageRect,
			Crop:         sl.BackgroundCrop,
			Matrix:       gfxgo.Identity(),
			Opacity:      1,
			ImageEffects: imgEff,
			Effects:      sl.BackgroundEffects,
		})
		return
	}
	var bgPaint *ScenePaint
	var bgEffects *SceneEffects
	explicitNoFill := false
	if sl != nil {
		bgEffects = sl.BackgroundEffects
		if sl.Background != nil {
			if sl.Background.Kind == ScenePaintNone {
				explicitNoFill = true
			} else {
				bgPaint = sl.Background
			}
		} else if sl.BackgroundRef != nil {
			bgPaint = pptxResolveDirectBgRef(sl.BackgroundRef, pageRect, th, clrMap)
		}
	}
	if !explicitNoFill && bgPaint == nil && layout != nil {
		if layout.Background != nil {
			if layout.Background.Kind == ScenePaintNone {
				explicitNoFill = true
			} else {
				bgPaint = layout.Background
			}
		} else if layout.BackgroundRef != nil {
			bgPaint = pptxResolveDirectBgRef(layout.BackgroundRef, pageRect, th, clrMap)
		}
	}
	if !explicitNoFill && bgPaint == nil && master != nil {
		if master.Background != nil {
			if master.Background.Kind == ScenePaintNone {
				explicitNoFill = true
			} else {
				bgPaint = master.Background
			}
		} else if master.BackgroundRef != nil {
			bgPaint = pptxResolveDirectBgRef(master.BackgroundRef, pageRect, th, clrMap)
		}
	}
	if explicitNoFill {
		scene.Background = gfxgo.Transparent
		return
	}
	if bgPaint == nil {
		if c, ok := th.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: "bg1"}, clrMap, nil); ok {
			p := SolidScenePaint(c)
			bgPaint = &p
		}
	}
	if bgPaint == nil {
		return
	}
	switch bgPaint.Kind {
	case ScenePaintSolid:
		if bgEffects != nil {
			var pb gfxgo.PathBuilder
			pb.AddRect(pageRect)
			scene.AddPath(&ScenePath{
				Path:     pb.Build(),
				Fill:     *bgPaint,
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
				Effects:  bgEffects,
			})
		} else {
			scene.Background = bgPaint.Color
		}
	case ScenePaintLinear, ScenePaintRadial, ScenePaintPathGradient, ScenePaintPattern, ScenePaintImage:
		var pb gfxgo.PathBuilder
		pb.AddRect(pageRect)
		scene.AddPath(&ScenePath{
			Path:     pb.Build(),
			Fill:     *bgPaint,
			FillRule: gfxgo.FillNonZero,
			Matrix:   gfxgo.Identity(),
			Opacity:  1,
			Effects:  bgEffects,
		})
	}
}

// pptxBuildDirectTableStyleMap 将公开自定义表样式切片编译为内存直连渲染可用的样式查找表
// 入参: styles 自定义表样式列表
// 返回: map[string]*pptTableStyle 编译后的表格样式查找表
func pptxBuildDirectTableStyleMap(styles []SlideTableStyleDef) map[string]*pptTableStyle {
	if len(styles) == 0 {
		return nil
	}
	data, err := MarshalSlideTableStylesXML(styles, "")
	if err != nil || len(data) == 0 {
		return nil
	}
	return parsePPTTableStyles(data)
}

// pptxResolveDirectTableForRender 结合母版OtherStyle、演示文稿DefaultTextStyle与主题字体为内存SlideTable应用完整表样式、TblBg与默认字体字号
// 入参: tbl 表格模型指针, th 生效主题数据, clrMap 颜色映射表, tblStyles 自定义表样式表, defTblStyleID 默认表样式GUID, master 所属母版指针, defaultTxStyle 演示文稿默认文本样式
// 返回: *SlideTable 供渲染使用的表格模型副本
func pptxResolveDirectTableForRender(tbl *SlideTable, th *themeData, clrMap map[string]string, tblStyles map[string]*pptTableStyle, defTblStyleID string, master *SlideMaster, defaultTxStyle *SlideTextStyle) *SlideTable {
	if tbl == nil || len(tbl.Rows) == 0 {
		return tbl
	}
	styleID := tbl.StyleID
	if styleID == "" {
		styleID = defTblStyleID
	}
	var ts *pptTableStyle
	if tbl.InlineStyle != nil {
		if inlineXML, merr := MarshalSlideTableStylesXML([]SlideTableStyleDef{*tbl.InlineStyle}, ""); merr == nil && len(inlineXML) > 0 {
			for _, v := range parsePPTTableStyles(inlineXML) {
				ts = v
				break
			}
		}
	}
	if ts == nil && styleID != "" {
		ts = lookupPPTTableStyle(styleID, tblStyles)
		if ts == nil && defTblStyleID != "" && defTblStyleID != styleID {
			ts = lookupPPTTableStyle(defTblStyleID, tblStyles)
		}
	}
	hasPlainTextOnly := false
	if ts == nil {
		for r := range tbl.Rows {
			for c := range tbl.Rows[r] {
				cell := &tbl.Rows[r][c]
				if !cell.Merged && len(cell.Paragraphs) == 0 && cell.Text != "" {
					hasPlainTextOnly = true
					break
				}
			}
			if hasPlainTextOnly {
				break
			}
		}
		if !hasPlainTextOnly {
			return tbl
		}
	}
	out := pptxCloneTable(tbl)
	nRows := len(out.Rows)
	nCols := len(out.ColWidths)
	for _, row := range out.Rows {
		if len(row) > nCols {
			nCols = len(row)
		}
	}
	tblW := 0.0
	for _, cw := range out.ColWidths {
		tblW += cw
	}
	if tblW <= 0 {
		tblW = 100
	}
	tblH := 0.0
	for _, rh := range out.RowHeights {
		tblH += rh
	}
	if tblH <= 0 {
		tblH = 100
	}
	var cellTS *pptTableStyle
	if ts != nil {
		if out.Background == nil {
			if fp, ok, _ := resolvePPTTableFill(ts.TblBg, ts.TblBgRef, gfxgo.RectXYWH(0, 0, tblW, tblH), th, clrMap); ok && fp.Kind != ScenePaintNone {
				cp := fp
				out.Background = &cp
			}
		}
		tsCopy := *ts
		tsCopy.TblBg = dmlFill{}
		tsCopy.TblBgRef = pptTableStyleRef{}
		cellTS = &tsCopy
	}
	defFont := ""
	defSize := 0.0
	pickStyleDefault := func(st *SlideTextStyle) {
		if st == nil {
			return
		}
		for _, ls := range []*SlideTextLevelStyle{st.Levels[0], st.Default} {
			if ls == nil {
				continue
			}
			if defFont == "" && ls.FontFamily != "" {
				defFont = ls.FontFamily
			}
			if defSize <= 0 && ls.FontSize > 0 {
				defSize = ls.FontSize
			}
		}
	}
	if master != nil {
		pickStyleDefault(master.OtherStyle)
	}
	pickStyleDefault(defaultTxStyle)
	if defFont == "" && th != nil && th.MinorFont.Latin != "" {
		defFont = th.MinorFont.Latin
	}
	if defFont == "" {
		defFont = "Calibri"
	}
	if defSize <= 0 {
		defSize = 14.0
	}
	rowBandSz := max(out.BandRowSize, 1)
	colBandSz := max(out.BandColSize, 1)
	for r := 0; r < nRows; r++ {
		for c := 0; c < len(out.Rows[r]); c++ {
			cell := &out.Rows[r][c]
			var sty pptTableCellResolvedStyle
			if cellTS != nil {
				sty = resolvePPTTableCellStyleBand(cellTS, r, c, nRows, nCols, out.FirstRow, out.LastRow, out.FirstCol, out.LastCol, out.BandRow, out.BandCol, rowBandSz, colBandSz, th, clrMap)
				for side := 0; side < 4; side++ {
					if cell.Borders[side] == nil && sty.Borders[side] != nil {
						cell.Borders[side] = cloneSceneStrokePtr(sty.Borders[side])
						cell.borderFromStyle[side] = true
						cell.borderStylePrio[side] = sty.BorderPriority[side]
						cell.borderFromStyleSnap[side] = cloneSceneStrokePtr(cell.Borders[side])
					}
				}
			}
			if cell.Merged {
				continue
			}
			if cellTS != nil {
				if !cell.NoFill && cell.FillPaint == nil && cell.Fill == nil && sty.HasFill {
					fp := sty.Fill
					cell.FillPaint = &fp
					if fp.Kind == ScenePaintSolid {
						col := fp.Color
						cell.Fill = &col
					}
					cell.fillFromStyle = true
					cell.fillFromStyleSnap = cloneScenePaintPtr(cell.FillPaint)
				}
				if cell.DiagTLBR == nil && sty.DiagTLBR != nil {
					cell.DiagTLBR = cloneSceneStrokePtr(sty.DiagTLBR)
				}
				if cell.DiagBLTR == nil && sty.DiagBLTR != nil {
					cell.DiagBLTR = cloneSceneStrokePtr(sty.DiagBLTR)
				}
				if cell.Cell3D == nil && sty.Cell3D != nil {
					cell.Cell3D = cloneTableCell3D(sty.Cell3D)
				}
			}
			synthParas := false
			if len(cell.Paragraphs) == 0 && cell.Text != "" {
				lines := strings.Split(cell.Text, "\n")
				cell.Paragraphs = make([]SlideParagraph, len(lines))
				for li, line := range lines {
					cell.Paragraphs[li] = SlideParagraph{
						Align: "left",
						Runs: []SlideRun{{
							Text:       line,
							FontFamily: defFont,
							FontSize:   defSize,
						}},
					}
				}
				synthParas = true
			}
			hasStyColor := sty.HasTextColor || sty.HasFontRefColor
			styColor := sty.TextColor
			if !sty.HasTextColor && sty.HasFontRefColor {
				styColor = sty.FontRefColor
			}
			styFont := sty.FontLatin
			if styFont == "" && sty.HasFontRef && th != nil {
				if strings.EqualFold(sty.FontRef, "major") {
					styFont = th.MajorFont.Latin
				} else if strings.EqualFold(sty.FontRef, "minor") {
					styFont = th.MinorFont.Latin
				}
			}
			for pi := range cell.Paragraphs {
				for ri := range cell.Paragraphs[pi].Runs {
					rn := &cell.Paragraphs[pi].Runs[ri]
					if hasStyColor && !rn.NoFill && rn.Fill == nil && isZeroThemeColor(rn.Color) {
						rn.Color = styColor
					}
					if synthParas && !rn.NoFill && rn.Fill == nil && isZeroThemeColor(rn.Color) {
						rn.Color = gfxgo.Black
					}
					if sty.HasBold && !rn.ExplicitBold && !rn.Bold {
						rn.Bold = sty.Bold
					}
					if sty.HasItalic && !rn.ExplicitItalic && !rn.Italic {
						rn.Italic = sty.Italic
					}
					if rn.FontFamily == "" {
						if styFont != "" {
							rn.FontFamily = styFont
						} else {
							rn.FontFamily = defFont
						}
					}
				}
			}
		}
	}
	return out
}

// pptxRenderDirectElement 带深度保护与母版/默认文本样式上下文将内存SlideElement不经ZIP往返直接渲染至PageScene
// 入参: scene 目标页面场景, fonts 字体目录, slideIdx 0基幻灯片索引(-1表示非幻灯片装饰/备注元素), el 幻灯片元素模型, parentMat 父级累计变换矩阵, cumRot 父级累计旋转角度(度), parentFlipH 父级是否累计水平翻转, parentFlipV 父级是否累计垂直翻转, grpScale 父组合非等比缩放传播映射, th 生效主题数据, clrMap 颜色映射表, tblStyles 自定义表样式查找表, defTblStyleID 默认表样式GUID, master 所属母版指针, defaultTxStyle 演示文稿默认文本样式, tableSeq 递增表格序号指针, depth 当前组合递归深度
func pptxRenderDirectElement(scene *PageScene, fonts *fontCatalog, slideIdx int, el SlideElement, parentMat gfxgo.Matrix, cumRot float64, parentFlipH, parentFlipV bool, grpScale pptxGroupScaleMap, th *themeData, clrMap map[string]string, tblStyles map[string]*pptTableStyle, defTblStyleID string, master *SlideMaster, defaultTxStyle *SlideTextStyle, tableSeq *int, depth int) {
	if el.Hidden {
		return
	}
	if depth >= pptxMaxGroupDepth {
		pptxEmitWarning(nil, fonts, "render", "pptxGroupDepthLimit", "", fmt.Sprintf("pptx direct render group nesting depth %d reached limit %d", depth, pptxMaxGroupDepth))
		return
	}
	startElemIdx := len(scene.Elements)
	if slideIdx >= 0 && el.ShapeID > 0 {
		defer pptxTagSceneElementsSourceRef(scene, startElemIdx, slideIdx, el.ShapeID, el.Name)
	}
	effLinkURI := pptxEffectiveLinkURI(el.LinkURI, el.Action)
	makeXF := func(b gfxgo.Rect) dmlTransform {
		return dmlTransform{
			X:     b.Min.X,
			Y:     b.Min.Y,
			W:     b.Width(),
			H:     b.Height(),
			Rot:   el.Rotation,
			FlipH: el.FlipH,
			FlipV: el.FlipV,
		}
	}
	switch el.Kind {
	case "group":
		grpBounds := el.Bounds
		var chBounds gfxgo.Rect
		if el.GroupChildBounds != nil {
			chBounds = *el.GroupChildBounds
		} else {
			chBounds = pptxGroupChildrenBounds(el.Children, grpBounds)
		}
		if grpBounds.Empty() && !chBounds.Empty() {
			grpBounds = chBounds
		}
		grpXF := makeXF(grpBounds)
		grpXF.HasChOff = true
		grpXF.ChX = chBounds.Min.X
		grpXF.ChY = chBounds.Min.Y
		grpXF.ChW = chBounds.Width()
		grpXF.ChH = chBounds.Height()
		effGrpXF, rigidMat, _, _, _ := pptxGroupScaledMatrix(grpXF, grpScale)
		nextParent := rigidMat
		if !parentMat.IsZero() && !parentMat.IsIdentity() {
			nextParent = parentMat.Mul(rigidMat)
		}
		chW, chH := grpXF.ChW, grpXF.ChH
		if chW <= 0 {
			chW = effGrpXF.W
		}
		if chH <= 0 {
			chH = effGrpXF.H
		}
		sx, sy := 1.0, 1.0
		if chW > 0 && effGrpXF.W > 0 {
			sx = effGrpXF.W / chW
		}
		if chH > 0 && effGrpXF.H > 0 {
			sy = effGrpXF.H / chH
		}
		nextOrthoMat, nextOrthoRot, nextOrthoDet := pptxNextGroupOrtho(grpScale, effGrpXF)
		childScale := pptxGroupScaleMap{
			active:     true,
			chX:        grpXF.ChX,
			chY:        grpXF.ChY,
			sx:         sx,
			sy:         sy,
			hasGrpFill: el.Fill != nil && el.Fill.Kind != ScenePaintNone,
			grpPaint:   el.Fill,
			grpBounds:  gfxgo.RectXYWH(0, 0, effGrpXF.W, effGrpXF.H),
			toGroupMat: gfxgo.Identity(),
			hasOrtho:   true,
			orthoMat:   nextOrthoMat,
			orthoRot:   nextOrthoRot,
			orthoDet:   nextOrthoDet,
		}
		if !childScale.hasGrpFill && grpScale.hasGrpFill {
			childScale.hasGrpFill = true
			childScale.grpPaint = grpScale.grpPaint
			childScale.grpBounds = grpScale.grpBounds
			childScale.toGroupMat = grpScale.toGroupMat.Mul(rigidMat)
		}
		nextCumRot := nextOrthoRot
		nextFlipH := parentFlipH != effGrpXF.FlipH
		nextFlipV := parentFlipV != effGrpXF.FlipV
		scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: rigidMat, Effects: el.Effects})
		for _, ch := range el.Children {
			pptxRenderDirectElement(scene, fonts, slideIdx, ch, nextParent, nextCumRot, nextFlipH, nextFlipV, childScale, th, clrMap, tblStyles, defTblStyleID, master, defaultTxStyle, tableSeq, depth+1)
		}
		scene.PopGroup()
	case "image", "media":
		xf, mat, _, _, _ := pptxGroupScaledMatrix(makeXF(el.Bounds), grpScale)
		if xf.W <= 0 || xf.H <= 0 {
			return
		}
		imgData := el.ImageData
		imgFmt := el.ImageFormat
		if len(el.SVGData) > 0 {
			imgData = el.SVGData
			imgFmt = "svg"
		} else if len(imgData) == 0 && len(el.FallbackImageData) > 0 {
			imgData = el.FallbackImageData
			imgFmt = el.FallbackImageFormat
		} else if el.Kind == "media" && el.Media != nil && len(imgData) == 0 && len(el.Media.PosterData) > 0 {
			imgData = el.Media.PosterData
			imgFmt = el.Media.PosterFormat
		}
		fullMat := mat
		if !parentMat.IsZero() && !parentMat.IsIdentity() {
			fullMat = parentMat.Mul(mat)
		}
		localBounds := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
		if len(imgData) == 0 {
			if el.Kind == "media" {
				pptxRenderMediaPlaceholder(scene, localBounds, mat, el.Media, el.Effects)
				if effLinkURI != "" {
					scene.Links = append(scene.Links, SceneLink{Bounds: localBounds.Transform(fullMat), URI: effLinkURI, TargetPage: -1})
				}
			}
			return
		}
		var shapePath gfxgo.Path
		if el.CustomGeometry != nil {
			if cg := pptxCustomGeometryFromPublic(el.CustomGeometry); cg != nil {
				shapePath = buildCustomGeometry(*cg, xf.W, xf.H)
			}
		} else if el.CustomPath != nil && !el.CustomPath.Empty() {
			shapePath = *el.CustomPath
		} else if el.PresetGeometry != "" && el.PresetGeometry != "rect" {
			shapePath = buildPresetGeometry(el.PresetGeometry, xf.W, xf.H, el.AdjustValues)
		}
		clipPath := shapePath
		hasOverflowFillRect := !el.ImageFillRect.Empty() && (el.ImageFillRect.Min.X < -1e-6 || el.ImageFillRect.Min.Y < -1e-6 || el.ImageFillRect.Max.X > 1+1e-6 || el.ImageFillRect.Max.Y > 1+1e-6)
		if clipPath.Empty() && hasOverflowFillRect {
			var pb gfxgo.PathBuilder
			pb.AddRect(localBounds)
			clipPath = pb.Build()
		}
		needClip := !clipPath.Empty()
		outerEffects := needClip && el.Effects != nil
		var imgEffects *SceneEffects
		if !outerEffects {
			imgEffects = el.Effects
		}
		if outerEffects {
			scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: gfxgo.Identity(), Effects: el.Effects})
		}
		if el.Fill != nil && el.Fill.Kind != ScenePaintNone {
			bgPath := shapePath
			if bgPath.Empty() {
				var pb gfxgo.PathBuilder
				pb.AddRect(localBounds)
				bgPath = pb.Build()
			}
			bgPaint := pptxResolveShapePaintForRender(*el.Fill, localBounds, &bgPath)
			scene.AddPath(&ScenePath{Path: bgPath, Fill: bgPaint, FillRule: gfxgo.FillNonZero, Matrix: mat, Opacity: 1})
		}
		if needClip {
			scene.PushClip(&SceneClip{Path: clipPath, Rule: gfxgo.FillNonZero, Matrix: mat})
		}
		if el.ImageTile {
			tp := ImageScenePaint(imgData, imgFmt, localBounds)
			tp.Crop = el.Crop
			tp.Tile = true
			tp.TileScaleX = el.ImageTileScaleX
			tp.TileScaleY = el.ImageTileScaleY
			tp.TileOffsetX = el.ImageTileOffsetX
			tp.TileOffsetY = el.ImageTileOffsetY
			tp.TileFlip = el.ImageTileFlip
			tp.TileAlign = el.ImageTileAlign
			tp.ImageEffects = el.ImageEffects
			var pb gfxgo.PathBuilder
			pb.AddRect(localBounds)
			scene.AddPath(&ScenePath{Path: pb.Build(), Fill: tp, FillRule: gfxgo.FillNonZero, Matrix: mat, Opacity: 1, Effects: imgEffects})
		} else {
			drawBounds := localBounds
			if !el.ImageFillRect.Empty() {
				drawBounds = gfxgo.Rect{
					Min: gfxgo.Pt(el.ImageFillRect.Min.X*xf.W, el.ImageFillRect.Min.Y*xf.H),
					Max: gfxgo.Pt(el.ImageFillRect.Max.X*xf.W, el.ImageFillRect.Max.Y*xf.H),
				}
			}
			scene.AddImage(&SceneImage{
				Data:         imgData,
				Format:       imgFmt,
				Bounds:       drawBounds,
				Crop:         el.Crop,
				Matrix:       mat,
				Opacity:      1,
				Alt:          el.Name,
				ImageEffects: el.ImageEffects,
				Effects:      imgEffects,
				Scene3D:      pptxCloneDrawing3DScenePtr(el.Scene3D),
				Shape3D:      pptxCloneDrawing3DShapePtr(el.Shape3D),
			})
		}
		if needClip {
			scene.PopClip()
		}
		if el.Stroke != nil && el.Stroke.Paint.Kind != ScenePaintNone && el.Stroke.Width > 0 {
			strokePath := shapePath
			if strokePath.Empty() {
				var pb gfxgo.PathBuilder
				pb.AddRect(localBounds)
				strokePath = pb.Build()
			}
			scene.AddPath(&ScenePath{Path: strokePath, Stroke: el.Stroke, Matrix: mat, Opacity: 1})
		}
		if outerEffects {
			scene.PopGroup()
		}
		if effLinkURI != "" {
			scene.Links = append(scene.Links, SceneLink{Bounds: localBounds.Transform(fullMat), URI: effLinkURI, TargetPage: -1})
		}
	case "table":
		if el.Table == nil || len(el.Table.Rows) == 0 {
			return
		}
		*tableSeq++
		xf, sx, sy := pptxMapTransformByGroupScale(makeXF(el.Bounds), grpScale)
		effTbl := pptxResolveDirectTableForRender(pptxScaleTableDimensions(el.Table, sx, sy), th, clrMap, tblStyles, defTblStyleID, master, defaultTxStyle)
		if math.Abs(xf.Rot) > 1e-6 || xf.FlipH || xf.FlipV || parentFlipH || parentFlipV || grpScale.active {
			mat := pptxUnflippedTransformMatrix(xf, grpScale, parentFlipH, parentFlipV)
			worldMat := mat
			if !parentMat.IsZero() && !parentMat.IsIdentity() {
				worldMat = parentMat.Mul(mat)
			}
			pptxRenderTableToSceneWithMatrices(scene, fonts, effTbl, gfxgo.RectXYWH(0, 0, xf.W, xf.H), mat, worldMat, *tableSeq)
		} else {
			pptxRenderTableToSceneWithMatrices(scene, fonts, effTbl, gfxgo.RectXYWH(xf.X, xf.Y, xf.W, xf.H), gfxgo.Identity(), parentMat, *tableSeq)
		}
	case "chart":
		if el.Chart == nil {
			return
		}
		xf, _, _ := pptxMapTransformByGroupScale(makeXF(el.Bounds), grpScale)
		if xf.W <= 0 || xf.H <= 0 {
			return
		}
		chartXML := buildChartSpaceXML(el.Chart)
		if len(chartXML) == 0 {
			return
		}
		_, _, _, isEx := chartPartMeta(el.Chart)
		styleXML, colorXML := chartResolveAuxStyleParts(el.Chart, isEx)
		mat := pptxUnflippedTransformMatrix(xf, grpScale, parentFlipH, parentFlipV)
		elems := renderChartXMLWithStylesToSceneElements(chartXML, styleXML, colorXML, th, clrMap, fonts, gfxgo.RectXYWH(0, 0, xf.W, xf.H), nil, nil)
		if len(elems) > 0 {
			scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: mat, Effects: cloneSceneEffectsPtr(el.Effects)})
			scene.Elements = append(scene.Elements, elems...)
			scene.PopGroup()
		}
	case "smartart":
		if el.SmartArt == nil {
			return
		}
		xf, _, _ := pptxMapTransformByGroupScale(makeXF(el.Bounds), grpScale)
		if xf.W <= 0 || xf.H <= 0 {
			return
		}
		mat := pptxUnflippedTransformMatrix(xf, grpScale, parentFlipH, parentFlipV)
		elems := renderSmartArtPartsToSceneElements(el.SmartArt, th, clrMap, fonts, gfxgo.RectXYWH(0, 0, xf.W, xf.H))
		if len(elems) > 0 {
			scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: mat, Effects: cloneSceneEffectsPtr(el.Effects)})
			scene.Elements = append(scene.Elements, elems...)
			scene.PopGroup()
		}
	case "ole":
		xf, _, _ := pptxMapTransformByGroupScale(makeXF(el.Bounds), grpScale)
		if xf.W <= 0 || xf.H <= 0 {
			return
		}
		mat := dmlTransformMatrix(xf)
		if len(el.ImageData) > 0 {
			scene.AddImage(&SceneImage{
				Data:    el.ImageData,
				Format:  el.ImageFormat,
				Bounds:  gfxgo.RectXYWH(0, 0, xf.W, xf.H),
				Crop:    el.Crop,
				Matrix:  mat,
				Opacity: 1,
				Alt:     el.Name,
			})
			return
		}
		if len(el.oleFallbackElems) > 0 {
			scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: mat})
			scene.Elements = append(scene.Elements, el.oleFallbackElems...)
			scene.PopGroup()
		}
	case "graphicFrame":
		xf, _, _ := pptxMapTransformByGroupScale(makeXF(el.Bounds), grpScale)
		resolveDirectRel := func(rid string) (string, []byte, bool) {
			for _, rel := range el.rawRels {
				if rel.ID == rid {
					target := cleanOPCPartPath(pptxResolveOPCTarget(el.srcPartPath, rel.Target))
					if pt, ok := pptxLookupRawPart(el.rawParts, target, rid); ok {
						return target, pt.Data, true
					}
					return target, nil, target != ""
				}
			}
			return "", nil, false
		}
		pptxRenderModernGraphicFrame(scene, fonts, el, xf, grpScale, resolveDirectRel)
		return
	default:
		xf, mat, _, _, hasShear := pptxGroupScaledMatrix(makeXF(el.Bounds), grpScale)
		if xf.W <= 0 && xf.H <= 0 {
			return
		}
		sp := dmlShapeProps{
			HasTransform: true,
			Transform:    xf,
			PresetGeom:   el.PresetGeometry,
			AdjustValues: el.AdjustValues,
			CustomGeom:   pptxCustomGeometryFromPublic(el.CustomGeometry),
			Scene3D:      dmlScene3DFromPublic(el.Scene3D),
			Shape3D:      dmlShape3DFromPublic(el.Shape3D),
		}
		if el.TextAutoFit == "shape" && len(el.Paragraphs) > 0 {
			xf = pptxApplyShapeAutoFit(xf, sp, el, fonts)
			sp.Transform = xf
			if !hasShear {
				mat = dmlTransformMatrix(xf)
			}
		}
		fullMat := mat
		if !parentMat.IsZero() && !parentMat.IsIdentity() {
			fullMat = parentMat.Mul(mat)
		}
		effFillPtr := el.Fill
		if el.UseGroupFill && grpScale.hasGrpFill && grpScale.grpPaint != nil {
			gp := *grpScale.grpPaint
			if !grpScale.grpBounds.Empty() && (gp.Kind == ScenePaintLinear || gp.Kind == ScenePaintRadial || gp.Kind == ScenePaintPathGradient || gp.Kind == ScenePaintImage) {
				childToGroup := mat
				if !grpScale.toGroupMat.IsZero() && !grpScale.toGroupMat.IsIdentity() {
					childToGroup = grpScale.toGroupMat.Mul(mat)
				}
				if inv, ok := childToGroup.Invert(); ok {
					switch gp.Kind {
					case ScenePaintLinear:
						gp.Start = inv.TransformPoint(gp.Start)
						gp.End = inv.TransformPoint(gp.End)
					case ScenePaintRadial:
						gp.Start = inv.TransformPoint(gp.Start)
						gp.End = inv.TransformPoint(gp.End)
						a := inv.AffineParams()
						sc := 0.5 * (math.Hypot(a[0], a[1]) + math.Hypot(a[2], a[3]))
						if sc > 1e-6 {
							gp.Radius *= sc
							gp.StartRadius *= sc
						}
						gp.Bounds = grpScale.grpBounds.Transform(inv)
					case ScenePaintPathGradient, ScenePaintImage:
						gp.Bounds = grpScale.grpBounds.Transform(inv)
					}
				}
			}
			effFillPtr = &gp
		}
		hasFill := effFillPtr != nil && effFillPtr.Kind != ScenePaintNone
		hasStroke := el.Stroke != nil && el.Stroke.Paint.Kind != ScenePaintNone && el.Stroke.Width > 0
		if hasFill || hasStroke || el.Effects != nil || dmlHas3DSceneOrShape(sp.Scene3D, sp.Shape3D) {
			var parts []dmlGeomPathPart
			if sp.CustomGeom != nil {
				parts = buildCustomGeometryParts(*sp.CustomGeom, xf.W, xf.H)
			} else if el.CustomPath != nil && !el.CustomPath.Empty() {
				parts = []dmlGeomPathPart{{Path: *el.CustomPath, FillMode: "norm", Stroke: true}}
			} else {
				preset := el.PresetGeometry
				if preset == "" {
					if el.IsConnector {
						preset = "straightConnector1"
					} else {
						preset = "rect"
					}
				}
				parts = buildPresetGeometryParts(preset, xf.W, xf.H, el.AdjustValues)
			}
			mergedPath := mergeGeomPartsPath(parts)
			if !mergedPath.Empty() {
				baseFill := ScenePaint{Kind: ScenePaintNone}
				if hasFill {
					baseFill = pptxResolveShapePaintForRender(*effFillPtr, gfxgo.RectXYWH(0, 0, xf.W, xf.H), &mergedPath)
				}
				var back3D, front3D []SceneElement
				use3DFrontProj := dmlScene3DHasProj(sp.Scene3D)
				mergedBounds := mergedPath.Bounds()
				if dmlHas3DSceneOrShape(sp.Scene3D, sp.Shape3D) {
					if extrudePath := mergeGeomPartsPathForExtrusion(parts); !extrudePath.Empty() {
						back3D, front3D = dmlBuild3DExtrusionElements(extrudePath, baseFill, sp.Shape3D, sp.Scene3D, mat, th, clrMap, nil)
					}
				}
				scene.Elements = append(scene.Elements, back3D...)
				var stPtr *SceneStroke
				var headEnd, tailEnd dmlLineEnd
				if hasStroke {
					stPtr = el.Stroke
					if el.Stroke.HeadEnd != nil {
						headEnd = dmlLineEnd{Type: el.Stroke.HeadEnd.Type, Width: el.Stroke.HeadEnd.Width, Length: el.Stroke.HeadEnd.Length, Cap: el.Stroke.Cap}
					}
					if el.Stroke.TailEnd != nil {
						tailEnd = dmlLineEnd{Type: el.Stroke.TailEnd.Type, Width: el.Stroke.TailEnd.Width, Length: el.Stroke.TailEnd.Length, Cap: el.Stroke.Cap}
					}
				}
				hasHead := stPtr != nil && isArrowLineEnd(headEnd)
				hasTail := stPtr != nil && isArrowLineEnd(tailEnd)
				var headTip, headDir, tailTip, tailDir gfxgo.Point
				hasTangents := false
				if hasHead || hasTail {
					headTip, headDir, tailTip, tailDir, hasTangents = pathEndTangents(mergedPath)
				}
				shapeElems := make([]SceneElement, 0, len(parts)+2)
				for idx, part := range parts {
					if part.Path.Empty() {
						continue
					}
					partFill := applyGeomPartFillMode(baseFill, part.FillMode)
					var partStroke *SceneStroke
					if part.Stroke && stPtr != nil {
						partStroke = stPtr
					}
					if partFill.Kind == ScenePaintNone && partStroke == nil {
						continue
					}
					drawPath := part.Path
					if partStroke != nil && len(parts) == 1 && hasTangents && (hasHead || hasTail) {
						headTrim, tailTrim := 0.0, 0.0
						if hasHead {
							headTrim = arrowShortenLength(headEnd, stPtr.Width)
						}
						if hasTail {
							tailTrim = arrowShortenLength(tailEnd, stPtr.Width)
						}
						if headTrim > 0 || tailTrim > 0 {
							drawPath = trimOpenPathEnds(drawPath, headTrim, tailTrim)
						}
					}
					if use3DFrontProj {
						drawPath = dmlProject3DFrontPathWithZ(drawPath, sp.Scene3D, sp.Shape3D.Z, mergedBounds)
					}
					var partEff *SceneEffects
					if el.Effects != nil && len(parts) == 1 && idx == 0 && !hasHead && !hasTail {
						partEff = el.Effects
					}
					shapeElems = append(shapeElems, SceneElement{
						Kind: SceneElementPath,
						Path: &ScenePath{
							Path:     drawPath,
							Fill:     partFill,
							FillRule: gfxgo.FillNonZero,
							Stroke:   partStroke,
							Matrix:   mat,
							Opacity:  1,
							Effects:  partEff,
						},
					})
				}
				if stPtr != nil && hasTangents && (hasHead || hasTail) {
					appendArrow := func(tip, dir gfxgo.Point, endSpec dmlLineEnd) {
						arrow, strokeOnly := buildLineArrowHeadEx(tip, dir, endSpec, stPtr.Width)
						if arrow.Empty() {
							return
						}
						if use3DFrontProj {
							arrow = dmlProject3DFrontPathWithZ(arrow, sp.Scene3D, sp.Shape3D.Z, mergedBounds)
						}
						if strokeOnly {
							shapeElems = append(shapeElems, SceneElement{
								Kind: SceneElementPath,
								Path: &ScenePath{
									Path: arrow,
									Stroke: &SceneStroke{
										Paint:      stPtr.Paint,
										Width:      stPtr.Width,
										Cap:        gfxgo.CapRound,
										Join:       gfxgo.JoinMiter,
										MiterLimit: 8.0,
									},
									Matrix:  mat,
									Opacity: 1,
								},
							})
							return
						}
						shapeElems = append(shapeElems, SceneElement{
							Kind: SceneElementPath,
							Path: &ScenePath{
								Path:     arrow,
								Fill:     stPtr.Paint,
								FillRule: gfxgo.FillNonZero,
								Matrix:   mat,
								Opacity:  1,
							},
						})
					}
					if hasHead {
						appendArrow(headTip, headDir, headEnd)
					}
					if hasTail {
						appendArrow(tailTip, tailDir, tailEnd)
					}
				}
				if el.Effects != nil && len(shapeElems) > 0 && !(len(shapeElems) == 1 && shapeElems[0].Kind == SceneElementPath && shapeElems[0].Path != nil && shapeElems[0].Path.Effects == el.Effects) {
					scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: gfxgo.Identity(), Effects: el.Effects})
					scene.Elements = append(scene.Elements, shapeElems...)
					scene.PopGroup()
				} else {
					scene.Elements = append(scene.Elements, shapeElems...)
				}
				scene.Elements = append(scene.Elements, front3D...)
			}
		}
		if len(el.Paragraphs) > 0 {
			textRect := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
			if sp.CustomGeom != nil {
				if tr, ok := sp.CustomGeom.textRect(xf.W, xf.H); ok && !tr.Empty() {
					textRect = tr
				}
			} else if el.PresetGeometry != "" && el.PresetGeometry != "rect" && el.CustomPath == nil {
				if tr := presetTextRect(el.PresetGeometry, xf.W, xf.H, el.AdjustValues); !tr.Empty() {
					textRect = tr
				}
			}
			textMat, worldRot := pptxTextBoxTransformMatrix(xf, textRect, grpScale, parentFlipH, parentFlipV)
			textFullMat := textMat
			if !parentMat.IsZero() && !parentMat.IsIdentity() {
				textFullMat = parentMat.Mul(textMat)
			}
			pad := el.TextPadding
			if !el.HasExplicitTextPadding && pad == [4]float64{} && el.Kind == "shape" {
				pad = [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR}
			}
			vAlign := el.TextVerticalAlign
			if vAlign == "" {
				vAlign = "top"
			}
			fontScale := el.TextFontScale
			if fontScale <= 0 {
				fontScale = 1.0
			}
			preferCached := el.hasXMLAutofitScale && pptxParagraphsPlainText(el.Paragraphs) == el.xmlParasTextSnap
			tbOpts := pptxTextBoxOptions{
				padding:             pad,
				vAlign:              vAlign,
				wrap:                pptxElemTextWrap(el),
				vert:                el.TextDirection,
				rot:                 el.TextRotation,
				anchorCtr:           el.TextAnchorCenter,
				numCol:              el.TextColumnCount,
				spcCol:              el.TextColumnSpacing,
				autoFit:             el.TextAutoFit,
				fontScale:           fontScale,
				lnSpcRed:            el.TextLineSpacingReduction,
				preferCachedScale:   preferCached,
				hasExplicitLnSpcRed: el.hasExplicitLnSpcRed,
				upright:             el.TextUpright,
				cumRot:              worldRot,
				textWarp:            el.TextWarp,
				textWarpAdj:         el.TextWarpAdjusts,
				vertOverflow:        el.TextVerticalOverflow,
				horzOverflow:        el.TextHorizontalOverflow,
				spcFirstLastPara:    el.TextSpaceFirstLastParagraph != nil && *el.TextSpaceFirstLastParagraph,
				rtlCol:              el.TextRTLColumns,
				fromWordArt:         el.TextFromWordArt,
				compatLnSpc:         el.TextCompatibleLineSpacing,
				hasFlatTx:           el.TextFlatZ != nil,
				forceAA:             el.TextForceAntiAlias,
				bodyScene3D:         dmlScene3DFromPublic(el.TextScene3D),
				bodyShape3D:         dmlShape3DFromPublic(el.TextShape3D),
				theme:               th,
				clrMap:              clrMap,
			}
			if grpScale.hasGrpFill && grpScale.grpPaint != nil {
				textToGrp := textMat
				if !grpScale.toGroupMat.IsZero() && !grpScale.toGroupMat.IsIdentity() {
					textToGrp = grpScale.toGroupMat.Mul(textMat)
				}
				tbOpts.grpFillPaint = grpScale.grpPaint
				tbOpts.grpFillBounds = grpScale.grpBounds
				tbOpts.textToGroupMat = textToGrp
			}
			paras := pptxResolveDirectAutoBullets(el.Paragraphs)
			pptxRenderTextBox(scene, fonts, textRect.Width(), textRect.Height(), tbOpts, paras, textMat, textFullMat, effLinkURI, "", 0, 0)
		} else if effLinkURI != "" {
			scene.Links = append(scene.Links, SceneLink{Bounds: gfxgo.RectXYWH(0, 0, xf.W, xf.H).Transform(fullMat), URI: effLinkURI, TargetPage: -1})
		}
	}
}

// pptxEvalDirectFieldsInParas 按当前幻灯片实时页码与页眉页脚文本求值段落中的全部动态字段(slidenum/datetime*/footer/header)
// 入参: paras 原始段落切片, slideNumStr 实时幻灯片页码文本, hfTexts 页眉页脚文本映射, now 当前时间
// 返回: []SlideParagraph 求值后的段落切片, bool 是否发生替换拷贝
func pptxEvalDirectFieldsInParas(paras []SlideParagraph, slideNumStr string, hfTexts map[string]string, now time.Time) ([]SlideParagraph, bool) {
	found := false
	for pi := range paras {
		for ri := range paras[pi].Runs {
			ft := strings.ToLower(strings.TrimSpace(paras[pi].Runs[ri].FieldType))
			if ft == "slidenum" || ft == "footer" || ft == "header" || strings.HasPrefix(ft, "datetime") {
				found = true
				break
			}
		}
		if found {
			break
		}
	}
	if !found {
		return paras, false
	}
	out := pptxCloneParagraphs(paras)
	for pi := range out {
		for ri := range out[pi].Runs {
			ft := strings.ToLower(strings.TrimSpace(out[pi].Runs[ri].FieldType))
			switch {
			case ft == "slidenum":
				out[pi].Runs[ri].Text = slideNumStr
			case strings.HasPrefix(ft, "datetime"):
				if strings.TrimSpace(out[pi].Runs[ri].Text) == "" {
					if v := hfTexts["dt"]; v != "" {
						out[pi].Runs[ri].Text = v
					} else {
						out[pi].Runs[ri].Text = pptxFormatDateTimeField(ft, now)
					}
				}
			case ft == "footer":
				if strings.TrimSpace(out[pi].Runs[ri].Text) == "" {
					if v := hfTexts["ftr"]; v != "" {
						out[pi].Runs[ri].Text = v
					}
				}
			case ft == "header":
				if strings.TrimSpace(out[pi].Runs[ri].Text) == "" {
					if v := hfTexts["hdr"]; v != "" {
						out[pi].Runs[ri].Text = v
					}
				}
			}
		}
	}
	return out, true
}

// pptxEvalDirectFieldsInElement 递归按当前幻灯片页码与页眉页脚求值元素及其组合子元素与表格内的全部动态字段
// 入参: el 待渲染幻灯片元素, slideNumStr 实时幻灯片页码文本, hfTexts 页眉页脚文本映射, now 当前时间
// 返回: SlideElement 求值后的幻灯片元素副本
func pptxEvalDirectFieldsInElement(el SlideElement, slideNumStr string, hfTexts map[string]string, now time.Time) SlideElement {
	if len(el.Paragraphs) > 0 {
		if paras, changed := pptxEvalDirectFieldsInParas(el.Paragraphs, slideNumStr, hfTexts, now); changed {
			el.Paragraphs = paras
		}
	}
	if el.Kind == "group" && len(el.Children) > 0 {
		children := make([]SlideElement, len(el.Children))
		for i := range el.Children {
			children[i] = pptxEvalDirectFieldsInElement(el.Children[i], slideNumStr, hfTexts, now)
		}
		el.Children = children
	}
	if el.Kind == "table" && el.Table != nil && len(el.Table.Rows) > 0 {
		hasDyn := false
		for r := range el.Table.Rows {
			for c := range el.Table.Rows[r] {
				for pi := range el.Table.Rows[r][c].Paragraphs {
					for ri := range el.Table.Rows[r][c].Paragraphs[pi].Runs {
						ft := strings.ToLower(strings.TrimSpace(el.Table.Rows[r][c].Paragraphs[pi].Runs[ri].FieldType))
						if ft == "slidenum" || ft == "footer" || ft == "header" || strings.HasPrefix(ft, "datetime") {
							hasDyn = true
							break
						}
					}
					if hasDyn {
						break
					}
				}
				if hasDyn {
					break
				}
			}
			if hasDyn {
				break
			}
		}
		if hasDyn {
			tbl := pptxCloneTable(el.Table)
			for r := range tbl.Rows {
				for c := range tbl.Rows[r] {
					if paras, changed := pptxEvalDirectFieldsInParas(tbl.Rows[r][c].Paragraphs, slideNumStr, hfTexts, now); changed {
						tbl.Rows[r][c].Paragraphs = paras
						tbl.Rows[r][c].Text = pptxParagraphsPlainText(paras)
					}
				}
			}
			el.Table = tbl
		}
	}
	return el
}

// pptxMatchDirectPlaceholder 按占位符类型兼容规则与""=="0"默认idx回退在母版或版式占位符列表中匹配继承模板
// 入参: list 候选占位符列表, phType 占位符类型, phIdx 占位符索引
// 返回: *SlideElement 匹配的占位符模板指针，未命中返回nil
func pptxMatchDirectPlaceholder(list []*SlideElement, phType, phIdx string) *SlideElement {
	if len(list) == 0 || (phType == "" && phIdx == "") {
		return nil
	}
	targetType := pptxEffectivePHType(phType)
	if phIdx != "" {
		if phType != "" {
			for _, cand := range list {
				if cand != nil && cand.PlaceholderIndex == phIdx && pptxEffectivePHType(cand.Placeholder) == targetType {
					return cand
				}
			}
		}
		for _, cand := range list {
			if cand != nil && cand.PlaceholderIndex == phIdx && pptxPlaceholderTypeCompatible(phType, cand.Placeholder, true) {
				return cand
			}
		}
		if phIdx == "0" {
			for _, cand := range list {
				if cand != nil && pptxEffectivePHIdx(cand.PlaceholderIndex) == "0" && pptxPlaceholderTypeCompatible(phType, cand.Placeholder, false) {
					return cand
				}
			}
		}
	} else {
		for _, cand := range list {
			if cand != nil && pptxEffectivePHIdx(cand.PlaceholderIndex) == "0" && pptxEffectivePHType(cand.Placeholder) == targetType {
				return cand
			}
		}
	}
	for _, cand := range list {
		if cand != nil && pptxEffectivePHType(cand.Placeholder) == targetType {
			return cand
		}
	}
	if targetType == "ctrTitle" {
		for _, cand := range list {
			if cand != nil && strings.EqualFold(cand.Placeholder, "title") {
				return cand
			}
		}
	} else if targetType == "title" {
		for _, cand := range list {
			if cand != nil && strings.EqualFold(cand.Placeholder, "ctrTitle") {
				return cand
			}
		}
	}
	switch targetType {
	case "pic", "tbl", "chart", "dgm", "clipArt", "media", "body", "subTitle":
		for _, cand := range list {
			if cand != nil && (strings.EqualFold(cand.Placeholder, "obj") || cand.Placeholder == "") {
				return cand
			}
		}
	}
	switch targetType {
	case "pic", "tbl", "chart", "dgm", "clipArt", "media", "subTitle", "obj":
		for _, cand := range list {
			if cand != nil && strings.EqualFold(cand.Placeholder, "body") {
				return cand
			}
		}
	}
	return nil
}

// pptxMergeDirectLevelStyle 将基础层级样式(Default)与指定层级样式逐字段合并（子级空字段精准回退至Default）
// 入参: base 默认基础层级样式(Default), ovr 指定大纲层级样式(Levels[lvl])
// 返回: *SlideTextLevelStyle 逐字段合并后的有效层级样式，两者均为空返回nil
func pptxMergeDirectLevelStyle(base, ovr *SlideTextLevelStyle) *SlideTextLevelStyle {
	if base == nil && ovr == nil {
		return nil
	}
	if base == nil {
		return pptxCloneTextLevelStylePtr(ovr)
	}
	eff := pptxCloneTextLevelStylePtr(base)
	if ovr == nil {
		return eff
	}
	if ovr.Align != "" {
		eff.Align = ovr.Align
	}
	if ovr.FontAlign != "" {
		eff.FontAlign = ovr.FontAlign
	}
	if ovr.IndentLeft != 0 {
		eff.IndentLeft = ovr.IndentLeft
	}
	if ovr.IndentRight != 0 {
		eff.IndentRight = ovr.IndentRight
	}
	if ovr.FirstLine != 0 {
		eff.FirstLine = ovr.FirstLine
	}
	if ovr.SpaceBefore != 0 {
		eff.SpaceBefore = ovr.SpaceBefore
		eff.SpaceBeforePct = 0
	} else if ovr.SpaceBeforePct != 0 {
		eff.SpaceBeforePct = ovr.SpaceBeforePct
		eff.SpaceBefore = 0
	}
	if ovr.SpaceAfter != 0 {
		eff.SpaceAfter = ovr.SpaceAfter
		eff.SpaceAfterPct = 0
	} else if ovr.SpaceAfterPct != 0 {
		eff.SpaceAfterPct = ovr.SpaceAfterPct
		eff.SpaceAfter = 0
	}
	if ovr.LineSpacingPt != 0 {
		eff.LineSpacingPt = ovr.LineSpacingPt
		eff.LineSpacing = 0
	} else if ovr.LineSpacing != 0 {
		eff.LineSpacing = ovr.LineSpacing
		eff.LineSpacingPt = 0
	}
	if ovr.BulletNone {
		eff.BulletNone = true
		eff.Bullet = ""
		eff.BulletAutoType = ""
		eff.BulletImage = nil
	} else if len(ovr.BulletImage) > 0 {
		eff.BulletNone = false
		eff.BulletImage = bytes.Clone(ovr.BulletImage)
		eff.BulletImageFormat = ovr.BulletImageFormat
		eff.Bullet = ""
		eff.BulletAutoType = ""
	} else if ovr.BulletAutoType != "" {
		eff.BulletNone = false
		eff.BulletAutoType = ovr.BulletAutoType
		eff.Bullet = ""
		eff.BulletImage = nil
	} else if ovr.Bullet != "" {
		eff.BulletNone = false
		eff.Bullet = ovr.Bullet
		eff.BulletAutoType = ""
		eff.BulletImage = nil
	}
	if ovr.BulletStartAt > 0 {
		eff.BulletStartAt = ovr.BulletStartAt
	}
	if ovr.BulletFont != "" {
		eff.BulletFont = ovr.BulletFont
	}
	if ovr.BulletColor != nil {
		eff.BulletColor = cloneColorPtr(ovr.BulletColor)
	}
	if ovr.BulletSizePct != 0 {
		eff.BulletSizePct = ovr.BulletSizePct
		eff.BulletSizePt = 0
	} else if ovr.BulletSizePt != 0 {
		eff.BulletSizePt = ovr.BulletSizePt
		eff.BulletSizePct = 0
	}
	if len(ovr.TabStops) > 0 {
		eff.TabStops = append([]SlideTabStop(nil), ovr.TabStops...)
	}
	if ovr.RTL != nil {
		eff.RTL = pptxCloneBoolPtr(ovr.RTL)
	}
	if ovr.FontFamily != "" {
		eff.FontFamily = ovr.FontFamily
	}
	if ovr.FontEastAsia != "" {
		eff.FontEastAsia = ovr.FontEastAsia
	}
	if ovr.FontCS != "" {
		eff.FontCS = ovr.FontCS
	}
	if ovr.FontSize > 0 {
		eff.FontSize = ovr.FontSize
	}
	if ovr.Bold != nil {
		eff.Bold = pptxCloneBoolPtr(ovr.Bold)
	}
	if ovr.Italic != nil {
		eff.Italic = pptxCloneBoolPtr(ovr.Italic)
	}
	if ovr.Underline != nil {
		eff.Underline = pptxCloneBoolPtr(ovr.Underline)
	}
	if ovr.UnderlineStyle != "" {
		eff.UnderlineStyle = ovr.UnderlineStyle
	}
	if ovr.UnderlineColor != nil {
		eff.UnderlineColor = cloneColorPtr(ovr.UnderlineColor)
	}
	if ovr.Strikeout != nil {
		eff.Strikeout = pptxCloneBoolPtr(ovr.Strikeout)
	}
	if ovr.DoubleStrike != nil {
		eff.DoubleStrike = pptxCloneBoolPtr(ovr.DoubleStrike)
	}
	if ovr.Cap != "" {
		eff.Cap = ovr.Cap
	}
	if ovr.CharSpacing != 0 {
		eff.CharSpacing = ovr.CharSpacing
	}
	if ovr.Color != nil {
		eff.Color = cloneColorPtr(ovr.Color)
		if ovr.SchemeColor == "" {
			eff.SchemeColor = ""
		}
	}
	if ovr.SchemeColor != "" {
		eff.SchemeColor = ovr.SchemeColor
		if ovr.Color == nil {
			eff.Color = nil
		}
	}
	if ovr.Stroke != nil {
		eff.Stroke = cloneSceneStrokePtr(ovr.Stroke)
	}
	if ovr.Effects != nil {
		eff.Effects = cloneSceneEffectsPtr(ovr.Effects)
	}
	return eff
}

// pptxResolveDirectAutoBullets 为内存直连渲染路径中声明BulletAutoType且未手填Bullet的段落实时计算自动编号字符串
// 入参: paras 原始段落切片
// 返回: []SlideParagraph 补齐实时自动编号后的段落切片
func pptxResolveDirectAutoBullets(paras []SlideParagraph) []SlideParagraph {
	need := false
	for i := range paras {
		p := &paras[i]
		if !p.BulletNone && p.Bullet == "" && p.BulletAutoType != "" && len(p.BulletImage) == 0 {
			need = true
			break
		}
	}
	if !need {
		return paras
	}
	out := pptxCloneParagraphs(paras)
	var counters [9]int
	var started [9]bool
	var lastTypes [9]string
	for pi := range out {
		p := &out[pi]
		lvl := p.Level
		if lvl < 0 {
			lvl = 0
		} else if lvl > 8 {
			lvl = 8
		}
		for deeper := lvl + 1; deeper < 9; deeper++ {
			counters[deeper] = 0
			started[deeper] = false
			lastTypes[deeper] = ""
		}
		if p.BulletNone || len(p.BulletImage) > 0 || p.BulletAutoType == "" {
			counters[lvl] = 0
			started[lvl] = false
			lastTypes[lvl] = ""
			continue
		}
		if !started[lvl] || lastTypes[lvl] != p.BulletAutoType || (p.BulletStartAt > 0 && !p.inheritedBulletStart) {
			startAt := p.BulletStartAt
			if startAt <= 0 {
				startAt = 1
			}
			counters[lvl] = startAt
			started[lvl] = true
			lastTypes[lvl] = p.BulletAutoType
		} else {
			counters[lvl]++
		}
		if p.Bullet == "" {
			p.Bullet = pptxFormatAutoNum(p.BulletAutoType, counters[lvl])
		}
	}
	return out
}

// pptxApplyDirectTextLevelStyle 将文本样式链指定大纲层级（逐字段回退至Default）应用为段落与文本片段的缺省样式
// 入参: paras 待应用样式的段落切片, sty 文本样式链指针, th 生效主题数据, clrMap 颜色映射表
// 返回: []SlideParagraph 补齐默认样式后的段落切片
func pptxApplyDirectTextLevelStyle(paras []SlideParagraph, sty *SlideTextStyle, th *themeData, clrMap map[string]string) []SlideParagraph {
	if len(paras) == 0 || sty == nil {
		return paras
	}
	out := pptxCloneParagraphs(paras)
	for pi := range out {
		p := &out[pi]
		lvl := p.Level
		if lvl < 0 {
			lvl = 0
		} else if lvl > 8 {
			lvl = 8
		}
		ls := pptxMergeDirectLevelStyle(sty.Default, sty.Levels[lvl])
		if ls == nil {
			continue
		}
		if p.Align == "" && ls.Align != "" {
			p.Align = ls.Align
		}
		if p.FontAlign == "" && ls.FontAlign != "" {
			p.FontAlign = ls.FontAlign
		}
		if p.IndentLeft == 0 && ls.IndentLeft != 0 {
			p.IndentLeft = ls.IndentLeft
		}
		if p.IndentRight == 0 && ls.IndentRight != 0 {
			p.IndentRight = ls.IndentRight
		}
		if p.FirstLine == 0 && ls.FirstLine != 0 {
			p.FirstLine = ls.FirstLine
		}
		baseFS := ls.FontSize
		for ri := range p.Runs {
			if p.Runs[ri].FontSize > 0 {
				baseFS = p.Runs[ri].FontSize
				break
			}
		}
		if baseFS <= 0 {
			baseFS = 18.0
		}
		if p.SpaceBefore == 0 && p.SpaceBeforePct == 0 {
			if ls.SpaceBefore != 0 {
				p.SpaceBefore = ls.SpaceBefore
			} else if ls.SpaceBeforePct != 0 {
				p.SpaceBefore = ls.SpaceBeforePct * baseFS
				p.SpaceBeforePct = ls.SpaceBeforePct
				p.spaceBeforeSnap = p.SpaceBefore
			}
		}
		if p.SpaceAfter == 0 && p.SpaceAfterPct == 0 {
			if ls.SpaceAfter != 0 {
				p.SpaceAfter = ls.SpaceAfter
			} else if ls.SpaceAfterPct != 0 {
				p.SpaceAfter = ls.SpaceAfterPct * baseFS
				p.SpaceAfterPct = ls.SpaceAfterPct
				p.spaceAfterSnap = p.SpaceAfter
			}
		}
		if p.LineSpacing == 0 && p.LineSpacingPt == 0 {
			if ls.LineSpacingPt != 0 {
				p.LineSpacingPt = ls.LineSpacingPt
			} else if ls.LineSpacing != 0 {
				p.LineSpacing = ls.LineSpacing
			}
		}
		if len(p.TabStops) == 0 && len(ls.TabStops) > 0 {
			p.TabStops = append([]SlideTabStop(nil), ls.TabStops...)
		}
		if ls.RTL != nil && !p.hasExplicitRTL && !p.RTL {
			p.RTL = *ls.RTL
			p.hasExplicitRTL = true
		}
		if !p.BulletNone && p.Bullet == "" && p.BulletAutoType == "" && len(p.BulletImage) == 0 {
			if ls.BulletNone {
				p.BulletNone = true
			} else if len(ls.BulletImage) > 0 {
				p.BulletImage = bytes.Clone(ls.BulletImage)
				p.BulletImageFormat = ls.BulletImageFormat
			} else if ls.BulletAutoType != "" {
				p.BulletAutoType = ls.BulletAutoType
				if p.BulletStartAt == 0 && ls.BulletStartAt > 0 {
					p.BulletStartAt = ls.BulletStartAt
					p.inheritedBulletStart = true
				}
				if p.BulletFont == "" {
					p.BulletFont = ls.BulletFont
				}
				if p.BulletColor == nil && ls.BulletColor != nil {
					p.BulletColor = cloneColorPtr(ls.BulletColor)
				}
			} else if ls.Bullet != "" {
				p.Bullet = ls.Bullet
				if p.BulletFont == "" {
					p.BulletFont = ls.BulletFont
				}
				if p.BulletColor == nil && ls.BulletColor != nil {
					p.BulletColor = cloneColorPtr(ls.BulletColor)
				}
			}
		}
		if p.BulletSizePct == 0 && p.BulletSizePt == 0 {
			if ls.BulletSizePct != 0 {
				p.BulletSizePct = ls.BulletSizePct
			} else if ls.BulletSizePt != 0 {
				p.BulletSizePt = ls.BulletSizePt
			}
		}
		if p.BulletStartAt == 0 && ls.BulletStartAt > 0 {
			p.BulletStartAt = ls.BulletStartAt
			p.inheritedBulletStart = true
		}
		var resolvedClr *gfxgo.Color
		if ls.Color != nil {
			resolvedClr = cloneColorPtr(ls.Color)
		} else if ls.SchemeColor != "" && th != nil {
			if c, ok := th.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: ls.SchemeColor}, clrMap, nil); ok {
				resolvedClr = &c
			}
		}
		for ri := range p.Runs {
			rn := &p.Runs[ri]
			if rn.FontFamily == "" && ls.FontFamily != "" {
				rn.FontFamily = ls.FontFamily
			}
			if rn.FontEastAsia == "" && ls.FontEastAsia != "" {
				rn.FontEastAsia = ls.FontEastAsia
			}
			if rn.FontCS == "" && ls.FontCS != "" {
				rn.FontCS = ls.FontCS
			}
			if rn.FontSize <= 0 && ls.FontSize > 0 {
				rn.FontSize = ls.FontSize
			}
			if ls.Bold != nil && !rn.ExplicitBold && !rn.Bold {
				rn.Bold = *ls.Bold
				rn.ExplicitBold = true
			}
			if ls.Italic != nil && !rn.ExplicitItalic && !rn.Italic {
				rn.Italic = *ls.Italic
				rn.ExplicitItalic = true
			}
			if ls.Underline != nil && !rn.hasExplicitUnderline && !rn.Underline && rn.UnderlineStyle == "" {
				rn.Underline = *ls.Underline
				rn.hasExplicitUnderline = true
			}
			if rn.UnderlineStyle == "" && ls.UnderlineStyle != "" {
				rn.UnderlineStyle = ls.UnderlineStyle
			}
			if rn.UnderlineColor == nil && ls.UnderlineColor != nil {
				rn.UnderlineColor = cloneColorPtr(ls.UnderlineColor)
			}
			if ls.Strikeout != nil && !rn.hasExplicitStrike && !rn.Strikeout {
				rn.Strikeout = *ls.Strikeout
				rn.hasExplicitStrike = true
			}
			if ls.DoubleStrike != nil && !rn.hasExplicitDoubleStrike && !rn.DoubleStrike {
				rn.DoubleStrike = *ls.DoubleStrike
				rn.hasExplicitDoubleStrike = true
			}
			if rn.Cap == "" && ls.Cap != "" {
				rn.Cap = ls.Cap
			}
			if rn.CharSpacing == 0 && ls.CharSpacing != 0 {
				rn.CharSpacing = ls.CharSpacing
			}
			if resolvedClr != nil && !rn.NoFill && rn.Fill == nil && isZeroThemeColor(rn.Color) {
				rn.Color = *resolvedClr
			}
			if rn.Stroke == nil && ls.Stroke != nil {
				rn.Stroke = cloneSceneStrokePtr(ls.Stroke)
			}
			if rn.Effects == nil && ls.Effects != nil {
				rn.Effects = cloneSceneEffectsPtr(ls.Effects)
			}
		}
	}
	return out
}

// pptxInheritDirectElementStyle 为内存直连渲染的元素执行母版->版式占位符全量几何/文本属性继承、占位符lstStyle、母版txStyles与Presentation.DefaultTextStyle继承
// 入参: el 待继承元素, master 所属母版指针, layout 所属版式指针, defaultTxStyle 演示文稿默认文本样式链, th 生效主题数据, clrMap 颜色映射表
// 返回: SlideElement 合并占位符与全部文本样式后的元素副本
func pptxInheritDirectElementStyle(el SlideElement, master *SlideMaster, layout *SlideLayout, defaultTxStyle *SlideTextStyle, th *themeData, clrMap map[string]string) SlideElement {
	return pptxInheritDirectElementStyleDepth(el, master, layout, defaultTxStyle, th, clrMap, 0)
}

// pptxInheritDirectElementStyleDepth 带递归深度保护执行内存元素占位符与文本样式链继承
// 入参: el 待继承元素, master 所属母版指针, layout 所属版式指针, defaultTxStyle 演示文稿默认文本样式链, th 生效主题数据, clrMap 颜色映射表, depth 当前组合递归深度
// 返回: SlideElement 合并占位符与全部文本样式后的元素副本
func pptxInheritDirectElementStyleDepth(el SlideElement, master *SlideMaster, layout *SlideLayout, defaultTxStyle *SlideTextStyle, th *themeData, clrMap map[string]string, depth int) SlideElement {
	if depth >= pptxMaxGroupDepth {
		return el
	}
	var mph, lph *SlideElement
	if el.Placeholder != "" || el.PlaceholderIndex != "" {
		reqPHType := el.Placeholder
		if reqPHType == "" {
			reqPHType = pptxInferDirectHFTypeFromFields(el)
		}
		if layout != nil {
			lph = pptxMatchDirectPlaceholder(layout.Placeholders, reqPHType, el.PlaceholderIndex)
		}
		if master != nil {
			effType := reqPHType
			if effType == "" && lph != nil {
				effType = lph.Placeholder
			}
			effIdx := el.PlaceholderIndex
			if effIdx == "" && lph != nil {
				effIdx = lph.PlaceholderIndex
			}
			mph = pptxMatchDirectPlaceholder(master.Placeholders, effType, effIdx)
		}
		inheritFrom := func(src *SlideElement) {
			if src == nil {
				return
			}
			if el.Placeholder == "" {
				el.Placeholder = src.Placeholder
			}
			if el.Bounds.Empty() && !src.Bounds.Empty() {
				el.Bounds = src.Bounds
			}
			if !el.HasExplicitRotation && el.Rotation == 0 && src.Rotation != 0 {
				el.Rotation = src.Rotation
			}
			if !el.HasExplicitFlipH && !el.FlipH && src.FlipH {
				el.FlipH = true
			}
			if !el.HasExplicitFlipV && !el.FlipV && src.FlipV {
				el.FlipV = true
			}
			if el.Fill == nil && src.Fill != nil {
				el.Fill = cloneScenePaintPtr(src.Fill)
			}
			if el.Stroke == nil && src.Stroke != nil {
				el.Stroke = cloneSceneStrokePtr(src.Stroke)
			}
			if el.Effects == nil && src.Effects != nil {
				el.Effects = cloneSceneEffectsPtr(src.Effects)
			}
			if el.StyleRef == nil && src.StyleRef != nil {
				el.StyleRef = pptxCloneShapeStyleRefPtr(src.StyleRef)
			}
			if el.Scene3D == nil && src.Scene3D != nil {
				el.Scene3D = pptxCloneDrawing3DScenePtr(src.Scene3D)
			}
			if el.Shape3D == nil && src.Shape3D != nil {
				el.Shape3D = pptxCloneDrawing3DShapePtr(src.Shape3D)
			}
			if el.PresetGeometry == "" && el.CustomGeometry == nil && el.CustomPath == nil {
				if src.PresetGeometry != "" {
					el.PresetGeometry = src.PresetGeometry
				}
				if len(el.AdjustValues) == 0 && len(src.AdjustValues) > 0 {
					el.AdjustValues = make(map[string]float64, len(src.AdjustValues))
					for k, v := range src.AdjustValues {
						el.AdjustValues[k] = v
					}
				}
				if src.CustomGeometry != nil {
					el.CustomGeometry = pptxCloneCustomGeometry(src.CustomGeometry)
				}
				if src.CustomPath != nil {
					el.CustomPath = pptxClonePathPtr(src.CustomPath)
				}
			} else if len(el.AdjustValues) == 0 && len(src.AdjustValues) > 0 && el.PresetGeometry == src.PresetGeometry {
				el.AdjustValues = make(map[string]float64, len(src.AdjustValues))
				for k, v := range src.AdjustValues {
					el.AdjustValues[k] = v
				}
			}
			if el.TextVerticalAlign == "" && src.TextVerticalAlign != "" {
				el.TextVerticalAlign = src.TextVerticalAlign
			}
			if !el.HasExplicitTextPadding && el.TextPadding == [4]float64{} && src.TextPadding != [4]float64{} {
				el.TextPadding = src.TextPadding
			}
			if el.TextWrap == nil && src.TextWrap != nil {
				el.TextWrap = pptxCloneBoolPtr(src.TextWrap)
			}
			if el.TextDirection == "" && src.TextDirection != "" {
				el.TextDirection = src.TextDirection
			}
			if el.TextRotation == 0 && src.TextRotation != 0 {
				el.TextRotation = src.TextRotation
			}
			if !el.TextAnchorCenter && src.TextAnchorCenter {
				el.TextAnchorCenter = true
			}
			if el.TextColumnCount == 0 && src.TextColumnCount > 0 {
				el.TextColumnCount = src.TextColumnCount
			}
			if el.TextColumnSpacing == 0 && src.TextColumnSpacing != 0 {
				el.TextColumnSpacing = src.TextColumnSpacing
			}
			if el.TextAutoFit == "" && src.TextAutoFit != "" {
				el.TextAutoFit = src.TextAutoFit
			}
			if el.TextFontScale == 0 && src.TextFontScale > 0 {
				el.TextFontScale = src.TextFontScale
			}
			if el.TextLineSpacingReduction == 0 && src.TextLineSpacingReduction != 0 {
				el.TextLineSpacingReduction = src.TextLineSpacingReduction
			}
			if !el.TextUpright && src.TextUpright {
				el.TextUpright = true
			}
			if el.TextWarp == "" && src.TextWarp != "" {
				el.TextWarp = src.TextWarp
				if len(src.TextWarpAdjusts) > 0 {
					el.TextWarpAdjusts = make(map[string]float64, len(src.TextWarpAdjusts))
					for k, v := range src.TextWarpAdjusts {
						el.TextWarpAdjusts[k] = v
					}
				}
			}
			if el.TextVerticalOverflow == "" && src.TextVerticalOverflow != "" {
				el.TextVerticalOverflow = src.TextVerticalOverflow
			}
			if el.TextHorizontalOverflow == "" && src.TextHorizontalOverflow != "" {
				el.TextHorizontalOverflow = src.TextHorizontalOverflow
			}
			if el.TextSpaceFirstLastParagraph == nil && src.TextSpaceFirstLastParagraph != nil {
				el.TextSpaceFirstLastParagraph = pptxCloneBoolPtr(src.TextSpaceFirstLastParagraph)
			}
			if !el.TextRTLColumns && src.TextRTLColumns {
				el.TextRTLColumns = true
			}
			if el.TextScene3D == nil && src.TextScene3D != nil {
				el.TextScene3D = pptxCloneDrawing3DScenePtr(src.TextScene3D)
			}
			if el.TextShape3D == nil && src.TextShape3D != nil {
				el.TextShape3D = pptxCloneDrawing3DShapePtr(src.TextShape3D)
			}
		}
		inheritFrom(lph)
		inheritFrom(mph)
	} else if th != nil {
		el = pptxApplyDirectThemeObjectDefault(el, th, clrMap)
	}
	if el.StyleRef != nil && th != nil {
		pptxApplyDirectShapeStyleRef(&el, th, clrMap)
	}
	if len(el.Paragraphs) > 0 {
		if el.ListStyle != nil {
			el.Paragraphs = pptxApplyDirectTextLevelStyle(el.Paragraphs, el.ListStyle, th, clrMap)
		}
		if lph != nil && lph.ListStyle != nil {
			el.Paragraphs = pptxApplyDirectTextLevelStyle(el.Paragraphs, lph.ListStyle, th, clrMap)
		}
		if mph != nil && mph.ListStyle != nil {
			el.Paragraphs = pptxApplyDirectTextLevelStyle(el.Paragraphs, mph.ListStyle, th, clrMap)
		}
		if master != nil {
			var txSty *SlideTextStyle
			switch strings.ToLower(el.Placeholder) {
			case "title", "ctrtitle":
				txSty = master.TitleStyle
			case "dt", "ftr", "sldnum", "hdr":
				txSty = master.OtherStyle
			case "body", "subtitle", "obj", "tbl", "chart", "clipart", "dgm", "media", "pic":
				txSty = master.BodyStyle
			default:
				if el.Placeholder != "" || el.PlaceholderIndex != "" {
					txSty = master.BodyStyle
				} else {
					txSty = master.OtherStyle
				}
			}
			if txSty != nil {
				el.Paragraphs = pptxApplyDirectTextLevelStyle(el.Paragraphs, txSty, th, clrMap)
			}
		}
		if el.Placeholder == "" && el.PlaceholderIndex == "" && th != nil {
			if odLS := pptxDirectObjectDefaultListStyle(el, th, clrMap); odLS != nil {
				el.Paragraphs = pptxApplyDirectTextLevelStyle(el.Paragraphs, odLS, th, clrMap)
			}
		}
		if defaultTxStyle != nil {
			el.Paragraphs = pptxApplyDirectTextLevelStyle(el.Paragraphs, defaultTxStyle, th, clrMap)
		}
	}
	if el.Kind == "group" && len(el.Children) > 0 {
		children := make([]SlideElement, len(el.Children))
		for i := range el.Children {
			children[i] = pptxInheritDirectElementStyleDepth(el.Children[i], master, layout, defaultTxStyle, th, clrMap, depth+1)
		}
		el.Children = children
	}
	return el
}

// pptxShouldShowComments 合并ReadOption覆盖开关与PresentationViewProperties.ShowComments判断当前渲染是否绘制批注锚点与卡片
// 入参: optShow 可选ReadOption批注开关指针, vp 演示文稿视图属性指针
// 返回: bool 是否在页面场景上渲染批注
func pptxShouldShowComments(optShow *bool, vp *PresentationViewProperties) bool {
	if optShow != nil {
		return *optShow
	}
	if vp != nil && vp.ShowComments != nil {
		return *vp.ShowComments
	}
	return false
}

// pptxRenderCommentsToScene 将幻灯片传统批注与现代线程批注渲染为编号锚点标记与紧凑右侧批注卡片栏
// 入参: scene 目标页面场景, fonts 字体目录, comments 批注切片, slideW 幻灯片宽度(pt), slideH 幻灯片高度(pt), shapeBounds 形状ID到世界包围盒映射表
func pptxRenderCommentsToScene(scene *PageScene, fonts *fontCatalog, comments []SlideComment, slideW, slideH float64, shapeBounds map[uint32]gfxgo.Rect) {
	if scene == nil || len(comments) == 0 || slideW <= 0 || slideH <= 0 {
		return
	}
	if fonts == nil {
		fonts = getDefaultSceneFonts()
	}
	panelW := math.Min(math.Max(slideW*0.24, 150.0), 220.0)
	panelX := slideW - panelW - 8.0
	if panelX < 8.0 {
		panelX = 8.0
		panelW = math.Max(slideW-16.0, 60.0)
	}
	curY := 10.0
	badgeR := 8.5
	badgeFill := SolidScenePaint(rgb8Color(0xF5, 0x9E, 0x0B))
	badgeResolvedFill := SolidScenePaint(rgb8Color(0x10, 0xB9, 0x81))
	badgeStroke := &SceneStroke{Paint: SolidScenePaint(gfxgo.White), Width: 1.2, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound}
	cardFill := SolidScenePaint(gfxgo.Color{R: 1.0, G: 0.992, B: 0.945, A: 0.94})
	cardStroke := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xD9, 0x77, 0x06)), Width: 0.75}
	for i, c := range comments {
		numStr := strconv.Itoa(i + 1)
		ax, ay := c.Position.X, c.Position.Y
		if c.AnchorShapeID > 0 {
			if sb, ok := shapeBounds[c.AnchorShapeID]; ok && !sb.Empty() {
				ax = sb.Max.X - 4.0
				ay = sb.Min.Y + 4.0
			}
		}
		if ax <= 0 && ay <= 0 {
			ax = 16.0 + float64(i%6)*22.0
			ay = 16.0 + float64(i/6)*22.0
		}
		ax = math.Max(badgeR+2.0, math.Min(slideW-badgeR-2.0, ax))
		ay = math.Max(badgeR+2.0, math.Min(slideH-badgeR-2.0, ay))
		isResolved := strings.EqualFold(strings.TrimSpace(c.Status), "resolved") || strings.EqualFold(strings.TrimSpace(c.Status), "closed")
		bFill := badgeFill
		if isResolved {
			bFill = badgeResolvedFill
		}
		var bpb gfxgo.PathBuilder
		bpb.AddCircle(gfxgo.Pt(ax, ay), badgeR)
		scene.AddPath(&ScenePath{Path: bpb.Build(), Fill: bFill, FillRule: gfxgo.FillNonZero, Stroke: badgeStroke, Matrix: gfxgo.Identity(), Opacity: 1})
		numST := buildSceneText(fonts, 0, 0, 8.5, "Calibri", true, false, gfxgo.White, numStr)
		numST.X = ax - numST.Width*0.5
		numST.Y = ay - numST.Height*0.5
		numST.Baseline = numST.Y + numST.Height*0.78
		scene.AddText(numST)
		if curY+32.0 > slideH-8.0 {
			continue
		}
		author := strings.TrimSpace(c.Author)
		if author == "" {
			author = "Author"
		}
		hdrText := "#" + numStr + " " + author
		if isResolved {
			hdrText += " [已解决]"
		}
		bodyText := strings.TrimSpace(c.Text)
		if bodyText == "" && len(c.Paragraphs) > 0 {
			bodyText = strings.TrimSpace(pptxParagraphsPlainText(c.Paragraphs))
		}
		cardLines := make([]struct {
			text   string
			bold   bool
			color  gfxgo.Color
			indent float64
		}, 0, 4+len(c.Replies))
		cardLines = append(cardLines, struct {
			text   string
			bold   bool
			color  gfxgo.Color
			indent float64
		}{text: hdrText, bold: true, color: rgb8Color(0x92, 0x40, 0x0E)})
		if bodyText != "" {
			for _, ln := range strings.Split(bodyText, "\n") {
				ln = strings.TrimSpace(ln)
				if ln != "" {
					cardLines = append(cardLines, struct {
						text   string
						bold   bool
						color  gfxgo.Color
						indent float64
					}{text: ln, bold: false, color: rgb8Color(0x1E, 0x29, 0x3B)})
				}
			}
		}
		for _, rep := range c.Replies {
			rAuth := strings.TrimSpace(rep.Author)
			rTxt := strings.TrimSpace(rep.Text)
			if rTxt == "" && len(rep.Paragraphs) > 0 {
				rTxt = strings.TrimSpace(pptxParagraphsPlainText(rep.Paragraphs))
			}
			if rAuth != "" || rTxt != "" {
				line := rTxt
				if rAuth != "" {
					line = rAuth + ": " + rTxt
				}
				cardLines = append(cardLines, struct {
					text   string
					bold   bool
					color  gfxgo.Color
					indent float64
				}{text: line, bold: false, color: rgb8Color(0x47, 0x55, 0x69), indent: 8.0})
			}
		}
		const lineH = 11.5
		cardH := math.Min(12.0+float64(len(cardLines))*lineH, slideH-curY-8.0)
		cardRect := gfxgo.RectXYWH(panelX, curY, panelW, cardH)
		var cpb gfxgo.PathBuilder
		cpb.AddRect(cardRect)
		scene.AddPath(&ScenePath{Path: cpb.Build(), Fill: cardFill, FillRule: gfxgo.FillNonZero, Stroke: cardStroke, Matrix: gfxgo.Identity(), Opacity: 1})
		scene.PushClip(&SceneClip{Path: cpb.Build(), Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
		ty := curY + 5.0
		for _, cl := range cardLines {
			if ty+9.0 > curY+cardH {
				break
			}
			st := buildSceneText(fonts, panelX+6.0+cl.indent, ty, 8.5, "Calibri", cl.bold, false, cl.color, cl.text)
			scene.AddText(st)
			ty += lineH
		}
		scene.PopClip()
		curY += cardH + 6.0
	}
}

// pptxDirectHFVisible 合并母版、版式与幻灯片的SlideHeaderFooter配置判断指定页眉页脚占位符是否显示
// 入参: phType 页眉页脚占位符类型(sldNum/dt/ftr/hdr), master 所属母版指针, layout 所属版式指针, sl 所属幻灯片指针
// 返回: bool 是否应动态渲染该页眉页脚占位符
func pptxDirectHFVisible(phType string, master *SlideMaster, layout *SlideLayout, sl *Slide) bool {
	var vis *bool
	apply := func(hf *SlideHeaderFooter) {
		if hf == nil {
			return
		}
		switch strings.ToLower(phType) {
		case "sldnum":
			if hf.SlideNumber != nil {
				vis = hf.SlideNumber
			}
		case "dt":
			if hf.DateTime != nil {
				vis = hf.DateTime
			}
		case "ftr":
			if hf.Footer != nil {
				vis = hf.Footer
			}
		case "hdr":
			if hf.Header != nil {
				vis = hf.Header
			}
		}
	}
	if master != nil {
		apply(master.HeaderFooter)
	}
	if layout != nil {
		apply(layout.HeaderFooter)
	}
	if sl != nil {
		apply(sl.HeaderFooter)
	}
	return vis == nil || *vis
}

// pptxCollectDirectHFTexts 从母版与版式页眉页脚占位符提取默认页眉、页脚与日期文本映射
// 入参: master 所属母版指针, layout 所属版式指针
// 返回: map[string]string 占位符类型到默认文本的映射表
func pptxCollectDirectHFTexts(master *SlideMaster, layout *SlideLayout) map[string]string {
	out := make(map[string]string, 4)
	scan := func(list []*SlideElement) {
		for _, ph := range list {
			if ph == nil {
				continue
			}
			pt := strings.ToLower(ph.Placeholder)
			if pt != "ftr" && pt != "hdr" && pt != "dt" {
				continue
			}
			if txt := strings.TrimSpace(pptxParagraphsPlainText(ph.Paragraphs)); txt != "" {
				out[pt] = txt
			}
		}
	}
	if master != nil {
		scan(master.Placeholders)
	}
	if layout != nil {
		scan(layout.Placeholders)
	}
	return out
}

// pptxCollectDirectShapeBounds 递归收集内存SlideElement列表中各形状ID对应的页内包围盒（正确应用组合chOff/chExt偏移与缩放）
// 入参: elems 元素指针列表, parentMat 父级累计变换矩阵, grpScale 父组合非等比缩放传播映射, out 输出形状ID到包围盒映射表, depth 当前递归深度
func pptxCollectDirectShapeBounds(elems []*SlideElement, parentMat gfxgo.Matrix, grpScale pptxGroupScaleMap, out map[uint32]gfxgo.Rect, depth int) {
	if depth >= pptxMaxGroupDepth {
		return
	}
	for _, el := range elems {
		if el == nil || el.Hidden {
			continue
		}
		if el.Kind == "group" {
			grpBounds := el.Bounds
			var chBounds gfxgo.Rect
			if el.GroupChildBounds != nil {
				chBounds = *el.GroupChildBounds
			} else {
				chBounds = pptxGroupChildrenBounds(el.Children, grpBounds)
			}
			if grpBounds.Empty() && !chBounds.Empty() {
				grpBounds = chBounds
			}
			grpXF := dmlTransform{
				X:        grpBounds.Min.X,
				Y:        grpBounds.Min.Y,
				W:        grpBounds.Width(),
				H:        grpBounds.Height(),
				Rot:      el.Rotation,
				FlipH:    el.FlipH,
				FlipV:    el.FlipV,
				HasChOff: true,
				ChX:      chBounds.Min.X,
				ChY:      chBounds.Min.Y,
				ChW:      chBounds.Width(),
				ChH:      chBounds.Height(),
			}
			effGrpXF, _, _ := pptxMapTransformByGroupScale(grpXF, grpScale)
			rigidMat := dmlTransformMatrix(effGrpXF)
			nextMat := rigidMat
			if !parentMat.IsZero() && !parentMat.IsIdentity() {
				nextMat = parentMat.Mul(rigidMat)
			}
			if el.ShapeID > 0 && effGrpXF.W > 0 && effGrpXF.H > 0 {
				out[el.ShapeID] = gfxgo.RectXYWH(0, 0, effGrpXF.W, effGrpXF.H).Transform(nextMat)
			}
			if len(el.Children) > 0 {
				chW, chH := grpXF.ChW, grpXF.ChH
				if chW <= 0 {
					chW = effGrpXF.W
				}
				if chH <= 0 {
					chH = effGrpXF.H
				}
				sx, sy := 1.0, 1.0
				if chW > 0 && effGrpXF.W > 0 {
					sx = effGrpXF.W / chW
				}
				if chH > 0 && effGrpXF.H > 0 {
					sy = effGrpXF.H / chH
				}
				childScale := pptxGroupScaleMap{
					active: true,
					chX:    grpXF.ChX,
					chY:    grpXF.ChY,
					sx:     sx,
					sy:     sy,
				}
				chPtrs := make([]*SlideElement, len(el.Children))
				for i := range el.Children {
					chPtrs[i] = &el.Children[i]
				}
				pptxCollectDirectShapeBounds(chPtrs, nextMat, childScale, out, depth+1)
			}
			continue
		}
		if el.ShapeID > 0 && !el.Bounds.Empty() {
			xf := dmlTransform{
				X:     el.Bounds.Min.X,
				Y:     el.Bounds.Min.Y,
				W:     el.Bounds.Width(),
				H:     el.Bounds.Height(),
				Rot:   el.Rotation,
				FlipH: el.FlipH,
				FlipV: el.FlipV,
			}
			effXF, _, _ := pptxMapTransformByGroupScale(xf, grpScale)
			mat := dmlTransformMatrix(effXF)
			fullMat := mat
			if !parentMat.IsZero() && !parentMat.IsIdentity() {
				fullMat = parentMat.Mul(mat)
			}
			out[el.ShapeID] = gfxgo.RectXYWH(0, 0, effXF.W, effXF.H).Transform(fullMat)
		}
	}
}

// pptxCollectResolvedShapeBounds 递归收集已解析幻灯片元素中各形状ID对应的页内包围盒（正确应用组合chOff/chExt偏移与缩放）
// 入参: elems 已解析元素列表, parentMat 父级累计变换矩阵, grpScale 父组合非等比缩放传播映射, out 输出形状ID到包围盒映射表, depth 当前递归深度
func pptxCollectResolvedShapeBounds(elems []*pptxResolvedElement, parentMat gfxgo.Matrix, grpScale pptxGroupScaleMap, out map[uint32]gfxgo.Rect, depth int) {
	if depth >= pptxMaxGroupDepth {
		return
	}
	for _, el := range elems {
		if el == nil || el.model.Hidden {
			continue
		}
		if el.model.Kind == "group" {
			effGrpXF, _, _ := pptxMapTransformByGroupScale(el.groupXfrm, grpScale)
			rigidMat := dmlTransformMatrix(effGrpXF)
			nextMat := rigidMat
			if !parentMat.IsZero() && !parentMat.IsIdentity() {
				nextMat = parentMat.Mul(rigidMat)
			}
			if el.model.ShapeID > 0 && effGrpXF.W > 0 && effGrpXF.H > 0 {
				out[el.model.ShapeID] = gfxgo.RectXYWH(0, 0, effGrpXF.W, effGrpXF.H).Transform(nextMat)
			}
			if len(el.children) > 0 {
				chX, chY := 0.0, 0.0
				chW, chH := el.groupXfrm.W, el.groupXfrm.H
				if el.groupXfrm.HasChOff {
					chX = el.groupXfrm.ChX
					chY = el.groupXfrm.ChY
					if el.groupXfrm.ChW > 0 {
						chW = el.groupXfrm.ChW
					}
					if el.groupXfrm.ChH > 0 {
						chH = el.groupXfrm.ChH
					}
				}
				sx, sy := 1.0, 1.0
				if chW > 0 && effGrpXF.W > 0 {
					sx = effGrpXF.W / chW
				}
				if chH > 0 && effGrpXF.H > 0 {
					sy = effGrpXF.H / chH
				}
				childScale := pptxGroupScaleMap{
					active: true,
					chX:    chX,
					chY:    chY,
					sx:     sx,
					sy:     sy,
				}
				pptxCollectResolvedShapeBounds(el.children, nextMat, childScale, out, depth+1)
			}
			continue
		}
		if el.model.ShapeID > 0 && !el.model.Bounds.Empty() {
			xf := el.shapeProps.Transform
			if xf.W <= 0 || xf.H <= 0 {
				xf = dmlTransform{
					X:     el.model.Bounds.Min.X,
					Y:     el.model.Bounds.Min.Y,
					W:     el.model.Bounds.Width(),
					H:     el.model.Bounds.Height(),
					Rot:   el.model.Rotation,
					FlipH: el.model.FlipH,
					FlipV: el.model.FlipV,
				}
			}
			effXF, _, _ := pptxMapTransformByGroupScale(xf, grpScale)
			mat := dmlTransformMatrix(effXF)
			fullMat := mat
			if !parentMat.IsZero() && !parentMat.IsIdentity() {
				fullMat = parentMat.Mul(mat)
			}
			out[el.model.ShapeID] = gfxgo.RectXYWH(0, 0, effXF.W, effXF.H).Transform(fullMat)
		}
	}
}

// pptxExtractHandoutCustomSlots 从讲义母版提取非页眉页脚的缩略图槽位占位符矩形并按索引或排布方向排序
// 入参: hm 讲义母版指针, order 排布顺序(horizontal或vertical)
// 返回: []gfxgo.Rect 排序后的自定义槽位矩形列表
func pptxExtractHandoutCustomSlots(hm *SlideHandoutMaster, order string) []gfxgo.Rect {
	if hm == nil || len(hm.Placeholders) == 0 {
		return nil
	}
	type slotItem struct {
		idx    int
		hasIdx bool
		rect   gfxgo.Rect
	}
	var items []slotItem
	for _, ph := range hm.Placeholders {
		if ph == nil || ph.Hidden || ph.Bounds.Empty() {
			continue
		}
		pt := strings.ToLower(strings.TrimSpace(ph.Placeholder))
		if pt == "hdr" || pt == "ftr" || pt == "dt" || pt == "sldnum" {
			continue
		}
		it := slotItem{rect: ph.Bounds}
		if v, err := strconv.Atoi(strings.TrimSpace(ph.PlaceholderIndex)); err == nil {
			it.idx = v
			it.hasIdx = true
		}
		items = append(items, it)
	}
	if len(items) == 0 {
		return nil
	}
	vertical := strings.EqualFold(strings.TrimSpace(order), "vertical")
	sort.SliceStable(items, func(i, j int) bool {
		if items[i].hasIdx && items[j].hasIdx && items[i].idx != items[j].idx {
			return items[i].idx < items[j].idx
		}
		if vertical {
			if math.Abs(items[i].rect.Min.X-items[j].rect.Min.X) > 4.0 {
				return items[i].rect.Min.X < items[j].rect.Min.X
			}
			return items[i].rect.Min.Y < items[j].rect.Min.Y
		}
		if math.Abs(items[i].rect.Min.Y-items[j].rect.Min.Y) > 4.0 {
			return items[i].rect.Min.Y < items[j].rect.Min.Y
		}
		return items[i].rect.Min.X < items[j].rect.Min.X
	})
	out := make([]gfxgo.Rect, len(items))
	for i, it := range items {
		out[i] = it.rect
	}
	return out
}

// pptxRenderDirectSlide 不经ZIP序列化直接从内存Presentation渲染单张幻灯片为PageScene（含占位符/txStyles继承、HeaderFooter、动态字段与批注）
// 入参: ctx 取消上下文, p 演示文稿模型, index 0基幻灯片索引, fonts 字体目录, tblStyles 自定义表样式查找表, showComments 可选批注渲染覆盖开关
// 返回: *PageScene 页面场景指针, error 取消或越界错误
func pptxRenderDirectSlide(ctx context.Context, p *Presentation, index int, fonts *fontCatalog, tblStyles map[string]*pptTableStyle, showComments *bool) (*PageScene, error) {
	return pptxRenderDirectSlideWithZoomDepth(ctx, p, index, fonts, tblStyles, showComments, 0)
}

// pptxRenderDirectSlideWithZoomDepth 带Zoom防循环深度保护从内存Presentation直接渲染单张幻灯片为PageScene
// 入参: ctx 取消上下文, p 演示文稿模型, index 0基幻灯片索引, fonts 字体目录, tblStyles 自定义表样式查找表, showComments 可选批注渲染覆盖开关, zoomDepth 当前Zoom递归深度
// 返回: *PageScene 页面场景指针, error 取消或越界错误
func pptxRenderDirectSlideWithZoomDepth(ctx context.Context, p *Presentation, index int, fonts *fontCatalog, tblStyles map[string]*pptTableStyle, showComments *bool, zoomDepth int) (*PageScene, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if p == nil {
		return nil, ErrNilArgument
	}
	if index < 0 || index >= len(p.Slides) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, index, len(p.Slides))
	}
	wPt := p.Width
	if wPt <= 0 {
		wPt = pptxDefaultWidthPt
	}
	hPt := p.Height
	if hPt <= 0 {
		hPt = pptxDefaultHeightPt
	}
	scene := &PageScene{
		Index:      index,
		Width:      wPt,
		Height:     hPt,
		Background: gfxgo.White,
	}
	sl := p.Slides[index]
	if sl == nil {
		return scene, nil
	}
	firstNum := pptxEffectiveFirstSlideNum(p.FirstSlideNum, p.HasFirstSlideNum)
	origIdx := index
	if sl.hasOrigSlideIdx {
		origIdx = sl.origSlideIdx
	}
	slideNumStr := strconv.Itoa(firstNum + origIdx)
	now := time.Now()
	master, layout := pptxResolveDirectSlideMasterLayout(p, sl)
	th, clrMap, thErr := pptxResolveDirectThemeAndClrMapChecked(p, master, layout, sl)
	if thErr != nil {
		return nil, thErr
	}
	hfTexts := pptxCollectDirectHFTexts(master, layout)
	pageRect := gfxgo.RectXYWH(0, 0, wPt, hPt)
	pptxRenderDirectBackground(scene, pageRect, master, layout, sl, th, clrMap)
	showMaster := true
	if sl.ShowMasterShapes != nil {
		showMaster = *sl.ShowMasterShapes
	}
	slideOverriddenHF := make(map[string]bool)
	for _, el := range sl.Elements {
		if el != nil && pptxIsHFPlaceholder(el.Placeholder) {
			slideOverriddenHF[strings.ToLower(el.Placeholder)] = true
		}
	}
	layoutHasHF := make(map[string]bool)
	if showMaster && layout != nil {
		for _, ph := range layout.Placeholders {
			if ph != nil && pptxIsHFPlaceholder(ph.Placeholder) {
				layoutHasHF[strings.ToLower(ph.Placeholder)] = true
			}
		}
	}
	suppressTitleHF := p.ShowSpecialPlaceholdersOnTitleSlide != nil && !*p.ShowSpecialPlaceholdersOnTitleSlide && layout != nil && (layout.Type == "title" || layout.Type == "ctrTitle")
	tableSeq := 0
	type directZItem struct {
		el     SlideElement
		order  int
		hasOrd bool
		seq    int
	}
	renderPartDecor := func(elems []SlideElement, phs []*SlideElement, isMasterPart bool, lyForInherit *SlideLayout) {
		items := make([]directZItem, 0, len(elems)+len(phs))
		seq := 0
		for _, dec := range elems {
			items = append(items, directZItem{el: dec, order: dec.spTreeOrder, hasOrd: dec.hasSpTreeOrder, seq: seq})
			seq++
		}
		for _, ph := range phs {
			if ph == nil || !pptxIsHFPlaceholder(ph.Placeholder) {
				continue
			}
			key := strings.ToLower(ph.Placeholder)
			if suppressTitleHF || slideOverriddenHF[key] || (isMasterPart && layoutHasHF[key]) || !pptxDirectHFVisible(ph.Placeholder, master, layout, sl) {
				continue
			}
			items = append(items, directZItem{el: *ph, order: ph.spTreeOrder, hasOrd: ph.hasSpTreeOrder, seq: seq})
			seq++
		}
		sort.SliceStable(items, func(i, j int) bool {
			if items[i].hasOrd && items[j].hasOrd {
				return items[i].order < items[j].order
			}
			return items[i].seq < items[j].seq
		})
		for _, it := range items {
			ev := pptxEvalDirectFieldsInElement(pptxInheritDirectElementStyle(it.el, master, lyForInherit, p.DefaultTextStyle, th, clrMap), slideNumStr, hfTexts, now)
			pptxRenderDirectElement(scene, fonts, -1, ev, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, th, clrMap, tblStyles, p.DefaultTableStyleID, nil, nil, &tableSeq, 0)
		}
	}
	if showMaster && master != nil && (layout == nil || layout.ShowMasterShapes == nil || *layout.ShowMasterShapes) {
		renderPartDecor(master.Elements, master.Placeholders, true, nil)
	}
	if showMaster && layout != nil {
		renderPartDecor(layout.Elements, layout.Placeholders, false, layout)
	}
	shapeBounds := make(map[uint32]gfxgo.Rect, len(sl.Elements))
	directElems := make([]SlideElement, 0, len(sl.Elements))
	connAnchors := make(map[uint32]pptxShapeConnAnchor, len(sl.Elements))
	for _, el := range sl.Elements {
		if el == nil {
			continue
		}
		inherited := pptxInheritDirectElementStyle(*el, master, layout, p.DefaultTextStyle, th, clrMap)
		if p.RTL {
			pptxApplyDirectPresentationRTL(&inherited)
		}
		ev := pptxEvalDirectFieldsInElement(inherited, slideNumStr, hfTexts, now)
		if ev.ShapeID > 0 && !ev.Hidden && !ev.IsConnector && ev.Kind != "group" && ev.Kind != "table" && ev.Kind != "chart" && ev.Kind != "smartart" {
			origXF := dmlTransform{X: ev.Bounds.Min.X, Y: ev.Bounds.Min.Y, W: ev.Bounds.Width(), H: ev.Bounds.Height(), Rot: ev.Rotation, FlipH: ev.FlipH, FlipV: ev.FlipV}
			sp := dmlShapeProps{
				HasTransform: true,
				Transform:    origXF,
				PresetGeom:   ev.PresetGeometry,
				AdjustValues: ev.AdjustValues,
				CustomGeom:   pptxCustomGeometryFromPublic(ev.CustomGeometry),
			}
			expXF := origXF
			expanded := false
			if ev.TextAutoFit == "shape" && len(ev.Paragraphs) > 0 {
				expXF = pptxApplyShapeAutoFit(origXF, sp, ev, fonts)
				expanded = math.Abs(expXF.X-origXF.X) > 0.1 || math.Abs(expXF.Y-origXF.Y) > 0.1 || math.Abs(expXF.W-origXF.W) > 0.1 || math.Abs(expXF.H-origXF.H) > 0.1
			}
			connAnchors[ev.ShapeID] = pptxShapeConnAnchor{xf: expXF, sp: sp, expanded: expanded}
		}
		directElems = append(directElems, ev)
	}
	directZoomScale := pptxGroupScaleMap{zoomDepth: zoomDepth}
	if zoomDepth < 1 {
		directZoomScale.renderZoomTarget = func(targetSlidePath string, targetSlideID int64) *PageScene {
			targetIdx := -1
			if targetSlidePath != "" {
				normT := cleanOPCPartPath(targetSlidePath)
				for si, s := range p.Slides {
					if s != nil && cleanOPCPartPath(s.srcPartPath) == normT {
						targetIdx = si
						break
					}
				}
			}
			if targetIdx < 0 && targetSlideID > 0 && targetSlideID < int64(len(p.Slides)+256) {
				if idx := int(targetSlideID - 256); idx >= 0 && idx < len(p.Slides) {
					targetIdx = idx
				}
			}
			if targetIdx < 0 || targetIdx == index || targetIdx >= len(p.Slides) {
				return nil
			}
			sub, err := pptxRenderDirectSlideWithZoomDepth(ctx, p, targetIdx, fonts, tblStyles, showComments, zoomDepth+1)
			if err != nil {
				return nil
			}
			return sub
		}
	}
	for i := range directElems {
		ev := directElems[i]
		if ev.IsConnector && (ev.StartConnectionID > 0 || ev.EndConnectionID > 0) {
			ev = pptxApplyDirectConnectorRebind(ev, connAnchors)
		}
		if !ev.Hidden {
			pptxCollectDirectShapeBounds([]*SlideElement{&ev}, gfxgo.Identity(), pptxGroupScaleMap{}, shapeBounds, 0)
		}
		pptxRenderDirectElement(scene, fonts, index, ev, gfxgo.Identity(), 0, false, false, directZoomScale, th, clrMap, tblStyles, p.DefaultTableStyleID, master, p.DefaultTextStyle, &tableSeq, 0)
	}
	if pptxShouldShowComments(showComments, p.ViewProperties) && len(sl.Comments) > 0 {
		pptxRenderCommentsToScene(scene, fonts, sl.Comments, wPt, hPt, shapeBounds)
	}
	pptxResolveSceneLinks(scene, index, func(uri string, cur int) int {
		return pptxResolveDirectLinkTargetPage(p, uri, cur)
	})
	return scene, nil
}

// pptxComputeHandoutSlotsWithOrder 按PowerPoint标准讲义格数(1/2/3/4/6/9)与排布顺序(horizontal/vertical)计算各缩略图槽位及3格笔记线区域
// 入参: pageW 讲义页宽度(pt), pageH 讲义页高度(pt), slidesPerPage 每页幻灯片格数, order 排布顺序(horizontal或vertical)
// 返回: []gfxgo.Rect 各缩略图槽位矩形切片, []gfxgo.Rect 3格模式右侧笔记横线区域切片, bool 是否为合法格数
func pptxComputeHandoutSlotsWithOrder(pageW, pageH float64, slidesPerPage int, order string) ([]gfxgo.Rect, []gfxgo.Rect, bool) {
	marginX := pageW * 0.07
	marginTop := pageH * 0.08
	marginBot := pageH * 0.07
	availW := math.Max(pageW-marginX*2, 10)
	availH := math.Max(pageH-marginTop-marginBot, 10)
	gapX := pageW * 0.035
	gapY := pageH * 0.03
	var cols, rows int
	isLandscape := pageW > pageH
	switch slidesPerPage {
	case 1:
		cols, rows = 1, 1
	case 2:
		if isLandscape {
			cols, rows = 2, 1
		} else {
			cols, rows = 1, 2
		}
	case 3:
		slotW := (availW - gapX) * 0.48
		slotH := (availH - gapY*2) / 3.0
		slots := make([]gfxgo.Rect, 3)
		notes := make([]gfxgo.Rect, 3)
		for i := 0; i < 3; i++ {
			y := marginTop + float64(i)*(slotH+gapY)
			slots[i] = gfxgo.RectXYWH(marginX, y, slotW, slotH)
			notes[i] = gfxgo.RectXYWH(marginX+slotW+gapX, y, availW-slotW-gapX, slotH)
		}
		return slots, notes, true
	case 4:
		cols, rows = 2, 2
	case 6:
		if isLandscape {
			cols, rows = 3, 2
		} else {
			cols, rows = 2, 3
		}
	case 9:
		cols, rows = 3, 3
	default:
		return nil, nil, false
	}
	slotW := (availW - gapX*float64(cols-1)) / float64(cols)
	slotH := (availH - gapY*float64(rows-1)) / float64(rows)
	slots := make([]gfxgo.Rect, 0, slidesPerPage)
	vertical := strings.EqualFold(strings.TrimSpace(order), "vertical")
	if vertical {
		for c := 0; c < cols; c++ {
			for r := 0; r < rows; r++ {
				x := marginX + float64(c)*(slotW+gapX)
				y := marginTop + float64(r)*(slotH+gapY)
				slots = append(slots, gfxgo.RectXYWH(x, y, slotW, slotH))
			}
		}
	} else {
		for r := 0; r < rows; r++ {
			for c := 0; c < cols; c++ {
				x := marginX + float64(c)*(slotW+gapX)
				y := marginTop + float64(r)*(slotH+gapY)
				slots = append(slots, gfxgo.RectXYWH(x, y, slotW, slotH))
			}
		}
	}
	return slots, nil, true
}

// pptxEmbedSlideThumbnailIntoScene 将单张幻灯片PageScene保持纵横比缩放居中嵌入目标槽位并按framed决定是否绘制外框
// 入参: dst 目标页面场景, src 源幻灯片场景, slot 目标槽位矩形(pt), framed 是否绘制缩略图外框
// 返回: gfxgo.Rect 实际绘制的缩略图矩形(pt)
func pptxEmbedSlideThumbnailIntoScene(dst *PageScene, src *PageScene, slot gfxgo.Rect, framed bool) gfxgo.Rect {
	if dst == nil || src == nil || src.Width <= 0 || src.Height <= 0 || slot.Width() <= 0 || slot.Height() <= 0 {
		return slot
	}
	scale := math.Min(slot.Width()/src.Width, slot.Height()/src.Height)
	drawW := src.Width * scale
	drawH := src.Height * scale
	dx := slot.Min.X + (slot.Width()-drawW)*0.5
	dy := slot.Min.Y + (slot.Height()-drawH)*0.5
	thumbRect := gfxgo.RectXYWH(dx, dy, drawW, drawH)
	var bgPB gfxgo.PathBuilder
	bgPB.AddRect(thumbRect)
	bgPath := bgPB.Build()
	dst.AddPath(&ScenePath{
		Path:     bgPath,
		Fill:     SolidScenePaint(src.Background),
		FillRule: gfxgo.FillNonZero,
		Matrix:   gfxgo.Identity(),
		Opacity:  1,
	})
	dst.PushClip(&SceneClip{Path: bgPath, Rule: gfxgo.FillNonZero, Matrix: gfxgo.Identity()})
	mat := gfxgo.Translate(dx, dy).Mul(gfxgo.Scale(scale, scale))
	dst.PushGroup(&SceneGroup{Opacity: 1, Matrix: mat})
	dst.Elements = append(dst.Elements, src.Elements...)
	dst.PopGroup()
	dst.PopClip()
	if framed {
		borderStroke := &SceneStroke{
			Paint: SolidScenePaint(rgb8Color(0x94, 0xA3, 0xB8)),
			Width: 0.75,
		}
		dst.AddPath(&ScenePath{
			Path:    bgPath,
			Stroke:  borderStroke,
			Matrix:  gfxgo.Identity(),
			Opacity: 1,
		})
	}
	return thumbRect
}

// pptxScanModernGraphicMeta 从contentPart或现代扩展AlternateContent片段中提取cNvPr与xfrm位置尺寸信息
// 入参: rawXML 现代图形原始XML片段, el 目标原始元素指针
func pptxScanModernGraphicMeta(rawXML []byte, el *pptxRawElement) {
	if len(rawXML) == 0 || el == nil {
		return
	}
	sc := newXMLScanner(rawXML)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "cNvPr":
			if el.shapeID == "" {
				el.shapeID = sc.attrValue("id")
			}
			if el.name == "" {
				el.name = sc.attrValue("name")
			}
		case "xfrm":
			if !el.xfrm.hasExt {
				xfSpec := pptxScanTransform(sc)
				if xfSpec.hasOff || xfSpec.hasExt {
					el.xfrm = xfSpec
					el.shapeProps.HasTransform = true
					el.shapeProps.Transform = xfSpec.xf
				}
			}
		}
	}
}

// pptxParseInkMLColor 解析InkML笔刷颜色属性字符串为gfxgo.Color
// 入参: raw 颜色字符串(支持#RRGGBB、#AARRGGBB与常见色名)
// 返回: gfxgo.Color 解析得到的颜色，失败回退纯黑
func pptxParseInkMLColor(raw string) gfxgo.Color {
	s := strings.TrimSpace(raw)
	if strings.HasPrefix(s, "#") {
		hex := s[1:]
		if len(hex) == 6 {
			if v, err := strconv.ParseUint(hex, 16, 32); err == nil {
				return rgb8Color(uint8((v>>16)&0xFF), uint8((v>>8)&0xFF), uint8(v&0xFF))
			}
		} else if len(hex) == 8 {
			if v, err := strconv.ParseUint(hex, 16, 32); err == nil {
				return gfxgo.RGBA8(uint8((v>>16)&0xFF), uint8((v>>8)&0xFF), uint8(v&0xFF), uint8((v>>24)&0xFF))
			}
		}
	}
	switch strings.ToLower(s) {
	case "red":
		return rgb8Color(0xDC, 0x26, 0x26)
	case "blue":
		return rgb8Color(0x25, 0x63, 0xEB)
	case "green":
		return rgb8Color(0x16, 0xA3, 0x4A)
	case "yellow":
		return rgb8Color(0xEA, 0xB3, 0x08)
	case "white":
		return gfxgo.White
	case "gray", "grey":
		return rgb8Color(0x64, 0x74, 0x8B)
	}
	return gfxgo.Black
}

// pptxParseInkMLToSceneElements 解析InkML(<inkml:ink>)文档中的笔刷与trace笔迹并渲染为平滑矢量ScenePath元素切片
// 入参: inkXML InkML部件原始XML字节, targetRect 目标绘制区域(pt，空时按himetric直接换算), mat 形状局部变换矩阵
// 返回: []SceneElement 转换生成的平滑墨迹场景元素切片
func pptxParseInkMLToSceneElements(inkXML []byte, targetRect gfxgo.Rect, mat gfxgo.Matrix) []SceneElement {
	if len(inkXML) == 0 {
		return nil
	}
	type inkBrush struct {
		color gfxgo.Color
		width float64
		alpha float64
	}
	type inkStrokeData struct {
		brushRef string
		pts      []gfxgo.Point
	}
	brushes := make(map[string]inkBrush)
	defBrush := inkBrush{color: gfxgo.Black, width: 1.5, alpha: 1.0}
	var strokes []inkStrokeData
	curBrushID := ""
	curBrush := defBrush
	inBrush := false
	sc := newXMLScanner(inkXML)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "brush":
				curBrush = defBrush
				curBrushID = sc.attrValue("id")
				if curBrushID == "" {
					curBrushID = sc.attrValue("xml:id")
				}
				if sc.kind == xmlStart {
					inBrush = true
				} else if curBrushID != "" {
					brushes[curBrushID] = curBrush
				}
			case "brushProperty":
				if inBrush {
					nm := strings.ToLower(strings.TrimSpace(sc.attrValue("name")))
					val := strings.TrimSpace(sc.attrValue("value"))
					units := strings.ToLower(strings.TrimSpace(sc.attrValue("units")))
					switch nm {
					case "color":
						curBrush.color = pptxParseInkMLColor(val)
					case "width", "height":
						if fv, err := strconv.ParseFloat(val, 64); err == nil && fv > 0 {
							wPt := fv
							switch units {
							case "himetric", "":
								wPt = fv * 72.0 / 2540.0
							case "px", "dev":
								wPt = fv * 0.75
							case "mm":
								wPt = fv * 72.0 / 25.4
							case "cm":
								wPt = fv * 72.0 / 2.54
							case "in":
								wPt = fv * 72.0
							}
							if nm == "width" || curBrush.width == defBrush.width {
								curBrush.width = math.Max(wPt, 0.5)
							}
						}
					case "transparency":
						if fv, err := strconv.ParseFloat(val, 64); err == nil && fv >= 0 {
							if fv > 1.0 {
								fv /= 255.0
							}
							curBrush.alpha = math.Max(0.05, math.Min(1.0, 1.0-fv))
						}
					}
				}
			case "trace":
				if sc.kind == xmlStart {
					bRef := strings.TrimPrefix(strings.TrimSpace(sc.attrValue("brushRef")), "#")
					txt := sc.readElementText()
					var pts []gfxgo.Point
					var prev [2]float64
					var vel [2]float64
					var mode [2]byte
					mode[0], mode[1] = '!', '!'
					for _, rawPt := range strings.Split(txt, ",") {
						fields := strings.Fields(strings.TrimSpace(rawPt))
						if len(fields) < 2 {
							continue
						}
						var xy [2]float64
						valid := true
						for ch := 0; ch < 2; ch++ {
							tok := fields[ch]
							if len(tok) == 0 {
								valid = false
								break
							}
							if tok[0] == '!' || tok[0] == '\'' || tok[0] == '"' {
								mode[ch] = tok[0]
								tok = tok[1:]
							}
							v, err := strconv.ParseFloat(tok, 64)
							if err != nil || !isFiniteFloat(v) {
								valid = false
								break
							}
							switch mode[ch] {
							case '\'':
								vel[ch] = v
								prev[ch] += v
							case '"':
								vel[ch] += v
								prev[ch] += vel[ch]
							default:
								vel[ch] = v - prev[ch]
								prev[ch] = v
							}
							xy[ch] = prev[ch]
						}
						if valid {
							pts = append(pts, gfxgo.Pt(xy[0], xy[1]))
						}
					}
					if len(pts) > 0 {
						strokes = append(strokes, inkStrokeData{brushRef: bRef, pts: pts})
					}
				}
			}
		case xmlEnd:
			if sc.isLocal("brush") && inBrush {
				if curBrushID != "" {
					brushes[curBrushID] = curBrush
				} else {
					defBrush = curBrush
				}
				inBrush = false
			}
		}
	}
	if len(strokes) == 0 {
		return nil
	}
	minX, minY := math.Inf(1), math.Inf(1)
	maxX, maxY := math.Inf(-1), math.Inf(-1)
	for _, st := range strokes {
		for _, pt := range st.pts {
			if pt.X < minX {
				minX = pt.X
			}
			if pt.Y < minY {
				minY = pt.Y
			}
			if pt.X > maxX {
				maxX = pt.X
			}
			if pt.Y > maxY {
				maxY = pt.Y
			}
		}
	}
	spanX := maxX - minX
	spanY := maxY - minY
	useFit := !targetRect.Empty() && targetRect.Width() > 0 && targetRect.Height() > 0
	scaleX := 72.0 / 2540.0
	scaleY := 72.0 / 2540.0
	offX, offY := 0.0, 0.0
	if useFit {
		if spanX > 1e-6 || spanY > 1e-6 {
			sx := targetRect.Width() / math.Max(spanX, 1.0)
			sy := targetRect.Height() / math.Max(spanY, 1.0)
			if spanX <= 1e-6 {
				sx = sy
			} else if spanY <= 1e-6 {
				sy = sx
			}
			s := math.Min(sx, sy)
			scaleX, scaleY = s, s
			drawW := spanX * s
			drawH := spanY * s
			offX = targetRect.Min.X + (targetRect.Width()-drawW)*0.5 - minX*s
			offY = targetRect.Min.Y + (targetRect.Height()-drawH)*0.5 - minY*s
		} else {
			offX = targetRect.Min.X + targetRect.Width()*0.5 - minX*scaleX
			offY = targetRect.Min.Y + targetRect.Height()*0.5 - minY*scaleY
		}
	}
	mapPt := func(pt gfxgo.Point) gfxgo.Point {
		return gfxgo.Pt(pt.X*scaleX+offX, pt.Y*scaleY+offY)
	}
	out := make([]SceneElement, 0, len(strokes))
	for _, st := range strokes {
		br := defBrush
		if st.brushRef != "" {
			if found, ok := brushes[st.brushRef]; ok {
				br = found
			}
		}
		var pb gfxgo.PathBuilder
		if len(st.pts) == 1 {
			p0 := mapPt(st.pts[0])
			r := math.Max(br.width*0.5, 0.75)
			pb.AddCircle(p0, r)
			out = append(out, SceneElement{
				Kind: SceneElementPath,
				Path: &ScenePath{
					Path:     pb.Build(),
					Fill:     SolidScenePaint(br.color),
					FillRule: gfxgo.FillNonZero,
					Matrix:   mat,
					Opacity:  br.alpha,
				},
			})
			continue
		}
		p0 := mapPt(st.pts[0])
		pb.MoveTo(p0)
		if len(st.pts) == 2 {
			pb.LineTo(mapPt(st.pts[1]))
		} else {
			for i := 1; i+1 < len(st.pts); i++ {
				pi := mapPt(st.pts[i])
				pn := mapPt(st.pts[i+1])
				mid := gfxgo.Pt((pi.X+pn.X)*0.5, (pi.Y+pn.Y)*0.5)
				pb.QuadTo(pi, mid)
			}
			pb.LineTo(mapPt(st.pts[len(st.pts)-1]))
		}
		out = append(out, SceneElement{
			Kind: SceneElementPath,
			Path: &ScenePath{
				Path: pb.Build(),
				Stroke: &SceneStroke{
					Paint:      SolidScenePaint(br.color),
					Width:      br.width,
					Cap:        gfxgo.CapRound,
					Join:       gfxgo.JoinRound,
					MiterLimit: 4.0,
				},
				Matrix:  mat,
				Opacity: br.alpha,
			},
		})
	}
	return out
}

// pptxRenderModel3DFallbackToScene 在am3d:model3d缺少mc:Fallback与关联预览图时绘制清晰等轴测3D模型占位线框
// 入参: scene 目标页面场景, bounds 局部包围盒(pt), mat 变换矩阵, label 模型名称, fonts 字体目录
func pptxRenderModel3DFallbackToScene(scene *PageScene, bounds gfxgo.Rect, mat gfxgo.Matrix, label string, fonts *fontCatalog) {
	if scene == nil || bounds.Width() <= 0 || bounds.Height() <= 0 {
		return
	}
	cx := bounds.Min.X + bounds.Width()*0.5
	cy := bounds.Min.Y + bounds.Height()*0.5
	r := math.Min(bounds.Width(), bounds.Height()) * 0.32
	dx := r * 0.866
	dy := r * 0.5
	top := gfxgo.Pt(cx, cy-r)
	topR := gfxgo.Pt(cx+dx, cy-dy)
	botR := gfxgo.Pt(cx+dx, cy+dy)
	bot := gfxgo.Pt(cx, cy+r)
	botL := gfxgo.Pt(cx-dx, cy+dy)
	topL := gfxgo.Pt(cx-dx, cy-dy)
	center := gfxgo.Pt(cx, cy)
	stroke := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0x47, 0x55, 0x69)), Width: 1.0, Cap: gfxgo.CapRound, Join: gfxgo.JoinRound}
	addFace := func(pts []gfxgo.Point, fill gfxgo.Color) {
		var pb gfxgo.PathBuilder
		pb.MoveTo(pts[0])
		for _, p := range pts[1:] {
			pb.LineTo(p)
		}
		pb.Close()
		scene.AddPath(&ScenePath{Path: pb.Build(), Fill: SolidScenePaint(fill), FillRule: gfxgo.FillNonZero, Stroke: stroke, Matrix: mat, Opacity: 1})
	}
	addFace([]gfxgo.Point{top, topR, center, topL}, rgb8Color(0xE2, 0xE8, 0xF0))
	addFace([]gfxgo.Point{topL, center, bot, botL}, rgb8Color(0xCB, 0xD5, 0xE1))
	addFace([]gfxgo.Point{center, topR, botR, bot}, rgb8Color(0x94, 0xA3, 0xB8))
	if label != "" && bounds.Height() >= 24 {
		st := buildSceneText(fonts, bounds.Min.X+4, bounds.Max.Y-14, 9.0, "Calibri", false, false, rgb8Color(0x33, 0x41, 0x55), label)
		st.Matrix = mat
		scene.AddText(st)
	}
}

// pptxRenderModernGraphicFrame 渲染PowerPoint 365现代扩展内容(InkML contentPart、slideZoom/sectionZoom/summaryZoom、am3d:model3d)
// 入参: scene 目标页面场景, fonts 字体目录, el 幻灯片元素模型, xf 生效位置尺寸变换, grpScale 组合缩放与Zoom回调状态, resolveRelData 按rId解析部件路径与字节回调
func pptxRenderModernGraphicFrame(scene *PageScene, fonts *fontCatalog, el SlideElement, xf dmlTransform, grpScale pptxGroupScaleMap, resolveRelData func(rid string) (string, []byte, bool)) {
	raw := el.RawGraphicXML
	if len(raw) == 0 || scene == nil {
		return
	}
	mat := dmlTransformMatrix(xf)
	localBounds := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
	if bytes.Contains(raw, []byte("contentPart")) || bytes.Contains(raw, []byte("inkml:")) || bytes.Contains(raw, []byte("<ink ")) {
		if bytes.Contains(raw, []byte("<ink")) {
			elems := pptxParseInkMLToSceneElements(raw, localBounds, mat)
			scene.Elements = append(scene.Elements, elems...)
			return
		}
		var inkRID string
		sc := newXMLScanner(raw)
		for sc.next() {
			if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("contentPart") {
				inkRID = pptxAttrRID(sc)
				break
			}
		}
		if inkRID != "" && resolveRelData != nil {
			if _, inkData, ok := resolveRelData(inkRID); ok && len(inkData) > 0 {
				elems := pptxParseInkMLToSceneElements(inkData, localBounds, mat)
				scene.Elements = append(scene.Elements, elems...)
				return
			}
		}
	}
	if bytes.Contains(raw, []byte("slideZoom")) || bytes.Contains(raw, []byte("sectionZoom")) || bytes.Contains(raw, []byte("summaryZoom")) {
		if xf.W <= 0 || xf.H <= 0 {
			return
		}
		var zoomTargets []struct {
			slidePath string
			slideID   int64
		}
		var posterRID string
		sc := newXMLScanner(raw)
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			ln := string(sc.local)
			if ln == "slideZoom" || ln == "sectionZoom" || ln == "summaryZoom" || ln == "zoomPr" || ln == "zmObj" || ln == "sldId" {
				if rid := pptxAttrRID(sc); rid != "" && resolveRelData != nil {
					if target, _, ok := resolveRelData(rid); ok && strings.Contains(strings.ToLower(target), "/slides/slide") {
						zoomTargets = append(zoomTargets, struct {
							slidePath string
							slideID   int64
						}{slidePath: target})
					}
				}
				if sid, ok := parseIntBytes(attrOrEmpty(sc, "sldId")); ok && sid > 0 {
					zoomTargets = append(zoomTargets, struct {
						slidePath string
						slideID   int64
					}{slideID: sid})
				} else if ln == "sldId" {
					if sid, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && sid > 0 {
						zoomTargets = append(zoomTargets, struct {
							slidePath string
							slideID   int64
						}{slideID: sid})
					}
				}
			} else if ln == "blip" && posterRID == "" {
				posterRID = sc.attrValue("embed")
				if posterRID == "" {
					posterRID = pptxAttrRID(sc)
				}
			}
		}
		if len(zoomTargets) == 0 && resolveRelData != nil {
			for _, rel := range el.rawRels {
				if strings.Contains(strings.ToLower(rel.Target), "slides/slide") {
					if target, _, ok := resolveRelData(rel.ID); ok && target != "" {
						zoomTargets = append(zoomTargets, struct {
							slidePath string
							slideID   int64
						}{slidePath: target})
					}
				}
			}
		}
		if len(zoomTargets) > 0 && grpScale.zoomDepth < 1 && grpScale.renderZoomTarget != nil {
			var subScenes []*PageScene
			for _, zt := range zoomTargets {
				if sub := grpScale.renderZoomTarget(zt.slidePath, zt.slideID); sub != nil {
					subScenes = append(subScenes, sub)
				}
			}
			if len(subScenes) > 0 {
				scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: mat, Effects: cloneSceneEffectsPtr(el.Effects)})
				if len(subScenes) == 1 {
					pptxEmbedSlideThumbnailIntoScene(scene, subScenes[0], localBounds, true)
				} else {
					cols := int(math.Ceil(math.Sqrt(float64(len(subScenes)))))
					rows := (len(subScenes) + cols - 1) / cols
					gap := 4.0
					cellW := math.Max((xf.W-gap*float64(cols-1))/float64(cols), 4.0)
					cellH := math.Max((xf.H-gap*float64(rows-1))/float64(rows), 4.0)
					for idx, sub := range subScenes {
						r, c := idx/cols, idx%cols
						slot := gfxgo.RectXYWH(float64(c)*(cellW+gap), float64(r)*(cellH+gap), cellW, cellH)
						pptxEmbedSlideThumbnailIntoScene(scene, sub, slot, true)
					}
				}
				scene.PopGroup()
				return
			}
		}
		if posterRID != "" && resolveRelData != nil {
			if target, imgData, ok := resolveRelData(posterRID); ok && len(imgData) > 0 {
				imgFmt := pptxDetectBulletImageFormat(target, imgData)
				scene.AddImage(&SceneImage{Data: imgData, Format: imgFmt, Bounds: localBounds, Matrix: mat, Opacity: 1, Alt: el.Name, Effects: cloneSceneEffectsPtr(el.Effects)})
				return
			}
		}
	}
	if bytes.Contains(raw, []byte("model3d")) || bytes.Contains(raw, []byte("am3d:")) {
		if xf.W <= 0 || xf.H <= 0 {
			return
		}
		var previewRID string
		sc := newXMLScanner(raw)
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			if sc.isLocal("poster") || sc.isLocal("blip") {
				if r := sc.attrValue("embed"); r != "" {
					previewRID = r
					break
				}
				if r := pptxAttrRID(sc); r != "" {
					previewRID = r
					break
				}
			}
		}
		if previewRID == "" {
			for _, rel := range el.rawRels {
				lowT := strings.ToLower(rel.Target)
				if strings.HasSuffix(lowT, ".png") || strings.HasSuffix(lowT, ".jpg") || strings.HasSuffix(lowT, ".jpeg") || strings.HasSuffix(lowT, ".webp") || strings.HasSuffix(lowT, ".svg") {
					previewRID = rel.ID
					break
				}
			}
		}
		if previewRID != "" && resolveRelData != nil {
			if target, imgData, ok := resolveRelData(previewRID); ok && len(imgData) > 0 {
				imgFmt := pptxDetectBulletImageFormat(target, imgData)
				scene.AddImage(&SceneImage{Data: imgData, Format: imgFmt, Bounds: localBounds, Matrix: mat, Opacity: 1, Alt: el.Name, Effects: cloneSceneEffectsPtr(el.Effects)})
				return
			}
		}
		pptxRenderModel3DFallbackToScene(scene, localBounds, mat, el.Name, fonts)
	}
}

// pptxComputeShapeConnectionPoint 计算形状指定连接位点idx在页面坐标空间下的世界坐标
// 入参: xf 形状最终变换参数, sp 形状几何属性, connIdx 连接位点索引
// 返回: gfxgo.Point 页面坐标空间下的连接点坐标
func pptxComputeShapeConnectionPoint(xf dmlTransform, sp dmlShapeProps, connIdx int) gfxgo.Point {
	local := gfxgo.Pt(xf.W*0.5, xf.H*0.5)
	if sp.CustomGeom != nil && connIdx >= 0 && connIdx < len(sp.CustomGeom.CxnLst) {
		cxn := sp.CustomGeom.CxnLst[connIdx]
		env, _ := evalDMLCustomGeomEnvWithUnit(*sp.CustomGeom, xf.W*emuPerPt, xf.H*emuPerPt)
		px := evalDMLGeomArg(cxn.PosX, env) / emuPerPt
		py := evalDMLGeomArg(cxn.PosY, env) / emuPerPt
		local = gfxgo.Pt(px, py)
	} else {
		switch connIdx % 4 {
		case 0:
			local = gfxgo.Pt(xf.W*0.5, 0)
		case 1:
			local = gfxgo.Pt(0, xf.H*0.5)
		case 2:
			local = gfxgo.Pt(xf.W*0.5, xf.H)
		case 3:
			local = gfxgo.Pt(xf.W, xf.H*0.5)
		}
	}
	return dmlTransformMatrix(xf).TransformPoint(local)
}

// pptxRecomputeConnectorTransform 按更新后的起止连接点重新计算连接符外框与翻转方向
// 入参: cxnXF 原始连接符变换参数, startPt 新起点世界坐标, endPt 新终点世界坐标, hasStart 起点是否更新, hasEnd 终点是否更新
// 返回: dmlTransform 重连后的连接符变换参数
func pptxRecomputeConnectorTransform(cxnXF dmlTransform, startPt, endPt gfxgo.Point, hasStart, hasEnd bool) dmlTransform {
	mat := dmlTransformMatrix(cxnXF)
	p0 := mat.TransformPoint(gfxgo.Pt(0, 0))
	p1 := mat.TransformPoint(gfxgo.Pt(cxnXF.W, cxnXF.H))
	if hasStart {
		p0 = startPt
	}
	if hasEnd {
		p1 = endPt
	}
	out := cxnXF
	out.X = math.Min(p0.X, p1.X)
	out.Y = math.Min(p0.Y, p1.Y)
	out.W = math.Abs(p1.X - p0.X)
	out.H = math.Abs(p1.Y - p0.Y)
	out.FlipH = p1.X < p0.X
	out.FlipV = p1.Y < p0.Y
	out.Rot = 0
	return out
}

// pptxApplyDirectConnectorRebind 当连接符锚定的任一目标形状经spAutoFit展开后动态更新直出连接符端点几何
// 入参: el 连接符元素, anchors 本页形状展开锚点映射表
// 返回: SlideElement 更新后的连接符元素副本
func pptxApplyDirectConnectorRebind(el SlideElement, anchors map[uint32]pptxShapeConnAnchor) SlideElement {
	stA, okS := anchors[el.StartConnectionID]
	enA, okE := anchors[el.EndConnectionID]
	if !(okS && stA.expanded) && !(okE && enA.expanded) {
		return el
	}
	var p0, p1 gfxgo.Point
	if okS {
		p0 = pptxComputeShapeConnectionPoint(stA.xf, stA.sp, el.StartConnectionIndex)
	}
	if okE {
		p1 = pptxComputeShapeConnectionPoint(enA.xf, enA.sp, el.EndConnectionIndex)
	}
	origXF := dmlTransform{X: el.Bounds.Min.X, Y: el.Bounds.Min.Y, W: el.Bounds.Width(), H: el.Bounds.Height(), Rot: el.Rotation, FlipH: el.FlipH, FlipV: el.FlipV}
	newXF := pptxRecomputeConnectorTransform(origXF, p0, p1, okS, okE)
	el.Bounds = gfxgo.RectXYWH(newXF.X, newXF.Y, newXF.W, newXF.H)
	el.Rotation = newXF.Rot
	el.FlipH = newXF.FlipH
	el.FlipV = newXF.FlipV
	return el
}

// pptxApplyResolvedConnectorRebind 当连接符锚定的任一目标形状经spAutoFit展开后动态更新解析连接符端点几何
// 入参: el 已解析连接符元素指针, anchors 本页形状展开锚点映射表
// 返回: *pptxResolvedElement 若发生重连则返回更新后的浅拷贝副本，否则返回原指针
func pptxApplyResolvedConnectorRebind(el *pptxResolvedElement, anchors map[uint32]pptxShapeConnAnchor) *pptxResolvedElement {
	if el == nil || !el.model.IsConnector {
		return el
	}
	stA, okS := anchors[el.model.StartConnectionID]
	enA, okE := anchors[el.model.EndConnectionID]
	if !(okS && stA.expanded) && !(okE && enA.expanded) {
		return el
	}
	var p0, p1 gfxgo.Point
	if okS {
		p0 = pptxComputeShapeConnectionPoint(stA.xf, stA.sp, el.model.StartConnectionIndex)
	}
	if okE {
		p1 = pptxComputeShapeConnectionPoint(enA.xf, enA.sp, el.model.EndConnectionIndex)
	}
	newXF := pptxRecomputeConnectorTransform(el.shapeProps.Transform, p0, p1, okS, okE)
	cp := *el
	cp.shapeProps.Transform = newXF
	cp.model.Bounds = gfxgo.RectXYWH(newXF.X, newXF.Y, newXF.W, newXF.H)
	cp.model.Rotation = newXF.Rot
	cp.model.FlipH = newXF.FlipH
	cp.model.FlipV = newXF.FlipV
	return &cp
}

// pptxApplyDirectPresentationRTL 将演示文稿级RTL方向应用于直出元素中未显式指定RTL方向的段落与子元素
// 入参: el 待应用默认RTL方向的元素指针
func pptxApplyDirectPresentationRTL(el *SlideElement) {
	if el == nil {
		return
	}
	for i := range el.Paragraphs {
		if !el.Paragraphs[i].hasExplicitRTL && !el.Paragraphs[i].RTL {
			el.Paragraphs[i].RTL = true
		}
	}
	for i := range el.Children {
		pptxApplyDirectPresentationRTL(&el.Children[i])
	}
}

// pptxParsePrintWhatSlidesPerPage 从ECMA-376 prnWhat属性解析每页讲义格数（非讲义返回0）
// 入参: prnWhat 打印内容类型属性值
// 返回: int 解析得到的讲义每页格数(1/2/3/4/6/9)，非讲义返回0
func pptxParsePrintWhatSlidesPerPage(prnWhat string) int {
	switch strings.ToLower(strings.TrimSpace(prnWhat)) {
	case "handouts1":
		return 1
	case "handouts2":
		return 2
	case "handouts3":
		return 3
	case "handouts4":
		return 4
	case "handouts6":
		return 6
	case "handouts9":
		return 9
	}
	return 0
}

// pptxMapPrintColor 按打印色彩模式(gray/pureBlkWht/invGray等)转换单个颜色
// 入参: c 原始颜色, mode 归一化后的打印色彩模式, isTextOrStroke 是否为文字或描边前景
// 返回: gfxgo.Color 转换后的打印颜色
func pptxMapPrintColor(c gfxgo.Color, mode string, isTextOrStroke bool) gfxgo.Color {
	if c.A <= 0 {
		return c
	}
	lum := 0.2126*float64(c.R) + 0.7152*float64(c.G) + 0.0722*float64(c.B)
	g := float32(math.Max(0, math.Min(1, lum)))
	switch mode {
	case "invgray":
		ig := 1 - g
		return gfxgo.Color{R: ig, G: ig, B: ig, A: c.A}
	case "pureblkwht", "blackwhite", "blackgraywhite":
		if isTextOrStroke {
			return gfxgo.Color{R: 0, G: 0, B: 0, A: c.A}
		}
		if lum < 0.35 {
			return gfxgo.Color{R: 0, G: 0, B: 0, A: c.A}
		}
		return gfxgo.Color{R: 1, G: 1, B: 1, A: c.A}
	case "ltgraywhite":
		if !isTextOrStroke && lum > 0.67 {
			return gfxgo.Color{R: 1, G: 1, B: 1, A: c.A}
		}
		return gfxgo.Color{R: g, G: g, B: g, A: c.A}
	case "graywhite":
		if !isTextOrStroke && lum > 0.86 {
			return gfxgo.Color{R: 1, G: 1, B: 1, A: c.A}
		}
		return gfxgo.Color{R: g, G: g, B: g, A: c.A}
	default:
		return gfxgo.Color{R: g, G: g, B: g, A: c.A}
	}
}

// pptxMapPrintPaint 按打印色彩模式就地转换ScenePaint纯色与渐变色标
// 入参: p 目标画刷指针, mode 归一化后的打印色彩模式, isTextOrStroke 是否为文字或描边前景
func pptxMapPrintPaint(p *ScenePaint, mode string, isTextOrStroke bool) {
	if p == nil || p.Kind == ScenePaintNone {
		return
	}
	p.Color = pptxMapPrintColor(p.Color, mode, isTextOrStroke)
	p.BackgroundColor = pptxMapPrintColor(p.BackgroundColor, mode, isTextOrStroke)
	for i := range p.Stops {
		p.Stops[i].Color = pptxMapPrintColor(p.Stops[i].Color, mode, isTextOrStroke)
	}
	if p.Kind == ScenePaintImage {
		if p.ImageEffects == nil {
			p.ImageEffects = &SceneImageEffects{Grayscale: true}
		} else {
			cp := *p.ImageEffects
			cp.Grayscale = true
			p.ImageEffects = &cp
		}
	}
}

// pptxApplyPrintColorMode 对整页PageScene就地应用PowerPoint打印色彩过滤(灰度或纯黑白高对比度)
// 入参: scene 目标页面场景指针, colorMode 打印色彩模式(clr/gray/pureBlkWht等)
func pptxApplyPrintColorMode(scene *PageScene, colorMode string) {
	if scene == nil {
		return
	}
	mode := strings.ToLower(strings.TrimSpace(colorMode))
	if mode == "" || mode == "clr" || mode == "color" || mode == "auto" {
		return
	}
	isPBW := mode == "pureblkwht" || mode == "blackwhite" || mode == "blackgraywhite"
	if isPBW {
		scene.Background = gfxgo.White
	} else {
		scene.Background = pptxMapPrintColor(scene.Background, mode, false)
	}
	for i := range scene.Elements {
		el := &scene.Elements[i]
		switch el.Kind {
		case SceneElementPath:
			if el.Path == nil {
				continue
			}
			if el.Path.Fill.Kind != ScenePaintNone {
				pptxMapPrintPaint(&el.Path.Fill, mode, false)
			}
			if el.Path.Stroke != nil {
				st := cloneSceneStrokePtr(el.Path.Stroke)
				pptxMapPrintPaint(&st.Paint, mode, true)
				el.Path.Stroke = st
			}
		case SceneElementText:
			if el.Text == nil {
				continue
			}
			el.Text.Color = pptxMapPrintColor(el.Text.Color, mode, true)
			if el.Text.Fill != nil {
				fp := cloneScenePaintPtr(el.Text.Fill)
				pptxMapPrintPaint(fp, mode, true)
				el.Text.Fill = fp
			}
			if el.Text.Stroke != nil {
				st := cloneSceneStrokePtr(el.Text.Stroke)
				pptxMapPrintPaint(&st.Paint, mode, true)
				el.Text.Stroke = st
			}
			if el.Text.UnderlineColor != nil {
				c := pptxMapPrintColor(*el.Text.UnderlineColor, mode, true)
				el.Text.UnderlineColor = &c
			}
			if el.Text.Background != nil {
				c := pptxMapPrintColor(*el.Text.Background, mode, false)
				el.Text.Background = &c
			}
		case SceneElementImage:
			if el.Image == nil {
				continue
			}
			var ie SceneImageEffects
			if el.Image.ImageEffects != nil {
				ie = *el.Image.ImageEffects
			}
			ie.Grayscale = true
			if isPBW {
				ie.LuminanceContrast = math.Max(ie.LuminanceContrast, 0.35)
			}
			el.Image.ImageEffects = &ie
		}
	}
}

// pptxDirectFontFingerprint 计算演示文稿内嵌字体与可缓存字体选项的确定性SHA-256指纹
// 入参: embFonts 演示文稿内嵌字体列表, opts 字体配置选项
// 返回: [32]byte 确定性指纹摘要
func pptxDirectFontFingerprint(embFonts []PresentationEmbeddedFont, opts FontOptions) [32]byte {
	h := sha256.New()
	var lenBuf [8]byte
	writeStr := func(s string) {
		binary.LittleEndian.PutUint64(lenBuf[:], uint64(len(s)))
		h.Write(lenBuf[:])
		h.Write([]byte(s))
	}
	if opts.DisableSystem {
		h.Write([]byte{1})
	} else {
		h.Write([]byte{0})
	}
	binary.LittleEndian.PutUint64(lenBuf[:], uint64(len(opts.Dirs)))
	h.Write(lenBuf[:])
	for _, d := range opts.Dirs {
		writeStr(d)
	}
	binary.LittleEndian.PutUint64(lenBuf[:], uint64(len(embFonts)))
	h.Write(lenBuf[:])
	for _, ef := range embFonts {
		writeStr(ef.Family)
		writeStr(ef.Style)
		binary.LittleEndian.PutUint64(lenBuf[:], uint64(len(ef.Data)))
		h.Write(lenBuf[:])
		h.Write(ef.Data)
	}
	var sum [32]byte
	copy(sum[:], h.Sum(nil))
	return sum
}

// pptxStyleRefItemToPublic 将内部主题引用索引与颜色规格转换为公开*SlideStyleRefItem
// 入参: idx 样式索引, fontIdx 字体槽位名(major/minor), spec 基准颜色规格, th 生效主题数据, clrMap 颜色映射表
// 返回: *SlideStyleRefItem 公开样式引用条目指针
func pptxStyleRefItemToPublic(idx int, fontIdx string, spec dmlColorSpec, th *themeData, clrMap map[string]string) *SlideStyleRefItem {
	out := &SlideStyleRefItem{Index: idx, FontIndex: fontIdx}
	if spec.Kind == dmlColorScheme && spec.Scheme != "" {
		out.SchemeColor = spec.Scheme
	}
	if spec.Kind != dmlColorNone {
		if c, ok := th.resolveColor(spec, clrMap, nil); ok {
			out.Color = cloneColorPtr(&c)
		}
	}
	return out
}

// pptxStyleRefToPublic 将内部pptxStyleRef转换为公开*SlideShapeStyleRef以支持主题切换后重算
// 入参: ref 内部主题样式引用, th 生效主题数据, clrMap 颜色映射表
// 返回: *SlideShapeStyleRef 公开形状样式引用指针，全空返回nil
func pptxStyleRefToPublic(ref pptxStyleRef, th *themeData, clrMap map[string]string) *SlideShapeStyleRef {
	if !ref.hasFill && !ref.hasLine && !ref.hasEffect && !ref.hasFont {
		return nil
	}
	out := &SlideShapeStyleRef{}
	if ref.hasFill {
		out.FillRef = pptxStyleRefItemToPublic(ref.fillIdx, "", ref.fillColor, th, clrMap)
	}
	if ref.hasLine {
		out.LineRef = pptxStyleRefItemToPublic(ref.lineIdx, "", ref.lineColor, th, clrMap)
	}
	if ref.hasEffect {
		out.EffectRef = pptxStyleRefItemToPublic(ref.effectIdx, "", ref.effectColor, th, clrMap)
	}
	if ref.hasFont {
		out.FontRef = pptxStyleRefItemToPublic(0, ref.fontIdx, ref.fontColor, th, clrMap)
	}
	return out
}

// pptxStyleRefItemColorSpec 将公开SlideStyleRefItem转换为内部dmlColorSpec
// 入参: it 样式引用条目指针
// 返回: dmlColorSpec 颜色规格
func pptxStyleRefItemColorSpec(it *SlideStyleRefItem) dmlColorSpec {
	if it == nil {
		return dmlColorSpec{}
	}
	if it.SchemeColor != "" {
		return dmlColorSpec{Kind: dmlColorScheme, Scheme: it.SchemeColor}
	}
	if it.Color != nil {
		return dmlColorSpec{Kind: dmlColorSRGB, RGB: *it.Color}
	}
	return dmlColorSpec{}
}

// pptxApplyDirectShapeStyleRef 根据当前主题数据与颜色映射按SlideElement.StyleRef补全缺失的填充、描边与效果
// 入参: el 目标元素指针, th 生效主题数据, clrMap 颜色映射表
func pptxApplyDirectShapeStyleRef(el *SlideElement, th *themeData, clrMap map[string]string) {
	if el == nil || el.StyleRef == nil || th == nil {
		return
	}
	localBounds := gfxgo.RectXYWH(0, 0, math.Max(el.Bounds.Width(), 100), math.Max(el.Bounds.Height(), 100))
	if el.Fill == nil && !el.UseGroupFill && el.StyleRef.FillRef != nil && el.StyleRef.FillRef.Index > 0 {
		spec := pptxStyleRefItemColorSpec(el.StyleRef.FillRef)
		var phClr *gfxgo.Color
		if spec.Kind != dmlColorNone {
			if c, ok := th.resolveColor(spec, clrMap, nil); ok {
				phClr = &c
			}
		}
		if tmpl, ok := th.lookupFmtFill(el.StyleRef.FillRef.Index); ok && tmpl.Kind != dmlFillNone {
			p := dmlFillToScenePaint(tmpl, localBounds, th, clrMap, phClr)
			if p.Kind != ScenePaintNone {
				el.Fill = &p
			}
		} else if phClr != nil {
			p := SolidScenePaint(*phClr)
			el.Fill = &p
		}
	}
	if el.Stroke == nil && el.StyleRef.LineRef != nil && el.StyleRef.LineRef.Index > 0 {
		spec := pptxStyleRefItemColorSpec(el.StyleRef.LineRef)
		var phClr *gfxgo.Color
		if spec.Kind != dmlColorNone {
			if c, ok := th.resolveColor(spec, clrMap, nil); ok {
				phClr = &c
			}
		}
		if tmpl, ok := th.lookupFmtLine(el.StyleRef.LineRef.Index); ok && !tmpl.NoFill {
			el.Stroke = dmlStrokeToSceneStroke(tmpl, localBounds, th, clrMap, phClr)
		} else if phClr != nil {
			el.Stroke = &SceneStroke{Paint: SolidScenePaint(*phClr), Width: 0.75, Cap: gfxgo.CapButt, Join: gfxgo.JoinMiter, MiterLimit: 8}
		}
	}
	if el.Effects == nil && el.StyleRef.EffectRef != nil && el.StyleRef.EffectRef.Index > 0 {
		spec := pptxStyleRefItemColorSpec(el.StyleRef.EffectRef)
		var phClr *gfxgo.Color
		if spec.Kind != dmlColorNone {
			if c, ok := th.resolveColor(spec, clrMap, nil); ok {
				phClr = &c
			}
		}
		idx := el.StyleRef.EffectRef.Index
		if idx > 0 && idx <= len(th.FmtScheme.EffectStyles) {
			el.Effects = dmlEffectsToSceneEffects(th.FmtScheme.EffectStyles[idx-1], th, clrMap, phClr)
		}
	}
}

// pptxTagSceneElementsSourceRef 为指定区间内尚未设置SourceRef/ShapeID/ObjectName/BuildTarget的场景图元写入稳定来源与动态时间轴锚点标识
// 入参: scene 页面场景指针, startIdx 起始图元索引, slideIdx 0基幻灯片索引, shapeID 形状稳定ID, objectName 形状对象名称
func pptxTagSceneElementsSourceRef(scene *PageScene, startIdx, slideIdx int, shapeID uint32, objectName string) {
	if scene == nil || slideIdx < 0 || shapeID == 0 || startIdx < 0 || startIdx >= len(scene.Elements) {
		return
	}
	ref := fmt.Sprintf("s:%d/id:%d", slideIdx, shapeID)
	sid := strconv.FormatUint(uint64(shapeID), 10)
	for i := startIdx; i < len(scene.Elements); i++ {
		if scene.Elements[i].SourceRef == "" {
			scene.Elements[i].SourceRef = ref
		}
		if scene.Elements[i].ShapeID == "" {
			scene.Elements[i].ShapeID = sid
		}
		if scene.Elements[i].ObjectName == "" && objectName != "" {
			scene.Elements[i].ObjectName = objectName
		}
		if scene.Elements[i].BuildTarget == "" {
			if scene.Elements[i].Kind == SceneElementPath {
				scene.Elements[i].BuildTarget = "bg"
			} else {
				scene.Elements[i].BuildTarget = "shape"
			}
		}
	}
}

// pptxResolveShowJumpTargetPage 解析ppaction://hlinkshowjump相对放映导航跳转目标页码
// 入参: uri 动作URI, curSlideIdx 当前0基幻灯片索引, totalSlides 总幻灯片数
// 返回: int 0基目标页码, bool 是否命中放映导航指令
func pptxResolveShowJumpTargetPage(uri string, curSlideIdx, totalSlides int) (int, bool) {
	low := strings.ToLower(strings.TrimSpace(uri))
	if !strings.HasPrefix(low, "ppaction://hlinkshowjump") || totalSlides <= 0 {
		return -1, false
	}
	switch {
	case strings.Contains(low, "jump=firstslide"):
		return 0, true
	case strings.Contains(low, "jump=lastslide"):
		return totalSlides - 1, true
	case strings.Contains(low, "jump=nextslide"):
		if curSlideIdx+1 < totalSlides {
			return curSlideIdx + 1, true
		}
		return -1, true
	case strings.Contains(low, "jump=previousslide"):
		if curSlideIdx-1 >= 0 {
			return curSlideIdx - 1, true
		}
		return -1, true
	}
	return -1, true
}

// pptxResolveSceneLinks 统一解析页面场景全部超链接的0基TargetPage（外部链接恒为-1）
// 入参: scene 页面场景指针, curSlideIdx 当前0基幻灯片索引, resolve 目标页码解析回调
func pptxResolveSceneLinks(scene *PageScene, curSlideIdx int, resolve func(uri string, curSlide int) int) {
	if scene == nil || len(scene.Links) == 0 {
		return
	}
	for i := range scene.Links {
		tp := -1
		if resolve != nil && scene.Links[i].URI != "" {
			tp = resolve(scene.Links[i].URI, curSlideIdx)
		}
		scene.Links[i].TargetPage = tp
	}
}

// pptxResolveDirectLinkTargetPage 在内存Presentation模型中解析内部幻灯片跳转URI对应的0基页码（外部链接返回-1）
// 入参: p 演示文稿模型, uri 链接或动作URI, curSlideIdx 当前0基幻灯片索引
// 返回: int 0基目标页码，外部或无效目标返回-1
func pptxResolveDirectLinkTargetPage(p *Presentation, uri string, curSlideIdx int) int {
	if p == nil || uri == "" {
		return -1
	}
	if tp, ok := pptxResolveShowJumpTargetPage(uri, curSlideIdx, len(p.Slides)); ok {
		return tp
	}
	if !pptxIsInternalSlideURI(uri) {
		return -1
	}
	presDir := pptxPartDirPrefix(cleanOPCPartPath(p.srcPresPath))
	norm := normalizeOPCPartName(pptxResolveInternalSlidePartPath(uri, presDir))
	if norm == "" {
		norm = normalizeOPCPartName(uri)
	}
	for i, sl := range p.Slides {
		if sl != nil && sl.jumpPartPath != "" && normalizeOPCPartName(sl.jumpPartPath) == norm {
			return i
		}
	}
	for i, sl := range p.Slides {
		if sl != nil && sl.srcPartPath != "" && normalizeOPCPartName(sl.srcPartPath) == norm {
			return i
		}
	}
	if n, ok := pptxParseSlideIndexFromURI(uri); ok && n >= 1 && n <= len(p.Slides) {
		return n - 1
	}
	return -1
}

// pptxSelectDirectObjDefault 从themeData.ObjectDefaults解析匹配当前元素类型的默认对象样式
// 入参: el 待继承元素, th 生效主题数据
// 返回: pptxObjDefault 解析后的默认对象样式
func pptxSelectDirectObjDefault(el SlideElement, th *themeData) pptxObjDefault {
	if th == nil {
		return pptxObjDefault{}
	}
	var raw []byte
	if el.Kind == "textbox" && len(th.ObjectDefaults.TxDef.RawXML) > 0 {
		raw = th.ObjectDefaults.TxDef.RawXML
	} else if el.IsConnector && len(th.ObjectDefaults.LnDef.RawXML) > 0 {
		raw = th.ObjectDefaults.LnDef.RawXML
	} else if (el.Kind == "shape" || el.Kind == "") && len(th.ObjectDefaults.SpDef.RawXML) > 0 {
		raw = th.ObjectDefaults.SpDef.RawXML
	}
	if len(raw) == 0 {
		return pptxObjDefault{}
	}
	return pptxParseObjDefault(raw)
}

// pptxDirectObjectDefaultListStyle 将主题ObjectDefaults中的默认文本列表样式转换为公开*SlideTextStyle
// 入参: el 待继承元素, th 生效主题数据, clrMap 颜色映射表
// 返回: *SlideTextStyle 主题默认列表样式指针，无配置返回nil
func pptxDirectObjectDefaultListStyle(el SlideElement, th *themeData, clrMap map[string]string) *SlideTextStyle {
	od := pptxSelectDirectObjDefault(el, th)
	if !od.present {
		return nil
	}
	return pptxListStyleToPublicWithPkg(od.lstStyle, th, clrMap, nil, "")
}

// pptxApplyDirectThemeObjectDefault 将主题ObjectDefaults中的缺省几何填充、描边、效果与文本框属性应用至非占位符内存元素
// 入参: el 待继承内存元素, th 生效主题数据, clrMap 颜色映射表
// 返回: SlideElement 应用主题对象默认样式后的元素副本
func pptxApplyDirectThemeObjectDefault(el SlideElement, th *themeData, clrMap map[string]string) SlideElement {
	od := pptxSelectDirectObjDefault(el, th)
	if !od.present {
		return el
	}
	localBounds := gfxgo.RectXYWH(0, 0, math.Max(el.Bounds.Width(), 1), math.Max(el.Bounds.Height(), 1))
	sp := pptxApplyStyleRef(od.shapeProps, od.styleRef, od.hasEffLst, &pptxThemeStyle{theme: th}, clrMap)
	if el.Fill == nil && !el.UseGroupFill && sp.Fill.Kind != dmlFillInherit && sp.Fill.Kind != dmlFillNone && sp.Fill.Kind != dmlFillBlip {
		fp := pptxFillToScenePaint(sp.Fill, "", localBounds, th, clrMap, nil)
		if fp.Kind != ScenePaintNone {
			el.Fill = &fp
		}
	}
	if el.Stroke == nil {
		if st := dmlStrokeToSceneStroke(sp.Stroke, localBounds, th, clrMap, nil); st != nil {
			el.Stroke = st
		}
	}
	if el.Effects == nil {
		if eff := dmlEffectsToSceneEffects(sp.Effects, th, clrMap, nil); eff != nil {
			el.Effects = eff
		}
	}
	bp := od.bodyProps
	if el.TextVerticalAlign == "" && bp.vAlign != "" {
		el.TextVerticalAlign = bp.vAlign
	}
	if el.TextPadding == [4]float64{} && (bp.hasTop || bp.hasRight || bp.hasBottom || bp.hasLeft) {
		el.TextPadding = [4]float64{bp.padTop, bp.padRight, bp.padBottom, bp.padLeft}
	}
	if el.TextWrap == nil && bp.hasWrap {
		w := bp.wrap
		el.TextWrap = &w
	}
	if el.TextDirection == "" && bp.hasVert {
		el.TextDirection = bp.vert
	}
	if el.TextRotation == 0 && bp.hasRot {
		el.TextRotation = bp.rot
	}
	if !el.TextAnchorCenter && bp.hasAnchorCtr && bp.anchorCtr {
		el.TextAnchorCenter = true
	}
	if el.TextColumnCount == 0 && bp.hasNumCol && bp.numCol > 0 {
		el.TextColumnCount = bp.numCol
	}
	if el.TextColumnSpacing == 0 && bp.hasSpcCol && bp.spcCol > 0 {
		el.TextColumnSpacing = bp.spcCol
	}
	if el.TextAutoFit == "" && bp.autoFit != "" {
		el.TextAutoFit = bp.autoFit
	}
	return el
}

// pptxNotesCustomSnapshot 计算备注自定义元素切片与独立背景的稳定摘要以检测外部修改
// 入参: elems 备注自定义元素指针列表, bg 备注页独立背景指针
// 返回: [32]byte 元素摘要, [32]byte 背景摘要
func pptxNotesCustomSnapshot(elems []*SlideElement, bg *ScenePaint) ([32]byte, [32]byte) {
	eSnap := pptxSlideFingerprint(&Slide{NotesElements: elems})
	bSnap := pptxSlideFingerprint(&Slide{NotesBackground: bg})
	return eSnap, bSnap
}

// pptxBuildNotesPageSceneCore 统一构建单页演讲者备注页PageScene供Presentation.NotesPageScene与Reader/pptxProvider复用
// 入参: slideIdx 0基幻灯片索引, slideNum 真实幻灯片页码(允许0), slideScene 已渲染好的单张幻灯片缩略图场景, nw/nh 备注页逻辑宽高(pt), notesMaster 可选备注母版, presTheme 可选演示文稿主题, defaultTxStyle 可选演示文稿默认文本样式, tblStyles 自定义表样式表, defTblStyleID 默认表样式GUID, notesText 备注纯文本, notesParas 备注富文本段落, notesElems 备注自定义元素, notesBg 备注页独立背景, notesShowMaster 备注页showMasterSp标志, notesClrOvr 备注页颜色覆写映射, fonts 字体目录, resolveLink 链接目标页码解析回调
// 返回: *PageScene 构建完成的演讲者备注页场景指针
func pptxBuildNotesPageSceneCore(slideIdx, slideNum int, slideScene *PageScene, nw, nh float64, notesMaster *SlideNotesMaster, presTheme *Theme, defaultTxStyle *SlideTextStyle, tblStyles map[string]*pptTableStyle, defTblStyleID string, notesText string, notesParas []SlideParagraph, notesElems []*SlideElement, notesBg *ScenePaint, notesShowMaster *bool, notesClrOvr map[string]string, fonts *fontCatalog, resolveLink func(string, int) int) *PageScene {
	if nw <= 0 {
		nw = pptxDefaultNotesWidthPt
	}
	if nh <= 0 {
		nh = pptxDefaultNotesHeightPt
	}
	if slideNum < 0 {
		slideNum = slideIdx + 1
	}
	scene := &PageScene{
		Index:      slideIdx,
		Width:      nw,
		Height:     nh,
		Background: gfxgo.White,
	}
	pageRect := gfxgo.RectXYWH(0, 0, nw, nh)
	numText := strconv.Itoa(slideNum)
	now := time.Now()
	var th *themeData
	clrMap := pptxCloneStringMap(pptxDefaultClrMap)
	hfTexts := make(map[string]string, 4)
	tSeq := 0
	showMasterSp := notesShowMaster == nil || *notesShowMaster
	var notesMasterRef *SlideMaster
	if notesMaster != nil {
		notesMasterRef = &SlideMaster{
			TitleStyle:   notesMaster.NotesStyle,
			BodyStyle:    notesMaster.NotesStyle,
			OtherStyle:   notesMaster.NotesStyle,
			Placeholders: notesMaster.Placeholders,
		}
		if notesMaster.Theme != nil {
			th = themeDataFromPublic(notesMaster.Theme)
		} else {
			th = themeDataFromPublic(presTheme)
		}
		for k, v := range notesMaster.ColorMap {
			if v != "" {
				clrMap[k] = v
			}
		}
		for k, v := range notesClrOvr {
			if v != "" {
				clrMap[k] = v
			}
		}
		var nmBg *ScenePaint
		if notesMaster.Background != nil && notesMaster.Background.Kind != ScenePaintNone {
			nmBg = notesMaster.Background
		} else if notesMaster.BackgroundRef != nil {
			nmBg = pptxResolveDirectBgRef(notesMaster.BackgroundRef, pageRect, th, clrMap)
		}
		if nmBg != nil {
			if nmBg.Kind == ScenePaintSolid {
				scene.Background = nmBg.Color
			} else {
				var pb gfxgo.PathBuilder
				pb.AddRect(pageRect)
				scene.AddPath(&ScenePath{Path: pb.Build(), Fill: *nmBg, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
			}
		}
		for _, ph := range notesMaster.Placeholders {
			if ph == nil {
				continue
			}
			pt := strings.ToLower(ph.Placeholder)
			if pt == "hdr" || pt == "ftr" || pt == "dt" {
				if txt := strings.TrimSpace(pptxParagraphsPlainText(ph.Paragraphs)); txt != "" {
					hfTexts[pt] = txt
				}
			}
		}
		if showMasterSp {
			for _, mel := range notesMaster.Elements {
				ev := pptxEvalDirectFieldsInElement(pptxInheritDirectElementStyle(mel, notesMasterRef, nil, defaultTxStyle, th, clrMap), numText, hfTexts, now)
				pptxRenderDirectElement(scene, fonts, -1, ev, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, th, clrMap, tblStyles, defTblStyleID, nil, nil, &tSeq, 0)
			}
		}
	} else {
		th = themeDataFromPublic(presTheme)
		for k, v := range notesClrOvr {
			if v != "" {
				clrMap[k] = v
			}
		}
	}
	if notesBg != nil && notesBg.Kind != ScenePaintNone {
		if notesBg.Kind == ScenePaintSolid {
			scene.Background = notesBg.Color
		} else {
			var pb gfxgo.PathBuilder
			pb.AddRect(pageRect)
			scene.AddPath(&ScenePath{Path: pb.Build(), Fill: *notesBg, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
		}
	}
	imgSlot := gfxgo.RectXYWH(nw*0.08, nh*0.07, nw*0.84, nh*0.40)
	bodySlot := gfxgo.RectXYWH(nw*0.08, nh*0.50, nw*0.84, nh*0.42)
	var masterBodyTemplate *SlideElement
	var slideBodyTemplate *SlideElement
	renderedNum := false
	hasMasterHF := func(phType string) bool {
		if notesMaster == nil || notesMaster.HeaderFooter == nil {
			return true
		}
		hf := notesMaster.HeaderFooter
		switch strings.ToLower(phType) {
		case "hdr":
			return hf.Header == nil || *hf.Header
		case "ftr":
			return hf.Footer == nil || *hf.Footer
		case "dt":
			return hf.DateTime == nil || *hf.DateTime
		case "sldnum":
			return hf.SlideNumber == nil || *hf.SlideNumber
		}
		return false
	}
	notesOverrideHFKey := make(map[string]bool)
	notesOverrideHFType := make(map[string]bool)
	for _, nel := range notesElems {
		if nel == nil {
			continue
		}
		pt := strings.ToLower(nel.Placeholder)
		if pt == "hdr" || pt == "ftr" || pt == "dt" || pt == "sldnum" {
			notesOverrideHFType[pt] = true
			notesOverrideHFKey[pt+"|"+strings.TrimSpace(nel.PlaceholderIndex)] = true
			if !nel.Hidden && (pt == "hdr" || pt == "ftr" || pt == "dt") {
				if txt := strings.TrimSpace(pptxParagraphsPlainText(nel.Paragraphs)); txt != "" {
					hfTexts[pt] = txt
				}
			}
		}
	}
	if notesMaster != nil {
		for _, ph := range notesMaster.Placeholders {
			if ph == nil {
				continue
			}
			pt := strings.ToLower(ph.Placeholder)
			switch pt {
			case "sldimg":
				if !ph.Bounds.Empty() {
					imgSlot = ph.Bounds
				}
			case "body":
				if !ph.Bounds.Empty() {
					bodySlot = ph.Bounds
				}
				masterBodyTemplate = ph
			case "hdr", "ftr", "dt", "sldnum":
				if !showMasterSp {
					continue
				}
				phKey := pt + "|" + strings.TrimSpace(ph.PlaceholderIndex)
				if notesOverrideHFKey[phKey] || notesOverrideHFType[pt] {
					continue
				}
				if hasMasterHF(pt) && !ph.Bounds.Empty() {
					ev := pptxEvalDirectFieldsInElement(pptxInheritDirectElementStyle(*ph, notesMasterRef, nil, defaultTxStyle, th, clrMap), numText, hfTexts, now)
					pptxRenderDirectElement(scene, fonts, -1, ev, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, th, clrMap, tblStyles, defTblStyleID, nil, nil, &tSeq, 0)
					if pt == "sldnum" {
						renderedNum = true
					}
				}
			}
		}
	}
	var customNotesElems []*SlideElement
	hasCustomBody := false
	for _, nel := range notesElems {
		if nel == nil || nel.Hidden {
			continue
		}
		pt := strings.ToLower(nel.Placeholder)
		switch pt {
		case "sldimg":
			if !nel.Bounds.Empty() {
				imgSlot = nel.Bounds
			}
		case "body":
			if !nel.Bounds.Empty() {
				bodySlot = nel.Bounds
			}
			slideBodyTemplate = nel
			hasCustomBody = true
		case "hdr", "ftr", "dt", "sldnum":
			if !hasMasterHF(pt) {
				continue
			}
			ev := pptxEvalDirectFieldsInElement(pptxInheritDirectElementStyle(*nel, notesMasterRef, nil, defaultTxStyle, th, clrMap), numText, hfTexts, now)
			if !ev.Bounds.Empty() {
				pptxRenderDirectElement(scene, fonts, -1, ev, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, th, clrMap, tblStyles, defTblStyleID, nil, nil, &tSeq, 0)
				if pt == "sldnum" {
					renderedNum = true
				}
			}
		default:
			customNotesElems = append(customNotesElems, nel)
		}
	}
	pptxEmbedSlideThumbnailIntoScene(scene, slideScene, imgSlot, true)
	bodyTemplate := masterBodyTemplate
	if slideBodyTemplate != nil {
		if masterBodyTemplate != nil {
			merged := pptxInheritDirectElementStyle(*slideBodyTemplate, &SlideMaster{Placeholders: []*SlideElement{masterBodyTemplate}}, nil, defaultTxStyle, th, clrMap)
			bodyTemplate = &merged
		} else {
			bodyTemplate = slideBodyTemplate
		}
	}
	var paras []SlideParagraph
	fromPlainNotes := false
	if len(notesParas) > 0 {
		paras = notesParas
	} else if hasCustomBody && slideBodyTemplate != nil && len(slideBodyTemplate.Paragraphs) > 0 {
		paras = slideBodyTemplate.Paragraphs
	} else if notesText != "" {
		fromPlainNotes = true
		lines := strings.Split(notesText, "\n")
		paras = make([]SlideParagraph, len(lines))
		for i, ln := range lines {
			paras[i] = SlideParagraph{
				Align: "left",
				Runs:  []SlideRun{{Text: ln}},
			}
		}
	}
	if len(paras) > 0 {
		if slideBodyTemplate != nil && slideBodyTemplate.ListStyle != nil {
			paras = pptxApplyDirectTextLevelStyle(paras, slideBodyTemplate.ListStyle, th, clrMap)
		}
		if masterBodyTemplate != nil && masterBodyTemplate.ListStyle != nil {
			paras = pptxApplyDirectTextLevelStyle(paras, masterBodyTemplate.ListStyle, th, clrMap)
		}
		if notesMaster != nil && notesMaster.NotesStyle != nil {
			paras = pptxApplyDirectTextLevelStyle(paras, notesMaster.NotesStyle, th, clrMap)
		}
		if defaultTxStyle != nil {
			paras = pptxApplyDirectTextLevelStyle(paras, defaultTxStyle, th, clrMap)
		}
		if fromPlainNotes {
			for pi := range paras {
				for ri := range paras[pi].Runs {
					rn := &paras[pi].Runs[ri]
					if rn.FontFamily == "" {
						rn.FontFamily = "Calibri"
					}
					if rn.FontSize <= 0 {
						rn.FontSize = 12
					}
					if !rn.NoFill && rn.Fill == nil && isZeroThemeColor(rn.Color) {
						rn.Color = gfxgo.Black
					}
				}
			}
		}
		paras = pptxResolveDirectAutoBullets(paras)
		paras, _ = pptxEvalDirectFieldsInParas(paras, numText, hfTexts, now)
		var bodyEl SlideElement
		if bodyTemplate != nil {
			bodyEl = pptxCloneElement(*bodyTemplate)
			bodyEl.Bounds = bodySlot
			bodyEl.Hidden = false
			if bodyEl.Kind == "" || (bodyEl.Kind == "textbox" && (bodyEl.Fill != nil || bodyEl.Stroke != nil || (bodyEl.PresetGeometry != "" && bodyEl.PresetGeometry != "rect") || bodyEl.CustomGeometry != nil)) {
				bodyEl.Kind = "shape"
			}
			if bodyEl.TextPadding == [4]float64{} {
				bodyEl.TextPadding = [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR}
			}
			if bodyEl.TextVerticalAlign == "" {
				bodyEl.TextVerticalAlign = "top"
			}
			if bodyEl.TextFontScale <= 0 {
				bodyEl.TextFontScale = 1.0
			}
		} else {
			bodyEl = SlideElement{
				Kind:              "textbox",
				Bounds:            bodySlot,
				TextPadding:       [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
				TextVerticalAlign: "top",
				TextFontScale:     1.0,
			}
		}
		bodyEl.Paragraphs = paras
		pptxRenderDirectElement(scene, fonts, -1, bodyEl, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, th, clrMap, tblStyles, defTblStyleID, nil, nil, &tSeq, 0)
	}
	for _, cel := range customNotesElems {
		ev := pptxEvalDirectFieldsInElement(pptxInheritDirectElementStyle(*cel, notesMasterRef, nil, defaultTxStyle, th, clrMap), numText, hfTexts, now)
		pptxRenderDirectElement(scene, fonts, -1, ev, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, th, clrMap, tblStyles, defTblStyleID, nil, nil, &tSeq, 0)
	}
	if !renderedNum && showMasterSp && hasMasterHF("sldnum") {
		numST := buildSceneText(fonts, nw-48, nh-28, 10, "Calibri", false, false, rgb8Color(0x64, 0x74, 0x8B), numText)
		scene.AddText(numST)
	}
	pptxResolveSceneLinks(scene, slideIdx, resolveLink)
	return materializePageSceneOutlines(scene, false)
}

// pptxAppendMasterPlaceholder 向母版或版式占位符切片追加新占位符并返回其指针
// 入参: dst 目标占位符切片指针, phType 占位符类型, phIdx 占位符索引, bounds 占位符位置与尺寸(pt)
// 返回: *SlideElement 新建占位符元素指针
func pptxAppendMasterPlaceholder(dst *[]*SlideElement, phType, phIdx string, bounds gfxgo.Rect) *SlideElement {
	el := &SlideElement{
		Kind:             "shape",
		Placeholder:      phType,
		PlaceholderIndex: phIdx,
		Bounds:           bounds,
		TextFontScale:    1,
	}
	*dst = append(*dst, el)
	return el
}

// pptxAppendMasterShape 向母版或版式装饰元素切片追加预置形状并返回新元素0基索引
// 入参: dst 目标装饰元素切片指针, preset 预置几何名称, bounds 元素位置与尺寸(pt), fill 可选填充画刷, stroke 可选描边配置
// 返回: int 新建形状元素索引
func pptxAppendMasterShape(dst *[]SlideElement, preset string, bounds gfxgo.Rect, fill *ScenePaint, stroke *SceneStroke) int {
	if preset == "" {
		preset = "rect"
	}
	*dst = append(*dst, SlideElement{
		Kind:           "shape",
		PresetGeometry: preset,
		Bounds:         bounds,
		Fill:           cloneScenePaintPtr(fill),
		Stroke:         cloneSceneStrokePtr(stroke),
		TextFontScale:  1,
	})
	return len(*dst) - 1
}

// pptxAppendMasterTextBox 向母版或版式装饰元素切片追加文本框并返回新元素0基索引
// 入参: dst 目标装饰元素切片指针, bounds 文本框位置与尺寸(pt), text 初始纯文本内容
// 返回: int 新建文本框元素索引
func pptxAppendMasterTextBox(dst *[]SlideElement, bounds gfxgo.Rect, text string) int {
	var paras []SlideParagraph
	if text != "" {
		lines := strings.Split(text, "\n")
		paras = make([]SlideParagraph, len(lines))
		for i, ln := range lines {
			paras[i] = SlideParagraph{Runs: []SlideRun{{Text: ln}}}
		}
	}
	*dst = append(*dst, SlideElement{
		Kind:          "textbox",
		Bounds:        bounds,
		Paragraphs:    paras,
		TextFontScale: 1,
	})
	return len(*dst) - 1
}

// pptxAppendMasterElement 向母版或版式装饰元素切片深拷贝追加自定义元素并返回新元素0基索引
// 入参: dst 目标装饰元素切片指针, el 待追加的幻灯片元素
// 返回: int 追加后的元素索引
func pptxAppendMasterElement(dst *[]SlideElement, el SlideElement) int {
	*dst = append(*dst, pptxCloneElement(el))
	return len(*dst) - 1
}

// pptxIsNotesStandardPlaceholder 判断占位符类型是否为演讲者备注页的默认标准占位符
// 入参: phType 占位符类型名称
// 返回: bool 为标准备注占位符时返回true
func pptxIsNotesStandardPlaceholder(phType string) bool {
	switch strings.ToLower(phType) {
	case "sldimg", "body", "sldnum", "hdr", "ftr", "dt":
		return true
	default:
		return false
	}
}

// pptxParagraphsHaveNotesContent 判断段落列表是否包含非空白文本、公式或图像项目符号
// 入参: paras 富文本段落列表
// 返回: bool 包含有效备注内容时返回true
func pptxParagraphsHaveNotesContent(paras []SlideParagraph) bool {
	for _, para := range paras {
		if len(para.BulletImage) > 0 {
			return true
		}
		for _, r := range para.Runs {
			if strings.TrimSpace(r.Text) != "" || r.Math != nil {
				return true
			}
		}
	}
	return false
}

// pptxSlideHasNotes 判断内存Slide是否包含非空演讲者备注内容（涵盖备注文本、富文本段落、自定义备注元素或独立备注背景）
// 入参: s 幻灯片模型指针
// 返回: bool 包含有效演讲者备注时返回true
func pptxSlideHasNotes(s *Slide) bool {
	if s == nil {
		return false
	}
	if strings.TrimSpace(s.Notes) != "" {
		return true
	}
	if pptxParagraphsHaveNotesContent(s.NotesParagraphs) {
		return true
	}
	if s.NotesBackground != nil && s.NotesBackground.Kind != ScenePaintNone {
		return true
	}
	for _, el := range s.NotesElements {
		if el == nil || el.Hidden {
			continue
		}
		if !pptxIsNotesStandardPlaceholder(el.Placeholder) {
			return true
		}
		if strings.EqualFold(el.Placeholder, "body") && pptxParagraphsHaveNotesContent(el.Paragraphs) {
			return true
		}
	}
	return false
}

// HasNotes 返回当前幻灯片是否包含非空演讲者备注内容（涵盖备注文本、富文本段落、自定义备注元素或独立备注背景）
// 返回: bool 包含有效演讲者备注时返回true
func (s *Slide) HasNotes() bool {
	return pptxSlideHasNotes(s)
}

// PlainText 提取当前幻灯片全部可见元素的纯文本并按元素顺序以换行符拼接返回
// 返回: string 幻灯片纯文本内容
func (s *Slide) PlainText() string {
	if s == nil || len(s.Elements) == 0 {
		return ""
	}
	var parts []string
	var walk func(el SlideElement, depth int)
	walk = func(el SlideElement, depth int) {
		if el.Hidden || depth >= pptxMaxGroupDepth {
			return
		}
		switch el.Kind {
		case "group":
			for _, ch := range el.Children {
				walk(ch, depth+1)
			}
		case "table":
			if el.Table == nil {
				return
			}
			for _, row := range el.Table.Rows {
				var rowTexts []string
				for _, cell := range row {
					if cell.Merged {
						continue
					}
					ct := strings.TrimSpace(pptxParagraphsPlainText(cell.Paragraphs))
					if ct == "" {
						ct = strings.TrimSpace(cell.Text)
					}
					if ct != "" {
						rowTexts = append(rowTexts, ct)
					}
				}
				if len(rowTexts) > 0 {
					parts = append(parts, strings.Join(rowTexts, "\t"))
				}
			}
		case "chart":
			if el.Chart != nil {
				pptxCollectChartPlainText(el.Chart, &parts)
			}
		case "smartart":
			if el.SmartArt != nil {
				if st := strings.TrimSpace(extractSmartArtText(el.SmartArt)); st != "" {
					parts = append(parts, st)
				}
			}
		default:
			if txt := strings.TrimSpace(pptxParagraphsPlainText(el.Paragraphs)); txt != "" {
				parts = append(parts, txt)
			}
		}
	}
	for _, el := range s.Elements {
		if el != nil {
			walk(*el, 0)
		}
	}
	return strings.Join(parts, "\n")
}

// ReapplyThemeStyle 根据新的公开Theme与颜色映射表按SlideElement.StyleRef重新求值形状填充、描边、效果与默认文本色
// 入参: theme 新主题定义指针, clrMap 颜色槽位映射表（可为nil采用默认映射）
func (el *SlideElement) ReapplyThemeStyle(theme *Theme, clrMap map[string]string) {
	if el == nil || el.StyleRef == nil || theme == nil {
		return
	}
	th := themeDataFromPublic(theme)
	if th == nil {
		return
	}
	effMap := clrMap
	if len(effMap) == 0 {
		effMap = pptxDefaultClrMap
	}
	if el.StyleRef.FillRef != nil {
		el.Fill = nil
	}
	if el.StyleRef.LineRef != nil {
		el.Stroke = nil
	}
	if el.StyleRef.EffectRef != nil {
		el.Effects = nil
	}
	pptxApplyDirectShapeStyleRef(el, th, effMap)
	if el.StyleRef.FontRef != nil {
		spec := pptxStyleRefItemColorSpec(el.StyleRef.FontRef)
		var fc gfxgo.Color
		hasFC := false
		if spec.Kind != dmlColorNone {
			fc, hasFC = th.resolveColor(spec, effMap, nil)
		}
		fontFam := ""
		if strings.EqualFold(el.StyleRef.FontRef.FontIndex, "major") {
			fontFam = th.MajorFont.Latin
		} else if strings.EqualFold(el.StyleRef.FontRef.FontIndex, "minor") {
			fontFam = th.MinorFont.Latin
		}
		for pi := range el.Paragraphs {
			for ri := range el.Paragraphs[pi].Runs {
				rn := &el.Paragraphs[pi].Runs[ri]
				if hasFC && !rn.NoFill && rn.Fill == nil {
					rn.Color = fc
				}
				if fontFam != "" && rn.FontFamily == "" {
					rn.FontFamily = fontFam
				}
			}
		}
	}
}

// VerifyPassword 校验给定口令是否匹配演示文稿修改保护口令哈希或明文口令配置
// 入参: password 待校验口令字节
// 返回: bool 口令是否匹配
func (p *PresentationProtection) VerifyPassword(password []byte) bool {
	ok, err := p.VerifyPasswordContext(context.Background(), password)
	return err == nil && ok
}

// VerifyPasswordContext 携带上下文校验给定口令是否匹配演示文稿修改保护口令哈希或明文口令配置
// 入参: ctx 取消上下文，nil采用Background, password 待校验口令字节
// 返回: bool 口令是否匹配, error 取消或非法哈希参数错误
func (p *PresentationProtection) VerifyPasswordContext(ctx context.Context, password []byte) (bool, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return false, err
	}
	if p == nil {
		return false, nil
	}
	if len(p.Hash.Hash) > 0 || p.Hash.LegacyXOR != 0 {
		return verifyProtectionPasswordContext(ctx, password, p.Hash)
	}
	if len(p.Password) > 0 {
		return subtle.ConstantTimeCompare(password, p.Password) == 1, nil
	}
	return false, nil
}

// Presentation 返回当前PPTX文档的独立深拷贝结构化演示文稿模型（关闭后返回os.ErrClosed）
// 返回: *Presentation 结构化演示文稿模型, error 关闭状态、格式或解析错误
func (r *Reader) Presentation() (*Presentation, error) {
	return r.PresentationContext(context.Background())
}

// PresentationContext 携带上下文返回当前PPTX文档的独立深拷贝结构化演示文稿模型（支持中途取消）
// 入参: ctx 取消上下文，nil采用Background
// 返回: *Presentation 结构化演示文稿模型, error 关闭状态、取消、格式或解析错误
func (r *Reader) PresentationContext(ctx context.Context) (*Presentation, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	return r.presentationLocked(ctx)
}

// NotesPageScene 直接复用已缓存pptxProvider与字体目录按单页渲染PPTX指定0基幻灯片的演讲者备注页PageScene
// 入参: ctx 取消上下文，nil采用Background, slideIdx 0基幻灯片索引
// 返回: *PageScene 备注页场景指针, error 关闭、格式、取消或越界错误
func (r *Reader) NotesPageScene(ctx context.Context, slideIdx int) (*PageScene, error) {
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	prov, ok := r.provider.(*pptxProvider)
	if !ok || prov == nil {
		return nil, ErrUnsupportedFormat
	}
	return prov.pptxNotesPageScene(ctx, slideIdx, r.fonts)
}

// HandoutPageScene 直接从PPTX只读Reader将指定幻灯片索引按1/2/3/4/6/9格拼版渲染为单张讲义PageScene
// 入参: ctx 取消上下文，nil采用Background, slideIndices 待拼版的0基幻灯片索引列表, slidesPerPage 每页格数(1/2/3/4/6/9)
// 返回: *PageScene 讲义拼版页面场景指针, error 关闭、格式、取消、格数或越界错误
func (r *Reader) HandoutPageScene(ctx context.Context, slideIndices []int, slidesPerPage int) (*PageScene, error) {
	pres, err := r.PresentationContext(ctx)
	if err != nil {
		return nil, err
	}
	var opts []ReadOption
	opts = append(opts, WithFonts(r.fontOpts))
	if r.warning != nil {
		opts = append(opts, WithReadWarning(r.warning))
	}
	return pres.HandoutPageScene(ctx, slideIndices, slidesPerPage, opts...)
}

// HandoutPageSceneWithOrder 直接从PPTX只读Reader按指定排布顺序将幻灯片拼版渲染为单张讲义PageScene
// 入参: ctx 取消上下文，nil采用Background, slideIndices 待拼版的0基幻灯片索引列表, slidesPerPage 每页格数(1/2/3/4/6/9), order 排布顺序("horizontal"或"vertical")
// 返回: *PageScene 讲义拼版页面场景指针, error 关闭、格式、取消、格数或越界错误
func (r *Reader) HandoutPageSceneWithOrder(ctx context.Context, slideIndices []int, slidesPerPage int, order string) (*PageScene, error) {
	pres, err := r.PresentationContext(ctx)
	if err != nil {
		return nil, err
	}
	var opts []ReadOption
	opts = append(opts, WithFonts(r.fontOpts))
	if r.warning != nil {
		opts = append(opts, WithReadWarning(r.warning))
	}
	return pres.HandoutPageSceneWithOrder(ctx, slideIndices, slidesPerPage, order, opts...)
}

// AddPlaceholder 向幻灯片母版追加占位符元素并返回其指针
// 入参: phType 占位符类型, phIdx 占位符索引, bounds 占位符位置与尺寸(pt)
// 返回: *SlideElement 新建占位符元素指针
func (m *SlideMaster) AddPlaceholder(phType, phIdx string, bounds gfxgo.Rect) *SlideElement {
	if m == nil {
		return nil
	}
	return pptxAppendMasterPlaceholder(&m.Placeholders, phType, phIdx, bounds)
}

// AddShape 向幻灯片母版追加背景装饰预置形状元素并返回新元素在Elements中的0基索引
// 入参: preset 预置几何名称, bounds 元素位置与尺寸(pt), fill 可选填充画刷, stroke 可选描边配置
// 返回: int 新建形状元素索引，接收者为空时返回-1
func (m *SlideMaster) AddShape(preset string, bounds gfxgo.Rect, fill *ScenePaint, stroke *SceneStroke) int {
	if m == nil {
		return -1
	}
	return pptxAppendMasterShape(&m.Elements, preset, bounds, fill, stroke)
}

// AddTextBox 向幻灯片母版追加背景装饰文本框元素并返回新元素在Elements中的0基索引
// 入参: bounds 文本框位置与尺寸(pt), text 初始纯文本内容
// 返回: int 新建文本框元素索引，接收者为空时返回-1
func (m *SlideMaster) AddTextBox(bounds gfxgo.Rect, text string) int {
	if m == nil {
		return -1
	}
	return pptxAppendMasterTextBox(&m.Elements, bounds, text)
}

// AddElement 向幻灯片母版追加自定义背景装饰元素并返回新元素在Elements中的0基索引
// 入参: el 待追加的幻灯片元素
// 返回: int 追加后的元素索引，接收者为空时返回-1
func (m *SlideMaster) AddElement(el SlideElement) int {
	if m == nil {
		return -1
	}
	return pptxAppendMasterElement(&m.Elements, el)
}

// AddPlaceholder 向幻灯片版式追加占位符元素并返回其指针
// 入参: phType 占位符类型, phIdx 占位符索引, bounds 占位符位置与尺寸(pt)
// 返回: *SlideElement 新建占位符元素指针
func (l *SlideLayout) AddPlaceholder(phType, phIdx string, bounds gfxgo.Rect) *SlideElement {
	if l == nil {
		return nil
	}
	return pptxAppendMasterPlaceholder(&l.Placeholders, phType, phIdx, bounds)
}

// AddShape 向幻灯片版式追加背景装饰预置形状元素并返回新元素在Elements中的0基索引
// 入参: preset 预置几何名称, bounds 元素位置与尺寸(pt), fill 可选填充画刷, stroke 可选描边配置
// 返回: int 新建形状元素索引，接收者为空时返回-1
func (l *SlideLayout) AddShape(preset string, bounds gfxgo.Rect, fill *ScenePaint, stroke *SceneStroke) int {
	if l == nil {
		return -1
	}
	return pptxAppendMasterShape(&l.Elements, preset, bounds, fill, stroke)
}

// AddTextBox 向幻灯片版式追加背景装饰文本框元素并返回新元素在Elements中的0基索引
// 入参: bounds 文本框位置与尺寸(pt), text 初始纯文本内容
// 返回: int 新建文本框元素索引，接收者为空时返回-1
func (l *SlideLayout) AddTextBox(bounds gfxgo.Rect, text string) int {
	if l == nil {
		return -1
	}
	return pptxAppendMasterTextBox(&l.Elements, bounds, text)
}

// AddElement 向幻灯片版式追加自定义背景装饰元素并返回新元素在Elements中的0基索引
// 入参: el 待追加的幻灯片元素
// 返回: int 追加后的元素索引，接收者为空时返回-1
func (l *SlideLayout) AddElement(el SlideElement) int {
	if l == nil {
		return -1
	}
	return pptxAppendMasterElement(&l.Elements, el)
}

// AddPlaceholder 向备注母版追加占位符元素并返回其指针
// 入参: phType 占位符类型, phIdx 占位符索引, bounds 占位符位置与尺寸(pt)
// 返回: *SlideElement 新建占位符元素指针
func (m *SlideNotesMaster) AddPlaceholder(phType, phIdx string, bounds gfxgo.Rect) *SlideElement {
	if m == nil {
		return nil
	}
	return pptxAppendMasterPlaceholder(&m.Placeholders, phType, phIdx, bounds)
}

// AddShape 向备注母版追加背景装饰预置形状元素并返回新元素在Elements中的0基索引
// 入参: preset 预置几何名称, bounds 元素位置与尺寸(pt), fill 可选填充画刷, stroke 可选描边配置
// 返回: int 新建形状元素索引，接收者为空时返回-1
func (m *SlideNotesMaster) AddShape(preset string, bounds gfxgo.Rect, fill *ScenePaint, stroke *SceneStroke) int {
	if m == nil {
		return -1
	}
	return pptxAppendMasterShape(&m.Elements, preset, bounds, fill, stroke)
}

// AddTextBox 向备注母版追加背景装饰文本框元素并返回新元素在Elements中的0基索引
// 入参: bounds 文本框位置与尺寸(pt), text 初始纯文本内容
// 返回: int 新建文本框元素索引，接收者为空时返回-1
func (m *SlideNotesMaster) AddTextBox(bounds gfxgo.Rect, text string) int {
	if m == nil {
		return -1
	}
	return pptxAppendMasterTextBox(&m.Elements, bounds, text)
}

// AddElement 向备注母版追加自定义背景装饰元素并返回新元素在Elements中的0基索引
// 入参: el 待追加的幻灯片元素
// 返回: int 追加后的元素索引，接收者为空时返回-1
func (m *SlideNotesMaster) AddElement(el SlideElement) int {
	if m == nil {
		return -1
	}
	return pptxAppendMasterElement(&m.Elements, el)
}

// AddPlaceholder 向讲义母版追加占位符元素并返回其指针
// 入参: phType 占位符类型, phIdx 占位符索引, bounds 占位符位置与尺寸(pt)
// 返回: *SlideElement 新建占位符元素指针
func (h *SlideHandoutMaster) AddPlaceholder(phType, phIdx string, bounds gfxgo.Rect) *SlideElement {
	if h == nil {
		return nil
	}
	return pptxAppendMasterPlaceholder(&h.Placeholders, phType, phIdx, bounds)
}

// AddShape 向讲义母版追加背景装饰预置形状元素并返回新元素在Elements中的0基索引
// 入参: preset 预置几何名称, bounds 元素位置与尺寸(pt), fill 可选填充画刷, stroke 可选描边配置
// 返回: int 新建形状元素索引，接收者为空时返回-1
func (h *SlideHandoutMaster) AddShape(preset string, bounds gfxgo.Rect, fill *ScenePaint, stroke *SceneStroke) int {
	if h == nil {
		return -1
	}
	return pptxAppendMasterShape(&h.Elements, preset, bounds, fill, stroke)
}

// AddTextBox 向讲义母版追加背景装饰文本框元素并返回新元素在Elements中的0基索引
// 入参: bounds 文本框位置与尺寸(pt), text 初始纯文本内容
// 返回: int 新建文本框元素索引，接收者为空时返回-1
func (h *SlideHandoutMaster) AddTextBox(bounds gfxgo.Rect, text string) int {
	if h == nil {
		return -1
	}
	return pptxAppendMasterTextBox(&h.Elements, bounds, text)
}

// AddElement 向讲义母版追加自定义背景装饰元素并返回新元素在Elements中的0基索引
// 入参: el 待追加的幻灯片元素
// 返回: int 追加后的元素索引，接收者为空时返回-1
func (h *SlideHandoutMaster) AddElement(el SlideElement) int {
	if h == nil {
		return -1
	}
	return pptxAppendMasterElement(&h.Elements, el)
}

// directFontState 返回或并发安全懒初始化当前Presentation的直连字体缓存指针状态
// 返回: *pptxDirectFontState 并发安全字体缓存状态指针
func (p *Presentation) directFontState() *pptxDirectFontState {
	pptxDirectFontInitMu.Lock()
	st := p.directFont
	if st == nil {
		st = &pptxDirectFontState{}
		p.directFont = st
	}
	pptxDirectFontInitMu.Unlock()
	return st
}

// directFontCatalog 获取或按内嵌字体指纹重建并缓存内存直连渲染复用的字体目录
// 入参: cfg 阅读器字体与诊断配置
// 返回: *fontCatalog 可复用的并发安全字体目录, error FontCache已关闭时返回os.ErrClosed
func (p *Presentation) directFontCatalog(cfg readerConfig) (*fontCatalog, error) {
	if cfg.sharedFonts != nil {
		fonts := cfg.sharedFonts
		for _, ef := range p.EmbeddedFonts {
			if len(ef.Data) > 0 && ef.Family != "" {
				_ = fonts.registerEmbedded(ef.Family, ef.Style, ef.Data, "")
			}
		}
		return fonts, nil
	}
	if cfg.fontCache != nil {
		fonts := cfg.fontCache.catalogFor(cfg.warning)
		if fonts == nil {
			return nil, os.ErrClosed
		}
		for _, ef := range p.EmbeddedFonts {
			if len(ef.Data) > 0 && ef.Family != "" {
				_ = fonts.registerEmbedded(ef.Family, ef.Style, ef.Data, "")
			}
		}
		return fonts, nil
	}
	cacheable := cfg.fontOpts.Lookup == nil && len(cfg.fontOpts.FS) == 0 && cfg.warning == nil
	if !cacheable {
		fonts := newFontCatalogWithOptions(cfg.fontOpts, cfg.warning)
		for _, ef := range p.EmbeddedFonts {
			if len(ef.Data) > 0 && ef.Family != "" {
				_ = fonts.registerEmbedded(ef.Family, ef.Style, ef.Data, "")
			}
		}
		return fonts, nil
	}
	fp := pptxDirectFontFingerprint(p.EmbeddedFonts, cfg.fontOpts)
	st := p.directFontState()
	st.mu.Lock()
	if st.init && st.cat != nil && st.fp == fp {
		fonts := st.cat
		st.mu.Unlock()
		return fonts, nil
	}
	st.mu.Unlock()
	fonts := newFontCatalogWithOptions(cfg.fontOpts, cfg.warning)
	for _, ef := range p.EmbeddedFonts {
		if len(ef.Data) > 0 && ef.Family != "" {
			_ = fonts.registerEmbedded(ef.Family, ef.Style, ef.Data, "")
		}
	}
	st.mu.Lock()
	st.cat = fonts
	st.fp = fp
	st.init = true
	st.mu.Unlock()
	return fonts, nil
}

// PageScene 不经ZIP往返直接从内存Presentation构建指定0基页码的矢量PageScene（支持WithFonts/WithFontCache/WithSceneOutlineMode/WithReadWarning）
// 入参: ctx 取消上下文，nil采用Background, index 0基幻灯片索引, opts 可选字体、轮廓模式与诊断配置项
// 返回: *PageScene 单页矢量场景指针, error 参数、取消或越界错误
func (p *Presentation) PageScene(ctx context.Context, index int, opts ...ReadOption) (*PageScene, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	cfg := applyReaderOptions(opts)
	clear(cfg.password)
	cfg.password = nil
	fonts, err := p.directFontCatalog(cfg)
	if err != nil {
		return nil, err
	}
	tblStyles := pptxBuildDirectTableStyleMap(p.TableStyles)
	sc, err := pptxRenderDirectSlide(ctx, p, index, fonts, tblStyles, cfg.showComments)
	if err != nil {
		return nil, err
	}
	if cfg.sceneOutlineMode != SceneOutlineSkip {
		return materializePageSceneOutlines(sc, false), nil
	}
	return sc, nil
}

// Layout 直接从内存Presentation执行零ZIP往返矢量排版并返回全部幻灯片的PageScene（支持WithFonts/WithFontCache/WithSceneOutlineMode/WithReadWarning/WithSkipHiddenSlides）
// 入参: ctx 取消上下文，nil采用Background, opts 可选阅读器与字体配置项
// 返回: []*PageScene 全部幻灯片的页面场景切片, error 参数、取消或排版错误
func (p *Presentation) Layout(ctx context.Context, opts ...ReadOption) ([]*PageScene, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	cfg := applyReaderOptions(opts)
	clear(cfg.password)
	cfg.password = nil
	fonts, err := p.directFontCatalog(cfg)
	if err != nil {
		return nil, err
	}
	tblStyles := pptxBuildDirectTableStyleMap(p.TableStyles)
	materialize := cfg.sceneOutlineMode != SceneOutlineSkip
	scenes := make([]*PageScene, 0, len(p.Slides))
	for i, sl := range p.Slides {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if cfg.skipHiddenSlides && sl != nil && sl.Hidden {
			continue
		}
		sc, err := pptxRenderDirectSlide(ctx, p, i, fonts, tblStyles, cfg.showComments)
		if err != nil {
			return nil, err
		}
		sc.Index = len(scenes)
		if materialize {
			materializePageSceneOutlines(sc, false)
		}
		scenes = append(scenes, sc)
	}
	return scenes, nil
}

// NotesPageScene 渲染指定0基幻灯片的演讲者备注页独立PageScene（含备注母版背景与页眉页脚、notesSlide自定义形状/图片/文本框定位与演讲者备注正文）
// 入参: ctx 取消上下文，nil采用Background, slideIdx 0基幻灯片索引, opts 可选字体、批注与诊断配置项
// 返回: *PageScene 备注页场景指针, error 参数、取消或越界错误
func (p *Presentation) NotesPageScene(ctx context.Context, slideIdx int, opts ...ReadOption) (*PageScene, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if slideIdx < 0 || slideIdx >= len(p.Slides) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, slideIdx, len(p.Slides))
	}
	cfg := applyReaderOptions(opts)
	clear(cfg.password)
	cfg.password = nil
	fonts, err := p.directFontCatalog(cfg)
	if err != nil {
		return nil, err
	}
	tblStyles := pptxBuildDirectTableStyleMap(p.TableStyles)
	slideScene, err := pptxRenderDirectSlide(ctx, p, slideIdx, fonts, tblStyles, cfg.showComments)
	if err != nil {
		return nil, err
	}
	var notesText string
	var notesParas []SlideParagraph
	var notesElems []*SlideElement
	var notesBg *ScenePaint
	var notesShowMaster *bool
	var notesClrOvr map[string]string
	origIdx := slideIdx
	if sl := p.Slides[slideIdx]; sl != nil {
		notesText = sl.Notes
		notesParas = sl.NotesParagraphs
		notesElems = sl.NotesElements
		notesBg = sl.NotesBackground
		notesShowMaster = sl.NotesShowMasterShapes
		notesClrOvr = sl.NotesColorMapOverride
		if sl.hasOrigSlideIdx {
			origIdx = sl.origSlideIdx
		}
	}
	slideNum := pptxEffectiveFirstSlideNum(p.FirstSlideNum, p.HasFirstSlideNum) + origIdx
	return pptxBuildNotesPageSceneCore(slideIdx, slideNum, slideScene, p.NotesWidth, p.NotesHeight, p.NotesMaster, p.Theme, p.DefaultTextStyle, tblStyles, p.DefaultTableStyleID, notesText, notesParas, notesElems, notesBg, notesShowMaster, notesClrOvr, fonts, func(uri string, cur int) int {
		return pptxResolveDirectLinkTargetPage(p, uri, cur)
	}), nil
}

// HandoutPageScene 将指定幻灯片索引列表按1/2/3/4/6/9格拼版渲染为单张讲义PageScene（支持SlideHandoutMaster.Order横向/纵向排布与3格右侧笔记横线区）
// 入参: ctx 取消上下文，nil采用Background, slideIndices 待拼版的0基幻灯片索引列表, slidesPerPage 每页格数(支持1/2/3/4/6/9), opts 可选字体与诊断配置项
// 返回: *PageScene 讲义拼版页面场景指针, error 参数、格数非法、取消或越界错误
func (p *Presentation) HandoutPageScene(ctx context.Context, slideIndices []int, slidesPerPage int, opts ...ReadOption) (*PageScene, error) {
	order := "horizontal"
	if p != nil && p.HandoutMaster != nil && p.HandoutMaster.Order != "" {
		order = p.HandoutMaster.Order
	}
	return p.HandoutPageSceneWithOrder(ctx, slideIndices, slidesPerPage, order, opts...)
}

// HandoutPageSceneWithOrder 将指定幻灯片索引列表按1/2/3/4/6/9格与指定横向或纵向排布顺序拼版渲染为单张讲义PageScene
// 入参: ctx 取消上下文，nil采用Background, slideIndices 待拼版的0基幻灯片索引列表, slidesPerPage 每页格数(支持1/2/3/4/6/9), order 排布顺序("horizontal"或"vertical"), opts 可选字体与诊断配置项
// 返回: *PageScene 讲义拼版页面场景指针, error 参数、格数非法、取消或越界错误
func (p *Presentation) HandoutPageSceneWithOrder(ctx context.Context, slideIndices []int, slidesPerPage int, order string, opts ...ReadOption) (*PageScene, error) {
	handoutPageNum := 1
	if len(slideIndices) > 0 && slidesPerPage > 0 && slideIndices[0] >= 0 {
		handoutPageNum = slideIndices[0]/slidesPerPage + 1
	}
	framed := true
	colorMode := ""
	if p != nil && p.PresentationProperties != nil {
		if p.PresentationProperties.FrameSlides != nil {
			framed = *p.PresentationProperties.FrameSlides
		}
		colorMode = p.PresentationProperties.PrintColorMode
	}
	return p.handoutPageSceneCore(ctx, slideIndices, slidesPerPage, order, handoutPageNum, framed, colorMode, opts...)
}

// handoutPageSceneCore 按显式讲义页码、外框与打印色彩模式渲染单张讲义拼版PageScene
// 入参: ctx 取消上下文, slideIndices 当前讲义页包含的0基幻灯片索引列表, slidesPerPage 每页格数, order 排布顺序, handoutPageNum 1基讲义页码, framed 是否绘制缩略图外框, colorMode 打印色彩模式, opts 可选字体与诊断配置项
// 返回: *PageScene 讲义拼版页面场景指针, error 参数、格数非法、取消或越界错误
func (p *Presentation) handoutPageSceneCore(ctx context.Context, slideIndices []int, slidesPerPage int, order string, handoutPageNum int, framed bool, colorMode string, opts ...ReadOption) (*PageScene, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	pw := p.NotesWidth
	if pw <= 0 {
		pw = pptxDefaultNotesWidthPt
	}
	ph := p.NotesHeight
	if ph <= 0 {
		ph = pptxDefaultNotesHeightPt
	}
	slots, noteZones, ok := pptxComputeHandoutSlotsWithOrder(pw, ph, slidesPerPage, order)
	if !ok {
		return nil, fmt.Errorf("%w: unsupported handout slidesPerPage %d (must be 1, 2, 3, 4, 6, or 9)", ErrInvalidArgument, slidesPerPage)
	}
	if customSlots := pptxExtractHandoutCustomSlots(p.HandoutMaster, order); len(customSlots) >= len(slots) {
		for i := 0; i < len(slots); i++ {
			slots[i] = customSlots[i]
		}
		if slidesPerPage == 3 && len(noteZones) > 0 {
			rectHitsAnySlot := func(cand gfxgo.Rect) bool {
				for _, sl := range slots {
					if cand.Min.X < sl.Max.X && cand.Max.X > sl.Min.X && cand.Min.Y < sl.Max.Y && cand.Max.Y > sl.Min.Y {
						return true
					}
				}
				return false
			}
			for i := 0; i < len(slots) && i < len(noteZones); i++ {
				rightX := slots[i].Max.X + pw*0.03
				rightW := pw*0.93 - rightX
				leftX := pw * 0.07
				leftW := slots[i].Min.X - pw*0.03 - leftX
				rightCand := gfxgo.RectXYWH(rightX, slots[i].Min.Y, rightW, slots[i].Height())
				leftCand := gfxgo.RectXYWH(leftX, slots[i].Min.Y, leftW, slots[i].Height())
				if rightW >= 20 && !rectHitsAnySlot(rightCand) {
					noteZones[i] = rightCand
				} else if leftW >= 20 && !rectHitsAnySlot(leftCand) {
					noteZones[i] = leftCand
				} else {
					noteZones[i] = gfxgo.Rect{}
				}
			}
		}
	}
	cfg := applyReaderOptions(opts)
	clear(cfg.password)
	cfg.password = nil
	fonts, err := p.directFontCatalog(cfg)
	if err != nil {
		return nil, err
	}
	tblStyles := pptxBuildDirectTableStyleMap(p.TableStyles)
	if handoutPageNum < 1 {
		handoutPageNum = 1
	}
	pageNumStr := strconv.Itoa(handoutPageNum)
	scene := &PageScene{
		Index:      handoutPageNum - 1,
		Width:      pw,
		Height:     ph,
		Background: gfxgo.White,
	}
	pageRect := gfxgo.RectXYWH(0, 0, pw, ph)
	firstNum := pptxEffectiveFirstSlideNum(p.FirstSlideNum, p.HasFirstSlideNum)
	now := time.Now()
	if p.HandoutMaster != nil {
		var th *themeData
		var thErr error
		if p.HandoutMaster.Theme != nil {
			th, thErr = themeDataFromPublicChecked(p.HandoutMaster.Theme)
		} else {
			th, thErr = themeDataFromPublicChecked(p.Theme)
		}
		if thErr != nil {
			return nil, thErr
		}
		clrMap := pptxCloneStringMap(pptxDefaultClrMap)
		for k, v := range p.HandoutMaster.ColorMap {
			if v != "" {
				clrMap[k] = v
			}
		}
		var hmBg *ScenePaint
		if p.HandoutMaster.Background != nil && p.HandoutMaster.Background.Kind != ScenePaintNone {
			hmBg = p.HandoutMaster.Background
		} else if p.HandoutMaster.BackgroundRef != nil {
			hmBg = pptxResolveDirectBgRef(p.HandoutMaster.BackgroundRef, pageRect, th, clrMap)
		}
		if hmBg != nil {
			if hmBg.Kind == ScenePaintSolid {
				scene.Background = hmBg.Color
			} else {
				var pb gfxgo.PathBuilder
				pb.AddRect(pageRect)
				scene.AddPath(&ScenePath{Path: pb.Build(), Fill: *hmBg, FillRule: gfxgo.FillNonZero, Matrix: gfxgo.Identity(), Opacity: 1})
			}
		}
		hfTexts := make(map[string]string, 4)
		for _, hph := range p.HandoutMaster.Placeholders {
			if hph == nil {
				continue
			}
			pt := strings.ToLower(hph.Placeholder)
			if pt == "hdr" || pt == "ftr" || pt == "dt" {
				if txt := strings.TrimSpace(pptxParagraphsPlainText(hph.Paragraphs)); txt != "" {
					hfTexts[pt] = txt
				}
			}
		}
		tSeq := 0
		for _, mel := range p.HandoutMaster.Elements {
			ev := pptxEvalDirectFieldsInElement(pptxInheritDirectElementStyle(mel, nil, nil, p.DefaultTextStyle, th, clrMap), pageNumStr, hfTexts, now)
			pptxRenderDirectElement(scene, fonts, -1, ev, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, th, clrMap, tblStyles, p.DefaultTableStyleID, nil, nil, &tSeq, 0)
		}
		hasHMHF := func(pt string) bool {
			if p.HandoutMaster.HeaderFooter == nil {
				return true
			}
			hf := p.HandoutMaster.HeaderFooter
			switch pt {
			case "hdr":
				return hf.Header == nil || *hf.Header
			case "ftr":
				return hf.Footer == nil || *hf.Footer
			case "dt":
				return hf.DateTime == nil || *hf.DateTime
			case "sldnum":
				return hf.SlideNumber == nil || *hf.SlideNumber
			}
			return false
		}
		for _, hph := range p.HandoutMaster.Placeholders {
			if hph == nil || hph.Bounds.Empty() {
				continue
			}
			pt := strings.ToLower(hph.Placeholder)
			if (pt == "hdr" || pt == "ftr" || pt == "dt" || pt == "sldnum") && hasHMHF(pt) {
				ev := pptxEvalDirectFieldsInElement(pptxInheritDirectElementStyle(*hph, nil, nil, p.DefaultTextStyle, th, clrMap), pageNumStr, hfTexts, now)
				pptxRenderDirectElement(scene, fonts, -1, ev, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, th, clrMap, tblStyles, p.DefaultTableStyleID, nil, nil, &tSeq, 0)
			}
		}
	}
	lineStroke := &SceneStroke{Paint: SolidScenePaint(rgb8Color(0xCB, 0xD5, 0xE1)), Width: 0.5}
	limit := min(len(slideIndices), len(slots))
	for i := 0; i < limit; i++ {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		sIdx := slideIndices[i]
		if sIdx < 0 || sIdx >= len(p.Slides) {
			return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, sIdx, len(p.Slides))
		}
		slScene, err := pptxRenderDirectSlide(ctx, p, sIdx, fonts, tblStyles, cfg.showComments)
		if err != nil {
			return nil, err
		}
		const labelReserve = 12.0
		embedSlot := slots[i]
		if embedSlot.Height() > labelReserve+16 {
			embedSlot.Max.Y -= labelReserve
		}
		thumbRect := pptxEmbedSlideThumbnailIntoScene(scene, slScene, embedSlot, framed)
		lbl := strconv.Itoa(firstNum + sIdx)
		st := buildSceneText(fonts, thumbRect.Min.X, thumbRect.Max.Y+3.0, 8.5, "Calibri", false, false, rgb8Color(0x64, 0x74, 0x8B), lbl)
		scene.AddText(st)
		if i < len(noteZones) && !noteZones[i].Empty() {
			nz := noteZones[i]
			const lineCount = 5
			step := nz.Height() / float64(lineCount+1)
			for ln := 1; ln <= lineCount; ln++ {
				y := nz.Min.Y + float64(ln)*step
				var lpb gfxgo.PathBuilder
				lpb.MoveTo(gfxgo.Pt(nz.Min.X, y))
				lpb.LineTo(gfxgo.Pt(nz.Max.X, y))
				scene.AddPath(&ScenePath{Path: lpb.Build(), Stroke: lineStroke, Matrix: gfxgo.Identity(), Opacity: 1})
			}
		}
	}
	pptxApplyPrintColorMode(scene, colorMode)
	return materializePageSceneOutlines(scene, false), nil
}

// ResolveShowSlideIndices 按自定义放映方案、页范围、presProps.xml放映配置与隐藏页过滤解析目标0基幻灯片索引序列
// 入参: opts 放映与打印过滤选项
// 返回: []int 解析后的有效0基幻灯片索引序列
func (p *Presentation) ResolveShowSlideIndices(opts PresentationPrintOptions) []int {
	if p == nil || len(p.Slides) == 0 {
		return nil
	}
	includeHidden := false
	if opts.IncludeHidden != nil {
		includeHidden = *opts.IncludeHidden
	} else if p.PresentationProperties != nil && p.PresentationProperties.PrintHiddenSlides != nil {
		includeHidden = *p.PresentationProperties.PrintHiddenSlides
	}
	var raw []int
	matched := false
	if opts.CustomShowName != "" {
		for _, cs := range p.CustomShows {
			if strings.EqualFold(cs.Name, opts.CustomShowName) {
				raw = append(raw, cs.SlideIndices...)
				matched = true
				break
			}
		}
	}
	if !matched && opts.CustomShowID != nil {
		for _, cs := range p.CustomShows {
			if cs.ID == *opts.CustomShowID {
				raw = append(raw, cs.SlideIndices...)
				matched = true
				break
			}
		}
	}
	if !matched && (opts.SlideRangeStart > 0 || opts.SlideRangeEnd > 0) {
		st := max(opts.SlideRangeStart, 1)
		en := opts.SlideRangeEnd
		if en <= 0 || en > len(p.Slides) {
			en = len(p.Slides)
		}
		for i := st - 1; i < en && i < len(p.Slides); i++ {
			raw = append(raw, i)
		}
		matched = true
	}
	if !matched && p.PresentationProperties != nil {
		if p.PresentationProperties.CustomShowID != nil && (p.PresentationProperties.ShowSlides == "" || p.PresentationProperties.ShowSlides == "customShow" || p.PresentationProperties.ShowSlides == "custom") {
			for _, cs := range p.CustomShows {
				if cs.ID == *p.PresentationProperties.CustomShowID {
					raw = append(raw, cs.SlideIndices...)
					matched = true
					break
				}
			}
		} else if p.PresentationProperties.ShowSlides == "range" && (p.PresentationProperties.StartSlide > 0 || p.PresentationProperties.EndSlide > 0) {
			st := max(p.PresentationProperties.StartSlide, 1)
			en := p.PresentationProperties.EndSlide
			if en <= 0 || en > len(p.Slides) {
				en = len(p.Slides)
			}
			for i := st - 1; i < en && i < len(p.Slides); i++ {
				raw = append(raw, i)
			}
			matched = true
		}
	}
	if !matched {
		raw = make([]int, len(p.Slides))
		for i := range p.Slides {
			raw[i] = i
		}
	}
	out := make([]int, 0, len(raw))
	for _, idx := range raw {
		if idx < 0 || idx >= len(p.Slides) {
			continue
		}
		if !includeHidden && p.Slides[idx] != nil && p.Slides[idx].Hidden {
			continue
		}
		out = append(out, idx)
	}
	return out
}

// HandoutPageCount 计算给定幻灯片索引序列在指定每页格数下所需的讲义总页数
// 入参: slideIndices 待排版的0基幻灯片索引列表, slidesPerPage 每页格数(<=0时读取PresentationProperties.PrintWhat或默认6)
// 返回: int 所需讲义总页数
func (p *Presentation) HandoutPageCount(slideIndices []int, slidesPerPage int) int {
	if len(slideIndices) == 0 {
		return 0
	}
	n := slidesPerPage
	if n <= 0 && p != nil && p.PresentationProperties != nil {
		n = pptxParsePrintWhatSlidesPerPage(p.PresentationProperties.PrintWhat)
	}
	if n <= 0 {
		n = 6
	}
	return (len(slideIndices) + n - 1) / n
}

// LayoutHandoutPages 按打印与放映选项自动筛选幻灯片、按每页格数多页自动分页并应用外框与灰度/黑白色彩模式排版全部讲义页
// 入参: ctx 取消上下文，nil采用Background, opts 放映筛选、讲义格数、排布顺序、外框与色彩模式选项, rOpts 可选字体与诊断配置项
// 返回: []*PageScene 分页排版完成的讲义页面场景切片, error 参数非法、取消或排版错误
func (p *Presentation) LayoutHandoutPages(ctx context.Context, opts PresentationPrintOptions, rOpts ...ReadOption) ([]*PageScene, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	slidesPerPage := opts.SlidesPerPage
	if slidesPerPage <= 0 && p.PresentationProperties != nil {
		slidesPerPage = pptxParsePrintWhatSlidesPerPage(p.PresentationProperties.PrintWhat)
	}
	if slidesPerPage <= 0 {
		slidesPerPage = 6
	}
	order := opts.HandoutOrder
	if order == "" && p.HandoutMaster != nil && p.HandoutMaster.Order != "" {
		order = p.HandoutMaster.Order
	}
	if order == "" {
		order = "horizontal"
	}
	framed := true
	if opts.FrameSlides != nil {
		framed = *opts.FrameSlides
	} else if p.PresentationProperties != nil && p.PresentationProperties.FrameSlides != nil {
		framed = *p.PresentationProperties.FrameSlides
	}
	colorMode := opts.ColorMode
	if colorMode == "" && p.PresentationProperties != nil {
		colorMode = p.PresentationProperties.PrintColorMode
	}
	indices := p.ResolveShowSlideIndices(opts)
	if len(indices) == 0 {
		return nil, nil
	}
	pageCount := (len(indices) + slidesPerPage - 1) / slidesPerPage
	pages := make([]*PageScene, 0, pageCount)
	for pi := 0; pi < pageCount; pi++ {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		start := pi * slidesPerPage
		end := min(start+slidesPerPage, len(indices))
		sc, err := p.handoutPageSceneCore(ctx, indices[start:end], slidesPerPage, order, pi+1, framed, colorMode, rOpts...)
		if err != nil {
			return nil, err
		}
		pages = append(pages, sc)
	}
	return pages, nil
}

// ApplyPrintColorMode 对已渲染的幻灯片或讲义PageScene应用PowerPoint打印色彩模式(灰度/纯黑白)
// 入参: scene 目标页面场景指针, colorMode 打印色彩模式(为空时回退使用PresentationProperties.PrintColorMode)
func (p *Presentation) ApplyPrintColorMode(scene *PageScene, colorMode string) {
	mode := colorMode
	if mode == "" && p != nil && p.PresentationProperties != nil {
		mode = p.PresentationProperties.PrintColorMode
	}
	pptxApplyPrintColorMode(scene, mode)
}

// pptxSlideNumber 计算指定0基可见幻灯片索引对应的真实幻灯片页码（跳过隐藏页时保持原始序号且区分firstSlideNum=0与未设置）
// 入参: slideIdx 0基幻灯片索引
// 返回: int 真实幻灯片页码
func (p *pptxProvider) pptxSlideNumber(slideIdx int) int {
	origIdx := slideIdx
	if slideIdx >= 0 && slideIdx < len(p.slideOrigIndices) {
		origIdx = p.slideOrigIndices[slideIdx]
	}
	return pptxEffectiveFirstSlideNum(p.firstSlideNum, p.hasFirstSlideNum) + origIdx
}

// pptxPreprocessMCE 结合当前OPC包深度限额对PPTX XML原始字节执行MCE预处理
// 入参: data 原始XML字节切片, opts 可选MCE配置项
// 返回: []byte 预处理后的XML字节切片, error MCE校验或深度超限错误
func (p *pptxProvider) pptxPreprocessMCE(data []byte, opts ...mceOption) ([]byte, error) {
	if p != nil && p.pkg != nil && p.pkg.maxDepth != 0 {
		allOpts := make([]mceOption, 0, len(opts)+1)
		allOpts = append(allOpts, mceWithMaxDepth(p.pkg.maxDepth))
		allOpts = append(allOpts, opts...)
		return preprocessMCEXML(data, allOpts...)
	}
	return preprocessMCEXML(data, opts...)
}

// pptxLimitsFor 按当前OPC包ContainerLimits构造指定部件的PPTX解析与渲染限额控制对象
// 入参: part 部件路径, fonts 可选字体目录
// 返回: *pptxParseLimits PPTX限额控制对象
func (p *pptxProvider) pptxLimitsFor(part string, fonts *fontCatalog) *pptxParseLimits {
	if p == nil {
		return resolvePPTXLimits(nil, fonts, part)
	}
	return resolvePPTXLimits(p.pkg, fonts, part)
}

// pptxTimingCloneLimits 返回当前OPC包下导出深拷贝时间轴树时应采用的最大深度与节点数上限（<=0不限）
// 返回: int 最大时间轴深度, int 最大时间轴节点数
func (p *pptxProvider) pptxTimingCloneLimits() (int, int) {
	if p == nil || p.pkg == nil {
		return pptxMaxTimingDepth, pptxMaxTimingNodes
	}
	maxD := resolveOPCDepthLimit(p.pkg, pptxMaxTimingDepth)
	maxN := pptxMaxTimingNodes
	if p.pkg.maxDepth < 0 || p.pkg.rawMaxPartBytes < 0 {
		maxN = 0
	}
	return maxD, maxN
}

// pptxLoadNotesMasterInternal 线程安全懒加载并缓存备注母版内部主题、颜色映射、notesStyle与占位符模板
// 入参: notesPath 可选备注幻灯片部件路径（在presentation未声明notesMasterId时从备注关系回查）
// 返回: *pptxNotesMaster 备注母版内部模型指针, error 读取或解析错误
func (p *pptxProvider) pptxLoadNotesMasterInternal(notesPath string) (*pptxNotesMaster, error) {
	p.mu.RLock()
	if p.closed {
		p.mu.RUnlock()
		return nil, nil
	}
	if p.notesMasterIntLoaded {
		res := p.notesMasterInt
		p.mu.RUnlock()
		return res, nil
	}
	p.mu.RUnlock()
	nmPath := p.notesMasterPath
	if nmPath == "" && notesPath != "" {
		nmPath = pptxFindRelBySuffix(p.pkg, notesPath, pptxRelTypeNotesMaster, "/notesMaster")
	}
	var parsed *pptxNotesMaster
	if nmPath != "" {
		data, err := p.pkg.readXMLPartMCE(nmPath, mceWithPreserveAC(pptxShouldPreserveAC))
		if err != nil {
			if pptxIsFatalPartErr(err, p.strict) {
				return nil, err
			}
		} else if len(data) > 0 {
			exactPath := pptxExactPartPath(p.pkg, nmPath)
			nmLim := p.pptxLimitsFor(exactPath, nil)
			clrMap := pptxCloneStringMap(pptxDefaultClrMap)
			var notesStyle pptxListStyle
			var elems []*pptxRawElement
			sc := newStrictXMLScanner(data)
			for sc.next() {
				if sc.kind != xmlStart && sc.kind != xmlSelfClose {
					continue
				}
				switch string(sc.local) {
				case "clrMap":
					clrMap = pptxScanClrMap(sc)
				case "spTree":
					if sc.kind == xmlStart {
						elems = pptxScanShapeTreeWithLimits(sc, exactPath, nmLim)
					}
				case "notesStyle":
					if sc.kind == xmlStart {
						notesStyle = pptxScanListStyle(sc)
					}
				}
			}
			if sc.strictErr != nil {
				return nil, fmt.Errorf("malformed notesMaster xml %q: %w", exactPath, sc.strictErr)
			}
			pptxTagElementsPartPath(elems, exactPath)
			var phs []*pptxRawElement
			pptxCollectPlaceholdersWithLimits(elems, &phs, nmLim)
			themePath := pptxFindRelBySuffix(p.pkg, exactPath, relTypeTheme, "/theme")
			var ts *pptxThemeStyle
			if themePath != "" {
				var terr error
				ts, terr = p.pptxLoadThemeChecked(themePath)
				if terr != nil {
					return nil, terr
				}
			}
			if ts == nil && p.defaultMaster != "" {
				if defM, merr := p.pptxLoadMaster(p.defaultMaster); merr == nil && defM != nil && defM.themePath != "" {
					ts, _ = p.pptxLoadThemeChecked(defM.themePath)
				}
			}
			parsed = &pptxNotesMaster{
				partPath:     exactPath,
				theme:        ts,
				clrMap:       clrMap,
				notesStyle:   notesStyle,
				placeholders: phs,
			}
		}
	}
	p.mu.Lock()
	if p.closed {
		p.mu.Unlock()
		return parsed, nil
	}
	if !p.notesMasterIntLoaded {
		p.notesMasterInt = parsed
		p.notesMasterIntLoaded = true
	}
	res := p.notesMasterInt
	p.mu.Unlock()
	return res, nil
}

// pptxSlideHasNotesChecked 快速探测指定0基幻灯片是否关联非空演讲者备注页并向上传播MCE预处理与读取致命错误
// 入参: slideIdx 0基幻灯片索引
// 返回: bool 该幻灯片是否需要生成演讲者备注页, error 读取、MCE预处理或良构性错误
func (p *pptxProvider) pptxSlideHasNotesChecked(slideIdx int) (bool, error) {
	if slideIdx < 0 || slideIdx >= len(p.slidePaths) || p.pkg == nil {
		return false, nil
	}
	notesPath := pptxFindRelBySuffix(p.pkg, p.slidePaths[slideIdx], relTypeNotesSlide, "/notesSlide")
	if notesPath == "" {
		return false, nil
	}
	data, err := p.pkg.readXMLPartMCE(notesPath, mceWithPreserveAC(pptxShouldPreserveAC))
	if err != nil {
		if pptxIsFatalPartErr(err, p.strict) {
			p.pkg.warn("parse", "notesSlideParseFailed", notesPath, err.Error())
			return false, err
		}
		return false, nil
	}
	if len(data) == 0 {
		return false, nil
	}
	txt, paras := pptxParseNotesContent(p.pkg, data, notesPath, p.pptxSlideNumber(slideIdx), nil, pptxDefaultClrMap)
	if strings.TrimSpace(txt) != "" || len(paras) > 0 {
		return true, nil
	}
	var hasBg bool
	var rawElems []*pptxRawElement
	notesLim := p.pptxLimitsFor(notesPath, nil)
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart {
			continue
		}
		if sc.isLocal("bg") {
			if bg := pptxScanBackground(sc, notesPath); bg.present {
				hasBg = true
			}
		} else if sc.isLocal("spTree") {
			rawElems = pptxScanShapeTreeWithLimits(sc, notesPath, notesLim)
		}
	}
	if hasBg {
		return true, nil
	}
	for _, rel := range rawElems {
		if rel == nil || rel.hidden {
			continue
		}
		if !pptxIsNotesStandardPlaceholder(rel.phType) {
			return true, nil
		}
	}
	return false, nil
}

// pptxEnsurePageMapChecked 懒构建并缓存统一分页模式下逻辑页码到幻灯片/备注页的映射表并上报备注页致命错误
// 返回: []pptxPageSlot 统一逻辑分页映射切片, error 备注页读取或MCE预处理错误
func (p *pptxProvider) pptxEnsurePageMapChecked() ([]pptxPageSlot, error) {
	p.pageMapMu.Lock()
	defer p.pageMapMu.Unlock()
	if p.pageMapReady {
		return p.pageMap, nil
	}
	slots := make([]pptxPageSlot, 0, len(p.slidePaths)*2)
	for i := range p.slidePaths {
		slots = append(slots, pptxPageSlot{slideIdx: i, isNotes: false})
		hasNotes, err := p.pptxSlideHasNotesChecked(i)
		if err != nil {
			return nil, err
		}
		if hasNotes {
			slots = append(slots, pptxPageSlot{slideIdx: i, isNotes: true})
		}
	}
	p.pageMap = slots
	p.pageMapReady = true
	return p.pageMap, nil
}

// pptxEnsurePageMap 懒构建并缓存统一分页模式下逻辑页码到幻灯片/备注页的映射表
// 返回: []pptxPageSlot 统一逻辑分页映射切片
func (p *pptxProvider) pptxEnsurePageMap() []pptxPageSlot {
	slots, err := p.pptxEnsurePageMapChecked()
	if err != nil {
		return nil
	}
	return slots
}

// pptxSlideLogicalPage 将0基幻灯片索引映射为当前分页模式下的0基逻辑页码
// 入参: slideIdx 0基幻灯片索引
// 返回: int 0基逻辑页码
func (p *pptxProvider) pptxSlideLogicalPage(slideIdx int) int {
	if !p.includeNotesPages {
		return slideIdx
	}
	for pi, slot := range p.pptxEnsurePageMap() {
		if !slot.isNotes && slot.slideIdx == slideIdx {
			return pi
		}
	}
	return slideIdx
}

// pptxResolveLinkTargetPage 解析PPTX超链接或内部跳页目标对应的0基逻辑页码（外部链接恒返回-1）
// 入参: uri 超链接或动作URI, curSlideIdx 当前0基幻灯片索引
// 返回: int 0基目标页码，外部或无效目标返回-1
func (p *pptxProvider) pptxResolveLinkTargetPage(uri string, curSlideIdx int) int {
	if uri == "" {
		return -1
	}
	if tp, ok := pptxResolveShowJumpTargetPage(uri, curSlideIdx, len(p.slidePaths)); ok {
		if tp < 0 {
			return -1
		}
		return p.pptxSlideLogicalPage(tp)
	}
	if !pptxIsInternalSlideURI(uri) {
		return -1
	}
	presDir := pptxPartDirPrefix(cleanOPCPartPath(p.presPath))
	norm := normalizeOPCPartName(pptxResolveInternalSlidePartPath(uri, presDir))
	if norm == "" {
		norm = normalizeOPCPartName(uri)
	}
	for i, sp := range p.slidePaths {
		if normalizeOPCPartName(sp) == norm {
			return p.pptxSlideLogicalPage(i)
		}
	}
	if n, ok := pptxParseSlideIndexFromURI(uri); ok && n >= 1 && n <= len(p.slidePaths) {
		return p.pptxSlideLogicalPage(n - 1)
	}
	return -1
}

// pptxLoadNotesMasterCached 线程安全懒加载并缓存备注母版导出模型供单页NotesPageScene复用
// 返回: *SlideNotesMaster 备注母版模型指针
func (p *pptxProvider) pptxLoadNotesMasterCached() *SlideNotesMaster {
	p.mu.RLock()
	if p.closed {
		p.mu.RUnlock()
		return nil
	}
	if p.notesMasterLoaded {
		nm := p.notesMasterCached
		p.mu.RUnlock()
		return nm
	}
	p.mu.RUnlock()
	nm, _ := p.pptxBuildPublicNotesMaster()
	p.mu.Lock()
	if p.closed {
		p.mu.Unlock()
		return nm
	}
	if !p.notesMasterLoaded {
		p.notesMasterCached = nm
		p.notesMasterLoaded = true
	}
	res := p.notesMasterCached
	p.mu.Unlock()
	return res
}

// pptxSlidePageScene 按0基幻灯片索引构建单张幻灯片的完整矢量与语义PageScene
// 入参: ctx 取消上下文, slideIdx 0基幻灯片索引, fonts 字体目录
// 返回: *PageScene 单张幻灯片场景对象, error 取消、越界或解析错误
func (p *pptxProvider) pptxSlidePageScene(ctx context.Context, slideIdx int, fonts *fontCatalog) (*PageScene, error) {
	return p.pptxSlidePageSceneWithZoomDepth(ctx, slideIdx, fonts, 0)
}

// pptxSlidePageSceneWithZoomDepth 带Zoom防循环深度保护按0基幻灯片索引构建单张幻灯片的PageScene
// 入参: ctx 取消上下文, slideIdx 0基幻灯片索引, fonts 字体目录, zoomDepth 当前Zoom递归深度
// 返回: *PageScene 单张幻灯片场景对象, error 取消、越界或解析错误
func (p *pptxProvider) pptxSlidePageSceneWithZoomDepth(ctx context.Context, slideIdx int, fonts *fontCatalog, zoomDepth int) (*PageScene, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if slideIdx < 0 || slideIdx >= len(p.slidePaths) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, slideIdx, len(p.slidePaths))
	}
	p.pptxEnsureEmbeddedFonts(fonts)
	parsed, err := p.pptxLoadSlide(slideIdx)
	if err != nil {
		return nil, err
	}
	scene := &PageScene{
		Index:      slideIdx,
		Width:      p.width,
		Height:     p.height,
		Background: gfxgo.White,
	}
	pageRect := gfxgo.RectXYWH(0, 0, p.width, p.height)
	if len(parsed.bgImage) > 0 && !parsed.bgImgTile && (parsed.bgPaint == nil || parsed.bgPaint.Kind != ScenePaintImage || !parsed.bgPaint.Tile) {
		var imgEff *SceneImageEffects
		if parsed.bgPaint != nil {
			imgEff = parsed.bgPaint.ImageEffects
		}
		scene.AddImage(&SceneImage{
			Data:         parsed.bgImage,
			Format:       parsed.bgImgFmt,
			Bounds:       pageRect,
			Crop:         parsed.bgImgCrop,
			Matrix:       gfxgo.Identity(),
			Opacity:      1,
			ImageEffects: imgEff,
			Effects:      parsed.bgEffects,
		})
	} else if parsed.bgPaint != nil {
		switch parsed.bgPaint.Kind {
		case ScenePaintNone:
			scene.Background = gfxgo.Transparent
		case ScenePaintSolid:
			if parsed.bgEffects != nil {
				var pb gfxgo.PathBuilder
				pb.AddRect(pageRect)
				scene.AddPath(&ScenePath{
					Path:     pb.Build(),
					Fill:     *parsed.bgPaint,
					FillRule: gfxgo.FillNonZero,
					Matrix:   gfxgo.Identity(),
					Opacity:  1,
					Effects:  parsed.bgEffects,
				})
			} else {
				scene.Background = parsed.bgPaint.Color
			}
		case ScenePaintLinear, ScenePaintRadial, ScenePaintPathGradient, ScenePaintPattern, ScenePaintImage:
			var pb gfxgo.PathBuilder
			pb.AddRect(pageRect)
			scene.AddPath(&ScenePath{
				Path:     pb.Build(),
				Fill:     *parsed.bgPaint,
				FillRule: gfxgo.FillNonZero,
				Matrix:   gfxgo.Identity(),
				Opacity:  1,
				Effects:  parsed.bgEffects,
			})
		}
	}
	tableSeq := 0
	for _, el := range parsed.decorElems {
		p.pptxRenderResolvedElement(scene, fonts, -1, el, gfxgo.Identity(), 0, false, false, pptxGroupScaleMap{}, &tableSeq)
	}
	resolvedAnchors := make(map[uint32]pptxShapeConnAnchor, len(parsed.slideElems))
	for _, el := range parsed.slideElems {
		if el == nil || el.model.Hidden || el.model.ShapeID == 0 || el.model.IsConnector {
			continue
		}
		if el.model.Kind == "group" || el.model.Kind == "table" || el.model.Kind == "chart" || el.model.Kind == "smartart" {
			continue
		}
		origXF := el.shapeProps.Transform
		expXF := origXF
		expanded := false
		if el.model.TextAutoFit == "shape" && len(el.model.Paragraphs) > 0 {
			expXF = pptxApplyShapeAutoFit(origXF, el.shapeProps, el.model, fonts)
			expanded = math.Abs(expXF.X-origXF.X) > 0.1 || math.Abs(expXF.Y-origXF.Y) > 0.1 || math.Abs(expXF.W-origXF.W) > 0.1 || math.Abs(expXF.H-origXF.H) > 0.1
		}
		resolvedAnchors[el.model.ShapeID] = pptxShapeConnAnchor{xf: expXF, sp: el.shapeProps, expanded: expanded}
	}
	zoomScale := pptxGroupScaleMap{zoomDepth: zoomDepth}
	if zoomDepth < 1 {
		zoomScale.renderZoomTarget = func(targetSlidePath string, targetSlideID int64) *PageScene {
			targetIdx := -1
			if targetSlidePath != "" {
				normT := cleanOPCPartPath(targetSlidePath)
				for si, sp := range p.slidePaths {
					if cleanOPCPartPath(sp) == normT {
						targetIdx = si
						break
					}
				}
			}
			if targetIdx < 0 && targetSlideID > 0 {
				for si, sid := range p.slideIDs {
					if sid == targetSlideID {
						targetIdx = si
						break
					}
				}
			}
			if targetIdx < 0 || targetIdx == slideIdx || targetIdx >= len(p.slidePaths) {
				return nil
			}
			sub, err := p.pptxSlidePageSceneWithZoomDepth(ctx, targetIdx, fonts, zoomDepth+1)
			if err != nil {
				return nil
			}
			return sub
		}
	}
	for _, el := range parsed.slideElems {
		effEl := el
		if effEl != nil && effEl.model.IsConnector && (effEl.model.StartConnectionID > 0 || effEl.model.EndConnectionID > 0) {
			effEl = pptxApplyResolvedConnectorRebind(effEl, resolvedAnchors)
		}
		p.pptxRenderResolvedElement(scene, fonts, slideIdx, effEl, gfxgo.Identity(), 0, false, false, zoomScale, &tableSeq)
	}
	if pptxShouldShowComments(p.showComments, p.viewProps) {
		comments, cerr := p.pptxLoadComments(parsed.slidePath)
		if cerr != nil {
			return nil, cerr
		}
		if len(comments) > 0 {
			shapeBounds := make(map[uint32]gfxgo.Rect, len(parsed.slideElems))
			pptxCollectResolvedShapeBounds(parsed.slideElems, gfxgo.Identity(), pptxGroupScaleMap{}, shapeBounds, 0)
			pptxRenderCommentsToScene(scene, fonts, comments, p.width, p.height, shapeBounds)
		}
	}
	pptxResolveSceneLinks(scene, slideIdx, func(uri string, cur int) int {
		return p.pptxResolveLinkTargetPage(uri, cur)
	})
	return scene, nil
}

// pptxNotesPageScene 直接复用已缓存pptxProvider与fonts按单页构建指定0基幻灯片的演讲者备注页PageScene
// 入参: ctx 取消上下文, slideIdx 0基幻灯片索引, fonts 复用字体目录
// 返回: *PageScene 演讲者备注页场景指针, error 取消、越界或解析错误
func (p *pptxProvider) pptxNotesPageScene(ctx context.Context, slideIdx int, fonts *fontCatalog) (*PageScene, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if slideIdx < 0 || slideIdx >= len(p.slidePaths) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, slideIdx, len(p.slidePaths))
	}
	p.pptxEnsureEmbeddedFonts(fonts)
	slideScene, err := p.pptxSlidePageScene(ctx, slideIdx, fonts)
	if err != nil {
		return nil, err
	}
	parsed, err := p.pptxLoadSlide(slideIdx)
	if err != nil {
		return nil, err
	}
	notesText, notesParas, notesElems, notesBg, notesShowMaster, notesClrOvr, _, _, _, _, nerr := p.pptxLoadNotes(slideIdx, parsed.slidePath, parsed.theme, parsed.clrMap)
	if nerr != nil {
		return nil, nerr
	}
	nm := p.pptxLoadNotesMasterCached()
	pubTheme, _ := p.pptxBuildPublicTheme()
	var defTh *themeData
	if pubTheme != nil {
		defTh = themeDataFromPublic(pubTheme)
	}
	defTxStyle := pptxListStyleToPublicWithPkg(p.defaultTxStyle, defTh, pptxDefaultClrMap, p.pkg, p.presPath)
	p.mu.RLock()
	tblStylesSnap := p.tableStyles
	p.mu.RUnlock()
	return pptxBuildNotesPageSceneCore(slideIdx, p.pptxSlideNumber(slideIdx), slideScene, p.notesWidth, p.notesHeight, nm, pubTheme, defTxStyle, tblStylesSnap, p.defaultTblStyleID, notesText, notesParas, notesElems, notesBg, notesShowMaster, notesClrOvr, fonts, func(uri string, cur int) int {
		return p.pptxResolveLinkTargetPage(uri, cur)
	}), nil
}

// pageCount 返回演示文稿总逻辑页数（开启includeNotesPages时包含有备注幻灯片的备注页）
// 入参: ctx 取消上下文, fonts 字体目录
// 返回: int 总逻辑页数, error 取消错误
func (p *pptxProvider) pageCount(ctx context.Context, fonts *fontCatalog) (int, error) {
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	if p.includeNotesPages {
		slots, err := p.pptxEnsurePageMapChecked()
		if err != nil {
			return 0, err
		}
		return len(slots), nil
	}
	return len(p.slidePaths), nil
}

// pageSize 返回指定0基逻辑页码的宽高（单位pt，开启includeNotesPages时备注页返回备注画幅尺寸）
// 入参: ctx 取消上下文, index 0基逻辑页索引, fonts 字体目录
// 返回: float64 页面宽度(pt), float64 页面高度(pt), error 取消或越界错误
func (p *pptxProvider) pageSize(ctx context.Context, index int, fonts *fontCatalog) (float64, float64, error) {
	if err := ctx.Err(); err != nil {
		return 0, 0, err
	}
	if p.includeNotesPages {
		slots, err := p.pptxEnsurePageMapChecked()
		if err != nil {
			return 0, 0, err
		}
		if index < 0 || index >= len(slots) {
			return 0, 0, fmt.Errorf("%w: page index %d out of [0,%d)", ErrOutOfRange, index, len(slots))
		}
		if slots[index].isNotes {
			nb := p.pptxNotesBounds()
			return nb.Width(), nb.Height(), nil
		}
		return p.width, p.height, nil
	}
	if index < 0 || index >= len(p.slidePaths) {
		return 0, 0, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, index, len(p.slidePaths))
	}
	return p.width, p.height, nil
}

// pagesInfo 返回演示文稿全部逻辑页的元信息切片（包含真实物理幻灯片下标、备注页标志、隐藏标志与源部件路径）
// 入参: ctx 取消上下文, fonts 字体目录
// 返回: []PageInfo 逻辑页元信息切片, error 取消或读取错误
func (p *pptxProvider) pagesInfo(ctx context.Context, fonts *fontCatalog) ([]PageInfo, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	type slideMetaSnap struct {
		ready     bool
		hidden    bool
		hasNotes  bool
		notesPath string
	}
	snaps := make([]slideMetaSnap, len(p.slidePaths))
	getMeta := func(si int) (bool, bool, string, error) {
		if si < 0 || si >= len(p.slidePaths) {
			return false, false, "", nil
		}
		if snaps[si].ready {
			return snaps[si].hidden, snaps[si].hasNotes, snaps[si].notesPath, nil
		}
		sp := p.slidePaths[si]
		hidden := false
		if !p.skipHiddenSlides {
			p.mu.RLock()
			var cached *pptxParsedSlide
			if si < len(p.slides) {
				cached = p.slides[si]
			}
			p.mu.RUnlock()
			if cached != nil {
				hidden = cached.slideHidden
			} else if p.pkg != nil && sp != "" {
				rawSlide, rerr := p.pkg.readXMLPartMCE(sp, mceWithPreserveAC(pptxShouldPreserveAC))
				if pptxIsFatalPartErr(rerr, p.strict) {
					return false, false, "", rerr
				}
				if rerr == nil {
					hidden = pptxIsSlideXMLHidden(rawSlide)
				}
			}
		}
		notesPath := ""
		if p.pkg != nil && sp != "" {
			notesPath = pptxFindRelBySuffix(p.pkg, sp, relTypeNotesSlide, "/notesSlide")
		}
		hasNotes, nerr := p.pptxSlideHasNotesChecked(si)
		if nerr != nil {
			return false, false, "", nerr
		}
		snaps[si] = slideMetaSnap{
			ready:     true,
			hidden:    hidden,
			hasNotes:  hasNotes,
			notesPath: notesPath,
		}
		return hidden, hasNotes, notesPath, nil
	}
	physSlideIndex := func(si int) int {
		if si >= 0 && si < len(p.slideOrigIndices) {
			return p.slideOrigIndices[si]
		}
		return si
	}
	if p.includeNotesPages {
		slots, err := p.pptxEnsurePageMapChecked()
		if err != nil {
			return nil, err
		}
		nb := p.pptxNotesBounds()
		notesW, notesH := nb.Width(), nb.Height()
		out := make([]PageInfo, len(slots))
		for i, slot := range slots {
			if ctx != nil {
				if err := ctx.Err(); err != nil {
					return nil, err
				}
			}
			hidden, hasNotes, notesPath, err := getMeta(slot.slideIdx)
			if err != nil {
				return nil, err
			}
			w, h := p.width, p.height
			if slot.isNotes {
				w, h = notesW, notesH
			}
			partPath := ""
			if slot.slideIdx >= 0 && slot.slideIdx < len(p.slidePaths) {
				partPath = p.slidePaths[slot.slideIdx]
			}
			out[i] = PageInfo{
				PageIndex:      i,
				Width:          w,
				Height:         h,
				SlideIndex:     physSlideIndex(slot.slideIdx),
				IsNotes:        slot.isNotes,
				Hidden:         hidden,
				HasNotes:       hasNotes,
				PartPath:       partPath,
				NotesPartPath:  notesPath,
				SheetIndex:     -1,
				SheetPageIndex: -1,
				SectionIndex:   -1,
			}
		}
		return out, nil
	}
	out := make([]PageInfo, len(p.slidePaths))
	for i, sp := range p.slidePaths {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		hidden, hasNotes, notesPath, err := getMeta(i)
		if err != nil {
			return nil, err
		}
		out[i] = PageInfo{
			PageIndex:      i,
			Width:          p.width,
			Height:         p.height,
			SlideIndex:     physSlideIndex(i),
			IsNotes:        false,
			Hidden:         hidden,
			HasNotes:       hasNotes,
			PartPath:       sp,
			NotesPartPath:  notesPath,
			SheetIndex:     -1,
			SheetPageIndex: -1,
			SectionIndex:   -1,
		}
	}
	return out, nil
}

// pageScene 构建并返回指定0基逻辑页码的完整矢量与语义PageScene（开启includeNotesPages时自动路由幻灯片页与备注页）
// 入参: ctx 取消上下文, index 0基逻辑页索引, fonts 字体目录
// 返回: *PageScene 页面场景对象, error 取消、越界或解析错误
func (p *pptxProvider) pageScene(ctx context.Context, index int, fonts *fontCatalog) (*PageScene, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if p.includeNotesPages {
		slots, err := p.pptxEnsurePageMapChecked()
		if err != nil {
			return nil, err
		}
		if index < 0 || index >= len(slots) {
			return nil, fmt.Errorf("%w: page index %d out of [0,%d)", ErrOutOfRange, index, len(slots))
		}
		slot := slots[index]
		if slot.isNotes {
			sc, err := p.pptxNotesPageScene(ctx, slot.slideIdx, fonts)
			if err != nil {
				return nil, err
			}
			sc.Index = index
			return sc, nil
		}
		sc, err := p.pptxSlidePageScene(ctx, slot.slideIdx, fonts)
		if err != nil {
			return nil, err
		}
		sc.Index = index
		return sc, nil
	}
	return p.pptxSlidePageScene(ctx, index, fonts)
}

// extractText 提取演示文稿全部可见幻灯片内容、SmartArt、图表、演讲者备注与批注纯文本（与extractTables一致过滤隐藏元素）
// 入参: ctx 取消上下文
// 返回: string 全部幻灯片拼接后的纯文本, error 取消或解析错误
func (p *pptxProvider) extractText(ctx context.Context) (string, error) {
	var collectCommentText func(cm SlideComment, dst *[]string)
	collectCommentText = func(cm SlideComment, dst *[]string) {
		if t := strings.TrimSpace(cm.Text); t != "" {
			*dst = append(*dst, t)
		}
		for _, rep := range cm.Replies {
			collectCommentText(rep, dst)
		}
	}
	var all []string
	for i := range p.slidePaths {
		if err := ctx.Err(); err != nil {
			return "", err
		}
		parsed, err := p.pptxLoadSlide(i)
		if err != nil {
			return "", err
		}
		var pageParts []string
		txtLim := p.pptxLimitsFor(parsed.slidePath, nil)
		for _, el := range parsed.slideElems {
			if el == nil || el.model.Hidden {
				continue
			}
			if el.model.Kind == "smartart" {
				if txt := pptxExtractSmartArtPlainText(p.pkg, el.partPath, el.diagramRelIDs); txt != "" {
					pageParts = append(pageParts, txt)
				}
				continue
			}
			pptxCollectElementTextDepthWithLimits(el.model, &pageParts, 0, txtLim)
		}
		notesTxt, _, _, _, _, _, _, _, _, _, nerr := p.pptxLoadNotes(i, parsed.slidePath, parsed.theme, parsed.clrMap)
		if nerr != nil {
			return "", nerr
		}
		if nt := strings.TrimSpace(notesTxt); nt != "" {
			pageParts = append(pageParts, nt)
		}
		comments, cerr := p.pptxLoadComments(parsed.slidePath)
		if cerr != nil {
			return "", cerr
		}
		for _, cm := range comments {
			collectCommentText(cm, &pageParts)
		}
		if len(pageParts) > 0 {
			all = append(all, strings.Join(pageParts, "\n"))
		}
	}
	return strings.Join(all, "\n"), nil
}

// extractTables 实现tableExtractor内部接口并提取演示文稿各幻灯片中的全部结构化表格（保留统一列槽位对齐不产出锯齿行）
// 入参: ctx 取消上下文
// 返回: []ExtractedTable 提取到的结构化表格列表, error 取消或解析错误
func (p *pptxProvider) extractTables(ctx context.Context) ([]ExtractedTable, error) {
	var out []ExtractedTable
	tblLim := p.pptxLimitsFor(p.presPath, nil)
	var walk func(slideIdx int, pageLabel string, elems []*pptxResolvedElement, seq *int, depth int) error
	walk = func(slideIdx int, pageLabel string, elems []*pptxResolvedElement, seq *int, depth int) error {
		if pptxLimitsGroupDepthExceeded(tblLim, depth, "extract") {
			return nil
		}
		for _, el := range elems {
			if err := ctx.Err(); err != nil {
				return err
			}
			if el == nil || el.model.Hidden {
				continue
			}
			if el.model.Kind == "group" {
				if err := walk(slideIdx, pageLabel, el.children, seq, depth+1); err != nil {
					return err
				}
				continue
			}
			if el.model.Kind == "table" && el.model.Table != nil && len(el.model.Table.Rows) > 0 {
				*seq++
				tbl := el.model.Table
				nCols := len(tbl.ColWidths)
				for _, row := range tbl.Rows {
					if len(row) > nCols {
						nCols = len(row)
					}
				}
				et := ExtractedTable{
					Location:    fmt.Sprintf("Slide %d Table %d", slideIdx+1, *seq),
					SheetOrPage: pageLabel,
				}
				extractRow := func(cells []SlideTableCell) []string {
					aligned := make([]string, nCols)
					for ci := 0; ci < len(cells) && ci < nCols; ci++ {
						if !cells[ci].Merged {
							aligned[ci] = strings.TrimSpace(cells[ci].Text)
						}
					}
					return aligned
				}
				startRow := 0
				if tbl.FirstRow && len(tbl.Rows) > 0 {
					et.Headers = extractRow(tbl.Rows[0])
					startRow = 1
				}
				for r := startRow; r < len(tbl.Rows); r++ {
					et.Rows = append(et.Rows, extractRow(tbl.Rows[r]))
				}
				out = append(out, et)
			}
		}
		return nil
	}
	for i := range p.slidePaths {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		parsed, err := p.pptxLoadSlide(i)
		if err != nil {
			return nil, err
		}
		label := parsed.slideName
		if label == "" {
			label = fmt.Sprintf("Slide %d", i+1)
		}
		seq := 0
		if err := walk(i, label, parsed.slideElems, &seq, 0); err != nil {
			return nil, err
		}
	}
	return out, nil
}

// outlines 提取演示文稿大纲目录树（存在分节时以0级分节嵌套1级幻灯片呈现，否则返回0级幻灯片列表）
// 入参: ctx 取消上下文
// 返回: []OutlineItem 演示文稿大纲条目列表, error 取消或解析错误
func (p *pptxProvider) outlines(ctx context.Context) ([]OutlineItem, error) {
	slideItems := make([]OutlineItem, len(p.slidePaths))
	for i := range p.slidePaths {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		parsed, err := p.pptxLoadSlide(i)
		if err != nil {
			return nil, err
		}
		title, top := pptxExtractSlideTitleFromElems(parsed.slideElems, i)
		slideItems[i] = OutlineItem{
			Title: title,
			Level: 0,
			Page:  p.pptxSlideLogicalPage(i),
			Top:   top,
		}
	}
	if len(p.sections) == 0 {
		return slideItems, nil
	}
	assigned := make([]bool, len(p.slidePaths))
	items := make([]OutlineItem, 0, len(p.sections))
	for si, sec := range p.sections {
		secTitle := strings.TrimSpace(sec.Name)
		if secTitle == "" {
			secTitle = fmt.Sprintf("Section %d", si+1)
		}
		secItem := OutlineItem{
			Title: secTitle,
			Level: 0,
			Page:  0,
		}
		firstSet := false
		for _, idx := range sec.SlideIndices {
			if idx < 0 || idx >= len(slideItems) || assigned[idx] {
				continue
			}
			assigned[idx] = true
			ch := slideItems[idx]
			ch.Level = 1
			if !firstSet {
				secItem.Page = ch.Page
				firstSet = true
			}
			secItem.Children = append(secItem.Children, ch)
		}
		items = append(items, secItem)
	}
	for i, used := range assigned {
		if !used {
			items = append(items, slideItems[i])
		}
	}
	return items, nil
}

// close 释放演示文稿提供者内部缓存资源
// 返回: error 释放错误，恒为nil
func (p *pptxProvider) close() error {
	p.mu.Lock()
	p.closed = true
	p.themes = nil
	p.themeOverrides = nil
	p.masters = nil
	p.layouts = nil
	p.slides = nil
	p.notesMasterCached = nil
	p.notesMasterLoaded = false
	p.notesMasterInt = nil
	p.notesMasterIntLoaded = false
	p.tableStyles = nil
	p.legacyAuthors = nil
	p.modernAuthors = nil
	p.mu.Unlock()
	p.pageMapMu.Lock()
	p.pageMap = nil
	p.pageMapReady = false
	p.pageMapMu.Unlock()
	return nil
}

// pptxParsePresentationXML 解析presentation.xml中的页面尺寸、notesSz、firstSlideNum、页序、分节、自定义放映、备注/讲义母版、默认文本样式与内嵌字体
// 返回: error 读取或严格模式下的关系缺失错误
func (p *pptxProvider) pptxParsePresentationXML() error {
	if p.presPath == "" {
		return nil
	}
	if _, rerr := p.pkg.partRelsList(p.presPath); rerr != nil {
		return rerr
	}
	data, err := p.pkg.readXMLPartMCE(p.presPath)
	if err != nil {
		return err
	}
	type rawSection struct {
		id  string
		nm  string
		ids []int64
	}
	type rawCustShow struct {
		id   uint32
		nm   string
		rids []string
	}
	var rawSecs []rawSection
	var rawShows []rawCustShow
	inSldIdLst := false
	inSectionLst := false
	curSecIdx := -1
	inCustShow := false
	curShowIdx := -1
	sc := newStrictXMLScanner(data)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "presentation":
				if fsn, ok := parseIntBytes(attrOrEmpty(sc, "firstSlideNum")); ok && fsn >= 0 {
					p.firstSlideNum = int(fsn)
					p.hasFirstSlideNum = true
				}
				if v, ok := sc.attrString("showSpecialPlsOnTitleSld"); ok {
					b := parseXMLBoolAttr(v)
					p.showSpecialPlsOnTitleSld = &b
				}
				if v, ok := sc.attrString("rtl"); ok {
					p.presRTL = parseXMLBoolAttr(v)
				}
				if v, ok := sc.attrString("strictFirstAndLastChars"); ok {
					b := parseXMLBoolAttr(v)
					p.strictFirstAndLastChars = &b
				}
			case "sldSz":
				if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok && cx > 0 {
					p.width = emuToPt(cx)
				}
				if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok && cy > 0 {
					p.height = emuToPt(cy)
				}
				if st := sc.attrValue("type"); st != "" {
					p.slideSizeType = st
				}
			case "notesSz":
				if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok && cx > 0 {
					p.notesWidth = emuToPt(cx)
				}
				if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok && cy > 0 {
					p.notesHeight = emuToPt(cy)
				}
			case "sldIdLst":
				if sc.kind == xmlStart && !inSectionLst {
					inSldIdLst = true
				}
			case "sldId":
				if inSectionLst && curSecIdx >= 0 {
					if sid, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && sid > 0 {
						rawSecs[curSecIdx].ids = append(rawSecs[curSecIdx].ids, sid)
					}
				} else if inSldIdLst || !inSectionLst {
					if rid := pptxAttrRID(sc); rid != "" {
						target, ok := p.pkg.resolveRel(p.presPath, rid)
						if !ok || target == "" {
							if p.strict {
								return fmt.Errorf("missing slide relationship %q", rid)
							}
							continue
						}
						if p.strict && !p.pkg.hasPart(target) {
							return fmt.Errorf("missing slide part %q", target)
						}
						sid, _ := parseIntBytes(attrOrEmpty(sc, "id"))
						p.slidePaths = append(p.slidePaths, target)
						p.slideIDs = append(p.slideIDs, sid)
						p.slideRIDs = append(p.slideRIDs, rid)
					}
				}
			case "sldMasterId":
				if rid := pptxAttrRID(sc); rid != "" {
					target, ok := p.pkg.resolveRel(p.presPath, rid)
					if !ok || target == "" {
						if p.strict {
							return fmt.Errorf("missing slide master relationship %q", rid)
						}
						continue
					}
					if p.strict && !p.pkg.hasPart(target) {
						return fmt.Errorf("missing slide master part %q", target)
					}
					if p.defaultMaster == "" {
						p.defaultMaster = target
					}
					p.masterPaths = append(p.masterPaths, target)
				}
			case "notesMasterId":
				if rid := pptxAttrRID(sc); rid != "" && p.notesMasterPath == "" {
					target, ok := p.pkg.resolveRel(p.presPath, rid)
					if !ok || target == "" {
						if p.strict {
							return fmt.Errorf("missing notes master relationship %q", rid)
						}
						continue
					}
					if p.strict && !p.pkg.hasPart(target) {
						return fmt.Errorf("missing notes master part %q", target)
					}
					p.notesMasterPath = target
				}
			case "handoutMasterId":
				if rid := pptxAttrRID(sc); rid != "" && p.handoutMasterPath == "" {
					target, ok := p.pkg.resolveRel(p.presPath, rid)
					if !ok || target == "" {
						if p.strict {
							return fmt.Errorf("missing handout master relationship %q", rid)
						}
						continue
					}
					if p.strict && !p.pkg.hasPart(target) {
						return fmt.Errorf("missing handout master part %q", target)
					}
					p.handoutMasterPath = target
				}
			case "extLst":
				if sc.kind == xmlStart {
					rawExtLst := bytes.Clone(sc.captureElementXML())
					eSc := newXMLScanner(rawExtLst)
					if eSc.next() && eSc.kind == xmlStart {
						extRaw, _ := pptxScanExtLstPreserving(eSc, map[string]bool{"{521415D9-36F7-43E2-AB2F-B90AF26B5E84}": true})
						if len(extRaw) > 0 {
							p.presExtLstXML = append(p.presExtLstXML, extRaw...)
						}
					}
					sSc := newXMLScanner(rawExtLst)
					sInSec := false
					sCur := -1
					for sSc.next() {
						switch sSc.kind {
						case xmlStart, xmlSelfClose:
							switch string(sSc.local) {
							case "sectionLst":
								if sSc.kind == xmlStart {
									sInSec = true
								}
							case "section":
								if sInSec {
									rawSecs = append(rawSecs, rawSection{
										id: sSc.attrValue("id"),
										nm: sSc.attrValue("name"),
									})
									sCur = len(rawSecs) - 1
								}
							case "sldId":
								if sInSec && sCur >= 0 {
									if sid, ok := parseIntBytes(attrOrEmpty(sSc, "id")); ok && sid > 0 {
										rawSecs[sCur].ids = append(rawSecs[sCur].ids, sid)
									}
								}
							}
						case xmlEnd:
							switch string(sSc.local) {
							case "section":
								sCur = -1
							case "sectionLst":
								sInSec = false
								sCur = -1
							}
						}
					}
					continue
				}
			case "sectionLst":
				if sc.kind == xmlStart {
					inSectionLst = true
				}
			case "section":
				if inSectionLst {
					rawSecs = append(rawSecs, rawSection{
						id: sc.attrValue("id"),
						nm: sc.attrValue("name"),
					})
					curSecIdx = len(rawSecs) - 1
				}
			case "custShow":
				idVal, _ := parseIntBytes(attrOrEmpty(sc, "id"))
				rawShows = append(rawShows, rawCustShow{
					id: uint32(max(idVal, 0)),
					nm: sc.attrValue("name"),
				})
				if sc.kind == xmlStart {
					inCustShow = true
					curShowIdx = len(rawShows) - 1
				}
			case "sld":
				if inCustShow && curShowIdx >= 0 {
					if rid := pptxAttrRID(sc); rid != "" {
						rawShows[curShowIdx].rids = append(rawShows[curShowIdx].rids, rid)
					}
				}
			case "defaultTextStyle":
				if sc.kind == xmlStart {
					p.defaultTxStyle = pptxScanListStyle(sc)
					pptxTagListStylePartPath(&p.defaultTxStyle, p.presPath)
				}
			case "embeddedFont":
				if sc.kind == xmlStart {
					p.pptxScanEmbeddedFont(sc)
				}
			case "modifyVerifier":
				p.protection = pptxParseModifyVerifier(sc)
			}
		case xmlEnd:
			switch string(sc.local) {
			case "sldIdLst":
				if !inSectionLst {
					inSldIdLst = false
				}
			case "section":
				curSecIdx = -1
			case "extLst":
				if sc.kind == xmlStart {
					rawExtLst := bytes.Clone(sc.captureElementXML())
					eSc := newXMLScanner(rawExtLst)
					if eSc.next() && eSc.kind == xmlStart {
						extRaw, _ := pptxScanExtLstPreserving(eSc, map[string]bool{"{521415D9-36F7-43E2-AB2F-B90AF26B5E84}": true})
						if len(extRaw) > 0 {
							p.presExtLstXML = append(p.presExtLstXML, extRaw...)
						}
					}
					sSc := newXMLScanner(rawExtLst)
					sInSec := false
					sCur := -1
					for sSc.next() {
						switch sSc.kind {
						case xmlStart, xmlSelfClose:
							switch string(sSc.local) {
							case "sectionLst":
								if sSc.kind == xmlStart {
									sInSec = true
								}
							case "section":
								if sInSec {
									rawSecs = append(rawSecs, rawSection{
										id: sSc.attrValue("id"),
										nm: sSc.attrValue("name"),
									})
									sCur = len(rawSecs) - 1
								}
							case "sldId":
								if sInSec && sCur >= 0 {
									if sid, ok := parseIntBytes(attrOrEmpty(sSc, "id")); ok && sid > 0 {
										rawSecs[sCur].ids = append(rawSecs[sCur].ids, sid)
									}
								}
							}
						case xmlEnd:
							switch string(sSc.local) {
							case "section":
								sCur = -1
							case "sectionLst":
								sInSec = false
								sCur = -1
							}
						}
					}
					continue
				}
			case "sectionLst":
				inSectionLst = false
				curSecIdx = -1
			case "custShow":
				inCustShow = false
				curShowIdx = -1
			}
		}
	}
	if sc.strictErr != nil {
		return fmt.Errorf("malformed presentation xml %q: %w", p.presPath, sc.strictErr)
	}
	if p.presRTL && (p.defaultTxStyle.def == nil || !p.defaultTxStyle.def.hasRTL) {
		if p.defaultTxStyle.def == nil {
			p.defaultTxStyle.def = &pptxLevelStyle{}
		}
		p.defaultTxStyle.def.hasRTL = true
		p.defaultTxStyle.def.rtl = true
	}
	p.slideOrigIndices = make([]int, len(p.slidePaths))
	for i := range p.slidePaths {
		p.slideOrigIndices[i] = i
	}
	if p.skipHiddenSlides && len(p.slidePaths) > 0 {
		fPaths := make([]string, 0, len(p.slidePaths))
		fOrig := make([]int, 0, len(p.slidePaths))
		fIDs := make([]int64, 0, len(p.slideIDs))
		fRIDs := make([]string, 0, len(p.slideRIDs))
		for i, sp := range p.slidePaths {
			rawSlide, rerr := p.pkg.readXMLPartMCE(sp, mceWithPreserveAC(pptxShouldPreserveAC))
			if pptxIsFatalPartErr(rerr, p.strict) {
				return rerr
			}
			if rerr == nil && pptxIsSlideXMLHidden(rawSlide) {
				continue
			}
			fPaths = append(fPaths, sp)
			fOrig = append(fOrig, i)
			if i < len(p.slideIDs) {
				fIDs = append(fIDs, p.slideIDs[i])
			}
			if i < len(p.slideRIDs) {
				fRIDs = append(fRIDs, p.slideRIDs[i])
			}
		}
		p.slidePaths = fPaths
		p.slideOrigIndices = fOrig
		p.slideIDs = fIDs
		p.slideRIDs = fRIDs
	}
	idToIdx := make(map[int64]int, len(p.slideIDs))
	for i, sid := range p.slideIDs {
		if sid > 0 {
			idToIdx[sid] = i
		}
	}
	ridToIdx := make(map[string]int, len(p.slideRIDs))
	for i, rid := range p.slideRIDs {
		if rid != "" {
			ridToIdx[rid] = i
		}
	}
	for _, rs := range rawSecs {
		sec := SlideSection{ID: rs.id, Name: rs.nm}
		for _, sid := range rs.ids {
			if idx, ok := idToIdx[sid]; ok {
				sec.SlideIndices = append(sec.SlideIndices, idx)
			}
		}
		p.sections = append(p.sections, sec)
	}
	for _, rc := range rawShows {
		cs := PresentationCustomShow{ID: rc.id, Name: rc.nm}
		for _, rid := range rc.rids {
			if idx, ok := ridToIdx[rid]; ok {
				cs.SlideIndices = append(cs.SlideIndices, idx)
			}
		}
		p.customShows = append(p.customShows, cs)
	}
	if len(p.presExtLstXML) > 0 {
		p.presExtRels = p.pptxCollectRawRels(p.presPath, p.presExtLstXML)
		extParts, epErr := p.pptxCollectRawParts(p.presPath, p.presExtRels)
		if epErr != nil {
			return epErr
		}
		p.presExtParts = extParts
	}
	return nil
}

// pptxLoadTableStyles 读取并解析包内ppt/tableStyles.xml自定义表格样式表与默认样式GUID
// 返回: error 读取或XML良构性错误
func (p *pptxProvider) pptxLoadTableStyles() error {
	tsPath := ""
	if p.presPath != "" {
		tsPath = pptxFindRelBySuffix(p.pkg, p.presPath, relTypeTableStyles, "/tableStyles")
	}
	if tsPath == "" && p.pkg.hasPart("ppt/tableStyles.xml") {
		tsPath = "ppt/tableStyles.xml"
	}
	if tsPath == "" {
		return nil
	}
	p.tableStylesPath = tsPath
	data, err := p.pkg.readXMLPartMCE(tsPath)
	if err != nil {
		if pptxIsFatalPartErr(err, p.strict) {
			return err
		}
		return nil
	}
	if len(data) == 0 {
		return nil
	}
	if err := pptxValidateXMLWellFormed(data, tsPath); err != nil {
		return err
	}
	var mceOpts []mceOption
	if p.pkg != nil && p.pkg.maxDepth != 0 {
		mceOpts = append(mceOpts, mceWithMaxDepth(p.pkg.maxDepth))
	}
	tsMap, tsErr := parsePPTTableStylesChecked(data, mceOpts...)
	if tsErr != nil {
		return tsErr
	}
	p.tableStyles = tsMap
	var th *themeData
	if p.defaultMaster != "" {
		m, merr := p.pptxLoadMaster(p.defaultMaster)
		if merr != nil {
			return merr
		}
		if m != nil && m.themePath != "" {
			ts, terr := p.pptxLoadThemeChecked(m.themePath)
			if terr != nil {
				return terr
			}
			if ts != nil {
				th = ts.theme
			}
		}
	}
	defs, perr := parseTableStylesDefWithThemeOpts(data, th, mceOpts...)
	if perr != nil && (errors.Is(perr, ErrUnsupportedFormat) || errors.Is(perr, ErrLimitExceeded)) {
		if p.strict {
			return perr
		}
	} else if perr == nil && len(defs) > 0 {
		p.publicTableStyles = defs
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("tblStyleLst") {
			p.defaultTblStyleID = strings.TrimSpace(sc.attrValue("def"))
			break
		}
	}
	return nil
}

// pptxLoadPresAndViewProps 读取并解析包内ppt/presProps.xml与ppt/viewProps.xml属性配置
// 返回: error 读取或XML良构性错误
func (p *pptxProvider) pptxLoadPresAndViewProps() error {
	ppPath := ""
	if p.presPath != "" {
		ppPath = pptxFindRelBySuffix(p.pkg, p.presPath, pptxRelTypePresProps, "/presProps")
	}
	if ppPath == "" && p.pkg.hasPart("ppt/presProps.xml") {
		ppPath = "ppt/presProps.xml"
	}
	if ppPath != "" {
		p.presPropsPath = ppPath
		data, err := p.pkg.readXMLPartMCE(ppPath)
		if err != nil {
			if pptxIsFatalPartErr(err, p.strict) {
				return err
			}
		} else if len(data) > 0 {
			if verr := pptxValidateXMLWellFormed(data, ppPath); verr != nil {
				return verr
			}
			p.presProps = pptxParsePresPropsXML(data)
		}
	}
	vpPath := ""
	if p.presPath != "" {
		vpPath = pptxFindRelBySuffix(p.pkg, p.presPath, pptxRelTypeViewProps, "/viewProps")
	}
	if vpPath == "" && p.pkg.hasPart("ppt/viewProps.xml") {
		vpPath = "ppt/viewProps.xml"
	}
	if vpPath != "" {
		p.viewPropsPath = vpPath
		data, err := p.pkg.readXMLPartMCE(vpPath)
		if err != nil {
			if pptxIsFatalPartErr(err, p.strict) {
				return err
			}
		} else if len(data) > 0 {
			if verr := pptxValidateXMLWellFormed(data, vpPath); verr != nil {
				return verr
			}
			p.viewProps = pptxParseViewPropsXML(data)
		}
	}
	return nil
}

// pptxScanEmbeddedFont 解析单个<p:embeddedFont>条目并仅记录内嵌字体部件路径（延迟至首次布局或模型提取时按需解压字节）
// 入参: sc 指向embeddedFont起始标签的XML扫描器
func (p *pptxProvider) pptxScanEmbeddedFont(sc *xmlScanner) {
	family := ""
	type styleRef struct {
		style string
		rid   string
	}
	var refs []styleRef
	depth := 1
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 {
				switch string(sc.local) {
				case "font":
					family = sc.attrValue("typeface")
				case "regular", "bold", "italic", "boldItalic":
					if rid := pptxAttrRID(sc); rid != "" {
						refs = append(refs, styleRef{style: string(sc.local), rid: rid})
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
	for _, ref := range refs {
		target, ok := p.pkg.resolveRel(p.presPath, ref.rid)
		if !ok || target == "" {
			continue
		}
		guid := ""
		lowTarget := strings.ToLower(target)
		if !strings.HasSuffix(lowTarget, ".fntdata") && (strings.HasSuffix(lowTarget, ".odttf") || strings.Contains(strings.ToLower(p.pkg.contentType(target)), "obfuscatedfont")) {
			base := path.Base(target)
			guid = strings.TrimSuffix(base, path.Ext(base))
		}
		p.embeddedFonts = append(p.embeddedFonts, pptxEmbeddedFont{
			family:    family,
			style:     ref.style,
			partPath:  target,
			odttfGUID: guid,
		})
	}
}

// pptxLoadEmbeddedFontBytes 幂等惰性解压全部声明的PPTX内嵌字体字节（避免Open阶段立即解压大体积字体部件）
func (p *pptxProvider) pptxLoadEmbeddedFontBytes() {
	if p == nil || p.pkg == nil || len(p.embeddedFonts) == 0 {
		return
	}
	p.embFontLoadOnce.Do(func() {
		for i := range p.embeddedFonts {
			if len(p.embeddedFonts[i].data) > 0 || p.embeddedFonts[i].partPath == "" {
				continue
			}
			if fontBytes, err := p.pkg.readPart(p.embeddedFonts[i].partPath); err == nil && len(fontBytes) > 0 {
				p.embeddedFonts[i].data = fontBytes
			}
		}
	})
}

// pptxEnsureEmbeddedFonts 将演示文稿内嵌字体（含EOT .fntdata自动解包）按需加载并并发安全地幂等注册至目标fontCatalog
// 入参: fonts 目标字体目录
func (p *pptxProvider) pptxEnsureEmbeddedFonts(fonts *fontCatalog) {
	if fonts == nil || len(p.embeddedFonts) == 0 {
		return
	}
	wp := weak.Make(fonts)
	for {
		p.fontInitMu.Lock()
		if st, ok := p.fontInitCatalog[wp]; ok {
			if st.ready {
				p.fontInitMu.Unlock()
				return
			}
			p.fontInitMu.Unlock()
			<-st.done
			continue
		}
		for k, prev := range p.fontInitCatalog {
			if prev.ready && k.Value() == nil {
				delete(p.fontInitCatalog, k)
			}
		}
		st := &pptxFontInitState{done: make(chan struct{})}
		p.fontInitCatalog[wp] = st
		p.fontInitMu.Unlock()
		completed := false
		func() {
			defer func() {
				p.fontInitMu.Lock()
				if completed {
					st.ready = true
				} else if p.fontInitCatalog[wp] == st {
					delete(p.fontInitCatalog, wp)
				}
				p.fontInitMu.Unlock()
				close(st.done)
			}()
			p.pptxLoadEmbeddedFontBytes()
			for _, ef := range p.embeddedFonts {
				if len(ef.data) > 0 {
					_ = fonts.registerEmbedded(ef.family, ef.style, ef.data, ef.odttfGUID)
				}
			}
			completed = true
		}()
		return
	}
}

// pptxLoadThemeChecked 按路径懒加载并缓存主题样式方案并上报读取与XML良构性错误
// 入参: themePath 主题部件路径
// 返回: *pptxThemeStyle 主题样式集合指针, error 读取或XML良构性错误
func (p *pptxProvider) pptxLoadThemeChecked(themePath string) (*pptxThemeStyle, error) {
	key := normalizeOPCPartName(themePath)
	p.mu.RLock()
	if p.closed {
		p.mu.RUnlock()
		return pptxParseThemeStyle(nil, ""), nil
	}
	if ts, ok := p.themes[key]; ok {
		p.mu.RUnlock()
		return ts, nil
	}
	p.mu.RUnlock()
	var rawData []byte
	var data []byte
	if key != "" {
		var rerr error
		rawData, rerr = p.pkg.readPart(key)
		if rerr != nil {
			if pptxIsFatalPartErr(rerr, p.strict) {
				return nil, rerr
			}
		} else if len(rawData) > 0 {
			processed, merr := p.pptxPreprocessMCE(rawData)
			if merr != nil {
				return nil, merr
			}
			if verr := pptxValidateXMLWellFormed(processed, key); verr != nil {
				return nil, verr
			}
			data = processed
		}
	}
	ts := pptxParseThemeStyle(data, key)
	if len(rawData) > 0 && ts != nil && ts.theme != nil {
		ts.theme.RawXML = bytes.Clone(rawData)
	}
	p.mu.Lock()
	if p.closed || p.themes == nil {
		p.mu.Unlock()
		return ts, nil
	}
	if existing, ok := p.themes[key]; ok {
		p.mu.Unlock()
		return existing, nil
	}
	p.themes[key] = ts
	p.mu.Unlock()
	return ts, nil
}

// pptxApplyThemeOverrideChecked 按基础主题与覆盖主题路径懒加载并缓存叠加后的themeOverride主题并上报错误
// 入参: base 基础主题样式集合指针, ovrPath 覆盖主题部件路径
// 返回: *pptxThemeStyle 应用覆盖后的主题样式集合指针, error 读取或XML良构性错误
func (p *pptxProvider) pptxApplyThemeOverrideChecked(base *pptxThemeStyle, ovrPath string) (*pptxThemeStyle, error) {
	ovrKey := normalizeOPCPartName(ovrPath)
	if ovrKey == "" {
		return base, nil
	}
	baseKey := ""
	if base != nil {
		baseKey = base.cacheKey
		if baseKey == "" {
			baseKey = normalizeOPCPartName(base.partPath)
		}
	}
	cacheKey := baseKey + "\x00" + ovrKey
	p.mu.RLock()
	if p.closed {
		p.mu.RUnlock()
		return base, nil
	}
	if cached, ok := p.themeOverrides[cacheKey]; ok {
		p.mu.RUnlock()
		return cached, nil
	}
	p.mu.RUnlock()
	data, err := p.pkg.readXMLPartMCE(ovrPath)
	if err != nil {
		if pptxIsFatalPartErr(err, p.strict) {
			return nil, err
		}
		return base, nil
	}
	if len(data) == 0 {
		return base, nil
	}
	if verr := pptxValidateXMLWellFormed(data, ovrPath); verr != nil {
		return nil, verr
	}
	applied := pptxApplyThemeOverride(base, data, ovrPath)
	p.mu.Lock()
	if p.closed {
		p.mu.Unlock()
		return applied, nil
	}
	if p.themeOverrides == nil {
		p.themeOverrides = make(map[string]*pptxThemeStyle)
	}
	if existing, ok := p.themeOverrides[cacheKey]; ok {
		p.mu.Unlock()
		return existing, nil
	}
	p.themeOverrides[cacheKey] = applied
	p.mu.Unlock()
	return applied, nil
}

// pptxLoadMaster 按路径懒加载并缓存SlideMaster及其关联Theme路径
// 入参: masterPath 母版部件路径
// 返回: *pptxMaster 母版解析结果指针, error 读取或XML良构性错误
func (p *pptxProvider) pptxLoadMaster(masterPath string) (*pptxMaster, error) {
	key := normalizeOPCPartName(masterPath)
	if key == "" {
		return nil, nil
	}
	p.mu.RLock()
	if p.closed {
		p.mu.RUnlock()
		return nil, nil
	}
	if m, ok := p.masters[key]; ok {
		p.mu.RUnlock()
		return m, nil
	}
	p.mu.RUnlock()
	rawData, rerr := p.pkg.readPart(key)
	var data []byte
	if rerr != nil {
		if pptxIsFatalPartErr(rerr, p.strict) {
			return nil, rerr
		}
	} else if len(rawData) > 0 {
		processed, merr := p.pptxPreprocessMCE(rawData, mceWithPreserveAC(pptxShouldPreserveAC))
		if merr != nil {
			return nil, merr
		}
		if verr := pptxValidateXMLWellFormed(processed, key); verr != nil {
			return nil, verr
		}
		data = processed
	}
	exactMaster := pptxExactPartPath(p.pkg, masterPath)
	m := pptxParseMasterXMLWithLimits(data, exactMaster, p.pptxLimitsFor(exactMaster, nil))
	if len(rawData) > 0 {
		m.rawXML = bytes.Clone(rawData)
	}
	rels, relErr := p.pkg.partRelsList(key)
	if relErr != nil {
		return nil, relErr
	}
	m.themePath = pptxFindRelBySuffix(p.pkg, key, relTypeTheme, "/theme")
	if m.themePath == "" && p.presPath != "" {
		m.themePath = pptxFindRelBySuffix(p.pkg, p.presPath, relTypeTheme, "/theme")
	}
	if m.themePath == "" && p.pkg.hasPart("ppt/theme/theme1.xml") {
		m.themePath = "ppt/theme/theme1.xml"
	}
	if len(rels) > 0 {
		seenLayouts := make(map[string]bool)
		for _, rel := range rels {
			if pptxRelMatches(rel.Type, pptxRelTypeSlideLayout, "/slideLayout") {
				if lp := p.pkg.resolveTarget(key, rel.Target); lp != "" && !seenLayouts[lp] {
					seenLayouts[lp] = true
					m.layoutPaths = append(m.layoutPaths, lp)
				}
			}
		}
	}
	p.mu.Lock()
	if p.closed || p.masters == nil {
		p.mu.Unlock()
		return m, nil
	}
	if existing, ok := p.masters[key]; ok {
		p.mu.Unlock()
		return existing, nil
	}
	p.masters[key] = m
	p.mu.Unlock()
	return m, nil
}

// pptxLoadLayout 按路径懒加载并缓存SlideLayout及其关联Master与ThemeOverride路径
// 入参: layoutPath 版式部件路径
// 返回: *pptxLayout 版式解析结果指针, error 读取或XML良构性错误
func (p *pptxProvider) pptxLoadLayout(layoutPath string) (*pptxLayout, error) {
	key := normalizeOPCPartName(layoutPath)
	if key == "" {
		return nil, nil
	}
	p.mu.RLock()
	if p.closed {
		p.mu.RUnlock()
		return nil, nil
	}
	if l, ok := p.layouts[key]; ok {
		p.mu.RUnlock()
		return l, nil
	}
	p.mu.RUnlock()
	rawData, rerr := p.pkg.readPart(key)
	var data []byte
	if rerr != nil {
		if pptxIsFatalPartErr(rerr, p.strict) {
			return nil, rerr
		}
	} else if len(rawData) > 0 {
		processed, merr := p.pptxPreprocessMCE(rawData, mceWithPreserveAC(pptxShouldPreserveAC))
		if merr != nil {
			return nil, merr
		}
		if verr := pptxValidateXMLWellFormed(processed, key); verr != nil {
			return nil, verr
		}
		data = processed
	}
	if _, relErr := p.pkg.partRelsList(key); relErr != nil {
		return nil, relErr
	}
	exactLayout := pptxExactPartPath(p.pkg, layoutPath)
	l := pptxParseLayoutXMLWithLimits(data, exactLayout, p.pptxLimitsFor(exactLayout, nil))
	if len(rawData) > 0 {
		l.rawXML = bytes.Clone(rawData)
	}
	l.masterPath = pptxFindRelBySuffix(p.pkg, key, pptxRelTypeSlideMaster, "/slideMaster")
	if l.masterPath == "" {
		l.masterPath = p.defaultMaster
	}
	l.themeOvrPath = pptxFindRelBySuffix(p.pkg, key, relTypeThemeOverride, "/themeOverride")
	p.mu.Lock()
	if p.closed || p.layouts == nil {
		p.mu.Unlock()
		return l, nil
	}
	if existing, ok := p.layouts[key]; ok {
		p.mu.Unlock()
		return existing, nil
	}
	p.layouts[key] = l
	p.mu.Unlock()
	return l, nil
}

// pptxNotesBounds 返回当前演示文稿备注页与讲义页的逻辑画幅矩形
// 返回: gfxgo.Rect 备注与讲义画幅矩形(pt)
func (p *pptxProvider) pptxNotesBounds() gfxgo.Rect {
	nw := p.notesWidth
	if nw <= 0 {
		nw = pptxDefaultNotesWidthPt
	}
	nh := p.notesHeight
	if nh <= 0 {
		nh = pptxDefaultNotesHeightPt
	}
	return gfxgo.RectXYWH(0, 0, nw, nh)
}

// pptxLoadNotes 按notesMaster独立主题、clrMap与notesStyle叠加notesSlide自身clrMapOvr/showMasterSp加载演讲者备注
// 入参: slideIdx 0基幻灯片索引, slidePath 幻灯片部件路径, fallbackTS 回退主题样式集合, fallbackClrMap 回退颜色映射表
// 返回: string 备注纯文本, []SlideParagraph 备注富文本段落, []*SlideElement 备注自定义元素列表, *ScenePaint 备注页独立背景, *bool 备注页showMasterSp标志, map[string]string 备注页颜色覆写映射, string 备注部件路径, []byte 备注原始XML, []opcRel 备注关系列表, map[string]OPCPart 备注关联部件, error 读取或解析错误
func (p *pptxProvider) pptxLoadNotes(slideIdx int, slidePath string, fallbackTS *pptxThemeStyle, fallbackClrMap map[string]string) (string, []SlideParagraph, []*SlideElement, *ScenePaint, *bool, map[string]string, string, []byte, []opcRel, map[string]OPCPart, error) {
	notesPath := pptxFindRelBySuffix(p.pkg, slidePath, relTypeNotesSlide, "/notesSlide")
	if notesPath == "" {
		return "", nil, nil, nil, nil, nil, "", nil, nil, nil, nil
	}
	rawData, err := p.pkg.readPart(notesPath)
	if err != nil {
		if pptxIsFatalPartErr(err, p.strict) {
			return "", nil, nil, nil, nil, nil, notesPath, nil, nil, nil, err
		}
		return "", nil, nil, nil, nil, nil, notesPath, nil, nil, nil, nil
	}
	if len(rawData) == 0 {
		return "", nil, nil, nil, nil, nil, notesPath, nil, nil, nil, nil
	}
	data, merr := p.pptxPreprocessMCE(rawData, mceWithPreserveAC(pptxShouldPreserveAC))
	if merr != nil {
		return "", nil, nil, nil, nil, nil, notesPath, nil, nil, nil, merr
	}
	if verr := pptxValidateXMLWellFormed(data, notesPath); verr != nil {
		return "", nil, nil, nil, nil, nil, notesPath, nil, nil, nil, verr
	}
	nm, nmErr := p.pptxLoadNotesMasterInternal(notesPath)
	if nmErr != nil {
		return "", nil, nil, nil, nil, nil, notesPath, nil, nil, nil, nmErr
	}
	var notesBg pptxBackground
	var rawElems []*pptxRawElement
	var notesShowMasterPtr *bool
	var notesClrOvr map[string]string
	hasNotesClrOvr := false
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "notes":
			if v, ok := sc.attrString("showMasterSp"); ok {
				b := parseXMLBoolAttr(v)
				notesShowMasterPtr = &b
			}
		case "clrMapOvr":
			if sc.kind == xmlStart {
				ovr, hasOvr, _ := pptxScanClrMapOvr(sc)
				if hasOvr {
					notesClrOvr = ovr
					hasNotesClrOvr = true
				}
			}
		case "bg":
			if sc.kind == xmlStart {
				notesBg = pptxScanBackground(sc, notesPath)
			}
		case "spTree":
			if sc.kind == xmlStart {
				rawElems = pptxScanShapeTreeWithLimits(sc, notesPath, p.pptxLimitsFor(notesPath, nil))
			}
		}
	}
	notesTS := fallbackTS
	if nm != nil && nm.theme != nil {
		notesTS = nm.theme
	}
	notesClrMap := pptxCloneStringMap(pptxDefaultClrMap)
	if nm != nil && len(nm.clrMap) > 0 {
		for k, v := range nm.clrMap {
			if v != "" {
				notesClrMap[k] = v
			}
		}
	}
	if hasNotesClrOvr {
		for k, v := range notesClrOvr {
			if v != "" {
				notesClrMap[k] = v
			}
		}
	}
	_ = fallbackClrMap
	baseChain := make([]pptxListStyle, 0, 3)
	baseChain = append(baseChain, p.defaultTxStyle)
	var synMaster *pptxMaster
	if nm != nil {
		baseChain = append(baseChain, nm.notesStyle)
		if bodyPH, _ := pptxMatchPlaceholderTier(nm.placeholders, "body", ""); bodyPH != nil {
			baseChain = append(baseChain, bodyPH.lstStyle)
		}
		synMaster = &pptxMaster{
			partPath:     nm.partPath,
			clrMap:       notesClrMap,
			bodyStyle:    nm.notesStyle,
			otherStyle:   nm.notesStyle,
			placeholders: nm.placeholders,
		}
	}
	slideNum := p.pptxSlideNumber(slideIdx)
	txt, paras := pptxParseNotesContentWithChain(p.pkg, data, notesPath, slideNum, notesTS, notesClrMap, baseChain)
	var notesBgPaint *ScenePaint
	if notesBg.present {
		bp, _, _, _, _, _ := p.pptxResolveBackgroundPaintWithBounds(notesBg, p.pptxNotesBounds(), notesTS, notesClrMap)
		notesBgPaint = bp
	}
	var notesElems []*SlideElement
	if len(rawElems) > 0 {
		notesElems = make([]*SlideElement, 0, len(rawElems))
		var elemErr error
		for _, rel := range rawElems {
			if res := p.pptxResolveElementWithErr(slideIdx, rel, synMaster, nil, notesTS, notesClrMap, nil, &elemErr); res != nil {
				notesElems = append(notesElems, pptxCloneElementPtr(&res.model))
			}
			if elemErr != nil {
				return "", nil, nil, nil, nil, nil, notesPath, nil, nil, nil, elemErr
			}
		}
	}
	var rels []opcRel
	var auxRels []opcRel
	list, rerr := p.pkg.partRelsList(notesPath)
	if rerr != nil {
		return "", nil, nil, nil, nil, nil, notesPath, nil, nil, nil, rerr
	}
	if len(list) > 0 {
		rels = append([]opcRel(nil), list...)
		for _, r := range list {
			if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") || pptxRelMatches(r.Type, pptxRelTypeNotesMaster, "/notesMaster") || pptxRelMatches(r.Type, relTypeHyperlink, "/hyperlink") {
				continue
			}
			auxRels = append(auxRels, r)
		}
	}
	notesRawParts, rpErr := p.pptxCollectRawParts(notesPath, auxRels)
	if rpErr != nil {
		return "", nil, nil, nil, nil, nil, notesPath, nil, nil, nil, rpErr
	}
	return txt, paras, notesElems, notesBgPaint, notesShowMasterPtr, notesClrOvr, notesPath, bytes.Clone(rawData), rels, notesRawParts, nil
}

// pptxGetModernAuthors 懒加载并缓存ppt/authors.xml现代批注作者完整元数据表
// 返回: map[string]pptxModernAuthorInfo 现代批注作者索引映射, error 读取或XML良构性错误
func (p *pptxProvider) pptxGetModernAuthors() (map[string]pptxModernAuthorInfo, error) {
	p.mu.RLock()
	if p.closed {
		p.mu.RUnlock()
		return map[string]pptxModernAuthorInfo{}, nil
	}
	if p.modernAuthorsLoaded {
		res := p.modernAuthors
		p.mu.RUnlock()
		return res, nil
	}
	p.mu.RUnlock()
	var parsed map[string]pptxModernAuthorInfo
	ap := ""
	if p.presPath != "" {
		ap = pptxFindRelBySuffix(p.pkg, p.presPath, pptxRelTypeModernAuthors, "/authors")
	}
	if ap == "" && p.pkg.hasPart("ppt/authors.xml") {
		ap = "ppt/authors.xml"
	}
	if ap != "" {
		ad, aerr := p.pkg.readXMLPartMCE(ap)
		if aerr != nil {
			if pptxIsFatalPartErr(aerr, p.strict) {
				return nil, aerr
			}
		} else if len(ad) > 0 {
			if verr := pptxValidateXMLWellFormed(ad, ap); verr != nil {
				return nil, verr
			}
			parsed = pptxParseModernAuthors(ad)
		}
	}
	if parsed == nil {
		parsed = map[string]pptxModernAuthorInfo{}
	}
	p.mu.Lock()
	if p.closed {
		p.mu.Unlock()
		return parsed, nil
	}
	if p.modernAuthorsLoaded {
		res := p.modernAuthors
		p.mu.Unlock()
		return res, nil
	}
	p.modernAuthors = parsed
	p.modernAuthorsLoaded = true
	p.mu.Unlock()
	return parsed, nil
}

// pptxGetLegacyAuthors 懒加载并缓存ppt/commentAuthors.xml传统批注作者表
// 返回: map[string][2]string 传统批注作者索引映射, error 读取或XML良构性错误
func (p *pptxProvider) pptxGetLegacyAuthors() (map[string][2]string, error) {
	p.mu.RLock()
	if p.closed {
		p.mu.RUnlock()
		return map[string][2]string{}, nil
	}
	if p.legacyAuthorsLoaded {
		res := p.legacyAuthors
		p.mu.RUnlock()
		return res, nil
	}
	p.mu.RUnlock()
	var parsed map[string][2]string
	ap := ""
	if p.presPath != "" {
		ap = pptxFindRelBySuffix(p.pkg, p.presPath, pptxRelTypeCommentAuthors, "/commentAuthors")
	}
	if ap == "" && p.pkg.hasPart("ppt/commentAuthors.xml") {
		ap = "ppt/commentAuthors.xml"
	}
	if ap != "" {
		ad, aerr := p.pkg.readXMLPartMCE(ap)
		if aerr != nil {
			if pptxIsFatalPartErr(aerr, p.strict) {
				return nil, aerr
			}
		} else if len(ad) > 0 {
			if verr := pptxValidateXMLWellFormed(ad, ap); verr != nil {
				return nil, verr
			}
			parsed = pptxParseLegacyCommentAuthors(ad)
		}
	}
	if parsed == nil {
		parsed = map[string][2]string{}
	}
	p.mu.Lock()
	if p.closed {
		p.mu.Unlock()
		return parsed, nil
	}
	if p.legacyAuthorsLoaded {
		res := p.legacyAuthors
		p.mu.Unlock()
		return res, nil
	}
	p.legacyAuthors = parsed
	p.legacyAuthorsLoaded = true
	p.mu.Unlock()
	return parsed, nil
}

// pptxLoadComments 读取指定幻灯片关联的传统批注与Office 365现代线程批注列表
// 入参: slidePath 幻灯片部件路径
// 返回: []SlideComment 合并后的批注列表, error 读取或XML良构性错误
func (p *pptxProvider) pptxLoadComments(slidePath string) ([]SlideComment, error) {
	if p.pkg == nil || slidePath == "" {
		return nil, nil
	}
	rels, err := p.pkg.partRelsList(slidePath)
	if err != nil {
		return nil, err
	}
	if len(rels) == 0 {
		return nil, nil
	}
	var out []SlideComment
	for _, rel := range rels {
		lowType := strings.ToLower(rel.Type)
		isModern := strings.EqualFold(rel.Type, pptxRelTypeModernComments) || strings.Contains(lowType, "2018/10/relationships/comments")
		isLegacy := !isModern && pptxRelMatches(rel.Type, pptxRelTypeComments, "/comments")
		if !isModern && !isLegacy {
			continue
		}
		target := p.pkg.resolveTarget(slidePath, rel.Target)
		if target == "" {
			continue
		}
		data, rerr := p.pkg.readXMLPartMCE(target)
		if rerr != nil {
			if pptxIsFatalPartErr(rerr, p.strict) {
				return nil, rerr
			}
			continue
		}
		if len(data) == 0 {
			continue
		}
		if verr := pptxValidateXMLWellFormed(data, target); verr != nil {
			return nil, verr
		}
		if isModern {
			authors, aerr := p.pptxGetModernAuthors()
			if aerr != nil {
				return nil, aerr
			}
			out = append(out, pptxParseModernComments(data, authors)...)
		} else {
			authors, aerr := p.pptxGetLegacyAuthors()
			if aerr != nil {
				return nil, aerr
			}
			out = append(out, pptxParseLegacyComments(data, authors)...)
		}
	}
	return out, nil
}

// pptxCollectRawRels 收集原始XML片段引用的源幻灯片OPC关系副本以供SmartArt与OLE无损往返
// 入参: partPath 源部件路径, rawXML 原始XML字节片段
// 返回: []opcRel 被引用的OPC关系切片
func (p *pptxProvider) pptxCollectRawRels(partPath string, rawXML []byte) []opcRel {
	if p.pkg == nil || partPath == "" || len(rawXML) == 0 {
		return nil
	}
	rids := pptxExtractRelIDsFromXML(rawXML)
	if len(rids) == 0 {
		return nil
	}
	allRels, err := p.pkg.partRelsList(partPath)
	if err != nil || len(allRels) == 0 {
		return nil
	}
	byID := make(map[string]opcRel, len(allRels))
	for _, r := range allRels {
		byID[r.ID] = r
	}
	out := make([]opcRel, 0, len(rids))
	for _, id := range rids {
		if r, ok := byID[id]; ok {
			out = append(out, r)
		}
	}
	return out
}

// pptxCollectControlsPartTree 递归收集<p:controls>引用的ActiveX部件、关联.rels及其次级二进制部件（键统一使用全小写规范路径）
// 入参: slidePath 幻灯片部件路径, controlsXML 原始controls元素XML字节
// 返回: []opcRel 幻灯片直接引用的控件关系, map[string]OPCPart 按规范路径索引的全部关联部件, map[string][]opcRel 子部件自身的.rels关系表, error 读取错误
func (p *pptxProvider) pptxCollectControlsPartTree(slidePath string, controlsXML []byte) ([]opcRel, map[string]OPCPart, map[string][]opcRel, error) {
	if p.pkg == nil || slidePath == "" || len(controlsXML) == 0 {
		return nil, nil, nil, nil
	}
	directRels := p.pptxCollectRawRels(slidePath, controlsXML)
	if len(directRels) == 0 {
		return nil, nil, nil, nil
	}
	parts := make(map[string]OPCPart)
	subRels := make(map[string][]opcRel)
	visited := make(map[string]bool)
	var firstErr error
	var visit func(srcPart string, rels []opcRel)
	visit = func(srcPart string, rels []opcRel) {
		for _, r := range rels {
			if firstErr != nil {
				return
			}
			if r.Target == "" || strings.EqualFold(r.TargetMode, "External") {
				continue
			}
			if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
				continue
			}
			target := cleanOPCPartPath(p.pkg.resolveTarget(srcPart, r.Target))
			normTarget := normalizeOPCPartName(target)
			if normTarget == "" || visited[normTarget] {
				continue
			}
			visited[normTarget] = true
			data, err := p.pkg.readPart(target)
			if err != nil {
				if pptxIsFatalPartErr(err, p.strict) {
					firstErr = err
					return
				}
			} else if len(data) > 0 {
				parts[normTarget] = OPCPart{
					Path:        pptxExactPartPath(p.pkg, target),
					ContentType: p.pkg.contentType(target),
					Data:        bytes.Clone(data),
				}
			}
			childRels, rerr := p.pkg.partRelsList(target)
			if rerr != nil {
				firstErr = rerr
				return
			}
			if len(childRels) > 0 {
				subRels[normTarget] = append([]opcRel(nil), childRels...)
				visit(target, childRels)
			}
		}
	}
	visit(slidePath, directRels)
	if firstErr != nil {
		return nil, nil, nil, firstErr
	}
	return directRels, parts, subRels, nil
}

// pptxCollectRawParts 提取原始关系列表所指向的内部OPC部件内容（排除/slide关系以防Zoom目标页被打包成幽灵部件）
// 入参: partPath 源部件路径, rels 被引用的OPC关系列表
// 返回: map[string]OPCPart 按规范化OPC路径索引的自包含部件映射表, error 致命读取错误
func (p *pptxProvider) pptxCollectRawParts(partPath string, rels []opcRel) (map[string]OPCPart, error) {
	if p.pkg == nil || partPath == "" || len(rels) == 0 {
		return nil, nil
	}
	var out map[string]OPCPart
	for _, r := range rels {
		if r.ID == "" || r.Target == "" || strings.EqualFold(r.TargetMode, "External") {
			continue
		}
		if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") {
			continue
		}
		target := cleanOPCPartPath(p.pkg.resolveTarget(partPath, r.Target))
		if target == "" {
			continue
		}
		data, err := p.pkg.readPart(target)
		if err != nil {
			if pptxIsFatalPartErr(err, p.strict) {
				return nil, err
			}
			continue
		}
		if len(data) == 0 {
			continue
		}
		if out == nil {
			out = make(map[string]OPCPart, len(rels))
		}
		out[target] = OPCPart{
			Path:        pptxExactPartPath(p.pkg, target),
			ContentType: p.pkg.contentType(target),
			Data:        bytes.Clone(data),
		}
	}
	return out, nil
}

// pptxResolveImagePartChecked 按部件关系ID读取图像原字节并上报致命I/O、CRC、限额及严格模式缺失错误
// 入参: partPath 源部件路径, rid 图像关系ID
// 返回: []byte 图像原始字节, string 识别后的图像格式名, bool 是否读取成功, error 致命或严格模式读取错误
func (p *pptxProvider) pptxResolveImagePartChecked(partPath, rid string) ([]byte, string, bool, error) {
	if rid == "" || p.pkg == nil {
		return nil, "", false, nil
	}
	target, ok := p.pkg.resolveRel(partPath, rid)
	if !ok || target == "" {
		if p.strict {
			return nil, "", false, fmt.Errorf("missing image relationship %q in %q", rid, partPath)
		}
		return nil, "", false, nil
	}
	data, err := p.pkg.readPart(target)
	if err != nil {
		if pptxIsFatalPartErr(err, p.strict) {
			return nil, "", false, err
		}
		return nil, "", false, nil
	}
	if len(data) == 0 {
		return nil, "", false, nil
	}
	fmtName := baseimg.Detect(data)
	if fmtName == "" {
		ext := strings.ToLower(strings.TrimPrefix(path.Ext(target), "."))
		switch ext {
		case "jpg", "jpeg":
			fmtName = "jpeg"
		case "tif", "tiff":
			fmtName = "tiff"
		case "wdp", "hdp", "jxr":
			fmtName = "jxr"
		case "png", "gif", "bmp", "svg", "emf", "wmf", "webp":
			fmtName = ext
		}
	}
	return data, fmtName, true, nil
}

// pptxResolveImagePart 按部件关系ID读取图像原字节并识别格式（含wdp/hdp/tif/tiff/webp回退）
// 入参: partPath 源部件路径, rid 图像关系ID
// 返回: []byte 图像原始字节, string 识别后的图像格式名, bool 是否读取成功
func (p *pptxProvider) pptxResolveImagePart(partPath, rid string) ([]byte, string, bool) {
	data, fmtName, ok, _ := p.pptxResolveImagePartChecked(partPath, rid)
	return data, fmtName, ok
}

// pptxResolveBlipPaint 将DrawingML图片填充转换为完整ScenePaintImage（含裁剪、平铺与图像色彩特效）
// 入参: fill DrawingML图片填充属性, partPath 源部件路径, bounds 目标包围盒(pt), th 主题配色数据, clrMap 颜色映射表, phClr 可选占位颜色指针
// 返回: ScenePaint 图片填充画刷, []byte 图像原始字节, string 图像格式名, gfxgo.Rect 归一化裁剪区域, bool 是否解析成功
func (p *pptxProvider) pptxResolveBlipPaint(fill dmlFill, partPath string, bounds gfxgo.Rect, th *themeData, clrMap map[string]string, phClr *gfxgo.Color) (ScenePaint, []byte, string, gfxgo.Rect, bool) {
	var data []byte
	var format string
	var ok bool
	if fill.BlipSVGRID != "" {
		data, format, ok = p.pptxResolveImagePart(partPath, fill.BlipSVGRID)
	}
	if !ok && fill.BlipRID != "" {
		data, format, ok = p.pptxResolveImagePart(partPath, fill.BlipRID)
	}
	if !ok || len(data) == 0 {
		return ScenePaint{Kind: ScenePaintNone}, nil, "", gfxgo.Rect{}, false
	}
	crop := dmlSrcRectToCrop(fill.SrcRect)
	paint := ImageScenePaint(data, format, bounds)
	paint.Crop = crop
	paint.Tile = fill.Tile
	paint.TileScaleX = fill.TileSpec.SX
	paint.TileScaleY = fill.TileSpec.SY
	paint.TileOffsetX = fill.TileSpec.TX
	paint.TileOffsetY = fill.TileSpec.TY
	paint.TileFlip = fill.TileSpec.Flip
	paint.TileAlign = fill.TileSpec.Align
	paint.ImageEffects = dmlBlipEffectsToSceneImageEffects(fill, th, clrMap, phClr)
	if fill.HasRotWithShape {
		rw := fill.RotWithShape
		paint.RotateWithShape = &rw
	}
	return paint, data, format, crop, true
}

// pptxResolveBackgroundPaint 求值有效幻灯片背景画刷、图片背景数据、平铺标志与背景视觉特效
// 入参: bg 生效背景定义, ts 生效主题样式集合, clrMap 颜色映射表
// 返回: *ScenePaint 背景画刷指针, []byte 背景图片字节, string 背景图片格式, gfxgo.Rect 背景图片裁剪区域, bool 背景图片是否平铺, *SceneEffects 背景视觉特效
func (p *pptxProvider) pptxResolveBackgroundPaint(bg pptxBackground, ts *pptxThemeStyle, clrMap map[string]string) (*ScenePaint, []byte, string, gfxgo.Rect, bool, *SceneEffects) {
	return p.pptxResolveBackgroundPaintWithBounds(bg, gfxgo.RectXYWH(0, 0, p.width, p.height), ts, clrMap)
}

// pptxResolveBackgroundPaintWithBounds 按指定画幅求值有效背景画刷、图片背景数据、平铺标志与背景视觉特效
// 入参: bg 生效背景定义, bounds 目标页面逻辑画幅矩形(pt), ts 生效主题样式集合, clrMap 颜色映射表
// 返回: *ScenePaint 背景画刷指针, []byte 背景图片字节, string 背景图片格式, gfxgo.Rect 背景图片裁剪区域, bool 背景图片是否平铺, *SceneEffects 背景视觉特效
func (p *pptxProvider) pptxResolveBackgroundPaintWithBounds(bg pptxBackground, bounds gfxgo.Rect, ts *pptxThemeStyle, clrMap map[string]string) (*ScenePaint, []byte, string, gfxgo.Rect, bool, *SceneEffects) {
	if !bg.present {
		paint := SolidScenePaint(gfxgo.White)
		return &paint, nil, "", gfxgo.Rect{}, false, nil
	}
	var th *themeData
	themePart := ""
	if ts != nil {
		th = ts.theme
		themePart = ts.partPath
	}
	var bgEff *SceneEffects
	if bg.hasEffects {
		bgEff = dmlEffectsToSceneEffects(bg.effects, th, clrMap, nil)
	}
	if bg.hasFill {
		if bg.fill.Kind == dmlFillNone {
			paint := ScenePaint{Kind: ScenePaintNone}
			return &paint, nil, "", gfxgo.Rect{}, false, bgEff
		}
		if bg.fill.Kind == dmlFillBlip {
			if paint, imgData, imgFmt, crop, ok := p.pptxResolveBlipPaint(bg.fill, bg.partPath, bounds, th, clrMap, nil); ok {
				return &paint, imgData, imgFmt, crop, bg.fill.Tile, bgEff
			}
		}
		paint := pptxFillToScenePaint(bg.fill, bg.gradFlip, bounds, th, clrMap, nil)
		if paint.Kind != ScenePaintNone {
			return &paint, nil, "", gfxgo.Rect{}, false, bgEff
		}
	}
	if bg.hasRef {
		var phClr *gfxgo.Color
		if bg.hasRefClr {
			if c, ok := th.resolveColor(bg.refColor, clrMap, nil); ok {
				phClr = &c
			}
		}
		var refFill dmlFill
		hasRefFill := false
		if ts != nil && bg.refIdx >= 1001 && bg.refIdx-1001 < len(ts.bgFillStyle) {
			refFill = ts.bgFillStyle[bg.refIdx-1001]
			hasRefFill = true
		} else if ts != nil && bg.refIdx >= 1 && bg.refIdx-1 < len(ts.fillStyles) {
			refFill = ts.fillStyles[bg.refIdx-1]
			hasRefFill = true
		}
		if hasRefFill {
			if refFill.Kind == dmlFillBlip {
				srcPart := themePart
				if ts != nil {
					if bg.refIdx >= 1001 && ts.bgFillStylePartPath != "" {
						srcPart = ts.bgFillStylePartPath
					} else if bg.refIdx >= 1 && bg.refIdx < 1001 && ts.fillStylePartPath != "" {
						srcPart = ts.fillStylePartPath
					}
				}
				if srcPart == "" {
					srcPart = bg.partPath
				}
				if paint, imgData, imgFmt, crop, ok := p.pptxResolveBlipPaint(refFill, srcPart, bounds, th, clrMap, phClr); ok {
					return &paint, imgData, imgFmt, crop, refFill.Tile, bgEff
				}
			}
			paint := dmlFillToScenePaint(refFill, bounds, th, clrMap, phClr)
			if paint.Kind != ScenePaintNone {
				return &paint, nil, "", gfxgo.Rect{}, false, bgEff
			}
		}
		if phClr != nil {
			paint := SolidScenePaint(*phClr)
			return &paint, nil, "", gfxgo.Rect{}, false, bgEff
		}
	}
	if c, ok := th.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: "bg1"}, clrMap, nil); ok {
		paint := SolidScenePaint(c)
		return &paint, nil, "", gfxgo.Rect{}, false, bgEff
	}
	paint := SolidScenePaint(gfxgo.White)
	return &paint, nil, "", gfxgo.Rect{}, false, bgEff
}

// pptxParseSlideUncached 无永久缓存独立解析单张幻灯片及其三层继承、主题覆盖、页眉页脚、参考线、未知扩展、时间轴媒体与备注结果
// 入参: ctx 取消上下文，nil采用Background, index 0基幻灯片索引
// 返回: *pptxParsedSlide 幻灯片解析结果指针, error 取消、越界或读取错误
func (p *pptxProvider) pptxParseSlideUncached(ctx context.Context, index int) (*pptxParsedSlide, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	if index < 0 || index >= len(p.slidePaths) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, index, len(p.slidePaths))
	}
	slidePath := p.slidePaths[index]
	if _, rerr := p.pkg.partRelsList(slidePath); rerr != nil {
		return nil, rerr
	}
	data, err := p.pkg.readXMLPartMCE(slidePath, mceWithPreserveAC(pptxShouldPreserveAC))
	if err != nil {
		return nil, err
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	showMasterSp := true
	hasShowMasterSp := false
	slideHidden := false
	slideName := ""
	slideCreationID := ""
	var slideRootNS map[string]string
	var slideHF pptxHFVisibility
	var slideShowMasterPhAnim *bool
	var slideBg pptxBackground
	var slideClrOvr map[string]string
	hasSlideClrOvr := false
	slideResetMasterClr := false
	var rawElems []*pptxRawElement
	var timingMedia map[string]pptxMediaTiming
	var animations []SlideAnimation
	var timingRoot *SlideTimeNode
	var buildList []SlideBuildEntry
	var timingRawXML []byte
	var controlsXML []byte
	var slideTransition *SlideTransition
	var slideGuides []SlideGuide
	var slideExtLstXML []byte
	var slideCSldExtLstXML []byte
	inCSld := false
	cSldDepth := 0
	managedSlideExt := map[string]bool{
		"{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}": true,
		"{6950BFC3-D8DA-4A85-94F7-54DA5524770B}": true,
	}
	sc := newStrictXMLScanner(data)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if inCSld && sc.kind == xmlStart {
				cSldDepth++
			}
			switch string(sc.local) {
			case "sld":
				if slideRootNS == nil {
					slideRootNS = pptxScanRootNS(sc)
				}
				if v, ok := sc.attrString("showMasterSp"); ok {
					showMasterSp = parseXMLBoolAttr(v)
					hasShowMasterSp = true
				}
				if v, ok := sc.attrString("showMasterPhAnim"); ok {
					b := parseXMLBoolAttr(v)
					slideShowMasterPhAnim = &b
				}
				if v, ok := sc.attrString("show"); ok {
					slideHidden = !parseXMLBoolAttr(v)
				}
			case "hf":
				slideHF = pptxMergeHFVisibility(slideHF, pptxScanHFVisibility(sc))
			case "cSld":
				if nm := sc.attrValue("name"); nm != "" {
					slideName = nm
				}
				if sc.kind == xmlStart {
					inCSld = true
					cSldDepth = 1
				}
			case "clrMapOvr":
				if sc.kind == xmlStart {
					slideClrOvr, hasSlideClrOvr, slideResetMasterClr = pptxScanClrMapOvr(sc)
				}
			case "bg":
				if sc.kind == xmlStart {
					slideBg = pptxScanBackground(sc, slidePath)
					if inCSld {
						cSldDepth--
					}
				}
			case "spTree":
				if sc.kind == xmlStart {
					rawElems = pptxScanShapeTreeWithLimits(sc, slidePath, p.pptxLimitsFor(slidePath, nil))
					if inCSld {
						cSldDepth--
					}
				}
			case "controls":
				controlsXML = bytes.Clone(sc.captureElementXML())
				if inCSld && sc.kind == xmlStart {
					cSldDepth--
				}
			case "extLst":
				if sc.kind == xmlStart {
					rawExt, gs, cid := pptxScanExtLstPreservingWithCreationID(sc, managedSlideExt)
					if len(gs) > 0 {
						slideGuides = append(slideGuides, gs...)
					}
					if cid != "" && slideCreationID == "" {
						slideCreationID = cid
					}
					if inCSld {
						if len(rawExt) > 0 {
							slideCSldExtLstXML = append(slideCSldExtLstXML, rawExt...)
						}
						cSldDepth--
					} else if len(rawExt) > 0 {
						slideExtLstXML = append(slideExtLstXML, rawExt...)
					}
				}
			case "transition":
				slideTransition = pptxScanTransition(sc)
			case "AlternateContent":
				if sc.kind == xmlStart && slideTransition == nil {
					if tr := pptxScanTransition(sc); tr != nil {
						slideTransition = tr
					}
				}
			case "timing":
				if sc.kind == xmlStart {
					timingMedia, animations, timingRoot, buildList, timingRawXML = pptxScanTimingWithLimits(sc, p.pptxLimitsFor(slidePath, nil))
				}
			}
		case xmlEnd:
			if inCSld {
				cSldDepth--
				if cSldDepth <= 0 {
					inCSld = false
					cSldDepth = 0
				}
			}
		}
	}
	if sc.strictErr != nil {
		return nil, fmt.Errorf("malformed slide xml %q: %w", slidePath, sc.strictErr)
	}
	layoutPath := pptxFindRelBySuffix(p.pkg, slidePath, pptxRelTypeSlideLayout, "/slideLayout")
	layout, lerr := p.pptxLoadLayout(layoutPath)
	if lerr != nil {
		return nil, lerr
	}
	var master *pptxMaster
	var merr error
	if layout != nil && layout.masterPath != "" {
		master, merr = p.pptxLoadMaster(layout.masterPath)
	} else if p.defaultMaster != "" {
		master, merr = p.pptxLoadMaster(p.defaultMaster)
	}
	if merr != nil {
		return nil, merr
	}
	transSoundPart := slidePath
	if slideTransition == nil && layout != nil && layout.transition != nil {
		slideTransition = pptxCloneTransition(layout.transition)
		transSoundPart = layout.partPath
	}
	if slideTransition == nil && master != nil && master.transition != nil {
		slideTransition = pptxCloneTransition(master.transition)
		transSoundPart = master.partPath
	}
	if slideTransition != nil && slideTransition.soundRID != "" {
		if target, ok := p.pkg.resolveRel(transSoundPart, slideTransition.soundRID); ok && target != "" {
			sd, rerr := p.pkg.readPart(target)
			if pptxIsFatalPartErr(rerr, p.strict) {
				return nil, rerr
			}
			if rerr == nil && len(sd) > 0 {
				slideTransition.SoundData = bytes.Clone(sd)
				slideTransition.SoundFormat = strings.ToLower(strings.TrimPrefix(path.Ext(target), "."))
				slideTransition.rawSnap = pptxTransitionSignature(slideTransition)
			}
		} else if p.strict {
			return nil, fmt.Errorf("missing transition sound relationship %q in %q", slideTransition.soundRID, transSoundPart)
		}
	}
	themePath := ""
	if master != nil && master.themePath != "" {
		themePath = master.themePath
	} else if p.presPath != "" {
		themePath = pptxFindRelBySuffix(p.pkg, p.presPath, relTypeTheme, "/theme")
	} else {
		themePath = pptxFindRelBySuffix(p.pkg, slidePath, relTypeTheme, "/theme")
	}
	ts, terr := p.pptxLoadThemeChecked(themePath)
	if terr != nil {
		return nil, terr
	}
	if layout != nil && layout.themeOvrPath != "" {
		var oerr error
		ts, oerr = p.pptxApplyThemeOverrideChecked(ts, layout.themeOvrPath)
		if oerr != nil {
			return nil, oerr
		}
	}
	var slideThemeOvr *Theme
	if sOvrPath := pptxFindRelBySuffix(p.pkg, slidePath, relTypeThemeOverride, "/themeOverride"); sOvrPath != "" {
		ovrBytes, rerr := p.pkg.readXMLPartMCE(sOvrPath)
		if pptxIsFatalPartErr(rerr, p.strict) {
			return nil, rerr
		}
		if rerr == nil && len(ovrBytes) > 0 {
			if verr := pptxValidateXMLWellFormed(ovrBytes, sOvrPath); verr != nil {
				return nil, verr
			}
			slideThemeOvr = pptxParseThemeOverridePublic(ovrBytes)
		}
		var oerr error
		ts, oerr = p.pptxApplyThemeOverrideChecked(ts, sOvrPath)
		if oerr != nil {
			return nil, oerr
		}
	}
	clrMap := make(map[string]string, len(pptxDefaultClrMap))
	for k, v := range pptxDefaultClrMap {
		clrMap[k] = v
	}
	if master != nil {
		for k, v := range master.clrMap {
			clrMap[k] = v
		}
	}
	if layout != nil && layout.hasClrOvr {
		for k, v := range layout.clrOvr {
			clrMap[k] = v
		}
	}
	if hasSlideClrOvr {
		for k, v := range slideClrOvr {
			clrMap[k] = v
		}
	}
	if len(animations) > 0 {
		animTh := builtinDefaultTheme
		if ts != nil && ts.theme != nil {
			animTh = ts.theme
		}
		for i := range animations {
			if animations[i].soundRID != "" {
				if target, ok := p.pkg.resolveRel(slidePath, animations[i].soundRID); ok && target != "" {
					sd, rerr := p.pkg.readPart(target)
					if pptxIsFatalPartErr(rerr, p.strict) {
						return nil, rerr
					}
					if rerr == nil && len(sd) > 0 {
						animations[i].SoundData = bytes.Clone(sd)
						if animations[i].SoundName == "" {
							animations[i].SoundName = path.Base(target)
						}
					}
				} else if p.strict {
					return nil, fmt.Errorf("missing animation sound relationship %q in %q", animations[i].soundRID, slidePath)
				}
			}
			if animations[i].DimColor == nil && animations[i].DimSchemeColor != "" {
				spec := animations[i].dimColorSpec
				if spec.Kind == dmlColorNone {
					spec = dmlColorSpec{Kind: dmlColorScheme, Scheme: animations[i].DimSchemeColor}
				}
				if c, ok := animTh.resolveColor(spec, clrMap, nil); ok {
					cc := c
					animations[i].DimColor = &cc
				}
			}
			if animations[i].FromColor == nil && animations[i].FromSchemeColor != "" {
				spec := animations[i].fromColorSpec
				if spec.Kind == dmlColorNone {
					spec = dmlColorSpec{Kind: dmlColorScheme, Scheme: animations[i].FromSchemeColor}
				}
				if c, ok := animTh.resolveColor(spec, clrMap, nil); ok {
					cc := c
					animations[i].FromColor = &cc
				}
			}
			if animations[i].TargetColor == nil && animations[i].TargetSchemeColor != "" {
				spec := animations[i].targetColorSpec
				if spec.Kind == dmlColorNone {
					spec = dmlColorSpec{Kind: dmlColorScheme, Scheme: animations[i].TargetSchemeColor}
				}
				if c, ok := animTh.resolveColor(spec, clrMap, nil); ok {
					cc := c
					animations[i].TargetColor = &cc
				}
			}
			for ki := range animations[i].Keyframes {
				kf := &animations[i].Keyframes[ki]
				if kf.ValueType == "clr" && kf.Value == "" && kf.SchemeColor != "" {
					if c, ok := animTh.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: kf.SchemeColor}, clrMap, nil); ok {
						kf.Value = formatHexRGB(c)
					}
				}
			}
			for ti := range animations[i].Tracks {
				for ki := range animations[i].Tracks[ti].Keyframes {
					kf := &animations[i].Tracks[ti].Keyframes[ki]
					if kf.ValueType == "clr" && kf.Value == "" && kf.SchemeColor != "" {
						if c, ok := animTh.resolveColor(dmlColorSpec{Kind: dmlColorScheme, Scheme: kf.SchemeColor}, clrMap, nil); ok {
							kf.Value = formatHexRGB(c)
						}
					}
				}
			}
			animations[i].origDirKey = pptxAnimDirectionKey(animations[i])
			animations[i].origTopTrackSig = pptxAnimTrackSignature(SlideAnimTrack{
				AttrName:  animations[i].AttrName,
				CalcMode:  animations[i].CalcMode,
				ValueType: animations[i].ValueType,
				Keyframes: animations[i].Keyframes,
			})
			animations[i].origTracksSig = pptxAnimTracksSignature(animations[i].Tracks)
			animations[i].origSnap = pptxSingleAnimationSignature(animations[i])
		}
	}
	var effHF pptxHFVisibility
	if master != nil {
		effHF = pptxMergeHFVisibility(effHF, master.hf)
	}
	if layout != nil {
		effHF = pptxMergeHFVisibility(effHF, layout.hf)
	}
	effHF = pptxMergeHFVisibility(effHF, slideHF)
	if p.showSpecialPlsOnTitleSld != nil && !*p.showSpecialPlsOnTitleSld && layout != nil && (layout.layoutType == "title" || layout.layoutType == "ctrTitle") {
		effHF = pptxHFVisibility{
			hasSldNum: true,
			sldNum:    false,
			hasFtr:    true,
			ftr:       false,
			hasDt:     true,
			dt:        false,
			hasHdr:    true,
			hdr:       false,
		}
	}
	slideOverriddenHF := make(map[string]bool)
	pptxCollectHFPlaceholders(rawElems, master, layout, false, slideOverriddenHF)
	layoutHasHF := make(map[string]bool)
	if showMasterSp && layout != nil {
		pptxCollectHFPlaceholders(layout.elements, master, nil, true, layoutHasHF)
	}
	effBg := slideBg
	if !effBg.present && layout != nil && layout.bg.present {
		effBg = layout.bg
	}
	if !effBg.present && master != nil && master.bg.present {
		effBg = master.bg
	}
	bgPaint, bgImg, bgImgFmt, bgImgCrop, bgImgTile, bgEff := p.pptxResolveBackgroundPaint(effBg, ts, clrMap)
	var bgRef *SlideBackgroundRef
	if slideBg.present && slideBg.hasRef {
		bgRef = pptxBgRefToPublic(slideBg, ts.theme, clrMap)
	}
	var elemErr error
	var decorElems []*pptxResolvedElement
	if showMasterSp && master != nil && (layout == nil || layout.showMasterSp) {
		for _, mel := range master.elements {
			fmel := pptxFilterDecorElement(mel, master, nil, effHF, slideOverriddenHF, layoutHasHF, true)
			if fmel == nil {
				continue
			}
			if res := p.pptxResolveElementWithErr(index, fmel, master, nil, ts, clrMap, nil, &elemErr); res != nil {
				decorElems = append(decorElems, res)
			}
			if elemErr != nil {
				return nil, elemErr
			}
		}
	}
	if showMasterSp && layout != nil {
		for _, lel := range layout.elements {
			flel := pptxFilterDecorElement(lel, master, layout, effHF, slideOverriddenHF, layoutHasHF, false)
			if flel == nil {
				continue
			}
			if res := p.pptxResolveElementWithErr(index, flel, master, nil, ts, clrMap, nil, &elemErr); res != nil {
				decorElems = append(decorElems, res)
			}
			if elemErr != nil {
				return nil, elemErr
			}
		}
	}
	slideElems := make([]*pptxResolvedElement, 0, len(rawElems))
	for _, rel := range rawElems {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		if res := p.pptxResolveElementWithErr(index, rel, master, layout, ts, clrMap, timingMedia, &elemErr); res != nil {
			slideElems = append(slideElems, res)
		}
		if elemErr != nil {
			return nil, elemErr
		}
	}
	allowMasterPhAnim := layout == nil || layout.showMasterPhAnim == nil || *layout.showMasterPhAnim
	if slideShowMasterPhAnim != nil {
		allowMasterPhAnim = *slideShowMasterPhAnim
	}
	if allowMasterPhAnim {
		animations, buildList = pptxInheritPlaceholderAnimations(animations, buildList, slideElems, layout, master)
	}
	layoutName := ""
	if layout != nil {
		layoutName = layout.name
	}
	var showMasterPtr *bool
	if hasShowMasterSp {
		v := showMasterSp
		showMasterPtr = &v
	}
	var slideClrOvrCopy map[string]string
	if hasSlideClrOvr {
		slideClrOvrCopy = pptxCloneStringMap(slideClrOvr)
	}
	timingRels := p.pptxCollectRawRels(slidePath, timingRawXML)
	timingParts, tpErr := p.pptxCollectRawParts(slidePath, timingRels)
	if tpErr != nil {
		return nil, tpErr
	}
	controlsRels, controlsParts, controlsSubRels, ctrlErr := p.pptxCollectControlsPartTree(slidePath, controlsXML)
	if ctrlErr != nil {
		return nil, ctrlErr
	}
	var allExtXML []byte
	allExtXML = append(allExtXML, slideExtLstXML...)
	allExtXML = append(allExtXML, slideCSldExtLstXML...)
	extRels := p.pptxCollectRawRels(slidePath, allExtXML)
	extParts, epErr := p.pptxCollectRawParts(slidePath, extRels)
	if epErr != nil {
		return nil, epErr
	}
	return &pptxParsedSlide{
		slideIdx:         index,
		bgPaint:          bgPaint,
		bgRef:            bgRef,
		bgImage:          bgImg,
		bgImgFmt:         bgImgFmt,
		bgImgCrop:        bgImgCrop,
		bgImgTile:        bgImgTile,
		bgEffects:        bgEff,
		decorElems:       decorElems,
		slideElems:       slideElems,
		slidePath:        slidePath,
		layoutPath:       layoutPath,
		layoutName:       layoutName,
		slideName:        slideName,
		slideHidden:      slideHidden,
		showMasterPtr:    showMasterPtr,
		showMasterPhAnim: slideShowMasterPhAnim,
		slideHF:          slideHF,
		slideClrOvr:      slideClrOvrCopy,
		slideResetClr:    slideResetMasterClr,
		slideThemeOvr:    slideThemeOvr,
		slideTransition:  slideTransition,
		animations:       animations,
		timingRoot:       timingRoot,
		buildList:        buildList,
		timingRawXML:     timingRawXML,
		timingRels:       timingRels,
		timingParts:      timingParts,
		controlsXML:      controlsXML,
		controlsRels:     controlsRels,
		controlsParts:    controlsParts,
		controlsSubRels:  controlsSubRels,
		guides:           slideGuides,
		extLstXML:        slideExtLstXML,
		cSldExtLstXML:    slideCSldExtLstXML,
		extRels:          extRels,
		extParts:         extParts,
		creationID:       slideCreationID,
		rootNS:           slideRootNS,
		theme:            ts,
		clrMap:           clrMap,
	}, nil
}

// pptxBuildSlideModel 按需构造可编辑Slide导出模型并计算PreserveOriginal无损判定指纹
// 入参: parsed 已解析的只读幻灯片结果指针
// 返回: *Slide 构建完成的幻灯片模型指针, error 备注或批注解析错误
func (p *pptxProvider) pptxBuildSlideModel(parsed *pptxParsedSlide) (*Slide, error) {
	modelElems := make([]*SlideElement, len(parsed.slideElems))
	for i, res := range parsed.slideElems {
		modelElems[i] = pptxCloneElementPtr(&res.model)
	}
	notesText, notesParas, notesElems, notesBg, notesShowMaster, notesClrOvr, notesPath, notesRawXML, notesRawRels, notesRawParts, nerr := p.pptxLoadNotes(parsed.slideIdx, parsed.slidePath, parsed.theme, parsed.clrMap)
	if nerr != nil {
		return nil, nerr
	}
	comments, cerr := p.pptxLoadComments(parsed.slidePath)
	if cerr != nil {
		return nil, cerr
	}
	anims := pptxCloneAnimations(parsed.animations)
	notesElemsSnap, notesBgSnap := pptxNotesCustomSnapshot(notesElems, notesBg)
	origIdx := parsed.slideIdx
	hasOrigIdx := false
	if parsed.slideIdx >= 0 && parsed.slideIdx < len(p.slideOrigIndices) {
		origIdx = p.slideOrigIndices[parsed.slideIdx]
		hasOrigIdx = origIdx != parsed.slideIdx
	}
	timMaxDepth, timMaxNodes := p.pptxTimingCloneLimits()
	slModel := &Slide{
		Name:                            parsed.slideName,
		LayoutName:                      parsed.layoutName,
		Hidden:                          parsed.slideHidden,
		ShowMasterShapes:                pptxCloneBoolPtr(parsed.showMasterPtr),
		ShowMasterPlaceholderAnimations: pptxCloneBoolPtr(parsed.showMasterPhAnim),
		HeaderFooter:                    pptxHFToPublic(parsed.slideHF),
		ColorMapOverride:                pptxCloneStringMap(parsed.slideClrOvr),
		ResetColorMap:                   parsed.slideResetClr,
		ThemeOverride:                   pptxCloneThemePublicPtr(parsed.slideThemeOvr),
		Guides:                          pptxCloneGuides(parsed.guides),
		Notes:                           notesText,
		NotesParagraphs:                 notesParas,
		NotesElements:                   notesElems,
		NotesBackground:                 notesBg,
		NotesShowMasterShapes:           pptxCloneBoolPtr(notesShowMaster),
		NotesColorMapOverride:           pptxCloneStringMap(notesClrOvr),
		Comments:                        comments,
		Transition:                      pptxCloneTransition(parsed.slideTransition),
		Animations:                      anims,
		TimingRoot:                      pptxCloneTimeNodePtrWithLimits(parsed.timingRoot, timMaxDepth, timMaxNodes),
		BuildList:                       pptxCloneBuildList(parsed.buildList),
		TimingRawXML:                    bytes.Clone(parsed.timingRawXML),
		ControlsXML:                     bytes.Clone(parsed.controlsXML),
		Background:                      cloneScenePaintPtr(parsed.bgPaint),
		BackgroundRef:                   pptxCloneBgRefPtr(parsed.bgRef),
		BackgroundImage:                 bytes.Clone(parsed.bgImage),
		BackgroundImageFormat:           parsed.bgImgFmt,
		BackgroundCrop:                  parsed.bgImgCrop,
		BackgroundTile:                  parsed.bgImgTile,
		BackgroundEffects:               cloneSceneEffectsPtr(parsed.bgEffects),
		Elements:                        modelElems,
		layoutPath:                      parsed.layoutPath,
		srcPartPath:                     parsed.slidePath,
		notesPartPath:                   notesPath,
		notesRawXML:                     notesRawXML,
		notesRawRels:                    notesRawRels,
		notesRawParts:                   pptxCloneRawParts(notesRawParts),
		notesSnap:                       notesText,
		notesElemsSnap:                  notesElemsSnap,
		notesBgSnap:                     notesBgSnap,
		hasNotesCustomSnap:              true,
		origSlideIdx:                    origIdx,
		hasOrigSlideIdx:                 hasOrigIdx,
		timingRels:                      append([]opcRel(nil), parsed.timingRels...),
		timingParts:                     pptxCloneRawParts(parsed.timingParts),
		controlsRels:                    append([]opcRel(nil), parsed.controlsRels...),
		controlsParts:                   pptxCloneRawParts(parsed.controlsParts),
		controlsSubRels:                 parsed.controlsSubRels,
		extLstXML:                       bytes.Clone(parsed.extLstXML),
		cSldExtLstXML:                   bytes.Clone(parsed.cSldExtLstXML),
		extRels:                         append([]opcRel(nil), parsed.extRels...),
		extParts:                        pptxCloneRawParts(parsed.extParts),
		creationID:                      parsed.creationID,
		rootNS:                          pptxCloneStringMap(parsed.rootNS),
		origAnimSnap:                    pptxAnimationsSignature(anims),
	}
	slModel.origSnap = pptxSlideFingerprint(slModel)
	slModel.hasOrigSnap = true
	return slModel, nil
}

// pptxEnsureSlideModel 线程安全懒构建并缓存指定已解析幻灯片的导出Slide模型
// 入参: parsed 已解析幻灯片缓存指针
// 返回: *Slide 缓存的Slide模型指针, error 备注或批注解析错误
func (p *pptxProvider) pptxEnsureSlideModel(parsed *pptxParsedSlide) (*Slide, error) {
	parsed.modelMu.Lock()
	if parsed.slideModel == nil {
		sl, err := p.pptxBuildSlideModel(parsed)
		if err != nil {
			parsed.modelMu.Unlock()
			return nil, err
		}
		parsed.slideModel = sl
	}
	sl := parsed.slideModel
	parsed.modelMu.Unlock()
	return sl, nil
}

// pptxLoadSlide 懒加载解析并缓存单张幻灯片及其完整的三层继承、主题覆盖、页眉页脚与备注结果
// 入参: index 0基幻灯片索引
// 返回: *pptxParsedSlide 缓存的幻灯片解析结果指针, error 越界或读取错误
func (p *pptxProvider) pptxLoadSlide(index int) (*pptxParsedSlide, error) {
	p.mu.RLock()
	if p.closed {
		p.mu.RUnlock()
		return nil, os.ErrClosed
	}
	if index >= 0 && index < len(p.slides) && p.slides[index] != nil {
		cached := p.slides[index]
		p.mu.RUnlock()
		return cached, nil
	}
	p.mu.RUnlock()
	parsed, err := p.pptxParseSlideUncached(context.Background(), index)
	if err != nil {
		return nil, err
	}
	p.mu.Lock()
	if p.closed || index < 0 || index >= len(p.slides) {
		p.mu.Unlock()
		return nil, os.ErrClosed
	}
	if p.slides[index] != nil {
		cached := p.slides[index]
		p.mu.Unlock()
		return cached, nil
	}
	p.slides[index] = parsed
	p.mu.Unlock()
	return parsed, nil
}

// pptxReadSlideUncached 携带上下文按需独立读取单张幻灯片而不向pptxProvider.slides永久驻留缓存
// 入参: ctx 取消上下文，nil采用Background, index 0基幻灯片索引
// 返回: *Slide 深拷贝后的单张幻灯片模型, error 取消、越界或解析错误
func (p *pptxProvider) pptxReadSlideUncached(ctx context.Context, index int) (*Slide, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	if index < 0 || index >= len(p.slidePaths) {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, index, len(p.slidePaths))
	}
	p.mu.RLock()
	if p.closed {
		p.mu.RUnlock()
		return nil, os.ErrClosed
	}
	var cached *pptxParsedSlide
	if index < len(p.slides) {
		cached = p.slides[index]
	}
	p.mu.RUnlock()
	if cached != nil {
		sl, err := p.pptxEnsureSlideModel(cached)
		if err != nil {
			return nil, err
		}
		timMaxD, timMaxN := p.pptxTimingCloneLimits()
		return pptxCloneSlidePtrWithTimingLimits(sl, timMaxD, timMaxN), nil
	}
	parsed, err := p.pptxParseSlideUncached(ctx, index)
	if err != nil {
		return nil, err
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	return p.pptxBuildSlideModel(parsed)
}

// pptxResolvePlaceholderChain 解析占位符继承链并按Master->Layout->Slide完整三级顺序执行字段级合并并追踪填充来源部件
// 入参: el 当前原始元素指针, master 所属母版数据, layout 所属版式数据, ts 生效主题样式集合
// 返回: *pptxRawElement 母版匹配占位符, *pptxRawElement 版式匹配占位符, string 有效占位符类型, dmlShapeProps 合并后的图形属性, pptxBodyProps 合并后的文本框属性, pptxStyleRef 合并后的主题样式引用, bool 是否显式声明effectLst, string 填充来源部件路径
func (p *pptxProvider) pptxResolvePlaceholderChain(el *pptxRawElement, master *pptxMaster, layout *pptxLayout, ts *pptxThemeStyle) (masterPH, layoutPH *pptxRawElement, effPHType string, sp dmlShapeProps, bp pptxBodyProps, styleRef pptxStyleRef, hasExplicitEffLst bool, fillPartPath string) {
	bp.wrap = true
	bp.fontScale = 1.0
	if el.hasPH {
		reqPHType := el.phType
		if reqPHType == "" {
			reqPHType = pptxInferHFTypeFromFields(el)
		}
		layoutTier := 99
		if layout != nil {
			layoutPH, layoutTier = pptxMatchPlaceholderTier(layout.placeholders, reqPHType, el.phIdx)
		}
		if master != nil {
			directMasterPH, directMasterTier := pptxMatchPlaceholderTier(master.placeholders, reqPHType, el.phIdx)
			if layoutPH != nil && directMasterPH != nil && layoutTier >= 3 && directMasterTier < layoutTier {
				layoutPH = nil
				masterPH = directMasterPH
			} else {
				matchType := reqPHType
				if matchType == "" && layoutPH != nil {
					matchType = layoutPH.phType
				}
				matchIdx := el.phIdx
				if matchIdx == "" && layoutPH != nil {
					matchIdx = layoutPH.phIdx
				}
				masterPH, _ = pptxMatchPlaceholderTier(master.placeholders, matchType, matchIdx)
			}
		}
	}
	effPHType = el.phType
	if effPHType == "" && layoutPH != nil {
		effPHType = layoutPH.phType
	}
	if effPHType == "" && masterPH != nil {
		effPHType = masterPH.phType
	}
	if el.hasPH && effPHType == "" {
		effPHType = "obj"
	}
	var curXF pptxTransformSpec
	if !el.hasPH && ts != nil {
		var od pptxObjDefault
		if el.isTextBox && ts.txDef.present {
			od = ts.txDef
		} else if el.isCxn && ts.lnDef.present {
			od = ts.lnDef
		} else if el.kind == "shape" && ts.spDef.present {
			od = ts.spDef
		}
		if od.present {
			if od.shapeProps.Fill.Kind != dmlFillInherit {
				if ts.objDefPartPath != "" {
					fillPartPath = ts.objDefPartPath
				} else {
					fillPartPath = ts.partPath
				}
			}
			sp, curXF = pptxMergeShapeProps(sp, curXF, od.shapeProps, od.xfrm, od.hasEffLst)
			bp = pptxMergeBodyProps(bp, od.bodyProps)
			styleRef = pptxMergeStyleRef(styleRef, od.styleRef)
		}
	}
	if masterPH != nil {
		if masterPH.shapeProps.Fill.Kind != dmlFillInherit {
			fillPartPath = masterPH.partPath
		}
		sp, curXF = pptxMergeShapeProps(sp, curXF, masterPH.shapeProps, masterPH.xfrm, masterPH.hasEffectLst)
		bp = pptxMergeBodyProps(bp, masterPH.bodyProps)
		styleRef = pptxMergeStyleRef(styleRef, masterPH.styleRef)
		if masterPH.hasEffectLst {
			hasExplicitEffLst = true
		}
	}
	if layoutPH != nil {
		if layoutPH.shapeProps.Fill.Kind != dmlFillInherit {
			fillPartPath = layoutPH.partPath
		}
		sp, curXF = pptxMergeShapeProps(sp, curXF, layoutPH.shapeProps, layoutPH.xfrm, layoutPH.hasEffectLst)
		bp = pptxMergeBodyProps(bp, layoutPH.bodyProps)
		styleRef = pptxMergeStyleRef(styleRef, layoutPH.styleRef)
		if layoutPH.hasEffectLst {
			hasExplicitEffLst = true
		}
		if layoutPH.styleRef.hasFill && layoutPH.styleRef.fillIdx == 0 && layoutPH.shapeProps.Fill.Kind == dmlFillInherit {
			sp.Fill = dmlFill{Kind: dmlFillNone}
			fillPartPath = ""
		}
		if layoutPH.styleRef.hasLine && layoutPH.styleRef.lineIdx == 0 && !layoutPH.shapeProps.Stroke.HasLine {
			sp.Stroke = dmlStroke{HasLine: true, NoFill: true}
		}
		if layoutPH.styleRef.hasEffect && layoutPH.styleRef.effectIdx == 0 && !layoutPH.hasEffectLst && !pptxHasDMLEffects(layoutPH.shapeProps.Effects) {
			sp.Effects = dmlEffects{}
			hasExplicitEffLst = true
		}
	}
	if el.shapeProps.Fill.Kind != dmlFillInherit {
		fillPartPath = el.partPath
	}
	sp, curXF = pptxMergeShapeProps(sp, curXF, el.shapeProps, el.xfrm, el.hasEffectLst)
	bp = pptxMergeBodyProps(bp, el.bodyProps)
	styleRef = pptxMergeStyleRef(styleRef, el.styleRef)
	if el.hasEffectLst {
		hasExplicitEffLst = true
	}
	if el.styleRef.hasFill && el.styleRef.fillIdx == 0 && el.shapeProps.Fill.Kind == dmlFillInherit {
		sp.Fill = dmlFill{Kind: dmlFillNone}
		fillPartPath = ""
	}
	if el.styleRef.hasLine && el.styleRef.lineIdx == 0 && !el.shapeProps.Stroke.HasLine {
		sp.Stroke = dmlStroke{HasLine: true, NoFill: true}
	}
	if el.styleRef.hasEffect && el.styleRef.effectIdx == 0 && !el.hasEffectLst && !pptxHasDMLEffects(el.shapeProps.Effects) {
		sp.Effects = dmlEffects{}
		hasExplicitEffLst = true
	}
	return masterPH, layoutPH, effPHType, sp, bp, styleRef, hasExplicitEffLst, fillPartPath
}

// pptxResolveOLEElement 解析OLE嵌入式对象的内嵌pic预览图或旧版VML回退图形
// 入参: slideIdx 0基幻灯片索引, el 原始OLE元素指针, sp 合并后的图形属性, effPHType 有效占位符类型, elemLink 元素级超链接URI, ts 生效主题样式集合, clrMap 颜色映射表, errOut 首条致命读取错误回传指针
// 返回: *pptxResolvedElement 可渲染的OLE解析元素
func (p *pptxProvider) pptxResolveOLEElement(slideIdx int, el *pptxRawElement, sp dmlShapeProps, effPHType, elemLink string, ts *pptxThemeStyle, clrMap map[string]string, errOut *error) *pptxResolvedElement {
	xf := sp.Transform
	bounds := gfxgo.RectXYWH(xf.X, xf.Y, xf.W, xf.H)
	name := el.name
	if name == "" && el.oleObj != nil {
		name = el.oleObj.name
	}
	rawRels := p.pptxCollectRawRels(el.partPath, el.rawGraphicXML)
	rawParts, rpErr := p.pptxCollectRawParts(el.partPath, rawRels)
	if rpErr != nil && errOut != nil && *errOut == nil {
		*errOut = rpErr
	}
	res := &pptxResolvedElement{
		shapeProps: sp,
		hasShape:   true,
		partPath:   el.partPath,
		theme:      ts,
		clrMap:     clrMap,
		model: SlideElement{
			ShapeID:          pptxParseShapeID(el.shapeID),
			Kind:             "ole",
			Name:             name,
			Alt:              el.altText,
			Hidden:           el.hidden,
			Placeholder:      effPHType,
			PlaceholderIndex: el.phIdx,
			Bounds:           bounds,
			Rotation:         xf.Rot,
			FlipH:            xf.FlipH,
			FlipV:            xf.FlipV,
			LinkURI:          elemLink,
			RawGraphicXML:    bytes.Clone(el.rawGraphicXML),
			rawRels:          rawRels,
			rawParts:         rawParts,
			srcPartPath:      el.partPath,
		},
	}
	if el.oleObj != nil && el.oleObj.pic != nil {
		pic := el.oleObj.pic
		var imgData []byte
		var imgFmt string
		var svgData []byte
		var fbData []byte
		var fbFmt string
		var ok bool
		if pic.svgBlipRID != "" {
			sd, sfmt, sok, serr := p.pptxResolveImagePartChecked(el.partPath, pic.svgBlipRID)
			if serr != nil && errOut != nil && *errOut == nil {
				*errOut = serr
			}
			if sok && len(sd) > 0 {
				svgData = sd
				imgData = sd
				imgFmt = sfmt
				ok = true
			}
		}
		if pic.blipRID != "" && pic.blipRID != pic.svgBlipRID {
			bd, bfmt, bok, berr := p.pptxResolveImagePartChecked(el.partPath, pic.blipRID)
			if berr != nil && errOut != nil && *errOut == nil {
				*errOut = berr
			}
			if bok && len(bd) > 0 {
				if !ok {
					imgData = bd
					imgFmt = bfmt
					ok = true
				} else if !strings.EqualFold(bfmt, "svg") {
					fbData = bd
					fbFmt = bfmt
				}
			}
		}
		if ok && len(imgData) > 0 {
			res.model.ImageData = imgData
			res.model.ImageFormat = imgFmt
			res.model.SVGData = svgData
			res.model.FallbackImageData = fbData
			res.model.FallbackImageFormat = fbFmt
			res.model.Crop = dmlSrcRectToCrop(pic.srcRect)
			if pic.shapeProps.PresetGeom != "" {
				res.model.PresetGeometry = pic.shapeProps.PresetGeom
			}
			if pic.xfrm.hasOff || pic.xfrm.hasExt {
				pxf := pptxMergeTransform(pptxTransformSpec{xf: xf, hasOff: true, hasExt: true}, pic.xfrm).xf
				res.shapeProps.Transform = pxf
				res.model.Bounds = gfxgo.RectXYWH(pxf.X, pxf.Y, pxf.W, pxf.H)
			}
			return res
		}
	}
	if el.oleObj != nil && el.oleObj.spid != "" {
		vmlRels, err := p.pkg.relsByType(el.partPath, relTypeVMLDrawing)
		if err == nil {
			for _, vr := range vmlRels {
				vmlPart := p.pkg.resolveTarget(el.partPath, vr.Target)
				vmlBytes, rerr := p.pkg.readXMLPartMCE(vmlPart)
				if rerr != nil || len(vmlBytes) == 0 {
					continue
				}
				node := parseVMLDocument(vmlBytes)
				if node == nil {
					continue
				}
				var matched []vmlShape
				for _, sh := range node.Shapes {
					if sh.ID == el.oleObj.spid {
						cp := sh
						cp.Style.HasLeft = true
						cp.Style.Left = 0
						cp.Style.HasTop = true
						cp.Style.Top = 0
						cp.Style.HasMarginLeft = false
						cp.Style.HasMarginTop = false
						if xf.W > 0 {
							cp.Style.HasWidth = true
							cp.Style.Width = xf.W
						}
						if xf.H > 0 {
							cp.Style.HasHeight = true
							cp.Style.Height = xf.H
						}
						matched = append(matched, cp)
					}
				}
				if len(matched) > 0 {
					res.vmlShapes = matched
					res.vmlPartPath = vmlPart
					vCtx := vmlRenderContext{
						pageW: xf.W,
						pageH: xf.H,
						resolveRel: func(rid string) (string, []byte, string) {
							data, fmtName, ok := p.pptxResolveImagePart(vmlPart, rid)
							if !ok {
								return "", nil, ""
							}
							target, _ := p.pkg.resolveRel(vmlPart, rid)
							return target, data, fmtName
						},
					}
					if vElems, _ := renderVMLShapesToScene(matched, vCtx); len(vElems) > 0 {
						res.model.oleFallbackElems = vElems
					}
					break
				}
			}
		}
	}
	_ = slideIdx
	return res
}

// pptxResolveElementWithErr 完成单个原始元素解析并将致命I/O、CRC、限额及严格模式错误回传至errOut
// 入参: slideIdx 0基幻灯片索引, el 原始元素指针, master 所属母版数据, layout 所属版式数据, ts 生效主题样式集合, clrMap 颜色映射表, timingMedia 幻灯片时间轴媒体播放配置映射, errOut 首个致命错误回传指针
// 返回: *pptxResolvedElement 可渲染的已解析元素，超深或无效时返回nil
func (p *pptxProvider) pptxResolveElementWithErr(slideIdx int, el *pptxRawElement, master *pptxMaster, layout *pptxLayout, ts *pptxThemeStyle, clrMap map[string]string, timingMedia map[string]pptxMediaTiming, errOut *error) *pptxResolvedElement {
	return p.pptxResolveElementDepth(slideIdx, el, master, layout, ts, clrMap, timingMedia, 0, errOut)
}

// pptxResolveElementDepth 带递归深度保护解析单个原始元素及组合子树
// 入参: slideIdx 0基幻灯片索引, el 原始元素指针, master 所属母版数据, layout 所属版式数据, ts 生效主题样式集合, clrMap 颜色映射表, timingMedia 幻灯片时间轴媒体播放配置映射, depth 当前组合递归深度, errOut 首条致命读取错误回传指针
// 返回: *pptxResolvedElement 可渲染的已解析元素，超深或无效时返回nil
func (p *pptxProvider) pptxResolveElementDepth(slideIdx int, el *pptxRawElement, master *pptxMaster, layout *pptxLayout, ts *pptxThemeStyle, clrMap map[string]string, timingMedia map[string]pptxMediaTiming, depth int, errOut *error) *pptxResolvedElement {
	if el == nil {
		return nil
	}
	maxGroupDepth := resolveOPCDepthLimit(p.pkg, pptxMaxGroupDepth)
	if maxGroupDepth > 0 && depth >= maxGroupDepth {
		if p.pkg != nil {
			p.pkg.warn("parse", "pptxGroupDepthLimit", el.partPath, fmt.Sprintf("pptx group nesting depth %d reached limit %d", depth, maxGroupDepth))
		}
		return nil
	}
	recordErr := func(err error) {
		if err != nil && errOut != nil && *errOut == nil {
			*errOut = err
		}
	}
	var th *themeData
	if ts != nil {
		th = ts.theme
	}
	shapeID := pptxParseShapeID(el.shapeID)
	var clickAct *SlideAction
	elemLink := ""
	if el.clickAction.present {
		clickAct, elemLink = pptxResolveRawAction(p.pkg, el.partPath, el.clickAction)
	} else if el.linkRID != "" {
		if target, ok := p.pkg.resolveRel(el.partPath, el.linkRID); ok {
			elemLink = target
		}
	}
	var hoverAct *SlideAction
	if el.hoverAction.present {
		hoverAct, _ = pptxResolveRawAction(p.pkg, el.partPath, el.hoverAction)
	}
	switch el.kind {
	case "group":
		xf := el.shapeProps.Transform
		var effPtr *SceneEffects
		if pptxHasDMLEffects(el.shapeProps.Effects) {
			effPtr = dmlEffectsToSceneEffects(el.shapeProps.Effects, th, clrMap, nil)
		}
		var grpFillPtr *ScenePaint
		grpLocal := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
		if el.shapeProps.Fill.Kind == dmlFillBlip {
			if fp, _, _, _, ok := p.pptxResolveBlipPaint(el.shapeProps.Fill, el.partPath, grpLocal, th, clrMap, nil); ok {
				grpFillPtr = &fp
			}
		} else if el.shapeProps.Fill.Kind != dmlFillInherit && el.shapeProps.Fill.Kind != dmlFillNone && el.shapeProps.Fill.Kind != dmlFillGroup {
			fp := pptxFillToScenePaint(el.shapeProps.Fill, el.gradFlip, grpLocal, th, clrMap, nil)
			if fp.Kind != ScenePaintNone {
				grpFillPtr = &fp
			}
		}
		var chBoundsPtr *gfxgo.Rect
		if xf.HasChOff {
			chw, chh := xf.ChW, xf.ChH
			if chw <= 0 {
				chw = xf.W
			}
			if chh <= 0 {
				chh = xf.H
			}
			cb := gfxgo.RectXYWH(xf.ChX, xf.ChY, chw, chh)
			chBoundsPtr = &cb
		}
		var grpRawRels []opcRel
		var grpRawParts map[string]OPCPart
		if len(el.rawGraphicXML) > 0 || len(el.extLstXML) > 0 {
			var combined []byte
			combined = append(combined, el.rawGraphicXML...)
			combined = append(combined, el.extLstXML...)
			grpRawRels = p.pptxCollectRawRels(el.partPath, combined)
			var rpErr error
			grpRawParts, rpErr = p.pptxCollectRawParts(el.partPath, grpRawRels)
			recordErr(rpErr)
		}
		res := &pptxResolvedElement{
			groupXfrm:    xf,
			shapeProps:   el.shapeProps,
			gradFlip:     el.gradFlip,
			partPath:     el.partPath,
			fillPartPath: el.partPath,
			theme:        ts,
			clrMap:       clrMap,
			model: SlideElement{
				ShapeID:          shapeID,
				Kind:             "group",
				Name:             el.name,
				Alt:              el.altText,
				Hidden:           el.hidden,
				Bounds:           gfxgo.RectXYWH(xf.X, xf.Y, xf.W, xf.H),
				GroupChildBounds: chBoundsPtr,
				Rotation:         xf.Rot,
				FlipH:            xf.FlipH,
				FlipV:            xf.FlipV,
				Fill:             grpFillPtr,
				Effects:          effPtr,
				Scene3D:          dmlScene3DToPublic(el.shapeProps.Scene3D),
				Shape3D:          dmlShape3DToPublic(el.shapeProps.Shape3D, th, clrMap),
				LinkURI:          elemLink,
				Action:           clickAct,
				HoverAction:      hoverAct,
				RawGraphicXML:    bytes.Clone(el.rawGraphicXML),
				extLstXML:        bytes.Clone(el.extLstXML),
				rawRels:          grpRawRels,
				rawParts:         grpRawParts,
				srcPartPath:      el.partPath,
				gradFlip:         el.gradFlip,
			},
		}
		for _, ch := range el.children {
			if rc := p.pptxResolveElementDepth(slideIdx, ch, master, layout, ts, clrMap, timingMedia, depth+1, errOut); rc != nil {
				res.children = append(res.children, rc)
				res.model.Children = append(res.model.Children, rc.model)
			}
		}
		return res
	case "image":
		_, _, effPHType, sp, _, styleRef, hasExplicitEffLst, _ := p.pptxResolvePlaceholderChain(el, master, layout, ts)
		sp = pptxApplyStyleRef(sp, styleRef, hasExplicitEffLst, ts, clrMap)
		xf := sp.Transform
		var imgData []byte
		var imgFmt string
		var svgData []byte
		var fbData []byte
		var fbFmt string
		var ok bool
		if el.svgBlipRID != "" {
			sd, sfmt, sok, ierr := p.pptxResolveImagePartChecked(el.partPath, el.svgBlipRID)
			recordErr(ierr)
			if sok && len(sd) > 0 {
				svgData = sd
				imgData = sd
				imgFmt = sfmt
				ok = true
			}
		}
		if el.blipRID != "" && el.blipRID != el.svgBlipRID {
			bd, bfmt, bok, ierr := p.pptxResolveImagePartChecked(el.partPath, el.blipRID)
			recordErr(ierr)
			if bok && len(bd) > 0 {
				if !ok {
					imgData = bd
					imgFmt = bfmt
					ok = true
				} else if !strings.EqualFold(bfmt, "svg") {
					fbData = bd
					fbFmt = bfmt
				}
			}
		}
		crop := dmlSrcRectToCrop(el.srcRect)
		fillRect := dmlSrcRectToCrop(el.blipFill.FillRect)
		bounds := gfxgo.RectXYWH(xf.X, xf.Y, xf.W, xf.H)
		localBounds := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
		var bgFillPtr *ScenePaint
		if sp.Fill.Kind != dmlFillInherit && sp.Fill.Kind != dmlFillNone && sp.Fill.Kind != dmlFillGroup {
			fp := pptxFillToScenePaint(sp.Fill, el.gradFlip, localBounds, th, clrMap, nil)
			if fp.Kind != ScenePaintNone {
				bgFillPtr = &fp
			}
		}
		stroke := dmlStrokeToSceneStroke(sp.Stroke, localBounds, th, clrMap, nil)
		effects := dmlEffectsToSceneEffects(sp.Effects, th, clrMap, nil)
		imgEff := dmlBlipEffectsToSceneImageEffects(el.blipFill, th, clrMap, nil)
		var custPath *gfxgo.Path
		if sp.CustomGeom != nil && xf.W > 0 && xf.H > 0 {
			cp := buildCustomGeometry(*sp.CustomGeom, xf.W, xf.H)
			if !cp.Empty() {
				custPath = &cp
			}
		}
		kind := "image"
		var mediaPtr *SlideMedia
		if el.mediaKind != "" || el.mediaRID != "" || el.mediaP14RID != "" {
			var mData []byte
			var mFmt string
			var extURI string
			tryResolveMedia := func(rid string) {
				if rid == "" || p.pkg == nil {
					return
				}
				if rels, rerr := p.pkg.partRelsList(el.partPath); rerr == nil {
					for _, r := range rels {
						if r.ID == rid && strings.EqualFold(r.TargetMode, "External") && r.Target != "" {
							if extURI == "" {
								extURI = r.Target
							}
							return
						}
					}
				}
				if len(mData) == 0 {
					if target, mok := p.pkg.resolveRel(el.partPath, rid); mok && target != "" {
						if strings.Contains(target, "://") {
							if extURI == "" {
								extURI = target
							}
							return
						}
						raw, rerr := p.pkg.readPart(target)
						if pptxIsFatalPartErr(rerr, p.strict) {
							recordErr(rerr)
							return
						}
						if rerr == nil && len(raw) > 0 {
							mData = raw
							mFmt = strings.ToLower(strings.TrimPrefix(path.Ext(target), "."))
						} else if extURI == "" {
							extURI = target
						}
					}
				}
			}
			tryResolveMedia(el.mediaP14RID)
			tryResolveMedia(el.mediaRID)
			mKind := el.mediaKind
			if mKind == "" {
				mKind = "video"
			}
			tm := timingMedia[el.shapeID]
			vol := 0.0
			if tm.hasVolume {
				vol = tm.volume
			}
			var captions []SlideMediaCaption
			if len(el.mediaCaptions) > 0 && p.pkg != nil {
				captions = make([]SlideMediaCaption, 0, len(el.mediaCaptions))
				for _, rc := range el.mediaCaptions {
					if target, cok := p.pkg.resolveRel(el.partPath, rc.rid); cok && target != "" {
						extLow := strings.ToLower(path.Ext(target))
						var cdata []byte
						var cerr error
						if extLow == ".xml" || extLow == ".ttml" || extLow == ".dfxp" || strings.EqualFold(strings.TrimSpace(rc.format), "ttml") {
							cdata, cerr = p.pkg.readXMLPartMCE(target)
						} else {
							cdata, cerr = p.pkg.readPart(target)
						}
						if pptxIsFatalPartErr(cerr, p.strict) {
							recordErr(cerr)
							continue
						}
						if cerr == nil && len(cdata) > 0 {
							cfmt := strings.ToLower(strings.TrimSpace(rc.format))
							if cfmt == "" {
								cfmt = strings.ToLower(strings.TrimPrefix(path.Ext(target), "."))
							}
							if cfmt == "" {
								if bytes.Contains(bytes.ToLower(cdata), []byte("<tt")) {
									cfmt = "ttml"
								} else {
									cfmt = "vtt"
								}
							}
							captions = append(captions, SlideMediaCaption{
								Label:  rc.label,
								Lang:   rc.lang,
								Format: cfmt,
								Data:   cdata,
							})
						}
					}
				}
			}
			var bookmarks []SlideMediaBookmark
			if len(el.mediaBookmarks) > 0 {
				bookmarks = append([]SlideMediaBookmark(nil), el.mediaBookmarks...)
			}
			var endConds []SlideTimeCond
			if len(tm.endConds) > 0 {
				endConds = append([]SlideTimeCond(nil), tm.endConds...)
			}
			kind = "media"
			mediaPtr = &SlideMedia{
				Kind:             mKind,
				Data:             mData,
				Format:           mFmt,
				ExternalURI:      extURI,
				PosterData:       imgData,
				PosterFormat:     imgFmt,
				AutoPlay:         tm.autoPlay,
				Loop:             tm.loop,
				Volume:           vol,
				TrimStartMs:      el.mediaTrimSt,
				TrimEndMs:        el.mediaTrimEnd,
				FadeInMs:         el.mediaFadeIn,
				FadeOutMs:        el.mediaFadeOut,
				PlayAcrossSlides: tm.playAcrossSlides,
				HideDuringShow:   tm.hideDuringShow,
				FullScreen:       tm.fullScreen,
				Bookmarks:        bookmarks,
				Captions:         captions,
				EndConds:         endConds,
			}
		}
		var picRawRels []opcRel
		var picRawParts map[string]OPCPart
		if len(el.rawGraphicXML) > 0 || len(el.extLstXML) > 0 {
			var combined []byte
			combined = append(combined, el.rawGraphicXML...)
			combined = append(combined, el.extLstXML...)
			picRawRels = p.pptxCollectRawRels(el.partPath, combined)
			var rpErr error
			picRawParts, rpErr = p.pptxCollectRawParts(el.partPath, picRawRels)
			recordErr(rpErr)
		}
		return &pptxResolvedElement{
			shapeProps: sp,
			hasShape:   true,
			partPath:   el.partPath,
			theme:      ts,
			clrMap:     clrMap,
			model: SlideElement{
				ShapeID:             shapeID,
				Kind:                kind,
				Name:                el.name,
				Alt:                 el.altText,
				Hidden:              el.hidden,
				Placeholder:         effPHType,
				PlaceholderIndex:    el.phIdx,
				Bounds:              bounds,
				Rotation:            xf.Rot,
				FlipH:               xf.FlipH,
				FlipV:               xf.FlipV,
				Fill:                bgFillPtr,
				Stroke:              stroke,
				Effects:             effects,
				Scene3D:             dmlScene3DToPublic(sp.Scene3D),
				Shape3D:             dmlShape3DToPublic(sp.Shape3D, th, clrMap),
				PresetGeometry:      sp.PresetGeom,
				AdjustValues:        sp.AdjustValues,
				CustomPath:          custPath,
				CustomGeometry:      pptxCustomGeometryToPublic(sp.CustomGeom),
				LinkURI:             elemLink,
				Action:              clickAct,
				HoverAction:         hoverAct,
				ImageData:           imgData,
				ImageFormat:         imgFmt,
				SVGData:             svgData,
				FallbackImageData:   fbData,
				FallbackImageFormat: fbFmt,
				ImageEffects:        imgEff,
				ImageTile:           el.blipFill.Tile,
				ImageTileScaleX:     el.blipFill.TileSpec.SX,
				ImageTileScaleY:     el.blipFill.TileSpec.SY,
				ImageTileOffsetX:    el.blipFill.TileSpec.TX,
				ImageTileOffsetY:    el.blipFill.TileSpec.TY,
				ImageTileFlip:       el.blipFill.TileSpec.Flip,
				ImageTileAlign:      el.blipFill.TileSpec.Align,
				ImageFillRect:       fillRect,
				Crop:                crop,
				Media:               mediaPtr,
				RawGraphicXML:       bytes.Clone(el.rawGraphicXML),
				extLstXML:           bytes.Clone(el.extLstXML),
				rawRels:             picRawRels,
				rawParts:            picRawParts,
				srcPartPath:         el.partPath,
			},
		}
	case "table":
		masterPH, layoutPH, effPHType, sp, _, _, _, _ := p.pptxResolvePlaceholderChain(el, master, layout, ts)
		xf := sp.Transform
		bounds := gfxgo.RectXYWH(xf.X, xf.Y, xf.W, xf.H)
		tbl := p.pptxResolveTable(slideIdx, el.partPath, el.table, bounds, ts, clrMap, master, masterPH, layoutPH, el)
		return &pptxResolvedElement{
			shapeProps: sp,
			partPath:   el.partPath,
			theme:      ts,
			clrMap:     clrMap,
			model: SlideElement{
				ShapeID:          shapeID,
				Kind:             "table",
				Name:             el.name,
				Alt:              el.altText,
				Hidden:           el.hidden,
				Placeholder:      effPHType,
				PlaceholderIndex: el.phIdx,
				Bounds:           bounds,
				Rotation:         xf.Rot,
				FlipH:            xf.FlipH,
				FlipV:            xf.FlipV,
				LinkURI:          elemLink,
				Action:           clickAct,
				HoverAction:      hoverAct,
				Table:            tbl,
			},
		}
	case "chart":
		_, _, effPHType, sp, _, _, _, _ := p.pptxResolvePlaceholderChain(el, master, layout, ts)
		xf := sp.Transform
		bounds := gfxgo.RectXYWH(xf.X, xf.Y, xf.W, xf.H)
		chartPart := ""
		var pubChart *Chart
		if el.chartRID != "" {
			if target, ok := p.pkg.resolveRel(el.partPath, el.chartRID); ok {
				chartPart = target
				if chartPart != "" {
					rawChart, rerr := p.pkg.readXMLPartMCE(chartPart)
					if pptxIsFatalPartErr(rerr, p.strict) {
						recordErr(rerr)
					} else if rerr == nil && len(rawChart) > 0 {
						if verr := pptxValidateXMLWellFormed(rawChart, chartPart); verr != nil {
							recordErr(verr)
						} else if pc, perr := parsePublicChartXMLWithThemeAndPkg(rawChart, pptxThemeWithClrMap(th, clrMap), p.pkg, chartPart); perr == nil {
							if stylePath := pptxFindRelBySuffix(p.pkg, chartPart, pptxRelTypeChartStyle, "/chartStyle"); stylePath != "" {
								sd, serr := p.pkg.readXMLPartMCE(stylePath)
								if pptxIsFatalPartErr(serr, p.strict) {
									recordErr(serr)
								} else if serr == nil && len(sd) > 0 {
									pc.StyleXML = sd
								}
							}
							if clrPath := pptxFindRelBySuffix(p.pkg, chartPart, pptxRelTypeChartColorStyle, "/chartColorStyle"); clrPath != "" {
								cd, cerr := p.pkg.readXMLPartMCE(clrPath)
								if pptxIsFatalPartErr(cerr, p.strict) {
									recordErr(cerr)
								} else if cerr == nil && len(cd) > 0 {
									pc.ColorStyleXML = cd
								}
							}
							if embPath := pptxFindRelBySuffix(p.pkg, chartPart, pptxRelTypePackage, "/package"); embPath != "" {
								ed, eerr := p.pkg.readPart(embPath)
								if pptxIsFatalPartErr(eerr, p.strict) {
									recordErr(eerr)
								} else if eerr == nil && len(ed) > 0 {
									pc.ExternalWorkbook = bytes.Clone(ed)
								}
							}
							pubChart = pc
						} else if p.strict || errors.Is(perr, ErrUnsupportedFormat) || errors.Is(perr, ErrLimitExceeded) {
							recordErr(perr)
						}
					}
				}
			} else if p.strict {
				recordErr(fmt.Errorf("missing chart relationship %q in %q", el.chartRID, el.partPath))
			}
		}
		var chartEff *SceneEffects
		if pptxHasDMLEffects(sp.Effects) {
			chartEff = dmlEffectsToSceneEffects(sp.Effects, th, clrMap, nil)
		}
		return &pptxResolvedElement{
			shapeProps: sp,
			partPath:   el.partPath,
			theme:      ts,
			clrMap:     clrMap,
			chartPart:  chartPart,
			model: SlideElement{
				ShapeID:          shapeID,
				Kind:             "chart",
				Name:             el.name,
				Alt:              el.altText,
				Hidden:           el.hidden,
				Placeholder:      effPHType,
				PlaceholderIndex: el.phIdx,
				Bounds:           bounds,
				Rotation:         xf.Rot,
				FlipH:            xf.FlipH,
				FlipV:            xf.FlipV,
				Effects:          chartEff,
				LinkURI:          elemLink,
				Action:           clickAct,
				HoverAction:      hoverAct,
				Chart:            pubChart,
			},
		}
	case "smartart":
		_, _, effPHType, sp, _, _, _, _ := p.pptxResolvePlaceholderChain(el, master, layout, ts)
		xf := sp.Transform
		bounds := gfxgo.RectXYWH(xf.X, xf.Y, xf.W, xf.H)
		saParts, saErr := extractSmartArtPartsChecked(p.pkg, el.partPath, el.diagramRelIDs)
		if saErr != nil && pptxIsFatalPartErr(saErr, p.strict) {
			recordErr(saErr)
		}
		rawRels := p.pptxCollectRawRels(el.partPath, el.rawGraphicXML)
		var saEff *SceneEffects
		if pptxHasDMLEffects(sp.Effects) {
			saEff = dmlEffectsToSceneEffects(sp.Effects, th, clrMap, nil)
		}
		return &pptxResolvedElement{
			shapeProps:    sp,
			partPath:      el.partPath,
			theme:         ts,
			clrMap:        clrMap,
			diagramRelIDs: el.diagramRelIDs,
			model: SlideElement{
				ShapeID:          shapeID,
				Kind:             "smartart",
				Name:             el.name,
				Alt:              el.altText,
				Hidden:           el.hidden,
				Placeholder:      effPHType,
				PlaceholderIndex: el.phIdx,
				Bounds:           bounds,
				Rotation:         xf.Rot,
				FlipH:            xf.FlipH,
				FlipV:            xf.FlipV,
				Effects:          saEff,
				LinkURI:          elemLink,
				Action:           clickAct,
				HoverAction:      hoverAct,
				SmartArt:         saParts,
				RawGraphicXML:    bytes.Clone(el.rawGraphicXML),
				rawRels:          rawRels,
				srcPartPath:      el.partPath,
			},
		}
	case "ole":
		_, _, effPHType, sp, _, _, _, _ := p.pptxResolvePlaceholderChain(el, master, layout, ts)
		oleRes := p.pptxResolveOLEElement(slideIdx, el, sp, effPHType, elemLink, ts, clrMap, errOut)
		if oleRes != nil {
			oleRes.model.Action = clickAct
			oleRes.model.HoverAction = hoverAct
		}
		return oleRes
	case "graphicFrame":
		_, _, effPHType, sp, _, _, _, _ := p.pptxResolvePlaceholderChain(el, master, layout, ts)
		xf := sp.Transform
		bounds := gfxgo.RectXYWH(xf.X, xf.Y, xf.W, xf.H)
		rawRels := p.pptxCollectRawRels(el.partPath, el.rawGraphicXML)
		rawParts, rpErr := p.pptxCollectRawParts(el.partPath, rawRels)
		recordErr(rpErr)
		return &pptxResolvedElement{
			shapeProps: sp,
			partPath:   el.partPath,
			theme:      ts,
			clrMap:     clrMap,
			model: SlideElement{
				ShapeID:          shapeID,
				Kind:             "graphicFrame",
				Name:             el.name,
				Alt:              el.altText,
				Hidden:           el.hidden,
				Placeholder:      effPHType,
				PlaceholderIndex: el.phIdx,
				Bounds:           bounds,
				Rotation:         xf.Rot,
				FlipH:            xf.FlipH,
				FlipV:            xf.FlipV,
				LinkURI:          elemLink,
				Action:           clickAct,
				HoverAction:      hoverAct,
				RawGraphicXML:    bytes.Clone(el.rawGraphicXML),
				rawRels:          rawRels,
				rawParts:         rawParts,
				srcPartPath:      el.partPath,
			},
		}
	default:
		masterPH, layoutPH, effPHType, sp, bp, styleRef, hasExplicitEffLst, fillPart := p.pptxResolvePlaceholderChain(el, master, layout, ts)
		sp, fillPart = pptxApplyStyleRefWithFillPart(sp, styleRef, hasExplicitEffLst, ts, clrMap, fillPart)
		xf := sp.Transform
		bounds := gfxgo.RectXYWH(xf.X, xf.Y, xf.W, xf.H)
		localBounds := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
		var fillPtr *ScenePaint
		useGrpFill := sp.Fill.Kind == dmlFillGroup
		if sp.Fill.Kind == dmlFillBlip {
			blipPart := fillPart
			if blipPart == "" {
				blipPart = el.partPath
			}
			if fp, _, _, _, ok := p.pptxResolveBlipPaint(sp.Fill, blipPart, localBounds, th, clrMap, nil); ok {
				fillPtr = &fp
			}
		} else if !useGrpFill && sp.Fill.Kind != dmlFillInherit && sp.Fill.Kind != dmlFillNone {
			fp := pptxFillToScenePaint(sp.Fill, el.gradFlip, localBounds, th, clrMap, nil)
			if fp.Kind != ScenePaintNone {
				fillPtr = &fp
			}
		}
		strokePtr := dmlStrokeToSceneStroke(sp.Stroke, localBounds, th, clrMap, nil)
		effectsPtr := dmlEffectsToSceneEffects(sp.Effects, th, clrMap, nil)
		var custPath *gfxgo.Path
		if sp.CustomGeom != nil && xf.W > 0 && xf.H > 0 {
			cp := buildCustomGeometry(*sp.CustomGeom, xf.W, xf.H)
			if !cp.Empty() {
				custPath = &cp
			}
		}
		padTop := pptxDefaultInsetTB
		if bp.hasTop {
			padTop = bp.padTop
		}
		padRight := pptxDefaultInsetLR
		if bp.hasRight {
			padRight = bp.padRight
		}
		padBottom := pptxDefaultInsetTB
		if bp.hasBottom {
			padBottom = bp.padBottom
		}
		padLeft := pptxDefaultInsetLR
		if bp.hasLeft {
			padLeft = bp.padLeft
		}
		vAlign := bp.vAlign
		if vAlign == "" {
			vAlign = "top"
		}
		var wrapPtr *bool
		if bp.hasWrap {
			w := bp.wrap
			wrapPtr = &w
		}
		fontScale := 1.0
		if bp.hasFontScale && bp.fontScale > 0 {
			fontScale = bp.fontScale
		}
		listChain := pptxBuildListStyleChain(p.defaultTxStyle, ts, master, masterPH, layoutPH, el, styleRef)
		slideNum := p.pptxSlideNumber(slideIdx)
		hfTexts := pptxExtractHFTextMap(master, layout)
		paras := pptxResolveParagraphs(p.pkg, el.partPath, slideNum, el.paras, listChain, styleRef, effPHType, ts, clrMap, nil, hfTexts)
		kind := "shape"
		if el.isTextBox || (fillPtr == nil && strokePtr == nil && sp.CustomGeom == nil && (sp.PresetGeom == "" || sp.PresetGeom == "rect") && (el.hasTxBody || len(paras) > 0)) {
			kind = "textbox"
		}
		var spcFirstLastPtr *bool
		if bp.hasSpcFirstLast {
			v := bp.spcFirstLast
			spcFirstLastPtr = &v
		}
		var flatZPtr *float64
		if bp.hasFlatTx {
			z := bp.flatTxZ
			flatZPtr = &z
		}
		var spRawRels []opcRel
		var spRawParts map[string]OPCPart
		if len(el.rawGraphicXML) > 0 || len(el.extLstXML) > 0 {
			var combined []byte
			combined = append(combined, el.rawGraphicXML...)
			combined = append(combined, el.extLstXML...)
			spRawRels = p.pptxCollectRawRels(el.partPath, combined)
			var rpErr error
			spRawParts, rpErr = p.pptxCollectRawParts(el.partPath, spRawRels)
			recordErr(rpErr)
		}
		return &pptxResolvedElement{
			shapeProps:   sp,
			gradFlip:     el.gradFlip,
			bodyScene3D:  bp.scene3D,
			bodyShape3D:  bp.shape3D,
			hasShape:     true,
			partPath:     el.partPath,
			fillPartPath: fillPart,
			theme:        ts,
			clrMap:       clrMap,
			model: SlideElement{
				ShapeID:                     shapeID,
				Kind:                        kind,
				Name:                        el.name,
				Alt:                         el.altText,
				Hidden:                      el.hidden,
				Placeholder:                 effPHType,
				PlaceholderIndex:            el.phIdx,
				IsConnector:                 el.isCxn,
				StartConnectionID:           el.startConnID,
				StartConnectionIndex:        el.startConnIdx,
				EndConnectionID:             el.endConnID,
				EndConnectionIndex:          el.endConnIdx,
				Bounds:                      bounds,
				Rotation:                    xf.Rot,
				HasExplicitRotation:         el.xfrm.hasRot,
				FlipH:                       xf.FlipH,
				HasExplicitFlipH:            el.xfrm.hasFlipH,
				FlipV:                       xf.FlipV,
				HasExplicitFlipV:            el.xfrm.hasFlipV,
				Fill:                        fillPtr,
				UseGroupFill:                useGrpFill,
				Stroke:                      strokePtr,
				Effects:                     effectsPtr,
				Scene3D:                     dmlScene3DToPublic(sp.Scene3D),
				Shape3D:                     dmlShape3DToPublic(sp.Shape3D, th, clrMap),
				StyleRef:                    pptxStyleRefToPublic(styleRef, th, clrMap),
				PresetGeometry:              sp.PresetGeom,
				AdjustValues:                sp.AdjustValues,
				CustomPath:                  custPath,
				CustomGeometry:              pptxCustomGeometryToPublic(sp.CustomGeom),
				ListStyle:                   pptxListStyleToPublicWithPkg(el.lstStyle, th, clrMap, p.pkg, el.partPath),
				Paragraphs:                  paras,
				TextPadding:                 [4]float64{padTop, padRight, padBottom, padLeft},
				HasExplicitTextPadding:      el.bodyProps.hasTop || el.bodyProps.hasRight || el.bodyProps.hasBottom || el.bodyProps.hasLeft,
				TextVerticalAlign:           vAlign,
				TextWrap:                    wrapPtr,
				TextDirection:               bp.vert,
				TextRotation:                bp.rot,
				TextAnchorCenter:            bp.anchorCtr,
				TextColumnCount:             bp.numCol,
				TextColumnSpacing:           bp.spcCol,
				TextAutoFit:                 bp.autoFit,
				TextFontScale:               fontScale,
				TextLineSpacingReduction:    bp.lnSpcRed,
				hasXMLAutofitScale:          bp.autoFit == "norm" && (bp.hasFontScale || bp.hasLnSpcRed),
				hasExplicitLnSpcRed:         bp.hasLnSpcRed,
				xmlParasTextSnap:            pptxParagraphsPlainText(paras),
				TextUpright:                 bp.upright,
				TextWarp:                    bp.textWarp,
				TextWarpAdjusts:             bp.textWarpAdj,
				TextVerticalOverflow:        bp.vertOverflow,
				TextHorizontalOverflow:      bp.horzOverflow,
				TextSpaceFirstLastParagraph: spcFirstLastPtr,
				TextRTLColumns:              bp.rtlCol,
				TextFromWordArt:             bp.fromWordArt,
				TextCompatibleLineSpacing:   bp.compatLnSpc,
				TextFlatZ:                   flatZPtr,
				TextForceAntiAlias:          bp.forceAA,
				TextScene3D:                 dmlScene3DToPublic(bp.scene3D),
				TextShape3D:                 dmlShape3DToPublic(bp.shape3D, th, clrMap),
				LinkURI:                     elemLink,
				Action:                      clickAct,
				HoverAction:                 hoverAct,
				RawGraphicXML:               bytes.Clone(el.rawGraphicXML),
				extLstXML:                   bytes.Clone(el.extLstXML),
				rawRels:                     spRawRels,
				rawParts:                    spRawParts,
				srcPartPath:                 el.partPath,
			},
		}
	}
}

// pptxResolveTable 将原始原生表格结合74种内置/自定义表格样式与母版/版式占位符层级求值为SlideTable结构
// 入参: slideIdx 0基幻灯片索引, partPath 所属源部件路径, raw 原始表格指针, bounds 表格包围盒(pt), ts 生效主题样式集合, clrMap 颜色映射表, master 所属母版, masterPH 母版匹配占位符, layoutPH 版式匹配占位符, el 所属原始表格框架元素
// 返回: *SlideTable 求值后的结构化表格指针
func (p *pptxProvider) pptxResolveTable(slideIdx int, partPath string, raw *pptxRawTable, bounds gfxgo.Rect, ts *pptxThemeStyle, clrMap map[string]string, master *pptxMaster, masterPH, layoutPH, el *pptxRawElement) *SlideTable {
	if raw == nil {
		return nil
	}
	var th *themeData
	if ts != nil {
		th = ts.theme
	}
	nCols := len(raw.colWidths)
	for _, row := range raw.rows {
		if len(row) > nCols {
			nCols = len(row)
		}
	}
	colWidths := make([]float64, nCols)
	validSum := 0.0
	validCnt := 0
	for i := 0; i < len(raw.colWidths) && i < nCols; i++ {
		if raw.colWidths[i] > 0 {
			colWidths[i] = raw.colWidths[i]
			validSum += raw.colWidths[i]
			validCnt++
		}
	}
	defColW := 0.0
	if validCnt > 0 {
		defColW = validSum / float64(validCnt)
	} else if nCols > 0 {
		defColW = bounds.Width() / float64(nCols)
	}
	for i := 0; i < nCols; i++ {
		if colWidths[i] <= 0 {
			colWidths[i] = defColW
		}
	}
	nRows := len(raw.rows)
	rowHeights := make([]float64, nRows)
	for i := 0; i < nRows; i++ {
		if i < len(raw.rowHeights) && raw.rowHeights[i] > 0 {
			rowHeights[i] = raw.rowHeights[i]
		} else if nRows > 0 {
			rowHeights[i] = bounds.Height() / float64(nRows)
		}
	}
	p.mu.RLock()
	tblStylesSnap := p.tableStyles
	p.mu.RUnlock()
	tblStyle := raw.inlineSty
	if tblStyle == nil && raw.styleID != "" {
		tblStyle = lookupPPTTableStyle(raw.styleID, tblStylesSnap)
	}
	if tblStyle == nil && raw.styleID == "" && p.defaultTblStyleID != "" {
		tblStyle = lookupPPTTableStyle(p.defaultTblStyleID, tblStylesSnap)
	}
	tableW := 0.0
	for _, cw := range colWidths {
		tableW += cw
	}
	if tableW <= 0 {
		tableW = bounds.Width()
	}
	tableH := 0.0
	for _, rh := range rowHeights {
		tableH += rh
	}
	if tableH <= 0 {
		tableH = bounds.Height()
	}
	tableRect := gfxgo.RectXYWH(0, 0, tableW, tableH)
	var tableBg *ScenePaint
	if raw.hasBgFill {
		if raw.bgFill.Kind == dmlFillBlip {
			if fp, _, _, _, ok := p.pptxResolveBlipPaint(raw.bgFill, partPath, tableRect, th, clrMap, nil); ok {
				cp := fp
				tableBg = &cp
			}
		} else if raw.bgFill.Kind != dmlFillNone && raw.bgFill.Kind != dmlFillInherit {
			fp := dmlFillToScenePaint(raw.bgFill, tableRect, th, clrMap, nil)
			if fp.Kind != ScenePaintNone {
				tableBg = &fp
			}
		}
	} else if tblStyle != nil {
		if tblStyle.TblBg.Kind == dmlFillBlip {
			tsPart := p.tableStylesPath
			if tsPart == "" {
				tsPart = partPath
			}
			if fp, _, _, _, ok := p.pptxResolveBlipPaint(tblStyle.TblBg, tsPart, tableRect, th, clrMap, nil); ok {
				cp := fp
				tableBg = &cp
			}
		} else if fp, ok, _ := resolvePPTTableFill(tblStyle.TblBg, tblStyle.TblBgRef, tableRect, th, clrMap); ok && fp.Kind != ScenePaintNone {
			tableBg = &fp
		}
	}
	var tableEffects *SceneEffects
	if raw.hasEffects {
		tableEffects = dmlEffectsToSceneEffects(raw.effects, th, clrMap, nil)
	}
	var cellTblStyle *pptTableStyle
	if tblStyle != nil {
		cp := *tblStyle
		cp.TblBg = dmlFill{}
		cp.TblBgRef = pptTableStyleRef{}
		cellTblStyle = &cp
	}
	slideNum := p.pptxSlideNumber(slideIdx)
	rows := make([][]SlideTableCell, nRows)
	for r := 0; r < nRows; r++ {
		rows[r] = make([]SlideTableCell, len(raw.rows[r]))
		for c, rtc := range raw.rows[r] {
			rs := max(rtc.rowSpan, 1)
			cs := max(rtc.colSpan, 1)
			if r+rs > nRows {
				rs = max(nRows-r, 1)
			}
			if c+cs > nCols {
				cs = max(nCols-c, 1)
			}
			cellW := 0.0
			for dc := 0; dc < cs && c+dc < len(colWidths); dc++ {
				cellW += colWidths[c+dc]
			}
			cellH := 0.0
			for dr := 0; dr < rs && r+dr < len(rowHeights); dr++ {
				cellH += rowHeights[r+dr]
			}
			if cellW <= 0 {
				cellW = 100
			}
			if cellH <= 0 {
				cellH = 30
			}
			cellBounds := gfxgo.RectXYWH(0, 0, cellW, cellH)
			rowBandSz := raw.bandRowSize
			if rowBandSz <= 0 {
				rowBandSz = 1
			}
			colBandSz := raw.bandColSize
			if colBandSz <= 0 {
				colBandSz = 1
			}
			tsBlipPart := p.tableStylesPath
			if tsBlipPart == "" {
				tsBlipPart = partPath
			}
			resolveTblBlip := func(rid string) ([]byte, string, bool) {
				if data, fmtName, ok := p.pptxResolveImagePart(tsBlipPart, rid); ok {
					return data, fmtName, true
				}
				if tsBlipPart != partPath {
					return p.pptxResolveImagePart(partPath, rid)
				}
				return nil, "", false
			}
			var styRes *pptTableCellResolvedStyle
			if cellTblStyle != nil && nRows > 0 && nCols > 0 {
				safeCol := min(c, nCols-1)
				resolved := resolvePPTTableCellStyleBandWithBlip(cellTblStyle, r, safeCol, nRows, nCols, raw.firstRow, raw.lastRow, raw.firstCol, raw.lastCol, raw.bandRow, raw.bandCol, rowBandSz, colBandSz, th, clrMap, resolveTblBlip)
				styRes = &resolved
			}
			vAlign := rtc.vAlign
			if vAlign == "" && rtc.body.vAlign != "" {
				vAlign = rtc.body.vAlign
			}
			if vAlign == "" {
				vAlign = "top"
			}
			vert := rtc.vert
			if vert == "" && rtc.body.hasVert {
				vert = rtc.body.vert
			}
			anchorCtr := rtc.anchorCtr || (rtc.body.hasAnchorCtr && rtc.body.anchorCtr)
			var cellSpcFirstLast *bool
			if rtc.body.hasSpcFirstLast {
				v := rtc.body.spcFirstLast
				cellSpcFirstLast = &v
			}
			cell := SlideTableCell{
				RowSpan:                     rs,
				ColSpan:                     cs,
				Merged:                      rtc.hMerge || rtc.vMerge,
				TextVerticalAlign:           vAlign,
				TextAnchorCenter:            anchorCtr,
				TextDirection:               vert,
				Padding:                     [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
				TextRotation:                rtc.body.rot,
				TextAutoFit:                 rtc.body.autoFit,
				TextFontScale:               rtc.body.fontScale,
				TextLineSpacingReduction:    rtc.body.lnSpcRed,
				TextColumnCount:             rtc.body.numCol,
				TextColumnSpacing:           rtc.body.spcCol,
				TextUpright:                 rtc.body.upright,
				TextVerticalOverflow:        rtc.body.vertOverflow,
				TextHorizontalOverflow:      rtc.body.horzOverflow,
				TextSpaceFirstLastParagraph: cellSpcFirstLast,
				TextRTLColumns:              rtc.body.rtlCol,
				TextWarp:                    rtc.body.textWarp,
				TextWarpAdjusts:             rtc.body.textWarpAdj,
			}
			if rtc.body.hasWrap {
				w := rtc.body.wrap
				cell.TextWrap = &w
			}
			if rtc.body.hasTop {
				cell.Padding[0] = rtc.body.padTop
			}
			if rtc.body.hasRight {
				cell.Padding[1] = rtc.body.padRight
			}
			if rtc.body.hasBottom {
				cell.Padding[2] = rtc.body.padBottom
			}
			if rtc.body.hasLeft {
				cell.Padding[3] = rtc.body.padLeft
			}
			for i := 0; i < 4; i++ {
				if rtc.hasPadding[i] {
					cell.Padding[i] = rtc.padding[i]
				}
			}
			setCellPaint := func(paint ScenePaint) {
				if paint.Kind == ScenePaintNone {
					return
				}
				cp := paint
				if (cp.Kind == ScenePaintLinear || cp.Kind == ScenePaintRadial || cp.Kind == ScenePaintPathGradient) && cp.Bounds.Width() > 1e-6 && cp.Bounds.Height() > 1e-6 {
					sx := cellBounds.Width() / cp.Bounds.Width()
					sy := cellBounds.Height() / cp.Bounds.Height()
					if math.Abs(sx-1.0) > 1e-6 || math.Abs(sy-1.0) > 1e-6 {
						cp.Start = gfxgo.Pt((cp.Start.X-cp.Bounds.Min.X)*sx, (cp.Start.Y-cp.Bounds.Min.Y)*sy)
						cp.End = gfxgo.Pt((cp.End.X-cp.Bounds.Min.X)*sx, (cp.End.Y-cp.Bounds.Min.Y)*sy)
						cp.Radius *= math.Max(sx, sy)
						cp.Bounds = cellBounds
					}
				}
				cell.FillPaint = &cp
				switch cp.Kind {
				case ScenePaintSolid:
					col := cp.Color
					cell.Fill = &col
				case ScenePaintLinear, ScenePaintRadial, ScenePaintPathGradient:
					if len(cp.Stops) > 0 {
						col := cp.Stops[0].Color
						cell.Fill = &col
					}
				case ScenePaintPattern:
					col := cp.Color
					cell.Fill = &col
				}
			}
			if rtc.hasFill {
				if rtc.fill.Kind == dmlFillNone {
					cell.NoFill = true
					cell.FillPaint = &ScenePaint{Kind: ScenePaintNone}
				} else if rtc.fill.Kind == dmlFillBlip {
					if fp, _, _, _, ok := p.pptxResolveBlipPaint(rtc.fill, partPath, cellBounds, th, clrMap, nil); ok {
						setCellPaint(fp)
					}
				} else if rtc.fill.Kind != dmlFillInherit {
					setCellPaint(pptxFillToScenePaint(rtc.fill, rtc.gradFlip, cellBounds, th, clrMap, nil))
				}
			} else if styRes != nil && styRes.HasFill {
				setCellPaint(styRes.Fill)
				cell.fillFromStyle = true
				cell.fillFromStyleSnap = cloneScenePaintPtr(cell.FillPaint)
			}
			cell.fillSnap = cloneColorPtr(cell.Fill)
			cell.fillPaintSnap = cloneScenePaintPtr(cell.FillPaint)
			for side := 0; side < 4; side++ {
				if rtc.hasBorder[side] {
					cell.borderFromStyle[side] = false
					if rtc.borders[side].NoFill {
						cell.Borders[side] = &SceneStroke{Paint: ScenePaint{Kind: ScenePaintNone}}
					} else if st := dmlStrokeToSceneStroke(rtc.borders[side], cellBounds, th, clrMap, nil); st != nil {
						cell.Borders[side] = st
					}
				} else if styRes != nil && styRes.Borders[side] != nil {
					cell.Borders[side] = cloneSceneStrokePtr(styRes.Borders[side])
					cell.borderFromStyle[side] = true
					cell.borderStylePrio[side] = styRes.BorderPriority[side]
					cell.borderFromStyleSnap[side] = cloneSceneStrokePtr(cell.Borders[side])
				} else if tblStyle != nil && raw.styleID == "" {
					cell.Borders[side] = &SceneStroke{Paint: ScenePaint{Kind: ScenePaintNone}}
					cell.borderFromStyle[side] = true
					cell.borderFromStyleSnap[side] = cloneSceneStrokePtr(cell.Borders[side])
				}
			}
			if rtc.hasDiagTLBR {
				if !rtc.diagTLBR.NoFill {
					cell.DiagTLBR = dmlStrokeToSceneStroke(rtc.diagTLBR, cellBounds, th, clrMap, nil)
				}
			} else if styRes != nil && styRes.DiagTLBR != nil {
				cell.DiagTLBR = cloneSceneStrokePtr(styRes.DiagTLBR)
			}
			if rtc.hasDiagBLTR {
				if !rtc.diagBLTR.NoFill {
					cell.DiagBLTR = dmlStrokeToSceneStroke(rtc.diagBLTR, cellBounds, th, clrMap, nil)
				}
			} else if styRes != nil && styRes.DiagBLTR != nil {
				cell.DiagBLTR = cloneSceneStrokePtr(styRes.DiagBLTR)
			}
			if rtc.cell3D != nil {
				cell.Cell3D = cloneTableCell3D(rtc.cell3D)
			} else if styRes != nil && styRes.Cell3D != nil {
				cell.Cell3D = cloneTableCell3D(styRes.Cell3D)
			}
			var cellStyleList pptxListStyle
			if styRes != nil {
				var csDef pptxLevelStyle
				hasCSDef := false
				if styRes.HasTextColor {
					hasCSDef = true
					csDef.defRun.hasFill = true
					csDef.defRun.fill = dmlFill{
						Kind:  dmlFillSolid,
						Color: dmlColorSpec{Kind: dmlColorSRGB, RGB: styRes.TextColor},
					}
				} else if styRes.HasFontRefColor {
					hasCSDef = true
					csDef.defRun.hasFill = true
					csDef.defRun.fill = dmlFill{
						Kind:  dmlFillSolid,
						Color: dmlColorSpec{Kind: dmlColorSRGB, RGB: styRes.FontRefColor},
					}
				}
				if styRes.HasBold {
					hasCSDef = true
					csDef.defRun.hasBold = true
					csDef.defRun.bold = styRes.Bold
				}
				if styRes.HasItalic {
					hasCSDef = true
					csDef.defRun.hasItalic = true
					csDef.defRun.italic = styRes.Italic
				}
				if styRes.HasFontRef {
					hasCSDef = true
					if strings.EqualFold(styRes.FontRef, "major") {
						csDef.defRun.latinFont = "+mj-lt"
						csDef.defRun.eaFont = "+mj-ea"
						csDef.defRun.csFont = "+mj-cs"
					} else if strings.EqualFold(styRes.FontRef, "minor") {
						csDef.defRun.latinFont = "+mn-lt"
						csDef.defRun.eaFont = "+mn-ea"
						csDef.defRun.csFont = "+mn-cs"
					}
				}
				if styRes.FontLatin != "" {
					hasCSDef = true
					csDef.defRun.latinFont = styRes.FontLatin
				}
				if styRes.FontEA != "" {
					hasCSDef = true
					csDef.defRun.eaFont = styRes.FontEA
				}
				if styRes.FontCS != "" {
					hasCSDef = true
					csDef.defRun.csFont = styRes.FontCS
				}
				if hasCSDef {
					cellStyleList.def = &csDef
				}
			}
			cellChain := make([]pptxListStyle, 0, 4)
			cellChain = append(cellChain, p.defaultTxStyle)
			if master != nil {
				cellChain = append(cellChain, master.otherStyle)
			}
			cellChain = append(cellChain, cellStyleList, rtc.lstStyle)
			cell.Paragraphs = pptxResolveParagraphs(p.pkg, partPath, slideNum, rtc.paras, cellChain, pptxStyleRef{}, "", ts, clrMap, styRes, nil)
			cell.Text = pptxParagraphsPlainText(cell.Paragraphs)
			rows[r][c] = cell
		}
	}
	for r := 0; r < nRows; r++ {
		for c := 0; c < len(rows[r]); c++ {
			if rows[r][c].Merged {
				continue
			}
			cs := max(rows[r][c].ColSpan, 1)
			rs := max(rows[r][c].RowSpan, 1)
			if cs > 1 && c+cs-1 < len(rows[r]) && !raw.rows[r][c].hasBorder[1] {
				endC := c + cs - 1
				if raw.rows[r][endC].hasBorder[1] {
					rows[r][c].Borders[1] = cloneSceneStrokePtr(rows[r][endC].Borders[1])
					rows[r][c].borderFromStyle[1] = false
				} else if rows[r][endC].Borders[1] != nil && rows[r][endC].borderFromStyle[1] {
					if rows[r][c].Borders[1] == nil || endC == nCols-1 || rows[r][endC].borderStylePrio[1] >= rows[r][c].borderStylePrio[1] {
						rows[r][c].Borders[1] = cloneSceneStrokePtr(rows[r][endC].Borders[1])
						rows[r][c].borderFromStyle[1] = true
						rows[r][c].borderStylePrio[1] = rows[r][endC].borderStylePrio[1]
						rows[r][c].borderFromStyleSnap[1] = cloneSceneStrokePtr(rows[r][c].Borders[1])
					}
				}
			}
			if rs > 1 && r+rs-1 < nRows && c < len(rows[r+rs-1]) && !raw.rows[r][c].hasBorder[2] {
				endR := r + rs - 1
				if raw.rows[endR][c].hasBorder[2] {
					rows[r][c].Borders[2] = cloneSceneStrokePtr(rows[endR][c].Borders[2])
					rows[r][c].borderFromStyle[2] = false
				} else if rows[endR][c].Borders[2] != nil && rows[endR][c].borderFromStyle[2] {
					if rows[r][c].Borders[2] == nil || endR == nRows-1 || rows[endR][c].borderStylePrio[2] >= rows[r][c].borderStylePrio[2] {
						rows[r][c].Borders[2] = cloneSceneStrokePtr(rows[endR][c].Borders[2])
						rows[r][c].borderFromStyle[2] = true
						rows[r][c].borderStylePrio[2] = rows[endR][c].borderStylePrio[2]
						rows[r][c].borderFromStyleSnap[2] = cloneSceneStrokePtr(rows[r][c].Borders[2])
					}
				}
			}
		}
	}
	var inlineStyPub *SlideTableStyleDef
	if raw.inlineSty != nil {
		st := tableStyleDefFromInternal(raw.inlineSty, th)
		inlineStyPub = &st
	}
	tableRTL := raw.rtl
	if !raw.hasRTL && p.presRTL {
		tableRTL = true
	}
	return &SlideTable{
		StyleID:     raw.styleID,
		InlineStyle: inlineStyPub,
		FirstRow:    raw.firstRow,
		LastRow:     raw.lastRow,
		FirstCol:    raw.firstCol,
		LastCol:     raw.lastCol,
		BandRow:     raw.bandRow,
		BandCol:     raw.bandCol,
		BandRowSize: raw.bandRowSize,
		BandColSize: raw.bandColSize,
		RTL:         tableRTL,
		Background:  tableBg,
		Effects:     tableEffects,
		ColWidths:   colWidths,
		RowHeights:  rowHeights,
		Rows:        rows,
	}
}

// pptxRenderResolvedElement 递归将已解析幻灯片元素（含形状、图片、音视频封面、表格、图表、SmartArt、OLE、VML与组合）渲染至统一PageScene
// 入参: scene 目标页面场景, fonts 字体目录, slideIdx 0基幻灯片索引(-1表示装饰元素), el 已解析幻灯片元素指针, parentMat 父级累计变换矩阵, cumRot 父级累计旋转角度(度), parentFlipH 父级是否累计水平翻转, parentFlipV 父级是否累计垂直翻转, grpScale 父组合非等比缩放传播映射, tableSeq 递增表格序号指针
func (p *pptxProvider) pptxRenderResolvedElement(scene *PageScene, fonts *fontCatalog, slideIdx int, el *pptxResolvedElement, parentMat gfxgo.Matrix, cumRot float64, parentFlipH, parentFlipV bool, grpScale pptxGroupScaleMap, tableSeq *int) {
	p.pptxRenderResolvedElementDepth(scene, fonts, slideIdx, el, parentMat, cumRot, parentFlipH, parentFlipV, grpScale, tableSeq, 0)
}

// pptxRenderResolvedElementDepth 带递归深度保护将已解析幻灯片元素渲染至统一PageScene
// 入参: scene 目标页面场景, fonts 字体目录, slideIdx 0基幻灯片索引(-1表示装饰元素), el 已解析幻灯片元素指针, parentMat 父级累计变换矩阵, cumRot 父级累计旋转角度(度), parentFlipH 父级是否累计水平翻转, parentFlipV 父级是否累计垂直翻转, grpScale 父组合非等比缩放传播映射, tableSeq 递增表格序号指针, depth 当前组合递归深度
func (p *pptxProvider) pptxRenderResolvedElementDepth(scene *PageScene, fonts *fontCatalog, slideIdx int, el *pptxResolvedElement, parentMat gfxgo.Matrix, cumRot float64, parentFlipH, parentFlipV bool, grpScale pptxGroupScaleMap, tableSeq *int, depth int) {
	if el == nil || el.model.Hidden {
		return
	}
	maxGroupDepth := resolveOPCDepthLimit(p.pkg, pptxMaxGroupDepth)
	if maxGroupDepth > 0 && depth >= maxGroupDepth {
		pptxEmitWarning(p.pkg, fonts, "render", "pptxGroupDepthLimit", el.partPath, fmt.Sprintf("pptx render group nesting depth %d reached limit %d", depth, maxGroupDepth))
		return
	}
	m := el.model
	startElemIdx := len(scene.Elements)
	if slideIdx >= 0 && m.ShapeID > 0 {
		defer pptxTagSceneElementsSourceRef(scene, startElemIdx, slideIdx, m.ShapeID, m.Name)
	}
	effLinkURI := pptxEffectiveLinkURI(m.LinkURI, m.Action)
	var th *themeData
	if el.theme != nil {
		th = el.theme.theme
	}
	switch m.Kind {
	case "group":
		effGrpXF, rigidMat, _, _, _ := pptxGroupScaledMatrix(el.groupXfrm, grpScale)
		nextParent := rigidMat
		if !parentMat.IsZero() && !parentMat.IsIdentity() {
			nextParent = parentMat.Mul(rigidMat)
		}
		chX, chY := 0.0, 0.0
		chW, chH := el.groupXfrm.W, el.groupXfrm.H
		if el.groupXfrm.HasChOff {
			chX = el.groupXfrm.ChX
			chY = el.groupXfrm.ChY
			if el.groupXfrm.ChW > 0 {
				chW = el.groupXfrm.ChW
			}
			if el.groupXfrm.ChH > 0 {
				chH = el.groupXfrm.ChH
			}
		}
		sx, sy := 1.0, 1.0
		if chW > 0 && effGrpXF.W > 0 {
			sx = effGrpXF.W / chW
		}
		if chH > 0 && effGrpXF.H > 0 {
			sy = effGrpXF.H / chH
		}
		hasOwnGrpFill := el.shapeProps.Fill.Kind != dmlFillInherit && el.shapeProps.Fill.Kind != dmlFillNone && el.shapeProps.Fill.Kind != dmlFillGroup
		ownFillPart := el.fillPartPath
		if ownFillPart == "" {
			ownFillPart = el.partPath
		}
		nextOrthoMat, nextOrthoRot, nextOrthoDet := pptxNextGroupOrtho(grpScale, effGrpXF)
		childScale := pptxGroupScaleMap{
			active:          true,
			chX:             chX,
			chY:             chY,
			sx:              sx,
			sy:              sy,
			hasGrpFill:      hasOwnGrpFill,
			grpFill:         el.shapeProps.Fill,
			grpFillFlip:     el.gradFlip,
			grpFillPartPath: ownFillPart,
			grpBounds:       gfxgo.RectXYWH(0, 0, effGrpXF.W, effGrpXF.H),
			toGroupMat:      gfxgo.Identity(),
			hasOrtho:        true,
			orthoMat:        nextOrthoMat,
			orthoRot:        nextOrthoRot,
			orthoDet:        nextOrthoDet,
		}
		if !childScale.hasGrpFill && grpScale.hasGrpFill {
			childScale.hasGrpFill = true
			childScale.grpFill = grpScale.grpFill
			childScale.grpFillFlip = grpScale.grpFillFlip
			childScale.grpFillPartPath = grpScale.grpFillPartPath
			childScale.grpBounds = grpScale.grpBounds
			childScale.toGroupMat = grpScale.toGroupMat.Mul(rigidMat)
		}
		nextCumRot := nextOrthoRot
		nextFlipH := parentFlipH != effGrpXF.FlipH
		nextFlipV := parentFlipV != effGrpXF.FlipV
		scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: rigidMat, Effects: m.Effects})
		for _, ch := range el.children {
			p.pptxRenderResolvedElementDepth(scene, fonts, slideIdx, ch, nextParent, nextCumRot, nextFlipH, nextFlipV, childScale, tableSeq, depth+1)
		}
		scene.PopGroup()
	case "image", "media":
		xf, mat, _, _, _ := pptxGroupScaledMatrix(el.shapeProps.Transform, grpScale)
		if xf.W <= 0 || xf.H <= 0 {
			return
		}
		fullMat := mat
		if !parentMat.IsZero() && !parentMat.IsIdentity() {
			fullMat = parentMat.Mul(mat)
		}
		localBounds := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
		resImgData := m.ImageData
		resImgFmt := m.ImageFormat
		if len(resImgData) == 0 && len(m.FallbackImageData) > 0 {
			resImgData = m.FallbackImageData
			resImgFmt = m.FallbackImageFormat
		}
		if len(resImgData) == 0 {
			if m.Kind == "media" {
				pptxRenderMediaPlaceholder(scene, localBounds, mat, m.Media, m.Effects)
				if effLinkURI != "" {
					scene.Links = append(scene.Links, SceneLink{Bounds: localBounds.Transform(fullMat), URI: effLinkURI, TargetPage: -1})
				}
			}
			return
		}
		var shapePath gfxgo.Path
		if el.shapeProps.CustomGeom != nil {
			shapePath = buildCustomGeometry(*el.shapeProps.CustomGeom, xf.W, xf.H)
		} else if m.PresetGeometry != "" && m.PresetGeometry != "rect" {
			shapePath = buildPresetGeometry(m.PresetGeometry, xf.W, xf.H, el.shapeProps.AdjustValues)
		}
		clipPath := shapePath
		hasOverflowFillRect := !m.ImageFillRect.Empty() && (m.ImageFillRect.Min.X < -1e-6 || m.ImageFillRect.Min.Y < -1e-6 || m.ImageFillRect.Max.X > 1+1e-6 || m.ImageFillRect.Max.Y > 1+1e-6)
		if clipPath.Empty() && hasOverflowFillRect {
			var pb gfxgo.PathBuilder
			pb.AddRect(localBounds)
			clipPath = pb.Build()
		}
		needClip := !clipPath.Empty()
		outerEffects := needClip && m.Effects != nil
		var imgEffects *SceneEffects
		if !outerEffects {
			imgEffects = m.Effects
		}
		if outerEffects {
			scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: gfxgo.Identity(), Effects: m.Effects})
		}
		if m.Fill != nil && m.Fill.Kind != ScenePaintNone {
			bgPath := shapePath
			if bgPath.Empty() {
				var pb gfxgo.PathBuilder
				pb.AddRect(localBounds)
				bgPath = pb.Build()
			}
			bgPaint := pptxResolveShapePaintForRender(*m.Fill, localBounds, &bgPath)
			scene.AddPath(&ScenePath{Path: bgPath, Fill: bgPaint, FillRule: gfxgo.FillNonZero, Matrix: mat, Opacity: 1})
		}
		if needClip {
			scene.PushClip(&SceneClip{Path: clipPath, Rule: gfxgo.FillNonZero, Matrix: mat})
		}
		if m.ImageTile {
			tp := ImageScenePaint(resImgData, resImgFmt, localBounds)
			tp.Crop = m.Crop
			tp.Tile = true
			tp.TileScaleX = m.ImageTileScaleX
			tp.TileScaleY = m.ImageTileScaleY
			tp.TileOffsetX = m.ImageTileOffsetX
			tp.TileOffsetY = m.ImageTileOffsetY
			tp.TileFlip = m.ImageTileFlip
			tp.TileAlign = m.ImageTileAlign
			tp.ImageEffects = m.ImageEffects
			var pb gfxgo.PathBuilder
			pb.AddRect(localBounds)
			scene.AddPath(&ScenePath{Path: pb.Build(), Fill: tp, FillRule: gfxgo.FillNonZero, Matrix: mat, Opacity: 1, Effects: imgEffects})
		} else {
			drawBounds := localBounds
			if !m.ImageFillRect.Empty() {
				drawBounds = gfxgo.Rect{
					Min: gfxgo.Pt(m.ImageFillRect.Min.X*xf.W, m.ImageFillRect.Min.Y*xf.H),
					Max: gfxgo.Pt(m.ImageFillRect.Max.X*xf.W, m.ImageFillRect.Max.Y*xf.H),
				}
			}
			scene.AddImage(&SceneImage{
				Data:         resImgData,
				Format:       resImgFmt,
				Bounds:       drawBounds,
				Crop:         m.Crop,
				Matrix:       mat,
				Opacity:      1,
				Alt:          m.Name,
				ImageEffects: m.ImageEffects,
				Effects:      imgEffects,
				Scene3D:      pptxCloneDrawing3DScenePtr(m.Scene3D),
				Shape3D:      pptxCloneDrawing3DShapePtr(m.Shape3D),
			})
		}
		if needClip {
			scene.PopClip()
		}
		if m.Stroke != nil && m.Stroke.Paint.Kind != ScenePaintNone && m.Stroke.Width > 0 {
			if !shapePath.Empty() {
				scene.AddPath(&ScenePath{Path: shapePath, Stroke: m.Stroke, Matrix: mat, Opacity: 1})
			} else {
				var pb gfxgo.PathBuilder
				pb.AddRect(localBounds)
				scene.AddPath(&ScenePath{Path: pb.Build(), Stroke: m.Stroke, Matrix: mat, Opacity: 1})
			}
		}
		if outerEffects {
			scene.PopGroup()
		}
		if effLinkURI != "" {
			scene.Links = append(scene.Links, SceneLink{Bounds: localBounds.Transform(fullMat), URI: effLinkURI, TargetPage: -1})
		}
	case "table":
		*tableSeq++
		xf, sx, sy := pptxMapTransformByGroupScale(el.shapeProps.Transform, grpScale)
		effTbl := pptxScaleTableDimensions(m.Table, sx, sy)
		if math.Abs(xf.Rot) > 1e-6 || xf.FlipH || xf.FlipV || parentFlipH || parentFlipV || grpScale.active {
			mat := pptxUnflippedTransformMatrix(xf, grpScale, parentFlipH, parentFlipV)
			worldMat := mat
			if !parentMat.IsZero() && !parentMat.IsIdentity() {
				worldMat = parentMat.Mul(mat)
			}
			pptxRenderTableToSceneWithMatrices(scene, fonts, effTbl, gfxgo.RectXYWH(0, 0, xf.W, xf.H), mat, worldMat, *tableSeq)
		} else {
			pptxRenderTableToSceneWithMatrices(scene, fonts, effTbl, gfxgo.RectXYWH(xf.X, xf.Y, xf.W, xf.H), gfxgo.Identity(), parentMat, *tableSeq)
		}
	case "chart":
		xf, _, _ := pptxMapTransformByGroupScale(el.shapeProps.Transform, grpScale)
		if xf.W <= 0 || xf.H <= 0 {
			return
		}
		mat := pptxUnflippedTransformMatrix(xf, grpScale, parentFlipH, parentFlipV)
		var elems []SceneElement
		if el.chartPart != "" {
			elems = renderChartPartToSceneElements(p.pkg, el.chartPart, th, el.clrMap, fonts, gfxgo.RectXYWH(0, 0, xf.W, xf.H), nil, nil)
		} else if m.Chart != nil {
			chartXML := buildChartSpaceXML(m.Chart)
			_, _, _, isEx := chartPartMeta(m.Chart)
			styleXML, colorXML := chartResolveAuxStyleParts(m.Chart, isEx)
			elems = renderChartXMLWithStylesToSceneElements(chartXML, styleXML, colorXML, th, el.clrMap, fonts, gfxgo.RectXYWH(0, 0, xf.W, xf.H), nil, nil)
		}
		if len(elems) > 0 {
			scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: mat, Effects: cloneSceneEffectsPtr(m.Effects)})
			scene.Elements = append(scene.Elements, elems...)
			scene.PopGroup()
		}
	case "smartart":
		xf, _, _ := pptxMapTransformByGroupScale(el.shapeProps.Transform, grpScale)
		if xf.W <= 0 || xf.H <= 0 {
			return
		}
		mat := pptxUnflippedTransformMatrix(xf, grpScale, parentFlipH, parentFlipV)
		var elems []SceneElement
		if m.SmartArt != nil {
			elems = renderSmartArtPartsToSceneElements(m.SmartArt, th, el.clrMap, fonts, gfxgo.RectXYWH(0, 0, xf.W, xf.H))
		} else {
			elems = renderSmartArtToSceneElements(p.pkg, el.partPath, el.diagramRelIDs, th, el.clrMap, fonts, gfxgo.RectXYWH(0, 0, xf.W, xf.H))
		}
		if len(elems) > 0 {
			scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: mat, Effects: cloneSceneEffectsPtr(m.Effects)})
			scene.Elements = append(scene.Elements, elems...)
			scene.PopGroup()
		}
	case "graphicFrame":
		xf, _, _ := pptxMapTransformByGroupScale(el.shapeProps.Transform, grpScale)
		resolvePkgRel := func(rid string) (string, []byte, bool) {
			if p.pkg != nil && el.partPath != "" {
				if target, ok := p.pkg.resolveRel(el.partPath, rid); ok && target != "" {
					data, rerr := p.pkg.readPart(target)
					if rerr == nil {
						return target, data, true
					}
					return target, nil, true
				}
			}
			for _, rel := range m.rawRels {
				if rel.ID == rid {
					target := cleanOPCPartPath(pptxResolveOPCTarget(m.srcPartPath, rel.Target))
					if pt, ok := pptxLookupRawPart(m.rawParts, target, rid); ok {
						return target, pt.Data, true
					}
					return target, nil, target != ""
				}
			}
			return "", nil, false
		}
		pptxRenderModernGraphicFrame(scene, fonts, m, xf, grpScale, resolvePkgRel)
		return
	case "ole":
		xf, _, _ := pptxMapTransformByGroupScale(el.shapeProps.Transform, grpScale)
		if xf.W <= 0 || xf.H <= 0 {
			return
		}
		mat := dmlTransformMatrix(xf)
		localBounds := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
		if len(m.ImageData) > 0 {
			scene.AddImage(&SceneImage{
				Data:    m.ImageData,
				Format:  m.ImageFormat,
				Bounds:  localBounds,
				Crop:    m.Crop,
				Matrix:  mat,
				Opacity: 1,
				Alt:     m.Name,
			})
			return
		}
		if len(el.vmlShapes) > 0 {
			vCtx := vmlRenderContext{
				fonts: fonts,
				pageW: xf.W,
				pageH: xf.H,
				resolveRel: func(rid string) (string, []byte, string) {
					data, fmtName, ok := p.pptxResolveImagePart(el.vmlPartPath, rid)
					if !ok {
						return "", nil, ""
					}
					target, _ := p.pkg.resolveRel(el.vmlPartPath, rid)
					return target, data, fmtName
				},
			}
			vElems, _ := renderVMLShapesToScene(el.vmlShapes, vCtx)
			if len(vElems) > 0 {
				scene.PushGroup(&SceneGroup{Opacity: 1, Matrix: mat})
				scene.Elements = append(scene.Elements, vElems...)
				scene.PopGroup()
			}
		}
	default:
		sp := el.shapeProps
		xf, mat, _, _, hasShear := pptxGroupScaledMatrix(sp.Transform, grpScale)
		sp.Transform = xf
		if xf.W <= 0 && xf.H <= 0 {
			return
		}
		if m.TextAutoFit == "shape" && len(m.Paragraphs) > 0 {
			xf = pptxApplyShapeAutoFit(xf, sp, m, fonts)
			sp.Transform = xf
			if !hasShear {
				mat = dmlTransformMatrix(xf)
			}
		}
		fullMat := mat
		if !parentMat.IsZero() && !parentMat.IsIdentity() {
			fullMat = parentMat.Mul(mat)
		}
		blipPart := el.fillPartPath
		if sp.Fill.Kind == dmlFillGroup && grpScale.hasGrpFill && grpScale.grpFillPartPath != "" {
			blipPart = grpScale.grpFillPartPath
		}
		if blipPart == "" {
			blipPart = el.partPath
		}
		resolveBlip := func(rid string) ([]byte, string, bool) {
			if data, fmtName, ok := p.pptxResolveImagePart(blipPart, rid); ok {
				return data, fmtName, true
			}
			if blipPart != el.partPath {
				return p.pptxResolveImagePart(el.partPath, rid)
			}
			return nil, "", false
		}
		if el.hasShape {
			var back3D, front3D []SceneElement
			if dmlHas3DSceneOrShape(sp.Scene3D, sp.Shape3D) {
				back3D, front3D = dmlShape3DElements(sp, th, el.clrMap, nil)
			}
			childToGroup := mat
			if grpScale.hasGrpFill && !grpScale.toGroupMat.IsZero() && !grpScale.toGroupMat.IsIdentity() {
				childToGroup = grpScale.toGroupMat.Mul(mat)
			}
			var elems []SceneElement
			if grpScale.hasGrpFill && (sp.Fill.Kind == dmlFillGroup || sp.Stroke.Fill.Kind == dmlFillGroup) {
				elems = dmlShapeToSceneElementsWithGroup(sp, grpScale.grpFill, childToGroup, grpScale.grpBounds, th, el.clrMap, nil, resolveBlip)
			} else {
				elems = dmlShapeToSceneElements(sp, th, el.clrMap, nil, resolveBlip)
			}
			if len(back3D) > 0 || len(front3D) > 0 {
				for i := range elems {
					if elems[i].Kind == SceneElementImage && elems[i].Image != nil && elems[i].Image.Shape3D != nil {
						if elems[i].Image.Shape3D.Z != 0 {
							elems[i].Image.Shape3D = &Drawing3DShape{Z: elems[i].Image.Shape3D.Z}
						} else {
							elems[i].Image.Shape3D = nil
						}
					}
				}
			}
			localB := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
			if sp.Fill.Kind == dmlFillLinearGrad || sp.Fill.Kind == dmlFillPathGrad {
				customGrad := pptxFillToScenePaint(sp.Fill, el.gradFlip, localB, th, el.clrMap, nil)
				var geomParts []dmlGeomPathPart
				if sp.CustomGeom != nil {
					geomParts = buildCustomGeometryParts(*sp.CustomGeom, xf.W, xf.H)
				} else {
					geomParts = buildPresetGeometryParts(sp.PresetGeom, xf.W, xf.H, sp.AdjustValues)
				}
				effStroke := sp.Stroke
				if effStroke.Fill.Kind == dmlFillGroup && grpScale.hasGrpFill {
					effStroke.Fill = dmlResolveGroupFill(effStroke.Fill, grpScale.grpFill)
				}
				hasStroke := dmlStrokeToSceneStroke(effStroke, localB, th, el.clrMap, nil) != nil
				partModes := make([]string, 0, len(geomParts))
				for _, part := range geomParts {
					if part.Path.Empty() {
						continue
					}
					partFill := applyGeomPartFillMode(customGrad, part.FillMode)
					if partFill.Kind == ScenePaintNone && !(part.Stroke && hasStroke) {
						continue
					}
					partModes = append(partModes, part.FillMode)
				}
				pathIdx := 0
				for i := range elems {
					if elems[i].Kind != SceneElementPath || elems[i].Path == nil {
						continue
					}
					if pathIdx >= len(partModes) {
						break
					}
					mode := partModes[pathIdx]
					pathIdx++
					if mode == "none" {
						continue
					}
					if elems[i].Path.Fill.Kind == ScenePaintLinear || elems[i].Path.Fill.Kind == ScenePaintRadial || elems[i].Path.Fill.Kind == ScenePaintPathGradient {
						modGrad := applyGeomPartFillMode(customGrad, mode)
						elems[i].Path.Fill = pptxResolveShapePaintForRender(modGrad, localB, &elems[i].Path.Path)
					}
				}
			}
			if hasShear {
				shearMat := gfxgo.Scale(grpScale.sx, grpScale.sy).Mul(gfxgo.Translate(-grpScale.chX, -grpScale.chY))
				for i := range back3D {
					prefixSceneElementMatrix(&back3D[i], shearMat)
				}
				for i := range elems {
					prefixSceneElementMatrix(&elems[i], shearMat)
				}
				for i := range front3D {
					prefixSceneElementMatrix(&front3D[i], shearMat)
				}
			}
			scene.Elements = append(scene.Elements, back3D...)
			scene.Elements = append(scene.Elements, elems...)
			scene.Elements = append(scene.Elements, front3D...)
		}
		if len(m.Paragraphs) > 0 {
			textRect := gfxgo.RectXYWH(0, 0, xf.W, xf.H)
			if sp.CustomGeom != nil {
				if tr, ok := sp.CustomGeom.textRect(xf.W, xf.H); ok && !tr.Empty() {
					textRect = tr
				}
			} else if sp.PresetGeom != "" && sp.PresetGeom != "rect" {
				if tr := presetTextRect(sp.PresetGeom, xf.W, xf.H, sp.AdjustValues); !tr.Empty() {
					textRect = tr
				}
			}
			textMat, worldRot := pptxTextBoxTransformMatrix(xf, textRect, grpScale, parentFlipH, parentFlipV)
			textFullMat := textMat
			if !parentMat.IsZero() && !parentMat.IsIdentity() {
				textFullMat = parentMat.Mul(textMat)
			}
			tbOpts := pptxTextBoxOptions{
				padding:             m.TextPadding,
				vAlign:              m.TextVerticalAlign,
				wrap:                pptxElemTextWrap(m),
				vert:                m.TextDirection,
				rot:                 m.TextRotation,
				anchorCtr:           m.TextAnchorCenter,
				numCol:              m.TextColumnCount,
				spcCol:              m.TextColumnSpacing,
				autoFit:             m.TextAutoFit,
				fontScale:           m.TextFontScale,
				lnSpcRed:            m.TextLineSpacingReduction,
				preferCachedScale:   m.hasXMLAutofitScale,
				hasExplicitLnSpcRed: m.hasExplicitLnSpcRed,
				upright:             m.TextUpright,
				cumRot:              worldRot,
				textWarp:            m.TextWarp,
				textWarpAdj:         m.TextWarpAdjusts,
				vertOverflow:        m.TextVerticalOverflow,
				horzOverflow:        m.TextHorizontalOverflow,
				spcFirstLastPara:    m.TextSpaceFirstLastParagraph != nil && *m.TextSpaceFirstLastParagraph,
				rtlCol:              m.TextRTLColumns,
				fromWordArt:         m.TextFromWordArt,
				compatLnSpc:         m.TextCompatibleLineSpacing,
				hasFlatTx:           m.TextFlatZ != nil,
				forceAA:             m.TextForceAntiAlias,
				nonStrictKinsoku:    p.strictFirstAndLastChars != nil && !*p.strictFirstAndLastChars,
				bodyScene3D:         el.bodyScene3D,
				bodyShape3D:         el.bodyShape3D,
				theme:               th,
				clrMap:              el.clrMap,
			}
			if grpScale.hasGrpFill {
				var gp ScenePaint
				if grpScale.grpFill.Kind == dmlFillBlip {
					gpPart := grpScale.grpFillPartPath
					if gpPart == "" {
						gpPart = el.partPath
					}
					if bp, _, _, _, ok := p.pptxResolveBlipPaint(grpScale.grpFill, gpPart, grpScale.grpBounds, th, el.clrMap, nil); ok {
						gp = bp
					}
				} else if grpScale.grpFill.Kind != dmlFillNone && grpScale.grpFill.Kind != dmlFillInherit {
					gp = dmlFillToScenePaint(grpScale.grpFill, grpScale.grpBounds, th, el.clrMap, nil)
				}
				if gp.Kind != ScenePaintNone {
					textToGrp := textMat
					if !grpScale.toGroupMat.IsZero() && !grpScale.toGroupMat.IsIdentity() {
						textToGrp = grpScale.toGroupMat.Mul(textMat)
					}
					tbOpts.grpFillPaint = &gp
					tbOpts.grpFillBounds = grpScale.grpBounds
					tbOpts.textToGroupMat = textToGrp
				}
			}
			pptxRenderTextBox(scene, fonts, textRect.Width(), textRect.Height(), tbOpts, m.Paragraphs, textMat, textFullMat, effLinkURI, "", 0, 0)
		} else if effLinkURI != "" {
			scene.Links = append(scene.Links, SceneLink{Bounds: gfxgo.RectXYWH(0, 0, xf.W, xf.H).Transform(fullMat), URI: effLinkURI, TargetPage: -1})
		}
	}
}

// pptxBuildPublicTheme 提取默认母版或演示文稿主题构造共享公开*Theme模型
// 返回: *Theme 公开主题模型，无主题时返回nil, error 读取或解析错误
func (p *pptxProvider) pptxBuildPublicTheme() (*Theme, error) {
	var master *pptxMaster
	var err error
	if p.defaultMaster != "" {
		master, err = p.pptxLoadMaster(p.defaultMaster)
		if err != nil {
			return nil, err
		}
	}
	themePath := ""
	if master != nil && master.themePath != "" {
		themePath = master.themePath
	} else if p.presPath != "" {
		themePath = pptxFindRelBySuffix(p.pkg, p.presPath, relTypeTheme, "/theme")
	} else if len(p.slidePaths) > 0 {
		sp := p.slidePaths[0]
		if lp := pptxFindRelBySuffix(p.pkg, sp, pptxRelTypeSlideLayout, "/slideLayout"); lp != "" {
			ly, lerr := p.pptxLoadLayout(lp)
			if lerr != nil {
				return nil, lerr
			}
			if ly != nil && ly.masterPath != "" {
				sm, merr := p.pptxLoadMaster(ly.masterPath)
				if merr != nil {
					return nil, merr
				}
				if sm != nil && sm.themePath != "" {
					themePath = sm.themePath
				}
			}
		}
		if themePath == "" {
			themePath = pptxFindRelBySuffix(p.pkg, sp, relTypeTheme, "/theme")
		}
	}
	if themePath == "" {
		return nil, nil
	}
	ts, terr := p.pptxLoadThemeChecked(themePath)
	if terr != nil {
		return nil, terr
	}
	if ts == nil || ts.theme == nil {
		return nil, nil
	}
	return publicThemeFromData(ts.theme), nil
}

// pptxBuildPublicMasters 解析并构造演示文稿的全部母版及多版式导出模型列表（含独立Theme、ColorMap、文本样式链、装饰元素与ThemeOverride）
// 返回: []*SlideMaster 导出母版模型列表, error 读取或解析错误
func (p *pptxProvider) pptxBuildPublicMasters() ([]*SlideMaster, error) {
	paths := p.masterPaths
	if len(paths) == 0 && p.defaultMaster != "" {
		paths = []string{p.defaultMaster}
	}
	if len(paths) == 0 {
		return nil, nil
	}
	masters := make([]*SlideMaster, 0, len(paths))
	for _, mp := range paths {
		m, merr := p.pptxLoadMaster(mp)
		if merr != nil {
			return nil, merr
		}
		if m == nil {
			continue
		}
		ts, terr := p.pptxLoadThemeChecked(m.themePath)
		if terr != nil {
			return nil, terr
		}
		var th *themeData
		var pubTheme *Theme
		if ts != nil && ts.theme != nil {
			th = ts.theme
			pubTheme = publicThemeFromData(ts.theme)
		}
		var mBg *ScenePaint
		var mBgRef *SlideBackgroundRef
		if m.bg.present {
			if m.bg.hasRef {
				mBgRef = pptxBgRefToPublic(m.bg, th, m.clrMap)
			}
			if m.bg.hasFill {
				bp, _, _, _, _, _ := p.pptxResolveBackgroundPaint(m.bg, ts, m.clrMap)
				mBg = cloneScenePaintPtr(bp)
			}
		}
		var elemErr error
		mOrderMap := make(map[*pptxRawElement]int, len(m.elements))
		for idx, el := range m.elements {
			if el != nil {
				mOrderMap[el] = idx
			}
		}
		mPHs := make([]*SlideElement, 0, len(m.placeholders))
		for _, ph := range m.placeholders {
			if res := p.pptxResolveElementWithErr(0, ph, m, nil, ts, m.clrMap, nil, &elemErr); res != nil {
				cp := pptxCloneElementPtr(&res.model)
				if ord, ok := mOrderMap[ph]; ok {
					cp.spTreeOrder = ord
					cp.hasSpTreeOrder = true
				}
				mPHs = append(mPHs, cp)
			}
			if elemErr != nil {
				return nil, elemErr
			}
		}
		var mDecor []SlideElement
		for idx, el := range m.elements {
			if el == nil || el.hasPH {
				continue
			}
			if res := p.pptxResolveElementWithErr(0, el, m, nil, ts, m.clrMap, nil, &elemErr); res != nil {
				cp := pptxCloneElement(res.model)
				cp.spTreeOrder = idx
				cp.hasSpTreeOrder = true
				mDecor = append(mDecor, cp)
			}
			if elemErr != nil {
				return nil, elemErr
			}
		}
		timMaxD, timMaxN := p.pptxTimingCloneLimits()
		layouts := make([]*SlideLayout, 0, len(m.layoutPaths))
		for _, lp := range m.layoutPaths {
			ly, lerr := p.pptxLoadLayout(lp)
			if lerr != nil {
				return nil, lerr
			}
			if ly == nil {
				continue
			}
			lyTS := ts
			var lyThemeOvr *Theme
			if ly.themeOvrPath != "" {
				ovrBytes, rerr := p.pkg.readXMLPartMCE(ly.themeOvrPath)
				if pptxIsFatalPartErr(rerr, p.strict) {
					return nil, rerr
				}
				if rerr == nil && len(ovrBytes) > 0 {
					if verr := pptxValidateXMLWellFormed(ovrBytes, ly.themeOvrPath); verr != nil {
						return nil, verr
					}
					lyThemeOvr = pptxParseThemeOverridePublic(ovrBytes)
				}
				var oerr error
				lyTS, oerr = p.pptxApplyThemeOverrideChecked(lyTS, ly.themeOvrPath)
				if oerr != nil {
					return nil, oerr
				}
			}
			lyClrMap := make(map[string]string, len(m.clrMap))
			for k, v := range m.clrMap {
				lyClrMap[k] = v
			}
			var lyClrOvr map[string]string
			if ly.hasClrOvr {
				lyClrOvr = pptxCloneStringMap(ly.clrOvr)
				for k, v := range ly.clrOvr {
					lyClrMap[k] = v
				}
			}
			var lyTh *themeData
			if lyTS != nil {
				lyTh = lyTS.theme
			}
			var lyBg *ScenePaint
			var lyBgRef *SlideBackgroundRef
			if ly.bg.present {
				if ly.bg.hasRef {
					lyBgRef = pptxBgRefToPublic(ly.bg, lyTh, lyClrMap)
				}
				if ly.bg.hasFill {
					bp, _, _, _, _, _ := p.pptxResolveBackgroundPaint(ly.bg, lyTS, lyClrMap)
					lyBg = cloneScenePaintPtr(bp)
				}
			}
			lyOrderMap := make(map[*pptxRawElement]int, len(ly.elements))
			for idx, el := range ly.elements {
				if el != nil {
					lyOrderMap[el] = idx
				}
			}
			lyPHs := make([]*SlideElement, 0, len(ly.placeholders))
			for _, ph := range ly.placeholders {
				if res := p.pptxResolveElementWithErr(0, ph, m, nil, lyTS, lyClrMap, nil, &elemErr); res != nil {
					cp := pptxCloneElementPtr(&res.model)
					if ord, ok := lyOrderMap[ph]; ok {
						cp.spTreeOrder = ord
						cp.hasSpTreeOrder = true
					}
					lyPHs = append(lyPHs, cp)
				}
				if elemErr != nil {
					return nil, elemErr
				}
			}
			var lyDecor []SlideElement
			for idx, el := range ly.elements {
				if el == nil || el.hasPH {
					continue
				}
				if res := p.pptxResolveElementWithErr(0, el, m, nil, lyTS, lyClrMap, nil, &elemErr); res != nil {
					cp := pptxCloneElement(res.model)
					cp.spTreeOrder = idx
					cp.hasSpTreeOrder = true
					lyDecor = append(lyDecor, cp)
				}
				if elemErr != nil {
					return nil, elemErr
				}
			}
			var showMasterPtr *bool
			if ly.hasShowMasterSp {
				v := ly.showMasterSp
				showMasterPtr = &v
			}
			var lyExtAll []byte
			lyExtAll = append(lyExtAll, ly.extLstXML...)
			lyExtAll = append(lyExtAll, ly.cSldExtLstXML...)
			lyExtRels := p.pptxCollectRawRels(ly.partPath, lyExtAll)
			lyExtParts, rpErr := p.pptxCollectRawParts(ly.partPath, lyExtRels)
			if rpErr != nil {
				return nil, rpErr
			}
			layouts = append(layouts, &SlideLayout{
				Name:                            ly.name,
				Type:                            ly.layoutType,
				MatchingName:                    ly.matchingName,
				Background:                      lyBg,
				BackgroundRef:                   lyBgRef,
				ColorMapOverride:                lyClrOvr,
				ResetColorMap:                   ly.resetClrMap,
				ThemeOverride:                   lyThemeOvr,
				ShowMasterShapes:                showMasterPtr,
				ShowMasterPlaceholderAnimations: pptxCloneBoolPtr(ly.showMasterPhAnim),
				UserDrawn:                       pptxCloneBoolPtr(ly.userDrawn),
				HeaderFooter:                    pptxHFToPublic(ly.hf),
				Guides:                          pptxCloneGuides(ly.guides),
				Placeholders:                    lyPHs,
				Elements:                        lyDecor,
				Transition:                      pptxCloneTransition(ly.transition),
				Animations:                      pptxCloneAnimations(ly.animations),
				TimingRoot:                      pptxCloneTimeNodePtrWithLimits(ly.timingRoot, timMaxD, timMaxN),
				BuildList:                       pptxCloneBuildList(ly.buildList),
				partPath:                        ly.partPath,
				themeOvrPath:                    ly.themeOvrPath,
				rawXML:                          bytes.Clone(ly.rawXML),
				extLstXML:                       bytes.Clone(ly.extLstXML),
				cSldExtLstXML:                   bytes.Clone(ly.cSldExtLstXML),
				extRels:                         lyExtRels,
				extParts:                        lyExtParts,
			})
		}
		var mExtAll []byte
		mExtAll = append(mExtAll, m.extLstXML...)
		mExtAll = append(mExtAll, m.cSldExtLstXML...)
		mExtRels := p.pptxCollectRawRels(m.partPath, mExtAll)
		mExtParts, rpErr := p.pptxCollectRawParts(m.partPath, mExtRels)
		if rpErr != nil {
			return nil, rpErr
		}
		masters = append(masters, &SlideMaster{
			Name:          m.name,
			Theme:         pubTheme,
			ColorMap:      pptxCloneStringMap(m.clrMap),
			Background:    mBg,
			BackgroundRef: mBgRef,
			TitleStyle:    pptxListStyleToPublicWithPkg(m.titleStyle, th, m.clrMap, p.pkg, m.partPath),
			BodyStyle:     pptxListStyleToPublicWithPkg(m.bodyStyle, th, m.clrMap, p.pkg, m.partPath),
			OtherStyle:    pptxListStyleToPublicWithPkg(m.otherStyle, th, m.clrMap, p.pkg, m.partPath),
			HeaderFooter:  pptxHFToPublic(m.hf),
			Guides:        pptxCloneGuides(m.guides),
			Layouts:       layouts,
			Placeholders:  mPHs,
			Elements:      mDecor,
			Transition:    pptxCloneTransition(m.transition),
			Animations:    pptxCloneAnimations(m.animations),
			TimingRoot:    pptxCloneTimeNodePtrWithLimits(m.timingRoot, timMaxD, timMaxN),
			BuildList:     pptxCloneBuildList(m.buildList),
			partPath:      m.partPath,
			themePath:     m.themePath,
			rawXML:        bytes.Clone(m.rawXML),
			extLstXML:     bytes.Clone(m.extLstXML),
			cSldExtLstXML: bytes.Clone(m.cSldExtLstXML),
			extRels:       mExtRels,
			extParts:      mExtParts,
		})
	}
	return masters, nil
}

// pptxBuildPublicNotesMaster 解析并构造备注母版导出模型
// 返回: *SlideNotesMaster 备注母版模型指针，无备注母版时返回nil, error 读取或解析错误
func (p *pptxProvider) pptxBuildPublicNotesMaster() (*SlideNotesMaster, error) {
	if p.notesMasterPath == "" {
		return nil, nil
	}
	rawData, err := p.pkg.readPart(p.notesMasterPath)
	if err != nil {
		if pptxIsFatalPartErr(err, p.strict) {
			return nil, err
		}
		return nil, nil
	}
	if len(rawData) == 0 {
		return nil, nil
	}
	data, merr := p.pptxPreprocessMCE(rawData, mceWithPreserveAC(pptxShouldPreserveAC))
	if merr != nil {
		return nil, merr
	}
	nmPath := pptxExactPartPath(p.pkg, p.notesMasterPath)
	nmLim := p.pptxLimitsFor(nmPath, nil)
	clrMap := pptxCloneStringMap(pptxDefaultClrMap)
	var hf pptxHFVisibility
	var bg pptxBackground
	var notesStyle pptxListStyle
	var elems []*pptxRawElement
	var nmExtLst, nmCSldExtLst []byte
	inCSld := false
	cSldDepth := 0
	sc := newStrictXMLScanner(data)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if inCSld && sc.kind == xmlStart {
				cSldDepth++
			}
			switch string(sc.local) {
			case "cSld":
				if sc.kind == xmlStart {
					inCSld = true
					cSldDepth = 1
				}
			case "clrMap":
				clrMap = pptxScanClrMap(sc)
			case "hf":
				hf = pptxMergeHFVisibility(hf, pptxScanHFVisibility(sc))
			case "bg":
				if sc.kind == xmlStart {
					bg = pptxScanBackground(sc, nmPath)
					if inCSld {
						cSldDepth--
					}
				}
			case "spTree":
				if sc.kind == xmlStart {
					elems = pptxScanShapeTreeWithLimits(sc, nmPath, nmLim)
					if inCSld {
						cSldDepth--
					}
				}
			case "notesStyle":
				if sc.kind == xmlStart {
					notesStyle = pptxScanListStyle(sc)
				}
			case "extLst":
				if sc.kind == xmlStart {
					rawExt, _ := pptxScanExtLstPreserving(sc, nil)
					if inCSld {
						if len(rawExt) > 0 {
							nmCSldExtLst = append(nmCSldExtLst, rawExt...)
						}
						cSldDepth--
					} else if len(rawExt) > 0 {
						nmExtLst = append(nmExtLst, rawExt...)
					}
				}
			}
		case xmlEnd:
			if inCSld {
				cSldDepth--
				if cSldDepth <= 0 {
					inCSld = false
					cSldDepth = 0
				}
			}
		}
	}
	if sc.strictErr != nil {
		return nil, fmt.Errorf("malformed notesMaster xml %q: %w", nmPath, sc.strictErr)
	}
	themePath := pptxFindRelBySuffix(p.pkg, nmPath, relTypeTheme, "/theme")
	var ts *pptxThemeStyle
	var th *themeData
	var pubTheme *Theme
	if themePath != "" {
		var terr error
		ts, terr = p.pptxLoadThemeChecked(themePath)
		if terr != nil {
			return nil, terr
		}
		if ts != nil && ts.theme != nil {
			th = ts.theme
			pubTheme = publicThemeFromData(ts.theme)
		}
	}
	var bgPaint *ScenePaint
	var bgRef *SlideBackgroundRef
	if bg.present {
		if bg.hasRef {
			bgRef = pptxBgRefToPublic(bg, th, clrMap)
		}
		if bg.hasFill {
			bp, _, _, _, _, _ := p.pptxResolveBackgroundPaintWithBounds(bg, p.pptxNotesBounds(), ts, clrMap)
			bgPaint = cloneScenePaintPtr(bp)
		}
	}
	var phs []*SlideElement
	var decor []SlideElement
	var elemErr error
	for _, el := range elems {
		if el == nil {
			continue
		}
		res := p.pptxResolveElementWithErr(0, el, nil, nil, ts, clrMap, nil, &elemErr)
		if elemErr != nil {
			return nil, elemErr
		}
		if res == nil {
			continue
		}
		if el.hasPH {
			phs = append(phs, pptxCloneElementPtr(&res.model))
		} else {
			decor = append(decor, pptxCloneElement(res.model))
		}
	}
	var nmExtAll []byte
	nmExtAll = append(nmExtAll, nmExtLst...)
	nmExtAll = append(nmExtAll, nmCSldExtLst...)
	nmExtRels := p.pptxCollectRawRels(nmPath, nmExtAll)
	nmExtParts, rpErr := p.pptxCollectRawParts(nmPath, nmExtRels)
	if rpErr != nil {
		return nil, rpErr
	}
	return &SlideNotesMaster{
		Theme:         pubTheme,
		ColorMap:      clrMap,
		Background:    bgPaint,
		BackgroundRef: bgRef,
		HeaderFooter:  pptxHFToPublic(hf),
		NotesStyle:    pptxListStyleToPublicWithPkg(notesStyle, th, clrMap, p.pkg, nmPath),
		Placeholders:  phs,
		Elements:      decor,
		partPath:      nmPath,
		themePath:     themePath,
		rawXML:        bytes.Clone(rawData),
		extLstXML:     nmExtLst,
		cSldExtLstXML: nmCSldExtLst,
		extRels:       nmExtRels,
		extParts:      nmExtParts,
	}, nil
}

// pptxBuildPublicHandoutMaster 解析并构造讲义母版导出模型
// 返回: *SlideHandoutMaster 讲义母版模型指针，无讲义母版时返回nil, error 读取或解析错误
func (p *pptxProvider) pptxBuildPublicHandoutMaster() (*SlideHandoutMaster, error) {
	if p.handoutMasterPath == "" {
		return nil, nil
	}
	rawData, err := p.pkg.readPart(p.handoutMasterPath)
	if err != nil {
		if pptxIsFatalPartErr(err, p.strict) {
			return nil, err
		}
		return nil, nil
	}
	if len(rawData) == 0 {
		return nil, nil
	}
	data, merr := p.pptxPreprocessMCE(rawData, mceWithPreserveAC(pptxShouldPreserveAC))
	if merr != nil {
		return nil, merr
	}
	hmPath := pptxExactPartPath(p.pkg, p.handoutMasterPath)
	hmLim := p.pptxLimitsFor(hmPath, nil)
	clrMap := pptxCloneStringMap(pptxDefaultClrMap)
	var hf pptxHFVisibility
	var bg pptxBackground
	var elems []*pptxRawElement
	var hmExtLst, hmCSldExtLst []byte
	inCSld := false
	cSldDepth := 0
	sc := newStrictXMLScanner(data)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if inCSld && sc.kind == xmlStart {
				cSldDepth++
			}
			switch string(sc.local) {
			case "cSld":
				if sc.kind == xmlStart {
					inCSld = true
					cSldDepth = 1
				}
			case "clrMap":
				clrMap = pptxScanClrMap(sc)
			case "hf":
				hf = pptxMergeHFVisibility(hf, pptxScanHFVisibility(sc))
			case "bg":
				if sc.kind == xmlStart {
					bg = pptxScanBackground(sc, hmPath)
					if inCSld {
						cSldDepth--
					}
				}
			case "spTree":
				if sc.kind == xmlStart {
					elems = pptxScanShapeTreeWithLimits(sc, hmPath, hmLim)
					if inCSld {
						cSldDepth--
					}
				}
			case "extLst":
				if sc.kind == xmlStart {
					rawExt, _ := pptxScanExtLstPreserving(sc, nil)
					if inCSld {
						if len(rawExt) > 0 {
							hmCSldExtLst = append(hmCSldExtLst, rawExt...)
						}
						cSldDepth--
					} else if len(rawExt) > 0 {
						hmExtLst = append(hmExtLst, rawExt...)
					}
				}
			}
		case xmlEnd:
			if inCSld {
				cSldDepth--
				if cSldDepth <= 0 {
					inCSld = false
					cSldDepth = 0
				}
			}
		}
	}
	if sc.strictErr != nil {
		return nil, fmt.Errorf("malformed handoutMaster xml %q: %w", hmPath, sc.strictErr)
	}
	themePath := pptxFindRelBySuffix(p.pkg, hmPath, relTypeTheme, "/theme")
	var ts *pptxThemeStyle
	var th *themeData
	var pubTheme *Theme
	if themePath != "" {
		var terr error
		ts, terr = p.pptxLoadThemeChecked(themePath)
		if terr != nil {
			return nil, terr
		}
		if ts != nil && ts.theme != nil {
			th = ts.theme
			pubTheme = publicThemeFromData(ts.theme)
		}
	}
	var bgPaint *ScenePaint
	var bgRef *SlideBackgroundRef
	if bg.present {
		if bg.hasRef {
			bgRef = pptxBgRefToPublic(bg, th, clrMap)
		}
		if bg.hasFill {
			bp, _, _, _, _, _ := p.pptxResolveBackgroundPaintWithBounds(bg, p.pptxNotesBounds(), ts, clrMap)
			bgPaint = cloneScenePaintPtr(bp)
		}
	}
	var phs []*SlideElement
	var decor []SlideElement
	var elemErr error
	for _, el := range elems {
		if el == nil {
			continue
		}
		res := p.pptxResolveElementWithErr(0, el, nil, nil, ts, clrMap, nil, &elemErr)
		if elemErr != nil {
			return nil, elemErr
		}
		if res == nil {
			continue
		}
		if el.hasPH {
			phs = append(phs, pptxCloneElementPtr(&res.model))
		} else {
			decor = append(decor, pptxCloneElement(res.model))
		}
	}
	var hmExtAll []byte
	hmExtAll = append(hmExtAll, hmExtLst...)
	hmExtAll = append(hmExtAll, hmCSldExtLst...)
	hmExtRels := p.pptxCollectRawRels(hmPath, hmExtAll)
	hmExtParts, rpErr := p.pptxCollectRawParts(hmPath, hmExtRels)
	if rpErr != nil {
		return nil, rpErr
	}
	return &SlideHandoutMaster{
		Theme:         pubTheme,
		ColorMap:      clrMap,
		Background:    bgPaint,
		BackgroundRef: bgRef,
		HeaderFooter:  pptxHFToPublic(hf),
		Placeholders:  phs,
		Elements:      decor,
		partPath:      hmPath,
		themePath:     themePath,
		rawXML:        bytes.Clone(rawData),
		extLstXML:     hmExtLst,
		cSldExtLstXML: hmCSldExtLst,
		extRels:       hmExtRels,
		extParts:      hmExtParts,
	}, nil
}

// pptxBuildPublicThemeVariants 从演示文稿OPC包解析themeVariants/themeVariantManager.xml及其关联主题变体列表
// 返回: []ThemeVariant 解析得到的主题变体切片, error 读取或解析错误
func (p *pptxProvider) pptxBuildPublicThemeVariants() ([]ThemeVariant, error) {
	if p == nil || p.pkg == nil {
		return nil, nil
	}
	mgrPath := ""
	if p.presPath != "" {
		mgrPath = pptxFindRelBySuffix(p.pkg, p.presPath, pptxRelTypeThemeVariantManager, "/themeVariantManager")
	}
	if mgrPath == "" {
		for _, pt := range p.pkg.listParts() {
			low := strings.ToLower(cleanOPCPartPath(pt))
			if strings.HasSuffix(low, "/themevariantmanager.xml") || low == "themevariantmanager.xml" {
				mgrPath = cleanOPCPartPath(pt)
				break
			}
		}
	}
	if mgrPath == "" {
		return nil, nil
	}
	data, err := p.pkg.readXMLPartMCE(mgrPath)
	if err != nil {
		if pptxIsFatalPartErr(err, p.strict) {
			return nil, err
		}
		return nil, nil
	}
	if len(data) == 0 {
		return nil, nil
	}
	sc := newStrictXMLScanner(data)
	var out []ThemeVariant
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("themeVariant") {
			name := sc.attrValue("name")
			vid := sc.attrValue("vid")
			wPt := 0.0
			hPt := 0.0
			if v, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok && v > 0 {
				wPt = emuToPt(v)
			}
			if v, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok && v > 0 {
				hPt = emuToPt(v)
			}
			rid := sc.attrValue("id")
			var th *Theme
			if rid != "" {
				if target, ok := p.pkg.resolveRel(mgrPath, rid); ok && target != "" {
					if themePart := pptxFindRelBySuffix(p.pkg, target, relTypeTheme, "/theme"); themePart != "" {
						if ts, terr := p.pptxLoadThemeChecked(themePart); terr == nil && ts != nil && ts.theme != nil {
							th = publicThemeFromData(ts.theme)
						} else if terr != nil && pptxIsFatalPartErr(terr, p.strict) {
							return nil, terr
						}
					} else if strings.Contains(strings.ToLower(target), "/theme") && strings.HasSuffix(strings.ToLower(target), ".xml") {
						if rawTh, rerr := p.pkg.readPart(target); rerr == nil && len(rawTh) > 0 {
							var mceOpts []mceOption
							if p.pkg != nil && p.pkg.maxDepth != 0 {
								mceOpts = append(mceOpts, mceWithMaxDepth(p.pkg.maxDepth))
							}
							pt, perr := parseThemeXMLWithOpts(rawTh, mceOpts...)
							if perr == nil {
								th = pt
							} else if pptxIsFatalPartErr(perr, p.strict) {
								return nil, perr
							}
						} else if rerr != nil && pptxIsFatalPartErr(rerr, p.strict) {
							return nil, rerr
						}
					}
				}
			}
			out = append(out, ThemeVariant{
				Name:   name,
				ID:     vid,
				Width:  wPt,
				Height: hPt,
				Theme:  th,
			})
		}
	}
	if sc.strictErr != nil && p.strict {
		return nil, fmt.Errorf("malformed themeVariantManager xml %q: %w", mgrPath, sc.strictErr)
	}
	return out, nil
}

// pptxBuildPresentationContext 携带上下文汇总全部幻灯片与演示文稿元数据并深拷贝为导出Presentation模型
// 入参: ctx 取消上下文, props 文档核心与扩展属性
// 返回: *Presentation 深拷贝后的导出演示文稿模型, error 取消或幻灯片解析错误
func (p *pptxProvider) pptxBuildPresentationContext(ctx context.Context, props DocumentProperties) (*Presentation, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	var embFonts []PresentationEmbeddedFont
	if len(p.embeddedFonts) > 0 {
		p.pptxLoadEmbeddedFontBytes()
		embFonts = make([]PresentationEmbeddedFont, 0, len(p.embeddedFonts))
		for _, ef := range p.embeddedFonts {
			if len(ef.data) == 0 {
				continue
			}
			embFonts = append(embFonts, PresentationEmbeddedFont{
				Family: ef.family,
				Style:  ef.style,
				Data:   bytes.Clone(ef.data),
			})
		}
	}
	pubTheme, err := p.pptxBuildPublicTheme()
	if err != nil {
		return nil, err
	}
	pubThemeVariants, err := p.pptxBuildPublicThemeVariants()
	if err != nil {
		return nil, err
	}
	pubMasters, err := p.pptxBuildPublicMasters()
	if err != nil {
		return nil, err
	}
	pubNotesMaster, err := p.pptxBuildPublicNotesMaster()
	if err != nil {
		return nil, err
	}
	pubHandoutMaster, err := p.pptxBuildPublicHandoutMaster()
	if err != nil {
		return nil, err
	}
	pubPresProps := pptxClonePresPropsPtr(p.presProps)
	pubViewProps := pptxCloneViewPropsPtr(p.viewProps)
	pubTableStyles := pptxCloneTableStyles(p.publicTableStyles)
	pubSections := pptxCloneSections(p.sections)
	pubCustShows := pptxCloneCustomShows(p.customShows)
	var defTh *themeData
	if pubTheme != nil {
		defTh = themeDataFromPublic(pubTheme)
	}
	pubDefTxStyle := pptxListStyleToPublicWithPkg(p.defaultTxStyle, defTh, pptxDefaultClrMap, p.pkg, p.presPath)
	pres := &Presentation{
		Width:                               p.width,
		Height:                              p.height,
		SlideSizeType:                       p.slideSizeType,
		NotesWidth:                          p.notesWidth,
		NotesHeight:                         p.notesHeight,
		FirstSlideNum:                       p.firstSlideNum,
		HasFirstSlideNum:                    p.hasFirstSlideNum,
		ShowSpecialPlaceholdersOnTitleSlide: pptxCloneBoolPtr(p.showSpecialPlsOnTitleSld),
		RTL:                                 p.presRTL,
		StrictFirstAndLastChars:             pptxCloneBoolPtr(p.strictFirstAndLastChars),
		Properties:                          props,
		Theme:                               pubTheme,
		ThemeVariants:                       pubThemeVariants,
		Protection:                          pptxCloneProtectionPtr(p.protection),
		Masters:                             pubMasters,
		NotesMaster:                         pubNotesMaster,
		HandoutMaster:                       pubHandoutMaster,
		DefaultTextStyle:                    pubDefTxStyle,
		PresentationProperties:              pubPresProps,
		ViewProperties:                      pubViewProps,
		TableStyles:                         pubTableStyles,
		DefaultTableStyleID:                 p.defaultTblStyleID,
		Sections:                            pubSections,
		CustomShows:                         pubCustShows,
		EmbeddedFonts:                       embFonts,
		Slides:                              make([]*Slide, len(p.slidePaths)),
		srcPkg:                              p.pkg,
		srcPresPath:                         p.presPath,
		origThemeSnap:                       pptxThemeFingerprint(pubTheme),
		origThemeVarsSnap:                   pptxThemeVariantsFingerprint(pubThemeVariants),
		origMastersSnap:                     pptxMastersFingerprint(pubMasters),
		origDefTxStyleSnap:                  pptxDefaultTextStyleFingerprint(pubDefTxStyle),
		origTableStylesSnap:                 pptxTableStylesFingerprint(pubTableStyles, p.defaultTblStyleID),
		origPresPropsSnap:                   pptxPresPropsFingerprint(pubPresProps),
		origViewPropsSnap:                   pptxViewPropsFingerprint(pubViewProps),
		origSectionsSnap:                    pptxSectionsFingerprint(pubSections),
		origCustShowsSnap:                   pptxCustomShowsFingerprint(pubCustShows),
		origNotesMasterSnap:                 pptxNotesMasterFingerprint(pubNotesMaster),
		origHandoutMasterSnap:               pptxHandoutMasterFingerprint(pubHandoutMaster),
		hasOrigMetaSnap:                     true,
		directFont:                          &pptxDirectFontState{},
		extLstXML:                           bytes.Clone(p.presExtLstXML),
		extRels:                             append([]opcRel(nil), p.presExtRels...),
		extParts:                            pptxCloneRawParts(p.presExtParts),
	}
	for _, m := range pres.Masters {
		if m != nil {
			m.owner = pres
		}
	}
	timMaxD, timMaxN := p.pptxTimingCloneLimits()
	for i := range p.slidePaths {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		parsed, err := p.pptxLoadSlide(i)
		if err != nil {
			return nil, err
		}
		sl, serr := p.pptxEnsureSlideModel(parsed)
		if serr != nil {
			return nil, serr
		}
		clonedSlide := pptxCloneSlidePtrWithTimingLimits(sl, timMaxD, timMaxN)
		if clonedSlide != nil {
			clonedSlide.owner = pres
		}
		pres.Slides[i] = clonedSlide
	}
	return pres, nil
}
