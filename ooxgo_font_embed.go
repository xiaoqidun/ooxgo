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
	"encoding/binary"
	"fmt"
	"math"
	"sort"
	"strings"
	"unicode"

	basefont "github.com/xiaoqidun/ooxgo/internal/base/font"
)

// 内嵌字体输出容器格式枚举常量
const (
	// FontEmbedSFNT 表示输出明文标准SFNT(TTF/OTF)单字面字节
	FontEmbedSFNT FontEmbedFormat = iota
	// FontEmbedEOT 表示封装为W3C EOT v2.2容器（PowerPoint原生嵌入格式）
	FontEmbedEOT
	// FontEmbedODTTF 表示按ECMA-376 GUID逆序异或混淆为ODTTF（Word原生嵌入格式）
	FontEmbedODTTF
)

// 内嵌字体默认回退族键与解包校验安全上限常量
const (
	fontEmbedDefaultFamilyKey = "*"
	fontEmbedMaxTTCFaceBytes  = 128 << 20
)

// fontEmbedAutoNumRuneSets 定义各自动编号格式实际可能生成的字符闭包模板
var (
	fontEmbedAutoNumRuneSets = map[string]string{
		"arabic":   "0123456789.()- ",
		"alpha":    "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ.()- ",
		"roman":    "ivxlcdmIVXLCDM.()- ",
		"chinese":  "零一二三四五六七八九十百千万亿、.()（） ",
		"japanese": "アイウエオカキクケコサシスセソタチツテトナニヌネノハヒフヘホマミムメモヤユヨラリルレロワヲン、.() ",
		"korean":   "가나다라마바사아자차카타파하.() ",
		"thai":     "กขคฆงจฉชซฌญฎฏฐฑฒณดตถทธนบปผฝพฟภมยรลวศษสหฬอฮ๐๑๒๓๔๕๖๗๘๙.() ",
		"hindi":    "०१२३४५६७८९.() ",
		"circle":   "①②③④⑤⑥⑦⑧⑨⑩⑪⑫⑬⑭⑮⑯⑰⑱⑲⑳",
	}
	fontEmbedLatinLigatureRunes = map[rune]string{
		'f': "fil\uFB00\uFB01\uFB02\uFB03\uFB04",
	}
	fontEmbedVertPunctPairs = map[rune]rune{
		'(': '︵', ')': '︶', '（': '︵', '）': '︶',
		'[': '﹇', ']': '﹈', '【': '︻', '】': '︼',
		'《': '︽', '》': '︾', '〈': '︿', '〉': '﹀',
		'「': '﹁', '」': '﹂', '『': '﹃', '』': '﹄',
		'—': '︱', '…': '︙', '、': '︑', '。': '︒', '，': '︐', '：': '︓', '；': '︔',
	}
)

// FontEmbedFormat 表示统一字体嵌入服务的目标容器格式
type FontEmbedFormat uint8

// FontEmbedOptions 配置统一字体子集化、TTC字面选择、GSUB闭包、容器混淆与解包体积上限（零值自动匹配TTC并默认开启子集化与GSUB闭包；MaxTTCFaceBytes为0默认128MiB，负值不限）
type FontEmbedOptions struct {
	Family             string
	Style              string
	FaceIndex          *int
	Format             FontEmbedFormat
	ObfuscateGUID      string
	XORCompressEOT     bool
	DisableSubset      bool
	DisableGSUBClosure bool
	MaxTTCFaceBytes    int64
}

// FontEmbedResult 描述统一字体子集化与容器封装后的产物字节及实际生效元数据
type FontEmbedResult struct {
	Data          []byte
	Format        FontEmbedFormat
	FaceIndex     int
	ObfuscateGUID string
}

// DocumentFontInfo 描述单个文档或字体二进制中检视出的字体元数据、用字统计与表特征
type DocumentFontInfo struct {
	Family        string
	Style         string
	FullName      string
	FaceIndex     int
	Format        string
	GlyphCount    int
	UsedRuneCount int
	ByteSize      int
	HasGSUB       bool
	HasGPOS       bool
	Subset        bool
}

// CollectUsedRunesByFamily 按字体族名分组收集DOCX/XLSX/PPTX文档（正文/母版/表格/SmartArt/Chart/OMML公式/自动编号）实际使用的Unicode字符集合
// 入参: doc 目标文档对象（支持*Presentation、*WordDocument、*Workbook或*Reader）
// 返回: map[string]map[rune]bool 规范化字体族名到用字集合的映射表（键"*"为默认回退全局汇总集）
func CollectUsedRunesByFamily(doc any) map[string]map[rune]bool {
	if doc == nil {
		return make(map[string]map[rune]bool)
	}
	switch v := doc.(type) {
	case *Presentation:
		return fontEmbedCollectPresentationRunesByFamily(v)
	case *WordDocument:
		return fontEmbedCollectWordRunesByFamily(v)
	case *Workbook:
		return fontEmbedCollectWorkbookRunesByFamily(v)
	case *Reader:
		if v == nil {
			return make(map[string]map[rune]bool)
		}
		switch v.Format() {
		case FormatPPTX:
			if p, err := v.Presentation(); err == nil {
				return fontEmbedCollectPresentationRunesByFamily(p)
			}
		case FormatDOCX:
			if d, err := v.Word(); err == nil {
				return fontEmbedCollectWordRunesByFamily(d)
			}
		case FormatXLSX:
			if wb, err := v.Workbook(); err == nil {
				return fontEmbedCollectWorkbookRunesByFamily(wb)
			}
		}
	}
	return make(map[string]map[rune]bool)
}

// SubsetFontForEmbed 携带上下文统一执行EOT/ODTTF解包、TTC真实faceIndex定位、GSUB闭包真子集化与目标容器封装/混淆
// 入参: ctx 取消上下文, data 源字体字节（支持TTF/OTF/TTC/EOT/ODTTF）, usedRunes 需保留的Unicode字符集合, opts 可选嵌入与子集化配置（零值即自动匹配TTC、开启GSUB闭包子集化并输出SFNT）
// 返回: *FontEmbedResult 包含目标格式字节、生效字面索引与ODTTF解混淆GUID的结果对象, error 参数、取消、解包、子集化或封装错误
func SubsetFontForEmbed(ctx context.Context, data []byte, usedRunes map[rune]bool, opts ...FontEmbedOptions) (*FontEmbedResult, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if len(data) == 0 {
		return nil, ErrNilArgument
	}
	var cfg FontEmbedOptions
	if len(opts) > 0 {
		cfg = opts[0]
	}
	sfnt, _, err := fontEmbedUnwrapToSFNT(data, cfg.ObfuscateGUID, cfg.MaxTTCFaceBytes)
	if err != nil {
		return nil, err
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	explicitIdx := -1
	if cfg.FaceIndex != nil {
		explicitIdx = *cfg.FaceIndex
	}
	selectedFaceIdx := fontEmbedSelectTTCFaceIndex(sfnt, cfg.Family, cfg.Style, explicitIdx)
	faceIdx := selectedFaceIdx
	workSFNT := sfnt
	var reusedTables map[string][]byte
	if !cfg.DisableSubset && len(usedRunes) > 0 {
		tables, sfntTag, terr := basefont.FileTablesAndTag(sfnt, faceIdx)
		if terr != nil {
			return nil, terr
		}
		effRunes := usedRunes
		if !cfg.DisableGSUBClosure {
			effRunes = fontEmbedExpandGSUBRunesFromTables(tables, usedRunes)
		}
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		sub, serr := basefont.SubsetSFNTFaceTablesAtCoordsWithLimit(sfnt, faceIdx, tables, sfntTag, effRunes, nil, cfg.MaxTTCFaceBytes)
		if serr != nil {
			return nil, serr
		}
		workSFNT = sub
		faceIdx = 0
	} else if len(sfnt) >= 4 && string(sfnt[:4]) == "ttcf" {
		single, eerr := fontEmbedExtractTTCFaceWithLimit(sfnt, faceIdx, cfg.MaxTTCFaceBytes)
		if eerr != nil {
			return nil, eerr
		}
		workSFNT = single
		faceIdx = 0
	} else if cfg.Format == FontEmbedEOT {
		reusedTables, _, _ = basefont.FileTablesAndTag(sfnt, 0)
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	switch cfg.Format {
	case FontEmbedEOT:
		var encoded []byte
		var eerr error
		if reusedTables != nil && faceIdx == 0 {
			encoded, eerr = basefont.EncodeEOTWithTables(workSFNT, reusedTables, cfg.Family, cfg.XORCompressEOT)
		} else {
			encoded, eerr = basefont.EncodeEOTFaceWithOptions(workSFNT, faceIdx, cfg.Family, cfg.XORCompressEOT)
		}
		if eerr != nil {
			return nil, eerr
		}
		return &FontEmbedResult{
			Data:      encoded,
			Format:    FontEmbedEOT,
			FaceIndex: selectedFaceIdx,
		}, nil
	case FontEmbedODTTF:
		guid := strings.TrimSpace(cfg.ObfuscateGUID)
		if guid == "" {
			guid = generateOPCItemUUID()
		}
		obf, oerr := basefont.ObfuscateODTTF(workSFNT, guid)
		if oerr != nil {
			return nil, oerr
		}
		return &FontEmbedResult{
			Data:          obf,
			Format:        FontEmbedODTTF,
			FaceIndex:     selectedFaceIdx,
			ObfuscateGUID: guid,
		}, nil
	default:
		return &FontEmbedResult{
			Data:      bytes.Clone(workSFNT),
			Format:    FontEmbedSFNT,
			FaceIndex: selectedFaceIdx,
		}, nil
	}
}

// InspectDocumentFonts 检视DOCX/XLSX/PPTX文档对象或Reader中声明的全部内嵌字体及已引用字体元数据
// 入参: doc 目标文档（支持*Presentation、*WordDocument、*Workbook、*Reader或原始字体字节[]byte）
// 返回: []DocumentFontInfo 字体元数据切片, error 参数或解析错误
func InspectDocumentFonts(doc any) ([]DocumentFontInfo, error) {
	if doc == nil {
		return nil, ErrNilArgument
	}
	switch v := doc.(type) {
	case []byte:
		return InspectFontData(v, "", "", "")
	case *Presentation:
		if v == nil {
			return nil, ErrNilArgument
		}
		var out []DocumentFontInfo
		for _, ef := range v.EmbeddedFonts {
			infos, err := InspectFontData(ef.Data, ef.Family, ef.Style, "")
			if err != nil || len(infos) == 0 {
				out = append(out, DocumentFontInfo{
					Family:   ef.Family,
					Style:    ef.Style,
					Format:   fontEmbedDetectFormat(ef.Data),
					ByteSize: len(ef.Data),
					Subset:   ef.Subset,
				})
				continue
			}
			for i := range infos {
				infos[i].Subset = ef.Subset
				out = append(out, infos[i])
			}
		}
		return out, nil
	case *WordDocument:
		if v == nil {
			return nil, ErrNilArgument
		}
		var out []DocumentFontInfo
		for _, ef := range v.EmbeddedFonts {
			infos, err := InspectFontData(ef.Data, ef.Family, ef.Style, ef.GUID)
			if err != nil || len(infos) == 0 {
				out = append(out, DocumentFontInfo{
					Family:   ef.Family,
					Style:    ef.Style,
					Format:   fontEmbedDetectFormat(ef.Data),
					ByteSize: len(ef.Data),
					Subset:   ef.Subset,
				})
				continue
			}
			for i := range infos {
				infos[i].Subset = ef.Subset
				out = append(out, infos[i])
			}
		}
		return out, nil
	case *Workbook:
		if v == nil {
			return nil, ErrNilArgument
		}
		byFam := fontEmbedCollectWorkbookRunesByFamily(v)
		out := make([]DocumentFontInfo, 0, len(byFam))
		for fam, runes := range byFam {
			if fam == fontEmbedDefaultFamilyKey || len(runes) == 0 {
				continue
			}
			out = append(out, DocumentFontInfo{
				Family:        fam,
				Style:         "regular",
				Format:        "referenced",
				UsedRuneCount: len(runes),
			})
		}
		sort.Slice(out, func(i, j int) bool {
			return out[i].Family < out[j].Family
		})
		return out, nil
	case *Reader:
		if v == nil {
			return nil, ErrNilArgument
		}
		switch v.Format() {
		case FormatPPTX:
			pres, err := v.Presentation()
			if err != nil {
				return nil, err
			}
			return InspectDocumentFonts(pres)
		case FormatDOCX:
			wd, err := v.Word()
			if err != nil {
				return nil, err
			}
			return InspectDocumentFonts(wd)
		case FormatXLSX:
			wb, err := v.Workbook()
			if err != nil {
				return nil, err
			}
			return InspectDocumentFonts(wb)
		default:
			return nil, ErrUnsupportedFormat
		}
	default:
		return nil, fmt.Errorf("%w: unsupported document type %T", ErrInvalidArgument, doc)
	}
}

// InspectFontData 检视单个字体二进制（支持TTF/OTF/TTC/EOT/ODTTF）中包含的全部字面元数据与OpenType表能力
// 入参: data 字体原始字节, family 外部声明的字体族名（为空时取name表）, style 外部声明的样式名, guid 可选ODTTF混淆密钥
// 返回: []DocumentFontInfo 字面元数据列表, error 格式解析错误
func InspectFontData(data []byte, family, style, guid string) ([]DocumentFontInfo, error) {
	if len(data) == 0 {
		return nil, ErrNilArgument
	}
	sfnt, origFmt, err := fontEmbedUnwrapToSFNT(data, guid, 0)
	if err != nil {
		return nil, err
	}
	faces, err := basefont.ReadFaces(sfnt)
	if err != nil || len(faces) == 0 {
		return nil, fmt.Errorf("%w: failed to read SFNT faces", ErrInvalidArgument)
	}
	out := make([]DocumentFontInfo, 0, len(faces))
	for _, fi := range faces {
		tables, _ := basefont.FileTables(sfnt, fi.Index)
		glyphCnt := 0
		if maxp := tables["maxp"]; len(maxp) >= 6 {
			glyphCnt = int(binary.BigEndian.Uint16(maxp[4:6]))
		}
		fam := fi.Family
		if fam == "" {
			fam = family
		}
		sty := fi.Style
		if sty == "" {
			sty = style
		}
		out = append(out, DocumentFontInfo{
			Family:     fam,
			Style:      sty,
			FullName:   fi.FullName,
			FaceIndex:  fi.Index,
			Format:     origFmt,
			GlyphCount: glyphCnt,
			ByteSize:   len(data),
			HasGSUB:    len(tables["GSUB"]) >= 10,
			HasGPOS:    len(tables["GPOS"]) >= 10,
		})
	}
	return out, nil
}

// fontEmbedAddText 向指定字族与默认回退全局集合写入字符串中的全部Unicode字符
// 入参: byFam 分字族用字映射表, family 目标字体族名, text 文本字符串
func fontEmbedAddText(byFam map[string]map[rune]bool, family, text string) {
	if text == "" {
		return
	}
	all := byFam[fontEmbedDefaultFamilyKey]
	if all == nil {
		all = make(map[rune]bool, 128)
		byFam[fontEmbedDefaultFamilyKey] = all
	}
	key := normalizeFontFamily(family)
	var famSet map[rune]bool
	if key != "" {
		famSet = byFam[key]
		if famSet == nil {
			famSet = make(map[rune]bool, 64)
			byFam[key] = famSet
		}
	}
	for _, r := range text {
		all[r] = true
		if famSet != nil {
			famSet[r] = true
		}
	}
}

// fontEmbedAddAutoNumRunes 按自动编号格式名向指定字族补充可能产生的编号字符集
// 入参: byFam 分字族用字映射表, family 目标字体族名, numType 自动编号类型名
func fontEmbedAddAutoNumRunes(byFam map[string]map[rune]bool, family, numType string) {
	low := strings.ToLower(strings.TrimSpace(numType))
	if low == "" {
		return
	}
	switch {
	case strings.Contains(low, "roman"):
		fontEmbedAddText(byFam, family, fontEmbedAutoNumRuneSets["roman"])
	case strings.Contains(low, "alpha") || strings.Contains(low, "letter"):
		fontEmbedAddText(byFam, family, fontEmbedAutoNumRuneSets["alpha"])
	case strings.Contains(low, "ea") || strings.Contains(low, "chs") || strings.Contains(low, "cht") || strings.Contains(low, "chinese"):
		fontEmbedAddText(byFam, family, fontEmbedAutoNumRuneSets["chinese"])
	case strings.Contains(low, "jpn") || strings.Contains(low, "kana"):
		fontEmbedAddText(byFam, family, fontEmbedAutoNumRuneSets["japanese"])
	case strings.Contains(low, "kor") || strings.Contains(low, "hang"):
		fontEmbedAddText(byFam, family, fontEmbedAutoNumRuneSets["korean"])
	case strings.Contains(low, "thai"):
		fontEmbedAddText(byFam, family, fontEmbedAutoNumRuneSets["thai"])
	case strings.Contains(low, "hindi"):
		fontEmbedAddText(byFam, family, fontEmbedAutoNumRuneSets["hindi"])
	case strings.Contains(low, "circle"):
		fontEmbedAddText(byFam, family, fontEmbedAutoNumRuneSets["circle"])
	default:
		fontEmbedAddText(byFam, family, fontEmbedAutoNumRuneSets["arabic"])
	}
}

// fontEmbedCollectOMMLRunes 递归采集MathFormula内部全部OMML数学符号与文字到数学字族及上下文默认字族
// 入参: byFam 分字族用字映射表, mf 数学公式指针, mathFont 默认数学字体名, fallbackFont 上下文回退字体名
func fontEmbedCollectOMMLRunes(byFam map[string]map[rune]bool, mf *MathFormula, mathFont, fallbackFont string) {
	if mf == nil {
		return
	}
	if mathFont == "" {
		mathFont = ommlDefaultFont
	}
	var walkNode func(n *ommlNode)
	walkNode = func(n *ommlNode) {
		if n == nil {
			return
		}
		fam := n.RunProps.FontFamily
		if fam == "" {
			fam = mathFont
		}
		if n.Text != "" {
			fontEmbedAddText(byFam, fam, n.Text)
			if fallbackFont != "" && !strings.EqualFold(fallbackFont, fam) {
				fontEmbedAddText(byFam, fallbackFont, n.Text)
			}
		}
		walkNode(n.Num)
		walkNode(n.Den)
		walkNode(n.Deg)
		walkNode(n.Base)
		walkNode(n.Sub)
		walkNode(n.Sup)
		walkNode(n.Lim)
		walkNode(n.FuncName)
		for _, ch := range n.Children {
			walkNode(ch)
		}
	}
	if mf.node != nil {
		walkNode(mf.node)
	}
	if len(mf.RawXML) > 0 {
		sc := newXMLScanner(mf.RawXML)
		for sc.next() {
			if sc.kind == xmlStart && sc.isLocal("t") {
				txt := sc.readElementText()
				if txt != "" {
					fontEmbedAddText(byFam, mathFont, txt)
					if fallbackFont != "" {
						fontEmbedAddText(byFam, fallbackFont, txt)
					}
				}
			}
		}
	}
}

// fontEmbedCollectChartRunesByFamily 按字族收集Chart全部标题、图例、坐标轴、分类与系列文本字符
// 入参: byFam 分字族用字映射表, ch 图表模型指针, defFont 默认回退字体名
func fontEmbedCollectChartRunesByFamily(byFam map[string]map[rune]bool, ch *Chart, defFont string) {
	if ch == nil {
		return
	}
	pick := func(st *ChartTextStyle) string {
		if st != nil && st.FontFamily != "" {
			return st.FontFamily
		}
		return defFont
	}
	fontEmbedAddText(byFam, pick(ch.TitleStyle), ch.Title)
	for _, rt := range ch.TitleRichText {
		rf := rt.FontFamily
		if rf == "" {
			rf = pick(ch.TitleStyle)
		}
		fontEmbedAddText(byFam, rf, rt.Text)
	}
	collectAxis := func(ax *ChartAxis, addNums bool) {
		if ax == nil {
			return
		}
		fontEmbedAddText(byFam, pick(ax.TitleStyle), ax.Title)
		for _, rt := range ax.TitleRichText {
			rf := rt.FontFamily
			if rf == "" {
				rf = pick(ax.TitleStyle)
			}
			fontEmbedAddText(byFam, rf, rt.Text)
		}
		if addNums {
			fontEmbedAddText(byFam, pick(ax.TextStyle), "0123456789.,-%+")
		}
	}
	collectAxis(&ch.CategoryAxis, false)
	collectAxis(&ch.ValueAxis, true)
	collectAxis(ch.SecondaryCategoryAxis, false)
	collectAxis(ch.SecondaryValueAxis, true)
	collectAxis(ch.DepthAxis, false)
	legFont := pick(ch.Legend.TextStyle)
	if ch.DataTable != nil && ch.DataTable.TextStyle != nil {
		fontEmbedAddText(byFam, pick(ch.DataTable.TextStyle), "0123456789.,-%+")
	}
	for _, s := range ch.Series {
		fontEmbedAddText(byFam, legFont, s.Name)
		if s.DataLabels != nil {
			dlFont := pick(s.DataLabels.TextStyle)
			fontEmbedAddText(byFam, dlFont, "0123456789.,-%+")
		}
		for _, c := range s.Categories {
			fontEmbedAddText(byFam, defFont, c)
		}
	}
}

// fontEmbedCollectSmartArtRunesByFamily 按XML内实际声明字体收集SmartArt文本字符
// 入参: byFam 分字族用字映射表, sa SmartArt部件包指针, defFont 默认回退字体名
func fontEmbedCollectSmartArtRunesByFamily(byFam map[string]map[rune]bool, sa *SmartArtParts, defFont string) {
	if sa == nil {
		return
	}
	scanXML := func(raw []byte) {
		if len(raw) == 0 {
			return
		}
		sc := newXMLScanner(raw)
		curFont := defFont
		for sc.next() {
			if sc.kind == xmlStart || sc.kind == xmlSelfClose {
				loc := string(sc.local)
				if loc == "latin" || loc == "ea" || loc == "cs" {
					if tf := strings.TrimSpace(sc.attrValue("typeface")); tf != "" && !strings.HasPrefix(tf, "+") {
						curFont = tf
					}
				} else if loc == "t" && sc.kind == xmlStart {
					txt := sc.readElementText()
					if txt != "" {
						fontEmbedAddText(byFam, curFont, txt)
						if defFont != "" && curFont != defFont {
							fontEmbedAddText(byFam, defFont, txt)
						}
					}
				} else if loc == "r" {
					curFont = defFont
				}
			}
		}
	}
	scanXML(sa.DataXML)
	scanXML(sa.DrawingXML)
}

// fontEmbedResolveThemeFontName 解析+mj-lt/+mn-lt/+mj-ea/+mn-ea/+mj-cs/+mn-cs主题字体占位符为真实字体族名
// 入参: raw 原始字体名, th 主题指针
// 返回: string 解析后的真实字体族名
func fontEmbedResolveThemeFontName(raw string, th *Theme) string {
	s := strings.TrimSpace(raw)
	if s == "" || th == nil || !strings.HasPrefix(s, "+") {
		return s
	}
	switch strings.ToLower(s) {
	case "+mj-lt":
		if th.Fonts.Major.Latin != "" {
			return th.Fonts.Major.Latin
		}
	case "+mn-lt":
		if th.Fonts.Minor.Latin != "" {
			return th.Fonts.Minor.Latin
		}
	case "+mj-ea":
		if th.Fonts.Major.EastAsia != "" {
			return th.Fonts.Major.EastAsia
		}
		if th.Fonts.Major.Latin != "" {
			return th.Fonts.Major.Latin
		}
	case "+mn-ea":
		if th.Fonts.Minor.EastAsia != "" {
			return th.Fonts.Minor.EastAsia
		}
		if th.Fonts.Minor.Latin != "" {
			return th.Fonts.Minor.Latin
		}
	case "+mj-cs":
		if th.Fonts.Major.ComplexScript != "" {
			return th.Fonts.Major.ComplexScript
		}
		if th.Fonts.Major.Latin != "" {
			return th.Fonts.Major.Latin
		}
	case "+mn-cs":
		if th.Fonts.Minor.ComplexScript != "" {
			return th.Fonts.Minor.ComplexScript
		}
		if th.Fonts.Minor.Latin != "" {
			return th.Fonts.Minor.Latin
		}
	}
	return s
}

// fontEmbedCollectPPTXParasByFamily 按字族收集PPTX段落切片（含项目符号、自动编号与OMML公式）中的字符
// 入参: byFam 分字族用字映射表, paras 段落切片, defFont 默认字体名, th 生效主题指针
func fontEmbedCollectPPTXParasByFamily(byFam map[string]map[rune]bool, paras []SlideParagraph, defFont string, th *Theme) {
	for pi := range paras {
		p := &paras[pi]
		bFont := fontEmbedResolveThemeFontName(p.BulletFont, th)
		if bFont == "" {
			for ri := range p.Runs {
				if rf := fontEmbedResolveThemeFontName(p.Runs[ri].FontFamily, th); rf != "" {
					bFont = rf
					break
				}
			}
		}
		if bFont == "" {
			bFont = defFont
		}
		if p.Bullet != "" {
			fontEmbedAddText(byFam, bFont, p.Bullet)
		}
		if p.BulletAutoType != "" {
			fontEmbedAddAutoNumRunes(byFam, bFont, p.BulletAutoType)
		}
		for ri := range p.Runs {
			rn := &p.Runs[ri]
			latin := fontEmbedResolveThemeFontName(rn.FontFamily, th)
			ea := fontEmbedResolveThemeFontName(rn.FontEastAsia, th)
			cs := fontEmbedResolveThemeFontName(rn.FontCS, th)
			sym := fontEmbedResolveThemeFontName(rn.FontSymbol, th)
			if latin == "" {
				latin = defFont
			}
			for _, r := range rn.Text {
				fam := latin
				if sym != "" && r >= 0xF000 && r <= 0xF0FF {
					fam = sym
				} else if ea != "" && isCJKRune(r) {
					fam = ea
				} else if cs != "" && (unicode.Is(unicode.Arabic, r) || unicode.Is(unicode.Hebrew, r) || unicode.Is(unicode.Thai, r) || unicode.Is(unicode.Devanagari, r)) {
					fam = cs
				}
				fontEmbedAddText(byFam, fam, string(r))
			}
			if rn.Math != nil {
				fontEmbedCollectOMMLRunes(byFam, rn.Math, ommlDefaultFont, latin)
			}
		}
	}
}

// fontEmbedCollectPPTXElemByFamily 递归按字族收集单个PPTX元素树（含表格、图表、SmartArt、OMML与组合）字符
// 入参: byFam 分字族用字映射表, el 幻灯片元素指针, defFont 默认字体名, th 生效主题指针
func fontEmbedCollectPPTXElemByFamily(byFam map[string]map[rune]bool, el *SlideElement, defFont string, th *Theme) {
	if el == nil {
		return
	}
	elemDef := defFont
	if el.StyleRef != nil && el.StyleRef.FontRef != nil && th != nil {
		if strings.EqualFold(el.StyleRef.FontRef.FontIndex, "major") && th.Fonts.Major.Latin != "" {
			elemDef = th.Fonts.Major.Latin
		} else if strings.EqualFold(el.StyleRef.FontRef.FontIndex, "minor") && th.Fonts.Minor.Latin != "" {
			elemDef = th.Fonts.Minor.Latin
		}
	}
	fontEmbedCollectPPTXParasByFamily(byFam, el.Paragraphs, elemDef, th)
	if el.Table != nil {
		for r := range el.Table.Rows {
			for c := range el.Table.Rows[r] {
				cell := &el.Table.Rows[r][c]
				if len(cell.Paragraphs) > 0 {
					fontEmbedCollectPPTXParasByFamily(byFam, cell.Paragraphs, elemDef, th)
				} else if cell.Text != "" {
					fontEmbedAddText(byFam, elemDef, cell.Text)
				}
			}
		}
	}
	if el.Chart != nil {
		fontEmbedCollectChartRunesByFamily(byFam, el.Chart, elemDef)
	}
	if el.SmartArt != nil {
		fontEmbedCollectSmartArtRunesByFamily(byFam, el.SmartArt, elemDef)
	}
	for i := range el.Children {
		fontEmbedCollectPPTXElemByFamily(byFam, &el.Children[i], elemDef, th)
	}
}

// fontEmbedCollectPresentationRunesByFamily 按字族收集整份PPTX演示文稿（正文/母版/版式/备注/批注/图表/SmartArt/OMML/自动编号）用字
// 入参: p 演示文稿模型指针
// 返回: map[string]map[rune]bool 按规范化字族分组的用字映射表
func fontEmbedCollectPresentationRunesByFamily(p *Presentation) map[string]map[rune]bool {
	byFam := make(map[string]map[rune]bool, 8)
	if p == nil {
		return byFam
	}
	defFont := "Calibri"
	if p.Theme != nil && p.Theme.Fonts.Minor.Latin != "" {
		defFont = p.Theme.Fonts.Minor.Latin
	}
	var collectComments func(list []SlideComment, th *Theme)
	collectComments = func(list []SlideComment, th *Theme) {
		for i := range list {
			fontEmbedAddText(byFam, defFont, list[i].Text)
			fontEmbedAddText(byFam, defFont, list[i].Author)
			fontEmbedCollectPPTXParasByFamily(byFam, list[i].Paragraphs, defFont, th)
			for _, m := range list[i].Mentions {
				fontEmbedAddText(byFam, defFont, "@"+m.Name)
			}
			if len(list[i].Replies) > 0 {
				collectComments(list[i].Replies, th)
			}
		}
	}
	for _, sl := range p.Slides {
		if sl == nil {
			continue
		}
		th := p.Theme
		if sl.ThemeOverride != nil {
			th = sl.ThemeOverride
		}
		for _, el := range sl.Elements {
			fontEmbedCollectPPTXElemByFamily(byFam, el, defFont, th)
		}
		if sl.Notes != "" {
			fontEmbedAddText(byFam, defFont, sl.Notes)
		}
		fontEmbedCollectPPTXParasByFamily(byFam, sl.NotesParagraphs, defFont, th)
		for _, nel := range sl.NotesElements {
			fontEmbedCollectPPTXElemByFamily(byFam, nel, defFont, th)
		}
		collectComments(sl.Comments, th)
	}
	for _, m := range p.Masters {
		if m == nil {
			continue
		}
		mth := m.Theme
		if mth == nil {
			mth = p.Theme
		}
		for _, ph := range m.Placeholders {
			fontEmbedCollectPPTXElemByFamily(byFam, ph, defFont, mth)
		}
		for i := range m.Elements {
			fontEmbedCollectPPTXElemByFamily(byFam, &m.Elements[i], defFont, mth)
		}
		for _, ly := range m.Layouts {
			if ly == nil {
				continue
			}
			lth := ly.ThemeOverride
			if lth == nil {
				lth = mth
			}
			for _, ph := range ly.Placeholders {
				fontEmbedCollectPPTXElemByFamily(byFam, ph, defFont, lth)
			}
			for i := range ly.Elements {
				fontEmbedCollectPPTXElemByFamily(byFam, &ly.Elements[i], defFont, lth)
			}
		}
	}
	if p.NotesMaster != nil {
		nth := p.NotesMaster.Theme
		if nth == nil {
			nth = p.Theme
		}
		for _, ph := range p.NotesMaster.Placeholders {
			fontEmbedCollectPPTXElemByFamily(byFam, ph, defFont, nth)
		}
		for i := range p.NotesMaster.Elements {
			fontEmbedCollectPPTXElemByFamily(byFam, &p.NotesMaster.Elements[i], defFont, nth)
		}
	}
	if p.HandoutMaster != nil {
		hth := p.HandoutMaster.Theme
		if hth == nil {
			hth = p.Theme
		}
		for _, ph := range p.HandoutMaster.Placeholders {
			fontEmbedCollectPPTXElemByFamily(byFam, ph, defFont, hth)
		}
		for i := range p.HandoutMaster.Elements {
			fontEmbedCollectPPTXElemByFamily(byFam, &p.HandoutMaster.Elements[i], defFont, hth)
		}
	}
	return byFam
}

// fontEmbedCollectWordRunesByFamily 按字族收集WordDocument（正文/表格/页眉页脚/脚注尾注/批注/形状/Chart/SmartArt/OMML/自动编号）用字
// 入参: d Word文档模型指针
// 返回: map[string]map[rune]bool 按规范化字族分组的用字映射表
func fontEmbedCollectWordRunesByFamily(d *WordDocument) map[string]map[rune]bool {
	byFam := make(map[string]map[rune]bool, 8)
	if d == nil {
		return byFam
	}
	defFont := "Calibri"
	if d.DocDefaults != nil && d.DocDefaults.Run != nil && d.DocDefaults.Run.FontFamily != "" {
		defFont = d.DocDefaults.Run.FontFamily
	} else if d.Theme != nil && d.Theme.Fonts.Minor.Latin != "" {
		defFont = d.Theme.Fonts.Minor.Latin
	}
	mathFont := ommlDefaultFont
	if d.MathProperties != nil && d.MathProperties.MathFont != "" {
		mathFont = d.MathProperties.MathFont
	}
	var walkBlocks func(blocks []WordBlock)
	var walkShape func(sh *WordShape)
	var walkPara func(p *WordParagraph)
	walkShape = func(sh *WordShape) {
		if sh == nil {
			return
		}
		walkBlocks(sh.Blocks)
		for _, ch := range sh.Children {
			walkShape(ch)
		}
		for _, wc := range sh.ChildCharts {
			if wc != nil {
				fontEmbedCollectChartRunesByFamily(byFam, wc.Chart, defFont)
			}
		}
		for _, ws := range sh.ChildSmartArts {
			if ws != nil {
				fontEmbedCollectSmartArtRunesByFamily(byFam, ws.Parts, defFont)
			}
		}
	}
	walkPara = func(p *WordParagraph) {
		if p == nil {
			return
		}
		if p.ListLabel != "" {
			lf := defFont
			if p.ListLabelRun != nil && p.ListLabelRun.FontFamily != "" {
				lf = p.ListLabelRun.FontFamily
			}
			fontEmbedAddText(byFam, lf, p.ListLabel)
		}
		if p.MathPara != nil {
			fontEmbedCollectOMMLRunes(byFam, p.MathPara, mathFont, defFont)
		}
		for ri := range p.Runs {
			rn := &p.Runs[ri]
			latin := rn.FontFamily
			if latin == "" {
				latin = rn.FontASCII
			}
			if latin == "" {
				latin = defFont
			}
			ea := rn.FontEastAsia
			cs := rn.FontCS
			for _, r := range rn.Text {
				fam := latin
				if ea != "" && isCJKRune(r) {
					fam = ea
				} else if cs != "" && (unicode.Is(unicode.Arabic, r) || unicode.Is(unicode.Hebrew, r) || unicode.Is(unicode.Thai, r) || unicode.Is(unicode.Devanagari, r)) {
					fam = cs
				}
				fontEmbedAddText(byFam, fam, string(r))
			}
			if rn.Math != nil {
				fontEmbedCollectOMMLRunes(byFam, rn.Math, mathFont, latin)
			}
			if rn.Shape != nil {
				walkShape(rn.Shape)
			}
			if rn.Chart != nil {
				fontEmbedCollectChartRunesByFamily(byFam, rn.Chart.Chart, latin)
			}
			if rn.SmartArt != nil {
				fontEmbedCollectSmartArtRunesByFamily(byFam, rn.SmartArt.Parts, latin)
			}
		}
	}
	walkBlocks = func(blocks []WordBlock) {
		for i := range blocks {
			b := &blocks[i]
			if b.Paragraph != nil {
				walkPara(b.Paragraph)
			}
			if b.Table != nil {
				for ri := range b.Table.Rows {
					for ci := range b.Table.Rows[ri].Cells {
						walkBlocks(b.Table.Rows[ri].Cells[ci].Blocks)
					}
				}
			}
			if b.SDT != nil {
				walkBlocks(b.SDT.Blocks)
			}
		}
	}
	for _, sec := range d.Sections {
		if sec == nil {
			continue
		}
		walkBlocks(sec.Blocks)
		for _, hf := range []*WordHeaderFooter{sec.Header, sec.FirstHeader, sec.EvenHeader, sec.Footer, sec.FirstFooter, sec.EvenFooter} {
			if hf != nil {
				walkBlocks(hf.Blocks)
			}
		}
	}
	for i := range d.Footnotes {
		walkBlocks(d.Footnotes[i].Blocks)
	}
	for i := range d.Endnotes {
		walkBlocks(d.Endnotes[i].Blocks)
	}
	for i := range d.Comments {
		fontEmbedAddText(byFam, defFont, d.Comments[i].Author)
		walkBlocks(d.Comments[i].Blocks)
	}
	for _, lst := range d.Lists {
		for _, lv := range lst.Levels {
			lf := defFont
			if lv.FontFamily != "" {
				lf = lv.FontFamily
			}
			fontEmbedAddText(byFam, lf, lv.Text)
			fontEmbedAddAutoNumRunes(byFam, lf, lv.Format)
		}
	}
	return byFam
}

// fontEmbedCollectWorkbookRunesByFamily 按字族收集Workbook全部工作表单元格、富文本、批注、页眉页脚、形状与Chart用字
// 入参: wb Excel工作簿模型指针
// 返回: map[string]map[rune]bool 按规范化字族分组的用字映射表
func fontEmbedCollectWorkbookRunesByFamily(wb *Workbook) map[string]map[rune]bool {
	byFam := make(map[string]map[rune]bool, 8)
	if wb == nil {
		return byFam
	}
	defFont := "Calibri"
	if wb.Theme != nil && wb.Theme.Fonts.Minor.Latin != "" {
		defFont = wb.Theme.Fonts.Minor.Latin
	}
	for _, sh := range wb.Sheets {
		if sh == nil {
			continue
		}
		shFont := sh.normalFontFamily
		if shFont == "" {
			shFont = defFont
		}
		for _, rowMap := range sh.Rows {
			for _, cell := range rowMap {
				if len(cell.RichText) > 0 {
					for _, rr := range cell.RichText {
						rf := rr.FontFamily
						if rf == "" {
							rf = shFont
						}
						fontEmbedAddText(byFam, rf, rr.Text)
					}
					continue
				}
				cf := shFont
				if cell.Style != nil && cell.Style.FontFamily != "" {
					cf = cell.Style.FontFamily
				}
				txt := cell.Text
				if txt == "" {
					txt = cell.Raw
				}
				fontEmbedAddText(byFam, cf, txt)
			}
		}
		for _, cmt := range sh.Comments {
			fontEmbedAddText(byFam, shFont, cmt.Author)
			fontEmbedAddText(byFam, shFont, cmt.Text)
		}
		for _, sc := range sh.Charts {
			fontEmbedCollectChartRunesByFamily(byFam, sc.Chart, shFont)
		}
		for _, sp := range sh.Shapes {
			spFont := sp.FontFamily
			if spFont == "" {
				spFont = shFont
			}
			fontEmbedAddText(byFam, spFont, sp.Text)
			if len(sp.Paragraphs) > 0 {
				fontEmbedCollectPPTXParasByFamily(byFam, sp.Paragraphs, spFont, wb.Theme)
			}
			if sp.MathFormula != nil {
				fontEmbedCollectOMMLRunes(byFam, sp.MathFormula, ommlDefaultFont, spFont)
			}
		}
		hf := sh.PageSetup.HeaderFooter
		for _, s := range []string{hf.OddHeader, hf.OddFooter, hf.EvenHeader, hf.EvenFooter, hf.FirstHeader, hf.FirstFooter} {
			fontEmbedAddText(byFam, shFont, s)
		}
	}
	return byFam
}

// fontEmbedLookupFamilyRunes 从分字族用字映射中精确或按别名查找指定字族用字集合，未命中时回退全局默认集合
// 入参: byFam 分字族用字映射表, family 目标字体族名, fallback 全局回退用字集合
// 返回: map[rune]bool 生效用字集合
func fontEmbedLookupFamilyRunes(byFam map[string]map[rune]bool, family string, fallback map[rune]bool) map[rune]bool {
	if len(byFam) == 0 {
		return fallback
	}
	key := normalizeFontFamily(family)
	if key != "" {
		if set := byFam[key]; len(set) > 0 {
			return set
		}
		if aliases, ok := officeFontAliases[key]; ok {
			merged := make(map[rune]bool)
			for _, al := range aliases {
				if set := byFam[normalizeFontFamily(al)]; len(set) > 0 {
					for r := range set {
						merged[r] = true
					}
				}
			}
			if len(merged) > 0 {
				return merged
			}
		}
	}
	if all := byFam[fontEmbedDefaultFamilyKey]; len(all) > 0 {
		return all
	}
	return fallback
}

// fontEmbedExpandGSUBRunesFromTables 复用已解析SFNT表目录对连字、阿拉伯语连接变形与CJK竖排变体执行字符层闭包扩展
// 入参: tables 已解析的SFNT表映射, usedRunes 原始用字集合
// 返回: map[rune]bool 扩展后的安全用字集合副本
func fontEmbedExpandGSUBRunesFromTables(tables map[string][]byte, usedRunes map[rune]bool) map[rune]bool {
	out := make(map[rune]bool, len(usedRunes)+32)
	hasArabic := false
	for r, ok := range usedRunes {
		if !ok {
			continue
		}
		out[r] = true
		if unicode.Is(unicode.Arabic, r) {
			hasArabic = true
		}
	}
	if len(tables["GSUB"]) < 10 {
		return out
	}
	for r, ok := range usedRunes {
		if !ok {
			continue
		}
		if extra, hit := fontEmbedLatinLigatureRunes[r]; hit {
			for _, er := range extra {
				out[er] = true
			}
		}
		if vp, hit := fontEmbedVertPunctPairs[r]; hit {
			out[vp] = true
		}
	}
	if hasArabic {
		out['\u200C'] = true
		out['\u200D'] = true
		out['\u0640'] = true
		for _, r := range []rune{'\u0627', '\u0644', '\u0622', '\u0623', '\u0625'} {
			if out[r] {
				out['\uFEF5'] = true
				out['\uFEF6'] = true
				out['\uFEF7'] = true
				out['\uFEF8'] = true
				out['\uFEF9'] = true
				out['\uFEFA'] = true
				out['\uFEFB'] = true
				out['\uFEFC'] = true
			}
		}
	}
	return out
}

// fontEmbedSelectTTCFaceIndex 在TTC集合中按目标字体族名与粗斜体样式精确匹配真实faceIndex
// 入参: data SFNT或TTC原始字节, family 目标字体族名, style 目标字形样式(regular/bold/italic/boldItalic), explicitIdx 显式字面索引(<0表示自动匹配)
// 返回: int 选中的有效零基faceIndex
func fontEmbedSelectTTCFaceIndex(data []byte, family, style string, explicitIdx int) int {
	cnt, err := basefont.FileCount(data)
	if err != nil || cnt <= 1 {
		return 0
	}
	if explicitIdx >= 0 && explicitIdx < cnt {
		return explicitIdx
	}
	faces, err := basefont.ReadFaces(data)
	if err != nil || len(faces) == 0 {
		return 0
	}
	wantFam := normalizeFontFamily(family)
	lowSty := strings.ToLower(strings.TrimSpace(style))
	wantBold := strings.Contains(lowSty, "bold")
	wantItalic := strings.Contains(lowSty, "italic") || strings.Contains(lowSty, "oblique")
	bestIdx := 0
	bestScore := -1
	for _, f := range faces {
		score := 0
		if wantFam != "" {
			ff := normalizeFontFamily(f.Family)
			fn := normalizeFontFamily(f.FullName)
			if ff == wantFam {
				score += 100
			} else if fn == wantFam || (ff != "" && strings.Contains(fn, wantFam)) {
				score += 60
			} else if strings.Contains(wantFam, ff) && ff != "" {
				score += 40
			}
		}
		if f.Bold == wantBold {
			score += 20
		}
		if f.Italic == wantItalic {
			score += 10
		}
		if score > bestScore {
			bestScore = score
			bestIdx = f.Index
		}
	}
	return bestIdx
}

// fontEmbedDetectFormat 探测字体原始字节容器格式标识(ttf/otf/ttc/eot/odttf/unknown)
// 入参: data 字体原始字节
// 返回: string 格式短名
func fontEmbedDetectFormat(data []byte) string {
	if len(data) < 4 {
		return "unknown"
	}
	if pptxIsRawEOT(data) {
		return "eot"
	}
	tag := string(data[:4])
	switch tag {
	case "ttcf":
		return "ttc"
	case "OTTO":
		return "otf"
	case "\x00\x01\x00\x00", "true", "typ1":
		return "ttf"
	}
	if len(data) >= 32 {
		return "odttf"
	}
	return "unknown"
}

// fontEmbedUnwrapToSFNT 将EOT、ODTTF或明文SFNT/TTC字体统一还原为可解析的标准SFNT/TTC字节流
// 入参: data 原始字体字节, guid 可选ODTTF去混淆GUID, maxStreamBytes EOT内嵌MTX解压流字节上限（0默认64MiB，负值不限）
// 返回: []byte 还原后的SFNT/TTC字节, string 原始探测格式, error 格式解析错误
func fontEmbedUnwrapToSFNT(data []byte, guid string, maxStreamBytes int64) ([]byte, string, error) {
	if len(data) < 12 {
		return nil, "unknown", fmt.Errorf("%w: font data too short", ErrInvalidArgument)
	}
	if pptxIsRawEOT(data) {
		sfnt, err := basefont.DecodeEOTWithLimit(data, maxStreamBytes)
		if err != nil {
			return nil, "eot", err
		}
		return sfnt, "eot", nil
	}
	if isSFNTHeader(data) {
		return data, fontEmbedDetectFormat(data), nil
	}
	if strings.TrimSpace(guid) != "" {
		plain, err := basefont.DeobfuscateODTTF(data, guid)
		if err == nil && isSFNTHeader(plain) {
			return plain, "odttf", nil
		}
	}
	return nil, "unknown", fmt.Errorf("%w: unsupported font container header", ErrInvalidArgument)
}

// fontEmbedSFNTChecksum 计算OpenType SFNT表或完整字体的32位大端无符号校验和
// 入参: b 待校验字节切片
// 返回: uint32 累加校验和
func fontEmbedSFNTChecksum(b []byte) uint32 {
	var sum uint32
	n := len(b)
	i := 0
	for ; i+4 <= n; i += 4 {
		sum += binary.BigEndian.Uint32(b[i : i+4])
	}
	if i < n {
		var tail [4]byte
		copy(tail[:], b[i:])
		sum += binary.BigEndian.Uint32(tail[:])
	}
	return sum
}

// fontEmbedExtractTTCFace 从TTC字体集合中无损提取指定零基索引字面并打包为标准单面SFNT字节
// 入参: data TTC字体集合原始字节, faceIndex 目标零基字面索引
// 返回: []byte 提取并重算校验和的单面SFNT字节, error 索引或表格式错误
func fontEmbedExtractTTCFace(data []byte, faceIndex int) ([]byte, error) {
	return fontEmbedExtractTTCFaceWithLimit(data, faceIndex, 0)
}

// fontEmbedExtractTTCFaceWithLimit 按可配置体积上限从TTC字体集合中提取指定零基索引字面（maxBytes为0默认128MiB，负值仅受SFNT格式uint32与系统int上限约束）
// 入参: data TTC字体集合原始字节, faceIndex 目标零基字面索引, maxBytes 最大输出字节上限
// 返回: []byte 提取并重算校验和的单面SFNT字节, error 索引、上限或表格式错误
func fontEmbedExtractTTCFaceWithLimit(data []byte, faceIndex int, maxBytes int64) ([]byte, error) {
	if len(data) < 12 || string(data[:4]) != "ttcf" {
		return bytes.Clone(data), nil
	}
	cnt, err := basefont.FileCount(data)
	if err != nil {
		return nil, err
	}
	if faceIndex < 0 || faceIndex >= cnt {
		return nil, fmt.Errorf("%w: TTC face index %d out of range [0,%d)", ErrOutOfRange, faceIndex, cnt)
	}
	off := uint64(binary.BigEndian.Uint32(data[12+faceIndex*4:]))
	if off+12 > uint64(len(data)) {
		return nil, fmt.Errorf("%w: invalid TTC face offset", ErrInvalidArgument)
	}
	sfntTagStr := string(data[off : off+4])
	if sfntTagStr != "\x00\x01\x00\x00" && sfntTagStr != "OTTO" && sfntTagStr != "true" && sfntTagStr != "typ1" {
		return nil, fmt.Errorf("%w: invalid SFNT signature in TTC face", ErrInvalidArgument)
	}
	sfntTag := binary.BigEndian.Uint32(data[off : off+4])
	rawNumTables := int(binary.BigEndian.Uint16(data[off+4 : off+6]))
	if rawNumTables <= 0 || off+12+uint64(rawNumTables)*16 > uint64(len(data)) {
		return nil, fmt.Errorf("%w: invalid SFNT table directory count %d", ErrInvalidArgument, rawNumTables)
	}
	type tableSpan struct {
		start uint64
		end   uint64
	}
	seen := make(map[string]bool, rawNumTables)
	spans := make([]tableSpan, 0, rawNumTables)
	tables := make(map[string][]byte, rawNumTables)
	tags := make([]string, 0, rawNumTables)
	for i := 0; i < rawNumTables; i++ {
		rec := off + 12 + uint64(i)*16
		tag := string(data[rec : rec+4])
		if seen[tag] {
			return nil, fmt.Errorf("%w: duplicate TTC table %q", ErrInvalidArgument, tag)
		}
		seen[tag] = true
		tOff := uint64(binary.BigEndian.Uint32(data[rec+8 : rec+12]))
		tLen := uint64(binary.BigEndian.Uint32(data[rec+12 : rec+16]))
		if tOff > uint64(len(data)) || tLen > uint64(len(data))-tOff {
			return nil, fmt.Errorf("%w: TTC table %q out of bounds", ErrInvalidArgument, tag)
		}
		if tLen > 0 {
			spans = append(spans, tableSpan{start: tOff, end: tOff + tLen})
		}
		tables[tag] = data[tOff : tOff+tLen]
		tags = append(tags, tag)
	}
	sort.Slice(spans, func(i, j int) bool {
		if spans[i].start != spans[j].start {
			return spans[i].start < spans[j].start
		}
		return spans[i].end < spans[j].end
	})
	for i := 1; i < len(spans); i++ {
		if spans[i-1].end > spans[i].start {
			return nil, fmt.Errorf("%w: overlapping tables in TTC face", ErrInvalidArgument)
		}
	}
	sort.Strings(tags)
	numTables := len(tags)
	searchRange := 1
	entrySelector := 0
	for searchRange*2 <= numTables {
		searchRange *= 2
		entrySelector++
	}
	searchRange *= 16
	rangeShift := numTables*16 - searchRange
	headerLen := uint64(12) + uint64(numTables)*16
	totalLen := headerLen
	maxOut := min(uint64(0xFFFFFFFF), uint64(math.MaxInt))
	if maxBytes == 0 {
		maxOut = min(uint64(fontEmbedMaxTTCFaceBytes), maxOut)
	} else if maxBytes > 0 {
		maxOut = min(uint64(maxBytes), maxOut)
	}
	for _, tag := range tags {
		tLen := uint64(len(tables[tag]))
		if tLen > 0xFFFFFFFF-3 {
			return nil, fmt.Errorf("%w: SFNT table length exceeds uint32", ErrInvalidArgument)
		}
		padded := (tLen + 3) &^ 3
		if padded > maxOut || totalLen > maxOut-padded {
			return nil, fmt.Errorf("%w: SFNT output size exceeds limit", ErrLimitExceeded)
		}
		totalLen += padded
	}
	out := make([]byte, int(totalLen))
	binary.BigEndian.PutUint32(out[0:4], sfntTag)
	binary.BigEndian.PutUint16(out[4:6], uint16(numTables))
	binary.BigEndian.PutUint16(out[6:8], uint16(searchRange))
	binary.BigEndian.PutUint16(out[8:10], uint16(entrySelector))
	binary.BigEndian.PutUint16(out[10:12], uint16(rangeShift))
	dataOff := int(headerLen)
	headOff := -1
	for i, tag := range tags {
		raw := tables[tag]
		if tag == "head" && len(raw) >= 12 {
			raw = bytes.Clone(raw)
			binary.BigEndian.PutUint32(raw[8:12], 0)
			headOff = dataOff
		}
		rec := 12 + i*16
		copy(out[rec:rec+4], tag)
		binary.BigEndian.PutUint32(out[rec+4:rec+8], fontEmbedSFNTChecksum(raw))
		binary.BigEndian.PutUint32(out[rec+8:rec+12], uint32(dataOff))
		binary.BigEndian.PutUint32(out[rec+12:rec+16], uint32(len(raw)))
		copy(out[dataOff:], raw)
		dataOff += (len(raw) + 3) &^ 3
	}
	if headOff >= 0 && headOff+12 <= len(out) {
		adj := uint32(0xB1B0AFBA) - fontEmbedSFNTChecksum(out)
		binary.BigEndian.PutUint32(out[headOff+8:headOff+12], adj)
	}
	return out, nil
}
