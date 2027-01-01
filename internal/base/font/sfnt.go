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

package font

import (
	"encoding/binary"
	"fmt"
	"math"
	"strings"
	"sync"
	"unicode/utf16"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
)

// TrueType字形解析安全资源上限常量
const (
	ttMaxDepth      = 32
	ttMaxPoints     = 1 << 16
	ttMaxContours   = 1 << 14
	ttMaxComponents = 1024
)

// macPostNames 保存Macintosh标准258个post字形名称
var macPostNames = [...]string{
	".notdef", ".null", "nonmarkingreturn", "space", "exclam", "quotedbl", "numbersign", "dollar",
	"percent", "ampersand", "quotesingle", "parenleft", "parenright", "asterisk", "plus", "comma",
	"hyphen", "period", "slash", "zero", "one", "two", "three", "four", "five", "six", "seven",
	"eight", "nine", "colon", "semicolon", "less", "equal", "greater", "question", "at", "A", "B",
	"C", "D", "E", "F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U",
	"V", "W", "X", "Y", "Z", "bracketleft", "backslash", "bracketright", "asciicircum", "underscore",
	"grave", "a", "b", "c", "d", "e", "f", "g", "h", "i", "j", "k", "l", "m", "n", "o", "p", "q",
	"r", "s", "t", "u", "v", "w", "x", "y", "z", "braceleft", "bar", "braceright", "asciitilde",
	"Adieresis", "Aring", "Ccedilla", "Eacute", "Ntilde", "Odieresis", "Udieresis", "aacute",
	"agrave", "acircumflex", "adieresis", "atilde", "aring", "ccedilla", "eacute", "egrave",
	"ecircumflex", "edieresis", "iacute", "igrave", "icircumflex", "idieresis", "ntilde", "oacute",
	"ograve", "ocircumflex", "odieresis", "otilde", "uacute", "ugrave", "ucircumflex", "udieresis",
	"dagger", "degree", "cent", "sterling", "section", "bullet", "paragraph", "germandbls",
	"registered", "copyright", "trademark", "acute", "dieresis", "notequal", "AE", "Oslash",
	"infinity", "plusminus", "lessequal", "greaterequal", "yen", "mu", "partialdiff", "summation",
	"product", "pi", "integral", "ordfeminine", "ordmasculine", "Omega", "ae", "oslash",
	"questiondown", "exclamdown", "logicalnot", "radical", "florin", "approxequal", "Delta",
	"guillemotleft", "guillemotright", "ellipsis", "nonbreakingspace", "Agrave", "Atilde", "Otilde",
	"OE", "oe", "endash", "emdash", "quotedblleft", "quotedblright", "quoteleft", "quoteright",
	"divide", "lozenge", "ydieresis", "Ydieresis", "fraction", "currency", "guilsinglleft",
	"guilsinglright", "fi", "fl", "daggerdbl", "periodcentered", "quotesinglbase", "quotedblbase",
	"perthousand", "Acircumflex", "Ecircumflex", "Aacute", "Edieresis", "Egrave", "Iacute",
	"Icircumflex", "Idieresis", "Igrave", "Oacute", "Ocircumflex", "apple", "Ograve", "Uacute",
	"Ucircumflex", "Ugrave", "dotlessi", "circumflex", "tilde", "macron", "breve", "dotaccent",
	"ring", "cedilla", "hungarumlaut", "ogonek", "caron", "Lslash", "lslash", "Scaron", "scaron",
	"Zcaron", "zcaron", "brokenbar", "Eth", "eth", "Yacute", "yacute", "Thorn", "thorn", "minus",
	"multiply", "onesuperior", "twosuperior", "threesuperior", "onehalf", "onequarter",
	"threequarters", "franc", "Gbreve", "gbreve", "Idotaccent", "Scedilla", "scedilla", "Cacute",
	"cacute", "Ccaron", "ccaron", "dcroat",
}

// sfntFace 保存解析后的TrueType/OpenType字体表及查找结构
type sfntFace struct {
	numHMetrics  int
	numGlyphs    int
	glyf         []byte
	locaRaw      []byte
	locaShort    bool
	locaCount    int
	hmtx         []byte
	cmap         []byte
	cmapUVS      []byte
	cmapSymbolic bool
	postRaw      []byte
	postOnce     sync.Once
	postNames    map[string]uint16
}

// ttPoint 保存TrueType轮廓原始点及是否在曲线上标志
type ttPoint struct {
	x, y    float64
	onCurve bool
}

// ttBudget 限制TrueType复合字形递归深度和总点数，使用栈数组避免简单字形堆分配
type ttBudget struct {
	points     int
	contours   int
	components int
	active     [ttMaxDepth]uint16
	activeLen  int
}

// FileCount 读取SFNT或TTC中的字体数量
// 入参: data SFNT或TTC原始字节切片
// 返回: int 字体面总数, error 头部格式错误
func FileCount(data []byte) (int, error) {
	if len(data) < 12 {
		return 0, fmt.Errorf("invalid font header")
	}
	switch string(data[:4]) {
	case "\x00\x01\x00\x00", "OTTO", "true":
		return 1, nil
	case "ttcf":
		version := binary.BigEndian.Uint32(data[4:])
		count := uint64(binary.BigEndian.Uint32(data[8:]))
		if (version != 0x00010000 && version != 0x00020000) || count == 0 || count > 4096 || count > uint64(len(data)-12)/4 {
			return 0, fmt.Errorf("invalid font collection header")
		}
		return int(count), nil
	default:
		return 0, fmt.Errorf("invalid SFNT header")
	}
}

// FileTables 提取SFNT或TTC指定索引字体的全部表切片
// 入参: data SFNT或TTC原始字节切片, index 零基字体面索引
// 返回: map[string][]byte 表标签到表字节切片映射, error 格式或索引越界错误
func FileTables(data []byte, index int) (map[string][]byte, error) {
	tables, _, err := fileTablesAndTag(data, index)
	return tables, err
}

// FileTablesAndTag 提取SFNT或TTC指定索引字体的全部表切片及子字体签名
// 入参: data SFNT或TTC原始字节切片, index 零基字体面索引
// 返回: map[string][]byte 表标签到表字节切片映射, uint32 子字体sfntVersion签名, error 格式或索引越界错误
func FileTablesAndTag(data []byte, index int) (map[string][]byte, uint32, error) {
	return fileTablesAndTag(data, index)
}

// ReadFaces 读取SFNT或TTC中全部字体面的元数据（不解析字形轮廓）
// 入参: data SFNT或TTC原始字节切片
// 返回: []FaceInfo 全部字体面元信息列表, error 解析错误
func ReadFaces(data []byte) ([]FaceInfo, error) {
	count, err := FileCount(data)
	if err != nil {
		return nil, err
	}
	faces := make([]FaceInfo, 0, count)
	for i := 0; i < count; i++ {
		tables, err := FileTables(data, i)
		if err != nil {
			return nil, err
		}
		faces = append(faces, extractFaceInfo(tables, i))
	}
	return faces, nil
}

// fileTablesAndTag 提取SFNT或TTC指定索引字体的全部表切片及子字体签名
// 入参: data SFNT或TTC原始字节切片, index 零基字体面索引
// 返回: map[string][]byte 表标签到表字节切片映射, uint32 子字体sfntVersion签名, error 格式或索引越界错误
func fileTablesAndTag(data []byte, index int) (map[string][]byte, uint32, error) {
	if len(data) < 12 {
		return nil, 0, fmt.Errorf("truncated SFNT header")
	}
	offset := 0
	if string(data[:4]) == "ttcf" {
		count, err := FileCount(data)
		if err != nil {
			return nil, 0, err
		}
		if index < 0 || index >= count {
			return nil, 0, fmt.Errorf("font collection index out of range")
		}
		off := binary.BigEndian.Uint32(data[12+index*4:])
		if uint64(off)+12 > uint64(len(data)) {
			return nil, 0, fmt.Errorf("invalid TTC face offset")
		}
		offset = int(off)
	} else if index != 0 {
		return nil, 0, fmt.Errorf("non-collection font index out of range")
	}
	sfntTagStr := string(data[offset : offset+4])
	if sfntTagStr != "\x00\x01\x00\x00" && sfntTagStr != "OTTO" && sfntTagStr != "true" {
		return nil, 0, fmt.Errorf("invalid SFNT signature")
	}
	sfntTag := binary.BigEndian.Uint32(data[offset:])
	numTables := int(binary.BigEndian.Uint16(data[offset+4:]))
	if numTables == 0 || numTables > 4096 || uint64(offset)+12+uint64(numTables)*16 > uint64(len(data)) {
		return nil, 0, fmt.Errorf("invalid SFNT table directory")
	}
	tables := make(map[string][]byte, numTables)
	for i := 0; i < numTables; i++ {
		rec := offset + 12 + i*16
		tag := string(data[rec : rec+4])
		tOff := uint64(binary.BigEndian.Uint32(data[rec+8:]))
		tLen := uint64(binary.BigEndian.Uint32(data[rec+12:]))
		if tOff > uint64(len(data)) || tLen > uint64(len(data))-tOff {
			continue
		}
		tables[tag] = data[tOff : tOff+tLen]
	}
	return tables, sfntTag, nil
}

// extractFaceInfo 从name/head/OS2表中提取字体名称和样式属性
// 入参: tables 字体表映射, index 零基字体面索引
// 返回: FaceInfo 提取后的字体面元信息
func extractFaceInfo(tables map[string][]byte, index int) FaceInfo {
	info := FaceInfo{Index: index, Weight: 400}
	if nameTable := tables["name"]; len(nameTable) >= 6 {
		parseNameTable(nameTable, &info)
	}
	if head := tables["head"]; len(head) >= 46 {
		macStyle := binary.BigEndian.Uint16(head[44:])
		info.Bold = macStyle&1 != 0
		info.Italic = macStyle&2 != 0
		if info.Bold {
			info.Weight = 700
		}
	}
	hasWeightClass := false
	if os2 := tables["OS/2"]; len(os2) >= 6 {
		w := int(binary.BigEndian.Uint16(os2[4:]))
		if w >= 1 && w <= 9 {
			w *= 100
		}
		if w >= 100 {
			if w > 900 {
				w = 900
			}
			info.Weight = w
			hasWeightClass = true
		}
		if len(os2) >= 64 {
			fsSelection := binary.BigEndian.Uint16(os2[62:])
			info.Bold = info.Bold || fsSelection&32 != 0 || info.Weight >= 600
			info.Italic = info.Italic || fsSelection&1 != 0 || fsSelection&512 != 0
		} else {
			info.Bold = info.Bold || info.Weight >= 600
		}
	}
	if !hasWeightClass {
		for _, cand := range []string{info.TypographicStyle, info.Style, info.FullName} {
			if cand == "" {
				continue
			}
			w, b, it := ParseStyleFromName(cand)
			if w > 0 {
				info.Weight = w
				info.Bold = info.Bold || b
				info.Italic = info.Italic || it
				break
			}
			if it {
				info.Italic = true
			}
		}
	}
	return info
}

// parseNameTable 解析OpenType name表并填充族名、排版族名/子样式、全名、PostScript名与全部别名
// 入参: data name表原始字节切片, info 目标字体面元信息指针
func parseNameTable(data []byte, info *FaceInfo) {
	count := int(binary.BigEndian.Uint16(data[2:]))
	strOff := int(binary.BigEndian.Uint16(data[4:]))
	if strOff > len(data) || 6+count*12 > len(data) {
		return
	}
	seen := make(map[string]bool)
	addName := func(s string) {
		s = strings.TrimSpace(s)
		if s != "" && !seen[s] {
			seen[s] = true
			info.Names = append(info.Names, s)
		}
	}
	pickScore := [18]int{}
	for i := 0; i < count; i++ {
		rec := 6 + i*12
		platform := binary.BigEndian.Uint16(data[rec:])
		encoding := binary.BigEndian.Uint16(data[rec+2:])
		lang := binary.BigEndian.Uint16(data[rec+4:])
		nameID := binary.BigEndian.Uint16(data[rec+6:])
		length := int(binary.BigEndian.Uint16(data[rec+8:]))
		offset := int(binary.BigEndian.Uint16(data[rec+10:]))
		if strOff+offset+length > len(data) {
			continue
		}
		raw := data[strOff+offset : strOff+offset+length]
		text := decodeNameRecord(platform, encoding, raw)
		if text == "" {
			continue
		}
		score := 1
		if platform == 3 && (lang == 0x0409 || lang == 0x0804) {
			score = 4
		} else if platform == 3 {
			score = 3
		} else if platform == 0 {
			score = 2
		}
		switch nameID {
		case 1:
			addName(text)
			if score > pickScore[1] {
				pickScore[1] = score
				info.Family = text
			}
		case 2:
			if score > pickScore[2] {
				pickScore[2] = score
				info.Style = text
			}
		case 4:
			addName(text)
			if score > pickScore[4] {
				pickScore[4] = score
				info.FullName = text
			}
		case 6:
			addName(text)
			if score > pickScore[6] {
				pickScore[6] = score
				info.PostScriptName = text
			}
		case 16:
			addName(text)
			if score > pickScore[16] {
				pickScore[16] = score
				info.TypographicFamily = text
			}
			if info.Family == "" {
				info.Family = text
			}
		case 17:
			if score > pickScore[17] {
				pickScore[17] = score
				info.TypographicStyle = text
			}
			if info.Style == "" {
				info.Style = text
			}
		}
	}
	if info.TypographicFamily != "" && info.TypographicStyle != "" {
		addName(info.TypographicFamily + " " + info.TypographicStyle)
	}
}

// decodeNameRecord 按平台与编码解码name表字符串
// 入参: platform OpenType平台编号, encoding 编码编号, raw 原始字符串字节切片
// 返回: string 解码后的UTF-8字符串
func decodeNameRecord(platform, encoding uint16, raw []byte) string {
	if len(raw) == 0 {
		return ""
	}
	if platform == 0 || (platform == 3 && (encoding == 0 || encoding == 1 || encoding == 10)) {
		if len(raw)%2 != 0 {
			return ""
		}
		u16 := make([]uint16, len(raw)/2)
		for i := range u16 {
			u16[i] = binary.BigEndian.Uint16(raw[i*2:])
		}
		return strings.TrimRight(string(utf16.Decode(u16)), "\x00")
	}
	if platform == 1 && encoding == 0 {
		buf := make([]byte, 0, len(raw))
		for _, b := range raw {
			if b == 0 {
				continue
			}
			if b < 0x80 {
				buf = append(buf, b)
			} else {
				buf = utf8.AppendRune(buf, rune(b))
			}
		}
		return string(buf)
	}
	if utf8.Valid(raw) {
		return strings.TrimRight(string(raw), "\x00")
	}
	return ""
}

// parseSFNTFace 解析TrueType或OpenType-CFF字体面
// 入参: data SFNT或TTC原始字节切片, index 零基字体面索引
// 返回: *Face 解析后的只读字体面, error 格式或解析错误
func parseSFNTFace(data []byte, index int) (*Face, error) {
	tables, err := FileTables(data, index)
	if err != nil {
		return nil, err
	}
	head := tables["head"]
	unitsPerEm := uint16(1000)
	indexToLocFmt := int16(0)
	if len(head) >= 54 {
		if u := binary.BigEndian.Uint16(head[18:]); u > 0 {
			unitsPerEm = u
		}
		indexToLocFmt = int16(binary.BigEndian.Uint16(head[50:]))
	}
	numGlyphs := 0
	if maxp := tables["maxp"]; len(maxp) >= 6 {
		numGlyphs = int(binary.BigEndian.Uint16(maxp[4:]))
	}
	scale := 1000.0 / float64(unitsPerEm)
	ascent, descent, lineGap := 800.0, -200.0, 0.0
	numHMetrics := 0
	if hhea := tables["hhea"]; len(hhea) >= 36 {
		ascent = float64(int16(binary.BigEndian.Uint16(hhea[4:]))) * scale
		descent = float64(int16(binary.BigEndian.Uint16(hhea[6:]))) * scale
		lineGap = float64(int16(binary.BigEndian.Uint16(hhea[8:]))) * scale
		numHMetrics = int(binary.BigEndian.Uint16(hhea[34:]))
	}
	winAscent := ascent
	winDescent := -descent
	if winDescent < 0 {
		winDescent = 0
	}
	typoAscent := ascent
	typoDescent := descent
	typoLineGap := lineGap
	useTypoMetrics := false
	strikeoutPos := 260.0
	strikeoutThick := 50.0
	if os2 := tables["OS/2"]; len(os2) >= 64 {
		strikeoutThick = float64(int16(binary.BigEndian.Uint16(os2[26:]))) * scale
		strikeoutPos = float64(int16(binary.BigEndian.Uint16(os2[28:]))) * scale
		fsSelection := binary.BigEndian.Uint16(os2[62:])
		useTypoMetrics = fsSelection&0x0080 != 0
		if len(os2) >= 78 {
			typoAscent = float64(int16(binary.BigEndian.Uint16(os2[68:]))) * scale
			typoDescent = float64(int16(binary.BigEndian.Uint16(os2[70:]))) * scale
			typoLineGap = float64(int16(binary.BigEndian.Uint16(os2[72:]))) * scale
			winAscent = float64(binary.BigEndian.Uint16(os2[74:])) * scale
			winDescent = float64(binary.BigEndian.Uint16(os2[76:])) * scale
		}
	}
	underlinePos := -100.0
	underlineThick := 50.0
	sf := &sfntFace{
		numHMetrics: numHMetrics,
		hmtx:        tables["hmtx"],
	}
	if cmap := tables["cmap"]; len(cmap) >= 4 {
		sf.cmap, sf.cmapSymbolic = selectCmapSubtable(cmap)
		sf.cmapUVS = selectCmapFormat14Subtable(cmap)
	}
	if post := tables["post"]; len(post) >= 32 {
		underlinePos = float64(int16(binary.BigEndian.Uint16(post[8:]))) * scale
		underlineThick = float64(int16(binary.BigEndian.Uint16(post[10:]))) * scale
		sf.postRaw = post
		sf.numGlyphs = numGlyphs
	}
	info := extractFaceInfo(tables, index)
	shaping := parseSFNTShaping(tables, numGlyphs)
	colorTbl := parseSFNTColor(tables, numGlyphs, unitsPerEm, ascent, descent)
	variation := parseSFNTVariation(tables, numGlyphs)
	mathTbl := parseSFNTMath(tables["MATH"])
	if cffData := tables["CFF "]; len(cffData) >= 4 {
		prog, err := parseCFFProgram(cffData)
		if err != nil {
			return nil, err
		}
		if numGlyphs == 0 {
			numGlyphs = len(prog.charStrings)
		}
		mat := prog.fontMatrix
		if mat == ([6]float64{}) {
			inv := 1.0 / float64(unitsPerEm)
			mat = [6]float64{inv, 0, 0, inv, 0, 0}
		}
		return initFaceRuntime(&Face{
			Kind:           KindOpenTypeCFF,
			Data:           data,
			Info:           info,
			faceIndex:      index,
			unitsPerEm:     float64(unitsPerEm),
			ascent:         ascent,
			descent:        descent,
			hheaAscent:     ascent,
			hheaDescent:    descent,
			hheaLineGap:    lineGap,
			winAscent:      winAscent,
			winDescent:     winDescent,
			typoAscent:     typoAscent,
			typoDescent:    typoDescent,
			typoLineGap:    typoLineGap,
			useTypoMetrics: useTypoMetrics,
			underlinePos:   underlinePos,
			underlineThick: underlineThick,
			strikeoutPos:   strikeoutPos,
			strikeoutThick: strikeoutThick,
			fontMatrix:     mat,
			sfnt:           sf,
			cff:            prog,
			shaping:        shaping,
			color:          colorTbl,
			variation:      variation,
			math:           mathTbl,
		}), nil
	}
	if cff2Data := tables["CFF2"]; len(cff2Data) >= 5 {
		prog, err := parseCFF2Program(cff2Data, unitsPerEm)
		if err != nil {
			return nil, err
		}
		if numGlyphs == 0 {
			numGlyphs = len(prog.charStrings)
		}
		mat := prog.fontMatrix
		if mat == ([6]float64{}) {
			inv := 1.0 / float64(unitsPerEm)
			mat = [6]float64{inv, 0, 0, inv, 0, 0}
		}
		return initFaceRuntime(&Face{
			Kind:           KindOpenTypeCFF,
			Data:           data,
			Info:           info,
			faceIndex:      index,
			unitsPerEm:     float64(unitsPerEm),
			ascent:         ascent,
			descent:        descent,
			hheaAscent:     ascent,
			hheaDescent:    descent,
			hheaLineGap:    lineGap,
			winAscent:      winAscent,
			winDescent:     winDescent,
			typoAscent:     typoAscent,
			typoDescent:    typoDescent,
			typoLineGap:    typoLineGap,
			useTypoMetrics: useTypoMetrics,
			underlinePos:   underlinePos,
			underlineThick: underlineThick,
			strikeoutPos:   strikeoutPos,
			strikeoutThick: strikeoutThick,
			fontMatrix:     mat,
			sfnt:           sf,
			cff:            prog,
			shaping:        shaping,
			color:          colorTbl,
			variation:      variation,
			math:           mathTbl,
		}), nil
	}
	glyf := tables["glyf"]
	locaRaw := tables["loca"]
	if len(glyf) == 0 || len(locaRaw) == 0 {
		if colorTbl != nil && colorTbl.hasGlyphPayload() {
			inv := 1.0 / float64(unitsPerEm)
			return initFaceRuntime(&Face{
				Kind:           KindColorBitmap,
				Data:           data,
				Info:           info,
				faceIndex:      index,
				unitsPerEm:     float64(unitsPerEm),
				ascent:         ascent,
				descent:        descent,
				hheaAscent:     ascent,
				hheaDescent:    descent,
				hheaLineGap:    lineGap,
				winAscent:      winAscent,
				winDescent:     winDescent,
				typoAscent:     typoAscent,
				typoDescent:    typoDescent,
				typoLineGap:    typoLineGap,
				useTypoMetrics: useTypoMetrics,
				underlinePos:   underlinePos,
				underlineThick: underlineThick,
				strikeoutPos:   strikeoutPos,
				strikeoutThick: strikeoutThick,
				fontMatrix:     [6]float64{inv, 0, 0, inv, 0, 0},
				sfnt:           sf,
				shaping:        shaping,
				color:          colorTbl,
				variation:      variation,
				math:           mathTbl,
			}), nil
		}
		return nil, fmt.Errorf("SFNT font lacks glyf/loca or CFF table")
	}
	if numGlyphs == 0 {
		if indexToLocFmt == 0 {
			numGlyphs = len(locaRaw)/2 - 1
		} else {
			numGlyphs = len(locaRaw)/4 - 1
		}
		if numGlyphs < 0 {
			numGlyphs = 0
		}
	}
	sf.glyf = glyf
	sf.locaRaw = locaRaw
	sf.locaShort = indexToLocFmt == 0
	sf.locaCount = calcLocaCount(locaRaw, numGlyphs, indexToLocFmt)
	if sf.numGlyphs == 0 {
		sf.numGlyphs = numGlyphs
	}
	inv := 1.0 / float64(unitsPerEm)
	return initFaceRuntime(&Face{
		Kind:           KindTrueType,
		Data:           data,
		Info:           info,
		faceIndex:      index,
		unitsPerEm:     float64(unitsPerEm),
		ascent:         ascent,
		descent:        descent,
		hheaAscent:     ascent,
		hheaDescent:    descent,
		hheaLineGap:    lineGap,
		winAscent:      winAscent,
		winDescent:     winDescent,
		typoAscent:     typoAscent,
		typoDescent:    typoDescent,
		typoLineGap:    typoLineGap,
		useTypoMetrics: useTypoMetrics,
		underlinePos:   underlinePos,
		underlineThick: underlineThick,
		strikeoutPos:   strikeoutPos,
		strikeoutThick: strikeoutThick,
		fontMatrix:     [6]float64{inv, 0, 0, inv, 0, 0},
		sfnt:           sf,
		shaping:        shaping,
		color:          colorTbl,
		variation:      variation,
		math:           mathTbl,
	}), nil
}

// calcLocaCount 计算原始loca表可安全索引的条目总数
// 入参: locaRaw loca表原始字节切片, numGlyphs 字形总数, format head.indexToLocFormat格式（0短偏移/1长偏移）
// 返回: int 有效偏移条目数
func calcLocaCount(locaRaw []byte, numGlyphs int, format int16) int {
	need := numGlyphs + 1
	if format == 0 {
		if avail := len(locaRaw) / 2; avail < need {
			return avail
		}
		return need
	}
	if avail := len(locaRaw) / 4; avail < need {
		return avail
	}
	return need
}

// parseLoca 解析TrueType loca偏移表并钳制到glyf长度边界内
// 入参: locaRaw loca表原始字节切片, numGlyphs 字形总数, format head.indexToLocFormat格式（0短偏移/1长偏移）, glyfLen glyf表字节长度
// 返回: []uint32 字形起始偏移数组
func parseLoca(locaRaw []byte, numGlyphs int, format int16, glyfLen int) []uint32 {
	need := numGlyphs + 1
	loca := make([]uint32, need)
	if format == 0 {
		if len(locaRaw) < need*2 {
			need = len(locaRaw) / 2
			loca = loca[:need]
		}
		for i := 0; i < need; i++ {
			off := uint32(binary.BigEndian.Uint16(locaRaw[i*2:])) * 2
			if uint64(off) > uint64(glyfLen) {
				off = uint32(glyfLen)
			}
			loca[i] = off
		}
		return loca
	}
	if len(locaRaw) < need*4 {
		need = len(locaRaw) / 4
		loca = loca[:need]
	}
	for i := 0; i < need; i++ {
		off := binary.BigEndian.Uint32(locaRaw[i*4:])
		if uint64(off) > uint64(glyfLen) {
			off = uint32(glyfLen)
		}
		loca[i] = off
	}
	return loca
}

// selectCmapSubtable 按优先级挑选最佳Unicode或符号cmap子表
// 入参: cmap cmap表原始字节切片
// 返回: []byte 选中的cmap子表字节切片, bool 是否为符号编码子表
func selectCmapSubtable(cmap []byte) ([]byte, bool) {
	if len(cmap) < 4 {
		return nil, false
	}
	numTables := int(binary.BigEndian.Uint16(cmap[2:]))
	if 4+numTables*8 > len(cmap) {
		numTables = (len(cmap) - 4) / 8
	}
	bestRank := 0
	var best []byte
	symbolic := false
	for i := 0; i < numTables; i++ {
		rec := 4 + i*8
		platform := binary.BigEndian.Uint16(cmap[rec:])
		encoding := binary.BigEndian.Uint16(cmap[rec+2:])
		off := binary.BigEndian.Uint32(cmap[rec+4:])
		if uint64(off)+2 > uint64(len(cmap)) {
			continue
		}
		sub := cmap[off:]
		format := binary.BigEndian.Uint16(sub[:2])
		if format != 0 && format != 4 && format != 6 && format != 12 {
			continue
		}
		rank := 0
		isSym := false
		switch {
		case platform == 3 && encoding == 10 && format == 12:
			rank = 10
		case platform == 0 && encoding == 4 && format == 12:
			rank = 9
		case platform == 3 && encoding == 1 && format == 4:
			rank = 8
		case platform == 0 && encoding == 3 && format == 4:
			rank = 7
		case platform == 0 && format == 12:
			rank = 6
		case platform == 0 && format == 4:
			rank = 5
		case platform == 3 && encoding == 0:
			rank = 4
			isSym = true
		case platform == 1 && encoding == 0:
			rank = 2
		default:
			rank = 1
		}
		if rank > bestRank {
			bestRank = rank
			best = sub
			symbolic = isSym
		}
	}
	return best, symbolic
}

// selectCmapFormat14Subtable 从cmap表编码记录中提取OpenType Format 14 Unicode变体选择符子表
// 入参: cmap cmap表原始字节切片
// 返回: []byte 选中的Format 14子表切片，不存在返回nil
func selectCmapFormat14Subtable(cmap []byte) []byte {
	if len(cmap) < 4 {
		return nil
	}
	numTables := int(binary.BigEndian.Uint16(cmap[2:]))
	if 4+numTables*8 > len(cmap) {
		numTables = (len(cmap) - 4) / 8
	}
	for i := 0; i < numTables; i++ {
		rec := 4 + i*8
		off := uint64(binary.BigEndian.Uint32(cmap[rec+4:]))
		if off+10 > uint64(len(cmap)) {
			continue
		}
		sub := cmap[off:]
		if binary.BigEndian.Uint16(sub[:2]) != 14 {
			continue
		}
		subLen := uint64(binary.BigEndian.Uint32(sub[2:6]))
		if subLen < 10 {
			continue
		}
		if subLen < uint64(len(sub)) {
			sub = sub[:subLen]
		}
		return sub
	}
	return nil
}

// lookupCmapFormat14 在OpenType cmap Format 14子表中查询(基础码点,变体选择符)的默认或非默认UVS/IVS映射
// 入参: sub Format 14子表字节切片, code 基础Unicode码点, vs 变体选择符码点
// 返回: uint16 非默认映射的目标字形编号, bool 是否命中默认UVS范围, bool 是否存在有效Format 14条目
func lookupCmapFormat14(sub []byte, code, vs uint32) (uint16, bool, bool) {
	if len(sub) < 10 || binary.BigEndian.Uint16(sub[:2]) != 14 || code > 0x10FFFF || vs > 0x10FFFF {
		return 0, false, false
	}
	numRecs := uint64(binary.BigEndian.Uint32(sub[6:10]))
	maxRecs := uint64(len(sub)-10) / 11
	if numRecs > maxRecs {
		numRecs = maxRecs
	}
	lo, hi := 0, int(numRecs)-1
	recIdx := -1
	for lo <= hi {
		mid := (lo + hi) >> 1
		off := 10 + mid*11
		sel := readUint24BE(sub[off : off+3])
		if vs < sel {
			hi = mid - 1
		} else if vs > sel {
			lo = mid + 1
		} else {
			recIdx = mid
			break
		}
	}
	if recIdx < 0 {
		return 0, false, false
	}
	recOff := 10 + recIdx*11
	defOff := uint64(binary.BigEndian.Uint32(sub[recOff+3 : recOff+7]))
	nonDefOff := uint64(binary.BigEndian.Uint32(sub[recOff+7 : recOff+11]))
	if nonDefOff > 0 && nonDefOff+4 <= uint64(len(sub)) {
		nd := sub[nonDefOff:]
		cnt := uint64(binary.BigEndian.Uint32(nd[0:4]))
		maxCnt := uint64(len(nd)-4) / 5
		if cnt > maxCnt {
			cnt = maxCnt
		}
		lo, hi = 0, int(cnt)-1
		for lo <= hi {
			mid := (lo + hi) >> 1
			off := 4 + mid*5
			u := readUint24BE(nd[off : off+3])
			if code < u {
				hi = mid - 1
			} else if code > u {
				lo = mid + 1
			} else {
				gid := binary.BigEndian.Uint16(nd[off+3 : off+5])
				if gid != 0 {
					return gid, false, true
				}
				break
			}
		}
	}
	if defOff > 0 && defOff+4 <= uint64(len(sub)) {
		df := sub[defOff:]
		cnt := uint64(binary.BigEndian.Uint32(df[0:4]))
		maxCnt := uint64(len(df)-4) / 4
		if cnt > maxCnt {
			cnt = maxCnt
		}
		lo, hi = 0, int(cnt)-1
		for lo <= hi {
			mid := (lo + hi) >> 1
			off := 4 + mid*4
			start := readUint24BE(df[off : off+3])
			end := start + uint32(df[off+3])
			if code < start {
				hi = mid - 1
			} else if code > end {
				lo = mid + 1
			} else {
				return 0, true, true
			}
		}
	}
	return 0, false, false
}

// lookupCmapSubtable 按cmap子表格式0/4/6/12查找码点
// 入参: sub cmap子表字节切片, code 目标字符码点
// 返回: uint16 对应的字形编号, bool 是否命中映射
func lookupCmapSubtable(sub []byte, code uint32) (uint16, bool) {
	if len(sub) < 4 {
		return 0, false
	}
	switch binary.BigEndian.Uint16(sub[:2]) {
	case 0:
		if code < 256 && int(6+code) < len(sub) {
			return uint16(sub[6+code]), true
		}
	case 4:
		if code > 0xFFFF || len(sub) < 14 {
			return 0, false
		}
		segCount := int(binary.BigEndian.Uint16(sub[6:])) / 2
		endOff := 14
		startOff := endOff + segCount*2 + 2
		deltaOff := startOff + segCount*2
		rangeOff := deltaOff + segCount*2
		if rangeOff+segCount*2 > len(sub) {
			return 0, false
		}
		c := uint16(code)
		lo, hi := 0, segCount-1
		for lo <= hi {
			mid := (lo + hi) >> 1
			endCode := binary.BigEndian.Uint16(sub[endOff+mid*2:])
			if c > endCode {
				lo = mid + 1
				continue
			}
			startCode := binary.BigEndian.Uint16(sub[startOff+mid*2:])
			if c < startCode {
				hi = mid - 1
				continue
			}
			delta := int16(binary.BigEndian.Uint16(sub[deltaOff+mid*2:]))
			ro := int(binary.BigEndian.Uint16(sub[rangeOff+mid*2:]))
			if ro == 0 {
				return uint16(int32(c) + int32(delta)), true
			}
			glyphOff := rangeOff + mid*2 + ro + int(c-startCode)*2
			if glyphOff+2 > len(sub) {
				return 0, false
			}
			gid := binary.BigEndian.Uint16(sub[glyphOff:])
			if gid == 0 {
				return 0, false
			}
			return uint16(int32(gid) + int32(delta)), true
		}
	case 6:
		if len(sub) < 10 {
			return 0, false
		}
		first := uint32(binary.BigEndian.Uint16(sub[6:]))
		count := uint32(binary.BigEndian.Uint16(sub[8:]))
		if code >= first && code < first+count {
			off := 10 + int(code-first)*2
			if off+2 <= len(sub) {
				return binary.BigEndian.Uint16(sub[off:]), true
			}
		}
	case 12:
		if len(sub) < 16 {
			return 0, false
		}
		numGroups := uint64(binary.BigEndian.Uint32(sub[12:]))
		maxGroups := uint64(len(sub)-16) / 12
		if numGroups > maxGroups {
			numGroups = maxGroups
		}
		lo, hi := 0, int(numGroups)-1
		for lo <= hi {
			mid := (lo + hi) >> 1
			off := 16 + mid*12
			start := binary.BigEndian.Uint32(sub[off:])
			end := binary.BigEndian.Uint32(sub[off+4:])
			if code < start {
				hi = mid - 1
			} else if code > end {
				lo = mid + 1
			} else {
				startGID := binary.BigEndian.Uint32(sub[off+8:])
				return uint16(startGID + (code - start)), true
			}
		}
	}
	return 0, false
}

// decodeSimpleGlyph 解码单个TrueType简单字形的点列和轮廓终点索引
// 入参: raw 单个glyf字形字节切片, numContours 轮廓数量, budget 轮廓与点数安全预算
// 返回: []ttPoint 解码后的轮廓点列, []int 各轮廓终点索引切片, error 截断或超限错误
func decodeSimpleGlyph(raw []byte, numContours int, budget *ttBudget) ([]ttPoint, []int, error) {
	if numContours > ttMaxContours || budget.contours+numContours > ttMaxContours {
		return nil, nil, fmt.Errorf("TrueType contour limit exceeded")
	}
	budget.contours += numContours
	pos := 10
	if pos+numContours*2+2 > len(raw) {
		return nil, nil, fmt.Errorf("truncated TrueType contour header")
	}
	endPts := make([]int, numContours)
	lastEnd := -1
	for i := 0; i < numContours; i++ {
		ep := int(binary.BigEndian.Uint16(raw[pos:]))
		pos += 2
		if ep < lastEnd {
			return nil, nil, fmt.Errorf("invalid TrueType contour endpoint")
		}
		endPts[i] = ep
		lastEnd = ep
	}
	numPoints := lastEnd + 1
	if numPoints <= 0 || numPoints > ttMaxPoints || budget.points+numPoints > ttMaxPoints {
		return nil, nil, fmt.Errorf("TrueType point limit exceeded")
	}
	budget.points += numPoints
	instrLen := int(binary.BigEndian.Uint16(raw[pos:]))
	pos += 2 + instrLen
	if pos > len(raw) {
		return nil, nil, fmt.Errorf("truncated TrueType instructions")
	}
	var stackFlags [256]byte
	var flags []byte
	if numPoints <= len(stackFlags) {
		flags = stackFlags[:numPoints]
	} else {
		flags = make([]byte, numPoints)
	}
	for i := 0; i < numPoints; {
		if pos >= len(raw) {
			return nil, nil, fmt.Errorf("truncated TrueType flags")
		}
		f := raw[pos]
		pos++
		flags[i] = f
		i++
		if f&0x08 != 0 {
			if pos >= len(raw) {
				return nil, nil, fmt.Errorf("truncated TrueType flag repeat")
			}
			rep := int(raw[pos])
			pos++
			for r := 0; r < rep && i < numPoints; r++ {
				flags[i] = f
				i++
			}
		}
	}
	pts := make([]ttPoint, numPoints)
	var curX float64
	for i, f := range flags {
		pts[i].onCurve = f&0x01 != 0
		if f&0x02 != 0 {
			if pos >= len(raw) {
				return nil, nil, fmt.Errorf("truncated TrueType x byte")
			}
			dx := float64(raw[pos])
			pos++
			if f&0x10 == 0 {
				dx = -dx
			}
			curX += dx
		} else if f&0x10 == 0 {
			if pos+2 > len(raw) {
				return nil, nil, fmt.Errorf("truncated TrueType x word")
			}
			curX += float64(int16(binary.BigEndian.Uint16(raw[pos:])))
			pos += 2
		}
		pts[i].x = curX
	}
	var curY float64
	for i, f := range flags {
		if f&0x04 != 0 {
			if pos >= len(raw) {
				return nil, nil, fmt.Errorf("truncated TrueType y byte")
			}
			dy := float64(raw[pos])
			pos++
			if f&0x20 == 0 {
				dy = -dy
			}
			curY += dy
		} else if f&0x20 == 0 {
			if pos+2 > len(raw) {
				return nil, nil, fmt.Errorf("truncated TrueType y word")
			}
			curY += float64(int16(binary.BigEndian.Uint16(raw[pos:])))
			pos += 2
		}
		pts[i].y = curY
	}
	return pts, endPts, nil
}

// mulAffine 计算两个2x3仿射矩阵的乘积a*b
// 入参: a 左操作2x3仿射矩阵, b 右操作2x3仿射矩阵
// 返回: [6]float64 复合后的2x3仿射矩阵
func mulAffine(a, b [6]float64) [6]float64 {
	return [6]float64{
		a[0]*b[0] + a[2]*b[1],
		a[1]*b[0] + a[3]*b[1],
		a[0]*b[2] + a[2]*b[3],
		a[1]*b[2] + a[3]*b[3],
		a[0]*b[4] + a[2]*b[5] + a[4],
		a[1]*b[4] + a[3]*b[5] + a[5],
	}
}

// emitTrueTypeContours 将TrueType点列转换为直线与二次贝塞尔轮廓写入PathBuilder
// 入参: pb 目标路径构建器, pts 轮廓点列, endPts 各轮廓终点索引, compMat 组件局部仿射矩阵, fontMat 字体归一化矩阵
func emitTrueTypeContours(pb *gfxgo.PathBuilder, pts []ttPoint, endPts []int, compMat, fontMat [6]float64) {
	totalMat := mulAffine(fontMat, compMat)
	pureScale := totalMat[1] == 0 && totalMat[2] == 0 && totalMat[4] == 0 && totalMat[5] == 0
	sx, sy := totalMat[0], totalMat[3]
	xform := func(x, y float64) gfxgo.Point {
		if pureScale {
			return gfxgo.Point{X: x * sx, Y: y * sy}
		}
		return applyFontMatrix(totalMat, x, y)
	}
	start := 0
	for _, end := range endPts {
		n := end - start + 1
		if n < 2 {
			start = end + 1
			continue
		}
		contour := pts[start : end+1]
		start = end + 1
		var firstPt gfxgo.Point
		idx := 0
		if contour[0].onCurve {
			firstPt = xform(contour[0].x, contour[0].y)
			idx = 1
		} else if contour[n-1].onCurve {
			firstPt = xform(contour[n-1].x, contour[n-1].y)
			n--
		} else {
			mx := (contour[0].x + contour[n-1].x) * 0.5
			my := (contour[0].y + contour[n-1].y) * 0.5
			firstPt = xform(mx, my)
		}
		pb.MoveTo(firstPt)
		for idx < n {
			p := contour[idx]
			if p.onCurve {
				pb.LineTo(xform(p.x, p.y))
				idx++
				continue
			}
			ctrl := xform(p.x, p.y)
			if idx+1 < n {
				next := contour[idx+1]
				if next.onCurve {
					pb.QuadTo(ctrl, xform(next.x, next.y))
					idx += 2
				} else {
					mid := xform((p.x+next.x)*0.5, (p.y+next.y)*0.5)
					pb.QuadTo(ctrl, mid)
					idx++
				}
			} else {
				pb.QuadTo(ctrl, firstPt)
				idx++
			}
		}
		pb.Close()
	}
}

// parsePostNames 解析post表1.0/2.0的字形名称到编号映射
// 入参: post post表原始字节切片, numGlyphs 字形总数
// 返回: map[string]uint16 字形名称到字形编号映射
func parsePostNames(post []byte, numGlyphs int) map[string]uint16 {
	if len(post) < 32 {
		return nil
	}
	ver := binary.BigEndian.Uint32(post[:4])
	if ver == 0x00010000 {
		m := make(map[string]uint16, len(macPostNames))
		for i, name := range macPostNames {
			if numGlyphs > 0 && i >= numGlyphs {
				break
			}
			m[name] = uint16(i)
		}
		return m
	}
	if ver != 0x00020000 || len(post) < 34 {
		return nil
	}
	count := int(binary.BigEndian.Uint16(post[32:]))
	if 34+count*2 > len(post) {
		return nil
	}
	indices := make([]uint16, count)
	for i := 0; i < count; i++ {
		indices[i] = binary.BigEndian.Uint16(post[34+i*2:])
	}
	var extra []string
	for pos := 34 + count*2; pos < len(post); {
		l := int(post[pos])
		pos++
		if pos+l > len(post) {
			break
		}
		extra = append(extra, string(post[pos:pos+l]))
		pos += l
	}
	m := make(map[string]uint16, count)
	for gid, idx := range indices {
		var name string
		if int(idx) < len(macPostNames) {
			name = macPostNames[idx]
		} else if extraIdx := int(idx) - len(macPostNames); extraIdx >= 0 && extraIdx < len(extra) {
			name = extra[extraIdx]
		}
		if name != "" {
			if _, exists := m[name]; !exists {
				m[name] = uint16(gid)
			}
		}
	}
	return m
}

// runeToGlyphName 返回常用ASCII字符对应的PostScript字形名称
// 入参: r Unicode码点
// 返回: string PostScript字形名称，未覆盖返回空串
func runeToGlyphName(r rune) string {
	if r >= 32 && r <= 126 {
		idx := int(r) - 29
		if idx >= 0 && idx < len(macPostNames) {
			return macPostNames[idx]
		}
	}
	return ""
}

// lookupRune 在cmap子表中查找Unicode码点对应的字形编号
// 入参: r Unicode码点
// 返回: uint16 字形编号, bool 是否命中
func (s *sfntFace) lookupRune(r rune) (uint16, bool) {
	if len(s.cmap) < 4 || r < 0 {
		return 0, false
	}
	if gid, ok := lookupCmapSubtable(s.cmap, uint32(r)); ok && gid != 0 {
		return gid, true
	}
	if s.cmapSymbolic && r <= 0xFF {
		if gid, ok := lookupCmapSubtable(s.cmap, 0xF000+uint32(r)); ok && gid != 0 {
			return gid, true
		}
	}
	return 0, false
}

// lookupRuneVariant 通过cmap Format 14查询基础码点与变体选择符对应的字形编号（含默认与非默认UVS/IVS）
// 入参: r 基础Unicode码点, vs 变体选择符码点
// 返回: uint16 字形编号, bool 是否为默认变体映射, bool 是否命中Format 14映射
func (s *sfntFace) lookupRuneVariant(r, vs rune) (uint16, bool, bool) {
	if len(s.cmapUVS) < 10 || r < 0 || vs < 0 {
		return 0, false, false
	}
	gid, isDef, found := lookupCmapFormat14(s.cmapUVS, uint32(r), uint32(vs))
	if !found {
		return 0, false, false
	}
	if !isDef {
		return gid, false, true
	}
	defGID, ok := s.lookupRune(r)
	if !ok {
		return 0, false, false
	}
	return defGID, true, true
}

// hasUVS 判断字体是否包含OpenType cmap Format 14变体选择符子表
// 返回: bool 是否存在有效Format 14子表
func (s *sfntFace) hasUVS() bool {
	return len(s.cmapUVS) >= 10
}

// lookupName 从post表按字形名称查找字形编号（首次访问时惰性解析post名称表）
// 入参: name PostScript字形名称
// 返回: uint16 字形编号, bool 是否命中
func (s *sfntFace) lookupName(name string) (uint16, bool) {
	if len(s.postRaw) < 32 {
		return 0, false
	}
	s.postOnce.Do(func() {
		s.postNames = parsePostNames(s.postRaw, s.numGlyphs)
	})
	if s.postNames == nil {
		return 0, false
	}
	gid, ok := s.postNames[name]
	return gid, ok
}

// advance 查询hmtx表中的字形前进宽度（设计单位）
// 入参: gid 字形编号
// 返回: float64 设计单位水平前进宽度, bool 是否查询成功
func (s *sfntFace) advance(gid uint16) (float64, bool) {
	if len(s.hmtx) < 4 || s.numHMetrics <= 0 {
		return 0, false
	}
	idx := int(gid)
	if idx >= s.numHMetrics {
		idx = s.numHMetrics - 1
	}
	if idx*4+2 > len(s.hmtx) {
		return 0, false
	}
	return float64(binary.BigEndian.Uint16(s.hmtx[idx*4:])), true
}

// lsb 查询hmtx表中的字形左侧边距（设计单位）
// 入参: gid 字形编号
// 返回: float64 设计单位左侧边距, bool 是否查询成功
func (s *sfntFace) lsb(gid uint16) (float64, bool) {
	if len(s.hmtx) < 4 || s.numHMetrics <= 0 {
		return 0, false
	}
	idx := int(gid)
	if idx < s.numHMetrics {
		off := idx*4 + 2
		if off+2 > len(s.hmtx) {
			return 0, false
		}
		return float64(int16(binary.BigEndian.Uint16(s.hmtx[off:]))), true
	}
	off := s.numHMetrics*4 + (idx-s.numHMetrics)*2
	if off+2 > len(s.hmtx) {
		return 0, false
	}
	return float64(int16(binary.BigEndian.Uint16(s.hmtx[off:]))), true
}

// glyphBBox 读取glyf表中指定字形头部的原始设计单位包围盒（空字形返回false）
// 入参: gid 字形编号
// 返回: int16 xMin, int16 yMin, int16 xMax, int16 yMax, bool 是否存在非空轮廓记录
func (s *sfntFace) glyphBBox(gid uint16) (int16, int16, int16, int16, bool) {
	if len(s.glyf) == 0 {
		return 0, 0, 0, 0, false
	}
	start, end, ok := s.glyphRange(gid)
	if !ok || end <= start || uint64(end) > uint64(len(s.glyf)) || end-start < 10 {
		return 0, 0, 0, 0, false
	}
	raw := s.glyf[start:end]
	if int16(binary.BigEndian.Uint16(raw[0:2])) == 0 {
		return 0, 0, 0, 0, false
	}
	return int16(binary.BigEndian.Uint16(raw[2:4])), int16(binary.BigEndian.Uint16(raw[4:6])), int16(binary.BigEndian.Uint16(raw[6:8])), int16(binary.BigEndian.Uint16(raw[8:10])), true
}

// outlineWithVariation 解码TrueType字形轮廓并在提供可变字体坐标时应用gvar增量插值
// 入参: gid 字形编号, mat 2x3字体归一化矩阵, v 可变字体表聚合结构, coords 当前归一化轴坐标
// 返回: gfxgo.Path 归一化矢量轮廓路径, error 解码错误
func (s *sfntFace) outlineWithVariation(gid uint16, mat [6]float64, v *sfntVariation, coords []float64) (gfxgo.Path, error) {
	var pb gfxgo.PathBuilder
	var budget ttBudget
	if err := s.appendGlyph(&pb, gid, [6]float64{1, 0, 0, 1, 0, 0}, mat, 0, &budget, v, coords); err != nil {
		return gfxgo.Path{}, err
	}
	return pb.Build(), nil
}

// appendGlyph 递归展开简单或复合TrueType字形到PathBuilder（支持gvar轮廓与组件增量插值）
// 入参: pb 目标路径构建器, gid 字形编号, compMat 组件累积仿射矩阵, fontMat 字体归一化矩阵, depth 当前递归深度, budget 递归与点数预算, v 可变字体表, coords 当前归一化轴坐标
// 返回: error 解码或超限错误
func (s *sfntFace) appendGlyph(pb *gfxgo.PathBuilder, gid uint16, compMat, fontMat [6]float64, depth int, budget *ttBudget, v *sfntVariation, coords []float64) error {
	if depth >= ttMaxDepth || budget.hasActive(gid) {
		return nil
	}
	start, end, ok := s.glyphRange(gid)
	if !ok || end <= start || uint64(end) > uint64(len(s.glyf)) || end-start < 10 {
		return nil
	}
	raw := s.glyf[start:end]
	numContours := int(int16(binary.BigEndian.Uint16(raw[0:2])))
	if numContours == 0 {
		return nil
	}
	if numContours > 0 {
		pts, endPts, err := decodeSimpleGlyph(raw, numContours, budget)
		if err != nil {
			return err
		}
		if v != nil && v.gvar != nil && len(coords) > 0 {
			v.gvar.applySimpleDeltasWithLSB(gid, pts, endPts, coords, depth == 0)
		}
		emitTrueTypeContours(pb, pts, endPts, compMat, fontMat)
		return nil
	}
	budget.active[budget.activeLen] = gid
	budget.activeLen++
	defer func() { budget.activeLen-- }()
	return s.decodeCompositeGlyph(pb, gid, raw[10:], compMat, fontMat, depth, budget, v, coords)
}

// decodeCompositeGlyph 解码TrueType复合字形并递归绘制子组件（支持控制点索引对齐与gvar组件平移增量）
// 入参: pb 目标路径构建器, gid 当前复合字形编号, raw 复合字形组件字节流, parentMat 父组件累积仿射矩阵, fontMat 字体归一化矩阵, depth 当前递归深度, budget 递归与点数预算, v 可变字体表, coords 当前归一化轴坐标
// 返回: error 解码或超限错误
func (s *sfntFace) decodeCompositeGlyph(pb *gfxgo.PathBuilder, gid uint16, raw []byte, parentMat, fontMat [6]float64, depth int, budget *ttBudget, v *sfntVariation, coords []float64) error {
	pts, endPts, err := s.decodeCompositePoints(gid, raw, parentMat, depth, budget, v, coords)
	if err != nil {
		return err
	}
	if len(pts) > 0 && len(endPts) > 0 {
		emitTrueTypeContours(pb, pts, endPts, [6]float64{1, 0, 0, 1, 0, 0}, fontMat)
	}
	return nil
}

// decodeGlyphPoints 递归收集简单或复合TrueType字形的原始轮廓控制点与轮廓终点索引
// 入参: gid 字形编号, compMat 组件累积仿射矩阵, depth 当前递归深度, budget 递归与点数预算, v 可变字体表, coords 当前归一化轴坐标
// 返回: []ttPoint 变换后的控制点切片, []int 各轮廓终点索引, error 解码或超限错误
func (s *sfntFace) decodeGlyphPoints(gid uint16, compMat [6]float64, depth int, budget *ttBudget, v *sfntVariation, coords []float64) ([]ttPoint, []int, error) {
	if depth >= ttMaxDepth || budget.hasActive(gid) {
		return nil, nil, nil
	}
	start, end, ok := s.glyphRange(gid)
	if !ok || end <= start || uint64(end) > uint64(len(s.glyf)) || end-start < 10 {
		return nil, nil, nil
	}
	raw := s.glyf[start:end]
	numContours := int(int16(binary.BigEndian.Uint16(raw[0:2])))
	if numContours == 0 {
		return nil, nil, nil
	}
	if numContours > 0 {
		pts, endPts, err := decodeSimpleGlyph(raw, numContours, budget)
		if err != nil {
			return nil, nil, err
		}
		if v != nil && v.gvar != nil && len(coords) > 0 {
			v.gvar.applySimpleDeltasWithLSB(gid, pts, endPts, coords, depth == 0)
		}
		if compMat != ([6]float64{1, 0, 0, 1, 0, 0}) {
			for i := range pts {
				nx := compMat[0]*pts[i].x + compMat[2]*pts[i].y + compMat[4]
				ny := compMat[1]*pts[i].x + compMat[3]*pts[i].y + compMat[5]
				pts[i].x = nx
				pts[i].y = ny
			}
		}
		return pts, endPts, nil
	}
	budget.active[budget.activeLen] = gid
	budget.activeLen++
	defer func() { budget.activeLen-- }()
	return s.decodeCompositePoints(gid, raw[10:], compMat, depth, budget, v, coords)
}

// decodeCompositePoints 展开复合TrueType字形全部子组件点列并执行XY偏移或控制点索引对齐
// 入参: gid 当前复合字形编号, raw 复合字形组件字节流, parentMat 父组件累积仿射矩阵, depth 当前递归深度, budget 递归与点数预算, v 可变字体表, coords 当前归一化轴坐标
// 返回: []ttPoint 合并变换后的控制点切片, []int 合并后的轮廓终点索引, error 解码或超限错误
func (s *sfntFace) decodeCompositePoints(gid uint16, raw []byte, parentMat [6]float64, depth int, budget *ttBudget, v *sfntVariation, coords []float64) ([]ttPoint, []int, error) {
	var compDeltas [][2]float64
	lsbShift := 0.0
	if v != nil && v.gvar != nil && len(coords) > 0 {
		compCnt := s.compositeComponentCount(gid)
		if d, lsb, _, ok := v.gvar.compositeDeltasRaw(gid, compCnt, coords); ok {
			compDeltas = d
			lsbShift = lsb
		}
	}
	var accPts []ttPoint
	var accEndPts []int
	pos := 0
	compIdx := 0
	for {
		if pos+4 > len(raw) {
			break
		}
		budget.components++
		if budget.components > ttMaxComponents {
			return nil, nil, fmt.Errorf("TrueType component limit exceeded")
		}
		flags := binary.BigEndian.Uint16(raw[pos:])
		subGID := binary.BigEndian.Uint16(raw[pos+2:])
		pos += 4
		var arg1, arg2 int
		if flags&0x0001 != 0 {
			if pos+4 > len(raw) {
				break
			}
			if flags&0x0002 != 0 {
				arg1 = int(int16(binary.BigEndian.Uint16(raw[pos:])))
				arg2 = int(int16(binary.BigEndian.Uint16(raw[pos+2:])))
			} else {
				arg1 = int(binary.BigEndian.Uint16(raw[pos:]))
				arg2 = int(binary.BigEndian.Uint16(raw[pos+2:]))
			}
			pos += 4
		} else {
			if pos+2 > len(raw) {
				break
			}
			if flags&0x0002 != 0 {
				arg1 = int(int8(raw[pos]))
				arg2 = int(int8(raw[pos+1]))
			} else {
				arg1 = int(raw[pos])
				arg2 = int(raw[pos+1])
			}
			pos += 2
		}
		m := [6]float64{1, 0, 0, 1, 0, 0}
		truncated := false
		switch {
		case flags&0x0008 != 0:
			if pos+2 > len(raw) {
				truncated = true
				break
			}
			sc := float64(int16(binary.BigEndian.Uint16(raw[pos:]))) / 16384.0
			pos += 2
			m[0], m[3] = sc, sc
		case flags&0x0040 != 0:
			if pos+4 > len(raw) {
				truncated = true
				break
			}
			m[0] = float64(int16(binary.BigEndian.Uint16(raw[pos:]))) / 16384.0
			m[3] = float64(int16(binary.BigEndian.Uint16(raw[pos+2:]))) / 16384.0
			pos += 4
		case flags&0x0080 != 0:
			if pos+8 > len(raw) {
				truncated = true
				break
			}
			m[0] = float64(int16(binary.BigEndian.Uint16(raw[pos:]))) / 16384.0
			m[1] = float64(int16(binary.BigEndian.Uint16(raw[pos+2:]))) / 16384.0
			m[2] = float64(int16(binary.BigEndian.Uint16(raw[pos+4:]))) / 16384.0
			m[3] = float64(int16(binary.BigEndian.Uint16(raw[pos+6:]))) / 16384.0
			pos += 8
		}
		if truncated {
			break
		}
		var subPts []ttPoint
		var subEndPts []int
		var err error
		if flags&0x0002 != 0 {
			tx, ty := float64(arg1), float64(arg2)
			if flags&0x0800 != 0 {
				tx, ty = m[0]*tx+m[2]*ty, m[1]*tx+m[3]*ty
			}
			if compIdx < len(compDeltas) {
				tx += math.Round(compDeltas[compIdx][0])
				ty += math.Round(compDeltas[compIdx][1])
			}
			m[4], m[5] = tx, ty
			subPts, subEndPts, err = s.decodeGlyphPoints(subGID, m, depth+1, budget, v, coords)
		} else {
			subPts, subEndPts, err = s.decodeGlyphPoints(subGID, m, depth+1, budget, v, coords)
			if err == nil && arg1 >= 0 && arg1 < len(accPts) && arg2 >= 0 && arg2 < len(subPts) {
				dx := accPts[arg1].x - subPts[arg2].x
				dy := accPts[arg1].y - subPts[arg2].y
				for i := range subPts {
					subPts[i].x += dx
					subPts[i].y += dy
				}
			}
		}
		if err != nil {
			return nil, nil, err
		}
		if len(subPts) > 0 && len(subEndPts) > 0 {
			basePt := len(accPts)
			accPts = append(accPts, subPts...)
			for _, e := range subEndPts {
				accEndPts = append(accEndPts, basePt+e)
			}
		}
		compIdx++
		if flags&0x0020 == 0 {
			break
		}
	}
	if depth == 0 && lsbShift != 0 {
		shift := math.Round(lsbShift)
		for i := range accPts {
			accPts[i].x -= shift
		}
	}
	if parentMat != ([6]float64{1, 0, 0, 1, 0, 0}) {
		for i := range accPts {
			nx := parentMat[0]*accPts[i].x + parentMat[2]*accPts[i].y + parentMat[4]
			ny := parentMat[1]*accPts[i].x + parentMat[3]*accPts[i].y + parentMat[5]
			accPts[i].x = nx
			accPts[i].y = ny
		}
	}
	return accPts, accEndPts, nil
}

// hasActive 判断字形编号是否已在当前递归调用链中
// 入参: gid 待检测字形编号
// 返回: bool 是否存在递归环路
func (b *ttBudget) hasActive(gid uint16) bool {
	for i := 0; i < b.activeLen; i++ {
		if b.active[i] == gid {
			return true
		}
	}
	return false
}

// glyphRange 直接从原始loca字节读取字形在glyf表中的起止偏移并钳制边界
// 入参: gid 字形编号
// 返回: uint32 起始偏移, uint32 结束偏移, bool 索引是否有效
func (s *sfntFace) glyphRange(gid uint16) (uint32, uint32, bool) {
	idx := int(gid)
	if idx+1 >= s.locaCount {
		return 0, 0, false
	}
	var start, end uint32
	if s.locaShort {
		off := idx * 2
		start = uint32(binary.BigEndian.Uint16(s.locaRaw[off:])) * 2
		end = uint32(binary.BigEndian.Uint16(s.locaRaw[off+2:])) * 2
	} else {
		off := idx * 4
		start = binary.BigEndian.Uint32(s.locaRaw[off:])
		end = binary.BigEndian.Uint32(s.locaRaw[off+4:])
	}
	glyfLen := uint32(len(s.glyf))
	if start > glyfLen {
		start = glyfLen
	}
	if end > glyfLen {
		end = glyfLen
	}
	return start, end, true
}

// compositeComponentCount 零分配统计单个TrueType复合字形的直接子组件数量
// 入参: gid 目标字形编号
// 返回: int 直接子组件数量
func (s *sfntFace) compositeComponentCount(gid uint16) int {
	start, end, ok := s.glyphRange(gid)
	if !ok || end <= start || uint64(end) > uint64(len(s.glyf)) || end-start < 10 {
		return 0
	}
	raw := s.glyf[start:end]
	if int16(binary.BigEndian.Uint16(raw[0:2])) >= 0 {
		return 0
	}
	comp := raw[10:]
	cnt := 0
	for pos := 0; pos+4 <= len(comp); {
		flags := binary.BigEndian.Uint16(comp[pos:])
		cnt++
		pos += 4
		if flags&0x0001 != 0 {
			pos += 4
		} else {
			pos += 2
		}
		switch {
		case flags&0x0008 != 0:
			pos += 2
		case flags&0x0040 != 0:
			pos += 4
		case flags&0x0080 != 0:
			pos += 8
		}
		if flags&0x0020 == 0 {
			break
		}
	}
	return cnt
}
