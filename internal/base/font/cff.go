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
	"slices"
	"strconv"

	"github.com/xiaoqidun/gfxgo"
)

// cffExpertCharset 保存CFF专家字符集SID表
var cffExpertCharset = [...]uint16{
	0, 1, 229, 230, 231, 232, 233, 234, 235, 236, 237, 238, 13, 14, 15, 99,
	239, 240, 241, 242, 243, 244, 245, 246, 247, 248, 27, 28, 249, 250, 251, 252,
	253, 254, 255, 256, 257, 258, 259, 260, 261, 262, 263, 264, 265, 266, 109, 110,
	267, 268, 269, 270, 271, 272, 273, 274, 275, 276, 277, 278, 279, 280, 281, 282,
	283, 284, 285, 286, 287, 288, 289, 290, 291, 292, 293, 294, 295, 296, 297, 298,
	299, 300, 301, 302, 303, 304, 305, 306, 307, 308, 309, 310, 311, 312, 313, 314,
	315, 316, 317, 318, 158, 155, 163, 319, 320, 321, 322, 323, 324, 325, 326, 150,
	164, 169, 327, 328, 329, 330, 331, 332, 333, 334, 335, 336, 337, 338, 339, 340,
	341, 342, 343, 344, 345, 346, 347, 348, 349, 350, 351, 352, 353, 354, 355, 356,
	357, 358, 359, 360, 361, 362, 363, 364, 365, 366, 367, 368, 369, 370, 371, 372,
	373, 374, 375, 376, 377, 378,
}

// cffExpertSubsetCharset 保存CFF专家子集字符集SID表
var cffExpertSubsetCharset = [...]uint16{
	0, 1, 231, 232, 235, 236, 237, 238, 13, 14, 15, 99, 239, 240, 241, 242,
	243, 244, 245, 246, 247, 248, 27, 28, 249, 250, 251, 253, 254, 255, 256, 257,
	258, 259, 260, 261, 262, 263, 264, 265, 266, 109, 110, 267, 268, 269, 270, 272,
	300, 301, 302, 305, 314, 315, 158, 155, 163, 320, 321, 322, 323, 324, 325, 326,
	150, 164, 169, 327, 328, 329, 330, 331, 332, 333, 334, 335, 336, 337, 338, 339,
	340, 341, 342, 343, 344, 345, 346,
}

// cffStandardStrings 保存CFF规范391个预定义标准字符串
var cffStandardStrings = [...]string{
	".notdef", "space", "exclam", "quotedbl", "numbersign", "dollar", "percent", "ampersand",
	"quoteright", "parenleft", "parenright", "asterisk", "plus", "comma", "hyphen", "period",
	"slash", "zero", "one", "two", "three", "four", "five", "six", "seven", "eight", "nine",
	"colon", "semicolon", "less", "equal", "greater", "question", "at", "A", "B", "C", "D", "E",
	"F", "G", "H", "I", "J", "K", "L", "M", "N", "O", "P", "Q", "R", "S", "T", "U", "V", "W",
	"X", "Y", "Z", "bracketleft", "backslash", "bracketright", "asciicircum", "underscore",
	"quoteleft", "a", "b", "c", "d", "e", "f", "g", "h", "i", "j", "k", "l", "m", "n", "o", "p",
	"q", "r", "s", "t", "u", "v", "w", "x", "y", "z", "braceleft", "bar", "braceright",
	"asciitilde", "exclamdown", "cent", "sterling", "fraction", "yen", "florin", "section",
	"currency", "quotesingle", "quotedblleft", "guillemotleft", "guilsinglleft", "guilsinglright",
	"fi", "fl", "endash", "dagger", "daggerdbl", "periodcentered", "paragraph", "bullet",
	"quotesinglbase", "quotedblbase", "quotedblright", "guillemotright", "ellipsis", "perthousand",
	"questiondown", "grave", "acute", "circumflex", "tilde", "macron", "breve", "dotaccent",
	"dieresis", "ring", "cedilla", "hungarumlaut", "ogonek", "caron", "emdash", "AE",
	"ordfeminine", "Lslash", "Oslash", "OE", "ordmasculine", "ae", "dotlessi", "lslash", "oslash",
	"oe", "germandbls", "onesuperior", "logicalnot", "mu", "trademark", "Eth", "onehalf",
	"plusminus", "Thorn", "onequarter", "divide", "brokenbar", "degree", "thorn",
	"threequarters", "twosuperior", "registered", "minus", "eth", "multiply", "threesuperior",
	"copyright", "Aacute", "Acircumflex", "Adieresis", "Agrave", "Aring", "Atilde", "Ccedilla",
	"Eacute", "Ecircumflex", "Edieresis", "Egrave", "Iacute", "Icircumflex", "Idieresis",
	"Igrave", "Ntilde", "Oacute", "Ocircumflex", "Odieresis", "Ograve", "Otilde", "Scaron",
	"Uacute", "Ucircumflex", "Udieresis", "Ugrave", "Yacute", "Ydieresis", "Zcaron", "aacute",
	"acircumflex", "adieresis", "agrave", "aring", "atilde", "ccedilla", "eacute", "ecircumflex",
	"edieresis", "egrave", "iacute", "icircumflex", "idieresis", "igrave", "ntilde", "oacute",
	"ocircumflex", "odieresis", "ograve", "otilde", "scaron", "uacute", "ucircumflex",
	"udieresis", "ugrave", "yacute", "ydieresis", "zcaron", "exclamsmall", "Hungarumlautsmall",
	"dollaroldstyle", "dollarsuperior", "ampersandsmall", "Acutesmall", "parenleftsuperior",
	"parenrightsuperior", "twodotenleader", "onedotenleader", "zerooldstyle", "oneoldstyle",
	"twooldstyle", "threeoldstyle", "fouroldstyle", "fiveoldstyle", "sixoldstyle",
	"sevenoldstyle", "eightoldstyle", "nineoldstyle", "commasuperior", "threequartersemdash",
	"periodsuperior", "questionsmall", "asuperior", "bsuperior", "centsuperior", "dsuperior",
	"esuperior", "isuperior", "lsuperior", "msuperior", "nsuperior", "osuperior", "rsuperior",
	"ssuperior", "tsuperior", "ff", "ffi", "ffl", "parenleftinferior", "parenrightinferior",
	"Circumflexsmall", "hyphensuperior", "Gravesmall", "Asmall", "Bsmall", "Csmall", "Dsmall",
	"Esmall", "Fsmall", "Gsmall", "Hsmall", "Ismall", "Jsmall", "Ksmall", "Lsmall", "Msmall",
	"Nsmall", "Osmall", "Psmall", "Qsmall", "Rsmall", "Ssmall", "Tsmall", "Usmall", "Vsmall",
	"Wsmall", "Xsmall", "Ysmall", "Zsmall", "colonmonetary", "onefitted", "rupiah", "Tildesmall",
	"exclamdownsmall", "centoldstyle", "Lslashsmall", "Scaronsmall", "Zcaronsmall",
	"Dieresissmall", "Brevesmall", "Caronsmall", "Dotaccentsmall", "Macronsmall", "figuredash",
	"hypheninferior", "Ogoneksmall", "Ringsmall", "Cedillasmall", "questiondownsmall",
	"oneeighth", "threeeighths", "fiveeighths", "seveneighths", "onethird", "twothirds",
	"zerosuperior", "foursuperior", "fivesuperior", "sixsuperior", "sevensuperior",
	"eightsuperior", "ninesuperior", "zeroinferior", "oneinferior", "twoinferior",
	"threeinferior", "fourinferior", "fiveinferior", "sixinferior", "seveninferior",
	"eightinferior", "nineinferior", "centinferior", "dollarinferior", "periodinferior",
	"commainferior", "Agravesmall", "Aacutesmall", "Acircumflexsmall", "Atildesmall",
	"Adieresissmall", "Aringsmall", "AEsmall", "Ccedillasmall", "Egravesmall", "Eacutesmall",
	"Ecircumflexsmall", "Edieresissmall", "Igravesmall", "Iacutesmall", "Icircumflexsmall",
	"Idieresissmall", "Ethsmall", "Ntildesmall", "Ogravesmall", "Oacutesmall", "Ocircumflexsmall",
	"Otildesmall", "Odieresissmall", "OEsmall", "Oslashsmall", "Ugravesmall", "Uacutesmall",
	"Ucircumflexsmall", "Udieresissmall", "Yacutesmall", "Thornsmall", "Ydieresissmall",
	"001.000", "001.001", "001.002", "001.003", "Black", "Bold", "Book", "Light", "Medium",
	"Regular", "Roman", "Semibold",
}

// cffStandardEncoding 保存Adobe Standard Encoding 256字节到字形名称映射
var cffStandardEncoding = func() [256]string {
	var names [256]string
	copy(names[32:127], cffStandardStrings[1:96])
	for code, name := range map[byte]string{
		161: "exclamdown", 162: "cent", 163: "sterling", 164: "fraction", 165: "yen", 166: "florin",
		167: "section", 168: "currency", 169: "quotesingle", 170: "quotedblleft", 171: "guillemotleft",
		172: "guilsinglleft", 173: "guilsinglright", 174: "fi", 175: "fl", 177: "endash", 178: "dagger",
		179: "daggerdbl", 180: "periodcentered", 182: "paragraph", 183: "bullet", 184: "quotesinglbase",
		185: "quotedblbase", 186: "quotedblright", 187: "guillemotright", 188: "ellipsis",
		189: "perthousand", 191: "questiondown", 193: "grave", 194: "acute", 195: "circumflex",
		196: "tilde", 197: "macron", 198: "breve", 199: "dotaccent", 200: "dieresis", 202: "ring",
		203: "cedilla", 205: "hungarumlaut", 206: "ogonek", 207: "caron", 208: "emdash", 225: "AE",
		227: "ordfeminine", 232: "Lslash", 233: "Oslash", 234: "OE", 235: "ordmasculine", 241: "ae",
		245: "dotlessi", 248: "lslash", 249: "oslash", 250: "oe", 251: "germandbls",
	} {
		names[code] = name
	}
	return names
}()

// cffPrivate 保存CFF私有字典的字宽基准、默认变体索引及局部子程序
type cffPrivate struct {
	defaultWidth float64
	nominalWidth float64
	vsIndex      int
	localSubrs   [][]byte
}

// cffFontDictEntry 保存CID字体单个FD字典矩阵与私有字典
type cffFontDictEntry struct {
	matrix  [6]float64
	hasMat  bool
	private cffPrivate
}

// cffProgram 保存解析后的CFF 1.0或CFF2字形程序及映射表
type cffProgram struct {
	name         string
	cid          bool
	isCFF2       bool
	hasTopMatrix bool
	fontMatrix   [6]float64
	charStrings  [][]byte
	globalSubrs  [][]byte
	private      cffPrivate
	fontDicts    []cffFontDictEntry
	fdSelect     []uint16
	vstore       *itemVariationStore
	nameToGID    map[string]uint16
	cidToGID     map[uint16]uint16
}

// cffOutlineRecorder 记录CFF2执行产生的原始设计空间轮廓并直接编码为静态CFF2 CharString字节流
type cffOutlineRecorder struct {
	curX float64
	curY float64
	buf  []byte
}

// type2VM 执行CFF Type2或CFF2字形字节码并构建gfxgo.Path
type type2VM struct {
	prog        *cffProgram
	localSubrs  [][]byte
	globalSubrs [][]byte
	vstore      *itemVariationStore
	coords      []float64
	mat         [6]float64
	pb          gfxgo.PathBuilder
	recorder    *cffOutlineRecorder
	stack       [513]float64
	n           int
	transient   [32]float64
	x, y        float64
	open        bool
	hasWidth    bool
	isCFF2      bool
	vsIndex     int
	stems       int
	width       float64
	nominal     float64
	widthOnly   bool
	seacDepth   int
	traceOnly   bool
	usedRandom  bool
	usedGlobal  []bool
	usedLocal   []bool
	onSeacGID   func(uint16)
}

// cffActiveSubr 维护Type2子程序调用链的活跃帧以零堆分配方式检测循环引用
type cffActiveSubr struct {
	parent *cffActiveSubr
	key    uint64
}

// parseBareCFFFace 解析裸CFF字体程序并构造Face
// 入参: data 裸CFF原始字节切片
// 返回: *Face 解析后的只读字体面, error 格式或解析错误
func parseBareCFFFace(data []byte) (*Face, error) {
	prog, err := parseCFFProgram(data)
	if err != nil {
		return nil, err
	}
	mat := prog.fontMatrix
	if mat == ([6]float64{}) {
		mat = [6]float64{0.001, 0, 0, 0.001, 0, 0}
	}
	upmMat := mat
	if prog.cid {
		for _, entry := range prog.fontDicts {
			if entry.hasMat {
				if prog.hasTopMatrix {
					upmMat = mulAffine(mat, entry.matrix)
				} else {
					upmMat = entry.matrix
				}
				break
			}
		}
	}
	upm := 1000.0
	if upmMat[0] > 0 {
		upm = math.Round(1.0 / upmMat[0])
		if upm <= 0 {
			upm = 1000
		}
	}
	w, bold, italic := ParseStyleFromName(prog.name)
	if w == 0 {
		w = 400
	}
	return initFaceRuntime(&Face{
		Kind:        KindCFF,
		Data:        data,
		Info:        FaceInfo{FullName: prog.name, PostScriptName: prog.name, Weight: w, Bold: bold, Italic: italic},
		unitsPerEm:  upm,
		ascent:      800,
		descent:     -200,
		hheaAscent:  800,
		hheaDescent: -200,
		hheaLineGap: 0,
		winAscent:   800,
		winDescent:  200,
		typoAscent:  800,
		typoDescent: -200,
		typoLineGap: 0,
		fontMatrix:  mat,
		cff:         prog,
	}), nil
}

// parseCFFProgram 解析CFF 1.0字节流为可执行字形程序
// 入参: data CFF表或裸CFF字节切片
// 返回: *cffProgram 解析后的CFF字形程序, error 格式或结构错误
func parseCFFProgram(data []byte) (*cffProgram, error) {
	if len(data) < 4 || data[0] != 1 {
		return nil, fmt.Errorf("invalid CFF header")
	}
	hdrSize := int(data[2])
	if hdrSize < 4 || hdrSize > len(data) {
		return nil, fmt.Errorf("invalid CFF header size")
	}
	names, pos, err := readCFFIndex(data, hdrSize)
	if err != nil {
		return nil, err
	}
	tops, pos, err := readCFFIndex(data, pos)
	if err != nil || len(tops) == 0 {
		return nil, fmt.Errorf("invalid CFF Top DICT")
	}
	stringsIdx, pos, err := readCFFIndex(data, pos)
	if err != nil {
		return nil, err
	}
	globalSubrs, _, err := readCFFIndex(data, pos)
	if err != nil {
		return nil, err
	}
	topDict, err := parseCFFDict(tops[0])
	if err != nil {
		return nil, err
	}
	csOff, ok := cffDictInt(topDict, 17)
	if !ok || csOff < 0 || csOff >= len(data) {
		return nil, fmt.Errorf("missing CFF CharStrings")
	}
	charStrings, _, err := readCFFIndex(data, csOff)
	if err != nil {
		return nil, err
	}
	prog := &cffProgram{
		fontMatrix:  [6]float64{0.001, 0, 0, 0.001, 0, 0},
		charStrings: charStrings,
		globalSubrs: globalSubrs,
		nameToGID:   make(map[string]uint16),
		cidToGID:    make(map[uint16]uint16),
	}
	if len(names) > 0 {
		prog.name = string(names[0])
	}
	if mat := topDict[1207]; len(mat) == 6 {
		for i := 0; i < 6; i++ {
			prog.fontMatrix[i] = mat[i]
		}
		prog.hasTopMatrix = true
	}
	_, prog.cid = topDict[1230]
	charsetOff := 0
	if v, ok := cffDictInt(topDict, 15); ok {
		charsetOff = v
	}
	sids := parseCFFCharset(data, charsetOff, len(charStrings))
	if prog.cid {
		for gid, cid := range sids {
			if _, exists := prog.cidToGID[cid]; !exists {
				prog.cidToGID[cid] = uint16(gid)
			}
		}
		if fdArrOff, ok := cffDictInt(topDict, 1236); ok && fdArrOff > 0 && fdArrOff < len(data) {
			fdRaw, _, err := readCFFIndex(data, fdArrOff)
			if err == nil {
				prog.fontDicts = make([]cffFontDictEntry, len(fdRaw))
				for i, entry := range fdRaw {
					fdDict, derr := parseCFFDict(entry)
					if derr != nil {
						continue
					}
					if m := fdDict[1207]; len(m) == 6 {
						for k := 0; k < 6; k++ {
							prog.fontDicts[i].matrix[k] = m[k]
						}
						prog.fontDicts[i].hasMat = true
					}
					prog.fontDicts[i].private = loadCFFPrivate(data, fdDict)
				}
			}
		}
		if fdSelOff, ok := cffDictInt(topDict, 1237); ok && fdSelOff > 0 && fdSelOff < len(data) {
			prog.fdSelect = parseCFFFDSelect(data, fdSelOff, len(charStrings))
		}
	} else {
		for gid, sid := range sids {
			name := cffSIDString(sid, stringsIdx)
			if name != "" {
				if _, exists := prog.nameToGID[name]; !exists {
					prog.nameToGID[name] = uint16(gid)
				}
			}
		}
		prog.private = loadCFFPrivate(data, topDict)
	}
	return prog, nil
}

// loadCFFPrivate 从字典的Private(18)项加载局部子程序与默认字宽
// 入参: data CFF完整字节切片, dict 已解析的Top或FD字典映射
// 返回: cffPrivate 解析后的私有字典结构
func loadCFFPrivate(data []byte, dict map[int][]float64) cffPrivate {
	var priv cffPrivate
	vals := dict[18]
	if len(vals) < 2 {
		return priv
	}
	size := int(vals[0])
	off := int(vals[1])
	if size <= 0 || off < 0 || off > len(data) || size > len(data)-off {
		return priv
	}
	pdict, err := parseCFFDict(data[off : off+size])
	if err != nil {
		return priv
	}
	if v := pdict[20]; len(v) > 0 {
		priv.defaultWidth = v[0]
	}
	if v := pdict[21]; len(v) > 0 {
		priv.nominalWidth = v[0]
	}
	if subrOff, ok := cffDictInt(pdict, 19); ok && subrOff > 0 && subrOff < len(data)-off {
		if subrs, _, err := readCFFIndex(data, off+subrOff); err == nil {
			priv.localSubrs = subrs
		}
	}
	return priv
}

// parseCFF2Program 解析OpenType CFF2可变轮廓表为可执行字形程序
// 入参: data CFF2表原始字节切片, unitsPerEm 字体每EM设计单位数
// 返回: *cffProgram 解析后的CFF2字形程序, error 格式或结构错误
func parseCFF2Program(data []byte, unitsPerEm uint16) (*cffProgram, error) {
	if len(data) < 5 || data[0] != 2 {
		return nil, fmt.Errorf("invalid CFF2 header")
	}
	hdrSize := int(data[2])
	topDictLen := int(binary.BigEndian.Uint16(data[3:5]))
	if hdrSize < 5 || hdrSize+topDictLen > len(data) {
		return nil, fmt.Errorf("invalid CFF2 header or Top DICT bounds")
	}
	topDict, err := parseCFF2Dict(data[hdrSize : hdrSize+topDictLen])
	if err != nil {
		return nil, err
	}
	globalSubrs, _, err := readCFF2Index(data, hdrSize+topDictLen)
	if err != nil {
		return nil, err
	}
	csOff, ok := cffDictInt(topDict, 17)
	if !ok || csOff < 0 || csOff >= len(data) {
		return nil, fmt.Errorf("missing CFF2 CharStrings")
	}
	charStrings, _, err := readCFF2Index(data, csOff)
	if err != nil {
		return nil, err
	}
	inv := 0.001
	if unitsPerEm > 0 {
		inv = 1.0 / float64(unitsPerEm)
	}
	prog := &cffProgram{
		isCFF2:      true,
		fontMatrix:  [6]float64{inv, 0, 0, inv, 0, 0},
		charStrings: charStrings,
		globalSubrs: globalSubrs,
		nameToGID:   make(map[string]uint16),
		cidToGID:    make(map[uint16]uint16),
	}
	if mat := topDict[1207]; len(mat) == 6 {
		for i := 0; i < 6; i++ {
			prog.fontMatrix[i] = mat[i]
		}
		prog.hasTopMatrix = true
	}
	if vsOff, ok := cffDictInt(topDict, 24); ok && vsOff > 0 && len(data) > 2 && vsOff < len(data)-2 {
		vsLen := int(binary.BigEndian.Uint16(data[vsOff : vsOff+2]))
		if vsLen >= 8 && vsLen <= len(data)-vsOff-2 {
			prog.vstore = parseItemVariationStore(data[vsOff+2 : vsOff+2+vsLen])
		} else {
			prog.vstore = parseItemVariationStore(data[vsOff+2:])
		}
	}
	if fdArrOff, ok := cffDictInt(topDict, 1236); ok && fdArrOff > 0 && fdArrOff < len(data) {
		fdRaw, _, err := readCFF2Index(data, fdArrOff)
		if err == nil && len(fdRaw) > 0 {
			prog.cid = true
			prog.fontDicts = make([]cffFontDictEntry, len(fdRaw))
			for i, entry := range fdRaw {
				fdDict, derr := parseCFF2Dict(entry)
				if derr != nil {
					continue
				}
				if m := fdDict[1207]; len(m) == 6 {
					for k := 0; k < 6; k++ {
						prog.fontDicts[i].matrix[k] = m[k]
					}
					prog.fontDicts[i].hasMat = true
				}
				prog.fontDicts[i].private = loadCFF2Private(data, fdDict)
			}
		}
	}
	if fdSelOff, ok := cffDictInt(topDict, 1237); ok && fdSelOff > 0 && fdSelOff < len(data) {
		prog.fdSelect = parseCFF2FDSelect(data, fdSelOff, len(charStrings))
	} else if len(prog.fontDicts) == 1 {
		prog.private = prog.fontDicts[0].private
		if prog.fontDicts[0].hasMat {
			if prog.hasTopMatrix {
				prog.fontMatrix = mulAffine(prog.fontMatrix, prog.fontDicts[0].matrix)
			} else {
				prog.fontMatrix = prog.fontDicts[0].matrix
			}
		}
		prog.cid = false
	}
	return prog, nil
}

// readCFF2Index 读取CFF2 32位计数INDEX结构并返回条目切片及结束偏移
// 入参: data CFF2完整字节切片, offset INDEX起始字节偏移
// 返回: [][]byte INDEX条目字节切片列表, int INDEX结束后的字节偏移, error 截断或越界错误
func readCFF2Index(data []byte, offset int) ([][]byte, int, error) {
	if offset < 0 || offset > len(data)-4 {
		return nil, 0, fmt.Errorf("truncated CFF2 index")
	}
	count := uint64(binary.BigEndian.Uint32(data[offset:]))
	if count == 0 {
		return nil, offset + 4, nil
	}
	if count > 1<<20 || offset > len(data)-5 {
		return nil, 0, fmt.Errorf("invalid CFF2 index header")
	}
	offSize := int(data[offset+4])
	if offSize < 1 || offSize > 4 {
		return nil, 0, fmt.Errorf("invalid CFF2 offSize")
	}
	offTableEnd := uint64(offset) + 5 + (count+1)*uint64(offSize)
	if offTableEnd > uint64(len(data)) {
		return nil, 0, fmt.Errorf("truncated CFF2 index offsets")
	}
	readOff := func(i uint64) uint64 {
		pos := offset + 5 + int(i)*offSize
		var v uint64
		for k := 0; k < offSize; k++ {
			v = (v << 8) | uint64(data[pos+k])
		}
		return v
	}
	base := int(offTableEnd) - 1
	avail := uint64(len(data) - base)
	items := make([][]byte, int(count))
	prev := readOff(0)
	for i := uint64(0); i < count; i++ {
		next := readOff(i + 1)
		if prev < 1 || next < prev || next > avail {
			return nil, 0, fmt.Errorf("invalid CFF2 index entry bounds")
		}
		items[i] = data[uint64(base)+prev : uint64(base)+next]
		prev = next
	}
	return items, base + int(prev), nil
}

// parseCFF2Dict 解码CFF2 Top/Font/Private DICT键值对（兼容vsindex/blend/vstore操作符）
// 入参: data DICT原始字节切片
// 返回: map[int][]float64 操作码到操作数切片映射, error 截断或非法字节错误
func parseCFF2Dict(data []byte) (map[int][]float64, error) {
	dict := make(map[int][]float64)
	var operands []float64
	for pos := 0; pos < len(data); {
		b := data[pos]
		pos++
		switch {
		case b <= 24:
			op := int(b)
			if b == 12 {
				if pos >= len(data) {
					return nil, fmt.Errorf("truncated CFF2 escaped operator")
				}
				op = 1200 + int(data[pos])
				pos++
			}
			cp := make([]float64, len(operands))
			copy(cp, operands)
			dict[op] = cp
			operands = operands[:0]
		case b == 28:
			if pos+2 > len(data) {
				return nil, fmt.Errorf("truncated CFF2 int16")
			}
			operands = append(operands, float64(int16(binary.BigEndian.Uint16(data[pos:]))))
			pos += 2
		case b == 29:
			if pos+4 > len(data) {
				return nil, fmt.Errorf("truncated CFF2 int32")
			}
			operands = append(operands, float64(int32(binary.BigEndian.Uint32(data[pos:]))))
			pos += 4
		case b == 30:
			val, next, err := parseCFFReal(data, pos)
			if err != nil {
				return nil, err
			}
			operands = append(operands, val)
			pos = next
		case b >= 32 && b <= 246:
			operands = append(operands, float64(int(b)-139))
		case b >= 247 && b <= 250:
			if pos >= len(data) {
				return nil, fmt.Errorf("truncated CFF2 pos int")
			}
			operands = append(operands, float64((int(b)-247)*256+int(data[pos])+108))
			pos++
		case b >= 251 && b <= 254:
			if pos >= len(data) {
				return nil, fmt.Errorf("truncated CFF2 neg int")
			}
			operands = append(operands, float64(-(int(b)-251)*256-int(data[pos])-108))
			pos++
		default:
			return nil, fmt.Errorf("invalid CFF2 dict byte %d", b)
		}
	}
	return dict, nil
}

// loadCFF2Private 加载CFF2私有字典的默认vsindex及CFF2格式局部子程序INDEX
// 入参: data CFF2完整字节切片, dict 已解析的Font DICT映射
// 返回: cffPrivate 解析后的私有字典结构
func loadCFF2Private(data []byte, dict map[int][]float64) cffPrivate {
	var priv cffPrivate
	vals := dict[18]
	if len(vals) < 2 {
		return priv
	}
	size := int(vals[0])
	off := int(vals[1])
	if size <= 0 || off < 0 || off > len(data) || size > len(data)-off {
		return priv
	}
	pdict, err := parseCFF2Dict(data[off : off+size])
	if err != nil {
		return priv
	}
	if vsIdx, ok := cffDictInt(pdict, 22); ok && vsIdx >= 0 {
		priv.vsIndex = vsIdx
	}
	if subrOff, ok := cffDictInt(pdict, 19); ok && subrOff > 0 && subrOff < len(data)-off {
		if subrs, _, err := readCFF2Index(data, off+subrOff); err == nil {
			priv.localSubrs = subrs
		}
	}
	return priv
}

// parseCFF2FDSelect 解析CFF2 FDSelect表（支持Format 0、Format 3及32位Format 4）
// 入参: data CFF2完整字节切片, offset FDSelect表起始偏移, count 字形总数
// 返回: []uint16 按GID索引的FD数组下标表
func parseCFF2FDSelect(data []byte, offset, count int) []uint16 {
	if count <= 0 {
		return nil
	}
	if offset < 0 || offset >= len(data) {
		return make([]uint16, count)
	}
	if data[offset] != 4 {
		return parseCFFFDSelect(data, offset, count)
	}
	res := make([]uint16, count)
	pos := offset + 1
	if pos > len(data)-4 {
		return res
	}
	nRanges := uint64(binary.BigEndian.Uint32(data[pos:]))
	pos += 4
	if nRanges == 0 || nRanges > uint64(count) || nRanges > uint64(len(data))/6 || uint64(pos)+nRanges*6+4 > uint64(len(data)) {
		return res
	}
	sentinel := uint64(binary.BigEndian.Uint32(data[uint64(pos)+nRanges*6:]))
	if sentinel == 0 || sentinel > uint64(count) {
		return res
	}
	var prevFirst uint64
	for i := uint64(0); i < nRanges; i++ {
		first := uint64(binary.BigEndian.Uint32(data[pos:]))
		fd := binary.BigEndian.Uint16(data[pos+4:])
		nextFirst := uint64(binary.BigEndian.Uint32(data[pos+6:]))
		pos += 6
		if (i > 0 && first <= prevFirst) || first >= sentinel || nextFirst <= first || nextFirst > sentinel {
			return make([]uint16, count)
		}
		prevFirst = first
		for g := first; g < nextFirst; g++ {
			res[g] = fd
		}
	}
	return res
}

// readCFFIndex 读取CFF INDEX结构并返回条目切片及结束偏移
// 入参: data CFF完整字节切片, offset INDEX起始字节偏移
// 返回: [][]byte INDEX条目字节切片列表, int INDEX结束后的字节偏移, error 截断或越界错误
func readCFFIndex(data []byte, offset int) ([][]byte, int, error) {
	if offset < 0 || offset > len(data)-2 {
		return nil, 0, fmt.Errorf("truncated CFF index")
	}
	count := int(binary.BigEndian.Uint16(data[offset:]))
	if count == 0 {
		return nil, offset + 2, nil
	}
	if offset > len(data)-3 {
		return nil, 0, fmt.Errorf("truncated CFF index offSize")
	}
	offSize := int(data[offset+2])
	if offSize < 1 || offSize > 4 {
		return nil, 0, fmt.Errorf("invalid CFF offSize")
	}
	offTableEnd := uint64(offset) + 3 + uint64(count+1)*uint64(offSize)
	if offTableEnd > uint64(len(data)) {
		return nil, 0, fmt.Errorf("truncated CFF index offsets")
	}
	readOff := func(i int) uint64 {
		pos := offset + 3 + i*offSize
		var v uint64
		for k := 0; k < offSize; k++ {
			v = (v << 8) | uint64(data[pos+k])
		}
		return v
	}
	base := int(offTableEnd) - 1
	avail := uint64(len(data) - base)
	items := make([][]byte, count)
	prev := readOff(0)
	for i := 0; i < count; i++ {
		next := readOff(i + 1)
		if prev < 1 || next < prev || next > avail {
			return nil, 0, fmt.Errorf("invalid CFF index entry bounds")
		}
		items[i] = data[uint64(base)+prev : uint64(base)+next]
		prev = next
	}
	return items, base + int(prev), nil
}

// parseCFFDict 解码CFF DICT键值对
// 入参: data DICT原始字节切片
// 返回: map[int][]float64 操作码到操作数切片映射, error 截断或非法字节错误
func parseCFFDict(data []byte) (map[int][]float64, error) {
	dict := make(map[int][]float64)
	var operands []float64
	for pos := 0; pos < len(data); {
		b := data[pos]
		pos++
		switch {
		case b <= 21:
			op := int(b)
			if b == 12 {
				if pos >= len(data) {
					return nil, fmt.Errorf("truncated CFF escaped operator")
				}
				op = 1200 + int(data[pos])
				pos++
			}
			cp := make([]float64, len(operands))
			copy(cp, operands)
			dict[op] = cp
			operands = operands[:0]
		case b == 28:
			if pos+2 > len(data) {
				return nil, fmt.Errorf("truncated CFF int16")
			}
			operands = append(operands, float64(int16(binary.BigEndian.Uint16(data[pos:]))))
			pos += 2
		case b == 29:
			if pos+4 > len(data) {
				return nil, fmt.Errorf("truncated CFF int32")
			}
			operands = append(operands, float64(int32(binary.BigEndian.Uint32(data[pos:]))))
			pos += 4
		case b == 30:
			val, next, err := parseCFFReal(data, pos)
			if err != nil {
				return nil, err
			}
			operands = append(operands, val)
			pos = next
		case b >= 32 && b <= 246:
			operands = append(operands, float64(int(b)-139))
		case b >= 247 && b <= 250:
			if pos >= len(data) {
				return nil, fmt.Errorf("truncated CFF pos int")
			}
			operands = append(operands, float64((int(b)-247)*256+int(data[pos])+108))
			pos++
		case b >= 251 && b <= 254:
			if pos >= len(data) {
				return nil, fmt.Errorf("truncated CFF neg int")
			}
			operands = append(operands, float64(-(int(b)-251)*256-int(data[pos])-108))
			pos++
		default:
			return nil, fmt.Errorf("invalid CFF dict byte %d", b)
		}
	}
	return dict, nil
}

// parseCFFReal 解析CFF BCD编码实数字面量
// 入参: data DICT原始字节切片, pos 实数编码起始偏移
// 返回: float64 解析后的浮点值, int 结束后的字节偏移, error 非法或未终止错误
func parseCFFReal(data []byte, pos int) (float64, int, error) {
	var buf []byte
	for pos < len(data) && len(buf) < 128 {
		b := data[pos]
		pos++
		for _, nib := range [2]byte{b >> 4, b & 0x0F} {
			switch {
			case nib <= 9:
				buf = append(buf, '0'+nib)
			case nib == 0xA:
				buf = append(buf, '.')
			case nib == 0xB:
				buf = append(buf, 'E')
			case nib == 0xC:
				buf = append(buf, 'E', '-')
			case nib == 0xE:
				buf = append(buf, '-')
			case nib == 0xF:
				v, err := strconv.ParseFloat(string(buf), 64)
				if err != nil || !isFinite(v) {
					return 0, pos, fmt.Errorf("invalid CFF real")
				}
				return v, pos, nil
			}
		}
	}
	return 0, pos, fmt.Errorf("unterminated CFF real")
}

// cffDictInt 读取CFF字典中的单个整数操作数
// 入参: dict 已解析的CFF字典映射, op 目标操作码
// 返回: int 整数操作数值, bool 是否存在该操作码
func cffDictInt(dict map[int][]float64, op int) (int, bool) {
	v, ok := dict[op]
	if !ok || len(v) == 0 {
		return 0, false
	}
	return int(v[0]), true
}

// parseCFFCharset 读取CFF字符集并按GID顺序返回SID/CID数组
// 入参: data CFF完整字节切片, offset Charset起始偏移或预定义标识, count 字形总数
// 返回: []uint16 按GID索引的SID或CID数组
func parseCFFCharset(data []byte, offset, count int) []uint16 {
	res := make([]uint16, count)
	if count <= 1 {
		return res
	}
	switch offset {
	case 0:
		for i := 1; i < count && i <= 228; i++ {
			res[i] = uint16(i)
		}
		return res
	case 1:
		for i := 1; i < count && i < len(cffExpertCharset); i++ {
			res[i] = cffExpertCharset[i]
		}
		return res
	case 2:
		for i := 1; i < count && i < len(cffExpertSubsetCharset); i++ {
			res[i] = cffExpertSubsetCharset[i]
		}
		return res
	}
	if offset < 0 || offset >= len(data) {
		return res
	}
	format := data[offset]
	pos := offset + 1
	gid := 1
	switch format {
	case 0:
		for gid < count && pos+2 <= len(data) {
			res[gid] = binary.BigEndian.Uint16(data[pos:])
			pos += 2
			gid++
		}
	case 1:
		for gid < count && pos+3 <= len(data) {
			first := binary.BigEndian.Uint16(data[pos:])
			nLeft := int(data[pos+2])
			pos += 3
			for k := 0; k <= nLeft && gid < count; k++ {
				res[gid] = first + uint16(k)
				gid++
			}
		}
	case 2:
		for gid < count && pos+4 <= len(data) {
			first := binary.BigEndian.Uint16(data[pos:])
			nLeft := int(binary.BigEndian.Uint16(data[pos+2:]))
			pos += 4
			for k := 0; k <= nLeft && gid < count; k++ {
				res[gid] = first + uint16(k)
				gid++
			}
		}
	}
	return res
}

// parseCFFFDSelect 解析CID字体每个字形对应的FD索引
// 入参: data CFF完整字节切片, offset FDSelect表起始偏移, count 字形总数
// 返回: []uint16 按GID索引的FD数组下标表
func parseCFFFDSelect(data []byte, offset, count int) []uint16 {
	if count <= 0 {
		return nil
	}
	res := make([]uint16, count)
	if offset < 0 || offset >= len(data) {
		return res
	}
	format := data[offset]
	pos := offset + 1
	switch format {
	case 0:
		for i := 0; i < count && pos < len(data); i++ {
			res[i] = uint16(data[pos])
			pos++
		}
	case 3:
		if pos > len(data)-2 {
			return res
		}
		nRanges := int(binary.BigEndian.Uint16(data[pos:]))
		pos += 2
		if nRanges <= 0 || nRanges > count || pos+nRanges*3+2 > len(data) {
			return res
		}
		sentinel := int(binary.BigEndian.Uint16(data[pos+nRanges*3:]))
		if sentinel <= 0 || sentinel > count {
			return res
		}
		prevFirst := 0
		for i := 0; i < nRanges; i++ {
			first := int(binary.BigEndian.Uint16(data[pos:]))
			fd := uint16(data[pos+2])
			nextFirst := int(binary.BigEndian.Uint16(data[pos+3:]))
			pos += 3
			if (i > 0 && first <= prevFirst) || first >= sentinel || nextFirst <= first || nextFirst > sentinel {
				return make([]uint16, count)
			}
			prevFirst = first
			for g := first; g < nextFirst; g++ {
				res[g] = fd
			}
		}
	}
	return res
}

// cffSIDString 将SID转换为标准字符串或自定义String INDEX条目
// 入参: sid 字符串标识符, custom 自定义String INDEX条目切片
// 返回: string 对应的字符串，越界返回空串
func cffSIDString(sid uint16, custom [][]byte) string {
	if int(sid) < len(cffStandardStrings) {
		return cffStandardStrings[sid]
	}
	idx := int(sid) - len(cffStandardStrings)
	if idx >= 0 && idx < len(custom) {
		return string(custom[idx])
	}
	return ""
}

// subrBias 返回CFF子程序索引偏置量
// 入参: count 子程序总数
// 返回: int Type2子程序索引偏置值
func subrBias(count int) int {
	if count < 1240 {
		return 107
	}
	if count < 33900 {
		return 1131
	}
	return 32768
}

// encodeCFF2CharStringNum 将浮点坐标差编码为紧凑CFF2 CharString数字字节并返回实际解码后的精确值
// 入参: dst 目标字节切片, v 浮点坐标差值
// 返回: []byte 追加编码后的字节切片, float64 解码后的精确坐标差值
func encodeCFF2CharStringNum(dst []byte, v float64) ([]byte, float64) {
	if !isFinite(v) {
		v = 0
	}
	rounded := math.Round(v)
	if math.Abs(v-rounded) < 1e-6 && rounded >= -32768 && rounded <= 32767 {
		n := int(rounded)
		switch {
		case n >= -107 && n <= 107:
			return append(dst, byte(n+139)), float64(n)
		case n >= 108 && n <= 1131:
			d := n - 108
			return append(dst, byte(247+d/256), byte(d%256)), float64(n)
		case n >= -1131 && n <= -108:
			d := -n - 108
			return append(dst, byte(251+d/256), byte(d%256)), float64(n)
		default:
			u := uint16(int16(n))
			return append(dst, 28, byte(u>>8), byte(u)), float64(n)
		}
	}
	scaled := math.Round(v * 65536.0)
	if scaled > math.MaxInt32 {
		scaled = math.MaxInt32
	} else if scaled < math.MinInt32 {
		scaled = math.MinInt32
	}
	fx := uint32(int32(scaled))
	dst = append(dst, 255, byte(fx>>24), byte(fx>>16), byte(fx>>8), byte(fx))
	return dst, float64(int32(fx)) / 65536.0
}

// privateForGID 返回指定字形所属私有字典与有效字体矩阵
// 入参: gid 字形编号, baseMat 基准2x3字体矩阵
// 返回: cffPrivate 对应私有字典, [6]float64 合并后的2x3字体矩阵
func (p *cffProgram) privateForGID(gid uint16, baseMat [6]float64) (cffPrivate, [6]float64) {
	if p.cid && int(gid) < len(p.fdSelect) {
		fd := int(p.fdSelect[gid])
		if fd < len(p.fontDicts) {
			entry := p.fontDicts[fd]
			mat := baseMat
			if entry.hasMat {
				if p.hasTopMatrix {
					mat = mulAffine(baseMat, entry.matrix)
				} else {
					mat = entry.matrix
				}
			}
			return entry.private, mat
		}
	}
	return p.private, baseMat
}

// advance 通过执行Type2宽度前缀取得CFF字形水平宽度及有效水平缩放系数
// 入参: gid 字形编号, baseMat 基准2x3字体矩阵
// 返回: float64 字形水平宽度（设计单位）, float64 有效水平矩阵缩放系数, bool 字形是否存在
func (p *cffProgram) advance(gid uint16, baseMat [6]float64) (float64, float64, bool) {
	if int(gid) >= len(p.charStrings) {
		return 0, 0, false
	}
	priv, mat := p.privateForGID(gid, baseMat)
	vm := type2VM{
		prog:        p,
		localSubrs:  priv.localSubrs,
		globalSubrs: p.globalSubrs,
		mat:         mat,
		width:       priv.defaultWidth,
		nominal:     priv.nominalWidth,
		widthOnly:   true,
	}
	_, _ = vm.exec(p.charStrings[gid], nil)
	return vm.width, mat[0], true
}

// outlineWithVariation 执行Type2或CFF2 Charstring并在提供轴坐标时对CFF2应用blend变体插值
// 入参: gid 字形编号, baseMat 基准2x3字体矩阵, coords 当前归一化轴坐标切片
// 返回: gfxgo.Path 归一化矢量轮廓路径, error 字节码执行错误
func (p *cffProgram) outlineWithVariation(gid uint16, baseMat [6]float64, coords []float64) (gfxgo.Path, error) {
	if int(gid) >= len(p.charStrings) {
		return gfxgo.Path{}, nil
	}
	priv, mat := p.privateForGID(gid, baseMat)
	vm := type2VM{
		prog:        p,
		localSubrs:  priv.localSubrs,
		globalSubrs: p.globalSubrs,
		vstore:      p.vstore,
		coords:      coords,
		mat:         mat,
		hasWidth:    p.isCFF2,
		isCFF2:      p.isCFF2,
		vsIndex:     priv.vsIndex,
		width:       priv.defaultWidth,
		nominal:     priv.nominalWidth,
	}
	if _, err := vm.exec(p.charStrings[gid], nil); err != nil {
		return gfxgo.Path{}, err
	}
	if vm.open {
		vm.pb.Close()
	}
	return vm.pb.Build(), nil
}

// moveTo 向静态CFF2 CharString记录器追加相对移动指令并按量化值同步当前点
// 入参: x 目标绝对X坐标, y 目标绝对Y坐标
func (r *cffOutlineRecorder) moveTo(x, y float64) {
	dx := x - r.curX
	dy := y - r.curY
	if math.Abs(dx) < 1e-6 {
		var qy float64
		r.buf, qy = encodeCFF2CharStringNum(r.buf, dy)
		r.buf = append(r.buf, 4)
		r.curY += qy
		return
	}
	if math.Abs(dy) < 1e-6 {
		var qx float64
		r.buf, qx = encodeCFF2CharStringNum(r.buf, dx)
		r.buf = append(r.buf, 22)
		r.curX += qx
		return
	}
	var qx, qy float64
	r.buf, qx = encodeCFF2CharStringNum(r.buf, dx)
	r.buf, qy = encodeCFF2CharStringNum(r.buf, dy)
	r.buf = append(r.buf, 21)
	r.curX += qx
	r.curY += qy
}

// lineTo 向静态CFF2 CharString记录器追加相对直线指令并按量化值同步当前点
// 入参: x 目标绝对X坐标, y 目标绝对Y坐标
func (r *cffOutlineRecorder) lineTo(x, y float64) {
	dx := x - r.curX
	dy := y - r.curY
	var qx, qy float64
	r.buf, qx = encodeCFF2CharStringNum(r.buf, dx)
	r.buf, qy = encodeCFF2CharStringNum(r.buf, dy)
	r.buf = append(r.buf, 5)
	r.curX += qx
	r.curY += qy
}

// cubicTo 向静态CFF2 CharString记录器追加相对三次贝塞尔曲线指令并按量化值同步当前点
// 入参: x1 控制点1绝对X, y1 控制点1绝对Y, x2 控制点2绝对X, y2 控制点2绝对Y, x3 终点绝对X, y3 终点绝对Y
func (r *cffOutlineRecorder) cubicTo(x1, y1, x2, y2, x3, y3 float64) {
	var qx1, qy1, qx2, qy2, qx3, qy3 float64
	r.buf, qx1 = encodeCFF2CharStringNum(r.buf, x1-r.curX)
	r.buf, qy1 = encodeCFF2CharStringNum(r.buf, y1-r.curY)
	p1x := r.curX + qx1
	p1y := r.curY + qy1
	r.buf, qx2 = encodeCFF2CharStringNum(r.buf, x2-p1x)
	r.buf, qy2 = encodeCFF2CharStringNum(r.buf, y2-p1y)
	p2x := p1x + qx2
	p2y := p1y + qy2
	r.buf, qx3 = encodeCFF2CharStringNum(r.buf, x3-p2x)
	r.buf, qy3 = encodeCFF2CharStringNum(r.buf, y3-p2y)
	r.buf = append(r.buf, 8)
	r.curX = p2x + qx3
	r.curY = p2y + qy3
}

// bakeCFF2CharString 在给定归一化可变轴坐标处展开子程序与blend并将单个CFF2字形静态烘焙为无变体CharString字节码
// 入参: gid 字形编号, coords 归一化可变轴坐标切片
// 返回: []byte 静态烘焙后的CFF2 CharString字节切片, error 字节码执行错误
func (p *cffProgram) bakeCFF2CharString(gid uint16, coords []float64) ([]byte, error) {
	if int(gid) >= len(p.charStrings) {
		return nil, nil
	}
	cs := p.charStrings[gid]
	if len(cs) == 0 {
		return nil, nil
	}
	priv, _ := p.privateForGID(gid, [6]float64{1, 0, 0, 1, 0, 0})
	rec := &cffOutlineRecorder{}
	vm := type2VM{
		prog:        p,
		localSubrs:  priv.localSubrs,
		globalSubrs: p.globalSubrs,
		vstore:      p.vstore,
		coords:      coords,
		mat:         [6]float64{1, 0, 0, 1, 0, 0},
		recorder:    rec,
		hasWidth:    true,
		isCFF2:      true,
		vsIndex:     priv.vsIndex,
	}
	if _, err := vm.exec(cs, nil); err != nil {
		return nil, err
	}
	return rec.buf, nil
}

// moveTo 闭合先前子路径并移动到相对偏移坐标
// 入参: dx X方向相对位移, dy Y方向相对位移
func (vm *type2VM) moveTo(dx, dy float64) {
	vm.x += dx
	vm.y += dy
	if vm.traceOnly {
		vm.open = true
		return
	}
	if vm.recorder != nil {
		vm.recorder.moveTo(vm.x, vm.y)
		vm.open = true
		return
	}
	if vm.open {
		vm.pb.Close()
	}
	vm.pb.MoveTo(applyFontMatrix(vm.mat, vm.x, vm.y))
	vm.open = true
}

// lineTo 从当前点绘制相对直线段
// 入参: dx X方向相对位移, dy Y方向相对位移
func (vm *type2VM) lineTo(dx, dy float64) {
	vm.x += dx
	vm.y += dy
	if vm.traceOnly {
		vm.open = true
		return
	}
	if vm.recorder != nil {
		if !vm.open {
			vm.recorder.moveTo(vm.x-dx, vm.y-dy)
			vm.open = true
		}
		vm.recorder.lineTo(vm.x, vm.y)
		return
	}
	if !vm.open {
		vm.pb.MoveTo(applyFontMatrix(vm.mat, vm.x-dx, vm.y-dy))
		vm.open = true
	}
	vm.pb.LineTo(applyFontMatrix(vm.mat, vm.x, vm.y))
}

// curveTo 从当前点绘制相对三次贝塞尔曲线
// 入参: dx1 控制点1相对X位移, dy1 控制点1相对Y位移, dx2 控制点2相对X位移, dy2 控制点2相对Y位移, dx3 终点相对X位移, dy3 终点相对Y位移
func (vm *type2VM) curveTo(dx1, dy1, dx2, dy2, dx3, dy3 float64) {
	x1, y1 := vm.x+dx1, vm.y+dy1
	x2, y2 := x1+dx2, y1+dy2
	x3, y3 := x2+dx3, y2+dy3
	vm.x, vm.y = x3, y3
	if vm.traceOnly {
		vm.open = true
		return
	}
	if vm.recorder != nil {
		if !vm.open {
			vm.recorder.moveTo(vm.x-dx1-dx2-dx3, vm.y-dy1-dy2-dy3)
			vm.open = true
		}
		vm.recorder.cubicTo(x1, y1, x2, y2, x3, y3)
		return
	}
	if !vm.open {
		vm.pb.MoveTo(applyFontMatrix(vm.mat, vm.x-dx1-dx2-dx3, vm.y-dy1-dy2-dy3))
		vm.open = true
	}
	vm.pb.CubicTo(
		applyFontMatrix(vm.mat, x1, y1),
		applyFontMatrix(vm.mat, x2, y2),
		applyFontMatrix(vm.mat, x3, y3),
	)
}

// takeWidth 在首个清栈操作前剥离可选字宽增量
// 入参: wantEven 操作符是否要求偶数个操作数, extra 操作符自身所需的最小操作数个数
func (vm *type2VM) takeWidth(wantEven bool, extra int) {
	if vm.hasWidth {
		return
	}
	vm.hasWidth = true
	present := false
	if wantEven {
		present = vm.n%2 == 1
	} else {
		present = vm.n > extra
	}
	if present && vm.n > 0 {
		vm.width = vm.nominal + vm.stack[0]
		copy(vm.stack[:], vm.stack[1:vm.n])
		vm.n--
	}
}

// exec 解释执行Type2字形字节码
// 入参: code Type2字节码切片, active 当前子程序调用链活跃帧
// 返回: bool 是否遇到endchar提前结束, error 字节码解析或循环调用错误
func (vm *type2VM) exec(code []byte, active *cffActiveSubr) (bool, error) {
	for pc := 0; pc < len(code); {
		b := code[pc]
		pc++
		if b >= 32 || b == 28 {
			var v float64
			switch {
			case b == 28:
				if pc+2 > len(code) {
					return false, fmt.Errorf("truncated Type2 int16")
				}
				v = float64(int16(binary.BigEndian.Uint16(code[pc:])))
				pc += 2
			case b <= 246:
				v = float64(int(b) - 139)
			case b <= 250:
				if pc >= len(code) {
					return false, fmt.Errorf("truncated Type2 pos int")
				}
				v = float64((int(b)-247)*256 + int(code[pc]) + 108)
				pc++
			case b <= 254:
				if pc >= len(code) {
					return false, fmt.Errorf("truncated Type2 neg int")
				}
				v = float64(-(int(b)-251)*256 - int(code[pc]) - 108)
				pc++
			default:
				if pc+4 > len(code) {
					return false, fmt.Errorf("truncated Type2 fixed")
				}
				v = float64(int32(binary.BigEndian.Uint32(code[pc:]))) / 65536.0
				pc += 4
			}
			if vm.n >= len(vm.stack) {
				return false, fmt.Errorf("Type2 stack overflow")
			}
			vm.stack[vm.n] = v
			vm.n++
			continue
		}
		switch b {
		case 1, 3, 18, 23:
			vm.takeWidth(true, 0)
			vm.stems += vm.n / 2
			vm.n = 0
			if vm.widthOnly {
				return true, nil
			}
		case 19, 20:
			vm.takeWidth(true, 0)
			vm.stems += vm.n / 2
			vm.n = 0
			maskBytes := (vm.stems + 7) / 8
			if pc+maskBytes > len(code) {
				return false, fmt.Errorf("truncated Type2 hintmask")
			}
			pc += maskBytes
			if vm.widthOnly {
				return true, nil
			}
		case 4:
			vm.takeWidth(false, 1)
			if vm.widthOnly {
				return true, nil
			}
			if vm.n >= 1 {
				vm.moveTo(0, vm.stack[0])
			}
			vm.n = 0
		case 22:
			vm.takeWidth(false, 1)
			if vm.widthOnly {
				return true, nil
			}
			if vm.n >= 1 {
				vm.moveTo(vm.stack[0], 0)
			}
			vm.n = 0
		case 21:
			vm.takeWidth(false, 2)
			if vm.widthOnly {
				return true, nil
			}
			if vm.n >= 2 {
				vm.moveTo(vm.stack[0], vm.stack[1])
			}
			vm.n = 0
		case 5:
			for i := 0; i+1 < vm.n; i += 2 {
				vm.lineTo(vm.stack[i], vm.stack[i+1])
			}
			vm.n = 0
		case 6:
			horiz := true
			for i := 0; i < vm.n; i++ {
				if horiz {
					vm.lineTo(vm.stack[i], 0)
				} else {
					vm.lineTo(0, vm.stack[i])
				}
				horiz = !horiz
			}
			vm.n = 0
		case 7:
			horiz := false
			for i := 0; i < vm.n; i++ {
				if horiz {
					vm.lineTo(vm.stack[i], 0)
				} else {
					vm.lineTo(0, vm.stack[i])
				}
				horiz = !horiz
			}
			vm.n = 0
		case 8:
			for i := 0; i+5 < vm.n; i += 6 {
				vm.curveTo(vm.stack[i], vm.stack[i+1], vm.stack[i+2], vm.stack[i+3], vm.stack[i+4], vm.stack[i+5])
			}
			vm.n = 0
		case 24:
			i := 0
			for ; i+7 < vm.n; i += 6 {
				vm.curveTo(vm.stack[i], vm.stack[i+1], vm.stack[i+2], vm.stack[i+3], vm.stack[i+4], vm.stack[i+5])
			}
			if i+1 < vm.n {
				vm.lineTo(vm.stack[i], vm.stack[i+1])
			}
			vm.n = 0
		case 25:
			i := 0
			for ; i+7 < vm.n; i += 2 {
				vm.lineTo(vm.stack[i], vm.stack[i+1])
			}
			if i+5 < vm.n {
				vm.curveTo(vm.stack[i], vm.stack[i+1], vm.stack[i+2], vm.stack[i+3], vm.stack[i+4], vm.stack[i+5])
			}
			vm.n = 0
		case 26:
			i := 0
			dx1 := 0.0
			if vm.n%4 == 1 {
				dx1 = vm.stack[0]
				i = 1
			}
			for ; i+3 < vm.n; i += 4 {
				vm.curveTo(dx1, vm.stack[i], vm.stack[i+1], vm.stack[i+2], 0, vm.stack[i+3])
				dx1 = 0
			}
			vm.n = 0
		case 27:
			i := 0
			dy1 := 0.0
			if vm.n%4 == 1 {
				dy1 = vm.stack[0]
				i = 1
			}
			for ; i+3 < vm.n; i += 4 {
				vm.curveTo(vm.stack[i], dy1, vm.stack[i+1], vm.stack[i+2], vm.stack[i+3], 0)
				dy1 = 0
			}
			vm.n = 0
		case 30:
			horiz := false
			i := 0
			for i+3 < vm.n {
				extra := 0.0
				if i+5 == vm.n {
					extra = vm.stack[i+4]
				}
				if !horiz {
					vm.curveTo(0, vm.stack[i], vm.stack[i+1], vm.stack[i+2], vm.stack[i+3], extra)
				} else {
					vm.curveTo(vm.stack[i], 0, vm.stack[i+1], vm.stack[i+2], extra, vm.stack[i+3])
				}
				i += 4
				if i+1 == vm.n {
					break
				}
				horiz = !horiz
			}
			vm.n = 0
		case 31:
			horiz := true
			i := 0
			for i+3 < vm.n {
				extra := 0.0
				if i+5 == vm.n {
					extra = vm.stack[i+4]
				}
				if horiz {
					vm.curveTo(vm.stack[i], 0, vm.stack[i+1], vm.stack[i+2], extra, vm.stack[i+3])
				} else {
					vm.curveTo(0, vm.stack[i], vm.stack[i+1], vm.stack[i+2], vm.stack[i+3], extra)
				}
				i += 4
				if i+1 == vm.n {
					break
				}
				horiz = !horiz
			}
			vm.n = 0
		case 10:
			if vm.n < 1 {
				return false, fmt.Errorf("Type2 callsubr missing index")
			}
			vm.n--
			idx := int(vm.stack[vm.n]) + subrBias(len(vm.localSubrs))
			if idx < 0 || idx >= len(vm.localSubrs) {
				return false, fmt.Errorf("Type2 local subr index out of range")
			}
			if idx < len(vm.usedLocal) {
				vm.usedLocal[idx] = true
			}
			key := uint64(idx)
			for a := active; a != nil; a = a.parent {
				if a.key == key {
					return false, fmt.Errorf("Type2 cyclic local subroutine call")
				}
			}
			frame := cffActiveSubr{parent: active, key: key}
			done, err := vm.exec(vm.localSubrs[idx], &frame)
			if err != nil || done {
				return done, err
			}
		case 29:
			if vm.n < 1 {
				return false, fmt.Errorf("Type2 callgsubr missing index")
			}
			vm.n--
			idx := int(vm.stack[vm.n]) + subrBias(len(vm.globalSubrs))
			if idx < 0 || idx >= len(vm.globalSubrs) {
				return false, fmt.Errorf("Type2 global subr index out of range")
			}
			if idx < len(vm.usedGlobal) {
				vm.usedGlobal[idx] = true
			}
			key := uint64(1)<<63 | uint64(idx)
			for a := active; a != nil; a = a.parent {
				if a.key == key {
					return false, fmt.Errorf("Type2 cyclic global subroutine call")
				}
			}
			frame := cffActiveSubr{parent: active, key: key}
			done, err := vm.exec(vm.globalSubrs[idx], &frame)
			if err != nil || done {
				return done, err
			}
		case 11:
			return false, nil
		case 14:
			if !vm.hasWidth && (vm.n == 1 || vm.n == 5 || vm.n == 6) {
				vm.takeWidth(false, vm.n-1)
			}
			if vm.widthOnly {
				return true, nil
			}
			if vm.n >= 4 && vm.seacDepth == 0 {
				adx, ady := vm.stack[vm.n-4], vm.stack[vm.n-3]
				bchar, achar := int(vm.stack[vm.n-2]), int(vm.stack[vm.n-1])
				vm.n = 0
				vm.runSeac(adx, ady, bchar, achar)
			}
			vm.n = 0
			return true, nil
		case 15:
			if !vm.isCFF2 || vm.n < 1 {
				return false, fmt.Errorf("unsupported Type2 operator 15")
			}
			vm.n--
			rawIdx := vm.stack[vm.n]
			if !isFinite(rawIdx) || rawIdx < 0 || rawIdx > math.MaxInt32 {
				return false, fmt.Errorf("invalid CFF2 vsindex")
			}
			vm.vsIndex = int(rawIdx)
		case 16:
			if !vm.isCFF2 || vm.n < 1 {
				return false, fmt.Errorf("unsupported Type2 operator 16")
			}
			vm.n--
			rawBlends := vm.stack[vm.n]
			if !isFinite(rawBlends) || rawBlends < 1 || rawBlends > float64(vm.n) || vm.vstore == nil || vm.vsIndex < 0 || vm.vsIndex >= len(vm.vstore.datas) {
				return false, fmt.Errorf("invalid CFF2 blend state")
			}
			numBlends := int(rawBlends)
			d := &vm.vstore.datas[vm.vsIndex]
			k := len(d.regionIndices)
			if numBlends <= 0 || k < 0 || k > vm.n {
				return false, fmt.Errorf("invalid CFF2 blend state")
			}
			if numBlends > vm.n/(k+1) {
				return false, fmt.Errorf("CFF2 blend stack underflow")
			}
			need := numBlends * (k + 1)
			base := vm.n - need
			deltaStart := base + numBlends
			if len(vm.coords) > 0 && k > 0 {
				var scalarStack [32]float64
				var scalars []float64
				if k <= len(scalarStack) {
					scalars = scalarStack[:k]
				} else {
					scalars = make([]float64, k)
				}
				for r, regIdx := range d.regionIndices {
					if int(regIdx) < len(vm.vstore.regions) {
						scalars[r] = evalVariationRegionScalar(vm.vstore.regions[regIdx], vm.coords)
					}
				}
				for i := 0; i < numBlends; i++ {
					sum := 0.0
					off := deltaStart + i*k
					for r := 0; r < k; r++ {
						if scalars[r] != 0 {
							sum += vm.stack[off+r] * scalars[r]
						}
					}
					vm.stack[base+i] += sum
				}
			}
			vm.n = base + numBlends
		case 12:
			if pc >= len(code) {
				return false, fmt.Errorf("truncated Type2 escape")
			}
			esc := code[pc]
			pc++
			if err := vm.execEscape(esc); err != nil {
				return false, err
			}
		default:
			return false, fmt.Errorf("unsupported Type2 operator %d", b)
		}
	}
	return false, nil
}

// runSeac 处理CFF endchar兼容的4参数复合字形
// 入参: adx 附加字形X偏移, ady 附加字形Y偏移, bchar 基准字符标准编码, achar 附加字符标准编码
func (vm *type2VM) runSeac(adx, ady float64, bchar, achar int) {
	if bchar < 0 || bchar >= 256 || achar < 0 || achar >= 256 {
		return
	}
	bName := cffStandardEncoding[bchar]
	aName := cffStandardEncoding[achar]
	if vm.traceOnly {
		if vm.onSeacGID != nil {
			if gid, ok := vm.prog.nameToGID[bName]; ok {
				vm.onSeacGID(gid)
			}
			if gid, ok := vm.prog.nameToGID[aName]; ok {
				vm.onSeacGID(gid)
			}
		}
		return
	}
	vm.seacDepth++
	defer func() { vm.seacDepth-- }()
	if gid, ok := vm.prog.nameToGID[bName]; ok && int(gid) < len(vm.prog.charStrings) {
		sub := type2VM{
			prog:        vm.prog,
			localSubrs:  vm.localSubrs,
			globalSubrs: vm.globalSubrs,
			mat:         vm.mat,
			seacDepth:   vm.seacDepth,
		}
		if _, err := sub.exec(vm.prog.charStrings[gid], nil); err == nil {
			if sub.open {
				sub.pb.Close()
			}
			vm.pb.AddPath(sub.pb.Build(), gfxgo.Identity())
		}
	}
	if gid, ok := vm.prog.nameToGID[aName]; ok && int(gid) < len(vm.prog.charStrings) {
		shiftMat := mulAffine(vm.mat, [6]float64{1, 0, 0, 1, adx, ady})
		sub := type2VM{
			prog:        vm.prog,
			localSubrs:  vm.localSubrs,
			globalSubrs: vm.globalSubrs,
			mat:         shiftMat,
			seacDepth:   vm.seacDepth,
		}
		if _, err := sub.exec(vm.prog.charStrings[gid], nil); err == nil {
			if sub.open {
				sub.pb.Close()
			}
			vm.pb.AddPath(sub.pb.Build(), gfxgo.Identity())
		}
	}
}

// execEscape 执行Type2 12前缀转义操作符（含flex与算术指令）
// 入参: esc 转义子操作码
// 返回: error 不支持的操作符错误
func (vm *type2VM) execEscape(esc byte) error {
	switch esc {
	case 0:
		vm.takeWidth(false, 0)
		vm.n = 0
	case 34:
		if vm.n >= 7 {
			vm.curveTo(vm.stack[0], 0, vm.stack[1], vm.stack[2], vm.stack[3], 0)
			vm.curveTo(vm.stack[4], 0, vm.stack[5], -vm.stack[2], vm.stack[6], 0)
		}
		vm.n = 0
	case 35:
		if vm.n >= 12 {
			vm.curveTo(vm.stack[0], vm.stack[1], vm.stack[2], vm.stack[3], vm.stack[4], vm.stack[5])
			vm.curveTo(vm.stack[6], vm.stack[7], vm.stack[8], vm.stack[9], vm.stack[10], vm.stack[11])
		}
		vm.n = 0
	case 36:
		if vm.n >= 9 {
			dy := vm.stack[1] + vm.stack[3] + vm.stack[7]
			vm.curveTo(vm.stack[0], vm.stack[1], vm.stack[2], vm.stack[3], vm.stack[4], 0)
			vm.curveTo(vm.stack[5], 0, vm.stack[6], vm.stack[7], vm.stack[8], -dy)
		}
		vm.n = 0
	case 37:
		if vm.n >= 11 {
			dx := vm.stack[0] + vm.stack[2] + vm.stack[4] + vm.stack[6] + vm.stack[8]
			dy := vm.stack[1] + vm.stack[3] + vm.stack[5] + vm.stack[7] + vm.stack[9]
			var dx6, dy6 float64
			if math.Abs(dx) > math.Abs(dy) {
				dx6 = vm.stack[10]
				dy6 = -dy
			} else {
				dx6 = -dx
				dy6 = vm.stack[10]
			}
			vm.curveTo(vm.stack[0], vm.stack[1], vm.stack[2], vm.stack[3], vm.stack[4], vm.stack[5])
			vm.curveTo(vm.stack[6], vm.stack[7], vm.stack[8], vm.stack[9], dx6, dy6)
		}
		vm.n = 0
	case 3:
		if vm.n >= 2 {
			vm.n--
			if vm.stack[vm.n-1] != 0 && vm.stack[vm.n] != 0 {
				vm.stack[vm.n-1] = 1
			} else {
				vm.stack[vm.n-1] = 0
			}
		}
	case 4:
		if vm.n >= 2 {
			vm.n--
			if vm.stack[vm.n-1] != 0 || vm.stack[vm.n] != 0 {
				vm.stack[vm.n-1] = 1
			} else {
				vm.stack[vm.n-1] = 0
			}
		}
	case 5:
		if vm.n >= 1 {
			if vm.stack[vm.n-1] == 0 {
				vm.stack[vm.n-1] = 1
			} else {
				vm.stack[vm.n-1] = 0
			}
		}
	case 9:
		if vm.n >= 1 {
			vm.stack[vm.n-1] = math.Abs(vm.stack[vm.n-1])
		}
	case 10:
		if vm.n >= 2 {
			vm.n--
			vm.stack[vm.n-1] += vm.stack[vm.n]
		}
	case 11:
		if vm.n >= 2 {
			vm.n--
			vm.stack[vm.n-1] -= vm.stack[vm.n]
		}
	case 12:
		if vm.n >= 2 {
			vm.n--
			if vm.stack[vm.n] != 0 {
				vm.stack[vm.n-1] /= vm.stack[vm.n]
			} else {
				vm.stack[vm.n-1] = 0
			}
		}
	case 14:
		if vm.n >= 1 {
			vm.stack[vm.n-1] = -vm.stack[vm.n-1]
		}
	case 15:
		if vm.n >= 2 {
			vm.n--
			if vm.stack[vm.n-1] == vm.stack[vm.n] {
				vm.stack[vm.n-1] = 1
			} else {
				vm.stack[vm.n-1] = 0
			}
		}
	case 18:
		if vm.n >= 1 {
			vm.n--
		}
	case 20:
		if vm.n >= 2 {
			idx := int(vm.stack[vm.n-1])
			val := vm.stack[vm.n-2]
			vm.n -= 2
			if idx >= 0 && idx < len(vm.transient) {
				vm.transient[idx] = val
			}
		}
	case 21:
		if vm.n >= 1 {
			idx := int(vm.stack[vm.n-1])
			if idx >= 0 && idx < len(vm.transient) {
				vm.stack[vm.n-1] = vm.transient[idx]
			} else {
				vm.stack[vm.n-1] = 0
			}
		}
	case 22:
		if vm.n >= 4 {
			s1, s2, v1, v2 := vm.stack[vm.n-4], vm.stack[vm.n-3], vm.stack[vm.n-2], vm.stack[vm.n-1]
			vm.n -= 3
			if v1 <= v2 {
				vm.stack[vm.n-1] = s1
			} else {
				vm.stack[vm.n-1] = s2
			}
		}
	case 23:
		vm.usedRandom = true
		if vm.n < len(vm.stack) {
			vm.stack[vm.n] = 0.5
			vm.n++
		}
	case 24:
		if vm.n >= 2 {
			vm.n--
			vm.stack[vm.n-1] *= vm.stack[vm.n]
		}
	case 26:
		if vm.n >= 1 && vm.stack[vm.n-1] >= 0 {
			vm.stack[vm.n-1] = math.Sqrt(vm.stack[vm.n-1])
		}
	case 27:
		if vm.n >= 1 && vm.n < len(vm.stack) {
			vm.stack[vm.n] = vm.stack[vm.n-1]
			vm.n++
		}
	case 28:
		if vm.n >= 2 {
			vm.stack[vm.n-1], vm.stack[vm.n-2] = vm.stack[vm.n-2], vm.stack[vm.n-1]
		}
	case 29:
		if vm.n >= 1 {
			idx := int(vm.stack[vm.n-1])
			vm.n--
			if idx < 0 {
				idx = 0
			}
			if idx < vm.n && vm.n < len(vm.stack) {
				vm.stack[vm.n] = vm.stack[vm.n-1-idx]
				vm.n++
			}
		}
	case 30:
		if vm.n >= 2 {
			rawN := vm.stack[vm.n-2]
			rawJ := vm.stack[vm.n-1]
			vm.n -= 2
			if isFinite(rawN) && isFinite(rawJ) && rawN >= 1 && rawN <= float64(vm.n) {
				n := int(rawN)
				if n > 0 && n <= vm.n {
					j := int(math.Mod(rawJ, float64(n)))
					j = ((j % n) + n) % n
					if j != 0 {
						sub := vm.stack[vm.n-n : vm.n]
						slices.Reverse(sub)
						slices.Reverse(sub[:j])
						slices.Reverse(sub[j:])
					}
				}
			}
		}
	default:
		return fmt.Errorf("unsupported Type2 escape operator %d", esc)
	}
	return nil
}
