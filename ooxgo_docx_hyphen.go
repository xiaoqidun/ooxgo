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
	"sort"
	"strings"
	"sync"
	"unicode"
	"unicode/utf8"
)

// 西文自动断字词首与词尾默认最小保留字母数常量
const (
	docxHyphenMinLeftDefault  = 2
	docxHyphenMinRightDefault = 2
)

// 西文压缩前缀树断字规则表、英文扩展模式集与词例外切分映射
var (
	docxHyphenTrieOnce sync.Once
	docxHyphenTries    map[string]*docxHyphenTrie

	docxHyphenExtraEnPatterns = []string{
		".ar4ty", ".aw4", ".ba4g", ".ba5na", ".bas4e", ".ber4", ".be3sm", ".be5sto", ".bri2", ".but4ti",
		".cam4pe", ".can5c", ".capa5b", ".ca4t", ".chill5i", ".ci2", ".cit5r", ".co3e", ".co4r", ".de4moi",
		".de3o", ".de3ra", ".de3ri5", ".des4c", ".dictio5", ".do4t", ".du4c", ".dumb5", ".earth5", ".eas3i",
		".eb4", ".eer4", ".eg2", ".el3em", ".enam3", ".en3g", ".en3s", ".eq5ui5t", ".er4i", ".er3m",
		".er4s", ".es3", ".eu3", ".eye5", ".fes3", ".for5mer", ".ga2", ".ge2", ".gen3t4", ".ge5og",
		".gi5a", ".gi4b", ".go4r", ".hand5i", ".han5k", ".he2", ".hero5i", ".hes3", ".het3", ".hi3b",
		".hi3er", ".hon5ey", ".hon3o", ".hov5", ".id4l", ".idol3", ".im3m", ".im5pin", ".in3ci", ".ine2",
		".in2k", ".in3s", ".ir5r", ".is4i", ".ju3r", ".la4cy", ".la4m", ".lat5er", ".lath5", ".le2",
		".leg5e", ".len4", ".lep5", ".lev1", ".li4g", ".lig5a", ".li2n", ".li3o", ".li4t", ".mag5a5",
		".mal5o", ".man5a", ".mar5ti", ".me2", ".mer3c", ".me5ter", ".mis1", ".mist5i", ".mon3e", ".mo3ro",
		".mu5ta", ".muta5b", ".ni4c", ".od2", ".odd5", ".of5te", ".or5ato", ".or3c", ".or1d", ".or3t",
		".or3w", ".os4", ".os3t", ".out3", ".ped5al", ".pe5te", ".pe5tit", ".pi4e", ".pio5n", ".pi2t",
		".pre3m", ".ra4c", ".ran4t", ".ratio5na", ".ree2", ".re5mit", ".res2", ".re5stat", ".ri4g", ".rit5u",
		".ro4q", ".ros5t", ".row5d", ".ru4d", ".sci3e", ".self5", ".sell5", ".se2n", ".se5rie", ".sh2",
		".si2", ".sing4", ".sta5bl", ".sy2", ".ta4", ".te4", ".ten5an", ".th2", ".ti2", ".til4",
		".tim5o5", ".ting4", ".tin5k", ".ton4a", ".to4p", ".top5i", ".tou5s", ".trib5ut", ".un1a", ".un3ce",
		".un1e", ".un5k", ".un5o", ".un3u", ".up3", ".ure3", ".us5a", ".ven4de", ".ve5ra", ".wil5i",
		".ye4", "1ab", "ab2le", "ac4id", "ad3v", "a1f", "af3f", "ag3g", "a1k", "al3g",
		"al3l", "al3m", "al3p", "al3t", "am3b", "am3p", "an3d", "an3g", "an3k", "an3t",
		"ap3p", "ar3c", "ar3d", "ar3g", "ar3k", "ar3m", "ar3n", "ar3p", "ar3t", "as3p",
		"as3s", "as3t", "at3t", "au3t", "a1z", "1by", "2b1b", "2b1l", "2b1r", "2b1s",
		"2b1t", "1cy", "2c1c", "2c1k", "2c1l", "2c1r", "2c1t", "ch2", "ck2", "1dy",
		"2d1d", "2d1g", "2d1m", "2d1n", "2d1r", "2d1v", "1ea", "ec3t", "ed3i", "ef3f",
		"eg3g", "el3l", "em3b", "em3p", "en3c", "en3d", "en3g", "en3s", "en3t", "ep3t",
		"er3c", "er3g", "er3m", "er3n", "er3s", "er3t", "er3v", "es3s", "es3t", "et3t",
		"ex1", "1fy", "2f1f", "2f1l", "2f1r", "2f1t", "1gy", "2g1g", "2g1l", "2g1m",
		"2g1n", "2g1r", "gh2", "1hy", "i1a", "ib3l", "ic3a", "ic3i", "ic3t", "id3i",
		"if3f", "ig3n", "il3l", "im3m", "im3p", "in3c", "in3d", "in3f", "in3g", "in3s",
		"in3t", "in3v", "io1", "ir3r", "is3m", "is3s", "is3t", "it3t", "iv3e", "1ly",
		"2l1b", "2l1c", "2l1f", "2l1g", "2l1k", "2l1l", "2l1m", "2l1n", "2l1p", "2l1v",
		"1my", "2m1b", "2m1m", "2m1n", "2m1p", "2m1s", "1ny", "2n1c", "2n1f", "2n1g",
		"2n1k", "2n1l", "2n1m", "2n1n", "2n1v", "o1a", "ob3l", "oc3c", "oc3t", "od3d",
		"of3f", "og3r", "ol3d", "ol3l", "om3b", "om3m", "om3p", "on3c", "on3d", "on3g",
		"on3s", "on3t", "op3p", "op3t", "or3c", "or3d", "or3g", "or3m", "or3n", "or3p",
		"or3s", "or3t", "os3s", "os3t", "ot3t", "ou3s", "1py", "2p1l", "2p1p", "2p1r",
		"2p1s", "2p1t", "ph2", "1ry", "2r1b", "2r1c", "2r1f", "2r1g", "2r1k", "2r1l",
		"2r1p", "2r1r", "2r1v", "1sy", "2s1c", "2s1k", "2s1l", "2s1m", "2s1n", "2s1p",
		"2s1s", "2s1t", "sh2", "1ty", "2t1c", "2t1l", "2t1m", "2t1n", "2t1r", "2t1s",
		"2t1t", "th2", "1tion", "1sion", "1ment", "1ness", "1less", "1able", "1ible", "1ful",
		"1ship", "1ward", "1wise", "1like", "1gram", "1graph", "1log", "1met", "1nom", "1phob",
		"1phon", "1scop", "1stat", "1tude", "1ure", "u1a", "ub3l", "uc3c", "uc3t", "ud3d",
		"uf3f", "ug3g", "ul3l", "ul3t", "um3b", "um3p", "un3c", "un3d", "un3g", "un3s",
		"un3t", "up3p", "ur3b", "ur3c", "ur3d", "ur3g", "ur3n", "ur3p", "ur3s", "ur3t",
		"us3s", "us3t", "ut3t", "1vy", "1wu", "wh2", "1xa", "1xe", "1xi", "1xo",
		"1xu", "1ya", "1ye", "1yi", "1yo", "1yu", "1zu", "1zy", "2z1z", "4d.",
		"4er.", "4al.", "4ic.", "4ty.", "4ry.", "3ings.", "3tion.", "3tions.", "3sion.", "3sions.",
		"3ment.", "3ments.", "3ness.", "3able.", "3ible.", "3ical.", "3ities.", "3ate.", "3ated.", "3ating.",
		"3ation.", "3ations.", "3ator.", "3atory.", "3ence.", "3ency.", "3ance.", "3ancy.", "3ious.", "3eous.",
		"3logy.", "3graphy.", "3metry.", "3nomy.", "3pathy.", "3scopy.", "3tomy.", "3phobia.", "3phone.", "inter5na",
		"auto5mat", "docu5men", "para5graph", "algo5rithm", "com5pu", "uni5ver", "pre5sen", "com5mu", "im5ple", "de5vel",
		"or5gan", "en5vi", "per5for", "ap5pli", "ar5chi", "con5fig", "re5pre", "in5for", "hy5phen",
	}

	docxHyphenEnExceptions = map[string][]int{
		"algorithm":       {2, 4},
		"algorithms":      {2, 4},
		"application":     {2, 5, 7},
		"applications":    {2, 5, 7},
		"architecture":    {2, 5, 8},
		"automatically":   {2, 4, 7, 8, 11},
		"communication":   {3, 5, 7, 9},
		"communications":  {3, 5, 7, 9},
		"computer":        {3, 6},
		"computers":       {3, 6},
		"configuration":   {3, 6, 7, 9},
		"development":     {2, 5, 7},
		"documentation":   {3, 4, 7, 9},
		"environment":     {2, 4, 7},
		"environments":    {2, 4, 7},
		"hyphenation":     {2, 6, 7},
		"implementation":  {2, 5, 8, 10},
		"information":     {2, 5, 7},
		"international":   {2, 5, 7, 11},
		"organization":    {2, 5, 6, 8},
		"paragraph":       {3, 4},
		"paragraphs":      {3, 4},
		"performance":     {3, 6},
		"presentation":    {4, 6, 8},
		"representative":  {3, 5, 8, 10},
		"representatives": {3, 5, 8, 10},
		"university":      {3, 6, 8},
		"universities":    {3, 6, 8},
	}
)

// docxHyphenTrieEdge 表示压缩前缀树节点到子节点的单条字符跳转边
type docxHyphenTrieEdge struct {
	ch   rune
	next int32
}

// docxHyphenTrieNode 表示压缩前缀树中的单个状态节点及关联断字权重表偏移
type docxHyphenTrieNode struct {
	edgeStart int32
	edgeCount int16
	valStart  int32
	valLen    uint8
}

// docxHyphenTrie 表示轻量级只读压缩前缀树西文断字规则表
type docxHyphenTrie struct {
	nodes      []docxHyphenTrieNode
	edges      []docxHyphenTrieEdge
	values     []uint8
	exceptions map[string][]int
	minLeft    int
	minRight   int
}

// docxHyphenBuildNode 表示前缀树构树阶段的临时动态节点
type docxHyphenBuildNode struct {
	children map[rune]*docxHyphenBuildNode
	values   []uint8
}

// docxBuildHyphenTrie 将断字模式列表与例外词表编译为扁平压缩前缀树以支持零分配高效查询
// 入参: patterns 断字模式字符串切片, exceptions 可选词例外切分点映射, minLeft 词首最小保留字母数, minRight 词尾最小保留字母数
// 返回: *docxHyphenTrie 编译完成的只读压缩前缀树
func docxBuildHyphenTrie(patterns []string, exceptions map[string][]int, minLeft, minRight int) *docxHyphenTrie {
	if minLeft <= 0 {
		minLeft = docxHyphenMinLeftDefault
	}
	if minRight <= 0 {
		minRight = docxHyphenMinRightDefault
	}
	root := &docxHyphenBuildNode{}
	for _, pat := range patterns {
		if pat == "" {
			continue
		}
		var chars []rune
		nums := []uint8{0}
		for _, ch := range pat {
			if ch >= '0' && ch <= '9' {
				v := uint8(ch - '0')
				if v > nums[len(nums)-1] {
					nums[len(nums)-1] = v
				}
			} else {
				chars = append(chars, unicode.ToLower(ch))
				nums = append(nums, 0)
			}
		}
		if len(chars) == 0 || len(nums) > 255 {
			continue
		}
		cur := root
		for _, ch := range chars {
			if cur.children == nil {
				cur.children = make(map[rune]*docxHyphenBuildNode, 4)
			}
			nxt := cur.children[ch]
			if nxt == nil {
				nxt = &docxHyphenBuildNode{}
				cur.children[ch] = nxt
			}
			cur = nxt
		}
		if len(cur.values) == 0 {
			cur.values = nums
		} else {
			for i := 0; i < len(nums) && i < len(cur.values); i++ {
				if nums[i] > cur.values[i] {
					cur.values[i] = nums[i]
				}
			}
		}
	}
	t := &docxHyphenTrie{
		nodes:    make([]docxHyphenTrieNode, 0, 512),
		edges:    make([]docxHyphenTrieEdge, 0, 1024),
		values:   make([]uint8, 0, 1024),
		minLeft:  minLeft,
		minRight: minRight,
	}
	if len(exceptions) > 0 {
		t.exceptions = make(map[string][]int, len(exceptions))
		for k, v := range exceptions {
			t.exceptions[strings.ToLower(strings.TrimSpace(k))] = append([]int(nil), v...)
		}
	}
	queue := []*docxHyphenBuildNode{root}
	t.nodes = append(t.nodes, docxHyphenTrieNode{})
	for qi := 0; qi < len(queue); qi++ {
		bn := queue[qi]
		if len(bn.values) > 0 {
			t.nodes[qi].valStart = int32(len(t.values))
			t.nodes[qi].valLen = uint8(len(bn.values))
			t.values = append(t.values, bn.values...)
		}
		if len(bn.children) == 0 {
			continue
		}
		keys := make([]rune, 0, len(bn.children))
		for k := range bn.children {
			keys = append(keys, k)
		}
		sort.Slice(keys, func(i, j int) bool { return keys[i] < keys[j] })
		t.nodes[qi].edgeStart = int32(len(t.edges))
		t.nodes[qi].edgeCount = int16(len(keys))
		for _, k := range keys {
			childIdx := int32(len(queue))
			queue = append(queue, bn.children[k])
			t.nodes = append(t.nodes, docxHyphenTrieNode{})
			t.edges = append(t.edges, docxHyphenTrieEdge{ch: k, next: childIdx})
		}
	}
	return t
}

// docxInitDefaultHyphenTries 惰性初始化en/de/fr/es只读压缩前缀树断字规则表
func docxInitDefaultHyphenTries() {
	docxHyphenTrieOnce.Do(func() {
		enAll := make([]string, 0, len(docxHyphenPatternsEn)+len(docxHyphenExtraEnPatterns))
		enAll = append(enAll, docxHyphenPatternsEn...)
		enAll = append(enAll, docxHyphenExtraEnPatterns...)
		docxHyphenTries = map[string]*docxHyphenTrie{
			"en": docxBuildHyphenTrie(enAll, docxHyphenEnExceptions, 2, 2),
			"de": docxBuildHyphenTrie(docxHyphenPatternsDe, nil, 2, 2),
			"fr": docxBuildHyphenTrie(docxHyphenPatternsFr, nil, 2, 2),
			"es": docxBuildHyphenTrie(docxHyphenPatternsEs, nil, 2, 2),
		}
	})
}

// docxNormalizeHyphenLang 规范化断字语言标签为小写主语言子标签
// 入参: lang BCP47语言标签
// 返回: string 规范化语言码
func docxNormalizeHyphenLang(lang string) string {
	low := strings.ToLower(strings.TrimSpace(lang))
	if idx := strings.IndexAny(low, "-_"); idx > 0 {
		low = low[:idx]
	}
	if low == "" {
		return "en"
	}
	return low
}

// docxGetHyphenTrie 获取指定语言对应的只读压缩前缀树（未知语言回退至en）
// 入参: lang BCP47语言标签
// 返回: *docxHyphenTrie 只读压缩前缀树指针
func docxGetHyphenTrie(lang string) *docxHyphenTrie {
	docxInitDefaultHyphenTries()
	key := docxNormalizeHyphenLang(lang)
	trie := docxHyphenTries[key]
	if trie == nil {
		trie = docxHyphenTries["en"]
	}
	return trie
}

// docxIsHyphenLatinLetter 判断字符是否为允许西文自动断字的拉丁字母（排除汉字/假名/谚文等非西文脚本）
// 入参: r Unicode码点
// 返回: bool 是否为拉丁字母
func docxIsHyphenLatinLetter(r rune) bool {
	return unicode.Is(unicode.Latin, r) && unicode.IsLetter(r)
}

// docxHyphenSplitWordWithPunct 提取带前导或尾随标点的单词主体并计算相对于原串rune偏移的可断字切分点
// 入参: word 待断字词元（可含前导/尾随标点）, lang BCP47语言标签, doNotHyphenateCaps 是否禁止全大写词断字
// 返回: []int 相对于word起始位置的升序rune切分点切片
func docxHyphenSplitWordWithPunct(word, lang string, doNotHyphenateCaps bool) []int {
	if word == "" {
		return nil
	}
	rs := []rune(word)
	start := 0
	for start < len(rs) && !docxIsHyphenLatinLetter(rs[start]) {
		if unicode.IsLetter(rs[start]) {
			return nil
		}
		start++
	}
	end := len(rs)
	for end > start && !docxIsHyphenLatinLetter(rs[end-1]) {
		if unicode.IsLetter(rs[end-1]) {
			return nil
		}
		end--
	}
	if end-start < 5 {
		return nil
	}
	for i := start; i < end; i++ {
		if !docxIsHyphenLatinLetter(rs[i]) {
			return nil
		}
	}
	core := string(rs[start:end])
	pts := docxHyphenSplitPoints(core, lang, doNotHyphenateCaps)
	if len(pts) == 0 || start == 0 {
		return pts
	}
	out := make([]int, len(pts))
	for i, pt := range pts {
		out[i] = start + pt
	}
	return out
}

// docxWordIsHyphenatable 判断文本词元去掉首尾标点后是否包含满足断字条件的纯西文拉丁字母词干
// 入参: tok 词元文本
// 返回: bool 是否为可尝试断字的西文词元
func docxWordIsHyphenatable(tok string) bool {
	if tok == "" || utf8.RuneCountInString(tok) < 5 {
		return false
	}
	rs := []rune(tok)
	start := 0
	for start < len(rs) && !docxIsHyphenLatinLetter(rs[start]) {
		if unicode.IsLetter(rs[start]) {
			return false
		}
		start++
	}
	end := len(rs)
	for end > start && !docxIsHyphenLatinLetter(rs[end-1]) {
		if unicode.IsLetter(rs[end-1]) {
			return false
		}
		end--
	}
	if end-start < 5 {
		return false
	}
	for i := start; i < end; i++ {
		if !docxIsHyphenLatinLetter(rs[i]) {
			return false
		}
	}
	return true
}

// lookup 在压缩前缀树中沿单步字符边执行二分查找跳转
// 入参: nodeIdx 当前节点索引, ch 待匹配字符
// 返回: int32 子节点索引（未命中返回-1）
func (t *docxHyphenTrie) lookup(nodeIdx int32, ch rune) int32 {
	nd := t.nodes[nodeIdx]
	cnt := int(nd.edgeCount)
	if cnt == 0 {
		return -1
	}
	lo, hi := 0, cnt-1
	base := int(nd.edgeStart)
	for lo <= hi {
		mid := int(uint(lo+hi) >> 1)
		e := t.edges[base+mid]
		if e.ch == ch {
			return e.next
		}
		if e.ch < ch {
			lo = mid + 1
		} else {
			hi = mid - 1
		}
	}
	return -1
}

// splitPoints 使用压缩前缀树在O(n*d)时间内计算小写纯字母单词的升序断字切分点
// 入参: lowRunes 小写字母rune切片, lowWord 小写单词字符串
// 返回: []int 升序可断字前缀rune长度切片
func (t *docxHyphenTrie) splitPoints(lowRunes []rune, lowWord string) []int {
	if t == nil {
		return nil
	}
	n := len(lowRunes)
	if n < t.minLeft+t.minRight {
		return nil
	}
	if t.exceptions != nil {
		if ex, ok := t.exceptions[lowWord]; ok {
			return append([]int(nil), ex...)
		}
	}
	var padStack [66]rune
	var padded []rune
	if n+2 <= len(padStack) {
		padded = padStack[:n+2]
	} else {
		padded = make([]rune, n+2)
	}
	padded[0] = '.'
	copy(padded[1:], lowRunes)
	padded[n+1] = '.'
	var lvlStack [67]uint8
	var levels []uint8
	if n+3 <= len(lvlStack) {
		levels = lvlStack[:n+3]
		clear(levels)
	} else {
		levels = make([]uint8, n+3)
	}
	for start := 0; start < len(padded); start++ {
		node := int32(0)
		for pos := start; pos < len(padded); pos++ {
			nxt := t.lookup(node, padded[pos])
			if nxt < 0 {
				break
			}
			node = nxt
			nd := t.nodes[node]
			if nd.valLen > 0 {
				vs := int(nd.valStart)
				vl := int(nd.valLen)
				for k := 0; k < vl && start+k < len(levels); k++ {
					if v := t.values[vs+k]; v > levels[start+k] {
						levels[start+k] = v
					}
				}
			}
		}
	}
	var pts []int
	maxI := n - t.minRight
	for i := t.minLeft; i <= maxI; i++ {
		if levels[i+1]&1 == 1 {
			pts = append(pts, i)
		}
	}
	return pts
}
