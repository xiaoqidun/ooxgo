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
	"errors"
	"fmt"
	"io"
	"math"
	"sort"
	"strings"
	"unicode"
	"unicode/utf16"
	"unsafe"
)

// MS-CFB扇区标识、对象类型与目录树常量
const (
	cfbMaxRegSect        = uint32(0xFFFFFFFA)
	cfbDIFSect           = uint32(0xFFFFFFFC)
	cfbFATSect           = uint32(0xFFFFFFFD)
	cfbEndOfChain        = uint32(0xFFFFFFFE)
	cfbFreeSect          = uint32(0xFFFFFFFF)
	cfbNoStream          = uint32(0xFFFFFFFF)
	cfbObjStorage        = byte(0x01)
	cfbObjStream         = byte(0x02)
	cfbObjRoot           = byte(0x05)
	cfbColorRed          = byte(0x00)
	cfbColorBlack        = byte(0x01)
	cfbMiniCutoff        = uint64(4096)
	cfbMiniSectorSize    = 64
	cfbDirEntrySize      = 128
	cfbV3SectorSize      = 512
	cfbV4SectorSize      = 4096
	cfbV3MaxFileSize     = int64(0x7FFFFFFF)
	cfbHeaderDIFATCnt    = 109
	cfbStreamChunkSize   = 64 * 1024
	cfbMaxDirDepth       = 1024
	cfbMaxPathBytes      = 4096
	cfbMaxTotalPathBytes = 32 << 20
	cfbMaxDirMemBytes    = 256 << 20
	cfbMaxZeroReads      = 100
)

// cfbSignature 保存MS-CFB复合文件固定8字节魔数
var cfbSignature = [8]byte{0xD0, 0xCF, 0x11, 0xE0, 0xA1, 0xB1, 0x1A, 0xE1}

// cfbDirEntry 保存解析后的单个MS-CFB目录项
type cfbDirEntry struct {
	name         string
	objectType   byte
	leftSibling  uint32
	rightSibling uint32
	child        uint32
	startSector  uint32
	streamSize   uint64
}

// cfbStreamMeta 保存复合文档中可定位流的元数据
type cfbStreamMeta struct {
	startSector uint32
	size        uint64
}

// cfbLimits 保存MS-CFB目录深度、路径长度与目录表内存的生效安全上限（0表示不限）
type cfbLimits struct {
	maxDirDepth       int
	maxPathBytes      int
	maxTotalPathBytes int
	maxDirMemBytes    uint64
}

// cfbReader 提供MS-CFB v3/v4复合文档的只读解析与零拷贝流随机读取
type cfbReader struct {
	r                 io.ReaderAt
	size              int64
	sectorSize        int
	miniSectorSize    int
	miniCutoff        uint64
	fat               []uint32
	miniFAT           []uint32
	miniStreamSectors []uint32
	miniStreamSize    uint64
	byName            map[string]*cfbStreamMeta
	byLower           map[string]*cfbStreamMeta
	hasLimits         bool
	maxDirDepth       int
	maxPathBytes      int
	maxTotalPathBytes int
}

// cfbSectorReaderAt 基于FAT扇区链直接映射底层io.ReaderAt实现零全量拷贝随机读
type cfbSectorReaderAt struct {
	r          io.ReaderAt
	sectorSize int64
	sectors    []uint32
	size       int64
}

// cfbMiniReaderAt 基于MiniFAT与MiniStream扇区链实现小流随机读
type cfbMiniReaderAt struct {
	r                 io.ReaderAt
	sectorSize        int64
	miniSectorSize    int64
	miniSectors       []uint32
	miniStreamSectors []uint32
	size              int64
}

// cfbWriteStreamSource 描述流式写入MS-CFB复合文档的单个流数据源（支持/分隔多级存储路径与字节切片或io.ReadSeeker）
type cfbWriteStreamSource struct {
	name   string
	data   []byte
	reader io.ReadSeeker
	size   int64
}

// cfbWriteDirNode 描述写出目录项的树结构与物理分配结果
type cfbWriteDirNode struct {
	name        string
	objectType  byte
	color       byte
	left        uint32
	right       uint32
	child       uint32
	startSector uint32
	size        uint64
}

// cfbWriteTreeNode 表示写出多级MS-CFB存储与流目录树时的中间树节点
type cfbWriteTreeNode struct {
	name       string
	objectType byte
	streamIdx  int
	dirID      uint32
	children   []*cfbWriteTreeNode
}

// cfbDirWalkFrame 保存显式栈遍历MS-CFB目录红黑树时的单帧状态
type cfbDirWalkFrame struct {
	id     uint32
	prefix string
	depth  int
	state  byte
}

// isCFBHeader 判断字节前缀是否为MS-CFB复合文件魔数
// 入参: data 待检测字节切片
// 返回: bool 是否匹配MS-CFB文件头魔数
func isCFBHeader(data []byte) bool {
	return len(data) >= 8 && bytes.Equal(data[:8], cfbSignature[:])
}

// resolveCFBLimits 根据ContainerLimits计算MS-CFB目录深度、路径长度与目录表内存的生效安全上限（负值放开为0不限）
// 入参: limits 容器安全限额配置
// 返回: cfbLimits 生效的CFB安全上限结构
func resolveCFBLimits(limits ContainerLimits) cfbLimits {
	lim := cfbLimits{
		maxDirDepth:       cfbMaxDirDepth,
		maxPathBytes:      cfbMaxPathBytes,
		maxTotalPathBytes: cfbMaxTotalPathBytes,
		maxDirMemBytes:    cfbMaxDirMemBytes,
	}
	if limits.MaxDepth < 0 {
		lim.maxDirDepth = 0
	} else if limits.MaxDepth > 0 {
		lim.maxDirDepth = limits.MaxDepth
	}
	if limits.MaxDepth < 0 || limits.MaxPartBytes < 0 || limits.MaxTotalBytes < 0 {
		lim.maxPathBytes = 0
	} else if lim.maxDirDepth > cfbMaxDirDepth {
		maxInt := int(^uint(0) >> 1)
		if lim.maxDirDepth > maxInt/96 {
			lim.maxPathBytes = 0
		} else if scaled := lim.maxDirDepth * 96; scaled > lim.maxPathBytes {
			lim.maxPathBytes = scaled
		}
	}
	if limits.MaxDepth < 0 || limits.MaxTotalBytes < 0 || limits.MaxEntries < 0 {
		lim.maxTotalPathBytes = 0
	} else if limits.MaxTotalBytes > int64(lim.maxTotalPathBytes) {
		maxInt := int64(int(^uint(0) >> 1))
		if limits.MaxTotalBytes > maxInt {
			lim.maxTotalPathBytes = 0
		} else {
			lim.maxTotalPathBytes = int(limits.MaxTotalBytes)
		}
	}
	if limits.MaxTotalBytes < 0 || limits.MaxEntries < 0 {
		lim.maxDirMemBytes = 0
	} else if limits.MaxTotalBytes > 0 {
		lim.maxDirMemBytes = uint64(limits.MaxTotalBytes)
	}
	return lim
}

// openCFB 解析MS-CFB v3(512B)或v4(4096B)复合文档头部、FAT、MiniFAT及目录树
// 入参: r 随机读取器, size 输入字节总长度
// 返回: *cfbReader 复合文档只读解析器, error 解析或格式错误
func openCFB(r io.ReaderAt, size int64) (*cfbReader, error) {
	return openCFBContextWithLimits(context.Background(), r, size, ContainerLimits{})
}

// openCFBWithLimits 携带容器安全限额解析MS-CFB v3/v4复合文档
// 入参: r 随机读取器, size 输入字节总长度, limits 容器安全限额配置
// 返回: *cfbReader 复合文档只读解析器, error 解析、限额或格式错误
func openCFBWithLimits(r io.ReaderAt, size int64, limits ContainerLimits) (*cfbReader, error) {
	return openCFBContextWithLimits(context.Background(), r, size, limits)
}

// openCFBContextWithLimits 携带取消上下文与容器安全限额解析MS-CFB v3(512B)或v4(4096B)复合文档头部、FAT、MiniFAT及目录树
// 入参: ctx 取消上下文, r 随机读取器, size 输入字节总长度, limits 容器安全限额配置
// 返回: *cfbReader 复合文档只读解析器, error 解析、限额、取消或格式错误
func openCFBContextWithLimits(ctx context.Context, r io.ReaderAt, size int64, limits ContainerLimits) (*cfbReader, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	if r == nil || size < 512 {
		return nil, ErrUnsupportedFormat
	}
	var hdr [512]byte
	if n, err := r.ReadAt(hdr[:], 0); err != nil && !(errors.Is(err, io.EOF) && n == len(hdr)) {
		return nil, err
	} else if n < len(hdr) {
		return nil, io.ErrUnexpectedEOF
	}
	if !isCFBHeader(hdr[:]) {
		return nil, ErrUnsupportedFormat
	}
	major := binary.LittleEndian.Uint16(hdr[26:28])
	byteOrder := binary.LittleEndian.Uint16(hdr[28:30])
	secShift := binary.LittleEndian.Uint16(hdr[30:32])
	miniShift := binary.LittleEndian.Uint16(hdr[32:34])
	if byteOrder != 0xFFFE || miniShift != 6 {
		return nil, ErrUnsupportedFormat
	}
	if (major != 3 || secShift != 9) && (major != 4 || secShift != 12) {
		return nil, ErrUnsupportedFormat
	}
	secSize := int64(1) << secShift
	if size < secSize {
		return nil, ErrUnsupportedFormat
	}
	numFAT := binary.LittleEndian.Uint32(hdr[44:48])
	firstDir := binary.LittleEndian.Uint32(hdr[48:52])
	miniCutoff := uint64(binary.LittleEndian.Uint32(hdr[56:60]))
	firstMiniFAT := binary.LittleEndian.Uint32(hdr[60:64])
	numMiniFAT := binary.LittleEndian.Uint32(hdr[64:68])
	firstDIFAT := binary.LittleEndian.Uint32(hdr[68:72])
	numDIFAT := binary.LittleEndian.Uint32(hdr[72:76])
	lim := resolveCFBLimits(limits)
	c := &cfbReader{
		r:                 r,
		size:              size,
		sectorSize:        int(secSize),
		miniSectorSize:    1 << miniShift,
		miniCutoff:        miniCutoff,
		byName:            make(map[string]*cfbStreamMeta),
		byLower:           make(map[string]*cfbStreamMeta),
		hasLimits:         true,
		maxDirDepth:       lim.maxDirDepth,
		maxPathBytes:      lim.maxPathBytes,
		maxTotalPathBytes: lim.maxTotalPathBytes,
	}
	fatSectors, err := c.readDIFAT(hdr[:], numFAT, firstDIFAT, numDIFAT)
	if err != nil {
		return nil, err
	}
	entriesPerSec := int(secSize / 4)
	if uint64(len(fatSectors)) > uint64(math.MaxInt/4)/uint64(entriesPerSec) {
		return nil, fmt.Errorf("%w: cfb FAT table too large", ErrLimitExceeded)
	}
	c.fat = make([]uint32, 0, len(fatSectors)*entriesPerSec)
	secBuf := make([]byte, int(secSize))
	for si, s := range fatSectors {
		if ctx != nil && si&63 == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		if err := c.readSectorInto(s, secBuf); err != nil {
			return nil, err
		}
		for i := 0; i < entriesPerSec; i++ {
			c.fat = append(c.fat, binary.LittleEndian.Uint32(secBuf[i*4:i*4+4]))
		}
	}
	dirSectors, err := cfbFollowChain(c.fat, firstDir)
	if err != nil || len(dirSectors) == 0 {
		return nil, fmt.Errorf("invalid cfb directory chain")
	}
	maxSecs := c.maxSectors()
	dirEntriesPerSec := int(secSize) / cfbDirEntrySize
	dirCap, err := cfbCheckDirAlloc(len(dirSectors), dirEntriesPerSec, maxSecs, lim.maxDirMemBytes)
	if err != nil {
		return nil, err
	}
	for _, s := range dirSectors {
		if uint64(s) >= maxSecs {
			return nil, fmt.Errorf("cfb sector %d out of bounds", s)
		}
	}
	dirEntries := make([]cfbDirEntry, 0, dirCap)
	for si, s := range dirSectors {
		if ctx != nil && si&63 == 0 {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
		}
		if err := c.readSectorInto(s, secBuf); err != nil {
			return nil, err
		}
		for off := 0; off+cfbDirEntrySize <= int(secSize); off += cfbDirEntrySize {
			dirEntries = append(dirEntries, parseCFBDirEntry(secBuf[off:off+cfbDirEntrySize], major))
		}
	}
	if len(dirEntries) == 0 || dirEntries[0].objectType != cfbObjRoot {
		return nil, fmt.Errorf("missing cfb root entry")
	}
	root := dirEntries[0]
	c.miniStreamSize = root.streamSize
	if root.streamSize > 0 && root.startSector <= cfbMaxRegSect {
		msSectors, err := cfbFollowChain(c.fat, root.startSector)
		if err != nil {
			return nil, err
		}
		for _, s := range msSectors {
			if uint64(s) >= maxSecs {
				return nil, fmt.Errorf("cfb mini stream sector %d out of bounds", s)
			}
		}
		c.miniStreamSectors = msSectors
	}
	if root.streamSize > 0 && len(c.miniStreamSectors) > 0 && numMiniFAT > 0 && firstMiniFAT <= cfbMaxRegSect {
		if uint64(numMiniFAT) > maxSecs || uint64(numMiniFAT) > uint64(math.MaxInt/4)/uint64(entriesPerSec) {
			return nil, fmt.Errorf("%w: cfb miniFAT sector count %d exceeds limit %d", ErrLimitExceeded, numMiniFAT, maxSecs)
		}
		mfSectors, err := cfbFollowChain(c.fat, firstMiniFAT)
		if err != nil {
			return nil, err
		}
		if uint64(len(mfSectors)) > uint64(numMiniFAT) {
			mfSectors = mfSectors[:numMiniFAT]
		}
		if uint64(len(mfSectors)) > maxSecs || uint64(len(mfSectors)) > uint64(math.MaxInt/4)/uint64(entriesPerSec) {
			return nil, fmt.Errorf("%w: cfb miniFAT table too large", ErrLimitExceeded)
		}
		for _, s := range mfSectors {
			if uint64(s) >= maxSecs {
				return nil, fmt.Errorf("cfb miniFAT sector %d out of bounds", s)
			}
		}
		c.miniFAT = make([]uint32, 0, len(mfSectors)*entriesPerSec)
		for si, s := range mfSectors {
			if ctx != nil && si&63 == 0 {
				if err := ctx.Err(); err != nil {
					return nil, err
				}
			}
			if err := c.readSectorInto(s, secBuf); err != nil {
				return nil, err
			}
			for i := 0; i < entriesPerSec; i++ {
				c.miniFAT = append(c.miniFAT, binary.LittleEndian.Uint32(secBuf[i*4:i*4+4]))
			}
		}
	}
	visited := make([]bool, len(dirEntries))
	visited[0] = true
	if err := c.walkDirTreeContext(ctx, dirEntries, root.child, "", visited); err != nil {
		return nil, err
	}
	return c, nil
}

// parseCFBDirEntry 解析单个128字节MS-CFB目录项
// 入参: raw 128字节目录项原始切片, majorVersion 复合文件主版本号
// 返回: cfbDirEntry 解析后的目录项结构
func parseCFBDirEntry(raw []byte, majorVersion uint16) cfbDirEntry {
	nameLen := int(binary.LittleEndian.Uint16(raw[64:66]))
	if nameLen > 64 {
		nameLen = 64
	}
	var name string
	if nameLen >= 2 {
		u16Len := nameLen / 2
		u16 := make([]uint16, u16Len)
		for i := 0; i < u16Len; i++ {
			u16[i] = binary.LittleEndian.Uint16(raw[i*2 : i*2+2])
		}
		if u16Len > 0 && u16[u16Len-1] == 0 {
			u16 = u16[:u16Len-1]
		}
		name = string(utf16.Decode(u16))
	}
	streamSize := binary.LittleEndian.Uint64(raw[120:128])
	if majorVersion == 3 {
		streamSize = uint64(uint32(streamSize))
	}
	return cfbDirEntry{
		name:         name,
		objectType:   raw[66],
		leftSibling:  binary.LittleEndian.Uint32(raw[68:72]),
		rightSibling: binary.LittleEndian.Uint32(raw[72:76]),
		child:        binary.LittleEndian.Uint32(raw[76:80]),
		startSector:  binary.LittleEndian.Uint32(raw[116:120]),
		streamSize:   streamSize,
	}
}

// cfbFollowChain 沿FAT或MiniFAT链追踪全部扇区编号并以Brent算法即时检测环路
// 入参: table FAT或MiniFAT扇区索引表, start 起始扇区编号
// 返回: []uint32 完整扇区链列表, error 扇区链损坏或越界错误
func cfbFollowChain(table []uint32, start uint32) ([]uint32, error) {
	if start == cfbEndOfChain || start == cfbFreeSect {
		return nil, nil
	}
	var chain []uint32
	cur := start
	limit := len(table)
	tortoise := start
	var power uint64 = 1
	var lam uint64
	for steps := 0; cur != cfbEndOfChain; steps++ {
		if cur > cfbMaxRegSect || uint64(cur) >= uint64(len(table)) || steps >= limit {
			return nil, fmt.Errorf("corrupted cfb sector chain")
		}
		if steps > 0 && cur == tortoise {
			return nil, fmt.Errorf("corrupted cfb sector chain")
		}
		if lam == power {
			tortoise = cur
			power <<= 1
			lam = 0
		}
		chain = append(chain, cur)
		cur = table[cur]
		lam++
	}
	return chain, nil
}

// cfbUpperUTF16Unit 对单个UTF-16码元执行严格1对1大写折叠映射
// 入参: u UTF-16码元
// 返回: uint16 大写折叠后的UTF-16码元
func cfbUpperUTF16Unit(u uint16) uint16 {
	if u >= 'a' && u <= 'z' {
		return u - ('a' - 'A')
	}
	if u < 0x80 || (u >= 0xD800 && u <= 0xDFFF) {
		return u
	}
	up := unicode.ToUpper(rune(u))
	if up >= 0 && up <= 0xFFFF {
		return uint16(up)
	}
	return u
}

// cfbCompareName 按MS-CFB第2.6.4节规则比较目录名（先比UTF-16长度，再逐码元1对1大写折叠比较）
// 入参: a 首个目录名, b 对比目录名
// 返回: int 比较结果（-1小于，0相等，1大于）
func cfbCompareName(a, b string) int {
	ua := utf16.Encode([]rune(a))
	ub := utf16.Encode([]rune(b))
	if len(ua) != len(ub) {
		if len(ua) < len(ub) {
			return -1
		}
		return 1
	}
	for i := range ua {
		ca := cfbUpperUTF16Unit(ua[i])
		cb := cfbUpperUTF16Unit(ub[i])
		if ca != cb {
			if ca < cb {
				return -1
			}
			return 1
		}
	}
	return 0
}

// cfbBuildRBTree 将升序排列的目录节点索引构造成合法平衡红黑树并返回子树根节点编号
// 入参: nodes 目录节点切片, ids 升序排列的节点索引列表, depth 当前树深度, maxDepth 红黑树最大深度
// 返回: uint32 当前子树根节点索引
func cfbBuildRBTree(nodes []cfbWriteDirNode, ids []uint32, depth int, maxDepth int) uint32 {
	if len(ids) == 0 {
		return cfbNoStream
	}
	mid := len(ids) / 2
	id := ids[mid]
	nodes[id].left = cfbBuildRBTree(nodes, ids[:mid], depth+1, maxDepth)
	nodes[id].right = cfbBuildRBTree(nodes, ids[mid+1:], depth+1, maxDepth)
	if depth == maxDepth && maxDepth > 0 {
		nodes[id].color = cfbColorRed
	} else {
		nodes[id].color = cfbColorBlack
	}
	return id
}

// cfbTreeMaxDepth 计算平衡中点二分树的最大深度
// 入参: n 节点总数
// 返回: int 树的最大深度
func cfbTreeMaxDepth(n int) int {
	if n <= 1 {
		return 0
	}
	mid := n / 2
	ld := cfbTreeMaxDepth(mid)
	rd := cfbTreeMaxDepth(n - mid - 1)
	if ld > rd {
		return ld + 1
	}
	return rd + 1
}

// cfbCheckDirAlloc 结合物理扇区上限、单条目结构体大小与总内存预算校验目录项切片容量
// 入参: dirSecCount 目录扇区数, entriesPerSec 每扇区目录项数, maxSectors 文件最大物理扇区数, maxMemBytes 目录内存安全预算
// 返回: int 安全可分配目录项容量, error 容量越界或超预算错误
func cfbCheckDirAlloc(dirSecCount, entriesPerSec int, maxSectors, maxMemBytes uint64) (int, error) {
	if dirSecCount <= 0 || entriesPerSec <= 0 {
		return 0, fmt.Errorf("invalid cfb directory chain")
	}
	if uint64(dirSecCount) > maxSectors {
		return 0, fmt.Errorf("%w: cfb directory table exceeds file size", ErrLimitExceeded)
	}
	entrySize := uint64(unsafe.Sizeof(cfbDirEntry{}))
	if entrySize == 0 {
		entrySize = 1
	}
	maxEntries := uint64(math.MaxInt) / entrySize
	if maxMemBytes > 0 {
		budgetEntries := maxMemBytes / entrySize
		if budgetEntries < maxEntries {
			maxEntries = budgetEntries
		}
	}
	if uint64(dirSecCount) > maxEntries/uint64(entriesPerSec) {
		return 0, fmt.Errorf("%w: cfb directory table too large", ErrLimitExceeded)
	}
	total := uint64(dirSecCount) * uint64(entriesPerSec)
	if total > maxEntries || total > uint64(math.MaxInt) {
		return 0, fmt.Errorf("%w: cfb directory table too large", ErrLimitExceeded)
	}
	return int(total), nil
}

// cfbCheckWriteFATLen 校验写出CFB时FAT切片长度在当前平台字长下无乘法溢出与整型截断
// 入参: numFAT FAT扇区数, fatEntriesPerSec 每FAT扇区项数, totalSectors 总扇区数, maxIntVal 目标平台最大有符号int值
// 返回: int 安全可分配FAT切片长度, error 溢出或平台寻址超限错误
func cfbCheckWriteFATLen(numFAT, fatEntriesPerSec, totalSectors int64, maxIntVal uint64) (int, error) {
	if totalSectors < 0 || totalSectors > int64(cfbMaxRegSect) {
		return 0, fmt.Errorf("cfb sector count overflow")
	}
	if numFAT <= 0 || fatEntriesPerSec <= 0 {
		return 0, fmt.Errorf("cfb FAT table overflow")
	}
	if uint64(numFAT) > uint64(math.MaxInt64)/uint64(fatEntriesPerSec) {
		return 0, fmt.Errorf("cfb FAT table overflow")
	}
	fatEntries := uint64(numFAT) * uint64(fatEntriesPerSec)
	if fatEntries < uint64(totalSectors) {
		return 0, fmt.Errorf("cfb FAT table overflow")
	}
	entryBytes := uint64(unsafe.Sizeof(uint32(0)))
	if fatEntries > maxIntVal/entryBytes || fatEntries > uint64(math.MaxInt) {
		return 0, fmt.Errorf("cfb FAT table exceeds platform address space")
	}
	return int(fatEntries), nil
}

// cfbCeilDiv64 计算非负64位整数向上取整除法
// 入参: n 被除数, d 除数
// 返回: int64 向上取整商值
func cfbCeilDiv64(n, d int64) int64 {
	if n <= 0 || d <= 0 {
		return 0
	}
	return (n-1)/d + 1
}

// cfbSourceSize 返回流数据源的实际字节长度并校验合法性
// 入参: s 流写出数据源
// 返回: int64 数据源字节长度, error 长度非法错误
func cfbSourceSize(s cfbWriteStreamSource) (int64, error) {
	if s.reader != nil {
		if s.size < 0 {
			return 0, fmt.Errorf("negative cfb stream size")
		}
		return s.size, nil
	}
	return int64(len(s.data)), nil
}

// cfbCalcLayout 按指定扇区尺寸计算目录、MiniStream、MiniFAT、大流、FAT与DIFAT扇区布局
// 入参: nodeCount 目录节点数, miniStreamLen 迷你流总字节数, miniFATCount 迷你FAT项数, largeSizes 常规大流长度列表, secSize 扇区字节尺寸
// 返回: int64 目录扇区数, int64 迷你流扇区数, int64 迷你FAT扇区数, int64 常规大流扇区数, int64 FAT扇区数, int64 DIFAT扇区数, int64 总扇区数
func cfbCalcLayout(nodeCount int64, miniStreamLen int64, miniFATCount int64, largeSizes []int64, secSize int64) (dirSecs, miniStreamSecs, miniFATSecs, largeSecs, numFAT, numDIFAT, totalSecs int64) {
	dirEntriesPerSec := secSize / cfbDirEntrySize
	fatEntriesPerSec := secSize / 4
	difatEntriesPerSec := fatEntriesPerSec - 1
	dirSecs = cfbCeilDiv64(nodeCount, dirEntriesPerSec)
	if dirSecs == 0 {
		dirSecs = 1
	}
	miniStreamSecs = cfbCeilDiv64(miniStreamLen, secSize)
	miniFATSecs = cfbCeilDiv64(miniFATCount, fatEntriesPerSec)
	maxLayoutSecs := int64(cfbMaxRegSect) + 1
	for _, sz := range largeSizes {
		add := cfbCeilDiv64(sz, secSize)
		if add >= maxLayoutSecs-largeSecs {
			totalSecs = maxLayoutSecs
			return
		}
		largeSecs += add
	}
	if dirSecs+miniStreamSecs+miniFATSecs >= maxLayoutSecs-largeSecs {
		totalSecs = maxLayoutSecs
		return
	}
	dataSecs := dirSecs + miniStreamSecs + miniFATSecs + largeSecs
	numFAT = 1
	for {
		if numFAT+numDIFAT >= maxLayoutSecs-dataSecs {
			totalSecs = maxLayoutSecs
			return
		}
		total := dataSecs + numFAT + numDIFAT
		needFAT := cfbCeilDiv64(total, fatEntriesPerSec)
		if needFAT == 0 {
			needFAT = 1
		}
		needDIFAT := int64(0)
		if needFAT > cfbHeaderDIFATCnt {
			needDIFAT = cfbCeilDiv64(needFAT-cfbHeaderDIFATCnt, difatEntriesPerSec)
		}
		if needFAT == numFAT && needDIFAT == numDIFAT {
			totalSecs = total
			return
		}
		numFAT = needFAT
		numDIFAT = needDIFAT
	}
}

// cfbNeedsV4 判断给定流集合是否超出MS-CFB v3单流或总文件2GB容量上限而需自动切换至v4
// 入参: nodeCount 目录节点数, miniStreamLen 迷你流总字节数, miniFATCount 迷你FAT项数, sizes 全部流长度列表, largeSizes 常规大流长度列表
// 返回: bool 是否需要切换为MS-CFB v4格式
func cfbNeedsV4(nodeCount, miniStreamLen, miniFATCount int64, sizes, largeSizes []int64) bool {
	for _, sz := range sizes {
		if sz > cfbV3MaxFileSize {
			return true
		}
	}
	_, _, _, _, _, _, v3Total := cfbCalcLayout(nodeCount, miniStreamLen, miniFATCount, largeSizes, cfbV3SectorSize)
	return (1+v3Total)*cfbV3SectorSize > cfbV3MaxFileSize
}

// writeCFBStream 流式写出MS-CFB复合文档并在超2GB或超v3扇区容量时自动切换为v4(4096B扇区)
// 入参: w 目标输出流, streams 流数据源列表（支持/分隔多级存储路径）
// 返回: error 写出错误
func writeCFBStream(w io.Writer, streams []cfbWriteStreamSource) error {
	return writeCFBStreamWithVersion(w, streams, false)
}

// cfbBuildDirTreeNodes 按MS-CFB层级路径将流列表组装为目录节点树并分配流索引映射
// 入参: streams 已按名称规范排序的流数据源列表, sizes 对应流字节长度切片
// 返回: []cfbWriteDirNode 扁平目录节点列表, []int 流数据源到目录节点ID的映射表, error 路径非法或重名错误
func cfbBuildDirTreeNodes(streams []cfbWriteStreamSource, sizes []int64) ([]cfbWriteDirNode, []int, error) {
	root := &cfbWriteTreeNode{name: "Root Entry", objectType: cfbObjRoot, streamIdx: -1}
	findChild := func(parent *cfbWriteTreeNode, name string) *cfbWriteTreeNode {
		for _, ch := range parent.children {
			if cfbCompareName(ch.name, name) == 0 {
				return ch
			}
		}
		return nil
	}
	for i, s := range streams {
		rawSegs := strings.Split(strings.ReplaceAll(s.name, "\\", "/"), "/")
		segs := make([]string, 0, len(rawSegs))
		for _, seg := range rawSegs {
			if seg != "" {
				segs = append(segs, seg)
			}
		}
		if len(segs) == 0 {
			return nil, nil, fmt.Errorf("empty cfb stream name")
		}
		cur := root
		for si, seg := range segs {
			if len(utf16.Encode([]rune(seg))) > 31 {
				return nil, nil, fmt.Errorf("cfb stream name too long")
			}
			isLast := si == len(segs)-1
			existing := findChild(cur, seg)
			if isLast {
				if existing != nil {
					return nil, nil, fmt.Errorf("duplicate cfb stream name %q", s.name)
				}
				cur.children = append(cur.children, &cfbWriteTreeNode{
					name:       seg,
					objectType: cfbObjStream,
					streamIdx:  i,
				})
				continue
			}
			if existing != nil {
				if existing.objectType != cfbObjStorage {
					return nil, nil, fmt.Errorf("cfb path conflict at %q", seg)
				}
				cur = existing
				continue
			}
			st := &cfbWriteTreeNode{
				name:       seg,
				objectType: cfbObjStorage,
				streamIdx:  -1,
			}
			cur.children = append(cur.children, st)
			cur = st
		}
	}
	nodes := make([]cfbWriteDirNode, 0, 1+len(streams))
	streamNodeIDs := make([]int, len(streams))
	var flatten func(tn *cfbWriteTreeNode) uint32
	flatten = func(tn *cfbWriteTreeNode) uint32 {
		id := uint32(len(nodes))
		tn.dirID = id
		node := cfbWriteDirNode{
			name:        tn.name,
			objectType:  tn.objectType,
			color:       cfbColorBlack,
			left:        cfbNoStream,
			right:       cfbNoStream,
			child:       cfbNoStream,
			startSector: 0,
		}
		if tn.objectType == cfbObjRoot {
			node.startSector = cfbEndOfChain
		} else if tn.objectType == cfbObjStream && tn.streamIdx >= 0 {
			node.size = uint64(sizes[tn.streamIdx])
			if node.size == 0 {
				node.startSector = cfbEndOfChain
			}
			streamNodeIDs[tn.streamIdx] = int(id)
		}
		nodes = append(nodes, node)
		if len(tn.children) > 0 {
			sort.Slice(tn.children, func(i, j int) bool {
				return cfbCompareName(tn.children[i].name, tn.children[j].name) < 0
			})
			childIDs := make([]uint32, len(tn.children))
			for ci, ch := range tn.children {
				childIDs[ci] = flatten(ch)
			}
			nodes[id].child = cfbBuildRBTree(nodes, childIDs, 0, cfbTreeMaxDepth(len(childIDs)))
		}
		return id
	}
	flatten(root)
	return nodes, streamNodeIDs, nil
}

// writeCFBStreamWithVersion 流式写出MS-CFB v3或v4复合文档（支持多层存储路径与forceV4强制v4模式）
// 入参: w 目标输出流, streams 流数据源列表（允许使用/分隔嵌套存储路径）, forceV4 是否强制使用v4格式
// 返回: error 校验或写出错误
func writeCFBStreamWithVersion(w io.Writer, streams []cfbWriteStreamSource, forceV4 bool) error {
	sorted := make([]cfbWriteStreamSource, len(streams))
	copy(sorted, streams)
	sort.Slice(sorted, func(i, j int) bool {
		return cfbCompareName(sorted[i].name, sorted[j].name) < 0
	})
	sizes := make([]int64, len(sorted))
	useV4 := forceV4
	hasNested := false
	for i := range sorted {
		if strings.ContainsAny(sorted[i].name, "/\\") {
			hasNested = true
		} else {
			if sorted[i].name == "" {
				return fmt.Errorf("empty cfb stream name")
			}
			if len(utf16.Encode([]rune(sorted[i].name))) > 31 {
				return fmt.Errorf("cfb stream name too long")
			}
		}
		sz, err := cfbSourceSize(sorted[i])
		if err != nil {
			return err
		}
		sizes[i] = sz
		if sz > cfbV3MaxFileSize {
			useV4 = true
		}
	}
	if !hasNested {
		for i := 1; i < len(sorted); i++ {
			if cfbCompareName(sorted[i-1].name, sorted[i].name) == 0 {
				return fmt.Errorf("duplicate cfb stream name %q", sorted[i].name)
			}
		}
	}
	var nodes []cfbWriteDirNode
	var streamNodeIDs []int
	if hasNested {
		var berr error
		nodes, streamNodeIDs, berr = cfbBuildDirTreeNodes(sorted, sizes)
		if berr != nil {
			return berr
		}
	} else {
		nodes = make([]cfbWriteDirNode, 1+len(sorted))
		streamNodeIDs = make([]int, len(sorted))
		nodes[0] = cfbWriteDirNode{
			name:        "Root Entry",
			objectType:  cfbObjRoot,
			color:       cfbColorBlack,
			left:        cfbNoStream,
			right:       cfbNoStream,
			child:       cfbNoStream,
			startSector: cfbEndOfChain,
		}
		for i, s := range sorted {
			id := i + 1
			streamNodeIDs[i] = id
			startSec := uint32(0)
			if sizes[i] == 0 {
				startSec = cfbEndOfChain
			}
			nodes[id] = cfbWriteDirNode{
				name:        s.name,
				objectType:  cfbObjStream,
				color:       cfbColorBlack,
				left:        cfbNoStream,
				right:       cfbNoStream,
				child:       cfbNoStream,
				startSector: startSec,
				size:        uint64(sizes[i]),
			}
		}
		if len(sorted) > 0 {
			ids := make([]uint32, len(sorted))
			for i := range sorted {
				ids[i] = uint32(i + 1)
			}
			nodes[0].child = cfbBuildRBTree(nodes, ids, 0, cfbTreeMaxDepth(len(ids)))
		}
	}
	var miniStreamBuf bytes.Buffer
	var miniFAT []uint32
	var largeSizes []int64
	for i, s := range sorted {
		sz := sizes[i]
		id := streamNodeIDs[i]
		if sz > 0 && uint64(sz) < cfbMiniCutoff {
			miniData := s.data
			if s.reader != nil {
				if _, err := s.reader.Seek(0, io.SeekStart); err != nil {
					return err
				}
				miniData = make([]byte, int(sz))
				if _, err := io.ReadFull(s.reader, miniData); err != nil {
					return err
				}
			}
			startMini := uint32(len(miniFAT))
			count := int((sz + cfbMiniSectorSize - 1) / cfbMiniSectorSize)
			nodes[id].startSector = startMini
			for k := 0; k < count; k++ {
				if k+1 < count {
					miniFAT = append(miniFAT, startMini+uint32(k+1))
				} else {
					miniFAT = append(miniFAT, cfbEndOfChain)
				}
			}
			miniStreamBuf.Write(miniData)
			if rem := int(sz) % cfbMiniSectorSize; rem != 0 {
				var pad [cfbMiniSectorSize]byte
				miniStreamBuf.Write(pad[:cfbMiniSectorSize-rem])
			}
		} else if uint64(sz) >= cfbMiniCutoff {
			largeSizes = append(largeSizes, sz)
		}
	}
	miniStreamBytes := miniStreamBuf.Bytes()
	if !useV4 && cfbNeedsV4(int64(len(nodes)), int64(len(miniStreamBytes)), int64(len(miniFAT)), sizes, largeSizes) {
		useV4 = true
	}
	majorVersion := uint16(3)
	secShift := uint16(9)
	secSize := int64(cfbV3SectorSize)
	if useV4 {
		majorVersion = 4
		secShift = 12
		secSize = cfbV4SectorSize
	}
	dirEntriesPerSec := secSize / cfbDirEntrySize
	fatEntriesPerSec := secSize / 4
	difatEntriesPerSec := fatEntriesPerSec - 1
	dirSectors, miniStreamSectors, miniFATSectors, _, numFAT, numDIFAT, totalSectors := cfbCalcLayout(int64(len(nodes)), int64(len(miniStreamBytes)), int64(len(miniFAT)), largeSizes, secSize)
	fatLen, err := cfbCheckWriteFATLen(numFAT, fatEntriesPerSec, totalSectors, uint64(math.MaxInt))
	if err != nil {
		return err
	}
	fat := make([]uint32, fatLen)
	for i := range fat {
		fat[i] = cfbFreeSect
	}
	allocChain := func(start uint32, count int64) uint32 {
		for k := int64(0); k < count; k++ {
			idx := int(int64(start) + k)
			if k+1 < count {
				fat[idx] = start + uint32(k+1)
			} else {
				fat[idx] = cfbEndOfChain
			}
		}
		return start + uint32(count)
	}
	nextSec := uint32(0)
	firstDirSec := nextSec
	nextSec = allocChain(nextSec, dirSectors)
	if miniStreamSectors > 0 {
		nodes[0].startSector = nextSec
		nodes[0].size = uint64(len(miniStreamBytes))
		nextSec = allocChain(nextSec, miniStreamSectors)
	}
	firstMiniFATSec := cfbEndOfChain
	if miniFATSectors > 0 {
		firstMiniFATSec = nextSec
		nextSec = allocChain(nextSec, miniFATSectors)
	}
	for i := range sorted {
		if uint64(sizes[i]) >= cfbMiniCutoff {
			cnt := cfbCeilDiv64(sizes[i], secSize)
			nodes[streamNodeIDs[i]].startSector = nextSec
			nextSec = allocChain(nextSec, cnt)
		}
	}
	firstDIFATSec := cfbEndOfChain
	difatStartSec := nextSec
	if numDIFAT > 0 {
		firstDIFATSec = nextSec
		for k := int64(0); k < numDIFAT; k++ {
			fat[nextSec] = cfbDIFSect
			nextSec++
		}
	}
	fatStartSec := nextSec
	for k := int64(0); k < numFAT; k++ {
		fat[nextSec] = cfbFATSect
		nextSec++
	}
	hdr := make([]byte, int(secSize))
	copy(hdr[0:8], cfbSignature[:])
	binary.LittleEndian.PutUint16(hdr[24:26], 0x003E)
	binary.LittleEndian.PutUint16(hdr[26:28], majorVersion)
	binary.LittleEndian.PutUint16(hdr[28:30], 0xFFFE)
	binary.LittleEndian.PutUint16(hdr[30:32], secShift)
	binary.LittleEndian.PutUint16(hdr[32:34], 6)
	if useV4 {
		binary.LittleEndian.PutUint32(hdr[40:44], uint32(dirSectors))
	}
	binary.LittleEndian.PutUint32(hdr[44:48], uint32(numFAT))
	binary.LittleEndian.PutUint32(hdr[48:52], firstDirSec)
	binary.LittleEndian.PutUint32(hdr[56:60], uint32(cfbMiniCutoff))
	binary.LittleEndian.PutUint32(hdr[60:64], firstMiniFATSec)
	binary.LittleEndian.PutUint32(hdr[64:68], uint32(miniFATSectors))
	binary.LittleEndian.PutUint32(hdr[68:72], firstDIFATSec)
	binary.LittleEndian.PutUint32(hdr[72:76], uint32(numDIFAT))
	for i := int64(0); i < cfbHeaderDIFATCnt; i++ {
		v := cfbFreeSect
		if i < numFAT {
			v = fatStartSec + uint32(i)
		}
		binary.LittleEndian.PutUint32(hdr[76+i*4:80+i*4], v)
	}
	if _, err := w.Write(hdr); err != nil {
		return err
	}
	secBuf := make([]byte, int(secSize))
	totalDirSlots := dirSectors * dirEntriesPerSec
	for sec := int64(0); sec < dirSectors; sec++ {
		clear(secBuf)
		for slot := int64(0); slot < dirEntriesPerSec; slot++ {
			idx := sec*dirEntriesPerSec + slot
			off := int(slot) * cfbDirEntrySize
			if idx < int64(len(nodes)) {
				encodeCFBDirEntry(secBuf[off:off+cfbDirEntrySize], nodes[idx])
			} else if idx < totalDirSlots {
				binary.LittleEndian.PutUint32(secBuf[off+68:off+72], cfbNoStream)
				binary.LittleEndian.PutUint32(secBuf[off+72:off+76], cfbNoStream)
				binary.LittleEndian.PutUint32(secBuf[off+76:off+80], cfbNoStream)
			}
		}
		if _, err := w.Write(secBuf); err != nil {
			return err
		}
	}
	if miniStreamSectors > 0 {
		if err := writePaddedSectors(w, miniStreamBytes, secSize); err != nil {
			return err
		}
	}
	if miniFATSectors > 0 {
		for sec := int64(0); sec < miniFATSectors; sec++ {
			for slot := int64(0); slot < fatEntriesPerSec; slot++ {
				idx := sec*fatEntriesPerSec + slot
				v := cfbFreeSect
				if idx < int64(len(miniFAT)) {
					v = miniFAT[idx]
				}
				binary.LittleEndian.PutUint32(secBuf[slot*4:slot*4+4], v)
			}
			if _, err := w.Write(secBuf); err != nil {
				return err
			}
		}
	}
	var copyBuf []byte
	for i, s := range sorted {
		if uint64(sizes[i]) >= cfbMiniCutoff {
			if s.reader != nil {
				if copyBuf == nil {
					copyBuf = make([]byte, cfbStreamChunkSize)
				}
				if err := writePaddedStreamReader(w, s.reader, sizes[i], secSize, copyBuf); err != nil {
					return err
				}
			} else {
				if err := writePaddedSectors(w, s.data, secSize); err != nil {
					return err
				}
			}
		}
	}
	if numDIFAT > 0 {
		fatIdx := int64(cfbHeaderDIFATCnt)
		for d := int64(0); d < numDIFAT; d++ {
			for slot := int64(0); slot < difatEntriesPerSec; slot++ {
				v := cfbFreeSect
				if fatIdx < numFAT {
					v = fatStartSec + uint32(fatIdx)
					fatIdx++
				}
				binary.LittleEndian.PutUint32(secBuf[slot*4:slot*4+4], v)
			}
			nextD := cfbEndOfChain
			if d+1 < numDIFAT {
				nextD = difatStartSec + uint32(d+1)
			}
			binary.LittleEndian.PutUint32(secBuf[difatEntriesPerSec*4:fatEntriesPerSec*4], nextD)
			if _, err := w.Write(secBuf); err != nil {
				return err
			}
		}
	}
	for sec := int64(0); sec < numFAT; sec++ {
		base := sec * fatEntriesPerSec
		for slot := int64(0); slot < fatEntriesPerSec; slot++ {
			binary.LittleEndian.PutUint32(secBuf[slot*4:slot*4+4], fat[base+slot])
		}
		if _, err := w.Write(secBuf); err != nil {
			return err
		}
	}
	return nil
}

// encodeCFBDirEntry 将单个目录节点序列化为128字节MS-CFB目录项
// 入参: dst 128字节目标缓冲区, n 目录写出节点
func encodeCFBDirEntry(dst []byte, n cfbWriteDirNode) {
	u16 := utf16.Encode([]rune(n.name))
	for i, ch := range u16 {
		binary.LittleEndian.PutUint16(dst[i*2:i*2+2], ch)
	}
	binary.LittleEndian.PutUint16(dst[64:66], uint16((len(u16)+1)*2))
	dst[66] = n.objectType
	dst[67] = n.color
	binary.LittleEndian.PutUint32(dst[68:72], n.left)
	binary.LittleEndian.PutUint32(dst[72:76], n.right)
	binary.LittleEndian.PutUint32(dst[76:80], n.child)
	binary.LittleEndian.PutUint32(dst[116:120], n.startSector)
	binary.LittleEndian.PutUint64(dst[120:128], n.size)
}

// writePaddedSectors 将字节切片按指定扇区边界补零写出
// 入参: w 目标输出流, data 待写出字节切片, secSize 扇区字节尺寸
// 返回: error 写出错误
func writePaddedSectors(w io.Writer, data []byte, secSize int64) error {
	if _, err := w.Write(data); err != nil {
		return err
	}
	if rem := int64(len(data)) % secSize; rem != 0 {
		pad := make([]byte, int(secSize-rem))
		_, err := w.Write(pad)
		return err
	}
	return nil
}

// writePaddedStreamReader 流式读取io.ReadSeeker精确size字节并按扇区边界补零写出
// 入参: w 目标输出流, rs 可定位输入流, size 待读取字节数, secSize 扇区字节尺寸, buf 复用的拷贝缓冲区
// 返回: error 读取或写出错误
func writePaddedStreamReader(w io.Writer, rs io.ReadSeeker, size, secSize int64, buf []byte) error {
	if _, err := rs.Seek(0, io.SeekStart); err != nil {
		return err
	}
	rem := size
	zeroReads := 0
	for rem > 0 {
		want := int64(len(buf))
		if want > rem {
			want = rem
		}
		n, rerr := rs.Read(buf[:int(want)])
		if n > 0 {
			if int64(n) > want {
				n = int(want)
			}
			if _, werr := w.Write(buf[:n]); werr != nil {
				return werr
			}
			rem -= int64(n)
			zeroReads = 0
		}
		if rerr != nil {
			if errors.Is(rerr, io.EOF) {
				if rem == 0 {
					break
				}
				return io.ErrUnexpectedEOF
			}
			return rerr
		}
		if n == 0 {
			zeroReads++
			if zeroReads >= cfbMaxZeroReads {
				return io.ErrNoProgress
			}
		}
	}
	if mod := size % secSize; mod != 0 {
		padRem := secSize - mod
		for padRem > 0 {
			chunk := int64(len(buf))
			if chunk > padRem {
				chunk = padRem
			}
			clear(buf[:int(chunk)])
			if _, err := w.Write(buf[:int(chunk)]); err != nil {
				return err
			}
			padRem -= chunk
		}
	}
	return nil
}

// maxSectors 按输入总字节长度计算物理上可能存在的最大常规扇区数（含末尾非扇区对齐的部分扇区）
// 返回: uint64 最大常规扇区数
func (c *cfbReader) maxSectors() uint64 {
	if c.size <= int64(c.sectorSize) || c.sectorSize <= 0 {
		return 0
	}
	payload := c.size - int64(c.sectorSize)
	n := uint64((payload-1)/int64(c.sectorSize)) + 1
	if n > uint64(cfbMaxRegSect)+1 {
		return uint64(cfbMaxRegSect) + 1
	}
	return n
}

// readSectorInto 读取指定普通扇区到目标缓冲区并在末尾非扇区对齐兼容文件时将不足字节零填充
// 入参: sector 扇区编号, dst 目标接收缓冲区
// 返回: error 越界或读取错误
func (c *cfbReader) readSectorInto(sector uint32, dst []byte) error {
	off := (int64(sector) + 1) * int64(c.sectorSize)
	if off < 0 || off >= c.size {
		return fmt.Errorf("cfb sector %d out of bounds", sector)
	}
	want := c.sectorSize
	if rem := c.size - off; rem < int64(want) {
		want = int(rem)
	}
	n, err := c.r.ReadAt(dst[:want], off)
	if err != nil && !(errors.Is(err, io.EOF) && n == want) {
		return err
	}
	if n < want {
		return io.ErrUnexpectedEOF
	}
	if want < c.sectorSize {
		clear(dst[want:c.sectorSize])
	}
	return nil
}

// readDIFAT 解析头部109项与外链DIFAT扇区收集全部FAT扇区号
// 入参: hdr 512字节文件头切片, numFAT FAT扇区总数, firstDIFAT 首个外链DIFAT扇区号, numDIFAT 外链DIFAT扇区总数
// 返回: []uint32 全部有效FAT扇区编号列表, error 读取或结构错误
func (c *cfbReader) readDIFAT(hdr []byte, numFAT, firstDIFAT, numDIFAT uint32) ([]uint32, error) {
	maxSectors := c.maxSectors()
	if numFAT == 0 || maxSectors == 0 {
		return nil, fmt.Errorf("invalid cfb FAT sector count")
	}
	entriesPerSec := uint64(c.sectorSize / 4)
	if entriesPerSec == 0 {
		return nil, fmt.Errorf("invalid cfb sector size")
	}
	if uint64(numFAT) > maxSectors || uint64(numFAT) > uint64(math.MaxInt/4)/entriesPerSec {
		return nil, fmt.Errorf("%w: cfb FAT sector count %d exceeds limit %d", ErrLimitExceeded, numFAT, maxSectors)
	}
	if uint64(numDIFAT) > maxSectors {
		return nil, fmt.Errorf("%w: cfb DIFAT sector count %d exceeds limit %d", ErrLimitExceeded, numDIFAT, maxSectors)
	}
	if uint64(numFAT)+uint64(numDIFAT) > maxSectors {
		return nil, fmt.Errorf("%w: cfb FAT and DIFAT sector count %d exceeds limit %d", ErrLimitExceeded, uint64(numFAT)+uint64(numDIFAT), maxSectors)
	}
	if numDIFAT == 0 {
		if uint64(numFAT) > cfbHeaderDIFATCnt {
			return nil, fmt.Errorf("%w: cfb FAT sector count %d exceeds header DIFAT slots %d", ErrLimitExceeded, numFAT, cfbHeaderDIFATCnt)
		}
	} else if entriesPerSec > 1 {
		slotsPerSec := entriesPerSec - 1
		maxSlots := uint64(cfbHeaderDIFATCnt)
		if uint64(numDIFAT) <= (math.MaxUint64-maxSlots)/slotsPerSec {
			maxSlots += uint64(numDIFAT) * slotsPerSec
			if uint64(numFAT) > maxSlots {
				return nil, fmt.Errorf("%w: cfb FAT sector count %d exceeds DIFAT capacity %d", ErrLimitExceeded, numFAT, maxSlots)
			}
		}
	}
	initCap := min(uint64(numFAT), uint64(cfbHeaderDIFATCnt))
	fatSectors := make([]uint32, 0, int(initCap))
	seenFAT := make(map[uint32]struct{}, int(initCap))
	for i := 0; i < cfbHeaderDIFATCnt && uint32(len(fatSectors)) < numFAT; i++ {
		s := binary.LittleEndian.Uint32(hdr[76+i*4 : 80+i*4])
		if s > cfbMaxRegSect {
			continue
		}
		if uint64(s) >= maxSectors {
			return nil, fmt.Errorf("cfb FAT sector %d out of bounds", s)
		}
		if _, dup := seenFAT[s]; dup {
			return nil, fmt.Errorf("duplicate cfb FAT sector %d", s)
		}
		seenFAT[s] = struct{}{}
		fatSectors = append(fatSectors, s)
	}
	if numDIFAT > 0 && firstDIFAT <= cfbMaxRegSect && uint32(len(fatSectors)) < numFAT {
		slotsPerSec := c.sectorSize/4 - 1
		secBuf := make([]byte, c.sectorSize)
		visited := make(map[uint32]struct{})
		cur := firstDIFAT
		for i := uint32(0); i < numDIFAT && cur <= cfbMaxRegSect && uint32(len(fatSectors)) < numFAT; i++ {
			if uint64(cur) >= maxSectors {
				return nil, fmt.Errorf("cfb DIFAT sector %d out of bounds", cur)
			}
			if _, seen := visited[cur]; seen {
				return nil, fmt.Errorf("corrupted cfb DIFAT chain")
			}
			visited[cur] = struct{}{}
			if err := c.readSectorInto(cur, secBuf); err != nil {
				return nil, err
			}
			for j := 0; j < slotsPerSec && uint32(len(fatSectors)) < numFAT; j++ {
				s := binary.LittleEndian.Uint32(secBuf[j*4 : j*4+4])
				if s > cfbMaxRegSect {
					continue
				}
				if uint64(s) >= maxSectors {
					return nil, fmt.Errorf("cfb FAT sector %d out of bounds", s)
				}
				if _, dup := seenFAT[s]; dup {
					return nil, fmt.Errorf("duplicate cfb FAT sector %d", s)
				}
				seenFAT[s] = struct{}{}
				fatSectors = append(fatSectors, s)
			}
			cur = binary.LittleEndian.Uint32(secBuf[slotsPerSec*4 : slotsPerSec*4+4])
		}
	}
	if len(fatSectors) == 0 {
		return nil, fmt.Errorf("no valid FAT sectors")
	}
	return fatSectors, nil
}

// walkDirTree 使用显式栈中序遍历目录红黑树并收集全部流条目，同时按生效限额限制嵌套深度与路径内存防DoS
// 入参: entries 目录项数组, id 当前目录节点编号, prefix 当前存储路径前缀, visited 已访问节点标记切片
// 返回: error 目录嵌套超限或路径总长超限错误
func (c *cfbReader) walkDirTree(entries []cfbDirEntry, id uint32, prefix string, visited []bool) error {
	return c.walkDirTreeContext(context.Background(), entries, id, prefix, visited)
}

// walkDirTreeContext 携带上下文使用显式栈中序遍历目录红黑树并按生效限额限制嵌套深度与路径内存
// 入参: ctx 取消上下文, entries 目录项数组, id 当前目录节点编号, prefix 当前存储路径前缀, visited 已访问节点标记切片
// 返回: error 目录嵌套超限、路径总长超限或取消错误
func (c *cfbReader) walkDirTreeContext(ctx context.Context, entries []cfbDirEntry, id uint32, prefix string, visited []bool) error {
	if id == cfbNoStream || uint64(id) >= uint64(len(entries)) {
		return nil
	}
	maxDepth := cfbMaxDirDepth
	maxPath := cfbMaxPathBytes
	maxTotalPath := cfbMaxTotalPathBytes
	if c.hasLimits {
		maxDepth = c.maxDirDepth
		maxPath = c.maxPathBytes
		maxTotalPath = c.maxTotalPathBytes
	}
	if maxPath > 0 && len(prefix) > maxPath {
		return fmt.Errorf("%w: cfb directory path exceeds limit", ErrLimitExceeded)
	}
	stack := []cfbDirWalkFrame{{id: id, prefix: prefix, depth: 0, state: 0}}
	totalPathBytes := 0
	steps := 0
	for len(stack) > 0 {
		steps++
		if ctx != nil && steps&255 == 0 {
			if err := ctx.Err(); err != nil {
				return err
			}
		}
		top := &stack[len(stack)-1]
		if top.state == 0 {
			curID := top.id
			if curID == cfbNoStream || uint64(curID) >= uint64(len(entries)) || visited[curID] {
				stack = stack[:len(stack)-1]
				continue
			}
			visited[curID] = true
			top.state = 1
			left := entries[curID].leftSibling
			if left != cfbNoStream && uint64(left) < uint64(len(entries)) && !visited[left] {
				stack = append(stack, cfbDirWalkFrame{id: left, prefix: top.prefix, depth: top.depth, state: 0})
			}
			continue
		}
		frame := *top
		stack = stack[:len(stack)-1]
		e := entries[frame.id]
		pathLen := len(e.name)
		if frame.prefix != "" {
			pathLen += len(frame.prefix) + 1
		}
		if maxPath > 0 && pathLen > maxPath {
			return fmt.Errorf("%w: cfb directory path exceeds limit", ErrLimitExceeded)
		}
		if e.rightSibling != cfbNoStream && uint64(e.rightSibling) < uint64(len(entries)) && !visited[e.rightSibling] {
			stack = append(stack, cfbDirWalkFrame{id: e.rightSibling, prefix: frame.prefix, depth: frame.depth, state: 0})
		}
		switch e.objectType {
		case cfbObjStream:
			totalPathBytes += pathLen
			if maxTotalPath > 0 && totalPathBytes > maxTotalPath {
				return fmt.Errorf("%w: cfb total directory paths exceed limit", ErrLimitExceeded)
			}
			fullName := e.name
			if frame.prefix != "" {
				fullName = frame.prefix + "/" + e.name
			}
			meta := &cfbStreamMeta{startSector: e.startSector, size: e.streamSize}
			c.byName[fullName] = meta
			c.byLower[strings.ToLower(fullName)] = meta
		case cfbObjStorage:
			if e.child != cfbNoStream && uint64(e.child) < uint64(len(entries)) && !visited[e.child] {
				if maxDepth > 0 && frame.depth+1 > maxDepth {
					return fmt.Errorf("%w: cfb directory nesting exceeds limit", ErrLimitExceeded)
				}
				totalPathBytes += pathLen
				if maxTotalPath > 0 && totalPathBytes > maxTotalPath {
					return fmt.Errorf("%w: cfb total directory paths exceed limit", ErrLimitExceeded)
				}
				fullName := e.name
				if frame.prefix != "" {
					fullName = frame.prefix + "/" + e.name
				}
				stack = append(stack, cfbDirWalkFrame{id: e.child, prefix: fullName, depth: frame.depth + 1, state: 0})
			}
		}
	}
	return nil
}

// lookupStream 按精确名称或忽略大小写查找流元数据
// 入参: name 流名称或路径
// 返回: *cfbStreamMeta 流元数据指针, bool 是否命中
func (c *cfbReader) lookupStream(name string) (*cfbStreamMeta, bool) {
	if m, ok := c.byName[name]; ok {
		return m, true
	}
	m, ok := c.byLower[strings.ToLower(name)]
	return m, ok
}

// hasStream 判断复合文档中是否存在指定名称或路径的流
// 入参: name 流名称或路径
// 返回: bool 是否存在该流
func (c *cfbReader) hasStream(name string) bool {
	if c == nil {
		return false
	}
	_, ok := c.lookupStream(name)
	return ok
}

// streamNames 返回复合文档内全部已索引流的排序路径列表
// 返回: []string 排序后的流路径列表
func (c *cfbReader) streamNames() []string {
	if c == nil || len(c.byName) == 0 {
		return nil
	}
	out := make([]string, 0, len(c.byName))
	for k := range c.byName {
		out = append(out, k)
	}
	sort.Strings(out)
	return out
}

// openStreamReaderAt 返回指定流的随机读取器及精确字节大小（大流零全量拷贝）
// 入参: name 流名称或路径
// 返回: io.ReaderAt 流随机读取器, int64 流字节长度, error 查找或扇区链错误
func (c *cfbReader) openStreamReaderAt(name string) (io.ReaderAt, int64, error) {
	meta, ok := c.lookupStream(name)
	if !ok {
		return nil, 0, fmt.Errorf("cfb stream %q not found", name)
	}
	if meta.size == 0 {
		return bytes.NewReader(nil), 0, nil
	}
	maxPayload := uint64(0)
	if c.size > int64(c.sectorSize) {
		maxPayload = uint64(c.size - int64(c.sectorSize))
	}
	if meta.size > uint64(math.MaxInt64) || meta.size > maxPayload {
		return nil, 0, fmt.Errorf("cfb stream %q size overflow", name)
	}
	if meta.size < c.miniCutoff {
		if meta.size > c.miniStreamSize || meta.size > uint64(len(c.miniStreamSectors))*uint64(c.sectorSize) {
			return nil, 0, fmt.Errorf("truncated cfb mini stream %q", name)
		}
		miniSectors, err := cfbFollowChain(c.miniFAT, meta.startSector)
		if err != nil {
			return nil, 0, err
		}
		needMini := (meta.size-1)/uint64(c.miniSectorSize) + 1
		if uint64(len(miniSectors)) < needMini {
			return nil, 0, fmt.Errorf("truncated cfb mini stream %q", name)
		}
		maxMiniByte := uint64(len(c.miniStreamSectors)) * uint64(c.sectorSize)
		miniLimit := min(maxMiniByte, c.miniStreamSize)
		for i, ms := range miniSectors[:needMini] {
			msStart := uint64(ms) * uint64(c.miniSectorSize)
			needBytes := uint64(c.miniSectorSize)
			if uint64(i) == needMini-1 {
				if rem := meta.size % uint64(c.miniSectorSize); rem != 0 {
					needBytes = rem
				}
			}
			if msStart+uint64(c.miniSectorSize) > maxMiniByte || msStart >= c.miniStreamSize || msStart+needBytes > miniLimit {
				return nil, 0, fmt.Errorf("cfb mini sector %d out of bounds", ms)
			}
		}
		return &cfbMiniReaderAt{
			r:                 c.r,
			sectorSize:        int64(c.sectorSize),
			miniSectorSize:    int64(c.miniSectorSize),
			miniSectors:       miniSectors[:needMini],
			miniStreamSectors: c.miniStreamSectors,
			size:              int64(meta.size),
		}, int64(meta.size), nil
	}
	sectors, err := cfbFollowChain(c.fat, meta.startSector)
	if err != nil {
		return nil, 0, err
	}
	needSec := (meta.size-1)/uint64(c.sectorSize) + 1
	if uint64(len(sectors)) < needSec {
		return nil, 0, fmt.Errorf("truncated cfb stream %q", name)
	}
	maxSecs := c.maxSectors()
	for _, s := range sectors[:needSec] {
		if uint64(s) >= maxSecs {
			return nil, 0, fmt.Errorf("cfb sector %d out of bounds", s)
		}
	}
	return &cfbSectorReaderAt{
		r:          c.r,
		sectorSize: int64(c.sectorSize),
		sectors:    sectors[:needSec],
		size:       int64(meta.size),
	}, int64(meta.size), nil
}

// readStreamPrefix 读取指定流最多maxBytes字节前缀内容（零全量拷贝，防大流OOM与32位溢出）
// 入参: name 流名称或路径, maxBytes 最大读取字节数
// 返回: []byte 前缀字节切片, error 读取或越界错误
func (c *cfbReader) readStreamPrefix(name string, maxBytes int64) ([]byte, error) {
	if maxBytes <= 0 {
		return []byte{}, nil
	}
	ra, sz, err := c.openStreamReaderAt(name)
	if err != nil {
		return nil, err
	}
	if sz == 0 {
		return []byte{}, nil
	}
	want := sz
	if want > maxBytes {
		want = maxBytes
	}
	if uint64(want) > uint64(math.MaxInt) {
		return nil, fmt.Errorf("%w: cfb stream %q size exceeds platform memory limit", ErrLimitExceeded, name)
	}
	buf := make([]byte, int(want))
	n, err := ra.ReadAt(buf, 0)
	if err != nil && !errors.Is(err, io.EOF) {
		return nil, err
	}
	if int64(n) < want {
		return nil, io.ErrUnexpectedEOF
	}
	return buf, nil
}

// readStreamLimited 读取指定流的完整字节内容并强制校验不超过maxBytes上限
// 入参: name 流名称或路径, maxBytes 允许读取的最大字节数
// 返回: []byte 流完整字节内容, error 超限或读取错误
func (c *cfbReader) readStreamLimited(name string, maxBytes int64) ([]byte, error) {
	if maxBytes < 0 {
		return nil, fmt.Errorf("negative max bytes")
	}
	ra, sz, err := c.openStreamReaderAt(name)
	if err != nil {
		return nil, err
	}
	if sz > maxBytes {
		return nil, fmt.Errorf("%w: cfb stream %q size %d exceeds limit %d", ErrLimitExceeded, name, sz, maxBytes)
	}
	if sz == 0 {
		return []byte{}, nil
	}
	if sz < 0 {
		return nil, fmt.Errorf("cfb stream %q size out of range", name)
	}
	if uint64(sz) > uint64(math.MaxInt) || sz > c.size {
		return nil, fmt.Errorf("%w: cfb stream %q size out of range", ErrLimitExceeded, name)
	}
	buf := make([]byte, int(sz))
	n, err := ra.ReadAt(buf, 0)
	if err != nil && !errors.Is(err, io.EOF) {
		return nil, err
	}
	if int64(n) < sz {
		return nil, io.ErrUnexpectedEOF
	}
	return buf, nil
}

// ReadAt 实现普通大流的零拷贝扇区链随机读取并自动合并连续物理扇区
// 入参: p 目标接收缓冲区, off 流内读取起始偏移
// 返回: int 实际读取字节数, error 读取或EOF错误
func (s *cfbSectorReaderAt) ReadAt(p []byte, off int64) (int, error) {
	if off < 0 {
		return 0, fmt.Errorf("negative offset")
	}
	if len(p) == 0 {
		return 0, nil
	}
	if off >= s.size {
		return 0, io.EOF
	}
	want := len(p)
	eof := false
	if int64(want) > s.size-off {
		want = int(s.size - off)
		eof = true
	}
	done := 0
	for done < want {
		cur := off + int64(done)
		idx := int(cur / s.sectorSize)
		secOff := cur % s.sectorSize
		run := 1
		for idx+run < len(s.sectors) && s.sectors[idx+run] == s.sectors[idx+run-1]+1 && int64(run)*s.sectorSize-secOff < int64(want-done) {
			run++
		}
		chunk := int64(run)*s.sectorSize - secOff
		if chunk > int64(want-done) {
			chunk = int64(want - done)
		}
		fileOff := (int64(s.sectors[idx])+1)*s.sectorSize + secOff
		n, err := s.r.ReadAt(p[done:done+int(chunk)], fileOff)
		done += n
		if err != nil {
			if errors.Is(err, io.EOF) && n == int(chunk) {
				continue
			}
			if errors.Is(err, io.EOF) && done == want && eof {
				return done, io.EOF
			}
			return done, err
		}
	}
	if eof {
		return done, io.EOF
	}
	return done, nil
}

// ReadAt 实现迷你流的零拷贝双层扇区映射随机读取
// 入参: p 目标接收缓冲区, off 迷你流内读取起始偏移
// 返回: int 实际读取字节数, error 读取或EOF错误
func (m *cfbMiniReaderAt) ReadAt(p []byte, off int64) (int, error) {
	if off < 0 {
		return 0, fmt.Errorf("negative offset")
	}
	if len(p) == 0 {
		return 0, nil
	}
	if off >= m.size {
		return 0, io.EOF
	}
	want := len(p)
	eof := false
	if int64(want) > m.size-off {
		want = int(m.size - off)
		eof = true
	}
	done := 0
	for done < want {
		cur := off + int64(done)
		miniIdx := int(cur / m.miniSectorSize)
		miniOff := cur % m.miniSectorSize
		chunk := m.miniSectorSize - miniOff
		if chunk > int64(want-done) {
			chunk = int64(want - done)
		}
		msPos := int64(m.miniSectors[miniIdx])*m.miniSectorSize + miniOff
		secIdx64 := msPos / m.sectorSize
		secOff := msPos % m.sectorSize
		if secIdx64 < 0 || uint64(secIdx64) >= uint64(len(m.miniStreamSectors)) {
			return done, io.ErrUnexpectedEOF
		}
		secIdx := int(secIdx64)
		if chunk > m.sectorSize-secOff {
			chunk = m.sectorSize - secOff
		}
		fileOff := (int64(m.miniStreamSectors[secIdx])+1)*m.sectorSize + secOff
		n, err := m.r.ReadAt(p[done:done+int(chunk)], fileOff)
		done += n
		if err != nil {
			if errors.Is(err, io.EOF) && n == int(chunk) {
				continue
			}
			if errors.Is(err, io.EOF) && done == want && eof {
				return done, io.EOF
			}
			return done, err
		}
	}
	if eof {
		return done, io.EOF
	}
	return done, nil
}
