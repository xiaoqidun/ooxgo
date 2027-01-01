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
	"archive/zip"
	"bytes"
	"context"
	"fmt"
	"io"
	"math"
	"net/url"
	"os"
	"path"
	"path/filepath"
	"runtime"
	"sort"
	"strconv"
	"strings"
	"sync"
	"weak"
)

// OOXML轻量安全结构修复动作码、最小样式模板、补充内容类型与ID边界常量
const (
	repairCodeAddedContentType       = "addedContentType"
	repairCodeRemovedOrphanOverride  = "removedOrphanOverride"
	repairCodeRemovedDanglingRel     = "removedDanglingRel"
	repairCodeRemovedOrphanRels      = "removedOrphanRels"
	repairCodeNormalizedTargetMode   = "normalizedTargetMode"
	repairCodeDeduplicatedRelID      = "deduplicatedRelID"
	repairCodeFixedSheetID           = "fixedSheetID"
	repairCodeFixedSlideID           = "fixedSlideID"
	repairCodeRemovedBrokenCalcChain = "removedBrokenCalcChain"
	repairCodeAddedDefaultStyles     = "addedDefaultStyles"
	repairCodeNormalizedZipStructure = "normalizedZipStructure"
	repairMinimalXLSXStylesXML       = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`
	repairMinimalStrictXLSXStylesXML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="http://purl.oclc.org/ooxml/spreadsheetml/main"><fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts><fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs><cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>`
	repairStrictXLSXRelStyles        = "http://purl.oclc.org/ooxml/officeDocument/relationships/styles"
	repairCTWordVBAData              = "application/vnd.ms-word.vbaData+xml"
	repairCTExcelMacroSheet          = "application/vnd.ms-excel.macrosheet+xml"
	repairCTExcelDialogSheet         = "application/vnd.openxmlformats-officedocument.spreadsheetml.dialogsheet+xml"
	repairCTChart                    = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
	repairCTChartEx                  = "application/vnd.ms-office.chartex+xml"
	repairCTDiagramData              = "application/vnd.openxmlformats-officedocument.drawingml.diagramData+xml"
	repairCTDiagramLayout            = "application/vnd.openxmlformats-officedocument.drawingml.diagramLayout+xml"
	repairCTDiagramStyle             = "application/vnd.openxmlformats-officedocument.drawingml.diagramStyle+xml"
	repairCTDiagramColors            = "application/vnd.openxmlformats-officedocument.drawingml.diagramColors+xml"
	repairCTDiagramDrawing           = "application/vnd.ms-office.drawingml.diagramDrawing+xml"
	repairCTVMLDrawing               = "application/vnd.openxmlformats-officedocument.vmlDrawing"
	repairCTOctetStream              = "application/octet-stream"
	repairMaxSafeSheetID             = uint64(math.MaxInt32)
	repairMinSlideMasterID           = uint64(2147483648)
	repairMaxUint32                  = uint64(4294967295)
)

// OOXML结构修复源容器一次性审计状态缓存与标准扩展名默认MIME映射
var (
	opcRepairSrcStates       sync.Map
	opcRepairDefaultExtTypes = map[string]string{
		"rels":  ctRels,
		"xml":   ctXML,
		"png":   "image/png",
		"jpeg":  "image/jpeg",
		"jpg":   "image/jpeg",
		"gif":   "image/gif",
		"webp":  "image/webp",
		"bmp":   "image/bmp",
		"tif":   "image/tiff",
		"tiff":  "image/tiff",
		"svg":   "image/svg+xml",
		"emf":   "image/x-emf",
		"wmf":   "image/x-wmf",
		"vml":   repairCTVMLDrawing,
		"vtt":   pptxCTWebVTT,
		"mp4":   "video/mp4",
		"mp3":   "audio/mpeg",
		"wav":   "audio/wav",
		"odttf": docxCTObfuscatedFont,
		"ttf":   docxCTTrueTypeFont,
		"otf":   "application/vnd.ms-opentype",
		"bin":   repairCTOctetStream,
	}
)

// RepairOptions 配置OOXML轻量安全结构修复开关、容器限额与校验选项（零值启用全部安全结构修复）
type RepairOptions struct {
	SkipContentTypes  bool
	SkipRelationships bool
	SkipDefaultStyles bool
	SkipDuplicateIDs  bool
	SkipCalcChain     bool
	SkipZipNormalize  bool
	Limits            ContainerLimits
	ValidateOptions   ValidateOptions
}

// RepairAction 表示OOXML结构修复过程中执行的单条原子修复记录
// Code标准取值为"addedContentType"/"removedOrphanOverride"/"removedDanglingRel"/"removedOrphanRels"/"normalizedTargetMode"/"deduplicatedRelID"/"fixedSheetID"/"fixedSlideID"/"removedBrokenCalcChain"/"addedDefaultStyles"/"normalizedZipStructure"
type RepairAction struct {
	Code    string
	Part    string
	Message string
}

// RepairReport 汇总OOXML结构修复执行结果、修复动作列表与修复后剩余合规问题
type RepairReport struct {
	Modified        bool
	Actions         []RepairAction
	RemainingIssues []ValidationIssue
}

// opcRepairSrcState 记录单个OPCPackage源包一次性结构审计状态以确保重复调用Repair幂等
type opcRepairSrcState struct {
	ctAudited   bool
	relsAudited bool
	zipAudited  bool
}

// opcRepairRelExactKey 表示单条OPC关系用于完全重复去重的精确复合键
type opcRepairRelExactKey struct {
	id         string
	relType    string
	target     string
	targetMode string
}

// opcRepairByteEdit 表示XML原始字节切片上的单个无损就地替换区间
type opcRepairByteEdit struct {
	start int
	end   int
	repl  []byte
}

// opcRepairSheetRef 记录工作簿XML中单个sheet元素的sheetId字节位置与取值
type opcRepairSheetRef struct {
	name      string
	rawID     string
	val       uint64
	valid     bool
	hasAttr   bool
	start     int
	end       int
	insertPos int
}

// opcRepairSlideRef 记录演示文稿XML中单个sldId或sldMasterId元素的id字节位置与取值
type opcRepairSlideRef struct {
	isMaster  bool
	rawID     string
	val       uint64
	valid     bool
	hasAttr   bool
	start     int
	end       int
	insertPos int
}

// opcRepairCellCoord 表示工作表内单个单元格的零基行列坐标键
type opcRepairCellCoord struct {
	row int
	col int
}

// RepairBytes 对内存中的OOXML字节切片执行轻量安全结构修复并返回修复后的字节切片与报告
// 入参: data 源OOXML字节切片, opts 可选修复开关（零值启用全部安全修复）
// 返回: []byte 修复后的OOXML字节切片, *RepairReport 修复报告, error 打开、校验或写出错误
func RepairBytes(data []byte, opts ...RepairOptions) ([]byte, *RepairReport, error) {
	return RepairBytesContext(context.Background(), data, opts...)
}

// RepairBytesContext 携带上下文对内存中的OOXML字节切片执行轻量安全结构修复并返回修复后的字节切片与报告
// 入参: ctx 取消上下文, data 源OOXML字节切片, opts 可选修复开关（零值启用全部安全修复）
// 返回: []byte 修复后的OOXML字节切片, *RepairReport 修复报告, error 打开、取消、校验或写出错误
func RepairBytesContext(ctx context.Context, data []byte, opts ...RepairOptions) ([]byte, *RepairReport, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, nil, err
	}
	if len(data) == 0 {
		return nil, nil, ErrUnsupportedFormat
	}
	opt := repairResolveOptions(opts)
	pkg, err := openOPCPackageBytesContextWithLimits(ctx, data, opt.Limits)
	if err != nil {
		return nil, nil, err
	}
	defer func() {
		_ = pkg.Close()
	}()
	report, err := pkg.Repair(ctx, opt)
	if err != nil {
		return nil, nil, err
	}
	if !report.Modified {
		return bytes.Clone(data), report, nil
	}
	var out bytes.Buffer
	if _, err := pkg.WriteToContext(ctx, &out); err != nil {
		return nil, nil, err
	}
	return out.Bytes(), report, nil
}

// RepairFile 对本地OOXML文件执行轻量安全结构修复并原子写入目标路径dstPath
// 入参: srcPath 源OOXML文件路径, dstPath 目标输出文件路径, opts 可选修复开关（零值启用全部安全修复）
// 返回: *RepairReport 修复报告, error 参数、打开、校验或落盘错误
func RepairFile(srcPath, dstPath string, opts ...RepairOptions) (*RepairReport, error) {
	return RepairFileContext(context.Background(), srcPath, dstPath, opts...)
}

// RepairFileContext 携带上下文对本地OOXML文件执行轻量安全结构修复并原子写入目标路径dstPath
// 入参: ctx 取消上下文, srcPath 源OOXML文件路径, dstPath 目标输出文件路径, opts 可选修复开关（零值启用全部安全修复）
// 返回: *RepairReport 修复报告, error 参数、打开、取消、校验或落盘错误
func RepairFileContext(ctx context.Context, srcPath, dstPath string, opts ...RepairOptions) (*RepairReport, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if strings.TrimSpace(srcPath) == "" || strings.TrimSpace(dstPath) == "" {
		return nil, ErrInvalidArgument
	}
	f, err := os.Open(srcPath)
	if err != nil {
		return nil, err
	}
	fileClosed := false
	closeFile := func() {
		if !fileClosed {
			fileClosed = true
			_ = f.Close()
		}
	}
	defer closeFile()
	srcInfo, err := f.Stat()
	if err != nil {
		return nil, err
	}
	if srcInfo.IsDir() {
		return nil, ErrInvalidArgument
	}
	opt := repairResolveOptions(opts)
	pkg, err := openOPCPackageContextWithLimits(ctx, f, srcInfo.Size(), opt.Limits)
	if err != nil {
		return nil, err
	}
	pkgClosed := false
	closePkg := func() {
		if !pkgClosed {
			pkgClosed = true
			_ = pkg.Close()
		}
	}
	defer closePkg()
	report, err := pkg.Repair(ctx, opt)
	if err != nil {
		return nil, err
	}
	dstInfo, statErr := os.Stat(dstPath)
	sameFile := statErr == nil && os.SameFile(srcInfo, dstInfo)
	mode := os.FileMode(0o644)
	if statErr == nil && dstInfo.Mode().IsRegular() {
		mode = dstInfo.Mode().Perm()
	} else if srcInfo.Mode().IsRegular() {
		mode = srcInfo.Mode().Perm()
	}
	if !report.Modified {
		if sameFile {
			return report, nil
		}
		if err := repairCopyFileAtomic(ctx, srcPath, dstPath, mode); err != nil {
			return nil, err
		}
		return report, nil
	}
	if !sameFile {
		if err := pkg.SaveFileContext(ctx, dstPath); err != nil {
			return nil, err
		}
		return report, nil
	}
	if err := repairWritePackageSameFile(ctx, pkg, closePkg, closeFile, dstPath, mode); err != nil {
		return nil, err
	}
	return report, nil
}

// repairResolveOptions 归一化变参结构修复开关（默认启用全部轻量安全修复）
// 入参: opts 变参修复选项切片
// 返回: RepairOptions 生效的修复开关配置
func repairResolveOptions(opts []RepairOptions) RepairOptions {
	if len(opts) == 0 {
		return RepairOptions{}
	}
	return opts[len(opts)-1]
}

// repairCleanupSrcState 在OPCPackage被回收时从缓存移除其源包审计状态条目
// 入参: wp 目标OPCPackage弱指针键
func repairCleanupSrcState(wp weak.Pointer[OPCPackage]) {
	opcRepairSrcStates.Delete(wp)
}

// repairGetSrcStateLocked 获取或初始化OPCPackage对应的源包一次性审计状态（持有p.mu写锁调用）
// 入参: p 目标OPCPackage实例
// 返回: *opcRepairSrcState 源包审计状态指针
func repairGetSrcStateLocked(p *OPCPackage) *opcRepairSrcState {
	wp := weak.Make(p)
	if v, ok := opcRepairSrcStates.Load(wp); ok {
		return v.(*opcRepairSrcState)
	}
	st := &opcRepairSrcState{}
	actual, loaded := opcRepairSrcStates.LoadOrStore(wp, st)
	if !loaded {
		runtime.AddCleanup(p, repairCleanupSrcState, wp)
	}
	return actual.(*opcRepairSrcState)
}

// repairInspectRawZip 检测原始ZIP归档是否包含目录条目或重复条目名
// 入参: r 随机读取源, size 归档字节长度
// 返回: bool 是否含目录条目, []string 去重排序后的重复条目名列表, bool 是否为可解析ZIP
func repairInspectRawZip(r io.ReaderAt, size int64) (bool, []string, bool) {
	if r == nil || size <= 0 {
		return false, nil, false
	}
	zr, err := zip.NewReader(r, size)
	if err != nil {
		return false, nil, false
	}
	hasDir := false
	seen := make(map[string]bool, len(zr.File))
	seenNorm := make(map[string]bool, len(zr.File))
	dupSet := make(map[string]bool)
	var dups []string
	for _, f := range zr.File {
		if f == nil {
			continue
		}
		if f.FileInfo().IsDir() || strings.HasSuffix(f.Name, "/") || strings.HasSuffix(f.Name, "\\") {
			hasDir = true
			continue
		}
		norm := normalizeOPCPartName(f.Name)
		key := canonicalOPCPartKey(f.Name)
		if key == "" {
			key = norm
		}
		if key == "" {
			continue
		}
		isDup := false
		if norm != "" {
			if seenNorm[norm] {
				isDup = true
			}
			seenNorm[norm] = true
		}
		if seen[key] {
			isDup = true
		}
		seen[key] = true
		if isDup && !dupSet[key] {
			dupSet[key] = true
			dups = append(dups, key)
		}
	}
	sort.Strings(dups)
	return hasDir, dups, true
}

// repairInspectSrcPkgZipLocked 检测只读源包底层ZIP是否包含目录条目或重复条目
// 入参: src 只读OPC容器包
// 返回: bool 是否含目录条目, []string 去重排序后的重复条目名列表
func repairInspectSrcPkgZipLocked(src *opcPackage) (bool, []string) {
	if src == nil {
		return false, nil
	}
	if src.fastZip != nil && src.fastZip.r != nil && src.fastZip.size > 0 {
		if hasDir, dups, ok := repairInspectRawZip(src.fastZip.r, src.fastZip.size); ok {
			return hasDir, dups
		}
	}
	hasDir := false
	for _, f := range src.files {
		if f != nil && (f.FileInfo().IsDir() || strings.HasSuffix(f.Name, "/") || strings.HasSuffix(f.Name, "\\")) {
			hasDir = true
			break
		}
	}
	if len(src.duplicateEntries) == 0 {
		return hasDir, nil
	}
	dups := append([]string(nil), src.duplicateEntries...)
	sort.Strings(dups)
	return hasDir, dups
}

// repairBuildZipNormalizeAction 构造ZIP容器结构净化修复动作记录
// 入参: hasDir 是否存在目录条目, dupEntries 重复条目列表
// 返回: RepairAction ZIP净化修复动作
func repairBuildZipNormalizeAction(hasDir bool, dupEntries []string) RepairAction {
	var parts []string
	if hasDir {
		parts = append(parts, "清理ZIP目录条目")
	}
	if len(dupEntries) > 0 {
		parts = append(parts, fmt.Sprintf("去重%d个重复ZIP条目(%s)", len(dupEntries), strings.Join(dupEntries, ", ")))
	}
	return RepairAction{
		Code:    repairCodeNormalizedZipStructure,
		Message: strings.Join(parts, "并"),
	}
}

// repairCopyFileAtomic 将源文件流式原子复制到目标新路径
// 入参: ctx 取消上下文, srcPath 源文件路径, dstPath 目标文件路径, mode 目标文件权限
// 返回: error 复制、取消或原子重命名错误
func repairCopyFileAtomic(ctx context.Context, srcPath, dstPath string, mode os.FileMode) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	in, err := os.Open(srcPath)
	if err != nil {
		return err
	}
	defer func() {
		_ = in.Close()
	}()
	dir := filepath.Dir(dstPath)
	tmp, err := os.CreateTemp(dir, ".ooxgo-repair-*")
	if err != nil {
		return err
	}
	tmpPath := tmp.Name()
	cleanup := true
	defer func() {
		if cleanup {
			_ = os.Remove(tmpPath)
		}
	}()
	buf := make([]byte, 32<<10)
	for {
		if err := ctx.Err(); err != nil {
			_ = tmp.Close()
			return err
		}
		n, rerr := in.Read(buf)
		if n > 0 {
			if _, werr := tmp.Write(buf[:n]); werr != nil {
				_ = tmp.Close()
				return werr
			}
		}
		if rerr == io.EOF {
			break
		}
		if rerr != nil {
			_ = tmp.Close()
			return rerr
		}
	}
	_ = tmp.Chmod(mode)
	if err := tmp.Close(); err != nil {
		return err
	}
	if err := os.Rename(tmpPath, dstPath); err != nil {
		return err
	}
	cleanup = false
	return nil
}

// repairWritePackageSameFile 将修复后的OPCPackage先写入临时文件再关闭源句柄后原子替换原文件
// 入参: ctx 取消上下文, pkg 修复后的OPCPackage, closePkg 关闭pkg回调, closeFile 关闭源文件回调, dstPath 目标路径, mode 目标权限
// 返回: error 写出、取消或替换错误
func repairWritePackageSameFile(ctx context.Context, pkg *OPCPackage, closePkg, closeFile func(), dstPath string, mode os.FileMode) error {
	dir := filepath.Dir(dstPath)
	tmp, err := os.CreateTemp(dir, ".ooxgo-repair-*")
	if err != nil {
		return err
	}
	tmpPath := tmp.Name()
	cleanup := true
	defer func() {
		if cleanup {
			_ = os.Remove(tmpPath)
		}
	}()
	if _, err := pkg.WriteToContext(ctx, tmp); err != nil {
		_ = tmp.Close()
		return err
	}
	if err := ctx.Err(); err != nil {
		_ = tmp.Close()
		return err
	}
	_ = tmp.Chmod(mode)
	if err := tmp.Close(); err != nil {
		return err
	}
	closePkg()
	closeFile()
	if err := os.Rename(tmpPath, dstPath); err != nil {
		return err
	}
	cleanup = false
	return nil
}

// repairBuildPartSetLocked 在持有p.mu锁的前提下构建当前包内全部现存有效部件的规范键集合
// 入参: p 目标OPCPackage实例
// 返回: map[string]bool 现存部件规范键集合
func repairBuildPartSetLocked(p *OPCPackage) map[string]bool {
	partSet := make(map[string]bool, (len(p.parts)+len(p.rels)+1)*2)
	partSet["[content_types].xml"] = true
	for norm, pt := range p.parts {
		if pt == nil || norm == "" {
			continue
		}
		partSet[norm] = true
		if canon := canonicalOPCPartKey(pt.name); canon != "" {
			partSet[canon] = true
		}
	}
	for _, rs := range p.rels {
		if !rs.isActive() {
			continue
		}
		rp := opcRelsPathFor(rs.sourcePart)
		if norm := normalizeOPCPartName(rp); norm != "" {
			partSet[norm] = true
		}
		if canon := canonicalOPCPartKey(rp); canon != "" {
			partSet[canon] = true
		}
	}
	return partSet
}

// repairReadRawRelsLocked 在持有p.mu锁的前提下读取未修改关系部件的原始XML字节以保留重复Id与原始TargetMode
// 入参: p 目标OPCPackage实例, rs 可写关系表条目
// 返回: []byte 原始XML字节, bool 是否存在原始字节, error 读取错误
func repairReadRawRelsLocked(p *OPCPackage, rs *opcEditableRels) ([]byte, bool, error) {
	if rs == nil || rs.modified {
		return nil, false, nil
	}
	norm := normalizeOPCPartName(opcRelsPathFor(rs.sourcePart))
	if rs.rawZip != nil && rs.rawIdx >= 0 {
		if p.srcPkg != nil {
			partLimit := p.srcPkg.maxPartBytes
			if p.srcPkg.maxRelsBytes > 0 && (partLimit <= 0 || p.srcPkg.maxRelsBytes < partLimit) {
				partLimit = p.srcPkg.maxRelsBytes
			}
			ov := p.srcPkg.overlapTrackerForFast(norm, rs.rawZip, rs.rawIdx)
			lazyDet, lazyTr := p.srcPkg.lazyOverlapFor(ov)
			data, err := rs.rawZip.readEntryBytesBounded(rs.rawIdx, p.srcPkg.fastUncompOverride(norm, rs.rawIdx), norm, partLimit, &p.srcPkg.totalTracker, &p.srcPkg.relsTracker, ov, lazyDet, lazyTr)
			return data, true, err
		}
		data, err := rs.rawZip.readEntryBytesBounded(rs.rawIdx, 0, norm, opcMaxPartBytes, nil, nil, nil, nil, nil)
		return data, true, err
	}
	if rs.rawFile != nil {
		if p.srcPkg != nil {
			partLimit := p.srcPkg.maxPartBytes
			if p.srcPkg.maxRelsBytes > 0 && (partLimit <= 0 || p.srcPkg.maxRelsBytes < partLimit) {
				partLimit = p.srcPkg.maxRelsBytes
			}
			ov := p.srcPkg.overlapTrackerFor(norm, rs.rawFile)
			lazyDet, lazyTr := p.srcPkg.lazyOverlapFor(ov)
			data, err := readOPCZipFileBoundedLazy(rs.rawFile, norm, partLimit, &p.srcPkg.totalTracker, &p.srcPkg.relsTracker, ov, lazyDet, lazyTr)
			return data, true, err
		}
		data, err := readOPCZipFileBounded(rs.rawFile, norm, opcMaxPartBytes, nil, nil)
		return data, true, err
	}
	return nil, false, nil
}

// repairParseRawRelsXML 直接从原始.rels字节扫描全部Relationship条目而不去重或覆盖重复Id
// 入参: data 原始.rels字节, maxDepth 最大XML嵌套深度
// 返回: []opcRel 原始关系条目列表, bool XML语法或根节点是否合法
func repairParseRawRelsXML(data []byte, maxDepth int) ([]opcRel, bool) {
	wellFormed := validateStrictXMLBytes(data, maxDepth) == nil
	sc := acquireXMLScannerWithDepth(data, maxDepth)
	defer releaseXMLScanner(sc)
	const relsNS = "http://schemas.openxmlformats.org/package/2006/relationships"
	hasValidRoot := false
	var out []opcRel
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.depth == 1 {
			if sc.isLocal("Relationships") && sc.namespaceURI() == relsNS {
				hasValidRoot = true
			}
			continue
		}
		if !sc.isLocal("Relationship") {
			continue
		}
		out = append(out, opcRel{
			ID:         strings.TrimSpace(sc.attrValue("Id")),
			Type:       strings.TrimSpace(sc.attrValue("Type")),
			Target:     strings.TrimSpace(sc.attrValue("Target")),
			TargetMode: sc.attrValue("TargetMode"),
		})
	}
	return out, wellFormed && hasValidRoot
}

// repairNormalizeTargetMode 规范化Relationship的TargetMode属性大小写与非法取值
// 入参: rawMode 原始TargetMode字符串, target 关系目标路径, srcPart 源部件路径, partSet 包内现存部件集合
// 返回: string 规范化后的TargetMode, bool 是否发生修改
func repairNormalizeTargetMode(rawMode, target, srcPart string, partSet map[string]bool) (string, bool) {
	mode := strings.TrimSpace(rawMode)
	if mode == "" || mode == "Internal" || mode == "External" {
		return mode, mode != rawMode
	}
	if strings.EqualFold(mode, "Internal") {
		return "Internal", true
	}
	if strings.EqualFold(mode, "External") {
		return "External", true
	}
	lowTarget := strings.ToLower(strings.TrimSpace(target))
	if strings.Contains(lowTarget, "://") || strings.HasPrefix(lowTarget, "mailto:") || strings.HasPrefix(lowTarget, "tel:") {
		return "External", true
	}
	return "Internal", true
}

// repairNextUniqueRelID 基于已占用ID集合分配首个未使用的rIdN关系标识
// 入参: used 已占用关系ID集合（原地登记新分配ID）
// 返回: string 新分配的唯一关系ID
func repairNextUniqueRelID(used map[string]bool) string {
	for i := 1; ; i++ {
		cand := "rId" + strconv.Itoa(i)
		if !used[cand] {
			used[cand] = true
			return cand
		}
	}
}

// repairIsInternalTargetDangling 判断内部关系Target是否为空、逃逸包根或指向不存在的目标部件
// 入参: srcPart 源部件路径（空串表示包根）, target 关系目标路径, partSet 包内现存部件集合
// 返回: bool 是否为悬空或非法内部关系
func repairIsInternalTargetDangling(srcPart, target string, partSet map[string]bool) bool {
	if target == "" {
		return true
	}
	srcKey := validatePartKey(srcPart)
	if strings.HasPrefix(target, "#") {
		return srcKey == ""
	}
	joined := target
	if strings.ContainsRune(joined, '\\') {
		joined = strings.ReplaceAll(joined, "\\", "/")
	}
	if len(joined) > 0 && joined[0] != '/' && srcKey != "" {
		if dir := path.Dir(srcKey); dir != "." && dir != "/" {
			joined = dir + "/" + joined
		}
	}
	if isOPCEscapingPath(joined) {
		return true
	}
	if strings.IndexByte(joined, '%') >= 0 {
		base := joined
		if hashIdx := strings.IndexByte(base, '#'); hashIdx >= 0 {
			base = base[:hashIdx]
		}
		if unesc, err := url.PathUnescape(base); err == nil && isOPCEscapingPath(unesc) {
			return true
		}
	}
	resolved := resolveOPCRelTargetPath(srcPart, target)
	if resolved == "" {
		return true
	}
	if partSet[resolved] {
		return false
	}
	if canon := canonicalOPCPartKey(resolved); canon != "" && partSet[canon] {
		return false
	}
	if norm := normalizeOPCPartName(resolved); norm != "" && partSet[norm] {
		return false
	}
	return true
}

// repairRelsLocked 在持有p.mu写锁的前提下清理孤儿.rels、悬空内部关系、非法TargetMode大小写与重复关系Id
// 入参: ctx 取消上下文, p 目标OPCPackage, state 源包审计状态, actions 修复动作输出切片指针
// 返回: bool 是否修改了包结构, error 取消错误
func repairRelsLocked(ctx context.Context, p *OPCPackage, state *opcRepairSrcState, actions *[]RepairAction) (bool, error) {
	modified := false
	needAuditRels := p.srcPkg != nil && !state.relsAudited
	if needAuditRels {
		for _, rp := range p.srcPkg.allRelsPartPaths() {
			if err := ctx.Err(); err != nil {
				return modified, err
			}
			if _, ok := opcSourcePartFromRelsPath(rp); !ok {
				*actions = append(*actions, RepairAction{
					Code:    repairCodeRemovedOrphanRels,
					Part:    rp,
					Message: fmt.Sprintf("清理不符合OPC命名规范的关系部件: %s", rp),
				})
				modified = true
			}
		}
	}
	bizPartSet := make(map[string]bool, len(p.parts)*2)
	for norm, pt := range p.parts {
		if pt == nil || norm == "" {
			continue
		}
		bizPartSet[norm] = true
		if canon := canonicalOPCPartKey(pt.name); canon != "" {
			bizPartSet[canon] = true
		}
	}
	relKeys := make([]string, 0, len(p.rels))
	for k := range p.rels {
		relKeys = append(relKeys, k)
	}
	sort.Strings(relKeys)
	for _, k := range relKeys {
		if err := ctx.Err(); err != nil {
			return modified, err
		}
		rs := p.rels[k]
		if rs == nil || rs.deleted {
			continue
		}
		if rs.sourcePart != "" {
			srcNorm := normalizeOPCPartName(rs.sourcePart)
			srcCanon := canonicalOPCPartKey(rs.sourcePart)
			if !bizPartSet[srcNorm] && (srcCanon == "" || !bizPartSet[srcCanon]) {
				rp := opcRelsPathFor(rs.sourcePart)
				rs.rels = nil
				rs.modified = true
				rs.deleted = true
				*actions = append(*actions, RepairAction{
					Code:    repairCodeRemovedOrphanRels,
					Part:    rp,
					Message: fmt.Sprintf("清理源部件不存在的孤儿关系部件: %s", rp),
				})
				modified = true
			}
		}
	}
	partSet := repairBuildPartSetLocked(p)
	maxDepth := p.maxDepthLocked()
	for _, k := range relKeys {
		if err := ctx.Err(); err != nil {
			return modified, err
		}
		rs := p.rels[k]
		if rs == nil || rs.deleted {
			continue
		}
		relsPath := opcRelsPathFor(rs.sourcePart)
		var rawRels []opcRel
		relsChanged := false
		rawData, hasRaw, rerr := repairReadRawRelsLocked(p, rs)
		validXML := true
		if hasRaw && rerr == nil {
			rawRels, validXML = repairParseRawRelsXML(rawData, maxDepth)
			if !validXML {
				relsChanged = true
			}
		} else {
			if len(rs.rels) == 0 {
				continue
			}
			rawRels = append([]opcRel(nil), rs.rels...)
		}
		actionsBefore := len(*actions)
		usedIDs := make(map[string]bool, len(rawRels))
		for _, r := range rawRels {
			if r.ID != "" && isValidXMLNCName(r.ID) {
				usedIDs[r.ID] = true
			}
		}
		kept := make([]opcRel, 0, len(rawRels))
		seenID := make(map[string]bool, len(rawRels))
		seenExact := make(map[opcRepairRelExactKey]bool, len(rawRels))
		for _, r := range rawRels {
			if r.Type == "" {
				*actions = append(*actions, RepairAction{
					Code:    repairCodeRemovedDanglingRel,
					Part:    relsPath,
					Message: fmt.Sprintf("删除缺少Type属性的无效关系条目(%s)", r.ID),
				})
				relsChanged = true
				continue
			}
			normMode, modeChanged := repairNormalizeTargetMode(r.TargetMode, r.Target, rs.sourcePart, partSet)
			if modeChanged {
				*actions = append(*actions, RepairAction{
					Code:    repairCodeNormalizedTargetMode,
					Part:    relsPath,
					Message: fmt.Sprintf("规范化关系%s的TargetMode: %q -> %q", r.ID, r.TargetMode, normMode),
				})
				r.TargetMode = normMode
				relsChanged = true
			}
			if r.TargetMode == "" || r.TargetMode == "Internal" {
				if repairIsInternalTargetDangling(rs.sourcePart, r.Target, partSet) {
					*actions = append(*actions, RepairAction{
						Code:    repairCodeRemovedDanglingRel,
						Part:    relsPath,
						Message: fmt.Sprintf("删除指向不存在目标%q的悬空内部关系(%s)", r.Target, r.ID),
					})
					relsChanged = true
					continue
				}
			} else if r.Target == "" {
				*actions = append(*actions, RepairAction{
					Code:    repairCodeRemovedDanglingRel,
					Part:    relsPath,
					Message: fmt.Sprintf("删除目标为空的外部关系(%s)", r.ID),
				})
				relsChanged = true
				continue
			}
			if r.ID == "" || !isValidXMLNCName(r.ID) {
				oldID := r.ID
				r.ID = repairNextUniqueRelID(usedIDs)
				seenID[r.ID] = true
				seenExact[opcRepairRelExactKey{id: r.ID, relType: r.Type, target: r.Target, targetMode: r.TargetMode}] = true
				*actions = append(*actions, RepairAction{
					Code:    repairCodeDeduplicatedRelID,
					Part:    relsPath,
					Message: fmt.Sprintf("为非法或空关系Id重分配唯一标识: %q -> %s", oldID, r.ID),
				})
				relsChanged = true
				kept = append(kept, r)
				continue
			}
			exactKey := opcRepairRelExactKey{id: r.ID, relType: r.Type, target: r.Target, targetMode: r.TargetMode}
			if seenID[r.ID] {
				if seenExact[exactKey] {
					*actions = append(*actions, RepairAction{
						Code:    repairCodeDeduplicatedRelID,
						Part:    relsPath,
						Message: fmt.Sprintf("移除完全重复的关系条目Id=%s", r.ID),
					})
					relsChanged = true
					continue
				}
				oldID := r.ID
				r.ID = repairNextUniqueRelID(usedIDs)
				seenID[r.ID] = true
				seenExact[opcRepairRelExactKey{id: r.ID, relType: r.Type, target: r.Target, targetMode: r.TargetMode}] = true
				*actions = append(*actions, RepairAction{
					Code:    repairCodeDeduplicatedRelID,
					Part:    relsPath,
					Message: fmt.Sprintf("重分配冲突关系Id: %s -> %s (Target=%s)", oldID, r.ID, r.Target),
				})
				relsChanged = true
				kept = append(kept, r)
				continue
			}
			seenID[r.ID] = true
			seenExact[exactKey] = true
			kept = append(kept, r)
		}
		if relsChanged {
			rs.rels = kept
			rs.modified = true
			rs.deleted = len(kept) == 0
			if !validXML && len(*actions) == actionsBefore {
				code := repairCodeRemovedDanglingRel
				msg := fmt.Sprintf("重建语法异常的关系部件: %s", relsPath)
				if len(kept) == 0 {
					code = repairCodeRemovedOrphanRels
					msg = fmt.Sprintf("清理语法损坏且无有效关系的关系部件: %s", relsPath)
				}
				*actions = append(*actions, RepairAction{
					Code:    code,
					Part:    relsPath,
					Message: msg,
				})
			}
			modified = true
		}
	}
	if needAuditRels && ctx.Err() == nil {
		state.relsAudited = true
	}
	return modified, nil
}

// repairFindMainPartLocked 在持有p.mu锁的前提下定位包内主文档部件路径与识别格式
// 入参: p 目标OPCPackage实例
// 返回: string 主文档部件实际路径, string 文档格式标识
func repairFindMainPartLocked(p *OPCPackage) (string, string) {
	mainPart := ""
	if rs, ok := p.rels[""]; ok && rs != nil && !rs.deleted {
		for _, r := range rs.rels {
			if matchRelType(r.Type, relTypeOfficeDocument) && !strings.EqualFold(r.TargetMode, "External") {
				if tgt := resolveOPCRelTargetPath("", r.Target); tgt != "" {
					if pt, exists := p.parts[tgt]; exists && pt != nil {
						mainPart = pt.name
						break
					}
				}
			}
		}
		if mainPart == "" {
			for _, r := range rs.rels {
				if matchRelType(r.Type, relTypeSlide) && !strings.EqualFold(r.TargetMode, "External") {
					if tgt := resolveOPCRelTargetPath("", r.Target); tgt != "" {
						if pt, exists := p.parts[tgt]; exists && pt != nil {
							mainPart = pt.name
							break
						}
					}
				}
			}
		}
	}
	if mainPart == "" {
		for _, cand := range []string{"word/document.xml", "xl/workbook.xml", "ppt/presentation.xml"} {
			if pt, ok := p.parts[cand]; ok && pt != nil {
				mainPart = pt.name
				break
			}
		}
	}
	if mainPart == "" {
		return "", ""
	}
	norm := normalizeOPCPartName(mainPart)
	format := ""
	if pt, ok := p.parts[norm]; ok && pt != nil {
		format = formatFromContentType(pt.contentType)
	}
	if format == "" {
		if raw, err := p.readPartLocked(mainPart); err == nil {
			sc := acquireXMLScannerWithDepth(raw, p.maxDepthLocked())
			for sc.next() {
				if sc.kind == xmlStart || sc.kind == xmlSelfClose {
					switch string(sc.localName()) {
					case "document":
						format = FormatDOCX
					case "workbook":
						format = FormatXLSX
					case "presentation", "sld":
						format = FormatPPTX
					}
					break
				}
			}
			releaseXMLScanner(sc)
		}
	}
	if format == "" {
		switch {
		case strings.HasPrefix(norm, "word/"):
			format = FormatDOCX
		case strings.HasPrefix(norm, "xl/"):
			format = FormatXLSX
		case strings.HasPrefix(norm, "ppt/"):
			format = FormatPPTX
		}
	}
	return mainPart, format
}

// repairFindAttrValueSpan 在原始XML开始标签字节区间内精准定位指定无前缀属性的引号内值起止偏移及属性插入点
// 入参: data XML原始字节, tagStart 标签起始'<'偏移, tagEnd 标签结束'>'之后偏移, attrName 精确无前缀属性名
// 返回: int 值起始偏移, int 值结束偏移, int 闭合前插入偏移, bool 是否找到该属性
func repairFindAttrValueSpan(data []byte, tagStart, tagEnd int, attrName string) (int, int, int, bool) {
	if tagStart < 0 || tagEnd > len(data) || tagStart >= tagEnd || data[tagStart] != '<' {
		return 0, 0, 0, false
	}
	insertPos := tagEnd - 1
	if insertPos > tagStart && data[insertPos] == '>' {
		if insertPos-1 > tagStart && data[insertPos-1] == '/' {
			insertPos--
		}
	}
	i := tagStart + 1
	for i < tagEnd && !isXMLSpace(data[i]) && data[i] != '>' && data[i] != '/' {
		i++
	}
	want := []byte(attrName)
	for i < tagEnd {
		for i < tagEnd && isXMLSpace(data[i]) {
			i++
		}
		if i >= tagEnd || data[i] == '>' || data[i] == '/' {
			break
		}
		anStart := i
		for i < tagEnd && !isXMLSpace(data[i]) && data[i] != '=' && data[i] != '>' && data[i] != '/' {
			i++
		}
		an := data[anStart:i]
		for i < tagEnd && isXMLSpace(data[i]) {
			i++
		}
		if i >= tagEnd || data[i] != '=' {
			continue
		}
		i++
		for i < tagEnd && isXMLSpace(data[i]) {
			i++
		}
		vStart := i
		vEnd := i
		if i < tagEnd && (data[i] == '"' || data[i] == '\'') {
			q := data[i]
			i++
			vStart = i
			for i < tagEnd && data[i] != q {
				i++
			}
			vEnd = i
			if i < tagEnd {
				i++
			}
		} else {
			for i < tagEnd && !isXMLSpace(data[i]) && data[i] != '>' && data[i] != '/' {
				i++
			}
			vEnd = i
		}
		if bytes.Equal(an, want) {
			return vStart, vEnd, insertPos, true
		}
	}
	return 0, 0, insertPos, false
}

// repairApplyByteEdits 按升序不重叠区间将字节级替换精确应用至XML原文并保持其余字节完全不变
// 入参: data XML原始字节, edits 按start升序排列的替换列表
// 返回: []byte 替换后的新XML字节切片
func repairApplyByteEdits(data []byte, edits []opcRepairByteEdit) []byte {
	if len(edits) == 0 {
		return data
	}
	delta := 0
	for _, e := range edits {
		delta += len(e.repl) - (e.end - e.start)
	}
	out := make([]byte, 0, len(data)+delta)
	prev := 0
	for _, e := range edits {
		if e.start < prev || e.end > len(data) || e.start > e.end {
			continue
		}
		out = append(out, data[prev:e.start]...)
		out = append(out, e.repl...)
		prev = e.end
	}
	out = append(out, data[prev:]...)
	return out
}

// repairAllocUniqueUint64ID 在闭区间[minID,maxID]内按游标优先与空洞回绕扫描分配首个未占用的唯一ID并防止上界溢出
// 入参: minID 合法最小ID, maxID 合法最大ID, cursor 分配起始游标指针, used 全量已占用集合, seen 本轮已登记集合
// 返回: uint64 新分配的唯一ID, bool 是否分配成功
func repairAllocUniqueUint64ID(minID, maxID uint64, cursor *uint64, used, seen map[uint64]bool) (uint64, bool) {
	if minID > maxID {
		return 0, false
	}
	start := minID
	if cursor != nil && *cursor >= minID && *cursor <= maxID {
		start = *cursor
	}
	for cand := start; ; cand++ {
		if !used[cand] && !seen[cand] {
			used[cand] = true
			seen[cand] = true
			if cursor != nil {
				if cand < maxID {
					*cursor = cand + 1
				} else {
					*cursor = minID
				}
			}
			return cand, true
		}
		if cand == maxID {
			break
		}
	}
	for cand := minID; cand < start; cand++ {
		if !used[cand] && !seen[cand] {
			used[cand] = true
			seen[cand] = true
			if cursor != nil {
				*cursor = cand + 1
			}
			return cand, true
		}
	}
	return 0, false
}

// repairWorkbookSheetIDsLocked 字节级就地修复xl/workbook.xml中重复或非法的sheetId属性并保持XML其余字节原样不变
// 入参: p 目标OPCPackage, wbPart 工作簿部件路径, actions 修复动作输出切片指针
// 返回: bool 是否发生修改
func repairWorkbookSheetIDsLocked(p *OPCPackage, wbPart string, actions *[]RepairAction) bool {
	wbNorm := normalizeOPCPartName(wbPart)
	pt, ok := p.parts[wbNorm]
	if !ok || pt == nil {
		return false
	}
	raw, err := p.readPartLocked(wbPart)
	if err != nil || len(raw) == 0 {
		return false
	}
	sc := acquireXMLScannerWithDepth(raw, p.maxDepthLocked())
	defer releaseXMLScanner(sc)
	var refs []opcRepairSheetRef
	inSheets := false
	sheetsDepth := 0
	for sc.next() {
		if sc.kind == xmlEnd && inSheets && sc.depth == sheetsDepth && sc.isLocal("sheets") {
			inSheets = false
			continue
		}
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.isLocal("sheets") {
			if sc.kind == xmlStart {
				inSheets = true
				sheetsDepth = sc.depth
			}
			continue
		}
		if !inSheets || sc.depth != sheetsDepth+1 || !sc.isLocal("sheet") {
			continue
		}
		vStart, vEnd, insertPos, found := repairFindAttrValueSpan(raw, sc.tagStart, sc.pos, "sheetId")
		ref := opcRepairSheetRef{
			name:      strings.TrimSpace(sc.attrValue("name")),
			hasAttr:   found,
			start:     vStart,
			end:       vEnd,
			insertPos: insertPos,
		}
		if found {
			ref.rawID = strings.TrimSpace(decodeXMLText(raw[vStart:vEnd]))
			if v, perr := strconv.ParseUint(ref.rawID, 10, 64); perr == nil && v >= 1 && v <= repairMaxUint32 {
				ref.val = v
				ref.valid = true
			}
		}
		refs = append(refs, ref)
	}
	if len(refs) == 0 {
		return false
	}
	used := make(map[uint64]bool, len(refs))
	maxSafeID := uint64(0)
	for _, r := range refs {
		if r.valid {
			used[r.val] = true
			if r.val <= repairMaxSafeSheetID && r.val > maxSafeID {
				maxSafeID = r.val
			}
		}
	}
	safeCursor := uint64(1)
	if maxSafeID > 0 && maxSafeID < repairMaxSafeSheetID {
		safeCursor = maxSafeID + 1
	}
	highCursor := repairMaxSafeSheetID + 1
	seen := make(map[uint64]bool, len(refs))
	var edits []opcRepairByteEdit
	for _, r := range refs {
		if r.valid && !seen[r.val] {
			seen[r.val] = true
			continue
		}
		cand, allocOK := repairAllocUniqueUint64ID(1, repairMaxSafeSheetID, &safeCursor, used, seen)
		if !allocOK {
			cand, allocOK = repairAllocUniqueUint64ID(repairMaxSafeSheetID+1, repairMaxUint32, &highCursor, used, seen)
		}
		if !allocOK {
			continue
		}
		newID := strconv.FormatUint(cand, 10)
		if r.hasAttr {
			edits = append(edits, opcRepairByteEdit{start: r.start, end: r.end, repl: []byte(newID)})
		} else {
			edits = append(edits, opcRepairByteEdit{start: r.insertPos, end: r.insertPos, repl: []byte(` sheetId="` + newID + `"`)})
		}
		*actions = append(*actions, RepairAction{
			Code:    repairCodeFixedSheetID,
			Part:    pt.name,
			Message: fmt.Sprintf("修正工作表%q的sheetId: %q -> %s", r.name, r.rawID, newID),
		})
	}
	if len(edits) == 0 {
		return false
	}
	pt.data = repairApplyByteEdits(raw, edits)
	pt.modified = true
	return true
}

// repairPresentationSlideIDsLocked 字节级就地修复ppt/presentation.xml中重复或非法的sldId与sldMasterId属性并保持XML其余字节原样不变
// 入参: p 目标OPCPackage, presPart 演示文稿部件路径, actions 修复动作输出切片指针
// 返回: bool 是否发生修改
func repairPresentationSlideIDsLocked(p *OPCPackage, presPart string, actions *[]RepairAction) bool {
	presNorm := normalizeOPCPartName(presPart)
	pt, ok := p.parts[presNorm]
	if !ok || pt == nil {
		return false
	}
	raw, err := p.readPartLocked(presPart)
	if err != nil || len(raw) == 0 {
		return false
	}
	sc := acquireXMLScannerWithDepth(raw, p.maxDepthLocked())
	defer releaseXMLScanner(sc)
	var refs []opcRepairSlideRef
	inSldLst := false
	sldLstDepth := 0
	inMasterLst := false
	masterLstDepth := 0
	for sc.next() {
		if sc.kind == xmlEnd {
			if inSldLst && sc.depth == sldLstDepth && sc.isLocal("sldIdLst") {
				inSldLst = false
			}
			if inMasterLst && sc.depth == masterLstDepth && sc.isLocal("sldMasterIdLst") {
				inMasterLst = false
			}
			continue
		}
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.isLocal("sldIdLst") {
			if sc.kind == xmlStart {
				inSldLst = true
				sldLstDepth = sc.depth
			}
			continue
		}
		if sc.isLocal("sldMasterIdLst") {
			if sc.kind == xmlStart {
				inMasterLst = true
				masterLstDepth = sc.depth
			}
			continue
		}
		if inSldLst && sc.depth == sldLstDepth+1 && sc.isLocal("sldId") {
			vStart, vEnd, insertPos, found := repairFindAttrValueSpan(raw, sc.tagStart, sc.pos, "id")
			ref := opcRepairSlideRef{
				hasAttr:   found,
				start:     vStart,
				end:       vEnd,
				insertPos: insertPos,
			}
			if found {
				ref.rawID = strings.TrimSpace(decodeXMLText(raw[vStart:vEnd]))
				if v, perr := strconv.ParseUint(ref.rawID, 10, 64); perr == nil && v >= pptxMinSlideID && v <= pptxMaxSlideID {
					ref.val = v
					ref.valid = true
				}
			}
			refs = append(refs, ref)
			continue
		}
		if inMasterLst && sc.depth == masterLstDepth+1 && sc.isLocal("sldMasterId") {
			vStart, vEnd, insertPos, found := repairFindAttrValueSpan(raw, sc.tagStart, sc.pos, "id")
			if !found {
				continue
			}
			ref := opcRepairSlideRef{
				isMaster:  true,
				hasAttr:   true,
				start:     vStart,
				end:       vEnd,
				insertPos: insertPos,
				rawID:     strings.TrimSpace(decodeXMLText(raw[vStart:vEnd])),
			}
			if v, perr := strconv.ParseUint(ref.rawID, 10, 64); perr == nil && v >= 1 && v <= repairMaxUint32 {
				ref.val = v
				ref.valid = true
			}
			refs = append(refs, ref)
		}
	}
	if len(refs) == 0 {
		return false
	}
	usedSlide := make(map[uint64]bool, len(refs))
	maxSlideID := uint64(0)
	usedMaster := make(map[uint64]bool)
	maxMasterID := uint64(0)
	for _, r := range refs {
		if r.isMaster {
			if r.valid {
				usedMaster[r.val] = true
				if r.val >= repairMinSlideMasterID && r.val > maxMasterID {
					maxMasterID = r.val
				}
			}
		} else if r.valid {
			usedSlide[r.val] = true
			if r.val > maxSlideID {
				maxSlideID = r.val
			}
		}
	}
	slideCursor := uint64(pptxMinSlideID)
	if maxSlideID >= pptxMinSlideID && maxSlideID < pptxMaxSlideID {
		slideCursor = maxSlideID + 1
	}
	masterCursor := repairMinSlideMasterID
	if maxMasterID >= repairMinSlideMasterID && maxMasterID < repairMaxUint32 {
		masterCursor = maxMasterID + 1
	}
	seenSlide := make(map[uint64]bool, len(refs))
	seenMaster := make(map[uint64]bool)
	var edits []opcRepairByteEdit
	for _, r := range refs {
		if r.isMaster {
			if r.valid && !seenMaster[r.val] {
				seenMaster[r.val] = true
				continue
			}
			cand, allocOK := repairAllocUniqueUint64ID(repairMinSlideMasterID, repairMaxUint32, &masterCursor, usedMaster, seenMaster)
			if !allocOK {
				continue
			}
			newID := strconv.FormatUint(cand, 10)
			edits = append(edits, opcRepairByteEdit{start: r.start, end: r.end, repl: []byte(newID)})
			*actions = append(*actions, RepairAction{
				Code:    repairCodeFixedSlideID,
				Part:    pt.name,
				Message: fmt.Sprintf("修正幻灯片母版sldMasterId: %q -> %s", r.rawID, newID),
			})
			continue
		}
		if r.valid && !seenSlide[r.val] {
			seenSlide[r.val] = true
			continue
		}
		cand, allocOK := repairAllocUniqueUint64ID(pptxMinSlideID, pptxMaxSlideID, &slideCursor, usedSlide, seenSlide)
		if !allocOK {
			continue
		}
		newID := strconv.FormatUint(cand, 10)
		if r.hasAttr {
			edits = append(edits, opcRepairByteEdit{start: r.start, end: r.end, repl: []byte(newID)})
		} else {
			edits = append(edits, opcRepairByteEdit{start: r.insertPos, end: r.insertPos, repl: []byte(` id="` + newID + `"`)})
		}
		*actions = append(*actions, RepairAction{
			Code:    repairCodeFixedSlideID,
			Part:    pt.name,
			Message: fmt.Sprintf("修正幻灯片sldId: %q -> %s", r.rawID, newID),
		})
	}
	if len(edits) == 0 {
		return false
	}
	pt.data = repairApplyByteEdits(raw, edits)
	pt.modified = true
	return true
}

// repairDuplicateIDsLocked 在持有p.mu写锁的前提下修复XLSX重复/非法sheetId与PPTX重复/非法sldId
// 入参: ctx 取消上下文, p 目标OPCPackage, actions 修复动作输出切片指针
// 返回: bool 是否发生修改, error 取消错误
func repairDuplicateIDsLocked(ctx context.Context, p *OPCPackage, actions *[]RepairAction) (bool, error) {
	if err := ctx.Err(); err != nil {
		return false, err
	}
	mainPart, format := repairFindMainPartLocked(p)
	modified := false
	wbPart := ""
	if format == FormatXLSX && mainPart != "" {
		wbPart = mainPart
	} else if pt, ok := p.parts["xl/workbook.xml"]; ok && pt != nil {
		wbPart = pt.name
	}
	if wbPart != "" && repairWorkbookSheetIDsLocked(p, wbPart, actions) {
		modified = true
	}
	if err := ctx.Err(); err != nil {
		return modified, err
	}
	presPart := ""
	if format == FormatPPTX && mainPart != "" && !strings.HasPrefix(normalizeOPCPartName(mainPart), "ppt/slides/") {
		presPart = mainPart
	} else if pt, ok := p.parts["ppt/presentation.xml"]; ok && pt != nil {
		presPart = pt.name
	}
	if presPart != "" && repairPresentationSlideIDsLocked(p, presPart, actions) {
		modified = true
	}
	return modified, nil
}

// repairCollectWorkbookSheetsLocked 从工作簿XML及其关系表收集有效sheetId到工作表部件路径的映射
// 入参: p 目标OPCPackage, wbPart 工作簿部件路径
// 返回: map[int]string sheetId到工作表部件路径映射
func repairCollectWorkbookSheetsLocked(p *OPCPackage, wbPart string) map[int]string {
	out := make(map[int]string)
	raw, err := p.readPartLocked(wbPart)
	if err != nil || len(raw) == 0 {
		return out
	}
	wbNorm := normalizeOPCPartName(wbPart)
	relMap := make(map[string]opcRel)
	if rs, ok := p.rels[wbNorm]; ok && rs != nil && !rs.deleted {
		for _, r := range rs.rels {
			if r.ID != "" {
				relMap[r.ID] = r
			}
		}
	}
	sc := acquireXMLScannerWithDepth(raw, p.maxDepthLocked())
	defer releaseXMLScanner(sc)
	for sc.next() {
		if (sc.kind != xmlStart && sc.kind != xmlSelfClose) || !sc.isLocal("sheet") {
			continue
		}
		sidStr := strings.TrimSpace(sc.attrValue("sheetId"))
		sid, perr := strconv.Atoi(sidStr)
		if perr != nil || sid <= 0 {
			continue
		}
		sheetPath := ""
		if rid := validateRelAttrID(sc.attrs, sc.resolvePrefixBytes); rid != "" {
			if rel, ok := relMap[rid]; ok && !strings.EqualFold(rel.TargetMode, "External") {
				if tgt := resolveOPCRelTargetPath(wbPart, rel.Target); tgt != "" {
					if pt, exists := p.parts[tgt]; exists && pt != nil {
						sheetPath = pt.name
					}
				}
			}
		}
		out[sid] = sheetPath
	}
	return out
}

// repairCheckWorksheetFormulasLocked 在持有p.mu锁的前提下流式检查工作表部件中calcChain引用的单元格是否均真实包含公式（兼容省略r属性单元格且不吞读表错误）
// 入参: ctx 取消上下文, p 目标OPCPackage, sheetPath 工作表部件路径, needed 待校验单元格坐标集合
// 返回: bool 目标单元格是否全部含公式, error 取消或读取错误
func repairCheckWorksheetFormulasLocked(ctx context.Context, p *OPCPackage, sheetPath string, needed map[opcRepairCellCoord]bool) (bool, error) {
	if len(needed) == 0 {
		return true, nil
	}
	norm := normalizeOPCPartName(sheetPath)
	pt, ok := p.parts[norm]
	if !ok || pt == nil {
		return false, nil
	}
	var rc io.ReadCloser
	if !pt.modified && p.srcPkg != nil {
		r, err := p.srcPkg.openPart(pt.name)
		if err != nil {
			return false, err
		}
		rc = r
	} else if !pt.modified && pt.rawZip != nil && pt.rawIdx >= 0 {
		r, err := pt.rawZip.open(pt.rawIdx, 0)
		if err != nil {
			return false, err
		}
		rc = r
	} else {
		data, err := p.readPartLocked(sheetPath)
		if err != nil {
			return false, err
		}
		rc = io.NopCloser(bytes.NewReader(data))
	}
	closed := false
	defer func() {
		if !closed {
			_ = rc.Close()
		}
	}()
	ssc := newXMLStreamScanner(rc)
	maxDepth := p.maxDepthLocked()
	if maxDepth < 0 {
		ssc.maxDepth = -1
		ssc.maxNSStack = -1
	} else if maxDepth > 0 {
		ssc.maxDepth = maxDepth
	}
	matched := make(map[opcRepairCellCoord]bool, len(needed))
	inRow := false
	curRow := -1
	nextCol := 0
	inCell := false
	curCoord := opcRepairCellCoord{}
	curValid := false
	steps := 0
	for ssc.next() {
		steps++
		if steps&1023 == 0 {
			if err := ctx.Err(); err != nil {
				return false, err
			}
		}
		if ssc.kind == xmlEnd {
			if ssc.isLocal("c") {
				inCell = false
				curValid = false
			} else if ssc.isLocal("row") {
				inRow = false
			}
			continue
		}
		if ssc.kind != xmlStart && ssc.kind != xmlSelfClose {
			continue
		}
		loc := string(ssc.localName())
		if loc == "row" {
			if rStr := strings.TrimSpace(ssc.attrValue("r")); rStr != "" {
				if rv, rerr := strconv.Atoi(rStr); rerr == nil && rv >= 1 {
					curRow = rv - 1
				} else {
					curRow++
				}
			} else {
				curRow++
			}
			nextCol = 0
			inRow = ssc.kind == xmlStart
			continue
		}
		if loc == "c" {
			inCell = ssc.kind == xmlStart
			curValid = false
			if ref := strings.TrimSpace(ssc.attrValue("r")); ref != "" {
				if r, c, rok := xlsxParseCellRef(ref); rok {
					curCoord = opcRepairCellCoord{row: r, col: c}
					curRow = r
					nextCol = c + 1
					curValid = true
				}
			} else if inRow && curRow >= 0 {
				curCoord = opcRepairCellCoord{row: curRow, col: nextCol}
				nextCol++
				curValid = true
			}
			continue
		}
		if inCell && loc == "f" {
			if curValid && needed[curCoord] {
				matched[curCoord] = true
			}
			if rngRaw := strings.TrimSpace(ssc.attrValue("ref")); rngRaw != "" {
				if rng, rok := xlsxParseRangeRef(rngRaw); rok {
					for coord := range needed {
						if coord.row >= rng.StartRow && coord.row <= rng.EndRow && coord.col >= rng.StartCol && coord.col <= rng.EndCol {
							matched[coord] = true
						}
					}
				}
			}
			if len(matched) == len(needed) {
				return true, nil
			}
		}
	}
	serr := ssc.err()
	closed = true
	cerr := rc.Close()
	if serr != nil {
		return false, serr
	}
	if cerr != nil {
		return false, cerr
	}
	return len(matched) == len(needed), nil
}

// repairCalcChainLocked 在持有p.mu写锁的前提下检测并清理损坏或失效的xl/calcChain.xml及其工作簿关系
// 入参: ctx 取消上下文, p 目标OPCPackage, actions 修复动作输出切片指针
// 返回: bool 是否清理了calcChain, string 被清理的calcChain规范路径, error 取消错误
func repairCalcChainLocked(ctx context.Context, p *OPCPackage, actions *[]RepairAction) (bool, string, error) {
	if err := ctx.Err(); err != nil {
		return false, "", err
	}
	mainPart, format := repairFindMainPartLocked(p)
	wbPart := ""
	if format == FormatXLSX && mainPart != "" {
		wbPart = mainPart
	} else if pt, ok := p.parts["xl/workbook.xml"]; ok && pt != nil {
		wbPart = pt.name
	}
	if wbPart == "" {
		return false, "", nil
	}
	wbNorm := normalizeOPCPartName(wbPart)
	ccPath := ""
	if rs, ok := p.rels[wbNorm]; ok && rs != nil && !rs.deleted {
		for _, r := range rs.rels {
			if matchRelType(r.Type, xlsxRelCalcChain) && !strings.EqualFold(r.TargetMode, "External") {
				if tgt := resolveOPCRelTargetPath(wbPart, r.Target); tgt != "" {
					if pt, exists := p.parts[tgt]; exists && pt != nil {
						ccPath = pt.name
						break
					}
				}
			}
		}
	}
	if ccPath == "" {
		if pt, ok := p.parts["xl/calcchain.xml"]; ok && pt != nil {
			ccPath = pt.name
		}
	}
	if ccPath == "" {
		return false, "", nil
	}
	ccNorm := normalizeOPCPartName(ccPath)
	brokenReason := ""
	ccData, rerr := p.readPartLocked(ccPath)
	if rerr != nil || len(bytes.TrimSpace(ccData)) == 0 {
		brokenReason = "计算链内容不可读或为空"
	} else if werr := validateStrictXMLBytes(ccData, p.maxDepthLocked()); werr != nil {
		brokenReason = fmt.Sprintf("XML语法损坏: %v", werr)
	}
	sheetMap := repairCollectWorkbookSheetsLocked(p, wbPart)
	refsBySheet := make(map[int]map[opcRepairCellCoord]bool)
	if brokenReason == "" {
		sc := acquireXMLScannerWithDepth(ccData, p.maxDepthLocked())
		hasRoot := false
		cCount := 0
		lastSheetID := 0
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			if sc.depth == 1 {
				if sc.isLocal("calcChain") {
					hasRoot = true
				} else {
					brokenReason = fmt.Sprintf("根元素应为calcChain而非%q", string(sc.rawName))
					break
				}
				continue
			}
			if !sc.isLocal("c") {
				continue
			}
			cCount++
			refStr := strings.TrimSpace(sc.attrValue("r"))
			row, col, rok := xlsxParseCellRef(refStr)
			if !rok {
				brokenReason = fmt.Sprintf("含非法单元格引用r=%q", refStr)
				break
			}
			sid := lastSheetID
			if rawI, hasI := sc.attrString("i"); hasI {
				v, perr := strconv.Atoi(strings.TrimSpace(rawI))
				if perr != nil || v <= 0 {
					brokenReason = fmt.Sprintf("含非法sheetId属性i=%q", rawI)
					break
				}
				sid = v
				lastSheetID = v
			}
			if sid <= 0 {
				brokenReason = fmt.Sprintf("条目r=%q缺少有效sheetId", refStr)
				break
			}
			if _, exists := sheetMap[sid]; !exists {
				brokenReason = fmt.Sprintf("引用了不存在的sheetId=%d", sid)
				break
			}
			sheetRefs := refsBySheet[sid]
			if sheetRefs == nil {
				sheetRefs = make(map[opcRepairCellCoord]bool)
				refsBySheet[sid] = sheetRefs
			}
			coord := opcRepairCellCoord{row: row, col: col}
			if sheetRefs[coord] {
				brokenReason = fmt.Sprintf("存在重复计算链条目(sheetId=%d, r=%s)", sid, refStr)
				break
			}
			sheetRefs[coord] = true
		}
		releaseXMLScanner(sc)
		if brokenReason == "" && !hasRoot {
			brokenReason = "缺少合法calcChain根元素"
		} else if brokenReason == "" && cCount == 0 {
			brokenReason = "计算链不包含任何公式条目"
		}
	}
	if brokenReason == "" {
		sheetIDs := make([]int, 0, len(refsBySheet))
		for sid := range refsBySheet {
			sheetIDs = append(sheetIDs, sid)
		}
		sort.Ints(sheetIDs)
		for _, sid := range sheetIDs {
			if err := ctx.Err(); err != nil {
				return false, "", err
			}
			sp := sheetMap[sid]
			if sp == "" {
				brokenReason = fmt.Sprintf("sheetId=%d未绑定有效工作表部件", sid)
				break
			}
			allFormulas, ferr := repairCheckWorksheetFormulasLocked(ctx, p, sp, refsBySheet[sid])
			if ferr != nil {
				return false, "", ferr
			}
			if !allFormulas {
				brokenReason = fmt.Sprintf("sheetId=%d中存在无公式单元格引用", sid)
				break
			}
		}
	}
	if brokenReason == "" {
		return false, "", nil
	}
	delete(p.parts, ccNorm)
	if rs, ok := p.rels[ccNorm]; ok && rs != nil {
		rs.rels = nil
		rs.modified = true
		rs.deleted = true
	}
	if rs, ok := p.rels[wbNorm]; ok && rs != nil && !rs.deleted && len(rs.rels) > 0 {
		kept := make([]opcRel, 0, len(rs.rels))
		for _, r := range rs.rels {
			if matchRelType(r.Type, xlsxRelCalcChain) {
				continue
			}
			if !strings.EqualFold(r.TargetMode, "External") && resolveOPCRelTargetPath(wbPart, r.Target) == ccNorm {
				continue
			}
			kept = append(kept, r)
		}
		if len(kept) != len(rs.rels) {
			rs.rels = kept
			rs.modified = true
			rs.deleted = len(kept) == 0
		}
	}
	*actions = append(*actions, RepairAction{
		Code:    repairCodeRemovedBrokenCalcChain,
		Part:    ccPath,
		Message: fmt.Sprintf("清理损坏或失效的计算链部件%s: %s", ccPath, brokenReason),
	})
	return true, ccNorm, nil
}

// repairMatchPrefixXML 判断小写文件名是否满足指定前缀与.xml后缀
// 入参: base 小写文件名, prefix 期望前缀
// 返回: bool 是否匹配
func repairMatchPrefixXML(base, prefix string) bool {
	return strings.HasPrefix(base, prefix) && strings.HasSuffix(base, ".xml")
}

// repairIsModernPPTCommentsLocked 判断PPTX批注XML部件是否为Office 2018现代批注格式
// 入参: p 目标OPCPackage, partName 批注部件路径
// 返回: bool 是否为现代批注部件
func repairIsModernPPTCommentsLocked(p *OPCPackage, partName string) bool {
	norm := validatePartKey(partName)
	if strings.Contains(path.Base(norm), "moderncomment") {
		return true
	}
	for _, rs := range p.rels {
		if rs == nil || rs.deleted {
			continue
		}
		for _, r := range rs.rels {
			if matchRelType(r.Type, pptxRelTypeModernComments) && !strings.EqualFold(r.TargetMode, "External") {
				if resolveOPCRelTargetPath(rs.sourcePart, r.Target) == norm {
					return true
				}
			}
		}
	}
	if raw, err := p.readPartLocked(partName); err == nil {
		sc := acquireXMLScannerWithDepth(raw, p.maxDepthLocked())
		defer releaseXMLScanner(sc)
		for sc.next() {
			if sc.kind == xmlStart || sc.kind == xmlSelfClose {
				return sc.namespaceURI() == pptxNSP188
			}
		}
	}
	return false
}

// repairInferPartContentTypeLocked 按OOXML标准路径约定与主文档信息推断已知部件的精确MIME内容类型
// 入参: p 目标OPCPackage, partName 部件路径, mainNorm 主文档规范化路径
// 返回: string 精确标准MIME内容类型，未知部件返回空串
func repairInferPartContentTypeLocked(p *OPCPackage, partName, mainNorm string) string {
	norm := validatePartKey(partName)
	if norm == "" {
		return ""
	}
	dir := path.Dir(norm)
	base := path.Base(norm)
	switch norm {
	case "word/document.xml":
		if _, hasVBA := p.parts["word/vbaproject.bin"]; hasVBA {
			return ctWordMacro
		}
		return ctWordMain
	case "xl/workbook.xml":
		if _, hasVBA := p.parts["xl/vbaproject.bin"]; hasVBA {
			return ctExcelMacro
		}
		return ctExcelMain
	case "ppt/presentation.xml":
		if _, hasVBA := p.parts["ppt/vbaproject.bin"]; hasVBA {
			return ctPPTMacro
		}
		return ctPPTMain
	case "docprops/core.xml":
		return ctCoreProps
	case "docprops/app.xml":
		return ctExtProps
	case "docprops/custom.xml":
		return ctCustomProps
	case "_xmlsignatures/origin.sigs":
		return ctDigSigOrigin
	case "word/styles.xml":
		return docxCTStyles
	case "word/numbering.xml":
		return docxCTNumbering
	case "word/settings.xml":
		return docxCTSettings
	case "word/websettings.xml":
		return docxCTWebSettings
	case "word/fonttable.xml":
		return docxCTFontTable
	case "word/footnotes.xml":
		return docxCTFootnotes
	case "word/endnotes.xml":
		return docxCTEndnotes
	case "word/comments.xml":
		return docxCTComments
	case "word/commentsextended.xml":
		return docxCTCommentsExtended
	case "word/commentsids.xml":
		return docxCTCommentsIDs
	case "word/commentsextensible.xml":
		return docxCTCommentsExtensible
	case "word/tasks.xml":
		return docxCTTasks
	case "word/people.xml":
		return docxCTPeople
	case "word/glossary/document.xml":
		return docxCTGlossary
	case "word/vbaproject.bin", "xl/vbaproject.bin", "ppt/vbaproject.bin":
		return ctVBAProject
	case "word/vbadata.xml":
		return repairCTWordVBAData
	case "xl/styles.xml":
		return xlsxCTStyles
	case "xl/sharedstrings.xml":
		return xlsxCTSharedStrings
	case "xl/calcchain.xml":
		return xlsxCTCalcChain
	case "xl/connections.xml":
		return xlsxCTConnections
	case "xl/metadata.xml":
		return xlsxCTMetadata
	case "ppt/commentauthors.xml":
		return pptxCTCommentAuthors
	case "ppt/authors.xml":
		return pptxCTModernAuthors
	case "ppt/presprops.xml":
		return pptxCTPresProps
	case "ppt/viewprops.xml":
		return pptxCTViewProps
	case "ppt/tablestyles.xml":
		return pptxCTTableStyles
	}
	if norm == mainNorm {
		_, fmtKind := repairFindMainPartLocked(p)
		switch fmtKind {
		case FormatDOCX:
			if _, hasVBA := p.parts["word/vbaproject.bin"]; hasVBA {
				return ctWordMacro
			}
			return ctWordMain
		case FormatXLSX:
			if _, hasVBA := p.parts["xl/vbaproject.bin"]; hasVBA {
				return ctExcelMacro
			}
			return ctExcelMain
		case FormatPPTX:
			if strings.HasPrefix(norm, "ppt/slides/") {
				return ctPPTSlide
			}
			if _, hasVBA := p.parts["ppt/vbaproject.bin"]; hasVBA {
				return ctPPTMacro
			}
			return ctPPTMain
		}
	}
	switch dir {
	case "word":
		if repairMatchPrefixXML(base, "header") {
			return docxCTHeader
		}
		if repairMatchPrefixXML(base, "footer") {
			return docxCTFooter
		}
	case "xl":
		if repairMatchPrefixXML(base, "comments") {
			return xlsxCTComments
		}
	case "xl/worksheets":
		if repairMatchPrefixXML(base, "sheet") {
			return xlsxCTWorksheet
		}
	case "xl/chartsheets":
		if repairMatchPrefixXML(base, "sheet") {
			return xlsxCTChartsheet
		}
	case "xl/macrosheets":
		if repairMatchPrefixXML(base, "sheet") {
			return repairCTExcelMacroSheet
		}
	case "xl/dialogsheets":
		if repairMatchPrefixXML(base, "sheet") {
			return repairCTExcelDialogSheet
		}
	case "xl/threadedcomments":
		if strings.HasSuffix(base, ".xml") {
			return xlsxCTThreadedComments
		}
	case "xl/persons":
		if strings.HasSuffix(base, ".xml") {
			return xlsxCTPersons
		}
	case "xl/tables":
		if repairMatchPrefixXML(base, "table") {
			return xlsxCTTable
		}
	case "xl/pivottables":
		if strings.HasSuffix(base, ".xml") {
			return xlsxCTPivotTable
		}
	case "xl/pivotcache":
		if repairMatchPrefixXML(base, "pivotcachedefinition") {
			return xlsxCTPivotCacheDef
		}
		if repairMatchPrefixXML(base, "pivotcacherecords") {
			return xlsxCTPivotCacheRecords
		}
	case "xl/namedsheetviews":
		if strings.HasSuffix(base, ".xml") {
			return xlsxCTSheetViews
		}
	case "xl/externallinks":
		if repairMatchPrefixXML(base, "externallink") {
			return xlsxCTExternalLink
		}
	case "xl/querytables":
		if repairMatchPrefixXML(base, "querytable") {
			return xlsxCTQueryTable
		}
	case "xl/slicers":
		if repairMatchPrefixXML(base, "slicer") {
			return xlsxCTSlicer
		}
	case "xl/slicercaches":
		if repairMatchPrefixXML(base, "slicercache") {
			return xlsxCTSlicerCache
		}
	case "xl/timelines":
		if repairMatchPrefixXML(base, "timeline") {
			return xlsxCTTimeline
		}
	case "xl/timelinecaches":
		if repairMatchPrefixXML(base, "timelinecache") {
			return xlsxCTTimelineCache
		}
	case "xl/ctrlprops":
		if repairMatchPrefixXML(base, "ctrlprop") {
			return xlsxCTCtrlProp
		}
	case "xl/drawings":
		if repairMatchPrefixXML(base, "drawing") {
			return xlsxCTDrawing
		}
	case "ppt/slides":
		if repairMatchPrefixXML(base, "slide") {
			return pptxCTSlide
		}
	case "ppt/slidelayouts":
		if strings.HasSuffix(base, ".xml") {
			return pptxCTSlideLayout
		}
	case "ppt/slidemasters":
		if strings.HasSuffix(base, ".xml") {
			return pptxCTSlideMaster
		}
	case "ppt/notesslides":
		if strings.HasSuffix(base, ".xml") {
			return pptxCTNotesSlide
		}
	case "ppt/notesmasters":
		if strings.HasSuffix(base, ".xml") {
			return pptxCTNotesMaster
		}
	case "ppt/handoutmasters":
		if strings.HasSuffix(base, ".xml") {
			return pptxCTHandoutMaster
		}
	case "ppt/comments":
		if strings.HasSuffix(base, ".xml") {
			if repairIsModernPPTCommentsLocked(p, partName) {
				return pptxCTModernComments
			}
			return pptxCTComments
		}
	case "customxml":
		if repairMatchPrefixXML(base, "itemprops") {
			return ctCustomXMLProps
		}
	case "_xmlsignatures":
		if repairMatchPrefixXML(base, "sig") {
			return ctDigSigXML
		}
	}
	slashed := "/" + norm
	if strings.Contains(slashed, "/theme/") {
		if repairMatchPrefixXML(base, "themeoverride") {
			return pptxCTThemeOverride
		}
		if repairMatchPrefixXML(base, "theme") {
			return docxCTTheme
		}
	}
	if strings.Contains(slashed, "/charts/") {
		if repairMatchPrefixXML(base, "chartex") {
			return repairCTChartEx
		}
		if repairMatchPrefixXML(base, "chart") {
			return repairCTChart
		}
		if repairMatchPrefixXML(base, "style") {
			return docxCTChartStyle
		}
		if repairMatchPrefixXML(base, "colors") {
			return docxCTChartColorStyle
		}
	}
	if strings.Contains(slashed, "/diagrams/") {
		if repairMatchPrefixXML(base, "data") {
			return repairCTDiagramData
		}
		if repairMatchPrefixXML(base, "layout") {
			return repairCTDiagramLayout
		}
		if repairMatchPrefixXML(base, "quickstyle") {
			return repairCTDiagramStyle
		}
		if repairMatchPrefixXML(base, "colors") {
			return repairCTDiagramColors
		}
		if repairMatchPrefixXML(base, "drawing") {
			return repairCTDiagramDrawing
		}
	}
	if strings.Contains(slashed, "/activex/") {
		if repairMatchPrefixXML(base, "activex") {
			return docxCTActiveX
		}
		if strings.HasPrefix(base, "activex") && strings.HasSuffix(base, ".bin") {
			return docxCTActiveXBin
		}
	}
	return ""
}

// repairContentTypesLocked 在持有p.mu写锁的前提下补齐[Content_Types].xml映射并清理悬空Override
// 入参: ctx 取消上下文, p 目标OPCPackage, state 源包审计状态, removedCalcChain 本轮已删计算链规范键, actions 修复动作输出切片指针
// 返回: bool 是否发生修改, error 取消错误
func repairContentTypesLocked(ctx context.Context, p *OPCPackage, state *opcRepairSrcState, removedCalcChain string, actions *[]RepairAction) (bool, error) {
	if err := ctx.Err(); err != nil {
		return false, err
	}
	modified := false
	partSet := repairBuildPartSetLocked(p)
	mainPart, _ := repairFindMainPartLocked(p)
	mainNorm := validatePartKey(mainPart)
	hasActiveRels := false
	for _, rs := range p.rels {
		if rs.isActive() {
			hasActiveRels = true
			break
		}
	}
	origDefaults := make(map[string]bool)
	origOverrides := make(map[string]bool)
	hasValidOrigCT := false
	needAuditCT := p.srcPkg != nil && !state.ctAudited
	if needAuditCT {
		rawCT, rerr := p.srcPkg.readPart("[Content_Types].xml")
		if rerr != nil || validateStrictXMLBytes(rawCT, p.maxDepthLocked()) != nil {
			*actions = append(*actions, RepairAction{
				Code:    repairCodeAddedContentType,
				Part:    "[Content_Types].xml",
				Message: "重建缺失或损坏的[Content_Types].xml",
			})
			modified = true
		} else {
			sc := acquireXMLScannerWithDepth(rawCT, p.maxDepthLocked())
			const ctNS = "http://schemas.openxmlformats.org/package/2006/content-types"
			hasRoot := false
			hasMalformedEntry := false
			for sc.next() {
				if sc.kind != xmlStart && sc.kind != xmlSelfClose {
					continue
				}
				if sc.depth == 1 {
					if sc.isLocal("Types") && sc.namespaceURI() == ctNS {
						hasRoot = true
					}
					continue
				}
				if sc.isLocal("Default") {
					ext := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(sc.attrValue("Extension")), "."))
					ct := strings.TrimSpace(sc.attrValue("ContentType"))
					if ext == "" || ct == "" || origDefaults[ext] {
						hasMalformedEntry = true
						continue
					}
					origDefaults[ext] = true
				} else if sc.isLocal("Override") {
					rawPN := strings.TrimSpace(sc.attrValue("PartName"))
					ct := strings.TrimSpace(sc.attrValue("ContentType"))
					norm := canonicalOPCPartKey(rawPN)
					if rawPN == "" || ct == "" || isOPCEscapingPath(rawPN) || norm == "" {
						hasMalformedEntry = true
						continue
					}
					if !strings.HasPrefix(rawPN, "/") || origOverrides[norm] {
						hasMalformedEntry = true
					}
					origOverrides[norm] = true
					if !partSet[norm] && norm != removedCalcChain {
						*actions = append(*actions, RepairAction{
							Code:    repairCodeRemovedOrphanOverride,
							Part:    norm,
							Message: fmt.Sprintf("清理指向不存在部件的悬空Override: %s", rawPN),
						})
						modified = true
					}
				}
			}
			releaseXMLScanner(sc)
			if !hasRoot || hasMalformedEntry {
				*actions = append(*actions, RepairAction{
					Code:    repairCodeAddedContentType,
					Part:    "[Content_Types].xml",
					Message: "规范化[Content_Types].xml中的异常或重复声明",
				})
				modified = true
			} else {
				hasValidOrigCT = true
			}
			if hasValidOrigCT && hasActiveRels && !origDefaults["rels"] {
				allRelsCovered := true
				for _, rs := range p.rels {
					if !rs.isActive() {
						continue
					}
					if !origOverrides[validatePartKey(opcRelsPathFor(rs.sourcePart))] {
						allRelsCovered = false
						break
					}
				}
				if !allRelsCovered {
					p.defaults["rels"] = ctRels
					*actions = append(*actions, RepairAction{
						Code:    repairCodeAddedContentType,
						Part:    "[Content_Types].xml",
						Message: fmt.Sprintf("补齐扩展名rels默认内容类型: %s", ctRels),
					})
					modified = true
				}
			}
		}
	}
	if hasActiveRels && p.defaults["rels"] == "" {
		p.defaults["rels"] = ctRels
		*actions = append(*actions, RepairAction{
			Code:    repairCodeAddedContentType,
			Part:    "[Content_Types].xml",
			Message: fmt.Sprintf("补齐扩展名rels默认内容类型: %s", ctRels),
		})
		modified = true
	}
	partKeys := make([]string, 0, len(p.parts))
	for k := range p.parts {
		partKeys = append(partKeys, k)
	}
	sort.Strings(partKeys)
	reportedOrigXMLDefault := false
	for _, k := range partKeys {
		if err := ctx.Err(); err != nil {
			return modified, err
		}
		pt := p.parts[k]
		if pt == nil {
			continue
		}
		wantCT := repairInferPartContentTypeLocked(p, pt.name, mainNorm)
		if wantCT != "" {
			ext := strings.ToLower(strings.TrimPrefix(path.Ext(pt.name), "."))
			if !pt.hasOverride && ext != "" && strings.EqualFold(p.defaults[ext], wantCT) {
				if pt.contentType == "" {
					pt.contentType = p.defaults[ext]
				}
				continue
			}
			needsOverride := !pt.hasOverride || pt.contentType == "" || strings.EqualFold(pt.contentType, ctXML) || (strings.HasSuffix(k, ".bin") && strings.EqualFold(pt.contentType, repairCTOctetStream))
			if needsOverride {
				pt.contentType = wantCT
				pt.hasOverride = true
				*actions = append(*actions, RepairAction{
					Code:    repairCodeAddedContentType,
					Part:    pt.name,
					Message: fmt.Sprintf("为部件%s补齐标准Override内容类型: %s", pt.name, wantCT),
				})
				modified = true
				continue
			}
		}
		if pt.hasOverride && pt.contentType != "" {
			continue
		}
		ext := strings.ToLower(strings.TrimPrefix(path.Ext(pt.name), "."))
		if ext == "xml" && hasValidOrigCT && !origDefaults["xml"] && !origOverrides[validatePartKey(pt.name)] && !reportedOrigXMLDefault {
			p.defaults["xml"] = ctXML
			pt.contentType = ctXML
			reportedOrigXMLDefault = true
			*actions = append(*actions, RepairAction{
				Code:    repairCodeAddedContentType,
				Part:    "[Content_Types].xml",
				Message: fmt.Sprintf("补齐扩展名xml默认内容类型: %s", ctXML),
			})
			modified = true
			continue
		}
		if ext != "" {
			if defCT := p.defaults[ext]; defCT != "" {
				if pt.contentType == "" {
					pt.contentType = defCT
				}
				continue
			}
			newCT := repairCTOctetStream
			if stdCT, ok := opcRepairDefaultExtTypes[ext]; ok {
				newCT = stdCT
			}
			p.defaults[ext] = newCT
			pt.contentType = newCT
			*actions = append(*actions, RepairAction{
				Code:    repairCodeAddedContentType,
				Part:    "[Content_Types].xml",
				Message: fmt.Sprintf("补齐扩展名%s默认内容类型: %s", ext, newCT),
			})
			modified = true
			continue
		}
		pt.contentType = repairCTOctetStream
		pt.hasOverride = true
		*actions = append(*actions, RepairAction{
			Code:    repairCodeAddedContentType,
			Part:    pt.name,
			Message: fmt.Sprintf("为无扩展名部件%s补齐Override内容类型: %s", pt.name, repairCTOctetStream),
		})
		modified = true
	}
	if needAuditCT && ctx.Err() == nil {
		state.ctAudited = true
	}
	return modified, nil
}

// repairIsStrictWorkbookLocked 判断XLSX工作簿主部件或关系是否采用Strict OOXML变体
// 入参: p 目标OPCPackage, mainPart 工作簿主部件路径
// 返回: bool 是否为Strict OOXML工作簿
func repairIsStrictWorkbookLocked(p *OPCPackage, mainPart string) bool {
	if raw, err := p.readPartLocked(mainPart); err == nil && len(raw) > 0 {
		sc := acquireXMLScannerWithDepth(raw, p.maxDepthLocked())
		for sc.next() {
			if sc.kind == xmlStart || sc.kind == xmlSelfClose {
				if strings.EqualFold(sc.attrValue("conformance"), "strict") || strings.Contains(strings.ToLower(sc.namespaceURI()), "purl.oclc.org/ooxml/") {
					releaseXMLScanner(sc)
					return true
				}
				break
			}
		}
		releaseXMLScanner(sc)
	}
	wbNorm := normalizeOPCPartName(mainPart)
	strictPrefixLow := strings.ToLower(relPrefixStrict)
	for _, key := range []string{"", wbNorm} {
		if rs, ok := p.rels[key]; ok && rs != nil && !rs.deleted {
			for _, r := range rs.rels {
				low := strings.ToLower(r.Type)
				if strings.HasPrefix(low, strictPrefixLow) || strings.Contains(low, "purl.oclc.org/ooxml/") {
					return true
				}
			}
		}
	}
	return false
}

// repairEnsureXLSXStylesLocked 在XLSX工作簿缺失有效styles部件或关系时补齐最小合法默认样式表（兼容Transitional与Strict变体）
// 入参: p 目标OPCPackage, actions 修复动作输出切片指针
// 返回: bool 是否发生修改
func repairEnsureXLSXStylesLocked(p *OPCPackage, actions *[]RepairAction) bool {
	mainPart, format := repairFindMainPartLocked(p)
	if format != FormatXLSX || mainPart == "" {
		return false
	}
	wbNorm := normalizeOPCPartName(mainPart)
	partSet := repairBuildPartSetLocked(p)
	rs := p.rels[wbNorm]
	if rs != nil && !rs.deleted {
		for _, r := range rs.rels {
			if matchRelType(r.Type, xlsxRelStyles) && !strings.EqualFold(r.TargetMode, "External") {
				if tgt := resolveOPCRelTargetPath(mainPart, r.Target); tgt != "" && (partSet[tgt] || partSet[canonicalOPCPartKey(tgt)]) {
					return false
				}
			}
		}
	}
	isStrict := repairIsStrictWorkbookLocked(p, mainPart)
	stylesXML := repairMinimalXLSXStylesXML
	stylesRelType := xlsxRelStyles
	if isStrict {
		stylesXML = repairMinimalStrictXLSXStylesXML
		stylesRelType = repairStrictXLSXRelStyles
	}
	wbDir := path.Dir(mainPart)
	stylesPart := "xl/styles.xml"
	if wbDir != "" && wbDir != "." {
		stylesPart = path.Join(wbDir, "styles.xml")
	}
	stylesNorm := normalizeOPCPartName(stylesPart)
	if pt, exists := p.parts[stylesNorm]; !exists || pt == nil {
		p.parts[stylesNorm] = &opcEditablePart{
			name:        stylesPart,
			contentType: xlsxCTStyles,
			hasOverride: true,
			data:        []byte(stylesXML),
			modified:    true,
		}
	} else {
		stylesPart = pt.name
	}
	if rs == nil {
		rs = &opcEditableRels{sourcePart: mainPart}
		p.rels[wbNorm] = rs
	} else if rs.deleted {
		rs.deleted = false
		rs.rels = nil
	}
	usedIDs := make(map[string]bool, len(rs.rels))
	for _, r := range rs.rels {
		usedIDs[r.ID] = true
	}
	relTarget := "styles.xml"
	if wbDir != "" && wbDir != "." {
		prefix := wbDir + "/"
		if strings.HasPrefix(stylesPart, prefix) {
			relTarget = strings.TrimPrefix(stylesPart, prefix)
		} else {
			relTarget = "/" + stylesPart
		}
	}
	rs.rels = append(rs.rels, opcRel{
		ID:     repairNextUniqueRelID(usedIDs),
		Type:   stylesRelType,
		Target: relTarget,
	})
	rs.modified = true
	*actions = append(*actions, RepairAction{
		Code:    repairCodeAddedDefaultStyles,
		Part:    stylesPart,
		Message: fmt.Sprintf("为缺失样式表的工作簿补齐最小默认样式表: %s", stylesPart),
	})
	return true
}

// Repair 对可读写OPCPackage执行确定性无损轻量安全结构修复并在释放写锁后执行完整合规校验
// 入参: ctx 取消上下文, opts 可选修复开关（零值启用全部安全结构修复）
// 返回: *RepairReport 修复报告（含是否修改、修复动作与剩余合规问题）, error 参数、关闭、取消或校验错误
func (p *OPCPackage) Repair(ctx context.Context, opts ...RepairOptions) (*RepairReport, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if p == nil {
		return nil, ErrNilArgument
	}
	opt := repairResolveOptions(opts)
	report := &RepairReport{}
	err := func() error {
		p.mu.Lock()
		defer p.mu.Unlock()
		if p.closed || p.isUninitializedLocked() {
			return os.ErrClosed
		}
		p.preserveRawInvalidRels = opt.SkipRelationships
		p.preserveRawCT = opt.SkipContentTypes
		state := repairGetSrcStateLocked(p)
		if !opt.SkipZipNormalize && p.srcPkg != nil && !state.zipAudited {
			hasDir, dupEntries := repairInspectSrcPkgZipLocked(p.srcPkg)
			if err := ctx.Err(); err != nil {
				return err
			}
			state.zipAudited = true
			p.zipNormalized = true
			if hasDir || len(dupEntries) > 0 {
				report.Actions = append(report.Actions, repairBuildZipNormalizeAction(hasDir, dupEntries))
				report.Modified = true
			}
		}
		if !opt.SkipRelationships {
			mod, rerr := repairRelsLocked(ctx, p, state, &report.Actions)
			if rerr != nil {
				return rerr
			}
			if mod {
				report.Modified = true
			}
		}
		if !opt.SkipDefaultStyles {
			if repairEnsureXLSXStylesLocked(p, &report.Actions) {
				report.Modified = true
			}
		}
		if !opt.SkipDuplicateIDs {
			mod, derr := repairDuplicateIDsLocked(ctx, p, &report.Actions)
			if derr != nil {
				return derr
			}
			if mod {
				report.Modified = true
			}
		}
		removedCalcChain := ""
		if !opt.SkipCalcChain {
			mod, removedKey, cerr := repairCalcChainLocked(ctx, p, &report.Actions)
			if cerr != nil {
				return cerr
			}
			if mod {
				report.Modified = true
				removedCalcChain = removedKey
			}
		}
		if !opt.SkipContentTypes {
			mod, cterr := repairContentTypesLocked(ctx, p, state, removedCalcChain, &report.Actions)
			if cterr != nil {
				return cterr
			}
			if mod {
				report.Modified = true
			}
		}
		return nil
	}()
	if err != nil {
		return nil, err
	}
	issues, err := p.Validate(ctx, opt.ValidateOptions)
	if err != nil {
		return nil, err
	}
	report.RemainingIssues = issues
	return report, nil
}
