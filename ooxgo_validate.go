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
	"errors"
	"fmt"
	"io"
	"net/url"
	"os"
	"path"
	"sort"
	"strconv"
	"strings"
)

// ValidationError 等常量定义OOXML合规校验严重级别枚举
const (
	// ValidationError 表示违反OOXML标准或可能导致Office打开告警/失败的错误
	ValidationError ValidationSeverity = "error"
	// ValidationWarning 表示建议修复的兼容性或规范一致性警告
	ValidationWarning ValidationSeverity = "warning"
)

// 关系属性命名空间常量
const (
	validateRelAttrNSTransitional = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	validateRelAttrNSStrict       = "http://purl.oclc.org/ooxml/officeDocument/relationships"
)

// ValidationSeverity 表示OOXML标准合规与完整性校验问题的严重级别
type ValidationSeverity string

// ValidationIssue 表示OOXML标准合规与完整性校验发现的单条问题记录
type ValidationIssue struct {
	Severity ValidationSeverity `json:"severity"`
	Code     string             `json:"code"`
	Part     string             `json:"part,omitempty"`
	Path     string             `json:"path,omitempty"`
	Message  string             `json:"message"`
}

// ValidateOptions 配置OOXML标准合规与完整性校验器的检查开关（零值默认启用XML语法规范与跨部件引用校验）
type ValidateOptions struct {
	Strict             bool
	SkipXMLSyntaxCheck bool
	SkipCrossPartRefs  bool
}

// opcValidateSource 抽象只读opcPackage与可写OPCPackage的统一校验访问视图
type opcValidateSource struct {
	roPkg       *opcPackage
	rwPkg       *OPCPackage
	maxDepth    int
	dupEntries  []string
	allParts    []string
	partSet     map[string]bool
	rwPartNames map[string]string
	relsParts   []string
	bizParts    []string
	hasRawCTXML bool
}

// opcValidateRel 保存合规校验阶段解析的完整单条关系记录（保留重复Id以便检测）
type opcValidateRel struct {
	id         string
	relType    string
	target     string
	targetMode string
	relsPart   string
	sourcePart string
}

// resolveValidateOptions 归一化校验开关，零值与省略参数均默认启用XML语法规范与跨部件引用校验
// 入参: opts 变参校验选项列表
// 返回: ValidateOptions 生效校验配置
func resolveValidateOptions(opts []ValidateOptions) ValidateOptions {
	if len(opts) == 0 {
		return ValidateOptions{}
	}
	return opts[len(opts)-1]
}

// validatePartKey 将OPC部件路径或URI规范化为统一解码后的小写匹配键（解码为空时回退基础归一化键）
// 入参: name 原始部件路径或URI路径
// 返回: string 规范化小写匹配键
func validatePartKey(name string) string {
	if canon := canonicalOPCPartKey(name); canon != "" {
		return canon
	}
	return normalizeOPCPartName(name)
}

// isValidateXMLPart 判断指定业务部件是否应纳入XML 1.0语法规范校验（包含数字签名XML部件，排除已单独校验的[Content_Types].xml与.rels）
// 入参: partPath OPC部件路径, contentType 部件MIME内容类型
// 返回: bool 是否应执行XML语法规范校验
func isValidateXMLPart(partPath, contentType string) bool {
	norm := validatePartKey(partPath)
	if norm == "" || norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") {
		return false
	}
	if strings.HasSuffix(norm, ".xml") {
		return true
	}
	lowCT := strings.ToLower(strings.TrimSpace(contentType))
	if semi := strings.IndexByte(lowCT, ';'); semi >= 0 {
		lowCT = strings.TrimSpace(lowCT[:semi])
	}
	return strings.HasSuffix(lowCT, "+xml") || lowCT == "application/xml" || lowCT == "text/xml"
}

// validateRelAttrID 按OOXML关系命名空间（Transitional或Strict，未声明前缀时仅宽松兼容字面r:id）提取元素上的关系ID属性，绝不误抓无命名空间数值id属性
// 入参: attrs 元素属性切片, resolvePrefix 命名空间前缀解析回调
// 返回: string 关系ID字符串，未命中返回空串
func validateRelAttrID(attrs []xmlAttr, resolvePrefix func([]byte) string) string {
	for _, a := range attrs {
		pfx := xmlPrefixBytes(a.name)
		if len(pfx) == 0 {
			continue
		}
		if !bytes.Equal(xmlLocalNameBytes(a.name), []byte("id")) {
			continue
		}
		ns := ""
		if resolvePrefix != nil {
			ns = resolvePrefix(pfx)
		}
		if ns != "" {
			if ns != validateRelAttrNSTransitional && ns != validateRelAttrNSStrict {
				continue
			}
		} else if !bytes.Equal(pfx, []byte("r")) {
			continue
		}
		if rid := strings.TrimSpace(decodeXMLText(a.value)); rid != "" {
			return rid
		}
	}
	return ""
}

// newValidateSourceFromReadOnly 基于只读opcPackage构建统一合规校验视图
// 入参: pkg 只读OPC容器包
// 返回: *opcValidateSource 校验视图实例
func newValidateSourceFromReadOnly(pkg *opcPackage) *opcValidateSource {
	names := pkg.partNames()
	partSet := make(map[string]bool, len(names)*2)
	var relsParts []string
	var bizParts []string
	hasCT := false
	for _, name := range names {
		norm := normalizeOPCPartName(name)
		key := validatePartKey(name)
		if norm == "" && key == "" {
			continue
		}
		if norm != "" {
			partSet[norm] = true
		}
		if key != "" {
			partSet[key] = true
		}
		if key == "[content_types].xml" || norm == "[content_types].xml" {
			hasCT = true
			continue
		}
		if strings.HasSuffix(key, ".rels") || strings.HasSuffix(norm, ".rels") {
			relsParts = append(relsParts, name)
			continue
		}
		bizParts = append(bizParts, name)
	}
	return &opcValidateSource{
		roPkg:       pkg,
		maxDepth:    pkg.maxDepth,
		dupEntries:  append([]string(nil), pkg.duplicateEntries...),
		allParts:    names,
		partSet:     partSet,
		relsParts:   relsParts,
		bizParts:    bizParts,
		hasRawCTXML: hasCT,
	}
}

// newValidateSourceFromOPCPackageLocked 在持有读锁前提下基于可写OPCPackage构建统一合规校验视图
// 入参: pkg 可读写OPCPackage实例
// 返回: *opcValidateSource 校验视图实例
func newValidateSourceFromOPCPackageLocked(pkg *OPCPackage) *opcValidateSource {
	partSet := make(map[string]bool, (len(pkg.parts)+len(pkg.rels)+1)*2)
	rwPartNames := make(map[string]string, (len(pkg.parts)+len(pkg.rels)+1)*2)
	allParts := make([]string, 0, len(pkg.parts)+len(pkg.rels)+1)
	var relsParts []string
	var bizParts []string
	partSet["[content_types].xml"] = true
	rwPartNames["[content_types].xml"] = "[Content_Types].xml"
	allParts = append(allParts, "[Content_Types].xml")
	for norm, pt := range pkg.parts {
		if pt == nil || norm == "" {
			continue
		}
		partSet[norm] = true
		rwPartNames[norm] = pt.name
		if canon := canonicalOPCPartKey(pt.name); canon != "" {
			partSet[canon] = true
			if _, exists := rwPartNames[canon]; !exists {
				rwPartNames[canon] = pt.name
			}
		}
		allParts = append(allParts, pt.name)
		bizParts = append(bizParts, pt.name)
	}
	for _, rs := range pkg.rels {
		if rs == nil || rs.deleted || len(rs.rels) == 0 {
			continue
		}
		rp := opcRelsPathFor(rs.sourcePart)
		norm := normalizeOPCPartName(rp)
		if norm == "" {
			continue
		}
		partSet[norm] = true
		rwPartNames[norm] = rp
		if canon := canonicalOPCPartKey(rp); canon != "" {
			partSet[canon] = true
			if _, exists := rwPartNames[canon]; !exists {
				rwPartNames[canon] = rp
			}
		}
		allParts = append(allParts, rp)
		relsParts = append(relsParts, rp)
	}
	sort.Strings(allParts)
	sort.Strings(relsParts)
	sort.Strings(bizParts)
	return &opcValidateSource{
		rwPkg:       pkg,
		maxDepth:    pkg.maxDepthLocked(),
		allParts:    allParts,
		partSet:     partSet,
		rwPartNames: rwPartNames,
		relsParts:   relsParts,
		bizParts:    bizParts,
		hasRawCTXML: true,
	}
}

// validateOPCSource 执行完整的OOXML标准合规、内容类型、关系完整性、命名空间一致性、XML格式合法性与三格式跨部件引用校验
// 入参: ctx 取消上下文, src 统一校验视图, opt 校验开关配置
// 返回: []ValidationIssue 合规问题列表, error 上下文取消错误
func validateOPCSource(ctx context.Context, src *opcValidateSource, opt ValidateOptions) ([]ValidationIssue, error) {
	var issues []ValidationIssue
	addIssue := func(sev ValidationSeverity, code, part, xmlPath, msg string) {
		issues = append(issues, ValidationIssue{
			Severity: sev,
			Code:     code,
			Part:     part,
			Path:     xmlPath,
			Message:  msg,
		})
	}
	warnOrErr := ValidationWarning
	if opt.Strict {
		warnOrErr = ValidationError
	}
	for _, dup := range src.dupEntries {
		addIssue(ValidationError, "duplicatePart", dup, "", fmt.Sprintf("包内存在重复或大小写冲突的条目: %s", dup))
	}
	for _, p := range src.allParts {
		if isOPCEscapingPath(p) {
			addIssue(ValidationError, "invalidPartPath", p, "", fmt.Sprintf("部件路径非法或尝试逃逸容器根目录: %s", p))
		}
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	ctOverrides := make(map[string]string)
	ctDefaults := make(map[string]string)
	validateContentTypes(src, warnOrErr, ctOverrides, ctDefaults, addIssue)
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	relsBySource := make(map[string][]opcValidateRel)
	relsMapBySource := make(map[string]map[string]opcValidateRel)
	validateAllRels(src, warnOrErr, relsBySource, relsMapBySource, addIssue)
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	contentTypeOf := func(part string) string {
		key := validatePartKey(part)
		if ct, ok := ctOverrides[key]; ok {
			return ct
		}
		if norm := normalizeOPCPartName(part); norm != key {
			if ct, ok := ctOverrides[norm]; ok {
				return ct
			}
		}
		ext := strings.ToLower(strings.TrimPrefix(path.Ext(key), "."))
		return ctDefaults[ext]
	}
	mainPart, mainFormat, mainStrict, mainIsSlideOnly, mainXMLChecked := validateMainPart(src, relsBySource[""], contentTypeOf, addIssue)
	validateConformanceConsistency(src, warnOrErr, mainPart, mainStrict, relsBySource, addIssue)
	if !opt.SkipXMLSyntaxCheck {
		skipMainKey := ""
		if mainXMLChecked && mainPart != "" {
			skipMainKey = validatePartKey(mainPart)
		}
		if err := validateAllXMLWellFormed(ctx, src, contentTypeOf, skipMainKey, addIssue); err != nil {
			return nil, err
		}
	}
	if !opt.SkipCrossPartRefs && mainPart != "" {
		switch mainFormat {
		case FormatDOCX:
			if err := validateDOCXCrossRefs(ctx, src, mainPart, warnOrErr, relsMapBySource, addIssue); err != nil {
				return nil, err
			}
		case FormatXLSX:
			if err := validateXLSXCrossRefs(ctx, src, mainPart, relsMapBySource, addIssue); err != nil {
				return nil, err
			}
		case FormatPPTX:
			if err := validatePPTXCrossRefs(ctx, src, mainPart, mainIsSlideOnly, relsBySource, relsMapBySource, addIssue); err != nil {
				return nil, err
			}
		}
	}
	return issues, nil
}

// validateContentTypes 校验[Content_Types].xml存在性、结构规范性以及对全包部件的Override与Default覆盖完整性
// 入参: src 校验视图, warnOrErr 警告或严格错误级别, ctOverrides 输出Override映射, ctDefaults 输出Default映射, addIssue 问题记录回调
func validateContentTypes(src *opcValidateSource, warnOrErr ValidationSeverity, ctOverrides, ctDefaults map[string]string, addIssue func(ValidationSeverity, string, string, string, string)) {
	if !src.hasRawCTXML {
		addIssue(ValidationError, "missingContentTypes", "[Content_Types].xml", "", "缺少必需的[Content_Types].xml部件")
		return
	}
	ctData, err := src.readPart("[Content_Types].xml")
	if err != nil {
		addIssue(ValidationError, "missingContentTypes", "[Content_Types].xml", "", fmt.Sprintf("读取[Content_Types].xml失败: %v", err))
		return
	}
	if werr := validateStrictXMLBytes(ctData, src.maxDepth); werr != nil {
		addIssue(ValidationError, "malformedXML", "[Content_Types].xml", "", fmt.Sprintf("[Content_Types].xml格式非法: %v", werr))
		return
	}
	sc := acquireXMLScannerWithDepth(ctData, src.maxDepth)
	defer releaseXMLScanner(sc)
	hasTypesRoot := false
	hasAnyEntry := false
	const ctNS = "http://schemas.openxmlformats.org/package/2006/content-types"
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.depth == 1 {
			if sc.isLocal("Types") {
				hasTypesRoot = true
				if ns := sc.namespaceURI(); ns != ctNS {
					addIssue(ValidationError, "invalidContentTypesRoot", "[Content_Types].xml", "/Types", fmt.Sprintf("[Content_Types].xml根命名空间非法: %q", ns))
				}
			} else {
				addIssue(ValidationError, "invalidContentTypesRoot", "[Content_Types].xml", "/"+string(sc.rawName), fmt.Sprintf("[Content_Types].xml根元素应为Types而非%q", string(sc.rawName)))
			}
			continue
		}
		if sc.isLocal("Default") {
			hasAnyEntry = true
			ext := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(sc.attrValue("Extension")), "."))
			ct := strings.TrimSpace(sc.attrValue("ContentType"))
			if ext == "" || ct == "" {
				addIssue(ValidationError, "invalidContentTypeEntry", "[Content_Types].xml", "/Types/Default", "Default条目缺少Extension或ContentType属性")
				continue
			}
			if _, exists := ctDefaults[ext]; exists {
				addIssue(ValidationError, "duplicateContentType", "[Content_Types].xml", "/Types/Default", fmt.Sprintf("存在重复的Default扩展名定义: %s", ext))
			}
			ctDefaults[ext] = ct
		} else if sc.isLocal("Override") {
			hasAnyEntry = true
			rawPN := strings.TrimSpace(sc.attrValue("PartName"))
			ct := strings.TrimSpace(sc.attrValue("ContentType"))
			if rawPN == "" || ct == "" {
				addIssue(ValidationError, "invalidContentTypeEntry", "[Content_Types].xml", "/Types/Override", "Override条目缺少PartName或ContentType属性")
				continue
			}
			if !strings.HasPrefix(rawPN, "/") {
				addIssue(warnOrErr, "invalidContentTypePartName", "[Content_Types].xml", "/Types/Override", fmt.Sprintf("Override的PartName应以'/'开头: %s", rawPN))
			}
			norm := canonicalOPCPartKey(rawPN)
			if isOPCEscapingPath(rawPN) || norm == "" {
				addIssue(ValidationError, "invalidContentTypePartName", "[Content_Types].xml", "/Types/Override", fmt.Sprintf("Override的PartName路径非法: %s", rawPN))
				continue
			}
			if _, exists := ctOverrides[norm]; exists {
				addIssue(ValidationError, "duplicateContentType", "[Content_Types].xml", "/Types/Override", fmt.Sprintf("存在重复的Override部件定义: %s", rawPN))
			}
			ctOverrides[norm] = ct
			if !src.hasPart(norm) {
				addIssue(warnOrErr, "danglingContentTypeOverride", "[Content_Types].xml", "/Types/Override", fmt.Sprintf("Override指向不存在的部件: %s", rawPN))
			}
		}
	}
	if !hasTypesRoot || !hasAnyEntry {
		addIssue(ValidationError, "invalidContentTypesRoot", "[Content_Types].xml", "/Types", "[Content_Types].xml缺少有效的Types根节点或内容类型条目")
	}
	for _, part := range src.allParts {
		norm := validatePartKey(part)
		if norm == "" || norm == "[content_types].xml" {
			continue
		}
		if _, ok := ctOverrides[norm]; ok {
			continue
		}
		ext := strings.ToLower(strings.TrimPrefix(path.Ext(norm), "."))
		if ext != "" {
			if _, ok := ctDefaults[ext]; ok {
				continue
			}
		}
		addIssue(ValidationError, "missingContentType", part, "[Content_Types].xml", fmt.Sprintf("部件%q未被任何Override或Default内容类型覆盖", part))
	}
}

// validateAllRels 校验包级_rels/.rels及全部部件.rels的XML格式合法性、关系ID唯一性、Target合法性与内部目标存在性
// 入参: src 校验视图, warnOrErr 警告或严格错误级别, relsBySource 输出按源分组关系切片, relsMapBySource 输出按源分组关系ID映射, addIssue 问题记录回调
func validateAllRels(src *opcValidateSource, warnOrErr ValidationSeverity, relsBySource map[string][]opcValidateRel, relsMapBySource map[string]map[string]opcValidateRel, addIssue func(ValidationSeverity, string, string, string, string)) {
	if !src.hasPart("_rels/.rels") {
		addIssue(ValidationError, "missingRootRels", "_rels/.rels", "", "缺少必需的包级关系部件_rels/.rels")
	}
	const relsNS = "http://schemas.openxmlformats.org/package/2006/relationships"
	for _, rp := range src.relsParts {
		srcPart, ok := opcSourcePartFromRelsPath(rp)
		srcKey := ""
		if ok {
			srcKey = validatePartKey(srcPart)
		}
		if !ok {
			addIssue(warnOrErr, "invalidRelsPath", rp, "", fmt.Sprintf("关系部件路径不符合OPC命名规范: %s", rp))
		} else if srcKey != "" && !src.hasPart(srcKey) {
			addIssue(warnOrErr, "orphanedRelsPart", rp, "", fmt.Sprintf("关系部件对应的源部件不存在: %s", srcPart))
		}
		data, err := src.readPart(rp)
		if err != nil {
			addIssue(ValidationError, "unreadableRelsPart", rp, "", fmt.Sprintf("读取关系部件失败: %v", err))
			continue
		}
		if werr := validateStrictXMLBytes(data, src.maxDepth); werr != nil {
			addIssue(ValidationError, "malformedXML", rp, "", fmt.Sprintf("关系部件XML格式非法: %v", werr))
			continue
		}
		sc := acquireXMLScannerWithDepth(data, src.maxDepth)
		seenIDs := make(map[string]bool)
		relMap := make(map[string]opcValidateRel)
		var relList []opcValidateRel
		hasRoot := false
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			if sc.depth == 1 {
				if sc.isLocal("Relationships") {
					hasRoot = true
					if ns := sc.namespaceURI(); ns != relsNS {
						addIssue(ValidationError, "invalidRelsRoot", rp, "/Relationships", fmt.Sprintf("关系部件根命名空间非法: %q", ns))
					}
				} else {
					addIssue(ValidationError, "invalidRelsRoot", rp, "/"+string(sc.rawName), fmt.Sprintf("关系部件根元素应为Relationships而非%q", string(sc.rawName)))
				}
				continue
			}
			if !sc.isLocal("Relationship") {
				continue
			}
			id := strings.TrimSpace(sc.attrValue("Id"))
			rType := strings.TrimSpace(sc.attrValue("Type"))
			target := strings.TrimSpace(sc.attrValue("Target"))
			tMode := strings.TrimSpace(sc.attrValue("TargetMode"))
			relPath := "/Relationships/Relationship"
			if id != "" {
				relPath = fmt.Sprintf("/Relationships/Relationship[@Id=%q]", id)
			}
			if id == "" || !isValidXMLNCName(id) {
				addIssue(ValidationError, "invalidRelId", rp, relPath, fmt.Sprintf("关系条目缺少Id或Id不符合XML NCName规范: %q", id))
			} else if seenIDs[id] {
				addIssue(ValidationError, "duplicateRelId", rp, relPath, fmt.Sprintf("关系部件内存在重复的Relationship Id: %s", id))
			} else {
				seenIDs[id] = true
			}
			if rType == "" {
				addIssue(ValidationError, "emptyRelType", rp, relPath, "关系条目缺少Type属性")
			}
			if tMode != "" && tMode != "Internal" && tMode != "External" {
				addIssue(ValidationError, "invalidTargetMode", rp, relPath, fmt.Sprintf("非法的TargetMode取值: %q", tMode))
			}
			if target == "" {
				addIssue(ValidationError, "emptyRelTarget", rp, relPath, "关系条目Target属性为空")
			} else if ok && (tMode == "" || tMode == "Internal") {
				if strings.HasPrefix(target, "#") {
					if srcKey == "" {
						addIssue(ValidationError, "danglingRelTarget", rp, relPath, fmt.Sprintf("包级关系不允许指向纯锚点目标: %q", target))
					}
				} else {
					joined := target
					if strings.ContainsRune(joined, '\\') {
						joined = strings.ReplaceAll(joined, "\\", "/")
					}
					if len(joined) > 0 && joined[0] != '/' && srcKey != "" {
						if dir := path.Dir(srcKey); dir != "." && dir != "/" {
							joined = dir + "/" + joined
						}
					}
					escaping := isOPCEscapingPath(joined)
					if !escaping && strings.IndexByte(joined, '%') >= 0 {
						base := joined
						if hashIdx := strings.IndexByte(base, '#'); hashIdx >= 0 {
							base = base[:hashIdx]
						}
						if unesc, uerr := url.PathUnescape(base); uerr == nil && isOPCEscapingPath(unesc) {
							escaping = true
						}
					}
					if escaping {
						addIssue(ValidationError, "escapingRelTarget", rp, relPath, fmt.Sprintf("内部关系Target尝试逃逸包根路径: %q", target))
					} else {
						resolved := src.resolveTarget(srcKey, target)
						if resolved == "" || !src.hasPart(resolved) {
							addIssue(ValidationError, "danglingRelTarget", rp, relPath, fmt.Sprintf("内部关系指向不存在的目标部件: %q", target))
						}
					}
				}
			}
			rec := opcValidateRel{
				id:         id,
				relType:    rType,
				target:     target,
				targetMode: tMode,
				relsPart:   rp,
				sourcePart: srcKey,
			}
			relList = append(relList, rec)
			if id != "" {
				relMap[id] = rec
			}
		}
		releaseXMLScanner(sc)
		if !hasRoot {
			addIssue(ValidationError, "invalidRelsRoot", rp, "", "关系部件缺少Relationships根节点")
		}
		if ok {
			relsBySource[srcKey] = relList
			relsMapBySource[srcKey] = relMap
		}
	}
}

// validateMainPart 校验必需主文档部件存在性、根元素名称、根命名空间与顶层必备子元素合法性
// 入参: src 校验视图, rootRels 包级根关系列表, contentTypeOf 内容类型查询回调, addIssue 问题记录回调
// 返回: string 主部件规范路径, string 识别文档格式, bool 主部件是否为Strict命名空间, bool 是否为独立单页幻灯片包, bool 是否已完成主部件XML语法校验
func validateMainPart(src *opcValidateSource, rootRels []opcValidateRel, contentTypeOf func(string) string, addIssue func(ValidationSeverity, string, string, string, string)) (string, string, bool, bool, bool) {
	mainPart := ""
	mainIsSlideOnly := false
	for _, r := range rootRels {
		if matchRelType(r.relType, relTypeOfficeDocument) {
			if strings.EqualFold(r.targetMode, "External") {
				addIssue(ValidationError, "externalMainPart", "_rels/.rels", "/Relationships/Relationship", "officeDocument主文档关系不允许设置为External")
				continue
			}
			if target := src.resolveTarget("", r.target); target != "" && src.hasPart(target) {
				mainPart = target
				break
			}
		}
	}
	if mainPart == "" {
		for _, r := range rootRels {
			if matchRelType(r.relType, relTypeSlide) && !strings.EqualFold(r.targetMode, "External") {
				if target := src.resolveTarget("", r.target); target != "" && src.hasPart(target) {
					mainPart = target
					mainIsSlideOnly = true
					break
				}
			}
		}
	}
	if mainPart == "" {
		addIssue(ValidationError, "missingMainPart", "_rels/.rels", "", "缺少指向有效主文档部件(officeDocument)的根级关系")
		return "", "", false, false, false
	}
	format := formatFromContentType(contentTypeOf(mainPart))
	if format == "" {
		switch {
		case strings.HasPrefix(mainPart, "word/"):
			format = FormatDOCX
		case strings.HasPrefix(mainPart, "xl/"):
			format = FormatXLSX
		case strings.HasPrefix(mainPart, "ppt/"):
			format = FormatPPTX
		}
	}
	data, err := src.readPart(mainPart)
	if err != nil {
		addIssue(ValidationError, "missingMainPart", mainPart, "", fmt.Sprintf("无法读取主文档部件%q: %v", mainPart, err))
		return mainPart, format, false, mainIsSlideOnly, true
	}
	if werr := validateStrictXMLBytes(data, src.maxDepth); werr != nil {
		addIssue(ValidationError, "malformedXML", mainPart, "", fmt.Sprintf("主文档部件XML格式非法: %v", werr))
		return mainPart, format, false, mainIsSlideOnly, true
	}
	sc := acquireXMLScannerWithDepth(data, src.maxDepth)
	defer releaseXMLScanner(sc)
	rootLocal := ""
	rootNS := ""
	mainStrict := false
	hasBody := false
	hasSheets := false
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.depth == 1 {
			rootLocal = string(sc.localName())
			rootNS = sc.namespaceURI()
			if strings.EqualFold(sc.attrValue("conformance"), "strict") || strings.Contains(strings.ToLower(rootNS), "purl.oclc.org/ooxml/") {
				mainStrict = true
			}
			continue
		}
		if sc.depth == 2 {
			if sc.isLocal("body") {
				hasBody = true
			} else if sc.isLocal("sheets") {
				hasSheets = true
			}
		}
	}
	switch format {
	case FormatDOCX:
		if rootLocal != "document" {
			addIssue(ValidationError, "invalidMainPartRoot", mainPart, "/"+rootLocal, fmt.Sprintf("Word主文档根元素应为document而非%q", rootLocal))
		}
		if rootNS != "http://schemas.openxmlformats.org/wordprocessingml/2006/main" && rootNS != "http://purl.oclc.org/ooxml/wordprocessingml/main" {
			addIssue(ValidationError, "invalidMainPartNamespace", mainPart, "/"+rootLocal, fmt.Sprintf("Word主文档根命名空间非法: %q", rootNS))
		}
		if !hasBody {
			addIssue(ValidationError, "missingRequiredElement", mainPart, "/document/body", "Word主文档缺少必需的body元素")
		}
	case FormatXLSX:
		if rootLocal != "workbook" {
			addIssue(ValidationError, "invalidMainPartRoot", mainPart, "/"+rootLocal, fmt.Sprintf("Excel主文档根元素应为workbook而非%q", rootLocal))
		}
		if rootNS != "http://schemas.openxmlformats.org/spreadsheetml/2006/main" && rootNS != "http://purl.oclc.org/ooxml/spreadsheetml/main" {
			addIssue(ValidationError, "invalidMainPartNamespace", mainPart, "/"+rootLocal, fmt.Sprintf("Excel主文档根命名空间非法: %q", rootNS))
		}
		if !hasSheets {
			addIssue(ValidationError, "missingRequiredElement", mainPart, "/workbook/sheets", "Excel工作簿缺少必需的sheets元素")
		}
	case FormatPPTX:
		wantRoot := "presentation"
		if mainIsSlideOnly {
			wantRoot = "sld"
		}
		if rootLocal != wantRoot {
			addIssue(ValidationError, "invalidMainPartRoot", mainPart, "/"+rootLocal, fmt.Sprintf("PowerPoint主文档根元素应为%s而非%q", wantRoot, rootLocal))
		}
		if rootNS != "http://schemas.openxmlformats.org/presentationml/2006/main" && rootNS != "http://purl.oclc.org/ooxml/presentationml/main" {
			addIssue(ValidationError, "invalidMainPartNamespace", mainPart, "/"+rootLocal, fmt.Sprintf("PowerPoint主文档根命名空间非法: %q", rootNS))
		}
	}
	return mainPart, format, mainStrict, mainIsSlideOnly, true
}

// validateConformanceConsistency 检查包内关系URI与主文档命名空间是否混用Transitional与Strict变体
// 入参: src 校验视图, warnOrErr 警告或严格错误级别, mainPart 主部件路径, mainStrict 主部件是否Strict, relsBySource 全包关系列表, addIssue 问题记录回调
func validateConformanceConsistency(src *opcValidateSource, warnOrErr ValidationSeverity, mainPart string, mainStrict bool, relsBySource map[string][]opcValidateRel, addIssue func(ValidationSeverity, string, string, string, string)) {
	if mainPart == "" {
		return
	}
	seenStrictRels := false
	seenTransRels := false
	strictPrefixLow := strings.ToLower(relPrefixStrict)
	transPrefixLow := strings.ToLower(relPrefixTransitional)
	for _, rels := range relsBySource {
		for _, r := range rels {
			low := strings.ToLower(r.relType)
			if strings.HasPrefix(low, strictPrefixLow) || strings.Contains(low, "purl.oclc.org/ooxml/") {
				seenStrictRels = true
				if !mainStrict {
					addIssue(warnOrErr, "namespaceConformanceMismatch", r.relsPart, fmt.Sprintf("/Relationships/Relationship[@Id=%q]", r.id), fmt.Sprintf("Transitional文档中混用了Strict关系URI: %s", r.relType))
				}
			} else if strings.HasPrefix(low, transPrefixLow) {
				seenTransRels = true
				if mainStrict {
					addIssue(warnOrErr, "namespaceConformanceMismatch", r.relsPart, fmt.Sprintf("/Relationships/Relationship[@Id=%q]", r.id), fmt.Sprintf("Strict文档中混用了Transitional关系URI: %s", r.relType))
				}
			}
		}
	}
	if seenStrictRels && seenTransRels {
		addIssue(warnOrErr, "namespaceConformanceMismatch", mainPart, "", "包内同时混用了Transitional与Strict两套OOXML关系命名空间")
	}
}

// validateStrictXMLBytes 借助newStrictXMLScannerWithDepth执行单遍XML 1.0严格语法规范校验
// 入参: data XML原始字节切片, maxDepth 最大嵌套深度
// 返回: error XML格式合法性错误
func validateStrictXMLBytes(data []byte, maxDepth int) error {
	sc := newStrictXMLScannerWithDepth(data, maxDepth)
	for sc.next() {
	}
	return sc.strictErr
}

// validateAllXMLWellFormed 校验包内全部核心XML部件及数字签名XML部件的XML 1.0语法规范，并跳过已校验过的主文档部件避免重复扫描与报错
// 入参: ctx 取消上下文, src 校验视图, contentTypeOf 内容类型查询回调, skipPartKey 已校验跳过的主部件规范键, addIssue 问题记录回调
// 返回: error 上下文取消错误
func validateAllXMLWellFormed(ctx context.Context, src *opcValidateSource, contentTypeOf func(string) string, skipPartKey string, addIssue func(ValidationSeverity, string, string, string, string)) error {
	for _, part := range src.bizParts {
		if err := ctx.Err(); err != nil {
			return err
		}
		if skipPartKey != "" && validatePartKey(part) == skipPartKey {
			continue
		}
		ct := contentTypeOf(part)
		if !isValidateXMLPart(part, ct) {
			continue
		}
		data, err := src.readPart(part)
		if err != nil {
			if errors.Is(err, ErrLimitExceeded) {
				addIssue(ValidationWarning, "xmlPartTooLargeForFullCheck", part, "", fmt.Sprintf("部件体积超出内存校验上限，已跳过全量XML语法扫描: %v", err))
				continue
			}
			addIssue(ValidationError, "unreadableXMLPart", part, "", fmt.Sprintf("读取XML部件失败: %v", err))
			continue
		}
		if werr := validateStrictXMLBytes(data, src.maxDepth); werr != nil {
			addIssue(ValidationError, "malformedXML", part, "", fmt.Sprintf("XML部件格式非法: %v", werr))
		}
	}
	return nil
}

// validateXMLRelRefAttrs 校验单个XML开始标签上绑定关系命名空间的id、embed、link、blip等关系属性是否均在源部件.rels中定义（无前缀声明时宽松兼容前缀r）
// 入参: part 当前部件路径, elemLocal 元素本地名, attrs 属性切片, resolvePrefix 命名空间前缀解析回调, relMap 当前部件关系ID映射, addIssue 问题记录回调
func validateXMLRelRefAttrs(part, elemLocal string, attrs []xmlAttr, resolvePrefix func([]byte) string, relMap map[string]opcValidateRel, addIssue func(ValidationSeverity, string, string, string, string)) {
	for _, a := range attrs {
		pfx := xmlPrefixBytes(a.name)
		if len(pfx) == 0 {
			continue
		}
		ns := ""
		if resolvePrefix != nil {
			ns = resolvePrefix(pfx)
		}
		if ns != "" {
			if ns != validateRelAttrNSTransitional && ns != validateRelAttrNSStrict {
				continue
			}
		} else if !bytes.Equal(pfx, []byte("r")) {
			continue
		}
		loc := string(xmlLocalNameBytes(a.name))
		if loc != "id" && loc != "embed" && loc != "link" && loc != "blip" && loc != "dm" && loc != "lo" && loc != "qs" && loc != "cs" {
			continue
		}
		rid := strings.TrimSpace(decodeXMLText(a.value))
		if rid == "" {
			continue
		}
		if _, ok := relMap[rid]; !ok {
			addIssue(ValidationError, "missingRelRef", part, fmt.Sprintf("//%s/@%s", elemLocal, string(a.name)), fmt.Sprintf("部件%q引用的关系ID%q在对应.rels中不存在", part, rid))
		}
	}
}

// validateDOCXCrossRefs 校验Word文档主部件及页眉页脚批注脚注的样式、编号与关系引用完整性
// 入参: ctx 取消上下文, src 校验视图, mainPart 主文档路径, warnOrErr 警告或严格错误级别, relsMapBySource 全包关系ID映射, addIssue 问题记录回调
// 返回: error 上下文取消错误
func validateDOCXCrossRefs(ctx context.Context, src *opcValidateSource, mainPart string, warnOrErr ValidationSeverity, relsMapBySource map[string]map[string]opcValidateRel, addIssue func(ValidationSeverity, string, string, string, string)) error {
	mainNorm := validatePartKey(mainPart)
	mainRels := relsMapBySource[mainNorm]
	var stylesPath, numberingPath string
	checkParts := []string{mainPart}
	seenCheck := map[string]bool{mainNorm: true}
	for _, r := range mainRels {
		if strings.EqualFold(r.targetMode, "External") {
			continue
		}
		tgt := src.resolveTarget(mainNorm, r.target)
		if tgt == "" || !src.hasPart(tgt) {
			continue
		}
		tgtKey := validatePartKey(tgt)
		switch {
		case matchRelType(r.relType, relTypeStyles):
			stylesPath = tgt
		case strings.HasSuffix(strings.ToLower(r.relType), "/numbering"):
			numberingPath = tgt
		case matchRelType(r.relType, relTypeFootnotes), matchRelType(r.relType, relTypeEndnotes), matchRelType(r.relType, relTypeComments),
			strings.HasSuffix(strings.ToLower(r.relType), "/header"), strings.HasSuffix(strings.ToLower(r.relType), "/footer"):
			if !seenCheck[tgtKey] {
				seenCheck[tgtKey] = true
				checkParts = append(checkParts, tgt)
			}
		}
	}
	sort.Strings(checkParts[1:])
	definedStyles := make(map[string]bool)
	hasStyles := false
	if stylesPath != "" {
		if raw, err := src.readPart(stylesPath); err == nil {
			hasStyles = true
			sc := acquireXMLScannerWithDepth(raw, src.maxDepth)
			for sc.next() {
				if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("style") {
					if sid := strings.TrimSpace(sc.attrValue("w:styleId")); sid != "" {
						definedStyles[sid] = true
					} else if sid2, ok := sc.attrByLocal("styleId"); ok && len(sid2) > 0 {
						definedStyles[strings.TrimSpace(decodeXMLText(sid2))] = true
					}
				}
			}
			releaseXMLScanner(sc)
		}
	}
	definedNums := make(map[string]bool)
	definedAbstractNums := make(map[string]bool)
	hasNumbering := false
	if numberingPath != "" {
		if raw, err := src.readPart(numberingPath); err == nil {
			hasNumbering = true
			type numLink struct {
				numID         string
				abstractNumID string
			}
			var links []numLink
			curNumID := ""
			sc := acquireXMLScannerWithDepth(raw, src.maxDepth)
			for sc.next() {
				if sc.kind == xmlEnd && sc.isLocal("num") {
					curNumID = ""
					continue
				}
				if sc.kind != xmlStart && sc.kind != xmlSelfClose {
					continue
				}
				switch string(sc.localName()) {
				case "abstractNum":
					if v, ok := sc.attrByLocal("abstractNumId"); ok {
						definedAbstractNums[strings.TrimSpace(decodeXMLText(v))] = true
					}
				case "num":
					if v, ok := sc.attrByLocal("numId"); ok {
						nid := strings.TrimSpace(decodeXMLText(v))
						if nid != "" {
							definedNums[nid] = true
							if sc.kind == xmlStart {
								curNumID = nid
							}
						}
					}
				case "abstractNumId":
					if curNumID != "" {
						if v, ok := sc.attrByLocal("val"); ok {
							links = append(links, numLink{numID: curNumID, abstractNumID: strings.TrimSpace(decodeXMLText(v))})
						}
					}
				}
			}
			releaseXMLScanner(sc)
			for _, lnk := range links {
				if lnk.abstractNumID != "" && !definedAbstractNums[lnk.abstractNumID] {
					addIssue(ValidationError, "missingAbstractNumRef", numberingPath, fmt.Sprintf("//num[@numId=%q]/abstractNumId", lnk.numID), fmt.Sprintf("编号定义numId=%s引用了不存在的abstractNumId=%s", lnk.numID, lnk.abstractNumID))
				}
			}
		}
	}
	for _, part := range checkParts {
		if err := ctx.Err(); err != nil {
			return err
		}
		raw, err := src.readPart(part)
		if err != nil {
			continue
		}
		relMap := relsMapBySource[validatePartKey(part)]
		reportedStyles := make(map[string]bool)
		reportedNums := make(map[string]bool)
		sc := acquireXMLScannerWithDepth(raw, src.maxDepth)
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			loc := string(sc.localName())
			validateXMLRelRefAttrs(part, loc, sc.attrs, sc.resolvePrefixBytes, relMap, addIssue)
			if hasStyles && (loc == "pStyle" || loc == "rStyle" || loc == "tblStyle") {
				if v, ok := sc.attrByLocal("val"); ok {
					sid := strings.TrimSpace(decodeXMLText(v))
					if sid != "" && !definedStyles[sid] && !reportedStyles[sid] {
						reportedStyles[sid] = true
						addIssue(warnOrErr, "missingStyleRef", part, "//"+loc, fmt.Sprintf("引用的样式ID%q在%s中未定义", sid, stylesPath))
					}
				}
			}
			if hasNumbering && loc == "numId" {
				if v, ok := sc.attrByLocal("val"); ok {
					nid := strings.TrimSpace(decodeXMLText(v))
					if nid != "" && nid != "0" && !definedNums[nid] && !reportedNums[nid] {
						reportedNums[nid] = true
						addIssue(warnOrErr, "missingNumberingRef", part, "//numId", fmt.Sprintf("引用的编号numId=%s在%s中未定义", nid, numberingPath))
					}
				}
			}
		}
		releaseXMLScanner(sc)
	}
	return nil
}

// validateXLSXCrossRefs 校验Excel工作簿的工作表关系、共享字符串索引、样式cellXfs索引与表内关系引用完整性
// 入参: ctx 取消上下文, src 校验视图, mainPart 工作簿主部件路径, relsMapBySource 全包关系ID映射, addIssue 问题记录回调
// 返回: error 上下文取消错误
func validateXLSXCrossRefs(ctx context.Context, src *opcValidateSource, mainPart string, relsMapBySource map[string]map[string]opcValidateRel, addIssue func(ValidationSeverity, string, string, string, string)) error {
	wbNorm := validatePartKey(mainPart)
	wbRels := relsMapBySource[wbNorm]
	wbRaw, err := src.readPart(mainPart)
	if err != nil {
		return nil
	}
	var sheetParts []string
	seenSheets := make(map[string]bool)
	seenSheetNames := make(map[string]bool)
	seenSheetIDs := make(map[string]bool)
	sc := acquireXMLScannerWithDepth(wbRaw, src.maxDepth)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		loc := string(sc.localName())
		validateXMLRelRefAttrs(mainPart, loc, sc.attrs, sc.resolvePrefixBytes, wbRels, addIssue)
		if loc == "sheet" {
			name := strings.TrimSpace(sc.attrValue("name"))
			sheetID := strings.TrimSpace(sc.attrValue("sheetId"))
			rid := validateRelAttrID(sc.attrs, sc.resolvePrefixBytes)
			if name != "" {
				low := strings.ToLower(name)
				if seenSheetNames[low] {
					addIssue(ValidationError, "duplicateSheetName", mainPart, "//sheets/sheet", fmt.Sprintf("工作簿存在重复的工作表名称: %q", name))
				}
				seenSheetNames[low] = true
			}
			if sheetID != "" {
				if seenSheetIDs[sheetID] {
					addIssue(ValidationError, "duplicateSheetId", mainPart, "//sheets/sheet", fmt.Sprintf("工作簿存在重复的sheetId: %s", sheetID))
				}
				seenSheetIDs[sheetID] = true
			}
			if rid != "" {
				if rel, ok := wbRels[rid]; ok && !strings.EqualFold(rel.targetMode, "External") {
					if tgt := src.resolveTarget(wbNorm, rel.target); tgt != "" && src.hasPart(tgt) {
						tgtKey := validatePartKey(tgt)
						if !seenSheets[tgtKey] {
							seenSheets[tgtKey] = true
							sheetParts = append(sheetParts, tgt)
						}
					}
				}
			}
		}
	}
	releaseXMLScanner(sc)
	sstCount := -1
	sstUnavailable := false
	for _, r := range wbRels {
		if !strings.EqualFold(r.targetMode, "External") && matchRelType(r.relType, relTypeSharedStrings) {
			if tgt := src.resolveTarget(wbNorm, r.target); tgt != "" && src.hasPart(tgt) {
				rc, oerr := src.openPart(tgt)
				if oerr != nil {
					sstUnavailable = true
					if errors.Is(oerr, ErrLimitExceeded) {
						addIssue(ValidationWarning, "xmlPartTooLargeForFullCheck", tgt, "", fmt.Sprintf("打开sharedStrings.xml超出限额，已跳过共享字符串索引范围校验: %v", oerr))
					} else {
						addIssue(ValidationError, "unreadableSharedStrings", tgt, "", fmt.Sprintf("打开sharedStrings.xml失败: %v", oerr))
					}
				} else {
					ssc := newXMLStreamScanner(rc)
					if src.maxDepth < 0 {
						ssc.maxDepth = -1
						ssc.maxNSStack = -1
					} else if src.maxDepth > 0 {
						ssc.maxDepth = src.maxDepth
					}
					cnt := 0
					for ssc.next() {
						if (ssc.kind == xmlStart || ssc.kind == xmlSelfClose) && ssc.depth == 2 && ssc.isLocal("si") {
							cnt++
						}
					}
					serr := ssc.err()
					cerr := rc.Close()
					if serr == nil {
						serr = cerr
					}
					if serr != nil {
						sstUnavailable = true
						if errors.Is(serr, ErrLimitExceeded) {
							addIssue(ValidationWarning, "xmlPartTooLargeForFullCheck", tgt, "", fmt.Sprintf("扫描sharedStrings.xml超出限额，已跳过共享字符串索引范围校验: %v", serr))
						} else {
							addIssue(ValidationError, "unreadableSharedStrings", tgt, "", fmt.Sprintf("流式扫描sharedStrings.xml失败: %v", serr))
						}
					} else {
						sstCount = cnt
					}
				}
			}
			break
		}
	}
	cellXfsCount := -1
	for _, r := range wbRels {
		if !strings.EqualFold(r.targetMode, "External") && matchRelType(r.relType, relTypeStyles) {
			if tgt := src.resolveTarget(wbNorm, r.target); tgt != "" && src.hasPart(tgt) {
				if raw, rerr := src.readPart(tgt); rerr == nil {
					stsc := acquireXMLScannerWithDepth(raw, src.maxDepth)
					inCellXfs := false
					cnt := 0
					for stsc.next() {
						if (stsc.kind == xmlStart || stsc.kind == xmlSelfClose) && stsc.isLocal("cellXfs") {
							inCellXfs = stsc.kind == xmlStart
							continue
						}
						if stsc.kind == xmlEnd && stsc.isLocal("cellXfs") {
							inCellXfs = false
							continue
						}
						if inCellXfs && (stsc.kind == xmlStart || stsc.kind == xmlSelfClose) && stsc.isLocal("xf") {
							cnt++
						}
					}
					releaseXMLScanner(stsc)
					cellXfsCount = cnt
				}
			}
			break
		}
	}
	for _, sp := range sheetParts {
		if err := ctx.Err(); err != nil {
			return err
		}
		rc, oerr := src.openPart(sp)
		if oerr != nil {
			if errors.Is(oerr, ErrLimitExceeded) {
				addIssue(ValidationWarning, "xmlPartTooLargeForFullCheck", sp, "", fmt.Sprintf("打开工作表部件超出限额，已跳过工作表交叉引用校验: %v", oerr))
			} else {
				addIssue(ValidationError, "unreadableXMLPart", sp, "", fmt.Sprintf("打开工作表部件失败: %v", oerr))
			}
			continue
		}
		relMap := relsMapBySource[validatePartKey(sp)]
		ssc := newXMLStreamScanner(rc)
		if src.maxDepth < 0 {
			ssc.maxDepth = -1
			ssc.maxNSStack = -1
		} else if src.maxDepth > 0 {
			ssc.maxDepth = src.maxDepth
		}
		inSharedCell := false
		curCellRef := ""
		for ssc.next() {
			if ssc.kind == xmlEnd && ssc.isLocal("c") {
				inSharedCell = false
				curCellRef = ""
				continue
			}
			if ssc.kind != xmlStart && ssc.kind != xmlSelfClose {
				continue
			}
			loc := string(ssc.localName())
			validateXMLRelRefAttrs(sp, loc, ssc.attrs, ssc.resolvePrefixBytes, relMap, addIssue)
			if loc == "c" {
				curCellRef = ssc.attrValue("r")
				tVal := ssc.attrValue("t")
				inSharedCell = ssc.kind == xmlStart && tVal == "s"
				if sRaw := strings.TrimSpace(ssc.attrValue("s")); sRaw != "" && cellXfsCount >= 0 {
					sIdx, perr := strconv.Atoi(sRaw)
					if perr != nil || sIdx < 0 || sIdx >= cellXfsCount {
						addIssue(ValidationError, "invalidStyleIndex", sp, fmt.Sprintf("//c[@r=%q]/@s", curCellRef), fmt.Sprintf("单元格%s样式索引s=%s超出cellXfs范围[0,%d)", curCellRef, sRaw, cellXfsCount))
					}
				}
				continue
			}
			if inSharedCell && !sstUnavailable && loc == "v" && ssc.kind == xmlStart {
				valStr, verr := ssc.readElementText()
				if verr == nil {
					valStr = strings.TrimSpace(valStr)
					if valStr != "" {
						idx, perr := strconv.Atoi(valStr)
						if sstCount < 0 {
							addIssue(ValidationError, "invalidSharedStringIndex", sp, fmt.Sprintf("//c[@r=%q]/v", curCellRef), fmt.Sprintf("单元格%s引用了共享字符串索引%s但工作簿缺少sharedStrings.xml", curCellRef, valStr))
						} else if perr != nil || idx < 0 || idx >= sstCount {
							addIssue(ValidationError, "invalidSharedStringIndex", sp, fmt.Sprintf("//c[@r=%q]/v", curCellRef), fmt.Sprintf("单元格%s共享字符串索引%s超出范围[0,%d)", curCellRef, valStr, sstCount))
						}
					}
				}
			}
		}
		serr := ssc.err()
		cerr := rc.Close()
		if serr == nil {
			serr = cerr
		}
		if serr != nil {
			if errors.Is(serr, ErrLimitExceeded) {
				addIssue(ValidationWarning, "xmlPartTooLargeForFullCheck", sp, "", fmt.Sprintf("流式扫描工作表部件超出限额: %v", serr))
			} else {
				addIssue(ValidationError, "unreadableXMLPart", sp, "", fmt.Sprintf("流式扫描工作表部件失败: %v", serr))
			}
		}
	}
	return nil
}

// validatePPTXCrossRefs 校验PowerPoint演示文稿及独立单页幻灯片包的幻灯片、版式、备注页、母版与媒体跨部件关系引用完整性
// 入参: ctx 取消上下文, src 校验视图, mainPart 演示文稿或独立幻灯片主部件路径, mainIsSlideOnly 是否为独立单页幻灯片包, relsBySource 全包关系列表, relsMapBySource 全包关系ID映射, addIssue 问题记录回调
// 返回: error 上下文取消错误
func validatePPTXCrossRefs(ctx context.Context, src *opcValidateSource, mainPart string, mainIsSlideOnly bool, relsBySource map[string][]opcValidateRel, relsMapBySource map[string]map[string]opcValidateRel, addIssue func(ValidationSeverity, string, string, string, string)) error {
	mainNorm := validatePartKey(mainPart)
	mainRels := relsMapBySource[mainNorm]
	var slideParts []string
	var masterParts []string
	seenSlides := make(map[string]bool)
	seenMasters := make(map[string]bool)
	layoutSet := make(map[string]bool)
	notesSet := make(map[string]bool)
	if mainIsSlideOnly {
		seenSlides[mainNorm] = true
		slideParts = append(slideParts, mainPart)
	} else {
		raw, err := src.readPart(mainPart)
		if err != nil {
			return nil
		}
		sc := acquireXMLScannerWithDepth(raw, src.maxDepth)
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			loc := string(sc.localName())
			validateXMLRelRefAttrs(mainPart, loc, sc.attrs, sc.resolvePrefixBytes, mainRels, addIssue)
			if loc == "sldId" || loc == "sldMasterId" {
				rid := validateRelAttrID(sc.attrs, sc.resolvePrefixBytes)
				if rid == "" {
					continue
				}
				if rel, ok := mainRels[rid]; ok && !strings.EqualFold(rel.targetMode, "External") {
					if tgt := src.resolveTarget(mainNorm, rel.target); tgt != "" && src.hasPart(tgt) {
						tgtKey := validatePartKey(tgt)
						if loc == "sldId" {
							if !seenSlides[tgtKey] {
								seenSlides[tgtKey] = true
								slideParts = append(slideParts, tgt)
							}
						} else if !seenMasters[tgtKey] {
							seenMasters[tgtKey] = true
							masterParts = append(masterParts, tgt)
						}
					}
				}
			}
		}
		releaseXMLScanner(sc)
	}
	for _, sp := range slideParts {
		if err := ctx.Err(); err != nil {
			return err
		}
		spNorm := validatePartKey(sp)
		hasLayout := false
		for _, r := range relsBySource[spNorm] {
			if strings.EqualFold(r.targetMode, "External") {
				continue
			}
			lowType := strings.ToLower(r.relType)
			if strings.HasSuffix(lowType, "/slidelayout") {
				if tgt := src.resolveTarget(spNorm, r.target); tgt != "" && src.hasPart(tgt) {
					hasLayout = true
					layoutSet[tgt] = true
				}
			} else if strings.HasSuffix(lowType, "/notesslide") {
				if tgt := src.resolveTarget(spNorm, r.target); tgt != "" && src.hasPart(tgt) {
					notesSet[tgt] = true
				}
			}
		}
		if !hasLayout {
			addIssue(ValidationError, "missingSlideLayout", sp, "", fmt.Sprintf("幻灯片%q缺少指向有效slideLayout的关系", sp))
		}
		if sraw, serr := src.readPart(sp); serr == nil {
			ssc := acquireXMLScannerWithDepth(sraw, src.maxDepth)
			relMap := relsMapBySource[spNorm]
			for ssc.next() {
				if ssc.kind != xmlStart && ssc.kind != xmlSelfClose {
					continue
				}
				validateXMLRelRefAttrs(sp, string(ssc.localName()), ssc.attrs, ssc.resolvePrefixBytes, relMap, addIssue)
			}
			releaseXMLScanner(ssc)
		}
	}
	layouts := make([]string, 0, len(layoutSet))
	for lp := range layoutSet {
		layouts = append(layouts, lp)
	}
	sort.Strings(layouts)
	for _, lp := range layouts {
		if err := ctx.Err(); err != nil {
			return err
		}
		lpNorm := validatePartKey(lp)
		hasMaster := false
		for _, r := range relsBySource[lpNorm] {
			if !strings.EqualFold(r.targetMode, "External") && strings.HasSuffix(strings.ToLower(r.relType), "/slidemaster") {
				if tgt := src.resolveTarget(lpNorm, r.target); tgt != "" && src.hasPart(tgt) {
					hasMaster = true
					tgtKey := validatePartKey(tgt)
					if !seenMasters[tgtKey] {
						seenMasters[tgtKey] = true
						masterParts = append(masterParts, tgt)
					}
				}
			}
		}
		if !hasMaster {
			addIssue(ValidationError, "missingSlideMaster", lp, "", fmt.Sprintf("幻灯片版式%q缺少指向有效slideMaster的关系", lp))
		}
		if lraw, lerr := src.readPart(lp); lerr == nil {
			lsc := acquireXMLScannerWithDepth(lraw, src.maxDepth)
			relMap := relsMapBySource[lpNorm]
			for lsc.next() {
				if lsc.kind != xmlStart && lsc.kind != xmlSelfClose {
					continue
				}
				validateXMLRelRefAttrs(lp, string(lsc.localName()), lsc.attrs, lsc.resolvePrefixBytes, relMap, addIssue)
			}
			releaseXMLScanner(lsc)
		}
	}
	notesSlides := make([]string, 0, len(notesSet))
	for np := range notesSet {
		notesSlides = append(notesSlides, np)
	}
	sort.Strings(notesSlides)
	for _, np := range notesSlides {
		if err := ctx.Err(); err != nil {
			return err
		}
		npNorm := validatePartKey(np)
		if nraw, nerr := src.readPart(np); nerr == nil {
			nsc := acquireXMLScannerWithDepth(nraw, src.maxDepth)
			relMap := relsMapBySource[npNorm]
			for nsc.next() {
				if nsc.kind != xmlStart && nsc.kind != xmlSelfClose {
					continue
				}
				validateXMLRelRefAttrs(np, string(nsc.localName()), nsc.attrs, nsc.resolvePrefixBytes, relMap, addIssue)
			}
			releaseXMLScanner(nsc)
		}
	}
	for _, mp := range masterParts {
		if err := ctx.Err(); err != nil {
			return err
		}
		mpNorm := validatePartKey(mp)
		if mraw, merr := src.readPart(mp); merr == nil {
			msc := acquireXMLScannerWithDepth(mraw, src.maxDepth)
			relMap := relsMapBySource[mpNorm]
			for msc.next() {
				if msc.kind != xmlStart && msc.kind != xmlSelfClose {
					continue
				}
				validateXMLRelRefAttrs(mp, string(msc.localName()), msc.attrs, msc.resolvePrefixBytes, relMap, addIssue)
			}
			releaseXMLScanner(msc)
		}
	}
	return nil
}

// Validate 对可读写OPCPackage执行ECMA-376标准合规、内容类型、关系完整性、XML语法规范与跨部件引用校验
// 入参: ctx 取消上下文, opts 可选校验开关（零值与省略参数均默认启用XML语法规范与跨部件引用校验）
// 返回: []ValidationIssue 合规问题列表, error 参数、关闭、取消或不可恢复错误
func (p *OPCPackage) Validate(ctx context.Context, opts ...ValidateOptions) ([]ValidationIssue, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if p == nil {
		return nil, ErrNilArgument
	}
	p.mu.RLock()
	defer p.mu.RUnlock()
	if p.closed || p.isUninitializedLocked() {
		return nil, os.ErrClosed
	}
	opt := resolveValidateOptions(opts)
	src := newValidateSourceFromOPCPackageLocked(p)
	return validateOPCSource(ctx, src, opt)
}

// Validate 对已打开的Reader文档执行ECMA-376标准合规、内容类型、关系完整性、XML语法规范与跨部件引用校验
// 入参: ctx 取消上下文, opts 可选校验开关（零值与省略参数均默认启用XML语法规范与跨部件引用校验）
// 返回: []ValidationIssue 合规问题列表, error 关闭、取消或不可恢复错误
func (r *Reader) Validate(ctx context.Context, opts ...ValidateOptions) ([]ValidationIssue, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if !r.acquireRead() {
		return nil, os.ErrClosed
	}
	defer r.releaseRead()
	if r.pkg == nil {
		return nil, os.ErrClosed
	}
	opt := resolveValidateOptions(opts)
	src := newValidateSourceFromReadOnly(r.pkg)
	return validateOPCSource(ctx, src, opt)
}

// resolveRWPartName 将规范或百分号编码部件路径解析为可读写OPCPackage内部实际登记路径
// 入参: name 部件路径
// 返回: string OPCPackage内部登记路径
func (s *opcValidateSource) resolveRWPartName(name string) string {
	if s.rwPartNames != nil {
		if norm := normalizeOPCPartName(name); norm != "" {
			if realName, ok := s.rwPartNames[norm]; ok {
				return realName
			}
		}
		if canon := canonicalOPCPartKey(name); canon != "" {
			if realName, ok := s.rwPartNames[canon]; ok {
				return realName
			}
		}
	}
	return name
}

// hasPart 判断校验视图内是否存在指定规范化部件路径
// 入参: name 部件路径
// 返回: bool 是否存在
func (s *opcValidateSource) hasPart(name string) bool {
	if s.roPkg != nil {
		return s.roPkg.hasPart(name)
	}
	norm := normalizeOPCPartName(name)
	if norm != "" && s.partSet[norm] {
		return true
	}
	canon := canonicalOPCPartKey(name)
	return canon != "" && s.partSet[canon]
}

// readPart 从校验视图读取指定部件完整字节内容
// 入参: name 部件路径
// 返回: []byte 部件内容, error 读取错误
func (s *opcValidateSource) readPart(name string) ([]byte, error) {
	if s.roPkg != nil {
		if strings.HasSuffix(strings.ToLower(validatePartKey(name)), ".rels") {
			return s.roPkg.readRelsPart(name)
		}
		return s.roPkg.readPart(name)
	}
	return s.rwPkg.readPartLocked(s.resolveRWPartName(name))
}

// openPart 从校验视图打开指定部件的流式只读读取器以安全校验大工作表部件
// 入参: name 部件路径
// 返回: io.ReadCloser 部件流, error 打开错误
func (s *opcValidateSource) openPart(name string) (io.ReadCloser, error) {
	if s.roPkg != nil {
		return s.roPkg.openPart(name)
	}
	resolvedName := s.resolveRWPartName(name)
	norm := normalizeOPCPartName(resolvedName)
	if pt, ok := s.rwPkg.parts[norm]; ok && pt != nil && !pt.modified && pt.rawZip != nil && pt.rawIdx >= 0 {
		return pt.rawZip.open(pt.rawIdx, 0)
	}
	data, err := s.rwPkg.readPartLocked(resolvedName)
	if err != nil {
		return nil, err
	}
	return io.NopCloser(bytes.NewReader(data)), nil
}

// resolveTarget 相对源部件路径解析非外部目标部件路径（逃逸返回空串）
// 入参: srcPart 源部件路径（空串表示包根）, target 关系目标
// 返回: string 解析后的规范化路径
func (s *opcValidateSource) resolveTarget(srcPart, target string) string {
	if s.roPkg != nil {
		return s.roPkg.resolveTarget(srcPart, target)
	}
	return resolveOPCRelTargetPath(srcPart, target)
}
