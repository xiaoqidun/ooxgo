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
	"archive/zip"
	"bytes"
	"compress/flate"
	"context"
	"crypto"
	"crypto/ecdsa"
	"crypto/ed25519"
	"crypto/rand"
	"crypto/rsa"
	"crypto/sha1"
	"crypto/sha256"
	"crypto/sha512"
	"crypto/subtle"
	"crypto/x509"
	"crypto/x509/pkix"
	"encoding/asn1"
	"encoding/base64"
	"encoding/binary"
	"encoding/xml"
	"errors"
	"fmt"
	"hash"
	"io"
	"math"
	"math/big"
	"net/url"
	"path"
	"sort"
	"strconv"
	"strings"
	"sync"
	"time"
	"unicode/utf16"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
	baseimg "github.com/xiaoqidun/ooxgo/internal/base/image"
)

// XML扫描事件类型枚举
const (
	xmlEOF xmlEventKind = iota
	xmlStart
	xmlEnd
	xmlSelfClose
	xmlText
	xmlComment
	xmlPI
)

// OOXML常用关系类型与内容类型常量
const (
	relPrefixTransitional       = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
	relPrefixStrict             = "http://purl.oclc.org/ooxml/officeDocument/relationships/"
	nsMarkupCompat              = "http://schemas.openxmlformats.org/markup-compatibility/2006"
	relTypeOfficeDocument       = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
	relTypeStrictOfficeDocument = "http://purl.oclc.org/ooxml/officeDocument/relationships/officeDocument"
	relTypeCoreProps            = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"
	relTypeExtProps             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties"
	relTypeCustomProps          = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/custom-properties"
	relTypeTheme                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme"
	relTypeThemeOverride        = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/themeOverride"
	relTypeImage                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
	relTypeHyperlink            = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
	relTypeChart                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart"
	relTypeChartEx              = "http://schemas.microsoft.com/office/2014/relationships/chartEx"
	relTypeDiagramDrawing       = "http://schemas.microsoft.com/office/2007/relationships/diagramDrawing"
	relTypeDiagramData          = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramData"
	relTypeDiagramLayout        = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramLayout"
	relTypeDiagramColors        = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramColors"
	relTypeDiagramQuickStyle    = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/diagramQuickStyle"
	relTypeVMLDrawing           = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/vmlDrawing"
	relTypeFootnotes            = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes"
	relTypeEndnotes             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes"
	relTypeComments             = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments"
	relTypeTable                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/table"
	relTypeTableStyles          = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/tableStyles"
	relTypeNotesSlide           = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/notesSlide"
	relTypeDrawing              = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
	relTypeFont                 = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/font"
	relTypeStyles               = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
	relTypeSharedStrings        = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
	relTypeCustomXML            = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXml"
	relTypeCustomXMLProps       = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/customXmlProps"
	relTypeDigSigOrigin         = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin"
	relTypeDigSigSignature      = "http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/signature"
	relTypeVBAProject           = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"
	relTypeThumbnail            = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail"
	ctRels                      = "application/vnd.openxmlformats-package.relationships+xml"
	ctCoreProps                 = "application/vnd.openxmlformats-package.core-properties+xml"
	ctExtProps                  = "application/vnd.openxmlformats-officedocument.extended-properties+xml"
	ctCustomProps               = "application/vnd.openxmlformats-officedocument.custom-properties+xml"
	ctCustomXMLProps            = "application/vnd.openxmlformats-officedocument.customXmlProperties+xml"
	ctVBAProject                = "application/vnd.ms-office.vbaProject"
	ctDigSigOrigin              = "application/vnd.openxmlformats-package.digital-signature-origin"
	ctDigSigXML                 = "application/vnd.openxmlformats-package.digital-signature-xmlsignature+xml"
	ctDigSigCert                = "application/vnd.openxmlformats-package.digital-signature-certificate"
	customPropsDefaultFmtID     = "{D5CDD505-2E9C-101B-9397-08002B2CF9AE}"
	xmlMaxEntityScanLen         = 16
	ctXML                       = "application/xml"
	ctWordMain                  = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
	ctExcelMain                 = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
	ctExcelMacro                = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
	ctExcelTemplate             = "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"
	ctExcelMacroTemplate        = "application/vnd.ms-excel.template.macroEnabled.main+xml"
	ctPPTMain                   = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
	opcRelTransformURI          = "http://schemas.openxmlformats.org/package/2006/RelationshipTransform"
	xmlNSURI                    = "http://www.w3.org/XML/1998/namespace"
	xmlDSigNS                   = "http://www.w3.org/2000/09/xmldsig#"
	xmlC14N10URI                = "http://www.w3.org/TR/2001/REC-xml-c14n-20010315"
	xmlDSigObjectTypeURI        = "http://www.w3.org/2000/09/xmldsig#Object"
	nsOPCXMLDSig                = "http://schemas.openxmlformats.org/package/2006/digital-signature"
	nsMSDigSig                  = "http://schemas.microsoft.com/office/2006/digsig"
	xmlEnvelopedSigURI          = "http://www.w3.org/2000/09/xmldsig#enveloped-signature"
)

// OOXML常用度量单位换算与OPC读取预分配上限常量
const (
	emuPerPt              = 12700.0
	twipsPerPt            = 20.0
	halfPtPerPt           = 2.0
	opcReadPartMaxInitCap = 4 << 20
)

// OPC容器媒体魔数、CMS时间戳OID与标记兼容性默认支持命名空间集合
var (
	oidCMSSignedData     = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 7, 2}
	oidTSTInfo           = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 9, 16, 1, 4}
	oidAttrContentType   = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 9, 3}
	oidAttrMessageDigest = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 9, 4}
	oidHashSHA1          = asn1.ObjectIdentifier{1, 3, 14, 3, 2, 26}
	oidHashSHA256        = asn1.ObjectIdentifier{2, 16, 840, 1, 101, 3, 4, 2, 1}
	oidHashSHA384        = asn1.ObjectIdentifier{2, 16, 840, 1, 101, 3, 4, 2, 2}
	oidHashSHA512        = asn1.ObjectIdentifier{2, 16, 840, 1, 101, 3, 4, 2, 3}
	oidRSAEncryption     = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 1, 1}
	oidSHA1WithRSA       = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 1, 5}
	oidMGF1              = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 1, 8}
	oidRSASSAPSS         = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 1, 10}
	oidSHA256WithRSA     = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 1, 11}
	oidSHA384WithRSA     = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 1, 12}
	oidSHA512WithRSA     = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 1, 13}
	oidECPublicKey       = asn1.ObjectIdentifier{1, 2, 840, 10045, 2, 1}
	oidECDSAWithSHA1     = asn1.ObjectIdentifier{1, 2, 840, 10045, 4, 1}
	oidECDSAWithSHA256   = asn1.ObjectIdentifier{1, 2, 840, 10045, 4, 3, 2}
	oidECDSAWithSHA384   = asn1.ObjectIdentifier{1, 2, 840, 10045, 4, 3, 3}
	oidECDSAWithSHA512   = asn1.ObjectIdentifier{1, 2, 840, 10045, 4, 3, 4}
	oidEd25519           = asn1.ObjectIdentifier{1, 3, 101, 112}
	asfHeaderGUID        = [16]byte{0x30, 0x26, 0xB2, 0x75, 0x8E, 0x66, 0xCF, 0x11, 0xA6, 0xD9, 0x00, 0xAA, 0x00, 0x62, 0xCE, 0x6C}
	asfVideoStreamGUID   = [16]byte{0xC0, 0xEF, 0x19, 0xBC, 0x4D, 0x5B, 0xCF, 0x11, 0xA8, 0xFD, 0x00, 0x80, 0x5F, 0x5C, 0x44, 0x2B}
	mcKnownSupportedURIs = map[string]bool{
		"http://schemas.openxmlformats.org/wordprocessingml/2006/main":           true,
		"http://purl.oclc.org/ooxml/wordprocessingml/main":                       true,
		"http://schemas.openxmlformats.org/spreadsheetml/2006/main":              true,
		"http://purl.oclc.org/ooxml/spreadsheetml/main":                          true,
		"http://schemas.openxmlformats.org/presentationml/2006/main":             true,
		"http://purl.oclc.org/ooxml/presentationml/main":                         true,
		"http://schemas.openxmlformats.org/drawingml/2006/main":                  true,
		"http://purl.oclc.org/ooxml/drawingml/main":                              true,
		"http://schemas.openxmlformats.org/drawingml/2006/chart":                 true,
		"http://purl.oclc.org/ooxml/drawingml/chart":                             true,
		"http://schemas.openxmlformats.org/drawingml/2006/diagram":               true,
		"http://purl.oclc.org/ooxml/drawingml/diagram":                           true,
		"http://schemas.openxmlformats.org/drawingml/2006/picture":               true,
		"http://purl.oclc.org/ooxml/drawingml/picture":                           true,
		"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing": true,
		"http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing":             true,
		"http://schemas.openxmlformats.org/officeDocument/2006/math":             true,
		"http://purl.oclc.org/ooxml/officeDocument/math":                         true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingGroup":      true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingCanvas":     true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingShape":      true,
		"http://schemas.microsoft.com/office/word/2010/wordprocessingDrawing":    true,
		"http://schemas.microsoft.com/office/word/2010/wordml":                   true,
		"http://schemas.microsoft.com/office/word/2012/wordml":                   true,
		"http://schemas.microsoft.com/office/drawing/2010/main":                  true,
		"http://schemas.microsoft.com/office/drawing/2016/SVG/main":              true,
		"http://schemas.microsoft.com/office/drawing/2007/8/2/chart":             true,
		"http://schemas.microsoft.com/office/drawing/2012/chart":                 true,
		"http://schemas.microsoft.com/office/drawing/2014/chartex":               true,
		"http://schemas.microsoft.com/office/drawing/2015/9/8/chartex":           true,
		"http://schemas.microsoft.com/office/spreadsheetml/2009/9/main":          true,
		"http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac":            true,
		"http://schemas.microsoft.com/office/powerpoint/2010/main":               true,
		"http://schemas.microsoft.com/office/powerpoint/2012/main":               true,
		"urn:schemas-microsoft-com:vml":                                          true,
		"urn:schemas-microsoft-com:office:office":                                true,
	}
)

// DocCustomProperty 表示OOXML文档自定义属性条目（docProps/custom.xml）
type DocCustomProperty struct {
	Name     string `json:"name"`
	Type     string `json:"type"`
	Value    any    `json:"value,omitempty"`
	FormatID string `json:"formatId,omitempty"`
}

// DocProperties 表示OOXML文档核心、扩展与自定义元数据属性
type DocProperties struct {
	Title          string              `json:"title,omitempty"`
	Subject        string              `json:"subject,omitempty"`
	Creator        string              `json:"creator,omitempty"`
	Keywords       string              `json:"keywords,omitempty"`
	Description    string              `json:"description,omitempty"`
	LastModifiedBy string              `json:"lastModifiedBy,omitempty"`
	Created        string              `json:"created,omitempty"`
	Modified       string              `json:"modified,omitempty"`
	Category       string              `json:"category,omitempty"`
	ContentStatus  string              `json:"contentStatus,omitempty"`
	Revision       string              `json:"revision,omitempty"`
	Identifier     string              `json:"identifier,omitempty"`
	Language       string              `json:"language,omitempty"`
	Version        string              `json:"version,omitempty"`
	Application    string              `json:"application,omitempty"`
	Company        string              `json:"company,omitempty"`
	Manager        string              `json:"manager,omitempty"`
	Template       string              `json:"template,omitempty"`
	AppVersion     string              `json:"appVersion,omitempty"`
	Pages          int                 `json:"pages,omitempty"`
	Words          int                 `json:"words,omitempty"`
	Characters     int                 `json:"characters,omitempty"`
	Lines          int                 `json:"lines,omitempty"`
	Paragraphs     int                 `json:"paragraphs,omitempty"`
	Slides         int                 `json:"slides,omitempty"`
	Notes          int                 `json:"notes,omitempty"`
	HiddenSlides   int                 `json:"hiddenSlides,omitempty"`
	Custom         []DocCustomProperty `json:"custom,omitempty"`
}

// CustomXMLPart 表示OOXML文档内嵌入的自定义XML数据部件及其属性元数据
type CustomXMLPart struct {
	Path          string
	ItemPropsPath string
	ItemID        string
	SchemaURIs    []string
	Data          []byte
	PropsXML      []byte
}

// DigitalSignatureInfo 表示OPC包内单个XML-DSig数字签名的元数据、证书链与密码学验签结果
type DigitalSignatureInfo struct {
	PartPath           string
	Signer             string
	Subject            string
	Issuer             string
	SerialNumber       string
	NotBefore          string
	NotAfter           string
	SignedAt           string
	DigestAlgorithm    string
	SignatureAlgorithm string
	SignedParts        []string
	Valid              bool
	Error              string
	Certificate        *x509.Certificate
	Certificates       []*x509.Certificate
	CertChainValid     bool
	CertVerifyError    string
	TimestampValid     bool
	TimestampTime      string
	SignatureComments  string
	SignaturePurpose   string
}

// DigitalSignatureOptions 配置ECMA-376 Part 2 XML-DSig数字签名签发参数
type DigitalSignatureOptions struct {
	Signer         crypto.Signer
	Certificates   []*x509.Certificate
	Hash           crypto.Hash
	UsePSS         bool
	SignTime       time.Time
	Comments       string
	CommitmentType string
	SignatureID    string
	SignatureImage []byte
}

// opcRel 表示OPC部件关系条目
type opcRel struct {
	ID         string
	Type       string
	Target     string
	TargetMode string
}

// opcPackage 表示基于ZIP的只读OPC文档容器
type opcPackage struct {
	files          map[string]*zip.File
	warning        WarningFunc
	strict         bool
	relsMu         sync.RWMutex
	relsCache      map[string]map[string]opcRel
	relsOrderCache map[string][]opcRel
	ctOnce         sync.Once
	contentTypes   map[string]string
	defaultTypes   map[string]string
	propsOnce      sync.Once
	props          DocProperties
	sigPartsOnce   sync.Once
	sigParts       map[string]bool
}

// opcWriterPart 表示待写入OPC容器的单个部件
type opcWriterPart struct {
	name        string
	contentType string
	data        []byte
	rawFile     *zip.File
}

// opcMediaKey 表示统一媒体去重池的扩展名与内容SHA-256复合键
type opcMediaKey struct {
	ext string
	sum [32]byte
}

// opcMediaPending 保存源包中待按需计算哈希的已有媒体部件条目
type opcMediaPending struct {
	part string
	ext  string
	zf   *zip.File
}

// opcMediaPool 提供OOXML容器内跨部件复用的媒体路径分配与按内容哈希严格去重池
type opcMediaPool struct {
	prefix      string
	prefixLower string
	nextIndex   int
	byHash      map[opcMediaKey]string
	used        map[string]bool
	pending     []opcMediaPending
}

// opcWriter 表示高速流式OPC容器写出器
type opcWriter struct {
	parts            []opcWriterPart
	partIndex        map[string]int
	defaults         map[string]string
	rootRels         []opcRel
	partRels         map[string][]opcRel
	hasProps         bool
	props            DocProperties
	compressionLevel int
}

// pooledFlateReadCloser 封装池化FlateReader以便关闭时自动归还
type pooledFlateReadCloser struct {
	fr     *gfxgo.FlateReader
	closed bool
}

// pooledFlateWriteCloser 封装池化FlateWriter以便关闭时刷出并归还
type pooledFlateWriteCloser struct {
	fw     *gfxgo.FlateWriter
	closed bool
}

// xmlEventKind 表示XML流扫描事件类型
type xmlEventKind uint8

// xmlAttr 表示零分配XML属性名值切片视图
type xmlAttr struct {
	name  []byte
	value []byte
}

// xmlNSBinding 表示零分配XML命名空间前缀与URI作用域绑定条目
type xmlNSBinding struct {
	prefix []byte
	uri    []byte
	depth  int
}

// xmlScanner 提供面向OOXML热路径的零反射字节流XML扫描器（支持可选单遍严格XML 1.0良构性校验）
type xmlScanner struct {
	data              []byte
	pos               int
	tagStart          int
	depth             int
	pendingPop        bool
	kind              xmlEventKind
	rawName           []byte
	local             []byte
	text              []byte
	attrs             []xmlAttr
	attrScratch       [16]xmlAttr
	nsStack           []xmlNSBinding
	nsScratch         [16]xmlNSBinding
	inCDATA           bool
	emitComments      bool
	emitPI            bool
	strict            bool
	strictErr         error
	strictStack       [][]byte
	strictSeenRoot    bool
	strictRootDone    bool
	strictSeenDoctype bool
}

// c14nAttr 表示用于XML规范化的已解码属性项
type c14nAttr struct {
	rawName string
	prefix  string
	local   string
	nsURI   string
	value   string
}

// c14nNS 表示单个XML命名空间前缀与URI声明
type c14nNS struct {
	prefix string
	uri    string
}

// c14nSpec 表示已解析的W3C XML规范化算法模式配置
type c14nSpec struct {
	exclusive    bool
	v11          bool
	withComments bool
}

// c14nContext 保存文档子集根节点从已省略祖先继承的命名空间与xml:*属性链
type c14nContext struct {
	ns       map[string]string
	xmlAttrs []c14nAttr
	xmlBases []string
}

// c14nURI 保存按RFC 3986第3节拆解且剥离片段后的URI原始组件
type c14nURI struct {
	scheme    string
	hasScheme bool
	authority string
	hasAuth   bool
	path      string
	query     string
	hasQuery  bool
}

// c14nNode 表示用于XML-DSig C14N规范化的轻量文档树节点
type c14nNode struct {
	isText    bool
	isComment bool
	isPI      bool
	rawName   string
	prefix    string
	local     string
	nsURI     string
	attrs     []c14nAttr
	nsDecls   []c14nNS
	text      string
	children  []*c14nNode
	prolog    []*c14nNode
	epilog    []*c14nNode
}

// xmlDSigTransform 表示XML-DSig Reference中的单步转换配置
type xmlDSigTransform struct {
	algorithm         string
	inclusivePrefixes []string
	sourceIDs         map[string]bool
	sourceTypes       map[string]bool
}

// xmlDSigReference 表示XML-DSig SignedInfo或Manifest中的单条引用摘要描述
type xmlDSigReference struct {
	uri          string
	transforms   []xmlDSigTransform
	digestMethod string
	digestValue  string
}

// xmlDSigManifestBlock 表示签名文档内单个Manifest元素及其祖先ID集合与引用列表
type xmlDSigManifestBlock struct {
	id          string
	ancestorIDs []string
	refs        []xmlDSigReference
}

// ecdsaASN1Sig 用于将ECDSA ASN.1 DER签名转换为XML-DSig定长拼接格式
type ecdsaASN1Sig struct {
	R *big.Int
	S *big.Int
}

// rfc3161ContentInfo 映射CMS ContentInfo顶层ASN.1结构
type rfc3161ContentInfo struct {
	ContentType asn1.ObjectIdentifier
	Content     asn1.RawValue `asn1:"explicit,tag:0"`
}

// rfc3161EncapContentInfo 映射CMS EncapsulatedContentInfo结构
type rfc3161EncapContentInfo struct {
	EContentType asn1.ObjectIdentifier
	EContent     asn1.RawValue `asn1:"optional,explicit,tag:0"`
}

// rfc3161MessageImprint 映射RFC 3161 TSTInfo中的消息摘要结构
type rfc3161MessageImprint struct {
	HashAlgorithm pkix.AlgorithmIdentifier
	HashedMessage []byte
}

// cmsAttribute 映射RFC 5652 CMS SignedAttributes中的单个属性结构
type cmsAttribute struct {
	Type   asn1.ObjectIdentifier
	Values asn1.RawValue `asn1:"set"`
}

// cmsIssuerAndSerialNumber 映射RFC 5652 SignerIdentifier的签发者与序列号结构
type cmsIssuerAndSerialNumber struct {
	Issuer       asn1.RawValue
	SerialNumber *big.Int
}

// Sign 对指定OPC文档包追加签发一条合规ECMA-376 Part 2 XML-DSig数字签名并写出至目标流
// 入参: r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, opts 数字签名签发配置
// 返回: error 签发或写出错误
func Sign(r io.ReaderAt, size int64, w io.Writer, opts DigitalSignatureOptions) error {
	return SignContext(context.Background(), r, size, w, opts)
}

// SignContext 携带Context对指定OPC文档包追加签发一条合规ECMA-376 Part 2 XML-DSig数字签名（支持多签名叠加）
// 入参: ctx 取消Context, r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, opts 数字签名签发配置
// 返回: error 签发、写出或取消错误
func SignContext(ctx context.Context, r io.ReaderAt, size int64, w io.Writer, opts DigitalSignatureOptions) error {
	return signOPCPackageWithCompressionLevel(ctx, r, size, w, opts, flate.DefaultCompression, false)
}

// signOPCPackageWithCompressionLevel 携带可选DEFLATE压缩级别对OPC包追加签发单条XML-DSig数字签名
// 入参: ctx 取消Context, r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, opts 数字签名签发配置, compLevel 目标DEFLATE压缩级别, hasCompLevel 是否显式指定压缩级别
// 返回: error 签发、写出或取消错误
func signOPCPackageWithCompressionLevel(ctx context.Context, r io.ReaderAt, size int64, w io.Writer, opts DigitalSignatureOptions, compLevel int, hasCompLevel bool) error {
	return signOPCPackageMulti(ctx, r, size, w, []DigitalSignatureOptions{opts}, compLevel, hasCompLevel)
}

// signOPCPackageMulti 单次解包与单次写出完成多条ECMA-376 Part 2 XML-DSig数字签名叠加并透传DEFLATE压缩级别
// 入参: ctx 取消Context, r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, sigs 待追加签名配置列表, compLevel 目标DEFLATE压缩级别, hasCompLevel 是否显式指定压缩级别
// 返回: error 签发、写出或取消错误
func signOPCPackageMulti(ctx context.Context, r io.ReaderAt, size int64, w io.Writer, sigs []DigitalSignatureOptions, compLevel int, hasCompLevel bool) error {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if r == nil || w == nil {
		return ErrNilArgument
	}
	if size <= 0 || len(sigs) == 0 {
		return ErrInvalidArgument
	}
	type resolvedSigSpec struct {
		opts          DigitalSignatureOptions
		hashID        crypto.Hash
		hashNew       func() hash.Hash
		digestURI     string
		sigURI        string
		isECDSA       bool
		ecdsaKeyBytes int
	}
	specs := make([]resolvedSigSpec, len(sigs))
	for i, opts := range sigs {
		hashID, hashNew, digestURI, sigURI, isECDSA, ecdsaKeyBytes, err := resolveXMLDSigSignSpec(opts)
		if err != nil {
			return err
		}
		specs[i] = resolvedSigSpec{
			opts:          opts,
			hashID:        hashID,
			hashNew:       hashNew,
			digestURI:     digestURI,
			sigURI:        sigURI,
			isECDSA:       isECDSA,
			ecdsaKeyBytes: ecdsaKeyBytes,
		}
	}
	pkg, err := openOPC(r, size)
	if err != nil {
		return fmt.Errorf("%w: %v", ErrUnsupportedFormat, err)
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	originPath := "_xmlsignatures/origin.sigs"
	hasOriginRel := false
	if originRel, ok := pkg.firstRelByType("", relTypeDigSigOrigin); ok && !strings.EqualFold(originRel.TargetMode, "External") {
		if target := pkg.resolveTarget("", originRel.Target); target != "" {
			if f, fok := pkg.files[target]; fok {
				originPath = cleanOPCPartPath(f.Name)
			} else {
				originPath = cleanOPCPartPath(originRel.Target)
			}
			hasOriginRel = true
		}
	}
	sigDir := path.Dir(originPath)
	if sigDir == "." || sigDir == "/" {
		sigDir = "_xmlsignatures"
	}
	ow := newOPCWriter()
	if hasCompLevel {
		ow.setCompressionLevel(compLevel)
	}
	for ext, ct := range pkg.defaultContentTypes() {
		ow.setDefaultContentType(ext, ct)
	}
	if _, exists := ow.defaults["sigs"]; !exists {
		ow.setDefaultContentType("sigs", ctDigSigOrigin)
	}
	partList := pkg.listParts()
	for _, part := range partList {
		if err := ctx.Err(); err != nil {
			return err
		}
		norm := normalizeOPCPartName(part)
		ct := pkg.partOverrideContentType(part)
		if ct == "" {
			ext := strings.TrimPrefix(path.Ext(norm), ".")
			if _, ok := ow.defaults[ext]; !ok {
				ct = pkg.contentType(part)
			}
		}
		if zf, ok := pkg.files[norm]; ok && zf != nil {
			ow.addRawZipPart(part, ct, zf)
		} else {
			data, rerr := pkg.readPart(part)
			if rerr != nil {
				return rerr
			}
			ow.addPart(part, ct, data)
		}
	}
	if rootRels, rerr := pkg.partRelsList(""); rerr != nil {
		return rerr
	} else {
		ow.rootRels = append(ow.rootRels, rootRels...)
	}
	relsSourcePaths := make([]string, 0)
	for norm, f := range pkg.files {
		if !strings.HasSuffix(norm, ".rels") || norm == "_rels/.rels" {
			continue
		}
		srcPart, ok := opcSourcePartFromRelsPath(cleanOPCPartPath(f.Name))
		if !ok || srcPart == "" {
			continue
		}
		if sf, sok := pkg.files[normalizeOPCPartName(srcPart)]; sok {
			srcPart = cleanOPCPartPath(sf.Name)
		}
		relsSourcePaths = append(relsSourcePaths, srcPart)
	}
	sort.Strings(relsSourcePaths)
	for _, sp := range relsSourcePaths {
		if strings.EqualFold(sp, originPath) {
			originPath = sp
		}
		rels, rerr := pkg.partRelsList(sp)
		if rerr != nil {
			return rerr
		}
		if len(rels) > 0 {
			ow.partRels[sp] = append(ow.partRels[sp], rels...)
		}
	}
	if !ow.hasPart(originPath) {
		originCT := ""
		if strings.ToLower(strings.TrimPrefix(path.Ext(originPath), ".")) != "sigs" {
			originCT = ctDigSigOrigin
		}
		ow.addPart(originPath, originCT, nil)
	}
	if !hasOriginRel {
		ow.addRootRel(nextAvailableRelID(ow.rootRels), relTypeDigSigOrigin, originPath)
	}
	b64 := base64.StdEncoding.EncodeToString
	manifestCache := make(map[crypto.Hash][]byte, 2)
	buildManifest := func(hashID crypto.Hash, hashNew func() hash.Hash, digestURI string) ([]byte, error) {
		if cached, ok := manifestCache[hashID]; ok {
			return cached, nil
		}
		var manifestBuf bytes.Buffer
		manifestBuf.WriteString(`<Manifest>`)
		for _, part := range partList {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
			norm := normalizeOPCPartName(part)
			if norm == "" || pkg.isSignaturePart(norm) {
				continue
			}
			data, rerr := pkg.readPart(part)
			if rerr != nil {
				return nil, rerr
			}
			h := hashNew()
			h.Write(data)
			digestB64 := b64(h.Sum(nil))
			refURI := escapeOPCSigURIPath(part)
			if ct := pkg.contentType(part); ct != "" {
				refURI += "?ContentType=" + ct
			}
			manifestBuf.WriteString(`<Reference URI="`)
			manifestBuf.Write(appendXMLEscaped(nil, refURI))
			manifestBuf.WriteString(`"><DigestMethod Algorithm="`)
			manifestBuf.WriteString(digestURI)
			manifestBuf.WriteString(`"/><DigestValue>`)
			manifestBuf.WriteString(digestB64)
			manifestBuf.WriteString(`</DigestValue></Reference>`)
		}
		addRelsManifestRef := func(srcPart string, rels []opcRel) error {
			if len(rels) == 0 {
				return nil
			}
			keptIDs := make([]string, 0, len(rels))
			keptSet := make(map[string]bool, len(rels))
			for _, rel := range rels {
				if isOPCSignatureRel(pkg, srcPart, rel) || rel.ID == "" {
					continue
				}
				if !keptSet[rel.ID] {
					keptSet[rel.ID] = true
					keptIDs = append(keptIDs, rel.ID)
				}
			}
			if len(keptIDs) == 0 {
				return nil
			}
			sort.Strings(keptIDs)
			relsXML := buildRelsXML(rels)
			transformed := applyOPCRelationshipTransform(relsXML, keptSet, nil)
			c14nBytes, cerr := canonicalizeC14NBytes(transformed, c14nSpec{}, nil)
			if cerr != nil {
				return cerr
			}
			h := hashNew()
			h.Write(c14nBytes)
			digestB64 := b64(h.Sum(nil))
			relsPath := opcRelsPathFor(srcPart)
			refURI := escapeOPCSigURIPath(relsPath) + "?ContentType=" + ctRels
			manifestBuf.WriteString(`<Reference URI="`)
			manifestBuf.Write(appendXMLEscaped(nil, refURI))
			manifestBuf.WriteString(`"><Transforms><Transform Algorithm="`)
			manifestBuf.WriteString(opcRelTransformURI)
			manifestBuf.WriteString(`">`)
			for _, rid := range keptIDs {
				manifestBuf.WriteString(`<mdssi:RelationshipReference xmlns:mdssi="`)
				manifestBuf.WriteString(nsOPCXMLDSig)
				manifestBuf.WriteString(`" SourceId="`)
				manifestBuf.Write(appendXMLEscaped(nil, rid))
				manifestBuf.WriteString(`"/>`)
			}
			manifestBuf.WriteString(`</Transform><Transform Algorithm="`)
			manifestBuf.WriteString(xmlC14N10URI)
			manifestBuf.WriteString(`"/></Transforms><DigestMethod Algorithm="`)
			manifestBuf.WriteString(digestURI)
			manifestBuf.WriteString(`"/><DigestValue>`)
			manifestBuf.WriteString(digestB64)
			manifestBuf.WriteString(`</DigestValue></Reference>`)
			return nil
		}
		if err := addRelsManifestRef("", ow.rootRels); err != nil {
			return nil, err
		}
		for _, sp := range relsSourcePaths {
			if err := ctx.Err(); err != nil {
				return nil, err
			}
			if pkg.isSignaturePart(sp) {
				continue
			}
			if err := addRelsManifestRef(sp, ow.partRels[sp]); err != nil {
				return nil, err
			}
		}
		manifestBuf.WriteString(`</Manifest>`)
		res := manifestBuf.Bytes()
		manifestCache[hashID] = res
		return res, nil
	}
	nextSigNum := 1
	for _, spec := range specs {
		if err := ctx.Err(); err != nil {
			return err
		}
		var sigPartPath string
		for ; ; nextSigNum++ {
			cand := sigDir + "/sig" + strconv.Itoa(nextSigNum) + ".xml"
			if !pkg.hasPart(cand) && !ow.hasPart(cand) {
				sigPartPath = cand
				nextSigNum++
				break
			}
		}
		manifestBytes, merr := buildManifest(spec.hashID, spec.hashNew, spec.digestURI)
		if merr != nil {
			return merr
		}
		opts := spec.opts
		sigID := strings.TrimSpace(opts.SignatureID)
		if sigID == "" {
			sigID = "idPackageSignature"
		}
		signTime := opts.SignTime
		if signTime.IsZero() {
			signTime = time.Now().UTC()
		} else {
			signTime = signTime.UTC()
		}
		var pkgObjBuf bytes.Buffer
		pkgObjBuf.WriteString(`<Object Id="idPackageObject">`)
		pkgObjBuf.Write(manifestBytes)
		pkgObjBuf.WriteString(`<SignatureProperties><SignatureProperty Id="idSignatureTime" Target="#`)
		pkgObjBuf.Write(appendXMLEscaped(nil, sigID))
		pkgObjBuf.WriteString(`"><mdssi:SignatureTime xmlns:mdssi="`)
		pkgObjBuf.WriteString(nsOPCXMLDSig)
		pkgObjBuf.WriteString(`"><mdssi:Format>YYYY-MM-DDThh:mm:ssTZD</mdssi:Format><mdssi:Value>`)
		pkgObjBuf.WriteString(signTime.Format("2006-01-02T15:04:05Z"))
		pkgObjBuf.WriteString(`</mdssi:Value></mdssi:SignatureTime></SignatureProperty></SignatureProperties></Object>`)
		var officeObjBuf bytes.Buffer
		hasOfficeObj := opts.Comments != "" || opts.CommitmentType != "" || len(opts.SignatureImage) > 0
		if hasOfficeObj {
			officeObjBuf.WriteString(`<Object Id="idOfficeObject"><SignatureProperties><SignatureProperty Id="idOfficeV1Details" Target="#`)
			officeObjBuf.Write(appendXMLEscaped(nil, sigID))
			officeObjBuf.WriteString(`"><msdigsig:SignatureInfoV1 xmlns:msdigsig="`)
			officeObjBuf.WriteString(nsMSDigSig)
			officeObjBuf.WriteString(`">`)
			if opts.Comments != "" {
				officeObjBuf.WriteString(`<msdigsig:SignatureComments>`)
				officeObjBuf.Write(appendXMLEscaped(nil, opts.Comments))
				officeObjBuf.WriteString(`</msdigsig:SignatureComments>`)
			}
			if opts.CommitmentType != "" {
				officeObjBuf.WriteString(`<msdigsig:SignaturePurpose>`)
				officeObjBuf.Write(appendXMLEscaped(nil, opts.CommitmentType))
				officeObjBuf.WriteString(`</msdigsig:SignaturePurpose>`)
			}
			if len(opts.SignatureImage) > 0 {
				officeObjBuf.WriteString(`<msdigsig:SignatureImage>`)
				officeObjBuf.WriteString(b64(opts.SignatureImage))
				officeObjBuf.WriteString(`</msdigsig:SignatureImage>`)
			}
			officeObjBuf.WriteString(`</msdigsig:SignatureInfoV1></SignatureProperty></SignatureProperties></Object>`)
		}
		digestObjInSig := func(objXML []byte, targetID string) (string, error) {
			var wrap bytes.Buffer
			wrap.WriteString(`<Signature xmlns="`)
			wrap.WriteString(xmlDSigNS)
			wrap.WriteString(`" Id="`)
			wrap.Write(appendXMLEscaped(nil, sigID))
			wrap.WriteString(`">`)
			wrap.Write(objXML)
			wrap.WriteString(`</Signature>`)
			tree, perr := parseC14NTree(wrap.Bytes())
			if perr != nil {
				return "", perr
			}
			nd, nctx := findC14NNodeByID(tree, nil, targetID)
			if nd == nil {
				return "", fmt.Errorf("missing object %q", targetID)
			}
			c14n := canonicalizeC14NNode(nd, nctx, c14nSpec{}, nil)
			h := spec.hashNew()
			h.Write(c14n)
			return b64(h.Sum(nil)), nil
		}
		pkgObjDigest, err := digestObjInSig(pkgObjBuf.Bytes(), "idPackageObject")
		if err != nil {
			return err
		}
		var officeObjDigest string
		if hasOfficeObj {
			officeObjDigest, err = digestObjInSig(officeObjBuf.Bytes(), "idOfficeObject")
			if err != nil {
				return err
			}
		}
		var signedInfoBuf bytes.Buffer
		signedInfoBuf.WriteString(`<SignedInfo><CanonicalizationMethod Algorithm="`)
		signedInfoBuf.WriteString(xmlC14N10URI)
		signedInfoBuf.WriteString(`"/><SignatureMethod Algorithm="`)
		signedInfoBuf.WriteString(spec.sigURI)
		signedInfoBuf.WriteString(`"/><Reference Type="`)
		signedInfoBuf.WriteString(xmlDSigObjectTypeURI)
		signedInfoBuf.WriteString(`" URI="#idPackageObject"><DigestMethod Algorithm="`)
		signedInfoBuf.WriteString(spec.digestURI)
		signedInfoBuf.WriteString(`"/><DigestValue>`)
		signedInfoBuf.WriteString(pkgObjDigest)
		signedInfoBuf.WriteString(`</DigestValue></Reference>`)
		if hasOfficeObj {
			signedInfoBuf.WriteString(`<Reference Type="`)
			signedInfoBuf.WriteString(xmlDSigObjectTypeURI)
			signedInfoBuf.WriteString(`" URI="#idOfficeObject"><DigestMethod Algorithm="`)
			signedInfoBuf.WriteString(spec.digestURI)
			signedInfoBuf.WriteString(`"/><DigestValue>`)
			signedInfoBuf.WriteString(officeObjDigest)
			signedInfoBuf.WriteString(`</DigestValue></Reference>`)
		}
		signedInfoBuf.WriteString(`</SignedInfo>`)
		var siWrap bytes.Buffer
		siWrap.WriteString(`<Signature xmlns="`)
		siWrap.WriteString(xmlDSigNS)
		siWrap.WriteString(`" Id="`)
		siWrap.Write(appendXMLEscaped(nil, sigID))
		siWrap.WriteString(`">`)
		siWrap.Write(signedInfoBuf.Bytes())
		siWrap.WriteString(`</Signature>`)
		siTree, err := parseC14NTree(siWrap.Bytes())
		if err != nil {
			return err
		}
		siNode, siCtx := findC14NDirectChildByLocal(siTree, "SignedInfo")
		siC14N := canonicalizeC14NNode(siNode, siCtx, c14nSpec{}, nil)
		if err := ctx.Err(); err != nil {
			return err
		}
		siHash := spec.hashNew()
		siHash.Write(siC14N)
		sigBytes, err := signXMLDSigDigest(opts, spec.hashID, siHash.Sum(nil), spec.isECDSA, spec.ecdsaKeyBytes)
		if err != nil {
			return err
		}
		var sigXML bytes.Buffer
		sigXML.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="no"?>`)
		sigXML.WriteString(`<Signature xmlns="`)
		sigXML.WriteString(xmlDSigNS)
		sigXML.WriteString(`" Id="`)
		sigXML.Write(appendXMLEscaped(nil, sigID))
		sigXML.WriteString(`">`)
		sigXML.Write(signedInfoBuf.Bytes())
		sigXML.WriteString(`<SignatureValue>`)
		sigXML.WriteString(b64(sigBytes))
		sigXML.WriteString(`</SignatureValue><KeyInfo><X509Data>`)
		for _, cert := range opts.Certificates {
			sigXML.WriteString(`<X509Certificate>`)
			sigXML.WriteString(b64(cert.Raw))
			sigXML.WriteString(`</X509Certificate>`)
		}
		sigXML.WriteString(`</X509Data></KeyInfo>`)
		sigXML.Write(pkgObjBuf.Bytes())
		if hasOfficeObj {
			sigXML.Write(officeObjBuf.Bytes())
		}
		sigXML.WriteString(`</Signature>`)
		ow.addPart(sigPartPath, ctDigSigXML, sigXML.Bytes())
		ow.addPartRel(originPath, nextAvailableRelID(ow.partRels[originPath]), relTypeDigSigSignature, opcRelRelativePath(originPath, sigPartPath))
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	return ow.writeTo(w)
}

// RemoveDigitalSignatures 清除OPC文档包内全部XML-DSig数字签名部件、签名关系与签名内容类型注册
// 入参: r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流
// 返回: error 读取或写出错误
func RemoveDigitalSignatures(r io.ReaderAt, size int64, w io.Writer) error {
	if r == nil || w == nil {
		return ErrNilArgument
	}
	if size <= 0 {
		return ErrInvalidArgument
	}
	pkg, err := openOPC(r, size)
	if err != nil {
		return fmt.Errorf("%w: %v", ErrUnsupportedFormat, err)
	}
	ow := newOPCWriter()
	for ext, ct := range pkg.defaultContentTypes() {
		if isOPCSignatureContentType(ct) {
			continue
		}
		ow.setDefaultContentType(ext, ct)
	}
	if err := ow.copyPreservedParts(pkg, nil, nil); err != nil {
		return err
	}
	return ow.writeTo(w)
}

// applyWriteSignaturesWithCompressionLevel 携带可选DEFLATE压缩级别对明文OPC字节单次叠加签发全部XML-DSig数字签名
// 入参: ctx 取消Context, raw 原始明文OPC字节, sigs 待签发数字签名配置列表, compLevel 目标DEFLATE压缩级别, hasCompLevel 是否显式指定压缩级别
// 返回: []byte 签发完成后的OPC字节, error 签发或取消错误
func applyWriteSignaturesWithCompressionLevel(ctx context.Context, raw []byte, sigs []DigitalSignatureOptions, compLevel int, hasCompLevel bool) ([]byte, error) {
	if len(sigs) == 0 {
		return raw, nil
	}
	var out bytes.Buffer
	if err := signOPCPackageMulti(ctx, bytes.NewReader(raw), int64(len(raw)), &out, sigs, compLevel, hasCompLevel); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// finalizeWrittenPackage 对已生成的明文OPC字节按Office标准顺序依次执行XML-DSig签名与MS-OFFCRYPTO加密并透传压缩级别
// 入参: ctx 取消Context, raw 原始明文OPC字节, cfg 写出配置
// 返回: []byte 最终写出字节, error 签名、加密或取消错误
func finalizeWrittenPackage(ctx context.Context, raw []byte, cfg writeConfig) ([]byte, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	cur := raw
	if len(cfg.signatures) > 0 {
		var err error
		cur, err = applyWriteSignaturesWithCompressionLevel(ctx, cur, cfg.signatures, cfg.compressionLevel, cfg.hasCompressionLevel)
		if err != nil {
			return nil, err
		}
	}
	if cfg.encrypted {
		var encBuf bytes.Buffer
		if err := encryptOOXMLStreamContext(ctx, &encBuf, bytes.NewReader(cur), int64(len(cur)), cfg.encryption); err != nil {
			return nil, err
		}
		return encBuf.Bytes(), nil
	}
	return cur, nil
}

// resolveXMLDSigSignSpec 校验签发选项并返回对应的XML-DSig摘要与签名算法配置
// 入参: opts 数字签名签发配置
// 返回: crypto.Hash 哈希标识, func() hash.Hash 哈希构造器, string DigestMethod URI, string SignatureMethod URI, bool 是否为ECDSA, int ECDSA分量字节长度, error 参数错误
func resolveXMLDSigSignSpec(opts DigitalSignatureOptions) (crypto.Hash, func() hash.Hash, string, string, bool, int, error) {
	if opts.Signer == nil || len(opts.Certificates) == 0 {
		return 0, nil, "", "", false, 0, ErrInvalidArgument
	}
	for _, cert := range opts.Certificates {
		if cert == nil || len(cert.Raw) == 0 {
			return 0, nil, "", "", false, 0, ErrInvalidArgument
		}
	}
	signerPub := opts.Signer.Public()
	if signerPub == nil {
		return 0, nil, "", "", false, 0, ErrInvalidArgument
	}
	type pubEqual interface {
		Equal(crypto.PublicKey) bool
	}
	if eq, ok := opts.Certificates[0].PublicKey.(pubEqual); !ok || !eq.Equal(signerPub) {
		return 0, nil, "", "", false, 0, ErrInvalidArgument
	}
	hashID := opts.Hash
	if hashID == 0 {
		hashID = crypto.SHA256
	}
	var hashNew func() hash.Hash
	var digestURI string
	switch hashID {
	case crypto.SHA1:
		hashNew = sha1.New
		digestURI = "http://www.w3.org/2000/09/xmldsig#sha1"
	case crypto.SHA256:
		hashNew = sha256.New
		digestURI = "http://www.w3.org/2001/04/xmlenc#sha256"
	case crypto.SHA384:
		hashNew = sha512.New384
		digestURI = "http://www.w3.org/2001/04/xmldsig-more#sha384"
	case crypto.SHA512:
		hashNew = sha512.New
		digestURI = "http://www.w3.org/2001/04/xmlenc#sha512"
	default:
		return 0, nil, "", "", false, 0, ErrInvalidArgument
	}
	switch pub := signerPub.(type) {
	case *rsa.PublicKey:
		if opts.UsePSS {
			switch hashID {
			case crypto.SHA1:
				return hashID, hashNew, digestURI, "http://www.w3.org/2007/05/xmldsig-more#sha1-rsa-mgf1", false, 0, nil
			case crypto.SHA256:
				return hashID, hashNew, digestURI, "http://www.w3.org/2007/05/xmldsig-more#sha256-rsa-mgf1", false, 0, nil
			case crypto.SHA384:
				return hashID, hashNew, digestURI, "http://www.w3.org/2007/05/xmldsig-more#sha384-rsa-mgf1", false, 0, nil
			case crypto.SHA512:
				return hashID, hashNew, digestURI, "http://www.w3.org/2007/05/xmldsig-more#sha512-rsa-mgf1", false, 0, nil
			}
		}
		switch hashID {
		case crypto.SHA1:
			return hashID, hashNew, digestURI, "http://www.w3.org/2000/09/xmldsig#rsa-sha1", false, 0, nil
		case crypto.SHA256:
			return hashID, hashNew, digestURI, "http://www.w3.org/2001/04/xmldsig-more#rsa-sha256", false, 0, nil
		case crypto.SHA384:
			return hashID, hashNew, digestURI, "http://www.w3.org/2001/04/xmldsig-more#rsa-sha384", false, 0, nil
		case crypto.SHA512:
			return hashID, hashNew, digestURI, "http://www.w3.org/2001/04/xmldsig-more#rsa-sha512", false, 0, nil
		}
	case *ecdsa.PublicKey:
		if opts.UsePSS {
			return 0, nil, "", "", false, 0, ErrInvalidArgument
		}
		keyBytes := (pub.Curve.Params().BitSize + 7) / 8
		switch hashID {
		case crypto.SHA1:
			return hashID, hashNew, digestURI, "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha1", true, keyBytes, nil
		case crypto.SHA256:
			return hashID, hashNew, digestURI, "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha256", true, keyBytes, nil
		case crypto.SHA384:
			return hashID, hashNew, digestURI, "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha384", true, keyBytes, nil
		case crypto.SHA512:
			return hashID, hashNew, digestURI, "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha512", true, keyBytes, nil
		}
	}
	return 0, nil, "", "", false, 0, ErrInvalidArgument
}

// signXMLDSigDigest 使用crypto.Signer对SignedInfo摘要执行签名并将ECDSA转换为XML-DSig定长拼接格式
// 入参: opts 数字签名签发配置, hashID 哈希标识, digest SignedInfo摘要字节, isECDSA 是否为ECDSA密钥, ecdsaKeyBytes ECDSA分量字节宽度
// 返回: []byte 签名字节, error 签名错误
func signXMLDSigDigest(opts DigitalSignatureOptions, hashID crypto.Hash, digest []byte, isECDSA bool, ecdsaKeyBytes int) ([]byte, error) {
	var signOpts crypto.SignerOpts = hashID
	if opts.UsePSS {
		signOpts = &rsa.PSSOptions{SaltLength: rsa.PSSSaltLengthEqualsHash, Hash: hashID}
	}
	sig, err := opts.Signer.Sign(rand.Reader, digest, signOpts)
	if err != nil {
		return nil, err
	}
	if !isECDSA {
		return sig, nil
	}
	var asn1Sig ecdsaASN1Sig
	if _, err := asn1.Unmarshal(sig, &asn1Sig); err != nil || asn1Sig.R == nil || asn1Sig.S == nil {
		return nil, fmt.Errorf("decode ecdsa signature: %v", err)
	}
	out := make([]byte, ecdsaKeyBytes*2)
	asn1Sig.R.FillBytes(out[:ecdsaKeyBytes])
	asn1Sig.S.FillBytes(out[ecdsaKeyBytes:])
	return out, nil
}

// escapeOPCSigURIPath 将OPC部件路径逐段百分号转义为带前导斜杠的XML-DSig Reference URI路径
// 入参: partPath OPC部件路径
// 返回: string 带前导斜杠的转义URI路径
func escapeOPCSigURIPath(partPath string) string {
	cleaned := cleanOPCPartPath(partPath)
	if cleaned == "" {
		return "/"
	}
	segs := strings.Split(cleaned, "/")
	for i, seg := range segs {
		segs[i] = url.PathEscape(seg)
	}
	return "/" + strings.Join(segs, "/")
}

// rfc3161HashSpec 根据RFC 3161/5652哈希算法OID返回对应的crypto.Hash与hash.Hash构造器
// 入参: oid 哈希算法ASN.1对象标识
// 返回: crypto.Hash 哈希标识, func() hash.Hash 哈希构造器, bool 是否受支持
func rfc3161HashSpec(oid asn1.ObjectIdentifier) (crypto.Hash, func() hash.Hash, bool) {
	switch {
	case oid.Equal(oidHashSHA1):
		return crypto.SHA1, sha1.New, true
	case oid.Equal(oidHashSHA256):
		return crypto.SHA256, sha256.New, true
	case oid.Equal(oidHashSHA384):
		return crypto.SHA384, sha512.New384, true
	case oid.Equal(oidHashSHA512):
		return crypto.SHA512, sha512.New, true
	default:
		return 0, nil, false
	}
}

// encodeDERASN1Set 将若干已编码ASN.1元素封装为确定长度DER SET字节串并按需执行字典序排序
// 入参: items 原始元素FullBytes切片, sortItems 是否按DER规范字典序排序
// 返回: []byte DER编码的SET字节切片
func encodeDERASN1Set(items [][]byte, sortItems bool) []byte {
	ordered := items
	if sortItems && len(items) > 1 {
		ordered = append([][]byte(nil), items...)
		sort.Slice(ordered, func(i, j int) bool {
			return bytes.Compare(ordered[i], ordered[j]) < 0
		})
	}
	total := 0
	for _, it := range ordered {
		total += len(it)
	}
	var lenBuf [9]byte
	lenCount := 0
	if total < 128 {
		lenBuf[0] = byte(total)
		lenCount = 1
	} else {
		var tmp [8]byte
		n := 0
		for v := total; v > 0; v >>= 8 {
			tmp[len(tmp)-1-n] = byte(v & 0xFF)
			n++
		}
		lenBuf[0] = byte(0x80 | n)
		copy(lenBuf[1:], tmp[len(tmp)-n:])
		lenCount = 1 + n
	}
	out := make([]byte, 0, 1+lenCount+total)
	out = append(out, 0x31)
	out = append(out, lenBuf[:lenCount]...)
	for _, it := range ordered {
		out = append(out, it...)
	}
	return out
}

// parseCMSRSAPSSParams 解析CMS RSASSA-PSS-params结构并校验MGF1与尾部字段合法性
// 入参: raw RSASSA-PSS算法参数原始ASN.1值
// 返回: crypto.Hash 哈希标识, int 盐字节长度, bool 参数是否合法有效
func parseCMSRSAPSSParams(raw asn1.RawValue) (crypto.Hash, int, bool) {
	hashID := crypto.SHA1
	mgfHashID := crypto.SHA1
	saltLen := 20
	if len(raw.FullBytes) == 0 || (raw.Class == asn1.ClassUniversal && raw.Tag == asn1.TagNull) {
		return hashID, saltLen, true
	}
	if raw.Class != asn1.ClassUniversal || raw.Tag != asn1.TagSequence {
		return 0, 0, false
	}
	rest := raw.Bytes
	for len(rest) > 0 {
		var field asn1.RawValue
		var err error
		rest, err = asn1.Unmarshal(rest, &field)
		if err != nil {
			return 0, 0, false
		}
		if field.Class != asn1.ClassContextSpecific {
			return 0, 0, false
		}
		switch field.Tag {
		case 0:
			var hAlg pkix.AlgorithmIdentifier
			if _, err := asn1.Unmarshal(field.Bytes, &hAlg); err != nil {
				return 0, 0, false
			}
			hid, _, ok := rfc3161HashSpec(hAlg.Algorithm)
			if !ok {
				return 0, 0, false
			}
			hashID = hid
		case 1:
			var mgf pkix.AlgorithmIdentifier
			if _, err := asn1.Unmarshal(field.Bytes, &mgf); err != nil || !mgf.Algorithm.Equal(oidMGF1) {
				return 0, 0, false
			}
			var inner pkix.AlgorithmIdentifier
			if _, err := asn1.Unmarshal(mgf.Parameters.FullBytes, &inner); err != nil {
				return 0, 0, false
			}
			mhid, _, ok := rfc3161HashSpec(inner.Algorithm)
			if !ok {
				return 0, 0, false
			}
			mgfHashID = mhid
		case 2:
			var sl int
			if _, err := asn1.Unmarshal(field.Bytes, &sl); err != nil || sl < 0 {
				return 0, 0, false
			}
			saltLen = sl
		case 3:
			var tr int
			if _, err := asn1.Unmarshal(field.Bytes, &tr); err != nil || tr != 1 {
				return 0, 0, false
			}
		default:
			return 0, 0, false
		}
	}
	if mgfHashID != hashID {
		return 0, 0, false
	}
	return hashID, saltLen, true
}

// findCMSSignerCerts 根据SignerIdentifier从证书集合中查找所有匹配的TSA签名者证书
// 入参: sid SignerInfo中的SignerIdentifier原始值, certs SignedData携带的X.509证书列表
// 返回: []*x509.Certificate 匹配的候选证书列表
func findCMSSignerCerts(sid asn1.RawValue, certs []*x509.Certificate) []*x509.Certificate {
	if len(certs) == 0 {
		return nil
	}
	var out []*x509.Certificate
	if sid.Class == asn1.ClassUniversal && sid.Tag == asn1.TagSequence {
		var ias cmsIssuerAndSerialNumber
		if _, err := asn1.Unmarshal(sid.FullBytes, &ias); err != nil || ias.SerialNumber == nil {
			return nil
		}
		for _, c := range certs {
			if c != nil && c.SerialNumber != nil && c.SerialNumber.Cmp(ias.SerialNumber) == 0 && bytes.Equal(c.RawIssuer, ias.Issuer.FullBytes) {
				out = append(out, c)
			}
		}
		return out
	}
	if sid.Class == asn1.ClassContextSpecific && sid.Tag == 0 {
		ski := sid.Bytes
		if sid.IsCompound {
			if unpacked, err := extractASN1OctetBytes(sid); err == nil {
				ski = unpacked
			}
		}
		if len(ski) == 0 {
			return nil
		}
		for _, c := range certs {
			if c != nil && bytes.Equal(c.SubjectKeyId, ski) {
				out = append(out, c)
			}
		}
	}
	return out
}

// verifyCMSSignature 使用签名者证书公钥校验CMS SignerInfo对目标消息字节的密码学签名（支持RSA/RSA-PSS/ECDSA/Ed25519）
// 入参: cert 签名者X.509证书, digAlg SignerInfo摘要算法, sigAlg SignerInfo签名算法, signedData 待验签原始字节, sigBytes 原始签名字节
// 返回: bool 密码学验签是否通过
func verifyCMSSignature(cert *x509.Certificate, digAlg, sigAlg pkix.AlgorithmIdentifier, signedData, sigBytes []byte) bool {
	if cert == nil || len(sigBytes) == 0 {
		return false
	}
	if sigAlg.Algorithm.Equal(oidEd25519) {
		pub, ok := cert.PublicKey.(ed25519.PublicKey)
		return ok && ed25519.Verify(pub, signedData, sigBytes)
	}
	digHashID, digHashNew, digOK := rfc3161HashSpec(digAlg.Algorithm)
	if !digOK {
		return false
	}
	h := digHashNew()
	h.Write(signedData)
	digest := h.Sum(nil)
	switch {
	case sigAlg.Algorithm.Equal(oidRSAEncryption):
		pub, ok := cert.PublicKey.(*rsa.PublicKey)
		return ok && rsa.VerifyPKCS1v15(pub, digHashID, digest, sigBytes) == nil
	case sigAlg.Algorithm.Equal(oidSHA1WithRSA):
		pub, ok := cert.PublicKey.(*rsa.PublicKey)
		return ok && digHashID == crypto.SHA1 && rsa.VerifyPKCS1v15(pub, crypto.SHA1, digest, sigBytes) == nil
	case sigAlg.Algorithm.Equal(oidSHA256WithRSA):
		pub, ok := cert.PublicKey.(*rsa.PublicKey)
		return ok && digHashID == crypto.SHA256 && rsa.VerifyPKCS1v15(pub, crypto.SHA256, digest, sigBytes) == nil
	case sigAlg.Algorithm.Equal(oidSHA384WithRSA):
		pub, ok := cert.PublicKey.(*rsa.PublicKey)
		return ok && digHashID == crypto.SHA384 && rsa.VerifyPKCS1v15(pub, crypto.SHA384, digest, sigBytes) == nil
	case sigAlg.Algorithm.Equal(oidSHA512WithRSA):
		pub, ok := cert.PublicKey.(*rsa.PublicKey)
		return ok && digHashID == crypto.SHA512 && rsa.VerifyPKCS1v15(pub, crypto.SHA512, digest, sigBytes) == nil
	case sigAlg.Algorithm.Equal(oidRSASSAPSS):
		pub, ok := cert.PublicKey.(*rsa.PublicKey)
		if !ok {
			return false
		}
		pssHashID, saltLen, pok := parseCMSRSAPSSParams(sigAlg.Parameters)
		if !pok || pssHashID != digHashID {
			return false
		}
		return rsa.VerifyPSS(pub, pssHashID, digest, sigBytes, &rsa.PSSOptions{SaltLength: saltLen, Hash: pssHashID}) == nil
	case sigAlg.Algorithm.Equal(oidECPublicKey):
		pub, ok := cert.PublicKey.(*ecdsa.PublicKey)
		return ok && ecdsa.VerifyASN1(pub, digest, sigBytes)
	case sigAlg.Algorithm.Equal(oidECDSAWithSHA1):
		pub, ok := cert.PublicKey.(*ecdsa.PublicKey)
		return ok && digHashID == crypto.SHA1 && ecdsa.VerifyASN1(pub, digest, sigBytes)
	case sigAlg.Algorithm.Equal(oidECDSAWithSHA256):
		pub, ok := cert.PublicKey.(*ecdsa.PublicKey)
		return ok && digHashID == crypto.SHA256 && ecdsa.VerifyASN1(pub, digest, sigBytes)
	case sigAlg.Algorithm.Equal(oidECDSAWithSHA384):
		pub, ok := cert.PublicKey.(*ecdsa.PublicKey)
		return ok && digHashID == crypto.SHA384 && ecdsa.VerifyASN1(pub, digest, sigBytes)
	case sigAlg.Algorithm.Equal(oidECDSAWithSHA512):
		pub, ok := cert.PublicKey.(*ecdsa.PublicKey)
		return ok && digHashID == crypto.SHA512 && ecdsa.VerifyASN1(pub, digest, sigBytes)
	default:
		return false
	}
}

// verifyCMSTSACert 校验TSA签名证书的时间合法性、扩展密钥用法及可选可信根证书链
// 入参: tsaCert TSA签名者证书, embeddedCerts CMS SignedData携带的全部证书, genTime 时间戳签发时间, opts 可选X.509验证选项
// 返回: bool TSA证书是否合法可信
func verifyCMSTSACert(tsaCert *x509.Certificate, embeddedCerts []*x509.Certificate, genTime time.Time, opts *x509.VerifyOptions) bool {
	if tsaCert == nil || genTime.IsZero() {
		return false
	}
	if genTime.Before(tsaCert.NotBefore) || genTime.After(tsaCert.NotAfter) {
		return false
	}
	if len(tsaCert.ExtKeyUsage) > 0 {
		hasTS := false
		for _, eku := range tsaCert.ExtKeyUsage {
			if eku == x509.ExtKeyUsageTimeStamping || eku == x509.ExtKeyUsageAny {
				hasTS = true
				break
			}
		}
		if !hasTS {
			return false
		}
	}
	if opts == nil {
		return true
	}
	vOpts := *opts
	vOpts.DNSName = ""
	if vOpts.CurrentTime.IsZero() {
		vOpts.CurrentTime = genTime
	}
	if vOpts.Intermediates != nil {
		vOpts.Intermediates = vOpts.Intermediates.Clone()
	} else {
		vOpts.Intermediates = x509.NewCertPool()
	}
	for _, c := range embeddedCerts {
		if c != nil && c != tsaCert {
			vOpts.Intermediates.AddCert(c)
		}
	}
	vOpts.KeyUsages = []x509.ExtKeyUsage{x509.ExtKeyUsageTimeStamping}
	_, err := tsaCert.Verify(vOpts)
	return err == nil
}

// verifyCMSSignerInfo 校验单条RFC 5652 SignerInfo对TSTInfo的摘要、密码学签名及TSA证书合法性
// 入参: siBytes SignerInfo SEQUENCE内部字节, tstInfoDER 原始TSTInfo DER字节, tsaCerts SignedData证书列表, genTime 时间戳签发时间, opts 可选X.509验证选项
// 返回: bool 该条SignerInfo是否完整校验通过
func verifyCMSSignerInfo(siBytes, tstInfoDER []byte, tsaCerts []*x509.Certificate, genTime time.Time, opts *x509.VerifyOptions) bool {
	var siVer int
	rest, err := asn1.Unmarshal(siBytes, &siVer)
	if err != nil {
		return false
	}
	var sid asn1.RawValue
	if rest, err = asn1.Unmarshal(rest, &sid); err != nil {
		return false
	}
	var digAlg pkix.AlgorithmIdentifier
	if rest, err = asn1.Unmarshal(rest, &digAlg); err != nil {
		return false
	}
	var nextRaw asn1.RawValue
	if rest, err = asn1.Unmarshal(rest, &nextRaw); err != nil {
		return false
	}
	hasSignedAttrs := false
	var signedAttrsRaw asn1.RawValue
	var sigAlgRaw asn1.RawValue
	if nextRaw.Class == asn1.ClassContextSpecific && nextRaw.Tag == 0 {
		hasSignedAttrs = true
		signedAttrsRaw = nextRaw
		if rest, err = asn1.Unmarshal(rest, &sigAlgRaw); err != nil {
			return false
		}
	} else {
		sigAlgRaw = nextRaw
	}
	var sigAlg pkix.AlgorithmIdentifier
	if _, err := asn1.Unmarshal(sigAlgRaw.FullBytes, &sigAlg); err != nil {
		return false
	}
	var sigOctet asn1.RawValue
	if _, err = asn1.Unmarshal(rest, &sigOctet); err != nil {
		return false
	}
	sigBytes, err := extractASN1OctetBytes(sigOctet)
	if err != nil || len(sigBytes) == 0 {
		return false
	}
	candidates := findCMSSignerCerts(sid, tsaCerts)
	if len(candidates) == 0 {
		return false
	}
	var msgCandidates [][]byte
	if hasSignedAttrs {
		_, digHashNew, ok := rfc3161HashSpec(digAlg.Algorithm)
		if !ok {
			return false
		}
		var attrItems [][]byte
		aRest := signedAttrsRaw.Bytes
		ctCount := 0
		mdCount := 0
		var msgDigest []byte
		for len(aRest) > 0 {
			var aRaw asn1.RawValue
			var aErr error
			aRest, aErr = asn1.Unmarshal(aRest, &aRaw)
			if aErr != nil {
				return false
			}
			attrItems = append(attrItems, aRaw.FullBytes)
			var attr cmsAttribute
			if _, aErr = asn1.Unmarshal(aRaw.FullBytes, &attr); aErr != nil {
				return false
			}
			switch {
			case attr.Type.Equal(oidAttrContentType):
				ctCount++
				var ctOID asn1.ObjectIdentifier
				vRest, vErr := asn1.Unmarshal(attr.Values.Bytes, &ctOID)
				if vErr != nil || len(vRest) != 0 || !ctOID.Equal(oidTSTInfo) {
					return false
				}
			case attr.Type.Equal(oidAttrMessageDigest):
				mdCount++
				var mdRaw asn1.RawValue
				vRest, vErr := asn1.Unmarshal(attr.Values.Bytes, &mdRaw)
				if vErr != nil || len(vRest) != 0 {
					return false
				}
				mdVal, mErr := extractASN1OctetBytes(mdRaw)
				if mErr != nil || len(mdVal) == 0 {
					return false
				}
				msgDigest = mdVal
			}
		}
		if ctCount != 1 || mdCount != 1 || len(msgDigest) == 0 {
			return false
		}
		h := digHashNew()
		h.Write(tstInfoDER)
		if subtle.ConstantTimeCompare(h.Sum(nil), msgDigest) != 1 {
			return false
		}
		rawSet := encodeDERASN1Set(attrItems, false)
		msgCandidates = append(msgCandidates, rawSet)
		if len(attrItems) > 1 {
			sortedSet := encodeDERASN1Set(attrItems, true)
			if !bytes.Equal(sortedSet, rawSet) {
				msgCandidates = append(msgCandidates, sortedSet)
			}
		}
	} else {
		msgCandidates = [][]byte{tstInfoDER}
	}
	for _, cert := range candidates {
		sigOK := false
		for _, msg := range msgCandidates {
			if verifyCMSSignature(cert, digAlg, sigAlg, msg, sigBytes) {
				sigOK = true
				break
			}
		}
		if sigOK && verifyCMSTSACert(cert, tsaCerts, genTime, opts) {
			return true
		}
	}
	return false
}

// extractASN1OctetBytes 从ASN.1原始值中解包基础或构造型OCTET STRING字节内容
// 入参: raw ASN.1原始值
// 返回: []byte 提取出的八位字节串, error 解析错误
func extractASN1OctetBytes(raw asn1.RawValue) ([]byte, error) {
	cur := raw
	if cur.Class == asn1.ClassContextSpecific && cur.Tag == 0 {
		var inner asn1.RawValue
		if _, err := asn1.Unmarshal(cur.Bytes, &inner); err != nil {
			return nil, err
		}
		cur = inner
	}
	if cur.Class == asn1.ClassUniversal && cur.Tag == asn1.TagOctetString {
		if !cur.IsCompound {
			return cur.Bytes, nil
		}
		var out []byte
		rest := cur.Bytes
		for len(rest) > 0 {
			var chunk asn1.RawValue
			var err error
			rest, err = asn1.Unmarshal(rest, &chunk)
			if err != nil {
				return nil, err
			}
			part, perr := extractASN1OctetBytes(chunk)
			if perr != nil {
				return nil, perr
			}
			out = append(out, part...)
		}
		return out, nil
	}
	if cur.Class == asn1.ClassUniversal && cur.Tag == asn1.TagSequence {
		return cur.FullBytes, nil
	}
	return nil, fmt.Errorf("unexpected asn1 tag %d", cur.Tag)
}

// verifyXAdESTimestamp 解析XAdES EncapsulatedTimeStamp中的RFC 3161 CMS SignedData、TSTInfo、certificates与signerInfos并执行完整密码学与证书链校验
// 入参: tsB64 Base64编码时间戳令牌, tsC14NAlg 时间戳内声明的C14N算法URI, tsIncPrefixes Exclusive C14N前缀列表, sigValNode SignatureValue规范化节点, sigValCtx SignatureValue祖先上下文, sigBytes 解码后的原始签名字节, opts 可选X.509验证选项
// 返回: bool 时间戳密码学签名、摘要与TSA链是否全部有效, string 提取出的UTC RFC3339时间戳
func verifyXAdESTimestamp(tsB64, tsC14NAlg string, tsIncPrefixes []string, sigValNode *c14nNode, sigValCtx *c14nContext, sigBytes []byte, opts *x509.VerifyOptions) (bool, string) {
	der, err := decodeBase64Flexible(tsB64)
	if err != nil || len(der) == 0 {
		return false, ""
	}
	var ci rfc3161ContentInfo
	if _, err := asn1.Unmarshal(der, &ci); err != nil || !ci.ContentType.Equal(oidCMSSignedData) {
		var respSeq asn1.RawValue
		if _, rerr := asn1.Unmarshal(der, &respSeq); rerr != nil || respSeq.Class != asn1.ClassUniversal || respSeq.Tag != asn1.TagSequence {
			return false, ""
		}
		var statusRaw asn1.RawValue
		rest, rerr := asn1.Unmarshal(respSeq.Bytes, &statusRaw)
		if rerr != nil || len(rest) == 0 {
			return false, ""
		}
		if _, rerr := asn1.Unmarshal(rest, &ci); rerr != nil || !ci.ContentType.Equal(oidCMSSignedData) {
			return false, ""
		}
	}
	var rest []byte
	if ci.Content.Class == asn1.ClassUniversal && ci.Content.Tag == asn1.TagSequence {
		rest = ci.Content.Bytes
	} else {
		var sdSeq asn1.RawValue
		if _, err := asn1.Unmarshal(ci.Content.Bytes, &sdSeq); err != nil || sdSeq.Class != asn1.ClassUniversal || sdSeq.Tag != asn1.TagSequence {
			return false, ""
		}
		rest = sdSeq.Bytes
	}
	var sdVer int
	if rest, err = asn1.Unmarshal(rest, &sdVer); err != nil {
		return false, ""
	}
	var digAlgs asn1.RawValue
	if rest, err = asn1.Unmarshal(rest, &digAlgs); err != nil {
		return false, ""
	}
	var eci rfc3161EncapContentInfo
	if rest, err = asn1.Unmarshal(rest, &eci); err != nil || !eci.EContentType.Equal(oidTSTInfo) {
		return false, ""
	}
	tstInfoDER, err := extractASN1OctetBytes(eci.EContent)
	if err != nil || len(tstInfoDER) == 0 {
		return false, ""
	}
	var tstSeq asn1.RawValue
	if _, err := asn1.Unmarshal(tstInfoDER, &tstSeq); err != nil || tstSeq.Class != asn1.ClassUniversal || tstSeq.Tag != asn1.TagSequence {
		return false, ""
	}
	tRest := tstSeq.Bytes
	var tstVer int
	if tRest, err = asn1.Unmarshal(tRest, &tstVer); err != nil {
		return false, ""
	}
	var policy asn1.ObjectIdentifier
	if tRest, err = asn1.Unmarshal(tRest, &policy); err != nil {
		return false, ""
	}
	var imprint rfc3161MessageImprint
	if tRest, err = asn1.Unmarshal(tRest, &imprint); err != nil || len(imprint.HashedMessage) == 0 {
		return false, ""
	}
	var serial *big.Int
	if tRest, err = asn1.Unmarshal(tRest, &serial); err != nil {
		return false, ""
	}
	var genTime time.Time
	if _, err = asn1.Unmarshal(tRest, &genTime); err != nil || genTime.IsZero() {
		return false, ""
	}
	tsTime := genTime.UTC().Format(time.RFC3339)
	_, hashNew, ok := rfc3161HashSpec(imprint.HashAlgorithm.Algorithm)
	if !ok {
		return false, tsTime
	}
	tsSpec := c14nSpec{}
	c14nOK := true
	if tsC14NAlg != "" {
		tsSpec, c14nOK = xmlDSigC14NAlgorithm(tsC14NAlg)
	}
	imprintOK := false
	if c14nOK && sigValNode != nil {
		sigValC14N := canonicalizeC14NNode(sigValNode, sigValCtx, tsSpec, tsIncPrefixes)
		h := hashNew()
		h.Write(sigValC14N)
		if subtle.ConstantTimeCompare(h.Sum(nil), imprint.HashedMessage) == 1 {
			imprintOK = true
		}
	}
	if !imprintOK && c14nOK && len(sigBytes) > 0 {
		h := hashNew()
		h.Write(sigBytes)
		if subtle.ConstantTimeCompare(h.Sum(nil), imprint.HashedMessage) == 1 {
			imprintOK = true
		}
	}
	if !imprintOK {
		return false, tsTime
	}
	var tsaCerts []*x509.Certificate
	var signerInfosRaw asn1.RawValue
	hasSignerInfos := false
	for len(rest) > 0 {
		var field asn1.RawValue
		rest, err = asn1.Unmarshal(rest, &field)
		if err != nil {
			return false, tsTime
		}
		if field.Class == asn1.ClassContextSpecific && field.Tag == 0 {
			cRest := field.Bytes
			for len(cRest) > 0 {
				var certRaw asn1.RawValue
				cRest, err = asn1.Unmarshal(cRest, &certRaw)
				if err != nil {
					break
				}
				if certRaw.Class == asn1.ClassUniversal && certRaw.Tag == asn1.TagSequence {
					if c, cerr := x509.ParseCertificate(certRaw.FullBytes); cerr == nil {
						tsaCerts = append(tsaCerts, c)
					}
				}
			}
			continue
		}
		if field.Class == asn1.ClassContextSpecific && field.Tag == 1 {
			continue
		}
		if field.Class == asn1.ClassUniversal && field.Tag == asn1.TagSet {
			signerInfosRaw = field
			hasSignerInfos = true
			break
		}
	}
	if !hasSignerInfos || len(signerInfosRaw.Bytes) == 0 {
		return false, tsTime
	}
	siRest := signerInfosRaw.Bytes
	for len(siRest) > 0 {
		var siRaw asn1.RawValue
		siRest, err = asn1.Unmarshal(siRest, &siRaw)
		if err != nil {
			return false, tsTime
		}
		if siRaw.Class == asn1.ClassUniversal && siRaw.Tag == asn1.TagSequence {
			if verifyCMSSignerInfo(siRaw.Bytes, tstInfoDER, tsaCerts, genTime, opts) {
				return true, tsTime
			}
		}
	}
	return false, tsTime
}

// openOPC 打开只读OPC ZIP容器并注册池化高速DEFLATE解压器
// 入参: r 随机读取器, size 输入字节总长度
// 返回: *opcPackage 只读OPC容器实例, error 打开或解析错误
func openOPC(r io.ReaderAt, size int64) (*opcPackage, error) {
	zr, err := zip.NewReader(r, size)
	if err != nil {
		return nil, err
	}
	zr.RegisterDecompressor(zip.Deflate, func(rc io.Reader) io.ReadCloser {
		return &pooledFlateReadCloser{fr: gfxgo.AcquireFlateReader(rc)}
	})
	files := make(map[string]*zip.File, len(zr.File))
	for _, f := range zr.File {
		norm := normalizeOPCPartName(f.Name)
		if norm != "" {
			files[norm] = f
		}
	}
	return &opcPackage{
		files:          files,
		relsCache:      make(map[string]map[string]opcRel),
		relsOrderCache: make(map[string][]opcRel),
	}, nil
}

// isValidCompressionLevel 判断压缩级别是否属于合法的DEFLATE级别区间
// 入参: level DEFLATE压缩级别
// 返回: bool 是否合法
func isValidCompressionLevel(level int) bool {
	return level == flate.DefaultCompression || (level >= flate.NoCompression && level <= flate.BestCompression)
}

// opcShouldStorePart 判断OPC部件是否属于已高熵压缩的媒体、归档或嵌套OOXML包，应以ZIP Store直存避免无效二次压缩
// 入参: name OPC部件路径
// 返回: bool 是否应直接Store存储
func opcShouldStorePart(name string) bool {
	norm := normalizeOPCPartName(name)
	ext := path.Ext(norm)
	switch ext {
	case ".png", ".jpg", ".jpeg", ".gif", ".webp", ".avif", ".heic", ".heif", ".jxl", ".jp2", ".jpx", ".jxr", ".wdp", ".hdp",
		".mp3", ".mp4", ".m4a", ".m4v", ".aac", ".flac", ".ogg", ".opus", ".webm", ".mov", ".mkv", ".wma", ".wmv",
		".zip", ".gz", ".7z", ".emz", ".wmz", ".pdf", ".woff", ".woff2":
		return true
	case ".xlsx", ".xlsm", ".docx", ".docm", ".pptx", ".pptm":
		return strings.HasPrefix(norm, "embeddings/") || strings.Contains(norm, "/embeddings/")
	}
	return false
}

// opcCanCopyZipFile 判断源ZIP条目是否满足零解压直通条件（路径一致且压缩算法兼容且目标不要求重压）
// 入参: zf 源ZIP条目, dstName 目标规范化部件路径, targetLevel 目标DEFLATE压缩级别
// 返回: bool 是否可直接调用zip.Writer.Copy零解压透传
func opcCanCopyZipFile(zf *zip.File, dstName string, targetLevel int) bool {
	if zf == nil || zf.Name != dstName {
		return false
	}
	switch zf.Method {
	case zip.Store:
		return targetLevel == flate.DefaultCompression || targetLevel == flate.NoCompression || opcShouldStorePart(dstName)
	case zip.Deflate:
		return targetLevel == flate.DefaultCompression
	default:
		return false
	}
}

// newOPCMediaPool 创建指定媒体目录前缀的包内统一媒体去重池
// 入参: prefix 媒体部件路径前缀（如word/media/、xl/media/、ppt/media/）
// 返回: *opcMediaPool 统一媒体去重池实例
func newOPCMediaPool(prefix string) *opcMediaPool {
	cleaned := cleanOPCPartPath(prefix)
	if cleaned != "" && !strings.HasSuffix(cleaned, "/") {
		cleaned += "/"
	}
	return &opcMediaPool{
		prefix:      cleaned,
		prefixLower: strings.ToLower(cleaned),
		nextIndex:   1,
		byHash:      make(map[opcMediaKey]string),
		used:        make(map[string]bool),
	}
}

// newOPCWriter 创建新的OPC容器写出器
// 返回: *opcWriter OPC容器写出器实例
func newOPCWriter() *opcWriter {
	return &opcWriter{
		partIndex: make(map[string]int),
		defaults: map[string]string{
			"rels": ctRels,
			"xml":  ctXML,
		},
		partRels:         make(map[string][]opcRel),
		compressionLevel: gfxgo.FlateDefaultCompression,
	}
}

// newXMLScanner 创建零反射字节流XML扫描器
// 入参: data XML原始字节切片
// 返回: *xmlScanner XML扫描器实例
func newXMLScanner(data []byte) *xmlScanner {
	s := &xmlScanner{}
	s.reset(data)
	return s
}

// newStrictXMLScanner 创建启用单遍XML 1.0严格良构性校验的零反射字节流XML扫描器
// 入参: data XML原始字节切片
// 返回: *xmlScanner 严格模式XML扫描器实例
func newStrictXMLScanner(data []byte) *xmlScanner {
	s := &xmlScanner{strict: true}
	s.reset(data)
	return s
}

// isXMLNameStartRune 判断Unicode码点是否符合XML 1.0第五版NameStartChar（不含冒号）
// 入参: r Unicode码点
// 返回: bool 是否为合法XML名称起始字符
func isXMLNameStartRune(r rune) bool {
	if (r >= 'A' && r <= 'Z') || (r >= 'a' && r <= 'z') || r == '_' {
		return true
	}
	return (r >= 0xC0 && r <= 0xD6) ||
		(r >= 0xD8 && r <= 0xF6) ||
		(r >= 0xF8 && r <= 0x2FF) ||
		(r >= 0x370 && r <= 0x37D) ||
		(r >= 0x37F && r <= 0x1FFF) ||
		(r >= 0x200C && r <= 0x200D) ||
		(r >= 0x2070 && r <= 0x218F) ||
		(r >= 0x2C00 && r <= 0x2FEF) ||
		(r >= 0x3001 && r <= 0xD7FF) ||
		(r >= 0xF900 && r <= 0xFDCF) ||
		(r >= 0xFDF0 && r <= 0xFFFD) ||
		(r >= 0x10000 && r <= 0xEFFFF)
}

// isXMLNameCharRune 判断Unicode码点是否符合XML 1.0第五版NameChar（不含冒号）
// 入参: r Unicode码点
// 返回: bool 是否为合法XML名称续接字符
func isXMLNameCharRune(r rune) bool {
	if isXMLNameStartRune(r) || (r >= '0' && r <= '9') || r == '-' || r == '.' {
		return true
	}
	return r == 0xB7 || (r >= 0x0300 && r <= 0x036F) || (r >= 0x203F && r <= 0x2040)
}

// isValidXML10Char 判断Unicode码点是否属于XML 1.0合法Char字符范围
// 入参: r Unicode码点
// 返回: bool 是否为合法XML 1.0字符
func isValidXML10Char(r rune) bool {
	return r == 0x09 || r == 0x0A || r == 0x0D ||
		(r >= 0x20 && r <= 0xD7FF) ||
		(r >= 0xE000 && r <= 0xFFFD) ||
		(r >= 0x10000 && r <= 0x10FFFF)
}

// isStrictXMLNameValid 按XML 1.0与XML Namespaces 1.0严格校验元素名、属性名或PI目标名
// 入参: name 原始XML名称字节切片
// 返回: bool 名称是否符合严格XML名称语法规范
func isStrictXMLNameValid(name []byte) bool {
	if len(name) == 0 {
		return false
	}
	colonSeen := false
	needStart := true
	for i := 0; i < len(name); {
		b := name[i]
		if b == ':' {
			if needStart || colonSeen || i == len(name)-1 {
				return false
			}
			colonSeen = true
			needStart = true
			i++
			continue
		}
		if b < 0x80 {
			if needStart {
				if !((b >= 'A' && b <= 'Z') || (b >= 'a' && b <= 'z') || b == '_') {
					return false
				}
				needStart = false
			} else if !((b >= 'A' && b <= 'Z') || (b >= 'a' && b <= 'z') || (b >= '0' && b <= '9') || b == '-' || b == '.' || b == '_') {
				return false
			}
			i++
			continue
		}
		r, sz := utf8.DecodeRune(name[i:])
		if r == utf8.RuneError && sz == 1 {
			return false
		}
		if needStart {
			if !isXMLNameStartRune(r) {
				return false
			}
			needStart = false
		} else if !isXMLNameCharRune(r) {
			return false
		}
		i += sz
	}
	return !needStart
}

// validateStrictXMLEntities 单遍严格校验XML 1.0文本或属性值中的预定义与数字字符引用（拒绝大写&#X与非法Char码点）
// 入参: raw 待校验文本或属性值字节切片
// 返回: error 首个未知或非法实体语法错误
func validateStrictXMLEntities(raw []byte) error {
	for i := 0; i < len(raw); i++ {
		if raw[i] != '&' {
			continue
		}
		semi := bytes.IndexByte(raw[i+1:], ';')
		if semi <= 0 || semi > xmlMaxEntityScanLen {
			return fmt.Errorf("malformed xml entity")
		}
		ent := raw[i+1 : i+1+semi]
		if ent[0] == '#' {
			if len(ent) < 2 {
				return fmt.Errorf("malformed xml character reference")
			}
			var v uint64
			if ent[1] == 'x' {
				if len(ent) < 3 {
					return fmt.Errorf("malformed xml hex character reference")
				}
				for _, c := range ent[2:] {
					var d uint64
					switch {
					case c >= '0' && c <= '9':
						d = uint64(c - '0')
					case c >= 'a' && c <= 'f':
						d = uint64(c-'a') + 10
					case c >= 'A' && c <= 'F':
						d = uint64(c-'A') + 10
					default:
						return fmt.Errorf("malformed xml hex character reference")
					}
					v = (v << 4) | d
					if v > utf8.MaxRune {
						return fmt.Errorf("xml character reference out of range")
					}
				}
			} else if ent[1] == 'X' {
				return fmt.Errorf("uppercase hex prefix in xml character reference")
			} else {
				for _, c := range ent[1:] {
					if c < '0' || c > '9' {
						return fmt.Errorf("malformed xml decimal character reference")
					}
					v = v*10 + uint64(c-'0')
					if v > utf8.MaxRune {
						return fmt.Errorf("xml character reference out of range")
					}
				}
			}
			if !isValidXML10Char(rune(v)) {
				return fmt.Errorf("invalid xml 1.0 character reference U+%04X", v)
			}
		} else if _, ok := decodeXMLEntity(ent); !ok {
			return fmt.Errorf("unknown or malformed xml entity")
		}
		i += semi + 1
	}
	return nil
}

// normalizeOPCPartName 将OPC部件路径归一化为小写正斜杠且无前导斜杠格式
// 入参: name 原始OPC部件路径
// 返回: string 归一化后的小写部件路径
func normalizeOPCPartName(name string) string {
	cleaned := cleanOPCPartPath(name)
	if cleaned == "" {
		return ""
	}
	return strings.ToLower(cleaned)
}

// cleanOPCPartPath 规范化OPC部件路径但保留原始大小写
// 入参: name 原始OPC部件路径
// 返回: string 规范化后的部件路径
func cleanOPCPartPath(name string) string {
	if name == "" {
		return ""
	}
	if strings.ContainsRune(name, '\\') {
		name = strings.ReplaceAll(name, "\\", "/")
	}
	for len(name) > 0 && name[0] == '/' {
		name = name[1:]
	}
	if name == "" {
		return ""
	}
	cleaned := path.Clean(name)
	if cleaned == "." || cleaned == "/" {
		return ""
	}
	for len(cleaned) > 0 && cleaned[0] == '/' {
		cleaned = cleaned[1:]
	}
	return cleaned
}

// opcRelsPathFor 返回指定部件对应的关系文件路径
// 入参: part 源部件路径，空串表示包级根关系
// 返回: string 对应的.rels关系部件路径
func opcRelsPathFor(part string) string {
	cleaned := cleanOPCPartPath(part)
	if cleaned == "" {
		return "_rels/.rels"
	}
	dir, file := path.Split(cleaned)
	return dir + "_rels/" + file + ".rels"
}

// xmlLocalNameBytes 提取XML带前缀名称的本地名切片
// 入参: name 完整XML标签或属性名字节切片
// 返回: []byte 本地名字节切片
func xmlLocalNameBytes(name []byte) []byte {
	for i := len(name) - 1; i >= 0; i-- {
		if name[i] == ':' {
			return name[i+1:]
		}
	}
	return name
}

// xmlPrefixBytes 提取XML带前缀名称的命名空间前缀切片，无前缀返回nil
// 入参: name 完整XML标签或属性名字节切片
// 返回: []byte 命名空间前缀字节切片
func xmlPrefixBytes(name []byte) []byte {
	for i := len(name) - 1; i >= 0; i-- {
		if name[i] == ':' {
			return name[:i]
		}
	}
	return nil
}

// relTypeTail 提取关系类型URI的相对后缀，返回后缀以及是否为标准relationships URI
// 入参: u 关系类型URI或名称
// 返回: string 相对后缀, bool 是否为标准relationships URI
func relTypeTail(u string) (string, bool) {
	if strings.HasPrefix(u, relPrefixTransitional) {
		return u[len(relPrefixTransitional):], true
	}
	if strings.HasPrefix(u, relPrefixStrict) {
		return u[len(relPrefixStrict):], true
	}
	const marker = "/relationships/"
	if idx := strings.Index(u, marker); idx >= 0 {
		return u[idx+len(marker):], true
	}
	if strings.Contains(u, "://") {
		return "", false
	}
	return strings.TrimPrefix(u, "/"), false
}

// matchRelType 判断两个OPC关系类型是否语义等价（兼容Transitional、Strict OOXML及后缀匹配）
// 入参: a 首个关系类型, b 目标关系类型
// 返回: bool 是否语义等价
func matchRelType(a, b string) bool {
	if a == "" || b == "" {
		return false
	}
	if a == b {
		return true
	}
	ta, isRelA := relTypeTail(a)
	tb, isRelB := relTypeTail(b)
	if ta == "" || tb == "" {
		return false
	}
	if strings.Contains(a, "://") && !isRelA {
		return false
	}
	if strings.Contains(b, "://") && !isRelB {
		return false
	}
	if ta == tb {
		return true
	}
	la := ta
	if i := strings.LastIndexByte(ta, '/'); i >= 0 {
		la = ta[i+1:]
	}
	lb := tb
	if i := strings.LastIndexByte(tb, '/'); i >= 0 {
		lb = tb[i+1:]
	}
	if (strings.IndexByte(ta, '/') < 0 || strings.IndexByte(tb, '/') < 0) && la != "" && la == lb {
		return true
	}
	return false
}

// mcKnownNamespaceSupported 判断命名空间URI是否在默认支持的OOXML扩展集合中
// 入参: prefix 命名空间前缀, uri 命名空间URI
// 返回: bool 是否受支持
func mcKnownNamespaceSupported(prefix, uri string) bool {
	return uri != "" && mcKnownSupportedURIs[uri]
}

// parseXStringEscape 解析位置pos处的ECMA-376十六进制转义序列_xHHHH_
// 入参: s 源字符串, pos 起始字节偏移
// 返回: uint16 解码后的UTF-16码元, bool 是否为有效转义序列
func parseXStringEscape(s string, pos int) (uint16, bool) {
	if pos+7 > len(s) || s[pos] != '_' || s[pos+1] != 'x' || s[pos+6] != '_' {
		return 0, false
	}
	var v uint16
	for i := 2; i < 6; i++ {
		c := s[pos+i]
		var d uint16
		switch {
		case c >= '0' && c <= '9':
			d = uint16(c - '0')
		case c >= 'A' && c <= 'F':
			d = uint16(c-'A') + 10
		case c >= 'a' && c <= 'f':
			d = uint16(c-'a') + 10
		default:
			return 0, false
		}
		v = (v << 4) | d
	}
	return v, true
}

// needsXStringEscape 判断码点是否属于需以ST_Xstring转义保护的XML 1.0非法或易失控制字符
// 入参: r 待检测Unicode码点
// 返回: bool 是否需要转义
func needsXStringEscape(r rune) bool {
	if r < 0x20 {
		return r != '\t' && r != '\n'
	}
	return r == 0xFFFE || r == 0xFFFF || (r >= 0xD800 && r <= 0xDFFF)
}

// decodeXString 按ECMA-376 ST_Xstring规范单趟解码_xHHHH_十六进制转义与UTF-16代理对
// 入参: s 待解码字符串
// 返回: string 解码后的字符串
func decodeXString(s string) string {
	if !strings.Contains(s, "_x") {
		return s
	}
	var sb strings.Builder
	sb.Grow(len(s))
	for i := 0; i < len(s); {
		if v, ok := parseXStringEscape(s, i); ok {
			if v >= 0xD800 && v <= 0xDBFF {
				if v2, ok2 := parseXStringEscape(s, i+7); ok2 && v2 >= 0xDC00 && v2 <= 0xDFFF {
					sb.WriteRune(utf16.DecodeRune(rune(v), rune(v2)))
					i += 14
					continue
				}
			}
			sb.WriteRune(rune(v))
			i += 7
			continue
		}
		r, sz := utf8.DecodeRuneInString(s[i:])
		sb.WriteRune(r)
		i += sz
	}
	return sb.String()
}

// encodeXString 按ECMA-376 ST_Xstring规范编码控制字符并转义字面_xHHHH_防歧义嵌套
// 入参: s 待编码字符串
// 返回: string 编码后的字符串
func encodeXString(s string) string {
	const hexDigits = "0123456789ABCDEF"
	need := false
	for i := 0; i < len(s); {
		if s[i] == '_' {
			if _, ok := parseXStringEscape(s, i); ok {
				need = true
				break
			}
		}
		r, sz := utf8.DecodeRuneInString(s[i:])
		if needsXStringEscape(r) {
			need = true
			break
		}
		i += sz
	}
	if !need {
		return s
	}
	var sb strings.Builder
	sb.Grow(len(s) + 16)
	for i := 0; i < len(s); {
		if s[i] == '_' {
			if _, ok := parseXStringEscape(s, i); ok {
				sb.WriteString("_x005F_")
				i++
				continue
			}
		}
		r, sz := utf8.DecodeRuneInString(s[i:])
		if needsXStringEscape(r) {
			u := uint16(r)
			sb.WriteByte('_')
			sb.WriteByte('x')
			sb.WriteByte(hexDigits[(u>>12)&0xF])
			sb.WriteByte(hexDigits[(u>>8)&0xF])
			sb.WriteByte(hexDigits[(u>>4)&0xF])
			sb.WriteByte(hexDigits[u&0xF])
			sb.WriteByte('_')
			i += sz
			continue
		}
		sb.WriteString(s[i : i+sz])
		i += sz
	}
	return sb.String()
}

// isXMLSpace 判断字节是否为XML空白字符
// 入参: b 待判定字节
// 返回: bool 是否为XML空白字符
func isXMLSpace(b byte) bool {
	return b == ' ' || b == '\t' || b == '\r' || b == '\n'
}

// decodeXMLText 高效解码XML文本或属性值中的标准与数字实体
// 入参: raw 原始XML文本字节切片
// 返回: string 实体解码后的字符串
func decodeXMLText(raw []byte) string {
	amp := bytes.IndexByte(raw, '&')
	if amp < 0 {
		return string(raw)
	}
	out := make([]byte, 0, len(raw))
	pos := 0
	for pos < len(raw) {
		idx := bytes.IndexByte(raw[pos:], '&')
		if idx < 0 {
			out = append(out, raw[pos:]...)
			break
		}
		out = append(out, raw[pos:pos+idx]...)
		pos += idx
		limit := pos + xmlMaxEntityScanLen
		if limit > len(raw) {
			limit = len(raw)
		}
		semi := -1
		for j := pos + 1; j < limit; j++ {
			c := raw[j]
			if c == ';' {
				semi = j - pos
				break
			}
			if c == '&' || c == '<' || isXMLSpace(c) {
				break
			}
		}
		if semi <= 1 {
			out = append(out, '&')
			pos++
			continue
		}
		ent := raw[pos+1 : pos+semi]
		if decoded, ok := decodeXMLEntity(ent); ok {
			out = utf8.AppendRune(out, decoded)
			pos += semi + 1
			continue
		}
		out = append(out, '&')
		pos++
	}
	return string(out)
}

// decodeXMLEntity 解析单个不含&与;的XML实体为Unicode码点
// 入参: ent 实体名称或数字引用字节切片
// 返回: rune 解码后的Unicode码点, bool 是否解码成功
func decodeXMLEntity(ent []byte) (rune, bool) {
	switch len(ent) {
	case 2:
		if ent[0] == 'l' && ent[1] == 't' {
			return '<', true
		}
		if ent[0] == 'g' && ent[1] == 't' {
			return '>', true
		}
	case 3:
		if ent[0] == 'a' && ent[1] == 'm' && ent[2] == 'p' {
			return '&', true
		}
	case 4:
		if ent[0] == 'q' && ent[1] == 'u' && ent[2] == 'o' && ent[3] == 't' {
			return '"', true
		}
		if ent[0] == 'a' && ent[1] == 'p' && ent[2] == 'o' && ent[3] == 's' {
			return '\'', true
		}
	}
	if len(ent) >= 2 && ent[0] == '#' {
		var v uint64
		var err error
		if ent[1] == 'x' || ent[1] == 'X' {
			if len(ent) < 3 {
				return 0, false
			}
			v, err = strconv.ParseUint(string(ent[2:]), 16, 32)
		} else {
			v, err = strconv.ParseUint(string(ent[1:]), 10, 32)
		}
		if err == nil && v <= utf8.MaxRune {
			return rune(v), true
		}
	}
	return 0, false
}

// appendXMLEscaped 将字符串按XML转义规则追加至目标字节缓冲并单遍过滤XML 1.0非法控制字符
// 入参: dst 目标字节缓冲, s 待转义字符串
// 返回: []byte 追加后的字节缓冲
func appendXMLEscaped(dst []byte, s string) []byte {
	last := 0
	n := len(s)
	for i := 0; i < n; i++ {
		b := s[i]
		if b >= 0x20 && b != '&' && b != '<' && b != '>' && b != '"' && b != '\'' && b != 0xEF {
			continue
		}
		if b == 0xEF {
			if i+2 < n && s[i+1] == 0xBF && (s[i+2] == 0xBE || s[i+2] == 0xBF) {
				if last < i {
					dst = append(dst, s[last:i]...)
				}
				i += 2
				last = i + 1
			}
			continue
		}
		if b < 0x20 {
			if b == '\t' || b == '\n' || b == '\r' {
				continue
			}
			if last < i {
				dst = append(dst, s[last:i]...)
			}
			last = i + 1
			continue
		}
		if last < i {
			dst = append(dst, s[last:i]...)
		}
		switch b {
		case '&':
			dst = append(dst, "&amp;"...)
		case '<':
			dst = append(dst, "&lt;"...)
		case '>':
			dst = append(dst, "&gt;"...)
		case '"':
			dst = append(dst, "&quot;"...)
		case '\'':
			dst = append(dst, "&apos;"...)
		}
		last = i + 1
	}
	if last < n {
		dst = append(dst, s[last:]...)
	}
	return dst
}

// appendXMLTag 将单个文本标签追加至目标XML缓冲
// 入参: dst 目标字节缓冲, tag 标签名称, value 标签文本值
// 返回: []byte 追加后的字节缓冲
func appendXMLTag(dst []byte, tag, value string) []byte {
	if value == "" {
		return dst
	}
	dst = append(dst, '<')
	dst = append(dst, tag...)
	dst = append(dst, '>')
	dst = appendXMLEscaped(dst, value)
	dst = append(dst, "</"...)
	dst = append(dst, tag...)
	dst = append(dst, '>')
	return dst
}

// buildRelsXML 生成OPC标准关系XML字节切片
// 入参: rels 关系条目列表
// 返回: []byte 序列化后的关系XML字节切片
func buildRelsXML(rels []opcRel) []byte {
	buf := make([]byte, 0, 128+len(rels)*128)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`...)
	for _, r := range rels {
		buf = append(buf, `<Relationship Id="`...)
		buf = appendXMLEscaped(buf, r.ID)
		buf = append(buf, `" Type="`...)
		buf = appendXMLEscaped(buf, r.Type)
		buf = append(buf, `" Target="`...)
		buf = appendXMLEscaped(buf, r.Target)
		if r.TargetMode != "" {
			buf = append(buf, `" TargetMode="`...)
			buf = appendXMLEscaped(buf, r.TargetMode)
		}
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</Relationships>`...)
	return buf
}

// parseCorePropsXML 解析docProps/core.xml中的全部标准核心文档属性
// 入参: data core.xml原始字节切片, props 目标文档属性结构指针
func parseCorePropsXML(data []byte, props *DocProperties) {
	if props == nil || len(data) == 0 {
		return
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart {
			continue
		}
		switch string(sc.local) {
		case "title":
			props.Title = sc.readElementText()
		case "subject":
			props.Subject = sc.readElementText()
		case "creator":
			props.Creator = sc.readElementText()
		case "keywords":
			props.Keywords = sc.readElementText()
		case "description":
			props.Description = sc.readElementText()
		case "lastModifiedBy":
			props.LastModifiedBy = sc.readElementText()
		case "created":
			props.Created = sc.readElementText()
		case "modified":
			props.Modified = sc.readElementText()
		case "category":
			props.Category = sc.readElementText()
		case "contentStatus":
			props.ContentStatus = sc.readElementText()
		case "revision":
			props.Revision = sc.readElementText()
		case "identifier":
			props.Identifier = sc.readElementText()
		case "language":
			props.Language = sc.readElementText()
		case "version":
			props.Version = sc.readElementText()
		}
	}
}

// parseAppPropsXML 解析docProps/app.xml中的全部标准扩展文档属性与统计计数
// 入参: data app.xml原始字节切片, props 目标文档属性结构指针
func parseAppPropsXML(data []byte, props *DocProperties) {
	if props == nil || len(data) == 0 {
		return
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart {
			continue
		}
		switch string(sc.local) {
		case "Application":
			props.Application = sc.readElementText()
		case "Company":
			props.Company = sc.readElementText()
		case "Manager":
			props.Manager = sc.readElementText()
		case "Template":
			props.Template = sc.readElementText()
		case "AppVersion":
			props.AppVersion = sc.readElementText()
		case "Pages":
			if v, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil {
				props.Pages = v
			}
		case "Words":
			if v, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil {
				props.Words = v
			}
		case "Characters":
			if v, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil {
				props.Characters = v
			}
		case "Lines":
			if v, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil {
				props.Lines = v
			}
		case "Paragraphs":
			if v, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil {
				props.Paragraphs = v
			}
		case "Slides":
			if v, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil {
				props.Slides = v
			}
		case "Notes":
			if v, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil {
				props.Notes = v
			}
		case "HiddenSlides":
			if v, err := strconv.Atoi(strings.TrimSpace(sc.readElementText())); err == nil {
				props.HiddenSlides = v
			}
		}
	}
}

// appendXMLIntTag 在整数值大于0时将单个整型文本标签追加至目标XML缓冲
// 入参: dst 目标字节缓冲, tag 标签名称, value 正整数值
// 返回: []byte 追加后的字节缓冲
func appendXMLIntTag(dst []byte, tag string, value int) []byte {
	if value <= 0 {
		return dst
	}
	dst = append(dst, '<')
	dst = append(dst, tag...)
	dst = append(dst, '>')
	dst = strconv.AppendInt(dst, int64(value), 10)
	dst = append(dst, "</"...)
	dst = append(dst, tag...)
	dst = append(dst, '>')
	return dst
}

// buildCorePropsXML 生成OPC核心属性docProps/core.xml字节切片
// 入参: props 文档元数据属性
// 返回: []byte 序列化后的core.xml字节切片
func buildCorePropsXML(props DocProperties) []byte {
	buf := make([]byte, 0, 512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">`...)
	buf = appendXMLTag(buf, "dc:title", props.Title)
	buf = appendXMLTag(buf, "dc:subject", props.Subject)
	buf = appendXMLTag(buf, "dc:creator", props.Creator)
	buf = appendXMLTag(buf, "cp:keywords", props.Keywords)
	buf = appendXMLTag(buf, "dc:description", props.Description)
	buf = appendXMLTag(buf, "cp:lastModifiedBy", props.LastModifiedBy)
	buf = appendXMLTag(buf, "cp:revision", props.Revision)
	buf = appendXMLTag(buf, "cp:category", props.Category)
	buf = appendXMLTag(buf, "cp:contentStatus", props.ContentStatus)
	buf = appendXMLTag(buf, "dc:identifier", props.Identifier)
	buf = appendXMLTag(buf, "dc:language", props.Language)
	buf = appendXMLTag(buf, "cp:version", props.Version)
	if props.Created != "" {
		buf = append(buf, `<dcterms:created xsi:type="dcterms:W3CDTF">`...)
		buf = appendXMLEscaped(buf, props.Created)
		buf = append(buf, `</dcterms:created>`...)
	}
	if props.Modified != "" {
		buf = append(buf, `<dcterms:modified xsi:type="dcterms:W3CDTF">`...)
		buf = appendXMLEscaped(buf, props.Modified)
		buf = append(buf, `</dcterms:modified>`...)
	}
	buf = append(buf, `</cp:coreProperties>`...)
	return buf
}

// buildAppPropsXML 生成OPC扩展属性docProps/app.xml字节切片
// 入参: props 文档元数据属性
// 返回: []byte 序列化后的app.xml字节切片
func buildAppPropsXML(props DocProperties) []byte {
	buf := make([]byte, 0, 384)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties">`...)
	buf = appendXMLTag(buf, "Template", props.Template)
	buf = appendXMLIntTag(buf, "Pages", props.Pages)
	buf = appendXMLIntTag(buf, "Words", props.Words)
	buf = appendXMLIntTag(buf, "Characters", props.Characters)
	buf = appendXMLTag(buf, "Application", props.Application)
	buf = appendXMLIntTag(buf, "Lines", props.Lines)
	buf = appendXMLIntTag(buf, "Paragraphs", props.Paragraphs)
	buf = appendXMLIntTag(buf, "Slides", props.Slides)
	buf = appendXMLIntTag(buf, "Notes", props.Notes)
	buf = appendXMLIntTag(buf, "HiddenSlides", props.HiddenSlides)
	buf = appendXMLTag(buf, "Manager", props.Manager)
	buf = appendXMLTag(buf, "Company", props.Company)
	buf = appendXMLTag(buf, "AppVersion", props.AppVersion)
	buf = append(buf, `</Properties>`...)
	return buf
}

// parseCustomPropsXML 解析docProps/custom.xml中的自定义属性集合
// 入参: data custom.xml原始字节切片
// 返回: []DocCustomProperty 解析后的自定义属性列表
func parseCustomPropsXML(data []byte) []DocCustomProperty {
	sc := newXMLScanner(data)
	var out []DocCustomProperty
	for sc.next() {
		if sc.kind != xmlStart || !sc.isLocal("property") {
			continue
		}
		prop := DocCustomProperty{
			Name:     sc.attrValue("name"),
			FormatID: sc.attrValue("fmtid"),
		}
		propDepth := sc.depth
		for sc.next() {
			if sc.kind == xmlEnd && sc.depth == propDepth {
				break
			}
			if sc.depth < propDepth {
				break
			}
			if sc.depth != propDepth+1 || (sc.kind != xmlStart && sc.kind != xmlSelfClose) {
				continue
			}
			vtType := string(sc.local)
			var rawVal string
			if sc.kind == xmlStart {
				rawVal = sc.readElementText()
			}
			prop.Type = vtType
			prop.Value = parseCustomPropValue(vtType, rawVal)
		}
		if prop.Name != "" || prop.Type != "" {
			out = append(out, prop)
		}
	}
	return out
}

// parseCustomPropValue 按OOXML docPropsVTypes类型将文本值转换为对应Go值
// 入参: vtType 变体类型名, raw 原始文本值
// 返回: any 转换后的属性Go值
func parseCustomPropValue(vtType, raw string) any {
	switch vtType {
	case "i4", "i1", "i2", "int":
		if v, err := strconv.ParseInt(strings.TrimSpace(raw), 10, 32); err == nil {
			return int32(v)
		}
		return raw
	case "i8":
		if v, err := strconv.ParseInt(strings.TrimSpace(raw), 10, 64); err == nil {
			return v
		}
		return raw
	case "ui1", "ui2", "ui4", "uint":
		if v, err := strconv.ParseUint(strings.TrimSpace(raw), 10, 32); err == nil {
			return uint32(v)
		}
		return raw
	case "ui8":
		if v, err := strconv.ParseUint(strings.TrimSpace(raw), 10, 64); err == nil {
			return v
		}
		return raw
	case "r8", "r4":
		if v, err := strconv.ParseFloat(strings.TrimSpace(raw), 64); err == nil {
			return v
		}
		return raw
	case "bool":
		low := strings.ToLower(strings.TrimSpace(raw))
		if low == "true" || low == "1" {
			return true
		}
		if low == "false" || low == "0" {
			return false
		}
		return raw
	case "filetime", "lpwstr", "lpstr", "bstr":
		return raw
	default:
		return raw
	}
}

// formatCustomPropValue 规范化自定义属性变体类型名并格式化XML文本值
// 入参: prop 自定义属性条目
// 返回: string 规范变体类型名, string 格式化后的XML文本值
func formatCustomPropValue(prop DocCustomProperty) (string, string) {
	vtType := strings.TrimSpace(prop.Type)
	if vtType == "" {
		switch prop.Value.(type) {
		case bool:
			vtType = "bool"
		case int, int8, int16, int32, int64, uint, uint8, uint16, uint32, uint64:
			vtType = "i4"
		case float32, float64:
			vtType = "r8"
		case time.Time:
			vtType = "filetime"
		default:
			vtType = "lpwstr"
		}
	} else {
		switch strings.ToLower(vtType) {
		case "string", "str", "text":
			vtType = "lpwstr"
		case "int", "int32", "integer":
			vtType = "i4"
		case "int64":
			vtType = "i8"
		case "float", "float64", "double":
			vtType = "r8"
		case "float32":
			vtType = "r4"
		case "bool", "boolean":
			vtType = "bool"
		case "date", "datetime", "time":
			vtType = "filetime"
		}
	}
	if prop.Value == nil {
		return vtType, ""
	}
	switch vtType {
	case "bool":
		switch v := prop.Value.(type) {
		case bool:
			if v {
				return vtType, "true"
			}
			return vtType, "false"
		case string:
			low := strings.ToLower(strings.TrimSpace(v))
			if low == "1" || low == "true" {
				return vtType, "true"
			}
			return vtType, "false"
		default:
			return vtType, fmt.Sprint(v)
		}
	case "i4":
		switch v := prop.Value.(type) {
		case int:
			return vtType, strconv.Itoa(v)
		case int8:
			return vtType, strconv.FormatInt(int64(v), 10)
		case int16:
			return vtType, strconv.FormatInt(int64(v), 10)
		case int32:
			return vtType, strconv.FormatInt(int64(v), 10)
		case int64:
			return vtType, strconv.FormatInt(v, 10)
		case uint:
			return vtType, strconv.FormatUint(uint64(v), 10)
		case uint8:
			return vtType, strconv.FormatUint(uint64(v), 10)
		case uint16:
			return vtType, strconv.FormatUint(uint64(v), 10)
		case uint32:
			return vtType, strconv.FormatUint(uint64(v), 10)
		case uint64:
			return vtType, strconv.FormatUint(v, 10)
		case float64:
			return vtType, strconv.FormatInt(int64(v), 10)
		case string:
			return vtType, strings.TrimSpace(v)
		default:
			return vtType, fmt.Sprint(v)
		}
	case "r8":
		switch v := prop.Value.(type) {
		case float64:
			return vtType, strconv.FormatFloat(v, 'g', -1, 64)
		case float32:
			return vtType, strconv.FormatFloat(float64(v), 'g', -1, 32)
		case int:
			return vtType, strconv.Itoa(v)
		case int32:
			return vtType, strconv.FormatInt(int64(v), 10)
		case int64:
			return vtType, strconv.FormatInt(v, 10)
		case string:
			return vtType, strings.TrimSpace(v)
		default:
			return vtType, fmt.Sprint(v)
		}
	case "filetime":
		switch v := prop.Value.(type) {
		case time.Time:
			return vtType, v.UTC().Format("2006-01-02T15:04:05Z")
		case string:
			return vtType, strings.TrimSpace(v)
		default:
			return vtType, fmt.Sprint(v)
		}
	default:
		if s, ok := prop.Value.(string); ok {
			return vtType, s
		}
		return vtType, fmt.Sprint(prop.Value)
	}
}

// buildCustomPropsXML 生成OPC自定义属性docProps/custom.xml字节切片
// 入参: custom 自定义属性列表
// 返回: []byte 序列化后的custom.xml字节切片
func buildCustomPropsXML(custom []DocCustomProperty) []byte {
	buf := make([]byte, 0, 256+len(custom)*128)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/custom-properties" xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">`...)
	pid := 2
	for _, prop := range custom {
		fmtID := strings.TrimSpace(prop.FormatID)
		if fmtID == "" {
			fmtID = customPropsDefaultFmtID
		}
		vtType, valStr := formatCustomPropValue(prop)
		buf = append(buf, `<property fmtid="`...)
		buf = appendXMLEscaped(buf, fmtID)
		buf = append(buf, `" pid="`...)
		buf = strconv.AppendInt(buf, int64(pid), 10)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, prop.Name)
		buf = append(buf, `"><vt:`...)
		buf = append(buf, vtType...)
		buf = append(buf, '>')
		buf = appendXMLEscaped(buf, valStr)
		buf = append(buf, `</vt:`...)
		buf = append(buf, vtType...)
		buf = append(buf, `></property>`...)
		pid++
	}
	buf = append(buf, `</Properties>`...)
	return buf
}

// isOPCSignatureContentType 判断内容类型是否属于OPC数字签名起源、XML签名或签名证书类型
// 入参: ct MIME内容类型字符串
// 返回: bool 是否为数字签名相关内容类型
func isOPCSignatureContentType(ct string) bool {
	return strings.EqualFold(ct, ctDigSigOrigin) || strings.EqualFold(ct, ctDigSigXML) || strings.EqualFold(ct, ctDigSigCert)
}

// isOPCSignaturePart 判断规范化OPC部件路径是否属于默认数字签名目录
// 入参: norm 归一化后的小写部件路径
// 返回: bool 是否为默认数字签名目录部件
func isOPCSignaturePart(norm string) bool {
	return strings.HasPrefix(norm, "_xmlsignatures/")
}

// isOPCSignatureRel 判断OPC关系条目是否为数字签名关系或指向数字签名部件（支持自定义签名目录）
// 入参: srcPkg 源OPC容器, sourcePart 源部件路径, r 关系条目
// 返回: bool 是否为数字签名相关关系
func isOPCSignatureRel(srcPkg *opcPackage, sourcePart string, r opcRel) bool {
	if strings.Contains(strings.ToLower(r.Type), "digital-signature") {
		return true
	}
	if !strings.EqualFold(r.TargetMode, "External") && srcPkg != nil {
		return srcPkg.isSignaturePart(srcPkg.resolveTarget(sourcePart, r.Target))
	}
	return false
}

// opcRelMatchesSet 判断关系类型是否命中待过滤或受管关系类型集合
// 入参: relType 关系类型URI, set 关系类型过滤集合
// 返回: bool 是否命中集合
func opcRelMatchesSet(relType string, set map[string]bool) bool {
	if len(set) == 0 {
		return false
	}
	if set[relType] {
		return true
	}
	for k, ok := range set {
		if ok && matchRelType(relType, k) {
			return true
		}
	}
	return false
}

// opcRelDedupKey 生成用于关系去重的规范化(Type,Target,TargetMode)键
// 入参: srcPkg 源OPC容器, sourcePart 源部件路径, r 关系条目
// 返回: string 规范化去重键
func opcRelDedupKey(srcPkg *opcPackage, sourcePart string, r opcRel) string {
	mode := strings.ToLower(strings.TrimSpace(r.TargetMode))
	target := r.Target
	if mode != "external" {
		if srcPkg != nil {
			target = srcPkg.resolveTarget(sourcePart, r.Target)
		} else {
			target = normalizeOPCPartName(r.Target)
		}
	}
	typeKey := r.Type
	if tail, ok := relTypeTail(r.Type); ok && tail != "" {
		typeKey = strings.ToLower(tail)
	} else {
		typeKey = strings.ToLower(r.Type)
	}
	return typeKey + "\x00" + target + "\x00" + mode
}

// mediaMIMETypeByExt 根据文件扩展名返回标准媒体MIME类型
// 入参: ext 文件扩展名
// 返回: string 标准MIME类型，未知返回空串
func mediaMIMETypeByExt(ext string) string {
	switch strings.ToLower(strings.TrimPrefix(strings.TrimSpace(ext), ".")) {
	case "png":
		return "image/png"
	case "jpg", "jpeg":
		return "image/jpeg"
	case "gif":
		return "image/gif"
	case "bmp":
		return "image/bmp"
	case "tif", "tiff":
		return "image/tiff"
	case "webp":
		return "image/webp"
	case "avif":
		return "image/avif"
	case "svg":
		return "image/svg+xml"
	case "emf":
		return "image/x-emf"
	case "wmf":
		return "image/x-wmf"
	case "wdp", "jxr", "hdp":
		return "image/vnd.ms-photo"
	case "ico":
		return "image/x-icon"
	case "mp3":
		return "audio/mpeg"
	case "wav":
		return "audio/wav"
	case "m4a":
		return "audio/mp4"
	case "ogg", "oga":
		return "audio/ogg"
	case "wma":
		return "audio/x-ms-wma"
	case "flac":
		return "audio/flac"
	case "aac":
		return "audio/aac"
	case "mp4", "m4v":
		return "video/mp4"
	case "mov":
		return "video/quicktime"
	case "wmv":
		return "video/x-ms-wmv"
	case "avi":
		return "video/x-msvideo"
	case "webm":
		return "video/webm"
	case "mkv":
		return "video/x-matroska"
	default:
		return ""
	}
}

// detectMediaExtAndMIME 按二进制魔数探测常见图像与音视频的规范扩展名与MIME类型
// 入参: data 媒体原始字节切片, fallbackExt 回退扩展名
// 返回: string 规范扩展名, string MIME内容类型
func detectMediaExtAndMIME(data []byte, fallbackExt string) (string, string) {
	fb := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(fallbackExt), "."))
	if len(data) >= 8 && bytes.Equal(data[:8], []byte{0x89, 'P', 'N', 'G', '\r', '\n', 0x1A, '\n'}) {
		return "png", "image/png"
	}
	if len(data) >= 3 && data[0] == 0xFF && data[1] == 0xD8 && data[2] == 0xFF {
		return "jpeg", "image/jpeg"
	}
	if len(data) >= 6 && (bytes.HasPrefix(data, []byte("GIF87a")) || bytes.HasPrefix(data, []byte("GIF89a"))) {
		return "gif", "image/gif"
	}
	if len(data) >= 14 && data[0] == 'B' && data[1] == 'M' {
		return "bmp", "image/bmp"
	}
	if len(data) >= 4 && data[0] == 'I' && data[1] == 'I' && data[2] == 0xBC && data[3] == 0x01 {
		return "wdp", "image/vnd.ms-photo"
	}
	if len(data) >= 4 && ((data[0] == 'I' && data[1] == 'I' && (data[2] == 0x2A || data[2] == 0x2B) && data[3] == 0x00) ||
		(data[0] == 'M' && data[1] == 'M' && data[2] == 0x00 && (data[3] == 0x2A || data[3] == 0x2B))) {
		return "tiff", "image/tiff"
	}
	if len(data) >= 12 && bytes.Equal(data[:4], []byte("RIFF")) {
		switch string(data[8:12]) {
		case "WEBP":
			return "webp", "image/webp"
		case "WAVE":
			return "wav", "audio/wav"
		case "AVI ":
			return "avi", "video/x-msvideo"
		}
	}
	if len(data) >= 12 && bytes.Equal(data[4:8], []byte("ftyp")) {
		boxSize := int(binary.BigEndian.Uint32(data[0:4]))
		if boxSize < 12 || boxSize > len(data) {
			boxSize = len(data)
		}
		if boxSize > 64 {
			boxSize = 64
		}
		major := string(data[8:12])
		hasBrand := func(target string) bool {
			if major == target {
				return true
			}
			for off := 16; off+4 <= boxSize; off += 4 {
				if string(data[off:off+4]) == target {
					return true
				}
			}
			return false
		}
		if hasBrand("avif") || hasBrand("avis") {
			return "avif", "image/avif"
		}
		if hasBrand("qt  ") {
			return "mov", "video/quicktime"
		}
		if hasBrand("M4A ") || hasBrand("m4a ") {
			return "m4a", "audio/mp4"
		}
		if fb == "m4a" {
			return "m4a", "audio/mp4"
		}
		if fb == "mov" {
			return "mov", "video/quicktime"
		}
		return "mp4", "video/mp4"
	}
	if len(data) >= 44 && binary.LittleEndian.Uint32(data[0:4]) == 1 && bytes.Equal(data[40:44], []byte(" EMF")) {
		return "emf", "image/x-emf"
	}
	if (len(data) >= 22 && binary.LittleEndian.Uint32(data[0:4]) == 0x9AC6CDD7) ||
		(len(data) >= 18 && (binary.LittleEndian.Uint16(data[0:2]) == 1 || binary.LittleEndian.Uint16(data[0:2]) == 2) &&
			binary.LittleEndian.Uint16(data[2:4]) == 9 &&
			(binary.LittleEndian.Uint16(data[4:6]) == 0x0100 || binary.LittleEndian.Uint16(data[4:6]) == 0x0300)) {
		return "wmf", "image/x-wmf"
	}
	if len(data) >= 16 && bytes.Equal(data[:16], asfHeaderGUID[:]) {
		if fb == "wma" {
			return "wma", "audio/x-ms-wma"
		}
		if fb == "wmv" {
			return "wmv", "video/x-ms-wmv"
		}
		scanLen := len(data)
		if scanLen > 4096 {
			scanLen = 4096
		}
		if bytes.Contains(data[:scanLen], asfVideoStreamGUID[:]) {
			return "wmv", "video/x-ms-wmv"
		}
		return "wma", "audio/x-ms-wma"
	}
	if len(data) >= 4 && bytes.Equal(data[:4], []byte("OggS")) {
		return "ogg", "audio/ogg"
	}
	if len(data) >= 3 && bytes.Equal(data[:3], []byte("ID3")) {
		return "mp3", "audio/mpeg"
	}
	if len(data) >= 2 && data[0] == 0xFF && (data[1]&0xE0) == 0xE0 && (data[1]&0x18) != 0x08 && (data[1]&0x06) != 0x00 {
		return "mp3", "audio/mpeg"
	}
	trimmed := bytes.TrimPrefix(data, []byte{0xEF, 0xBB, 0xBF})
	trimmed = bytes.TrimSpace(trimmed)
	if len(trimmed) >= 4 && trimmed[0] == '<' {
		head := trimmed
		if len(head) > 1024 {
			head = head[:1024]
		}
		low := bytes.ToLower(head)
		if bytes.HasPrefix(low, []byte("<svg")) || bytes.Contains(low, []byte("<svg")) {
			return "svg", "image/svg+xml"
		}
	}
	if fb != "" {
		if m := mediaMIMETypeByExt(fb); m != "" {
			return fb, m
		}
		return fb, "application/octet-stream"
	}
	return "bin", "application/octet-stream"
}

// formatFromContentType 根据OOXML内容类型识别文档格式
// 入参: ct 部件MIME内容类型
// 返回: string 文档格式标识（docx/xlsx/pptx），无法识别返回空串
func formatFromContentType(ct string) string {
	low := strings.ToLower(ct)
	switch {
	case strings.Contains(low, "wordprocessingml.document.main"),
		strings.Contains(low, "wordprocessingml.template.main"),
		strings.Contains(low, "ms-word.document.macroenabled.main"),
		strings.Contains(low, "ms-word.template.macroenabledtemplate.main"):
		return "docx"
	case strings.Contains(low, "spreadsheetml.sheet.main"),
		strings.Contains(low, "spreadsheetml.template.main"),
		strings.Contains(low, "ms-excel.sheet.macroenabled.main"),
		strings.Contains(low, "ms-excel.template.macroenabled.main"):
		return "xlsx"
	case strings.Contains(low, "presentationml.presentation.main"),
		strings.Contains(low, "presentationml.template.main"),
		strings.Contains(low, "presentationml.slideshow.main"),
		strings.Contains(low, "ms-powerpoint.presentation.macroenabled.main"),
		strings.Contains(low, "ms-powerpoint.template.macroenabled.main"),
		strings.Contains(low, "ms-powerpoint.slideshow.macroenabled.main"):
		return "pptx"
	}
	return ""
}

// emuToPt 将EMU单位转换为PostScript磅值
// 入参: emu EMU长度值
// 返回: float64 对应的磅值
func emuToPt(emu float64) float64 {
	return emu / emuPerPt
}

// ptToEMU 将PostScript磅值四舍五入转换为DrawingML整数EMU单位
// 入参: pt 磅值长度
// 返回: int64 对应的整数EMU值
func ptToEMU(pt float64) int64 {
	return int64(math.Round(pt * emuPerPt))
}

// formatHexRGB 将gfxgo.Color格式化为6位大写十六进制RRGGBB字符串
// 入参: c RGBA颜色值
// 返回: string 6位大写十六进制RGB字符串
func formatHexRGB(c gfxgo.Color) string {
	r := uint8(math.Round(clamp01(float64(c.R)) * 255.0))
	g := uint8(math.Round(clamp01(float64(c.G)) * 255.0))
	b := uint8(math.Round(clamp01(float64(c.B)) * 255.0))
	const hexDigits = "0123456789ABCDEF"
	var out [6]byte
	out[0] = hexDigits[r>>4]
	out[1] = hexDigits[r&0x0F]
	out[2] = hexDigits[g>>4]
	out[3] = hexDigits[g&0x0F]
	out[4] = hexDigits[b>>4]
	out[5] = hexDigits[b&0x0F]
	return string(out[:])
}

// normalizeImageExtAndCT 基于魔数与回退扩展名规范化图像扩展名与MIME内容类型，默认回退png
// 入参: data 图像原始字节切片, fallbackExt 回退扩展名
// 返回: string 规范图像扩展名, string MIME内容类型
func normalizeImageExtAndCT(data []byte, fallbackExt string) (ext string, contentType string) {
	ext, contentType = detectMediaExtAndMIME(data, fallbackExt)
	if ext == "jpg" {
		ext = "jpeg"
	} else if ext == "tif" {
		ext = "tiff"
	}
	if ext == "" || ext == "bin" || contentType == "" || contentType == "application/octet-stream" {
		return "png", "image/png"
	}
	return ext, contentType
}

// twipsToPt 将Twips单位转换为PostScript磅值
// 入参: twips Twips长度值
// 返回: float64 对应的磅值
func twipsToPt(twips float64) float64 {
	return twips / twipsPerPt
}

// halfPtToPt 将半磅单位转换为PostScript磅值
// 入参: hp 半磅值
// 返回: float64 对应的磅值
func halfPtToPt(hp float64) float64 {
	return hp / halfPtPerPt
}

// parseIntBytes 从字节切片快速解析十进制有符号整数
// 入参: b 十进制整数字节切片
// 返回: int64 解析后的整数值, bool 是否解析成功
func parseIntBytes(b []byte) (int64, bool) {
	b = bytes.TrimSpace(b)
	if len(b) == 0 {
		return 0, false
	}
	v, err := strconv.ParseInt(string(b), 10, 64)
	return v, err == nil
}

// parseFloatBytes 从字节切片快速解析浮点数
// 入参: b 浮点数字节切片
// 返回: float64 解析后的浮点数值, bool 是否解析成功
func parseFloatBytes(b []byte) (float64, bool) {
	b = bytes.TrimSpace(b)
	if len(b) == 0 {
		return 0, false
	}
	v, err := strconv.ParseFloat(string(b), 64)
	return v, err == nil
}

// upsertOPCRel 按ID更新或追加OPC关系条目
// 入参: rels 现有关系列表, rel 待插入或更新的关系条目
// 返回: []opcRel 更新后的关系列表
func upsertOPCRel(rels []opcRel, rel opcRel) []opcRel {
	if rel.ID != "" {
		for i := range rels {
			if rels[i].ID == rel.ID {
				rels[i] = rel
				return rels
			}
		}
	}
	return append(rels, rel)
}

// checkOPCXMLWellFormed 使用标准库严格XML解码器校验字节流是否为良构XML文档
// 入参: data 待校验XML原始字节切片
// 返回: error 语法或空文档错误
func checkOPCXMLWellFormed(data []byte) error {
	trimmed := bytes.TrimPrefix(data, []byte{0xEF, 0xBB, 0xBF})
	if len(bytes.TrimSpace(trimmed)) == 0 {
		return fmt.Errorf("%w: empty xml part", ErrUnsupportedFormat)
	}
	dec := xml.NewDecoder(bytes.NewReader(trimmed))
	dec.Strict = true
	hasRoot := false
	for {
		tok, err := dec.Token()
		if errors.Is(err, io.EOF) {
			break
		}
		if err != nil {
			return fmt.Errorf("%w: malformed xml: %v", ErrUnsupportedFormat, err)
		}
		if _, ok := tok.(xml.StartElement); ok {
			hasRoot = true
		}
	}
	if !hasRoot {
		return fmt.Errorf("%w: missing xml root element", ErrUnsupportedFormat)
	}
	return nil
}

// opcSourcePartFromRelsPath 从.rels关系部件路径反推对应的源部件路径（包根关系返回空串）
// 入参: relsPath 关系部件路径
// 返回: string 源部件路径, bool 是否为合法关系部件路径
func opcSourcePartFromRelsPath(relsPath string) (string, bool) {
	cleaned := cleanOPCPartPath(relsPath)
	low := strings.ToLower(cleaned)
	if !strings.HasSuffix(low, ".rels") {
		return "", false
	}
	if low == "_rels/.rels" {
		return "", true
	}
	withoutSuffix := cleaned[:len(cleaned)-len(".rels")]
	if idx := strings.LastIndex(strings.ToLower(withoutSuffix), "/_rels/"); idx >= 0 {
		return cleanOPCPartPath(withoutSuffix[:idx+1] + withoutSuffix[idx+len("/_rels/"):]), true
	}
	if strings.HasPrefix(strings.ToLower(withoutSuffix), "_rels/") {
		return cleanOPCPartPath(withoutSuffix[len("_rels/"):]), true
	}
	return "", false
}

// opcRelRelativePath 计算从源部件目录指向目标部件的OPC相对路径
// 入参: sourcePart 源部件路径（空串表示包根）, targetPart 目标部件路径
// 返回: string 相对目标路径
func opcRelRelativePath(sourcePart, targetPart string) string {
	src := cleanOPCPartPath(sourcePart)
	dst := cleanOPCPartPath(targetPart)
	if src == "" {
		return dst
	}
	srcDir := path.Dir(src)
	if srcDir == "." || srcDir == "/" {
		return dst
	}
	srcSegs := strings.Split(srcDir, "/")
	dstSegs := strings.Split(dst, "/")
	common := 0
	for common < len(srcSegs) && common < len(dstSegs)-1 && strings.EqualFold(srcSegs[common], dstSegs[common]) {
		common++
	}
	parts := make([]string, 0, len(srcSegs)-common+len(dstSegs)-common)
	for i := common; i < len(srcSegs); i++ {
		parts = append(parts, "..")
	}
	parts = append(parts, dstSegs[common:]...)
	return strings.Join(parts, "/")
}

// generateOPCItemUUID 生成符合ECMA-376 ds:itemID格式的大写花括号随机GUID
// 返回: string 形如{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}的唯一标识
func generateOPCItemUUID() string {
	var b [16]byte
	_, _ = rand.Read(b[:])
	b[6] = (b[6] & 0x0F) | 0x40
	b[8] = (b[8] & 0x3F) | 0x80
	return fmt.Sprintf("{%08X-%04X-%04X-%04X-%012X}",
		binary.BigEndian.Uint32(b[0:4]),
		binary.BigEndian.Uint16(b[4:6]),
		binary.BigEndian.Uint16(b[6:8]),
		binary.BigEndian.Uint16(b[8:10]),
		b[10:16],
	)
}

// parseCustomXMLProps 解析customXml/itemProps*.xml中的ds:itemID与全部ds:schemaRef/@ds:uri
// 入参: data itemProps*.xml原始字节切片
// 返回: string 数据存储项ID, []string 关联Schema URI列表
func parseCustomXMLProps(data []byte) (string, []string) {
	if len(data) == 0 {
		return "", nil
	}
	sc := newXMLScanner(data)
	var itemID string
	var uris []string
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.isLocal("datastoreItem") {
			if id, ok := sc.attrByLocal("itemID"); ok {
				itemID = decodeXMLText(id)
			}
		} else if sc.isLocal("schemaRef") {
			if u, ok := sc.attrByLocal("uri"); ok {
				val := decodeXMLText(u)
				if val != "" {
					uris = append(uris, val)
				}
			}
		}
	}
	return itemID, uris
}

// buildCustomXMLProps 生成标准customXml/itemProps*.xml字节切片
// 入参: itemID 数据存储项GUID, schemaURIs 关联Schema URI列表
// 返回: []byte 序列化后的itemProps XML字节切片
func buildCustomXMLProps(itemID string, schemaURIs []string) []byte {
	id := strings.TrimSpace(itemID)
	if id == "" {
		id = generateOPCItemUUID()
	}
	buf := make([]byte, 0, 256+len(schemaURIs)*64)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="no"?>`...)
	buf = append(buf, `<ds:datastoreItem ds:itemID="`...)
	buf = appendXMLEscaped(buf, id)
	buf = append(buf, `" xmlns:ds="http://schemas.openxmlformats.org/officeDocument/2006/customXml">`...)
	if len(schemaURIs) > 0 {
		buf = append(buf, `<ds:schemaRefs>`...)
		for _, u := range schemaURIs {
			if u == "" {
				continue
			}
			buf = append(buf, `<ds:schemaRef ds:uri="`...)
			buf = appendXMLEscaped(buf, u)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</ds:schemaRefs>`...)
	} else {
		buf = append(buf, `<ds:schemaRefs/>`...)
	}
	buf = append(buf, `</ds:datastoreItem>`...)
	return buf
}

// isCustomXMLItemPath 判断OPC部件路径是否为customXml/item*.xml数据部件（排除itemProps与关系文件）
// 入参: part 部件路径
// 返回: bool 是否为自定义XML数据部件
func isCustomXMLItemPath(part string) bool {
	low := normalizeOPCPartName(part)
	if !strings.HasPrefix(low, "customxml/") || !strings.HasSuffix(low, ".xml") {
		return false
	}
	base := path.Base(low)
	if strings.HasPrefix(base, "itemprops") {
		return false
	}
	return strings.HasPrefix(base, "item")
}

// nextAvailableRelID 在已有关系列表中分配首个未使用的rIdN标识
// 入参: rels 已有关系列表
// 返回: string 新分配的唯一关系ID
func nextAvailableRelID(rels []opcRel) string {
	used := make(map[string]bool, len(rels))
	for _, r := range rels {
		if r.ID != "" {
			used[r.ID] = true
		}
	}
	for i := 1; ; i++ {
		id := "rId" + strconv.Itoa(i)
		if !used[id] {
			return id
		}
	}
}

// allocCustomXMLPaths 为待写入的CustomXMLPart分配不与已有部件冲突的item与itemProps路径
// 入参: cp 待写入自定义XML部件, exists 判断归一化路径是否已占用的回调
// 返回: string 分配后的item部件路径, string 分配后的itemProps部件路径
func allocCustomXMLPaths(cp CustomXMLPart, exists func(string) bool) (string, string) {
	itemPath := cleanOPCPartPath(cp.Path)
	propsPath := cleanOPCPartPath(cp.ItemPropsPath)
	itemNum := 0
	if itemPath == "" || exists(strings.ToLower(itemPath)) {
		for n := 1; ; n++ {
			candItem := "customXml/item" + strconv.Itoa(n) + ".xml"
			candProps := "customXml/itemProps" + strconv.Itoa(n) + ".xml"
			if !exists(strings.ToLower(candItem)) && !exists(strings.ToLower(candProps)) {
				itemPath = candItem
				itemNum = n
				break
			}
		}
	} else {
		base := path.Base(strings.ToLower(itemPath))
		if strings.HasPrefix(base, "item") && strings.HasSuffix(base, ".xml") {
			if n, err := strconv.Atoi(base[len("item") : len(base)-len(".xml")]); err == nil && n > 0 {
				itemNum = n
			}
		}
	}
	if propsPath == "" || exists(strings.ToLower(propsPath)) {
		if itemNum > 0 {
			cand := "customXml/itemProps" + strconv.Itoa(itemNum) + ".xml"
			if !exists(strings.ToLower(cand)) {
				propsPath = cand
			}
		}
		if propsPath == "" || exists(strings.ToLower(propsPath)) {
			for n := 1; ; n++ {
				cand := "customXml/itemProps" + strconv.Itoa(n) + ".xml"
				if !exists(strings.ToLower(cand)) {
					propsPath = cand
					break
				}
			}
		}
	}
	return itemPath, propsPath
}

// findMainDocumentPartFromRootRels 从根关系列表中查找主办公文档部件路径
// 入参: rootRels 包级根关系列表
// 返回: string 主文档部件路径，未找到返回空串
func findMainDocumentPartFromRootRels(rootRels []opcRel) string {
	for _, r := range rootRels {
		if matchRelType(r.Type, relTypeOfficeDocument) && !strings.EqualFold(r.TargetMode, "External") {
			if cleaned := cleanOPCPartPath(r.Target); cleaned != "" {
				return cleaned
			}
		}
	}
	return ""
}

// normalizeC14NLineEndingsBytes 按XML 1.0第2.11节在实体解码前将字面CRLF与独立CR规范化为LF
// 入参: raw 原始XML字节切片
// 返回: []byte 换行规范化后的字节切片
func normalizeC14NLineEndingsBytes(raw []byte) []byte {
	if bytes.IndexByte(raw, '\r') < 0 {
		return raw
	}
	out := make([]byte, 0, len(raw))
	for i := 0; i < len(raw); i++ {
		if raw[i] == '\r' {
			if i+1 < len(raw) && raw[i+1] == '\n' {
				i++
			}
			out = append(out, '\n')
			continue
		}
		out = append(out, raw[i])
	}
	return out
}

// normalizeC14NAttrBytes 按XML 1.0第2.11节与第3.3.3节在实体解码前将属性字面换行与制表符规范化为空格
// 入参: raw 属性值原始字节切片
// 返回: []byte 空白规范化后的字节切片
func normalizeC14NAttrBytes(raw []byte) []byte {
	needsNorm := false
	for i := 0; i < len(raw); i++ {
		if raw[i] == '\r' || raw[i] == '\n' || raw[i] == '\t' {
			needsNorm = true
			break
		}
	}
	if !needsNorm {
		return raw
	}
	out := make([]byte, 0, len(raw))
	for i := 0; i < len(raw); i++ {
		switch raw[i] {
		case '\r':
			if i+1 < len(raw) && raw[i+1] == '\n' {
				i++
			}
			out = append(out, ' ')
		case '\n', '\t':
			out = append(out, ' ')
		default:
			out = append(out, raw[i])
		}
	}
	return out
}

// parseC14NTree 使用零反射xmlScanner解析XML字节为用于C14N规范化的完整节点树（含PI与根元素外注释）
// 入参: data XML原始字节切片
// 返回: *c14nNode 根元素节点, error 解析错误
func parseC14NTree(data []byte) (*c14nNode, error) {
	sc := newXMLScanner(data)
	sc.emitComments = true
	sc.emitPI = true
	var root *c14nNode
	var prolog []*c14nNode
	var stack []*c14nNode
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			node := &c14nNode{
				rawName: string(sc.rawName),
				prefix:  string(xmlPrefixBytes(sc.rawName)),
				local:   string(sc.local),
				nsURI:   sc.namespaceURI(),
			}
			for i := range sc.attrs {
				an := sc.attrs[i].name
				val := decodeXMLText(normalizeC14NAttrBytes(sc.attrs[i].value))
				if len(an) == 5 && string(an) == "xmlns" {
					node.nsDecls = append(node.nsDecls, c14nNS{prefix: "", uri: val})
					continue
				}
				if len(an) > 6 && string(an[:6]) == "xmlns:" {
					node.nsDecls = append(node.nsDecls, c14nNS{prefix: string(an[6:]), uri: val})
					continue
				}
				pfx := xmlPrefixBytes(an)
				attrNS := ""
				if len(pfx) > 0 {
					attrNS = sc.resolvePrefixBytes(pfx)
				}
				node.attrs = append(node.attrs, c14nAttr{
					rawName: string(an),
					prefix:  string(pfx),
					local:   string(xmlLocalNameBytes(an)),
					nsURI:   attrNS,
					value:   val,
				})
			}
			if len(stack) == 0 {
				root = node
				if len(prolog) > 0 {
					root.prolog = prolog
					prolog = nil
				}
			} else {
				parent := stack[len(stack)-1]
				parent.children = append(parent.children, node)
			}
			if sc.kind == xmlStart {
				stack = append(stack, node)
			}
		case xmlEnd:
			if len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
		case xmlText:
			if len(stack) > 0 {
				norm := normalizeC14NLineEndingsBytes(sc.text)
				var txt string
				if sc.inCDATA {
					txt = string(norm)
				} else {
					txt = decodeXMLText(norm)
				}
				parent := stack[len(stack)-1]
				parent.children = append(parent.children, &c14nNode{isText: true, text: txt})
			}
		case xmlComment:
			txt := string(normalizeC14NLineEndingsBytes(sc.text))
			cn := &c14nNode{isComment: true, text: txt}
			if len(stack) > 0 {
				parent := stack[len(stack)-1]
				parent.children = append(parent.children, cn)
			} else if root == nil {
				prolog = append(prolog, cn)
			} else {
				root.epilog = append(root.epilog, cn)
			}
		case xmlPI:
			txt := string(normalizeC14NLineEndingsBytes(sc.text))
			pn := &c14nNode{isPI: true, rawName: string(sc.rawName), text: txt}
			if len(stack) > 0 {
				parent := stack[len(stack)-1]
				parent.children = append(parent.children, pn)
			} else if root == nil {
				prolog = append(prolog, pn)
			} else {
				root.epilog = append(root.epilog, pn)
			}
		}
	}
	if root == nil {
		return nil, fmt.Errorf("%w: empty xml document", ErrUnsupportedFormat)
	}
	return root, nil
}

// cloneNSMap 复制命名空间前缀到URI映射表
// 入参: src 源映射表
// 返回: map[string]string 复制后的映射表
func cloneNSMap(src map[string]string) map[string]string {
	dst := make(map[string]string, len(src)+4)
	for k, v := range src {
		dst[k] = v
	}
	return dst
}

// cloneC14NContext 复制文档子集祖先继承上下文
// 入参: src 源祖先上下文
// 返回: *c14nContext 复制后的祖先上下文
func cloneC14NContext(src *c14nContext) *c14nContext {
	if src == nil {
		return nil
	}
	dst := &c14nContext{
		ns: cloneNSMap(src.ns),
	}
	if len(src.xmlAttrs) > 0 {
		dst.xmlAttrs = append([]c14nAttr(nil), src.xmlAttrs...)
	}
	if len(src.xmlBases) > 0 {
		dst.xmlBases = append([]string(nil), src.xmlBases...)
	}
	return dst
}

// extendC14NContext 将当前祖先元素的命名空间声明与xml:*属性合入继承上下文供后代子集使用
// 入参: parent 外层祖先继承上下文, node 当前被省略的祖先元素节点
// 返回: *c14nContext 更新后的祖先继承上下文
func extendC14NContext(parent *c14nContext, node *c14nNode) *c14nContext {
	ctx := &c14nContext{}
	if parent != nil {
		ctx.ns = cloneNSMap(parent.ns)
		if len(parent.xmlAttrs) > 0 {
			ctx.xmlAttrs = append([]c14nAttr(nil), parent.xmlAttrs...)
		}
		if len(parent.xmlBases) > 0 {
			ctx.xmlBases = append([]string(nil), parent.xmlBases...)
		}
	} else {
		ctx.ns = make(map[string]string, len(node.nsDecls)+4)
	}
	for _, ns := range node.nsDecls {
		if ns.prefix == "xml" && ns.uri == xmlNSURI {
			continue
		}
		ctx.ns[ns.prefix] = ns.uri
	}
	for _, a := range node.attrs {
		if a.nsURI != xmlNSURI && a.prefix != "xml" {
			continue
		}
		if a.local == "base" {
			ctx.xmlBases = append(ctx.xmlBases, a.value)
			continue
		}
		updated := false
		for i := range ctx.xmlAttrs {
			if ctx.xmlAttrs[i].local == a.local {
				ctx.xmlAttrs[i] = a
				updated = true
				break
			}
		}
		if !updated {
			ctx.xmlAttrs = append(ctx.xmlAttrs, a)
		}
	}
	return ctx
}

// findC14NDirectChildByLocal 在指定父节点的直接子元素中查找首个指定本地名节点并返回父级继承上下文
// 入参: parent 父节点, local 目标本地名
// 返回: *c14nNode 命中的直接子元素节点, *c14nContext 父级继承上下文
func findC14NDirectChildByLocal(parent *c14nNode, local string) (*c14nNode, *c14nContext) {
	if parent == nil || parent.isText || parent.isComment || parent.isPI {
		return nil, nil
	}
	ctx := extendC14NContext(nil, parent)
	for _, ch := range parent.children {
		if ch != nil && !ch.isText && !ch.isComment && !ch.isPI && ch.local == local {
			return ch, ctx
		}
	}
	return nil, nil
}

// findC14NNodeByID 在C14N树中按Id/ID/id属性查找元素节点并避免进入嵌套Signature子树
// 入参: node 当前节点, inherited 祖先继承上下文, id 目标元素ID
// 返回: *c14nNode 命中的元素节点, *c14nContext 祖先继承上下文
func findC14NNodeByID(node *c14nNode, inherited *c14nContext, id string) (*c14nNode, *c14nContext) {
	if node == nil || node.isText || node.isComment || node.isPI {
		return nil, nil
	}
	for _, a := range node.attrs {
		if (a.local == "Id" || a.local == "ID" || a.local == "id") && a.value == id {
			return node, cloneC14NContext(inherited)
		}
	}
	if inherited != nil && node.local == "Signature" {
		return nil, nil
	}
	cur := extendC14NContext(inherited, node)
	for _, ch := range node.children {
		if found, ins := findC14NNodeByID(ch, cur, id); found != nil {
			return found, ins
		}
	}
	return nil, nil
}

// cloneC14NNodeSkippingSignature 深拷贝C14N节点树并移除目标嵌入式Signature子树以实现Enveloped Signature转换
// 入参: n 源节点, skipSig 需精确剔除的当前签名节点指针（nil时剔除全部XML-DSig Signature节点）
// 返回: *c14nNode 剥离Signature后的新节点树
func cloneC14NNodeSkippingSignature(n, skipSig *c14nNode) *c14nNode {
	if n == nil {
		return nil
	}
	if skipSig != nil && n == skipSig {
		return nil
	}
	if !n.isText && !n.isComment && !n.isPI && n.local == "Signature" && (skipSig == nil && (n.nsURI == "" || n.nsURI == xmlDSigNS)) {
		return nil
	}
	cp := &c14nNode{
		isText:    n.isText,
		isComment: n.isComment,
		isPI:      n.isPI,
		rawName:   n.rawName,
		prefix:    n.prefix,
		local:     n.local,
		nsURI:     n.nsURI,
		text:      n.text,
	}
	if len(n.attrs) > 0 {
		cp.attrs = append([]c14nAttr(nil), n.attrs...)
	}
	if len(n.nsDecls) > 0 {
		cp.nsDecls = append([]c14nNS(nil), n.nsDecls...)
	}
	if len(n.prolog) > 0 {
		cp.prolog = make([]*c14nNode, 0, len(n.prolog))
		for _, pn := range n.prolog {
			if cpn := cloneC14NNodeSkippingSignature(pn, skipSig); cpn != nil {
				cp.prolog = append(cp.prolog, cpn)
			}
		}
	}
	if len(n.epilog) > 0 {
		cp.epilog = make([]*c14nNode, 0, len(n.epilog))
		for _, en := range n.epilog {
			if cen := cloneC14NNodeSkippingSignature(en, skipSig); cen != nil {
				cp.epilog = append(cp.epilog, cen)
			}
		}
	}
	if len(n.children) > 0 {
		cp.children = make([]*c14nNode, 0, len(n.children))
		for _, ch := range n.children {
			if cch := cloneC14NNodeSkippingSignature(ch, skipSig); cch != nil {
				cp.children = append(cp.children, cch)
			}
		}
	}
	return cp
}

// xmlDSigC14NAlgorithm 严格校验W3C XML-C14N 1.0/1.1与Exclusive C14N算法URI
// 入参: algURI C14N算法URI
// 返回: c14nSpec 规范化模式配置, bool 算法是否受支持
func xmlDSigC14NAlgorithm(algURI string) (c14nSpec, bool) {
	switch strings.TrimSpace(algURI) {
	case "http://www.w3.org/TR/2001/REC-xml-c14n-20010315":
		return c14nSpec{}, true
	case "http://www.w3.org/TR/2001/REC-xml-c14n-20010315#WithComments":
		return c14nSpec{withComments: true}, true
	case "http://www.w3.org/2006/12/xml-c14n11":
		return c14nSpec{v11: true}, true
	case "http://www.w3.org/2006/12/xml-c14n11#WithComments":
		return c14nSpec{v11: true, withComments: true}, true
	case "http://www.w3.org/2001/10/xml-exc-c14n#":
		return c14nSpec{exclusive: true}, true
	case "http://www.w3.org/2001/10/xml-exc-c14n#WithComments":
		return c14nSpec{exclusive: true, withComments: true}, true
	default:
		return c14nSpec{}, false
	}
}

// c14nSplitURI 按RFC 3986第3节拆解URI组件、忽略片段分量且不做字符重编码
// 入参: raw URI字符串
// 返回: c14nURI 拆解后的URI组件结构
func c14nSplitURI(raw string) c14nURI {
	var u c14nURI
	s := raw
	if idx := strings.IndexByte(s, '#'); idx >= 0 {
		s = s[:idx]
	}
	if idx := strings.IndexByte(s, '?'); idx >= 0 {
		u.hasQuery = true
		u.query = s[idx+1:]
		s = s[:idx]
	}
	if len(s) > 0 && ((s[0] >= 'a' && s[0] <= 'z') || (s[0] >= 'A' && s[0] <= 'Z')) {
		for i := 1; i < len(s); i++ {
			c := s[i]
			if c == ':' {
				u.hasScheme = true
				u.scheme = s[:i]
				s = s[i+1:]
				break
			}
			if !((c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') || c == '+' || c == '-' || c == '.') {
				break
			}
		}
	}
	if strings.HasPrefix(s, "//") {
		u.hasAuth = true
		rest := s[2:]
		if slash := strings.IndexByte(rest, '/'); slash >= 0 {
			u.authority = rest[:slash]
			u.path = rest[slash:]
		} else {
			u.authority = rest
		}
		return u
	}
	u.path = s
	return u
}

// c14nFormatURI 按RFC 3986第5.3节重组URI组件为规范字符串（不含片段分量）
// 入参: u URI组件结构
// 返回: string 重组后的URI字符串
func c14nFormatURI(u c14nURI) string {
	var sb strings.Builder
	if u.hasScheme {
		sb.WriteString(u.scheme)
		sb.WriteByte(':')
	}
	if u.hasAuth {
		sb.WriteString("//")
		sb.WriteString(u.authority)
	}
	sb.WriteString(u.path)
	if u.hasQuery {
		sb.WriteByte('?')
		sb.WriteString(u.query)
	}
	return sb.String()
}

// c14n11RemoveDotSegments 严格按RFC 3986第5.2.4节与W3C Canonical XML 1.1附录A规则化简路径点段（不预先折叠连续斜杠并保留相对上级路径）
// 入参: rawPath 原始URI路径
// 返回: string 规范化后的URI路径
func c14n11RemoveDotSegments(rawPath string) string {
	if rawPath == "" {
		return ""
	}
	abs := strings.HasPrefix(rawPath, "/")
	in := rawPath
	out := ""
	for len(in) > 0 {
		switch {
		case strings.HasPrefix(in, "./"):
			in = in[2:]
		case strings.HasPrefix(in, "../"):
			if !abs {
				out += "../"
			}
			in = in[3:]
		case strings.HasPrefix(in, "/./"):
			in = in[2:]
		case in == "/.":
			in = "/"
		case strings.HasPrefix(in, "/../"):
			if out == "" {
				if !abs {
					out = ".."
				}
				in = in[3:]
			} else if out == ".." || strings.HasSuffix(out, "/..") {
				out += "/.."
				in = in[3:]
			} else if lastSlash := strings.LastIndexByte(out, '/'); lastSlash >= 0 {
				out = out[:lastSlash]
				in = in[3:]
			} else {
				out = ""
				in = in[4:]
			}
		case in == "/..":
			if out == "" {
				if abs {
					in = "/"
				} else {
					out = ".."
					in = ""
				}
			} else if out == ".." || strings.HasSuffix(out, "/..") {
				out += "/.."
				in = ""
			} else if lastSlash := strings.LastIndexByte(out, '/'); lastSlash >= 0 {
				out = out[:lastSlash]
				in = "/"
			} else {
				out = ""
				in = ""
			}
		case in == ".":
			in = ""
		case in == "..":
			if !abs {
				out += ".."
			}
			in = ""
		default:
			start := 0
			if in[0] == '/' {
				start = 1
			}
			if idx := strings.IndexByte(in[start:], '/'); idx >= 0 {
				segEnd := start + idx
				out += in[:segEnd]
				in = in[segEnd:]
			} else {
				out += in
				in = ""
			}
		}
	}
	if !abs && (out == ".." || strings.HasSuffix(out, "/..")) {
		out += "/"
	}
	return out
}

// c14n11JoinURI 按W3C Canonical XML 1.1第2.4节修改后的RFC 3986第5.2.2节规则合并基准与相对URI引用
// 入参: baseStr 祖先基准URI字符串, relStr 子级相对或绝对URI字符串
// 返回: string 合并并完成点段化简后的URI字符串
func c14n11JoinURI(baseStr, relStr string) string {
	b := c14nSplitURI(baseStr)
	if b.path == ".." || strings.HasSuffix(b.path, "/..") {
		b.path += "/"
	}
	r := c14nSplitURI(relStr)
	var t c14nURI
	if r.hasScheme {
		t = r
		t.path = c14n11RemoveDotSegments(r.path)
		return c14nFormatURI(t)
	}
	t.scheme = b.scheme
	t.hasScheme = b.hasScheme
	if r.hasAuth {
		t.authority = r.authority
		t.hasAuth = true
		t.path = c14n11RemoveDotSegments(r.path)
		t.query = r.query
		t.hasQuery = r.hasQuery
	} else {
		t.authority = b.authority
		t.hasAuth = b.hasAuth
		if r.path == "" {
			t.path = c14n11RemoveDotSegments(b.path)
			if r.hasQuery {
				t.query = r.query
				t.hasQuery = true
			} else {
				t.query = b.query
				t.hasQuery = b.hasQuery
			}
		} else {
			if strings.HasPrefix(r.path, "/") {
				t.path = c14n11RemoveDotSegments(r.path)
			} else {
				var merged string
				if b.hasAuth && b.path == "" {
					merged = "/" + r.path
				} else if idx := strings.LastIndexByte(b.path, '/'); idx >= 0 {
					merged = b.path[:idx+1] + r.path
				} else {
					merged = r.path
				}
				t.path = c14n11RemoveDotSegments(merged)
			}
			t.query = r.query
			t.hasQuery = r.hasQuery
		}
	}
	return c14nFormatURI(t)
}

// applyC14NInheritedXMLAttrs 按W3C C14N 1.0/1.1第2.4节对子集根节点应用祖先xml:*属性继承与xml:base路径合并
// 入参: attrs 当前节点属性副本切片, inherited 被省略祖先上下文, v11 是否按C14N 1.1规则处理
// 返回: []c14nAttr 应用祖先xml:*继承与修正后的属性切片
func applyC14NInheritedXMLAttrs(attrs []c14nAttr, inherited *c14nContext, v11 bool) []c14nAttr {
	if inherited == nil {
		return attrs
	}
	present := make(map[string]int, len(attrs))
	for i, a := range attrs {
		if a.nsURI == xmlNSURI || a.prefix == "xml" {
			present[a.local] = i
		}
	}
	for _, xa := range inherited.xmlAttrs {
		if v11 && xa.local != "lang" && xa.local != "space" {
			continue
		}
		if _, exists := present[xa.local]; !exists {
			present[xa.local] = len(attrs)
			attrs = append(attrs, xa)
		}
	}
	if len(inherited.xmlBases) == 0 {
		return attrs
	}
	baseIdx, hasOwnBase := present["base"]
	if !v11 {
		if !hasOwnBase {
			attrs = append(attrs, c14nAttr{
				rawName: "xml:base",
				prefix:  "xml",
				local:   "base",
				nsURI:   xmlNSURI,
				value:   inherited.xmlBases[len(inherited.xmlBases)-1],
			})
		}
		return attrs
	}
	merged := c14n11JoinURI(inherited.xmlBases[0], "")
	for i := 1; i < len(inherited.xmlBases); i++ {
		merged = c14n11JoinURI(merged, inherited.xmlBases[i])
	}
	if hasOwnBase {
		merged = c14n11JoinURI(merged, attrs[baseIdx].value)
		if merged == "" {
			return append(attrs[:baseIdx], attrs[baseIdx+1:]...)
		}
		attrs[baseIdx].value = merged
		return attrs
	}
	if merged != "" {
		attrs = append(attrs, c14nAttr{
			rawName: "xml:base",
			prefix:  "xml",
			local:   "base",
			nsURI:   xmlNSURI,
			value:   merged,
		})
	}
	return attrs
}

// appendC14NAttrEscaped 按W3C XML-C14N规则转义属性值并追加至缓冲
// 入参: dst 目标字节缓冲, s 属性值字符串
// 返回: []byte 追加后的字节缓冲
func appendC14NAttrEscaped(dst []byte, s string) []byte {
	for i := 0; i < len(s); i++ {
		switch s[i] {
		case '&':
			dst = append(dst, "&amp;"...)
		case '<':
			dst = append(dst, "&lt;"...)
		case '"':
			dst = append(dst, "&quot;"...)
		case '\t':
			dst = append(dst, "&#x9;"...)
		case '\n':
			dst = append(dst, "&#xA;"...)
		case '\r':
			dst = append(dst, "&#xD;"...)
		default:
			dst = append(dst, s[i])
		}
	}
	return dst
}

// appendC14NTextEscaped 按W3C XML-C14N规则转义文本内容并追加至缓冲
// 入参: dst 目标字节缓冲, s 文本内容字符串
// 返回: []byte 追加后的字节缓冲
func appendC14NTextEscaped(dst []byte, s string) []byte {
	for i := 0; i < len(s); i++ {
		switch s[i] {
		case '&':
			dst = append(dst, "&amp;"...)
		case '<':
			dst = append(dst, "&lt;"...)
		case '>':
			dst = append(dst, "&gt;"...)
		case '\r':
			dst = append(dst, "&#xD;"...)
		default:
			dst = append(dst, s[i])
		}
	}
	return dst
}

// canonicalizeC14NNode 对目标节点子树执行W3C C14N 1.0/1.1或Exclusive C14N规范化序列化
// 入参: root 目标子树根节点, inherited 祖先继承上下文, spec 规范化模式配置, inclusivePrefixes Exclusive模式强制保留的前缀列表
// 返回: []byte 规范化后的UTF-8 XML字节切片
func canonicalizeC14NNode(root *c14nNode, inherited *c14nContext, spec c14nSpec, inclusivePrefixes []string) []byte {
	if root == nil {
		return nil
	}
	incSet := make(map[string]bool, len(inclusivePrefixes))
	for _, p := range inclusivePrefixes {
		if p == "#default" {
			incSet[""] = true
		} else if p != "" {
			incSet[p] = true
		}
	}
	var inheritedNS map[string]string
	if inherited != nil {
		inheritedNS = inherited.ns
	}
	buf := make([]byte, 0, 1024)
	var walk func(n *c14nNode, inScope map[string]string, rendered map[string]string, isSubRoot bool)
	walk = func(n *c14nNode, inScope map[string]string, rendered map[string]string, isSubRoot bool) {
		if n.isText {
			buf = appendC14NTextEscaped(buf, n.text)
			return
		}
		if n.isComment {
			if spec.withComments {
				buf = append(buf, "<!--"...)
				buf = append(buf, n.text...)
				buf = append(buf, "-->"...)
			}
			return
		}
		if n.isPI {
			buf = append(buf, "<?"...)
			buf = append(buf, n.rawName...)
			if n.text != "" {
				buf = append(buf, ' ')
				buf = append(buf, n.text...)
			}
			buf = append(buf, "?>"...)
			return
		}
		curScope := cloneNSMap(inScope)
		for _, d := range n.nsDecls {
			if d.prefix == "xml" && d.uri == xmlNSURI {
				continue
			}
			curScope[d.prefix] = d.uri
		}
		curRendered := cloneNSMap(rendered)
		var toEmit []c14nNS
		if spec.exclusive {
			vis := make(map[string]bool)
			vis[n.prefix] = true
			for _, a := range n.attrs {
				if a.prefix != "" && a.prefix != "xml" {
					vis[a.prefix] = true
				}
			}
			for p := range incSet {
				if _, ok := curScope[p]; ok {
					vis[p] = true
				}
			}
			for p := range vis {
				if p == "xml" {
					continue
				}
				uri := curScope[p]
				prev, hasPrev := curRendered[p]
				if p == "" {
					if uri == "" {
						if hasPrev && prev != "" {
							toEmit = append(toEmit, c14nNS{prefix: "", uri: ""})
							curRendered[""] = ""
						}
					} else if !hasPrev || prev != uri {
						toEmit = append(toEmit, c14nNS{prefix: "", uri: uri})
						curRendered[""] = uri
					}
				} else if uri != "" && (!hasPrev || prev != uri) {
					toEmit = append(toEmit, c14nNS{prefix: p, uri: uri})
					curRendered[p] = uri
				}
			}
		} else {
			if isSubRoot {
				for p, uri := range curScope {
					if p == "xml" && uri == xmlNSURI {
						continue
					}
					if uri != "" {
						toEmit = append(toEmit, c14nNS{prefix: p, uri: uri})
						curRendered[p] = uri
					}
				}
			} else {
				for _, d := range n.nsDecls {
					if d.prefix == "xml" && d.uri == xmlNSURI {
						continue
					}
					prev, hasPrev := curRendered[d.prefix]
					if d.uri == "" {
						if (d.prefix == "" || spec.v11) && hasPrev && prev != "" {
							toEmit = append(toEmit, c14nNS{prefix: d.prefix, uri: ""})
							curRendered[d.prefix] = ""
						}
					} else if !hasPrev || prev != d.uri {
						toEmit = append(toEmit, c14nNS{prefix: d.prefix, uri: d.uri})
						curRendered[d.prefix] = d.uri
					}
				}
			}
		}
		sort.Slice(toEmit, func(i, j int) bool {
			if toEmit[i].prefix == "" {
				return toEmit[j].prefix != ""
			}
			if toEmit[j].prefix == "" {
				return false
			}
			return toEmit[i].prefix < toEmit[j].prefix
		})
		attrs := make([]c14nAttr, len(n.attrs))
		copy(attrs, n.attrs)
		if isSubRoot && !spec.exclusive && inherited != nil {
			attrs = applyC14NInheritedXMLAttrs(attrs, inherited, spec.v11)
		}
		sort.Slice(attrs, func(i, j int) bool {
			if attrs[i].nsURI != attrs[j].nsURI {
				return attrs[i].nsURI < attrs[j].nsURI
			}
			return attrs[i].local < attrs[j].local
		})
		buf = append(buf, '<')
		buf = append(buf, n.rawName...)
		for _, ns := range toEmit {
			if ns.prefix == "" {
				buf = append(buf, ` xmlns="`...)
			} else {
				buf = append(buf, ` xmlns:`...)
				buf = append(buf, ns.prefix...)
				buf = append(buf, `="`...)
			}
			buf = appendC14NAttrEscaped(buf, ns.uri)
			buf = append(buf, '"')
		}
		for _, a := range attrs {
			buf = append(buf, ' ')
			buf = append(buf, a.rawName...)
			buf = append(buf, `="`...)
			buf = appendC14NAttrEscaped(buf, a.value)
			buf = append(buf, '"')
		}
		buf = append(buf, '>')
		for _, ch := range n.children {
			walk(ch, curScope, curRendered, false)
		}
		buf = append(buf, "</"...)
		buf = append(buf, n.rawName...)
		buf = append(buf, '>')
	}
	if inherited == nil && len(root.prolog) > 0 {
		for _, pn := range root.prolog {
			if pn.isPI {
				buf = append(buf, "<?"...)
				buf = append(buf, pn.rawName...)
				if pn.text != "" {
					buf = append(buf, ' ')
					buf = append(buf, pn.text...)
				}
				buf = append(buf, "?>\n"...)
			} else if pn.isComment && spec.withComments {
				buf = append(buf, "<!--"...)
				buf = append(buf, pn.text...)
				buf = append(buf, "-->\n"...)
			}
		}
	}
	walk(root, inheritedNS, map[string]string{}, true)
	if inherited == nil && len(root.epilog) > 0 {
		for _, en := range root.epilog {
			if en.isPI {
				buf = append(buf, "\n<?"...)
				buf = append(buf, en.rawName...)
				if en.text != "" {
					buf = append(buf, ' ')
					buf = append(buf, en.text...)
				}
				buf = append(buf, "?>"...)
			} else if en.isComment && spec.withComments {
				buf = append(buf, "\n<!--"...)
				buf = append(buf, en.text...)
				buf = append(buf, "-->"...)
			}
		}
	}
	return buf
}

// canonicalizeC14NBytes 对完整XML文档执行W3C C14N 1.0/1.1或Exclusive C14N规范化
// 入参: data XML原始字节切片, spec 规范化模式配置, inclusivePrefixes Exclusive模式强制保留的前缀列表
// 返回: []byte 规范化后的XML字节切片, error 解析错误
func canonicalizeC14NBytes(data []byte, spec c14nSpec, inclusivePrefixes []string) ([]byte, error) {
	root, err := parseC14NTree(data)
	if err != nil {
		return nil, err
	}
	return canonicalizeC14NNode(root, nil, spec, inclusivePrefixes), nil
}

// applyOPCRelationshipTransform 按ECMA-376 Part 2第13.2.4.24节对关系部件执行白名单过滤、补齐TargetMode与排序C14N
// 入参: relsData 原始.rels字节切片, sourceIDs 待保留关系ID集合, sourceTypes 待保留关系类型集合
// 返回: []byte 规范化后的关系XML字节切片
func applyOPCRelationshipTransform(relsData []byte, sourceIDs, sourceTypes map[string]bool) []byte {
	if len(sourceIDs) == 0 && len(sourceTypes) == 0 {
		return []byte(`<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>`)
	}
	sc := newXMLScanner(relsData)
	var kept []opcRel
	for sc.next() {
		if (sc.kind != xmlStart && sc.kind != xmlSelfClose) || !sc.isLocal("Relationship") {
			continue
		}
		r := opcRel{
			ID:         sc.attrValue("Id"),
			Type:       sc.attrValue("Type"),
			Target:     sc.attrValue("Target"),
			TargetMode: sc.attrValue("TargetMode"),
		}
		if !sourceIDs[r.ID] && !sourceTypes[r.Type] {
			continue
		}
		if r.TargetMode == "" {
			r.TargetMode = "Internal"
		}
		kept = append(kept, r)
	}
	sort.Slice(kept, func(i, j int) bool { return kept[i].ID < kept[j].ID })
	buf := make([]byte, 0, 128+len(kept)*140)
	buf = append(buf, `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">`...)
	for _, r := range kept {
		buf = append(buf, `<Relationship Id="`...)
		buf = appendC14NAttrEscaped(buf, r.ID)
		buf = append(buf, `" Target="`...)
		buf = appendC14NAttrEscaped(buf, r.Target)
		buf = append(buf, `" TargetMode="`...)
		buf = appendC14NAttrEscaped(buf, r.TargetMode)
		buf = append(buf, `" Type="`...)
		buf = appendC14NAttrEscaped(buf, r.Type)
		buf = append(buf, `"></Relationship>`...)
	}
	buf = append(buf, `</Relationships>`...)
	return buf
}

// xmlDSigHashAlgorithm 解析XML-DSig摘要算法URI为crypto.Hash、哈希构造器与显示名称
// 入参: algURI XML-DSig DigestMethod算法URI
// 返回: crypto.Hash 哈希标识, func() hash.Hash 哈希构造器, string 规范算法名, bool 是否受支持
func xmlDSigHashAlgorithm(algURI string) (crypto.Hash, func() hash.Hash, string, bool) {
	u := strings.ToLower(strings.TrimSpace(algURI))
	switch {
	case strings.HasSuffix(u, "#sha1"):
		return crypto.SHA1, sha1.New, "SHA-1", true
	case strings.HasSuffix(u, "#sha256"):
		return crypto.SHA256, sha256.New, "SHA-256", true
	case strings.HasSuffix(u, "#sha384"):
		return crypto.SHA384, sha512.New384, "SHA-384", true
	case strings.HasSuffix(u, "#sha512"):
		return crypto.SHA512, sha512.New, "SHA-512", true
	default:
		return 0, nil, algURI, false
	}
}

// xmlDSigSignatureAlgorithm 解析XML-DSig签名算法URI为算法族、哈希算法与规范名称
// 入参: algURI XML-DSig SignatureMethod算法URI
// 返回: string 算法族(rsa/rsa-pss/ecdsa), crypto.Hash 哈希标识, func() hash.Hash 哈希构造器, string 规范算法名, bool 是否受支持
func xmlDSigSignatureAlgorithm(algURI string) (string, crypto.Hash, func() hash.Hash, string, bool) {
	u := strings.ToLower(strings.TrimSpace(algURI))
	switch {
	case strings.HasSuffix(u, "#rsa-sha1"):
		return "rsa", crypto.SHA1, sha1.New, "RSA-SHA1", true
	case strings.HasSuffix(u, "#rsa-sha256"):
		return "rsa", crypto.SHA256, sha256.New, "RSA-SHA256", true
	case strings.HasSuffix(u, "#rsa-sha384"):
		return "rsa", crypto.SHA384, sha512.New384, "RSA-SHA384", true
	case strings.HasSuffix(u, "#rsa-sha512"):
		return "rsa", crypto.SHA512, sha512.New, "RSA-SHA512", true
	case strings.HasSuffix(u, "#sha1-rsa-mgf1"):
		return "rsa-pss", crypto.SHA1, sha1.New, "RSA-PSS-SHA1", true
	case strings.HasSuffix(u, "#sha256-rsa-mgf1"):
		return "rsa-pss", crypto.SHA256, sha256.New, "RSA-PSS-SHA256", true
	case strings.HasSuffix(u, "#sha384-rsa-mgf1"):
		return "rsa-pss", crypto.SHA384, sha512.New384, "RSA-PSS-SHA384", true
	case strings.HasSuffix(u, "#sha512-rsa-mgf1"):
		return "rsa-pss", crypto.SHA512, sha512.New, "RSA-PSS-SHA512", true
	case strings.HasSuffix(u, "#ecdsa-sha1"):
		return "ecdsa", crypto.SHA1, sha1.New, "ECDSA-SHA1", true
	case strings.HasSuffix(u, "#ecdsa-sha256"):
		return "ecdsa", crypto.SHA256, sha256.New, "ECDSA-SHA256", true
	case strings.HasSuffix(u, "#ecdsa-sha384"):
		return "ecdsa", crypto.SHA384, sha512.New384, "ECDSA-SHA384", true
	case strings.HasSuffix(u, "#ecdsa-sha512"):
		return "ecdsa", crypto.SHA512, sha512.New, "ECDSA-SHA512", true
	default:
		return "", 0, nil, algURI, false
	}
}

// verifyXMLDSigSignatureBytes 使用X.509证书公钥校验规范化SignedInfo字节的数字签名
// 入参: cert 签名者X.509证书, algURI SignatureMethod算法URI, signedInfoC14N 规范化后的SignedInfo字节, sigBytes 解码后的签名字节
// 返回: error 验签失败错误
func verifyXMLDSigSignatureBytes(cert *x509.Certificate, algURI string, signedInfoC14N, sigBytes []byte) error {
	if cert == nil {
		return fmt.Errorf("missing signer certificate")
	}
	family, hashID, hashNew, _, ok := xmlDSigSignatureAlgorithm(algURI)
	if !ok {
		return fmt.Errorf("unsupported signature algorithm %q", algURI)
	}
	h := hashNew()
	h.Write(signedInfoC14N)
	digest := h.Sum(nil)
	switch family {
	case "rsa":
		pub, ok := cert.PublicKey.(*rsa.PublicKey)
		if !ok {
			return fmt.Errorf("certificate public key is not RSA")
		}
		return rsa.VerifyPKCS1v15(pub, hashID, digest, sigBytes)
	case "rsa-pss":
		pub, ok := cert.PublicKey.(*rsa.PublicKey)
		if !ok {
			return fmt.Errorf("certificate public key is not RSA")
		}
		return rsa.VerifyPSS(pub, hashID, digest, sigBytes, nil)
	case "ecdsa":
		pub, ok := cert.PublicKey.(*ecdsa.PublicKey)
		if !ok {
			return fmt.Errorf("certificate public key is not ECDSA")
		}
		keyBytes := (pub.Curve.Params().BitSize + 7) / 8
		if len(sigBytes) == 2*keyBytes {
			r := new(big.Int).SetBytes(sigBytes[:keyBytes])
			s := new(big.Int).SetBytes(sigBytes[keyBytes:])
			if ecdsa.Verify(pub, digest, r, s) {
				return nil
			}
			return fmt.Errorf("ecdsa signature verification failed")
		}
		if ecdsa.VerifyASN1(pub, digest, sigBytes) {
			return nil
		}
		return fmt.Errorf("ecdsa signature verification failed")
	default:
		return fmt.Errorf("unsupported signature family %q", family)
	}
}

// parseXMLDSigReference 从处于<Reference>起始标签的扫描器解析URI、转换链、摘要算法与摘要值
// 入参: sc XML扫描器
// 返回: xmlDSigReference 解析后的引用描述
func parseXMLDSigReference(sc *xmlScanner) xmlDSigReference {
	ref := xmlDSigReference{uri: sc.attrValue("URI")}
	if sc.kind != xmlStart {
		return ref
	}
	depth := 1
	inTransforms := false
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if depth == 1 && sc.isLocal("Transforms") {
				if sc.kind == xmlStart {
					inTransforms = true
					depth++
				}
				continue
			}
			if depth == 2 && inTransforms && sc.isLocal("Transform") {
				tr := xmlDSigTransform{algorithm: sc.attrValue("Algorithm")}
				if sc.kind == xmlStart {
					trDepth := 1
					for trDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if sc.isLocal("RelationshipReference") {
								if sid := sc.attrValue("SourceId"); sid != "" {
									if tr.sourceIDs == nil {
										tr.sourceIDs = make(map[string]bool)
									}
									tr.sourceIDs[sid] = true
								}
							} else if sc.isLocal("RelationshipsGroupReference") {
								if st := sc.attrValue("SourceType"); st != "" {
									if tr.sourceTypes == nil {
										tr.sourceTypes = make(map[string]bool)
									}
									tr.sourceTypes[st] = true
								}
							} else if sc.isLocal("InclusiveNamespaces") {
								if pl := sc.attrValue("PrefixList"); pl != "" {
									tr.inclusivePrefixes = strings.Fields(pl)
								}
							}
							if sc.kind == xmlStart {
								trDepth++
							}
						case xmlEnd:
							trDepth--
						}
					}
				}
				ref.transforms = append(ref.transforms, tr)
				continue
			}
			if depth == 1 && sc.isLocal("DigestMethod") {
				ref.digestMethod = sc.attrValue("Algorithm")
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				continue
			}
			if depth == 1 && sc.isLocal("DigestValue") {
				if sc.kind == xmlStart {
					ref.digestValue = strings.TrimSpace(sc.readElementText())
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if depth == 2 && inTransforms && sc.isLocal("Transforms") {
				inTransforms = false
			}
			depth--
		}
	}
	return ref
}

// extractOPCSignedPartURI 从XML-DSig Reference URI提取规范化OPC部件路径与声明的ContentType查询参数
// 入参: rawURI Reference URI属性值
// 返回: string 规范化OPC部件路径, string 声明的ContentType值, bool URI中是否携带ContentType参数
func extractOPCSignedPartURI(rawURI string) (string, string, bool) {
	u := strings.TrimSpace(rawURI)
	if u == "" || strings.HasPrefix(u, "#") {
		return "", "", false
	}
	var query string
	if q := strings.IndexByte(u, '?'); q >= 0 {
		query = u[q+1:]
		u = u[:q]
	}
	if unesc, err := url.PathUnescape(u); err == nil {
		u = unesc
	}
	partPath := cleanOPCPartPath(u)
	if query == "" {
		return partPath, "", false
	}
	for _, pair := range strings.Split(query, "&") {
		if pair == "" {
			continue
		}
		k, v, ok := strings.Cut(pair, "=")
		if !ok {
			continue
		}
		if k == "ContentType" {
			if unesc, err := url.PathUnescape(v); err == nil {
				v = unesc
			}
			return partPath, v, true
		}
	}
	return partPath, "", false
}

// extractOPCSignedPartPath 从XML-DSig Reference URI提取规范化的OPC部件路径
// 入参: rawURI Reference URI属性值
// 返回: string 规范化OPC部件路径（#片段引用返回空串）
func extractOPCSignedPartPath(rawURI string) string {
	pp, _, _ := extractOPCSignedPartURI(rawURI)
	return pp
}

// c14nNodeText 提取C14N节点子树中全部文本节点的拼接并去除首尾空白
// 入参: n 目标C14N节点
// 返回: string 提取后的文本内容
func c14nNodeText(n *c14nNode) string {
	if n == nil {
		return ""
	}
	var sb strings.Builder
	var walk func(cur *c14nNode)
	walk = func(cur *c14nNode) {
		if cur == nil {
			return
		}
		if cur.isText {
			sb.WriteString(cur.text)
			return
		}
		for _, ch := range cur.children {
			walk(ch)
		}
	}
	walk(n)
	return strings.TrimSpace(sb.String())
}

// extractSignedObjectMetadata 仅从已通过SignedInfo摘要覆盖的目标节点子树提取签名时间、注释、用途与承诺类型元数据
// 入参: node 受SignedInfo引用覆盖的目标C14N节点, info 目标数字签名信息结构指针, commitmentDesc XAdES承诺描述指针, commitmentID XAdES承诺标识指针
func extractSignedObjectMetadata(node *c14nNode, info *DigitalSignatureInfo, commitmentDesc, commitmentID *string) {
	if node == nil || info == nil {
		return
	}
	var walk func(cur *c14nNode, isRoot, inSigTime, inSigInfoV1, inCommit bool)
	walk = func(cur *c14nNode, isRoot, inSigTime, inSigInfoV1, inCommit bool) {
		if cur == nil || cur.isText || cur.isComment || cur.isPI {
			return
		}
		if !isRoot && (cur.local == "Signature" || cur.local == "SignedInfo" || cur.local == "KeyInfo") {
			return
		}
		switch cur.local {
		case "SignatureTime":
			inSigTime = true
		case "Value":
			if inSigTime && info.SignedAt == "" {
				if val := c14nNodeText(cur); val != "" {
					info.SignedAt = val
				}
			}
			return
		case "SignatureInfoV1":
			inSigInfoV1 = true
		case "SignatureComments":
			if inSigInfoV1 && info.SignatureComments == "" {
				if val := c14nNodeText(cur); val != "" {
					info.SignatureComments = val
				}
			}
			return
		case "SignaturePurpose", "CommitmentType":
			if inSigInfoV1 && info.SignaturePurpose == "" {
				if val := c14nNodeText(cur); val != "" {
					info.SignaturePurpose = val
				}
			}
			return
		case "CommitmentTypeIndication":
			inCommit = true
		case "Description":
			if inCommit && *commitmentDesc == "" {
				if val := c14nNodeText(cur); val != "" {
					*commitmentDesc = val
				}
			}
			return
		case "Identifier":
			if inCommit && *commitmentID == "" {
				if val := c14nNodeText(cur); val != "" {
					*commitmentID = val
				}
			}
			return
		}
		for _, ch := range cur.children {
			walk(ch, false, inSigTime, inSigInfoV1, inCommit)
		}
	}
	walk(node, true, false, false, false)
}

// decodeBase64Flexible 去除空白后解码Base64编码字符串
// 入参: s 含可选换行与空格的Base64字符串
// 返回: []byte 解码后的字节切片, error 解码错误
func decodeBase64Flexible(s string) ([]byte, error) {
	cleaned := strings.Map(func(r rune) rune {
		if r == ' ' || r == '\t' || r == '\r' || r == '\n' {
			return -1
		}
		return r
	}, s)
	return base64.StdEncoding.DecodeString(cleaned)
}

// isZero 判断文档核心、扩展与自定义元数据属性是否全部为空
// 返回: bool 是否全为空
func (p DocProperties) isZero() bool {
	return !p.hasCoreProps() && !p.hasAppProps() && len(p.Custom) == 0
}

// hasCoreProps 判断文档核心属性（docProps/core.xml）是否有任意非空字段
// 返回: bool 是否存在非空核心属性
func (p DocProperties) hasCoreProps() bool {
	return p.Title != "" || p.Subject != "" || p.Creator != "" || p.Keywords != "" ||
		p.Description != "" || p.LastModifiedBy != "" || p.Created != "" ||
		p.Modified != "" || p.Category != "" || p.ContentStatus != "" ||
		p.Revision != "" || p.Identifier != "" || p.Language != "" || p.Version != ""
}

// hasAppProps 判断文档扩展属性（docProps/app.xml）是否有任意非空字段
// 返回: bool 是否存在非空扩展属性
func (p DocProperties) hasAppProps() bool {
	return p.Application != "" || p.Company != "" || p.Manager != "" ||
		p.Template != "" || p.AppVersion != "" || p.Pages > 0 || p.Words > 0 ||
		p.Characters > 0 || p.Lines > 0 || p.Paragraphs > 0 || p.Slides > 0 ||
		p.Notes > 0 || p.HiddenSlides > 0
}

// Read 从池化FlateReader读取解压后字节
// 入参: b 目标接收缓冲区
// 返回: int 实际读取字节数, error 读取或EOF错误
func (p *pooledFlateReadCloser) Read(b []byte) (int, error) {
	return p.fr.Read(b)
}

// Close 关闭并归还FlateReader至gfxgo复用池
// 返回: error 关闭错误
func (p *pooledFlateReadCloser) Close() error {
	if p.closed {
		return nil
	}
	p.closed = true
	err := p.fr.Close()
	gfxgo.ReleaseFlateReader(p.fr)
	p.fr = nil
	return err
}

// Write 将未压缩字节写入池化FlateWriter
// 入参: b 待压缩字节切片
// 返回: int 实际写入字节数, error 写入错误
func (p *pooledFlateWriteCloser) Write(b []byte) (int, error) {
	return p.fw.Write(b)
}

// Close 结束DEFLATE流并归还FlateWriter至gfxgo复用池
// 返回: error 刷出或关闭错误
func (p *pooledFlateWriteCloser) Close() error {
	if p.closed {
		return nil
	}
	p.closed = true
	err := p.fw.Close()
	gfxgo.ReleaseFlateWriter(p.fw)
	p.fw = nil
	return err
}

// warn 在配置诊断回调时发射OPC解析非致命诊断
// 入参: stage 处理阶段名, code 诊断错误码, part 相关部件路径, msg 诊断详情
func (p *opcPackage) warn(stage, code, part, msg string) {
	if p == nil || p.warning == nil {
		return
	}
	p.warning(Diagnostic{
		Stage:   stage,
		Code:    code,
		Part:    part,
		Message: msg,
	})
}

// resolvePartKey 按字面归一化、剥离#fragment与百分号解码顺序匹配包内真实部件规范键
// 入参: name 原始或相对解析后的部件路径
// 返回: string 命中的p.files规范键, bool 是否存在于包内
func (p *opcPackage) resolvePartKey(name string) (string, bool) {
	if p == nil || name == "" {
		return "", false
	}
	if norm := normalizeOPCPartName(name); norm != "" {
		if _, ok := p.files[norm]; ok {
			return norm, true
		}
	}
	rawBase := name
	if idx := strings.IndexByte(rawBase, '#'); idx >= 0 {
		rawBase = rawBase[:idx]
		if baseNorm := normalizeOPCPartName(rawBase); baseNorm != "" {
			if _, ok := p.files[baseNorm]; ok {
				return baseNorm, true
			}
		}
	}
	if unesc, err := url.PathUnescape(rawBase); err == nil && unesc != rawBase {
		if uNorm := normalizeOPCPartName(unesc); uNorm != "" {
			if _, ok := p.files[uNorm]; ok {
				return uNorm, true
			}
		}
	}
	return "", false
}

// hasPart 判断OPC容器是否包含指定路径部件（兼容#fragment剥离与%XX百分号解码）
// 入参: name 部件路径
// 返回: bool 是否存在该部件
func (p *opcPackage) hasPart(name string) bool {
	_, ok := p.resolvePartKey(name)
	return ok
}

// partNames 返回OPC容器内去重排序后的全部部件路径列表
// 返回: []string 排序后的部件路径列表
func (p *opcPackage) partNames() []string {
	names := make([]string, 0, len(p.files))
	for _, f := range p.files {
		if cleaned := cleanOPCPartPath(f.Name); cleaned != "" {
			names = append(names, cleaned)
		}
	}
	sort.Strings(names)
	return names
}

// listParts 返回排好序的全部非[Content_Types].xml、非.rels部件路径列表
// 返回: []string 过滤并排序后的业务部件路径列表
func (p *opcPackage) listParts() []string {
	names := make([]string, 0, len(p.files))
	for _, f := range p.files {
		cleaned := cleanOPCPartPath(f.Name)
		if cleaned == "" {
			continue
		}
		norm := strings.ToLower(cleaned)
		if norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") {
			continue
		}
		names = append(names, cleaned)
	}
	sort.Strings(names)
	return names
}

// openPart 打开指定路径部件的流式只读解压流（兼容#fragment剥离与%XX百分号解码）
// 入参: name 部件路径
// 返回: io.ReadCloser 部件只读解压流, error 查找或解压打开错误
func (p *opcPackage) openPart(name string) (io.ReadCloser, error) {
	key, ok := p.resolvePartKey(name)
	if !ok {
		return nil, ErrPartNotFound
	}
	return p.files[key].Open()
}

// partOverrideContentType 查询指定部件在原包[Content_Types].xml中的显式Override内容类型
// 入参: name 部件路径
// 返回: string 显式Override内容类型，未声明返回空串
func (p *opcPackage) partOverrideContentType(name string) string {
	p.ensureContentTypes()
	if key, ok := p.resolvePartKey(name); ok {
		if ct, exists := p.contentTypes[key]; exists {
			return ct
		}
	}
	return p.contentTypes[normalizeOPCPartName(name)]
}

// defaultContentTypes 返回原包[Content_Types].xml中的默认扩展名内容类型映射副本
// 返回: map[string]string 扩展名到MIME类型映射副本
func (p *opcPackage) defaultContentTypes() map[string]string {
	p.ensureContentTypes()
	out := make(map[string]string, len(p.defaultTypes))
	for k, v := range p.defaultTypes {
		out[k] = v
	}
	return out
}

// partRelsList 按原序返回指定部件的全部关系列表（空串表示包根_rels/.rels）
// 入参: part 源部件路径，空串表示根级关系
// 返回: []opcRel 原序关系条目列表, error 读取关系错误
func (p *opcPackage) partRelsList(part string) ([]opcRel, error) {
	if _, err := p.relsFor(part); err != nil {
		return nil, err
	}
	key := normalizeOPCPartName(part)
	p.relsMu.RLock()
	ordered := p.relsOrderCache[key]
	p.relsMu.RUnlock()
	if len(ordered) == 0 {
		return nil, nil
	}
	out := make([]opcRel, len(ordered))
	copy(out, ordered)
	return out, nil
}

// readPart 读取指定路径部件的完整字节内容（兼容#fragment剥离与%XX百分号解码），初始预分配上限封顶为4MB以防恶意ZIP头诱发OOM
// 入参: name 部件路径
// 返回: []byte 部件完整字节内容, error 查找或读取错误
func (p *opcPackage) readPart(name string) ([]byte, error) {
	key, ok := p.resolvePartKey(name)
	if !ok {
		return nil, ErrPartNotFound
	}
	f := p.files[key]
	rc, err := f.Open()
	if err != nil {
		return nil, err
	}
	defer rc.Close()
	if f.UncompressedSize64 > 0 {
		initCap := int(min(f.UncompressedSize64, uint64(opcReadPartMaxInitCap)))
		buf := make([]byte, 0, initCap)
		var tmp [32768]byte
		for {
			n, rerr := rc.Read(tmp[:])
			if n > 0 {
				buf = append(buf, tmp[:n]...)
			}
			if rerr == io.EOF {
				return buf, nil
			}
			if rerr != nil {
				return nil, rerr
			}
		}
	}
	return io.ReadAll(rc)
}

// ensureContentTypes 延迟解析[Content_Types].xml并缓存默认及覆盖类型表
func (p *opcPackage) ensureContentTypes() {
	p.ctOnce.Do(func() {
		p.contentTypes = make(map[string]string)
		p.defaultTypes = make(map[string]string)
		data, err := p.readPart("[Content_Types].xml")
		if err != nil {
			p.warn("opc", "missingPart", "[Content_Types].xml", err.Error())
			return
		}
		sc := newXMLScanner(data)
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			if sc.isLocal("Override") {
				rawPN := sc.attrValue("PartName")
				pn := normalizeOPCPartName(rawPN)
				if key, ok := p.resolvePartKey(rawPN); ok {
					pn = key
				}
				ct := sc.attrValue("ContentType")
				if pn != "" && ct != "" {
					p.contentTypes[pn] = ct
				}
			} else if sc.isLocal("Default") {
				ext := strings.ToLower(strings.TrimPrefix(sc.attrValue("Extension"), "."))
				ct := sc.attrValue("ContentType")
				if ext != "" && ct != "" {
					p.defaultTypes[ext] = ct
				}
			}
		}
	})
}

// contentType 查询指定部件的MIME内容类型
// 入参: part 部件路径
// 返回: string MIME内容类型
func (p *opcPackage) contentType(part string) string {
	p.ensureContentTypes()
	norm := normalizeOPCPartName(part)
	if key, ok := p.resolvePartKey(part); ok {
		norm = key
	}
	if ct, ok := p.contentTypes[norm]; ok {
		return ct
	}
	ext := strings.TrimPrefix(path.Ext(norm), ".")
	return p.defaultTypes[ext]
}

// detectFormat 根据[Content_Types].xml与根关系识别docx/xlsx/pptx格式
// 返回: string 识别到的文档格式标识
func (p *opcPackage) detectFormat() string {
	p.ensureContentTypes()
	for _, ct := range p.contentTypes {
		if f := formatFromContentType(ct); f != "" {
			return f
		}
	}
	if rels, err := p.relsFor(""); err == nil {
		for _, r := range rels {
			if matchRelType(r.Type, relTypeOfficeDocument) {
				target := p.resolveTarget("", r.Target)
				if f := formatFromContentType(p.contentType(target)); f != "" {
					return f
				}
				switch {
				case strings.HasPrefix(target, "word/"):
					return "docx"
				case strings.HasPrefix(target, "xl/"):
					return "xlsx"
				case strings.HasPrefix(target, "ppt/"):
					return "pptx"
				}
			}
		}
	}
	switch {
	case p.hasPart("word/document.xml"):
		return "docx"
	case p.hasPart("xl/workbook.xml"):
		return "xlsx"
	case p.hasPart("ppt/presentation.xml"):
		return "pptx"
	}
	return ""
}

// relsFor 解析并缓存指定部件的关系映射表（以关系ID为键）
// 入参: part 源部件路径，空串表示根级关系
// 返回: map[string]opcRel 关系ID到关系条目映射, error 读取关系错误
func (p *opcPackage) relsFor(part string) (map[string]opcRel, error) {
	key := normalizeOPCPartName(part)
	p.relsMu.RLock()
	if cached, ok := p.relsCache[key]; ok {
		p.relsMu.RUnlock()
		return cached, nil
	}
	p.relsMu.RUnlock()
	relsPath := opcRelsPathFor(key)
	data, err := p.readPart(relsPath)
	rels := make(map[string]opcRel)
	var ordered []opcRel
	if err != nil {
		if !errors.Is(err, ErrPartNotFound) {
			return nil, err
		}
		if key == "" {
			if p.strict {
				return nil, fmt.Errorf("%w: missing %s", ErrPartNotFound, relsPath)
			}
			p.warn("opc", "missingPart", relsPath, err.Error())
		}
		p.relsMu.Lock()
		p.relsCache[key] = rels
		p.relsOrderCache[key] = nil
		p.relsMu.Unlock()
		return rels, nil
	}
	if p.strict {
		if werr := checkOPCXMLWellFormed(data); werr != nil {
			return nil, fmt.Errorf("%w: invalid relationships part %q: %v", ErrUnsupportedFormat, relsPath, werr)
		}
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("Relationship") {
			r := opcRel{
				ID:         sc.attrValue("Id"),
				Type:       sc.attrValue("Type"),
				Target:     sc.attrValue("Target"),
				TargetMode: sc.attrValue("TargetMode"),
			}
			if p.strict && !strings.EqualFold(r.TargetMode, "External") {
				rawTarget := strings.TrimSpace(r.Target)
				resolved := p.resolveTarget(key, rawTarget)
				if rawTarget == "" || !p.hasPartResolved(resolved) {
					return nil, fmt.Errorf("%w: missing relationship target %q from %q", ErrPartNotFound, rawTarget, key)
				}
			}
			if r.ID != "" {
				rels[r.ID] = r
				ordered = append(ordered, r)
			}
		}
	}
	p.relsMu.Lock()
	p.relsCache[key] = rels
	p.relsOrderCache[key] = ordered
	p.relsMu.Unlock()
	return rels, nil
}

// relsByType 按关系类型查询指定部件的所有匹配关系（兼容Transitional与Strict OOXML）
// 入参: part 源部件路径, relType 目标关系类型URI
// 返回: []opcRel 匹配的关系列表, error 读取关系错误
func (p *opcPackage) relsByType(part, relType string) ([]opcRel, error) {
	rels, err := p.relsFor(part)
	if err != nil {
		return nil, err
	}
	var out []opcRel
	for _, r := range rels {
		if matchRelType(r.Type, relType) {
			out = append(out, r)
		}
	}
	if len(out) > 1 {
		sort.Slice(out, func(i, j int) bool { return out[i].ID < out[j].ID })
	}
	return out, nil
}

// firstRelByType 按关系类型返回指定部件的首条匹配关系（兼容Transitional与Strict OOXML）
// 入参: part 源部件路径, relType 目标关系类型URI
// 返回: opcRel 命中的首条关系条目, bool 是否匹配成功
func (p *opcPackage) firstRelByType(part, relType string) (opcRel, bool) {
	rels, err := p.relsFor(part)
	if err != nil {
		return opcRel{}, false
	}
	var exact, matched opcRel
	hasExact, hasMatch := false, false
	for _, r := range rels {
		if r.Type == relType {
			if !hasExact || r.ID < exact.ID {
				exact = r
				hasExact = true
			}
		} else if matchRelType(r.Type, relType) {
			if !hasMatch || r.ID < matched.ID {
				matched = r
				hasMatch = true
			}
		}
	}
	if hasExact {
		return exact, true
	}
	if hasMatch {
		return matched, true
	}
	return opcRel{}, false
}

// resolveTarget 相对源部件路径解析目标路径并在匹配包内部件时统一剥离#fragment与解码%XX
// 入参: part 源部件路径, target 相对或绝对目标路径
// 返回: string 归一化后的目标部件路径
func (p *opcPackage) resolveTarget(part, target string) string {
	if target == "" {
		return ""
	}
	if strings.ContainsRune(target, '\\') {
		target = strings.ReplaceAll(target, "\\", "/")
	}
	joined := target
	if target[0] != '/' {
		normPart := normalizeOPCPartName(part)
		if normPart != "" {
			dir := path.Dir(normPart)
			if dir != "." && dir != "/" {
				joined = dir + "/" + target
			}
		}
	}
	if key, ok := p.resolvePartKey(joined); ok {
		return key
	}
	return normalizeOPCPartName(joined)
}

// resolveRel 按源部件与关系ID解析目标路径或外部链接
// 入参: part 源部件路径, rid 关系ID
// 返回: string 目标部件路径或外部链接, bool 是否解析成功
func (p *opcPackage) resolveRel(part, rid string) (string, bool) {
	rels, err := p.relsFor(part)
	if err != nil {
		return "", false
	}
	r, ok := rels[rid]
	if !ok {
		return "", false
	}
	if strings.EqualFold(r.TargetMode, "External") {
		return r.Target, true
	}
	resolved := p.resolveTarget(part, r.Target)
	if p.strict && !p.hasPartResolved(resolved) {
		return "", false
	}
	return resolved, true
}

// properties 解析并缓存docProps/core.xml、docProps/app.xml与docProps/custom.xml文档元数据
// 返回: DocProperties 文档元数据属性
func (p *opcPackage) properties() DocProperties {
	p.propsOnce.Do(func() {
		corePath := "docProps/core.xml"
		appPath := "docProps/app.xml"
		customPath := "docProps/custom.xml"
		hasCoreRel := false
		hasAppRel := false
		hasCustomRel := false
		if rels, err := p.relsFor(""); err == nil {
			for _, r := range rels {
				if matchRelType(r.Type, relTypeCoreProps) {
					corePath = p.resolveTarget("", r.Target)
					hasCoreRel = true
				} else if matchRelType(r.Type, relTypeExtProps) {
					appPath = p.resolveTarget("", r.Target)
					hasAppRel = true
				} else if matchRelType(r.Type, relTypeCustomProps) {
					customPath = p.resolveTarget("", r.Target)
					hasCustomRel = true
				}
			}
		}
		if data, err := p.readPart(corePath); err == nil {
			parseCorePropsXML(data, &p.props)
		} else if hasCoreRel {
			p.warn("opc", "missingPart", corePath, err.Error())
		}
		if data, err := p.readPart(appPath); err == nil {
			parseAppPropsXML(data, &p.props)
		} else if hasAppRel {
			p.warn("opc", "missingPart", appPath, err.Error())
		}
		if data, err := p.readPart(customPath); err == nil {
			p.props.Custom = parseCustomPropsXML(data)
		} else if hasCustomRel {
			p.warn("opc", "missingPart", customPath, err.Error())
		}
	})
	return p.props
}

// hasPartResolved 判断归一化或百分号解码去片段后的OPC目标部件是否存在
// 入参: target 解析后的目标部件路径
// 返回: bool 目标部件是否存在于包内
func (p *opcPackage) hasPartResolved(target string) bool {
	_, ok := p.resolvePartKey(target)
	return ok
}

// validateStrict 按WithStrict(true)严格校验[Content_Types].xml、根主部件及全部内部关系目标完整性
// 返回: error 严格校验发现的结构或缺失部件错误
func (p *opcPackage) validateStrict() error {
	ctData, err := p.readPart("[Content_Types].xml")
	if err != nil {
		return fmt.Errorf("%w: missing [Content_Types].xml", ErrPartNotFound)
	}
	if err := checkOPCXMLWellFormed(ctData); err != nil {
		return fmt.Errorf("%w: invalid [Content_Types].xml: %v", ErrUnsupportedFormat, err)
	}
	sc := newXMLScanner(ctData)
	hasTypesRoot := false
	hasTypeEntry := false
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.depth == 1 && sc.isLocal("Types") {
			hasTypesRoot = true
		} else if sc.isLocal("Default") || sc.isLocal("Override") {
			hasTypeEntry = true
		}
	}
	if !hasTypesRoot || !hasTypeEntry {
		return fmt.Errorf("%w: invalid [Content_Types].xml structure", ErrUnsupportedFormat)
	}
	rootRelsData, err := p.readPart("_rels/.rels")
	if err != nil {
		return fmt.Errorf("%w: missing _rels/.rels", ErrPartNotFound)
	}
	if err := checkOPCXMLWellFormed(rootRelsData); err != nil {
		return fmt.Errorf("%w: invalid _rels/.rels: %v", ErrUnsupportedFormat, err)
	}
	rootRels, err := p.relsFor("")
	if err != nil {
		return err
	}
	hasMainDoc := false
	for _, r := range rootRels {
		if matchRelType(r.Type, relTypeOfficeDocument) {
			if strings.EqualFold(r.TargetMode, "External") {
				return fmt.Errorf("%w: officeDocument relationship cannot be external", ErrUnsupportedFormat)
			}
			target := p.resolveTarget("", r.Target)
			if !p.hasPartResolved(target) {
				return fmt.Errorf("%w: missing main document part %q", ErrPartNotFound, r.Target)
			}
			hasMainDoc = true
		}
	}
	if !hasMainDoc {
		return fmt.Errorf("%w: missing officeDocument root relationship", ErrUnsupportedFormat)
	}
	relsNames := make([]string, 0)
	for norm, f := range p.files {
		if strings.HasSuffix(norm, ".rels") {
			relsNames = append(relsNames, cleanOPCPartPath(f.Name))
		}
	}
	sort.Strings(relsNames)
	for _, rp := range relsNames {
		data, rerr := p.readPart(rp)
		if rerr != nil {
			return rerr
		}
		if werr := checkOPCXMLWellFormed(data); werr != nil {
			return fmt.Errorf("%w: invalid relationships part %q: %v", ErrUnsupportedFormat, rp, werr)
		}
		srcPart, ok := opcSourcePartFromRelsPath(rp)
		if !ok {
			continue
		}
		rsc := newXMLScanner(data)
		for rsc.next() {
			if (rsc.kind != xmlStart && rsc.kind != xmlSelfClose) || !rsc.isLocal("Relationship") {
				continue
			}
			if strings.EqualFold(rsc.attrValue("TargetMode"), "External") {
				continue
			}
			rawTarget := strings.TrimSpace(rsc.attrValue("Target"))
			resolved := p.resolveTarget(srcPart, rawTarget)
			if rawTarget == "" || !p.hasPartResolved(resolved) {
				return fmt.Errorf("%w: missing relationship target %q from %q", ErrPartNotFound, rawTarget, srcPart)
			}
		}
	}
	return nil
}

// customXMLParts 扫描并解析OPC容器内全部customXml数据部件及对应itemProps属性元数据
// 返回: []CustomXMLPart 自定义XML部件列表, error 读取错误
func (p *opcPackage) customXMLParts() ([]CustomXMLPart, error) {
	seen := make(map[string]string)
	addCandidate := func(partPath string) {
		cleaned := cleanOPCPartPath(partPath)
		if cleaned == "" {
			return
		}
		norm := strings.ToLower(cleaned)
		if !p.hasPart(norm) {
			return
		}
		if _, ok := seen[norm]; !ok {
			if f, fok := p.files[norm]; fok {
				seen[norm] = cleanOPCPartPath(f.Name)
			} else {
				seen[norm] = cleaned
			}
		}
	}
	for _, f := range p.files {
		cleaned := cleanOPCPartPath(f.Name)
		if isCustomXMLItemPath(cleaned) {
			addCandidate(cleaned)
		}
	}
	relSources := []string{""}
	if rootRels, err := p.relsFor(""); err == nil {
		for _, r := range rootRels {
			if matchRelType(r.Type, relTypeOfficeDocument) && !strings.EqualFold(r.TargetMode, "External") {
				relSources = append(relSources, p.resolveTarget("", r.Target))
			}
		}
	}
	for _, src := range relSources {
		if rels, err := p.relsByType(src, relTypeCustomXML); err == nil {
			for _, r := range rels {
				if !strings.EqualFold(r.TargetMode, "External") {
					addCandidate(p.resolveTarget(src, r.Target))
				}
			}
		}
	}
	if len(seen) == 0 {
		return nil, nil
	}
	paths := make([]string, 0, len(seen))
	for _, orig := range seen {
		paths = append(paths, orig)
	}
	sort.Strings(paths)
	out := make([]CustomXMLPart, 0, len(paths))
	for _, itemPath := range paths {
		data, err := p.readPart(itemPath)
		if err != nil {
			return nil, err
		}
		part := CustomXMLPart{
			Path: itemPath,
			Data: data,
		}
		var propsPath string
		if rel, ok := p.firstRelByType(itemPath, relTypeCustomXMLProps); ok && !strings.EqualFold(rel.TargetMode, "External") {
			resolved := p.resolveTarget(itemPath, rel.Target)
			if f, fok := p.files[resolved]; fok {
				propsPath = cleanOPCPartPath(f.Name)
			} else if p.hasPart(resolved) {
				propsPath = resolved
			}
		}
		if propsPath == "" {
			base := path.Base(strings.ToLower(itemPath))
			if strings.HasPrefix(base, "item") && strings.HasSuffix(base, ".xml") {
				numStr := base[len("item") : len(base)-len(".xml")]
				cand := path.Dir(itemPath) + "/itemProps" + numStr + ".xml"
				if f, fok := p.files[normalizeOPCPartName(cand)]; fok {
					propsPath = cleanOPCPartPath(f.Name)
				}
			}
		}
		if propsPath != "" {
			if pdata, perr := p.readPart(propsPath); perr == nil {
				part.ItemPropsPath = propsPath
				part.PropsXML = pdata
				part.ItemID, part.SchemaURIs = parseCustomXMLProps(pdata)
			}
		}
		out = append(out, part)
	}
	return out, nil
}

// vbaProjectPartPath 定位OPC容器中的VBA宏工程部件路径，未找到返回空串
// 返回: string 命中的VBA工程部件路径
func (p *opcPackage) vbaProjectPartPath() string {
	if p == nil {
		return ""
	}
	if rootRels, err := p.relsFor(""); err == nil {
		for _, r := range rootRels {
			if matchRelType(r.Type, relTypeOfficeDocument) && !strings.EqualFold(r.TargetMode, "External") {
				mainPart := p.resolveTarget("", r.Target)
				if mainRels, merr := p.relsFor(mainPart); merr == nil {
					for _, mr := range mainRels {
						if !strings.EqualFold(mr.TargetMode, "External") && (matchRelType(mr.Type, relTypeVBAProject) || strings.Contains(strings.ToLower(mr.Type), "vbaproject")) {
							if target := p.resolveTarget(mainPart, mr.Target); p.hasPart(target) {
								return target
							}
						}
					}
				}
			}
		}
	}
	for _, stdPath := range []string{"word/vbaProject.bin", "xl/vbaProject.bin", "ppt/vbaProject.bin"} {
		if p.hasPart(stdPath) {
			return stdPath
		}
	}
	relsNames := make([]string, 0)
	for norm, f := range p.files {
		if strings.HasSuffix(norm, ".rels") {
			relsNames = append(relsNames, cleanOPCPartPath(f.Name))
		}
	}
	sort.Strings(relsNames)
	for _, rp := range relsNames {
		srcPart, ok := opcSourcePartFromRelsPath(rp)
		if !ok {
			continue
		}
		rels, err := p.partRelsList(srcPart)
		if err != nil {
			continue
		}
		for _, r := range rels {
			if !strings.EqualFold(r.TargetMode, "External") && (matchRelType(r.Type, relTypeVBAProject) || strings.Contains(strings.ToLower(r.Type), "vbaproject")) {
				if target := p.resolveTarget(srcPart, r.Target); p.hasPart(target) {
					return target
				}
			}
		}
	}
	for _, part := range p.listParts() {
		if strings.EqualFold(path.Base(part), "vbaProject.bin") || strings.Contains(strings.ToLower(p.contentType(part)), "ms-office.vbaproject") {
			return part
		}
	}
	return ""
}

// hasMacros 检测OPC容器是否包含VBA宏工程部件或启用宏的主文档内容类型
// 返回: bool 是否包含宏
func (p *opcPackage) hasMacros() bool {
	if p == nil {
		return false
	}
	if p.vbaProjectPartPath() != "" {
		return true
	}
	p.ensureContentTypes()
	for _, ct := range p.contentTypes {
		low := strings.ToLower(ct)
		if strings.Contains(low, "macroenabled") || strings.Contains(low, "ms-office.vbaproject") {
			return true
		}
	}
	for _, ct := range p.defaultTypes {
		low := strings.ToLower(ct)
		if strings.Contains(low, "macroenabled") || strings.Contains(low, "ms-office.vbaproject") {
			return true
		}
	}
	return false
}

// vbaProject 提取OPC容器中的VBA宏工程二进制字节，不存在时返回ErrNotFound
// 返回: []byte VBA工程二进制字节, error 查找或读取错误
func (p *opcPackage) vbaProject() ([]byte, error) {
	partPath := p.vbaProjectPartPath()
	if partPath == "" {
		return nil, ErrNotFound
	}
	return p.readPart(partPath)
}

// extractImages 遍历OPC容器提取全部图像媒体部件、探测格式与像素尺寸并反查关系引用来源
// 入参: ctx 取消Context
// 返回: []ExtractedImage 图像媒体资源列表, error 读取或取消错误
func (p *opcPackage) extractImages(ctx context.Context) ([]ExtractedImage, error) {
	if p == nil {
		return nil, nil
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	usedBySets := make(map[string]map[string]bool)
	imageRelTargets := make(map[string]bool)
	relsNames := make([]string, 0)
	for norm, f := range p.files {
		if strings.HasSuffix(norm, ".rels") {
			relsNames = append(relsNames, cleanOPCPartPath(f.Name))
		}
	}
	sort.Strings(relsNames)
	for _, rp := range relsNames {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		srcPart, ok := opcSourcePartFromRelsPath(rp)
		if !ok {
			continue
		}
		srcDisplay := "_rels/.rels"
		if srcPart != "" {
			if sf, sok := p.files[normalizeOPCPartName(srcPart)]; sok {
				srcDisplay = cleanOPCPartPath(sf.Name)
			} else {
				srcDisplay = srcPart
			}
		}
		rels, err := p.partRelsList(srcPart)
		if err != nil {
			continue
		}
		for _, r := range rels {
			if strings.EqualFold(r.TargetMode, "External") {
				continue
			}
			target := p.resolveTarget(srcPart, r.Target)
			if target == "" {
				continue
			}
			if usedBySets[target] == nil {
				usedBySets[target] = make(map[string]bool)
			}
			usedBySets[target][srcDisplay] = true
			lowType := strings.ToLower(r.Type)
			if matchRelType(r.Type, relTypeImage) || matchRelType(r.Type, relTypeThumbnail) || strings.HasSuffix(lowType, "/image") || strings.Contains(lowType, "/thumbnail") {
				imageRelTargets[target] = true
			}
		}
	}
	var out []ExtractedImage
	for _, part := range p.listParts() {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		norm := normalizeOPCPartName(part)
		if norm == "" || p.isSignaturePart(norm) {
			continue
		}
		ct := p.contentType(part)
		lowCT := strings.ToLower(ct)
		isImageCT := strings.HasPrefix(lowCT, "image/")
		ext := strings.TrimPrefix(path.Ext(norm), ".")
		extMIME := mediaMIMETypeByExt(ext)
		if strings.HasPrefix(extMIME, "audio/") || strings.HasPrefix(extMIME, "video/") {
			continue
		}
		isMediaDir := strings.HasPrefix(norm, "media/") || strings.Contains(norm, "/media/")
		isImageExt := strings.HasPrefix(extMIME, "image/")
		if !isImageCT && !imageRelTargets[norm] && !(isMediaDir && (isImageExt || extMIME == "")) {
			continue
		}
		data, err := p.readPart(part)
		if err != nil {
			return nil, err
		}
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		var format string
		var width, height int
		if info, perr := baseimg.Probe(data); perr == nil && info.Format != "" {
			format = info.Format
			width = info.Width
			height = info.Height
		} else {
			detExt, detMIME := detectMediaExtAndMIME(data, ext)
			if !isImageCT && !strings.HasPrefix(detMIME, "image/") {
				continue
			}
			format = detExt
			if ct == "" || !isImageCT {
				ct = detMIME
			}
		}
		if ct == "" || !strings.HasPrefix(strings.ToLower(ct), "image/") {
			if m := mediaMIMETypeByExt(format); m != "" {
				ct = m
			} else if extMIME != "" {
				ct = extMIME
			}
		}
		var usedBy []string
		if srcSet := usedBySets[norm]; len(srcSet) > 0 {
			usedBy = make([]string, 0, len(srcSet))
			for s := range srcSet {
				usedBy = append(usedBy, s)
			}
			sort.Strings(usedBy)
		}
		out = append(out, ExtractedImage{
			Path:        part,
			Format:      format,
			ContentType: ct,
			Data:        data,
			Width:       width,
			Height:      height,
			UsedBy:      usedBy,
		})
	}
	return out, nil
}

// signaturePartSet 基于包根数字签名起源关系、下游签名关系链与签名内容类型动态收集全部签名部件路径集合
// 返回: map[string]bool 规范化小写签名部件路径集合
func (p *opcPackage) signaturePartSet() map[string]bool {
	if p == nil {
		return nil
	}
	p.sigPartsOnce.Do(func() {
		set := make(map[string]bool)
		origins := make(map[string]bool)
		visited := make(map[string]bool)
		queue := make([]string, 0, 4)
		enqueue := func(part string, isOrigin bool) {
			norm := normalizeOPCPartName(part)
			if norm == "" {
				return
			}
			set[norm] = true
			if isOrigin {
				origins[norm] = true
			}
			if relsPath := normalizeOPCPartName(opcRelsPathFor(norm)); relsPath != "" {
				set[relsPath] = true
			}
			if !visited[norm] {
				visited[norm] = true
				queue = append(queue, norm)
			}
		}
		if rootRels, err := p.partRelsList(""); err == nil {
			for _, r := range rootRels {
				if !strings.EqualFold(r.TargetMode, "External") && strings.Contains(strings.ToLower(r.Type), "digital-signature") {
					enqueue(p.resolveTarget("", r.Target), matchRelType(r.Type, relTypeDigSigOrigin))
				}
			}
		}
		for norm := range p.files {
			if strings.HasPrefix(norm, "_xmlsignatures/") {
				set[norm] = true
				if !strings.HasSuffix(norm, ".rels") {
					enqueue(norm, strings.EqualFold(p.contentType(norm), ctDigSigOrigin))
				}
				continue
			}
			if !strings.HasSuffix(norm, ".rels") {
				ct := p.contentType(norm)
				if isOPCSignatureContentType(ct) {
					enqueue(norm, strings.EqualFold(ct, ctDigSigOrigin))
				}
			}
		}
		for len(queue) > 0 {
			cur := queue[0]
			queue = queue[1:]
			rels, err := p.partRelsList(cur)
			if err != nil {
				continue
			}
			curIsOrigin := origins[cur]
			for _, r := range rels {
				if strings.EqualFold(r.TargetMode, "External") {
					continue
				}
				target := p.resolveTarget(cur, r.Target)
				if target == "" {
					continue
				}
				if curIsOrigin || strings.Contains(strings.ToLower(r.Type), "digital-signature") || isOPCSignatureContentType(p.contentType(target)) {
					enqueue(target, matchRelType(r.Type, relTypeDigSigOrigin))
				}
			}
		}
		for norm, f := range p.files {
			if strings.HasSuffix(norm, ".rels") && norm != "_rels/.rels" {
				if src, ok := opcSourcePartFromRelsPath(cleanOPCPartPath(f.Name)); ok && set[normalizeOPCPartName(src)] {
					set[norm] = true
				}
			}
		}
		p.sigParts = set
	})
	return p.sigParts
}

// isSignaturePart 判断指定OPC部件是否属于当前包的数字签名起源、签名文档、签名证书或其关系部件
// 入参: part OPC部件路径
// 返回: bool 是否为数字签名相关部件
func (p *opcPackage) isSignaturePart(part string) bool {
	norm := normalizeOPCPartName(part)
	if norm == "" {
		return false
	}
	if isOPCSignaturePart(norm) {
		return true
	}
	if p == nil {
		return false
	}
	return p.signaturePartSet()[norm]
}

// digitalSignatures 扫描OPC包内全部XML-DSig数字签名部件并执行完整密码学与摘要校验
// 返回: []DigitalSignatureInfo 数字签名信息与验签结果列表, error 读取错误
func (p *opcPackage) digitalSignatures() ([]DigitalSignatureInfo, error) {
	return p.verifyDigitalSignatures(nil)
}

// verifyDigitalSignatures 扫描OPC包内全部XML-DSig数字签名部件并按需执行X.509证书链与XAdES时间戳校验
// 入参: opts 可选X.509证书链校验选项
// 返回: []DigitalSignatureInfo 数字签名信息与验签结果列表, error 读取错误
func (p *opcPackage) verifyDigitalSignatures(opts *x509.VerifyOptions) ([]DigitalSignatureInfo, error) {
	sigSet := make(map[string]string)
	addSig := func(sigPath string) {
		norm := normalizeOPCPartName(sigPath)
		if norm == "" || !p.hasPart(norm) {
			return
		}
		if _, exists := sigSet[norm]; !exists {
			if f, ok := p.files[norm]; ok {
				sigSet[norm] = cleanOPCPartPath(f.Name)
			} else {
				sigSet[norm] = cleanOPCPartPath(sigPath)
			}
		}
	}
	if originRels, err := p.relsByType("", relTypeDigSigOrigin); err == nil {
		for _, originRel := range originRels {
			if strings.EqualFold(originRel.TargetMode, "External") {
				continue
			}
			originPath := p.resolveTarget("", originRel.Target)
			if sigRels, rerr := p.relsByType(originPath, relTypeDigSigSignature); rerr == nil {
				for _, sr := range sigRels {
					if !strings.EqualFold(sr.TargetMode, "External") {
						addSig(p.resolveTarget(originPath, sr.Target))
					}
				}
			}
		}
	}
	if p.hasPart("_xmlsignatures/origin.sigs") {
		if sigRels, err := p.relsByType("_xmlsignatures/origin.sigs", relTypeDigSigSignature); err == nil {
			for _, sr := range sigRels {
				if !strings.EqualFold(sr.TargetMode, "External") {
					addSig(p.resolveTarget("_xmlsignatures/origin.sigs", sr.Target))
				}
			}
		}
	}
	for norm, f := range p.files {
		if strings.HasSuffix(norm, ".rels") {
			continue
		}
		if (strings.HasPrefix(norm, "_xmlsignatures/") && strings.HasSuffix(norm, ".xml")) || strings.EqualFold(p.contentType(norm), ctDigSigXML) {
			addSig(f.Name)
		}
	}
	if len(sigSet) == 0 {
		return nil, nil
	}
	sigPaths := make([]string, 0, len(sigSet))
	for _, sp := range sigSet {
		sigPaths = append(sigPaths, sp)
	}
	sort.Strings(sigPaths)
	out := make([]DigitalSignatureInfo, 0, len(sigPaths))
	for _, sp := range sigPaths {
		info := p.verifyDigitalSignaturePartWithOptions(sp, opts)
		out = append(out, info)
	}
	return out, nil
}

// verifyDigitalSignaturePart 解析单个XML-DSig签名部件并验证SignedInfo签名及全部受覆盖部件摘要
// 入参: partPath 签名XML部件路径
// 返回: DigitalSignatureInfo 单个数字签名的元数据与验签结果
func (p *opcPackage) verifyDigitalSignaturePart(partPath string) DigitalSignatureInfo {
	return p.verifyDigitalSignaturePartWithOptions(partPath, nil)
}

// verifyDigitalSignaturePartWithOptions 解析单个XML-DSig签名部件并验证签名、证书链、SignatureInfoV1与XAdES时间戳
// 入参: partPath 签名XML部件路径, opts 可选X.509证书链校验选项
// 返回: DigitalSignatureInfo 单个数字签名的元数据与验签结果
func (p *opcPackage) verifyDigitalSignaturePartWithOptions(partPath string, opts *x509.VerifyOptions) DigitalSignatureInfo {
	info := DigitalSignatureInfo{PartPath: partPath}
	data, err := p.readPart(partPath)
	if err != nil {
		info.Error = err.Error()
		return info
	}
	rootNode, err := parseC14NTree(data)
	if err != nil {
		info.Error = fmt.Sprintf("parse signature xml: %v", err)
		return info
	}
	if rootNode.local != "Signature" {
		info.Error = fmt.Sprintf("unexpected signature root element %q", rootNode.local)
		return info
	}
	var c14nAlg string
	var c14nIncPrefixes []string
	var sigAlg string
	var sigValB64 string
	var certB64List []string
	var signedInfoRefs []xmlDSigReference
	var manifestBlocks []xmlDSigManifestBlock
	var elemIDStack []string
	var tsC14NAlg string
	var tsC14NIncPrefixes []string
	var tsB64 string
	signedInfoCount := 0
	sigValueCount := 0
	inSignedInfo := false
	inKeyInfo := false
	inSigTimeStamp := false
	sigTimeStampDepth := 0
	activeManifestIdx := -1
	activeManifestDepth := 0
	elemDepth := 0
	readNodeID := func(sc *xmlScanner) string {
		if v := sc.attrValue("Id"); v != "" {
			return v
		}
		if v := sc.attrValue("ID"); v != "" {
			return v
		}
		return sc.attrValue("id")
	}
	sc := newXMLScanner(data)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			curDepth := elemDepth + 1
			if curDepth > 1 && sc.isLocal("Signature") {
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				continue
			}
			curID := readNodeID(sc)
			switch {
			case curDepth == 2 && sc.isLocal("SignedInfo"):
				signedInfoCount++
				if signedInfoCount == 1 && sc.kind == xmlStart {
					inSignedInfo = true
				}
			case curDepth == 2 && sc.isLocal("SignatureValue"):
				sigValueCount++
				if sigValueCount == 1 && sc.kind == xmlStart {
					sigValB64 = strings.TrimSpace(sc.readElementText())
					continue
				}
				if sc.kind == xmlStart {
					sc.skipElement()
					continue
				}
			case curDepth == 2 && sc.isLocal("KeyInfo"):
				if sc.kind == xmlStart {
					inKeyInfo = true
				}
			case inSignedInfo && curDepth == 3 && sc.isLocal("CanonicalizationMethod"):
				c14nAlg = sc.attrValue("Algorithm")
				if sc.kind == xmlStart {
					cmDepth := 1
					for cmDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if sc.isLocal("InclusiveNamespaces") {
								if pl := sc.attrValue("PrefixList"); pl != "" {
									c14nIncPrefixes = strings.Fields(pl)
								}
							}
							if sc.kind == xmlStart {
								cmDepth++
							}
						case xmlEnd:
							cmDepth--
						}
					}
					continue
				}
			case inSignedInfo && curDepth == 3 && sc.isLocal("SignatureMethod"):
				sigAlg = sc.attrValue("Algorithm")
				if sc.kind == xmlStart {
					sc.skipElement()
					continue
				}
			case inSignedInfo && curDepth == 3 && sc.isLocal("Reference"):
				signedInfoRefs = append(signedInfoRefs, parseXMLDSigReference(sc))
				continue
			case inKeyInfo && sc.isLocal("X509Certificate"):
				if sc.kind == xmlStart {
					if rawCert := strings.TrimSpace(sc.readElementText()); rawCert != "" {
						certB64List = append(certB64List, rawCert)
					}
					continue
				}
			case !inSignedInfo && !inKeyInfo && curDepth >= 2 && sc.isLocal("Manifest"):
				if sc.kind == xmlStart && activeManifestIdx < 0 {
					var ancIDs []string
					for _, aid := range elemIDStack {
						if aid != "" {
							ancIDs = append(ancIDs, aid)
						}
					}
					manifestBlocks = append(manifestBlocks, xmlDSigManifestBlock{id: curID, ancestorIDs: ancIDs})
					activeManifestIdx = len(manifestBlocks) - 1
					activeManifestDepth = curDepth
				}
			case activeManifestIdx >= 0 && curDepth == activeManifestDepth+1 && sc.isLocal("Reference"):
				manifestBlocks[activeManifestIdx].refs = append(manifestBlocks[activeManifestIdx].refs, parseXMLDSigReference(sc))
				continue
			case !inSignedInfo && !inKeyInfo && !inSigTimeStamp && sc.isLocal("SignatureTimeStamp"):
				if sc.kind == xmlStart {
					inSigTimeStamp = true
					sigTimeStampDepth = curDepth
				}
			case inSigTimeStamp && sc.isLocal("CanonicalizationMethod"):
				if tsC14NAlg == "" {
					tsC14NAlg = sc.attrValue("Algorithm")
				}
				if sc.kind == xmlStart {
					cmDepth := 1
					for cmDepth > 0 && sc.next() {
						switch sc.kind {
						case xmlStart, xmlSelfClose:
							if sc.isLocal("InclusiveNamespaces") {
								if pl := sc.attrValue("PrefixList"); pl != "" {
									tsC14NIncPrefixes = strings.Fields(pl)
								}
							}
							if sc.kind == xmlStart {
								cmDepth++
							}
						case xmlEnd:
							cmDepth--
						}
					}
					continue
				}
			case inSigTimeStamp && sc.isLocal("EncapsulatedTimeStamp"):
				if sc.kind == xmlStart {
					if val := strings.TrimSpace(sc.readElementText()); val != "" && tsB64 == "" {
						tsB64 = val
					}
					continue
				}
			}
			if sc.kind == xmlStart {
				elemDepth++
				elemIDStack = append(elemIDStack, curID)
			}
		case xmlEnd:
			if elemDepth == 2 {
				if sc.isLocal("SignedInfo") {
					inSignedInfo = false
				} else if sc.isLocal("KeyInfo") {
					inKeyInfo = false
				}
			}
			if activeManifestIdx >= 0 && elemDepth == activeManifestDepth && sc.isLocal("Manifest") {
				activeManifestIdx = -1
				activeManifestDepth = 0
			}
			if inSigTimeStamp && elemDepth == sigTimeStampDepth && sc.isLocal("SignatureTimeStamp") {
				inSigTimeStamp = false
				sigTimeStampDepth = 0
			}
			if elemDepth > 0 {
				elemDepth--
			}
			if len(elemIDStack) > 0 {
				elemIDStack = elemIDStack[:len(elemIDStack)-1]
			}
		}
	}
	if _, _, _, sigName, ok := xmlDSigSignatureAlgorithm(sigAlg); ok {
		info.SignatureAlgorithm = sigName
	} else {
		info.SignatureAlgorithm = sigAlg
	}
	coveredIDs := make(map[string]bool, len(signedInfoRefs))
	coversWholeDoc := false
	for _, ref := range signedInfoRefs {
		u := strings.TrimSpace(ref.uri)
		if u == "" {
			coversWholeDoc = true
		} else if strings.HasPrefix(u, "#") {
			if tid := strings.TrimPrefix(u, "#"); tid != "" {
				coveredIDs[tid] = true
			}
		}
	}
	var activeManifestRefs []xmlDSigReference
	for _, mb := range manifestBlocks {
		covered := coversWholeDoc || (mb.id != "" && coveredIDs[mb.id])
		if !covered {
			for _, aid := range mb.ancestorIDs {
				if coveredIDs[aid] {
					covered = true
					break
				}
			}
		}
		if covered {
			activeManifestRefs = append(activeManifestRefs, mb.refs...)
		}
	}
	allRefs := make([]xmlDSigReference, 0, len(signedInfoRefs)+len(activeManifestRefs))
	allRefs = append(allRefs, signedInfoRefs...)
	allRefs = append(allRefs, activeManifestRefs...)
	signedPartSet := make(map[string]bool)
	for _, ref := range allRefs {
		if info.DigestAlgorithm == "" && ref.digestMethod != "" {
			if _, _, dName, ok := xmlDSigHashAlgorithm(ref.digestMethod); ok {
				info.DigestAlgorithm = dName
			} else {
				info.DigestAlgorithm = ref.digestMethod
			}
		}
		if pp := extractOPCSignedPartPath(ref.uri); pp != "" {
			signedPartSet[pp] = true
		}
	}
	if len(signedPartSet) > 0 {
		info.SignedParts = make([]string, 0, len(signedPartSet))
		for pp := range signedPartSet {
			info.SignedParts = append(info.SignedParts, pp)
		}
		sort.Strings(info.SignedParts)
	}
	var certs []*x509.Certificate
	for _, cb64 := range certB64List {
		der, derr := decodeBase64Flexible(cb64)
		if derr != nil {
			continue
		}
		if cert, cerr := x509.ParseCertificate(der); cerr == nil {
			certs = append(certs, cert)
		}
	}
	info.Certificates = certs
	var leafCert *x509.Certificate
	for _, c := range certs {
		if !c.IsCA {
			leafCert = c
			break
		}
	}
	if leafCert == nil && len(certs) > 0 {
		leafCert = certs[0]
	}
	setLeafMeta := func(cert *x509.Certificate) {
		info.Certificate = cert
		if cert == nil {
			return
		}
		info.Subject = cert.Subject.String()
		info.Signer = cert.Subject.CommonName
		if info.Signer == "" {
			info.Signer = info.Subject
		}
		info.Issuer = cert.Issuer.String()
		if cert.SerialNumber != nil {
			info.SerialNumber = strings.ToUpper(cert.SerialNumber.Text(16))
		}
		info.NotBefore = cert.NotBefore.UTC().Format(time.RFC3339)
		info.NotAfter = cert.NotAfter.UTC().Format(time.RFC3339)
	}
	setLeafMeta(leafCert)
	verifyCertChain := func() {
		if opts == nil {
			return
		}
		if leafCert == nil {
			info.CertChainValid = false
			info.CertVerifyError = "missing signer certificate"
			return
		}
		vOpts := *opts
		if vOpts.Intermediates != nil {
			vOpts.Intermediates = vOpts.Intermediates.Clone()
		} else {
			vOpts.Intermediates = x509.NewCertPool()
		}
		for _, c := range certs {
			if c != leafCert {
				vOpts.Intermediates.AddCert(c)
			}
		}
		if len(vOpts.KeyUsages) == 0 {
			vOpts.KeyUsages = []x509.ExtKeyUsage{x509.ExtKeyUsageAny}
		}
		if _, verr := leafCert.Verify(vOpts); verr != nil {
			info.CertChainValid = false
			info.CertVerifyError = verr.Error()
		} else {
			info.CertChainValid = true
			info.CertVerifyError = ""
		}
	}
	var sigBytes []byte
	var sigValErr error
	if sigValB64 != "" {
		sigBytes, sigValErr = decodeBase64Flexible(sigValB64)
	}
	if signedInfoCount != 1 {
		verifyCertChain()
		if signedInfoCount == 0 {
			info.Error = "missing SignedInfo element"
		} else {
			info.Error = "multiple SignedInfo elements"
		}
		return info
	}
	if sigValueCount != 1 || sigValB64 == "" {
		verifyCertChain()
		if sigValueCount > 1 {
			info.Error = "multiple SignatureValue elements"
		} else {
			info.Error = "missing SignatureValue"
		}
		return info
	}
	if leafCert == nil {
		verifyCertChain()
		info.Error = "missing valid X.509 certificate"
		return info
	}
	siSpec, c14nOK := xmlDSigC14NAlgorithm(c14nAlg)
	if !c14nOK {
		verifyCertChain()
		info.Error = fmt.Sprintf("unsupported canonicalization algorithm %q", c14nAlg)
		return info
	}
	if sigValErr != nil {
		verifyCertChain()
		info.Error = fmt.Sprintf("invalid SignatureValue base64: %v", sigValErr)
		return info
	}
	siNode, siCtx := findC14NDirectChildByLocal(rootNode, "SignedInfo")
	if siNode == nil {
		verifyCertChain()
		info.Error = "missing SignedInfo element"
		return info
	}
	siC14N := canonicalizeC14NNode(siNode, siCtx, siSpec, c14nIncPrefixes)
	sigErr := verifyXMLDSigSignatureBytes(leafCert, sigAlg, siC14N, sigBytes)
	if sigErr != nil && len(certs) > 1 {
		for _, cand := range certs {
			if cand == leafCert {
				continue
			}
			if verr := verifyXMLDSigSignatureBytes(cand, sigAlg, siC14N, sigBytes); verr == nil {
				leafCert = cand
				sigErr = nil
				setLeafMeta(cand)
				break
			}
		}
	}
	verifyCertChain()
	if sigErr != nil {
		info.Error = fmt.Sprintf("signature verification failed: %v", sigErr)
		return info
	}
	if len(signedInfoRefs) == 0 {
		info.Error = "SignedInfo contains no references"
		return info
	}
	verifyRef := func(ref xmlDSigReference) error {
		_, hashNew, _, ok := xmlDSigHashAlgorithm(ref.digestMethod)
		if !ok {
			return fmt.Errorf("unsupported digest algorithm %q", ref.digestMethod)
		}
		wantDigest, derr := decodeBase64Flexible(ref.digestValue)
		if derr != nil || len(wantDigest) == 0 {
			return fmt.Errorf("invalid digest value for %q", ref.uri)
		}
		var curNode *c14nNode
		var curCtx *c14nContext
		var payload []byte
		var skipSigTarget *c14nNode
		uri := strings.TrimSpace(ref.uri)
		switch {
		case uri == "":
			curNode = rootNode
			skipSigTarget = rootNode
		case strings.HasPrefix(uri, "#"):
			targetID := strings.TrimPrefix(uri, "#")
			targetNode, targetCtx := findC14NNodeByID(rootNode, nil, targetID)
			if targetNode == nil {
				return fmt.Errorf("missing referenced xml object %q", ref.uri)
			}
			curNode = targetNode
			curCtx = targetCtx
			skipSigTarget = rootNode
		default:
			pp, declaredCT, hasCT := extractOPCSignedPartURI(uri)
			if pp == "" {
				return fmt.Errorf("empty reference uri")
			}
			raw, rerr := p.readPart(pp)
			if rerr != nil {
				return fmt.Errorf("missing signed part %q", pp)
			}
			if hasCT {
				actualCT := strings.TrimSpace(p.contentType(pp))
				if actualCT == "" || !strings.EqualFold(actualCT, strings.TrimSpace(declaredCT)) {
					return fmt.Errorf("content type mismatch for %q: declared %q actual %q", pp, declaredCT, actualCT)
				}
			}
			payload = raw
		}
		for _, tr := range ref.transforms {
			alg := strings.TrimSpace(tr.algorithm)
			if strings.EqualFold(alg, opcRelTransformURI) {
				if curNode != nil {
					payload = canonicalizeC14NNode(curNode, curCtx, c14nSpec{}, nil)
					curNode = nil
					curCtx = nil
				}
				payload = applyOPCRelationshipTransform(payload, tr.sourceIDs, tr.sourceTypes)
				continue
			}
			if strings.EqualFold(alg, xmlEnvelopedSigURI) {
				if curNode == nil {
					parsed, perr := parseC14NTree(payload)
					if perr != nil {
						return fmt.Errorf("parse enveloped signature xml %q: %v", ref.uri, perr)
					}
					curNode = parsed
					curCtx = nil
				}
				curNode = cloneC14NNodeSkippingSignature(curNode, skipSigTarget)
				if curNode == nil {
					payload = nil
					curCtx = nil
				}
				continue
			}
			if trSpec, cOK := xmlDSigC14NAlgorithm(alg); cOK {
				if curNode == nil {
					parsed, perr := parseC14NTree(payload)
					if perr != nil {
						return fmt.Errorf("canonicalize part %q: %v", ref.uri, perr)
					}
					curNode = parsed
					curCtx = nil
				}
				payload = canonicalizeC14NNode(curNode, curCtx, trSpec, tr.inclusivePrefixes)
				curNode = nil
				curCtx = nil
				continue
			}
			return fmt.Errorf("unsupported transform algorithm %q", tr.algorithm)
		}
		if curNode != nil {
			payload = canonicalizeC14NNode(curNode, curCtx, c14nSpec{}, nil)
		}
		h := hashNew()
		h.Write(payload)
		gotDigest := h.Sum(nil)
		if subtle.ConstantTimeCompare(gotDigest, wantDigest) != 1 {
			return fmt.Errorf("digest mismatch for %q", ref.uri)
		}
		return nil
	}
	var commitmentDesc string
	var commitmentID string
	for _, ref := range signedInfoRefs {
		if verr := verifyRef(ref); verr != nil {
			info.Error = verr.Error()
			return info
		}
		uri := strings.TrimSpace(ref.uri)
		if uri == "" {
			extractSignedObjectMetadata(rootNode, &info, &commitmentDesc, &commitmentID)
		} else if strings.HasPrefix(uri, "#") {
			if targetNode, _ := findC14NNodeByID(rootNode, nil, strings.TrimPrefix(uri, "#")); targetNode != nil {
				extractSignedObjectMetadata(targetNode, &info, &commitmentDesc, &commitmentID)
			}
		}
	}
	if info.SignaturePurpose == "" {
		if commitmentDesc != "" {
			info.SignaturePurpose = commitmentDesc
		} else if commitmentID != "" {
			info.SignaturePurpose = commitmentID
		}
	}
	for _, ref := range activeManifestRefs {
		if verr := verifyRef(ref); verr != nil {
			info.Error = verr.Error()
			return info
		}
	}
	info.Valid = true
	if tsB64 != "" {
		sigValNode, sigValCtx := findC14NDirectChildByLocal(rootNode, "SignatureValue")
		info.TimestampValid, info.TimestampTime = verifyXAdESTimestamp(tsB64, tsC14NAlg, tsC14NIncPrefixes, sigValNode, sigValCtx, sigBytes, opts)
	}
	return info
}

// addPart 向OPC写出器添加或更新部件数据与内容类型
// 入参: name 部件路径, contentType MIME内容类型, data 部件字节内容
func (w *opcWriter) addPart(name, contentType string, data []byte) {
	cleaned := cleanOPCPartPath(name)
	if cleaned == "" {
		return
	}
	key := strings.ToLower(cleaned)
	if idx, exists := w.partIndex[key]; exists {
		w.parts[idx] = opcWriterPart{name: cleaned, contentType: contentType, data: data}
		return
	}
	w.partIndex[key] = len(w.parts)
	w.parts = append(w.parts, opcWriterPart{name: cleaned, contentType: contentType, data: data})
}

// addRawZipPart 向OPC写出器添加来自源ZIP容器的零解压直通部件条目
// 入参: name 部件路径, contentType MIME内容类型, zf 源ZIP条目指针
func (w *opcWriter) addRawZipPart(name, contentType string, zf *zip.File) {
	cleaned := cleanOPCPartPath(name)
	if cleaned == "" || zf == nil {
		return
	}
	key := strings.ToLower(cleaned)
	if idx, exists := w.partIndex[key]; exists {
		w.parts[idx] = opcWriterPart{name: cleaned, contentType: contentType, rawFile: zf}
		return
	}
	w.partIndex[key] = len(w.parts)
	w.parts = append(w.parts, opcWriterPart{name: cleaned, contentType: contentType, rawFile: zf})
}

// addRootRel 向OPC写出器添加根级关系条目
// 入参: id 关系ID, relType 关系类型URI, target 目标路径
func (w *opcWriter) addRootRel(id, relType, target string) {
	w.rootRels = append(w.rootRels, opcRel{ID: id, Type: relType, Target: target})
}

// addPartRel 向OPC写出器添加指定部件的局部关系条目
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径
func (w *opcWriter) addPartRel(part, id, relType, target string) {
	cleaned := cleanOPCPartPath(part)
	w.partRels[cleaned] = append(w.partRels[cleaned], opcRel{ID: id, Type: relType, Target: target})
}

// addPartRelWithMode 向OPC写出器添加带可选TargetMode的部件局部关系条目
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径或外部链接, targetMode 目标模式
func (w *opcWriter) addPartRelWithMode(part, id, relType, target, targetMode string) {
	cleaned := cleanOPCPartPath(part)
	w.partRels[cleaned] = append(w.partRels[cleaned], opcRel{ID: id, Type: relType, Target: target, TargetMode: targetMode})
}

// setCompressionLevel 设置OPC写出器使用的DEFLATE压缩级别（仅有效级别生效）
// 入参: level DEFLATE压缩级别
func (w *opcWriter) setCompressionLevel(level int) {
	if w == nil || !isValidCompressionLevel(level) {
		return
	}
	w.compressionLevel = level
}

// applyExtra 应用通过WriteOption挂载的压缩级别、自定义内容类型、额外部件、自定义XML与自定义关系
// 入参: cfg 内部写出配置
func (w *opcWriter) applyExtra(cfg writeConfig) {
	if cfg.hasCompressionLevel {
		w.setCompressionLevel(cfg.compressionLevel)
	}
	for _, ct := range cfg.extraContentTypes {
		w.setDefaultContentType(ct.ext, ct.contentType)
	}
	for _, ep := range cfg.extraParts {
		w.addPart(ep.Path, ep.ContentType, ep.Data)
	}
	for _, er := range cfg.extraRels {
		rel := opcRel{
			ID:         er.rel.ID,
			Type:       er.rel.Type,
			Target:     er.rel.Target,
			TargetMode: er.rel.TargetMode,
		}
		if cleanOPCPartPath(er.sourcePart) == "" {
			w.rootRels = upsertOPCRel(w.rootRels, rel)
		} else {
			cleaned := cleanOPCPartPath(er.sourcePart)
			w.partRels[cleaned] = upsertOPCRel(w.partRels[cleaned], rel)
		}
	}
	if len(cfg.customXMLParts) > 0 {
		mainPart := findMainDocumentPartFromRootRels(w.rootRels)
		for _, cp := range cfg.customXMLParts {
			itemPath, propsPath := allocCustomXMLPaths(cp, w.hasPart)
			w.addPart(itemPath, ctXML, cp.Data)
			propsData := cp.PropsXML
			if len(propsData) == 0 {
				propsData = buildCustomXMLProps(cp.ItemID, cp.SchemaURIs)
			}
			w.addPart(propsPath, ctCustomXMLProps, propsData)
			propsRelTarget := opcRelRelativePath(itemPath, propsPath)
			propsRID := nextAvailableRelID(w.partRels[itemPath])
			w.addPartRel(itemPath, propsRID, relTypeCustomXMLProps, propsRelTarget)
			if mainPart != "" {
				itemRelTarget := opcRelRelativePath(mainPart, itemPath)
				mainRID := nextAvailableRelID(w.partRels[mainPart])
				w.addPartRel(mainPart, mainRID, relTypeCustomXML, itemRelTarget)
			} else {
				rootRID := nextAvailableRelID(w.rootRels)
				w.addRootRel(rootRID, relTypeCustomXML, itemPath)
			}
		}
	}
}

// hasPart 判断OPC写出器是否已写入指定路径部件
// 入参: name 部件路径
// 返回: bool 是否已存在该部件
func (w *opcWriter) hasPart(name string) bool {
	_, ok := w.partIndex[normalizeOPCPartName(name)]
	return ok
}

// copyPreservedParts 从源OPC容器增量透传全部未受管部件、其局部关系、默认类型与根级关系并自动清除数字签名
// 入参: srcPkg 源OPC容器, managedParts 已受管部件路径集合, managedRootRelTypes 已受管根级关系类型集合
// 返回: error 读取源部件或合并关系错误
func (w *opcWriter) copyPreservedParts(srcPkg *opcPackage, managedParts map[string]bool, managedRootRelTypes map[string]bool) error {
	if srcPkg == nil {
		return nil
	}
	for ext, ct := range srcPkg.defaultContentTypes() {
		if isOPCSignatureContentType(ct) {
			continue
		}
		if _, exists := w.defaults[ext]; !exists && ext != "" && ct != "" {
			w.defaults[ext] = ct
		}
	}
	managedNorm := make(map[string]bool, len(managedParts))
	for k, v := range managedParts {
		if v {
			if norm := normalizeOPCPartName(k); norm != "" {
				managedNorm[norm] = true
			}
		}
	}
	for _, part := range srcPkg.listParts() {
		norm := normalizeOPCPartName(part)
		if norm == "" || norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") || srcPkg.isSignaturePart(norm) {
			continue
		}
		if managedNorm[norm] || w.hasPart(norm) {
			continue
		}
		ct := srcPkg.partOverrideContentType(part)
		if ct == "" {
			ext := strings.TrimPrefix(path.Ext(norm), ".")
			if _, ok := w.defaults[ext]; !ok {
				ct = srcPkg.contentType(part)
			}
		}
		if zf, ok := srcPkg.files[norm]; ok && zf != nil {
			w.addRawZipPart(part, ct, zf)
		} else {
			data, err := srcPkg.readPart(part)
			if err != nil {
				return err
			}
			w.addPart(part, ct, data)
		}
		if err := w.mergePreservedPartRels(srcPkg, part, nil); err != nil {
			return err
		}
	}
	return w.mergePreservedPartRels(srcPkg, "", managedRootRelTypes)
}

// mergePreservedPartRels 将源OPC容器中指定部件原有关系（过滤指定类型与数字签名并去重）合并至写出器
// 入参: srcPkg 源OPC容器, partName 源部件路径，空串表示根级关系, skipRelTypes 需过滤的关系类型集合
// 返回: error 读取源关系错误
func (w *opcWriter) mergePreservedPartRels(srcPkg *opcPackage, partName string, skipRelTypes map[string]bool) error {
	if srcPkg == nil {
		return nil
	}
	cleaned := cleanOPCPartPath(partName)
	srcRels, err := srcPkg.partRelsList(cleaned)
	if err != nil || len(srcRels) == 0 {
		return err
	}
	var dst []opcRel
	if cleaned == "" {
		dst = w.rootRels
	} else {
		dst = w.partRels[cleaned]
	}
	usedIDs := make(map[string]bool, len(dst)+len(srcRels))
	seenKeys := make(map[string]bool, len(dst)+len(srcRels))
	for _, r := range dst {
		if r.ID != "" {
			usedIDs[r.ID] = true
		}
		seenKeys[opcRelDedupKey(srcPkg, cleaned, r)] = true
	}
	nextRID := func() string {
		for i := 1; ; i++ {
			id := "rId" + strconv.Itoa(i)
			if !usedIDs[id] {
				usedIDs[id] = true
				return id
			}
		}
	}
	for _, r := range srcRels {
		if isOPCSignatureRel(srcPkg, cleaned, r) {
			continue
		}
		if opcRelMatchesSet(r.Type, skipRelTypes) {
			continue
		}
		key := opcRelDedupKey(srcPkg, cleaned, r)
		if seenKeys[key] {
			continue
		}
		id := r.ID
		if id == "" || usedIDs[id] {
			id = nextRID()
		} else {
			usedIDs[id] = true
		}
		seenKeys[key] = true
		dst = append(dst, opcRel{
			ID:         id,
			Type:       r.Type,
			Target:     r.Target,
			TargetMode: r.TargetMode,
		})
	}
	if cleaned == "" {
		w.rootRels = dst
	} else {
		w.partRels[cleaned] = dst
	}
	return nil
}

// setDefaultContentType 设置扩展名默认MIME内容类型
// 入参: ext 文件扩展名, contentType MIME内容类型
func (w *opcWriter) setDefaultContentType(ext, contentType string) {
	key := strings.ToLower(strings.TrimPrefix(ext, "."))
	if key != "" && contentType != "" {
		w.defaults[key] = contentType
	}
}

// setProperties 设置待写入的文档元数据属性
// 入参: props 文档元数据属性
func (w *opcWriter) setProperties(props DocProperties) {
	w.props = props
	w.hasProps = true
}

// writeTo 将完整OPC容器以高速池化DEFLATE流写出至目标Writer
// 入参: out 目标输出流
// 返回: error 压缩或写出错误
func (w *opcWriter) writeTo(out io.Writer) error {
	parts := make([]opcWriterPart, len(w.parts))
	copy(parts, w.parts)
	partExists := make(map[string]bool, len(parts)+2)
	for _, pt := range parts {
		partExists[strings.ToLower(pt.name)] = true
	}
	rootRels := make([]opcRel, len(w.rootRels))
	copy(rootRels, w.rootRels)
	if w.hasProps {
		usedIDs := make(map[string]bool, len(rootRels)+3)
		hasCoreRel := false
		hasAppRel := false
		hasCustomRel := false
		for _, r := range rootRels {
			usedIDs[r.ID] = true
			if matchRelType(r.Type, relTypeCoreProps) {
				hasCoreRel = true
			} else if matchRelType(r.Type, relTypeExtProps) {
				hasAppRel = true
			} else if matchRelType(r.Type, relTypeCustomProps) {
				hasCustomRel = true
			}
		}
		nextRID := func() string {
			for i := 1; ; i++ {
				id := "rId" + strconv.Itoa(i)
				if !usedIDs[id] {
					usedIDs[id] = true
					return id
				}
			}
		}
		if !partExists["docprops/core.xml"] {
			parts = append(parts, opcWriterPart{
				name:        "docProps/core.xml",
				contentType: ctCoreProps,
				data:        buildCorePropsXML(w.props),
			})
			partExists["docprops/core.xml"] = true
			if !hasCoreRel {
				rootRels = append(rootRels, opcRel{ID: nextRID(), Type: relTypeCoreProps, Target: "docProps/core.xml"})
			}
		}
		if w.props.hasAppProps() && !partExists["docprops/app.xml"] {
			parts = append(parts, opcWriterPart{
				name:        "docProps/app.xml",
				contentType: ctExtProps,
				data:        buildAppPropsXML(w.props),
			})
			partExists["docprops/app.xml"] = true
			if !hasAppRel {
				rootRels = append(rootRels, opcRel{ID: nextRID(), Type: relTypeExtProps, Target: "docProps/app.xml"})
			}
		}
		if len(w.props.Custom) > 0 && !partExists["docprops/custom.xml"] {
			parts = append(parts, opcWriterPart{
				name:        "docProps/custom.xml",
				contentType: ctCustomProps,
				data:        buildCustomPropsXML(w.props.Custom),
			})
			partExists["docprops/custom.xml"] = true
			if !hasCustomRel {
				rootRels = append(rootRels, opcRel{ID: nextRID(), Type: relTypeCustomProps, Target: "docProps/custom.xml"})
			}
		}
	}
	ctBuf := make([]byte, 0, 256+len(parts)*96)
	ctBuf = append(ctBuf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	ctBuf = append(ctBuf, `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`...)
	exts := make([]string, 0, len(w.defaults))
	for ext := range w.defaults {
		exts = append(exts, ext)
	}
	sort.Strings(exts)
	for _, ext := range exts {
		ctBuf = append(ctBuf, `<Default Extension="`...)
		ctBuf = appendXMLEscaped(ctBuf, ext)
		ctBuf = append(ctBuf, `" ContentType="`...)
		ctBuf = appendXMLEscaped(ctBuf, w.defaults[ext])
		ctBuf = append(ctBuf, `"/>`...)
	}
	for _, pt := range parts {
		if pt.contentType == "" {
			continue
		}
		ctBuf = append(ctBuf, `<Override PartName="/`...)
		ctBuf = appendXMLEscaped(ctBuf, pt.name)
		ctBuf = append(ctBuf, `" ContentType="`...)
		ctBuf = appendXMLEscaped(ctBuf, pt.contentType)
		ctBuf = append(ctBuf, `"/>`...)
	}
	ctBuf = append(ctBuf, `</Types>`...)
	level := w.compressionLevel
	if !isValidCompressionLevel(level) {
		level = gfxgo.FlateDefaultCompression
	}
	zw := zip.NewWriter(out)
	zw.RegisterCompressor(zip.Deflate, func(dst io.Writer) (io.WriteCloser, error) {
		return &pooledFlateWriteCloser{fw: gfxgo.AcquireFlateWriter(dst, level)}, nil
	})
	writeEntry := func(name string, payload []byte) error {
		var ew io.Writer
		var err error
		if level == flate.NoCompression || opcShouldStorePart(name) {
			ew, err = zw.CreateHeader(&zip.FileHeader{Name: name, Method: zip.Store})
		} else {
			ew, err = zw.Create(name)
		}
		if err != nil {
			return err
		}
		_, err = ew.Write(payload)
		return err
	}
	if err := writeEntry("[Content_Types].xml", ctBuf); err != nil {
		_ = zw.Close()
		return err
	}
	if len(rootRels) > 0 {
		if err := writeEntry("_rels/.rels", buildRelsXML(rootRels)); err != nil {
			_ = zw.Close()
			return err
		}
	}
	for _, pt := range parts {
		if pt.rawFile != nil {
			if opcCanCopyZipFile(pt.rawFile, pt.name, level) {
				if err := zw.Copy(pt.rawFile); err != nil {
					_ = zw.Close()
					return err
				}
				continue
			}
			rc, err := pt.rawFile.Open()
			if err != nil {
				_ = zw.Close()
				return err
			}
			var ew io.Writer
			if level == flate.NoCompression || opcShouldStorePart(pt.name) {
				ew, err = zw.CreateHeader(&zip.FileHeader{Name: pt.name, Method: zip.Store})
			} else {
				ew, err = zw.Create(pt.name)
			}
			if err != nil {
				_ = rc.Close()
				_ = zw.Close()
				return err
			}
			_, copyErr := io.Copy(ew, rc)
			closeErr := rc.Close()
			if copyErr != nil {
				_ = zw.Close()
				return copyErr
			}
			if closeErr != nil {
				_ = zw.Close()
				return closeErr
			}
			continue
		}
		if err := writeEntry(pt.name, pt.data); err != nil {
			_ = zw.Close()
			return err
		}
	}
	relParts := make([]string, 0, len(w.partRels))
	for p := range w.partRels {
		relParts = append(relParts, p)
	}
	sort.Strings(relParts)
	for _, rp := range relParts {
		rels := w.partRels[rp]
		if len(rels) == 0 {
			continue
		}
		if err := writeEntry(opcRelsPathFor(rp), buildRelsXML(rels)); err != nil {
			_ = zw.Close()
			return err
		}
	}
	return zw.Close()
}

// reset 重置XML扫描器至新的输入字节切片
// 入参: data XML原始字节切片
func (s *xmlScanner) reset(data []byte) {
	if len(data) >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF {
		data = data[3:]
	}
	s.data = data
	s.pos = 0
	s.tagStart = 0
	s.depth = 0
	s.pendingPop = false
	s.kind = xmlEOF
	s.rawName = nil
	s.local = nil
	s.text = nil
	s.attrs = s.attrScratch[:0]
	s.nsStack = s.nsScratch[:0]
	s.inCDATA = false
	s.strictErr = nil
	s.strictStack = s.strictStack[:0]
	s.strictSeenRoot = false
	s.strictRootDone = false
	s.strictSeenDoctype = false
}

// popNSScope 弹出当前结束元素深度的全部命名空间绑定
func (s *xmlScanner) popNSScope() {
	n := len(s.nsStack)
	for n > 0 && s.nsStack[n-1].depth >= s.depth {
		n--
	}
	s.nsStack = s.nsStack[:n]
	if s.depth > 0 {
		s.depth--
	}
	s.pendingPop = false
}

// next 推进扫描器到下一个XML事件节点
// 返回: bool 是否读取到下一个事件
func (s *xmlScanner) next() bool {
	if s.strict && s.strictErr != nil {
		s.kind = xmlEOF
		return false
	}
	if s.pendingPop {
		s.popNSScope()
	}
	data := s.data
	n := len(data)
	for s.pos < n {
		if data[s.pos] != '<' {
			start := s.pos
			lt := bytes.IndexByte(data[start:], '<')
			if lt < 0 {
				s.pos = n
			} else {
				s.pos = start + lt
			}
			s.tagStart = start
			s.kind = xmlText
			s.rawName = nil
			s.local = nil
			s.text = data[start:s.pos]
			s.attrs = s.attrScratch[:0]
			s.inCDATA = false
			if s.strict {
				if len(s.strictStack) == 0 {
					for _, b := range s.text {
						if !isXMLSpace(b) {
							s.strictErr = fmt.Errorf("unexpected text outside xml root")
							s.kind = xmlEOF
							return false
						}
					}
				} else {
					if bytes.Contains(s.text, []byte("]]>")) {
						s.strictErr = fmt.Errorf("invalid cdata end sequence in text")
						s.kind = xmlEOF
						return false
					}
					if err := validateStrictXMLEntities(s.text); err != nil {
						s.strictErr = err
						s.kind = xmlEOF
						return false
					}
				}
			}
			return true
		}
		if s.pos+3 < n && data[s.pos+1] == '!' && data[s.pos+2] == '-' && data[s.pos+3] == '-' {
			start := s.pos
			end := bytes.Index(data[s.pos+4:], []byte("-->"))
			if end < 0 {
				if s.strict {
					s.strictErr = fmt.Errorf("unterminated xml comment")
				}
				s.pos = n
				break
			}
			commentBody := data[s.pos+4 : s.pos+4+end]
			if s.strict && (bytes.Contains(commentBody, []byte("--")) || (len(commentBody) > 0 && commentBody[len(commentBody)-1] == '-')) {
				s.strictErr = fmt.Errorf("invalid double-hyphen in xml comment")
				s.kind = xmlEOF
				return false
			}
			s.pos += 4 + end + 3
			if s.emitComments {
				s.tagStart = start
				s.kind = xmlComment
				s.rawName = nil
				s.local = nil
				s.text = commentBody
				s.attrs = s.attrScratch[:0]
				s.inCDATA = false
				return true
			}
			continue
		}
		if s.pos+8 < n && data[s.pos+1] == '!' && bytes.HasPrefix(data[s.pos+2:], []byte("[CDATA[")) {
			s.tagStart = s.pos
			contentStart := s.pos + 9
			end := bytes.Index(data[contentStart:], []byte("]]>"))
			if end < 0 {
				if s.strict {
					s.strictErr = fmt.Errorf("unterminated xml cdata section")
					s.pos = n
					s.kind = xmlEOF
					return false
				}
				s.text = data[contentStart:]
				s.pos = n
			} else {
				if s.strict && len(s.strictStack) == 0 {
					s.strictErr = fmt.Errorf("cdata section outside xml root")
					s.kind = xmlEOF
					return false
				}
				s.text = data[contentStart : contentStart+end]
				s.pos = contentStart + end + 3
			}
			s.kind = xmlText
			s.rawName = nil
			s.local = nil
			s.attrs = s.attrScratch[:0]
			s.inCDATA = true
			return true
		}
		if s.pos+1 < n && data[s.pos+1] == '?' {
			start := s.pos
			end := bytes.Index(data[s.pos+2:], []byte("?>"))
			if end < 0 {
				if s.strict {
					s.strictErr = fmt.Errorf("unterminated xml processing instruction")
				}
				s.pos = n
				break
			}
			piBody := data[s.pos+2 : s.pos+2+end]
			tEnd := 0
			for tEnd < len(piBody) && !isXMLSpace(piBody[tEnd]) {
				tEnd++
			}
			target := piBody[:tEnd]
			isXMLDecl := len(target) == 3 && (target[0] == 'x' || target[0] == 'X') && (target[1] == 'm' || target[1] == 'M') && (target[2] == 'l' || target[2] == 'L')
			if s.strict {
				if len(piBody) == 0 || isXMLSpace(piBody[0]) {
					s.strictErr = fmt.Errorf("invalid xml processing instruction target")
					s.kind = xmlEOF
					return false
				}
				if !isStrictXMLNameValid(target) || bytes.IndexByte(target, ':') >= 0 {
					s.strictErr = fmt.Errorf("invalid xml processing instruction target %q", string(target))
					s.kind = xmlEOF
					return false
				}
				if isXMLDecl {
					if s.pos != 0 || target[0] != 'x' || target[1] != 'm' || target[2] != 'l' || tEnd == len(piBody) {
						s.strictErr = fmt.Errorf("invalid xml declaration position or syntax")
						s.kind = xmlEOF
						return false
					}
				}
			}
			s.pos += 2 + end + 2
			if s.emitPI && len(target) > 0 && !isXMLDecl {
				dStart := tEnd
				for dStart < len(piBody) && isXMLSpace(piBody[dStart]) {
					dStart++
				}
				s.tagStart = start
				s.kind = xmlPI
				s.rawName = target
				s.local = target
				s.text = piBody[dStart:]
				s.attrs = s.attrScratch[:0]
				s.inCDATA = false
				return true
			}
			continue
		}
		if s.pos+1 < n && data[s.pos+1] == '!' {
			if s.strict {
				rem := data[s.pos+2:]
				if s.strictSeenRoot || len(s.strictStack) > 0 || s.strictSeenDoctype || len(rem) < 8 || !bytes.HasPrefix(rem, []byte("DOCTYPE")) || !isXMLSpace(rem[7]) {
					s.strictErr = fmt.Errorf("invalid xml declaration")
					s.kind = xmlEOF
					return false
				}
				s.strictSeenDoctype = true
			}
			s.pos += 2
			depth := 1
			for s.pos < n && depth > 0 {
				switch data[s.pos] {
				case '<':
					if s.pos+3 < n && data[s.pos+1] == '!' && data[s.pos+2] == '-' && data[s.pos+3] == '-' {
						end := bytes.Index(data[s.pos+4:], []byte("-->"))
						if end < 0 {
							s.pos = n
						} else {
							s.pos += 4 + end + 3
						}
						continue
					}
					if s.pos+1 < n && data[s.pos+1] == '?' {
						end := bytes.Index(data[s.pos+2:], []byte("?>"))
						if end < 0 {
							s.pos = n
						} else {
							s.pos += 2 + end + 2
						}
						continue
					}
					depth++
					s.pos++
				case '>':
					depth--
					s.pos++
				case '"', '\'':
					q := data[s.pos]
					s.pos++
					for s.pos < n && data[s.pos] != q {
						s.pos++
					}
					if s.pos < n {
						s.pos++
					}
				default:
					s.pos++
				}
			}
			if s.strict && depth != 0 {
				s.strictErr = fmt.Errorf("unterminated xml declaration")
				s.kind = xmlEOF
				return false
			}
			continue
		}
		if s.pos+1 < n && data[s.pos+1] == '/' {
			s.tagStart = s.pos
			s.pos += 2
			if s.strict && (s.pos >= n || isXMLSpace(data[s.pos])) {
				s.strictErr = fmt.Errorf("malformed xml end tag")
				s.kind = xmlEOF
				return false
			}
			for s.pos < n && isXMLSpace(data[s.pos]) {
				s.pos++
			}
			nameStart := s.pos
			for s.pos < n && !isXMLSpace(data[s.pos]) && data[s.pos] != '>' {
				s.pos++
			}
			s.rawName = data[nameStart:s.pos]
			s.local = xmlLocalNameBytes(s.rawName)
			gt := bytes.IndexByte(data[s.pos:], '>')
			if gt < 0 {
				if s.strict {
					s.strictErr = fmt.Errorf("unterminated xml end tag")
					s.pos = n
					s.kind = xmlEOF
					return false
				}
				s.pos = n
			} else {
				if s.strict {
					for _, b := range data[s.pos : s.pos+gt] {
						if !isXMLSpace(b) {
							s.strictErr = fmt.Errorf("unexpected character in xml end tag")
							s.kind = xmlEOF
							return false
						}
					}
				}
				s.pos += gt + 1
			}
			if s.strict {
				if !isStrictXMLNameValid(s.rawName) || len(s.strictStack) == 0 || !bytes.Equal(s.strictStack[len(s.strictStack)-1], s.rawName) {
					s.strictErr = fmt.Errorf("mismatched xml end tag %q", string(s.rawName))
					s.kind = xmlEOF
					return false
				}
				s.strictStack = s.strictStack[:len(s.strictStack)-1]
				if len(s.strictStack) == 0 {
					s.strictRootDone = true
				}
			}
			s.kind = xmlEnd
			s.pendingPop = true
			s.text = nil
			s.attrs = s.attrScratch[:0]
			s.inCDATA = false
			return true
		}
		s.tagStart = s.pos
		s.pos++
		nameStart := s.pos
		for s.pos < n && !isXMLSpace(data[s.pos]) && data[s.pos] != '>' && data[s.pos] != '/' {
			s.pos++
		}
		s.rawName = data[nameStart:s.pos]
		s.local = xmlLocalNameBytes(s.rawName)
		if s.strict {
			if s.strictRootDone {
				s.strictErr = fmt.Errorf("multiple xml root elements")
				s.kind = xmlEOF
				return false
			}
			if !isStrictXMLNameValid(s.rawName) {
				s.strictErr = fmt.Errorf("invalid xml element name %q", string(s.rawName))
				s.kind = xmlEOF
				return false
			}
		}
		s.text = nil
		s.inCDATA = false
		s.attrs = s.attrScratch[:0]
		s.depth++
		selfClose := false
		tagClosed := false
		for s.pos < n {
			wsBefore := s.pos
			for s.pos < n && isXMLSpace(data[s.pos]) {
				s.pos++
			}
			if s.pos >= n {
				break
			}
			if data[s.pos] == '>' {
				s.pos++
				tagClosed = true
				break
			}
			if data[s.pos] == '/' {
				selfClose = true
				s.pos++
				if s.pos < n && data[s.pos] == '>' {
					s.pos++
					tagClosed = true
				}
				break
			}
			if s.strict && s.pos == wsBefore {
				s.strictErr = fmt.Errorf("missing whitespace before xml attribute")
				s.kind = xmlEOF
				return false
			}
			anStart := s.pos
			for s.pos < n && !isXMLSpace(data[s.pos]) && data[s.pos] != '=' && data[s.pos] != '>' && data[s.pos] != '/' {
				s.pos++
			}
			an := data[anStart:s.pos]
			for s.pos < n && isXMLSpace(data[s.pos]) {
				s.pos++
			}
			var av []byte
			if s.pos < n && data[s.pos] == '=' {
				s.pos++
				for s.pos < n && isXMLSpace(data[s.pos]) {
					s.pos++
				}
				if s.pos < n && (data[s.pos] == '"' || data[s.pos] == '\'') {
					q := data[s.pos]
					s.pos++
					avStart := s.pos
					end := bytes.IndexByte(data[avStart:], q)
					if end < 0 {
						if s.strict {
							s.strictErr = fmt.Errorf("unterminated xml attribute quote")
							s.kind = xmlEOF
							return false
						}
						av = data[avStart:]
						s.pos = n
					} else {
						av = data[avStart : avStart+end]
						s.pos = avStart + end + 1
					}
				} else {
					if s.strict {
						s.strictErr = fmt.Errorf("unquoted xml attribute value")
						s.kind = xmlEOF
						return false
					}
					avStart := s.pos
					for s.pos < n && !isXMLSpace(data[s.pos]) && data[s.pos] != '>' && data[s.pos] != '/' {
						s.pos++
					}
					av = data[avStart:s.pos]
				}
			} else if s.strict {
				s.strictErr = fmt.Errorf("missing '=' after xml attribute name")
				s.kind = xmlEOF
				return false
			}
			if s.strict {
				if !isStrictXMLNameValid(an) {
					s.strictErr = fmt.Errorf("invalid xml attribute name %q", string(an))
					s.kind = xmlEOF
					return false
				}
				if bytes.IndexByte(av, '<') >= 0 {
					s.strictErr = fmt.Errorf("unescaped '<' in xml attribute value")
					s.kind = xmlEOF
					return false
				}
				if err := validateStrictXMLEntities(av); err != nil {
					s.strictErr = err
					s.kind = xmlEOF
					return false
				}
				for _, prev := range s.attrs {
					if bytes.Equal(prev.name, an) {
						s.strictErr = fmt.Errorf("duplicate xml attribute %q", string(an))
						s.kind = xmlEOF
						return false
					}
				}
			}
			if len(an) > 0 {
				s.attrs = append(s.attrs, xmlAttr{name: an, value: av})
				if len(an) >= 5 && an[0] == 'x' && an[1] == 'm' && an[2] == 'l' && an[3] == 'n' && an[4] == 's' {
					if len(an) == 5 {
						s.nsStack = append(s.nsStack, xmlNSBinding{prefix: nil, uri: av, depth: s.depth})
					} else if len(an) > 6 && an[5] == ':' {
						s.nsStack = append(s.nsStack, xmlNSBinding{prefix: an[6:], uri: av, depth: s.depth})
					}
				}
			}
		}
		if s.strict {
			if !tagClosed {
				s.strictErr = fmt.Errorf("unterminated xml start tag %q", string(s.rawName))
				s.kind = xmlEOF
				return false
			}
			s.strictSeenRoot = true
			if selfClose {
				if len(s.strictStack) == 0 {
					s.strictRootDone = true
				}
			} else {
				s.strictStack = append(s.strictStack, s.rawName)
			}
		}
		if selfClose {
			s.kind = xmlSelfClose
			s.pendingPop = true
		} else {
			s.kind = xmlStart
		}
		return true
	}
	if s.strict && s.strictErr == nil {
		if len(s.strictStack) > 0 {
			s.strictErr = fmt.Errorf("unclosed xml element %q", string(s.strictStack[len(s.strictStack)-1]))
		} else if !s.strictSeenRoot {
			s.strictErr = fmt.Errorf("missing xml root element")
		}
	}
	s.kind = xmlEOF
	s.rawName = nil
	s.local = nil
	s.text = nil
	s.attrs = s.attrScratch[:0]
	s.inCDATA = false
	return false
}

// localName 返回当前标签去除命名空间前缀后的本地名切片视图
// 返回: []byte 本地名字节切片
func (s *xmlScanner) localName() []byte {
	return s.local
}

// prefix 返回当前标签的命名空间前缀切片视图，无前缀返回nil
// 返回: []byte 命名空间前缀字节切片
func (s *xmlScanner) prefix() []byte {
	return xmlPrefixBytes(s.rawName)
}

// resolvePrefixBytes 按当前命名空间作用域栈解析前缀字节切片对应的URI
// 入参: pfx 命名空间前缀字节切片
// 返回: string 对应的命名空间URI
func (s *xmlScanner) resolvePrefixBytes(pfx []byte) string {
	if len(pfx) == 3 && pfx[0] == 'x' && pfx[1] == 'm' && pfx[2] == 'l' {
		return "http://www.w3.org/XML/1998/namespace"
	}
	if len(pfx) == 5 && pfx[0] == 'x' && pfx[1] == 'm' && pfx[2] == 'l' && pfx[3] == 'n' && pfx[4] == 's' {
		return "http://www.w3.org/2000/xmlns/"
	}
	for i := len(s.nsStack) - 1; i >= 0; i-- {
		if bytes.Equal(s.nsStack[i].prefix, pfx) {
			return decodeXMLText(s.nsStack[i].uri)
		}
	}
	return ""
}

// resolvePrefix 按当前命名空间作用域栈解析前缀字符串对应的URI，空串解析默认命名空间
// 入参: prefix 命名空间前缀字符串
// 返回: string 对应的命名空间URI
func (s *xmlScanner) resolvePrefix(prefix string) string {
	if prefix == "xml" {
		return "http://www.w3.org/XML/1998/namespace"
	}
	if prefix == "xmlns" {
		return "http://www.w3.org/2000/xmlns/"
	}
	for i := len(s.nsStack) - 1; i >= 0; i-- {
		if len(s.nsStack[i].prefix) == len(prefix) && string(s.nsStack[i].prefix) == prefix {
			return decodeXMLText(s.nsStack[i].uri)
		}
	}
	return ""
}

// namespaceURI 返回当前标签名称对应的命名空间URI
// 返回: string 命名空间URI
func (s *xmlScanner) namespaceURI() string {
	return s.resolvePrefixBytes(xmlPrefixBytes(s.rawName))
}

// isLocal 判断当前标签本地名是否等于指定名称
// 入参: name 目标本地名称
// 返回: bool 是否匹配
func (s *xmlScanner) isLocal(name string) bool {
	return len(s.local) == len(name) && string(s.local) == name
}

// attrByLocal 按本地名查找当前元素的非命名空间声明属性原始字节切片
// 入参: local 属性本地名称
// 返回: []byte 属性原始值字节切片, bool 是否存在该属性
func (s *xmlScanner) attrByLocal(local string) ([]byte, bool) {
	for i := range s.attrs {
		pfx := xmlPrefixBytes(s.attrs[i].name)
		if len(pfx) == 5 && string(pfx) == "xmlns" {
			continue
		}
		if len(pfx) == 0 && len(s.attrs[i].name) == 5 && string(s.attrs[i].name) == "xmlns" && local != "xmlns" {
			continue
		}
		loc := xmlLocalNameBytes(s.attrs[i].name)
		if len(loc) == len(local) && string(loc) == local {
			return s.attrs[i].value, true
		}
	}
	return nil, false
}

// mcSupportsRequiresWith 使用自定义回调校验空格分隔的Requires前缀列表是否全部受支持
// 入参: requires 空格分隔的前缀列表字符串, supports 自定义命名空间支持判断回调
// 返回: bool 是否全部受支持
func (s *xmlScanner) mcSupportsRequiresWith(requires string, supports func(prefix, uri string) bool) bool {
	fields := strings.Fields(requires)
	if len(fields) == 0 {
		return false
	}
	if supports == nil {
		supports = mcKnownNamespaceSupported
	}
	for _, pfx := range fields {
		if !supports(pfx, s.resolvePrefix(pfx)) {
			return false
		}
	}
	return true
}

// scanAlternateContent 协商<mc:AlternateContent>分支并将首个命中的Choice或Fallback交由回调处理
// 入参: supports 自定义命名空间支持判断回调, onBranch 命中分支的处理回调
func (s *xmlScanner) scanAlternateContent(supports func(prefix, uri string) bool, onBranch func(sc *xmlScanner)) {
	if s.kind != xmlStart {
		return
	}
	acDepth := s.depth
	selected := false
	for s.next() {
		if s.kind == xmlEnd && s.depth == acDepth {
			return
		}
		if s.depth < acDepth {
			return
		}
		if s.depth != acDepth+1 || (s.kind != xmlStart && s.kind != xmlSelfClose) {
			continue
		}
		matched := false
		if !selected {
			if s.isLocal("Choice") {
				matched = s.mcSupportsRequiresWith(s.attrValue("Requires"), supports)
			} else if s.isLocal("Fallback") {
				matched = true
			}
		}
		if matched {
			selected = true
			branchDepth := s.depth
			if s.kind == xmlStart {
				if onBranch != nil {
					onBranch(s)
				}
				if !(s.kind == xmlEnd && s.depth == branchDepth) && s.depth >= branchDepth {
					for s.next() {
						if s.kind == xmlEnd && s.depth == branchDepth {
							break
						}
						if s.depth <= acDepth {
							return
						}
					}
				}
			}
			continue
		}
		if s.kind == xmlStart {
			s.skipElement()
		}
	}
}

// captureElementXML 捕获当前开始或自闭合标签对应的完整原始XML字节片段并消耗至该元素结束
// 返回: []byte 完整元素原始XML字节切片
func (s *xmlScanner) captureElementXML() []byte {
	if s.kind != xmlStart && s.kind != xmlSelfClose {
		return nil
	}
	start := s.tagStart
	if s.kind == xmlStart {
		s.skipElement()
	}
	if start < 0 || start > s.pos || s.pos > len(s.data) {
		return nil
	}
	return bytes.Clone(s.data[start:s.pos])
}

// attr 按属性名查找当前元素的原始属性字节切片（精确优先，无前缀时兼容本地名）
// 入参: name 属性名称
// 返回: []byte 属性原始值字节切片, bool 是否存在该属性
func (s *xmlScanner) attr(name string) ([]byte, bool) {
	for i := range s.attrs {
		if len(s.attrs[i].name) == len(name) && string(s.attrs[i].name) == name {
			return s.attrs[i].value, true
		}
	}
	if strings.IndexByte(name, ':') < 0 {
		for i := range s.attrs {
			loc := xmlLocalNameBytes(s.attrs[i].name)
			if len(loc) == len(name) && string(loc) == name {
				return s.attrs[i].value, true
			}
		}
	}
	return nil, false
}

// attrString 查找并实体解码当前元素的指定属性值
// 入参: name 属性名称
// 返回: string 解码后的属性值, bool 是否存在该属性
func (s *xmlScanner) attrString(name string) (string, bool) {
	v, ok := s.attr(name)
	if !ok {
		return "", false
	}
	return decodeXMLText(v), true
}

// attrValue 查找并实体解码当前元素的指定属性值，缺失返回空字符串
// 入参: name 属性名称
// 返回: string 解码后的属性值
func (s *xmlScanner) attrValue(name string) string {
	v, ok := s.attr(name)
	if !ok {
		return ""
	}
	return decodeXMLText(v)
}

// textValue 返回当前文本事件解码后的字符串（CDATA原样返回）
// 返回: string 解码后的文本字符串
func (s *xmlScanner) textValue() string {
	if s.inCDATA {
		return string(s.text)
	}
	return decodeXMLText(s.text)
}

// skipElement 跳过当前已进入的开始标签对应的整个子树
func (s *xmlScanner) skipElement() {
	if s.kind != xmlStart {
		return
	}
	depth := 1
	for depth > 0 && s.next() {
		switch s.kind {
		case xmlStart:
			depth++
		case xmlEnd:
			depth--
		}
	}
}

// readElementText 读取当前已进入开始标签内的全部合并解码文本并消耗至对应结束标签
// 返回: string 合并解码后的文本内容
func (s *xmlScanner) readElementText() string {
	if s.kind != xmlStart {
		return ""
	}
	var sb strings.Builder
	depth := 1
	for depth > 0 && s.next() {
		switch s.kind {
		case xmlStart:
			depth++
		case xmlEnd:
			depth--
		case xmlText:
			sb.WriteString(s.textValue())
		}
	}
	return sb.String()
}

// warmFromPackage 扫描源OPC包中已有媒体部件记录最大imageN序号防覆盖并登记按需内容哈希索引
// 入参: pkg 源OPC容器指针
func (p *opcMediaPool) warmFromPackage(pkg *opcPackage) {
	if p == nil || pkg == nil {
		return
	}
	for _, part := range pkg.listParts() {
		norm := normalizeOPCPartName(part)
		if norm == "" || (p.prefixLower != "" && !strings.HasPrefix(norm, p.prefixLower)) {
			continue
		}
		p.used[norm] = true
		rest := norm[len(p.prefixLower):]
		if strings.IndexByte(rest, '/') < 0 {
			dot := strings.LastIndexByte(rest, '.')
			if dot > 5 && strings.HasPrefix(rest, "image") {
				if n, err := strconv.Atoi(rest[5:dot]); err == nil && n >= p.nextIndex {
					p.nextIndex = n + 1
				}
			}
		}
		ext := strings.TrimPrefix(path.Ext(norm), ".")
		if ext != "" {
			if zf, ok := pkg.files[norm]; ok && zf != nil {
				p.pending = append(p.pending, opcMediaPending{part: part, ext: ext, zf: zf})
			}
		}
	}
}

// indexPendingFor 按需仅对同扩展名且未压缩字节数匹配的源包媒体计算SHA-256摘要
// 入参: ext 规范化小写扩展名, size 目标媒体字节长度
func (p *opcMediaPool) indexPendingFor(ext string, size uint64) {
	if len(p.pending) == 0 {
		return
	}
	remain := p.pending[:0]
	for _, item := range p.pending {
		if item.ext != ext || item.zf.UncompressedSize64 != size {
			remain = append(remain, item)
			continue
		}
		rc, err := item.zf.Open()
		if err != nil {
			continue
		}
		h := sha256.New()
		_, copyErr := io.Copy(h, rc)
		closeErr := rc.Close()
		if copyErr == nil && closeErr == nil {
			var sum [32]byte
			h.Sum(sum[:0])
			k := opcMediaKey{ext: item.ext, sum: sum}
			if _, exists := p.byHash[k]; !exists {
				p.byHash[k] = item.part
			}
		}
	}
	p.pending = remain
}

// add 按扩展名与SHA-256内容摘要严格去重并分配唯一OPC媒体部件路径
// 入参: ext 媒体文件扩展名（可带或不带前导点）, data 媒体原始字节内容
// 返回: string 规范OPC媒体部件路径, bool 是否为首次新增部件
func (p *opcMediaPool) add(ext string, data []byte) (partPath string, isNew bool) {
	normExt := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(ext), "."))
	if normExt == "" {
		normExt = "bin"
	}
	sum := sha256.Sum256(data)
	key := opcMediaKey{ext: normExt, sum: sum}
	if existing, ok := p.byHash[key]; ok {
		return existing, false
	}
	p.indexPendingFor(normExt, uint64(len(data)))
	if existing, ok := p.byHash[key]; ok {
		return existing, false
	}
	for {
		idx := p.nextIndex
		p.nextIndex++
		cand := p.prefix + "image" + strconv.Itoa(idx) + "." + normExt
		normCand := strings.ToLower(cand)
		if p.used[normCand] {
			continue
		}
		p.used[normCand] = true
		p.byHash[key] = cand
		return cand, true
	}
}
