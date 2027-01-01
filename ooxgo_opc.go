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
	"bufio"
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
	"encoding"
	"encoding/asn1"
	"encoding/base64"
	"encoding/binary"
	"errors"
	"fmt"
	"hash"
	"hash/crc32"
	"hash/maphash"
	"io"
	"math"
	"math/big"
	"net/url"
	"os"
	"path"
	"reflect"
	"runtime"
	"sort"
	"strconv"
	"strings"
	"sync"
	"sync/atomic"
	"time"
	"unicode/utf16"
	"unicode/utf8"
	"unsafe"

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
	relTypeVBAData              = "http://schemas.microsoft.com/office/2006/relationships/wordVbaData"
	relTypeVBASig               = "http://schemas.microsoft.com/office/2006/relationships/vbaProjectSignature"
	relTypeSlide                = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/slide"
	relTypeThumbnail            = "http://schemas.openxmlformats.org/package/2006/relationships/metadata/thumbnail"
	relTypeOLEObject            = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject"
	relTypePackage              = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/package"
	relTypePrinterSettings      = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/printerSettings"
	relTypeFontTable            = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/fontTable"
	relTypeXLMacroSheet         = "http://schemas.microsoft.com/office/2006/relationships/xlMacrosheet"
	relTypeXLIntlMacroSheet     = "http://schemas.microsoft.com/office/2006/relationships/xlIntlMacrosheet"
	relTypeXLDialogSheet        = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/dialogsheet"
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
	ctWordTemplate              = "application/vnd.openxmlformats-officedocument.wordprocessingml.template.main+xml"
	ctWordMacro                 = "application/vnd.ms-word.document.macroEnabled.main+xml"
	ctWordMacroTemplate         = "application/vnd.ms-word.template.macroEnabledTemplate.main+xml"
	ctExcelMain                 = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
	ctExcelMacro                = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
	ctExcelTemplate             = "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"
	ctExcelMacroTemplate        = "application/vnd.ms-excel.template.macroEnabled.main+xml"
	ctExcelAddin                = "application/vnd.ms-excel.addin.macroEnabled.main+xml"
	ctPPTMain                   = "application/vnd.openxmlformats-officedocument.presentationml.presentation.main+xml"
	ctPPTTemplate               = "application/vnd.openxmlformats-officedocument.presentationml.template.main+xml"
	ctPPTShow                   = "application/vnd.openxmlformats-officedocument.presentationml.slideshow.main+xml"
	ctPPTMacro                  = "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml"
	ctPPTMacroTemplate          = "application/vnd.ms-powerpoint.template.macroEnabled.main+xml"
	ctPPTMacroShow              = "application/vnd.ms-powerpoint.slideshow.macroEnabled.main+xml"
	ctPPTAddin                  = "application/vnd.ms-powerpoint.addin.macroEnabled.main+xml"
	ctPPTSlide                  = "application/vnd.openxmlformats-officedocument.presentationml.slide+xml"
	ctPPTMacroSlide             = "application/vnd.ms-powerpoint.slide.macroEnabled.main+xml"
	opcRelTransformURI          = "http://schemas.openxmlformats.org/package/2006/RelationshipTransform"
	xmlNSURI                    = "http://www.w3.org/XML/1998/namespace"
	xmlDSigNS                   = "http://www.w3.org/2000/09/xmldsig#"
	xmlC14N10URI                = "http://www.w3.org/TR/2001/REC-xml-c14n-20010315"
	xmlDSigObjectTypeURI        = "http://www.w3.org/2000/09/xmldsig#Object"
	nsOPCXMLDSig                = "http://schemas.openxmlformats.org/package/2006/digital-signature"
	nsMSDigSig                  = "http://schemas.microsoft.com/office/2006/digsig"
	nsXAdES                     = "http://uri.etsi.org/01903/v1.3.2#"
	nsXAdES141                  = "http://uri.etsi.org/01903/v1.4.1#"
	xadesSignedPropsTypeURI     = "http://uri.etsi.org/01903#SignedProperties"
	nsMIPLabelMetadata          = "http://schemas.microsoft.com/office/2020/mipLabelMetadata"
	xmlEnvelopedSigURI          = "http://www.w3.org/2000/09/xmldsig#enveloped-signature"
)

// OOXML常用度量单位换算、OPC读取解压与XML解析安全上限常量
const (
	emuPerPt                              = 12700.0
	twipsPerPt                            = 20.0
	halfPtPerPt                           = 2.0
	opcReadPartMaxInitCap                 = 4 << 20
	opcMaxEntriesDefault                  = 100000
	opcMaxPartBytesDefault                = int64(512 << 20)
	opcMaxTotalBytesDefault               = int64(2 << 30)
	opcMaxRelsBytesDefault                = int64(128 << 20)
	opcStreamBombFloorBytes               = int64(2 << 30)
	opcStreamMaxInflateRatio              = int64(256)
	xmlStrictAttrLinearLimit              = 16
	c14nMaxDepth                          = 1024
	c14nMaxNodesDefault                   = 2000000
	opcOverlapMinLimitBytes               = int64(4 << 20)
	opcOverlapLazyEntryThreshold          = 32
	opcOverlapLazyDecompRatioDiv          = 2
	opcParallelCompMinEntries             = 4
	opcParallelCompMinBytes               = 256 << 10
	opcParallelCompBytesPerWorker         = 64 << 10
	opcParallelCompMaxWorkers             = 8
	opcFlateScratchMaxCap                 = 256 << 10
	opcBufWriterSize                      = 128 * 1024
	asn1MaxOctetDepth                     = 64
	xmlScannerMaxDepth                    = 4096
	xmlScannerMaxNSStack                  = 8192
	xadesC14NCacheMaxEntries              = 256
	xadesC14NCacheMaxBytes                = 4 << 20
	xadesMaxTimestampTokensDefault        = 64
	opcZipSigLFH                   uint32 = 0x04034b50
	opcZipSigCD                    uint32 = 0x02014b50
	opcZipSigZIP64EOCD             uint32 = 0x06064b50
	opcZipSigZIP64Loc              uint32 = 0x07064b50
	opcZipEOCDMinLen                      = 22
	opcZipEOCDMaxComment                  = 65535
	opcZip64LocLen                        = 20
	opcZip64EOCDMin                       = 56
	opcZipCDHeaderLen                     = 46
	opcZipLFHHeaderLen                    = 30
	opcZipCreatorFAT               uint16 = 0
	opcZipCreatorUnix              uint16 = 3
	opcZipCreatorNTFS              uint16 = 11
	opcZipCreatorVFAT              uint16 = 14
	opcZipCreatorMacOS             uint16 = 19
	opcZipExtraIDZIP64             uint16 = 0x0001
	opcZipUint16Max                       = (1 << 16) - 1
	opcZipUint32Max                       = (1 << 32) - 1
	opcZipMaxCDReadSize                   = 256 << 20
	opcFastZipDataOffsetChunkBits         = 10
	opcFastZipDataOffsetChunkSize         = 1 << opcFastZipDataOffsetChunkBits
	opcFastZipDataOffsetChunkMask         = opcFastZipDataOffsetChunkSize - 1
	opcFastZipInlineMaxCompSize           = 64 << 10
	opcFastZipLFHExtraSlack               = 64
	opcFastZipCopyBufSize                 = 64 << 10
)

// OPC容器条目数、吊销标识错误、默认确定性时间戳及安全上限变量
var (
	// ErrRevocationNotChecked 表示未找到可核验的离线吊销证据且未强制要求吊销检查
	ErrRevocationNotChecked = errors.New("revocation not checked")
	// ErrCertRevoked 表示证书已被CRL或OCSP明确吊销
	ErrCertRevoked = errors.New("certificate revoked")
	// ErrRevocationUnknown 表示证书吊销状态未知或证据缺失/不可用/校验异常
	ErrRevocationUnknown = errors.New("revocation status unknown")
	// ErrRevocationIssuerMissing 表示未能找到合法直接CA颁发者以核验吊销状态
	ErrRevocationIssuerMissing  = errors.New("revocation issuer missing")
	errOCSPResponderRevoked     = errors.New("OCSP responder certificate revoked")
	errDeltaCRLNotSupported     = errors.New("delta CRL not supported")
	defaultDeterministicModTime = time.Date(2000, 1, 1, 0, 0, 0, 0, time.UTC)
	opcMaxEntries               = opcMaxEntriesDefault
	opcMaxPartBytes             = opcMaxPartBytesDefault
	opcMaxTotalBytes            = opcMaxTotalBytesDefault
	opcMaxStreamPartBytes       = int64(0)
	opcMaxRelsBytes             = opcMaxRelsBytesDefault
	c14nMaxNodes                = c14nMaxNodesDefault
	xadesMaxTimestampTokens     = xadesMaxTimestampTokensDefault
	opcRawCompBufPool           = sync.Pool{
		New: func() any {
			return new([]byte)
		},
	}
	opcRawCopyBufPool = sync.Pool{
		New: func() any {
			b := make([]byte, opcFastZipCopyBufSize)
			return &b
		},
	}
	xmlScannerPool = sync.Pool{
		New: func() any {
			return &xmlScanner{}
		},
	}
)

// OPC容器媒体魔数、CMS时间戳OID与OOXML Strict命名空间映射
var (
	oidCMSSignedData     = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 7, 2}
	oidTSTInfo           = asn1.ObjectIdentifier{1, 2, 840, 113549, 1, 9, 16, 1, 4}
	oidOCSPBasicResponse = asn1.ObjectIdentifier{1, 3, 6, 1, 5, 5, 7, 48, 1, 1}
	oidOCSPNoCheck       = asn1.ObjectIdentifier{1, 3, 6, 1, 5, 5, 7, 48, 1, 5}
	oidInvalidityDate    = asn1.ObjectIdentifier{2, 5, 29, 24}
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
	strictNamespaceMap   = map[string]string{
		"http://schemas.openxmlformats.org/wordprocessingml/2006/main":              "http://purl.oclc.org/ooxml/wordprocessingml/main",
		"http://schemas.openxmlformats.org/spreadsheetml/2006/main":                 "http://purl.oclc.org/ooxml/spreadsheetml/main",
		"http://schemas.openxmlformats.org/presentationml/2006/main":                "http://purl.oclc.org/ooxml/presentationml/main",
		"http://schemas.openxmlformats.org/drawingml/2006/main":                     "http://purl.oclc.org/ooxml/drawingml/main",
		"http://schemas.openxmlformats.org/drawingml/2006/table":                    "http://purl.oclc.org/ooxml/drawingml/table",
		"http://schemas.openxmlformats.org/drawingml/2006/chart":                    "http://purl.oclc.org/ooxml/drawingml/chart",
		"http://schemas.openxmlformats.org/drawingml/2006/chartDrawing":             "http://purl.oclc.org/ooxml/drawingml/chartDrawing",
		"http://schemas.openxmlformats.org/drawingml/2006/diagram":                  "http://purl.oclc.org/ooxml/drawingml/diagram",
		"http://schemas.openxmlformats.org/drawingml/2006/picture":                  "http://purl.oclc.org/ooxml/drawingml/picture",
		"http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing":    "http://purl.oclc.org/ooxml/drawingml/wordprocessingDrawing",
		"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing":       "http://purl.oclc.org/ooxml/drawingml/spreadsheetDrawing",
		"http://schemas.openxmlformats.org/drawingml/2006/lockedCanvas":             "http://purl.oclc.org/ooxml/drawingml/lockedCanvas",
		"http://schemas.openxmlformats.org/drawingml/2006/compatibility":            "http://purl.oclc.org/ooxml/drawingml/compatibility",
		"http://schemas.openxmlformats.org/officeDocument/2006/relationships":       "http://purl.oclc.org/ooxml/officeDocument/relationships",
		"http://schemas.openxmlformats.org/officeDocument/2006/math":                "http://purl.oclc.org/ooxml/officeDocument/math",
		"http://schemas.openxmlformats.org/officeDocument/2006/extended-properties": "http://purl.oclc.org/ooxml/officeDocument/extended-properties",
		"http://schemas.openxmlformats.org/officeDocument/2006/custom-properties":   "http://purl.oclc.org/ooxml/officeDocument/custom-properties",
		"http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes":      "http://purl.oclc.org/ooxml/officeDocument/docPropsVTypes",
		"http://schemas.openxmlformats.org/officeDocument/2006/bibliography":        "http://purl.oclc.org/ooxml/officeDocument/bibliography",
		"http://schemas.openxmlformats.org/officeDocument/2006/customXml":           "http://purl.oclc.org/ooxml/officeDocument/customXml",
		"http://schemas.openxmlformats.org/officeDocument/2006/sharedTypes":         "http://purl.oclc.org/ooxml/officeDocument/sharedTypes",
		"http://schemas.openxmlformats.org/officeDocument/2006/characteristics":     "http://purl.oclc.org/ooxml/officeDocument/characteristics",
		"http://schemas.openxmlformats.org/schemaLibrary/2006/main":                 "http://purl.oclc.org/ooxml/schemaLibrary/main",
	}
	validCustomPropVTTypes = map[string]bool{
		"lpwstr":   true,
		"lpstr":    true,
		"bstr":     true,
		"i1":       true,
		"i2":       true,
		"i4":       true,
		"i8":       true,
		"int":      true,
		"ui1":      true,
		"ui2":      true,
		"ui4":      true,
		"ui8":      true,
		"uint":     true,
		"r4":       true,
		"r8":       true,
		"decimal":  true,
		"bool":     true,
		"filetime": true,
		"date":     true,
		"cy":       true,
		"error":    true,
		"clsid":    true,
		"blob":     true,
		"oblob":    true,
		"empty":    true,
		"null":     true,
	}
	opcBufWriterPool = sync.Pool{
		New: func() any {
			return bufio.NewWriterSize(io.Discard, opcBufWriterSize)
		},
	}
)

// DocumentCustomProperty 表示OOXML文档自定义属性条目（docProps/custom.xml）
type DocumentCustomProperty struct {
	Name     string
	Type     string
	Value    any
	FormatID string
}

// DocumentProperties 表示OOXML文档核心、扩展与自定义元数据属性
type DocumentProperties struct {
	Title          string
	Subject        string
	Creator        string
	Keywords       string
	Description    string
	LastModifiedBy string
	Created        string
	Modified       string
	Category       string
	ContentStatus  string
	Revision       string
	Identifier     string
	Language       string
	Version        string
	Application    string
	Company        string
	Manager        string
	Template       string
	AppVersion     string
	Pages          int
	Words          int
	Characters     int
	Lines          int
	Paragraphs     int
	Slides         int
	Notes          int
	HiddenSlides   int
	Custom         []DocumentCustomProperty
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

// SensitivityLabel 描述Microsoft Information Protection(MIP)文档敏感度标签元数据
type SensitivityLabel struct {
	ID            string
	Name          string
	SiteID        string
	Enabled       bool
	SetDate       string
	Method        string
	ContentBits   int
	ActionID      string
	ParentID      string
	ParentName    string
	Removed       bool
	Justification string
}

// DigitalSignatureInfo 表示OPC包内单个XML-DSig/XAdES数字签名的元数据、证书链、吊销与密码学验签结果
type DigitalSignatureInfo struct {
	PartPath           string
	SignatureID        string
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
	XAdESLevel         string
	SetupID            string
	SignatureImage     []byte
	RevocationChecked  bool
	RevocationErr      error
}

// DigitalSignatureOptions 配置ECMA-376 Part 2 XML-DSig与XAdES全级别数字签名签发参数
type DigitalSignatureOptions struct {
	Signer               crypto.Signer
	Certificates         []*x509.Certificate
	Hash                 crypto.Hash
	UsePSS               bool
	SignTime             time.Time
	Comments             string
	CommitmentType       string
	SignatureID          string
	SignatureImage       []byte
	SetupID              string
	SignatureProviderID  string
	SignatureText        string
	PolicyID             string
	PolicyHash           []byte
	PolicyHashAlgorithm  crypto.Hash
	TimestampFunc        func(ctx context.Context, imprint []byte, hash crypto.Hash) ([]byte, error)
	EncapsulatedCerts    [][]byte
	EncapsulatedCRLs     [][]byte
	EncapsulatedOCSPs    [][]byte
	RefsTimestampFunc    func(ctx context.Context, imprint []byte, hash crypto.Hash) ([]byte, error)
	ArchiveTimestampFunc func(ctx context.Context, imprint []byte, hash crypto.Hash) ([]byte, error)
}

// RevocationCheckRequest 封装数字签名吊销校验回调所需的证书、证书链、内嵌证据、签名时间、时间戳时间与XAdES级别上下文
type RevocationCheckRequest struct {
	Cert          *x509.Certificate
	Chain         []*x509.Certificate
	EmbeddedCRLs  [][]byte
	EmbeddedOCSPs [][]byte
	SigningTime   *time.Time
	TimestampTime *time.Time
	XAdESLevel    string
}

// RevocationCheckFunc 定义XML-DSig/XAdES数字签名证书链吊销校验回调函数类型
type RevocationCheckFunc func(ctx context.Context, req RevocationCheckRequest) error

// DigitalSignatureVerifyOptions 配置XML-DSig/XAdES数字签名验证、证书链信任校验与CRL/OCSP吊销检查参数
type DigitalSignatureVerifyOptions struct {
	X509             *x509.VerifyOptions
	VerifyRevocation RevocationCheckFunc
}

// OfflineRevocationOptions 配置RFC 5280 CRL与RFC 6960 OCSP离线吊销校验器参数
type OfflineRevocationOptions struct {
	CRLs            [][]byte
	OCSPResponses   [][]byte
	ExtraCerts      []*x509.Certificate
	VerifyTime      *time.Time
	ForceVerifyTime bool
	MaxAge          time.Duration
	Required        bool
}

// XAdESUpgradeOptions 配置将已有XML-DSig/XAdES数字签名无损升级至XAdES-T/C/X/XL/A级别所需参数
type XAdESUpgradeOptions struct {
	SignatureID          string
	Hash                 crypto.Hash
	TimestampFunc        func(ctx context.Context, imprint []byte, hash crypto.Hash) ([]byte, error)
	EncapsulatedCerts    [][]byte
	EncapsulatedCRLs     [][]byte
	EncapsulatedOCSPs    [][]byte
	RefsTimestampFunc    func(ctx context.Context, imprint []byte, hash crypto.Hash) ([]byte, error)
	ArchiveTimestampFunc func(ctx context.Context, imprint []byte, hash crypto.Hash) ([]byte, error)
}

// OPCPackage 表示独立可读可写且支持未修改条目零解压直通复制的OPC文档容器
type OPCPackage struct {
	mu                     sync.RWMutex
	srcPkg                 *opcPackage
	file                   *os.File
	decCloser              io.Closer
	closed                 bool
	parts                  map[string]*opcEditablePart
	defaults               map[string]string
	rels                   map[string]*opcEditableRels
	preserveRawCT          bool
	preserveRawInvalidRels bool
	zipNormalized          bool
}

// opcFastZipEntry 描述单个无GC指针的只读OPC ZIP文件索引项
type opcFastZipEntry struct {
	rawNameOff uint32
	rawNameLen uint32
	keyOff     uint32
	keyLen     uint32
	cdOff      uint32
	method     uint16
	flags      uint16
	modTime    uint16
	modDate    uint16
	crc32      uint32
	compSize   uint64
	uncompSize uint64
	lfhOffset  int64
	hash       uint64
	isDir      bool
}

// opcFastZipDataOffsetChunk 保存固定大小分块的惰性LFH数据体起始偏移缓存
type opcFastZipDataOffsetChunk [opcFastZipDataOffsetChunkSize]atomic.Int64

// opcFastZipDirectoryEnd 描述解析完成的标准或ZIP64 EOCD元数据
type opcFastZipDirectoryEnd struct {
	dirRecords uint64
	dirSize    int64
	dirOffset  int64
	comment    string
	zip64      bool
}

// opcFastZipReader 是专用于OPC容器的零反射无GC指针高速只读惰性ZIP索引器
type opcFastZipReader struct {
	r                io.ReaderAt
	size             int64
	baseOffset       int64
	cdStart          int64
	cdSize           int64
	comment          string
	seed             maphash.Seed
	rawNameArena     string
	keyArena         string
	entries          []opcFastZipEntry
	dataOffsetChunks []atomic.Pointer[opcFastZipDataOffsetChunk]
	slots            []uint32
	slotMask         uint32
	duplicateEntries []string
	minPhysical      uint64
	minOverflow      bool
}

// opcFastZipStoreReader 为方法0 Store条目提供零中间SectionReader直接偏移读取与CRC32长度校验流
type opcFastZipStoreReader struct {
	r        io.ReaderAt
	off      int64
	rem      int64
	wantCRC  uint32
	wantSize uint64
	gotCRC   uint32
	gotSize  uint64
	closed   bool
}

// opcFastZipDeflateReader 为方法8 Deflate条目提供池化Flate解压与CRC32长度校验流
type opcFastZipDeflateReader struct {
	flate    *gfxgo.FlateReader
	wantCRC  uint32
	wantSize uint64
	gotCRC   uint32
	gotSize  uint64
	closed   bool
}

// opcEditablePart 保存OPCPackage中单个可读写部件的数据、内容类型与零解压源条目引用
type opcEditablePart struct {
	name        string
	contentType string
	hasOverride bool
	data        []byte
	rawFile     *zip.File
	rawZip      *opcFastZipReader
	rawIdx      int
	modified    bool
}

// opcEditableRels 保存OPCPackage中单个源部件的关系列表与零解压源条目引用
type opcEditableRels struct {
	sourcePart string
	rels       []opcRel
	rawFile    *zip.File
	rawZip     *opcFastZipReader
	rawIdx     int
	modified   bool
	deleted    bool
}

// opcRel 表示OPC部件关系条目
type opcRel struct {
	ID         string
	Type       string
	Target     string
	TargetMode string
}

// opcDecompTracker 按独特部件记录解压高水位峰值以防止ZIP Bomb且不因反复读取同一部件导致实例报废
type opcDecompTracker struct {
	mu        sync.Mutex
	limit     int64
	errPrefix string
	totalPeak int64
	partPeaks map[string]int64
}

// opcOverlapRange 记录单个ZIP条目在底层归档中的物理数据偏移区间
type opcOverlapRange struct {
	partKey string
	start   int64
	end     int64
}

// opcOverlapTracker 并发安全追踪ZIP物理数据区间以检测不同条目引用重叠数据偏移的放大炸弹
type opcOverlapTracker struct {
	mu             sync.Mutex
	maxEnd         int64
	seenKeys       map[string]opcOverlapRange
	overlappedKeys map[string]bool
	ranges         []opcOverlapRange
	detected       bool
	prescanned     bool
	prescanDone    chan struct{}
	pendingFastZip *opcFastZipReader
	pendingRawSize int64
}

// opcPackage 表示基于ZIP的只读OPC文档容器
type opcPackage struct {
	fastZip             *opcFastZipReader
	files               map[string]*zip.File
	rawSize             int64
	hasExplicitMaxTotal bool
	duplicateEntries    []string
	warning             WarningFunc
	strict              bool
	rawLimits           ContainerLimits
	rawMaxEntries       int
	rawMaxPartBytes     int64
	maxPartBytes        int64
	maxTotalBytes       int64
	maxStreamBytes      int64
	maxRelsBytes        int64
	maxDepth            int
	totalTracker        opcDecompTracker
	relsTracker         opcDecompTracker
	streamTracker       opcDecompTracker
	overlapTracker      opcDecompTracker
	overlapDet          opcOverlapTracker
	relsMu              sync.RWMutex
	relsCache           map[string]map[string]opcRel
	relsOrderCache      map[string][]opcRel
	ctOnce              sync.Once
	contentTypes        map[string]string
	defaultTypes        map[string]string
	propsOnce           sync.Once
	props               DocumentProperties
	propsErr            error
	sigPartsOnce        sync.Once
	sigParts            map[string]bool
	strictOnce          sync.Once
	isStrict            bool
}

// opcWriterPart 表示待写入OPC容器的单个部件
type opcWriterPart struct {
	name         string
	contentType  string
	data         []byte
	rawFile      *zip.File
	rawZip       *opcFastZipReader
	rawIdx       int
	rawFileBound bool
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
	fz   *opcFastZipReader
	fidx int
}

// opcMediaPool 提供OOXML容器内跨部件复用的媒体路径分配与按内容哈希严格去重池
type opcMediaPool struct {
	prefix            string
	prefixLower       string
	nextIndex         int
	srcRawSize        int64
	hasSrcLimits      bool
	srcMaxPartBytes   int64
	srcMaxStreamBytes int64
	lazyPkg           *opcPackage
	warmed            bool
	byHash            map[opcMediaKey]string
	used              map[string]bool
	pending           []opcMediaPending
}

// opcPreparedEntry 保存opcWriter并发预压缩与有序写出阶段的单条ZIP归档条目
type opcPreparedEntry struct {
	name        string
	payload     []byte
	rawFile     *zip.File
	rawZip      *opcFastZipReader
	rawIdx      int
	contentType string
	method      uint16
	crc         uint32
	comp        []byte
	compDone    bool
	err         error
}

// opcWriter 表示高速流式OPC容器写出器
type opcWriter struct {
	parts                []opcWriterPart
	partIndex            map[string]int
	defaults             map[string]string
	rootRels             []opcRel
	partRels             map[string][]opcRel
	hasProps             bool
	props                DocumentProperties
	compressionLevel     int
	extraApplied         bool
	strictConformance    bool
	deterministic        bool
	deterministicModTime time.Time
	stripPrinterSettings bool
	stripExternalLinks   bool
	srcRawSize           int64
	srcMaxPartBytes      int64
	srcMaxTotalBytes     int64
	srcMaxStreamBytes    int64
	srcMaxDepth          int
	hasSrcLimits         bool
	maxMemoryBytes       int64
	explicitExtraParts   map[string]bool
	err                  error
}

// pooledFlateReadCloser 封装池化FlateReader以提供并发安全读取与幂等归还
type pooledFlateReadCloser struct {
	mu     sync.Mutex
	fr     *gfxgo.FlateReader
	closed bool
}

// pooledFlateWriteCloser 封装池化FlateWriter以提供并发安全写入与幂等归还
type pooledFlateWriteCloser struct {
	mu     sync.Mutex
	fw     *gfxgo.FlateWriter
	closed bool
}

// opcLimitedReadCloser 封装OPC部件只读解压流并强制执行单部件与跨独特部件峰值解压安全上限
type opcLimitedReadCloser struct {
	mu                 sync.Mutex
	rc                 io.ReadCloser
	partKey            string
	hasPartLimit       bool
	partLimit          int64
	readSoFar          int64
	total              *opcDecompTracker
	extraTotal         *opcDecompTracker
	thirdTotal         *opcDecompTracker
	lazyOverlapDet     *opcOverlapTracker
	lazyOverlapTracker *opcDecompTracker
	exceededErr        error
	closed             bool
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

// xmlScanner 提供面向OOXML热路径的零反射字节流XML扫描器（支持可选单遍严格XML 1.0语法规范校验）
type xmlScanner struct {
	data              []byte
	pos               int
	tagStart          int
	depth             int
	nsMaxDepth        int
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
	maxDepth          int
	maxNSStack        int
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
	maxDepth  int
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
	hasURI       bool
	transforms   []xmlDSigTransform
	digestMethod string
	digestValue  string
}

// xadesValueDigestCache 按哈希算法与候选值索引懒缓存XAdES证书与吊销原始DER摘要以消除重复哈希
type xadesValueDigestCache struct {
	values  [][]byte
	byHash  map[crypto.Hash][][]byte
	buckets map[crypto.Hash]map[string][]int
}

// xadesC14NCacheKey 表示XAdES多时间戳前序节点C14N字节缓存键
type xadesC14NCacheKey struct {
	node   *c14nNode
	spec   c14nSpec
	incKey string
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

// xadesIssuerSerial 映射RFC 5035 SigningCertificateV2中的IssuerSerial ASN.1结构
type xadesIssuerSerial struct {
	Issuer       []asn1.RawValue `asn1:"sequence"`
	SerialNumber *big.Int
}

// xadesCertDigestRef 保存已解析的XAdES SigningCertificate(V2)证书摘要校验项
type xadesCertDigestRef struct {
	digestMethod string
	digestValue  string
}

// xadesVerifyState 汇总签名XML中经过密码学与摘要校验后的XAdES真实级别状态与内嵌吊销数据
type xadesVerifyState struct {
	signedPropsCovered    bool
	hasVerifiedPolicyID   bool
	sigTimeStampValid     bool
	refsValid             bool
	sigAndRefsTSValid     bool
	hasSigAndRefsTSFailed bool
	valuesValid           bool
	archiveLTReady        bool
	archiveTSValid        bool
	hasExtraTSFailed      bool
	encapsulatedCerts     []*x509.Certificate
	encapsulatedCRLs      [][]byte
	encapsulatedOCSPs     [][]byte
}

// opcExtractedMedia 描述OPC容器内提取的内嵌音视频媒体或OLE附件元数据与原始载荷
type opcExtractedMedia struct {
	path        string
	name        string
	kind        string
	contentType string
	data        []byte
	usedBy      []string
}

// crlDistPointName 保存经规范化后的RFC 5280分布点名称标识
type crlDistPointName struct {
	tag int
	key string
}

// offlineCRLResult 保存单份离线CRL经签名、扩展、分区与吊销列表评估后的结构化结果
type offlineCRLResult struct {
	status              string
	isDelta             bool
	deltaRemovedFromCRL bool
	deltaRemoveTime     time.Time
	revokedHold         bool
	validIssuerSig      bool
	thisUpdate          time.Time
	nextUpdate          time.Time
	crlNumber           *big.Int
	baseCRLNumber       *big.Int
	scopeKey            string
	dpScopeKey          string
	err                 error
}

// offlineCRLScopeState 保存同一CA与同一分区范围内的最高有效CRL与最高失败CRL版本状态
type offlineCRLScopeState struct {
	hasGoodVer    bool
	bestGoodTU    time.Time
	bestGoodNum   *big.Int
	hasFailVer    bool
	latestFailTU  time.Time
	latestFailNum *big.Int
	latestFailErr error
	superseded    bool
}

// Sign 对指定OPC文档包追加签发一条合规ECMA-376 Part 2 XML-DSig数字签名并写出至目标流
// 入参: r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, opts 数字签名签发配置, limits 可选容器安全限额配置
// 返回: error 签发或写出错误
func Sign(r io.ReaderAt, size int64, w io.Writer, opts DigitalSignatureOptions, limits ...ContainerLimits) error {
	return SignContext(context.Background(), r, size, w, opts, limits...)
}

// SignContext 携带上下文对指定OPC文档包追加签发一条合规ECMA-376 Part 2 XML-DSig数字签名（支持多签名叠加）
// 入参: ctx 取消上下文, r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, opts 数字签名签发配置, limits 可选容器安全限额配置
// 返回: error 签发、写出或取消错误
func SignContext(ctx context.Context, r io.ReaderAt, size int64, w io.Writer, opts DigitalSignatureOptions, limits ...ContainerLimits) error {
	var lim ContainerLimits
	if len(limits) > 0 {
		lim = limits[0]
	}
	return signOPCPackageMultiWithOptions(ctx, r, size, w, []DigitalSignatureOptions{opts}, flate.DefaultCompression, false, false, time.Time{}, lim)
}

// SignMulti 对指定OPC文档包一次性追加签发多条XML-DSig/XAdES数字签名而不破坏既有签名
// 入参: r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, sigs 待追加签发的多条签名配置列表, limits 可选容器安全限额配置
// 返回: error 签发或写出错误
func SignMulti(r io.ReaderAt, size int64, w io.Writer, sigs []DigitalSignatureOptions, limits ...ContainerLimits) error {
	return SignMultiContext(context.Background(), r, size, w, sigs, limits...)
}

// SignMultiContext 携带上下文对指定OPC文档包一次性追加签发多条XML-DSig/XAdES数字签名而不破坏既有签名
// 入参: ctx 取消上下文, r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, sigs 待追加签发的多条签名配置列表, limits 可选容器安全限额配置
// 返回: error 签发、写出或取消错误
func SignMultiContext(ctx context.Context, r io.ReaderAt, size int64, w io.Writer, sigs []DigitalSignatureOptions, limits ...ContainerLimits) error {
	var lim ContainerLimits
	if len(limits) > 0 {
		lim = limits[0]
	}
	return signOPCPackageMultiWithOptions(ctx, r, size, w, sigs, flate.DefaultCompression, false, false, time.Time{}, lim)
}

// SignBytes 对OPC文档字节切片追加签发一条XML-DSig/XAdES数字签名并返回签名后的字节切片
// 入参: data 源OPC文档字节切片, opts 数字签名签发配置, limits 可选容器安全限额配置
// 返回: []byte 签名后的文档字节切片, error 签发或写出错误
func SignBytes(data []byte, opts DigitalSignatureOptions, limits ...ContainerLimits) ([]byte, error) {
	return SignBytesContext(context.Background(), data, opts, limits...)
}

// SignBytesContext 携带上下文对OPC文档字节切片追加签发一条XML-DSig/XAdES数字签名并返回签名后的字节切片
// 入参: ctx 取消上下文, data 源OPC文档字节切片, opts 数字签名签发配置, limits 可选容器安全限额配置
// 返回: []byte 签名后的文档字节切片, error 签发、写出或取消错误
func SignBytesContext(ctx context.Context, data []byte, opts DigitalSignatureOptions, limits ...ContainerLimits) ([]byte, error) {
	var out bytes.Buffer
	if err := SignContext(ctx, bytes.NewReader(data), int64(len(data)), &out, opts, limits...); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// SignMultiBytes 对OPC文档字节切片一次性追加签发多条XML-DSig/XAdES数字签名而不破坏既有签名
// 入参: data 源OPC文档字节切片, sigs 待追加签发的多条签名配置列表, limits 可选容器安全限额配置
// 返回: []byte 签名后的文档字节切片, error 签发或写出错误
func SignMultiBytes(data []byte, sigs []DigitalSignatureOptions, limits ...ContainerLimits) ([]byte, error) {
	return SignMultiBytesContext(context.Background(), data, sigs, limits...)
}

// SignMultiBytesContext 携带上下文对OPC文档字节切片一次性追加签发多条XML-DSig/XAdES数字签名而不破坏既有签名
// 入参: ctx 取消上下文, data 源OPC文档字节切片, sigs 待追加签发的多条签名配置列表, limits 可选容器安全限额配置
// 返回: []byte 签名后的文档字节切片, error 签发、写出或取消错误
func SignMultiBytesContext(ctx context.Context, data []byte, sigs []DigitalSignatureOptions, limits ...ContainerLimits) ([]byte, error) {
	var out bytes.Buffer
	if err := SignMultiContext(ctx, bytes.NewReader(data), int64(len(data)), &out, sigs, limits...); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// signOPCPackageWithCompressionLevel 携带可选DEFLATE压缩级别对OPC包追加签发单条XML-DSig数字签名
// 入参: ctx 取消上下文, r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, opts 数字签名签发配置, compLevel 目标DEFLATE压缩级别, hasCompLevel 是否显式指定压缩级别
// 返回: error 签发、写出或取消错误
func signOPCPackageWithCompressionLevel(ctx context.Context, r io.ReaderAt, size int64, w io.Writer, opts DigitalSignatureOptions, compLevel int, hasCompLevel bool) error {
	return signOPCPackageMulti(ctx, r, size, w, []DigitalSignatureOptions{opts}, compLevel, hasCompLevel)
}

// signOPCPackageMulti 单次解包与单次写出完成多条ECMA-376 Part 2 XML-DSig数字签名叠加并透传DEFLATE压缩级别
// 入参: ctx 取消上下文, r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, sigs 待追加签名配置列表, compLevel 目标DEFLATE压缩级别, hasCompLevel 是否显式指定压缩级别
// 返回: error 签发、写出或取消错误
func signOPCPackageMulti(ctx context.Context, r io.ReaderAt, size int64, w io.Writer, sigs []DigitalSignatureOptions, compLevel int, hasCompLevel bool) error {
	return signOPCPackageMultiWithOptions(ctx, r, size, w, sigs, compLevel, hasCompLevel, false, time.Time{}, ContainerLimits{})
}

// signOPCPackageMultiWithOptions 支持确定性修改时间、稳定部件排序与容器限额配置的多条XML-DSig数字签名叠加写出
// 入参: ctx 取消上下文, r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, sigs 待追加签名配置列表, compLevel 目标DEFLATE压缩级别, hasCompLevel 是否显式指定压缩级别, deterministic 是否启用确定性打包, modTime 确定性修改时间, limits 打开源包容器限额
// 返回: error 签发、写出或取消错误
func signOPCPackageMultiWithOptions(ctx context.Context, r io.ReaderAt, size int64, w io.Writer, sigs []DigitalSignatureOptions, compLevel int, hasCompLevel bool, deterministic bool, modTime time.Time, limits ContainerLimits) error {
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
	pkg, err := openOPCWithLimits(r, size, limits)
	if err != nil {
		if errors.Is(err, ErrLimitExceeded) {
			return err
		}
		return fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	if len(pkg.duplicateEntries) > 0 {
		return fmt.Errorf("%w: duplicate or case-conflicting zip entry %q", ErrUnsupportedFormat, pkg.duplicateEntries[0])
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	originPath := "_xmlsignatures/origin.sigs"
	hasOriginRel := false
	if originRel, ok := pkg.firstRelByType("", relTypeDigSigOrigin); ok && !strings.EqualFold(originRel.TargetMode, "External") {
		if target := pkg.resolveTarget("", originRel.Target); target != "" {
			if orig := pkg.partOriginalName(target); orig != "" && pkg.hasPart(target) {
				originPath = orig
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
	ow.srcRawSize = pkg.rawSize
	ow.srcMaxPartBytes = pkg.maxPartBytes
	ow.srcMaxTotalBytes = pkg.maxTotalBytes
	ow.srcMaxStreamBytes = pkg.maxStreamBytes
	ow.srcMaxDepth = pkg.maxDepth
	ow.hasSrcLimits = true
	if deterministic {
		ow.deterministic = true
		if modTime.IsZero() {
			modTime = defaultDeterministicModTime
		} else {
			modTime = modTime.UTC()
		}
		ow.deterministicModTime = modTime
	}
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
		if pkg.fastZip != nil {
			if fidx, fok := pkg.fastZip.lookup(norm); fok {
				var zf *zip.File
				if pkg.files != nil {
					zf = pkg.files[norm]
				}
				ow.addRawFastPart(part, ct, pkg.fastZip, fidx, zf)
			} else if zf, ok := pkg.files[norm]; ok && zf != nil {
				ow.addRawZipPart(part, ct, zf)
			} else {
				data, rerr := pkg.readPart(part)
				if rerr != nil {
					return rerr
				}
				ow.addPart(part, ct, data)
			}
		} else if zf, ok := pkg.files[norm]; ok && zf != nil {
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
	type origRelsEntry struct {
		srcPart  string
		relsPath string
		rawFile  *zip.File
		rawZip   *opcFastZipReader
		rawIdx   int
	}
	relsSourcePaths := make([]string, 0)
	relsEntriesBySrc := make(map[string]origRelsEntry)
	for _, relsPath := range pkg.allRelsPartPaths() {
		norm := normalizeOPCPartName(relsPath)
		if norm == "_rels/.rels" {
			continue
		}
		srcPart, ok := opcSourcePartFromRelsPath(relsPath)
		if !ok || srcPart == "" {
			continue
		}
		if orig := pkg.partOriginalName(srcPart); orig != "" && pkg.hasPart(srcPart) {
			srcPart = orig
		}
		var rf *zip.File
		if pkg.files != nil {
			rf = pkg.files[norm]
		}
		var rzip *opcFastZipReader
		ridx := -1
		if pkg.fastZip != nil {
			if fidx, fok := pkg.fastZip.lookup(norm); fok {
				rzip = pkg.fastZip
				ridx = fidx
			}
		}
		relsSourcePaths = append(relsSourcePaths, srcPart)
		relsEntriesBySrc[srcPart] = origRelsEntry{srcPart: srcPart, relsPath: relsPath, rawFile: rf, rawZip: rzip, rawIdx: ridx}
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
		} else if !strings.EqualFold(sp, originPath) {
			if ent, ok := relsEntriesBySrc[sp]; ok {
				if ent.rawZip != nil && ent.rawIdx >= 0 {
					ow.addRawFastPart(ent.relsPath, "", ent.rawZip, ent.rawIdx, ent.rawFile)
				} else if ent.rawFile != nil {
					ow.addRawZipPart(ent.relsPath, "", ent.rawFile)
				}
			}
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
			rc, rerr := pkg.openPart(part)
			if rerr != nil {
				return nil, rerr
			}
			h := hashNew()
			_, copyErr := io.Copy(h, rc)
			closeErr := rc.Close()
			if copyErr != nil {
				return nil, copyErr
			}
			if closeErr != nil {
				return nil, closeErr
			}
			digestB64 := b64(h.Sum(nil))
			refURI := escapeOPCSigURIPath(part)
			if ct := pkg.contentType(part); ct != "" {
				refURI += "?ContentType=" + escapeOPCSigContentType(ct)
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
			transformed, terr := applyOPCRelationshipTransformCheckedWithLimit(relsXML, keptSet, nil, pkg.c14nNodeLimitArg())
			if terr != nil {
				return terr
			}
			c14nBytes, cerr := canonicalizeC14NBytesWithLimits(transformed, c14nSpec{}, nil, pkg.maxDepth, pkg.c14nNodeLimitArg())
			if cerr != nil {
				return cerr
			}
			h := hashNew()
			h.Write(c14nBytes)
			digestB64 := b64(h.Sum(nil))
			relsPath := opcRelsPathFor(srcPart)
			refURI := escapeOPCSigURIPath(relsPath) + "?ContentType=" + escapeOPCSigContentType(ctRels)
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
			if deterministic {
				signTime = modTime.UTC()
			} else {
				signTime = time.Now().UTC()
			}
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
		setupID := opts.SetupID
		if setupID == "" {
			setupID = "{00000000-0000-0000-0000-000000000000}"
		}
		providerID := opts.SignatureProviderID
		if providerID == "" {
			providerID = "{00000000-0000-0000-0000-000000000000}"
		}
		sigType := "1"
		if opts.SetupID != "" && opts.SetupID != "{00000000-0000-0000-0000-000000000000}" {
			sigType = "2"
		}
		var officeObjBuf bytes.Buffer
		officeObjBuf.WriteString(`<Object Id="idOfficeObject"><SignatureProperties><SignatureProperty Id="idOfficeV1Details" Target="#`)
		officeObjBuf.Write(appendXMLEscaped(nil, sigID))
		officeObjBuf.WriteString(`"><SignatureInfoV1 xmlns="`)
		officeObjBuf.WriteString(nsMSDigSig)
		officeObjBuf.WriteString(`"><SetupID>`)
		officeObjBuf.Write(appendXMLEscaped(nil, setupID))
		officeObjBuf.WriteString(`</SetupID><SignatureText>`)
		if opts.SignatureText != "" {
			officeObjBuf.Write(appendXMLEscaped(nil, opts.SignatureText))
		}
		officeObjBuf.WriteString(`</SignatureText><SignatureImage>`)
		if len(opts.SignatureImage) > 0 {
			officeObjBuf.WriteString(b64(opts.SignatureImage))
		}
		officeObjBuf.WriteString(`</SignatureImage><SignatureComments>`)
		if opts.Comments != "" {
			officeObjBuf.Write(appendXMLEscaped(nil, opts.Comments))
		}
		officeObjBuf.WriteString(`</SignatureComments><WindowsVersion>10.0</WindowsVersion><OfficeVersion>16.0</OfficeVersion><ApplicationVersion>16.0</ApplicationVersion><Monitors>1</Monitors><HorizontalResolution>1920</HorizontalResolution><VerticalResolution>1080</VerticalResolution><ColorDepth>32</ColorDepth><SignatureProviderId>`)
		officeObjBuf.Write(appendXMLEscaped(nil, providerID))
		officeObjBuf.WriteString(`</SignatureProviderId><SignatureProviderUrl></SignatureProviderUrl><SignatureProviderDetails>9</SignatureProviderDetails><SignatureType>`)
		officeObjBuf.WriteString(sigType)
		officeObjBuf.WriteString(`</SignatureType><ManifestHashAlgorithm>`)
		officeObjBuf.WriteString(spec.digestURI)
		officeObjBuf.WriteString(`</ManifestHashAlgorithm></SignatureInfoV1></SignatureProperty></SignatureProperties></Object>`)
		hasXAdES := xadesHasOptions(opts)
		var xadesSignedPropsBuf bytes.Buffer
		if hasXAdES {
			spBytes, spErr := xadesBuildSignedPropsXML(opts, signTime, spec.hashID, spec.hashNew, spec.digestURI)
			if spErr != nil {
				return spErr
			}
			xadesSignedPropsBuf.Write(spBytes)
		}
		digestObjInSig := func(objXML []byte, targetID string) ([]byte, string, error) {
			var wrap bytes.Buffer
			wrap.WriteString(`<Signature xmlns="`)
			wrap.WriteString(xmlDSigNS)
			wrap.WriteString(`" Id="`)
			wrap.Write(appendXMLEscaped(nil, sigID))
			wrap.WriteString(`">`)
			wrap.Write(objXML)
			wrap.WriteString(`</Signature>`)
			tree, perr := parseC14NTreeWithLimits(wrap.Bytes(), pkg.maxDepth, pkg.c14nNodeLimitArg())
			if perr != nil {
				return nil, "", perr
			}
			nd, nctx, dup := findC14NNodeByIDUnique(tree, nil, targetID)
			if dup {
				return nil, "", fmt.Errorf("duplicate xml id %q", targetID)
			}
			if nd == nil {
				return nil, "", fmt.Errorf("missing object %q", targetID)
			}
			c14n := canonicalizeC14NNode(nd, nctx, c14nSpec{}, nil)
			h := spec.hashNew()
			h.Write(c14n)
			return c14n, b64(h.Sum(nil)), nil
		}
		pkgObjC14N, pkgObjDigest, err := digestObjInSig(pkgObjBuf.Bytes(), "idPackageObject")
		if err != nil {
			return err
		}
		officeObjC14N, officeObjDigest, err := digestObjInSig(officeObjBuf.Bytes(), "idOfficeObject")
		if err != nil {
			return err
		}
		refPayloads := [][]byte{pkgObjC14N, officeObjC14N}
		var xadesSignedPropsDigest string
		if hasXAdES {
			var xadesWrap bytes.Buffer
			xadesWrap.WriteString(`<Object Id="idXAdESObject"><xades:QualifyingProperties xmlns:xades="`)
			xadesWrap.WriteString(nsXAdES)
			xadesWrap.WriteString(`" Target="#`)
			xadesWrap.Write(appendXMLEscaped(nil, sigID))
			xadesWrap.WriteString(`">`)
			xadesWrap.Write(xadesSignedPropsBuf.Bytes())
			xadesWrap.WriteString(`</xades:QualifyingProperties></Object>`)
			var spC14N []byte
			spC14N, xadesSignedPropsDigest, err = digestObjInSig(xadesWrap.Bytes(), "idSignedProperties")
			if err != nil {
				return err
			}
			refPayloads = append(refPayloads, spC14N)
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
		signedInfoBuf.WriteString(`</DigestValue></Reference><Reference Type="`)
		signedInfoBuf.WriteString(xmlDSigObjectTypeURI)
		signedInfoBuf.WriteString(`" URI="#idOfficeObject"><DigestMethod Algorithm="`)
		signedInfoBuf.WriteString(spec.digestURI)
		signedInfoBuf.WriteString(`"/><DigestValue>`)
		signedInfoBuf.WriteString(officeObjDigest)
		signedInfoBuf.WriteString(`</DigestValue></Reference>`)
		if hasXAdES {
			signedInfoBuf.WriteString(`<Reference Type="`)
			signedInfoBuf.WriteString(xadesSignedPropsTypeURI)
			signedInfoBuf.WriteString(`" URI="#idSignedProperties"><DigestMethod Algorithm="`)
			signedInfoBuf.WriteString(spec.digestURI)
			signedInfoBuf.WriteString(`"/><DigestValue>`)
			signedInfoBuf.WriteString(xadesSignedPropsDigest)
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
		siTree, err := parseC14NTreeWithLimits(siWrap.Bytes(), pkg.maxDepth, pkg.c14nNodeLimitArg())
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
		var sigValXML bytes.Buffer
		sigValXML.WriteString(`<SignatureValue Id="idSignatureValue">`)
		sigValXML.WriteString(b64(sigBytes))
		sigValXML.WriteString(`</SignatureValue>`)
		var keyInfoXML bytes.Buffer
		keyInfoXML.WriteString(`<KeyInfo><X509Data>`)
		for _, cert := range opts.Certificates {
			keyInfoXML.WriteString(`<X509Certificate>`)
			keyInfoXML.WriteString(b64(cert.Raw))
			keyInfoXML.WriteString(`</X509Certificate>`)
		}
		keyInfoXML.WriteString(`</X509Data></KeyInfo>`)
		var xadesObjXML []byte
		if hasXAdES {
			var svWrap bytes.Buffer
			svWrap.WriteString(`<Signature xmlns="`)
			svWrap.WriteString(xmlDSigNS)
			svWrap.WriteString(`" Id="`)
			svWrap.Write(appendXMLEscaped(nil, sigID))
			svWrap.WriteString(`">`)
			svWrap.Write(sigValXML.Bytes())
			svWrap.Write(keyInfoXML.Bytes())
			svWrap.WriteString(`</Signature>`)
			svTree, svErr := parseC14NTreeWithLimits(svWrap.Bytes(), pkg.maxDepth, pkg.c14nNodeLimitArg())
			if svErr != nil {
				return svErr
			}
			svNode, svCtx := findC14NDirectChildByLocal(svTree, "SignatureValue")
			svC14N := canonicalizeC14NNode(svNode, svCtx, c14nSpec{}, nil)
			kiNode, kiCtx := findC14NDirectChildByLocal(svTree, "KeyInfo")
			var kiC14N []byte
			if kiNode != nil {
				kiC14N = canonicalizeC14NNode(kiNode, kiCtx, c14nSpec{}, nil)
			}
			unsignedXML, uErr := xadesBuildUnsignedPropsXMLWithLimits(ctx, opts, sigID, spec.hashID, spec.hashNew, spec.digestURI, refPayloads, siC14N, svC14N, kiC14N, pkg.maxDepth, pkg.c14nNodeLimitArg())
			if uErr != nil {
				return uErr
			}
			var xObj bytes.Buffer
			xObj.WriteString(`<Object Id="idXAdESObject"><xades:QualifyingProperties xmlns:xades="`)
			xObj.WriteString(nsXAdES)
			xObj.WriteString(`" Target="#`)
			xObj.Write(appendXMLEscaped(nil, sigID))
			xObj.WriteString(`">`)
			xObj.Write(xadesSignedPropsBuf.Bytes())
			if len(unsignedXML) > 0 {
				xObj.Write(unsignedXML)
			}
			xObj.WriteString(`</xades:QualifyingProperties></Object>`)
			xadesObjXML = xObj.Bytes()
		}
		var sigXML bytes.Buffer
		sigXML.WriteString(`<?xml version="1.0" encoding="UTF-8" standalone="no"?>`)
		sigXML.WriteString(`<Signature xmlns="`)
		sigXML.WriteString(xmlDSigNS)
		sigXML.WriteString(`" Id="`)
		sigXML.Write(appendXMLEscaped(nil, sigID))
		sigXML.WriteString(`">`)
		sigXML.Write(signedInfoBuf.Bytes())
		sigXML.Write(sigValXML.Bytes())
		sigXML.Write(keyInfoXML.Bytes())
		sigXML.Write(pkgObjBuf.Bytes())
		sigXML.Write(officeObjBuf.Bytes())
		if len(xadesObjXML) > 0 {
			sigXML.Write(xadesObjXML)
		}
		sigXML.WriteString(`</Signature>`)
		ow.addPart(sigPartPath, ctDigSigXML, sigXML.Bytes())
		ow.addPartRel(originPath, nextAvailableRelID(ow.partRels[originPath]), relTypeDigSigSignature, opcRelRelativePath(originPath, sigPartPath))
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	dst := w
	if ctx.Done() != nil {
		dst = &cryptoCtxWriter{ctx: ctx, w: w}
	}
	return ow.writeTo(dst)
}

// DeleteDigitalSignatures 清除OPC文档包内全部XML-DSig数字签名部件、签名关系与签名内容类型注册
// 入参: r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, limits 可选容器安全限额配置
// 返回: error 读取或写出错误
func DeleteDigitalSignatures(r io.ReaderAt, size int64, w io.Writer, limits ...ContainerLimits) error {
	return DeleteDigitalSignaturesContext(context.Background(), r, size, w, limits...)
}

// DeleteDigitalSignaturesContext 携带取消上下文清除OPC文档包内全部XML-DSig数字签名部件、签名关系与签名内容类型注册
// 入参: ctx 取消上下文, r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, limits 可选容器安全限额配置
// 返回: error 读取、写出或取消错误
func DeleteDigitalSignaturesContext(ctx context.Context, r io.ReaderAt, size int64, w io.Writer, limits ...ContainerLimits) error {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if r == nil || w == nil {
		return ErrNilArgument
	}
	if size <= 0 {
		return ErrInvalidArgument
	}
	var lim ContainerLimits
	if len(limits) > 0 {
		lim = limits[0]
	}
	pkg, err := openOPCWithLimits(r, size, lim)
	if err != nil {
		if errors.Is(err, ErrLimitExceeded) {
			return err
		}
		return fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	if err := ctx.Err(); err != nil {
		return err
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
	if err := ctx.Err(); err != nil {
		return err
	}
	dst := w
	if ctx.Done() != nil {
		dst = &cryptoCtxWriter{ctx: ctx, w: w}
	}
	return ow.writeTo(dst)
}

// DeleteDigitalSignaturesBytes 清除OPC文档字节切片内全部XML-DSig数字签名并返回清除后的文档字节切片
// 入参: data 源OPC文档字节切片, limits 可选容器安全限额配置
// 返回: []byte 清除全部数字签名后的文档字节切片, error 读取或写出错误
func DeleteDigitalSignaturesBytes(data []byte, limits ...ContainerLimits) ([]byte, error) {
	return DeleteDigitalSignaturesBytesContext(context.Background(), data, limits...)
}

// DeleteDigitalSignaturesBytesContext 携带上下文清除OPC文档字节切片内全部XML-DSig数字签名并返回清除后的文档字节切片
// 入参: ctx 取消上下文, data 源OPC文档字节切片, limits 可选容器安全限额配置
// 返回: []byte 清除全部数字签名后的文档字节切片, error 读取、写出或取消错误
func DeleteDigitalSignaturesBytesContext(ctx context.Context, data []byte, limits ...ContainerLimits) ([]byte, error) {
	var out bytes.Buffer
	if err := DeleteDigitalSignaturesContext(ctx, bytes.NewReader(data), int64(len(data)), &out, limits...); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// extractXMLSignatureID 提取XML-DSig数字签名根元素上的Id属性值
// 入参: xmlData 数字签名部件原始XML字节
// 返回: string 根Signature元素的Id属性，不存在时返回空串
func extractXMLSignatureID(xmlData []byte) string {
	sc := newXMLScanner(xmlData)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		if sc.isLocal("Signature") {
			if id := strings.TrimSpace(sc.attrValue("Id")); id != "" {
				return id
			}
			if id := strings.TrimSpace(sc.attrValue("ID")); id != "" {
				return id
			}
			return strings.TrimSpace(sc.attrValue("id"))
		}
		break
	}
	return ""
}

// matchSignatureIdentifier 判断目标标识是否命中指定数字签名的XML Id、关系ID或部件路径
// 入参: sigID 待匹配签名标识, xmlID 根Signature元素Id, relID origin.sigs关系ID, partPath 签名部件规范路径
// 返回: bool 是否匹配成功
func matchSignatureIdentifier(sigID, xmlID, relID, partPath string) bool {
	want := strings.TrimSpace(sigID)
	if want == "" {
		return false
	}
	if xmlID != "" && xmlID == want {
		return true
	}
	if relID != "" && relID == want {
		return true
	}
	normPart := normalizeOPCPartName(partPath)
	normWant := normalizeOPCPartName(want)
	if normPart != "" && normWant != "" {
		if normPart == normWant || strings.EqualFold(path.Base(normPart), normWant) {
			return true
		}
	}
	return false
}

// DeleteDigitalSignatureByID 按签名ID、关系ID或部件路径从OPC文档包删除单条数字签名而不破坏其余签名
// 入参: r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, sigID 目标签名ID或路径, limits 可选容器安全限额配置
// 返回: error 读取、未找到或写出错误
func DeleteDigitalSignatureByID(r io.ReaderAt, size int64, w io.Writer, sigID string, limits ...ContainerLimits) error {
	return DeleteDigitalSignatureByIDContext(context.Background(), r, size, w, sigID, limits...)
}

// DeleteDigitalSignatureByIDContext 携带上下文按签名ID、关系ID或部件路径删除单条数字签名而不破坏其余签名
// 入参: ctx 取消上下文, r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, sigID 目标签名ID或路径, limits 可选容器安全限额配置
// 返回: error 读取、未找到、写出或取消错误
func DeleteDigitalSignatureByIDContext(ctx context.Context, r io.ReaderAt, size int64, w io.Writer, sigID string, limits ...ContainerLimits) error {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if r == nil || w == nil {
		return ErrNilArgument
	}
	if size <= 0 || strings.TrimSpace(sigID) == "" {
		return ErrInvalidArgument
	}
	var lim ContainerLimits
	if len(limits) > 0 {
		lim = limits[0]
	}
	pkg, err := openOPCWithLimits(r, size, lim)
	if err != nil {
		if errors.Is(err, ErrLimitExceeded) {
			return err
		}
		return fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	opcPkg, err := openOPCPackageFromInternal(pkg)
	if err != nil {
		return err
	}
	defer opcPkg.Close()
	if err := opcPkg.DeleteDigitalSignatureByID(sigID); err != nil {
		return err
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	_, err = opcPkg.WriteToContext(ctx, w)
	return err
}

// DeleteDigitalSignatureByIDBytes 按签名ID、关系ID或部件路径从OPC文档字节切片删除单条数字签名而不破坏其余签名
// 入参: data 源OPC文档字节切片, sigID 目标签名ID或路径, limits 可选容器安全限额配置
// 返回: []byte 删除单条签名后的文档字节切片, error 读取、未找到或写出错误
func DeleteDigitalSignatureByIDBytes(data []byte, sigID string, limits ...ContainerLimits) ([]byte, error) {
	return DeleteDigitalSignatureByIDBytesContext(context.Background(), data, sigID, limits...)
}

// DeleteDigitalSignatureByIDBytesContext 携带上下文按签名ID、关系ID或部件路径从OPC文档字节切片删除单条数字签名而不破坏其余签名
// 入参: ctx 取消上下文, data 源OPC文档字节切片, sigID 目标签名ID或路径, limits 可选容器安全限额配置
// 返回: []byte 删除单条签名后的文档字节切片, error 读取、未找到、写出或取消错误
func DeleteDigitalSignatureByIDBytesContext(ctx context.Context, data []byte, sigID string, limits ...ContainerLimits) ([]byte, error) {
	var out bytes.Buffer
	if err := DeleteDigitalSignatureByIDContext(ctx, bytes.NewReader(data), int64(len(data)), &out, sigID, limits...); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// UpgradeDigitalSignature 无损升级OPC文档包中已有数字签名为XAdES-T/C/X/XL/A级别而不破坏原签名值及其他签名
// 入参: r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, opts XAdES升级参数配置, limits 可选容器安全限额配置
// 返回: error 读取、未找到、升级或写出错误
func UpgradeDigitalSignature(r io.ReaderAt, size int64, w io.Writer, opts XAdESUpgradeOptions, limits ...ContainerLimits) error {
	return UpgradeDigitalSignatureContext(context.Background(), r, size, w, opts, limits...)
}

// UpgradeDigitalSignatureContext 携带上下文无损升级OPC文档包中已有数字签名为XAdES-T/C/X/XL/A级别
// 入参: ctx 取消上下文, r 源OPC包随机读取器, size 源OPC包字节长度, w 目标输出流, opts XAdES升级参数配置, limits 可选容器安全限额配置
// 返回: error 读取、未找到、升级、写出或取消错误
func UpgradeDigitalSignatureContext(ctx context.Context, r io.ReaderAt, size int64, w io.Writer, opts XAdESUpgradeOptions, limits ...ContainerLimits) error {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if r == nil || w == nil {
		return ErrNilArgument
	}
	if size <= 0 {
		return ErrInvalidArgument
	}
	hasUpgrade := opts.TimestampFunc != nil || len(opts.EncapsulatedCerts) > 0 || len(opts.EncapsulatedCRLs) > 0 || len(opts.EncapsulatedOCSPs) > 0 || opts.RefsTimestampFunc != nil || opts.ArchiveTimestampFunc != nil
	if !hasUpgrade {
		return ErrInvalidArgument
	}
	var lim ContainerLimits
	if len(limits) > 0 {
		lim = limits[0]
	}
	pkg, err := openOPCWithLimits(r, size, lim)
	if err != nil {
		if errors.Is(err, ErrLimitExceeded) {
			return err
		}
		return fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	if len(pkg.duplicateEntries) > 0 {
		return fmt.Errorf("%w: duplicate or case-conflicting zip entry %q", ErrUnsupportedFormat, pkg.duplicateEntries[0])
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	sigParts := pkg.signaturePartPaths()
	if len(sigParts) == 0 {
		return ErrNotFound
	}
	originPath := ""
	var originRels []opcRel
	if originRel, ok := pkg.firstRelByType("", relTypeDigSigOrigin); ok && !strings.EqualFold(originRel.TargetMode, "External") {
		if target := pkg.resolveTarget("", originRel.Target); target != "" {
			originPath = target
			originRels, _ = pkg.partRelsList(target)
		}
	}
	relIDByNorm := make(map[string]string, len(originRels))
	for _, rel := range originRels {
		if strings.EqualFold(rel.TargetMode, "External") {
			continue
		}
		if tgt := pkg.resolveTarget(originPath, rel.Target); tgt != "" {
			relIDByNorm[tgt] = rel.ID
		}
	}
	targetPart := ""
	wantID := strings.TrimSpace(opts.SignatureID)
	if wantID == "" {
		if len(sigParts) > 1 {
			return fmt.Errorf("%w: multiple signatures present; specify SignatureID", ErrInvalidArgument)
		}
		targetPart = sigParts[0]
	} else {
		for _, sp := range sigParts {
			rawSig, rerr := pkg.readPartExact(sp)
			if rerr != nil {
				return rerr
			}
			xmlID := extractXMLSignatureID(rawSig)
			if matchSignatureIdentifier(wantID, xmlID, relIDByNorm[normalizeOPCPartName(sp)], sp) {
				targetPart = sp
				break
			}
		}
	}
	if targetPart == "" {
		return ErrNotFound
	}
	rawSig, err := pkg.readPartExact(targetPart)
	if err != nil {
		return err
	}
	upgradedXML, err := upgradeXAdESSignatureXML(ctx, pkg, rawSig, opts)
	if err != nil {
		return err
	}
	opcPkg, err := openOPCPackageFromInternal(pkg)
	if err != nil {
		return err
	}
	defer opcPkg.Close()
	if err := opcPkg.SetPart(targetPart, ctDigSigXML, upgradedXML); err != nil {
		return err
	}
	_, err = opcPkg.WriteToContext(ctx, w)
	return err
}

// UpgradeDigitalSignatureBytes 无损升级OPC文档字节切片中的已有数字签名为XAdES-T/C/X/XL/A级别
// 入参: data 源OPC文档字节切片, opts XAdES升级参数配置, limits 可选容器安全限额配置
// 返回: []byte 升级后的文档字节切片, error 升级或写出错误
func UpgradeDigitalSignatureBytes(data []byte, opts XAdESUpgradeOptions, limits ...ContainerLimits) ([]byte, error) {
	return UpgradeDigitalSignatureBytesContext(context.Background(), data, opts, limits...)
}

// UpgradeDigitalSignatureBytesContext 携带上下文无损升级OPC文档字节切片中的已有数字签名为XAdES-T/C/X/XL/A级别
// 入参: ctx 取消上下文, data 源OPC文档字节切片, opts XAdES升级参数配置, limits 可选容器安全限额配置
// 返回: []byte 升级后的文档字节切片, error 升级、写出或取消错误
func UpgradeDigitalSignatureBytesContext(ctx context.Context, data []byte, opts XAdESUpgradeOptions, limits ...ContainerLimits) ([]byte, error) {
	var out bytes.Buffer
	if err := UpgradeDigitalSignatureContext(ctx, bytes.NewReader(data), int64(len(data)), &out, opts, limits...); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// upgradeXAdESSignatureXML 在不改动SignedInfo、SignatureValue与SignedProperties原始字节的前提下向签名XML追加XAdES未签名归档属性
// 入参: ctx 取消上下文, pkg 源OPC容器, sigXML 原始数字签名XML字节, opts XAdES升级配置
// 返回: []byte 升级后的签名XML字节, error 规范化、时间戳或结构错误
func upgradeXAdESSignatureXML(ctx context.Context, pkg *opcPackage, sigXML []byte, opts XAdESUpgradeOptions) ([]byte, error) {
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	var bomPrefix []byte
	if len(sigXML) >= 3 && sigXML[0] == 0xEF && sigXML[1] == 0xBB && sigXML[2] == 0xBF {
		bomPrefix = bytes.Clone(sigXML[:3])
		sigXML = sigXML[3:]
	}
	pkgMaxDepth := 0
	pkgNodeLimit := 0
	if pkg != nil {
		pkgMaxDepth = pkg.maxDepth
		pkgNodeLimit = pkg.c14nNodeLimitArg()
	}
	rootNode, err := parseC14NTreeWithLimits(sigXML, pkgMaxDepth, pkgNodeLimit)
	if err != nil || rootNode == nil || rootNode.local != "Signature" {
		return nil, fmt.Errorf("%w: invalid signature XML", ErrUnsupportedFormat)
	}
	sigID := extractXMLSignatureID(sigXML)
	if sigID == "" {
		sigID = "idPackageSignature"
	}
	siNode, siCtx := findC14NDirectChildByNSLocal(rootNode, xmlDSigNS, "SignedInfo")
	sigValNode, sigValCtx := findC14NDirectChildByLocal(rootNode, "SignatureValue")
	kiNode, kiCtx := findC14NDirectChildByLocal(rootNode, "KeyInfo")
	if siNode == nil || sigValNode == nil {
		return nil, fmt.Errorf("%w: incomplete XML-DSig structure", ErrUnsupportedFormat)
	}
	hashID := opts.Hash
	if hashID == 0 {
		sc := newXMLScannerWithDepth(sigXML, pkgMaxDepth)
		for sc.next() {
			if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("DigestMethod") {
				if hID, _, _, ok := xmlDSigHashAlgorithm(sc.attrValue("Algorithm")); ok {
					hashID = hID
					break
				}
			}
		}
		if hashID == 0 {
			hashID = crypto.SHA256
		}
	}
	hashNew, digestURI, ok := xadesDigestURIForHash(hashID)
	if !ok {
		return nil, ErrInvalidArgument
	}
	siC14N := canonicalizeC14NNode(siNode, siCtx, c14nSpec{}, nil)
	svC14N := canonicalizeC14NNode(sigValNode, sigValCtx, c14nSpec{}, nil)
	var kiC14N []byte
	if kiNode != nil {
		kiC14N = canonicalizeC14NNode(kiNode, kiCtx, c14nSpec{}, nil)
	}
	qpNode, qpCtx := findC14NFirstDescendantByNSLocal(rootNode, nil, nsXAdES, "QualifyingProperties")
	var upNode *c14nNode
	var upCtx *c14nContext
	var uspNode *c14nNode
	var uspCtx *c14nContext
	if qpNode != nil {
		upNode, upCtx = findC14NFirstDescendantByNSLocal(qpNode, qpCtx, nsXAdES, "UnsignedProperties")
		if upNode != nil {
			uspNode, uspCtx = findC14NFirstDescendantByNSLocal(upNode, upCtx, nsXAdES, "UnsignedSignatureProperties")
		} else {
			uspNode, uspCtx = findC14NFirstDescendantByNSLocal(qpNode, qpCtx, nsXAdES, "UnsignedSignatureProperties")
		}
	}
	var existingAllC14N [][]byte
	var existingSigTSC14N [][]byte
	var existingRefC14N [][]byte
	if uspNode != nil {
		childCtx := extendC14NContext(uspCtx, uspNode)
		for _, ch := range uspNode.children {
			if ch == nil || ch.isText || ch.isComment || ch.isPI {
				continue
			}
			c14n := canonicalizeC14NNode(ch, childCtx, c14nSpec{}, nil)
			existingAllC14N = append(existingAllC14N, c14n)
			switch ch.local {
			case "SignatureTimeStamp":
				existingSigTSC14N = append(existingSigTSC14N, c14n)
			case "CompleteCertificateRefs", "CompleteCertificateRefsV2", "CompleteRevocationRefs", "AttributeCertificateRefs", "AttributeRevocationRefs":
				existingRefC14N = append(existingRefC14N, c14n)
			}
		}
	}
	var refPayloads [][]byte
	var coveredTargets []*c14nNode
	if opts.ArchiveTimestampFunc != nil {
		var signedInfoRefs []xmlDSigReference
		sc := newXMLScannerWithDepth(sigXML, pkgMaxDepth)
		depth := 0
		inSI := false
		for sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				curD := depth + 1
				isDSig := sc.namespaceURI() == xmlDSigNS
				if curD > 1 && isDSig && sc.isLocal("Signature") {
					if sc.kind == xmlStart {
						sc.skipElement()
					}
					continue
				}
				if curD == 2 && isDSig && sc.isLocal("SignedInfo") {
					if sc.kind == xmlStart {
						inSI = true
					}
				} else if inSI && curD == 3 && isDSig && sc.isLocal("Reference") {
					signedInfoRefs = append(signedInfoRefs, parseXMLDSigReference(sc))
					continue
				}
				if sc.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				if depth == 2 && sc.namespaceURI() == xmlDSigNS && sc.isLocal("SignedInfo") {
					inSI = false
				}
				if depth > 0 {
					depth--
				}
			}
		}
		for _, ref := range signedInfoRefs {
			var curNode *c14nNode
			var curCtx *c14nContext
			var payload []byte
			var skipSigTarget *c14nNode
			var origTarget *c14nNode
			var coveredNode *c14nNode
			curIsRootSig := false
			u := strings.TrimSpace(ref.uri)
			switch {
			case !ref.hasURI || u == "":
				curNode = rootNode
				origTarget = rootNode
				coveredNode = rootNode
				skipSigTarget = rootNode
				curIsRootSig = true
			case strings.HasPrefix(u, "#"):
				tid := strings.TrimPrefix(u, "#")
				nd, nctx, dup := findC14NNodeByIDUnique(rootNode, nil, tid)
				if dup || nd == nil {
					return nil, fmt.Errorf("signed reference target %q not found", u)
				}
				curNode = nd
				curCtx = nctx
				origTarget = nd
				coveredNode = nd
				skipSigTarget = rootNode
				curIsRootSig = nd == rootNode
			default:
				partPath, _, _ := extractOPCSignedPartURI(u)
				if partPath == "" {
					continue
				}
				rawPart, rerr := pkg.readPartExact(partPath)
				if rerr != nil {
					return nil, rerr
				}
				payload = rawPart
			}
			for _, tr := range ref.transforms {
				alg := strings.TrimSpace(tr.algorithm)
				if strings.EqualFold(alg, opcRelTransformURI) {
					if curNode != nil {
						payload = canonicalizeC14NNode(curNode, curCtx, c14nSpec{}, nil)
						curNode = nil
						curCtx = nil
					}
					coveredNode = nil
					curIsRootSig = false
					transformed, terr := applyOPCRelationshipTransformCheckedWithLimit(payload, tr.sourceIDs, tr.sourceTypes, pkgNodeLimit)
					if terr != nil {
						return nil, terr
					}
					payload = transformed
					continue
				}
				if strings.EqualFold(alg, xmlEnvelopedSigURI) {
					if curNode == nil {
						if curIsRootSig {
							payload = nil
							curCtx = nil
							coveredNode = nil
							curIsRootSig = false
							continue
						}
						parsed, perr := parseC14NTreeWithLimits(payload, pkgMaxDepth, pkgNodeLimit)
						if perr != nil {
							return nil, fmt.Errorf("parse enveloped signature xml %q: %v", ref.uri, perr)
						}
						curNode = parsed
						curCtx = nil
						if origTarget != nil {
							skipSigTarget = nil
						}
					}
					curNode = cloneC14NNodeSkippingSignature(curNode, skipSigTarget)
					if curNode == nil {
						payload = nil
						curCtx = nil
						coveredNode = nil
						curIsRootSig = false
					} else if curIsRootSig || (coveredNode != nil && skipSigTarget != nil && (coveredNode == skipSigTarget || nodeContainsC14NTarget(coveredNode, skipSigTarget))) {
						coveredNode = nil
						curIsRootSig = false
					}
					continue
				}
				if s, tok := xmlDSigC14NAlgorithm(alg); tok {
					if curNode == nil {
						parsed, perr := parseC14NTreeWithLimits(payload, pkgMaxDepth, pkgNodeLimit)
						if perr != nil {
							return nil, fmt.Errorf("canonicalize part %q: %v", ref.uri, perr)
						}
						curNode = parsed
						curCtx = nil
					}
					payload = canonicalizeC14NNode(curNode, curCtx, s, tr.inclusivePrefixes)
					curNode = nil
					curCtx = nil
					continue
				}
				return nil, fmt.Errorf("unsupported transform algorithm %q", tr.algorithm)
			}
			if curNode != nil {
				payload = canonicalizeC14NNode(curNode, curCtx, c14nSpec{}, nil)
			}
			refPayloads = append(refPayloads, payload)
			if coveredNode != nil {
				coveredTargets = append(coveredTargets, coveredNode)
			}
		}
	}
	var uncoveredObjectsC14N [][]byte
	if opts.ArchiveTimestampFunc != nil {
		objCtx := extendC14NContext(nil, rootNode)
		for _, rch := range rootNode.children {
			if rch == nil || rch.isText || rch.isComment || rch.isPI || rch.local != "Object" {
				continue
			}
			if qpNode != nil && nodeContainsC14NTarget(rch, qpNode) {
				continue
			}
			isCovered := false
			for _, ct := range coveredTargets {
				if ct == rch || nodeContainsC14NTarget(ct, rch) {
					isCovered = true
					break
				}
			}
			if !isCovered {
				uncoveredObjectsC14N = append(uncoveredObjectsC14N, canonicalizeC14NNode(rch, objCtx, c14nSpec{}, nil))
			}
		}
	}
	usedIDs := make(map[string]bool)
	var collectIDs func(n *c14nNode)
	collectIDs = func(n *c14nNode) {
		if n == nil || n.isText || n.isComment || n.isPI {
			return
		}
		for _, a := range n.attrs {
			if (a.local == "Id" || a.local == "ID" || a.local == "id") && a.value != "" {
				usedIDs[a.value] = true
			}
		}
		for _, ch := range n.children {
			collectIDs(ch)
		}
	}
	collectIDs(rootNode)
	allocUniqueID := func(base string) string {
		if !usedIDs[base] {
			usedIDs[base] = true
			return base
		}
		for seq := 1; ; seq++ {
			cand := base + "_" + strconv.Itoa(seq)
			if !usedIDs[cand] {
				usedIDs[cand] = true
				return cand
			}
		}
	}
	b64 := base64.StdEncoding.EncodeToString
	var xadesPrefix string
	var targetChildCtx *c14nContext
	switch {
	case uspNode != nil:
		xadesPrefix = uspNode.prefix
		targetChildCtx = extendC14NContext(uspCtx, uspNode)
	case upNode != nil:
		xadesPrefix = upNode.prefix
		targetChildCtx = extendC14NContext(upCtx, upNode)
	case qpNode != nil:
		xadesPrefix = qpNode.prefix
		targetChildCtx = extendC14NContext(qpCtx, qpNode)
	default:
		rootCtx := extendC14NContext(nil, rootNode)
		xadesPrefix = "xades"
		if rootCtx != nil && rootCtx.ns != nil {
			if existing, ok := rootCtx.ns[xadesPrefix]; ok && existing != nsXAdES {
				for seq := 1; ; seq++ {
					cand := "xades" + strconv.Itoa(seq)
					if cur, exists := rootCtx.ns[cand]; !exists || cur == nsXAdES {
						xadesPrefix = cand
						break
					}
				}
			}
		}
		targetChildCtx = cloneC14NContext(rootCtx)
		if targetChildCtx == nil {
			targetChildCtx = &c14nContext{}
		}
		if targetChildCtx.ns == nil {
			targetChildCtx.ns = make(map[string]string)
		}
		targetChildCtx.ns[xadesPrefix] = nsXAdES
	}
	qTag := func(local string) string {
		if xadesPrefix == "" {
			return local
		}
		return xadesPrefix + ":" + local
	}
	dsElemPrefix := ""
	dsNeedDefaultNS := false
	if targetChildCtx == nil || targetChildCtx.ns[""] != xmlDSigNS {
		if rootNode.prefix != "" && targetChildCtx != nil && targetChildCtx.ns[rootNode.prefix] == xmlDSigNS {
			dsElemPrefix = rootNode.prefix
		} else if targetChildCtx != nil && len(targetChildCtx.ns) > 0 {
			keys := make([]string, 0, len(targetChildCtx.ns))
			for k, v := range targetChildCtx.ns {
				if k != "" && v == xmlDSigNS {
					keys = append(keys, k)
				}
			}
			sort.Strings(keys)
			if len(keys) > 0 {
				dsElemPrefix = keys[0]
			} else {
				dsNeedDefaultNS = true
			}
		} else {
			dsNeedDefaultNS = true
		}
	}
	dsTag := func(local string) string {
		if dsElemPrefix == "" {
			return local
		}
		return dsElemPrefix + ":" + local
	}
	writeDSOpen := func(dst *bytes.Buffer, local string) {
		dst.WriteByte('<')
		dst.WriteString(dsTag(local))
		if dsNeedDefaultNS {
			dst.WriteString(` xmlns="`)
			dst.WriteString(xmlDSigNS)
			dst.WriteByte('"')
		}
	}
	xades141Prefix := "xades141"
	xades141Declared := false
	if targetChildCtx != nil && len(targetChildCtx.ns) > 0 {
		if targetChildCtx.ns["xades141"] == nsXAdES141 {
			xades141Declared = true
		} else {
			keys := make([]string, 0, len(targetChildCtx.ns))
			for k, v := range targetChildCtx.ns {
				if k != "" && v == nsXAdES141 {
					keys = append(keys, k)
				}
			}
			sort.Strings(keys)
			if len(keys) > 0 {
				xades141Prefix = keys[0]
				xades141Declared = true
			} else if cur, exists := targetChildCtx.ns[xades141Prefix]; exists && cur != nsXAdES141 {
				for seq := 1; ; seq++ {
					cand := "xades141_" + strconv.Itoa(seq)
					if _, clash := targetChildCtx.ns[cand]; !clash {
						xades141Prefix = cand
						break
					}
				}
			}
		}
	}
	c14nUnsignedElem := func(elemXML []byte) ([]byte, error) {
		var wrap bytes.Buffer
		wrap.WriteString(`<_c14n_ctx`)
		if targetChildCtx != nil && len(targetChildCtx.ns) > 0 {
			keys := make([]string, 0, len(targetChildCtx.ns))
			for k := range targetChildCtx.ns {
				if k == "xml" {
					continue
				}
				keys = append(keys, k)
			}
			sort.Strings(keys)
			for _, k := range keys {
				if k == "" {
					wrap.WriteString(` xmlns="`)
				} else {
					wrap.WriteString(` xmlns:`)
					wrap.WriteString(k)
					wrap.WriteString(`="`)
				}
				wrap.Write(appendXMLEscaped(nil, targetChildCtx.ns[k]))
				wrap.WriteByte('"')
			}
		}
		wrap.WriteByte('>')
		wrap.Write(elemXML)
		wrap.WriteString(`</_c14n_ctx>`)
		tree, perr := parseC14NTreeWithLimits(wrap.Bytes(), pkgMaxDepth, pkgNodeLimit)
		if perr != nil {
			return nil, perr
		}
		for _, ch := range tree.children {
			if ch != nil && !ch.isText && !ch.isComment && !ch.isPI {
				return canonicalizeC14NNode(ch, targetChildCtx, c14nSpec{}, nil), nil
			}
		}
		return nil, fmt.Errorf("missing unsigned property element")
	}
	var addedInner bytes.Buffer
	allUnsignedC14N := append([][]byte(nil), existingAllC14N...)
	sigTSC14Ns := append([][]byte(nil), existingSigTSC14N...)
	refC14Ns := append([][]byte(nil), existingRefC14N...)
	idSuffix := strconv.Itoa(len(existingAllC14N) + 1)
	if opts.TimestampFunc != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		h := hashNew()
		h.Write(svC14N)
		tsToken, terr := opts.TimestampFunc(ctx, h.Sum(nil), hashID)
		if terr != nil {
			return nil, terr
		}
		if len(tsToken) == 0 {
			return nil, ErrInvalidArgument
		}
		var tsBuf bytes.Buffer
		tsBuf.WriteByte('<')
		tsBuf.WriteString(qTag("SignatureTimeStamp"))
		tsBuf.WriteString(` Id="`)
		tsBuf.WriteString(allocUniqueID("idUpgradeSigTS" + idSuffix))
		tsBuf.WriteString(`">`)
		writeDSOpen(&tsBuf, "CanonicalizationMethod")
		tsBuf.WriteString(` Algorithm="`)
		tsBuf.WriteString(xmlC14N10URI)
		tsBuf.WriteString(`"/><`)
		tsBuf.WriteString(qTag("EncapsulatedTimeStamp"))
		tsBuf.WriteByte('>')
		tsBuf.WriteString(b64(tsToken))
		tsBuf.WriteString(`</`)
		tsBuf.WriteString(qTag("EncapsulatedTimeStamp"))
		tsBuf.WriteString(`></`)
		tsBuf.WriteString(qTag("SignatureTimeStamp"))
		tsBuf.WriteByte('>')
		c14nB, cerr := c14nUnsignedElem(tsBuf.Bytes())
		if cerr != nil {
			return nil, cerr
		}
		addedInner.Write(tsBuf.Bytes())
		sigTSC14Ns = append(sigTSC14Ns, c14nB)
		allUnsignedC14N = append(allUnsignedC14N, c14nB)
	}
	hasValues := len(opts.EncapsulatedCerts) > 0 || len(opts.EncapsulatedCRLs) > 0 || len(opts.EncapsulatedOCSPs) > 0
	if hasValues {
		if len(opts.EncapsulatedCerts) > 0 {
			var cb bytes.Buffer
			cb.WriteByte('<')
			cb.WriteString(qTag("CompleteCertificateRefs"))
			cb.WriteString(` Id="`)
			cb.WriteString(allocUniqueID("idUpgradeCertRefs" + idSuffix))
			cb.WriteString(`"><`)
			cb.WriteString(qTag("CertRefs"))
			cb.WriteByte('>')
			for _, der := range opts.EncapsulatedCerts {
				if len(der) == 0 {
					continue
				}
				h := hashNew()
				h.Write(der)
				cb.WriteByte('<')
				cb.WriteString(qTag("Cert"))
				cb.WriteString(`><`)
				cb.WriteString(qTag("CertDigest"))
				cb.WriteByte('>')
				writeDSOpen(&cb, "DigestMethod")
				cb.WriteString(` Algorithm="`)
				cb.WriteString(digestURI)
				cb.WriteString(`"/>`)
				writeDSOpen(&cb, "DigestValue")
				cb.WriteByte('>')
				cb.WriteString(b64(h.Sum(nil)))
				cb.WriteString(`</`)
				cb.WriteString(dsTag("DigestValue"))
				cb.WriteString(`></`)
				cb.WriteString(qTag("CertDigest"))
				cb.WriteString(`></`)
				cb.WriteString(qTag("Cert"))
				cb.WriteByte('>')
			}
			cb.WriteString(`</`)
			cb.WriteString(qTag("CertRefs"))
			cb.WriteString(`></`)
			cb.WriteString(qTag("CompleteCertificateRefs"))
			cb.WriteByte('>')
			c14nB, cerr := c14nUnsignedElem(cb.Bytes())
			if cerr != nil {
				return nil, cerr
			}
			addedInner.Write(cb.Bytes())
			refC14Ns = append(refC14Ns, c14nB)
			allUnsignedC14N = append(allUnsignedC14N, c14nB)
		}
		if len(opts.EncapsulatedCRLs) > 0 || len(opts.EncapsulatedOCSPs) > 0 {
			var rb bytes.Buffer
			rb.WriteByte('<')
			rb.WriteString(qTag("CompleteRevocationRefs"))
			rb.WriteString(` Id="`)
			rb.WriteString(allocUniqueID("idUpgradeRevRefs" + idSuffix))
			rb.WriteString(`">`)
			if len(opts.EncapsulatedCRLs) > 0 {
				rb.WriteByte('<')
				rb.WriteString(qTag("CRLRefs"))
				rb.WriteByte('>')
				for _, crl := range opts.EncapsulatedCRLs {
					if len(crl) == 0 {
						continue
					}
					h := hashNew()
					h.Write(crl)
					rb.WriteByte('<')
					rb.WriteString(qTag("CRLRef"))
					rb.WriteString(`><`)
					rb.WriteString(qTag("DigestAlgAndValue"))
					rb.WriteByte('>')
					writeDSOpen(&rb, "DigestMethod")
					rb.WriteString(` Algorithm="`)
					rb.WriteString(digestURI)
					rb.WriteString(`"/>`)
					writeDSOpen(&rb, "DigestValue")
					rb.WriteByte('>')
					rb.WriteString(b64(h.Sum(nil)))
					rb.WriteString(`</`)
					rb.WriteString(dsTag("DigestValue"))
					rb.WriteString(`></`)
					rb.WriteString(qTag("DigestAlgAndValue"))
					rb.WriteString(`></`)
					rb.WriteString(qTag("CRLRef"))
					rb.WriteByte('>')
				}
				rb.WriteString(`</`)
				rb.WriteString(qTag("CRLRefs"))
				rb.WriteByte('>')
			}
			if len(opts.EncapsulatedOCSPs) > 0 {
				rb.WriteByte('<')
				rb.WriteString(qTag("OCSPRefs"))
				rb.WriteByte('>')
				for _, ocsp := range opts.EncapsulatedOCSPs {
					if len(ocsp) == 0 {
						continue
					}
					h := hashNew()
					h.Write(ocsp)
					rb.WriteByte('<')
					rb.WriteString(qTag("OCSPRef"))
					rb.WriteString(`><`)
					rb.WriteString(qTag("DigestAlgAndValue"))
					rb.WriteByte('>')
					writeDSOpen(&rb, "DigestMethod")
					rb.WriteString(` Algorithm="`)
					rb.WriteString(digestURI)
					rb.WriteString(`"/>`)
					writeDSOpen(&rb, "DigestValue")
					rb.WriteByte('>')
					rb.WriteString(b64(h.Sum(nil)))
					rb.WriteString(`</`)
					rb.WriteString(dsTag("DigestValue"))
					rb.WriteString(`></`)
					rb.WriteString(qTag("DigestAlgAndValue"))
					rb.WriteString(`></`)
					rb.WriteString(qTag("OCSPRef"))
					rb.WriteByte('>')
				}
				rb.WriteString(`</`)
				rb.WriteString(qTag("OCSPRefs"))
				rb.WriteByte('>')
			}
			rb.WriteString(`</`)
			rb.WriteString(qTag("CompleteRevocationRefs"))
			rb.WriteByte('>')
			c14nB, cerr := c14nUnsignedElem(rb.Bytes())
			if cerr != nil {
				return nil, cerr
			}
			addedInner.Write(rb.Bytes())
			refC14Ns = append(refC14Ns, c14nB)
			allUnsignedC14N = append(allUnsignedC14N, c14nB)
		}
	}
	if opts.RefsTimestampFunc != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		h := hashNew()
		h.Write(svC14N)
		for _, part := range sigTSC14Ns {
			h.Write(part)
		}
		for _, part := range refC14Ns {
			h.Write(part)
		}
		rtsToken, terr := opts.RefsTimestampFunc(ctx, h.Sum(nil), hashID)
		if terr != nil {
			return nil, terr
		}
		if len(rtsToken) == 0 {
			return nil, ErrInvalidArgument
		}
		var rtsBuf bytes.Buffer
		rtsBuf.WriteByte('<')
		rtsBuf.WriteString(qTag("SigAndRefsTimeStamp"))
		rtsBuf.WriteString(` Id="`)
		rtsBuf.WriteString(allocUniqueID("idUpgradeSigAndRefsTS" + idSuffix))
		rtsBuf.WriteString(`">`)
		writeDSOpen(&rtsBuf, "CanonicalizationMethod")
		rtsBuf.WriteString(` Algorithm="`)
		rtsBuf.WriteString(xmlC14N10URI)
		rtsBuf.WriteString(`"/><`)
		rtsBuf.WriteString(qTag("EncapsulatedTimeStamp"))
		rtsBuf.WriteByte('>')
		rtsBuf.WriteString(b64(rtsToken))
		rtsBuf.WriteString(`</`)
		rtsBuf.WriteString(qTag("EncapsulatedTimeStamp"))
		rtsBuf.WriteString(`></`)
		rtsBuf.WriteString(qTag("SigAndRefsTimeStamp"))
		rtsBuf.WriteByte('>')
		c14nB, cerr := c14nUnsignedElem(rtsBuf.Bytes())
		if cerr != nil {
			return nil, cerr
		}
		addedInner.Write(rtsBuf.Bytes())
		allUnsignedC14N = append(allUnsignedC14N, c14nB)
	}
	if hasValues {
		if len(opts.EncapsulatedCerts) > 0 {
			var cvBuf bytes.Buffer
			cvBuf.WriteByte('<')
			cvBuf.WriteString(qTag("CertificateValues"))
			cvBuf.WriteString(` Id="`)
			cvBuf.WriteString(allocUniqueID("idUpgradeCertVals" + idSuffix))
			cvBuf.WriteString(`">`)
			for _, der := range opts.EncapsulatedCerts {
				if len(der) == 0 {
					continue
				}
				cvBuf.WriteByte('<')
				cvBuf.WriteString(qTag("EncapsulatedX509Certificate"))
				cvBuf.WriteByte('>')
				cvBuf.WriteString(b64(der))
				cvBuf.WriteString(`</`)
				cvBuf.WriteString(qTag("EncapsulatedX509Certificate"))
				cvBuf.WriteByte('>')
			}
			cvBuf.WriteString(`</`)
			cvBuf.WriteString(qTag("CertificateValues"))
			cvBuf.WriteByte('>')
			c14nB, cerr := c14nUnsignedElem(cvBuf.Bytes())
			if cerr != nil {
				return nil, cerr
			}
			addedInner.Write(cvBuf.Bytes())
			allUnsignedC14N = append(allUnsignedC14N, c14nB)
		}
		if len(opts.EncapsulatedCRLs) > 0 || len(opts.EncapsulatedOCSPs) > 0 {
			var rvBuf bytes.Buffer
			rvBuf.WriteByte('<')
			rvBuf.WriteString(qTag("RevocationValues"))
			rvBuf.WriteString(` Id="`)
			rvBuf.WriteString(allocUniqueID("idUpgradeRevVals" + idSuffix))
			rvBuf.WriteString(`">`)
			if len(opts.EncapsulatedCRLs) > 0 {
				rvBuf.WriteByte('<')
				rvBuf.WriteString(qTag("CRLValues"))
				rvBuf.WriteByte('>')
				for _, crl := range opts.EncapsulatedCRLs {
					if len(crl) == 0 {
						continue
					}
					rvBuf.WriteByte('<')
					rvBuf.WriteString(qTag("EncapsulatedCRLValue"))
					rvBuf.WriteByte('>')
					rvBuf.WriteString(b64(crl))
					rvBuf.WriteString(`</`)
					rvBuf.WriteString(qTag("EncapsulatedCRLValue"))
					rvBuf.WriteByte('>')
				}
				rvBuf.WriteString(`</`)
				rvBuf.WriteString(qTag("CRLValues"))
				rvBuf.WriteByte('>')
			}
			if len(opts.EncapsulatedOCSPs) > 0 {
				rvBuf.WriteByte('<')
				rvBuf.WriteString(qTag("OCSPValues"))
				rvBuf.WriteByte('>')
				for _, ocsp := range opts.EncapsulatedOCSPs {
					if len(ocsp) == 0 {
						continue
					}
					rvBuf.WriteByte('<')
					rvBuf.WriteString(qTag("EncapsulatedOCSPValue"))
					rvBuf.WriteByte('>')
					rvBuf.WriteString(b64(ocsp))
					rvBuf.WriteString(`</`)
					rvBuf.WriteString(qTag("EncapsulatedOCSPValue"))
					rvBuf.WriteByte('>')
				}
				rvBuf.WriteString(`</`)
				rvBuf.WriteString(qTag("OCSPValues"))
				rvBuf.WriteByte('>')
			}
			rvBuf.WriteString(`</`)
			rvBuf.WriteString(qTag("RevocationValues"))
			rvBuf.WriteByte('>')
			c14nB, cerr := c14nUnsignedElem(rvBuf.Bytes())
			if cerr != nil {
				return nil, cerr
			}
			addedInner.Write(rvBuf.Bytes())
			allUnsignedC14N = append(allUnsignedC14N, c14nB)
		}
	}
	if opts.ArchiveTimestampFunc != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		h := hashNew()
		for _, rp := range refPayloads {
			h.Write(rp)
		}
		h.Write(siC14N)
		h.Write(svC14N)
		h.Write(kiC14N)
		for _, part := range allUnsignedC14N {
			h.Write(part)
		}
		for _, uo := range uncoveredObjectsC14N {
			h.Write(uo)
		}
		atsToken, terr := opts.ArchiveTimestampFunc(ctx, h.Sum(nil), hashID)
		if terr != nil {
			return nil, terr
		}
		if len(atsToken) == 0 {
			return nil, ErrInvalidArgument
		}
		addedInner.WriteByte('<')
		addedInner.WriteString(xades141Prefix)
		addedInner.WriteString(`:ArchiveTimeStamp`)
		if !xades141Declared {
			addedInner.WriteString(` xmlns:`)
			addedInner.WriteString(xades141Prefix)
			addedInner.WriteString(`="`)
			addedInner.WriteString(nsXAdES141)
			addedInner.WriteByte('"')
		}
		addedInner.WriteString(` Id="`)
		addedInner.WriteString(allocUniqueID("idUpgradeArchiveTS" + idSuffix))
		addedInner.WriteString(`">`)
		writeDSOpen(&addedInner, "CanonicalizationMethod")
		addedInner.WriteString(` Algorithm="`)
		addedInner.WriteString(xmlC14N10URI)
		addedInner.WriteString(`"/><`)
		addedInner.WriteString(qTag("EncapsulatedTimeStamp"))
		addedInner.WriteByte('>')
		addedInner.WriteString(b64(atsToken))
		addedInner.WriteString(`</`)
		addedInner.WriteString(qTag("EncapsulatedTimeStamp"))
		addedInner.WriteString(`></`)
		addedInner.WriteString(xades141Prefix)
		addedInner.WriteString(`:ArchiveTimeStamp>`)
	}
	if addedInner.Len() == 0 {
		out := make([]byte, 0, len(bomPrefix)+len(sigXML))
		out = append(out, bomPrefix...)
		out = append(out, sigXML...)
		return out, nil
	}
	type xadesAnchor struct {
		found      bool
		selfClose  bool
		openEnd    int
		closeStart int
		rawName    string
		depth      int
	}
	var qpLoc, upLoc, uspLoc xadesAnchor
	sigClosePos := -1
	scLoc := newXMLScannerWithDepth(sigXML, pkgMaxDepth)
	locDepth := 0
	for scLoc.next() {
		switch scLoc.kind {
		case xmlStart, xmlSelfClose:
			curD := locDepth + 1
			if curD > 1 && (scLoc.isLocal("Signature") || scLoc.isLocal("SignedInfo") || scLoc.isLocal("KeyInfo")) {
				if scLoc.kind == xmlStart {
					scLoc.skipElement()
				}
				continue
			}
			if !qpLoc.found && scLoc.isLocal("QualifyingProperties") && scLoc.namespaceURI() == nsXAdES {
				qpLoc = xadesAnchor{
					found:     true,
					selfClose: scLoc.kind == xmlSelfClose,
					openEnd:   scLoc.pos,
					rawName:   string(scLoc.rawName),
					depth:     curD,
				}
			} else if qpLoc.found && !qpLoc.selfClose && qpLoc.closeStart == 0 && !upLoc.found && scLoc.isLocal("UnsignedProperties") && scLoc.namespaceURI() == nsXAdES {
				upLoc = xadesAnchor{
					found:     true,
					selfClose: scLoc.kind == xmlSelfClose,
					openEnd:   scLoc.pos,
					rawName:   string(scLoc.rawName),
					depth:     curD,
				}
			} else if qpLoc.found && !qpLoc.selfClose && qpLoc.closeStart == 0 && !uspLoc.found && scLoc.isLocal("UnsignedSignatureProperties") && scLoc.namespaceURI() == nsXAdES {
				uspLoc = xadesAnchor{
					found:     true,
					selfClose: scLoc.kind == xmlSelfClose,
					openEnd:   scLoc.pos,
					rawName:   string(scLoc.rawName),
					depth:     curD,
				}
			}
			if scLoc.kind == xmlStart {
				locDepth++
			}
		case xmlEnd:
			if uspLoc.found && !uspLoc.selfClose && uspLoc.closeStart == 0 && locDepth == uspLoc.depth {
				uspLoc.closeStart = scLoc.tagStart
			}
			if upLoc.found && !upLoc.selfClose && upLoc.closeStart == 0 && locDepth == upLoc.depth {
				upLoc.closeStart = scLoc.tagStart
			}
			if qpLoc.found && !qpLoc.selfClose && qpLoc.closeStart == 0 && locDepth == qpLoc.depth {
				qpLoc.closeStart = scLoc.tagStart
			}
			if locDepth == 1 && scLoc.isLocal("Signature") {
				sigClosePos = scLoc.tagStart
			}
			if locDepth > 0 {
				locDepth--
			}
		}
	}
	spliceAnchor := func(loc xadesAnchor, payload []byte) ([]byte, bool) {
		if !loc.found {
			return nil, false
		}
		var out bytes.Buffer
		out.Grow(len(bomPrefix) + len(sigXML) + len(payload) + len(loc.rawName) + 16)
		out.Write(bomPrefix)
		if loc.selfClose {
			if loc.openEnd < 2 || loc.openEnd > len(sigXML) || sigXML[loc.openEnd-2] != '/' {
				return nil, false
			}
			out.Write(sigXML[:loc.openEnd-2])
			out.WriteByte('>')
			out.Write(payload)
			out.WriteString(`</`)
			out.WriteString(loc.rawName)
			out.WriteByte('>')
			out.Write(sigXML[loc.openEnd:])
			return out.Bytes(), true
		}
		if loc.closeStart <= 0 || loc.closeStart > len(sigXML) {
			return nil, false
		}
		out.Write(sigXML[:loc.closeStart])
		out.Write(payload)
		out.Write(sigXML[loc.closeStart:])
		return out.Bytes(), true
	}
	if out, ok := spliceAnchor(uspLoc, addedInner.Bytes()); ok {
		return out, nil
	}
	if upLoc.found {
		var wrap bytes.Buffer
		wrap.WriteByte('<')
		wrap.WriteString(qTag("UnsignedSignatureProperties"))
		wrap.WriteByte('>')
		wrap.Write(addedInner.Bytes())
		wrap.WriteString(`</`)
		wrap.WriteString(qTag("UnsignedSignatureProperties"))
		wrap.WriteByte('>')
		if out, ok := spliceAnchor(upLoc, wrap.Bytes()); ok {
			return out, nil
		}
	}
	if qpLoc.found {
		var wrap bytes.Buffer
		wrap.WriteByte('<')
		wrap.WriteString(qTag("UnsignedProperties"))
		wrap.WriteString(`><`)
		wrap.WriteString(qTag("UnsignedSignatureProperties"))
		wrap.WriteByte('>')
		wrap.Write(addedInner.Bytes())
		wrap.WriteString(`</`)
		wrap.WriteString(qTag("UnsignedSignatureProperties"))
		wrap.WriteString(`></`)
		wrap.WriteString(qTag("UnsignedProperties"))
		wrap.WriteByte('>')
		if out, ok := spliceAnchor(qpLoc, wrap.Bytes()); ok {
			return out, nil
		}
	}
	if sigClosePos > 0 && sigClosePos <= len(sigXML) {
		dsObjTag := "Object"
		if rootNode.prefix != "" {
			dsObjTag = rootNode.prefix + ":Object"
		}
		var out bytes.Buffer
		out.Grow(len(bomPrefix) + len(sigXML) + addedInner.Len() + 256)
		out.Write(bomPrefix)
		out.Write(sigXML[:sigClosePos])
		out.WriteByte('<')
		out.WriteString(dsObjTag)
		out.WriteString(` Id="`)
		out.WriteString(allocUniqueID("idXAdESObject"))
		out.WriteString(`"><`)
		out.WriteString(qTag("QualifyingProperties"))
		if xadesPrefix != "" {
			out.WriteString(` xmlns:`)
			out.WriteString(xadesPrefix)
			out.WriteString(`="`)
		} else {
			out.WriteString(` xmlns="`)
		}
		out.WriteString(nsXAdES)
		out.WriteString(`" Target="#`)
		out.Write(appendXMLEscaped(nil, sigID))
		out.WriteString(`"><`)
		out.WriteString(qTag("UnsignedProperties"))
		out.WriteString(`><`)
		out.WriteString(qTag("UnsignedSignatureProperties"))
		out.WriteByte('>')
		out.Write(addedInner.Bytes())
		out.WriteString(`</`)
		out.WriteString(qTag("UnsignedSignatureProperties"))
		out.WriteString(`></`)
		out.WriteString(qTag("UnsignedProperties"))
		out.WriteString(`></`)
		out.WriteString(qTag("QualifyingProperties"))
		out.WriteString(`></`)
		out.WriteString(dsObjTag)
		out.WriteByte('>')
		out.Write(sigXML[sigClosePos:])
		return out.Bytes(), nil
	}
	return nil, fmt.Errorf("%w: cannot locate XAdES insertion anchor", ErrUnsupportedFormat)
}

// isSelfSignedRootCert 判断证书是否为自签根CA信任锚点
// 入参: c 待判定X.509证书
// 返回: bool 是否为自签根CA证书
func isSelfSignedRootCert(c *x509.Certificate) bool {
	return c != nil && c.IsCA && bytes.Equal(c.RawIssuer, c.RawSubject) && c.CheckSignatureFrom(c) == nil
}

// evalOfflineRevocationEvidenceWithArchive 携带可选归档上限时间评估单个证书的一批CRL与OCSP离线吊销证据并执行同CA同分区新版CRL对称覆盖与Delta CRL校验
// 入参: ctx 取消上下文, cert 目标证书, issuers 直接合法CA颁发者列表, certPool 辅助证书池, crls CRL列表, ocsps OCSP列表, responderCRLs 用于校验委托响应者、Delta配对与新版CRL覆盖的完整CRL集合, requireResponderRev 无ocsp-nocheck委托响应者是否强制要求CRL确认, at 验证锚点时间, archiveCeiling 归档证据上限时间（零值表示非归档实时校验）, maxAge 最大允许有效时长
// 返回: bool 是否存在有效good证据, error 首个匹配但校验失败或损坏错误, error 明确吊销错误
func evalOfflineRevocationEvidenceWithArchive(ctx context.Context, cert *x509.Certificate, issuers []*x509.Certificate, certPool []*x509.Certificate, crls [][]byte, ocsps [][]byte, responderCRLs [][]byte, requireResponderRev bool, at, archiveCeiling time.Time, maxAge time.Duration) (bool, error, error) {
	hasGood, hardErr, deltaErr, revErr := evalOfflineCRLBatchForIssuers(ctx, cert, issuers, crls, responderCRLs, at, archiveCeiling, maxAge)
	if revErr != nil {
		return false, nil, revErr
	}
	recordErr := func(err error) {
		if err != nil && hardErr == nil {
			hardErr = err
		}
	}
	for _, rawOCSP := range ocsps {
		if err := ctx.Err(); err != nil {
			return false, nil, err
		}
		evGood := false
		var evErr error
		allSkipped := true
		for _, issuer := range issuers {
			if err := ctx.Err(); err != nil {
				return false, nil, err
			}
			status, oerr := verifyOfflineOCSPAt(rawOCSP, cert, issuer, certPool, responderCRLs, requireResponderRev, at, archiveCeiling, maxAge)
			if status == "revoked" {
				return false, nil, fmt.Errorf("%w by OCSP", ErrCertRevoked)
			}
			if errors.Is(oerr, errOCSPResponderRevoked) {
				return false, nil, fmt.Errorf("%w: %w", ErrRevocationUnknown, oerr)
			}
			if status == "good" {
				allSkipped = false
				evGood = true
				break
			}
			if status == "skip" {
				continue
			}
			allSkipped = false
			if status == "unknown" {
				if evErr == nil {
					evErr = errors.New("OCSP certificate status unknown")
				}
			} else if evErr == nil {
				evErr = oerr
			}
		}
		if evGood {
			hasGood = true
		} else if !allSkipped {
			recordErr(evErr)
		}
	}
	if hasGood {
		return true, nil, nil
	}
	if hardErr != nil {
		return false, hardErr, nil
	}
	return false, deltaErr, nil
}

// NewOfflineRevocationVerifier 构造可复用的RFC 5280 CRL与RFC 6960 OCSP离线吊销校验回调（覆盖叶证书与中间CA整链）
// 入参: opts 离线吊销校验配置（包含显式CRL/OCSP、辅助证书、锚点时间、最大有效时长与强制要求标志）
// 返回: RevocationCheckFunc 符合DigitalSignatureVerifyOptions.VerifyRevocation签名的校验回调
func NewOfflineRevocationVerifier(opts OfflineRevocationOptions) RevocationCheckFunc {
	if opts.MaxAge < 0 {
		return func(ctx context.Context, _ RevocationCheckRequest) error {
			if ctx != nil {
				if err := ctx.Err(); err != nil {
					return err
				}
			}
			return fmt.Errorf("%w: negative revocation max age", ErrInvalidArgument)
		}
	}
	explicitCRLs := make([][]byte, 0, len(opts.CRLs))
	for _, b := range opts.CRLs {
		if len(b) > 0 {
			explicitCRLs = append(explicitCRLs, bytes.Clone(b))
		}
	}
	explicitOCSPs := make([][]byte, 0, len(opts.OCSPResponses))
	for _, b := range opts.OCSPResponses {
		if len(b) > 0 {
			explicitOCSPs = append(explicitOCSPs, bytes.Clone(b))
		}
	}
	extraCerts := make([]*x509.Certificate, 0, len(opts.ExtraCerts))
	for _, c := range opts.ExtraCerts {
		if c != nil && len(c.Raw) > 0 {
			extraCerts = append(extraCerts, c)
		}
	}
	var verifyTime *time.Time
	if opts.VerifyTime != nil {
		t := *opts.VerifyTime
		verifyTime = &t
	}
	forceVerifyTime := opts.ForceVerifyTime
	maxAge := opts.MaxAge
	required := opts.Required
	return func(ctx context.Context, req RevocationCheckRequest) error {
		if ctx == nil {
			ctx = context.Background()
		}
		if err := ctx.Err(); err != nil {
			return err
		}
		cert := req.Cert
		if cert == nil {
			return fmt.Errorf("%w: nil certificate", ErrInvalidArgument)
		}
		refNow := time.Now()
		if verifyTime != nil && !verifyTime.IsZero() {
			refNow = *verifyTime
		}
		at := refNow
		var archiveCeiling time.Time
		if !(forceVerifyTime && verifyTime != nil && !verifyTime.IsZero()) {
			if req.TimestampTime != nil && !req.TimestampTime.IsZero() {
				at = *req.TimestampTime
				if !refNow.Before(at) {
					archiveCeiling = refNow
				}
			}
		}
		embeddedCRLs := make([][]byte, 0, len(req.EmbeddedCRLs))
		for _, b := range req.EmbeddedCRLs {
			if len(b) > 0 {
				embeddedCRLs = append(embeddedCRLs, b)
			}
		}
		embeddedOCSPs := make([][]byte, 0, len(req.EmbeddedOCSPs))
		for _, b := range req.EmbeddedOCSPs {
			if len(b) > 0 {
				embeddedOCSPs = append(embeddedOCSPs, b)
			}
		}
		if len(explicitCRLs) == 0 && len(explicitOCSPs) == 0 && len(embeddedCRLs) == 0 && len(embeddedOCSPs) == 0 {
			if required {
				return fmt.Errorf("%w: required revocation evidence not found", ErrRevocationUnknown)
			}
			return ErrRevocationNotChecked
		}
		certPool := make([]*x509.Certificate, 0, len(extraCerts)+len(req.Chain)+1)
		seenCert := make(map[string]bool, len(extraCerts)+len(req.Chain)+1)
		addCert := func(c *x509.Certificate) {
			if c == nil || len(c.Raw) == 0 {
				return
			}
			key := string(c.Raw)
			if seenCert[key] {
				return
			}
			seenCert[key] = true
			certPool = append(certPool, c)
		}
		for _, c := range extraCerts {
			addCert(c)
		}
		for _, c := range req.Chain {
			addCert(c)
		}
		addCert(cert)
		allCRLs := make([][]byte, 0, len(explicitCRLs)+len(embeddedCRLs))
		allCRLs = append(allCRLs, explicitCRLs...)
		allCRLs = append(allCRLs, embeddedCRLs...)
		queue := []*x509.Certificate{cert}
		seenTarget := map[string]bool{string(cert.Raw): true}
		leafChecked := false
		for qi := 0; qi < len(queue); qi++ {
			if err := ctx.Err(); err != nil {
				return err
			}
			cur := queue[qi]
			isLeaf := qi == 0
			if !isLeaf && isSelfSignedRootCert(cur) {
				continue
			}
			var issuers []*x509.Certificate
			var issuerErr string
			for _, cand := range certPool {
				if err := ctx.Err(); err != nil {
					return err
				}
				if bytes.Equal(cand.Raw, cur.Raw) && !isSelfSignedRootCert(cur) {
					continue
				}
				if !bytes.Equal(cur.RawIssuer, cand.RawSubject) {
					continue
				}
				ok, reason := offlineRevocationIssuerValid(cur, cand, at)
				if ok {
					issuers = append(issuers, cand)
					if !isSelfSignedRootCert(cand) {
						ck := string(cand.Raw)
						if !seenTarget[ck] {
							seenTarget[ck] = true
							queue = append(queue, cand)
						}
					}
				} else if issuerErr == "" && reason != "" {
					issuerErr = reason
				}
			}
			if len(issuers) == 0 {
				if issuerErr != "" {
					return fmt.Errorf("%w: %s", ErrRevocationIssuerMissing, issuerErr)
				}
				if isLeaf || required {
					return fmt.Errorf("%w: revocation issuer not found", ErrRevocationIssuerMissing)
				}
				continue
			}
			expGood, expErr, expRev := evalOfflineRevocationEvidenceWithArchive(ctx, cur, issuers, certPool, explicitCRLs, explicitOCSPs, allCRLs, required, at, archiveCeiling, maxAge)
			if expRev != nil {
				return expRev
			}
			embGood, embErr, embRev := evalOfflineRevocationEvidenceWithArchive(ctx, cur, issuers, certPool, embeddedCRLs, embeddedOCSPs, allCRLs, required, at, archiveCeiling, maxAge)
			if embRev != nil {
				return embRev
			}
			if expGood {
				if isLeaf {
					leafChecked = true
				}
				continue
			}
			if expErr != nil && !(embGood && errors.Is(expErr, errDeltaCRLNotSupported)) {
				return fmt.Errorf("%w: %w", ErrRevocationUnknown, expErr)
			}
			if embGood {
				if isLeaf {
					leafChecked = true
				}
				continue
			}
			if embErr != nil {
				return fmt.Errorf("%w: %w", ErrRevocationUnknown, embErr)
			}
			if required {
				return fmt.Errorf("%w: usable revocation evidence not found", ErrRevocationUnknown)
			}
		}
		if leafChecked {
			return nil
		}
		if required {
			return fmt.Errorf("%w: usable revocation evidence not found", ErrRevocationUnknown)
		}
		return ErrRevocationNotChecked
	}
}

// offlineRevocationFreshArchive 校验吊销证据时间窗口并支持XAdES-XL/A归档证据（thisUpdate晚于历史时间戳at但不晚于archiveCeiling）
// 入参: thisUpdate 生效时间, nextUpdate 下次更新时间, at 验证锚点时间, archiveCeiling 归档证据上限时间（零值表示非归档实时校验）, maxAge 最大允许有效时长
// 返回: bool 证据是否处于新鲜或合法归档有效窗口内
func offlineRevocationFreshArchive(thisUpdate, nextUpdate, at, archiveCeiling time.Time, maxAge time.Duration) bool {
	if thisUpdate.IsZero() || maxAge < 0 {
		return false
	}
	if !thisUpdate.After(at) {
		if maxAge > 0 && at.Sub(thisUpdate) > maxAge {
			return false
		}
		if nextUpdate.IsZero() {
			return maxAge > 0
		}
		return nextUpdate.After(thisUpdate) && at.Before(nextUpdate)
	}
	if archiveCeiling.IsZero() || thisUpdate.After(archiveCeiling) {
		return false
	}
	if !nextUpdate.IsZero() && !nextUpdate.After(thisUpdate) {
		return false
	}
	return true
}

// offlineRevocationIssuerValid 校验直接颁发者CA资质、省略KeyUsage放行/CertSign标志、签名、有效期与关键扩展
// 入参: cert 目标证书, issuer 候选直接颁发者证书, at 验证锚点时间
// 返回: bool 是否为合法直接CA, string 拒绝原因
func offlineRevocationIssuerValid(cert, issuer *x509.Certificate, at time.Time) (bool, string) {
	if cert == nil || issuer == nil {
		return false, "invalid revocation issuer"
	}
	if !issuer.IsCA {
		return false, "revocation issuer is not a CA"
	}
	if issuer.KeyUsage != 0 && issuer.KeyUsage&x509.KeyUsageCertSign == 0 {
		return false, "revocation issuer lacks CertSign usage"
	}
	if !bytes.Equal(cert.RawIssuer, issuer.RawSubject) {
		return false, "revocation issuer subject mismatch"
	}
	if err := cert.CheckSignatureFrom(issuer); err != nil {
		return false, "certificate issuer signature mismatch"
	}
	if len(issuer.UnhandledCriticalExtensions) != 0 || at.Before(issuer.NotBefore) || at.After(issuer.NotAfter) {
		return false, "invalid revocation issuer validity"
	}
	return true, ""
}

// canonicalizeASN1RDN 规范化RFC 5280单个RelativeDistinguishedName中的AttributeTypeAndValue集合
// 入参: rdnBytes RDN内部字节内容
// 返回: string 规范化RDN键, bool 语法是否合法
func canonicalizeASN1RDN(rdnBytes []byte) (string, bool) {
	items, ok := ocspASN1Children(rdnBytes)
	if !ok || len(items) == 0 {
		return "", false
	}
	parts := make([]string, 0, len(items))
	for _, item := range items {
		var atv struct {
			Type  asn1.ObjectIdentifier
			Value asn1.RawValue
		}
		rest, err := asn1.Unmarshal(item.FullBytes, &atv)
		if err != nil || len(rest) != 0 || len(atv.Type) == 0 || len(atv.Value.FullBytes) == 0 {
			return "", false
		}
		var valKey string
		if atv.Value.Class == asn1.ClassUniversal && !atv.Value.IsCompound {
			switch atv.Value.Tag {
			case asn1.TagUTF8String, asn1.TagPrintableString, asn1.TagIA5String, asn1.TagT61String:
				valKey = "s:" + strings.ToLower(strings.Join(strings.Fields(string(atv.Value.Bytes)), " "))
			default:
				valKey = strconv.Itoa(atv.Value.Tag) + ":" + string(atv.Value.Bytes)
			}
		} else {
			valKey = "r:" + string(atv.Value.FullBytes)
		}
		parts = append(parts, atv.Type.String()+"="+valKey)
	}
	sort.Strings(parts)
	return strings.Join(parts, "+"), true
}

// canonicalizeASN1Name 规范化RFC 5280 DistinguishedName(RDNSequence)原始DER字节以便精确比较
// 入参: rawSeq RDNSequence完整DER编码字节
// 返回: string 规范化目录名键, bool 语法是否合法
func canonicalizeASN1Name(rawSeq []byte) (string, bool) {
	var seq asn1.RawValue
	rest, err := asn1.Unmarshal(rawSeq, &seq)
	if err != nil || len(rest) != 0 || seq.Class != asn1.ClassUniversal || seq.Tag != asn1.TagSequence || !seq.IsCompound {
		return "", false
	}
	rdns, ok := ocspASN1Children(seq.Bytes)
	if !ok {
		return "", false
	}
	parts := make([]string, 0, len(rdns))
	for _, rdn := range rdns {
		if rdn.Class != asn1.ClassUniversal || rdn.Tag != asn1.TagSet || !rdn.IsCompound {
			return "", false
		}
		key, rok := canonicalizeASN1RDN(rdn.Bytes)
		if !rok {
			return "", false
		}
		parts = append(parts, key)
	}
	return strings.Join(parts, "/"), true
}

// canonicalizeCRLGeneralName 校验并规范化RFC 5280 GeneralName以便进行分区分布点交集匹配
// 入参: gn ASN.1 GeneralName原始值
// 返回: crlDistPointName 规范化分布点名称, bool 语法是否合法
func canonicalizeCRLGeneralName(gn asn1.RawValue) (crlDistPointName, bool) {
	if gn.Class != asn1.ClassContextSpecific || gn.Tag < 0 || gn.Tag > 8 || len(gn.Bytes) == 0 {
		return crlDistPointName{}, false
	}
	switch gn.Tag {
	case 1:
		raw := string(gn.Bytes)
		if raw == "" || strings.IndexByte(raw, 0) >= 0 {
			return crlDistPointName{}, false
		}
		if atIdx := strings.LastIndexByte(raw, '@'); atIdx >= 0 {
			raw = raw[:atIdx+1] + strings.ToLower(raw[atIdx+1:])
		}
		return crlDistPointName{tag: 1, key: raw}, true
	case 2:
		raw := string(gn.Bytes)
		if raw == "" || strings.IndexByte(raw, 0) >= 0 {
			return crlDistPointName{}, false
		}
		return crlDistPointName{tag: 2, key: strings.ToLower(raw)}, true
	case 4:
		if !gn.IsCompound {
			return crlDistPointName{}, false
		}
		dnKey, ok := canonicalizeASN1Name(gn.Bytes)
		if !ok {
			return crlDistPointName{}, false
		}
		return crlDistPointName{tag: 4, key: dnKey}, true
	case 6:
		raw := string(gn.Bytes)
		if raw == "" || strings.IndexByte(raw, 0) >= 0 {
			return crlDistPointName{}, false
		}
		key := raw
		if u, uerr := url.Parse(raw); uerr == nil && u.Scheme != "" {
			u.Scheme = strings.ToLower(u.Scheme)
			u.Host = strings.ToLower(u.Host)
			key = u.String()
		}
		return crlDistPointName{tag: 6, key: key}, true
	default:
		return crlDistPointName{tag: gn.Tag, key: string(gn.Bytes)}, true
	}
}

// parseOfflineCRLDPName 解析RFC 5280 DistributionPointName(fullName或nameRelativeToCRLIssuer)并展开规范化名称列表
// 入参: dpn DistributionPointName ASN.1原始值, issuerSubject 直接颁发者Subject DER字节（用于展开相对RDN）
// 返回: []crlDistPointName 规范化分布点名称列表, error 语法非法错误
func parseOfflineCRLDPName(dpn asn1.RawValue, issuerSubject []byte) ([]crlDistPointName, error) {
	if dpn.Class != asn1.ClassContextSpecific || !dpn.IsCompound || len(dpn.Bytes) == 0 {
		return nil, errors.New("invalid CRL IDP distributionPoint")
	}
	switch dpn.Tag {
	case 0:
		items, ok := ocspASN1Children(dpn.Bytes)
		if !ok || len(items) == 0 {
			return nil, errors.New("invalid CRL IDP distributionPoint")
		}
		out := make([]crlDistPointName, 0, len(items))
		for _, item := range items {
			gn, gok := canonicalizeCRLGeneralName(item)
			if !gok {
				return nil, errors.New("invalid CRL IDP distributionPoint")
			}
			out = append(out, gn)
		}
		return out, nil
	case 1:
		rdnKey, rok := canonicalizeASN1RDN(dpn.Bytes)
		if !rok {
			return nil, errors.New("invalid CRL IDP distributionPoint")
		}
		if len(issuerSubject) > 0 {
			if issuerDN, iok := canonicalizeASN1Name(issuerSubject); iok {
				fullDN := rdnKey
				if issuerDN != "" {
					fullDN = issuerDN + "/" + rdnKey
				}
				return []crlDistPointName{{tag: 4, key: fullDN}}, nil
			}
		}
		return []crlDistPointName{{tag: -1, key: rdnKey}}, nil
	default:
		return nil, errors.New("invalid CRL IDP distributionPoint")
	}
}

// crlDistNamesIntersect 判断两组规范化RFC 5280分布点名称是否存在非空交集
// 入参: a 分布点名称集合甲, b 分布点名称集合乙
// 返回: bool 是否存在至少一个完全相同的分布点名称
func crlDistNamesIntersect(a, b []crlDistPointName) bool {
	for _, x := range a {
		for _, y := range b {
			if x.tag == y.tag && x.key == y.key {
				return true
			}
		}
	}
	return false
}

// crlDistNamesScopeKey 将分布点名称集合排序去重后生成稳定的分区作用域标识键
// 入参: names 规范化分布点名称列表
// 返回: string 稳定的分区作用域键
func crlDistNamesScopeKey(names []crlDistPointName) string {
	if len(names) == 0 {
		return ""
	}
	keys := make([]string, 0, len(names))
	for _, n := range names {
		keys = append(keys, strconv.Itoa(n.tag)+":"+n.key)
	}
	sort.Strings(keys)
	uniq := keys[:0]
	for _, k := range keys {
		if len(uniq) == 0 || uniq[len(uniq)-1] != k {
			uniq = append(uniq, k)
		}
	}
	return strings.Join(uniq, "\x00")
}

// extractCertCRLDistributionPoints 提取目标证书2.5.29.31扩展中属于直接颁发者的规范化分布点名称集合
// 入参: cert 目标证书, directIssuerRaw 直接CRL颁发者Subject DER字节
// 返回: []crlDistPointName 规范化分布点名称列表, bool 证书是否声明了有效的直接CDP
func extractCertCRLDistributionPoints(cert *x509.Certificate, directIssuerRaw []byte) ([]crlDistPointName, bool) {
	if cert == nil {
		return nil, false
	}
	issuerRaw := directIssuerRaw
	if len(issuerRaw) == 0 {
		issuerRaw = cert.RawIssuer
	}
	issuerDN, hasIssuerDN := canonicalizeASN1Name(issuerRaw)
	foundExt := false
	var out []crlDistPointName
	for _, ext := range cert.Extensions {
		if ext.Id.String() != "2.5.29.31" {
			continue
		}
		foundExt = true
		var seq asn1.RawValue
		rest, err := asn1.Unmarshal(ext.Value, &seq)
		if err != nil || len(rest) != 0 || seq.Class != asn1.ClassUniversal || seq.Tag != asn1.TagSequence || !seq.IsCompound {
			return nil, false
		}
		dps, ok := ocspASN1Children(seq.Bytes)
		if !ok || len(dps) == 0 {
			return nil, false
		}
		for _, dpRaw := range dps {
			if dpRaw.Class != asn1.ClassUniversal || dpRaw.Tag != asn1.TagSequence || !dpRaw.IsCompound {
				return nil, false
			}
			fields, fok := ocspASN1Children(dpRaw.Bytes)
			if !fok {
				return nil, false
			}
			var dpField *asn1.RawValue
			var crlIssuerField *asn1.RawValue
			for i := range fields {
				f := &fields[i]
				if f.Class != asn1.ClassContextSpecific {
					continue
				}
				switch f.Tag {
				case 0:
					dpField = f
				case 2:
					crlIssuerField = f
				}
			}
			var crlIssuerNames []crlDistPointName
			if crlIssuerField != nil {
				if !crlIssuerField.IsCompound || len(crlIssuerField.Bytes) == 0 {
					continue
				}
				ciItems, ciOK := ocspASN1Children(crlIssuerField.Bytes)
				if !ciOK || len(ciItems) == 0 {
					continue
				}
				matchesDirect := false
				for _, ci := range ciItems {
					gn, gok := canonicalizeCRLGeneralName(ci)
					if !gok {
						crlIssuerNames = nil
						break
					}
					crlIssuerNames = append(crlIssuerNames, gn)
					if hasIssuerDN && gn.tag == 4 && gn.key == issuerDN {
						matchesDirect = true
					}
				}
				if !matchesDirect || len(crlIssuerNames) == 0 {
					continue
				}
			}
			if dpField != nil {
				if !dpField.IsCompound || len(dpField.Bytes) == 0 {
					continue
				}
				var dpn asn1.RawValue
				dRest, derr := asn1.Unmarshal(dpField.Bytes, &dpn)
				if derr != nil || len(dRest) != 0 {
					continue
				}
				names, perr := parseOfflineCRLDPName(dpn, issuerRaw)
				if perr != nil {
					continue
				}
				out = append(out, names...)
			} else if len(crlIssuerNames) > 0 {
				out = append(out, crlIssuerNames...)
			}
		}
	}
	if !foundExt && len(cert.CRLDistributionPoints) > 0 {
		for _, rawURI := range cert.CRLDistributionPoints {
			if rawURI == "" || strings.IndexByte(rawURI, 0) >= 0 {
				continue
			}
			key := rawURI
			if u, uerr := url.Parse(rawURI); uerr == nil && u.Scheme != "" {
				u.Scheme = strings.ToLower(u.Scheme)
				u.Host = strings.ToLower(u.Host)
				key = u.String()
			}
			out = append(out, crlDistPointName{tag: 6, key: key})
		}
	}
	return out, len(out) > 0
}

// parseOfflineCRLIDPDetail 校验RFC 5280 IssuingDistributionPoint扩展、与目标证书CDP执行精确分区交集匹配并返回作用域键
// 入参: raw IDP扩展DER字节, cert 目标证书（可为nil）, crlIssuerRaw CRL颁发者Subject DER字节
// 返回: bool 是否覆盖目标证书与分区, string 完整作用域键, string 分布点分区键, error 扩展结构非法或不支持的间接/部分原因IDP错误
func parseOfflineCRLIDPDetail(raw []byte, cert *x509.Certificate, crlIssuerRaw []byte) (bool, string, string, error) {
	var idp struct {
		DistributionPoint          asn1.RawValue  `asn1:"optional,tag:0"`
		OnlyContainsUserCerts      bool           `asn1:"optional,tag:1"`
		OnlyContainsCACerts        bool           `asn1:"optional,tag:2"`
		OnlySomeReasons            asn1.BitString `asn1:"optional,tag:3"`
		IndirectCRL                bool           `asn1:"optional,tag:4"`
		OnlyContainsAttributeCerts bool           `asn1:"optional,tag:5"`
	}
	rest, uerr := asn1.Unmarshal(raw, &idp)
	if uerr != nil || len(rest) != 0 || idp.IndirectCRL || idp.OnlySomeReasons.BitLength != 0 || idp.OnlyContainsAttributeCerts || (idp.OnlyContainsUserCerts && idp.OnlyContainsCACerts) {
		return false, "", "", errors.New("scoped or indirect CRL IDP not supported")
	}
	kindPrefix := "all|"
	if idp.OnlyContainsUserCerts {
		kindPrefix = "user|"
	} else if idp.OnlyContainsCACerts {
		kindPrefix = "ca|"
	}
	var idpNames []crlDistPointName
	dpScopeKey := ""
	if len(idp.DistributionPoint.FullBytes) != 0 {
		if idp.DistributionPoint.Class != asn1.ClassContextSpecific || idp.DistributionPoint.Tag != 0 || !idp.DistributionPoint.IsCompound || len(idp.DistributionPoint.Bytes) == 0 {
			return false, "", "", errors.New("invalid CRL IDP distributionPoint")
		}
		var dpn asn1.RawValue
		dRest, derr := asn1.Unmarshal(idp.DistributionPoint.Bytes, &dpn)
		if derr != nil || len(dRest) != 0 {
			return false, "", "", errors.New("invalid CRL IDP distributionPoint")
		}
		issuerRaw := crlIssuerRaw
		if len(issuerRaw) == 0 && cert != nil {
			issuerRaw = cert.RawIssuer
		}
		names, perr := parseOfflineCRLDPName(dpn, issuerRaw)
		if perr != nil {
			return false, "", "", perr
		}
		idpNames = names
		dpScopeKey = crlDistNamesScopeKey(idpNames)
	}
	scopeKey := kindPrefix + dpScopeKey
	if cert != nil && ((idp.OnlyContainsUserCerts && cert.IsCA) || (idp.OnlyContainsCACerts && !cert.IsCA)) {
		return false, scopeKey, dpScopeKey, nil
	}
	if len(idpNames) > 0 {
		if cert == nil {
			return false, scopeKey, dpScopeKey, nil
		}
		certNames, hasCDP := extractCertCRLDistributionPoints(cert, crlIssuerRaw)
		if !hasCDP || !crlDistNamesIntersect(idpNames, certNames) {
			return false, scopeKey, dpScopeKey, nil
		}
	}
	return true, scopeKey, dpScopeKey, nil
}

// parseOfflineCRLIDP 校验RFC 5280 IssuingDistributionPoint扩展并判断CRL作用域与分布点分区是否覆盖目标证书
// 入参: raw IDP扩展DER字节, cert 目标证书（可为nil）
// 返回: bool 是否覆盖目标证书类型与分布点分区, error 扩展结构非法或不支持的间接/部分原因IDP错误
func parseOfflineCRLIDP(raw []byte, cert *x509.Certificate) (bool, error) {
	var issuerRaw []byte
	if cert != nil {
		issuerRaw = cert.RawIssuer
	}
	match, _, _, err := parseOfflineCRLIDPDetail(raw, cert, issuerRaw)
	return match, err
}

// isCompromiseRevocationReason 判断RFC 5280吊销原因码是否属于私钥或颁发机构密钥泄露类原因
// 入参: reason RFC 5280 CRLReason枚举值
// 返回: bool 是否为keyCompromise、cACompromise或aACompromise
func isCompromiseRevocationReason(reason int) bool {
	return reason == 1 || reason == 2 || reason == 10
}

// archiveRevocationIsValidAt 按RFC 5280与XAdES归档语义结合吊销时间、私钥泄露原因码及invalidityDate判定证书在历史锚点时间at是否仍有效
// 入参: at 验证锚点时间, archiveCeiling 归档上限时间, thisUpdate 证据生效时间, revokedAt 吊销时间, reasonCode 吊销原因码, invalidityDate 可选失效日期
// 返回: bool 证书在锚点时间at是否可视为有效
func archiveRevocationIsValidAt(at, archiveCeiling, thisUpdate, revokedAt time.Time, reasonCode int, invalidityDate time.Time) bool {
	if archiveCeiling.IsZero() || !thisUpdate.After(at) || !revokedAt.After(at) {
		return false
	}
	if !invalidityDate.IsZero() {
		return invalidityDate.After(at)
	}
	if isCompromiseRevocationReason(reasonCode) {
		return false
	}
	return true
}

// evalOfflineCRLFallbackMeta 在x509.ParseRevocationList因非关键扩展被标Critical等原因拒收时通过ASN.1验签提取CA版本与分区元数据
// 入参: raw CRL原始DER字节, cert 目标证书, issuer 直接CA颁发者证书, origErr 原始解析错误
// 返回: offlineCRLResult 带已验证版本元数据的失败结果（无法验签时仅返回原始错误）
func evalOfflineCRLFallbackMeta(raw []byte, cert, issuer *x509.Certificate, origErr error) offlineCRLResult {
	fail := offlineCRLResult{err: fmt.Errorf("invalid CRL: %w", origErr)}
	var outer struct {
		TBS     asn1.RawValue
		SigAlg  pkix.AlgorithmIdentifier
		SigBits asn1.BitString
	}
	rest, err := asn1.Unmarshal(raw, &outer)
	if err != nil || len(rest) != 0 || outer.TBS.Class != asn1.ClassUniversal || outer.TBS.Tag != asn1.TagSequence {
		return fail
	}
	if issuer == nil || (issuer.KeyUsage != 0 && issuer.KeyUsage&x509.KeyUsageCRLSign == 0) {
		return fail
	}
	var fields []asn1.RawValue
	tbsRest := outer.TBS.Bytes
	for len(tbsRest) > 0 {
		var item asn1.RawValue
		tbsRest, err = asn1.Unmarshal(tbsRest, &item)
		if err != nil {
			return fail
		}
		fields = append(fields, item)
	}
	idx := 0
	if idx < len(fields) && fields[idx].Class == asn1.ClassUniversal && fields[idx].Tag == asn1.TagInteger {
		idx++
	}
	if idx+3 > len(fields) {
		return fail
	}
	var tbsSigAlg pkix.AlgorithmIdentifier
	if _, err := asn1.Unmarshal(fields[idx].FullBytes, &tbsSigAlg); err != nil || !tbsSigAlg.Algorithm.Equal(outer.SigAlg.Algorithm) {
		return fail
	}
	idx++
	rawIssuer := fields[idx].FullBytes
	if !bytes.Equal(rawIssuer, issuer.RawSubject) {
		return fail
	}
	idx++
	var thisUpdate time.Time
	if _, err := asn1.Unmarshal(fields[idx].FullBytes, &thisUpdate); err != nil || thisUpdate.IsZero() {
		return fail
	}
	idx++
	var nextUpdate time.Time
	if idx < len(fields) && fields[idx].Class == asn1.ClassUniversal && (fields[idx].Tag == asn1.TagUTCTime || fields[idx].Tag == asn1.TagGeneralizedTime) {
		if _, err := asn1.Unmarshal(fields[idx].FullBytes, &nextUpdate); err == nil {
			idx++
		}
	}
	if idx < len(fields) && fields[idx].Class == asn1.ClassUniversal && fields[idx].Tag == asn1.TagSequence {
		idx++
	}
	var exts []pkix.Extension
	if idx < len(fields) && fields[idx].Class == asn1.ClassContextSpecific && fields[idx].Tag == 0 {
		if _, err := asn1.Unmarshal(fields[idx].Bytes, &exts); err != nil {
			return fail
		}
	}
	var digAlg pkix.AlgorithmIdentifier
	switch {
	case outer.SigAlg.Algorithm.Equal(oidSHA1WithRSA), outer.SigAlg.Algorithm.Equal(oidECDSAWithSHA1):
		digAlg.Algorithm = oidHashSHA1
	case outer.SigAlg.Algorithm.Equal(oidSHA256WithRSA), outer.SigAlg.Algorithm.Equal(oidECDSAWithSHA256):
		digAlg.Algorithm = oidHashSHA256
	case outer.SigAlg.Algorithm.Equal(oidSHA384WithRSA), outer.SigAlg.Algorithm.Equal(oidECDSAWithSHA384):
		digAlg.Algorithm = oidHashSHA384
	case outer.SigAlg.Algorithm.Equal(oidSHA512WithRSA), outer.SigAlg.Algorithm.Equal(oidECDSAWithSHA512):
		digAlg.Algorithm = oidHashSHA512
	case outer.SigAlg.Algorithm.Equal(oidRSASSAPSS):
		if hID, _, ok := parseCMSRSAPSSParams(outer.SigAlg.Parameters); ok {
			switch hID {
			case crypto.SHA1:
				digAlg.Algorithm = oidHashSHA1
			case crypto.SHA256:
				digAlg.Algorithm = oidHashSHA256
			case crypto.SHA384:
				digAlg.Algorithm = oidHashSHA384
			case crypto.SHA512:
				digAlg.Algorithm = oidHashSHA512
			}
		}
	}
	if !verifyCMSSignature(issuer, digAlg, outer.SigAlg, outer.TBS.FullBytes, outer.SigBits.RightAlign()) {
		return fail
	}
	res := offlineCRLResult{
		validIssuerSig: true,
		thisUpdate:     thisUpdate,
		nextUpdate:     nextUpdate,
		scopeKey:       "all|",
		err:            fmt.Errorf("invalid CRL: %w", origErr),
	}
	for _, ext := range exts {
		switch ext.Id.String() {
		case "2.5.29.35":
			var aki struct {
				KeyIdentifier []byte `asn1:"optional,tag:0"`
			}
			if _, aerr := asn1.Unmarshal(ext.Value, &aki); aerr == nil && len(aki.KeyIdentifier) != 0 && len(issuer.SubjectKeyId) != 0 && !bytes.Equal(aki.KeyIdentifier, issuer.SubjectKeyId) {
				return fail
			}
		case "2.5.29.20":
			var num *big.Int
			if nRest, nerr := asn1.Unmarshal(ext.Value, &num); nerr == nil && len(nRest) == 0 && num != nil {
				res.crlNumber = num
			}
		case "2.5.29.27":
			var baseNum *big.Int
			res.isDelta = true
			if dRest, derr := asn1.Unmarshal(ext.Value, &baseNum); derr == nil && len(dRest) == 0 && baseNum != nil && baseNum.Sign() >= 0 {
				res.baseCRLNumber = baseNum
			}
		case "2.5.29.28":
			if _, sk, dpSk, ierr := parseOfflineCRLIDPDetail(ext.Value, cert, rawIssuer); ierr == nil {
				res.scopeKey = sk
				res.dpScopeKey = dpSk
			}
		}
	}
	return res
}

// evalOfflineCRLDetail 解析并校验单份完整CRL或Delta CRL的签名、扩展、分区匹配、新鲜度与目标证书吊销条目
// 入参: raw CRL原始DER字节, cert 目标证书, issuer 直接CA颁发者证书, at 验证锚点时间, archiveCeiling 归档证据上限时间, maxAge 最大允许有效时长
// 返回: offlineCRLResult 结构化CRL校验结果
func evalOfflineCRLDetail(raw []byte, cert, issuer *x509.Certificate, at, archiveCeiling time.Time, maxAge time.Duration) offlineCRLResult {
	crl, err := x509.ParseRevocationList(raw)
	if err != nil {
		return evalOfflineCRLFallbackMeta(raw, cert, issuer, err)
	}
	if len(crl.Raw) != len(raw) {
		return offlineCRLResult{err: errors.New("trailing CRL data")}
	}
	if !bytes.Equal(crl.RawIssuer, issuer.RawSubject) {
		return offlineCRLResult{status: "skip"}
	}
	if len(crl.AuthorityKeyId) != 0 && len(issuer.SubjectKeyId) != 0 && !bytes.Equal(crl.AuthorityKeyId, issuer.SubjectKeyId) {
		return offlineCRLResult{status: "skip"}
	}
	if issuer.KeyUsage != 0 && issuer.KeyUsage&x509.KeyUsageCRLSign == 0 {
		return offlineCRLResult{err: errors.New("revocation issuer lacks CRLSign usage")}
	}
	if err := crl.CheckSignatureFrom(issuer); err != nil {
		return offlineCRLResult{err: fmt.Errorf("CRL signature invalid: %w", err)}
	}
	res := offlineCRLResult{
		validIssuerSig: true,
		thisUpdate:     crl.ThisUpdate,
		nextUpdate:     crl.NextUpdate,
		crlNumber:      crl.Number,
		scopeKey:       "all|",
	}
	var extErr error
	idpSkip := false
	for i, ext := range crl.Extensions {
		for _, prev := range crl.Extensions[:i] {
			if ext.Id.Equal(prev.Id) {
				if extErr == nil {
					extErr = errors.New("duplicate CRL extension")
				}
			}
		}
		switch ext.Id.String() {
		case "2.5.29.35":
			if ext.Critical && extErr == nil {
				extErr = errors.New("invalid critical CRL authority key extension")
			}
		case "2.5.29.20":
			if ext.Critical && extErr == nil {
				extErr = errors.New("invalid critical CRL number extension")
			}
		case "2.5.29.27":
			var baseNum *big.Int
			dRest, derr := asn1.Unmarshal(ext.Value, &baseNum)
			if derr != nil || len(dRest) != 0 || baseNum == nil || baseNum.Sign() < 0 {
				if extErr == nil {
					extErr = errors.New("invalid delta CRL indicator")
				}
				res.isDelta = true
				continue
			}
			if crl.Number == nil || crl.Number.Cmp(baseNum) <= 0 {
				if extErr == nil {
					extErr = errors.New("invalid delta CRL number")
				}
				res.isDelta = true
				res.baseCRLNumber = baseNum
				continue
			}
			res.isDelta = true
			res.baseCRLNumber = baseNum
		case "2.5.29.28":
			scopeMatch, sk, dpSk, ierr := parseOfflineCRLIDPDetail(ext.Value, cert, crl.RawIssuer)
			if ierr != nil {
				if extErr == nil {
					extErr = ierr
				}
				continue
			}
			res.scopeKey = sk
			res.dpScopeKey = dpSk
			if !scopeMatch {
				idpSkip = true
			}
		default:
			if ext.Critical && extErr == nil {
				extErr = errors.New("unsupported critical CRL extension")
			}
		}
	}
	if extErr != nil {
		res.err = extErr
		return res
	}
	if idpSkip {
		res.status = "skip"
		return res
	}
	if !offlineRevocationFreshArchive(crl.ThisUpdate, crl.NextUpdate, at, archiveCeiling, maxAge) {
		res.err = errors.New("stale or future CRL")
		return res
	}
	var matched *x509.RevocationListEntry
	var matchedReason int
	var matchedInvalidity time.Time
	for i := range crl.RevokedCertificateEntries {
		entry := &crl.RevokedCertificateEntries[i]
		for _, ext := range entry.Extensions {
			if ext.Id.String() == "2.5.29.29" {
				res.err = errors.New("unsupported CRL entry extension")
				return res
			}
		}
		if entry.SerialNumber == nil || cert.SerialNumber == nil || entry.SerialNumber.Cmp(cert.SerialNumber) != 0 {
			continue
		}
		if matched != nil {
			res.err = errors.New("duplicate CRL certificate entry")
			return res
		}
		reasonCode := entry.ReasonCode
		var invalidityDate time.Time
		for j, ext := range entry.Extensions {
			for _, prev := range entry.Extensions[:j] {
				if ext.Id.Equal(prev.Id) {
					res.err = errors.New("duplicate CRL entry extension")
					return res
				}
			}
			if ext.Critical {
				res.err = errors.New("unsupported CRL entry extension")
				return res
			}
			switch ext.Id.String() {
			case "2.5.29.21":
				var reason asn1.Enumerated
				rest, rerr := asn1.Unmarshal(ext.Value, &reason)
				if rerr != nil || len(rest) != 0 || reason < 0 || reason > 10 || reason == 7 {
					res.err = errors.New("invalid CRL reason code")
					return res
				}
				reasonCode = int(reason)
			case "2.5.29.24":
				var invTime time.Time
				rest, ierr := asn1.UnmarshalWithParams(ext.Value, &invTime, "generalized")
				if ierr != nil || len(rest) != 0 || invTime.IsZero() || invTime.After(crl.ThisUpdate) {
					res.err = errors.New("invalid CRL invalidityDate")
					return res
				}
				invalidityDate = invTime
			}
		}
		if reasonCode == 8 {
			if !res.isDelta {
				res.err = errors.New("removeFromCRL not valid in complete CRL")
				return res
			}
			if entry.RevocationTime.IsZero() || entry.RevocationTime.After(crl.ThisUpdate) {
				res.err = errors.New("invalid or future CRL revocation time")
				return res
			}
			res.deltaRemovedFromCRL = true
			res.deltaRemoveTime = entry.RevocationTime
			matched = entry
			matchedReason = reasonCode
			matchedInvalidity = invalidityDate
			continue
		}
		if entry.RevocationTime.IsZero() || entry.RevocationTime.After(crl.ThisUpdate) {
			res.err = errors.New("invalid or future CRL revocation time")
			return res
		}
		matched = entry
		matchedReason = reasonCode
		matchedInvalidity = invalidityDate
	}
	if matched != nil {
		if matchedReason == 8 {
			res.status = "delta_good"
			return res
		}
		if archiveRevocationIsValidAt(at, archiveCeiling, crl.ThisUpdate, matched.RevocationTime, matchedReason, matchedInvalidity) {
			if res.isDelta {
				res.status = "delta_good"
			} else {
				res.status = "good"
			}
			return res
		}
		res.status = "revoked"
		if matchedReason == 6 {
			res.revokedHold = true
		}
		return res
	}
	if res.isDelta {
		res.status = "delta_good"
	} else {
		res.status = "good"
	}
	return res
}

// offlineRemoveFromCRLValidAt 校验Delta CRL的removeFromCRL解除暂停记录在当前或归档锚点时间是否生效
// 入参: delta 合法新鲜Delta CRL结果, at 验证锚点时间, archiveCeiling 归档证据上限时间
// 返回: bool 解除暂停记录在锚点时间是否合规有效
func offlineRemoveFromCRLValidAt(delta offlineCRLResult, at, archiveCeiling time.Time) bool {
	if !delta.deltaRemovedFromCRL {
		return false
	}
	if !archiveCeiling.IsZero() {
		if delta.thisUpdate.After(at) || delta.deltaRemoveTime.IsZero() || delta.deltaRemoveTime.After(at) {
			return false
		}
	}
	return true
}

// offlineDeltaMatchesBase 按RFC 5280第5.2.4节判断合法新鲜Delta CRL是否与指定完整Base CRL同作用域且编号时间匹配
// 入参: delta 合法新鲜Delta CRL结果, base 候选完整Base CRL结果, at 验证锚点时间, archiveCeiling 归档证据上限时间
// 返回: bool 两者是否可组合生效
func offlineDeltaMatchesBase(delta, base offlineCRLResult, at, archiveCeiling time.Time) bool {
	if !delta.isDelta || delta.status != "delta_good" || base.isDelta || !base.validIssuerSig {
		return false
	}
	if base.status == "revoked" {
		if !base.revokedHold || !offlineRemoveFromCRLValidAt(delta, at, archiveCeiling) {
			return false
		}
	} else if base.status != "good" {
		return false
	}
	if base.scopeKey != delta.scopeKey {
		return false
	}
	if base.crlNumber == nil || delta.baseCRLNumber == nil || delta.crlNumber == nil {
		return false
	}
	if base.crlNumber.Cmp(delta.baseCRLNumber) < 0 || delta.crlNumber.Cmp(base.crlNumber) <= 0 {
		return false
	}
	if base.thisUpdate.After(delta.thisUpdate) {
		return false
	}
	if !base.nextUpdate.IsZero() && base.nextUpdate.Before(delta.thisUpdate) {
		return false
	}
	return true
}

// offlineDeltaHasMatchingBase 检查同颁发者全量CRL结果列表中是否存在与指定Delta CRL配对的有效完整Base CRL
// 入参: delta 合法新鲜Delta CRL结果, allRes 同颁发者全量CRL校验结果列表, at 验证锚点时间, archiveCeiling 归档证据上限时间
// 返回: bool 是否找到配套有效Base CRL
func offlineDeltaHasMatchingBase(delta offlineCRLResult, allRes []offlineCRLResult, at, archiveCeiling time.Time) bool {
	for i := range allRes {
		if offlineDeltaMatchesBase(delta, allRes[i], at, archiveCeiling) {
			return true
		}
	}
	return false
}

// offlineHoldReleasedByDelta 检查Base CRL或Delta CRL中certificateHold吊销状态是否已被同颁发者同作用域更新证据按时间锚点合规解除
// 入参: holdRes 命中certificateHold的CRL结果, allRes 同颁发者全量CRL校验结果列表, at 验证锚点时间, archiveCeiling 归档证据上限时间
// 返回: bool 是否已被同作用域更新证据合规解除暂停
func offlineHoldReleasedByDelta(holdRes offlineCRLResult, allRes []offlineCRLResult, at, archiveCeiling time.Time) bool {
	if !holdRes.revokedHold {
		return false
	}
	if !holdRes.isDelta {
		for i := range allRes {
			if allRes[i].deltaRemovedFromCRL && offlineDeltaMatchesBase(allRes[i], holdRes, at, archiveCeiling) {
				return true
			}
		}
		return false
	}
	for i := range allRes {
		cand := allRes[i]
		if cand.scopeKey != holdRes.scopeKey {
			continue
		}
		if cand.crlNumber == nil || holdRes.crlNumber == nil || cand.crlNumber.Cmp(holdRes.crlNumber) <= 0 {
			continue
		}
		if cand.thisUpdate.Before(holdRes.thisUpdate) || !crlVersionNewer(cand.thisUpdate, cand.crlNumber, holdRes.thisUpdate, holdRes.crlNumber) {
			continue
		}
		if cand.isDelta && cand.status == "delta_good" && offlineRemoveFromCRLValidAt(cand, at, archiveCeiling) && offlineDeltaHasMatchingBase(cand, allRes, at, archiveCeiling) {
			return true
		}
		if !cand.isDelta && cand.status == "good" && cand.validIssuerSig && (archiveCeiling.IsZero() || !cand.thisUpdate.After(at)) {
			return true
		}
	}
	return false
}

// evalOfflineCRLBatchForIssuers 按同颁发者同分区范围统一评估一批CRL、执行Delta CRL吊销拦截/Base组合与新版CRL对称覆盖校验
// 入参: ctx 取消上下文, cert 目标证书, issuers 直接CA颁发者列表, batchCRLs 当前批次待评估CRL列表, allCRLs 全部可用参考CRL集合, at 验证锚点时间, archiveCeiling 归档证据上限时间, maxAge 最大允许有效时长
// 返回: bool 是否存在有效未吊销CRL证据, error 硬失败错误, error 孤立不完整Delta CRL错误, error 明确吊销或取消错误
func evalOfflineCRLBatchForIssuers(ctx context.Context, cert *x509.Certificate, issuers []*x509.Certificate, batchCRLs, allCRLs [][]byte, at, archiveCeiling time.Time, maxAge time.Duration) (bool, error, error, error) {
	upperBound := at
	if !archiveCeiling.IsZero() {
		upperBound = archiveCeiling
	}
	allByIssuer := make([][]offlineCRLResult, len(issuers))
	scopes := make([]map[string]*offlineCRLScopeState, len(issuers))
	for ii, issuer := range issuers {
		scopes[ii] = make(map[string]*offlineCRLScopeState)
		getScope := func(dp string) *offlineCRLScopeState {
			st, ok := scopes[ii][dp]
			if !ok {
				st = &offlineCRLScopeState{}
				scopes[ii][dp] = st
			}
			return st
		}
		for _, rawCRL := range allCRLs {
			if len(rawCRL) == 0 {
				continue
			}
			if err := ctx.Err(); err != nil {
				return false, nil, nil, err
			}
			res := evalOfflineCRLDetail(rawCRL, cert, issuer, at, archiveCeiling, maxAge)
			if res.status == "skip" {
				continue
			}
			allByIssuer[ii] = append(allByIssuer[ii], res)
		}
		for i := range allByIssuer[ii] {
			res := allByIssuer[ii][i]
			if res.status == "revoked" && !offlineHoldReleasedByDelta(res, allByIssuer[ii], at, archiveCeiling) {
				return false, nil, nil, fmt.Errorf("%w by CRL", ErrCertRevoked)
			}
		}
		for i := range allByIssuer[ii] {
			res := allByIssuer[ii][i]
			if !res.isDelta && res.status == "good" {
				st := getScope(res.dpScopeKey)
				if !st.hasGoodVer || crlVersionNewer(res.thisUpdate, res.crlNumber, st.bestGoodTU, st.bestGoodNum) {
					st.bestGoodTU = res.thisUpdate
					st.bestGoodNum = res.crlNumber
					st.hasGoodVer = true
				}
			} else if res.isDelta && res.status == "delta_good" && offlineDeltaHasMatchingBase(res, allByIssuer[ii], at, archiveCeiling) {
				st := getScope(res.dpScopeKey)
				if !st.hasGoodVer || crlVersionNewer(res.thisUpdate, res.crlNumber, st.bestGoodTU, st.bestGoodNum) {
					st.bestGoodTU = res.thisUpdate
					st.bestGoodNum = res.crlNumber
					st.hasGoodVer = true
				}
			} else if res.status == "" && res.validIssuerSig && !res.thisUpdate.After(upperBound) {
				st := getScope(res.dpScopeKey)
				if !st.hasFailVer || crlVersionNewer(res.thisUpdate, res.crlNumber, st.latestFailTU, st.latestFailNum) {
					st.latestFailTU = res.thisUpdate
					st.latestFailNum = res.crlNumber
					st.latestFailErr = res.err
					st.hasFailVer = true
				}
			}
		}
		for _, st := range scopes[ii] {
			if st.hasFailVer && (!st.hasGoodVer || crlVersionNewer(st.latestFailTU, st.latestFailNum, st.bestGoodTU, st.bestGoodNum)) {
				st.superseded = true
			}
		}
	}
	hasGood := false
	var hardErr error
	var deltaErr error
	for _, rawCRL := range batchCRLs {
		if len(rawCRL) == 0 {
			continue
		}
		if err := ctx.Err(); err != nil {
			return false, nil, nil, err
		}
		evGood := false
		evSkippedBySig := false
		evSupersededFail := false
		evDeltaIncomplete := false
		allSkipped := true
		var evHardErr error
		for ii, issuer := range issuers {
			if err := ctx.Err(); err != nil {
				return false, nil, nil, err
			}
			res := evalOfflineCRLDetail(rawCRL, cert, issuer, at, archiveCeiling, maxAge)
			if res.status == "skip" {
				if res.validIssuerSig {
					evSkippedBySig = true
				}
				continue
			}
			allSkipped = false
			st := scopes[ii][res.dpScopeKey]
			switch res.status {
			case "revoked":
				if res.revokedHold && offlineHoldReleasedByDelta(res, allByIssuer[ii], at, archiveCeiling) {
					if st != nil && st.superseded {
						if evHardErr == nil {
							if st.latestFailErr != nil {
								evHardErr = st.latestFailErr
							} else {
								evHardErr = errors.New("newer CRL superseded older CRL")
							}
						}
					} else {
						evGood = true
					}
				} else {
					return false, nil, nil, fmt.Errorf("%w by CRL", ErrCertRevoked)
				}
			case "good":
				if st != nil && st.superseded {
					if evHardErr == nil {
						if st.latestFailErr != nil {
							evHardErr = st.latestFailErr
						} else {
							evHardErr = errors.New("newer CRL superseded older CRL")
						}
					}
				} else {
					evGood = true
				}
			case "delta_good":
				if offlineDeltaHasMatchingBase(res, allByIssuer[ii], at, archiveCeiling) {
					if st != nil && st.superseded {
						if evHardErr == nil {
							if st.latestFailErr != nil {
								evHardErr = st.latestFailErr
							} else {
								evHardErr = errors.New("newer CRL superseded older CRL")
							}
						}
					} else {
						evGood = true
					}
				} else {
					evDeltaIncomplete = true
				}
			default:
				if res.validIssuerSig && !res.thisUpdate.After(upperBound) && st != nil && !st.superseded && st.hasGoodVer && crlVersionNewer(st.bestGoodTU, st.bestGoodNum, res.thisUpdate, res.crlNumber) {
					evSupersededFail = true
				} else if evHardErr == nil {
					evHardErr = res.err
				}
			}
		}
		if evGood {
			hasGood = true
		} else if !allSkipped && !evSkippedBySig && !evSupersededFail {
			if evHardErr != nil && hardErr == nil {
				hardErr = evHardErr
			} else if evDeltaIncomplete && deltaErr == nil {
				deltaErr = errDeltaCRLNotSupported
			}
		}
	}
	return hasGood, hardErr, deltaErr, nil
}

// verifyOfflineCRLAt 携带可选归档上限时间按RFC 5280校验单份完整或Delta直接CRL的签名、扩展、分区匹配、新鲜度与目标证书吊销状态
// 入参: raw CRL原始DER字节, cert 目标证书, issuer 直接CA颁发者证书, at 验证锚点时间, archiveCeiling 归档证据上限时间, maxAge 最大允许有效时长
// 返回: string 状态("good"/"revoked"/"skip"), error 校验失败错误
func verifyOfflineCRLAt(raw []byte, cert, issuer *x509.Certificate, at, archiveCeiling time.Time, maxAge time.Duration) (string, error) {
	res := evalOfflineCRLDetail(raw, cert, issuer, at, archiveCeiling, maxAge)
	switch res.status {
	case "skip":
		return "skip", nil
	case "revoked":
		return "revoked", nil
	case "good":
		return "good", nil
	case "delta_good":
		return "", errDeltaCRLNotSupported
	default:
		return "", res.err
	}
}

// ocspASN1Children 拆解ASN.1 SEQUENCE内部全部直接子元素
// 入参: raw SEQUENCE内容字节
// 返回: []asn1.RawValue 直接子元素切片, bool 是否完整无残留解析成功
func ocspASN1Children(raw []byte) ([]asn1.RawValue, bool) {
	var out []asn1.RawValue
	cur := raw
	for len(cur) > 0 {
		var item asn1.RawValue
		rest, err := asn1.Unmarshal(cur, &item)
		if err != nil {
			return nil, false
		}
		out = append(out, item)
		cur = rest
	}
	return out, true
}

// ocspExtractSPKIKeyBytes 提取证书SubjectPublicKeyInfo中的公钥比特串字节
// 入参: cert X.509证书
// 返回: []byte 公钥字节, error 解析错误
func ocspExtractSPKIKeyBytes(cert *x509.Certificate) ([]byte, error) {
	var spki struct {
		Algorithm pkix.AlgorithmIdentifier
		Key       asn1.BitString
	}
	rest, err := asn1.Unmarshal(cert.RawSubjectPublicKeyInfo, &spki)
	if err != nil || len(rest) != 0 {
		return nil, errors.New("invalid certificate public key info")
	}
	return spki.Key.RightAlign(), nil
}

// ocspMatchResponderCert 判断候选证书是否匹配OCSP响应者byName或byKey标识
// 入参: cert 候选证书, rawName 响应者主题DER, keyHash 响应者公钥哈希
// 返回: bool 是否匹配
func ocspMatchResponderCert(cert *x509.Certificate, rawName, keyHash []byte) bool {
	if cert == nil {
		return false
	}
	if len(rawName) > 0 {
		return bytes.Equal(rawName, cert.RawSubject)
	}
	keyBytes, err := ocspExtractSPKIKeyBytes(cert)
	if err != nil {
		return false
	}
	s1 := sha1.Sum(keyBytes)
	if bytes.Equal(keyHash, s1[:]) {
		return true
	}
	s256 := sha256.Sum256(keyBytes)
	return bytes.Equal(keyHash, s256[:])
}

// verifyOCSPBasicSignature 验证BasicOCSPResponse对TBSResponseData的密码学签名（支持RSA/RSA-PSS/ECDSA/Ed25519）
// 入参: responder OCSP响应者证书, sigAlg ASN.1签名算法标识, tbs TBSResponseData原始DER字节, sig 签名字节
// 返回: error 验签失败或算法不支持错误
func verifyOCSPBasicSignature(responder *x509.Certificate, sigAlg pkix.AlgorithmIdentifier, tbs, sig []byte) error {
	if responder == nil || len(sig) == 0 {
		return errors.New("invalid OCSP signature input")
	}
	switch {
	case sigAlg.Algorithm.Equal(oidEd25519):
		pub, ok := responder.PublicKey.(ed25519.PublicKey)
		if !ok || !ed25519.Verify(pub, tbs, sig) {
			return errors.New("invalid OCSP Ed25519 signature")
		}
		return nil
	case sigAlg.Algorithm.Equal(oidSHA1WithRSA):
		return responder.CheckSignature(x509.SHA1WithRSA, tbs, sig)
	case sigAlg.Algorithm.Equal(oidSHA256WithRSA):
		return responder.CheckSignature(x509.SHA256WithRSA, tbs, sig)
	case sigAlg.Algorithm.Equal(oidSHA384WithRSA):
		return responder.CheckSignature(x509.SHA384WithRSA, tbs, sig)
	case sigAlg.Algorithm.Equal(oidSHA512WithRSA):
		return responder.CheckSignature(x509.SHA512WithRSA, tbs, sig)
	case sigAlg.Algorithm.Equal(oidRSASSAPSS):
		pub, ok := responder.PublicKey.(*rsa.PublicKey)
		if !ok {
			return errors.New("OCSP responder key is not RSA")
		}
		pssHashID, saltLen, pok := parseCMSRSAPSSParams(sigAlg.Parameters)
		if !pok {
			return errors.New("invalid OCSP RSA-PSS parameters")
		}
		var h hash.Hash
		switch pssHashID {
		case crypto.SHA1:
			h = sha1.New()
		case crypto.SHA256:
			h = sha256.New()
		case crypto.SHA384:
			h = sha512.New384()
		case crypto.SHA512:
			h = sha512.New()
		default:
			return errors.New("unsupported OCSP RSA-PSS hash")
		}
		h.Write(tbs)
		return rsa.VerifyPSS(pub, pssHashID, h.Sum(nil), sig, &rsa.PSSOptions{SaltLength: saltLen, Hash: pssHashID})
	case sigAlg.Algorithm.Equal(oidECDSAWithSHA1):
		return responder.CheckSignature(x509.ECDSAWithSHA1, tbs, sig)
	case sigAlg.Algorithm.Equal(oidECDSAWithSHA256):
		return responder.CheckSignature(x509.ECDSAWithSHA256, tbs, sig)
	case sigAlg.Algorithm.Equal(oidECDSAWithSHA384):
		return responder.CheckSignature(x509.ECDSAWithSHA384, tbs, sig)
	case sigAlg.Algorithm.Equal(oidECDSAWithSHA512):
		return responder.CheckSignature(x509.ECDSAWithSHA512, tbs, sig)
	default:
		return fmt.Errorf("unsupported OCSP signature algorithm %s", sigAlg.Algorithm.String())
	}
}

// parseIssuerSignedCRLVersion 解析并验证由目标CA签发且覆盖目标证书作用域的非Delta完整CRL生效时间与序列号
// 入参: raw CRL原始DER字节, cert 目标证书（可为nil）, issuer 直接CA颁发者证书
// 返回: time.Time 生效时间ThisUpdate, *big.Int CRL编号, bool 是否属于该CA、签名合法且覆盖目标证书作用域
func parseIssuerSignedCRLVersion(raw []byte, cert, issuer *x509.Certificate) (time.Time, *big.Int, bool) {
	crl, err := x509.ParseRevocationList(raw)
	if err != nil || len(crl.Raw) != len(raw) {
		return time.Time{}, nil, false
	}
	if !bytes.Equal(crl.RawIssuer, issuer.RawSubject) {
		return time.Time{}, nil, false
	}
	if len(crl.AuthorityKeyId) != 0 && len(issuer.SubjectKeyId) != 0 && !bytes.Equal(crl.AuthorityKeyId, issuer.SubjectKeyId) {
		return time.Time{}, nil, false
	}
	if issuer.KeyUsage != 0 && issuer.KeyUsage&x509.KeyUsageCRLSign == 0 {
		return time.Time{}, nil, false
	}
	if err := crl.CheckSignatureFrom(issuer); err != nil {
		return time.Time{}, nil, false
	}
	for i, ext := range crl.Extensions {
		for _, prev := range crl.Extensions[:i] {
			if ext.Id.Equal(prev.Id) {
				return time.Time{}, nil, false
			}
		}
		switch ext.Id.String() {
		case "2.5.29.27":
			return time.Time{}, nil, false
		case "2.5.29.28":
			scopeMatch, _, _, ierr := parseOfflineCRLIDPDetail(ext.Value, cert, crl.RawIssuer)
			if ierr != nil || !scopeMatch {
				return time.Time{}, nil, false
			}
		}
	}
	return crl.ThisUpdate, crl.Number, true
}

// crlVersionNewer 判断第一份CRL的版本（生效时间优先、同时间比CRL编号）是否严格新于第二份CRL
// 入参: tA CRL甲生效时间, nA CRL甲编号, tB CRL乙生效时间, nB CRL乙编号
// 返回: bool 甲是否严格更新于乙
func crlVersionNewer(tA time.Time, nA *big.Int, tB time.Time, nB *big.Int) bool {
	if tA.After(tB) {
		return true
	}
	if tA.Equal(tB) && nA != nil && nB != nil && nA.Cmp(nB) > 0 {
		return true
	}
	return false
}

// verifyOfflineOCSPAt 携带可选归档上限时间按RFC 6960校验OCSP响应并遍历全部同Subject候选响应者证书
// 入参: raw OCSPResponse DER字节, cert 目标证书, issuer 直接CA颁发者证书, extraCerts 附加证书池, responderCRLs 用于核查委托响应者的离线CRL列表, requireResponderRev 无ocsp-nocheck委托响应者是否强制要求CRL确认, at 验证锚点时间, archiveCeiling 归档证据上限时间, maxAge 最大允许有效时长
// 返回: string 状态("good"/"revoked"/"unknown"/"skip"), error 校验失败错误
func verifyOfflineOCSPAt(raw []byte, cert, issuer *x509.Certificate, extraCerts []*x509.Certificate, responderCRLs [][]byte, requireResponderRev bool, at, archiveCeiling time.Time, maxAge time.Duration) (string, error) {
	var outer struct {
		Status asn1.Enumerated
		Bytes  struct {
			Type     asn1.ObjectIdentifier
			Response []byte
		} `asn1:"optional,explicit,tag:0"`
	}
	rest, err := asn1.Unmarshal(raw, &outer)
	if err != nil || len(rest) != 0 || outer.Status != 0 || !outer.Bytes.Type.Equal(oidOCSPBasicResponse) || len(outer.Bytes.Response) == 0 {
		return "", errors.New("invalid OCSP response")
	}
	var basic struct {
		TBSResponseData    asn1.RawValue
		SignatureAlgorithm pkix.AlgorithmIdentifier
		Signature          asn1.BitString
		Certs              []asn1.RawValue `asn1:"optional,explicit,tag:0"`
	}
	rest, err = asn1.Unmarshal(outer.Bytes.Response, &basic)
	if err != nil || len(rest) != 0 || basic.TBSResponseData.Tag != asn1.TagSequence || basic.Signature.BitLength == 0 || basic.Signature.BitLength%8 != 0 {
		return "", errors.New("invalid BasicOCSPResponse")
	}
	var data struct {
		Version    int `asn1:"optional,explicit,tag:0"`
		Responder  asn1.RawValue
		ProducedAt time.Time `asn1:"generalized"`
		Responses  []asn1.RawValue
		Extensions []pkix.Extension `asn1:"optional,explicit,tag:1"`
	}
	rest, err = asn1.Unmarshal(basic.TBSResponseData.FullBytes, &data)
	if err != nil || len(rest) != 0 || data.Version != 0 {
		return "", errors.New("invalid OCSP ResponseData")
	}
	for _, ext := range data.Extensions {
		if ext.Critical {
			return "", errors.New("unsupported critical OCSP extension")
		}
	}
	issuerKeyBytes, err := ocspExtractSPKIKeyBytes(issuer)
	if err != nil {
		return "", err
	}
	matched := 0
	var hit []asn1.RawValue
	for _, singleRaw := range data.Responses {
		fields, ok := ocspASN1Children(singleRaw.Bytes)
		if !ok || len(fields) < 3 {
			return "", errors.New("invalid OCSP SingleResponse")
		}
		idFields, ok := ocspASN1Children(fields[0].Bytes)
		if !ok || len(idFields) != 4 {
			return "", errors.New("invalid OCSP CertID")
		}
		var hashAlg pkix.AlgorithmIdentifier
		hRest, herr := asn1.Unmarshal(idFields[0].FullBytes, &hashAlg)
		if herr != nil || len(hRest) != 0 {
			return "", errors.New("invalid OCSP CertID hash algorithm")
		}
		_, hashNew, hOK := rfc3161HashSpec(hashAlg.Algorithm)
		if !hOK {
			return "", fmt.Errorf("unsupported OCSP CertID hash %s", hashAlg.Algorithm.String())
		}
		var serial *big.Int
		sRest, serr := asn1.Unmarshal(idFields[3].FullBytes, &serial)
		if serr != nil || len(sRest) != 0 || serial == nil {
			return "", errors.New("invalid OCSP CertID serial")
		}
		var nameHash, keyHash []byte
		if nRest, nerr := asn1.Unmarshal(idFields[1].FullBytes, &nameHash); nerr != nil || len(nRest) != 0 {
			return "", errors.New("invalid OCSP issuerNameHash")
		}
		if kRest, kerr := asn1.Unmarshal(idFields[2].FullBytes, &keyHash); kerr != nil || len(kRest) != 0 {
			return "", errors.New("invalid OCSP issuerKeyHash")
		}
		if cert.SerialNumber == nil || serial.Cmp(cert.SerialNumber) != 0 {
			continue
		}
		hn := hashNew()
		hn.Write(issuer.RawSubject)
		wantName := hn.Sum(nil)
		hk := hashNew()
		hk.Write(issuerKeyBytes)
		wantKey := hk.Sum(nil)
		if !bytes.Equal(nameHash, wantName) || !bytes.Equal(keyHash, wantKey) {
			continue
		}
		matched++
		hit = fields
	}
	if matched == 0 {
		return "skip", nil
	}
	if matched > 1 {
		return "", errors.New("OCSP certificate status ambiguous")
	}
	var rawResponderName, responderKeyHash []byte
	switch {
	case data.Responder.Class == asn1.ClassContextSpecific && data.Responder.Tag == 1 && len(data.Responder.Bytes) > 0:
		rawResponderName = data.Responder.Bytes
	case data.Responder.Class == asn1.ClassContextSpecific && data.Responder.Tag == 2:
		kRest, kerr := asn1.Unmarshal(data.Responder.Bytes, &responderKeyHash)
		if kerr != nil || len(kRest) != 0 || len(responderKeyHash) == 0 {
			return "", errors.New("invalid OCSP responder key hash")
		}
	default:
		return "", errors.New("invalid OCSP ResponderID")
	}
	var candidates []*x509.Certificate
	seenCand := make(map[string]bool)
	addCand := func(c *x509.Certificate) {
		if c == nil || len(c.Raw) == 0 {
			return
		}
		k := string(c.Raw)
		if seenCand[k] {
			return
		}
		if ocspMatchResponderCert(c, rawResponderName, responderKeyHash) {
			seenCand[k] = true
			candidates = append(candidates, c)
		}
	}
	addCand(issuer)
	for _, rawCert := range basic.Certs {
		cand, cerr := x509.ParseCertificate(rawCert.FullBytes)
		if cerr != nil {
			return "", fmt.Errorf("invalid OCSP responder certificate: %w", cerr)
		}
		addCand(cand)
	}
	for _, cand := range extraCerts {
		addCand(cand)
	}
	if len(candidates) == 0 {
		return "", errors.New("OCSP responder certificate not found")
	}
	isArchive := !archiveCeiling.IsZero()
	sigRaw := basic.Signature.RightAlign()
	var responder *x509.Certificate
	var sigFailErr error
	var signerErr error
	for _, cand := range candidates {
		if serr := verifyOCSPBasicSignature(cand, basic.SignatureAlgorithm, basic.TBSResponseData.FullBytes, sigRaw); serr != nil {
			if sigFailErr == nil {
				sigFailErr = fmt.Errorf("OCSP signature invalid: %w", serr)
			}
			continue
		}
		isDelegatedResponder := !bytes.Equal(cand.Raw, issuer.Raw)
		hasOCSPNoCheck := false
		badNoCheck := false
		for _, ext := range cand.Extensions {
			if ext.Id.Equal(oidOCSPNoCheck) {
				if len(ext.Value) != 0 && !bytes.Equal(ext.Value, []byte{0x05, 0x00}) {
					badNoCheck = true
					break
				}
				hasOCSPNoCheck = true
				break
			}
		}
		if badNoCheck {
			if signerErr == nil {
				signerErr = errors.New("invalid OCSP nocheck extension value")
			}
			continue
		}
		if isDelegatedResponder {
			if !bytes.Equal(cand.RawIssuer, issuer.RawSubject) || cand.CheckSignatureFrom(issuer) != nil {
				if signerErr == nil {
					signerErr = errors.New("OCSP responder is not issued by certificate issuer")
				}
				continue
			}
			hasOCSPUsage := false
			for _, eku := range cand.ExtKeyUsage {
				if eku == x509.ExtKeyUsageOCSPSigning {
					hasOCSPUsage = true
					break
				}
			}
			if !hasOCSPUsage || (cand.KeyUsage != 0 && cand.KeyUsage&x509.KeyUsageDigitalSignature == 0) {
				if signerErr == nil {
					signerErr = errors.New("unauthorized OCSP responder certificate")
				}
				continue
			}
		}
		badCrit := false
		for _, oid := range cand.UnhandledCriticalExtensions {
			if !(isDelegatedResponder && oid.Equal(oidOCSPNoCheck)) {
				badCrit = true
				break
			}
		}
		if badCrit {
			if signerErr == nil {
				signerErr = errors.New("OCSP responder certificate not valid at verification time")
			}
			continue
		}
		timeInvalid := data.ProducedAt.Before(cand.NotBefore) || data.ProducedAt.After(cand.NotAfter)
		if !timeInvalid && (!isArchive || !data.ProducedAt.After(at)) {
			timeInvalid = at.Before(cand.NotBefore) || at.After(cand.NotAfter)
		}
		if timeInvalid {
			if signerErr == nil {
				signerErr = errors.New("OCSP responder certificate not valid at verification time")
			}
			continue
		}
		if isDelegatedResponder && !hasOCSPNoCheck {
			respCheckTime := at
			if isArchive && !data.ProducedAt.IsZero() {
				respCheckTime = data.ProducedAt
			}
			respGood, respCRLErr, _, respRevErr := evalOfflineCRLBatchForIssuers(context.Background(), cand, []*x509.Certificate{issuer}, responderCRLs, responderCRLs, respCheckTime, archiveCeiling, maxAge)
			if respRevErr != nil {
				signerErr = errOCSPResponderRevoked
				continue
			}
			if !respGood {
				if respCRLErr != nil {
					if signerErr == nil {
						signerErr = fmt.Errorf("OCSP responder CRL check failed: %w", respCRLErr)
					}
					continue
				}
				if requireResponderRev {
					if signerErr == nil {
						signerErr = errors.New("OCSP responder certificate revocation status unknown")
					}
					continue
				}
			}
		}
		responder = cand
		break
	}
	if responder == nil {
		if signerErr != nil {
			return "", signerErr
		}
		if sigFailErr != nil {
			return "", sigFailErr
		}
		return "", errors.New("OCSP responder certificate not found")
	}
	var thisUpdate time.Time
	if tRest, terr := asn1.Unmarshal(hit[2].FullBytes, &thisUpdate); terr != nil || len(tRest) != 0 {
		return "", errors.New("invalid OCSP thisUpdate")
	}
	var nextUpdate time.Time
	var invalidityDate time.Time
	for _, extra := range hit[3:] {
		switch {
		case extra.Class == asn1.ClassContextSpecific && extra.Tag == 0:
			var t time.Time
			if tRest, terr := asn1.Unmarshal(extra.Bytes, &t); terr != nil || len(tRest) != 0 {
				return "", errors.New("invalid OCSP nextUpdate")
			}
			nextUpdate = t
		case extra.Class == asn1.ClassContextSpecific && extra.Tag == 1:
			var exts []pkix.Extension
			if eRest, eerr := asn1.Unmarshal(extra.Bytes, &exts); eerr != nil || len(eRest) != 0 {
				return "", errors.New("invalid OCSP singleExtensions")
			}
			for ei, ext := range exts {
				for _, prev := range exts[:ei] {
					if ext.Id.Equal(prev.Id) {
						return "", errors.New("duplicate OCSP single extension")
					}
				}
				if ext.Critical {
					return "", errors.New("unsupported critical OCSP single extension")
				}
				if ext.Id.Equal(oidInvalidityDate) {
					var invTime time.Time
					iRest, ierr := asn1.UnmarshalWithParams(ext.Value, &invTime, "generalized")
					if ierr != nil || len(iRest) != 0 || invTime.IsZero() || invTime.After(thisUpdate) {
						return "", errors.New("invalid OCSP invalidityDate")
					}
					invalidityDate = invTime
				}
			}
		default:
			return "", errors.New("unexpected OCSP SingleResponse field")
		}
	}
	producedTooLate := (!isArchive && data.ProducedAt.After(at)) || (isArchive && data.ProducedAt.After(archiveCeiling))
	if !offlineRevocationFreshArchive(thisUpdate, nextUpdate, at, archiveCeiling, maxAge) || producedTooLate || data.ProducedAt.Before(thisUpdate) {
		return "", errors.New("stale or future OCSP response")
	}
	statusField := hit[1]
	if statusField.Class != asn1.ClassContextSpecific {
		return "", errors.New("invalid OCSP CertStatus tag")
	}
	switch statusField.Tag {
	case 0:
		if len(statusField.Bytes) != 0 {
			return "", errors.New("invalid OCSP good status")
		}
		return "good", nil
	case 1:
		revFields, ok := ocspASN1Children(statusField.Bytes)
		if !ok || len(revFields) == 0 || len(revFields) > 2 {
			return "", errors.New("invalid OCSP RevokedInfo")
		}
		var revokedAt time.Time
		if rRest, rerr := asn1.Unmarshal(revFields[0].FullBytes, &revokedAt); rerr != nil || len(rRest) != 0 {
			return "", errors.New("invalid OCSP revocationTime")
		}
		if revokedAt.IsZero() || revokedAt.After(thisUpdate) {
			return "", errors.New("invalid or future OCSP revocation time")
		}
		reasonCode := 0
		if len(revFields) == 2 {
			if revFields[1].Class != asn1.ClassContextSpecific || revFields[1].Tag != 0 || !revFields[1].IsCompound {
				return "", errors.New("invalid OCSP revocationReason")
			}
			var reason asn1.Enumerated
			if rrRest, rrErr := asn1.Unmarshal(revFields[1].Bytes, &reason); rrErr != nil || len(rrRest) != 0 || reason < 0 || reason > 10 || reason == 7 || reason == 8 {
				return "", errors.New("invalid OCSP revocationReason")
			}
			reasonCode = int(reason)
		}
		if archiveRevocationIsValidAt(at, archiveCeiling, thisUpdate, revokedAt, reasonCode, invalidityDate) {
			return "good", nil
		}
		return "revoked", nil
	case 2:
		if len(statusField.Bytes) != 0 {
			return "", errors.New("invalid OCSP unknown status")
		}
		return "unknown", nil
	default:
		return "", errors.New("unsupported OCSP CertStatus")
	}
}

// xadesHasOptions 判断数字签名配置是否启用了任意XAdES高级扩展特性
// 入参: opts 数字签名签发配置
// 返回: bool 是否需要签发XAdES QualifyingProperties
func xadesHasOptions(opts DigitalSignatureOptions) bool {
	return opts.CommitmentType != "" ||
		opts.TimestampFunc != nil ||
		opts.PolicyID != "" ||
		len(opts.PolicyHash) > 0 ||
		len(opts.EncapsulatedCerts) > 0 ||
		len(opts.EncapsulatedCRLs) > 0 ||
		len(opts.EncapsulatedOCSPs) > 0 ||
		opts.RefsTimestampFunc != nil ||
		opts.ArchiveTimestampFunc != nil
}

// xadesDigestURIForHash 返回指定crypto.Hash对应的XML-DSig摘要算法URI与构造器
// 入参: h 哈希算法标识
// 返回: hash.Hash构造器, string 摘要算法URI, bool 是否受支持
func xadesDigestURIForHash(h crypto.Hash) (func() hash.Hash, string, bool) {
	switch h {
	case crypto.SHA1:
		return sha1.New, "http://www.w3.org/2000/09/xmldsig#sha1", true
	case crypto.SHA256:
		return sha256.New, "http://www.w3.org/2001/04/xmlenc#sha256", true
	case crypto.SHA384:
		return sha512.New384, "http://www.w3.org/2001/04/xmldsig-more#sha384", true
	case crypto.SHA512:
		return sha512.New, "http://www.w3.org/2001/04/xmlenc#sha512", true
	default:
		return nil, "", false
	}
}

// xadesEncodeIssuerSerialV2 按RFC 5035编码SigningCertificateV2所需的ASN.1 DER IssuerSerial字节
// 入参: cert X.509签名者证书
// 返回: []byte DER编码的IssuerSerial字节切片, error 编码错误
func xadesEncodeIssuerSerialV2(cert *x509.Certificate) ([]byte, error) {
	if cert == nil || cert.SerialNumber == nil || len(cert.RawIssuer) == 0 {
		return nil, ErrInvalidArgument
	}
	dirName := asn1.RawValue{
		Class:      asn1.ClassContextSpecific,
		Tag:        4,
		IsCompound: true,
		Bytes:      cert.RawIssuer,
	}
	return asn1.Marshal(xadesIssuerSerial{
		Issuer:       []asn1.RawValue{dirName},
		SerialNumber: cert.SerialNumber,
	})
}

// xadesBuildSignedPropsXML 生成标准XAdES SignedProperties节点（含SigningTime、SigningCertificate/V2、策略与承诺类型）
// 入参: opts 数字签名签发配置, signTime 签名UTC时间, hashID 哈希算法标识, hashNew 哈希构造器, digestURI 摘要算法URI
// 返回: []byte SignedProperties XML字节切片, error 构造或编码错误
func xadesBuildSignedPropsXML(opts DigitalSignatureOptions, signTime time.Time, hashID crypto.Hash, hashNew func() hash.Hash, digestURI string) ([]byte, error) {
	b64 := base64.StdEncoding.EncodeToString
	cert := opts.Certificates[0]
	ch := hashNew()
	ch.Write(cert.Raw)
	certDigestB64 := b64(ch.Sum(nil))
	issuerSerialDER, err := xadesEncodeIssuerSerialV2(cert)
	if err != nil {
		return nil, err
	}
	var buf bytes.Buffer
	buf.WriteString(`<xades:SignedProperties Id="idSignedProperties"><xades:SignedSignatureProperties>`)
	buf.WriteString(`<xades:SigningTime>`)
	buf.WriteString(signTime.Format("2006-01-02T15:04:05Z"))
	buf.WriteString(`</xades:SigningTime><xades:SigningCertificate><xades:Cert><xades:CertDigest><DigestMethod Algorithm="`)
	buf.WriteString(digestURI)
	buf.WriteString(`"/><DigestValue>`)
	buf.WriteString(certDigestB64)
	buf.WriteString(`</DigestValue></xades:CertDigest><xades:IssuerSerial><X509IssuerName>`)
	buf.Write(appendXMLEscaped(nil, cert.Issuer.String()))
	buf.WriteString(`</X509IssuerName><X509SerialNumber>`)
	buf.WriteString(cert.SerialNumber.String())
	buf.WriteString(`</X509SerialNumber></xades:IssuerSerial></xades:Cert></xades:SigningCertificate><xades:SigningCertificateV2><xades:Cert><xades:CertDigest><DigestMethod Algorithm="`)
	buf.WriteString(digestURI)
	buf.WriteString(`"/><DigestValue>`)
	buf.WriteString(certDigestB64)
	buf.WriteString(`</DigestValue></xades:CertDigest><xades:IssuerSerialV2>`)
	buf.WriteString(b64(issuerSerialDER))
	buf.WriteString(`</xades:IssuerSerialV2></xades:Cert></xades:SigningCertificateV2>`)
	if opts.PolicyID != "" || len(opts.PolicyHash) > 0 {
		pHashID := opts.PolicyHashAlgorithm
		if pHashID == 0 {
			pHashID = hashID
		}
		pHashNew, pDigestURI, ok := xadesDigestURIForHash(pHashID)
		if !ok {
			return nil, ErrInvalidArgument
		}
		pHashVal := opts.PolicyHash
		if len(pHashVal) == 0 {
			ph := pHashNew()
			ph.Write([]byte(opts.PolicyID))
			pHashVal = ph.Sum(nil)
		}
		buf.WriteString(`<xades:SignaturePolicyIdentifier><xades:SignaturePolicyId><xades:SigPolicyId><xades:Identifier>`)
		buf.Write(appendXMLEscaped(nil, opts.PolicyID))
		buf.WriteString(`</xades:Identifier></xades:SigPolicyId><xades:SigPolicyHash><DigestMethod Algorithm="`)
		buf.WriteString(pDigestURI)
		buf.WriteString(`"/><DigestValue>`)
		buf.WriteString(b64(pHashVal))
		buf.WriteString(`</DigestValue></xades:SigPolicyHash></xades:SignaturePolicyId></xades:SignaturePolicyIdentifier>`)
	} else {
		buf.WriteString(`<xades:SignaturePolicyIdentifier><xades:SignaturePolicyImplied/></xades:SignaturePolicyIdentifier>`)
	}
	buf.WriteString(`</xades:SignedSignatureProperties>`)
	if opts.CommitmentType != "" {
		buf.WriteString(`<xades:SignedDataObjectProperties><xades:CommitmentTypeIndication><xades:CommitmentTypeId><xades:Identifier>`)
		buf.Write(appendXMLEscaped(nil, opts.CommitmentType))
		buf.WriteString(`</xades:Identifier></xades:CommitmentTypeId><xades:AllSignedDataObjects/></xades:CommitmentTypeIndication></xades:SignedDataObjectProperties>`)
	}
	buf.WriteString(`</xades:SignedProperties>`)
	return buf.Bytes(), nil
}

// xadesBuildUnsignedPropsXMLWithLimits 携带深度与节点限额生成XAdES-T/C/X/XL/A各级UnsignedProperties节点
// 入参: ctx 取消上下文, opts 数字签名签发配置, sigID 签名元素ID, hashID 哈希标识, hashNew 哈希构造器, digestURI 摘要算法URI, refPayloads SignedInfo全部引用对象的规范化八位字节序列, siC14N 规范化SignedInfo字节, svC14N 规范化SignatureValue字节, keyInfoC14N 规范化KeyInfo字节, maxDepth 最大嵌套深度, maxNodes 最大C14N节点数
// 返回: []byte UnsignedProperties XML字节切片（无扩展时返回nil）, error 规范化、时间戳回调或取消错误
func xadesBuildUnsignedPropsXMLWithLimits(ctx context.Context, opts DigitalSignatureOptions, sigID string, hashID crypto.Hash, hashNew func() hash.Hash, digestURI string, refPayloads [][]byte, siC14N, svC14N, keyInfoC14N []byte, maxDepth, maxNodes int) ([]byte, error) {
	hasRefs := len(opts.EncapsulatedCerts) > 0 || len(opts.EncapsulatedCRLs) > 0 || len(opts.EncapsulatedOCSPs) > 0 || opts.RefsTimestampFunc != nil
	hasValues := len(opts.EncapsulatedCerts) > 0 || len(opts.EncapsulatedCRLs) > 0 || len(opts.EncapsulatedOCSPs) > 0
	if opts.TimestampFunc == nil && !hasRefs && !hasValues && opts.ArchiveTimestampFunc == nil {
		return nil, nil
	}
	b64 := base64.StdEncoding.EncodeToString
	c14nUnsignedElem := func(elemXML []byte) ([]byte, error) {
		if len(elemXML) == 0 {
			return nil, nil
		}
		var wrap bytes.Buffer
		wrap.WriteString(`<Signature xmlns="`)
		wrap.WriteString(xmlDSigNS)
		wrap.WriteString(`" Id="`)
		wrap.Write(appendXMLEscaped(nil, sigID))
		wrap.WriteString(`"><Object Id="idXAdESObject"><xades:QualifyingProperties xmlns:xades="`)
		wrap.WriteString(nsXAdES)
		wrap.WriteString(`" Target="#`)
		wrap.Write(appendXMLEscaped(nil, sigID))
		wrap.WriteString(`"><xades:UnsignedProperties><xades:UnsignedSignatureProperties>`)
		wrap.Write(elemXML)
		wrap.WriteString(`</xades:UnsignedSignatureProperties></xades:UnsignedProperties></xades:QualifyingProperties></Object></Signature>`)
		tree, err := parseC14NTreeWithLimits(wrap.Bytes(), maxDepth, maxNodes)
		if err != nil {
			return nil, err
		}
		uspNode, uspCtx := findC14NFirstDescendantByLocal(tree, nil, "UnsignedSignatureProperties")
		if uspNode == nil {
			return nil, fmt.Errorf("missing UnsignedSignatureProperties")
		}
		childCtx := extendC14NContext(uspCtx, uspNode)
		for _, ch := range uspNode.children {
			if ch != nil && !ch.isText && !ch.isComment && !ch.isPI {
				return canonicalizeC14NNode(ch, childCtx, c14nSpec{}, nil), nil
			}
		}
		return nil, fmt.Errorf("missing unsigned property element")
	}
	var inner bytes.Buffer
	var unsignedC14NParts [][]byte
	var sigTSC14N []byte
	if opts.TimestampFunc != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		h := hashNew()
		h.Write(svC14N)
		tsToken, err := opts.TimestampFunc(ctx, h.Sum(nil), hashID)
		if err != nil {
			return nil, err
		}
		if len(tsToken) == 0 {
			return nil, ErrInvalidArgument
		}
		var tsBuf bytes.Buffer
		tsBuf.WriteString(`<xades:SignatureTimeStamp Id="idSignatureTimeStamp"><CanonicalizationMethod Algorithm="`)
		tsBuf.WriteString(xmlC14N10URI)
		tsBuf.WriteString(`"/><xades:EncapsulatedTimeStamp>`)
		tsBuf.WriteString(b64(tsToken))
		tsBuf.WriteString(`</xades:EncapsulatedTimeStamp></xades:SignatureTimeStamp>`)
		sigTSC14N, err = c14nUnsignedElem(tsBuf.Bytes())
		if err != nil {
			return nil, err
		}
		inner.Write(tsBuf.Bytes())
		unsignedC14NParts = append(unsignedC14NParts, sigTSC14N)
	}
	var compCertRefsC14N []byte
	var compRevRefsC14N []byte
	if hasRefs {
		var refCerts [][]byte
		if len(opts.EncapsulatedCerts) > 0 {
			refCerts = opts.EncapsulatedCerts
		} else if len(opts.Certificates) > 1 {
			for _, c := range opts.Certificates[1:] {
				refCerts = append(refCerts, c.Raw)
			}
		} else if len(opts.Certificates) > 0 {
			refCerts = append(refCerts, opts.Certificates[0].Raw)
		}
		if len(refCerts) > 0 {
			var cb bytes.Buffer
			cb.WriteString(`<xades:CompleteCertificateRefs Id="idCompleteCertificateRefs"><xades:CertRefs>`)
			for _, der := range refCerts {
				if len(der) == 0 {
					continue
				}
				h := hashNew()
				h.Write(der)
				cb.WriteString(`<xades:Cert><xades:CertDigest><DigestMethod Algorithm="`)
				cb.WriteString(digestURI)
				cb.WriteString(`"/><DigestValue>`)
				cb.WriteString(b64(h.Sum(nil)))
				cb.WriteString(`</DigestValue></xades:CertDigest></xades:Cert>`)
			}
			cb.WriteString(`</xades:CertRefs></xades:CompleteCertificateRefs>`)
			var cerr error
			compCertRefsC14N, cerr = c14nUnsignedElem(cb.Bytes())
			if cerr != nil {
				return nil, cerr
			}
			inner.Write(cb.Bytes())
			unsignedC14NParts = append(unsignedC14NParts, compCertRefsC14N)
		}
		if len(opts.EncapsulatedCRLs) > 0 || len(opts.EncapsulatedOCSPs) > 0 {
			var rb bytes.Buffer
			rb.WriteString(`<xades:CompleteRevocationRefs Id="idCompleteRevocationRefs">`)
			if len(opts.EncapsulatedCRLs) > 0 {
				rb.WriteString(`<xades:CRLRefs>`)
				for _, crl := range opts.EncapsulatedCRLs {
					if len(crl) == 0 {
						continue
					}
					h := hashNew()
					h.Write(crl)
					rb.WriteString(`<xades:CRLRef><xades:DigestAlgAndValue><DigestMethod Algorithm="`)
					rb.WriteString(digestURI)
					rb.WriteString(`"/><DigestValue>`)
					rb.WriteString(b64(h.Sum(nil)))
					rb.WriteString(`</DigestValue></xades:DigestAlgAndValue></xades:CRLRef>`)
				}
				rb.WriteString(`</xades:CRLRefs>`)
			}
			if len(opts.EncapsulatedOCSPs) > 0 {
				rb.WriteString(`<xades:OCSPRefs>`)
				for _, ocsp := range opts.EncapsulatedOCSPs {
					if len(ocsp) == 0 {
						continue
					}
					h := hashNew()
					h.Write(ocsp)
					rb.WriteString(`<xades:OCSPRef><xades:DigestAlgAndValue><DigestMethod Algorithm="`)
					rb.WriteString(digestURI)
					rb.WriteString(`"/><DigestValue>`)
					rb.WriteString(b64(h.Sum(nil)))
					rb.WriteString(`</DigestValue></xades:DigestAlgAndValue></xades:OCSPRef>`)
				}
				rb.WriteString(`</xades:OCSPRefs>`)
			}
			rb.WriteString(`</xades:CompleteRevocationRefs>`)
			var rerr error
			compRevRefsC14N, rerr = c14nUnsignedElem(rb.Bytes())
			if rerr != nil {
				return nil, rerr
			}
			inner.Write(rb.Bytes())
			unsignedC14NParts = append(unsignedC14NParts, compRevRefsC14N)
		}
	}
	if opts.RefsTimestampFunc != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		h := hashNew()
		h.Write(svC14N)
		h.Write(sigTSC14N)
		h.Write(compCertRefsC14N)
		h.Write(compRevRefsC14N)
		rtsToken, err := opts.RefsTimestampFunc(ctx, h.Sum(nil), hashID)
		if err != nil {
			return nil, err
		}
		if len(rtsToken) == 0 {
			return nil, ErrInvalidArgument
		}
		var rtsBuf bytes.Buffer
		rtsBuf.WriteString(`<xades:SigAndRefsTimeStamp Id="idSigAndRefsTimeStamp"><CanonicalizationMethod Algorithm="`)
		rtsBuf.WriteString(xmlC14N10URI)
		rtsBuf.WriteString(`"/><xades:EncapsulatedTimeStamp>`)
		rtsBuf.WriteString(b64(rtsToken))
		rtsBuf.WriteString(`</xades:EncapsulatedTimeStamp></xades:SigAndRefsTimeStamp>`)
		rtsC14N, cerr := c14nUnsignedElem(rtsBuf.Bytes())
		if cerr != nil {
			return nil, cerr
		}
		inner.Write(rtsBuf.Bytes())
		unsignedC14NParts = append(unsignedC14NParts, rtsC14N)
	}
	if hasValues {
		if len(opts.EncapsulatedCerts) > 0 {
			var cvBuf bytes.Buffer
			cvBuf.WriteString(`<xades:CertificateValues Id="idCertificateValues">`)
			for _, der := range opts.EncapsulatedCerts {
				if len(der) == 0 {
					continue
				}
				cvBuf.WriteString(`<xades:EncapsulatedX509Certificate>`)
				cvBuf.WriteString(b64(der))
				cvBuf.WriteString(`</xades:EncapsulatedX509Certificate>`)
			}
			cvBuf.WriteString(`</xades:CertificateValues>`)
			cvC14N, cerr := c14nUnsignedElem(cvBuf.Bytes())
			if cerr != nil {
				return nil, cerr
			}
			inner.Write(cvBuf.Bytes())
			unsignedC14NParts = append(unsignedC14NParts, cvC14N)
		}
		if len(opts.EncapsulatedCRLs) > 0 || len(opts.EncapsulatedOCSPs) > 0 {
			var rvBuf bytes.Buffer
			rvBuf.WriteString(`<xades:RevocationValues Id="idRevocationValues">`)
			if len(opts.EncapsulatedCRLs) > 0 {
				rvBuf.WriteString(`<xades:CRLValues>`)
				for _, crl := range opts.EncapsulatedCRLs {
					if len(crl) == 0 {
						continue
					}
					rvBuf.WriteString(`<xades:EncapsulatedCRLValue>`)
					rvBuf.WriteString(b64(crl))
					rvBuf.WriteString(`</xades:EncapsulatedCRLValue>`)
				}
				rvBuf.WriteString(`</xades:CRLValues>`)
			}
			if len(opts.EncapsulatedOCSPs) > 0 {
				rvBuf.WriteString(`<xades:OCSPValues>`)
				for _, ocsp := range opts.EncapsulatedOCSPs {
					if len(ocsp) == 0 {
						continue
					}
					rvBuf.WriteString(`<xades:EncapsulatedOCSPValue>`)
					rvBuf.WriteString(b64(ocsp))
					rvBuf.WriteString(`</xades:EncapsulatedOCSPValue>`)
				}
				rvBuf.WriteString(`</xades:OCSPValues>`)
			}
			rvBuf.WriteString(`</xades:RevocationValues>`)
			rvC14N, cerr := c14nUnsignedElem(rvBuf.Bytes())
			if cerr != nil {
				return nil, cerr
			}
			inner.Write(rvBuf.Bytes())
			unsignedC14NParts = append(unsignedC14NParts, rvC14N)
		}
	}
	if opts.ArchiveTimestampFunc != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		h := hashNew()
		for _, rp := range refPayloads {
			h.Write(rp)
		}
		h.Write(siC14N)
		h.Write(svC14N)
		h.Write(keyInfoC14N)
		for _, part := range unsignedC14NParts {
			h.Write(part)
		}
		atsToken, err := opts.ArchiveTimestampFunc(ctx, h.Sum(nil), hashID)
		if err != nil {
			return nil, err
		}
		if len(atsToken) == 0 {
			return nil, ErrInvalidArgument
		}
		inner.WriteString(`<xades141:ArchiveTimeStamp xmlns:xades141="`)
		inner.WriteString(nsXAdES141)
		inner.WriteString(`" Id="idArchiveTimeStamp"><CanonicalizationMethod Algorithm="`)
		inner.WriteString(xmlC14N10URI)
		inner.WriteString(`"/><xades:EncapsulatedTimeStamp>`)
		inner.WriteString(b64(atsToken))
		inner.WriteString(`</xades:EncapsulatedTimeStamp></xades141:ArchiveTimeStamp>`)
	}
	if inner.Len() == 0 {
		return nil, nil
	}
	var out bytes.Buffer
	out.WriteString(`<xades:UnsignedProperties><xades:UnsignedSignatureProperties>`)
	out.Write(inner.Bytes())
	out.WriteString(`</xades:UnsignedSignatureProperties></xades:UnsignedProperties>`)
	return out.Bytes(), nil
}

// NewOPCPackage 创建空的独立可读可写OPC容器包（预置rels与xml默认内容类型）
// 返回: *OPCPackage 新建的独立OPC容器实例
func NewOPCPackage() *OPCPackage {
	return &OPCPackage{
		parts: make(map[string]*opcEditablePart),
		defaults: map[string]string{
			"rels": ctRels,
			"xml":  ctXML,
		},
		rels: make(map[string]*opcEditableRels),
	}
}

// openOPCPackageFromInternal 由内部只读opcPackage构造支持零解压直通复制的独立可读写OPCPackage
// 入参: src 已打开的只读opcPackage
// 返回: *OPCPackage 独立可读写OPC容器实例, error 关系读取错误
func openOPCPackageFromInternal(src *opcPackage) (*OPCPackage, error) {
	if src == nil {
		return nil, ErrNilArgument
	}
	pkg := &OPCPackage{
		srcPkg:   src,
		parts:    make(map[string]*opcEditablePart, src.entryCount()),
		defaults: src.defaultContentTypes(),
		rels:     make(map[string]*opcEditableRels),
	}
	if _, ok := pkg.defaults["rels"]; !ok {
		pkg.defaults["rels"] = ctRels
	}
	if _, ok := pkg.defaults["xml"]; !ok {
		pkg.defaults["xml"] = ctXML
	}
	for _, part := range src.listParts() {
		norm := normalizeOPCPartName(part)
		if norm == "" {
			continue
		}
		ovCT := src.partOverrideContentType(part)
		effCT := ovCT
		hasOv := ovCT != ""
		if effCT == "" {
			effCT = src.contentType(part)
		}
		var rawZip *opcFastZipReader
		rawIdx := -1
		if src.fastZip != nil {
			if fidx, fok := src.fastZip.lookup(norm); fok {
				rawZip = src.fastZip
				rawIdx = fidx
			}
		}
		var rawFile *zip.File
		if src.files != nil {
			rawFile = src.files[norm]
		}
		pkg.parts[norm] = &opcEditablePart{
			name:        part,
			contentType: effCT,
			hasOverride: hasOv,
			rawFile:     rawFile,
			rawZip:      rawZip,
			rawIdx:      rawIdx,
		}
	}
	addRelsEntry := func(norm, rawName string, zf *zip.File, fz *opcFastZipReader, fidx int) error {
		if !strings.HasSuffix(norm, ".rels") {
			return nil
		}
		srcPart, ok := opcSourcePartFromRelsPath(cleanOPCCanonPartPath(rawName))
		if !ok {
			return nil
		}
		srcKey := normalizeOPCPartName(srcPart)
		if srcPart != "" {
			if orig := src.partOriginalName(srcKey); orig != "" && src.hasPart(srcKey) {
				srcPart = orig
			}
		}
		rels, err := src.partRelsList(srcPart)
		if err != nil {
			return err
		}
		pkg.rels[srcKey] = &opcEditableRels{
			sourcePart: srcPart,
			rels:       rels,
			rawFile:    zf,
			rawZip:     fz,
			rawIdx:     fidx,
		}
		return nil
	}
	if src.fastZip != nil && src.files == nil {
		for _, slot := range src.fastZip.slots {
			if slot == 0 {
				continue
			}
			fidx := int(slot - 1)
			norm := src.fastZip.key(fidx)
			if err := addRelsEntry(norm, src.fastZip.rawName(fidx), nil, src.fastZip, fidx); err != nil {
				return nil, err
			}
		}
	} else {
		for norm, f := range src.files {
			var rawZip *opcFastZipReader
			rawIdx := -1
			if src.fastZip != nil {
				if fidx, fok := src.fastZip.lookup(norm); fok {
					rawZip = src.fastZip
					rawIdx = fidx
				}
			}
			if err := addRelsEntry(norm, f.Name, f, rawZip, rawIdx); err != nil {
				return nil, err
			}
		}
	}
	return pkg, nil
}

// OpenOPCPackage 从随机读取器打开独立可读可写OPC容器，支持可选ReaderOption（含口令/密钥解密与限额），写出时未修改条目自动走零解压直通复制
// 入参: r 随机读取器, size 输入字节总长度, opts 可选阅读器配置项
// 返回: *OPCPackage 独立可读写OPC容器实例, error 打开、解密或解析错误
func OpenOPCPackage(r io.ReaderAt, size int64, opts ...ReaderOption) (*OPCPackage, error) {
	return OpenOPCPackageContext(context.Background(), r, size, opts...)
}

// OpenOPCPackageContext 携带上下文与可选ReaderOption（含口令/私钥解密与WithContainerLimits）从随机读取器打开独立可读可写OPC容器
// 入参: ctx 取消上下文, r 随机读取器, size 输入字节总长度, opts 可选阅读器配置项
// 返回: *OPCPackage 独立可读写OPC容器实例, error 打开、解密、取消、限额或解析错误
func OpenOPCPackageContext(ctx context.Context, r io.ReaderAt, size int64, opts ...ReaderOption) (*OPCPackage, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if r == nil {
		return nil, ErrNilArgument
	}
	if size <= 0 {
		return nil, ErrUnsupportedFormat
	}
	cfg := applyReaderOptions(opts)
	defer func() {
		clear(cfg.password)
		cfg.password = nil
	}()
	enc, err := isEncryptedCFBContextWithLimits(ctx, r, size, cfg.limits)
	if err != nil {
		if errors.Is(err, ErrIRMProtected) || errors.Is(err, ErrLimitExceeded) || errors.Is(err, context.Canceled) || errors.Is(err, context.DeadlineExceeded) {
			return nil, err
		}
		return nil, ErrUnsupportedFormat
	}
	srcRA := r
	srcSize := size
	var decCloser io.Closer
	closeDec := func() {
		if decCloser != nil {
			_ = decCloser.Close()
			decCloser = nil
		}
	}
	if enc {
		decRA, plainSize, _, derr := decryptOOXMLWithKeyContextWithLimits(ctx, r, size, cfg.password, cfg.decryptionKey, cfg.skipIntegrity, cfg.limits)
		clear(cfg.password)
		cfg.password = nil
		if derr != nil {
			return nil, derr
		}
		if c, ok := decRA.(io.Closer); ok {
			decCloser = c
		}
		if err := ctx.Err(); err != nil {
			closeDec()
			return nil, err
		}
		srcRA = decRA
		srcSize = plainSize
	} else {
		clear(cfg.password)
		cfg.password = nil
	}
	src, err := openOPCWithLimits(srcRA, srcSize, cfg.limits)
	if err != nil {
		closeDec()
		if errors.Is(err, ErrLimitExceeded) {
			return nil, err
		}
		return nil, fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	src.warning = cfg.warning
	src.strict = cfg.strict
	if cfg.strict {
		if err := src.validateStrict(); err != nil {
			closeDec()
			return nil, err
		}
	}
	if err := ctx.Err(); err != nil {
		closeDec()
		return nil, err
	}
	pkg, err := openOPCPackageFromInternal(src)
	if err != nil {
		closeDec()
		return nil, err
	}
	pkg.decCloser = decCloser
	return pkg, nil
}

// OpenOPCPackageBytes 从内存字节切片打开独立可读可写OPC容器，支持可选ReaderOption（含口令/密钥解密与限额）
// 入参: data OPC文档原始字节切片, opts 可选阅读器配置项
// 返回: *OPCPackage 独立可读写OPC容器实例, error 打开、解密或解析错误
func OpenOPCPackageBytes(data []byte, opts ...ReaderOption) (*OPCPackage, error) {
	return OpenOPCPackageBytesContext(context.Background(), data, opts...)
}

// OpenOPCPackageBytesContext 携带上下文与可选ReaderOption（含口令/密钥解密与WithContainerLimits）从内存字节切片打开独立可读可写OPC容器
// 入参: ctx 取消上下文, data OPC文档原始字节切片, opts 可选阅读器配置项
// 返回: *OPCPackage 独立可读写OPC容器实例, error 打开、解密、取消、限额或解析错误
func OpenOPCPackageBytesContext(ctx context.Context, data []byte, opts ...ReaderOption) (*OPCPackage, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if len(data) == 0 {
		return nil, ErrUnsupportedFormat
	}
	return OpenOPCPackageContext(ctx, bytes.NewReader(data), int64(len(data)), opts...)
}

// openOPCPackageContextWithLimits 携带上下文与容器安全限额从随机读取器打开独立可读写OPC容器
// 入参: ctx 取消上下文, r 随机读取器, size 输入字节总长度, limits 容器安全限额配置
// 返回: *OPCPackage 独立可读写OPC容器实例, error 打开、解密、取消、限额或解析错误
func openOPCPackageContextWithLimits(ctx context.Context, r io.ReaderAt, size int64, limits ContainerLimits) (*OPCPackage, error) {
	return OpenOPCPackageContext(ctx, r, size, WithContainerLimits(limits))
}

// openOPCPackageBytesContextWithLimits 携带上下文与容器安全限额从内存字节切片打开独立可读写OPC容器
// 入参: ctx 取消上下文, data OPC文档原始字节切片, limits 容器安全限额配置
// 返回: *OPCPackage 独立可读写OPC容器实例, error 打开、解密、取消、限额或解析错误
func openOPCPackageBytesContextWithLimits(ctx context.Context, data []byte, limits ContainerLimits) (*OPCPackage, error) {
	return OpenOPCPackageBytesContext(ctx, data, WithContainerLimits(limits))
}

// OpenOPCPackageFile 打开指定路径的本地OPC容器文件并在Close时自动释放底层文件句柄，支持可选ReaderOption
// 入参: filePath 本地文件路径, opts 可选阅读器配置项
// 返回: *OPCPackage 独立可读写OPC容器实例, error 打开、解密或解析错误
func OpenOPCPackageFile(filePath string, opts ...ReaderOption) (*OPCPackage, error) {
	return OpenOPCPackageFileContext(context.Background(), filePath, opts...)
}

// OpenOPCPackageFileContext 携带上下文与可选ReaderOption（含口令/密钥解密与WithContainerLimits）打开本地OPC容器文件并在Close时自动释放底层文件句柄
// 入参: ctx 取消上下文, filePath 本地文件路径, opts 可选阅读器配置项
// 返回: *OPCPackage 独立可读写OPC容器实例, error 打开、解密、取消、限额或解析错误
func OpenOPCPackageFileContext(ctx context.Context, filePath string, opts ...ReaderOption) (*OPCPackage, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	f, err := os.Open(filePath)
	if err != nil {
		return nil, err
	}
	fi, err := f.Stat()
	if err != nil {
		_ = f.Close()
		return nil, err
	}
	pkg, err := OpenOPCPackageContext(ctx, f, fi.Size(), opts...)
	if err != nil {
		_ = f.Close()
		return nil, err
	}
	pkg.file = f
	return pkg, nil
}

// resolveXMLDSigSignSpec 校验签发选项并返回对应的XML-DSig摘要与签名算法配置
// 入参: opts 数字签名签发配置
// 返回: crypto.Hash 哈希标识, hash.Hash构造器, string DigestMethod URI, string SignatureMethod URI, bool 是否为ECDSA, int ECDSA分量字节长度, error 参数错误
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

// escapeOPCSigContentType 将OPC数字签名URI的ContentType查询参数中需百分号编码的特殊字符安全转义（保留常规MIME字符）
// 入参: ct 原始媒体类型字符串
// 返回: string 转义后的ContentType查询参数值
func escapeOPCSigContentType(ct string) string {
	const hexDigits = "0123456789ABCDEF"
	var sb strings.Builder
	sb.Grow(len(ct))
	for i := 0; i < len(ct); i++ {
		c := ct[i]
		if (c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9') ||
			c == '-' || c == '.' || c == '_' || c == '~' || c == '/' || c == '+' || c == ';' || c == '=' {
			sb.WriteByte(c)
			continue
		}
		sb.WriteByte('%')
		sb.WriteByte(hexDigits[c>>4])
		sb.WriteByte(hexDigits[c&0x0F])
	}
	return sb.String()
}

// rfc3161HashSpec 根据RFC 3161/5652哈希算法OID返回对应的crypto.Hash与hash.Hash构造器
// 入参: oid 哈希算法ASN.1对象标识
// 返回: crypto.Hash 哈希标识, hash.Hash构造器, bool 是否受支持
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

// extractCertsFromCertPool 防御式提取x509.CertPool中已加载的候选证书切片以支持certReq=false时间戳回退查找
// 入参: pool X.509证书池
// 返回: []*x509.Certificate 提取出的证书切片
func extractCertsFromCertPool(pool *x509.CertPool) []*x509.Certificate {
	if pool == nil {
		return nil
	}
	pv := reflect.ValueOf(pool)
	if pv.Kind() != reflect.Ptr || pv.IsNil() {
		return nil
	}
	elem := pv.Elem()
	if elem.Kind() != reflect.Struct {
		return nil
	}
	lazyField := elem.FieldByName("lazyCerts")
	if !lazyField.IsValid() || lazyField.Kind() != reflect.Slice || !lazyField.CanAddr() {
		return nil
	}
	n := lazyField.Len()
	if n == 0 {
		return nil
	}
	out := make([]*x509.Certificate, 0, n)
	for i := 0; i < n; i++ {
		item := lazyField.Index(i)
		if item.Kind() != reflect.Struct {
			continue
		}
		fnField := item.FieldByName("getCert")
		if !fnField.IsValid() || fnField.Kind() != reflect.Func || !fnField.CanAddr() {
			continue
		}
		getter, ok := reflect.NewAt(fnField.Type(), fnField.Addr().UnsafePointer()).Elem().Interface().(func() (*x509.Certificate, error))
		if !ok || getter == nil {
			continue
		}
		if cert, err := getter(); err == nil && cert != nil {
			out = append(out, cert)
		}
	}
	return out
}

// findCMSSignerCerts 根据SignerIdentifier从证书集合中查找所有匹配的TSA签名者证书
// 入参: sid SignerInfo中的SignerIdentifier原始值, certs SignedData携带的X.509证书列表, maxDepth ASN.1最大嵌套深度
// 返回: []*x509.Certificate 匹配的候选证书列表
func findCMSSignerCerts(sid asn1.RawValue, certs []*x509.Certificate, maxDepth int) []*x509.Certificate {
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
			if unpacked, err := extractASN1OctetBytesWithMaxDepth(sid, maxDepth); err == nil {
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

// certAllowsSigningKeyUsage 校验签名叶证书或TSA叶证书在显式配置KeyUsage时包含DigitalSignature或ContentCommitment标志
// 入参: cert 待校验叶证书
// 返回: bool 是否允许用于签名或时间戳签发
func certAllowsSigningKeyUsage(cert *x509.Certificate) bool {
	if cert == nil {
		return false
	}
	if cert.KeyUsage == 0 {
		return true
	}
	return cert.KeyUsage&(x509.KeyUsageDigitalSignature|x509.KeyUsageContentCommitment) != 0
}

// verifyCMSTSACert 统一以genTime为时间基准校验TSA签名证书的有效期、KeyUsage签名标志、RFC 3161 TimeStamping扩展密钥用法及可选可信根证书链，并拒绝晚于当前验证时间的未来时间戳
// 入参: tsaCert TSA签名者证书, embeddedCerts CMS SignedData携带的全部证书, genTime 时间戳签发时间, opts 可选X.509验证选项
// 返回: bool TSA证书是否合法可信
func verifyCMSTSACert(tsaCert *x509.Certificate, embeddedCerts []*x509.Certificate, genTime time.Time, opts *x509.VerifyOptions) bool {
	if tsaCert == nil || genTime.IsZero() {
		return false
	}
	now := time.Now()
	if opts != nil && !opts.CurrentTime.IsZero() {
		now = opts.CurrentTime
	}
	if genTime.After(now) {
		return false
	}
	if genTime.Before(tsaCert.NotBefore) || genTime.After(tsaCert.NotAfter) {
		return false
	}
	if !certAllowsSigningKeyUsage(tsaCert) {
		return false
	}
	hasTS := false
	for _, eku := range tsaCert.ExtKeyUsage {
		if eku == x509.ExtKeyUsageTimeStamping {
			hasTS = true
			break
		}
	}
	if !hasTS {
		return false
	}
	if opts == nil {
		return true
	}
	vOpts := *opts
	vOpts.DNSName = ""
	vOpts.CurrentTime = genTime
	if vOpts.Intermediates != nil {
		vOpts.Intermediates = vOpts.Intermediates.Clone()
	} else {
		vOpts.Intermediates = x509.NewCertPool()
	}
	for _, c := range embeddedCerts {
		if c != nil && !bytes.Equal(c.Raw, tsaCert.Raw) {
			vOpts.Intermediates.AddCert(c)
		}
	}
	vOpts.KeyUsages = []x509.ExtKeyUsage{x509.ExtKeyUsageTimeStamping}
	_, err := tsaCert.Verify(vOpts)
	return err == nil
}

// verifyCMSSignerInfo 校验单条RFC 5652 SignerInfo对TSTInfo的摘要、密码学签名及TSA证书合法性
// 入参: siBytes SignerInfo SEQUENCE内部字节, tstInfoDER 原始TSTInfo DER字节, tsaCerts SignedData证书列表, genTime 时间戳签发时间, opts 可选X.509验证选项, extraCerts 外部候选证书列表
// 返回: bool 该条SignerInfo是否完整校验通过
func verifyCMSSignerInfo(siBytes, tstInfoDER []byte, tsaCerts []*x509.Certificate, genTime time.Time, opts *x509.VerifyOptions, extraCerts ...*x509.Certificate) bool {
	return verifyCMSSignerInfoWithDepth(siBytes, tstInfoDER, tsaCerts, genTime, opts, 0, extraCerts...)
}

// verifyCMSSignerInfoWithDepth 携带ASN.1嵌套深度上限校验单条RFC 5652 SignerInfo对TSTInfo的摘要、密码学签名及TSA证书合法性
// 入参: siBytes SignerInfo SEQUENCE内部字节, tstInfoDER 原始TSTInfo DER字节, tsaCerts SignedData证书列表, genTime 时间戳签发时间, opts 可选X.509验证选项, maxDepth ASN.1最大嵌套深度, extraCerts 外部候选证书列表
// 返回: bool 该条SignerInfo是否完整校验通过
func verifyCMSSignerInfoWithDepth(siBytes, tstInfoDER []byte, tsaCerts []*x509.Certificate, genTime time.Time, opts *x509.VerifyOptions, maxDepth int, extraCerts ...*x509.Certificate) bool {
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
	sigBytes, err := extractASN1OctetBytesWithMaxDepth(sigOctet, maxDepth)
	if err != nil || len(sigBytes) == 0 {
		return false
	}
	var candidates []*x509.Certificate
	seenCand := make(map[string]bool)
	appendCands := func(pool []*x509.Certificate) {
		for _, c := range findCMSSignerCerts(sid, pool, maxDepth) {
			if c == nil || len(c.Raw) == 0 {
				continue
			}
			key := string(c.Raw)
			if !seenCand[key] {
				seenCand[key] = true
				candidates = append(candidates, c)
			}
		}
	}
	appendCands(tsaCerts)
	if len(extraCerts) > 0 {
		appendCands(extraCerts)
	}
	if opts != nil && opts.Intermediates != nil {
		appendCands(extractCertsFromCertPool(opts.Intermediates))
	}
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
				mdVal, mErr := extractASN1OctetBytesWithMaxDepth(mdRaw, maxDepth)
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
	chainCerts := tsaCerts
	if len(extraCerts) > 0 {
		chainCerts = make([]*x509.Certificate, 0, len(tsaCerts)+len(extraCerts))
		chainCerts = append(chainCerts, tsaCerts...)
		for _, c := range extraCerts {
			if c != nil && len(c.Raw) > 0 {
				chainCerts = append(chainCerts, c)
			}
		}
	}
	for _, cert := range candidates {
		sigOK := false
		for _, msg := range msgCandidates {
			if verifyCMSSignature(cert, digAlg, sigAlg, msg, sigBytes) {
				sigOK = true
				break
			}
		}
		if sigOK && verifyCMSTSACert(cert, chainCerts, genTime, opts) {
			return true
		}
	}
	return false
}

// extractASN1OctetBytesWithMaxDepth 按指定最大深度解包基础或构造型ASN.1 OCTET STRING字节内容（<0不限，0采用默认64）
// 入参: raw ASN.1原始值, maxDepth 最大嵌套深度上限
// 返回: []byte 提取出的八位字节串, error 解析或递归超限错误
func extractASN1OctetBytesWithMaxDepth(raw asn1.RawValue, maxDepth int) ([]byte, error) {
	lim := asn1MaxOctetDepth
	if maxDepth < 0 {
		lim = 0
	} else if maxDepth > 0 {
		lim = maxDepth
	}
	return extractASN1OctetBytesDepth(raw, 0, lim)
}

// extractASN1OctetBytesDepth 携带递归深度上限解包基础或构造型ASN.1 OCTET STRING字节内容（maxDepth<=0表示不限）
// 入参: raw ASN.1原始值, depth 当前嵌套深度, maxDepth 最大嵌套深度上限
// 返回: []byte 提取出的八位字节串, error 解析或递归超限错误
func extractASN1OctetBytesDepth(raw asn1.RawValue, depth, maxDepth int) ([]byte, error) {
	if maxDepth > 0 && depth > maxDepth {
		return nil, fmt.Errorf("%w: asn1 octet string nesting depth exceeds limit %d", ErrLimitExceeded, maxDepth)
	}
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
			part, perr := extractASN1OctetBytesDepth(chunk, depth+1, maxDepth)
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

// verifyRFC3161TimestampTokenDetailWithHash 解析并校验RFC 3161时间戳令牌并向匹配回调透传crypto.Hash标识以便复用前缀哈希状态
// 入参: tsB64 Base64编码时间戳令牌, matchImprint 校验消息摘要匹配回调, opts 可选X.509验证选项, extraCerts 外部候选TSA证书列表
// 返回: bool 是否全部有效, string 提取出的UTC RFC3339时间戳, time.Time 原始UTC签发时间
func verifyRFC3161TimestampTokenDetailWithHash(tsB64 string, matchImprint func(hashID crypto.Hash, hashNew func() hash.Hash, want []byte) bool, opts *x509.VerifyOptions, extraCerts ...*x509.Certificate) (bool, string, time.Time) {
	return verifyRFC3161TimestampTokenDetailWithHashDepth(tsB64, matchImprint, opts, 0, extraCerts...)
}

// verifyRFC3161TimestampTokenDetailWithHashDepth 按指定ASN.1嵌套深度上限解析并校验RFC 3161时间戳令牌
// 入参: tsB64 Base64编码时间戳令牌, matchImprint 校验消息摘要匹配回调, opts 可选X.509验证选项, maxDepth ASN.1最大嵌套深度, extraCerts 外部候选TSA证书列表
// 返回: bool 是否全部有效, string 提取出的UTC RFC3339时间戳, time.Time 原始UTC签发时间
func verifyRFC3161TimestampTokenDetailWithHashDepth(tsB64 string, matchImprint func(hashID crypto.Hash, hashNew func() hash.Hash, want []byte) bool, opts *x509.VerifyOptions, maxDepth int, extraCerts ...*x509.Certificate) (bool, string, time.Time) {
	if matchImprint == nil {
		return false, "", time.Time{}
	}
	der, err := decodeBase64Flexible(tsB64)
	if err != nil || len(der) == 0 {
		return false, "", time.Time{}
	}
	var ci rfc3161ContentInfo
	if _, err := asn1.Unmarshal(der, &ci); err != nil || !ci.ContentType.Equal(oidCMSSignedData) {
		var respSeq asn1.RawValue
		if _, rerr := asn1.Unmarshal(der, &respSeq); rerr != nil || respSeq.Class != asn1.ClassUniversal || respSeq.Tag != asn1.TagSequence {
			return false, "", time.Time{}
		}
		var statusRaw asn1.RawValue
		rest, rerr := asn1.Unmarshal(respSeq.Bytes, &statusRaw)
		if rerr != nil || len(rest) == 0 || statusRaw.Class != asn1.ClassUniversal || statusRaw.Tag != asn1.TagSequence {
			return false, "", time.Time{}
		}
		var pkiStatus int
		if _, serr := asn1.Unmarshal(statusRaw.Bytes, &pkiStatus); serr != nil || (pkiStatus != 0 && pkiStatus != 1) {
			return false, "", time.Time{}
		}
		if _, rerr := asn1.Unmarshal(rest, &ci); rerr != nil || !ci.ContentType.Equal(oidCMSSignedData) {
			return false, "", time.Time{}
		}
	}
	var rest []byte
	if ci.Content.Class == asn1.ClassUniversal && ci.Content.Tag == asn1.TagSequence {
		rest = ci.Content.Bytes
	} else {
		var sdSeq asn1.RawValue
		if _, err := asn1.Unmarshal(ci.Content.Bytes, &sdSeq); err != nil || sdSeq.Class != asn1.ClassUniversal || sdSeq.Tag != asn1.TagSequence {
			return false, "", time.Time{}
		}
		rest = sdSeq.Bytes
	}
	var sdVer int
	if rest, err = asn1.Unmarshal(rest, &sdVer); err != nil {
		return false, "", time.Time{}
	}
	var digAlgs asn1.RawValue
	if rest, err = asn1.Unmarshal(rest, &digAlgs); err != nil {
		return false, "", time.Time{}
	}
	var eci rfc3161EncapContentInfo
	if rest, err = asn1.Unmarshal(rest, &eci); err != nil || !eci.EContentType.Equal(oidTSTInfo) {
		return false, "", time.Time{}
	}
	tstInfoDER, err := extractASN1OctetBytesWithMaxDepth(eci.EContent, maxDepth)
	if err != nil || len(tstInfoDER) == 0 {
		return false, "", time.Time{}
	}
	var tstSeq asn1.RawValue
	if _, err := asn1.Unmarshal(tstInfoDER, &tstSeq); err != nil || tstSeq.Class != asn1.ClassUniversal || tstSeq.Tag != asn1.TagSequence {
		return false, "", time.Time{}
	}
	tRest := tstSeq.Bytes
	var tstVer int
	if tRest, err = asn1.Unmarshal(tRest, &tstVer); err != nil {
		return false, "", time.Time{}
	}
	var policy asn1.ObjectIdentifier
	if tRest, err = asn1.Unmarshal(tRest, &policy); err != nil {
		return false, "", time.Time{}
	}
	var imprint rfc3161MessageImprint
	if tRest, err = asn1.Unmarshal(tRest, &imprint); err != nil || len(imprint.HashedMessage) == 0 {
		return false, "", time.Time{}
	}
	var serial *big.Int
	if tRest, err = asn1.Unmarshal(tRest, &serial); err != nil {
		return false, "", time.Time{}
	}
	var genTime time.Time
	if _, err = asn1.Unmarshal(tRest, &genTime); err != nil || genTime.IsZero() {
		return false, "", time.Time{}
	}
	genUTC := genTime.UTC()
	tsTime := genUTC.Format(time.RFC3339)
	hashID, hashNew, ok := rfc3161HashSpec(imprint.HashAlgorithm.Algorithm)
	if !ok || len(imprint.HashedMessage) != hashID.Size() {
		return false, tsTime, genUTC
	}
	var tsaCerts []*x509.Certificate
	var signerInfosRaw asn1.RawValue
	hasSignerInfos := false
	for len(rest) > 0 {
		var field asn1.RawValue
		rest, err = asn1.Unmarshal(rest, &field)
		if err != nil {
			return false, tsTime, genUTC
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
		return false, tsTime, genUTC
	}
	cmsOK := false
	siRest := signerInfosRaw.Bytes
	for len(siRest) > 0 {
		var siRaw asn1.RawValue
		siRest, err = asn1.Unmarshal(siRest, &siRaw)
		if err != nil {
			return false, tsTime, genUTC
		}
		if siRaw.Class == asn1.ClassUniversal && siRaw.Tag == asn1.TagSequence {
			if verifyCMSSignerInfoWithDepth(siRaw.Bytes, tstInfoDER, tsaCerts, genUTC, opts, maxDepth, extraCerts...) {
				cmsOK = true
				break
			}
		}
	}
	if !cmsOK {
		return false, tsTime, genUTC
	}
	if !matchImprint(hashID, hashNew, imprint.HashedMessage) {
		return false, tsTime, genUTC
	}
	return true, tsTime, genUTC
}

// resolveContainerLimit 按零值取默认、负值表示不限的规则解析容器字节上限
// 入参: val 用户配置值, defaultVal 默认安全上限值
// 返回: int64 生效字节上限（0表示不限）
func resolveContainerLimit(val, defaultVal int64) int64 {
	if val < 0 {
		return 0
	}
	if val > 0 {
		return val
	}
	return defaultVal
}

// resolveSubPartLimit 按容器单部件限额联动派生内部子部件字节上限（rawPartLimit<0表示不限，>0采用调用方指定上限，0使用默认子上限）
// 入参: rawPartLimit 容器原始MaxPartBytes配置, defaultSub 默认子上限字节数
// 返回: int64 生效字节上限（0表示不限）
func resolveSubPartLimit(rawPartLimit, defaultSub int64) int64 {
	if rawPartLimit < 0 {
		return 0
	}
	if rawPartLimit > 0 {
		return rawPartLimit
	}
	return defaultSub
}

// resolveOPCPartSubLimit 根据已打开OPC包的单部件限额派生内部子部件字节上限（返回0表示不限）
// 入参: pkg 只读OPC容器包（可为nil）, defaultSub 默认子上限字节数
// 返回: int64 生效字节上限（0表示不限）
func resolveOPCPartSubLimit(pkg *opcPackage, defaultSub int64) int64 {
	if pkg == nil {
		return defaultSub
	}
	return resolveSubPartLimit(pkg.rawMaxPartBytes, defaultSub)
}

// resolveOPCDepthLimit 根据已打开OPC包的深度限额派生内部嵌套深度上限（返回0表示不限）
// 入参: pkg 只读OPC容器包（可为nil）, defaultDepth 默认嵌套深度上限
// 返回: int 生效嵌套深度上限（0表示不限）
func resolveOPCDepthLimit(pkg *opcPackage, defaultDepth int) int {
	if pkg == nil || pkg.maxDepth == 0 {
		return defaultDepth
	}
	if pkg.maxDepth < 0 {
		return 0
	}
	return pkg.maxDepth
}

// resolveStreamPartLimit 计算纯流式读取单部件的安全字节上限，按物理包大小钳制有效压缩字节数并严防乘法溢出归零
// 入参: f 源ZIP条目, rawSize 底层ZIP物理总字节数（0表示未知）, explicitLimit 显式流式上限（负值不限，零值走自动防炸弹模式，正值按值截断）
// 返回: int64 生效单部件流式上限（0表示不限）
func resolveStreamPartLimit(f *zip.File, rawSize int64, explicitLimit int64) int64 {
	if explicitLimit < 0 {
		return 0
	}
	if explicitLimit > 0 {
		return explicitLimit
	}
	if f == nil || f.Method == zip.Store {
		return 0
	}
	limit := opcStreamBombFloorBytes
	comp := f.CompressedSize64
	if rawSize > 0 && comp > uint64(rawSize) {
		comp = uint64(rawSize)
	}
	if comp > 0 {
		maxComp := uint64(math.MaxInt64) / uint64(opcStreamMaxInflateRatio)
		if comp > maxComp {
			if rawSize > 0 {
				return math.MaxInt64
			}
			return limit
		}
		if scaled := int64(comp * uint64(opcStreamMaxInflateRatio)); scaled > limit {
			limit = scaled
		}
	}
	return limit
}

// resolveStreamCopyTotalLimit 计算纯流式重压缩整包的安全总解压防炸弹上限，按物理包大小钳制压缩总和并严防溢出归零解除限额
// 入参: compBytes 待流式解压的压缩条目总压缩字节数, rawSize 底层ZIP物理总字节数（0表示未知）, hasDeflate 是否存在压缩条目, overflow 压缩字节求和是否溢出, explicitLimit 显式流式单部件上限
// 返回: int64 生效总流式防炸弹上限（0表示不限）
func resolveStreamCopyTotalLimit(compBytes uint64, rawSize int64, hasDeflate, overflow bool, explicitLimit int64) int64 {
	if explicitLimit < 0 || !hasDeflate {
		return 0
	}
	limit := opcStreamBombFloorBytes
	if rawSize > 0 {
		if overflow || compBytes > uint64(rawSize) {
			compBytes = uint64(rawSize)
		}
	} else if overflow {
		return limit
	}
	if compBytes > 0 {
		maxComp := uint64(math.MaxInt64) / uint64(opcStreamMaxInflateRatio)
		if compBytes > maxComp {
			if rawSize > 0 {
				return math.MaxInt64
			}
			return limit
		}
		if scaled := int64(compBytes * uint64(opcStreamMaxInflateRatio)); scaled > limit {
			limit = scaled
		}
	}
	return limit
}

// resolveOverlapLimit 计算检测到重叠物理偏移ZIP条目时收紧的累计解压字节防放大上限
// 入参: rawSize 底层ZIP物理总字节数, streamTotalLimit 常规流式总解压防炸弹上限, explicitLimit 显式流式单部件上限
// 返回: int64 重叠条目总解压上限（0表示不限）
func resolveOverlapLimit(rawSize int64, streamTotalLimit int64, explicitLimit int64) int64 {
	if explicitLimit < 0 {
		return 0
	}
	limit := opcOverlapMinLimitBytes
	if rawSize > 0 {
		maxComp := uint64(math.MaxInt64) / uint64(opcStreamMaxInflateRatio)
		if uint64(rawSize) > maxComp {
			limit = math.MaxInt64
		} else if scaled := rawSize * opcStreamMaxInflateRatio; scaled > limit {
			limit = scaled
		}
	}
	if explicitLimit > 0 && explicitLimit > limit {
		limit = explicitLimit
	}
	if streamTotalLimit > 0 && limit > streamTotalLimit {
		limit = streamTotalLimit
	}
	return limit
}

// opcFastZipReadFullAt 从随机读取源完整读取len(buf)字节并容忍单次短读与末尾EOF同时返回完整数据
// 入参: r 随机读取源, buf 目标缓冲, off 起始偏移
// 返回: int 读取字节数, error 读取错误
func opcFastZipReadFullAt(r io.ReaderAt, buf []byte, off int64) (int, error) {
	total := 0
	for total < len(buf) {
		n, err := r.ReadAt(buf[total:], off+int64(total))
		total += n
		if total == len(buf) {
			return total, nil
		}
		if err != nil {
			if err == io.EOF {
				return total, io.ErrUnexpectedEOF
			}
			return total, err
		}
		if n == 0 {
			return total, io.ErrUnexpectedEOF
		}
	}
	return total, nil
}

// opcFastZipNextPow2 返回不小于n的最小2的幂容量
// 入参: n 最小需求值
// 返回: int 2的幂容量
func opcFastZipNextPow2(n int) int {
	if n <= 16 {
		return 16
	}
	p := 16
	for p < n && p < 1<<30 {
		p <<= 1
	}
	return p
}

// findOPCFastZipEOCD 在尾部缓冲中反向定位合法EOCD记录下标，精确匹配直达末尾时返回exact为真
// 入参: buf 归档尾部缓冲
// 返回: int EOCD偏移，未找到时返回-1, bool 是否精确匹配至缓冲末尾
func findOPCFastZipEOCD(buf []byte) (int, bool) {
	fallback := -1
	for i := len(buf) - opcZipEOCDMinLen; i >= 0; i-- {
		if buf[i] == 'P' && buf[i+1] == 'K' && buf[i+2] == 0x05 && buf[i+3] == 0x06 {
			commentLen := int(binary.LittleEndian.Uint16(buf[i+20 : i+22]))
			commentEnd := i + opcZipEOCDMinLen + commentLen
			if commentEnd == len(buf) {
				return i, true
			}
			if fallback < 0 && commentEnd < len(buf) {
				fallback = i
			}
		}
	}
	return fallback, false
}

// findOPCFastZip64EndOffset 读取并校验紧邻EOCD前方的20字节ZIP64 Locator记录
// 入参: r 随机读取源, eocdOff EOCD偏移
// 返回: int64 ZIP64 EOCD偏移, bool 是否存在有效Locator, error 读取错误
func findOPCFastZip64EndOffset(r io.ReaderAt, eocdOff int64) (int64, bool, error) {
	var loc [opcZip64LocLen]byte
	if _, err := opcFastZipReadFullAt(r, loc[:], eocdOff-opcZip64LocLen); err != nil {
		return 0, false, err
	}
	if binary.LittleEndian.Uint32(loc[0:4]) != opcZipSigZIP64Loc {
		return 0, false, nil
	}
	locDisk := binary.LittleEndian.Uint32(loc[4:8])
	totalDisks := binary.LittleEndian.Uint32(loc[16:20])
	if locDisk != 0 || totalDisks > 1 {
		return 0, false, zip.ErrFormat
	}
	off := binary.LittleEndian.Uint64(loc[8:16])
	if off > math.MaxInt64 {
		return 0, false, zip.ErrFormat
	}
	return int64(off), true, nil
}

// readOPCFastZip64DirectoryEnd 解析56字节ZIP64 EOCD Record并覆盖目录记录数、大小与偏移
// 入参: r 随机读取源, size 归档总长度, off ZIP64 EOCD偏移, d 输出目录尾元数据
// 返回: error 读取或格式错误
func readOPCFastZip64DirectoryEnd(r io.ReaderAt, size, off int64, d *opcFastZipDirectoryEnd) error {
	if off < 0 || size < opcZip64EOCDMin || off > size-opcZip64EOCDMin {
		return zip.ErrFormat
	}
	var rec [opcZip64EOCDMin]byte
	if _, err := opcFastZipReadFullAt(r, rec[:], off); err != nil {
		return err
	}
	if binary.LittleEndian.Uint32(rec[0:4]) != opcZipSigZIP64EOCD {
		return zip.ErrFormat
	}
	recSize := binary.LittleEndian.Uint64(rec[4:12])
	diskNum := binary.LittleEndian.Uint32(rec[16:20])
	cdDisk := binary.LittleEndian.Uint32(rec[20:24])
	diskRecs := binary.LittleEndian.Uint64(rec[24:32])
	totalRecs := binary.LittleEndian.Uint64(rec[32:40])
	cdSize := binary.LittleEndian.Uint64(rec[40:48])
	cdOffset := binary.LittleEndian.Uint64(rec[48:56])
	if recSize < 44 || diskNum != 0 || cdDisk != 0 || diskRecs != totalRecs || (totalRecs == 0 && cdSize > 0) {
		return zip.ErrFormat
	}
	if cdSize > math.MaxInt64 || cdOffset > math.MaxInt64 {
		return zip.ErrFormat
	}
	d.dirRecords = totalRecs
	d.dirSize = int64(cdSize)
	d.dirOffset = int64(cdOffset)
	d.zip64 = true
	return nil
}

// readOPCFastZipDirectoryEnd 反向扫描EOCD并按需解析ZIP64 Locator与ZIP64 EOCD Record
// 入参: r 随机读取源, size 归档总字节数
// 返回: opcFastZipDirectoryEnd 目录尾元数据, int64 目录尾起始偏移, error 格式或读取错误
func readOPCFastZipDirectoryEnd(r io.ReaderAt, size int64) (opcFastZipDirectoryEnd, int64, error) {
	var buf []byte
	var bufStart int64
	var eocdIdx int
	found := false
	for _, winLen := range [2]int64{1024, opcZipEOCDMaxComment + opcZipEOCDMinLen} {
		readLen := min(size, winLen)
		bufStart = size - readLen
		buf = make([]byte, int(readLen))
		if _, err := opcFastZipReadFullAt(r, buf, bufStart); err != nil {
			return opcFastZipDirectoryEnd{}, 0, err
		}
		idx, exact := findOPCFastZipEOCD(buf)
		if exact {
			eocdIdx = idx
			found = true
			break
		}
		if readLen == size || winLen == opcZipEOCDMaxComment+opcZipEOCDMinLen {
			if idx >= 0 {
				eocdIdx = idx
				found = true
			}
			break
		}
	}
	if !found {
		return opcFastZipDirectoryEnd{}, 0, zip.ErrFormat
	}
	b := buf[eocdIdx:]
	diskNum := uint32(binary.LittleEndian.Uint16(b[4:6]))
	cdDisk := uint32(binary.LittleEndian.Uint16(b[6:8]))
	diskRecs := uint64(binary.LittleEndian.Uint16(b[8:10]))
	totalRecs := uint64(binary.LittleEndian.Uint16(b[10:12]))
	cdSize := int64(binary.LittleEndian.Uint32(b[12:16]))
	cdOffset := int64(binary.LittleEndian.Uint32(b[16:20]))
	commentLen := int(binary.LittleEndian.Uint16(b[20:22]))
	comment := ""
	if commentLen > 0 && opcZipEOCDMinLen+commentLen <= len(b) {
		comment = string(b[opcZipEOCDMinLen : opcZipEOCDMinLen+commentLen])
	}
	eocdOff := bufStart + int64(eocdIdx)
	d := opcFastZipDirectoryEnd{
		dirRecords: totalRecs,
		dirSize:    cdSize,
		dirOffset:  cdOffset,
		comment:    comment,
	}
	needZIP64 := diskRecs == opcZipUint16Max || totalRecs == opcZipUint16Max || cdSize == int64(opcZipUint32Max) || cdOffset == int64(opcZipUint32Max) || diskNum == opcZipUint16Max || cdDisk == opcZipUint16Max
	if eocdOff >= opcZip64LocLen {
		z64Off, hasLoc, err := findOPCFastZip64EndOffset(r, eocdOff)
		if err != nil {
			return opcFastZipDirectoryEnd{}, 0, err
		}
		if hasLoc {
			if err := readOPCFastZip64DirectoryEnd(r, size, z64Off, &d); err != nil {
				if needZIP64 {
					return opcFastZipDirectoryEnd{}, 0, err
				}
			} else {
				return d, z64Off, nil
			}
		} else if needZIP64 {
			return opcFastZipDirectoryEnd{}, 0, zip.ErrFormat
		}
	} else if needZIP64 {
		return opcFastZipDirectoryEnd{}, 0, zip.ErrFormat
	}
	if diskNum != 0 || cdDisk != 0 || diskRecs != totalRecs || (totalRecs == 0 && cdSize > 0) {
		return opcFastZipDirectoryEnd{}, 0, zip.ErrFormat
	}
	return d, eocdOff, nil
}

// resolveOPCFastZipCDStart 计算含可选前置自解压偏移的Central Directory真实起始偏移
// 入参: size 归档总大小, dirEnd 目录尾元数据, dirEndOff 目录尾偏移
// 返回: int64 前置基础偏移, int64 Central Directory起始偏移, bool 范围是否合法
func resolveOPCFastZipCDStart(size int64, dirEnd opcFastZipDirectoryEnd, dirEndOff int64) (int64, int64, bool) {
	if dirEnd.dirOffset < 0 || dirEnd.dirSize < 0 || dirEnd.dirOffset > size || dirEnd.dirSize > size {
		return 0, 0, false
	}
	var baseOffset int64
	if dirEnd.dirSize <= dirEndOff && dirEnd.dirOffset <= dirEndOff-dirEnd.dirSize {
		baseOffset = dirEndOff - dirEnd.dirSize - dirEnd.dirOffset
	}
	if baseOffset <= size-dirEnd.dirOffset && dirEnd.dirOffset+baseOffset <= size-dirEnd.dirSize {
		return baseOffset, dirEnd.dirOffset + baseOffset, true
	}
	if dirEnd.dirOffset > size-dirEnd.dirSize {
		return 0, 0, false
	}
	return 0, dirEnd.dirOffset, true
}

// parseOPCFastZip64Extra 按APPNOTE顺序从中央目录扩展字段提取ZIP64未压缩大小、压缩大小与LFH偏移
// 入参: extra 扩展字段字节, uncomp 当前未压缩大小, comp 当前压缩大小, lfhOff 当前LFH偏移
// 返回: uint64 真实未压缩大小, uint64 真实压缩大小, int64 真实LFH偏移, bool 是否解析成功
func parseOPCFastZip64Extra(extra []byte, uncomp, comp uint64, lfhOff int64) (uint64, uint64, int64, bool) {
	pos := 0
	for pos+4 <= len(extra) {
		tag := binary.LittleEndian.Uint16(extra[pos : pos+2])
		sz := int(binary.LittleEndian.Uint16(extra[pos+2 : pos+4]))
		pos += 4
		if pos+sz > len(extra) {
			return 0, 0, 0, false
		}
		if tag == opcZipExtraIDZIP64 {
			field := extra[pos : pos+sz]
			fp := 0
			if uncomp == opcZipUint32Max {
				if fp+8 > len(field) {
					return 0, 0, 0, false
				}
				uncomp = binary.LittleEndian.Uint64(field[fp : fp+8])
				fp += 8
			}
			if comp == opcZipUint32Max {
				if fp+8 > len(field) {
					return 0, 0, 0, false
				}
				comp = binary.LittleEndian.Uint64(field[fp : fp+8])
				fp += 8
			}
			if lfhOff == int64(opcZipUint32Max) {
				if fp+8 > len(field) {
					return 0, 0, 0, false
				}
				v := binary.LittleEndian.Uint64(field[fp : fp+8])
				if v > math.MaxInt64 {
					return 0, 0, 0, false
				}
				lfhOff = int64(v)
			}
			return uncomp, comp, lfhOff, true
		}
		pos += sz
	}
	return 0, 0, 0, false
}

// isOPCFastZipDirRecord 零分配判断中央目录条目是否为目录，与archive/zip.FileHeader.Mode语义等价
// 入参: rawName 原始条目名, creatorVer 创建系统版本, extAttrs 外部文件属性
// 返回: bool 是否为目录条目
func isOPCFastZipDirRecord(rawName []byte, creatorVer uint16, extAttrs uint32) bool {
	if len(rawName) > 0 && (rawName[len(rawName)-1] == '/' || rawName[len(rawName)-1] == '\\') {
		return true
	}
	if extAttrs == 0 {
		return false
	}
	switch creatorVer >> 8 {
	case opcZipCreatorUnix, opcZipCreatorMacOS:
		return (extAttrs>>16)&0xF000 == 0x4000
	case opcZipCreatorNTFS, opcZipCreatorVFAT, opcZipCreatorFAT:
		return extAttrs&0x10 != 0
	default:
		return false
	}
}

// growOPCFastZipSlots 扩容开放地址哈希槽数组并重新散列全部已登记有效条目
// 入参: entries 已登记条目切片, oldSlots 旧槽数组, newCap 新槽容量(2的幂)
// 返回: []uint32 新哈希槽切片, uint32 槽掩码
func growOPCFastZipSlots(entries []opcFastZipEntry, oldSlots []uint32, newCap int) ([]uint32, uint32) {
	slots := make([]uint32, newCap)
	mask := uint32(newCap - 1)
	for _, cur := range oldSlots {
		if cur == 0 {
			continue
		}
		e := entries[cur-1]
		idx := uint32(e.hash) & mask
		for slots[idx] != 0 {
			idx = (idx + 1) & mask
		}
		slots[idx] = cur
	}
	return slots, mask
}

// countOPCFastZipEntries 预扫描Central Directory统计总条目数与名称字节总长并立即执行maxEntries上限防炸弹保护
// 入参: cdBuf 中央目录字节缓冲, maxEntries 允许的最大条目数（0表示不限）
// 返回: int 条目总数, int 名称总字节数, error 格式或超限错误
func countOPCFastZipEntries(cdBuf []byte, maxEntries int) (int, int, error) {
	pos := 0
	count := 0
	nameBytes := 0
	for pos < len(cdBuf) {
		if len(cdBuf)-pos < opcZipCDHeaderLen {
			return 0, 0, zip.ErrFormat
		}
		if binary.LittleEndian.Uint32(cdBuf[pos:pos+4]) != opcZipSigCD {
			return 0, 0, zip.ErrFormat
		}
		nameLen := int(binary.LittleEndian.Uint16(cdBuf[pos+28 : pos+30]))
		extraLen := int(binary.LittleEndian.Uint16(cdBuf[pos+30 : pos+32]))
		commentLen := int(binary.LittleEndian.Uint16(cdBuf[pos+32 : pos+34]))
		entryTotal := opcZipCDHeaderLen + nameLen + extraLen + commentLen
		if entryTotal > len(cdBuf)-pos {
			return 0, 0, zip.ErrFormat
		}
		count++
		if maxEntries > 0 && count > maxEntries {
			return 0, 0, fmt.Errorf("%w: opc entry count %d exceeds limit %d", ErrLimitExceeded, count, maxEntries)
		}
		nameBytes += nameLen
		pos += entryTotal
	}
	return count, nameBytes, nil
}

// resolveOPCFastZipMaxCDSize 按容器安全限额计算Central Directory允许读取的最大字节数（0表示不限）
// 入参: limits 容器安全限额配置
// 返回: int64 中央目录最大读取字节上限
func resolveOPCFastZipMaxCDSize(limits ContainerLimits) int64 {
	if limits.MaxEntries < 0 || limits.MaxTotalBytes < 0 || limits.MaxPartBytes < 0 || limits.MaxStreamPartBytes < 0 || limits.MaxReaderTotalBytes < 0 || limits.MaxReaderMemoryBytes < 0 {
		return 0
	}
	maxCD := int64(opcZipMaxCDReadSize)
	if limits.MaxTotalBytes > maxCD {
		maxCD = limits.MaxTotalBytes
	}
	if limits.MaxPartBytes > maxCD {
		maxCD = limits.MaxPartBytes
	}
	if limits.MaxStreamPartBytes > maxCD {
		maxCD = limits.MaxStreamPartBytes
	}
	if limits.MaxReaderTotalBytes > maxCD {
		maxCD = limits.MaxReaderTotalBytes
	}
	if limits.MaxReaderMemoryBytes > maxCD {
		maxCD = limits.MaxReaderMemoryBytes
	}
	if limits.MaxEntries > opcMaxEntriesDefault {
		scaled := int64(limits.MaxEntries)
		if scaled > math.MaxInt64/256 {
			return 0
		}
		if scaled*256 > maxCD {
			maxCD = scaled * 256
		}
	}
	return maxCD
}

// newOPCFastZipReader 构建专用于OPC的零反射无GC指针高速只读ZIP容器，内置ZIP64、Zip Slip防护与重复冲突检测
// 入参: r 随机读取源, size 归档字节数, maxEntries 允许的最大条目数（0表示不限）
// 返回: *opcFastZipReader 只读高速ZIP读取器, error 格式、安全或超限错误
func newOPCFastZipReader(r io.ReaderAt, size int64, maxEntries int) (*opcFastZipReader, error) {
	maxCD := int64(opcZipMaxCDReadSize)
	if maxEntries <= 0 {
		maxCD = 0
	} else if maxEntries > opcMaxEntriesDefault {
		if int64(maxEntries) > math.MaxInt64/256 {
			maxCD = 0
		} else if int64(maxEntries)*256 > maxCD {
			maxCD = int64(maxEntries) * 256
		}
	}
	return newOPCFastZipReaderWithLimits(r, size, maxEntries, maxCD)
}

// newOPCFastZipReaderWithLimits 携带显式条目数与中央目录大小上限构建高速只读ZIP容器（maxEntries<=0或maxCDSize<=0表示对应维度不限）
// 入参: r 随机读取源, size 归档字节数, maxEntries 允许的最大条目数, maxCDSize 允许读取的最大中央目录字节数
// 返回: *opcFastZipReader 只读高速ZIP读取器, error 格式、安全或超限错误
func newOPCFastZipReaderWithLimits(r io.ReaderAt, size int64, maxEntries int, maxCDSize int64) (*opcFastZipReader, error) {
	if r == nil || size < opcZipEOCDMinLen {
		return nil, zip.ErrFormat
	}
	dirEnd, dirEndOff, err := readOPCFastZipDirectoryEnd(r, size)
	if err != nil {
		return nil, err
	}
	baseOffset, cdStart, ok := resolveOPCFastZipCDStart(size, dirEnd, dirEndOff)
	if !ok || dirEnd.dirSize > int64(math.MaxInt) || (maxCDSize > 0 && dirEnd.dirSize > maxCDSize) {
		return nil, zip.ErrFormat
	}
	if maxEntries > 0 && dirEnd.dirRecords > uint64(maxEntries) && (dirEnd.zip64 || dirEnd.dirRecords != uint64(opcZipUint16Max)) {
		return nil, fmt.Errorf("%w: opc entry count %d exceeds limit %d", ErrLimitExceeded, dirEnd.dirRecords, maxEntries)
	}
	cdBuf := make([]byte, int(dirEnd.dirSize))
	if len(cdBuf) > 0 {
		if _, err := opcFastZipReadFullAt(r, cdBuf, cdStart); err != nil {
			return nil, err
		}
	}
	entryCount, nameBytes, err := countOPCFastZipEntries(cdBuf, maxEntries)
	if err != nil {
		return nil, err
	}
	seed := maphash.MakeSeed()
	entries := make([]opcFastZipEntry, 0, entryCount)
	rawNameArenaBuf := make([]byte, 0, nameBytes)
	keyArenaBuf := make([]byte, 0, nameBytes)
	slotCap := opcFastZipNextPow2(max(entryCount*2, 16))
	slots := make([]uint32, slotCap)
	slotMask := uint32(slotCap - 1)
	slotUsed := 0
	rawSeen := make(map[string]bool, entryCount)
	dupSeen := make(map[string]bool)
	var dupEntries []string
	recordDup := func(k string) {
		if k != "" && !dupSeen[k] {
			dupSeen[k] = true
			dupEntries = append(dupEntries, k)
		}
	}
	minPhysical := uint64(22)
	minOverflow := false
	pos := 0
	recordCount := uint64(0)
	for pos < len(cdBuf) {
		if len(cdBuf)-pos < opcZipCDHeaderLen {
			return nil, zip.ErrFormat
		}
		if binary.LittleEndian.Uint32(cdBuf[pos:pos+4]) != opcZipSigCD {
			return nil, zip.ErrFormat
		}
		creatorVer := binary.LittleEndian.Uint16(cdBuf[pos+4 : pos+6])
		flags := binary.LittleEndian.Uint16(cdBuf[pos+8 : pos+10])
		method := binary.LittleEndian.Uint16(cdBuf[pos+10 : pos+12])
		modTime := binary.LittleEndian.Uint16(cdBuf[pos+12 : pos+14])
		modDate := binary.LittleEndian.Uint16(cdBuf[pos+14 : pos+16])
		crc := binary.LittleEndian.Uint32(cdBuf[pos+16 : pos+20])
		compSize := uint64(binary.LittleEndian.Uint32(cdBuf[pos+20 : pos+24]))
		uncompSize := uint64(binary.LittleEndian.Uint32(cdBuf[pos+24 : pos+28]))
		nameLen := int(binary.LittleEndian.Uint16(cdBuf[pos+28 : pos+30]))
		extraLen := int(binary.LittleEndian.Uint16(cdBuf[pos+30 : pos+32]))
		commentLen := int(binary.LittleEndian.Uint16(cdBuf[pos+32 : pos+34]))
		extAttrs := binary.LittleEndian.Uint32(cdBuf[pos+38 : pos+42])
		lfhOffset := int64(binary.LittleEndian.Uint32(cdBuf[pos+42 : pos+46]))
		entryTotal := opcZipCDHeaderLen + nameLen + extraLen + commentLen
		if entryTotal > len(cdBuf)-pos {
			return nil, zip.ErrFormat
		}
		rawNameBytes := cdBuf[pos+opcZipCDHeaderLen : pos+opcZipCDHeaderLen+nameLen]
		extra := cdBuf[pos+opcZipCDHeaderLen+nameLen : pos+opcZipCDHeaderLen+nameLen+extraLen]
		cdPos := uint32(pos)
		pos += entryTotal
		recordCount++
		if uncompSize == opcZipUint32Max || compSize == opcZipUint32Max || lfhOffset == int64(opcZipUint32Max) {
			var z64OK bool
			uncompSize, compSize, lfhOffset, z64OK = parseOPCFastZip64Extra(extra, uncompSize, compSize, lfhOffset)
			if !z64OK {
				return nil, zip.ErrFormat
			}
		}
		rawNameStr := string(rawNameBytes)
		if isOPCEscapingPath(rawNameStr) {
			return nil, fmt.Errorf("%w: invalid zip entry path %q", ErrUnsupportedFormat, rawNameStr)
		}
		if hashIdx := strings.IndexByte(rawNameStr, '#'); hashIdx >= 0 && isOPCEscapingPath(rawNameStr[:hashIdx]) {
			return nil, fmt.Errorf("%w: invalid zip entry path %q", ErrUnsupportedFormat, rawNameStr)
		}
		if !minOverflow {
			headerBytes := uint64(76) + uint64(nameLen)*2
			if compSize > math.MaxUint64-headerBytes {
				minOverflow = true
			} else {
				entryMin := headerBytes + compSize
				if entryMin > math.MaxUint64-minPhysical {
					minOverflow = true
				} else {
					minPhysical += entryMin
				}
			}
		}
		if isOPCFastZipDirRecord(rawNameBytes, creatorVer, extAttrs) {
			continue
		}
		norm := normalizeOPCPartName(rawNameStr)
		canon := canonicalOPCPartKey(rawNameStr)
		key := canon
		if key == "" {
			key = norm
		}
		if uint64(len(rawNameBytes)) > uint64(math.MaxUint32)-uint64(len(rawNameArenaBuf)) || uint64(len(key)) > uint64(math.MaxUint32)-uint64(len(keyArenaBuf)) {
			return nil, zip.ErrFormat
		}
		rawOff := uint32(len(rawNameArenaBuf))
		rawNameArenaBuf = append(rawNameArenaBuf, rawNameBytes...)
		keyOff := uint32(len(keyArenaBuf))
		keyArenaBuf = append(keyArenaBuf, key...)
		var h uint64
		if key != "" {
			h = maphash.String(seed, key)
		}
		entryIdx := uint32(len(entries))
		entries = append(entries, opcFastZipEntry{
			rawNameOff: rawOff,
			rawNameLen: uint32(len(rawNameBytes)),
			keyOff:     keyOff,
			keyLen:     uint32(len(key)),
			cdOff:      cdPos,
			method:     method,
			flags:      flags,
			modTime:    modTime,
			modDate:    modDate,
			crc32:      crc,
			compSize:   compSize,
			uncompSize: uncompSize,
			lfhOffset:  lfhOffset,
			hash:       h,
			isDir:      false,
		})
		if key != "" {
			if norm != "" {
				if rawSeen[norm] {
					recordDup(key)
				}
				rawSeen[norm] = true
			}
			if (slotUsed+1)*2 > len(slots) {
				slots, slotMask = growOPCFastZipSlots(entries, slots, len(slots)*2)
			}
			idx := uint32(h) & slotMask
			for {
				cur := slots[idx]
				if cur == 0 {
					slots[idx] = entryIdx + 1
					slotUsed++
					break
				}
				prev := entries[cur-1]
				if prev.hash == h && int(prev.keyLen) == len(key) && string(keyArenaBuf[prev.keyOff:prev.keyOff+prev.keyLen]) == key {
					recordDup(key)
					slots[idx] = entryIdx + 1
					break
				}
				idx = (idx + 1) & slotMask
			}
		}
	}
	if !dirEnd.zip64 {
		if dirEnd.dirRecords == 0 && recordCount != 0 {
			return nil, zip.ErrFormat
		}
		if dirEnd.dirRecords != 0 && uint64(opcZipUint16Max) != dirEnd.dirRecords && recordCount&0xFFFF != dirEnd.dirRecords&0xFFFF {
			return nil, zip.ErrFormat
		}
	}
	if dirEnd.zip64 && recordCount != dirEnd.dirRecords {
		return nil, zip.ErrFormat
	}
	if len(dupEntries) > 1 {
		sort.Strings(dupEntries)
	}
	var rawNameArena string
	if len(rawNameArenaBuf) > 0 {
		rawNameArena = unsafe.String(unsafe.SliceData(rawNameArenaBuf), len(rawNameArenaBuf))
	}
	var keyArena string
	if len(keyArenaBuf) > 0 {
		keyArena = unsafe.String(unsafe.SliceData(keyArenaBuf), len(keyArenaBuf))
	}
	chunkCount := (len(entries) + opcFastZipDataOffsetChunkSize - 1) >> opcFastZipDataOffsetChunkBits
	return &opcFastZipReader{
		r:                r,
		size:             size,
		baseOffset:       baseOffset,
		cdStart:          cdStart,
		cdSize:           dirEnd.dirSize,
		comment:          dirEnd.comment,
		seed:             seed,
		rawNameArena:     rawNameArena,
		keyArena:         keyArena,
		entries:          entries,
		dataOffsetChunks: make([]atomic.Pointer[opcFastZipDataOffsetChunk], chunkCount),
		slots:            slots,
		slotMask:         slotMask,
		duplicateEntries: dupEntries,
		minPhysical:      minPhysical,
		minOverflow:      minOverflow,
	}, nil
}

// resolveStreamPartLimitForFastEntry 计算高速只读ZIP单个条目纯流式读取的安全字节上限
// 入参: e 高速ZIP条目元数据, rawSize 底层ZIP物理总字节数, explicitLimit 显式流式上限
// 返回: int64 生效单部件流式上限（0表示不限）
func resolveStreamPartLimitForFastEntry(e opcFastZipEntry, rawSize int64, explicitLimit int64) int64 {
	if explicitLimit < 0 {
		return 0
	}
	if explicitLimit > 0 {
		return explicitLimit
	}
	if e.method == zip.Store {
		return 0
	}
	limit := opcStreamBombFloorBytes
	comp := e.compSize
	if rawSize > 0 && comp > uint64(rawSize) {
		comp = uint64(rawSize)
	}
	if comp > 0 {
		maxComp := uint64(math.MaxInt64) / uint64(opcStreamMaxInflateRatio)
		if comp > maxComp {
			if rawSize > 0 {
				return math.MaxInt64
			}
			return limit
		}
		if scaled := int64(comp * uint64(opcStreamMaxInflateRatio)); scaled > limit {
			limit = scaled
		}
	}
	return limit
}

// opcCanCopyFastEntry 判断高速只读ZIP条目是否满足零解压零重压直通写出条件
// 入参: fz 高速只读ZIP读取器, idx 条目下标, dstName 目标规范化部件路径, targetLevel 目标DEFLATE压缩级别
// 返回: bool 是否可直接通过CreateRaw零解压透传原始压缩流
func opcCanCopyFastEntry(fz *opcFastZipReader, idx int, dstName string, targetLevel int) bool {
	if fz == nil || idx < 0 || idx >= len(fz.entries) || dstName == "" || fz.entries[idx].flags&0x1 != 0 {
		return false
	}
	switch fz.entries[idx].method {
	case zip.Store:
		return targetLevel == flate.DefaultCompression || targetLevel == flate.NoCompression || opcShouldStorePart(dstName)
	case zip.Deflate:
		return targetLevel == flate.DefaultCompression
	default:
		return false
	}
}

// buildOPCPackageFromFastZip 基于自研高速只读ZIP读取器组装完整安全限额与惰性重叠追踪器
// 入参: fz 高速只读ZIP读取器, size 归档物理字节总长度, limits 容器安全限额配置
// 返回: *opcPackage 只读OPC容器实例
func buildOPCPackageFromFastZip(fz *opcFastZipReader, size int64, limits ContainerLimits) *opcPackage {
	maxPart := resolveContainerLimit(limits.MaxPartBytes, opcMaxPartBytes)
	maxRels := resolveContainerLimit(limits.MaxRelsBytes, opcMaxRelsBytes)
	maxTotal := resolveContainerLimit(limits.MaxTotalBytes, opcMaxTotalBytes)
	if limits.MaxTotalBytes == 0 && maxTotal == opcMaxTotalBytesDefault && size > 0 && size <= math.MaxInt64/2 && size*2 > maxTotal {
		maxTotal = size * 2
	}
	maxStream := opcMaxStreamPartBytes
	if limits.MaxStreamPartBytes < 0 {
		maxStream = -1
	} else if limits.MaxStreamPartBytes > 0 {
		maxStream = limits.MaxStreamPartBytes
	} else if limits.MaxTotalBytes < 0 {
		maxStream = -1
	}
	maxDepth := limits.MaxDepth
	if maxDepth < 0 {
		maxDepth = -1
	}
	streamTotalLimit := resolveStreamCopyTotalLimit(uint64(max(size, int64(0))), size, true, false, maxStream)
	overlapLimit := resolveOverlapLimit(size, streamTotalLimit, maxStream)
	pkg := &opcPackage{
		fastZip:             fz,
		rawSize:             size,
		hasExplicitMaxTotal: limits.MaxTotalBytes > 0,
		duplicateEntries:    fz.duplicateEntries,
		rawLimits:           limits,
		rawMaxEntries:       limits.MaxEntries,
		rawMaxPartBytes:     limits.MaxPartBytes,
		maxPartBytes:        maxPart,
		maxTotalBytes:       maxTotal,
		maxStreamBytes:      maxStream,
		maxRelsBytes:        maxRels,
		maxDepth:            maxDepth,
		totalTracker: opcDecompTracker{
			limit:     maxTotal,
			errPrefix: "opc total decompressed size",
		},
		relsTracker: opcDecompTracker{
			limit:     maxRels,
			errPrefix: "opc rels decompressed size",
		},
		streamTracker: opcDecompTracker{
			limit:     streamTotalLimit,
			errPrefix: "opc stream total decompressed size",
		},
		overlapTracker: opcDecompTracker{
			limit:     overlapLimit,
			errPrefix: "opc overlapping zip entries decompressed size",
		},
		relsCache:      make(map[string]map[string]opcRel),
		relsOrderCache: make(map[string][]opcRel),
	}
	if size > 0 && (fz.minOverflow || fz.minPhysical > uint64(size)) {
		pkg.overlapDet.prescanFast(fz, size)
	} else {
		pkg.overlapDet.armLazyFast(fz, size)
	}
	return pkg
}

// openOPC 打开只读OPC ZIP容器、校验默认条目上限并启用零反射高速只读ZIP引擎与池化DEFLATE解压器
// 入参: r 随机读取器, size 输入字节总长度
// 返回: *opcPackage 只读OPC容器实例, error 打开或解析错误
func openOPC(r io.ReaderAt, size int64) (*opcPackage, error) {
	return openOPCWithLimits(r, size, ContainerLimits{})
}

// openOPCWithLimits 携带自定义安全限额直接通过自研高速只读ZIP引擎打开OPC容器，拒绝Zip Slip路径遍历、记录重复/大小写冲突并启用三路解压限额与惰性重叠防护
// 入参: r 随机读取器, size 输入字节总长度, limits 容器安全限额配置
// 返回: *opcPackage 只读OPC容器实例, error 打开或解析错误
func openOPCWithLimits(r io.ReaderAt, size int64, limits ContainerLimits) (*opcPackage, error) {
	maxEntries := opcMaxEntries
	if limits.MaxEntries < 0 {
		maxEntries = 0
	} else if limits.MaxEntries > 0 {
		maxEntries = limits.MaxEntries
	}
	fz, err := newOPCFastZipReaderWithLimits(r, size, maxEntries, resolveOPCFastZipMaxCDSize(limits))
	if err != nil {
		return nil, err
	}
	return buildOPCPackageFromFastZip(fz, size, limits), nil
}

// applyOPCSnapshotMeta 将源OPC容器的警告、严格模式、全部安全限额与四个解压追踪器限额完整同步至快照包
// 入参: snap 目标内存快照包, src 源OPC容器包
func applyOPCSnapshotMeta(snap, src *opcPackage) {
	snap.warning = src.warning
	snap.strict = src.strict
	snap.hasExplicitMaxTotal = src.hasExplicitMaxTotal
	snap.rawLimits = src.rawLimits
	snap.rawMaxEntries = src.rawMaxEntries
	snap.rawMaxPartBytes = src.rawMaxPartBytes
	snap.maxPartBytes = src.maxPartBytes
	snap.maxTotalBytes = src.maxTotalBytes
	snap.maxStreamBytes = src.maxStreamBytes
	snap.maxRelsBytes = src.maxRelsBytes
	snap.maxDepth = src.maxDepth
	snap.totalTracker.limit = src.totalTracker.limit
	snap.relsTracker.limit = src.relsTracker.limit
	snap.streamTracker.limit = src.streamTracker.limit
	snap.overlapTracker.limit = src.overlapTracker.limit
}

// opcSnapshotPackage 基于零解压原始条目直拷构造脱离底层文件句柄的独立纯内存只读opcPackage快照
// 入参: src 源只读OPC容器包
// 返回: *opcPackage 独立内存只读OPC容器包，失败返回nil
func opcSnapshotPackage(src *opcPackage) *opcPackage {
	if src == nil || (src.fastZip == nil && len(src.files) == 0) {
		return nil
	}
	limits := src.snapshotLimits()
	if src.fastZip != nil && src.files == nil {
		type fastItem struct {
			key  string
			idx  int
			name string
		}
		items := make([]fastItem, 0, len(src.fastZip.entries))
		var totalComp uint64
		for _, slot := range src.fastZip.slots {
			if slot == 0 {
				continue
			}
			fidx := int(slot - 1)
			e := src.fastZip.entries[fidx]
			if e.isDir {
				continue
			}
			items = append(items, fastItem{key: src.fastZip.key(fidx), idx: fidx, name: src.fastZip.rawName(fidx)})
			totalComp += e.compSize
		}
		if len(items) == 0 {
			return nil
		}
		sort.Slice(items, func(i, j int) bool { return items[i].key < items[j].key })
		var buf bytes.Buffer
		if totalComp <= 64<<20 {
			buf.Grow(int(totalComp) + len(items)*128 + 1024)
		}
		zw := zip.NewWriter(&buf)
		for _, it := range items {
			if err := src.fastZip.copyEntryRawToZip(zw, it.idx, it.name); err != nil {
				_ = zw.Close()
				return nil
			}
		}
		if err := zw.Close(); err != nil {
			return nil
		}
		raw := buf.Bytes()
		snap, err := openOPCWithLimits(bytes.NewReader(raw), int64(len(raw)), limits)
		if err != nil {
			return nil
		}
		applyOPCSnapshotMeta(snap, src)
		return snap
	}
	keys := make([]string, 0, len(src.files))
	var totalComp uint64
	for k, f := range src.files {
		if f != nil && !f.FileInfo().IsDir() {
			keys = append(keys, k)
			totalComp += f.CompressedSize64
		}
	}
	if len(keys) == 0 {
		return nil
	}
	sort.Strings(keys)
	var buf bytes.Buffer
	if totalComp <= 64<<20 {
		buf.Grow(int(totalComp) + len(keys)*128 + 1024)
	}
	zw := zip.NewWriter(&buf)
	for _, k := range keys {
		if err := zw.Copy(src.files[k]); err != nil {
			_ = zw.Close()
			return nil
		}
	}
	if err := zw.Close(); err != nil {
		return nil
	}
	raw := buf.Bytes()
	snap, err := openOPCWithLimits(bytes.NewReader(raw), int64(len(raw)), limits)
	if err != nil {
		return nil
	}
	applyOPCSnapshotMeta(snap, src)
	return snap
}

// newOPCLimitedReadCloser 构造带单部件与跨独特部件峰值解压安全上限保护的只读流封装
// 入参: rc 底层解压流, partKey 规范化部件键, partLimit 单部件上限, total 包级峰值追踪器, extraTotal 可选附加峰值追踪器
// 返回: io.ReadCloser 受限只读解压流
func newOPCLimitedReadCloser(rc io.ReadCloser, partKey string, partLimit int64, total *opcDecompTracker, extraTotal *opcDecompTracker) io.ReadCloser {
	return newOPCLimitedReadCloser3(rc, partKey, partLimit, total, extraTotal, nil)
}

// newOPCLimitedReadCloser3 构造支持三路峰值解压上限追踪器（总量、关系与重叠防护）的只读流封装
// 入参: rc 底层解压流, partKey 规范化部件键, partLimit 单部件上限, total 包级峰值追踪器, extraTotal 可选第二峰值追踪器, thirdTotal 可选第三峰值追踪器
// 返回: io.ReadCloser 受限只读解压流
func newOPCLimitedReadCloser3(rc io.ReadCloser, partKey string, partLimit int64, total, extraTotal, thirdTotal *opcDecompTracker) io.ReadCloser {
	return &opcLimitedReadCloser{
		rc:           rc,
		partKey:      partKey,
		hasPartLimit: partLimit > 0,
		partLimit:    partLimit,
		total:        total,
		extraTotal:   extraTotal,
		thirdTotal:   thirdTotal,
	}
}

// readOPCZipFileBounded 按单部件与跨独特部件峰值字节上限流式读取ZIP条目完整内容且初始预分配封顶4MB
// 入参: f 源ZIP条目, partKey 规范化部件键, partLimit 单部件上限, total 包级峰值追踪器, extraTotal 可选附加峰值追踪器
// 返回: []byte 读取的完整字节内容, error 打开、超限或读取错误
func readOPCZipFileBounded(f *zip.File, partKey string, partLimit int64, total *opcDecompTracker, extraTotal *opcDecompTracker) ([]byte, error) {
	return readOPCZipFileBounded3(f, partKey, partLimit, total, extraTotal, nil)
}

// readOPCZipFileBounded3 按单部件与三路跨独特部件峰值上限流式读取ZIP条目完整内容且初始预分配封顶4MB
// 入参: f 源ZIP条目, partKey 规范化部件键, partLimit 单部件上限, total 包级峰值追踪器, extraTotal 可选第二峰值追踪器, thirdTotal 可选第三峰值追踪器
// 返回: []byte 读取的完整字节内容, error 打开、超限或读取错误
func readOPCZipFileBounded3(f *zip.File, partKey string, partLimit int64, total, extraTotal, thirdTotal *opcDecompTracker) ([]byte, error) {
	return readOPCZipFileBoundedLazy(f, partKey, partLimit, total, extraTotal, thirdTotal, nil, nil)
}

// readOPCZipFileBoundedLazy 按单部件、三路跨独特部件峰值与可选惰性重叠触发器读取ZIP条目完整内容，小中Deflate条目走gfxgo.DecompressFlateLimit零中间流快路径
// 入参: f 源ZIP条目, partKey 规范化部件键, partLimit 单部件上限, total 包级峰值追踪器, extraTotal 可选第二峰值追踪器, thirdTotal 可选第三峰值追踪器, lazyDet 可选惰性重叠追踪器, lazyTracker 可选重叠解压上限追踪器
// 返回: []byte 读取的完整字节内容, error 打开、超限或读取错误
func readOPCZipFileBoundedLazy(f *zip.File, partKey string, partLimit int64, total, extraTotal, thirdTotal *opcDecompTracker, lazyDet *opcOverlapTracker, lazyTracker *opcDecompTracker) ([]byte, error) {
	if f == nil {
		return nil, ErrPartNotFound
	}
	const (
		limitOwnerNone = iota
		limitOwnerTotal
		limitOwnerExtra
		limitOwnerThird
		limitOwnerActiveLazy
		limitOwnerPart
		limitOwnerLazy
	)
	var activeLazyTr *opcDecompTracker
	hasLazy := lazyDet != nil && lazyTracker != nil && lazyTracker.limit > 0
	triggerAt := int64(0)
	if hasLazy {
		triggerAt = max(int64(1), lazyTracker.limit/opcOverlapLazyDecompRatioDiv)
		if f.UncompressedSize64 == 0 || lazyDet.isPrescanned() || f.UncompressedSize64 >= uint64(triggerAt) {
			lazyDet.ensurePrescan()
			if lazyDet.isOverlapped(partKey) {
				activeLazyTr = lazyTracker
			}
			lazyDet = nil
			lazyTracker = nil
			hasLazy = false
		}
	}
	if f.Method == zip.Deflate && f.CompressedSize64 > 0 && f.CompressedSize64 <= uint64(opcReadPartMaxInitCap) {
		effLimit := int64(0)
		hasLimit := false
		limitOwner := limitOwnerNone
		if total != nil && total.limit > 0 {
			rem := total.remaining(partKey, 0)
			if !hasLimit || rem <= effLimit {
				effLimit = rem
				hasLimit = true
				limitOwner = limitOwnerTotal
			}
		}
		if extraTotal != nil && extraTotal.limit > 0 {
			rem := extraTotal.remaining(partKey, 0)
			if !hasLimit || rem <= effLimit {
				effLimit = rem
				hasLimit = true
				limitOwner = limitOwnerExtra
			}
		}
		if thirdTotal != nil && thirdTotal.limit > 0 {
			rem := thirdTotal.remaining(partKey, 0)
			if !hasLimit || rem <= effLimit {
				effLimit = rem
				hasLimit = true
				limitOwner = limitOwnerThird
			}
		}
		if activeLazyTr != nil && activeLazyTr.limit > 0 {
			rem := activeLazyTr.remaining(partKey, 0)
			if !hasLimit || rem <= effLimit {
				effLimit = rem
				hasLimit = true
				limitOwner = limitOwnerActiveLazy
			}
		}
		if partLimit > 0 && (!hasLimit || partLimit <= effLimit) {
			effLimit = partLimit
			hasLimit = true
			limitOwner = limitOwnerPart
		}
		if hasLazy {
			rem := lazyTracker.remaining(partKey, 0)
			if !hasLimit || rem < effLimit {
				if rem == 0 {
					lazyDet.ensurePrescan()
					if lazyDet.isOverlapped(partKey) {
						activeLazyTr = lazyTracker
						effLimit = 0
						hasLimit = true
						limitOwner = limitOwnerActiveLazy
					}
					lazyDet = nil
					lazyTracker = nil
					hasLazy = false
				} else {
					effLimit = rem
					hasLimit = true
					limitOwner = limitOwnerLazy
				}
			}
		}
		if !hasLimit || effLimit > 0 {
			if rawR, rerr := f.OpenRaw(); rerr == nil {
				compLen := int(f.CompressedSize64)
				bp := opcRawCompBufPool.Get().(*[]byte)
				comp := *bp
				if cap(comp) < compLen {
					comp = make([]byte, compLen)
				} else {
					comp = comp[:compLen]
				}
				_, readErr := io.ReadFull(rawR, comp)
				if readErr == nil {
					initCap := 0
					if f.UncompressedSize64 > 0 {
						capVal := min(f.UncompressedSize64, uint64(opcReadPartMaxInitCap))
						if hasLimit && capVal > uint64(effLimit) {
							capVal = uint64(effLimit)
						}
						initCap = int(capVal)
					}
					maxOut := int64(0)
					if hasLimit {
						maxOut = effLimit
					}
					dst := make([]byte, 0, initCap)
					out, derr := gfxgo.DecompressFlateLimit(dst, comp, maxOut)
					if cap(comp) <= opcFlateScratchMaxCap {
						*bp = comp[:0]
						opcRawCompBufPool.Put(bp)
					}
					if derr == nil && uint64(len(out)) == f.UncompressedSize64 && crc32.ChecksumIEEE(out) == f.CRC32 {
						nOut := int64(len(out))
						if activeLazyTr != nil {
							if aerr := activeLazyTr.advance(partKey, nOut); aerr != nil {
								return nil, aerr
							}
						} else if hasLazy && nOut >= triggerAt {
							lazyDet.ensurePrescan()
							if lazyDet.isOverlapped(partKey) {
								if aerr := lazyTracker.advance(partKey, nOut); aerr != nil {
									return nil, aerr
								}
							}
						}
						if thirdTotal != nil {
							if aerr := thirdTotal.advance(partKey, nOut); aerr != nil {
								return nil, aerr
							}
						}
						if extraTotal != nil {
							if aerr := extraTotal.advance(partKey, nOut); aerr != nil {
								return nil, aerr
							}
						}
						if total != nil {
							if aerr := total.advance(partKey, nOut); aerr != nil {
								return nil, aerr
							}
						}
						return out, nil
					}
					if errors.Is(derr, gfxgo.ErrLimit) && hasLimit {
						over := effLimit + 1
						switch limitOwner {
						case limitOwnerPart:
							return nil, fmt.Errorf("%w: opc part decompressed size exceeds limit %d", ErrLimitExceeded, partLimit)
						case limitOwnerTotal:
							if aerr := total.advance(partKey, over); aerr != nil {
								return nil, aerr
							}
						case limitOwnerExtra:
							if aerr := extraTotal.advance(partKey, over); aerr != nil {
								return nil, aerr
							}
						case limitOwnerThird:
							if aerr := thirdTotal.advance(partKey, over); aerr != nil {
								return nil, aerr
							}
						case limitOwnerActiveLazy:
							if aerr := activeLazyTr.advance(partKey, over); aerr != nil {
								return nil, aerr
							}
						case limitOwnerLazy:
							lazyDet.ensurePrescan()
							if lazyDet.isOverlapped(partKey) {
								if aerr := lazyTracker.advance(partKey, over); aerr != nil {
									return nil, aerr
								}
							}
							lazyDet = nil
							lazyTracker = nil
							hasLazy = false
						}
					} else if derr == nil && hasLazy && int64(len(out)) >= triggerAt {
						lazyDet.ensurePrescan()
						if lazyDet.isOverlapped(partKey) {
							activeLazyTr = lazyTracker
						}
						lazyDet = nil
						lazyTracker = nil
						hasLazy = false
					}
				} else if cap(comp) <= opcFlateScratchMaxCap {
					*bp = comp[:0]
					opcRawCompBufPool.Put(bp)
				}
			}
		}
	}
	if activeLazyTr != nil {
		if extraTotal == nil {
			extraTotal = activeLazyTr
			activeLazyTr = nil
		} else if thirdTotal == nil {
			thirdTotal = activeLazyTr
			activeLazyTr = nil
		}
	}
	rawRC, err := f.Open()
	if err != nil {
		return nil, err
	}
	rc := newOPCLimitedReadCloser3(rawRC, partKey, partLimit, total, extraTotal, thirdTotal)
	if limRC, ok := rc.(*opcLimitedReadCloser); ok {
		if activeLazyTr != nil {
			limRC.lazyOverlapDet = &opcOverlapTracker{detected: true, prescanned: true}
			limRC.lazyOverlapTracker = activeLazyTr
		} else if lazyDet != nil && lazyTracker != nil && lazyTracker.limit > 0 {
			limRC.lazyOverlapDet = lazyDet
			limRC.lazyOverlapTracker = lazyTracker
		}
	}
	defer rc.Close()
	initCap := 0
	if f.UncompressedSize64 > 0 {
		capVal := min(f.UncompressedSize64, uint64(opcReadPartMaxInitCap))
		if partLimit > 0 && capVal > uint64(partLimit) {
			capVal = uint64(partLimit)
		}
		for _, tr := range []*opcDecompTracker{total, extraTotal, thirdTotal, activeLazyTr, lazyTracker} {
			if tr != nil && tr.limit > 0 && capVal > uint64(tr.limit) {
				capVal = uint64(tr.limit)
			}
		}
		initCap = int(capVal)
	}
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

// opcNeedsZIPUTF8Flag 判断ZIP条目路径是否包含非ASCII的有效UTF-8字节从而需设置通用位标志0x800
// 入参: name ZIP条目路径名
// 返回: bool 是否需要设置UTF-8标志位
func opcNeedsZIPUTF8Flag(name string) bool {
	hasNonASCII := false
	for i := 0; i < len(name); i++ {
		if name[i] >= 0x80 {
			hasNonASCII = true
			break
		}
	}
	return hasNonASCII && utf8.ValidString(name)
}

// cloneDocProperties 深拷贝DocumentProperties及其Custom自定义属性切片与潜在字节负载
// 入参: props 源文档属性
// 返回: DocumentProperties 隔离深拷贝文档属性
func cloneDocProperties(props DocumentProperties) DocumentProperties {
	cp := props
	if len(props.Custom) > 0 {
		cp.Custom = make([]DocumentCustomProperty, len(props.Custom))
		for i, item := range props.Custom {
			if b, ok := item.Value.([]byte); ok {
				item.Value = bytes.Clone(b)
			}
			cp.Custom[i] = item
		}
	}
	return cp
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

// stripUTF8BOM 若字节切片以UTF-8 BOM(0xEF 0xBB 0xBF)开头则剥离前3字节返回子切片
// 入参: data 原始字节切片
// 返回: []byte 剥离可选UTF-8 BOM后的字节切片
func stripUTF8BOM(data []byte) []byte {
	if len(data) >= 3 && data[0] == 0xEF && data[1] == 0xBB && data[2] == 0xBF {
		return data[3:]
	}
	return data
}

// acquireXMLScanner 从sync.Pool借出零反射字节流XML扫描器并绑定输入切片
// 入参: data XML原始字节切片
// 返回: *xmlScanner 池化XML扫描器实例
func acquireXMLScanner(data []byte) *xmlScanner {
	s := xmlScannerPool.Get().(*xmlScanner)
	s.strict = false
	s.emitComments = false
	s.emitPI = false
	s.maxDepth = 0
	s.maxNSStack = 0
	s.reset(data)
	return s
}

// acquireXMLScannerWithDepth 从sync.Pool借出按指定最大嵌套深度配置的XML扫描器
// 入参: data XML原始字节切片, maxDepth 最大嵌套深度上限
// 返回: *xmlScanner 池化XML扫描器实例
func acquireXMLScannerWithDepth(data []byte, maxDepth int) *xmlScanner {
	s := xmlScannerPool.Get().(*xmlScanner)
	s.strict = false
	s.emitComments = false
	s.emitPI = false
	s.maxDepth = 0
	s.maxNSStack = 0
	s.applyMaxDepth(maxDepth)
	s.reset(data)
	return s
}

// acquireStrictXMLScannerWithDepth 从sync.Pool借出启用严格XML 1.0校验且按指定最大深度配置的XML扫描器
// 入参: data XML原始字节切片, maxDepth 最大嵌套深度上限
// 返回: *xmlScanner 池化严格XML扫描器实例
func acquireStrictXMLScannerWithDepth(data []byte, maxDepth int) *xmlScanner {
	s := xmlScannerPool.Get().(*xmlScanner)
	s.strict = true
	s.emitComments = false
	s.emitPI = false
	s.maxDepth = 0
	s.maxNSStack = 0
	s.applyMaxDepth(maxDepth)
	s.reset(data)
	return s
}

// releaseXMLScanner 清空内部字节切片引用并将XML扫描器归还sync.Pool
// 入参: s 待归还的XML扫描器实例
func releaseXMLScanner(s *xmlScanner) {
	if s == nil {
		return
	}
	s.strict = false
	s.emitComments = false
	s.emitPI = false
	s.maxDepth = 0
	s.maxNSStack = 0
	s.data = nil
	s.rawName = nil
	s.local = nil
	s.text = nil
	clear(s.attrScratch[:])
	s.attrs = nil
	clear(s.nsScratch[:])
	for i := range s.nsStack {
		s.nsStack[i] = xmlNSBinding{}
	}
	s.nsStack = nil
	for i := range s.strictStack {
		s.strictStack[i] = nil
	}
	if cap(s.strictStack) > 64 {
		s.strictStack = nil
	} else {
		s.strictStack = s.strictStack[:0]
	}
	s.strictErr = nil
	s.strictSeenRoot = false
	s.strictRootDone = false
	s.strictSeenDoctype = false
	s.nsMaxDepth = 0
	xmlScannerPool.Put(s)
}

// newXMLScanner 创建零反射字节流XML扫描器
// 入参: data XML原始字节切片
// 返回: *xmlScanner XML扫描器实例
func newXMLScanner(data []byte) *xmlScanner {
	s := &xmlScanner{}
	s.reset(data)
	return s
}

// newXMLScannerWithDepth 创建按指定最大嵌套深度配置的零反射字节流XML扫描器（<0表示不限，0采用默认上限）
// 入参: data XML原始字节切片, maxDepth 最大嵌套深度上限
// 返回: *xmlScanner XML扫描器实例
func newXMLScannerWithDepth(data []byte, maxDepth int) *xmlScanner {
	s := &xmlScanner{}
	s.applyMaxDepth(maxDepth)
	s.reset(data)
	return s
}

// newStrictXMLScanner 创建启用单遍XML 1.0严格语法规范校验的零反射字节流XML扫描器
// 入参: data XML原始字节切片
// 返回: *xmlScanner 严格模式XML扫描器实例
func newStrictXMLScanner(data []byte) *xmlScanner {
	s := &xmlScanner{strict: true}
	s.reset(data)
	return s
}

// newStrictXMLScannerWithDepth 创建按指定最大嵌套深度配置的严格模式零反射字节流XML扫描器（<0表示不限，0采用默认上限）
// 入参: data XML原始字节切片, maxDepth 最大嵌套深度上限
// 返回: *xmlScanner 严格模式XML扫描器实例
func newStrictXMLScannerWithDepth(data []byte, maxDepth int) *xmlScanner {
	s := &xmlScanner{strict: true}
	s.applyMaxDepth(maxDepth)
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

// isValidXMLNCName 判断字符串是否为不含冒号的合法XML Namespaces NCName
// 入参: s 待校验名称字符串
// 返回: bool 是否为合法XML NCName
func isValidXMLNCName(s string) bool {
	return s != "" && strings.IndexByte(s, ':') < 0 && isStrictXMLNameValid([]byte(s))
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

// equalFoldASCII 按等长字节执行ASCII大小写无关比较，避免Unicode折叠膨胀导致字节下标错位
// 入参: a 首个字符串, b 次个字符串
// 返回: bool 是否ASCII大小写无关相等
func equalFoldASCII(a, b string) bool {
	if len(a) != len(b) {
		return false
	}
	for i := 0; i < len(a); i++ {
		ca, cb := a[i], b[i]
		if ca == cb {
			continue
		}
		if ca >= 'A' && ca <= 'Z' {
			ca += 'a' - 'A'
		}
		if cb >= 'A' && cb <= 'Z' {
			cb += 'a' - 'A'
		}
		if ca != cb {
			return false
		}
	}
	return true
}

// isOPCEscapingPath 判断原始OPC部件路径或关系目标是否含NUL字节或逃逸包根的..路径遍历段
// 入参: raw 原始路径字符串
// 返回: bool 是否为非法路径遍历或含NUL路径
func isOPCEscapingPath(raw string) bool {
	if raw == "" {
		return false
	}
	check := func(s string) bool {
		if strings.IndexByte(s, 0) >= 0 {
			return true
		}
		if strings.ContainsRune(s, '\\') {
			s = strings.ReplaceAll(s, "\\", "/")
		}
		for len(s) > 0 && s[0] == '/' {
			s = s[1:]
		}
		if s == "" {
			return false
		}
		cleaned := path.Clean(s)
		return cleaned == ".." || strings.HasPrefix(cleaned, "../")
	}
	if check(raw) {
		return true
	}
	if unesc, err := url.PathUnescape(raw); err == nil && unesc != raw {
		if check(unesc) {
			return true
		}
	}
	return false
}

// resolveOPCRelTargetPath 相对源部件路径解析非外部OPC关系目标，支持同文档#锚点与URI百分号解码并返回规范化小写路径（逃逸包根返回空串）
// 入参: sourcePart 源部件路径（空串表示包根）, target 相对或绝对目标路径
// 返回: string 规范化小写目标部件路径，非法或逃逸返回空串
func resolveOPCRelTargetPath(sourcePart, target string) string {
	if target == "" {
		return ""
	}
	if strings.IndexByte(target, 0) >= 0 {
		return ""
	}
	if target[0] == '#' {
		if sourcePart == "" {
			return ""
		}
		if canon := canonicalOPCPartKey(sourcePart); canon != "" {
			return canon
		}
		return normalizeOPCPartName(sourcePart)
	}
	if strings.ContainsRune(target, '\\') {
		target = strings.ReplaceAll(target, "\\", "/")
	}
	joined := target
	if target[0] != '/' {
		cleanSrc := cleanOPCCanonPartPath(sourcePart)
		if cleanSrc == "" {
			cleanSrc = cleanOPCPartPath(sourcePart)
		}
		if cleanSrc != "" {
			dir := path.Dir(cleanSrc)
			if dir != "." && dir != "/" {
				joined = dir + "/" + target
			}
		}
	}
	if isOPCEscapingPath(joined) {
		return ""
	}
	return canonicalOPCPartKey(joined)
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

// cleanOPCCanonPartPath 对OPC部件路径执行剥离#fragment、单次百分号解码与相对路径归一化（保留原始大小写）
// 入参: name 原始部件路径或URI路径
// 返回: string 规范化后的部件路径（非法或逃逸返回空串）
func cleanOPCCanonPartPath(name string) string {
	if name == "" || strings.IndexByte(name, 0) >= 0 {
		return ""
	}
	base := name
	if idx := strings.IndexByte(base, '#'); idx >= 0 {
		base = base[:idx]
	}
	if base == "" {
		return ""
	}
	if strings.IndexByte(base, '%') >= 0 {
		if unesc, err := url.PathUnescape(base); err == nil {
			base = unesc
		}
	}
	if idx := strings.IndexByte(base, '#'); idx >= 0 {
		base = base[:idx]
	}
	if isOPCEscapingPath(base) {
		return ""
	}
	return cleanOPCPartPath(base)
}

// canonicalOPCPartKey 生成剥离#fragment、单次百分号解码、路径归一化与小写折叠后的OPC规范碰撞键
// 入参: name 原始部件路径或URI路径
// 返回: string 规范化小写碰撞键（非法或逃逸返回空串）
func canonicalOPCPartKey(name string) string {
	cleaned := cleanOPCCanonPartPath(name)
	if cleaned == "" {
		return ""
	}
	return strings.ToLower(cleaned)
}

// cleanOPCPartPath 规范化OPC部件路径但保留原始大小写，拒绝含NUL或逃逸包根的..路径遍历段
// 入参: name 原始OPC部件路径
// 返回: string 规范化后的部件路径（非法或逃逸返回空串）
func cleanOPCPartPath(name string) string {
	if name == "" || strings.IndexByte(name, 0) >= 0 {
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
	if cleaned == "" || cleaned == "." || cleaned == "/" || cleaned == ".." || strings.HasPrefix(cleaned, "../") {
		return ""
	}
	for len(cleaned) > 0 && cleaned[0] == '/' {
		cleaned = cleaned[1:]
	}
	if cleaned == "" || cleaned == "." || cleaned == ".." || strings.HasPrefix(cleaned, "../") {
		return ""
	}
	return cleaned
}

// resolveSafeInternalPropTarget 校验属性关系是否为合法非外部内部部件目标并返回规范路径
// 入参: target 关系目标路径, targetMode 关系目标模式
// 返回: string 合法内部部件路径（外部、逃逸或非法目标返回空串）
func resolveSafeInternalPropTarget(target, targetMode string) string {
	if strings.EqualFold(targetMode, "External") {
		return ""
	}
	if isOPCEscapingPath(target) {
		return ""
	}
	cleaned := cleanOPCPartPath(target)
	if cleaned == "" || strings.Contains(cleaned, "://") {
		return ""
	}
	return cleaned
}

// pickPropTarget 从包根关系中选取指定属性类型的首个合法内部部件路径，无合法内部关系时回退默认路径
// 入参: rels 包根关系列表, relType 目标属性关系类型URI, defaultTarget 默认内部部件路径
// 返回: string 实际读写的内部属性部件路径
func pickPropTarget(rels []OPCRelationship, relType, defaultTarget string) string {
	for _, r := range rels {
		if matchRelType(r.Type, relType) {
			if cleaned := resolveSafeInternalPropTarget(r.Target, r.TargetMode); cleaned != "" {
				return cleaned
			}
		}
	}
	return defaultTarget
}

// pickCustomPropsTarget 从包根关系中选取首个合法内部自定义属性部件路径，无合法内部关系时回退默认路径
// 入参: rels 包根关系列表
// 返回: string 实际写入的自定义属性内部部件路径
func pickCustomPropsTarget(rels []OPCRelationship) string {
	return pickPropTarget(rels, relTypeCustomProps, "docProps/custom.xml")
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
	return mceIsUnderstoodNS(uri, nil)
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

// parseCorePropsXMLStrictWithDepth 按指定深度上限严格解析docProps/core.xml中的全部标准核心文档属性并传播MCE校验与深度错误
// 入参: data core.xml原始字节切片, maxDepth 最大嵌套深度上限（<0不限，0默认）, props 目标文档属性结构指针
// 返回: error MCE校验或超限错误
func parseCorePropsXMLStrictWithDepth(data []byte, maxDepth int, props *DocumentProperties) error {
	if props == nil || len(data) == 0 {
		return nil
	}
	var opts []mceOption
	if maxDepth != 0 {
		opts = append(opts, mceWithMaxDepth(maxDepth))
	}
	processed, err := preprocessMCEXML(data, opts...)
	if err != nil {
		return err
	}
	sc := newXMLScannerWithDepth(processed, maxDepth)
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
	if sc.strictErr != nil {
		return sc.strictErr
	}
	return nil
}

// parseAppPropsXMLStrictWithDepth 按指定深度上限严格解析docProps/app.xml中的全部标准扩展文档属性与统计计数并传播MCE校验与深度错误
// 入参: data app.xml原始字节切片, maxDepth 最大嵌套深度上限（<0不限，0默认）, props 目标文档属性结构指针
// 返回: error MCE校验或超限错误
func parseAppPropsXMLStrictWithDepth(data []byte, maxDepth int, props *DocumentProperties) error {
	if props == nil || len(data) == 0 {
		return nil
	}
	var opts []mceOption
	if maxDepth != 0 {
		opts = append(opts, mceWithMaxDepth(maxDepth))
	}
	processed, err := preprocessMCEXML(data, opts...)
	if err != nil {
		return err
	}
	sc := newXMLScannerWithDepth(processed, maxDepth)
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
	if sc.strictErr != nil {
		return sc.strictErr
	}
	return nil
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
func buildCorePropsXML(props DocumentProperties) []byte {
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
func buildAppPropsXML(props DocumentProperties) []byte {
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

// parseCustomPropsXMLStrict 严格解析docProps/custom.xml中的自定义属性集合并传播MCE校验与深度错误
// 入参: data custom.xml原始字节切片
// 返回: []DocumentCustomProperty 解析后的自定义属性列表, error MCE校验或超限错误
func parseCustomPropsXMLStrict(data []byte) ([]DocumentCustomProperty, error) {
	return parseCustomPropsXMLStrictWithDepth(data, 0)
}

// parseCustomPropsXMLStrictWithDepth 按指定深度上限严格解析docProps/custom.xml中的自定义属性集合并传播MCE校验与深度错误
// 入参: data custom.xml原始字节切片, maxDepth 最大嵌套深度上限（<0不限，0默认）
// 返回: []DocumentCustomProperty 解析后的自定义属性列表, error MCE校验或超限错误
func parseCustomPropsXMLStrictWithDepth(data []byte, maxDepth int) ([]DocumentCustomProperty, error) {
	if len(data) == 0 {
		return nil, nil
	}
	var opts []mceOption
	if maxDepth != 0 {
		opts = append(opts, mceWithMaxDepth(maxDepth))
	}
	processed, err := preprocessMCEXML(data, opts...)
	if err != nil {
		return nil, err
	}
	sc := newXMLScannerWithDepth(processed, maxDepth)
	var out []DocumentCustomProperty
	for sc.next() {
		if sc.kind != xmlStart || !sc.isLocal("property") {
			continue
		}
		prop := DocumentCustomProperty{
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
	if sc.strictErr != nil {
		return nil, sc.strictErr
	}
	return out, nil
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
		if v, err := strconv.ParseFloat(strings.TrimSpace(raw), 64); err == nil && !math.IsNaN(v) && !math.IsInf(v, 0) {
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
func formatCustomPropValue(prop DocumentCustomProperty) (string, string) {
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
		low := strings.ToLower(vtType)
		switch low {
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
		default:
			if validCustomPropVTTypes[low] {
				vtType = low
			} else {
				vtType = "lpwstr"
			}
		}
	}
	if !isValidXMLNCName(vtType) {
		vtType = "lpwstr"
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
func buildCustomPropsXML(custom []DocumentCustomProperty) []byte {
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
		if !isValidXMLNCName(vtType) {
			vtType = "lpwstr"
		}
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

// formatFromContentType 根据OOXML内容类型识别文档格式（覆盖docx/dotx/docm/dotm/xlsx/xltx/xlsm/xltm/xlam/pptx/potx/ppsx/pptm/potm/ppsm/ppam/sldx/sldm）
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
		strings.Contains(low, "ms-excel.template.macroenabled.main"),
		strings.Contains(low, "ms-excel.addin.macroenabled.main"):
		return "xlsx"
	case strings.Contains(low, "presentationml.presentation.main"),
		strings.Contains(low, "presentationml.template.main"),
		strings.Contains(low, "presentationml.slideshow.main"),
		strings.Contains(low, "ms-powerpoint.presentation.macroenabled.main"),
		strings.Contains(low, "ms-powerpoint.template.macroenabled.main"),
		strings.Contains(low, "ms-powerpoint.slideshow.macroenabled.main"),
		strings.Contains(low, "ms-powerpoint.addin.macroenabled.main"),
		strings.Contains(low, "ms-powerpoint.slide.macroenabled.main"),
		strings.Contains(low, "presentationml.slide.main"),
		strings.Contains(low, "presentationml.slide+xml"):
		return "pptx"
	}
	return ""
}

// variantFromContentType 根据OOXML主部件MIME内容类型识别规范化文档变体标识
// 入参: ct 主文档部件MIME内容类型
// 返回: string 文档变体标识，无法识别返回空串
func variantFromContentType(ct string) string {
	low := strings.ToLower(strings.TrimSpace(ct))
	switch {
	case strings.Contains(low, "ms-word.template.macroenabledtemplate.main"),
		strings.Contains(low, "ms-excel.template.macroenabled.main"),
		strings.Contains(low, "ms-powerpoint.template.macroenabled.main"):
		return "macroTemplate"
	case strings.Contains(low, "ms-powerpoint.slideshow.macroenabled.main"):
		return "macroShow"
	case strings.Contains(low, "ms-powerpoint.slide.macroenabled.main"):
		return "macroSlide"
	case strings.Contains(low, "ms-excel.addin.macroenabled.main"),
		strings.Contains(low, "ms-powerpoint.addin.macroenabled.main"):
		return "addin"
	case strings.Contains(low, "ms-word.document.macroenabled.main"),
		strings.Contains(low, "ms-excel.sheet.macroenabled.main"),
		strings.Contains(low, "ms-powerpoint.presentation.macroenabled.main"):
		return "macro"
	case strings.Contains(low, "wordprocessingml.template.main"),
		strings.Contains(low, "spreadsheetml.template.main"),
		strings.Contains(low, "presentationml.template.main"):
		return "template"
	case strings.Contains(low, "presentationml.slideshow.main"):
		return "show"
	case strings.Contains(low, "presentationml.slide.main"),
		strings.Contains(low, "presentationml.slide+xml"):
		return "slide"
	case strings.Contains(low, "wordprocessingml.document.main"),
		strings.Contains(low, "spreadsheetml.sheet.main"),
		strings.Contains(low, "presentationml.presentation.main"):
		return "document"
	}
	return ""
}

// normalizeDocumentVariant 将用户输入的变体名或文件扩展名归一化为标准变体标识
// 入参: variant 原始变体名称或扩展名
// 返回: string 标准变体标识
func normalizeDocumentVariant(variant string) string {
	switch strings.ToLower(strings.TrimPrefix(strings.TrimSpace(variant), ".")) {
	case "":
		return ""
	case "document", "docx", "xlsx", "pptx", "sheet", "presentation":
		return "document"
	case "template", "dotx", "xltx", "potx":
		return "template"
	case "macro", "docm", "xlsm", "pptm", "macroenabled":
		return "macro"
	case "macrotemplate", "macro-template", "macro_template", "dotm", "xltm", "potm":
		return "macroTemplate"
	case "show", "slideshow", "ppsx":
		return "show"
	case "macroshow", "macro-show", "macro_show", "macroslideshow", "ppsm":
		return "macroShow"
	case "addin", "add-in", "add_in", "xlam", "ppam":
		return "addin"
	case "slide", "sldx":
		return "slide"
	case "macroslide", "macro-slide", "macro_slide", "sldm":
		return "macroSlide"
	default:
		return ""
	}
}

// resolveMainContentType 根据目标格式、写出配置（变体/宏剥离/VBA注入）与原始主内容类型决定最终主部件MIME内容类型
// 入参: format 文档格式标识(docx/xlsx/pptx), cfg 内部写出配置, origCT 源文档主部件内容类型
// 返回: string 最终写入的主部件MIME内容类型
func resolveMainContentType(format string, cfg writeConfig, origCT string) string {
	v := normalizeDocumentVariant(cfg.documentVariant)
	if v == "" && origCT != "" && formatFromContentType(origCT) == format {
		v = variantFromContentType(origCT)
	}
	if v == "" {
		v = "document"
	}
	if cfg.stripMacros {
		switch v {
		case "macro", "addin":
			v = "document"
		case "macroTemplate":
			v = "template"
		case "macroShow":
			v = "show"
		case "macroSlide":
			v = "slide"
		}
	} else if len(cfg.vbaProject) > 0 {
		switch v {
		case "document":
			v = "macro"
		case "template":
			v = "macroTemplate"
		case "show":
			v = "macroShow"
		case "slide":
			v = "macroSlide"
		}
	}
	switch format {
	case FormatDOCX:
		switch v {
		case "template":
			return ctWordTemplate
		case "macro":
			return ctWordMacro
		case "macroTemplate":
			return ctWordMacroTemplate
		default:
			return ctWordMain
		}
	case FormatXLSX:
		switch v {
		case "template":
			return ctExcelTemplate
		case "macro":
			return ctExcelMacro
		case "macroTemplate":
			return ctExcelMacroTemplate
		case "addin":
			return ctExcelAddin
		default:
			return ctExcelMain
		}
	case FormatPPTX:
		switch v {
		case "template":
			return ctPPTTemplate
		case "show":
			return ctPPTShow
		case "macro":
			return ctPPTMacro
		case "macroTemplate":
			return ctPPTMacroTemplate
		case "macroShow":
			return ctPPTMacroShow
		case "addin":
			return ctPPTAddin
		case "slide":
			return ctPPTSlide
		case "macroSlide":
			return ctPPTMacroSlide
		default:
			return ctPPTMain
		}
	default:
		if origCT != "" {
			return origCT
		}
		return ""
	}
}

// isOPCMacroPart 判断指定OPC部件路径是否属于VBA宏工程、VBA数据、宏签名或Excel 4.0 XLM宏表/对话框表部件
// 入参: partPath OPC部件路径
// 返回: bool 是否为宏相关部件
func isOPCMacroPart(partPath string) bool {
	norm := normalizeOPCPartName(partPath)
	if norm == "" {
		return false
	}
	if src, ok := opcSourcePartFromRelsPath(norm); ok && src != "" {
		return isOPCMacroPart(src)
	}
	if strings.HasPrefix(norm, "xl/macrosheets/") || strings.Contains(norm, "/macrosheets/") ||
		strings.HasPrefix(norm, "xl/dialogsheets/") || strings.Contains(norm, "/dialogsheets/") {
		return true
	}
	base := path.Base(norm)
	return base == "vbaproject.bin" || base == "vbadata.xml" || base == "vbaprojectsignature.bin"
}

// isOPCMacroRel 判断OPC关系条目是否属于VBA宏工程、VBA数据、宏签名或Excel 4.0 XLM宏表/对话框表关系
// 入参: srcPkg 可选源OPC容器, sourcePart 源部件路径, r 关系条目
// 返回: bool 是否为宏相关关系
func isOPCMacroRel(srcPkg *opcPackage, sourcePart string, r opcRel) bool {
	lowType := strings.ToLower(r.Type)
	if matchRelType(r.Type, relTypeVBAProject) ||
		matchRelType(r.Type, relTypeVBAData) ||
		matchRelType(r.Type, relTypeVBASig) ||
		matchRelType(r.Type, relTypeXLMacroSheet) ||
		matchRelType(r.Type, relTypeXLIntlMacroSheet) ||
		matchRelType(r.Type, relTypeXLDialogSheet) ||
		strings.Contains(lowType, "vbaproject") ||
		strings.Contains(lowType, "vbadata") ||
		strings.Contains(lowType, "macrosheet") ||
		strings.Contains(lowType, "dialogsheet") {
		return true
	}
	if !strings.EqualFold(r.TargetMode, "External") {
		if srcPkg != nil {
			if isOPCMacroPart(srcPkg.resolveTarget(sourcePart, r.Target)) {
				return true
			}
		} else {
			cleanedTarget := cleanOPCPartPath(r.Target)
			lowTarget := strings.ToLower(cleanedTarget)
			if strings.HasPrefix(lowTarget, "macrosheets/") || strings.Contains(lowTarget, "/macrosheets/") ||
				strings.HasPrefix(lowTarget, "dialogsheets/") || strings.Contains(lowTarget, "/dialogsheets/") {
				return true
			}
			base := strings.ToLower(path.Base(cleanedTarget))
			if base == "vbaproject.bin" || base == "vbadata.xml" || base == "vbaprojectsignature.bin" {
				return true
			}
		}
	}
	return false
}

// isOPCMacroContentType 判断MIME内容类型是否属于VBA宏工程、VBA数据、启用宏或XLM宏表/对话框表内容类型
// 入参: contentType MIME内容类型字符串
// 返回: bool 是否为宏相关内容类型
func isOPCMacroContentType(contentType string) bool {
	low := strings.ToLower(strings.TrimSpace(contentType))
	return strings.Contains(low, "ms-office.vbaproject") ||
		strings.Contains(low, "macroenabled") ||
		strings.Contains(low, "vbadata") ||
		strings.Contains(low, "macrosheet") ||
		strings.Contains(low, "dialogsheet")
}

// isOPCPrinterSettingsPart 判断指定OPC部件路径是否属于打印机二进制配置部件或其关系部件
// 入参: partPath OPC部件路径
// 返回: bool 是否为打印机设置部件
func isOPCPrinterSettingsPart(partPath string) bool {
	norm := normalizeOPCPartName(partPath)
	if norm == "" {
		return false
	}
	if src, ok := opcSourcePartFromRelsPath(norm); ok && src != "" {
		return isOPCPrinterSettingsPart(src)
	}
	return strings.HasPrefix(norm, "printersettings/") || strings.Contains(norm, "/printersettings/")
}

// isOPCPrinterSettingsRel 判断OPC关系条目是否指向打印机二进制配置部件
// 入参: srcPkg 可选源OPC容器, sourcePart 源部件路径, r 关系条目
// 返回: bool 是否为打印机设置关系
func isOPCPrinterSettingsRel(srcPkg *opcPackage, sourcePart string, r opcRel) bool {
	if matchRelType(r.Type, relTypePrinterSettings) || strings.Contains(strings.ToLower(r.Type), "printersettings") {
		return true
	}
	if !strings.EqualFold(r.TargetMode, "External") {
		if srcPkg != nil {
			if isOPCPrinterSettingsPart(srcPkg.resolveTarget(sourcePart, r.Target)) {
				return true
			}
		} else {
			lowTarget := strings.ToLower(cleanOPCPartPath(r.Target))
			if strings.HasPrefix(lowTarget, "printersettings/") || strings.Contains(lowTarget, "/printersettings/") {
				return true
			}
		}
	}
	return false
}

// isOPCPrinterSettingsContentType 判断MIME内容类型是否属于打印机配置类型
// 入参: contentType MIME内容类型字符串
// 返回: bool 是否为打印机配置类型
func isOPCPrinterSettingsContentType(contentType string) bool {
	return strings.Contains(strings.ToLower(strings.TrimSpace(contentType)), "printersettings")
}

// opcStripPrinterSettingsDefaults 清理默认内容类型映射中的打印机配置类型注册
// 入参: defaults 扩展名到默认MIME类型映射, hasUnoverriddenExt 检查指定扩展名是否仍被非打印机无Override部件引用的回调
func opcStripPrinterSettingsDefaults(defaults map[string]string, hasUnoverriddenExt func(ext string) bool) {
	for ext, ct := range defaults {
		if !isOPCPrinterSettingsContentType(ct) {
			continue
		}
		if hasUnoverriddenExt != nil && hasUnoverriddenExt(ext) {
			defaults[ext] = "application/octet-stream"
		} else {
			delete(defaults, ext)
		}
	}
}

// filterPrinterSettingsOPCRels 从关系切片中过滤移除全部打印机设置相关关系条目
// 入参: rels 原关系列表, sourcePart 源部件路径
// 返回: []opcRel 过滤后的关系列表
func filterPrinterSettingsOPCRels(rels []opcRel, sourcePart string) []opcRel {
	if len(rels) == 0 {
		return rels
	}
	out := make([]opcRel, 0, len(rels))
	for _, r := range rels {
		if isOPCPrinterSettingsRel(nil, sourcePart, r) {
			continue
		}
		out = append(out, r)
	}
	return out
}

// isOPCExternalLinkRel 判断OPC关系条目是否属于TargetMode="External"外链关系
// 入参: r 关系条目
// 返回: bool 是否为外链关系
func isOPCExternalLinkRel(r opcRel) bool {
	return strings.EqualFold(strings.TrimSpace(r.TargetMode), "External")
}

// filterExternalLinkOPCRels 从关系切片中过滤移除全部TargetMode="External"外链关系
// 入参: rels 原关系列表
// 返回: []opcRel 过滤后的关系列表
func filterExternalLinkOPCRels(rels []opcRel) []opcRel {
	if len(rels) == 0 {
		return rels
	}
	out := make([]opcRel, 0, len(rels))
	for _, r := range rels {
		if isOPCExternalLinkRel(r) {
			continue
		}
		out = append(out, r)
	}
	return out
}

// stripWorkbookMacroSheetRefs 从xl/workbook.xml中剔除引用已剥离XLM宏表或对话框表rId的sheet元素
// 入参: wbXML 工作簿主XML原始字节, droppedRIDs 被剥离的宏表关系ID集合
// 返回: []byte 清理后的工作簿XML字节, bool 是否发生修改, error XML扫描超限错误
func stripWorkbookMacroSheetRefs(wbXML []byte, droppedRIDs map[string]bool) ([]byte, bool, error) {
	return stripWorkbookMacroSheetRefsWithDepth(wbXML, droppedRIDs, 0)
}

// stripWorkbookMacroSheetRefsWithDepth 按指定深度上限从xl/workbook.xml中剔除引用已剥离宏表rId的sheet元素
// 入参: wbXML 工作簿主XML原始字节, droppedRIDs 被剥离的宏表关系ID集合, maxDepth 最大嵌套深度上限（<0不限，0默认）
// 返回: []byte 清理后的工作簿XML字节, bool 是否发生修改, error XML扫描超限错误
func stripWorkbookMacroSheetRefsWithDepth(wbXML []byte, droppedRIDs map[string]bool, maxDepth int) ([]byte, bool, error) {
	wbXML = stripUTF8BOM(wbXML)
	if len(wbXML) == 0 || len(droppedRIDs) == 0 {
		return wbXML, false, nil
	}
	type removeSpan struct {
		start int
		end   int
	}
	var spans []removeSpan
	sc := newXMLScannerWithDepth(wbXML, maxDepth)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("sheet") {
			ridBytes, ok := sc.attrByLocal("id")
			if !ok {
				continue
			}
			rid := strings.TrimSpace(decodeXMLText(ridBytes))
			if !droppedRIDs[rid] {
				continue
			}
			start := sc.tagStart
			if sc.kind == xmlStart {
				sc.skipElement()
			}
			spans = append(spans, removeSpan{start: start, end: sc.pos})
		}
	}
	if sc.strictErr != nil {
		return nil, false, sc.strictErr
	}
	if len(spans) == 0 {
		return wbXML, false, nil
	}
	out := make([]byte, 0, len(wbXML))
	prev := 0
	for _, sp := range spans {
		if sp.start > prev {
			out = append(out, wbXML[prev:sp.start]...)
		}
		prev = sp.end
	}
	if prev < len(wbXML) {
		out = append(out, wbXML[prev:]...)
	}
	return out, true, nil
}

// opcStripMacroDefaults 清理默认内容类型映射中的宏类型注册，若仍有未覆写的同扩展名非宏部件则降级为通用二进制类型
// 入参: defaults 扩展名到默认MIME类型映射, hasUnoverriddenExt 检查指定扩展名是否仍被非宏无Override部件引用的回调
func opcStripMacroDefaults(defaults map[string]string, hasUnoverriddenExt func(ext string) bool) {
	for ext, ct := range defaults {
		if !isOPCMacroContentType(ct) {
			continue
		}
		if hasUnoverriddenExt != nil && hasUnoverriddenExt(ext) {
			defaults[ext] = "application/octet-stream"
		} else {
			delete(defaults, ext)
		}
	}
}

// filterMacroOPCRels 从关系切片中过滤移除全部VBA宏相关关系条目
// 入参: rels 原关系列表, sourcePart 源部件路径
// 返回: []opcRel 过滤后的关系列表
func filterMacroOPCRels(rels []opcRel, sourcePart string) []opcRel {
	if len(rels) == 0 {
		return rels
	}
	out := make([]opcRel, 0, len(rels))
	for _, r := range rels {
		if isOPCMacroRel(nil, sourcePart, r) {
			continue
		}
		out = append(out, r)
	}
	return out
}

// resolveVBAPartPathForMain 根据主文档部件路径计算对应的vbaProject.bin目标路径
// 入参: mainPartPath 主文档部件路径
// 返回: string VBA工程部件路径
func resolveVBAPartPathForMain(mainPartPath string) string {
	cleaned := cleanOPCPartPath(mainPartPath)
	dir := path.Dir(cleaned)
	if dir == "." || dir == "/" || dir == "" {
		return "vbaProject.bin"
	}
	return dir + "/vbaProject.bin"
}

// writeOptionalThumbnailAndVBA 向opcWriter按配置写入或剥离缩略图与VBA宏工程部件及关系
// 入参: ow 目标OPC写出器, mainPartPath 主文档部件路径, cfg 内部写出配置
func writeOptionalThumbnailAndVBA(ow *opcWriter, mainPartPath string, cfg writeConfig) {
	if ow == nil {
		return
	}
	if mainPartPath == "" {
		mainPartPath = findMainDocumentPartFromRootRels(ow.rootRels)
	}
	if cfg.hasThumbnail {
		keptRels := make([]opcRel, 0, len(ow.rootRels))
		for _, r := range ow.rootRels {
			if matchRelType(r.Type, relTypeThumbnail) {
				if !strings.EqualFold(r.TargetMode, "External") {
					ow.removePart(r.Target)
				}
				continue
			}
			keptRels = append(keptRels, r)
		}
		ow.rootRels = keptRels
		for _, cand := range opcThumbnailFallbackPaths() {
			ow.removePart(cand)
		}
		if len(cfg.thumbnailData) > 0 {
			ext, ct := normalizeImageExtAndCT(cfg.thumbnailData, cfg.thumbnailFormat)
			thumbPath := "docProps/thumbnail." + ext
			ow.setDefaultContentType(ext, ct)
			ow.addPart(thumbPath, "", cfg.thumbnailData)
			ow.addRootRel(nextAvailableRelID(ow.rootRels), relTypeThumbnail, thumbPath)
		}
	}
	if cfg.stripMacros {
		for i := len(ow.parts) - 1; i >= 0; i-- {
			if isOPCMacroPart(ow.parts[i].name) {
				ow.removePart(ow.parts[i].name)
			}
		}
		ow.rootRels = filterMacroOPCRels(ow.rootRels, "")
		for sp, rels := range ow.partRels {
			if isOPCMacroPart(sp) {
				delete(ow.partRels, sp)
				continue
			}
			filtered := filterMacroOPCRels(rels, sp)
			if len(filtered) == 0 {
				delete(ow.partRels, sp)
			} else {
				ow.partRels[sp] = filtered
			}
		}
		opcStripMacroDefaults(ow.defaults, func(ext string) bool {
			for _, pt := range ow.parts {
				if pt.contentType == "" && strings.TrimPrefix(path.Ext(strings.ToLower(pt.name)), ".") == ext {
					return true
				}
			}
			return false
		})
		return
	}
	if len(cfg.vbaProject) > 0 && mainPartPath != "" {
		vbaPath := resolveVBAPartPathForMain(mainPartPath)
		ow.addPart(vbaPath, ctVBAProject, cfg.vbaProject)
		relTarget := opcRelRelativePath(mainPartPath, vbaPath)
		cleanedMain := cleanOPCPartPath(mainPartPath)
		existing := ow.partRels[cleanedMain]
		found := false
		for i := range existing {
			if matchRelType(existing[i].Type, relTypeVBAProject) {
				existing[i].Target = relTarget
				existing[i].TargetMode = ""
				found = true
				break
			}
		}
		if !found {
			existing = append(existing, opcRel{
				ID:     nextAvailableRelID(existing),
				Type:   relTypeVBAProject,
				Target: relTarget,
			})
		}
		ow.partRels[cleanedMain] = existing
	}
}

// upgradeStrictRelType 将标准Transitional OOXML关系类型URI转换为ISO/IEC 29500 Strict关系类型URI
// 入参: relType 原始关系类型URI
// 返回: string 转换后的关系类型URI
func upgradeStrictRelType(relType string) string {
	if len(relType) > len(relPrefixTransitional) && strings.EqualFold(relType[:len(relPrefixTransitional)], relPrefixTransitional) {
		return relPrefixStrict + relType[len(relPrefixTransitional):]
	}
	return relType
}

// upgradeStrictRels 将关系列表中的全部Transitional关系类型URI升级为ISO/IEC 29500 Strict URI
// 入参: rels 关系列表
// 返回: []opcRel 更新后的关系列表, bool 是否发生修改
func upgradeStrictRels(rels []opcRel) ([]opcRel, bool) {
	changed := false
	for i := range rels {
		upgraded := upgradeStrictRelType(rels[i].Type)
		if upgraded != rels[i].Type {
			rels[i].Type = upgraded
			changed = true
		}
	}
	return rels, changed
}

// isOPCXMLPart 判断指定OPC部件是否属于需要执行Strict命名空间转换的XML部件
// 入参: partPath OPC部件路径, contentType 部件MIME内容类型
// 返回: bool 是否为待转换XML部件
func isOPCXMLPart(partPath, contentType string) bool {
	norm := normalizeOPCPartName(partPath)
	if norm == "" || norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") || isOPCSignaturePart(norm) {
		return false
	}
	if strings.HasSuffix(norm, ".xml") {
		return true
	}
	lowCT := strings.ToLower(strings.TrimSpace(contentType))
	return strings.HasSuffix(lowCT, "+xml") || lowCT == "application/xml" || lowCT == "text/xml"
}

// convertXMLPartToStrict 将单个XML部件开始标签中的标准Transitional命名空间与graphicData URI替换为Strict URI并为主文档根元素规范化conformance="strict"
// 入参: data 原始XML字节切片, isMainPart 是否为主文档部件
// 返回: []byte 转换后的XML字节切片, bool 是否发生变更
func convertXMLPartToStrict(data []byte, isMainPart bool) ([]byte, bool) {
	if len(data) == 0 {
		return data, false
	}
	type editSpan struct {
		start int
		end   int
		repl  string
	}
	type confAttrInfo struct {
		attrStart int
		nameStart int
		nameEnd   int
		valStart  int
		valEnd    int
		name      string
	}
	var edits []editSpan
	seenRoot := false
	n := len(data)
	for i := 0; i < n; {
		lt := bytes.IndexByte(data[i:], '<')
		if lt < 0 {
			break
		}
		i += lt
		if i+1 >= n {
			break
		}
		if data[i+1] == '!' {
			if i+4 <= n && bytes.Equal(data[i:i+4], []byte("<!--")) {
				end := bytes.Index(data[i+4:], []byte("-->"))
				if end < 0 {
					break
				}
				i += 4 + end + 3
				continue
			}
			if i+9 <= n && bytes.Equal(data[i:i+9], []byte("<![CDATA[")) {
				end := bytes.Index(data[i+9:], []byte("]]>"))
				if end < 0 {
					break
				}
				i += 9 + end + 3
				continue
			}
			after, ok := mceSkipDOCTYPE(data, i+2)
			if !ok {
				break
			}
			i = after
			continue
		}
		if data[i+1] == '?' {
			end := bytes.Index(data[i+2:], []byte("?>"))
			if end < 0 {
				break
			}
			i += 2 + end + 2
			continue
		}
		if data[i+1] == '/' {
			gt := bytes.IndexByte(data[i+2:], '>')
			if gt < 0 {
				break
			}
			i += 2 + gt + 1
			continue
		}
		p := i + 1
		nameStart := p
		for p < n && !isXMLSpace(data[p]) && data[p] != '>' && data[p] != '/' {
			p++
		}
		rawTagName := data[nameStart:p]
		localTag := string(xmlLocalNameBytes(rawTagName))
		isRoot := !seenRoot
		if len(rawTagName) > 0 {
			seenRoot = true
		}
		needConf := isMainPart && isRoot && (localTag == "document" || localTag == "workbook" || localTag == "presentation")
		var confAttrs []confAttrInfo
		rootPrefix := ""
		wmlPrefix := ""
		var usedPrefixes map[string]bool
		var nsByPrefix map[string]string
		if needConf {
			nsByPrefix = make(map[string]string)
			if localTag == "document" {
				if colon := bytes.IndexByte(rawTagName, ':'); colon > 0 {
					rootPrefix = string(rawTagName[:colon])
					wmlPrefix = rootPrefix
				}
				usedPrefixes = make(map[string]bool)
			}
		}
		insertPos := -1
		for p < n {
			wsStart := p
			for p < n && isXMLSpace(data[p]) {
				p++
			}
			if p >= n {
				break
			}
			if data[p] == '>' {
				insertPos = p
				p++
				break
			}
			if data[p] == '/' {
				insertPos = p
				p++
				for p < n && isXMLSpace(data[p]) {
					p++
				}
				if p < n && data[p] == '>' {
					p++
				}
				break
			}
			anStart := p
			for p < n && !isXMLSpace(data[p]) && data[p] != '=' && data[p] != '>' && data[p] != '/' {
				p++
			}
			anEnd := p
			for p < n && isXMLSpace(data[p]) {
				p++
			}
			if p < n && data[p] == '=' {
				p++
				for p < n && isXMLSpace(data[p]) {
					p++
				}
				if p < n && (data[p] == '"' || data[p] == '\'') {
					q := data[p]
					p++
					valStart := p
					qEnd := bytes.IndexByte(data[p:], q)
					if qEnd < 0 {
						p = n
						break
					}
					valEnd := valStart + qEnd
					p = valEnd + 1
					attrName := string(data[anStart:anEnd])
					if attrName == "xmlns" || strings.HasPrefix(attrName, "xmlns:") {
						decoded := decodeXMLText(data[valStart:valEnd])
						if strictURI, ok := strictNamespaceMap[decoded]; ok {
							edits = append(edits, editSpan{start: valStart, end: valEnd, repl: strictURI})
						}
						if nsByPrefix != nil && strings.HasPrefix(attrName, "xmlns:") {
							pfx := attrName[len("xmlns:"):]
							nsByPrefix[pfx] = decoded
							if usedPrefixes != nil {
								usedPrefixes[pfx] = true
								if wmlPrefix == "" && (decoded == "http://schemas.openxmlformats.org/wordprocessingml/2006/main" || decoded == "http://purl.oclc.org/ooxml/wordprocessingml/main") {
									wmlPrefix = pfx
								}
							}
						}
					} else if localTag == "graphicData" && attrName == "uri" {
						decoded := decodeXMLText(data[valStart:valEnd])
						if strictURI, ok := strictNamespaceMap[decoded]; ok {
							edits = append(edits, editSpan{start: valStart, end: valEnd, repl: strictURI})
						}
					} else if needConf && string(xmlLocalNameBytes(data[anStart:anEnd])) == "conformance" {
						confAttrs = append(confAttrs, confAttrInfo{
							attrStart: wsStart,
							nameStart: anStart,
							nameEnd:   anEnd,
							valStart:  valStart,
							valEnd:    valEnd,
							name:      attrName,
						})
					}
				}
			}
		}
		if needConf && insertPos >= 0 {
			isWMLNS := func(uri string) bool {
				return uri == "http://schemas.openxmlformats.org/wordprocessingml/2006/main" || uri == "http://purl.oclc.org/ooxml/wordprocessingml/main"
			}
			filteredConf := confAttrs[:0]
			for _, ca := range confAttrs {
				colon := strings.IndexByte(ca.name, ':')
				if colon < 0 {
					filteredConf = append(filteredConf, ca)
					continue
				}
				if localTag != "document" {
					continue
				}
				pfx := ca.name[:colon]
				if uri, ok := nsByPrefix[pfx]; ok {
					if isWMLNS(uri) {
						filteredConf = append(filteredConf, ca)
					}
				} else if rootPrefix != "" && pfx == rootPrefix {
					filteredConf = append(filteredConf, ca)
				}
			}
			confAttrs = filteredConf
			targetConfAttr := "conformance"
			extraDecl := ""
			if localTag == "document" {
				if wmlPrefix != "" {
					if uri, ok := nsByPrefix[wmlPrefix]; ok && !isWMLNS(uri) {
						wmlPrefix = ""
						pfxKeys := make([]string, 0, len(nsByPrefix))
						for pfx := range nsByPrefix {
							pfxKeys = append(pfxKeys, pfx)
						}
						sort.Strings(pfxKeys)
						for _, pfx := range pfxKeys {
							if isWMLNS(nsByPrefix[pfx]) {
								wmlPrefix = pfx
								break
							}
						}
					}
				}
				if wmlPrefix == "" {
					wmlPrefix = "w"
					for usedPrefixes[wmlPrefix] {
						wmlPrefix += "m"
					}
					extraDecl = ` xmlns:` + wmlPrefix + `="http://purl.oclc.org/ooxml/wordprocessingml/main"`
				}
				targetConfAttr = wmlPrefix + ":conformance"
			}
			keepIdx := -1
			for idx, ca := range confAttrs {
				if ca.name == targetConfAttr {
					keepIdx = idx
					break
				}
			}
			if keepIdx < 0 && len(confAttrs) > 0 {
				keepIdx = 0
			}
			if keepIdx >= 0 {
				for idx, ca := range confAttrs {
					if idx != keepIdx {
						edits = append(edits, editSpan{start: ca.attrStart, end: ca.valEnd + 1, repl: ""})
						continue
					}
					if ca.name != targetConfAttr {
						edits = append(edits, editSpan{start: ca.nameStart, end: ca.nameEnd, repl: targetConfAttr})
					}
					if decodeXMLText(data[ca.valStart:ca.valEnd]) != "strict" {
						edits = append(edits, editSpan{start: ca.valStart, end: ca.valEnd, repl: "strict"})
					}
				}
				if extraDecl != "" {
					edits = append(edits, editSpan{start: insertPos, end: insertPos, repl: extraDecl})
				}
			} else {
				edits = append(edits, editSpan{start: insertPos, end: insertPos, repl: extraDecl + ` ` + targetConfAttr + `="strict"`})
			}
		}
		i = p
	}
	if len(edits) == 0 {
		return data, false
	}
	if len(edits) > 1 {
		sort.Slice(edits, func(a, b int) bool {
			if edits[a].start != edits[b].start {
				return edits[a].start < edits[b].start
			}
			return edits[a].end < edits[b].end
		})
	}
	var out bytes.Buffer
	out.Grow(len(data) + len(edits)*16)
	last := 0
	for _, ed := range edits {
		if ed.start < last {
			continue
		}
		out.Write(data[last:ed.start])
		out.WriteString(ed.repl)
		last = ed.end
	}
	out.Write(data[last:])
	return out.Bytes(), true
}

// parseMIPLabelBool 解析MIP敏感度标签布尔字符串取值
// 入参: raw 原始文本取值
// 返回: bool 解析后的布尔值
func parseMIPLabelBool(raw string) bool {
	switch strings.ToLower(strings.TrimSpace(raw)) {
	case "1", "true", "yes":
		return true
	default:
		return false
	}
}

// parseSensitivityLabelsFromCustomProps 从docProps/custom.xml自定义属性列表中解析MSIP_Label_*敏感度标签
// 入参: custom 自定义属性列表
// 返回: []SensitivityLabel 解析后的敏感度标签列表
func parseSensitivityLabelsFromCustomProps(custom []DocumentCustomProperty) []SensitivityLabel {
	if len(custom) == 0 {
		return nil
	}
	const prefix = "msip_label_"
	var order []string
	byID := make(map[string]*SensitivityLabel)
	for _, prop := range custom {
		lowName := strings.ToLower(prop.Name)
		if !strings.HasPrefix(lowName, prefix) {
			continue
		}
		rest := prop.Name[len(prefix):]
		sep := strings.LastIndexByte(rest, '_')
		if sep <= 0 || sep >= len(rest)-1 {
			continue
		}
		id := strings.TrimSpace(rest[:sep])
		field := strings.ToLower(strings.TrimSpace(rest[sep+1:]))
		if id == "" || field == "" {
			continue
		}
		lbl := byID[id]
		if lbl == nil {
			lbl = &SensitivityLabel{ID: id}
			byID[id] = lbl
			order = append(order, id)
		}
		val := strings.TrimSpace(fmt.Sprint(prop.Value))
		if prop.Value == nil {
			val = ""
		}
		switch field {
		case "enabled":
			lbl.Enabled = parseMIPLabelBool(val)
		case "name":
			lbl.Name = val
		case "siteid":
			lbl.SiteID = val
		case "setdate":
			lbl.SetDate = val
		case "method":
			lbl.Method = val
		case "contentbits":
			if n, err := strconv.Atoi(val); err == nil {
				lbl.ContentBits = n
			}
		case "actionid":
			lbl.ActionID = val
		case "parent":
			lbl.ParentID = val
		case "parentname":
			lbl.ParentName = val
		case "removed":
			lbl.Removed = parseMIPLabelBool(val)
		case "justification":
			lbl.Justification = val
		}
	}
	if len(order) == 0 {
		return nil
	}
	out := make([]SensitivityLabel, 0, len(order))
	for _, id := range order {
		out = append(out, *byID[id])
	}
	return out
}

// parseSensitivityLabelsFromCustomXMLStrictWithDepth 按指定嵌套深度上限执行MCE预处理并从customXml部件解析clbl:labelList敏感度标签列表
// 入参: data customXml部件原始XML字节, maxDepth 最大嵌套深度上限（<0不限，0默认）
// 返回: []SensitivityLabel 解析后的敏感度标签列表, error MCE校验或嵌套深度超限错误
func parseSensitivityLabelsFromCustomXMLStrictWithDepth(data []byte, maxDepth int) ([]SensitivityLabel, error) {
	if len(data) == 0 {
		return nil, nil
	}
	var opts []mceOption
	if maxDepth != 0 {
		opts = append(opts, mceWithMaxDepth(maxDepth))
	}
	processed, err := preprocessMCEXML(data, opts...)
	if err != nil {
		return nil, err
	}
	sc := newXMLScannerWithDepth(processed, maxDepth)
	inLabelList := false
	var out []SensitivityLabel
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("labelList") {
				if sc.kind == xmlStart {
					inLabelList = true
				}
				continue
			}
			if inLabelList && sc.isLocal("label") {
				id := strings.TrimSpace(sc.attrValue("id"))
				if id == "" {
					continue
				}
				lbl := SensitivityLabel{
					ID:            id,
					Name:          sc.attrValue("name"),
					SiteID:        sc.attrValue("siteId"),
					Enabled:       parseMIPLabelBool(sc.attrValue("enabled")),
					SetDate:       sc.attrValue("setDate"),
					Method:        sc.attrValue("method"),
					ActionID:      sc.attrValue("actionId"),
					ParentID:      sc.attrValue("parentId"),
					ParentName:    sc.attrValue("parentName"),
					Removed:       parseMIPLabelBool(sc.attrValue("removed")),
					Justification: sc.attrValue("justification"),
				}
				if cb := strings.TrimSpace(sc.attrValue("contentBits")); cb != "" {
					if n, err := strconv.Atoi(cb); err == nil {
						lbl.ContentBits = n
					}
				}
				out = append(out, lbl)
			}
		case xmlEnd:
			if sc.isLocal("labelList") {
				inLabelList = false
			}
		}
	}
	if sc.strictErr != nil {
		return nil, sc.strictErr
	}
	return out, nil
}

// mergeSensitivityLabels 按ID顺序去重合并来自customXml与docProps/custom.xml的敏感度标签列表
// 入参: primary 主来源标签列表, secondary 次来源标签列表
// 返回: []SensitivityLabel 合并去重后的敏感度标签列表
func mergeSensitivityLabels(primary, secondary []SensitivityLabel) []SensitivityLabel {
	if len(primary) == 0 && len(secondary) == 0 {
		return nil
	}
	var order []string
	byID := make(map[string]*SensitivityLabel)
	mergeOne := func(lbl SensitivityLabel) {
		key := strings.ToLower(strings.TrimSpace(lbl.ID))
		if key == "" {
			return
		}
		cur := byID[key]
		if cur == nil {
			cp := lbl
			byID[key] = &cp
			order = append(order, key)
			return
		}
		if cur.Name == "" {
			cur.Name = lbl.Name
		}
		if cur.SiteID == "" {
			cur.SiteID = lbl.SiteID
		}
		if !cur.Enabled && lbl.Enabled {
			cur.Enabled = true
		}
		if cur.SetDate == "" {
			cur.SetDate = lbl.SetDate
		}
		if cur.Method == "" {
			cur.Method = lbl.Method
		}
		if cur.ContentBits == 0 && lbl.ContentBits != 0 {
			cur.ContentBits = lbl.ContentBits
		}
		if cur.ActionID == "" {
			cur.ActionID = lbl.ActionID
		}
		if cur.ParentID == "" {
			cur.ParentID = lbl.ParentID
		}
		if cur.ParentName == "" {
			cur.ParentName = lbl.ParentName
		}
		if !cur.Removed && lbl.Removed {
			cur.Removed = true
		}
		if cur.Justification == "" {
			cur.Justification = lbl.Justification
		}
	}
	for _, lbl := range primary {
		mergeOne(lbl)
	}
	for _, lbl := range secondary {
		mergeOne(lbl)
	}
	out := make([]SensitivityLabel, 0, len(order))
	for _, key := range order {
		out = append(out, *byID[key])
	}
	return out
}

// mergeSensitivityLabelsIntoCustomProps 将MIP敏感度标签序列化为MSIP_Label_*条目合并入自定义属性切片
// 入参: existing 已有自定义属性切片, labels 待写入的敏感度标签列表
// 返回: []DocumentCustomProperty 合并后的自定义属性切片
func mergeSensitivityLabelsIntoCustomProps(existing []DocumentCustomProperty, labels []SensitivityLabel) []DocumentCustomProperty {
	out := make([]DocumentCustomProperty, 0, len(existing)+len(labels)*6)
	for _, p := range existing {
		if strings.HasPrefix(strings.ToLower(p.Name), "msip_label_") {
			continue
		}
		out = append(out, p)
	}
	addProp := func(name, val string) {
		out = append(out, DocumentCustomProperty{
			Name:     name,
			Type:     "lpwstr",
			Value:    val,
			FormatID: customPropsDefaultFmtID,
		})
	}
	for _, lbl := range labels {
		id := strings.TrimSpace(lbl.ID)
		if id == "" {
			continue
		}
		pfx := "MSIP_Label_" + id + "_"
		if lbl.Enabled {
			addProp(pfx+"Enabled", "true")
		} else {
			addProp(pfx+"Enabled", "false")
		}
		if lbl.Name != "" {
			addProp(pfx+"Name", lbl.Name)
		}
		if lbl.SiteID != "" {
			addProp(pfx+"SiteId", lbl.SiteID)
		}
		if lbl.SetDate != "" {
			addProp(pfx+"SetDate", lbl.SetDate)
		}
		method := lbl.Method
		if method == "" {
			method = "Standard"
		}
		addProp(pfx+"Method", method)
		addProp(pfx+"ContentBits", strconv.Itoa(lbl.ContentBits))
		if lbl.ActionID != "" {
			addProp(pfx+"ActionId", lbl.ActionID)
		}
		if lbl.ParentID != "" {
			addProp(pfx+"Parent", lbl.ParentID)
		}
		if lbl.ParentName != "" {
			addProp(pfx+"ParentName", lbl.ParentName)
		}
		if lbl.Removed {
			addProp(pfx+"Removed", "true")
		}
		if lbl.Justification != "" {
			addProp(pfx+"Justification", lbl.Justification)
		}
	}
	return out
}

// buildSensitivityLabelCustomXML 生成标准Microsoft Purview MIP customXml clbl:labelList字节切片
// 入参: labels 待写入的敏感度标签列表
// 返回: []byte 序列化后的clbl:labelList XML字节切片
func buildSensitivityLabelCustomXML(labels []SensitivityLabel) []byte {
	buf := make([]byte, 0, 256+len(labels)*192)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<clbl:labelList xmlns:clbl="`...)
	buf = append(buf, nsMIPLabelMetadata...)
	buf = append(buf, `">`...)
	appendAttr := func(k, v string) {
		if v == "" {
			return
		}
		buf = append(buf, ' ')
		buf = append(buf, k...)
		buf = append(buf, `="`...)
		buf = appendXMLEscaped(buf, v)
		buf = append(buf, '"')
	}
	for _, lbl := range labels {
		id := strings.TrimSpace(lbl.ID)
		if id == "" {
			continue
		}
		buf = append(buf, `<clbl:label`...)
		appendAttr("id", id)
		if lbl.Enabled {
			appendAttr("enabled", "1")
		} else {
			appendAttr("enabled", "0")
		}
		method := lbl.Method
		if method == "" {
			method = "Standard"
		}
		appendAttr("method", method)
		appendAttr("siteId", lbl.SiteID)
		appendAttr("contentBits", strconv.Itoa(lbl.ContentBits))
		if lbl.Removed {
			appendAttr("removed", "1")
		} else {
			appendAttr("removed", "0")
		}
		appendAttr("name", lbl.Name)
		appendAttr("setDate", lbl.SetDate)
		appendAttr("actionId", lbl.ActionID)
		appendAttr("parentId", lbl.ParentID)
		appendAttr("parentName", lbl.ParentName)
		appendAttr("justification", lbl.Justification)
		buf = append(buf, `/>`...)
	}
	buf = append(buf, `</clbl:labelList>`...)
	return buf
}

// mergeCustomPropsWithLabels 合并已有自定义属性、显式配置的自定义属性与MIP敏感度标签且绝不互相覆写
// 入参: existing 已有docProps/custom.xml自定义属性切片, hasProps 是否显式传入DocumentProperties, propsCustom 显式传入的自定义属性切片, labels 待写入的MIP敏感度标签列表
// 返回: []DocumentCustomProperty 合并去重后的自定义属性切片
func mergeCustomPropsWithLabels(existing []DocumentCustomProperty, hasProps bool, propsCustom []DocumentCustomProperty, labels []SensitivityLabel) []DocumentCustomProperty {
	var base []DocumentCustomProperty
	if hasProps && propsCustom != nil {
		base = make([]DocumentCustomProperty, 0, len(propsCustom)+len(existing))
		hasUserMIP := false
		for _, p := range propsCustom {
			if strings.HasPrefix(strings.ToLower(p.Name), "msip_label_") {
				hasUserMIP = true
			}
			base = append(base, p)
		}
		if len(propsCustom) > 0 && !hasUserMIP && len(labels) == 0 {
			for _, p := range existing {
				if strings.HasPrefix(strings.ToLower(p.Name), "msip_label_") {
					base = append(base, p)
				}
			}
		}
	} else {
		base = append([]DocumentCustomProperty(nil), existing...)
	}
	if len(labels) > 0 {
		return mergeSensitivityLabelsIntoCustomProps(base, labels)
	}
	return base
}

// opcCorePropsPath 解析源OPC容器的核心属性部件路径（优先根关系目标，默认docProps/core.xml）
// 入参: srcPkg 源OPC容器包
// 返回: string 核心属性部件路径
func opcCorePropsPath(srcPkg *opcPackage) string {
	if srcPkg != nil {
		if rel, ok := srcPkg.firstRelByType("", relTypeCoreProps); ok && !strings.EqualFold(rel.TargetMode, "External") {
			if resolved := srcPkg.resolveTarget("", rel.Target); resolved != "" {
				return resolved
			}
		}
	}
	return "docProps/core.xml"
}

// opcAppPropsPath 解析源OPC容器的扩展属性部件路径（优先根关系目标，默认docProps/app.xml）
// 入参: srcPkg 源OPC容器包
// 返回: string 扩展属性部件路径
func opcAppPropsPath(srcPkg *opcPackage) string {
	if srcPkg != nil {
		if rel, ok := srcPkg.firstRelByType("", relTypeExtProps); ok && !strings.EqualFold(rel.TargetMode, "External") {
			if resolved := srcPkg.resolveTarget("", rel.Target); resolved != "" {
				return resolved
			}
		}
	}
	return "docProps/app.xml"
}

// opcCustomPropsPath 解析源OPC容器的自定义属性部件路径（优先根关系目标，默认docProps/custom.xml）
// 入参: srcPkg 源OPC容器包
// 返回: string 自定义属性部件路径
func opcCustomPropsPath(srcPkg *opcPackage) string {
	if srcPkg != nil {
		if rel, ok := srcPkg.firstRelByType("", relTypeCustomProps); ok && !strings.EqualFold(rel.TargetMode, "External") {
			if resolved := srcPkg.resolveTarget("", rel.Target); resolved != "" {
				return resolved
			}
		}
	}
	return "docProps/custom.xml"
}

// opcMergeCustomPropsFromPkgStrict 严格合并保留源包docProps/custom.xml中的MIP敏感度标签与自定义属性并传播读取或MCE校验错误
// 入参: srcPkg 源OPC容器包, hasProps 是否显式传入DocumentProperties, props 待写出的文档属性
// 返回: DocumentProperties 合并或清空后的文档属性, error 读取、MCE校验或超限错误
func opcMergeCustomPropsFromPkgStrict(srcPkg *opcPackage, hasProps bool, props DocumentProperties) (DocumentProperties, error) {
	if srcPkg == nil || !hasProps {
		return props, nil
	}
	if props.isZero() {
		props.Custom = nil
		return props, nil
	}
	var existing []DocumentCustomProperty
	customPath := opcCustomPropsPath(srcPkg)
	raw, err := srcPkg.readPart(customPath)
	if err == nil {
		if len(raw) > 0 {
			existing, err = parseCustomPropsXMLStrictWithDepth(raw, srcPkg.maxDepth)
			if err != nil {
				return DocumentProperties{}, err
			}
		}
	} else if !errors.Is(err, ErrPartNotFound) {
		return DocumentProperties{}, err
	} else if !strings.EqualFold(cleanOPCPartPath(customPath), "docProps/custom.xml") {
		raw2, err2 := srcPkg.readPart("docProps/custom.xml")
		if err2 == nil {
			if len(raw2) > 0 {
				existing, err2 = parseCustomPropsXMLStrictWithDepth(raw2, srcPkg.maxDepth)
				if err2 != nil {
					return DocumentProperties{}, err2
				}
			}
		} else if !errors.Is(err2, ErrPartNotFound) {
			return DocumentProperties{}, err2
		}
	}
	if len(existing) == 0 {
		return props, nil
	}
	props.Custom = mergeCustomPropsWithLabels(existing, true, props.Custom, nil)
	return props, nil
}

// opcThumbnailFallbackPaths 返回标准缩略图默认回退部件路径列表
// 返回: []string 默认缩略图路径列表
func opcThumbnailFallbackPaths() []string {
	return []string{
		"docProps/thumbnail.jpeg",
		"docProps/thumbnail.jpg",
		"docProps/thumbnail.png",
		"docProps/thumbnail.wmf",
		"docProps/thumbnail.emf",
		"docProps/thumbnail.gif",
		"docProps/thumbnail.bmp",
		"docProps/thumbnail.tiff",
		"docProps/thumbnail.tif",
	}
}

// opcCollectThumbnailParts 收集源OPC容器中经根关系或标准默认路径命中的全部缩略图部件规范路径
// 入参: pkg 源OPC容器包
// 返回: []string 去重后的缩略图部件规范路径列表
func opcCollectThumbnailParts(pkg *opcPackage) []string {
	if pkg == nil {
		return nil
	}
	seen := make(map[string]bool)
	var out []string
	addPath := func(p string) {
		np := normalizeOPCPartName(p)
		if np != "" && !seen[np] {
			seen[np] = true
			out = append(out, np)
		}
	}
	if rels, err := pkg.partRelsList(""); err == nil {
		for _, r := range rels {
			if matchRelType(r.Type, relTypeThumbnail) && !strings.EqualFold(r.TargetMode, "External") {
				if tgt := pkg.resolveTarget("", r.Target); tgt != "" {
					addPath(tgt)
				}
			}
		}
	}
	for _, cand := range opcThumbnailFallbackPaths() {
		if pkg.hasPart(cand) {
			addPath(cand)
		}
	}
	return out
}

// applySensitivityLabelsToOPCWriter 将MIP敏感度标签与自定义属性安全合并写入opcWriter并复用已有MIP customXml部件
// 入参: ow 目标OPC写出器, labels 敏感度标签列表
// 返回: error 读取已有部件失败错误
func applySensitivityLabelsToOPCWriter(ow *opcWriter, labels []SensitivityLabel) error {
	if ow == nil || len(labels) == 0 {
		return nil
	}
	partLimit := opcMaxPartBytes
	totalLimit := opcMaxTotalBytes
	if ow.hasSrcLimits {
		partLimit = ow.srcMaxPartBytes
		totalLimit = ow.srcMaxTotalBytes
	}
	totalTracker := &opcDecompTracker{
		limit:     totalLimit,
		errPrefix: "opc total decompressed size",
	}
	customPath := "docProps/custom.xml"
	keepCustomIdx := -1
	firstCustomIdx := -1
	for i, r := range ow.rootRels {
		if matchRelType(r.Type, relTypeCustomProps) {
			if firstCustomIdx < 0 {
				firstCustomIdx = i
			}
			if cleaned := resolveSafeInternalPropTarget(r.Target, r.TargetMode); cleaned != "" {
				customPath = cleaned
				keepCustomIdx = i
				break
			}
		}
	}
	var existingCustom []DocumentCustomProperty
	if !(ow.hasProps && ow.props.isZero()) {
		lookupNorm := normalizeOPCPartName(customPath)
		idx, ok := ow.partIndex[lookupNorm]
		if !ok && lookupNorm != "docprops/custom.xml" {
			idx, ok = ow.partIndex["docprops/custom.xml"]
			lookupNorm = "docprops/custom.xml"
		}
		if ok {
			pt := ow.parts[idx]
			var raw []byte
			if len(pt.data) > 0 {
				raw = pt.data
			} else if pt.hasFastRaw() {
				b, err := pt.rawZip.readEntryBytesBounded(pt.rawIdx, 0, lookupNorm, partLimit, totalTracker, nil, nil, nil, nil)
				if err != nil {
					return err
				}
				raw = b
			} else if pt.rawFile != nil {
				b, err := readOPCZipFileBounded(pt.rawFile, lookupNorm, partLimit, totalTracker, nil)
				if err != nil {
					return err
				}
				raw = b
			}
			if len(raw) > 0 {
				var perr error
				existingCustom, perr = parseCustomPropsXMLStrictWithDepth(raw, ow.srcMaxDepth)
				if perr != nil {
					return perr
				}
			}
		}
	}
	merged := mergeCustomPropsWithLabels(existingCustom, ow.hasProps, ow.props.Custom, labels)
	ow.props.Custom = merged
	ow.hasProps = true
	ow.addPart(customPath, ctCustomProps, buildCustomPropsXML(merged))
	targetRelIdx := keepCustomIdx
	if targetRelIdx < 0 {
		targetRelIdx = firstCustomIdx
	}
	if targetRelIdx < 0 {
		ow.addRootRel(nextAvailableRelID(ow.rootRels), relTypeCustomProps, customPath)
	} else {
		kept := ow.rootRels[:0]
		for i, r := range ow.rootRels {
			if matchRelType(r.Type, relTypeCustomProps) {
				if i != targetRelIdx {
					continue
				}
				r.Target = customPath
				r.TargetMode = ""
			}
			kept = append(kept, r)
		}
		ow.rootRels = kept
	}
	labelXML := buildSensitivityLabelCustomXML(labels)
	for _, pt := range ow.parts {
		if !isCustomXMLItemPath(pt.name) {
			continue
		}
		raw := pt.data
		if len(raw) == 0 && pt.hasFastRaw() {
			b, err := pt.rawZip.readEntryBytesBounded(pt.rawIdx, 0, normalizeOPCPartName(pt.name), partLimit, totalTracker, nil, nil, nil, nil)
			if err != nil {
				return err
			}
			raw = b
		} else if len(raw) == 0 && pt.rawFile != nil {
			b, err := readOPCZipFileBounded(pt.rawFile, normalizeOPCPartName(pt.name), partLimit, totalTracker, nil)
			if err != nil {
				return err
			}
			raw = b
		}
		parsedLabels, lerr := parseSensitivityLabelsFromCustomXMLStrictWithDepth(raw, ow.srcMaxDepth)
		if lerr != nil {
			return lerr
		}
		if len(parsedLabels) > 0 {
			ow.addPart(pt.name, ctXML, labelXML)
			return nil
		}
	}
	cp := CustomXMLPart{
		SchemaURIs: []string{nsMIPLabelMetadata},
		Data:       labelXML,
	}
	mainPart := findMainDocumentPartFromRootRels(ow.rootRels)
	itemPath, propsPath := allocCustomXMLPaths(cp, ow.hasPart)
	ow.addPart(itemPath, ctXML, cp.Data)
	ow.addPart(propsPath, ctCustomXMLProps, buildCustomXMLPropsWithDeterministic(cp.ItemID, cp.SchemaURIs, cp.Data, ow.deterministic))
	ow.addPartRel(itemPath, nextAvailableRelID(ow.partRels[itemPath]), relTypeCustomXMLProps, opcRelRelativePath(itemPath, propsPath))
	if mainPart != "" {
		ow.addPartRel(mainPart, nextAvailableRelID(ow.partRels[mainPart]), relTypeCustomXML, opcRelRelativePath(mainPart, itemPath))
	} else {
		ow.addRootRel(nextAvailableRelID(ow.rootRels), relTypeCustomXML, itemPath)
	}
	return nil
}

// applySensitivityLabelsCustomXMLToOPCPackage 将MIP敏感度标签clbl:labelList写入或复用已有customXml部件（绝不重复创建）
// 入参: pkg 目标独立OPC容器, labels 敏感度标签列表, mainPart 主文档部件路径, deterministic 是否启用确定性UUID生成
// 返回: error 读取或写入部件失败错误
func applySensitivityLabelsCustomXMLToOPCPackage(pkg *OPCPackage, labels []SensitivityLabel, mainPart string, deterministic bool) error {
	if pkg == nil || len(labels) == 0 {
		return nil
	}
	pkg.mu.Lock()
	defer pkg.mu.Unlock()
	return pkg.applySensitivityLabelsCustomXMLLocked(labels, mainPart, deterministic)
}

// emuToPt 将EMU单位转换为PostScript磅值
// 入参: emu EMU长度值
// 返回: float64 对应的磅值
func emuToPt(emu float64) float64 {
	return emu / emuPerPt
}

// ptToEMU 将PostScript磅值四舍五入转换为DrawingML整数EMU单位并对正负无穷与极大有限浮点执行饱和钳制、NaN归零
// 入参: pt 磅值长度
// 返回: int64 对应的整数EMU值
func ptToEMU(pt float64) int64 {
	if math.IsNaN(pt) || math.IsInf(pt, 0) {
		return 0
	}
	scaled := math.Round(pt * emuPerPt)
	if math.IsNaN(scaled) {
		return 0
	}
	const maxSafeInt64Float = 9223372036854774784.0
	if scaled >= maxSafeInt64Float {
		return math.MaxInt64
	}
	if scaled <= -maxSafeInt64Float {
		return math.MinInt64
	}
	return int64(scaled)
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

// parseFloatBytes 从字节切片快速解析有限浮点数并拒绝NaN与Inf
// 入参: b 浮点数字节切片
// 返回: float64 解析后的有限浮点数值, bool 是否解析成功
func parseFloatBytes(b []byte) (float64, bool) {
	b = bytes.TrimSpace(b)
	if len(b) == 0 {
		return 0, false
	}
	v, err := strconv.ParseFloat(string(b), 64)
	if err != nil || math.IsNaN(v) || math.IsInf(v, 0) {
		return 0, false
	}
	return v, true
}

// upsertOPCRel 按合法非空ID更新或追加OPC关系条目（ID为空或非合法NCName时自动分配唯一rIdN）
// 入参: rels 现有关系列表, rel 待插入或更新的关系条目
// 返回: []opcRel 更新后的关系列表
func upsertOPCRel(rels []opcRel, rel opcRel) []opcRel {
	rel.ID = strings.TrimSpace(rel.ID)
	if rel.ID == "" || !isValidXMLNCName(rel.ID) {
		rel.ID = nextAvailableRelID(rels)
	}
	for i := range rels {
		if rels[i].ID == rel.ID {
			rels[i] = rel
			return rels
		}
	}
	return append(rels, rel)
}

// parseRelsXMLBytesChecked 解析.rels XML原始字节为OPC关系条目列表并检查XML扫描超限错误
// 入参: data .rels文件原始XML字节切片
// 返回: []opcRel 解析后的关系列表, error XML扫描超限错误
func parseRelsXMLBytesChecked(data []byte) ([]opcRel, error) {
	return parseRelsXMLBytesCheckedWithDepth(data, 0)
}

// parseRelsXMLBytesCheckedWithDepth 按指定嵌套深度上限解析.rels XML原始字节为OPC关系条目列表
// 入参: data .rels文件原始XML字节切片, maxDepth 最大嵌套深度上限（<0不限，0默认）
// 返回: []opcRel 解析后的关系列表, error XML扫描超限错误
func parseRelsXMLBytesCheckedWithDepth(data []byte, maxDepth int) ([]opcRel, error) {
	if len(data) == 0 {
		return nil, nil
	}
	sc := newXMLScannerWithDepth(data, maxDepth)
	var out []opcRel
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("Relationship") {
			r := opcRel{
				ID:         strings.TrimSpace(sc.attrValue("Id")),
				Type:       sc.attrValue("Type"),
				Target:     sc.attrValue("Target"),
				TargetMode: sc.attrValue("TargetMode"),
			}
			if r.Type == "" || r.Target == "" {
				continue
			}
			out = upsertOPCRel(out, r)
		}
	}
	if sc.strictErr != nil {
		return nil, sc.strictErr
	}
	return out, nil
}

// checkOPCXMLWellFormed 使用池化严格XML扫描器校验字节流是否为语法合法XML文档
// 入参: data 待校验XML原始字节切片
// 返回: error 语法或空文档错误
func checkOPCXMLWellFormed(data []byte) error {
	trimmed := stripUTF8BOM(data)
	if len(bytes.TrimSpace(trimmed)) == 0 {
		return fmt.Errorf("%w: empty xml part", ErrUnsupportedFormat)
	}
	sc := acquireStrictXMLScannerWithDepth(trimmed, -1)
	defer releaseXMLScanner(sc)
	hasRoot := false
	for sc.next() {
		if sc.kind == xmlStart || sc.kind == xmlSelfClose {
			hasRoot = true
		}
	}
	if sc.strictErr != nil {
		return fmt.Errorf("%w: malformed xml: %v", ErrUnsupportedFormat, sc.strictErr)
	}
	if !hasRoot {
		return fmt.Errorf("%w: missing xml root element", ErrUnsupportedFormat)
	}
	return nil
}

// opcSourcePartFromRelsPath 从.rels关系部件路径按等长ASCII匹配安全反推对应源部件路径（包根关系返回空串）
// 入参: relsPath 关系部件路径
// 返回: string 源部件路径, bool 是否为合法关系部件路径
func opcSourcePartFromRelsPath(relsPath string) (string, bool) {
	cleaned := cleanOPCPartPath(relsPath)
	if len(cleaned) < 5 || !equalFoldASCII(cleaned[len(cleaned)-5:], ".rels") {
		return "", false
	}
	if equalFoldASCII(cleaned, "_rels/.rels") {
		return "", true
	}
	withoutSuffix := cleaned[:len(cleaned)-5]
	for i := len(withoutSuffix) - 7; i >= 0; i-- {
		if equalFoldASCII(withoutSuffix[i:i+7], "/_rels/") {
			namePart := withoutSuffix[i+7:]
			if namePart == "" || strings.IndexByte(namePart, '/') >= 0 {
				return "", false
			}
			src := cleanOPCPartPath(withoutSuffix[:i+1] + namePart)
			if src == "" {
				return "", false
			}
			return src, true
		}
	}
	if len(withoutSuffix) >= 6 && equalFoldASCII(withoutSuffix[:6], "_rels/") {
		namePart := withoutSuffix[6:]
		if namePart == "" || strings.IndexByte(namePart, '/') >= 0 {
			return "", false
		}
		src := cleanOPCPartPath(namePart)
		if src == "" {
			return "", false
		}
		return src, true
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

// deterministicOPCItemUUID 基于内容与Schema URI的SHA-256摘要生成确定性ECMA-376 ds:itemID
// 入参: data 自定义XML负载字节, schemaURIs 关联Schema URI列表
// 返回: string 确定性的大写花括号GUID
func deterministicOPCItemUUID(data []byte, schemaURIs []string) string {
	h := sha256.New()
	h.Write(data)
	for _, u := range schemaURIs {
		h.Write([]byte{0})
		h.Write([]byte(u))
	}
	sum := h.Sum(nil)
	var b [16]byte
	copy(b[:], sum[:16])
	b[6] = (b[6] & 0x0F) | 0x50
	b[8] = (b[8] & 0x3F) | 0x80
	return fmt.Sprintf("{%08X-%04X-%04X-%04X-%012X}",
		binary.BigEndian.Uint32(b[0:4]),
		binary.BigEndian.Uint16(b[4:6]),
		binary.BigEndian.Uint16(b[6:8]),
		binary.BigEndian.Uint16(b[8:10]),
		b[10:16],
	)
}

// parseCustomXMLPropsStrictWithDepth 按指定深度上限严格解析customXml/itemProps*.xml并传播MCE校验与深度错误
// 入参: data itemProps*.xml原始字节切片, maxDepth 最大嵌套深度上限（<0不限，0默认）
// 返回: string 数据存储项ID, []string 关联Schema URI列表, error MCE校验或超限错误
func parseCustomXMLPropsStrictWithDepth(data []byte, maxDepth int) (string, []string, error) {
	if len(data) == 0 {
		return "", nil, nil
	}
	var opts []mceOption
	if maxDepth != 0 {
		opts = append(opts, mceWithMaxDepth(maxDepth))
	}
	processed, err := preprocessMCEXML(data, opts...)
	if err != nil {
		return "", nil, err
	}
	sc := newXMLScannerWithDepth(processed, maxDepth)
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
	if sc.strictErr != nil {
		return "", nil, sc.strictErr
	}
	return itemID, uris, nil
}

// buildCustomXMLProps 生成标准customXml/itemProps*.xml字节切片
// 入参: itemID 数据存储项GUID, schemaURIs 关联Schema URI列表
// 返回: []byte 序列化后的itemProps XML字节切片
func buildCustomXMLProps(itemID string, schemaURIs []string) []byte {
	return buildCustomXMLPropsWithDeterministic(itemID, schemaURIs, nil, false)
}

// buildCustomXMLPropsWithDeterministic 按随机或确定性SHA-256策略生成标准customXml/itemProps*.xml字节切片
// 入参: itemID 数据存储项GUID, schemaURIs 关联Schema URI列表, data 自定义XML内容字节, deterministic 是否启用确定性UUID
// 返回: []byte 序列化后的itemProps XML字节切片
func buildCustomXMLPropsWithDeterministic(itemID string, schemaURIs []string, data []byte, deterministic bool) []byte {
	id := strings.TrimSpace(itemID)
	if id == "" {
		if deterministic {
			id = deterministicOPCItemUUID(data, schemaURIs)
		} else {
			id = generateOPCItemUUID()
		}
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

// findMainDocumentPartFromRootRels 从根关系列表中查找主办公文档或独立幻灯片(.sldx/.sldm)部件路径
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
	for _, r := range rootRels {
		if matchRelType(r.Type, relTypeSlide) && !strings.EqualFold(r.TargetMode, "External") {
			if cleaned := cleanOPCPartPath(r.Target); cleaned != "" {
				return cleaned
			}
		}
	}
	return ""
}

// findMainPartFromOPCRels 从导出OPCRelationship列表中查找主办公文档或独立幻灯片部件路径
// 入参: rootRels 包级根关系列表
// 返回: string 主文档部件路径，未找到返回空串
func findMainPartFromOPCRels(rootRels []OPCRelationship) string {
	for _, r := range rootRels {
		if matchRelType(r.Type, relTypeOfficeDocument) && !strings.EqualFold(r.TargetMode, "External") {
			if cleaned := cleanOPCPartPath(r.Target); cleaned != "" {
				return cleaned
			}
		}
	}
	for _, r := range rootRels {
		if matchRelType(r.Type, relTypeSlide) && !strings.EqualFold(r.TargetMode, "External") {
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

// c14nDepthLimit 计算C14N节点树解析与遍历的生效深度上限（<0返回0表示不限，0返回默认上限）
// 入参: maxDepth 容器深度配置值
// 返回: int 生效深度上限（0表示不限）
func c14nDepthLimit(maxDepth int) int {
	if maxDepth < 0 {
		return 0
	}
	if maxDepth > 0 {
		return maxDepth
	}
	return c14nMaxDepth
}

// parseC14NTree 使用严格模式零反射xmlScanner解析XML字节为用于C14N规范化的完整节点树，校验XML语法规范、标签栈精确匹配与节点数安全上限
// 入参: data XML原始字节切片
// 返回: *c14nNode 根元素节点, error 解析、语法校验或超限错误
func parseC14NTree(data []byte) (*c14nNode, error) {
	return parseC14NTreeWithLimits(data, 0, 0)
}

// parseC14NTreeWithDepth 按指定深度上限使用严格模式零反射xmlScanner解析XML字节为用于C14N规范化的完整节点树（<0表示不限，0采用默认上限）
// 入参: data XML原始字节切片, maxDepth 最大嵌套深度上限
// 返回: *c14nNode 根元素节点, error 解析、语法校验或超限错误
func parseC14NTreeWithDepth(data []byte, maxDepth int) (*c14nNode, error) {
	return parseC14NTreeWithLimits(data, maxDepth, 0)
}

// parseC14NTreeWithLimits 按指定深度与节点数上限使用严格模式零反射xmlScanner解析XML字节为用于C14N规范化的完整节点树（负值不限，0采用默认值）
// 入参: data XML原始字节切片, maxDepth 最大嵌套深度上限, maxNodesLimit 最大节点数上限（<0不限，0在maxDepth<0时亦不限否则采用默认上限）
// 返回: *c14nNode 根元素节点, error 解析、语法校验或超限错误
func parseC14NTreeWithLimits(data []byte, maxDepth, maxNodesLimit int) (*c14nNode, error) {
	effDepth := c14nDepthLimit(maxDepth)
	sc := newStrictXMLScannerWithDepth(data, maxDepth)
	sc.emitComments = true
	sc.emitPI = true
	var root *c14nNode
	var prolog []*c14nNode
	var stack []*c14nNode
	nodeCount := 0
	maxNodes := c14nMaxNodes
	if maxNodesLimit < 0 || (maxNodesLimit == 0 && maxDepth < 0) {
		maxNodes = 0
	} else if maxNodesLimit > 0 {
		maxNodes = maxNodesLimit
	}
	chargeNodes := func(n int) error {
		nodeCount += n
		if maxNodes > 0 && nodeCount > maxNodes {
			return fmt.Errorf("%w: xml node count exceeds limit %d", ErrLimitExceeded, maxNodes)
		}
		return nil
	}
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if len(stack) == 0 && root != nil {
				return nil, fmt.Errorf("%w: multiple xml root elements", ErrUnsupportedFormat)
			}
			if effDepth > 0 && len(stack)+1 > effDepth {
				return nil, fmt.Errorf("%w: xml nesting depth exceeds limit %d", ErrUnsupportedFormat, effDepth)
			}
			if err := chargeNodes(1 + len(sc.attrs)); err != nil {
				return nil, err
			}
			node := &c14nNode{
				rawName:  string(sc.rawName),
				prefix:   string(xmlPrefixBytes(sc.rawName)),
				local:    string(sc.local),
				nsURI:    sc.namespaceURI(),
				maxDepth: maxDepth,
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
			if len(stack) == 0 || stack[len(stack)-1].rawName != string(sc.rawName) {
				return nil, fmt.Errorf("%w: mismatched xml end tag %q", ErrUnsupportedFormat, string(sc.rawName))
			}
			stack = stack[:len(stack)-1]
		case xmlText:
			if len(stack) > 0 {
				if err := chargeNodes(1); err != nil {
					return nil, err
				}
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
			if err := chargeNodes(1); err != nil {
				return nil, err
			}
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
			if err := chargeNodes(1); err != nil {
				return nil, err
			}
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
	if sc.strictErr != nil {
		if errors.Is(sc.strictErr, ErrLimitExceeded) {
			return nil, sc.strictErr
		}
		return nil, fmt.Errorf("%w: %v", ErrUnsupportedFormat, sc.strictErr)
	}
	if len(stack) != 0 {
		return nil, fmt.Errorf("%w: unclosed xml element %q", ErrUnsupportedFormat, stack[len(stack)-1].rawName)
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

// extendC14NContext 将当前祖先元素的命名空间声明与xml:*属性按需合入不可变继承上下文供后代子集使用
// 入参: parent 外层祖先继承上下文, node 当前被省略的祖先元素节点
// 返回: *c14nContext 更新后的祖先继承上下文
func extendC14NContext(parent *c14nContext, node *c14nNode) *c14nContext {
	if node == nil {
		if parent != nil {
			return parent
		}
		return &c14nContext{}
	}
	hasNSChange := false
	var parentNS map[string]string
	if parent != nil {
		parentNS = parent.ns
	}
	for _, ns := range node.nsDecls {
		if ns.prefix == "xml" && ns.uri == xmlNSURI {
			continue
		}
		if cur, ok := parentNS[ns.prefix]; !ok || cur != ns.uri {
			hasNSChange = true
			break
		}
	}
	hasXMLAttr := false
	hasXMLBase := false
	for _, a := range node.attrs {
		if a.nsURI != xmlNSURI && a.prefix != "xml" {
			continue
		}
		if a.local == "base" {
			hasXMLBase = true
		} else {
			hasXMLAttr = true
		}
	}
	if !hasNSChange && !hasXMLAttr && !hasXMLBase {
		if parent != nil {
			return parent
		}
		return &c14nContext{}
	}
	ctx := &c14nContext{}
	if hasNSChange {
		if parent != nil {
			ctx.ns = cloneNSMap(parent.ns)
		} else {
			ctx.ns = make(map[string]string, len(node.nsDecls)+4)
		}
		for _, ns := range node.nsDecls {
			if ns.prefix == "xml" && ns.uri == xmlNSURI {
				continue
			}
			ctx.ns[ns.prefix] = ns.uri
		}
	} else if parent != nil {
		ctx.ns = parent.ns
	}
	if parent != nil {
		if hasXMLAttr {
			if len(parent.xmlAttrs) > 0 {
				ctx.xmlAttrs = append([]c14nAttr(nil), parent.xmlAttrs...)
			}
		} else {
			ctx.xmlAttrs = parent.xmlAttrs
		}
		if hasXMLBase {
			if len(parent.xmlBases) > 0 {
				ctx.xmlBases = append([]string(nil), parent.xmlBases...)
			}
		} else {
			ctx.xmlBases = parent.xmlBases
		}
	}
	if hasXMLAttr || hasXMLBase {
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

// findC14NDirectChildByNSLocal 按命名空间URI与本地名查找直接子元素节点并返回其继承上下文
// 入参: parent 父C14N节点, nsURI 目标命名空间URI, local 目标本地名
// 返回: *c14nNode 命中的直接子节点, *c14nContext 继承上下文
func findC14NDirectChildByNSLocal(parent *c14nNode, nsURI, local string) (*c14nNode, *c14nContext) {
	if parent == nil || parent.isText || parent.isComment || parent.isPI {
		return nil, nil
	}
	ctx := extendC14NContext(nil, parent)
	for _, ch := range parent.children {
		if ch != nil && !ch.isText && !ch.isComment && !ch.isPI && ch.local == local && ch.nsURI == nsURI {
			return ch, ctx
		}
	}
	return nil, nil
}

// findDuplicateC14NID 扫描C14N树中除嵌套Signature外全部元素的Id/ID/id属性并返回首个重复ID值
// 入参: root 根节点
// 返回: string 首个重复出现的非空ID值，无重复返回空串
func findDuplicateC14NID(root *c14nNode) string {
	if root == nil {
		return ""
	}
	dLim := c14nDepthLimit(root.maxDepth)
	seen := make(map[string]bool)
	var dup string
	var walk func(cur *c14nNode, isRoot bool, depth int)
	walk = func(cur *c14nNode, isRoot bool, depth int) {
		if cur == nil || dup != "" || (dLim > 0 && depth > dLim) || cur.isText || cur.isComment || cur.isPI {
			return
		}
		if !isRoot && cur.local == "Signature" {
			return
		}
		for _, a := range cur.attrs {
			if (a.local == "Id" || a.local == "ID" || a.local == "id") && a.value != "" {
				if seen[a.value] {
					dup = a.value
					return
				}
				seen[a.value] = true
			}
		}
		for _, ch := range cur.children {
			walk(ch, false, depth+1)
			if dup != "" {
				return
			}
		}
	}
	walk(root, true, 1)
	return dup
}

// findC14NNodeByIDUnique 在C14N树中按Id/ID/id属性唯一查找元素节点，完整遍历检测重复ID并严格对齐Manifest收集规则不跨进嵌套Signature、KeyInfo、SignedInfo与外层Manifest子树
// 入参: node 当前节点, inherited 祖先继承上下文, id 目标元素ID
// 返回: *c14nNode 命中的唯一元素节点, *c14nContext 祖先继承上下文, bool 是否检测到重复ID冲突
func findC14NNodeByIDUnique(node *c14nNode, inherited *c14nContext, id string) (*c14nNode, *c14nContext, bool) {
	if node == nil {
		return nil, nil, false
	}
	dLim := c14nDepthLimit(node.maxDepth)
	var foundNode *c14nNode
	var foundCtx *c14nContext
	matchCount := 0
	var walk func(cur *c14nNode, inh *c14nContext, depth int)
	walk = func(cur *c14nNode, inh *c14nContext, depth int) {
		if cur == nil || matchCount > 1 || (dLim > 0 && depth > dLim) || cur.isText || cur.isComment || cur.isPI {
			return
		}
		if inh != nil && cur.local == "Signature" {
			return
		}
		for _, a := range cur.attrs {
			if (a.local == "Id" || a.local == "ID" || a.local == "id") && a.value == id {
				matchCount++
				if matchCount == 1 {
					foundNode = cur
					foundCtx = cloneC14NContext(inh)
				} else {
					return
				}
			}
		}
		if inh != nil && (cur.local == "KeyInfo" || cur.local == "Manifest" || cur.local == "SignedInfo") {
			return
		}
		nextCtx := extendC14NContext(inh, cur)
		for _, ch := range cur.children {
			walk(ch, nextCtx, depth+1)
			if matchCount > 1 {
				return
			}
		}
	}
	walk(node, inherited, 1)
	if matchCount > 1 {
		return nil, nil, true
	}
	return foundNode, foundCtx, false
}

// c14nSubtreeHasLocal 判断C14N节点子树（不含自身与嵌套Signature）中是否包含指定本地名元素
// 入参: root 起始节点, locals 目标本地名集合
// 返回: bool 是否包含任意目标元素
func c14nSubtreeHasLocal(root *c14nNode, locals ...string) bool {
	if root == nil || len(locals) == 0 {
		return false
	}
	dLim := c14nDepthLimit(root.maxDepth)
	match := func(name string) bool {
		for _, l := range locals {
			if name == l {
				return true
			}
		}
		return false
	}
	var walk func(cur *c14nNode, isRoot bool, depth int) bool
	walk = func(cur *c14nNode, isRoot bool, depth int) bool {
		if cur == nil || (dLim > 0 && depth > dLim) || cur.isText || cur.isComment || cur.isPI {
			return false
		}
		if !isRoot {
			if cur.local == "Signature" {
				return false
			}
			if match(cur.local) {
				return true
			}
		}
		for _, ch := range cur.children {
			if walk(ch, false, depth+1) {
				return true
			}
		}
		return false
	}
	return walk(root, true, 1)
}

// c14nHasNestedManifest 判断C14N节点子树中是否存在嵌套Manifest元素（跳过嵌套Signature）
// 入参: root 起始节点
// 返回: bool 是否存在嵌套Manifest
func c14nHasNestedManifest(root *c14nNode) bool {
	if root == nil {
		return false
	}
	dLim := c14nDepthLimit(root.maxDepth)
	var walk func(cur *c14nNode, isRoot, inManifest bool, depth int) bool
	walk = func(cur *c14nNode, isRoot, inManifest bool, depth int) bool {
		if cur == nil || (dLim > 0 && depth > dLim) || cur.isText || cur.isComment || cur.isPI {
			return false
		}
		if !isRoot && cur.local == "Signature" {
			return false
		}
		if cur.local == "Manifest" {
			if inManifest {
				return true
			}
			inManifest = true
		}
		for _, ch := range cur.children {
			if walk(ch, false, inManifest, depth+1) {
				return true
			}
		}
		return false
	}
	return walk(root, true, false, 1)
}

// findC14NFirstDescendantByLocal 在C14N树中按本地名查找首个元素节点及其祖先继承上下文（跳过嵌套Signature并随深度配置联动）
// 入参: node 当前节点, inherited 祖先继承上下文, local 目标元素本地名
// 返回: *c14nNode 命中的元素节点, *c14nContext 祖先继承上下文
func findC14NFirstDescendantByLocal(node *c14nNode, inherited *c14nContext, local string) (*c14nNode, *c14nContext) {
	if node == nil {
		return nil, nil
	}
	dLim := c14nDepthLimit(node.maxDepth)
	var walk func(cur *c14nNode, inh *c14nContext, depth int) (*c14nNode, *c14nContext)
	walk = func(cur *c14nNode, inh *c14nContext, depth int) (*c14nNode, *c14nContext) {
		if cur == nil || (dLim > 0 && depth > dLim) || cur.isText || cur.isComment || cur.isPI {
			return nil, nil
		}
		if inh != nil && cur.local == "Signature" {
			return nil, nil
		}
		if cur.local == local {
			return cur, cloneC14NContext(inh)
		}
		nextCtx := extendC14NContext(inh, cur)
		for _, ch := range cur.children {
			if found, ins := walk(ch, nextCtx, depth+1); found != nil {
				return found, ins
			}
		}
		return nil, nil
	}
	return walk(node, inherited, 1)
}

// findC14NFirstDescendantByNSLocal 在C14N树中按命名空间URI与本地名查找首个元素节点及其祖先继承上下文（跳过嵌套Signature、SignedInfo与KeyInfo子树）
// 入参: node 当前节点, inherited 祖先继承上下文, nsURI 目标命名空间URI, local 目标元素本地名
// 返回: *c14nNode 命中的元素节点, *c14nContext 祖先继承上下文
func findC14NFirstDescendantByNSLocal(node *c14nNode, inherited *c14nContext, nsURI, local string) (*c14nNode, *c14nContext) {
	if node == nil {
		return nil, nil
	}
	dLim := c14nDepthLimit(node.maxDepth)
	var walk func(cur *c14nNode, inh *c14nContext, depth int) (*c14nNode, *c14nContext)
	walk = func(cur *c14nNode, inh *c14nContext, depth int) (*c14nNode, *c14nContext) {
		if cur == nil || (dLim > 0 && depth > dLim) || cur.isText || cur.isComment || cur.isPI {
			return nil, nil
		}
		if depth > 1 && (cur.local == "Signature" || cur.local == "SignedInfo" || cur.local == "KeyInfo") {
			return nil, nil
		}
		if cur.local == local && cur.nsURI == nsURI {
			return cur, cloneC14NContext(inh)
		}
		nextCtx := extendC14NContext(inh, cur)
		for _, ch := range cur.children {
			if found, ins := walk(ch, nextCtx, depth+1); found != nil {
				return found, ins
			}
		}
		return nil, nil
	}
	return walk(node, inherited, 1)
}

// nodeContainsC14NTarget 判断ancestor节点子树内是否包含目标节点指针（跳过嵌套Signature并随深度配置联动）
// 入参: ancestor 祖先节点, target 目标节点指针
// 返回: bool 是否包含目标节点
func nodeContainsC14NTarget(ancestor, target *c14nNode) bool {
	if ancestor == nil || target == nil {
		return false
	}
	dLim := c14nDepthLimit(ancestor.maxDepth)
	var walk func(cur *c14nNode, depth int) bool
	walk = func(cur *c14nNode, depth int) bool {
		if cur == nil || (dLim > 0 && depth > dLim) || cur.isText || cur.isComment || cur.isPI {
			return false
		}
		if cur == target {
			return true
		}
		for _, ch := range cur.children {
			if ch == nil || ch.isText || ch.isComment || ch.isPI {
				continue
			}
			if ch.local == "Signature" && ch != target {
				continue
			}
			if walk(ch, depth+1) {
				return true
			}
		}
		return false
	}
	return walk(ancestor, 1)
}

// extractC14NTimestampSpec 从XAdES时间戳节点中提取C14N算法、InclusiveNamespaces前缀列表及Base64令牌列表
// 入参: tsNode 时间戳C14N节点
// 返回: []string EncapsulatedTimeStamp Base64令牌列表, string C14N算法URI, []string Exclusive C14N前缀列表
func extractC14NTimestampSpec(tsNode *c14nNode) ([]string, string, []string) {
	if tsNode == nil {
		return nil, "", nil
	}
	var tokens []string
	var c14nAlg string
	var incPrefixes []string
	for _, ch := range tsNode.children {
		if ch == nil || ch.isText || ch.isComment || ch.isPI {
			continue
		}
		switch ch.local {
		case "CanonicalizationMethod":
			if c14nAlg == "" {
				for _, a := range ch.attrs {
					if a.local == "Algorithm" {
						c14nAlg = a.value
						break
					}
				}
			}
			for _, sub := range ch.children {
				if sub != nil && !sub.isText && !sub.isComment && !sub.isPI && sub.local == "InclusiveNamespaces" {
					for _, a := range sub.attrs {
						if a.local == "PrefixList" && a.value != "" {
							incPrefixes = strings.Fields(a.value)
							break
						}
					}
				}
			}
		case "EncapsulatedTimeStamp":
			if val := c14nNodeText(ch); val != "" {
				tokens = append(tokens, val)
			}
		}
	}
	return tokens, c14nAlg, incPrefixes
}

// extractXAdESDigestRefs 从CompleteCertificateRefs或CompleteRevocationRefs子树中提取全部摘要算法与值列表
// 入参: container 引用容器节点, digestContainerLocal 摘要父元素本地名（CertDigest或DigestAlgAndValue）
// 返回: []xadesCertDigestRef 提取出的摘要引用列表
func extractXAdESDigestRefs(container *c14nNode, digestContainerLocal string) []xadesCertDigestRef {
	if container == nil {
		return nil
	}
	dLim := c14nDepthLimit(container.maxDepth)
	var refs []xadesCertDigestRef
	var walk func(cur *c14nNode, depth int)
	walk = func(cur *c14nNode, depth int) {
		if cur == nil || (dLim > 0 && depth > dLim) || cur.isText || cur.isComment || cur.isPI || cur.local == "Signature" {
			return
		}
		if cur.local == digestContainerLocal {
			var ref xadesCertDigestRef
			for _, ch := range cur.children {
				if ch == nil || ch.isText || ch.isComment || ch.isPI {
					continue
				}
				if ch.local == "DigestMethod" {
					for _, a := range ch.attrs {
						if a.local == "Algorithm" {
							ref.digestMethod = a.value
							break
						}
					}
				} else if ch.local == "DigestValue" {
					ref.digestValue = c14nNodeText(ch)
				}
			}
			refs = append(refs, ref)
			return
		}
		for _, ch := range cur.children {
			walk(ch, depth+1)
		}
	}
	walk(container, 1)
	return refs
}

// validateXAdESDERCRL 校验XAdES内嵌CRL字节是否为结构完整的ASN.1 DER编码X.509吊销列表
// 入参: der 原始DER字节切片
// 返回: bool 是否为合法DER编码X.509 CRL
func validateXAdESDERCRL(der []byte) bool {
	if len(der) == 0 {
		return false
	}
	var raw asn1.RawValue
	rest, err := asn1.Unmarshal(der, &raw)
	if err != nil || len(rest) != 0 || raw.Class != asn1.ClassUniversal || raw.Tag != asn1.TagSequence {
		return false
	}
	_, err = x509.ParseRevocationList(der)
	return err == nil
}

// validateXAdESDEROCSP 校验XAdES内嵌OCSP响应字节是否为符合RFC 6960结构的ASN.1 DER编码OCSPResponse
// 入参: der 原始DER字节切片
// 返回: bool 是否为合法DER编码OCSPResponse
func validateXAdESDEROCSP(der []byte) bool {
	if len(der) == 0 {
		return false
	}
	var outer asn1.RawValue
	rest, err := asn1.Unmarshal(der, &outer)
	if err != nil || len(rest) != 0 || outer.Class != asn1.ClassUniversal || outer.Tag != asn1.TagSequence {
		return false
	}
	var status asn1.Enumerated
	inner, err := asn1.Unmarshal(outer.Bytes, &status)
	if err != nil || status != 0 || len(inner) == 0 {
		return false
	}
	var respBytesWrap asn1.RawValue
	innerRest, err := asn1.Unmarshal(inner, &respBytesWrap)
	if err != nil || len(innerRest) != 0 || respBytesWrap.Class != asn1.ClassContextSpecific || respBytesWrap.Tag != 0 || !respBytesWrap.IsCompound {
		return false
	}
	var rbSeq asn1.RawValue
	rbWrapRest, err := asn1.Unmarshal(respBytesWrap.Bytes, &rbSeq)
	if err != nil || len(rbWrapRest) != 0 || rbSeq.Class != asn1.ClassUniversal || rbSeq.Tag != asn1.TagSequence {
		return false
	}
	var respType asn1.ObjectIdentifier
	rbRest, err := asn1.Unmarshal(rbSeq.Bytes, &respType)
	if err != nil || len(respType) == 0 {
		return false
	}
	var respOctet []byte
	rbRest, err = asn1.Unmarshal(rbRest, &respOctet)
	if err != nil || len(rbRest) != 0 || len(respOctet) == 0 {
		return false
	}
	if respType.Equal(oidOCSPBasicResponse) {
		var basicSeq asn1.RawValue
		bRest, berr := asn1.Unmarshal(respOctet, &basicSeq)
		if berr != nil || len(bRest) != 0 || basicSeq.Class != asn1.ClassUniversal || basicSeq.Tag != asn1.TagSequence {
			return false
		}
		var tbsRaw asn1.RawValue
		cur, berr := asn1.Unmarshal(basicSeq.Bytes, &tbsRaw)
		if berr != nil || tbsRaw.Class != asn1.ClassUniversal || tbsRaw.Tag != asn1.TagSequence {
			return false
		}
		var sigAlgRaw asn1.RawValue
		cur, berr = asn1.Unmarshal(cur, &sigAlgRaw)
		if berr != nil || sigAlgRaw.Class != asn1.ClassUniversal || sigAlgRaw.Tag != asn1.TagSequence {
			return false
		}
		var sigBits asn1.BitString
		cur, berr = asn1.Unmarshal(cur, &sigBits)
		if berr != nil || len(sigBits.Bytes) == 0 {
			return false
		}
		if len(cur) > 0 {
			var certsWrap asn1.RawValue
			cRest, cerr := asn1.Unmarshal(cur, &certsWrap)
			if cerr != nil || len(cRest) != 0 || certsWrap.Class != asn1.ClassContextSpecific || certsWrap.Tag != 0 || !certsWrap.IsCompound {
				return false
			}
			var certsSeq asn1.RawValue
			csRest, cerr := asn1.Unmarshal(certsWrap.Bytes, &certsSeq)
			if cerr != nil || len(csRest) != 0 || certsSeq.Class != asn1.ClassUniversal || certsSeq.Tag != asn1.TagSequence {
				return false
			}
			cItems := certsSeq.Bytes
			for len(cItems) > 0 {
				var certRaw asn1.RawValue
				cItems, cerr = asn1.Unmarshal(cItems, &certRaw)
				if cerr != nil || certRaw.Class != asn1.ClassUniversal || certRaw.Tag != asn1.TagSequence {
					return false
				}
				if _, cerr = x509.ParseCertificate(certRaw.FullBytes); cerr != nil {
					return false
				}
			}
		}
		return true
	}
	var genericVal asn1.RawValue
	gRest, gerr := asn1.Unmarshal(respOctet, &genericVal)
	return gerr == nil && len(gRest) == 0
}

// verifyXAdESDigestRefsWellFormed 校验XAdES证书或吊销引用列表非空且每条摘要算法与摘要字节长度合法
// 入参: refs 摘要引用列表
// 返回: bool 全部引用是否格式与算法合法
func verifyXAdESDigestRefsWellFormed(refs []xadesCertDigestRef) bool {
	if len(refs) == 0 {
		return false
	}
	for _, ref := range refs {
		_, hashNew, _, ok := xmlDSigHashAlgorithm(ref.digestMethod)
		if !ok {
			return false
		}
		want, err := decodeBase64Flexible(ref.digestValue)
		if err != nil || len(want) == 0 || len(want) != hashNew().Size() {
			return false
		}
	}
	return true
}

// verifyXAdESDigestRefsAgainstValuesCached 携带上下文与按(hashAlg,valueIdx)懒构建的摘要缓存校验XAdES引用摘要，消除O(M*N)重复哈希
// 入参: ctx 取消上下文, refs 摘要引用列表, cache 候选值摘要缓存
// 返回: bool 全部引用是否非空且逐条匹配成功, error 上下文取消错误
func verifyXAdESDigestRefsAgainstValuesCached(ctx context.Context, refs []xadesCertDigestRef, cache *xadesValueDigestCache) (bool, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return false, err
		}
	}
	if len(refs) == 0 || cache == nil || len(cache.values) == 0 {
		return false, nil
	}
	for _, ref := range refs {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return false, err
			}
		}
		hashID, hashNew, _, ok := xmlDSigHashAlgorithm(ref.digestMethod)
		if !ok {
			return false, nil
		}
		want, err := decodeBase64Flexible(ref.digestValue)
		if err != nil || len(want) == 0 {
			return false, nil
		}
		digests, buckets, cerr := cache.ensure(ctx, hashID, hashNew)
		if cerr != nil {
			return false, cerr
		}
		matched := false
		if idxs := buckets[string(want)]; len(idxs) > 0 {
			for _, idx := range idxs {
				if idx >= 0 && idx < len(digests) && subtle.ConstantTimeCompare(digests[idx], want) == 1 {
					matched = true
					break
				}
			}
		}
		if !matched {
			return false, nil
		}
	}
	return true, nil
}

// cloneC14NNodeSkippingSignature 深拷贝C14N节点树并移除目标嵌入式Signature子树以实现Enveloped Signature转换
// 入参: n 源节点, skipSig 需精确剔除的当前签名节点指针（nil时剔除全部XML-DSig Signature节点）
// 返回: *c14nNode 剥离Signature后的新节点树
func cloneC14NNodeSkippingSignature(n, skipSig *c14nNode) *c14nNode {
	if n == nil {
		return nil
	}
	dLim := c14nDepthLimit(n.maxDepth)
	var walk func(cur *c14nNode, depth int) *c14nNode
	walk = func(cur *c14nNode, depth int) *c14nNode {
		if cur == nil {
			return nil
		}
		if !cur.isText && !cur.isComment && !cur.isPI && dLim > 0 && depth > dLim {
			return nil
		}
		if skipSig != nil && cur == skipSig {
			return nil
		}
		if !cur.isText && !cur.isComment && !cur.isPI && cur.local == "Signature" && (skipSig == nil && (cur.nsURI == "" || cur.nsURI == xmlDSigNS)) {
			return nil
		}
		cp := &c14nNode{
			isText:    cur.isText,
			isComment: cur.isComment,
			isPI:      cur.isPI,
			rawName:   cur.rawName,
			prefix:    cur.prefix,
			local:     cur.local,
			nsURI:     cur.nsURI,
			text:      cur.text,
			maxDepth:  cur.maxDepth,
		}
		if len(cur.attrs) > 0 {
			cp.attrs = append([]c14nAttr(nil), cur.attrs...)
		}
		if len(cur.nsDecls) > 0 {
			cp.nsDecls = append([]c14nNS(nil), cur.nsDecls...)
		}
		if len(cur.prolog) > 0 {
			cp.prolog = make([]*c14nNode, 0, len(cur.prolog))
			for _, pn := range cur.prolog {
				if cpn := walk(pn, depth+1); cpn != nil {
					cp.prolog = append(cp.prolog, cpn)
				}
			}
		}
		if len(cur.epilog) > 0 {
			cp.epilog = make([]*c14nNode, 0, len(cur.epilog))
			for _, en := range cur.epilog {
				if cen := walk(en, depth+1); cen != nil {
					cp.epilog = append(cp.epilog, cen)
				}
			}
		}
		if len(cur.children) > 0 {
			cp.children = make([]*c14nNode, 0, len(cur.children))
			for _, ch := range cur.children {
				if cch := walk(ch, depth+1); cch != nil {
					cp.children = append(cp.children, cch)
				}
			}
		}
		return cp
	}
	return walk(n, 1)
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

// canonicalizeC14NNode 对目标节点子树执行W3C C14N 1.0/1.1或Exclusive C14N规范化序列化（限深且命名空间映射按需拷贝）
// 入参: root 目标子树根节点, inherited 祖先继承上下文, spec 规范化模式配置, inclusivePrefixes Exclusive模式强制保留的前缀列表
// 返回: []byte 规范化后的UTF-8 XML字节切片
func canonicalizeC14NNode(root *c14nNode, inherited *c14nContext, spec c14nSpec, inclusivePrefixes []string) []byte {
	if root == nil {
		return nil
	}
	var incSet map[string]bool
	if len(inclusivePrefixes) > 0 {
		incSet = make(map[string]bool, len(inclusivePrefixes))
		for _, p := range inclusivePrefixes {
			if p == "#default" {
				incSet[""] = true
			} else if p != "" {
				incSet[p] = true
			}
		}
	}
	var inheritedNS map[string]string
	if inherited != nil {
		inheritedNS = inherited.ns
	}
	buf := make([]byte, 0, 1024)
	dLim := c14nDepthLimit(root.maxDepth)
	var walk func(n *c14nNode, inScope map[string]string, rendered map[string]string, isSubRoot bool, depth int)
	walk = func(n *c14nNode, inScope map[string]string, rendered map[string]string, isSubRoot bool, depth int) {
		if n == nil {
			return
		}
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
		if dLim > 0 && depth > dLim {
			return
		}
		curScope := inScope
		scopeCloned := false
		for _, d := range n.nsDecls {
			if d.prefix == "xml" && d.uri == xmlNSURI {
				continue
			}
			if prev, ok := curScope[d.prefix]; !ok || prev != d.uri {
				if !scopeCloned {
					curScope = cloneNSMap(inScope)
					scopeCloned = true
				}
				curScope[d.prefix] = d.uri
			}
		}
		curRendered := rendered
		renderedCloned := false
		setRendered := func(prefix, uri string) {
			if !renderedCloned {
				curRendered = cloneNSMap(rendered)
				renderedCloned = true
			}
			curRendered[prefix] = uri
		}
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
							setRendered("", "")
						}
					} else if !hasPrev || prev != uri {
						toEmit = append(toEmit, c14nNS{prefix: "", uri: uri})
						setRendered("", uri)
					}
				} else if uri != "" && (!hasPrev || prev != uri) {
					toEmit = append(toEmit, c14nNS{prefix: p, uri: uri})
					setRendered(p, uri)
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
						setRendered(p, uri)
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
							setRendered(d.prefix, "")
						}
					} else if !hasPrev || prev != d.uri {
						toEmit = append(toEmit, c14nNS{prefix: d.prefix, uri: d.uri})
						setRendered(d.prefix, d.uri)
					}
				}
			}
		}
		if len(toEmit) > 1 {
			sort.Slice(toEmit, func(i, j int) bool {
				if toEmit[i].prefix == "" {
					return toEmit[j].prefix != ""
				}
				if toEmit[j].prefix == "" {
					return false
				}
				return toEmit[i].prefix < toEmit[j].prefix
			})
		}
		var attrs []c14nAttr
		if len(n.attrs) > 0 {
			attrs = make([]c14nAttr, len(n.attrs))
			copy(attrs, n.attrs)
		}
		if isSubRoot && !spec.exclusive && inherited != nil {
			attrs = applyC14NInheritedXMLAttrs(attrs, inherited, spec.v11)
		}
		if len(attrs) > 1 {
			sort.Slice(attrs, func(i, j int) bool {
				if attrs[i].nsURI != attrs[j].nsURI {
					return attrs[i].nsURI < attrs[j].nsURI
				}
				return attrs[i].local < attrs[j].local
			})
		}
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
			walk(ch, curScope, curRendered, false, depth+1)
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
	walk(root, inheritedNS, nil, true, 1)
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
	return canonicalizeC14NBytesWithLimits(data, spec, inclusivePrefixes, 0, 0)
}

// canonicalizeC14NBytesWithLimits 携带深度与节点限额对完整XML文档执行W3C C14N规范化
// 入参: data XML原始字节切片, spec 规范化模式配置, inclusivePrefixes Exclusive模式强制保留的前缀列表, maxDepth 最大嵌套深度, maxNodes 最大节点数
// 返回: []byte 规范化后的XML字节切片, error 解析错误
func canonicalizeC14NBytesWithLimits(data []byte, spec c14nSpec, inclusivePrefixes []string, maxDepth, maxNodes int) ([]byte, error) {
	root, err := parseC14NTreeWithLimits(data, maxDepth, maxNodes)
	if err != nil {
		return nil, err
	}
	return canonicalizeC14NNode(root, nil, spec, inclusivePrefixes), nil
}

// applyOPCRelationshipTransformChecked 按ECMA-376 Part 2第13.2.4.24节使用严格XML解析器校验并执行关系白名单过滤
// 入参: relsData 原始.rels字节切片, sourceIDs 待保留关系ID集合, sourceTypes 待保留关系类型集合
// 返回: []byte 规范化后的关系XML字节切片, error XML语法非法、命名空间/层级非法、重复属性或重复Id错误
func applyOPCRelationshipTransformChecked(relsData []byte, sourceIDs, sourceTypes map[string]bool) ([]byte, error) {
	return applyOPCRelationshipTransformCheckedWithLimit(relsData, sourceIDs, sourceTypes, 0)
}

// applyOPCRelationshipTransformCheckedWithLimit 按指定节点上限执行ECMA-376关系白名单过滤与规范化（<0不限，0采用默认上限）
// 入参: relsData 原始.rels字节切片, sourceIDs 待保留关系ID集合, sourceTypes 待保留关系类型集合, maxNodesLimit 最大节点数上限
// 返回: []byte 规范化后的关系XML字节切片, error XML语法非法、命名空间/层级非法、重复属性或超限错误
func applyOPCRelationshipTransformCheckedWithLimit(relsData []byte, sourceIDs, sourceTypes map[string]bool, maxNodesLimit int) ([]byte, error) {
	const relsNS = "http://schemas.openxmlformats.org/package/2006/relationships"
	trimmed := bytes.TrimPrefix(relsData, []byte{0xEF, 0xBB, 0xBF})
	if len(bytes.TrimSpace(trimmed)) == 0 {
		return nil, fmt.Errorf("%w: empty relationships xml", ErrUnsupportedFormat)
	}
	maxNodes := c14nMaxNodes
	if maxNodesLimit < 0 {
		maxNodes = 0
	} else if maxNodesLimit > 0 {
		maxNodes = maxNodesLimit
	}
	sc := acquireStrictXMLScannerWithDepth(trimmed, -1)
	defer releaseXMLScanner(sc)
	var kept []opcRel
	seenIDs := make(map[string]bool)
	hasRoot := false
	rootClosed := false
	depth := 0
	nodeCount := 0
	type attrKey struct {
		space string
		local string
	}
	checkNoDupExpandedAttrs := func() error {
		if len(sc.attrs) <= 1 {
			return nil
		}
		var keys [xmlStrictAttrLinearLimit]attrKey
		var seen map[attrKey]struct{}
		if len(sc.attrs) > xmlStrictAttrLinearLimit {
			seen = make(map[attrKey]struct{}, len(sc.attrs))
		}
		n := 0
		for _, a := range sc.attrs {
			pfx := xmlPrefixBytes(a.name)
			loc := string(xmlLocalNameBytes(a.name))
			space := ""
			if len(pfx) == 5 && string(pfx) == "xmlns" {
				space = "xmlns"
			} else if len(pfx) > 0 {
				space = sc.resolvePrefixBytes(pfx)
				if space == "" {
					return fmt.Errorf("%w: unbound xml attribute prefix %q", ErrUnsupportedFormat, string(pfx))
				}
			}
			k := attrKey{space: space, local: loc}
			if seen != nil {
				if _, dup := seen[k]; dup {
					return fmt.Errorf("%w: duplicate xml attribute %q", ErrUnsupportedFormat, loc)
				}
				seen[k] = struct{}{}
			} else {
				for j := 0; j < n; j++ {
					if keys[j] == k {
						return fmt.Errorf("%w: duplicate xml attribute %q", ErrUnsupportedFormat, loc)
					}
				}
				keys[n] = k
				n++
			}
		}
		return nil
	}
	for sc.next() {
		if sc.strictSeenDoctype {
			return nil, fmt.Errorf("%w: unexpected xml directive in relationships", ErrUnsupportedFormat)
		}
		switch sc.kind {
		case xmlText:
			for _, b := range sc.text {
				if !isXMLSpace(b) {
					return nil, fmt.Errorf("%w: unexpected text content in relationships xml", ErrUnsupportedFormat)
				}
			}
		case xmlStart, xmlSelfClose:
			nodeCount++
			if maxNodes > 0 && nodeCount > maxNodes {
				return nil, fmt.Errorf("%w: relationships xml node count exceeds limit", ErrLimitExceeded)
			}
			if err := checkNoDupExpandedAttrs(); err != nil {
				return nil, err
			}
			ns := sc.namespaceURI()
			local := string(sc.local)
			switch depth {
			case 0:
				if rootClosed || hasRoot {
					return nil, fmt.Errorf("%w: multiple root elements in relationships xml", ErrUnsupportedFormat)
				}
				if local != "Relationships" || ns != relsNS {
					return nil, fmt.Errorf("%w: invalid relationships root element {%s}%s", ErrUnsupportedFormat, ns, local)
				}
				hasRoot = true
				if sc.kind == xmlSelfClose {
					rootClosed = true
				} else {
					depth = 1
				}
			case 1:
				if local != "Relationship" || ns != relsNS {
					return nil, fmt.Errorf("%w: invalid relationship child element {%s}%s", ErrUnsupportedFormat, ns, local)
				}
				var r opcRel
				hasID := false
				hasType := false
				hasTarget := false
				for _, a := range sc.attrs {
					pfx := xmlPrefixBytes(a.name)
					aloc := string(xmlLocalNameBytes(a.name))
					if (len(pfx) == 5 && string(pfx) == "xmlns") || (len(pfx) == 0 && aloc == "xmlns") {
						continue
					}
					if len(pfx) > 0 {
						aspace := sc.resolvePrefixBytes(pfx)
						return nil, fmt.Errorf("%w: unexpected namespaced attribute {%s}%s on Relationship", ErrUnsupportedFormat, aspace, aloc)
					}
					val := decodeXMLText(a.value)
					switch aloc {
					case "Id":
						hasID = true
						r.ID = val
					case "Type":
						hasType = true
						r.Type = val
					case "Target":
						hasTarget = true
						r.Target = val
					case "TargetMode":
						r.TargetMode = val
					default:
						return nil, fmt.Errorf("%w: unexpected attribute %q on Relationship", ErrUnsupportedFormat, aloc)
					}
				}
				if !hasID || r.ID == "" || !hasType || r.Type == "" || !hasTarget {
					return nil, fmt.Errorf("%w: Relationship missing required attributes", ErrUnsupportedFormat)
				}
				if seenIDs[r.ID] {
					return nil, fmt.Errorf("%w: duplicate Relationship Id %q", ErrUnsupportedFormat, r.ID)
				}
				seenIDs[r.ID] = true
				if r.TargetMode == "" {
					r.TargetMode = "Internal"
				} else if r.TargetMode != "Internal" && r.TargetMode != "External" {
					return nil, fmt.Errorf("%w: invalid Relationship TargetMode %q", ErrUnsupportedFormat, r.TargetMode)
				}
				if sourceIDs[r.ID] || sourceTypes[r.Type] {
					kept = append(kept, r)
				}
				if sc.kind == xmlStart {
					depth = 2
				}
			default:
				return nil, fmt.Errorf("%w: unexpected nested element %q inside Relationship", ErrUnsupportedFormat, local)
			}
		case xmlEnd:
			if depth <= 0 {
				return nil, fmt.Errorf("%w: unexpected end element in relationships xml", ErrUnsupportedFormat)
			}
			depth--
			if depth == 0 {
				rootClosed = true
			}
		}
	}
	if sc.strictErr != nil {
		return nil, fmt.Errorf("%w: malformed relationships xml: %v", ErrUnsupportedFormat, sc.strictErr)
	}
	if sc.strictSeenDoctype {
		return nil, fmt.Errorf("%w: unexpected xml directive in relationships", ErrUnsupportedFormat)
	}
	if !hasRoot || !rootClosed || depth != 0 {
		return nil, fmt.Errorf("%w: incomplete relationships xml", ErrUnsupportedFormat)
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
	return buf, nil
}

// parseSignatureTimePtr 解析XML-DSig或XAdES签名时间戳文本为UTC时间指针
// 入参: raw 原始时间字符串
// 返回: *time.Time 解析成功的UTC时间指针，空串或格式无效返回nil
func parseSignatureTimePtr(raw string) *time.Time {
	s := strings.TrimSpace(raw)
	if s == "" {
		return nil
	}
	for _, layout := range []string{time.RFC3339Nano, time.RFC3339, "2006-01-02T15:04:05Z", "2006-01-02T15:04:05"} {
		if t, err := time.Parse(layout, s); err == nil {
			u := t.UTC()
			return &u
		}
	}
	return nil
}

// xmlDSigHashAlgorithm 按W3C/RFC权威完整算法URI解析XML-DSig摘要算法为crypto.Hash、哈希构造器与显示名称
// 入参: algURI XML-DSig DigestMethod算法URI
// 返回: crypto.Hash 哈希标识, hash.Hash构造器, string 规范算法名, bool 是否受支持
func xmlDSigHashAlgorithm(algURI string) (crypto.Hash, func() hash.Hash, string, bool) {
	switch strings.TrimSpace(algURI) {
	case "http://www.w3.org/2000/09/xmldsig#sha1":
		return crypto.SHA1, sha1.New, "SHA-1", true
	case "http://www.w3.org/2001/04/xmlenc#sha256":
		return crypto.SHA256, sha256.New, "SHA-256", true
	case "http://www.w3.org/2001/04/xmldsig-more#sha384":
		return crypto.SHA384, sha512.New384, "SHA-384", true
	case "http://www.w3.org/2001/04/xmlenc#sha512":
		return crypto.SHA512, sha512.New, "SHA-512", true
	default:
		return 0, nil, algURI, false
	}
}

// xmlDSigSignatureAlgorithm 按W3C/RFC权威完整算法URI解析XML-DSig签名算法为算法族、哈希算法与规范名称
// 入参: algURI XML-DSig SignatureMethod算法URI
// 返回: string 算法族(rsa/rsa-pss/ecdsa), crypto.Hash 哈希标识, hash.Hash构造器, string 规范算法名, bool 是否受支持
func xmlDSigSignatureAlgorithm(algURI string) (string, crypto.Hash, func() hash.Hash, string, bool) {
	switch strings.TrimSpace(algURI) {
	case "http://www.w3.org/2000/09/xmldsig#rsa-sha1":
		return "rsa", crypto.SHA1, sha1.New, "RSA-SHA1", true
	case "http://www.w3.org/2001/04/xmldsig-more#rsa-sha256":
		return "rsa", crypto.SHA256, sha256.New, "RSA-SHA256", true
	case "http://www.w3.org/2001/04/xmldsig-more#rsa-sha384":
		return "rsa", crypto.SHA384, sha512.New384, "RSA-SHA384", true
	case "http://www.w3.org/2001/04/xmldsig-more#rsa-sha512":
		return "rsa", crypto.SHA512, sha512.New, "RSA-SHA512", true
	case "http://www.w3.org/2007/05/xmldsig-more#sha1-rsa-mgf1":
		return "rsa-pss", crypto.SHA1, sha1.New, "RSA-PSS-SHA1", true
	case "http://www.w3.org/2007/05/xmldsig-more#sha256-rsa-mgf1":
		return "rsa-pss", crypto.SHA256, sha256.New, "RSA-PSS-SHA256", true
	case "http://www.w3.org/2007/05/xmldsig-more#sha384-rsa-mgf1":
		return "rsa-pss", crypto.SHA384, sha512.New384, "RSA-PSS-SHA384", true
	case "http://www.w3.org/2007/05/xmldsig-more#sha512-rsa-mgf1":
		return "rsa-pss", crypto.SHA512, sha512.New, "RSA-PSS-SHA512", true
	case "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha1":
		return "ecdsa", crypto.SHA1, sha1.New, "ECDSA-SHA1", true
	case "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha256":
		return "ecdsa", crypto.SHA256, sha256.New, "ECDSA-SHA256", true
	case "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha384":
		return "ecdsa", crypto.SHA384, sha512.New384, "ECDSA-SHA384", true
	case "http://www.w3.org/2001/04/xmldsig-more#ecdsa-sha512":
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

// parseXMLDSigReference 从处于<Reference>起始标签的扫描器解析URI、是否存在URI标志、转换链、摘要算法与摘要值
// 入参: sc XML扫描器
// 返回: xmlDSigReference 解析后的引用描述
func parseXMLDSigReference(sc *xmlScanner) xmlDSigReference {
	uriVal, hasURI := sc.attrString("URI")
	ref := xmlDSigReference{uri: uriVal, hasURI: hasURI}
	if sc.kind != xmlStart {
		return ref
	}
	depth := 1
	inTransforms := false
	for depth > 0 && sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			isDSig := sc.namespaceURI() == xmlDSigNS
			if depth == 1 && isDSig && sc.isLocal("Transforms") {
				if sc.kind == xmlStart {
					inTransforms = true
					depth++
				}
				continue
			}
			if depth == 2 && inTransforms && isDSig && sc.isLocal("Transform") {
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
			if depth == 1 && isDSig && sc.isLocal("DigestMethod") {
				ref.digestMethod = sc.attrValue("Algorithm")
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				continue
			}
			if depth == 1 && isDSig && sc.isLocal("DigestValue") {
				if sc.kind == xmlStart {
					ref.digestValue = strings.TrimSpace(sc.readElementText())
				}
				continue
			}
			if sc.kind == xmlStart {
				depth++
			}
		case xmlEnd:
			if depth == 2 && inTransforms && sc.namespaceURI() == xmlDSigNS && sc.isLocal("Transforms") {
				inTransforms = false
			}
			depth--
		}
	}
	return ref
}

// xmlDSigRefHasTransform 判断XML-DSig Reference的转换链中是否包含指定算法URI
// 入参: ref 引用描述, algURI 目标转换算法URI
// 返回: bool 是否包含该转换算法
func xmlDSigRefHasTransform(ref xmlDSigReference, algURI string) bool {
	for _, tr := range ref.transforms {
		if strings.EqualFold(strings.TrimSpace(tr.algorithm), algURI) {
			return true
		}
	}
	return false
}

// extractOPCSignedPartURI 从XML-DSig Reference URI提取规范化OPC部件路径与声明的ContentType查询参数
// 入参: rawURI Reference URI属性值
// 返回: string 规范化OPC部件路径, string 声明的ContentType值, bool URI中是否携带ContentType参数
func extractOPCSignedPartURI(rawURI string) (string, string, bool) {
	u := strings.TrimSpace(rawURI)
	if u == "" || strings.HasPrefix(u, "#") {
		return "", "", false
	}
	if h := strings.IndexByte(u, '#'); h >= 0 {
		u = u[:h]
	}
	if u == "" {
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
	if isOPCEscapingPath(u) {
		return "", "", false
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
	dLim := c14nDepthLimit(n.maxDepth)
	var sb strings.Builder
	var walk func(cur *c14nNode, depth int)
	walk = func(cur *c14nNode, depth int) {
		if cur == nil {
			return
		}
		if cur.isText {
			sb.WriteString(cur.text)
			return
		}
		if dLim > 0 && depth > dLim {
			return
		}
		for _, ch := range cur.children {
			walk(ch, depth+1)
		}
	}
	walk(n, 1)
	return strings.TrimSpace(sb.String())
}

// extractSignedObjectMetadata 仅从已通过SignedInfo摘要覆盖的目标节点子树提取签名时间、注释、用途、SignatureLine与SigningCertificate(V2)绑定信息
// 入参: node 受SignedInfo引用覆盖的目标C14N节点, info 目标数字签名信息结构指针, commitmentDesc XAdES承诺描述指针, commitmentID XAdES承诺标识指针, certDigests 受保护SigningCertificate(V2)摘要引用输出切片指针, hasSignCertNode 是否声明SigningCertificate(V2)节点输出指针
func extractSignedObjectMetadata(node *c14nNode, info *DigitalSignatureInfo, commitmentDesc, commitmentID *string, certDigests *[]xadesCertDigestRef, hasSignCertNode *bool) {
	if node == nil || info == nil {
		return
	}
	dLim := c14nDepthLimit(node.maxDepth)
	var walk func(cur *c14nNode, isRoot, inSigTime, inSigInfoV1, inCommit, inSignCert bool, depth int)
	walk = func(cur *c14nNode, isRoot, inSigTime, inSigInfoV1, inCommit, inSignCert bool, depth int) {
		if cur == nil || (dLim > 0 && depth > dLim) || cur.isText || cur.isComment || cur.isPI {
			return
		}
		if !isRoot && (cur.local == "Signature" || cur.local == "SignedInfo" || cur.local == "KeyInfo") {
			return
		}
		switch cur.local {
		case "SignatureTime":
			inSigTime = true
		case "SigningTime":
			if info.SignedAt == "" {
				if val := c14nNodeText(cur); val != "" {
					info.SignedAt = val
				}
			}
			return
		case "Value":
			if inSigTime && info.SignedAt == "" {
				if val := c14nNodeText(cur); val != "" {
					info.SignedAt = val
				}
			}
			return
		case "SignatureInfoV1":
			inSigInfoV1 = true
		case "SetupID":
			if inSigInfoV1 && info.SetupID == "" {
				if val := c14nNodeText(cur); val != "" {
					info.SetupID = val
				}
			}
			return
		case "SignatureImage":
			if inSigInfoV1 && len(info.SignatureImage) == 0 {
				if val := c14nNodeText(cur); val != "" {
					if raw, err := decodeBase64Flexible(val); err == nil && len(raw) > 0 {
						info.SignatureImage = raw
					}
				}
			}
			return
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
		case "SigningCertificate", "SigningCertificateV2":
			inSignCert = true
			if hasSignCertNode != nil {
				*hasSignCertNode = true
			}
		case "CertDigest":
			if inSignCert && certDigests != nil {
				var ref xadesCertDigestRef
				for _, ch := range cur.children {
					if ch == nil || ch.isText || ch.isComment || ch.isPI {
						continue
					}
					if ch.local == "DigestMethod" {
						for _, a := range ch.attrs {
							if a.local == "Algorithm" {
								ref.digestMethod = a.value
								break
							}
						}
					} else if ch.local == "DigestValue" {
						ref.digestValue = c14nNodeText(ch)
					}
				}
				*certDigests = append(*certDigests, ref)
			}
			return
		}
		for _, ch := range cur.children {
			walk(ch, false, inSigTime, inSigInfoV1, inCommit, inSignCert, depth+1)
		}
	}
	walk(node, true, false, false, false, false, 1)
}

// verifyXAdESSigningCertDigests 校验受签名保护的XAdES SigningCertificate(V2)全部摘要条目与签名者证书及证书链精确绑定
// 入参: certDigests 提取出的证书摘要引用列表, hasSignCertNode 是否声明了SigningCertificate(V2)节点, leafCert 签名者叶证书, chain 候选证书链
// 返回: error 摘要缺失、算法不支持或摘要不匹配错误
func verifyXAdESSigningCertDigests(certDigests []xadesCertDigestRef, hasSignCertNode bool, leafCert *x509.Certificate, chain []*x509.Certificate) error {
	if len(certDigests) == 0 {
		if hasSignCertNode {
			return fmt.Errorf("missing SigningCertificate digest binding")
		}
		return nil
	}
	if leafCert == nil {
		return fmt.Errorf("missing signer certificate for SigningCertificate binding")
	}
	for idx, item := range certDigests {
		_, hashNew, _, ok := xmlDSigHashAlgorithm(item.digestMethod)
		if !ok {
			return fmt.Errorf("unsupported SigningCertificate digest algorithm %q", item.digestMethod)
		}
		want, err := decodeBase64Flexible(item.digestValue)
		if err != nil || len(want) == 0 {
			return fmt.Errorf("invalid SigningCertificate digest value")
		}
		if idx == 0 {
			h := hashNew()
			h.Write(leafCert.Raw)
			if subtle.ConstantTimeCompare(h.Sum(nil), want) != 1 {
				return fmt.Errorf("signing certificate digest mismatch")
			}
			continue
		}
		matched := false
		checkCert := func(c *x509.Certificate) bool {
			if c == nil || len(c.Raw) == 0 {
				return false
			}
			h := hashNew()
			h.Write(c.Raw)
			return subtle.ConstantTimeCompare(h.Sum(nil), want) == 1
		}
		if checkCert(leafCert) {
			matched = true
		} else {
			for _, c := range chain {
				if checkCert(c) {
					matched = true
					break
				}
			}
		}
		if !matched {
			return fmt.Errorf("signing certificate chain digest mismatch at index %d", idx)
		}
	}
	return nil
}

// hasValidXAdESPolicyID 校验SignedProperties中的SignaturePolicyId是否包含非空策略标识及有效可选策略摘要
// 入参: sp 受签名保护的SignedProperties节点
// 返回: bool 是否满足XAdES-EPES有效策略绑定要求
func hasValidXAdESPolicyID(sp *c14nNode) bool {
	if sp == nil {
		return false
	}
	policyNode, _ := findC14NFirstDescendantByLocal(sp, nil, "SignaturePolicyId")
	if policyNode == nil {
		return false
	}
	idContainer, _ := findC14NFirstDescendantByLocal(policyNode, nil, "SigPolicyId")
	if idContainer == nil {
		return false
	}
	idNode, _ := findC14NFirstDescendantByLocal(idContainer, nil, "Identifier")
	if idNode == nil || strings.TrimSpace(c14nNodeText(idNode)) == "" {
		return false
	}
	if hashNode, _ := findC14NFirstDescendantByLocal(policyNode, nil, "SigPolicyHash"); hashNode != nil {
		var alg, val string
		for _, ch := range hashNode.children {
			if ch == nil || ch.isText || ch.isComment || ch.isPI {
				continue
			}
			if ch.local == "DigestMethod" {
				for _, a := range ch.attrs {
					if a.local == "Algorithm" {
						alg = a.value
						break
					}
				}
			} else if ch.local == "DigestValue" {
				val = c14nNodeText(ch)
			}
		}
		if _, _, _, ok := xmlDSigHashAlgorithm(alg); !ok {
			return false
		}
		if raw, err := decodeBase64Flexible(val); err != nil || len(raw) == 0 {
			return false
		}
	}
	return true
}

// detectXAdESLevel 根据经过完整密码学与摘要校验的XAdES状态按ETSI依赖链判定真实最高XAdES级别标识
// 入参: st XAdES真实校验状态
// 返回: string XAdES级别标识（XML-DSig/XAdES-BES/EPES/T/C/X/XL/A）
func detectXAdESLevel(st xadesVerifyState) string {
	if !st.signedPropsCovered {
		return "XML-DSig"
	}
	if st.sigTimeStampValid {
		if st.archiveTSValid && !st.hasSigAndRefsTSFailed {
			if st.valuesValid || st.archiveLTReady {
				return "XAdES-A"
			}
		}
		if st.refsValid {
			if st.sigAndRefsTSValid && !st.hasSigAndRefsTSFailed {
				if st.valuesValid {
					return "XAdES-XL"
				}
				return "XAdES-X"
			}
			return "XAdES-C"
		}
		return "XAdES-T"
	}
	if st.hasVerifiedPolicyID {
		return "XAdES-EPES"
	}
	return "XAdES-BES"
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

// opcParallelPrecompress 对内存Deflate条目并发预压缩并直接写入独立目标缓冲消除冗余bytes.Clone，同时响应上下文取消
// 入参: ctx 可选取消上下文, entries 待写出归档条目切片, level DEFLATE压缩级别
// 返回: error 上下文取消错误
func opcParallelPrecompress(ctx context.Context, entries []opcPreparedEntry, level int) error {
	if level == flate.NoCompression || runtime.GOMAXPROCS(0) <= 1 {
		return nil
	}
	var totalDeflateBytes int64
	for i := range entries {
		if entries[i].rawZip == nil && entries[i].rawFile == nil && entries[i].method == zip.Deflate {
			totalDeflateBytes += int64(len(entries[i].payload))
		}
	}
	if totalDeflateBytes < opcParallelCompMinBytes {
		return nil
	}
	compJobs := make([]int, 0, len(entries))
	for i := range entries {
		if entries[i].rawZip == nil && entries[i].rawFile == nil && entries[i].method == zip.Deflate {
			compJobs = append(compJobs, i)
		}
	}
	if len(compJobs) < opcParallelCompMinEntries {
		return nil
	}
	workers := min(runtime.GOMAXPROCS(0), len(compJobs), int(totalDeflateBytes/opcParallelCompBytesPerWorker), opcParallelCompMaxWorkers)
	if workers < 2 {
		return nil
	}
	var nextJob atomic.Int64
	var wg sync.WaitGroup
	wg.Add(workers)
	for wi := 0; wi < workers; wi++ {
		go func() {
			defer wg.Done()
			fw := gfxgo.AcquireFlateWriter(io.Discard, level)
			defer gfxgo.ReleaseFlateWriter(fw)
			for {
				if ctx != nil && ctx.Err() != nil {
					return
				}
				ji := int(nextJob.Add(1) - 1)
				if ji >= len(compJobs) {
					return
				}
				ent := &entries[compJobs[ji]]
				ent.crc = crc32.ChecksumIEEE(ent.payload)
				preCap := len(ent.payload)/2 + 64
				if preCap > opcFlateScratchMaxCap {
					preCap = opcFlateScratchMaxCap
				}
				buf := bytes.NewBuffer(make([]byte, 0, preCap))
				fw.Reset(buf)
				_, werr := fw.Write(ent.payload)
				cerr := fw.Close()
				if werr != nil {
					ent.err = werr
				} else if cerr != nil {
					ent.err = cerr
				} else {
					ent.comp = buf.Bytes()
				}
				ent.compDone = true
			}
		}()
	}
	wg.Wait()
	if ctx != nil {
		return ctx.Err()
	}
	return nil
}

// opcWritePrecompressedEntry 将已并发预压缩完成的内存条目通过CreateRaw直接写入目标zip.Writer
// 入参: zw 目标ZIP写出器, ent 已预压缩条目指针, deterministic 是否启用确定性修改时间, detMod 确定性修改时间
// 返回: error 压缩错误或写出错误
func opcWritePrecompressedEntry(zw *zip.Writer, ent *opcPreparedEntry, deterministic bool, detMod time.Time) error {
	if ent.err != nil {
		return ent.err
	}
	compLen := uint64(len(ent.comp))
	uncompLen := uint64(len(ent.payload))
	ver := uint16(20)
	if compLen >= opcZipUint32Max || uncompLen >= opcZipUint32Max {
		ver = 45
	}
	fh := &zip.FileHeader{
		Name:               ent.name,
		CreatorVersion:     ver,
		ReaderVersion:      ver,
		Method:             zip.Deflate,
		CRC32:              ent.crc,
		CompressedSize64:   compLen,
		UncompressedSize64: uncompLen,
	}
	if compLen < opcZipUint32Max {
		fh.CompressedSize = uint32(compLen)
	}
	if uncompLen < opcZipUint32Max {
		fh.UncompressedSize = uint32(uncompLen)
	}
	if deterministic {
		fh.Modified = detMod
	}
	if opcNeedsZIPUTF8Flag(ent.name) {
		fh.Flags |= 0x800
	}
	rw, err := zw.CreateRaw(fh)
	if err != nil {
		return err
	}
	if _, err := rw.Write(ent.comp); err != nil {
		return err
	}
	ent.comp = nil
	return nil
}

// rawName 返回指定条目下标在中央目录中的原始文件名视图（零分配）
// 入参: idx 条目下标
// 返回: string 原始ZIP条目文件名
func (r *opcFastZipReader) rawName(idx int) string {
	e := r.entries[idx]
	return r.rawNameArena[e.rawNameOff : e.rawNameOff+e.rawNameLen]
}

// key 返回指定条目下标对应的规范化OPC键视图（零分配）
// 入参: idx 条目下标
// 返回: string 规范化OPC键
func (r *opcFastZipReader) key(idx int) string {
	e := r.entries[idx]
	return r.keyArena[e.keyOff : e.keyOff+e.keyLen]
}

// lookup 按规范化OPC键在开放地址哈希表中常数时间查找条目下标
// 入参: key 规范化OPC键
// 返回: int 条目下标, bool 是否命中
func (r *opcFastZipReader) lookup(key string) (int, bool) {
	if r == nil || len(r.entries) == 0 || len(key) == 0 {
		return -1, false
	}
	h := maphash.String(r.seed, key)
	idx := uint32(h) & r.slotMask
	for {
		cur := r.slots[idx]
		if cur == 0 {
			return -1, false
		}
		e := r.entries[cur-1]
		if e.hash == h && int(e.keyLen) == len(key) && r.keyArena[e.keyOff:e.keyOff+e.keyLen] == key {
			return int(cur - 1), true
		}
		idx = (idx + 1) & r.slotMask
	}
}

// dataOffset 惰性读取30字节LFH本地文件头并在分块原子缓存中并发安全保存真实数据体起始偏移
// 入参: idx 条目下标
// 返回: int64 真实压缩数据起始偏移, error 读取或格式错误
func (r *opcFastZipReader) dataOffset(idx int) (int64, error) {
	if r == nil || idx < 0 || idx >= len(r.entries) {
		return 0, zip.ErrFormat
	}
	ci := idx >> opcFastZipDataOffsetChunkBits
	co := idx & opcFastZipDataOffsetChunkMask
	chunk := r.dataOffsetChunks[ci].Load()
	if chunk != nil {
		if cached := chunk[co].Load(); cached > 0 {
			return cached - 1, nil
		}
	}
	e := r.entries[idx]
	if e.lfhOffset < 0 || r.baseOffset < 0 || e.lfhOffset > r.size-r.baseOffset {
		return 0, zip.ErrFormat
	}
	lfhPos := e.lfhOffset + r.baseOffset
	if lfhPos > r.size-opcZipLFHHeaderLen {
		return 0, zip.ErrFormat
	}
	var hdr [opcZipLFHHeaderLen]byte
	if _, err := opcFastZipReadFullAt(r.r, hdr[:], lfhPos); err != nil {
		return 0, err
	}
	if binary.LittleEndian.Uint32(hdr[0:4]) != opcZipSigLFH {
		return 0, zip.ErrFormat
	}
	nameLen := int64(binary.LittleEndian.Uint16(hdr[26:28]))
	extraLen := int64(binary.LittleEndian.Uint16(hdr[28:30]))
	headerTail := nameLen + extraLen
	if headerTail > r.size-lfhPos-opcZipLFHHeaderLen {
		return 0, zip.ErrFormat
	}
	dataOff := lfhPos + opcZipLFHHeaderLen + headerTail
	if uint64(r.size-dataOff) < e.compSize {
		return 0, zip.ErrFormat
	}
	if dataOff < math.MaxInt64 {
		if chunk == nil {
			next := new(opcFastZipDataOffsetChunk)
			if r.dataOffsetChunks[ci].CompareAndSwap(nil, next) {
				chunk = next
			} else {
				chunk = r.dataOffsetChunks[ci].Load()
			}
		}
		chunk[co].Store(dataOff + 1)
	}
	return dataOff, nil
}

// readSmallEntryRaw 对不超过64KiB的条目合并单次ReadAt读出LFH与原始负载体并缓存数据体偏移
// 入参: idx 条目下标, buf 复用读取缓冲
// 返回: []byte 压缩体切片, []byte 实际使用缓冲, bool 是否命中合并快路, error 读取或格式错误
func (r *opcFastZipReader) readSmallEntryRaw(idx int, buf []byte) ([]byte, []byte, bool, error) {
	if r == nil || idx < 0 || idx >= len(r.entries) {
		return nil, buf, false, zip.ErrFormat
	}
	e := r.entries[idx]
	if e.compSize > opcFastZipInlineMaxCompSize {
		return nil, buf, false, nil
	}
	compLen := int(e.compSize)
	ci := idx >> opcFastZipDataOffsetChunkBits
	co := idx & opcFastZipDataOffsetChunkMask
	chunk := r.dataOffsetChunks[ci].Load()
	if chunk != nil {
		if cached := chunk[co].Load(); cached > 0 {
			dataOff := cached - 1
			if compLen == 0 {
				return nil, buf, true, nil
			}
			if cap(buf) < compLen {
				buf = make([]byte, compLen)
			}
			out := buf[:compLen]
			if _, err := opcFastZipReadFullAt(r.r, out, dataOff); err != nil {
				return nil, buf, false, err
			}
			return out, buf, true, nil
		}
	}
	if e.lfhOffset < 0 || r.baseOffset < 0 || e.lfhOffset > r.size-r.baseOffset {
		return nil, buf, false, zip.ErrFormat
	}
	lfhPos := e.lfhOffset + r.baseOffset
	if lfhPos > r.size-opcZipLFHHeaderLen {
		return nil, buf, false, zip.ErrFormat
	}
	maxEnd := r.size
	if r.cdStart > lfhPos && r.cdStart < maxEnd {
		maxEnd = r.cdStart
	}
	slack := int64(0)
	if idx+1 < len(r.entries) && r.entries[idx+1].lfhOffset > e.lfhOffset && r.entries[idx+1].lfhOffset <= r.size-r.baseOffset {
		if nextPos := r.entries[idx+1].lfhOffset + r.baseOffset; nextPos > lfhPos && nextPos < maxEnd {
			maxEnd = nextPos
		}
		slack = opcFastZipLFHExtraSlack
	} else if idx+1 == len(r.entries) && r.cdStart > lfhPos {
		slack = opcFastZipLFHExtraSlack
	}
	if maxEnd-lfhPos < opcZipLFHHeaderLen {
		maxEnd = r.size
	}
	want64 := min(maxEnd-lfhPos, int64(opcZipLFHHeaderLen)+int64(e.rawNameLen)+slack+int64(compLen))
	want := int(want64)
	if cap(buf) < want {
		buf = make([]byte, want)
	}
	raw := buf[:want]
	if _, err := opcFastZipReadFullAt(r.r, raw, lfhPos); err != nil {
		return nil, buf, false, err
	}
	if binary.LittleEndian.Uint32(raw[0:4]) != opcZipSigLFH {
		return nil, buf, false, zip.ErrFormat
	}
	nameLen := int64(binary.LittleEndian.Uint16(raw[26:28]))
	extraLen := int64(binary.LittleEndian.Uint16(raw[28:30]))
	headerTail := nameLen + extraLen
	if headerTail > r.size-lfhPos-opcZipLFHHeaderLen {
		return nil, buf, false, zip.ErrFormat
	}
	relData := int64(opcZipLFHHeaderLen) + headerTail
	dataOff := lfhPos + relData
	if uint64(r.size-dataOff) < e.compSize {
		return nil, buf, false, zip.ErrFormat
	}
	if dataOff < math.MaxInt64 {
		if chunk == nil {
			next := new(opcFastZipDataOffsetChunk)
			if r.dataOffsetChunks[ci].CompareAndSwap(nil, next) {
				chunk = next
			} else {
				chunk = r.dataOffsetChunks[ci].Load()
			}
		}
		chunk[co].Store(dataOff + 1)
	}
	if compLen == 0 {
		return nil, buf, true, nil
	}
	if relData+int64(compLen) <= want64 {
		return raw[relData : relData+int64(compLen)], buf, true, nil
	}
	if cap(buf) < compLen {
		buf = make([]byte, compLen)
	}
	out := buf[:compLen]
	have := 0
	if relData < want64 {
		have = copy(out, raw[relData:want64])
	}
	if have < compLen {
		if _, err := opcFastZipReadFullAt(r.r, out[have:], dataOff+int64(have)); err != nil {
			return nil, buf, false, err
		}
	}
	return out, buf, true, nil
}

// open 打开条目高速只读解压流，Store走零SectionReader直接偏移读取，Deflate复用gfxgo池化解压器
// 入参: idx 条目下标, uncompOverride 可选未压缩长度覆盖值（0沿用条目元数据）
// 返回: io.ReadCloser 解压流, error 打开或算法不支持错误
func (r *opcFastZipReader) open(idx int, uncompOverride uint64) (io.ReadCloser, error) {
	if r == nil || idx < 0 || idx >= len(r.entries) {
		return nil, ErrPartNotFound
	}
	e := r.entries[idx]
	if e.flags&0x1 != 0 {
		return nil, fmt.Errorf("%w: encrypted zip entry", ErrUnsupportedFormat)
	}
	off, err := r.dataOffset(idx)
	if err != nil {
		return nil, err
	}
	wantSize := e.uncompSize
	if uncompOverride > 0 {
		wantSize = uncompOverride
	}
	switch e.method {
	case zip.Store:
		return &opcFastZipStoreReader{
			r:        r.r,
			off:      off,
			rem:      int64(e.compSize),
			wantCRC:  e.crc32,
			wantSize: wantSize,
		}, nil
	case zip.Deflate:
		raw := io.NewSectionReader(r.r, off, int64(e.compSize))
		fr := gfxgo.AcquireFlateReader(raw)
		return &opcFastZipDeflateReader{
			flate:    fr,
			wantCRC:  e.crc32,
			wantSize: wantSize,
		}, nil
	default:
		return nil, zip.ErrAlgorithm
	}
}

// copyEntryRawToZip 零解压零重压将原始压缩流与CRC32直接拷贝写入目标zip.Writer
// 入参: zw 目标ZIP写出器, idx 源条目下标, dstName 目标规范化条目路径
// 返回: error 读取或写出错误
func (r *opcFastZipReader) copyEntryRawToZip(zw *zip.Writer, idx int, dstName string) error {
	if r == nil || zw == nil || idx < 0 || idx >= len(r.entries) {
		return zip.ErrFormat
	}
	e := r.entries[idx]
	if e.flags&0x1 != 0 {
		return fmt.Errorf("%w: encrypted zip entry", ErrUnsupportedFormat)
	}
	if e.method != zip.Store && e.method != zip.Deflate {
		return zip.ErrAlgorithm
	}
	flags := e.flags &^ 0x8
	if opcNeedsZIPUTF8Flag(dstName) {
		flags |= 0x800
	}
	ver := uint16(20)
	if e.compSize >= opcZipUint32Max || e.uncompSize >= opcZipUint32Max {
		ver = 45
	}
	fh := &zip.FileHeader{
		Name:               dstName,
		CreatorVersion:     ver,
		ReaderVersion:      ver,
		Method:             e.method,
		Flags:              flags,
		ModifiedTime:       e.modTime,
		ModifiedDate:       e.modDate,
		CRC32:              e.crc32,
		CompressedSize64:   e.compSize,
		UncompressedSize64: e.uncompSize,
	}
	if e.compSize < opcZipUint32Max {
		fh.CompressedSize = uint32(e.compSize)
	}
	if e.uncompSize < opcZipUint32Max {
		fh.UncompressedSize = uint32(e.uncompSize)
	}
	rw, err := zw.CreateRaw(fh)
	if err != nil {
		return err
	}
	if e.compSize == 0 {
		return nil
	}
	if e.compSize <= opcFastZipInlineMaxCompSize {
		bp := opcRawCompBufPool.Get().(*[]byte)
		comp, usedBuf, hit, rerr := r.readSmallEntryRaw(idx, *bp)
		if rerr != nil {
			if cap(usedBuf) <= opcFlateScratchMaxCap {
				*bp = usedBuf[:0]
				opcRawCompBufPool.Put(bp)
			}
			return rerr
		}
		if hit {
			_, werr := rw.Write(comp)
			if cap(usedBuf) <= opcFlateScratchMaxCap {
				*bp = usedBuf[:0]
				opcRawCompBufPool.Put(bp)
			}
			return werr
		}
		if cap(usedBuf) <= opcFlateScratchMaxCap {
			*bp = usedBuf[:0]
			opcRawCompBufPool.Put(bp)
		}
	}
	off, err := r.dataOffset(idx)
	if err != nil {
		return err
	}
	bp := opcRawCopyBufPool.Get().(*[]byte)
	buf := *bp
	defer opcRawCopyBufPool.Put(bp)
	rem := int64(e.compSize)
	curOff := off
	for rem > 0 {
		chunkLen := len(buf)
		if int64(chunkLen) > rem {
			chunkLen = int(rem)
		}
		if _, err := opcFastZipReadFullAt(r.r, buf[:chunkLen], curOff); err != nil {
			return err
		}
		if _, err := rw.Write(buf[:chunkLen]); err != nil {
			return err
		}
		curOff += int64(chunkLen)
		rem -= int64(chunkLen)
	}
	return nil
}

// readEntryBytesBounded 按单部件、三路跨独特部件峰值与可选惰性重叠触发器零中间流高速读取条目完整内容
// 入参: idx 条目下标, uncompOverride 可选未压缩长度覆盖值（0沿用元数据）, partKey 规范化部件键, partLimit 单部件上限, total 包级峰值追踪器, extraTotal 第二峰值追踪器, thirdTotal 第三峰值追踪器, lazyDet 惰性重叠追踪器, lazyTracker 重叠解压上限追踪器
// 返回: []byte 条目完整字节内容, error 读取、校验或超限错误
func (r *opcFastZipReader) readEntryBytesBounded(idx int, uncompOverride uint64, partKey string, partLimit int64, total, extraTotal, thirdTotal *opcDecompTracker, lazyDet *opcOverlapTracker, lazyTracker *opcDecompTracker) ([]byte, error) {
	if r == nil || idx < 0 || idx >= len(r.entries) {
		return nil, ErrPartNotFound
	}
	e := r.entries[idx]
	if e.flags&0x1 != 0 {
		return nil, fmt.Errorf("%w: encrypted zip entry", ErrUnsupportedFormat)
	}
	wantUncomp := e.uncompSize
	if uncompOverride > 0 {
		wantUncomp = uncompOverride
	}
	const (
		limitOwnerNone = iota
		limitOwnerTotal
		limitOwnerExtra
		limitOwnerThird
		limitOwnerActiveLazy
		limitOwnerPart
		limitOwnerLazy
	)
	var activeLazyTr *opcDecompTracker
	hasLazy := lazyDet != nil && lazyTracker != nil && lazyTracker.limit > 0
	triggerAt := int64(0)
	if hasLazy {
		triggerAt = max(int64(1), lazyTracker.limit/opcOverlapLazyDecompRatioDiv)
		if wantUncomp == 0 || lazyDet.isPrescanned() || wantUncomp >= uint64(triggerAt) {
			lazyDet.ensurePrescan()
			if lazyDet.isOverlapped(partKey) {
				activeLazyTr = lazyTracker
			}
			lazyDet = nil
			lazyTracker = nil
			hasLazy = false
		}
	}
	computeLimit := func() (int64, bool, int) {
		effLimit := int64(0)
		hasLimit := false
		limitOwner := limitOwnerNone
		if total != nil && total.limit > 0 {
			rem := total.remaining(partKey, 0)
			if !hasLimit || rem <= effLimit {
				effLimit = rem
				hasLimit = true
				limitOwner = limitOwnerTotal
			}
		}
		if extraTotal != nil && extraTotal.limit > 0 {
			rem := extraTotal.remaining(partKey, 0)
			if !hasLimit || rem <= effLimit {
				effLimit = rem
				hasLimit = true
				limitOwner = limitOwnerExtra
			}
		}
		if thirdTotal != nil && thirdTotal.limit > 0 {
			rem := thirdTotal.remaining(partKey, 0)
			if !hasLimit || rem <= effLimit {
				effLimit = rem
				hasLimit = true
				limitOwner = limitOwnerThird
			}
		}
		if activeLazyTr != nil && activeLazyTr.limit > 0 {
			rem := activeLazyTr.remaining(partKey, 0)
			if !hasLimit || rem <= effLimit {
				effLimit = rem
				hasLimit = true
				limitOwner = limitOwnerActiveLazy
			}
		}
		if partLimit > 0 && (!hasLimit || partLimit <= effLimit) {
			effLimit = partLimit
			hasLimit = true
			limitOwner = limitOwnerPart
		}
		if hasLazy {
			rem := lazyTracker.remaining(partKey, 0)
			if !hasLimit || rem < effLimit {
				if rem == 0 {
					lazyDet.ensurePrescan()
					if lazyDet.isOverlapped(partKey) {
						activeLazyTr = lazyTracker
						effLimit = 0
						hasLimit = true
						limitOwner = limitOwnerActiveLazy
					}
					lazyDet = nil
					lazyTracker = nil
					hasLazy = false
				} else {
					effLimit = rem
					hasLimit = true
					limitOwner = limitOwnerLazy
				}
			}
		}
		return effLimit, hasLimit, limitOwner
	}
	failOwner := func(limitOwner int, effLimit int64) error {
		over := effLimit + 1
		switch limitOwner {
		case limitOwnerPart:
			return fmt.Errorf("%w: opc part decompressed size exceeds limit %d", ErrLimitExceeded, partLimit)
		case limitOwnerTotal:
			return total.advance(partKey, over)
		case limitOwnerExtra:
			return extraTotal.advance(partKey, over)
		case limitOwnerThird:
			return thirdTotal.advance(partKey, over)
		case limitOwnerActiveLazy:
			return activeLazyTr.advance(partKey, over)
		case limitOwnerLazy:
			lazyDet.ensurePrescan()
			if lazyDet.isOverlapped(partKey) {
				return lazyTracker.advance(partKey, over)
			}
			lazyDet = nil
			lazyTracker = nil
			hasLazy = false
		}
		return nil
	}
	advanceAll := func(nOut int64) error {
		if activeLazyTr != nil {
			if aerr := activeLazyTr.advance(partKey, nOut); aerr != nil {
				return aerr
			}
		} else if hasLazy && nOut >= triggerAt {
			lazyDet.ensurePrescan()
			if lazyDet.isOverlapped(partKey) {
				if aerr := lazyTracker.advance(partKey, nOut); aerr != nil {
					return aerr
				}
			}
		}
		if thirdTotal != nil {
			if aerr := thirdTotal.advance(partKey, nOut); aerr != nil {
				return aerr
			}
		}
		if extraTotal != nil {
			if aerr := extraTotal.advance(partKey, nOut); aerr != nil {
				return aerr
			}
		}
		if total != nil {
			if aerr := total.advance(partKey, nOut); aerr != nil {
				return aerr
			}
		}
		return nil
	}
	if e.method == zip.Store {
		effLimit, hasLimit, limitOwner := computeLimit()
		if hasLimit && e.compSize > uint64(effLimit) {
			if ferr := failOwner(limitOwner, effLimit); ferr != nil {
				return nil, ferr
			}
			effLimit, hasLimit, limitOwner = computeLimit()
			if hasLimit && e.compSize > uint64(effLimit) {
				if ferr := failOwner(limitOwner, effLimit); ferr != nil {
					return nil, ferr
				}
			}
		}
		if e.compSize != wantUncomp {
			if e.compSize <= uint64(opcReadPartMaxInitCap) {
				if _, derr := r.dataOffset(idx); derr != nil {
					return nil, derr
				}
				return nil, io.ErrUnexpectedEOF
			}
		} else if e.compSize <= uint64(math.MaxInt) {
			if e.compSize == 0 {
				if _, derr := r.dataOffset(idx); derr != nil {
					return nil, derr
				}
				if e.crc32 != 0 {
					return nil, zip.ErrChecksum
				}
				return []byte{}, nil
			}
			if e.compSize <= opcFastZipInlineMaxCompSize {
				bp := opcRawCompBufPool.Get().(*[]byte)
				raw, usedBuf, hit, rerr := r.readSmallEntryRaw(idx, *bp)
				if rerr != nil {
					if cap(usedBuf) <= opcFlateScratchMaxCap {
						*bp = usedBuf[:0]
						opcRawCompBufPool.Put(bp)
					}
					return nil, rerr
				}
				if hit {
					if crc32.ChecksumIEEE(raw) != e.crc32 {
						if cap(usedBuf) <= opcFlateScratchMaxCap {
							*bp = usedBuf[:0]
							opcRawCompBufPool.Put(bp)
						}
						return nil, zip.ErrChecksum
					}
					out := bytes.Clone(raw)
					if cap(usedBuf) <= opcFlateScratchMaxCap {
						*bp = usedBuf[:0]
						opcRawCompBufPool.Put(bp)
					}
					if aerr := advanceAll(int64(len(out))); aerr != nil {
						return nil, aerr
					}
					return out, nil
				}
				if cap(usedBuf) <= opcFlateScratchMaxCap {
					*bp = usedBuf[:0]
					opcRawCompBufPool.Put(bp)
				}
			}
			off, derr := r.dataOffset(idx)
			if derr != nil {
				return nil, derr
			}
			out := make([]byte, int(e.compSize))
			if _, rerr := opcFastZipReadFullAt(r.r, out, off); rerr != nil {
				return nil, rerr
			}
			if crc32.ChecksumIEEE(out) != e.crc32 {
				return nil, zip.ErrChecksum
			}
			if aerr := advanceAll(int64(len(out))); aerr != nil {
				return nil, aerr
			}
			return out, nil
		}
	}
	if e.method == zip.Deflate && e.compSize > 0 && e.compSize <= uint64(opcReadPartMaxInitCap) {
		effLimit, hasLimit, limitOwner := computeLimit()
		if !hasLimit || effLimit > 0 {
			bp := opcRawCompBufPool.Get().(*[]byte)
			var comp []byte
			var usedBuf []byte
			var readErr error
			if e.compSize <= opcFastZipInlineMaxCompSize {
				var hit bool
				comp, usedBuf, hit, readErr = r.readSmallEntryRaw(idx, *bp)
				if !hit && readErr == nil {
					readErr = io.ErrUnexpectedEOF
				}
			} else {
				off, derr := r.dataOffset(idx)
				if derr != nil {
					readErr = derr
				} else {
					compLen := int(e.compSize)
					usedBuf = *bp
					if cap(usedBuf) < compLen {
						usedBuf = make([]byte, compLen)
					} else {
						usedBuf = usedBuf[:compLen]
					}
					_, readErr = opcFastZipReadFullAt(r.r, usedBuf, off)
					comp = usedBuf
				}
			}
			if readErr == nil {
				initCap := 0
				if wantUncomp > 0 {
					capVal := min(wantUncomp, uint64(opcReadPartMaxInitCap))
					if hasLimit && capVal > uint64(effLimit) {
						capVal = uint64(effLimit)
					}
					initCap = int(capVal)
				}
				maxOut := int64(0)
				if hasLimit {
					maxOut = effLimit
				}
				dst := make([]byte, 0, initCap)
				out, derr := gfxgo.DecompressFlateLimit(dst, comp, maxOut)
				if cap(usedBuf) <= opcFlateScratchMaxCap {
					*bp = usedBuf[:0]
					opcRawCompBufPool.Put(bp)
				}
				if derr == nil {
					if uint64(len(out)) != wantUncomp {
						return nil, io.ErrUnexpectedEOF
					}
					if crc32.ChecksumIEEE(out) != e.crc32 {
						return nil, zip.ErrChecksum
					}
					if aerr := advanceAll(int64(len(out))); aerr != nil {
						return nil, aerr
					}
					return out, nil
				}
				if errors.Is(derr, gfxgo.ErrLimit) && hasLimit {
					if ferr := failOwner(limitOwner, effLimit); ferr != nil {
						return nil, ferr
					}
				} else if derr != nil {
					return nil, derr
				}
			} else if cap(usedBuf) <= opcFlateScratchMaxCap {
				*bp = usedBuf[:0]
				opcRawCompBufPool.Put(bp)
			}
		}
	}
	if activeLazyTr != nil {
		if extraTotal == nil {
			extraTotal = activeLazyTr
			activeLazyTr = nil
		} else if thirdTotal == nil {
			thirdTotal = activeLazyTr
			activeLazyTr = nil
		}
	}
	rawRC, err := r.open(idx, uncompOverride)
	if err != nil {
		return nil, err
	}
	rc := newOPCLimitedReadCloser3(rawRC, partKey, partLimit, total, extraTotal, thirdTotal)
	if limRC, ok := rc.(*opcLimitedReadCloser); ok {
		if activeLazyTr != nil {
			limRC.lazyOverlapDet = &opcOverlapTracker{detected: true, prescanned: true}
			limRC.lazyOverlapTracker = activeLazyTr
		} else if lazyDet != nil && lazyTracker != nil && lazyTracker.limit > 0 {
			limRC.lazyOverlapDet = lazyDet
			limRC.lazyOverlapTracker = lazyTracker
		}
	}
	defer rc.Close()
	initCap := 0
	if wantUncomp > 0 {
		capVal := min(wantUncomp, uint64(opcReadPartMaxInitCap))
		if partLimit > 0 && capVal > uint64(partLimit) {
			capVal = uint64(partLimit)
		}
		for _, tr := range []*opcDecompTracker{total, extraTotal, thirdTotal, activeLazyTr, lazyTracker} {
			if tr != nil && tr.limit > 0 && capVal > uint64(tr.limit) {
				capVal = uint64(tr.limit)
			}
		}
		initCap = int(capVal)
	}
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

// Read 直接从底层io.ReaderAt偏移读取Store条目数据并在EOF时验证未压缩长度与CRC32
// 入参: p 目标接收缓冲
// 返回: int 读取字节数, error 读取、截断或校验错误
func (s *opcFastZipStoreReader) Read(p []byte) (int, error) {
	if s.closed {
		return 0, io.EOF
	}
	if s.rem <= 0 {
		if s.gotSize != s.wantSize {
			return 0, io.ErrUnexpectedEOF
		}
		if s.gotCRC != s.wantCRC {
			return 0, zip.ErrChecksum
		}
		return 0, io.EOF
	}
	toRead := len(p)
	if int64(toRead) > s.rem {
		toRead = int(s.rem)
	}
	if toRead == 0 {
		return 0, nil
	}
	n, err := s.r.ReadAt(p[:toRead], s.off)
	if n > 0 {
		s.off += int64(n)
		s.rem -= int64(n)
		s.gotCRC = crc32.Update(s.gotCRC, crc32.IEEETable, p[:n])
		s.gotSize += uint64(n)
	}
	if s.rem == 0 {
		if s.gotSize != s.wantSize {
			return n, io.ErrUnexpectedEOF
		}
		if s.gotCRC != s.wantCRC {
			return n, zip.ErrChecksum
		}
		return n, io.EOF
	}
	if err == io.EOF {
		return n, io.ErrUnexpectedEOF
	}
	return n, err
}

// Close 关闭Store直接偏移读取流并释放底层引用
// 返回: error 关闭错误
func (s *opcFastZipStoreReader) Close() error {
	s.closed = true
	s.r = nil
	return nil
}

// Read 从池化Flate解压流读取数据并在EOF时严格验证未压缩长度与CRC32
// 入参: p 目标接收缓冲
// 返回: int 读取字节数, error 读取、截断或校验错误
func (d *opcFastZipDeflateReader) Read(p []byte) (int, error) {
	if d.closed || d.flate == nil {
		return 0, io.EOF
	}
	n, err := d.flate.Read(p)
	if n > 0 {
		d.gotCRC = crc32.Update(d.gotCRC, crc32.IEEETable, p[:n])
		d.gotSize += uint64(n)
	}
	if err == io.EOF {
		if d.gotSize != d.wantSize {
			return n, io.ErrUnexpectedEOF
		}
		if d.gotCRC != d.wantCRC {
			return n, zip.ErrChecksum
		}
	}
	return n, err
}

// Close 关闭Deflate解压流并将池化Flate解压器归还全局池
// 返回: error 关闭错误
func (d *opcFastZipDeflateReader) Close() error {
	if d.closed {
		return nil
	}
	d.closed = true
	if d.flate != nil {
		gfxgo.ReleaseFlateReader(d.flate)
		d.flate = nil
	}
	return nil
}

// isZero 判断文档核心、扩展与自定义元数据属性是否全部为空
// 返回: bool 是否全为空
func (p DocumentProperties) isZero() bool {
	return !p.hasCoreProps() && !p.hasAppProps() && len(p.Custom) == 0
}

// hasCoreProps 判断文档核心属性（docProps/core.xml）是否有任意非空字段
// 返回: bool 是否存在非空核心属性
func (p DocumentProperties) hasCoreProps() bool {
	return p.Title != "" || p.Subject != "" || p.Creator != "" || p.Keywords != "" ||
		p.Description != "" || p.LastModifiedBy != "" || p.Created != "" ||
		p.Modified != "" || p.Category != "" || p.ContentStatus != "" ||
		p.Revision != "" || p.Identifier != "" || p.Language != "" || p.Version != ""
}

// hasAppProps 判断文档扩展属性（docProps/app.xml）是否有任意非空字段
// 返回: bool 是否存在非空扩展属性
func (p DocumentProperties) hasAppProps() bool {
	return p.Application != "" || p.Company != "" || p.Manager != "" ||
		p.Template != "" || p.AppVersion != "" || p.Pages > 0 || p.Words > 0 ||
		p.Characters > 0 || p.Lines > 0 || p.Paragraphs > 0 || p.Slides > 0 ||
		p.Notes > 0 || p.HiddenSlides > 0
}

// Read 从池化FlateReader并发安全读取解压后字节并在关闭后返回os.ErrClosed
// 入参: b 目标接收缓冲区
// 返回: int 实际读取字节数, error 读取、关闭或EOF错误
func (p *pooledFlateReadCloser) Read(b []byte) (int, error) {
	p.mu.Lock()
	defer p.mu.Unlock()
	if p.closed || p.fr == nil {
		return 0, os.ErrClosed
	}
	return p.fr.Read(b)
}

// Close 并发安全且幂等地关闭并最多归还FlateReader至gfxgo复用池一次
// 返回: error 关闭错误
func (p *pooledFlateReadCloser) Close() error {
	p.mu.Lock()
	if p.closed {
		p.mu.Unlock()
		return nil
	}
	p.closed = true
	fr := p.fr
	p.fr = nil
	p.mu.Unlock()
	if fr == nil {
		return nil
	}
	err := fr.Close()
	gfxgo.ReleaseFlateReader(fr)
	return err
}

// Write 将未压缩字节并发安全写入池化FlateWriter并在关闭后返回os.ErrClosed
// 入参: b 待压缩字节切片
// 返回: int 实际写入字节数, error 写入或关闭错误
func (p *pooledFlateWriteCloser) Write(b []byte) (int, error) {
	p.mu.Lock()
	defer p.mu.Unlock()
	if p.closed || p.fw == nil {
		return 0, os.ErrClosed
	}
	return p.fw.Write(b)
}

// Close 并发安全且幂等地结束DEFLATE流并最多归还FlateWriter至gfxgo复用池一次
// 返回: error 刷出或关闭错误
func (p *pooledFlateWriteCloser) Close() error {
	p.mu.Lock()
	if p.closed {
		p.mu.Unlock()
		return nil
	}
	p.closed = true
	fw := p.fw
	p.fw = nil
	p.mu.Unlock()
	if fw == nil {
		return nil
	}
	err := fw.Close()
	gfxgo.ReleaseFlateWriter(fw)
	return err
}

// currentPeak 并发安全返回当前累计解压高水位总峰值字节数
// 返回: int64 累计解压高水位总峰值
func (t *opcDecompTracker) currentPeak() int64 {
	if t == nil {
		return 0
	}
	t.mu.Lock()
	peak := t.totalPeak
	t.mu.Unlock()
	return peak
}

// remaining 计算指定部件在当前已读进度下距离全局高水位峰值上限的剩余可读取字节额度
// 入参: partKey 规范化部件键, curRead 本次流已读取字节数
// 返回: int64 允许继续读取而不触发超限的最大字节数
func (t *opcDecompTracker) remaining(partKey string, curRead int64) int64 {
	if t == nil || t.limit <= 0 {
		return math.MaxInt64
	}
	t.mu.Lock()
	prev := t.partPeaks[partKey]
	headroom := t.limit - t.totalPeak
	t.mu.Unlock()
	if headroom < 0 {
		headroom = 0
	}
	free := prev - curRead
	if free < 0 {
		free = 0
	}
	if free > math.MaxInt64-headroom {
		return math.MaxInt64
	}
	return free + headroom
}

// advance 推进指定独特部件的解压高水位峰值并在跨部件总峰值超出上限时返回错误
// 入参: partKey 规范化部件键, newRead 本次流累计已读取字节数
// 返回: error 超限错误
func (t *opcDecompTracker) advance(partKey string, newRead int64) error {
	if t == nil || t.limit <= 0 || newRead <= 0 {
		return nil
	}
	t.mu.Lock()
	prev := t.partPeaks[partKey]
	if newRead <= prev {
		t.mu.Unlock()
		return nil
	}
	delta := newRead - prev
	if delta > t.limit-t.totalPeak {
		t.mu.Unlock()
		return fmt.Errorf("%w: %s exceeds limit %d", ErrLimitExceeded, t.errPrefix, t.limit)
	}
	if t.partPeaks == nil {
		t.partPeaks = make(map[string]int64)
	}
	t.partPeaks[partKey] = newRead
	t.totalPeak += delta
	t.mu.Unlock()
	return nil
}

// ensure 按哈希算法懒计算并缓存候选原始DER字节集合的摘要切片与查找桶
// 入参: ctx 取消上下文, hashID 哈希算法标识, hashNew 哈希构造器
// 返回: [][]byte 按候选值索引排列的摘要切片, map[string][]int 摘要到候选值索引列表的查找桶, error 上下文取消错误
func (c *xadesValueDigestCache) ensure(ctx context.Context, hashID crypto.Hash, hashNew func() hash.Hash) ([][]byte, map[string][]int, error) {
	if c == nil {
		return nil, nil, nil
	}
	if digests, ok := c.byHash[hashID]; ok {
		return digests, c.buckets[hashID], nil
	}
	if c.byHash == nil {
		c.byHash = make(map[crypto.Hash][][]byte)
		c.buckets = make(map[crypto.Hash]map[string][]int)
	}
	digests := make([][]byte, len(c.values))
	bucket := make(map[string][]int, len(c.values))
	h := hashNew()
	for i, raw := range c.values {
		if ctx != nil && i&63 == 0 {
			if err := ctx.Err(); err != nil {
				return nil, nil, err
			}
		}
		if len(raw) == 0 {
			continue
		}
		h.Reset()
		h.Write(raw)
		sum := h.Sum(nil)
		digests[i] = sum
		k := string(sum)
		bucket[k] = append(bucket[k], i)
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, nil, err
		}
	}
	c.byHash[hashID] = digests
	c.buckets[hashID] = bucket
	return digests, bucket, nil
}

// armLazyFast 登记待按需触发全量物理区间扫描的高速只读ZIP容器而不立即执行LFH随机读
// 入参: fz 高速只读ZIP读取器, rawSize 底层ZIP物理总字节数
func (t *opcOverlapTracker) armLazyFast(fz *opcFastZipReader, rawSize int64) {
	if t == nil {
		return
	}
	t.mu.Lock()
	t.pendingFastZip = fz
	t.pendingRawSize = rawSize
	t.prescanned = fz == nil || len(fz.entries) == 0
	t.prescanDone = nil
	t.mu.Unlock()
}

// isPrescanned 返回当前重叠追踪器是否已完成全量物理区间预扫描
// 返回: bool 是否已完成全量预扫描
func (t *opcOverlapTracker) isPrescanned() bool {
	if t == nil {
		return true
	}
	t.mu.Lock()
	done := t.prescanned
	t.mu.Unlock()
	return done
}

// ensurePrescan 在尚未执行全量物理区间预扫描时按需并发安全地触发一次完整prescan并合并并发等待者
func (t *opcOverlapTracker) ensurePrescan() {
	if t == nil {
		return
	}
	t.mu.Lock()
	if t.prescanned || t.pendingFastZip == nil {
		t.prescanned = true
		t.pendingFastZip = nil
		t.mu.Unlock()
		return
	}
	if done := t.prescanDone; done != nil {
		t.mu.Unlock()
		<-done
		return
	}
	done := make(chan struct{})
	t.prescanDone = done
	fz := t.pendingFastZip
	rawSize := t.pendingRawSize
	t.mu.Unlock()
	defer func() {
		t.mu.Lock()
		t.prescanDone = nil
		t.mu.Unlock()
		close(done)
	}()
	t.prescanFast(fz, rawSize)
}

// checkForReadFast 在高速只读ZIP部件读取前执行增量record并在规模或累计解压接近阈值时触发全量prescan
// 入参: partKey 规范化部件键, fz 高速只读ZIP读取器, idx 条目下标, rawSize 底层ZIP物理总字节数, decompPeak 当前包累计解压高水位峰值, overlapLimit 重叠防放大上限
// 返回: bool 是否命中物理区间重叠风险
func (t *opcOverlapTracker) checkForReadFast(partKey string, fz *opcFastZipReader, idx int, rawSize int64, decompPeak int64, overlapLimit int64) bool {
	if t == nil || fz == nil || idx < 0 || idx >= len(fz.entries) {
		return false
	}
	if t.isOverlapped(partKey) {
		return true
	}
	if t.recordFast(partKey, fz, idx, rawSize) {
		return true
	}
	e := fz.entries[idx]
	t.mu.Lock()
	needPrescan := false
	if !t.prescanned && t.pendingFastZip != nil {
		if len(t.seenKeys) >= opcOverlapLazyEntryThreshold {
			needPrescan = true
		} else if overlapLimit > 0 {
			half := overlapLimit / opcOverlapLazyDecompRatioDiv
			if half <= 0 {
				half = 1
			}
			if decompPeak >= half || e.uncompSize >= uint64(half) {
				needPrescan = true
			}
		}
	}
	t.mu.Unlock()
	if needPrescan {
		t.ensurePrescan()
		return t.isOverlapped(partKey)
	}
	return false
}

// prescanFast 基于高速只读ZIP容器一次性扫描全部非目录条目物理压缩区间并构建重叠条目集合
// 入参: fz 高速只读ZIP读取器, rawSize 底层ZIP物理总字节数
func (t *opcOverlapTracker) prescanFast(fz *opcFastZipReader, rawSize int64) {
	if t == nil {
		return
	}
	if fz == nil || len(fz.entries) == 0 {
		t.mu.Lock()
		t.prescanned = true
		t.pendingFastZip = nil
		t.mu.Unlock()
		return
	}
	type scanEntry struct {
		partKey string
		start   int64
		end     int64
		idx     int
	}
	items := make([]scanEntry, 0, len(fz.entries))
	for i := range fz.entries {
		e := fz.entries[i]
		if e.isDir {
			continue
		}
		off, err := fz.dataOffset(i)
		if err != nil || off < 0 {
			continue
		}
		span := e.compSize
		if rawSize > 0 && span > uint64(rawSize) {
			span = uint64(rawSize)
		}
		if span == 0 {
			span = 1
		}
		end := int64(math.MaxInt64)
		if span <= uint64(math.MaxInt64-off) {
			end = off + int64(span)
		}
		key := fz.key(i)
		items = append(items, scanEntry{partKey: key, start: off, end: end, idx: i})
	}
	sort.Slice(items, func(i, j int) bool {
		if items[i].start != items[j].start {
			return items[i].start < items[j].start
		}
		return items[i].end > items[j].end
	})
	t.mu.Lock()
	defer t.mu.Unlock()
	if t.prescanned {
		return
	}
	t.seenKeys = make(map[string]opcOverlapRange, len(items))
	t.ranges = make([]opcOverlapRange, 0, len(items))
	var maxEnd int64
	var maxItem *scanEntry
	for i := range items {
		it := &items[i]
		rng := opcOverlapRange{partKey: it.partKey, start: it.start, end: it.end}
		if maxItem != nil && it.start < maxEnd && (it.partKey != maxItem.partKey || it.idx != maxItem.idx) {
			t.detected = true
			if t.overlappedKeys == nil {
				t.overlappedKeys = make(map[string]bool)
			}
			if maxItem.partKey != "" {
				t.overlappedKeys[maxItem.partKey] = true
			}
			if it.partKey != "" {
				t.overlappedKeys[it.partKey] = true
			}
		}
		if it.end > maxEnd {
			maxEnd = it.end
			maxItem = it
		}
		if it.partKey != "" {
			t.seenKeys[it.partKey] = rng
		}
		t.ranges = append(t.ranges, rng)
	}
	t.maxEnd = maxEnd
	t.prescanned = true
	t.pendingFastZip = nil
}

// recordFast 登记单个高速只读ZIP条目的物理数据偏移区间并检测重叠放大攻击
// 入参: partKey 规范化部件键, fz 高速只读ZIP读取器, idx 条目下标, rawSize 底层ZIP物理总字节数
// 返回: bool 是否检测到不同条目物理数据区间重叠
func (t *opcOverlapTracker) recordFast(partKey string, fz *opcFastZipReader, idx int, rawSize int64) bool {
	if t == nil || fz == nil || idx < 0 || idx >= len(fz.entries) {
		return false
	}
	off, err := fz.dataOffset(idx)
	if err != nil || off < 0 {
		return false
	}
	span := fz.entries[idx].compSize
	if rawSize > 0 && span > uint64(rawSize) {
		span = uint64(rawSize)
	}
	if span == 0 {
		span = 1
	}
	end := int64(math.MaxInt64)
	if span <= uint64(math.MaxInt64-off) {
		end = off + int64(span)
	}
	t.mu.Lock()
	defer t.mu.Unlock()
	if t.seenKeys != nil {
		if _, exists := t.seenKeys[partKey]; exists {
			return t.detected || (t.overlappedKeys != nil && t.overlappedKeys[partKey])
		}
	} else {
		t.seenKeys = make(map[string]opcOverlapRange)
	}
	rng := opcOverlapRange{partKey: partKey, start: off, end: end}
	if off < t.maxEnd {
		for _, prev := range t.ranges {
			if prev.partKey != partKey && off < prev.end && prev.start < end {
				t.detected = true
				if t.overlappedKeys == nil {
					t.overlappedKeys = make(map[string]bool)
				}
				t.overlappedKeys[prev.partKey] = true
				t.overlappedKeys[partKey] = true
				break
			}
		}
	}
	if end > t.maxEnd {
		t.maxEnd = end
	}
	t.seenKeys[partKey] = rng
	t.ranges = append(t.ranges, rng)
	return t.detected
}

// checkForRead 在部件读取前执行增量record并在访问规模或累计解压接近阈值时按需触发全量prescan
// 入参: partKey 规范化部件键, f 源ZIP条目, rawSize 底层ZIP物理总字节数, decompPeak 当前包累计解压高水位峰值, overlapLimit 重叠防放大上限
// 返回: bool 是否命中物理区间重叠风险
func (t *opcOverlapTracker) checkForRead(partKey string, f *zip.File, rawSize int64, decompPeak int64, overlapLimit int64) bool {
	if t == nil || f == nil {
		return false
	}
	if t.isOverlapped(partKey) {
		return true
	}
	if t.record(partKey, f, rawSize) {
		return true
	}
	t.mu.Lock()
	needPrescan := false
	if !t.prescanned && t.pendingFastZip != nil {
		if len(t.seenKeys) >= opcOverlapLazyEntryThreshold {
			needPrescan = true
		} else if overlapLimit > 0 {
			half := overlapLimit / opcOverlapLazyDecompRatioDiv
			if half <= 0 {
				half = 1
			}
			if decompPeak >= half || f.UncompressedSize64 >= uint64(half) {
				needPrescan = true
			}
		}
	}
	t.mu.Unlock()
	if needPrescan {
		t.ensurePrescan()
		return t.isOverlapped(partKey)
	}
	return false
}

// isOverlapped 判断指定部件或当前OPC包是否已命中预扫描物理压缩数据重叠集合
// 入参: partKey 规范化部件键
// 返回: bool 是否处于重叠放大风险集合中
func (t *opcOverlapTracker) isOverlapped(partKey string) bool {
	if t == nil {
		return false
	}
	t.mu.Lock()
	defer t.mu.Unlock()
	if t.detected {
		return true
	}
	return t.overlappedKeys != nil && t.overlappedKeys[partKey]
}

// record 登记单个ZIP条目的物理数据偏移区间并判断该包是否存在不同条目重叠引用同一物理区间的放大攻击
// 入参: partKey 规范化部件键, f 源ZIP条目, rawSize 底层ZIP物理总字节数
// 返回: bool 是否检测到不同条目物理数据区间重叠
func (t *opcOverlapTracker) record(partKey string, f *zip.File, rawSize int64) bool {
	if t == nil || f == nil {
		return false
	}
	off, err := f.DataOffset()
	if err != nil || off < 0 {
		return false
	}
	span := f.CompressedSize64
	if rawSize > 0 && span > uint64(rawSize) {
		span = uint64(rawSize)
	}
	if span == 0 {
		span = 1
	}
	end := int64(math.MaxInt64)
	if span <= uint64(math.MaxInt64-off) {
		end = off + int64(span)
	}
	t.mu.Lock()
	defer t.mu.Unlock()
	if t.seenKeys != nil {
		if _, exists := t.seenKeys[partKey]; exists {
			return t.detected || (t.overlappedKeys != nil && t.overlappedKeys[partKey])
		}
	} else {
		t.seenKeys = make(map[string]opcOverlapRange)
	}
	rng := opcOverlapRange{partKey: partKey, start: off, end: end}
	if off < t.maxEnd {
		for _, prev := range t.ranges {
			if prev.partKey != partKey && off < prev.end && prev.start < end {
				t.detected = true
				if t.overlappedKeys == nil {
					t.overlappedKeys = make(map[string]bool)
				}
				t.overlappedKeys[prev.partKey] = true
				t.overlappedKeys[partKey] = true
				break
			}
		}
	}
	if end > t.maxEnd {
		t.maxEnd = end
	}
	t.seenKeys[partKey] = rng
	t.ranges = append(t.ranges, rng)
	return t.detected
}

// Read 从受限OPC解压流并发安全读取字节并在超出单部件或跨独特部件峰值上限时立即中止返回错误
// 入参: b 目标接收缓冲区
// 返回: int 实际读取字节数, error 读取、关闭、超限或EOF错误
func (l *opcLimitedReadCloser) Read(b []byte) (int, error) {
	l.mu.Lock()
	defer l.mu.Unlock()
	if l.closed || l.rc == nil {
		return 0, os.ErrClosed
	}
	if l.exceededErr != nil {
		return 0, l.exceededErr
	}
	if len(b) == 0 {
		return l.rc.Read(b)
	}
	maxAllowed := int64(len(b))
	if l.hasPartLimit {
		rem := l.partLimit - l.readSoFar
		if rem < 0 {
			rem = 0
		}
		if rem < maxAllowed {
			maxAllowed = rem
		}
	}
	if l.total != nil && l.total.limit > 0 {
		if rem := l.total.remaining(l.partKey, l.readSoFar); rem < maxAllowed {
			maxAllowed = rem
		}
	}
	if l.extraTotal != nil && l.extraTotal.limit > 0 {
		if rem := l.extraTotal.remaining(l.partKey, l.readSoFar); rem < maxAllowed {
			maxAllowed = rem
		}
	}
	if l.thirdTotal != nil && l.thirdTotal.limit > 0 {
		if rem := l.thirdTotal.remaining(l.partKey, l.readSoFar); rem < maxAllowed {
			maxAllowed = rem
		}
	}
	if l.lazyOverlapDet != nil && l.lazyOverlapTracker != nil && l.lazyOverlapTracker.limit > 0 {
		if rem := l.lazyOverlapTracker.remaining(l.partKey, l.readSoFar); rem < maxAllowed {
			maxAllowed = rem
		}
	}
	readCap := int64(len(b))
	if maxAllowed < readCap {
		readCap = maxAllowed + 1
	}
	n, err := l.rc.Read(b[:readCap])
	if n > 0 {
		nextRead := l.readSoFar + int64(n)
		if l.hasPartLimit && nextRead > l.partLimit {
			l.exceededErr = fmt.Errorf("%w: opc part decompressed size exceeds limit %d", ErrLimitExceeded, l.partLimit)
			return 0, l.exceededErr
		}
		if l.lazyOverlapDet != nil && l.lazyOverlapTracker != nil && l.lazyOverlapTracker.limit > 0 {
			triggerAt := l.lazyOverlapTracker.limit / opcOverlapLazyDecompRatioDiv
			if triggerAt <= 0 {
				triggerAt = 1
			}
			if nextRead >= triggerAt {
				det := l.lazyOverlapDet
				tr := l.lazyOverlapTracker
				l.lazyOverlapDet = nil
				l.lazyOverlapTracker = nil
				det.ensurePrescan()
				if det.isOverlapped(l.partKey) {
					if l.extraTotal == nil {
						l.extraTotal = tr
					} else if l.thirdTotal == nil {
						l.thirdTotal = tr
					} else if aerr := tr.advance(l.partKey, nextRead); aerr != nil {
						l.exceededErr = aerr
						return 0, l.exceededErr
					}
				}
			}
		}
		if l.thirdTotal != nil {
			if aerr := l.thirdTotal.advance(l.partKey, nextRead); aerr != nil {
				l.exceededErr = aerr
				return 0, l.exceededErr
			}
		}
		if l.extraTotal != nil {
			if aerr := l.extraTotal.advance(l.partKey, nextRead); aerr != nil {
				l.exceededErr = aerr
				return 0, l.exceededErr
			}
		}
		if l.total != nil {
			if aerr := l.total.advance(l.partKey, nextRead); aerr != nil {
				l.exceededErr = aerr
				return 0, l.exceededErr
			}
		}
		l.readSoFar = nextRead
	}
	return n, err
}

// Close 并发安全且幂等地关闭底层OPC解压流
// 返回: error 关闭错误
func (l *opcLimitedReadCloser) Close() error {
	l.mu.Lock()
	if l.closed {
		l.mu.Unlock()
		return nil
	}
	l.closed = true
	rc := l.rc
	l.rc = nil
	l.mu.Unlock()
	if rc == nil {
		return nil
	}
	return rc.Close()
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

// entryCount 返回只读OPC容器的唯一部件条目数
// 返回: int 部件条目数
func (p *opcPackage) entryCount() int {
	if p == nil {
		return 0
	}
	if p.files != nil {
		return len(p.files)
	}
	if p.fastZip != nil {
		return len(p.fastZip.entries)
	}
	return 0
}

// snapshotLimits 从源OPC容器还原用于重建独立内存快照的完整ContainerLimits配置
// 返回: ContainerLimits 还原后的容器安全限额
func (p *opcPackage) snapshotLimits() ContainerLimits {
	if p == nil {
		return ContainerLimits{}
	}
	lim := p.rawLimits
	if p.rawMaxEntries != 0 {
		lim.MaxEntries = p.rawMaxEntries
	}
	if p.rawMaxPartBytes != 0 {
		lim.MaxPartBytes = p.rawMaxPartBytes
	} else if lim.MaxPartBytes == 0 && p.maxPartBytes == 0 {
		lim.MaxPartBytes = -1
	} else if lim.MaxPartBytes == 0 && p.maxPartBytes != opcMaxPartBytes {
		lim.MaxPartBytes = p.maxPartBytes
	}
	if lim.MaxTotalBytes == 0 {
		if p.maxTotalBytes == 0 {
			lim.MaxTotalBytes = -1
		} else if p.hasExplicitMaxTotal {
			lim.MaxTotalBytes = p.maxTotalBytes
		}
	}
	if p.maxStreamBytes < 0 {
		lim.MaxStreamPartBytes = -1
	} else if p.maxStreamBytes > 0 {
		lim.MaxStreamPartBytes = p.maxStreamBytes
	}
	if lim.MaxRelsBytes == 0 {
		if p.maxRelsBytes == 0 {
			lim.MaxRelsBytes = -1
		} else if p.maxRelsBytes != opcMaxRelsBytes {
			lim.MaxRelsBytes = p.maxRelsBytes
		}
	}
	if p.maxDepth != 0 {
		lim.MaxDepth = p.maxDepth
	}
	return lim
}

// resolvePartKey 按与openOPCWithLimits及extractOPCSignedPartURI一致的规范键规则匹配包内唯一物理ZIP条目
// 入参: name 原始或相对解析后的部件路径
// 返回: string 命中的规范键, bool 是否存在于包内
func (p *opcPackage) resolvePartKey(name string) (string, bool) {
	if p == nil || name == "" {
		return "", false
	}
	checkKey := func(k string) bool {
		if k == "" {
			return false
		}
		if p.files != nil {
			_, ok := p.files[k]
			return ok
		}
		if p.fastZip != nil {
			_, ok := p.fastZip.lookup(k)
			return ok
		}
		return false
	}
	if norm := normalizeOPCPartName(name); checkKey(norm) {
		return norm, true
	}
	if canon := canonicalOPCPartKey(name); checkKey(canon) {
		return canon, true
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

// partNames 返回OPC容器内去重排序后的全部非目录部件路径列表
// 返回: []string 排序后的部件路径列表
func (p *opcPackage) partNames() []string {
	if p == nil {
		return nil
	}
	if p.fastZip != nil && p.files == nil {
		names := make([]string, 0, len(p.fastZip.entries))
		for _, slot := range p.fastZip.slots {
			if slot == 0 {
				continue
			}
			fidx := int(slot - 1)
			if p.fastZip.entries[fidx].isDir {
				continue
			}
			raw := p.fastZip.rawName(fidx)
			if strings.HasSuffix(raw, "/") || strings.HasSuffix(raw, "\\") {
				continue
			}
			if cleaned := cleanOPCCanonPartPath(raw); cleaned != "" {
				names = append(names, cleaned)
			}
		}
		sort.Strings(names)
		return names
	}
	names := make([]string, 0, len(p.files))
	for _, f := range p.files {
		if f == nil || f.FileInfo().IsDir() || strings.HasSuffix(f.Name, "/") || strings.HasSuffix(f.Name, "\\") {
			continue
		}
		if cleaned := cleanOPCCanonPartPath(f.Name); cleaned != "" {
			names = append(names, cleaned)
		}
	}
	sort.Strings(names)
	return names
}

// allRelsPartPaths 返回OPC容器内去重排序后的全部.rels关系部件路径列表
// 返回: []string 排序后的关系部件路径列表
func (p *opcPackage) allRelsPartPaths() []string {
	if p == nil {
		return nil
	}
	var out []string
	for _, name := range p.partNames() {
		if strings.HasSuffix(strings.ToLower(name), ".rels") {
			out = append(out, name)
		}
	}
	return out
}

// listParts 返回排好序的全部非目录、非[Content_Types].xml、非.rels业务部件路径列表
// 返回: []string 过滤并排序后的业务部件路径列表
func (p *opcPackage) listParts() []string {
	if p == nil {
		return nil
	}
	if p.fastZip != nil && p.files == nil {
		names := make([]string, 0, len(p.fastZip.entries))
		for _, slot := range p.fastZip.slots {
			if slot == 0 {
				continue
			}
			fidx := int(slot - 1)
			if p.fastZip.entries[fidx].isDir {
				continue
			}
			raw := p.fastZip.rawName(fidx)
			if strings.HasSuffix(raw, "/") || strings.HasSuffix(raw, "\\") {
				continue
			}
			cleaned := cleanOPCCanonPartPath(raw)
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
	names := make([]string, 0, len(p.files))
	for _, f := range p.files {
		if f == nil || f.FileInfo().IsDir() || strings.HasSuffix(f.Name, "/") || strings.HasSuffix(f.Name, "\\") {
			continue
		}
		cleaned := cleanOPCCanonPartPath(f.Name)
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

// fastUncompOverride 返回兼容层zip.File可能被外部显式修改后的未压缩长度覆盖值
// 入参: key 规范化部件键, fidx fastZip条目下标
// 返回: uint64 覆盖的未压缩长度（未覆盖返回0）
func (p *opcPackage) fastUncompOverride(key string, fidx int) uint64 {
	if p == nil || p.files == nil || p.fastZip == nil || fidx < 0 || fidx >= len(p.fastZip.entries) {
		return 0
	}
	if f := p.files[key]; f != nil && f.UncompressedSize64 != p.fastZip.entries[fidx].uncompSize {
		return f.UncompressedSize64
	}
	return 0
}

// openPartByKey 按已定位的规范键打开纯流式只读解压流（优先走自研高速只读ZIP容器，Store零SectionReader直读，Deflate池化解压并绑定流式与重叠安全限额）
// 入参: key 已命中的规范键
// 返回: io.ReadCloser 部件只读解压流, error 查找或解压打开错误
func (p *opcPackage) openPartByKey(key string) (io.ReadCloser, error) {
	if p == nil {
		return nil, ErrPartNotFound
	}
	if p.fastZip != nil {
		if p.files != nil {
			if _, ok := p.files[key]; !ok {
				return nil, ErrPartNotFound
			}
		}
		if fidx, ok := p.fastZip.lookup(key); ok {
			overlapped := p.overlapDet.checkForReadFast(key, p.fastZip, fidx, p.rawSize, p.streamTracker.currentPeak(), p.overlapTracker.limit)
			rc, err := p.fastZip.open(fidx, p.fastUncompOverride(key, fidx))
			if err != nil {
				return nil, err
			}
			streamLimit := resolveStreamPartLimitForFastEntry(p.fastZip.entries[fidx], p.rawSize, p.maxStreamBytes)
			var total *opcDecompTracker
			var extraTotal *opcDecompTracker
			if p.maxStreamBytes >= 0 {
				total = &p.streamTracker
				if overlapped {
					extraTotal = &p.overlapTracker
				}
			}
			wrapped := newOPCLimitedReadCloser(rc, key, streamLimit, total, extraTotal)
			if !overlapped && p.maxStreamBytes >= 0 && p.overlapTracker.limit > 0 && !p.overlapDet.isPrescanned() {
				if limRC, ok := wrapped.(*opcLimitedReadCloser); ok {
					limRC.lazyOverlapDet = &p.overlapDet
					limRC.lazyOverlapTracker = &p.overlapTracker
				}
			}
			return wrapped, nil
		}
	}
	f, ok := p.files[key]
	if !ok || f == nil {
		return nil, ErrPartNotFound
	}
	overlapped := p.overlapDet.checkForRead(key, f, p.rawSize, p.streamTracker.currentPeak(), p.overlapTracker.limit)
	rc, err := f.Open()
	if err != nil {
		return nil, err
	}
	streamLimit := resolveStreamPartLimit(f, p.rawSize, p.maxStreamBytes)
	var total *opcDecompTracker
	var extraTotal *opcDecompTracker
	if p.maxStreamBytes >= 0 {
		total = &p.streamTracker
		if overlapped {
			extraTotal = &p.overlapTracker
		}
	}
	wrapped := newOPCLimitedReadCloser(rc, key, streamLimit, total, extraTotal)
	if !overlapped && p.maxStreamBytes >= 0 && p.overlapTracker.limit > 0 && !p.overlapDet.isPrescanned() {
		if limRC, ok := wrapped.(*opcLimitedReadCloser); ok {
			limRC.lazyOverlapDet = &p.overlapDet
			limRC.lazyOverlapTracker = &p.overlapTracker
		}
	}
	return wrapped, nil
}

// openPart 打开指定路径部件的纯流式只读解压流（接入包级共享流式预算与预扫描重叠偏移放大防护）
// 入参: name 部件路径
// 返回: io.ReadCloser 部件只读解压流, error 查找或解压打开错误
func (p *opcPackage) openPart(name string) (io.ReadCloser, error) {
	key, ok := p.resolvePartKey(name)
	if !ok {
		return nil, ErrPartNotFound
	}
	return p.openPartByKey(key)
}

// openPartExact 按已解码规范化路径精确打开对应物理ZIP条目（供验签侧使用，绝不执行二次百分号解码）
// 入参: partPath 经extractOPCSignedPartURI解码规范化后的部件路径
// 返回: io.ReadCloser 部件只读解压流, error 查找或解压打开错误
func (p *opcPackage) openPartExact(partPath string) (io.ReadCloser, error) {
	key := normalizeOPCPartName(partPath)
	if key == "" {
		return nil, ErrPartNotFound
	}
	return p.openPartByKey(key)
}

// overlapTrackerForFast 检测高速只读ZIP条目是否处于重叠偏移风险集合并在启用限额时返回重叠解压追踪器
// 入参: key 规范化部件键, fz 高速只读ZIP读取器, idx 条目下标
// 返回: *opcDecompTracker 重叠解压上限追踪器，无重叠或禁用限额时返回nil
func (p *opcPackage) overlapTrackerForFast(key string, fz *opcFastZipReader, idx int) *opcDecompTracker {
	if p == nil || fz == nil || idx < 0 || idx >= len(fz.entries) {
		return nil
	}
	overlapped := p.overlapDet.checkForReadFast(key, fz, idx, p.rawSize, p.totalTracker.currentPeak(), p.overlapTracker.limit)
	if !overlapped || p.overlapTracker.limit <= 0 {
		return nil
	}
	if p.maxStreamBytes < 0 && p.maxTotalBytes < 0 {
		return nil
	}
	return &p.overlapTracker
}

// overlapTrackerFor 检测指定物理ZIP条目是否处于重叠偏移风险集合并在启用限额时返回重叠解压追踪器
// 入参: key 规范化部件键, f 源ZIP条目指针
// 返回: *opcDecompTracker 重叠解压上限追踪器，无重叠或禁用限额时返回nil
func (p *opcPackage) overlapTrackerFor(key string, f *zip.File) *opcDecompTracker {
	if p == nil || f == nil {
		return nil
	}
	overlapped := p.overlapDet.checkForRead(key, f, p.rawSize, p.totalTracker.currentPeak(), p.overlapTracker.limit)
	if !overlapped || p.overlapTracker.limit <= 0 {
		return nil
	}
	if p.maxStreamBytes < 0 && p.maxTotalBytes < 0 {
		return nil
	}
	return &p.overlapTracker
}

// lazyOverlapFor 返回全量读取路径在尚未触发全量prescan时所需的惰性重叠检测器与上限追踪器
// 入参: ovTracker 已确定的重叠追踪器（非nil时无需再惰性检测）
// 返回: *opcOverlapTracker 惰性重叠检测器, *opcDecompTracker 重叠解压上限追踪器
func (p *opcPackage) lazyOverlapFor(ovTracker *opcDecompTracker) (*opcOverlapTracker, *opcDecompTracker) {
	if p == nil || ovTracker != nil || p.overlapTracker.limit <= 0 || (p.maxStreamBytes < 0 && p.maxTotalBytes < 0) || p.overlapDet.isPrescanned() {
		return nil, nil
	}
	return &p.overlapDet, &p.overlapTracker
}

// readPartExact 按已解码规范化路径精确读取对应物理ZIP条目完整内容（供验签侧使用，绝不执行二次百分号解码，接入重叠ZIP炸弹检测）
// 入参: partPath 经extractOPCSignedPartURI解码规范化后的部件路径
// 返回: []byte 部件完整字节内容, error 查找、超限或读取错误
func (p *opcPackage) readPartExact(partPath string) ([]byte, error) {
	key := normalizeOPCPartName(partPath)
	if key == "" {
		return nil, ErrPartNotFound
	}
	if p.fastZip != nil {
		if p.files != nil {
			if _, ok := p.files[key]; !ok {
				return nil, ErrPartNotFound
			}
		}
		if fidx, ok := p.fastZip.lookup(key); ok {
			ov := p.overlapTrackerForFast(key, p.fastZip, fidx)
			lazyDet, lazyTr := p.lazyOverlapFor(ov)
			return p.fastZip.readEntryBytesBounded(fidx, p.fastUncompOverride(key, fidx), key, p.maxPartBytes, &p.totalTracker, ov, nil, lazyDet, lazyTr)
		}
	}
	f, ok := p.files[key]
	if !ok || f == nil {
		return nil, ErrPartNotFound
	}
	ov := p.overlapTrackerFor(key, f)
	lazyDet, lazyTr := p.lazyOverlapFor(ov)
	return readOPCZipFileBoundedLazy(f, key, p.maxPartBytes, &p.totalTracker, ov, nil, lazyDet, lazyTr)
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

// readPart 读取指定路径部件的完整字节内容（兼容#fragment剥离与%XX百分号解码），优先走自研高速只读ZIP引擎并按单部件、总量与重叠ZIP防放大上限保护
// 入参: name 部件路径
// 返回: []byte 部件完整字节内容, error 查找、超限或读取错误
func (p *opcPackage) readPart(name string) ([]byte, error) {
	key, ok := p.resolvePartKey(name)
	if !ok {
		return nil, ErrPartNotFound
	}
	if p.fastZip != nil {
		if fidx, fok := p.fastZip.lookup(key); fok {
			ov := p.overlapTrackerForFast(key, p.fastZip, fidx)
			lazyDet, lazyTr := p.lazyOverlapFor(ov)
			return p.fastZip.readEntryBytesBounded(fidx, p.fastUncompOverride(key, fidx), key, p.maxPartBytes, &p.totalTracker, ov, nil, lazyDet, lazyTr)
		}
	}
	f := p.files[key]
	ov := p.overlapTrackerFor(key, f)
	lazyDet, lazyTr := p.lazyOverlapFor(ov)
	return readOPCZipFileBoundedLazy(f, key, p.maxPartBytes, &p.totalTracker, ov, nil, lazyDet, lazyTr)
}

// readXMLPartMCE 读取指定XML部件并执行ECMA-376 Part 3 MCE预处理（不含MCE声明时零分配直通）
// 入参: name 部件路径, opts 可选MCE配置项
// 返回: []byte 预处理后的XML字节切片, error 查找、超限、读取或MCE校验错误
func (p *opcPackage) readXMLPartMCE(name string, opts ...mceOption) ([]byte, error) {
	data, err := p.readPart(name)
	if err != nil {
		return nil, err
	}
	if p != nil && p.maxDepth != 0 {
		allOpts := make([]mceOption, 0, len(opts)+1)
		allOpts = append(allOpts, mceWithMaxDepth(p.maxDepth))
		allOpts = append(allOpts, opts...)
		return preprocessMCEXML(data, allOpts...)
	}
	return preprocessMCEXML(data, opts...)
}

// openXMLPartMCE 打开指定XML部件并返回带前导窥视零开销旁路的流式ECMA-376 Part 3 MCE过滤读取器
// 入参: name 部件路径, opts 可选MCE配置项
// 返回: io.ReadCloser 流式MCE过滤或零开销直通读取器, error 查找或打开错误
func (p *opcPackage) openXMLPartMCE(name string, opts ...mceOption) (io.ReadCloser, error) {
	rc, err := p.openPart(name)
	if err != nil {
		return nil, err
	}
	var allOpts []mceOption
	if p != nil && (p.maxDepth != 0 || p.rawMaxPartBytes != 0 || p.maxStreamBytes != 0) {
		allOpts = make([]mceOption, 0, len(opts)+2)
		if p.maxDepth != 0 {
			allOpts = append(allOpts, mceWithMaxDepth(p.maxDepth))
		}
		if effBufLim := resolveStreamXMLBufferLimit(p.rawMaxPartBytes, p.maxStreamBytes); effBufLim < 0 {
			allOpts = append(allOpts, mceWithMaxTokenBuf(-1))
		} else if effBufLim > 0 {
			allOpts = append(allOpts, mceWithMaxTokenBuf(effBufLim))
		}
		allOpts = append(allOpts, opts...)
	} else {
		allOpts = opts
	}
	if p == nil || !p.strict {
		return newMCEBypassReadCloser(rc, allOpts...), nil
	}
	return newMCEXMLReadCloser(rc, allOpts...), nil
}

// c14nNodeLimitArg 返回当前OPC容器生效的C14N节点数上限参数（-1不限，0沿用默认上限）
// 返回: int 传给C14N与关系变换函数的节点数上限参数
func (p *opcPackage) c14nNodeLimitArg() int {
	if p != nil && (p.rawMaxPartBytes < 0 || p.maxDepth < 0 || p.maxPartBytes == 0 || p.maxTotalBytes == 0 || p.rawMaxEntries < 0) {
		return -1
	}
	return 0
}

// xadesMaxTimestampTokensLimit 返回当前OPC容器生效的XAdES时间戳令牌个数上限（0表示不限）
// 返回: int 允许校验的最大时间戳令牌数
func (p *opcPackage) xadesMaxTimestampTokensLimit() int {
	if p != nil && (p.rawMaxPartBytes < 0 || p.maxDepth < 0 || p.maxPartBytes == 0 || p.maxTotalBytes == 0 || p.rawMaxEntries < 0) {
		return 0
	}
	return xadesMaxTimestampTokens
}

// readRelsPart 按关系部件跨独特部件峰值、单部件与重叠ZIP防放大上限读取指定.rels部件字节内容
// 入参: name 关系部件路径
// 返回: []byte 关系部件完整字节内容, error 查找、超限或读取错误
func (p *opcPackage) readRelsPart(name string) ([]byte, error) {
	key, ok := p.resolvePartKey(name)
	if !ok {
		return nil, ErrPartNotFound
	}
	partLimit := p.maxPartBytes
	if p.maxRelsBytes > 0 && (partLimit <= 0 || p.maxRelsBytes < partLimit) {
		partLimit = p.maxRelsBytes
	}
	if p.fastZip != nil {
		if fidx, fok := p.fastZip.lookup(key); fok {
			ov := p.overlapTrackerForFast(key, p.fastZip, fidx)
			lazyDet, lazyTr := p.lazyOverlapFor(ov)
			return p.fastZip.readEntryBytesBounded(fidx, p.fastUncompOverride(key, fidx), key, partLimit, &p.totalTracker, &p.relsTracker, ov, lazyDet, lazyTr)
		}
	}
	f := p.files[key]
	ov := p.overlapTrackerFor(key, f)
	lazyDet, lazyTr := p.lazyOverlapFor(ov)
	return readOPCZipFileBoundedLazy(f, key, partLimit, &p.totalTracker, &p.relsTracker, ov, lazyDet, lazyTr)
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
		sc := acquireXMLScannerWithDepth(data, p.maxDepth)
		defer releaseXMLScanner(sc)
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			if sc.isLocal("Override") {
				rawPN := sc.attrValue("PartName")
				pn := canonicalOPCPartKey(rawPN)
				if pn == "" {
					pn = normalizeOPCPartName(rawPN)
				}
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
		if sc.strictErr != nil {
			p.warn("opc", "malformedXML", "[Content_Types].xml", sc.strictErr.Error())
		}
	})
}

// contentType 查询指定部件的MIME内容类型
// 入参: part 部件路径
// 返回: string MIME内容类型
func (p *opcPackage) contentType(part string) string {
	p.ensureContentTypes()
	norm := canonicalOPCPartKey(part)
	if norm == "" {
		norm = normalizeOPCPartName(part)
	}
	if key, ok := p.resolvePartKey(part); ok {
		norm = key
	}
	if ct, ok := p.contentTypes[norm]; ok {
		return ct
	}
	if rawNorm := normalizeOPCPartName(part); rawNorm != norm {
		if ct, ok := p.contentTypes[rawNorm]; ok {
			return ct
		}
	}
	ext := strings.TrimPrefix(path.Ext(norm), ".")
	return p.defaultTypes[ext]
}

// mainPartPath 定位OPC容器的主文档部件路径（兼容Transitional、Strict与独立.sldx/.sldm幻灯片）
// 返回: string 主文档部件规范路径，未找到返回空串
func (p *opcPackage) mainPartPath() string {
	if p == nil {
		return ""
	}
	if rel, ok := p.firstRelByType("", relTypeOfficeDocument); ok && !strings.EqualFold(rel.TargetMode, "External") {
		if target := p.resolveTarget("", rel.Target); target != "" && p.hasPart(target) {
			return target
		}
	}
	if rel, ok := p.firstRelByType("", relTypeSlide); ok && !strings.EqualFold(rel.TargetMode, "External") {
		if target := p.resolveTarget("", rel.Target); target != "" && p.hasPart(target) {
			return target
		}
	}
	p.ensureContentTypes()
	var slideFallback string
	var keys []string
	for k := range p.contentTypes {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	for _, k := range keys {
		if !p.hasPart(k) {
			continue
		}
		ct := p.contentTypes[k]
		if formatFromContentType(ct) == "" {
			continue
		}
		if strings.Contains(strings.ToLower(ct), "presentationml.slide+xml") {
			if slideFallback == "" {
				slideFallback = k
			}
			continue
		}
		return k
	}
	for _, cand := range []string{"word/document.xml", "xl/workbook.xml", "ppt/presentation.xml"} {
		if p.hasPart(cand) {
			return cand
		}
	}
	if slideFallback != "" && p.hasPart(slideFallback) {
		return slideFallback
	}
	return ""
}

// detectFormat 根据[Content_Types].xml与根关系识别docx/xlsx/pptx格式并校验主文档部件真实存在以防空壳伪造
// 返回: string 识别到的文档格式标识
func (p *opcPackage) detectFormat() string {
	if p == nil {
		return ""
	}
	if mainPart := p.mainPartPath(); mainPart != "" && p.hasPart(mainPart) {
		if f := formatFromContentType(p.contentType(mainPart)); f != "" {
			return f
		}
		switch {
		case strings.HasPrefix(mainPart, "word/"):
			return FormatDOCX
		case strings.HasPrefix(mainPart, "xl/"):
			return FormatXLSX
		case strings.HasPrefix(mainPart, "ppt/"):
			return FormatPPTX
		}
	}
	p.ensureContentTypes()
	var slideFormat string
	keys := make([]string, 0, len(p.contentTypes))
	for k := range p.contentTypes {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	for _, k := range keys {
		if !p.hasPart(k) {
			continue
		}
		ct := p.contentTypes[k]
		if f := formatFromContentType(ct); f != "" {
			if strings.Contains(strings.ToLower(ct), "presentationml.slide+xml") {
				slideFormat = f
				continue
			}
			return f
		}
	}
	if slideFormat != "" {
		return slideFormat
	}
	if rels, err := p.relsFor(""); err == nil {
		for _, r := range rels {
			if strings.EqualFold(r.TargetMode, "External") {
				continue
			}
			if matchRelType(r.Type, relTypeOfficeDocument) || matchRelType(r.Type, relTypeSlide) {
				target := p.resolveTarget("", r.Target)
				if target == "" || !p.hasPart(target) {
					continue
				}
				if f := formatFromContentType(p.contentType(target)); f != "" {
					return f
				}
				switch {
				case strings.HasPrefix(target, "word/"):
					return FormatDOCX
				case strings.HasPrefix(target, "xl/"):
					return FormatXLSX
				case strings.HasPrefix(target, "ppt/"):
					return FormatPPTX
				}
			}
		}
	}
	switch {
	case p.hasPart("word/document.xml"):
		return FormatDOCX
	case p.hasPart("xl/workbook.xml"):
		return FormatXLSX
	case p.hasPart("ppt/presentation.xml"):
		return FormatPPTX
	}
	return ""
}

// detectVariant 根据主文档部件内容类型与宏存在性识别规范化OOXML文档变体标识
// 返回: string 变体标识（document/template/macro/macroTemplate/show/macroShow/addin/slide/macroSlide）
func (p *opcPackage) detectVariant() string {
	if p == nil {
		return ""
	}
	if mainPart := p.mainPartPath(); mainPart != "" {
		if v := variantFromContentType(p.contentType(mainPart)); v != "" {
			if v == "slide" && p.hasMacros() {
				return "macroSlide"
			}
			return v
		}
	}
	p.ensureContentTypes()
	var slideVariant string
	var keys []string
	for k := range p.contentTypes {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	for _, k := range keys {
		if v := variantFromContentType(p.contentTypes[k]); v != "" {
			if v == "slide" {
				if slideVariant == "" {
					slideVariant = v
				}
				continue
			}
			return v
		}
	}
	if slideVariant != "" {
		if p.hasMacros() {
			return "macroSlide"
		}
		return slideVariant
	}
	if p.detectFormat() == "" {
		return ""
	}
	if p.hasMacros() {
		return "macro"
	}
	return "document"
}

// isStrictOOXML 检测OPC容器是否符合ISO/IEC 29500 Strict OOXML命名空间与一致性声明
// 返回: bool 是否为Strict OOXML文档
func (p *opcPackage) isStrictOOXML() bool {
	if p == nil {
		return false
	}
	p.strictOnce.Do(func() {
		if rels, err := p.relsFor(""); err == nil {
			for _, r := range rels {
				if strings.HasPrefix(strings.ToLower(r.Type), relPrefixStrict) || strings.Contains(strings.ToLower(r.Type), "purl.oclc.org/ooxml/") {
					p.isStrict = true
					return
				}
			}
		}
		mainPart := p.mainPartPath()
		if mainPart == "" {
			return
		}
		if mainRels, err := p.relsFor(mainPart); err == nil {
			for _, r := range mainRels {
				if strings.Contains(strings.ToLower(r.Type), "purl.oclc.org/ooxml/") {
					p.isStrict = true
					return
				}
			}
		}
		data, err := p.readPart(mainPart)
		if err != nil || len(data) == 0 {
			return
		}
		sc := newXMLScannerWithDepth(data, p.maxDepth)
		for sc.next() {
			if sc.kind != xmlStart && sc.kind != xmlSelfClose {
				continue
			}
			if strings.EqualFold(sc.attrValue("conformance"), "strict") {
				p.isStrict = true
				return
			}
			if strings.Contains(strings.ToLower(sc.namespaceURI()), "purl.oclc.org/ooxml/") {
				p.isStrict = true
				return
			}
			for _, a := range sc.attrs {
				if strings.Contains(strings.ToLower(string(a.value)), "purl.oclc.org/ooxml/") {
					p.isStrict = true
					return
				}
			}
			break
		}
	})
	return p.isStrict
}

// thumbnail 从OPC容器提取relTypeThumbnail缩略图原始字节与规范图像格式标识
// 返回: []byte 缩略图原始字节, string 规范图像格式标识, error 查找或读取错误
func (p *opcPackage) thumbnail() ([]byte, string, error) {
	if p == nil {
		return nil, "", ErrNotFound
	}
	var target string
	if rel, ok := p.firstRelByType("", relTypeThumbnail); ok && !strings.EqualFold(rel.TargetMode, "External") {
		cand := p.resolveTarget("", rel.Target)
		if cand != "" && p.hasPart(cand) {
			target = cand
		}
	}
	if target == "" {
		for _, cand := range opcThumbnailFallbackPaths() {
			if p.hasPart(cand) {
				target = cand
				break
			}
		}
	}
	if target == "" {
		return nil, "", ErrNotFound
	}
	data, err := p.readPart(target)
	if err != nil {
		return nil, "", err
	}
	if info, perr := baseimg.Probe(data); perr == nil && info.Format != "" {
		return data, info.Format, nil
	}
	ext, _ := detectMediaExtAndMIME(data, path.Ext(target))
	if ext == "jpg" {
		ext = "jpeg"
	} else if ext == "tif" {
		ext = "tiff"
	}
	return data, ext, nil
}

// sensitivityLabels 解析并合并OPC容器中来自customXml clbl:labelList与docProps/custom.xml的MIP敏感度标签
// 返回: []SensitivityLabel 敏感度标签列表, error 读取错误
func (p *opcPackage) sensitivityLabels() ([]SensitivityLabel, error) {
	if p == nil {
		return nil, nil
	}
	var fromCustomXML []SensitivityLabel
	parts, err := p.customXMLParts()
	if err != nil {
		return nil, err
	}
	for _, cp := range parts {
		parsed, perr := parseSensitivityLabelsFromCustomXMLStrictWithDepth(cp.Data, p.maxDepth)
		if perr != nil {
			return nil, perr
		}
		if len(parsed) > 0 {
			fromCustomXML = append(fromCustomXML, parsed...)
		}
	}
	props, err := p.propertiesStrict()
	if err != nil {
		return nil, err
	}
	fromProps := parseSensitivityLabelsFromCustomProps(props.Custom)
	return mergeSensitivityLabels(fromCustomXML, fromProps), nil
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
	data, err := p.readRelsPart(relsPath)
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
			return nil, fmt.Errorf("%w: invalid relationships part %q: %w", ErrUnsupportedFormat, relsPath, werr)
		}
	}
	sc := acquireXMLScannerWithDepth(data, p.maxDepth)
	defer releaseXMLScanner(sc)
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
				if !(strings.HasPrefix(rawTarget, "#") && key != "" && p.hasPart(key)) {
					resolved := p.resolveTarget(key, rawTarget)
					if rawTarget == "" || !p.hasPartResolved(resolved) {
						return nil, fmt.Errorf("%w: missing relationship target %q from %q", ErrPartNotFound, rawTarget, key)
					}
				}
			}
			if r.ID != "" {
				rels[r.ID] = r
				ordered = append(ordered, r)
			}
		}
	}
	if sc.strictErr != nil {
		return nil, sc.strictErr
	}
	p.relsMu.Lock()
	p.relsCache[key] = rels
	p.relsOrderCache[key] = ordered
	p.relsMu.Unlock()
	return rels, nil
}

// relByID 按关系ID查找指定部件的单个OPC关系条目
// 入参: part 源部件路径，空串表示根级关系, id 关系ID
// 返回: opcRel 命中的关系条目, bool 是否存在该关系
func (p *opcPackage) relByID(part, id string) (opcRel, bool) {
	if p == nil || id == "" {
		return opcRel{}, false
	}
	rels, err := p.relsFor(part)
	if err != nil {
		return opcRel{}, false
	}
	r, ok := rels[id]
	return r, ok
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

// resolveTarget 相对源部件路径解析目标路径，支持同文档#锚点、拒绝逃逸包根路径并统一剥离#fragment与解码%XX
// 入参: part 源部件路径, target 相对或绝对目标路径
// 返回: string 归一化后的目标部件路径
func (p *opcPackage) resolveTarget(part, target string) string {
	if target == "" || strings.IndexByte(target, 0) >= 0 {
		return ""
	}
	if target[0] == '#' {
		if part == "" {
			return ""
		}
		if key, ok := p.resolvePartKey(part); ok {
			return key
		}
		if canon := canonicalOPCPartKey(part); canon != "" {
			return canon
		}
		return normalizeOPCPartName(part)
	}
	if strings.ContainsRune(target, '\\') {
		target = strings.ReplaceAll(target, "\\", "/")
	}
	joined := target
	if target[0] != '/' {
		normPart := canonicalOPCPartKey(part)
		if normPart == "" {
			normPart = normalizeOPCPartName(part)
		}
		if normPart != "" {
			dir := path.Dir(normPart)
			if dir != "." && dir != "/" {
				joined = dir + "/" + target
			}
		}
	}
	if isOPCEscapingPath(joined) {
		return ""
	}
	if key, ok := p.resolvePartKey(joined); ok {
		return key
	}
	return canonicalOPCPartKey(joined)
}

// partOriginalName 返回目标部件在源ZIP包中保留原始大小写的规范路径
// 入参: name 目标部件路径
// 返回: string 保留源包大小写的规范路径
func (p *opcPackage) partOriginalName(name string) string {
	if p == nil || name == "" {
		return cleanOPCPartPath(name)
	}
	if key, ok := p.resolvePartKey(name); ok {
		if p.fastZip != nil {
			if fidx, fok := p.fastZip.lookup(key); fok {
				if canon := cleanOPCCanonPartPath(p.fastZip.rawName(fidx)); canon != "" {
					return canon
				}
			}
		}
		if p.files != nil {
			if zf := p.files[key]; zf != nil {
				if canon := cleanOPCCanonPartPath(zf.Name); canon != "" {
					return canon
				}
			}
		}
	}
	return cleanOPCPartPath(name)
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

// propertiesStrict 解析并缓存docProps/core.xml、docProps/app.xml与docProps/custom.xml文档元数据并传播读取、MCE校验与深度错误
// 返回: DocumentProperties 文档元数据属性, error 读取、MCE校验或超限错误
func (p *opcPackage) propertiesStrict() (DocumentProperties, error) {
	p.propsOnce.Do(func() {
		corePath := "docProps/core.xml"
		appPath := "docProps/app.xml"
		customPath := "docProps/custom.xml"
		hasCoreRel := false
		hasAppRel := false
		hasCustomRel := false
		if rels, err := p.partRelsList(""); err == nil {
			for _, r := range rels {
				cleaned := resolveSafeInternalPropTarget(r.Target, r.TargetMode)
				if cleaned == "" {
					continue
				}
				switch {
				case !hasCoreRel && matchRelType(r.Type, relTypeCoreProps):
					corePath = cleaned
					hasCoreRel = true
				case !hasAppRel && matchRelType(r.Type, relTypeExtProps):
					appPath = cleaned
					hasAppRel = true
				case !hasCustomRel && matchRelType(r.Type, relTypeCustomProps):
					customPath = cleaned
					hasCustomRel = true
				}
			}
		}
		if data, err := p.readPart(corePath); err == nil {
			if merr := parseCorePropsXMLStrictWithDepth(data, p.maxDepth, &p.props); merr != nil && p.propsErr == nil {
				p.propsErr = merr
				p.warn("opc", "mceError", corePath, merr.Error())
			}
		} else if !errors.Is(err, ErrPartNotFound) {
			if p.propsErr == nil {
				p.propsErr = err
			}
		} else if hasCoreRel {
			p.warn("opc", "missingPart", corePath, err.Error())
		}
		if data, err := p.readPart(appPath); err == nil {
			if merr := parseAppPropsXMLStrictWithDepth(data, p.maxDepth, &p.props); merr != nil && p.propsErr == nil {
				p.propsErr = merr
				p.warn("opc", "mceError", appPath, merr.Error())
			}
		} else if !errors.Is(err, ErrPartNotFound) {
			if p.propsErr == nil {
				p.propsErr = err
			}
		} else if hasAppRel {
			p.warn("opc", "missingPart", appPath, err.Error())
		}
		if data, err := p.readPart(customPath); err == nil {
			if custom, merr := parseCustomPropsXMLStrictWithDepth(data, p.maxDepth); merr != nil {
				if p.propsErr == nil {
					p.propsErr = merr
				}
				p.warn("opc", "mceError", customPath, merr.Error())
			} else {
				p.props.Custom = custom
			}
		} else if !errors.Is(err, ErrPartNotFound) {
			if p.propsErr == nil {
				p.propsErr = err
			}
		} else if hasCustomRel {
			p.warn("opc", "missingPart", customPath, err.Error())
		}
	})
	if p.propsErr != nil {
		return DocumentProperties{}, p.propsErr
	}
	return cloneDocProperties(p.props), nil
}

// hasPartResolved 判断归一化或百分号解码去片段后的OPC目标部件是否存在
// 入参: target 解析后的目标部件路径
// 返回: bool 目标部件是否存在于包内
func (p *opcPackage) hasPartResolved(target string) bool {
	_, ok := p.resolvePartKey(target)
	return ok
}

// validateStrict 按WithStrictValidation(true)严格校验重复ZIP条目、[Content_Types].xml、根主部件及全部内部关系目标完整性
// 返回: error 严格校验发现的结构或缺失部件错误
func (p *opcPackage) validateStrict() error {
	if len(p.duplicateEntries) > 0 {
		return fmt.Errorf("%w: duplicate or case-conflicting zip entry %q", ErrUnsupportedFormat, p.duplicateEntries[0])
	}
	ctData, err := p.readPart("[Content_Types].xml")
	if err != nil {
		if errors.Is(err, ErrPartNotFound) {
			return fmt.Errorf("%w: missing [Content_Types].xml", err)
		}
		return fmt.Errorf("read [Content_Types].xml: %w", err)
	}
	if err := checkOPCXMLWellFormed(ctData); err != nil {
		return fmt.Errorf("%w: invalid [Content_Types].xml: %w", ErrUnsupportedFormat, err)
	}
	sc := newXMLScannerWithDepth(ctData, p.maxDepth)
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
	if sc.strictErr != nil {
		return sc.strictErr
	}
	if !hasTypesRoot || !hasTypeEntry {
		return fmt.Errorf("%w: invalid [Content_Types].xml structure", ErrUnsupportedFormat)
	}
	rootRelsData, err := p.readPart("_rels/.rels")
	if err != nil {
		if errors.Is(err, ErrPartNotFound) {
			return fmt.Errorf("%w: missing _rels/.rels", err)
		}
		return fmt.Errorf("read _rels/.rels: %w", err)
	}
	if err := checkOPCXMLWellFormed(rootRelsData); err != nil {
		return fmt.Errorf("%w: invalid _rels/.rels: %w", ErrUnsupportedFormat, err)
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
		} else if matchRelType(r.Type, relTypeSlide) {
			if strings.EqualFold(r.TargetMode, "External") {
				return fmt.Errorf("%w: slide relationship cannot be external", ErrUnsupportedFormat)
			}
			target := p.resolveTarget("", r.Target)
			if !p.hasPartResolved(target) {
				return fmt.Errorf("%w: missing main slide part %q", ErrPartNotFound, r.Target)
			}
			v := variantFromContentType(p.contentType(target))
			if v == "slide" || v == "macroSlide" {
				hasMainDoc = true
			}
		}
	}
	if !hasMainDoc {
		return fmt.Errorf("%w: missing officeDocument root relationship", ErrUnsupportedFormat)
	}
	relsNames := p.allRelsPartPaths()
	for _, rp := range relsNames {
		data, rerr := p.readRelsPart(rp)
		if rerr != nil {
			return rerr
		}
		if werr := checkOPCXMLWellFormed(data); werr != nil {
			return fmt.Errorf("%w: invalid relationships part %q: %w", ErrUnsupportedFormat, rp, werr)
		}
		srcPart, ok := opcSourcePartFromRelsPath(rp)
		if !ok {
			continue
		}
		rsc := newXMLScannerWithDepth(data, p.maxDepth)
		for rsc.next() {
			if (rsc.kind != xmlStart && rsc.kind != xmlSelfClose) || !rsc.isLocal("Relationship") {
				continue
			}
			if strings.EqualFold(rsc.attrValue("TargetMode"), "External") {
				continue
			}
			rawTarget := strings.TrimSpace(rsc.attrValue("Target"))
			if strings.HasPrefix(rawTarget, "#") && srcPart != "" && p.hasPart(srcPart) {
				continue
			}
			resolved := p.resolveTarget(srcPart, rawTarget)
			if rawTarget == "" || !p.hasPartResolved(resolved) {
				return fmt.Errorf("%w: missing relationship target %q from %q", ErrPartNotFound, rawTarget, srcPart)
			}
		}
		if rsc.strictErr != nil {
			return rsc.strictErr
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
			if orig := p.partOriginalName(norm); orig != "" {
				seen[norm] = orig
			} else {
				seen[norm] = cleaned
			}
		}
	}
	for _, part := range p.partNames() {
		if isCustomXMLItemPath(part) {
			addCandidate(part)
		}
	}
	relSources := []string{""}
	if rootRels, err := p.relsFor(""); err == nil {
		for _, r := range rootRels {
			if (matchRelType(r.Type, relTypeOfficeDocument) || matchRelType(r.Type, relTypeSlide)) && !strings.EqualFold(r.TargetMode, "External") {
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
			if p.hasPart(resolved) {
				propsPath = p.partOriginalName(resolved)
			}
		}
		if propsPath == "" {
			base := path.Base(strings.ToLower(itemPath))
			if strings.HasPrefix(base, "item") && strings.HasSuffix(base, ".xml") {
				numStr := base[len("item") : len(base)-len(".xml")]
				cand := path.Dir(itemPath) + "/itemProps" + numStr + ".xml"
				if p.hasPart(cand) {
					propsPath = p.partOriginalName(cand)
				}
			}
		}
		if propsPath != "" {
			if pdata, perr := p.readPart(propsPath); perr == nil {
				itemID, uris, merr := parseCustomXMLPropsStrictWithDepth(pdata, p.maxDepth)
				if merr != nil {
					return nil, merr
				}
				part.ItemPropsPath = propsPath
				part.PropsXML = pdata
				part.ItemID = itemID
				part.SchemaURIs = uris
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
			if (matchRelType(r.Type, relTypeOfficeDocument) || matchRelType(r.Type, relTypeSlide)) && !strings.EqualFold(r.TargetMode, "External") {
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
	for _, rp := range p.allRelsPartPaths() {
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

// hasMacros 检测OPC容器是否包含VBA宏工程、Excel 4.0 XLM宏表/对话框表部件或启用宏的主文档内容类型
// 返回: bool 是否包含宏
func (p *opcPackage) hasMacros() bool {
	if p == nil {
		return false
	}
	if p.vbaProjectPartPath() != "" {
		return true
	}
	for _, part := range p.partNames() {
		if isOPCMacroPart(part) {
			return true
		}
	}
	p.ensureContentTypes()
	for _, ct := range p.contentTypes {
		if isOPCMacroContentType(ct) {
			return true
		}
	}
	for _, ct := range p.defaultTypes {
		if isOPCMacroContentType(ct) {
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
// 入参: ctx 取消上下文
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
	for _, rp := range p.allRelsPartPaths() {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		srcPart, ok := opcSourcePartFromRelsPath(rp)
		if !ok {
			continue
		}
		srcDisplay := "_rels/.rels"
		if srcPart != "" {
			if p.hasPart(srcPart) {
				srcDisplay = p.partOriginalName(srcPart)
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

// extractEmbeddings 跨DOCX/XLSX/PPTX提取OPC容器内的全部嵌入对象（oleObject/package关系及embeddings目录）
// 入参: ctx 取消上下文
// 返回: []EmbeddedObject 嵌入对象列表, error 读取或取消错误
func (p *opcPackage) extractEmbeddings(ctx context.Context) ([]EmbeddedObject, error) {
	if p == nil {
		return nil, nil
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	type embRef struct {
		sourcePart string
		relID      string
	}
	embRefs := make(map[string]embRef)
	for _, rp := range p.allRelsPartPaths() {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		srcPart, ok := opcSourcePartFromRelsPath(rp)
		if !ok {
			continue
		}
		srcDisplay := "_rels/.rels"
		if srcPart != "" {
			if p.hasPart(srcPart) {
				srcDisplay = p.partOriginalName(srcPart)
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
			lowType := strings.ToLower(r.Type)
			if !matchRelType(r.Type, relTypeOLEObject) && !matchRelType(r.Type, relTypePackage) && !strings.HasSuffix(lowType, "/oleobject") && !strings.HasSuffix(lowType, "/package") {
				continue
			}
			target := p.resolveTarget(srcPart, r.Target)
			if target == "" {
				continue
			}
			if _, exists := embRefs[target]; !exists {
				embRefs[target] = embRef{sourcePart: srcDisplay, relID: r.ID}
			}
		}
	}
	var out []EmbeddedObject
	for _, part := range p.listParts() {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		norm := normalizeOPCPartName(part)
		if norm == "" || p.isSignaturePart(norm) {
			continue
		}
		ref, byRel := embRefs[norm]
		inEmbDir := strings.HasPrefix(norm, "embeddings/") || strings.Contains(norm, "/embeddings/")
		if !byRel && !inEmbDir {
			continue
		}
		data, err := p.readPart(part)
		if err != nil {
			return nil, err
		}
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		ct := p.contentType(part)
		if ct == "" {
			if m := mediaMIMETypeByExt(strings.TrimPrefix(path.Ext(norm), ".")); m != "" {
				ct = m
			} else {
				ct = "application/octet-stream"
			}
		}
		out = append(out, EmbeddedObject{
			PartPath:    part,
			Name:        path.Base(part),
			ContentType: ct,
			SourcePart:  ref.sourcePart,
			RelID:       ref.relID,
			Data:        data,
		})
	}
	return out, nil
}

// extractMediaParts 遍历OPC容器提取内嵌音视频媒体（audio/video）及OLE/Package附件元数据与引用来源供HTML导出使用
// 入参: ctx 取消上下文
// 返回: []opcExtractedMedia 提取到的音视频及附件列表, error 读取或取消错误
func (p *opcPackage) extractMediaParts(ctx context.Context) ([]opcExtractedMedia, error) {
	if p == nil {
		return nil, nil
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	usedBySets := make(map[string]map[string]bool)
	mediaRelKind := make(map[string]string)
	for _, rp := range p.allRelsPartPaths() {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		srcPart, ok := opcSourcePartFromRelsPath(rp)
		if !ok {
			continue
		}
		srcDisplay := "_rels/.rels"
		if srcPart != "" {
			if p.hasPart(srcPart) {
				srcDisplay = p.partOriginalName(srcPart)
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
			if strings.HasSuffix(lowType, "/audio") {
				mediaRelKind[target] = "audio"
			} else if strings.HasSuffix(lowType, "/video") {
				mediaRelKind[target] = "video"
			} else if strings.HasSuffix(lowType, "/media") {
				if _, exists := mediaRelKind[target]; !exists {
					mediaRelKind[target] = "media"
				}
			} else if matchRelType(r.Type, relTypeOLEObject) || matchRelType(r.Type, relTypePackage) || strings.HasSuffix(lowType, "/oleobject") || strings.HasSuffix(lowType, "/package") {
				if _, exists := mediaRelKind[target]; !exists {
					mediaRelKind[target] = "attachment"
				}
			}
		}
	}
	var out []opcExtractedMedia
	for _, part := range p.listParts() {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		norm := normalizeOPCPartName(part)
		if norm == "" || p.isSignaturePart(norm) {
			continue
		}
		ct := strings.ToLower(strings.TrimSpace(p.contentType(part)))
		if semi := strings.IndexByte(ct, ';'); semi >= 0 {
			ct = strings.TrimSpace(ct[:semi])
		}
		ext := strings.TrimPrefix(path.Ext(norm), ".")
		extMIME := mediaMIMETypeByExt(ext)
		relKind := mediaRelKind[norm]
		inEmbDir := strings.HasPrefix(norm, "embeddings/") || strings.Contains(norm, "/embeddings/")
		isAudio := strings.HasPrefix(ct, "audio/") || strings.HasPrefix(extMIME, "audio/") || relKind == "audio"
		isVideo := strings.HasPrefix(ct, "video/") || strings.HasPrefix(extMIME, "video/") || relKind == "video"
		isAttach := relKind == "attachment" || inEmbDir
		if !isAudio && !isVideo && !isAttach && relKind != "media" {
			continue
		}
		data, err := p.readPart(part)
		if err != nil {
			return nil, err
		}
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		if len(data) == 0 {
			continue
		}
		_, detMIME := detectMediaExtAndMIME(data, ext)
		effMIME := ct
		if effMIME == "" || effMIME == "application/octet-stream" {
			if strings.HasPrefix(detMIME, "audio/") || strings.HasPrefix(detMIME, "video/") {
				effMIME = detMIME
			} else if extMIME != "" {
				effMIME = extMIME
			}
		}
		if effMIME == "" {
			effMIME = "application/octet-stream"
		}
		kind := "attachment"
		if strings.HasPrefix(effMIME, "audio/") || (isAudio && !strings.HasPrefix(effMIME, "video/")) {
			kind = "audio"
		} else if strings.HasPrefix(effMIME, "video/") || isVideo {
			kind = "video"
		} else if strings.HasPrefix(effMIME, "image/") {
			continue
		}
		var usedBy []string
		if srcSet := usedBySets[norm]; len(srcSet) > 0 {
			usedBy = make([]string, 0, len(srcSet))
			for s := range srcSet {
				usedBy = append(usedBy, s)
			}
			sort.Strings(usedBy)
		}
		out = append(out, opcExtractedMedia{
			path:        part,
			name:        path.Base(part),
			kind:        kind,
			contentType: effMIME,
			data:        data,
			usedBy:      usedBy,
		})
	}
	return out, nil
}

// extractMedia 遍历OPC容器提取包含图像、音频、视频及嵌入对象的完整媒体资源清单并反查关系引用来源
// 入参: ctx 取消上下文
// 返回: []ExtractedMedia 完整媒体资源列表, error 读取或取消错误
func (p *opcPackage) extractMedia(ctx context.Context) ([]ExtractedMedia, error) {
	if p == nil {
		return nil, nil
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	usedBySets := make(map[string]map[string]bool)
	relKindByTarget := make(map[string]string)
	for _, rp := range p.allRelsPartPaths() {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		srcPart, ok := opcSourcePartFromRelsPath(rp)
		if !ok {
			continue
		}
		srcDisplay := "_rels/.rels"
		if srcPart != "" {
			if p.hasPart(srcPart) {
				srcDisplay = p.partOriginalName(srcPart)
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
			switch {
			case matchRelType(r.Type, relTypeImage) || matchRelType(r.Type, relTypeThumbnail) || strings.HasSuffix(lowType, "/image") || strings.Contains(lowType, "/thumbnail"):
				relKindByTarget[target] = "image"
			case strings.HasSuffix(lowType, "/audio"):
				relKindByTarget[target] = "audio"
			case strings.HasSuffix(lowType, "/video"):
				relKindByTarget[target] = "video"
			case matchRelType(r.Type, relTypeOLEObject) || matchRelType(r.Type, relTypePackage) || strings.HasSuffix(lowType, "/oleobject") || strings.HasSuffix(lowType, "/package"):
				if _, exists := relKindByTarget[target]; !exists {
					relKindByTarget[target] = "embedded"
				}
			case strings.HasSuffix(lowType, "/media"):
				if _, exists := relKindByTarget[target]; !exists {
					relKindByTarget[target] = "media"
				}
			}
		}
	}
	var out []ExtractedMedia
	for _, part := range p.listParts() {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		norm := normalizeOPCPartName(part)
		if norm == "" || p.isSignaturePart(norm) {
			continue
		}
		ct := strings.ToLower(strings.TrimSpace(p.contentType(part)))
		if semi := strings.IndexByte(ct, ';'); semi >= 0 {
			ct = strings.TrimSpace(ct[:semi])
		}
		ext := strings.TrimPrefix(path.Ext(norm), ".")
		extMIME := mediaMIMETypeByExt(ext)
		relKind := relKindByTarget[norm]
		inMediaDir := strings.HasPrefix(norm, "media/") || strings.Contains(norm, "/media/")
		inEmbDir := strings.HasPrefix(norm, "embeddings/") || strings.Contains(norm, "/embeddings/")
		isImage := strings.HasPrefix(ct, "image/") || strings.HasPrefix(extMIME, "image/") || relKind == "image"
		isAudio := strings.HasPrefix(ct, "audio/") || strings.HasPrefix(extMIME, "audio/") || relKind == "audio"
		isVideo := strings.HasPrefix(ct, "video/") || strings.HasPrefix(extMIME, "video/") || relKind == "video"
		isEmbedded := relKind == "embedded" || inEmbDir
		if !isImage && !isAudio && !isVideo && !isEmbedded && relKind != "media" && !inMediaDir {
			continue
		}
		data, err := p.readPart(part)
		if err != nil {
			return nil, err
		}
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		format := ext
		var width, height int
		effMIME := ct
		if info, perr := baseimg.Probe(data); perr == nil && info.Format != "" {
			format = info.Format
			width = info.Width
			height = info.Height
			if effMIME == "" || !strings.HasPrefix(effMIME, "image/") {
				if m := mediaMIMETypeByExt(info.Format); m != "" {
					effMIME = m
				}
			}
		} else {
			detExt, detMIME := detectMediaExtAndMIME(data, ext)
			if detExt != "" {
				format = detExt
			}
			if effMIME == "" || effMIME == "application/octet-stream" {
				if detMIME != "" {
					effMIME = detMIME
				} else if extMIME != "" {
					effMIME = extMIME
				}
			}
		}
		if effMIME == "" {
			if m := mediaMIMETypeByExt(format); m != "" {
				effMIME = m
			} else if extMIME != "" {
				effMIME = extMIME
			} else {
				effMIME = "application/octet-stream"
			}
		}
		kind := "embedded"
		switch {
		case strings.HasPrefix(effMIME, "image/") || (isImage && !isAudio && !isVideo && !isEmbedded):
			kind = "image"
		case strings.HasPrefix(effMIME, "audio/") || (isAudio && !strings.HasPrefix(effMIME, "video/")):
			kind = "audio"
		case strings.HasPrefix(effMIME, "video/") || isVideo:
			kind = "video"
		case isEmbedded:
			kind = "embedded"
		default:
			kind = "media"
		}
		var usedBy []string
		if srcSet := usedBySets[norm]; len(srcSet) > 0 {
			usedBy = make([]string, 0, len(srcSet))
			for s := range srcSet {
				usedBy = append(usedBy, s)
			}
			sort.Strings(usedBy)
		}
		out = append(out, ExtractedMedia{
			Path:        part,
			Name:        path.Base(part),
			Kind:        kind,
			Format:      format,
			ContentType: effMIME,
			Data:        data,
			Width:       width,
			Height:      height,
			UsedBy:      usedBy,
		})
	}
	return out, nil
}

// streamPartMatch 对指定OPC XML部件执行O(1)内存流式早退扫描以支持快速元数据探测
// 入参: ctx 取消上下文, part 目标部件路径, match 事件命中判定回调
// 返回: bool 是否命中目标特征, error 读取或取消错误
func (p *opcPackage) streamPartMatch(ctx context.Context, part string, match func(sc *xmlStreamScanner) bool) (bool, error) {
	if p == nil || part == "" || !p.hasPart(part) {
		return false, nil
	}
	if err := ctx.Err(); err != nil {
		return false, err
	}
	rc, err := p.openPart(part)
	if err != nil {
		return false, err
	}
	defer rc.Close()
	sc := newXMLStreamScanner(rc)
	sc.applyOPCPackageLimits(p)
	step := 0
	for sc.next() {
		step++
		if step&1023 == 0 {
			if err := ctx.Err(); err != nil {
				return false, err
			}
		}
		if match(sc) {
			return true, nil
		}
	}
	if err := ctx.Err(); err != nil {
		return false, err
	}
	return false, nil
}

// inspectOverview 免全量DOM解析快速探测OOXML文档宏观安全与结构元数据（兼容Strict与非标准关系路径）
// 入参: ctx 取消上下文, format 文档格式标识, encrypted 是否经加密打开, encInfo 加密元数据指针
// 返回: *DocumentOverview 宏观元数据概览, error 取消错误
func (p *opcPackage) inspectOverview(ctx context.Context, format string, encrypted bool, encInfo *EncryptionInfo) (*DocumentOverview, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	ov := &DocumentOverview{
		Format:    format,
		Variant:   p.detectVariant(),
		Encrypted: encrypted,
		HasMacros: p.hasMacros(),
		PartCount: len(p.partNames()),
	}
	if encInfo != nil {
		cp := *encInfo
		ov.Encryption = &cp
	}
	sigXMLSet := make(map[string]bool)
	if originRels, err := p.relsByType("", relTypeDigSigOrigin); err == nil {
		for _, originRel := range originRels {
			if strings.EqualFold(originRel.TargetMode, "External") {
				continue
			}
			originPath := p.resolveTarget("", originRel.Target)
			if sigRels, rerr := p.relsByType(originPath, relTypeDigSigSignature); rerr == nil {
				for _, sr := range sigRels {
					if !strings.EqualFold(sr.TargetMode, "External") {
						if t := p.resolveTarget(originPath, sr.Target); t != "" && p.hasPart(t) {
							sigXMLSet[t] = true
						}
					}
				}
			}
		}
	}
	if p.hasPart("_xmlsignatures/origin.sigs") {
		if sigRels, err := p.relsByType("_xmlsignatures/origin.sigs", relTypeDigSigSignature); err == nil {
			for _, sr := range sigRels {
				if !strings.EqualFold(sr.TargetMode, "External") {
					if t := p.resolveTarget("_xmlsignatures/origin.sigs", sr.Target); t != "" && p.hasPart(t) {
						sigXMLSet[t] = true
					}
				}
			}
		}
	}
	allPartNames := p.partNames()
	for _, part := range allPartNames {
		norm := normalizeOPCPartName(part)
		if strings.HasSuffix(norm, ".rels") {
			continue
		}
		if (strings.HasPrefix(norm, "_xmlsignatures/") && strings.HasSuffix(norm, ".xml")) || strings.EqualFold(p.contentType(norm), ctDigSigXML) {
			sigXMLSet[norm] = true
		}
	}
	ov.SignaturePartCount = len(sigXMLSet)
	ov.HasSignatures = ov.SignaturePartCount > 0 || len(p.signaturePartSet()) > 0
	extLinkSet := make(map[string]bool)
	var fontTableParts []string
	var noteXMLParts []string
	relsNames := make([]string, 0)
	for _, part := range allPartNames {
		norm := normalizeOPCPartName(part)
		if strings.HasSuffix(norm, ".rels") {
			relsNames = append(relsNames, part)
			continue
		}
		if strings.HasPrefix(norm, "embeddings/") || strings.Contains(norm, "/embeddings/") {
			ov.HasEmbeddings = true
		}
		lowCT := strings.ToLower(p.contentType(norm))
		if strings.Contains(lowCT, "comments") || strings.Contains(lowCT, "threadedcomment") {
			ov.HasComments = true
		}
		if strings.Contains(lowCT, "notesslide") {
			ov.HasNotes = true
		}
		if strings.Contains(lowCT, "fonttable") {
			fontTableParts = append(fontTableParts, norm)
		}
		if strings.Contains(lowCT, "footnotes") || strings.Contains(lowCT, "endnotes") {
			noteXMLParts = append(noteXMLParts, norm)
		}
		ext := strings.ToLower(path.Ext(norm))
		if ext == ".odttf" || ext == ".fntdata" || ext == ".ttf" || ext == ".otf" || strings.Contains(lowCT, "obfuscated-font") || strings.Contains(lowCT, "fontdata") {
			ov.HasEmbeddedFonts = true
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
		rels, err := p.partRelsList(srcPart)
		if err != nil {
			continue
		}
		for _, r := range rels {
			if strings.EqualFold(r.TargetMode, "External") {
				if tgt := strings.TrimSpace(r.Target); tgt != "" {
					extLinkSet[tgt] = true
				}
				continue
			}
			lowType := strings.ToLower(r.Type)
			target := p.resolveTarget(srcPart, r.Target)
			if matchRelType(r.Type, relTypeComments) || strings.Contains(lowType, "/comments") || strings.Contains(lowType, "/threadedcomment") {
				if target != "" && p.hasPart(target) {
					ov.HasComments = true
				}
			}
			if matchRelType(r.Type, relTypeNotesSlide) || strings.HasSuffix(lowType, "/notesslide") {
				if target != "" && p.hasPart(target) {
					ov.HasNotes = true
				}
			}
			if matchRelType(r.Type, relTypeFootnotes) || matchRelType(r.Type, relTypeEndnotes) {
				if target != "" && p.hasPart(target) {
					noteXMLParts = append(noteXMLParts, target)
				}
			}
			if matchRelType(r.Type, relTypeFont) || strings.HasSuffix(lowType, "/font") {
				if target != "" && p.hasPart(target) {
					ov.HasEmbeddedFonts = true
				}
			}
			if matchRelType(r.Type, relTypeFontTable) || strings.HasSuffix(lowType, "/fonttable") {
				if target != "" && p.hasPart(target) {
					fontTableParts = append(fontTableParts, target)
				}
			}
			if matchRelType(r.Type, relTypeOLEObject) || matchRelType(r.Type, relTypePackage) || strings.HasSuffix(lowType, "/oleobject") || strings.HasSuffix(lowType, "/package") {
				if target != "" && p.hasPart(target) {
					ov.HasEmbeddings = true
				}
			}
		}
	}
	if len(extLinkSet) > 0 {
		ov.ExternalLinks = make([]string, 0, len(extLinkSet))
		for link := range extLinkSet {
			ov.ExternalLinks = append(ov.ExternalLinks, link)
		}
		sort.Strings(ov.ExternalLinks)
	}
	if !ov.HasEmbeddedFonts && len(fontTableParts) > 0 {
		seenFT := make(map[string]bool, len(fontTableParts))
		for _, fp := range fontTableParts {
			if seenFT[fp] {
				continue
			}
			seenFT[fp] = true
			hit, err := p.streamPartMatch(ctx, fp, func(sc *xmlStreamScanner) bool {
				return (sc.kind == xmlStart || sc.kind == xmlSelfClose) && (sc.isLocal("embedRegular") || sc.isLocal("embedBold") || sc.isLocal("embedItalic") || sc.isLocal("embedBoldItalic"))
			})
			if err != nil {
				return nil, err
			}
			if hit {
				ov.HasEmbeddedFonts = true
				break
			}
		}
	}
	if !ov.HasNotes && len(noteXMLParts) > 0 {
		seenNote := make(map[string]bool, len(noteXMLParts))
		for _, np := range noteXMLParts {
			if seenNote[np] {
				continue
			}
			seenNote[np] = true
			hit, err := p.streamPartMatch(ctx, np, func(sc *xmlStreamScanner) bool {
				if (sc.kind != xmlStart && sc.kind != xmlSelfClose) || (!sc.isLocal("footnote") && !sc.isLocal("endnote")) {
					return false
				}
				if typBytes, ok := sc.attrByLocal("type"); ok {
					typ := strings.ToLower(strings.TrimSpace(decodeXMLText(typBytes)))
					if typ == "separator" || typ == "continuationseparator" || typ == "continuationnotice" {
						return false
					}
				}
				return true
			})
			if err != nil {
				return nil, err
			}
			if hit {
				ov.HasNotes = true
				break
			}
		}
	}
	mainPart := p.mainPartPath()
	switch format {
	case FormatDOCX:
		if mainPart != "" {
			hit, err := p.streamPartMatch(ctx, mainPart, func(sc *xmlStreamScanner) bool {
				return (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("bookmarkStart")
			})
			if err != nil {
				return nil, err
			}
			ov.HasBookmarks = hit
		}
	case FormatXLSX:
		if mainPart != "" {
			hit, err := p.streamPartMatch(ctx, mainPart, func(sc *xmlStreamScanner) bool {
				return (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("definedName")
			})
			if err != nil {
				return nil, err
			}
			ov.HasDefinedNames = hit
		}
	}
	return ov, nil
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
		allPartNames := p.partNames()
		for _, part := range allPartNames {
			norm := normalizeOPCPartName(part)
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
		for _, part := range allPartNames {
			norm := normalizeOPCPartName(part)
			if strings.HasSuffix(norm, ".rels") && norm != "_rels/.rels" {
				if src, ok := opcSourcePartFromRelsPath(part); ok && set[normalizeOPCPartName(src)] {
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

// signaturePartPaths 返回OPC容器内全部已发现数字签名XML部件的规范排序路径列表
// 返回: []string 排序后的数字签名XML部件路径切片
func (p *opcPackage) signaturePartPaths() []string {
	if p == nil {
		return nil
	}
	sigSet := make(map[string]string)
	addSig := func(sigPath string) {
		norm := normalizeOPCPartName(sigPath)
		if norm == "" || !p.hasPart(norm) {
			return
		}
		if _, exists := sigSet[norm]; !exists {
			if orig := p.partOriginalName(norm); orig != "" {
				sigSet[norm] = orig
			} else {
				sigSet[norm] = cleanOPCCanonPartPath(sigPath)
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
	for _, part := range p.partNames() {
		norm := normalizeOPCPartName(part)
		if strings.HasSuffix(norm, ".rels") {
			continue
		}
		if (strings.HasPrefix(norm, "_xmlsignatures/") && strings.HasSuffix(norm, ".xml")) || strings.EqualFold(p.contentType(norm), ctDigSigXML) {
			addSig(part)
		}
	}
	if len(sigSet) == 0 {
		return nil
	}
	sigPaths := make([]string, 0, len(sigSet))
	for _, sp := range sigSet {
		sigPaths = append(sigPaths, sp)
	}
	sort.Strings(sigPaths)
	return sigPaths
}

// verifyDigitalSignaturesWithOptions 携带上下文验证OPC包内全部XML-DSig与XAdES数字签名、证书链及CRL/OCSP吊销状态
// 入参: ctx 取消上下文, opts 完整验证与吊销回调配置
// 返回: []DigitalSignatureInfo 数字签名信息与验签结果列表, error 读取或取消错误
func (p *opcPackage) verifyDigitalSignaturesWithOptions(ctx context.Context, opts DigitalSignatureVerifyOptions) ([]DigitalSignatureInfo, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if len(p.duplicateEntries) > 0 {
		return nil, fmt.Errorf("%w: duplicate or case-conflicting zip entry %q", ErrUnsupportedFormat, p.duplicateEntries[0])
	}
	sigPaths := p.signaturePartPaths()
	if len(sigPaths) == 0 {
		return nil, nil
	}
	out := make([]DigitalSignatureInfo, 0, len(sigPaths))
	for _, sp := range sigPaths {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
		info, verr := p.verifyDigitalSignaturePartFull(ctx, sp, opts)
		if verr != nil {
			return nil, verr
		}
		out = append(out, info)
	}
	return out, nil
}

// verifyDigitalSignaturePartFull 携带上下文解析单个XML-DSig/XAdES签名部件并验证签名、SigningCertificate(V2)绑定、引用摘要、各级RFC 3161时间戳、证书链与CRL/OCSP吊销状态
// 入参: ctx 取消上下文, partPath 签名XML部件路径, opts 完整验证与吊销回调配置
// 返回: DigitalSignatureInfo 单个数字签名的完整验签结果, error 取消错误
func (p *opcPackage) verifyDigitalSignaturePartFull(ctx context.Context, partPath string, opts DigitalSignatureVerifyOptions) (DigitalSignatureInfo, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return DigitalSignatureInfo{}, err
	}
	info := DigitalSignatureInfo{PartPath: partPath, XAdESLevel: "XML-DSig"}
	if len(p.duplicateEntries) > 0 {
		info.Error = fmt.Sprintf("%s: duplicate or case-conflicting zip entry %q", ErrUnsupportedFormat.Error(), p.duplicateEntries[0])
		return info, nil
	}
	data, err := p.readPart(partPath)
	if err != nil {
		info.Error = err.Error()
		return info, nil
	}
	if err := ctx.Err(); err != nil {
		return DigitalSignatureInfo{}, err
	}
	pkgNodeLimit := p.c14nNodeLimitArg()
	rootNode, err := parseC14NTreeWithLimits(data, p.maxDepth, pkgNodeLimit)
	if err != nil {
		info.Error = fmt.Sprintf("parse signature xml: %v", err)
		return info, nil
	}
	if rootNode.local != "Signature" || rootNode.nsURI != xmlDSigNS {
		info.Error = fmt.Sprintf("unexpected signature root element %q in namespace %q", rootNode.local, rootNode.nsURI)
		return info, nil
	}
	if dupID := findDuplicateC14NID(rootNode); dupID != "" {
		info.Error = fmt.Sprintf("duplicate xml id %q", dupID)
		return info, nil
	}
	var rootIDs []string
	for _, a := range rootNode.attrs {
		if (a.local == "Id" || a.local == "ID" || a.local == "id") && a.value != "" {
			rootIDs = append(rootIDs, a.value)
		}
	}
	if len(rootIDs) > 0 {
		info.SignatureID = rootIDs[0]
	}
	isRootID := func(id string) bool {
		for _, rid := range rootIDs {
			if rid == id {
				return true
			}
		}
		return false
	}
	var c14nAlg string
	var c14nIncPrefixes []string
	var sigAlg string
	var sigValB64 string
	var certB64List []string
	var signedInfoRefs []xmlDSigReference
	var manifestBlocks []xmlDSigManifestBlock
	var elemIDStack []string
	var elemNameStack []string
	var xadesSt xadesVerifyState
	signedInfoCount := 0
	sigValueCount := 0
	inSignedInfo := false
	inKeyInfo := false
	skipSubtreeDepth := 0
	activeManifestIdx := -1
	activeManifestDepth := 0
	elemDepth := 0
	scanSteps := 0
	readNodeID := func(sc *xmlScanner) string {
		if v := sc.attrValue("Id"); v != "" {
			return v
		}
		if v := sc.attrValue("ID"); v != "" {
			return v
		}
		return sc.attrValue("id")
	}
	sc := newStrictXMLScannerWithDepth(data, p.maxDepth)
	for sc.next() {
		scanSteps++
		if scanSteps&255 == 0 {
			if err := ctx.Err(); err != nil {
				return DigitalSignatureInfo{}, err
			}
		}
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			curDepth := elemDepth + 1
			isDSig := sc.namespaceURI() == xmlDSigNS
			if curDepth > 1 && isDSig && sc.isLocal("Signature") {
				if sc.kind == xmlStart {
					sc.skipElement()
				}
				continue
			}
			curID := readNodeID(sc)
			switch {
			case curDepth == 2 && isDSig && sc.isLocal("SignedInfo"):
				signedInfoCount++
				if signedInfoCount == 1 && sc.kind == xmlStart {
					inSignedInfo = true
				}
			case curDepth == 2 && isDSig && sc.isLocal("SignatureValue"):
				sigValueCount++
				if sigValueCount == 1 && sc.kind == xmlStart {
					sigValB64 = strings.TrimSpace(sc.readElementText())
					continue
				}
				if sc.kind == xmlStart {
					sc.skipElement()
					continue
				}
			case curDepth == 2 && isDSig && sc.isLocal("KeyInfo"):
				if sc.kind == xmlStart {
					inKeyInfo = true
				}
			case !inSignedInfo && !inKeyInfo && skipSubtreeDepth == 0 && curDepth > 2 && isDSig && (sc.isLocal("KeyInfo") || sc.isLocal("SignedInfo")):
				if sc.kind == xmlStart {
					skipSubtreeDepth = curDepth
				}
			case inSignedInfo && curDepth == 3 && isDSig && sc.isLocal("CanonicalizationMethod"):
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
			case inSignedInfo && curDepth == 3 && isDSig && sc.isLocal("SignatureMethod"):
				sigAlg = sc.attrValue("Algorithm")
				if sc.kind == xmlStart {
					sc.skipElement()
					continue
				}
			case inSignedInfo && curDepth == 3 && isDSig && sc.isLocal("Reference"):
				signedInfoRefs = append(signedInfoRefs, parseXMLDSigReference(sc))
				continue
			case inKeyInfo && isDSig && sc.isLocal("X509Certificate"):
				if sc.kind == xmlStart {
					if rawCert := strings.TrimSpace(sc.readElementText()); rawCert != "" {
						certB64List = append(certB64List, rawCert)
					}
					continue
				}
			case !inSignedInfo && !inKeyInfo && skipSubtreeDepth == 0 && curDepth >= 2 && isDSig && sc.isLocal("Manifest"):
				if activeManifestIdx < 0 {
					var ancIDs []string
					for _, aid := range elemIDStack {
						if aid != "" {
							ancIDs = append(ancIDs, aid)
						}
					}
					manifestBlocks = append(manifestBlocks, xmlDSigManifestBlock{id: curID, ancestorIDs: ancIDs})
					if sc.kind == xmlStart {
						activeManifestIdx = len(manifestBlocks) - 1
						activeManifestDepth = curDepth
					}
				}
			case activeManifestIdx >= 0 && curDepth == activeManifestDepth+1 && isDSig && sc.isLocal("Reference"):
				manifestBlocks[activeManifestIdx].refs = append(manifestBlocks[activeManifestIdx].refs, parseXMLDSigReference(sc))
				continue
			}
			if sc.kind == xmlStart {
				elemDepth++
				elemIDStack = append(elemIDStack, curID)
				elemNameStack = append(elemNameStack, string(sc.rawName))
			}
		case xmlEnd:
			if len(elemNameStack) == 0 || elemNameStack[len(elemNameStack)-1] != string(sc.rawName) {
				info.Error = fmt.Sprintf("mismatched signature xml end tag %q", string(sc.rawName))
				return info, nil
			}
			isDSigEnd := sc.namespaceURI() == xmlDSigNS
			if elemDepth == 2 && isDSigEnd {
				if sc.isLocal("SignedInfo") {
					inSignedInfo = false
				} else if sc.isLocal("KeyInfo") {
					inKeyInfo = false
				}
			}
			if skipSubtreeDepth > 0 && elemDepth == skipSubtreeDepth && isDSigEnd && (sc.isLocal("KeyInfo") || sc.isLocal("SignedInfo")) {
				skipSubtreeDepth = 0
			}
			if activeManifestIdx >= 0 && elemDepth == activeManifestDepth && isDSigEnd && sc.isLocal("Manifest") {
				activeManifestIdx = -1
				activeManifestDepth = 0
			}
			elemNameStack = elemNameStack[:len(elemNameStack)-1]
			if elemDepth > 0 {
				elemDepth--
			}
			if len(elemIDStack) > 0 {
				elemIDStack = elemIDStack[:len(elemIDStack)-1]
			}
		}
	}
	if err := ctx.Err(); err != nil {
		return DigitalSignatureInfo{}, err
	}
	if sc.strictErr != nil {
		info.Error = fmt.Sprintf("parse signature xml: %v", sc.strictErr)
		return info, nil
	}
	if len(elemNameStack) != 0 {
		info.Error = fmt.Sprintf("unclosed signature xml element %q", elemNameStack[len(elemNameStack)-1])
		return info, nil
	}
	c14nLim := c14nDepthLimit(p.maxDepth)
	var manifestNodes []*c14nNode
	var collectManifestNodes func(cur *c14nNode, depth int)
	collectManifestNodes = func(cur *c14nNode, depth int) {
		if cur == nil || (c14nLim > 0 && depth > c14nLim) || cur.isText || cur.isComment || cur.isPI {
			return
		}
		if depth > 1 && cur.nsURI == xmlDSigNS && (cur.local == "Signature" || cur.local == "SignedInfo" || cur.local == "KeyInfo") {
			return
		}
		if depth == 2 && cur.nsURI == xmlDSigNS && cur.local == "SignatureValue" {
			return
		}
		if depth >= 2 && cur.nsURI == xmlDSigNS && cur.local == "Manifest" {
			manifestNodes = append(manifestNodes, cur)
			return
		}
		for _, ch := range cur.children {
			collectManifestNodes(ch, depth+1)
		}
	}
	collectManifestNodes(rootNode, 1)
	type qpCandidate struct {
		node *c14nNode
		ctx  *c14nContext
	}
	var qpList []qpCandidate
	var collectQPs func(cur *c14nNode, inherited *c14nContext, depth int)
	collectQPs = func(cur *c14nNode, inherited *c14nContext, depth int) {
		if cur == nil || (c14nLim > 0 && depth > c14nLim) || cur.isText || cur.isComment || cur.isPI {
			return
		}
		if inherited != nil && (cur.local == "Signature" || cur.local == "KeyInfo" || cur.local == "SignedInfo") {
			return
		}
		if cur.local == "QualifyingProperties" {
			qpList = append(qpList, qpCandidate{node: cur, ctx: cloneC14NContext(inherited)})
			return
		}
		nextCtx := extendC14NContext(inherited, cur)
		for _, ch := range cur.children {
			collectQPs(ch, nextCtx, depth+1)
		}
	}
	collectQPs(rootNode, nil, 1)
	type encapQPResult struct {
		certs       []*x509.Certificate
		certRaw     [][]byte
		crls        [][]byte
		ocsps       [][]byte
		hasCertVals bool
		certValsOK  bool
		hasRevVals  bool
		revValsOK   bool
	}
	extractEncapFromQP := func(qp *c14nNode) (encapQPResult, error) {
		var res encapQPResult
		if qp == nil {
			return res, nil
		}
		if err := ctx.Err(); err != nil {
			return res, err
		}
		usp, _ := findC14NFirstDescendantByLocal(qp, nil, "UnsignedSignatureProperties")
		if usp == nil {
			return res, nil
		}
		res.certValsOK = true
		res.revValsOK = true
		parseCertVals := func(cv *c14nNode) error {
			res.hasCertVals = true
			localCnt := 0
			for _, sub := range cv.children {
				if err := ctx.Err(); err != nil {
					return err
				}
				if sub != nil && !sub.isText && !sub.isComment && !sub.isPI && sub.local == "EncapsulatedX509Certificate" {
					val := c14nNodeText(sub)
					der, derr := decodeBase64Flexible(val)
					if derr != nil || len(der) == 0 {
						res.certValsOK = false
						continue
					}
					c, cerr := x509.ParseCertificate(der)
					if cerr != nil {
						res.certValsOK = false
						continue
					}
					res.certs = append(res.certs, c)
					res.certRaw = append(res.certRaw, der)
					localCnt++
				}
			}
			if localCnt == 0 {
				res.certValsOK = false
			}
			return nil
		}
		parseRevVals := func(rv *c14nNode) error {
			res.hasRevVals = true
			localCnt := 0
			var revCanceled error
			var walkRev func(n *c14nNode)
			walkRev = func(n *c14nNode) {
				if revCanceled != nil || n == nil || n.isText || n.isComment || n.isPI || n.local == "Signature" {
					return
				}
				if cerr := ctx.Err(); cerr != nil {
					revCanceled = cerr
					return
				}
				switch n.local {
				case "EncapsulatedCRLValue":
					der, derr := decodeBase64Flexible(c14nNodeText(n))
					if derr != nil || !validateXAdESDERCRL(der) {
						res.revValsOK = false
						return
					}
					res.crls = append(res.crls, der)
					localCnt++
					return
				case "EncapsulatedOCSPValue":
					der, derr := decodeBase64Flexible(c14nNodeText(n))
					if derr != nil || !validateXAdESDEROCSP(der) {
						res.revValsOK = false
						return
					}
					res.ocsps = append(res.ocsps, der)
					localCnt++
					return
				}
				for _, s := range n.children {
					walkRev(s)
					if revCanceled != nil {
						return
					}
				}
			}
			walkRev(rv)
			if revCanceled != nil {
				return revCanceled
			}
			if localCnt == 0 {
				res.revValsOK = false
			}
			return nil
		}
		for _, ch := range usp.children {
			if err := ctx.Err(); err != nil {
				return res, err
			}
			if ch == nil || ch.isText || ch.isComment || ch.isPI {
				continue
			}
			switch ch.local {
			case "CertificateValues":
				if err := parseCertVals(ch); err != nil {
					return res, err
				}
			case "RevocationValues":
				if err := parseRevVals(ch); err != nil {
					return res, err
				}
			case "TimeStampValidationData":
				for _, sub := range ch.children {
					if err := ctx.Err(); err != nil {
						return res, err
					}
					if sub == nil || sub.isText || sub.isComment || sub.isPI {
						continue
					}
					switch sub.local {
					case "CertificateValues":
						if err := parseCertVals(sub); err != nil {
							return res, err
						}
					case "RevocationValues":
						if err := parseRevVals(sub); err != nil {
							return res, err
						}
					}
				}
			}
		}
		return res, nil
	}
	if _, _, _, sigName, ok := xmlDSigSignatureAlgorithm(sigAlg); ok {
		info.SignatureAlgorithm = sigName
	} else {
		info.SignatureAlgorithm = sigAlg
	}
	coveredIDs := make(map[string]bool, len(signedInfoRefs))
	coversWholeDoc := false
	for _, ref := range signedInfoRefs {
		if !ref.hasURI {
			continue
		}
		if xmlDSigRefHasTransform(ref, opcRelTransformURI) {
			continue
		}
		hasEnv := xmlDSigRefHasTransform(ref, xmlEnvelopedSigURI)
		u := strings.TrimSpace(ref.uri)
		if u == "" {
			if !hasEnv {
				coversWholeDoc = true
			}
		} else if strings.HasPrefix(u, "#") {
			if tid := strings.TrimPrefix(u, "#"); tid != "" {
				if !(hasEnv && isRootID(tid)) {
					coveredIDs[tid] = true
				}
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
	populateSignedParts := func(mRefs []xmlDSigReference) {
		signedPartSet := make(map[string]bool)
		for _, ref := range signedInfoRefs {
			if info.DigestAlgorithm == "" && ref.digestMethod != "" {
				if _, _, dName, ok := xmlDSigHashAlgorithm(ref.digestMethod); ok {
					info.DigestAlgorithm = dName
				} else {
					info.DigestAlgorithm = ref.digestMethod
				}
			}
			if ref.hasURI {
				if pp := extractOPCSignedPartPath(ref.uri); pp != "" {
					signedPartSet[pp] = true
				}
			}
		}
		for _, ref := range mRefs {
			if info.DigestAlgorithm == "" && ref.digestMethod != "" {
				if _, _, dName, ok := xmlDSigHashAlgorithm(ref.digestMethod); ok {
					info.DigestAlgorithm = dName
				} else {
					info.DigestAlgorithm = ref.digestMethod
				}
			}
			if ref.hasURI {
				if pp := extractOPCSignedPartPath(ref.uri); pp != "" {
					signedPartSet[pp] = true
				}
			}
		}
		if len(signedPartSet) > 0 {
			info.SignedParts = make([]string, 0, len(signedPartSet))
			for pp := range signedPartSet {
				info.SignedParts = append(info.SignedParts, pp)
			}
			sort.Strings(info.SignedParts)
		} else {
			info.SignedParts = nil
		}
	}
	populateSignedParts(activeManifestRefs)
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
	collectChain := func() []*x509.Certificate {
		chain := make([]*x509.Certificate, 0, len(certs)+len(xadesSt.encapsulatedCerts))
		seen := make(map[string]bool, len(certs)+len(xadesSt.encapsulatedCerts))
		addC := func(c *x509.Certificate) {
			if c == nil || len(c.Raw) == 0 {
				return
			}
			k := string(c.Raw)
			if seen[k] {
				return
			}
			seen[k] = true
			chain = append(chain, c)
		}
		for _, c := range certs {
			addC(c)
		}
		for _, c := range xadesSt.encapsulatedCerts {
			addC(c)
		}
		return chain
	}
	verifyCertChainAt := func(verifyAt time.Time) {
		if opts.X509 == nil {
			return
		}
		if leafCert == nil {
			info.CertChainValid = false
			info.CertVerifyError = "missing signer certificate"
			return
		}
		vOpts := *opts.X509
		if !verifyAt.IsZero() {
			vOpts.CurrentTime = verifyAt
		}
		if vOpts.Intermediates != nil {
			vOpts.Intermediates = vOpts.Intermediates.Clone()
		} else {
			vOpts.Intermediates = x509.NewCertPool()
		}
		for _, c := range collectChain() {
			if c != leafCert && !bytes.Equal(c.Raw, leafCert.Raw) {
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
	verifyCertChain := func() {
		verifyCertChainAt(time.Time{})
	}
	var verifiedSigTSTime time.Time
	runRevocation := func() error {
		if opts.VerifyRevocation == nil || leafCert == nil {
			return nil
		}
		if err := ctx.Err(); err != nil {
			return err
		}
		var tsPtr *time.Time
		if info.TimestampValid && !verifiedSigTSTime.IsZero() && opts.X509 != nil {
			u := verifiedSigTSTime.UTC()
			tsPtr = &u
		}
		req := RevocationCheckRequest{
			Cert:          leafCert,
			Chain:         collectChain(),
			EmbeddedCRLs:  xadesSt.encapsulatedCRLs,
			EmbeddedOCSPs: xadesSt.encapsulatedOCSPs,
			SigningTime:   parseSignatureTimePtr(info.SignedAt),
			TimestampTime: tsPtr,
			XAdESLevel:    info.XAdESLevel,
		}
		rerr := opts.VerifyRevocation(ctx, req)
		if cerr := ctx.Err(); cerr != nil {
			return cerr
		}
		if rerr == nil {
			info.RevocationChecked = true
			info.RevocationErr = nil
			return nil
		}
		if errors.Is(rerr, context.Canceled) || errors.Is(rerr, context.DeadlineExceeded) {
			return rerr
		}
		if errors.Is(rerr, ErrRevocationNotChecked) {
			info.RevocationChecked = false
			info.RevocationErr = rerr
			return nil
		}
		info.RevocationErr = rerr
		info.RevocationChecked = errors.Is(rerr, ErrCertRevoked)
		return nil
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
		return info, nil
	}
	if sigValueCount != 1 || sigValB64 == "" {
		verifyCertChain()
		if sigValueCount > 1 {
			info.Error = "multiple SignatureValue elements"
		} else {
			info.Error = "missing SignatureValue"
		}
		return info, nil
	}
	if leafCert == nil {
		verifyCertChain()
		info.Error = "missing valid X.509 certificate"
		return info, nil
	}
	siSpec, c14nOK := xmlDSigC14NAlgorithm(c14nAlg)
	if !c14nOK {
		verifyCertChain()
		info.Error = fmt.Sprintf("unsupported canonicalization algorithm %q", c14nAlg)
		return info, nil
	}
	if sigValErr != nil {
		verifyCertChain()
		info.Error = fmt.Sprintf("invalid SignatureValue base64: %v", sigValErr)
		return info, nil
	}
	siNode, siCtx := findC14NDirectChildByNSLocal(rootNode, xmlDSigNS, "SignedInfo")
	if siNode == nil {
		verifyCertChain()
		info.Error = "missing SignedInfo element"
		return info, nil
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
		return info, nil
	}
	if !certAllowsSigningKeyUsage(leafCert) {
		info.Error = "signer certificate lacks DigitalSignature or ContentCommitment key usage"
		return info, nil
	}
	if len(signedInfoRefs) == 0 {
		info.Error = "SignedInfo contains no references"
		return info, nil
	}
	type verifiedRefData struct {
		payload  []byte
		partPath string
		target   *c14nNode
	}
	verifyRef := func(ref xmlDSigReference) (verifiedRefData, error) {
		if err := ctx.Err(); err != nil {
			return verifiedRefData{}, err
		}
		if !ref.hasURI {
			return verifiedRefData{}, fmt.Errorf("missing reference uri")
		}
		_, hashNew, _, ok := xmlDSigHashAlgorithm(ref.digestMethod)
		if !ok {
			return verifiedRefData{}, fmt.Errorf("unsupported digest algorithm %q", ref.digestMethod)
		}
		wantDigest, derr := decodeBase64Flexible(ref.digestValue)
		if derr != nil || len(wantDigest) == 0 {
			return verifiedRefData{}, fmt.Errorf("invalid digest value for %q", ref.uri)
		}
		var curNode *c14nNode
		var curCtx *c14nContext
		var payload []byte
		var skipSigTarget *c14nNode
		var origTarget *c14nNode
		var coveredNode *c14nNode
		curIsRootSig := false
		uri := strings.TrimSpace(ref.uri)
		switch {
		case uri == "":
			if c14nHasNestedManifest(rootNode) {
				return verifiedRefData{}, fmt.Errorf("nested Manifest is not allowed in %q", ref.uri)
			}
			curNode = rootNode
			origTarget = rootNode
			coveredNode = rootNode
			skipSigTarget = rootNode
			curIsRootSig = true
		case strings.HasPrefix(uri, "#"):
			targetID := strings.TrimPrefix(uri, "#")
			targetNode, targetCtx, dupID := findC14NNodeByIDUnique(rootNode, nil, targetID)
			if dupID {
				return verifiedRefData{}, fmt.Errorf("duplicate referenced xml object id %q", ref.uri)
			}
			if targetNode == nil {
				return verifiedRefData{}, fmt.Errorf("missing referenced xml object %q", ref.uri)
			}
			if (targetNode.local == "KeyInfo" || targetNode.local == "SignedInfo") && c14nSubtreeHasLocal(targetNode, "Object", "Manifest") {
				return verifiedRefData{}, fmt.Errorf("referenced %s must not contain Object or Manifest", targetNode.local)
			}
			if c14nHasNestedManifest(targetNode) {
				return verifiedRefData{}, fmt.Errorf("nested Manifest is not allowed in %q", ref.uri)
			}
			curNode = targetNode
			origTarget = targetNode
			coveredNode = targetNode
			curCtx = targetCtx
			skipSigTarget = rootNode
			curIsRootSig = targetNode == rootNode
		default:
			pp, declaredCT, hasCT := extractOPCSignedPartURI(uri)
			if pp == "" {
				return verifiedRefData{}, fmt.Errorf("empty reference uri")
			}
			if hasCT {
				actualCT := strings.TrimSpace(p.contentType(pp))
				if actualCT == "" || !strings.EqualFold(actualCT, strings.TrimSpace(declaredCT)) {
					return verifiedRefData{}, fmt.Errorf("content type mismatch for %q: declared %q actual %q", pp, declaredCT, actualCT)
				}
			}
			if len(ref.transforms) == 0 {
				rc, rerr := p.openPartExact(pp)
				if rerr != nil {
					return verifiedRefData{}, fmt.Errorf("missing signed part %q", pp)
				}
				h := hashNew()
				var dst io.Writer = h
				if ctx.Done() != nil {
					dst = &cryptoCtxWriter{ctx: ctx, w: h}
				}
				_, copyErr := io.Copy(dst, rc)
				closeErr := rc.Close()
				if copyErr != nil {
					return verifiedRefData{}, copyErr
				}
				if closeErr != nil {
					return verifiedRefData{}, closeErr
				}
				gotDigest := h.Sum(nil)
				if subtle.ConstantTimeCompare(gotDigest, wantDigest) != 1 {
					return verifiedRefData{}, fmt.Errorf("digest mismatch for %q", ref.uri)
				}
				return verifiedRefData{partPath: pp}, nil
			}
			raw, rerr := p.readPartExact(pp)
			if rerr != nil {
				return verifiedRefData{}, fmt.Errorf("missing signed part %q", pp)
			}
			payload = raw
		}
		for _, tr := range ref.transforms {
			if err := ctx.Err(); err != nil {
				return verifiedRefData{}, err
			}
			alg := strings.TrimSpace(tr.algorithm)
			if strings.EqualFold(alg, opcRelTransformURI) {
				if curNode != nil {
					payload = canonicalizeC14NNode(curNode, curCtx, c14nSpec{}, nil)
					curNode = nil
					curCtx = nil
				}
				coveredNode = nil
				curIsRootSig = false
				var terr error
				payload, terr = applyOPCRelationshipTransformCheckedWithLimit(payload, tr.sourceIDs, tr.sourceTypes, pkgNodeLimit)
				if terr != nil {
					return verifiedRefData{}, terr
				}
				continue
			}
			if strings.EqualFold(alg, xmlEnvelopedSigURI) {
				if curNode == nil {
					if curIsRootSig {
						payload = nil
						curCtx = nil
						coveredNode = nil
						curIsRootSig = false
						continue
					}
					parsed, perr := parseC14NTreeWithLimits(payload, p.maxDepth, pkgNodeLimit)
					if perr != nil {
						return verifiedRefData{}, fmt.Errorf("parse enveloped signature xml %q: %v", ref.uri, perr)
					}
					curNode = parsed
					curCtx = nil
					if origTarget != nil {
						skipSigTarget = nil
					}
				}
				curNode = cloneC14NNodeSkippingSignature(curNode, skipSigTarget)
				if curNode == nil {
					payload = nil
					curCtx = nil
					coveredNode = nil
					curIsRootSig = false
				} else if curIsRootSig || (coveredNode != nil && skipSigTarget != nil && (coveredNode == skipSigTarget || nodeContainsC14NTarget(coveredNode, skipSigTarget))) {
					coveredNode = nil
					curIsRootSig = false
				}
				continue
			}
			if trSpec, cOK := xmlDSigC14NAlgorithm(alg); cOK {
				if curNode == nil {
					parsed, perr := parseC14NTreeWithLimits(payload, p.maxDepth, pkgNodeLimit)
					if perr != nil {
						return verifiedRefData{}, fmt.Errorf("canonicalize part %q: %v", ref.uri, perr)
					}
					curNode = parsed
					curCtx = nil
				}
				payload = canonicalizeC14NNode(curNode, curCtx, trSpec, tr.inclusivePrefixes)
				curNode = nil
				curCtx = nil
				continue
			}
			return verifiedRefData{}, fmt.Errorf("unsupported transform algorithm %q", tr.algorithm)
		}
		if curNode != nil {
			payload = canonicalizeC14NNode(curNode, curCtx, c14nSpec{}, nil)
		}
		h := hashNew()
		h.Write(payload)
		gotDigest := h.Sum(nil)
		if subtle.ConstantTimeCompare(gotDigest, wantDigest) != 1 {
			return verifiedRefData{}, fmt.Errorf("digest mismatch for %q", ref.uri)
		}
		return verifiedRefData{payload: payload, target: coveredNode}, nil
	}
	var commitmentDesc string
	var commitmentID string
	var certDigests []xadesCertDigestRef
	hasSignCertNode := false
	signedInfoRefData := make([]verifiedRefData, 0, len(signedInfoRefs))
	var coveredTargets []*c14nNode
	for _, ref := range signedInfoRefs {
		vrd, verr := verifyRef(ref)
		if verr != nil {
			if errors.Is(verr, context.Canceled) || errors.Is(verr, context.DeadlineExceeded) {
				return DigitalSignatureInfo{}, verr
			}
			if cerr := ctx.Err(); cerr != nil {
				return DigitalSignatureInfo{}, cerr
			}
			info.Error = verr.Error()
			return info, nil
		}
		signedInfoRefData = append(signedInfoRefData, vrd)
		if vrd.target != nil {
			coveredTargets = append(coveredTargets, vrd.target)
			extractSignedObjectMetadata(vrd.target, &info, &commitmentDesc, &commitmentID, &certDigests, &hasSignCertNode)
		}
	}
	var activeQP qpCandidate
	var activeSP *c14nNode
	for _, cand := range qpList {
		spNode, _ := findC14NFirstDescendantByLocal(cand.node, cand.ctx, "SignedProperties")
		if spNode == nil {
			continue
		}
		for _, ct := range coveredTargets {
			if nodeContainsC14NTarget(ct, spNode) {
				activeQP = cand
				activeSP = spNode
				xadesSt.signedPropsCovered = true
				break
			}
		}
		if xadesSt.signedPropsCovered {
			break
		}
	}
	var activeQPEncap encapQPResult
	activeQPEncapLoaded := false
	if xadesSt.signedPropsCovered && activeQP.node != nil {
		encap, eerr := extractEncapFromQP(activeQP.node)
		if eerr != nil {
			return DigitalSignatureInfo{}, eerr
		}
		activeQPEncap = encap
		activeQPEncapLoaded = true
		xadesSt.encapsulatedCerts = encap.certs
		xadesSt.encapsulatedCRLs = encap.crls
		xadesSt.encapsulatedOCSPs = encap.ocsps
		verifyCertChain()
	}
	if err := verifyXAdESSigningCertDigests(certDigests, hasSignCertNode, leafCert, collectChain()); err != nil {
		info.Error = err.Error()
		return info, nil
	}
	if info.SignaturePurpose == "" {
		if commitmentDesc != "" {
			info.SignaturePurpose = commitmentDesc
		} else if commitmentID != "" {
			info.SignaturePurpose = commitmentID
		}
	}
	if len(manifestNodes) == len(manifestBlocks) {
		var realManifestRefs []xmlDSigReference
		for i, mb := range manifestBlocks {
			mn := manifestNodes[i]
			covered := false
			for _, ct := range coveredTargets {
				if nodeContainsC14NTarget(ct, mn) {
					covered = true
					break
				}
			}
			if covered {
				realManifestRefs = append(realManifestRefs, mb.refs...)
			}
		}
		activeManifestRefs = realManifestRefs
		populateSignedParts(activeManifestRefs)
	}
	for _, ref := range activeManifestRefs {
		if _, verr := verifyRef(ref); verr != nil {
			if errors.Is(verr, context.Canceled) || errors.Is(verr, context.DeadlineExceeded) {
				return DigitalSignatureInfo{}, verr
			}
			if cerr := ctx.Err(); cerr != nil {
				return DigitalSignatureInfo{}, cerr
			}
			info.Error = verr.Error()
			return info, nil
		}
	}
	info.Valid = true
	if activeQP.node == nil && len(qpList) > 0 {
		activeQP = qpList[0]
	}
	if xadesSt.signedPropsCovered && activeSP != nil && hasValidXAdESPolicyID(activeSP) {
		xadesSt.hasVerifiedPolicyID = true
	}
	if xadesSt.signedPropsCovered && activeSP != nil && !hasSignCertNode && len(certDigests) == 0 {
		if scNode, _ := findC14NFirstDescendantByLocal(activeSP, nil, "SigningCertificate"); scNode != nil {
			info.Valid = false
			info.Error = "missing SigningCertificate digest binding"
			return info, nil
		}
		if scNode, _ := findC14NFirstDescendantByLocal(activeSP, nil, "SigningCertificateV2"); scNode != nil {
			info.Valid = false
			info.Error = "missing SigningCertificate digest binding"
			return info, nil
		}
	}
	if activeQP.node != nil {
		if !activeQPEncapLoaded {
			encap, eerr := extractEncapFromQP(activeQP.node)
			if eerr != nil {
				return DigitalSignatureInfo{}, eerr
			}
			activeQPEncap = encap
			xadesSt.encapsulatedCerts = encap.certs
			xadesSt.encapsulatedCRLs = encap.crls
			xadesSt.encapsulatedOCSPs = encap.ocsps
			verifyCertChain()
		}
		eCertRaw := activeQPEncap.certRaw
		eCRLs := activeQPEncap.crls
		eOCSPs := activeQPEncap.ocsps
		hasCertVals := activeQPEncap.hasCertVals
		certValsOK := activeQPEncap.certValsOK
		hasRevVals := activeQPEncap.hasRevVals
		revValsOK := activeQPEncap.revValsOK
		uspNode, uspCtx := findC14NFirstDescendantByLocal(activeQP.node, activeQP.ctx, "UnsignedSignatureProperties")
		if uspNode != nil {
			childCtx := extendC14NContext(uspCtx, uspNode)
			sigValNode, sigValCtx := findC14NDirectChildByLocal(rootNode, "SignatureValue")
			kiNode, kiCtx := findC14NDirectChildByLocal(rootNode, "KeyInfo")
			candidateCertRaw := make([][]byte, 0, len(certs)+len(eCertRaw))
			for _, c := range certs {
				if c != nil && len(c.Raw) > 0 {
					candidateCertRaw = append(candidateCertRaw, c.Raw)
				}
			}
			candidateCertRaw = append(candidateCertRaw, eCertRaw...)
			certDigestCache := &xadesValueDigestCache{values: candidateCertRaw}
			crlDigestCache := &xadesValueDigestCache{values: eCRLs}
			ocspDigestCache := &xadesValueDigestCache{values: eOCSPs}
			c14nCache := make(map[xadesC14NCacheKey][]byte)
			c14nCacheBytes := 0
			cachedC14N := func(n *c14nNode, inh *c14nContext, spec c14nSpec, inc []string) []byte {
				if n == nil {
					return nil
				}
				incKey := ""
				if spec.exclusive && len(inc) > 0 {
					uniq := make([]string, 0, len(inc))
					seen := make(map[string]struct{}, len(inc))
					for _, pfx := range inc {
						if pfx == "" {
							continue
						}
						if _, exists := seen[pfx]; !exists {
							seen[pfx] = struct{}{}
							uniq = append(uniq, pfx)
						}
					}
					if len(uniq) > 1 {
						sort.Strings(uniq)
					}
					incKey = strings.Join(uniq, "\x00")
				}
				key := xadesC14NCacheKey{node: n, spec: spec, incKey: incKey}
				if b, ok := c14nCache[key]; ok {
					return b
				}
				b := canonicalizeC14NNode(n, inh, spec, inc)
				if len(c14nCache) < xadesC14NCacheMaxEntries && len(b) <= xadesC14NCacheMaxBytes-c14nCacheBytes {
					c14nCache[key] = b
					c14nCacheBytes += len(b)
				}
				return b
			}
			objCtx := extendC14NContext(nil, rootNode)
			var uncoveredObjects []*c14nNode
			for _, rch := range rootNode.children {
				if rch == nil || rch.isText || rch.isComment || rch.isPI || rch.local != "Object" {
					continue
				}
				if nodeContainsC14NTarget(rch, activeQP.node) {
					continue
				}
				isCovered := false
				for _, ct := range coveredTargets {
					if ct == rch || nodeContainsC14NTarget(ct, rch) {
						isCovered = true
						break
					}
				}
				if !isCovered {
					uncoveredObjects = append(uncoveredObjects, rch)
				}
			}
			archivePrefixState := make(map[crypto.Hash][]byte)
			archivePrefixErr := make(map[crypto.Hash]error)
			buildArchivePrefixHash := func(hashID crypto.Hash, hashNew func() hash.Hash) (hash.Hash, error) {
				if perr, failed := archivePrefixErr[hashID]; failed {
					return nil, perr
				}
				if state, ok := archivePrefixState[hashID]; ok {
					h := hashNew()
					if bu, uok := h.(encoding.BinaryUnmarshaler); uok {
						if uerr := bu.UnmarshalBinary(state); uerr == nil {
							return h, nil
						}
					}
				}
				h := hashNew()
				var dst io.Writer = h
				if ctx.Done() != nil {
					dst = &cryptoCtxWriter{ctx: ctx, w: h}
				}
				for _, vrd := range signedInfoRefData {
					if err := ctx.Err(); err != nil {
						return nil, err
					}
					if vrd.partPath != "" {
						rc, rerr := p.openPartExact(vrd.partPath)
						if rerr != nil {
							archivePrefixErr[hashID] = rerr
							return nil, rerr
						}
						_, cerr := io.Copy(dst, rc)
						_ = rc.Close()
						if cerr != nil {
							if !errors.Is(cerr, context.Canceled) && !errors.Is(cerr, context.DeadlineExceeded) {
								archivePrefixErr[hashID] = cerr
							}
							return nil, cerr
						}
					} else {
						if _, werr := dst.Write(vrd.payload); werr != nil {
							return nil, werr
						}
					}
				}
				if bm, mok := h.(encoding.BinaryMarshaler); mok {
					if state, merr := bm.MarshalBinary(); merr == nil {
						archivePrefixState[hashID] = state
					}
				}
				return h, nil
			}
			hasSigTS := false
			sigTSAllOK := true
			var firstValidSigTSTime string
			var maxSigTSTime time.Time
			var minSigAndRefsTSTime time.Time
			var maxSigAndRefsTSTime time.Time
			var minArchiveTSTime time.Time
			hasCompCertRefs := false
			compCertRefsOK := true
			hasCompRevRefs := false
			compRevRefsOK := true
			hasSigAndRefsTS := false
			hasSigAndRefsKind := false
			sigAndRefsTSAllOK := true
			hasArchiveTS := false
			archiveTSAllOK := true
			lastSigTSIdx := -1
			lastCompCertRefIdx := -1
			lastCompRevRefIdx := -1
			lastAttrRefIdx := -1
			lastSigAndRefsTSIdx := -1
			lastCertValsIdx := -1
			lastRevValsIdx := -1
			lastArchiveTSIdx := -1
			seenSigTSCnt := 0
			seenRefCnt := 0
			tsTokenCount := 0
			maxTSTokens := p.xadesMaxTimestampTokensLimit()
			tsaCertCandidates := collectChain()
			tsaVerifyOpts := opts.X509
			if opts.X509 != nil {
				copied := *opts.X509
				if copied.Intermediates != nil {
					copied.Intermediates = copied.Intermediates.Clone()
				} else {
					copied.Intermediates = x509.NewCertPool()
				}
				for _, c := range tsaCertCandidates {
					if c != nil {
						copied.Intermediates.AddCert(c)
					}
				}
				tsaVerifyOpts = &copied
			}
			for idx, ch := range uspNode.children {
				if err := ctx.Err(); err != nil {
					return DigitalSignatureInfo{}, err
				}
				if ch == nil || ch.isText || ch.isComment || ch.isPI {
					continue
				}
				switch ch.local {
				case "SignatureTimeStamp":
					hasSigTS = true
					lastSigTSIdx = idx
					seenSigTSCnt++
					if !sigTSAllOK {
						continue
					}
					tokens, tsAlg, tsInc := extractC14NTimestampSpec(ch)
					if len(tokens) == 0 {
						sigTSAllOK = false
						continue
					}
					tsSpec := c14nSpec{}
					tsC14NOK := true
					if tsAlg != "" {
						tsSpec, tsC14NOK = xmlDSigC14NAlgorithm(tsAlg)
					}
					for _, tok := range tokens {
						if err := ctx.Err(); err != nil {
							return DigitalSignatureInfo{}, err
						}
						tsTokenCount++
						if maxTSTokens > 0 && tsTokenCount > maxTSTokens {
							sigTSAllOK = false
							break
						}
						ok, tsTime, genTime := verifyRFC3161TimestampTokenDetailWithHashDepth(tok, func(_ crypto.Hash, hashNew func() hash.Hash, want []byte) bool {
							if !tsC14NOK || ctx.Err() != nil {
								return false
							}
							if sigValNode != nil {
								sigValC14N := cachedC14N(sigValNode, sigValCtx, tsSpec, tsInc)
								h := hashNew()
								h.Write(sigValC14N)
								if subtle.ConstantTimeCompare(h.Sum(nil), want) == 1 {
									return true
								}
							}
							if len(sigBytes) > 0 {
								h := hashNew()
								h.Write(sigBytes)
								if subtle.ConstantTimeCompare(h.Sum(nil), want) == 1 {
									return true
								}
							}
							return false
						}, tsaVerifyOpts, p.maxDepth, tsaCertCandidates...)
						if err := ctx.Err(); err != nil {
							return DigitalSignatureInfo{}, err
						}
						if !ok || genTime.IsZero() || (leafCert != nil && (genTime.Before(leafCert.NotBefore) || genTime.After(leafCert.NotAfter))) {
							sigTSAllOK = false
							break
						}
						if firstValidSigTSTime == "" && tsTime != "" {
							firstValidSigTSTime = tsTime
						}
						if verifiedSigTSTime.IsZero() {
							verifiedSigTSTime = genTime
						}
						if genTime.After(maxSigTSTime) {
							maxSigTSTime = genTime
						}
					}
				case "CompleteCertificateRefs", "CompleteCertificateRefsV2":
					hasCompCertRefs = true
					lastCompCertRefIdx = idx
					seenRefCnt++
					cRefs := extractXAdESDigestRefs(ch, "CertDigest")
					if hasCertVals {
						if !certValsOK {
							compCertRefsOK = false
						} else {
							matched, cerr := verifyXAdESDigestRefsAgainstValuesCached(ctx, cRefs, certDigestCache)
							if cerr != nil {
								return DigitalSignatureInfo{}, cerr
							}
							if !matched {
								compCertRefsOK = false
							}
						}
					} else if !verifyXAdESDigestRefsWellFormed(cRefs) {
						compCertRefsOK = false
					}
				case "CompleteRevocationRefs":
					hasCompRevRefs = true
					lastCompRevRefIdx = idx
					seenRefCnt++
					var crlRefs []xadesCertDigestRef
					var ocspRefs []xadesCertDigestRef
					for _, sub := range ch.children {
						if sub == nil || sub.isText || sub.isComment || sub.isPI {
							continue
						}
						if sub.local == "CRLRefs" {
							crlRefs = append(crlRefs, extractXAdESDigestRefs(sub, "DigestAlgAndValue")...)
						} else if sub.local == "OCSPRefs" {
							ocspRefs = append(ocspRefs, extractXAdESDigestRefs(sub, "DigestAlgAndValue")...)
						}
					}
					if len(crlRefs) == 0 && len(ocspRefs) == 0 {
						compRevRefsOK = false
					} else if hasRevVals {
						if !revValsOK {
							compRevRefsOK = false
						}
						if len(crlRefs) > 0 {
							matched, cerr := verifyXAdESDigestRefsAgainstValuesCached(ctx, crlRefs, crlDigestCache)
							if cerr != nil {
								return DigitalSignatureInfo{}, cerr
							}
							if !matched {
								compRevRefsOK = false
							}
						}
						if len(ocspRefs) > 0 {
							matched, cerr := verifyXAdESDigestRefsAgainstValuesCached(ctx, ocspRefs, ocspDigestCache)
							if cerr != nil {
								return DigitalSignatureInfo{}, cerr
							}
							if !matched {
								compRevRefsOK = false
							}
						}
					} else {
						if len(crlRefs) > 0 && !verifyXAdESDigestRefsWellFormed(crlRefs) {
							compRevRefsOK = false
						}
						if len(ocspRefs) > 0 && !verifyXAdESDigestRefsWellFormed(ocspRefs) {
							compRevRefsOK = false
						}
					}
				case "AttributeCertificateRefs", "AttributeRevocationRefs":
					lastAttrRefIdx = idx
					seenRefCnt++
				case "CertificateValues", "AttrAuthoritiesCertValues":
					lastCertValsIdx = idx
				case "RevocationValues", "AttributeRevocationValues":
					lastRevValsIdx = idx
				case "TimeStampValidationData":
					for _, sub := range ch.children {
						if sub == nil || sub.isText || sub.isComment || sub.isPI {
							continue
						}
						if sub.local == "CertificateValues" {
							lastCertValsIdx = idx
						} else if sub.local == "RevocationValues" {
							lastRevValsIdx = idx
						}
					}
				case "SigAndRefsTimeStamp", "RefsOnlyTimeStamp":
					hasSigAndRefsTS = true
					lastSigAndRefsTSIdx = idx
					isSigAndRefs := ch.local == "SigAndRefsTimeStamp"
					if isSigAndRefs {
						hasSigAndRefsKind = true
					}
					if !sigAndRefsTSAllOK {
						continue
					}
					tokens, tsAlg, tsInc := extractC14NTimestampSpec(ch)
					tsSpec := c14nSpec{}
					tsC14NOK := true
					if tsAlg != "" {
						tsSpec, tsC14NOK = xmlDSigC14NAlgorithm(tsAlg)
					}
					if len(tokens) == 0 || !tsC14NOK || seenRefCnt == 0 || (isSigAndRefs && seenSigTSCnt == 0) {
						sigAndRefsTSAllOK = false
						continue
					}
					for _, tok := range tokens {
						if err := ctx.Err(); err != nil {
							return DigitalSignatureInfo{}, err
						}
						tsTokenCount++
						if maxTSTokens > 0 && tsTokenCount > maxTSTokens {
							sigAndRefsTSAllOK = false
							break
						}
						ok, _, genTime := verifyRFC3161TimestampTokenDetailWithHashDepth(tok, func(_ crypto.Hash, hashNew func() hash.Hash, want []byte) bool {
							if ctx.Err() != nil {
								return false
							}
							h := hashNew()
							if isSigAndRefs {
								if sigValNode == nil {
									return false
								}
								h.Write(cachedC14N(sigValNode, sigValCtx, tsSpec, tsInc))
							}
							for pi, prev := range uspNode.children[:idx] {
								if pi&63 == 0 && ctx.Err() != nil {
									return false
								}
								if prev == nil || prev.isText || prev.isComment || prev.isPI {
									continue
								}
								switch prev.local {
								case "SignatureTimeStamp":
									if isSigAndRefs {
										h.Write(cachedC14N(prev, childCtx, tsSpec, tsInc))
									}
								case "CompleteCertificateRefs", "CompleteCertificateRefsV2", "CompleteRevocationRefs", "AttributeCertificateRefs", "AttributeRevocationRefs":
									h.Write(cachedC14N(prev, childCtx, tsSpec, tsInc))
								}
							}
							return subtle.ConstantTimeCompare(h.Sum(nil), want) == 1
						}, tsaVerifyOpts, p.maxDepth, tsaCertCandidates...)
						if err := ctx.Err(); err != nil {
							return DigitalSignatureInfo{}, err
						}
						if !ok || genTime.IsZero() || (!maxSigTSTime.IsZero() && genTime.Before(maxSigTSTime)) {
							sigAndRefsTSAllOK = false
							break
						}
						if minSigAndRefsTSTime.IsZero() || genTime.Before(minSigAndRefsTSTime) {
							minSigAndRefsTSTime = genTime
						}
						if genTime.After(maxSigAndRefsTSTime) {
							maxSigAndRefsTSTime = genTime
						}
					}
				case "ArchiveTimeStamp":
					hasArchiveTS = true
					lastArchiveTSIdx = idx
					if !archiveTSAllOK {
						continue
					}
					tokens, tsAlg, tsInc := extractC14NTimestampSpec(ch)
					tsSpec := c14nSpec{}
					tsC14NOK := true
					if tsAlg != "" {
						tsSpec, tsC14NOK = xmlDSigC14NAlgorithm(tsAlg)
					}
					if len(tokens) == 0 || !tsC14NOK || siNode == nil || sigValNode == nil || seenSigTSCnt == 0 {
						archiveTSAllOK = false
						continue
					}
					for _, tok := range tokens {
						if err := ctx.Err(); err != nil {
							return DigitalSignatureInfo{}, err
						}
						tsTokenCount++
						if maxTSTokens > 0 && tsTokenCount > maxTSTokens {
							archiveTSAllOK = false
							break
						}
						ok, _, genTime := verifyRFC3161TimestampTokenDetailWithHashDepth(tok, func(hashID crypto.Hash, hashNew func() hash.Hash, want []byte) bool {
							if ctx.Err() != nil {
								return false
							}
							h, herr := buildArchivePrefixHash(hashID, hashNew)
							if herr != nil {
								return false
							}
							h.Write(cachedC14N(siNode, siCtx, tsSpec, tsInc))
							h.Write(cachedC14N(sigValNode, sigValCtx, tsSpec, tsInc))
							if kiNode != nil {
								h.Write(cachedC14N(kiNode, kiCtx, tsSpec, tsInc))
							}
							for pi, prev := range uspNode.children[:idx] {
								if pi&63 == 0 && ctx.Err() != nil {
									return false
								}
								if prev == nil || prev.isText || prev.isComment || prev.isPI {
									continue
								}
								h.Write(cachedC14N(prev, childCtx, tsSpec, tsInc))
							}
							for oi, rch := range uncoveredObjects {
								if oi&63 == 0 && ctx.Err() != nil {
									return false
								}
								h.Write(cachedC14N(rch, objCtx, tsSpec, tsInc))
							}
							return subtle.ConstantTimeCompare(h.Sum(nil), want) == 1
						}, tsaVerifyOpts, p.maxDepth, tsaCertCandidates...)
						if err := ctx.Err(); err != nil {
							return DigitalSignatureInfo{}, err
						}
						if !ok || genTime.IsZero() || (!maxSigTSTime.IsZero() && genTime.Before(maxSigTSTime)) || (!maxSigAndRefsTSTime.IsZero() && genTime.Before(maxSigAndRefsTSTime)) {
							archiveTSAllOK = false
							break
						}
						if minArchiveTSTime.IsZero() || genTime.Before(minArchiveTSTime) {
							minArchiveTSTime = genTime
						}
					}
				}
			}
			if hasSigTS && hasSigAndRefsTS && !maxSigTSTime.IsZero() && !minSigAndRefsTSTime.IsZero() && minSigAndRefsTSTime.Before(maxSigTSTime) {
				sigAndRefsTSAllOK = false
			}
			if hasArchiveTS && !minArchiveTSTime.IsZero() {
				if (!maxSigTSTime.IsZero() && minArchiveTSTime.Before(maxSigTSTime)) || (!maxSigAndRefsTSTime.IsZero() && minArchiveTSTime.Before(maxSigAndRefsTSTime)) {
					archiveTSAllOK = false
				}
			}
			if hasSigTS {
				info.TimestampValid = sigTSAllOK
				if sigTSAllOK {
					info.TimestampTime = firstValidSigTSTime
				}
				if xadesSt.signedPropsCovered && sigTSAllOK {
					xadesSt.sigTimeStampValid = true
				}
			}
			if xadesSt.sigTimeStampValid && hasCompCertRefs && hasCompRevRefs && compCertRefsOK && compRevRefsOK {
				xadesSt.refsValid = true
			}
			sigAndRefsTSOrderOK := hasSigAndRefsTS &&
				lastCompCertRefIdx < lastSigAndRefsTSIdx &&
				lastCompRevRefIdx < lastSigAndRefsTSIdx &&
				lastAttrRefIdx < lastSigAndRefsTSIdx &&
				(!hasSigAndRefsKind || (lastSigTSIdx >= 0 && lastSigTSIdx < lastSigAndRefsTSIdx))
			if hasSigAndRefsTS {
				if !sigAndRefsTSAllOK || !sigAndRefsTSOrderOK {
					xadesSt.hasSigAndRefsTSFailed = true
					xadesSt.hasExtraTSFailed = true
				} else if xadesSt.refsValid {
					xadesSt.sigAndRefsTSValid = true
				}
			}
			if xadesSt.refsValid && xadesSt.sigAndRefsTSValid && hasCertVals && hasRevVals && certValsOK && revValsOK && !xadesSt.hasSigAndRefsTSFailed {
				xadesSt.valuesValid = true
			}
			archiveTSOrderOK := hasArchiveTS &&
				lastSigTSIdx >= 0 && lastSigTSIdx < lastArchiveTSIdx &&
				lastCompCertRefIdx < lastArchiveTSIdx &&
				lastCompRevRefIdx < lastArchiveTSIdx &&
				lastAttrRefIdx < lastArchiveTSIdx &&
				lastSigAndRefsTSIdx < lastArchiveTSIdx &&
				lastCertValsIdx < lastArchiveTSIdx &&
				lastRevValsIdx < lastArchiveTSIdx
			presentRefsOK := (!hasCompCertRefs || compCertRefsOK) && (!hasCompRevRefs || compRevRefsOK)
			presentValsOK := (!hasCertVals || certValsOK) && (!hasRevVals || revValsOK)
			if hasArchiveTS {
				if !archiveTSAllOK {
					xadesSt.hasExtraTSFailed = true
				} else if xadesSt.sigTimeStampValid && archiveTSOrderOK && !xadesSt.hasSigAndRefsTSFailed && presentRefsOK && presentValsOK {
					if xadesSt.valuesValid || (hasCertVals && hasRevVals) || (hasCertVals && !hasRevVals && !hasCompRevRefs) || (len(certs) > 0 && hasRevVals && !hasCertVals) {
						xadesSt.archiveLTReady = true
						xadesSt.archiveTSValid = true
					}
				}
			}
			if xadesSt.hasExtraTSFailed {
				info.TimestampValid = false
			}
		}
	}
	info.XAdESLevel = detectXAdESLevel(xadesSt)
	if opts.X509 != nil && leafCert != nil {
		verifyNow := time.Now()
		if !opts.X509.CurrentTime.IsZero() {
			verifyNow = opts.X509.CurrentTime
		}
		if info.TimestampValid && !verifiedSigTSTime.IsZero() && !verifiedSigTSTime.After(verifyNow) {
			verifyCertChainAt(verifiedSigTSTime.UTC())
		} else if !info.CertChainValid && len(xadesSt.encapsulatedCerts) > 0 {
			verifyCertChain()
		}
	}
	if rerr := runRevocation(); rerr != nil {
		return DigitalSignatureInfo{}, rerr
	}
	return info, nil
}

// hasFastRaw 判断待写出部件当前是否有效绑定自研高速ZIP原始压缩流直拷源
// 返回: bool 是否可直接从fastZip零解压直拷
func (pt *opcWriterPart) hasFastRaw() bool {
	return pt != nil && pt.rawZip != nil && pt.rawIdx >= 0 && len(pt.data) == 0 && (!pt.rawFileBound || pt.rawFile != nil)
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
		w.parts[idx] = opcWriterPart{name: cleaned, contentType: contentType, data: data, rawIdx: -1}
		return
	}
	w.partIndex[key] = len(w.parts)
	w.parts = append(w.parts, opcWriterPart{name: cleaned, contentType: contentType, data: data, rawIdx: -1})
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
		w.parts[idx] = opcWriterPart{name: cleaned, contentType: contentType, rawFile: zf, rawIdx: -1, rawFileBound: true}
		return
	}
	w.partIndex[key] = len(w.parts)
	w.parts = append(w.parts, opcWriterPart{name: cleaned, contentType: contentType, rawFile: zf, rawIdx: -1, rawFileBound: true})
}

// addRawFastPart 向OPC写出器添加来自高速只读ZIP容器的原始压缩流零重压直拷部件条目
// 入参: name 部件路径, contentType MIME内容类型, fz 高速只读ZIP读取器, rawIdx 条目下标, zf 可选标准兼容条目
func (w *opcWriter) addRawFastPart(name, contentType string, fz *opcFastZipReader, rawIdx int, zf *zip.File) {
	cleaned := cleanOPCPartPath(name)
	if cleaned == "" || fz == nil || rawIdx < 0 || rawIdx >= len(fz.entries) {
		return
	}
	pt := opcWriterPart{
		name:         cleaned,
		contentType:  contentType,
		rawFile:      zf,
		rawZip:       fz,
		rawIdx:       rawIdx,
		rawFileBound: zf != nil,
	}
	key := strings.ToLower(cleaned)
	if idx, exists := w.partIndex[key]; exists {
		w.parts[idx] = pt
		return
	}
	w.partIndex[key] = len(w.parts)
	w.parts = append(w.parts, pt)
}

// addRootRel 向OPC写出器添加根级关系条目
// 入参: id 关系ID, relType 关系类型URI, target 目标路径
func (w *opcWriter) addRootRel(id, relType, target string) {
	w.rootRels = append(w.rootRels, opcRel{ID: id, Type: relType, Target: target})
}

// resolveRelSourceKey 将关系源部件路径按大小写无关规则确定性归并至已有部件或关系键的规范路径
// 入参: part 源部件路径
// 返回: string 规范化源部件路径（空串表示包级根关系）
func (w *opcWriter) resolveRelSourceKey(part string) string {
	cleaned := cleanOPCPartPath(part)
	if cleaned == "" {
		return ""
	}
	norm := strings.ToLower(cleaned)
	if idx, ok := w.partIndex[norm]; ok {
		target := w.parts[idx].name
		var mergeKeys []string
		for k := range w.partRels {
			if k != target && strings.ToLower(k) == norm {
				mergeKeys = append(mergeKeys, k)
			}
		}
		if len(mergeKeys) > 1 {
			sort.Strings(mergeKeys)
		}
		for _, k := range mergeKeys {
			dst := w.partRels[target]
			for _, r := range w.partRels[k] {
				dst = upsertOPCRel(dst, r)
			}
			w.partRels[target] = dst
			delete(w.partRels, k)
		}
		return target
	}
	if _, exists := w.partRels[cleaned]; exists {
		return cleaned
	}
	best := ""
	for k := range w.partRels {
		if strings.ToLower(k) == norm && (best == "" || k < best) {
			best = k
		}
	}
	if best != "" {
		return best
	}
	return cleaned
}

// addPartRel 向OPC写出器添加指定部件的局部关系条目
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径
func (w *opcWriter) addPartRel(part, id, relType, target string) {
	cleaned := w.resolveRelSourceKey(part)
	w.partRels[cleaned] = append(w.partRels[cleaned], opcRel{ID: id, Type: relType, Target: target})
}

// addPartRelWithMode 向OPC写出器添加带可选TargetMode的部件局部关系条目
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径或外部链接, targetMode 目标模式
func (w *opcWriter) addPartRelWithMode(part, id, relType, target, targetMode string) {
	cleaned := w.resolveRelSourceKey(part)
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

// removePart 从OPC写出器中移除指定路径部件并维护索引一致性
// 入参: name 部件路径
func (w *opcWriter) removePart(name string) {
	key := normalizeOPCPartName(name)
	idx, ok := w.partIndex[key]
	if !ok {
		return
	}
	w.parts = append(w.parts[:idx], w.parts[idx+1:]...)
	delete(w.partIndex, key)
	for i := idx; i < len(w.parts); i++ {
		w.partIndex[strings.ToLower(w.parts[i].name)] = i
	}
}

// applyExtra 按统一后处理顺序应用压缩级别、自定义内容类型/部件/关系、全路径剥宏与打印机配置、变体、自定义XML、缩略图/VBA、MIP合并及Strict标记
// 入参: cfg 内部写出配置
func (w *opcWriter) applyExtra(cfg writeConfig) {
	if w == nil {
		return
	}
	if err := cfg.validate(); err != nil {
		w.err = err
		return
	}
	w.extraApplied = true
	w.strictConformance = cfg.strictConformance
	w.stripPrinterSettings = cfg.stripPrinterSettings
	w.stripExternalLinks = cfg.stripExternalLinks
	w.maxMemoryBytes = cfg.maxMemoryBytes
	if cfg.deterministic {
		w.deterministic = true
		w.deterministicModTime = cfg.effectiveDeterministicModTime()
	}
	if cfg.hasCompressionLevel {
		w.setCompressionLevel(cfg.compressionLevel)
	}
	for _, ct := range cfg.extraContentTypes {
		if cfg.stripMacros && isOPCMacroContentType(ct.contentType) {
			continue
		}
		if cfg.stripPrinterSettings && isOPCPrinterSettingsContentType(ct.contentType) {
			continue
		}
		w.setDefaultContentType(ct.ext, ct.contentType)
	}
	for _, ep := range cfg.extraParts {
		if isOPCEscapingPath(ep.Path) {
			w.err = fmt.Errorf("%w: invalid extra part path %q", ErrInvalidArgument, ep.Path)
			return
		}
		cleaned := cleanOPCPartPath(ep.Path)
		if cleaned == "" {
			if strings.Trim(strings.TrimSpace(ep.Path), "/\\") != "" {
				w.err = fmt.Errorf("%w: invalid extra part path %q", ErrInvalidArgument, ep.Path)
				return
			}
			continue
		}
		norm := strings.ToLower(cleaned)
		if norm == "[content_types].xml" {
			w.err = fmt.Errorf("%w: cannot override [Content_Types].xml via extra part", ErrInvalidArgument)
			return
		}
		if cfg.stripMacros && isOPCMacroPart(cleaned) {
			continue
		}
		if cfg.stripPrinterSettings && isOPCPrinterSettingsPart(cleaned) {
			continue
		}
		if strings.HasSuffix(norm, ".rels") {
			srcPart, isRels := opcSourcePartFromRelsPath(cleaned)
			if !isRels {
				w.err = fmt.Errorf("%w: invalid relationships part path %q", ErrInvalidArgument, ep.Path)
				return
			}
			w.removePart(cleaned)
			parsedRels, perr := parseRelsXMLBytesCheckedWithDepth(ep.Data, w.srcMaxDepth)
			if perr != nil {
				w.err = perr
				return
			}
			if cfg.stripExternalLinks {
				parsedRels = filterExternalLinkOPCRels(parsedRels)
			}
			if srcPart == "" {
				w.rootRels = parsedRels
			} else {
				canonSrc := w.resolveRelSourceKey(srcPart)
				if len(parsedRels) == 0 {
					delete(w.partRels, canonSrc)
				} else {
					w.partRels[canonSrc] = parsedRels
				}
			}
			continue
		}
		w.addPart(cleaned, ep.ContentType, ep.Data)
		if w.explicitExtraParts == nil {
			w.explicitExtraParts = make(map[string]bool)
		}
		w.explicitExtraParts[norm] = true
	}
	for _, er := range cfg.extraRels {
		if strings.TrimSpace(er.rel.Type) == "" || strings.TrimSpace(er.rel.Target) == "" {
			continue
		}
		if isOPCEscapingPath(er.sourcePart) || (strings.Trim(strings.TrimSpace(er.sourcePart), "/\\") != "" && cleanOPCPartPath(er.sourcePart) == "") {
			w.err = fmt.Errorf("%w: invalid extra relationship source %q", ErrInvalidArgument, er.sourcePart)
			return
		}
		if !strings.EqualFold(er.rel.TargetMode, "External") && resolveOPCRelTargetPath(er.sourcePart, er.rel.Target) == "" {
			w.err = fmt.Errorf("%w: invalid extra relationship target %q", ErrInvalidArgument, er.rel.Target)
			return
		}
		rel := opcRel{
			ID:         er.rel.ID,
			Type:       er.rel.Type,
			Target:     er.rel.Target,
			TargetMode: er.rel.TargetMode,
		}
		if cfg.stripMacros && isOPCMacroRel(nil, er.sourcePart, rel) {
			continue
		}
		if cfg.stripPrinterSettings && isOPCPrinterSettingsRel(nil, er.sourcePart, rel) {
			continue
		}
		if cfg.stripExternalLinks && isOPCExternalLinkRel(rel) {
			continue
		}
		if cleanOPCPartPath(er.sourcePart) == "" {
			w.rootRels = upsertOPCRel(w.rootRels, rel)
		} else {
			canonSrc := w.resolveRelSourceKey(er.sourcePart)
			w.partRels[canonSrc] = upsertOPCRel(w.partRels[canonSrc], rel)
		}
	}
	partLimit := opcMaxPartBytes
	if w.hasSrcLimits {
		partLimit = w.srcMaxPartBytes
	}
	effPartCT := func(pt opcWriterPart) string {
		return pt.contentType
	}
	mainPart := findMainDocumentPartFromRootRels(w.rootRels)
	mainNorm := normalizeOPCPartName(mainPart)
	if cfg.stripMacros {
		macroParts := make(map[string]bool)
		for _, pt := range w.parts {
			norm := strings.ToLower(pt.name)
			if isOPCMacroPart(pt.name) || (norm != mainNorm && isOPCMacroContentType(effPartCT(pt))) {
				macroParts[norm] = true
			}
		}
		collectMacroRelTargets := func(srcPart string, rels []opcRel) {
			for _, r := range rels {
				if isOPCMacroRel(nil, srcPart, r) && !strings.EqualFold(r.TargetMode, "External") {
					if tgt := resolveOPCRelTargetPath(srcPart, r.Target); tgt != "" && tgt != mainNorm {
						macroParts[tgt] = true
					}
				}
			}
		}
		collectMacroRelTargets("", w.rootRels)
		for sp, rels := range w.partRels {
			collectMacroRelTargets(sp, rels)
		}
		for {
			added := false
			for sp, rels := range w.partRels {
				if !macroParts[normalizeOPCPartName(sp)] {
					continue
				}
				for _, r := range rels {
					if strings.EqualFold(r.TargetMode, "External") {
						continue
					}
					if tgt := resolveOPCRelTargetPath(sp, r.Target); tgt != "" && tgt != mainNorm && !macroParts[tgt] {
						if isOPCMacroRel(nil, sp, r) || isOPCMacroPart(tgt) {
							macroParts[tgt] = true
							added = true
						} else if idx, ok := w.partIndex[tgt]; ok && isOPCMacroContentType(effPartCT(w.parts[idx])) {
							macroParts[tgt] = true
							added = true
						}
					}
				}
			}
			if !added {
				break
			}
		}
		for i := len(w.parts) - 1; i >= 0; i-- {
			if macroParts[strings.ToLower(w.parts[i].name)] {
				w.removePart(w.parts[i].name)
			}
		}
		keptRoot := make([]opcRel, 0, len(w.rootRels))
		for _, r := range w.rootRels {
			if isOPCMacroRel(nil, "", r) {
				continue
			}
			if !strings.EqualFold(r.TargetMode, "External") && macroParts[resolveOPCRelTargetPath("", r.Target)] {
				continue
			}
			keptRoot = append(keptRoot, r)
		}
		w.rootRels = keptRoot
		droppedMainMacroRIDs := make(map[string]bool)
		for sp, rels := range w.partRels {
			spNorm := normalizeOPCPartName(sp)
			if macroParts[spNorm] || isOPCMacroPart(sp) {
				delete(w.partRels, sp)
				continue
			}
			spIsMain := mainNorm != "" && spNorm == mainNorm
			filtered := make([]opcRel, 0, len(rels))
			for _, r := range rels {
				drop := isOPCMacroRel(nil, sp, r)
				if !drop && !strings.EqualFold(r.TargetMode, "External") && macroParts[resolveOPCRelTargetPath(sp, r.Target)] {
					drop = true
				}
				if drop {
					if spIsMain && r.ID != "" {
						droppedMainMacroRIDs[r.ID] = true
					}
					continue
				}
				filtered = append(filtered, r)
			}
			if len(filtered) == 0 {
				delete(w.partRels, sp)
			} else {
				w.partRels[sp] = filtered
			}
		}
		if len(droppedMainMacroRIDs) > 0 && mainNorm != "" {
			if idx, ok := w.partIndex[mainNorm]; ok {
				raw := w.parts[idx].data
				if len(raw) == 0 && w.parts[idx].hasFastRaw() {
					b, rerr := w.parts[idx].rawZip.readEntryBytesBounded(w.parts[idx].rawIdx, 0, mainNorm, partLimit, nil, nil, nil, nil, nil)
					if rerr != nil {
						w.err = rerr
						return
					}
					raw = b
				} else if len(raw) == 0 && w.parts[idx].rawFile != nil {
					b, rerr := readOPCZipFileBounded(w.parts[idx].rawFile, mainNorm, partLimit, nil, nil)
					if rerr != nil {
						w.err = rerr
						return
					}
					raw = b
				}
				cleanedWB, changed, serr := stripWorkbookMacroSheetRefsWithDepth(raw, droppedMainMacroRIDs, w.srcMaxDepth)
				if serr != nil {
					w.err = serr
					return
				}
				if changed {
					w.parts[idx].data = cleanedWB
					w.parts[idx].rawFile = nil
					w.parts[idx].rawZip = nil
					w.parts[idx].rawIdx = -1
				}
			}
		}
		for i := range w.parts {
			if normalizeOPCPartName(w.parts[i].name) != mainNorm && isOPCMacroContentType(w.parts[i].contentType) {
				w.parts[i].contentType = "application/octet-stream"
			}
		}
		opcStripMacroDefaults(w.defaults, func(ext string) bool {
			for _, pt := range w.parts {
				if pt.contentType == "" && strings.TrimPrefix(path.Ext(strings.ToLower(pt.name)), ".") == ext {
					return true
				}
			}
			return false
		})
	}
	if cfg.stripPrinterSettings {
		printerParts := make(map[string]bool)
		for _, pt := range w.parts {
			norm := strings.ToLower(pt.name)
			if isOPCPrinterSettingsPart(pt.name) || (norm != mainNorm && isOPCPrinterSettingsContentType(effPartCT(pt))) {
				printerParts[norm] = true
			}
		}
		collectPrinterRelTargets := func(srcPart string, rels []opcRel) {
			for _, r := range rels {
				if isOPCPrinterSettingsRel(nil, srcPart, r) && !strings.EqualFold(r.TargetMode, "External") {
					if tgt := resolveOPCRelTargetPath(srcPart, r.Target); tgt != "" && tgt != mainNorm {
						printerParts[tgt] = true
					}
				}
			}
		}
		collectPrinterRelTargets("", w.rootRels)
		for sp, rels := range w.partRels {
			collectPrinterRelTargets(sp, rels)
		}
		for i := len(w.parts) - 1; i >= 0; i-- {
			if printerParts[strings.ToLower(w.parts[i].name)] {
				w.removePart(w.parts[i].name)
			}
		}
		keptRoot := make([]opcRel, 0, len(w.rootRels))
		for _, r := range w.rootRels {
			if isOPCPrinterSettingsRel(nil, "", r) {
				continue
			}
			if !strings.EqualFold(r.TargetMode, "External") && printerParts[resolveOPCRelTargetPath("", r.Target)] {
				continue
			}
			keptRoot = append(keptRoot, r)
		}
		w.rootRels = keptRoot
		for sp, rels := range w.partRels {
			spNorm := normalizeOPCPartName(sp)
			if printerParts[spNorm] || isOPCPrinterSettingsPart(sp) {
				delete(w.partRels, sp)
				continue
			}
			filtered := make([]opcRel, 0, len(rels))
			for _, r := range rels {
				if isOPCPrinterSettingsRel(nil, sp, r) {
					continue
				}
				if !strings.EqualFold(r.TargetMode, "External") && printerParts[resolveOPCRelTargetPath(sp, r.Target)] {
					continue
				}
				filtered = append(filtered, r)
			}
			if len(filtered) == 0 {
				delete(w.partRels, sp)
			} else {
				w.partRels[sp] = filtered
			}
		}
		for i := range w.parts {
			if isOPCPrinterSettingsContentType(w.parts[i].contentType) {
				w.parts[i].contentType = "application/octet-stream"
			}
		}
		opcStripPrinterSettingsDefaults(w.defaults, func(ext string) bool {
			for _, pt := range w.parts {
				if pt.contentType == "" && strings.TrimPrefix(path.Ext(strings.ToLower(pt.name)), ".") == ext {
					return true
				}
			}
			return false
		})
	}
	if cfg.stripExternalLinks {
		w.rootRels = filterExternalLinkOPCRels(w.rootRels)
		for sp, rels := range w.partRels {
			filtered := filterExternalLinkOPCRels(rels)
			if len(filtered) == 0 {
				delete(w.partRels, sp)
			} else {
				w.partRels[sp] = filtered
			}
		}
	}
	if mainPart != "" && (cfg.documentVariant != "" || cfg.stripMacros || len(cfg.vbaProject) > 0) {
		key := normalizeOPCPartName(mainPart)
		if idx, ok := w.partIndex[key]; ok {
			origCT := w.parts[idx].contentType
			format := formatFromContentType(origCT)
			if format == "" {
				switch {
				case strings.HasPrefix(key, "word/"):
					format = FormatDOCX
				case strings.HasPrefix(key, "xl/"):
					format = FormatXLSX
				case strings.HasPrefix(key, "ppt/"):
					format = FormatPPTX
				}
			}
			if format != "" {
				w.parts[idx].contentType = resolveMainContentType(format, cfg, origCT)
			}
		}
	}
	if len(cfg.customXMLParts) > 0 {
		curMain := findMainDocumentPartFromRootRels(w.rootRels)
		for _, cp := range cfg.customXMLParts {
			itemPath, propsPath := allocCustomXMLPaths(cp, w.hasPart)
			w.addPart(itemPath, ctXML, cp.Data)
			propsData := cp.PropsXML
			if len(propsData) == 0 {
				propsData = buildCustomXMLPropsWithDeterministic(cp.ItemID, cp.SchemaURIs, cp.Data, w.deterministic)
			}
			w.addPart(propsPath, ctCustomXMLProps, propsData)
			propsRelTarget := opcRelRelativePath(itemPath, propsPath)
			propsRID := nextAvailableRelID(w.partRels[itemPath])
			w.addPartRel(itemPath, propsRID, relTypeCustomXMLProps, propsRelTarget)
			if curMain != "" {
				itemRelTarget := opcRelRelativePath(curMain, itemPath)
				mainRID := nextAvailableRelID(w.partRels[curMain])
				w.addPartRel(curMain, mainRID, relTypeCustomXML, itemRelTarget)
			} else {
				rootRID := nextAvailableRelID(w.rootRels)
				w.addRootRel(rootRID, relTypeCustomXML, itemPath)
			}
		}
	}
	if cfg.hasThumbnail || (!cfg.stripMacros && len(cfg.vbaProject) > 0) {
		writeOptionalThumbnailAndVBA(w, findMainDocumentPartFromRootRels(w.rootRels), cfg)
	}
	if len(cfg.sensitivityLabels) > 0 {
		if err := applySensitivityLabelsToOPCWriter(w, cfg.sensitivityLabels); err != nil {
			w.err = err
			return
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
	w.srcRawSize = srcPkg.rawSize
	w.srcMaxPartBytes = srcPkg.maxPartBytes
	w.srcMaxTotalBytes = srcPkg.maxTotalBytes
	w.srcMaxStreamBytes = srcPkg.maxStreamBytes
	w.srcMaxDepth = srcPkg.maxDepth
	w.hasSrcLimits = true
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
		if srcPkg.fastZip != nil {
			if fidx, fok := srcPkg.fastZip.lookup(norm); fok {
				var zf *zip.File
				if srcPkg.files != nil {
					zf = srcPkg.files[norm]
				}
				w.addRawFastPart(part, ct, srcPkg.fastZip, fidx, zf)
			} else if zf, ok := srcPkg.files[norm]; ok && zf != nil {
				w.addRawZipPart(part, ct, zf)
			} else {
				data, err := srcPkg.readPart(part)
				if err != nil {
					return err
				}
				w.addPart(part, ct, data)
			}
		} else if zf, ok := srcPkg.files[norm]; ok && zf != nil {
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
	cleaned := w.resolveRelSourceKey(partName)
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
	reservedIDs := make(map[string]bool, len(dst)+len(srcRels))
	reservedLower := make(map[string]bool, len(dst)+len(srcRels))
	seenKeys := make(map[string]bool, len(dst)+len(srcRels))
	for _, r := range dst {
		if r.ID != "" {
			usedIDs[r.ID] = true
			reservedIDs[r.ID] = true
			reservedLower[strings.ToLower(r.ID)] = true
		}
		seenKeys[opcRelDedupKey(srcPkg, cleaned, r)] = true
	}
	for _, r := range srcRels {
		if r.ID != "" {
			reservedIDs[r.ID] = true
			reservedLower[strings.ToLower(r.ID)] = true
		}
	}
	nextRID := func() string {
		for i := 1; ; i++ {
			id := "rId" + strconv.Itoa(i)
			low := strings.ToLower(id)
			if !usedIDs[id] && !reservedIDs[id] && !reservedLower[low] {
				usedIDs[id] = true
				reservedIDs[id] = true
				reservedLower[low] = true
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
func (w *opcWriter) setProperties(props DocumentProperties) {
	w.props = props
	w.hasProps = true
}

// writeTo 将完整OPC容器以高速池化DEFLATE流写出至目标Writer（含非默认属性路径脱敏更新、Strict流式边转边写与重叠ZIP防放大）
// 入参: out 目标输出流
// 返回: error 压缩、校验或写出错误
func (w *opcWriter) writeTo(out io.Writer) error {
	if w.err != nil {
		return w.err
	}
	parts := make([]opcWriterPart, len(w.parts))
	copy(parts, w.parts)
	partExists := make(map[string]bool, len(parts)+2)
	for _, pt := range parts {
		partExists[strings.ToLower(pt.name)] = true
	}
	rootRels := make([]opcRel, len(w.rootRels))
	copy(rootRels, w.rootRels)
	partLimit := opcMaxPartBytes
	totalLimit := opcMaxTotalBytes
	explicitStream := opcMaxStreamPartBytes
	if w.hasSrcLimits {
		partLimit = w.srcMaxPartBytes
		totalLimit = w.srcMaxTotalBytes
		explicitStream = w.srcMaxStreamBytes
	}
	if w.hasProps {
		removePartByNorm := func(targetNorm string) {
			if targetNorm == "" || !partExists[targetNorm] {
				return
			}
			kept := parts[:0]
			for _, pt := range parts {
				if strings.ToLower(pt.name) == targetNorm {
					continue
				}
				kept = append(kept, pt)
			}
			parts = kept
			delete(partExists, targetNorm)
		}
		upsertPart := func(name, ct string, data []byte) {
			norm := strings.ToLower(name)
			for i := range parts {
				if strings.ToLower(parts[i].name) == norm {
					parts[i] = opcWriterPart{name: name, contentType: ct, data: data}
					partExists[norm] = true
					return
				}
			}
			parts = append(parts, opcWriterPart{name: name, contentType: ct, data: data})
			partExists[norm] = true
		}
		nextRID := func() string {
			usedIDs := make(map[string]bool, len(rootRels)+3)
			for _, r := range rootRels {
				usedIDs[r.ID] = true
			}
			for i := 1; ; i++ {
				id := "rId" + strconv.Itoa(i)
				if !usedIDs[id] {
					return id
				}
			}
		}
		if w.props.isZero() {
			dropNorms := map[string]bool{
				"docprops/core.xml":   true,
				"docprops/app.xml":    true,
				"docprops/custom.xml": true,
			}
			keptRels := make([]opcRel, 0, len(rootRels))
			for _, r := range rootRels {
				if matchRelType(r.Type, relTypeCoreProps) || matchRelType(r.Type, relTypeExtProps) || matchRelType(r.Type, relTypeCustomProps) {
					if !strings.EqualFold(r.TargetMode, "External") {
						if t := normalizeOPCPartName(r.Target); t != "" {
							dropNorms[t] = true
						}
					}
					continue
				}
				keptRels = append(keptRels, r)
			}
			rootRels = keptRels
			for dn := range dropNorms {
				if !w.explicitExtraParts[dn] {
					removePartByNorm(dn)
				}
			}
			if !w.explicitExtraParts["docprops/core.xml"] {
				upsertPart("docProps/core.xml", ctCoreProps, buildCorePropsXML(DocumentProperties{}))
			}
			rootRels = append(rootRels, opcRel{ID: nextRID(), Type: relTypeCoreProps, Target: "docProps/core.xml"})
		} else {
			pickWriterPropRel := func(relType, defaultTarget string) (string, int, map[string]bool) {
				target := defaultTarget
				validIdx := -1
				firstIdx := -1
				dropNorms := make(map[string]bool)
				for i, r := range rootRels {
					if !matchRelType(r.Type, relType) {
						continue
					}
					if firstIdx < 0 {
						firstIdx = i
					}
					if tgt := resolveSafeInternalPropTarget(r.Target, r.TargetMode); tgt != "" {
						if validIdx < 0 {
							validIdx = i
							target = tgt
						} else {
							dropNorms[strings.ToLower(tgt)] = true
						}
					}
				}
				keepIdx := validIdx
				if keepIdx < 0 {
					keepIdx = firstIdx
				}
				return target, keepIdx, dropNorms
			}
			syncWriterPropRel := func(relType string, keepIdx int, target string) {
				kept := make([]opcRel, 0, len(rootRels)+1)
				inserted := false
				for i, r := range rootRels {
					if matchRelType(r.Type, relType) {
						if i == keepIdx {
							id := strings.TrimSpace(r.ID)
							if id == "" || !isValidXMLNCName(id) {
								id = nextRID()
							}
							r.ID = id
							r.Target = target
							r.TargetMode = ""
							kept = append(kept, r)
							inserted = true
						}
						continue
					}
					kept = append(kept, r)
				}
				if !inserted {
					kept = append(kept, opcRel{ID: nextRID(), Type: relType, Target: target})
				}
				rootRels = kept
			}
			coreTarget, coreRelIdx, dropCoreNorms := pickWriterPropRel(relTypeCoreProps, "docProps/core.xml")
			coreNorm := strings.ToLower(coreTarget)
			if coreNorm != "docprops/core.xml" && !w.explicitExtraParts["docprops/core.xml"] {
				dropCoreNorms["docprops/core.xml"] = true
			}
			syncWriterPropRel(relTypeCoreProps, coreRelIdx, coreTarget)
			for dn := range dropCoreNorms {
				if dn != coreNorm && !w.explicitExtraParts[dn] {
					removePartByNorm(dn)
				}
			}
			if !w.explicitExtraParts[coreNorm] {
				upsertPart(coreTarget, ctCoreProps, buildCorePropsXML(w.props))
			}
			if w.props.hasAppProps() {
				appTarget, appRelIdx, dropAppNorms := pickWriterPropRel(relTypeExtProps, "docProps/app.xml")
				appNorm := strings.ToLower(appTarget)
				if appNorm != "docprops/app.xml" && !w.explicitExtraParts["docprops/app.xml"] {
					dropAppNorms["docprops/app.xml"] = true
				}
				syncWriterPropRel(relTypeExtProps, appRelIdx, appTarget)
				for dn := range dropAppNorms {
					if dn != appNorm && !w.explicitExtraParts[dn] {
						removePartByNorm(dn)
					}
				}
				if !w.explicitExtraParts[appNorm] {
					upsertPart(appTarget, ctExtProps, buildAppPropsXML(w.props))
				}
			} else {
				dropAppNorms := map[string]bool{"docprops/app.xml": true}
				keptAppRels := make([]opcRel, 0, len(rootRels))
				for _, r := range rootRels {
					if matchRelType(r.Type, relTypeExtProps) {
						if tgt := resolveSafeInternalPropTarget(r.Target, r.TargetMode); tgt != "" {
							dropAppNorms[strings.ToLower(tgt)] = true
						}
						continue
					}
					keptAppRels = append(keptAppRels, r)
				}
				rootRels = keptAppRels
				for dn := range dropAppNorms {
					if !w.explicitExtraParts[dn] {
						removePartByNorm(dn)
					}
				}
			}
			if len(w.props.Custom) > 0 {
				customTarget, customRelIdx, _ := pickWriterPropRel(relTypeCustomProps, "docProps/custom.xml")
				customNorm := strings.ToLower(customTarget)
				if !partExists[customNorm] {
					upsertPart(customTarget, ctCustomProps, buildCustomPropsXML(w.props.Custom))
				} else {
					for idx := range parts {
						if strings.ToLower(parts[idx].name) == customNorm {
							var raw []byte
							if parts[idx].hasFastRaw() {
								var rerr error
								raw, rerr = parts[idx].rawZip.readEntryBytesBounded(parts[idx].rawIdx, 0, customNorm, partLimit, nil, nil, nil, nil, nil)
								if rerr != nil {
									return rerr
								}
							} else if parts[idx].rawFile != nil {
								var rerr error
								raw, rerr = readOPCZipFileBounded(parts[idx].rawFile, customNorm, partLimit, nil, nil)
								if rerr != nil {
									return rerr
								}
							} else {
								raw = parts[idx].data
							}
							var existing []DocumentCustomProperty
							if len(raw) > 0 {
								var perr error
								existing, perr = parseCustomPropsXMLStrictWithDepth(raw, w.srcMaxDepth)
								if perr != nil {
									return perr
								}
							}
							merged := mergeCustomPropsWithLabels(existing, true, w.props.Custom, nil)
							parts[idx].contentType = ctCustomProps
							parts[idx].data = buildCustomPropsXML(merged)
							parts[idx].rawFile = nil
							parts[idx].rawZip = nil
							parts[idx].rawIdx = -1
							break
						}
					}
				}
				syncWriterPropRel(relTypeCustomProps, customRelIdx, customTarget)
			}
		}
	}
	partRelsMap := make(map[string][]opcRel, len(w.partRels))
	relCanonByNorm := make(map[string]string, len(w.partRels))
	rawRelKeys := make([]string, 0, len(w.partRels))
	for rp := range w.partRels {
		rawRelKeys = append(rawRelKeys, rp)
	}
	sort.Strings(rawRelKeys)
	for _, rp := range rawRelKeys {
		rels := w.partRels[rp]
		if len(rels) == 0 {
			continue
		}
		cleaned := cleanOPCPartPath(rp)
		if cleaned == "" {
			for _, r := range rels {
				rootRels = upsertOPCRel(rootRels, r)
			}
			continue
		}
		norm := strings.ToLower(cleaned)
		canon, ok := relCanonByNorm[norm]
		if !ok {
			canon = cleaned
			if idx, exists := w.partIndex[norm]; exists {
				canon = w.parts[idx].name
			}
			relCanonByNorm[norm] = canon
		}
		dst := partRelsMap[canon]
		for _, r := range rels {
			dst = upsertOPCRel(dst, r)
		}
		partRelsMap[canon] = dst
	}
	mainNorm := normalizeOPCPartName(findMainDocumentPartFromRootRels(rootRels))
	if w.strictConformance {
		rootRels, _ = upgradeStrictRels(rootRels)
		for rp, rels := range partRelsMap {
			partRelsMap[rp], _ = upgradeStrictRels(rels)
		}
		for i := range parts {
			pt := &parts[i]
			if pt.hasFastRaw() || pt.rawFile != nil || !isOPCXMLPart(pt.name, pt.contentType) {
				continue
			}
			if err := checkOPCXMLWellFormed(pt.data); err != nil {
				return fmt.Errorf("strict conformance invalid xml part %q: %w", pt.name, err)
			}
			if converted, changed := convertXMLPartToStrict(pt.data, normalizeOPCPartName(pt.name) == mainNorm); changed {
				pt.data = converted
			}
		}
	}
	if w.deterministic {
		sort.SliceStable(parts, func(i, j int) bool {
			li := strings.ToLower(parts[i].name)
			lj := strings.ToLower(parts[j].name)
			if li != lj {
				return li < lj
			}
			return parts[i].name < parts[j].name
		})
	}
	if sink, ok := out.(*ooxmlStreamSink); ok && w.extraApplied {
		sink.markInlineExtraAppliedFull(true, w.deterministic)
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
	var ctx context.Context
	if cw, ok := out.(*cryptoCtxWriter); ok && cw != nil {
		ctx = cw.ctx
	}
	bw := opcBufWriterPool.Get().(*bufio.Writer)
	bw.Reset(out)
	defer func() {
		bw.Reset(io.Discard)
		opcBufWriterPool.Put(bw)
	}()
	zw := zip.NewWriter(bw)
	zw.RegisterCompressor(zip.Deflate, func(dst io.Writer) (io.WriteCloser, error) {
		return &pooledFlateWriteCloser{fw: gfxgo.AcquireFlateWriter(dst, level)}, nil
	})
	detMod := w.deterministicModTime
	if detMod.IsZero() {
		detMod = defaultDeterministicModTime
	}
	createEntry := func(name string) (io.Writer, error) {
		method := zip.Deflate
		if level == flate.NoCompression || opcShouldStorePart(name) {
			method = zip.Store
		}
		if w.deterministic {
			return zw.CreateHeader(&zip.FileHeader{Name: name, Method: method, Modified: detMod})
		}
		if method == zip.Store {
			return zw.CreateHeader(&zip.FileHeader{Name: name, Method: zip.Store})
		}
		return zw.Create(name)
	}
	writeEntry := func(name string, payload []byte) error {
		ew, err := createEntry(name)
		if err != nil {
			return err
		}
		_, err = ew.Write(payload)
		return err
	}
	var overlapDet opcOverlapTracker
	overlapped := false
	var copyCompBytes uint64
	copyHasDeflate := false
	copyCompOverflow := false
	for _, pt := range parts {
		norm := normalizeOPCPartName(pt.name)
		if pt.hasFastRaw() {
			if overlapDet.recordFast(norm, pt.rawZip, pt.rawIdx, w.srcRawSize) {
				overlapped = true
			}
			needRecompress := w.deterministic || (w.strictConformance && isOPCXMLPart(pt.name, pt.contentType)) || !opcCanCopyFastEntry(pt.rawZip, pt.rawIdx, pt.name, level)
			if needRecompress {
				copyHasDeflate = true
				comp := pt.rawZip.entries[pt.rawIdx].compSize
				if w.srcRawSize > 0 && comp > uint64(w.srcRawSize) {
					comp = uint64(w.srcRawSize)
				}
				if comp > math.MaxUint64-copyCompBytes {
					copyCompOverflow = true
				} else {
					copyCompBytes += comp
				}
			}
			continue
		}
		if pt.rawFile == nil {
			continue
		}
		if overlapDet.record(norm, pt.rawFile, w.srcRawSize) {
			overlapped = true
		}
		needRecompress := w.deterministic || (w.strictConformance && isOPCXMLPart(pt.name, pt.contentType)) || !opcCanCopyZipFile(pt.rawFile, pt.name, level)
		if needRecompress {
			copyHasDeflate = true
			comp := pt.rawFile.CompressedSize64
			if w.srcRawSize > 0 && comp > uint64(w.srcRawSize) {
				comp = uint64(w.srcRawSize)
			}
			if comp > math.MaxUint64-copyCompBytes {
				copyCompOverflow = true
			} else {
				copyCompBytes += comp
			}
		}
	}
	copyLimit := resolveStreamCopyTotalLimit(copyCompBytes, w.srcRawSize, copyHasDeflate || overlapped, copyCompOverflow, explicitStream)
	copyTracker := opcDecompTracker{limit: copyLimit, errPrefix: "opc stream total decompressed size"}
	var overlapTracker *opcDecompTracker
	if overlapped && explicitStream >= 0 {
		ovLimit := resolveOverlapLimit(w.srcRawSize, copyLimit, explicitStream)
		overlapTracker = &opcDecompTracker{limit: ovLimit, errPrefix: "opc overlapping zip entries decompressed size"}
	}
	strictPartLimit := partLimit
	if w.maxMemoryBytes > 0 && (strictPartLimit <= 0 || w.maxMemoryBytes < strictPartLimit) {
		strictPartLimit = w.maxMemoryBytes
	}
	strictTotalLimit := totalLimit
	if w.strictConformance && strictTotalLimit == 0 && w.maxMemoryBytes > 0 && !w.hasSrcLimits {
		strictTotalLimit = w.maxMemoryBytes
	}
	strictTracker := opcDecompTracker{limit: strictTotalLimit, errPrefix: "opc strict conversion decompressed size"}
	relParts := make([]string, 0, len(partRelsMap))
	for p := range partRelsMap {
		relParts = append(relParts, p)
	}
	sort.Strings(relParts)
	entries := make([]opcPreparedEntry, 0, len(parts)+len(relParts)+2)
	appendMemEntry := func(name string, payload []byte) {
		method := zip.Deflate
		if level == flate.NoCompression || opcShouldStorePart(name) {
			method = zip.Store
		}
		entries = append(entries, opcPreparedEntry{name: name, payload: payload, method: method})
	}
	appendMemEntry("[Content_Types].xml", ctBuf)
	if len(rootRels) > 0 && !partExists["_rels/.rels"] {
		appendMemEntry("_rels/.rels", buildRelsXML(rootRels))
	}
	for _, pt := range parts {
		if pt.hasFastRaw() {
			entries = append(entries, opcPreparedEntry{name: pt.name, rawZip: pt.rawZip, rawIdx: pt.rawIdx, rawFile: pt.rawFile, contentType: pt.contentType})
			continue
		}
		if pt.rawFile != nil {
			entries = append(entries, opcPreparedEntry{name: pt.name, rawFile: pt.rawFile, rawIdx: -1, contentType: pt.contentType})
			continue
		}
		appendMemEntry(pt.name, pt.data)
	}
	for _, rp := range relParts {
		rels := partRelsMap[rp]
		if len(rels) == 0 {
			continue
		}
		relsPath := opcRelsPathFor(rp)
		if partExists[strings.ToLower(relsPath)] {
			continue
		}
		appendMemEntry(relsPath, buildRelsXML(rels))
	}
	if err := opcParallelPrecompress(ctx, entries, level); err != nil {
		_ = zw.Close()
		return err
	}
	for i := range entries {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				_ = zw.Close()
				return err
			}
		}
		ent := &entries[i]
		if ent.rawZip != nil && ent.rawIdx >= 0 {
			norm := normalizeOPCPartName(ent.name)
			if w.strictConformance && isOPCXMLPart(ent.name, ent.contentType) {
				raw, readErr := ent.rawZip.readEntryBytesBounded(ent.rawIdx, 0, norm, strictPartLimit, &strictTracker, overlapTracker, nil, nil, nil)
				if readErr != nil {
					_ = zw.Close()
					return readErr
				}
				if werr := checkOPCXMLWellFormed(raw); werr != nil {
					_ = zw.Close()
					return fmt.Errorf("strict conformance invalid xml part %q: %w", ent.name, werr)
				}
				outData := raw
				if converted, changed := convertXMLPartToStrict(raw, norm == mainNorm); changed {
					outData = converted
				}
				if err := writeEntry(ent.name, outData); err != nil {
					_ = zw.Close()
					return err
				}
				continue
			}
			if !overlapped && !w.deterministic && opcCanCopyFastEntry(ent.rawZip, ent.rawIdx, ent.name, level) {
				if err := ent.rawZip.copyEntryRawToZip(zw, ent.rawIdx, ent.name); err != nil {
					_ = zw.Close()
					return err
				}
				continue
			}
			rc, err := ent.rawZip.open(ent.rawIdx, 0)
			if err != nil {
				_ = zw.Close()
				return err
			}
			streamLimit := resolveStreamPartLimitForFastEntry(ent.rawZip.entries[ent.rawIdx], w.srcRawSize, explicitStream)
			var total *opcDecompTracker
			if explicitStream >= 0 {
				total = &copyTracker
			}
			rc = newOPCLimitedReadCloser(rc, norm, streamLimit, total, overlapTracker)
			ew, err := createEntry(ent.name)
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
		if ent.rawFile != nil {
			norm := normalizeOPCPartName(ent.name)
			if w.strictConformance && isOPCXMLPart(ent.name, ent.contentType) {
				raw, readErr := readOPCZipFileBounded(ent.rawFile, norm, strictPartLimit, &strictTracker, overlapTracker)
				if readErr != nil {
					_ = zw.Close()
					return readErr
				}
				if werr := checkOPCXMLWellFormed(raw); werr != nil {
					_ = zw.Close()
					return fmt.Errorf("strict conformance invalid xml part %q: %w", ent.name, werr)
				}
				outData := raw
				if converted, changed := convertXMLPartToStrict(raw, norm == mainNorm); changed {
					outData = converted
				}
				if err := writeEntry(ent.name, outData); err != nil {
					_ = zw.Close()
					return err
				}
				continue
			}
			if !overlapped && !w.deterministic && opcCanCopyZipFile(ent.rawFile, ent.name, level) {
				if err := zw.Copy(ent.rawFile); err != nil {
					_ = zw.Close()
					return err
				}
				continue
			}
			rc, err := ent.rawFile.Open()
			if err != nil {
				_ = zw.Close()
				return err
			}
			streamLimit := resolveStreamPartLimit(ent.rawFile, w.srcRawSize, explicitStream)
			var total *opcDecompTracker
			if explicitStream >= 0 {
				total = &copyTracker
			}
			rc = newOPCLimitedReadCloser(rc, norm, streamLimit, total, overlapTracker)
			ew, err := createEntry(ent.name)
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
		if ent.compDone {
			if err := opcWritePrecompressedEntry(zw, ent, w.deterministic, detMod); err != nil {
				_ = zw.Close()
				return err
			}
			continue
		}
		if err := writeEntry(ent.name, ent.payload); err != nil {
			_ = zw.Close()
			return err
		}
	}
	if err := zw.Close(); err != nil {
		return err
	}
	return bw.Flush()
}

// depthLimit 返回扫描器最大元素嵌套深度上限（0表示不限）
// 返回: int 最大嵌套深度
func (s *xmlScanner) depthLimit() int {
	if s.maxDepth < 0 {
		return 0
	}
	if s.maxDepth > 0 {
		return s.maxDepth
	}
	return xmlScannerMaxDepth
}

// nsStackLimit 返回扫描器活跃命名空间栈条目总数上限（0表示不限）
// 返回: int 最大命名空间栈条目数
func (s *xmlScanner) nsStackLimit() int {
	if s.maxNSStack < 0 {
		return 0
	}
	if s.maxNSStack > 0 {
		return s.maxNSStack
	}
	return xmlScannerMaxNSStack
}

// applyMaxDepth 按指定深度配置同步扫描器嵌套深度与命名空间栈上限（<0不限，0采用默认上限）
// 入参: maxDepth 最大嵌套深度上限
func (s *xmlScanner) applyMaxDepth(maxDepth int) {
	if s == nil {
		return
	}
	if maxDepth < 0 {
		s.maxDepth = -1
		s.maxNSStack = -1
	} else if maxDepth > 0 {
		s.maxDepth = maxDepth
		if maxDepth > xmlScannerMaxNSStack/2 {
			s.maxNSStack = maxDepth * 2
		}
	}
}

// reset 重置XML扫描器至新的输入字节切片
// 入参: data XML原始字节切片
func (s *xmlScanner) reset(data []byte) {
	data = stripUTF8BOM(data)
	s.data = data
	s.pos = 0
	s.tagStart = 0
	s.depth = 0
	s.nsMaxDepth = 0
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

// popNSScope 弹出当前结束元素深度的全部命名空间绑定并更新活跃命名空间最大深度
func (s *xmlScanner) popNSScope() {
	n := len(s.nsStack)
	for n > 0 && s.nsStack[n-1].depth >= s.depth {
		n--
	}
	s.nsStack = s.nsStack[:n]
	if n > 0 {
		s.nsMaxDepth = s.nsStack[n-1].depth
	} else {
		s.nsMaxDepth = 0
	}
	if s.depth > 0 {
		s.depth--
	}
	s.pendingPop = false
}

// next 推进扫描器到下一个XML事件节点
// 返回: bool 是否读取到下一个事件
func (s *xmlScanner) next() bool {
	if s.strictErr != nil {
		s.kind = xmlEOF
		return false
	}
	if s.pendingPop {
		if s.nsMaxDepth >= s.depth {
			s.popNSScope()
		} else {
			if s.depth > 0 {
				s.depth--
			}
			s.pendingPop = false
		}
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
		if dLim := s.depthLimit(); dLim > 0 && s.depth > dLim {
			s.strictErr = fmt.Errorf("%w: xml nesting depth exceeds limit %d", ErrLimitExceeded, dLim)
			s.pos = n
			s.kind = xmlEOF
			return false
		}
		selfClose := false
		tagClosed := false
		var seenAttrs map[string]struct{}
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
				if seenAttrs != nil {
					if _, dup := seenAttrs[string(an)]; dup {
						s.strictErr = fmt.Errorf("duplicate xml attribute %q", string(an))
						s.kind = xmlEOF
						return false
					}
					seenAttrs[string(an)] = struct{}{}
				} else if len(s.attrs) < xmlStrictAttrLinearLimit {
					for _, prev := range s.attrs {
						if bytes.Equal(prev.name, an) {
							s.strictErr = fmt.Errorf("duplicate xml attribute %q", string(an))
							s.kind = xmlEOF
							return false
						}
					}
				} else {
					seenAttrs = make(map[string]struct{}, len(s.attrs)+8)
					for _, prev := range s.attrs {
						seenAttrs[string(prev.name)] = struct{}{}
					}
					if _, dup := seenAttrs[string(an)]; dup {
						s.strictErr = fmt.Errorf("duplicate xml attribute %q", string(an))
						s.kind = xmlEOF
						return false
					}
					seenAttrs[string(an)] = struct{}{}
				}
			}
			if len(an) > 0 {
				s.attrs = append(s.attrs, xmlAttr{name: an, value: av})
				if len(an) >= 5 && an[0] == 'x' && an[1] == 'm' && an[2] == 'l' && an[3] == 'n' && an[4] == 's' {
					if nsLim := s.nsStackLimit(); nsLim > 0 && len(s.nsStack) >= nsLim {
						s.strictErr = fmt.Errorf("%w: xml namespace stack exceeds limit %d", ErrLimitExceeded, nsLim)
						s.pos = n
						s.kind = xmlEOF
						return false
					}
					if len(an) == 5 {
						s.nsStack = append(s.nsStack, xmlNSBinding{prefix: nil, uri: av, depth: s.depth})
						s.nsMaxDepth = s.depth
					} else if len(an) > 6 && an[5] == ':' {
						s.nsStack = append(s.nsStack, xmlNSBinding{prefix: an[6:], uri: av, depth: s.depth})
						s.nsMaxDepth = s.depth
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

// readElementText 读取当前已进入开始标签内的全部合并解码文本并消耗至对应结束标签（单段零Builder快路）
// 返回: string 合并解码后的文本内容
func (s *xmlScanner) readElementText() string {
	if s.kind != xmlStart {
		return ""
	}
	var first string
	hasFirst := false
	var sb strings.Builder
	depth := 1
	for depth > 0 && s.next() {
		switch s.kind {
		case xmlStart:
			depth++
		case xmlEnd:
			depth--
		case xmlText:
			seg := s.textValue()
			if sb.Len() > 0 {
				sb.WriteString(seg)
			} else if !hasFirst {
				first = seg
				hasFirst = true
			} else {
				sb.Grow(len(first) + len(seg))
				sb.WriteString(first)
				sb.WriteString(seg)
			}
		}
	}
	if sb.Len() > 0 {
		return sb.String()
	}
	return first
}

// warmFromPackage 登记源OPC容器指针以延后至首次分配媒体部件时惰性预热最大imageN序号与哈希索引
// 入参: pkg 源OPC容器指针
func (p *opcMediaPool) warmFromPackage(pkg *opcPackage) {
	if p == nil || pkg == nil {
		return
	}
	p.lazyPkg = pkg
	p.warmed = false
}

// ensureWarmed 在首次新增或查询媒体部件时惰性扫描源OPC包内匹配前缀的已有媒体部件，避免无新增媒体时的冷启动开销
func (p *opcMediaPool) ensureWarmed() {
	if p == nil || p.warmed || p.lazyPkg == nil {
		return
	}
	pkg := p.lazyPkg
	p.warmed = true
	p.lazyPkg = nil
	p.srcRawSize = pkg.rawSize
	p.hasSrcLimits = true
	p.srcMaxPartBytes = pkg.maxPartBytes
	p.srcMaxStreamBytes = pkg.maxStreamBytes
	var matched []string
	for _, part := range pkg.listParts() {
		norm := normalizeOPCPartName(part)
		if norm == "" {
			continue
		}
		if p.prefixLower != "" && !strings.HasPrefix(norm, p.prefixLower) {
			continue
		}
		matched = append(matched, part)
	}
	for _, part := range matched {
		norm := normalizeOPCPartName(part)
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
			if pkg.fastZip != nil {
				key, ok := pkg.resolvePartKey(part)
				if !ok {
					key = norm
				}
				if fidx, fok := pkg.fastZip.lookup(key); fok {
					p.pending = append(p.pending, opcMediaPending{part: part, ext: ext, fz: pkg.fastZip, fidx: fidx})
					continue
				}
			}
			if zf, ok := pkg.files[norm]; ok && zf != nil {
				p.pending = append(p.pending, opcMediaPending{part: part, ext: ext, zf: zf, fidx: -1})
			}
		}
	}
}

// indexPendingFor 按需仅对同扩展名且未压缩字节数匹配的源包媒体计算SHA-256摘要并施加解压上限保护
// 入参: ext 规范化小写扩展名, size 目标媒体字节长度
func (p *opcMediaPool) indexPendingFor(ext string, size uint64) {
	if len(p.pending) == 0 {
		return
	}
	cfgPartLimit := opcMaxPartBytes
	cfgStreamLimit := opcMaxStreamPartBytes
	if p.hasSrcLimits {
		cfgPartLimit = p.srcMaxPartBytes
		cfgStreamLimit = p.srcMaxStreamBytes
	}
	partLimit := int64(0)
	if size > 0 && size <= uint64(math.MaxInt64) {
		partLimit = int64(size)
	}
	if cfgPartLimit > 0 && (partLimit <= 0 || partLimit > cfgPartLimit) {
		partLimit = cfgPartLimit
	}
	remain := p.pending[:0]
	for _, item := range p.pending {
		if item.ext != ext {
			remain = append(remain, item)
			continue
		}
		var rawRC io.ReadCloser
		var streamLimit int64
		if item.fz != nil && item.fidx >= 0 && item.fidx < len(item.fz.entries) {
			e := item.fz.entries[item.fidx]
			if e.uncompSize != size {
				remain = append(remain, item)
				continue
			}
			var err error
			rawRC, err = item.fz.open(item.fidx, 0)
			if err != nil {
				continue
			}
			streamLimit = resolveStreamPartLimitForFastEntry(e, p.srcRawSize, cfgStreamLimit)
		} else if item.zf != nil {
			if item.zf.UncompressedSize64 != size {
				remain = append(remain, item)
				continue
			}
			var err error
			rawRC, err = item.zf.Open()
			if err != nil {
				continue
			}
			streamLimit = resolveStreamPartLimit(item.zf, p.srcRawSize, cfgStreamLimit)
		} else {
			continue
		}
		effLimit := partLimit
		if streamLimit > 0 && (effLimit <= 0 || streamLimit < effLimit) {
			effLimit = streamLimit
		}
		rc := newOPCLimitedReadCloser(rawRC, normalizeOPCPartName(item.part), effLimit, nil, nil)
		h := sha256.New()
		nRead, copyErr := io.Copy(h, rc)
		closeErr := rc.Close()
		if copyErr == nil && closeErr == nil && uint64(nRead) == size {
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
	p.ensureWarmed()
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

// isActive 判断关系条目记录当前是否代表存在的.rels部件（包含源包未修改的空Relationships文件）
// 返回: bool 该关系部件是否存在
func (r *opcEditableRels) isActive() bool {
	return r != nil && !r.deleted && (len(r.rels) > 0 || (!r.modified && (r.rawZip != nil || r.rawFile != nil)))
}

// rawSrcEntryLocked 在持有p.mu锁的前提下从源包定位指定部件的原始条目句柄与路径
// 入参: partPath 目标部件路径
// 返回: string 源包登记路径, *opcFastZipReader 高速只读ZIP, int fastZip下标, *zip.File 标准ZIP条目, bool 是否命中
func (p *OPCPackage) rawSrcEntryLocked(partPath string) (string, *opcFastZipReader, int, *zip.File, bool) {
	if p == nil || p.srcPkg == nil {
		return "", nil, -1, nil, false
	}
	key, ok := p.srcPkg.resolvePartKey(partPath)
	if !ok {
		return "", nil, -1, nil, false
	}
	origName := p.srcPkg.partOriginalName(key)
	if origName == "" {
		origName = partPath
	}
	var fz *opcFastZipReader
	fidx := -1
	if p.srcPkg.fastZip != nil {
		if idx, fok := p.srcPkg.fastZip.lookup(key); fok {
			fz = p.srcPkg.fastZip
			fidx = idx
		}
	}
	var zf *zip.File
	if p.srcPkg.files != nil {
		zf = p.srcPkg.files[key]
	}
	return origName, fz, fidx, zf, fz != nil || zf != nil
}

// rawInvalidRelsPathsLocked 在持有p.mu锁的前提下返回源包中不符合OPC命名规范的排序非法.rels路径列表
// 返回: []string 排序后的非法.rels路径列表
func (p *OPCPackage) rawInvalidRelsPathsLocked() []string {
	if p == nil || !p.preserveRawInvalidRels || p.srcPkg == nil {
		return nil
	}
	var out []string
	for _, name := range p.srcPkg.partNames() {
		norm := normalizeOPCPartName(name)
		if !strings.HasSuffix(norm, ".rels") {
			continue
		}
		if _, ok := opcSourcePartFromRelsPath(cleanOPCCanonPartPath(name)); ok {
			continue
		}
		if _, exists := p.parts[norm]; exists {
			continue
		}
		out = append(out, name)
	}
	return out
}

// isUninitializedLocked 判断独立OPC容器是否未经构造函数初始化（调用方须持有p.mu锁）
// 返回: bool 是否为零值未初始化实例
func (p *OPCPackage) isUninitializedLocked() bool {
	return p.parts == nil && p.rels == nil && p.defaults == nil && p.srcPkg == nil
}

// listPartsLocked 在持有p.mu锁的前提下返回排序后的完整部件路径列表
// 返回: []string 排序后的完整部件路径列表, error 关闭错误
func (p *OPCPackage) listPartsLocked() ([]string, error) {
	if p.closed || p.isUninitializedLocked() {
		return nil, os.ErrClosed
	}
	out := make([]string, 0, len(p.parts)+len(p.rels)+1)
	seen := make(map[string]bool, len(p.parts)+len(p.rels)+1)
	addName := func(name string) {
		norm := strings.ToLower(name)
		if name == "" || seen[norm] {
			return
		}
		seen[norm] = true
		out = append(out, name)
	}
	if !p.preserveRawCT || p.srcPkg == nil || p.srcPkg.hasPart("[Content_Types].xml") {
		addName("[Content_Types].xml")
	}
	for _, pt := range p.parts {
		if pt != nil {
			addName(pt.name)
		}
	}
	for _, rs := range p.rels {
		if !rs.isActive() {
			continue
		}
		addName(opcRelsPathFor(rs.sourcePart))
	}
	for _, rp := range p.rawInvalidRelsPathsLocked() {
		addName(rp)
	}
	sort.Strings(out)
	return out, nil
}

// hasPartLocked 在持有p.mu锁的前提下判断独立OPC容器是否包含指定路径部件
// 入参: partPath OPC部件路径
// 返回: bool 是否存在该部件
func (p *OPCPackage) hasPartLocked(partPath string) bool {
	norm := normalizeOPCPartName(partPath)
	if norm == "" || p.closed || p.isUninitializedLocked() {
		return false
	}
	if norm == "[content_types].xml" {
		if p.preserveRawCT && p.srcPkg != nil {
			return p.srcPkg.hasPart("[Content_Types].xml")
		}
		return true
	}
	if srcPart, ok := opcSourcePartFromRelsPath(norm); ok {
		rs, exists := p.rels[normalizeOPCPartName(srcPart)]
		return exists && rs.isActive()
	}
	if strings.HasSuffix(norm, ".rels") && p.preserveRawInvalidRels && p.srcPkg != nil {
		return p.srcPkg.hasPart(partPath)
	}
	_, ok := p.parts[norm]
	return ok
}

// readPartLocked 在持有p.mu锁的前提下读取指定路径部件的完整字节内容副本
// 入参: partPath OPC部件路径
// 返回: []byte 部件字节内容副本, error 查找、读取或关闭错误
func (p *OPCPackage) readPartLocked(partPath string) ([]byte, error) {
	if p.closed || p.isUninitializedLocked() {
		return nil, os.ErrClosed
	}
	norm := normalizeOPCPartName(partPath)
	if norm == "" {
		return nil, ErrPartNotFound
	}
	if norm == "[content_types].xml" {
		if p.preserveRawCT && p.srcPkg != nil {
			return p.srcPkg.readPart("[Content_Types].xml")
		}
		return p.buildContentTypesXML(), nil
	}
	if srcPart, ok := opcSourcePartFromRelsPath(norm); ok {
		rs, exists := p.rels[normalizeOPCPartName(srcPart)]
		if !exists || !rs.isActive() {
			return nil, ErrPartNotFound
		}
		if !rs.modified && rs.rawZip != nil && rs.rawIdx >= 0 {
			if p.srcPkg != nil {
				partLimit := p.srcPkg.maxPartBytes
				if p.srcPkg.maxRelsBytes > 0 && (partLimit <= 0 || p.srcPkg.maxRelsBytes < partLimit) {
					partLimit = p.srcPkg.maxRelsBytes
				}
				ov := p.srcPkg.overlapTrackerForFast(norm, rs.rawZip, rs.rawIdx)
				lazyDet, lazyTr := p.srcPkg.lazyOverlapFor(ov)
				return rs.rawZip.readEntryBytesBounded(rs.rawIdx, p.srcPkg.fastUncompOverride(norm, rs.rawIdx), norm, partLimit, &p.srcPkg.totalTracker, &p.srcPkg.relsTracker, ov, lazyDet, lazyTr)
			}
			return rs.rawZip.readEntryBytesBounded(rs.rawIdx, 0, norm, opcMaxPartBytes, nil, nil, nil, nil, nil)
		}
		if !rs.modified && rs.rawFile != nil {
			if p.srcPkg != nil {
				partLimit := p.srcPkg.maxPartBytes
				if p.srcPkg.maxRelsBytes > 0 && (partLimit <= 0 || p.srcPkg.maxRelsBytes < partLimit) {
					partLimit = p.srcPkg.maxRelsBytes
				}
				ov := p.srcPkg.overlapTrackerFor(norm, rs.rawFile)
				lazyDet, lazyTr := p.srcPkg.lazyOverlapFor(ov)
				return readOPCZipFileBoundedLazy(rs.rawFile, norm, partLimit, &p.srcPkg.totalTracker, &p.srcPkg.relsTracker, ov, lazyDet, lazyTr)
			}
			return readOPCZipFileBounded(rs.rawFile, norm, opcMaxPartBytes, nil, nil)
		}
		return buildRelsXML(rs.rels), nil
	}
	if strings.HasSuffix(norm, ".rels") && p.preserveRawInvalidRels && p.srcPkg != nil {
		return p.srcPkg.readRelsPart(partPath)
	}
	pt, ok := p.parts[norm]
	if !ok {
		return nil, ErrPartNotFound
	}
	if !pt.modified && pt.rawZip != nil && pt.rawIdx >= 0 {
		if p.srcPkg != nil {
			ov := p.srcPkg.overlapTrackerForFast(norm, pt.rawZip, pt.rawIdx)
			lazyDet, lazyTr := p.srcPkg.lazyOverlapFor(ov)
			return pt.rawZip.readEntryBytesBounded(pt.rawIdx, p.srcPkg.fastUncompOverride(norm, pt.rawIdx), norm, p.srcPkg.maxPartBytes, &p.srcPkg.totalTracker, ov, nil, lazyDet, lazyTr)
		}
		return pt.rawZip.readEntryBytesBounded(pt.rawIdx, 0, norm, opcMaxPartBytes, nil, nil, nil, nil, nil)
	}
	if !pt.modified && pt.rawFile != nil {
		if p.srcPkg != nil {
			ov := p.srcPkg.overlapTrackerFor(norm, pt.rawFile)
			lazyDet, lazyTr := p.srcPkg.lazyOverlapFor(ov)
			return readOPCZipFileBoundedLazy(pt.rawFile, norm, p.srcPkg.maxPartBytes, &p.srcPkg.totalTracker, ov, nil, lazyDet, lazyTr)
		}
		return readOPCZipFileBounded(pt.rawFile, norm, opcMaxPartBytes, nil, nil)
	}
	return bytes.Clone(pt.data), nil
}

// setPartLocked 在持有p.mu写锁的前提下新增或覆写指定部件内容与MIME内容类型
// 入参: partPath OPC部件路径, contentType 部件MIME内容类型, data 部件字节数据
// 返回: error 关闭或参数非法错误
func (p *OPCPackage) setPartLocked(partPath, contentType string, data []byte) error {
	if p.closed || p.isUninitializedLocked() || p.parts == nil {
		return os.ErrClosed
	}
	if isOPCEscapingPath(partPath) {
		return ErrInvalidArgument
	}
	cleaned := cleanOPCPartPath(partPath)
	norm := strings.ToLower(cleaned)
	if norm == "" || norm == "[content_types].xml" || strings.HasSuffix(norm, ".rels") {
		return ErrInvalidArgument
	}
	ext := strings.TrimPrefix(path.Ext(norm), ".")
	defCT := p.defaults[ext]
	hasOv := contentType != "" && !strings.EqualFold(contentType, defCT)
	effCT := contentType
	if effCT == "" {
		effCT = defCT
	}
	p.parts[norm] = &opcEditablePart{
		name:        cleaned,
		contentType: effCT,
		hasOverride: hasOv,
		data:        bytes.Clone(data),
		modified:    true,
	}
	return nil
}

// deletePartLocked 在持有p.mu写锁的前提下删除指定路径部件及其关联关系表
// 入参: partPath OPC部件路径
// 返回: error 关闭或部件不存在错误
func (p *OPCPackage) deletePartLocked(partPath string) error {
	if p.closed || p.isUninitializedLocked() {
		return os.ErrClosed
	}
	norm := normalizeOPCPartName(partPath)
	if norm == "" {
		return ErrPartNotFound
	}
	if _, ok := p.parts[norm]; !ok {
		return ErrPartNotFound
	}
	delete(p.parts, norm)
	if rs, ok := p.rels[norm]; ok {
		rs.rels = nil
		rs.modified = true
		rs.deleted = true
	}
	return nil
}

// defaultContentTypeLocked 在持有p.mu锁的前提下查询指定扩展名的默认MIME内容类型
// 入参: ext 文件扩展名
// 返回: string 默认MIME内容类型
func (p *OPCPackage) defaultContentTypeLocked(ext string) string {
	key := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(ext), "."))
	if key == "" || p.closed || p.isUninitializedLocked() {
		return ""
	}
	return p.defaults[key]
}

// deleteDefaultContentTypeLocked 在持有p.mu写锁的前提下删除指定扩展名的默认MIME内容类型注册
// 入参: ext 文件扩展名
// 返回: error 非法参数或关闭错误
func (p *OPCPackage) deleteDefaultContentTypeLocked(ext string) error {
	if p.closed || p.isUninitializedLocked() {
		return os.ErrClosed
	}
	key := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(ext), "."))
	if key == "" {
		return ErrInvalidArgument
	}
	delete(p.defaults, key)
	return nil
}

// relationshipsLocked 在持有p.mu锁的前提下返回指定源部件的全部OPC关系列表副本
// 入参: sourcePart 源部件路径，空串表示包级根关系
// 返回: []OPCRelationship 关系列表副本, error 关闭错误
func (p *OPCPackage) relationshipsLocked(sourcePart string) ([]OPCRelationship, error) {
	if p.closed || p.isUninitializedLocked() {
		return nil, os.ErrClosed
	}
	key := normalizeOPCPartName(sourcePart)
	rs, ok := p.rels[key]
	if !ok || rs.deleted || len(rs.rels) == 0 {
		return nil, nil
	}
	out := make([]OPCRelationship, len(rs.rels))
	for i, r := range rs.rels {
		out[i] = OPCRelationship{
			ID:         r.ID,
			Type:       r.Type,
			Target:     r.Target,
			TargetMode: r.TargetMode,
		}
	}
	return out, nil
}

// setRelationshipLocked 在持有p.mu写锁的前提下新增或按ID更新指定源部件的OPC关系条目
// 入参: sourcePart 源部件路径, rel 关系条目定义
// 返回: error 关闭或参数非法错误
func (p *OPCPackage) setRelationshipLocked(sourcePart string, rel OPCRelationship) error {
	if p.closed || p.isUninitializedLocked() || p.rels == nil {
		return os.ErrClosed
	}
	if strings.TrimSpace(rel.Type) == "" || strings.TrimSpace(rel.Target) == "" {
		return ErrInvalidArgument
	}
	if isOPCEscapingPath(sourcePart) || (strings.Trim(strings.TrimSpace(sourcePart), "/\\") != "" && cleanOPCPartPath(sourcePart) == "") {
		return ErrInvalidArgument
	}
	if !strings.EqualFold(rel.TargetMode, "External") && resolveOPCRelTargetPath(sourcePart, rel.Target) == "" {
		return ErrInvalidArgument
	}
	cleaned := cleanOPCPartPath(sourcePart)
	key := strings.ToLower(cleaned)
	if pt, ok := p.parts[key]; ok && cleaned != "" {
		cleaned = pt.name
	}
	rs, ok := p.rels[key]
	if !ok {
		rs = &opcEditableRels{sourcePart: cleaned}
		p.rels[key] = rs
	}
	item := opcRel{
		ID:         strings.TrimSpace(rel.ID),
		Type:       rel.Type,
		Target:     rel.Target,
		TargetMode: rel.TargetMode,
	}
	if item.ID == "" {
		item.ID = nextAvailableRelID(rs.rels)
	}
	rs.rels = upsertOPCRel(rs.rels, item)
	rs.modified = true
	rs.deleted = false
	return nil
}

// deleteRelationshipLocked 在持有p.mu写锁的前提下按关系ID（含空ID异常关系）删除指定源部件的OPC关系条目
// 入参: sourcePart 源部件路径, id 目标关系ID
// 返回: error 关闭或关系不存在错误
func (p *OPCPackage) deleteRelationshipLocked(sourcePart, id string) error {
	if p.closed || p.isUninitializedLocked() {
		return os.ErrClosed
	}
	key := normalizeOPCPartName(sourcePart)
	rs, ok := p.rels[key]
	if !ok || rs.deleted || len(rs.rels) == 0 {
		return ErrNotFound
	}
	idx := -1
	for i := range rs.rels {
		if rs.rels[i].ID == id || (id == "" && strings.TrimSpace(rs.rels[i].ID) == "") {
			idx = i
			break
		}
	}
	if idx < 0 {
		return ErrNotFound
	}
	rs.rels = append(rs.rels[:idx], rs.rels[idx+1:]...)
	rs.modified = true
	if len(rs.rels) == 0 {
		rs.deleted = true
	}
	return nil
}

// deleteRelsByTypeLocked 在持有p.mu写锁的前提下清除指定源部件全部匹配关系类型的条目（含空ID异常关系）
// 入参: sourcePart 源部件路径, relType 目标关系类型URI
func (p *OPCPackage) deleteRelsByTypeLocked(sourcePart, relType string) {
	if p.closed || p.isUninitializedLocked() {
		return
	}
	key := normalizeOPCPartName(sourcePart)
	rs, ok := p.rels[key]
	if !ok || rs.deleted || len(rs.rels) == 0 {
		return
	}
	kept := make([]opcRel, 0, len(rs.rels))
	for _, r := range rs.rels {
		if matchRelType(r.Type, relType) {
			continue
		}
		kept = append(kept, r)
	}
	if len(kept) == len(rs.rels) {
		return
	}
	rs.rels = kept
	rs.modified = true
	if len(rs.rels) == 0 {
		rs.deleted = true
	}
}

// deleteRelsByType 并发安全清除指定源部件全部匹配关系类型的条目（含空ID异常关系）
// 入参: sourcePart 源部件路径, relType 目标关系类型URI
func (p *OPCPackage) deleteRelsByType(sourcePart, relType string) {
	if p == nil {
		return
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	p.deleteRelsByTypeLocked(sourcePart, relType)
}

// syncPropRelLocked 在持有p.mu写锁的前提下确保包根存在且仅存在一条指向target的合法内部属性关系并清除其余异常或空ID关系
// 入参: relType 目标属性关系类型URI, target 合法内部属性部件路径
// 返回: error 关闭或写入错误
func (p *OPCPackage) syncPropRelLocked(relType, target string) error {
	if p.closed || p.isUninitializedLocked() || p.rels == nil {
		return os.ErrClosed
	}
	rs, ok := p.rels[""]
	if !ok || rs == nil {
		rs = &opcEditableRels{sourcePart: ""}
		p.rels[""] = rs
	}
	keepValidIdx := -1
	firstMatchIdx := -1
	for i, r := range rs.rels {
		if !matchRelType(r.Type, relType) {
			continue
		}
		if firstMatchIdx < 0 {
			firstMatchIdx = i
		}
		if cleaned := resolveSafeInternalPropTarget(r.Target, r.TargetMode); cleaned != "" && strings.EqualFold(cleaned, target) {
			if keepValidIdx < 0 {
				keepValidIdx = i
			}
		}
	}
	keepIdx := keepValidIdx
	if keepIdx < 0 {
		keepIdx = firstMatchIdx
	}
	others := make([]opcRel, 0, len(rs.rels))
	usedIDs := make(map[string]bool, len(rs.rels))
	for _, r := range rs.rels {
		if matchRelType(r.Type, relType) {
			continue
		}
		others = append(others, r)
		if id := strings.TrimSpace(r.ID); id != "" {
			usedIDs[id] = true
		}
	}
	keepID := ""
	keepType := relType
	if keepIdx >= 0 {
		keepType = rs.rels[keepIdx].Type
		if candID := strings.TrimSpace(rs.rels[keepIdx].ID); candID != "" && isValidXMLNCName(candID) && !usedIDs[candID] {
			keepID = candID
		}
	}
	if keepID == "" {
		keepID = nextAvailableRelID(others)
	}
	newRel := opcRel{
		ID:     keepID,
		Type:   keepType,
		Target: target,
	}
	kept := make([]opcRel, 0, len(others)+1)
	inserted := false
	for i, r := range rs.rels {
		if matchRelType(r.Type, relType) {
			if i == keepIdx {
				kept = append(kept, newRel)
				inserted = true
			}
			continue
		}
		kept = append(kept, r)
	}
	if !inserted {
		kept = append(kept, newRel)
	}
	rs.rels = kept
	rs.modified = true
	rs.deleted = false
	return nil
}

// syncPropRel 并发安全确保包根存在且仅存在一条指向target的合法内部属性关系并清除其余异常或空ID关系
// 入参: relType 目标属性关系类型URI, target 合法内部属性部件路径
// 返回: error 空指针、关闭或写入错误
func (p *OPCPackage) syncPropRel(relType, target string) error {
	if p == nil {
		return ErrNilArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	return p.syncPropRelLocked(relType, target)
}

// maxDepthLocked 在持有p.mu锁的前提下返回独立OPC容器继承的XML最大嵌套深度配置
// 返回: int 最大嵌套深度（<0不限，0默认）
func (p *OPCPackage) maxDepthLocked() int {
	if p != nil && p.srcPkg != nil {
		return p.srcPkg.maxDepth
	}
	return 0
}

// maxDepth 并发安全返回独立OPC容器继承的XML最大嵌套深度配置
// 返回: int 最大嵌套深度（<0不限，0默认）
func (p *OPCPackage) maxDepth() int {
	if p == nil {
		return 0
	}
	p.mu.RLock()
	defer p.mu.RUnlock()
	return p.maxDepthLocked()
}

// propertiesLocked 在持有p.mu锁的前提下原子读取核心、扩展与自定义文档属性
// 返回: DocumentProperties 当前容器文档属性副本, error 读取或MCE校验错误
func (p *OPCPackage) propertiesLocked() (DocumentProperties, error) {
	rels, err := p.relationshipsLocked("")
	if err != nil {
		return DocumentProperties{}, err
	}
	maxDepth := p.maxDepthLocked()
	corePath := "docProps/core.xml"
	appPath := "docProps/app.xml"
	customPath := "docProps/custom.xml"
	hasCore := false
	hasApp := false
	hasCustom := false
	for _, r := range rels {
		cleaned := resolveSafeInternalPropTarget(r.Target, r.TargetMode)
		if cleaned == "" {
			continue
		}
		switch {
		case !hasCore && matchRelType(r.Type, relTypeCoreProps):
			corePath = cleaned
			hasCore = true
		case !hasApp && matchRelType(r.Type, relTypeExtProps):
			appPath = cleaned
			hasApp = true
		case !hasCustom && matchRelType(r.Type, relTypeCustomProps):
			customPath = cleaned
			hasCustom = true
		}
	}
	var props DocumentProperties
	if raw, rerr := p.readPartLocked(corePath); rerr == nil && len(raw) > 0 {
		if merr := parseCorePropsXMLStrictWithDepth(raw, maxDepth, &props); merr != nil {
			return DocumentProperties{}, merr
		}
	} else if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
		return DocumentProperties{}, rerr
	}
	if raw, rerr := p.readPartLocked(appPath); rerr == nil && len(raw) > 0 {
		if merr := parseAppPropsXMLStrictWithDepth(raw, maxDepth, &props); merr != nil {
			return DocumentProperties{}, merr
		}
	} else if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
		return DocumentProperties{}, rerr
	}
	if raw, rerr := p.readPartLocked(customPath); rerr == nil && len(raw) > 0 {
		custom, merr := parseCustomPropsXMLStrictWithDepth(raw, maxDepth)
		if merr != nil {
			return DocumentProperties{}, merr
		}
		props.Custom = custom
	} else if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
		return DocumentProperties{}, rerr
	}
	return cloneDocProperties(props), nil
}

// applySensitivityLabelsCustomXMLLocked 在持有p.mu写锁的前提下将MIP敏感度标签clbl:labelList写入或复用已有customXml部件
// 入参: labels 敏感度标签列表, mainPart 主文档部件路径, deterministic 是否启用确定性UUID生成
// 返回: error 读取或写入部件失败错误
func (p *OPCPackage) applySensitivityLabelsCustomXMLLocked(labels []SensitivityLabel, mainPart string, deterministic bool) error {
	if len(labels) == 0 {
		return nil
	}
	labelXML := buildSensitivityLabelCustomXML(labels)
	parts, err := p.listPartsLocked()
	if err != nil {
		return err
	}
	maxDepth := p.maxDepthLocked()
	existingLabelPart := ""
	for _, part := range parts {
		if !isCustomXMLItemPath(part) {
			continue
		}
		raw, rerr := p.readPartLocked(part)
		if rerr != nil {
			if errors.Is(rerr, ErrPartNotFound) {
				continue
			}
			return rerr
		}
		parsedLabels, perr := parseSensitivityLabelsFromCustomXMLStrictWithDepth(raw, maxDepth)
		if perr != nil {
			return perr
		}
		if len(parsedLabels) > 0 {
			existingLabelPart = part
			break
		}
	}
	if existingLabelPart != "" {
		return p.setPartLocked(existingLabelPart, ctXML, labelXML)
	}
	cp := CustomXMLPart{
		SchemaURIs: []string{nsMIPLabelMetadata},
		Data:       labelXML,
	}
	itemPath, propsPath := allocCustomXMLPaths(cp, p.hasPartLocked)
	if err := p.setPartLocked(itemPath, ctXML, cp.Data); err != nil {
		return err
	}
	if err := p.setPartLocked(propsPath, ctCustomXMLProps, buildCustomXMLPropsWithDeterministic(cp.ItemID, cp.SchemaURIs, cp.Data, deterministic)); err != nil {
		return err
	}
	if err := p.setRelationshipLocked(itemPath, OPCRelationship{Type: relTypeCustomXMLProps, Target: opcRelRelativePath(itemPath, propsPath)}); err != nil {
		return err
	}
	if mainPart != "" {
		return p.setRelationshipLocked(mainPart, OPCRelationship{Type: relTypeCustomXML, Target: opcRelRelativePath(mainPart, itemPath)})
	}
	return p.setRelationshipLocked("", OPCRelationship{Type: relTypeCustomXML, Target: itemPath})
}

// deleteSensitivityLabelsLocked 在持有p.mu写锁的前提下原子清除docProps/custom.xml与customXml中的全部MIP敏感度标签
// 返回: error 关闭、读取、MCE校验或写入错误
func (p *OPCPackage) deleteSensitivityLabelsLocked() error {
	rels, err := p.relationshipsLocked("")
	if err != nil {
		return err
	}
	maxDepth := p.maxDepthLocked()
	customPath := pickCustomPropsTarget(rels)
	if raw, rerr := p.readPartLocked(customPath); rerr == nil && len(raw) > 0 {
		existing, merr := parseCustomPropsXMLStrictWithDepth(raw, maxDepth)
		if merr != nil {
			return merr
		}
		kept := make([]DocumentCustomProperty, 0, len(existing))
		changed := false
		for _, item := range existing {
			if strings.HasPrefix(strings.ToLower(item.Name), "msip_label_") {
				changed = true
				continue
			}
			kept = append(kept, item)
		}
		if changed {
			if len(kept) == 0 {
				_ = p.deletePartLocked(customPath)
				p.deleteRelsByTypeLocked("", relTypeCustomProps)
			} else if err := p.setPartLocked(customPath, ctCustomProps, buildCustomPropsXML(kept)); err != nil {
				return err
			}
		}
	} else if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
		return rerr
	}
	parts, err := p.listPartsLocked()
	if err != nil {
		return err
	}
	mainPart := findMainPartFromOPCRels(rels)
	for _, part := range parts {
		if !isCustomXMLItemPath(part) {
			continue
		}
		raw, rerr := p.readPartLocked(part)
		if rerr != nil {
			if errors.Is(rerr, ErrPartNotFound) {
				continue
			}
			return rerr
		}
		parsedLabels, perr := parseSensitivityLabelsFromCustomXMLStrictWithDepth(raw, maxDepth)
		if perr != nil {
			return perr
		}
		if len(parsedLabels) == 0 {
			continue
		}
		if itemRels, irErr := p.relationshipsLocked(part); irErr == nil {
			for _, ir := range itemRels {
				if matchRelType(ir.Type, relTypeCustomXMLProps) && !strings.EqualFold(ir.TargetMode, "External") {
					if tgt := resolveOPCRelTargetPath(part, ir.Target); tgt != "" {
						_ = p.deletePartLocked(tgt)
					}
				}
			}
		}
		_ = p.deletePartLocked(part)
		normPart := normalizeOPCPartName(part)
		for _, src := range []string{"", mainPart} {
			if srcRels, srErr := p.relationshipsLocked(src); srErr == nil {
				for _, sr := range srcRels {
					if !strings.EqualFold(sr.TargetMode, "External") && resolveOPCRelTargetPath(src, sr.Target) == normPart {
						_ = p.deleteRelationshipLocked(src, sr.ID)
					}
				}
			}
		}
	}
	return nil
}

// ListParts 返回独立OPC容器内排序后的完整部件路径列表（含[Content_Types].xml、所有未删除非空.rels与业务部件），与HasPart/ReadPart及Reader.ListParts一致
// 返回: []string 排序后的完整部件路径列表, error 空指针或关闭错误
func (p *OPCPackage) ListParts() ([]string, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	p.mu.RLock()
	defer p.mu.RUnlock()
	return p.listPartsLocked()
}

// HasPart 判断独立OPC容器是否包含指定路径部件
// 入参: partPath OPC部件路径
// 返回: bool 是否存在该部件
func (p *OPCPackage) HasPart(partPath string) bool {
	if p == nil {
		return false
	}
	p.mu.RLock()
	defer p.mu.RUnlock()
	return p.hasPartLocked(partPath)
}

// ReadPart 读取独立OPC容器内指定路径部件的完整字节内容副本
// 入参: partPath OPC部件路径
// 返回: []byte 部件字节内容副本, error 查找、读取或关闭错误
func (p *OPCPackage) ReadPart(partPath string) ([]byte, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	p.mu.RLock()
	defer p.mu.RUnlock()
	return p.readPartLocked(partPath)
}

// SetPart 新增或覆写独立OPC容器中的指定部件内容与MIME内容类型
// 入参: partPath OPC部件路径, contentType 部件MIME内容类型（为空则继承扩展名默认类型）, data 部件字节数据
// 返回: error 关闭或参数非法错误
func (p *OPCPackage) SetPart(partPath, contentType string, data []byte) error {
	if p == nil {
		return ErrNilArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	return p.setPartLocked(partPath, contentType, data)
}

// DeletePart 从独立OPC容器中删除指定路径部件及其关联的部件级关系表
// 入参: partPath OPC部件路径
// 返回: error 关闭或部件不存在错误
func (p *OPCPackage) DeletePart(partPath string) error {
	if p == nil {
		return ErrNilArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	return p.deletePartLocked(partPath)
}

// PartContentType 查询独立OPC容器内指定路径部件的MIME内容类型（优先显式Override，否则回退扩展名默认类型）
// 入参: partPath OPC部件路径
// 返回: string MIME内容类型
func (p *OPCPackage) PartContentType(partPath string) string {
	if p == nil {
		return ""
	}
	norm := normalizeOPCPartName(partPath)
	if norm == "" {
		return ""
	}
	p.mu.RLock()
	defer p.mu.RUnlock()
	if p.closed || p.isUninitializedLocked() {
		return ""
	}
	if pt, ok := p.parts[norm]; ok && pt.hasOverride && pt.contentType != "" {
		return pt.contentType
	}
	ext := strings.TrimPrefix(path.Ext(norm), ".")
	return p.defaults[ext]
}

// DefaultContentType 查询指定扩展名在[Content_Types].xml中注册的默认MIME内容类型
// 入参: ext 文件扩展名（可带或不带前导点）
// 返回: string 默认MIME内容类型
func (p *OPCPackage) DefaultContentType(ext string) string {
	if p == nil {
		return ""
	}
	p.mu.RLock()
	defer p.mu.RUnlock()
	return p.defaultContentTypeLocked(ext)
}

// SetDefaultContentType 注册或更新指定扩展名的默认MIME内容类型
// 入参: ext 文件扩展名, contentType MIME内容类型
// 返回: error 空指针、非法参数或关闭错误
func (p *OPCPackage) SetDefaultContentType(ext, contentType string) error {
	if p == nil {
		return ErrNilArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	if p.closed || p.isUninitializedLocked() || p.defaults == nil {
		return os.ErrClosed
	}
	key := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(ext), "."))
	ct := strings.TrimSpace(contentType)
	if key == "" || ct == "" {
		return ErrInvalidArgument
	}
	p.defaults[key] = ct
	return nil
}

// DeleteDefaultContentType 删除指定扩展名的默认MIME内容类型注册
// 入参: ext 文件扩展名
// 返回: error 空指针、非法参数或关闭错误
func (p *OPCPackage) DeleteDefaultContentType(ext string) error {
	if p == nil {
		return ErrNilArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	return p.deleteDefaultContentTypeLocked(ext)
}

// Relationships 返回指定源部件的全部OPC关系列表副本（空串表示包级根关系）
// 入参: sourcePart 源部件路径，空串表示包级根关系
// 返回: []OPCRelationship 关系列表副本, error 空指针或关闭错误
func (p *OPCPackage) Relationships(sourcePart string) ([]OPCRelationship, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	p.mu.RLock()
	defer p.mu.RUnlock()
	return p.relationshipsLocked(sourcePart)
}

// SetRelationship 新增或按ID更新指定源部件的OPC关系条目（ID为空时自动分配唯一rIdN）
// 入参: sourcePart 源部件路径，空串表示包级根关系, rel 关系条目定义
// 返回: error 关闭或参数非法错误
func (p *OPCPackage) SetRelationship(sourcePart string, rel OPCRelationship) error {
	if p == nil {
		return ErrNilArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	return p.setRelationshipLocked(sourcePart, rel)
}

// DeleteRelationship 按关系ID删除指定源部件的OPC关系条目
// 入参: sourcePart 源部件路径，空串表示包级根关系, id 目标关系ID
// 返回: error 关闭或关系不存在错误
func (p *OPCPackage) DeleteRelationship(sourcePart, id string) error {
	if p == nil {
		return ErrNilArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	return p.deleteRelationshipLocked(sourcePart, id)
}

// Properties 读取独立OPC容器中的核心、扩展与自定义文档属性
// 返回: DocumentProperties 当前容器文档属性副本, error 空指针、关闭、读取或MCE校验错误
func (p *OPCPackage) Properties() (DocumentProperties, error) {
	if p == nil {
		return DocumentProperties{}, ErrNilArgument
	}
	p.mu.RLock()
	defer p.mu.RUnlock()
	return p.propertiesLocked()
}

// SetProperties 将核心、扩展及自定义文档属性写入独立OPC容器（props.Custom为nil时保留既有自定义属性）
// 入参: props 待写入的文档属性结构
// 返回: error 空指针、关闭或写入错误
func (p *OPCPackage) SetProperties(props DocumentProperties) error {
	if p == nil {
		return ErrNilArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	propRels, err := p.relationshipsLocked("")
	if err != nil {
		return err
	}
	if props.isZero() {
		for _, r := range propRels {
			if matchRelType(r.Type, relTypeCoreProps) || matchRelType(r.Type, relTypeExtProps) || matchRelType(r.Type, relTypeCustomProps) {
				if tgt := resolveSafeInternalPropTarget(r.Target, r.TargetMode); tgt != "" {
					_ = p.deletePartLocked(tgt)
				}
			}
		}
		p.deleteRelsByTypeLocked("", relTypeCoreProps)
		p.deleteRelsByTypeLocked("", relTypeExtProps)
		p.deleteRelsByTypeLocked("", relTypeCustomProps)
		_ = p.deletePartLocked("docProps/core.xml")
		_ = p.deletePartLocked("docProps/app.xml")
		_ = p.deletePartLocked("docProps/custom.xml")
		if err := p.setPartLocked("docProps/core.xml", ctCoreProps, buildCorePropsXML(DocumentProperties{})); err != nil {
			return err
		}
		return p.setRelationshipLocked("", OPCRelationship{Type: relTypeCoreProps, Target: "docProps/core.xml"})
	}
	coreTarget := pickPropTarget(propRels, relTypeCoreProps, "docProps/core.xml")
	for _, r := range propRels {
		if !matchRelType(r.Type, relTypeCoreProps) {
			continue
		}
		if tgt := resolveSafeInternalPropTarget(r.Target, r.TargetMode); tgt != "" && !strings.EqualFold(tgt, coreTarget) {
			_ = p.deletePartLocked(tgt)
		}
	}
	if err := p.setPartLocked(coreTarget, ctCoreProps, buildCorePropsXML(props)); err != nil {
		return err
	}
	if err := p.syncPropRelLocked(relTypeCoreProps, coreTarget); err != nil {
		return err
	}
	if props.hasAppProps() {
		appTarget := pickPropTarget(propRels, relTypeExtProps, "docProps/app.xml")
		for _, r := range propRels {
			if !matchRelType(r.Type, relTypeExtProps) {
				continue
			}
			if tgt := resolveSafeInternalPropTarget(r.Target, r.TargetMode); tgt != "" && !strings.EqualFold(tgt, appTarget) {
				_ = p.deletePartLocked(tgt)
			}
		}
		if err := p.setPartLocked(appTarget, ctExtProps, buildAppPropsXML(props)); err != nil {
			return err
		}
		if err := p.syncPropRelLocked(relTypeExtProps, appTarget); err != nil {
			return err
		}
	} else {
		for _, r := range propRels {
			if matchRelType(r.Type, relTypeExtProps) {
				if tgt := resolveSafeInternalPropTarget(r.Target, r.TargetMode); tgt != "" {
					_ = p.deletePartLocked(tgt)
				}
			}
		}
		p.deleteRelsByTypeLocked("", relTypeExtProps)
		_ = p.deletePartLocked("docProps/app.xml")
	}
	if props.Custom != nil {
		customPath := pickCustomPropsTarget(propRels)
		if len(props.Custom) > 0 {
			if err := p.setPartLocked(customPath, ctCustomProps, buildCustomPropsXML(props.Custom)); err != nil {
				return err
			}
			if err := p.syncPropRelLocked(relTypeCustomProps, customPath); err != nil {
				return err
			}
		} else {
			_ = p.deletePartLocked(customPath)
			p.deleteRelsByTypeLocked("", relTypeCustomProps)
		}
	}
	return nil
}

// CustomProperties 读取独立OPC容器中的全部自定义文档属性副本
// 返回: []DocumentCustomProperty 自定义属性列表副本, error 空指针、关闭或读取错误
func (p *OPCPackage) CustomProperties() ([]DocumentCustomProperty, error) {
	props, err := p.Properties()
	if err != nil {
		return nil, err
	}
	return props.Custom, nil
}

// SetCustomProperty 在独立OPC容器的docProps/custom.xml中新增或按名称更新单条自定义属性
// 入参: prop 待写入的自定义属性条目（Name非空）
// 返回: error 空指针、非法参数、关闭、MCE校验或写入错误
func (p *OPCPackage) SetCustomProperty(prop DocumentCustomProperty) error {
	if p == nil {
		return ErrNilArgument
	}
	if strings.TrimSpace(prop.Name) == "" {
		return ErrInvalidArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	rels, err := p.relationshipsLocked("")
	if err != nil {
		return err
	}
	customPath := pickCustomPropsTarget(rels)
	var existing []DocumentCustomProperty
	if raw, rerr := p.readPartLocked(customPath); rerr == nil && len(raw) > 0 {
		var merr error
		existing, merr = parseCustomPropsXMLStrictWithDepth(raw, p.maxDepthLocked())
		if merr != nil {
			return merr
		}
	} else if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
		return rerr
	}
	updated := false
	item := prop
	if b, ok := item.Value.([]byte); ok {
		item.Value = bytes.Clone(b)
	}
	for i := range existing {
		if strings.EqualFold(existing[i].Name, item.Name) {
			existing[i] = item
			updated = true
			break
		}
	}
	if !updated {
		existing = append(existing, item)
	}
	if err := p.setPartLocked(customPath, ctCustomProps, buildCustomPropsXML(existing)); err != nil {
		return err
	}
	return p.syncPropRelLocked(relTypeCustomProps, customPath)
}

// DeleteCustomProperty 按名称从独立OPC容器的docProps/custom.xml中删除单条自定义属性
// 入参: name 目标自定义属性名称
// 返回: error 空指针、非法参数、未找到、关闭、MCE校验或写入错误
func (p *OPCPackage) DeleteCustomProperty(name string) error {
	if p == nil {
		return ErrNilArgument
	}
	target := strings.TrimSpace(name)
	if target == "" {
		return ErrInvalidArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	rels, err := p.relationshipsLocked("")
	if err != nil {
		return err
	}
	customPath := pickCustomPropsTarget(rels)
	raw, err := p.readPartLocked(customPath)
	if err != nil {
		if errors.Is(err, ErrPartNotFound) {
			return ErrNotFound
		}
		return err
	}
	existing, merr := parseCustomPropsXMLStrictWithDepth(raw, p.maxDepthLocked())
	if merr != nil {
		return merr
	}
	kept := make([]DocumentCustomProperty, 0, len(existing))
	removed := false
	for _, item := range existing {
		if !removed && strings.EqualFold(item.Name, target) {
			removed = true
			continue
		}
		kept = append(kept, item)
	}
	if !removed {
		return ErrNotFound
	}
	if len(kept) == 0 {
		_ = p.deletePartLocked(customPath)
		p.deleteRelsByTypeLocked("", relTypeCustomProps)
		return nil
	}
	return p.setPartLocked(customPath, ctCustomProps, buildCustomPropsXML(kept))
}

// SensitivityLabels 读取独立OPC容器中的全部MIP敏感度标签（合并customXml clbl:labelList与docProps/custom.xml）
// 返回: []SensitivityLabel 敏感度标签列表, error 空指针、关闭、读取或MCE校验错误
func (p *OPCPackage) SensitivityLabels() ([]SensitivityLabel, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	p.mu.RLock()
	defer p.mu.RUnlock()
	parts, err := p.listPartsLocked()
	if err != nil {
		return nil, err
	}
	var fromCustomXML []SensitivityLabel
	maxDepth := p.maxDepthLocked()
	for _, part := range parts {
		if !isCustomXMLItemPath(part) {
			continue
		}
		raw, rerr := p.readPartLocked(part)
		if rerr != nil {
			if errors.Is(rerr, ErrPartNotFound) {
				continue
			}
			return nil, rerr
		}
		parsed, perr := parseSensitivityLabelsFromCustomXMLStrictWithDepth(raw, maxDepth)
		if perr != nil {
			return nil, perr
		}
		if len(parsed) > 0 {
			fromCustomXML = append(fromCustomXML, parsed...)
		}
	}
	props, err := p.propertiesLocked()
	if err != nil {
		return nil, err
	}
	fromProps := parseSensitivityLabelsFromCustomProps(props.Custom)
	return mergeSensitivityLabels(fromCustomXML, fromProps), nil
}

// SetSensitivityLabels 将MIP敏感度标签写入独立OPC容器的docProps/custom.xml与customXml部件（空参数时清除全部标签）
// 入参: labels 待写入的MIP敏感度标签列表
// 返回: error 空指针、关闭、MCE校验或写入错误
func (p *OPCPackage) SetSensitivityLabels(labels ...SensitivityLabel) error {
	if p == nil {
		return ErrNilArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	if len(labels) == 0 {
		return p.deleteSensitivityLabelsLocked()
	}
	rels, err := p.relationshipsLocked("")
	if err != nil {
		return err
	}
	customPath := pickCustomPropsTarget(rels)
	var existing []DocumentCustomProperty
	if raw, rerr := p.readPartLocked(customPath); rerr == nil && len(raw) > 0 {
		var merr error
		existing, merr = parseCustomPropsXMLStrictWithDepth(raw, p.maxDepthLocked())
		if merr != nil {
			return merr
		}
	} else if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
		return rerr
	}
	merged := mergeSensitivityLabelsIntoCustomProps(existing, labels)
	if len(merged) > 0 {
		if err := p.setPartLocked(customPath, ctCustomProps, buildCustomPropsXML(merged)); err != nil {
			return err
		}
		if err := p.syncPropRelLocked(relTypeCustomProps, customPath); err != nil {
			return err
		}
	}
	mainPart := findMainPartFromOPCRels(rels)
	return p.applySensitivityLabelsCustomXMLLocked(labels, mainPart, false)
}

// DeleteSensitivityLabels 清除独立OPC容器docProps/custom.xml与customXml中的全部MIP敏感度标签
// 返回: error 空指针、关闭、MCE校验或写入错误
func (p *OPCPackage) DeleteSensitivityLabels() error {
	if p == nil {
		return ErrNilArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	return p.deleteSensitivityLabelsLocked()
}

// DeleteDigitalSignatureByID 按签名XML Id、origin关系ID或部件路径从独立OPC容器中删除单条数字签名而不破坏其余签名
// 入参: sigID 目标签名ID或路径
// 返回: error 空指针、非法参数、未找到、关闭或删除错误
func (p *OPCPackage) DeleteDigitalSignatureByID(sigID string) error {
	if p == nil {
		return ErrNilArgument
	}
	want := strings.TrimSpace(sigID)
	if want == "" {
		return ErrInvalidArgument
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	rootRels, err := p.relationshipsLocked("")
	if err != nil {
		return err
	}
	originPath := "_xmlsignatures/origin.sigs"
	var originRootRelIDs []string
	for _, r := range rootRels {
		if matchRelType(r.Type, relTypeDigSigOrigin) {
			originRootRelIDs = append(originRootRelIDs, r.ID)
			if !strings.EqualFold(r.TargetMode, "External") {
				if cleaned := cleanOPCPartPath(r.Target); cleaned != "" {
					originPath = cleaned
				}
			}
		}
	}
	originRels, err := p.relationshipsLocked(originPath)
	if err != nil {
		return err
	}
	matchedPart := ""
	matchedRelID := ""
	for _, rel := range originRels {
		if strings.EqualFold(rel.TargetMode, "External") {
			continue
		}
		if !matchRelType(rel.Type, relTypeDigSigSignature) && !strings.Contains(strings.ToLower(rel.Type), "digital-signature/signature") {
			continue
		}
		tgt := resolveOPCRelTargetPath(originPath, rel.Target)
		if tgt == "" || !p.hasPartLocked(tgt) {
			continue
		}
		rawSig, rerr := p.readPartLocked(tgt)
		if rerr != nil {
			return rerr
		}
		xmlID := extractXMLSignatureID(rawSig)
		if matchSignatureIdentifier(want, xmlID, rel.ID, tgt) {
			matchedPart = tgt
			matchedRelID = rel.ID
			break
		}
	}
	if matchedPart == "" {
		parts, lerr := p.listPartsLocked()
		if lerr != nil {
			return lerr
		}
		for _, part := range parts {
			norm := normalizeOPCPartName(part)
			if !strings.HasPrefix(norm, "_xmlsignatures/") || !strings.HasSuffix(norm, ".xml") {
				continue
			}
			rawSig, rerr := p.readPartLocked(part)
			if rerr != nil {
				return rerr
			}
			if matchSignatureIdentifier(want, extractXMLSignatureID(rawSig), "", part) {
				matchedPart = part
				break
			}
		}
	}
	if matchedPart == "" {
		return ErrNotFound
	}
	if err := p.deletePartLocked(matchedPart); err != nil {
		return err
	}
	if matchedRelID != "" {
		_ = p.deleteRelationshipLocked(originPath, matchedRelID)
	}
	remOriginRels, err := p.relationshipsLocked(originPath)
	if err != nil {
		return err
	}
	hasRemainingSig := false
	for _, rel := range remOriginRels {
		if matchRelType(rel.Type, relTypeDigSigSignature) || strings.Contains(strings.ToLower(rel.Type), "digital-signature/signature") {
			hasRemainingSig = true
			break
		}
	}
	if !hasRemainingSig {
		_ = p.deletePartLocked(originPath)
		for _, rid := range originRootRelIDs {
			_ = p.deleteRelationshipLocked("", rid)
		}
		if strings.EqualFold(p.defaultContentTypeLocked("sigs"), ctDigSigOrigin) {
			_ = p.deleteDefaultContentTypeLocked("sigs")
		}
	}
	return nil
}

// buildContentTypesXML 生成规范排序后的[Content_Types].xml字节切片（调用方须持有p.mu读锁或写锁）
// 返回: []byte 序列化后的[Content_Types].xml字节切片
func (p *OPCPackage) buildContentTypesXML() []byte {
	exts := make([]string, 0, len(p.defaults))
	for ext := range p.defaults {
		exts = append(exts, ext)
	}
	sort.Strings(exts)
	partKeys := make([]string, 0, len(p.parts))
	for k := range p.parts {
		partKeys = append(partKeys, k)
	}
	sort.Strings(partKeys)
	buf := make([]byte, 0, 256+len(partKeys)*96)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">`...)
	for _, ext := range exts {
		buf = append(buf, `<Default Extension="`...)
		buf = appendXMLEscaped(buf, ext)
		buf = append(buf, `" ContentType="`...)
		buf = appendXMLEscaped(buf, p.defaults[ext])
		buf = append(buf, `"/>`...)
	}
	for _, k := range partKeys {
		pt := p.parts[k]
		if !pt.hasOverride || pt.contentType == "" {
			continue
		}
		buf = append(buf, `<Override PartName="/`...)
		buf = appendXMLEscaped(buf, pt.name)
		buf = append(buf, `" ContentType="`...)
		buf = appendXMLEscaped(buf, pt.contentType)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</Types>`...)
	return buf
}

// applyStrictConformance 将独立OPC容器内全部.rels关系类型、全部XML部件命名空间及主文档根元素完整转换为ISO/IEC 29500 Strict OOXML，任一XML读取或解析失败立即返回错误
// 返回: error 读取或XML语法规范校验错误
func (p *OPCPackage) applyStrictConformance() error {
	if p == nil {
		return nil
	}
	rootRels, err := p.Relationships("")
	if err != nil {
		return err
	}
	mainNorm := normalizeOPCPartName(findMainPartFromOPCRels(rootRels))
	p.mu.Lock()
	for _, rs := range p.rels {
		if rs == nil || rs.deleted || len(rs.rels) == 0 {
			continue
		}
		if upgraded, changed := upgradeStrictRels(rs.rels); changed {
			rs.rels = upgraded
			rs.modified = true
		}
	}
	partKeys := make([]string, 0, len(p.parts))
	for k := range p.parts {
		partKeys = append(partKeys, k)
	}
	p.mu.Unlock()
	sort.Strings(partKeys)
	for _, k := range partKeys {
		p.mu.RLock()
		pt := p.parts[k]
		if pt == nil {
			p.mu.RUnlock()
			continue
		}
		name := pt.name
		ct := pt.contentType
		hasOv := pt.hasOverride
		p.mu.RUnlock()
		if !isOPCXMLPart(name, ct) {
			continue
		}
		raw, err := p.ReadPart(name)
		if err != nil {
			return fmt.Errorf("strict conformance read part %q failed: %w", name, err)
		}
		if err := checkOPCXMLWellFormed(raw); err != nil {
			return fmt.Errorf("strict conformance invalid xml part %q: %w", name, err)
		}
		if converted, changed := convertXMLPartToStrict(raw, k == mainNorm); changed {
			p.mu.Lock()
			if cur, ok := p.parts[k]; ok {
				cur.data = converted
				cur.rawFile = nil
				cur.rawZip = nil
				cur.rawIdx = -1
				cur.modified = true
				cur.hasOverride = hasOv
			}
			p.mu.Unlock()
		}
	}
	return nil
}

// applyPostProcess 按统一后处理顺序对独立OPC容器执行自定义内容类型/部件/关系、全路径剥宏与打印机配置、变体、自定义XML、缩略图/VBA、属性脱敏与MIP合并及Strict全包转换
// 入参: cfg 内部写出配置
// 返回: error 额外部件路径非法、读取、Strict转换或配置错误
func (p *OPCPackage) applyPostProcess(cfg writeConfig) error {
	if p == nil {
		return nil
	}
	if err := cfg.validate(); err != nil {
		return err
	}
	maxDepth := p.maxDepth()
	if !cfg.shouldPreserveOriginal() && !cfg.postProcessOutputOnly {
		p.mu.Lock()
		for k, pt := range p.parts {
			if pt != nil && !pt.modified && (pt.rawFile != nil || (pt.rawZip != nil && pt.rawIdx >= 0)) {
				delete(p.parts, k)
			}
		}
		for k, rs := range p.rels {
			if rs != nil && !rs.modified && (rs.rawFile != nil || (rs.rawZip != nil && rs.rawIdx >= 0)) {
				delete(p.rels, k)
			}
		}
		p.mu.Unlock()
	}
	for _, ct := range cfg.extraContentTypes {
		if cfg.stripMacros && isOPCMacroContentType(ct.contentType) {
			continue
		}
		if cfg.stripPrinterSettings && isOPCPrinterSettingsContentType(ct.contentType) {
			continue
		}
		if err := p.SetDefaultContentType(ct.ext, ct.contentType); err != nil {
			return err
		}
	}
	for _, ep := range cfg.extraParts {
		if isOPCEscapingPath(ep.Path) {
			return fmt.Errorf("%w: invalid extra part path %q", ErrInvalidArgument, ep.Path)
		}
		cleaned := cleanOPCPartPath(ep.Path)
		if cleaned == "" {
			if strings.Trim(strings.TrimSpace(ep.Path), "/\\") != "" {
				return fmt.Errorf("%w: invalid extra part path %q", ErrInvalidArgument, ep.Path)
			}
			continue
		}
		norm := strings.ToLower(cleaned)
		if norm == "[content_types].xml" {
			return fmt.Errorf("%w: cannot override [Content_Types].xml via extra part", ErrInvalidArgument)
		}
		if cfg.stripMacros && isOPCMacroPart(cleaned) {
			continue
		}
		if cfg.stripPrinterSettings && isOPCPrinterSettingsPart(cleaned) {
			continue
		}
		if strings.HasSuffix(norm, ".rels") {
			srcPart, isRels := opcSourcePartFromRelsPath(cleaned)
			if !isRels {
				return fmt.Errorf("%w: invalid relationships part path %q", ErrInvalidArgument, ep.Path)
			}
			parsedRels, perr := parseRelsXMLBytesCheckedWithDepth(ep.Data, maxDepth)
			if perr != nil {
				return perr
			}
			if cfg.stripExternalLinks {
				parsedRels = filterExternalLinkOPCRels(parsedRels)
			}
			srcKey := normalizeOPCPartName(srcPart)
			p.mu.Lock()
			if srcPart != "" {
				if pt, ok := p.parts[srcKey]; ok {
					srcPart = pt.name
				}
			}
			if len(parsedRels) == 0 {
				p.rels[srcKey] = &opcEditableRels{sourcePart: srcPart, modified: true, deleted: true}
			} else {
				p.rels[srcKey] = &opcEditableRels{sourcePart: srcPart, rels: parsedRels, modified: true}
			}
			p.mu.Unlock()
			continue
		}
		if err := p.SetPart(cleaned, ep.ContentType, ep.Data); err != nil {
			return err
		}
	}
	for _, er := range cfg.extraRels {
		if strings.TrimSpace(er.rel.Type) == "" || strings.TrimSpace(er.rel.Target) == "" {
			continue
		}
		if isOPCEscapingPath(er.sourcePart) || (strings.Trim(strings.TrimSpace(er.sourcePart), "/\\") != "" && cleanOPCPartPath(er.sourcePart) == "") {
			return fmt.Errorf("%w: invalid extra relationship source %q", ErrInvalidArgument, er.sourcePart)
		}
		if !strings.EqualFold(er.rel.TargetMode, "External") && resolveOPCRelTargetPath(er.sourcePart, er.rel.Target) == "" {
			return fmt.Errorf("%w: invalid extra relationship target %q", ErrInvalidArgument, er.rel.Target)
		}
		rel := opcRel{ID: er.rel.ID, Type: er.rel.Type, Target: er.rel.Target, TargetMode: er.rel.TargetMode}
		if cfg.stripMacros && isOPCMacroRel(nil, er.sourcePart, rel) {
			continue
		}
		if cfg.stripPrinterSettings && isOPCPrinterSettingsRel(nil, er.sourcePart, rel) {
			continue
		}
		if cfg.stripExternalLinks && isOPCExternalLinkRel(rel) {
			continue
		}
		if err := p.SetRelationship(er.sourcePart, er.rel); err != nil {
			return err
		}
	}
	rootRels, err := p.Relationships("")
	if err != nil {
		return err
	}
	mainPart := findMainPartFromOPCRels(rootRels)
	mainNorm := normalizeOPCPartName(mainPart)
	if cfg.stripMacros {
		droppedMainMacroRIDs := make(map[string]bool)
		p.mu.Lock()
		effCTLocked := func(pt *opcEditablePart) string {
			if pt != nil && pt.hasOverride {
				return pt.contentType
			}
			return ""
		}
		macroParts := make(map[string]bool)
		for k, pt := range p.parts {
			if pt == nil {
				continue
			}
			if isOPCMacroPart(pt.name) || (k != mainNorm && isOPCMacroContentType(effCTLocked(pt))) {
				macroParts[k] = true
			}
		}
		for _, rs := range p.rels {
			if rs == nil || rs.deleted || len(rs.rels) == 0 {
				continue
			}
			for _, r := range rs.rels {
				if isOPCMacroRel(nil, rs.sourcePart, r) && !strings.EqualFold(r.TargetMode, "External") {
					if tgt := resolveOPCRelTargetPath(rs.sourcePart, r.Target); tgt != "" && tgt != mainNorm {
						macroParts[tgt] = true
					}
				}
			}
		}
		for {
			added := false
			for k, rs := range p.rels {
				if rs == nil || rs.deleted || len(rs.rels) == 0 || !macroParts[k] {
					continue
				}
				for _, r := range rs.rels {
					if strings.EqualFold(r.TargetMode, "External") {
						continue
					}
					if tgt := resolveOPCRelTargetPath(rs.sourcePart, r.Target); tgt != "" && tgt != mainNorm && !macroParts[tgt] {
						if isOPCMacroRel(nil, rs.sourcePart, r) || isOPCMacroPart(tgt) {
							macroParts[tgt] = true
							added = true
						} else if pt, ok := p.parts[tgt]; ok && isOPCMacroContentType(effCTLocked(pt)) {
							macroParts[tgt] = true
							added = true
						}
					}
				}
			}
			if !added {
				break
			}
		}
		for k := range macroParts {
			delete(p.parts, k)
			if rs, ok := p.rels[k]; ok && rs != nil {
				rs.rels = nil
				rs.modified = true
				rs.deleted = true
			}
		}
		for k, rs := range p.rels {
			if rs == nil || rs.deleted || len(rs.rels) == 0 {
				continue
			}
			if k != "" && (macroParts[k] || isOPCMacroPart(rs.sourcePart)) {
				rs.rels = nil
				rs.modified = true
				rs.deleted = true
				continue
			}
			kIsMain := mainNorm != "" && k == mainNorm
			filtered := make([]opcRel, 0, len(rs.rels))
			for _, r := range rs.rels {
				drop := isOPCMacroRel(nil, rs.sourcePart, r)
				if !drop && !strings.EqualFold(r.TargetMode, "External") && macroParts[resolveOPCRelTargetPath(rs.sourcePart, r.Target)] {
					drop = true
				}
				if drop {
					if kIsMain && r.ID != "" {
						droppedMainMacroRIDs[r.ID] = true
					}
					continue
				}
				filtered = append(filtered, r)
			}
			if len(filtered) != len(rs.rels) {
				rs.rels = filtered
				rs.modified = true
				if len(filtered) == 0 {
					rs.deleted = true
				}
			}
		}
		for k, pt := range p.parts {
			if pt != nil && k != mainNorm && isOPCMacroContentType(pt.contentType) {
				pt.contentType = "application/octet-stream"
			}
		}
		opcStripMacroDefaults(p.defaults, func(ext string) bool {
			for k, pt := range p.parts {
				if pt != nil && !pt.hasOverride && strings.TrimPrefix(path.Ext(k), ".") == ext {
					return true
				}
			}
			return false
		})
		p.mu.Unlock()
		if len(droppedMainMacroRIDs) > 0 && mainPart != "" {
			rawWB, rerr := p.ReadPart(mainPart)
			if rerr != nil {
				if !errors.Is(rerr, ErrPartNotFound) {
					return rerr
				}
			} else if len(rawWB) > 0 {
				cleanedWB, changed, serr := stripWorkbookMacroSheetRefsWithDepth(rawWB, droppedMainMacroRIDs, maxDepth)
				if serr != nil {
					return serr
				}
				if changed {
					if err := p.SetPart(mainPart, p.PartContentType(mainPart), cleanedWB); err != nil {
						return err
					}
				}
			}
		}
	}
	if cfg.stripPrinterSettings {
		p.mu.Lock()
		effCTLocked := func(pt *opcEditablePart) string {
			if pt != nil && pt.hasOverride {
				return pt.contentType
			}
			return ""
		}
		printerParts := make(map[string]bool)
		for k, pt := range p.parts {
			if pt == nil {
				continue
			}
			if isOPCPrinterSettingsPart(pt.name) || (k != mainNorm && isOPCPrinterSettingsContentType(effCTLocked(pt))) {
				printerParts[k] = true
			}
		}
		for _, rs := range p.rels {
			if rs == nil || rs.deleted || len(rs.rels) == 0 {
				continue
			}
			for _, r := range rs.rels {
				if isOPCPrinterSettingsRel(nil, rs.sourcePart, r) && !strings.EqualFold(r.TargetMode, "External") {
					if tgt := resolveOPCRelTargetPath(rs.sourcePart, r.Target); tgt != "" && tgt != mainNorm {
						printerParts[tgt] = true
					}
				}
			}
		}
		for k := range printerParts {
			delete(p.parts, k)
			if rs, ok := p.rels[k]; ok && rs != nil {
				rs.rels = nil
				rs.modified = true
				rs.deleted = true
			}
		}
		for k, rs := range p.rels {
			if rs == nil || rs.deleted || len(rs.rels) == 0 {
				continue
			}
			if k != "" && (printerParts[k] || isOPCPrinterSettingsPart(rs.sourcePart)) {
				rs.rels = nil
				rs.modified = true
				rs.deleted = true
				continue
			}
			filtered := make([]opcRel, 0, len(rs.rels))
			for _, r := range rs.rels {
				if isOPCPrinterSettingsRel(nil, rs.sourcePart, r) {
					continue
				}
				if !strings.EqualFold(r.TargetMode, "External") && printerParts[resolveOPCRelTargetPath(rs.sourcePart, r.Target)] {
					continue
				}
				filtered = append(filtered, r)
			}
			if len(filtered) != len(rs.rels) {
				rs.rels = filtered
				rs.modified = true
				if len(filtered) == 0 {
					rs.deleted = true
				}
			}
		}
		for _, pt := range p.parts {
			if pt != nil && isOPCPrinterSettingsContentType(pt.contentType) {
				pt.contentType = "application/octet-stream"
			}
		}
		opcStripPrinterSettingsDefaults(p.defaults, func(ext string) bool {
			for k, pt := range p.parts {
				if pt != nil && !pt.hasOverride && strings.TrimPrefix(path.Ext(k), ".") == ext {
					return true
				}
			}
			return false
		})
		p.mu.Unlock()
	}
	if cfg.stripExternalLinks {
		p.mu.Lock()
		for _, rs := range p.rels {
			if rs == nil || rs.deleted || len(rs.rels) == 0 {
				continue
			}
			filtered := filterExternalLinkOPCRels(rs.rels)
			if len(filtered) != len(rs.rels) {
				rs.rels = filtered
				rs.modified = true
				if len(filtered) == 0 {
					rs.deleted = true
				}
			}
		}
		p.mu.Unlock()
	}
	if mainPart != "" && (cfg.documentVariant != "" || cfg.stripMacros || len(cfg.vbaProject) > 0) {
		origCT := p.PartContentType(mainPart)
		format := formatFromContentType(origCT)
		normMain := normalizeOPCPartName(mainPart)
		if format == "" {
			switch {
			case strings.HasPrefix(normMain, "word/"):
				format = FormatDOCX
			case strings.HasPrefix(normMain, "xl/"):
				format = FormatXLSX
			case strings.HasPrefix(normMain, "ppt/"):
				format = FormatPPTX
			}
		}
		if format != "" {
			newCT := resolveMainContentType(format, cfg, origCT)
			if newCT != "" && !strings.EqualFold(newCT, origCT) {
				p.mu.Lock()
				if pt, ok := p.parts[normMain]; ok {
					pt.contentType = newCT
					pt.hasOverride = true
				}
				p.mu.Unlock()
			}
		}
	}
	curRootRels, err := p.Relationships("")
	if err != nil {
		return err
	}
	curMain := findMainPartFromOPCRels(curRootRels)
	if len(cfg.customXMLParts) > 0 {
		for _, cp := range cfg.customXMLParts {
			itemPath, propsPath := allocCustomXMLPaths(cp, p.HasPart)
			if err := p.SetPart(itemPath, ctXML, cp.Data); err != nil {
				return err
			}
			propsData := cp.PropsXML
			if len(propsData) == 0 {
				propsData = buildCustomXMLPropsWithDeterministic(cp.ItemID, cp.SchemaURIs, cp.Data, cfg.deterministic)
			}
			if err := p.SetPart(propsPath, ctCustomXMLProps, propsData); err != nil {
				return err
			}
			if err := p.SetRelationship(itemPath, OPCRelationship{Type: relTypeCustomXMLProps, Target: opcRelRelativePath(itemPath, propsPath)}); err != nil {
				return err
			}
			if curMain != "" {
				if err := p.SetRelationship(curMain, OPCRelationship{Type: relTypeCustomXML, Target: opcRelRelativePath(curMain, itemPath)}); err != nil {
					return err
				}
			} else {
				if err := p.SetRelationship("", OPCRelationship{Type: relTypeCustomXML, Target: itemPath}); err != nil {
					return err
				}
			}
		}
	}
	if cfg.hasThumbnail {
		thumbRels, rerr := p.Relationships("")
		if rerr != nil {
			return rerr
		}
		for _, r := range thumbRels {
			if matchRelType(r.Type, relTypeThumbnail) {
				if !strings.EqualFold(r.TargetMode, "External") {
					_ = p.DeletePart(r.Target)
				}
				_ = p.DeleteRelationship("", r.ID)
			}
		}
		for _, cand := range opcThumbnailFallbackPaths() {
			_ = p.DeletePart(cand)
		}
		if len(cfg.thumbnailData) > 0 {
			ext, ct := normalizeImageExtAndCT(cfg.thumbnailData, cfg.thumbnailFormat)
			thumbPath := "docProps/thumbnail." + ext
			if err := p.SetDefaultContentType(ext, ct); err != nil {
				return err
			}
			if err := p.SetPart(thumbPath, "", cfg.thumbnailData); err != nil {
				return err
			}
			if err := p.SetRelationship("", OPCRelationship{Type: relTypeThumbnail, Target: thumbPath}); err != nil {
				return err
			}
		}
	}
	if !cfg.stripMacros && len(cfg.vbaProject) > 0 && curMain != "" {
		vbaPath := resolveVBAPartPathForMain(curMain)
		if err := p.SetPart(vbaPath, ctVBAProject, cfg.vbaProject); err != nil {
			return err
		}
		relTarget := opcRelRelativePath(curMain, vbaPath)
		updated := false
		mainRels, rerr := p.Relationships(curMain)
		if rerr != nil {
			return rerr
		}
		for _, r := range mainRels {
			if matchRelType(r.Type, relTypeVBAProject) {
				r.Target = relTarget
				r.TargetMode = ""
				if err := p.SetRelationship(curMain, r); err != nil {
					return err
				}
				updated = true
				break
			}
		}
		if !updated {
			if err := p.SetRelationship(curMain, OPCRelationship{Type: relTypeVBAProject, Target: relTarget}); err != nil {
				return err
			}
		}
	}
	if cfg.hasProps && cfg.props.isZero() {
		propRels, rerr := p.Relationships("")
		if rerr != nil {
			return rerr
		}
		for _, r := range propRels {
			if matchRelType(r.Type, relTypeCoreProps) || matchRelType(r.Type, relTypeExtProps) || matchRelType(r.Type, relTypeCustomProps) {
				if tgt := resolveSafeInternalPropTarget(r.Target, r.TargetMode); tgt != "" {
					_ = p.DeletePart(tgt)
				}
			}
		}
		p.deleteRelsByType("", relTypeCoreProps)
		p.deleteRelsByType("", relTypeExtProps)
		p.deleteRelsByType("", relTypeCustomProps)
		_ = p.DeletePart("docProps/core.xml")
		_ = p.DeletePart("docProps/app.xml")
		_ = p.DeletePart("docProps/custom.xml")
		if err := p.SetPart("docProps/core.xml", ctCoreProps, buildCorePropsXML(DocumentProperties{})); err != nil {
			return err
		}
		if err := p.SetRelationship("", OPCRelationship{Type: relTypeCoreProps, Target: "docProps/core.xml"}); err != nil {
			return err
		}
	} else if cfg.hasProps {
		propRels, rerr := p.Relationships("")
		if rerr != nil {
			return rerr
		}
		coreTarget := pickPropTarget(propRels, relTypeCoreProps, "docProps/core.xml")
		for _, r := range propRels {
			if !matchRelType(r.Type, relTypeCoreProps) {
				continue
			}
			if tgt := resolveSafeInternalPropTarget(r.Target, r.TargetMode); tgt != "" && !strings.EqualFold(tgt, coreTarget) {
				_ = p.DeletePart(tgt)
			}
		}
		if !strings.EqualFold(coreTarget, "docProps/core.xml") {
			_ = p.DeletePart("docProps/core.xml")
		}
		if err := p.SetPart(coreTarget, ctCoreProps, buildCorePropsXML(cfg.props)); err != nil {
			return err
		}
		if err := p.syncPropRel(relTypeCoreProps, coreTarget); err != nil {
			return err
		}
		if cfg.props.hasAppProps() {
			appTarget := pickPropTarget(propRels, relTypeExtProps, "docProps/app.xml")
			for _, r := range propRels {
				if !matchRelType(r.Type, relTypeExtProps) {
					continue
				}
				if tgt := resolveSafeInternalPropTarget(r.Target, r.TargetMode); tgt != "" && !strings.EqualFold(tgt, appTarget) {
					_ = p.DeletePart(tgt)
				}
			}
			if !strings.EqualFold(appTarget, "docProps/app.xml") {
				_ = p.DeletePart("docProps/app.xml")
			}
			if err := p.SetPart(appTarget, ctExtProps, buildAppPropsXML(cfg.props)); err != nil {
				return err
			}
			if err := p.syncPropRel(relTypeExtProps, appTarget); err != nil {
				return err
			}
		} else {
			for _, r := range propRels {
				if matchRelType(r.Type, relTypeExtProps) {
					if tgt := resolveSafeInternalPropTarget(r.Target, r.TargetMode); tgt != "" {
						_ = p.DeletePart(tgt)
					}
				}
			}
			p.deleteRelsByType("", relTypeExtProps)
			_ = p.DeletePart("docProps/app.xml")
		}
	}
	if (cfg.hasProps && cfg.props.Custom != nil) || len(cfg.sensitivityLabels) > 0 {
		customRels, rerr := p.Relationships("")
		if rerr != nil {
			return rerr
		}
		customPath := pickCustomPropsTarget(customRels)
		var existingCustom []DocumentCustomProperty
		if !(cfg.hasProps && cfg.props.isZero()) {
			raw, rerr := p.ReadPart(customPath)
			if rerr != nil && !errors.Is(rerr, ErrPartNotFound) {
				return rerr
			}
			if rerr == nil && len(raw) > 0 {
				var merr error
				existingCustom, merr = parseCustomPropsXMLStrictWithDepth(raw, maxDepth)
				if merr != nil {
					return merr
				}
			} else if !strings.EqualFold(customPath, "docProps/custom.xml") {
				raw2, rerr2 := p.ReadPart("docProps/custom.xml")
				if rerr2 != nil && !errors.Is(rerr2, ErrPartNotFound) {
					return rerr2
				}
				if rerr2 == nil && len(raw2) > 0 {
					var merr error
					existingCustom, merr = parseCustomPropsXMLStrictWithDepth(raw2, maxDepth)
					if merr != nil {
						return merr
					}
				}
			}
		}
		mergedCustom := mergeCustomPropsWithLabels(existingCustom, cfg.hasProps, cfg.props.Custom, cfg.sensitivityLabels)
		if len(mergedCustom) > 0 {
			if err := p.SetPart(customPath, ctCustomProps, buildCustomPropsXML(mergedCustom)); err != nil {
				return err
			}
			if err := p.syncPropRel(relTypeCustomProps, customPath); err != nil {
				return err
			}
		} else if cfg.hasProps && cfg.props.Custom != nil && len(cfg.props.Custom) == 0 {
			_ = p.DeletePart(customPath)
			p.deleteRelsByType("", relTypeCustomProps)
		}
		if len(cfg.sensitivityLabels) > 0 {
			if err := applySensitivityLabelsCustomXMLToOPCPackage(p, cfg.sensitivityLabels, curMain, cfg.deterministic); err != nil {
				return err
			}
		}
	}
	if cfg.strictConformance {
		if err := p.applyStrictConformance(); err != nil {
			return err
		}
	}
	return nil
}

// writePlainZipWithConfigContext 携带确定性打包配置将独立OPCPackage写出为标准ZIP流
// 入参: ctx 取消上下文, w 目标输出流, level DEFLATE压缩级别, deterministic 是否启用确定性打包, modTime 确定性修改时间
// 返回: error 写出、压缩或取消错误
func (p *OPCPackage) writePlainZipWithConfigContext(ctx context.Context, w io.Writer, level int, deterministic bool, modTime time.Time) error {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	p.mu.RLock()
	defer p.mu.RUnlock()
	if p.closed {
		return os.ErrClosed
	}
	return p.writePlainZipWithConfigLocked(ctx, w, level, deterministic, modTime)
}

// writePlainZipWithConfigLocked 在持读锁状态下按可选确定性模式写出标准ZIP流
// 入参: ctx 取消上下文, w 目标输出流, level DEFLATE压缩级别, deterministic 是否启用确定性打包, modTime 确定性修改时间
// 返回: error 写出、压缩或取消错误
func (p *OPCPackage) writePlainZipWithConfigLocked(ctx context.Context, w io.Writer, level int, deterministic bool, modTime time.Time) error {
	if !isValidCompressionLevel(level) {
		level = gfxgo.FlateDefaultCompression
	}
	if deterministic && modTime.IsZero() {
		modTime = defaultDeterministicModTime
	}
	bw := opcBufWriterPool.Get().(*bufio.Writer)
	bw.Reset(w)
	defer func() {
		bw.Reset(io.Discard)
		opcBufWriterPool.Put(bw)
	}()
	zw := zip.NewWriter(bw)
	zw.RegisterCompressor(zip.Deflate, func(dst io.Writer) (io.WriteCloser, error) {
		return &pooledFlateWriteCloser{fw: gfxgo.AcquireFlateWriter(dst, level)}, nil
	})
	createEntry := func(name string) (io.Writer, error) {
		method := zip.Deflate
		if level == flate.NoCompression || opcShouldStorePart(name) {
			method = zip.Store
		}
		if deterministic {
			return zw.CreateHeader(&zip.FileHeader{Name: name, Method: method, Modified: modTime})
		}
		if method == zip.Store {
			return zw.CreateHeader(&zip.FileHeader{Name: name, Method: zip.Store})
		}
		return zw.Create(name)
	}
	writeBytesEntry := func(name string, payload []byte) error {
		ew, err := createEntry(name)
		if err != nil {
			return err
		}
		_, err = ew.Write(payload)
		return err
	}
	explicitStream := opcMaxStreamPartBytes
	rawSize := int64(0)
	if p.srcPkg != nil {
		explicitStream = p.srcPkg.maxStreamBytes
		rawSize = p.srcPkg.rawSize
	}
	var overlapDet opcOverlapTracker
	overlapped := false
	var copyCompBytes uint64
	copyHasDeflate := false
	copyCompOverflow := false
	addStreamCompFast := func(fz *opcFastZipReader, fidx int, name string) {
		if fz == nil || fidx < 0 || fidx >= len(fz.entries) {
			return
		}
		norm := normalizeOPCPartName(name)
		if overlapDet.recordFast(norm, fz, fidx, rawSize) {
			overlapped = true
		}
		if deterministic || !opcCanCopyFastEntry(fz, fidx, name, level) {
			copyHasDeflate = true
			comp := fz.entries[fidx].compSize
			if rawSize > 0 && comp > uint64(rawSize) {
				comp = uint64(rawSize)
			}
			if comp > math.MaxUint64-copyCompBytes {
				copyCompOverflow = true
			} else {
				copyCompBytes += comp
			}
		}
	}
	addStreamComp := func(zf *zip.File, name string) {
		if zf == nil {
			return
		}
		norm := normalizeOPCPartName(name)
		if overlapDet.record(norm, zf, rawSize) {
			overlapped = true
		}
		if deterministic || !opcCanCopyZipFile(zf, name, level) {
			copyHasDeflate = true
			comp := zf.CompressedSize64
			if rawSize > 0 && comp > uint64(rawSize) {
				comp = uint64(rawSize)
			}
			if comp > math.MaxUint64-copyCompBytes {
				copyCompOverflow = true
			} else {
				copyCompBytes += comp
			}
		}
	}
	var rawCTName string
	var rawCTFZ *opcFastZipReader
	rawCTIdx := -1
	var rawCTZF *zip.File
	hasRawCT := false
	if p.preserveRawCT && p.srcPkg != nil {
		rawCTName, rawCTFZ, rawCTIdx, rawCTZF, hasRawCT = p.rawSrcEntryLocked("[Content_Types].xml")
		if hasRawCT {
			if rawCTFZ != nil && rawCTIdx >= 0 {
				addStreamCompFast(rawCTFZ, rawCTIdx, rawCTName)
			} else if rawCTZF != nil {
				addStreamComp(rawCTZF, rawCTName)
			}
		}
	}
	for _, pt := range p.parts {
		if !pt.modified {
			if pt.rawZip != nil && pt.rawIdx >= 0 {
				addStreamCompFast(pt.rawZip, pt.rawIdx, pt.name)
			} else if pt.rawFile != nil {
				addStreamComp(pt.rawFile, pt.name)
			}
		}
	}
	for _, rs := range p.rels {
		if rs.isActive() && !rs.modified {
			if rs.rawZip != nil && rs.rawIdx >= 0 {
				addStreamCompFast(rs.rawZip, rs.rawIdx, opcRelsPathFor(rs.sourcePart))
			} else if rs.rawFile != nil {
				addStreamComp(rs.rawFile, opcRelsPathFor(rs.sourcePart))
			}
		}
	}
	invalidRels := p.rawInvalidRelsPathsLocked()
	for _, rp := range invalidRels {
		if origName, fz, fidx, zf, ok := p.rawSrcEntryLocked(rp); ok {
			if fz != nil && fidx >= 0 {
				addStreamCompFast(fz, fidx, origName)
			} else if zf != nil {
				addStreamComp(zf, origName)
			}
		}
	}
	copyLimit := resolveStreamCopyTotalLimit(copyCompBytes, rawSize, copyHasDeflate || overlapped, copyCompOverflow, explicitStream)
	copyTracker := opcDecompTracker{limit: copyLimit, errPrefix: "opc stream total decompressed size"}
	var overlapTracker *opcDecompTracker
	if overlapped && explicitStream >= 0 {
		ovLimit := resolveOverlapLimit(rawSize, copyLimit, explicitStream)
		overlapTracker = &opcDecompTracker{limit: ovLimit, errPrefix: "opc overlapping zip entries decompressed size"}
	}
	copyOrRecompressFast := func(fz *opcFastZipReader, fidx int, name string) error {
		if !overlapped && !deterministic && opcCanCopyFastEntry(fz, fidx, name, level) {
			return fz.copyEntryRawToZip(zw, fidx, name)
		}
		rawRC, err := fz.open(fidx, 0)
		if err != nil {
			return err
		}
		streamLimit := resolveStreamPartLimitForFastEntry(fz.entries[fidx], rawSize, explicitStream)
		var total *opcDecompTracker
		if explicitStream >= 0 {
			total = &copyTracker
		}
		rc := newOPCLimitedReadCloser(rawRC, normalizeOPCPartName(name), streamLimit, total, overlapTracker)
		ew, err := createEntry(name)
		if err != nil {
			_ = rc.Close()
			return err
		}
		_, copyErr := io.Copy(ew, rc)
		closeErr := rc.Close()
		if copyErr != nil {
			return copyErr
		}
		return closeErr
	}
	copyOrRecompress := func(zf *zip.File, name string) error {
		if !overlapped && !deterministic && opcCanCopyZipFile(zf, name, level) {
			return zw.Copy(zf)
		}
		rawRC, err := zf.Open()
		if err != nil {
			return err
		}
		streamLimit := resolveStreamPartLimit(zf, rawSize, explicitStream)
		var total *opcDecompTracker
		if explicitStream >= 0 {
			total = &copyTracker
		}
		rc := newOPCLimitedReadCloser(rawRC, normalizeOPCPartName(name), streamLimit, total, overlapTracker)
		ew, err := createEntry(name)
		if err != nil {
			_ = rc.Close()
			return err
		}
		_, copyErr := io.Copy(ew, rc)
		closeErr := rc.Close()
		if copyErr != nil {
			return copyErr
		}
		return closeErr
	}
	partKeys := make([]string, 0, len(p.parts))
	for k := range p.parts {
		partKeys = append(partKeys, k)
	}
	sort.Strings(partKeys)
	relKeys := make([]string, 0, len(p.rels))
	for k := range p.rels {
		relKeys = append(relKeys, k)
	}
	sort.Strings(relKeys)
	entries := make([]opcPreparedEntry, 0, 1+len(partKeys)+len(relKeys)+len(invalidRels))
	appendMemEntry := func(name string, payload []byte) {
		method := zip.Deflate
		if level == flate.NoCompression || opcShouldStorePart(name) {
			method = zip.Store
		}
		entries = append(entries, opcPreparedEntry{name: name, payload: payload, method: method})
	}
	if p.preserveRawCT && p.srcPkg != nil {
		if hasRawCT {
			if rawCTFZ != nil && rawCTIdx >= 0 {
				entries = append(entries, opcPreparedEntry{name: rawCTName, rawZip: rawCTFZ, rawIdx: rawCTIdx})
			} else if rawCTZF != nil {
				entries = append(entries, opcPreparedEntry{name: rawCTName, rawFile: rawCTZF, rawIdx: -1})
			} else if rawBytes, rerr := p.srcPkg.readPart("[Content_Types].xml"); rerr == nil {
				appendMemEntry(rawCTName, rawBytes)
			}
		}
	} else {
		appendMemEntry("[Content_Types].xml", p.buildContentTypesXML())
	}
	for _, k := range partKeys {
		pt := p.parts[k]
		if !pt.modified && pt.rawZip != nil && pt.rawIdx >= 0 {
			entries = append(entries, opcPreparedEntry{name: pt.name, rawZip: pt.rawZip, rawIdx: pt.rawIdx})
			continue
		}
		if !pt.modified && pt.rawFile != nil {
			entries = append(entries, opcPreparedEntry{name: pt.name, rawFile: pt.rawFile, rawIdx: -1})
			continue
		}
		appendMemEntry(pt.name, pt.data)
	}
	for _, k := range relKeys {
		rs := p.rels[k]
		if !rs.isActive() {
			continue
		}
		relsPath := opcRelsPathFor(rs.sourcePart)
		if !rs.modified && rs.rawZip != nil && rs.rawIdx >= 0 {
			entries = append(entries, opcPreparedEntry{name: relsPath, rawZip: rs.rawZip, rawIdx: rs.rawIdx})
			continue
		}
		if !rs.modified && rs.rawFile != nil {
			entries = append(entries, opcPreparedEntry{name: relsPath, rawFile: rs.rawFile, rawIdx: -1})
			continue
		}
		appendMemEntry(relsPath, buildRelsXML(rs.rels))
	}
	for _, rp := range invalidRels {
		if err := ctx.Err(); err != nil {
			_ = zw.Close()
			return err
		}
		origName, fz, fidx, zf, ok := p.rawSrcEntryLocked(rp)
		if !ok {
			continue
		}
		if fz != nil && fidx >= 0 {
			entries = append(entries, opcPreparedEntry{name: origName, rawZip: fz, rawIdx: fidx})
			continue
		}
		if zf != nil {
			entries = append(entries, opcPreparedEntry{name: origName, rawFile: zf, rawIdx: -1})
			continue
		}
		rawBytes, rerr := p.srcPkg.readRelsPart(rp)
		if rerr != nil {
			_ = zw.Close()
			return rerr
		}
		appendMemEntry(origName, rawBytes)
	}
	if err := opcParallelPrecompress(ctx, entries, level); err != nil {
		_ = zw.Close()
		return err
	}
	for i := range entries {
		if err := ctx.Err(); err != nil {
			_ = zw.Close()
			return err
		}
		ent := &entries[i]
		if ent.rawZip != nil && ent.rawIdx >= 0 {
			if err := copyOrRecompressFast(ent.rawZip, ent.rawIdx, ent.name); err != nil {
				_ = zw.Close()
				return err
			}
			continue
		}
		if ent.rawFile != nil {
			if err := copyOrRecompress(ent.rawFile, ent.name); err != nil {
				_ = zw.Close()
				return err
			}
			continue
		}
		if ent.compDone {
			if err := opcWritePrecompressedEntry(zw, ent, deterministic, modTime); err != nil {
				_ = zw.Close()
				return err
			}
			continue
		}
		if err := writeBytesEntry(ent.name, ent.payload); err != nil {
			_ = zw.Close()
			return err
		}
	}
	if err := zw.Close(); err != nil {
		return err
	}
	return bw.Flush()
}

// WriteTo 将独立OPC容器写出至目标io.Writer并实现io.WriterTo接口
// 入参: w 目标输出流
// 返回: int64 写入的字节总数, error 参数、关闭或写出错误
func (p *OPCPackage) WriteTo(w io.Writer) (int64, error) {
	return p.WriteToContext(context.Background(), w)
}

// cloneForWriteLocked 在持有p.mu读锁时浅拷贝OPCPackage元数据结构以便应用一次性WriteOption而不修改原实例
// 返回: *OPCPackage 临时写出副本
func (p *OPCPackage) cloneForWriteLocked() *OPCPackage {
	cp := &OPCPackage{
		srcPkg:                 p.srcPkg,
		parts:                  make(map[string]*opcEditablePart, len(p.parts)),
		defaults:               make(map[string]string, len(p.defaults)),
		rels:                   make(map[string]*opcEditableRels, len(p.rels)),
		preserveRawCT:          p.preserveRawCT,
		preserveRawInvalidRels: p.preserveRawInvalidRels,
		zipNormalized:          p.zipNormalized,
	}
	for k, v := range p.defaults {
		cp.defaults[k] = v
	}
	for k, v := range p.parts {
		ptCopy := *v
		cp.parts[k] = &ptCopy
	}
	for k, v := range p.rels {
		relCopy := *v
		if len(v.rels) > 0 {
			relCopy.rels = append([]opcRel(nil), v.rels...)
		}
		cp.rels[k] = &relCopy
	}
	return cp
}

// WriteToWithOptions 携带可选WriteOption将独立OPC容器写出至目标io.Writer
// 入参: w 目标输出流, opts 可选写出配置项
// 返回: int64 写入的字节总数, error 参数、关闭或写出错误
func (p *OPCPackage) WriteToWithOptions(w io.Writer, opts ...WriteOption) (int64, error) {
	return p.WriteToContext(context.Background(), w, opts...)
}

// SaveFile 将独立OPC容器原子落盘保存至指定本地文件路径
// 入参: filePath 目标文件路径, opts 可选写出配置项
// 返回: error 参数、关闭、原子落盘或写出错误
func (p *OPCPackage) SaveFile(filePath string, opts ...WriteOption) error {
	return p.SaveFileContext(context.Background(), filePath, opts...)
}

// SaveFileContext 携带上下文与可选WriteOption将独立OPC容器原子落盘保存至指定本地文件路径
// 入参: ctx 取消上下文, filePath 目标文件路径, opts 可选写出配置项
// 返回: error 参数、关闭、取消、原子落盘或写出错误
func (p *OPCPackage) SaveFileContext(ctx context.Context, filePath string, opts ...WriteOption) error {
	if p == nil {
		return ErrNilArgument
	}
	p.mu.RLock()
	unavailable := p.closed || p.isUninitializedLocked()
	p.mu.RUnlock()
	if unavailable {
		return os.ErrClosed
	}
	cfg := applyWriteOptions(opts)
	clear(cfg.encryption.Password)
	cfg.encryption.Password = nil
	return saveOOXMLFileAtomicWithConfig(ctx, filePath, cfg, func(w io.Writer) (int64, error) {
		return p.WriteToContext(ctx, w, opts...)
	})
}

// WriteToContext 携带上下文与可选WriteOption将独立OPC容器写出（未修改条目零解压直通，支持加密、签名、剥宏、变体与压缩级别）
// 入参: ctx 取消上下文, w 目标输出流, opts 可选写出配置项
// 返回: int64 写入的字节总数（明文直通中途失败时返回真实已落盘字节数）, error 参数、关闭、取消或写出错误
func (p *OPCPackage) WriteToContext(ctx context.Context, w io.Writer, opts ...WriteOption) (int64, error) {
	if p == nil {
		return 0, ErrNilArgument
	}
	if w == nil {
		return 0, ErrNilArgument
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	cfg := applyWriteOptions(opts)
	defer func() {
		clear(cfg.encryption.Password)
		cfg.encryption.Password = nil
	}()
	if err := cfg.validate(); err != nil {
		return 0, err
	}
	level := gfxgo.FlateDefaultCompression
	if cfg.hasCompressionLevel {
		level = cfg.compressionLevel
	}
	sinkCfg := cfg
	sinkCfg.preserveOriginalSet = false
	sinkCfg.preserveOriginal = true
	sinkCfg.stripMacros = false
	sinkCfg.stripPrinterSettings = false
	sinkCfg.stripExternalLinks = false
	sinkCfg.documentVariant = ""
	sinkCfg.vbaProject = nil
	sinkCfg.hasThumbnail = false
	sinkCfg.sensitivityLabels = nil
	sinkCfg.strictConformance = false
	if len(cfg.signatures) == 0 {
		sinkCfg.deterministic = false
	}
	sinkCfg.extraParts = nil
	sinkCfg.extraRels = nil
	sinkCfg.extraContentTypes = nil
	sinkCfg.customXMLParts = nil
	sinkCfg.hasProps = false
	var sink *ooxmlStreamSink
	finished := false
	defer func() {
		if sink != nil && !finished {
			sink.Abort()
		}
	}()
	werr := func() error {
		p.mu.RLock()
		defer p.mu.RUnlock()
		if p.closed || p.isUninitializedLocked() {
			return os.ErrClosed
		}
		target := p
		hasOverlay := cfg.needsStreamPostProcess() || !cfg.shouldPreserveOriginal() || cfg.hasProps || len(cfg.extraParts) > 0 || len(cfg.extraRels) > 0 || len(cfg.extraContentTypes) > 0 || len(cfg.customXMLParts) > 0
		if hasOverlay {
			target = p.cloneForWriteLocked()
			if perr := target.applyPostProcess(cfg); perr != nil {
				return perr
			}
		}
		var err error
		sink, err = newOOXMLStreamSink(w, sinkCfg)
		if err != nil {
			return err
		}
		sink.markInlineExtraAppliedFull(true, true)
		return target.writePlainZipWithConfigLocked(ctx, sink, level, cfg.deterministic, cfg.effectiveDeterministicModTime())
	}()
	if werr != nil {
		return sink.bytesWritten(), werr
	}
	n, ferr := sink.FinishContext(ctx)
	finished = true
	return n, ferr
}

// Close 关闭独立OPC容器并释放底层文件与解密读取器句柄（幂等安全）
// 返回: error 关闭底层句柄时遇到的错误
func (p *OPCPackage) Close() error {
	if p == nil {
		return nil
	}
	p.mu.Lock()
	defer p.mu.Unlock()
	if p.closed {
		return nil
	}
	p.closed = true
	f := p.file
	p.file = nil
	dc := p.decCloser
	p.decCloser = nil
	var firstErr error
	if dc != nil {
		firstErr = dc.Close()
	}
	if f != nil {
		if err := f.Close(); err != nil && firstErr == nil {
			firstErr = err
		}
	}
	return firstErr
}

// bytesWritten 返回当前流式写出Sink已实际写入底层目标io.Writer的字节总数
// 返回: int64 底层输出流累计写入字节数
func (s *ooxmlStreamSink) bytesWritten() int64 {
	if s == nil || s.outCW == nil {
		return 0
	}
	return s.outCW.n
}
