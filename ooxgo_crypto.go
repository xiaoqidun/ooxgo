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
	"bufio"
	"bytes"
	"context"
	"crypto"
	"crypto/aes"
	"crypto/cipher"
	"crypto/des"
	"crypto/hmac"
	"crypto/md5"
	"crypto/rand"
	"crypto/rsa"
	"crypto/sha1"
	"crypto/sha256"
	"crypto/sha512"
	"crypto/subtle"
	"crypto/x509"
	"encoding/base64"
	"encoding/binary"
	"encoding/xml"
	"errors"
	"fmt"
	"hash"
	"io"
	"math"
	"math/bits"
	"os"
	"runtime"
	"strings"
	"sync"
	"unicode/utf16"
	"unicode/utf8"
)

// MS-OFFCRYPTO规范版本、算法标志与分块缓存常量
const (
	offCryptoDefaultSpinCount    = 100000
	offCryptoMaxSpinCount        = 10000000
	offCryptoMaxEncInfoSize      = int64(16 << 20)
	offCryptoSegmentSize         = 4096
	offCryptoCacheSlots          = 16
	offCryptoStdSpinCount        = 50000
	offCryptoRC4CryptoAPISegment = 512
	offCryptoBinaryRC4Segment    = 1024
	offCryptoStreamMemLimit      = 64 * 1024
	offCryptoFlagCryptoAPI       = uint32(0x00000004)
	offCryptoFlagExternal        = uint32(0x00000010)
	offCryptoFlagAES             = uint32(0x00000020)
	offCryptoAlgAES128           = uint32(0x0000660E)
	offCryptoAlgAES192           = uint32(0x0000660F)
	offCryptoAlgAES256           = uint32(0x00006610)
	offCryptoAlgRC4              = uint32(0x00006801)
	offCryptoHashSHA1            = uint32(0x00008004)
	offCryptoPasswordURI         = "http://schemas.microsoft.com/office/2006/keyEncryptor/password"
	offCryptoCertURI             = "http://schemas.microsoft.com/office/2006/keyEncryptor/certificate"
	offCryptoDefaultPassword     = "VelvetSweatshop"
	irmLicenseDirectReadLimit    = int64(1 << 20)
	irmDRMContentPrefixLimit     = int64(64 * 1024)
	irmMaxStreamScanBytes        = int64(4 << 20)
	irmStreamScanChunkSize       = 64 * 1024
	offCryptoBatchSegs           = 16
	offCryptoBatchSize           = offCryptoBatchSegs * offCryptoSegmentSize
	offCryptoBufWriterSize       = 64 * 1024
)

// cryptoSeg4KPool 等对象池复用加解密热点4KB段缓冲、64KB批缓冲、32KB校验缓冲与64KB落盘缓冲写入器
var (
	cryptoSeg4KPool = sync.Pool{
		New: func() any {
			return new([offCryptoSegmentSize]byte)
		},
	}
	cryptoBatch64KPool = sync.Pool{
		New: func() any {
			return new([offCryptoBatchSize]byte)
		},
	}
	cryptoVerifyBufPool = sync.Pool{
		New: func() any {
			return new([32768]byte)
		},
	}
	cryptoBufWriterPool = sync.Pool{
		New: func() any {
			return bufio.NewWriterSize(io.Discard, offCryptoBufWriterSize)
		},
	}
)

// MS-OFFCRYPTO解密与容器探测预定义错误
var (
	// ErrEncrypted 表示文档已加密且未提供有效口令
	ErrEncrypted = errors.New("document is encrypted")
	// ErrInvalidPassword 表示提供的解密口令不正确
	ErrInvalidPassword = errors.New("invalid password")
	// ErrInvalidKey 表示提供的X.509解密私钥无法解密文档密钥
	ErrInvalidKey = errors.New("invalid decryption key")
	// ErrUnsupportedFormat 表示不支持的容器或加密版本与算法
	ErrUnsupportedFormat = errors.New("unsupported format")
	// ErrIntegrity 表示加密文档的数据完整性校验失败
	ErrIntegrity = errors.New("encrypted package integrity check failed")
	// ErrIRMProtected 表示文档受信息权限管理(IRM/DRM)加密保护
	ErrIRMProtected = errors.New("irm protected document")
)

// MS-OFFCRYPTO Agile固定派生块密钥
var (
	agileBlockKeyVHI     = [8]byte{0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79}
	agileBlockKeyVHV     = [8]byte{0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E}
	agileBlockKeyEKV     = [8]byte{0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6}
	agileBlockKeyHMACKey = [8]byte{0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6}
	agileBlockKeyHMACVal = [8]byte{0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33}
	rc2PiTable           = [256]byte{
		0xD9, 0x78, 0xF9, 0xC4, 0x19, 0xDD, 0xB5, 0xED, 0x28, 0xE9, 0xFD, 0x79, 0x4A, 0xA0, 0xD8, 0x9D,
		0xC6, 0x7E, 0x37, 0x83, 0x2B, 0x76, 0x53, 0x8E, 0x62, 0x4C, 0x64, 0x88, 0x44, 0x8B, 0xFB, 0xA2,
		0x17, 0x9A, 0x59, 0xF5, 0x87, 0xB3, 0x4F, 0x13, 0x61, 0x45, 0x6D, 0x8D, 0x09, 0x81, 0x7D, 0x32,
		0xBD, 0x8F, 0x40, 0xEB, 0x86, 0xB7, 0x7B, 0x0B, 0xF0, 0x95, 0x21, 0x22, 0x5C, 0x6B, 0x4E, 0x82,
		0x54, 0xD6, 0x65, 0x93, 0xCE, 0x60, 0xB2, 0x1C, 0x73, 0x56, 0xC0, 0x14, 0xA7, 0x8C, 0xF1, 0xDC,
		0x12, 0x75, 0xCA, 0x1F, 0x3B, 0xBE, 0xE4, 0xD1, 0x42, 0x3D, 0xD4, 0x30, 0xA3, 0x3C, 0xB6, 0x26,
		0x6F, 0xBF, 0x0E, 0xDA, 0x46, 0x69, 0x07, 0x57, 0x27, 0xF2, 0x1D, 0x9B, 0xBC, 0x94, 0x43, 0x03,
		0xF8, 0x11, 0xC7, 0xF6, 0x90, 0xEF, 0x3E, 0xE7, 0x06, 0xC3, 0xD5, 0x2F, 0xC8, 0x66, 0x1E, 0xD7,
		0x08, 0xE8, 0xEA, 0xDE, 0x80, 0x52, 0xEE, 0xF7, 0x84, 0xAA, 0x72, 0xAC, 0x35, 0x4D, 0x6A, 0x2A,
		0x96, 0x1A, 0xD2, 0x71, 0x5A, 0x15, 0x49, 0x74, 0x4B, 0x9F, 0xD0, 0x5E, 0x04, 0x18, 0xA4, 0xEC,
		0xC2, 0xE0, 0x41, 0x6E, 0x0F, 0x51, 0xCB, 0xCC, 0x24, 0x91, 0xAF, 0x50, 0xA1, 0xF4, 0x70, 0x39,
		0x99, 0x7C, 0x3A, 0x85, 0x23, 0xB8, 0xB4, 0x7A, 0xFC, 0x02, 0x36, 0x5B, 0x25, 0x55, 0x97, 0x31,
		0x2D, 0x5D, 0xFA, 0x98, 0xE3, 0x8A, 0x92, 0xAE, 0x05, 0xDF, 0x29, 0x10, 0x67, 0x6C, 0xBA, 0xC9,
		0xD3, 0x00, 0xE6, 0xCF, 0xE1, 0x9E, 0xA8, 0x2C, 0x63, 0x16, 0x01, 0x3F, 0x58, 0xE2, 0x89, 0xA9,
		0x0D, 0x38, 0x34, 0x1B, 0xAB, 0x33, 0xFF, 0xB0, 0xBB, 0x48, 0x0C, 0x5F, 0xB9, 0xB1, 0xCD, 0x2E,
		0xC5, 0xF3, 0xDB, 0x47, 0xE5, 0xA5, 0x9C, 0x77, 0x0A, 0xA6, 0x20, 0x68, 0xFE, 0x7F, 0xC1, 0xAD,
	}
)

// EncryptionOptions 配置OOXML文档MS-OFFCRYPTO加密写出参数
// Mode支持""/"agile"（默认，MS-OFFCRYPTO v4.4）与"standard"（MS-OFFCRYPTO v3.2/v4.2）
// Cipher支持""/"AES256"/"AES-256"（默认）、"AES192"/"AES-192"与"AES128"/"AES-128"
// Chaining用于Agile模式分组链接，支持""/"CBC"/"ChainingModeCBC"（默认）与"CFB"/"ChainingModeCFB"
// Hash支持Agile下的""/"SHA512"/"SHA-512"（默认）、"SHA384"/"SHA-384"、"SHA256"/"SHA-256"、"SHA1"/"SHA-1"，Standard模式仅支持""/"SHA1"/"SHA-1"
// Certificates用于Agile模式X.509 RSA证书密钥加密写出，支持纯证书加密、多接收方证书加密及口令与证书并存
// RSAOAEP为true时Agile X.509证书加密按RSA-OAEP写出，默认按RSA PKCS#1 v1.5写出
type EncryptionOptions struct {
	Password     []byte
	Certificates []*x509.Certificate
	SpinCount    int
	Mode         string
	Cipher       string
	Chaining     string
	Hash         string
	RSAOAEP      bool
}

// IRMInfo 描述受信息权限管理(IRM/DRM)保护文档的复合文件元数据
type IRMInfo struct {
	Protected      bool
	DataSpaceName  string
	TransformName  string
	PublishLicense string
	ContentID      string
	Owner          string
	ExternalFlag   bool
}

// irmProtectedError 包装ErrIRMProtected并携带解析出的IRM元数据
type irmProtectedError struct {
	info *IRMInfo
}

// cryptoStreamConfig 保存流式加密暂存目录、无盘开关、内存上限与诊断回调配置
type cryptoStreamConfig struct {
	tempDir          string
	disableTempFiles bool
	maxMemBytes      int64
	warning          WarningFunc
}

// ProtectionHash 表示ECMA-376文档、工作表或修改保护口令的哈希与兼容XOR摘要
type ProtectionHash struct {
	Algorithm string
	Salt      []byte
	Hash      []byte
	SpinCount int
	LegacyXOR uint16
}

// agileEncryptionXML 映射MS-OFFCRYPTO Agile Encryption根XML结构
type agileEncryptionXML struct {
	XMLName       xml.Name           `xml:"encryption"`
	KeyData       agileKeyDataXML    `xml:"keyData"`
	DataIntegrity *agileIntegrityXML `xml:"dataIntegrity"`
	KeyEncryptors []agileKeyEncXML   `xml:"keyEncryptors>keyEncryptor"`
}

// agileKeyDataXML 映射主密文包加密算法与盐值描述
type agileKeyDataXML struct {
	SaltSize        int    `xml:"saltSize,attr"`
	BlockSize       int    `xml:"blockSize,attr"`
	KeyBits         int    `xml:"keyBits,attr"`
	HashSize        int    `xml:"hashSize,attr"`
	CipherAlgorithm string `xml:"cipherAlgorithm,attr"`
	CipherChaining  string `xml:"cipherChaining,attr"`
	HashAlgorithm   string `xml:"hashAlgorithm,attr"`
	SaltValue       string `xml:"saltValue,attr"`
}

// agileIntegrityXML 映射EncryptedPackage完整性HMAC密文描述
type agileIntegrityXML struct {
	EncryptedHMACKey   string `xml:"encryptedHmacKey,attr"`
	EncryptedHMACValue string `xml:"encryptedHmacValue,attr"`
}

// agileKeyEncXML 映射单个密钥加密器外层节点
type agileKeyEncXML struct {
	URI          string                `xml:"uri,attr"`
	EncryptedKey *agileEncryptedKeyXML `xml:"encryptedKey"`
}

// agileEncryptedKeyXML 映射口令型或X.509证书型密钥加密器参数与密文
type agileEncryptedKeyXML struct {
	SpinCount                  int64   `xml:"spinCount,attr"`
	SaltSize                   int     `xml:"saltSize,attr"`
	BlockSize                  int     `xml:"blockSize,attr"`
	KeyBits                    int     `xml:"keyBits,attr"`
	HashSize                   int     `xml:"hashSize,attr"`
	CipherAlgorithm            string  `xml:"cipherAlgorithm,attr"`
	CipherChaining             string  `xml:"cipherChaining,attr"`
	HashAlgorithm              string  `xml:"hashAlgorithm,attr"`
	SaltValue                  string  `xml:"saltValue,attr"`
	EncryptedVerifierHashInput string  `xml:"encryptedVerifierHashInput,attr"`
	EncryptedVerifierHashValue string  `xml:"encryptedVerifierHashValue,attr"`
	EncryptedKeyValue          string  `xml:"encryptedKeyValue,attr"`
	X509Certificate            *string `xml:"X509Certificate,attr"`
	CertVerifier               *string `xml:"certVerifier,attr"`
}

// segmentCacheSlot 保存单个解密分段缓存槽
type segmentCacheSlot struct {
	segIdx uint32
	valid  bool
	tick   uint64
	data   []byte
	raw    *[offCryptoSegmentSize]byte
}

// decryptSegmentReaderAt 实现4KB分块按需随机解密io.ReaderAt与高并发细粒度LRU块缓存
type decryptSegmentReaderAt struct {
	pkg       io.ReaderAt
	pkgSize   int64
	plainSize int64
	block     cipher.Block
	blockSize int
	agile     bool
	chaining  string
	hashNew   func() hash.Hash
	hashPool  sync.Pool
	salt      []byte
	mu        sync.Mutex
	tick      uint64
	cache     [offCryptoCacheSlots]segmentCacheSlot
	closed    bool
}

// decryptRC4ReaderAt 实现RC4 CryptoAPI(512B)与Binary RC4(1024B)按块随机解密io.ReaderAt
type decryptRC4ReaderAt struct {
	pkg       io.ReaderAt
	pkgSize   int64
	plainSize int64
	blockSize int
	baseKey   []byte
	keyBits   int
	binaryRC4 bool
	mu        sync.Mutex
	tick      uint64
	cache     [offCryptoCacheSlots]segmentCacheSlot
	closed    bool
}

// rc4Cipher 保存纯Go栈友好RC4流密码状态表
type rc4Cipher struct {
	s    [256]byte
	i, j byte
}

// rc2Cipher 保存纯Go RFC 2268 RC2分组密码64字扩展密钥表
type rc2Cipher struct {
	xkey [64]uint16
}

// standardEncryptStreamReader 以固定4KB缓冲零临时文件流式输出Standard AES-ECB EncryptedPackage
type standardEncryptStreamReader struct {
	ctx       context.Context
	plain     io.Reader
	plainSize int64
	totalSize int64
	block     cipher.Block
	pos       int64
	plainRead int64
	bufStart  int64
	bufLen    int
	buf       [offCryptoSegmentSize]byte
}

// cryptoCtxWriter 封装io.Writer在每次写入前检查上下文取消状态
type cryptoCtxWriter struct {
	ctx context.Context
	w   io.Writer
}

// sealedSecretBufs 保存与外层句柄分离的随机掩码及异或密文切片供GC清理安全擦除
type sealedSecretBufs struct {
	masked []byte
	mask   []byte
}

// sealedSecret 以一次性随机掩码保护内存中的口令字节并在GC回收时自动清零
type sealedSecret struct {
	mu   sync.Mutex
	bufs sealedSecretBufs
}

// parsedAgilePasswordEncryptor 保存已通过结构与算法校验的Agile口令型keyEncryptor参数
type parsedAgilePasswordEncryptor struct {
	cipherAlg string
	chaining  string
	keyBits   int
	blockSize int
	saltSize  int
	spinCount int
	hashNew   func() hash.Hash
	hashSize  int
	salt      []byte
	encVHI    []byte
	encVHV    []byte
	encEKV    []byte
}

// parsedAgileEncryptionDoc 保存已通过主参数校验与加密器容错筛选的Agile加密描述结构
type parsedAgileEncryptionDoc struct {
	doc                  agileEncryptionXML
	cipherAlg            string
	chaining             string
	hashAlg              string
	kdHashNew            func() hash.Hash
	kdHashSize           int
	kdSalt               []byte
	kdKeyLen             int
	pwEncryptors         []parsedAgilePasswordEncryptor
	certEncryptors       []*agileEncryptedKeyXML
	hasCertEncryptorDecl bool
	spinCountExceeded    int64
	maxSpinCount         int64
}

// newSealedSecret 构造不留存明文的随机掩码口令容器并在回收时自动擦除底层缓冲
// 入参: raw 原始敏感字节切片（绝不修改调用方切片）
// 返回: *sealedSecret 掩码保护的敏感字节容器
func newSealedSecret(raw []byte) *sealedSecret {
	if len(raw) == 0 {
		return &sealedSecret{}
	}
	mask := make([]byte, len(raw))
	masked := make([]byte, len(raw))
	if _, err := rand.Read(mask); err != nil {
		h := sha256.Sum256(raw)
		for i := range mask {
			mask[i] = h[i%len(h)] ^ byte(i*31+17)
		}
		clear(h[:])
	}
	for i, b := range raw {
		masked[i] = b ^ mask[i]
	}
	bufs := sealedSecretBufs{masked: masked, mask: mask}
	s := &sealedSecret{bufs: bufs}
	runtime.AddCleanup(s, func(b sealedSecretBufs) {
		clear(b.masked)
		clear(b.mask)
	}, bufs)
	return s
}

// DetectEncryption 探测输入流是否经MS-OFFCRYPTO加密并在加密时返回完整加密方式元数据（未加密返回nil,nil，IRM返回ErrIRMProtected）
// 入参: r 随机读取器, size 输入字节总长度, limits 可选容器安全限额配置
// 返回: *EncryptionInfo 加密元数据（未加密时为nil）, error 探测、IRM或不支持加密格式错误
func DetectEncryption(r io.ReaderAt, size int64, limits ...ContainerLimits) (*EncryptionInfo, error) {
	return DetectEncryptionContext(context.Background(), r, size, limits...)
}

// DetectEncryptionContext 携带上下文探测输入流是否经MS-OFFCRYPTO加密并返回口令/证书加密元数据
// 入参: ctx 取消上下文, r 随机读取器, size 输入字节总长度, limits 可选容器安全限额配置
// 返回: *EncryptionInfo 加密元数据（未加密时为nil）, error 探测、IRM、取消或参数错误
func DetectEncryptionContext(ctx context.Context, r io.ReaderAt, size int64, limits ...ContainerLimits) (*EncryptionInfo, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if r == nil {
		return nil, ErrNilArgument
	}
	if size < 0 {
		return nil, ErrInvalidArgument
	}
	if size < 512 {
		return nil, nil
	}
	var lim ContainerLimits
	if len(limits) > 0 {
		lim = limits[0]
	}
	var sig [8]byte
	if n, err := r.ReadAt(sig[:], 0); err != nil && !(errors.Is(err, io.EOF) && n == len(sig)) {
		return nil, err
	} else if n < len(sig) {
		return nil, io.ErrUnexpectedEOF
	}
	if !isCFBHeader(sig[:]) {
		return nil, nil
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	cfb, err := openCFBContextWithLimits(ctx, r, size, lim)
	if err != nil {
		if errors.Is(err, ErrLimitExceeded) || errors.Is(err, context.Canceled) || errors.Is(err, context.DeadlineExceeded) {
			return nil, err
		}
		return nil, fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	if maxEntries := resolveCFBMaxEntries(lim); maxEntries > 0 && len(cfb.byName) > maxEntries {
		return nil, fmt.Errorf("%w: cfb stream count %d exceeds limit %d", ErrLimitExceeded, len(cfb.byName), maxEntries)
	}
	irmMaxScan := int64(0)
	if lim.MaxPartBytes < 0 {
		irmMaxScan = -1
	} else if lim.MaxPartBytes > 0 {
		irmMaxScan = lim.MaxPartBytes
	}
	if irmInfo, isIRM, ierr := detectIRMCFBContext(ctx, cfb, irmMaxScan); ierr != nil {
		return nil, ierr
	} else if isIRM {
		return nil, &irmProtectedError{info: irmInfo}
	}
	if _, hasInfo := cfb.lookupStream("EncryptionInfo"); !hasInfo {
		return nil, nil
	}
	if _, hasPkg := cfb.lookupStream("EncryptedPackage"); !hasPkg {
		return nil, nil
	}
	encInfoLimit := resolveSubPartLimit(lim.MaxPartBytes, offCryptoMaxEncInfoSize)
	if lim.MaxPartBytes == 0 && lim.MaxTotalBytes < 0 {
		encInfoLimit = 0
	}
	if encInfoLimit <= 0 {
		encInfoLimit = math.MaxInt64
	}
	encInfo, err := cfb.readStreamLimited("EncryptionInfo", encInfoLimit)
	if err != nil {
		if errors.Is(err, ErrLimitExceeded) {
			return nil, err
		}
		return nil, fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	return parseEncryptionInfoStreamWithLimits(encInfo, lim)
}

// DetectEncryptionBytes 探测字节切片是否经MS-OFFCRYPTO加密并返回加密元数据（未加密返回nil,nil，IRM返回ErrIRMProtected）
// 入参: data 文档原始字节切片, limits 可选容器安全限额配置
// 返回: *EncryptionInfo 加密元数据（未加密时为nil）, error 探测、IRM或不支持加密格式错误
func DetectEncryptionBytes(data []byte, limits ...ContainerLimits) (*EncryptionInfo, error) {
	return DetectEncryptionBytesContext(context.Background(), data, limits...)
}

// DetectEncryptionBytesContext 携带上下文探测字节切片是否经MS-OFFCRYPTO加密并返回加密元数据
// 入参: ctx 取消上下文, data 文档原始字节切片, limits 可选容器安全限额配置
// 返回: *EncryptionInfo 加密元数据（未加密时为nil）, error 探测、IRM、取消或参数错误
func DetectEncryptionBytesContext(ctx context.Context, data []byte, limits ...ContainerLimits) (*EncryptionInfo, error) {
	return DetectEncryptionContext(ctx, bytes.NewReader(data), int64(len(data)), limits...)
}

// readAtExact 从随机读取器精确读取填满buf并容忍读满末尾时同时返回io.EOF
// 入参: r 随机读取器, buf 目标接收缓冲, off 读取起始偏移
// 返回: error 读取或提前截断错误
func readAtExact(r io.ReaderAt, buf []byte, off int64) error {
	n, err := r.ReadAt(buf, off)
	if err != nil && !(errors.Is(err, io.EOF) && n == len(buf)) {
		return err
	}
	if n < len(buf) {
		return io.ErrUnexpectedEOF
	}
	return nil
}

// resolveCryptoMaxSpinCount 按容器限额计算MS-OFFCRYPTO与保护哈希允许的最大迭代轮数（0表示放开至uint32上限）
// 入参: limits 容器安全限额配置
// 返回: int64 最大允许spinCount，0表示不限
func resolveCryptoMaxSpinCount(limits ContainerLimits) int64 {
	if limits.MaxDepth < 0 || limits.MaxPartBytes < 0 || limits.MaxTotalBytes < 0 {
		return 0
	}
	return offCryptoMaxSpinCount
}

// parseAgileEncryptionDocWithLimits 按容器限额统一解析并筛选Agile加密描述中的全部有效口令加密器与证书加密器
// 入参: xmlRaw EncryptionInfo流中偏移8字节起的XML原始字节切片, limits 容器安全限额配置
// 返回: *parsedAgileEncryptionDoc 规范化后的Agile加密文档结构, error 不支持的加密算法或超限错误
func parseAgileEncryptionDocWithLimits(xmlRaw []byte, limits ContainerLimits) (*parsedAgileEncryptionDoc, error) {
	trimmed := bytes.TrimRight(xmlRaw, "\x00")
	var doc agileEncryptionXML
	if err := xml.Unmarshal(trimmed, &doc); err != nil {
		return nil, ErrUnsupportedFormat
	}
	kdHashNew, kdHashSize, err := offCryptoHashFunc(doc.KeyData.HashAlgorithm)
	if err != nil {
		return nil, err
	}
	chaining := strings.TrimSpace(doc.KeyData.CipherChaining)
	cipherAlg := strings.TrimSpace(doc.KeyData.CipherAlgorithm)
	hashAlg := strings.TrimSpace(doc.KeyData.HashAlgorithm)
	doc.KeyData.CipherChaining = chaining
	doc.KeyData.CipherAlgorithm = cipherAlg
	doc.KeyData.HashAlgorithm = hashAlg
	if !isSupportedAgileCipher(cipherAlg, chaining, doc.KeyData.KeyBits, doc.KeyData.BlockSize) {
		return nil, ErrUnsupportedFormat
	}
	kdSalt, err := decodeBase64Flexible(doc.KeyData.SaltValue)
	if err != nil || len(kdSalt) == 0 {
		return nil, ErrUnsupportedFormat
	}
	kdKeyLen := agileCipherKeyLen(cipherAlg, doc.KeyData.KeyBits)
	maxSpin := resolveCryptoMaxSpinCount(limits)
	var pwEncryptors []parsedAgilePasswordEncryptor
	var certEncryptors []*agileEncryptedKeyXML
	hasCertEncryptorDecl := false
	var spinExceeded int64
	for i := range doc.KeyEncryptors {
		ke := doc.KeyEncryptors[i].EncryptedKey
		if ke == nil {
			continue
		}
		if doc.KeyEncryptors[i].URI == offCryptoPasswordURI {
			if ke.SpinCount < 0 || ke.SpinCount > math.MaxUint32 {
				continue
			}
			if maxSpin > 0 && ke.SpinCount > maxSpin {
				if spinExceeded == 0 {
					spinExceeded = ke.SpinCount
				}
				continue
			}
			keHashNew, keHashSize, herr := offCryptoHashFunc(ke.HashAlgorithm)
			if herr != nil {
				continue
			}
			keChaining := strings.TrimSpace(ke.CipherChaining)
			keCipherAlg := strings.TrimSpace(ke.CipherAlgorithm)
			if !isSupportedAgileCipher(keCipherAlg, keChaining, ke.KeyBits, ke.BlockSize) {
				continue
			}
			keSalt, serr := decodeBase64Flexible(ke.SaltValue)
			if serr != nil || len(keSalt) == 0 {
				continue
			}
			encVHI, err1 := decodeBase64Flexible(ke.EncryptedVerifierHashInput)
			encVHV, err2 := decodeBase64Flexible(ke.EncryptedVerifierHashValue)
			encEKV, err3 := decodeBase64Flexible(ke.EncryptedKeyValue)
			bs := ke.BlockSize
			if err1 != nil || err2 != nil || err3 != nil || len(encVHI) == 0 || len(encVHV) == 0 || len(encEKV) == 0 || len(encVHI)%bs != 0 || len(encVHV)%bs != 0 || len(encEKV)%bs != 0 || len(encVHV) < keHashSize || len(encEKV) < kdKeyLen {
				continue
			}
			pwEncryptors = append(pwEncryptors, parsedAgilePasswordEncryptor{
				cipherAlg: keCipherAlg,
				chaining:  keChaining,
				keyBits:   ke.KeyBits,
				blockSize: bs,
				saltSize:  ke.SaltSize,
				spinCount: int(ke.SpinCount),
				hashNew:   keHashNew,
				hashSize:  keHashSize,
				salt:      keSalt,
				encVHI:    encVHI,
				encVHV:    encVHV,
				encEKV:    encEKV,
			})
		} else if doc.KeyEncryptors[i].URI == offCryptoCertURI {
			hasCertEncryptorDecl = true
			encKeyBytes, kerr := decodeBase64Flexible(ke.EncryptedKeyValue)
			if kerr != nil || len(encKeyBytes) == 0 {
				continue
			}
			hasCertDER := false
			if ke.X509Certificate != nil && strings.TrimSpace(*ke.X509Certificate) != "" {
				certDER, cerr := decodeBase64Flexible(*ke.X509Certificate)
				if cerr != nil || len(certDER) == 0 {
					continue
				}
				hasCertDER = true
			}
			if ke.CertVerifier != nil && strings.TrimSpace(*ke.CertVerifier) != "" {
				cv, verr := decodeBase64Flexible(*ke.CertVerifier)
				if verr != nil || len(cv) == 0 || !hasCertDER {
					continue
				}
			}
			certEncryptors = append(certEncryptors, ke)
		}
	}
	return &parsedAgileEncryptionDoc{
		doc:                  doc,
		cipherAlg:            cipherAlg,
		chaining:             chaining,
		hashAlg:              hashAlg,
		kdHashNew:            kdHashNew,
		kdHashSize:           kdHashSize,
		kdSalt:               kdSalt,
		kdKeyLen:             kdKeyLen,
		pwEncryptors:         pwEncryptors,
		certEncryptors:       certEncryptors,
		hasCertEncryptorDecl: hasCertEncryptorDecl,
		spinCountExceeded:    spinExceeded,
		maxSpinCount:         maxSpin,
	}, nil
}

// parseEncryptionInfoStreamWithLimits 携带容器限额解析MS-OFFCRYPTO EncryptionInfo流元数据而不执行解密
// 入参: encInfo EncryptionInfo流原始字节, limits 容器安全限额配置
// 返回: *EncryptionInfo 解析出的完整加密元数据, error 不支持的加密版本、超限或结构错误
func parseEncryptionInfoStreamWithLimits(encInfo []byte, limits ContainerLimits) (*EncryptionInfo, error) {
	if len(encInfo) < 8 {
		return nil, ErrUnsupportedFormat
	}
	major := binary.LittleEndian.Uint16(encInfo[0:2])
	minor := binary.LittleEndian.Uint16(encInfo[2:4])
	switch {
	case major == 4 && minor == 4:
		parsed, err := parseAgileEncryptionDocWithLimits(encInfo[8:], limits)
		if err != nil {
			return nil, err
		}
		if len(parsed.pwEncryptors) == 0 && len(parsed.certEncryptors) == 0 {
			if parsed.spinCountExceeded > 0 {
				return nil, fmt.Errorf("%w: agile encryption spinCount %d exceeds limit %d", ErrLimitExceeded, parsed.spinCountExceeded, parsed.maxSpinCount)
			}
			return nil, ErrUnsupportedFormat
		}
		spinCount := 0
		if len(parsed.pwEncryptors) > 0 {
			spinCount = parsed.pwEncryptors[0].spinCount
		}
		return &EncryptionInfo{
			Mode:                 "agile",
			Cipher:               parsed.cipherAlg,
			Chaining:             parsed.chaining,
			Hash:                 parsed.hashAlg,
			KeyBits:              parsed.doc.KeyData.KeyBits,
			SpinCount:            spinCount,
			PasswordProtected:    len(parsed.pwEncryptors) > 0,
			CertificateProtected: len(parsed.certEncryptors) > 0,
		}, nil
	case (major == 2 || major == 3 || major == 4) && minor == 2:
		if len(encInfo) < 12 {
			return nil, ErrUnsupportedFormat
		}
		flags := binary.LittleEndian.Uint32(encInfo[4:8])
		if flags&offCryptoFlagExternal != 0 {
			return nil, ErrUnsupportedFormat
		}
		hdrSize := uint64(binary.LittleEndian.Uint32(encInfo[8:12]))
		verOff64 := 12 + hdrSize
		if hdrSize < 32 || verOff64 > uint64(len(encInfo)) {
			return nil, ErrUnsupportedFormat
		}
		hdr := encInfo[12:int(verOff64)]
		algID := binary.LittleEndian.Uint32(hdr[8:12])
		algHash := binary.LittleEndian.Uint32(hdr[12:16])
		keyBits := int(binary.LittleEndian.Uint32(hdr[16:20]))
		if algHash != 0 && algHash != offCryptoHashSHA1 {
			return nil, ErrUnsupportedFormat
		}
		if algID == offCryptoAlgRC4 || (algID == 0 && flags&offCryptoFlagAES == 0 && flags&offCryptoFlagCryptoAPI != 0) {
			if verOff64+60 > uint64(len(encInfo)) {
				return nil, ErrUnsupportedFormat
			}
			ver := encInfo[int(verOff64):]
			if binary.LittleEndian.Uint32(ver[0:4]) != 16 || binary.LittleEndian.Uint32(ver[36:40]) != 20 {
				return nil, ErrUnsupportedFormat
			}
			if keyBits == 0 {
				keyBits = 40
			}
			if keyBits < 40 || keyBits > 128 || keyBits%8 != 0 {
				return nil, ErrUnsupportedFormat
			}
			return &EncryptionInfo{
				Mode:                 "rc4CryptoAPI",
				Cipher:               "RC4",
				Hash:                 "SHA1",
				KeyBits:              keyBits,
				SpinCount:            offCryptoStdSpinCount,
				PasswordProtected:    true,
				CertificateProtected: false,
			}, nil
		}
		if verOff64+72 > uint64(len(encInfo)) {
			return nil, ErrUnsupportedFormat
		}
		ver := encInfo[int(verOff64):]
		if binary.LittleEndian.Uint32(ver[0:4]) != 16 || binary.LittleEndian.Uint32(ver[36:40]) != 20 {
			return nil, ErrUnsupportedFormat
		}
		if keyBits == 0 {
			switch algID {
			case offCryptoAlgAES192:
				keyBits = 192
			case offCryptoAlgAES256:
				keyBits = 256
			default:
				keyBits = 128
			}
		}
		if algID != 0 && algID != offCryptoAlgAES128 && algID != offCryptoAlgAES192 && algID != offCryptoAlgAES256 {
			return nil, ErrUnsupportedFormat
		}
		if keyBits != 128 && keyBits != 192 && keyBits != 256 {
			return nil, ErrUnsupportedFormat
		}
		return &EncryptionInfo{
			Mode:                 "standard",
			Cipher:               "AES",
			Chaining:             "ECB",
			Hash:                 "SHA1",
			KeyBits:              keyBits,
			SpinCount:            offCryptoStdSpinCount,
			PasswordProtected:    true,
			CertificateProtected: false,
		}, nil
	case major == 1 && minor == 1:
		if len(encInfo) < 52 {
			return nil, ErrUnsupportedFormat
		}
		return &EncryptionInfo{
			Mode:                 "binaryRC4",
			Cipher:               "RC4",
			Hash:                 "MD5",
			KeyBits:              40,
			PasswordProtected:    true,
			CertificateProtected: false,
		}, nil
	default:
		return nil, ErrUnsupportedFormat
	}
}

// validateEncryptionCredentials 校验MS-OFFCRYPTO加密写出配置至少包含非空口令或X.509证书
// 入参: opts 加密写出参数配置
// 返回: error 空凭据时返回包装ErrInvalidArgument的错误
func validateEncryptionCredentials(opts EncryptionOptions) error {
	if len(opts.Password) == 0 && len(opts.Certificates) == 0 {
		return fmt.Errorf("%w: empty encryption credentials", ErrInvalidArgument)
	}
	return nil
}

// resolveCFBMaxEntries 计算MS-CFB复合文档解析阶段生效的目录条目数上限
// 入参: limits 容器安全限额配置
// 返回: int 最大允许流条目数，0表示不限
func resolveCFBMaxEntries(limits ContainerLimits) int {
	if limits.MaxEntries < 0 {
		return 0
	}
	if limits.MaxEntries > 0 {
		return limits.MaxEntries
	}
	return opcMaxEntries
}

// isOPCStreamLargePart 判断指定OPC部件是否属于采用流式上限MaxStreamPartBytes校验的大工作表或共享字符串部件
// 入参: name 规范化部件路径
// 返回: bool 是否应采用流式单部件上限校验
func isOPCStreamLargePart(name string) bool {
	low := strings.ToLower(name)
	return (strings.HasPrefix(low, "xl/worksheets/") && strings.HasSuffix(low, ".xml")) || low == "xl/sharedstrings.xml"
}

// validateOPCStreamLimits 校验解密后或透传输出流的显式字节上限及ZIP/OPC容器限额（大工作表遵循MaxStreamPartBytes且统计全量含重复条目）
// 入参: ra 目标数据随机读取器, size 数据总字节数, limits 容器安全限额配置
// 返回: error 超出限额或ZIP结构非法错误
func validateOPCStreamLimits(ra io.ReaderAt, size int64, limits ContainerLimits) error {
	if limits.MaxReaderTotalBytes > 0 && size > limits.MaxReaderTotalBytes {
		return fmt.Errorf("%w: stream size %d exceeds reader limit %d", ErrLimitExceeded, size, limits.MaxReaderTotalBytes)
	}
	if limits.MaxTotalBytes > 0 && size > limits.MaxTotalBytes {
		return fmt.Errorf("%w: stream size %d exceeds total limit %d", ErrLimitExceeded, size, limits.MaxTotalBytes)
	}
	hasOPCLimits := limits.MaxEntries > 0 || limits.MaxPartBytes > 0 || limits.MaxTotalBytes > 0 || limits.MaxStreamPartBytes > 0 || limits.MaxRelsBytes > 0
	if !hasOPCLimits || ra == nil || size < 4 {
		return nil
	}
	var magic [4]byte
	if err := readAtExact(ra, magic[:], 0); err != nil {
		return nil
	}
	if !(magic[0] == 'P' && magic[1] == 'K' && ((magic[2] == 0x03 && magic[3] == 0x04) || (magic[2] == 0x05 && magic[3] == 0x06))) {
		return nil
	}
	effLimits := limits
	if effLimits.MaxEntries == 0 {
		effLimits.MaxEntries = -1
	}
	if effLimits.MaxPartBytes == 0 {
		effLimits.MaxPartBytes = -1
	}
	if effLimits.MaxTotalBytes == 0 {
		effLimits.MaxTotalBytes = -1
	}
	if effLimits.MaxStreamPartBytes == 0 {
		effLimits.MaxStreamPartBytes = -1
	}
	if effLimits.MaxRelsBytes == 0 {
		effLimits.MaxRelsBytes = -1
	}
	pkg, err := openOPCWithLimits(ra, size, effLimits)
	if err != nil {
		if errors.Is(err, ErrLimitExceeded) || errors.Is(err, ErrUnsupportedFormat) {
			return err
		}
		return nil
	}
	var sumTotal uint64
	var sumRels uint64
	checkEntry := func(name string, uSize uint64) error {
		if isOPCStreamLargePart(name) {
			if limits.MaxStreamPartBytes > 0 && uSize > uint64(limits.MaxStreamPartBytes) {
				return fmt.Errorf("%w: opc stream part %q size %d exceeds limit %d", ErrLimitExceeded, name, uSize, limits.MaxStreamPartBytes)
			}
		} else {
			if limits.MaxPartBytes > 0 && uSize > uint64(limits.MaxPartBytes) {
				return fmt.Errorf("%w: opc part %q size %d exceeds limit %d", ErrLimitExceeded, name, uSize, limits.MaxPartBytes)
			}
			if limits.MaxStreamPartBytes > 0 && uSize > uint64(limits.MaxStreamPartBytes) {
				return fmt.Errorf("%w: opc stream part %q size %d exceeds limit %d", ErrLimitExceeded, name, uSize, limits.MaxStreamPartBytes)
			}
		}
		if limits.MaxTotalBytes > 0 {
			if uSize > math.MaxUint64-sumTotal || sumTotal+uSize > uint64(limits.MaxTotalBytes) {
				return fmt.Errorf("%w: opc total decompressed size exceeds limit %d", ErrLimitExceeded, limits.MaxTotalBytes)
			}
			sumTotal += uSize
		}
		if limits.MaxRelsBytes > 0 && strings.HasSuffix(strings.ToLower(name), ".rels") {
			if uSize > math.MaxUint64-sumRels || sumRels+uSize > uint64(limits.MaxRelsBytes) {
				return fmt.Errorf("%w: opc rels decompressed size exceeds limit %d", ErrLimitExceeded, limits.MaxRelsBytes)
			}
			sumRels += uSize
		}
		return nil
	}
	entryCount := 0
	if pkg.fastZip != nil && pkg.files == nil {
		for i := range pkg.fastZip.entries {
			if pkg.fastZip.entries[i].isDir {
				continue
			}
			entryCount++
			if limits.MaxEntries > 0 && entryCount > limits.MaxEntries {
				return fmt.Errorf("%w: opc entry count %d exceeds limit %d", ErrLimitExceeded, entryCount, limits.MaxEntries)
			}
			if err := checkEntry(pkg.fastZip.key(i), pkg.fastZip.entries[i].uncompSize); err != nil {
				return err
			}
		}
		return nil
	}
	for name, f := range pkg.files {
		if f == nil {
			continue
		}
		entryCount++
		if limits.MaxEntries > 0 && entryCount > limits.MaxEntries {
			return fmt.Errorf("%w: opc entry count %d exceeds limit %d", ErrLimitExceeded, entryCount, limits.MaxEntries)
		}
		if err := checkEntry(name, f.UncompressedSize64); err != nil {
			return err
		}
	}
	return nil
}

// EncryptStream 直接对明文OOXML流执行无DOM往返的MS-OFFCRYPTO流式加密（支持口令与X.509证书）
// 入参: dst 加密结果输出流, src 明文输入流, size 明文字节总长度, opts 加密参数配置
// 返回: error 参数、加密或写出错误
func EncryptStream(dst io.Writer, src io.Reader, size int64, opts EncryptionOptions) error {
	return EncryptStreamContext(context.Background(), dst, src, size, opts)
}

// EncryptStreamContext 携带上下文直接对明文OOXML流执行无DOM往返的MS-OFFCRYPTO流式加密（支持口令与X.509证书）
// 入参: ctx 取消上下文, dst 加密结果输出流, src 明文输入流, size 明文字节总长度, opts 加密参数配置
// 返回: error 参数、加密、写出或取消错误
func EncryptStreamContext(ctx context.Context, dst io.Writer, src io.Reader, size int64, opts EncryptionOptions) error {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if dst == nil || src == nil {
		return ErrNilArgument
	}
	if size < 0 || size > math.MaxInt64-16 {
		return fmt.Errorf("%w: invalid stream size %d", ErrInvalidArgument, size)
	}
	if err := validateEncryptionCredentials(opts); err != nil {
		return err
	}
	clonedOpts := opts
	clonedOpts.Password = bytes.Clone(opts.Password)
	defer clear(clonedOpts.Password)
	if len(opts.Certificates) > 0 {
		clonedOpts.Certificates = append([]*x509.Certificate(nil), opts.Certificates...)
	}
	return encryptOOXMLStreamWithConfig(ctx, dst, src, size, clonedOpts, cryptoStreamConfig{maxMemBytes: streamMaxMemBytes})
}

// EncryptBytes 直接对明文OOXML字节切片执行MS-OFFCRYPTO加密并返回密文字节切片
// 入参: data 明文OOXML字节切片, opts 加密参数配置
// 返回: []byte 加密后的复合文档字节切片, error 参数或加密错误
func EncryptBytes(data []byte, opts EncryptionOptions) ([]byte, error) {
	return EncryptBytesContext(context.Background(), data, opts)
}

// EncryptBytesContext 携带上下文直接对明文OOXML字节切片执行MS-OFFCRYPTO加密并返回密文字节切片
// 入参: ctx 取消上下文, data 明文OOXML字节切片, opts 加密参数配置
// 返回: []byte 加密后的复合文档字节切片, error 参数、加密或取消错误
func EncryptBytesContext(ctx context.Context, data []byte, opts EncryptionOptions) ([]byte, error) {
	var out bytes.Buffer
	if err := EncryptStreamContext(ctx, &out, bytes.NewReader(data), int64(len(data)), opts); err != nil {
		return nil, err
	}
	return out.Bytes(), nil
}

// DecryptStream 直接对密文或明文OOXML流执行无DOM往返流式解密（未加密时原样透传并返回nil元数据）
// 入参: dst 解密明文输出流, src 源文档随机读取器, size 源文档字节总长度, opts 可选解密配置项
// 返回: *EncryptionInfo 已解密文档的加密元数据（未加密为nil）, error 参数、解密、限额、校验或IRM错误
func DecryptStream(dst io.Writer, src io.ReaderAt, size int64, opts ...ReaderOption) (*EncryptionInfo, error) {
	return DecryptStreamContext(context.Background(), dst, src, size, opts...)
}

// DecryptStreamContext 携带上下文直接对密文或明文OOXML流执行无DOM往返流式解密（未加密时原样透传并返回nil元数据）
// 入参: ctx 取消上下文, dst 解密明文输出流, src 源文档随机读取器, size 源文档字节总长度, opts 可选解密配置项
// 返回: *EncryptionInfo 已解密文档的加密元数据（未加密为nil）, error 参数、解密、限额、校验、IRM或取消错误
func DecryptStreamContext(ctx context.Context, dst io.Writer, src io.ReaderAt, size int64, opts ...ReaderOption) (*EncryptionInfo, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if dst == nil || src == nil {
		return nil, ErrNilArgument
	}
	if size <= 0 {
		return nil, ErrInvalidArgument
	}
	cfg := applyReaderOptions(opts)
	defer func() {
		clear(cfg.password)
		cfg.password = nil
	}()
	if cfg.limits.MaxReaderTotalBytes > 0 && size > cfg.limits.MaxReaderTotalBytes {
		return nil, fmt.Errorf("%w: decrypt input size %d exceeds limit %d", ErrLimitExceeded, size, cfg.limits.MaxReaderTotalBytes)
	}
	enc, err := isEncryptedCFBContextWithLimits(ctx, src, size, cfg.limits)
	if err != nil {
		if errors.Is(err, ErrIRMProtected) || errors.Is(err, ErrLimitExceeded) || errors.Is(err, context.Canceled) || errors.Is(err, context.DeadlineExceeded) {
			return nil, err
		}
		return nil, ErrUnsupportedFormat
	}
	copyRange := func(ra io.ReaderAt, total int64) error {
		buf := make([]byte, offCryptoStreamMemLimit)
		defer clear(buf)
		for off := int64(0); off < total; {
			if cerr := ctx.Err(); cerr != nil {
				return cerr
			}
			want := len(buf)
			if int64(want) > total-off {
				want = int(total - off)
			}
			n, rerr := ra.ReadAt(buf[:want], off)
			if n > 0 {
				if _, werr := dst.Write(buf[:n]); werr != nil {
					return werr
				}
				off += int64(n)
			}
			if rerr != nil {
				if errors.Is(rerr, io.EOF) && off == total {
					break
				}
				return rerr
			}
		}
		return nil
	}
	if !enc {
		if err := validateOPCStreamLimits(src, size, cfg.limits); err != nil {
			return nil, err
		}
		if err := copyRange(src, size); err != nil {
			return nil, err
		}
		return nil, nil
	}
	decRA, plainSize, info, derr := decryptOOXMLWithKeyContextWithLimits(ctx, src, size, cfg.password, cfg.decryptionKey, cfg.skipIntegrity, cfg.limits)
	clear(cfg.password)
	cfg.password = nil
	if derr != nil {
		return nil, derr
	}
	if c, ok := decRA.(io.Closer); ok {
		defer c.Close()
	}
	if err := validateOPCStreamLimits(decRA, plainSize, cfg.limits); err != nil {
		return nil, err
	}
	if err := copyRange(decRA, plainSize); err != nil {
		return nil, err
	}
	if info == nil {
		return nil, nil
	}
	cp := *info
	return &cp, nil
}

// DecryptBytes 直接对密文或明文OOXML字节切片执行解密并返回明文字节切片与加密元数据（未加密原样返回副本且元数据为nil）
// 入参: data 源文档字节切片, opts 可选解密配置项
// 返回: []byte 解密后的明文字节切片, *EncryptionInfo 已解密文档加密元数据（未加密为nil）, error 解密、限额、校验或IRM错误
func DecryptBytes(data []byte, opts ...ReaderOption) ([]byte, *EncryptionInfo, error) {
	return DecryptBytesContext(context.Background(), data, opts...)
}

// DecryptBytesContext 携带上下文直接对密文或明文OOXML字节切片执行解密并返回明文字节切片与加密元数据
// 入参: ctx 取消上下文, data 源文档字节切片, opts 可选解密配置项
// 返回: []byte 解密后的明文字节切片, *EncryptionInfo 已解密文档加密元数据（未加密为nil）, error 解密、限额、校验、IRM或取消错误
func DecryptBytesContext(ctx context.Context, data []byte, opts ...ReaderOption) ([]byte, *EncryptionInfo, error) {
	var out bytes.Buffer
	info, err := DecryptStreamContext(ctx, &out, bytes.NewReader(data), int64(len(data)), opts...)
	if err != nil {
		return nil, nil, err
	}
	return out.Bytes(), info, nil
}

// DetectIRM 探测输入流是否为受信息权限管理(IRM/DRM)保护的MS-CFB文档并提取元数据
// 入参: r 随机读取器, size 输入字节总长度, limits 可选容器安全限额配置
// 返回: *IRMInfo IRM元数据（非IRM文档返回nil）, error 读取、参数、限额或解析错误
func DetectIRM(r io.ReaderAt, size int64, limits ...ContainerLimits) (*IRMInfo, error) {
	return DetectIRMContext(context.Background(), r, size, limits...)
}

// DetectIRMContext 携带上下文探测输入流是否为受信息权限管理(IRM/DRM)保护的MS-CFB文档并提取元数据
// 入参: ctx 取消上下文, r 随机读取器, size 输入字节总长度, limits 可选容器安全限额配置
// 返回: *IRMInfo IRM元数据（非IRM文档返回nil）, error 读取、参数、限额、取消或解析错误
func DetectIRMContext(ctx context.Context, r io.ReaderAt, size int64, limits ...ContainerLimits) (*IRMInfo, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if r == nil {
		return nil, ErrNilArgument
	}
	if size < 0 {
		return nil, ErrInvalidArgument
	}
	if size < 512 {
		return nil, nil
	}
	var lim ContainerLimits
	if len(limits) > 0 {
		lim = limits[0]
	}
	var sig [8]byte
	if n, err := r.ReadAt(sig[:], 0); err != nil && !(errors.Is(err, io.EOF) && n == len(sig)) {
		return nil, err
	} else if n < len(sig) {
		return nil, io.ErrUnexpectedEOF
	}
	if !isCFBHeader(sig[:]) {
		return nil, nil
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	cfb, err := openCFBContextWithLimits(ctx, r, size, lim)
	if err != nil {
		if errors.Is(err, ErrLimitExceeded) || errors.Is(err, context.Canceled) || errors.Is(err, context.DeadlineExceeded) {
			return nil, err
		}
		return nil, fmt.Errorf("%w: %w", ErrUnsupportedFormat, err)
	}
	if maxEntries := resolveCFBMaxEntries(lim); maxEntries > 0 && len(cfb.byName) > maxEntries {
		return nil, fmt.Errorf("%w: cfb stream count %d exceeds limit %d", ErrLimitExceeded, len(cfb.byName), maxEntries)
	}
	irmMaxScan := int64(0)
	if lim.MaxPartBytes < 0 {
		irmMaxScan = -1
	} else if lim.MaxPartBytes > 0 {
		irmMaxScan = lim.MaxPartBytes
	}
	info, ok, derr := detectIRMCFBContext(ctx, cfb, irmMaxScan)
	if derr != nil {
		return nil, derr
	}
	if !ok {
		return nil, nil
	}
	return info, nil
}

// DetectIRMBytes 探测字节切片是否为受信息权限管理(IRM/DRM)保护的文档并提取元数据
// 入参: data 文档原始字节切片, limits 可选容器安全限额配置
// 返回: *IRMInfo IRM元数据（非IRM文档返回nil）, error 解析错误
func DetectIRMBytes(data []byte, limits ...ContainerLimits) (*IRMInfo, error) {
	return DetectIRMBytesContext(context.Background(), data, limits...)
}

// DetectIRMBytesContext 携带上下文探测字节切片是否为受信息权限管理(IRM/DRM)保护的文档并提取元数据
// 入参: ctx 取消上下文, data 文档原始字节切片, limits 可选容器安全限额配置
// 返回: *IRMInfo IRM元数据（非IRM文档返回nil）, error 取消或解析错误
func DetectIRMBytesContext(ctx context.Context, data []byte, limits ...ContainerLimits) (*IRMInfo, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, err
	}
	if len(data) < 512 {
		return nil, nil
	}
	return DetectIRMContext(ctx, bytes.NewReader(data), int64(len(data)), limits...)
}

// IRMInfoFromError 从ErrIRMProtected错误链中提取IRM元数据副本
// 入参: err 错误值
// 返回: *IRMInfo IRM元数据副本, bool 是否包含IRM元数据
func IRMInfoFromError(err error) (*IRMInfo, bool) {
	if err == nil {
		return nil, false
	}
	var irmErr *irmProtectedError
	if errors.As(err, &irmErr) && irmErr.info != nil {
		cp := *irmErr.info
		return &cp, true
	}
	return nil, false
}

// extractIRMXMLFragment 从二进制流中提取UTF-8或UTF-16LE编码的XrML/LICENSE发布许可XML片段
// 入参: raw 原始流字节切片
// 返回: string 提取出的XML片段，未命中返回空串
func extractIRMXMLFragment(raw []byte) string {
	if len(raw) == 0 {
		return ""
	}
	tryExtract := func(s string) string {
		for _, pair := range [][2]string{
			{"<XrML", "</XrML>"},
			{"<LICENSE", "</LICENSE>"},
		} {
			start := strings.Index(s, pair[0])
			if start < 0 {
				continue
			}
			end := strings.Index(s[start:], pair[1])
			if end >= 0 {
				return s[start : start+end+len(pair[1])]
			}
			return strings.TrimRight(s[start:], "\x00 \t\r\n")
		}
		return ""
	}
	if xmlStr := tryExtract(string(raw)); xmlStr != "" {
		return xmlStr
	}
	if len(raw) >= 12 {
		u16Marker := []byte{'<', 0, 'X', 0, 'r', 0, 'M', 0, 'L', 0}
		idx := bytes.Index(raw, u16Marker)
		if idx < 0 {
			u16Marker = []byte{'<', 0, 'L', 0, 'I', 0, 'C', 0, 'E', 0, 'N', 0, 'S', 0, 'E', 0}
			idx = bytes.Index(raw, u16Marker)
		}
		if idx >= 0 {
			sub := raw[idx:]
			n := len(sub) / 2
			u16 := make([]uint16, 0, n)
			for i := 0; i < n; i++ {
				v := binary.LittleEndian.Uint16(sub[i*2 : i*2+2])
				if v == 0 {
					break
				}
				u16 = append(u16, v)
			}
			if xmlStr := tryExtract(string(utf16.Decode(u16))); xmlStr != "" {
				return xmlStr
			}
		}
	}
	return ""
}

// populateIRMLicenseFields 从XrML发布许可XML中提取ContentID与Owner元数据字段
// 入参: licXML 发布许可XML字符串, info 目标IRMInfo指针
func populateIRMLicenseFields(licXML string, info *IRMInfo) {
	if licXML == "" || info == nil {
		return
	}
	sc := newXMLScanner([]byte(licXML))
	inWork := false
	inIssuer := false
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			switch string(sc.local) {
			case "WORK":
				if sc.kind == xmlStart {
					inWork = true
				}
			case "ISSUER":
				if sc.kind == xmlStart {
					inIssuer = true
				}
			case "ID":
				if sc.kind == xmlStart {
					val := strings.TrimSpace(sc.readElementText())
					if inWork && info.ContentID == "" {
						info.ContentID = val
					} else if inIssuer && info.Owner == "" {
						info.Owner = val
					}
				}
			case "NAME":
				if sc.kind == xmlStart && inIssuer && info.Owner == "" {
					info.Owner = strings.TrimSpace(sc.readElementText())
				}
			}
		case xmlEnd:
			if sc.isLocal("WORK") {
				inWork = false
			} else if sc.isLocal("ISSUER") {
				inIssuer = false
			}
		}
	}
}

// extractIRMXMLFromStreamContext 携带上下文并按安全上限以有限前缀或分块扫描方式从CFB流提取XrML/LICENSE片段
// 入参: ctx 取消上下文, cfb 已打开的MS-CFB只读解析器, name 流名称或路径, maxScan 最大扫描字节数（<=0或超限时按安全上限封顶）
// 返回: string 提取出的XML片段, error 上下文取消错误
func extractIRMXMLFromStreamContext(ctx context.Context, cfb *cfbReader, name string, maxScan int64) (string, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return "", err
		}
	}
	if cfb == nil || name == "" {
		return "", nil
	}
	ra, sz, err := cfb.openStreamReaderAt(name)
	if err != nil || sz <= 0 {
		return "", nil
	}
	scanCap := irmMaxStreamScanBytes
	fragCap := irmLicenseDirectReadLimit
	if maxScan < 0 {
		scanCap = sz
		fragCap = sz
	} else if maxScan > 0 {
		scanCap = maxScan
		fragCap = maxScan
	}
	limit := sz
	if scanCap > 0 && limit > scanCap {
		limit = scanCap
	}
	if limit <= irmLicenseDirectReadLimit && uint64(limit) <= uint64(math.MaxInt) {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return "", err
			}
		}
		buf := make([]byte, int(limit))
		n, rerr := ra.ReadAt(buf, 0)
		if (rerr == nil || errors.Is(rerr, io.EOF)) && n > 0 {
			return extractIRMXMLFragment(buf[:n]), nil
		}
		return "", nil
	}
	type markerPair struct {
		start []byte
		end   []byte
	}
	markers := []markerPair{
		{[]byte("<XrML"), []byte("</XrML>")},
		{[]byte("<LICENSE"), []byte("</LICENSE>")},
		{[]byte{'<', 0, 'X', 0, 'r', 0, 'M', 0, 'L', 0}, []byte{'<', 0, '/', 0, 'X', 0, 'r', 0, 'M', 0, 'L', 0, '>', 0}},
		{[]byte{'<', 0, 'L', 0, 'I', 0, 'C', 0, 'E', 0, 'N', 0, 'S', 0, 'E', 0}, []byte{'<', 0, '/', 0, 'L', 0, 'I', 0, 'C', 0, 'E', 0, 'N', 0, 'S', 0, 'E', 0, '>', 0}},
	}
	const overlap = 32
	buf := make([]byte, irmStreamScanChunkSize+overlap)
	findMarker := func(from, scanLimit int64, targets [][]byte) (int64, int, error) {
		for off := from; off < scanLimit; {
			if ctx != nil {
				if cerr := ctx.Err(); cerr != nil {
					return -1, -1, cerr
				}
			}
			want := int64(len(buf))
			if want > scanLimit-off {
				want = scanLimit - off
			}
			n, rerr := ra.ReadAt(buf[:int(want)], off)
			if n <= 0 || (rerr != nil && !errors.Is(rerr, io.EOF)) {
				return -1, -1, nil
			}
			bestPos := -1
			bestIdx := -1
			for idx, m := range targets {
				if p := bytes.Index(buf[:n], m); p >= 0 && (bestPos < 0 || p < bestPos) {
					bestPos = p
					bestIdx = idx
				}
			}
			if bestPos >= 0 {
				return off + int64(bestPos), bestIdx, nil
			}
			if off+int64(n) >= scanLimit {
				break
			}
			step := int64(n) - overlap
			if step <= 0 {
				step = int64(n)
			}
			off += step
		}
		return -1, -1, nil
	}
	starts := make([][]byte, len(markers))
	for i := range markers {
		starts[i] = markers[i].start
	}
	startOff, mIdx, cerr := findMarker(0, limit, starts)
	if cerr != nil {
		return "", cerr
	}
	if startOff < 0 || mIdx < 0 {
		return "", nil
	}
	endScanLimit := limit
	if fragCap > 0 && limit-startOff > fragCap {
		endScanLimit = startOff + fragCap
	}
	endOff, _, cerr := findMarker(startOff, endScanLimit, [][]byte{markers[mIdx].end})
	if cerr != nil {
		return "", cerr
	}
	var fragLen int64
	if endOff >= startOff {
		fragLen = (endOff - startOff) + int64(len(markers[mIdx].end))
	} else {
		fragLen = limit - startOff
	}
	if fragCap > 0 && fragLen > fragCap {
		fragLen = fragCap
	}
	if fragLen <= 0 || uint64(fragLen) > uint64(math.MaxInt) {
		return "", nil
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return "", err
		}
	}
	frag := make([]byte, int(fragLen))
	n, rerr := ra.ReadAt(frag, startOff)
	if (rerr != nil && !errors.Is(rerr, io.EOF)) || n <= 0 {
		return "", nil
	}
	return extractIRMXMLFragment(frag[:n]), nil
}

// detectIRMCFBContext 携带上下文检查已打开的MS-CFB复合文件是否包含IRM/DRM保护并按可选扫描上限提取发布许可元数据
// 入参: ctx 取消上下文, cfb 已打开的MS-CFB只读解析器, maxScan 可选单流最大扫描字节数（<0不限，0采用默认安全上限）
// 返回: *IRMInfo 识别到的IRM元数据, bool 是否为IRM保护文档, error 上下文取消错误
func detectIRMCFBContext(ctx context.Context, cfb *cfbReader, maxScan ...int64) (*IRMInfo, bool, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, false, err
		}
	}
	if cfb == nil {
		return nil, false, nil
	}
	var scanLimit int64
	if len(maxScan) > 0 {
		scanLimit = maxScan[0]
	}
	primaryLimit := int64(0)
	drmContentLimit := irmDRMContentPrefixLimit
	if scanLimit < 0 {
		primaryLimit = -1
		drmContentLimit = -1
	} else if scanLimit > 0 {
		primaryLimit = scanLimit
		drmContentLimit = scanLimit
	}
	var info IRMInfo
	isIRM := false
	var primaryPath string
	var drmDataSpacePath string
	var drmContentPath string
	if cfb.hasStream("\x06DataSpaces/DataSpaceInfo/DRMEncryptedDataSpace") {
		isIRM = true
		info.DataSpaceName = "DRMEncryptedDataSpace"
		drmDataSpacePath = "\x06DataSpaces/DataSpaceInfo/DRMEncryptedDataSpace"
	}
	for _, name := range cfb.streamNames() {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return nil, false, err
			}
		}
		low := strings.ToLower(name)
		if strings.Contains(low, "drmencrypteddataspace") {
			isIRM = true
			if info.DataSpaceName == "" {
				info.DataSpaceName = "DRMEncryptedDataSpace"
			}
			if drmDataSpacePath == "" {
				drmDataSpacePath = name
			}
		}
		if strings.Contains(low, "drmencryptedtransform") {
			isIRM = true
			if info.TransformName == "" {
				info.TransformName = "DRMEncryptedTransform"
			}
			if strings.HasSuffix(low, "primary") && primaryPath == "" {
				primaryPath = name
			}
		}
		if strings.Contains(low, "drmcontent") {
			isIRM = true
			if drmContentPath == "" {
				drmContentPath = name
			}
		}
	}
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, false, err
		}
	}
	hasEncInfo := false
	if hdr, err := cfb.readStreamPrefix("EncryptionInfo", 8); err == nil && len(hdr) >= 8 {
		hasEncInfo = true
		major := binary.LittleEndian.Uint16(hdr[0:2])
		minor := binary.LittleEndian.Uint16(hdr[2:4])
		flags := binary.LittleEndian.Uint32(hdr[4:8])
		if (major == 2 || major == 3 || major == 4) && minor == 2 && flags&offCryptoFlagExternal != 0 {
			isIRM = true
			info.ExternalFlag = true
		}
	}
	if !isIRM {
		return nil, false, nil
	}
	info.Protected = true
	if primaryPath != "" {
		lic, cerr := extractIRMXMLFromStreamContext(ctx, cfb, primaryPath, primaryLimit)
		if cerr != nil {
			return nil, false, cerr
		}
		if lic != "" {
			info.PublishLicense = lic
			populateIRMLicenseFields(lic, &info)
		}
	}
	if info.PublishLicense == "" && drmDataSpacePath != "" {
		lic, cerr := extractIRMXMLFromStreamContext(ctx, cfb, drmDataSpacePath, primaryLimit)
		if cerr != nil {
			return nil, false, cerr
		}
		if lic != "" {
			info.PublishLicense = lic
			populateIRMLicenseFields(lic, &info)
		}
	}
	if info.PublishLicense == "" && drmContentPath != "" {
		lic, cerr := extractIRMXMLFromStreamContext(ctx, cfb, drmContentPath, drmContentLimit)
		if cerr != nil {
			return nil, false, cerr
		}
		if lic != "" {
			info.PublishLicense = lic
			populateIRMLicenseFields(lic, &info)
		}
	}
	if info.PublishLicense == "" && hasEncInfo {
		lic, cerr := extractIRMXMLFromStreamContext(ctx, cfb, "EncryptionInfo", primaryLimit)
		if cerr != nil {
			return nil, false, cerr
		}
		if lic != "" {
			info.PublishLicense = lic
			populateIRMLicenseFields(lic, &info)
		}
	}
	return &info, true, nil
}

// isEncryptedCFB 探测输入是否为包含EncryptionInfo与EncryptedPackage流的MS-CFB加密文档或IRM保护文档
// 入参: r 随机读取器, size 输入字节总长度
// 返回: bool 是否为加密文档, error 读取、解析或ErrIRMProtected错误
func isEncryptedCFB(r io.ReaderAt, size int64) (bool, error) {
	return isEncryptedCFBContextWithLimits(context.Background(), r, size, ContainerLimits{})
}

// isEncryptedCFBContextWithLimits 携带上下文与容器限额探测输入是否为MS-CFB加密文档或IRM保护文档
// 入参: ctx 取消上下文, r 随机读取器, size 输入字节总长度, limits 容器安全限额配置
// 返回: bool 是否为加密文档, error 读取、解析、限额、取消或ErrIRMProtected错误
func isEncryptedCFBContextWithLimits(ctx context.Context, r io.ReaderAt, size int64, limits ContainerLimits) (bool, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return false, err
		}
	}
	if r == nil || size < 512 {
		return false, nil
	}
	var sig [8]byte
	if n, err := r.ReadAt(sig[:], 0); err != nil && !(errors.Is(err, io.EOF) && n == len(sig)) {
		return false, err
	} else if n < len(sig) {
		return false, io.ErrUnexpectedEOF
	}
	if !isCFBHeader(sig[:]) {
		return false, nil
	}
	cfb, err := openCFBContextWithLimits(ctx, r, size, limits)
	if err != nil {
		return false, err
	}
	if maxEntries := resolveCFBMaxEntries(limits); maxEntries > 0 && len(cfb.byName) > maxEntries {
		return false, fmt.Errorf("%w: cfb stream count %d exceeds limit %d", ErrLimitExceeded, len(cfb.byName), maxEntries)
	}
	irmMaxScan := int64(0)
	if limits.MaxPartBytes < 0 {
		irmMaxScan = -1
	} else if limits.MaxPartBytes > 0 {
		irmMaxScan = limits.MaxPartBytes
	}
	if irmInfo, isIRM, ierr := detectIRMCFBContext(ctx, cfb, irmMaxScan); ierr != nil {
		return false, ierr
	} else if isIRM {
		return true, &irmProtectedError{info: irmInfo}
	}
	_, hasInfo := cfb.lookupStream("EncryptionInfo")
	_, hasPkg := cfb.lookupStream("EncryptedPackage")
	return hasInfo && hasPkg, nil
}

// decryptOOXMLWithKeyContextWithLimits 携带上下文与容器安全限额透明解密MS-OFFCRYPTO文档
// 入参: ctx 取消上下文, r 加密文档随机读取器, size 加密文档字节总长度, password 解密口令字节切片, decKey 可选私钥解密器, skipIntegrity 是否跳过完整性校验, limits 容器安全限额配置
// 返回: io.ReaderAt 明文随机解密读取器, int64 明文总字节数, *EncryptionInfo 加密元数据, error 解密、限额、校验、IRM或取消错误
func decryptOOXMLWithKeyContextWithLimits(ctx context.Context, r io.ReaderAt, size int64, password []byte, decKey crypto.Decrypter, skipIntegrity bool, limits ContainerLimits) (io.ReaderAt, int64, *EncryptionInfo, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, 0, nil, err
	}
	cfb, err := openCFBContextWithLimits(ctx, r, size, limits)
	if err != nil {
		return nil, 0, nil, err
	}
	if maxEntries := resolveCFBMaxEntries(limits); maxEntries > 0 && len(cfb.byName) > maxEntries {
		return nil, 0, nil, fmt.Errorf("%w: cfb stream count %d exceeds limit %d", ErrLimitExceeded, len(cfb.byName), maxEntries)
	}
	irmMaxScan := int64(0)
	if limits.MaxPartBytes < 0 {
		irmMaxScan = -1
	} else if limits.MaxPartBytes > 0 {
		irmMaxScan = limits.MaxPartBytes
	}
	if irmInfo, isIRM, ierr := detectIRMCFBContext(ctx, cfb, irmMaxScan); ierr != nil {
		return nil, 0, nil, ierr
	} else if isIRM {
		return nil, 0, nil, &irmProtectedError{info: irmInfo}
	}
	encInfoLimit := resolveSubPartLimit(limits.MaxPartBytes, offCryptoMaxEncInfoSize)
	if limits.MaxPartBytes == 0 && limits.MaxTotalBytes < 0 {
		encInfoLimit = 0
	}
	if encInfoLimit <= 0 {
		encInfoLimit = math.MaxInt64
	}
	encInfo, err := cfb.readStreamLimited("EncryptionInfo", encInfoLimit)
	if err != nil {
		if errors.Is(err, ErrLimitExceeded) {
			return nil, 0, nil, err
		}
		return nil, 0, nil, ErrUnsupportedFormat
	}
	pkgRA, pkgSize, err := cfb.openStreamReaderAt("EncryptedPackage")
	if err != nil {
		if errors.Is(err, ErrLimitExceeded) {
			return nil, 0, nil, err
		}
		return nil, 0, nil, ErrUnsupportedFormat
	}
	if len(encInfo) < 8 || pkgSize < 8 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	major := binary.LittleEndian.Uint16(encInfo[0:2])
	minor := binary.LittleEndian.Uint16(encInfo[2:4])
	dispatch := func(pw []byte, key crypto.Decrypter) (io.ReaderAt, int64, *EncryptionInfo, error) {
		switch {
		case major == 4 && minor == 4:
			return decryptAgileOOXMLWithKeyLimits(ctx, encInfo[8:], pkgRA, pkgSize, pw, key, skipIntegrity, limits)
		case (major == 2 || major == 3 || major == 4) && minor == 2:
			if len(encInfo) < 12 {
				return nil, 0, nil, ErrUnsupportedFormat
			}
			flags := binary.LittleEndian.Uint32(encInfo[4:8])
			hdrSize := uint64(binary.LittleEndian.Uint32(encInfo[8:12]))
			if hdrSize < 32 || 12+hdrSize > uint64(len(encInfo)) {
				return nil, 0, nil, ErrUnsupportedFormat
			}
			algID := binary.LittleEndian.Uint32(encInfo[20:24])
			if algID == offCryptoAlgRC4 || (algID == 0 && flags&offCryptoFlagAES == 0 && flags&offCryptoFlagCryptoAPI != 0) {
				return decryptRC4CryptoAPIOOXML(ctx, encInfo, pkgRA, pkgSize, pw)
			}
			return decryptStandardOOXML(ctx, encInfo, pkgRA, pkgSize, pw)
		case major == 1 && minor == 1:
			return decryptBinaryRC4OOXML(encInfo, pkgRA, pkgSize, pw)
		default:
			return nil, 0, nil, ErrUnsupportedFormat
		}
	}
	decRA, plainSize, info, derr := dispatch(password, decKey)
	if derr != nil && len(password) == 0 && errors.Is(derr, ErrEncrypted) {
		defRA, defSize, defInfo, defErr := dispatch([]byte(offCryptoDefaultPassword), nil)
		if defErr == nil {
			decRA, plainSize, info, derr = defRA, defSize, defInfo, nil
		} else if errors.Is(defErr, ErrInvalidPassword) || errors.Is(defErr, ErrEncrypted) {
			return nil, 0, nil, ErrEncrypted
		} else {
			return nil, 0, nil, defErr
		}
	}
	if derr != nil {
		return nil, 0, nil, derr
	}
	if (limits.MaxTotalBytes > 0 && plainSize > limits.MaxTotalBytes) || (limits.MaxReaderTotalBytes > 0 && plainSize > limits.MaxReaderTotalBytes) {
		if c, ok := decRA.(io.Closer); ok {
			_ = c.Close()
		}
		return nil, 0, nil, fmt.Errorf("%w: decrypted package size %d exceeds container limit", ErrLimitExceeded, plainSize)
	}
	return decRA, plainSize, info, nil
}

// encryptOOXMLStreamWithConfig 携带无盘存储与诊断配置以恒定内存流式加密明文流并封装为MS-CFB写出
// 入参: ctx 取消上下文, w 目标输出流, plain 明文输入流, plainSize 明文总字节数, opts 加密参数配置, ecfg 流式临时存储配置
// 返回: error 加密、写出或取消错误
func encryptOOXMLStreamWithConfig(ctx context.Context, w io.Writer, plain io.Reader, plainSize int64, opts EncryptionOptions, ecfg cryptoStreamConfig) error {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if w == nil || plain == nil || plainSize < 0 || plainSize > math.MaxInt64-16 {
		return fmt.Errorf("%w: invalid stream size %d", ErrInvalidArgument, plainSize)
	}
	if err := validateEncryptionCredentials(opts); err != nil {
		return err
	}
	switch strings.ToLower(strings.TrimSpace(opts.Mode)) {
	case "", "agile":
		return encryptAgileOOXMLStreamContextWithConfig(ctx, w, plain, plainSize, opts, ecfg)
	case "standard":
		return encryptStandardOOXMLStreamContextWithReader(ctx, w, plain, plainSize, opts)
	default:
		return ErrInvalidArgument
	}
}

// encryptAgileOOXMLStreamContextWithConfig 携带无盘配置使用MS-OFFCRYPTO Agile Encryption(v4.4)流式4KB分块加密并写出CFB
// 入参: ctx 取消上下文, w 目标输出流, plain 明文输入流, plainSize 明文总字节数, opts 加密参数配置, ecfg 流式临时存储配置
// 返回: error 加密、写出或取消错误
func encryptAgileOOXMLStreamContextWithConfig(ctx context.Context, w io.Writer, plain io.Reader, plainSize int64, opts EncryptionOptions, ecfg cryptoStreamConfig) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	if plainSize < 0 || plainSize > math.MaxInt64-16 {
		return fmt.Errorf("%w: invalid stream size %d", ErrInvalidArgument, plainSize)
	}
	if err := validateEncryptionCredentials(opts); err != nil {
		return err
	}
	if opts.SpinCount < 0 || int64(opts.SpinCount) > math.MaxUint32 {
		return ErrInvalidArgument
	}
	if opts.SpinCount > offCryptoMaxSpinCount {
		return fmt.Errorf("%w: agile encryption spinCount %d exceeds limit %d", ErrLimitExceeded, opts.SpinCount, offCryptoMaxSpinCount)
	}
	for _, cert := range opts.Certificates {
		if cert == nil || len(cert.Raw) == 0 {
			return ErrInvalidArgument
		}
		if _, ok := cert.PublicKey.(*rsa.PublicKey); !ok {
			return ErrInvalidArgument
		}
	}
	spinCount := opts.SpinCount
	if spinCount == 0 {
		spinCount = offCryptoDefaultSpinCount
	}
	keyBits, _, err := parseEncryptCipherBits(opts.Cipher)
	if err != nil {
		return err
	}
	chaining, err := parseAgileChaining(opts.Chaining)
	if err != nil {
		return err
	}
	hashAlg, hashNew, hashSize, err := parseAgileHash(opts.Hash)
	if err != nil {
		return err
	}
	keyLen := keyBits / 8
	hasPassword := len(opts.Password) > 0
	var randBuf [160]byte
	defer clear(randBuf[:])
	totalRand := 16 + keyLen + hashSize
	if hasPassword {
		totalRand += 32
	}
	if _, err := rand.Read(randBuf[:totalRand]); err != nil {
		return err
	}
	off := 0
	var keyDataSalt [16]byte
	copy(keyDataSalt[:], randBuf[off:off+16])
	off += 16
	secretKey := randBuf[off : off+keyLen]
	off += keyLen
	hmacKey := randBuf[off : off+hashSize]
	off += hashSize
	b64 := base64.StdEncoding.EncodeToString
	var keyEncBuf bytes.Buffer
	if hasPassword {
		var keyEncSalt [16]byte
		var verifierInput [16]byte
		defer clear(verifierInput[:])
		copy(keyEncSalt[:], randBuf[off:off+16])
		off += 16
		copy(verifierInput[:], randBuf[off:off+16])
		pwUTF16 := passwordToUTF16LE(opts.Password)
		defer clear(pwUTF16)
		hSpin, err := agileSpinHash(ctx, hashNew, keyEncSalt[:], pwUTF16, int64(spinCount))
		if err != nil {
			return err
		}
		defer clear(hSpin)
		keyVHI := agileDeriveKey(hashNew, hSpin, agileBlockKeyVHI[:], keyLen)
		keyVHV := agileDeriveKey(hashNew, hSpin, agileBlockKeyVHV[:], keyLen)
		keyEKV := agileDeriveKey(hashNew, hSpin, agileBlockKeyEKV[:], keyLen)
		defer clear(keyVHI)
		defer clear(keyVHV)
		defer clear(keyEKV)
		encVHI, err := agileEncryptBlock(keyVHI, keyEncSalt[:], chaining, verifierInput[:])
		if err != nil {
			return err
		}
		vh := hashNew()
		vh.Write(verifierInput[:])
		vhvHash := vh.Sum(nil)
		defer clear(vhvHash)
		vhvPadded := padToBlock(vhvHash, aes.BlockSize)
		defer clear(vhvPadded)
		encVHV, err := agileEncryptBlock(keyVHV, keyEncSalt[:], chaining, vhvPadded)
		if err != nil {
			return err
		}
		secretKeyPadded := padToBlock(secretKey, aes.BlockSize)
		defer clear(secretKeyPadded)
		encKeyVal, err := agileEncryptBlock(keyEKV, keyEncSalt[:], chaining, secretKeyPadded)
		if err != nil {
			return err
		}
		fmt.Fprintf(&keyEncBuf,
			`<keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">`+
				`<p:encryptedKey spinCount="%d" saltSize="16" blockSize="16" keyBits="%d" hashSize="%d" cipherAlgorithm="AES" cipherChaining="%s" hashAlgorithm="%s" saltValue="%s" encryptedVerifierHashInput="%s" encryptedVerifierHashValue="%s" encryptedKeyValue="%s"/>`+
				`</keyEncryptor>`,
			spinCount,
			keyBits,
			hashSize,
			chaining,
			hashAlg,
			b64(keyEncSalt[:]),
			b64(encVHI),
			b64(encVHV),
			b64(encKeyVal),
		)
	}
	for _, cert := range opts.Certificates {
		rsaPub := cert.PublicKey.(*rsa.PublicKey)
		var encCertKey []byte
		if opts.RSAOAEP {
			encCertKey, err = rsa.EncryptOAEP(hashNew(), rand.Reader, rsaPub, secretKey, nil)
		} else {
			encCertKey, err = rsa.EncryptPKCS1v15(rand.Reader, rsaPub, secretKey)
		}
		if err != nil {
			return err
		}
		cvMac := hmac.New(hashNew, secretKey)
		cvMac.Write(cert.Raw)
		certVerifier := cvMac.Sum(nil)
		fmt.Fprintf(&keyEncBuf,
			`<keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">`+
				`<c:encryptedKey encryptedKeyValue="%s" X509Certificate="%s" certVerifier="%s"/>`+
				`</keyEncryptor>`,
			b64(encCertKey),
			b64(cert.Raw),
			b64(certVerifier),
		)
		clear(certVerifier)
	}
	block, err := aes.NewCipher(secretKey)
	if err != nil {
		return err
	}
	fullSegs := plainSize / offCryptoSegmentSize
	tailPlain := plainSize % offCryptoSegmentSize
	encPkgLen := int64(8) + fullSegs*offCryptoSegmentSize + ((tailPlain + 15) &^ 15)
	var memBuf *bytes.Buffer
	var tmpFile *os.File
	var tmpBW *bufio.Writer
	var pkgSink io.Writer
	if encPkgLen <= offCryptoStreamMemLimit {
		memBuf = bytes.NewBuffer(make([]byte, 0, int(encPkgLen)))
		pkgSink = memBuf
	} else if ecfg.disableTempFiles {
		emitStreamWarning(ecfg.warning, "disklessFallback", "temp files disabled for encryption, buffering encrypted package in memory")
		if ecfg.maxMemBytes > 0 && encPkgLen > ecfg.maxMemBytes {
			return fmt.Errorf("%w: encrypted package in-memory buffer %d exceeds limit %d", ErrLimitExceeded, encPkgLen, ecfg.maxMemBytes)
		}
		if streamMemWarnLimit > 0 && encPkgLen >= streamMemWarnLimit {
			emitStreamWarning(ecfg.warning, "memorySpillThreshold", fmt.Sprintf("encrypted package in-memory buffer requires %d bytes without disk spill", encPkgLen))
		}
		memBuf = &bytes.Buffer{}
		pkgSink = memBuf
	} else {
		tmpFile, err = createTempFile(ecfg.tempDir, "ooxgo-encpkg-*")
		if err != nil {
			emitStreamWarning(ecfg.warning, "disklessFallback", fmt.Sprintf("temp file unavailable for encryption, falling back to memory buffer: %v", err))
			if ecfg.maxMemBytes > 0 && encPkgLen > ecfg.maxMemBytes {
				return fmt.Errorf("%w: encrypted package in-memory buffer %d exceeds limit %d", ErrLimitExceeded, encPkgLen, ecfg.maxMemBytes)
			}
			if streamMemWarnLimit > 0 && encPkgLen >= streamMemWarnLimit {
				emitStreamWarning(ecfg.warning, "memorySpillThreshold", fmt.Sprintf("encrypted package in-memory buffer requires %d bytes without disk spill", encPkgLen))
			}
			memBuf = &bytes.Buffer{}
			pkgSink = memBuf
		} else {
			tmpPath := tmpFile.Name()
			defer func() {
				_ = tmpFile.Close()
				_ = os.Remove(tmpPath)
			}()
			tmpBW = cryptoBufWriterPool.Get().(*bufio.Writer)
			tmpBW.Reset(tmpFile)
			defer func() {
				if tmpBW != nil {
					tmpBW.Reset(io.Discard)
					cryptoBufWriterPool.Put(tmpBW)
				}
			}()
			pkgSink = tmpBW
		}
	}
	mac := hmac.New(hashNew, hmacKey)
	var szHdr [8]byte
	binary.LittleEndian.PutUint64(szHdr[:], uint64(plainSize))
	if _, err := pkgSink.Write(szHdr[:]); err != nil {
		return err
	}
	mac.Write(szHdr[:])
	batchPtr := cryptoBatch64KPool.Get().(*[offCryptoBatchSize]byte)
	maxBatchUsed := 0
	defer func() {
		if maxBatchUsed > 0 {
			clear(batchPtr[:maxBatchUsed])
		}
		cryptoBatch64KPool.Put(batchPtr)
	}()
	isCFB := chaining == "ChainingModeCFB"
	ivHash := hashNew()
	rem := plainSize
	segIdx := uint32(0)
	maxProcs := runtime.GOMAXPROCS(0)
	for rem > 0 {
		if err := ctx.Err(); err != nil {
			return err
		}
		batchPlain := int(min(int64(offCryptoBatchSize), rem))
		if _, err := io.ReadFull(plain, batchPtr[:batchPlain]); err != nil {
			if batchPlain > maxBatchUsed {
				maxBatchUsed = batchPlain
			}
			return err
		}
		segCount := (batchPlain + offCryptoSegmentSize - 1) / offCryptoSegmentSize
		lastPlain := batchPlain - (segCount-1)*offCryptoSegmentSize
		lastPadded := (lastPlain + 15) &^ 15
		if lastPadded > lastPlain {
			clear(batchPtr[(segCount-1)*offCryptoSegmentSize+lastPlain : (segCount-1)*offCryptoSegmentSize+lastPadded])
		}
		batchCipherLen := (segCount-1)*offCryptoSegmentSize + lastPadded
		if batchCipherLen > maxBatchUsed {
			maxBatchUsed = batchCipherLen
		}
		encryptRange := func(h hash.Hash, lo, hi int) {
			var idxLE [4]byte
			var ivBuf [aes.BlockSize]byte
			var sumBuf [64]byte
			for s := lo; s < hi; s++ {
				off := s * offCryptoSegmentSize
				segLen := offCryptoSegmentSize
				if s == segCount-1 {
					segLen = lastPadded
				}
				binary.LittleEndian.PutUint32(idxLE[:], segIdx+uint32(s))
				iv := agileDeriveIVInto(h, keyDataSalt[:], idxLE[:], ivBuf[:], sumBuf[:0])
				segSlice := batchPtr[off : off+segLen]
				if isCFB {
					aesCFB8Encrypt(block, iv, segSlice, segSlice)
				} else {
					cipher.NewCBCEncrypter(block, iv).CryptBlocks(segSlice, segSlice)
				}
			}
			clear(ivBuf[:])
			clear(sumBuf[:])
		}
		if segCount >= 8 && maxProcs > 1 {
			workers := min(maxProcs, segCount/2, 8)
			var wg sync.WaitGroup
			wg.Add(workers)
			for wi := 0; wi < workers; wi++ {
				lo := wi * segCount / workers
				hi := (wi + 1) * segCount / workers
				go func(start, end int) {
					defer wg.Done()
					encryptRange(hashNew(), start, end)
				}(lo, hi)
			}
			wg.Wait()
		} else {
			encryptRange(ivHash, 0, segCount)
		}
		if _, err := pkgSink.Write(batchPtr[:batchCipherLen]); err != nil {
			return err
		}
		mac.Write(batchPtr[:batchCipherLen])
		rem -= int64(batchPlain)
		segIdx += uint32(segCount)
	}
	if tmpBW != nil {
		if err := tmpBW.Flush(); err != nil {
			return err
		}
		tmpBW.Reset(io.Discard)
		cryptoBufWriterPool.Put(tmpBW)
		tmpBW = nil
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	hmacVal := mac.Sum(nil)
	defer clear(hmacVal)
	hmacKeyPadded := padToBlock(hmacKey, aes.BlockSize)
	hmacValPadded := padToBlock(hmacVal, aes.BlockSize)
	defer clear(hmacKeyPadded)
	defer clear(hmacValPadded)
	ivHmacKey := agileDeriveIV(hashNew, keyDataSalt[:], agileBlockKeyHMACKey[:], aes.BlockSize)
	encHmacKey, err := agileEncryptBlock(secretKey, ivHmacKey, chaining, hmacKeyPadded)
	if err != nil {
		return err
	}
	ivHmacVal := agileDeriveIV(hashNew, keyDataSalt[:], agileBlockKeyHMACVal[:], aes.BlockSize)
	encHmacVal, err := agileEncryptBlock(secretKey, ivHmacVal, chaining, hmacValPadded)
	if err != nil {
		return err
	}
	var xmlBuf bytes.Buffer
	xmlBuf.Write([]byte{0x04, 0x00, 0x04, 0x00, 0x40, 0x00, 0x00, 0x00})
	fmt.Fprintf(&xmlBuf,
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`+
			`<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">`+
			`<keyData saltSize="16" blockSize="16" keyBits="%d" hashSize="%d" cipherAlgorithm="AES" cipherChaining="%s" hashAlgorithm="%s" saltValue="%s"/>`+
			`<dataIntegrity encryptedHmacKey="%s" encryptedHmacValue="%s"/>`+
			`<keyEncryptors>%s</keyEncryptors></encryption>`,
		keyBits,
		hashSize,
		chaining,
		hashAlg,
		b64(keyDataSalt[:]),
		b64(encHmacKey),
		b64(encHmacVal),
		keyEncBuf.String(),
	)
	var pkgSource cfbWriteStreamSource
	if tmpFile != nil {
		pkgSource = cfbWriteStreamSource{name: "EncryptedPackage", reader: tmpFile, size: encPkgLen}
	} else {
		pkgSource = cfbWriteStreamSource{name: "EncryptedPackage", data: memBuf.Bytes(), size: encPkgLen}
	}
	dst := w
	if ctx.Done() != nil {
		dst = &cryptoCtxWriter{ctx: ctx, w: w}
	}
	return writeCFBStream(dst, []cfbWriteStreamSource{
		{name: "EncryptionInfo", data: xmlBuf.Bytes(), size: int64(xmlBuf.Len())},
		pkgSource,
	})
}

// encryptStandardOOXMLStreamContextWithReader 携带上下文使用MS-OFFCRYPTO Standard Encryption(v3.2/v4.2 AES-ECB+SHA1)流式写出CFB
// 入参: ctx 取消上下文, w 目标输出流, plain 明文输入流, plainSize 明文总字节数, opts 加密参数配置
// 返回: error 加密、写出或取消错误
func encryptStandardOOXMLStreamContextWithReader(ctx context.Context, w io.Writer, plain io.Reader, plainSize int64, opts EncryptionOptions) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	if plainSize < 0 || plainSize > math.MaxInt64-16 {
		return fmt.Errorf("%w: invalid stream size %d", ErrInvalidArgument, plainSize)
	}
	if err := validateEncryptionCredentials(opts); err != nil {
		return err
	}
	if len(opts.Certificates) > 0 {
		return ErrInvalidArgument
	}
	if opts.SpinCount != 0 && opts.SpinCount != offCryptoStdSpinCount {
		return ErrInvalidArgument
	}
	if opts.Chaining != "" {
		switch strings.ToUpper(strings.TrimSpace(opts.Chaining)) {
		case "ECB", "CHAININGMODEECB":
		default:
			return ErrInvalidArgument
		}
	}
	keyBits, algID, err := parseEncryptCipherBits(opts.Cipher)
	if err != nil {
		return err
	}
	if opts.Hash != "" {
		normHash := strings.ToUpper(strings.ReplaceAll(strings.TrimSpace(opts.Hash), "-", ""))
		if normHash != "SHA1" {
			return ErrInvalidArgument
		}
	}
	major := uint16(4)
	if keyBits == 128 {
		major = 3
	}
	var salt [16]byte
	var verifier [16]byte
	defer clear(verifier[:])
	if _, err := rand.Read(salt[:]); err != nil {
		return err
	}
	if _, err := rand.Read(verifier[:]); err != nil {
		return err
	}
	pwUTF16 := passwordToUTF16LE(opts.Password)
	defer clear(pwUTF16)
	key, err := standardDeriveKeyContext(ctx, salt[:], pwUTF16, keyBits/8)
	if err != nil {
		return err
	}
	defer clear(key)
	block, err := aes.NewCipher(key)
	if err != nil {
		return err
	}
	var encVerifier [16]byte
	block.Encrypt(encVerifier[:], verifier[:])
	vh := sha1.Sum(verifier[:])
	defer clear(vh[:])
	var paddedVH [32]byte
	copy(paddedVH[:20], vh[:])
	defer clear(paddedVH[:])
	var encVH [32]byte
	aesECBEncrypt(block, encVH[:], paddedVH[:])
	cspU16 := utf16.Encode([]rune("Microsoft Enhanced RSA and AES Cryptographic Provider\x00"))
	hdr := make([]byte, 32+len(cspU16)*2)
	flags := offCryptoFlagCryptoAPI | offCryptoFlagAES
	binary.LittleEndian.PutUint32(hdr[0:4], flags)
	binary.LittleEndian.PutUint32(hdr[8:12], algID)
	binary.LittleEndian.PutUint32(hdr[12:16], offCryptoHashSHA1)
	binary.LittleEndian.PutUint32(hdr[16:20], uint32(keyBits))
	binary.LittleEndian.PutUint32(hdr[20:24], 0x00000018)
	for i, ch := range cspU16 {
		binary.LittleEndian.PutUint16(hdr[32+i*2:34+i*2], ch)
	}
	var infoBuf bytes.Buffer
	_ = binary.Write(&infoBuf, binary.LittleEndian, major)
	_ = binary.Write(&infoBuf, binary.LittleEndian, uint16(2))
	_ = binary.Write(&infoBuf, binary.LittleEndian, flags)
	_ = binary.Write(&infoBuf, binary.LittleEndian, uint32(len(hdr)))
	infoBuf.Write(hdr)
	_ = binary.Write(&infoBuf, binary.LittleEndian, uint32(16))
	infoBuf.Write(salt[:])
	infoBuf.Write(encVerifier[:])
	_ = binary.Write(&infoBuf, binary.LittleEndian, uint32(20))
	infoBuf.Write(encVH[:])
	if err := ctx.Err(); err != nil {
		return err
	}
	encPkgSize := int64(8) + ((plainSize + 15) &^ 15)
	encReader := &standardEncryptStreamReader{
		ctx:       ctx,
		plain:     plain,
		plainSize: plainSize,
		totalSize: encPkgSize,
		block:     block,
	}
	defer clear(encReader.buf[:])
	dst := w
	if ctx.Done() != nil {
		dst = &cryptoCtxWriter{ctx: ctx, w: w}
	}
	return writeCFBStream(dst, []cfbWriteStreamSource{
		{name: "EncryptionInfo", data: infoBuf.Bytes(), size: int64(infoBuf.Len())},
		{name: "EncryptedPackage", reader: encReader, size: encPkgSize},
	})
}

// decryptAgileOOXMLWithKeyLimits 按容器限额解析Agile Encryption XML并支持多口令、扩展算法与多X.509证书容错解密
// 入参: ctx 取消上下文, xmlRaw EncryptionInfo中的XML字节切片, pkgRA EncryptedPackage随机读取器, pkgSize 密文包字节长度, password 解密口令字节切片, decKey 可选私钥解密器, skipIntegrity 是否跳过完整性校验, limits 容器安全限额配置
// 返回: io.ReaderAt 明文随机解密读取器, int64 明文总字节数, *EncryptionInfo 加密元数据, error 解密、限额、校验或取消错误
func decryptAgileOOXMLWithKeyLimits(ctx context.Context, xmlRaw []byte, pkgRA io.ReaderAt, pkgSize int64, password []byte, decKey crypto.Decrypter, skipIntegrity bool, limits ContainerLimits) (io.ReaderAt, int64, *EncryptionInfo, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, 0, nil, err
		}
	}
	parsed, err := parseAgileEncryptionDocWithLimits(xmlRaw, limits)
	if err != nil {
		return nil, 0, nil, err
	}
	if len(parsed.pwEncryptors) == 0 && len(parsed.certEncryptors) == 0 {
		if parsed.spinCountExceeded > 0 {
			return nil, 0, nil, fmt.Errorf("%w: agile encryption spinCount %d exceeds limit %d", ErrLimitExceeded, parsed.spinCountExceeded, parsed.maxSpinCount)
		}
		if parsed.hasCertEncryptorDecl && decKey != nil && len(password) == 0 {
			return nil, 0, nil, ErrInvalidKey
		}
		return nil, 0, nil, ErrUnsupportedFormat
	}
	doc := &parsed.doc
	kdSalt := parsed.kdSalt
	kdKeyLen := parsed.kdKeyLen
	kdHashNew := parsed.kdHashNew
	kdHashSize := parsed.kdHashSize
	pwEncryptors := parsed.pwEncryptors
	certEncryptors := parsed.certEncryptors
	buildReader := func(secretKey []byte, spinCount int, verifiedIntegrity bool) (io.ReaderAt, int64, *EncryptionInfo, error) {
		if !verifiedIntegrity && !skipIntegrity {
			if !hasAgileDataIntegrity(doc.DataIntegrity) {
				return nil, 0, nil, fmt.Errorf("%w: missing data integrity", ErrIntegrity)
			}
			if err := verifyAgileIntegrity(ctx, doc.DataIntegrity, parsed.cipherAlg, doc.KeyData.KeyBits, secretKey, kdSalt, doc.KeyData.SaltSize, doc.KeyData.BlockSize, kdHashSize, parsed.chaining, kdHashNew, pkgRA, pkgSize); err != nil {
				return nil, 0, nil, err
			}
		}
		var szHdr [8]byte
		if err := readAtExact(pkgRA, szHdr[:], 0); err != nil {
			return nil, 0, nil, err
		}
		rawPlainSize := binary.LittleEndian.Uint64(szHdr[:])
		if pkgSize < 8 || rawPlainSize > uint64(pkgSize-8) {
			return nil, 0, nil, ErrUnsupportedFormat
		}
		plainSize := int64(rawPlainSize)
		block, err := newAgileCipherBlock(parsed.cipherAlg, secretKey, doc.KeyData.KeyBits)
		if err != nil {
			return nil, 0, nil, err
		}
		info := &EncryptionInfo{
			Mode:                 "agile",
			Cipher:               parsed.cipherAlg,
			Chaining:             parsed.chaining,
			Hash:                 parsed.hashAlg,
			KeyBits:              doc.KeyData.KeyBits,
			SpinCount:            spinCount,
			PasswordProtected:    len(pwEncryptors) > 0,
			CertificateProtected: len(certEncryptors) > 0,
		}
		return &decryptSegmentReaderAt{
			pkg:       pkgRA,
			pkgSize:   pkgSize,
			plainSize: plainSize,
			block:     block,
			blockSize: doc.KeyData.BlockSize,
			agile:     true,
			chaining:  parsed.chaining,
			hashNew:   kdHashNew,
			salt:      bytes.Clone(kdSalt),
		}, plainSize, info, nil
	}
	certAttemptFailed := false
	if decKey != nil && len(certEncryptors) > 0 {
		secretKey, verified, cerr := decryptAgileCertKey(ctx, certEncryptors, decKey, doc, kdSalt, kdKeyLen, kdHashSize, kdHashNew, pkgRA, pkgSize, skipIntegrity)
		if cerr == nil {
			defer clear(secretKey)
			spin := 0
			if len(pwEncryptors) > 0 {
				spin = pwEncryptors[0].spinCount
			}
			return buildReader(secretKey, spin, verified)
		}
		if errors.Is(cerr, context.Canceled) || errors.Is(cerr, context.DeadlineExceeded) || errors.Is(cerr, ErrUnsupportedFormat) || errors.Is(cerr, ErrIntegrity) {
			return nil, 0, nil, cerr
		}
		certAttemptFailed = true
		if len(pwEncryptors) == 0 || len(password) == 0 {
			return nil, 0, nil, ErrInvalidKey
		}
	} else if decKey != nil && len(certEncryptors) == 0 && len(password) == 0 {
		return nil, 0, nil, ErrInvalidKey
	}
	if len(pwEncryptors) == 0 {
		if parsed.spinCountExceeded > 0 {
			return nil, 0, nil, fmt.Errorf("%w: agile encryption spinCount %d exceeds limit %d", ErrLimitExceeded, parsed.spinCountExceeded, parsed.maxSpinCount)
		}
		return nil, 0, nil, ErrEncrypted
	}
	maxSpin := resolveCryptoMaxSpinCount(limits)
	pwUTF16 := passwordToUTF16LE(password)
	defer clear(pwUTF16)
	var buildErr error
	for i := range pwEncryptors {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return nil, 0, nil, err
			}
		}
		pe := &pwEncryptors[i]
		hSpin, serr := agileSpinHashWithLimit(ctx, pe.hashNew, pe.salt, pwUTF16, int64(pe.spinCount), maxSpin)
		if serr != nil {
			return nil, 0, nil, serr
		}
		keKeyLen := agileCipherKeyLen(pe.cipherAlg, pe.keyBits)
		keIV := padOrTruncate(pe.salt, pe.blockSize, 0x36)
		keyVHI := agileDeriveKey(pe.hashNew, hSpin, agileBlockKeyVHI[:], keKeyLen)
		keyVHV := agileDeriveKey(pe.hashNew, hSpin, agileBlockKeyVHV[:], keKeyLen)
		decVHI, err1 := agileDecryptBlockWithAlg(pe.cipherAlg, pe.keyBits, keyVHI, keIV, pe.chaining, pe.encVHI)
		decVHV, err2 := agileDecryptBlockWithAlg(pe.cipherAlg, pe.keyBits, keyVHV, keIV, pe.chaining, pe.encVHV)
		clear(keyVHI)
		clear(keyVHV)
		if err1 != nil || err2 != nil || len(decVHV) < pe.hashSize {
			clear(hSpin)
			clear(decVHI)
			clear(decVHV)
			continue
		}
		h := pe.hashNew()
		h.Write(decVHI)
		calcHash := h.Sum(nil)
		matched := subtle.ConstantTimeCompare(calcHash, decVHV[:pe.hashSize]) == 1
		if !matched && pe.saltSize > 0 && pe.saltSize < len(decVHI) {
			h.Reset()
			h.Write(decVHI[:pe.saltSize])
			calcHash = h.Sum(calcHash[:0])
			matched = subtle.ConstantTimeCompare(calcHash, decVHV[:pe.hashSize]) == 1
		}
		clear(calcHash)
		clear(decVHI)
		clear(decVHV)
		if !matched {
			clear(hSpin)
			continue
		}
		keyEKV := agileDeriveKey(pe.hashNew, hSpin, agileBlockKeyEKV[:], keKeyLen)
		clear(hSpin)
		decKeyBytes, kerr := agileDecryptBlockWithAlg(pe.cipherAlg, pe.keyBits, keyEKV, keIV, pe.chaining, pe.encEKV)
		clear(keyEKV)
		if kerr != nil || len(decKeyBytes) < kdKeyLen {
			clear(decKeyBytes)
			continue
		}
		ra, psize, info, berr := buildReader(decKeyBytes[:kdKeyLen], pe.spinCount, false)
		clear(decKeyBytes)
		if berr == nil {
			return ra, psize, info, nil
		}
		if errors.Is(berr, context.Canceled) || errors.Is(berr, context.DeadlineExceeded) {
			return nil, 0, nil, berr
		}
		if buildErr == nil {
			buildErr = berr
		}
	}
	if buildErr != nil {
		return nil, 0, nil, buildErr
	}
	if certAttemptFailed {
		return nil, 0, nil, ErrInvalidKey
	}
	if len(password) == 0 {
		return nil, 0, nil, ErrEncrypted
	}
	return nil, 0, nil, ErrInvalidPassword
}

// hasAgileDataIntegrity 判断Agile加密描述中是否提供非空的dataIntegrity完整性校验字段
// 入参: di XML数据完整性节点
// 返回: bool 是否包含有效的HMAC密钥与摘要密文字段
func hasAgileDataIntegrity(di *agileIntegrityXML) bool {
	return di != nil && strings.TrimSpace(di.EncryptedHMACKey) != "" && strings.TrimSpace(di.EncryptedHMACValue) != ""
}

// decryptAgileCertKey 使用X.509私钥解密器尝试解密Agile证书型keyEncryptor的加密文档主密钥
// 入参: ctx 取消上下文, certEncryptors 证书型加密器列表, decKey 私钥解密器, doc Agile加密描述结构, kdSalt 主密文包盐值, kdKeyLen 主密钥字节长度, kdHashSize 摘要长度, kdHashNew 哈希构造器, pkgRA 密文包随机读取器, pkgSize 密文包字节数, skipIntegrity 是否跳过完整性校验
// 返回: []byte 解密后的主密钥字节, bool 是否已完成HMAC完整性校验, error 解密失败错误
func decryptAgileCertKey(ctx context.Context, certEncryptors []*agileEncryptedKeyXML, decKey crypto.Decrypter, doc *agileEncryptionXML, kdSalt []byte, kdKeyLen, kdHashSize int, kdHashNew func() hash.Hash, pkgRA io.ReaderAt, pkgSize int64, skipIntegrity bool) ([]byte, bool, error) {
	if decKey == nil || len(certEncryptors) == 0 {
		return nil, false, ErrInvalidPassword
	}
	ordered := make([]*agileEncryptedKeyXML, 0, len(certEncryptors))
	rest := make([]*agileEncryptedKeyXML, 0, len(certEncryptors))
	pubKey := decKey.Public()
	type pubEqual interface {
		Equal(crypto.PublicKey) bool
	}
	for _, ce := range certEncryptors {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return nil, false, err
			}
		}
		matchedPub := false
		if ce.X509Certificate != nil && strings.TrimSpace(*ce.X509Certificate) != "" && pubKey != nil {
			if der, derr := decodeBase64Flexible(*ce.X509Certificate); derr == nil {
				if cert, cerr := x509.ParseCertificate(der); cerr == nil {
					if eq, ok := cert.PublicKey.(pubEqual); ok && eq.Equal(pubKey) {
						matchedPub = true
					}
				}
			}
		}
		if matchedPub {
			ordered = append(ordered, ce)
		} else {
			rest = append(rest, ce)
		}
	}
	ordered = append(ordered, rest...)
	hashOrder := make([]crypto.Hash, 0, 3)
	addHash := func(ch crypto.Hash) {
		if ch == 0 {
			return
		}
		for _, h := range hashOrder {
			if h == ch {
				return
			}
		}
		hashOrder = append(hashOrder, ch)
	}
	addHash(offCryptoCryptoHash(doc.KeyData.HashAlgorithm))
	addHash(crypto.SHA1)
	addHash(crypto.SHA256)
	var optsList []crypto.DecrypterOpts
	for _, h := range hashOrder {
		optsList = append(optsList, &rsa.OAEPOptions{Hash: h})
	}
	optsList = append(optsList, nil)
	hasDI := hasAgileDataIntegrity(doc.DataIntegrity)
	var fallbackKey []byte
	var integrityErr error
	for _, ce := range ordered {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				clear(fallbackKey)
				return nil, false, err
			}
		}
		encKeyBytes, err := decodeBase64Flexible(ce.EncryptedKeyValue)
		if err != nil || len(encKeyBytes) == 0 {
			continue
		}
		var certDER []byte
		if ce.X509Certificate != nil && strings.TrimSpace(*ce.X509Certificate) != "" {
			var cdErr error
			certDER, cdErr = decodeBase64Flexible(*ce.X509Certificate)
			if cdErr != nil || len(certDER) == 0 {
				continue
			}
		}
		var wantCV []byte
		if ce.CertVerifier != nil && strings.TrimSpace(*ce.CertVerifier) != "" {
			var cvErr error
			wantCV, cvErr = decodeBase64Flexible(*ce.CertVerifier)
			if cvErr != nil || len(wantCV) == 0 || len(certDER) == 0 {
				continue
			}
		}
		for _, opt := range optsList {
			if ctx != nil {
				if err := ctx.Err(); err != nil {
					clear(fallbackKey)
					return nil, false, err
				}
			}
			plainKey, derr := decKey.Decrypt(rand.Reader, encKeyBytes, opt)
			if derr != nil || len(plainKey) < kdKeyLen {
				clear(plainKey)
				if ctx != nil {
					if err := ctx.Err(); err != nil {
						clear(fallbackKey)
						return nil, false, err
					}
				}
				if errors.Is(derr, context.Canceled) || errors.Is(derr, context.DeadlineExceeded) {
					clear(fallbackKey)
					return nil, false, derr
				}
				continue
			}
			cand := bytes.Clone(plainKey[:kdKeyLen])
			clear(plainKey)
			certVerified := false
			if len(wantCV) > 0 {
				cvMac := hmac.New(kdHashNew, cand)
				cvMac.Write(certDER)
				gotCV := cvMac.Sum(nil)
				matchedCV := subtle.ConstantTimeCompare(gotCV, wantCV) == 1
				clear(gotCV)
				if !matchedCV {
					clear(cand)
					continue
				}
				certVerified = true
			}
			if !skipIntegrity {
				if !hasDI {
					clear(cand)
					if integrityErr == nil {
						integrityErr = fmt.Errorf("%w: missing data integrity", ErrIntegrity)
					}
					continue
				}
				verr := verifyAgileIntegrity(ctx, doc.DataIntegrity, doc.KeyData.CipherAlgorithm, doc.KeyData.KeyBits, cand, kdSalt, doc.KeyData.SaltSize, doc.KeyData.BlockSize, kdHashSize, doc.KeyData.CipherChaining, kdHashNew, pkgRA, pkgSize)
				if verr == nil {
					clear(fallbackKey)
					return cand, true, nil
				}
				if ctx != nil {
					if err := ctx.Err(); err != nil {
						clear(cand)
						clear(fallbackKey)
						return nil, false, err
					}
				}
				if errors.Is(verr, context.Canceled) || errors.Is(verr, context.DeadlineExceeded) {
					clear(cand)
					clear(fallbackKey)
					return nil, false, verr
				}
				if errors.Is(verr, ErrIntegrity) && integrityErr == nil {
					keyConfirmed := certVerified
					if !keyConfirmed {
						if block, berr := newAgileCipherBlock(doc.KeyData.CipherAlgorithm, cand, doc.KeyData.KeyBits); berr == nil {
							bs := doc.KeyData.BlockSize
							if pkgSize >= int64(8+bs) {
								hdrBlk := make([]byte, bs)
								if readAtExact(pkgRA, hdrBlk, 8) == nil {
									var idx0 [4]byte
									iv := agileDeriveIV(kdHashNew, kdSalt, idx0[:], bs)
									if strings.TrimSpace(doc.KeyData.CipherChaining) == "ChainingModeCFB" {
										aesCFB8Decrypt(block, iv, hdrBlk, hdrBlk)
									} else {
										cipher.NewCBCDecrypter(block, iv).CryptBlocks(hdrBlk, hdrBlk)
									}
									if len(hdrBlk) >= 4 && hdrBlk[0] == 'P' && hdrBlk[1] == 'K' && ((hdrBlk[2] == 0x03 && hdrBlk[3] == 0x04) || (hdrBlk[2] == 0x05 && hdrBlk[3] == 0x06)) {
										keyConfirmed = true
									}
								}
								clear(hdrBlk)
							}
						}
					}
					if keyConfirmed {
						integrityErr = verr
					}
				}
				clear(cand)
				continue
			}
			if block, berr := newAgileCipherBlock(doc.KeyData.CipherAlgorithm, cand, doc.KeyData.KeyBits); berr == nil {
				bs := doc.KeyData.BlockSize
				if pkgSize >= int64(8+bs) {
					hdrBlk := make([]byte, bs)
					if readAtExact(pkgRA, hdrBlk, 8) == nil {
						var idx0 [4]byte
						iv := agileDeriveIV(kdHashNew, kdSalt, idx0[:], bs)
						if strings.TrimSpace(doc.KeyData.CipherChaining) == "ChainingModeCFB" {
							aesCFB8Decrypt(block, iv, hdrBlk, hdrBlk)
						} else {
							cipher.NewCBCDecrypter(block, iv).CryptBlocks(hdrBlk, hdrBlk)
						}
						isZIP := len(hdrBlk) >= 4 && hdrBlk[0] == 'P' && hdrBlk[1] == 'K' && ((hdrBlk[2] == 0x03 && hdrBlk[3] == 0x04) || (hdrBlk[2] == 0x05 && hdrBlk[3] == 0x06))
						clear(hdrBlk)
						if isZIP {
							clear(fallbackKey)
							return cand, false, nil
						}
					} else {
						clear(hdrBlk)
					}
				}
			}
			if len(wantCV) > 0 && fallbackKey == nil {
				fallbackKey = cand
			} else {
				clear(cand)
			}
		}
	}
	if skipIntegrity && fallbackKey != nil {
		return fallbackKey, false, nil
	}
	clear(fallbackKey)
	if integrityErr != nil {
		return nil, false, integrityErr
	}
	return nil, false, ErrInvalidPassword
}

// isInMemoryReaderAt 判断随机读取器是否完全基于内存切片支持零磁盘I/O重读
// 入参: ra 待检测随机读取器
// 返回: bool 是否为内存数据源
func isInMemoryReaderAt(ra io.ReaderAt) bool {
	switch v := ra.(type) {
	case *bytes.Reader:
		return true
	case *cfbSectorReaderAt:
		return v != nil && isInMemoryReaderAt(v.r)
	case *cfbMiniReaderAt:
		return v != nil && isInMemoryReaderAt(v.r)
	default:
		return false
	}
}

// verifyAgileIntegrity 单趟流式校验EncryptedPackage整体HMAC完整性并兼容hashSize与saltSize两种HMAC Key长度
// 入参: ctx 取消上下文, di XML数据完整性节点, cipherAlg 对称加密算法名, keyBits 密钥位宽, secretKey 主解密密钥, kdSalt 密文包盐值, saltSize 声明盐值长度, blockSize 分组字节大小, hashSize 摘要字节大小, chaining 分组链接模式, hashNew 哈希构造器, pkgRA EncryptedPackage随机读取器, pkgSize 密文包字节长度
// 返回: error 完整性校验或取消错误
func verifyAgileIntegrity(ctx context.Context, di *agileIntegrityXML, cipherAlg string, keyBits int, secretKey, kdSalt []byte, saltSize, blockSize, hashSize int, chaining string, hashNew func() hash.Hash, pkgRA io.ReaderAt, pkgSize int64) error {
	encHmacKey, err := decodeBase64Flexible(di.EncryptedHMACKey)
	if err != nil {
		return fmt.Errorf("%w: invalid data integrity hmac key: %w", ErrIntegrity, err)
	}
	encHmacVal, err := decodeBase64Flexible(di.EncryptedHMACValue)
	if err != nil {
		return fmt.Errorf("%w: invalid data integrity hmac value: %w", ErrIntegrity, err)
	}
	ivKey := agileDeriveIV(hashNew, kdSalt, agileBlockKeyHMACKey[:], blockSize)
	ivVal := agileDeriveIV(hashNew, kdSalt, agileBlockKeyHMACVal[:], blockSize)
	decHmacKey, err := agileDecryptBlockWithAlg(cipherAlg, keyBits, secretKey, ivKey, chaining, encHmacKey)
	if err != nil {
		return fmt.Errorf("%w: %w", ErrIntegrity, err)
	}
	defer clear(decHmacKey)
	decHmacVal, err := agileDecryptBlockWithAlg(cipherAlg, keyBits, secretKey, ivVal, chaining, encHmacVal)
	if err != nil {
		return fmt.Errorf("%w: %w", ErrIntegrity, err)
	}
	defer clear(decHmacVal)
	if len(decHmacVal) < hashSize {
		return fmt.Errorf("%w: truncated data integrity hmac", ErrIntegrity)
	}
	hasHashKey := len(decHmacKey) >= hashSize
	hasSaltKey := saltSize > 0 && saltSize != hashSize && len(decHmacKey) >= saltSize
	if !hasHashKey && !hasSaltKey {
		return fmt.Errorf("%w: truncated data integrity hmac", ErrIntegrity)
	}
	wantVal := decHmacVal[:hashSize]
	bufPtr := cryptoVerifyBufPool.Get().(*[32768]byte)
	buf := bufPtr[:]
	maxRead := 0
	defer func() {
		if maxRead > 0 {
			clear(buf[:maxRead])
		}
		cryptoVerifyBufPool.Put(bufPtr)
	}()
	checkSingle := func(key []byte) (bool, error) {
		m := hmac.New(hashNew, key)
		for off := int64(0); off < pkgSize; {
			if ctx != nil {
				if err := ctx.Err(); err != nil {
					return false, err
				}
			}
			n := len(buf)
			if int64(n) > pkgSize-off {
				n = int(pkgSize - off)
			}
			got, rerr := pkgRA.ReadAt(buf[:n], off)
			if got > 0 {
				if got > maxRead {
					maxRead = got
				}
				m.Write(buf[:got])
				off += int64(got)
			}
			if rerr != nil {
				if errors.Is(rerr, io.EOF) && off == pkgSize {
					break
				}
				return false, rerr
			}
		}
		var sumBuf [64]byte
		calc := m.Sum(sumBuf[:0])
		ok := subtle.ConstantTimeCompare(calc, wantVal) == 1
		clear(calc)
		return ok, nil
	}
	if !hasSaltKey || !hasHashKey || isInMemoryReaderAt(pkgRA) {
		if hasHashKey {
			ok, cerr := checkSingle(decHmacKey[:hashSize])
			if cerr != nil {
				return cerr
			}
			if ok {
				return nil
			}
		}
		if hasSaltKey {
			ok, cerr := checkSingle(decHmacKey[:saltSize])
			if cerr != nil {
				return cerr
			}
			if ok {
				return nil
			}
		}
		return fmt.Errorf("%w: hmac mismatch", ErrIntegrity)
	}
	macHash := hmac.New(hashNew, decHmacKey[:hashSize])
	macSalt := hmac.New(hashNew, decHmacKey[:saltSize])
	for off := int64(0); off < pkgSize; {
		if ctx != nil {
			if err := ctx.Err(); err != nil {
				return err
			}
		}
		n := len(buf)
		if int64(n) > pkgSize-off {
			n = int(pkgSize - off)
		}
		got, rerr := pkgRA.ReadAt(buf[:n], off)
		if got > 0 {
			if got > maxRead {
				maxRead = got
			}
			macHash.Write(buf[:got])
			macSalt.Write(buf[:got])
			off += int64(got)
		}
		if rerr != nil {
			if errors.Is(rerr, io.EOF) && off == pkgSize {
				break
			}
			return rerr
		}
	}
	var sumBuf [64]byte
	calc1 := macHash.Sum(sumBuf[:0])
	ok1 := subtle.ConstantTimeCompare(calc1, wantVal) == 1
	clear(calc1)
	if ok1 {
		return nil
	}
	calc2 := macSalt.Sum(sumBuf[:0])
	ok2 := subtle.ConstantTimeCompare(calc2, wantVal) == 1
	clear(calc2)
	if ok2 {
		return nil
	}
	return fmt.Errorf("%w: hmac mismatch", ErrIntegrity)
}

// decryptStandardOOXML 解析MS-OFFCRYPTO Standard Encryption(v2.2/v3.2/v4.2 AES)并构造4KB随机解密读取器
// 入参: ctx 取消上下文, encInfo EncryptionInfo流字节切片, pkgRA EncryptedPackage随机读取器, pkgSize 密文包字节长度, password 解密口令字节切片
// 返回: io.ReaderAt 明文随机解密读取器, int64 明文总字节数, *EncryptionInfo 加密元数据, error 解密或取消错误
func decryptStandardOOXML(ctx context.Context, encInfo []byte, pkgRA io.ReaderAt, pkgSize int64, password []byte) (io.ReaderAt, int64, *EncryptionInfo, error) {
	if len(encInfo) < 12 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	flags := binary.LittleEndian.Uint32(encInfo[4:8])
	if flags&offCryptoFlagExternal != 0 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	hdrSize := uint64(binary.LittleEndian.Uint32(encInfo[8:12]))
	verOff64 := 12 + hdrSize
	if hdrSize < 32 || verOff64+72 > uint64(len(encInfo)) {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	verOff := int(verOff64)
	hdr := encInfo[12:verOff]
	algID := binary.LittleEndian.Uint32(hdr[8:12])
	algHash := binary.LittleEndian.Uint32(hdr[12:16])
	keyBits := int(binary.LittleEndian.Uint32(hdr[16:20]))
	if algHash != 0 && algHash != offCryptoHashSHA1 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	if keyBits == 0 {
		switch algID {
		case offCryptoAlgAES192:
			keyBits = 192
		case offCryptoAlgAES256:
			keyBits = 256
		default:
			keyBits = 128
		}
	}
	if algID != 0 && algID != offCryptoAlgAES128 && algID != offCryptoAlgAES192 && algID != offCryptoAlgAES256 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	if keyBits != 128 && keyBits != 192 && keyBits != 256 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	ver := encInfo[verOff:]
	saltSize := binary.LittleEndian.Uint32(ver[0:4])
	verHashSize := binary.LittleEndian.Uint32(ver[36:40])
	if saltSize != 16 || verHashSize != 20 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	salt := ver[4:20]
	encVerifier := ver[20:36]
	encVerifierHash := ver[40:72]
	pwUTF16 := passwordToUTF16LE(password)
	defer clear(pwUTF16)
	derivedKey, err := standardDeriveKeyContext(ctx, salt, pwUTF16, keyBits/8)
	if err != nil {
		return nil, 0, nil, err
	}
	defer clear(derivedKey)
	block, err := aes.NewCipher(derivedKey)
	if err != nil {
		return nil, 0, nil, err
	}
	var verifier [16]byte
	var verifierHash [32]byte
	defer clear(verifier[:])
	defer clear(verifierHash[:])
	aesECBDecrypt(block, verifier[:], encVerifier)
	aesECBDecrypt(block, verifierHash[:], encVerifierHash)
	calcHash := sha1.Sum(verifier[:])
	defer clear(calcHash[:])
	if subtle.ConstantTimeCompare(calcHash[:], verifierHash[:20]) != 1 {
		if len(password) == 0 {
			return nil, 0, nil, ErrEncrypted
		}
		return nil, 0, nil, ErrInvalidPassword
	}
	var szHdr [8]byte
	if err := readAtExact(pkgRA, szHdr[:], 0); err != nil {
		return nil, 0, nil, err
	}
	rawPlainSize := binary.LittleEndian.Uint64(szHdr[:])
	if pkgSize < 8 || rawPlainSize > uint64(pkgSize-8) {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	plainSize := int64(rawPlainSize)
	info := &EncryptionInfo{
		Mode:                 "standard",
		Cipher:               "AES",
		Chaining:             "ECB",
		Hash:                 "SHA1",
		KeyBits:              keyBits,
		SpinCount:            offCryptoStdSpinCount,
		PasswordProtected:    true,
		CertificateProtected: false,
	}
	return &decryptSegmentReaderAt{
		pkg:       pkgRA,
		pkgSize:   pkgSize,
		plainSize: plainSize,
		block:     block,
		blockSize: aes.BlockSize,
		agile:     false,
	}, plainSize, info, nil
}

// decryptRC4CryptoAPIOOXML 解析MS-OFFCRYPTO第2.3.5节RC4 CryptoAPI(algID=0x6801)并构造512B分块随机解密读取器
// 入参: ctx 取消上下文, encInfo EncryptionInfo流字节切片, pkgRA EncryptedPackage随机读取器, pkgSize 密文包字节长度, password 解密口令字节切片
// 返回: io.ReaderAt 明文随机解密读取器, int64 明文总字节数, *EncryptionInfo 加密元数据, error 解密或取消错误
func decryptRC4CryptoAPIOOXML(ctx context.Context, encInfo []byte, pkgRA io.ReaderAt, pkgSize int64, password []byte) (io.ReaderAt, int64, *EncryptionInfo, error) {
	if len(encInfo) < 12 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	flags := binary.LittleEndian.Uint32(encInfo[4:8])
	if flags&offCryptoFlagExternal != 0 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	hdrSize := uint64(binary.LittleEndian.Uint32(encInfo[8:12]))
	verOff64 := 12 + hdrSize
	if hdrSize < 32 || verOff64+60 > uint64(len(encInfo)) {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	verOff := int(verOff64)
	hdr := encInfo[12:verOff]
	algHash := binary.LittleEndian.Uint32(hdr[12:16])
	keyBits := int(binary.LittleEndian.Uint32(hdr[16:20]))
	if algHash != 0 && algHash != offCryptoHashSHA1 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	if keyBits == 0 {
		keyBits = 40
	}
	if keyBits < 40 || keyBits > 128 || keyBits%8 != 0 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	ver := encInfo[verOff:]
	saltSize := binary.LittleEndian.Uint32(ver[0:4])
	verHashSize := binary.LittleEndian.Uint32(ver[36:40])
	if saltSize != 16 || verHashSize != 20 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	salt := ver[4:20]
	encVerifier := ver[20:36]
	encVerifierHash := ver[40:60]
	pwUTF16 := passwordToUTF16LE(password)
	defer clear(pwUTF16)
	hFinal, err := rc4CryptoAPIDeriveBaseContext(ctx, salt, pwUTF16)
	if err != nil {
		return nil, 0, nil, err
	}
	key0 := rc4CryptoAPIDeriveKey(hFinal, 0, keyBits)
	rc4c := newRC4Cipher(key0)
	clear(key0)
	defer rc4c.reset()
	var verifier [16]byte
	var verifierHash [20]byte
	defer clear(verifier[:])
	defer clear(verifierHash[:])
	rc4c.xorKeyStream(verifier[:], encVerifier)
	rc4c.xorKeyStream(verifierHash[:], encVerifierHash)
	calcHash := sha1.Sum(verifier[:])
	defer clear(calcHash[:])
	if subtle.ConstantTimeCompare(calcHash[:], verifierHash[:]) != 1 {
		clear(hFinal)
		if len(password) == 0 {
			return nil, 0, nil, ErrEncrypted
		}
		return nil, 0, nil, ErrInvalidPassword
	}
	var szHdr [8]byte
	if err := readAtExact(pkgRA, szHdr[:], 0); err != nil {
		clear(hFinal)
		return nil, 0, nil, err
	}
	rawPlainSize := binary.LittleEndian.Uint64(szHdr[:])
	if pkgSize < 8 || rawPlainSize > uint64(pkgSize-8) {
		clear(hFinal)
		return nil, 0, nil, ErrUnsupportedFormat
	}
	plainSize := int64(rawPlainSize)
	baseCopy := bytes.Clone(hFinal)
	clear(hFinal)
	info := &EncryptionInfo{
		Mode:                 "rc4CryptoAPI",
		Cipher:               "RC4",
		Hash:                 "SHA1",
		KeyBits:              keyBits,
		SpinCount:            offCryptoStdSpinCount,
		PasswordProtected:    true,
		CertificateProtected: false,
	}
	return &decryptRC4ReaderAt{
		pkg:       pkgRA,
		pkgSize:   pkgSize,
		plainSize: plainSize,
		blockSize: offCryptoRC4CryptoAPISegment,
		baseKey:   baseCopy,
		keyBits:   keyBits,
	}, plainSize, info, nil
}

// decryptBinaryRC4OOXML 解析MS-OFFCRYPTO第2.3.6节Office Binary Document RC4(v1.1)并构造1024B分块随机解密读取器
// 入参: encInfo EncryptionInfo流字节切片, pkgRA EncryptedPackage随机读取器, pkgSize 密文包字节长度, password 解密口令字节切片
// 返回: io.ReaderAt 明文随机解密读取器, int64 明文总字节数, *EncryptionInfo 加密元数据, error 解密错误
func decryptBinaryRC4OOXML(encInfo []byte, pkgRA io.ReaderAt, pkgSize int64, password []byte) (io.ReaderAt, int64, *EncryptionInfo, error) {
	if len(encInfo) < 52 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	salt := encInfo[4:20]
	encVerifier := encInfo[20:36]
	encVerifierHash := encInfo[36:52]
	pwUTF16 := passwordToUTF16LE(password)
	defer clear(pwUTF16)
	keyBase := binaryRC4DeriveBase(salt, pwUTF16)
	key0 := binaryRC4DeriveKey(keyBase, 0)
	rc4c := newRC4Cipher(key0)
	clear(key0)
	defer rc4c.reset()
	var verifier [16]byte
	var verifierHash [16]byte
	defer clear(verifier[:])
	defer clear(verifierHash[:])
	rc4c.xorKeyStream(verifier[:], encVerifier)
	rc4c.xorKeyStream(verifierHash[:], encVerifierHash)
	calcHash := md5.Sum(verifier[:])
	defer clear(calcHash[:])
	if subtle.ConstantTimeCompare(calcHash[:], verifierHash[:]) != 1 {
		clear(keyBase)
		if len(password) == 0 {
			return nil, 0, nil, ErrEncrypted
		}
		return nil, 0, nil, ErrInvalidPassword
	}
	var szHdr [8]byte
	if err := readAtExact(pkgRA, szHdr[:], 0); err != nil {
		clear(keyBase)
		return nil, 0, nil, err
	}
	rawPlainSize := binary.LittleEndian.Uint64(szHdr[:])
	if pkgSize < 8 || rawPlainSize > uint64(pkgSize-8) {
		clear(keyBase)
		return nil, 0, nil, ErrUnsupportedFormat
	}
	plainSize := int64(rawPlainSize)
	baseCopy := bytes.Clone(keyBase)
	clear(keyBase)
	info := &EncryptionInfo{
		Mode:                 "binaryRC4",
		Cipher:               "RC4",
		Hash:                 "MD5",
		KeyBits:              40,
		PasswordProtected:    true,
		CertificateProtected: false,
	}
	return &decryptRC4ReaderAt{
		pkg:       pkgRA,
		pkgSize:   pkgSize,
		plainSize: plainSize,
		blockSize: offCryptoBinaryRC4Segment,
		baseKey:   baseCopy,
		binaryRC4: true,
	}, plainSize, info, nil
}

// hashProtectionPassword 按ECMA-376 Agile口令保护规范生成随机盐、迭代摘要与兼容16位XOR哈希
// 入参: password 保护口令字节切片, algorithm 哈希算法名, spinCount 迭代次数
// 返回: ProtectionHash 保护哈希结构, error 参数或随机数生成错误
func hashProtectionPassword(password []byte, algorithm string, spinCount int) (ProtectionHash, error) {
	return hashProtectionPasswordContext(context.Background(), password, algorithm, spinCount)
}

// hashProtectionPasswordContext 携带上下文按ECMA-376 Agile口令保护规范生成随机盐、迭代摘要与兼容16位XOR哈希
// 入参: ctx 取消上下文, password 保护口令字节切片, algorithm 哈希算法名, spinCount 迭代次数
// 返回: ProtectionHash 保护哈希结构, error 参数、随机数生成或取消错误
func hashProtectionPasswordContext(ctx context.Context, password []byte, algorithm string, spinCount int) (ProtectionHash, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return ProtectionHash{}, err
		}
	}
	if spinCount < 0 || spinCount > offCryptoMaxSpinCount {
		return ProtectionHash{}, ErrInvalidArgument
	}
	if spinCount == 0 {
		spinCount = offCryptoDefaultSpinCount
	}
	algName, hashNew, err := protectionHashFunc(algorithm)
	if err != nil {
		return ProtectionHash{}, err
	}
	salt := make([]byte, 16)
	if _, err := rand.Read(salt); err != nil {
		return ProtectionHash{}, err
	}
	pwUTF16 := passwordToUTF16LE(password)
	defer clear(pwUTF16)
	digest, err := protectionSpinHashContext(ctx, hashNew, salt, pwUTF16, spinCount)
	if err != nil {
		return ProtectionHash{}, err
	}
	return ProtectionHash{
		Algorithm: algName,
		Salt:      salt,
		Hash:      digest,
		SpinCount: spinCount,
		LegacyXOR: legacyXORPasswordHash(password),
	}, nil
}

// verifyProtectionPasswordContext 携带上下文校验口令是否匹配ECMA-376 Agile迭代保护哈希或经典16位XOR口令哈希
// 入参: ctx 取消上下文, password 待校验口令字节切片, ph 保护哈希记录
// 返回: bool 口令是否匹配, error 超限、不支持算法或取消错误
func verifyProtectionPasswordContext(ctx context.Context, password []byte, ph ProtectionHash) (bool, error) {
	return verifyProtectionPasswordContextWithLimits(ctx, password, ph, ContainerLimits{})
}

// verifyProtectionPasswordContextWithLimits 按容器限额携带上下文校验口令是否匹配ECMA-376 Agile迭代保护哈希或经典16位XOR口令哈希
// 入参: ctx 取消上下文, password 待校验口令字节切片, ph 保护哈希记录, limits 容器安全限额配置
// 返回: bool 口令是否匹配, error 超限、不支持算法或取消错误
func verifyProtectionPasswordContextWithLimits(ctx context.Context, password []byte, ph ProtectionHash, limits ContainerLimits) (bool, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return false, err
		}
	}
	if len(ph.Hash) > 0 {
		if ph.SpinCount < 0 {
			return false, ErrInvalidArgument
		}
		maxSpin := resolveCryptoMaxSpinCount(limits)
		if maxSpin > 0 && int64(ph.SpinCount) > maxSpin {
			return false, fmt.Errorf("%w: protection spinCount %d exceeds limit %d", ErrLimitExceeded, ph.SpinCount, maxSpin)
		}
		_, hashNew, err := protectionHashFunc(ph.Algorithm)
		if err != nil {
			return false, ErrUnsupportedFormat
		}
		pwUTF16 := passwordToUTF16LE(password)
		defer clear(pwUTF16)
		calc, err := protectionSpinHashContextWithLimit(ctx, hashNew, ph.Salt, pwUTF16, ph.SpinCount, maxSpin)
		if err != nil {
			return false, err
		}
		defer clear(calc)
		return subtle.ConstantTimeCompare(calc, ph.Hash) == 1, nil
	}
	if ph.LegacyXOR != 0 {
		return legacyXORPasswordHash(password) == ph.LegacyXOR, nil
	}
	return false, nil
}

// xorPasswordBytes 按MS-OFFCRYPTO 2.3.7规则将口令截断至最多15字符并映射为单字节数组且不生成不可清零字符串副本
// 入参: password 口令字节切片
// 返回: [15]byte 截断后的字节数组, int 有效字节长度(0..15)
func xorPasswordBytes(password []byte) ([15]byte, int) {
	var arr [15]byte
	if len(password) == 0 {
		return arr, 0
	}
	var u16 [15]uint16
	defer clear(u16[:])
	n := 0
	for len(password) > 0 && n < len(u16) {
		r, sz := utf8.DecodeRune(password)
		password = password[sz:]
		if r >= 0x10000 && r <= 0x10FFFF {
			r1, r2 := utf16.EncodeRune(r)
			u16[n] = uint16(r1)
			n++
			if n < len(u16) {
				u16[n] = uint16(r2)
				n++
			}
		} else if (r >= 0 && r < 0xD800) || (r >= 0xE000 && r < 0x10000) {
			u16[n] = uint16(r)
			n++
		} else {
			u16[n] = uint16(utf8.RuneError)
			n++
		}
	}
	for i := 0; i < n; i++ {
		lo := byte(u16[i] & 0xFF)
		hi := byte((u16[i] >> 8) & 0xFF)
		if lo != 0 {
			arr[i] = lo
		} else {
			arr[i] = hi
		}
	}
	return arr, n
}

// legacyXORPasswordHash 按MS-OFFCRYPTO 2.3.7.1计算经典16位Excel/Word XOR口令哈希（截断至15字符）
// 入参: password 口令字节切片
// 返回: uint16 经典16位XOR哈希值
func legacyXORPasswordHash(password []byte) uint16 {
	arr, n := xorPasswordBytes(password)
	defer clear(arr[:])
	if n == 0 {
		return 0
	}
	var h uint16
	for i := n - 1; i >= 0; i-- {
		h = ((h >> 14) & 0x01) | ((h << 1) & 0x7FFF)
		h ^= uint16(arr[i])
	}
	h = ((h >> 14) & 0x01) | ((h << 1) & 0x7FFF)
	h ^= uint16(n)
	h ^= 0xCE4B
	return h
}

// protectionHashFunc 解析ECMA-376文档保护口令哈希算法并返回规范名称与构造器
// 入参: name 哈希算法名称
// 返回: string 规范算法名称, func() hash.Hash 哈希构造器, error 不支持的算法错误
func protectionHashFunc(name string) (string, func() hash.Hash, error) {
	switch strings.ToUpper(strings.ReplaceAll(strings.TrimSpace(name), "-", "")) {
	case "", "SHA512":
		return "SHA-512", sha512.New, nil
	case "SHA384":
		return "SHA-384", sha512.New384, nil
	case "SHA256":
		return "SHA-256", sha256.New, nil
	case "SHA1":
		return "SHA-1", sha1.New, nil
	case "MD5":
		return "MD5", md5.New, nil
	default:
		return "", nil, ErrInvalidArgument
	}
}

// protectionSpinHashContext 携带上下文按ECMA-376规范执行H_0=H(salt||UTF16LE(pw))与H_i=H(H_{i-1}||LE32(i))迭代哈希并定期检测取消
// 入参: ctx 取消上下文, hashNew 哈希构造器, salt 随机盐字节切片, pwUTF16 UTF-16LE口令字节切片, spinCount 迭代轮数
// 返回: []byte 最终迭代摘要字节切片, error 超限或取消错误
func protectionSpinHashContext(ctx context.Context, hashNew func() hash.Hash, salt, pwUTF16 []byte, spinCount int) ([]byte, error) {
	return protectionSpinHashContextWithLimit(ctx, hashNew, salt, pwUTF16, spinCount, offCryptoMaxSpinCount)
}

// protectionSpinHashContextWithLimit 按指定轮数上限执行ECMA-376迭代保护哈希并定期检测取消（maxSpin<=0表示不限）
// 入参: ctx 取消上下文, hashNew 哈希构造器, salt 随机盐字节切片, pwUTF16 UTF-16LE口令字节切片, spinCount 迭代轮数, maxSpin 最大迭代轮数上限
// 返回: []byte 最终迭代摘要字节切片, error 超限或取消错误
func protectionSpinHashContextWithLimit(ctx context.Context, hashNew func() hash.Hash, salt, pwUTF16 []byte, spinCount int, maxSpin int64) ([]byte, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	if spinCount < 0 {
		return nil, ErrInvalidArgument
	}
	if maxSpin > 0 && int64(spinCount) > maxSpin {
		return nil, fmt.Errorf("%w: protection spinCount %d exceeds limit %d", ErrLimitExceeded, spinCount, maxSpin)
	}
	h := hashNew()
	h.Write(salt)
	h.Write(pwUTF16)
	digest := h.Sum(nil)
	var iterLE [4]byte
	for i := 0; i < spinCount; i++ {
		if ctx != nil && i&4095 == 0 {
			if err := ctx.Err(); err != nil {
				clear(digest)
				return nil, err
			}
		}
		binary.LittleEndian.PutUint32(iterLE[:], uint32(i))
		h.Reset()
		h.Write(digest)
		h.Write(iterLE[:])
		digest = h.Sum(digest[:0])
	}
	return digest, nil
}

// parseEncryptCipherBits 解析对称加密算法名称为AES位宽与CryptoAPI算法ID
// 入参: cipherName 加密算法名称
// 返回: int AES密钥位宽, uint32 CryptoAPI算法ID, error 不支持的算法错误
func parseEncryptCipherBits(cipherName string) (int, uint32, error) {
	switch strings.ToUpper(strings.ReplaceAll(strings.TrimSpace(cipherName), "-", "")) {
	case "", "AES256":
		return 256, offCryptoAlgAES256, nil
	case "AES192":
		return 192, offCryptoAlgAES192, nil
	case "AES128":
		return 128, offCryptoAlgAES128, nil
	default:
		return 0, 0, ErrInvalidArgument
	}
}

// parseAgileChaining 解析Agile分组链接模式名称为规范XML枚举值
// 入参: chaining 分组链接模式名称
// 返回: string 规范XML链接模式枚举值, error 不支持的模式错误
func parseAgileChaining(chaining string) (string, error) {
	switch strings.ToUpper(strings.TrimSpace(chaining)) {
	case "", "CBC", "CHAININGMODECBC":
		return "ChainingModeCBC", nil
	case "CFB", "CHAININGMODECFB":
		return "ChainingModeCFB", nil
	default:
		return "", ErrInvalidArgument
	}
}

// parseAgileHash 解析Agile哈希算法名称为规范XML名、构造器与摘要字节数
// 入参: hashName 哈希算法名称
// 返回: string 规范XML哈希算法名, func() hash.Hash 哈希构造器, int 摘要字节数, error 不支持的算法错误
func parseAgileHash(hashName string) (string, func() hash.Hash, int, error) {
	switch strings.ToUpper(strings.ReplaceAll(strings.TrimSpace(hashName), "-", "")) {
	case "", "SHA512":
		return "SHA512", sha512.New, sha512.Size, nil
	case "SHA384":
		return "SHA384", sha512.New384, sha512.Size384, nil
	case "SHA256":
		return "SHA256", sha256.New, sha256.Size, nil
	case "SHA1":
		return "SHA1", sha1.New, sha1.Size, nil
	default:
		return "", nil, 0, ErrInvalidArgument
	}
}

// rc4CryptoAPIDeriveBaseContext 携带上下文按MS-OFFCRYPTO第2.3.5.2节执行SHA-1加盐与50000轮迭代生成基础摘要
// 入参: ctx 取消上下文, salt 16字节随机盐, pwUTF16 UTF-16LE口令字节切片
// 返回: []byte 迭代后的基础摘要字节切片, error 取消错误
func rc4CryptoAPIDeriveBaseContext(ctx context.Context, salt, pwUTF16 []byte) ([]byte, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	h := sha1.New()
	h.Write(salt)
	h.Write(pwUTF16)
	digest := h.Sum(nil)
	var iterLE [4]byte
	for i := 0; i < offCryptoStdSpinCount; i++ {
		if ctx != nil && i&4095 == 0 {
			if err := ctx.Err(); err != nil {
				clear(digest)
				return nil, err
			}
		}
		binary.LittleEndian.PutUint32(iterLE[:], uint32(i))
		h.Reset()
		h.Write(iterLE[:])
		h.Write(digest)
		digest = h.Sum(digest[:0])
	}
	return digest, nil
}

// rc4CryptoAPIDeriveKey 按MS-OFFCRYPTO第2.3.5.2节派生指定512B块号的RC4密钥（含40位补零至16字节规则）
// 入参: hFinal 基础迭代摘要, blockIdx 512字节分块编号, keyBits 密钥位宽
// 返回: []byte 派生出的RC4块密钥
func rc4CryptoAPIDeriveKey(hFinal []byte, blockIdx uint32, keyBits int) []byte {
	var blockLE [4]byte
	binary.LittleEndian.PutUint32(blockLE[:], blockIdx)
	h := sha1.New()
	h.Write(hFinal)
	h.Write(blockLE[:])
	raw := h.Sum(nil)
	defer clear(raw)
	if keyBits == 40 {
		out := make([]byte, 16)
		copy(out[:5], raw[:5])
		return out
	}
	keyLen := keyBits / 8
	out := make([]byte, keyLen)
	copy(out, raw[:keyLen])
	return out
}

// binaryRC4DeriveBase 按MS-OFFCRYPTO第2.3.6.2节从UTF-16LE口令与16B盐值派生5字节基础密钥
// 入参: salt 16字节随机盐, pwUTF16 UTF-16LE口令字节切片
// 返回: []byte 5字节基础密钥
func binaryRC4DeriveBase(salt, pwUTF16 []byte) []byte {
	if len(pwUTF16) > 32 {
		pwUTF16 = pwUTF16[:32]
	}
	pwHash := md5.Sum(pwUTF16)
	defer clear(pwHash[:])
	var buf [336]byte
	defer clear(buf[:])
	for i := 0; i < 16; i++ {
		off := i * 21
		copy(buf[off:off+5], pwHash[:5])
		copy(buf[off+5:off+21], salt[:16])
	}
	baseHash := md5.Sum(buf[:])
	out := make([]byte, 5)
	copy(out, baseHash[:5])
	clear(baseHash[:])
	return out
}

// binaryRC4DeriveKey 按MS-OFFCRYPTO第2.3.6.2节派生指定1024B块号的16字节RC4密钥
// 入参: keyBase 5字节基础密钥, blockIdx 1024字节分块编号
// 返回: []byte 16字节RC4块密钥
func binaryRC4DeriveKey(keyBase []byte, blockIdx uint32) []byte {
	var in [9]byte
	copy(in[:5], keyBase[:5])
	binary.LittleEndian.PutUint32(in[5:9], blockIdx)
	sum := md5.Sum(in[:])
	clear(in[:])
	out := make([]byte, 16)
	copy(out, sum[:])
	clear(sum[:])
	return out
}

// newRC4Cipher 使用给定密钥执行RC4密钥调度算法(KSA)构造流密码器
// 入参: key RC4密钥字节切片
// 返回: rc4Cipher 初始化后的RC4流密码器
func newRC4Cipher(key []byte) rc4Cipher {
	var c rc4Cipher
	for i := 0; i < 256; i++ {
		c.s[i] = byte(i)
	}
	if len(key) == 0 {
		return c
	}
	var j byte
	for i := 0; i < 256; i++ {
		j += c.s[i] + key[i%len(key)]
		c.s[i], c.s[j] = c.s[j], c.s[i]
	}
	return c
}

// passwordToUTF16LE 将UTF-8口令直接编码为无NUL终止符的UTF-16LE字节切片且不生成不可清零字符串副本
// 入参: password UTF-8口令字节切片
// 返回: []byte UTF-16LE字节切片
func passwordToUTF16LE(password []byte) []byte {
	if len(password) == 0 {
		return nil
	}
	out := make([]byte, 0, len(password)*2)
	for len(password) > 0 {
		r, sz := utf8.DecodeRune(password)
		password = password[sz:]
		if r >= 0x10000 && r <= 0x10FFFF {
			r1, r2 := utf16.EncodeRune(r)
			out = binary.LittleEndian.AppendUint16(out, uint16(r1))
			out = binary.LittleEndian.AppendUint16(out, uint16(r2))
		} else if (r >= 0 && r < 0xD800) || (r >= 0xE000 && r < 0x10000) {
			out = binary.LittleEndian.AppendUint16(out, uint16(r))
		} else {
			out = binary.LittleEndian.AppendUint16(out, uint16(utf8.RuneError))
		}
	}
	return out
}

// offCryptoHashFunc 解析MS-OFFCRYPTO哈希算法名称
// 入参: name 哈希算法名称
// 返回: func() hash.Hash 哈希构造器, int 摘要字节数, error 不支持的算法错误
func offCryptoHashFunc(name string) (func() hash.Hash, int, error) {
	switch strings.ToUpper(strings.ReplaceAll(strings.TrimSpace(name), "-", "")) {
	case "MD5":
		return md5.New, md5.Size, nil
	case "SHA1":
		return sha1.New, sha1.Size, nil
	case "SHA256":
		return sha256.New, sha256.Size, nil
	case "SHA384":
		return sha512.New384, sha512.Size384, nil
	case "SHA512":
		return sha512.New, sha512.Size, nil
	default:
		return nil, 0, ErrUnsupportedFormat
	}
}

// offCryptoCryptoHash 解析MS-OFFCRYPTO哈希算法名称为标准库crypto.Hash标识
// 入参: name 哈希算法名称
// 返回: crypto.Hash 对应哈希算法标识，未知返回0
func offCryptoCryptoHash(name string) crypto.Hash {
	switch strings.ToUpper(strings.ReplaceAll(strings.TrimSpace(name), "-", "")) {
	case "MD5":
		return crypto.MD5
	case "SHA1":
		return crypto.SHA1
	case "SHA256":
		return crypto.SHA256
	case "SHA384":
		return crypto.SHA384
	case "SHA512":
		return crypto.SHA512
	default:
		return 0
	}
}

// normalizeAgileCipherAlg 将Agile对称算法名规范化为大写无符号标识
// 入参: alg 原始对称加密算法名
// 返回: string 规范化算法名
func normalizeAgileCipherAlg(alg string) string {
	s := strings.ToUpper(strings.TrimSpace(alg))
	s = strings.ReplaceAll(s, "-", "")
	s = strings.ReplaceAll(s, "_", "")
	return s
}

// agileCipherKeyLen 返回指定Agile对称算法与位宽对应的实际密钥字节长度
// 入参: alg 对称加密算法名, keyBits 声明密钥位宽
// 返回: int 实际派生密钥字节长度
func agileCipherKeyLen(alg string, keyBits int) int {
	switch normalizeAgileCipherAlg(alg) {
	case "DES":
		if keyBits == 56 {
			return 7
		}
		return 8
	case "3DES", "DESEDE":
		if keyBits == 112 || keyBits == 128 {
			return 16
		}
		return 24
	case "3DES112":
		return 16
	default:
		if keyBits <= 0 {
			return 0
		}
		return (keyBits + 7) / 8
	}
}

// isSupportedAgileCipher 校验Agile对称加密算法、模式与位宽是否受支持
// 入参: alg 加密算法名称, chaining 分组链接模式, keyBits 密钥位宽, blockSize 分组字节大小
// 返回: bool 是否受支持
func isSupportedAgileCipher(alg, chaining string, keyBits, blockSize int) bool {
	switch strings.TrimSpace(chaining) {
	case "ChainingModeCBC", "ChainingModeCFB":
	default:
		return false
	}
	switch normalizeAgileCipherAlg(alg) {
	case "AES":
		return blockSize == aes.BlockSize && (keyBits == 128 || keyBits == 192 || keyBits == 256)
	case "DES":
		return blockSize == des.BlockSize && (keyBits == 56 || keyBits == 64)
	case "3DES", "DESEDE":
		return blockSize == des.BlockSize && (keyBits == 112 || keyBits == 128 || keyBits == 168 || keyBits == 192)
	case "3DES112":
		return blockSize == des.BlockSize && (keyBits == 112 || keyBits == 128)
	case "RC2":
		return blockSize == 8 && keyBits >= 8 && keyBits <= 1024 && keyBits%8 == 0
	default:
		return false
	}
}

// expandDESKey7To8 将7字节56位裸DES密钥按标准每7位插入1个奇偶位展开为8字节DES密钥
// 入参: k 7字节裸DES密钥
// 返回: [8]byte 展开后的8字节DES密钥
func expandDESKey7To8(k []byte) [8]byte {
	var out [8]byte
	out[0] = k[0] & 0xFE
	out[1] = ((k[0] << 7) | (k[1] >> 1)) & 0xFE
	out[2] = ((k[1] << 6) | (k[2] >> 2)) & 0xFE
	out[3] = ((k[2] << 5) | (k[3] >> 3)) & 0xFE
	out[4] = ((k[3] << 4) | (k[4] >> 4)) & 0xFE
	out[5] = ((k[4] << 3) | (k[5] >> 5)) & 0xFE
	out[6] = ((k[5] << 2) | (k[6] >> 6)) & 0xFE
	out[7] = (k[6] << 1) & 0xFE
	return out
}

// newRC2Cipher 按RFC 2268规范初始化纯Go RC2分组密码器
// 入参: key 原始密钥字节切片(1..128字节), effectiveBits 有效密钥位数(1..1024，0默认取8*len(key))
// 返回: cipher.Block RC2分组密码器, error 参数错误
func newRC2Cipher(key []byte, effectiveBits int) (cipher.Block, error) {
	t := len(key)
	if t < 1 || t > 128 {
		return nil, ErrUnsupportedFormat
	}
	t1 := effectiveBits
	if t1 <= 0 {
		t1 = t * 8
	}
	if t1 > 1024 {
		return nil, ErrUnsupportedFormat
	}
	t8 := (t1 + 7) / 8
	tm := byte(0xFF >> uint(8*t8-t1))
	var l [128]byte
	defer clear(l[:])
	copy(l[:t], key)
	for i := t; i < 128; i++ {
		l[i] = rc2PiTable[l[i-1]+l[i-t]]
	}
	l[128-t8] = rc2PiTable[l[128-t8]&tm]
	for i := 127 - t8; i >= 0; i-- {
		l[i] = rc2PiTable[l[i+1]^l[i+t8]]
	}
	c := &rc2Cipher{}
	for i := 0; i < 64; i++ {
		c.xkey[i] = uint16(l[2*i]) | uint16(l[2*i+1])<<8
	}
	return c, nil
}

// newAgileCipherBlock 按Agile算法标识构造AES、DES、3DES/DESede或RC2分组密码器
// 入参: alg 对称加密算法名, key 密钥字节切片, keyBits 声明密钥位宽
// 返回: cipher.Block 分组密码器实例, error 构造或参数错误
func newAgileCipherBlock(alg string, key []byte, keyBits int) (cipher.Block, error) {
	switch normalizeAgileCipherAlg(alg) {
	case "AES":
		return aes.NewCipher(key)
	case "DES":
		if len(key) == 7 {
			k8 := expandDESKey7To8(key)
			defer clear(k8[:])
			return des.NewCipher(k8[:])
		}
		if len(key) < 8 {
			return nil, ErrUnsupportedFormat
		}
		return des.NewCipher(key[:8])
	case "3DES", "DESEDE", "3DES112":
		if len(key) == 16 {
			var k24 [24]byte
			defer clear(k24[:])
			copy(k24[0:16], key)
			copy(k24[16:24], key[0:8])
			return des.NewTripleDESCipher(k24[:])
		}
		if len(key) < 24 {
			return nil, ErrUnsupportedFormat
		}
		return des.NewTripleDESCipher(key[:24])
	case "RC2":
		return newRC2Cipher(key, keyBits)
	default:
		return nil, ErrUnsupportedFormat
	}
}

// agileSpinHash 按MS-OFFCRYPTO第2.3.4.11节执行口令加盐及spinCount轮迭代哈希并每4096轮响应上下文取消
// 入参: ctx 取消上下文, hashNew 哈希构造器, salt 随机盐字节切片, pwUTF16 UTF-16LE口令字节切片, spinCount 迭代轮数
// 返回: []byte 最终迭代摘要字节切片, error 超限或取消错误
func agileSpinHash(ctx context.Context, hashNew func() hash.Hash, salt, pwUTF16 []byte, spinCount int64) ([]byte, error) {
	return agileSpinHashWithLimit(ctx, hashNew, salt, pwUTF16, spinCount, offCryptoMaxSpinCount)
}

// agileSpinHashWithLimit 按指定轮数上限执行MS-OFFCRYPTO第2.3.4.11节口令迭代哈希并每4096轮响应上下文取消（maxSpin<=0表示不限）
// 入参: ctx 取消上下文, hashNew 哈希构造器, salt 随机盐字节切片, pwUTF16 UTF-16LE口令字节切片, spinCount 迭代轮数, maxSpin 最大迭代轮数上限
// 返回: []byte 最终迭代摘要字节切片, error 超限或取消错误
func agileSpinHashWithLimit(ctx context.Context, hashNew func() hash.Hash, salt, pwUTF16 []byte, spinCount, maxSpin int64) ([]byte, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	if spinCount < 0 || spinCount > math.MaxUint32 {
		return nil, ErrInvalidArgument
	}
	if maxSpin > 0 && spinCount > maxSpin {
		return nil, fmt.Errorf("%w: agile spinCount %d exceeds limit %d", ErrLimitExceeded, spinCount, maxSpin)
	}
	h := hashNew()
	h.Write(salt)
	h.Write(pwUTF16)
	hSize := h.Size()
	var frame [4 + 64]byte
	if hSize <= 64 {
		h.Sum(frame[4:4])
		frameSlice := frame[:4+hSize]
		for i := int64(0); i < spinCount; i++ {
			if ctx != nil && i&4095 == 0 {
				if err := ctx.Err(); err != nil {
					clear(frame[:])
					return nil, err
				}
			}
			binary.LittleEndian.PutUint32(frameSlice[:4], uint32(i))
			h.Reset()
			h.Write(frameSlice)
			h.Sum(frame[4:4])
		}
		out := make([]byte, hSize)
		copy(out, frame[4:4+hSize])
		clear(frame[:])
		return out, nil
	}
	digest := h.Sum(nil)
	var iterLE [4]byte
	for i := int64(0); i < spinCount; i++ {
		if ctx != nil && i&4095 == 0 {
			if err := ctx.Err(); err != nil {
				clear(digest)
				return nil, err
			}
		}
		binary.LittleEndian.PutUint32(iterLE[:], uint32(i))
		h.Reset()
		h.Write(iterLE[:])
		h.Write(digest)
		digest = h.Sum(digest[:0])
	}
	return digest, nil
}

// agileDeriveKey 按MS-OFFCRYPTO第2.3.4.11节将迭代摘要与blockKey混合并填充0x36或截断至目标密钥长度
// 入参: hashNew 哈希构造器, hSpin 迭代口令摘要, blockKey 派生块密钥, keyLen 目标密钥字节长度
// 返回: []byte 派生后的对称密钥
func agileDeriveKey(hashNew func() hash.Hash, hSpin, blockKey []byte, keyLen int) []byte {
	h := hashNew()
	h.Write(hSpin)
	h.Write(blockKey)
	raw := h.Sum(nil)
	defer clear(raw)
	return padOrTruncate(raw, keyLen, 0x36)
}

// agileDeriveIVInto 复用哈希实例与调用方目标缓冲按MS-OFFCRYPTO第2.3.4.12节零堆分配派生初始化向量
// 入参: h 可复用哈希实例, salt 盐值字节切片, blockKey 段编号或块密钥字节切片, dst 目标IV缓冲切片, sumScratch 摘要复用切片
// 返回: []byte 派生后的初始化向量切片视图
func agileDeriveIVInto(h hash.Hash, salt, blockKey, dst, sumScratch []byte) []byte {
	h.Reset()
	h.Write(salt)
	h.Write(blockKey)
	raw := h.Sum(sumScratch[:0])
	n := copy(dst, raw)
	for i := n; i < len(dst); i++ {
		dst[i] = 0x36
	}
	return dst
}

// agileDeriveIV 按MS-OFFCRYPTO第2.3.4.12节派生段或完整性校验初始化向量
// 入参: hashNew 哈希构造器, salt 盐值字节切片, blockKey 段编号或块密钥字节切片, blockSize 分组字节大小
// 返回: []byte 派生后的初始化向量
func agileDeriveIV(hashNew func() hash.Hash, salt, blockKey []byte, blockSize int) []byte {
	var sumBuf [64]byte
	out := make([]byte, blockSize)
	return agileDeriveIVInto(hashNew(), salt, blockKey, out, sumBuf[:0])
}

// standardDeriveKeyContext 携带上下文按MS-OFFCRYPTO第2.3.4.7节执行Standard Encryption密钥派生
// 入参: ctx 取消上下文, salt 16字节随机盐, pwUTF16 UTF-16LE口令字节切片, keyLen 目标密钥字节长度
// 返回: []byte 派生后的AES密钥, error 取消错误
func standardDeriveKeyContext(ctx context.Context, salt, pwUTF16 []byte, keyLen int) ([]byte, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
	}
	h := sha1.New()
	h.Write(salt)
	h.Write(pwUTF16)
	digest := h.Sum(nil)
	var iterLE [4]byte
	for i := 0; i < offCryptoStdSpinCount; i++ {
		if ctx != nil && i&4095 == 0 {
			if err := ctx.Err(); err != nil {
				clear(digest)
				return nil, err
			}
		}
		binary.LittleEndian.PutUint32(iterLE[:], uint32(i))
		h.Reset()
		h.Write(iterLE[:])
		h.Write(digest)
		digest = h.Sum(digest[:0])
	}
	binary.LittleEndian.PutUint32(iterLE[:], 0)
	h.Reset()
	h.Write(digest)
	h.Write(iterLE[:])
	hFinal := h.Sum(nil)
	clear(digest)
	defer clear(hFinal)
	var buf36 [64]byte
	var buf5C [64]byte
	for i := range buf36 {
		buf36[i] = 0x36
		buf5C[i] = 0x5C
	}
	for i := range hFinal {
		buf36[i] ^= hFinal[i]
		buf5C[i] ^= hFinal[i]
	}
	x1 := sha1.Sum(buf36[:])
	x2 := sha1.Sum(buf5C[:])
	clear(buf36[:])
	clear(buf5C[:])
	var x3 [40]byte
	copy(x3[:20], x1[:])
	copy(x3[20:], x2[:])
	clear(x1[:])
	clear(x2[:])
	out := make([]byte, keyLen)
	copy(out, x3[:keyLen])
	clear(x3[:])
	return out, nil
}

// padOrTruncate 将字节切片截断或以指定填充字节补齐到目标长度
// 入参: src 源字节切片, size 目标长度, pad 补齐填充字节
// 返回: []byte 定长结果字节切片
func padOrTruncate(src []byte, size int, pad byte) []byte {
	out := make([]byte, size)
	n := copy(out, src)
	for i := n; i < size; i++ {
		out[i] = pad
	}
	return out
}

// padToBlock 将字节切片按blockSize向上零填充对齐
// 入参: src 源字节切片, blockSize 分组字节大小
// 返回: []byte 块对齐后的字节切片
func padToBlock(src []byte, blockSize int) []byte {
	n := ((len(src) + blockSize - 1) / blockSize) * blockSize
	if n == 0 {
		n = blockSize
	}
	out := make([]byte, n)
	copy(out, src)
	return out
}

// agileEncryptBlockWithAlg 按指定对称算法与CBC/CFB模式加密对齐块明文
// 入参: alg 对称加密算法名, keyBits 密钥位宽, key 对称密钥, iv 初始化向量, chaining 分组链接模式, src 对齐的明文字节切片
// 返回: []byte 加密后的密文字节切片, error 加密或参数错误
func agileEncryptBlockWithAlg(alg string, keyBits int, key, iv []byte, chaining string, src []byte) ([]byte, error) {
	block, err := newAgileCipherBlock(alg, key, keyBits)
	if err != nil {
		return nil, err
	}
	bs := block.BlockSize()
	if len(src) == 0 || len(src)%bs != 0 || len(iv) < bs {
		return nil, ErrUnsupportedFormat
	}
	dst := make([]byte, len(src))
	if strings.TrimSpace(chaining) == "ChainingModeCFB" {
		aesCFB8Encrypt(block, iv[:bs], dst, src)
	} else {
		cipher.NewCBCEncrypter(block, iv[:bs]).CryptBlocks(dst, src)
	}
	return dst, nil
}

// agileEncryptBlock 按CBC或CFB模式加密对齐块明文
// 入参: key AES密钥, iv 初始化向量, chaining 分组链接模式, src 对齐的明文字节切片
// 返回: []byte 加密后的密文字节切片, error 加密或参数错误
func agileEncryptBlock(key, iv []byte, chaining string, src []byte) ([]byte, error) {
	return agileEncryptBlockWithAlg("AES", len(key)*8, key, iv, chaining, src)
}

// agileDecryptBlockWithAlg 按指定对称算法与CBC/CFB模式解密对齐块密文
// 入参: alg 对称加密算法名, keyBits 密钥位宽, key 对称密钥, iv 初始化向量, chaining 分组链接模式, src 对齐的密文字节切片
// 返回: []byte 解密后的明文字节切片, error 解密或参数错误
func agileDecryptBlockWithAlg(alg string, keyBits int, key, iv []byte, chaining string, src []byte) ([]byte, error) {
	block, err := newAgileCipherBlock(alg, key, keyBits)
	if err != nil {
		return nil, err
	}
	bs := block.BlockSize()
	if len(src) == 0 || len(src)%bs != 0 || len(iv) < bs {
		return nil, ErrUnsupportedFormat
	}
	dst := make([]byte, len(src))
	if strings.TrimSpace(chaining) == "ChainingModeCFB" {
		aesCFB8Decrypt(block, iv[:bs], dst, src)
	} else {
		cipher.NewCBCDecrypter(block, iv[:bs]).CryptBlocks(dst, src)
	}
	return dst, nil
}

// aesECBEncrypt 逐块执行ECB加密
// 入参: block 分组密码器, dst 目标密文切片, src 源明文切片
func aesECBEncrypt(block cipher.Block, dst, src []byte) {
	bs := block.BlockSize()
	for i := 0; i+bs <= len(src); i += bs {
		block.Encrypt(dst[i:i+bs], src[i:i+bs])
	}
}

// aesECBDecrypt 逐块执行ECB解密
// 入参: block 分组密码器, dst 目标明文切片, src 源密文切片
func aesECBDecrypt(block cipher.Block, dst, src []byte) {
	bs := block.BlockSize()
	for i := 0; i+bs <= len(src); i += bs {
		block.Decrypt(dst[i:i+bs], src[i:i+bs])
	}
}

// aesCFB8Encrypt 按NIST SP 800-38A规范执行8位CFB模式加密（支持8字节与16字节分组密码）
// 入参: block 分组密码器, iv 初始化向量, dst 目标密文切片, src 源明文切片
func aesCFB8Encrypt(block cipher.Block, iv, dst, src []byte) {
	bs := block.BlockSize()
	var srBuf [aes.BlockSize]byte
	var outBuf [aes.BlockSize]byte
	sr := srBuf[:bs]
	out := outBuf[:bs]
	copy(sr, iv)
	for i := range src {
		block.Encrypt(out, sr)
		c := src[i] ^ out[0]
		dst[i] = c
		copy(sr[:bs-1], sr[1:])
		sr[bs-1] = c
	}
	clear(srBuf[:])
	clear(outBuf[:])
}

// aesCFB8Decrypt 按NIST SP 800-38A规范执行8位CFB模式解密并支持原位操作（支持8字节与16字节分组密码）
// 入参: block 分组密码器, iv 初始化向量, dst 目标明文切片, src 源明文切片
func aesCFB8Decrypt(block cipher.Block, iv, dst, src []byte) {
	bs := block.BlockSize()
	var srBuf [aes.BlockSize]byte
	var outBuf [aes.BlockSize]byte
	sr := srBuf[:bs]
	out := outBuf[:bs]
	copy(sr, iv)
	for i := range src {
		block.Encrypt(out, sr)
		c := src[i]
		dst[i] = c ^ out[0]
		copy(sr[:bs-1], sr[1:])
		sr[bs-1] = c
	}
	clear(srBuf[:])
	clear(outBuf[:])
}

// VerifyPassword 校验给定口令是否匹配当前ECMA-376保护哈希
// 入参: password 待校验口令字节切片
// 返回: bool 口令是否匹配
func (p ProtectionHash) VerifyPassword(password []byte) bool {
	ok, err := p.VerifyPasswordContext(context.Background(), password)
	return err == nil && ok
}

// VerifyPasswordContext 携带上下文校验给定口令是否匹配当前ECMA-376保护哈希
// 入参: ctx 取消上下文, password 待校验口令字节切片
// 返回: bool 口令是否匹配, error 超限、不支持算法或取消错误
func (p ProtectionHash) VerifyPasswordContext(ctx context.Context, password []byte) (bool, error) {
	return verifyProtectionPasswordContext(ctx, password, p)
}

// VerifyPasswordContextWithLimits 携带上下文与容器限额校验给定口令是否匹配当前ECMA-376保护哈希
// 入参: ctx 取消上下文, password 待校验口令字节切片, limits 容器安全限额配置
// 返回: bool 口令是否匹配, error 超限、不支持算法或取消错误
func (p ProtectionHash) VerifyPasswordContextWithLimits(ctx context.Context, password []byte, limits ContainerLimits) (bool, error) {
	return verifyProtectionPasswordContextWithLimits(ctx, password, p, limits)
}

// Error 返回IRM保护错误文本
// 返回: string 错误描述文本
func (e *irmProtectedError) Error() string {
	return ErrIRMProtected.Error()
}

// Unwrap 返回底层预定义错误ErrIRMProtected以支持errors.Is匹配
// 返回: error 底层预定义错误
func (e *irmProtectedError) Unwrap() error {
	return ErrIRMProtected
}

// xorKeyStream 使用RC4伪随机生成算法(PRGA)对字节切片执行异或加解密
// 入参: dst 目标输出切片, src 源输入切片
func (c *rc4Cipher) xorKeyStream(dst, src []byte) {
	i, j := c.i, c.j
	for k, v := range src {
		i++
		si := c.s[i]
		j += si
		sj := c.s[j]
		c.s[i], c.s[j] = sj, si
		dst[k] = v ^ c.s[si+sj]
	}
	c.i, c.j = i, j
}

// reset 清零RC4流密码S-box状态数组与内部索引
func (c *rc4Cipher) reset() {
	clear(c.s[:])
	c.i = 0
	c.j = 0
}

// BlockSize 返回RC2分组密码固定8字节分组长度
// 返回: int 分组字节长度(8)
func (c *rc2Cipher) BlockSize() int {
	return 8
}

// Encrypt 按RFC 2268执行单个8字节RC2分组加密
// 入参: dst 目标密文切片, src 源明文切片
func (c *rc2Cipher) Encrypt(dst, src []byte) {
	r0 := binary.LittleEndian.Uint16(src[0:2])
	r1 := binary.LittleEndian.Uint16(src[2:4])
	r2 := binary.LittleEndian.Uint16(src[4:6])
	r3 := binary.LittleEndian.Uint16(src[6:8])
	k := &c.xkey
	j := 0
	mix := func(rounds int) {
		for n := 0; n < rounds; n++ {
			r0 = bits.RotateLeft16(r0+k[j]+(r3&r2)+(^r3&r1), 1)
			r1 = bits.RotateLeft16(r1+k[j+1]+(r0&r3)+(^r0&r2), 2)
			r2 = bits.RotateLeft16(r2+k[j+2]+(r1&r0)+(^r1&r3), 3)
			r3 = bits.RotateLeft16(r3+k[j+3]+(r2&r1)+(^r2&r0), 5)
			j += 4
		}
	}
	mash := func() {
		r0 += k[r3&63]
		r1 += k[r0&63]
		r2 += k[r1&63]
		r3 += k[r2&63]
	}
	mix(5)
	mash()
	mix(6)
	mash()
	mix(5)
	binary.LittleEndian.PutUint16(dst[0:2], r0)
	binary.LittleEndian.PutUint16(dst[2:4], r1)
	binary.LittleEndian.PutUint16(dst[4:6], r2)
	binary.LittleEndian.PutUint16(dst[6:8], r3)
}

// Decrypt 按RFC 2268执行单个8字节RC2分组解密
// 入参: dst 目标明文切片, src 源密文切片
func (c *rc2Cipher) Decrypt(dst, src []byte) {
	r0 := binary.LittleEndian.Uint16(src[0:2])
	r1 := binary.LittleEndian.Uint16(src[2:4])
	r2 := binary.LittleEndian.Uint16(src[4:6])
	r3 := binary.LittleEndian.Uint16(src[6:8])
	k := &c.xkey
	j := 63
	rmix := func(rounds int) {
		for n := 0; n < rounds; n++ {
			r3 = bits.RotateLeft16(r3, -5) - k[j] - (r2 & r1) - (^r2 & r0)
			j--
			r2 = bits.RotateLeft16(r2, -3) - k[j] - (r1 & r0) - (^r1 & r3)
			j--
			r1 = bits.RotateLeft16(r1, -2) - k[j] - (r0 & r3) - (^r0 & r2)
			j--
			r0 = bits.RotateLeft16(r0, -1) - k[j] - (r3 & r2) - (^r3 & r1)
			j--
		}
	}
	rmash := func() {
		r3 -= k[r2&63]
		r2 -= k[r1&63]
		r1 -= k[r0&63]
		r0 -= k[r3&63]
	}
	rmix(5)
	rmash()
	rmix(6)
	rmash()
	rmix(5)
	binary.LittleEndian.PutUint16(dst[0:2], r0)
	binary.LittleEndian.PutUint16(dst[2:4], r1)
	binary.LittleEndian.PutUint16(dst[4:6], r2)
	binary.LittleEndian.PutUint16(dst[6:8], r3)
}

// Seek 支持重置流式Standard AES-ECB加密读取器至开头或查询当前位置
// 入参: offset 相对偏移量, whence 基准位置模式
// 返回: int64 新的读取位置, error 不支持或越界定位错误
func (r *standardEncryptStreamReader) Seek(offset int64, whence int) (int64, error) {
	var target int64
	switch whence {
	case io.SeekStart:
		target = offset
	case io.SeekCurrent:
		target = r.pos + offset
	case io.SeekEnd:
		target = r.totalSize + offset
	default:
		return 0, fmt.Errorf("%w: invalid whence", ErrInvalidArgument)
	}
	if target < 0 {
		return 0, fmt.Errorf("%w: negative seek position", ErrInvalidArgument)
	}
	if target == 0 {
		if r.pos == 0 && r.plainRead == 0 {
			return 0, nil
		}
		seeker, ok := r.plain.(io.Seeker)
		if !ok {
			return 0, fmt.Errorf("%w: source reader does not support seek", ErrInvalidArgument)
		}
		if _, err := seeker.Seek(0, io.SeekStart); err != nil {
			return 0, err
		}
		clear(r.buf[:])
		r.pos = 0
		r.plainRead = 0
		r.bufStart = 0
		r.bufLen = 0
		return 0, nil
	}
	if target == r.pos {
		return r.pos, nil
	}
	return 0, fmt.Errorf("%w: unsupported random seek on standard encrypt stream", ErrInvalidArgument)
}

// Read 流式输出8字节明文长度头与4KB分块AES-ECB密文
// 入参: p 目标接收缓冲区
// 返回: int 实际读取字节数, error 读取、EOF或取消错误
func (r *standardEncryptStreamReader) Read(p []byte) (int, error) {
	if len(p) == 0 {
		return 0, nil
	}
	if r.pos >= r.totalSize {
		return 0, io.EOF
	}
	done := 0
	for done < len(p) && r.pos < r.totalSize {
		if r.ctx != nil {
			if err := r.ctx.Err(); err != nil {
				clear(r.buf[:])
				r.bufLen = 0
				return done, err
			}
		}
		if r.pos < 8 {
			var hdr [8]byte
			binary.LittleEndian.PutUint64(hdr[:], uint64(r.plainSize))
			n := copy(p[done:], hdr[int(r.pos):])
			done += n
			r.pos += int64(n)
			continue
		}
		if r.pos < r.bufStart || r.pos >= r.bufStart+int64(r.bufLen) {
			remPlain := r.plainSize - r.plainRead
			if remPlain <= 0 {
				break
			}
			segPlain := int(min(int64(offCryptoSegmentSize), remPlain))
			if _, err := io.ReadFull(r.plain, r.buf[:segPlain]); err != nil {
				clear(r.buf[:])
				r.bufLen = 0
				return done, err
			}
			paddedLen := (segPlain + 15) &^ 15
			if paddedLen > segPlain {
				clear(r.buf[segPlain:paddedLen])
			}
			aesECBEncrypt(r.block, r.buf[:paddedLen], r.buf[:paddedLen])
			r.bufStart = r.pos
			r.bufLen = paddedLen
			r.plainRead += int64(segPlain)
		}
		off := int(r.pos - r.bufStart)
		n := copy(p[done:], r.buf[off:r.bufLen])
		done += n
		r.pos += int64(n)
	}
	if done == 0 && r.pos >= r.totalSize {
		return 0, io.EOF
	}
	return done, nil
}

// Write 在透传写入底层io.Writer前检查上下文取消状态
// 入参: p 待写入字节切片
// 返回: int 实际写入字节数, error 写入或取消错误
func (w *cryptoCtxWriter) Write(p []byte) (int, error) {
	if w.ctx != nil {
		if err := w.ctx.Err(); err != nil {
			return 0, err
		}
	}
	return w.w.Write(p)
}

// acquireHash 从实例对象池借出或新建Agile段IV派生用hash.Hash
// 返回: hash.Hash 哈希实例
func (r *decryptSegmentReaderAt) acquireHash() hash.Hash {
	if v := r.hashPool.Get(); v != nil {
		return v.(hash.Hash)
	}
	return r.hashNew()
}

// releaseHash 重置并将Agile段IV派生用hash.Hash归还实例对象池
// 入参: h 待归还的哈希实例
func (r *decryptSegmentReaderAt) releaseHash(h hash.Hash) {
	if h != nil {
		h.Reset()
		r.hashPool.Put(h)
	}
}

// ReadAt 按4KB分段按需解密并支持高并发任意偏移随机读取、跨段合并批读与精确明文截断
// 入参: p 目标接收缓冲区, off 明文读取起始偏移
// 返回: int 实际读取字节数, error 读取或EOF错误
func (r *decryptSegmentReaderAt) ReadAt(p []byte, off int64) (int, error) {
	if off < 0 {
		return 0, fmt.Errorf("%w: negative offset", ErrInvalidArgument)
	}
	if len(p) == 0 {
		return 0, nil
	}
	if off >= r.plainSize {
		return 0, io.EOF
	}
	want := len(p)
	eof := false
	if int64(want) > r.plainSize-off {
		want = int(r.plainSize - off)
		eof = true
	}
	firstSeg := uint32(off / offCryptoSegmentSize)
	lastSeg := uint32((off + int64(want) - 1) / offCryptoSegmentSize)
	var done int
	var err error
	if lastSeg > firstSeg {
		done, err = r.readMultiSegments(p[:want], off)
	} else {
		segOff := int(off % offCryptoSegmentSize)
		done, err = r.copyFromSegment(p[:want], firstSeg, segOff)
	}
	if err != nil {
		return done, err
	}
	if eof {
		return done, io.EOF
	}
	return done, nil
}

// readMultiSegments 对跨多4KB分段读请求优先命中缓存前缀，并将连续未命中段合并为单次连续ReadAt批量解密
// 入参: dst 目标接收切片, off 明文读取起始偏移
// 返回: int 实际读取字节数, error 读取、关闭或截断错误
func (r *decryptSegmentReaderAt) readMultiSegments(dst []byte, off int64) (int, error) {
	done := 0
	want := len(dst)
	for done < want {
		cur := off + int64(done)
		startSeg := uint32(cur / offCryptoSegmentSize)
		endSeg := uint32((off + int64(want) - 1) / offCryptoSegmentSize)
		if endSeg-startSeg+1 > offCryptoBatchSegs {
			endSeg = startSeg + offCryptoBatchSegs - 1
		}
		var saltStack [64]byte
		var saltCopy []byte
		var rc2Copy rc2Cipher
		isRC2 := false
		var blk cipher.Block
		bs := r.blockSize
		r.mu.Lock()
		if r.closed || r.block == nil {
			r.mu.Unlock()
			return done, os.ErrClosed
		}
		hitCached := false
		for done < want {
			cPos := off + int64(done)
			sIdx := uint32(cPos / offCryptoSegmentSize)
			if sIdx > endSeg {
				break
			}
			sOff := int(cPos % offCryptoSegmentSize)
			found := -1
			for i := range r.cache {
				if r.cache[i].valid && r.cache[i].segIdx == sIdx {
					found = i
					break
				}
			}
			if found < 0 {
				break
			}
			hitCached = true
			r.tick++
			r.cache[found].tick = r.tick
			data := r.cache[found].data
			if sOff >= len(data) {
				r.mu.Unlock()
				return done, io.ErrUnexpectedEOF
			}
			done += copy(dst[done:want], data[sOff:])
		}
		if done >= want {
			r.mu.Unlock()
			return done, nil
		}
		if hitCached {
			r.mu.Unlock()
			continue
		}
		missStart := startSeg
		missEnd := missStart
		for seg := missStart + 1; seg <= endSeg; seg++ {
			cached := false
			for i := range r.cache {
				if r.cache[i].valid && r.cache[i].segIdx == seg {
					cached = true
					break
				}
			}
			if cached {
				break
			}
			missEnd = seg
		}
		if missEnd == missStart {
			r.mu.Unlock()
			n, err := r.copyFromSegment(dst[done:want], missStart, int(cur%offCryptoSegmentSize))
			done += n
			if err != nil {
				return done, err
			}
			continue
		}
		blk = r.block
		if rc2, ok := blk.(*rc2Cipher); ok {
			rc2Copy = *rc2
			blk = &rc2Copy
			isRC2 = true
		}
		if r.agile {
			if len(r.salt) <= len(saltStack) {
				saltCopy = saltStack[:len(r.salt)]
				copy(saltCopy, r.salt)
			} else {
				saltCopy = bytes.Clone(r.salt)
			}
		}
		r.mu.Unlock()
		segCount := int(missEnd - missStart + 1)
		lastSegStart := int64(missEnd) * offCryptoSegmentSize
		lastSegPlain := int(min(int64(offCryptoSegmentSize), r.plainSize-lastSegStart))
		lastPadded := ((lastSegPlain + bs - 1) / bs) * bs
		totalPadded := (segCount-1)*offCryptoSegmentSize + lastPadded
		pkgOff := 8 + int64(missStart)*offCryptoSegmentSize
		if pkgOff+int64(totalPadded) > r.pkgSize {
			clear(saltCopy)
			if isRC2 {
				clear(rc2Copy.xkey[:])
			}
			return done, io.ErrUnexpectedEOF
		}
		batchPtr := cryptoBatch64KPool.Get().(*[offCryptoBatchSize]byte)
		batch := batchPtr[:totalPadded]
		n, rerr := r.pkg.ReadAt(batch, pkgOff)
		if (rerr != nil && (!errors.Is(rerr, io.EOF) || n < totalPadded)) || n < totalPadded {
			clear(batch)
			cryptoBatch64KPool.Put(batchPtr)
			clear(saltCopy)
			if isRC2 {
				clear(rc2Copy.xkey[:])
			}
			if rerr != nil && !errors.Is(rerr, io.EOF) {
				return done, rerr
			}
			return done, io.ErrUnexpectedEOF
		}
		var h hash.Hash
		if r.agile {
			h = r.acquireHash()
		}
		isCFB := r.agile && strings.TrimSpace(r.chaining) == "ChainingModeCFB"
		var ivStack [aes.BlockSize]byte
		var ivSlice []byte
		if r.agile {
			if bs <= len(ivStack) {
				ivSlice = ivStack[:bs]
			} else {
				ivSlice = make([]byte, bs)
			}
		}
		var idxLE [4]byte
		var sumBuf [64]byte
		var lastRaw *[offCryptoSegmentSize]byte
		var lastPlainLen int
		for s := 0; s < segCount && done < want; s++ {
			segIdx := missStart + uint32(s)
			segStart := int64(segIdx) * offCryptoSegmentSize
			segPlain := int(min(int64(offCryptoSegmentSize), r.plainSize-segStart))
			segPadded := offCryptoSegmentSize
			if s == segCount-1 {
				segPadded = lastPadded
			}
			segBuf := batch[s*offCryptoSegmentSize : s*offCryptoSegmentSize+segPadded]
			if r.agile {
				binary.LittleEndian.PutUint32(idxLE[:], segIdx)
				iv := agileDeriveIVInto(h, saltCopy, idxLE[:], ivSlice, sumBuf[:0])
				if isCFB {
					aesCFB8Decrypt(blk, iv, segBuf, segBuf)
				} else {
					cipher.NewCBCDecrypter(blk, iv).CryptBlocks(segBuf, segBuf)
				}
			} else {
				aesECBDecrypt(blk, segBuf, segBuf)
			}
			segOff := int((off + int64(done)) - segStart)
			if segOff < 0 || segOff >= segPlain {
				clear(ivSlice)
				clear(sumBuf[:])
				r.releaseHash(h)
				clear(batch)
				cryptoBatch64KPool.Put(batchPtr)
				clear(saltCopy)
				if isRC2 {
					clear(rc2Copy.xkey[:])
				}
				return done, io.ErrUnexpectedEOF
			}
			done += copy(dst[done:want], segBuf[segOff:segPlain])
			if s == segCount-1 {
				lastRaw = cryptoSeg4KPool.Get().(*[offCryptoSegmentSize]byte)
				copy(lastRaw[:segPlain], segBuf[:segPlain])
				lastPlainLen = segPlain
			}
		}
		clear(ivSlice)
		clear(sumBuf[:])
		r.releaseHash(h)
		clear(batch)
		cryptoBatch64KPool.Put(batchPtr)
		clear(saltCopy)
		if isRC2 {
			clear(rc2Copy.xkey[:])
		}
		if lastRaw != nil {
			r.insertCacheSlot(missEnd, lastRaw, lastPlainLen)
		}
	}
	return done, nil
}

// insertCacheSlot 将新解密的4KB分段放入LRU缓存并将被淘汰或重复槽位底层缓冲清零归还对象池
// 入参: segIdx 分段索引, raw 池化4KB明文数组指针, plainLen 有效明文字节长度
func (r *decryptSegmentReaderAt) insertCacheSlot(segIdx uint32, raw *[offCryptoSegmentSize]byte, plainLen int) {
	var oldRaw *[offCryptoSegmentSize]byte
	r.mu.Lock()
	if r.closed {
		r.mu.Unlock()
		clear(raw[:])
		cryptoSeg4KPool.Put(raw)
		return
	}
	r.tick++
	oldestIdx := 0
	oldestTick := ^uint64(0)
	exists := false
	for i := range r.cache {
		if r.cache[i].valid && r.cache[i].segIdx == segIdx {
			r.cache[i].tick = r.tick
			exists = true
			break
		}
		if !r.cache[i].valid {
			oldestIdx = i
			oldestTick = 0
		} else if r.cache[i].tick < oldestTick {
			oldestTick = r.cache[i].tick
			oldestIdx = i
		}
	}
	if !exists {
		oldRaw = r.cache[oldestIdx].raw
		if oldRaw == nil && cap(r.cache[oldestIdx].data) > 0 {
			clear(r.cache[oldestIdx].data[:cap(r.cache[oldestIdx].data)])
		}
		r.cache[oldestIdx] = segmentCacheSlot{
			segIdx: segIdx,
			valid:  true,
			tick:   r.tick,
			data:   raw[:plainLen],
			raw:    raw,
		}
	} else {
		oldRaw = raw
	}
	r.mu.Unlock()
	if oldRaw != nil {
		clear(oldRaw[:])
		cryptoSeg4KPool.Put(oldRaw)
	}
}

// Close 清零解密分段缓存中的明文缓冲、盐值与分组密码密钥状态并标记读取器已关闭
// 返回: error 关闭错误（恒为nil）
func (r *decryptSegmentReaderAt) Close() error {
	if r == nil {
		return nil
	}
	var toRelease [offCryptoCacheSlots]*[offCryptoSegmentSize]byte
	relCnt := 0
	r.mu.Lock()
	if r.closed {
		r.mu.Unlock()
		return nil
	}
	r.closed = true
	if rc2, ok := r.block.(*rc2Cipher); ok {
		clear(rc2.xkey[:])
	}
	r.block = nil
	clear(r.salt)
	r.salt = nil
	for i := range r.cache {
		if r.cache[i].raw != nil {
			toRelease[relCnt] = r.cache[i].raw
			relCnt++
		} else if cap(r.cache[i].data) > 0 {
			clear(r.cache[i].data[:cap(r.cache[i].data)])
		}
		r.cache[i] = segmentCacheSlot{}
	}
	r.mu.Unlock()
	for i := 0; i < relCnt; i++ {
		clear(toRelease[i][:])
		cryptoSeg4KPool.Put(toRelease[i])
	}
	return nil
}

// copyFromSegment 先短锁查缓存，未命中时在锁外派生IV并执行底层I/O与分组解密后再短锁更新LRU槽位
// 入参: dst 目标接收切片, segIdx 4KB分段索引, segOff 段内字节偏移
// 返回: int 实际拷贝字节数, error 读取或截断错误
func (r *decryptSegmentReaderAt) copyFromSegment(dst []byte, segIdx uint32, segOff int) (int, error) {
	r.mu.Lock()
	if r.closed || r.block == nil {
		r.mu.Unlock()
		return 0, os.ErrClosed
	}
	for i := range r.cache {
		if r.cache[i].valid && r.cache[i].segIdx == segIdx {
			r.tick++
			r.cache[i].tick = r.tick
			data := r.cache[i].data
			if segOff >= len(data) {
				r.mu.Unlock()
				return 0, io.ErrUnexpectedEOF
			}
			n := copy(dst, data[segOff:])
			r.mu.Unlock()
			return n, nil
		}
	}
	bs := r.blockSize
	blk := r.block
	var rc2Copy rc2Cipher
	isRC2 := false
	if rc2, ok := blk.(*rc2Cipher); ok {
		rc2Copy = *rc2
		blk = &rc2Copy
		isRC2 = true
	}
	var saltStack [64]byte
	var saltCopy []byte
	if r.agile {
		if len(r.salt) <= len(saltStack) {
			saltCopy = saltStack[:len(r.salt)]
			copy(saltCopy, r.salt)
		} else {
			saltCopy = bytes.Clone(r.salt)
		}
	}
	r.mu.Unlock()
	if isRC2 {
		defer clear(rc2Copy.xkey[:])
	}
	if len(saltCopy) > 0 {
		defer clear(saltCopy)
	}
	segStart := int64(segIdx) * offCryptoSegmentSize
	segPlain := int(min(int64(offCryptoSegmentSize), r.plainSize-segStart))
	paddedLen := ((segPlain + bs - 1) / bs) * bs
	pkgOff := 8 + segStart
	if pkgOff+int64(paddedLen) > r.pkgSize {
		return 0, io.ErrUnexpectedEOF
	}
	raw := cryptoSeg4KPool.Get().(*[offCryptoSegmentSize]byte)
	buf := raw[:paddedLen]
	n, err := r.pkg.ReadAt(buf, pkgOff)
	if err != nil && (!errors.Is(err, io.EOF) || n < paddedLen) {
		clear(buf)
		cryptoSeg4KPool.Put(raw)
		return 0, err
	}
	if n < paddedLen {
		clear(buf)
		cryptoSeg4KPool.Put(raw)
		return 0, io.ErrUnexpectedEOF
	}
	if r.agile {
		var idxLE [4]byte
		var ivStack [aes.BlockSize]byte
		var sumBuf [64]byte
		var ivSlice []byte
		if bs <= len(ivStack) {
			ivSlice = ivStack[:bs]
		} else {
			ivSlice = make([]byte, bs)
		}
		binary.LittleEndian.PutUint32(idxLE[:], segIdx)
		h := r.acquireHash()
		iv := agileDeriveIVInto(h, saltCopy, idxLE[:], ivSlice, sumBuf[:0])
		r.releaseHash(h)
		if strings.TrimSpace(r.chaining) == "ChainingModeCFB" {
			aesCFB8Decrypt(blk, iv, buf, buf)
		} else {
			cipher.NewCBCDecrypter(blk, iv).CryptBlocks(buf, buf)
		}
		clear(ivSlice)
		clear(sumBuf[:])
	} else {
		aesECBDecrypt(blk, buf, buf)
	}
	if segPlain < len(buf) {
		clear(buf[segPlain:])
	}
	segData := buf[:segPlain]
	if segOff >= len(segData) {
		clear(raw[:])
		cryptoSeg4KPool.Put(raw)
		return 0, io.ErrUnexpectedEOF
	}
	copied := copy(dst, segData[segOff:])
	r.insertCacheSlot(segIdx, raw, segPlain)
	return copied, nil
}

// ReadAt 按512B/1024B RC4分段按需随机解密并支持并发读取与精确明文截断
// 入参: p 目标接收缓冲区, off 明文读取起始偏移
// 返回: int 实际读取字节数, error 读取或EOF错误
func (r *decryptRC4ReaderAt) ReadAt(p []byte, off int64) (int, error) {
	if off < 0 {
		return 0, fmt.Errorf("%w: negative offset", ErrInvalidArgument)
	}
	if len(p) == 0 {
		return 0, nil
	}
	if off >= r.plainSize {
		return 0, io.EOF
	}
	want := len(p)
	eof := false
	if int64(want) > r.plainSize-off {
		want = int(r.plainSize - off)
		eof = true
	}
	done := 0
	bs := int64(r.blockSize)
	for done < want {
		cur := off + int64(done)
		blkIdx := uint32(cur / bs)
		blkOff := int(cur % bs)
		n, err := r.copyFromBlock(p[done:want], blkIdx, blkOff)
		done += n
		if err != nil {
			return done, err
		}
	}
	if eof {
		return done, io.EOF
	}
	return done, nil
}

// Close 清零RC4基础派生密钥与分段解密明文缓存并标记读取器已关闭
// 返回: error 关闭错误（恒为nil）
func (r *decryptRC4ReaderAt) Close() error {
	if r == nil {
		return nil
	}
	r.mu.Lock()
	defer r.mu.Unlock()
	if r.closed {
		return nil
	}
	r.closed = true
	clear(r.baseKey)
	r.baseKey = nil
	for i := range r.cache {
		if cap(r.cache[i].data) > 0 {
			clear(r.cache[i].data[:cap(r.cache[i].data)])
		}
		r.cache[i] = segmentCacheSlot{}
	}
	return nil
}

// copyFromBlock 先短锁查缓存，未命中时无锁派生块密钥解密RC4段后再短锁更新LRU槽位
// 入参: dst 目标接收切片, blkIdx RC4分段索引, blkOff 段内字节偏移
// 返回: int 实际拷贝字节数, error 读取或截断错误
func (r *decryptRC4ReaderAt) copyFromBlock(dst []byte, blkIdx uint32, blkOff int) (int, error) {
	r.mu.Lock()
	if r.closed {
		r.mu.Unlock()
		return 0, os.ErrClosed
	}
	for i := range r.cache {
		if r.cache[i].valid && r.cache[i].segIdx == blkIdx {
			r.tick++
			r.cache[i].tick = r.tick
			data := r.cache[i].data
			if blkOff >= len(data) {
				r.mu.Unlock()
				return 0, io.ErrUnexpectedEOF
			}
			n := copy(dst, data[blkOff:])
			r.mu.Unlock()
			return n, nil
		}
	}
	var baseBuf [20]byte
	baseLen := copy(baseBuf[:], r.baseKey)
	r.mu.Unlock()
	defer clear(baseBuf[:])
	bs := int64(r.blockSize)
	blkStart := int64(blkIdx) * bs
	blkPlain := int(min(bs, r.plainSize-blkStart))
	pkgOff := 8 + blkStart
	if pkgOff+int64(blkPlain) > r.pkgSize {
		return 0, io.ErrUnexpectedEOF
	}
	buf := make([]byte, blkPlain)
	n, err := r.pkg.ReadAt(buf, pkgOff)
	if err != nil && (!errors.Is(err, io.EOF) || n < blkPlain) {
		return 0, err
	}
	if n < blkPlain {
		return 0, io.ErrUnexpectedEOF
	}
	var key []byte
	if r.binaryRC4 {
		key = binaryRC4DeriveKey(baseBuf[:baseLen], blkIdx)
	} else {
		key = rc4CryptoAPIDeriveKey(baseBuf[:baseLen], blkIdx, r.keyBits)
	}
	rc4c := newRC4Cipher(key)
	clear(key)
	rc4c.xorKeyStream(buf, buf)
	rc4c.reset()
	if blkOff >= len(buf) {
		clear(buf)
		return 0, io.ErrUnexpectedEOF
	}
	copied := copy(dst, buf[blkOff:])
	r.mu.Lock()
	if r.closed {
		r.mu.Unlock()
		clear(buf)
		return 0, os.ErrClosed
	}
	r.tick++
	oldestIdx := 0
	oldestTick := ^uint64(0)
	exists := false
	for i := range r.cache {
		if r.cache[i].valid && r.cache[i].segIdx == blkIdx {
			r.cache[i].tick = r.tick
			exists = true
			break
		}
		if !r.cache[i].valid {
			oldestIdx = i
			oldestTick = 0
		} else if r.cache[i].tick < oldestTick {
			oldestTick = r.cache[i].tick
			oldestIdx = i
		}
	}
	if !exists {
		if cap(r.cache[oldestIdx].data) > 0 {
			clear(r.cache[oldestIdx].data[:cap(r.cache[oldestIdx].data)])
		}
		r.cache[oldestIdx] = segmentCacheSlot{
			segIdx: blkIdx,
			valid:  true,
			tick:   r.tick,
			data:   buf,
		}
	} else {
		clear(buf)
	}
	r.mu.Unlock()
	return copied, nil
}

// reveal 按需还原独立临时明文字节副本供单次认证或派生消费，调用方使用完毕后应立即清零
// 返回: []byte 临时明文字节副本
func (s *sealedSecret) reveal() []byte {
	if s == nil {
		return nil
	}
	s.mu.Lock()
	defer s.mu.Unlock()
	if len(s.bufs.masked) == 0 || len(s.bufs.masked) != len(s.bufs.mask) {
		return nil
	}
	out := make([]byte, len(s.bufs.masked))
	for i := range out {
		out[i] = s.bufs.masked[i] ^ s.bufs.mask[i]
	}
	return out
}

// zero 显式立即擦除随机掩码与异或密文底层缓冲
func (s *sealedSecret) zero() {
	if s == nil {
		return
	}
	s.mu.Lock()
	clear(s.bufs.masked)
	clear(s.bufs.mask)
	s.bufs.masked = nil
	s.bufs.mask = nil
	s.mu.Unlock()
}
