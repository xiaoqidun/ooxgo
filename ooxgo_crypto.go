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
	"crypto/aes"
	"crypto/cipher"
	"crypto/hmac"
	"crypto/md5"
	"crypto/rand"
	"crypto/sha1"
	"crypto/sha256"
	"crypto/sha512"
	"crypto/subtle"
	"encoding/base64"
	"encoding/binary"
	"encoding/xml"
	"errors"
	"fmt"
	"hash"
	"io"
	"os"
	"strings"
	"sync"
	"unicode/utf16"
)

// MS-OFFCRYPTO规范版本、算法标志与分块缓存常量
const (
	offCryptoDefaultSpinCount    = 100000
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
)

// MS-OFFCRYPTO解密与容器探测导出哨兵错误
var (
	// ErrEncrypted 表示文档已加密且未提供有效口令
	ErrEncrypted = errors.New("ooxgo: document is encrypted")
	// ErrInvalidPassword 表示提供的解密口令不正确
	ErrInvalidPassword = errors.New("ooxgo: invalid password")
	// ErrUnsupportedFormat 表示不支持的容器或加密版本与算法
	ErrUnsupportedFormat = errors.New("ooxgo: unsupported format")
	// ErrIntegrity 表示加密文档的数据完整性校验失败
	ErrIntegrity = errors.New("ooxgo: encrypted package integrity check failed")
)

// MS-OFFCRYPTO Agile固定派生块密钥
var (
	agileBlockKeyVHI     = [8]byte{0xFE, 0xA7, 0xD2, 0x76, 0x3B, 0x4B, 0x9E, 0x79}
	agileBlockKeyVHV     = [8]byte{0xD7, 0xAA, 0x0F, 0x6D, 0x30, 0x61, 0x34, 0x4E}
	agileBlockKeyEKV     = [8]byte{0x14, 0x6E, 0x0B, 0xE7, 0xAB, 0xAC, 0xD0, 0xD6}
	agileBlockKeyHMACKey = [8]byte{0x5F, 0xB2, 0xAD, 0x01, 0x0C, 0xB9, 0xE1, 0xF6}
	agileBlockKeyHMACVal = [8]byte{0xA0, 0x67, 0x7F, 0x02, 0xB2, 0x2C, 0x84, 0x33}
)

// EncryptionOptions 配置OOXML文档MS-OFFCRYPTO加密写出参数
// Mode支持""/"agile"（默认，MS-OFFCRYPTO v4.4）与"standard"（MS-OFFCRYPTO v3.2/v4.2）
// Cipher支持""/"AES256"/"AES-256"（默认）、"AES192"/"AES-192"与"AES128"/"AES-128"
// Chaining用于Agile模式分组链接，支持""/"CBC"/"ChainingModeCBC"（默认）与"CFB"/"ChainingModeCFB"
// Hash支持Agile下的""/"SHA512"/"SHA-512"（默认）、"SHA384"/"SHA-384"、"SHA256"/"SHA-256"、"SHA1"/"SHA-1"，Standard模式仅支持""/"SHA1"/"SHA-1"
type EncryptionOptions struct {
	Password  []byte
	SpinCount int
	Mode      string
	Cipher    string
	Chaining  string
	Hash      string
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
	EncryptedHmacKey   string `xml:"encryptedHmacKey,attr"`
	EncryptedHmacValue string `xml:"encryptedHmacValue,attr"`
}

// agileKeyEncXML 映射单个密钥加密器外层节点
type agileKeyEncXML struct {
	URI          string                `xml:"uri,attr"`
	EncryptedKey *agileEncryptedKeyXML `xml:"encryptedKey"`
}

// agileEncryptedKeyXML 映射口令型密钥加密器参数与验证器密文
type agileEncryptedKeyXML struct {
	SpinCount                  int64  `xml:"spinCount,attr"`
	SaltSize                   int    `xml:"saltSize,attr"`
	BlockSize                  int    `xml:"blockSize,attr"`
	KeyBits                    int    `xml:"keyBits,attr"`
	HashSize                   int    `xml:"hashSize,attr"`
	CipherAlgorithm            string `xml:"cipherAlgorithm,attr"`
	CipherChaining             string `xml:"cipherChaining,attr"`
	HashAlgorithm              string `xml:"hashAlgorithm,attr"`
	SaltValue                  string `xml:"saltValue,attr"`
	EncryptedVerifierHashInput string `xml:"encryptedVerifierHashInput,attr"`
	EncryptedVerifierHashValue string `xml:"encryptedVerifierHashValue,attr"`
	EncryptedKeyValue          string `xml:"encryptedKeyValue,attr"`
}

// segmentCacheSlot 保存单个解密分段缓存槽
type segmentCacheSlot struct {
	segIdx uint32
	valid  bool
	tick   uint64
	data   []byte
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
	salt      []byte
	mu        sync.Mutex
	tick      uint64
	cache     [offCryptoCacheSlots]segmentCacheSlot
}

// decryptRC4ReaderAt 实现RC4 CryptoAPI(512B)与Binary RC4(1024B)按块随机解密io.ReaderAt
type decryptRC4ReaderAt struct {
	pkg       io.ReaderAt
	pkgSize   int64
	plainSize int64
	blockSize int
	deriveKey func(blockIdx uint32) []byte
	mu        sync.Mutex
	tick      uint64
	cache     [offCryptoCacheSlots]segmentCacheSlot
}

// rc4Cipher 保存纯Go栈友好RC4流密码状态表
type rc4Cipher struct {
	s    [256]byte
	i, j byte
}

// standardEncryptStreamReader 以固定4KB缓冲零临时文件流式输出Standard AES-ECB EncryptedPackage
type standardEncryptStreamReader struct {
	ctx       context.Context
	plain     io.ReadSeeker
	plainSize int64
	totalSize int64
	block     cipher.Block
	pos       int64
	plainRead int64
	bufStart  int64
	bufLen    int
	buf       [offCryptoSegmentSize]byte
}

// cryptoCtxWriter 封装io.Writer在每次写入前检查Context取消状态
type cryptoCtxWriter struct {
	ctx context.Context
	w   io.Writer
}

// isEncryptedCFB 探测输入是否为包含EncryptionInfo与EncryptedPackage流的MS-CFB加密文档
// 入参: r 随机读取器, size 输入字节总长度
// 返回: bool 是否为加密文档, error 读取或解析错误
func isEncryptedCFB(r io.ReaderAt, size int64) (bool, error) {
	if r == nil || size < 512 {
		return false, nil
	}
	var sig [8]byte
	if _, err := r.ReadAt(sig[:], 0); err != nil {
		return false, err
	}
	if !isCFBHeader(sig[:]) {
		return false, nil
	}
	cfb, err := openCFB(r, size)
	if err != nil {
		return false, err
	}
	_, hasInfo := cfb.lookupStream("EncryptionInfo")
	_, hasPkg := cfb.lookupStream("EncryptedPackage")
	return hasInfo && hasPkg, nil
}

// decryptOOXMLWithContext 携带Context解密MS-OFFCRYPTO加密文档并返回加密元数据与随机解密io.ReaderAt
// 入参: ctx 取消Context, r 加密文档随机读取器, size 加密文档字节总长度, password 解密口令字节切片, skipIntegrity 是否跳过完整性校验
// 返回: io.ReaderAt 明文随机解密读取器, int64 明文总字节数, *EncryptionInfo 加密元数据, error 解密、校验或取消错误
func decryptOOXMLWithContext(ctx context.Context, r io.ReaderAt, size int64, password []byte, skipIntegrity bool) (io.ReaderAt, int64, *EncryptionInfo, error) {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return nil, 0, nil, err
	}
	cfb, err := openCFB(r, size)
	if err != nil {
		return nil, 0, nil, err
	}
	encInfo, err := cfb.readStream("EncryptionInfo")
	if err != nil {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	pkgRA, pkgSize, err := cfb.openStreamReaderAt("EncryptedPackage")
	if err != nil {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	if len(encInfo) < 8 || pkgSize < 8 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	major := binary.LittleEndian.Uint16(encInfo[0:2])
	minor := binary.LittleEndian.Uint16(encInfo[2:4])
	switch {
	case major == 4 && minor == 4:
		return decryptAgileOOXML(ctx, encInfo[8:], pkgRA, pkgSize, password, skipIntegrity)
	case (major == 2 || major == 3 || major == 4) && minor == 2:
		if len(encInfo) < 12 {
			return nil, 0, nil, ErrUnsupportedFormat
		}
		flags := binary.LittleEndian.Uint32(encInfo[4:8])
		if flags&offCryptoFlagExternal != 0 {
			return nil, 0, nil, ErrUnsupportedFormat
		}
		hdrSize := int(binary.LittleEndian.Uint32(encInfo[8:12]))
		if hdrSize < 32 || 12+hdrSize > len(encInfo) {
			return nil, 0, nil, ErrUnsupportedFormat
		}
		algID := binary.LittleEndian.Uint32(encInfo[20:24])
		if algID == offCryptoAlgRC4 || (algID == 0 && flags&offCryptoFlagAES == 0 && flags&offCryptoFlagCryptoAPI != 0) {
			return decryptRC4CryptoAPIOOXML(ctx, encInfo, pkgRA, pkgSize, password)
		}
		return decryptStandardOOXML(ctx, encInfo, pkgRA, pkgSize, password)
	case major == 1 && minor == 1:
		return decryptBinaryRC4OOXML(encInfo, pkgRA, pkgSize, password)
	default:
		return nil, 0, nil, ErrUnsupportedFormat
	}
}

// encryptOOXMLStreamContext 携带Context以恒定内存流式加密任意大小明文流并封装为MS-CFB v3/v4写出
// 入参: ctx 取消Context, w 目标输出流, plain 可定位明文输入流, plainSize 明文总字节数, opts 加密参数配置
// 返回: error 加密、写出或取消错误
func encryptOOXMLStreamContext(ctx context.Context, w io.Writer, plain io.ReadSeeker, plainSize int64, opts EncryptionOptions) error {
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return err
	}
	if w == nil || plain == nil || plainSize < 0 {
		return ErrUnsupportedFormat
	}
	switch strings.ToLower(strings.TrimSpace(opts.Mode)) {
	case "", "agile":
		return encryptAgileOOXMLStreamContext(ctx, w, plain, plainSize, opts)
	case "standard":
		return encryptStandardOOXMLStreamContext(ctx, w, plain, plainSize, opts)
	default:
		return ErrUnsupportedFormat
	}
}

// encryptAgileOOXMLStreamContext 携带Context使用MS-OFFCRYPTO Agile Encryption(v4.4)流式4KB分块加密并写出CFB
// 入参: ctx 取消Context, w 目标输出流, plain 可定位明文输入流, plainSize 明文总字节数, opts 加密参数配置
// 返回: error 加密、写出或取消错误
func encryptAgileOOXMLStreamContext(ctx context.Context, w io.Writer, plain io.ReadSeeker, plainSize int64, opts EncryptionOptions) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	if opts.SpinCount < 0 {
		return ErrUnsupportedFormat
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
	var keyDataSalt [16]byte
	var keyEncSalt [16]byte
	secretKey := make([]byte, keyLen)
	var verifierInput [16]byte
	hmacKey := make([]byte, hashSize)
	defer clear(secretKey)
	defer clear(verifierInput[:])
	defer clear(hmacKey)
	if _, err := rand.Read(keyDataSalt[:]); err != nil {
		return err
	}
	if _, err := rand.Read(keyEncSalt[:]); err != nil {
		return err
	}
	if _, err := rand.Read(secretKey); err != nil {
		return err
	}
	if _, err := rand.Read(verifierInput[:]); err != nil {
		return err
	}
	if _, err := rand.Read(hmacKey); err != nil {
		return err
	}
	pwUTF16 := passwordToUTF16LE(opts.Password)
	defer clear(pwUTF16)
	hSpin, err := agileSpinHash(ctx, hashNew, keyEncSalt[:], pwUTF16, spinCount)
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
	block, err := aes.NewCipher(secretKey)
	if err != nil {
		return err
	}
	fullSegs := plainSize / offCryptoSegmentSize
	tailPlain := plainSize % offCryptoSegmentSize
	encPkgLen := int64(8) + fullSegs*offCryptoSegmentSize + ((tailPlain + 15) &^ 15)
	if _, err := plain.Seek(0, io.SeekStart); err != nil {
		return err
	}
	var memBuf *bytes.Buffer
	var tmpFile *os.File
	var pkgSink io.Writer
	if encPkgLen <= offCryptoStreamMemLimit {
		memBuf = bytes.NewBuffer(make([]byte, 0, int(encPkgLen)))
		pkgSink = memBuf
	} else {
		tmpFile, err = createTempFile("", "ooxgo-encpkg-*")
		if err != nil {
			memBuf = &bytes.Buffer{}
			pkgSink = memBuf
		} else {
			tmpPath := tmpFile.Name()
			defer func() {
				_ = tmpFile.Close()
				_ = os.Remove(tmpPath)
			}()
			pkgSink = tmpFile
		}
	}
	mac := hmac.New(hashNew, hmacKey)
	var szHdr [8]byte
	binary.LittleEndian.PutUint64(szHdr[:], uint64(plainSize))
	if _, err := pkgSink.Write(szHdr[:]); err != nil {
		return err
	}
	mac.Write(szHdr[:])
	var plainBuf [offCryptoSegmentSize]byte
	var cipherBuf [offCryptoSegmentSize]byte
	defer clear(plainBuf[:])
	defer clear(cipherBuf[:])
	rem := plainSize
	segIdx := uint32(0)
	for rem > 0 {
		if err := ctx.Err(); err != nil {
			return err
		}
		segPlain := int(min(int64(offCryptoSegmentSize), rem))
		if _, err := io.ReadFull(plain, plainBuf[:segPlain]); err != nil {
			return err
		}
		paddedLen := (segPlain + 15) &^ 15
		if paddedLen > segPlain {
			clear(plainBuf[segPlain:paddedLen])
		}
		var idxLE [4]byte
		binary.LittleEndian.PutUint32(idxLE[:], segIdx)
		iv := agileDeriveIV(hashNew, keyDataSalt[:], idxLE[:], aes.BlockSize)
		if chaining == "ChainingModeCFB" {
			aesCFB8Encrypt(block, iv, cipherBuf[:paddedLen], plainBuf[:paddedLen])
		} else {
			cipher.NewCBCEncrypter(block, iv).CryptBlocks(cipherBuf[:paddedLen], plainBuf[:paddedLen])
		}
		if _, err := pkgSink.Write(cipherBuf[:paddedLen]); err != nil {
			return err
		}
		mac.Write(cipherBuf[:paddedLen])
		rem -= int64(segPlain)
		segIdx++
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
	b64 := base64.StdEncoding.EncodeToString
	fmt.Fprintf(&xmlBuf,
		`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`+
			`<encryption xmlns="http://schemas.microsoft.com/office/2006/encryption" xmlns:p="http://schemas.microsoft.com/office/2006/keyEncryptor/password" xmlns:c="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate">`+
			`<keyData saltSize="16" blockSize="16" keyBits="%d" hashSize="%d" cipherAlgorithm="AES" cipherChaining="%s" hashAlgorithm="%s" saltValue="%s"/>`+
			`<dataIntegrity encryptedHmacKey="%s" encryptedHmacValue="%s"/>`+
			`<keyEncryptors><keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/password">`+
			`<p:encryptedKey spinCount="%d" saltSize="16" blockSize="16" keyBits="%d" hashSize="%d" cipherAlgorithm="AES" cipherChaining="%s" hashAlgorithm="%s" saltValue="%s" encryptedVerifierHashInput="%s" encryptedVerifierHashValue="%s" encryptedKeyValue="%s"/>`+
			`</keyEncryptor></keyEncryptors></encryption>`,
		keyBits,
		hashSize,
		chaining,
		hashAlg,
		b64(keyDataSalt[:]),
		b64(encHmacKey),
		b64(encHmacVal),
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

// encryptStandardOOXMLStreamContext 携带Context使用MS-OFFCRYPTO Standard Encryption(v3.2/v4.2 AES-ECB+SHA1)流式写出CFB
// 入参: ctx 取消Context, w 目标输出流, plain 可定位明文输入流, plainSize 明文总字节数, opts 加密参数配置
// 返回: error 加密、写出或取消错误
func encryptStandardOOXMLStreamContext(ctx context.Context, w io.Writer, plain io.ReadSeeker, plainSize int64, opts EncryptionOptions) error {
	if err := ctx.Err(); err != nil {
		return err
	}
	keyBits, algID, err := parseEncryptCipherBits(opts.Cipher)
	if err != nil {
		return err
	}
	if opts.Hash != "" {
		normHash := strings.ToUpper(strings.ReplaceAll(strings.TrimSpace(opts.Hash), "-", ""))
		if normHash != "SHA1" {
			return ErrUnsupportedFormat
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
	dst := w
	if ctx.Done() != nil {
		dst = &cryptoCtxWriter{ctx: ctx, w: w}
	}
	return writeCFBStream(dst, []cfbWriteStreamSource{
		{name: "EncryptionInfo", data: infoBuf.Bytes(), size: int64(infoBuf.Len())},
		{name: "EncryptedPackage", reader: encReader, size: encPkgSize},
	})
}

// decryptAgileOOXML 解析Agile Encryption XML并校验口令与可选数据完整性后构造4KB随机解密读取器
// 入参: ctx 取消Context, xmlRaw EncryptionInfo中的XML字节切片, pkgRA EncryptedPackage随机读取器, pkgSize 密文包字节长度, password 解密口令字节切片, skipIntegrity 是否跳过完整性校验
// 返回: io.ReaderAt 明文随机解密读取器, int64 明文总字节数, *EncryptionInfo 加密元数据, error 解密、校验或取消错误
func decryptAgileOOXML(ctx context.Context, xmlRaw []byte, pkgRA io.ReaderAt, pkgSize int64, password []byte, skipIntegrity bool) (io.ReaderAt, int64, *EncryptionInfo, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, 0, nil, err
		}
	}
	trimmed := bytes.TrimRight(xmlRaw, "\x00")
	var doc agileEncryptionXML
	if err := xml.Unmarshal(trimmed, &doc); err != nil {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	var ke *agileEncryptedKeyXML
	for i := range doc.KeyEncryptors {
		if doc.KeyEncryptors[i].URI == offCryptoPasswordURI && doc.KeyEncryptors[i].EncryptedKey != nil {
			ke = doc.KeyEncryptors[i].EncryptedKey
			break
		}
	}
	if ke == nil || ke.SpinCount < 0 || ke.SpinCount > int64(^uint32(0)) {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	keHashNew, keHashSize, err := offCryptoHashFunc(ke.HashAlgorithm)
	if err != nil {
		return nil, 0, nil, err
	}
	kdHashNew, kdHashSize, err := offCryptoHashFunc(doc.KeyData.HashAlgorithm)
	if err != nil {
		return nil, 0, nil, err
	}
	if !isSupportedAgileCipher(ke.CipherAlgorithm, ke.CipherChaining, ke.KeyBits, ke.BlockSize) ||
		!isSupportedAgileCipher(doc.KeyData.CipherAlgorithm, doc.KeyData.CipherChaining, doc.KeyData.KeyBits, doc.KeyData.BlockSize) {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	keSalt, err := base64.StdEncoding.DecodeString(strings.TrimSpace(ke.SaltValue))
	if err != nil {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	encVHI, err := base64.StdEncoding.DecodeString(strings.TrimSpace(ke.EncryptedVerifierHashInput))
	if err != nil {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	encVHV, err := base64.StdEncoding.DecodeString(strings.TrimSpace(ke.EncryptedVerifierHashValue))
	if err != nil {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	encEKV, err := base64.StdEncoding.DecodeString(strings.TrimSpace(ke.EncryptedKeyValue))
	if err != nil {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	kdSalt, err := base64.StdEncoding.DecodeString(strings.TrimSpace(doc.KeyData.SaltValue))
	if err != nil {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	pwUTF16 := passwordToUTF16LE(password)
	defer clear(pwUTF16)
	hSpin, err := agileSpinHash(ctx, keHashNew, keSalt, pwUTF16, int(ke.SpinCount))
	if err != nil {
		return nil, 0, nil, err
	}
	defer clear(hSpin)
	keKeyLen := ke.KeyBits / 8
	keIV := padOrTruncate(keSalt, ke.BlockSize, 0x36)
	keyVHI := agileDeriveKey(keHashNew, hSpin, agileBlockKeyVHI[:], keKeyLen)
	keyVHV := agileDeriveKey(keHashNew, hSpin, agileBlockKeyVHV[:], keKeyLen)
	defer clear(keyVHI)
	defer clear(keyVHV)
	decVHI, err := agileDecryptBlock(keyVHI, keIV, ke.CipherChaining, encVHI)
	if err != nil {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	defer clear(decVHI)
	decVHV, err := agileDecryptBlock(keyVHV, keIV, ke.CipherChaining, encVHV)
	if err != nil {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	defer clear(decVHV)
	if len(decVHV) < keHashSize {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	h := keHashNew()
	h.Write(decVHI)
	calcHash := h.Sum(nil)
	matched := subtle.ConstantTimeCompare(calcHash, decVHV[:keHashSize]) == 1
	if !matched && ke.SaltSize > 0 && ke.SaltSize < len(decVHI) {
		h.Reset()
		h.Write(decVHI[:ke.SaltSize])
		calcHash = h.Sum(calcHash[:0])
		matched = subtle.ConstantTimeCompare(calcHash, decVHV[:keHashSize]) == 1
	}
	clear(calcHash)
	if !matched {
		if len(password) == 0 {
			return nil, 0, nil, ErrEncrypted
		}
		return nil, 0, nil, ErrInvalidPassword
	}
	keyEKV := agileDeriveKey(keHashNew, hSpin, agileBlockKeyEKV[:], keKeyLen)
	defer clear(keyEKV)
	decKey, err := agileDecryptBlock(keyEKV, keIV, ke.CipherChaining, encEKV)
	if err != nil {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	defer clear(decKey)
	kdKeyLen := doc.KeyData.KeyBits / 8
	if len(decKey) < kdKeyLen {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	secretKey := decKey[:kdKeyLen]
	if !skipIntegrity && doc.DataIntegrity != nil && doc.DataIntegrity.EncryptedHmacKey != "" && doc.DataIntegrity.EncryptedHmacValue != "" {
		if err := verifyAgileIntegrity(ctx, doc.DataIntegrity, secretKey, kdSalt, doc.KeyData.SaltSize, doc.KeyData.BlockSize, kdHashSize, doc.KeyData.CipherChaining, kdHashNew, pkgRA, pkgSize); err != nil {
			return nil, 0, nil, err
		}
	}
	var szHdr [8]byte
	if _, err := pkgRA.ReadAt(szHdr[:], 0); err != nil {
		return nil, 0, nil, err
	}
	rawPlainSize := binary.LittleEndian.Uint64(szHdr[:])
	if pkgSize < 8 || rawPlainSize > uint64(pkgSize-8) {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	plainSize := int64(rawPlainSize)
	block, err := aes.NewCipher(secretKey)
	if err != nil {
		return nil, 0, nil, err
	}
	info := &EncryptionInfo{
		Mode:      "agile",
		Cipher:    strings.TrimSpace(doc.KeyData.CipherAlgorithm),
		Chaining:  strings.TrimSpace(doc.KeyData.CipherChaining),
		Hash:      strings.TrimSpace(doc.KeyData.HashAlgorithm),
		KeyBits:   doc.KeyData.KeyBits,
		SpinCount: int(ke.SpinCount),
	}
	return &decryptSegmentReaderAt{
		pkg:       pkgRA,
		pkgSize:   pkgSize,
		plainSize: plainSize,
		block:     block,
		blockSize: doc.KeyData.BlockSize,
		agile:     true,
		chaining:  doc.KeyData.CipherChaining,
		hashNew:   kdHashNew,
		salt:      bytes.Clone(kdSalt),
	}, plainSize, info, nil
}

// verifyAgileIntegrity 单趟流式校验EncryptedPackage整体HMAC完整性并兼容hashSize与saltSize两种HMAC Key长度
// 入参: ctx 取消Context, di XML数据完整性节点, secretKey 主解密密钥, kdSalt 密文包盐值, saltSize 声明盐值长度, blockSize 分组字节大小, hashSize 摘要字节大小, chaining 分组链接模式, hashNew 哈希构造器, pkgRA EncryptedPackage随机读取器, pkgSize 密文包字节长度
// 返回: error 完整性校验或取消错误
func verifyAgileIntegrity(ctx context.Context, di *agileIntegrityXML, secretKey, kdSalt []byte, saltSize, blockSize, hashSize int, chaining string, hashNew func() hash.Hash, pkgRA io.ReaderAt, pkgSize int64) error {
	encHmacKey, err := base64.StdEncoding.DecodeString(strings.TrimSpace(di.EncryptedHmacKey))
	if err != nil {
		return fmt.Errorf("%w: invalid data integrity hmac key", ErrIntegrity)
	}
	encHmacVal, err := base64.StdEncoding.DecodeString(strings.TrimSpace(di.EncryptedHmacValue))
	if err != nil {
		return fmt.Errorf("%w: invalid data integrity hmac value", ErrIntegrity)
	}
	ivKey := agileDeriveIV(hashNew, kdSalt, agileBlockKeyHMACKey[:], blockSize)
	ivVal := agileDeriveIV(hashNew, kdSalt, agileBlockKeyHMACVal[:], blockSize)
	decHmacKey, err := agileDecryptBlock(secretKey, ivKey, chaining, encHmacKey)
	if err != nil {
		return fmt.Errorf("%w: %v", ErrIntegrity, err)
	}
	defer clear(decHmacKey)
	decHmacVal, err := agileDecryptBlock(secretKey, ivVal, chaining, encHmacVal)
	if err != nil {
		return fmt.Errorf("%w: %v", ErrIntegrity, err)
	}
	defer clear(decHmacVal)
	if len(decHmacVal) < hashSize {
		return fmt.Errorf("%w: truncated data integrity hmac", ErrIntegrity)
	}
	var macs []hash.Hash
	if len(decHmacKey) >= hashSize {
		macs = append(macs, hmac.New(hashNew, decHmacKey[:hashSize]))
	}
	if saltSize > 0 && saltSize != hashSize && len(decHmacKey) >= saltSize {
		macs = append(macs, hmac.New(hashNew, decHmacKey[:saltSize]))
	}
	if len(macs) == 0 {
		return fmt.Errorf("%w: truncated data integrity hmac", ErrIntegrity)
	}
	buf := make([]byte, 32768)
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
			for _, m := range macs {
				m.Write(buf[:got])
			}
			off += int64(got)
		}
		if rerr != nil {
			if errors.Is(rerr, io.EOF) && off == pkgSize {
				break
			}
			return rerr
		}
	}
	wantVal := decHmacVal[:hashSize]
	for _, m := range macs {
		calc := m.Sum(nil)
		ok := subtle.ConstantTimeCompare(calc, wantVal) == 1
		clear(calc)
		if ok {
			return nil
		}
	}
	return fmt.Errorf("%w: hmac mismatch", ErrIntegrity)
}

// decryptStandardOOXML 解析MS-OFFCRYPTO Standard Encryption(v2.2/v3.2/v4.2 AES)并构造4KB随机解密读取器
// 入参: ctx 取消Context, encInfo EncryptionInfo流字节切片, pkgRA EncryptedPackage随机读取器, pkgSize 密文包字节长度, password 解密口令字节切片
// 返回: io.ReaderAt 明文随机解密读取器, int64 明文总字节数, *EncryptionInfo 加密元数据, error 解密或取消错误
func decryptStandardOOXML(ctx context.Context, encInfo []byte, pkgRA io.ReaderAt, pkgSize int64, password []byte) (io.ReaderAt, int64, *EncryptionInfo, error) {
	if len(encInfo) < 12 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	flags := binary.LittleEndian.Uint32(encInfo[4:8])
	if flags&offCryptoFlagExternal != 0 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	hdrSize := int(binary.LittleEndian.Uint32(encInfo[8:12]))
	verOff := 12 + hdrSize
	if hdrSize < 32 || verOff+72 > len(encInfo) {
		return nil, 0, nil, ErrUnsupportedFormat
	}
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
	if _, err := pkgRA.ReadAt(szHdr[:], 0); err != nil {
		return nil, 0, nil, err
	}
	rawPlainSize := binary.LittleEndian.Uint64(szHdr[:])
	if pkgSize < 8 || rawPlainSize > uint64(pkgSize-8) {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	plainSize := int64(rawPlainSize)
	info := &EncryptionInfo{
		Mode:      "standard",
		Cipher:    "AES",
		Chaining:  "ECB",
		Hash:      "SHA1",
		KeyBits:   keyBits,
		SpinCount: offCryptoStdSpinCount,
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

// decryptRC4CryptoAPIOOXML 解析MS-OFFCRYPTO §2.3.5 RC4 CryptoAPI(algID=0x6801)并构造512B分块随机解密读取器
// 入参: ctx 取消Context, encInfo EncryptionInfo流字节切片, pkgRA EncryptedPackage随机读取器, pkgSize 密文包字节长度, password 解密口令字节切片
// 返回: io.ReaderAt 明文随机解密读取器, int64 明文总字节数, *EncryptionInfo 加密元数据, error 解密或取消错误
func decryptRC4CryptoAPIOOXML(ctx context.Context, encInfo []byte, pkgRA io.ReaderAt, pkgSize int64, password []byte) (io.ReaderAt, int64, *EncryptionInfo, error) {
	if len(encInfo) < 12 {
		return nil, 0, nil, ErrUnsupportedFormat
	}
	hdrSize := int(binary.LittleEndian.Uint32(encInfo[8:12]))
	verOff := 12 + hdrSize
	if hdrSize < 32 || verOff+60 > len(encInfo) {
		return nil, 0, nil, ErrUnsupportedFormat
	}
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
	if _, err := pkgRA.ReadAt(szHdr[:], 0); err != nil {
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
		Mode:      "rc4CryptoAPI",
		Cipher:    "RC4",
		Hash:      "SHA1",
		KeyBits:   keyBits,
		SpinCount: offCryptoStdSpinCount,
	}
	return &decryptRC4ReaderAt{
		pkg:       pkgRA,
		pkgSize:   pkgSize,
		plainSize: plainSize,
		blockSize: offCryptoRC4CryptoAPISegment,
		deriveKey: func(blockIdx uint32) []byte {
			return rc4CryptoAPIDeriveKey(baseCopy, blockIdx, keyBits)
		},
	}, plainSize, info, nil
}

// decryptBinaryRC4OOXML 解析MS-OFFCRYPTO §2.3.6 Office Binary Document RC4(v1.1)并构造1024B分块随机解密读取器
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
	if _, err := pkgRA.ReadAt(szHdr[:], 0); err != nil {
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
		Mode:    "binaryRC4",
		Cipher:  "RC4",
		Hash:    "MD5",
		KeyBits: 40,
	}
	return &decryptRC4ReaderAt{
		pkg:       pkgRA,
		pkgSize:   pkgSize,
		plainSize: plainSize,
		blockSize: offCryptoBinaryRC4Segment,
		deriveKey: func(blockIdx uint32) []byte {
			return binaryRC4DeriveKey(baseCopy, blockIdx)
		},
	}, plainSize, info, nil
}

// hashProtectionPassword 按ECMA-376 Agile口令保护规范生成随机盐、迭代摘要与兼容16位XOR哈希
// 入参: password 保护口令字节切片, algorithm 哈希算法名, spinCount 迭代次数
// 返回: ProtectionHash 保护哈希结构, error 参数或随机数生成错误
func hashProtectionPassword(password []byte, algorithm string, spinCount int) (ProtectionHash, error) {
	if spinCount < 0 {
		return ProtectionHash{}, ErrUnsupportedFormat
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
	digest := protectionSpinHash(hashNew, salt, pwUTF16, spinCount)
	return ProtectionHash{
		Algorithm: algName,
		Salt:      salt,
		Hash:      digest,
		SpinCount: spinCount,
		LegacyXOR: legacyXORPasswordHash(password),
	}, nil
}

// verifyProtectionPassword 校验口令是否匹配ECMA-376 Agile迭代保护哈希或经典16位XOR口令哈希
// 入参: password 待校验口令字节切片, ph 保护哈希记录
// 返回: bool 口令是否匹配
func verifyProtectionPassword(password []byte, ph ProtectionHash) bool {
	if len(ph.Hash) > 0 {
		if ph.SpinCount < 0 {
			return false
		}
		_, hashNew, err := protectionHashFunc(ph.Algorithm)
		if err != nil {
			return false
		}
		pwUTF16 := passwordToUTF16LE(password)
		defer clear(pwUTF16)
		calc := protectionSpinHash(hashNew, ph.Salt, pwUTF16, ph.SpinCount)
		defer clear(calc)
		return subtle.ConstantTimeCompare(calc, ph.Hash) == 1
	}
	if ph.LegacyXOR != 0 {
		return legacyXORPasswordHash(password) == ph.LegacyXOR
	}
	return false
}

// legacyXORPasswordHash 按MS-OFFCRYPTO §2.3.7.1计算经典16位Excel/Word XOR口令哈希（截断至15字符）
// 入参: password 口令字节切片
// 返回: uint16 经典16位XOR哈希值
func legacyXORPasswordHash(password []byte) uint16 {
	if len(password) == 0 {
		return 0
	}
	u16 := utf16.Encode([]rune(string(password)))
	if len(u16) > 15 {
		u16 = u16[:15]
	}
	var arr [15]byte
	for i, c := range u16 {
		lo := byte(c & 0xFF)
		hi := byte((c >> 8) & 0xFF)
		if lo != 0 {
			arr[i] = lo
		} else {
			arr[i] = hi
		}
	}
	n := len(u16)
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
		return "", nil, ErrUnsupportedFormat
	}
}

// protectionSpinHash 按ECMA-376规范执行H_0=H(salt||UTF16LE(pw))与H_i=H(H_{i-1}||LE32(i))迭代哈希
// 入参: hashNew 哈希构造器, salt 随机盐字节切片, pwUTF16 UTF-16LE口令字节切片, spinCount 迭代轮数
// 返回: []byte 最终迭代摘要字节切片
func protectionSpinHash(hashNew func() hash.Hash, salt, pwUTF16 []byte, spinCount int) []byte {
	h := hashNew()
	h.Write(salt)
	h.Write(pwUTF16)
	digest := h.Sum(nil)
	var iterLE [4]byte
	for i := 0; i < spinCount; i++ {
		binary.LittleEndian.PutUint32(iterLE[:], uint32(i))
		h.Reset()
		h.Write(digest)
		h.Write(iterLE[:])
		digest = h.Sum(digest[:0])
	}
	return digest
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
		return 0, 0, ErrUnsupportedFormat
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
		return "", ErrUnsupportedFormat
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
		return "", nil, 0, ErrUnsupportedFormat
	}
}

// rc4CryptoAPIDeriveBaseContext 携带Context按MS-OFFCRYPTO §2.3.5.2执行SHA-1加盐与50000轮迭代生成基础摘要
// 入参: ctx 取消Context, salt 16字节随机盐, pwUTF16 UTF-16LE口令字节切片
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

// rc4CryptoAPIDeriveKey 按MS-OFFCRYPTO §2.3.5.2派生指定512B块号的RC4密钥（含40位补零至16字节规则）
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

// binaryRC4DeriveBase 按MS-OFFCRYPTO §2.3.6.2从UTF-16LE口令与16B盐值派生5字节基础密钥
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

// binaryRC4DeriveKey 按MS-OFFCRYPTO §2.3.6.2派生指定1024B块号的16字节RC4密钥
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

// passwordToUTF16LE 将UTF-8口令编码为无NUL终止符的UTF-16LE字节切片
// 入参: password UTF-8口令字节切片
// 返回: []byte UTF-16LE字节切片
func passwordToUTF16LE(password []byte) []byte {
	if len(password) == 0 {
		return nil
	}
	u16 := utf16.Encode([]rune(string(password)))
	out := make([]byte, len(u16)*2)
	for i, v := range u16 {
		binary.LittleEndian.PutUint16(out[i*2:i*2+2], v)
	}
	return out
}

// offCryptoHashFunc 解析MS-OFFCRYPTO哈希算法名称
// 入参: name 哈希算法名称
// 返回: func() hash.Hash 哈希构造器, int 摘要字节数, error 不支持的算法错误
func offCryptoHashFunc(name string) (func() hash.Hash, int, error) {
	switch strings.ToUpper(strings.ReplaceAll(strings.TrimSpace(name), "-", "")) {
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

// isSupportedAgileCipher 校验Agile对称加密算法、模式与位宽是否受支持
// 入参: alg 加密算法名称, chaining 分组链接模式, keyBits 密钥位宽, blockSize 分组字节大小
// 返回: bool 是否受支持
func isSupportedAgileCipher(alg, chaining string, keyBits, blockSize int) bool {
	if !strings.EqualFold(strings.TrimSpace(alg), "AES") || blockSize != aes.BlockSize {
		return false
	}
	if keyBits != 128 && keyBits != 192 && keyBits != 256 {
		return false
	}
	switch strings.TrimSpace(chaining) {
	case "ChainingModeCBC", "ChainingModeCFB":
		return true
	}
	return false
}

// agileSpinHash 按MS-OFFCRYPTO §2.3.4.11执行口令加盐及spinCount轮迭代哈希并每4096轮响应Context取消
// 入参: ctx 取消Context, hashNew 哈希构造器, salt 随机盐字节切片, pwUTF16 UTF-16LE口令字节切片, spinCount 迭代轮数
// 返回: []byte 最终迭代摘要字节切片, error 取消错误
func agileSpinHash(ctx context.Context, hashNew func() hash.Hash, salt, pwUTF16 []byte, spinCount int) ([]byte, error) {
	if ctx != nil {
		if err := ctx.Err(); err != nil {
			return nil, err
		}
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
		h.Write(iterLE[:])
		h.Write(digest)
		digest = h.Sum(digest[:0])
	}
	return digest, nil
}

// agileDeriveKey 按§2.3.4.11将迭代摘要与blockKey混合并填充0x36或截断至目标密钥长度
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

// agileDeriveIV 按§2.3.4.12派生段或完整性校验初始化向量
// 入参: hashNew 哈希构造器, salt 盐值字节切片, blockKey 段编号或块密钥字节切片, blockSize 分组字节大小
// 返回: []byte 派生后的初始化向量
func agileDeriveIV(hashNew func() hash.Hash, salt, blockKey []byte, blockSize int) []byte {
	h := hashNew()
	h.Write(salt)
	h.Write(blockKey)
	raw := h.Sum(nil)
	return padOrTruncate(raw, blockSize, 0x36)
}

// standardDeriveKeyContext 携带Context按MS-OFFCRYPTO §2.3.4.7执行Standard Encryption密钥派生
// 入参: ctx 取消Context, salt 16字节随机盐, pwUTF16 UTF-16LE口令字节切片, keyLen 目标密钥字节长度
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

// agileEncryptBlock 按CBC或CFB模式加密对齐块明文
// 入参: key AES密钥, iv 初始化向量, chaining 分组链接模式, src 对齐的明文字节切片
// 返回: []byte 加密后的密文字节切片, error 加密或参数错误
func agileEncryptBlock(key, iv []byte, chaining string, src []byte) ([]byte, error) {
	if len(src) == 0 || len(src)%aes.BlockSize != 0 {
		return nil, ErrUnsupportedFormat
	}
	block, err := aes.NewCipher(key)
	if err != nil {
		return nil, err
	}
	dst := make([]byte, len(src))
	if chaining == "ChainingModeCFB" {
		aesCFB8Encrypt(block, iv, dst, src)
	} else {
		cipher.NewCBCEncrypter(block, iv).CryptBlocks(dst, src)
	}
	return dst, nil
}

// agileDecryptBlock 按CBC或CFB模式解密指定块密文
// 入参: key AES密钥, iv 初始化向量, chaining 分组链接模式, src 对齐的密文字节切片
// 返回: []byte 解密后的明文字节切片, error 解密或参数错误
func agileDecryptBlock(key, iv []byte, chaining string, src []byte) ([]byte, error) {
	if len(src) == 0 || len(src)%aes.BlockSize != 0 {
		return nil, ErrUnsupportedFormat
	}
	block, err := aes.NewCipher(key)
	if err != nil {
		return nil, err
	}
	dst := make([]byte, len(src))
	if chaining == "ChainingModeCFB" {
		aesCFB8Decrypt(block, iv, dst, src)
	} else {
		cipher.NewCBCDecrypter(block, iv).CryptBlocks(dst, src)
	}
	return dst, nil
}

// aesECBEncrypt 逐16字节块执行AES-ECB加密
// 入参: block AES分组密码器, dst 目标密文切片, src 源明文切片
func aesECBEncrypt(block cipher.Block, dst, src []byte) {
	bs := block.BlockSize()
	for i := 0; i+bs <= len(src); i += bs {
		block.Encrypt(dst[i:i+bs], src[i:i+bs])
	}
}

// aesECBDecrypt 逐16字节块执行AES-ECB解密
// 入参: block AES分组密码器, dst 目标明文切片, src 源密文切片
func aesECBDecrypt(block cipher.Block, dst, src []byte) {
	bs := block.BlockSize()
	for i := 0; i+bs <= len(src); i += bs {
		block.Decrypt(dst[i:i+bs], src[i:i+bs])
	}
}

// aesCFB8Encrypt 按NIST SP 800-38A规范执行AES 8位CFB模式加密
// 入参: block AES分组密码器, iv 初始化向量, dst 目标密文切片, src 源明文切片
func aesCFB8Encrypt(block cipher.Block, iv, dst, src []byte) {
	var sr [aes.BlockSize]byte
	var out [aes.BlockSize]byte
	copy(sr[:], iv)
	for i := range src {
		block.Encrypt(out[:], sr[:])
		c := src[i] ^ out[0]
		dst[i] = c
		copy(sr[:aes.BlockSize-1], sr[1:])
		sr[aes.BlockSize-1] = c
	}
	clear(sr[:])
	clear(out[:])
}

// aesCFB8Decrypt 按NIST SP 800-38A规范执行AES 8位CFB模式解密并支持原位操作
// 入参: block AES分组密码器, iv 初始化向量, dst 目标明文切片, src 源密文切片
func aesCFB8Decrypt(block cipher.Block, iv, dst, src []byte) {
	var sr [aes.BlockSize]byte
	var out [aes.BlockSize]byte
	copy(sr[:], iv)
	for i := range src {
		block.Encrypt(out[:], sr[:])
		c := src[i]
		dst[i] = c ^ out[0]
		copy(sr[:aes.BlockSize-1], sr[1:])
		sr[aes.BlockSize-1] = c
	}
	clear(sr[:])
	clear(out[:])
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
		return 0, fmt.Errorf("ooxgo: invalid whence")
	}
	if target < 0 {
		return 0, fmt.Errorf("ooxgo: negative seek position")
	}
	if target == 0 {
		if _, err := r.plain.Seek(0, io.SeekStart); err != nil {
			return 0, err
		}
		r.pos = 0
		r.plainRead = 0
		r.bufStart = 0
		r.bufLen = 0
		return 0, nil
	}
	if target == r.pos {
		return r.pos, nil
	}
	return 0, fmt.Errorf("ooxgo: unsupported random seek on standard encrypt stream")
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

// Write 在透传写入底层io.Writer前检查Context取消状态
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

// ReadAt 按4KB分段按需解密并支持高并发任意偏移随机读取与精确明文截断
// 入参: p 目标接收缓冲区, off 明文读取起始偏移
// 返回: int 实际读取字节数, error 读取或EOF错误
func (r *decryptSegmentReaderAt) ReadAt(p []byte, off int64) (int, error) {
	if off < 0 {
		return 0, fmt.Errorf("ooxgo: negative offset")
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
	for done < want {
		cur := off + int64(done)
		segIdx := uint32(cur / offCryptoSegmentSize)
		segOff := int(cur % offCryptoSegmentSize)
		n, err := r.copyFromSegment(p[done:want], segIdx, segOff)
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

// copyFromSegment 先短锁查缓存，未命中时无锁执行底层I/O与AES解密后再短锁更新LRU槽位
// 入参: dst 目标接收切片, segIdx 4KB分段索引, segOff 段内字节偏移
// 返回: int 实际拷贝字节数, error 读取或截断错误
func (r *decryptSegmentReaderAt) copyFromSegment(dst []byte, segIdx uint32, segOff int) (int, error) {
	r.mu.Lock()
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
	r.mu.Unlock()
	segStart := int64(segIdx) * offCryptoSegmentSize
	segPlain := int(min(int64(offCryptoSegmentSize), r.plainSize-segStart))
	bs := r.blockSize
	paddedLen := ((segPlain + bs - 1) / bs) * bs
	pkgOff := 8 + segStart
	if pkgOff+int64(paddedLen) > r.pkgSize {
		return 0, io.ErrUnexpectedEOF
	}
	buf := make([]byte, paddedLen)
	n, err := r.pkg.ReadAt(buf, pkgOff)
	if err != nil && (!errors.Is(err, io.EOF) || n < paddedLen) {
		return 0, err
	}
	if n < paddedLen {
		return 0, io.ErrUnexpectedEOF
	}
	if r.agile {
		var idxLE [4]byte
		binary.LittleEndian.PutUint32(idxLE[:], segIdx)
		iv := agileDeriveIV(r.hashNew, r.salt, idxLE[:], bs)
		if r.chaining == "ChainingModeCFB" {
			aesCFB8Decrypt(r.block, iv, buf, buf)
		} else {
			cipher.NewCBCDecrypter(r.block, iv).CryptBlocks(buf, buf)
		}
	} else {
		aesECBDecrypt(r.block, buf, buf)
	}
	segData := buf[:segPlain]
	if segOff >= len(segData) {
		return 0, io.ErrUnexpectedEOF
	}
	copied := copy(dst, segData[segOff:])
	r.mu.Lock()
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
		r.cache[oldestIdx] = segmentCacheSlot{
			segIdx: segIdx,
			valid:  true,
			tick:   r.tick,
			data:   segData,
		}
	}
	r.mu.Unlock()
	return copied, nil
}

// ReadAt 按512B/1024B RC4分段按需随机解密并支持并发读取与精确明文截断
// 入参: p 目标接收缓冲区, off 明文读取起始偏移
// 返回: int 实际读取字节数, error 读取或EOF错误
func (r *decryptRC4ReaderAt) ReadAt(p []byte, off int64) (int, error) {
	if off < 0 {
		return 0, fmt.Errorf("ooxgo: negative offset")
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

// copyFromBlock 先短锁查缓存，未命中时无锁派生块密钥解密RC4段后再短锁更新LRU槽位
// 入参: dst 目标接收切片, blkIdx RC4分段索引, blkOff 段内字节偏移
// 返回: int 实际拷贝字节数, error 读取或截断错误
func (r *decryptRC4ReaderAt) copyFromBlock(dst []byte, blkIdx uint32, blkOff int) (int, error) {
	r.mu.Lock()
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
	r.mu.Unlock()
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
	key := r.deriveKey(blkIdx)
	rc4c := newRC4Cipher(key)
	clear(key)
	rc4c.xorKeyStream(buf, buf)
	if blkOff >= len(buf) {
		return 0, io.ErrUnexpectedEOF
	}
	copied := copy(dst, buf[blkOff:])
	r.mu.Lock()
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
		r.cache[oldestIdx] = segmentCacheSlot{
			segIdx: blkIdx,
			valid:  true,
			tick:   r.tick,
			data:   buf,
		}
	}
	r.mu.Unlock()
	return copied, nil
}
