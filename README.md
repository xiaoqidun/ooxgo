# OOXGo [![PkgGoDev](https://pkg.go.dev/badge/github.com/xiaoqidun/ooxgo)](https://pkg.go.dev/github.com/xiaoqidun/ooxgo)
全功能、全平台、纯 Go 原生高性能 Office 引擎

# 实施标准
- 文档标准：ECMA-376、ISO/IEC 29500（Transitional、Strict、MCE）
- 文档格式：WordprocessingML（.docx）、SpreadsheetML（.xlsx）、PresentationML（.pptx）
- 容器标准：OPC（ECMA-376 Part 2）、MS-CFB（v3、v4）
- 图形公式：DrawingML、Chart、ChartEx、SmartArt、VML、OMML
- 矢量格式：[SVG 1.1、SVG 2](https://github.com/xiaoqidun/gfxgo) 静态图形（.svg）、EMF、EMF+（.emf）、WMF（.wmf）
- 图像格式：PNG、JPEG、GIF、WebP、BMP、TIFF、BigTIFF、[JPEG XR](https://github.com/xiaoqidun/jxrgo)（.wdp、.jxr）
- 字体格式：TrueType（.ttf、.ttc）、CFF1、CFF2（.otf）、混淆字体（.odttf）、EOT（.eot、.fntdata）
- 字体排版：OpenType（GDEF、GSUB、GPOS、MATH）
- 可变字体：OpenType（fvar、avar、gvar、HVAR、VVAR、MVAR）
- 彩色字体：OpenType（COLR v0/v1、CPAL、CBDT/CBLC、sbix、SVG）
- 网页标准：HTML5、CSS3（@page、@font-face、@keyframes）
- 加密标准：MS-OFFCRYPTO（Agile 口令与 X.509 加解密、Standard 加解密、RC4 解密、IRM 探测）
- 数字签名：XML-DSig、XAdES 签名验签（C14N 1.0/1.1、Exclusive C14N、OPC Relationships Transform）
- 信任校验：X.509 证书链、RFC 5280 CRL、RFC 6960 OCSP、RFC 3161 时间戳

# 授权协议
本项目基于 [Apache License 2.0](https://github.com/xiaoqidun/ooxgo/blob/main/LICENSE) 协议开源，版权与署名声明详见 [NOTICE](https://github.com/xiaoqidun/ooxgo/blob/main/NOTICE) 文件