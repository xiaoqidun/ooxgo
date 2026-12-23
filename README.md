# OOXGo [![PkgGoDev](https://pkg.go.dev/badge/github.com/xiaoqidun/ooxgo)](https://pkg.go.dev/github.com/xiaoqidun/ooxgo)
全功能、全平台、纯 Go 原生高性能 Office 引擎

# 实施标准
- 文档标准：ECMA-376、ISO/IEC 29500（Transitional、Strict、MCE）
- 文档格式：WordprocessingML（.docx）、SpreadsheetML（.xlsx）、PresentationML（.pptx）
- 容器标准：OPC（ECMA-376 Part 2）、MS-CFB（v3、v4）
- 图形公式：DrawingML、Chart、ChartEx、SmartArt、OMML、VML
- 矢量格式：SVG 1.1、SVG 2 静态图形（.svg）、EMF、EMF+（.emf）、WMF（.wmf）
- 图像格式：PNG、JPEG、GIF、BMP、TIFF、WebP、JPEG XR（.wdp、.jxr）
- 字体格式：TrueType（.ttf、.ttc）、CFF1（.otf）、混淆字体（.odttf）、EOT（.eot、.fntdata）
- 字体特性：OpenType（GDEF、GSUB、GPOS）、Variable Fonts（fvar、avar、HVAR、gvar）
- 彩色字体：OpenType（COLR v0/v1、CPAL、CBDT/CBLC、sbix、SVG）
- 加密标准：MS-OFFCRYPTO（Agile、Standard 加解密；RC4 解密、X.509 证书解密）
- 数字签名：XML-DSig 验证（C14N 1.0/1.1、Exclusive C14N、OPC Relationship Transform）

# 授权协议
本项目基于 [Apache License 2.0](https://github.com/xiaoqidun/ooxgo/blob/main/LICENSE) 协议开源，版权与署名声明详见 [NOTICE](https://github.com/xiaoqidun/ooxgo/blob/main/NOTICE) 文件