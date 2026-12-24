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
	"crypto/sha256"
	"encoding/base64"
	"encoding/binary"
	"fmt"
	"image"
	"image/color"
	"image/png"
	"io"
	"math"
	"path"
	"regexp"
	"sort"
	"strconv"
	"strings"
	"sync"
	"time"
	"unicode/utf8"

	"github.com/xiaoqidun/gfxgo"
	basefont "github.com/xiaoqidun/ooxgo/internal/base/font"
)

// PPTX标准XML命名空间与静态模板部件定义常量
const (
	pptxNSP                      = "http://schemas.openxmlformats.org/presentationml/2006/main"
	pptxNSA                      = "http://schemas.openxmlformats.org/drawingml/2006/main"
	pptxNSR                      = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
	pptxNSC                      = "http://schemas.openxmlformats.org/drawingml/2006/chart"
	pptxCTChartURI               = "http://schemas.openxmlformats.org/drawingml/2006/chart"
	pptxMediaExtURI              = "{DAA4B4D4-6D71-4841-9C94-3DE7FCFB9230}"
	pptxThemeMajorScriptsTailXML = `<a:font script="Jpan" typeface="游ゴシック Light"/><a:font script="Hang" typeface="맑은 고딕"/><a:font script="Hant" typeface="新細明體"/><a:font script="Arab" typeface="Arial"/><a:font script="Hebr" typeface="Arial"/><a:font script="Thai" typeface="Cordia New"/><a:font script="Deva" typeface="Mangal"/><a:font script="Viet" typeface="Arial"/>`
	pptxThemeMinorScriptsTailXML = `<a:font script="Jpan" typeface="游ゴシック"/><a:font script="Hang" typeface="맑은 고딕"/><a:font script="Hant" typeface="新細明體"/><a:font script="Arab" typeface="Arial"/><a:font script="Hebr" typeface="Arial"/><a:font script="Thai" typeface="Cordia New"/><a:font script="Deva" typeface="Mangal"/><a:font script="Viet" typeface="Arial"/>`
	pptxMasterTitleStyleXML      = `<p:titleStyle>` +
		`<a:lvl1pPr algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc><a:spcBef><a:spcPct val="0"/></a:spcBef><a:buNone/><a:defRPr sz="4400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mj-lt"/><a:ea typeface="+mj-ea"/><a:cs typeface="+mj-cs"/></a:defRPr></a:lvl1pPr>` +
		`</p:titleStyle>`
	pptxMasterBodyStyleXML = `<p:bodyStyle>` +
		`<a:lvl1pPr marL="342900" indent="-342900" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="20000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="2800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>` +
		`<a:lvl2pPr marL="742950" indent="-285750" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="20000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="–"/><a:defRPr sz="2400" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl2pPr>` +
		`<a:lvl3pPr marL="1143000" indent="-228600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="20000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="2000" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl3pPr>` +
		`<a:lvl4pPr marL="1600200" indent="-228600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="20000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="–"/><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl4pPr>` +
		`<a:lvl5pPr marL="2057400" indent="-228600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="20000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="»"/><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl5pPr>` +
		`<a:lvl6pPr marL="2514600" indent="-228600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="20000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl6pPr>` +
		`<a:lvl7pPr marL="2971800" indent="-228600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="20000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl7pPr>` +
		`<a:lvl8pPr marL="3429000" indent="-228600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="20000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl8pPr>` +
		`<a:lvl9pPr marL="3886200" indent="-228600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:spcBef><a:spcPct val="20000"/></a:spcBef><a:buFont typeface="Arial"/><a:buChar char="•"/><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl9pPr>` +
		`</p:bodyStyle>`
	pptxMasterOtherStyleXML = `<p:otherStyle><a:defPPr><a:defRPr/></a:defPPr>` +
		`<a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>` +
		`<a:lvl2pPr marL="457200" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl2pPr>` +
		`<a:lvl3pPr marL="914400" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl3pPr>` +
		`<a:lvl4pPr marL="1371600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl4pPr>` +
		`<a:lvl5pPr marL="1828800" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl5pPr>` +
		`<a:lvl6pPr marL="2286000" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl6pPr>` +
		`<a:lvl7pPr marL="2743200" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl7pPr>` +
		`<a:lvl8pPr marL="3200400" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl8pPr>` +
		`<a:lvl9pPr marL="3657600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl9pPr>` +
		`</p:otherStyle>`
	pptxMasterTxStylesXML   = `<p:txStyles>` + pptxMasterTitleStyleXML + pptxMasterBodyStyleXML + pptxMasterOtherStyleXML + `</p:txStyles>`
	pptxDefaultTextStyleXML = `<p:defaultTextStyle><a:defPPr><a:defRPr/></a:defPPr>` +
		`<a:lvl1pPr marL="0" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl1pPr>` +
		`<a:lvl2pPr marL="457200" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl2pPr>` +
		`<a:lvl3pPr marL="914400" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl3pPr>` +
		`<a:lvl4pPr marL="1371600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl4pPr>` +
		`<a:lvl5pPr marL="1828800" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl5pPr>` +
		`<a:lvl6pPr marL="2286000" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl6pPr>` +
		`<a:lvl7pPr marL="2743200" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl7pPr>` +
		`<a:lvl8pPr marL="3200400" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl8pPr>` +
		`<a:lvl9pPr marL="3657600" algn="l" defTabSz="914400" rtl="0" eaLnBrk="1" latinLnBrk="0" hangingPunct="1"><a:defRPr sz="1800" kern="1200"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill><a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:lvl9pPr>` +
		`</p:defaultTextStyle>`
	pptxThemeFmtTailXML = `<a:fmtScheme name="Office"><a:fillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:lumMod val="110000"/><a:satMod val="105000"/><a:tint val="67000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="103000"/><a:tint val="73000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="105000"/><a:satMod val="109000"/><a:tint val="81000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:satMod val="103000"/><a:lumMod val="102000"/><a:tint val="94000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:satMod val="110000"/><a:lumMod val="100000"/><a:shade val="100000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:lumMod val="99000"/><a:satMod val="120000"/><a:shade val="78000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:fillStyleLst><a:lnStyleLst><a:ln w="6350" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="12700" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln><a:ln w="19050" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:prstDash val="solid"/><a:miter lim="800000"/></a:ln></a:lnStyleLst><a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst/></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst><a:solidFill><a:schemeClr val="phClr"/></a:solidFill><a:solidFill><a:schemeClr val="phClr"><a:tint val="95000"/><a:satMod val="170000"/></a:schemeClr></a:solidFill><a:gradFill rotWithShape="1"><a:gsLst><a:gs pos="0"><a:schemeClr val="phClr"><a:tint val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/></a:schemeClr></a:gs><a:gs pos="50000"><a:schemeClr val="phClr"><a:tint val="98000"/><a:satMod val="130000"/><a:shade val="90000"/><a:lumMod val="103000"/></a:schemeClr></a:gs><a:gs pos="100000"><a:schemeClr val="phClr"><a:shade val="63000"/><a:satMod val="120000"/></a:schemeClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="0"/></a:gradFill></a:bgFillStyleLst></a:fmtScheme></a:themeElements><a:objectDefaults/><a:extraClrSchemeLst/></a:theme>`
	pptxSlideMasterTail = `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMap bg1="lt1" tx1="dk1" bg2="lt2" tx2="dk2" accent1="accent1" accent2="accent2" accent3="accent3" accent4="accent4" accent5="accent5" accent6="accent6" hlink="hlink" folHlink="folHlink"/><p:sldLayoutIdLst><p:sldLayoutId id="2147483649" r:id="rId1"/></p:sldLayoutIdLst>` + pptxMasterTxStylesXML + `</p:sldMaster>`
	pptxTheme1XML       = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" name="Office Theme"><a:themeElements><a:clrScheme name="Office"><a:dk1><a:sysClr val="windowText" lastClr="000000"/></a:dk1><a:lt1><a:sysClr val="window" lastClr="FFFFFF"/></a:lt1><a:dk2><a:srgbClr val="44546A"/></a:dk2><a:lt2><a:srgbClr val="E7E6E6"/></a:lt2><a:accent1><a:srgbClr val="4472C4"/></a:accent1><a:accent2><a:srgbClr val="ED7D31"/></a:accent2><a:accent3><a:srgbClr val="A5A5A5"/></a:accent3><a:accent4><a:srgbClr val="FFC000"/></a:accent4><a:accent5><a:srgbClr val="5B9BD5"/></a:accent5><a:accent6><a:srgbClr val="70AD47"/></a:accent6><a:hlink><a:srgbClr val="0563C1"/></a:hlink><a:folHlink><a:srgbClr val="954F72"/></a:folHlink></a:clrScheme><a:fontScheme name="Office"><a:majorFont><a:latin typeface="Calibri Light"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Hans" typeface="等线 Light"/>` + pptxThemeMajorScriptsTailXML + `</a:majorFont><a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/><a:cs typeface=""/><a:font script="Hans" typeface="等线"/>` + pptxThemeMinorScriptsTailXML + `</a:minorFont></a:fontScheme>` + pptxThemeFmtTailXML
	pptxSlideMaster1XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:cSld><p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>` + pptxSlideMasterTail
	pptxSlideLayout1XML = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" type="blank" preserve="1"><p:cSld name="Blank"><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr></p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sldLayout>`
	pptxPresPropsXML    = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"/>`
	pptxViewPropsXML    = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main"><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:slideViewPr><p:cSldViewPr><p:cViewPr varScale="1"><p:scale><a:sx n="100" d="100"/><a:sy n="100" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:slideViewPr><p:gridSpacing cx="72008" cy="72008"/></p:viewPr>`
	pptxTableStylesXML  = `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:tblStyleLst xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" def="{5C22544A-7EE6-4342-B048-85BDC9FD1C3A}"/>`
)

// PPTX颜色映射属性顺序与音视频占位封面缓存
var (
	pptxClrMapAttrOrder   = []string{"bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink", "folHlink"}
	pptxDefaultPosterOnce sync.Once
	pptxDefaultPosterData []byte
	pptxAnimPresets       = map[string]pptxAnimPresetSpec{
		"entr:1":  {kind: "appear"},
		"entr:2":  {kind: "fly", defaultDir: "fromBottom"},
		"entr:3":  {kind: "filter", filter: "blinds", defaultDir: "horizontal"},
		"entr:4":  {kind: "filter", filter: "box", defaultDir: "in"},
		"entr:5":  {kind: "filter", filter: "checkerboard", defaultDir: "across"},
		"entr:6":  {kind: "filter", filter: "circle", defaultDir: "in"},
		"entr:9":  {kind: "filter", filter: "dissolve"},
		"entr:10": {kind: "filter", filter: "fade"},
		"entr:12": {kind: "filter", filter: "plus", defaultDir: "in"},
		"entr:14": {kind: "filter", filter: "randombar", defaultDir: "horizontal"},
		"entr:16": {kind: "filter", filter: "barn", defaultDir: "inVertical"},
		"entr:18": {kind: "filter", filter: "strips", defaultDir: "downLeft"},
		"entr:19": {kind: "filter", filter: "wedge"},
		"entr:21": {kind: "filter", filter: "wheel", defaultDir: "1"},
		"entr:22": {kind: "filter", filter: "wipe", defaultDir: "up"},
		"entr:23": {kind: "zoom"},
		"exit:1":  {kind: "appear"},
		"exit:2":  {kind: "fly", defaultDir: "fromBottom"},
		"exit:3":  {kind: "filter", filter: "blinds", defaultDir: "horizontal"},
		"exit:4":  {kind: "filter", filter: "box", defaultDir: "out"},
		"exit:5":  {kind: "filter", filter: "checkerboard", defaultDir: "across"},
		"exit:10": {kind: "filter", filter: "fade"},
		"exit:16": {kind: "filter", filter: "barn", defaultDir: "outVertical"},
		"exit:21": {kind: "filter", filter: "wheel", defaultDir: "1"},
		"exit:22": {kind: "filter", filter: "wipe", defaultDir: "down"},
		"exit:23": {kind: "zoom"},
		"emph:6":  {kind: "scale"},
		"emph:7":  {kind: "color", attr: "stroke.color"},
		"emph:8":  {kind: "rot"},
		"emph:9":  {kind: "opacity"},
		"emph:19": {kind: "color", attr: "fillcolor"},
		"emph:20": {kind: "color", attr: "style.color"},
		"emph:26": {kind: "pulse"},
	}
)

// pptxAnimPresetSpec 描述单个PowerPoint预设动画的行为类别、滤镜名称、默认方向与目标属性
type pptxAnimPresetSpec struct {
	kind       string
	filter     string
	defaultDir string
	attr       string
}

// pptxConnShapeInfo 保存幻灯片中可被连接符锚定形状的最新绝对包围盒与几何变换
type pptxConnShapeInfo struct {
	bounds gfxgo.Rect
	rot    float64
	flipH  bool
	flipV  bool
}

// pptxOPCSink 抽象内存OPC写出器与流式OPC写出器的统一部件及关系写入Interface
type pptxOPCSink interface {
	addPart(name, contentType string, data []byte) error
	setDefaultContentType(ext, ct string)
	addRootRel(id, relType, target string)
	addPartRel(part, id, relType, target, targetMode string)
}

// pptxOPCWriterAdapter 将内存opcWriter适配为pptxOPCSink
type pptxOPCWriterAdapter struct {
	ow *opcWriter
}

// pptxWriteMediaTiming 保存单页写出期间收集的音视频时间轴播放配置
type pptxWriteMediaTiming struct {
	shapeID          uint32
	kind             string
	autoPlay         bool
	loop             bool
	hasVolume        bool
	volume           float64
	playAcrossSlides bool
	hideDuringShow   bool
}

// pptxShapeIDAllocator 为单页、母版或版式分配稳定保真的非冲突ShapeID
type pptxShapeIDAllocator struct {
	used map[uint32]bool
	next uint32
}

// pptxCommentAuthorEntry 记录批注写出期间汇总的作者元数据
type pptxCommentAuthorEntry struct {
	id       string
	numID    int
	name     string
	initials string
}

// pptxWriteContext 保存PPTX序列化期间的OPC输出目标、图表、媒体、内嵌表、SmartArt、主题覆盖、字体与批注编号及去重表
type pptxWriteContext struct {
	sink                pptxOPCSink
	ow                  *opcWriter
	mediaSeq            int
	chartSeq            int
	chartStyleSeq       int
	embedSeq            int
	diagramSeq          int
	themeOvrSeq         int
	avSeq               int
	fontSeq             int
	rawPartSeq          int
	legacyCmtSeq        int
	modernCmtSeq        int
	notesMasterTarget   string
	mediaPool           *opcMediaPool
	mediaMap            map[[32]byte]string
	avMap               map[[32]byte]string
	fontMap             map[[32]byte]string
	rawPartMap          map[[32]byte]string
	rawPartWritten      map[string]string
	rawSubRelWritten    map[string]bool
	legacyAuthors       []pptxCommentAuthorEntry
	legacyAuthorIdx     map[string]int
	nextLegacyAuthorID  int
	modernAuthors       []pptxCommentAuthorEntry
	modernAuthorIDs     map[string]string
	wroteLegacyComments bool
	wroteModernComments bool
	err                 error
}

// pptxCellMergeFlags 记录表格单元格展开后的ECMA-376合并属性
type pptxCellMergeFlags struct {
	gridSpan int
	rowSpan  int
	hMerge   bool
	vMerge   bool
}

// pptxPresWriteSpec 汇总presentation.xml序列化所需的母版关系、幻灯片关系、分节、自定义放映、内嵌字体与修改保护列表
type pptxPresWriteSpec struct {
	width              float64
	height             float64
	sizeType           string
	notesWidth         float64
	notesHeight        float64
	firstSlideNum      int
	masterRelIDs       []string
	notesMasterRelID   string
	handoutMasterRelID string
	slideRelIDs        []string
	slideIDs           []int64
	sections           []SlideSection
	customShows        []CustomShow
	embeddedFontXML    []byte
	prot               *PresentationProtection
}

// pptxPresSlideEntry 表示presentation.xml中<p:sldIdLst>内的单条幻灯片编号与关系引用
type pptxPresSlideEntry struct {
	id  int64
	rid string
}

// pptxOrigSlideMeta 记录源包presentation.xml中单页幻灯片的原始sldId与关系ID
type pptxOrigSlideMeta struct {
	id  int64
	rid string
}

// pptxOrigPresMeta 记录源包presentation.xml的原始尺寸、起始页码、保护配置与幻灯片ID映射表
type pptxOrigPresMeta struct {
	slidesByNorm  map[string]pptxOrigSlideMeta
	maxSlideID    int64
	width         float64
	height        float64
	sizeType      string
	notesWidth    float64
	notesHeight   float64
	firstSlideNum int
	prot          *PresentationProtection
}

// pptxPresPatchSpec 定义PreserveOriginal模式下对源presentation.xml执行增量补丁所需的变更项
type pptxPresPatchSpec struct {
	slideEntries        []pptxPresSlideEntry
	updateMasters       bool
	masterRelIDs        []string
	updateNotesMaster   bool
	notesMasterRelID    string
	updateHandoutMaster bool
	handoutMasterRelID  string
	updateSections      bool
	sections            []SlideSection
	updateCustShows     bool
	customShows         []CustomShow
	updateSize          bool
	width               float64
	height              float64
	sizeType            string
	updateNotesSize     bool
	notesWidth          float64
	notesHeight         float64
	updateFirstNum      bool
	firstSlideNum       int
	updateEmbFonts      bool
	embeddedFontXML     []byte
	updateProt          bool
	prot                *PresentationProtection
}

// pptxScaffoldSpec 汇总流式写出器封口时生成基础结构部件所需的完整规格
type pptxScaffoldSpec struct {
	width               float64
	height              float64
	sizeType            string
	notesWidth          float64
	notesHeight         float64
	firstSlideNum       int
	slideCount          int
	slideRelIDs         []string
	theme               *Theme
	masters             []*SlideMaster
	notesMaster         *NotesMaster
	handoutMaster       *HandoutMaster
	presProps           *PresentationProperties
	viewProps           *ViewProperties
	tableStyles         []TableStyleDef
	defaultTableStyleID string
	sections            []SlideSection
	customShows         []CustomShow
	embeddedFonts       []PresentationEmbeddedFont
	usedRunes           map[rune]bool
	prot                *PresentationProtection
}

// NewPresentation 创建默认16:9宽屏(960x540pt)空白演示文稿模型
// 返回: *Presentation 新建演示文稿模型
func NewPresentation() *Presentation {
	return &Presentation{
		Width:         pptxDefaultWidthPt,
		Height:        pptxDefaultHeightPt,
		NotesWidth:    pptxDefaultNotesWidthPt,
		NotesHeight:   pptxDefaultNotesHeightPt,
		FirstSlideNum: 1,
		Slides:        make([]*Slide, 0, 8),
	}
}

// pptxAppendColorXML 将gfxgo.Color序列化为DrawingML<a:srgbClr>节点
// 入参: buf 目标XML字节缓冲, c 颜色值
// 返回: []byte 追加后的XML字节切片
func pptxAppendColorXML(buf []byte, c gfxgo.Color) []byte {
	buf = append(buf, `<a:srgbClr val="`...)
	buf = append(buf, formatHexRGB(c)...)
	if c.A < 1.0-1e-4 {
		alpha := int(math.Round(clamp01(float64(c.A)) * 100000.0))
		buf = append(buf, `"><a:alpha val="`...)
		buf = strconv.AppendInt(buf, int64(alpha), 10)
		buf = append(buf, `"/></a:srgbClr>`...)
		return buf
	}
	return append(buf, `"/>`...)
}

// pptxAppendEffectsXML 将SceneEffects序列化为DrawingML<a:effectLst>节点（含prstShdw、outerShdw全参数、reflection与blur）
// 入参: buf 目标XML字节缓冲, eff 视觉特效配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendEffectsXML(buf []byte, eff *SceneEffects) []byte {
	if eff == nil || (eff.OuterShadow == nil && eff.InnerShadow == nil && eff.Glow == nil && eff.SoftEdge == nil && eff.Reflection == nil && eff.Blur == nil) {
		return buf
	}
	buf = append(buf, `<a:effectLst>`...)
	if eff.Blur != nil && eff.Blur.Radius > 0 {
		buf = append(buf, `<a:blur rad="`...)
		buf = strconv.AppendInt(buf, ptToEMU(eff.Blur.Radius), 10)
		if eff.Blur.Grow != nil {
			if *eff.Blur.Grow {
				buf = append(buf, `" grow="1`...)
			} else {
				buf = append(buf, `" grow="0`...)
			}
		}
		buf = append(buf, `"/>`...)
	}
	if eff.Glow != nil && eff.Glow.Radius > 0 {
		buf = append(buf, `<a:glow rad="`...)
		buf = strconv.AppendInt(buf, ptToEMU(eff.Glow.Radius), 10)
		buf = append(buf, `">`...)
		buf = pptxAppendColorXML(buf, eff.Glow.Color)
		buf = append(buf, `</a:glow>`...)
	}
	if eff.InnerShadow != nil {
		buf = append(buf, `<a:innerShdw blurRad="`...)
		buf = strconv.AppendInt(buf, ptToEMU(math.Max(eff.InnerShadow.Blur, 0)), 10)
		buf = append(buf, `" dist="`...)
		buf = strconv.AppendInt(buf, ptToEMU(math.Max(eff.InnerShadow.Dist, 0)), 10)
		buf = append(buf, `" dir="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(mod360(eff.InnerShadow.Dir)*60000.0)), 10)
		buf = append(buf, `">`...)
		buf = pptxAppendColorXML(buf, eff.InnerShadow.Color)
		buf = append(buf, `</a:innerShdw>`...)
	}
	if eff.OuterShadow != nil {
		if eff.OuterShadow.Preset != "" {
			buf = append(buf, `<a:prstShdw prst="`...)
			buf = appendXMLEscaped(buf, eff.OuterShadow.Preset)
			buf = append(buf, `" dist="`...)
			buf = strconv.AppendInt(buf, ptToEMU(math.Max(eff.OuterShadow.Dist, 0)), 10)
			buf = append(buf, `" dir="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(mod360(eff.OuterShadow.Dir)*60000.0)), 10)
			buf = append(buf, `">`...)
			buf = pptxAppendColorXML(buf, eff.OuterShadow.Color)
			buf = append(buf, `</a:prstShdw>`...)
		} else {
			buf = append(buf, `<a:outerShdw blurRad="`...)
			buf = strconv.AppendInt(buf, ptToEMU(math.Max(eff.OuterShadow.Blur, 0)), 10)
			buf = append(buf, `" dist="`...)
			buf = strconv.AppendInt(buf, ptToEMU(math.Max(eff.OuterShadow.Dist, 0)), 10)
			buf = append(buf, `" dir="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(mod360(eff.OuterShadow.Dir)*60000.0)), 10)
			if eff.OuterShadow.ScaleX != 0 && eff.OuterShadow.ScaleX != 1 {
				buf = append(buf, `" sx="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(eff.OuterShadow.ScaleX*100000.0)), 10)
			}
			if eff.OuterShadow.ScaleY != 0 && eff.OuterShadow.ScaleY != 1 {
				buf = append(buf, `" sy="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(eff.OuterShadow.ScaleY*100000.0)), 10)
			}
			if eff.OuterShadow.SkewX != 0 {
				buf = append(buf, `" kx="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(eff.OuterShadow.SkewX*60000.0)), 10)
			}
			if eff.OuterShadow.SkewY != 0 {
				buf = append(buf, `" ky="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(eff.OuterShadow.SkewY*60000.0)), 10)
			}
			if eff.OuterShadow.Align != "" {
				buf = append(buf, `" algn="`...)
				buf = appendXMLEscaped(buf, eff.OuterShadow.Align)
			}
			if eff.OuterShadow.RotWithShape != nil {
				if *eff.OuterShadow.RotWithShape {
					buf = append(buf, `" rotWithShape="1`...)
				} else {
					buf = append(buf, `" rotWithShape="0`...)
				}
			}
			buf = append(buf, `">`...)
			buf = pptxAppendColorXML(buf, eff.OuterShadow.Color)
			buf = append(buf, `</a:outerShdw>`...)
		}
	}
	if eff.Reflection != nil {
		buf = append(buf, `<a:reflection blurRad="`...)
		buf = strconv.AppendInt(buf, ptToEMU(math.Max(eff.Reflection.Blur, 0)), 10)
		buf = append(buf, `" stA="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(clamp01(eff.Reflection.StartAlpha)*100000.0)), 10)
		if eff.Reflection.StartPos != 0 {
			buf = append(buf, `" stPos="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(clamp01(eff.Reflection.StartPos)*100000.0)), 10)
		}
		buf = append(buf, `" endA="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(clamp01(eff.Reflection.EndAlpha)*100000.0)), 10)
		if eff.Reflection.HasEndPos || eff.Reflection.EndPos != 0 {
			buf = append(buf, `" endPos="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(clamp01(eff.Reflection.EndPos)*100000.0)), 10)
		}
		buf = append(buf, `" dist="`...)
		buf = strconv.AppendInt(buf, ptToEMU(math.Max(eff.Reflection.Dist, 0)), 10)
		buf = append(buf, `" dir="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(mod360(eff.Reflection.Dir)*60000.0)), 10)
		buf = append(buf, `" fadeDir="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(mod360(eff.Reflection.FadeDir)*60000.0)), 10)
		if eff.Reflection.ScaleX != 0 && eff.Reflection.ScaleX != 1 {
			buf = append(buf, `" sx="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(eff.Reflection.ScaleX*100000.0)), 10)
		}
		if eff.Reflection.ScaleY != 0 {
			buf = append(buf, `" sy="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(eff.Reflection.ScaleY*100000.0)), 10)
		}
		if eff.Reflection.SkewX != 0 {
			buf = append(buf, `" kx="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(eff.Reflection.SkewX*60000.0)), 10)
		}
		if eff.Reflection.SkewY != 0 {
			buf = append(buf, `" ky="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(eff.Reflection.SkewY*60000.0)), 10)
		}
		if eff.Reflection.Align != "" {
			buf = append(buf, `" algn="`...)
			buf = appendXMLEscaped(buf, eff.Reflection.Align)
		}
		if eff.Reflection.RotWithShape != nil {
			if *eff.Reflection.RotWithShape {
				buf = append(buf, `" rotWithShape="1`...)
			} else {
				buf = append(buf, `" rotWithShape="0`...)
			}
		}
		buf = append(buf, `"/>`...)
	}
	if eff.SoftEdge != nil && eff.SoftEdge.Radius > 0 {
		buf = append(buf, `<a:softEdge rad="`...)
		buf = strconv.AppendInt(buf, ptToEMU(eff.SoftEdge.Radius), 10)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</a:effectLst>`...)
}

// pptxIsValidArtisticEffectName 校验Office 2010+艺术滤镜XML元素本地名合法性
// 入参: name 艺术滤镜名称
// 返回: bool 是否为合法artistic*元素名
func pptxIsValidArtisticEffectName(name string) bool {
	if !strings.HasPrefix(name, "artistic") || len(name) <= len("artistic") {
		return false
	}
	for i := 0; i < len(name); i++ {
		c := name[i]
		if !((c >= 'a' && c <= 'z') || (c >= 'A' && c <= 'Z') || (c >= '0' && c <= '9')) {
			return false
		}
	}
	return true
}

// pptxAppendImageEffectsCoreXML 将SceneImageEffects中的ECMA-376标准<a:blip>直接子元素序列化至缓冲
// 入参: buf 目标XML字节缓冲, eff 图像色彩特效配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendImageEffectsCoreXML(buf []byte, eff *SceneImageEffects) []byte {
	if eff == nil {
		return buf
	}
	if eff.HasAlphaBiLevel {
		buf = append(buf, `<a:alphaBiLevel thresh="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(clamp01(eff.AlphaBiLevel)*100000.0)), 10)
		buf = append(buf, `"/>`...)
	}
	if eff.AlphaCeiling {
		buf = append(buf, `<a:alphaCeiling/>`...)
	}
	if eff.AlphaFloor {
		buf = append(buf, `<a:alphaFloor/>`...)
	}
	if eff.AlphaInv {
		buf = append(buf, `<a:alphaInv/>`...)
	}
	if eff.HasAlphaMod {
		buf = append(buf, `<a:alphaModFix amt="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(clamp01(eff.AlphaModFix)*100000.0)), 10)
		buf = append(buf, `"/>`...)
	}
	if eff.HasAlphaRepl {
		buf = append(buf, `<a:alphaRepl a="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(clamp01(eff.AlphaRepl)*100000.0)), 10)
		buf = append(buf, `"/>`...)
	}
	if eff.HasBiLevel {
		buf = append(buf, `<a:biLevel thresh="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(clamp01(eff.BiLevel)*100000.0)), 10)
		buf = append(buf, `"/>`...)
	}
	if eff.BlurRadius > 0 {
		buf = append(buf, `<a:blur rad="`...)
		buf = strconv.AppendInt(buf, ptToEMU(eff.BlurRadius), 10)
		buf = append(buf, '"')
		if eff.BlurGrow != nil {
			if *eff.BlurGrow {
				buf = append(buf, ` grow="1"`...)
			} else {
				buf = append(buf, ` grow="0"`...)
			}
		}
		buf = append(buf, `/>`...)
	}
	if eff.ColorFrom != nil && eff.ColorTo != nil {
		buf = append(buf, `<a:clrChange><a:clrFrom>`...)
		buf = pptxAppendColorXML(buf, *eff.ColorFrom)
		buf = append(buf, `</a:clrFrom><a:clrTo>`...)
		buf = pptxAppendColorXML(buf, *eff.ColorTo)
		buf = append(buf, `</a:clrTo></a:clrChange>`...)
	}
	if eff.ColorReplace != nil {
		buf = append(buf, `<a:clrRepl>`...)
		buf = pptxAppendColorXML(buf, *eff.ColorReplace)
		buf = append(buf, `</a:clrRepl>`...)
	}
	if eff.HasDuotone {
		buf = append(buf, `<a:duotone>`...)
		buf = pptxAppendColorXML(buf, eff.Duotone[0])
		buf = pptxAppendColorXML(buf, eff.Duotone[1])
		buf = append(buf, `</a:duotone>`...)
	}
	if eff.FillOverlayColor != nil {
		blend := strings.TrimSpace(eff.FillOverlayBlend)
		if blend == "" {
			blend = "over"
		}
		buf = append(buf, `<a:fillOverlay blend="`...)
		buf = appendXMLEscaped(buf, blend)
		buf = append(buf, `"><a:solidFill>`...)
		buf = pptxAppendColorXML(buf, *eff.FillOverlayColor)
		buf = append(buf, `</a:solidFill></a:fillOverlay>`...)
	}
	if eff.Grayscale {
		buf = append(buf, `<a:grayscl/>`...)
	}
	if eff.HasHSL {
		buf = append(buf, `<a:hsl hue="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(eff.HSLHue*60000.0)), 10)
		buf = append(buf, `" sat="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(eff.HSLSat*100000.0)), 10)
		buf = append(buf, `" lum="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(eff.HSLLum*100000.0)), 10)
		buf = append(buf, `"/>`...)
	}
	if eff.Luminance != 0 || eff.Contrast != 0 {
		buf = append(buf, `<a:lum bright="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(eff.Luminance*100000.0)), 10)
		buf = append(buf, `" contrast="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(eff.Contrast*100000.0)), 10)
		buf = append(buf, `"/>`...)
	}
	if eff.HasTint {
		buf = append(buf, `<a:tint hue="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(eff.TintHue*60000.0)), 10)
		buf = append(buf, `" amt="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(eff.TintAmt*100000.0)), 10)
		buf = append(buf, `"/>`...)
	}
	return buf
}

// pptxAppendImageEffectsExtXML 将SceneImageEffects中的Office 2010+现代调色、抠图与艺术滤镜序列化为<a:ext>扩展节点
// 入参: buf 目标XML字节缓冲, eff 图像色彩特效配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendImageEffectsExtXML(buf []byte, eff *SceneImageEffects) []byte {
	if eff == nil {
		return buf
	}
	hasArt := pptxIsValidArtisticEffectName(eff.ArtisticEffect)
	hasCT := eff.HasColorTemp && eff.ColorTemp > 0
	if !eff.HasBrightContrast && !eff.HasSaturation && !hasCT && !eff.HasSharpenSoften && !eff.HasBgRemoval && !hasArt {
		return buf
	}
	buf = append(buf, `<a:ext uri="{BEBA8EAE-BF5A-486C-A8C5-ECC9F3942E4B}"><a14:imgProps xmlns:a14="`...)
	buf = append(buf, pptxNSA14...)
	buf = append(buf, `"><a14:imgLayer>`...)
	if eff.HasBrightContrast {
		buf = append(buf, `<a14:imgEffect><a14:brightnessContrast bright="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(eff.Brightness*100000.0)), 10)
		buf = append(buf, `" contrast="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(eff.ImgContrast*100000.0)), 10)
		buf = append(buf, `"/></a14:imgEffect>`...)
	}
	if eff.HasSaturation {
		buf = append(buf, `<a14:imgEffect><a14:saturation sat="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(math.Max(0, eff.Saturation)*100000.0)), 10)
		buf = append(buf, `"/></a14:imgEffect>`...)
	}
	if hasCT {
		buf = append(buf, `<a14:imgEffect><a14:colorTemperature colorTemp="`...)
		buf = strconv.AppendFloat(buf, eff.ColorTemp, 'f', -1, 64)
		buf = append(buf, `"/></a14:imgEffect>`...)
	}
	if eff.HasSharpenSoften {
		buf = append(buf, `<a14:imgEffect><a14:sharpenSoften amount="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(eff.SharpenSoften*100000.0)), 10)
		buf = append(buf, `"/></a14:imgEffect>`...)
	}
	if eff.HasBgRemoval {
		buf = append(buf, `<a14:imgEffect><a14:backgroundRemoval`...)
		if !eff.BgRemovalRect.Empty() {
			l := int64(math.Round(eff.BgRemovalRect.Min.X * 100000.0))
			t := int64(math.Round(eff.BgRemovalRect.Min.Y * 100000.0))
			r := int64(math.Round((1.0 - eff.BgRemovalRect.Max.X) * 100000.0))
			b := int64(math.Round((1.0 - eff.BgRemovalRect.Max.Y) * 100000.0))
			buf = append(buf, ` l="`...)
			buf = strconv.AppendInt(buf, l, 10)
			buf = append(buf, `" t="`...)
			buf = strconv.AppendInt(buf, t, 10)
			buf = append(buf, `" r="`...)
			buf = strconv.AppendInt(buf, r, 10)
			buf = append(buf, `" b="`...)
			buf = strconv.AppendInt(buf, b, 10)
			buf = append(buf, '"')
		}
		buf = append(buf, `/></a14:imgEffect>`...)
	}
	if hasArt {
		buf = append(buf, `<a14:imgEffect><a14:`...)
		buf = append(buf, eff.ArtisticEffect...)
		if eff.ArtisticTrans > 0 {
			buf = append(buf, ` trans="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(clamp01(eff.ArtisticTrans)*100000.0)), 10)
			buf = append(buf, '"')
		}
		if eff.ArtisticRadius > 0 {
			buf = append(buf, ` radius="`...)
			buf = strconv.AppendFloat(buf, eff.ArtisticRadius, 'f', -1, 64)
			buf = append(buf, '"')
		}
		if eff.ArtisticAmount != 0 {
			buf = append(buf, ` detail="`...)
			buf = strconv.AppendFloat(buf, eff.ArtisticAmount, 'f', -1, 64)
			buf = append(buf, '"')
		}
		if eff.ArtisticScale > 0 {
			buf = append(buf, ` scaling="`...)
			buf = strconv.AppendFloat(buf, eff.ArtisticScale, 'f', -1, 64)
			buf = append(buf, '"')
		}
		if eff.ArtisticCrackSpace > 0 {
			buf = append(buf, ` crackSpacing="`...)
			buf = strconv.AppendFloat(buf, eff.ArtisticCrackSpace, 'f', -1, 64)
			buf = append(buf, '"')
		}
		buf = append(buf, `/></a14:imgEffect>`...)
	}
	return append(buf, `</a14:imgLayer></a14:imgProps></a:ext>`...)
}

// pptxAppendImageEffectsXML 将SceneImageEffects全部标准特效与Office 2010+扩展艺术滤镜序列化为<a:blip>内部子元素
// 入参: buf 目标XML字节缓冲, eff 图像色彩特效配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendImageEffectsXML(buf []byte, eff *SceneImageEffects) []byte {
	if eff == nil {
		return buf
	}
	buf = pptxAppendImageEffectsCoreXML(buf, eff)
	if ext := pptxAppendImageEffectsExtXML(nil, eff); len(ext) > 0 {
		buf = append(buf, `<a:extLst>`...)
		buf = append(buf, ext...)
		buf = append(buf, `</a:extLst>`...)
	}
	return buf
}

// pptxAppendSrcRectXML 将归一化可见裁剪矩形序列化为DrawingML<a:srcRect>节点
// 入参: buf 目标XML字节缓冲, crop 归一化裁剪区域
// 返回: []byte 追加后的XML字节切片
func pptxAppendSrcRectXML(buf []byte, crop gfxgo.Rect) []byte {
	if crop.Empty() {
		return buf
	}
	l := crop.Min.X
	t := crop.Min.Y
	r := 1.0 - crop.Max.X
	b := 1.0 - crop.Max.Y
	if math.Abs(l) < 1e-6 && math.Abs(t) < 1e-6 && math.Abs(r) < 1e-6 && math.Abs(b) < 1e-6 {
		return buf
	}
	buf = append(buf, `<a:srcRect l="`...)
	buf = strconv.AppendInt(buf, int64(math.Round(l*100000.0)), 10)
	buf = append(buf, `" t="`...)
	buf = strconv.AppendInt(buf, int64(math.Round(t*100000.0)), 10)
	buf = append(buf, `" r="`...)
	buf = strconv.AppendInt(buf, int64(math.Round(r*100000.0)), 10)
	buf = append(buf, `" b="`...)
	buf = strconv.AppendInt(buf, int64(math.Round(b*100000.0)), 10)
	return append(buf, `"/>`...)
}

// pptxAppendPaintXML 将ScenePaint序列化为无外部媒体依赖的DrawingML填充节点
// 入参: buf 目标XML字节缓冲, paint 填充画刷配置, bounds 目标包围盒(pt)
// 返回: []byte 追加后的XML字节切片
func pptxAppendPaintXML(buf []byte, paint *ScenePaint, bounds gfxgo.Rect) []byte {
	return pptxAppendPaintXMLWithMedia(buf, paint, bounds, nil)
}

// pptxAppendPaintXMLWithMedia 将ScenePaint序列化为全类型DrawingML填充节点（支持纯色、线性/径向/路径渐变精准起止、图案与图片平铺）
// 入参: buf 目标XML字节缓冲, paint 填充画刷配置, bounds 目标包围盒(pt), addMedia 注册图片媒体并返回关系ID的回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendPaintXMLWithMedia(buf []byte, paint *ScenePaint, bounds gfxgo.Rect, addMedia func([]byte, string) (string, bool)) []byte {
	if paint == nil || paint.Kind == ScenePaintNone {
		return append(buf, `<a:noFill/>`...)
	}
	switch paint.Kind {
	case ScenePaintSolid:
		buf = append(buf, `<a:solidFill>`...)
		buf = pptxAppendColorXML(buf, paint.Color)
		return append(buf, `</a:solidFill>`...)
	case ScenePaintLinear:
		if len(paint.Stops) == 0 {
			return append(buf, `<a:noFill/>`...)
		}
		buf = append(buf, `<a:gradFill`...)
		if paint.RotWithShape != nil {
			if *paint.RotWithShape {
				buf = append(buf, ` rotWithShape="1"`...)
			} else {
				buf = append(buf, ` rotWithShape="0"`...)
			}
		}
		buf = append(buf, `><a:gsLst>`...)
		for _, s := range paint.Stops {
			pos := int64(math.Round(clamp01(s.Offset) * 100000.0))
			buf = append(buf, `<a:gs pos="`...)
			buf = strconv.AppendInt(buf, pos, 10)
			buf = append(buf, `">`...)
			buf = pptxAppendColorXML(buf, s.Color)
			buf = append(buf, `</a:gs>`...)
		}
		angDeg := mod360(math.Atan2(paint.End.Y-paint.Start.Y, paint.End.X-paint.Start.X) * 180.0 / math.Pi)
		angVal := int64(math.Round(angDeg * 60000.0))
		buf = append(buf, `</a:gsLst><a:lin ang="`...)
		buf = strconv.AppendInt(buf, angVal, 10)
		buf = append(buf, `" scaled="1"/>`...)
		if bounds.Width() > 1e-6 && bounds.Height() > 1e-6 {
			minX := math.Min(paint.Start.X, paint.End.X)
			maxX := math.Max(paint.Start.X, paint.End.X)
			minY := math.Min(paint.Start.Y, paint.End.Y)
			maxY := math.Max(paint.Start.Y, paint.End.Y)
			tl := (minX - bounds.Min.X) / bounds.Width()
			tr := (bounds.Max.X - maxX) / bounds.Width()
			tt := (minY - bounds.Min.Y) / bounds.Height()
			tb := (bounds.Max.Y - maxY) / bounds.Height()
			if math.Abs(paint.End.X-paint.Start.X) < 1e-3 {
				tl, tr = 0, 0
			}
			if math.Abs(paint.End.Y-paint.Start.Y) < 1e-3 {
				tt, tb = 0, 0
			}
			if (tl > 0.01 || tr > 0.01 || tt > 0.01 || tb > 0.01) && tl+tr < 0.99 && tt+tb < 0.99 {
				buf = append(buf, `<a:tileRect l="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(tl*100000.0)), 10)
				buf = append(buf, `" t="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(tt*100000.0)), 10)
				buf = append(buf, `" r="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(tr*100000.0)), 10)
				buf = append(buf, `" b="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(tb*100000.0)), 10)
				buf = append(buf, `"/>`...)
			}
		}
		return append(buf, `</a:gradFill>`...)
	case ScenePaintRadial, ScenePaintPathGradient:
		if len(paint.Stops) == 0 {
			return append(buf, `<a:noFill/>`...)
		}
		buf = append(buf, `<a:gradFill`...)
		if paint.RotWithShape != nil {
			if *paint.RotWithShape {
				buf = append(buf, ` rotWithShape="1"`...)
			} else {
				buf = append(buf, ` rotWithShape="0"`...)
			}
		}
		buf = append(buf, `><a:gsLst>`...)
		for _, s := range paint.Stops {
			pos := int64(math.Round(clamp01(s.Offset) * 100000.0))
			buf = append(buf, `<a:gs pos="`...)
			buf = strconv.AppendInt(buf, pos, 10)
			buf = append(buf, `">`...)
			buf = pptxAppendColorXML(buf, s.Color)
			buf = append(buf, `</a:gs>`...)
		}
		pathType := paint.PathType
		if pathType == "" {
			if paint.Kind == ScenePaintPathGradient {
				pathType = "rect"
			} else {
				pathType = "circle"
			}
		}
		var l, t, r, b int64
		if paint.FillToRect != [4]float64{} {
			l = int64(math.Round(clamp01(paint.FillToRect[0]) * 100000.0))
			t = int64(math.Round(clamp01(paint.FillToRect[1]) * 100000.0))
			r = int64(math.Round(clamp01(paint.FillToRect[2]) * 100000.0))
			b = int64(math.Round(clamp01(paint.FillToRect[3]) * 100000.0))
		} else {
			fx, fy := 0.5, 0.5
			if bounds.Width() > 0 {
				fx = clamp01((paint.Start.X - bounds.Min.X) / bounds.Width())
			}
			if bounds.Height() > 0 {
				fy = clamp01((paint.Start.Y - bounds.Min.Y) / bounds.Height())
			}
			l = int64(math.Round(fx * 100000.0))
			t = int64(math.Round(fy * 100000.0))
			r = int64(math.Round((1.0 - fx) * 100000.0))
			b = int64(math.Round((1.0 - fy) * 100000.0))
		}
		buf = append(buf, `</a:gsLst><a:path path="`...)
		buf = appendXMLEscaped(buf, pathType)
		buf = append(buf, `"><a:fillToRect l="`...)
		buf = strconv.AppendInt(buf, l, 10)
		buf = append(buf, `" t="`...)
		buf = strconv.AppendInt(buf, t, 10)
		buf = append(buf, `" r="`...)
		buf = strconv.AppendInt(buf, r, 10)
		buf = append(buf, `" b="`...)
		buf = strconv.AppendInt(buf, b, 10)
		return append(buf, `"/></a:path></a:gradFill>`...)
	case ScenePaintPattern:
		pat := paint.Pattern
		if pat == "" {
			pat = "pct50"
		}
		buf = append(buf, `<a:pattFill prst="`...)
		buf = appendXMLEscaped(buf, pat)
		buf = append(buf, `"><a:fgClr>`...)
		buf = pptxAppendColorXML(buf, paint.Color)
		buf = append(buf, `</a:fgClr><a:bgClr>`...)
		buf = pptxAppendColorXML(buf, paint.BgColor)
		return append(buf, `</a:bgClr></a:pattFill>`...)
	case ScenePaintImage:
		if addMedia == nil || len(paint.ImageData) == 0 {
			return append(buf, `<a:noFill/>`...)
		}
		rid, ok := addMedia(paint.ImageData, paint.ImageFormat)
		if !ok {
			return append(buf, `<a:noFill/>`...)
		}
		buf = append(buf, `<a:blipFill`...)
		if paint.RotWithShape != nil {
			if *paint.RotWithShape {
				buf = append(buf, ` rotWithShape="1"`...)
			} else {
				buf = append(buf, ` rotWithShape="0"`...)
			}
		}
		buf = append(buf, `><a:blip r:embed="`...)
		buf = appendXMLEscaped(buf, rid)
		if paint.ImageEffects != nil {
			buf = append(buf, `">`...)
			buf = pptxAppendImageEffectsXML(buf, paint.ImageEffects)
			buf = append(buf, `</a:blip>`...)
		} else {
			buf = append(buf, `"/>`...)
		}
		buf = pptxAppendSrcRectXML(buf, paint.Crop)
		if paint.Tile {
			buf = append(buf, `<a:tile`...)
			if paint.TileOffsetX != 0 {
				buf = append(buf, ` tx="`...)
				buf = strconv.AppendInt(buf, ptToEMU(paint.TileOffsetX), 10)
				buf = append(buf, '"')
			}
			if paint.TileOffsetY != 0 {
				buf = append(buf, ` ty="`...)
				buf = strconv.AppendInt(buf, ptToEMU(paint.TileOffsetY), 10)
				buf = append(buf, '"')
			}
			if paint.TileScaleX > 0 && paint.TileScaleX != 1 {
				buf = append(buf, ` sx="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(paint.TileScaleX*100000.0)), 10)
				buf = append(buf, '"')
			}
			if paint.TileScaleY > 0 && paint.TileScaleY != 1 {
				buf = append(buf, ` sy="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(paint.TileScaleY*100000.0)), 10)
				buf = append(buf, '"')
			}
			if paint.TileFlip != "" {
				buf = append(buf, ` flip="`...)
				buf = appendXMLEscaped(buf, paint.TileFlip)
				buf = append(buf, '"')
			}
			if paint.TileAlign != "" {
				buf = append(buf, ` algn="`...)
				buf = appendXMLEscaped(buf, paint.TileAlign)
				buf = append(buf, '"')
			}
			return append(buf, `/></a:blipFill>`...)
		}
		return append(buf, `<a:stretch><a:fillRect/></a:stretch></a:blipFill>`...)
	}
	return append(buf, `<a:noFill/>`...)
}

// pptxAppendLineEndXML 将SceneLineEnd序列化为<a:headEnd>或<a:tailEnd>节点
// 入参: buf 目标XML字节缓冲, tag 端点XML标签名, end 线端箭头样式
// 返回: []byte 追加后的XML字节切片
func pptxAppendLineEndXML(buf []byte, tag string, end *SceneLineEnd) []byte {
	if end == nil || end.Type == "" || end.Type == "none" {
		return buf
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, ` type="`...)
	buf = appendXMLEscaped(buf, end.Type)
	buf = append(buf, '"')
	if end.Width != "" {
		buf = append(buf, ` w="`...)
		buf = appendXMLEscaped(buf, end.Width)
		buf = append(buf, '"')
	}
	if end.Length != "" {
		buf = append(buf, ` len="`...)
		buf = appendXMLEscaped(buf, end.Length)
		buf = append(buf, '"')
	}
	return append(buf, `/>`...)
}

// pptxAppendStrokeXML 将SceneStroke序列化为无外部媒体依赖的DrawingML<a:ln>或边框节点
// 入参: buf 目标XML字节缓冲, tag 描边或边框XML标签名, st 描边样式配置, bounds 目标包围盒(pt)
// 返回: []byte 追加后的XML字节切片
func pptxAppendStrokeXML(buf []byte, tag string, st *SceneStroke, bounds gfxgo.Rect) []byte {
	return pptxAppendStrokeXMLWithMedia(buf, tag, st, bounds, nil)
}

// pptxAppendStrokeXMLWithMedia 将SceneStroke序列化为DrawingML<a:ln>或边框节点（含复合线型、对齐、起止箭头与图片画刷）
// 入参: buf 目标XML字节缓冲, tag 描边或边框XML标签名, st 描边样式配置, bounds 目标包围盒(pt), addMedia 注册图片媒体并返回关系ID的回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendStrokeXMLWithMedia(buf []byte, tag string, st *SceneStroke, bounds gfxgo.Rect, addMedia func([]byte, string) (string, bool)) []byte {
	if st == nil {
		return buf
	}
	if st.Paint.Kind == ScenePaintNone {
		buf = append(buf, '<')
		buf = append(buf, tag...)
		buf = append(buf, `><a:noFill/></`...)
		buf = append(buf, tag...)
		return append(buf, '>')
	}
	w := st.Width
	if w <= 0 {
		w = 0.75
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, ` w="`...)
	buf = strconv.AppendInt(buf, ptToEMU(w), 10)
	buf = append(buf, '"')
	switch st.Cap {
	case gfxgo.CapRound:
		buf = append(buf, ` cap="rnd"`...)
	case gfxgo.CapSquare:
		buf = append(buf, ` cap="sq"`...)
	default:
		buf = append(buf, ` cap="flat"`...)
	}
	if st.Compound != "" {
		buf = append(buf, ` cmpd="`...)
		buf = appendXMLEscaped(buf, st.Compound)
		buf = append(buf, '"')
	}
	if st.Align != "" {
		buf = append(buf, ` algn="`...)
		buf = appendXMLEscaped(buf, st.Align)
		buf = append(buf, '"')
	}
	buf = append(buf, '>')
	buf = pptxAppendPaintXMLWithMedia(buf, &st.Paint, bounds, addMedia)
	if len(st.Dash) >= 2 {
		buf = append(buf, `<a:custDash>`...)
		for i := 0; i+1 < len(st.Dash); i += 2 {
			d := int64(math.Round(st.Dash[i] / w * 100000.0))
			sp := int64(math.Round(st.Dash[i+1] / w * 100000.0))
			if d < 1000 {
				d = 1000
			}
			if sp < 1000 {
				sp = 1000
			}
			buf = append(buf, `<a:ds d="`...)
			buf = strconv.AppendInt(buf, d, 10)
			buf = append(buf, `" sp="`...)
			buf = strconv.AppendInt(buf, sp, 10)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</a:custDash>`...)
	} else {
		buf = append(buf, `<a:prstDash val="solid"/>`...)
	}
	switch st.Join {
	case gfxgo.JoinRound:
		buf = append(buf, `<a:round/>`...)
	case gfxgo.JoinBevel:
		buf = append(buf, `<a:bevel/>`...)
	default:
		lim := int64(800000)
		if st.MiterLimit > 0 {
			lim = int64(math.Round(st.MiterLimit * 100000.0))
		}
		buf = append(buf, `<a:miter lim="`...)
		buf = strconv.AppendInt(buf, lim, 10)
		buf = append(buf, `"/>`...)
	}
	buf = pptxAppendLineEndXML(buf, "a:headEnd", st.HeadEnd)
	buf = pptxAppendLineEndXML(buf, "a:tailEnd", st.TailEnd)
	buf = append(buf, "</"...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// pptxAppendCustomGeometryXML 将完整公开CustomGeometry（含avLst/gdLst/rect/pathLst导引公式与指令）序列化为ECMA-376<a:custGeom>节点
// 入参: buf 目标XML字节缓冲, cg 自定义几何定义指针, wPt 形状宽度(pt), hPt 形状高度(pt)
// 返回: []byte 追加后的XML字节切片
func pptxAppendCustomGeometryXML(buf []byte, cg *CustomGeometry, wPt, hPt float64) []byte {
	if cg == nil {
		return buf
	}
	buf = append(buf, `<a:custGeom>`...)
	if len(cg.AdjustValues) == 0 {
		buf = append(buf, `<a:avLst/>`...)
	} else {
		buf = append(buf, `<a:avLst>`...)
		for _, g := range cg.AdjustValues {
			buf = append(buf, `<a:gd name="`...)
			buf = appendXMLEscaped(buf, g.Name)
			buf = append(buf, `" fmla="`...)
			buf = appendXMLEscaped(buf, g.Formula)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</a:avLst>`...)
	}
	if len(cg.Guides) == 0 {
		buf = append(buf, `<a:gdLst/>`...)
	} else {
		buf = append(buf, `<a:gdLst>`...)
		for _, g := range cg.Guides {
			buf = append(buf, `<a:gd name="`...)
			buf = appendXMLEscaped(buf, g.Name)
			buf = append(buf, `" fmla="`...)
			buf = appendXMLEscaped(buf, g.Formula)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</a:gdLst>`...)
	}
	buf = append(buf, `<a:ahLst/><a:cxnLst/>`...)
	if cg.TextRect != nil {
		l, t, r, b := cg.TextRect.Left, cg.TextRect.Top, cg.TextRect.Right, cg.TextRect.Bottom
		if l == "" {
			l = "l"
		}
		if t == "" {
			t = "t"
		}
		if r == "" {
			r = "r"
		}
		if b == "" {
			b = "b"
		}
		buf = append(buf, `<a:rect l="`...)
		buf = appendXMLEscaped(buf, l)
		buf = append(buf, `" t="`...)
		buf = appendXMLEscaped(buf, t)
		buf = append(buf, `" r="`...)
		buf = appendXMLEscaped(buf, r)
		buf = append(buf, `" b="`...)
		buf = appendXMLEscaped(buf, b)
		buf = append(buf, `"/>`...)
	} else {
		buf = append(buf, `<a:rect l="l" t="t" r="r" b="b"/>`...)
	}
	buf = append(buf, `<a:pathLst>`...)
	for _, p := range cg.Paths {
		buf = append(buf, `<a:path`...)
		if p.Width > 0 {
			buf = append(buf, ` w="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(p.Width)), 10)
			buf = append(buf, '"')
		} else if wPt > 0 {
			buf = append(buf, ` w="`...)
			buf = strconv.AppendInt(buf, ptToEMU(wPt), 10)
			buf = append(buf, '"')
		}
		if p.Height > 0 {
			buf = append(buf, ` h="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(p.Height)), 10)
			buf = append(buf, '"')
		} else if hPt > 0 {
			buf = append(buf, ` h="`...)
			buf = strconv.AppendInt(buf, ptToEMU(hPt), 10)
			buf = append(buf, '"')
		}
		if p.Fill != "" && p.Fill != "norm" {
			buf = append(buf, ` fill="`...)
			buf = appendXMLEscaped(buf, p.Fill)
			buf = append(buf, '"')
		}
		if !p.Stroke {
			buf = append(buf, ` stroke="0"`...)
		}
		if !p.ExtrusionOK {
			buf = append(buf, ` extrusionOk="0"`...)
		}
		buf = append(buf, '>')
		appendPts := func(pts [][2]string) {
			for _, pt := range pts {
				buf = append(buf, `<a:pt x="`...)
				buf = appendXMLEscaped(buf, pt[0])
				buf = append(buf, `" y="`...)
				buf = appendXMLEscaped(buf, pt[1])
				buf = append(buf, `"/>`...)
			}
		}
		for _, cmd := range p.Commands {
			switch strings.ToLower(strings.TrimSpace(cmd.Kind)) {
			case "moveto":
				buf = append(buf, `<a:moveTo>`...)
				appendPts(cmd.Points[:min(len(cmd.Points), 1)])
				buf = append(buf, `</a:moveTo>`...)
			case "lnto", "lineto":
				buf = append(buf, `<a:lnTo>`...)
				appendPts(cmd.Points[:min(len(cmd.Points), 1)])
				buf = append(buf, `</a:lnTo>`...)
			case "quadbezto":
				buf = append(buf, `<a:quadBezTo>`...)
				appendPts(cmd.Points[:min(len(cmd.Points), 2)])
				buf = append(buf, `</a:quadBezTo>`...)
			case "cubicbezto":
				buf = append(buf, `<a:cubicBezTo>`...)
				appendPts(cmd.Points[:min(len(cmd.Points), 3)])
				buf = append(buf, `</a:cubicBezTo>`...)
			case "arcto":
				buf = append(buf, `<a:arcTo wR="`...)
				buf = appendXMLEscaped(buf, cmd.WR)
				buf = append(buf, `" hR="`...)
				buf = appendXMLEscaped(buf, cmd.HR)
				buf = append(buf, `" stAng="`...)
				buf = appendXMLEscaped(buf, cmd.StartAngle)
				buf = append(buf, `" swAng="`...)
				buf = appendXMLEscaped(buf, cmd.SwingAngle)
				buf = append(buf, `"/>`...)
			case "close":
				buf = append(buf, `<a:close/>`...)
			}
		}
		buf = append(buf, `</a:path>`...)
	}
	return append(buf, `</a:pathLst></a:custGeom>`...)
}

// pptxAppendCustomGeomXML 将任意gfxgo.Path（含曲线、多边形与带孔路径）序列化为精确ECMA-376<a:custGeom>节点
// 入参: buf 目标XML字节缓冲, p 自定义矢量路径, wPt 形状宽度(pt), hPt 形状高度(pt)
// 返回: []byte 追加后的XML字节切片
func pptxAppendCustomGeomXML(buf []byte, p gfxgo.Path, wPt, hPt float64) []byte {
	wEMU := ptToEMU(wPt)
	hEMU := ptToEMU(hPt)
	if wEMU <= 0 {
		wEMU = max(ptToEMU(p.Bounds().Width()), 1)
	}
	if hEMU <= 0 {
		hEMU = max(ptToEMU(p.Bounds().Height()), 1)
	}
	curves := p.ToCurves(0.05)
	buf = append(buf, `<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="l" t="t" r="r" b="b"/><a:pathLst><a:path w="`...)
	buf = strconv.AppendInt(buf, wEMU, 10)
	buf = append(buf, `" h="`...)
	buf = strconv.AppendInt(buf, hEMU, 10)
	buf = append(buf, `">`...)
	appendPt := func(pt gfxgo.Point) {
		buf = append(buf, `<a:pt x="`...)
		buf = strconv.AppendInt(buf, ptToEMU(pt.X), 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, ptToEMU(pt.Y), 10)
		buf = append(buf, `"/>`...)
	}
	for seg := range curves.Segments() {
		switch seg.Verb {
		case gfxgo.VerbMove:
			buf = append(buf, `<a:moveTo>`...)
			appendPt(seg.P0)
			buf = append(buf, `</a:moveTo>`...)
		case gfxgo.VerbLine:
			buf = append(buf, `<a:lnTo>`...)
			appendPt(seg.P0)
			buf = append(buf, `</a:lnTo>`...)
		case gfxgo.VerbQuad:
			buf = append(buf, `<a:quadBezTo>`...)
			appendPt(seg.P0)
			appendPt(seg.P1)
			buf = append(buf, `</a:quadBezTo>`...)
		case gfxgo.VerbCubic:
			buf = append(buf, `<a:cubicBezTo>`...)
			appendPt(seg.P0)
			appendPt(seg.P1)
			appendPt(seg.P2)
			buf = append(buf, `</a:cubicBezTo>`...)
		case gfxgo.VerbClose:
			buf = append(buf, `<a:close/>`...)
		}
	}
	return append(buf, `</a:path></a:pathLst></a:custGeom>`...)
}

// pptxAppendPresetGeomXML 将预设几何名与有序调整手柄参数序列化为<a:prstGeom>节点
// 入参: buf 目标XML字节缓冲, preset 预设几何类型名, adjusts 调整手柄参数映射
// 返回: []byte 追加后的XML字节切片
func pptxAppendPresetGeomXML(buf []byte, preset string, adjusts map[string]float64) []byte {
	if preset == "" {
		preset = "rect"
	}
	buf = append(buf, `<a:prstGeom prst="`...)
	buf = appendXMLEscaped(buf, preset)
	if len(adjusts) == 0 {
		return append(buf, `"><a:avLst/></a:prstGeom>`...)
	}
	keys := make([]string, 0, len(adjusts))
	for k := range adjusts {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	buf = append(buf, `"><a:avLst>`...)
	for _, k := range keys {
		buf = append(buf, `<a:gd name="`...)
		buf = appendXMLEscaped(buf, k)
		buf = append(buf, `" fmla="val `...)
		buf = strconv.AppendInt(buf, int64(math.Round(adjusts[k])), 10)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</a:avLst></a:prstGeom>`...)
}

// pptxAppendXfrmXML 序列化DrawingML二维变换节点(<a:xfrm>或<p:xfrm>)
// 入参: buf 目标XML字节缓冲, tag 变换XML标签名, bounds 元素包围盒(pt), rot 顺时针旋转角度(度), flipH 是否水平翻转, flipV 是否垂直翻转, hasCh 是否输出组合子坐标系, chBounds 组合子坐标系包围盒(pt)
// 返回: []byte 追加后的XML字节切片
func pptxAppendXfrmXML(buf []byte, tag string, bounds gfxgo.Rect, rot float64, flipH, flipV, hasCh bool, chBounds gfxgo.Rect) []byte {
	buf = append(buf, '<')
	buf = append(buf, tag...)
	if math.Abs(rot) > 1e-6 {
		buf = append(buf, ` rot="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(rot*60000.0)), 10)
		buf = append(buf, '"')
	}
	if flipH {
		buf = append(buf, ` flipH="1"`...)
	}
	if flipV {
		buf = append(buf, ` flipV="1"`...)
	}
	buf = append(buf, `><a:off x="`...)
	buf = strconv.AppendInt(buf, ptToEMU(bounds.Min.X), 10)
	buf = append(buf, `" y="`...)
	buf = strconv.AppendInt(buf, ptToEMU(bounds.Min.Y), 10)
	buf = append(buf, `"/><a:ext cx="`...)
	buf = strconv.AppendInt(buf, ptToEMU(math.Max(bounds.Width(), 0)), 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, ptToEMU(math.Max(bounds.Height(), 0)), 10)
	buf = append(buf, `"/>`...)
	if hasCh {
		buf = append(buf, `<a:chOff x="`...)
		buf = strconv.AppendInt(buf, ptToEMU(chBounds.Min.X), 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, ptToEMU(chBounds.Min.Y), 10)
		buf = append(buf, `"/><a:chExt cx="`...)
		buf = strconv.AppendInt(buf, ptToEMU(math.Max(chBounds.Width(), 0)), 10)
		buf = append(buf, `" cy="`...)
		buf = strconv.AppendInt(buf, ptToEMU(math.Max(chBounds.Height(), 0)), 10)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, "</"...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// pptxAlignToDML 将标准段落对齐名映射为DrawingML algn属性值
// 入参: align 标准段落对齐方式
// 返回: string DrawingML对齐属性值
func pptxAlignToDML(align string) string {
	switch strings.ToLower(align) {
	case "center", "ctr":
		return "ctr"
	case "right", "r":
		return "r"
	case "justify", "just":
		return "just"
	case "justlow":
		return "justLow"
	case "dist":
		return "dist"
	case "thaidist", "thai_dist":
		return "thaiDist"
	case "left", "l":
		return "l"
	}
	return ""
}

// pptxVAlignToDML 将标准垂直对齐名映射为DrawingML anchor属性值
// 入参: valign 标准垂直对齐方式
// 返回: string DrawingML锚点对齐属性值
func pptxVAlignToDML(valign string) string {
	switch strings.ToLower(valign) {
	case "middle", "ctr", "center":
		return "ctr"
	case "bottom", "b":
		return "b"
	default:
		return "t"
	}
}

// pptxUnderlineToDML 将标准下划线样式名映射为DrawingML ST_TextUnderlineType值
// 入参: underline 是否启用下划线, style 显式下划线样式名
// 返回: string DrawingML下划线属性值
func pptxUnderlineToDML(underline bool, style string) string {
	if style != "" && style != "none" {
		switch style {
		case "single", "sng":
			return "sng"
		case "double", "dbl":
			return "dbl"
		case "thick", "heavy":
			return "heavy"
		case "words":
			return "words"
		case "dotted":
			return "dotted"
		case "dashed", "dash":
			return "dash"
		case "dotDash":
			return "dotDash"
		case "dotDotDash":
			return "dotDotDash"
		case "wave", "wavy":
			return "wavy"
		default:
			return style
		}
	}
	if underline {
		return "sng"
	}
	return ""
}

// pptxAppendWarpXML 将艺术字变形预设与调整参数序列化为<a:prstTxWarp>节点
// 入参: buf 目标XML字节缓冲, warp 艺术字变形预设名, adjusts 变形调整参数映射
// 返回: []byte 追加后的XML字节切片
func pptxAppendWarpXML(buf []byte, warp string, adjusts map[string]float64) []byte {
	if warp == "" {
		return buf
	}
	buf = append(buf, `<a:prstTxWarp prst="`...)
	buf = appendXMLEscaped(buf, warp)
	if len(adjusts) == 0 {
		return append(buf, `"><a:avLst/></a:prstTxWarp>`...)
	}
	keys := make([]string, 0, len(adjusts))
	for k := range adjusts {
		keys = append(keys, k)
	}
	sort.Strings(keys)
	buf = append(buf, `"><a:avLst>`...)
	for _, k := range keys {
		buf = append(buf, `<a:gd name="`...)
		buf = appendXMLEscaped(buf, k)
		buf = append(buf, `" fmla="val `...)
		buf = strconv.AppendInt(buf, int64(math.Round(adjusts[k])), 10)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</a:avLst></a:prstTxWarp>`...)
}

// pptxAppendBodyPrXML 将文本框排版属性（含竖排、旋转、正立、分栏、艺术字变形、溢出控制与自动缩放）序列化为<a:bodyPr>节点
// 入参: buf 目标XML字节缓冲, el 幻灯片元素模型
// 返回: []byte 追加后的XML字节切片
func pptxAppendBodyPrXML(buf []byte, el SlideElement) []byte {
	buf = append(buf, `<a:bodyPr wrap="`...)
	if el.TextWrap {
		buf = append(buf, "square"...)
	} else {
		buf = append(buf, "none"...)
	}
	buf = append(buf, `" lIns="`...)
	buf = strconv.AppendInt(buf, ptToEMU(el.TextPadding[3]), 10)
	buf = append(buf, `" tIns="`...)
	buf = strconv.AppendInt(buf, ptToEMU(el.TextPadding[0]), 10)
	buf = append(buf, `" rIns="`...)
	buf = strconv.AppendInt(buf, ptToEMU(el.TextPadding[1]), 10)
	buf = append(buf, `" bIns="`...)
	buf = strconv.AppendInt(buf, ptToEMU(el.TextPadding[2]), 10)
	buf = append(buf, `" anchor="`...)
	buf = append(buf, pptxVAlignToDML(el.TextVAlign)...)
	buf = append(buf, '"')
	if el.TextVert != "" && el.TextVert != "horz" {
		buf = append(buf, ` vert="`...)
		buf = appendXMLEscaped(buf, el.TextVert)
		buf = append(buf, '"')
	}
	if math.Abs(el.TextRot) > 1e-6 {
		buf = append(buf, ` rot="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(el.TextRot*60000.0)), 10)
		buf = append(buf, '"')
	}
	if el.TextUpright {
		buf = append(buf, ` upright="1"`...)
	}
	if el.TextVertOverflow != "" {
		buf = append(buf, ` vertOverflow="`...)
		buf = appendXMLEscaped(buf, el.TextVertOverflow)
		buf = append(buf, '"')
	}
	if el.TextHorzOverflow != "" {
		buf = append(buf, ` horzOverflow="`...)
		buf = appendXMLEscaped(buf, el.TextHorzOverflow)
		buf = append(buf, '"')
	}
	if el.TextSpaceFirstLastPara != nil {
		if *el.TextSpaceFirstLastPara {
			buf = append(buf, ` spcFirstLastPara="1"`...)
		} else {
			buf = append(buf, ` spcFirstLastPara="0"`...)
		}
	}
	if el.TextRTLCol {
		buf = append(buf, ` rtlCol="1"`...)
	}
	if el.TextAnchorCtr {
		buf = append(buf, ` anchorCtr="1"`...)
	}
	if el.TextNumCol > 1 {
		buf = append(buf, ` numCol="`...)
		buf = strconv.AppendInt(buf, int64(el.TextNumCol), 10)
		buf = append(buf, '"')
		if el.TextSpcCol > 0 {
			buf = append(buf, ` spcCol="`...)
			buf = strconv.AppendInt(buf, ptToEMU(el.TextSpcCol), 10)
			buf = append(buf, '"')
		}
	}
	hasWarp := el.TextWarp != ""
	hasAutoFit := el.TextAutoFit == "none" || el.TextAutoFit == "norm" || el.TextAutoFit == "shape"
	has3D := el.TextScene3D != nil || el.TextShape3D != nil
	if !hasWarp && !hasAutoFit && !has3D {
		return append(buf, `/>`...)
	}
	buf = append(buf, '>')
	if hasWarp {
		buf = pptxAppendWarpXML(buf, el.TextWarp, el.TextWarpAdjustValues)
	}
	switch el.TextAutoFit {
	case "none":
		buf = append(buf, `<a:noAutofit/>`...)
	case "norm":
		buf = append(buf, `<a:normAutofit`...)
		if el.TextFontScale > 0 && math.Abs(el.TextFontScale-1.0) > 1e-4 {
			buf = append(buf, ` fontScale="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(el.TextFontScale*100000.0)), 10)
			buf = append(buf, '"')
		}
		if el.TextLnSpcReduction > 0 {
			buf = append(buf, ` lnSpcReduction="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(el.TextLnSpcReduction*100000.0)), 10)
			buf = append(buf, '"')
		}
		buf = append(buf, `/>`...)
	case "shape":
		buf = append(buf, `<a:spAutoFit/>`...)
	}
	buf = appendDML3DXML(buf, el.TextScene3D, el.TextShape3D)
	return append(buf, `</a:bodyPr>`...)
}

// pptxAppendCellBodyPrXML 将表格单元格内文本框排版属性序列化为<a:bodyPr>节点
// 入参: buf 目标XML字节缓冲, cell 表格单元格模型
// 返回: []byte 追加后的XML字节切片
func pptxAppendCellBodyPrXML(buf []byte, cell SlideTableCell) []byte {
	buf = append(buf, `<a:bodyPr`...)
	if cell.TextWrap != nil {
		if *cell.TextWrap {
			buf = append(buf, ` wrap="square"`...)
		} else {
			buf = append(buf, ` wrap="none"`...)
		}
	}
	if math.Abs(cell.TextRot) > 1e-6 {
		buf = append(buf, ` rot="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(cell.TextRot*60000.0)), 10)
		buf = append(buf, '"')
	}
	if cell.TextUpright {
		buf = append(buf, ` upright="1"`...)
	}
	if cell.TextVertOverflow != "" {
		buf = append(buf, ` vertOverflow="`...)
		buf = appendXMLEscaped(buf, cell.TextVertOverflow)
		buf = append(buf, '"')
	}
	if cell.TextNumCol > 1 {
		buf = append(buf, ` numCol="`...)
		buf = strconv.AppendInt(buf, int64(cell.TextNumCol), 10)
		buf = append(buf, '"')
		if cell.TextSpcCol > 0 {
			buf = append(buf, ` spcCol="`...)
			buf = strconv.AppendInt(buf, ptToEMU(cell.TextSpcCol), 10)
			buf = append(buf, '"')
		}
	}
	switch cell.TextAutoFit {
	case "none":
		return append(buf, `><a:noAutofit/></a:bodyPr>`...)
	case "norm":
		buf = append(buf, `><a:normAutofit`...)
		if cell.TextFontScale > 0 && math.Abs(cell.TextFontScale-1.0) > 1e-4 {
			buf = append(buf, ` fontScale="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(cell.TextFontScale*100000.0)), 10)
			buf = append(buf, '"')
		}
		if cell.TextLnSpcReduction > 0 {
			buf = append(buf, ` lnSpcReduction="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(cell.TextLnSpcReduction*100000.0)), 10)
			buf = append(buf, '"')
		}
		return append(buf, `/></a:bodyPr>`...)
	case "shape":
		return append(buf, `><a:spAutoFit/></a:bodyPr>`...)
	default:
		return append(buf, `/>`...)
	}
}

// pptxIsInternalSlideURI 判断目标URI是否指向演示文稿内部幻灯片部件路径
// 入参: uri 目标链接URI或路径
// 返回: bool 是否为内部幻灯片路径
func pptxIsInternalSlideURI(uri string) bool {
	low := strings.ToLower(cleanOPCPartPath(uri))
	return strings.HasPrefix(low, "ppt/slides/") && strings.HasSuffix(low, ".xml")
}

// pptxAppendActionXML 将SlideAction或回退LinkURI序列化为<a:hlinkClick>或<a:hlinkMouseOver>（自动补齐ppaction://hlinksldjump并支持无r:id放映导航与音效）
// 入参: buf 目标XML字节缓冲, tag 标签名(a:hlinkClick或a:hlinkMouseOver), act 结构化动作指针, fallbackURI 回退超链接URI, addLink 注册链接关系回调, addSound 注册音效媒体回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendActionXML(buf []byte, tag string, act *SlideAction, fallbackURI string, addLink func(string) string, addSound func([]byte, string) (string, bool)) []byte {
	var eff SlideAction
	if act != nil {
		eff = *act
	}
	if eff.URI == "" && eff.Action == "" && fallbackURI != "" {
		if strings.HasPrefix(strings.ToLower(fallbackURI), "ppaction://") {
			eff.Action = fallbackURI
		} else {
			eff.URI = fallbackURI
		}
	}
	if eff.URI == "" && eff.Action == "" && eff.Tooltip == "" && eff.TargetFrame == "" && len(eff.SoundData) == 0 && eff.SoundName == "" && !eff.EndSound {
		return buf
	}
	rid := ""
	if eff.URI != "" && !strings.HasPrefix(strings.ToLower(eff.URI), "ppaction://") {
		if addLink != nil {
			rid = addLink(eff.URI)
		}
		if eff.Action == "" && pptxIsInternalSlideURI(eff.URI) {
			eff.Action = "ppaction://hlinksldjump"
		}
	} else if eff.Action == "" && strings.HasPrefix(strings.ToLower(eff.URI), "ppaction://") {
		eff.Action = eff.URI
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	if rid != "" {
		buf = append(buf, ` r:id="`...)
		buf = appendXMLEscaped(buf, rid)
		buf = append(buf, '"')
	}
	if eff.Action != "" {
		buf = append(buf, ` action="`...)
		buf = appendXMLEscaped(buf, eff.Action)
		buf = append(buf, '"')
	}
	if eff.TargetFrame != "" {
		buf = append(buf, ` tgtFrame="`...)
		buf = appendXMLEscaped(buf, eff.TargetFrame)
		buf = append(buf, '"')
	}
	if eff.Tooltip != "" {
		buf = append(buf, ` tooltip="`...)
		buf = appendXMLEscaped(buf, eff.Tooltip)
		buf = append(buf, '"')
	}
	if eff.History != nil {
		if *eff.History {
			buf = append(buf, ` history="1"`...)
		} else {
			buf = append(buf, ` history="0"`...)
		}
	}
	if eff.Highlight != nil {
		if *eff.Highlight {
			buf = append(buf, ` highlightClick="1"`...)
		} else {
			buf = append(buf, ` highlightClick="0"`...)
		}
	}
	if eff.EndSound {
		buf = append(buf, ` endSnd="1"`...)
	}
	sndRID := ""
	if len(eff.SoundData) > 0 && addSound != nil {
		if sr, ok := addSound(eff.SoundData, eff.SoundFormat); ok {
			sndRID = sr
		}
	}
	if sndRID != "" {
		buf = append(buf, `><a:snd r:embed="`...)
		buf = appendXMLEscaped(buf, sndRID)
		if eff.SoundName != "" {
			buf = append(buf, `" name="`...)
			buf = appendXMLEscaped(buf, eff.SoundName)
		}
		buf = append(buf, `"/></`...)
		buf = append(buf, tag...)
		return append(buf, '>')
	}
	return append(buf, `/>`...)
}

// pptxAppendCNvPrActionsXML 将元素的点击动作与鼠标悬停动作写入<p:cNvPr>内部并闭合标签
// 入参: buf 目标XML字节缓冲, el 幻灯片元素模型, addLink 注册链接关系回调, addSound 注册音效媒体回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendCNvPrActionsXML(buf []byte, el SlideElement, addLink func(string) string, addSound func([]byte, string) (string, bool)) []byte {
	var inner []byte
	inner = pptxAppendActionXML(inner, "a:hlinkClick", el.Action, el.LinkURI, addLink, addSound)
	inner = pptxAppendActionXML(inner, "a:hlinkMouseOver", el.HoverAction, "", addLink, addSound)
	if len(inner) == 0 {
		return append(buf, `/>`...)
	}
	buf = append(buf, '>')
	buf = append(buf, inner...)
	return append(buf, `</p:cNvPr>`...)
}

// pptxAppendRunPrXML 将SlideRun全量字符样式序列化为DrawingML<a:rPr>节点
// 入参: buf 目标XML字节缓冲, r 文本片段模型, addLink 注册超链接并返回关系ID的回调, addMedia 注册填充图片并返回关系ID的回调, addSound 注册动作音效并返回关系ID的回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendRunPrXML(buf []byte, r SlideRun, addLink func(string) string, addMedia func([]byte, string) (string, bool), addSound func([]byte, string) (string, bool)) []byte {
	buf = append(buf, `<a:rPr`...)
	if r.Lang != "" {
		buf = append(buf, ` lang="`...)
		buf = appendXMLEscaped(buf, r.Lang)
		buf = append(buf, '"')
	}
	if r.FontSize > 0 {
		buf = append(buf, ` sz="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(r.FontSize*100.0)), 10)
		buf = append(buf, '"')
	}
	if r.Bold {
		buf = append(buf, ` b="1"`...)
	} else if r.ExplicitBold {
		buf = append(buf, ` b="0"`...)
	}
	if r.Italic {
		buf = append(buf, ` i="1"`...)
	} else if r.ExplicitItalic {
		buf = append(buf, ` i="0"`...)
	}
	if u := pptxUnderlineToDML(r.Underline, r.UnderlineStyle); u != "" {
		buf = append(buf, ` u="`...)
		buf = appendXMLEscaped(buf, u)
		buf = append(buf, '"')
	}
	if r.DoubleStrike {
		buf = append(buf, ` strike="dblStrike"`...)
	} else if r.Strikeout {
		buf = append(buf, ` strike="sngStrike"`...)
	}
	if math.Abs(r.Baseline) > 1e-5 {
		buf = append(buf, ` baseline="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(r.Baseline*100000.0)), 10)
		buf = append(buf, '"')
	}
	if math.Abs(r.CharSpacing) > 1e-5 {
		buf = append(buf, ` spc="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(r.CharSpacing*100.0)), 10)
		buf = append(buf, '"')
	}
	if r.Kern > 0 {
		buf = append(buf, ` kern="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(r.Kern*100.0)), 10)
		buf = append(buf, '"')
	} else if r.hasExplicitKrn {
		buf = append(buf, ` kern="0"`...)
	}
	if r.NormalizeH {
		buf = append(buf, ` normalizeH="1"`...)
	}
	if r.Kumimoji {
		buf = append(buf, ` kumimoji="1"`...)
	}
	if r.NoProof {
		buf = append(buf, ` noProof="1"`...)
	}
	if r.Bookmark != "" {
		buf = append(buf, ` bmk="`...)
		buf = appendXMLEscaped(buf, r.Bookmark)
		buf = append(buf, '"')
	}
	if r.Cap != "" && r.Cap != "none" {
		buf = append(buf, ` cap="`...)
		buf = appendXMLEscaped(buf, r.Cap)
		buf = append(buf, '"')
	}
	buf = append(buf, ` dirty="0">`...)
	unitBounds := gfxgo.RectXYWH(0, 0, 100, 100)
	if r.Stroke != nil {
		buf = pptxAppendStrokeXMLWithMedia(buf, "a:ln", r.Stroke, unitBounds, addMedia)
	}
	if r.NoFill {
		buf = append(buf, `<a:noFill/>`...)
	} else if r.Fill != nil && r.Fill.Kind != ScenePaintNone {
		buf = pptxAppendPaintXMLWithMedia(buf, r.Fill, unitBounds, addMedia)
	} else if r.Color.A > 0 {
		buf = append(buf, `<a:solidFill>`...)
		buf = pptxAppendColorXML(buf, r.Color)
		buf = append(buf, `</a:solidFill>`...)
	}
	if r.Effects != nil {
		buf = pptxAppendEffectsXML(buf, r.Effects)
	}
	if r.Highlight != nil && r.Highlight.A > 0 {
		buf = append(buf, `<a:highlight>`...)
		buf = pptxAppendColorXML(buf, *r.Highlight)
		buf = append(buf, `</a:highlight>`...)
	}
	if r.UnderlineColor != nil && r.UnderlineColor.A > 0 {
		buf = append(buf, `<a:uFill><a:solidFill>`...)
		buf = pptxAppendColorXML(buf, *r.UnderlineColor)
		buf = append(buf, `</a:solidFill></a:uFill>`...)
	}
	if r.FontFamily != "" {
		buf = append(buf, `<a:latin typeface="`...)
		buf = appendXMLEscaped(buf, r.FontFamily)
		buf = append(buf, `"/>`...)
	}
	if r.FontEastAsia != "" {
		buf = append(buf, `<a:ea typeface="`...)
		buf = appendXMLEscaped(buf, r.FontEastAsia)
		buf = append(buf, `"/>`...)
	}
	if r.FontCS != "" {
		buf = append(buf, `<a:cs typeface="`...)
		buf = appendXMLEscaped(buf, r.FontCS)
		buf = append(buf, `"/>`...)
	}
	if r.FontSymbol != "" {
		buf = append(buf, `<a:sym typeface="`...)
		buf = appendXMLEscaped(buf, r.FontSymbol)
		buf = append(buf, `"/>`...)
	}
	buf = pptxAppendActionXML(buf, "a:hlinkClick", r.Action, r.LinkURI, addLink, addSound)
	buf = pptxAppendActionXML(buf, "a:hlinkMouseOver", r.HoverAction, "", addLink, addSound)
	if ot := r.OpenType; ot != nil && (ot.Ligatures != "" || ot.NumForm != "" || ot.NumSpacing != "" || ot.StylisticSetMask != 0 || ot.ContextualAlts != nil) {
		buf = append(buf, `<a:extLst><a:ext uri="{C183D7F6-B498-43B3-948B-1728B52AA6E4}" xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main">`...)
		if ot.Ligatures != "" {
			buf = append(buf, `<a14:ligatures val="`...)
			buf = appendXMLEscaped(buf, ot.Ligatures)
			buf = append(buf, `"/>`...)
		}
		if ot.NumForm != "" {
			buf = append(buf, `<a14:numForm val="`...)
			buf = appendXMLEscaped(buf, ot.NumForm)
			buf = append(buf, `"/>`...)
		}
		if ot.NumSpacing != "" {
			buf = append(buf, `<a14:numSpacing val="`...)
			buf = appendXMLEscaped(buf, ot.NumSpacing)
			buf = append(buf, `"/>`...)
		}
		if ot.StylisticSetMask != 0 {
			buf = append(buf, `<a14:stylisticSets>`...)
			for i := 0; i < 20; i++ {
				if ot.StylisticSetMask&(1<<uint(i)) != 0 {
					buf = append(buf, `<a14:styleSet id="`...)
					buf = strconv.AppendInt(buf, int64(i+1), 10)
					buf = append(buf, `"/>`...)
				}
			}
			buf = append(buf, `</a14:stylisticSets>`...)
		}
		if ot.ContextualAlts != nil {
			if *ot.ContextualAlts {
				buf = append(buf, `<a14:cntxtAlts val="1"/>`...)
			} else {
				buf = append(buf, `<a14:cntxtAlts val="0"/>`...)
			}
		}
		buf = append(buf, `</a:ext></a:extLst>`...)
	}
	return append(buf, `</a:rPr>`...)
}

// pptxAppendParagraphsXML 将多段富文本序列化为ECMA-376<a:p>段落序列（含OMML公式、不切断母版项目符号继承链、真自动编号连续计数、动态字段与全字符样式）
// 入参: buf 目标XML字节缓冲, paras 富文本段落列表, addLink 注册超链接并返回关系ID的回调, addMedia 注册项目符号或文字填充图片并返回关系ID的回调, addSound 注册动作音效并返回关系ID的回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendParagraphsXML(buf []byte, paras []SlideParagraph, addLink func(uri string) string, addMedia func([]byte, string) (string, bool), addSound func([]byte, string) (string, bool)) []byte {
	if len(paras) == 0 {
		return append(buf, `<a:p><a:endParaRPr/></a:p>`...)
	}
	fieldSeq := 1
	var prevAutoType [9]string
	var prevAutoStart [9]int
	prevLvl := -1
	for _, p := range paras {
		lvl := p.Level
		if lvl < 0 {
			lvl = 0
		}
		if lvl > 8 {
			lvl = 8
		}
		if prevLvl >= 0 && lvl < prevLvl {
			for k := lvl + 1; k < 9; k++ {
				prevAutoType[k] = ""
				prevAutoStart[k] = 0
			}
		}
		buf = append(buf, `<a:p><a:pPr`...)
		if lvl > 0 {
			buf = append(buf, ` lvl="`...)
			buf = strconv.AppendInt(buf, int64(lvl), 10)
			buf = append(buf, '"')
		}
		if al := pptxAlignToDML(p.Align); al != "" {
			buf = append(buf, ` algn="`...)
			buf = append(buf, al...)
			buf = append(buf, '"')
		}
		if p.FontAlign != "" {
			buf = append(buf, ` fontAlgn="`...)
			buf = appendXMLEscaped(buf, p.FontAlign)
			buf = append(buf, '"')
		}
		if p.IndentLeft != 0 {
			buf = append(buf, ` marL="`...)
			buf = strconv.AppendInt(buf, ptToEMU(p.IndentLeft), 10)
			buf = append(buf, '"')
		}
		if p.IndentRight != 0 {
			buf = append(buf, ` marR="`...)
			buf = strconv.AppendInt(buf, ptToEMU(p.IndentRight), 10)
			buf = append(buf, '"')
		}
		if p.FirstLine != 0 {
			buf = append(buf, ` indent="`...)
			buf = strconv.AppendInt(buf, ptToEMU(p.FirstLine), 10)
			buf = append(buf, '"')
		}
		if p.DefTabSize > 0 {
			buf = append(buf, ` defTabSz="`...)
			buf = strconv.AppendInt(buf, ptToEMU(p.DefTabSize), 10)
			buf = append(buf, '"')
		}
		if p.RTL {
			buf = append(buf, ` rtl="1"`...)
		}
		if p.EastAsianLineBreak != nil {
			if *p.EastAsianLineBreak {
				buf = append(buf, ` eaLnBrk="1"`...)
			} else {
				buf = append(buf, ` eaLnBrk="0"`...)
			}
		}
		if p.LatinLineBreak {
			buf = append(buf, ` latinLnBrk="1"`...)
		}
		if p.HangingPunct {
			buf = append(buf, ` hangingPunct="1"`...)
		}
		buf = append(buf, '>')
		if p.LineSpacingPts > 0 {
			buf = append(buf, `<a:lnSpc><a:spcPts val="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(p.LineSpacingPts*100.0)), 10)
			buf = append(buf, `"/></a:lnSpc>`...)
		} else if p.LineSpacing > 0 {
			buf = append(buf, `<a:lnSpc><a:spcPct val="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(p.LineSpacing*100000.0)), 10)
			buf = append(buf, `"/></a:lnSpc>`...)
		}
		if p.spaceBeforePct > 0 && math.Abs(p.SpaceBefore-p.spaceBeforeSnap) < 1e-4 {
			buf = append(buf, `<a:spcBef><a:spcPct val="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(p.spaceBeforePct*100000.0)), 10)
			buf = append(buf, `"/></a:spcBef>`...)
		} else if p.SpaceBefore > 0 {
			buf = append(buf, `<a:spcBef><a:spcPts val="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(p.SpaceBefore*100.0)), 10)
			buf = append(buf, `"/></a:spcBef>`...)
		}
		if p.spaceAfterPct > 0 && math.Abs(p.SpaceAfter-p.spaceAfterSnap) < 1e-4 {
			buf = append(buf, `<a:spcAft><a:spcPct val="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(p.spaceAfterPct*100000.0)), 10)
			buf = append(buf, `"/></a:spcAft>`...)
		} else if p.SpaceAfter > 0 {
			buf = append(buf, `<a:spcAft><a:spcPts val="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(p.SpaceAfter*100.0)), 10)
			buf = append(buf, `"/></a:spcAft>`...)
		}
		hasBullet := !p.BulletNone && (p.BulletAutoType != "" || p.Bullet != "" || len(p.BulletImage) > 0)
		if hasBullet {
			if p.BulletColor != nil && p.BulletColor.A > 0 {
				buf = append(buf, `<a:buClr>`...)
				buf = pptxAppendColorXML(buf, *p.BulletColor)
				buf = append(buf, `</a:buClr>`...)
			}
			if p.BulletSizePts > 0 {
				buf = append(buf, `<a:buSzPts val="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(p.BulletSizePts*100.0)), 10)
				buf = append(buf, `"/>`...)
			} else if p.BulletSizePct > 0 {
				buf = append(buf, `<a:buSzPct val="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(p.BulletSizePct*100000.0)), 10)
				buf = append(buf, `"/>`...)
			}
			if p.BulletFont != "" {
				buf = append(buf, `<a:buFont typeface="`...)
				buf = appendXMLEscaped(buf, p.BulletFont)
				buf = append(buf, `"/>`...)
			}
			if len(p.BulletImage) > 0 && addMedia != nil {
				if rid, ok := addMedia(p.BulletImage, p.BulletImageFormat); ok {
					buf = append(buf, `<a:buBlip><a:blip r:embed="`...)
					buf = appendXMLEscaped(buf, rid)
					buf = append(buf, `"/></a:buBlip>`...)
				} else if p.BulletNone {
					buf = append(buf, `<a:buNone/>`...)
				}
				prevAutoType[lvl] = ""
				prevAutoStart[lvl] = 0
			} else if p.BulletAutoType != "" {
				buf = append(buf, `<a:buAutoNum type="`...)
				buf = appendXMLEscaped(buf, p.BulletAutoType)
				buf = append(buf, '"')
				sameSeq := prevAutoType[lvl] == p.BulletAutoType
				if p.BulletStartAt > 1 && (!sameSeq || p.BulletStartAt != prevAutoStart[lvl]) {
					buf = append(buf, ` startAt="`...)
					buf = strconv.AppendInt(buf, int64(p.BulletStartAt), 10)
					buf = append(buf, '"')
					prevAutoStart[lvl] = p.BulletStartAt
				} else if !sameSeq {
					prevAutoStart[lvl] = p.BulletStartAt
				}
				prevAutoType[lvl] = p.BulletAutoType
				buf = append(buf, `/>`...)
			} else if p.Bullet != "" {
				buf = append(buf, `<a:buChar char="`...)
				buf = appendXMLEscaped(buf, p.Bullet)
				buf = append(buf, `"/>`...)
				prevAutoType[lvl] = ""
				prevAutoStart[lvl] = 0
			}
		} else {
			if p.BulletNone {
				buf = append(buf, `<a:buNone/>`...)
			}
			prevAutoType[lvl] = ""
			prevAutoStart[lvl] = 0
		}
		prevLvl = lvl
		if len(p.TabStops) > 0 {
			buf = append(buf, `<a:tabLst>`...)
			for _, ts := range p.TabStops {
				al := ts.Align
				if al == "" {
					al = "l"
				}
				buf = append(buf, `<a:tab pos="`...)
				buf = strconv.AppendInt(buf, ptToEMU(ts.Pos), 10)
				buf = append(buf, `" algn="`...)
				buf = appendXMLEscaped(buf, al)
				buf = append(buf, `"/>`...)
			}
			buf = append(buf, `</a:tabLst>`...)
		}
		buf = append(buf, `</a:pPr>`...)
		for _, r := range p.Runs {
			if r.Math != nil {
				var mathXML []byte
				if rn := r.Math.resolvedNode(); rn != nil {
					mathXML = marshalOMMLNode(rn)
				} else if len(r.Math.RawXML) > 0 {
					mathXML = r.Math.RawXML
				}
				if len(mathXML) > 0 {
					fallbackTxt := r.Text
					if fallbackTxt == "" {
						fallbackTxt = r.Math.PlainText()
					}
					buf = append(buf, `<mc:AlternateContent xmlns:mc="`...)
					buf = append(buf, pptxNSMC...)
					buf = append(buf, `"><mc:Choice xmlns:a14="`...)
					buf = append(buf, pptxNSA14...)
					buf = append(buf, `" Requires="a14"><a14:m>`...)
					buf = append(buf, mathXML...)
					buf = append(buf, `</a14:m></mc:Choice><mc:Fallback><a:r>`...)
					buf = pptxAppendRunPrXML(buf, r, addLink, addMedia, addSound)
					buf = append(buf, `<a:t>`...)
					buf = appendXMLEscaped(buf, fallbackTxt)
					buf = append(buf, `</a:t></a:r></mc:Fallback></mc:AlternateContent>`...)
					continue
				}
			}
			if r.FieldType != "" {
				fid := r.FieldID
				if fid == "" {
					fid = fmt.Sprintf("{00000000-0000-0000-0000-%012d}", fieldSeq)
					fieldSeq++
				}
				buf = append(buf, `<a:fld id="`...)
				buf = appendXMLEscaped(buf, fid)
				buf = append(buf, `" type="`...)
				buf = appendXMLEscaped(buf, r.FieldType)
				buf = append(buf, `">`...)
				buf = pptxAppendRunPrXML(buf, r, addLink, addMedia, addSound)
				buf = append(buf, `<a:t>`...)
				buf = appendXMLEscaped(buf, r.Text)
				buf = append(buf, `</a:t></a:fld>`...)
				continue
			}
			if r.Text == "" {
				continue
			}
			parts := strings.Split(r.Text, "\n")
			for pi, seg := range parts {
				if pi > 0 {
					buf = append(buf, `<a:br><a:rPr`...)
					if r.Lang != "" {
						buf = append(buf, ` lang="`...)
						buf = appendXMLEscaped(buf, r.Lang)
						buf = append(buf, '"')
					}
					buf = append(buf, `/></a:br>`...)
				}
				if seg == "" && len(parts) > 1 {
					continue
				}
				buf = append(buf, `<a:r>`...)
				buf = pptxAppendRunPrXML(buf, r, addLink, addMedia, addSound)
				if len(seg) > 0 && (seg[0] == ' ' || seg[len(seg)-1] == ' ' || strings.Contains(seg, "  ") || strings.ContainsRune(seg, '\t')) {
					buf = append(buf, `<a:t xml:space="preserve">`...)
				} else {
					buf = append(buf, `<a:t>`...)
				}
				buf = appendXMLEscaped(buf, seg)
				buf = append(buf, `</a:t></a:r>`...)
			}
		}
		if p.EndParaFontSize > 0 || p.EndParaFontFamily != "" {
			buf = append(buf, `<a:endParaRPr`...)
			if p.EndParaFontSize > 0 {
				buf = append(buf, ` sz="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(p.EndParaFontSize*100.0)), 10)
				buf = append(buf, '"')
			}
			if p.EndParaFontFamily != "" {
				buf = append(buf, `><a:latin typeface="`...)
				buf = appendXMLEscaped(buf, p.EndParaFontFamily)
				buf = append(buf, `"/>`...)
				if pptxIsKnownCJKFontFamily(p.EndParaFontFamily) {
					buf = append(buf, `<a:ea typeface="`...)
					buf = appendXMLEscaped(buf, p.EndParaFontFamily)
					buf = append(buf, `"/>`...)
				}
				buf = append(buf, `</a:endParaRPr></a:p>`...)
			} else {
				buf = append(buf, `/></a:p>`...)
			}
		} else {
			buf = append(buf, `<a:endParaRPr/></a:p>`...)
		}
	}
	return buf
}

// pptxComputeTableMergeMatrix 根据单元格RowSpan/ColSpan计算完整规则网格的合并标志矩阵
// 入参: tbl 表格模型, nRows 网格总行数, nCols 网格总列数
// 返回: [][]pptxCellMergeFlags 单元格合并标志二维矩阵
func pptxComputeTableMergeMatrix(tbl *SlideTable, nRows, nCols int) [][]pptxCellMergeFlags {
	grid := make([][]pptxCellMergeFlags, nRows)
	for r := 0; r < nRows; r++ {
		grid[r] = make([]pptxCellMergeFlags, nCols)
		for c := 0; c < nCols; c++ {
			grid[r][c] = pptxCellMergeFlags{gridSpan: 1, rowSpan: 1}
		}
	}
	for r := 0; r < nRows; r++ {
		for c := 0; c < nCols; c++ {
			if grid[r][c].hMerge || grid[r][c].vMerge {
				continue
			}
			var cell SlideTableCell
			if r < len(tbl.Rows) && c < len(tbl.Rows[r]) {
				cell = tbl.Rows[r][c]
			}
			if cell.Merged {
				grid[r][c].hMerge = true
				continue
			}
			rs := max(cell.RowSpan, 1)
			cs := max(cell.ColSpan, 1)
			if r+rs > nRows {
				rs = nRows - r
			}
			if c+cs > nCols {
				cs = nCols - c
			}
			grid[r][c].rowSpan = rs
			grid[r][c].gridSpan = cs
			for dr := 0; dr < rs; dr++ {
				for dc := 0; dc < cs; dc++ {
					if dr == 0 && dc == 0 {
						continue
					}
					if dc > 0 {
						grid[r+dr][c+dc].hMerge = true
					}
					if dr > 0 {
						grid[r+dr][c+dc].vMerge = true
					}
				}
			}
		}
	}
	return grid
}

// newPPTXWriteContext 基于统一OPC输出目标创建PPTX写出状态
// 入参: sink 底层OPC写出目标
// 返回: *pptxWriteContext PPTX写出状态实例
func newPPTXWriteContext(sink pptxOPCSink) *pptxWriteContext {
	var ow *opcWriter
	if ad, ok := sink.(*pptxOPCWriterAdapter); ok && ad != nil {
		ow = ad.ow
	}
	return &pptxWriteContext{
		sink:             sink,
		ow:               ow,
		mediaMap:         make(map[[32]byte]string),
		avMap:            make(map[[32]byte]string),
		fontMap:          make(map[[32]byte]string),
		rawPartMap:       make(map[[32]byte]string),
		rawSubRelWritten: make(map[string]bool),
		legacyAuthorIdx:  make(map[string]int),
		modernAuthorIDs:  make(map[string]string),
	}
}

// newPPTXShapeIDAllocator 预扫描单页元素树初始化稳定保真的ShapeID分配器（优先沿用原非零无冲突ID）
// 入参: elems 元素指针切片, extra 附加值元素切片
// 返回: *pptxShapeIDAllocator 初始化后的ShapeID分配器
func newPPTXShapeIDAllocator(elems []*SlideElement, extra []SlideElement) *pptxShapeIDAllocator {
	alloc := &pptxShapeIDAllocator{
		used: map[uint32]bool{1: true},
		next: 2,
	}
	var scan func(el SlideElement)
	scan = func(el SlideElement) {
		if el.ShapeID >= 2 {
			if el.ShapeID >= alloc.next {
				alloc.next = el.ShapeID + 1
			}
		}
		for _, ch := range el.Children {
			scan(ch)
		}
	}
	for _, el := range elems {
		if el != nil {
			scan(*el)
		}
	}
	for _, el := range extra {
		scan(el)
	}
	return alloc
}

// pptxAllocShapeID 优先沿用元素原非零无冲突ShapeID并在新增或冲突时分配新ID
// 入参: alloc 形状ID分配器, prefer 原有ShapeID
// 返回: uint32 最终分配的形状编号
func pptxAllocShapeID(alloc *pptxShapeIDAllocator, prefer uint32) uint32 {
	if alloc == nil {
		if prefer >= 2 {
			return prefer
		}
		return 2
	}
	if prefer >= 2 && !alloc.used[prefer] {
		alloc.used[prefer] = true
		if prefer >= alloc.next && prefer < math.MaxUint32 {
			alloc.next = prefer + 1
		}
		return prefer
	}
	for alloc.used[alloc.next] || alloc.next < 2 {
		alloc.next++
	}
	id := alloc.next
	alloc.used[id] = true
	alloc.next++
	return id
}

// pptxWriteSmartArtToSink 将自包含SmartArtParts写入内存或流式OPC容器并统一复用ctx.pptxAllocMedia媒体去重池
// 入参: ctx PPTX写出状态, parts 自包含SmartArt资源包指针, drRID 预先分配好的drawing关系ID（可选，用于写入前同步更新dataModelExt/@relId）
// 返回: string data路径, string layout路径, string quickStyle路径, string colors路径, string drawing路径
func pptxWriteSmartArtToSink(ctx *pptxWriteContext, parts *SmartArtParts, drRID string) (dataTarget, layoutTarget, styleTarget, colorTarget, drawingTarget string) {
	if ctx == nil || ctx.sink == nil || parts == nil {
		return "", "", "", "", ""
	}
	ctx.diagramSeq++
	numStr := strconv.Itoa(ctx.diagramSeq)
	dataXML := parts.DataXML
	if drRID != "" && len(dataXML) > 0 {
		dataXML = pptxRewriteDataModelDrawingRelID(dataXML, drRID)
	}
	if len(dataXML) > 0 {
		dataTarget = "ppt/diagrams/data" + numStr + ".xml"
		if err := ctx.sink.addPart(dataTarget, smartArtCTData, bytes.Clone(dataXML)); err != nil {
			ctx.err = err
			return "", "", "", "", ""
		}
	}
	if len(parts.LayoutXML) > 0 {
		layoutTarget = "ppt/diagrams/layout" + numStr + ".xml"
		if err := ctx.sink.addPart(layoutTarget, smartArtCTLayout, bytes.Clone(parts.LayoutXML)); err != nil {
			ctx.err = err
			return "", "", "", "", ""
		}
	}
	if len(parts.QuickStyleXML) > 0 {
		styleTarget = "ppt/diagrams/quickStyle" + numStr + ".xml"
		if err := ctx.sink.addPart(styleTarget, smartArtCTQuickStyle, bytes.Clone(parts.QuickStyleXML)); err != nil {
			ctx.err = err
			return "", "", "", "", ""
		}
	}
	if len(parts.ColorXML) > 0 {
		colorTarget = "ppt/diagrams/colors" + numStr + ".xml"
		if err := ctx.sink.addPart(colorTarget, smartArtCTColors, bytes.Clone(parts.ColorXML)); err != nil {
			ctx.err = err
			return "", "", "", "", ""
		}
	}
	if len(parts.DrawingXML) > 0 {
		drawingTarget = "ppt/diagrams/drawing" + numStr + ".xml"
		if err := ctx.sink.addPart(drawingTarget, smartArtCTDrawing, bytes.Clone(parts.DrawingXML)); err != nil {
			ctx.err = err
			return "", "", "", "", ""
		}
	}
	if len(parts.Images) > 0 {
		imgKeys := make([]string, 0, len(parts.Images))
		for k := range parts.Images {
			imgKeys = append(imgKeys, k)
		}
		sort.Strings(imgKeys)
		keyToTarget := make(map[string]string, len(imgKeys))
		for _, k := range imgKeys {
			imgData := parts.Images[k]
			if len(imgData) == 0 {
				continue
			}
			ext, _ := smartArtMediaContentType(k, imgData)
			if relTgt, ok := ctx.pptxAllocMedia(imgData, ext); ok {
				keyToTarget[k] = relTgt
			}
		}
		relIDs := make([]string, 0, len(parts.ImageRels))
		for rid := range parts.ImageRels {
			relIDs = append(relIDs, rid)
		}
		sort.Strings(relIDs)
		for _, rid := range relIDs {
			relTarget := keyToTarget[parts.ImageRels[rid]]
			if relTarget == "" {
				continue
			}
			needle := []byte(`"` + rid + `"`)
			bound := false
			if drawingTarget != "" && bytes.Contains(parts.DrawingXML, needle) {
				ctx.sink.addPartRel(drawingTarget, rid, relTypeImage, relTarget, "")
				bound = true
			}
			if dataTarget != "" && bytes.Contains(dataXML, needle) {
				ctx.sink.addPartRel(dataTarget, rid, relTypeImage, relTarget, "")
				bound = true
			}
			if !bound {
				if drawingTarget != "" {
					ctx.sink.addPartRel(drawingTarget, rid, relTypeImage, relTarget, "")
				}
				if dataTarget != "" {
					ctx.sink.addPartRel(dataTarget, rid, relTypeImage, relTarget, "")
				}
			}
		}
	}
	return dataTarget, layoutTarget, styleTarget, colorTarget, drawingTarget
}

// pptxRewriteDataModelDrawingRelID 将diagrams/dataN.xml内dsp:dataModelExt的relId更新为新分配的幻灯片drawing关系ID
// 入参: dataXML 原始dataN.xml字节, newRID 新分配的drawing关系ID
// 返回: []byte 更新后的dataN.xml字节
func pptxRewriteDataModelDrawingRelID(dataXML []byte, newRID string) []byte {
	if len(dataXML) == 0 || newRID == "" {
		return dataXML
	}
	sc := newXMLScanner(dataXML)
	for sc.next() {
		if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("dataModelExt") {
			openTag := dataXML[sc.tagStart:sc.pos]
			patched := pptxPatchRootTagAttrs(openTag, map[string]string{"relId": newRID}, nil)
			out := make([]byte, 0, len(dataXML)-len(openTag)+len(patched))
			out = append(out, dataXML[:sc.tagStart]...)
			out = append(out, patched...)
			out = append(out, dataXML[sc.pos:]...)
			return out
		}
	}
	return dataXML
}

// pptxAppendSmartArtXML 将自包含SmartArtParts写入OPC容器并序列化同步最新几何变换的标准<p:graphicFrame>节点
// 入参: buf 目标XML字节缓冲, el SmartArt元素模型, shapeID 形状唯一编号, name 形状名称, ctx PPTX写出状态, addLink 注册链接关系回调, addSound 注册音效关系回调, addSlideRel 注册幻灯片局部关系回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendSmartArtXML(buf []byte, el SlideElement, shapeID uint32, name string, ctx *pptxWriteContext, addLink func(string) string, addSound func([]byte, string) (string, bool), addSlideRel func(relType, target string) string) []byte {
	if el.SmartArt == nil || ctx == nil || addSlideRel == nil {
		return buf
	}
	partsCopy := pptxCloneSmartArtPartsPtr(el.SmartArt)
	drRID := ""
	if len(partsCopy.DrawingXML) > 0 {
		nextSeq := ctx.diagramSeq + 1
		drRelTarget := fmt.Sprintf("../diagrams/drawing%d.xml", nextSeq)
		drRID = addSlideRel(relTypeDiagramDrawing, drRelTarget)
	}
	dataTgt, layoutTgt, styleTgt, colorTgt, _ := pptxWriteSmartArtToSink(ctx, partsCopy, drRID)
	if dataTgt == "" && layoutTgt == "" && styleTgt == "" && colorTgt == "" {
		return buf
	}
	dmRID, loRID, qsRID, csRID := "", "", "", ""
	if dataTgt != "" {
		dmRID = addSlideRel(relTypeDiagramData, "../"+strings.TrimPrefix(cleanOPCPartPath(dataTgt), "ppt/"))
	}
	if layoutTgt != "" {
		loRID = addSlideRel(relTypeDiagramLayout, "../"+strings.TrimPrefix(cleanOPCPartPath(layoutTgt), "ppt/"))
	}
	if styleTgt != "" {
		qsRID = addSlideRel(relTypeDiagramQuickStyle, "../"+strings.TrimPrefix(cleanOPCPartPath(styleTgt), "ppt/"))
	}
	if colorTgt != "" {
		csRID = addSlideRel(relTypeDiagramColors, "../"+strings.TrimPrefix(cleanOPCPartPath(colorTgt), "ppt/"))
	}
	buf = append(buf, `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="`...)
	buf = strconv.AppendUint(buf, uint64(shapeID), 10)
	buf = append(buf, `" name="`...)
	buf = appendXMLEscaped(buf, name)
	if el.Alt != "" {
		buf = append(buf, `" descr="`...)
		buf = appendXMLEscaped(buf, el.Alt)
	}
	if el.Hidden {
		buf = append(buf, `" hidden="1`...)
	}
	buf = append(buf, '"')
	buf = pptxAppendCNvPrActionsXML(buf, el, addLink, addSound)
	buf = append(buf, `<p:cNvGraphicFramePr/>`...)
	if el.Placeholder != "" || el.PlaceholderIdx != "" {
		buf = append(buf, `<p:nvPr><p:ph`...)
		if el.Placeholder != "" {
			buf = append(buf, ` type="`...)
			buf = appendXMLEscaped(buf, el.Placeholder)
			buf = append(buf, '"')
		}
		if el.PlaceholderIdx != "" {
			buf = append(buf, ` idx="`...)
			buf = appendXMLEscaped(buf, el.PlaceholderIdx)
			buf = append(buf, '"')
		}
		buf = append(buf, `/></p:nvPr>`...)
	} else {
		buf = append(buf, `<p:nvPr/>`...)
	}
	buf = append(buf, `</p:nvGraphicFramePr>`...)
	buf = pptxAppendXfrmXML(buf, "p:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, false, gfxgo.Rect{})
	buf = append(buf, `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/diagram"><dgm:relIds xmlns:dgm="http://schemas.openxmlformats.org/drawingml/2006/diagram" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `"`...)
	if dmRID != "" {
		buf = append(buf, ` r:dm="`...)
		buf = appendXMLEscaped(buf, dmRID)
		buf = append(buf, '"')
	}
	if loRID != "" {
		buf = append(buf, ` r:lo="`...)
		buf = appendXMLEscaped(buf, loRID)
		buf = append(buf, '"')
	}
	if qsRID != "" {
		buf = append(buf, ` r:qs="`...)
		buf = appendXMLEscaped(buf, qsRID)
		buf = append(buf, '"')
	}
	if csRID != "" {
		buf = append(buf, ` r:cs="`...)
		buf = appendXMLEscaped(buf, csRID)
		buf = append(buf, '"')
	}
	return append(buf, `/></a:graphicData></a:graphic></p:graphicFrame>`...)
}

// pptxSeedWriteContextFromPkg 根据源OPC包已有部件最大编号初始化序列号避免增量保真写出时覆盖原有媒体或图表
// 入参: ctx PPTX写出状态, srcPkg 源OPC容器包
func pptxSeedWriteContextFromPkg(ctx *pptxWriteContext, srcPkg *opcPackage) {
	if ctx == nil || srcPkg == nil {
		return
	}
	extractSuffixNum := func(base, prefix string) int {
		if !strings.HasPrefix(base, prefix) {
			return 0
		}
		rest := base[len(prefix):]
		end := 0
		for end < len(rest) && rest[end] >= '0' && rest[end] <= '9' {
			end++
		}
		if end == 0 {
			return 0
		}
		v, err := strconv.Atoi(rest[:end])
		if err != nil {
			return 0
		}
		return v
	}
	extractTrailingNum := func(base string) int {
		end := len(base)
		start := end
		for start > 0 && base[start-1] >= '0' && base[start-1] <= '9' {
			start--
		}
		if start == end {
			return 0
		}
		v, err := strconv.Atoi(base[start:end])
		if err != nil {
			return 0
		}
		return v
	}
	for _, p := range srcPkg.listParts() {
		low := strings.ToLower(cleanOPCPartPath(p))
		base := strings.TrimSuffix(path.Base(low), path.Ext(low))
		if strings.HasPrefix(base, "rawpart") {
			if n := extractSuffixNum(base, "rawpart"); n > ctx.rawPartSeq {
				ctx.rawPartSeq = n
			}
		}
		if strings.HasPrefix(low, "ppt/embeddings/") || strings.HasPrefix(low, "ppt/activex/") || strings.HasPrefix(low, "ppt/controlprops/") || strings.HasPrefix(low, "ppt/model3d/") {
			if n := extractTrailingNum(base); n > ctx.rawPartSeq {
				ctx.rawPartSeq = n
			}
		}
		switch {
		case strings.HasPrefix(low, "ppt/media/image"):
			if n := extractSuffixNum(base, "image"); n > ctx.mediaSeq {
				ctx.mediaSeq = n
			}
		case strings.HasPrefix(low, "ppt/media/media"):
			if n := extractSuffixNum(base, "media"); n > ctx.avSeq {
				ctx.avSeq = n
			}
		case strings.HasPrefix(low, "ppt/charts/chartex"):
			if n := extractSuffixNum(base, "chartex"); n > ctx.chartSeq {
				ctx.chartSeq = n
			}
		case strings.HasPrefix(low, "ppt/charts/chart"):
			if n := extractSuffixNum(base, "chart"); n > ctx.chartSeq {
				ctx.chartSeq = n
			}
		case strings.HasPrefix(low, "ppt/charts/style"):
			if n := extractSuffixNum(base, "style"); n > ctx.chartStyleSeq {
				ctx.chartStyleSeq = n
			}
		case strings.HasPrefix(low, "ppt/charts/colors"):
			if n := extractSuffixNum(base, "colors"); n > ctx.chartStyleSeq {
				ctx.chartStyleSeq = n
			}
		case strings.HasPrefix(low, "ppt/embeddings/microsoft_excel_worksheet"):
			if n := extractSuffixNum(base, "microsoft_excel_worksheet"); n > ctx.embedSeq {
				ctx.embedSeq = n
			}
		case strings.HasPrefix(low, "ppt/diagrams/data"):
			if n := extractSuffixNum(base, "data"); n > ctx.diagramSeq {
				ctx.diagramSeq = n
			}
		case strings.HasPrefix(low, "ppt/theme/themeoverride"):
			if n := extractSuffixNum(base, "themeoverride"); n > ctx.themeOvrSeq {
				ctx.themeOvrSeq = n
			}
		case strings.HasPrefix(low, "ppt/fonts/font"):
			if n := extractSuffixNum(base, "font"); n > ctx.fontSeq {
				ctx.fontSeq = n
			}
		case strings.HasPrefix(low, "ppt/comments/comment"):
			if n := extractSuffixNum(base, "comment"); n > ctx.legacyCmtSeq {
				ctx.legacyCmtSeq = n
			}
		case strings.HasPrefix(low, "ppt/comments/moderncomment"):
			if n := extractSuffixNum(base, "moderncomment"); n > ctx.modernCmtSeq {
				ctx.modernCmtSeq = n
			}
		}
	}
}

// pptxDefaultPosterBytes 懒初始化并返回音视频元素默认16x16中性灰PNG占位封面字节
// 返回: []byte 默认PNG占位封面字节切片
func pptxDefaultPosterBytes() []byte {
	pptxDefaultPosterOnce.Do(func() {
		img := image.NewNRGBA(image.Rect(0, 0, 16, 16))
		bg := color.NRGBA{R: 48, G: 56, B: 68, A: 255}
		fg := color.NRGBA{R: 235, G: 240, B: 248, A: 255}
		for y := 0; y < 16; y++ {
			for x := 0; x < 16; x++ {
				if x >= 5 && x <= 11 && y >= 4 && y <= 11 && (x-5)*2 <= 12-int(math.Abs(float64(y*2-15))) {
					img.SetNRGBA(x, y, fg)
				} else {
					img.SetNRGBA(x, y, bg)
				}
			}
		}
		var b bytes.Buffer
		_ = png.Encode(&b, img)
		pptxDefaultPosterData = b.Bytes()
	})
	return pptxDefaultPosterData
}

// pptxGroupChildrenBounds 计算组合子元素真实外接矩形用于精确生成chOff与chExt
// 入参: children 组合子元素列表, fallback 无有效子元素时的回退矩形
// 返回: gfxgo.Rect 组合子坐标系外接矩形
func pptxGroupChildrenBounds(children []SlideElement, fallback gfxgo.Rect) gfxgo.Rect {
	var out gfxgo.Rect
	found := false
	for _, ch := range children {
		cb := ch.Bounds
		if cb.Empty() && ch.Kind == "group" && len(ch.Children) > 0 {
			cb = pptxGroupChildrenBounds(ch.Children, gfxgo.Rect{})
		}
		if cb.Min.X == cb.Max.X && cb.Min.Y == cb.Max.Y {
			continue
		}
		if !found {
			out = cb
			found = true
		} else {
			if cb.Min.X < out.Min.X {
				out.Min.X = cb.Min.X
			}
			if cb.Min.Y < out.Min.Y {
				out.Min.Y = cb.Min.Y
			}
			if cb.Max.X > out.Max.X {
				out.Max.X = cb.Max.X
			}
			if cb.Max.Y > out.Max.Y {
				out.Max.Y = cb.Max.Y
			}
		}
	}
	if !found {
		return fallback
	}
	if out.Width() <= 0 {
		w := fallback.Width()
		if w <= 0 {
			w = 1
		}
		out.Max.X = out.Min.X + w
	}
	if out.Height() <= 0 {
		h := fallback.Height()
		if h <= 0 {
			h = 1
		}
		out.Max.Y = out.Min.Y + h
	}
	return out
}

// pptxAppendChartXML 将经典图表或ChartEx扩展图表序列化为标准<p:graphicFrame>节点
// 入参: buf 目标XML字节缓冲, el 图表元素模型, shapeID 形状唯一编号, name 形状名称, addLink 注册超链接并返回关系ID的回调, addSound 注册动作音效回调, addChart 写入图表部件并返回关系ID与ChartEx标志的回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendChartXML(buf []byte, el SlideElement, shapeID uint32, name string, addLink func(string) string, addSound func([]byte, string) (string, bool), addChart func(*Chart) (string, string, bool, bool)) []byte {
	if el.Chart == nil || addChart == nil {
		return buf
	}
	rid, fallbackRID, isEx, ok := addChart(el.Chart)
	if !ok {
		return buf
	}
	if isEx {
		buf = append(buf, `<mc:AlternateContent xmlns:mc="`...)
		buf = append(buf, pptxNSMC...)
		buf = append(buf, `"><mc:Choice xmlns:cx1="http://schemas.microsoft.com/office/drawing/2015/9/8/chartex" Requires="cx1">`...)
	}
	buf = append(buf, `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="`...)
	buf = strconv.AppendUint(buf, uint64(shapeID), 10)
	buf = append(buf, `" name="`...)
	buf = appendXMLEscaped(buf, name)
	if el.Alt != "" {
		buf = append(buf, `" descr="`...)
		buf = appendXMLEscaped(buf, el.Alt)
	}
	if el.Hidden {
		buf = append(buf, `" hidden="1`...)
	}
	buf = append(buf, `"`...)
	buf = pptxAppendCNvPrActionsXML(buf, el, addLink, addSound)
	buf = append(buf, `<p:cNvGraphicFramePr/>`...)
	if el.Placeholder != "" || el.PlaceholderIdx != "" {
		buf = append(buf, `<p:nvPr><p:ph`...)
		if el.Placeholder != "" {
			buf = append(buf, ` type="`...)
			buf = appendXMLEscaped(buf, el.Placeholder)
			buf = append(buf, '"')
		}
		if el.PlaceholderIdx != "" {
			buf = append(buf, ` idx="`...)
			buf = appendXMLEscaped(buf, el.PlaceholderIdx)
			buf = append(buf, '"')
		}
		buf = append(buf, `/></p:nvPr>`...)
	} else {
		buf = append(buf, `<p:nvPr/>`...)
	}
	buf = append(buf, `</p:nvGraphicFramePr>`...)
	buf = pptxAppendXfrmXML(buf, "p:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, false, gfxgo.Rect{})
	if isEx {
		buf = append(buf, `<a:graphic><a:graphicData uri="`...)
		buf = append(buf, chartExNS...)
		buf = append(buf, `"><cx:chart xmlns:cx="`...)
		buf = append(buf, chartExNS...)
		buf = append(buf, `" xmlns:r="`...)
		buf = append(buf, pptxNSR...)
		buf = append(buf, `" r:id="`...)
		buf = appendXMLEscaped(buf, rid)
		buf = append(buf, `"/></a:graphicData></a:graphic></p:graphicFrame></mc:Choice><mc:Fallback>`...)
		if fallbackRID != "" {
			buf = append(buf, `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="`...)
			buf = strconv.AppendUint(buf, uint64(shapeID), 10)
			buf = append(buf, `" name="`...)
			buf = appendXMLEscaped(buf, name)
			buf = append(buf, `"/><p:cNvGraphicFramePr/><p:nvPr/></p:nvGraphicFramePr>`...)
			buf = pptxAppendXfrmXML(buf, "p:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, false, gfxgo.Rect{})
			buf = append(buf, `<a:graphic><a:graphicData uri="`...)
			buf = append(buf, pptxCTChartURI...)
			buf = append(buf, `"><c:chart xmlns:c="`...)
			buf = append(buf, pptxNSC...)
			buf = append(buf, `" xmlns:r="`...)
			buf = append(buf, pptxNSR...)
			buf = append(buf, `" r:id="`...)
			buf = appendXMLEscaped(buf, fallbackRID)
			return append(buf, `"/></a:graphicData></a:graphic></p:graphicFrame></mc:Fallback></mc:AlternateContent>`...)
		}
		buf = append(buf, `<p:sp><p:nvSpPr><p:cNvPr id="`...)
		buf = strconv.AppendUint(buf, uint64(shapeID), 10)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, name)
		buf = append(buf, `"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr>`...)
		buf = pptxAppendXfrmXML(buf, "a:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, false, gfxgo.Rect{})
		return append(buf, `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp></mc:Fallback></mc:AlternateContent>`...)
	}
	buf = append(buf, `<a:graphic><a:graphicData uri="`...)
	buf = append(buf, pptxCTChartURI...)
	buf = append(buf, `"><c:chart xmlns:c="`...)
	buf = append(buf, pptxNSC...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" r:id="`...)
	buf = appendXMLEscaped(buf, rid)
	return append(buf, `"/></a:graphicData></a:graphic></p:graphicFrame>`...)
}

// pptxRewriteRawGraphicXML 重写保留的SmartArt或OLE原始<p:graphicFrame>中的形状ID与重映射rId引用
// 入参: raw 原始图形框架XML字节, shapeID 新分配的形状编号（为0时保留原始有效ID）, ridMap 旧关系ID到新关系ID的映射表
// 返回: []byte 重写后的XML字节切片
func pptxRewriteRawGraphicXML(raw []byte, shapeID uint32, ridMap map[string]string) []byte {
	if len(raw) == 0 {
		return nil
	}
	out := make([]byte, 0, len(raw)+32)
	pos := 0
	replacedShapeID := false
	for pos < len(raw) {
		lt := bytes.IndexByte(raw[pos:], '<')
		if lt < 0 {
			out = append(out, raw[pos:]...)
			break
		}
		out = append(out, raw[pos:pos+lt]...)
		tagStart := pos + lt
		gt := bytes.IndexByte(raw[tagStart:], '>')
		if gt < 0 {
			out = append(out, raw[tagStart:]...)
			break
		}
		tag := raw[tagStart : tagStart+gt+1]
		pos = tagStart + gt + 1
		if len(tag) < 3 || tag[1] == '/' || tag[1] == '!' || tag[1] == '?' {
			out = append(out, tag...)
			continue
		}
		tagStr := string(tag)
		if shapeID > 0 && !replacedShapeID && (strings.HasPrefix(tagStr, "<p:cNvPr ") || strings.HasPrefix(tagStr, "<cNvPr ")) {
			if idx := strings.Index(tagStr, ` id="`); idx >= 0 {
				valStart := idx + 5
				if valEnd := strings.IndexByte(tagStr[valStart:], '"'); valEnd >= 0 {
					tagStr = tagStr[:valStart] + strconv.FormatUint(uint64(shapeID), 10) + tagStr[valStart+valEnd:]
					replacedShapeID = true
				}
			}
		}
		if len(ridMap) > 0 && strings.Contains(tagStr, "r:") {
			var sb strings.Builder
			sb.Grow(len(tagStr) + 16)
			i := 0
			for i < len(tagStr) {
				ri := strings.Index(tagStr[i:], "r:")
				if ri < 0 {
					sb.WriteString(tagStr[i:])
					break
				}
				ri += i
				if ri > 0 && tagStr[ri-1] != ' ' && tagStr[ri-1] != '\t' && tagStr[ri-1] != '\n' && tagStr[ri-1] != '\r' {
					sb.WriteString(tagStr[i : ri+2])
					i = ri + 2
					continue
				}
				eq := strings.Index(tagStr[ri:], `="`)
				if eq < 0 || eq > 24 {
					sb.WriteString(tagStr[i : ri+2])
					i = ri + 2
					continue
				}
				valStart := ri + eq + 2
				valEndRel := strings.IndexByte(tagStr[valStart:], '"')
				if valEndRel < 0 {
					sb.WriteString(tagStr[i:])
					break
				}
				oldRID := tagStr[valStart : valStart+valEndRel]
				sb.WriteString(tagStr[i:valStart])
				if newRID, ok := ridMap[oldRID]; ok {
					sb.WriteString(newRID)
				} else {
					sb.WriteString(oldRID)
				}
				i = valStart + valEndRel
			}
			tagStr = sb.String()
		}
		out = append(out, tagStr...)
	}
	return out
}

// pptxResolveRelativeTarget 计算部件目标路径相对于新源部件的相对路径（External关系原样保留）
// 入参: srcPart 原来源部件路径, target 原始关系目标路径, targetMode 关系目标模式, dstPart 新源部件路径
// 返回: string 相对于新源部件的目标路径
func pptxResolveRelativeTarget(srcPart, target, targetMode, dstPart string) string {
	if strings.EqualFold(targetMode, "External") || target == "" {
		return target
	}
	var absTarget string
	if strings.HasPrefix(target, "/") {
		absTarget = cleanOPCPartPath(target)
	} else {
		dir := path.Dir(cleanOPCPartPath(srcPart))
		if dir == "." {
			dir = ""
		}
		absTarget = cleanOPCPartPath(path.Join(dir, target))
	}
	dstDir := path.Dir(cleanOPCPartPath(dstPart))
	if dstDir == "." {
		dstDir = ""
	}
	if dstDir == "" {
		return absTarget
	}
	dstParts := strings.Split(dstDir, "/")
	tgtParts := strings.Split(absTarget, "/")
	common := 0
	for common < len(dstParts) && common < len(tgtParts) && dstParts[common] == tgtParts[common] {
		common++
	}
	var rel []string
	for i := common; i < len(dstParts); i++ {
		rel = append(rel, "..")
	}
	rel = append(rel, tgtParts[common:]...)
	return strings.Join(rel, "/")
}

// pptxAppendMediaXML 将音视频媒体元素序列化为标准<p:pic>封面与<a:audioFile>/<a:videoFile>/<p14:media>引用节点（含裁剪、淡入淡出与进阶时间轴属性）
// 入参: buf 目标XML字节缓冲, el 媒体元素模型, shapeID 形状唯一编号, name 形状名称, addLink 注册超链接并返回关系ID的回调, addSound 注册动作音效回调, addMedia 注册封面图片并返回关系ID的回调, addAVMedia 注册音视频部件并返回链接与嵌入关系ID的回调, timings 收集媒体时间轴播放配置的切片指针
// 返回: []byte 追加后的XML字节切片
func pptxAppendMediaXML(buf []byte, el SlideElement, shapeID uint32, name string, addLink func(string) string, addSound func([]byte, string) (string, bool), addMedia func([]byte, string) (string, bool), addAVMedia func(*SlideMedia) (string, string, bool), timings *[]pptxWriteMediaTiming) []byte {
	if el.Media == nil || len(el.Media.Data) == 0 || addAVMedia == nil {
		return buf
	}
	linkRID, embedRID, ok := addAVMedia(el.Media)
	if !ok {
		return buf
	}
	posterData := el.Media.PosterData
	posterFmt := el.Media.PosterFormat
	if len(posterData) == 0 {
		posterData = el.ImageData
		posterFmt = el.ImageFormat
	}
	if len(posterData) == 0 {
		posterData = pptxDefaultPosterBytes()
		posterFmt = "png"
	}
	posterRID, pok := addMedia(posterData, posterFmt)
	if !pok {
		return buf
	}
	kind := strings.ToLower(strings.TrimSpace(el.Media.Kind))
	if kind != "audio" {
		kind = "video"
	}
	buf = append(buf, `<p:pic><p:nvPicPr><p:cNvPr id="`...)
	buf = strconv.AppendUint(buf, uint64(shapeID), 10)
	buf = append(buf, `" name="`...)
	buf = appendXMLEscaped(buf, name)
	if el.Alt != "" {
		buf = append(buf, `" descr="`...)
		buf = appendXMLEscaped(buf, el.Alt)
	}
	if el.Hidden {
		buf = append(buf, `" hidden="1`...)
	}
	buf = append(buf, `"`...)
	buf = pptxAppendCNvPrActionsXML(buf, el, addLink, addSound)
	buf = append(buf, `<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr><p:nvPr>`...)
	if kind == "audio" {
		buf = append(buf, `<a:audioFile r:link="`...)
	} else {
		buf = append(buf, `<a:videoFile r:link="`...)
	}
	buf = appendXMLEscaped(buf, linkRID)
	buf = append(buf, `"/><p:extLst><p:ext uri="`...)
	buf = append(buf, pptxMediaExtURI...)
	buf = append(buf, `"><p14:media xmlns:p14="`...)
	buf = append(buf, pptxNSP14...)
	buf = append(buf, `" r:embed="`...)
	buf = appendXMLEscaped(buf, embedRID)
	hasTrim := el.Media.TrimStartMs > 0 || el.Media.TrimEndMs > 0
	hasFade := el.Media.FadeInMs > 0 || el.Media.FadeOutMs > 0
	if hasTrim || hasFade {
		buf = append(buf, `">`...)
		if hasTrim {
			buf = append(buf, `<p14:trim`...)
			if el.Media.TrimStartMs > 0 {
				buf = append(buf, ` st="`...)
				buf = strconv.AppendInt(buf, int64(el.Media.TrimStartMs), 10)
				buf = append(buf, '"')
			}
			if el.Media.TrimEndMs > 0 {
				buf = append(buf, ` end="`...)
				buf = strconv.AppendInt(buf, int64(el.Media.TrimEndMs), 10)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		}
		if hasFade {
			buf = append(buf, `<p14:fade`...)
			if el.Media.FadeInMs > 0 {
				buf = append(buf, ` in="`...)
				buf = strconv.AppendInt(buf, int64(el.Media.FadeInMs), 10)
				buf = append(buf, '"')
			}
			if el.Media.FadeOutMs > 0 {
				buf = append(buf, ` out="`...)
				buf = strconv.AppendInt(buf, int64(el.Media.FadeOutMs), 10)
				buf = append(buf, '"')
			}
			buf = append(buf, `/>`...)
		}
		buf = append(buf, `</p14:media>`...)
	} else {
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</p:ext></p:extLst></p:nvPr></p:nvPicPr><p:blipFill><a:blip r:embed="`...)
	buf = appendXMLEscaped(buf, posterRID)
	if el.ImageEffects != nil {
		buf = append(buf, `">`...)
		buf = pptxAppendImageEffectsXML(buf, el.ImageEffects)
		buf = append(buf, `</a:blip>`...)
	} else {
		buf = append(buf, `"/>`...)
	}
	buf = pptxAppendSrcRectXML(buf, el.Crop)
	buf = append(buf, `<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>`...)
	buf = pptxAppendXfrmXML(buf, "a:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, false, gfxgo.Rect{})
	if el.CustomGeom != nil {
		buf = pptxAppendCustomGeometryXML(buf, el.CustomGeom, el.Bounds.Width(), el.Bounds.Height())
	} else if el.CustomPath != nil && !el.CustomPath.Empty() {
		buf = pptxAppendCustomGeomXML(buf, *el.CustomPath, el.Bounds.Width(), el.Bounds.Height())
	} else {
		buf = pptxAppendPresetGeomXML(buf, el.PresetGeom, el.AdjustValues)
	}
	if el.Stroke != nil {
		buf = pptxAppendStrokeXMLWithMedia(buf, "a:ln", el.Stroke, gfxgo.RectXYWH(0, 0, el.Bounds.Width(), el.Bounds.Height()), addMedia)
	}
	buf = pptxAppendEffectsXML(buf, el.Effects)
	buf = appendDML3DXML(buf, el.Scene3D, el.Shape3D)
	if timings != nil {
		*timings = append(*timings, pptxWriteMediaTiming{
			shapeID:          shapeID,
			kind:             kind,
			autoPlay:         el.Media.AutoPlay,
			loop:             el.Media.Loop,
			hasVolume:        el.Media.Volume > 0,
			volume:           el.Media.Volume,
			playAcrossSlides: el.Media.PlayAcrossSlides,
			hideDuringShow:   el.Media.HideDuringShow,
		})
	}
	return append(buf, `</p:spPr></p:pic>`...)
}

// pptxAppendElementXML 递归将SlideElement序列化为PresentationML标准XML节点（保留原ShapeID、Hidden、3D、动作、SmartArt与继承链）
// 入参: buf 目标XML字节缓冲, el 幻灯片元素模型, ctx PPTX写出状态, idAlloc 稳定形状ID分配器, addLink 注册超链接回调, addSound 注册动作音效回调, addMedia 注册图片媒体回调, addChart 注册图表部件回调, addAVMedia 注册音视频部件回调, addRawRel 注册原始关系回调, addSlideRel 注册幻灯片局部关系回调, timings 媒体时间轴收集切片指针
// 返回: []byte 追加后的XML字节切片
func pptxAppendElementXML(buf []byte, el SlideElement, ctx *pptxWriteContext, idAlloc *pptxShapeIDAllocator, addLink func(string) string, addSound func([]byte, string) (string, bool), addMedia func([]byte, string) (string, bool), addChart func(*Chart) (string, string, bool, bool), addAVMedia func(*SlideMedia) (string, string, bool), addRawRel func(string, opcRel, map[string]OPCPart) string, addSlideRel func(relType, target string) string, timings *[]pptxWriteMediaTiming) []byte {
	shapeID := pptxAllocShapeID(idAlloc, el.ShapeID)
	name := el.Name
	if name == "" {
		name = fmt.Sprintf("Element %d", shapeID)
	}
	switch el.Kind {
	case "group":
		buf = append(buf, `<p:grpSp><p:nvGrpSpPr><p:cNvPr id="`...)
		buf = strconv.AppendUint(buf, uint64(shapeID), 10)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, name)
		if el.Hidden {
			buf = append(buf, `" hidden="1`...)
		}
		buf = append(buf, `"`...)
		buf = pptxAppendCNvPrActionsXML(buf, el, addLink, addSound)
		buf = append(buf, `<p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr>`...)
		grpBounds := el.Bounds
		var chBounds gfxgo.Rect
		if el.GroupChildBounds != nil {
			chBounds = *el.GroupChildBounds
		} else {
			chBounds = pptxGroupChildrenBounds(el.Children, grpBounds)
		}
		if grpBounds.Empty() && !chBounds.Empty() {
			grpBounds = chBounds
		}
		buf = pptxAppendXfrmXML(buf, "a:xfrm", grpBounds, el.Rotation, el.FlipH, el.FlipV, true, chBounds)
		if el.Fill != nil {
			buf = pptxAppendPaintXMLWithMedia(buf, el.Fill, gfxgo.RectXYWH(0, 0, grpBounds.Width(), grpBounds.Height()), addMedia)
		}
		buf = pptxAppendEffectsXML(buf, el.Effects)
		buf = appendDML3DXML(buf, el.Scene3D, el.Shape3D)
		buf = append(buf, `</p:grpSpPr>`...)
		for _, ch := range el.Children {
			buf = pptxAppendElementXML(buf, ch, ctx, idAlloc, addLink, addSound, addMedia, addChart, addAVMedia, addRawRel, addSlideRel, timings)
		}
		return append(buf, `</p:grpSp>`...)
	case "chart":
		return pptxAppendChartXML(buf, el, shapeID, name, addLink, addSound, addChart)
	case "media":
		return pptxAppendMediaXML(buf, el, shapeID, name, addLink, addSound, addMedia, addAVMedia, timings)
	case "smartart":
		if el.SmartArt != nil && ctx != nil && addSlideRel != nil {
			return pptxAppendSmartArtXML(buf, el, shapeID, name, ctx, addLink, addSound, addSlideRel)
		}
		if len(el.RawGraphicXML) > 0 {
			ridMap := make(map[string]string, len(el.rawRels))
			if addRawRel != nil {
				for _, r := range el.rawRels {
					if r.ID != "" {
						ridMap[r.ID] = addRawRel(el.srcPartPath, r, el.rawParts)
					}
				}
			}
			return append(buf, pptxRewriteRawGraphicXML(el.RawGraphicXML, shapeID, ridMap)...)
		}
		return buf
	case "ole", "graphicFrame":
		if len(el.RawGraphicXML) > 0 {
			ridMap := make(map[string]string, len(el.rawRels))
			if addRawRel != nil {
				for _, r := range el.rawRels {
					if r.ID != "" {
						ridMap[r.ID] = addRawRel(el.srcPartPath, r, el.rawParts)
					}
				}
			}
			return append(buf, pptxRewriteRawGraphicXML(el.RawGraphicXML, shapeID, ridMap)...)
		}
		if len(el.ImageData) > 0 {
			elCopy := el
			elCopy.Kind = "image"
			return pptxAppendElementXML(buf, elCopy, ctx, idAlloc, addLink, addSound, addMedia, addChart, addAVMedia, addRawRel, addSlideRel, timings)
		}
		return buf
	case "image":
		var rasterData []byte
		var rasterFmt string
		var svgData []byte
		if len(el.SVGData) > 0 {
			svgData = el.SVGData
			detExt, _ := detectMediaExtAndMIME(el.ImageData, el.ImageFormat)
			if len(el.ImageData) > 0 && detExt != "svg" {
				rasterData = el.ImageData
				rasterFmt = el.ImageFormat
			} else if pngBytes, ok := rasterizeSVGToFallbackPNG(svgData, el.Bounds.Width(), el.Bounds.Height(), nil); ok {
				rasterData = pngBytes
				rasterFmt = "png"
			} else {
				rasterData = pptxDefaultPosterBytes()
				rasterFmt = "png"
			}
		} else if len(el.ImageData) > 0 {
			detExt, _ := detectMediaExtAndMIME(el.ImageData, el.ImageFormat)
			if detExt == "svg" {
				svgData = el.ImageData
				if pngBytes, ok := rasterizeSVGToFallbackPNG(svgData, el.Bounds.Width(), el.Bounds.Height(), nil); ok {
					rasterData = pngBytes
					rasterFmt = "png"
				} else {
					rasterData = pptxDefaultPosterBytes()
					rasterFmt = "png"
				}
			} else {
				rasterData = el.ImageData
				rasterFmt = el.ImageFormat
			}
		}
		rid, ok := addMedia(rasterData, rasterFmt)
		if !ok {
			return buf
		}
		svgRID := ""
		if len(svgData) > 0 {
			if sr, sok := addMedia(svgData, "svg"); sok {
				svgRID = sr
			}
		}
		buf = append(buf, `<p:pic><p:nvPicPr><p:cNvPr id="`...)
		buf = strconv.AppendUint(buf, uint64(shapeID), 10)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, name)
		if el.Alt != "" {
			buf = append(buf, `" descr="`...)
			buf = appendXMLEscaped(buf, el.Alt)
		}
		if el.Hidden {
			buf = append(buf, `" hidden="1`...)
		}
		buf = append(buf, `"`...)
		buf = pptxAppendCNvPrActionsXML(buf, el, addLink, addSound)
		buf = append(buf, `<p:cNvPicPr><a:picLocks noChangeAspect="1"/></p:cNvPicPr>`...)
		if el.Placeholder != "" || el.PlaceholderIdx != "" {
			buf = append(buf, `<p:nvPr><p:ph`...)
			if el.Placeholder != "" {
				buf = append(buf, ` type="`...)
				buf = appendXMLEscaped(buf, el.Placeholder)
				buf = append(buf, '"')
			}
			if el.PlaceholderIdx != "" {
				buf = append(buf, ` idx="`...)
				buf = appendXMLEscaped(buf, el.PlaceholderIdx)
				buf = append(buf, '"')
			}
			buf = append(buf, `/></p:nvPr>`...)
		} else {
			buf = append(buf, `<p:nvPr/>`...)
		}
		buf = append(buf, `</p:nvPicPr><p:blipFill><a:blip r:embed="`...)
		buf = appendXMLEscaped(buf, rid)
		if el.ImageEffects != nil || svgRID != "" {
			buf = append(buf, `">`...)
			var imgExt []byte
			if el.ImageEffects != nil {
				buf = pptxAppendImageEffectsCoreXML(buf, el.ImageEffects)
				imgExt = pptxAppendImageEffectsExtXML(nil, el.ImageEffects)
			}
			if len(imgExt) > 0 || svgRID != "" {
				buf = append(buf, `<a:extLst>`...)
				buf = append(buf, imgExt...)
				if svgRID != "" {
					buf = append(buf, `<a:ext uri="`...)
					buf = append(buf, pptxSVGBlipExtURI...)
					buf = append(buf, `"><asvg:svgBlip xmlns:asvg="`...)
					buf = append(buf, pptxNSASVG...)
					buf = append(buf, `" r:embed="`...)
					buf = appendXMLEscaped(buf, svgRID)
					buf = append(buf, `"/></a:ext>`...)
				}
				buf = append(buf, `</a:extLst>`...)
			}
			buf = append(buf, `</a:blip>`...)
		} else {
			buf = append(buf, `"/>`...)
		}
		buf = pptxAppendSrcRectXML(buf, el.Crop)
		if el.ImageTile {
			buf = append(buf, `<a:tile`...)
			if el.ImageTileOffsetX != 0 {
				buf = append(buf, ` tx="`...)
				buf = strconv.AppendInt(buf, ptToEMU(el.ImageTileOffsetX), 10)
				buf = append(buf, '"')
			}
			if el.ImageTileOffsetY != 0 {
				buf = append(buf, ` ty="`...)
				buf = strconv.AppendInt(buf, ptToEMU(el.ImageTileOffsetY), 10)
				buf = append(buf, '"')
			}
			if el.ImageTileScaleX > 0 && el.ImageTileScaleX != 1 {
				buf = append(buf, ` sx="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(el.ImageTileScaleX*100000.0)), 10)
				buf = append(buf, '"')
			}
			if el.ImageTileScaleY > 0 && el.ImageTileScaleY != 1 {
				buf = append(buf, ` sy="`...)
				buf = strconv.AppendInt(buf, int64(math.Round(el.ImageTileScaleY*100000.0)), 10)
				buf = append(buf, '"')
			}
			if el.ImageTileFlip != "" {
				buf = append(buf, ` flip="`...)
				buf = appendXMLEscaped(buf, el.ImageTileFlip)
				buf = append(buf, '"')
			}
			if el.ImageTileAlign != "" {
				buf = append(buf, ` algn="`...)
				buf = appendXMLEscaped(buf, el.ImageTileAlign)
				buf = append(buf, '"')
			}
			buf = append(buf, `/></p:blipFill><p:spPr>`...)
		} else if !el.ImageFillRect.Empty() {
			l := int64(math.Round(el.ImageFillRect.Min.X * 100000.0))
			t := int64(math.Round(el.ImageFillRect.Min.Y * 100000.0))
			r := int64(math.Round((1.0 - el.ImageFillRect.Max.X) * 100000.0))
			b := int64(math.Round((1.0 - el.ImageFillRect.Max.Y) * 100000.0))
			buf = append(buf, `<a:stretch><a:fillRect l="`...)
			buf = strconv.AppendInt(buf, l, 10)
			buf = append(buf, `" t="`...)
			buf = strconv.AppendInt(buf, t, 10)
			buf = append(buf, `" r="`...)
			buf = strconv.AppendInt(buf, r, 10)
			buf = append(buf, `" b="`...)
			buf = strconv.AppendInt(buf, b, 10)
			buf = append(buf, `"/></a:stretch></p:blipFill><p:spPr>`...)
		} else {
			buf = append(buf, `<a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>`...)
		}
		buf = pptxAppendXfrmXML(buf, "a:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, false, gfxgo.Rect{})
		if el.CustomGeom != nil {
			buf = pptxAppendCustomGeometryXML(buf, el.CustomGeom, el.Bounds.Width(), el.Bounds.Height())
		} else if el.CustomPath != nil && !el.CustomPath.Empty() {
			buf = pptxAppendCustomGeomXML(buf, *el.CustomPath, el.Bounds.Width(), el.Bounds.Height())
		} else {
			buf = pptxAppendPresetGeomXML(buf, el.PresetGeom, el.AdjustValues)
		}
		localBounds := gfxgo.RectXYWH(0, 0, el.Bounds.Width(), el.Bounds.Height())
		if el.UseGroupFill {
			buf = append(buf, `<a:grpFill/>`...)
		} else if el.Fill != nil {
			buf = pptxAppendPaintXMLWithMedia(buf, el.Fill, localBounds, addMedia)
		}
		if el.Stroke != nil {
			buf = pptxAppendStrokeXMLWithMedia(buf, "a:ln", el.Stroke, localBounds, addMedia)
		}
		buf = pptxAppendEffectsXML(buf, el.Effects)
		buf = appendDML3DXML(buf, el.Scene3D, el.Shape3D)
		return append(buf, `</p:spPr></p:pic>`...)
	case "table":
		if el.Table == nil || len(el.Table.Rows) == 0 {
			return buf
		}
		return pptxAppendTableXML(buf, el, shapeID, name, addLink, addMedia, addSound)
	default:
		if el.IsConnector {
			buf = append(buf, `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="`...)
			buf = strconv.AppendUint(buf, uint64(shapeID), 10)
			buf = append(buf, `" name="`...)
			buf = appendXMLEscaped(buf, name)
			if el.Alt != "" {
				buf = append(buf, `" descr="`...)
				buf = appendXMLEscaped(buf, el.Alt)
			}
			if el.Hidden {
				buf = append(buf, `" hidden="1`...)
			}
			buf = append(buf, `"`...)
			buf = pptxAppendCNvPrActionsXML(buf, el, addLink, addSound)
			if el.StartConnID != "" || el.EndConnID != "" {
				buf = append(buf, `<p:cNvCxnSpPr>`...)
				if el.StartConnID != "" {
					buf = append(buf, `<a:stCxn id="`...)
					buf = appendXMLEscaped(buf, el.StartConnID)
					buf = append(buf, `" idx="`...)
					buf = strconv.AppendInt(buf, int64(el.StartConnIdx), 10)
					buf = append(buf, `"/>`...)
				}
				if el.EndConnID != "" {
					buf = append(buf, `<a:endCxn id="`...)
					buf = appendXMLEscaped(buf, el.EndConnID)
					buf = append(buf, `" idx="`...)
					buf = strconv.AppendInt(buf, int64(el.EndConnIdx), 10)
					buf = append(buf, `"/>`...)
				}
				buf = append(buf, `</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr>`...)
			} else {
				buf = append(buf, `<p:cNvCxnSpPr/><p:nvPr/></p:nvCxnSpPr><p:spPr>`...)
			}
			buf = pptxAppendXfrmXML(buf, "a:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, false, gfxgo.Rect{})
			if el.CustomGeom != nil {
				buf = pptxAppendCustomGeometryXML(buf, el.CustomGeom, el.Bounds.Width(), el.Bounds.Height())
			} else if el.CustomPath != nil && !el.CustomPath.Empty() {
				buf = pptxAppendCustomGeomXML(buf, *el.CustomPath, el.Bounds.Width(), el.Bounds.Height())
			} else {
				preset := el.PresetGeom
				if preset == "" {
					preset = "line"
				}
				buf = pptxAppendPresetGeomXML(buf, preset, el.AdjustValues)
			}
			localBounds := gfxgo.RectXYWH(0, 0, el.Bounds.Width(), el.Bounds.Height())
			if el.Stroke != nil {
				buf = pptxAppendStrokeXMLWithMedia(buf, "a:ln", el.Stroke, localBounds, addMedia)
			}
			buf = pptxAppendEffectsXML(buf, el.Effects)
			buf = appendDML3DXML(buf, el.Scene3D, el.Shape3D)
			return append(buf, `</p:spPr></p:cxnSp>`...)
		}
		buf = append(buf, `<p:sp><p:nvSpPr><p:cNvPr id="`...)
		buf = strconv.AppendUint(buf, uint64(shapeID), 10)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, name)
		if el.Alt != "" {
			buf = append(buf, `" descr="`...)
			buf = appendXMLEscaped(buf, el.Alt)
		}
		if el.Hidden {
			buf = append(buf, `" hidden="1`...)
		}
		buf = append(buf, `"`...)
		buf = pptxAppendCNvPrActionsXML(buf, el, addLink, addSound)
		if el.Kind == "textbox" {
			buf = append(buf, `<p:cNvSpPr txBox="1"/>`...)
		} else {
			buf = append(buf, `<p:cNvSpPr/>`...)
		}
		if el.Placeholder != "" || el.PlaceholderIdx != "" {
			buf = append(buf, `<p:nvPr><p:ph`...)
			if el.Placeholder != "" {
				buf = append(buf, ` type="`...)
				buf = appendXMLEscaped(buf, el.Placeholder)
				buf = append(buf, '"')
			}
			if el.PlaceholderIdx != "" {
				buf = append(buf, ` idx="`...)
				buf = appendXMLEscaped(buf, el.PlaceholderIdx)
				buf = append(buf, '"')
			}
			buf = append(buf, `/></p:nvPr>`...)
		} else {
			buf = append(buf, `<p:nvPr/>`...)
		}
		buf = append(buf, `</p:nvSpPr><p:spPr>`...)
		isPH := el.Placeholder != "" || el.PlaceholderIdx != ""
		if !isPH || !el.Bounds.Empty() || math.Abs(el.Rotation) > 1e-6 || el.FlipH || el.FlipV {
			buf = pptxAppendXfrmXML(buf, "a:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, false, gfxgo.Rect{})
		}
		if el.CustomGeom != nil {
			buf = pptxAppendCustomGeometryXML(buf, el.CustomGeom, el.Bounds.Width(), el.Bounds.Height())
		} else if el.CustomPath != nil && !el.CustomPath.Empty() {
			buf = pptxAppendCustomGeomXML(buf, *el.CustomPath, el.Bounds.Width(), el.Bounds.Height())
		} else if !isPH || el.PresetGeom != "" || len(el.AdjustValues) > 0 {
			buf = pptxAppendPresetGeomXML(buf, el.PresetGeom, el.AdjustValues)
		}
		localBounds := gfxgo.RectXYWH(0, 0, el.Bounds.Width(), el.Bounds.Height())
		if el.UseGroupFill {
			buf = append(buf, `<a:grpFill/>`...)
		} else if el.Fill != nil {
			buf = pptxAppendPaintXMLWithMedia(buf, el.Fill, localBounds, addMedia)
		}
		if el.Stroke != nil {
			buf = pptxAppendStrokeXMLWithMedia(buf, "a:ln", el.Stroke, localBounds, addMedia)
		}
		buf = pptxAppendEffectsXML(buf, el.Effects)
		buf = appendDML3DXML(buf, el.Scene3D, el.Shape3D)
		buf = append(buf, `</p:spPr><p:txBody>`...)
		buf = pptxAppendBodyPrXML(buf, el)
		buf = append(buf, `<a:lstStyle/>`...)
		buf = pptxAppendParagraphsXML(buf, el.Paragraphs, addLink, addMedia, addSound)
		return append(buf, `</p:txBody></p:sp>`...)
	}
}

// pptxScenePaintSame 判断两个可选ScenePaint画刷是否等价以判定表格单元格填充是否仍继承自表样式
// 入参: a/b 待比较的两个画刷指针
// 返回: bool 两者是否语义等价
func pptxScenePaintSame(a, b *ScenePaint) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return a.Kind == b.Kind && a.Color == b.Color && a.BgColor == b.BgColor && a.Pattern == b.Pattern && len(a.Stops) == len(b.Stops)
}

// pptxSceneStrokeSame 判断两个可选SceneStroke描边是否等价以判定表格边框是否仍继承自表样式
// 入参: a/b 待比较的两个描边指针
// 返回: bool 两者是否语义等价
func pptxSceneStrokeSame(a, b *SceneStroke) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	return math.Abs(a.Width-b.Width) < 1e-4 && a.Paint.Kind == b.Paint.Kind && a.Paint.Color == b.Paint.Color && a.Compound == b.Compound && len(a.Dash) == len(b.Dash)
}

// pptxAppendTableXML 将原生表格序列化为ECMA-376<p:graphicFrame>/<a:tbl>节点（含tableStyleId、样式继承防固化、全标志、斜线与完整画刷，且不写非标准bandSize属性）
// 入参: buf 目标XML字节缓冲, el 表格元素模型, shapeID 形状唯一编号, name 形状名称, addLink 注册超链接回调, addMedia 注册填充图片回调, addSound 注册动作音效回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendTableXML(buf []byte, el SlideElement, shapeID uint32, name string, addLink func(string) string, addMedia func([]byte, string) (string, bool), addSound func([]byte, string) (string, bool)) []byte {
	tbl := el.Table
	nRows := len(tbl.Rows)
	nCols := len(tbl.ColWidths)
	for _, row := range tbl.Rows {
		if len(row) > nCols {
			nCols = len(row)
		}
	}
	if nRows == 0 || nCols == 0 {
		return buf
	}
	colWidths := make([]float64, nCols)
	for c := 0; c < nCols; c++ {
		if c < len(tbl.ColWidths) && tbl.ColWidths[c] > 0 {
			colWidths[c] = tbl.ColWidths[c]
		} else {
			colWidths[c] = math.Max(el.Bounds.Width()/float64(nCols), 40.0)
		}
	}
	rowHeights := make([]float64, nRows)
	for r := 0; r < nRows; r++ {
		if r < len(tbl.RowHeights) && tbl.RowHeights[r] > 0 {
			rowHeights[r] = tbl.RowHeights[r]
		} else {
			rowHeights[r] = math.Max(el.Bounds.Height()/float64(nRows), 24.0)
		}
	}
	mergeGrid := pptxComputeTableMergeMatrix(tbl, nRows, nCols)
	buf = append(buf, `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="`...)
	buf = strconv.AppendUint(buf, uint64(shapeID), 10)
	buf = append(buf, `" name="`...)
	buf = appendXMLEscaped(buf, name)
	if el.Hidden {
		buf = append(buf, `" hidden="1`...)
	}
	buf = append(buf, `"`...)
	buf = pptxAppendCNvPrActionsXML(buf, el, addLink, addSound)
	buf = append(buf, `<p:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></p:cNvGraphicFramePr>`...)
	if el.Placeholder != "" || el.PlaceholderIdx != "" {
		buf = append(buf, `<p:nvPr><p:ph`...)
		if el.Placeholder != "" {
			buf = append(buf, ` type="`...)
			buf = appendXMLEscaped(buf, el.Placeholder)
			buf = append(buf, '"')
		}
		if el.PlaceholderIdx != "" {
			buf = append(buf, ` idx="`...)
			buf = appendXMLEscaped(buf, el.PlaceholderIdx)
			buf = append(buf, '"')
		}
		buf = append(buf, `/></p:nvPr>`...)
	} else {
		buf = append(buf, `<p:nvPr/>`...)
	}
	buf = append(buf, `</p:nvGraphicFramePr>`...)
	buf = pptxAppendXfrmXML(buf, "p:xfrm", el.Bounds, el.Rotation, el.FlipH, el.FlipV, false, gfxgo.Rect{})
	buf = append(buf, `<a:graphic><a:graphicData uri="`...)
	buf = append(buf, pptxCTTableURI...)
	buf = append(buf, `"><a:tbl><a:tblPr`...)
	if tbl.FirstRow {
		buf = append(buf, ` firstRow="1"`...)
	}
	if tbl.LastRow {
		buf = append(buf, ` lastRow="1"`...)
	}
	if tbl.FirstCol {
		buf = append(buf, ` firstCol="1"`...)
	}
	if tbl.LastCol {
		buf = append(buf, ` lastCol="1"`...)
	}
	if tbl.BandRow {
		buf = append(buf, ` bandRow="1"`...)
	}
	if tbl.BandCol {
		buf = append(buf, ` bandCol="1"`...)
	}
	if tbl.RTL {
		buf = append(buf, ` rtl="1"`...)
	}
	hasTblBg := tbl.Background != nil && tbl.Background.Kind != ScenePaintNone
	hasTblPrChild := hasTblBg || tbl.Effects != nil || tbl.StyleID != ""
	if hasTblPrChild {
		buf = append(buf, '>')
		if hasTblBg {
			totalW, totalH := 0.0, 0.0
			for _, cw := range colWidths {
				totalW += cw
			}
			for _, rh := range rowHeights {
				totalH += rh
			}
			buf = pptxAppendPaintXMLWithMedia(buf, tbl.Background, gfxgo.RectXYWH(0, 0, totalW, totalH), addMedia)
		}
		if tbl.Effects != nil {
			buf = pptxAppendEffectsXML(buf, tbl.Effects)
		}
		if tbl.StyleID != "" {
			buf = append(buf, `<a:tableStyleId>`...)
			buf = appendXMLEscaped(buf, tbl.StyleID)
			buf = append(buf, `</a:tableStyleId>`...)
		}
		buf = append(buf, `</a:tblPr><a:tblGrid>`...)
	} else {
		buf = append(buf, `/><a:tblGrid>`...)
	}
	for c := 0; c < nCols; c++ {
		buf = append(buf, `<a:gridCol w="`...)
		buf = strconv.AppendInt(buf, ptToEMU(colWidths[c]), 10)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</a:tblGrid>`...)
	hasStyle := tbl.StyleID != ""
	for r := 0; r < nRows; r++ {
		buf = append(buf, `<a:tr h="`...)
		buf = strconv.AppendInt(buf, ptToEMU(rowHeights[r]), 10)
		buf = append(buf, `">`...)
		for c := 0; c < nCols; c++ {
			mf := mergeGrid[r][c]
			var cell SlideTableCell
			if r < len(tbl.Rows) && c < len(tbl.Rows[r]) {
				cell = tbl.Rows[r][c]
			}
			buf = append(buf, `<a:tc`...)
			if mf.gridSpan > 1 {
				buf = append(buf, ` gridSpan="`...)
				buf = strconv.AppendInt(buf, int64(mf.gridSpan), 10)
				buf = append(buf, '"')
			}
			if mf.rowSpan > 1 {
				buf = append(buf, ` rowSpan="`...)
				buf = strconv.AppendInt(buf, int64(mf.rowSpan), 10)
				buf = append(buf, '"')
			}
			if mf.hMerge {
				buf = append(buf, ` hMerge="1"`...)
			}
			if mf.vMerge {
				buf = append(buf, ` vMerge="1"`...)
			}
			buf = append(buf, `><a:txBody>`...)
			buf = pptxAppendCellBodyPrXML(buf, cell)
			buf = append(buf, `<a:lstStyle/>`...)
			paras := cell.Paragraphs
			if len(paras) == 0 && cell.Text != "" && !mf.hMerge && !mf.vMerge {
				lines := strings.Split(cell.Text, "\n")
				paras = make([]SlideParagraph, len(lines))
				for li, line := range lines {
					paras[li] = SlideParagraph{
						Align: "left",
						Runs: []SlideRun{{
							Text:       line,
							FontFamily: "Calibri",
							FontSize:   14,
							Color:      gfxgo.Black,
						}},
					}
				}
			}
			buf = pptxAppendParagraphsXML(buf, paras, addLink, addMedia, addSound)
			buf = append(buf, `</a:txBody><a:tcPr`...)
			pad := cell.Padding
			buf = append(buf, ` marL="`...)
			buf = strconv.AppendInt(buf, ptToEMU(pad[3]), 10)
			buf = append(buf, `" marR="`...)
			buf = strconv.AppendInt(buf, ptToEMU(pad[1]), 10)
			buf = append(buf, `" marT="`...)
			buf = strconv.AppendInt(buf, ptToEMU(pad[0]), 10)
			buf = append(buf, `" marB="`...)
			buf = strconv.AppendInt(buf, ptToEMU(pad[2]), 10)
			buf = append(buf, `" anchor="`...)
			buf = append(buf, pptxVAlignToDML(cell.VAlign)...)
			buf = append(buf, '"')
			if cell.AnchorCtr {
				buf = append(buf, ` anchorCtr="1"`...)
			}
			if cell.Vert != "" && cell.Vert != "horz" {
				buf = append(buf, ` vert="`...)
				buf = appendXMLEscaped(buf, cell.Vert)
				buf = append(buf, '"')
			}
			buf = append(buf, '>')
			cwSum := 0.0
			for dc := 0; dc < mf.gridSpan && c+dc < len(colWidths); dc++ {
				cwSum += colWidths[c+dc]
			}
			rhSum := 0.0
			for dr := 0; dr < mf.rowSpan && r+dr < len(rowHeights); dr++ {
				rhSum += rowHeights[r+dr]
			}
			cellBounds := gfxgo.RectXYWH(0, 0, cwSum, rhSum)
			skipBorder := func(side int) bool {
				return hasStyle && cell.borderFromStyle[side] && pptxSceneStrokeSame(cell.Borders[side], cell.borderFromStyleSnap[side])
			}
			if !skipBorder(3) {
				buf = pptxAppendStrokeXMLWithMedia(buf, "a:lnL", cell.Borders[3], cellBounds, addMedia)
			}
			if !skipBorder(1) {
				buf = pptxAppendStrokeXMLWithMedia(buf, "a:lnR", cell.Borders[1], cellBounds, addMedia)
			}
			if !skipBorder(0) {
				buf = pptxAppendStrokeXMLWithMedia(buf, "a:lnT", cell.Borders[0], cellBounds, addMedia)
			}
			if !skipBorder(2) {
				buf = pptxAppendStrokeXMLWithMedia(buf, "a:lnB", cell.Borders[2], cellBounds, addMedia)
			}
			buf = pptxAppendStrokeXMLWithMedia(buf, "a:lnTlToBr", cell.DiagTLBR, cellBounds, addMedia)
			buf = pptxAppendStrokeXMLWithMedia(buf, "a:lnBlToTr", cell.DiagBLTR, cellBounds, addMedia)
			if cell.Cell3D != nil {
				buf = appendTableCell3DXML(buf, cell.Cell3D)
			}
			skipFill := hasStyle && cell.fillFromStyle && pptxScenePaintSame(cell.FillPaint, cell.fillFromStyleSnap) && (cell.Fill == nil || (cell.fillFromStyleSnap != nil && cell.fillFromStyleSnap.Kind == ScenePaintSolid && *cell.Fill == cell.fillFromStyleSnap.Color))
			if !skipFill {
				if cell.FillPaint != nil && cell.FillPaint.Kind != ScenePaintNone {
					buf = pptxAppendPaintXMLWithMedia(buf, cell.FillPaint, cellBounds, addMedia)
				} else if cell.Fill != nil && cell.Fill.A > 0 {
					buf = append(buf, `<a:solidFill>`...)
					buf = pptxAppendColorXML(buf, *cell.Fill)
					buf = append(buf, `</a:solidFill>`...)
				}
			}
			buf = append(buf, `</a:tcPr></a:tc>`...)
		}
		buf = append(buf, `</a:tr>`...)
	}
	return append(buf, `</a:tbl></a:graphicData></a:graphic></p:graphicFrame>`...)
}

// pptxModifyVerifierAlgInfo 将保护哈希算法名映射为cryptProviderType与cryptAlgorithmSid
// 入参: alg 保护哈希算法名称
// 返回: string 加密提供者类型, int 哈希算法SID编号
func pptxModifyVerifierAlgInfo(alg string) (string, int) {
	switch strings.ToUpper(strings.ReplaceAll(strings.TrimSpace(alg), "-", "")) {
	case "SHA384":
		return "rsaAES", 13
	case "SHA256":
		return "rsaAES", 12
	case "SHA1":
		return "rsaFull", 4
	case "MD5":
		return "rsaFull", 3
	default:
		return "rsaAES", 14
	}
}

// pptxResolveProtectionHash 从PresentationProtection解析或现算标准ECMA-376修改保护哈希
// 入参: prot 演示文稿修改保护配置
// 返回: ProtectionHash 保护哈希结构体, bool 是否成功获取有效哈希
func pptxResolveProtectionHash(prot *PresentationProtection) (ProtectionHash, bool) {
	if prot == nil {
		return ProtectionHash{}, false
	}
	if len(prot.Hash.Hash) > 0 {
		return prot.Hash, true
	}
	if len(prot.Password) == 0 {
		return ProtectionHash{}, false
	}
	ph, err := hashProtectionPassword(prot.Password, prot.Hash.Algorithm, prot.Hash.SpinCount)
	if err != nil {
		return ProtectionHash{}, false
	}
	return ph, true
}

// pptxAppendModifyVerifierXML 将修改保护哈希序列化为<p:modifyVerifier>节点
// 入参: buf 目标XML字节缓冲, prot 演示文稿修改保护配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendModifyVerifierXML(buf []byte, prot *PresentationProtection) []byte {
	ph, ok := pptxResolveProtectionHash(prot)
	if !ok || len(ph.Hash) == 0 {
		return buf
	}
	provType, sid := pptxModifyVerifierAlgInfo(ph.Algorithm)
	spin := ph.SpinCount
	if spin < 0 {
		spin = offCryptoDefaultSpinCount
	}
	buf = append(buf, `<p:modifyVerifier cryptProviderType="`...)
	buf = append(buf, provType...)
	buf = append(buf, `" cryptAlgorithmClass="hash" cryptAlgorithmType="typeAny" cryptAlgorithmSid="`...)
	buf = strconv.AppendInt(buf, int64(sid), 10)
	buf = append(buf, `" spinCount="`...)
	buf = strconv.AppendInt(buf, int64(spin), 10)
	buf = append(buf, `" saltData="`...)
	buf = append(buf, base64.StdEncoding.EncodeToString(ph.Salt)...)
	buf = append(buf, `" hashData="`...)
	buf = append(buf, base64.StdEncoding.EncodeToString(ph.Hash)...)
	return append(buf, `"/>`...)
}

// pptxBuildCustShowLstXML 按自定义放映列表与幻灯片关系ID切片构造<p:custShowLst>节点
// 入参: pfx 主命名空间前缀, shows 自定义放映方案列表, slideRelIDs 幻灯片关系ID列表
// 返回: []byte <p:custShowLst>节点字节切片
func pptxBuildCustShowLstXML(pfx string, shows []CustomShow, slideRelIDs []string) []byte {
	if len(shows) == 0 {
		return nil
	}
	buf := make([]byte, 0, 64+len(shows)*96)
	buf = append(buf, '<')
	buf = append(buf, pfx...)
	buf = append(buf, "custShowLst>"...)
	usedIDs := make(map[uint32]bool, len(shows))
	nextID := uint32(1)
	wroteAny := false
	for i, sh := range shows {
		id := sh.ID
		if id == 0 || usedIDs[id] {
			for usedIDs[nextID] {
				nextID++
			}
			id = nextID
			nextID++
		}
		usedIDs[id] = true
		name := sh.Name
		if name == "" {
			name = fmt.Sprintf("Custom Show %d", i+1)
		}
		wroteAny = true
		buf = append(buf, '<')
		buf = append(buf, pfx...)
		buf = append(buf, `custShow name="`...)
		buf = appendXMLEscaped(buf, name)
		buf = append(buf, `" id="`...)
		buf = strconv.AppendUint(buf, uint64(id), 10)
		buf = append(buf, `"><`...)
		buf = append(buf, pfx...)
		buf = append(buf, "sldLst>"...)
		for _, sidx := range sh.SlideIndices {
			if sidx < 0 || sidx >= len(slideRelIDs) || slideRelIDs[sidx] == "" {
				continue
			}
			buf = append(buf, '<')
			buf = append(buf, pfx...)
			buf = append(buf, `sld r:id="`...)
			buf = appendXMLEscaped(buf, slideRelIDs[sidx])
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, "</"...)
		buf = append(buf, pfx...)
		buf = append(buf, "sldLst></"...)
		buf = append(buf, pfx...)
		buf = append(buf, "custShow>"...)
	}
	if !wroteAny {
		return nil
	}
	buf = append(buf, "</"...)
	buf = append(buf, pfx...)
	return append(buf, "custShowLst>"...)
}

// pptxBuildSectionLstExtXML 按分节列表与幻灯片sldId切片构造p14:sectionLst扩展节点
// 入参: pfx 主命名空间前缀, sections 分节列表, slideIDs 幻灯片sldId列表
// 返回: []byte <p:ext uri="{521415D9-...}"><p14:sectionLst>...</p:ext>字节切片
func pptxBuildSectionLstExtXML(pfx string, sections []SlideSection, slideIDs []int64) []byte {
	if len(sections) == 0 {
		return nil
	}
	buf := make([]byte, 0, 128+len(sections)*96)
	buf = append(buf, '<')
	buf = append(buf, pfx...)
	buf = append(buf, `ext uri="`...)
	buf = append(buf, pptxSectionLstExtURI...)
	buf = append(buf, `"><p14:sectionLst xmlns:p14="`...)
	buf = append(buf, pptxNSP14...)
	buf = append(buf, `">`...)
	for i, sec := range sections {
		id := strings.TrimSpace(sec.ID)
		if !pptxIsValidGUID(id) {
			id = fmt.Sprintf("{%08X-5E00-4000-8000-%012X}", i+1, i+1)
		}
		buf = append(buf, `<p14:section name="`...)
		buf = appendXMLEscaped(buf, sec.Name)
		buf = append(buf, `" id="`...)
		buf = appendXMLEscaped(buf, id)
		buf = append(buf, `"><p14:sldIdLst>`...)
		for _, sidx := range sec.SlideIndices {
			if sidx < 0 || sidx >= len(slideIDs) || slideIDs[sidx] <= 0 {
				continue
			}
			buf = append(buf, `<p14:sldId id="`...)
			buf = strconv.AppendInt(buf, slideIDs[sidx], 10)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</p14:sldIdLst></p14:section>`...)
	}
	buf = append(buf, `</p14:sectionLst></`...)
	buf = append(buf, pfx...)
	return append(buf, "ext>"...)
}

// pptxBuildPresentationXMLWithSpec 按完整多母版、备注/讲义母版、幻灯片关系、自定义放映、分节、内嵌字体与修改保护规格构造ppt/presentation.xml字节
// 入参: spec 演示文稿主部件写出规格
// 返回: []byte presentation.xml字节切片
func pptxBuildPresentationXMLWithSpec(spec pptxPresWriteSpec) []byte {
	wPt := spec.width
	if wPt <= 0 {
		wPt = pptxDefaultWidthPt
	}
	hPt := spec.height
	if hPt <= 0 {
		hPt = pptxDefaultHeightPt
	}
	notesW := spec.notesWidth
	if notesW <= 0 {
		notesW = pptxDefaultNotesWidthPt
	}
	notesH := spec.notesHeight
	if notesH <= 0 {
		notesH = pptxDefaultNotesHeightPt
	}
	masterRIDs := spec.masterRelIDs
	if len(masterRIDs) == 0 {
		masterRIDs = []string{"rId1"}
	}
	slideIDs := make([]int64, len(spec.slideRelIDs))
	for i := range spec.slideRelIDs {
		sid := int64(256 + i)
		if i < len(spec.slideIDs) && spec.slideIDs[i] > 0 {
			sid = spec.slideIDs[i]
		}
		slideIDs[i] = sid
	}
	buf := make([]byte, 0, 1024+len(spec.slideRelIDs)*48+len(spec.embeddedFontXML))
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>`...)
	buf = append(buf, `<p:presentation xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `" saveSubsetFonts="1"`...)
	if len(spec.embeddedFontXML) > 0 {
		buf = append(buf, ` embedTrueTypeFonts="1"`...)
	}
	if spec.firstSlideNum > 1 {
		buf = append(buf, ` firstSlideNum="`...)
		buf = strconv.AppendInt(buf, int64(spec.firstSlideNum), 10)
		buf = append(buf, '"')
	}
	buf = append(buf, `><p:sldMasterIdLst>`...)
	for i, mrid := range masterRIDs {
		buf = append(buf, `<p:sldMasterId id="`...)
		buf = strconv.AppendInt(buf, int64(2147483648)+int64(i)*1024, 10)
		buf = append(buf, `" r:id="`...)
		buf = appendXMLEscaped(buf, mrid)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</p:sldMasterIdLst>`...)
	if spec.notesMasterRelID != "" {
		buf = append(buf, `<p:notesMasterIdLst><p:notesMasterId r:id="`...)
		buf = appendXMLEscaped(buf, spec.notesMasterRelID)
		buf = append(buf, `"/></p:notesMasterIdLst>`...)
	}
	if spec.handoutMasterRelID != "" {
		buf = append(buf, `<p:handoutMasterIdLst><p:handoutMasterId r:id="`...)
		buf = appendXMLEscaped(buf, spec.handoutMasterRelID)
		buf = append(buf, `"/></p:handoutMasterIdLst>`...)
	}
	if len(spec.slideRelIDs) > 0 {
		buf = append(buf, `<p:sldIdLst>`...)
		for i, srid := range spec.slideRelIDs {
			buf = append(buf, `<p:sldId id="`...)
			buf = strconv.AppendInt(buf, slideIDs[i], 10)
			buf = append(buf, `" r:id="`...)
			buf = appendXMLEscaped(buf, srid)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</p:sldIdLst>`...)
	}
	buf = append(buf, `<p:sldSz cx="`...)
	buf = strconv.AppendInt(buf, ptToEMU(wPt), 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, ptToEMU(hPt), 10)
	if spec.sizeType != "" {
		buf = append(buf, `" type="`...)
		buf = appendXMLEscaped(buf, spec.sizeType)
	}
	buf = append(buf, `"/><p:notesSz cx="`...)
	buf = strconv.AppendInt(buf, ptToEMU(notesW), 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, ptToEMU(notesH), 10)
	buf = append(buf, `"/>`...)
	if len(spec.embeddedFontXML) > 0 {
		buf = append(buf, spec.embeddedFontXML...)
	}
	if csXML := pptxBuildCustShowLstXML("p:", spec.customShows, spec.slideRelIDs); len(csXML) > 0 {
		buf = append(buf, csXML...)
	}
	buf = append(buf, pptxDefaultTextStyleXML...)
	buf = pptxAppendModifyVerifierXML(buf, spec.prot)
	if secExt := pptxBuildSectionLstExtXML("p:", spec.sections, slideIDs); len(secExt) > 0 {
		buf = append(buf, `<p:extLst>`...)
		buf = append(buf, secExt...)
		buf = append(buf, `</p:extLst>`...)
	}
	return append(buf, `</p:presentation>`...)
}

// pptxFillThemeDefaults 为用户构造的共享Theme补齐未设置的零值色彩槽与默认多语种脚本回退字体
// 入参: t 待补齐的主题模型指针
// 返回: *Theme 补齐后的主题副本
func pptxFillThemeDefaults(t *Theme) *Theme {
	cp := pptxCloneThemePublicPtr(t)
	def := DefaultTheme()
	if cp.Name == "" {
		cp.Name = def.Name
	}
	if cp.Colors.Name == "" {
		cp.Colors.Name = cp.Name
	}
	if cp.Colors.Dark1.A == 0 {
		cp.Colors.Dark1 = def.Colors.Dark1
	}
	if cp.Colors.Light1.A == 0 {
		cp.Colors.Light1 = def.Colors.Light1
	}
	if cp.Colors.Dark2.A == 0 {
		cp.Colors.Dark2 = def.Colors.Dark2
	}
	if cp.Colors.Light2.A == 0 {
		cp.Colors.Light2 = def.Colors.Light2
	}
	if cp.Colors.Accent1.A == 0 {
		cp.Colors.Accent1 = def.Colors.Accent1
	}
	if cp.Colors.Accent2.A == 0 {
		cp.Colors.Accent2 = def.Colors.Accent2
	}
	if cp.Colors.Accent3.A == 0 {
		cp.Colors.Accent3 = def.Colors.Accent3
	}
	if cp.Colors.Accent4.A == 0 {
		cp.Colors.Accent4 = def.Colors.Accent4
	}
	if cp.Colors.Accent5.A == 0 {
		cp.Colors.Accent5 = def.Colors.Accent5
	}
	if cp.Colors.Accent6.A == 0 {
		cp.Colors.Accent6 = def.Colors.Accent6
	}
	if cp.Colors.Hyperlink.A == 0 {
		cp.Colors.Hyperlink = def.Colors.Hyperlink
	}
	if cp.Colors.FollowedHyperlink.A == 0 {
		cp.Colors.FollowedHyperlink = def.Colors.FollowedHyperlink
	}
	if cp.Fonts.Name == "" {
		cp.Fonts.Name = cp.Name
	}
	if cp.Fonts.Major.Latin == "" {
		cp.Fonts.Major.Latin = def.Fonts.Major.Latin
	}
	if cp.Fonts.Minor.Latin == "" {
		cp.Fonts.Minor.Latin = def.Fonts.Minor.Latin
	}
	if cp.Fonts.Major.Scripts == nil {
		cp.Fonts.Major.Scripts = make(map[string]string, len(def.Fonts.Major.Scripts))
	}
	if cp.Fonts.Major.EastAsia != "" && cp.Fonts.Major.Scripts["Hans"] == "" {
		cp.Fonts.Major.Scripts["Hans"] = cp.Fonts.Major.EastAsia
	}
	for k, v := range def.Fonts.Major.Scripts {
		if cp.Fonts.Major.Scripts[k] == "" {
			cp.Fonts.Major.Scripts[k] = v
		}
	}
	if cp.Fonts.Minor.Scripts == nil {
		cp.Fonts.Minor.Scripts = make(map[string]string, len(def.Fonts.Minor.Scripts))
	}
	if cp.Fonts.Minor.EastAsia != "" && cp.Fonts.Minor.Scripts["Hans"] == "" {
		cp.Fonts.Minor.Scripts["Hans"] = cp.Fonts.Minor.EastAsia
	}
	for k, v := range def.Fonts.Minor.Scripts {
		if cp.Fonts.Minor.Scripts[k] == "" {
			cp.Fonts.Minor.Scripts[k] = v
		}
	}
	return cp
}

// pptxMarshalThemeBytes 将共享Theme模型序列化为标准ppt/theme/themeK.xml部件字节
// 入参: theme 共享DrawingML主题模型，nil时输出默认Office主题
// 返回: []byte themeK.xml字节切片
func pptxMarshalThemeBytes(theme *Theme) []byte {
	if theme == nil {
		return []byte(pptxTheme1XML)
	}
	cp := pptxFillThemeDefaults(theme)
	b, err := cp.MarshalXMLBytes()
	if err != nil || len(b) == 0 {
		return []byte(pptxTheme1XML)
	}
	return b
}

// pptxBuildThemeOverrideXML 将版式或幻灯片级主题覆盖模型序列化为标准<a:themeOverride>部件字节
// 入参: theme 主题覆盖模型
// 返回: []byte themeOverrideK.xml字节切片
func pptxBuildThemeOverrideXML(theme *Theme) []byte {
	if theme == nil {
		return nil
	}
	cp := pptxFillThemeDefaults(theme)
	buf := make([]byte, 0, 1024)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><a:themeOverride xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `">`...)
	buf = append(buf, buildThemeColorSchemeXML("a", cp.Colors)...)
	buf = append(buf, buildThemeFontSchemeXML("a", cp.Fonts)...)
	return append(buf, `</a:themeOverride>`...)
}

// pptxAppendBgRefXML 将SlideBackgroundRef序列化为<p:bg><p:bgRef>节点
// 入参: buf 目标XML字节缓冲, ref 背景样式引用配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendBgRefXML(buf []byte, ref *SlideBackgroundRef) []byte {
	if ref == nil {
		return buf
	}
	idx := ref.Index
	if idx <= 0 {
		idx = 1001
	}
	buf = append(buf, `<p:bg><p:bgRef idx="`...)
	buf = strconv.AppendInt(buf, int64(idx), 10)
	buf = append(buf, `">`...)
	if ref.SchemeColor != "" {
		buf = append(buf, `<a:schemeClr val="`...)
		buf = appendXMLEscaped(buf, ref.SchemeColor)
		buf = append(buf, `"/>`...)
	} else if ref.Color != nil {
		buf = pptxAppendColorXML(buf, *ref.Color)
	} else {
		buf = append(buf, `<a:schemeClr val="bg1"/>`...)
	}
	return append(buf, `</p:bgRef></p:bg>`...)
}

// pptxAppendHFXML 将SlideHeadersFooters序列化为<p:hf>页眉页脚显隐节点
// 入参: buf 目标XML字节缓冲, hf 页眉页脚显隐配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendHFXML(buf []byte, hf *SlideHeadersFooters) []byte {
	if hf == nil || (hf.SlideNumber == nil && hf.Footer == nil && hf.DateTime == nil && hf.Header == nil) {
		return buf
	}
	buf = append(buf, `<p:hf`...)
	if hf.SlideNumber != nil {
		if *hf.SlideNumber {
			buf = append(buf, ` sldNum="1"`...)
		} else {
			buf = append(buf, ` sldNum="0"`...)
		}
	}
	if hf.Header != nil {
		if *hf.Header {
			buf = append(buf, ` hdr="1"`...)
		} else {
			buf = append(buf, ` hdr="0"`...)
		}
	}
	if hf.Footer != nil {
		if *hf.Footer {
			buf = append(buf, ` ftr="1"`...)
		} else {
			buf = append(buf, ` ftr="0"`...)
		}
	}
	if hf.DateTime != nil {
		if *hf.DateTime {
			buf = append(buf, ` dt="1"`...)
		} else {
			buf = append(buf, ` dt="0"`...)
		}
	}
	return append(buf, `/>`...)
}

// pptxAppendClrMapXML 将颜色映射表序列化为<p:clrMap>或<a:overrideClrMapping>节点
// 入参: buf 目标XML字节缓冲, tag 节点标签名, clrMap 颜色槽位映射表
// 返回: []byte 追加后的XML字节切片
func pptxAppendClrMapXML(buf []byte, tag string, clrMap map[string]string) []byte {
	buf = append(buf, '<')
	buf = append(buf, tag...)
	for _, k := range pptxClrMapAttrOrder {
		v := ""
		if clrMap != nil {
			v = clrMap[k]
		}
		if v == "" {
			v = pptxDefaultClrMap[k]
		}
		buf = append(buf, ' ')
		buf = append(buf, k...)
		buf = append(buf, `="`...)
		buf = appendXMLEscaped(buf, v)
		buf = append(buf, '"')
	}
	return append(buf, `/>`...)
}

// pptxAppendTextLevelStyleXML 将单个大纲层级样式序列化为<a:defPPr>或<a:lvlKpPr>节点
// 入参: buf 目标XML字节缓冲, tag 层级标签名, ls 层级样式配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendTextLevelStyleXML(buf []byte, tag string, ls *SlideTextLevelStyle) []byte {
	if ls == nil {
		return buf
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	if ls.IndentLeft != 0 {
		buf = append(buf, ` marL="`...)
		buf = strconv.AppendInt(buf, ptToEMU(ls.IndentLeft), 10)
		buf = append(buf, '"')
	}
	if ls.IndentRight != 0 {
		buf = append(buf, ` marR="`...)
		buf = strconv.AppendInt(buf, ptToEMU(ls.IndentRight), 10)
		buf = append(buf, '"')
	}
	if ls.FirstLine != 0 {
		buf = append(buf, ` indent="`...)
		buf = strconv.AppendInt(buf, ptToEMU(ls.FirstLine), 10)
		buf = append(buf, '"')
	}
	if ls.Align != "" {
		buf = append(buf, ` algn="`...)
		buf = append(buf, pptxAlignToDML(ls.Align)...)
		buf = append(buf, '"')
	}
	if ls.FontAlign != "" {
		buf = append(buf, ` fontAlgn="`...)
		buf = appendXMLEscaped(buf, ls.FontAlign)
		buf = append(buf, '"')
	}
	buf = append(buf, `>`...)
	if ls.LineSpacing > 0 {
		buf = append(buf, `<a:lnSpc><a:spcPct val="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(ls.LineSpacing*100000.0)), 10)
		buf = append(buf, `"/></a:lnSpc>`...)
	}
	if ls.SpaceBefore > 0 {
		buf = append(buf, `<a:spcBef><a:spcPts val="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(ls.SpaceBefore*100.0)), 10)
		buf = append(buf, `"/></a:spcBef>`...)
	}
	if ls.SpaceAfter > 0 {
		buf = append(buf, `<a:spcAft><a:spcPts val="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(ls.SpaceAfter*100.0)), 10)
		buf = append(buf, `"/></a:spcAft>`...)
	}
	if ls.BulletColor != nil {
		buf = append(buf, `<a:buClr>`...)
		buf = pptxAppendColorXML(buf, *ls.BulletColor)
		buf = append(buf, `</a:buClr>`...)
	}
	if ls.BulletFont != "" {
		buf = append(buf, `<a:buFont typeface="`...)
		buf = appendXMLEscaped(buf, ls.BulletFont)
		buf = append(buf, `"/>`...)
	}
	if ls.BulletNone {
		buf = append(buf, `<a:buNone/>`...)
	} else if ls.BulletAutoType != "" {
		buf = append(buf, `<a:buAutoNum type="`...)
		buf = appendXMLEscaped(buf, ls.BulletAutoType)
		buf = append(buf, `"/>`...)
	} else if ls.Bullet != "" {
		buf = append(buf, `<a:buChar char="`...)
		buf = appendXMLEscaped(buf, ls.Bullet)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `<a:defRPr`...)
	if ls.FontSize > 0 {
		buf = append(buf, ` sz="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(ls.FontSize*100.0)), 10)
		buf = append(buf, '"')
	}
	if ls.Bold != nil {
		if *ls.Bold {
			buf = append(buf, ` b="1"`...)
		} else {
			buf = append(buf, ` b="0"`...)
		}
	}
	if ls.Italic != nil {
		if *ls.Italic {
			buf = append(buf, ` i="1"`...)
		} else {
			buf = append(buf, ` i="0"`...)
		}
	}
	buf = append(buf, `>`...)
	if ls.SchemeColor != "" {
		buf = append(buf, `<a:solidFill><a:schemeClr val="`...)
		buf = appendXMLEscaped(buf, ls.SchemeColor)
		buf = append(buf, `"/></a:solidFill>`...)
	} else if ls.Color != nil {
		buf = append(buf, `<a:solidFill>`...)
		buf = pptxAppendColorXML(buf, *ls.Color)
		buf = append(buf, `</a:solidFill>`...)
	}
	if ls.FontFamily != "" {
		buf = append(buf, `<a:latin typeface="`...)
		buf = appendXMLEscaped(buf, ls.FontFamily)
		buf = append(buf, `"/>`...)
	}
	if ls.FontEastAsia != "" {
		buf = append(buf, `<a:ea typeface="`...)
		buf = appendXMLEscaped(buf, ls.FontEastAsia)
		buf = append(buf, `"/>`...)
	}
	if ls.FontCS != "" {
		buf = append(buf, `<a:cs typeface="`...)
		buf = appendXMLEscaped(buf, ls.FontCS)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</a:defRPr></`...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// pptxAppendTextStyleXML 将SlideTextStyle序列化为<p:titleStyle>/<p:bodyStyle>/<p:otherStyle>/<p:notesStyle>节点
// 入参: buf 目标XML字节缓冲, tag 样式容器标签名, ts 文本样式链配置, fallback 默认回退XML片段
// 返回: []byte 追加后的XML字节切片
func pptxAppendTextStyleXML(buf []byte, tag string, ts *SlideTextStyle, fallback string) []byte {
	if ts == nil {
		return append(buf, fallback...)
	}
	hasAny := ts.Default != nil
	for _, lv := range ts.Levels {
		if lv != nil {
			hasAny = true
			break
		}
	}
	if !hasAny {
		return append(buf, fallback...)
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, '>')
	if ts.Default != nil {
		buf = pptxAppendTextLevelStyleXML(buf, "a:defPPr", ts.Default)
	}
	for i, lv := range ts.Levels {
		if lv != nil {
			buf = pptxAppendTextLevelStyleXML(buf, "a:lvl"+strconv.Itoa(i+1)+"pPr", lv)
		}
	}
	buf = append(buf, `</`...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// pptxIsP14Transition 判断切换类型是否属于PowerPoint 2010(p14)扩展切换家族
// 入参: typ 幻灯片切换类型名
// 返回: bool 是否属于p14扩展切换
func pptxIsP14Transition(typ string) bool {
	switch typ {
	case "vortex", "glitter", "honeycomb", "prism", "flash", "ferris", "gallery", "conveyor", "pan", "doors", "window", "ripple", "shred", "switch", "flip", "flythrough", "warp", "wheelReverse", "box":
		return true
	default:
		return false
	}
}

// pptxAppendTransitionAttrs 向<p:transition>起始标签写入速度、时长与自动换片属性
// 入参: buf 目标XML字节缓冲, tr 幻灯片切换配置, includeDur 是否写出p14:dur属性
// 返回: []byte 追加后的XML字节切片
func pptxAppendTransitionAttrs(buf []byte, tr *SlideTransition, includeDur bool) []byte {
	if tr.Speed != "" {
		buf = append(buf, ` spd="`...)
		buf = appendXMLEscaped(buf, tr.Speed)
		buf = append(buf, '"')
	}
	if includeDur && tr.DurationMs > 0 {
		buf = append(buf, ` p14:dur="`...)
		buf = strconv.AppendInt(buf, int64(tr.DurationMs), 10)
		buf = append(buf, '"')
	}
	if tr.AdvanceClick != nil {
		if *tr.AdvanceClick {
			buf = append(buf, ` advClick="1"`...)
		} else {
			buf = append(buf, ` advClick="0"`...)
		}
	}
	if tr.AdvanceAfter > 0 {
		buf = append(buf, ` advTm="`...)
		buf = strconv.AppendInt(buf, int64(tr.AdvanceAfter), 10)
		buf = append(buf, '"')
	}
	return buf
}

// pptxAppendTransitionSoundXML 将幻灯片切换音效序列化为<p:sndAc><p:stSnd>节点
// 入参: buf 目标XML字节缓冲, tr 幻灯片切换配置, addSound 注册音频返回关系ID回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendTransitionSoundXML(buf []byte, tr *SlideTransition, addSound func([]byte, string) (string, bool)) []byte {
	if tr == nil || len(tr.SoundData) == 0 || addSound == nil {
		return buf
	}
	rid, ok := addSound(tr.SoundData, tr.SoundFormat)
	if !ok || rid == "" {
		return buf
	}
	name := tr.SoundName
	if name == "" {
		name = "sound.wav"
	}
	buf = append(buf, `<p:sndAc><p:stSnd`...)
	if tr.LoopSound {
		buf = append(buf, ` loop="1"`...)
	}
	buf = append(buf, `><p:snd r:embed="`...)
	buf = appendXMLEscaped(buf, rid)
	buf = append(buf, `" name="`...)
	buf = appendXMLEscaped(buf, name)
	return append(buf, `"/></p:stSnd></p:sndAc>`...)
}

// pptxAppendTransitionXML 将SlideTransition序列化为标准<p:transition>或含p14/p159平滑Morph及切换音效的mc:AlternateContent节点
// 入参: buf 目标XML字节缓冲, tr 幻灯片切换配置, addSound 注册切换音效回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendTransitionXML(buf []byte, tr *SlideTransition, addSound func([]byte, string) (string, bool)) []byte {
	if tr == nil {
		return buf
	}
	if len(tr.RawXML) > 0 && tr.rawSnap != "" && len(tr.SoundData) == 0 && pptxTransitionSignature(tr) == tr.rawSnap {
		return append(buf, tr.RawXML...)
	}
	sndXML := pptxAppendTransitionSoundXML(nil, tr, addSound)
	typ := strings.TrimSpace(tr.Type)
	if strings.EqualFold(typ, "morph") {
		opt := tr.MorphOption
		if opt == "" {
			opt = "byObject"
		}
		buf = append(buf, `<mc:AlternateContent xmlns:mc="`...)
		buf = append(buf, pptxNSMC...)
		buf = append(buf, `"><mc:Choice xmlns:p159="`...)
		buf = append(buf, pptxNSP159...)
		buf = append(buf, `" Requires="p159"><p:transition`...)
		if tr.DurationMs > 0 {
			buf = append(buf, ` xmlns:p14="`...)
			buf = append(buf, pptxNSP14...)
			buf = append(buf, '"')
		}
		buf = pptxAppendTransitionAttrs(buf, tr, true)
		buf = append(buf, `><p159:morph option="`...)
		buf = appendXMLEscaped(buf, opt)
		buf = append(buf, `"/>`...)
		buf = append(buf, sndXML...)
		buf = append(buf, `</p:transition></mc:Choice><mc:Fallback><p:transition`...)
		if tr.DurationMs > 0 {
			buf = append(buf, ` xmlns:p14="`...)
			buf = append(buf, pptxNSP14...)
			buf = append(buf, '"')
		}
		buf = pptxAppendTransitionAttrs(buf, tr, true)
		buf = append(buf, `><p:fade/>`...)
		buf = append(buf, sndXML...)
		return append(buf, `</p:transition></mc:Fallback></mc:AlternateContent>`...)
	}
	if pptxIsP14Transition(typ) {
		buf = append(buf, `<mc:AlternateContent xmlns:mc="`...)
		buf = append(buf, pptxNSMC...)
		buf = append(buf, `"><mc:Choice xmlns:p14="`...)
		buf = append(buf, pptxNSP14...)
		buf = append(buf, `" Requires="p14"><p:transition`...)
		buf = pptxAppendTransitionAttrs(buf, tr, true)
		buf = append(buf, `><p14:`...)
		buf = append(buf, typ...)
		switch typ {
		case "doors", "window":
			if tr.Direction != "" {
				buf = append(buf, ` orient="`...)
				buf = appendXMLEscaped(buf, tr.Direction)
				buf = append(buf, '"')
			}
		case "wheelReverse":
			if tr.WheelSpokes > 0 {
				buf = append(buf, ` spokes="`...)
				buf = strconv.AppendInt(buf, int64(tr.WheelSpokes), 10)
				buf = append(buf, '"')
			}
		default:
			if tr.Direction != "" {
				buf = append(buf, ` dir="`...)
				buf = appendXMLEscaped(buf, tr.Direction)
				buf = append(buf, '"')
			}
		}
		if typ == "shred" && tr.ShredPattern != "" {
			buf = append(buf, ` pattern="`...)
			buf = appendXMLEscaped(buf, tr.ShredPattern)
			buf = append(buf, '"')
		}
		if typ == "prism" && tr.PrismIsContent != nil {
			if *tr.PrismIsContent {
				buf = append(buf, ` isContent="1"`...)
			} else {
				buf = append(buf, ` isContent="0"`...)
			}
		}
		if tr.ThruBlk != nil {
			if *tr.ThruBlk {
				buf = append(buf, ` thruBlk="1"`...)
			} else {
				buf = append(buf, ` thruBlk="0"`...)
			}
		}
		buf = append(buf, `/>`...)
		buf = append(buf, sndXML...)
		buf = append(buf, `</p:transition></mc:Choice><mc:Fallback><p:transition`...)
		buf = pptxAppendTransitionAttrs(buf, tr, false)
		buf = append(buf, `><p:fade/>`...)
		buf = append(buf, sndXML...)
		return append(buf, `</p:transition></mc:Fallback></mc:AlternateContent>`...)
	}
	buf = append(buf, `<p:transition`...)
	if tr.DurationMs > 0 {
		buf = append(buf, ` xmlns:p14="`...)
		buf = append(buf, pptxNSP14...)
		buf = append(buf, '"')
	}
	buf = pptxAppendTransitionAttrs(buf, tr, true)
	if typ == "" && len(sndXML) == 0 {
		return append(buf, `/>`...)
	}
	buf = append(buf, '>')
	if typ != "" {
		buf = append(buf, `<p:`...)
		buf = appendXMLEscaped(buf, typ)
		switch typ {
		case "wheel":
			if tr.WheelSpokes > 0 {
				buf = append(buf, ` spokes="`...)
				buf = strconv.AppendInt(buf, int64(tr.WheelSpokes), 10)
				buf = append(buf, '"')
			}
		case "blinds", "checker", "comb", "randomBar":
			if tr.Direction != "" {
				buf = append(buf, ` orient="`...)
				buf = appendXMLEscaped(buf, tr.Direction)
				buf = append(buf, '"')
			}
		case "split":
			if tr.Direction != "" {
				buf = append(buf, ` orient="`...)
				buf = appendXMLEscaped(buf, tr.Direction)
				buf = append(buf, '"')
			}
			if tr.SplitDir != "" {
				buf = append(buf, ` dir="`...)
				buf = appendXMLEscaped(buf, tr.SplitDir)
				buf = append(buf, '"')
			}
		case "zoom":
			zdir := tr.ZoomDir
			if zdir == "" {
				zdir = tr.Direction
			}
			if zdir != "" {
				buf = append(buf, ` dir="`...)
				buf = appendXMLEscaped(buf, zdir)
				buf = append(buf, '"')
			}
		default:
			if tr.Direction != "" {
				buf = append(buf, ` dir="`...)
				buf = appendXMLEscaped(buf, tr.Direction)
				buf = append(buf, '"')
			}
		}
		if tr.ThruBlk != nil {
			if *tr.ThruBlk {
				buf = append(buf, ` thruBlk="1"`...)
			} else {
				buf = append(buf, ` thruBlk="0"`...)
			}
		}
		buf = append(buf, `/>`...)
	}
	buf = append(buf, sndXML...)
	return append(buf, `</p:transition>`...)
}

// pptxResolveAnimSubtypeAndDir 依据Direction与Subtype/PresetSubtype解析标准PowerPoint presetSubtype位掩码与方向参数名
// 入参: anim 动画配置, filter 滤镜类型, defDir 默认方向
// 返回: int presetSubtype整数码, string 规范滤镜/方向标识
func pptxResolveAnimSubtypeAndDir(anim SlideAnimation, filter, defDir string) (int, string) {
	sub := anim.Subtype
	if sub == 0 {
		sub = anim.PresetSubtype
	}
	dir := strings.ToLower(strings.TrimSpace(anim.Direction))
	if dir != "" {
		switch dir {
		case "bottom", "frombottom", "up":
			if sub == 0 {
				sub = 4
			}
			if filter == "wipe" {
				return sub, "up"
			}
			return sub, "fromBottom"
		case "top", "fromtop", "down":
			if sub == 0 {
				sub = 1
			}
			if filter == "wipe" {
				return sub, "down"
			}
			return sub, "fromTop"
		case "left", "fromleft", "right":
			if dir == "right" {
				if sub == 0 {
					sub = 2
				}
				if filter == "wipe" {
					return sub, "left"
				}
				return sub, "fromRight"
			}
			if sub == 0 {
				sub = 8
			}
			if filter == "wipe" {
				return sub, "right"
			}
			return sub, "fromLeft"
		case "fromright":
			if sub == 0 {
				sub = 2
			}
			if filter == "wipe" {
				return sub, "left"
			}
			return sub, "fromRight"
		case "horizontal", "inhorizontal", "outhorizontal":
			if sub == 0 {
				sub = 10
			}
			if filter == "barn" {
				if strings.HasPrefix(dir, "out") {
					return 26, "outHorizontal"
				}
				return 10, "inHorizontal"
			}
			return sub, "horizontal"
		case "vertical", "invertical", "outvertical":
			if sub == 0 {
				sub = 5
			}
			if filter == "barn" {
				if strings.HasPrefix(dir, "out") {
					return 21, "outVertical"
				}
				return 5, "inVertical"
			}
			return sub, "vertical"
		case "in":
			if sub == 0 {
				sub = 16
			}
			return sub, "in"
		case "out":
			if sub == 0 {
				sub = 32
			}
			return sub, "out"
		case "across":
			if sub == 0 {
				sub = 10
			}
			return sub, "across"
		default:
			return sub, dir
		}
	}
	if sub != 0 {
		switch filter {
		case "wipe":
			switch sub {
			case 1:
				return sub, "down"
			case 2:
				return sub, "left"
			case 8:
				return sub, "right"
			default:
				return sub, "up"
			}
		case "blinds", "randombar":
			if sub == 5 || sub == 10 {
				if sub == 5 {
					return sub, "vertical"
				}
				return sub, "horizontal"
			}
		case "box", "circle", "plus":
			if sub == 32 {
				return sub, "out"
			}
			return sub, "in"
		case "checkerboard":
			if sub == 5 {
				return sub, "down"
			}
			return sub, "across"
		case "barn":
			switch sub {
			case 21:
				return sub, "outVertical"
			case 10:
				return sub, "inHorizontal"
			case 26:
				return sub, "outHorizontal"
			default:
				return sub, "inVertical"
			}
		default:
			switch sub {
			case 1:
				return sub, "fromTop"
			case 2:
				return sub, "fromRight"
			case 8:
				return sub, "fromLeft"
			case 4:
				return sub, "fromBottom"
			}
		}
	}
	return sub, defDir
}

// pptxAppendAnimCTnTimingAttrs 向内层<p:cBhvr><p:cTn>追加经归一化(accel+decel<=1.0)的accel、decel与autoRev等时间曲线属性
// 入参: buf 目标XML字节缓冲, anim 动画配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendAnimCTnTimingAttrs(buf []byte, anim SlideAnimation) []byte {
	acc := clamp01(anim.Accel)
	dec := clamp01(anim.Decel)
	if acc+dec > 1.0 {
		sum := acc + dec
		acc /= sum
		dec /= sum
	}
	accI := int64(math.Round(acc * 100000.0))
	decI := int64(math.Round(dec * 100000.0))
	if accI+decI > 100000 {
		decI = 100000 - accI
	}
	if accI > 0 {
		buf = append(buf, ` accel="`...)
		buf = strconv.AppendInt(buf, accI, 10)
		buf = append(buf, '"')
	}
	if decI > 0 {
		buf = append(buf, ` decel="`...)
		buf = strconv.AppendInt(buf, decI, 10)
		buf = append(buf, '"')
	}
	if anim.AutoReverse {
		buf = append(buf, ` autoRev="1"`...)
	}
	return buf
}

// pptxAppendAnimTargetXML 写出动画目标<p:tgtEl><p:spTgt .../></p:tgtEl>并在按段落/按词/按字构建时附带完整或自定义文本段落范围
// 入参: buf 目标XML字节缓冲, anim 动画配置
// 返回: []byte 追加后的XML字节切片
func pptxAppendAnimTargetXML(buf []byte, anim SlideAnimation) []byte {
	buf = append(buf, `<p:tgtEl><p:spTgt spid="`...)
	buf = strconv.AppendUint(buf, uint64(anim.TargetShapeID), 10)
	bl := strings.ToLower(strings.TrimSpace(anim.BuildLevel))
	if anim.HasParagraphRange || bl == "p" || bl == "byparagraph" || bl == "byword" || bl == "word" || bl == "byletter" || bl == "letter" {
		st := uint32(0)
		ed := uint32(4294967295)
		if anim.HasParagraphRange {
			st = anim.ParagraphStart
			ed = max(anim.ParagraphEnd, st)
		}
		buf = append(buf, `"><p:txEl><p:pRg st="`...)
		buf = strconv.AppendUint(buf, uint64(st), 10)
		buf = append(buf, `" end="`...)
		buf = strconv.AppendUint(buf, uint64(ed), 10)
		buf = append(buf, `"/></p:txEl></p:spTgt></p:tgtEl>`...)
		return buf
	}
	return append(buf, `"/></p:tgtEl>`...)
}

// pptxAppendStructuredAnimParXML 将单个结构化SlideAnimation按预设映射表序列化为真实行为的<p:par>时间轴节点
// 入参: buf 目标XML字节缓冲, anim 结构化动画配置, nextID 唯一时间节点ID计数器指针, addSound 注册动画音效回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendStructuredAnimParXML(buf []byte, anim SlideAnimation, nextID *int, addSound func([]byte, string) (string, bool)) []byte {
	if anim.TargetShapeID == 0 {
		return buf
	}
	pClass := "entr"
	switch strings.ToLower(strings.TrimSpace(anim.EffectClass)) {
	case "emphasis", "emph":
		pClass = "emph"
	case "exit":
		pClass = "exit"
	case "path":
		pClass = "path"
	}
	presetID := anim.PresetID
	if presetID <= 0 {
		switch pClass {
		case "emph":
			if anim.ByX != 0 || anim.ByY != 0 {
				presetID = 6
			} else if anim.Angle != 0 {
				presetID = 8
			} else if anim.TargetColor != nil {
				presetID = 19
			} else {
				presetID = 26
			}
		case "path":
			presetID = 1
		default:
			presetID = 10
		}
	}
	spec, hasSpec := pptxAnimPresets[pClass+":"+strconv.Itoa(presetID)]
	if !hasSpec {
		if pClass == "emph" {
			if anim.ByX != 0 || anim.ByY != 0 {
				spec = pptxAnimPresetSpec{kind: "scale"}
			} else if anim.Angle != 0 {
				spec = pptxAnimPresetSpec{kind: "rot"}
			} else if anim.TargetColor != nil {
				spec = pptxAnimPresetSpec{kind: "color", attr: "fillcolor"}
			} else {
				spec = pptxAnimPresetSpec{kind: "opacity"}
			}
		} else {
			spec = pptxAnimPresetSpec{kind: "filter", filter: "fade"}
		}
	}
	presetSub, dirStr := pptxResolveAnimSubtypeAndDir(anim, spec.filter, spec.defaultDir)
	nodeType := "clickEffect"
	outerDelay := "indefinite"
	switch strings.ToLower(strings.TrimSpace(anim.Trigger)) {
	case "withprev", "witheffect":
		nodeType = "withEffect"
		outerDelay = "0"
	case "afterprev", "aftereffect":
		nodeType = "afterEffect"
		outerDelay = "0"
	}
	dur := anim.DurationMs
	if dur <= 0 {
		dur = 500
	}
	delay := anim.DelayMs
	if delay < 0 {
		delay = 0
	}
	outerID := *nextID
	midID := outerID + 1
	effID := outerID + 2
	*nextID += 3
	buf = append(buf, `<p:par><p:cTn id="`...)
	buf = strconv.AppendInt(buf, int64(outerID), 10)
	buf = append(buf, `" fill="hold"><p:stCondLst><p:cond delay="`...)
	buf = append(buf, outerDelay...)
	buf = append(buf, `"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="`...)
	buf = strconv.AppendInt(buf, int64(midID), 10)
	buf = append(buf, `" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="`...)
	buf = strconv.AppendInt(buf, int64(effID), 10)
	buf = append(buf, `" presetID="`...)
	buf = strconv.AppendInt(buf, int64(presetID), 10)
	buf = append(buf, `" presetClass="`...)
	buf = append(buf, pClass...)
	buf = append(buf, `" presetSubtype="`...)
	buf = strconv.AppendInt(buf, int64(presetSub), 10)
	buf = append(buf, `" fill="hold" nodeType="`...)
	buf = append(buf, nodeType...)
	buf = append(buf, '"')
	if anim.RepeatCount != "" {
		buf = append(buf, ` repeatCount="`...)
		buf = appendXMLEscaped(buf, anim.RepeatCount)
		buf = append(buf, '"')
	}
	buf = append(buf, `><p:stCondLst><p:cond delay="`...)
	buf = strconv.AppendInt(buf, int64(delay), 10)
	buf = append(buf, `"/></p:stCondLst>`...)
	blLower := strings.ToLower(strings.TrimSpace(anim.BuildLevel))
	if blLower == "byword" || blLower == "word" || blLower == "byletter" || blLower == "letter" {
		itType := "wd"
		if blLower == "byletter" || blLower == "letter" {
			itType = "lt"
		}
		pct := anim.IterateDelayPct
		if pct <= 0 {
			pct = 10.0
		}
		buf = append(buf, `<p:iterate type="`...)
		buf = append(buf, itType...)
		buf = append(buf, `"><p:tmPct val="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(pct*1000.0)), 10)
		buf = append(buf, `"/></p:iterate>`...)
	}
	buf = append(buf, `<p:childTnLst>`...)
	appendVisibilitySet := func(vis string, atDelay int) {
		sid := *nextID
		*nextID++
		buf = append(buf, `<p:set><p:cBhvr><p:cTn id="`...)
		buf = strconv.AppendInt(buf, int64(sid), 10)
		buf = append(buf, `" dur="1" fill="hold"><p:stCondLst><p:cond delay="`...)
		buf = strconv.AppendInt(buf, int64(atDelay), 10)
		buf = append(buf, `"/></p:stCondLst></p:cTn>`...)
		buf = pptxAppendAnimTargetXML(buf, anim)
		buf = append(buf, `<p:attrNameLst><p:attrName>style.visibility</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:strVal val="`...)
		buf = append(buf, vis...)
		buf = append(buf, `"/></p:to></p:set>`...)
	}
	appendAnimFormula := func(attrName, fml0, fml1 string) {
		aid := *nextID
		*nextID++
		buf = append(buf, `<p:anim calcmode="lin" valueType="num"><p:cBhvr additive="base"><p:cTn id="`...)
		buf = strconv.AppendInt(buf, int64(aid), 10)
		buf = append(buf, `" dur="`...)
		buf = strconv.AppendInt(buf, int64(dur), 10)
		buf = append(buf, `" fill="hold"`...)
		buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
		buf = append(buf, `/>`...)
		buf = pptxAppendAnimTargetXML(buf, anim)
		buf = append(buf, `<p:attrNameLst><p:attrName>`...)
		buf = append(buf, attrName...)
		buf = append(buf, `</p:attrName></p:attrNameLst></p:cBhvr><p:tavLst><p:tav tm="0"><p:val><p:strVal val="`...)
		buf = append(buf, fml0...)
		buf = append(buf, `"/></p:val></p:tav><p:tav tm="100000"><p:val><p:strVal val="`...)
		buf = append(buf, fml1...)
		buf = append(buf, `"/></p:val></p:tav></p:tavLst></p:anim>`...)
	}
	if pClass == "entr" {
		appendVisibilitySet("visible", 0)
	}
	switch pClass {
	case "path":
		behID := *nextID
		*nextID++
		pathStr := anim.PathData
		if pathStr == "" {
			pathStr = "M 0 0 L 0.25 0 E"
		}
		buf = append(buf, `<p:animMotion origin="layout" path="`...)
		buf = appendXMLEscaped(buf, pathStr)
		buf = append(buf, `" pathEditMode="relative"><p:cBhvr><p:cTn id="`...)
		buf = strconv.AppendInt(buf, int64(behID), 10)
		buf = append(buf, `" dur="`...)
		buf = strconv.AppendInt(buf, int64(dur), 10)
		buf = append(buf, `" fill="hold"`...)
		buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
		buf = append(buf, `/>`...)
		buf = pptxAppendAnimTargetXML(buf, anim)
		buf = append(buf, `</p:cBhvr></p:animMotion>`...)
	default:
		switch spec.kind {
		case "appear":
		case "fly":
			xStart, xEnd := "#ppt_x", "#ppt_x"
			yStart, yEnd := "#ppt_y", "#ppt_y"
			switch dirStr {
			case "fromTop":
				yStart = "0-#ppt_h/2"
			case "fromLeft":
				xStart = "0-#ppt_w/2"
			case "fromRight":
				xStart = "1+#ppt_w/2"
			default:
				yStart = "1+#ppt_h/2"
			}
			if pClass == "exit" {
				xStart, xEnd = xEnd, xStart
				yStart, yEnd = yEnd, yStart
			}
			appendAnimFormula("ppt_x", xStart, xEnd)
			appendAnimFormula("ppt_y", yStart, yEnd)
		case "zoom":
			sid := *nextID
			*nextID++
			fromV, toV := "0", "100000"
			if pClass == "exit" {
				fromV, toV = "100000", "0"
			}
			buf = append(buf, `<p:animScale><p:cBhvr><p:cTn id="`...)
			buf = strconv.AppendInt(buf, int64(sid), 10)
			buf = append(buf, `" dur="`...)
			buf = strconv.AppendInt(buf, int64(dur), 10)
			buf = append(buf, `" fill="hold"`...)
			buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
			buf = append(buf, `/>`...)
			buf = pptxAppendAnimTargetXML(buf, anim)
			buf = append(buf, `</p:cBhvr><p:from x="`+fromV+`" y="`+fromV+`"/><p:to x="`+toV+`" y="`+toV+`"/></p:animScale>`...)
		case "scale":
			sid := *nextID
			*nextID++
			bx := anim.ByX
			by := anim.ByY
			if bx == 0 && by == 0 {
				bx, by = 1.5, 1.5
			} else if bx == 0 {
				bx = 1.0
			} else if by == 0 {
				by = 1.0
			}
			buf = append(buf, `<p:animScale><p:cBhvr><p:cTn id="`...)
			buf = strconv.AppendInt(buf, int64(sid), 10)
			buf = append(buf, `" dur="`...)
			buf = strconv.AppendInt(buf, int64(dur), 10)
			buf = append(buf, `" fill="hold"`...)
			buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
			buf = append(buf, `/>`...)
			buf = pptxAppendAnimTargetXML(buf, anim)
			buf = append(buf, `</p:cBhvr><p:by x="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(bx*100000.0)), 10)
			buf = append(buf, `" y="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(by*100000.0)), 10)
			buf = append(buf, `"/></p:animScale>`...)
		case "rot":
			rid := *nextID
			*nextID++
			ang := anim.Angle
			if ang == 0 {
				ang = 360.0
			}
			buf = append(buf, `<p:animRot by="`...)
			buf = strconv.AppendInt(buf, int64(math.Round(ang*60000.0)), 10)
			buf = append(buf, `"><p:cBhvr><p:cTn id="`...)
			buf = strconv.AppendInt(buf, int64(rid), 10)
			buf = append(buf, `" dur="`...)
			buf = strconv.AppendInt(buf, int64(dur), 10)
			buf = append(buf, `" fill="hold"`...)
			buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
			buf = append(buf, `/>`...)
			buf = pptxAppendAnimTargetXML(buf, anim)
			buf = append(buf, `</p:cBhvr></p:animRot>`...)
		case "color":
			cid := *nextID
			*nextID++
			attr := spec.attr
			if attr == "" {
				attr = "fillcolor"
			}
			clr := rgb8Color(0xED, 0x7D, 0x31)
			if anim.TargetColor != nil {
				clr = *anim.TargetColor
			}
			buf = append(buf, `<p:animClr clrSpc="rgb"><p:cBhvr><p:cTn id="`...)
			buf = strconv.AppendInt(buf, int64(cid), 10)
			buf = append(buf, `" dur="`...)
			buf = strconv.AppendInt(buf, int64(dur), 10)
			buf = append(buf, `" fill="hold"`...)
			buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
			buf = append(buf, `/>`...)
			buf = pptxAppendAnimTargetXML(buf, anim)
			buf = append(buf, `<p:attrNameLst><p:attrName>`+attr+`</p:attrName></p:attrNameLst></p:cBhvr><p:to><a:srgbClr val="`...)
			buf = append(buf, formatHexRGB(clr)...)
			buf = append(buf, `"/></p:to></p:animClr>`...)
		case "opacity":
			appendAnimFormula("style.opacity", "1", "0.5")
		case "pulse":
			sid := *nextID
			*nextID++
			buf = append(buf, `<p:animScale><p:cBhvr><p:cTn id="`...)
			buf = strconv.AppendInt(buf, int64(sid), 10)
			buf = append(buf, `" dur="`...)
			buf = strconv.AppendInt(buf, int64(dur), 10)
			buf = append(buf, `" autoRev="1" fill="hold"/>`...)
			buf = pptxAppendAnimTargetXML(buf, anim)
			buf = append(buf, `</p:cBhvr><p:by x="115000" y="115000"/></p:animScale>`...)
		default:
			behID := *nextID
			*nextID++
			trDir := "in"
			if pClass == "exit" {
				trDir = "out"
			}
			filterAttr := spec.filter
			if filterAttr == "" {
				filterAttr = "fade"
			}
			if dirStr != "" && filterAttr != "fade" && filterAttr != "dissolve" && filterAttr != "wedge" {
				filterAttr = filterAttr + "(" + dirStr + ")"
			}
			buf = append(buf, `<p:animEffect transition="`+trDir+`" filter="`...)
			buf = appendXMLEscaped(buf, filterAttr)
			buf = append(buf, `"><p:cBhvr><p:cTn id="`...)
			buf = strconv.AppendInt(buf, int64(behID), 10)
			buf = append(buf, `" dur="`...)
			buf = strconv.AppendInt(buf, int64(dur), 10)
			buf = append(buf, `" fill="hold"`...)
			buf = pptxAppendAnimCTnTimingAttrs(buf, anim)
			buf = append(buf, `/>`...)
			buf = pptxAppendAnimTargetXML(buf, anim)
			buf = append(buf, `</p:cBhvr></p:animEffect>`...)
		}
	}
	if pClass == "exit" {
		appendVisibilitySet("hidden", dur)
	}
	switch strings.ToLower(strings.TrimSpace(anim.AfterEffect)) {
	case "hide":
		if pClass != "exit" {
			appendVisibilitySet("hidden", dur)
		}
	case "dim":
		dimID := *nextID
		*nextID++
		dc := rgb8Color(0xA6, 0xA6, 0xA6)
		if anim.DimColor != nil {
			dc = *anim.DimColor
		}
		buf = append(buf, `<p:set><p:cBhvr><p:cTn id="`...)
		buf = strconv.AppendInt(buf, int64(dimID), 10)
		buf = append(buf, `" dur="1" fill="hold"><p:stCondLst><p:cond delay="`...)
		buf = strconv.AppendInt(buf, int64(dur), 10)
		buf = append(buf, `"/></p:stCondLst></p:cTn>`...)
		buf = pptxAppendAnimTargetXML(buf, anim)
		buf = append(buf, `<p:attrNameLst><p:attrName>fillcolor</p:attrName></p:attrNameLst></p:cBhvr><p:to><p:clrVal><a:srgbClr val="`...)
		buf = append(buf, formatHexRGB(dc)...)
		buf = append(buf, `"/></p:clrVal></p:to></p:set>`...)
	}
	if len(anim.SoundData) > 0 && addSound != nil {
		if sndRID, ok := addSound(anim.SoundData, path.Ext(anim.SoundName)); ok {
			sndName := anim.SoundName
			if sndName == "" {
				sndName = "sound.wav"
			}
			audID := *nextID
			*nextID++
			buf = append(buf, `<p:audio><p:cMediaNode><p:cTn id="`...)
			buf = strconv.AppendInt(buf, int64(audID), 10)
			buf = append(buf, `"/><p:tgtEl><p:sndTgt r:embed="`...)
			buf = appendXMLEscaped(buf, sndRID)
			buf = append(buf, `" name="`...)
			buf = appendXMLEscaped(buf, sndName)
			buf = append(buf, `"/></p:tgtEl></p:cMediaNode></p:audio>`...)
		}
	}
	return append(buf, `</p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`...)
}

// pptxAppendMediaPlaySeqParXML 将单个音视频媒体播放命令序列化为<p:par>序列节点
// 入参: buf 目标XML字节缓冲, it 媒体时间轴配置, nextID 唯一时间节点ID计数器指针
// 返回: []byte 追加后的XML字节切片
func pptxAppendMediaPlaySeqParXML(buf []byte, it pptxWriteMediaTiming, nextID *int) []byte {
	outerID := *nextID
	midID := outerID + 1
	effID := outerID + 2
	cmdID := outerID + 3
	*nextID += 4
	buf = append(buf, `<p:par><p:cTn id="`...)
	buf = strconv.AppendInt(buf, int64(outerID), 10)
	buf = append(buf, `" fill="hold"><p:stCondLst><p:cond delay="`...)
	if it.autoPlay {
		buf = append(buf, `0`...)
	} else {
		buf = append(buf, `indefinite`...)
	}
	buf = append(buf, `"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="`...)
	buf = strconv.AppendInt(buf, int64(midID), 10)
	buf = append(buf, `" fill="hold"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:par><p:cTn id="`...)
	buf = strconv.AppendInt(buf, int64(effID), 10)
	buf = append(buf, `" presetID="1" presetClass="mediacall" presetSubtype="0" fill="hold" nodeType="`...)
	if it.autoPlay {
		buf = append(buf, `withEffect`...)
	} else {
		buf = append(buf, `clickEffect`...)
	}
	buf = append(buf, `"><p:stCondLst><p:cond delay="0"/></p:stCondLst><p:childTnLst><p:cmd type="call" cmd="playFrom(0.0)"><p:cBhvr><p:cTn id="`...)
	buf = strconv.AppendInt(buf, int64(cmdID), 10)
	buf = append(buf, `" dur="1" fill="hold"/><p:tgtEl><p:spTgt spid="`...)
	buf = strconv.AppendUint(buf, uint64(it.shapeID), 10)
	return append(buf, `"/></p:tgtEl></p:cBhvr></p:cmd></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par></p:childTnLst></p:cTn></p:par>`...)
}

// pptxAppendMediaNodeXML 将单个音视频媒体节点序列化为<p:audio>或<p:video>及其<p:cMediaNode>
// 入参: buf 目标XML字节缓冲, it 媒体时间轴配置, nextID 唯一时间节点ID计数器指针
// 返回: []byte 追加后的XML字节切片
func pptxAppendMediaNodeXML(buf []byte, it pptxWriteMediaTiming, nextID *int) []byte {
	tag := "p:video"
	if it.kind == "audio" {
		tag = "p:audio"
	}
	mediaID := *nextID
	*nextID++
	vol := 80000
	if it.hasVolume {
		vol = int(math.Round(clamp01(it.volume) * 100000.0))
	}
	buf = append(buf, '<')
	buf = append(buf, tag...)
	buf = append(buf, `><p:cMediaNode vol="`...)
	buf = strconv.AppendInt(buf, int64(vol), 10)
	buf = append(buf, '"')
	if it.hideDuringShow {
		buf = append(buf, ` showWhenStopped="0"`...)
	}
	if it.playAcrossSlides {
		buf = append(buf, ` numSld="999"`...)
	}
	buf = append(buf, `><p:cTn id="`...)
	buf = strconv.AppendInt(buf, int64(mediaID), 10)
	buf = append(buf, `" display="0"`...)
	if it.loop {
		buf = append(buf, ` repeatCount="indefinite"`...)
	}
	if it.autoPlay {
		buf = append(buf, ` nodeType="withEffect"`...)
	} else {
		buf = append(buf, ` nodeType="clickEffect"`...)
	}
	buf = append(buf, `><p:stCondLst>`...)
	if it.autoPlay {
		buf = append(buf, `<p:cond delay="0"/>`...)
	} else {
		buf = append(buf, `<p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="`...)
		buf = strconv.AppendUint(buf, uint64(it.shapeID), 10)
		buf = append(buf, `"/></p:tgtEl></p:cond>`...)
	}
	buf = append(buf, `</p:stCondLst>`...)
	if !it.playAcrossSlides {
		buf = append(buf, `<p:endCondLst><p:cond evt="onStopAudio" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:endCondLst>`...)
	}
	buf = append(buf, `</p:cTn><p:tgtEl><p:spTgt spid="`...)
	buf = strconv.AppendUint(buf, uint64(it.shapeID), 10)
	buf = append(buf, `"/></p:tgtEl></p:cMediaNode></`...)
	buf = append(buf, tag...)
	return append(buf, '>')
}

// pptxAppendTimingXML 将结构化对象动画（含主时间轴、交互式触发器序列、音效与p:bldLst）与音视频媒体播放配置合并序列化为标准<p:timing>节点
// 入参: buf 目标XML字节缓冲, anims 结构化对象动画列表, items 媒体时间轴播放配置列表, addSound 注册动画音效回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendTimingXML(buf []byte, anims []SlideAnimation, items []pptxWriteMediaTiming, addSound func([]byte, string) (string, bool)) []byte {
	if len(anims) == 0 && len(items) == 0 {
		return buf
	}
	var mainAnims []SlideAnimation
	var trigOrder []uint32
	trigGroups := make(map[uint32][]SlideAnimation)
	for _, a := range anims {
		if a.TriggerShapeID > 0 {
			if _, ok := trigGroups[a.TriggerShapeID]; !ok {
				trigOrder = append(trigOrder, a.TriggerShapeID)
			}
			trigGroups[a.TriggerShapeID] = append(trigGroups[a.TriggerShapeID], a)
		} else {
			mainAnims = append(mainAnims, a)
		}
	}
	buf = append(buf, `<p:timing xmlns:p14="`...)
	buf = append(buf, pptxNSP14...)
	buf = append(buf, `"><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot"><p:childTnLst>`...)
	nextID := 2
	seqID := nextID
	nextID++
	buf = append(buf, `<p:seq concurrent="1" nextAc="seek"><p:cTn id="`...)
	buf = strconv.AppendInt(buf, int64(seqID), 10)
	buf = append(buf, `" dur="indefinite" nodeType="mainSeq"`...)
	if len(mainAnims) > 0 || len(items) > 0 {
		buf = append(buf, `><p:childTnLst>`...)
		for _, anim := range mainAnims {
			buf = pptxAppendStructuredAnimParXML(buf, anim, &nextID, addSound)
		}
		for _, it := range items {
			buf = pptxAppendMediaPlaySeqParXML(buf, it, &nextID)
		}
		buf = append(buf, `</p:childTnLst></p:cTn>`...)
	} else {
		buf = append(buf, `/>`...)
	}
	buf = append(buf, `<p:prevCondLst><p:cond evt="onPrev" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:prevCondLst><p:nextCondLst><p:cond evt="onNext" delay="0"><p:tgtEl><p:sldTgt/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`...)
	for _, trigID := range trigOrder {
		seqID := nextID
		nextID++
		buf = append(buf, `<p:seq concurrent="1" nextAc="seek"><p:cTn id="`...)
		buf = strconv.AppendInt(buf, int64(seqID), 10)
		buf = append(buf, `" restart="whenNotActive" fill="hold" evtFilter="cancelBubble" nodeType="interactiveSeq"><p:stCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="`...)
		buf = strconv.AppendUint(buf, uint64(trigID), 10)
		buf = append(buf, `"/></p:tgtEl></p:cond></p:stCondLst><p:childTnLst>`...)
		for _, anim := range trigGroups[trigID] {
			buf = pptxAppendStructuredAnimParXML(buf, anim, &nextID, addSound)
		}
		buf = append(buf, `</p:childTnLst></p:cTn><p:nextCondLst><p:cond evt="onClick" delay="0"><p:tgtEl><p:spTgt spid="`...)
		buf = strconv.AppendUint(buf, uint64(trigID), 10)
		buf = append(buf, `"/></p:tgtEl></p:cond></p:nextCondLst></p:seq>`...)
	}
	for _, it := range items {
		buf = pptxAppendMediaNodeXML(buf, it, &nextID)
	}
	buf = append(buf, `</p:childTnLst></p:cTn></p:par></p:tnLst>`...)
	var bldItems []SlideAnimation
	seenBld := make(map[uint32]bool)
	for _, a := range anims {
		if a.TargetShapeID == 0 || seenBld[a.TargetShapeID] {
			continue
		}
		if strings.TrimSpace(a.BuildLevel) != "" {
			seenBld[a.TargetShapeID] = true
			bldItems = append(bldItems, a)
		}
	}
	if len(bldItems) > 0 {
		buf = append(buf, `<p:bldLst>`...)
		for _, a := range bldItems {
			buildAttr := "p"
			switch strings.ToLower(strings.TrimSpace(a.BuildLevel)) {
			case "allatonce":
				buildAttr = "allAtOnce"
			case "cust", "custom":
				buildAttr = "cust"
			case "whole":
				buildAttr = "whole"
			default:
				buildAttr = "p"
			}
			buf = append(buf, `<p:bldP spid="`...)
			buf = strconv.AppendUint(buf, uint64(a.TargetShapeID), 10)
			buf = append(buf, `" grpId="0" build="`...)
			buf = appendXMLEscaped(buf, buildAttr)
			buf = append(buf, `" animBg="1"/>`...)
		}
		buf = append(buf, `</p:bldLst>`...)
	}
	return append(buf, `</p:timing>`...)
}

// pptxRemapTimingRawXML 重映射原始<p:timing>XML片段内引用的音效或外部关系ID以防重写后动画音效断链
// 入参: raw 原始<p:timing>XML字节, rels 关联的原始关系列表, srcPart 源幻灯片部件路径, addRawRel 注册关系回调
// 返回: []byte 关系重映射后的<p:timing>XML字节
func pptxRemapTimingRawXML(raw []byte, rels []opcRel, srcPart string, addRawRel func(string, opcRel, map[string]OPCPart) string) []byte {
	if len(raw) == 0 || len(rels) == 0 || addRawRel == nil {
		return raw
	}
	ridMap := make(map[string]string, len(rels))
	for _, r := range rels {
		if r.ID != "" {
			ridMap[r.ID] = addRawRel(srcPart, r, nil)
		}
	}
	if len(ridMap) == 0 {
		return raw
	}
	return pptxRewriteRawGraphicXML(raw, 0, ridMap)
}

// pptxInjectMediaIntoTimingRawXML 在保留原始<p:timing>对象动画的基础上无损注入新增音视频媒体节点
// 入参: raw 原始<p:timing>XML字节, items 当前幻灯片全部音视频时间轴配置
// 返回: []byte 合并注入后的<p:timing>XML字节, bool 是否成功注入
func pptxInjectMediaIntoTimingRawXML(raw []byte, items []pptxWriteMediaTiming) ([]byte, bool) {
	if len(raw) == 0 || len(items) == 0 {
		return raw, true
	}
	maxID := 2
	existingMedia := make(map[uint32]bool)
	sc := newXMLScanner(raw)
	inMedia := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			if sc.isLocal("cTn") {
				if id, ok := parseIntBytes(attrOrEmpty(sc, "id")); ok && int(id) > maxID {
					maxID = int(id)
				}
			}
			if sc.isLocal("audio") || sc.isLocal("video") {
				if sc.kind == xmlStart {
					inMedia++
				}
			}
			if inMedia > 0 && sc.isLocal("spTgt") {
				if spid := pptxParseShapeID(sc.attrValue("spid")); spid > 0 {
					existingMedia[spid] = true
				}
			}
		case xmlEnd:
			if (sc.isLocal("audio") || sc.isLocal("video")) && inMedia > 0 {
				inMedia--
			}
		}
	}
	var missing []pptxWriteMediaTiming
	for _, it := range items {
		if !existingMedia[it.shapeID] {
			missing = append(missing, it)
		}
	}
	if len(missing) == 0 {
		return raw, true
	}
	mainSeqClose := -1
	tmRootClose := -1
	sc2 := newXMLScanner(raw)
	depth := 0
	tmRootDepth := -1
	mainSeqDepth := -1
	for sc2.next() {
		switch sc2.kind {
		case xmlStart:
			depth++
			if sc2.isLocal("cTn") {
				nt := sc2.attrValue("nodeType")
				if nt == "tmRoot" && tmRootDepth < 0 {
					tmRootDepth = depth
				} else if nt == "mainSeq" && mainSeqDepth < 0 {
					mainSeqDepth = depth
				}
			}
		case xmlEnd:
			if sc2.isLocal("childTnLst") {
				if mainSeqDepth > 0 && depth == mainSeqDepth+1 && mainSeqClose < 0 {
					mainSeqClose = sc2.tagStart
				} else if tmRootDepth > 0 && depth == tmRootDepth+1 {
					tmRootClose = sc2.tagStart
				}
			}
			if depth == mainSeqDepth {
				mainSeqDepth = -1
			}
			if depth == tmRootDepth {
				tmRootDepth = -1
			}
			depth--
		}
	}
	if tmRootClose < 0 {
		return nil, false
	}
	nextID := maxID + 1
	var seqAdd []byte
	for _, it := range missing {
		seqAdd = pptxAppendMediaPlaySeqParXML(seqAdd, it, &nextID)
	}
	var mediaAdd []byte
	for _, it := range missing {
		mediaAdd = pptxAppendMediaNodeXML(mediaAdd, it, &nextID)
	}
	out := make([]byte, 0, len(raw)+len(seqAdd)+len(mediaAdd))
	if mainSeqClose >= 0 && mainSeqClose < tmRootClose {
		out = append(out, raw[:mainSeqClose]...)
		out = append(out, seqAdd...)
		out = append(out, raw[mainSeqClose:tmRootClose]...)
		out = append(out, mediaAdd...)
		out = append(out, raw[tmRootClose:]...)
		return out, true
	}
	out = append(out, raw[:tmRootClose]...)
	out = append(out, mediaAdd...)
	out = append(out, raw[tmRootClose:]...)
	return out, true
}

// pptxBuildMergedTimingXML 合并输出对象动画、保留原始TimingRawXML与音视频媒体播放节点
// 入参: buf 目标XML字节缓冲, slide 幻灯片模型, mediaTimings 音视频媒体播放列表, addRawRel 注册动画关系回调, addSound 注册动画音效回调
// 返回: []byte 追加后的XML字节切片
func pptxBuildMergedTimingXML(buf []byte, slide Slide, mediaTimings []pptxWriteMediaTiming, addRawRel func(string, opcRel, map[string]OPCPart) string, addSound func([]byte, string) (string, bool)) []byte {
	animSig := pptxAnimationsSignature(slide.Animations)
	animsModified := (len(slide.Animations) > 0 && len(slide.TimingRawXML) == 0) || animSig != slide.origAnimSnap
	if animsModified {
		return pptxAppendTimingXML(buf, slide.Animations, mediaTimings, addSound)
	}
	if len(slide.TimingRawXML) > 0 {
		remapped := pptxRemapTimingRawXML(slide.TimingRawXML, slide.timingRels, slide.srcPartPath, addRawRel)
		if len(mediaTimings) > 0 {
			if merged, ok := pptxInjectMediaIntoTimingRawXML(remapped, mediaTimings); ok {
				return append(buf, merged...)
			}
			return pptxAppendTimingXML(buf, slide.Animations, mediaTimings, addSound)
		}
		return append(buf, remapped...)
	}
	if len(slide.Animations) > 0 || len(mediaTimings) > 0 {
		return pptxAppendTimingXML(buf, slide.Animations, mediaTimings, addSound)
	}
	return buf
}

// pptxMediaExtAndCT 依据显式格式或音视频字节魔数返回标准扩展名与MIME内容类型
// 入参: kind 媒体类别(audio或video), format 显式声明格式, data 媒体原始字节
// 返回: string 文件扩展名, string MIME内容类型
func pptxMediaExtAndCT(kind, format string, data []byte) (string, string) {
	f := strings.ToLower(strings.TrimPrefix(strings.TrimSpace(format), "."))
	if f == "" {
		if len(data) >= 12 && string(data[0:4]) == "RIFF" && string(data[8:12]) == "WAVE" {
			f = "wav"
		} else if len(data) >= 12 && string(data[0:4]) == "RIFF" && string(data[8:12]) == "AVI " {
			f = "avi"
		} else if len(data) >= 4 && string(data[0:4]) == "OggS" {
			f = "ogg"
		} else if len(data) >= 4 && string(data[0:4]) == "fLaC" {
			f = "flac"
		} else if len(data) >= 3 && string(data[0:3]) == "ID3" {
			f = "mp3"
		} else if len(data) >= 8 && string(data[4:8]) == "ftyp" {
			if strings.EqualFold(kind, "audio") {
				f = "m4a"
			} else {
				f = "mp4"
			}
		} else if len(data) >= 4 && data[0] == 0x1A && data[1] == 0x45 && data[2] == 0xDF && data[3] == 0xA3 {
			f = "webm"
		} else if strings.EqualFold(kind, "audio") {
			f = "mp3"
		} else {
			f = "mp4"
		}
	}
	switch f {
	case "mp3":
		return "mp3", "audio/mpeg"
	case "wav":
		return "wav", "audio/wav"
	case "m4a":
		return "m4a", "audio/mp4"
	case "aac":
		return "aac", "audio/aac"
	case "ogg", "oga":
		return "ogg", "audio/ogg"
	case "flac":
		return "flac", "audio/flac"
	case "wma":
		return "wma", "audio/x-ms-wma"
	case "mp4", "m4v":
		return "mp4", "video/mp4"
	case "webm":
		return "webm", "video/webm"
	case "mov", "qt":
		return "mov", "video/quicktime"
	case "avi":
		return "avi", "video/x-msvideo"
	case "wmv":
		return "wmv", "video/x-ms-wmv"
	case "mkv":
		return "mkv", "video/x-matroska"
	case "mpeg", "mpg":
		return "mpg", "video/mpeg"
	default:
		if strings.EqualFold(kind, "audio") {
			return f, "audio/" + f
		}
		return f, "video/" + f
	}
}

// pptxAuthorInitials 根据作者名自动推导简短首字母缩写
// 入参: name 批注作者姓名
// 返回: string 作者首字母缩写
func pptxAuthorInitials(name string) string {
	fields := strings.Fields(strings.TrimSpace(name))
	if len(fields) == 0 {
		return "AU"
	}
	var sb strings.Builder
	for _, f := range fields {
		r, _ := utf8.DecodeRuneInString(f)
		if r != utf8.RuneError {
			sb.WriteRune(r)
		}
		if sb.Len() >= 3 {
			break
		}
	}
	if sb.Len() == 0 {
		return "AU"
	}
	return sb.String()
}

// pptxBuildLegacyCommentAuthorsXML 构造ppt/commentAuthors.xml传统批注作者表XML
// 入参: authors 传统批注作者元数据列表
// 返回: []byte commentAuthors.xml字节切片
func pptxBuildLegacyCommentAuthorsXML(authors []pptxCommentAuthorEntry) []byte {
	buf := make([]byte, 0, 256+len(authors)*96)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:cmAuthorLst xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `">`...)
	for i, a := range authors {
		buf = append(buf, `<p:cmAuthor id="`...)
		buf = strconv.AppendInt(buf, int64(a.numID), 10)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, a.name)
		buf = append(buf, `" initials="`...)
		buf = appendXMLEscaped(buf, a.initials)
		buf = append(buf, `" lastIdx="1" clrIdx="`...)
		buf = strconv.AppendInt(buf, int64(i%8), 10)
		buf = append(buf, `"/>`...)
	}
	return append(buf, `</p:cmAuthorLst>`...)
}

// pptxNormalizeCommentDateTime 将批注日期字符串规范化为合法ISO 8601 xsd:dateTime格式
// 入参: raw 原始日期或日期时间字符串
// 返回: string 符合PresentationML Schema的xsd:dateTime字符串
func pptxNormalizeCommentDateTime(raw string) string {
	s := strings.TrimSpace(raw)
	if s == "" {
		return time.Now().UTC().Format("2006-01-02T15:04:05.000")
	}
	validLayouts := []string{
		time.RFC3339Nano,
		time.RFC3339,
		"2006-01-02T15:04:05.999999999",
		"2006-01-02T15:04:05",
		"2006-01-02T15:04:05.999999999Z07:00",
		"2006-01-02T15:04:05Z07:00",
	}
	for _, layout := range validLayouts {
		if _, err := time.Parse(layout, s); err == nil {
			return s
		}
	}
	dateOnlyLayouts := []string{
		"2006-01-02",
		"2006/01/02",
		"2006.01.02",
	}
	for _, layout := range dateOnlyLayouts {
		if t, err := time.Parse(layout, s); err == nil {
			return t.Format("2006-01-02") + "T00:00:00.000"
		}
	}
	localDateTimeLayouts := []string{
		"2006-01-02 15:04:05.999999999",
		"2006-01-02 15:04:05",
		"2006-01-02 15:04",
		"2006/01/02 15:04:05.999999999",
		"2006/01/02 15:04:05",
		"2006/01/02 15:04",
	}
	for _, layout := range localDateTimeLayouts {
		if t, err := time.Parse(layout, s); err == nil {
			return t.Format("2006-01-02T15:04:05.000")
		}
	}
	zonedLayouts := []string{
		"2006-01-02 15:04:05Z07:00",
		"2006-01-02 15:04:05 -0700",
		time.RFC1123Z,
		time.RFC1123,
		time.RFC822Z,
		time.RFC822,
	}
	for _, layout := range zonedLayouts {
		if t, err := time.Parse(layout, s); err == nil {
			return t.UTC().Format("2006-01-02T15:04:05.000")
		}
	}
	return time.Now().UTC().Format("2006-01-02T15:04:05.000")
}

// pptxBuildLegacyCommentsXML 构造单页ppt/comments/commentK.xml传统批注XML
// 入参: ctx PPTX写出状态, comments 传统批注列表
// 返回: []byte 传统批注XML字节切片
func pptxBuildLegacyCommentsXML(ctx *pptxWriteContext, comments []SlideComment) []byte {
	buf := make([]byte, 0, 256+len(comments)*160)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:cmLst xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `">`...)
	for i, c := range comments {
		aid := ctx.pptxRegisterLegacyAuthor(c.Author, c.Initials)
		dt := pptxNormalizeCommentDateTime(c.Date)
		idx := c.ID
		if idx == "" {
			idx = strconv.Itoa(i + 1)
		}
		buf = append(buf, `<p:cm authorId="`...)
		buf = strconv.AppendInt(buf, int64(aid), 10)
		buf = append(buf, `" dt="`...)
		buf = appendXMLEscaped(buf, dt)
		buf = append(buf, `" idx="`...)
		buf = appendXMLEscaped(buf, idx)
		buf = append(buf, `"><p:pos x="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(c.Position.X*8.0)), 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(c.Position.Y*8.0)), 10)
		buf = append(buf, `"/><p:text>`...)
		buf = appendXMLEscaped(buf, c.Text)
		buf = append(buf, `</p:text></p:cm>`...)
	}
	return append(buf, `</p:cmLst>`...)
}

// pptxIsValidGUID 判断字符串是否符合{XXXXXXXX-XXXX-XXXX-XXXX-XXXXXXXXXXXX}十六进制GUID格式
// 入参: s 待校验字符串
// 返回: bool 是否为有效带花括号GUID
func pptxIsValidGUID(s string) bool {
	if len(s) != 38 || s[0] != '{' || s[37] != '}' {
		return false
	}
	for i := 1; i < 37; i++ {
		if i == 9 || i == 14 || i == 19 || i == 24 {
			if s[i] != '-' {
				return false
			}
			continue
		}
		c := s[i]
		if !((c >= '0' && c <= '9') || (c >= 'a' && c <= 'f') || (c >= 'A' && c <= 'F')) {
			return false
		}
	}
	return true
}

// pptxBuildModernAuthorsXML 构造ppt/authors.xml Office 365现代批注作者表XML
// 入参: authors 现代批注作者元数据列表
// 返回: []byte authors.xml字节切片
func pptxBuildModernAuthorsXML(authors []pptxCommentAuthorEntry) []byte {
	buf := make([]byte, 0, 256+len(authors)*128)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p188:authorLst xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p188="`...)
	buf = append(buf, pptxNSP188...)
	buf = append(buf, `">`...)
	for _, a := range authors {
		buf = append(buf, `<p188:author id="`...)
		buf = appendXMLEscaped(buf, a.id)
		buf = append(buf, `" name="`...)
		buf = appendXMLEscaped(buf, a.name)
		buf = append(buf, `" initials="`...)
		buf = appendXMLEscaped(buf, a.initials)
		buf = append(buf, `" userId="`...)
		buf = appendXMLEscaped(buf, a.name)
		buf = append(buf, `" providerId="None"/>`...)
	}
	return append(buf, `</p188:authorLst>`...)
}

// pptxAppendCommentRunPrXML 序列化现代批注单Run的<a:rPr>字符样式节点
// 入参: buf 目标XML字节缓冲, r 文本Run模型
// 返回: []byte 追加后的XML字节切片
func pptxAppendCommentRunPrXML(buf []byte, r SlideRun) []byte {
	buf = append(buf, `<a:rPr`...)
	if r.FontSize > 0 {
		buf = append(buf, ` sz="`...)
		buf = strconv.AppendInt(buf, int64(math.Round(r.FontSize*100.0)), 10)
		buf = append(buf, '"')
	}
	if r.Bold {
		buf = append(buf, ` b="1"`...)
	}
	if r.Italic {
		buf = append(buf, ` i="1"`...)
	}
	if r.Underline {
		buf = append(buf, ` u="sng"`...)
	}
	if r.Strikeout {
		buf = append(buf, ` strike="sngStrike"`...)
	}
	hasInner := !isZeroThemeColor(r.Color) || r.FontFamily != ""
	if hasInner {
		buf = append(buf, '>')
		if !isZeroThemeColor(r.Color) {
			buf = append(buf, `<a:solidFill>`...)
			buf = pptxAppendColorXML(buf, r.Color)
			buf = append(buf, `</a:solidFill>`...)
		}
		if r.FontFamily != "" {
			buf = append(buf, `<a:latin typeface="`...)
			buf = appendXMLEscaped(buf, r.FontFamily)
			buf = append(buf, `"/>`...)
		}
		return append(buf, `</a:rPr>`...)
	}
	return append(buf, `/>`...)
}

// pptxAppendModernCommentRichTxBody 将批注富文本段落、@mention提及或纯文本序列化为p188:txBody节点
// 入参: buf 目标XML字节缓冲, c 批注模型
// 返回: []byte 追加后的XML字节切片
func pptxAppendModernCommentRichTxBody(buf []byte, c SlideComment) []byte {
	buf = append(buf, `<p188:txBody><a:bodyPr/><a:lstStyle/>`...)
	mentionByToken := make(map[string]CommentMention, len(c.Mentions))
	mentionByName := make(map[string]CommentMention, len(c.Mentions))
	for _, m := range c.Mentions {
		if m.Name != "" {
			mentionByToken["@"+m.Name] = m
			mentionByName[strings.ToLower(m.Name)] = m
		}
	}
	emittedMentions := make(map[string]bool, len(c.Mentions))
	appendMissingMentions := func(dst []byte, needLeadingSpace bool) []byte {
		for _, m := range c.Mentions {
			if m.Name == "" || emittedMentions[strings.ToLower(m.Name)] {
				continue
			}
			emittedMentions[strings.ToLower(m.Name)] = true
			if needLeadingSpace {
				dst = append(dst, `<a:r><a:rPr/><a:t xml:space="preserve"> </a:t></a:r>`...)
			}
			needLeadingSpace = true
			fid := m.UserID
			if fid == "" {
				fid = generateOPCItemUUID()
			}
			dst = append(dst, `<a:fld id="`...)
			dst = appendXMLEscaped(dst, fid)
			dst = append(dst, `" type="mention"><a:rPr/><a:t>`...)
			dst = appendXMLEscaped(dst, "@"+m.Name)
			dst = append(dst, `</a:t></a:fld>`...)
		}
		return dst
	}
	useParagraphs := len(c.Paragraphs) > 0
	if useParagraphs && c.Text != "" {
		paraPlain := pptxParagraphsPlainText(c.Paragraphs)
		if c.Text != paraPlain {
			parasEdited := c.origTextSnap != "" && c.Text == c.origTextSnap && pptxCommentParasSignature(c.Paragraphs) != c.origParasSnap
			if !parasEdited {
				useParagraphs = false
			}
		}
	}
	if useParagraphs {
		for pi, p := range c.Paragraphs {
			buf = append(buf, `<a:p>`...)
			for _, r := range p.Runs {
				isMention := strings.EqualFold(r.FieldType, "mention")
				if isMention {
					fid := r.FieldID
					mnName := strings.TrimPrefix(strings.TrimSpace(r.Text), "@")
					if m, ok := mentionByName[strings.ToLower(mnName)]; ok {
						emittedMentions[strings.ToLower(m.Name)] = true
						if m.UserID != "" {
							fid = m.UserID
						}
					}
					if fid == "" {
						fid = generateOPCItemUUID()
					}
					buf = append(buf, `<a:fld id="`...)
					buf = appendXMLEscaped(buf, fid)
					buf = append(buf, `" type="mention">`...)
					buf = pptxAppendCommentRunPrXML(buf, r)
					buf = append(buf, `<a:t>`...)
					buf = appendXMLEscaped(buf, r.Text)
					buf = append(buf, `</a:t></a:fld>`...)
					continue
				}
				if len(mentionByToken) == 0 || r.Text == "" {
					buf = append(buf, `<a:r>`...)
					buf = pptxAppendCommentRunPrXML(buf, r)
					buf = append(buf, `<a:t>`...)
					buf = appendXMLEscaped(buf, r.Text)
					buf = append(buf, `</a:t></a:r>`...)
					continue
				}
				rest := r.Text
				for rest != "" {
					bestIdx := -1
					bestTok := ""
					for tok := range mentionByToken {
						if idx := strings.Index(rest, tok); idx >= 0 && (bestIdx < 0 || idx < bestIdx || (idx == bestIdx && len(tok) > len(bestTok))) {
							bestIdx = idx
							bestTok = tok
						}
					}
					if bestIdx < 0 {
						buf = append(buf, `<a:r>`...)
						buf = pptxAppendCommentRunPrXML(buf, r)
						buf = append(buf, `<a:t>`...)
						buf = appendXMLEscaped(buf, rest)
						buf = append(buf, `</a:t></a:r>`...)
						break
					}
					if bestIdx > 0 {
						buf = append(buf, `<a:r>`...)
						buf = pptxAppendCommentRunPrXML(buf, r)
						buf = append(buf, `<a:t>`...)
						buf = appendXMLEscaped(buf, rest[:bestIdx])
						buf = append(buf, `</a:t></a:r>`...)
					}
					m := mentionByToken[bestTok]
					emittedMentions[strings.ToLower(m.Name)] = true
					fid := m.UserID
					if fid == "" {
						fid = generateOPCItemUUID()
					}
					buf = append(buf, `<a:fld id="`...)
					buf = appendXMLEscaped(buf, fid)
					buf = append(buf, `" type="mention">`...)
					buf = pptxAppendCommentRunPrXML(buf, r)
					buf = append(buf, `<a:t>`...)
					buf = appendXMLEscaped(buf, bestTok)
					buf = append(buf, `</a:t></a:fld>`...)
					rest = rest[bestIdx+len(bestTok):]
				}
			}
			if pi == len(c.Paragraphs)-1 {
				buf = appendMissingMentions(buf, len(p.Runs) > 0)
			}
			buf = append(buf, `<a:endParaRPr/></a:p>`...)
		}
		return append(buf, `</p188:txBody>`...)
	}
	lines := strings.Split(c.Text, "\n")
	for li, line := range lines {
		buf = append(buf, `<a:p>`...)
		if line != "" {
			if len(mentionByToken) == 0 {
				buf = append(buf, `<a:r><a:rPr/><a:t>`...)
				buf = appendXMLEscaped(buf, line)
				buf = append(buf, `</a:t></a:r>`...)
			} else {
				rest := line
				for rest != "" {
					bestIdx := -1
					bestTok := ""
					for tok := range mentionByToken {
						if idx := strings.Index(rest, tok); idx >= 0 && (bestIdx < 0 || idx < bestIdx || (idx == bestIdx && len(tok) > len(bestTok))) {
							bestIdx = idx
							bestTok = tok
						}
					}
					if bestIdx < 0 {
						buf = append(buf, `<a:r><a:rPr/><a:t>`...)
						buf = appendXMLEscaped(buf, rest)
						buf = append(buf, `</a:t></a:r>`...)
						break
					}
					if bestIdx > 0 {
						buf = append(buf, `<a:r><a:rPr/><a:t>`...)
						buf = appendXMLEscaped(buf, rest[:bestIdx])
						buf = append(buf, `</a:t></a:r>`...)
					}
					m := mentionByToken[bestTok]
					emittedMentions[strings.ToLower(m.Name)] = true
					fid := m.UserID
					if fid == "" {
						fid = generateOPCItemUUID()
					}
					buf = append(buf, `<a:fld id="`...)
					buf = appendXMLEscaped(buf, fid)
					buf = append(buf, `" type="mention"><a:rPr/><a:t>`...)
					buf = appendXMLEscaped(buf, bestTok)
					buf = append(buf, `</a:t></a:fld>`...)
					rest = rest[bestIdx+len(bestTok):]
				}
			}
		}
		if li == len(lines)-1 {
			buf = appendMissingMentions(buf, line != "")
		}
		buf = append(buf, `<a:endParaRPr/></a:p>`...)
	}
	return append(buf, `</p188:txBody>`...)
}

// pptxBuildModernCommentsXML 构造符合MS-PPTX规范的单页Office 365现代线程批注(p188:cmLst)XML并绑定真实分配的sldId
// 入参: ctx PPTX写出状态, slideNum 1基幻灯片序号, realSlideID 真实分配的p:sldId/@id（<=0时回退256+slideNum-1）, comments 现代线程批注列表
// 返回: []byte 现代批注XML字节切片
func pptxBuildModernCommentsXML(ctx *pptxWriteContext, slideNum int, realSlideID int64, comments []SlideComment) []byte {
	buf := make([]byte, 0, 512+len(comments)*256)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p188:cmLst xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p188="`...)
	buf = append(buf, pptxNSP188...)
	buf = append(buf, `">`...)
	sldID := realSlideID
	if sldID <= 0 {
		sldID = int64(256 + slideNum - 1)
	}
	cID := 387212800 + slideNum
	for i, c := range comments {
		aid := ctx.pptxRegisterModernAuthor(c.Author, c.Initials, c.AuthorID)
		cid := c.ID
		if !pptxIsValidGUID(cid) {
			cid = fmt.Sprintf("{C000%04X-0000-4000-8000-%012X}", slideNum&0xFFFF, i+1)
		}
		dt := pptxNormalizeCommentDateTime(c.Date)
		status := c.Status
		if status == "" {
			status = "active"
		}
		buf = append(buf, `<p188:cm id="`...)
		buf = appendXMLEscaped(buf, cid)
		buf = append(buf, `" authorId="`...)
		buf = appendXMLEscaped(buf, aid)
		buf = append(buf, `" created="`...)
		buf = appendXMLEscaped(buf, dt)
		buf = append(buf, `" status="`...)
		buf = appendXMLEscaped(buf, status)
		buf = append(buf, `"><pc:sldMkLst xmlns:pc="http://schemas.microsoft.com/office/powerpoint/2013/main/command"><pc:docMk/><pc:sldMk cId="`...)
		buf = strconv.AppendInt(buf, int64(cID), 10)
		buf = append(buf, `" sldId="`...)
		buf = strconv.AppendInt(buf, sldID, 10)
		if c.AnchorShapeID > 0 {
			buf = append(buf, `"/><pc:spMk id="`...)
			buf = strconv.AppendUint(buf, uint64(c.AnchorShapeID), 10)
		}
		buf = append(buf, `"/></pc:sldMkLst><p188:pos x="`...)
		buf = strconv.AppendInt(buf, ptToEMU(c.Position.X), 10)
		buf = append(buf, `" y="`...)
		buf = strconv.AppendInt(buf, ptToEMU(c.Position.Y), 10)
		buf = append(buf, `"/>`...)
		if len(c.Replies) > 0 {
			buf = append(buf, `<p188:replyLst>`...)
			for ri, rep := range c.Replies {
				raid := ctx.pptxRegisterModernAuthor(rep.Author, rep.Initials, rep.AuthorID)
				rcid := rep.ID
				if !pptxIsValidGUID(rcid) {
					rcid = fmt.Sprintf("{E000%04X-%04X-4000-8000-%012X}", slideNum&0xFFFF, (i+1)&0xFFFF, ri+1)
				}
				rdt := dt
				if strings.TrimSpace(rep.Date) != "" {
					rdt = pptxNormalizeCommentDateTime(rep.Date)
				}
				buf = append(buf, `<p188:reply id="`...)
				buf = appendXMLEscaped(buf, rcid)
				buf = append(buf, `" authorId="`...)
				buf = appendXMLEscaped(buf, raid)
				buf = append(buf, `" created="`...)
				buf = appendXMLEscaped(buf, rdt)
				buf = append(buf, `">`...)
				buf = pptxAppendModernCommentRichTxBody(buf, rep)
				buf = append(buf, `</p188:reply>`...)
			}
			buf = append(buf, `</p188:replyLst>`...)
		}
		buf = pptxAppendModernCommentRichTxBody(buf, c)
		buf = append(buf, `</p188:cm>`...)
	}
	return append(buf, `</p188:cmLst>`...)
}

// pptxIsRawEOT 判断字节流是否已为W3C EOT内嵌字体容器（魔数0x504C且为合法版本号）
// 入参: data 字体原始字节
// 返回: bool 是否已为EOT容器
func pptxIsRawEOT(data []byte) bool {
	if len(data) < 82 {
		return false
	}
	magic := binary.LittleEndian.Uint16(data[34:36])
	ver := binary.LittleEndian.Uint32(data[8:12])
	return magic == eotMagicNumber && (ver == eotVersion1 || ver == eotVersion201 || ver == eotVersion202)
}

// pptxWrapEOT 自动检测明文TTF/OTF字体并按W3C EOT v2.2规范封装容器头、UTF-16LE族名与XOR 0x50脱敏载荷（已是EOT时原样返回）
// 入参: fontData 原始字体字节, family 字体族名称
// 返回: []byte 标准EOT v2.2容器字节切片
func pptxWrapEOT(fontData []byte, family string) []byte {
	if len(fontData) == 0 || pptxIsRawEOT(fontData) || !isSFNTHeader(fontData) {
		return fontData
	}
	if eot, err := basefont.EncodeEOTWithOptions(fontData, family, true); err == nil && len(eot) > 0 {
		return eot
	}
	return fontData
}

// pptxCollectSingleElementRunes 递归收集单个幻灯片元素树（含项目符号、表格、图表与SmartArt）中的全部用字集合
// 入参: el 幻灯片元素指针, used 已用字符集合
func pptxCollectSingleElementRunes(el *SlideElement, used map[rune]bool) {
	if el == nil {
		return
	}
	for pi := range el.Paragraphs {
		for _, ch := range el.Paragraphs[pi].Bullet {
			used[ch] = true
		}
		for ri := range el.Paragraphs[pi].Runs {
			for _, ch := range el.Paragraphs[pi].Runs[ri].Text {
				used[ch] = true
			}
		}
	}
	if el.Table != nil {
		for ri := range el.Table.Rows {
			for ci := range el.Table.Rows[ri] {
				for pi := range el.Table.Rows[ri][ci].Paragraphs {
					for _, ch := range el.Table.Rows[ri][ci].Paragraphs[pi].Bullet {
						used[ch] = true
					}
					for rj := range el.Table.Rows[ri][ci].Paragraphs[pi].Runs {
						for _, ch := range el.Table.Rows[ri][ci].Paragraphs[pi].Runs[rj].Text {
							used[ch] = true
						}
					}
				}
			}
		}
	}
	if el.Chart != nil {
		ooxmlCollectChartRunes(el.Chart, used)
	}
	if el.SmartArt != nil {
		ooxmlCollectSmartArtRunes(el.SmartArt, used)
	}
	for i := range el.Children {
		pptxCollectSingleElementRunes(&el.Children[i], used)
	}
}

// pptxCollectPresentationRunes 收集演示文稿全部幻灯片（含备注、批注、图表、SmartArt与项目符号）、母版与版式中的文本用字集合
// 入参: slides 幻灯片指针列表, masters 母版指针列表
// 返回: map[rune]bool 用字集合
func pptxCollectPresentationRunes(slides []*Slide, masters []*SlideMaster) map[rune]bool {
	used := make(map[rune]bool, 128)
	var collectComments func(list []SlideComment)
	collectComments = func(list []SlideComment) {
		for i := range list {
			for _, ch := range list[i].Text {
				used[ch] = true
			}
			for _, ch := range list[i].Author {
				used[ch] = true
			}
			for pi := range list[i].Paragraphs {
				for _, ch := range list[i].Paragraphs[pi].Bullet {
					used[ch] = true
				}
				for ri := range list[i].Paragraphs[pi].Runs {
					for _, ch := range list[i].Paragraphs[pi].Runs[ri].Text {
						used[ch] = true
					}
				}
			}
			for mi := range list[i].Mentions {
				used['@'] = true
				for _, ch := range list[i].Mentions[mi].Name {
					used[ch] = true
				}
			}
			if len(list[i].Replies) > 0 {
				collectComments(list[i].Replies)
			}
		}
	}
	for _, sl := range slides {
		if sl == nil {
			continue
		}
		for _, el := range sl.Elements {
			pptxCollectSingleElementRunes(el, used)
		}
		for _, ch := range sl.Notes {
			used[ch] = true
		}
		for pi := range sl.NotesParagraphs {
			for _, ch := range sl.NotesParagraphs[pi].Bullet {
				used[ch] = true
			}
			for ri := range sl.NotesParagraphs[pi].Runs {
				for _, ch := range sl.NotesParagraphs[pi].Runs[ri].Text {
					used[ch] = true
				}
			}
		}
		for _, nel := range sl.NotesElements {
			pptxCollectSingleElementRunes(nel, used)
		}
		collectComments(sl.Comments)
	}
	for _, m := range masters {
		if m == nil {
			continue
		}
		for i := range m.Elements {
			pptxCollectSingleElementRunes(&m.Elements[i], used)
		}
		for _, lay := range m.Layouts {
			if lay == nil {
				continue
			}
			for i := range lay.Elements {
				pptxCollectSingleElementRunes(&lay.Elements[i], used)
			}
		}
	}
	return used
}

// pptxWriteEmbeddedFonts 将Presentation.EmbeddedFonts按需子集裁剪、封装为EOT v2.2容器并按SHA-256去重写入ppt/fonts/，返回<p:embeddedFontLst>节点字节
// 入参: ctx PPTX写出状态, presPart 演示文稿主部件路径, fonts 内嵌字体列表, usedRunes 用字集合, allocPresRID 分配主部件关系ID的回调
// 返回: []byte 内嵌字体列表XML字节切片, error 部件写出错误
func pptxWriteEmbeddedFonts(ctx *pptxWriteContext, presPart string, fonts []PresentationEmbeddedFont, usedRunes map[rune]bool, allocPresRID func() string) ([]byte, error) {
	if len(fonts) == 0 || ctx == nil || ctx.sink == nil {
		return nil, nil
	}
	type fontEntry struct {
		family string
		styles [4]string
	}
	styleIdx := func(st string) int {
		switch strings.ToLower(strings.TrimSpace(st)) {
		case "bold":
			return 1
		case "italic":
			return 2
		case "bolditalic", "bold_italic", "bold-italic":
			return 3
		default:
			return 0
		}
	}
	styleTags := [4]string{"p:regular", "p:bold", "p:italic", "p:boldItalic"}
	order := make([]string, 0, len(fonts))
	entries := make(map[string]*fontEntry, len(fonts))
	presFontRIDs := make(map[string]string)
	for _, f := range fonts {
		if f.Family == "" || len(f.Data) == 0 {
			continue
		}
		ent, ok := entries[f.Family]
		if !ok {
			ent = &fontEntry{family: f.Family}
			entries[f.Family] = ent
			order = append(order, f.Family)
		}
		rawFont := f.Data
		if f.Subset && len(usedRunes) > 0 && isSFNTHeader(rawFont) {
			if sub, serr := basefont.SubsetSFNTFace(rawFont, 0, usedRunes); serr == nil && len(sub) > 0 {
				rawFont = sub
			}
		}
		payload := pptxWrapEOT(rawFont, f.Family)
		sum := sha256.Sum256(payload)
		relTarget, exists := ctx.fontMap[sum]
		if !exists {
			ctx.fontSeq++
			fileName := fmt.Sprintf("font%d.fntdata", ctx.fontSeq)
			partName := "ppt/fonts/" + fileName
			ctx.sink.setDefaultContentType("fntdata", pptxCTFontData)
			if err := ctx.sink.addPart(partName, pptxCTFontData, payload); err != nil {
				ctx.err = err
				return nil, err
			}
			relTarget = "fonts/" + fileName
			ctx.fontMap[sum] = relTarget
		}
		rid, hasRID := presFontRIDs[relTarget]
		if !hasRID {
			rid = allocPresRID()
			ctx.sink.addPartRel(presPart, rid, pptxRelTypeFont, relTarget, "")
			presFontRIDs[relTarget] = rid
		}
		ent.styles[styleIdx(f.Style)] = rid
	}
	if len(order) == 0 {
		return nil, nil
	}
	buf := make([]byte, 0, 128+len(order)*128)
	buf = append(buf, `<p:embeddedFontLst>`...)
	for _, fam := range order {
		ent := entries[fam]
		buf = append(buf, `<p:embeddedFont><p:font typeface="`...)
		buf = appendXMLEscaped(buf, ent.family)
		buf = append(buf, `"/>`...)
		for i, rid := range ent.styles {
			if rid == "" {
				continue
			}
			buf = append(buf, '<')
			buf = append(buf, styleTags[i]...)
			buf = append(buf, ` r:id="`...)
			buf = appendXMLEscaped(buf, rid)
			buf = append(buf, `"/>`...)
		}
		buf = append(buf, `</p:embeddedFont>`...)
	}
	return append(buf, `</p:embeddedFontLst>`...), nil
}

// pptxAppendPartElementsXML 使用统一关系回调与稳定ShapeID分配器将母版、版式或备注/讲义母版的装饰元素与占位符写入<p:spTree>
// 入参: buf 目标XML字节缓冲, partPath 目标OPC部件路径, phs 占位符元素切片, elems 非占位符装饰元素切片, ctx PPTX写出状态, nextRID 局部关系编号计数器指针, addMedia 注册图片回调
// 返回: []byte 追加后的XML字节切片
func pptxAppendPartElementsXML(buf []byte, partPath string, phs []*SlideElement, elems []SlideElement, ctx *pptxWriteContext, nextRID *int, addMedia func([]byte, string) (string, bool)) []byte {
	idAlloc := newPPTXShapeIDAllocator(phs, elems)
	linkRels := make(map[string]string)
	soundRels := make(map[string]string)
	avRels := make(map[string][2]string)
	rawRelMap := make(map[string]string)
	allocRID := func() string {
		rid := "rId" + strconv.Itoa(*nextRID)
		*nextRID++
		return rid
	}
	addLink := func(uri string) string {
		if ctx == nil || ctx.sink == nil || uri == "" {
			return ""
		}
		if rid, ok := linkRels[uri]; ok {
			return rid
		}
		rid := allocRID()
		linkRels[uri] = rid
		lowURI := strings.ToLower(cleanOPCPartPath(uri))
		if strings.HasPrefix(lowURI, "ppt/slides/") && strings.HasSuffix(lowURI, ".xml") {
			relTarget := pptxResolveRelativeTarget(partPath, "/"+cleanOPCPartPath(uri), "", partPath)
			ctx.sink.addPartRel(partPath, rid, pptxRelTypeSlide, relTarget, "")
		} else {
			ctx.sink.addPartRel(partPath, rid, relTypeHyperlink, uri, "External")
		}
		return rid
	}
	addSound := func(data []byte, format string) (string, bool) {
		if ctx == nil || ctx.sink == nil || len(data) == 0 {
			return "", false
		}
		target, ok := ctx.pptxAllocAVMedia("audio", data, format)
		if !ok {
			return "", false
		}
		if rid, exists := soundRels[target]; exists {
			return rid, true
		}
		rid := allocRID()
		soundRels[target] = rid
		ctx.sink.addPartRel(partPath, rid, pptxRelTypeAudio, target, "")
		return rid, true
	}
	addChart := func(chart *Chart) (string, string, bool, bool) {
		if ctx == nil || ctx.sink == nil {
			return "", "", false, false
		}
		target, relType, isEx, ok := ctx.pptxAllocChart(chart)
		if !ok {
			return "", "", false, false
		}
		rid := allocRID()
		ctx.sink.addPartRel(partPath, rid, relType, target, "")
		fbRID := ""
		if isEx {
			if fbChart := chartBuildExFallbackChart(chart); fbChart != nil {
				if fbTarget, fbRelType, _, fbOK := ctx.pptxAllocChart(fbChart); fbOK {
					fbRID = allocRID()
					ctx.sink.addPartRel(partPath, fbRID, fbRelType, fbTarget, "")
				}
			}
		}
		return rid, fbRID, isEx, true
	}
	addAVMedia := func(m *SlideMedia) (string, string, bool) {
		if ctx == nil || ctx.sink == nil || m == nil || len(m.Data) == 0 {
			return "", "", false
		}
		kind := strings.ToLower(strings.TrimSpace(m.Kind))
		if kind != "audio" {
			kind = "video"
		}
		target, ok := ctx.pptxAllocAVMedia(kind, m.Data, m.Format)
		if !ok {
			return "", "", false
		}
		cacheKey := kind + "|" + target
		if pair, exists := avRels[cacheKey]; exists {
			return pair[0], pair[1], true
		}
		linkRID := allocRID()
		embedRID := allocRID()
		relType := pptxRelTypeVideo
		if kind == "audio" {
			relType = pptxRelTypeAudio
		}
		ctx.sink.addPartRel(partPath, linkRID, relType, target, "")
		ctx.sink.addPartRel(partPath, embedRID, pptxRelTypeMedia, target, "")
		avRels[cacheKey] = [2]string{linkRID, embedRID}
		return linkRID, embedRID, true
	}
	addRawRel := func(srcPart string, rel opcRel, rawParts map[string]OPCPart) string {
		if ctx == nil || ctx.sink == nil {
			return rel.ID
		}
		if srcPart == "" {
			srcPart = partPath
		}
		var relTarget string
		if len(rawParts) > 0 && !strings.EqualFold(rel.TargetMode, "External") {
			absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
			if partData, ok := pptxLookupRawPart(rawParts, absOrig, rel.ID); ok && len(partData.Data) > 0 {
				origKey := absOrig
				if origKey == "" {
					origKey = cleanOPCPartPath(partData.Path)
				}
				if written, wok := ctx.pptxAllocRawPart(origKey, partData.ContentType, partData.Data); wok {
					relTarget = pptxResolveRelativeTarget(partPath, "/"+written, "", partPath)
				}
			}
		}
		if relTarget == "" {
			relTarget = pptxResolveRelativeTarget(srcPart, rel.Target, rel.TargetMode, partPath)
		}
		key := rel.Type + "|" + relTarget + "|" + rel.TargetMode
		if existing, ok := rawRelMap[key]; ok {
			return existing
		}
		rid := allocRID()
		rawRelMap[key] = rid
		ctx.sink.addPartRel(partPath, rid, rel.Type, relTarget, rel.TargetMode)
		return rid
	}
	addSlideRel := func(relType, target string) string {
		if ctx == nil || ctx.sink == nil {
			return ""
		}
		rid := allocRID()
		ctx.sink.addPartRel(partPath, rid, relType, target, "")
		return rid
	}
	for _, el := range elems {
		buf = pptxAppendElementXML(buf, el, ctx, idAlloc, addLink, addSound, addMedia, addChart, addAVMedia, addRawRel, addSlideRel, nil)
	}
	for _, ph := range phs {
		if ph == nil {
			continue
		}
		buf = pptxAppendElementXML(buf, *ph, ctx, idAlloc, addLink, addSound, addMedia, addChart, addAVMedia, addRawRel, addSlideRel, nil)
	}
	return buf
}

// pptxBuildCustomSlideMasterXML 按SlideMaster完整模型构造ppt/slideMasters/slideMasterM.xml（含背景、装饰元素、占位符、颜色映射、页眉页脚与文本样式链）
// 入参: m 幻灯片母版模型, masterPart 目标母版OPC部件路径, ctx PPTX写出状态, nextRID 母版关系编号计数器指针, layoutRIDs 关联版式关系ID列表, layoutIDBase 起始版式ID基数, pageBounds 幻灯片页面包围盒(pt), addMasterMedia 注册母版图片回调
// 返回: []byte slideMasterM.xml字节切片
func pptxBuildCustomSlideMasterXML(m *SlideMaster, masterPart string, ctx *pptxWriteContext, nextRID *int, layoutRIDs []string, layoutIDBase int64, pageBounds gfxgo.Rect, addMasterMedia func([]byte, string) (string, bool)) []byte {
	if layoutIDBase < 2147483649 {
		layoutIDBase = 2147483649
	}
	buf := make([]byte, 0, len(pptxSlideMaster1XML)+512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldMaster xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `"><p:cSld`...)
	if m != nil && m.Name != "" {
		buf = append(buf, ` name="`...)
		buf = appendXMLEscaped(buf, m.Name)
		buf = append(buf, '"')
	}
	buf = append(buf, '>')
	if m != nil && m.Background != nil && m.Background.Kind != ScenePaintNone {
		buf = append(buf, `<p:bg><p:bgPr>`...)
		buf = pptxAppendPaintXMLWithMedia(buf, m.Background, pageBounds, addMasterMedia)
		buf = append(buf, `<a:effectLst/></p:bgPr></p:bg>`...)
	} else if m != nil && m.BackgroundRef != nil {
		buf = pptxAppendBgRefXML(buf, m.BackgroundRef)
	} else {
		buf = append(buf, `<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>`...)
	}
	buf = append(buf, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`...)
	if m != nil && (len(m.Placeholders) > 0 || len(m.Elements) > 0) {
		buf = pptxAppendPartElementsXML(buf, masterPart, m.Placeholders, m.Elements, ctx, nextRID, addMasterMedia)
	}
	buf = append(buf, `</p:spTree></p:cSld>`...)
	if m != nil && len(m.ColorMap) > 0 {
		buf = pptxAppendClrMapXML(buf, "p:clrMap", m.ColorMap)
	} else {
		buf = pptxAppendClrMapXML(buf, "p:clrMap", pptxDefaultClrMap)
	}
	buf = append(buf, `<p:sldLayoutIdLst>`...)
	for i, lrid := range layoutRIDs {
		buf = append(buf, `<p:sldLayoutId id="`...)
		buf = strconv.AppendInt(buf, layoutIDBase+int64(i), 10)
		buf = append(buf, `" r:id="`...)
		buf = appendXMLEscaped(buf, lrid)
		buf = append(buf, `"/>`...)
	}
	buf = append(buf, `</p:sldLayoutIdLst>`...)
	if m != nil {
		buf = pptxAppendHFXML(buf, m.HeadersFooters)
	}
	buf = append(buf, `<p:txStyles>`...)
	if m != nil {
		buf = pptxAppendTextStyleXML(buf, "p:titleStyle", m.TitleStyle, pptxMasterTitleStyleXML)
		buf = pptxAppendTextStyleXML(buf, "p:bodyStyle", m.BodyStyle, pptxMasterBodyStyleXML)
		buf = pptxAppendTextStyleXML(buf, "p:otherStyle", m.OtherStyle, pptxMasterOtherStyleXML)
	} else {
		buf = append(buf, pptxMasterTitleStyleXML...)
		buf = append(buf, pptxMasterBodyStyleXML...)
		buf = append(buf, pptxMasterOtherStyleXML...)
	}
	return append(buf, `</p:txStyles></p:sldMaster>`...)
}

// pptxBuildCustomSlideLayoutXML 按SlideLayout完整模型构造ppt/slideLayouts/slideLayoutL.xml（不无条件切断颜色映射继承链）
// 入参: ly 幻灯片版式模型, layoutPart 目标版式OPC部件路径, ctx PPTX写出状态, nextRID 版式关系编号计数器指针, pageBounds 幻灯片页面包围盒(pt), addLayoutMedia 注册版式图片回调
// 返回: []byte slideLayoutL.xml字节切片
func pptxBuildCustomSlideLayoutXML(ly *SlideLayout, layoutPart string, ctx *pptxWriteContext, nextRID *int, pageBounds gfxgo.Rect, addLayoutMedia func([]byte, string) (string, bool)) []byte {
	if ly == nil {
		return []byte(pptxSlideLayout1XML)
	}
	lType := ly.Type
	if lType == "" {
		lType = "blank"
	}
	lName := ly.Name
	if lName == "" {
		lName = "Blank"
	}
	buf := make([]byte, 0, len(pptxSlideLayout1XML)+512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sldLayout xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `" type="`...)
	buf = appendXMLEscaped(buf, lType)
	buf = append(buf, `" preserve="1"`...)
	if ly.ShowMasterShapes != nil {
		if *ly.ShowMasterShapes {
			buf = append(buf, ` showMasterSp="1"`...)
		} else {
			buf = append(buf, ` showMasterSp="0"`...)
		}
	}
	buf = append(buf, `><p:cSld name="`...)
	buf = appendXMLEscaped(buf, lName)
	buf = append(buf, `">`...)
	if ly.Background != nil && ly.Background.Kind != ScenePaintNone {
		buf = append(buf, `<p:bg><p:bgPr>`...)
		buf = pptxAppendPaintXMLWithMedia(buf, ly.Background, pageBounds, addLayoutMedia)
		buf = append(buf, `<a:effectLst/></p:bgPr></p:bg>`...)
	} else if ly.BackgroundRef != nil {
		buf = pptxAppendBgRefXML(buf, ly.BackgroundRef)
	}
	buf = append(buf, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`...)
	if len(ly.Placeholders) > 0 || len(ly.Elements) > 0 {
		buf = pptxAppendPartElementsXML(buf, layoutPart, ly.Placeholders, ly.Elements, ctx, nextRID, addLayoutMedia)
	}
	buf = append(buf, `</p:spTree></p:cSld>`...)
	if len(ly.ColorMapOverride) > 0 {
		buf = append(buf, `<p:clrMapOvr>`...)
		buf = pptxAppendClrMapXML(buf, "a:overrideClrMapping", ly.ColorMapOverride)
		buf = append(buf, `</p:clrMapOvr>`...)
	}
	buf = pptxAppendHFXML(buf, ly.HeadersFooters)
	return append(buf, `</p:sldLayout>`...)
}

// pptxBuildNotesMasterXML 按NotesMaster模型构造ppt/notesMasters/notesMaster1.xml字节切片
// 入参: nm 备注母版模型, partPath 目标部件路径, ctx PPTX写出状态, nextRID 局部关系计数器指针, notesBounds 备注页包围盒(pt), addMedia 注册图片回调
// 返回: []byte notesMaster1.xml字节切片
func pptxBuildNotesMasterXML(nm *NotesMaster, partPath string, ctx *pptxWriteContext, nextRID *int, notesBounds gfxgo.Rect, addMedia func([]byte, string) (string, bool)) []byte {
	buf := make([]byte, 0, 1024)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notesMaster xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `"><p:cSld>`...)
	if nm != nil && nm.Background != nil && nm.Background.Kind != ScenePaintNone {
		buf = append(buf, `<p:bg><p:bgPr>`...)
		buf = pptxAppendPaintXMLWithMedia(buf, nm.Background, notesBounds, addMedia)
		buf = append(buf, `<a:effectLst/></p:bgPr></p:bg>`...)
	} else if nm != nil && nm.BackgroundRef != nil {
		buf = pptxAppendBgRefXML(buf, nm.BackgroundRef)
	} else {
		buf = append(buf, `<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>`...)
	}
	buf = append(buf, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`...)
	if nm != nil && (len(nm.Placeholders) > 0 || len(nm.Elements) > 0) {
		buf = pptxAppendPartElementsXML(buf, partPath, nm.Placeholders, nm.Elements, ctx, nextRID, addMedia)
	} else {
		buf = append(buf, `<p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="1143000"/><a:ext cx="5486400" cy="3086100"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr><a:xfrm><a:off x="685800" y="4457700"/><a:ext cx="5486400" cy="4114800"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr/></a:p></p:txBody></p:sp>`...)
	}
	buf = append(buf, `</p:spTree></p:cSld>`...)
	if nm != nil && len(nm.ColorMap) > 0 {
		buf = pptxAppendClrMapXML(buf, "p:clrMap", nm.ColorMap)
	} else {
		buf = pptxAppendClrMapXML(buf, "p:clrMap", pptxDefaultClrMap)
	}
	if nm != nil {
		buf = pptxAppendHFXML(buf, nm.HeadersFooters)
		if nm.NotesStyle != nil {
			buf = pptxAppendTextStyleXML(buf, "p:notesStyle", nm.NotesStyle, "")
		}
	}
	return append(buf, `</p:notesMaster>`...)
}

// pptxBuildHandoutMasterXML 按HandoutMaster模型构造ppt/handoutMasters/handoutMaster1.xml字节切片
// 入参: hm 讲义母版模型, partPath 目标部件路径, ctx PPTX写出状态, nextRID 局部关系计数器指针, notesBounds 讲义页包围盒(pt), addMedia 注册图片回调
// 返回: []byte handoutMaster1.xml字节切片
func pptxBuildHandoutMasterXML(hm *HandoutMaster, partPath string, ctx *pptxWriteContext, nextRID *int, notesBounds gfxgo.Rect, addMedia func([]byte, string) (string, bool)) []byte {
	buf := make([]byte, 0, 1024)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:handoutMaster xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `"><p:cSld>`...)
	if hm != nil && hm.Background != nil && hm.Background.Kind != ScenePaintNone {
		buf = append(buf, `<p:bg><p:bgPr>`...)
		buf = pptxAppendPaintXMLWithMedia(buf, hm.Background, notesBounds, addMedia)
		buf = append(buf, `<a:effectLst/></p:bgPr></p:bg>`...)
	} else if hm != nil && hm.BackgroundRef != nil {
		buf = pptxAppendBgRefXML(buf, hm.BackgroundRef)
	} else {
		buf = append(buf, `<p:bg><p:bgRef idx="1001"><a:schemeClr val="bg1"/></p:bgRef></p:bg>`...)
	}
	buf = append(buf, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`...)
	if hm != nil && (len(hm.Placeholders) > 0 || len(hm.Elements) > 0) {
		buf = pptxAppendPartElementsXML(buf, partPath, hm.Placeholders, hm.Elements, ctx, nextRID, addMedia)
	}
	buf = append(buf, `</p:spTree></p:cSld>`...)
	if hm != nil && len(hm.ColorMap) > 0 {
		buf = pptxAppendClrMapXML(buf, "p:clrMap", hm.ColorMap)
	} else {
		buf = pptxAppendClrMapXML(buf, "p:clrMap", pptxDefaultClrMap)
	}
	if hm != nil {
		buf = pptxAppendHFXML(buf, hm.HeadersFooters)
	}
	return append(buf, `</p:handoutMaster>`...)
}

// pptxBuildPresPropsXML 按PresentationProperties模型构造ppt/presProps.xml字节切片
// 入参: pp 演示属性模型
// 返回: []byte presProps.xml字节切片
func pptxBuildPresPropsXML(pp *PresentationProperties) []byte {
	if pp == nil {
		return []byte(pptxPresPropsXML)
	}
	hasShow := pp.ShowType != "" || pp.Loop || pp.ShowNarration != nil || pp.ShowAnimation != nil || pp.UseTimings != nil || pp.PenColor != nil || pp.ShowSlides != "" || pp.StartSlide > 0 || pp.EndSlide > 0 || pp.CustomShowID != nil
	if !hasShow {
		return []byte(pptxPresPropsXML)
	}
	buf := make([]byte, 0, 512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:presentationPr xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `"><p:showPr`...)
	if pp.Loop {
		buf = append(buf, ` loop="1"`...)
	}
	if pp.ShowNarration != nil {
		if *pp.ShowNarration {
			buf = append(buf, ` showNarration="1"`...)
		} else {
			buf = append(buf, ` showNarration="0"`...)
		}
	}
	if pp.ShowAnimation != nil {
		if *pp.ShowAnimation {
			buf = append(buf, ` showAnimation="1"`...)
		} else {
			buf = append(buf, ` showAnimation="0"`...)
		}
	}
	if pp.UseTimings != nil {
		if *pp.UseTimings {
			buf = append(buf, ` useTimings="1"`...)
		} else {
			buf = append(buf, ` useTimings="0"`...)
		}
	}
	buf = append(buf, '>')
	switch strings.ToLower(strings.TrimSpace(pp.ShowType)) {
	case "browse":
		buf = append(buf, `<p:browse/>`...)
	case "kiosk":
		buf = append(buf, `<p:kiosk/>`...)
	case "present":
		buf = append(buf, `<p:present/>`...)
	}
	switch strings.ToLower(strings.TrimSpace(pp.ShowSlides)) {
	case "range":
		st := max(pp.StartSlide, 1)
		en := max(pp.EndSlide, st)
		buf = append(buf, `<p:sldRg st="`...)
		buf = strconv.AppendInt(buf, int64(st), 10)
		buf = append(buf, `" end="`...)
		buf = strconv.AppendInt(buf, int64(en), 10)
		buf = append(buf, `"/>`...)
	case "custom":
		if pp.CustomShowID != nil {
			buf = append(buf, `<p:custShow id="`...)
			buf = strconv.AppendUint(buf, uint64(*pp.CustomShowID), 10)
			buf = append(buf, `"/>`...)
		}
	case "all":
		buf = append(buf, `<p:sldAll/>`...)
	default:
		if pp.CustomShowID != nil {
			buf = append(buf, `<p:custShow id="`...)
			buf = strconv.AppendUint(buf, uint64(*pp.CustomShowID), 10)
			buf = append(buf, `"/>`...)
		} else if pp.StartSlide > 0 && pp.EndSlide >= pp.StartSlide {
			buf = append(buf, `<p:sldRg st="`...)
			buf = strconv.AppendInt(buf, int64(pp.StartSlide), 10)
			buf = append(buf, `" end="`...)
			buf = strconv.AppendInt(buf, int64(pp.EndSlide), 10)
			buf = append(buf, `"/>`...)
		}
	}
	if pp.PenColor != nil {
		buf = append(buf, `<p:penClr>`...)
		buf = pptxAppendColorXML(buf, *pp.PenColor)
		buf = append(buf, `</p:penClr>`...)
	}
	return append(buf, `</p:showPr></p:presentationPr>`...)
}

// pptxBuildViewPropsXML 按ViewProperties模型构造ppt/viewProps.xml字节切片
// 入参: vp 视图属性模型
// 返回: []byte viewProps.xml字节切片
func pptxBuildViewPropsXML(vp *ViewProperties) []byte {
	if vp == nil {
		return []byte(pptxViewPropsXML)
	}
	buf := make([]byte, 0, 512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:viewPr xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, '"')
	if vp.LastView != "" {
		buf = append(buf, ` lastView="`...)
		buf = appendXMLEscaped(buf, vp.LastView)
		buf = append(buf, '"')
	}
	if vp.ShowComments != nil {
		if *vp.ShowComments {
			buf = append(buf, ` showComments="1"`...)
		} else {
			buf = append(buf, ` showComments="0"`...)
		}
	}
	slideScale := vp.SlideViewScale
	if slideScale <= 0 {
		slideScale = 100
	}
	buf = append(buf, `><p:normalViewPr><p:restoredLeft sz="15620"/><p:restoredTop sz="94660"/></p:normalViewPr><p:slideViewPr><p:cSldViewPr><p:cViewPr varScale="1"><p:scale><a:sx n="`...)
	buf = strconv.AppendInt(buf, int64(slideScale), 10)
	buf = append(buf, `" d="100"/><a:sy n="`...)
	buf = strconv.AppendInt(buf, int64(slideScale), 10)
	buf = append(buf, `" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:slideViewPr>`...)
	if vp.NotesViewScale > 0 {
		buf = append(buf, `<p:notesViewPr><p:cSldViewPr><p:cViewPr varScale="1"><p:scale><a:sx n="`...)
		buf = strconv.AppendInt(buf, int64(vp.NotesViewScale), 10)
		buf = append(buf, `" d="100"/><a:sy n="`...)
		buf = strconv.AppendInt(buf, int64(vp.NotesViewScale), 10)
		buf = append(buf, `" d="100"/></p:scale><p:origin x="0" y="0"/></p:cViewPr></p:cSldViewPr></p:notesViewPr>`...)
	}
	gx := int64(72008)
	gy := int64(72008)
	if vp.GridSpacingX > 0 {
		gx = ptToEMU(vp.GridSpacingX)
	}
	if vp.GridSpacingY > 0 {
		gy = ptToEMU(vp.GridSpacingY)
	}
	buf = append(buf, `<p:gridSpacing cx="`...)
	buf = strconv.AppendInt(buf, gx, 10)
	buf = append(buf, `" cy="`...)
	buf = strconv.AppendInt(buf, gy, 10)
	return append(buf, `"/></p:viewPr>`...)
}

// pptxBuildTableStylesBytes 按自定义表样式切片与默认GUID构造ppt/tableStyles.xml字节切片
// 入参: styles 自定义表样式列表, defaultID 默认表格样式GUID
// 返回: []byte tableStyles.xml字节切片
func pptxBuildTableStylesBytes(styles []TableStyleDef, defaultID string) []byte {
	if len(styles) == 0 && defaultID == "" {
		return []byte(pptxTableStylesXML)
	}
	b, err := MarshalTableStylesXML(styles, defaultID)
	if err != nil || len(b) == 0 {
		return []byte(pptxTableStylesXML)
	}
	return b
}

// pptxLookupRawPart 按规范化OPC路径、关系ID或忽略大小写路径从原始部件表中检索嵌入部件数据
// 入参: rawParts 原始部件映射表, absOrig 规范化OPC目标路径, relID 源关系ID
// 返回: OPCPart 匹配到的原始部件, bool 是否命中有效数据
func pptxLookupRawPart(rawParts map[string]OPCPart, absOrig, relID string) (OPCPart, bool) {
	if len(rawParts) == 0 {
		return OPCPart{}, false
	}
	if absOrig != "" {
		if part, ok := rawParts[absOrig]; ok && len(part.Data) > 0 {
			return part, true
		}
	}
	if relID != "" {
		if part, ok := rawParts[relID]; ok && len(part.Data) > 0 {
			return part, true
		}
	}
	if absOrig != "" {
		normOrig := normalizeOPCPartName(absOrig)
		for k, part := range rawParts {
			if len(part.Data) == 0 {
				continue
			}
			if normalizeOPCPartName(k) == normOrig || (part.Path != "" && normalizeOPCPartName(part.Path) == normOrig) {
				return part, true
			}
		}
	}
	return OPCPart{}, false
}

// pptxScanUndeclaredNSPrefixes 扫描原始XML片段中未在片段内局部声明且需要补齐到根节点的命名空间前缀
// 入参: raw 原始XML字节片段, needed 目标前缀集合
func pptxScanUndeclaredNSPrefixes(raw []byte, needed map[string]bool) {
	if len(raw) == 0 {
		return
	}
	var stack []map[string]bool
	isDeclared := func(pfx string) bool {
		if pfx == "" || pfx == "a" || pfx == "r" || pfx == "p" || pfx == "xml" || pfx == "xmlns" {
			return true
		}
		for i := len(stack) - 1; i >= 0; i-- {
			if stack[i][pfx] {
				return true
			}
		}
		return false
	}
	sc := newXMLScanner(raw)
	for sc.next() {
		switch sc.kind {
		case xmlStart, xmlSelfClose:
			var localNS map[string]bool
			for _, a := range sc.attrs {
				name := string(a.name)
				if strings.HasPrefix(name, "xmlns:") {
					if localNS == nil {
						localNS = make(map[string]bool, 2)
					}
					localNS[name[6:]] = true
				}
			}
			stack = append(stack, localNS)
			rawName := string(sc.rawName)
			if ci := strings.IndexByte(rawName, ':'); ci > 0 {
				pfx := rawName[:ci]
				if !isDeclared(pfx) {
					needed[pfx] = true
				}
			}
			for _, a := range sc.attrs {
				name := string(a.name)
				if ci := strings.IndexByte(name, ':'); ci > 0 {
					pfx := name[:ci]
					if !isDeclared(pfx) {
						needed[pfx] = true
					}
				}
				if sc.isLocal("Choice") && name == "Requires" {
					for _, req := range strings.Fields(decodeXMLText(a.value)) {
						if !isDeclared(req) {
							needed[req] = true
						}
					}
				}
			}
			if sc.kind == xmlSelfClose && len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
		case xmlEnd:
			if len(stack) > 0 {
				stack = stack[:len(stack)-1]
			}
		}
	}
}

// pptxAppendNeededSlideNSXML 依据幻灯片透传的ControlsXML、Transition.RawXML、TimingRawXML及元素RawGraphicXML向<p:sld>根元素补齐所需命名空间声明
// 入参: buf 目标XML字节缓冲, slide 幻灯片模型
// 返回: []byte 追加命名空间声明后的XML字节切片
func pptxAppendNeededSlideNSXML(buf []byte, slide Slide) []byte {
	needed := make(map[string]bool)
	if len(slide.ControlsXML) > 0 {
		pptxScanUndeclaredNSPrefixes(slide.ControlsXML, needed)
	}
	if slide.Transition != nil && len(slide.Transition.RawXML) > 0 {
		pptxScanUndeclaredNSPrefixes(slide.Transition.RawXML, needed)
	}
	if len(slide.TimingRawXML) > 0 {
		pptxScanUndeclaredNSPrefixes(slide.TimingRawXML, needed)
	}
	var scanElems func(elems []*SlideElement, valElems []SlideElement)
	scanElems = func(elems []*SlideElement, valElems []SlideElement) {
		for _, el := range elems {
			if el == nil {
				continue
			}
			if len(el.RawGraphicXML) > 0 {
				pptxScanUndeclaredNSPrefixes(el.RawGraphicXML, needed)
			}
			if len(el.Children) > 0 {
				scanElems(nil, el.Children)
			}
		}
		for i := range valElems {
			if len(valElems[i].RawGraphicXML) > 0 {
				pptxScanUndeclaredNSPrefixes(valElems[i].RawGraphicXML, needed)
			}
			if len(valElems[i].Children) > 0 {
				scanElems(nil, valElems[i].Children)
			}
		}
	}
	scanElems(slide.Elements, nil)
	if len(needed) == 0 {
		return buf
	}
	knownNS := [][2]string{
		{"mc", pptxNSMC},
		{"v", "urn:schemas-microsoft-com:vml"},
		{"o", "urn:schemas-microsoft-com:office:office"},
		{"a14", pptxNSA14},
		{"a16", "http://schemas.microsoft.com/office/drawing/2014/main"},
		{"asvg", pptxNSASVG},
		{"p14", pptxNSP14},
		{"p15", "http://schemas.microsoft.com/office/powerpoint/2012/main"},
		{"p159", pptxNSP159},
		{"p188", pptxNSP188},
		{"c", pptxNSC},
		{"dgm", "http://schemas.openxmlformats.org/drawingml/2006/diagram"},
	}
	for _, kv := range knownNS {
		if needed[kv[0]] {
			buf = append(buf, ` xmlns:`...)
			buf = append(buf, kv[0]...)
			buf = append(buf, `="`...)
			buf = append(buf, kv[1]...)
			buf = append(buf, '"')
		}
	}
	return buf
}

// pptxWriteSlidePartExt 按默认幻灯片路径、presentation关系ID与目标版式路径将单张幻灯片写入目标OPC输出目标
// 入参: ctx PPTX写出状态, slide 待写出的幻灯片模型, slideNum 1基幻灯片序号, realSlideID 真实分配的sldId, presPart 演示文稿主部件路径, slideRID 幻灯片关系ID, layoutTarget 相对版式目标路径, pageBounds 幻灯片页面包围盒(pt)
// 返回: error 参数或部件写出错误
func pptxWriteSlidePartExt(ctx *pptxWriteContext, slide Slide, slideNum int, realSlideID int64, presPart, slideRID, layoutTarget string, pageBounds gfxgo.Rect) error {
	slidePart := fmt.Sprintf("ppt/slides/slide%d.xml", slideNum)
	notesPart := fmt.Sprintf("ppt/notesSlides/notesSlide%d.xml", slideNum)
	return pptxWriteSlidePartAt(ctx, slide, slidePart, notesPart, slideNum, realSlideID, presPart, slideRID, layoutTarget, pageBounds)
}

// pptxWriteSlidePartAt 按指定目标部件路径、备注路径、真实sldId与版式路径将单张幻灯片写入目标OPC输出目标
// 入参: ctx PPTX写出状态, slide 待写出的幻灯片模型, slidePart 目标幻灯片部件路径, notesPart 目标备注部件路径, slideNum 1基幻灯片序号, realSlideID 真实分配的sldId, presPart 演示文稿主部件路径, slideRID 幻灯片关系ID, layoutTarget 相对版式目标路径, pageBounds 幻灯片页面包围盒(pt)
// 返回: error 参数或部件写出错误
func pptxWriteSlidePartAt(ctx *pptxWriteContext, slide Slide, slidePart, notesPart string, slideNum int, realSlideID int64, presPart, slideRID, layoutTarget string, pageBounds gfxgo.Rect) error {
	if ctx == nil || ctx.sink == nil {
		return fmt.Errorf("%w: nil pptx write context", ErrNilArgument)
	}
	if ctx.err != nil {
		return ctx.err
	}
	if slidePart == "" {
		slidePart = fmt.Sprintf("ppt/slides/slide%d.xml", slideNum)
	}
	if notesPart == "" {
		notesPart = fmt.Sprintf("ppt/notesSlides/notesSlide%d.xml", slideNum)
	}
	if layoutTarget == "" {
		layoutTarget = "../slideLayouts/slideLayout1.xml"
	}
	relSlideTarget := pptxResolveRelativeTarget(presPart, "/"+cleanOPCPartPath(slidePart), "", presPart)
	ctx.sink.addPartRel(presPart, slideRID, pptxRelTypeSlide, relSlideTarget, "")
	ctx.sink.addPartRel(slidePart, "rId1", pptxRelTypeSlideLayout, layoutTarget, "")
	nextRID := 2
	linkRels := make(map[string]string)
	mediaRels := make(map[string]string)
	soundRels := make(map[string]string)
	avRels := make(map[string][2]string)
	rawRelMap := make(map[string]string)
	addLink := func(uri string) string {
		if rid, ok := linkRels[uri]; ok {
			return rid
		}
		rid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		linkRels[uri] = rid
		lowURI := strings.ToLower(cleanOPCPartPath(uri))
		if strings.HasPrefix(lowURI, "ppt/slides/") && strings.HasSuffix(lowURI, ".xml") {
			relTarget := pptxResolveRelativeTarget(slidePart, "/"+cleanOPCPartPath(uri), "", slidePart)
			ctx.sink.addPartRel(slidePart, rid, pptxRelTypeSlide, relTarget, "")
		} else {
			ctx.sink.addPartRel(slidePart, rid, relTypeHyperlink, uri, "External")
		}
		return rid
	}
	addMedia := func(data []byte, format string) (string, bool) {
		target, ok := ctx.pptxAllocMedia(data, format)
		if !ok {
			return "", false
		}
		if rid, exists := mediaRels[target]; exists {
			return rid, true
		}
		rid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		mediaRels[target] = rid
		ctx.sink.addPartRel(slidePart, rid, relTypeImage, target, "")
		return rid, true
	}
	addSound := func(data []byte, format string) (string, bool) {
		if len(data) == 0 {
			return "", false
		}
		target, ok := ctx.pptxAllocAVMedia("audio", data, format)
		if !ok {
			return "", false
		}
		if rid, exists := soundRels[target]; exists {
			return rid, true
		}
		rid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		soundRels[target] = rid
		ctx.sink.addPartRel(slidePart, rid, pptxRelTypeAudio, target, "")
		return rid, true
	}
	addChart := func(chart *Chart) (string, string, bool, bool) {
		target, relType, isEx, ok := ctx.pptxAllocChart(chart)
		if !ok {
			return "", "", false, false
		}
		rid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		ctx.sink.addPartRel(slidePart, rid, relType, target, "")
		fbRID := ""
		if isEx {
			if fbChart := chartBuildExFallbackChart(chart); fbChart != nil {
				if fbTarget, fbRelType, _, fbOK := ctx.pptxAllocChart(fbChart); fbOK {
					fbRID = "rId" + strconv.Itoa(nextRID)
					nextRID++
					ctx.sink.addPartRel(slidePart, fbRID, fbRelType, fbTarget, "")
				}
			}
		}
		return rid, fbRID, isEx, true
	}
	addAVMedia := func(m *SlideMedia) (string, string, bool) {
		if m == nil || len(m.Data) == 0 {
			return "", "", false
		}
		kind := strings.ToLower(strings.TrimSpace(m.Kind))
		if kind != "audio" {
			kind = "video"
		}
		target, ok := ctx.pptxAllocAVMedia(kind, m.Data, m.Format)
		if !ok {
			return "", "", false
		}
		cacheKey := kind + "|" + target
		if pair, exists := avRels[cacheKey]; exists {
			return pair[0], pair[1], true
		}
		linkRID := "rId" + strconv.Itoa(nextRID)
		nextRID++
		embedRID := "rId" + strconv.Itoa(nextRID)
		nextRID++
		relType := pptxRelTypeVideo
		if kind == "audio" {
			relType = pptxRelTypeAudio
		}
		ctx.sink.addPartRel(slidePart, linkRID, relType, target, "")
		ctx.sink.addPartRel(slidePart, embedRID, pptxRelTypeMedia, target, "")
		avRels[cacheKey] = [2]string{linkRID, embedRID}
		return linkRID, embedRID, true
	}
	addRawRel := func(srcPart string, rel opcRel, rawParts map[string]OPCPart) string {
		if srcPart == "" {
			srcPart = slide.srcPartPath
		}
		if srcPart == "" {
			srcPart = slidePart
		}
		var relTarget string
		if len(rawParts) > 0 && !strings.EqualFold(rel.TargetMode, "External") {
			absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcPart, rel.Target))
			if partData, ok := pptxLookupRawPart(rawParts, absOrig, rel.ID); ok && len(partData.Data) > 0 {
				origKey := absOrig
				if origKey == "" {
					origKey = cleanOPCPartPath(partData.Path)
				}
				if written, wok := ctx.pptxAllocRawPart(origKey, partData.ContentType, partData.Data); wok {
					relTarget = pptxResolveRelativeTarget(slidePart, "/"+written, "", slidePart)
				}
			}
		}
		if relTarget == "" {
			relTarget = pptxResolveRelativeTarget(srcPart, rel.Target, rel.TargetMode, slidePart)
		}
		key := rel.Type + "|" + relTarget + "|" + rel.TargetMode
		if existing, ok := rawRelMap[key]; ok {
			return existing
		}
		rid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		rawRelMap[key] = rid
		ctx.sink.addPartRel(slidePart, rid, rel.Type, relTarget, rel.TargetMode)
		return rid
	}
	addSlideRel := func(relType, target string) string {
		rid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		ctx.sink.addPartRel(slidePart, rid, relType, target, "")
		return rid
	}
	if slide.ThemeOverride != nil {
		if ovrXML := pptxBuildThemeOverrideXML(slide.ThemeOverride); len(ovrXML) > 0 {
			ctx.themeOvrSeq++
			ovrPart := fmt.Sprintf("ppt/theme/themeOverride%d.xml", ctx.themeOvrSeq)
			if err := ctx.sink.addPart(ovrPart, pptxCTThemeOverride, ovrXML); err != nil {
				ctx.err = err
				return err
			}
			relOvr := pptxResolveRelativeTarget(slidePart, "/"+ovrPart, "", slidePart)
			addSlideRel(relTypeThemeOverride, relOvr)
		}
	}
	if slide.Notes != "" || len(slide.NotesParagraphs) > 0 || len(slide.notesRawXML) > 0 {
		nrid := "rId" + strconv.Itoa(nextRID)
		nextRID++
		relNotesTarget := pptxResolveRelativeTarget(slidePart, "/"+cleanOPCPartPath(notesPart), "", slidePart)
		ctx.sink.addPartRel(slidePart, nrid, relTypeNotesSlide, relNotesTarget, "")
		relBackSlide := pptxResolveRelativeTarget(notesPart, "/"+cleanOPCPartPath(slidePart), "", notesPart)
		ctx.sink.addPartRel(notesPart, "rId1", pptxRelTypeSlide, relBackSlide, "")
		notesNextRID := 2
		if ctx.notesMasterTarget != "" {
			relNM := pptxResolveRelativeTarget(notesPart, "/"+cleanOPCPartPath(ctx.notesMasterTarget), "", notesPart)
			ctx.sink.addPartRel(notesPart, "rId"+strconv.Itoa(notesNextRID), pptxRelTypeNotesMaster, relNM, "")
			notesNextRID++
		}
		notesLinkRels := make(map[string]string)
		notesSoundRels := make(map[string]string)
		notesRawRelMap := make(map[string]string)
		addNotesLink := func(uri string) string {
			if rid, ok := notesLinkRels[uri]; ok {
				return rid
			}
			rid := "rId" + strconv.Itoa(notesNextRID)
			notesNextRID++
			notesLinkRels[uri] = rid
			ctx.sink.addPartRel(notesPart, rid, relTypeHyperlink, uri, "External")
			return rid
		}
		addNotesSound := func(data []byte, format string) (string, bool) {
			if len(data) == 0 {
				return "", false
			}
			target, ok := ctx.pptxAllocAVMedia("audio", data, format)
			if !ok {
				return "", false
			}
			if rid, exists := notesSoundRels[target]; exists {
				return rid, true
			}
			rid := "rId" + strconv.Itoa(notesNextRID)
			notesNextRID++
			notesSoundRels[target] = rid
			ctx.sink.addPartRel(notesPart, rid, pptxRelTypeAudio, target, "")
			return rid, true
		}
		addNotesRawRel := func(srcPart string, rel opcRel) string {
			if srcPart == "" {
				srcPart = slide.notesPartPath
			}
			if srcPart == "" {
				srcPart = notesPart
			}
			relTarget := pptxResolveRelativeTarget(srcPart, rel.Target, rel.TargetMode, notesPart)
			key := rel.Type + "|" + relTarget + "|" + rel.TargetMode
			if existing, ok := notesRawRelMap[key]; ok {
				return existing
			}
			rid := "rId" + strconv.Itoa(notesNextRID)
			notesNextRID++
			notesRawRelMap[key] = rid
			ctx.sink.addPartRel(notesPart, rid, rel.Type, relTarget, rel.TargetMode)
			return rid
		}
		notesData := pptxBuildNotesSlideXMLRich(slide.Notes, slide.NotesParagraphs, slide.notesSnap, slide.notesRawXML, slide.notesRawRels, slide.notesPartPath, addNotesLink, addNotesSound, addNotesRawRel)
		if err := ctx.sink.addPart(notesPart, pptxCTNotesSlide, notesData); err != nil {
			ctx.err = err
			return err
		}
	}
	modernCmtRID := ""
	if len(slide.Comments) > 0 {
		var legacyCmts []SlideComment
		var modernCmts []SlideComment
		for _, c := range slide.Comments {
			if c.Threaded || len(c.Replies) > 0 || c.Status != "" || c.ParentID != "" || c.AnchorShapeID > 0 || len(c.Paragraphs) > 0 || len(c.Mentions) > 0 {
				modernCmts = append(modernCmts, c)
			} else {
				legacyCmts = append(legacyCmts, c)
			}
		}
		if len(legacyCmts) > 0 {
			ctx.wroteLegacyComments = true
			ctx.legacyCmtSeq++
			cmtFile := fmt.Sprintf("comment%d.xml", ctx.legacyCmtSeq)
			cmtPart := "ppt/comments/" + cmtFile
			crid := "rId" + strconv.Itoa(nextRID)
			nextRID++
			ctx.sink.addPartRel(slidePart, crid, pptxRelTypeComments, "../comments/"+cmtFile, "")
			if err := ctx.sink.addPart(cmtPart, pptxCTComments, pptxBuildLegacyCommentsXML(ctx, legacyCmts)); err != nil {
				ctx.err = err
				return err
			}
		}
		if len(modernCmts) > 0 {
			ctx.wroteModernComments = true
			ctx.modernCmtSeq++
			cmtFile := fmt.Sprintf("modernComment%d.xml", ctx.modernCmtSeq)
			cmtPart := "ppt/comments/" + cmtFile
			crid := "rId" + strconv.Itoa(nextRID)
			nextRID++
			modernCmtRID = crid
			ctx.sink.addPartRel(slidePart, crid, pptxRelTypeModernComments, "../comments/"+cmtFile, "")
			if err := ctx.sink.addPart(cmtPart, pptxCTModernComments, pptxBuildModernCommentsXML(ctx, slideNum, realSlideID, modernCmts)); err != nil {
				ctx.err = err
				return err
			}
		}
	}
	buf := make([]byte, 0, 1024+len(slide.Elements)*512)
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:sld xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `"`...)
	buf = pptxAppendNeededSlideNSXML(buf, slide)
	if slide.Hidden {
		buf = append(buf, ` show="0"`...)
	}
	if slide.ShowMasterShapes != nil {
		if *slide.ShowMasterShapes {
			buf = append(buf, ` showMasterSp="1"`...)
		} else {
			buf = append(buf, ` showMasterSp="0"`...)
		}
	}
	buf = append(buf, `><p:cSld`...)
	if slide.Name != "" {
		buf = append(buf, ` name="`...)
		buf = appendXMLEscaped(buf, slide.Name)
		buf = append(buf, '"')
	}
	buf = append(buf, '>')
	bgPaint := slide.Background
	if bgPaint == nil && len(slide.BackgroundImage) > 0 {
		ip := ImageScenePaint(slide.BackgroundImage, slide.BackgroundImageFormat, pageBounds)
		ip.Crop = slide.BackgroundCrop
		ip.Tile = slide.BackgroundTile
		bgPaint = &ip
	}
	if bgPaint != nil && bgPaint.Kind != ScenePaintNone {
		buf = append(buf, `<p:bg><p:bgPr>`...)
		buf = pptxAppendPaintXMLWithMedia(buf, bgPaint, pageBounds, addMedia)
		if slide.BackgroundEffects != nil {
			buf = pptxAppendEffectsXML(buf, slide.BackgroundEffects)
		} else {
			buf = append(buf, `<a:effectLst/>`...)
		}
		buf = append(buf, `</p:bgPr></p:bg>`...)
	} else if slide.BackgroundRef != nil {
		buf = pptxAppendBgRefXML(buf, slide.BackgroundRef)
	}
	buf = append(buf, `<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>`...)
	idAlloc := newPPTXShapeIDAllocator(slide.Elements, nil)
	var timings []pptxWriteMediaTiming
	for _, el := range slide.Elements {
		if el == nil {
			continue
		}
		buf = pptxAppendElementXML(buf, *el, ctx, idAlloc, addLink, addSound, addMedia, addChart, addAVMedia, addRawRel, addSlideRel, &timings)
	}
	buf = append(buf, `</p:spTree>`...)
	if len(slide.ControlsXML) > 0 {
		ctrlRIDMap := make(map[string]string, len(slide.controlsRels))
		writtenCtrlSub := make(map[string]bool)
		if ctx.rawSubRelWritten == nil {
			ctx.rawSubRelWritten = make(map[string]bool)
		}
		var writeCtrlSubTree func(origPartPath, writtenPartPath string)
		writeCtrlSubTree = func(origPartPath, writtenPartPath string) {
			visitKey := origPartPath + "\x00" + writtenPartPath
			if writtenCtrlSub[visitKey] {
				return
			}
			writtenCtrlSub[visitKey] = true
			for _, sr := range slide.controlsSubRels[origPartPath] {
				targetRel := sr.Target
				if !strings.EqualFold(sr.TargetMode, "External") {
					absChild := cleanOPCPartPath(pptxResolveOPCTarget(origPartPath, sr.Target))
					if childPart, ok := pptxLookupRawPart(slide.controlsParts, absChild, sr.ID); ok && len(childPart.Data) > 0 {
						if writtenChild, wok := ctx.pptxAllocRawPart(absChild, childPart.ContentType, childPart.Data); wok {
							targetRel = pptxResolveRelativeTarget(writtenPartPath, "/"+writtenChild, "", writtenPartPath)
							writeCtrlSubTree(absChild, writtenChild)
						}
					}
				}
				subRelKey := normalizeOPCPartName(writtenPartPath) + "\x00" + sr.ID
				if !ctx.rawSubRelWritten[subRelKey] {
					ctx.rawSubRelWritten[subRelKey] = true
					ctx.sink.addPartRel(writtenPartPath, sr.ID, sr.Type, targetRel, sr.TargetMode)
				}
			}
		}
		for _, r := range slide.controlsRels {
			if r.ID == "" {
				continue
			}
			newRID := addRawRel(slide.srcPartPath, r, slide.controlsParts)
			ctrlRIDMap[r.ID] = newRID
			if !strings.EqualFold(r.TargetMode, "External") {
				srcP := slide.srcPartPath
				if srcP == "" {
					srcP = slidePart
				}
				absOrig := cleanOPCPartPath(pptxResolveOPCTarget(srcP, r.Target))
				if writtenPath, ok := ctx.rawPartWritten[absOrig]; ok && writtenPath != "" {
					writeCtrlSubTree(absOrig, writtenPath)
				}
			}
		}
		buf = append(buf, pptxRewriteRawGraphicXML(slide.ControlsXML, 0, ctrlRIDMap)...)
	}
	if modernCmtRID != "" {
		buf = append(buf, `<p:extLst><p:ext uri="{BB962C8B-B14F-4D97-AF65-F5344CB8AC3E}"><p14:creationId xmlns:p14="`...)
		buf = append(buf, pptxNSP14...)
		buf = append(buf, `" val="`...)
		buf = strconv.AppendInt(buf, int64(387212800+slideNum), 10)
		buf = append(buf, `"/></p:ext></p:extLst>`...)
	}
	buf = append(buf, `</p:cSld>`...)
	if len(slide.ColorMapOverride) > 0 {
		buf = append(buf, `<p:clrMapOvr>`...)
		buf = pptxAppendClrMapXML(buf, "a:overrideClrMapping", slide.ColorMapOverride)
		buf = append(buf, `</p:clrMapOvr>`...)
	} else if slide.ResetColorMap {
		buf = append(buf, `<p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr>`...)
	}
	buf = pptxAppendTransitionXML(buf, slide.Transition, addSound)
	buf = pptxBuildMergedTimingXML(buf, slide, timings, addRawRel, addSound)
	if modernCmtRID != "" {
		buf = append(buf, `<p:extLst><p:ext uri="{6950BFC3-D8DA-4A85-94F7-54DA5524770B}"><p188:commentRel xmlns:p188="`...)
		buf = append(buf, pptxNSP188...)
		buf = append(buf, `" r:id="`...)
		buf = appendXMLEscaped(buf, modernCmtRID)
		buf = append(buf, `"/></p:ext></p:extLst>`...)
	}
	buf = append(buf, `</p:sld>`...)
	if ctx.err != nil {
		return ctx.err
	}
	if err := ctx.sink.addPart(slidePart, pptxCTSlide, buf); err != nil {
		ctx.err = err
		return err
	}
	return nil
}

// pptxWriteCommentAuthorParts 将序列化期间收集的传统批注作者表与Office 365现代批注作者表写入OPC输出目标
// 入参: ctx PPTX写出状态, presPart 演示文稿主部件路径, allocPresRID 分配主部件关系ID的回调
// 返回: error 部件写出错误
func pptxWriteCommentAuthorParts(ctx *pptxWriteContext, presPart string, allocPresRID func() string) error {
	if ctx == nil || ctx.sink == nil {
		return nil
	}
	if len(ctx.legacyAuthors) > 0 {
		if err := ctx.sink.addPart("ppt/commentAuthors.xml", pptxCTCommentAuthors, pptxBuildLegacyCommentAuthorsXML(ctx.legacyAuthors)); err != nil {
			ctx.err = err
			return err
		}
		ctx.sink.addPartRel(presPart, allocPresRID(), pptxRelTypeCommentAuthors, "commentAuthors.xml", "")
	}
	if len(ctx.modernAuthors) > 0 {
		if err := ctx.sink.addPart("ppt/authors.xml", pptxCTModernAuthors, pptxBuildModernAuthorsXML(ctx.modernAuthors)); err != nil {
			ctx.err = err
			return err
		}
		ctx.sink.addPartRel(presPart, allocPresRID(), pptxRelTypeModernAuthors, "authors.xml", "")
	}
	return nil
}

// pptxWriteMastersAndLayoutsToSink 将多母版、各母版独立主题、各版式及版式主题覆盖写入OPC输出目标并返回母版关系ID与版式路径映射
// 入参: ctx PPTX写出状态, presPart 主部件路径, masters 母版列表, defaultTheme 默认主题, pageBounds 页面包围盒(pt), allocPresRID 分配主部件关系ID回调
// 返回: []string 母版关系ID列表, map[*SlideLayout]string 版式指针到部件路径映射, map[string]string 版式名/旧路径到部件路径映射, string 默认首个版式路径, int 已分配主题序号, error 写出错误
func pptxWriteMastersAndLayoutsToSink(ctx *pptxWriteContext, presPart string, masters []*SlideMaster, defaultTheme *Theme, pageBounds gfxgo.Rect, allocPresRID func() string) ([]string, map[*SlideLayout]string, map[string]string, string, int, error) {
	layoutPathByPtr := make(map[*SlideLayout]string)
	layoutPathByName := make(map[string]string)
	defaultLayoutPath := "ppt/slideLayouts/slideLayout1.xml"
	themeSeq := 1
	mainTheme := defaultTheme
	if mainTheme == nil && len(masters) > 0 && masters[0] != nil && masters[0].Theme != nil {
		mainTheme = masters[0].Theme
	}
	if err := ctx.sink.addPart("ppt/theme/theme1.xml", pptxCTTheme, pptxMarshalThemeBytes(mainTheme)); err != nil {
		ctx.err = err
		return nil, nil, nil, "", themeSeq, err
	}
	themeRID := allocPresRID()
	ctx.sink.addPartRel(presPart, themeRID, relTypeTheme, "theme/theme1.xml", "")
	var masterRelIDs []string
	if len(masters) == 0 {
		mrid := allocPresRID()
		masterRelIDs = append(masterRelIDs, mrid)
		ctx.sink.addPartRel(presPart, mrid, pptxRelTypeSlideMaster, "slideMasters/slideMaster1.xml", "")
		if err := ctx.sink.addPart("ppt/slideMasters/slideMaster1.xml", pptxCTSlideMaster, []byte(pptxSlideMaster1XML)); err != nil {
			ctx.err = err
			return nil, nil, nil, "", themeSeq, err
		}
		ctx.sink.addPartRel("ppt/slideMasters/slideMaster1.xml", "rId1", pptxRelTypeSlideLayout, "../slideLayouts/slideLayout1.xml", "")
		ctx.sink.addPartRel("ppt/slideMasters/slideMaster1.xml", "rId2", relTypeTheme, "../theme/theme1.xml", "")
		if err := ctx.sink.addPart("ppt/slideLayouts/slideLayout1.xml", pptxCTSlideLayout, []byte(pptxSlideLayout1XML)); err != nil {
			ctx.err = err
			return nil, nil, nil, "", themeSeq, err
		}
		ctx.sink.addPartRel("ppt/slideLayouts/slideLayout1.xml", "rId1", pptxRelTypeSlideMaster, "../slideMasters/slideMaster1.xml", "")
		return masterRelIDs, layoutPathByPtr, layoutPathByName, defaultLayoutPath, themeSeq, nil
	}
	layoutSeq := 0
	for mi, m := range masters {
		if m == nil {
			continue
		}
		masterNum := len(masterRelIDs) + 1
		masterPart := fmt.Sprintf("ppt/slideMasters/slideMaster%d.xml", masterNum)
		mrid := allocPresRID()
		masterRelIDs = append(masterRelIDs, mrid)
		ctx.sink.addPartRel(presPart, mrid, pptxRelTypeSlideMaster, fmt.Sprintf("slideMasters/slideMaster%d.xml", masterNum), "")
		mNextRID := 1
		layouts := m.Layouts
		if len(layouts) == 0 {
			layouts = []*SlideLayout{{Name: "Blank", Type: "blank"}}
		}
		layoutRIDs := make([]string, 0, len(layouts))
		for _, ly := range layouts {
			if ly == nil {
				continue
			}
			layoutSeq++
			lyPart := fmt.Sprintf("ppt/slideLayouts/slideLayout%d.xml", layoutSeq)
			if layoutSeq == 1 {
				defaultLayoutPath = lyPart
			}
			layoutPathByPtr[ly] = lyPart
			if ly.Name != "" {
				lowName := strings.ToLower(ly.Name)
				if _, exists := layoutPathByName[lowName]; !exists {
					layoutPathByName[lowName] = lyPart
				}
			}
			if ly.Type != "" {
				lowType := strings.ToLower(ly.Type)
				if _, exists := layoutPathByName["type:"+lowType]; !exists {
					layoutPathByName["type:"+lowType] = lyPart
				}
			}
			if ly.partPath != "" {
				layoutPathByName[strings.ToLower(cleanOPCPartPath(ly.partPath))] = lyPart
			}
			lrid := "rId" + strconv.Itoa(mNextRID)
			mNextRID++
			layoutRIDs = append(layoutRIDs, lrid)
			ctx.sink.addPartRel(masterPart, lrid, pptxRelTypeSlideLayout, fmt.Sprintf("../slideLayouts/slideLayout%d.xml", layoutSeq), "")
			ctx.sink.addPartRel(lyPart, "rId1", pptxRelTypeSlideMaster, fmt.Sprintf("../slideMasters/slideMaster%d.xml", masterNum), "")
			lyNextRID := 2
			if ly.ThemeOverride != nil {
				if ovrXML := pptxBuildThemeOverrideXML(ly.ThemeOverride); len(ovrXML) > 0 {
					ctx.themeOvrSeq++
					ovrPart := fmt.Sprintf("ppt/theme/themeOverride%d.xml", ctx.themeOvrSeq)
					if err := ctx.sink.addPart(ovrPart, pptxCTThemeOverride, ovrXML); err != nil {
						ctx.err = err
						return nil, nil, nil, "", themeSeq, err
					}
					ctx.sink.addPartRel(lyPart, "rId"+strconv.Itoa(lyNextRID), relTypeThemeOverride, fmt.Sprintf("../theme/themeOverride%d.xml", ctx.themeOvrSeq), "")
					lyNextRID++
				}
			}
			lyMediaRels := make(map[string]string)
			addLyMedia := func(data []byte, format string) (string, bool) {
				target, ok := ctx.pptxAllocMedia(data, format)
				if !ok {
					return "", false
				}
				if rid, exists := lyMediaRels[target]; exists {
					return rid, true
				}
				rid := "rId" + strconv.Itoa(lyNextRID)
				lyNextRID++
				lyMediaRels[target] = rid
				ctx.sink.addPartRel(lyPart, rid, relTypeImage, target, "")
				return rid, true
			}
			lyXML := pptxBuildCustomSlideLayoutXML(ly, lyPart, ctx, &lyNextRID, pageBounds, addLyMedia)
			if ctx.err != nil {
				return nil, nil, nil, "", themeSeq, ctx.err
			}
			if err := ctx.sink.addPart(lyPart, pptxCTSlideLayout, lyXML); err != nil {
				ctx.err = err
				return nil, nil, nil, "", themeSeq, err
			}
		}
		themeTarget := "../theme/theme1.xml"
		if masterNum == 1 && m.Theme != nil && defaultTheme != nil && pptxThemeFingerprint(m.Theme) != pptxThemeFingerprint(defaultTheme) {
			themeSeq++
			themePart := fmt.Sprintf("ppt/theme/theme%d.xml", themeSeq)
			if err := ctx.sink.addPart(themePart, pptxCTTheme, pptxMarshalThemeBytes(m.Theme)); err != nil {
				ctx.err = err
				return nil, nil, nil, "", themeSeq, err
			}
			themeTarget = fmt.Sprintf("../theme/theme%d.xml", themeSeq)
		} else if masterNum > 1 {
			mTheme := m.Theme
			if mTheme == nil {
				mTheme = mainTheme
			}
			themeSeq++
			themePart := fmt.Sprintf("ppt/theme/theme%d.xml", themeSeq)
			if err := ctx.sink.addPart(themePart, pptxCTTheme, pptxMarshalThemeBytes(mTheme)); err != nil {
				ctx.err = err
				return nil, nil, nil, "", themeSeq, err
			}
			themeTarget = fmt.Sprintf("../theme/theme%d.xml", themeSeq)
		}
		themeMasterRID := "rId" + strconv.Itoa(mNextRID)
		mNextRID++
		ctx.sink.addPartRel(masterPart, themeMasterRID, relTypeTheme, themeTarget, "")
		mMediaRels := make(map[string]string)
		addMMedia := func(data []byte, format string) (string, bool) {
			target, ok := ctx.pptxAllocMedia(data, format)
			if !ok {
				return "", false
			}
			if rid, exists := mMediaRels[target]; exists {
				return rid, true
			}
			rid := "rId" + strconv.Itoa(mNextRID)
			mNextRID++
			mMediaRels[target] = rid
			ctx.sink.addPartRel(masterPart, rid, relTypeImage, target, "")
			return rid, true
		}
		mXML := pptxBuildCustomSlideMasterXML(m, masterPart, ctx, &mNextRID, layoutRIDs, 2147483648+int64(mi)*1024+1, pageBounds, addMMedia)
		if ctx.err != nil {
			return nil, nil, nil, "", themeSeq, ctx.err
		}
		if err := ctx.sink.addPart(masterPart, pptxCTSlideMaster, mXML); err != nil {
			ctx.err = err
			return nil, nil, nil, "", themeSeq, err
		}
	}
	return masterRelIDs, layoutPathByPtr, layoutPathByName, defaultLayoutPath, themeSeq, nil
}

// pptxWriteNotesAndHandoutMastersToSink 将备注母版与讲义母版及其独立主题写入OPC输出目标
// 入参: ctx PPTX写出状态, presPart 主部件路径, nm 备注母版模型, hm 讲义母版模型, notesBounds 备注/讲义页面包围盒(pt), themeSeq 主题序号指针, allocPresRID 分配主部件关系ID回调
// 返回: string 备注母版关系ID, string 讲义母版关系ID, error 写出错误
func pptxWriteNotesAndHandoutMastersToSink(ctx *pptxWriteContext, presPart string, nm *NotesMaster, hm *HandoutMaster, notesBounds gfxgo.Rect, themeSeq *int, allocPresRID func() string) (string, string, error) {
	nmRID := ""
	hmRID := ""
	if nm != nil {
		nmPart := "ppt/notesMasters/notesMaster1.xml"
		nmRID = allocPresRID()
		ctx.sink.addPartRel(presPart, nmRID, pptxRelTypeNotesMaster, "notesMasters/notesMaster1.xml", "")
		ctx.notesMasterTarget = nmPart
		nmNextRID := 1
		themeTarget := "../theme/theme1.xml"
		if nm.Theme != nil {
			*themeSeq++
			tp := fmt.Sprintf("ppt/theme/theme%d.xml", *themeSeq)
			if err := ctx.sink.addPart(tp, pptxCTTheme, pptxMarshalThemeBytes(nm.Theme)); err != nil {
				ctx.err = err
				return "", "", err
			}
			themeTarget = fmt.Sprintf("../theme/theme%d.xml", *themeSeq)
		}
		ctx.sink.addPartRel(nmPart, "rId"+strconv.Itoa(nmNextRID), relTypeTheme, themeTarget, "")
		nmNextRID++
		nmMediaRels := make(map[string]string)
		addNMMedia := func(data []byte, format string) (string, bool) {
			target, ok := ctx.pptxAllocMedia(data, format)
			if !ok {
				return "", false
			}
			if rid, exists := nmMediaRels[target]; exists {
				return rid, true
			}
			rid := "rId" + strconv.Itoa(nmNextRID)
			nmNextRID++
			nmMediaRels[target] = rid
			ctx.sink.addPartRel(nmPart, rid, relTypeImage, target, "")
			return rid, true
		}
		nmXML := pptxBuildNotesMasterXML(nm, nmPart, ctx, &nmNextRID, notesBounds, addNMMedia)
		if ctx.err != nil {
			return "", "", ctx.err
		}
		if err := ctx.sink.addPart(nmPart, pptxCTNotesMaster, nmXML); err != nil {
			ctx.err = err
			return "", "", err
		}
	}
	if hm != nil {
		hmPart := "ppt/handoutMasters/handoutMaster1.xml"
		hmRID = allocPresRID()
		ctx.sink.addPartRel(presPart, hmRID, pptxRelTypeHandoutMaster, "handoutMasters/handoutMaster1.xml", "")
		hmNextRID := 1
		themeTarget := "../theme/theme1.xml"
		if hm.Theme != nil {
			*themeSeq++
			tp := fmt.Sprintf("ppt/theme/theme%d.xml", *themeSeq)
			if err := ctx.sink.addPart(tp, pptxCTTheme, pptxMarshalThemeBytes(hm.Theme)); err != nil {
				ctx.err = err
				return "", "", err
			}
			themeTarget = fmt.Sprintf("../theme/theme%d.xml", *themeSeq)
		}
		ctx.sink.addPartRel(hmPart, "rId"+strconv.Itoa(hmNextRID), relTypeTheme, themeTarget, "")
		hmNextRID++
		hmMediaRels := make(map[string]string)
		addHMMedia := func(data []byte, format string) (string, bool) {
			target, ok := ctx.pptxAllocMedia(data, format)
			if !ok {
				return "", false
			}
			if rid, exists := hmMediaRels[target]; exists {
				return rid, true
			}
			rid := "rId" + strconv.Itoa(hmNextRID)
			hmNextRID++
			hmMediaRels[target] = rid
			ctx.sink.addPartRel(hmPart, rid, relTypeImage, target, "")
			return rid, true
		}
		hmXML := pptxBuildHandoutMasterXML(hm, hmPart, ctx, &hmNextRID, notesBounds, addHMMedia)
		if ctx.err != nil {
			return "", "", ctx.err
		}
		if err := ctx.sink.addPart(hmPart, pptxCTHandoutMaster, hmXML); err != nil {
			ctx.err = err
			return "", "", err
		}
	}
	return nmRID, hmRID, nil
}

// pptxWriteScaffoldParts 向OPC输出目标写出流式演示文稿的presentation.xml、多母版多版式、主题、备注/讲义母版、分节、自定义放映、内嵌字体、表样式、作者表及配套关系
// 入参: ctx PPTX写出状态, spec 基础结构写出规格
// 返回: error 参数或部件写出错误
func pptxWriteScaffoldParts(ctx *pptxWriteContext, spec pptxScaffoldSpec) error {
	if ctx == nil || ctx.sink == nil {
		return fmt.Errorf("%w: nil pptx write context", ErrNilArgument)
	}
	if ctx.err != nil {
		return ctx.err
	}
	wPt := spec.width
	if wPt <= 0 {
		wPt = pptxDefaultWidthPt
	}
	hPt := spec.height
	if hPt <= 0 {
		hPt = pptxDefaultHeightPt
	}
	notesW := spec.notesWidth
	if notesW <= 0 {
		notesW = pptxDefaultNotesWidthPt
	}
	notesH := spec.notesHeight
	if notesH <= 0 {
		notesH = pptxDefaultNotesHeightPt
	}
	pageBounds := gfxgo.RectXYWH(0, 0, wPt, hPt)
	notesBounds := gfxgo.RectXYWH(0, 0, notesW, notesH)
	presPart := "ppt/presentation.xml"
	ctx.sink.addRootRel("rId1", relTypeOfficeDocument, presPart)
	usedRIDs := make(map[string]bool, len(spec.slideRelIDs)+16)
	slideRelIDs := spec.slideRelIDs
	if len(slideRelIDs) == 0 && spec.slideCount > 0 {
		slideRelIDs = make([]string, spec.slideCount)
		for i := 0; i < spec.slideCount; i++ {
			slideRelIDs[i] = "rId" + strconv.Itoa(6+i)
		}
	}
	for _, srid := range slideRelIDs {
		usedRIDs[srid] = true
	}
	nextRIDNum := 1
	allocPresRID := func() string {
		for {
			id := "rId" + strconv.Itoa(nextRIDNum)
			nextRIDNum++
			if !usedRIDs[id] {
				usedRIDs[id] = true
				return id
			}
		}
	}
	masterRelIDs, _, _, _, themeSeq, err := pptxWriteMastersAndLayoutsToSink(ctx, presPart, spec.masters, spec.theme, pageBounds, allocPresRID)
	if err != nil {
		return err
	}
	nmRID, hmRID, err := pptxWriteNotesAndHandoutMastersToSink(ctx, presPart, spec.notesMaster, spec.handoutMaster, notesBounds, &themeSeq, allocPresRID)
	if err != nil {
		return err
	}
	ctx.sink.addPartRel(presPart, allocPresRID(), pptxRelTypePresProps, "presProps.xml", "")
	ctx.sink.addPartRel(presPart, allocPresRID(), pptxRelTypeViewProps, "viewProps.xml", "")
	ctx.sink.addPartRel(presPart, allocPresRID(), pptxRelTypeTableStyles, "tableStyles.xml", "")
	if err := ctx.sink.addPart("ppt/presProps.xml", pptxCTPresProps, pptxBuildPresPropsXML(spec.presProps)); err != nil {
		ctx.err = err
		return err
	}
	if err := ctx.sink.addPart("ppt/viewProps.xml", pptxCTViewProps, pptxBuildViewPropsXML(spec.viewProps)); err != nil {
		ctx.err = err
		return err
	}
	if err := ctx.sink.addPart("ppt/tableStyles.xml", pptxCTTableStyles, pptxBuildTableStylesBytes(spec.tableStyles, spec.defaultTableStyleID)); err != nil {
		ctx.err = err
		return err
	}
	if err := pptxWriteCommentAuthorParts(ctx, presPart, allocPresRID); err != nil {
		return err
	}
	embFontXML, err := pptxWriteEmbeddedFonts(ctx, presPart, spec.embeddedFonts, spec.usedRunes, allocPresRID)
	if err != nil {
		return err
	}
	presXML := pptxBuildPresentationXMLWithSpec(pptxPresWriteSpec{
		width:              wPt,
		height:             hPt,
		sizeType:           spec.sizeType,
		notesWidth:         notesW,
		notesHeight:        notesH,
		firstSlideNum:      spec.firstSlideNum,
		masterRelIDs:       masterRelIDs,
		notesMasterRelID:   nmRID,
		handoutMasterRelID: hmRID,
		slideRelIDs:        slideRelIDs,
		sections:           spec.sections,
		customShows:        spec.customShows,
		embeddedFontXML:    embFontXML,
		prot:               spec.prot,
	})
	if err := ctx.sink.addPart(presPart, ctPPTMain, presXML); err != nil {
		ctx.err = err
		return err
	}
	return nil
}

// pptxSortedReplaceKeys 过滤空键并按长度降序与字典序排列替换键切片
// 入参: replacements 待替换键值映射表
// 返回: []string 排序后的非空替换键列表
func pptxSortedReplaceKeys(replacements map[string]string) []string {
	keys := make([]string, 0, len(replacements))
	for k := range replacements {
		if k != "" {
			keys = append(keys, k)
		}
	}
	sort.Slice(keys, func(i, j int) bool {
		if len(keys[i]) != len(keys[j]) {
			return len(keys[i]) > len(keys[j])
		}
		return keys[i] < keys[j]
	})
	return keys
}

// pptxReplacePlainText 在普通字符串中按有序键表执行单遍非重叠替换并返回替换次数
// 入参: text 待替换原始文本, keys 有序替换键切片, replacements 替换键值映射表
// 返回: string 替换后的文本, int 替换命中次数
func pptxReplacePlainText(text string, keys []string, replacements map[string]string) (string, int) {
	if text == "" || len(keys) == 0 {
		return text, 0
	}
	var sb strings.Builder
	count := 0
	pos := 0
	for pos < len(text) {
		matchedKey := ""
		for _, k := range keys {
			if len(k) <= len(text)-pos && text[pos:pos+len(k)] == k {
				matchedKey = k
				break
			}
		}
		if matchedKey != "" {
			if count == 0 {
				sb.Grow(len(text))
				sb.WriteString(text[:pos])
			}
			sb.WriteString(replacements[matchedKey])
			pos += len(matchedKey)
			count++
			continue
		}
		_, sz := utf8.DecodeRuneInString(text[pos:])
		if sz <= 0 {
			sz = 1
		}
		if count > 0 {
			sb.WriteString(text[pos : pos+sz])
		}
		pos += sz
	}
	if count == 0 {
		return text, 0
	}
	return sb.String(), count
}

// pptxReplaceParagraphRuns 对段落内多个Run执行跨Run边界精确替换并保留首Run字符格式
// 入参: runs 段落原始文本片段切片, keys 有序替换键切片, replacements 替换键值映射表
// 返回: []SlideRun 替换后的文本片段切片, int 替换命中次数
func pptxReplaceParagraphRuns(runs []SlideRun, keys []string, replacements map[string]string) ([]SlideRun, int) {
	if len(runs) == 0 || len(keys) == 0 {
		return runs, 0
	}
	type runSpan struct {
		idx   int
		start int
		end   int
	}
	var fullBuf strings.Builder
	spans := make([]runSpan, 0, len(runs))
	for i, r := range runs {
		st := fullBuf.Len()
		fullBuf.WriteString(r.Text)
		spans = append(spans, runSpan{idx: i, start: st, end: fullBuf.Len()})
	}
	full := fullBuf.String()
	if full == "" {
		return runs, 0
	}
	findRunIdx := func(bytePos int) int {
		lo, hi := 0, len(spans)-1
		for lo <= hi {
			mid := (lo + hi) / 2
			if bytePos < spans[mid].start {
				hi = mid - 1
			} else if bytePos >= spans[mid].end {
				lo = mid + 1
			} else {
				return spans[mid].idx
			}
		}
		return 0
	}
	type piece struct {
		runIdx int
		text   string
	}
	var pieces []piece
	count := 0
	pos := 0
	appendSliceRange := func(a, b int) {
		for a < b {
			ri := findRunIdx(a)
			end := spans[ri].end
			if end > b {
				end = b
			}
			if end > a {
				pieces = append(pieces, piece{runIdx: ri, text: full[a:end]})
				a = end
			} else {
				a++
			}
		}
	}
	lastCopy := 0
	for pos < len(full) {
		matchedKey := ""
		for _, k := range keys {
			if len(k) <= len(full)-pos && full[pos:pos+len(k)] == k {
				matchedKey = k
				break
			}
		}
		if matchedKey != "" {
			if pos > lastCopy {
				appendSliceRange(lastCopy, pos)
			}
			ri := findRunIdx(pos)
			if rep := replacements[matchedKey]; rep != "" {
				pieces = append(pieces, piece{runIdx: ri, text: rep})
			}
			pos += len(matchedKey)
			lastCopy = pos
			count++
			continue
		}
		_, sz := utf8.DecodeRuneInString(full[pos:])
		if sz <= 0 {
			sz = 1
		}
		pos += sz
	}
	if count == 0 {
		return runs, 0
	}
	if lastCopy < len(full) {
		appendSliceRange(lastCopy, len(full))
	}
	merged := make([]SlideRun, 0, len(pieces))
	mergedSrc := make([]int, 0, len(pieces))
	for _, pc := range pieces {
		if len(merged) > 0 && mergedSrc[len(mergedSrc)-1] == pc.runIdx {
			merged[len(merged)-1].Text += pc.text
			continue
		}
		r := runs[pc.runIdx]
		r.Text = pc.text
		merged = append(merged, r)
		mergedSrc = append(mergedSrc, pc.runIdx)
	}
	if len(merged) == 0 && len(runs) > 0 {
		empty := runs[0]
		empty.Text = ""
		merged = append(merged, empty)
	}
	return merged, count
}

// pptxReplaceParagraphsText 对段落切片执行跨Run文本替换并返回累计替换次数
// 入参: paras 待替换段落切片, keys 有序替换键切片, replacements 替换键值映射表
// 返回: int 累计替换次数
func pptxReplaceParagraphsText(paras []SlideParagraph, keys []string, replacements map[string]string) int {
	total := 0
	for i := range paras {
		newRuns, n := pptxReplaceParagraphRuns(paras[i].Runs, keys, replacements)
		if n > 0 {
			paras[i].Runs = newRuns
			total += n
		}
	}
	return total
}

// pptxResolveOPCTarget 将源部件路径与相对或绝对OPC目标解析为规范化包内路径
// 入参: srcPart 源OPC部件路径, target 相对或绝对目标路径
// 返回: string 规范化后的包内路径
func pptxResolveOPCTarget(srcPart, target string) string {
	if target == "" {
		return ""
	}
	if strings.HasPrefix(target, "/") {
		return cleanOPCPartPath(target)
	}
	dir := path.Dir(cleanOPCPartPath(srcPart))
	if dir == "." || dir == "/" {
		return cleanOPCPartPath(target)
	}
	return cleanOPCPartPath(path.Join(dir, target))
}

// pptxReplaceElementText 递归对形状、文本框、表格单元格、SmartArt与组合子元素执行文本替换
// 入参: el 待替换幻灯片元素指针, keys 有序替换键切片, replacements 替换键值映射表
// 返回: int 累计替换次数
func pptxReplaceElementText(el *SlideElement, keys []string, replacements map[string]string) int {
	if el == nil {
		return 0
	}
	total := 0
	if len(el.Paragraphs) > 0 {
		total += pptxReplaceParagraphsText(el.Paragraphs, keys, replacements)
	}
	if el.SmartArt != nil {
		total += replaceSmartArtText(el.SmartArt, replacements)
	}
	if el.Chart != nil {
		total += pptxReplaceChartText(el.Chart, keys, replacements)
	}
	if el.Table != nil {
		for r := range el.Table.Rows {
			for c := range el.Table.Rows[r] {
				cell := &el.Table.Rows[r][c]
				if cell.Merged {
					continue
				}
				if len(cell.Paragraphs) > 0 {
					n := pptxReplaceParagraphsText(cell.Paragraphs, keys, replacements)
					if n > 0 {
						cell.Text = pptxParagraphsPlainText(cell.Paragraphs)
						total += n
					}
				} else if cell.Text != "" {
					rep, n := pptxReplacePlainText(cell.Text, keys, replacements)
					if n > 0 {
						cell.Text = rep
						total += n
					}
				}
			}
		}
	}
	for i := range el.Children {
		total += pptxReplaceElementText(&el.Children[i], keys, replacements)
	}
	return total
}

// pptxReplaceChartText 对图表的标题、坐标轴标题、系列名称与分类标签执行文本替换
// 入参: ch 图表模型指针, keys 有序替换键切片, replacements 替换键值映射表
// 返回: int 累计替换次数
func pptxReplaceChartText(ch *Chart, keys []string, replacements map[string]string) int {
	if ch == nil {
		return 0
	}
	total := 0
	repStr := func(s *string) {
		if *s == "" {
			return
		}
		if out, n := pptxReplacePlainText(*s, keys, replacements); n > 0 {
			*s = out
			total += n
		}
	}
	repStr(&ch.Title)
	repStr(&ch.CategoryAxis.Title)
	repStr(&ch.ValueAxis.Title)
	if ch.SecondaryValueAxis != nil {
		repStr(&ch.SecondaryValueAxis.Title)
	}
	for i := range ch.Series {
		repStr(&ch.Series[i].Name)
		for ci := range ch.Series[i].Categories {
			repStr(&ch.Series[i].Categories[ci])
		}
	}
	if total > 0 {
		ch.RawXML = nil
		ch.ExternalWorkbook = nil
	}
	return total
}

// pptxReplaceChartRegexp 对图表的标题、坐标轴标题、系列名称与分类标签执行正则文本替换
// 入参: ch 图表模型指针, re 编译后的正则表达式, repl 替换模板
// 返回: int 累计替换次数
func pptxReplaceChartRegexp(ch *Chart, re *regexp.Regexp, repl string) int {
	if ch == nil || re == nil {
		return 0
	}
	total := 0
	repStr := func(s *string) {
		if *s == "" {
			return
		}
		if out, n := pptxReplacePlainTextRegexp(*s, re, repl); n > 0 {
			*s = out
			total += n
		}
	}
	repStr(&ch.Title)
	repStr(&ch.CategoryAxis.Title)
	repStr(&ch.ValueAxis.Title)
	if ch.SecondaryValueAxis != nil {
		repStr(&ch.SecondaryValueAxis.Title)
	}
	for i := range ch.Series {
		repStr(&ch.Series[i].Name)
		for ci := range ch.Series[i].Categories {
			repStr(&ch.Series[i].Categories[ci])
		}
	}
	if total > 0 {
		ch.RawXML = nil
		ch.ExternalWorkbook = nil
	}
	return total
}

// pptxFindChartText 在图表标题、坐标轴标题、系列名称与分类标签中查找匹配文本片段
// 入参: ch 图表模型指针, query 搜索关键字, slideIdx 0基幻灯片索引, elemIdx 0基元素索引, out 追加命中结果的切片指针
func pptxFindChartText(ch *Chart, query string, slideIdx, elemIdx int, out *[]SlideTextMatch) {
	if ch == nil || query == "" {
		return
	}
	pIdx := 0
	check := func(txt string) {
		if txt != "" && strings.Contains(txt, query) {
			*out = append(*out, SlideTextMatch{
				SlideIndex:     slideIdx,
				ElementIndex:   elemIdx,
				ParagraphIndex: pIdx,
				Text:           txt,
			})
		}
		pIdx++
	}
	check(ch.Title)
	check(ch.CategoryAxis.Title)
	check(ch.ValueAxis.Title)
	if ch.SecondaryValueAxis != nil {
		check(ch.SecondaryValueAxis.Title)
	}
	for _, s := range ch.Series {
		check(s.Name)
		for _, cat := range s.Categories {
			check(cat)
		}
	}
}

// pptxParagraphPlainText 拼接单个幻灯片段落内全部Run的纯文本
// 入参: p 幻灯片段落模型
// 返回: string 拼接后的纯文本
func pptxParagraphPlainText(p SlideParagraph) string {
	var sb strings.Builder
	for _, r := range p.Runs {
		sb.WriteString(r.Text)
	}
	return sb.String()
}

// pptxFindElementText 递归在形状、文本框、表格单元格、SmartArt与组合子元素中查找匹配文本片段
// 入参: el 待搜索幻灯片元素指针, query 搜索关键字, slideIdx 0基幻灯片索引, elemIdx 0基元素索引, out 追加命中结果的切片指针
func pptxFindElementText(el *SlideElement, query string, slideIdx, elemIdx int, out *[]SlideTextMatch) {
	if el == nil || query == "" {
		return
	}
	for pi, para := range el.Paragraphs {
		plain := pptxParagraphPlainText(para)
		if plain != "" && strings.Contains(plain, query) {
			*out = append(*out, SlideTextMatch{
				SlideIndex:     slideIdx,
				ElementIndex:   elemIdx,
				ParagraphIndex: pi,
				Text:           plain,
			})
		}
	}
	if el.SmartArt != nil {
		saText := extractSmartArtText(el.SmartArt)
		if saText != "" {
			for pi, line := range strings.Split(saText, "\n") {
				if line != "" && strings.Contains(line, query) {
					*out = append(*out, SlideTextMatch{
						SlideIndex:     slideIdx,
						ElementIndex:   elemIdx,
						ParagraphIndex: pi,
						Text:           line,
					})
				}
			}
		}
	}
	if el.Chart != nil {
		pptxFindChartText(el.Chart, query, slideIdx, elemIdx, out)
	}
	if el.Table != nil {
		for r := range el.Table.Rows {
			for c := range el.Table.Rows[r] {
				cell := &el.Table.Rows[r][c]
				if cell.Merged {
					continue
				}
				if len(cell.Paragraphs) > 0 {
					for pi, para := range cell.Paragraphs {
						plain := pptxParagraphPlainText(para)
						if plain != "" && strings.Contains(plain, query) {
							*out = append(*out, SlideTextMatch{
								SlideIndex:     slideIdx,
								ElementIndex:   elemIdx,
								ParagraphIndex: pi,
								Text:           plain,
							})
						}
					}
				} else if cell.Text != "" && strings.Contains(cell.Text, query) {
					*out = append(*out, SlideTextMatch{
						SlideIndex:     slideIdx,
						ElementIndex:   elemIdx,
						ParagraphIndex: 0,
						Text:           cell.Text,
					})
				}
			}
		}
	}
	for i := range el.Children {
		pptxFindElementText(&el.Children[i], query, slideIdx, elemIdx, out)
	}
}

// pptxFindSlideText 在单张幻灯片全部元素与演讲者备注中查找匹配文本片段
// 入参: s 待搜索幻灯片指针, slideIdx 0基幻灯片索引, query 搜索关键字, out 追加命中结果的切片指针
func pptxFindSlideText(s *Slide, slideIdx int, query string, out *[]SlideTextMatch) {
	if s == nil || query == "" {
		return
	}
	for ei, el := range s.Elements {
		if el != nil {
			pptxFindElementText(el, query, slideIdx, ei, out)
		}
	}
	if len(s.NotesParagraphs) > 0 {
		for pi, para := range s.NotesParagraphs {
			plain := pptxParagraphPlainText(para)
			if plain != "" && strings.Contains(plain, query) {
				*out = append(*out, SlideTextMatch{
					SlideIndex:     slideIdx,
					ElementIndex:   -1,
					ParagraphIndex: pi,
					Text:           plain,
				})
			}
		}
	} else if s.Notes != "" {
		lines := strings.Split(s.Notes, "\n")
		for pi, line := range lines {
			if line != "" && strings.Contains(line, query) {
				*out = append(*out, SlideTextMatch{
					SlideIndex:     slideIdx,
					ElementIndex:   -1,
					ParagraphIndex: pi,
					Text:           line,
				})
			}
		}
	}
}

// pptxReplacePlainTextRegexp 在普通字符串中按正则执行非重叠替换并支持捕获组展开
// 入参: text 待替换原始文本, re 编译后的正则表达式, repl 支持捕获组展开的替换模板
// 返回: string 替换后的文本, int 替换命中次数
func pptxReplacePlainTextRegexp(text string, re *regexp.Regexp, repl string) (string, int) {
	if text == "" || re == nil {
		return text, 0
	}
	var sb strings.Builder
	count := 0
	lastCopy := 0
	searchFrom := 0
	for searchFrom <= len(text) {
		sub := re.FindStringSubmatchIndex(text[searchFrom:])
		if len(sub) < 2 {
			break
		}
		shifted := make([]int, len(sub))
		for i, v := range sub {
			if v >= 0 {
				shifted[i] = v + searchFrom
			} else {
				shifted[i] = -1
			}
		}
		matchStart := shifted[0]
		matchEnd := shifted[1]
		if matchEnd == matchStart {
			if searchFrom >= len(text) {
				break
			}
			_, sz := utf8.DecodeRuneInString(text[searchFrom:])
			searchFrom += max(sz, 1)
			continue
		}
		if count == 0 {
			sb.Grow(len(text))
		}
		sb.WriteString(text[lastCopy:matchStart])
		sb.Write(re.ExpandString(nil, repl, text, shifted))
		count++
		lastCopy = matchEnd
		searchFrom = matchEnd
	}
	if count == 0 {
		return text, 0
	}
	sb.WriteString(text[lastCopy:])
	return sb.String(), count
}

// pptxReplaceParagraphRunsRegexp 对段落内多个Run执行跨Run边界正则替换并保留首Run字符格式
// 入参: runs 段落原始文本片段切片, re 编译后的正则表达式, repl 支持捕获组展开的替换模板
// 返回: []SlideRun 替换后的文本片段切片, int 替换命中次数
func pptxReplaceParagraphRunsRegexp(runs []SlideRun, re *regexp.Regexp, repl string) ([]SlideRun, int) {
	if len(runs) == 0 || re == nil {
		return runs, 0
	}
	type runSpan struct {
		idx   int
		start int
		end   int
	}
	var fullBuf strings.Builder
	spans := make([]runSpan, 0, len(runs))
	for i, r := range runs {
		st := fullBuf.Len()
		fullBuf.WriteString(r.Text)
		spans = append(spans, runSpan{idx: i, start: st, end: fullBuf.Len()})
	}
	full := fullBuf.String()
	if full == "" {
		return runs, 0
	}
	findRunIdx := func(bytePos int) int {
		lo, hi := 0, len(spans)-1
		for lo <= hi {
			mid := (lo + hi) / 2
			if bytePos < spans[mid].start {
				hi = mid - 1
			} else if bytePos >= spans[mid].end {
				lo = mid + 1
			} else {
				return spans[mid].idx
			}
		}
		return 0
	}
	type piece struct {
		runIdx int
		text   string
	}
	var pieces []piece
	appendSliceRange := func(a, b int) {
		for a < b {
			ri := findRunIdx(a)
			end := spans[ri].end
			if end > b {
				end = b
			}
			if end > a {
				pieces = append(pieces, piece{runIdx: ri, text: full[a:end]})
				a = end
			} else {
				a++
			}
		}
	}
	count := 0
	lastCopy := 0
	searchFrom := 0
	for searchFrom <= len(full) {
		sub := re.FindStringSubmatchIndex(full[searchFrom:])
		if len(sub) < 2 {
			break
		}
		shifted := make([]int, len(sub))
		for i, v := range sub {
			if v >= 0 {
				shifted[i] = v + searchFrom
			} else {
				shifted[i] = -1
			}
		}
		matchStart := shifted[0]
		matchEnd := shifted[1]
		if matchEnd == matchStart {
			if searchFrom >= len(full) {
				break
			}
			_, sz := utf8.DecodeRuneInString(full[searchFrom:])
			searchFrom += max(sz, 1)
			continue
		}
		if matchStart > lastCopy {
			appendSliceRange(lastCopy, matchStart)
		}
		ri := findRunIdx(matchStart)
		if val := string(re.ExpandString(nil, repl, full, shifted)); val != "" {
			pieces = append(pieces, piece{runIdx: ri, text: val})
		}
		count++
		lastCopy = matchEnd
		searchFrom = matchEnd
	}
	if count == 0 {
		return runs, 0
	}
	if lastCopy < len(full) {
		appendSliceRange(lastCopy, len(full))
	}
	merged := make([]SlideRun, 0, len(pieces))
	mergedSrc := make([]int, 0, len(pieces))
	for _, pc := range pieces {
		if len(merged) > 0 && mergedSrc[len(mergedSrc)-1] == pc.runIdx {
			merged[len(merged)-1].Text += pc.text
			continue
		}
		r := runs[pc.runIdx]
		r.Text = pc.text
		merged = append(merged, r)
		mergedSrc = append(mergedSrc, pc.runIdx)
	}
	if len(merged) == 0 && len(runs) > 0 {
		empty := runs[0]
		empty.Text = ""
		merged = append(merged, empty)
	}
	return merged, count
}

// pptxReplaceParagraphsRegexp 对段落切片执行跨Run正则替换并返回累计替换次数
// 入参: paras 待替换段落切片, re 编译后的正则表达式, repl 支持捕获组展开的替换模板
// 返回: int 累计替换次数
func pptxReplaceParagraphsRegexp(paras []SlideParagraph, re *regexp.Regexp, repl string) int {
	total := 0
	for i := range paras {
		newRuns, n := pptxReplaceParagraphRunsRegexp(paras[i].Runs, re, repl)
		if n > 0 {
			paras[i].Runs = newRuns
			total += n
		}
	}
	return total
}

// pptxReplaceElementRegexp 递归对形状、文本框、表格单元格、SmartArt与组合子元素执行正则文本替换
// 入参: el 待替换幻灯片元素指针, re 编译后的正则表达式, repl 支持捕获组展开的替换模板
// 返回: int 累计替换次数
func pptxReplaceElementRegexp(el *SlideElement, re *regexp.Regexp, repl string) int {
	if el == nil || re == nil {
		return 0
	}
	total := 0
	if len(el.Paragraphs) > 0 {
		total += pptxReplaceParagraphsRegexp(el.Paragraphs, re, repl)
	}
	if el.SmartArt != nil {
		saText := extractSmartArtText(el.SmartArt)
		if saText != "" {
			repMap := make(map[string]string)
			for _, line := range strings.Split(saText, "\n") {
				if line == "" {
					continue
				}
				repLine, n := pptxReplacePlainTextRegexp(line, re, repl)
				if n > 0 && repLine != line {
					repMap[line] = repLine
				}
			}
			if len(repMap) > 0 {
				total += replaceSmartArtText(el.SmartArt, repMap)
			}
		}
	}
	if el.Chart != nil {
		total += pptxReplaceChartRegexp(el.Chart, re, repl)
	}
	if el.Table != nil {
		for r := range el.Table.Rows {
			for c := range el.Table.Rows[r] {
				cell := &el.Table.Rows[r][c]
				if cell.Merged {
					continue
				}
				if len(cell.Paragraphs) > 0 {
					n := pptxReplaceParagraphsRegexp(cell.Paragraphs, re, repl)
					if n > 0 {
						cell.Text = pptxParagraphsPlainText(cell.Paragraphs)
						total += n
					}
				} else if cell.Text != "" {
					rep, n := pptxReplacePlainTextRegexp(cell.Text, re, repl)
					if n > 0 {
						cell.Text = rep
						total += n
					}
				}
			}
		}
	}
	for i := range el.Children {
		total += pptxReplaceElementRegexp(&el.Children[i], re, repl)
	}
	return total
}

// pptxPatchNotesBodyInRawXML 在原始备注页XML中仅替换body占位符的段落内容并保留原备注页版式、缩略图、页码与图形
// 入参: rawXML 原始notesSlide XML字节, parasXML 新生成的<a:p>段落XML字节
// 返回: []byte 原位替换后的notesSlide XML字节, bool 是否成功找到并替换body占位符
func pptxPatchNotesBodyInRawXML(rawXML, parasXML []byte) ([]byte, bool) {
	if len(rawXML) == 0 {
		return nil, false
	}
	sc := newXMLScanner(rawXML)
	spDepth := 0
	inSP := false
	isBodySP := false
	inTxBody := false
	txBodyDepth := 0
	insertStart := -1
	insertEnd := -1
	for sc.next() {
		switch sc.kind {
		case xmlStart:
			if !inSP && sc.isLocal("sp") {
				inSP = true
				spDepth = 1
				isBodySP = false
				inTxBody = false
				txBodyDepth = 0
				continue
			}
			if inSP {
				spDepth++
				if sc.isLocal("ph") {
					phType := strings.ToLower(strings.TrimSpace(sc.attrValue("type")))
					if phType == "body" {
						isBodySP = true
					}
				} else if isBodySP && !inTxBody && sc.isLocal("txBody") {
					inTxBody = true
					txBodyDepth = 1
					insertStart = sc.pos
				} else if inTxBody {
					txBodyDepth++
					if txBodyDepth == 2 && sc.isLocal("p") && insertStart < 0 {
						insertStart = sc.tagStart
					}
				}
			}
		case xmlSelfClose:
			if inSP {
				if sc.isLocal("ph") {
					phType := strings.ToLower(strings.TrimSpace(sc.attrValue("type")))
					if phType == "body" {
						isBodySP = true
					}
				} else if inTxBody && txBodyDepth == 1 {
					if sc.isLocal("bodyPr") || sc.isLocal("lstStyle") {
						insertStart = sc.pos
					}
				}
			}
		case xmlEnd:
			if inSP {
				if inTxBody {
					if txBodyDepth == 2 && (sc.isLocal("bodyPr") || sc.isLocal("lstStyle")) {
						insertStart = sc.pos
					}
					txBodyDepth--
					if txBodyDepth == 0 && sc.isLocal("txBody") {
						insertEnd = sc.tagStart
						inTxBody = false
					}
				}
				spDepth--
				if spDepth == 0 {
					inSP = false
					if isBodySP && insertStart >= 0 && insertEnd >= insertStart {
						out := make([]byte, 0, len(rawXML)-(insertEnd-insertStart)+len(parasXML))
						out = append(out, rawXML[:insertStart]...)
						out = append(out, parasXML...)
						out = append(out, rawXML[insertEnd:]...)
						return out, true
					}
				}
			}
		}
	}
	return nil, false
}

// pptxBuildNotesSlideXMLRich 构造支持原版式保真、富文本段落与超链接的ppt/notesSlides/notesSlideN.xml备注部件字节切片
// 入参: notes 演讲者备注纯文本, paras 演讲者备注富文本段落列表, notesSnap 解析时备注纯文本快照, notesRawXML 源备注页原始XML, notesRawRels 源备注页原始关系列表, notesSrcPart 源备注页部件路径, addLink 注册备注超链接回调, addSound 注册备注动作音效回调, addNotesRawRel 重映射原备注图形关系回调
// 返回: []byte notesSlideN.xml字节切片
func pptxBuildNotesSlideXMLRich(notes string, paras []SlideParagraph, notesSnap string, notesRawXML []byte, notesRawRels []opcRel, notesSrcPart string, addLink func(string) string, addSound func([]byte, string) (string, bool), addNotesRawRel func(string, opcRel) string) []byte {
	useRich := len(paras) > 0 && (notes == "" || notes == notesSnap || pptxParagraphsPlainText(paras) == notes)
	parasBuf := make([]byte, 0, 128+len(notes)*2+len(paras)*128)
	if useRich {
		parasBuf = pptxAppendParagraphsXML(parasBuf, paras, addLink, nil, addSound)
	} else {
		lines := strings.Split(notes, "\n")
		for _, line := range lines {
			parasBuf = append(parasBuf, `<a:p>`...)
			if line != "" {
				parasBuf = append(parasBuf, `<a:r><a:rPr dirty="0"/><a:t>`...)
				parasBuf = appendXMLEscaped(parasBuf, line)
				parasBuf = append(parasBuf, `</a:t></a:r>`...)
			}
			parasBuf = append(parasBuf, `<a:endParaRPr/></a:p>`...)
		}
	}
	if len(notesRawXML) > 0 {
		raw := bytes.Clone(notesRawXML)
		if len(notesRawRels) > 0 && addNotesRawRel != nil {
			ridMap := make(map[string]string)
			for _, r := range notesRawRels {
				if r.ID == "" {
					continue
				}
				if pptxRelMatches(r.Type, pptxRelTypeSlide, "/slide") || pptxRelMatches(r.Type, pptxRelTypeNotesMaster, "/notesMaster") || pptxRelMatches(r.Type, relTypeHyperlink, "/hyperlink") {
					continue
				}
				ridMap[r.ID] = addNotesRawRel(notesSrcPart, r)
			}
			if len(ridMap) > 0 {
				raw = pptxRewriteRawGraphicXML(raw, 0, ridMap)
			}
		}
		if patched, ok := pptxPatchNotesBodyInRawXML(raw, parasBuf); ok {
			return patched
		}
	}
	buf := make([]byte, 0, 768+len(parasBuf))
	buf = append(buf, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><p:notes xmlns:a="`...)
	buf = append(buf, pptxNSA...)
	buf = append(buf, `" xmlns:r="`...)
	buf = append(buf, pptxNSR...)
	buf = append(buf, `" xmlns:p="`...)
	buf = append(buf, pptxNSP...)
	buf = append(buf, `"><p:cSld><p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr><p:sp><p:nvSpPr><p:cNvPr id="2" name="Slide Image Placeholder 1"/><p:cNvSpPr><a:spLocks noGrp="1" noRot="1" noChangeAspect="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldImg"/></p:nvPr></p:nvSpPr><p:spPr/></p:sp><p:sp><p:nvSpPr><p:cNvPr id="3" name="Notes Placeholder 2"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/>`...)
	buf = append(buf, parasBuf...)
	return append(buf, `</p:txBody></p:sp><p:sp><p:nvSpPr><p:cNvPr id="4" name="Slide Number Placeholder 3"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr><p:nvPr><p:ph type="sldNum" sz="quarter" idx="10"/></p:nvPr></p:nvSpPr><p:spPr/><p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:fld id="{00000000-0000-0000-0000-000000000001}" type="slidenum"><a:rPr smtClean="0"/><a:t>‹#›</a:t></a:fld><a:endParaRPr/></a:p></p:txBody></p:sp></p:spTree></p:cSld></p:notes>`...)
}

// pptxFindElementByNameInSlice 在元素值切片中递归按名称查找匹配元素指针
// 入参: elems 元素值切片, name 目标元素名称
// 返回: *SlideElement 匹配元素指针，未找到返回nil
func pptxFindElementByNameInSlice(elems []SlideElement, name string) *SlideElement {
	for i := range elems {
		if elems[i].Name == name {
			return &elems[i]
		}
		if len(elems[i].Children) > 0 {
			if found := pptxFindElementByNameInSlice(elems[i].Children, name); found != nil {
				return found
			}
		}
	}
	return nil
}

// pptxApplyReplaceImage 将指定图片或音视频封面元素的图像字节与格式替换为新图像
// 入参: el 目标图像或媒体元素指针, imgData 新图像字节数据, format 图像格式或扩展名
// 返回: error 参数非法错误
func pptxApplyReplaceImage(el *SlideElement, imgData []byte, format string) error {
	if el == nil || len(imgData) == 0 {
		return ErrNilArgument
	}
	detExt, _ := detectMediaExtAndMIME(imgData, format)
	if detExt == "" {
		detExt = "png"
	}
	cp := bytes.Clone(imgData)
	if el.Kind == "media" && el.Media != nil {
		el.Media.PosterData = bytes.Clone(cp)
		el.Media.PosterFormat = detExt
	}
	el.ImageData = cp
	el.ImageFormat = detExt
	if detExt == "svg" {
		el.SVGData = bytes.Clone(cp)
	} else {
		el.SVGData = nil
	}
	return nil
}

// pptxMatchLayoutPartPath 按版式名称或类型在多母版列表中查找对应版式部件路径
// 入参: masters 母版模型列表, layoutName 目标版式名称或类型
// 返回: string 匹配的版式部件路径，未找到返回空串
func pptxMatchLayoutPartPath(masters []*SlideMaster, layoutName string) string {
	if layoutName == "" || len(masters) == 0 {
		return ""
	}
	for _, m := range masters {
		if m == nil {
			continue
		}
		for _, ly := range m.Layouts {
			if ly != nil && ly.Name == layoutName && ly.partPath != "" {
				return ly.partPath
			}
		}
	}
	for _, m := range masters {
		if m == nil {
			continue
		}
		for _, ly := range m.Layouts {
			if ly != nil && (strings.EqualFold(ly.Name, layoutName) || strings.EqualFold(ly.Type, layoutName)) && ly.partPath != "" {
				return ly.partPath
			}
		}
	}
	return ""
}

// pptxFirstLayoutPartPath 返回多母版列表中首个可用版式部件路径
// 入参: masters 母版模型列表
// 返回: string 首个可用版式部件路径，无可用项返回空串
func pptxFirstLayoutPartPath(masters []*SlideMaster) string {
	for _, m := range masters {
		if m == nil {
			continue
		}
		for _, ly := range m.Layouts {
			if ly != nil && ly.partPath != "" {
				return ly.partPath
			}
		}
	}
	return ""
}

// pptxSeedCommentAuthorsFromPkg 将源包已有传统与现代批注作者表预加载到写出上下文以保障未修改页批注作者ID持续有效
// 入参: ctx PPTX写出状态, srcPkg 源OPC容器包, presPart 演示文稿主部件路径
// 返回: string 源传统批注作者部件路径, string 源现代批注作者部件路径
func pptxSeedCommentAuthorsFromPkg(ctx *pptxWriteContext, srcPkg *opcPackage, presPart string) (string, string) {
	if ctx == nil || srcPkg == nil {
		return "", ""
	}
	legacyPath := pptxFindRelBySuffix(srcPkg, presPart, pptxRelTypeCommentAuthors, "/commentAuthors")
	if legacyPath == "" && srcPkg.hasPart("ppt/commentAuthors.xml") {
		legacyPath = "ppt/commentAuthors.xml"
	}
	if legacyPath != "" {
		if data, err := srcPkg.readPart(legacyPath); err == nil && len(data) > 0 {
			sc := newXMLScanner(data)
			for sc.next() {
				if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("cmAuthor") {
					idVal, ok := parseIntBytes(attrOrEmpty(sc, "id"))
					if !ok {
						continue
					}
					numID := int(idVal)
					name := sc.attrValue("name")
					initials := sc.attrValue("initials")
					if initials == "" {
						initials = pptxAuthorInitials(name)
					}
					if name != "" {
						if _, exists := ctx.legacyAuthorIdx[name]; !exists {
							ctx.legacyAuthorIdx[name] = numID
						}
					}
					ctx.legacyAuthors = append(ctx.legacyAuthors, pptxCommentAuthorEntry{
						numID:    numID,
						name:     name,
						initials: initials,
					})
					if numID+1 > ctx.nextLegacyAuthorID {
						ctx.nextLegacyAuthorID = numID + 1
					}
				}
			}
		}
	}
	modernPath := pptxFindRelBySuffix(srcPkg, presPart, pptxRelTypeModernAuthors, "/authors")
	if modernPath == "" && srcPkg.hasPart("ppt/authors.xml") {
		modernPath = "ppt/authors.xml"
	}
	if modernPath != "" {
		if data, err := srcPkg.readPart(modernPath); err == nil && len(data) > 0 {
			sc := newXMLScanner(data)
			for sc.next() {
				if (sc.kind == xmlStart || sc.kind == xmlSelfClose) && sc.isLocal("author") {
					aid := sc.attrValue("id")
					name := sc.attrValue("name")
					initials := sc.attrValue("initials")
					if aid == "" {
						continue
					}
					if initials == "" {
						initials = pptxAuthorInitials(name)
					}
					if name != "" {
						if _, exists := ctx.modernAuthorIDs[name]; !exists {
							ctx.modernAuthorIDs[name] = aid
						}
					}
					ctx.modernAuthors = append(ctx.modernAuthors, pptxCommentAuthorEntry{
						id:       aid,
						name:     name,
						initials: initials,
					})
				}
			}
		}
	}
	return legacyPath, modernPath
}

// pptxScanOrigPresentationMeta 解析源包presentation.xml中的幻灯片ID映射、页面尺寸、起始页码与修改保护配置
// 入参: srcPkg 源OPC容器包, presPart 演示文稿主部件路径
// 返回: pptxOrigPresMeta 源演示文稿元数据快照
func pptxScanOrigPresentationMeta(srcPkg *opcPackage, presPart string) pptxOrigPresMeta {
	meta := pptxOrigPresMeta{
		slidesByNorm:  make(map[string]pptxOrigSlideMeta),
		maxSlideID:    255,
		width:         pptxDefaultWidthPt,
		height:        pptxDefaultHeightPt,
		notesWidth:    pptxDefaultNotesWidthPt,
		notesHeight:   pptxDefaultNotesHeightPt,
		firstSlideNum: 1,
	}
	if srcPkg == nil || presPart == "" {
		return meta
	}
	data, err := srcPkg.readPart(presPart)
	if err != nil || len(data) == 0 {
		return meta
	}
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart && sc.kind != xmlSelfClose {
			continue
		}
		switch string(sc.local) {
		case "presentation":
			if fsn, ok := parseIntBytes(attrOrEmpty(sc, "firstSlideNum")); ok && fsn >= 0 {
				meta.firstSlideNum = int(fsn)
			}
		case "sldSz":
			if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok && cx > 0 {
				meta.width = emuToPt(cx)
			}
			if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok && cy > 0 {
				meta.height = emuToPt(cy)
			}
			meta.sizeType = sc.attrValue("type")
		case "notesSz":
			if cx, ok := parseFloatBytes(attrOrEmpty(sc, "cx")); ok && cx > 0 {
				meta.notesWidth = emuToPt(cx)
			}
			if cy, ok := parseFloatBytes(attrOrEmpty(sc, "cy")); ok && cy > 0 {
				meta.notesHeight = emuToPt(cy)
			}
		case "sldId":
			sid, _ := parseIntBytes(attrOrEmpty(sc, "id"))
			if sid > meta.maxSlideID {
				meta.maxSlideID = sid
			}
			if rid := pptxAttrRID(sc); rid != "" {
				if target, ok := srcPkg.resolveRel(presPart, rid); ok && target != "" {
					exact := pptxExactPartPath(srcPkg, target)
					meta.slidesByNorm[normalizeOPCPartName(exact)] = pptxOrigSlideMeta{
						id:  sid,
						rid: rid,
					}
				}
			}
		case "modifyVerifier":
			meta.prot = pptxParseModifyVerifier(sc)
		}
	}
	return meta
}

// pptxEmbeddedFontsMatchOrig 比较当前Presentation.EmbeddedFonts与源包内嵌字体列表是否完全一致
// 入参: srcPkg 源OPC容器包, presPart 演示文稿主部件路径, cur 当前模型的内嵌字体列表
// 返回: bool 是否与源包内嵌字体完全一致
func pptxEmbeddedFontsMatchOrig(srcPkg *opcPackage, presPart string, cur []PresentationEmbeddedFont) bool {
	if srcPkg == nil || presPart == "" {
		return len(cur) == 0
	}
	data, err := srcPkg.readPart(presPart)
	if err != nil || len(data) == 0 {
		return len(cur) == 0
	}
	var orig []PresentationEmbeddedFont
	sc := newXMLScanner(data)
	for sc.next() {
		if sc.kind != xmlStart || !sc.isLocal("embeddedFont") {
			continue
		}
		family := ""
		depth := 1
		type fontRef struct {
			style string
			rid   string
		}
		var refs []fontRef
		for depth > 0 && sc.next() {
			switch sc.kind {
			case xmlStart, xmlSelfClose:
				if depth == 1 {
					switch string(sc.local) {
					case "font":
						family = sc.attrValue("typeface")
					case "regular", "bold", "italic", "boldItalic":
						if rid := pptxAttrRID(sc); rid != "" {
							refs = append(refs, fontRef{style: string(sc.local), rid: rid})
						}
					}
				}
				if sc.kind == xmlStart {
					depth++
				}
			case xmlEnd:
				depth--
			}
		}
		for _, ref := range refs {
			target, ok := srcPkg.resolveRel(presPart, ref.rid)
			if !ok || target == "" {
				continue
			}
			fb, rerr := srcPkg.readPart(target)
			if rerr != nil || len(fb) == 0 {
				continue
			}
			orig = append(orig, PresentationEmbeddedFont{
				Family: family,
				Style:  ref.style,
				Data:   fb,
			})
		}
	}
	if len(orig) != len(cur) {
		return false
	}
	for i := range orig {
		if orig[i].Family != cur[i].Family || !strings.EqualFold(orig[i].Style, cur[i].Style) || !bytes.Equal(orig[i].Data, cur[i].Data) {
			return false
		}
	}
	return true
}

// pptxProtectionEqual 判断两个修改保护配置是否语义等价
// 入参: a 源保护配置指针, b 目标保护配置指针
// 返回: bool 两者是否等价
func pptxProtectionEqual(a, b *PresentationProtection) bool {
	if a == nil && b == nil {
		return true
	}
	if a == nil || b == nil {
		return false
	}
	if len(b.Password) > 0 || len(a.Password) > 0 {
		return false
	}
	return strings.EqualFold(a.Hash.Algorithm, b.Hash.Algorithm) &&
		a.Hash.SpinCount == b.Hash.SpinCount &&
		a.Hash.LegacyXOR == b.Hash.LegacyXOR &&
		bytes.Equal(a.Hash.Salt, b.Hash.Salt) &&
		bytes.Equal(a.Hash.Hash, b.Hash.Hash)
}

// pptxPatchRootTagAttrs 精准更新或删除XML根起始标签上的指定属性并完整保留其余命名空间与属性
// 入参: openTag 原始起始标签字节切片, setAttrs 待更新或新增属性映射, delAttrs 待删除属性名集合
// 返回: []byte 修补后的起始标签字节切片
func pptxPatchRootTagAttrs(openTag []byte, setAttrs map[string]string, delAttrs map[string]bool) []byte {
	sc := newXMLScanner(openTag)
	if !sc.next() || (sc.kind != xmlStart && sc.kind != xmlSelfClose) {
		return openTag
	}
	buf := make([]byte, 0, len(openTag)+64)
	buf = append(buf, '<')
	buf = append(buf, sc.rawName...)
	written := make(map[string]bool, len(setAttrs))
	for _, attr := range sc.attrs {
		name := string(attr.name)
		if delAttrs[name] {
			continue
		}
		val := decodeXMLText(attr.value)
		if nv, ok := setAttrs[name]; ok {
			val = nv
			written[name] = true
		}
		buf = append(buf, ' ')
		buf = append(buf, name...)
		buf = append(buf, `="`...)
		buf = appendXMLEscaped(buf, val)
		buf = append(buf, '"')
	}
	keys := make([]string, 0, len(setAttrs))
	for k := range setAttrs {
		if !written[k] && !delAttrs[k] {
			keys = append(keys, k)
		}
	}
	sort.Strings(keys)
	for _, k := range keys {
		buf = append(buf, ' ')
		buf = append(buf, k...)
		buf = append(buf, `="`...)
		buf = appendXMLEscaped(buf, setAttrs[k])
		buf = append(buf, '"')
	}
	if sc.kind == xmlSelfClose {
		return append(buf, "/>"...)
	}
	return append(buf, '>')
}

// pptxPatchExtLstSection 在<p:extLst>内部精确替换、插入或删除p14:sectionLst扩展并完整保留其他无关扩展节点
// 入参: extLstBytes 原始<p:extLst>...</p:extLst>字节切片, pfx 主命名空间前缀, secExtXML 新分节扩展节点（空则删除）
// 返回: []byte 更新后的<p:extLst>字节切片（若为空则返回nil）
func pptxPatchExtLstSection(extLstBytes []byte, pfx string, secExtXML []byte) []byte {
	if len(extLstBytes) == 0 {
		if len(secExtXML) == 0 {
			return nil
		}
		buf := make([]byte, 0, len(secExtXML)+32)
		buf = append(buf, '<')
		buf = append(buf, pfx...)
		buf = append(buf, "extLst>"...)
		buf = append(buf, secExtXML...)
		buf = append(buf, "</"...)
		buf = append(buf, pfx...)
		return append(buf, "extLst>"...)
	}
	sc := newXMLScanner(extLstBytes)
	depth := 0
	extLstClose := -1
	secStart, secEnd := -1, -1
	inSecExt := false
	otherExtCount := 0
	for sc.next() {
		switch sc.kind {
		case xmlStart:
			depth++
			if depth == 2 && sc.isLocal("ext") {
				if strings.EqualFold(sc.attrValue("uri"), pptxSectionLstExtURI) {
					secStart = sc.tagStart
					inSecExt = true
				} else {
					otherExtCount++
				}
			}
		case xmlSelfClose:
			if depth == 1 && sc.isLocal("ext") {
				if strings.EqualFold(sc.attrValue("uri"), pptxSectionLstExtURI) {
					secStart = sc.tagStart
					secEnd = sc.pos
				} else {
					otherExtCount++
				}
			}
		case xmlEnd:
			if depth == 2 && inSecExt && sc.isLocal("ext") {
				secEnd = sc.pos
				inSecExt = false
			} else if depth == 1 && sc.isLocal("extLst") {
				extLstClose = sc.tagStart
			}
			depth--
		}
	}
	if secStart >= 0 && secEnd > secStart {
		if len(secExtXML) == 0 && otherExtCount == 0 {
			return nil
		}
		out := make([]byte, 0, len(extLstBytes)-(secEnd-secStart)+len(secExtXML))
		out = append(out, extLstBytes[:secStart]...)
		out = append(out, secExtXML...)
		out = append(out, extLstBytes[secEnd:]...)
		return out
	}
	if len(secExtXML) == 0 {
		return extLstBytes
	}
	if extLstClose < 0 {
		return extLstBytes
	}
	out := make([]byte, 0, len(extLstBytes)+len(secExtXML))
	out = append(out, extLstBytes[:extLstClose]...)
	out = append(out, secExtXML...)
	out = append(out, extLstBytes[extLstClose:]...)
	return out
}

// pptxPatchPresentationXML 基于xmlScanner对源ppt/presentation.xml执行增量补丁并同步更新母版列表、备注/讲义母版、分节、自定义放映、尺寸、内嵌字体与修改保护
// 入参: orig 源presentation.xml原始字节, spec 增量补丁规格
// 返回: []byte 增量补丁后的presentation.xml字节, bool 是否成功完成补丁
func pptxPatchPresentationXML(orig []byte, spec pptxPresPatchSpec) ([]byte, bool) {
	if len(orig) == 0 {
		return nil, false
	}
	type xmlSpan struct {
		start int
		end   int
		found bool
	}
	rootStart, rootEnd, rootCloseStart := -1, -1, -1
	pfx := "p:"
	spans := make(map[string]xmlSpan)
	sc := newXMLScanner(orig)
	depth := 0
	var curTopName string
	curTopStart := -1
	for sc.next() {
		switch sc.kind {
		case xmlStart:
			if depth == 0 && sc.isLocal("presentation") {
				rootStart = sc.tagStart
				rootEnd = sc.pos
				raw := string(sc.rawName)
				if ci := strings.IndexByte(raw, ':'); ci >= 0 {
					pfx = raw[:ci+1]
				} else {
					pfx = ""
				}
			} else if depth == 1 && rootStart >= 0 {
				curTopName = string(sc.local)
				curTopStart = sc.tagStart
			}
			depth++
		case xmlSelfClose:
			if depth == 0 && sc.isLocal("presentation") {
				return nil, false
			}
			if depth == 1 && rootStart >= 0 {
				nm := string(sc.local)
				if _, exists := spans[nm]; !exists {
					spans[nm] = xmlSpan{start: sc.tagStart, end: sc.pos, found: true}
				}
			}
		case xmlEnd:
			depth--
			if depth == 1 && curTopStart >= 0 && curTopName != "" {
				if _, exists := spans[curTopName]; !exists {
					spans[curTopName] = xmlSpan{start: curTopStart, end: sc.pos, found: true}
				}
				curTopName = ""
				curTopStart = -1
			} else if depth == 0 && rootStart >= 0 && sc.isLocal("presentation") {
				rootCloseStart = sc.tagStart
			}
		}
	}
	if rootStart < 0 || rootEnd < 0 || rootCloseStart < rootEnd {
		return nil, false
	}
	type patchOp struct {
		start int
		end   int
		order int
		repl  []byte
	}
	var patches []patchOp
	addPatch := func(start, end, order int, repl []byte) {
		patches = append(patches, patchOp{start: start, end: end, order: order, repl: repl})
	}
	setAttrs := make(map[string]string)
	delAttrs := make(map[string]bool)
	if spec.updateFirstNum {
		if spec.firstSlideNum > 1 {
			setAttrs["firstSlideNum"] = strconv.Itoa(spec.firstSlideNum)
		} else {
			delAttrs["firstSlideNum"] = true
		}
	}
	if spec.updateEmbFonts {
		if len(spec.embeddedFontXML) > 0 {
			setAttrs["embedTrueTypeFonts"] = "1"
		} else {
			delAttrs["embedTrueTypeFonts"] = true
		}
	}
	if len(setAttrs) > 0 || len(delAttrs) > 0 {
		addPatch(rootStart, rootEnd, 0, pptxPatchRootTagAttrs(orig[rootStart:rootEnd], setAttrs, delAttrs))
	}
	insertAfterAny := func(names ...string) int {
		for _, nm := range names {
			if sp, ok := spans[nm]; ok && sp.found {
				return sp.end
			}
		}
		return rootEnd
	}
	insertBeforeAny := func(names ...string) int {
		for _, nm := range names {
			if sp, ok := spans[nm]; ok && sp.found {
				return sp.start
			}
		}
		return rootCloseStart
	}
	if spec.updateMasters && len(spec.masterRelIDs) > 0 {
		b := make([]byte, 0, 64+len(spec.masterRelIDs)*48)
		b = append(b, '<')
		b = append(b, pfx...)
		b = append(b, "sldMasterIdLst>"...)
		for i, mrid := range spec.masterRelIDs {
			b = append(b, '<')
			b = append(b, pfx...)
			b = append(b, `sldMasterId id="`...)
			b = strconv.AppendInt(b, int64(2147483648)+int64(i)*1024, 10)
			b = append(b, `" r:id="`...)
			b = appendXMLEscaped(b, mrid)
			b = append(b, `"/>`...)
		}
		b = append(b, "</"...)
		b = append(b, pfx...)
		b = append(b, "sldMasterIdLst>"...)
		if sp, ok := spans["sldMasterIdLst"]; ok && sp.found {
			addPatch(sp.start, sp.end, 1, b)
		} else {
			addPatch(rootEnd, rootEnd, 1, b)
		}
	}
	if spec.updateNotesMaster {
		var b []byte
		if spec.notesMasterRelID != "" {
			b = make([]byte, 0, 96)
			b = append(b, '<')
			b = append(b, pfx...)
			b = append(b, `notesMasterIdLst><`...)
			b = append(b, pfx...)
			b = append(b, `notesMasterId r:id="`...)
			b = appendXMLEscaped(b, spec.notesMasterRelID)
			b = append(b, `"/></`...)
			b = append(b, pfx...)
			b = append(b, "notesMasterIdLst>"...)
		}
		if sp, ok := spans["notesMasterIdLst"]; ok && sp.found {
			addPatch(sp.start, sp.end, 2, b)
		} else if len(b) > 0 {
			pos := insertAfterAny("sldMasterIdLst")
			addPatch(pos, pos, 2, b)
		}
	}
	if spec.updateHandoutMaster {
		var b []byte
		if spec.handoutMasterRelID != "" {
			b = make([]byte, 0, 96)
			b = append(b, '<')
			b = append(b, pfx...)
			b = append(b, `handoutMasterIdLst><`...)
			b = append(b, pfx...)
			b = append(b, `handoutMasterId r:id="`...)
			b = appendXMLEscaped(b, spec.handoutMasterRelID)
			b = append(b, `"/></`...)
			b = append(b, pfx...)
			b = append(b, "handoutMasterIdLst>"...)
		}
		if sp, ok := spans["handoutMasterIdLst"]; ok && sp.found {
			addPatch(sp.start, sp.end, 3, b)
		} else if len(b) > 0 {
			pos := insertAfterAny("notesMasterIdLst", "sldMasterIdLst")
			addPatch(pos, pos, 3, b)
		}
	}
	slideRelIDs := make([]string, len(spec.slideEntries))
	slideIDs := make([]int64, len(spec.slideEntries))
	for i, e := range spec.slideEntries {
		slideRelIDs[i] = e.rid
		slideIDs[i] = e.id
	}
	var sldIdXML []byte
	if len(spec.slideEntries) > 0 {
		b := make([]byte, 0, 64+len(spec.slideEntries)*48)
		b = append(b, '<')
		b = append(b, pfx...)
		b = append(b, "sldIdLst>"...)
		for _, e := range spec.slideEntries {
			b = append(b, '<')
			b = append(b, pfx...)
			b = append(b, `sldId id="`...)
			b = strconv.AppendInt(b, e.id, 10)
			b = append(b, `" r:id="`...)
			b = appendXMLEscaped(b, e.rid)
			b = append(b, `"/>`...)
		}
		b = append(b, "</"...)
		b = append(b, pfx...)
		sldIdXML = append(b, "sldIdLst>"...)
	}
	if sp, ok := spans["sldIdLst"]; ok && sp.found {
		addPatch(sp.start, sp.end, 4, sldIdXML)
	} else if len(sldIdXML) > 0 {
		pos := insertAfterAny("handoutMasterIdLst", "notesMasterIdLst", "sldMasterIdLst")
		addPatch(pos, pos, 4, sldIdXML)
	}
	if spec.updateSize {
		b := make([]byte, 0, 96)
		b = append(b, '<')
		b = append(b, pfx...)
		b = append(b, `sldSz cx="`...)
		b = strconv.AppendInt(b, ptToEMU(spec.width), 10)
		b = append(b, `" cy="`...)
		b = strconv.AppendInt(b, ptToEMU(spec.height), 10)
		if spec.sizeType != "" {
			b = append(b, `" type="`...)
			b = appendXMLEscaped(b, spec.sizeType)
		}
		b = append(b, `"/>`...)
		if sp, ok := spans["sldSz"]; ok && sp.found {
			addPatch(sp.start, sp.end, 5, b)
		} else {
			pos := insertAfterAny("sldIdLst", "handoutMasterIdLst", "notesMasterIdLst", "sldMasterIdLst")
			addPatch(pos, pos, 5, b)
		}
	}
	if spec.updateNotesSize {
		b := make([]byte, 0, 80)
		b = append(b, '<')
		b = append(b, pfx...)
		b = append(b, `notesSz cx="`...)
		b = strconv.AppendInt(b, ptToEMU(spec.notesWidth), 10)
		b = append(b, `" cy="`...)
		b = strconv.AppendInt(b, ptToEMU(spec.notesHeight), 10)
		b = append(b, `"/>`...)
		if sp, ok := spans["notesSz"]; ok && sp.found {
			addPatch(sp.start, sp.end, 6, b)
		} else {
			pos := insertAfterAny("sldSz", "sldIdLst", "handoutMasterIdLst", "notesMasterIdLst", "sldMasterIdLst")
			addPatch(pos, pos, 6, b)
		}
	}
	rePrefix := func(raw []byte) []byte {
		if len(raw) == 0 || pfx == "p:" {
			return raw
		}
		b := bytes.ReplaceAll(raw, []byte("<p:"), []byte("<"+pfx))
		return bytes.ReplaceAll(b, []byte("</p:"), []byte("</"+pfx))
	}
	if spec.updateEmbFonts {
		embXML := rePrefix(spec.embeddedFontXML)
		if sp, ok := spans["embeddedFontLst"]; ok && sp.found {
			addPatch(sp.start, sp.end, 7, embXML)
		} else if len(embXML) > 0 {
			pos := insertBeforeAny("custShowLst", "photoAlbum", "custDataLst", "kinsoku", "defaultTextStyle", "modifyVerifier", "extLst")
			addPatch(pos, pos, 7, embXML)
		}
	}
	if spec.updateCustShows {
		csXML := pptxBuildCustShowLstXML(pfx, spec.customShows, slideRelIDs)
		if sp, ok := spans["custShowLst"]; ok && sp.found {
			addPatch(sp.start, sp.end, 8, csXML)
		} else if len(csXML) > 0 {
			pos := insertBeforeAny("photoAlbum", "custDataLst", "kinsoku", "defaultTextStyle", "modifyVerifier", "extLst")
			addPatch(pos, pos, 8, csXML)
		}
	}
	if spec.updateProt {
		protXML := rePrefix(pptxAppendModifyVerifierXML(nil, spec.prot))
		if sp, ok := spans["modifyVerifier"]; ok && sp.found {
			addPatch(sp.start, sp.end, 9, protXML)
		} else if len(protXML) > 0 {
			pos := insertBeforeAny("extLst")
			addPatch(pos, pos, 9, protXML)
		}
	}
	if spec.updateSections {
		secExt := pptxBuildSectionLstExtXML(pfx, spec.sections, slideIDs)
		if sp, ok := spans["extLst"]; ok && sp.found {
			newExtLst := pptxPatchExtLstSection(orig[sp.start:sp.end], pfx, secExt)
			addPatch(sp.start, sp.end, 10, newExtLst)
		} else if len(secExt) > 0 {
			newExtLst := pptxPatchExtLstSection(nil, pfx, secExt)
			addPatch(rootCloseStart, rootCloseStart, 10, newExtLst)
		}
	}
	sort.Slice(patches, func(i, j int) bool {
		if patches[i].start != patches[j].start {
			return patches[i].start < patches[j].start
		}
		return patches[i].order < patches[j].order
	})
	out := make([]byte, 0, len(orig)+256)
	cursor := 0
	for _, pt := range patches {
		if pt.start < cursor {
			continue
		}
		out = append(out, orig[cursor:pt.start]...)
		out = append(out, pt.repl...)
		cursor = pt.end
	}
	out = append(out, orig[cursor:]...)
	return out, true
}

// pptxWritePresentation 按Context取消信号、OPC增量保真与全特性写出规则将Presentation序列化至目标Writer
// 入参: ctx 取消Context，nil采用Background, p 待写出演示文稿模型, w 目标输出流, opts 可选写出配置项
// 返回: int64 写入字节数, error 参数、取消或写出错误
func pptxWritePresentation(ctx context.Context, p *Presentation, w io.Writer, opts ...WriteOption) (int64, error) {
	if p == nil || w == nil {
		return 0, fmt.Errorf("%w: nil presentation or writer", ErrNilArgument)
	}
	if ctx == nil {
		ctx = context.Background()
	}
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	cfg := applyWriteOptions(opts)
	wPt := p.Width
	if wPt <= 0 {
		wPt = pptxDefaultWidthPt
	}
	hPt := p.Height
	if hPt <= 0 {
		hPt = pptxDefaultHeightPt
	}
	notesW := p.NotesWidth
	if notesW <= 0 {
		notesW = pptxDefaultNotesWidthPt
	}
	notesH := p.NotesHeight
	if notesH <= 0 {
		notesH = pptxDefaultNotesHeightPt
	}
	pageBounds := gfxgo.RectXYWH(0, 0, wPt, hPt)
	notesBounds := gfxgo.RectXYWH(0, 0, notesW, notesH)
	ow := newOPCWriter()
	if cfg.hasCompressionLevel {
		ow.setCompressionLevel(cfg.compressionLevel)
	}
	props := p.Properties
	if cfg.hasProps {
		props = cfg.props
	}
	if props.Application == "" {
		props.Application = "ooxgo"
	}
	ow.setProperties(props)
	wctx := newPPTXWriteContext(&pptxOPCWriterAdapter{ow: ow})
	preserve := p.srcPkg != nil && cfg.shouldPreserveOriginal()
	presPart := "ppt/presentation.xml"
	if preserve && p.srcPresPath != "" {
		presPart = cleanOPCPartPath(p.srcPresPath)
	}
	mainCT := ctPPTMain
	var origMeta pptxOrigPresMeta
	embFontsDirty := len(p.EmbeddedFonts) > 0
	origLegacyAuthorsPath := ""
	origModernAuthorsPath := ""
	origThemePart := ""
	origPresPropsPart := ""
	origViewPropsPart := ""
	origTableStylesPart := ""
	origNotesMasterPart := ""
	origHandoutMasterPart := ""
	maxSlidePartNum := 0
	maxNotesPartNum := 0
	maxThemeNum := 1
	themeDirty := !preserve || !p.hasOrigMetaSnap || pptxThemeFingerprint(p.Theme) != p.origThemeSnap
	mastersDirty := !preserve || !p.hasOrigMetaSnap || pptxMastersFingerprint(p.Masters) != p.origMastersSnap
	tableStylesDirty := !preserve || !p.hasOrigMetaSnap || pptxTableStylesFingerprint(p.TableStyles, p.DefaultTableStyleID) != p.origTableStylesSnap
	presPropsDirty := !preserve || !p.hasOrigMetaSnap || pptxPresPropsFingerprint(p.PresProps) != p.origPresPropsSnap
	viewPropsDirty := !preserve || !p.hasOrigMetaSnap || pptxViewPropsFingerprint(p.ViewProps) != p.origViewPropsSnap
	sectionsDirty := !preserve || !p.hasOrigMetaSnap || pptxSectionsFingerprint(p.Sections) != p.origSectionsSnap
	custShowsDirty := !preserve || !p.hasOrigMetaSnap || pptxCustomShowsFingerprint(p.CustomShows) != p.origCustShowsSnap
	notesMasterDirty := !preserve || !p.hasOrigMetaSnap || pptxNotesMasterFingerprint(p.NotesMaster) != p.origNotesMasterSnap
	handoutMasterDirty := !preserve || !p.hasOrigMetaSnap || pptxHandoutMasterFingerprint(p.HandoutMaster) != p.origHandoutMasterSnap
	if preserve {
		if srcCT := p.srcPkg.contentType(presPart); srcCT != "" {
			mainCT = srcCT
		}
		pptxSeedWriteContextFromPkg(wctx, p.srcPkg)
		origLegacyAuthorsPath, origModernAuthorsPath = pptxSeedCommentAuthorsFromPkg(wctx, p.srcPkg, presPart)
		origMeta = pptxScanOrigPresentationMeta(p.srcPkg, presPart)
		embFontsDirty = !pptxEmbeddedFontsMatchOrig(p.srcPkg, presPart, p.EmbeddedFonts)
		origThemePart = pptxFindRelBySuffix(p.srcPkg, presPart, relTypeTheme, "/theme")
		origPresPropsPart = pptxFindRelBySuffix(p.srcPkg, presPart, pptxRelTypePresProps, "/presProps")
		origViewPropsPart = pptxFindRelBySuffix(p.srcPkg, presPart, pptxRelTypeViewProps, "/viewProps")
		origTableStylesPart = pptxFindRelBySuffix(p.srcPkg, presPart, pptxRelTypeTableStyles, "/tableStyles")
		origNotesMasterPart = pptxFindRelBySuffix(p.srcPkg, presPart, pptxRelTypeNotesMaster, "/notesMaster")
		origHandoutMasterPart = pptxFindRelBySuffix(p.srcPkg, presPart, pptxRelTypeHandoutMaster, "/handoutMaster")
		if !notesMasterDirty && origNotesMasterPart != "" {
			wctx.notesMasterTarget = pptxExactPartPath(p.srcPkg, origNotesMasterPart)
		}
		for _, pt := range p.srcPkg.listParts() {
			low := strings.ToLower(cleanOPCPartPath(pt))
			base := strings.TrimSuffix(path.Base(low), path.Ext(low))
			if strings.HasPrefix(low, "ppt/slides/slide") {
				if v, err := strconv.Atoi(strings.TrimPrefix(base, "slide")); err == nil && v > maxSlidePartNum {
					maxSlidePartNum = v
				}
			} else if strings.HasPrefix(low, "ppt/notesslides/notesslide") {
				if v, err := strconv.Atoi(strings.TrimPrefix(base, "notesslide")); err == nil && v > maxNotesPartNum {
					maxNotesPartNum = v
				}
			} else if strings.HasPrefix(low, "ppt/theme/theme") && !strings.HasPrefix(low, "ppt/theme/themeoverride") {
				if v, err := strconv.Atoi(strings.TrimPrefix(base, "theme")); err == nil && v > maxThemeNum {
					maxThemeNum = v
				}
			}
		}
	}
	ow.addRootRel("rId1", relTypeOfficeDocument, presPart)
	usedPresRIDs := make(map[string]bool)
	nextPresRIDNum := 1
	allocPresRID := func() string {
		for {
			id := "rId" + strconv.Itoa(nextPresRIDNum)
			nextPresRIDNum++
			if !usedPresRIDs[id] {
				usedPresRIDs[id] = true
				return id
			}
		}
	}
	var masterRelIDs []string
	var layoutPathByPtr map[*SlideLayout]string
	layoutPathByName := make(map[string]string)
	defaultLayoutPath := "ppt/slideLayouts/slideLayout1.xml"
	usePreservedMasters := false
	writtenManagedParts := make(map[string]bool)
	notesMasterRelID := ""
	handoutMasterRelID := ""
	themeSeq := maxThemeNum
	if preserve {
		skipPresRels := map[string]bool{
			pptxRelTypeSlide: true,
		}
		if embFontsDirty {
			skipPresRels[pptxRelTypeFont] = true
		}
		if mastersDirty {
			skipPresRels[pptxRelTypeSlideMaster] = true
			skipPresRels[relTypeTheme] = true
		}
		if notesMasterDirty {
			skipPresRels[pptxRelTypeNotesMaster] = true
		}
		if handoutMasterDirty {
			skipPresRels[pptxRelTypeHandoutMaster] = true
		}
		if presPropsDirty {
			skipPresRels[pptxRelTypePresProps] = true
		}
		if viewPropsDirty {
			skipPresRels[pptxRelTypeViewProps] = true
		}
		if tableStylesDirty {
			skipPresRels[pptxRelTypeTableStyles] = true
		}
		if err := ow.mergePreservedPartRels(p.srcPkg, presPart, skipPresRels); err != nil {
			return 0, err
		}
		for _, r := range ow.partRels[cleanOPCPartPath(presPart)] {
			if r.ID != "" {
				usedPresRIDs[r.ID] = true
			}
			if pptxRelMatches(r.Type, pptxRelTypeSlideMaster, "/slideMaster") {
				masterRelIDs = append(masterRelIDs, r.ID)
			} else if pptxRelMatches(r.Type, pptxRelTypeNotesMaster, "/notesMaster") {
				notesMasterRelID = r.ID
			} else if pptxRelMatches(r.Type, pptxRelTypeHandoutMaster, "/handoutMaster") {
				handoutMasterRelID = r.ID
			}
		}
		if !mastersDirty && len(masterRelIDs) > 0 {
			usePreservedMasters = true
			if fp := pptxFirstLayoutPartPath(p.Masters); fp != "" && p.srcPkg.hasPart(fp) {
				defaultLayoutPath = fp
			} else {
				for _, pt := range p.srcPkg.listParts() {
					low := strings.ToLower(cleanOPCPartPath(pt))
					if strings.HasPrefix(low, "ppt/slidelayouts/") && strings.HasSuffix(low, ".xml") {
						defaultLayoutPath = cleanOPCPartPath(pt)
						break
					}
				}
			}
		}
	}
	if usePreservedMasters && themeDirty {
		themeBytes := pptxMarshalThemeBytes(p.Theme)
		targetTheme := origThemePart
		if targetTheme == "" && len(p.Masters) > 0 && p.Masters[0] != nil && p.Masters[0].themePath != "" {
			targetTheme = p.Masters[0].themePath
		}
		if targetTheme == "" {
			targetTheme = "ppt/theme/theme1.xml"
		}
		exactTheme := pptxExactPartPath(p.srcPkg, targetTheme)
		ow.addPart(exactTheme, pptxCTTheme, themeBytes)
		writtenManagedParts[exactTheme] = true
		hasThemeRel := false
		for _, r := range ow.partRels[cleanOPCPartPath(presPart)] {
			if pptxRelMatches(r.Type, relTypeTheme, "/theme") {
				hasThemeRel = true
				break
			}
		}
		if !hasThemeRel {
			ow.addPartRel(presPart, allocPresRID(), relTypeTheme, pptxResolveRelativeTarget(presPart, "/"+exactTheme, "", presPart))
		}
		if len(p.Masters) > 0 && p.Masters[0] != nil && p.Masters[0].themePath != "" {
			mt := pptxExactPartPath(p.srcPkg, p.Masters[0].themePath)
			if normalizeOPCPartName(mt) != normalizeOPCPartName(exactTheme) {
				ow.addPart(mt, pptxCTTheme, themeBytes)
				writtenManagedParts[mt] = true
			}
		}
	}
	if !usePreservedMasters {
		wctx.themeOvrSeq = 0
		var merr error
		masterRelIDs, layoutPathByPtr, layoutPathByName, defaultLayoutPath, themeSeq, merr = pptxWriteMastersAndLayoutsToSink(wctx, presPart, p.Masters, p.Theme, pageBounds, allocPresRID)
		if merr != nil {
			return 0, merr
		}
	}
	if notesMasterDirty || handoutMasterDirty {
		var nmArg *NotesMaster
		var hmArg *HandoutMaster
		if notesMasterDirty {
			nmArg = p.NotesMaster
		}
		if handoutMasterDirty {
			hmArg = p.HandoutMaster
		}
		nmRID, hmRID, nhErr := pptxWriteNotesAndHandoutMastersToSink(wctx, presPart, nmArg, hmArg, notesBounds, &themeSeq, allocPresRID)
		if nhErr != nil {
			return 0, nhErr
		}
		if notesMasterDirty {
			notesMasterRelID = nmRID
		}
		if handoutMasterDirty {
			handoutMasterRelID = hmRID
		}
	}
	if presPropsDirty {
		ppPart := "ppt/presProps.xml"
		if preserve && origPresPropsPart != "" {
			ppPart = pptxExactPartPath(p.srcPkg, origPresPropsPart)
		}
		ow.addPart(ppPart, pptxCTPresProps, pptxBuildPresPropsXML(p.PresProps))
		ow.addPartRel(presPart, allocPresRID(), pptxRelTypePresProps, pptxResolveRelativeTarget(presPart, "/"+ppPart, "", presPart))
		writtenManagedParts[ppPart] = true
	}
	if viewPropsDirty {
		vpPart := "ppt/viewProps.xml"
		if preserve && origViewPropsPart != "" {
			vpPart = pptxExactPartPath(p.srcPkg, origViewPropsPart)
		}
		ow.addPart(vpPart, pptxCTViewProps, pptxBuildViewPropsXML(p.ViewProps))
		ow.addPartRel(presPart, allocPresRID(), pptxRelTypeViewProps, pptxResolveRelativeTarget(presPart, "/"+vpPart, "", presPart))
		writtenManagedParts[vpPart] = true
	}
	if tableStylesDirty {
		tsPart := "ppt/tableStyles.xml"
		if preserve && origTableStylesPart != "" {
			tsPart = pptxExactPartPath(p.srcPkg, origTableStylesPart)
		}
		ow.addPart(tsPart, pptxCTTableStyles, pptxBuildTableStylesBytes(p.TableStyles, p.DefaultTableStyleID))
		ow.addPartRel(presPart, allocPresRID(), pptxRelTypeTableStyles, pptxResolveRelativeTarget(presPart, "/"+tsPart, "", presPart))
		writtenManagedParts[tsPart] = true
	}
	nextSlideID := origMeta.maxSlideID + 1
	if nextSlideID < 256 {
		nextSlideID = 256
	}
	usedSlideIDs := make(map[int64]bool, len(p.Slides))
	allocSlideID := func(prefer int64) int64 {
		if prefer >= 256 && !usedSlideIDs[prefer] {
			usedSlideIDs[prefer] = true
			if prefer >= nextSlideID {
				nextSlideID = prefer + 1
			}
			return prefer
		}
		for usedSlideIDs[nextSlideID] {
			nextSlideID++
		}
		id := nextSlideID
		nextSlideID++
		usedSlideIDs[id] = true
		return id
	}
	allocSlideRID := func(prefer string) string {
		if prefer != "" && !usedPresRIDs[prefer] {
			usedPresRIDs[prefer] = true
			return prefer
		}
		return allocPresRID()
	}
	slideEntries := make([]pptxPresSlideEntry, 0, len(p.Slides))
	slideRelIDs := make([]string, 0, len(p.Slides))
	slideIDs := make([]int64, 0, len(p.Slides))
	usedOrigSlideParts := make(map[string]bool)
	keptOrigSlideParts := make(map[string]bool)
	slideNum := 0
	for _, sl := range p.Slides {
		if err := ctx.Err(); err != nil {
			return 0, err
		}
		if sl == nil {
			continue
		}
		slideNum++
		normSrc := normalizeOPCPartName(sl.srcPartPath)
		origSlide, hasOrigSlide := origMeta.slidesByNorm[normSrc]
		canPassthrough := preserve && usePreservedMasters && !notesMasterDirty && sl.hasOrigSnap && normSrc != "" &&
			p.srcPkg.hasPart(sl.srcPartPath) && !usedOrigSlideParts[normSrc] &&
			pptxSlideFingerprint(sl) == sl.origSnap
		if canPassthrough {
			usedOrigSlideParts[normSrc] = true
			keptOrigSlideParts[normSrc] = true
			exactPart := pptxExactPartPath(p.srcPkg, sl.srcPartPath)
			var prefID int64
			prefRID := ""
			if hasOrigSlide {
				prefID = origSlide.id
				prefRID = origSlide.rid
			}
			sid := allocSlideID(prefID)
			srid := allocSlideRID(prefRID)
			relTarget := pptxResolveRelativeTarget(presPart, "/"+exactPart, "", presPart)
			ow.addPartRel(presPart, srid, pptxRelTypeSlide, relTarget)
			slideEntries = append(slideEntries, pptxPresSlideEntry{id: sid, rid: srid})
			slideRelIDs = append(slideRelIDs, srid)
			slideIDs = append(slideIDs, sid)
			continue
		}
		var slidePart string
		var notesPart string
		var prefID int64
		prefRID := ""
		if preserve && normSrc != "" && p.srcPkg.hasPart(sl.srcPartPath) && !usedOrigSlideParts[normSrc] {
			usedOrigSlideParts[normSrc] = true
			slidePart = pptxExactPartPath(p.srcPkg, sl.srcPartPath)
			if hasOrigSlide {
				prefID = origSlide.id
				prefRID = origSlide.rid
			}
			maxNotesPartNum++
			notesPart = fmt.Sprintf("ppt/notesSlides/notesSlide%d.xml", maxNotesPartNum)
		} else if preserve {
			maxSlidePartNum++
			slidePart = fmt.Sprintf("ppt/slides/slide%d.xml", maxSlidePartNum)
			maxNotesPartNum++
			notesPart = fmt.Sprintf("ppt/notesSlides/notesSlide%d.xml", maxNotesPartNum)
		} else {
			slidePart = fmt.Sprintf("ppt/slides/slide%d.xml", slideNum)
			notesPart = fmt.Sprintf("ppt/notesSlides/notesSlide%d.xml", slideNum)
		}
		sid := allocSlideID(prefID)
		srid := allocSlideRID(prefRID)
		slideEntries = append(slideEntries, pptxPresSlideEntry{id: sid, rid: srid})
		slideRelIDs = append(slideRelIDs, srid)
		slideIDs = append(slideIDs, sid)
		targetLayout := defaultLayoutPath
		if usePreservedMasters {
			if sl.layoutRef != nil && sl.layoutRef.partPath != "" && p.srcPkg.hasPart(sl.layoutRef.partPath) {
				targetLayout = pptxExactPartPath(p.srcPkg, sl.layoutRef.partPath)
			} else if sl.layoutPath != "" && p.srcPkg.hasPart(sl.layoutPath) {
				targetLayout = pptxExactPartPath(p.srcPkg, sl.layoutPath)
			} else if sl.LayoutName != "" {
				if mp := pptxMatchLayoutPartPath(p.Masters, sl.LayoutName); mp != "" && p.srcPkg.hasPart(mp) {
					targetLayout = pptxExactPartPath(p.srcPkg, mp)
				}
			}
			targetLayout = pptxExactPartPath(p.srcPkg, targetLayout)
		} else {
			matched := false
			if sl.layoutRef != nil && layoutPathByPtr != nil {
				if mapped, ok := layoutPathByPtr[sl.layoutRef]; ok {
					targetLayout = mapped
					matched = true
				}
			}
			if !matched && sl.layoutPath != "" {
				if mapped, ok := layoutPathByName[strings.ToLower(cleanOPCPartPath(sl.layoutPath))]; ok {
					targetLayout = mapped
					matched = true
				}
			}
			if !matched && sl.LayoutName != "" {
				if mapped, ok := layoutPathByName[strings.ToLower(sl.LayoutName)]; ok {
					targetLayout = mapped
					matched = true
				} else if mapped, ok := layoutPathByName["type:"+strings.ToLower(sl.LayoutName)]; ok {
					targetLayout = mapped
					matched = true
				}
			}
		}
		relLayoutTarget := pptxResolveRelativeTarget(slidePart, "/"+cleanOPCPartPath(targetLayout), "", slidePart)
		if err := pptxWriteSlidePartAt(wctx, *sl, slidePart, notesPart, slideNum, sid, presPart, srid, relLayoutTarget, pageBounds); err != nil {
			return 0, err
		}
	}
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	wroteLegacyAuthorsPart := ""
	wroteModernAuthorsPart := ""
	if wctx.wroteLegacyComments && len(wctx.legacyAuthors) > 0 {
		targetPart := "ppt/commentAuthors.xml"
		if origLegacyAuthorsPath != "" {
			targetPart = pptxExactPartPath(p.srcPkg, origLegacyAuthorsPath)
		}
		ow.addPart(targetPart, pptxCTCommentAuthors, pptxBuildLegacyCommentAuthorsXML(wctx.legacyAuthors))
		wroteLegacyAuthorsPart = targetPart
		hasRel := false
		for _, r := range ow.partRels[cleanOPCPartPath(presPart)] {
			if pptxRelMatches(r.Type, pptxRelTypeCommentAuthors, "/commentAuthors") {
				hasRel = true
				break
			}
		}
		if !hasRel {
			relTarget := pptxResolveRelativeTarget(presPart, "/"+targetPart, "", presPart)
			ow.addPartRel(presPart, allocPresRID(), pptxRelTypeCommentAuthors, relTarget)
		}
	}
	if wctx.wroteModernComments && len(wctx.modernAuthors) > 0 {
		targetPart := "ppt/authors.xml"
		if origModernAuthorsPath != "" {
			targetPart = pptxExactPartPath(p.srcPkg, origModernAuthorsPath)
		}
		ow.addPart(targetPart, pptxCTModernAuthors, pptxBuildModernAuthorsXML(wctx.modernAuthors))
		wroteModernAuthorsPart = targetPart
		hasRel := false
		for _, r := range ow.partRels[cleanOPCPartPath(presPart)] {
			if pptxRelMatches(r.Type, pptxRelTypeModernAuthors, "/authors") {
				hasRel = true
				break
			}
		}
		if !hasRel {
			relTarget := pptxResolveRelativeTarget(presPart, "/"+targetPart, "", presPart)
			ow.addPartRel(presPart, allocPresRID(), pptxRelTypeModernAuthors, relTarget)
		}
	}
	var embeddedFontXML []byte
	if embFontsDirty || !preserve {
		var usedRunes map[rune]bool
		for _, ef := range p.EmbeddedFonts {
			if ef.Subset {
				usedRunes = pptxCollectPresentationRunes(p.Slides, p.Masters)
				break
			}
		}
		var ferr error
		embeddedFontXML, ferr = pptxWriteEmbeddedFonts(wctx, presPart, p.EmbeddedFonts, usedRunes, allocPresRID)
		if ferr != nil {
			return 0, ferr
		}
	}
	var presXML []byte
	if preserve {
		if origPresBytes, rerr := p.srcPkg.readPart(presPart); rerr == nil && len(origPresBytes) > 0 {
			patchNotesW := p.NotesWidth
			if patchNotesW <= 0 {
				patchNotesW = origMeta.notesWidth
			}
			patchNotesH := p.NotesHeight
			if patchNotesH <= 0 {
				patchNotesH = origMeta.notesHeight
			}
			firstNum := p.FirstSlideNum
			if firstNum <= 0 {
				firstNum = 1
			}
			slidesChanged := len(slideEntries) != len(origMeta.slidesByNorm)
			if !slidesChanged {
				for normS := range origMeta.slidesByNorm {
					if !keptOrigSlideParts[normS] {
						slidesChanged = true
						break
					}
				}
			}
			patched, ok := pptxPatchPresentationXML(origPresBytes, pptxPresPatchSpec{
				slideEntries:        slideEntries,
				updateMasters:       !usePreservedMasters,
				masterRelIDs:        masterRelIDs,
				updateNotesMaster:   notesMasterDirty,
				notesMasterRelID:    notesMasterRelID,
				updateHandoutMaster: handoutMasterDirty,
				handoutMasterRelID:  handoutMasterRelID,
				updateSections:      sectionsDirty || (slidesChanged && (len(p.Sections) > 0 || bytes.Contains(origPresBytes, []byte("sectionLst")))),
				sections:            p.Sections,
				updateCustShows:     custShowsDirty || (slidesChanged && (len(p.CustomShows) > 0 || bytes.Contains(origPresBytes, []byte("custShowLst")))),
				customShows:         p.CustomShows,
				updateSize:          math.Abs(wPt-origMeta.width) > 0.01 || math.Abs(hPt-origMeta.height) > 0.01 || p.SlideSizeType != origMeta.sizeType,
				width:               wPt,
				height:              hPt,
				sizeType:            p.SlideSizeType,
				updateNotesSize:     math.Abs(patchNotesW-origMeta.notesWidth) > 0.01 || math.Abs(patchNotesH-origMeta.notesHeight) > 0.01,
				notesWidth:          patchNotesW,
				notesHeight:         patchNotesH,
				updateFirstNum:      firstNum != origMeta.firstSlideNum,
				firstSlideNum:       firstNum,
				updateEmbFonts:      embFontsDirty,
				embeddedFontXML:     embeddedFontXML,
				updateProt:          !pptxProtectionEqual(origMeta.prot, p.Protection),
				prot:                p.Protection,
			})
			if ok {
				presXML = patched
			}
		}
	}
	if len(presXML) == 0 {
		presXML = pptxBuildPresentationXMLWithSpec(pptxPresWriteSpec{
			width:              wPt,
			height:             hPt,
			sizeType:           p.SlideSizeType,
			notesWidth:         notesW,
			notesHeight:        notesH,
			firstSlideNum:      p.FirstSlideNum,
			masterRelIDs:       masterRelIDs,
			notesMasterRelID:   notesMasterRelID,
			handoutMasterRelID: handoutMasterRelID,
			slideRelIDs:        slideRelIDs,
			slideIDs:           slideIDs,
			sections:           p.Sections,
			customShows:        p.CustomShows,
			embeddedFontXML:    embeddedFontXML,
			prot:               p.Protection,
		})
	}
	ow.addPart(presPart, mainCT, presXML)
	if preserve {
		managedParts := map[string]bool{
			presPart:              true,
			"docProps/core.xml":   true,
			"docProps/app.xml":    true,
			"docProps/custom.xml": true,
		}
		for mp := range writtenManagedParts {
			managedParts[mp] = true
		}
		if wroteLegacyAuthorsPart != "" {
			managedParts[wroteLegacyAuthorsPart] = true
		}
		if wroteModernAuthorsPart != "" {
			managedParts[wroteModernAuthorsPart] = true
		}
		keptAuxParts := make(map[string]bool)
		for normSlide := range keptOrigSlideParts {
			if rels, rerr := p.srcPkg.partRelsList(normSlide); rerr == nil {
				for _, rel := range rels {
					if rel.Target == "" || strings.EqualFold(rel.TargetMode, "External") {
						continue
					}
					if tgt := p.srcPkg.resolveTarget(normSlide, rel.Target); tgt != "" {
						keptAuxParts[normalizeOPCPartName(tgt)] = true
					}
				}
			}
		}
		preservedNHThemes := make(map[string]bool)
		if !notesMasterDirty && origNotesMasterPart != "" {
			if tp := pptxFindRelBySuffix(p.srcPkg, origNotesMasterPart, relTypeTheme, "/theme"); tp != "" {
				preservedNHThemes[normalizeOPCPartName(tp)] = true
			}
		}
		if !handoutMasterDirty && origHandoutMasterPart != "" {
			if tp := pptxFindRelBySuffix(p.srcPkg, origHandoutMasterPart, relTypeTheme, "/theme"); tp != "" {
				preservedNHThemes[normalizeOPCPartName(tp)] = true
			}
		}
		for _, pt := range p.srcPkg.listParts() {
			cleanPt := cleanOPCPartPath(pt)
			normPt := normalizeOPCPartName(cleanPt)
			low := strings.ToLower(cleanPt)
			if strings.HasPrefix(low, "ppt/slides/slide") {
				if !keptOrigSlideParts[normPt] {
					managedParts[cleanPt] = true
				}
			} else if strings.HasPrefix(low, "ppt/notesslides/notesslide") || strings.HasPrefix(low, "ppt/comments/") {
				if !keptAuxParts[normPt] {
					managedParts[cleanPt] = true
				}
			}
			if !usePreservedMasters {
				if strings.HasPrefix(low, "ppt/slidemasters/") || strings.HasPrefix(low, "ppt/slidelayouts/") {
					managedParts[cleanPt] = true
				} else if strings.HasPrefix(low, "ppt/theme/") && !preservedNHThemes[normPt] && !keptAuxParts[normPt] {
					managedParts[cleanPt] = true
				}
			}
			if notesMasterDirty && strings.HasPrefix(low, "ppt/notesmasters/") {
				managedParts[cleanPt] = true
			}
			if handoutMasterDirty && strings.HasPrefix(low, "ppt/handoutmasters/") {
				managedParts[cleanPt] = true
			}
			if embFontsDirty && strings.HasPrefix(low, "ppt/fonts/") {
				managedParts[cleanPt] = true
			}
		}
		managedRootRels := map[string]bool{
			relTypeOfficeDocument:       true,
			relTypeStrictOfficeDocument: true,
			relTypeCoreProps:            true,
			relTypeExtProps:             true,
			relTypeCustomProps:          true,
		}
		if err := ow.copyPreservedParts(p.srcPkg, managedParts, managedRootRels); err != nil {
			return 0, err
		}
	}
	ow.applyExtra(cfg)
	if err := ctx.Err(); err != nil {
		return 0, err
	}
	sink, err := newOOXMLStreamSink(w, cfg)
	if err != nil {
		return 0, err
	}
	if err := ow.writeTo(sink); err != nil {
		sink.Abort()
		return 0, err
	}
	return sink.FinishContext(ctx)
}

// pptxShiftIndicesOnInsert 在指定索引插入幻灯片后同步偏移索引列表中的幻灯片引用
// 入参: indices 原0基幻灯片索引列表, insertIdx 新插入位置0基索引
// 返回: []int 偏移后的索引列表
func pptxShiftIndicesOnInsert(indices []int, insertIdx int) []int {
	if len(indices) == 0 {
		return indices
	}
	for i := range indices {
		if indices[i] >= insertIdx {
			indices[i]++
		}
	}
	return indices
}

// pptxShiftIndicesOnDelete 在删除指定索引幻灯片后同步移除悬空引用并前移后续索引
// 入参: indices 原0基幻灯片索引列表, delIdx 被删除幻灯片0基索引
// 返回: []int 清理并前移后的索引列表
func pptxShiftIndicesOnDelete(indices []int, delIdx int) []int {
	if len(indices) == 0 {
		return indices
	}
	out := indices[:0]
	for _, v := range indices {
		if v == delIdx {
			continue
		}
		if v > delIdx {
			v--
		}
		out = append(out, v)
	}
	return out
}

// pptxShiftIndicesOnMove 在移动幻灯片位置后同步重映射索引列表中的幻灯片引用
// 入参: indices 原0基幻灯片索引列表, from 移动前0基索引, to 移动后0基索引
// 返回: []int 重映射后的索引列表
func pptxShiftIndicesOnMove(indices []int, from, to int) []int {
	if len(indices) == 0 || from == to {
		return indices
	}
	for i, v := range indices {
		if v == from {
			indices[i] = to
		} else if from < to && v > from && v <= to {
			indices[i] = v - 1
		} else if from > to && v >= to && v < from {
			indices[i] = v + 1
		}
	}
	return indices
}

// pptxRemapIndicesOnReorder 按新的重排逆映射同步更新索引列表中的幻灯片引用
// 入参: indices 原0基幻灯片索引列表, oldToNew 旧索引到新索引映射切片
// 返回: []int 更新后的索引列表
func pptxRemapIndicesOnReorder(indices []int, oldToNew []int) []int {
	if len(indices) == 0 {
		return indices
	}
	out := indices[:0]
	for _, v := range indices {
		if v >= 0 && v < len(oldToNew) {
			out = append(out, oldToNew[v])
		}
	}
	return out
}

// pptxClearElementShapeIDs 递归清零元素及其子元素的ShapeID以避免克隆或实例化时产生编号冲突
// 入参: el 待清零ShapeID的元素指针
func pptxClearElementShapeIDs(el *SlideElement) {
	if el == nil {
		return
	}
	el.ShapeID = 0
	for i := range el.Children {
		pptxClearElementShapeIDs(&el.Children[i])
	}
}

// pptxInstantiateLayoutPlaceholders 从目标SlideLayout的占位符模板克隆实例化独立页面占位符元素切片
// 入参: layout 目标幻灯片版式指针
// 返回: []*SlideElement 实例化的页面占位符元素列表
func pptxInstantiateLayoutPlaceholders(layout *SlideLayout) []*SlideElement {
	if layout == nil || len(layout.Placeholders) == 0 {
		return nil
	}
	out := make([]*SlideElement, 0, len(layout.Placeholders))
	nextID := uint32(2)
	for _, ph := range layout.Placeholders {
		if ph == nil {
			continue
		}
		cp := pptxCloneElementPtr(ph)
		pptxClearElementShapeIDs(cp)
		cp.ShapeID = nextID
		nextID++
		cp.srcPartPath = ""
		out = append(out, cp)
	}
	return out
}

// pptxUngroupChildren 将组合元素内全部子元素由组内子坐标系精确变换至父级幻灯片坐标系
// 入参: grp 待展开的组合元素指针
// 返回: []*SlideElement 展开后的子元素指针切片
func pptxUngroupChildren(grp *SlideElement) []*SlideElement {
	if grp == nil || len(grp.Children) == 0 {
		return nil
	}
	grpBounds := grp.Bounds
	var chBounds gfxgo.Rect
	if grp.GroupChildBounds != nil {
		chBounds = *grp.GroupChildBounds
	} else {
		chBounds = pptxGroupChildrenBounds(grp.Children, grpBounds)
	}
	if grpBounds.Empty() {
		grpBounds = chBounds
	}
	sx, sy := 1.0, 1.0
	if chBounds.Width() > 1e-6 && grpBounds.Width() > 1e-6 {
		sx = grpBounds.Width() / chBounds.Width()
	}
	if chBounds.Height() > 1e-6 && grpBounds.Height() > 1e-6 {
		sy = grpBounds.Height() / chBounds.Height()
	}
	gcx := (grpBounds.Min.X + grpBounds.Max.X) * 0.5
	gcy := (grpBounds.Min.Y + grpBounds.Max.Y) * 0.5
	rad := grp.Rotation * math.Pi / 180.0
	cosR, sinR := math.Cos(rad), math.Sin(rad)
	out := make([]*SlideElement, 0, len(grp.Children))
	for i := range grp.Children {
		ch := pptxCloneElementPtr(&grp.Children[i])
		localX := (ch.Bounds.Min.X - chBounds.Min.X) * sx
		localY := (ch.Bounds.Min.Y - chBounds.Min.Y) * sy
		w := ch.Bounds.Width() * sx
		h := ch.Bounds.Height() * sy
		if grp.FlipH {
			localX = grpBounds.Width() - localX - w
		}
		if grp.FlipV {
			localY = grpBounds.Height() - localY - h
		}
		cx := grpBounds.Min.X + localX + w*0.5
		cy := grpBounds.Min.Y + localY + h*0.5
		if math.Abs(grp.Rotation) > 1e-6 {
			dx := cx - gcx
			dy := cy - gcy
			cx = gcx + dx*cosR - dy*sinR
			cy = gcy + dx*sinR + dy*cosR
		}
		ch.Bounds = gfxgo.RectXYWH(cx-w*0.5, cy-h*0.5, w, h)
		rotSign := 1.0
		if grp.FlipH != grp.FlipV {
			rotSign = -1.0
		}
		ch.Rotation = mod360(grp.Rotation + rotSign*ch.Rotation)
		if grp.FlipH {
			ch.FlipH = !ch.FlipH
		}
		if grp.FlipV {
			ch.FlipV = !ch.FlipV
		}
		out = append(out, ch)
	}
	return out
}

// pptxFindSourceLayoutAndMaster 在源演示文稿中查找指定幻灯片对应的源母版与源版式指针
// 入参: src 源演示文稿模型, sl 源幻灯片模型
// 返回: *SlideMaster 所属源母版指针, *SlideLayout 所属源版式指针
func pptxFindSourceLayoutAndMaster(src *Presentation, sl *Slide) (*SlideMaster, *SlideLayout) {
	if src == nil || sl == nil {
		return nil, nil
	}
	if sl.layoutRef != nil {
		for _, m := range src.Masters {
			if m == nil {
				continue
			}
			for _, ly := range m.Layouts {
				if ly == sl.layoutRef {
					return m, ly
				}
			}
		}
	}
	if sl.layoutPath != "" {
		norm := normalizeOPCPartName(sl.layoutPath)
		for _, m := range src.Masters {
			if m == nil {
				continue
			}
			for _, ly := range m.Layouts {
				if ly != nil && normalizeOPCPartName(ly.partPath) == norm {
					return m, ly
				}
			}
		}
	}
	if sl.LayoutName != "" {
		for _, m := range src.Masters {
			if m == nil {
				continue
			}
			for _, ly := range m.Layouts {
				if ly != nil && (ly.Name == sl.LayoutName || strings.EqualFold(ly.Name, sl.LayoutName) || strings.EqualFold(ly.Type, sl.LayoutName)) {
					return m, ly
				}
			}
		}
	}
	if len(src.Masters) > 0 && src.Masters[0] != nil {
		var ly *SlideLayout
		if len(src.Masters[0].Layouts) > 0 {
			ly = src.Masters[0].Layouts[0]
		}
		return src.Masters[0], ly
	}
	return nil, nil
}

// pptxLayoutSignature 生成单个版式结构指纹以便跨演示文稿导入时精确去重
// 入参: ly 版式模型指针
// 返回: [32]byte 版式内容指纹
func pptxLayoutSignature(ly *SlideLayout) [32]byte {
	if ly == nil {
		return [32]byte{}
	}
	return pptxMastersFingerprint([]*SlideMaster{{Layouts: []*SlideLayout{ly}}})
}

// pptxMasterCoreSignature 生成母版自身（不含Layouts切片）的结构指纹以便跨演示文稿去重
// 入参: m 母版模型指针
// 返回: [32]byte 母版主体指纹
func pptxMasterCoreSignature(m *SlideMaster) [32]byte {
	if m == nil {
		return [32]byte{}
	}
	cp := *m
	cp.Layouts = nil
	return pptxMastersFingerprint([]*SlideMaster{&cp})
}

// pptxMergeUniqueEmbeddedFonts 将源演示文稿内嵌字体按家族与样式去重合并至目标演示文稿
// 入参: dst 目标演示文稿指针, srcFonts 源内嵌字体切片
func pptxMergeUniqueEmbeddedFonts(dst *Presentation, srcFonts []PresentationEmbeddedFont) {
	if dst == nil || len(srcFonts) == 0 {
		return
	}
	existing := make(map[string]bool, len(dst.EmbeddedFonts))
	for _, f := range dst.EmbeddedFonts {
		existing[strings.ToLower(f.Family)+"|"+strings.ToLower(f.Style)] = true
	}
	for _, f := range srcFonts {
		if f.Family == "" || len(f.Data) == 0 {
			continue
		}
		key := strings.ToLower(f.Family) + "|" + strings.ToLower(f.Style)
		if existing[key] {
			continue
		}
		existing[key] = true
		dst.EmbeddedFonts = append(dst.EmbeddedFonts, PresentationEmbeddedFont{
			Family: f.Family,
			Style:  f.Style,
			Data:   bytes.Clone(f.Data),
		})
	}
}

// pptxMergeUniqueTableStyles 将源演示文稿自定义表样式按GUID去重合并至目标演示文稿
// 入参: dst 目标演示文稿指针, srcStyles 源自定义表样式切片
func pptxMergeUniqueTableStyles(dst *Presentation, srcStyles []TableStyleDef) {
	if dst == nil || len(srcStyles) == 0 {
		return
	}
	existing := make(map[string]bool, len(dst.TableStyles))
	for _, st := range dst.TableStyles {
		existing[strings.ToUpper(st.ID)] = true
	}
	for _, st := range srcStyles {
		key := strings.ToUpper(st.ID)
		if key == "" || existing[key] {
			continue
		}
		existing[key] = true
		cloned := pptxCloneTableStyles([]TableStyleDef{st})
		dst.TableStyles = append(dst.TableStyles, cloned[0])
	}
}

// pptxClearSlideSrcBindings 清除跨演示文稿导入幻灯片的源包路径与快照绑定使其归属目标演示文稿
// 入参: sl 目标幻灯片指针
func pptxClearSlideSrcBindings(sl *Slide) {
	if sl == nil {
		return
	}
	sl.srcPartPath = ""
	sl.notesPartPath = ""
	sl.layoutPath = ""
	sl.hasOrigSnap = false
	sl.origSnap = [32]byte{}
	sl.timingRels = nil
	sl.notesRawRels = nil
	var clearEl func(*SlideElement)
	clearEl = func(el *SlideElement) {
		if el == nil {
			return
		}
		el.srcPartPath = ""
		for i := range el.Children {
			clearEl(&el.Children[i])
		}
	}
	for _, el := range sl.Elements {
		clearEl(el)
	}
}

// pptxCollectConnShapes 递归收集幻灯片内全部可被连接符锚定形状的最新坐标与几何变换
// 入参: elems 元素指针切片, out ShapeID到几何信息的输出映射
func pptxCollectConnShapes(elems []*SlideElement, out map[string]pptxConnShapeInfo) {
	var walk func(el *SlideElement, scaleX, scaleY, offX, offY float64)
	walk = func(el *SlideElement, scaleX, scaleY, offX, offY float64) {
		if el == nil {
			return
		}
		absB := gfxgo.RectXYWH(
			offX+el.Bounds.Min.X*scaleX,
			offY+el.Bounds.Min.Y*scaleY,
			el.Bounds.Width()*scaleX,
			el.Bounds.Height()*scaleY,
		)
		if el.ShapeID > 0 {
			out[strconv.FormatUint(uint64(el.ShapeID), 10)] = pptxConnShapeInfo{
				bounds: absB,
				rot:    el.Rotation,
				flipH:  el.FlipH,
				flipV:  el.FlipV,
			}
		}
		if el.Kind == "group" && len(el.Children) > 0 {
			chOffX, chOffY := absB.Min.X, absB.Min.Y
			chSX, chSY := scaleX, scaleY
			if el.GroupChildBounds != nil && el.GroupChildBounds.Width() > 0 && el.GroupChildBounds.Height() > 0 {
				chSX = absB.Width() / el.GroupChildBounds.Width()
				chSY = absB.Height() / el.GroupChildBounds.Height()
				chOffX = absB.Min.X - el.GroupChildBounds.Min.X*chSX
				chOffY = absB.Min.Y - el.GroupChildBounds.Min.Y*chSY
			}
			for i := range el.Children {
				walk(&el.Children[i], chSX, chSY, chOffX, chOffY)
			}
		}
	}
	for _, el := range elems {
		walk(el, 1, 1, 0, 0)
	}
}

// pptxConnSitePointAndDir 按ECMA-376标准连接点站点号与形状旋转翻转计算连接点绝对坐标与出射法向
// 入参: info 目标形状几何变换信息, siteIdx 连接点站点号(0上/1左/2下/3右/4..7四角)
// 返回: gfxgo.Point 连接点绝对坐标, gfxgo.Point 归一化外法向单位向量
func pptxConnSitePointAndDir(info pptxConnShapeInfo, siteIdx int) (gfxgo.Point, gfxgo.Point) {
	b := info.bounds
	c := b.Center()
	hw := b.Width() * 0.5
	hh := b.Height() * 0.5
	var lx, ly, dx, dy float64
	switch siteIdx {
	case 0:
		lx, ly, dx, dy = 0, -hh, 0, -1
	case 1:
		lx, ly, dx, dy = -hw, 0, -1, 0
	case 2:
		lx, ly, dx, dy = 0, hh, 0, 1
	case 3:
		lx, ly, dx, dy = hw, 0, 1, 0
	case 4:
		lx, ly, dx, dy = -hw, -hh, -math.Sqrt2*0.5, -math.Sqrt2*0.5
	case 5:
		lx, ly, dx, dy = -hw, hh, -math.Sqrt2*0.5, math.Sqrt2*0.5
	case 6:
		lx, ly, dx, dy = hw, hh, math.Sqrt2*0.5, math.Sqrt2*0.5
	case 7:
		lx, ly, dx, dy = hw, -hh, math.Sqrt2*0.5, -math.Sqrt2*0.5
	default:
		switch ((siteIdx % 4) + 4) % 4 {
		case 0:
			lx, ly, dx, dy = 0, -hh, 0, -1
		case 1:
			lx, ly, dx, dy = -hw, 0, -1, 0
		case 2:
			lx, ly, dx, dy = 0, hh, 0, 1
		default:
			lx, ly, dx, dy = hw, 0, 1, 0
		}
	}
	if info.flipH {
		lx, dx = -lx, -dx
	}
	if info.flipV {
		ly, dy = -ly, -dy
	}
	if info.rot != 0 {
		rad := info.rot * math.Pi / 180.0
		cs, sn := math.Cos(rad), math.Sin(rad)
		lx, ly = lx*cs-ly*sn, lx*sn+ly*cs
		dx, dy = dx*cs-dy*sn, dx*sn+dy*cs
	}
	return gfxgo.Pt(c.X+lx, c.Y+ly), gfxgo.Pt(dx, dy)
}

// pptxConnectorCurrentEndpoints 获取连接符当前局部几何变换下的起止端点绝对坐标
// 入参: el 连接符元素指针
// 返回: gfxgo.Point 起点绝对坐标, gfxgo.Point 终点绝对坐标
func pptxConnectorCurrentEndpoints(el *SlideElement) (gfxgo.Point, gfxgo.Point) {
	b := el.Bounds
	c := b.Center()
	xf := func(p gfxgo.Point) gfxgo.Point {
		lx := p.X - c.X
		ly := p.Y - c.Y
		if el.FlipH {
			lx = -lx
		}
		if el.FlipV {
			ly = -ly
		}
		if el.Rotation != 0 {
			rad := el.Rotation * math.Pi / 180.0
			cs, sn := math.Cos(rad), math.Sin(rad)
			lx, ly = lx*cs-ly*sn, lx*sn+ly*cs
		}
		return gfxgo.Pt(c.X+lx, c.Y+ly)
	}
	return xf(b.Min), xf(b.Max)
}

// pptxRerouteSingleConnector 根据绑定的起止形状最新坐标与连接点重算单个连接符的包围盒、翻转、旋转与肘形/曲线拐点
// 入参: el 连接符元素指针, shapes ShapeID到最新几何信息的映射表
func pptxRerouteSingleConnector(el *SlideElement, shapes map[string]pptxConnShapeInfo) {
	if el == nil || (!el.IsConnector && el.StartConnID == "" && el.EndConnID == "") {
		return
	}
	p0, p1 := pptxConnectorCurrentEndpoints(el)
	var dir0, dir1 gfxgo.Point
	hasStart, hasEnd := false, false
	if el.StartConnID != "" {
		if info, ok := shapes[el.StartConnID]; ok {
			p0, dir0 = pptxConnSitePointAndDir(info, el.StartConnIdx)
			hasStart = true
		}
	}
	if el.EndConnID != "" {
		if info, ok := shapes[el.EndConnID]; ok {
			p1, dir1 = pptxConnSitePointAndDir(info, el.EndConnIdx)
			hasEnd = true
		}
	}
	if !hasStart && !hasEnd {
		return
	}
	dx := p1.X - p0.X
	dy := p1.Y - p0.Y
	preset := strings.TrimSpace(el.PresetGeom)
	if preset == "" {
		preset = "straightConnector1"
		el.PresetGeom = preset
	}
	isBentOrCurved := strings.HasPrefix(preset, "bentConnector") || strings.HasPrefix(preset, "curvedConnector")
	startVert := hasStart && math.Abs(dir0.Y) > math.Abs(dir0.X)
	endVert := hasEnd && math.Abs(dir1.Y) > math.Abs(dir1.X)
	if isBentOrCurved && startVert && (!hasEnd || endVert || preset == "bentConnector2" || preset == "curvedConnector2") {
		cx := (p0.X + p1.X) * 0.5
		cy := (p0.Y + p1.Y) * 0.5
		w := math.Abs(dy)
		h := math.Abs(dx)
		el.Bounds = gfxgo.RectXYWH(cx-w*0.5, cy-h*0.5, w, h)
		el.Rotation = 90
		el.FlipH = dy < 0
		el.FlipV = dx > 0
	} else {
		minX := math.Min(p0.X, p1.X)
		minY := math.Min(p0.Y, p1.Y)
		el.Bounds = gfxgo.RectXYWH(minX, minY, math.Abs(dx), math.Abs(dy))
		el.Rotation = 0
		el.FlipH = dx < 0
		el.FlipV = dy < 0
	}
	if !isBentOrCurved {
		return
	}
	if el.AdjustValues == nil {
		el.AdjustValues = make(map[string]float64)
	}
	switch preset {
	case "bentConnector3", "curvedConnector3":
		adj1 := 50000.0
		if el.Rotation == 0 {
			span := math.Abs(dx)
			if span > 1e-3 && hasStart && hasEnd && ((dir0.X > 0.5 && dx < 0) || (dir0.X < -0.5 && dx > 0)) {
				pad := 18.0
				adj1 = -pad / span * 100000.0
			} else if span > 1e-3 && hasStart && hasEnd && dir0.X*dir1.X > 0.5 {
				pad := 18.0
				if (dir0.X > 0 && dx >= 0) || (dir0.X < 0 && dx <= 0) {
					adj1 = 100000.0 + pad/span*100000.0
				} else {
					adj1 = -pad / span * 100000.0
				}
			}
		} else {
			span := math.Abs(dy)
			if span > 1e-3 && hasStart && hasEnd && ((dir0.Y > 0.5 && dy < 0) || (dir0.Y < -0.5 && dy > 0)) {
				pad := 18.0
				adj1 = -pad / span * 100000.0
			} else if span > 1e-3 && hasStart && hasEnd && dir0.Y*dir1.Y > 0.5 {
				pad := 18.0
				if (dir0.Y > 0 && dy >= 0) || (dir0.Y < 0 && dy <= 0) {
					adj1 = 100000.0 + pad/span*100000.0
				} else {
					adj1 = -pad / span * 100000.0
				}
			}
		}
		el.AdjustValues["adj1"] = adj1
	case "bentConnector4", "curvedConnector4":
		el.AdjustValues["adj1"] = 50000.0
		el.AdjustValues["adj2"] = 50000.0
	case "bentConnector5", "curvedConnector5":
		el.AdjustValues["adj1"] = 33333.0
		el.AdjustValues["adj2"] = 50000.0
		el.AdjustValues["adj3"] = 66667.0
	}
}

// addPart 向内存opcWriter写入部件字节与内容类型
// 入参: name 部件路径, contentType 内容类型, data 部件字节数据
// 返回: error 写入错误
func (a *pptxOPCWriterAdapter) addPart(name, contentType string, data []byte) error {
	a.ow.addPart(name, contentType, data)
	return nil
}

// setDefaultContentType 向内存opcWriter注册扩展名默认内容类型
// 入参: ext 文件扩展名, ct 默认内容类型
func (a *pptxOPCWriterAdapter) setDefaultContentType(ext, ct string) {
	a.ow.setDefaultContentType(ext, ct)
}

// addRootRel 向内存opcWriter添加根级包关系
// 入参: id 关系ID, relType 关系类型URI, target 目标部件路径
func (a *pptxOPCWriterAdapter) addRootRel(id, relType, target string) {
	a.ow.addRootRel(id, relType, target)
}

// addPartRel 向内存opcWriter添加带可选TargetMode的部件局部关系
// 入参: part 源部件路径, id 关系ID, relType 关系类型URI, target 目标路径或URI, targetMode 目标模式
func (a *pptxOPCWriterAdapter) addPartRel(part, id, relType, target, targetMode string) {
	a.ow.addPartRelWithMode(part, id, relType, target, targetMode)
}

// pptxAllocMedia 按内容哈希去重写入ppt/media/imageK.ext并返回相对slide的Target路径
// 入参: data 图像原始字节, format 显式声明格式
// 返回: string 相对幻灯片部件的媒体目标路径, bool 是否分配并写入成功
func (ctx *pptxWriteContext) pptxAllocMedia(data []byte, format string) (string, bool) {
	if len(data) == 0 || ctx.err != nil {
		return "", false
	}
	if ctx.mediaPool != nil {
		ext, ct := normalizeImageExtAndCT(data, format)
		partName, isNew := ctx.mediaPool.add(ext, data)
		if isNew {
			ctx.sink.setDefaultContentType(ext, ct)
			if err := ctx.sink.addPart(partName, "", data); err != nil {
				ctx.err = err
				return "", false
			}
		}
		return "../media/" + path.Base(partName), true
	}
	sum := sha256.Sum256(data)
	if existing, ok := ctx.mediaMap[sum]; ok {
		return existing, true
	}
	ext, ct := normalizeImageExtAndCT(data, format)
	ctx.mediaSeq++
	fileName := fmt.Sprintf("image%d.%s", ctx.mediaSeq, ext)
	partName := "ppt/media/" + fileName
	ctx.sink.setDefaultContentType(ext, ct)
	if err := ctx.sink.addPart(partName, "", data); err != nil {
		ctx.err = err
		return "", false
	}
	target := "../media/" + fileName
	ctx.mediaMap[sum] = target
	return target, true
}

// pptxRegisterLegacyAuthor 按名称去重注册传统批注作者并返回0基数字authorId
// 入参: name 作者姓名, initials 作者首字母缩写
// 返回: int 0基数字作者ID
func (ctx *pptxWriteContext) pptxRegisterLegacyAuthor(name, initials string) int {
	if name == "" {
		name = "Author"
	}
	if id, ok := ctx.legacyAuthorIdx[name]; ok {
		return id
	}
	id := ctx.nextLegacyAuthorID
	ctx.nextLegacyAuthorID++
	if initials == "" {
		initials = pptxAuthorInitials(name)
	}
	ctx.legacyAuthorIdx[name] = id
	ctx.legacyAuthors = append(ctx.legacyAuthors, pptxCommentAuthorEntry{
		numID:    id,
		name:     name,
		initials: initials,
	})
	return id
}

// pptxRegisterModernAuthor 按名称或ID去重注册Office 365现代批注作者并返回GUID格式authorId
// 入参: name 作者姓名, initials 作者首字母缩写, preferredID 优先使用的作者GUID
// 返回: string 现代批注作者GUID
func (ctx *pptxWriteContext) pptxRegisterModernAuthor(name, initials, preferredID string) string {
	if name == "" {
		name = "Author"
	}
	if id, ok := ctx.modernAuthorIDs[name]; ok {
		return id
	}
	id := preferredID
	if id == "" {
		id = fmt.Sprintf("{A0000000-0000-4000-8000-%012X}", len(ctx.modernAuthors)+1)
	}
	if initials == "" {
		initials = pptxAuthorInitials(name)
	}
	ctx.modernAuthorIDs[name] = id
	ctx.modernAuthors = append(ctx.modernAuthors, pptxCommentAuthorEntry{
		id:       id,
		name:     name,
		initials: initials,
	})
	return id
}

// pptxAllocChart 生成经典DrawingML图表或ChartEx扩展图表XML、配套内嵌Excel工作簿及附属样式部件写入OPC输出目标
// 入参: chart 图表数据模型
// 返回: string 相对幻灯片的图表目标路径, string 图表关系类型URI, bool 是否为ChartEx扩展图表, bool 是否分配并写入成功
func (ctx *pptxWriteContext) pptxAllocChart(chart *Chart) (string, string, bool, bool) {
	if chart == nil || ctx.err != nil {
		return "", "", false, false
	}
	ct, relType, extPrefix, isEx := chartPartMeta(chart)
	ctx.chartSeq++
	fileName := fmt.Sprintf("%s%d.xml", extPrefix, ctx.chartSeq)
	partName := "ppt/charts/" + fileName
	nextRel := 1
	extRID := ""
	if !isEx && chartShouldEmbedWorkbook(chart) {
		wbBytes := chart.ExternalWorkbook
		if len(wbBytes) == 0 {
			if built, berr := buildChartEmbeddedWorkbook(chart); berr == nil && len(built) > 0 {
				wbBytes = built
			}
		}
		if len(wbBytes) > 0 {
			ctx.embedSeq++
			embedFile := fmt.Sprintf("Microsoft_Excel_Worksheet%d.xlsx", ctx.embedSeq)
			embedPart := "ppt/embeddings/" + embedFile
			ctx.sink.setDefaultContentType("xlsx", pptxCTExcelPackage)
			if err := ctx.sink.addPart(embedPart, pptxCTExcelPackage, wbBytes); err != nil {
				ctx.err = err
				return "", "", false, false
			}
			extRID = "rId" + strconv.Itoa(nextRel)
			nextRel++
			ctx.sink.addPartRel(partName, extRID, pptxRelTypePackage, "../embeddings/"+embedFile, "")
		}
	}
	var data []byte
	if extRID != "" {
		data = buildChartSpaceXMLWithExternalRel(chart, extRID)
	} else {
		data = buildChartSpaceXML(chart)
	}
	if err := ctx.sink.addPart(partName, ct, data); err != nil {
		ctx.err = err
		return "", "", false, false
	}
	styleXML, colorXML := chartResolveAuxStyleParts(chart, isEx)
	if len(styleXML) > 0 {
		ctx.chartStyleSeq++
		sf := fmt.Sprintf("style%d.xml", ctx.chartStyleSeq)
		if err := ctx.sink.addPart("ppt/charts/"+sf, pptxCTChartStyle, styleXML); err != nil {
			ctx.err = err
			return "", "", false, false
		}
		ctx.sink.addPartRel(partName, "rId"+strconv.Itoa(nextRel), pptxRelTypeChartStyle, sf, "")
		nextRel++
	}
	if len(colorXML) > 0 {
		ctx.chartStyleSeq++
		cf := fmt.Sprintf("colors%d.xml", ctx.chartStyleSeq)
		if err := ctx.sink.addPart("ppt/charts/"+cf, pptxCTChartColorStyle, colorXML); err != nil {
			ctx.err = err
			return "", "", false, false
		}
		ctx.sink.addPartRel(partName, "rId"+strconv.Itoa(nextRel), pptxRelTypeChartColorStyle, cf, "")
	}
	return "../charts/" + fileName, relType, isEx, true
}

// pptxAllocRawPart 按内容哈希去重写入OLE对象、3D模型或现代扩展图形依赖的原始二进制/XML部件
// 入参: origPath 源OPC部件路径, ct 部件内容类型, data 部件字节数据
// 返回: string 目标包内规范化路径, bool 是否分配并写入成功
func (ctx *pptxWriteContext) pptxAllocRawPart(origPath, ct string, data []byte) (string, bool) {
	if len(data) == 0 || ctx.err != nil {
		return "", false
	}
	sum := sha256.Sum256(data)
	if existing, ok := ctx.rawPartMap[sum]; ok {
		cleanOrig := cleanOPCPartPath(origPath)
		if cleanOrig != "" {
			if ctx.rawPartWritten == nil {
				ctx.rawPartWritten = make(map[string]string)
			}
			ctx.rawPartWritten[cleanOrig] = existing
		}
		return existing, true
	}
	cleanOrig := cleanOPCPartPath(origPath)
	ext := strings.TrimPrefix(strings.ToLower(path.Ext(cleanOrig)), ".")
	if ext == "" {
		ext = "bin"
	}
	dir := "ppt/embeddings"
	if origDir := path.Dir(cleanOrig); strings.HasPrefix(strings.ToLower(origDir), "ppt/") {
		dir = origDir
	}
	ctx.rawPartSeq++
	partName := fmt.Sprintf("%s/rawPart%d.%s", dir, ctx.rawPartSeq, ext)
	if ct == "" {
		ct = "application/octet-stream"
	}
	ctx.sink.setDefaultContentType(ext, ct)
	if err := ctx.sink.addPart(partName, ct, data); err != nil {
		ctx.err = err
		return "", false
	}
	ctx.rawPartMap[sum] = partName
	if cleanOrig != "" {
		if ctx.rawPartWritten == nil {
			ctx.rawPartWritten = make(map[string]string)
		}
		ctx.rawPartWritten[cleanOrig] = partName
	}
	return partName, true
}

// pptxAllocAVMedia 按内容哈希去重写入ppt/media/mediaK.ext并返回相对slide的Target路径
// 入参: kind 媒体类别(audio或video), data 媒体原始字节, format 显式声明格式
// 返回: string 相对幻灯片部件的音视频目标路径, bool 是否分配并写入成功
func (ctx *pptxWriteContext) pptxAllocAVMedia(kind string, data []byte, format string) (string, bool) {
	if len(data) == 0 || ctx.err != nil {
		return "", false
	}
	sum := sha256.Sum256(data)
	if existing, ok := ctx.avMap[sum]; ok {
		return existing, true
	}
	ext, ct := pptxMediaExtAndCT(kind, format, data)
	ctx.avSeq++
	fileName := fmt.Sprintf("media%d.%s", ctx.avSeq, ext)
	partName := "ppt/media/" + fileName
	ctx.sink.setDefaultContentType(ext, ct)
	if err := ctx.sink.addPart(partName, "", data); err != nil {
		ctx.err = err
		return "", false
	}
	target := "../media/" + fileName
	ctx.avMap[sum] = target
	return target, true
}

// SetSize 设置演示文稿幻灯片逻辑宽高（单位pt）
// 入参: wPt 幻灯片宽度(pt), hPt 幻灯片高度(pt)
func (p *Presentation) SetSize(wPt, hPt float64) {
	if p == nil {
		return
	}
	if wPt > 0 {
		p.Width = wPt
	}
	if hPt > 0 {
		p.Height = hPt
	}
}

// SetProtection 设置演示文稿的只读修改保护配置，提供明文口令且未含哈希时自动派生SHA-512哈希，空配置清除保护
// 入参: prot 修改保护配置结构体
// 返回: error 参数或哈希计算错误
func (p *Presentation) SetProtection(prot PresentationProtection) error {
	if p == nil {
		return ErrNilArgument
	}
	if len(prot.Password) == 0 && len(prot.Hash.Hash) == 0 && prot.Hash.LegacyXOR == 0 {
		p.Protection = nil
		return nil
	}
	cp := pptxCloneProtectionPtr(&prot)
	if len(cp.Hash.Hash) == 0 && cp.Hash.LegacyXOR == 0 && len(cp.Password) > 0 {
		ph, err := hashProtectionPassword(cp.Password, "SHA-512", offCryptoDefaultSpinCount)
		if err != nil {
			return err
		}
		cp.Hash = ph
		cp.Password = nil
	}
	p.Protection = cp
	return nil
}

// VerifyProtectionPassword 校验给定口令是否匹配当前演示文稿的修改保护配置
// 入参: pw 待校验口令字节
// 返回: bool 口令是否匹配
func (p *Presentation) VerifyProtectionPassword(pw []byte) bool {
	if p == nil {
		return false
	}
	return p.Protection.VerifyPassword(pw)
}

// AddMaster 向演示文稿追加一个新幻灯片母版并返回其稳定指针
// 入参: name 新母版名称
// 返回: *SlideMaster 新增幻灯片母版指针
func (p *Presentation) AddMaster(name string) *SlideMaster {
	if p == nil {
		return nil
	}
	m := &SlideMaster{
		Name:     name,
		ColorMap: pptxCloneStringMap(pptxDefaultClrMap),
		Layouts:  []*SlideLayout{{Name: "Blank", Type: "blank"}},
	}
	p.Masters = append(p.Masters, m)
	return m
}

// DeleteMaster 删除指定索引处的幻灯片母版
// 入参: idx 待删除母版0基索引
// 返回: error 参数非法或索引越界错误
func (p *Presentation) DeleteMaster(idx int) error {
	if p == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(p.Masters) {
		return fmt.Errorf("%w: master index %d out of [0,%d)", ErrOutOfRange, idx, len(p.Masters))
	}
	copy(p.Masters[idx:], p.Masters[idx+1:])
	p.Masters[len(p.Masters)-1] = nil
	p.Masters = p.Masters[:len(p.Masters)-1]
	return nil
}

// FindLayout 按名称或类型在全演示文稿母版列表中查找首个匹配的版式指针
// 入参: nameOrType 目标版式名称或类型
// 返回: *SlideLayout 匹配的版式指针，未找到返回nil
func (p *Presentation) FindLayout(nameOrType string) *SlideLayout {
	if p == nil || nameOrType == "" {
		return nil
	}
	for _, m := range p.Masters {
		if m == nil {
			continue
		}
		for _, ly := range m.Layouts {
			if ly != nil && ly.Name == nameOrType {
				return ly
			}
		}
	}
	for _, m := range p.Masters {
		if m == nil {
			continue
		}
		for _, ly := range m.Layouts {
			if ly != nil && (strings.EqualFold(ly.Name, nameOrType) || strings.EqualFold(ly.Type, nameOrType)) {
				return ly
			}
		}
	}
	return nil
}

// AddSlide 向演示文稿追加一张新幻灯片并返回其稳定指针
// 返回: *Slide 新增幻灯片指针
func (p *Presentation) AddSlide() *Slide {
	if p == nil {
		return nil
	}
	sl := &Slide{}
	p.Slides = append(p.Slides, sl)
	return sl
}

// AddSlideWithLayoutRef 基于指定SlideLayout指针追加新幻灯片并自动实例化版式占位符返回稳定指针
// 入参: layout 目标幻灯片版式指针
// 返回: *Slide 新增幻灯片指针
func (p *Presentation) AddSlideWithLayoutRef(layout *SlideLayout) *Slide {
	if p == nil {
		return nil
	}
	sl := &Slide{
		layoutRef: layout,
	}
	if layout != nil {
		sl.LayoutName = layout.Name
		sl.layoutPath = layout.partPath
		sl.Elements = pptxInstantiateLayoutPlaceholders(layout)
	}
	p.Slides = append(p.Slides, sl)
	return sl
}

// AddSlideWithLayout 按版式名称或类型在多母版中匹配版式并自动实例化占位符追加新幻灯片
// 入参: layoutName 目标版式名称或类型
// 返回: *Slide 新增幻灯片指针
func (p *Presentation) AddSlideWithLayout(layoutName string) *Slide {
	if p == nil {
		return nil
	}
	if ly := p.FindLayout(layoutName); ly != nil {
		return p.AddSlideWithLayoutRef(ly)
	}
	sl := &Slide{
		LayoutName: layoutName,
	}
	p.Slides = append(p.Slides, sl)
	return sl
}

// AddSection 向演示文稿追加幻灯片分节定义并返回分节指针
// 入参: name 分节名称, slideIndices 归属该分节的0基幻灯片索引列表
// 返回: *SlideSection 新增分节指针
func (p *Presentation) AddSection(name string, slideIndices ...int) *SlideSection {
	if p == nil {
		return nil
	}
	used := make(map[string]bool, len(p.Sections))
	for _, sec := range p.Sections {
		if sec.ID != "" {
			used[strings.ToUpper(strings.TrimSpace(sec.ID))] = true
		}
	}
	seq := len(p.Sections) + 1
	id := ""
	for {
		cand := fmt.Sprintf("{%08X-5E00-4000-8000-%012X}", seq, seq)
		if !used[cand] {
			id = cand
			break
		}
		seq++
	}
	idxCopy := make([]int, len(slideIndices))
	copy(idxCopy, slideIndices)
	p.Sections = append(p.Sections, SlideSection{
		ID:           id,
		Name:         name,
		SlideIndices: idxCopy,
	})
	return &p.Sections[len(p.Sections)-1]
}

// DeleteSection 删除指定索引处的幻灯片分节定义
// 入参: idx 待删除分节0基索引
// 返回: error 参数非法或索引越界错误
func (p *Presentation) DeleteSection(idx int) error {
	if p == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(p.Sections) {
		return fmt.Errorf("%w: section index %d out of [0,%d)", ErrOutOfRange, idx, len(p.Sections))
	}
	copy(p.Sections[idx:], p.Sections[idx+1:])
	p.Sections = p.Sections[:len(p.Sections)-1]
	return nil
}

// AddCustomShow 向演示文稿追加自定义放映方案并返回其指针
// 入参: name 自定义放映名称, slideIndices 放映包含的0基幻灯片索引列表
// 返回: *CustomShow 新增自定义放映指针
func (p *Presentation) AddCustomShow(name string, slideIndices ...int) *CustomShow {
	if p == nil {
		return nil
	}
	maxID := uint32(0)
	for _, cs := range p.CustomShows {
		if cs.ID > maxID {
			maxID = cs.ID
		}
	}
	idxCopy := make([]int, len(slideIndices))
	copy(idxCopy, slideIndices)
	p.CustomShows = append(p.CustomShows, CustomShow{
		ID:           maxID + 1,
		Name:         name,
		SlideIndices: idxCopy,
	})
	return &p.CustomShows[len(p.CustomShows)-1]
}

// DeleteCustomShow 删除指定索引处的自定义放映方案
// 入参: idx 待删除自定义放映0基索引
// 返回: error 参数非法或索引越界错误
func (p *Presentation) DeleteCustomShow(idx int) error {
	if p == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(p.CustomShows) {
		return fmt.Errorf("%w: custom show index %d out of [0,%d)", ErrOutOfRange, idx, len(p.CustomShows))
	}
	copy(p.CustomShows[idx:], p.CustomShows[idx+1:])
	p.CustomShows = p.CustomShows[:len(p.CustomShows)-1]
	return nil
}

// InsertSlide 在指定位置插入给定幻灯片指针并同步维护分节与自定义放映索引
// 入参: idx 插入目标0基索引, slide 待插入幻灯片指针
// 返回: error 参数非法或索引越界错误
func (p *Presentation) InsertSlide(idx int, slide *Slide) error {
	if p == nil || slide == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx > len(p.Slides) {
		return fmt.Errorf("%w: slide insert index %d out of [0,%d]", ErrOutOfRange, idx, len(p.Slides))
	}
	p.Slides = append(p.Slides, nil)
	copy(p.Slides[idx+1:], p.Slides[idx:])
	p.Slides[idx] = slide
	for i := range p.Sections {
		p.Sections[i].SlideIndices = pptxShiftIndicesOnInsert(p.Sections[i].SlideIndices, idx)
	}
	for i := range p.CustomShows {
		p.CustomShows[i].SlideIndices = pptxShiftIndicesOnInsert(p.CustomShows[i].SlideIndices, idx)
	}
	return nil
}

// DeleteSlide 删除指定索引处的幻灯片并同步清理分节与自定义放映中的悬空引用
// 入参: idx 待删除幻灯片0基索引
// 返回: error 参数非法或索引越界错误
func (p *Presentation) DeleteSlide(idx int) error {
	if p == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(p.Slides) {
		return fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, idx, len(p.Slides))
	}
	copy(p.Slides[idx:], p.Slides[idx+1:])
	p.Slides[len(p.Slides)-1] = nil
	p.Slides = p.Slides[:len(p.Slides)-1]
	for i := range p.Sections {
		p.Sections[i].SlideIndices = pptxShiftIndicesOnDelete(p.Sections[i].SlideIndices, idx)
	}
	for i := range p.CustomShows {
		p.CustomShows[i].SlideIndices = pptxShiftIndicesOnDelete(p.CustomShows[i].SlideIndices, idx)
	}
	return nil
}

// CloneSlide 深拷贝指定索引处的幻灯片并插入到其后方同时同步分节与自定义放映索引
// 入参: idx 源幻灯片0基索引
// 返回: *Slide 克隆后的幻灯片指针, error 参数非法或索引越界错误
func (p *Presentation) CloneSlide(idx int) (*Slide, error) {
	if p == nil {
		return nil, ErrNilArgument
	}
	if idx < 0 || idx >= len(p.Slides) || p.Slides[idx] == nil {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, idx, len(p.Slides))
	}
	cloned := pptxCloneSlidePtr(p.Slides[idx])
	dstIdx := idx + 1
	p.Slides = append(p.Slides, nil)
	copy(p.Slides[dstIdx+1:], p.Slides[dstIdx:])
	p.Slides[dstIdx] = cloned
	for i := range p.Sections {
		p.Sections[i].SlideIndices = pptxShiftIndicesOnInsert(p.Sections[i].SlideIndices, dstIdx)
	}
	for i := range p.CustomShows {
		p.CustomShows[i].SlideIndices = pptxShiftIndicesOnInsert(p.CustomShows[i].SlideIndices, dstIdx)
	}
	return cloned, nil
}

// MoveSlide 将指定索引处的幻灯片移动至目标索引位置并同步更新分节与自定义放映索引
// 入参: from 源幻灯片0基索引, to 目标0基索引
// 返回: error 参数非法或索引越界错误
func (p *Presentation) MoveSlide(from, to int) error {
	if p == nil {
		return ErrNilArgument
	}
	if from < 0 || from >= len(p.Slides) || to < 0 || to >= len(p.Slides) {
		return fmt.Errorf("%w: slide move indices (%d -> %d) out of [0,%d)", ErrOutOfRange, from, to, len(p.Slides))
	}
	if from == to {
		return nil
	}
	sl := p.Slides[from]
	if from < to {
		copy(p.Slides[from:to], p.Slides[from+1:to+1])
	} else {
		copy(p.Slides[to+1:from+1], p.Slides[to:from])
	}
	p.Slides[to] = sl
	for i := range p.Sections {
		p.Sections[i].SlideIndices = pptxShiftIndicesOnMove(p.Sections[i].SlideIndices, from, to)
	}
	for i := range p.CustomShows {
		p.CustomShows[i].SlideIndices = pptxShiftIndicesOnMove(p.CustomShows[i].SlideIndices, from, to)
	}
	return nil
}

// ReorderSlides 按指定0基排列切片重新排序全部幻灯片并同步重映射分节与自定义放映索引
// 入参: order 新的0基源索引排列切片
// 返回: error 参数非法或排列无效错误
func (p *Presentation) ReorderSlides(order []int) error {
	if p == nil {
		return ErrNilArgument
	}
	n := len(p.Slides)
	if len(order) != n {
		return fmt.Errorf("%w: reorder length %d does not match slide count %d", ErrOutOfRange, len(order), n)
	}
	seen := make([]bool, n)
	next := make([]*Slide, n)
	oldToNew := make([]int, n)
	for i, src := range order {
		if src < 0 || src >= n || seen[src] {
			return fmt.Errorf("%w: invalid reorder index %d", ErrOutOfRange, src)
		}
		seen[src] = true
		next[i] = p.Slides[src]
		oldToNew[src] = i
	}
	p.Slides = next
	for i := range p.Sections {
		p.Sections[i].SlideIndices = pptxRemapIndicesOnReorder(p.Sections[i].SlideIndices, oldToNew)
	}
	for i := range p.CustomShows {
		p.CustomShows[i].SlideIndices = pptxRemapIndicesOnReorder(p.CustomShows[i].SlideIndices, oldToNew)
	}
	return nil
}

// ImportSlide 从源演示文稿深度导入指定幻灯片并自动去重迁移其母版、版式、主题、媒体、图表、SmartArt、内嵌字体与表样式
// 入参: src 源演示文稿指针, slideIdx 源幻灯片0基索引
// 返回: *Slide 导入后新增的幻灯片指针, error 参数非法或索引越界错误
func (p *Presentation) ImportSlide(src *Presentation, slideIdx int) (*Slide, error) {
	if p == nil || src == nil {
		return nil, ErrNilArgument
	}
	if slideIdx < 0 || slideIdx >= len(src.Slides) || src.Slides[slideIdx] == nil {
		return nil, fmt.Errorf("%w: slide index %d out of [0,%d)", ErrOutOfRange, slideIdx, len(src.Slides))
	}
	srcSlide := src.Slides[slideIdx]
	clonedSlide := pptxCloneSlidePtr(srcSlide)
	pptxClearSlideSrcBindings(clonedSlide)
	srcMaster, srcLayout := pptxFindSourceLayoutAndMaster(src, srcSlide)
	if srcMaster != nil {
		srcMasterWithTheme := pptxCloneSlideMasterPtr(srcMaster)
		if srcMasterWithTheme.Theme == nil && src.Theme != nil {
			srcMasterWithTheme.Theme = pptxCloneThemePublicPtr(src.Theme)
		}
		srcMasterSig := pptxMasterCoreSignature(srcMasterWithTheme)
		var dstMaster *SlideMaster
		for _, m := range p.Masters {
			if m != nil && pptxMasterCoreSignature(m) == srcMasterSig {
				dstMaster = m
				break
			}
		}
		if dstMaster == nil {
			dstMaster = srcMasterWithTheme
			dstMaster.Layouts = nil
			dstMaster.partPath = ""
			dstMaster.themePath = ""
			dstMaster.rawXML = nil
			p.Masters = append(p.Masters, dstMaster)
		}
		if srcLayout != nil {
			srcLySig := pptxLayoutSignature(srcLayout)
			var dstLayout *SlideLayout
			for _, ly := range dstMaster.Layouts {
				if ly != nil && pptxLayoutSignature(ly) == srcLySig {
					dstLayout = ly
					break
				}
			}
			if dstLayout == nil {
				dstLayout = pptxCloneSlideLayoutPtr(srcLayout)
				dstLayout.partPath = ""
				dstLayout.themeOvrPath = ""
				dstLayout.rawXML = nil
				dstMaster.Layouts = append(dstMaster.Layouts, dstLayout)
			}
			clonedSlide.layoutRef = dstLayout
			clonedSlide.LayoutName = dstLayout.Name
		} else if len(dstMaster.Layouts) == 0 {
			blank := &SlideLayout{Name: "Blank", Type: "blank"}
			dstMaster.Layouts = append(dstMaster.Layouts, blank)
			clonedSlide.layoutRef = blank
			clonedSlide.LayoutName = blank.Name
		}
	} else if src.Theme != nil && p.Theme == nil {
		p.Theme = pptxCloneThemePublicPtr(src.Theme)
	}
	pptxMergeUniqueEmbeddedFonts(p, src.EmbeddedFonts)
	pptxMergeUniqueTableStyles(p, src.TableStyles)
	p.Slides = append(p.Slides, clonedSlide)
	return clonedSlide, nil
}

// MergePresentation 将源演示文稿的全部幻灯片、母版版式、资源、分节与自定义放映深度合并至当前演示文稿末尾
// 入参: src 源演示文稿指针
// 返回: error 参数非法或导入错误
func (p *Presentation) MergePresentation(src *Presentation) error {
	if p == nil || src == nil {
		return ErrNilArgument
	}
	baseOffset := len(p.Slides)
	indexMap := make(map[int]int, len(src.Slides))
	for i := range src.Slides {
		if src.Slides[i] == nil {
			continue
		}
		if _, err := p.ImportSlide(src, i); err != nil {
			return err
		}
		indexMap[i] = len(p.Slides) - 1
	}
	for _, sec := range src.Sections {
		var mapped []int
		for _, oldIdx := range sec.SlideIndices {
			if newIdx, ok := indexMap[oldIdx]; ok {
				mapped = append(mapped, newIdx)
			}
		}
		if len(mapped) > 0 || len(sec.SlideIndices) == 0 {
			p.AddSection(sec.Name, mapped...)
		}
	}
	for _, cs := range src.CustomShows {
		var mapped []int
		for _, oldIdx := range cs.SlideIndices {
			if newIdx, ok := indexMap[oldIdx]; ok {
				mapped = append(mapped, newIdx)
			}
		}
		if len(mapped) > 0 {
			p.AddCustomShow(cs.Name, mapped...)
		}
	}
	if baseOffset == 0 && p.NotesMaster == nil && src.NotesMaster != nil {
		p.NotesMaster = pptxCloneNotesMasterPtr(src.NotesMaster)
		p.NotesMaster.partPath = ""
		p.NotesMaster.themePath = ""
		p.NotesMaster.rawXML = nil
	}
	if baseOffset == 0 && p.HandoutMaster == nil && src.HandoutMaster != nil {
		p.HandoutMaster = pptxCloneHandoutMasterPtr(src.HandoutMaster)
		p.HandoutMaster.partPath = ""
		p.HandoutMaster.themePath = ""
		p.HandoutMaster.rawXML = nil
	}
	return nil
}

// ReplaceText 对整份演示文稿全部幻灯片（含图表与备注）、母版、版式及页眉页脚占位符执行模板跨Run文本替换并返回总替换次数
// 入参: replacements 待替换文本键值映射表
// 返回: int 累计替换总次数
func (p *Presentation) ReplaceText(replacements map[string]string) int {
	if p == nil || len(replacements) == 0 {
		return 0
	}
	keys := pptxSortedReplaceKeys(replacements)
	if len(keys) == 0 {
		return 0
	}
	total := 0
	for _, sl := range p.Slides {
		if sl != nil {
			total += sl.ReplaceText(replacements)
		}
	}
	repElems := func(elems []SlideElement, phs []*SlideElement) {
		for i := range elems {
			total += pptxReplaceElementText(&elems[i], keys, replacements)
		}
		for _, ph := range phs {
			total += pptxReplaceElementText(ph, keys, replacements)
		}
	}
	for _, m := range p.Masters {
		if m == nil {
			continue
		}
		repElems(m.Elements, m.Placeholders)
		for _, ly := range m.Layouts {
			if ly != nil {
				repElems(ly.Elements, ly.Placeholders)
			}
		}
	}
	if p.NotesMaster != nil {
		repElems(p.NotesMaster.Elements, p.NotesMaster.Placeholders)
	}
	if p.HandoutMaster != nil {
		repElems(p.HandoutMaster.Elements, p.HandoutMaster.Placeholders)
	}
	return total
}

// FindText 跨Run在整份演示文稿全部幻灯片（含图表、文本框、形状、表格、组合元素与备注）以及母版、版式和页眉页脚占位符中查找匹配文本
// 入参: query 搜索关键字
// 返回: []SlideTextMatch 匹配结果列表
func (p *Presentation) FindText(query string) []SlideTextMatch {
	if p == nil || query == "" {
		return nil
	}
	var matches []SlideTextMatch
	for si, sl := range p.Slides {
		if sl != nil {
			pptxFindSlideText(sl, si, query, &matches)
		}
	}
	findElems := func(elems []SlideElement, phs []*SlideElement) {
		for ei := range elems {
			pptxFindElementText(&elems[ei], query, -1, ei, &matches)
		}
		for pi, ph := range phs {
			pptxFindElementText(ph, query, -1, len(elems)+pi, &matches)
		}
	}
	for _, m := range p.Masters {
		if m == nil {
			continue
		}
		findElems(m.Elements, m.Placeholders)
		for _, ly := range m.Layouts {
			if ly != nil {
				findElems(ly.Elements, ly.Placeholders)
			}
		}
	}
	if p.NotesMaster != nil {
		findElems(p.NotesMaster.Elements, p.NotesMaster.Placeholders)
	}
	if p.HandoutMaster != nil {
		findElems(p.HandoutMaster.Elements, p.HandoutMaster.Placeholders)
	}
	return matches
}

// ReplaceTextRegexp 跨Run使用正则表达式替换整份演示文稿全部幻灯片（含图表与备注）、母版、版式及页眉页脚中的匹配文本并返回替换总次数
// 入参: re 编译后的正则表达式, repl 支持捕获组展开的替换模板
// 返回: int 累计替换总次数
func (p *Presentation) ReplaceTextRegexp(re *regexp.Regexp, repl string) int {
	if p == nil || re == nil {
		return 0
	}
	total := 0
	for _, sl := range p.Slides {
		if sl != nil {
			total += sl.ReplaceTextRegexp(re, repl)
		}
	}
	repElems := func(elems []SlideElement, phs []*SlideElement) {
		for i := range elems {
			total += pptxReplaceElementRegexp(&elems[i], re, repl)
		}
		for _, ph := range phs {
			total += pptxReplaceElementRegexp(ph, re, repl)
		}
	}
	for _, m := range p.Masters {
		if m == nil {
			continue
		}
		repElems(m.Elements, m.Placeholders)
		for _, ly := range m.Layouts {
			if ly != nil {
				repElems(ly.Elements, ly.Placeholders)
			}
		}
	}
	if p.NotesMaster != nil {
		repElems(p.NotesMaster.Elements, p.NotesMaster.Placeholders)
	}
	if p.HandoutMaster != nil {
		repElems(p.HandoutMaster.Elements, p.HandoutMaster.Placeholders)
	}
	return total
}

// WriteTo 将Presentation按默认选项序列化为符合ECMA-376的PPTX输出并实现标准io.WriterTo Interface
// 入参: w 目标输出流
// 返回: int64 写入字节数, error 参数或写出错误
func (p *Presentation) WriteTo(w io.Writer) (int64, error) {
	return pptxWritePresentation(context.Background(), p, w)
}

// WriteToWithOptions 将Presentation按自定义选项序列化为符合ECMA-376的明文或流式AES/Standard加密PPTX输出
// 入参: w 目标输出流, opts 可选写出配置项
// 返回: int64 写入字节数, error 参数或写出错误
func (p *Presentation) WriteToWithOptions(w io.Writer, opts ...WriteOption) (int64, error) {
	return pptxWritePresentation(context.Background(), p, w, opts...)
}

// WriteToContext 携带Context将Presentation序列化为符合ECMA-376的PPTX输出并在关键节点响应取消信号（若演示文稿来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消Context，nil采用Background, w 目标输出流, opts 可选写出配置项
// 返回: int64 写入字节数, error 参数、取消或写出错误
func (p *Presentation) WriteToContext(ctx context.Context, w io.Writer, opts ...WriteOption) (int64, error) {
	return pptxWritePresentation(ctx, p, w, opts...)
}

// SaveFile 将Presentation保存至指定本地PPTX文件路径（支持明文与加密选项）
// 入参: path 目标文件路径, opts 可选写出配置项
// 返回: error 参数或保存错误
func (p *Presentation) SaveFile(path string, opts ...WriteOption) error {
	return p.SaveFileContext(context.Background(), path, opts...)
}

// SaveFileContext 携带Context将Presentation保存至指定本地PPTX文件路径（原地覆写先写临时文件再原子替换；若演示文稿来自Reader且启用增量保真，底层Reader须保持打开直至写出完成）
// 入参: ctx 取消Context，nil采用Background, path 目标文件路径, opts 可选写出配置项
// 返回: error 参数、取消或保存错误
func (p *Presentation) SaveFileContext(ctx context.Context, path string, opts ...WriteOption) error {
	if p == nil {
		return ErrNilArgument
	}
	return saveOOXMLFileAtomic(ctx, path, func(w io.Writer) (int64, error) {
		return p.WriteToContext(ctx, w, opts...)
	})
}

// AddLayout 向当前幻灯片母版追加一个新版式并返回其稳定指针
// 入参: name 版式名称, layoutType 版式类型(如blank/title/obj等)
// 返回: *SlideLayout 新增版式指针
func (m *SlideMaster) AddLayout(name, layoutType string) *SlideLayout {
	if m == nil {
		return nil
	}
	if layoutType == "" {
		layoutType = "blank"
	}
	if name == "" {
		name = layoutType
	}
	ly := &SlideLayout{
		Name: name,
		Type: layoutType,
	}
	m.Layouts = append(m.Layouts, ly)
	return ly
}

// DeleteLayout 删除当前幻灯片母版中指定索引处的版式
// 入参: idx 待删除版式0基索引
// 返回: error 参数非法或索引越界错误
func (m *SlideMaster) DeleteLayout(idx int) error {
	if m == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(m.Layouts) {
		return fmt.Errorf("%w: layout index %d out of [0,%d)", ErrOutOfRange, idx, len(m.Layouts))
	}
	copy(m.Layouts[idx:], m.Layouts[idx+1:])
	m.Layouts[len(m.Layouts)-1] = nil
	m.Layouts = m.Layouts[:len(m.Layouts)-1]
	return nil
}

// FindLayout 按名称或类型在当前幻灯片母版中查找首个匹配的版式指针
// 入参: nameOrType 目标版式名称或类型
// 返回: *SlideLayout 匹配的版式指针，未找到返回nil
func (m *SlideMaster) FindLayout(nameOrType string) *SlideLayout {
	if m == nil || nameOrType == "" {
		return nil
	}
	for _, ly := range m.Layouts {
		if ly != nil && ly.Name == nameOrType {
			return ly
		}
	}
	for _, ly := range m.Layouts {
		if ly != nil && (strings.EqualFold(ly.Name, nameOrType) || strings.EqualFold(ly.Type, nameOrType)) {
			return ly
		}
	}
	return nil
}

// ReplaceText 对单张幻灯片中的文本框、形状、表格、组合子元素及演讲者备注（含富文本备注）执行跨Run文本替换
// 入参: replacements 待替换文本键值映射表
// 返回: int 累计替换次数
func (s *Slide) ReplaceText(replacements map[string]string) int {
	if s == nil || len(replacements) == 0 {
		return 0
	}
	keys := pptxSortedReplaceKeys(replacements)
	if len(keys) == 0 {
		return 0
	}
	total := 0
	for _, el := range s.Elements {
		if el != nil {
			total += pptxReplaceElementText(el, keys, replacements)
		}
	}
	if len(s.NotesParagraphs) > 0 {
		n := pptxReplaceParagraphsText(s.NotesParagraphs, keys, replacements)
		if n > 0 {
			s.Notes = pptxParagraphsPlainText(s.NotesParagraphs)
			s.notesSnap = s.Notes
			total += n
		}
	} else if s.Notes != "" {
		rep, n := pptxReplacePlainText(s.Notes, keys, replacements)
		if n > 0 {
			s.Notes = rep
			total += n
		}
	}
	return total
}

// FindText 跨Run在单张幻灯片（含文本框、形状、表格、组合元素与演讲者备注）中查找匹配文本（结果中SlideIndex恒为0）
// 入参: query 搜索关键字
// 返回: []SlideTextMatch 匹配结果列表
func (s *Slide) FindText(query string) []SlideTextMatch {
	if s == nil || query == "" {
		return nil
	}
	var matches []SlideTextMatch
	pptxFindSlideText(s, 0, query, &matches)
	return matches
}

// ReplaceTextRegexp 跨Run使用正则表达式替换单张幻灯片中的匹配文本（含文本框、形状、表格、组合元素与备注）并返回替换总次数
// 入参: re 编译后的正则表达式, repl 支持捕获组展开的替换模板
// 返回: int 累计替换次数
func (s *Slide) ReplaceTextRegexp(re *regexp.Regexp, repl string) int {
	if s == nil || re == nil {
		return 0
	}
	total := 0
	for _, el := range s.Elements {
		if el != nil {
			total += pptxReplaceElementRegexp(el, re, repl)
		}
	}
	if len(s.NotesParagraphs) > 0 {
		n := pptxReplaceParagraphsRegexp(s.NotesParagraphs, re, repl)
		if n > 0 {
			s.Notes = pptxParagraphsPlainText(s.NotesParagraphs)
			s.notesSnap = s.Notes
			total += n
		}
	} else if s.Notes != "" {
		rep, n := pptxReplacePlainTextRegexp(s.Notes, re, repl)
		if n > 0 {
			s.Notes = rep
			total += n
		}
	}
	return total
}

// SetNotes 设置单张幻灯片演讲者备注纯文本并同步联动NotesParagraphs
// 入参: text 演讲者备注纯文本
// 返回: error 参数非法错误
func (s *Slide) SetNotes(text string) error {
	if s == nil {
		return ErrNilArgument
	}
	s.Notes = text
	if text == "" {
		s.NotesParagraphs = nil
		s.notesSnap = ""
		return nil
	}
	lines := strings.Split(text, "\n")
	paras := make([]SlideParagraph, len(lines))
	for i, line := range lines {
		paras[i] = SlideParagraph{
			Align: "left",
			Runs:  []SlideRun{{Text: line, FontFamily: "Calibri", FontSize: 12, Color: gfxgo.Black}},
		}
	}
	s.NotesParagraphs = paras
	s.notesSnap = text
	return nil
}

// SetNotesParagraphs 设置单张幻灯片演讲者备注富文本段落并同步更新纯文本Notes
// 入参: paras 演讲者备注富文本段落列表
// 返回: error 参数非法错误
func (s *Slide) SetNotesParagraphs(paras []SlideParagraph) error {
	if s == nil {
		return ErrNilArgument
	}
	s.NotesParagraphs = pptxCloneParagraphs(paras)
	s.Notes = pptxParagraphsPlainText(s.NotesParagraphs)
	s.notesSnap = s.Notes
	return nil
}

// AddComment 向幻灯片追加一条传统批注并返回批注指针
// 入参: author 批注作者姓名, text 批注正文内容, pos 批注锚点坐标(pt)
// 返回: *SlideComment 新增批注指针
func (s *Slide) AddComment(author, text string, pos gfxgo.Point) *SlideComment {
	if s == nil {
		return nil
	}
	used := make(map[string]bool, len(s.Comments))
	nextNum := 1
	for _, c := range s.Comments {
		if c.ID != "" {
			used[c.ID] = true
			if n, err := strconv.Atoi(c.ID); err == nil && n >= nextNum {
				nextNum = n + 1
			}
		}
		for _, rp := range c.Replies {
			if rp.ID != "" {
				used[rp.ID] = true
			}
		}
	}
	for used[strconv.Itoa(nextNum)] {
		nextNum++
	}
	s.Comments = append(s.Comments, SlideComment{
		ID:       strconv.Itoa(nextNum),
		Author:   author,
		Initials: pptxAuthorInitials(author),
		Date:     time.Now().UTC().Format("2006-01-02T15:04:05.000"),
		Position: pos,
		Text:     text,
	})
	return &s.Comments[len(s.Comments)-1]
}

// AddThreadedComment 向幻灯片追加一条Office 365现代线程批注并返回批注指针
// 入参: author 批注作者姓名, text 批注正文内容, pos 批注锚点坐标(pt)
// 返回: *SlideComment 新增线程批注指针
func (s *Slide) AddThreadedComment(author, text string, pos gfxgo.Point) *SlideComment {
	if s == nil {
		return nil
	}
	used := make(map[string]bool, len(s.Comments))
	for _, c := range s.Comments {
		if c.ID != "" {
			used[strings.ToUpper(strings.TrimSpace(c.ID))] = true
		}
		for _, rp := range c.Replies {
			if rp.ID != "" {
				used[strings.ToUpper(strings.TrimSpace(rp.ID))] = true
			}
		}
	}
	seq := len(s.Comments) + 1
	id := ""
	for {
		cand := fmt.Sprintf("{C0000000-0000-4000-8000-%012X}", seq)
		if !used[cand] {
			id = cand
			break
		}
		seq++
	}
	s.Comments = append(s.Comments, SlideComment{
		ID:       id,
		Author:   author,
		Initials: pptxAuthorInitials(author),
		Date:     time.Now().UTC().Format("2006-01-02T15:04:05.000"),
		Position: pos,
		Text:     text,
		Status:   "active",
		Threaded: true,
	})
	return &s.Comments[len(s.Comments)-1]
}

// DeleteComment 按ID删除幻灯片中的传统或现代线程批注（同时支持删除嵌套回复）
// 入参: id 目标批注或回复ID
// 返回: error 参数非法或未找到错误
func (s *Slide) DeleteComment(id string) error {
	if s == nil || id == "" {
		return ErrNilArgument
	}
	for i := range s.Comments {
		if s.Comments[i].ID == id {
			copy(s.Comments[i:], s.Comments[i+1:])
			s.Comments = s.Comments[:len(s.Comments)-1]
			return nil
		}
		for ri := range s.Comments[i].Replies {
			if s.Comments[i].Replies[ri].ID == id {
				copy(s.Comments[i].Replies[ri:], s.Comments[i].Replies[ri+1:])
				s.Comments[i].Replies = s.Comments[i].Replies[:len(s.Comments[i].Replies)-1]
				return nil
			}
		}
	}
	return fmt.Errorf("%w: comment %q", ErrNotFound, id)
}

// ResolveComment 更新幻灯片中指定现代线程批注的已解决或激活状态
// 入参: id 目标批注ID, resolved 是否标记为已解决
// 返回: error 参数非法或未找到错误
func (s *Slide) ResolveComment(id string, resolved bool) error {
	if s == nil || id == "" {
		return ErrNilArgument
	}
	for i := range s.Comments {
		if s.Comments[i].ID == id {
			s.Comments[i].Threaded = true
			if resolved {
				s.Comments[i].Status = "resolved"
			} else {
				s.Comments[i].Status = "active"
			}
			return nil
		}
	}
	return fmt.Errorf("%w: comment %q", ErrNotFound, id)
}

// AddAnimation 向幻灯片追加一条结构化对象动画并返回动画配置指针
// 入参: anim 结构化动画模型
// 返回: *SlideAnimation 新增动画指针
func (s *Slide) AddAnimation(anim SlideAnimation) *SlideAnimation {
	if s == nil {
		return nil
	}
	s.Animations = append(s.Animations, anim)
	return &s.Animations[len(s.Animations)-1]
}

// DeleteAnimation 删除幻灯片中指定索引处的结构化对象动画
// 入参: idx 待删除动画0基索引
// 返回: error 参数非法或索引越界错误
func (s *Slide) DeleteAnimation(idx int) error {
	if s == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Animations) {
		return fmt.Errorf("%w: animation index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Animations))
	}
	copy(s.Animations[idx:], s.Animations[idx+1:])
	s.Animations = s.Animations[:len(s.Animations)-1]
	if len(s.Animations) == 0 {
		s.TimingRawXML = nil
		s.timingRels = nil
	}
	return nil
}

// nextShapeID 扫描当前幻灯片及组合子树中的最大ShapeID并返回下一个唯一非零编号（最小为2）
// 返回: uint32 新分配的唯一非零ShapeID
func (s *Slide) nextShapeID() uint32 {
	maxID := uint32(1)
	var scan func(el *SlideElement)
	scan = func(el *SlideElement) {
		if el == nil {
			return
		}
		if el.ShapeID > maxID {
			maxID = el.ShapeID
		}
		for i := range el.Children {
			scan(&el.Children[i])
		}
	}
	if s != nil {
		for _, el := range s.Elements {
			scan(el)
		}
	}
	return maxID + 1
}

// AddTextBox 向幻灯片追加自动折行文本框并返回元素稳定指针
// 入参: bounds 文本框位置与尺寸(pt), text 初始纯文本内容
// 返回: *SlideElement 新增文本框元素指针
func (s *Slide) AddTextBox(bounds gfxgo.Rect, text string) *SlideElement {
	if s == nil {
		return nil
	}
	lines := strings.Split(text, "\n")
	paras := make([]SlideParagraph, len(lines))
	for i, line := range lines {
		paras[i] = SlideParagraph{
			Align: "left",
			Runs: []SlideRun{{
				Text:       line,
				FontFamily: "Calibri",
				FontSize:   pptxDefaultFontSizePt,
				Color:      gfxgo.Black,
			}},
		}
	}
	el := &SlideElement{
		ShapeID:     s.nextShapeID(),
		Kind:        "textbox",
		Name:        fmt.Sprintf("TextBox %d", len(s.Elements)+1),
		Bounds:      bounds,
		PresetGeom:  "rect",
		Paragraphs:  paras,
		TextPadding: [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
		TextVAlign:  "top",
		TextWrap:    true,
	}
	s.Elements = append(s.Elements, el)
	return el
}

// AddShape 向幻灯片追加DrawingML预设矢量形状并返回元素稳定指针
// 入参: preset 预设几何类型名, bounds 形状位置与尺寸(pt), fill 填充画刷配置, stroke 描边样式配置
// 返回: *SlideElement 新增形状元素指针
func (s *Slide) AddShape(preset string, bounds gfxgo.Rect, fill *ScenePaint, stroke *SceneStroke) *SlideElement {
	if s == nil {
		return nil
	}
	if preset == "" {
		preset = "rect"
	}
	el := &SlideElement{
		ShapeID:     s.nextShapeID(),
		Kind:        "shape",
		Name:        fmt.Sprintf("Shape %d", len(s.Elements)+1),
		Bounds:      bounds,
		Fill:        cloneScenePaintPtr(fill),
		Stroke:      cloneSceneStrokePtr(stroke),
		PresetGeom:  preset,
		TextPadding: [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
		TextVAlign:  "middle",
		TextWrap:    true,
	}
	s.Elements = append(s.Elements, el)
	return el
}

// AddCustomShape 向幻灯片追加基于任意gfxgo.Path自定义几何的矢量形状并返回元素稳定指针
// 入参: customPath 自定义矢量路径, bounds 形状位置与尺寸(pt), fill 填充画刷配置, stroke 描边样式配置
// 返回: *SlideElement 新增自定义形状元素指针
func (s *Slide) AddCustomShape(customPath gfxgo.Path, bounds gfxgo.Rect, fill *ScenePaint, stroke *SceneStroke) *SlideElement {
	if s == nil {
		return nil
	}
	cp := customPath
	el := &SlideElement{
		ShapeID:     s.nextShapeID(),
		Kind:        "shape",
		Name:        fmt.Sprintf("CustomShape %d", len(s.Elements)+1),
		Bounds:      bounds,
		Fill:        cloneScenePaintPtr(fill),
		Stroke:      cloneSceneStrokePtr(stroke),
		CustomPath:  &cp,
		TextPadding: [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
		TextVAlign:  "middle",
		TextWrap:    true,
	}
	s.Elements = append(s.Elements, el)
	return el
}

// AddImage 向幻灯片追加位图或内嵌矢量图像并返回元素稳定指针
// 入参: bounds 图像位置与尺寸(pt), data 图像原始字节, format 图像格式或扩展名
// 返回: *SlideElement 新增图像元素指针
func (s *Slide) AddImage(bounds gfxgo.Rect, data []byte, format string) *SlideElement {
	if s == nil {
		return nil
	}
	cp := bytes.Clone(data)
	if format == "" {
		format, _ = detectMediaExtAndMIME(cp, "")
	}
	var svgData []byte
	if strings.EqualFold(strings.TrimPrefix(strings.TrimSpace(format), "."), "svg") {
		svgData = bytes.Clone(cp)
	}
	el := &SlideElement{
		ShapeID:     s.nextShapeID(),
		Kind:        "image",
		Name:        fmt.Sprintf("Picture %d", len(s.Elements)+1),
		Bounds:      bounds,
		PresetGeom:  "rect",
		ImageData:   cp,
		ImageFormat: format,
		SVGData:     svgData,
	}
	s.Elements = append(s.Elements, el)
	return el
}

// AddTable 向幻灯片追加原生表格并预初始化对应行列单元格矩阵
// 入参: bounds 表格位置与尺寸(pt), colWidths 各列宽度切片(pt), rowHeights 各行高度切片(pt)
// 返回: *SlideElement 新增表格元素指针
func (s *Slide) AddTable(bounds gfxgo.Rect, colWidths, rowHeights []float64) *SlideElement {
	if s == nil {
		return nil
	}
	nCols := len(colWidths)
	nRows := len(rowHeights)
	cw := make([]float64, nCols)
	copy(cw, colWidths)
	rh := make([]float64, nRows)
	copy(rh, rowHeights)
	rows := make([][]SlideTableCell, nRows)
	for r := 0; r < nRows; r++ {
		rows[r] = make([]SlideTableCell, nCols)
		for c := 0; c < nCols; c++ {
			rows[r][c] = SlideTableCell{
				RowSpan: 1,
				ColSpan: 1,
				VAlign:  "middle",
				Padding: [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
			}
		}
	}
	el := &SlideElement{
		ShapeID: s.nextShapeID(),
		Kind:    "table",
		Name:    fmt.Sprintf("Table %d", len(s.Elements)+1),
		Bounds:  bounds,
		Table: &SlideTable{
			ColWidths:  cw,
			RowHeights: rh,
			Rows:       rows,
		},
	}
	s.Elements = append(s.Elements, el)
	return el
}

// AddGroup 向幻灯片追加组合形状容器并深拷贝子元素切片返回元素稳定指针
// 入参: bounds 组合容器包围盒(pt), children 组合子元素切片
// 返回: *SlideElement 新增组合元素指针
func (s *Slide) AddGroup(bounds gfxgo.Rect, children []SlideElement) *SlideElement {
	if s == nil {
		return nil
	}
	usedIDs := make(map[uint32]bool)
	var collectUsed func(el *SlideElement)
	collectUsed = func(el *SlideElement) {
		if el == nil {
			return
		}
		if el.ShapeID >= 2 {
			usedIDs[el.ShapeID] = true
		}
		for i := range el.Children {
			collectUsed(&el.Children[i])
		}
	}
	for _, existing := range s.Elements {
		collectUsed(existing)
	}
	nextID := s.nextShapeID()
	allocID := func() uint32 {
		for usedIDs[nextID] || nextID < 2 {
			nextID++
		}
		id := nextID
		usedIDs[id] = true
		nextID++
		return id
	}
	grpID := allocID()
	cloned := make([]SlideElement, len(children))
	var ensureChildIDs func(ch *SlideElement)
	ensureChildIDs = func(ch *SlideElement) {
		if ch.ShapeID < 2 || usedIDs[ch.ShapeID] {
			ch.ShapeID = allocID()
		} else {
			usedIDs[ch.ShapeID] = true
			if ch.ShapeID >= nextID {
				nextID = ch.ShapeID + 1
			}
		}
		for i := range ch.Children {
			ensureChildIDs(&ch.Children[i])
		}
	}
	for i, ch := range children {
		cloned[i] = pptxCloneElement(ch)
		ensureChildIDs(&cloned[i])
	}
	if bounds.Empty() && len(cloned) > 0 {
		bounds = pptxGroupChildrenBounds(cloned, bounds)
	}
	el := &SlideElement{
		ShapeID:  grpID,
		Kind:     "group",
		Name:     fmt.Sprintf("Group %d", len(s.Elements)+1),
		Bounds:   bounds,
		Children: cloned,
	}
	s.Elements = append(s.Elements, el)
	return el
}

// AddChart 向幻灯片追加原生DrawingML或ChartEx可编辑图表并返回元素稳定指针
// 入参: bounds 图表位置与尺寸(pt), chart 图表数据模型
// 返回: *SlideElement 新增图表元素指针
func (s *Slide) AddChart(bounds gfxgo.Rect, chart *Chart) *SlideElement {
	if s == nil {
		return nil
	}
	el := &SlideElement{
		ShapeID: s.nextShapeID(),
		Kind:    "chart",
		Name:    fmt.Sprintf("Chart %d", len(s.Elements)+1),
		Bounds:  bounds,
		Chart:   pptxCloneChartPtr(chart),
	}
	s.Elements = append(s.Elements, el)
	return el
}

// AddConnector 向幻灯片追加可锚定起止形状连接点的连接线元素并返回稳定指针
// 入参: preset 连接线预设几何名(默认straightConnector1), bounds 包围盒(pt), stroke 描边样式, startShapeID 起始形状ShapeID(0不锚定), startSiteIdx 起始连接点索引, endShapeID 结束形状ShapeID(0不锚定), endSiteIdx 结束连接点索引
// 返回: *SlideElement 新增连接线元素指针
func (s *Slide) AddConnector(preset string, bounds gfxgo.Rect, stroke *SceneStroke, startShapeID uint32, startSiteIdx int, endShapeID uint32, endSiteIdx int) *SlideElement {
	if s == nil {
		return nil
	}
	if preset == "" {
		preset = "straightConnector1"
	}
	st := cloneSceneStrokePtr(stroke)
	if st == nil {
		st = &SceneStroke{
			Paint: SolidScenePaint(gfxgo.Black),
			Width: 1.0,
		}
	}
	el := &SlideElement{
		ShapeID:     s.nextShapeID(),
		Kind:        "shape",
		Name:        fmt.Sprintf("Connector %d", len(s.Elements)+1),
		IsConnector: true,
		Bounds:      bounds,
		Stroke:      st,
		PresetGeom:  preset,
	}
	if startShapeID > 0 {
		el.StartConnID = strconv.FormatUint(uint64(startShapeID), 10)
		el.StartConnIdx = startSiteIdx
	}
	if endShapeID > 0 {
		el.EndConnID = strconv.FormatUint(uint64(endShapeID), 10)
		el.EndConnIdx = endSiteIdx
	}
	s.Elements = append(s.Elements, el)
	return el
}

// RerouteConnectors 根据连接符StartConnID与EndConnID绑定形状的最新坐标及连接点站点号自动重算包围盒、方向翻转与肘形/曲线拐点，组合内连接符自动反算至GroupChildBounds局部坐标系
func (s *Slide) RerouteConnectors() {
	if s == nil || len(s.Elements) == 0 {
		return
	}
	shapes := make(map[string]pptxConnShapeInfo, len(s.Elements))
	pptxCollectConnShapes(s.Elements, shapes)
	var reroute func(el *SlideElement, scaleX, scaleY, offX, offY float64)
	reroute = func(el *SlideElement, scaleX, scaleY, offX, offY float64) {
		if el == nil {
			return
		}
		if el.IsConnector || el.StartConnID != "" || el.EndConnID != "" {
			inGroup := scaleX != 1 || scaleY != 1 || offX != 0 || offY != 0
			if inGroup {
				el.Bounds = gfxgo.RectXYWH(
					offX+el.Bounds.Min.X*scaleX,
					offY+el.Bounds.Min.Y*scaleY,
					el.Bounds.Width()*scaleX,
					el.Bounds.Height()*scaleY,
				)
			}
			pptxRerouteSingleConnector(el, shapes)
			if inGroup && scaleX != 0 && scaleY != 0 {
				el.Bounds = gfxgo.RectXYWH(
					(el.Bounds.Min.X-offX)/scaleX,
					(el.Bounds.Min.Y-offY)/scaleY,
					el.Bounds.Width()/scaleX,
					el.Bounds.Height()/scaleY,
				)
			}
		}
		if el.Kind == "group" && len(el.Children) > 0 {
			absB := gfxgo.RectXYWH(
				offX+el.Bounds.Min.X*scaleX,
				offY+el.Bounds.Min.Y*scaleY,
				el.Bounds.Width()*scaleX,
				el.Bounds.Height()*scaleY,
			)
			chOffX, chOffY := absB.Min.X, absB.Min.Y
			chSX, chSY := scaleX, scaleY
			if el.GroupChildBounds != nil && el.GroupChildBounds.Width() > 0 && el.GroupChildBounds.Height() > 0 {
				chSX = absB.Width() / el.GroupChildBounds.Width()
				chSY = absB.Height() / el.GroupChildBounds.Height()
				chOffX = absB.Min.X - el.GroupChildBounds.Min.X*chSX
				chOffY = absB.Min.Y - el.GroupChildBounds.Min.Y*chSY
			}
			for i := range el.Children {
				reroute(&el.Children[i], chSX, chSY, chOffX, chOffY)
			}
		}
	}
	for _, el := range s.Elements {
		reroute(el, 1, 1, 0, 0)
	}
}

// Ungroup 取消指定索引处组合元素的组合状态并将全部子元素映射至幻灯片坐标系原地展开
// 入参: idx 待取消组合元素的0基索引
// 返回: []*SlideElement 展开后的子元素指针切片, error 参数非法、索引越界或非组合元素错误
func (s *Slide) Ungroup(idx int) ([]*SlideElement, error) {
	if s == nil {
		return nil, ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Elements) || s.Elements[idx] == nil {
		return nil, fmt.Errorf("%w: element index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Elements))
	}
	grp := s.Elements[idx]
	if grp.Kind != "group" {
		return nil, fmt.Errorf("%w: element %d is not a group", ErrInvalidReference, idx)
	}
	expanded := pptxUngroupChildren(grp)
	tail := append([]*SlideElement(nil), s.Elements[idx+1:]...)
	s.Elements = append(s.Elements[:idx], expanded...)
	s.Elements = append(s.Elements, tail...)
	return expanded, nil
}

// AddMedia 向幻灯片追加嵌入式音频或视频媒体元素并返回元素稳定指针
// 入参: bounds 媒体封面位置与尺寸(pt), media 音频或视频媒体配置
// 返回: *SlideElement 新增媒体元素指针
func (s *Slide) AddMedia(bounds gfxgo.Rect, media SlideMedia) *SlideElement {
	if s == nil {
		return nil
	}
	kind := strings.ToLower(strings.TrimSpace(media.Kind))
	if kind != "audio" {
		kind = "video"
	}
	cp := SlideMedia{
		Kind:             kind,
		Data:             bytes.Clone(media.Data),
		Format:           media.Format,
		PosterData:       bytes.Clone(media.PosterData),
		PosterFormat:     media.PosterFormat,
		AutoPlay:         media.AutoPlay,
		Loop:             media.Loop,
		Volume:           media.Volume,
		TrimStartMs:      media.TrimStartMs,
		TrimEndMs:        media.TrimEndMs,
		FadeInMs:         media.FadeInMs,
		FadeOutMs:        media.FadeOutMs,
		PlayAcrossSlides: media.PlayAcrossSlides,
		HideDuringShow:   media.HideDuringShow,
	}
	if cp.PosterFormat == "" && len(cp.PosterData) > 0 {
		cp.PosterFormat, _ = detectMediaExtAndMIME(cp.PosterData, "")
	}
	el := &SlideElement{
		ShapeID:     s.nextShapeID(),
		Kind:        "media",
		Name:        fmt.Sprintf("Media %d", len(s.Elements)+1),
		Bounds:      bounds,
		PresetGeom:  "rect",
		ImageData:   bytes.Clone(cp.PosterData),
		ImageFormat: cp.PosterFormat,
		Media:       &cp,
	}
	s.Elements = append(s.Elements, el)
	return el
}

// ReplyComment 向指定ID的幻灯片批注追加一条回复并自动启用线程批注模式
// 入参: commentID 目标父批注ID, author 回复作者姓名, text 回复正文内容
// 返回: *SlideComment 新增回复指针, error 参数非法或未找到目标批注错误
func (s *Slide) ReplyComment(commentID, author, text string) (*SlideComment, error) {
	if s == nil {
		return nil, ErrNilArgument
	}
	if strings.TrimSpace(commentID) == "" {
		return nil, fmt.Errorf("%w: empty comment id", ErrInvalidArgument)
	}
	for i := range s.Comments {
		if s.Comments[i].ID == commentID {
			rep := s.Comments[i].AddReply(author, text)
			return rep, nil
		}
	}
	return nil, fmt.Errorf("%w: comment %q", ErrNotFound, commentID)
}

// AddSmartArt 将可编辑SmartArtModel编译为标准Diagram部件并添加到幻灯片指定位置
// 入参: model 可编辑SmartArt模型指针, bounds SmartArt图形边界矩形(pt)
// 返回: error 参数非法或模型构建失败错误
func (s *Slide) AddSmartArt(model *SmartArtModel, bounds gfxgo.Rect) error {
	if s == nil || model == nil {
		return ErrNilArgument
	}
	parts, err := model.BuildParts()
	if err != nil {
		return err
	}
	el := &SlideElement{
		ShapeID:  s.nextShapeID(),
		Kind:     "smartart",
		Name:     fmt.Sprintf("SmartArt %d", len(s.Elements)+1),
		Bounds:   bounds,
		SmartArt: parts,
	}
	s.Elements = append(s.Elements, el)
	return nil
}

// AddOLE 向幻灯片添加嵌入式OLE对象（附带原始二进制载荷与预览图）并返回元素稳定指针
// 入参: bounds OLE对象显示位置与尺寸(pt), progID OLE程序标识(如Excel.Sheet.12), objData 嵌入对象原始字节, objExt 嵌入对象文件扩展名(如xlsx/bin), previewImg 可选预览图片字节, previewFmt 预览图片格式
// 返回: *SlideElement 新增OLE元素指针, error 参数非法错误
func (s *Slide) AddOLE(bounds gfxgo.Rect, progID string, objData []byte, objExt string, previewImg []byte, previewFmt string) (*SlideElement, error) {
	if s == nil || len(objData) == 0 {
		return nil, ErrNilArgument
	}
	if progID == "" {
		progID = "Package"
	}
	ext := strings.TrimPrefix(strings.ToLower(strings.TrimSpace(objExt)), ".")
	if ext == "" {
		ext = "bin"
	}
	objCT := "application/vnd.openxmlformats-officedocument.oleObject"
	if ext == "xlsx" {
		objCT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
	} else if ext == "docx" {
		objCT = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
	}
	imgBytes := bytes.Clone(previewImg)
	imgFmt := previewFmt
	if len(imgBytes) == 0 {
		imgBytes = pptxDefaultPosterBytes()
		imgFmt = "png"
	}
	imgExt, imgCT := detectMediaExtAndMIME(imgBytes, imgFmt)
	if imgExt == "" {
		imgExt = "png"
	}
	if imgCT == "" {
		imgCT = "image/png"
	}
	shapeID := s.nextShapeID()
	name := fmt.Sprintf("Object %d", len(s.Elements)+1)
	objPart := fmt.Sprintf("ppt/embeddings/oleObject%d.%s", shapeID, ext)
	imgPart := fmt.Sprintf("ppt/media/olePreview%d.%s", shapeID, imgExt)
	var gf []byte
	gf = append(gf, `<p:graphicFrame><p:nvGraphicFramePr><p:cNvPr id="`...)
	gf = strconv.AppendUint(gf, uint64(shapeID), 10)
	gf = append(gf, `" name="`...)
	gf = appendXMLEscaped(gf, name)
	gf = append(gf, `"/><p:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></p:cNvGraphicFramePr><p:nvPr/></p:nvGraphicFramePr>`...)
	gf = pptxAppendXfrmXML(gf, "p:xfrm", bounds, 0, false, false, false, gfxgo.Rect{})
	gf = append(gf, `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/presentationml/2006/ole"><p:oleObj spid="_x0000_s`...)
	gf = strconv.AppendUint(gf, uint64(1024+shapeID), 10)
	gf = append(gf, `" name="`...)
	gf = appendXMLEscaped(gf, name)
	gf = append(gf, `" r:id="rIdOleObj" imgW="`...)
	gf = strconv.AppendInt(gf, ptToEMU(math.Max(bounds.Width(), 1)), 10)
	gf = append(gf, `" imgH="`...)
	gf = strconv.AppendInt(gf, ptToEMU(math.Max(bounds.Height(), 1)), 10)
	gf = append(gf, `" progId="`...)
	gf = appendXMLEscaped(gf, progID)
	gf = append(gf, `"><p:embed/><p:pic><p:nvPicPr><p:cNvPr id="0" name=""/><p:cNvPicPr/><p:nvPr/></p:nvPicPr><p:blipFill><a:blip r:embed="rIdOleImg"/><a:stretch><a:fillRect/></a:stretch></p:blipFill><p:spPr>`...)
	gf = pptxAppendXfrmXML(gf, "a:xfrm", bounds, 0, false, false, false, gfxgo.Rect{})
	gf = append(gf, `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></p:spPr></p:pic></p:oleObj></a:graphicData></a:graphic></p:graphicFrame>`...)
	el := &SlideElement{
		ShapeID:       shapeID,
		Kind:          "ole",
		Name:          name,
		Bounds:        bounds,
		ImageData:     imgBytes,
		ImageFormat:   imgExt,
		RawGraphicXML: gf,
		srcPartPath:   "ppt/slides/slide1.xml",
		rawRels: []opcRel{
			{ID: "rIdOleObj", Type: "http://schemas.openxmlformats.org/officeDocument/2006/relationships/oleObject", Target: "../embeddings/" + path.Base(objPart)},
			{ID: "rIdOleImg", Type: relTypeImage, Target: "../media/" + path.Base(imgPart)},
		},
		rawParts: map[string]OPCPart{
			objPart: {Path: objPart, ContentType: objCT, Data: bytes.Clone(objData)},
			imgPart: {Path: imgPart, ContentType: imgCT, Data: imgBytes},
		},
	}
	s.Elements = append(s.Elements, el)
	return el, nil
}

// AddMathFormula 向幻灯片添加包含OMML原生数学公式的文本框并返回元素稳定指针
// 入参: bounds 公式文本框位置与尺寸(pt), formula 数学公式模型指针
// 返回: *SlideElement 新增公式文本框指针
func (s *Slide) AddMathFormula(bounds gfxgo.Rect, formula *MathFormula) *SlideElement {
	if s == nil || formula == nil {
		return nil
	}
	cp := pptxCloneMathFormulaPtr(formula)
	el := &SlideElement{
		ShapeID:     s.nextShapeID(),
		Kind:        "textbox",
		Name:        fmt.Sprintf("Equation %d", len(s.Elements)+1),
		Bounds:      bounds,
		PresetGeom:  "rect",
		TextWrap:    true,
		TextVAlign:  "middle",
		TextPadding: [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
		Paragraphs: []SlideParagraph{{
			Align: "center",
			Runs: []SlideRun{{
				FontFamily: "Cambria Math",
				FontSize:   20,
				Color:      gfxgo.Black,
				Math:       cp,
			}},
		}},
	}
	s.Elements = append(s.Elements, el)
	return el
}

// DeleteElement 删除幻灯片中指定索引处的元素
// 入参: idx 待删除元素0基索引
// 返回: error 参数非法或索引越界错误
func (s *Slide) DeleteElement(idx int) error {
	if s == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Elements) {
		return fmt.Errorf("%w: element index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Elements))
	}
	copy(s.Elements[idx:], s.Elements[idx+1:])
	s.Elements[len(s.Elements)-1] = nil
	s.Elements = s.Elements[:len(s.Elements)-1]
	return nil
}

// FindElementByName 按元素名称在幻灯片及其组合子元素中查找首个匹配的元素指针
// 入参: name 目标元素名称
// 返回: *SlideElement 匹配元素指针，未找到返回nil
func (s *Slide) FindElementByName(name string) *SlideElement {
	if s == nil || name == "" {
		return nil
	}
	for _, el := range s.Elements {
		if el == nil {
			continue
		}
		if el.Name == name {
			return el
		}
		if len(el.Children) > 0 {
			if found := pptxFindElementByNameInSlice(el.Children, name); found != nil {
				return found
			}
		}
	}
	return nil
}

// FindPlaceholder 按占位符类型与可选索引号(idx)在幻灯片中精确定位首个匹配的占位符元素指针
// 入参: phType 目标占位符类型名, idx 可选占位符索引号
// 返回: *SlideElement 匹配占位符元素指针，未找到返回nil
func (s *Slide) FindPlaceholder(phType string, idx ...string) *SlideElement {
	if s == nil || (phType == "" && len(idx) == 0) {
		return nil
	}
	wantIdx := ""
	hasIdx := false
	if len(idx) > 0 && idx[0] != "" {
		wantIdx = idx[0]
		hasIdx = true
	}
	for _, el := range s.Elements {
		if el == nil {
			continue
		}
		typeOK := phType == "" || strings.EqualFold(el.Placeholder, phType)
		idxOK := !hasIdx || el.PlaceholderIdx == wantIdx
		if typeOK && idxOK {
			return el
		}
	}
	return nil
}

// MoveElement 将幻灯片中指定索引处的元素移动至目标Z序索引位置
// 入参: from 源元素0基索引, to 目标Z序0基索引
// 返回: error 参数非法或索引越界错误
func (s *Slide) MoveElement(from, to int) error {
	if s == nil {
		return ErrNilArgument
	}
	if from < 0 || from >= len(s.Elements) || to < 0 || to >= len(s.Elements) {
		return fmt.Errorf("%w: element move indices (%d -> %d) out of [0,%d)", ErrOutOfRange, from, to, len(s.Elements))
	}
	if from == to {
		return nil
	}
	el := s.Elements[from]
	if from < to {
		copy(s.Elements[from:to], s.Elements[from+1:to+1])
	} else {
		copy(s.Elements[to+1:from+1], s.Elements[to:from])
	}
	s.Elements[to] = el
	return nil
}

// BringToFront 将幻灯片中指定索引处的元素置于顶层（切片末尾）
// 入参: idx 目标元素0基索引
// 返回: error 参数非法或索引越界错误
func (s *Slide) BringToFront(idx int) error {
	if s == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Elements) {
		return fmt.Errorf("%w: element index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Elements))
	}
	return s.MoveElement(idx, len(s.Elements)-1)
}

// SendToBack 将幻灯片中指定索引处的元素置于底层（切片首位）
// 入参: idx 目标元素0基索引
// 返回: error 参数非法或索引越界错误
func (s *Slide) SendToBack(idx int) error {
	if s == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Elements) {
		return fmt.Errorf("%w: element index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Elements))
	}
	return s.MoveElement(idx, 0)
}

// CloneElement 深拷贝幻灯片中指定索引处的元素并赋予唯一非零ShapeID插入到其后方返回稳定指针
// 入参: idx 源元素0基索引
// 返回: *SlideElement 克隆后的元素指针, error 参数非法或索引越界错误
func (s *Slide) CloneElement(idx int) (*SlideElement, error) {
	if s == nil {
		return nil, ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Elements) || s.Elements[idx] == nil {
		return nil, fmt.Errorf("%w: element index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Elements))
	}
	cloned := pptxCloneElementPtr(s.Elements[idx])
	pptxClearElementShapeIDs(cloned)
	nextID := s.nextShapeID()
	var assign func(el *SlideElement)
	assign = func(el *SlideElement) {
		if el == nil {
			return
		}
		el.ShapeID = nextID
		nextID++
		for i := range el.Children {
			assign(&el.Children[i])
		}
	}
	assign(cloned)
	dstIdx := idx + 1
	s.Elements = append(s.Elements, nil)
	copy(s.Elements[dstIdx+1:], s.Elements[dstIdx:])
	s.Elements[dstIdx] = cloned
	return cloned, nil
}

// ReplaceImage 替换幻灯片中指定索引处图像或媒体封面的字节数据与格式
// 入参: idx 目标元素0基索引, imgData 新图像字节数据, format 图像格式或扩展名
// 返回: error 参数非法或索引越界错误
func (s *Slide) ReplaceImage(idx int, imgData []byte, format string) error {
	if s == nil || len(imgData) == 0 {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(s.Elements) || s.Elements[idx] == nil {
		return fmt.Errorf("%w: element index %d out of [0,%d)", ErrOutOfRange, idx, len(s.Elements))
	}
	return pptxApplyReplaceImage(s.Elements[idx], imgData, format)
}

// ReplaceImageByName 按名称查找图像或媒体元素并替换其图像字节数据与格式（未找到返回ErrNotFound）
// 入参: name 目标元素名称, imgData 新图像字节数据, format 图像格式或扩展名
// 返回: error 参数非法或元素未找到错误
func (s *Slide) ReplaceImageByName(name string, imgData []byte, format string) error {
	if s == nil || len(imgData) == 0 {
		return ErrNilArgument
	}
	el := s.FindElementByName(name)
	if el == nil {
		return fmt.Errorf("%w: element %q", ErrNotFound, name)
	}
	return pptxApplyReplaceImage(el, imgData, format)
}

// AddReply 向Office 365现代线程批注追加一条回复并返回回复指针
// 入参: author 回复作者姓名, text 回复正文内容
// 返回: *SlideComment 新增回复批注指针
func (c *SlideComment) AddReply(author, text string) *SlideComment {
	if c == nil {
		return nil
	}
	c.Threaded = true
	if c.Status == "" {
		c.Status = "active"
	}
	used := make(map[string]bool, len(c.Replies))
	for _, rp := range c.Replies {
		if rp.ID != "" {
			used[strings.ToUpper(strings.TrimSpace(rp.ID))] = true
		}
	}
	seq := len(c.Replies) + 1
	id := ""
	for {
		cand := fmt.Sprintf("{E0000000-0000-4000-8000-%012X}", seq)
		if !used[cand] {
			id = cand
			break
		}
		seq++
	}
	c.Replies = append(c.Replies, SlideComment{
		ID:       id,
		Author:   author,
		Initials: pptxAuthorInitials(author),
		Date:     time.Now().UTC().Format("2006-01-02T15:04:05.000"),
		Text:     text,
		ParentID: c.ID,
		Threaded: true,
	})
	return &c.Replies[len(c.Replies)-1]
}

// AppendRow 向原生表格末尾追加一行并自动对齐列数与行高
// 入参: cells 新行单元格可变参数列表
// 返回: error 参数非法错误
func (t *SlideTable) AppendRow(cells ...SlideTableCell) error {
	if t == nil {
		return ErrNilArgument
	}
	return t.InsertRow(len(t.Rows), cells)
}

// InsertRow 在原生表格指定行位置插入新行并自动维护跨行合并与行高切片
// 入参: idx 插入目标0基行索引, row 新行单元格切片
// 返回: error 参数非法或行索引越界错误
func (t *SlideTable) InsertRow(idx int, row []SlideTableCell) error {
	if t == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx > len(t.Rows) {
		return fmt.Errorf("%w: table row insert index %d out of [0,%d]", ErrOutOfRange, idx, len(t.Rows))
	}
	nCols := len(t.ColWidths)
	for _, existing := range t.Rows {
		if len(existing) > nCols {
			nCols = len(existing)
		}
	}
	if len(row) > nCols {
		nCols = len(row)
	}
	for len(t.ColWidths) < nCols {
		w := 100.0
		if len(t.ColWidths) > 0 {
			w = t.ColWidths[len(t.ColWidths)-1]
		}
		t.ColWidths = append(t.ColWidths, w)
	}
	for r := range t.Rows {
		for len(t.Rows[r]) < nCols {
			t.Rows[r] = append(t.Rows[r], SlideTableCell{
				RowSpan: 1,
				ColSpan: 1,
				VAlign:  "middle",
				Padding: [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
			})
		}
	}
	newRow := make([]SlideTableCell, nCols)
	for c := 0; c < nCols; c++ {
		if c < len(row) {
			cell := row[c]
			if cell.RowSpan <= 0 {
				cell.RowSpan = 1
			}
			if cell.ColSpan <= 0 {
				cell.ColSpan = 1
			}
			if cell.VAlign == "" {
				cell.VAlign = "middle"
			}
			newRow[c] = cell
		} else {
			newRow[c] = SlideTableCell{
				RowSpan: 1,
				ColSpan: 1,
				VAlign:  "middle",
				Padding: [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
			}
		}
	}
	for r := 0; r < idx; r++ {
		for c := 0; c < nCols && c < len(t.Rows[r]); c++ {
			cell := &t.Rows[r][c]
			if !cell.Merged && cell.RowSpan > 1 && r+cell.RowSpan > idx {
				cell.RowSpan++
				cs := max(cell.ColSpan, 1)
				for dc := 0; dc < cs && c+dc < nCols; dc++ {
					newRow[c+dc] = SlideTableCell{RowSpan: 1, ColSpan: 1, Merged: true}
				}
			}
		}
	}
	t.Rows = append(t.Rows, nil)
	copy(t.Rows[idx+1:], t.Rows[idx:])
	t.Rows[idx] = newRow
	rowH := 30.0
	if len(t.RowHeights) > 0 {
		if idx > 0 && idx-1 < len(t.RowHeights) {
			rowH = t.RowHeights[idx-1]
		} else {
			rowH = t.RowHeights[len(t.RowHeights)-1]
		}
	}
	for len(t.RowHeights) < len(t.Rows)-1 {
		t.RowHeights = append(t.RowHeights, rowH)
	}
	t.RowHeights = append(t.RowHeights, 0)
	copy(t.RowHeights[idx+1:], t.RowHeights[idx:])
	t.RowHeights[idx] = rowH
	return nil
}

// DeleteRow 删除原生表格指定索引处的行并同步维护跨行合并与行高切片
// 入参: idx 待删除0基行索引
// 返回: error 参数非法或行索引越界错误
func (t *SlideTable) DeleteRow(idx int) error {
	if t == nil {
		return ErrNilArgument
	}
	if idx < 0 || idx >= len(t.Rows) {
		return fmt.Errorf("%w: table row index %d out of [0,%d)", ErrOutOfRange, idx, len(t.Rows))
	}
	nRows := len(t.Rows)
	for r := 0; r < idx; r++ {
		for c := range t.Rows[r] {
			cell := &t.Rows[r][c]
			if !cell.Merged && cell.RowSpan > 1 && r+cell.RowSpan > idx {
				cell.RowSpan--
			}
		}
	}
	if idx+1 < nRows {
		for c := range t.Rows[idx] {
			cell := t.Rows[idx][c]
			if !cell.Merged && cell.RowSpan > 1 && c < len(t.Rows[idx+1]) {
				moved := cell
				moved.RowSpan = cell.RowSpan - 1
				moved.Merged = false
				t.Rows[idx+1][c] = moved
			}
		}
	}
	copy(t.Rows[idx:], t.Rows[idx+1:])
	t.Rows[len(t.Rows)-1] = nil
	t.Rows = t.Rows[:len(t.Rows)-1]
	if idx < len(t.RowHeights) {
		copy(t.RowHeights[idx:], t.RowHeights[idx+1:])
		t.RowHeights = t.RowHeights[:len(t.RowHeights)-1]
	}
	return nil
}

// InsertCol 在原生表格指定列位置插入新列并同步维护跨列合并与列宽切片
// 入参: idx 插入目标0基列索引, widthPt 新列宽度(pt)
// 返回: error 参数非法或列索引越界错误
func (t *SlideTable) InsertCol(idx int, widthPt float64) error {
	if t == nil {
		return ErrNilArgument
	}
	nCols := len(t.ColWidths)
	for _, r := range t.Rows {
		if len(r) > nCols {
			nCols = len(r)
		}
	}
	if idx < 0 || idx > nCols {
		return fmt.Errorf("%w: table col insert index %d out of [0,%d]", ErrOutOfRange, idx, nCols)
	}
	if widthPt <= 0 {
		widthPt = 100.0
	}
	for len(t.ColWidths) < nCols {
		t.ColWidths = append(t.ColWidths, widthPt)
	}
	t.ColWidths = append(t.ColWidths, 0)
	copy(t.ColWidths[idx+1:], t.ColWidths[idx:])
	t.ColWidths[idx] = widthPt
	for r := range t.Rows {
		for len(t.Rows[r]) < nCols {
			t.Rows[r] = append(t.Rows[r], SlideTableCell{
				RowSpan: 1,
				ColSpan: 1,
				VAlign:  "middle",
				Padding: [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
			})
		}
	}
	mergedInsertRow := make([]bool, len(t.Rows))
	for r := range t.Rows {
		for c := 0; c < idx; c++ {
			cell := &t.Rows[r][c]
			if !cell.Merged && cell.ColSpan > 1 && c+cell.ColSpan > idx {
				cell.ColSpan++
				rs := max(cell.RowSpan, 1)
				for dr := 0; dr < rs && r+dr < len(t.Rows); dr++ {
					mergedInsertRow[r+dr] = true
				}
			}
		}
	}
	for r := range t.Rows {
		inserted := SlideTableCell{
			RowSpan: 1,
			ColSpan: 1,
			VAlign:  "middle",
			Padding: [4]float64{pptxDefaultInsetTB, pptxDefaultInsetLR, pptxDefaultInsetTB, pptxDefaultInsetLR},
		}
		if mergedInsertRow[r] {
			inserted = SlideTableCell{RowSpan: 1, ColSpan: 1, Merged: true}
		}
		t.Rows[r] = append(t.Rows[r], SlideTableCell{})
		copy(t.Rows[r][idx+1:], t.Rows[r][idx:])
		t.Rows[r][idx] = inserted
	}
	return nil
}

// DeleteCol 删除原生表格指定索引处的列并同步维护跨列合并与列宽切片
// 入参: idx 待删除0基列索引
// 返回: error 参数非法或列索引越界错误
func (t *SlideTable) DeleteCol(idx int) error {
	if t == nil {
		return ErrNilArgument
	}
	nCols := len(t.ColWidths)
	for _, r := range t.Rows {
		if len(r) > nCols {
			nCols = len(r)
		}
	}
	if idx < 0 || idx >= nCols {
		return fmt.Errorf("%w: table col index %d out of [0,%d)", ErrOutOfRange, idx, nCols)
	}
	for r := range t.Rows {
		if idx >= len(t.Rows[r]) {
			continue
		}
		for c := 0; c < idx; c++ {
			cell := &t.Rows[r][c]
			if !cell.Merged && cell.ColSpan > 1 && c+cell.ColSpan > idx {
				cell.ColSpan--
			}
		}
		if idx+1 < len(t.Rows[r]) {
			cell := t.Rows[r][idx]
			if !cell.Merged && cell.ColSpan > 1 {
				moved := cell
				moved.ColSpan = cell.ColSpan - 1
				moved.Merged = false
				t.Rows[r][idx+1] = moved
			}
		}
		copy(t.Rows[r][idx:], t.Rows[r][idx+1:])
		t.Rows[r] = t.Rows[r][:len(t.Rows[r])-1]
	}
	if idx < len(t.ColWidths) {
		copy(t.ColWidths[idx:], t.ColWidths[idx+1:])
		t.ColWidths = t.ColWidths[:len(t.ColWidths)-1]
	}
	return nil
}

// MergeCells 合并原生表格中由(r1,c1)至(r2,c2)组成的矩形单元格区域
// 入参: r1 起始0基行索引, c1 起始0基列索引, r2 结束0基行索引, c2 结束0基列索引
// 返回: error 参数非法或区域越界错误
func (t *SlideTable) MergeCells(r1, c1, r2, c2 int) error {
	if t == nil {
		return ErrNilArgument
	}
	if r1 > r2 {
		r1, r2 = r2, r1
	}
	if c1 > c2 {
		c1, c2 = c2, c1
	}
	if r1 < 0 || r2 >= len(t.Rows) {
		return fmt.Errorf("%w: merge row range [%d,%d] out of [0,%d)", ErrOutOfRange, r1, r2, len(t.Rows))
	}
	for r := r1; r <= r2; r++ {
		if c1 < 0 || c2 >= len(t.Rows[r]) {
			return fmt.Errorf("%w: merge col range [%d,%d] out of [0,%d)", ErrOutOfRange, c1, c2, len(t.Rows[r]))
		}
	}
	for r := r1; r <= r2; r++ {
		for c := c1; c <= c2; c++ {
			if t.Rows[r][c].Merged || t.Rows[r][c].RowSpan > 1 || t.Rows[r][c].ColSpan > 1 {
				_ = t.UnmergeCells(r, c)
			}
		}
	}
	t.Rows[r1][c1].RowSpan = r2 - r1 + 1
	t.Rows[r1][c1].ColSpan = c2 - c1 + 1
	t.Rows[r1][c1].Merged = false
	for r := r1; r <= r2; r++ {
		for c := c1; c <= c2; c++ {
			if r == r1 && c == c1 {
				continue
			}
			t.Rows[r][c].RowSpan = 1
			t.Rows[r][c].ColSpan = 1
			t.Rows[r][c].Merged = true
			t.Rows[r][c].Text = ""
			t.Rows[r][c].Paragraphs = nil
		}
	}
	return nil
}

// UnmergeCells 拆分包含指定行列单元格的合并区域并恢复各单元格独立跨度
// 入参: row 目标单元格0基行索引, col 目标单元格0基列索引
// 返回: error 参数非法或单元格越界错误
func (t *SlideTable) UnmergeCells(row, col int) error {
	if t == nil {
		return ErrNilArgument
	}
	if row < 0 || row >= len(t.Rows) || col < 0 || col >= len(t.Rows[row]) {
		return fmt.Errorf("%w: cell (%d,%d) out of range", ErrOutOfRange, row, col)
	}
	hr, hc := row, col
	if t.Rows[row][col].Merged {
		found := false
		for r := row; r >= 0 && !found; r-- {
			for c := col; c >= 0 && c < len(t.Rows[r]); c-- {
				cand := t.Rows[r][c]
				if cand.Merged {
					continue
				}
				rs := max(cand.RowSpan, 1)
				cs := max(cand.ColSpan, 1)
				if r <= row && row < r+rs && c <= col && col < c+cs {
					hr, hc = r, c
					found = true
					break
				}
			}
		}
	}
	rs := max(t.Rows[hr][hc].RowSpan, 1)
	cs := max(t.Rows[hr][hc].ColSpan, 1)
	for r := hr; r < hr+rs && r < len(t.Rows); r++ {
		for c := hc; c < hc+cs && c < len(t.Rows[r]); c++ {
			t.Rows[r][c].RowSpan = 1
			t.Rows[r][c].ColSpan = 1
			t.Rows[r][c].Merged = false
		}
	}
	return nil
}

// SetCellText 更新原生表格指定单元格的纯文本与段落内容并尽量保留首Run字体样式
// 入参: row 目标单元格0基行索引, col 目标单元格0基列索引, text 新的单元格纯文本
// 返回: error 参数非法或单元格越界错误
func (t *SlideTable) SetCellText(row, col int, text string) error {
	if t == nil {
		return ErrNilArgument
	}
	if row < 0 || row >= len(t.Rows) || col < 0 || col >= len(t.Rows[row]) {
		return fmt.Errorf("%w: cell (%d,%d) out of range", ErrOutOfRange, row, col)
	}
	cell := &t.Rows[row][col]
	cell.Text = text
	tmpl := SlideRun{FontFamily: "Calibri", FontSize: 14, Color: gfxgo.Black}
	align := "left"
	if len(cell.Paragraphs) > 0 {
		if cell.Paragraphs[0].Align != "" {
			align = cell.Paragraphs[0].Align
		}
		if len(cell.Paragraphs[0].Runs) > 0 {
			tmpl = cell.Paragraphs[0].Runs[0]
		}
	}
	lines := strings.Split(text, "\n")
	paras := make([]SlideParagraph, len(lines))
	for i, line := range lines {
		rn := tmpl
		rn.Text = line
		paras[i] = SlideParagraph{Align: align, Runs: []SlideRun{rn}}
	}
	cell.Paragraphs = paras
	return nil
}
